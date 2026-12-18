#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""ChiralBatchED v1 | High-throughput absolute structure determination by 3D ED.

Batch refinement of chiral structure candidates using JANA2020 and integrated enantprob:
all 11 enantiomorphic space-group pairs and base/inverted datasets in the
remaining 43 Sohncke space groups. Both models must be prepared by the user.
Visual interface inspired by ChiralFramED v18r.21 (Chiral Mirror).

Scientific workflow:
  - select one of the 11 enantiomorphic SG pairs or the other 43 Sohncke SG;
  - choose filename suffixes (suggested by the selected space group);
  - discover matching .m50 pairs within cryNN / crsNN folders;
  - refine both structures with JANA2020 using each dataset's original settings;
  - compare structure 1 FIRST / structure 2 SECOND in enantprob;
  - calculate the signed z-score (without probwrong correction) and read final refinement R factors.
    No separate enantprob executable or Python module is required.

One guided workflow selects a space group followed by both structure suffixes.
Original .m50 settings (including cycles and fixed parameters) are NEVER edited.
The only user-facing report is a single Excel workbook
(Results, Paths, four R factors per model, and a signed z-score chart).

Requires Python >=3.10 and openpyxl (python -m pip install openpyxl).
Windows console recommended. Run using: python ChiralBatchED_v1.py
"""
from __future__ import annotations

import builtins
from dataclasses import dataclass
from datetime import datetime
import hashlib
import json
import math
import os
from pathlib import Path
import re
import shutil
import subprocess
import sys
import time
import traceback
import unicodedata

try:
    from openpyxl import Workbook
    from openpyxl.chart import ScatterChart, Reference, Series
    from openpyxl.chart.axis import ChartLines
    from openpyxl.chart.shapes import GraphicalProperties
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.formatting.rule import ColorScaleRule
    from openpyxl.utils import get_column_letter
except ImportError as exc:
    raise SystemExit("ChiralBatchED requires openpyxl. Install it with: python -m pip install openpyxl") from exc

VERSION = '1'
PUBLIC_VERSION = '1'
APP = 'ChiralBatchED'
JANA_DEFAULT = r'C:\Jana2020\Jana2020.exe'
ROOT_DEFAULT = r'C:\3D_ED\Crystals'
SUFFIX_1 = '_P4132'            # fallback FIRST structure and FIRST enantprob input
SUFFIX_2 = '_P4332'            # fallback SECOND structure and SECOND enantprob input
TIMEOUT_JANA = 7200            # seconds per structure
TIMEOUT_ENANTPROB = 180        # seconds per pair
RUNS_FOLDER = 'ChiralBatchED_Results'
# Technical state (resume/fingerprints/logs) is stored OUTSIDE the results directory.
STATE_BASE = Path.home() / '.chiralbatched_runs'
MANIFEST_FILE = 'ChiralBatchED_manifest.json'
EXCEL_FILE = 'ChiralBatchED_results.xlsx'
SETTINGS_FILE = Path.home() / '.chiralbatched_settings.json'
ENCODINGS = ('utf-8-sig', 'cp1252', 'latin1')
INPUT_EXTENSIONS = ('.m40', '.m42', '.m50', '.m90', '.m95')
ANSI = False
COLORS = {
    'electric': '\x1b[38;2;0;150;255m', 'blue': '\x1b[94m',
    'red': '\x1b[91m', 'white': '\x1b[97m', 'dim': '\x1b[90m',
    'silver': '\x1b[37m', 'green': '\x1b[92m',
    'global': '\x1b[38;2;48;209;88m', 'cyan': '\x1b[96m',
    'yellow': '\x1b[93m',
}


# International Tables for Crystallography space-group numbers.
# Both members of each enantiomorphic pair are represented in one menu entry.
# Their FIRST/SECOND order determines the sign convention for enantprob.
# In the cubic pair, FIRST is intentionally P4132 (#213), SECOND P4332 (#212)
# for consistency with the established ChiralFramED/ChiralBatchED workflow.
ENANTIOMORPHIC_PAIRS = (
    (76, 'P41', 78, 'P43'),
    (91, 'P4122', 95, 'P4322'),
    (92, 'P41212', 96, 'P43212'),
    (144, 'P31', 145, 'P32'),
    (151, 'P3112', 153, 'P3212'),
    (152, 'P3121', 154, 'P3221'),
    (169, 'P61', 170, 'P65'),
    (171, 'P62', 172, 'P64'),
    (178, 'P6122', 179, 'P6522'),
    (180, 'P6222', 181, 'P6422'),
    (213, 'P4132', 212, 'P4332'),
)
# The other 43 Sohncke groups are not themselves in distinct enantiomorphic
# space-group pairs. Enantiomeric *structures* can be compared within ONE SG.
# These are standard short Hermann-Mauguin symbols without subscript markup.
OTHER_SOHNCKE = (
    (1, 'P1'), (3, 'P2'), (4, 'P21'), (5, 'C2'),
    (16, 'P222'), (17, 'P2221'), (18, 'P21212'), (19, 'P212121'),
    (20, 'C2221'), (21, 'C222'), (22, 'F222'), (23, 'I222'),
    (24, 'I212121'), (75, 'P4'), (77, 'P42'), (79, 'I4'),
    (80, 'I41'), (89, 'P422'), (90, 'P4212'), (93, 'P4222'),
    (94, 'P42212'), (97, 'I422'), (98, 'I4122'), (143, 'P3'),
    (146, 'R3'), (149, 'P312'), (150, 'P321'), (155, 'R32'),
    (168, 'P6'), (173, 'P63'), (177, 'P622'), (182, 'P6322'),
    (195, 'P23'), (196, 'F23'), (197, 'I23'), (198, 'P213'),
    (199, 'I213'), (207, 'P432'), (208, 'P4232'), (209, 'F432'),
    (210, 'F4132'), (211, 'I432'), (214, 'I4132'),
)

@dataclass(frozen=True)
class SpaceGroupChoice:
    number1: int
    symbol1: str
    number2: int | None = None
    symbol2: str | None = None

    @property
    def is_pair(self) -> bool:
        return self.number2 is not None

    @property
    def key(self) -> str:
        return f'pair:{self.number1}:{self.number2}' if self.is_pair else f'baseinv:{self.number1}'

    @property
    def sort_number(self) -> int:
        return min(self.number1, self.number2) if self.is_pair else self.number1

    @property
    def description(self) -> str:
        if self.is_pair:
            nums = '/'.join(map(str, sorted((self.number1, self.number2))))
            return f'No. {nums:<7} {self.symbol1:<8} / {self.symbol2:<8}  ENANTIOMORPHIC PAIR'
        return f'No. {self.number1:<7} {self.symbol1:<18}  BASE / INV (same SG)'

    @property
    def labels(self) -> tuple[str, str]:
        if self.is_pair:
            return self.symbol1, self.symbol2
        return f'{self.symbol1} base', f'{self.symbol1} INV'

    @property
    def suffixes(self) -> tuple[str, str]:
        if self.is_pair:
            return '_' + self.symbol1, '_' + self.symbol2
        return '_base', '_INV'


SPACE_GROUPS = tuple(sorted(
    [SpaceGroupChoice(*values) for values in ENANTIOMORPHIC_PAIRS]
    + [SpaceGroupChoice(*values) for values in OTHER_SOHNCKE],
    key=lambda ch: (ch.sort_number, ch.number1),
))
SPACE_GROUP_BY_KEY = {choice.key: choice for choice in SPACE_GROUPS}
DEFAULT_SPACE_GROUP = next(choice for choice in SPACE_GROUPS
                           if choice.symbol1 == 'P4132' and choice.symbol2 == 'P4332')
assert len(ENANTIOMORPHIC_PAIRS) == 11 and len(OTHER_SOHNCKE) == 43
assert len(SPACE_GROUPS) == 54
assert len({num for sg in SPACE_GROUPS for num in
            ((sg.number1, sg.number2) if sg.is_pair else (sg.number1,))}) == 65


def group_from_config(config: dict) -> SpaceGroupChoice:
    choice = SPACE_GROUP_BY_KEY.get(config.get('spacegroup', ''))
    if choice is None:
        raise ValueError('A valid selected Sohncke space group is required.')
    return choice


def labels_from_config(config: dict) -> tuple[str, str]:
    return group_from_config(config).labels


def recommended_suffixes(config: dict) -> tuple[str, str]:
    return group_from_config(config).suffixes



# The opening banner is 31 lines high. A 42-row CMD window lets the complete
# banner and the first configuration prompt remain visible on startup.
# Windows Terminal and third-party terminals control their own window size;
# do not interfere with them, redirected output, or an already larger window.
CMD_TARGET_COLUMNS = 112
CMD_TARGET_ROWS = 42


def enlarge_cmd_window() -> bool:
    """Gently expand a classic Windows CMD/conhost window, if possible.

    The function never launches a second window, shrinks the current one,
    changes files, or affects the JANA/enanprob scientific workflow.
    If the display cannot fit the requested size, use the largest available.
    """
    if os.name != 'nt' or not sys.stdout.isatty():
        return False
    if any(os.environ.get(name) for name in
           ('WT_SESSION', 'ConEmuANSI', 'ANSICON', 'VSCODE_INJECTION')):
        return False
    try:
        import ctypes
        from ctypes import wintypes

        class Coord(ctypes.Structure):
            _fields_ = [('X', ctypes.c_short), ('Y', ctypes.c_short)]

        class SmallRect(ctypes.Structure):
            _fields_ = [('Left', ctypes.c_short), ('Top', ctypes.c_short),
                        ('Right', ctypes.c_short), ('Bottom', ctypes.c_short)]

        class ScreenBufferInfo(ctypes.Structure):
            _fields_ = [('size', Coord), ('pos', Coord), ('attr', wintypes.WORD),
                        ('window', SmallRect), ('max_size', Coord)]

        k32 = ctypes.WinDLL('kernel32', use_last_error=True)
        k32.GetStdHandle.argtypes = [wintypes.DWORD]
        k32.GetStdHandle.restype = wintypes.HANDLE
        k32.GetConsoleScreenBufferInfo.argtypes = [
            wintypes.HANDLE, ctypes.POINTER(ScreenBufferInfo)]
        k32.GetConsoleScreenBufferInfo.restype = wintypes.BOOL
        k32.GetLargestConsoleWindowSize.argtypes = [wintypes.HANDLE]
        k32.GetLargestConsoleWindowSize.restype = Coord
        k32.SetConsoleScreenBufferSize.argtypes = [wintypes.HANDLE, Coord]
        k32.SetConsoleScreenBufferSize.restype = wintypes.BOOL
        k32.SetConsoleWindowInfo.argtypes = [
            wintypes.HANDLE, wintypes.BOOL, ctypes.POINTER(SmallRect)]
        k32.SetConsoleWindowInfo.restype = wintypes.BOOL

        handle = k32.GetStdHandle(0xFFFFFFF5)  # STD_OUTPUT_HANDLE
        info = ScreenBufferInfo()
        if not k32.GetConsoleScreenBufferInfo(handle, ctypes.byref(info)):
            return False

        current_cols = int(info.window.Right - info.window.Left + 1)
        current_rows = int(info.window.Bottom - info.window.Top + 1)
        largest = k32.GetLargestConsoleWindowSize(handle)
        # Preserve a larger window. Respect the available display space.
        cols = max(current_cols, min(CMD_TARGET_COLUMNS, int(largest.X)))
        rows = max(current_rows, min(CMD_TARGET_ROWS, int(largest.Y)))
        if cols == current_cols and rows == current_rows:
            return False

        buffer_cols = max(int(info.size.X), cols)
        buffer_rows = max(int(info.size.Y), rows)
        if buffer_cols != info.size.X or buffer_rows != info.size.Y:
            if not k32.SetConsoleScreenBufferSize(handle,
                                                   Coord(buffer_cols, buffer_rows)):
                return False

        # Keep the bottom of the existing viewport anchored while expanding.
        # This avoids jumping up to the top of a large scrollback buffer.
        top = max(0, int(info.window.Bottom) - rows + 1)
        top = min(top, buffer_rows - rows)
        rect = SmallRect(0, top, cols - 1, top + rows - 1)
        return bool(k32.SetConsoleWindowInfo(handle, True,
                                             ctypes.byref(rect)))
    except (OSError, AttributeError, ValueError, TypeError):
        # A missing/unsupported console API is not an application error.
        return False


def enable_color() -> None:
    global ANSI
    ANSI = False
    if not sys.stdout.isatty():
        return
    if os.name == 'nt':
        try:
            import ctypes
            kernel = ctypes.windll.kernel32
            handle = kernel.GetStdHandle(-11)
            current = ctypes.c_ulong()
            if not kernel.GetConsoleMode(handle, ctypes.byref(current)):
                return
            if not kernel.SetConsoleMode(handle, current.value | 0x0004):
                return
        except Exception:
            return
    ANSI = True


def tone(value: object, color: str = 'white') -> str:
    value = str(value)
    return COLORS[color] + value + '\x1b[0m' if ANSI else value


def say(*things: object, **kwargs) -> None:
    builtins.print(*things, **kwargs)


def section(title: str) -> None:
    title = str(title).upper()[:80]
    say()
    say(tone('╭' + '─' * 82 + '╮', 'blue'))
    say(tone('│ ', 'blue') + tone(title.ljust(80)) + tone(' │', 'red'))
    say(tone('╰' + '─' * 82 + '╯', 'red'))


def field(name: str, value: object, color: str = 'white') -> None:
    val = str(value)
    width = shutil.get_terminal_size((105, 30)).columns
    if len(name) + len(val) + 39 > width or len(val) > 78:
        say(tone(f'  {name}:', 'dim'))
        say('    ' + tone(val, color))
    else:
        say(tone(f'  {name:<34} : ', 'dim') + tone(val, color))


def state(message: str, level: str = 'green') -> None:
    prefix = {'green': '✓', 'yellow': '!', 'red': '✗', 'cyan': '▸'}.get(level, '•')
    say('  ' + tone(prefix, level) + ' ' + tone(message, 'white'))


# FINAL COVER: PORTADA 1 (SOLID ORIGINAL), CONTACT PHRASE 3.
CONTACT = 'jaime.jurado@csic.es'
SUBTITLE = 'High-Throughput Absolute Structure Determination by 3D Electron Diffraction'
BASE = {
    'C': (' ███ ', '█   █', '█    ', '█    ', '█   █', ' ███ '),
    'h': ('█    ', '█    ', '████ ', '█   █', '█   █', '█   █'),
    'i': (' █ ', '   ', '██ ', ' █ ', ' █ ', '███'),
    'r': ('     ', '     ', '█ ██ ', '██  █', '█    ', '█    '),
    'a': ('      ', ' ███  ', '█   █ ', '█   █ ', '█████ ', '█   ██'),
    'l': ('██ ', ' █ ', ' █ ', ' █ ', ' █ ', '███'),
    'B': ('████ ', '█   █', '████ ', '█   █', '█   █', '████ '),
    't': ('  █  ', '  █  ', '████ ', '  █  ', '  █  ', '  ███'),
    'c': ('     ', ' ███ ', '█    ', '█    ', '█    ', ' ███ '),
    'E': ('█████', '█    ', '████ ', '█    ', '█    ', '█████'),
    'D': ('████ ', '█   █', '█   █', '█   █', '█   █', '████ '),
}

SPIRALS = (
    ('⠀⠀⠀⠀⠀⠀⣀⣠⣴⣾⠆⠀', '⠀⠰⣷⣦⣄⣀⠀⠀⠀⠀⠀⠀'),
    ('⠀⠀⢀⣴⣾⣿⣿⡿⠟⠋⠀⠀', '⠀⠀⠙⠻⢿⣿⣿⣷⣦⡀⠀⠀'),
    ('⠀⢰⣿⠟⠛⠉⠁⠀⠀⠀⠀⠀', '⠀⠀⠀⠀⠀⠈⠉⠛⠻⣿⡆⠀'),
    ('⠀⠀⠉⠓⠦⢤⣀⠀⠀⠀⠀⠀', '⠀⠀⠀⠀⠀⣀⡤⠴⠚⠉⠀⠀'),
    ('⠀⠀⠀⠀⠀⠀⠈⠙⠳⣦⡀⠀', '⠀⢀⣴⠞⠋⠁⠀⠀⠀⠀⠀⠀'),
    ('⠀⠀⠀⠀⣀⣠⣴⣶⣿⡿⠃⠀', '⠀⠘⢿⣿⣶⣦⣄⣀⠀⠀⠀⠀'),
    ('⠀⢀⣴⣾⣿⡿⠿⠛⠉⠀⠀⠀', '⠀⠀⠀⠉⠛⠿⢿⣿⣷⣦⡀⠀'),
)

class Console:
    """Render characters at absolute CMD columns in Windows.

    This keeps the ║ axis perfectly straight, even with Unicode characters
    whose widths vary across Windows versions and fonts.
    """
    def __init__(self):
        self.width = max(92, shutil.get_terminal_size((112, 32)).columns)
        self.win = None
        if os.name == 'nt' and sys.stdout.isatty() and self.width >= 92:
            try:
                import ctypes
                from ctypes import wintypes
                class Coord(ctypes.Structure):
                    _fields_ = [('X', ctypes.c_short), ('Y', ctypes.c_short)]
                class Rect(ctypes.Structure):
                    _fields_ = [('Left', ctypes.c_short), ('Top', ctypes.c_short),
                                ('Right', ctypes.c_short), ('Bottom', ctypes.c_short)]
                class BufferInfo(ctypes.Structure):
                    _fields_ = [('size', Coord), ('pos', Coord), ('attr', wintypes.WORD),
                                ('window', Rect), ('max_size', Coord)]
                dll = ctypes.WinDLL('kernel32', use_last_error=True)
                dll.GetStdHandle.argtypes = [wintypes.DWORD]
                dll.GetStdHandle.restype = wintypes.HANDLE
                dll.GetConsoleScreenBufferInfo.argtypes = [wintypes.HANDLE,
                                                         ctypes.POINTER(BufferInfo)]
                dll.GetConsoleScreenBufferInfo.restype = wintypes.BOOL
                dll.SetConsoleCursorPosition.argtypes = [wintypes.HANDLE, Coord]
                dll.SetConsoleCursorPosition.restype = wintypes.BOOL
                handle = dll.GetStdHandle(0xFFFFFFF5)
                info = BufferInfo()
                if dll.GetConsoleScreenBufferInfo(handle, ctypes.byref(info)):
                    self.width = max(92, int(info.size.X))
                    self.win = (dll, handle, Coord, BufferInfo)
            except Exception:
                self.win = None

    def row(self, segments: list[tuple[int, str, str]]) -> None:
        """Segments: (absolute column, text, color)."""
        segments = [(int(x), str(s), col) for x, s, col in segments if s]
        if self.win:
            try:
                import ctypes
                dll, handle, Coord, Info = self.win
                info = Info()
                if dll.GetConsoleScreenBufferInfo(handle, ctypes.byref(info)):
                    y, old = info.pos.Y, int(info.attr)
                    for x, value, col in segments:
                        if x < 0 or x >= self.width - 1:
                            continue
                        dll.SetConsoleCursorPosition(handle, Coord(x, y))
                        sys.stdout.write(tone(value[:self.width-1-x], col))
                        sys.stdout.flush()
                    dll.SetConsoleCursorPosition(handle, Coord(0, y))
                    sys.stdout.write('\r\n'); sys.stdout.flush()
                    return
            except Exception:
                self.win = None
        line: list[tuple[int,str,str]] = sorted(segments)
        pos = 0
        for x, value, col in line:
            if x < pos:
                continue
            sys.stdout.write(' ' * (x - pos) + tone(value, col))
            pos = x + len(value)
        sys.stdout.write('\n')

    def center(self, text: str, col: str='white') -> None:
        self.row([(max(0, (self.width - len(text)) // 2), text, col)])

    def empty(self) -> None:
        print()


def show_banner() -> None:
    """The approved demo's SOLID title, centered straight-axis mirrored spirals,
    and final contact phrase 3. On Windows CMD absolute cursor columns keep ║ straight.
    """
    c = Console()
    c.empty()
    c.center('─' * min(84, c.width-4), 'dim')
    c.empty()

    # Style 1: same solid block glyphs, single-cell inter-letter spacing.
    letters = {ch: BASE[ch] for ch in set(APP)}
    left = APP[:-2]
    # Use the width of the LONGEST row to keep all letters at fixed coordinates.
    left_rows = [' '.join(letters[ch][row] for ch in left).rstrip() for row in range(6)]
    w_left = max(map(len, left_rows))
    w_e = max(map(len, letters['E']))
    w_d = max(map(len, letters['D']))
    full_width = w_left + 2 + w_e + 1 + w_d
    start = max(0, (c.width - full_width)//2)
    for row in range(6):
        c.row([(start, left_rows[row], 'white'),
               (start+w_left+2, letters['E'][row], 'blue'),
               (start+w_left+2+w_e+1, letters['D'][row].rstrip(), 'red')])
    c.empty()
    c.center(SUBTITLE)
    c.center('─' * 60, 'dim')
    c.empty()
    axis = c.width//2
    # Fixed absolute columns keep the mirror axis straight in Windows CMD.
    for left_half, right_half in SPIRALS:
        c.row([(axis-3-len(left_half), left_half, 'blue'),
               (axis, '║', 'white'),
               (axis+4, right_half, 'red')])
    c.empty()
    c.center('─' * 55, 'dim')
    c.empty()
    c.center('Questions, suggestions, or need help with ChiralBatchED?', 'silver')
    c.center('Feel free to get in touch! :)', 'silver')
    msg_prefix = 'Contact: '
    msg = msg_prefix+CONTACT
    start = max(0, (c.width-len(msg))//2)
    c.row([(start, msg_prefix, 'silver'), (start+len(msg_prefix), CONTACT, 'cyan')])
    c.empty()
    c.center('─' * min(84, c.width-4), 'dim')
    c.empty()
    c.center(f'{APP} v{PUBLIC_VERSION}', 'dim')
    c.empty()


class Back(Exception):
    """A user requested [0] Back in the configuration wizard."""


class RecheckSuffixes(Exception):
    """Jump from Crystal Discovery directly to the FIRST suffix step."""


class Cancel(Exception):
    """User cancelled without running the scientific calculation."""


HELP = {
 'root': ('WORKING DIRECTORY', '''Select the parent directory containing cryNN or crsNN subfolders.
ChiralBatchED searches recursively and detects matching .m50 structure pairs.
The original crystallographic datasets stay in their original locations.
Enter a path, or press ENTER to accept the displayed default.'''),
 'jana': ('JANA2020 EXECUTABLE', '''Select the Windows JANA2020 executable used for dynamical refinement.
The batch launch command is: Jana2020.exe <stem> @<batch-file>.
Each JANA calculation has a 7200 s timeout and a saved terminal log.
Check compatibility of this launch method with your installed JANA2020.'''),
 'spacegroup': ('SOHNCKE SPACE GROUP / ENANTIOMORPHIC PAIR', """Choose from all 65 Sohncke space groups (54 entries):
  - 11 entries compare two DIFFERENT enantiomorphic space groups.
  - 43 entries compare two structural models (base / inverted)
    prepared in the SAME Sohncke space group.

Entries are sorted by International Tables (IT) space-group number.
Press ENTER to move to the NEXT page (after page 5, return to page 1).
Use [n]/[p] to move between pages, type the menu option number, or
'sg 19' to select a specific International Tables group number.
No group is preselected. Enter a menu option or a group number.

IMPORTANT: For BASE / INV you must prepare BOTH structure datasets
before running the script; ChiralBatchED does NOT invert coordinates,
transform symmetry operators, or create an inverted model automatically.
Check compatible settings, indexing, reflection sets and atom models.
The comparison is a computational aid, not an automatic validation of
absolute structure in every space group."""),
 'suffix1': ('FIRST STRUCTURE SUFFIX', '''Enter the FIRST filename suffix for the selected group(s).
Suggested: _P4132 for a P4132/P4332 enantiomorphic pair;
or _base for a base-versus-inverted Sohncke comparison.
Other suffixes are allowed, but both models must already exist.
The script checks actual .m50 filenames and rejects missing suffixes.
Positive z-score supports FIRST. The program matches .m50 files
using <same prefix><suffix>.m50.'''),
 'suffix2': ('SECOND STRUCTURE SUFFIX', '''Second suffix, e.g. _P4332 for an enantiomorphic pair, or
_INV for the inverted model of a Sohncke structure.
Both suffixes must be found on .m50 filenames sharing the same stem.
The two suffixes must differ. Integrated enantprob receives the FIRST .m83
and then the SECOND .m83 in exactly this order.
Negative z-score supports SECOND.'''),
 'crystals': ('CRYSTAL SELECTION', '''Select which conventional 3D ED crystals to process:
  all                all detected crystal folders
  12                 only cry12 / crs12
  12-46              all integers between 12 and 46 (inclusive)
  12,15,18-21        combine separate numbers with ranges
  12 15 18-21        spaces and semicolons are also accepted.
If a folder contains several independent matching pairs, all are included.
Incomplete pairs are ignored and reported.
Suffix checks are based on filenames only, NOT on crystallographic SG.
If you selected the wrong filename endings, use [s] to return directly
to FIRST suffix, or [0] to go back to SECOND suffix.'''),
 'notes': ('EXPERIMENT NOTES', '''Optional free-text comments about sample, acquisition conditions,
batch, detector, beam conditions or anything useful for reproducibility.
Enter one or more lines. Submit an empty line to finish.
[0] goes back and [i] opens this context-dependent Help panel.'''),
 'confirm': ('FINAL CONFIRMATION', '''Check the selected space-group comparison, crystal pairs, JANA2020 executable,
structure suffixes and output. JANA uses the original .m50 settings.
No scientific calculation is launched before you confirm.
Each run generates ONE Excel workbook in ChiralBatchED_Results.
It contains the Results/Paths worksheets, R-factor comparison, and a z-score chart.
An existing run is resumable after input fingerprint checks.
Technical resume state/logs are stored outside the output folder.
JANA refines in the original crystal folders and may update .m83/.ref.
When BASE / INV is selected, the two pre-prepared inverted models
must describe the same crystal in compatible settings.'''),
}


def norm(value: str) -> str:
    return ''.join(c for c in unicodedata.normalize('NFKD', value.strip().casefold())
                   if not unicodedata.combining(c))


def _alternate_help(topic: str) -> None:
    title, body = HELP.get(topic, ('INFO', 'No help is available for this item.'))
    lines = body.strip().splitlines()
    if ANSI and sys.stdout.isatty():
        sys.stdout.write('\x1b[?1049h'); sys.stdout.flush()
    try:
        page_size = max(6, shutil.get_terminal_size((110, 30)).lines - 9)
        pages = [lines[n:n+page_size] for n in range(0, len(lines), page_size)]
        for n, page in enumerate(pages):
            if ANSI and sys.stdout.isatty():
                sys.stdout.write('\x1b[H\x1b[2J'); sys.stdout.flush()
            section('INFO / ' + title)
            say()
            for line in page:
                say(tone('  ' + line, 'yellow' if line.startswith('WARNING') else 'silver'))
            say()
            builtins.input('Press ENTER for more...' if n < len(pages) - 1
                           else 'Press ENTER to return...')
    finally:
        if ANSI and sys.stdout.isatty():
            sys.stdout.write('\x1b[?1049l'); sys.stdout.flush()


def prompt(message: str, topic: str, *, allow_back: bool = True) -> str:
    while True:
        answer = builtins.input(message)
        if answer.strip() == '0' and allow_back:
            raise Back
        if answer.strip().lower() == 'i':
            _alternate_help(topic)
            continue
        return answer.strip()


def hints() -> None:
    say(tone('  [0] Back    [i] Info    [ENTER] Accept default', 'dim'))


def menu(title: str, options: list[str], topic: str, default: int = 1) -> int:
    """In-place cyan selection arrow, as in ChiralFramED Chiral Mirror."""
    def lines(selected: int) -> list[str]:
        result = ['', tone('  ' + title, 'white')]
        for idx, option in enumerate(options, 1):
            active = idx == selected
            result.append(tone('  ▸ ' if active else '    ',
                               'electric' if active else 'dim')
                          + tone(f'[{idx}] ', 'electric' if active else 'dim')
                          + tone(option, 'white' if active else 'silver'))
        result.append(tone('    [0] Back', 'dim'))
        result.append(tone('    [i] Info', 'dim'))
        return result

    original = lines(default)
    for line in original:
        say(line)
    available = (ANSI and sys.stdout.isatty()
                 and all(len(re.sub(r'\x1b\[[0-9;]*m', '', line))
                         < shutil.get_terminal_size((110, 30)).columns - 2
                         for line in original))
    while True:
        answer = prompt(f'  Select an option [{default}]: ', topic)
        if not answer:
            answer = str(default)
        if answer.isdigit() and 1 <= int(answer) <= len(options):
            chosen = int(answer)
            if available:
                # Prompt occupies one line; redraw arrow without accumulating
                # another copy of the whole menu for every choice.
                sys.stdout.write(f'\x1b[{len(original)+1}F')
                for line in lines(chosen):
                    sys.stdout.write('\x1b[2K'+line+'\n')
                sys.stdout.write('\x1b[2K'+tone(f'  Selected: [{chosen}]', 'cyan')+'\n')
                sys.stdout.flush()
            else:
                say(tone(f'  Selected: [{chosen}] {options[chosen-1]}', 'cyan'))
            return chosen
        state(f'Choose a number between 1 and {len(options)}.', 'yellow')
        available = False



def space_group_menu(default_key: str = DEFAULT_SPACE_GROUP.key) -> str:
    """Number-sorted, paginated menu of all 11 pairs + other 43 Sohncke SG.

    The menu number is 1..54, NOT the International Tables SG number.
    A user can also type 'sg 213' to choose by IT number.
    """
    choices = SPACE_GROUPS
    page_size = 13  # avoids scrolling a standard 25/30-row CMD terminal
    # The menu always starts on page one; ENTER is navigation, never selection.
    page = 0
    pages = (len(choices) + page_size - 1) // page_size
    while True:
        section('SPACE GROUP SELECTION / 65 SOHNCKE GROUPS')
        say(tone('  11 ENANTIOMORPHIC PAIRS  +  43 BASE / INVERTED MODEL COMPARISONS', 'cyan'))
        say(tone('  Sorted by International Tables space-group number.', 'dim'))
        say(tone(f'  Page {page + 1}/{pages}  |  Enter option [1-54] or "sg 213"', 'dim'))
        say()
        start = page * page_size
        for index in range(start, min(start + page_size, len(choices))):
            option = choices[index]
            say(tone(f'    [{index + 1:2d}] ', 'dim') + tone(option.description, 'silver'))
        say()
        say(tone('  [ENTER] Next page   [n] Next page   [p] Previous page   [0] Back   [i] Info', 'dim'))
        say(tone('  BASE / INV: both models must already be prepared; inversion is not automatic.', 'yellow'))
        answer = prompt('  Select group [ENTER = Next page]: ', 'spacegroup').strip().lower()
        if not answer or answer in ('n', 'next'):
            page = (page + 1) % pages
            continue
        if answer in ('p', 'prev', 'previous'):
            page = (page - 1) % pages
            continue
        sg_match = re.fullmatch(r'(?:sg|it|#)\s*(\d+)', answer)
        if sg_match:
            number = int(sg_match.group(1))
            options = [i for i, item in enumerate(choices) if number in
                       ((item.number1, item.number2) if item.is_pair else (item.number1,))]
            if not options:
                state(f'Space group No. {number} is not among the 65 Sohncke groups.', 'yellow')
                continue
            return choices[options[0]].key
        if answer.isdecimal() and 1 <= int(answer) <= len(choices):
            return choices[int(answer)-1].key
        state('Enter a menu number (1-54), "sg <IT number>", ENTER/n (next), p, 0 or i.', 'yellow')

def yes_no(question: str, topic: str, default: bool = True) -> bool:
    while True:
        answer = norm(prompt(f'  {question} [{"Y/n" if default else "y/N"}]: ', topic))
        if not answer:
            return default
        if answer in ('y', 'yes', '1'):
            return True
        if answer in ('n', 'no', 'false'):
            return False
        state('Answer yes or no.', 'yellow')


def saved_defaults() -> dict:
    """Keep public defaults on first use after v1.4; honor v1.5+ saved choices."""
    try:
        data = json.loads(SETTINGS_FILE.read_text(encoding='utf-8'))
        if not isinstance(data, dict) or data.get('settings_schema') != 2:
            return {}
        return data
    except (OSError, ValueError, TypeError):
        return {}


def save_defaults(config: dict) -> None:
    # Saved locally; no results, experimental notes or user data in source code.
    data = {key: config[key] for key in
            ('root', 'jana', 'spacegroup', 'suffix1', 'suffix2')}
    data['settings_schema'] = 2
    try:
        tmp = SETTINGS_FILE.with_name(SETTINGS_FILE.name + '.tmp')
        tmp.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding='utf-8')
        os.replace(tmp, SETTINGS_FILE)
    except OSError as exc:
        state(f'Cannot save path preferences: {exc}', 'yellow')


def ask_path(key: str, label: str, default: str, executable: bool) -> str:
    section('PATH / ' + label)
    hints()
    while True:
        raw = prompt(f'  {label} [{default}]: ', key)
        actual = Path((raw or default).strip('"\'')).expanduser()
        valid = actual.is_file() if executable else actual.is_dir()
        if valid:
            return str(actual.resolve())
        state('Invalid path. Select an existing ' + ('executable.' if executable else 'folder.'), 'yellow')


def parse_selection(query: str) -> set[int] | None:
    query = norm(query)
    if query in ('all', '*'):
        return None
    numbers = set()
    for token in re.split(r'[,;\s]+', query):
        if not token:
            continue
        match = re.fullmatch(r'(\d+)-(\d+)', token)
        if match:
            a, b = map(int, match.groups())
            if a > b:
                raise ValueError('Inverted crystal range: ' + token)
            if b-a > 100000:
                raise ValueError('Crystal range is too large.')
            numbers.update(range(a, b + 1))
        elif token.isdecimal():
            numbers.add(int(token))
        else:
            raise ValueError('Invalid crystal selection: ' + token)
    if not numbers:
        raise ValueError('Select one or more crystals, or all.')
    return numbers


@dataclass(frozen=True)
class Pair:
    crystal: str
    folder: Path
    first: str
    second: str

    @property
    def key(self) -> str:
        return str(self.folder.resolve()).casefold() + '|' + self.first.casefold() + '|' + self.second.casefold()


def validate_suffixes(first: str, second: str) -> None:
    if not all(re.fullmatch(r'_[A-Za-z0-9_-]+', x) for x in (first, second)):
        raise ValueError('Suffixes must start with _ and contain only letters/numbers/_/-.')
    if first.casefold() == second.casefold():
        raise ValueError('The two structure suffixes must be different.')


def discover(root: Path, selected: set[int] | None, first: str, second: str) -> tuple[list[Pair], list[str]]:
    """Discover customizable suffix pairs, including multiple pairs per crystal."""
    validate_suffixes(first, second)
    warnings = []
    pairs = []
    folders = sorted((p for p in root.rglob('*') if p.is_dir()
                      and re.fullmatch(r'(?:cry|crs)\d+', p.name, re.I)),
                     key=lambda p: (int(re.search(r'\d+', p.name).group()),
                                    str(p).casefold()))
    for folder in folders:
        number = int(re.search(r'\d+', folder.name).group())
        if selected is not None and number not in selected:
            continue
        grouped: dict[str, dict[str, str]] = {}
        for file in folder.iterdir():
            if not file.is_file() or file.suffix.casefold() != '.m50':
                continue
            for suffix, slot in ((first, '1'), (second, '2')):
                if file.stem.casefold().endswith(suffix.casefold()):
                    prefix = file.stem[:-len(suffix)]
                    if prefix:
                        grouped.setdefault(prefix.casefold(), {})[slot] = file.stem
        complete = 0
        for _, found in sorted(grouped.items()):
            if '1' in found and '2' in found:
                pairs.append(Pair(folder.name, folder, found['1'], found['2']))
                complete += 1
            else:
                warnings.append(f'{folder}: incomplete pair {found}')
        if not complete:
            warnings.append(f'{folder}: no complete {first}/{second} .m50 pair')
    return pairs, warnings



def audit_filename_suffixes(root: Path, first: str, second: str,
                            selected: set[int] | None = None) -> dict:
    """Inspect original .m50 filenames WITHOUT changing data or running JANA.

    Counts refer only to files inside cryNN/crsNN folders; compatible pairs
    must share exactly the same prefix before the chosen suffixes. This is
    filename validation, not a crystallographic test of the true space group.
    """
    from collections import Counter
    endings = Counter()
    first_files: list[str] = []
    second_files: list[str] = []
    complete_pairs = 0
    for folder in root.rglob('*'):
        if not folder.is_dir():
            continue
        match = re.fullmatch(r'(?:cry|crs)(\d+)', folder.name, re.I)
        if match is None or (selected is not None and int(match.group(1)) not in selected):
            continue
        groups: dict[str, set[str]] = {}
        for file in folder.iterdir():
            if not file.is_file() or file.suffix.casefold() != '.m50':
                continue
            stem = file.stem
            ending = re.search(r'(_[^_]+)$', stem)
            if ending:
                endings[ending.group(1)] += 1
            for suffix, slot, examples in ((first, '1', first_files),
                                           (second, '2', second_files)):
                if stem.casefold().endswith(suffix.casefold()):
                    prefix = stem[:-len(suffix)]
                    if prefix:  # same requirement as discover()
                        examples.append(f'{folder.name}/{file.name}')
                        groups.setdefault(prefix.casefold(), set()).add(slot)
        complete_pairs += sum({'1', '2'} <= found for found in groups.values())
    return {
        'first': len(first_files), 'second': len(second_files),
        'first_examples': first_files[:2], 'second_examples': second_files[:2],
        'pairs': complete_pairs, 'endings': endings.most_common(8),
    }


def show_filename_audit(audit: dict, first: str, second: str, *, samples: bool = True) -> None:
    """Make each actual suffix match explicit in Crystal Discovery."""
    for label, suffix, key, color in (
        ('FIRST suffix', first, 'first', 'blue'),
        ('SECOND suffix', second, 'second', 'red'),
    ):
        count = audit[key]
        marker = '✓' if count else '✗'
        status = f'{count} matching .m50 file(s)' if count else 'NOT FOUND (0 .m50 files)'
        say('  ' + tone(marker, 'green' if count else 'red') + ' '
            + tone(f'{label} {suffix}', color) + ': '
            + tone(status, 'green' if count else 'red'))
        if samples and audit[key + '_examples']:
            say(tone('      e.g. ' + ', '.join(audit[key + '_examples']), 'dim'))
    field('Complete matching .m50 pairs', audit['pairs'],
          'green' if audit['pairs'] else 'yellow')
    if audit['pairs'] == 0:
        endings = audit['endings']
        if endings:
            say(tone('  Detected filename endings: ' + ', '.join(
                f'{name} ({n})' for name, n in endings), 'yellow'))
        state('Selected space group suggests defaults; it does not rename your files.', 'yellow')
        state('Filename matching does NOT verify the actual crystallographic space group.', 'yellow')

def available_crystals(root: Path) -> list[int]:
    return sorted({int(re.search(r'\d+', p.name).group()) for p in root.rglob('*')
                   if p.is_dir() and re.fullmatch(r'(cry|crs)\d+', p.name, re.I)})


def collect_notes() -> str:
    say(tone('  Optional notes (blank line to finish; [0] Back, [i] Info).', 'dim'))
    lines = []
    while True:
        answer = prompt('  Note > ', 'notes')
        if not answer:
            break
        lines.append(answer)
    return '\n'.join(lines)


def wizard() -> tuple[dict, list[Pair], list[str]]:
    defaults = saved_defaults()
    state_values = {}
    position = 0

    def steps() -> list[str]:
        # One uninterrupted flow: no processing modes or cycle selection.
        return ['root', 'jana', 'spacegroup', 'suffix1', 'suffix2',
                'crystals', 'notes', 'confirm']

    def read_step(step: str):
        if step in ('root', 'jana'):
            # Publication-safe defaults, never overridden by an old local settings
            # file (which may contain the developer's personal Windows paths).
            # Users can still enter their own real paths when running the wizard.
            choices = {
                'root': ('Working directory', ROOT_DEFAULT, False),
                'jana': ('JANA2020 executable', JANA_DEFAULT, True),
            }
            return ask_path(step, *choices[step])
        if step == 'spacegroup':
            return space_group_menu(defaults.get('spacegroup', DEFAULT_SPACE_GROUP.key))
        if step in ('suffix1', 'suffix2'):
            other = state_values.get('suffix1', SUFFIX_1)
            # The selected crystallographic group sets BOTH initial suggestions.
            # Previous suffix choices must never shadow these suggestions.
            suggestions = recommended_suffixes(state_values)
            suggested = suggestions[0] if step == 'suffix1' else suggestions[1]
            section('STRUCTURAL MODEL / ' + ('FIRST' if step == 'suffix1' else 'SECOND'))
            say(tone('  Suffixes must match existing .m50 filenames in cryNN/crsNN folders.', 'dim'))
            hints()
            root = Path(state_values['root'])
            while True:
                s = prompt(f'  {"FIRST" if step == "suffix1" else "SECOND"} suffix [{suggested}]: ',
                           step) or suggested
                try:
                    if step == 'suffix2':
                        validate_suffixes(other, s)
                    elif not re.fullmatch(r'_[A-Za-z0-9_-]+', s):
                        raise ValueError('The suffix must begin with _, e.g. _P4132 or _base.')
                except ValueError as exc:
                    state(str(exc), 'yellow')
                    continue
                audit = audit_filename_suffixes(root,
                                                other if step == 'suffix2' else s,
                                                s if step == 'suffix2' else '')
                if step == 'suffix1':
                    if audit['first']:
                        state(f'FIRST suffix {s}: found {audit["first"]} matching .m50 file(s).', 'green')
                        return s
                    state(f'FIRST suffix {s}: NOT FOUND in any cryNN/crsNN .m50 filename.', 'red')
                else:
                    show_filename_audit(audit, other, s)
                    if audit['pairs']:
                        state(f'Validated {audit["pairs"]} complete filename pair(s).', 'green')
                        return s
                    state('No complete pairs with these suffixes. Correct SECOND or [0] Back to FIRST.', 'red')
                if audit['endings'] and step == 'suffix1':
                    say(tone('  Detected filename endings: ' + ', '.join(
                        f'{name} ({count})' for name, count in audit['endings']), 'yellow'))
                state('Space-group choice supplies suggested names, not the names of real files.', 'yellow')
        if step == 'crystals':
            section('3D ED / CRYSTAL DISCOVERY')
            root = Path(state_values['root'])
            choices = available_crystals(root)
            field('Crystal folder numbers found', len(choices), 'cyan')
            field('Examples', ', '.join(map(str, choices[:15])) + (' ...' if len(choices) > 15 else ''))
            suffix1 = state_values['suffix1']
            suffix2 = state_values['suffix2']
            say(tone('  CHECKING ACTUAL .m50 FILENAMES (ALL CRYSTALS)', 'cyan'))
            audit_all = audit_filename_suffixes(root, suffix1, suffix2)
            show_filename_audit(audit_all, suffix1, suffix2)
            say(tone('  This checks suffixes and common stems, not crystallographic symmetry.', 'dim'))
            say(tone('  [s] Change both suffixes    [0] Back    [i] Info', 'dim'))
            while True:
                raw = prompt('  Crystals to process [all]: ', 'crystals') or 'all'
                if raw.casefold() in ('s', 'suffix', 'suffixes'):
                    raise RecheckSuffixes()
                try:
                    selected = parse_selection(raw)
                    pairs, warnings = discover(root, selected, suffix1, suffix2)
                    audit_selected = audit_filename_suffixes(root, suffix1, suffix2, selected)
                    say(tone('  CHECKING SELECTED CRYSTAL .m50 FILENAMES', 'cyan'))
                    show_filename_audit(audit_selected, suffix1, suffix2)
                    if not pairs:
                        state('No complete pairs in selected crystals. Try different crystal numbers,', 'yellow')
                        state('use [s] to edit suffixes, or [0] Back to SECOND suffix.', 'yellow')
                        continue
                    field('Complete pairs found', len(pairs), 'green')
                    for item in pairs[:12]:
                        say('    ' + tone(item.crystal, 'cyan') + ': '
                            + tone(item.first, 'blue') + '  ↔  ' + tone(item.second, 'red'))
                    if len(pairs) > 12:
                        say(tone(f'    ... plus {len(pairs) - 12} more pairs', 'dim'))
                    for warning in warnings[:5]:
                        say(tone('    ! ' + warning, 'yellow'))
                    return raw
                except ValueError as exc:
                    state(str(exc), 'yellow')
        if step == 'notes':
            section('EXPERIMENT NOTES')
            return collect_notes()
        if step == 'confirm':
            root = Path(state_values['root'])
            suff1, suff2 = state_values.get('suffix1', SUFFIX_1), state_values.get('suffix2', SUFFIX_2)
            pairs, warnings = discover(root, parse_selection(state_values['crystals']), suff1, suff2)
            section('FINAL REFINEMENT CONFIGURATION')
            field('Program', f'{APP} v{PUBLIC_VERSION}', 'cyan')
            field('Working directory', root)
            field('JANA2020', state_values['jana'])
            field('enantprob', 'Integrated Python engine')
            field('Z-score', Z_SCORE_METHOD)
            sg = group_from_config(state_values)
            field('Space-group comparison',
                  (f'{sg.symbol1} (No. {sg.number1}) / {sg.symbol2} (No. {sg.number2})'
                   if sg.is_pair else f'{sg.symbol1} (No. {sg.number1}): BASE / INV'), 'cyan')
            field('Structure order', f'{sg.labels[0]} FIRST → {sg.labels[1]} SECOND')
            field('File suffixes', f'{suff1} FIRST → {suff2} SECOND')
            field('Selected crystal pairs', len(pairs), 'cyan')
            field('Planned JANA refinements', 2 * len(pairs), 'cyan')
            field('Planned enantprob comparisons', len(pairs), 'cyan')
            field('Refinement parameters', 'Original .m50 (unchanged)', 'green')
            field('Output', 'One Excel workbook (Results + Paths)', 'green')
            field('Notes', state_values.get('notes') or 'No notes')
            say()
            if not sg.is_pair:
                say(tone('  NOTE: BASE / INV input datasets must be pre-prepared by the user.', 'yellow'))
                say(tone('  The program does NOT invert structure coordinates automatically.', 'yellow'))
            say(tone('  NOTE: JANA refines directly in the original crystal folders.', 'yellow'))
            say(tone('  Existing .m83 / .ref outputs may be updated; new outputs are archived.', 'yellow'))
            say(tone('  All scientific files remain unchanged until confirmation.', 'dim'))
            hints()
            approved = yes_no('Proceed with this configuration?', 'confirm', True)
            if not approved:
                raise Cancel('Batch analysis cancelled at confirmation.')
            return True
        raise ValueError('Unknown wizard step: ' + step)

    while True:
        seq = steps()
        position = min(position, len(seq)-1)
        step = seq[position]
        try:
            answer = read_step(step)
        except RecheckSuffixes:
            # Return to the FIRST suffix and clear any dependent configuration.
            position = seq.index('suffix1')
            for old in list(state_values):
                if old not in seq[:position]:
                    del state_values[old]
            continue
        except Back:
            if position == 0:
                state('Already at the first step. Ctrl+C to cancel.', 'yellow')
            else:
                position -= 1
            continue
        # Changing a decision invalidates later choices (including dynamic branches).
        for old in list(state_values):
            if old not in seq[:position]:
                del state_values[old]
        state_values[step] = answer
        if step == 'confirm':
            break
        position += 1

    config = dict(state_values)
    config['suffix1'] = config.get('suffix1', SUFFIX_1)
    config['suffix2'] = config.get('suffix2', SUFFIX_2)
    group_from_config(config)  # reject missing/unsupported choices before running
    pairs, warnings = discover(Path(config['root']), parse_selection(config['crystals']),
                               config['suffix1'], config['suffix2'])
    save_defaults(config)
    return config, pairs, warnings


def read_text(path: Path) -> tuple[str, str]:
    data = path.read_bytes()
    for encoding in ENCODINGS:
        try:
            return data.decode(encoding), encoding
        except UnicodeDecodeError:
            pass
    return data.decode('latin1'), 'latin1'


def jana_run(jana: Path, pair: Pair, base: str, folder_log: Path) -> tuple[str, float]:
    """Run JANA with the original .m50 settings, without editing that file."""
    begin = time.monotonic()
    # Retain the established JANA batch invocation and files for traceability.
    batch = pair.folder / f'__ChiralBatchED_batch_{base}.txt'
    batch.write_text(f'.File->Structure->Open\n{base}\n.Run->Refine\n.End->Close\n',
                     encoding='ascii')
    try:
        proc = subprocess.run([str(jana), base, '@'+batch.name], cwd=pair.folder,
                              input=b'', capture_output=True,
                              timeout=TIMEOUT_JANA, check=False)
    except subprocess.TimeoutExpired as exc:
        raise RuntimeError(f'JANA timeout ({TIMEOUT_JANA}s) refining {base}.') from exc
    stdout = proc.stdout.decode('cp1252', errors='replace')
    stderr = proc.stderr.decode('cp1252', errors='replace')
    combined = stdout + '\n' + stderr
    (folder_log / f'jana_{base}.txt').write_text(combined, encoding='utf-8-sig')
    if proc.returncode != 0:
        raise RuntimeError(f'JANA exited {proc.returncode} on {base}: {combined[-800:]}')
    return combined, time.monotonic() - begin




# --- Integrated enantprob: without probwrong correction ------------------------------
# Adapted from the supplied Python port of enantprob.f90.
# Matching, filtering and vote counting are retained from the supplied code.
# The worker returns exact numerical results and retains the human-readable log.
FOBS_TOL = 1.0e-4        # Fobs must be identical in both files
OBS_CUTOFF = -100.0      # reflections with Fobs/sigma below this level are ignored


class InputError(Exception):
    pass


@dataclass
class Refl:
    hkl: tuple
    block: int
    frame: int
    Fcalc: float      # intensities Icalc, Iobs, sigma(Iobs)
    Fobs: float
    sigma: float
    FcalcF: float     # amplitudes |Fcalc|, |Fobs|, sigma(|Fobs|) from Jana
    FobsF: float
    sigmaF: float
    obs: bool         # reflection flagged as observed ('o') by Jana


def fnum(s, conv):
    """Fortran-style read of a fixed-width numeric field: blank = 0."""
    s = s.strip()
    return conv(s.replace('D', 'E').replace('d', 'e')) if s else conv('0')


# ----------------------------------------------------------------------------
# Input
# ----------------------------------------------------------------------------
def read_m83(filename):
    """Reads all reflections from a Jana *.m83 file. Lines starting with 'Block' and
    blank lines are skipped. The last field of each line is 'frame' or 'frame%block'
    (block defaults to 1). Format: (3i4,3e15.0,1x,a1,5x,10x,3f10.0)."""
    try:
        with open(filename, 'r', errors='replace') as fh:
            lines = fh.read().splitlines()
    except OSError:
        print(f' Error: cannot open file {filename}.')
        raise InputError
    refl = []
    for lineno, raw in enumerate(lines, 1):
        line = raw.replace('\r', ' ')[:512]
        if not line.strip() or line[0:5] == 'Block':
            continue
        p = line.ljust(104)
        try:
            hkl = (fnum(p[0:4], int), fnum(p[4:8], int), fnum(p[8:12], int))
            r = Refl(hkl=hkl, block=1, frame=0,
                     Fcalc=fnum(p[12:27], float), Fobs=fnum(p[27:42], float), sigma=fnum(p[42:57], float),
                     FobsF=fnum(p[74:84], float), FcalcF=fnum(p[84:94], float), sigmaF=fnum(p[94:104], float),
                     obs=(p[58] == 'o'))
            tag = line.rstrip().split(' ')[-1]
            if '%' in tag:
                fr, bl = tag.split('%', 1)
                r.frame, r.block = int(fr), int(bl)
            else:
                r.frame = int(tag)
            if r.block < 1 or r.frame < 1:
                raise ValueError
        except ValueError:
            print(f' Error: cannot interpret line in file {filename} (line {lineno}):')
            print(line.rstrip())
            raise InputError
        refl.append(r)
    print(f' Reflections read from file {filename}: {len(refl)}')
    return refl


def read_cell(filename):
    """Unit cell (a, b, c, alpha, beta, gamma) from the 'cell' line of a Jana *.m50 file."""
    try:
        with open(filename, 'r', errors='replace') as fh:
            for line in fh:
                if line[0:4] == 'cell':
                    try:
                        return [float(x) for x in line[4:].replace(',', ' ').split()[:6]]
                    except ValueError:
                        return None
    except OSError:
        pass
    return None


def reciprocal_metric(cell):
    """Reciprocal metric tensor G* = G^-1 from the direct cell parameters."""
    a, b, c = cell[0:3]
    ca, cb, cg = (math.cos(math.radians(x)) for x in cell[3:6])
    G = [[a * a, a * b * cg, a * c * cb], [a * b * cg, b * b, b * c * ca], [a * c * cb, b * c * ca, c * c]]
    adj = [[G[1][1] * G[2][2] - G[1][2] * G[2][1], G[0][2] * G[2][1] - G[0][1] * G[2][2], G[0][1] * G[1][2] - G[0][2] * G[1][1]],
           [G[1][2] * G[2][0] - G[1][0] * G[2][2], G[0][0] * G[2][2] - G[0][2] * G[2][0], G[0][2] * G[1][0] - G[0][0] * G[1][2]],
           [G[1][0] * G[2][1] - G[1][1] * G[2][0], G[0][1] * G[2][0] - G[0][0] * G[2][1], G[0][0] * G[1][1] - G[0][1] * G[1][0]]]
    det = G[0][0] * adj[0][0] + G[0][1] * adj[1][0] + G[0][2] * adj[2][0]
    return [[x / det for x in row] for row in adj]


def glen(hkl, Gs):
    """Length of the reciprocal vector hkl, i.e. 1/d."""
    return math.sqrt(sum(hkl[i] * Gs[i][j] * hkl[j] for i in range(3) for j in range(3)))


def print_resolution(refl, Gs):
    if refl:
        print(f' Maximum resolution 1/d (1/Angstrom):{max(glen(r.hkl, Gs) for r in refl):8.4f}')


def m50_name(m83):
    """jobname.m83 -> jobname.m50"""
    p = m83.rfind('.')
    if p <= max(m83.rfind('/'), m83.rfind('\\')):
        p = len(m83.rstrip())
    return m83[:p] + '.m50'


# ----------------------------------------------------------------------------
# Reflection matching
# ----------------------------------------------------------------------------
def key_index(refl):
    """Dictionary key (block, frame, h, k, l) -> list of indices in file order."""
    idx = {}
    for i, r in enumerate(refl):
        idx.setdefault((r.block, r.frame) + r.hkl, []).append(i)
    return idx


def find_match(r, other, idx):
    """Index of the reflection in 'other' with the same key as r and identical Fobs
    (or None), and whether at least the key (block, frame, hkl) was found."""
    cand = idx.get((r.block, r.frame) + r.hkl)
    if not cand:
        return None, False
    for j in cand:
        if abs(other[j].Fobs - r.Fobs) < FOBS_TOL:
            return j, True
    return None, True


def report_mismatch(nmiss1, nmiss2, nfobs1, nfobs2):
    if nmiss1 == 0 and nmiss2 == 0:
        return
    print(f' {nmiss1:8d} reflections from file 1 do not have an equivalent in file 2.')
    print(f' {nmiss2:8d} reflections from file 2 do not have an equivalent in file 1.')
    print(' A reflection is considered common only if hkl, block and frame number match')
    print(' AND Fobs is identical in both files.')
    print(f"{' Reason for the mismatch:':<40}{'file 1':>10}{'file 2':>10}")
    print(f"{'   hkl/block/frame not found:':<40}{nmiss1 - nfobs1:10d}{nmiss2 - nfobs2:10d}")
    print(f"{'   hkl/block/frame found, Fobs differs:':<40}{nfobs1:10d}{nfobs2:10d}")
    if nfobs1 > 0 or nfobs2 > 0:
        print(' WARNING: Fobs differs between the files. Both models should be refined against')
        print('          identical observed data (only Fcalc should differ). Check the refinements.')


def zvalue(n1, n2):
    """Signed z-score without probwrong correction; None when there are no non-tied votes."""
    n = n1 + n2
    return (n1 - n2) / math.sqrt(n) if n else None


def prob1(z):
    """Normal cumulative probability, Phi(z), as in the supplied program."""
    return 0.5 * math.erfc(-z / math.sqrt(2.0))


def print_row(label, n1, n2):
    s = f'{label}{n1+n2:11d}{n1:15d}{n2:15d}'
    z = zvalue(n1, n2)
    if z is None:
        s += '       n/a'
    else:
        s += f'{z:10.3f}{prob1(z):11.6f}'
    print(s)


def zscore(file1, file2, full):
    cell = read_cell(m50_name(file1))
    Gs = None
    if cell is not None and len(cell) == 6:
        print(' Unit cell parameters:' + ''.join(f'{x:9.4f}' for x in cell[:3]) + ''.join(f'{x:8.3f}' for x in cell[3:]))
        Gs = reciprocal_metric(cell)
    else:
        print(f' Warning: unit cell not found in {m50_name(file1)}, the resolution will not be reported.')

    refl1 = read_m83(file1)
    if Gs:
        print_resolution(refl1, Gs)
    refl2 = read_m83(file2)
    if Gs:
        print_resolution(refl2, Gs)

    # A reflection is common to both files if block, frame and hkl match AND Fobs is identical.
    idx1, idx2 = key_index(refl1), key_index(refl2)
    match1 = []
    nmiss1 = nfobs1 = 0
    for r in refl1:
        j, keyfound = find_match(r, refl2, idx2)
        match1.append(j)
        if j is None:
            nmiss1 += 1
            nfobs1 += keyfound
    nmiss2 = nfobs2 = 0
    for r in refl2:
        j, keyfound = find_match(r, refl1, idx1)
        if j is None:
            nmiss2 += 1
            nfobs2 += keyfound
    report_mismatch(nmiss1, nmiss2, nfobs1, nfobs2)
    print(' ')

    if all(j is None for j in match1):
        print(' Error: the two files have no reflections in common.')
        raise InputError
    for i, r in enumerate(refl1):
        if match1[i] is not None and r.sigma != 0.0 and r.Fobs / r.sigma < OBS_CUTOFF:
            match1[i] = None
    pairs = [(r, refl2[j]) for r, j in zip(refl1, match1) if j is not None]
    if not pairs:
        print(' Error: no common reflections remain after filtering.')
        raise InputError

    nblocks = max(r.block for r, _ in pairs)
    votes = {}
    totals = {b: [0, 0] for b in range(1, nblocks + 1)}
    for r1, r2 in pairs:
        d1, d2 = abs(r1.Fcalc - r1.Fobs), abs(r2.Fcalc - r1.Fobs)
        if d1 < d2:
            k = 0
        elif d2 < d1:
            k = 1
        else:
            continue
        votes.setdefault((r1.block, r1.frame), [0, 0])[k] += 1
        totals[r1.block][k] += 1

    print('Z-score (without probwrong correction):')
    print('  Block    Total | better for 1 | better for 2 | z-score |  prob(1)')
    for b, (n1, n2) in totals.items():
        print_row(f'{b:5d}', n1, n2)
    combined = tuple(sum(count[k] for count in totals.values()) for k in (0, 1))
    if nblocks > 1:
        print_row('Comb.', *combined)
    print(' ')

    if full:
        print('Per-frame statistics')
        print('  Block  Frame    Total | better for 1 | better for 2 | z-score |  prob(1)')
        for (b, f), (n1, n2) in sorted(votes.items()):
            print_row(f'{b:7d}{f:7d}', n1, n2)
        print(' ')
    z = zvalue(*combined)
    if z is None:
        print(' Error: no non-tied votes; z-score is undefined.')
        raise InputError
    return {'z': z, 'total_reflections': sum(combined),
            'better_first': combined[0], 'better_second': combined[1]}


_ENANTPROB_WORKER = '--internal-enantprob'
_ENANTPROB_RESULT = 'CHIRALBATCHED_RESULT_JSON: '
Z_SCORE_METHOD = 'Without probwrong correction'


def _enantprob_worker(argv: list[str]) -> int:
    if len(argv) != 2:
        print(' Error: expected two .m83 files.')
        return 2
    try:
        result = zscore(argv[0], argv[1], False)
        print(_ENANTPROB_RESULT + json.dumps(result, allow_nan=False))
        return 0
    except InputError:
        return 1
    except Exception:
        traceback.print_exc()
        return 1


def enantprob_run(pair: Pair, folder_log: Path) -> str:
    first = pair.first + '.m83'
    second = pair.second + '.m83'
    for name in (first, second):
        if not (pair.folder/name).is_file():
            raise FileNotFoundError(f'Missing {name} after JANA refinement.')
    command = [sys.executable, str(Path(__file__).resolve()), _ENANTPROB_WORKER, first, second]
    try:
        proc = subprocess.run(command, cwd=pair.folder,
                              input=b'', capture_output=True,
                              env={**os.environ, 'PYTHONIOENCODING': 'utf-8'},
                              timeout=TIMEOUT_ENANTPROB, check=False)
    except subprocess.TimeoutExpired as exc:
        raise RuntimeError(f'enantprob timeout ({TIMEOUT_ENANTPROB}s).') from exc
    output = proc.stdout.decode('utf-8', errors='replace') + '\n' + proc.stderr.decode('utf-8', errors='replace')
    name = f'enantprob_{pair.first}_vs_{pair.second}.txt'
    original_text = ('FIRST: ' + first + '\nSECOND: ' + second + '\n'
                     + 'ENGINE: Integrated enantprob / Z-score (without probwrong correction)'
                     + '\nCOMMAND: ' + subprocess.list2cmdline(command)
                     + '\n\n' + output)
    (pair.folder/name).write_text(original_text, encoding='utf-8-sig')
    (folder_log/name).write_text(original_text, encoding='utf-8-sig')
    if proc.returncode != 0:
        raise RuntimeError(f'enantprob exited {proc.returncode}. Check {name}.')
    return output


def enantprob_values(output: str) -> tuple[float, int, int, int]:
    """Read the worker's exact combined result, without rounding the z-score."""
    lines = [line[len(_ENANTPROB_RESULT):] for line in output.splitlines()
             if line.startswith(_ENANTPROB_RESULT)]
    if len(lines) != 1:
        raise ValueError('Missing or ambiguous integrated enantprob result.')
    result = json.loads(lines[0])
    z, n, b1, b2 = (result[k] for k in ('z', 'total_reflections', 'better_first', 'better_second'))
    if (not all(type(x) is int for x in (n, b1, b2)) or n <= 0 or
            min(b1, b2) < 0 or b1 + b2 != n or not math.isfinite(z) or
            not math.isclose(z, (b1-b2)/math.sqrt(n), rel_tol=1e-12, abs_tol=1e-12)):
        raise ValueError('Invalid z-score result.')
    return z, n, b1, b2


def digest(path: Path) -> dict:
    """Full SHA-256 on regular files up to 8 MiB; sampled beyond that."""
    size = path.stat().st_size
    hash_ = hashlib.sha256()
    with path.open('rb') as src:
        if size <= 8*1024*1024:
            while True:
                buffer = src.read(1024*1024)
                if not buffer:
                    break
                hash_.update(buffer)
            mode = 'sha256-full'
        else:
            hash_.update(str(size).encode())
            for offset in (0, max(0, size//2-65536), max(0, size-131072)):
                src.seek(offset)
                hash_.update(src.read(131072))
            mode = 'sha256-sampled'
    return {'size': size, 'mode': mode, 'sha256': hash_.hexdigest()}


def input_fingerprints(pairs: list[Pair], root: Path) -> dict:
    result = {}
    for pair in pairs:
        for base in (pair.first, pair.second):
            for extension in INPUT_EXTENSIONS:
                path = pair.folder/(base+extension)
                if path.is_file():
                    result[str(path.relative_to(root))] = digest(path)
    return result


def settings_fingerprint(config: dict, pairs: list[Pair]) -> dict:
    root = Path(config['root'])
    return {
        'schema': 4,
        'scientific': {
            'root': str(root.resolve()),
            'spacegroup': config['spacegroup'],
            'suffix1': config['suffix1'], 'suffix2': config['suffix2'],
            'pair_keys': [pair.key for pair in pairs],
            'input_fingerprints': input_fingerprints(pairs, root),
            'executables': {'jana': digest(Path(config['jana']))},
            'z_score_method': Z_SCORE_METHOD,
            'integrated_engine': digest(Path(__file__).resolve()),
        },
    }


def atom_json(path: Path, payload: dict) -> None:
    pending = path.with_suffix(path.suffix+'.tmp')
    with pending.open('w', encoding='utf-8') as handle:
        json.dump(payload, handle, indent=2, ensure_ascii=False, sort_keys=True)
        handle.write('\n'); handle.flush(); os.fsync(handle.fileno())
    os.replace(pending, path)


def new_run_dir(parent: Path) -> Path:
    parent.mkdir(exist_ok=True)
    timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
    run = parent / f'Run_{timestamp}'
    n = 2
    while run.exists():
        run = parent / f'Run_{timestamp}_{n}'
        n += 1
    run.mkdir()
    return run


def internal_run_dir(run: Path) -> Path:
    """Keep only the user-facing Excel in a run output folder.

    Resume manifest, archive and diagnostics are stored in ~/.chiralbatched_runs.
    """
    key = hashlib.sha256(str(run.resolve()).casefold().encode('utf-8')).hexdigest()[:32]
    return STATE_BASE/key


def choose_run(root: Path, config: dict, pairs: list[Pair], signature: dict) -> tuple[Path, dict]:
    parent = root/RUNS_FOLDER
    old_runs = sorted((p for p in parent.glob('Run_*') if p.is_dir()),
                      reverse=True) if parent.exists() else []
    eligible = []
    for run in old_runs:
        file = internal_run_dir(run)/MANIFEST_FILE
        if not file.is_file():
            continue
        try:
            saved = json.loads(file.read_text(encoding='utf-8'))
            if saved.get('signature') == signature:
                eligible.append((run, saved))
        except (OSError, ValueError):
            continue
    if eligible:
        section('RESUME CHECK / COMPATIBLE STUDY FOUND')
        folder, previous = eligible[0]
        field('Existing matching run', folder, 'cyan')
        field('Previously completed pairs',
              sum(1 for x in previous.get('results', {}).values()
                  if x.get('status') == 'OK'), 'green')
        say(tone('  Input datasets, .m50, requested settings and engine fingerprints match.', 'green'))
        if yes_no('Resume this run and skip verified completed pairs?', 'confirm', True):
            return folder, previous
        say(tone('  Previous run will be preserved. A NEW run will be created.', 'dim'))
    elif old_runs:
        section('RESUME CHECK / PREVIOUS RUNS FOUND')
        field('Existing runs', len(old_runs), 'cyan')
        say(tone('  No run matches current inputs and refinement settings exactly.', 'yellow'))
        say(tone('  Existing run manifests will NOT be reused or overwritten.', 'dim'))
    run = new_run_dir(parent)
    manifest = {
        'version': VERSION,
        'app': APP,
        'created_at': datetime.now().isoformat(timespec='seconds'),
        'signature': signature,
        'selected': [{'crystal': pair.crystal, 'folder': str(pair.folder),
                      'first': pair.first, 'second': pair.second, 'key': pair.key}
                     for pair in pairs],
        'notes': config.get('notes', ''),
        'results': {},
    }
    internal_run_dir(run).mkdir(parents=True, exist_ok=True)
    atom_json(internal_run_dir(run)/MANIFEST_FILE, manifest)
    return run, manifest


def _output_fingerprint(pair: Pair) -> dict:
    found = {}
    for base in (pair.first, pair.second):
        for ext in ('.m83', '.ref'):
            file = pair.folder/(base+ext)
            if file.is_file():
                found[file.name] = digest(file)
    name = f'enantprob_{pair.first}_vs_{pair.second}.txt'
    file = pair.folder/name
    if file.is_file():
        found[file.name] = digest(file)
    return found


def _can_skip(pair: Pair, record: dict) -> bool:
    if record.get('status') != 'OK' or not record.get('output_fingerprints'):
        return False
    return record['output_fingerprints'] == _output_fingerprint(pair)


def _archive_outputs(pair: Pair, output_dir: Path) -> None:
    """Store all important produced files under the unique run folder."""
    for base in (pair.first, pair.second):
        for extension in ('.m83', '.ref'):
            source = pair.folder/(base+extension)
            if source.is_file():
                shutil.copy2(source, output_dir/source.name)


def _run_one(config: dict, pair: Pair, log_dir: Path, on_step=None) -> dict:
    log_dir.mkdir(parents=True, exist_ok=True)
    began = time.monotonic()
    durations = {}
    for base in (pair.first, pair.second):
        m83 = pair.folder/(base+'.m83')
        before = digest(m83) if m83.is_file() else None
        # Refuse stale .m83 outputs if JANA neither changed bytes nor file time.
        prev_mtime = m83.stat().st_mtime_ns if m83.is_file() else None
        _, durations[base] = jana_run(Path(config['jana']), pair, base, log_dir)
        if not m83.is_file():
            raise RuntimeError(f'JANA did not produce {m83.name}.')
        if before is not None and digest(m83) == before and m83.stat().st_mtime_ns == prev_mtime:
            raise RuntimeError(f'JANA did not update {m83.name}; stale result refused.')
        if on_step:
            on_step(1 if base == pair.first else 2)
    output = enantprob_run(pair, log_dir)
    if on_step:
        on_step(3)
    z, n, b1, b2 = enantprob_values(output)
    _archive_outputs(pair, log_dir)
    labels = labels_from_config(config)
    favorite = labels[0] if z > 0 else labels[1] if z < 0 else 'Undetermined'
    return {
        'status': 'OK', 'crystal': pair.crystal,
        'first': pair.first, 'second': pair.second,
        'enantiomorph': favorite,
        'z': z, 'total_reflections': n,
        'better_first': b1, 'better_second': b2,
        'elapsed_seconds': round(time.monotonic()-began, 2),
        'jana_first_seconds': round(durations[pair.first], 2),
        'jana_second_seconds': round(durations[pair.second], 2),
        'output_fingerprints': _output_fingerprint(pair),
        'saved_at': datetime.now().isoformat(timespec='seconds'),
    }


def read_ref_factors(m83: Path) -> dict[str, float | None]:
    ref = m83.with_suffix('.ref')
    labels = ('Robs', 'wRobs', 'Rall', 'wRall')
    values = dict.fromkeys(labels)
    if not ref.is_file():
        print(f'  WARNING: missing {ref.name}; R factors unavailable')
        return values
    content = read_text(ref)[0]
    windows = re.split(r'Last\s+screen\s+information\s+window\s*:', content, flags=re.I)
    if len(windows) < 2:
        print(f'  WARNING: {ref.name} has no Last screen information window')
        return values
    # Search backward from last window. Only the R(obs)= ... wR(all)= ... line.
    number = r'([+-]?\d+(?:[.,]\d+)?)'
    expression = re.compile(r'(?<!\w)R\s*\(\s*obs\s*\)\s*=\s*' + number +
                            r'\s+wR\s*\(\s*obs\s*\)\s*=\s*' + number +
                            r'\s+R\s*\(\s*all\s*\)\s*=\s*' + number +
                            r'\s+wR\s*\(\s*all\s*\)\s*=\s*' + number, re.I)
    for window in reversed(windows[1:]):
        match = expression.search(window)
        if match:
            return dict(zip(labels, (float(v.replace(',', '.')) for v in match.groups())))
    print(f'  WARNING: {ref.name} does not contain all four R factors in the expected format')
    return values



def create_excel(rows: list[dict], missing: list[tuple[str, str]], output: Path,
                 labels: tuple[str, str] = ('P4132', 'P4332'),
                 file_labels: tuple[str, str] = ('P413', 'P433')):
    """Produce the public workbook with one statistical score and four R factors
    per model. Keep the established visual language with dynamic names and colors:
    model 1 is blue, model 2 is red, regardless of their space groups.
    """
    wb = Workbook()
    ws = wb.active
    ws.title = 'Results'
    paths = wb.create_sheet('Paths')

    blue_hex, red_hex, green_hex = 'B4C6E7', 'FF8989', 'C3F3A3'
    blue = PatternFill('solid', fgColor=blue_hex)
    red = PatternFill('solid', fgColor=red_hex)
    green = PatternFill('solid', fgColor=green_hex)
    navy = PatternFill('solid', fgColor='203651')
    white = Font(color='FFFFFF', bold=True)

    # With one statistical score, the two R-factor blocks begin at E and I.
    ws.merge_cells('E1:H1')
    ws['E1'] = labels[0]
    ws.merge_cells('I1:L1')
    ws['I1'] = labels[1]
    headers = ['Crystal', 'Crystal No.', 'Preferred structure', 'z-score',
               'Robs', 'wRobs', 'Rall', 'wRall',
               'Robs', 'wRobs', 'Rall', 'wRall']
    ws.append(headers)
    for cell in ws[2]:
        cell.fill, cell.font = navy, white
        cell.alignment = Alignment(horizontal='center')
    for address, fill in (('E1', blue), ('I1', red)):
        ws[address].fill = fill
        ws[address].font = Font(bold=True, color='182638')
        ws[address].alignment = Alignment(horizontal='center')
    ws.row_dimensions[1].height = 23
    ws.row_dimensions[2].height = 25

    ws['D1'] = 'Without probwrong correction'
    ws['D1'].alignment = Alignment(horizontal='center', wrap_text=True)
    ws['D1'].font = Font(bold=True, color='182638')
    ws['O1'], ws['P1'] = 'Sigma threshold', 'Crystal count'
    for cell in (ws['O1'], ws['P1']):
        cell.fill, cell.font = navy, white
        cell.alignment = Alignment(horizontal='center')
    for line, level in enumerate((3, 2, 1), start=2):
        ws.cell(line, 15, f'≥ {level} sigma')
        ws.cell(line, 16, f'=COUNTIF(D:D,">={level}")')
        ws.cell(line, 15).font = Font(bold=True)
        ws.cell(line, 16).alignment = Alignment(horizontal='center')

    paths.append(['Crystal', 'Crystal No.', 'Crystal folder', f'File {file_labels[0]}',
                  f'File {file_labels[1]}', 'enantprob TXT', 'Status'])
    for cell in paths[1]:
        cell.fill, cell.font = navy, white
        cell.alignment = Alignment(horizontal='center')

    for index, row in enumerate(rows, start=3):
        values = [row['crystal'], row['num'], row['enant'], abs(row['z'])]
        values += [row['r_first'][key] for key in ('Robs', 'wRobs', 'Rall', 'wRall')]
        values += [row['r_second'][key] for key in ('Robs', 'wRobs', 'Rall', 'wRall')]
        for col, value in enumerate(values, 1):
            cell = ws.cell(index, col, value)
            cell.alignment = Alignment(horizontal='center')
            if col == 4 and value is not None:
                cell.number_format = '0.000'
            elif col >= 5 and value is not None:
                cell.number_format = '0.00'
        selected_fill = (blue if row['enant'] == labels[0] else
                         red if row['enant'] == labels[1] else
                         PatternFill('solid', fgColor='FFF2CC'))
        ws.cell(index, 3).fill = selected_fill
        ws.cell(index, 3).font = Font(bold=True, color='151515')

        # Independently highlight the lower factor of each same-type R pair.
        # Robs E/I; wRobs F/J; Rall G/K; wRall H/L.
        for left_col in range(5, 9):
            right_col = left_col + 4
            left = ws.cell(index, left_col)
            right = ws.cell(index, right_col)
            if isinstance(left.value, (int, float)) and isinstance(right.value, (int, float)):
                if left.value < right.value:
                    left.fill = green
                elif right.value < left.value:
                    right.fill = green
                else:
                    left.fill = green
                    right.fill = green

        paths.append([row['crystal'], row['num'], str(row['folder']),
                      str(row['first']), str(row['second']), str(row['report']), 'OK'])

    for name, reason in missing:
        paths.append([name, None, None, None, None, None, 'ERROR: ' + reason])

    ws.freeze_panes = 'C3'
    ws.auto_filter.ref = f'A2:L{max(2, ws.max_row)}'
    paths.freeze_panes = 'C2'
    paths.auto_filter.ref = f'A1:G{paths.max_row}'
    for col in range(1, 13):
        ws.column_dimensions[get_column_letter(col)].width = 15 if col not in (1, 3) else 18
    ws.column_dimensions['B'].width = 12
    ws.column_dimensions['D'].width = 23
    ws.column_dimensions['O'].width = 22
    ws.column_dimensions['P'].width = 16
    for col, width in {'A': 18, 'B': 12, 'C': 56, 'D': 66,
                       'E': 66, 'F': 75, 'G': 65}.items():
        paths.column_dimensions[col].width = width
    for path_row in paths.iter_rows(min_row=2):
        for cell in path_row:
            cell.alignment = Alignment(vertical='center')

    # Keep the same white-to-green sigma scale from the original workbook.
    ws.conditional_formatting.add(
        f'D3:D{max(3, len(rows) + 2)}',
        ColorScaleRule(start_type='num', start_value=0, start_color='FFFFFF',
                       end_type='num', end_value=3, end_color='63BE7B'))

    # One XY scatter chart, with independently colored signed results.
    # Hidden helper columns Q:W; none are exposed in the output table.
    helper_headers = {'Q': 'X', 'R': f'z {labels[0]}', 'S': f'z {labels[1]}',
                      'T': 'threshold X', 'U': 'plus 3', 'V': 'zero', 'W': 'minus 3'}
    for letter, title in helper_headers.items():
        ws[f'{letter}2'] = title

    for idx, row in enumerate(rows, start=3):
        ws.cell(idx, 17, row['num'])
        z = row.get('z')
        if z is not None:
            if z > 0:
                ws.cell(idx, 18, z)  # FIRST structure / blue
            elif z < 0:
                ws.cell(idx, 19, z)  # SECOND structure / red

    if rows:
        start_x = min(r['num'] for r in rows)
        end_x = max(r['num'] for r in rows)
        if start_x == end_x:
            start_x -= 0.5
            end_x += 0.5
        for aux_row, x in ((3, start_x), (4, end_x)):
            ws.cell(aux_row, 20, x)
            ws.cell(aux_row, 21, 3)
            ws.cell(aux_row, 22, 0)
            ws.cell(aux_row, 23, -3)

        chart = ScatterChart()
        chart.title = 'Z-score (without probwrong correction)'
        chart.x_axis.title = 'Crystal number'
        chart.y_axis.title = 'Z-score'
        chart.width, chart.height = 27, 11
        chart.legend = None
        chart.scatterStyle = 'marker'
        chart.visible_cells_only = False
        chart.y_axis.axPos = 'l'
        chart.x_axis.axPos = 'b'
        chart.y_axis.crosses = 'min'
        chart.x_axis.crosses = 'min'
        chart.y_axis.tickLblPos = 'low'
        chart.x_axis.tickLblPos = 'nextTo'
        max_z = max((abs(r['z']) for r in rows), default=0)
        limit_z = max(3, math.ceil(max_z))
        chart.y_axis.scaling.min = -limit_z
        chart.y_axis.scaling.max = limit_z
        chart.y_axis.majorUnit = max(1, math.ceil(limit_z / 8))
        chart.y_axis.delete = False
        chart.y_axis.majorTickMark = 'out'
        chart.x_axis.majorGridlines = None
        chart.x_axis.minorGridlines = None
        chart.y_axis.majorGridlines = ChartLines(spPr=GraphicalProperties())
        chart.y_axis.majorGridlines.spPr.ln.solidFill = 'D0D0D0'
        chart.y_axis.majorGridlines.spPr.ln.width = 12750
        chart.y_axis.majorGridlines.spPr.ln.prstDash = 'sysDot'
        chart.y_axis.minorGridlines = None
        chart.x_axis.scaling.min = start_x - 0.5
        chart.x_axis.scaling.max = end_x + 0.5
        maxrow = len(rows) + 2
        xvalues = Reference(ws, min_col=17, min_row=3, max_row=maxrow)
        for y_col, color in ((18, blue_hex), (19, red_hex)):
            yvalues = Reference(ws, min_col=y_col, min_row=3, max_row=maxrow)
            series = Series(yvalues, xvalues)
            series.marker.symbol = 'circle'
            series.marker.size = 10
            series.marker.graphicalProperties.solidFill = color
            series.marker.graphicalProperties.line.solidFill = color
            series.graphicalProperties.line.noFill = True
            chart.series.append(series)
        for col, color in ((21, '999999'), (22, '555555'), (23, '999999')):
            xref = Reference(ws, min_col=20, min_row=3, max_row=4)
            yref = Reference(ws, min_col=col, min_row=3, max_row=4)
            line = Series(yref, xref)
            line.marker.symbol = 'none'
            line.graphicalProperties.line.solidFill = color
            line.graphicalProperties.line.width = 51000
            line.graphicalProperties.line.prstDash = 'solid'
            chart.series.append(line)
        chart.y_axis.numFmt = '0'
        chart.x_axis.numFmt = '0'
        ws.add_chart(chart, f'A{len(rows) + 7}')

    for col in ('Q', 'R', 'S', 'T', 'U', 'V', 'W'):
        ws.column_dimensions[col].hidden = True
    try:
        from openpyxl.workbook.properties import CalcProperties
        wb.calculation = CalcProperties(calcMode='auto', fullCalcOnLoad=True, forceFullCalc=True)
    except (ImportError, AttributeError, TypeError):
        pass
    wb.save(output)


def write_excel(run: Path, config: dict, pairs: list[Pair], manifest: dict) -> bool:
    """The only user-facing report, with Results and Paths worksheets.

    Structure headers reflect the selected space group, independently of
    the actual .m50 filename suffixes.
    """
    try:
        from openpyxl import Workbook
    except ImportError:
        state('Missing openpyxl: install with python -m pip install openpyxl.', 'red')
        return False
    first_label, second_label = labels_from_config(config)
    rows = []
    missing = []
    for pair in pairs:
        record = manifest.get('results', {}).get(pair.key, {})
        if record.get('status') != 'OK':
            if record.get('status') == 'ERROR':
                missing.append((pair.crystal, record.get('error', 'Unknown error')))
            else:
                missing.append((pair.crystal, 'Not processed'))
            continue
        z = record.get('z')
        if z is None:
            missing.append((pair.crystal, 'No valid z-score in saved record'))
            continue
        # The z-score sign determines the preferred structural model.
        winner = first_label if z > 0 else second_label if z < 0 else 'Undetermined'
        match = re.fullmatch(r'(?:cry|crs)(\d+)', pair.crystal, re.I)
        if not match:
            missing.append((pair.crystal, 'Invalid crystal number'))
            continue
        first_file = pair.folder/(pair.first+'.m83')
        second_file = pair.folder/(pair.second+'.m83')
        report = pair.folder/f'enantprob_{pair.first}_vs_{pair.second}.txt'
        rows.append(dict(crystal=pair.crystal, num=int(match.group(1)),
                         enant=winner, z=z,
                         r_first=read_ref_factors(first_file),
                         r_second=read_ref_factors(second_file),
                         folder=pair.folder, first=first_file,
                         second=second_file, report=report))
    rows.sort(key=lambda r: (r['num'], r['crystal'].casefold(), str(r['folder']).casefold()))
    target = run/EXCEL_FILE
    temporary = run/(EXCEL_FILE+'.tmp.xlsx')
    try:
        create_excel(rows, missing, temporary, (first_label, second_label),
                     (config['suffix1'].lstrip('_'), config['suffix2'].lstrip('_')))
        os.replace(temporary, target)
        return True
    except PermissionError:
        state('Excel is open/locked. Close the workbook and rerun (safe resume).', 'red')
    except Exception as exc:
        state(f'Excel generation failed: {exc}', 'red')
    finally:
        try:
            temporary.unlink(missing_ok=True)
        except OSError:
            pass
    return False




class DoublePulse:
    """In-place blue PER-PAIR + green GLOBAL progress (Chiral Mirror style)."""
    def __init__(self, total: int):
        self.total = total
        self.done = 0
        self.displayed = False
        self.tty = ANSI and sys.stdout.isatty()

    def _bar(self, count: int, total: int, color: str, width: int = 38) -> str:
        filled = round((width-1) * count/total) if total else width-1
        return tone('━'*filled, color) + tone('●', 'white') + tone('─'*(width-filled-1), 'dim')

    def update(self, label: str, steps: int) -> None:
        lines = [
            tone('  GLOBAL REFINEMENT PROGRESS', 'global'),
            '  '+self._bar(self.done, self.total, 'global') + f' {self.done}/{self.total}',
            tone('  '+label+'  /  CURRENT CRYSTAL', 'dim'),
            '  '+self._bar(steps, 3, 'electric') + f' {steps}/3 steps',
        ]
        if self.tty:
            if self.displayed:
                sys.stdout.write('\x1b[4F')
            for ln in lines:
                sys.stdout.write('\x1b[2K'+ln+'\n')
            sys.stdout.flush()
            self.displayed = True
        elif steps == 0:
            say('  '+tone(label, 'cyan')+f' ({self.done+1}/{self.total})')

    def finish_pair(self) -> None:
        self.done += 1
        self.update('BATCH', 3)
        if self.tty:
            say()
        self.displayed = False


def run_batch(config: dict, pairs: list[Pair], warnings: list[str]) -> int:
    root = Path(config['root'])
    section('PRE-FLIGHT CHECK / DATASETS + JANA2020')
    for label, path in (('Working directory', root), ('JANA2020', Path(config['jana']))):
        if not path.exists():
            state(f'Missing {label}: {path}', 'red')
            return 2
        state(f'{label}: {path}')
    state('enantprob: Integrated Python engine')
    state(f'{len(pairs)} complete structural model pairs detected')
    for warning in warnings[:10]:
        state(warning, 'yellow')
    if len(warnings) > 10:
        state(f'... and {len(warnings)-10} more discovery warnings.', 'yellow')
    section('INPUT FINGERPRINTS / SAFETY CHECK')
    signature = settings_fingerprint(config, pairs)
    state('Original input datasets + JANA2020 + integrated engine fingerprints verified.')
    run, manifest = choose_run(root, config, pairs, signature)
    field('Excel results directory', run, 'cyan')
    # Keep all technical logs/archives in the internal application cache.
    log_root = internal_run_dir(run)/'Crystals'
    log_root.mkdir(parents=True, exist_ok=True)
    total = len(pairs)
    progress = DoublePulse(total)
    started = time.monotonic()
    section('HIGH-THROUGHPUT REFINEMENT / JANA2020 + ENANTPROB')
    for n, pair in enumerate(pairs, 1):
        pair_folder = log_root / f'{n:04d}_{pair.crystal}_{pair.first}'
        saved = manifest.get('results', {}).get(pair.key, {})
        progress.update(pair.crystal, 0)
        if _can_skip(pair, saved):
            progress.update(pair.crystal, 3)
            progress.finish_pair()
            state(f'{pair.crystal}: validated previous result; skipped safely', 'cyan')
            continue
        elif saved.get('status') == 'OK':
            state(f'{pair.crystal}: stored outputs changed since last run; reprocessing.', 'yellow')
        try:
            pair_folder.mkdir(parents=True, exist_ok=True)
            # Scientific sequence: JANA for each structure, then enantprob.
            # One pair is handled at a time; failed pairs do not stop the batch.
            result = _run_one(config, pair, pair_folder, on_step=lambda step: progress.update(pair.crystal, step))
            progress.update(pair.crystal, 3)
            color = 'blue' if result['z'] > 0 else 'red' if result['z'] < 0 else 'silver'
            progress.finish_pair()
            say('  '+tone(f'{pair.crystal:<9}', 'cyan')
                + tone(f" {result['enantiomorph']:<12}", color)
                + ' z-score '+tone(f"{result['z']:.3f}", color)
                + tone(f"   [{result['elapsed_seconds']:.1f} s]", 'dim'))
        except Exception as exc:
            progress.update(pair.crystal, 3)
            progress.finish_pair()
            result = {'status': 'ERROR', 'crystal': pair.crystal,
                      'error': str(exc), 'saved_at': datetime.now().isoformat(timespec='seconds')}
            pair_folder.mkdir(parents=True, exist_ok=True)
            (pair_folder/'ERROR.txt').write_text(traceback.format_exc(), encoding='utf-8-sig')
            state(f'{pair.crystal}: {exc}', 'red')
        manifest['results'][pair.key] = result
        atom_json(internal_run_dir(run)/MANIFEST_FILE, manifest)
    # The ONLY user-facing export is the public Excel workbook.
    exported_xlsx = write_excel(run, config, pairs, manifest)
    if not exported_xlsx:
        state('Excel could not be saved; the internal resume record is intact.', 'red')
    successes = [x for x in manifest['results'].values() if x.get('status') == 'OK']
    failures = [x for x in manifest['results'].values() if x.get('status') == 'ERROR']
    section('BATCH SUMMARY / ABSOLUTE STRUCTURE')
    field('Crystal pairs', total, 'cyan')
    field('Successful comparisons', f'{len(successes)}/{total}', 'green')
    field('Failed pairs', len(failures), 'red' if failures else 'green')
    field('Structure 1 preferred', sum(x['z'] > 0 for x in successes), 'blue')
    field('Structure 2 preferred', sum(x['z'] < 0 for x in successes), 'red')
    field('Undetermined (z=0)', sum(x['z'] == 0 for x in successes))
    elapsed = int(time.monotonic()-started)
    field('Elapsed time', f'{elapsed//3600:02}:{(elapsed//60)%60:02}:{elapsed%60:02}')
    if exported_xlsx:
        field('Excel workbook', run/EXCEL_FILE, 'cyan')
    return (0 if not failures else 2) if exported_xlsx else 3


def success_box() -> None:
    width = shutil.get_terminal_size((105, 30)).columns
    content = '✓  ABSOLUTE STRUCTURE ANALYSIS COMPLETED'
    side_padding = 7
    inner = ' ' * side_padding + content + ' ' * side_padding
    box_width = len(inner)
    pad = ' '*max(0, (width-(box_width+2))//2)
    say()
    say(pad+tone('╭'+'─'*box_width+'╮', 'cyan'))
    say(pad+tone('│', 'cyan')+tone(inner, 'green')+tone('│', 'cyan'))
    say(pad+tone('╰'+'─'*box_width+'╯', 'cyan'))
    say()
    message = f'Thank you for using {APP}! ;)'
    say(' '*max(0, (width-len(message))//2)+tone(message, 'dim'))
    say()


def main() -> int:
    enlarge_cmd_window()
    enable_color()
    show_banner()
    config, pairs, warnings = wizard()
    return run_batch(config, pairs, warnings)


if __name__ == '__main__':
    if len(sys.argv) > 1 and sys.argv[1] == _ENANTPROB_WORKER:
        sys.exit(_enantprob_worker(sys.argv[2:]))
    exit_code = 0
    try:
        exit_code = main()
        if exit_code == 0:
            success_box()
        else:
            section('BATCH FINISHED WITH ERRORS')
    except (Cancel, KeyboardInterrupt, EOFError) as exc:
        exit_code = 130
        state(str(exc) or 'Processing cancelled by user.', 'yellow')
    except Exception as exc:
        exit_code = 1
        section('UNEXPECTED ERROR')
        state(str(exc), 'red')
        traceback.print_exc()
    finally:
        if sys.stdin.isatty():
            try:
                builtins.input('\nPress ENTER to exit...')
            except (EOFError, KeyboardInterrupt):
                pass
    sys.exit(exit_code)
