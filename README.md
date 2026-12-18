ChiralBatchED v1

High-Throughput Absolute Structure Determination by 3D Electron Diffraction

ChiralBatchED is a Python-based tool for automating the dynamical refinement
and comparison of alternative absolute-structure models from three-dimensional
electron diffraction (3D ED) data. It sequentially runs JANA2020 for both
models of each crystal, compares their calculated and observed intensities
using an integrated Python implementation of enantprob, and exports the
results to an Excel workbook.

1. Requirements

Windows, with JANA2020 installed and working. Download it from the
official Jana2020 download page: https://jana.fzu.cz/download
(registration or login is required; free for academic users).
Python 3.10 or later (https://www.python.org/downloads/).
The Python package `openpyxl`.
Open a Windows Command Prompt (CMD) and install the required package:
```text
python -m pip install -r requirements.txt
```
Alternatively, install the package directly:
```text
python -m pip install openpyxl
```
No separate installation of enantprob or Microsoft Excel is required to run
the calculations. JANA2020 must be installed separately; it is not installed
by pip.

2. Preparation of the input data

Before running ChiralBatchED, prepare two JANA2020 projects for each crystal:
one for each of the alternative absolute-structure models. Both models must
be refined against the same experimental diffraction data and use compatible
settings and refinement strategies.
Organize the crystal folders using the names crsNN or cryNN, where NN is the
crystal number. The default working directory is C:\3D_ED\Crystals, but any
other existing directory can be selected when running the script.
For example, for two crystals in the enantiomorphic space-group pair
P4132/P4332, the expected folder structure would be:
```text
C:\\3D\_ED\\Crystals\\
|-- crs12\\
|   |-- crs12\_P4132.m40
|   |-- crs12\_P4132.m42
|   |-- crs12\_P4132.m50
|   |-- crs12\_P4132.m90
|   |-- crs12\_P4132.m95
|   |-- crs12\_P4332.m40
|   |-- crs12\_P4332.m42
|   |-- crs12\_P4332.m50
|   |-- crs12\_P4332.m90
|   `-- crs12\_P4332.m95
`-- crs13\\
    `-- (equivalent files for both models of crystal 13)
```
For each model, retain all files required by JANA2020 to perform the
refinement. The five extensions shown above represent the standard input
files used by ChiralBatchED for input fingerprinting.
The two project names must have the same prefix and different suffixes,
for example `\_P4132` and `\_P4332`. Other suffixes can be specified in the program,
provided that they match the actual filenames and begin with an underscore.
ChiralBatchED supports all 65 Sohncke space groups: 11 enantiomorphic
space-group pairs and 43 other Sohncke groups, for which two pre-prepared
base/inverted structural models are compared. The software does not generate
inverted models or determine the space group automatically.
Important: JANA2020 runs directly in the selected crystal folders. Existing
refinement output files (.m83, .ref, etc.) may be updated. We recommend using
a copy of the original datasets when first testing the program.

3. Running ChiralBatchED

Download the repository files (including `ChiralBatchED\_v1.py` and `requirements.txt`) and save them in the same local folder.
Open CMD in the folder containing the Python script and run:
```text
python ChiralBatchED\_v1.py
```
Follow the interactive configuration menu:
Select the working directory containing the crystal folders.
Default: `C:\\3D\_ED\\Crystals`
Enter the path to the JANA2020 executable.
Default: `C:\\Jana2020\\Jana2020.exe`
Select the corresponding enantiomorphic space-group pair or Sohncke
space group from the menu.
Enter the suffixes of the FIRST and SECOND structural models
(e.g. `\_P4132` and `\_P4332`).
Select which crystals to process: `all`, `12`, `12-16`, or `12,15,18-21`.
Optionally enter experimental notes. Press ENTER on an empty line
to finish.
Review the final configuration and confirm to start the batch.
Press [i] for context-specific help or [0] to return to the previous step
where indicated.
For every detected pair, ChiralBatchED runs two consecutive JANA2020
refinements using the original settings of the corresponding .m50 files.
The resulting .m83 files are then compared automatically using the
integrated enantprob engine.

4. Results and interpretation

The results are exported to a single Excel workbook:
```text
<working directory>\\ChiralBatchED\_Results\\Run\_<date\_time>\\
    ChiralBatchED\_results.xlsx
```
The workbook contains two worksheets:
Results: crystal number, preferred structural model, Z-score magnitude,
and the final Robs, wRobs, Rall and wRall values for both models. It also
contains a signed Z-score plot.
Paths: locations of the crystal folders, files and enantprob reports,
together with the processing status and any reported failures.
ChiralBatchED uses the signed Z-score without probwrong correction:
```text
Z = (N1 - N2) / sqrt(N1 + N2)
```
N1 and N2 are the numbers of common, non-tied reflections for which the
calculated intensity of the FIRST and SECOND model, respectively, is closer
to the observed intensity.
A positive Z-score favors the FIRST structural model (blue); a negative
Z-score favors the SECOND model (red). The Results table displays the
absolute magnitude, while the plot retains the sign. A Z-score of zero
indicates no preference; if there are no non-tied votes, the calculation
is undefined and the pair is reported as failed.
The Z-score should be interpreted alongside the diffraction data quality,
the refinement results and the scientific validity of the two models.

5. Resuming a calculation

If a batch is interrupted, launch the script again with the same input
datasets and configuration. When a compatible previous run is found,
ChiralBatchED offers the option to resume it and skip successfully processed
pairs whose outputs are still verified.
Technical logs, archived outputs and resume information are stored in the
.chiralbatched_runs directory within the user's home directory. Keep this
directory if you wish to resume an interrupted batch. If Excel prevents
writing the workbook, close it and resume the run.

6. Contact

Jaime Jurado Sánchez  
Spanish National Research Council (ICP-CSIC)  
jaime.jurado@csic.es
