# EX3ms: EXcel XPS and XAS Macro Suite

EX3ms is a set of Excel VBA macros for analyzing X-ray photoelectron spectroscopy (XPS) and X-ray absorption spectroscopy (XAS) data. It runs inside Microsoft Excel and uses the Solver add-in for curve fitting.

This is the **public version 9.11** (`ver = "9.11p"`), in the single file `LoadCLAMv911_pub.vb`. It is meant for general XPS and XAS curve fitting.

## What it does

- **Calibrates energy and intensity.** You can correct the binding-energy scale with the photon energy, work function and charging shift, and scale the intensity of several spectra for comparison.
- **Identifies elements and chemical states.** Peak positions and chemical shifts from a database are marked on the spectrum, so you can check your peaks while you measure.
- **Fits peaks over a background.** You choose the background and peak shapes, constrain any parameter, and get peak areas corrected by sensitivity factors and photoionization cross sections.
- **Compares and exports spectra.** You can overlay spectra from other workbooks, normalize one spectrum by another, and export the results as text or VAMAS files.
- **Processes many files in one run.** The batch macro converts and analyzes a whole selection of files in one pass.

Everything stays in ordinary Excel workbooks, so you can share the data and the analysis with your collaborators.

## Requirements

- Microsoft Excel 2016 or later, or Microsoft 365, on Windows or macOS.
- The Solver add-in, switched on in Excel and referenced in the VBA editor.
- The database files from [`database.zip`](../database.zip), unzipped into a folder on your computer.

Windows Excel is the main platform. Mac Excel works, but it asks you to grant access to files and folders the first time the macro reads them.

## Supported data

| Source | How to load it |
|:--|:--|
| Two-column text or Excel sheet | Type `KE/eV`, `BE/eV`, `PE/eV`, `AE/eV`, `ME/eV`, `QE/eV` or `GE/eV` in cell A1, energies below A2 and intensities below B2 |
| VAMAS (ISO 14976) `.vms` / `.iso` | Open it in Excel and run the macro, or select it in the batch macro. PHI MultiPak and Kratos AXIS Supra (ESCApe) exports are supported |
| PHI MultiPak `.spe` | Run the `ImportSPE` macro, or select the files in the batch macro |
| Thermo Avantage `.vgd` | Run the `ImportVGD` macro, or select the files in the batch macro |
| SPECS SpecsLab Prodigy `.xy` | Run the `ImportXY` macro, or select the files in the batch macro |

A VAMAS file with several regions is split into one sheet and one text file per region.

## What's new in 9.09–9.11

- **9.09: active-background fits run.** Through 9.08, Solver's variable range for every `ABG` background included the text labels in column D, so Solver stopped with "Error in model" without a message and no active fit ran. The range now skips them.
- **9.09: Shirley `ABG` reports the Shirley parameter.** C4 shows the SVSC parameter s = |C2 − C3| / (ΔE·ΣP) in eV⁻¹ (P = sum of the fitted peaks), instead of a number made from the tolerance and iteration cells. BE and photon-energy (`Ab`) spectra use the same C2/C3 limits.
- **9.10: the Shirley step cannot turn negative.** In Shirley `ABG`, Solver keeps the high-energy end level at or above the low-energy end level (s ≥ 0). The rule is left out when both ends are bold, or when the ± C5 % limits leave no room for it.
- **9.11:** no change in the public version apart from the version string. The 9.11 changes (Thermo Avantage multi-channel Excel import, batch command fixes) are in the standard and advanced versions.

## Getting started

1. Install the macro file `LoadCLAMv911_pub.vb` in your Personal Macro Workbook and assign a shortcut key to `CLAM2`. If you update from an older version, replace the old module.
2. Switch on the Solver add-in and add the Solver reference in the VBA editor.
3. Unzip `database.zip` and set the database folder (`direc`) at the top of `CLAM2`.
4. Open one of the files in [`example/`](../example/) and press the shortcut key.

Installation videos (recorded with an older version; the steps are the same):

- Windows Excel 2016: https://youtu.be/VAENRwzYRXk
- macOS Excel 2016: https://youtu.be/geoulV1kGx8

## Documentation

For this edition:

- [Instruction guide](Instruction_guide.md): every step and every command you can type into the sheets.
- [Function reference](Function_reference.md): each routine in the code, with formulas and known issues.

Shared by all three editions:

- [Overview of the editions](../README.md)
- [Installation guide](../docs/Installation_guide.md)
- [Cheat sheet](../docs/Cheat_sheet.md)
- [Illustrated workflow](../docs/Workflow.md)
- [Background and formulations](../docs/Background_and_formulations.md): theory, formulas and references
- [Advanced usage](../docs/Advanced_usage.md): batch commands, active backgrounds, lmfit export, troubleshooting (some parts apply to the standard and advanced versions only)
- [Revision history](../docs/Revision_history.md)

![Workflow](../images/workflow.svg)

## Background and peak functions

- **Backgrounds:** Shirley and Tougaard, with or without a polynomial; polynomial up to cubic; Shirley and polynomial combined; Error function, Arctangent and Victoreen for XAS edges; Sigmoid for Fermi edges and cutoffs.
- **Active background:** set the background to `ABG` and it is optimized together with the peaks instead of before them. Shirley `ABG` is built from the fitted peaks (the SVSC form of Herrera-Gomez et al., *J. Phys. Chem. C* **129**, 22624 (2025)), so it changes with every Solver trial.
- **Peak shapes:** Gaussian, Lorentzian, pseudo-Voigt, Voigt (Thompson–Cox–Hastings pseudo-Voigt), skewed Gaussian, skewed pseudo-Voigt, exponential Gaussian, lognormal, split Lorentzian, Breit–Wigner–Fano and Doniach–Šunjić–Lorentzian. They follow the [lmfit built-in models](https://lmfit.github.io/lmfit-py/builtin_models.html).
- **Peak areas:** analytical and trapezoidal areas. The areas can be normalized by sensitivity factor, photoionization cross section, source angle, mean free path and analyzer transmission.
- **lmfit export:** the macro can write a Python script that repeats the same fit in lmfit.

## Database

Unzip `database.zip` into the folder you set as `direc`. It holds:

- **`UD.xlsx`:** the user-defined database of elements, orbitals, binding energies and sensitivity factors (`XPS` sheet), and Auger lines (`AES` sheet). You can add your own lines to it.
- **`webCross`:** photoionization cross sections, used to correct the sensitivity factors at your photon energy.
- **`XAS`:** atomic scattering factors, used as XAS sensitivity.

The database values are based on Al Kα (1486.6 eV). Revise them for your own instrument and experiment.

### Sources

- X-ray data booklet: http://xdb.lbl.gov/
- Electron binding energies compiled by G. P. Williams: https://userweb.jlab.org/~gwyn/
- J. H. Scofield, *J. Electron Spectrosc. Relat. Phenom.* **8**, 129 (1976): https://doi.org/10.1016/0368-2048(76)80015-1
- J. J. Yeh and I. Lindau, *At. Data Nucl. Data Tables* **32**, 1 (1985): https://doi.org/10.1016/0092-640X(85)90016-6
- WebCross photoionization cross sections (Elettra): https://vuo.elettra.eu/services/elements/WebElements.html
- B. L. Henke, E. M. Gullikson and J. C. Davis, *At. Data Nucl. Data Tables* **54**, 181 (1993): https://doi.org/10.1006/adnd.1993.1013 and http://henke.lbl.gov/optical_constants/asf.html
- S. Mroczkowski and D. Lichtman, *J. Vac. Sci. Technol. A* **3**, 1860 (1985): https://doi.org/10.1116/1.572933

### Other useful references

- The XPS Library: https://xpslibrary.com/
- NIST X-ray Photoelectron Spectroscopy Database: https://srdata.nist.gov/xps/
- Harwell XPS Guru: https://www.harwellxps.guru/
- Spectroscopy Hub (VAMAS XPS data): https://spectroscopyhub.com/measurements
- VAMAS format: https://doi.org/10.1002/sia.740130202

## Publications using EX3ms

- https://doi.org/10.1016/j.snb.2013.12.017
- https://doi.org/10.1016/j.apsusc.2016.01.180
- https://doi.org/10.1016/j.carbon.2015.01.018
- https://doi.org/10.1016/j.jenvman.2015.09.036
- https://doi.org/10.1039/C6RA09972F

## Beamline version

This public version is meant for general XPS and XAS curve fitting. The [standard](../std/README.md) and [advanced](../adv/README.md) versions, tuned to the BL3.2Ua data format at the Siam Photon Laboratory (SLRI), add more import formats (including Thermo Avantage Excel exports), more backgrounds and analysis tools.

## Citing

Hideki NAKAJIMA. (2024). hidecode221b/xps-excel-macro: minor fixes (v3.0). Zenodo. https://doi.org/10.5281/zenodo.1320738

## License

GNU General Public License v3.0. See [LICENSE](../LICENSE).

## Buy me a coffee

https://buymeacoffee.com/hidecode221b
