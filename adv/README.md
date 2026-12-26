# EX3ms: EXcel XPS and XAS Macro Suite — advanced version

EX3ms is a set of Excel VBA macros for analyzing X-ray photoelectron spectroscopy (XPS) and X-ray absorption spectroscopy (XAS) data. It runs inside Microsoft Excel and uses the Solver add-in for curve fitting.

This is the **advanced version 9.11** (`ver = "9.11"`), in the single file `LoadCLAMv911_adv.vb`. It is the full beamline version used at the SLRI BL3.2Ua beamline. It contains everything in the public and standard versions, plus more backgrounds and peak shapes, fit-error estimation, more databases and instrument formats, and analysis tools for PEEM, EELS, histograms and linear combinations.

## What it does

- **Calibrates energy and intensity.** You can correct the binding-energy scale by hand or automatically on C 1s, Au 4f or an EELS elastic peak, remove spikes, smooth, and scale several spectra for comparison.
- **Identifies elements and chemical states.** Peaks and chemical shifts from seven XPS databases, five Auger databases and two chemical-shift databases are marked on the spectrum.
- **Fits peaks over a background.** Over 25 background models and 14 peak shapes. You can constrain any parameter, choose chi² or the Abbe criterion, estimate parameter errors, and generate Monte Carlo or bootstrap replicates.
- **Handles beamline data.** It reads the SLRI BL3.2Ua data files directly (CLAM2 XPS, XAS in TEY and fluorescence modes, PEEM, grating, mirror and beam scans, photodiode flux), averages selected scans, and calibrates photon energy on the gold C K edge.
- **Compares and exports spectra.** You can overlay up to 100 spectra, normalize, subtract, fit linear combinations, extrapolate edges and onsets, and export to text, Origin, XDI, VAMAS or PowerPoint.
- **Processes many files in one run.** The batch macro has modes for files, whole folders, re-analysis of existing workbooks and custom cell commands.

## Requirements

- Microsoft Excel 2016 or later, or Microsoft 365, on Windows or macOS.
- The Solver add-in, switched on in Excel and referenced in the VBA editor.
- For the PowerPoint export (Windows only): the *Microsoft PowerPoint Object Library* reference.
- The database files (see [Database](#database)) in one folder on your computer.

Windows Excel is the main platform. Mac Excel works, but it asks you to grant access to files and folders, and the PowerPoint export is not available.

## Supported data

| Source | How to load it |
|:--|:--|
| Two-column text or Excel sheet | Type `KE/eV`, `BE/eV`, `PE/eV`, `AE/eV`, `EE/eV`, `FE/eV`, `ME/eV`, `QE/eV` or `GE/eV` in cell A1 |
| VAMAS (ISO 14976) `.vms` / `.iso` | Open it, or select it in the batch macro. PHI MultiPak and Kratos AXIS Supra (ESCApe) exports are supported |
| PHI MultiPak `.spe`, ASCII `.csv`, ARXPS, fit and atomic-concentration exports | `ImportSPE`, or open the export and run the macro |
| Thermo Avantage `.vgd` and Excel or text exports | `ImportVGD`, or open the export and run the macro. An Excel report with several detector channels is split into one workbook per channel |
| SPECS SpecsLab Prodigy `.xy` | `ImportXY`, or the batch macro |
| Kratos ASCII, NECTEC (NCTC), Scienta SES | Open the file and run the macro |
| Amptek DppMCA `.mca`, PEG grating-efficiency output | Open the file and run the macro |
| SLRI BL3.2Ua data files | Open the file and run the macro (CLAM2 XPS, XAS, PEEM, scans, flux) |

## What's new in 9.09–9.11

**9.09**

- **Active-background fits run.** Through 9.08, Solver's variable range for every `ABG` background included the text labels in column D, so Solver stopped with "Error in model" without a message and no active fit ran. The range now skips them.
- **Narrow Shirley rebuilt** on Herrera-Gomez et al., *J. Phys. Chem. C* **129**, 22624 (2025), eqs 4–5: a convolution step with plateau width Tw (C8) and decay sd (C9), strength s_NS (B6, eV⁻¹), and NS pks (C10) to choose which leading peaks get a step. It replaces the 9.08 Shirley × error-function step at a fixed BE.
- **Per-peak Shirley (`Shirley` / `Peak`)** gives each peak its own SVSC step s_i in row 10 of its column (0–1 eV⁻¹, fitted).
- **Shirley `ABG` reports the Shirley parameter**: C4 shows s = |C2 − C3| / (ΔE·ΣP) in eV⁻¹. BE and photon-energy (`Ab`) spectra use the same C2/C3 limits.
- **Slope Shirley** fits the end levels C2/C3 and the Shirley fraction B8; its static pre-fit runs only on a new active fit.

**9.10**

- **Narrow Shirley `ABG`:** the Tougaard term is the fitted peaks convolved with the Tougaard cross-section. Its B (C2) is fitted (≥ 0, fixed if bold) and kept on a refit.
- **Shirley step ≥ 0:** in the active Shirley family Solver keeps the high-energy end level at or above the low-energy end level (s ≥ 0), unless both ends are bold or the ± C5 % limits leave no room.
- **Slope Shirley:** after each fit B7 shows k_slope (eV⁻²) and C4 the Shirley part B8 × s.

**9.11**

- **Thermo Avantage multi-channel Excel reports.** A normal (single-channel) acquisition sheet is still written to `<workbook>_<sheet>.txt` and analyzed. A sheet with a "Detector Number" row (one count column per channeltron) is now split: each detector with any counts is saved as its own two-column workbook `<name>_ch<N>.xlsx` in the same folder. Unused (all-zero) channels are skipped.
- **`debugp` closes its files.** Each target is saved after its fit and closed once the next file has copied its setup; the last one is closed at the end. Only the host workbook stays open, as with `debugc`.
- **Batch commands typed in a Fit or Graph sheet:** `debug`, `debuga`, `debugf` and the Graph-sheet `debug`/`debugn` close each target by its own name, not whichever workbook happens to be active. All of these commands (and `debugc`, `debugp`, `char`) skip the host workbook, the one you typed the command in, if you selected it too.

## Getting started

1. Install the macro file `LoadCLAMv911_adv.vb` in your Personal Macro Workbook and assign a shortcut key to `CLAM2`. If you update from an older version, replace the old module.
2. Switch on the Solver add-in and add the Solver reference in the VBA editor.
3. Put the database files in one folder and set `direc` at the top of `CLAM2`.
4. Open one of the example files and press the shortcut key.

## Documentation

For this edition:

- [Instruction guide](Instruction_guide.md): every step and every command.
- [Function reference](Function_reference.md): each routine in the code, with formulas and known issues.

Shared by all three editions:

- [Overview of the editions](../README.md)
- [Installation guide](../docs/Installation_guide.md)
- [Cheat sheet](../docs/Cheat_sheet.md)
- [Illustrated workflow](../docs/Workflow.md)
- [Background and formulations](../docs/Background_and_formulations.md): theory, formulas and references
- [Advanced usage](../docs/Advanced_usage.md): batch commands, active backgrounds, multi-channel Avantage files, lmfit export, troubleshooting
- [Revision history](../docs/Revision_history.md)

![Workflow](../images/workflow.svg)

## Background and peak functions

- **Shirley family:** Shirley (iterative, Proctor–Sherwood), iterated formula Shirley, virtual Shirley, per-peak Shirley, Shirley + Tougaard, narrow Shirley, slope Shirley, polynomial + Shirley.
- **Others:** Tougaard, polynomial (normalized or not), polynomial + Tougaard, asymmetric least squares (AsLS), polynomial edge, Error function, Arctangent, Victoreen, lognormal, double exponential.
- **Edge and special fits:** Fermi–Dirac sigmoid (with Gaussian convolution), Fermi edge (EF), double sigmoid, SAXS sphere size distribution, user-defined function, C K-edge NEXAFS template.
- **Active background:** `ABG` optimizes the background together with the peaks. The Shirley family (Shirley, polynomial + Shirley, per-peak, slope and narrow Shirley) is built from the fitted peaks, as in Herrera-Gomez et al., *J. Phys. Chem. C* **129**, 22624 (2025).
- **Peak shapes:** Gaussian, Lorentzian, pseudo-Voigt, Voigt (Thompson–Cox–Hastings pseudo-Voigt), skewed Gaussian, skewed pseudo-Voigt, exponential Gaussian, lognormal, split Lorentzian, Breit–Wigner–Fano, Doniach–Šunjić, Doniach–Šunjić–Lorentzian, cosine and sine. They follow the [lmfit built-in models](https://lmfit.github.io/lmfit-py/builtin_models.html).
- **Fit quality and errors:** reduced chi², Abbe criterion, R-factor and adjusted R²; least squares or least absolute deviations; parameter errors from Δχ² = 1; Monte Carlo and bootstrap replicates.
- **Peak areas:** analytical and trapezoidal areas, normalized by sensitivity factor, photoionization cross section, source angle, mean free path and analyzer transmission.
- **lmfit export:** the macro can write a Python script that repeats the same fit in lmfit.

## Database

| File or folder | Content |
|:--|:--|
| `VGfactors.txt` | Thermo Avantage XPS factors (default XPS database) |
| `SCfactors.txt`, `TCfactors.txt`, `VPfactors.txt`, `XPS_AMRSF.txt`, `OSfactors.txt`, `CasaXPS.txt` | Scofield/CXRO, Tech DB, PHI VersaProbe II, NPL AMRSF, Scienta and CasaXPS XPS libraries |
| `AESfactors.txt` | Thermo Avantage Auger factors (default AES database) |
| `AESfactors_10.txt`, `VAfactors.txt`, `AES_Mrocz.txt`, `AES_AMRSF.txt` | VG 10 keV, PHI, Mroczkowski–Lichtman and NPL AMRSF Auger libraries |
| `UD.xlsx` | Your own XPS and AES lines |
| `Chem/`, `chemid.txt` | Chemical shifts (Tech DB per-element files, or PHI) |
| `webCross/`, `XAS/` | Photoionization cross sections, atomic scattering factors |
| `Gold_CK/` | Gold C K-edge reference spectra for `cked` |
| `vamas.txt` | Header template for VAMAS export |

If a file is missing, the macro falls back to `SCfactors.txt` (XPS) or `AES_Mrocz.txt` (AES), and then to `UD.xlsx`.

### Sources

- X-ray data booklet: http://xdb.lbl.gov/
- Electron binding energies compiled by G. P. Williams: https://userweb.jlab.org/~gwyn/
- J. H. Scofield, *J. Electron Spectrosc. Relat. Phenom.* **8**, 129 (1976): https://doi.org/10.1016/0368-2048(76)80015-1
- J. J. Yeh and I. Lindau, *At. Data Nucl. Data Tables* **32**, 1 (1985): https://doi.org/10.1016/0092-640X(85)90016-6
- WebCross photoionization cross sections (Elettra): https://vuo.elettra.eu/services/elements/WebElements.html
- B. L. Henke, E. M. Gullikson and J. C. Davis, *At. Data Nucl. Data Tables* **54**, 181 (1993): https://doi.org/10.1006/adnd.1993.1013
- S. Mroczkowski and D. Lichtman, *J. Vac. Sci. Technol. A* **3**, 1860 (1985): https://doi.org/10.1116/1.572933
- D. A. Shirley, *Phys. Rev. B* **5**, 4709 (1972): https://doi.org/10.1103/PhysRevB.5.4709
- S. Tougaard, *Surf. Interface Anal.* **11**, 453 (1988): https://doi.org/10.1002/sia.740110902

### Other useful references

- The XPS Library: https://xpslibrary.com/
- NIST X-ray Photoelectron Spectroscopy Database: https://srdata.nist.gov/xps/
- Harwell XPS Guru: https://www.harwellxps.guru/
- VAMAS format: https://doi.org/10.1002/sia.740130202

## Publications using EX3ms

- https://doi.org/10.1016/j.snb.2013.12.017
- https://doi.org/10.1016/j.apsusc.2016.01.180
- https://doi.org/10.1016/j.carbon.2015.01.018
- https://doi.org/10.1016/j.jenvman.2015.09.036
- https://doi.org/10.1039/C6RA09972F

## Citing

Hideki NAKAJIMA. (2024). hidecode221b/xps-excel-macro: minor fixes (v3.0). Zenodo. https://doi.org/10.5281/zenodo.1320738

## License

GNU General Public License v3.0. See [LICENSE](../LICENSE).
