# EX3ms instruction guide (public version 9.11)

This guide explains how to install EX3ms, load data, and use each sheet the macro creates. Cell addresses refer to the sheets the macro generates. "The shortcut key" means the key you assign to the `CLAM2` macro.

The macro decides what to do from two things: which sheet is active, and what you have typed in a few trigger cells. You type a command in a cell, then press the shortcut key.

This guide is for the public version 9.11 (`ver = "9.11p"`, file `LoadCLAMv911_pub.vb`). The [function reference](Function_reference.md) documents each routine in the code, with formulas and known issues. Pages shared by all editions: [installation guide](../docs/Installation_guide.md), [cheat sheet](../docs/Cheat_sheet.md), [illustrated workflow](../docs/Workflow.md), [background and formulations](../docs/Background_and_formulations.md), [advanced usage](../docs/Advanced_usage.md) and [revision history](../docs/Revision_history.md).

## Contents

1. [Install](#1-install)
2. [Set up the database](#2-set-up-the-database)
3. [Load data](#3-load-data)
4. [Workflow and sheet names](#4-workflow-and-sheet-names)
5. [Graph sheet](#5-graph-sheet)
6. [Fit sheet](#6-fit-sheet)
7. [Comparing and summarizing fits](#7-comparing-and-summarizing-fits)
8. [Batch processing](#8-batch-processing)
9. [Exporting](#9-exporting)
10. [Command reference](#10-command-reference)
11. [Troubleshooting](#11-troubleshooting)

---

## 1. Install

The macro is installed in your Personal Macro Workbook (`PERSONAL.XLSB`), so it is available in every workbook you open. The PDFs `How_to_install_Excel_XPS_macro_win.pdf` and `How_to_install_Excel _XPS_macro_mac.pdf` show each step with screenshots.

1. **Create the Personal Macro Workbook if you don't have one.** In Excel, record any short macro and choose *Store macro in: Personal Macro Workbook*, then stop recording.
2. **Open the VBA editor** with Alt+F11 (Windows) or Tools > Macro > Visual Basic Editor (Mac).
3. **Add the code.** In `VBAProject (PERSONAL.XLSB)`, either import `LoadCLAMv911_pub.vb` with File > Import File, or open a module, delete its contents, and paste in the whole file. The first line must be `Option Explicit`. When you update, remove or empty the module of the older version first, so that only one copy of each macro remains.
4. **Add the Solver reference.** In the VBA editor choose Tools > References and tick *Solver*. If Solver is not listed, first switch it on in Excel under Options > Add-ins > Manage Excel Add-ins > Solver Add-in.
5. **Assign a shortcut key.** In Excel open Macros (Alt+F8), select `PERSONAL.XLSB!CLAM2`, click Options, and assign a key, for example Ctrl+Q.
6. **Save `PERSONAL.XLSB`** when Excel asks on exit.

On a Mac, Excel runs in a sandbox. The first time the macro reads or writes a file in a new folder, macOS asks you to grant access. Select the files or folder it shows and click *Grant Access*.

## 2. Set up the database

1. Unzip `database.zip`. It contains `UD.xlsx`, the `webCross` folder and the `XAS` folder.
2. Put these into one folder.
3. Point the macro to that folder. Near the top of `Sub CLAM2`, set `direc`:
   - **Windows:** for example `direc = "C:\Data\XPS\"`.
   - **Mac:** the folder must be inside Office's own container, `~/Library/Group Containers/UBF8T346G9.Office/`. Edit the folder names after `UBF8T346G9.Office` in the Mac line to match where you put the files.

If `UD.xlsx` is missing, Windows offers to create the folder with a sample `UD.xlsx`. On a Mac the macro stops and tells you which folder it expects.

### What the database files do

| File or folder | Used for |
|:--|:--|
| `UD.xlsx`, sheet `XPS` | Element, orbital, binding energy, sensitivity factor. Cell D1 sets the factor type: `RSF` (relative), `ASF` (absolute, no cross-section correction) or `PSF` (cross section only) |
| `UD.xlsx`, sheet `AES` | Element, Auger transition, kinetic energy, sensitivity factor |
| `webCross` | Photoionization cross sections and asymmetry parameters, used to correct the sensitivity factors at your photon energy |
| `XAS` | Atomic scattering factors (`.nff`), used as XAS sensitivity |

You can add lines to `UD.xlsx` at any time. The database values are based on Al Kα (1486.6 eV).

## 3. Load data

### Two-column data

Put the spectrum on a sheet with this layout:

| | A | B |
|:--|:--|:--|
| 1 | trigger (see below) | label, or source (optional) |
| 2 | first energy | first intensity |
| 3 | … | … |

The text in A1 tells the macro what the energy axis is:

| A1 | Data | Asks for | Graph x-axis | Fit |
|:--|:--|:--|:--|:--|
| `KE/eV` | XPS/PES on kinetic energy | photon energy, elements | BE and KE | yes, on BE |
| `BE/eV` | XPS on binding energy | photon energy, elements | BE | yes, on BE |
| `PE/eV` | XAS on photon energy | elements | PE | yes, on PE |
| `AE/eV` | AES | elements | KE and dN/dE | no |
| `ME/eV` | any other x-axis | — | position | yes |
| `QE/eV` | residual gas analyzer | — | mass | yes |
| `GE/eV` | grating scan at fixed undulator gap | gap or 1st harmonic | PE | no |

To skip the photon-energy question, type the source in B1: `AlKa` (1486.6 eV), `MgKa` (1253.6 eV), or `PE: 650 eV` for any other value. When the question appears, Cancel switches the spectrum to AES mode.

If C1 also contains an `E/eV` label, the sheet is treated as several spectra side by side and each pair of columns is exported to its own `.csv` file.

### Name your workbook

The workbook name becomes the data sheet name, and every other sheet name adds a prefix to it (`Graph_`, `Fit_`, `Norm_`, …). Keep the workbook name to **19 characters or fewer**, not counting the extension. A text or CSV file is saved as `.xlsx` the first time you run the macro.

### Instrument files

| Format | Interactive | Notes |
|:--|:--|:--|
| VAMAS `.vms` / `.iso` | Open the file in Excel and press the shortcut key | One sheet and one `.txt` per region. Kinetic-energy XPS blocks are converted to binding energy. Supports PHI MultiPak and Kratos AXIS Supra (ESCApe) |
| PHI MultiPak `.spe` | Run macro `ImportSPE` | Each region is converted to a VAMAS block and analyzed |
| Thermo Avantage `.vgd` | Run macro `ImportVGD` | Creates a `KE/eV` sheet. The file has no photon energy, so you are asked for it when you analyze the sheet |
| SPECS Prodigy `.xy` | Run macro `ImportXY` | Repeated scans of a region are averaged. XPS on kinetic energy is converted to binding energy; UPS and AES stay on kinetic energy |

All four formats can also be processed in a batch (see [section 8](#8-batch-processing)). On a Mac, the import macros and the batch macro are the simplest way to read these files, because Excel does not recognize their extensions.

## 4. Workflow and sheet names

Pressing the shortcut key on a data sheet creates a Graph sheet and a Fit sheet. The other sheets are created by commands.

```
Data
├── Graph_<name>          calibrate, identify, compare
│   ├── Exp_<name>        exported data (exp)
│   ├── Norm_ / Diff_     normalized or difference spectrum (norm, diff)
│   │   └── Graph_Norm_ → Fit_Norm_
│   ├── Edge_             edge-corrected spectrum (edge, extr)
│   │   └── Graph_Edge_ → Fit_Edge_
│   └── Vms_<name>        VAMAS export (vms)
└── Fit_<name>            background and peak fitting
    ├── Fit_BE<range>     fit of a sub-range of a wide spectrum
    ├── Exp_Fit_<name>    exported fit (exp)
    ├── Pyt_<name>        lmfit Python script (lmfit)
    ├── Ana_<name>        table of fit results from several files (ana)
    │   └── Rto_<name>    ratios between files
    └── Cmp_<name>        background-subtracted spectra of those files
```

## 5. Graph sheet

### Layout

| Cells | Meaning |
|:--|:--|
| B2 | Photon energy (PE). For XAS, a photon-energy shift |
| B3 | Work function (WF). For XAS and AES, the smoothing points for the derivative |
| B4 | Charging shift (Char) |
| B5:B7 | Start, end and step of the energy scale |
| B8 | Number of scans |
| B9, C9 | Offset and multiple factors for the displayed intensity |
| A10:C10 | Column headers. C10 also takes a command (below) |

Binding energy is calculated as BE = PE − WF − Char − KE. Change any of B2:B4 and press the shortcut key to redraw. Calibrate the binding energy with the charging shift (B4); keep the photon energy roughly correct, because it is also used for the cross-section correction of the sensitivity factors.

### Identify elements

The first run asks for the elements, for example `C,O,Si`. Their peaks are marked on the plot. You can also type a group name:

| Group | Elements |
|:--|:--|
| `AL` | Na, K, Rb, Cs |
| `EA` | Be, Mg, Ca, Sr, Ba, Ra |
| `TM` | 3d + 4d + 5d transition metals |
| `3d` | Sc–Zn |
| `4d` | Y–Cd |
| `5d` | Lu–Hg |
| `SM` | B, Si, Ge, As, Sb, Te |
| `NM` | C, N, O, P, S, Se |
| `BM` | Al, Ga, In, Sn, Tl, Pb, Bi |
| `HA` | F, Cl, Br, I, At |
| `NG` | Ne, Ar, Kr, Xe, Rn |
| `RM` | La, Ce, Nd, Sm, Eu, Gd, Tb, Er, Tm, Yb, Th, U |
| `LA` | La, Ce, Nd, Sm, Eu, Gd, Tb, Er, Tm, Yb |
| `AC` | Th, U |

A number after an element sets its expected ratio, for example `C2,O1`.

Commands in **C10**:

| C10 | Result |
|:--|:--|
| `elem` | Ask for the elements again and redraw the markers |
| `chem` | Show chemical shifts for the identified elements |
| `ana` | Update the Fit sheet with the current calibration |

### Scale intensity for comparison

Type one of these in **A1** and press the shortcut key. Scaling changes only the displayed curves; fitting always uses the original data.

| A1 | Offset (zero) | Multiple (unity) |
|:--|:--|:--|
| `auto0` | reset to 0 | reset to 1 |
| `auto` | first point | last point |
| `auto10` | point 10 from the start | point 10 from the end |
| `auto(1,10)` | average of points 1–10 from the start | average of points 1–10 from the end |
| `auto[100:101,200:201]` | average between 100 and 101 eV | average between 200 and 201 eV |
| `automax` / `autowf` | low side of the data | maximum intensity |
| `autop` | repeat the previous `auto` command | |
| `auto{284.6}` | set the BE of the maximum to 284.6 eV (through Char) | |
| `auto'-7.8'` | set Char to −7.8 eV for every spectrum | |
| `offset10` | shift each spectrum by 10 for a waterfall plot | |

### Compare spectra

Type `comp` in **D1** and press the shortcut key, then select the workbooks to add. Each added spectrum takes three columns, so the next free command cell is G1, then J1, and so on. Typing `comp` over an existing spectrum replaces it. Up to 33 spectra can be compared.

Type `leg` in A1 to build a `samples` sheet, where you can rename each spectrum's legend.

### Normalize, subtract and correct edges

| A1 | Needs | Result |
|:--|:--|:--|
| `norm` | one compared spectrum | first spectrum divided by the second, in `Norm_` |
| `diff` | one compared spectrum | first spectrum minus the second, in `Diff_` |
| `edge` | — | pre-edge and post-edge lines fitted; spectrum normalized from 0 to 1, in `Edge_`. Ranges are in E2:F3 |
| `extr` | — | baseline and edge lines fitted and extrapolated to the onset (valence-band maximum or secondary-electron cutoff) |

Each result sheet works like a data sheet: press the shortcut key on it to get its own Graph and Fit sheets.

### Higher orders

Type `;100;200;333 eV` in **C2** to mark peaks excited by extra photon energies, such as higher grating orders.

## 6. Fit sheet

The Fit sheet is created with an initial guess based on the identified peaks inside the fit range. Press the shortcut key on it to fit. Press it again to refine; each run starts from the last result.

### Layout

| Cells | Meaning |
|:--|:--|
| A1:C1 | Background type (drop-down lists) |
| A2:C10 | Background parameters |
| A13 / B13 | Number of peaks |
| A14 / B14 | Fit result (reduced chi²) |
| B16, B17 | Start and end of the fit range |
| B19:B24 | Factors for the N. Area: pass energy (CAE), grating, IMFP exponent, transmission a and b, angle θ |
| D1 | Command cell |
| E1 onward | One column per peak |

Rows in each peak column:

| Row | Parameter |
|:--|:--|
| 1 | Peak name |
| 2 | BE (or PE) |
| 3 | KE |
| 4 | FWHM1 |
| 5 | FWHM2 (second width, for split shapes and Voigt) |
| 6 | Amplitude (area) |
| 7 | Shape: 0 = Gaussian, 1 = Lorentzian, between = mixed |
| 8–10 | Options a–c (skew or tail parameters) |
| 11 | Form (peak shape code, below) |
| 12 | Asymmetry parameter β, for the angle correction |
| 14 | Sensitivity factor |
| 15–17 | P. Area, S. Area, N. Area |
| 19 | Amplitude ratio constraint |
| 20 | BE difference constraint |
| 21–24 | T.I., S.I., N.I. areas (trapezoidal) and corrected RSF |

To fit a different number of peaks, change B13. New peaks are copied from the last one and shifted slightly in energy.

### Backgrounds

Choose from the lists in A1:C1. Two letters are enough, for example `sh` for Shirley.

| Background | A1 | B1 | C1 |
|:--|:--|:--|:--|
| [Shirley](https://doi.org/10.1103/PhysRevB.5.4709) | `Shirley` | `BG` / `ABG` | |
| [Tougaard](https://doi.org/10.1002/sia.740110902) | `Tougaard` | `BG` | |
| Polynomial (x normalized to −1…1) | `Polynominal` | `BG` / `ABG` | |
| Polynomial (x not normalized) | `Polynominal` | `Normal` | `BG` / `ABG` |
| Polynomial + Shirley | `Polynominal` | `Shirley` | `BG` |
| Polynomial + Tougaard | `Polynominal` | `Tougaard` | `BG` / `ABG` |
| [Error function](https://doi.org/10.1063/1.453902) (XAS edge) | `Erf` | `BG` | |
| [Arctangent](https://doi.org/10.1103/RevModPhys.31.616) (XAS edge) | `Arctan` | `BG` | |
| [Victoreen](https://doi.org/10.1103/PhysRevB.11.4825) (XAS pre-edge) | `Victoreen` | `BG` | |
| Sigmoid (Fermi edge or cutoff) | `Sigmoid` | `Fit` | |
| Sigmoid convolved with a Gaussian | `Sigmoid` | `Convoluted` | `Fit` |

`BG` fits the background first and the peaks afterwards. `ABG` (active background) optimizes the background together with the peaks. The active polynomial + Shirley background is in the advanced version only; here use Shirley `ABG` or polynomial + Shirley `BG`.

### Active backgrounds (ABG)

With `ABG`, Solver varies the background parameters and the peaks in one run. The polynomial backgrounds (`Polynominal` with `ABG`, `Normal` or `Tougaard`) simply add their coefficients to the fit; bold coefficients stay fixed. Error function and Arctangent always show `BG`: their step is fitted on its own first and then refined again together with the peaks. Victoreen is `BG` only.

**Shirley `ABG`** is built from the fitted peaks, not from the data (the SVSC form, Herrera-Gomez et al., *J. Phys. Chem. C* **129**, 22624 (2025)). At each point the background is the low-end level plus a step that grows with the area of the fitted peaks below that point, so it changes with every Solver trial. The cells are:

| Cell | Meaning |
|:--|:--|
| B2:B10 | Settings of the static Shirley (tolerance, iterations, …). Fixed in `ABG` |
| C2 (`I_start`) | Background level at the first row of the fit range: the high-BE end on a BE scale, the low-energy end for photon energy (`Ab`). Fitted within ± C5 % of the data there |
| C3 (`I_end`) | Background level at the last row: the low-BE end, or the high-energy end for photon energy. Fitted within ± C5 % of the data there |
| C4 (`Sf. eV-1`) | The Shirley parameter s = \|C2 − C3\| / (ΔE·ΣP) in eV⁻¹, where P is the sum of the fitted peaks and ΔE the energy step. It is calculated, not fitted |
| C5 (`% Sf varied`) | The ± % limit for C2 and C3 (40 on a new fit). Fixed |

Bold C2 or C3 is fixed. Solver also keeps the high-energy end at or above the low-energy end (C2 ≥ C3 on BE, C3 ≥ C2 for photon energy), so the step never turns negative (s ≥ 0). This rule is left out when both C2 and C3 are bold, or when the ± C5 % limits do not allow it; a spectrum that slopes the other way then still fits.

**New fit and refit.** The first fit on a new Fit sheet, or after you change the background in A1:C1, is a new fit: C2 and C3 start at the data at the two ends and C5 is set to 40. Pressing the shortcut key again refits from the last values. There is no separate background-only pre-fit in `ABG`; with `BG` the background is fitted on its own first, every time.

Version notes: through 9.08 no `ABG` fit actually ran. The row labels in column D were inside Solver's variable range, so Solver stopped with "Error in model" without a message and changed nothing. 9.09 fixed this and made C4 show s (before, it was \|B2 − B3\|/range, built from the tolerance and iteration cells). The s ≥ 0 rule was added in 9.10. Refit `ABG` sheets made with older versions.

### Peak shapes

Type the code in row 11 of the peak column.

| Code | Shape | Shape (row 7) | Option a | Parameters |
|:--|:--|:--|:--|:--|
| `G` | Gaussian | 0 | | 3 |
| `L` | Lorentzian | 1 | | 3 |
| `GL` | Pseudo-Voigt (G + L, same FWHM) | 0–1 | | 4 |
| `TGL` | Skewed pseudo-Voigt | 0–1 | skew | 5 |
| `V` | Voigt, as the Thompson–Cox–Hastings pseudo-Voigt (FWHM1 = Gaussian, FWHM2 = Lorentzian width; row 6 = area) | 1 | | 4 |
| `TG` | Skewed Gaussian | 0 | skew | 4 |
| `EG` | Exponential Gaussian | 0 | skew | 4 |
| `LN` | Lognormal | 0 | skew | 4 |
| `SL` | Split Lorentzian (two FWHM) | 1 | | 4 |
| `F` | Breit–Wigner–Fano | 1 | skew | 4 |
| `DSL` | Doniach–Šunjić on the high-BE side, Lorentzian on the low side | 1 | asymmetry | 4 |

The shapes follow the [lmfit built-in models](https://lmfit.github.io/lmfit-py/builtin_models.html).

### Constrain parameters

| How | Effect |
|:--|:--|
| **Bold** value | Fixed at that value |
| *Italic* BE | Limited to the current value ± a set range |
| Row 19: `(4;` `1;` `3)` | Amplitude ratio 4 : 1 : 3 across the bracketed peaks |
| Row 20: `[` `3.5;` `n3.5]` | BE of the following peaks fixed relative to the first: +3.5 eV and −3.5 eV |

Put each piece of a bracket in a separate peak's cell, from left to right. `n` means a negative shift. A peak cell left empty inside a bracket is not constrained.

Width and shape limits are on the right of the sheet, in CX2:CY8 (max/min FWHM1 and FWHM2, max/min shape, and the BE range for italic peaks).

### Wide spectra

If the energy range is wider than 500 eV, the macro asks for a sub-range, for example `320:350eV`. The fit is done on a new `Fit_BE320-350` sheet, so you can fit several regions of one survey.

### Peak areas

| Area | Use | Includes |
|:--|:--|:--|
| P. Area | Chemical-state ratios | amplitude and width only |
| S. Area | Element ratios measured under the same conditions | P. Area ÷ sensitivity factor (corrected by cross section at your photon energy) |
| N. Area | Element ratios under different conditions | S. Area with mean free path, analyzer transmission (pass energy, a, b), photon polarization and angle |

T.I., S.I. and N.I. are the same areas by trapezoidal integration of each fitted peak.

## 7. Comparing and summarizing fits

Commands in **D1** of the Fit sheet:

| D1 | Result |
|:--|:--|
| `ana` | Select other fitted workbooks. Their peak energies, areas and widths are tabulated in `Ana_`, and their background-subtracted spectra are overlaid in `Cmp_` |
| `exp` | Export the fit to `Exp_Fit_` |
| `lmfit` | Write a Python script for lmfit in `Pyt_` |

On the `Ana_` sheet, press the shortcut key to select more `Ana_` workbooks and build ratio tables in `Rto_`. On the `Cmp_` sheet, type `chem` in C10 for chemical shifts, `leg` in A1 for legends, or an `auto` command in A1 for scaling.

## 8. Batch processing

Run the macro `debugAll` from the Macros list, or press the shortcut key with no workbook open.

1. Select any mix of `.txt`, `.xlsx`, `.csv`, `.vms`, `.iso`, `.spe`, `.vgd` and `.xy` files.
2. Enter the elements to identify, for example `C,O,Ti`. The same list is used for every file.
3. Each file is converted, analyzed and saved as `.xlsx` next to the original. A message lists any file that could not be processed.

Notes:

- `.vgd` files are only converted, not analyzed, because they do not contain the photon energy.
- `.spe` and `.xy` files give one workbook per region.
- `.vms` files give one workbook, with one sheet and one `.txt` per region.

### Repeat one setup on many files

Set up one file the way you want, then use these commands to apply it to other workbooks you select:

| Command | Sheet / cell | Applies |
|:--|:--|:--|
| `debug` | Graph, A1 | the calibration and display settings |
| `debugn` | Graph, A1 | the same normalization reference (with `norm`) |
| `debug` | Fit, D1 | the background, fit range and peak setup, then fits |
| `debuga` | Fit, D1 | as `debug`, but each file starts from the previous file's fitted energies, amplitudes and widths |
| `debugf` | Fit, D1 | the N. Area factors (B19:B24) |
| `vamas` | Graph, A1 | combine the spectra of the selected workbooks into one VAMAS file |

Type the command in the workbook you set up (the host), press the shortcut key and select the other workbooks. Each selected workbook is opened, updated (and fitted, for the Fit commands), saved and closed in turn; the host is skipped if you selected it too, and stays open. The copy and chain commands `debugc` and `debugp` are in the advanced version only.

## 9. Exporting

| A1 on Graph or Cmp | Output |
|:--|:--|
| `exp` | `Exp_` sheet with each spectrum as `BE/eV`, ready for text export |
| `expk` | as `exp`, on kinetic energy |
| `expo` | `Exp_` sheet laid out for Origin (long name, units, comment rows) |
| `vms` | VAMAS file `<name>_khe.vms` and a `Vms_` sheet |

On an `Exp_` or `Exp_Fit_` sheet, press the shortcut key to write each pair of columns to its own `.csv` file in the workbook's folder.

## 10. Command reference

| Command | Cell | Sheet | Result |
|:--|:--|:--|:--|
| `elem` | C10 | Graph | ask for elements again |
| `chem` | C10 | Graph, Cmp | show chemical shifts |
| `ana` | C10 | Graph | update the Fit sheet |
| `comp` | D1, G1, J1, … | Graph | add or replace a compared spectrum |
| `auto…`, `offset…` | A1 | Graph, Cmp | scale intensity ([section 5](#scale-intensity-for-comparison)) |
| `leg` | A1 | Graph, Cmp | legend from the `samples` sheet |
| `norm`, `diff` | A1 | Graph | normalize or subtract |
| `edge`, `extr` | A1 | Graph | edge correction or onset extrapolation |
| `exp`, `expk`, `expo` | A1 | Graph, Cmp | export |
| `vms` | A1 | Graph | export VAMAS |
| `vamas` | A1 | Graph | combine several workbooks into one VAMAS file |
| `debug`, `debugn` | A1 | Graph | apply to other workbooks |
| `ana` | D1 | Fit | summarize fits of several workbooks |
| `exp` | D1 | Fit | export fit |
| `lmfit` | D1 | Fit | lmfit Python script |
| `debug`, `debuga`, `debugf` | D1 | Fit | apply to other workbooks |

## 11. Troubleshooting

| Problem | What to check |
|:--|:--|
| "Database Not Found" | `direc` in `CLAM2` points to the folder with `UD.xlsx` |
| Compile error at a Solver line | Tools > References > Solver is ticked in the VBA editor |
| "No solver installed" | Switch on the Solver add-in in Excel |
| A sheet name error | The workbook name is longer than 19 characters |
| "Element: No such an element in database!" | The element or group is spelled as in `UD.xlsx`, without spaces |
| Batch stops at the element box | Click OK, not Cancel |
| Mac asks for file access | Grant access to the folder that holds your data |
| No `.txt` from a VAMAS file | Check the Immediate window (Ctrl+G in the VBA editor) for a `LoadVAMAS: skipped` line; only the REGULAR scan mode is supported |
| An `ABG` or other fit changes nothing | Text in a cell Solver varies stops it without a message. Keep labels out of the background cells B2:C10 and the peak rows 2–10 |
| Solver reports conflicting limits | Check typed values against their limits, for example a BE typed as 4568 instead of 456.8 with an italic or BE-difference constraint |
| Decimal comma (Windows) | The macro switches Excel to a decimal point; if asked, change the Windows number format to `123,456,789.00` |
