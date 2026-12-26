# EX3ms instruction guide (standard version 9.11)

This guide explains how to install EX3ms, load data, and use each sheet the macro creates. Cell addresses refer to the sheets the macro generates. "The shortcut key" means the key you assign to the `CLAM2` macro.

The macro decides what to do from two things: which sheet is active, and what you have typed in a few trigger cells. You type a command in a cell, then press the shortcut key.

The standard version contains everything in the public version. Sections marked **(std)** describe what it adds. This guide is for the standard version 9.11 (`ver = "9.11a"`, file `LoadCLAMv911_std.vb`). The [function reference](Function_reference.md) documents each routine in the code, with formulas and known issues. Pages shared by all editions: [installation guide](../docs/Installation_guide.md), [cheat sheet](../docs/Cheat_sheet.md), [illustrated workflow](../docs/Workflow.md), [background and formulations](../docs/Background_and_formulations.md), [advanced usage](../docs/Advanced_usage.md) and [revision history](../docs/Revision_history.md).

## Contents

1. [Install](#1-install)
2. [Set up the database and settings](#2-set-up-the-database-and-settings)
3. [Load data](#3-load-data)
4. [Workflow and sheet names](#4-workflow-and-sheet-names)
5. [Graph sheet](#5-graph-sheet)
6. [Fit sheet](#6-fit-sheet)
7. [Comparing and summarizing fits](#7-comparing-and-summarizing-fits)
8. [Beamline data (BL3.2Ua)](#8-beamline-data-bl32ua)
9. [Simulation](#9-simulation)
10. [Batch processing](#10-batch-processing)
11. [Exporting](#11-exporting)
12. [Other macros](#12-other-macros)
13. [Command reference](#13-command-reference)
14. [Troubleshooting and known limits](#14-troubleshooting-and-known-limits)

---

## 1. Install

The macro is installed in your Personal Macro Workbook (`PERSONAL.XLSB`), so it is available in every workbook you open. The PDFs `How_to_install_Excel_XPS_macro_win.pdf` and `How_to_install_Excel _XPS_macro_mac.pdf` show each step with screenshots.

1. **Create the Personal Macro Workbook if you don't have one.** In Excel, record any short macro and choose *Store macro in: Personal Macro Workbook*, then stop recording.
2. **Open the VBA editor** with Alt+F11 (Windows) or Tools > Macro > Visual Basic Editor (Mac).
3. **Paste the code.** In `VBAProject (PERSONAL.XLSB)`, open a module, delete its contents, and paste in the whole macro file. The first line must be `Option Explicit`.
4. **Add the Solver reference.** In the VBA editor choose Tools > References and tick *Solver*. If Solver is not listed, first switch it on in Excel under Options > Add-ins > Manage Excel Add-ins > Solver Add-in.
5. **Assign a shortcut key.** In Excel open Macros (Alt+F8), select `PERSONAL.XLSB!CLAM2`, click Options, and assign a key, for example Ctrl+Q.
6. **Save `PERSONAL.XLSB`** when Excel asks on exit.

On a Mac, Excel runs in a sandbox. The first time the macro reads or writes a file in a new folder, macOS asks you to grant access. Select the files or folder it shows and click *Grant Access*.

## 2. Set up the database and settings

### Database folder

1. Put all database files and folders (listed below) into one folder.
2. Point the macro to that folder. Near the top of `Sub CLAM2`, set `direc`. The default is `D:\Excel_XPS_macro\DATA\hideki\XPS\` on Windows.
   - **Windows:** for example `direc = "C:\Data\XPS\"`. If the drive does not exist, the macro stops with "Drive Not Found". If the folder exists but has no `UD.xlsx`, a sample `UD.xlsx` is created. If the folder is missing, the macro offers to create it.
   - **Mac:** the folder must be inside Office's own container, `~/Library/Group Containers/UBF8T346G9.Office/`. Edit the folder names after `UBF8T346G9.Office` in the Mac line. If `UD.xlsx` is missing, the macro stops and shows the folder it expects.

### Database files

| File or folder | Used for |
|:--|:--|
| `SCfactors.txt` | XPS binding energies with Scofield cross sections. Default XPS database |
| `VGfactors.txt` | XPS sensitivity factors of Thermo Avantage |
| `AES_Mrocz.txt` | Auger sensitivity factors of Mroczkowski and Lichtman (electron beam, 3 keV column). Default AES database |
| `AESfactors.txt` | Auger factors of Thermo Avantage |
| `UD.xlsx` | Your own lines. Sheet `XPS`: element, orbital, BE, factor (D1 sets the type: `RSF`, `ASF` or `PSF`). Sheet `AES`: element, transition, KE, factor |
| `Chem/<El>_ch` | Chemical shifts, one tab-delimited file per element, used by `chem` |
| `webCross/` | Photoionization cross sections and asymmetry parameters, used to correct the factors at your photon energy |
| `XAS/<el>.nff` | Atomic scattering factors, used as XAS sensitivity |
| `Gold_CK/` | Gold C K-edge reference spectra (`*_Is.xlsx`, `*_Ip.xlsx`, `*_If.xlsx`) for `cked` |
| `vamas.txt` | Header template for VAMAS export |

### Choosing a database

Each Graph sheet stores its database choice in three hidden cells. The first letter decides:

| Cell | Database | Letters |
|:--|:--|:--|
| KY46 | XPS | `S` = SCfactors (default), `V` = VGfactors, anything else = `UD.xlsx` |
| KY47 | AES | `M` = AES_Mrocz (default), `V` = AESfactors, anything else = `UD.xlsx` |
| KY48 | Chemical shifts | always the `Chem/` folder in this version |

Type a new name in KY46 or KY47, put `elem` in C10 and press the shortcut key to reload. If the chosen file is missing, the macro silently falls back to `SCfactors.txt` or `AES_Mrocz.txt`, and then to `UD.xlsx`. Check KY46 and KY47 to see which one was used.

### Settings at the top of `CLAM2`

| Variable | Default | Meaning |
|:--|:--|:--|
| `windowSize` | 1.3 | Chart size divisor: 1 = large, 2 = small |
| `windowRatio` | 4/3 | Chart width/height |
| `NoCheck` | `"OFF"` | `"OFF"` makes `Check_` sheets for beamline data; `"ON"` skips them (faster); `"Obb"` also makes a `Time_` fluence sheet |
| `ElemD` | `"C,O"` | Default answer in the element box |
| `TimeCheck` | `"0"` | `"yes"` shows the run time; a number shows nothing (recommended on Mac) |
| `fitLimit` | 500 | Fit ranges wider than this (eV) ask for a sub-range |
| `modePre` | 1 | Solver precision: 1 quick, 2 moderate, 3 accurate (slow) |
| `mfp` | 0.6 | Exponent x of the inelastic mean free path, λ ∝ E^x |
| `qe`, `trans` | 0.063162, 0.65 | Gold-mesh quantum efficiency and transmission, for photon flux from Ip |
| `para` | 300 | Column of the hidden parameter block. Up to para/3 = 100 spectra can be compared |
| `maxPeRef` | 285.27 | Reference photon energy (eV) of the C K-edge Ip maximum, used by `ckedip` |
| `A0`, `a1`, `a2`, `gamma`, `lambda` | | Undulator (U60) field and gap parameters for the 1st-harmonic energy |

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

| Format | How | Notes |
|:--|:--|:--|
| VAMAS `.vms` / `.iso` | Open the file and press the shortcut key | One sheet and one `.txt` per region. Kinetic-energy XPS blocks are converted to binding energy. Supports PHI MultiPak and Kratos AXIS Supra (ESCApe) |
| PHI MultiPak `.spe` | Run macro `ImportSPE` | Each region is converted to a VAMAS block and analyzed |
| PHI MultiPak ASCII `.csv` **(std)** | Type `phi` in B1, press the shortcut key; press again | First press writes each region (and each cycle of a depth profile) to its own `.txt` and sets B1 to `multi`. Second press plots all regions on one BE chart |
| Thermo Avantage `.vgd` | Run macro `ImportVGD` | Creates a `KE/eV` sheet. The file has no photon energy, so you are asked for it when you analyze the sheet |
| Thermo Avantage export **(std)** | Open and press the shortcut key | Detected from H1 (`Acq…`/`Exp…`, Excel report, see below) or C2 (`Ele…`, text export: converted to a two-column sheet and analyzed) |
| SPECS Prodigy `.xy` | Run macro `ImportXY` | Repeated scans of a region are averaged. XPS on kinetic energy is converted to binding energy; UPS and AES stay on kinetic energy |
| Kratos ASCII **(std)** | A1 = `Dataset…`; press the shortcut key | Creates a `BE/eV` sheet ready for analysis |
| Scienta SES **(std)** | A1 = `[Info]`, A2 = `Num…`; press the shortcut key | One workbook per region: an angle-integrated `KE/eV` sheet and a `_mat` energy × angle matrix |
| Amptek DppMCA `.mca` **(std)** | A1 = `<<PMCA`; press the shortcut key | Energy calibrated from the file's calibration section; a `PE/eV` sheet and `.txt` are written |
| MultiPak fit tables **(std)** | A1 = `transpose` | The used range is transposed into a `TP_` sheet |

### Thermo Avantage Excel reports (std)

Open the Avantage "reporting Excel" export (`.xls` or `.xlsx`) with an acquisition sheet active (H1 starts with `Acq` or `Exp`) and press the shortcut key. The workbook is saved as `.xlsx` first. Since 9.11 each acquisition sheet is checked for its layout:

- **Single channel** (normal XPS data). Row 15 has the `Kinetic Energy (E)` or `Binding Energy (E)` label, the data start in row 17 and the counts are in column C. The sheet is written to `<workbook>_<sheet>.txt` (two columns, headed `KE/eV` or `BE/eV` and the name), which the macro then analyzes: one Graph and Fit workbook per region. This is unchanged from earlier versions.
- **Multi-channel** (several channeltron detectors). One extra row has `Detector Number (D#)` in column B and the detector numbers 1…N from column C; the next row has the energy label, and there is one count column per detector on the same energy scale. Each detector with any non-zero count is saved as its own workbook `<name>_ch<N>.xlsx` in the same folder, with one sheet of the same name: A1 = `KE/eV` (or `BE/eV`), B1 = the name, energies and counts below. Open any of them and press the shortcut key to analyze it. Detectors that are all zero (unused channels) are skipped.

For the multi-channel case you are asked once per workbook for `<name>`; the default is the source workbook name cut to 15 characters, which keeps `<name>_ch<N>` within the 19-character limit for workbook names, for example `G2_PE650_15k_CAE050` gives `G2_PE650_15k_CA_ch2` … `_ch8`. In a batch the default is used without asking. If one workbook holds several multi-channel sheets, the sheet name is added: `<name>_<sheet>_ch<N>`. Names are cut to 31 characters and the characters `\ / ? * : [ ] < > | "` are removed. A message lists the files saved and the detectors skipped (not shown in a batch).

On a Mac, the import macros and the batch macro are the simplest way to read `.vms`, `.spe`, `.vgd` and `.xy` files, because Excel does not recognize their extensions.

## 4. Workflow and sheet names

Pressing the shortcut key on a data sheet creates a Graph sheet and a Fit sheet. The other sheets are created by commands.

```
Data
├── Check_<name>          every scan of beamline data (exp, exr)
│   └── Eck_<name>        exported scans
├── Photo_<name>          every scan of XAS data, all channels
├── Graph_<name>          calibrate, identify, compare
│   ├── Exp_<name>        exported data (exp)
│   ├── Norm_ / Diff_     normalized or difference spectrum (norm, diff, cked)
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
Calc_<name> → Sim_<name>  simulated spectrum (Sim)
```

## 5. Graph sheet

### Layout

| Cells | Meaning |
|:--|:--|
| B1 | Grating (600, 1200, 2400 lines/mm) or another number |
| B2 | Photon energy (PE). For XAS, a photon-energy shift |
| B3 | Work function (WF). For XAS and AES, the smoothing points for the derivative |
| B4 | Charging shift (Char) |
| B5:B7 | Start, end and step of the energy scale |
| B8 | Number of scans, or a scan selection (below) |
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
| `chem` | Show chemical shifts for the identified elements (from `Chem/`) |
| `ana` | Update the Fit sheet with the current calibration |

### Calibrate automatically (std)

| A1 | Result |
|:--|:--|
| `cali` | Fits the main peak with a Shirley background and sets **B4 (Char)** so that the peak sits at the reference: C 1s at **284.6 eV**, or Au 4f7/2 at **84.0 eV** when the element list starts with `Au`. Runs twice and redraws |
| `calip` | As `cali`, with a polynomial background |

The fit range is found from the minima on each side of the maximum. If no clear peak is found, A1 is reset to `Grating` and nothing changes.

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

Type `comp` in **D1** and press the shortcut key, then select the workbooks to add. Each added spectrum takes three columns, so the next free command cell is G1, then J1, and so on. Typing `comp` over an existing spectrum replaces it. Up to 100 spectra can be compared.

Type `leg` in A1 to build a `samples` sheet, where you can rename each spectrum's legend.

**(std)** Type `char` in A1 to send each compared spectrum's charging shift (row 4 of its columns) and legend back to its own workbook. The plot needs a `samples` sheet (made with `leg`). You then select the workbooks to update.

### Normalize, subtract and correct edges

| A1 | Needs | Result |
|:--|:--|:--|
| `norm` | one compared spectrum | first spectrum divided by the second, in `Norm_` |
| `diff` | one compared spectrum | first spectrum minus the second, in `Diff_` |
| `edge` | — | pre-edge and post-edge lines fitted; spectrum normalized from 0 to 1, in `Edge_`. Ranges are in E2:F3 |
| `extr` | — | baseline and edge lines fitted and extrapolated to the onset (valence-band maximum or secondary-electron cutoff) |
| `cked` **(std)** | `Gold_CK/` folder | C K-edge spectrum divided by the gold reference with the same channel suffix (`_Is`, `_Ip`, `_If`), in `Norm_` |
| `ckedip` **(std)** | `<name>_Ip.xlsx` next to the data | Finds the Ip maximum near 284–286 eV, sets the photon-energy shift B2 = `maxPeRef` − measured maximum, then runs `cked` |

Each result sheet works like a data sheet: press the shortcut key on it to get its own Graph and Fit sheets.

### Higher orders and selected scans

- **C2:** `;100;200;333 eV` marks peaks excited by extra photon energies, such as higher grating orders.
- **B8 (std):** `[1,2-4]` averages only the listed scans. This works for beamline CLAM2 and XAS data, which hold several scans.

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
| C K-edge NEXAFS template **(std)** | `CK` | | |

`BG` fits the background first and the peaks afterwards. `ABG` (active background) optimizes the background together with the peaks. Any other A1 text falls back to Shirley. The active polynomial + Shirley, narrow Shirley, slope and per-peak Shirley backgrounds are in the advanced version only; here use Shirley `ABG` or polynomial + Shirley `BG`.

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

**Sigmoid fits** model a Fermi–Dirac step, $1/(1+\exp(\pm(x-E_F)\cdot 11604.86/T))$, multiplied by a polynomial density of states and added to a polynomial background. E2 is the edge position and E4 the temperature in K. The direction (Fermi edge or cutoff) is chosen from the slope of the data. Making the "Solve FD" or "Solve GC" label italic switches that stage to the Abbe criterion.

**CK template (std).** Type `CK` in A1 and press the shortcut key. The fit range becomes 278–320 eV with an arctangent edge and 15 peaks named `C1s_a` to `C1s_o` at fixed energies (285.38, 284.5, 286.25, 287.43, 288.4, 289.14, 290.28, 292.4, 295.31, 300.5, 302, 305, 308, 310 and 316 eV). After the fit, D25:G28 report the π* area (peaks a + b), the total area and the π* percentage, both from the fitted peaks and from the integral below the energy in G25 (default 287 eV).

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
| *Italic* BE | Limited to the current value ± the range in CY8 |
| Row 19: `(4;` `1;` `3)` | Amplitude ratio 4 : 1 : 3 across the bracketed peaks |
| Row 20: `[` `3.5;` `n3.5]` | BE of the following peaks fixed relative to the first: +3.5 eV and −3.5 eV |

Put each piece of a bracket in a separate peak's cell, from left to right. `n` means a negative shift. A peak cell left empty inside a bracket is not constrained. Ratio and BE-difference constraints are re-solved up to CW17 times (default 10) until they are met within 1 %.

Width and shape limits are on the right of the sheet: CY2/CY3 max/min FWHM1, CY4/CY5 max/min FWHM2, CY6/CY7 max/min shape, CY8 the BE range for italic peaks.

### Wide spectra

If the energy range is wider than 500 eV (`fitLimit`), the macro asks for a sub-range, for example `320:350eV`. The fit is done on a new `Fit_BE320-350` sheet, so you can fit several regions of one survey.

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
| `ana` | Select other fitted workbooks. Their peak energies, areas and widths are tabulated in `Ana_`, and their background-subtracted spectra are overlaid in `Cmp_`. Ignored on a Sigmoid fit sheet |
| `exp` | Export the fit to `Exp_Fit_` |
| `expb` | As `exp`, with each peak drawn on top of the background |
| `lmfit` | Write a Python script for lmfit in `Pyt_` |

On the `Ana_` sheet, press the shortcut key to select more `Ana_` workbooks and build ratio tables in `Rto_`. On the `Cmp_` sheet, type `chem` in C10 for chemical shifts, `leg` in A1 for legends, or an `auto` command in A1 for scaling.

## 8. Beamline data (BL3.2Ua) (std)

These templates read the SLRI BL3.2Ua data files as written by the beamline software. They are detected from cell A2 (first five characters). Data starts in a fixed row, so they do not work with other file layouts.

| A2 | Data | What you get |
|:--|:--|:--|
| `CLAM2` | XPS from the CLAM2 analyzer | Photon energy, pass energy, KE range, step, grating and scan count are read from the header. The spectrum is CPS/Ip (or CPS if Ip is zero). Multiple scans are averaged; an incomplete last scan is dropped. A `Check_` sheet shows every scan of CPS, Ie, Ip and CPS/Ip |
| `Photo` / `Quick` | XAS | Mode is chosen from the header: F7 = `If` fluorescence (TFY), split into `_Is`, `_If`, `_Ip` workbooks; F7 = `GAP` varied-gap XAS; otherwise TEY at fixed gap. Creates `Photo_` (every scan, all channels), `Check_` (averages), Graph and Fit, and a text file per channel |
| `Photo` + D7 `Photon Flux` | Photodiode flux | Asks for the U60 gap or 1st-harmonic energy, then converts the diode current to photon flux with the AXUV100 quantum efficiency |
| `Energ` | Grating scan at fixed gap | Asks for the U60 gap or 1st-harmonic energy |
| `Beam ` / `Scan ` | Manual beam scan | Position against Is, Ip and Im |
| `M0 Po` | M0 mirror scan | Position against Ip and Ie |

On `Check_` and `Photo_` sheets:

| A1 | Result |
|:--|:--|
| `exp` | Normalized per-scan data to `Eck_<name>` as `KE/eV` or `PE/eV` pairs, labelled `<name>_<scan>` |
| `exr` | Raw per-scan data to `Eck_<name>` with `ME/eV` |

Set `NoCheck = "ON"` in `CLAM2` to skip the `Check_` sheets when you only need the averaged spectrum.

## 9. Simulation (std)

1. Type `Sim` in A1 of an empty sheet and press the shortcut key. The sheet is renamed `Calc_<name>` and filled with a parameter template: B1 `XPS` or `XAS`, photon energy, work function, charging, KE range and step, elements (B9), Gaussian FWHM for XPS and Auger peaks, XPS/Auger ratio, and the background parameters.
2. Edit the parameters and press the shortcut key again. A `Sim_<name>` sheet is built with Gaussian XPS and Auger peaks from the database, a cumulative (Shirley-like) background and a lognormal secondary-electron background.
3. `Sim_` behaves like a data sheet: press the shortcut key on it to get Graph and Fit sheets.

## 10. Batch processing

Run the macro `debugAll` from the Macros list, or press the shortcut key with no workbook open.

1. Select any mix of `.txt`, `.xlsx`, `.csv`, `.vms`, `.iso`, `.spe`, `.vgd`, `.xy` and `.mca` files.
2. Enter the elements to identify, for example `C,O,Ti`.
   **(std)** Leave the box blank to read the element from each file name. A name like `111216_0459_O1s` gives O; otherwise the name is split at `_` and the last token such as `C1s`, `Cu2p3` or `ZnLMM` gives the element.
3. Each file is converted, analyzed and saved as `.xlsx` next to the original. A message lists any file that could not be processed.

Notes:

- `.vgd` files are only converted, not analyzed, because they do not contain the photon energy.
- `.spe` and `.xy` files give one workbook per region.
- `.vms` files give one workbook, with one sheet and one `.txt` per region.
- `.csv` files are treated as PHI MultiPak exports (B1 is set to `phi`).
- If you select any `.mca` file, the batch runs in MCA mode and the element box can be cancelled.

### Repeat one setup on many files

Set up one file the way you want, then use these commands to apply it to other workbooks you select:

| Command | Sheet / cell | Applies |
|:--|:--|:--|
| `debug` | Graph, A1 | the calibration, display and database settings |
| `debugn` | Graph, A1 | the same normalization reference (with `norm`) |
| `char` | Graph, A1 | each compared spectrum's charging shift, back to its own workbook |
| `vamas` | Graph, A1 | combine the spectra of the selected workbooks into one VAMAS file |
| `debug` | Fit, D1 | the background, fit range and peak setup, then fits |
| `debuga` | Fit, D1 | as `debug`, but each file starts from the previous file's fitted energies, amplitudes and widths |
| `debugf` | Fit, D1 | the N. Area factors (B19:B24) |

Type the command in the workbook you set up (the host), press the shortcut key and select the other workbooks. Each selected workbook is opened, updated (and fitted, for the Fit commands), saved and closed in turn; the host is skipped if you selected it too, and stays open. The copy and chain commands `debugc` and `debugp` are in the advanced version only.

## 11. Exporting

| A1 on Graph or Cmp | Output |
|:--|:--|
| `exp` | `Exp_` sheet with each spectrum as `BE/eV`, ready for text export |
| `expk` | as `exp`, on kinetic energy |
| `expo` | `Exp_` sheet laid out for Origin (long name, units, comment rows) |
| `vms` | VAMAS file `<name>_khe.vms` and a `Vms_` sheet |

On an `Exp_`, `Exp_Fit_` or `Eck_` sheet, press the shortcut key to write each pair of columns to its own `.csv` file in the workbook's folder.

## 12. Other macros

Run these from the Macros list (Alt+F8):

| Macro | What it does |
|:--|:--|
| `ImportSPE`, `ImportVGD`, `ImportXY` | Import instrument files (section 3) |
| `debugAll` | Batch processing (section 10) |
| `CleanPlotStd` | On the active chart, makes every data line 2 pt and 70 % transparent |
| `UDsamples` | Writes sample `XPS`, `AES` and `Notes` sheets into the active new workbook, to start a `UD.xlsx` |
| `SolverInstall1`, `SolverInstall2` | Re-install the Solver add-in and its reference (needs *Trust access to the VBA project object model*) |
| `requestFileAccess` | Mac: asks for access to the files listed in `direc/file_list.xlsx` from E5 down |
| `TestSendToLogFile` | Appends the current workbook, sheet and command to `User Log File.txt` in the database folder |

Other routines also appear in the Macros list but expect settings made by `CLAM2`; do not run them directly.

## 13. Command reference

| Command | Cell | Sheet | Result |
|:--|:--|:--|:--|
| `elem` | C10 | Graph | ask for elements again |
| `chem` | C10 | Graph, Cmp | show chemical shifts |
| `ana` | C10 | Graph | update the Fit sheet |
| `comp` | D1, G1, J1, … | Graph | add or replace a compared spectrum |
| `auto…`, `offset…` | A1 | Graph, Cmp | scale intensity ([section 5](#scale-intensity-for-comparison)) |
| `leg` | A1 | Graph, Cmp | legend from the `samples` sheet |
| `cali`, `calip` | A1 | Graph | automatic charge calibration on C 1s or Au 4f |
| `char` | A1 | Graph | send charging shifts back to each compared workbook |
| `norm`, `diff` | A1 | Graph | normalize or subtract |
| `cked`, `ckedip` | A1 | Graph | C K-edge normalization by the gold reference |
| `edge`, `extr` | A1 | Graph | edge correction or onset extrapolation |
| `exp`, `expk`, `expo` | A1 | Graph, Cmp | export |
| `vms` | A1 | Graph | export VAMAS |
| `vamas` | A1 | Graph | combine several workbooks into one VAMAS file |
| `debug`, `debugn` | A1 | Graph | apply to other workbooks |
| `[1,2-4]` | B8 | Graph | average selected scans |
| `;100;200 eV` | C2 | Graph | mark higher-order peaks |
| `exp`, `exr` | A1 | Check, Photo | export individual scans |
| `ana` | D1 | Fit | summarize fits of several workbooks |
| `exp`, `expb` | D1 | Fit | export fit |
| `lmfit` | D1 | Fit | lmfit Python script |
| `debug`, `debuga`, `debugf` | D1 | Fit | apply to other workbooks |
| `CK` | A1 | Fit | C K-edge NEXAFS template |
| `phi` | B1 | Data | split a MultiPak CSV export |
| `Sim` | A1 | Data | start a simulation |
| `transpose` | A1 | Data | transpose a table into `TP_` |

## 14. Troubleshooting and known limits

| Problem | What to check |
|:--|:--|
| "Database Not Found" / "Drive Not Found" | `direc` in `CLAM2` points to the folder with the database files |
| Compile error at a Solver line | Tools > References > Solver is ticked in the VBA editor |
| "No solver installed" | Switch on the Solver add-in in Excel, or run `SolverInstall1` |
| A sheet name error | The workbook name is longer than 19 characters |
| "Element: No such an element in database!" | The element or group is spelled as in the database, without spaces |
| Peaks marked at odd positions | KY46/KY47 show which database was really loaded; a missing file falls back silently |
| `chem` does nothing | The `Chem/` folder is missing from the database folder |
| "A gold C K edge reference data is not available" | Copy `Gold_CK/` into the database folder |
| "is ill-formed" on CLAM2 data | The first KE in row 22 does not match the start KE in the header |
| Batch stops at the element box | Click OK, not Cancel |
| Mac asks for file access | Grant access to the folder that holds your data |
| No `.txt` from a VAMAS file | Check the Immediate window (Ctrl+G in the VBA editor) for a `LoadVAMAS: skipped` line; only the REGULAR scan mode is supported |
| An `ABG` or other fit changes nothing | Text in a cell Solver varies stops it without a message. Keep labels out of the background cells B2:C10 and the peak rows 2–10 |
| Solver reports conflicting limits | Check typed values against their limits, for example a BE typed as 4568 instead of 456.8 with an italic or BE-difference constraint |
| Decimal comma (Windows) | The macro switches Excel to a decimal point; if asked, change the Windows number format to `123,456,789.00` |

Known limits in this version:

- A background typed in A1 that this version does not have falls back to Shirley.
- The chemical-shift database choice (KY48) has no effect; the `Chem/` folder is always used.
- Beamline templates only read the BL3.2Ua file layout.
