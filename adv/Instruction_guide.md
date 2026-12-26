# EX3ms instruction guide (advanced version 9.11)

This guide explains how to install EX3ms, load data, and use each sheet the macro creates. Cell addresses refer to the sheets the macro generates. "The shortcut key" means the key you assign to the `CLAM2` macro.

The macro decides what to do from two things: which sheet is active, and what you have typed in a few trigger cells. You type a command in a cell, then press the shortcut key.

This guide is for the advanced version 9.11 (`ver = "9.11"`, file `LoadCLAMv911_adv.vb`), which contains everything in the public and standard versions. The [function reference](Function_reference.md) documents each routine in the code, with formulas and known issues. Pages shared by all editions: [installation guide](../docs/Installation_guide.md), [cheat sheet](../docs/Cheat_sheet.md), [illustrated workflow](../docs/Workflow.md), [background and formulations](../docs/Background_and_formulations.md), [advanced usage](../docs/Advanced_usage.md) and [revision history](../docs/Revision_history.md).

## Contents

1. [Install](#1-install)
2. [Set up the database and settings](#2-set-up-the-database-and-settings)
3. [Load data](#3-load-data)
4. [Workflow and sheet names](#4-workflow-and-sheet-names)
5. [Graph sheet](#5-graph-sheet)
6. [Fit sheet](#6-fit-sheet)
7. [Fit errors, Monte Carlo and bootstrap](#7-fit-errors-monte-carlo-and-bootstrap)
8. [Comparing and summarizing fits](#8-comparing-and-summarizing-fits)
9. [Beamline data (BL3.2Ua)](#9-beamline-data-bl32ua)
10. [Simulation, histograms and other tools](#10-simulation-histograms-and-other-tools)
11. [Batch processing](#11-batch-processing)
12. [Exporting](#12-exporting)
13. [Other macros](#13-other-macros)
14. [Command reference](#14-command-reference)
15. [Troubleshooting and known limits](#15-troubleshooting-and-known-limits)

---

## 1. Install

The macro is installed in your Personal Macro Workbook (`PERSONAL.XLSB`), so it is available in every workbook you open. The PDFs `How_to_install_Excel_XPS_macro_win.pdf` and `How_to_install_Excel _XPS_macro_mac.pdf` show each step with screenshots.

1. **Create the Personal Macro Workbook if you don't have one.** In Excel, record any short macro and choose *Store macro in: Personal Macro Workbook*, then stop recording.
2. **Open the VBA editor** with Alt+F11 (Windows) or Tools > Macro > Visual Basic Editor (Mac).
3. **Add the code.** In `VBAProject (PERSONAL.XLSB)`, either import `LoadCLAMv911_adv.vb` with File > Import File, or open a module, delete its contents, and paste in the whole file. The first line must be `Option Explicit`. When you update, remove or empty the module of the older version first, so that only one copy of each macro remains.
4. **Add references.** In the VBA editor choose Tools > References and tick *Solver*. On Windows, also tick *Microsoft PowerPoint Object Library* for the PowerPoint export. If Solver is not listed, first switch it on in Excel under Options > Add-ins > Manage Excel Add-ins > Solver Add-in.
5. **Assign shortcut keys.** In Excel open Macros (Alt+F8), select `PERSONAL.XLSB!CLAM2`, click Options, and assign a key, for example Ctrl+Q. Optionally assign Ctrl+P to `PushChartsToPPT`.
6. **Save `PERSONAL.XLSB`** when Excel asks on exit.

On a Mac, Excel runs in a sandbox. The first time the macro reads or writes a file in a new folder, macOS asks you to grant access. Select the files or folder it shows and click *Grant Access*.

## 2. Set up the database and settings

### Database folder

1. Put all database files and folders (listed below) into one folder.
2. Point the macro to that folder. Near the top of `Sub CLAM2`, set `direc`. The default is `C:\Data\Hideki\XPS\` on Windows.
   - **Windows:** if the drive does not exist, the macro stops with "Drive Not Found". If the folder exists but has no `UD.xlsx`, a sample `UD.xlsx` is created. If the folder is missing, the macro offers to create it.
   - **Mac:** the folder must be inside Office's own container, `~/Library/Group Containers/UBF8T346G9.Office/`. Edit the folder names after `UBF8T346G9.Office` in the Mac line. If `UD.xlsx` is missing, the macro stops and shows the folder it expects.

On Windows, every run appends a line (workbook, sheet, command, time) to `User Log File.txt` in the database folder.

### Database files

| File or folder | Used for |
|:--|:--|
| `VGfactors.txt` | XPS factors of Thermo Avantage. Default XPS database |
| `SCfactors.txt` | XPS binding energies with Scofield cross sections (CXRO) |
| `TCfactors.txt` | XPS Tech DB |
| `VPfactors.txt` | XPS factors of PHI VersaProbe II |
| `XPS_AMRSF.txt` | XPS average matrix relative sensitivity factors (NPL) |
| `OSfactors.txt` | XPS factors of Scienta |
| `CasaXPS.txt` | CasaXPS library |
| `AESfactors.txt` | Auger factors of Thermo Avantage. Default AES database |
| `AESfactors_10.txt` | Auger factors, VG 10 keV electron beam, CRR 4 |
| `VAfactors.txt` | Auger factors of PHI (Al Kα) |
| `AES_Mrocz.txt` | Auger factors of Mroczkowski and Lichtman (electron beam, 3 keV column) |
| `AES_AMRSF.txt` | Auger AMRSF (NPL, 5 keV column) |
| `UD.xlsx` | Your own lines. Sheet `XPS`: element, orbital, BE, factor (D1 sets the type: `RSF`, `ASF` or `PSF`). Sheet `AES`: element, transition, KE, factor |
| `Chem/<El>_ch` | Chemical shifts (Tech DB), one tab-delimited file per element |
| `chemid.txt` | Chemical shifts of PHI (semicolon-delimited) |
| `webCross/` | Photoionization cross sections and asymmetry parameters |
| `XAS/<el>.nff` | Atomic scattering factors, used as XAS sensitivity |
| `Gold_CK/` | Gold C K-edge reference spectra (`*_Is.xlsx`, `*_Ip.xlsx`, `*_If.xlsx`) for `cked` |
| `vamas.txt` | Header template for VAMAS export |
| `file_list.xlsx` | Mac only: files to grant access to with `requestFileAccess` |

### Choosing a database

Each Graph sheet stores its database choice in three hidden cells. The first letter decides:

| Cell | Database | Letters |
|:--|:--|:--|
| KY46 | XPS | `V` VGfactors (default), `S` SCfactors, `T` TCfactors, `P` VPfactors, `A` XPS_AMRSF, `O` OSfactors, `C` CasaXPS, anything else `UD.xlsx` |
| KY47 | AES | `V` AESfactors (default), `VG10` AESfactors_10, `P` VAfactors, `M` AES_Mrocz, `A` AES_AMRSF, anything else `UD.xlsx` |
| KY48 | Chemical shifts | `T` Chem/ folder (default), `P` chemid.txt |

Type a new name, put `elem` in C10 and press the shortcut key to reload. Typing `Casa…` or `VG…` in A1 also switches the XPS database. If the chosen file is missing, the macro silently falls back to `SCfactors.txt` or `AES_Mrocz.txt`, and then to `UD.xlsx`. Check KY46 and KY47 to see which one was used.

### Settings at the top of `CLAM2`

| Variable | Default | Meaning |
|:--|:--|:--|
| `windowSize` | 1.3 | Chart size divisor: 1 = large, 2 = small |
| `windowRatio` | 4/3 | Chart width/height |
| `NoCheck` | `"OFF"` | `"OFF"` makes `Check_` sheets for beamline data; `"ON"` skips them (faster); `"Obb"` also makes a `Time_` fluence sheet |
| `ElemD` | `"C,O"` | Default answer in the element box |
| `TimeCheck` | `"0"` | `"yes"` shows the run time; a number shows nothing (recommended on Mac) |
| `fitLimit` | 1000 | Fit ranges wider than this (eV) ask for a sub-range |
| `modeEng` | 1 | Solver engine: 1 GRG Nonlinear, 3 Evolutionary (slow) |
| `modePre` | 1 | Solver precision: 1 quick, 2 moderate, 3 accurate (slow) |
| `mfp` | 0.6 | Exponent x of the inelastic mean free path, λ ∝ E^x |
| `qe`, `trans` | 0.063162, 0.65 | Gold-mesh quantum efficiency and transmission, for photon flux from Ip |
| `para` | 300 | Column of the hidden parameter block. Up to para/3 = 100 spectra can be compared |
| `maxPeRef` | 285.32 | Reference photon energy (eV) of the C K-edge Ip maximum, used by `ckedip` |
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
| `EE/eV` | electron energy loss (EELS) | — | energy loss | yes |
| `ME/eV` | any other x-axis | — | position | yes |
| `QE/eV` | residual gas analyzer | — | mass | yes |
| `GE/eV` | grating scan at fixed undulator gap | gap or 1st harmonic | PE | no |
| `FE/eV` | photodiode scan (column C becomes the diode quantum efficiency) | gap or 1st harmonic | PE | no |

To skip the photon-energy question, type the source in B1: `AlKa` (1486.6 eV), `MgKa` (1253.6 eV), or `PE: 650 eV` for any other value. When the question appears, Cancel switches the spectrum to AES mode.

If C1 also contains an `E/eV` label, the sheet is treated as several spectra side by side and each pair of columns is exported to its own `.txt` file.

### Name your workbook

The workbook name becomes the data sheet name, and every other sheet name adds a prefix to it (`Graph_`, `Fit_`, `Norm_`, …). Keep the workbook name to **19 characters or fewer**, not counting the extension. A text or CSV file is saved as `.xlsx` the first time you run the macro.

### Instrument files

| Format | How | Notes |
|:--|:--|:--|
| VAMAS `.vms` / `.iso` | Open the file and press the shortcut key | One sheet and one `.txt` per region. Kinetic-energy XPS blocks are converted to binding energy. Supports PHI MultiPak and Kratos AXIS Supra (ESCApe) |
| PHI MultiPak `.spe` | Run macro `ImportSPE` | Each region is converted to a VAMAS block and analyzed |
| PHI MultiPak ASCII `.csv` | Type `phi` in B1, press the shortcut key; press again | First press writes each region (and each cycle) to its own `.txt` and sets B1 to `multi`. Second press plots all regions |
| PHI MultiPak ARXPS `.csv` | Type `ang` in B1 | Angle blocks are tabulated side by side from D4, for thickness evaluation |
| PHI MultiPak fit `.csv` | A1 = `Cycle…` | All fitted curves are plotted |
| PHI MultiPak atomic concentration (text) | A3 contains `File` | 100 % stacked chart of concentrations per sample |
| PHI MultiPak fit summary (text) | A1 = `Curve…` | Rearranged into a table per element and parameter |
| Thermo Avantage `.vgd` | Run macro `ImportVGD` | Creates a `KE/eV` sheet; you are asked for the photon energy when you analyze it |
| Thermo Avantage export | Open and press the shortcut key | Detected from H1 (`Acq…`/`Exp…`, Excel report, see below) or C2 (`Ele…`, text export) |
| SPECS Prodigy `.xy` | Run macro `ImportXY` | Repeated scans averaged; XPS on KE converted to BE; UPS and AES stay on KE |
| Kratos ASCII | A1 = `Dataset…` | Creates a `BE/eV` sheet |
| NECTEC (NCTC) | A1 = `Regions` (one sheet) or `Quantif…` (all sheets) | Each "Binding energy / Spectrum" pair written as a `BE/eV` `.txt` |
| Scienta SES | A1 = `[Info]`, A2 = `Num…` | One workbook per region with an energy × angle matrix |
| Amptek DppMCA `.mca` | A1 = `<<PMCA` | Energy calibrated from the file; `PE/eV` sheet and `.txt` |
| PEG grating efficiency | A1 = `# Input…` | `PE/eV` against efficiency, analyzed automatically |
| MultiPak fit tables | A1 = `transpose` | The used range is transposed into a `TP_` sheet |

### Thermo Avantage Excel reports

Open the Avantage "reporting Excel" export (`.xls` or `.xlsx`) with an acquisition sheet active (H1 starts with `Acq` or `Exp`) and press the shortcut key. The workbook is saved as `.xlsx` first. Since 9.11 each acquisition sheet is checked for its layout:

- **Single channel** (normal XPS data). Row 15 has the `Kinetic Energy (E)` or `Binding Energy (E)` label, the data start in row 17 and the counts are in column C. The sheet is written to `<workbook>_<sheet>.txt` (two columns, headed `KE/eV` or `BE/eV` and the name), which the macro then analyzes: one Graph and Fit workbook per region. This is unchanged from earlier versions.
- **Multi-channel** (several channeltron detectors). One extra row has `Detector Number (D#)` in column B and the detector numbers 1…N from column C; the next row has the energy label, and there is one count column per detector on the same energy scale. Each detector with any non-zero count is saved as its own workbook `<name>_ch<N>.xlsx` in the same folder, with one sheet of the same name: A1 = `KE/eV` (or `BE/eV`), B1 = the name, energies and counts below. Open any of them and press the shortcut key to analyze it. Detectors that are all zero (unused channels) are skipped.

For the multi-channel case you are asked once per workbook for `<name>`; the default is the source workbook name cut to 15 characters, which keeps `<name>_ch<N>` within the 19-character limit for workbook names, for example `G2_PE650_15k_CAE050` gives `G2_PE650_15k_CA_ch2` … `_ch8`. In a batch the default is used without asking. If one workbook holds several multi-channel sheets, the sheet name is added: `<name>_<sheet>_ch<N>`. Names are cut to 31 characters and the characters `\ / ? * : [ ] < > | "` are removed. A message lists the files saved and the detectors skipped (not shown in a batch).

## 4. Workflow and sheet names

```
Data
├── Check_<name>          every scan of beamline data (exp, exr)
│   └── Eck_<name>        exported scans
├── Photo_<name>          every scan of XAS data, all channels
├── Time_<name>           fluence and time series (NoCheck = "Obb")
├── Graph_<name>          calibrate, identify, compare
│   ├── Exp_<name>        exported data (exp, expo, exps, xdi)
│   ├── Norm_ / Diff_     normalized or difference spectrum (norm, diff, cked, geha)
│   │   └── Graph_Norm_ → Fit_Norm_
│   ├── Edge_ / Extr_     edge correction or onset extrapolation (edge, extr)
│   ├── Lcmb_             linear combination (lcmb)
│   └── Vms_<name>        VAMAS export (vms)
└── Fit_<name>            background and peak fitting
    ├── Fit_BE<range>     fit of a sub-range of a wide spectrum
    ├── Exp_Fit_<name>    exported fit (exp), Monte Carlo or bootstrap (monte, strap)
    ├── Err_<name>        parameter errors (error)
    ├── Pyt_<name>        lmfit Python script (lmfit)
    ├── Ana_<name>        table of fit results from several files (ana)
    │   └── Rto_<name>    ratios between files
    └── Cmp_<name>        background-subtracted spectra of those files
Calc_<name> → Sim_<name>  simulated spectrum (Sim)
Histo_<name> → Bin2d_     histogram and 2-D binning (hist)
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
| LB42 | Spike-removal factor (set by `noise`) |
| LB43 | Savitzky–Golay smoothing points: 5, 11 or 29 (0 = off) |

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

### Calibrate automatically

| A1 | Result |
|:--|:--|
| `cali` | Fits the main peak with a Shirley background and sets **B4 (Char)** so that the peak sits at the reference: C 1s at **284.6 eV**, or Au 4f7/2 at **84.0 eV** when the element list starts with `Au`. Runs twice and redraws |
| `calip` | As `cali`, with a polynomial background |
| `cali1` … `cali9` | Starts the fit with this number of peaks. For carbon, `cali3` uses a C–C / C–O / C=O template (BE offsets 1.9 and 3.9 eV), and `cali4` adds a C–M peak fixed at 282 eV |
| `cali` on EELS data | When B10 is `+shift`, the elastic peak is set to 0 eV through B2 |

The fit range is found from the minima on each side of the maximum. If no clear peak is found, A1 is reset to `Grating` and nothing changes.

### Remove noise and smooth

- **`noise` / `noiseN` in A1:** a point is replaced by the mean of its neighbours when $|y_i - (y_{i-1}+y_{i+1})/2| > N\,|y_{i-1} - y_{i+1}|$. The default N is 5. N is stored in LB42 and applied at every redraw; set LB42 to 0 to switch it off.
- **LB43:** type 5, 11 or 29 to apply a Savitzky–Golay smoothing with that many points to the displayed intensity.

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

Type `leg` in A1 to build a `samples` sheet, where you can rename each spectrum's legend. Type `char` in A1 to send each compared spectrum's charging shift and legend back to its own workbook (needs the `samples` sheet).

### Normalize, subtract, combine and correct edges

| A1 | Needs | Result |
|:--|:--|:--|
| `norm` | one compared spectrum | first spectrum divided by the second, in `Norm_` |
| `diff` | one compared spectrum | first spectrum minus the second, in `Diff_` |
| `lcmb` | two or more compared spectra | the first spectrum fitted as a weighted sum of the others. A table to the right of the last spectrum shows weights, ratio %, the energy range, chi² and R-factor; edit the range or bold a weight to fix it, and run again |
| `edge` | — | pre-edge and post-edge lines fitted; spectrum normalized from 0 to 1, in `Edge_`. Ranges are in E2:F3 |
| `extr` | — | baseline and edge lines fitted and extrapolated to the onset (valence-band maximum or secondary-electron cutoff); the onset is in the table to the right |
| `cked` | `Gold_CK/` folder | C K-edge spectrum divided by the gold reference with the same channel suffix (`_Is`, `_Ip`, `_If`), in `Norm_` |
| `ckedip` | `<name>_Ip.xlsx` next to the data | Finds the Ip maximum near 284–286 eV, sets the photon-energy shift B2 = `maxPeRef` − measured maximum, fits the Ip edge with an arctangent and a Gaussian at `maxPeRef` to refine B2, then runs `cked` |
| `geha` | `<name>_<N+1>.xlsx` next to `<name>_<N>` | Divides by the next harmonic's grating scan, for higher-order correction |

Each result sheet works like a data sheet: press the shortcut key on it to get its own Graph and Fit sheets.

### Higher orders and selected scans

- **C2:** `;100;200;333 eV` marks peaks excited by extra photon energies, such as higher grating orders.
- **B8:** `[1,2-4]` averages only the listed scans. This works for beamline CLAM2 and XAS data, which hold several scans.

## 6. Fit sheet

The Fit sheet is created with an initial guess based on the identified peaks inside the fit range. Press the shortcut key on it to fit. Press it again to refine; each run starts from the last result.

### Layout

| Cells | Meaning |
|:--|:--|
| A1:C1 | Background type (drop-down lists) |
| A2:C10 | Background parameters |
| A13 / B13 | Number of peaks |
| A14 / B14 | Fit target: `Solve chi^2` or `Solve Abbe` (drop-down), and its value |
| B16, B17 | Start and end of the fit range |
| B19:B24 | Factors for the N. Area: pass energy (CAE), grating, IMFP exponent, transmission a and b, angle θ |
| A26:B29 | Figures of merit: reduced chi², Abbe, R-factor, adjusted R² |
| D1 | Command cell |
| E1 onward | One column per peak |
| CW11 | `squares` (least squares) or `absolute` (least absolute deviations) |
| CY2:CY9 | Limits (below) and the GL form (`Sum`, `Product`, `MultiPak`, `Fano`) |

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
| 8–10 | Options a–c (skew, tail or asymmetry parameters) |
| 11 | Form (peak shape code, below) |
| 12 | Asymmetry parameter β, for the angle correction |
| 14 | Sensitivity factor |
| 15–17 | P. Area, S. Area, N. Area |
| 19 | Amplitude ratio constraint |
| 20 | BE difference constraint |
| 21–24 | T.I., S.I., N.I. areas (trapezoidal) and corrected RSF |

To fit a different number of peaks, change B13. New peaks are copied from the last one and shifted slightly in energy.

### Backgrounds

Choose from the lists in A1:C1. Two letters are enough, for example `sh` for Shirley. `BG` fits the background first and the peaks afterwards. `ABG` (active background) optimizes the background together with the peaks. Bold background parameters stay fixed.

| Background | A1 | B1 | C1 |
|:--|:--|:--|:--|
| [Shirley](https://doi.org/10.1103/PhysRevB.5.4709), iterative (Proctor–Sherwood) | `Shirley` | `BG` / `ABG` | |
| Shirley, iterated as cell formulas | `Shirley` | `Iterated` | `BG` |
| Shirley, virtual (from neighbouring points) | `Shirley` | `Virtual` | `BG` / `ABG` |
| Shirley, per peak (row 10 = step strength s_i of each peak) | `Shirley` | `Peak` | `ABG` |
| Shirley + Tougaard | `Shirley` | `Tougaard` | `BG` / `ABG` |
| Narrow Shirley (step with plateau Tw and decay sd + Tougaard + cubic) | `Narrow` | `Shirley` | `BG` / `ABG` |
| [Slope Shirley](https://doi.org/10.1016/j.elspec.2013.07.006) | `Slope` | `Shirley` | `BG` / `ABG` |
| [Tougaard](https://doi.org/10.1002/sia.740110902) | `Tougaard` | `BG` | |
| Polynomial (x normalized to −1…1) | `Polynominal` | `BG` / `ABG` | |
| Polynomial (x not normalized) | `Polynominal` | `Normal` | `BG` / `ABG` |
| Polynomial + Shirley | `Polynominal` | `Shirley` | `BG` / `ABG` |
| Polynomial + Tougaard | `Polynominal` | `Tougaard` | `BG` / `ABG` |
| Polynomial, asymmetric least squares (λ in B6) | `Polynominal` | `AsLS` | `BG` / `ABG` |
| Polynomial on pre- and post-edge points | `Polynominal` | `Edge` | `BG` / `ABG` |
| [Error function](https://doi.org/10.1063/1.453902) (XAS edge) | `Erf` | `BG` | |
| [Arctangent](https://doi.org/10.1103/RevModPhys.31.616) (XAS edge) | `Arctan` | `BG` / `ABG` | |
| [Victoreen](https://doi.org/10.1103/PhysRevB.11.4825) (XAS pre-edge) | `Victoreen` | `BG` / `ABG` | |
| Lognormal (σ, shift, amplitude) | `Lognormal` | `BG` / `ABG` | |
| Double exponential | `Double` | `Exponential` | `BG` / `ABG` |
| C K-edge NEXAFS template | `CK` | | |

Any other A1 text falls back to Shirley.

### Active backgrounds (ABG)

With `ABG`, Solver varies the background parameters and the peaks in one run. The backgrounds that are not built from the peaks (polynomial, also with Tougaard, AsLS or edge points; Shirley + Tougaard; Victoreen; Arctangent; lognormal; double exponential) simply add their parameters to the fit; bold parameters stay fixed. Error function always shows `BG`: its step is fitted on its own first, then the peaks.

The **Shirley family** in `ABG` (Shirley, polynomial + Shirley, per-peak, slope and narrow Shirley; not Shirley + Tougaard) is built from the fitted peaks, not from the data, following Herrera-Gomez et al., *J. Phys. Chem. C* **129**, 22624 (2025). The step at each point grows with the area of the fitted peaks below that point, so the background changes with every Solver trial. The formulas are in [background and formulations](../docs/Background_and_formulations.md).

**Shirley `ABG`** (the SVSC form):

| Cell | Meaning |
|:--|:--|
| B2:B10 | Settings of the static Shirley (tolerance, iterations, …). Fixed in `ABG` |
| C2 (`I_start`) | Background level at the first row of the fit range: the high-BE end on a BE scale, the low-energy end for photon energy (`Ab`). Fitted within ± C5 % of the data there |
| C3 (`I_end`) | Background level at the last row: the low-BE end, or the high-energy end for photon energy. Fitted within ± C5 % of the data there |
| C4 (`Sf. eV-1`) | The Shirley parameter s = \|C2 − C3\| / (ΔE·ΣP) in eV⁻¹, where P is the sum of the fitted peaks and ΔE the energy step. Calculated, not fitted |
| C5 (`% Sf varied`) | The ± % limit for C2 and C3 (40 on a new fit). Fixed |

Bold C2 or C3 is fixed. Solver also keeps the high-energy end at or above the low-energy end (C2 ≥ C3 on BE, C3 ≥ C2 for photon energy), so the step never turns negative (s ≥ 0). This rule is left out when both C2 and C3 are bold, or when the ± C5 % limits do not allow it; a spectrum that slopes the other way then still fits. The same C2:C5 cells and the same rule apply to polynomial + Shirley, per-peak and slope Shirley below.

**Polynomial + Shirley `ABG`:** background = B6 × (Shirley step between C2 and C3) + (1 − B6) × (B7 + B8 x + B9 x² + B10 x³), with x the fit range scaled to −1…1. B6 (0–1) and B7:B10 are fitted; B2:B5 are fixed.

**Per-peak Shirley** (`Shirley` / `Peak` / `ABG`, always active): each peak has its own step strength s_i in row 10 of its column (0–1 eV⁻¹, fitted; bold = fixed), and the steps are added to the low-end level. C2 and C3 are fitted as above. On a new fit each s_i starts at the whole-spectrum value of s (0.05 if that is above 1).

**Slope Shirley** (`Slope` / `Shirley` / `ABG`): C2, C3 and the Shirley fraction B8 (0–1) are fitted; B2:B7, C4 and C5 are fixed in the main fit. The rest of the step (1 − B8) rises as the running sum of the Shirley step, the slope part. After each fit B7 (labelled `k_slope eV-2`) shows the slope strength k_slope in eV⁻², and C4 shows the Shirley part B8 × s.

**Narrow Shirley** (`Narrow` / `Shirley`): a step for each photoemission peak that stays flat for a width Tw above the peak and then decays as a Gaussian of width sd (Herrera-Gomez et al. 2025, eqs 4–5), plus a Tougaard term and a cubic polynomial.

| Cell | Meaning |
|:--|:--|
| B6 | s_NS, step strength (0–1 eV⁻¹), fitted |
| B7:B10 | Cubic polynomial b0…b3, fitted |
| C2 | `ABG`: Tougaard B (eV²), fitted (≥ 0, bold = fixed). A new fit starts it from the raw-data Tougaard B (B4) × C6 |
| C3, C4 | Tougaard C and D, fixed (reset to 1643 and 1 on every run unless bold) |
| C6 | `BG`: Tougaard ratio r_T (0–1), fitted. `ABG`: held at 1 |
| C7 | Polynomial ratio r_P (0–1), fitted |
| C8, C9 | Tw (0 to the range width, eV) and sd (ΔE to the range width, eV), fitted. A new fit starts both at range/5 |
| C10 | NS pks: the step is given to the first C10 peaks (0 = all). A setting, not fitted, and kept after the fit |

In `ABG` the step and the Tougaard term are the fitted peaks convolved with the step shape and with the Tougaard cross-section; the background is NS + Tougaard + polynomial. In `BG` the step is built from the data above its low-energy level, the Tougaard term is the raw-data Tougaard scaled by r_T, and all these cells are fitted only in the background-only pre-fit; the main fit then varies the peaks only. Put satellites and plasmons after the photoemission peaks and set C10 to the number of photoemission peaks. Tw and sd need a fit window that reaches past where the background stops rising; on a short window Tw runs to the range edge and the narrow Shirley becomes an ordinary Shirley.

**New fit, refit and the pre-fit.** The first fit on a new Fit sheet, or after you change the background in A1:C1, is a new fit; pressing the shortcut key again refits from the last values. Only narrow and slope Shirley have a background-only pre-fit. In `ABG` it runs only on a new fit, so a refit keeps the active parameters (also the fitted Tougaard B); in `BG` it runs on every fit. The other `ABG` backgrounds have no pre-fit.

Version notes: through 9.08 no `ABG` fit actually ran. The row labels in column D were inside Solver's variable range, so Solver stopped with "Error in model" without a message and changed nothing. 9.09 fixed this, rebuilt the narrow Shirley on the 2025 paper (9.08 used a Shirley × error-function step at a fixed BE), gave the per-peak Shirley its own s_i (9.08 forced them to 0) and made C4 show s. 9.10 added the s ≥ 0 rule, the peak-convolution Tougaard of the narrow Shirley `ABG` and the k_slope report. Refit `ABG` sheets made with older versions.

### Edge and special fits

These fit a model to the whole range instead of peaks over a background. B1 or C1 is `Fit`.

| Model | A1 | B1 | C1 | Parameters |
|:--|:--|:--|:--|:--|
| Fermi–Dirac step (Fermi edge or cutoff) | `Sigmoid` | `Fit` | | E2 edge position, E4 temperature (K); polynomial DOS (C2:C5) and background (B2:B5) |
| Fermi–Dirac step, Gaussian convolved | `Sigmoid` | `Convoluted` | `Fit` | as above, plus E6 Gaussian width |
| Fermi edge on BE (range < 6 eV spanning 0) | `EF` (type it) | `Fit` / `Convoluted` | | DOS and background slopes; FD fit then Gaussian convolution |
| Two Fermi–Dirac steps | `Double` | `Sigmoid` | `Fit` | E and F columns: positions, temperatures, weights |
| SAXS sphere size distribution | `SAXS` | `Fit` | | C, radius R, FWHM of the distribution, x range and points |
| User-defined function | `UDF` | `Fit` | | Cubic background + $B_8\,\max(0, x-E_2)^{B_6}$; edit `FitUDF` for your own model |

The Fermi–Dirac step is $1/(1+\exp(\pm(x-E_F)\cdot 11604.86/T))$. The direction is chosen from the slope of the data. Making the "Solve FD" or "Solve GC" label italic switches that stage to the Abbe criterion.

**CK template.** Type `CK` in A1 and press the shortcut key. The fit range becomes 278–320 eV with an arctangent edge and 15 peaks named `C1s_a` to `C1s_o` at fixed energies (285.38, 284.5, 286.25, 287.43, 288.4, 289.14, 290.28, 292.4, 295.31, 300.5, 302, 305, 308, 310 and 316 eV). After the fit, D25:G28 report the π* area (peaks a + b), the total area and the π* percentage, from the fitted peaks and from the integral below the energy in G25 (default 287 eV).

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
| `DS` | Doniach–Šunjić | 1 | asymmetry (0–3) | 4 |
| `DSL` | Doniach–Šunjić on the high-BE side, Lorentzian on the low side | 1 | asymmetry | 4 |
| `CN` | Cosine (FWHM1 = period) | 0 | | 3 |
| `SN` | Sine (FWHM1 = period) | 0 | | 3 |

The shapes follow the [lmfit built-in models](https://lmfit.github.io/lmfit-py/builtin_models.html). With CY9 = `Fano`, the CW10 points at each end of the range are left out of chi².

### Constrain parameters

| How | Effect |
|:--|:--|
| **Bold** value | Fixed at that value |
| *Italic* BE | Limited to the current value ± the range in CY8 |
| Row 19: `(4;` `1;` `3)` | Amplitude ratio 4 : 1 : 3 across the bracketed peaks |
| Row 20: `[` `3.5;` `n3.5]` | BE of the following peaks fixed relative to the first: +3.5 eV and −3.5 eV |
| A30 `ME / eV` in bold | Amplitudes may be negative |

Put each piece of a bracket in a separate peak's cell, from left to right. `n` means a negative shift. A peak cell left empty inside a bracket is not constrained. Ratio and BE-difference constraints are re-solved up to CW17 times (default 10) until they are met within 1 %.

Limits: CY2/CY3 max/min FWHM1, CY4/CY5 max/min FWHM2, CY6/CY7 max/min shape, CY8 the BE range for italic peaks.

### Fit target and quality

- **`Solve chi^2`** (A14, default) minimizes the reduced chi², $\chi^2_\nu = \sum (y_i - f_i)^2/y_i \,/\,(n - p)$.
- **`Solve Abbe`** maximizes residual randomness: $1 - \tfrac{1}{2}\sum (r_{i+1}-r_i)^2 / \sum r_i^2$, where 1 is ideal.
- A26:B29 always show chi², Abbe, the R-factor $\sum r_i / \sum y_i$ and the adjusted R².
- CW11 = `absolute` switches the background fits to least absolute deviations.

### Wide spectra

If the energy range is wider than 1000 eV (`fitLimit`), the macro asks for a sub-range, for example `320:350eV`. The fit is done on a new `Fit_BE320-350` sheet. More than 30 peaks gives a warning.

### Peak areas

| Area | Use | Includes |
|:--|:--|:--|
| P. Area | Chemical-state ratios | amplitude and width only |
| S. Area | Element ratios measured under the same conditions | P. Area ÷ sensitivity factor (corrected by cross section at your photon energy) |
| N. Area | Element ratios under different conditions | S. Area with mean free path, analyzer transmission (pass energy, a, b), photon polarization and angle |

T.I., S.I. and N.I. are the same areas by trapezoidal integration of each fitted peak.

## 7. Fit errors, Monte Carlo and bootstrap

| D1 | Result |
|:--|:--|
| `error` | For every peak and every parameter that is not bold, the value is stepped up and down, fixed, and the whole spectrum is refitted until chi² rises by 1 (Δχ² = 1). The ± errors and the area error are written to `Err_<name>`, with a log of every step. This can take many refits |
| `monte` / `monteN` | Exports the fit to `Exp_Fit_` with a column `Mean` = background + peaks and a synthetic spectrum $y = \mathrm{NORMINV}(\mathrm{RAND}(), \text{Mean}, \sigma)$, where σ is the standard deviation of the residual. Press F9 for another replicate |
| `strap` / `strapN` | Bootstrap: the residual percentages are shuffled and added back to the mean curve |

Fit each replicate (save it as text and run the batch) to estimate the spread of the fitted parameters.

## 8. Comparing and summarizing fits

Commands in **D1** of the Fit sheet:

| D1 | Result |
|:--|:--|
| `ana` | Select other fitted workbooks. Their peak energies, areas and widths are tabulated in `Ana_`, and their background-subtracted spectra are overlaid in `Cmp_`. Ignored on edge and special fit sheets |
| `exp` | Export the fit to `Exp_Fit_` |
| `expb` | As `exp`, with each peak drawn on top of the background |
| `lmfit` | Write a Python script for lmfit in `Pyt_` |

On the `Ana_` sheet, press the shortcut key to select more `Ana_` workbooks and build ratio tables in `Rto_`. On the `Cmp_` sheet, type `chem` in C10 for chemical shifts, `leg` in A1 for legends, or an `auto` or `offset` command in A1 for scaling.

## 9. Beamline data (BL3.2Ua)

These templates read the SLRI BL3.2Ua data files as written by the beamline software. They are detected from cell A2 (first five characters). Data starts in a fixed row, so they do not work with other file layouts.

| A2 | Data | What you get |
|:--|:--|:--|
| `CLAM2` | XPS from the CLAM2 analyzer | Header values are read; the spectrum is CPS/Ip (or CPS if Ip is zero); scans are averaged and an incomplete last scan is dropped. A `Check_` sheet shows every scan of CPS, Ie, Ip and CPS/Ip |
| `Photo` / `Quick` | XAS | F7 = `If` fluorescence (TFY), split into `_Is`, `_If`, `_Ip` workbooks; F7 = `GAP` varied-gap XAS; otherwise TEY at fixed gap. Creates `Photo_`, `Check_`, Graph and Fit, and a text file per channel |
| `Photo` + D7 `Photon Flux` | Photodiode flux | Converts the diode current to photon flux with the AXUV100 quantum efficiency |
| `Energ` | Grating scan at fixed gap | Asks for the U60 gap or 1st-harmonic energy |
| `Beam ` / `Scan ` | Manual beam scan | Position against Is, Ip and Im |
| `M0 Po` | M0 mirror scan | Position against Ip and Ie |
| `H bin` | PEEM regions of interest | Graph and `Check_` sheets for each ROI, normalized by Ip; elements marked, no fit |

On `Check_` and `Photo_` sheets:

| A1 | Result |
|:--|:--|
| `exp` | Normalized per-scan data to `Eck_<name>` as `KE/eV` or `PE/eV` pairs |
| `exr` | Raw per-scan data to `Eck_<name>` with `ME/eV` |

Set `NoCheck = "ON"` in `CLAM2` to skip the `Check_` sheets.

## 10. Simulation, histograms and other tools

Type the keyword in A1 of a data sheet (one without `E/eV`) and press the shortcut key.

| A1 | Result |
|:--|:--|
| `Sim` | First press: a `Calc_` parameter sheet. Second press: a `Sim_` spectrum with Gaussian XPS and Auger peaks, a cumulative background and a lognormal secondary-electron background |
| `hist` | Histogram of column A (and B) in `Histo_`, 20 bins by default. On `Histo_`, edit `# BIN` in B2/D2 and press again; type `2d` in A1 for a 2-D histogram in `Bin2d_`; `exp` exports the histogram |
| `contour` | Top-view surface plot of a matrix (A6 columns, A9 rows, data from A10) |
| `integrate` | Trapezoidal integral of B against A; result in A1 |
| `intp` | Linear interpolation with B1 points per interval; result in D:E |
| `Ext` | Collects Ie and Ip of every scan from the `Check_` sheets of selected workbooks and plots their trend |
| `clean` | Cleans a pasted table into a `KL` sheet; numbers are converted with 1487 − value (KE to BE for Al Kα) |

## 11. Batch processing

Run the macro `debugAll` from the Macros list, or press the shortcut key with no workbook open. A box asks for the mode:

| Mode | Select | What happens |
|:--|:--|:--|
| 0 | `.xlsx` | Asks for a command `[sheet]cell;value+step`. `[Graph]B4;0.5+0.1` sets B4 of each workbook's Graph sheet to 0.5 + 0.1 × (file index) and re-runs it. `[Graph]L4;` with no value collects that range from every workbook into a new workbook |
| 1 | any mix of `.txt`, `.xls*`, `.csv`, `.vms`, `.iso`, `.spe`, `.vgd`, `.xy` | Each file is converted, analyzed and saved as `.xlsx` |
| 2 | a folder, then one extension | As mode 1 for every file with that extension in the folder (not subfolders) |
| 6 | NCTC files | Exports each spectrum, then analyzes it with the element from the file name |
| 7 | any files (e.g. `.dat`) | Opens each file and analyzes it without asking for elements |

Hidden modes: 3 (`.mca`), 4 (re-analyze existing `.xlsx`), 5 (combine into one VAMAS file), 9 (charts to PowerPoint, Windows), 10 and 11 (analyze and fit), 12 and 13 (Si 2p and Au 4f example sequences), 20–22 (developer tools).

In modes 1 and 2 you are asked for the elements. Leave the box blank to read the element from each file name: `111216_0459_O1s` gives O; otherwise the last `_`-separated token such as `C1s`, `Cu2p3` or `ZnLMM` gives the element.

Notes:

- `.vgd` files are only converted, not analyzed.
- `.spe` and `.xy` files give one workbook per region; `.vms` files one workbook with a sheet per region.
- `.csv` files are treated as PHI MultiPak exports.
- A `.txt` file whose name starts with `EELS` is read as energy-loss data.
- In folder mode (and modes 4 and 7), BE spectra covering 284.6 eV or 84 eV within 50 eV are calibrated automatically on C 1s or Au 4f.
- On Mac, enter one extension at a time in folder mode (`vms` or `iso`, not both).

### Repeat one setup on many files

| Command | Sheet / cell | Applies |
|:--|:--|:--|
| `debug` | Graph, A1 | the calibration, display and database settings |
| `debugn` | Graph, A1 | the same normalization reference (with `norm`) |
| `char` | Graph, A1 | each compared spectrum's charging shift, back to its own workbook |
| `vamas` | Graph, A1 | combine the spectra of the selected workbooks into one VAMAS file |
| `debug` | Fit, D1 | the background, fit range and peak setup, then fits (a `Fit_BE` sheet reuses its sub-range) |
| `debuga` | Fit, D1 | as `debug`, but each file starts from the previous file's fitted energies, amplitudes and widths |
| `debugf` | Fit, D1 | the N. Area factors (B19:B24) |
| `debugc` | Fit, D1 | copies the whole fit setup onto each selected workbook's existing Fit sheet and refits |
| `debugp` | Fit, D1 | as `debugc`, but each fitted workbook becomes the source for the next one |

Type the command in the workbook you set up (the host), press the shortcut key and select the other workbooks. The host is never fitted or closed, and since 9.11 it is skipped even if you selected it too. Each other workbook is opened, updated (and fitted, for the Fit commands), saved and closed; since 9.11 `debug`, `debuga`, `debugf` and the Graph-sheet `debug`/`debugn` close each target by its own name, so the right workbook is closed even if another one is active.

`debugc` and `debugp` need a Fit sheet in each target; a file without one is skipped with a message. A file whose fit stops with a runtime error is closed without saving and listed at the end. With `debugp` each target is saved after its fit and stays open only until the next file has copied its fit setup from it; then it is closed, and the last one is closed after the loop. If a file fails, the previous good file stays the source for the next one. So, as with `debugc`, only the host stays open at the end. Through 9.10, `debugp` left every selected workbook open.

## 12. Exporting

| A1 on Graph or Cmp | Output |
|:--|:--|
| `exp` | `Exp_` sheet with each spectrum as `BE/eV`, ready for text export |
| `expk` | as `exp`, on kinetic energy |
| `expo` | `Exp_` sheet laid out for Origin (long name, units, comment rows) |
| `exps` | one intensity column per spectrum with a shared x column; write it with the `Convert2TxtFromSingleX` macro |
| `xdi` | `Exp_` sheet with an XDI 1.0 header. The header values are an example; edit them before use |
| `vms` | VAMAS file `<name>_khe.vms` and a `Vms_` sheet |

On an `Exp_`, `Exp_Fit_` or `Eck_` sheet, press the shortcut key to write each pair of columns to its own `.txt` file in the workbook's folder.

## 13. Other macros

Run these from the Macros list (Alt+F8):

| Macro | What it does |
|:--|:--|
| `ImportSPE`, `ImportVGD`, `ImportXY` | Import instrument files (section 3) |
| `debugAll` | Batch processing (section 11) |
| `PushChartsToPPT` | Windows only. Copies the active chart to a new PowerPoint slide with the file name as a link. Assign Ctrl+P to it |
| `CleanPlot` | Thinner, semi-transparent lines on all charts of the active sheet |
| `ColorPlot` | Presentation style: rainbow colours, no gridlines, gradient background |
| `Convert2TxtFromSingleX` | Writes each column of a shared-x sheet to its own `.txt` |
| `LoadFile2List` | Lists the selected files (folder, name, full path) on the active sheet |
| `UDsamples` | Writes sample `XPS`, `AES` and `Notes` sheets, to start a `UD.xlsx` |
| `SolverInstall1` | Re-installs the Solver add-in and its reference |
| `requestFileAccess` | Mac: asks for access to the files listed in `direc/file_list.xlsx` |
| `debugMacro` | Self-test sequence on the O 1s example file `111216_0459` |
| `ErrorClear` | Re-runs the active sheet silently, without dialogs |

Other routines also appear in the Macros list but expect settings made by `CLAM2`, or are developer tools; do not run them directly.

## 14. Command reference

| Command | Cell | Sheet | Result |
|:--|:--|:--|:--|
| `elem` | C10 | Graph | ask for elements again |
| `chem` | C10 | Graph, Cmp | show chemical shifts |
| `ana` | C10 | Graph | update the Fit sheet |
| `comp` | D1, G1, J1, … | Graph | add or replace a compared spectrum |
| `auto…`, `offset…` | A1 | Graph, Cmp | scale intensity ([section 5](#scale-intensity-for-comparison)) |
| `leg` | A1 | Graph, Cmp | legend from the `samples` sheet |
| `cali`, `calip`, `cali1`–`cali9` | A1 | Graph | automatic charge calibration |
| `char` | A1 | Graph | send charging shifts back to each compared workbook |
| `noise`, `noiseN` | A1 | Graph | spike removal |
| `norm`, `diff` | A1 | Graph | normalize or subtract |
| `lcmb` | A1 | Graph | linear-combination fit |
| `cked`, `ckedip` | A1 | Graph | C K-edge normalization by the gold reference |
| `geha` | A1 | Graph | higher-harmonic normalization |
| `edge`, `extr` | A1 | Graph | edge correction or onset extrapolation |
| `exp`, `expk`, `expo`, `exps`, `xdi` | A1 | Graph, Cmp | export |
| `vms` | A1 | Graph | export VAMAS |
| `vamas` | A1 | Graph | combine several workbooks into one VAMAS file |
| `debug`, `debugn` | A1 | Graph | apply to other workbooks |
| `[1,2-4]` | B8 | Graph | average selected scans |
| `;100;200 eV` | C2 | Graph | mark higher-order peaks |
| 5, 11, 29 | LB43 | Graph | Savitzky–Golay smoothing |
| `exp`, `exr` | A1 | Check, Photo | export individual scans |
| `ana` | D1 | Fit | summarize fits of several workbooks |
| `exp`, `expb` | D1 | Fit | export fit |
| `lmfit` | D1 | Fit | lmfit Python script |
| `error` | D1 | Fit | parameter errors |
| `monte`, `strap` | D1 | Fit | Monte Carlo or bootstrap replicate |
| `debug`, `debuga`, `debugf`, `debugc`, `debugp` | D1 | Fit | apply to other workbooks |
| `CK` | A1 | Fit | C K-edge NEXAFS template |
| `2d`, `exp` | A1 | Histo | 2-D histogram, export |
| `phi`, `ang` | B1 | Data | MultiPak CSV exports |
| `Sim`, `hist`, `contour`, `integrate`, `intp`, `Ext`, `clean`, `transpose` | A1 | Data | tools (section 10) |

## 15. Troubleshooting and known limits

| Problem | What to check |
|:--|:--|
| "Database Not Found" / "Drive Not Found" | `direc` in `CLAM2` points to the folder with the database files |
| Compile error at a Solver line | Tools > References > Solver is ticked in the VBA editor |
| "User-defined type not defined" at a PowerPoint line | Tick *Microsoft PowerPoint Object Library*, or do not run `PushChartsToPPT` (it is Windows only) |
| "No solver installed" | Switch on the Solver add-in in Excel, or run `SolverInstall1` |
| A sheet name error | The workbook name is longer than 19 characters |
| "Element: No such an element in database!" | The element or group is spelled as in the database, without spaces |
| Peaks marked at odd positions | KY46/KY47 show which database was really loaded; a missing file falls back silently |
| `chem` does nothing | The `Chem/` folder (or `chemid.txt`) is missing |
| "A gold C K edge reference data is not available" | Copy `Gold_CK/` into the database folder |
| "is ill-formed" on CLAM2 data | The first KE in row 22 does not match the start KE in the header |
| Batch stops at the element box | Click OK, not Cancel |
| Mac asks for file access | Grant access to the folder that holds your data |
| No `.txt` from a VAMAS file | Check the Immediate window (Ctrl+G in the VBA editor) for a `LoadVAMAS: skipped` line; only the REGULAR scan mode is supported |
| An `ABG` or other fit changes nothing | Text in a cell Solver varies stops it without a message. Keep labels out of the background cells B2:C10 and the peak rows 2–10 |
| Solver reports conflicting limits | Check typed values against their limits, for example a BE typed as 4568 instead of 456.8 with an italic or BE-difference constraint |
| Decimal comma (Windows) | The macro switches Excel to a decimal point; if asked, change the Windows number format to `123,456,789.00` |

Known limits in this version:

- `Offset` appears in the A1 background list but is not implemented; it falls back to Shirley.
- `EF` works only when typed, on a BE range narrower than 6 eV that spans 0 eV; otherwise nothing happens.
- On Windows, cancelling the folder dialog in batch mode 2 gives a runtime error.
- Batch mode numbers are not checked; hidden modes 10–13 and 20–22 are fixed example or developer sequences.
- `LoadTXT2Merge` and `LoadWC2Merge` do not work.
- Beamline templates only read the BL3.2Ua file layout.
