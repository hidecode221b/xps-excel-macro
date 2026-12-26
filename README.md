# EX3ms: EXcel XPS and XAS Macro Suite

EX3ms is a set of Excel VBA macros for X-ray photoelectron spectroscopy (XPS), X-ray absorption spectroscopy (XAS) and related spectra. It calibrates energy and intensity, marks elements and chemical shifts from databases, subtracts backgrounds and fits peaks with the Excel Solver add-in, and compares, normalises and exports spectra. Everything stays in ordinary Excel workbooks, so data and analysis can be shared with collaborators.

The macro's main entry point is `CLAM2` (named after the CLAM2 electron analyser at the SLRI BL3.2Ua beamline, where the code started). You press one shortcut key; the macro looks at the active sheet and the keyword you typed in a cell and does the matching step.

**Current version: 9.11.**

| Edition | Folder | Macro file | `ver` in `CLAM2` | For |
|:--|:--|:--|:--|:--|
| Public | [`pub/`](pub/README.md) | `LoadCLAMv911_pub.vb` | `9.11p` | general XPS/XAS fitting |
| Standard | [`std/`](std/README.md) | `LoadCLAMv911_std.vb` | `9.11a` | + instrument and beamline formats, auto-calibration, C K-edge tools |
| Advanced | [`adv/`](adv/README.md) | `LoadCLAMv911_adv.vb` | `9.11` | + narrow-Shirley/slope/Peak-Shirley active backgrounds, fit errors, more shapes and tools |

Each edition contains everything in the one above it in this table.

## What's new

**9.11**

- **Thermo Avantage multi-channel exports (std, adv).** An Avantage "reporting Excel" sheet with a `Detector Number (D#)` row (channeltron detector development) is now split into one workbook per detector, `<name>_ch<N>.xlsx`, each a two-column `KE/eV` sheet ready for analysis. Unused all-zero channels are skipped. Normal single-channel exports work as before. See [Advanced usage §4](docs/Advanced_usage.md#4-thermo-avantage-excel-exports-single--and-multi-channel).
- **Batch commands close their files (adv).** `debugp` no longer leaves every selected workbook open: each target is saved and closed once the next file has copied its set-up. `debug`, `debuga`, `debugf` and the Graph_ `debug`/`debugn` close each target by name, and the host workbook is skipped if selected. After any of these runs only the host workbook is open.

**9.10** made every peak-driven active background a convolution of the fitted peaks (convolution Tougaard in narrow Shirley, s ≥ 0 for active Shirley, k_slope reported). **9.09** made active-background (ABG) fits run at all (text in the Solver variable range had stopped them silently) and rebuilt narrow Shirley on Herrera-Gomez et al. (2025).

Full list: [Revision history](docs/Revision_history.md).

## Workflow

![EX3ms workflow: data sheet to Graph_ and Fit_ sheets](images/workflow.svg)

Data sheet (`KE/eV`, `BE/eV`, `PE/eV` … in A1) → **Graph_** sheet (calibrate, identify elements, compare, normalise, export) → **Fit_** sheet (background + peaks with Solver, areas, quantification) → summaries (`Ana_`, `Cmp_`, `Rto_`), exports (`Exp_`, VAMAS, lmfit script) and batch runs over many files. Illustrated step by step in [Workflow](docs/Workflow.md).

## Quick start

1. **Install** the macro file of your edition into `PERSONAL.XLSB` (VBE: File > Import File), switch on the Solver add-in and tick *Solver* under VBE Tools > References. → [Installation guide](docs/Installation_guide.md)
2. **Set the database folder**: unzip `database.zip` and point `direc` at the top of `Sub CLAM2` to it.
3. **Assign a shortcut key** to `PERSONAL.XLSB!CLAM2` (Macros > Options, e.g. Ctrl+Q).
4. **Open a spectrum** with `KE/eV` or `BE/eV` in A1 (energy in column A, intensity in B; workbook name ≤ 19 characters) and press the key. Enter the photon energy and elements (e.g. `C,O`). Graph_ and Fit_ sheets appear.
5. **Fit**: on the Fit_ sheet choose the background in A1:C1, adjust peaks (one column each), press the key; press again to refine. Bold = fixed, italic BE = limited.

## Feature comparison

Checked against the dispatch code and Fit_ sheet lists of the three 9.11 files.

| Feature | Public | Standard | Advanced |
|:--|:--:|:--:|:--:|
| Two-column data: `KE/eV`, `BE/eV`, `PE/eV`, `AE/eV`, `ME/eV`, `QE/eV`, `GE/eV` | ✓ | ✓ | ✓ |
| `EE/eV` (EELS), `FE/eV` (photodiode) | | | ✓ |
| VAMAS `.vms`/`.iso`, PHI `.spe`, Thermo `.vgd`, SPECS `.xy` import | ✓ | ✓ | ✓ |
| PHI MultiPak `.csv`, Thermo Avantage Excel export (single and multi-channel), Kratos ASCII, Scienta SES, Amptek `.mca` | | ✓ | ✓ |
| SLRI BL3.2Ua beamline files (CLAM2 XPS, XAS TEY/TFY, scans, flux) | | ✓ | ✓ |
| NECTEC/Kratos Excel, PEG, PEEM ROI | | | ✓ |
| Manual BE calibration, element and chemical-shift markers, `comp` (up to 100 spectra), `auto` scaling, `norm`/`diff`, `edge`/`extr` | ✓ | ✓ | ✓ |
| Automatic charge calibration (`cali`), C K-edge gold normalisation (`cked`, `ckedip`), `char` | | ✓ | ✓ |
| Spike removal (`noise`), linear combination (`lcmb`), harmonic correction (`geha`), XDI export | | | ✓ |
| Backgrounds: Shirley, Tougaard, Shirley + Tougaard, polynomial (+ Shirley/Tougaard), Erf, Arctan, Victoreen, Fermi–Dirac sigmoid | ✓ | ✓ | ✓ |
| C K-edge NEXAFS template (`CK`) | | ✓ | ✓ |
| Narrow Shirley, slope Shirley, Peak-Shirley, virtual/iterated Shirley, AsLS, edge polynomial, lognormal, double exponential, UDF, SAXS | | | ✓ |
| Active Shirley (SVSC, `ABG`, s ≥ 0) | ✓ | ✓ | ✓ |
| Active Peak-Shirley, slope, narrow Shirley + convolution Tougaard, polynomial-Shirley | | | ✓ |
| Peak forms G, L, GL, TG, TGL, EG, V (pseudo-Voigt), SL, LN, F, DSL | ✓ | ✓ | ✓ |
| Peak forms DS, CN, SN | | | ✓ |
| Bold/italic constraints, amplitude ratios, BE differences | ✓ | ✓ | ✓ |
| χ² and χ²*; P./S./N. Area with cross-section and transmission corrections | ✓ | ✓ | ✓ |
| Abbe target, least absolute deviations, R-factor, adjusted R² | | | ✓ |
| Fit errors (Δχ² = 1), Monte Carlo and bootstrap replicates | | | ✓ |
| Fit summaries (`ana`), lmfit script export, VAMAS export | ✓ | ✓ | ✓ |
| Batch: `debugAll`; `debug`, `debuga`, `debugf`; Graph_ `debug`, `debugn`; `vamas` | ✓ | ✓ | ✓ |
| Batch: `debugAll` mode menu (command, folder, NCTC, generic), `debugc`, `debugp` | | | ✓ |
| PowerPoint export (`PushChartsToPPT`, not on Mac) | | | ✓ |

Edition details: [pub](pub/README.md) · [std](std/README.md) · [adv](adv/README.md).

## Supported data formats

| Format | How to load | Editions |
|:--|:--|:--|
| Two-column text, CSV or Excel sheet | type the header in A1 (`KE/eV`, `BE/eV`, `PE/eV`, …) and press the key | all |
| VAMAS (ISO 14976) `.vms`/`.iso` — PHI MultiPak, Kratos AXIS Supra (ESCApe) | open and press the key, or `debugAll` | all |
| PHI MultiPak `.spe` | `ImportSPE` or `debugAll` | all |
| Thermo Avantage `.vgd` | `ImportVGD` or `debugAll` (converted only; asks for the photon energy when analysed) | all |
| SPECS SpecsLab Prodigy `.xy` | `ImportXY` or `debugAll` | all |
| Thermo Avantage reporting Excel export, single- and multi-channel | open, make the `Acq…` sheet active, press the key | std, adv |
| PHI MultiPak ASCII `.csv`, ARXPS | B1 = `phi` / `ang`, press the key | std, adv |
| Kratos ASCII, Scienta SES, Amptek DppMCA `.mca` | open and press the key | std, adv |
| SLRI BL3.2Ua data files | open and press the key | std, adv |
| NECTEC (NCTC), PEG grating efficiency | open and press the key, or `debugAll` mode 6 | adv |

Example files: `example/` in the earlier repository (`111216_0459_O1s.txt`, `120324_1144_C1s.txt`, `0-150W.vms`, `XAS_CK.txt`, …); Avantage examples `Single_channel/Cr_4min_400E.xls` and `Multi_channels/G2_PE650_15k_CAE050.xlsx`.

## Documentation

| Page | Contents |
|:--|:--|
| [Installation guide](docs/Installation_guide.md) | import into PERSONAL.XLSB, Solver, database folder, shortcut key, Mac file access, updating, install errors |
| [Workflow](docs/Workflow.md) | illustrated path from data to fit, sheet layout, batch modes |
| [Cheat sheet](docs/Cheat_sheet.md) | one page of cells, keywords, commands, Form codes, Solver messages |
| [Advanced usage](docs/Advanced_usage.md) | active backgrounds in practice, constraints, batch in depth, Avantage multi-channel, comparison, lmfit, fit errors, troubleshooting |
| [Background and formulations](docs/Background_and_formulations.md) | backgrounds, peak shapes, fit measures and areas as formulas, with references |
| [Revision history](docs/Revision_history.md) | 9.00–9.11, newest first |
| `pub/`, `std/`, `adv/` → `README.md` | edition overview |
| `pub/`, `std/`, `adv/` → `Instruction_guide.md` | every sheet and command of that edition ([pub](pub/Instruction_guide.md), [std](std/Instruction_guide.md), [adv](adv/Instruction_guide.md)) |
| `pub/`, `std/`, `adv/` → `Function_reference.md` | every routine in the code ([pub](pub/Function_reference.md), [std](std/Function_reference.md), [adv](adv/Function_reference.md)) |

## Requirements

- Microsoft Excel 2016 or later, or Microsoft 365, on Windows or Mac (Windows is the main platform).
- Solver add-in, switched on and referenced in the VBA editor.
- The database files (`database.zip`) in one folder.

## Citation and references

If EX3ms helps your work, please cite:

> Hideki NAKAJIMA. (2024). hidecode221b/xps-excel-macro: minor fixes (v3.0). Zenodo. https://doi.org/10.5281/zenodo.1320738

Methods implemented in 9.11 and the papers they follow:

- A. Herrera-Gomez et al., *J. Phys. Chem. C* **129**, 22624 (2025) — SVSC parameter s, narrow Shirley, Peak-Shirley, active backgrounds.
- P. Thompson, D. E. Cox, J. B. Hastings, *J. Appl. Cryst.* **20**, 79 (1987) — pseudo-Voigt (Form V).
- ISO 14976 — VAMAS data transfer format.
- D. A. Shirley, *Phys. Rev. B* **5**, 4709 (1972); S. Tougaard, *Surf. Interface Anal.* **11**, 453 (1988).
- Peak models follow the [lmfit built-in models](https://lmfit.github.io/lmfit-py/builtin_models.html).

Database sources (Scofield, Yeh–Lindau, Henke, Mroczkowski–Lichtman, X-ray data booklet, …) and the full reference list are in [Background and formulations](docs/Background_and_formulations.md) and the edition READMEs.

Publications using EX3ms: [10.1016/j.snb.2013.12.017](https://doi.org/10.1016/j.snb.2013.12.017), [10.1016/j.apsusc.2016.01.180](https://doi.org/10.1016/j.apsusc.2016.01.180), [10.1016/j.carbon.2015.01.018](https://doi.org/10.1016/j.carbon.2015.01.018), [10.1016/j.jenvman.2015.09.036](https://doi.org/10.1016/j.jenvman.2015.09.036), [10.1039/C6RA09972F](https://doi.org/10.1039/C6RA09972F).

## License

GNU General Public License v3.0, as in the `LICENSE` file of the original repository (`hidecode221b/xps-excel-macro`). Copy that `LICENSE` file to the root of this repository when publishing.
