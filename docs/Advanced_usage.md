# Advanced usage

Practical notes for users who already run the basic workflow ([Workflow](Workflow.md)). Formulas and references are in [Background and formulations](Background_and_formulations.md); cell-by-cell lists in the [Cheat sheet](Cheat_sheet.md).

Editions: **A** = advanced, **S** = standard, **P** = public. Cell addresses assume the default Fit_ layout (`sftfit2 = 5`).

## Contents

1. [Active backgrounds in practice](#1-active-backgrounds-in-practice)
2. [Constraints](#2-constraints)
3. [Batch processing in depth](#3-batch-processing-in-depth)
4. [Thermo Avantage Excel exports: single- and multi-channel](#4-thermo-avantage-excel-exports-single--and-multi-channel)
5. [Comparing and normalising spectra](#5-comparing-and-normalising-spectra)
6. [lmfit export](#6-lmfit-export)
7. [Fit-error estimation (A)](#7-fit-error-estimation-a)
8. [Performance tips](#8-performance-tips)
9. [Troubleshooting](#9-troubleshooting)

---

## 1. Active backgrounds in practice

A **static** background (`BG` in the last A1:C1 cell) is fitted to the data first (target B11, the two end windows) and then held while the peaks are fitted. An **active** background (`ABG`) is refitted by Solver together with the peaks on every trial. Since 9.10 every peak-driven active background is a convolution of the fitted peaks: the background rises where the fitted peak intensity is, as in Herrera-Gomez et al., *J. Phys. Chem. C* 2025, 129, 22624.

Use 9.09 or later for any ABG fit. Through 9.08 the Solver variable range included the text labels in column D, Solver returned "Error in model" (code 13) silently, and ABG fits never ran.

![Background types](../images/backgrounds.png)

### Which active background

| A1 / B1 / C1 | Name | Editions | Fitted by Solver | Read after the fit |
|:--|:--|:--|:--|:--|
| `Shirley` / `ABG` | Active Shirley (SVSC) | A, S, P | C2, C3: background levels at the two ends, each within ± C5 % of the data there | C4 = s_SVSC (eV⁻¹) |
| `Shirley` / `Peak` / `ABG` | Peak-Shirley | A | row 10 of each peak, s_i (0–1 eV⁻¹), plus C2, C3 | each peak's own step |
| `Slope` / `Shirley` / `ABG` | Slope + Shirley | A | C2, C3, B8 (Shirley fraction 0–1) | B7 = k_slope (eV⁻²), C4 = B8 × s |
| `Narrow` / `Shirley` / `ABG` | Narrow Shirley + convolution Tougaard | A | B6 s_NS, C8 Tw, C9 sd, C2 Tougaard B, B7:B10 polynomial, C7 r_P | C10 = NS pks (a setting) |
| `Polynominal` / `Shirley` / `ABG` | Polynomial + active Shirley | A (S, P: static only) | polynomial and Shirley levels | |

Tougaard, Shirley + Tougaard, polynomial, AsLS, Erf/Arctan/Victoreen and the other ABG backgrounds do not use the peaks; Solver simply fits their parameters together with the peaks.

### Active Shirley (SVSC): s ≥ 0

- The step is I_lo + (I_hi − I_lo) × (running sum of the fitted peaks) / (total). C4 reports s = |C2 − C3| / (ΔE·|ΣP|) in eV⁻¹, the parameter of Herrera-Gomez et al. eq 3.
- Since 9.10 Solver also enforces s ≥ 0, i.e. the high-binding-energy end is not below the low end (C2 ≥ C3 on a BE scale, C3 ≥ C2 in `Ab` mode). The constraint is skipped when both C2 and C3 are bold, or when the ± C5 % limits make it impossible.
- C5 (the ± % window) controls how far the end levels may move from the data. Widen it (for example 5 → 20) when the range ends are noisy; narrow it when the fit pushes the background through the data.
- Bold C2 or C3 fixes that end.

### Peak-Shirley (A)

One Shirley step per peak, each with its own s_i in row 10 of the peak column. Use it when components of very different chemical states have visibly different inelastic tails. Peak-Shirley is always active. A new fit starts every s_i at the whole-spectrum value (0.05 if that is out of range). Bold an s_i to fix it, for example to share a value between spin–orbit partners: fit once, then copy one value and bold both.

### Slope + Shirley (A)

The background is the Shirley step times B8 plus the running integral of that step (the "slope" term) times 1 − B8. After the fit:

- **B7** holds k_slope in eV⁻² (A7 is labelled `k_slope eV-2`). It is signed; a negative value means the slope term bends the background down.
- **C4** holds the Shirley part B8 × s.

The background-only pre-fit (B6, B8) runs only on a **new** fit in ABG mode. A refit keeps the previous active parameters. To start over, change A1:C1 (any change resets the fit counter) and change it back.

### Narrow Shirley + convolution Tougaard (A)

Narrow Shirley follows Herrera-Gomez et al. 2025, eqs 4–5: each peak gets a step that stays flat for Tw eV above the peak and then decays with a Gaussian of width sd. A Tougaard term, computed in 9.10 as the convolution of the fitted peaks with the universal cross-section, carries the long tail.

| Cell | Parameter | Fitted? |
|:--|:--|:--|
| B6 | s_NS (eV⁻¹, 0–1) | yes |
| C8 / C9 | Tw / sd (eV) | yes (Tw 0–range, sd ΔE–range) |
| C10 | NS pks: the first C10 peaks get a step (0 = all) | no, a setting |
| C2 | Tougaard B (eV², ≥ 0; bold = fixed) | yes, starts at B4 × C6 on a new fit |
| C3 / C4 | Tougaard C (1643) / D (1) | no (reset each run unless bold) |
| C6 | r_T | held at 1 in ABG mode |
| C7, B7:B10 | polynomial ratio and coefficients | yes |

Practical rules:

1. **Order the peaks.** Put photoemission peaks first, satellites and plasmons last, and set C10 to the number of photoemission peaks. Satellites then get no step of their own.
2. **Use a wide window.** Tw and sd need a range that extends past the point where the background stops rising. On a 20 eV Ti 2p window Tw ran to the range edge and sd to its lower limit (ΔE); the narrow Shirley then equals an ordinary Shirley.
3. **Start from a static fit.** Fit with `Narrow` / `Shirley` / `BG` first; then switch C1 to `ABG`. The active fit starts B from the static Tougaard result (B4 × C6).
4. **Refits keep B.** From 9.10 a refit keeps the fitted Tougaard B; it is no longer reset to 2866 eV².

Example (9.10 formulas, Ti 2p, 451–471 eV, 8 peaks): Solver moved B from 3,182 to 5,625 eV², χ² fell from 9,414 to 8,038, and the narrow Shirley carried most of the step.

### Refit or new fit

| Cells(8,101) = CW8 | Meaning |
|:--|:--|
| 0 or −1 | new fit: start values and pre-fits are set up again |
| > 0 | refit: start from the last result |

Changing A1:C1 resets CW8 to a new fit. The pre-fit of NS and Slope runs every time in static mode, only on a new fit in active mode.

## 2. Constraints

| Method | How | Notes |
|:--|:--|:--|
| Fix a value | make the cell **bold** | works for peak rows 2–10 and for background cells; Solver gets an "=" constraint |
| Limit a BE | make the BE *italic* | limited to the current value ± CY8 eV |
| Width and shape limits | CY2/CY3 (FWHM1 max/min), CY4/CY5 (FWHM2), CY6/CY7 (shape) | apply to all peaks |
| Amplitude ratio | row 19: `(4;` in the first peak, `1;` in the next, `3)` in the last | ratio 4 : 1 : 3, left to right; e.g. `(2;` `1)` for a p3/2 : p1/2 doublet |
| BE difference | row 20: `[` in the reference peak, `3.5;`, `n3.5]` in the following peaks | +3.5 eV and −3.5 eV from the first; `n` = negative |
| Skip a peak inside a bracket | leave its row 19/20 cell empty | |

How ratios and BE differences are applied: they enter Solver as fixed numbers. `FitCurve` then re-solves until each is met within a tolerance (1e-4 with Shirley, otherwise 0.01) or the loop count CW17 (default 10) is reached. With a Shirley background the loop often runs to the limit; check the final ratios on the sheet, and refit once more if needed.

Typical doublet set-up (Ti 2p, spin–orbit 5.7 eV):

| | E (2p3/2) | F (2p1/2) |
|:--|:--|:--|
| row 2 BE | 458.8 (*italic*) | 464.5 |
| row 19 | `(2;` | `1)` |
| row 20 | `[` | `5.7]` |

Avoid conflicting limits: a BE typed as 4568 instead of 456.8 together with italic limits and a BE-difference link makes every fit on that sheet infeasible (Solver code 20).

## 3. Batch processing in depth

### `debugAll` (Macros list)

| Edition | What happens |
|:--|:--|
| S, P | file selection at once; any mix of `.txt`, `.xlsx` (S: `.xls*`), `.csv`, `.vms`, `.iso`, `.spe`, `.vgd`, `.xy` (S also `.mca`); one element list for all files (S: leave it blank to read the element from each file name) |
| A | a mode box first |

Advanced modes:

| Mode | Selection | Action |
|:--|:--|:--|
| 0 | `.xlsx` | asks for `[sheet]cell;value+step`, e.g. `[Graph]B4;0.5+0.1` sets Graph_ B4 of file k to 0.5 + 0.1·k and re-runs it; `[Graph]L4;` with no value collects that cell from every file |
| 1 | files (`.txt`, `.xls*`, `.csv`, `.vms`, `.iso`, `.spe`, `.vgd`, `.xy`) | convert, analyse, save as `.xlsx` |
| 2 | a folder, then one extension | as mode 1 for all files with that extension; BE spectra covering C 1s or Au 4f are calibrated automatically |
| 6 | NCTC files | export and analyse with the element from the file name |
| 7 | any files (e.g. `.dat`) | open and analyse without asking for elements |

Element from the file name (modes 1, 2; S mode 1): `111216_0459_O1s` → O; otherwise the last `_` token (`C1s`, `Cu2p3`, `ZnLMM`).

Notes: `.vgd` files are only converted (they hold no photon energy); `.spe` and `.xy` give one workbook per region, `.vms` one workbook with a sheet per region. Corrupted workbooks are skipped and listed at the end (9.08). In A, a runtime error inside a fit is trapped: the file is listed, closed without saving, and the batch continues.

### The debug + X commands

Set up one workbook (the **host**) exactly as you want, type the command, press the shortcut key, and select the target workbooks (`.xlsx` with the same kind of sheets).

| Command | Cell | Editions | What each target gets |
|:--|:--|:--|:--|
| `debug` | Fit_ D1 | all | the host's background type, fit range and peak set-up, then a fit. On a `Fit_BE…` sheet the same sub-range is used |
| `debuga` | Fit_ D1 | all | as `debug`, but BEs, FWHMs and amplitudes are carried from one file to the next (good for a series that drifts slowly) |
| `debugf` | Fit_ D1 | all | only the RSF and area-correction factors (B19:B24) |
| `debugc` | Fit_ D1 | A | the host Fit_ sheet's full set-up (peak count, BG type, bold cells) onto the target's existing Fit_ sheet, then a refit |
| `debugp` | Fit_ D1 | A | as `debugc`, but each fitted file becomes the source for the next |
| `debug` | Graph_ A1 | all | Graph_ parameters (calibration, display, database) |
| `debugn` | Graph_ A1 | all | the normalisation reference |
| `char` | Graph_ A1 | A, S | each file's legend and charging shift from the host's `samples` sheet (make it with `leg`) |

Which workbooks stay open in 9.11 (A):

| Command | Targets during the run | After the run |
|:--|:--|:--|
| `debug`, `debuga`, `debugf`, Graph `debug`/`debugn` | each target saved and closed by its own name | host only |
| `debugc` | each target saved and closed | host only |
| `debugp` | the previous target stays open until the next one has copied its set-up, then is closed; a failing file is closed without saving and the last good file stays the source | host only (before 9.11 every selected file stayed open) |

The host workbook is skipped if you select it as a target. In S and P the closing logic is that of 9.10.

Tips:

- Keep host and targets the same kind of data (same core level, similar range). `debugc`/`debugp` need an existing Fit_ sheet in each target; files without one are skipped.
- For a depth profile or temperature series, `debugp` (A) or `debuga` follows a gradual change; `debug` restarts every file from the host.
- Close unrelated workbooks first; the batch locks the screen until it ends. If it stops early and Excel stays frozen, run `ReleaseBatchLock`.

## 4. Thermo Avantage Excel exports: single- and multi-channel

Open the Avantage "reporting Excel" export (`.xls`/`.xlsx`), make an acquisition sheet active (H1 starts with `Acq` or `Exp`) and press the shortcut key (A, S; P has no Avantage Excel import). In 9.11 the macro checks each acquisition sheet:

| | Single channel | Multi-channel (9.11) |
|:--|:--|:--|
| Recognised by | A15 `Kinetic Energy (E)` or `Binding Energy (E)`, data from row 17, counts in column C | a row with `Detector Number (D#)` in column B and detector numbers 1…N from column C, followed by the `… Energy (E)` row; one count column per detector |
| Output | `<workbook>_<sheet>.txt` (`KE/eV`, two columns), analysed at once: one Graph_/Fit_ workbook per region | `<name>_ch<N>.xlsx` per detector with non-zero counts, A1 = `KE/eV` (or `BE/eV`), B1 = name |
| You are asked | nothing extra | `<name>` once per workbook (default: workbook name cut to 15 characters); batch runs take the default |

![Avantage export formats](../images/avantage_formats.svg)

Example: `Multi_channels/G2_PE650_15k_CAE050.xlsx` gives `G2_PE650_15k_CA_ch2.xlsx` … `_ch8.xlsx`; detectors 1 and 9 (all zero) are skipped. With several multi-channel sheets in one workbook the sheet name is added (`<name>_<sheet>_ch<N>`). Names are cut to 31 characters and cleaned of `\ / ? * : [ ] < > | "`.

Then analyse the detector files: open each and press the shortcut key, or run `debugAll` and select them all. To compare channels, use `comp` on the Graph_ sheet of one of them (section 5), or `debug` on a fitted Fit_ sheet to fit all channels with one model.

## 5. Comparing and normalising spectra

| Task | Where | How |
|:--|:--|:--|
| Overlay spectra | Graph_ D1, then G1, J1, … | `comp`, select workbooks; up to 100 |
| Common scaling | Graph_ A1 | `auto` (first point 0, last point 1), `auto[x0:x1,x2:x3]` (averages over BE ranges), `automax`, `auto0` to reset, `autop` to repeat; display only, fits use the raw data |
| Common BE reference | Graph_ A1 | `auto{284.6}` sets each maximum to 284.6 eV through Char; `auto'-7.8'` sets Char = −7.8 eV for all |
| Waterfall | Graph_ A1 | `offset10` |
| Legends | Graph_ A1 | `leg` builds a `samples` sheet; edit, run again; `char` (A, S) writes the charging shifts back to each workbook |
| Divide / subtract | Graph_ A1 | `norm` / `diff` by the first compared spectrum → `Norm_` / `Diff_` sheet, which works like a data sheet (own Graph_ and Fit_) |
| Edge step | Graph_ A1 | `edge` (0 → 1 normalisation), `extr` (onset by line extrapolation) |
| C K-edge by gold mesh | Graph_ A1 | `cked`, `ckedip` (A, S) |
| Linear combination | Graph_ A1 | `lcmb` (A) |
| Tabulate fits | Fit_ D1 | `ana`, select fitted workbooks → `Ana_` (BEs, areas, widths) and `Cmp_` (background-subtracted overlays); on `Ana_` press the key again for ratio tables in `Rto_` |
| Same normalisation for many files | Graph_ A1 | `debugn` |

Quantification uses the areas on the Fit_ sheet: P. Area for chemical-state ratios within one spectrum; S. Area (÷ RSF, cross-section corrected at your photon energy) for element ratios under one set of conditions; N. Area (with IMFP, transmission, polarisation and angle factors B19:B24) across conditions. Copy the factors to other files with `debugf`.

## 6. lmfit export

Type `lmfit` in Fit_ D1 and press the key (all editions). A `Pyt_` sheet receives a Python script for [lmfit](https://lmfit.github.io/lmfit-py/); copy column A into a `.py` file. What the script contains (checked against `ExportLmfit` in 9.11):

| Fit_ sheet | In the script |
|:--|:--|
| data | `np.loadtxt('<name>.txt', skiprows = 1)`, the two-column text file of the data sheet |
| fit range B16/B17 | `xmin`, `xmax`, cut with `xpy.fit_range(...)` |
| A1 = `Shirley` or `Tougaard` | subtracted first with `xpy.shirley_calculate(...)` / `xpy.tougaard_calculate(x, y, 2866, 1643, 1, 1)` |
| any other A1 | a cubic `PolynomialModel(3)` fitted with the peaks |
| each peak | `GaussianModel` with center = BE, sigma = FWHM1/2.35, amplitude = row 6 |
| bold cells | `vary = False` |
| free cells | sigma limited to 0.2–4, amplitude ≥ 0 |
| row 19 ratios / row 20 BE differences | `pars.add(..., expr = ...)` links |
| plot | matplotlib, one dashed line per component |

Limits: every peak is written as a Gaussian, whatever its Form; the background helpers come from a separate module imported as `xpspy` that is **not** part of lmfit or of this repository; and active (ABG) backgrounds are not reproduced. Treat the script as a starting point: adapt the background lines, replace `GaussianModel` by `VoigtModel`, `PseudoVoigtModel`, `SkewedGaussianModel`, … to match row 11, and then use lmfit's covariance-based uncertainties as a cross-check of the Excel fit. For an exact comparison, export the Excel background with `exp` in D1 (`Exp_Fit_` holds data, background and peaks) and fit the background-subtracted data.

## 7. Fit-error estimation (A)

| D1 | Method | Output |
|:--|:--|:--|
| `error` | for every non-bold parameter of every peak, step it up and down, fix it, refit everything until χ² rises by 1 (Δχ² = 1) | ± errors and the area error in `Err_<name>`, with a log of each step |
| `monte`, `monteN` | synthetic spectrum y = NORMINV(RAND(), mean, σ) with σ the residual standard deviation | `Exp_Fit_`; press F9 for a new replicate |
| `strap`, `strapN` | bootstrap: residual percentages shuffled and added to the mean curve | `Exp_Fit_` |

Notes:

- `error` takes many refits (two directions × every free parameter); start it on a converged fit and leave Excel alone.
- Δχ² = 1 is meaningful only when B14 behaves like a χ² of counting data (χ²* in B26 near 1). Otherwise scale the errors by √χ²* or use the replicate methods.
- For replicates, save each replicate as text and fit the set with `debugAll` and `debug`; the spread of the fitted parameters is the uncertainty.
- Errors from 9.00–9.06 should be re-checked: an integration bug overwrote peak formulas that `error` re-integrates (fixed in 9.07).

## 8. Performance tips

| Setting / habit | Effect |
|:--|:--|
| `TimeCheck = "0"` at the top of `CLAM2` | no progress display; recommended on Mac |
| `modePre = 1` | quick Solver precision (2 moderate, 3 accurate and slow) |
| `modeEng = 1` | GRG Nonlinear; Evolutionary (3) is very slow |
| `NoCheck = "ON"` (A, S) | skip the `Check_` sheets of beamline data |
| `windowSize` larger | smaller charts, faster redraws |
| Narrow fit range (B16/B17) | fewer points per Solver trial |
| Fewer free parameters | bold what you know (spin–orbit split, FWHM ratio) |
| Static before active | fit `BG` first, then switch to `ABG` from the static result |
| Close other workbooks | less recalculation; batches lock the screen anyway |

Since 9.07 the background integrals are computed as running sums and cell access is batched; Mac Excel gains most.

## 9. Troubleshooting

| Symptom | Cause | What to do |
|:--|:--|:--|
| ABG fit returns immediately, nothing changes | Solver code 13 "Error in model": text in the variable range (all versions ≤ 9.08 for ABG) | update to 9.09+; keep text out of B:C and the peak rows; the Shape row shows "Gauss"/"Lorentz" only after a fit, the macro restores numbers before solving |
| Fit fails on one sheet only, "no feasible solution" | Solver code 5 or 20: conflicting limits | look for a mistyped BE, contradictory bold cells, italic limits narrower than a BE-difference link, too-small CY limits |
| "An unexpected internal error occurred, or available memory was exhausted" (narrow Shirley) | typed Double in SolverAdd (before 9.09) | update |
| Formula cell in the variable range becomes a number | Solver turns formulas into constants | the macro rewrites derived cells (C4, B7) after each fit; do not put your own formulas in B2:C10 or the peak rows |
| `#NUM!` in a `DS` peak | DS uses (1 + u/w), invalid far below the peak | use `DSL`, or narrow the range on the low-BE side |
| Ratio/BE-difference not exactly met | re-solve loop limit CW17 | raise CW17 or refit |
| Mac: "Grant File Access" keeps appearing, or save fails | sandbox | grant the whole data folder; keep data and database inside or under granted folders; see [Installation guide](Installation_guide.md#9-mac-file-access-grants) |
| Mac: `.vms`/`.spe`/`.vgd`/`.xy` do not open | Excel does not know the extension | `ImportSPE`, `ImportVGD`, `ImportXY` or `debugAll` |
| A comparison or reference workbook is open but has no window | it was read hidden and, in versions before 9.08, sometimes saved hidden | View > Unhide; 9.08+ closes such files without saving and repairs files saved hidden once |
| Excel stays frozen or without screen updates after a stopped batch | batch screen lock | run `ReleaseBatchLock` |
| VAMAS gives no `.txt` | unsupported block or scan mode | VBE Immediate window (Ctrl+G) shows `LoadVAMAS: skipped …`; only REGULAR scans are read |
| Sheet-name error | workbook name over 19 characters | rename the file |
| Wrong element markers | database file missing, silent fallback | check KY46/KY47 on the Graph_ sheet |

Please report other problems with the version string (Graph_ KX40 or Fit_ CW19), the edition, and a sample file.
