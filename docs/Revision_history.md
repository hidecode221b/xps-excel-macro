# Revision history

Changes in the EX3ms 9 series, newest first. Every entry was checked against the code by diff.

Editions: **A** = advanced (`LoadCLAMv9xx_adv.vb`), **S** = standard (`LoadCLAMv9xx_std.vb`), **P** = public (`LoadCLAMv9xx_pub.vb`).

| Release | Version strings (`ver` in `CLAM2`) | In one line |
|:--|:--|:--|
| [9.11](#911) | 9.11 / 9.11a / 9.11p | Thermo Avantage multi-channel export split per detector (A, S); `debugp` closes its files (A) |
| [9.10](#900910) | 9.10 / 9.10a / 9.10p | Convolution Tougaard in narrow Shirley, s ≥ 0 for active Shirley, k_slope reported |
| [9.09](#900910) | 9.09 / 9.09a / 9.09p | Active-background (ABG) fits run at all; narrow Shirley rebuilt; Peak-Shirley, SVSC s and slope fixed |
| [9.08](#900910) | 9.08 / 9.08a / 9.08p | Runtime-error trap in fitting, ASGL removal, `debugc` copying, VAMAS reader, safe batch opening |
| [9.07](#900910) | 9.07 / 9.07a / 9.07p | Speed, pseudo-Voigt (Form V), SPECS `.xy` import, integration fix, Mac fixes |
| [9.00–9.06](#900910) | 9.00–9.05 (A), 9.00a/9.00p (S, P) | App-state restore, flicker and comparison fixes, batch fixes, `.spe`/`.vgd`/`.vms` import |

Version strings: `ver` stayed at 9.00 / 9.00a / 9.00p until 9.05 (adv) and 9.07 (std, pub). New Graph_ and Fit_ sheets record the version that created them (Graph_ KX40, Fit_ CW19).

---

## 9.11

Files `LoadCLAMv911_adv.vb`, `LoadCLAMv911_std.vb`, `LoadCLAMv911_pub.vb`; `ver = "9.11"` (A), `"9.11a"` (S), `"9.11p"` (P).

### Thermo Avantage "reporting Excel" export: single- vs multi-channel (A, S)

`ThermoAvg5BL` runs when you press the shortcut key on an Avantage export whose active sheet has `Acq…` or `Exp…` in H1. It now decides for each acquisition sheet whether the data are single- or multi-channel. The public edition has no Avantage Excel import.

| | Single channel (normal XPS) | Multi-channel (channeltron detector development) |
|:--|:--|:--|
| How it is recognised | A15 `Kinetic Energy (E)` or `Binding Energy (E)`, A16 units, data from row 17, counts in column C | One extra row with `Detector Number (D#)` in column B and detector numbers 1…N from column C; the next row has the `… Energy (E)` label; one count column per detector on a shared energy scale |
| What is written | `<workbook>_<sheet>.txt` (two columns, header `KE/eV` and `<workbook>_<sheet>`, tab-separated), unchanged from 9.10 | One workbook `<name>_ch<N>.xlsx` per detector with any non-zero count, in the same folder. One sheet of the same name, A1 = `KE/eV` (or `BE/eV`), B1 = name, energy/count pairs below |
| What happens next | `CLAM2` analyses each `.txt` (one Graph_/Fit_ workbook per region) | Open each `_ch<N>` workbook and press the shortcut key, or select them all in `debugAll` |
| Example | `Single_channel/Cr_4min_400E.xls` | `Multi_channels/G2_PE650_15k_CAE050.xlsx` |

Details of the multi-channel split:

- All-zero detectors (unused channels, for example 1 and 9) are skipped.
- The default `<name>` is the source workbook name cut to 15 characters: `G2_PE650_15k_CAE050` gives `G2_PE650_15k_CA_ch2` … `_ch8`.
- An interactive run asks once per workbook for `<name>` (InputBox, default filled in). A batch run takes the default.
- If one workbook holds several multi-channel sheets, the sheet name is added: `<name>_<sheet>_ch<N>`.
- Sheet and file names are cut to 31 characters, and `\ / ? * : [ ] < > | "` are removed.
- A message lists the files saved and the detectors skipped (not shown in batch runs).
- Detection (`ThermoAvgDetectorRow`) returns the "Detector Number" row only when column B says `Detector Number`, the row below has an `… Energy` label in column A, and column C holds a detector number. Otherwise the sheet is treated as single channel.

New routines: `ThermoAvgDetectorRow`, `ThermoAvgDetectorPrefix` (functions) and `ThermoAvgSplitDetectors` (A, S).

### Batch commands: which files stay open (A)

These commands are typed in D1 of a Fit_ sheet (the `Name` cell) or A1 of a Graph_ sheet, then the shortcut key is pressed (see [Advanced usage](Advanced_usage.md#3-batch-processing-in-depth)).

| Change | Editions |
|:--|:--|
| `debugp` (each file fitted from the previous file's Fit_ sheet) never closed its targets, so every selected workbook stayed open. Now each target is saved after its fit, kept open only until the next file has copied its setup, then closed; the last one is closed after the loop (`DebugPrev_CloseSource`). A failing file (no Fit_ sheet, runtime error) is closed without saving, and the previous good file stays the source. As with `debugc`, only the host workbook stays open | A |
| `debug`, `debuga`, `debugf` (Fit_ D1) and `debug`, `debugn` (Graph_ A1) close each target by its own name instead of whatever workbook happened to be active | A |
| The host workbook (where the command was typed) is skipped even if it is in the selection | A |

New routine: `DebugPrev_CloseSource` (A). The std and pub `debugAll` are unchanged from 9.10.

### Routines changed 9.10 → 9.11

`CLAM2` (version string; A, S, P), `ThermoAvg5BL` (A, S), `debugAll` (A). In the public edition only the version string changed.

---

## 9.00–9.10

| Version | Editions | Area | Change |
|:--|:--|:--|:--|
| 9.10 | A | Narrow Shirley (ABG) | The Tougaard term is now the convolution of the fitted peaks with the Tougaard cross-section (`NS_TougaardFormula`), and column C = NS + Tougaard + polynomial, with no ratio and no end-point offset. B (C2) is fitted (≥ 0, fixed if bold) and starts at B4 × C6 on a new fit; C6 is held at 1 in active mode. A refit keeps the fitted B instead of resetting it to 2866 |
| 9.10 | A, S, P | Active Shirley family (ABG) | Solver constraint s_SVSC ≥ 0 (C2 ≥ C3 in BE, C3 ≥ C2 in "Ab"), skipped when both ends are bold or the ± % limits make it infeasible |
| 9.10 | A | Slope (ABG) | After each fit, B7 shows k_slope (eV⁻², `SlopeK_Formula`, A7 labelled `k_slope eV-2`) and C4 shows the Shirley part B8 × s |
| 9.10 | A, S, P | Version | `ver` = 9.10 / 9.10a / 9.10p |
| 9.09 | A, S, P | All ABG fits | The Solver variable range (`ABG_Vars`) skips column D (row labels). Through 9.08 the text cells made Solver return "Error in model" (code 13) without a message, so no ABG fit ever ran |
| 9.09 | A | Narrow Shirley | Rebuilt on Herrera-Gomez et al. 2025, eqs 4–5: convolution kernel with Tw and sd, s_NS in eV⁻¹, active mode convolves the fitted peaks, and C10 (NS pks) chooses which leading peaks get a step. New-fit defaults Tw = sd = range/5 and s_NS from the step size; C10 is kept after the fit. Replaces the 9.08 Proctor–Sherwood Shirley × erf step at a fixed BE |
| 9.09 | A | Narrow Shirley | `NS_AddBGConstraints` passes the Tw/sd limits to SolverAdd as Variants; a Double argument caused "An unexpected internal error occurred, or available memory was exhausted". The active fit now also limits B7:B10 and no longer adds the B6 limits four times |
| 9.09 | A | Peak-Shirley | One SVSC step per peak, s_i in row 10 of each peak column (0–1 eV⁻¹, fitted, starting at the whole-step value). The tail options no longer clear row 10. 9.08 read I_start/I_end from B2/B3/B5, averaged instead of summing the per-peak terms, and forced s_i to 0 |
| 9.09 | A, S, P | Active Shirley | C4 shows s_SVSC = \|C2 − C3\| / (ΔE·\|ΣP\|) in eV⁻¹ (`SVSC_sFormula`); it was \|B2 − B3\|/range. BE and "Ab" use the same C2/C3 limits (9.08 swapped them in "Ab") |
| 9.09 | A | Slope | Column 99 holds the Shirley step only (zero at the low-energy end); BG = base + B8·Shirley + (1 − B8)·slope term in both BE and "Ab". The active base level is C3/C2 instead of B6, B6 and B7 are fixed in the main fit, and the active pre-fit runs only on a new fit |
| 9.09 | A, S, P | Helpers | `BG_StepE` (energy step for integrals) and `BG_Num` (locale-safe number text in formulas) |
| 9.09 | S, P | debugc | The 9.08 adv fix that copies the host's peak count and BG type reaches the std and pub code. (In S and P the `debugc` cell command is not dispatched, so this path is not reachable from a cell) |
| 9.09 | A, S, P | Version | `ver` = 9.09 / 9.09a / 9.09p |
| 9.08 | A, S, P | VAMAS import | `LoadVAMAS` reads the ISO 14976 layout field by field instead of at PHI line offsets, so Kratos AXIS Supra (ESCApe) exports load: interleaved intensity/transmission (intensity kept), blocks with different names (one sheet and `.txt` each), KE converted to BE for XPS. PHI output is unchanged; an unreadable file raises "VAMAS: <reason>" and `debugAll` continues |
| 9.08 | A, S, P | VAMAS on Mac | CR and LF are stripped from every line in `VMS_ImportSplit` and `LoadVAMAS`. Windows line ends broke the "NORM"/"REGULAR" tests, so no `.txt` was written |
| 9.08 | A | Fitting | A runtime error inside `FitCurve` is trapped: Excel state is restored, the error is recorded as `errFitRuntime`, and `debugAll` lists the file, closes it without saving and continues |
| 9.08 | A | Fitting | Removed the retired "ASGL" re-fit block, which overwrote TGL/TG/SL/V peaks with #DIV/0! formulas and stopped `debugc` with Type mismatch |
| 9.08 | A | debugc | Copies the host's peak count (CW9) and BG type (row 20, CW:CY) to the target, so copied peaks and bold BG parameters are kept |
| 9.08 | A, S, P | Comparison files | `CloseCompWorkbook` closes comparison and reference workbooks read hidden without saving (EachComp; MaxIpCked A, S; ExtractionData A); files saved hidden by older runs are repaired once. Code comments say 9.07, but it first ships in 9.08 |
| 9.08 | A, S, P | Batch | `debugAll` opens each file through `DebugAll_OpenTarget` and skips corrupted workbooks, listing them at the end. The "All Supported" filter is cut below 255 characters; since 9.05 the longer filter made `GetOpenFilename` return False on Windows |
| 9.08 | A | Import (Kratos Excel) | `ExportNCTC` finds the "Binding energy (eV)"/"Spectrum" pair in the first 20 columns; sheet names are cleaned by `CleanSheetName` |
| 9.08 | A, S, P | Version | `ver` = 9.08 / 9.08a / 9.08p |
| 9.07 | A, S, P | Performance | Block reads and batched formula writes instead of per-cell access; Tougaard integral computed once per call; Shirley integral as a running sum (O(p) per iteration). Results are unchanged; the gain is largest on Mac |
| 9.07 | A, S, P | Peak models | Thompson–Cox–Hastings pseudo-Voigt (Form V): FWHM1 = Gaussian, FWHM2 = Lorentzian width (default FWHM1/2), amplitude = area |
| 9.07 | A, S, P | Import | SPECS SpecsLab Prodigy `.xy` importer (`ImportXY`, `debugAll` modes 1/2), converted to VAMAS text; KE → BE for XPS; repeated scans averaged. Tested on a synthetic file only |
| 9.07 | A, S, P | Integration | `IntegrationTrapezoid` clears only non-numeric cells. The 9.00 array rewrite wrote the Y range back as values, replacing the peak formulas that `FitError` re-integrates; FitError uncertainties from 9.00–9.06 should be re-checked |
| 9.07 | A, S, P | Robustness | `ReleaseBatchLock` releases `debugAll`'s screen lock on early exits. Integer → Long/CLng overflow fixes (EngBL, EachComp; ObbCheck A, S); maxv as Double in GetAutoScale/GetCalibrate. PlotCLAM2 Ip guard and ExportFit off-by-one fixed. A only: FitError shows "n/a" for a zero parameter, GetNoiseRemover handles equal neighbours, FitSAXS deletes chart series from the end |
| 9.07 | A, S | ExportPHI | A fresh FreeFile per file (the hand-incremented number passed 511 on large depth profiles) and a write-error handler that resumes |
| 9.07 | A, S, P | Import errors | `VMS_ImportSplit` traps errors around `CLAM2`; the `SPE_WriteOneRegion` trap is disarmed after Resume |
| 9.07 | A, S, P | Mac | The file picker no longer builds invalid AppleScript for an empty type list. A only: `listfiles` retries with a case-insensitive extension match, `LoadFile2List` drops the hard-coded backslash, `GetOut` restores DisplayAlerts after a failed SaveAs |
| 9.07 | A, S, P | Housekeeping | Per-call Debug.Print traces on batch paths commented out (A 44, S 19, P 7 sites). `ver` = 9.07 / 9.07a / 9.07p |
| 9.06 | A | ExportPHI | The last three header Debug.Print lines removed; a rerun batch filled the Immediate window and raised a spurious "Overflow" |
| 9.06 | A, S, P | Batch | `KeBL` reports too few data rows with Debug.Print instead of a MsgBox that froze unattended batches |
| 9.06 | A, S, P | Import (.spe) | `SPE_WriteOneRegion` traps errors around `CLAM2`, so one failing region no longer aborts the rest of the file |
| 9.05 | A, S, P | Import | PHI MultiPak `.spe` import (`ImportSPE` and batch; float32-LE on PC, float64-BE on UNIX) and Thermo Avantage `.vgd` import (OLE2 reader, raw KE sheet only) |
| 9.05 | A, S, P | Import / batch | `.vms`/`.iso` read directly by `VMS_ImportSplit`, avoiding Excel's converter dialog on Mac. `debugAll` modes 1/2 recognise `.spe`/`.vgd`/`.vms`/`.iso` (multi-dot names work); Mac file access is granted per folder |
| 9.05 | A, S, P | VAMAS import | `VAMAS_CleanLabel` strips control characters from labels; an unknown abscissa falls back to BE/eV; Long cursors fix "Overflow" on wide or multi-block files |
| 9.05 | A, S, P | Save | A stale workbook with the target name is closed before SaveAs; on Mac a failed SaveAs is retried once after `grantFileAccess` |
| 9.05 | A, S | Batch (PHI csv) | Sheets flagged `phi`, `ang` or `multi` skip Avantage/SES detection, which had stopped csv batches before the `.txt` export. `ExportPHI` sanitises labels, retries a failed open on Mac and skips a failed write |
| 9.05 | A | Batch (Mac) | `listfiles` uses Dir() instead of FileSystemObject, so folder batches (modex = 2) work on Mac. `ver` = 9.05 in adv only (std/pub stay 9.00a/9.00p) |
| 9.04 | A | Batch (debugc/debugp) | The "no Fit_ sheet" check looks in the target workbook, so such files are skipped instead of ending the batch, and the right workbook is closed. The premature re-fit before copying the host's peaks was removed |
| 9.03 | A, S, P | Save | On Mac `grantFileAccess` runs before SaveAs; the error handler restores DisplayAlerts and stops instead of analysing the unconverted `.txt` |
| 9.03 | A, S, P | Comparison | `ExistSheetInWb` checks the hidden comparison workbook, not the caller's; `EachComp` pads the chart series before indexing. A, S: `MaxIpCked` tests the bare file name and the Mac Gold C K lookup uses a Dir wildcard |
| 9.03 | A, S, P | Flicker | ShowRef removed from BG-fitting SolverSolve calls; `FitCurve` keeps ScreenUpdating off for the whole fit |
| 9.02 | A, S, P | Solver | ShowTrial/HideWindow return True only for Reason 1, so Solver stops silently at its limits and keeps the last trial. A: MaxTime for modePre 1/2 raised from 10 s to 60 s |
| 9.01 | A, S, P | Flicker / batch | ScreenUpdating/EnableEvents re-set after operations that Windows Excel resets them on; windows of workbooks the macro opens are hidden; screenLockCount keeps the screen locked for a whole `debugAll` batch |
| 9.01 | A, S, P | Comparison | A single-file pick is normalised from String to Array (ExtractionData, GetCompare, FitRatioAnalysis, FitAnalysis); EachComp's "no Graph_ sheet" check tests ns = 1 |
| 9.01 | A, S, P | Normalisation | `GetNormalize` "edge"/"extr" widen or clamp a bad range instead of ending, use a one-step cutoff, write to slot ncomp + 1, and always return afterwards |
| 9.01 | A, S, P | Housekeeping | Short Manual-calculation windows restored around FitAnalysis and EachComp, reverting 9.00's whole-pipeline Manual mode |
| 9.00 | A, S, P | Robustness | `RestoreAppState` on every early exit in the `CLAM2` pipeline, so errors or cancelled dialogs no longer leave screen updating off or Calculation Manual |
| 9.00 | A, S, P | Batch | `debugAll`: backSlash set on both platforms, single picks normalised, and cancelled or empty selections report with a MsgBox instead of exiting silently |
| 9.00 | A, S, P | Fitting | The # peaks cell is no longer reset after a BG-type change, so added doublets survive "continue fitting"; the ">30 peaks" prompt auto-continues in batch mode |
| 9.00 | A, S, P | Integration | `IntegrationTrapezoid` reads and writes ranges as arrays (faster FitError); this introduced the formula-overwrite regression fixed in 9.07 |
| 9.00 | A | Batch / Mac | Avantage `.xls`: the first "Acq"/"Exp" sheet is activated before dispatch. `PushChartsToPPT` reports "not available on Mac" |
| 9.00 | A, S, P | Version | `ver` = 9.00 / 9.00a / 9.00p; not bumped again until 9.05 (adv) and 9.07 (std, pub) |

### Sources for 9.00–9.06

The 9.00–9.06 rows rest on the 9.00/9.01 revision report, the 9.00 update summary, the v853 changes summary and `CHANGELOG_v905.md`/`CHANGELOG_v906.md`, each checked against the code; where they disagreed, the code won. Many items `CHANGELOG_v905` lists first appeared in 9.00–9.04. The v905 and v906 changelogs are identical, so the 9.06 rows rest on `CHANGELOG_v906` alone. No 9.00 std/pub files survive, so 9.00 and 9.01 cannot be told apart for S and P.

The theory behind the 9.09/9.10 background changes is in [Background and formulations](Background_and_formulations.md). Practical use is in [Advanced usage](Advanced_usage.md#1-active-backgrounds-in-practice).
