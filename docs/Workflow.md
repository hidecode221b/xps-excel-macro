# Workflow

This page takes one spectrum from the raw file to exported peak areas, then shows how to run the same steps on many files. It covers all three editions (adv, std, pub) of EX3ms 9.11. Where a step exists only in some editions, the editions are named. For every command and cell, see the instruction guide for your edition.

[README](../README.md) · [Installation guide](Installation_guide.md) · [Cheat sheet](Cheat_sheet.md) · [Advanced usage](Advanced_usage.md) · [Background and formulations](Background_and_formulations.md) · Instruction guides: [pub](../pub/Instruction_guide.md), [std](../std/Instruction_guide.md), [adv](../adv/Instruction_guide.md)

![General workflow: data file, CLAM2 shortcut, data sheet, Graph_ sheet, Fit_ sheet, results, and the batch path through debugAll](../images/workflow.svg)

## Contents

1. [The one rule: type, then press the shortcut](#1-the-one-rule-type-then-press-the-shortcut)
2. [Open or import the data](#2-open-or-import-the-data)
3. [Make the Graph_ and Fit_ sheets](#3-make-the-graph_-and-fit_-sheets)
4. [Calibrate, identify and compare on the Graph_ sheet](#4-calibrate-identify-and-compare-on-the-graph_-sheet)
5. [Fit on the Fit_ sheet](#5-fit-on-the-fit_-sheet)
6. [Read and export the results](#6-read-and-export-the-results)
7. [Thermo Avantage files: single and multi-channel](#7-thermo-avantage-files-single-and-multi-channel)
8. [Batch paths](#8-batch-paths)
9. [Worked example: Au 4f from a multi-channel file](#9-worked-example-au-4f-from-a-multi-channel-file)
10. [When something goes wrong](#10-when-something-goes-wrong)

## 1. The one rule: type, then press the shortcut

EX3ms has one entry point, the macro `CLAM2`. During installation you give it a shortcut key, for example Ctrl+Q (see the [Installation guide](Installation_guide.md)). Each step below works the same way:

1. Type a command or value in the cell named in the table.
2. Press the shortcut key.

The macro decides what to do from the active sheet's name (`Graph_…`, `Fit_…`, `Exp_…`, …) and the command cells (A1, C10, D1). If you press the shortcut with no workbook open, it starts the batch routine `debugAll` instead ([section 8](#8-batch-paths)).

## 2. Open or import the data

| Data | What to do | Editions |
|:--|:--|:--|
| Two-column `.txt`, `.csv` or `.xlsx` | Open it. A1 must say what the x-axis is: `KE/eV`, `BE/eV`, `PE/eV` (XAS), `AE/eV` (AES), `ME/eV` (other) | all |
| VAMAS `.vms` / `.iso` (PHI MultiPak, Kratos ESCApe) | Open the file and press the shortcut. You get one sheet and one `.txt` per region; kinetic-energy XPS blocks are converted to binding energy | all |
| PHI MultiPak `.spe` | Run the macro `ImportSPE` | all |
| Thermo Avantage `.vgd` | Run the macro `ImportVGD`. The file holds no photon energy, so you are asked for it later | all |
| SPECS Prodigy `.xy` | Run the macro `ImportXY`. Repeated scans are averaged | all |
| Thermo Avantage reporting Excel (`.xls`/`.xlsx`) | Open it and press the shortcut on an acquisition sheet ([section 7](#7-thermo-avantage-files-single-and-multi-channel)) | std, adv |
| Kratos ASCII, Scienta SES, Amptek `.mca`, beamline files | See the instruction guide for your edition | std, adv |

Keep the workbook name to 19 characters or fewer, not counting the extension. The data sheet takes the workbook name, and the other sheets add a prefix to it (`Graph_`, `Fit_`, `Norm_`, …).

## 3. Make the Graph_ and Fit_ sheets

Press the shortcut on the data sheet. The macro asks for:

| Question | What to enter | Shortcut |
|:--|:--|:--|
| Photon energy (XPS) | e.g. `1486.6` | Type the source in **B1** of the data sheet first: `AlKa` (1486.6 eV), `MgKa` (1253.6 eV) or `PE: 650 eV` |
| Elements | e.g. `Au,C,O`, or a group such as `3d`, `NM` | A number after an element sets its expected ratio: `C2,O1` |

The workbook is saved as `.xlsx`. It now has three sheets: the data sheet, `Graph_<name>` and `Fit_<name>`. The Fit_ sheet starts with a peak guess for the identified elements inside its fit range.

## 4. Calibrate, identify and compare on the Graph_ sheet

The Graph_ sheet converts the energy scale. For XPS,

$$\mathrm{BE} = h\nu - \mathrm{WF} - \mathrm{Char} - \mathrm{KE}$$

with hν in **B2**, the work function in **B3** and the charge shift in **B4**. Change a value and press the shortcut to redraw.

| To do this | Type | In | Editions |
|:--|:--|:--|:--|
| Calibrate on C 1s (284.6 eV) or Au 4f7/2 (84.0 eV) automatically | `cali` (Shirley) or `calip` (polynomial) | A1 | std, adv |
| Put the maximum at a given BE | `auto{84.0}` | A1 | all |
| Set the charge shift for every spectrum | `auto'-7.8'` | A1 | all |
| Mark the elements again | `elem` | C10 | all |
| Show chemical-state markers | `chem` | C10 | all |
| Send the calibration to the Fit_ sheet | `ana` | C10 | all |
| Add a spectrum to compare | `comp` (then `G1`, `J1`, … for more) | D1 | all |
| Offset and scale the displayed curves | `auto`, `auto10`, `auto(1,10)`, `automax`, `offset10` | A1 | all |
| Name the legends | `leg` (makes a `samples` sheet) | A1 | all |
| Divide or subtract the compared spectrum | `norm`, `diff` (→ `Norm_`, `Diff_`) | A1 | all |
| Normalise an absorption edge, or extrapolate an onset | `edge`, `extr` (→ `Edge_`) | A1 | all |

Scaling changes only the displayed curves. The fit always uses the original data. A `Norm_`, `Diff_` or `Edge_` sheet is a new data sheet: press the shortcut on it to get its own Graph_ and Fit_ sheets.

## 5. Fit on the Fit_ sheet

![Fit_ sheet layout: background type in A1:C1, background parameters in B2:C10, labels in column D, one peak per column from E, objectives in B11 and B14, fit range in B16/B17, data from row 31 and helper columns 98–103](../images/sheet_layout.svg)

Work through the sheet from top to bottom:

| Step | Cell | What to enter |
|:--|:--|:--|
| 1. Background | A1:C1 | Pick from the drop-down lists, e.g. `Shirley` `ABG`. Two letters are enough |
| 2. Fit range | B16, B17 | Lower and upper energy (eV). Include enough flat background on both sides |
| 3. Number of peaks | B13 | New peaks are copied from the last one and shifted slightly |
| 4. Peak start values | rows 2, 4, 6 of each peak column | BE, FWHM1, amplitude (area) |
| 5. Peak shape | row 11 | `G`, `L`, `GL`, `V`, `TGL`, `DSL`, … ([shapes](Background_and_formulations.md#peak-shapes)) |
| 6. Fix a value | any parameter | Make the cell **bold** |
| 7. Limit a BE | row 2 | Make the cell *italic*: limited to ± CY8 eV |
| 8. Link areas | row 19 | `(4;` in the first peak, `3)` in the second: area ratio 4 : 3 |
| 9. Link energies | row 20 | `[` in the first peak, `3.7]` in the second: second peak 3.7 eV above the first (`n3.7` = below) |
| 10. Fit | — | Press the shortcut. Excel Solver fits the peaks (and an active background) |
| 11. Refine | — | Press the shortcut again. Each run starts from the last result |

**Static or active background.** `BG` (static) fits the background to the data first and then the peaks on top of it. `ABG` (active) refits the background together with the peaks on every Solver step. For the Shirley family, the active background is built from the fitted peaks, not from the data. The formulas are on the [Background and formulations](Background_and_formulations.md#backgrounds) page.

| Background | A1 | B1 | C1 | Editions |
|:--|:--|:--|:--|:--|
| Shirley | `Shirley` | `BG` / `ABG` | | all |
| Peak-Shirley (one step per peak) | `Shirley` | `Peak` | | adv |
| Tougaard | `Tougaard` | `BG` | | all |
| Polynomial (x normalised to −1…1) | `Polynominal` | `BG` / `ABG` | | all |
| Polynomial + Shirley / + Tougaard | `Polynominal` | `Shirley` / `Tougaard` | `BG` / `ABG` | all (active Polynomial-Shirley: adv) |
| Narrow Shirley | `Narrow` | `Shirley` | `BG` / `ABG` | adv |
| Slope + Shirley | `Slope` | `Shirley` | `BG` / `ABG` | adv |
| Error function, arctangent, Victoreen (XAS edges) | `Erf`, `Arctan`, `Victoreen` | `BG` / `ABG` | | all |
| Fermi edge or cutoff | `Sigmoid` | `Fit` (or `Convoluted`, `Fit`) | | all |

The drop-down spells the polynomial `Polynominal`; type it that way.

**Check the fit.** After each run, look at:

| Cell | Measure | Editions |
|:--|:--|:--|
| B14 | χ² summed over the fit range (Solver target) | all |
| B26 | χ²* = B14 / (N − p) | all |
| B27 | Abbe criterion (≈ 1 for uncorrelated residuals) | adv |
| B28, B29 | R-factor, adjusted R² | adv |

The residual columns sit to the right of the peak curves. A wavy residual means a peak or background is missing.

## 6. Read and export the results

| Result | Where |
|:--|:--|
| P. Area (fitted area; for chemical-state ratios) | row 15 of each peak column |
| S. Area = P. Area / RSF (for element ratios under the same conditions) | row 16 |
| N. Area = P. Area / corrected RSF (for element ratios under different conditions) | row 17 |
| T.I., S.I., N.I. (the same areas by trapezoid integration of each peak curve) | rows 21–23 |
| Factors for the N. Area: CAE, grating, KE exponent, transmission a and b, angle θ | B19:B24 |

P. Area is the true area only for G, L, GL, TG, TGL, EG and V; see [peak areas](Background_and_formulations.md#peak-areas).

| To export | Type | In | Result |
|:--|:--|:--|:--|
| Fit table and curves | `exp` (`expb`: each peak drawn on the background, std and adv) | Fit_ D1 | `Exp_Fit_<name>` sheet |
| Python script for lmfit | `lmfit` | Fit_ D1 | `Pyt_<name>` sheet |
| Fit results of several workbooks | `ana`, then select the workbooks | Fit_ D1 | `Ana_` table and `Cmp_` overlay |
| Spectra on BE, KE or for Origin | `exp`, `expk`, `expo` | Graph_ A1 | `Exp_<name>` sheet |
| VAMAS file | `vms` | Graph_ A1 | `<name>_khe.vms` and a `Vms_` sheet |
| Text files | press the shortcut on an `Exp_` or `Exp_Fit_` sheet | — | one file per spectrum (column pair): tab-separated `.txt` in adv, comma-separated `.csv` in std and pub |

## 7. Thermo Avantage files: single and multi-channel

*(std, adv)* Avantage's reporting Excel export holds one acquisition per sheet. Open the workbook and press the shortcut on an acquisition sheet, one whose H1 starts with `Acq` or `Exp`. From 9.11 the macro checks each sheet on its own and chooses one of two paths:

![Single-channel Avantage sheets are written as one two-column .txt per sheet; multi-channel sheets with a Detector Number row are split into one workbook per detector](../images/avantage_formats.svg)

| | Single channel (normal XPS) | Multi-channel (channeltron detectors) |
|:--|:--|:--|
| Recognised by | A15 = `Kinetic Energy (E)` or `Binding Energy (E)`, A16 units, data from row 17 | B column = `Detector Number (D#)` with detector numbers 1…N from column C, and an `… Energy (E)` label in A on the next row |
| Counts | column C | one column per detector, all on one energy scale |
| Output | `<workbook>_<sheet>.txt` per sheet, two columns, header `KE/eV <tab> <workbook>_<sheet>` | `<name>_ch<N>.xlsx` per detector that has any non-zero count, in the same folder; one sheet, A1 `KE/eV` (or `BE/eV`), B1 the name |
| Example | `Cr_4min_400E.xls` → `Cr_4min_400E_C1s.txt`, `…_Cr2p.txt`, `…_O1s.txt`, `…_wide.txt` | `G2_PE650_15k_CAE050.xlsx` → `G2_PE650_15k_CA_ch2.xlsx` … `_ch8.xlsx`; ch1 and ch9 (all zero) are skipped |
| Then | Analyse each `.txt` as a two-column file: one Graph_/Fit_ workbook per region | Open each `_ch<N>.xlsx` and press the shortcut, or select them all in `debugAll` |

Details of the multi-channel path:

- The default `<name>` is the source workbook name cut to its first 15 characters. An interactive run asks once per workbook, with the default filled in. A batch run uses the default.
- If one workbook holds more than one multi-channel sheet, the sheet name is added: `<name>_<sheet>_ch<N>`.
- File and sheet names are cut to 31 characters, and the characters `\ / ? * : [ ] < > | "` are removed.
- At the end a message lists the files saved and the detectors skipped. Batch runs show no message.

The text export of Avantage (C2 starts with `Ele…`) is converted to a two-column sheet and analysed directly.

## 8. Batch paths

There are two kinds of batch run.

**Raw files → analysed workbooks (`debugAll`).** Run `debugAll` from the Macros list, or press the shortcut with no workbook open.

1. Select any mix of `.txt`, `.xlsx`, `.csv`, `.vms`, `.iso`, `.spe`, `.vgd` and `.xy` files (std also `.mca`; adv and std also `.xls`).
2. Enter the elements, for example `C,O,Ti`. In std and adv you can leave the box blank: the element is then read from each file name (`111216_0459_O1s` gives O).
3. Each file is converted, analysed and saved as `.xlsx` next to the original. Files that cannot be read are skipped and listed at the end.

**One finished workbook → many workbooks (the `debug…` commands).** Set up one workbook the way you want; it is the host. Type a command in its Graph_ A1 or Fit_ D1, press the shortcut and select the target workbooks.

![Batch commands: Fit_ D1 debug, debuga, debugf, debugc, debugp; Graph_ A1 debug, debugn, char, vamas; which edition has each; only the host stays open](../images/batch_modes.svg)

| Type | In | What is copied to each target | Editions |
|:--|:--|:--|:--|
| `debug` | Fit_ D1 | background, fit range and peak setup; then the target is fitted | all |
| `debuga` | Fit_ D1 | as `debug`, but each file starts from the previous file's fitted BE, FWHM and amplitudes (good for a depth profile or a temperature series) | all |
| `debugf` | Fit_ D1 | the N. Area factors (B19:B24) | all |
| `debugc` | Fit_ D1 | the host's whole fit sheet (peaks, peak count, BG type, bold cells) onto the target's existing Fit_ sheet; then refit | adv |
| `debugp` | Fit_ D1 | each file is fitted from the previous file's fit sheet, one after another | adv |
| `debug` | Graph_ A1 | calibration, display and database settings | all |
| `debugn` | Graph_ A1 | the normalisation reference used with `norm` | all |
| `char` | Graph_ A1 | each compared spectrum's charge shift and legend (from the `samples` sheet), back to its own workbook | std, adv |
| `vamas` | Graph_ A1 | (nothing copied) the selected workbooks' spectra are combined into one VAMAS file | all |

What 9.11 does with the files:

- The host stays open. It is skipped even if you select it as a target.
- Each target is saved and closed by its own name once it is done, so only the host is open at the end.
- With `debugp`, a target stays open only until the next file has copied its fit setup; then it is closed. The last one is closed after the loop. Through 9.10 every `debugp` target stayed open.
- A file that fails (no Fit_ sheet, runtime error) is closed without saving and listed at the end. With `debugp` the previous good file stays the source.

## 9. Worked example: Au 4f from a multi-channel file

This example uses `Multi_channels/G2_PE650_15k_CAE050.xlsx` (std or adv).

1. Open the workbook. Select the sheet `Au4f_G2_PE650_sp050` and press the shortcut. Accept the name `G2_PE650_15k_CA`. Seven workbooks, `…_ch2.xlsx` to `…_ch8.xlsx`, are written.
2. Open `G2_PE650_15k_CA_ch4.xlsx` and press the shortcut. Enter `650` for the photon energy (or type `PE: 650 eV` in B1 first) and `Au` for the elements.
3. On `Graph_…`, type `auto{84.0}` in A1 and press the shortcut. B4 now holds the charge shift that puts Au 4f7/2 at 84.0 eV. Type `ana` in C10 and press the shortcut to pass it to the Fit_ sheet.
4. On `Fit_…`, set A1:C1 to `Shirley` `ABG`, B16/B17 to the fit range, B13 to `2`, row 11 to `GL` in both peaks, `(4;` and `3)` in row 19, and `[` and `3.7]` in row 20. Press the shortcut, then press it again.
5. Read the areas in rows 15–17 and χ²* in B26. Type `exp` in D1 for an `Exp_Fit_` sheet, or `lmfit` for a Python script.
6. To fit the other detectors the same way, type `debug` in D1 of this Fit_ sheet, press the shortcut and select `_ch2`, `_ch3`, `_ch5` … `_ch8`.

[Background and formulations](Background_and_formulations.md#backgrounds) shows the same Au 4f spectrum with each background.

## 10. When something goes wrong

| Symptom | Likely cause |
|:--|:--|
| The fit returns at once and nothing changes | Text in the Solver variable range (B:C or the peak block), e.g. a label typed in a parameter cell. Solver stops with code 13 and the macro does not report it |
| Solver reports no feasible solution | Conflicting limits, e.g. a BE typed as `4568` instead of `456.8` against a BE-difference link |
| Ratio/BE-difference links are not met exactly | They are re-solved up to CW17 times (default 10) and then left as they are |
| A sheet-name error | The workbook name is longer than 19 characters |
| A compile error at a Solver line | The Solver reference is not ticked in the VBA editor ([Installation guide](Installation_guide.md)) |

The background-specific pitfalls are listed under [Things to know](Background_and_formulations.md#things-to-know).
