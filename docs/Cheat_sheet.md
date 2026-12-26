# EX3ms 9.11 cheat sheet

One page of tables for daily use. **A** = advanced, **S** = standard, **P** = public; "all" = A, S, P. Every command below was checked against the dispatch code of `LoadCLAMv911_{adv,std,pub}.vb`.

How it works: type a keyword in the right cell of the active sheet, then press the shortcut key assigned to `CLAM2`. The macro decides what to do from the active sheet's name prefix (`Graph_`, `Fit_`, …) and the cell contents. Full details: [Workflow](Workflow.md), the edition's `Instruction_guide.md` ([pub](../pub/Instruction_guide.md), [std](../std/Instruction_guide.md), [adv](../adv/Instruction_guide.md)).

## Macros to run

| Macro (Macros list, Alt+F8 / Tools > Macro > Macros) | Editions | Use |
|:--|:--|:--|
| `CLAM2` | all | Main entry point. Assign a shortcut key (for example Ctrl+Q, or Option+Cmd+E on Mac Excel) |
| `debugAll` | all | Batch conversion and analysis of selected files. A shows a mode menu; S and P go straight to file selection |
| `ImportSPE`, `ImportVGD`, `ImportXY` | all | PHI `.spe`, Thermo `.vgd`, SPECS `.xy` |
| `ReleaseBatchLock` | all | Turns screen updating and events back on if a stopped batch left Excel frozen |
| `SolverInstall1` | all | Re-installs the Solver add-in and its reference |
| `requestFileAccess` | all | Mac: grants access to the files listed in `file_list.xlsx` in the database folder |
| `UDsamples` | all | Writes sample `XPS`/`AES` sheets to start a `UD.xlsx` |
| `PushChartsToPPT` | A | Active chart to a PowerPoint slide (not on Mac) |
| `CleanPlot` (A), `CleanPlotStd` (S), `ColorPlot` (A) | A, S | Chart styling |
| `Convert2TxtFromSingleX`, `LoadFile2List`, `ErrorClear`, `debugMacro` | A | Export helpers, file list, silent re-run, self-test |

## Data sheet: A1 header

Energy in column A from row 2, intensity in column B. Keep the workbook name to 19 characters or fewer.

| A1 | Data | Editions |
|:--|:--|:--|
| `KE/eV` | XPS/PES on kinetic energy (asks for photon energy and elements) | all |
| `BE/eV` | XPS on binding energy | all |
| `PE/eV` | XAS on photon energy | all |
| `AE/eV` | AES (KE and dN/dE; no fit) | all |
| `ME/eV` | any other x-axis | all |
| `QE/eV` | residual gas analyser (mass) | all |
| `GE/eV` | grating scan at fixed undulator gap (no fit) | all |
| `EE/eV` | electron energy loss | A |
| `FE/eV` | photodiode scan | A |

B1 shortcuts: `AlKa` (1486.6 eV), `MgKa` (1253.6 eV), `PE: 650 eV`. B1 `phi` / `ang` for PHI MultiPak `.csv` exports (A, S).

## Graph_ sheet

| Cell | Type | Result | Editions |
|:--|:--|:--|:--|
| B2 / B3 / B4 | number | photon energy / work function / charging shift; BE = PE − WF − Char − KE | all |
| C10 | `elem`, `chem`, `ana` | ask for elements again / chemical shifts / update the Fit_ sheet | all |
| D1, G1, J1, … | `comp` | add or replace a compared spectrum (up to 100) | all |
| A1 | `auto`, `auto0`, `auto10`, `auto(1,10)`, `auto[x0:x1,x2:x3]`, `automax`, `autop`, `auto{284.6}`, `auto'-7.8'`, `offset10` | offset/multiple scaling (display only; fits use raw data) | all |
| A1 | `leg` | legends from a `samples` sheet | all |
| A1 | `norm`, `diff` | divide / subtract by the first compared spectrum | all |
| A1 | `edge`, `extr` | edge normalisation / onset extrapolation | all |
| A1 | `exp`, `expk`, `expo` | export to an `Exp_` sheet | all |
| A1 | `vms` | write a VAMAS file | all |
| A1 | `vamas` | combine selected workbooks into one VAMAS file | all |
| A1 | `debug`, `debugn` | batch: copy Graph_ parameters / normalisation reference | all |
| A1 | `cali`, `calip`, `cali1`–`cali9` | automatic charge calibration on C 1s (284.6 eV) or Au 4f7/2 (84.0 eV) | A, S |
| A1 | `char` | batch: per-file legend and charging shift from the host's `samples` sheet | A, S |
| A1 | `cked`, `ckedip` | C K-edge normalisation by the gold reference | A, S |
| A1 | `noise`, `noiseN`, `lcmb`, `geha`, `exps`, `xdi` | spike removal, linear combination, harmonic correction, shared-x / XDI export | A |
| B8 | `[1,2-4]` | average selected scans (beamline data) | A, S |
| C2 | `;100;200;333 eV` | mark peaks from extra photon energies | all |

## Fit_ sheet: command cell D1 (labelled `Name`)

| D1 | Result | Editions |
|:--|:--|:--|
| (empty / `Name`) | fit, or refit from the last result | all |
| `ana` | tabulate fits of other workbooks in `Ana_`, overlay them in `Cmp_` | all |
| `exp`, `expb` | export the fit to `Exp_Fit_` (`expb`: each peak drawn on top of the background) | all |
| `lmfit` | write an lmfit Python script to `Pyt_` | all |
| `debug` | batch: same fit setup from this sheet, then fit each file | all |
| `debuga` | batch: as `debug`, carrying BEs, FWHMs and amplitudes from file to file | all |
| `debugf` | batch: copy RSF / area-correction factors (B19:B24) | all |
| `debugc` | batch: copy this sheet's full setup onto each file's existing Fit_ sheet and refit | A |
| `debugp` | batch: as `debugc`, each fitted file is the source for the next | A |
| `error` | parameter errors from Δχ² = 1 into `Err_` | A |
| `monte`, `monteN`, `strap`, `strapN` | Monte Carlo / bootstrap replicate in `Exp_Fit_` | A |

After a batch (9.11, A): only the host workbook stays open; the targets are saved and closed. See [Advanced usage](Advanced_usage.md#3-batch-processing-in-depth).

## Fit_ sheet: background (A1:B1:C1)

Two letters are enough (`sh`, `po`, …). The last cell is `BG` (static: background fitted first, then peaks) or `ABG` (active: background refitted with the peaks).

| A1 | B1 | C1 | Background | Editions |
|:--|:--|:--|:--|:--|
| `Shirley` | `BG` / `ABG` | | iterative Shirley / active Shirley (SVSC) | all (ABG: all) |
| `Shirley` | `Tougaard` | `BG` / `ABG` | Shirley + Tougaard | all |
| `Tougaard` | `BG` | | Tougaard (B, C, D) | all |
| `Polynominal` | `BG` / `ABG` | | cubic on x = −1…1 | all |
| `Polynominal` | `Normal` / `Shirley` / `Tougaard` | `BG` / `ABG` | polynomial variants | all (Shirley ABG active: A) |
| `Polynominal` | `AsLS` / `Edge` | `BG` / `ABG` | asymmetric least squares / edge points | A |
| `Erf`, `Arctan`, `Victoreen` | `BG` / `ABG` | | XAS edge / pre-edge | all |
| `Sigmoid` | `Fit` / `Convoluted` | (`Fit`) | Fermi–Dirac edge fit | all |
| `CK` | | | C K-edge NEXAFS template | A, S |
| `Shirley` | `Peak` | `ABG` | Peak-Shirley, one s_i per peak (row 10) | A |
| `Shirley` | `Virtual` / `Iterated` | `BG` (/ `ABG`) | virtual / cell-formula Shirley | A |
| `Narrow` | `Shirley` | `BG` / `ABG` | narrow Shirley (+ convolution Tougaard in ABG) | A |
| `Slope` | `Shirley` | `BG` / `ABG` | slope + Shirley | A |
| `Lognormal`, `Double` `Exponential`, `Double` `Sigmoid`, `UDF`, `SAXS` | | | special fits | A |

Any other A1 text falls back to Shirley. Theory: [Background and formulations](Background_and_formulations.md).

## Fit_ sheet: key cells

| Cell | Meaning |
|:--|:--|
| A1:C1 | background type (above) |
| B2:C10 | background parameters (meaning depends on the type) |
| B11 | background-only objective (pre-fit target) |
| B13 | number of peaks (change it to add or remove peaks) |
| A14 / B14 | `Solve chi^2` (all) or `Solve Abbe` (A) / χ² of the fit (Solver target) |
| B16 / B17 | fit range, lower / upper bound (eV) |
| B19:B24 | N. Area factors: CAE, grating, IMFP exponent, transmission a and b, angle θ |
| B26 | χ²* = B14/(N − p) (all) |
| B27 / B28 / B29 | Abbe / R-factor / adjusted R² (A) |
| D1 | command cell (`Name`) |
| D1:D24 | row labels: text, never part of a Solver variable range |
| E… (one column per peak) | 1 name, 2 BE, 3 KE, 4 FWHM1, 5 FWHM2, 6 amplitude (area), 7 shape (0 G … 1 L), 8–10 options a–c (Peak-Shirley: 10 = s_i), 11 Form, 12 β, 14 RSF, 15–17 P./S./N. Area, 19 amplitude ratio, 20 BE difference, 21–23 T.I./S.I./N.I., 24 corrected RSF |
| CW11 | `squares` / `absolute` (absolute: A) |
| CW17 | number of re-solves for ratio/BE-difference constraints (default 10) |
| CW19 | version that created the sheet |
| CY2:CY7 | max/min FWHM1, FWHM2, shape |
| CY8 | ± range (eV) for italic BEs |
| CY9 | GL form label; `Fano` drops CW10 end points from χ² |

## Constraints

| How | Effect |
|:--|:--|
| **Bold** value (peak or background cell) | fixed at that value |
| *Italic* peak BE | limited to the current value ± CY8 eV |
| Row 19: `(4;` `1;` `3)` across peaks, left to right | amplitude ratio 4 : 1 : 3 |
| Row 20: `[` `3.5;` `n3.5]` | BE of the later peaks = first + 3.5 eV, first − 3.5 eV (`n` = negative) |
| An empty peak cell inside a bracket | that peak is not constrained |
| A30 `ME / eV` in bold (A) | amplitudes may go negative |

## Peak Form codes (row 11)

| Form | Shape | Row 6 means | Editions |
|:--|:--|:--|:--|
| `G`, `L`, `GL` | Gaussian, Lorentzian, pseudo-Voigt sum (η = row 7) | area | all |
| `TG`, `TGL` | skewed G / GL (α = row 8, 0–3) | area | all |
| `EG` | exponential Gaussian | area | all |
| `V` | Thompson–Cox–Hastings pseudo-Voigt; FWHM1 = Gaussian, FWHM2 = Lorentzian | area | all |
| `SL` | split Lorentzian (two widths) | height | all |
| `LN` | lognormal | scale | all |
| `F` | Breit–Wigner–Fano | asymptotic level | all |
| `DSL` | Doniach–Šunjić tail on the high side, Lorentzian below | area of the Lorentzian half | all |
| `DS` | Doniach–Šunjić | scale | A (S, P treat it as `L`) |
| `CN`, `SN` | cosine, sine (FWHM1 = period) | amplitude | A |

## Fit measures

| Cell | Measure | Good value |
|:--|:--|:--|
| B14 | Σ (O − E)²/O (Solver target) | smaller is better; compare only on the same data and range |
| B26 | χ²* = B14/(N − p), p = peak parameters | ≈ 1 for counting statistics |
| B27 (A) | Abbe: ½Σ(R_{i+1} − R_i)² / ΣR_i² | ≈ 1 for uncorrelated residuals; ≪ 1 means structure left in the residual |
| B28 (A) | R-factor ΣR/ΣO (signed) | near 0 |
| B29 (A) | adjusted R² | near 1 |

## Batch commands at a glance

| Command | Where | Editions | What is copied | Open afterwards (9.11) |
|:--|:--|:--|:--|:--|
| `debugAll` | Macros list | all | converts and analyses selected files (A: modes 0, 1, 2, 6, 7) | each file saved as `.xlsx` |
| `debug` | Fit_ D1 | all | fit setup from the host, then fit | host only (A) |
| `debuga` | Fit_ D1 | all | as `debug`, BEs/FWHMs/amplitudes carried file to file | host only (A) |
| `debugf` | Fit_ D1 | all | RSF / area-correction factors | host only (A) |
| `debugc` | Fit_ D1 | A | the host Fit_ sheet's full setup | host only |
| `debugp` | Fit_ D1 | A | the previous file's Fit_ sheet | host only (new in 9.11) |
| `debug` | Graph_ A1 | all | Graph_ parameters | host only (A) |
| `debugn` | Graph_ A1 | all | normalisation reference | host only (A) |
| `char` | Graph_ A1 | A, S | legend and charging shift per file from `samples` | — |
| `vamas` | Graph_ A1 | all | spectra of selected workbooks into one VAMAS file | — |

## Common Solver messages and fixes

| Symptom or message | Meaning | Fix |
|:--|:--|:--|
| Compile error at `SolverOk` / `SolverAdd` ("Sub or Function not defined") | no Solver reference in the VBA project | VBE Tools > References > tick *Solver* |
| "No solver installed in Excel Add-in!" | Solver add-in is off | Excel Add-ins > tick *Solver Add-in*, or run `SolverInstall1` |
| Fit returns at once, nothing changes | Solver code 13, "Error in model": text in the variable range | keep labels out of B:C and the peak block; use 9.09 or later for ABG |
| Fit stops, peaks infeasible | Solver code 5 or 20: limits allow no solution / no freedom | check bold cells, italic BE ± CY8, row 19/20 brackets, a mistyped BE (4568 vs 456.8) |
| "Solver encountered an error value in a target or constraint cell" | #DIV/0!, #NUM! in a peak or background cell | check FWHM > 0, `DS` with large negative offsets, empty peak cells |
| "An unexpected internal error occurred, or available memory was exhausted" | typed Double passed to SolverAdd (narrow Shirley, before 9.09) | update to 9.09 or later |
| Ratios or BE differences not met | constraint loop hit CW17 (common with Shirley) | raise CW17, or refit once more |
| Excel frozen after a stopped batch | screen lock left on | run `ReleaseBatchLock` |

More in [Advanced usage, troubleshooting](Advanced_usage.md#9-troubleshooting).
