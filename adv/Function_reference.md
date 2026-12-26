# EX3ms function reference (advanced version 9.11)

This reference lists all 256 Sub and Function routines in the advanced version of EX3ms 9.11, grouped by purpose. Each entry gives what the routine does, how it works (with the formulas it implements), an example, references, and things to know.

Most routines are called by the macro itself. The ones you run directly are `CLAM2` (through its shortcut key), `debugAll`, and the import macros. The [instruction guide](Instruction_guide.md) explains how to use them.

Tiers: **pub** = public, **std** = standard, **adv** = advanced. An entry's tier line shows every version that contains the routine.

## Index

### Entry & dispatch

| Routine | Summary |
|:--|:--|
| [`CLAM2`](#clam2) | Sets the site constants (version, database folder, undulator and Solver settings) and then runs the whole pipeline: `SheetNameAnalysis` decides what the active sheet is and handles commands, and `TargetDataAnalysis` loads and plots the data and opens the fit. |
| [`SheetNameAnalysis`](#sheetnameanalysis) | Checks the database folder, resets the run state, works out which kind of sheet is active, and either executes the command typed in that sheet (export, calibration, comparison, batch, fit summary ...) or prepares the raw data sheet for `TargetDataAnalysis` (renaming it and saving the workbook as `.xlsx`). |
| [`TargetDataAnalysis`](#targetdataanalysis) | Recognises the data format from header cells and runs the matching chain of loaders, plotters and the fit setup, or one of the special converters. |
| [`GetOut`](#getout) | Finishes a run: activates the Graph (or Fit) sheet, shows fit or timing messages if enabled, saves the workbook as `.xlsx`, reports error codes, and restores Excel. |
| [`Gcheck`](#gcheck) | Reads the grating value in B1 of a Graph sheet and sets the grating index. |
| [`Initial`](#initial) | Resets the run state, checks that Excel is set up correctly (decimal separator, Solver add-in), and removes leftovers from the previous run. |

### Data loading & import

| Routine | Summary |
|:--|:--|
| [`FormatCLAM2`](#formatclam2) | Parses the CLAM2 file header (photon energy, KE range and step, pass energy, grating, number of scans), locates the data block, and builds the per-scan Check sheet when several scans were recorded. |
| [`FormatData`](#formatdata) | A simple, position-based loader: finds the energy and intensity columns, counts repeated scans, and selects the last scan as the data to plot. |
| [`KeBL`](#kebl) | Sets the photon energy and default parameters for a new manual import, finds the data rows, and sorts the data into the order the Graph sheet expects. |

### Instrument file import

| Routine | Summary |
|:--|:--|
| [`ThermoAvg5BL`](#thermoavg5bl) | Converts Thermo Avantage (Alpha110) exports into two-column `BE/eV` (or `KE/eV`) data that EX3ms can analyse. |
| [`iphoto_conv`](#iphoto_conv) | Rearranges the region header lines of an "iphoto"-variant SES text file into the order that `SESdatasetup` expects. |
| [`SESdatasetup`](#sesdatasetup) | Converts each region of an SES text file into a two-column angle-integrated spectrum (`KE/eV`, EDC) and an energy × angle matrix sheet, and saves each region as its own workbook. |
| [`ExportPHIang`](#exportphiang) | Collects the stacked angle (or cycle) blocks of a MultiPak angle-resolved export side by side into one table, for thickness evaluation. |
| [`ExportPHI`](#exportphi) | Writes one tab-separated `.txt` file per region (and per depth step or cycle) from a MultiPak CSV export. |
| [`MultipakE`](#multipake) | Draws one BE chart (reversed axis, CPS) of all regions or blocks in a MultiPak CSV sheet. |
| [`MultipakF`](#multipakf) | Plots the measured data, envelope, background and every fitted component from a MultiPak fit export on one BE chart. |
| [`MultipakSA`](#multipaksa) | Splits the atomic-concentration table into columns and draws a 100 % stacked column chart of the composition of each sample. |
| [`MultipakSF`](#multipaksf) | Splits a MultiPak fit summary into columns and re-tabulates it as one block per spectrum: bands across, fit parameters down. |
| [`ExportNCTCsheets`](#exportnctcsheets) | Runs `ExportNCTC` on every sheet of a NECTEC (NCTC) XPS export workbook that holds spectrum data. |
| [`ExportNCTC`](#exportnctc) | Exports the BE/intensity columns of one NCTC region sheet as a two-column `BE/eV`/`AlKa` text file. |
| [`ExportKratos`](#exportkratos) | Copies the BE/intensity columns of a Kratos export into a new two-column sheet with the headers `BE/eV`/`AlKa`. |
| [`VamasCasa`](#vamascasa) | Test routine that turns a fixed block of a CasaXPS VAMAS file into two columns. |
| [`mcaPlot`](#mcaplot) | Converts an SDD multichannel spectrum into photon energy against counts, plots it, and writes a tab-separated `.txt`. |
| [`VAMAS_CleanLabel`](#vamas_cleanlabel) | Removes invisible control characters from a VAMAS label so that sheet names and exported `.txt` file names are clean. |
| [`VMS_Num`](#vms_num) | Converts one VAMAS line, as Excel stored it in a cell, to a number. |
| [`VMS_IsIn`](#vms_isin) | Returns True if the trimmed `s` is exactly one of the `\|`-separated items in `list`. |
| [`LoadVAMAS`](#loadvamas) | Reads every data block of a VAMAS (ISO 14976) file. |
| [`SPE_ParseFile`](#spe_parsefile) | Parses a PHI MultiPak `.spe` file: the ASCII header, the region list and the binary layout. |
| [`ImportSPE`](#importspe) | Asks for one or more PHI MultiPak `.spe` files. |
| [`ImportSPE_OneFile`](#importspe_onefile) | Converts one `.spe` file, with all its regions, into one multi-block VAMAS text on a sheet `Vamas_<file>`, then calls `CLAM2`. |
| [`ImportVGD`](#importvgd) | Asks for one or more Thermo Avantage `.vgd` files and creates one raw KE/intensity sheet per file in the current workbook. |
| [`ImportVGD_OneFile`](#importvgd_onefile) | Reads one `.vgd` file and writes a sheet with kinetic energy in column A and intensity in column B. |
| [`XY_HeaderValue`](#xy_headervalue) | Tests whether a Prodigy comment line has the form `# <key>: <value>` with a matching key (case-insensitive). |
| [`XY_CleanLine`](#xy_cleanline) | Replaces tabs, CR, LF, NUL and non-breaking spaces (Chr 160) with ordinary spaces. |
| [`XY_IsDataLine`](#xy_isdataline) | Returns True if a line of a `.xy` file is a data line, that is, its first non-blank character is a digit, `+`, `-` or `.`. |
| [`XY_SafeLabel`](#xy_safelabel) | Turns a free-text SpecsLab Prodigy region name into a short label that is valid both as part of an Excel sheet name and as part of a file name on Windows and macOS. |
| [`XY_SplitLabel`](#xy_splitlabel) | Splits a region label into the VAMAS "species" (element) and "transition" (orbital) fields, the same way `ImportSPE` does for .spe files. |
| [`XY_ParseFile`](#xy_parsefile) | Reads a SPECS SpecsLab Prodigy `.xy` text export and collects each region's energy axis, photon energy, pass energy, work function and intensity (averaged over repeated scans) into a `T_XYInfo` record. |
| [`XY_BuildVamas`](#xy_buildvamas) | Builds VAMAS (ISO 14976) text for the chosen regions as a one-column array, so it can be written to a sheet in one step and then read by `LoadVAMAS` like any other VAMAS file. |
| [`XY_BaseName`](#xy_basename) | Returns the file name without folder and extension, cut to 25 characters, and returns the folder (with its trailing separator) in `destFolder`. |
| [`ImportXY`](#importxy) | Imports one or more SPECS SpecsLab Prodigy `.xy` files. |
| [`ImportXY_TryOne`](#importxy_tryone) | Runs `ImportXY_OneFile` for one file and returns "" on success or the error text on failure. |
| [`ImportXY_OneFile`](#importxy_onefile) | Parses one `.xy` file, writes all its regions as one multi-block VAMAS sheet, and runs `CLAM2` on that sheet. |
| [`ThermoAvgDetectorRow`](#thermoavgdetectorrow) | Tells the two Thermo Avantage "reporting Excel" layouts apart. |
| [`ThermoAvgDetectorPrefix`](#thermoavgdetectorprefix) | Returns the name stem for the per-detector workbooks `<name>_ch<N>.xlsx`. |
| [`ThermoAvgSplitDetectors`](#thermoavgsplitdetectors) | Saves every detector column of a multi-channel Avantage sheet that holds any non-zero count as its own workbook `<prefix>_ch<N>.xlsx`, next to the source workbook, in the two-column layout `CLAM2` analyses directly. |

### Graph & plotting

| Routine | Summary |
|:--|:--|
| [`PlotCLAM2`](#plotclam2) | Creates the `Graph_` sheet from the loaded data: copies energy and intensity, normalises or differentiates the intensity, applies optional denoising and smoothing, and draws the BE (or PE) chart and, for KE-based data, a second KE chart. |
| [`PlotElem`](#plotelem) | Draws the XPS and Auger line markers with labels on the BE and KE charts, as formulas that follow later changes of photon energy, WF, charging, offset and multiplier. |
| [`SheetCheckGenerator`](#sheetcheckgenerator) | Creates an empty `Check_` sheet template with columns X, Y and Norm and a chart (Y on the primary axis, Norm on the secondary axis) for checking a scan against a normalisation signal. |
| [`offsetmultiple`](#offsetmultiple) | Repositions the charts on the Graph sheet and resets their intensity axes so all (re-scaled) spectra are visible. |
| [`descriptGraph`](#descriptgraph) | Writes the parameter header of a Graph sheet (photon energy, work function, charging, energy range, scans, offset/multiplier) and the formulas that convert the raw energy column into the plotted axis, according to the data mode. |
| [`descriptHidden1`](#descripthidden1) | Writes the hidden bookkeeping block of a Graph sheet: macro version, data count, grating, database names and the header of the element table. |
| [`numMajorUnitsCheck`](#nummajorunitscheck) | Chooses the major tick spacing of the energy axis from the width of the energy range. |
| [`scalecheck`](#scalecheck) | Works out rounded axis limits for the energy axis, and the intensity range, of the current Graph or Fit sheet. |
| [`PlotContour`](#plotcontour) | Draws an intensity map as an Excel top-view surface (contour) chart. |
| [`CleanPlot`](#cleanplot) | Makes the spectra on every chart of the active sheet thick and semi-transparent, which helps when many overlapping spectra are compared. |
| [`ColorPlot`](#colorplot) | Restyles the charts of the active sheet: removes gridlines, sets a white chart area and colours the spectra along a blue-to-red rainbow. |
| [`RainbowColorValue`](#rainbowcolorvalue) | Returns an RGB colour on a blue → cyan → green → yellow → red scale for a value from 0 to 100. |
| [`PushChartsToPPT`](#pushchartstoppt) | Copies the active chart into a new slide of PowerPoint and adds a text box with the workbook name, hyperlinked to the workbook file. |

### Elements & databases

| Routine | Summary |
|:--|:--|
| [`ElemXPS`](#elemxps) | Reads the element list from the user, looks up every core level and Auger line of those elements in the selected database, corrects the XPS sensitivity factors for the actual photon energy, and writes the line table used for the BE markers and for the initial fit peaks. |
| [`PlotChem`](#plotchem) | Adds chemical-shift reference markers (compound names with their BE) for the identified core levels to the BE and KE charts. |
| [`HigherOrderCheck`](#higherordercheck) | Reads additional photon energies (higher grating orders, anode ghosts or satellites) from C2 so that `ElemXPS`/`PlotElem` mark the lines they produce. |
| [`descriptHidden2`](#descripthidden2) | Stores the graph's energy limits and the element database counts in the hidden block, so a later run can restore the element markers. |
| [`libCasa`](#libcasa) | Reshapes a one-column CasaXPS library into a table with one element/line per row, on a new sheet `CasaXPSFactors`. |
| [`XPSCasa`](#xpscasa) | Loads the tab-separated CasaXPS database `CasaXPS.txt` from the database folder `direc` and looks up the requested elements (`ElemD`, comma separated, or `all`). |
| [`UDsamples`](#udsamples) | Fills a new workbook with a minimal example of the user-defined database `UD.xlsx`: an `XPS` sheet (element, orbital, BE, ASF), an `AES` sheet (element, Auger line, KE, RSF) and an empty `Notes` sheet. |

### Calibration & scaling

| Routine | Summary |
|:--|:--|
| [`GetAutoScale`](#getautoscale) | Sets the offset (row 9, column 2 of each spectrum block), multiplier (row 9, column 3) or charging shift (row 4) of every spectrum on the sheet automatically, so that spectra can be compared on a common scale. |
| [`GetCalibrate`](#getcalibrate) | Fits the reference peak on the matching `Fit_` sheet and writes the charging correction to the Graph sheet, so that C 1s is at 284.6 eV (or Au 4f7/2 at 84.0 eV, or the elastic peak at 0 eV shift). |

### Comparison & normalization

| Routine | Summary |
|:--|:--|
| [`GetCompare`](#getcompare) | Adds spectra from other processed workbooks to the current Graph sheet so they can be overlaid, offset and normalised. |
| [`EachComp`](#eachcomp) | Opens each workbook the user selected, finds the matching Graph, Fit or Ana sheet in it, and copies its spectrum or fit results into the current workbook. |
| [`GetNormalize`](#getnormalize) | Builds a derived spectrum on the Graph sheet and copies it as values into a new sheet `Norm_`, `Diff_`, `Edge_`, `Extr_` or `Lcmb_<data>`, which can then be analysed like raw data. |
| [`CombineLegend`](#combinelegend) | Creates or updates the `samples` sheet (one row per spectrum: name, file, PE, cutoff, WF, C 1s, Char, UpChar) and uses it to set the legend names of the compared spectra. |

### Background functions

| Routine | Summary |
|:--|:--|
| [`ShirleyIteratedBG`](#shirleyiteratedbg) | Builds a Shirley background from live worksheet formulas and lets Excel Solver find the Shirley scale factor. |
| [`ShirleyActiveSetup`](#shirleyactivesetup) | Sets up the "active" Shirley background. |
| [`ShirleyActiveBG`](#shirleyactivebg) | Iterative active Shirley. |
| [`ShirleyVirtualBG`](#shirleyvirtualbg) | A fast "virtual" Shirley background. |
| [`ShirleyTougaardBG`](#shirleytougaardbg) | Mixes a Shirley background, a Tougaard background and a cubic polynomial baseline. |
| [`NarrowShirleyBG`](#narrowshirleybg) | Builds the narrow-Shirley (NS) background of Herrera-Gomez et al. |
| [`ShirleyBG`](#shirleybg) | Calculates the standard iterative Shirley background (Proctor–Sherwood algorithm) between the fit range limits and writes it into column C. |
| [`ShirleyIteration`](#shirleyiteration) | Computes an iterative Shirley background for an energy array `C1` and an intensity array `C2` (both n×1, 1-based). |
| [`SlopeShirleyBG`](#slopeshirleybg) | A "slope" background. |
| [`PolynominalShirleyBG`](#polynominalshirleybg) | A weighted mix of an iterative Shirley background and a cubic polynomial. |
| [`ErfBG`](#erfbg) | An error-function step background, mainly for XAS edges: a constant, plus a linear slope, plus an erf step. |
| [`TangentArcBG`](#tangentarcbg) | An arctangent step background for XAS pre-edge/edge removal: a constant, plus a slope, plus an arctan step. |
| [`VictoreenBG`](#victoreenbg) | Fits an XAS pre-edge background as a polynomial in (E − E_pre), using only the pre-edge region when a pre-edge energy is given. |
| [`PolynominalBG`](#polynominalbg) | Fits a cubic polynomial background on a normalised energy axis, using the data points at both ends of the fit range. |
| [`PolynominalAsLSBG`](#polynominalaslsbg) | A cubic polynomial BG fitted over the whole range with a smoothness penalty, weighted by λ. |
| [`PolynominalEdgeBG`](#polynominaledgebg) | A cubic polynomial BG fitted to separate numbers of pre-edge and post-edge points, with a constant post-edge offset (an edge jump) removed before fitting. |
| [`PolynominalNormalBG`](#polynominalnormalbg) | A cubic polynomial background on the raw (non-normalised) energy axis. |
| [`LogNormalBG`](#lognormalbg) | Models the background, for example a secondary-electron tail, as a log-normal function of kinetic energy. |
| [`TougaardIteration`](#tougaarditeration) | Calculates a Tougaard background using the three-parameter universal inelastic cross-section. |
| [`TougaardBG`](#tougaardbg) | Calculates a Tougaard background with the universal cross-section. |
| [`PolynominalTougaardBG`](#polynominaltougaardbg) | A weighted mix of a Tougaard background and a cubic polynomial, scaled by a normalisation factor that Solver fits. |
| [`XponetialBG`](#xponetialbg) | Fits a background made of a constant plus two exponential decays on the normalised energy axis. |
| [`BG_StepE`](#bg_stepe) | Returns the energy step ΔE of the fit range in eV. |
| [`BG_Num`](#bg_num) | Turns a number into text for a worksheet formula, always with "." as the decimal mark. |
| [`SVSC_sFormula`](#svsc_sformula) | Returns the formula for C4, the SVSC parameter $s$ of the active Shirley background in eV⁻¹. |
| [`SlopeK_Formula`](#slopek_formula) | Returns the formula for $k_\mathrm{slope}$ (eV⁻²), the strength of the slope part of the active slope background. |
| [`NS_Formula`](#ns_formula) | Returns the narrow-Shirley (NS) background formula: the intensity $P$ in column 99 convolved with the NS step kernel. |
| [`NS_TougaardFormula`](#ns_tougaardformula) | Returns the Tougaard part of the active narrow-Shirley background, as the convolution of the fitted peaks with the Tougaard cross-section. |
| [`NarrowShirleyActiveSetup`](#narrowshirleyactivesetup) | Switches the narrow-Shirley background to its active form, so the NS and Tougaard terms are recalculated from the fitted peaks on every Solver trial. |
| [`NS_AddBGConstraints`](#ns_addbgconstraints) | Adds the Solver limits for the narrow-Shirley cells B6:C10. |

### Peak fitting & Solver

| Routine | Summary |
|:--|:--|
| [`FitInitial`](#fitinitial) | Creates a fresh `Fit_` sheet from the Graph sheet: copies the calibrated energy and intensity, sets the default fit range, and draws the three fit charts (data + fit, residual, box plot). |
| [`FitInitialGuess`](#fitinitialguess) | Creates the initial peak table from the database lines (found by `ElemXPS`) that fall inside the fit range, including automatic spin–orbit doublet constraints. |
| [`FitRange`](#fitrange) | Reads the Fit sheet parameters, handles wide survey spectra by creating a sub-range `Fit_BE...` sheet, converts the fit range to row numbers `startR`/`endR`, and decides whether this is an initial or repeated fit. |
| [`FormulaCheck`](#formulacheck) | Repairs unbalanced constraint brackets in the amplitude-ratio row (row 19, `( … )`) and the BE-difference row (row 20, `[ … ]`) of the Fit sheet. |
| [`FitCurve`](#fitcurve) | Fits the spectrum in the Fit sheet: computes the selected background, builds the peak model, sets up Excel Solver with all bounds and constraints, solves (repeating until ratio/BE-difference constraints are met), and writes the results. |
| [`FitEF`](#fitef) | Fits a Fermi edge with a Fermi–Dirac function on a polynomial background, optionally followed by a Gaussian convolution to separate thermal and instrumental broadening. |
| [`FitSigmoid`](#fitsigmoid) | Fits a step edge (Fermi edge or secondary-electron/work-function cut-off) with a Fermi–Dirac sigmoid whose height and background are cubic polynomials. |
| [`FitDoubleSigmoid`](#fitdoublesigmoid) | Fits two Fermi–Dirac steps (e.g. |
| [`FitUDF`](#fitudf) | Fits a user-defined onset function: a cubic background plus a power-law rise above a threshold. |
| [`GetOutFit`](#getoutfit) | Tidies the Fit sheet after a fit: relabels and clears unused background-parameter cells for the chosen background, formats peak shape cells, counts free parameters, and calls `GetOut`. |
| [`descriptFit`](#descriptfit) | Writes the left-hand parameter panel and the hidden parameter block of a new Fit sheet: BG type, fit range, analyser and RSF-correction constants, FWHM/shape limits, residual statistics and the drop-down lists for the BG type. |
| [`descriptCK`](#descriptck) | Applies a preset model for the carbon K-edge NEXAFS spectrum (arctan step plus 15 Gaussian-type peaks), and evaluates the π* fraction after the fit. |
| [`descriptInitialFit`](#descriptinitialfit) | Labels the peak-parameter table, computes the trapezoid-integrated peak areas, and writes the formula for the corrected relative sensitivity factor (RSF) of every peak. |
| [`SolverSetup`](#solversetup) | Resets Excel Solver and sets its options according to the global precision and engine modes. |
| [`SolverSetupEF`](#solversetupef) | Resets Solver with high-precision options, for Fermi-edge, sigmoid, SAXS and linear-combination fits. |
| [`ShowTrial`](#showtrial) | Tells Solver what to do when it pauses: continue past a step-through pause, but stop silently when a time or iteration limit is hit. |
| [`HideWindow`](#hidewindow) | The same Solver callback as `ShowTrial`: continue on a step-through pause, stop silently on a limit. |
| [`descriptEFfit`](#descripteffit) | Prepares a Fit sheet for a Fermi-edge fit: it clears the old parameter and result area, writes default starting values and labels, and colours the parameter cells. |
| [`FitEq_ReadX`](#fiteq_readx) | Speed helper (added in v9.07). |
| [`FitEquations`](#fitequations) | Writes a worksheet formula for every peak component, the sum of the fit, residuals and the figures of merit (χ², Abbe, R-factor, adjusted R²), and builds the fit charts. |
| [`descriptGConv`](#descriptgconv) | Adds the numerical Gaussian convolution of the fitted Fermi–Dirac or sigmoid curve, so that instrumental broadening can be fitted. |
| [`ABG_Vars`](#abg_vars) | Returns the Solver variable cells of an active-background fit: the background parameters in columns B:C and the peak parameters from column E on, skipping column D. |

### Fit results & export

| Routine | Summary |
|:--|:--|
| [`formatVamas`](#formatvamas) | Exports the spectrum of the Graph sheet as an ISO 14976 (VAMAS) text file, `<name>_khe.vms`, that ULVAC-PHI MultiPak and other programs can import. |
| [`ExportCmp`](#exportcmp) | Copies the calibrated spectra of a Graph (or Cmp) sheet as values into an `Exp_` sheet, laid out as X/Y column pairs ready for `Convert2Txt` or for pasting into Origin. |
| [`ExportFit`](#exportfit) | Copies the fitted data table (energy, data, background, BG-subtracted data, peak components and their sum) as values into an `Exp_Fit_<name>` sheet with Origin-style headers. |
| [`ExportChk`](#exportchk) | Copies each individual scan of a multi-scan measurement into an `Eck_` sheet as X/Y pairs, so every scan can be written to its own text file and analysed separately. |
| [`Convert2TxtFromSingleX`](#convert2txtfromsinglex) | Writes one tab-separated text file per Y column, each containing the shared X column and that Y column. |
| [`Convert2Txt`](#convert2txt) | Writes every X/Y column pair of the active sheet to its own text file in the workbook folder (tab-separated `.txt`, or comma-separated `.csv` when `delimiter = "csv"`). |
| [`FitRatioAnalysis`](#fitratioanalysis) | Combines the per-element `Ana_` summaries of several elements (e.g. |
| [`ExportLmfit`](#exportlmfit) | Writes a Python script fragment for the lmfit package to a `Pyt_<name>` sheet, reproducing the Excel fit model (Gaussian peaks with their constraints) so the fit can be checked in Python. |
| [`FitAnalysis`](#fitanalysis) | Summarises the fit results (BE, areas, FWHM) of the current and the selected workbooks into an `Ana_` sheet with charts, and collects their background-subtracted spectra into a `Cmp_` sheet for overlay. |
| [`MonteExport`](#monteexport) | Turns the exported fit table into a generator of synthetic spectra (fit model plus random noise) for Monte Carlo or bootstrap estimation of the uncertainty of fitted parameters. |
| [`FitError`](#fiterror) | Estimates a ± standard error for every free peak parameter by finding how far it must move for χ² to rise by 1, and propagates these to an area uncertainty. |
| [`ShowResults`](#showresults) | Shows a message box describing the last Solver return code. |
| [`descriptEndfit`](#descriptendfit) | Writes the result labels and the derived-quantity formulas (KE, Fermi width, total width) after an edge or sigmoid fit, and adds residual statistics for a box plot. |
| [`ExportXDI`](#exportxdi) | Meant to export a XAS spectrum in XDI (XAS Data Interchange) format. |
| [`IntegrationTrapezoid`](#integrationtrapezoid) | Returns the area under a curve given by x and y ranges, using the trapezoidal rule. |

### Batch processing

| Routine | Summary |
|:--|:--|
| [`ReleaseBatchLock`](#releasebatchlock) | Releases the screen lock taken at the start of a batch and restores Excel's normal state. |
| [`SPE_ImportSplit`](#spe_importsplit) | Converts each region of a `.spe` file into its own workbook `<file>_<region>.xlsx` next to the source file. |
| [`SPE_WriteOneRegion`](#spe_writeoneregion) | Builds a one-block VAMAS text for region r in a new workbook, saves it, runs `CLAM2` on it, then saves and closes it. |
| [`VGD_ImportSplit`](#vgd_importsplit) | Converts a Thermo Avantage `.vgd` spectrum into a workbook `<file>.xlsx` with a raw KE/intensity sheet, saved next to the source. |
| [`VMS_ImportSplit`](#vms_importsplit) | Loads a VAMAS text file line by line into a new workbook, saves it as `<file>.xlsx`, and runs `CLAM2`. |
| [`XY_ImportSplit`](#xy_importsplit) | Batch import of a `.xy` file: every region becomes its own saved and analysed workbook, as `SPE_ImportSplit` does for `.spe` files. |
| [`XY_WriteOneRegion`](#xy_writeoneregion) | Creates, analyses, saves and closes one workbook for one `.xy` region. |
| [`DebugAll_OpenTarget`](#debugall_opentarget) | Opens one batch target and returns False if it cannot be opened, so `debugAll` can skip a corrupted file and report it at the end instead of stopping. |
| [`debugAll`](#debugall) | Batch processing: runs the EX3ms analysis (`CLAM2`) on many files in sequence, converting raw data to analysed .xlsx workbooks, or copying graph/fit parameters from the current workbook to many others. |
| [`DebugPrev_CloseSource`](#debugprev_closesource) | Closes the workbook that `debugp` kept open as the fit source for the next file, unless it is the host workbook. |

### Beamline (BL3.2Ua) tools

| Routine | Summary |
|:--|:--|
| [`ExtractionData`](#extractiondata) | Collects the ring current Ie and the gold-mesh drain current Ip of every scan from several already-processed CLAM2 workbooks into one table, and plots both against the scan sequence. |
| [`MaxIpCked`](#maxipcked) | Finds the photon energy of the maximum of the gold-mesh current Ip near the carbon K edge (284–286 eV) in the `_Ip` workbook of the same measurement and uses it to set the photon-energy shift. |
| [`ScanCheck`](#scancheck) | Builds the `Check_` sheet with every scan's CPS, ring current Ie, mesh current Ip and CPS/Ip, their averages, and charts, and averages the selected scans for the Graph sheet. |
| [`EngBL`](#engbl) | Plots a grating/photon-energy scan normalised to ring current, or converts a photodiode current to photon flux, with major grid lines at the undulator harmonics. |
| [`ScanRangeCheck`](#scanrangecheck) | Parses the scan-selection text `[list]` into the list of scan numbers to average. |
| [`ObbCheck`](#obbcheck) | Builds a `Time_<data>` sheet that puts all scans on a time axis and plots count rate, ring current, normalised counts, photon flux and fluence against time. |
| [`PhotoBL`](#photobl) | Averages the scans of a BL3.2Ua NEXAFS/XAS file and builds the Graph, Check and Photo sheets: TEY (Is/Ip) or TFY (If/Ip) against photon energy, its derivative, and per-scan diagnostics. |
| [`PEEMCheck`](#peemcheck) | Plots the PEEM drain current (Id) against photon energy, normalised to 100 mA ring current, and the ROI intensities divided by Id. |
| [`QuantumEfficiencyPD`](#quantumefficiencypd) | Returns the quantum efficiency (electrons per photon) of the beamline AXUV100 photodiode with an Al 40 nm filter at photon energy `Cx` (eV). |
| [`PhotonFlux`](#photonflux) | Converts a photodiode current scan into photon flux (photons/s per 100 mA ring current) against photon energy, and shows the undulator gap / first-harmonic energy. |
| [`ManualScan`](#manualscan) | Plots a manual motor or position scan of beamline currents (Ip, Is, Im) against position, normalised to ring current or as a ratio Is/Ip. |
| [`M0scan`](#m0scan) | Plots the drain current Ip (µA per 100 mA ring current) against M0 mirror position, for beam alignment. |
| [`LoadPEG`](#loadpeg) | Loads a simulated grating efficiency curve as `PE/eV` data and runs the normal analysis on it, so that it can be compared with measured flux or yield spectra. |

### Simulation & special analysis

| Routine | Summary |
|:--|:--|
| [`Simulation`](#simulation) | Builds a synthetic XPS (or XAS) spectrum from the database peak positions and sensitivity factors of chosen elements, adds a background, writes it to a `Sim_` sheet and runs the normal analysis on it. |
| [`FitSAXS`](#fitsaxs) | Fits a SAXS curve with the form factor of non-interacting spheres whose radius follows a Gaussian size distribution. |
| [`descriptUDFfit`](#descriptudffit) | Clears the peak table and writes the initial parameter layout for the user-defined (Fermi-edge + DOS) fit. |
| [`descriptSAXSfit`](#descriptsaxsfit) | Sets up the parameter panel for the SAXS particle-size fit and switches the graph to log–log axes. |
| [`descriptDSfit`](#descriptdsfit) | Writes the initial parameters for a fit with two Fermi–Dirac (sigmoid) edges, each with polynomial BG and DOS terms. |
| [`descriptSigfit`](#descriptsigfit) | Writes the initial parameter panel for a Fermi–Dirac (sigmoid) edge fit with cubic polynomial BG and DOS terms. |
| [`descriptGSConv`](#descriptgsconv) | Writes the scattering-intensity kernel of non-interacting spheres with a Gaussian size distribution, one column per sphere radius, for the SAXS fit. |
| [`HistogramPlot`](#histogramplot) | Sorts one or two columns of numbers into a histogram of 20 equal bins and plots each column as a bar chart on a new sheet `Histo_<data sheet>`. |
| [`Hist2Dbinning`](#hist2dbinning) | Builds a 2D histogram (a count matrix) of the (x0, x1) pairs, using the bin edges already on the `Histo_` sheet. |

### Binary & file helpers

| Routine | Summary |
|:--|:--|
| [`SanitizeFileLabel`](#sanitizefilelabel) | Replaces characters that are not allowed in Windows/Mac file names with `-`. |
| [`ReadFileBytes`](#readfilebytes) | Reads a whole file into a 1-based byte array. |
| [`CFB_U16`](#cfb_u16) | Reads an unsigned 16-bit little-endian integer at 0-based offset `off`. |
| [`CFB_U32`](#cfb_u32) | Reads an unsigned 32-bit little-endian integer at 0-based offset `off` and returns it as a Double. |
| [`BytesToSingleLE`](#bytestosinglele) | Converts 4 bytes at 0-based offset `off` into an IEEE-754 float32 (little-endian). |
| [`BytesToDoubleBE`](#bytestodoublebe) | Converts 8 big-endian bytes at offset `off` into a float64. |
| [`BytesToDoubleLE`](#bytestodoublele) | Converts 8 little-endian bytes at offset `off` into a float64. |
| [`FindBytes4`](#findbytes4) | Finds the first position of a 4-byte pattern, searching from `startAt`. |
| [`BytesToAsciiString`](#bytestoasciistring) | Converts a range of 1-based byte positions into a string, one character per byte. |
| [`SplitLinesSafe`](#splitlinessafe) | Splits text into lines whatever the line ending (CRLF, LF or CR). |
| [`TokenizeWS`](#tokenizews) | Splits a string on runs of spaces. |
| [`CFB_ReadChain`](#cfb_readchain) | Follows a regular FAT sector chain in an OLE2 (MS-CFB) file and returns the joined bytes. |
| [`CFB_ReadMiniChain`](#cfb_readminichain) | Same as `CFB_ReadChain`, but follows the mini-FAT inside the in-memory mini-stream (the root entry's data). |
| [`CFB_ReadEntryName`](#cfb_readentryname) | Reads the name of a 128-byte CFB directory entry. |
| [`CFB_ReadStream`](#cfb_readstream) | Returns the raw bytes of a named stream inside an OLE2/MS-CFB compound file (Thermo Avantage `.vgd`). |
| [`SPE_LastValue`](#spe_lastvalue) | Returns the value of the last `Key: value` line in a `.spe` header whose key matches exactly (case-insensitive), or `defaultVal` if none matches. |
| [`SPE_AllValues`](#spe_allvalues) | Returns every value of a key, in file order, as a 0-based String array. |
| [`SPE_FindLastNoSpectralRegIdx`](#spe_findlastnospectralregidx) | Returns the index of the last header line whose key is exactly `NoSpectralReg`, or −1 if there is none. |
| [`SPE_ExtractFirstNumber`](#spe_extractfirstnumber) | Returns the first token of a free-text value that is numeric, or `defaultVal` if there is none. |
| [`XY_ReadFileText`](#xy_readfiletext) | Reads a whole text file as a string, one byte per character, and handles byte-order marks. |
| [`listfiles`](#listfiles) | Returns the full paths of all files in a folder with the given extension. |

### Platform (Mac/Windows) helpers

| Routine | Summary |
|:--|:--|
| [`InstanceCount`](#instancecount) | Returns the number of running `Excel.exe` processes. |
| [`ExcelRenew`](#excelrenew) | Workaround for old Excel versions: saves the text file opened in a second Excel instance as `.xlsx`, closes that instance, and tries to reopen the file in the instance that holds the macros. |
| [`Select_File_Or_Files_Mac`](#select_file_or_files_mac) | Shows the macOS "choose file" dialog (multi-select) restricted to a file type and returns the selected POSIX paths as an array. |
| [`GetSpecialFolderPath_MacScript`](#getspecialfolderpath_macscript) | Returns the user's home folder on Mac (e.g. |
| [`FileOrFolderExistsOnMac`](#fileorfolderexistsonmac) | Returns True if a file or folder exists on Mac. |
| [`grantFileAccess`](#grantfileaccess) | Asks macOS (through Excel's sandbox API) for permission to read/write the listed files or folders. |
| [`GetUniqueParentFolders`](#getuniqueparentfolders) | Returns the list of distinct parent folders (with trailing "/") of the given paths. |
| [`GetGrantTargets`](#getgranttargets) | From a list of selected files, returns the parent folders of those files that need a folder-level grant (.spe, .vgd, .vms, .iso), or Empty if there are none. |

### Utilities

| Routine | Summary |
|:--|:--|
| [`GetNoiseRemover`](#getnoiseremover) | Removes single-point spikes (e.g. |
| [`RestoreAppState`](#restoreappstate) | Puts Excel back into its normal interactive state after the macro has switched off screen updating, events and automatic calculation. |
| [`FitErr_Pct`](#fiterr_pct) | Returns the relative error in percent as text, $100\,\mathrm{errv}/\mathrm{oriv}$ formatted `0.0`, or `n/a` when the parameter value is 0. |
| [`ExistSheetInWb`](#existsheetinwb) | Returns True if the given workbook contains a sheet with exactly the given name. |
| [`CloseCompWorkbook`](#closecompworkbook) | Closes a comparison workbook that the macro opened only to read data, without saving it. |
| [`Delsheets`](#delsheets) | Deletes the temporary database sheets `XPSFactors`, `AESFactors`, `PICFactors` and `ChemFactors` if they exist in the active workbook. |
| [`InspectDelimiter`](#inspectdelimiter) | Guesses the field delimiter of a text line. |
| [`CleanSheetName`](#cleansheetname) | Makes a string usable as an Excel sheet name or file label. |
| [`TransposeSheet`](#transposesheet) | Copies the used range of the active sheet, transposed, into a new sheet `TP_<data>`. |
| [`test`](#test) | Empty development stub; it does nothing. |
| [`printIntegrate`](#printintegrate) | Integrates column B over column A with the trapezoidal rule and shows the area. |
| [`Interpolate`](#interpolate) | Resamples an x/y table onto a grid k times finer by linear interpolation. |
| [`GetPCA`](#getpca) | Despite the name, it does not do principal component analysis. |
| [`GetClearFormat`](#getclearformat) | Copies the active sheet's table to a new sheet `KL`. |
| [`Differ`](#differ) | Returns the numerical first derivative dI/dE of a spectrum (used for differential Auger spectra and XAS edge derivatives). |
| [`Savitzky`](#savitzky) | Smooths a column of data with a Savitzky–Golay filter of 5, 11 or 29 points. |
| [`WorkbookOpen`](#workbookopen) | Returns True if a workbook with this name (file name with extension, no path) is open in the current Excel instance. |
| [`ExistSheet`](#existsheet) | Returns True if the active workbook has a sheet with exactly this name. |
| [`pinterp`](#pinterp) | Interpolates a y value at position x from tabulated (x, y) data, linearly or with a local quadratic. |
| [`Invisible2visible`](#invisible2visible) | Debug helper that makes control characters visible, e.g. |
| [`OrderOfMagnitude`](#orderofmagnitude) | Converts a power-of-ten scale exponent into an SI prefix letter. |
| [`TestSendToLogFile`](#testsendtologfile) | Writes one line per macro run into a usage log: workbook path, sheet name and the command that was run. |
| [`SendToLogFile`](#sendtologfile) | Appends a line with the given text and a date/time stamp to a text log file. |

### Legacy / not called

| Routine | Summary |
|:--|:--|
| [`LoadBinary`](#loadbinary) | Old test code that dumps the bytes of a fixed binary file into the active sheet. |
| [`descriptCK0`](#descriptck0) | Fills a Fit sheet with a preset 16-peak C 1s K-edge (NEXAFS) model. |
| [`ShirleyActiveSetup2`](#shirleyactivesetup2) | Sets up an active polynomial + Shirley BG, with the end-point intensities in B2/B3 instead of C2/C3. |
| [`ShirleyPeakBG`](#shirleypeakbg) | A Shirley BG built from worksheet formulas. |
| [`ShirleyIteration2`](#shirleyiteration2) | An older Shirley iteration that adjusts a scale factor A instead of using the Proctor–Sherwood normalisation. |
| [`TangentArcBG2`](#tangentarcbg2) | An older arctan background on a normalised x axis. |
| [`SolverSetupWithResults`](#solversetupwithresults) | A debugging Solver setup that pauses after each trial (StepThru). |
| [`SolverResults`](#solverresults) | Runs Solver and keeps or discards the result according to the Solver return code, with a message box for each error. |
| [`SolverIteration`](#solveriteration) | Intended to continue on a step-through pause and stop on Solver limits. |
| [`DelDupsheets`](#deldupsheets) | Deletes one named sheet if it exists. |
| [`descriptGLConv`](#descriptglconv) | Unused prototype for a numerical Gaussian–Lorentzian convolution matrix per peak. |
| [`descriptGFConv`](#descriptgfconv) | Unused prototype for a numerical Gaussian convolution of a Fano (Breit–Wigner) line per peak. |
| [`ThermoAvg4BL`](#thermoavg4bl) | Older importer for Thermo Avantage (Alpha110) Excel exports. |
| [`ScanDivide`](#scandivide) | Averaged the `Time_` sheet data (CPS, Ie, Ip, CPS/Ip, photons/s) over a user-given number of scans and added a cumulative fluence column. |
| [`GetKEAugerX`](#getkeaugerx) | A leftover fragment that estimates Auger kinetic energies (ABC transitions) from a table of core-level binding energies. |
| [`GetKEAuger`](#getkeauger) | A second, unfinished variant of `GetKEAugerX` that averages spin-orbit partner levels when it estimates Auger kinetic energies. |
| [`VPII`](#vpii) | A one-time tool that split a PHI VersaProbe II line table into two sheets. |
| [`ExtractSubFuncCode`](#extractsubfunccode) | A developer utility that listed the `Function` declaration lines of VBA source pasted into a sheet. |
| [`LoadFile2List`](#loadfile2list) | Asks for one or more files and writes a list of them into the active sheet: number, parent folder, file name and full path. |
| [`LoadTXT2Merge`](#loadtxt2merge) | Intended to open several text files and stack their rows (columns A:D from row 2) into one sheet `strSheetGraphName` of workbook `wb`. |
| [`LoadWC2Merge`](#loadwc2merge) | A variant of `LoadTXT2Merge` that stacks columns A:G of each file under a title row holding the file's sheet name. |
| [`LoadVAMAS2`](#loadvamas2) | Splits a VAMAS file on the active sheet into one tab-separated `.txt` file per block, then reports the list of files in a message box. |
| [`ColorStyleGoogle`](#colorstylegoogle) | Developer tool to convert a list of HTML colour codes (Google Material palette) into RGB values and colour each row with its colour. |
| [`debugMacro`](#debugmacro) | Runs a fixed sequence of `CLAM2` calls that exercises graph, chemical-shift and fitting functions (written for the O1s spectrum in the sample file `111216_0459.xlsx`). |
| [`ErrorClear`](#errorclear) | Template showing how a batch step should run `CLAM2` and react to a "skip" error. |
| [`SolverInstall1`](#solverinstall1) | Tries to install the Solver add-in and add a VBA reference to it in the active workbook. |
| [`ShadeBelow`](#shadebelow) | Draws a filled freeform shape (yellow) under series `k` of the active chart. |
| [`Excels1`](#excels1) | Demonstration of copying data between two Excel instances. |
| [`UserNameWindows`](#usernamewindows) | Returns the Windows user name. |
| [`vNumDim`](#vnumdim) | Returns the number of dimensions of an array (0 for a non-array; for a Range 0 if one cell, else 2). |
| [`requestFileAccess`](#requestfileaccess) | Intended to ask macOS once for access to all database files listed in `file_list.xlsx` in the database folder. |
| [`CreateFolderinMacOffice2016`](#createfolderinmacoffice2016) | Creates a folder inside the Office group container (`~/Library/Group Containers/UBF8T346G9.Office/`), where sandboxed Mac Excel can write without asking, and returns its path. |
| [`GetMixedGrantTargets`](#getmixedgranttargets) | Builds one array for a single `grantFileAccess` call: ordinary files keep their exact path, while .spe/.vgd/.vms/.iso files are replaced by their (unique) parent folder. |

---

## Entry & dispatch

### `CLAM2`

**Signature:** `Sub CLAM2()`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** The user's main entry point. Assign it a shortcut key (normally Ctrl+Q) in Developer > Macros > Options and press it on any sheet: a raw data file just opened in Excel, or a `Graph_`, `Fit_`, `Check_`, `Cmp_`, `Ana_`, `Exp_` ... sheet with a command typed in its trigger cell. The code also calls it recursively: `debugAll` (once or twice per file), `FitError` (once per trial value), `Simulation`, `SheetNameAnalysis` (the `ckedip`/`FitIp` sequence and `Bin2d_` sheets), `GetCompare` (indirectly), `SPE_WriteOneRegion`, `VMS_ImportSplit` and the other import splitters.

**What it does:** Sets the site constants (version, database folder, undulator and Solver settings) and then runs the whole pipeline: `SheetNameAnalysis` decides what the active sheet is and handles commands, and `TargetDataAnalysis` loads and plots the data and opens the fit.

**How it works:**
1. `ver = "9.11"`. Detects the OS with `Application.OperatingSystem Like "*Mac*"` and sets `backSlash` to `/` (Mac) or `\` (Windows).
2. Sets the database folder `direc`:
   - Mac: `Library/Group Containers/UBF8T346G9.Office/MyExcelFolder/Data/hideki/XPS/` (made absolute later by `SheetNameAnalysis`).
   - Windows: `C:\Data\Hideki\XPS\`.
3. Sets module-level constants used everywhere else:
   - Display: `windowSize = 1.3`, `windowRatio = 4/3`.
   - `NoCheck = "OFF"` (`"ON"` skips the Check sheet, `"Obb"` adds the Time/fluence sheet), `ElemD = "C,O"` (default elements), `TimeCheck = "0"` (no timing message).
   - Undulator U60: $B(\mathrm{gap}) = A_0 + A_1 e^{A_2\,\mathrm{gap}}$ with `A0 = -0.00044463`, `a1 = 1.0975`, `a2 = -0.02624`; `gamma = 1.2` (GeV), `lambda = 6` (cm). Used by `EngBL`.
   - `fitLimit = 1000` eV (largest range fitted without asking for a sub-range), `modeEng = 1` (GRG Nonlinear), `modePre = 1` (fast Solver options).
   - `mfp = 0.6` (IMFP exponent, $\lambda \propto E^{0.6}$), `qe = 0.063162` electrons/photon (gold mesh at 39.5 eV), `trans = 0.65` (mesh transmission).
   - `para = 300`: column offset of the hidden parameter block in Graph sheets; the comparison limit is `para/3` = 100 spectra.
   - `spacer = 4`, `sftfit = 10`, `sftfit2 = 5` (row offsets of the Fit sheet layout), `maxPeRef = 285.32` eV (C K-edge Ip maximum used by `ckedip`).
4. `Call SheetNameAnalysis`. If it sets `strErr`, restores Excel's state and stops; otherwise `Call TargetDataAnalysis`.

**Example:** Open `240105_1432_C1s.txt` in Excel and press Ctrl+Q. The file is saved as `240105_1432_C1s.xlsx`, the Graph sheet is drawn, the element prompt appears, and a Fit sheet is created.

**References:** Undulator relations used by `EngBL`: $E_1[\mathrm{eV}] = 950\,E^2[\mathrm{GeV}]/(\lambda_u[\mathrm{cm}](1+K^2/2))$, $K = 0.934\,\lambda_u[\mathrm{cm}]\,B[\mathrm{T}]$ (X-ray Data Booklet, LBNL, https://xdb.lbl.gov/).

**Things to know:**
- Edit `direc` (and on Mac the user folder) for your own installation; the database folder must contain `UD.xlsx` and the factor files (see `SheetNameAnalysis`).
- std (`"9.11a"`) and pub (`"9.11p"`) use `direc = "D:\Excel_XPS_macro\DATA\hideki\XPS\"` on Windows, `fitLimit = 500` and `maxPeRef = 285.27` (std); neither sets `modeEng`, so it stays 0 there. pub also leaves `NoCheck`, `qe`, `trans` and `maxPeRef` unset and uses `para = 100` (at most 33 compared spectra).
- `strErr` is cleared by `Initial` (called from `SheetNameAnalysis`), not here.
- 9.09, 9.10, 9.11: only the version string changed (9.09/9.09a/9.09p, 9.10/9.10a/9.10p, 9.11/9.11a/9.11p).

### `SheetNameAnalysis`

**Signature:** `Sub SheetNameAnalysis()`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** `CLAM2` (every run). Also `GetCompare` after a `cked`/`geha` comparison (to run `norm` next). Its behaviour depends on the name of the active sheet and on the command typed in its trigger cell.

**What it does:** Checks the database folder, resets the run state, works out which kind of sheet is active, and either executes the command typed in that sheet (export, calibration, comparison, batch, fit summary ...) or prepares the raw data sheet for `TargetDataAnalysis` (renaming it and saving the workbook as `.xlsx`).

**How it works:**
1. **Database folder.** Normalises `direc`.
   - Mac: prefixes the home folder (`GetSpecialFolderPath_MacScript`) unless `direc` already starts with `/Users`; stops with a message if `UD.xlsx` is missing.
   - Windows: stops if the drive does not exist; creates `UD.xlsx` (via `UDsamples`) if missing; if the folder is missing, offers to create the whole path.
2. Calls `Initial` (clears `strErr`, `strAna`, `pe`, `wf`, `char`, `off = 0`, `multi = 1`, `cmp = -1` ...), turns ScreenUpdating/EnableEvents off (not in `debug` mode) and forces `Application.Calculation = xlCalculationAutomatic`.
3. Windows only: `TestSendToLogFile`. If A1 starts with `[Info`, converts an iPhoto export (`iphoto_conv`).
4. Dispatches on the sheet name:
   - **`Graph_...`** (`Graph_Norm_`, `Graph_Edge_`, `Graph_Extr_` map back to `Norm_`/`Edge_`/`Extr_` data sheets). Reads and validates the parameter cells: B1 grating (non-numeric stops the run), B2 photon energy (`MgKa` → 1253.6, `AlKa` → 1486.6, empty → 40; capped at 1500 eV in KE/BE mode), C2 extra photon energies (`HigherOrderCheck`), B3 WF (default 4), B4 Char (default 0), B8 scan selection, B9 offset, C9 multiplier, C10 `ana`/`chem`/`elem`. Finds the parameter block by searching row 40 for `"Ver."` (resets `para`), and reads `numData` (row 41, `para+12`), `ncomp` (row 45, `para+10`), the element list (row 51, `para+9`), noise and Savitzky–Golay settings (rows 42/43, `para+14`) and the database letters (rows 46–48, `para+11`: C=CasaXPS, S=Scofield/CXRO, T=TechDB, P=PHI, A=AMRSF, V=VG, O=Scienta, else User Defined).
     - A1 commands: `exp...` → `ExportCmp`; `xdi` → `ExportXDI`; `vms` → `formatVamas`; `vamas` → `debugAll` (mode `debugVamas`) then writes all blocks to `<name>_All_khe.vms`; `noise[n]` (default n = 5); `norm`/`edge`/`extr`/`diff`/`lcmb` → `GetNormalize` (always terminal); `cali[p|n]` → `GetCalibrate` (C 1s, Au 4f if the element list starts with `Au`, or the elastic peak when B10 is `+shift`; `p` = polynomial BG, digit = number of peaks); `auto...`/`offset...` → `GetAutoScale`; `leg` → `CombineLegend`; `debug`/`debugn`/`char` → `debugAll`.
     - `comp` in row 1, column 4+3k, sets `cmp = k`; `cked...`/`geha...` in A1 sets `cmp = 0` and `strEdge`. `ckedip` first calls `MaxIpCked`, builds a Fit sheet by a nested `CLAM2`, and stores `FitIp` so that the next run performs the Ip calibration sequence (an Arctan+ABG fit between 283 and 287 eV, then a G peak at `maxPeRef`, then `cked`) and shifts B2 by `-0.09 + (maxPeRef - fitted BE)`. That nested sequence runs under `screenLockCount`.
     - Finally calls `Gcheck`.
   - **`Histo_`**: `exp` → `ExportCmp`; `2d` → `Hist2Dbinning`. **`Bin2d_`**: switches to the Histo sheet and reruns `CLAM2` with `2d`.
   - **`Check_` / `Photo_`**: `exp` or `exr` in A1 → `ExportChk` (Eck sheet).
   - **`Exp_` / `Eck_`**: writes every two-column block to text files with `Convert2Txt` and ends. On `Exp_Fit_` sheets it first deletes columns B:C and any further columns (keeping X and the BG-subtracted intensity) unless C1 starts with `Mean` (Monte Carlo/bootstrap output), and renames B1 to `<name>n` unless it starts with `PE:`.
   - **`Cmp_`**: C10 `chem` redraws element and chemical-shift markers (`PlotElem`, `PlotChem`); `leg`, `auto`/`offset` as on Graph sheets; anything else exports to an `Exc_` sheet with `ExportCmp`.
   - **`PBPM_`, `Acc_`, `Valve_`, `Temp_`**: only set the data sheet name.
   - **`Fit_`** (including `Fit_BE...` sub-range sheets, whose source name is in CW1): checks that the Graph sheet exists and finds `para`. D1 commands: `ana` → `FitAnalysis` (under manual calculation); `monte[n]`/`strap[n]` → `ExportFit` + `MonteExport`; `error` → `FitError`; `debug`/`debuga`/`debugp`/`debugf`/`debugc` → `debugAll` (modes `debugFit`, `debugShift`, `debugPrev`, `debugPara`, `debugCopy`); `lmfit` → `ExportLmfit`; `exp...` → `ExportFit`. Anything else runs `FitCurve` with `strMode = "Do fit"` (or `"Do fit range"`).
   - **`Ana_`**: finds the `Parameters` column, runs `FitRatioAnalysis`, ends.
   - **`Calc_`, `Sim_`, `Norm_`, `Edge_`, `Extr_`, `Diff_`**: uses the sheet as the data sheet.
   - **Any other sheet** (raw data): if the workbook has no extension it asks for Save As (in batch mode it saves as `<name>.txt`). The sheet is renamed to the first 19 characters of the workbook name if A1 is `xE/eV`, otherwise to the first 19 characters of the sheet name. Default databases: `VG Avt`, `VG qnt`, `Tech DB`.
5. Activates the data sheet and saves the workbook as `<name>.xlsx` (`FileFormat:=xlOpenXMLWorkbook`) in the same folder, closing a stale copy with that name first. ScreenUpdating is switched off again afterwards because Windows Excel resets it on `SaveAs`.

**Example:** On `Graph_240105_1432_C1s` type `auto[280:281,295:296]` in A1 and press Ctrl+Q: offsets and multipliers of all spectra are recalculated. On `Fit_240105_1432_C1s` type `error` in D1 and press Ctrl+Q: an `Err_` sheet with parameter uncertainties is created.

**References:** —

**Things to know:**
- Sheet names are limited to 19 characters of the file name (31-character Excel limit minus prefixes such as `Graph_Norm_`); `PlotCLAM2` stops if a `Graph_Norm_` name exceeds 30 characters (file name longer than 16).
- If the `.xlsx` `SaveAs` fails, the run stops with `strErr = "errSaveAsFailed"` so the original file is not overwritten (v9.05 fix). On Mac it first retries once after `grantFileAccess`.
- Many branches end with a bare `End`, which stops all VBA immediately (no further cleanup).
- `GetNormalize` paths always exit here and force `strErr = "end"`; this stops `TargetDataAnalysis` from mistaking `extr` for the `Ext` command.
- std lacks: `xdi`, `noise`, `lcmb`, `geha`, `Histo_`/`Bin2d_`/`Graph_Extr_` sheets, `monte`/`strap`/`error`/`debugp`/`debugc`, the Mac `SaveAs` retry; `cali` there calls a 2-argument `GetCalibrate`; `Exp_` sheets are written as `.csv`.
- pub additionally lacks `cali`, `char`, `cked`/`ckedip`, `Check_`/`Photo_` export, `PBPM_`/`Acc_`/`Valve_`/`Temp_` and `iphoto_conv`; on Fit sheets only `ana`, `debug`, `debuga`, `debugf`, `lmfit` and `exp` are recognised.

### `TargetDataAnalysis`

**Signature:** `Sub TargetDataAnalysis()`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** `CLAM2`, after `SheetNameAnalysis` returns without an error. Works on the data sheet that `SheetNameAnalysis` activated.

**What it does:** Recognises the data format from header cells and runs the matching chain of loaders, plotters and the fit setup, or one of the special converters.

**How it works:** `strMode` = first 5 characters of A2. ScreenUpdating/EnableEvents are switched off again (not in `debug` mode). In each branch: `cmp >= 0` → `GetCompare`; C10 = `ana` → `FitCurve`; `chem` → `PlotChem`; `elem` → reset C10 to `De`/`In`, `ElemXPS` + `PlotElem`.
- **`CLAM2`** (BL3.2Ua CLAM2 DAQ XPS file): `FormatCLAM2` → `PlotCLAM2` → `ElemXPS` → `PlotElem` → `FitCurve`, stopping if `strErr` is set.
- **`Energ`** (grating scan at fixed gap, A1 empty): `EngBL` → `descriptHidden1` → `GetOut`; if F7 is empty it is treated as simple XAS (jumps to the Photo branch).
- **`Beam ` / `Scan `** (manual scans; `Scan ` = two picoammeters, data shifted by 1 column and 2 rows): `ManualScan`.
- **`M0 Po`**: `M0scan`.
- **`Photo` / `Quick`** (XAS): `PhotonFlux` if D7 is `Photon Flux`, otherwise `PhotoBL` → `ElemXPS` → `PlotElem` → `FitCurve`.
- **`H bin`** (PEEM export): `PEEMCheck` → `ElemXPS` → `PlotElem` → `GetOut`.
- **Other data:** H1 (first 3 characters) `Acq`/`Exp` or C2 `Ele...` → `ThermoAvg5BL` (Avantage); A2 `Num...` → `SESdatasetup` (Scienta SES). These are skipped when B1 is `phi`, `ang` or `multi` (set by `debugAll` for MultiPak CSV files), because `ThermoAvg5BL` may change the active sheet.
- Then, if A1 contains `E/eV` (manual import: `KE/eV`, `BE/eV`, `PE/eV`, `GE/eV`, `FE/eV`, `AE/eV`, `ME/eV`, `QE/eV`, `HE/eV`): apostrophes from Igor exports are removed. If C1 also contains `E/eV` (several X/Y pairs in one sheet), each pair is written to a text file by `Convert2Txt` and the run ends. Otherwise `KeBL`, then `EngBL` for `GE/eV`/`FE/eV`, or `PlotCLAM2` → `ElemXPS` → `PlotElem` → `FitCurve`.
- Otherwise a list of A1/B1/A3 triggers: sheet `CasaXPS` → `libCasa`; `VAMAS` → `VamasCasa`; `test`; `VAMAS` in A1–A5 → `LoadVAMAS`; `contour`, `integrate`, `intp`; B1 `ang`/`phi`/`multi` → `ExportPHIang`/`ExportPHI`/`MultipakE`; `Cycle` → `MultipakF`; A3 `File` → `MultipakSA`; `Curve` → `MultipakSF`; `Dataset` → `ExportKratos`; `transpose`; `hist`; `<<PMCA` → `mcaPlot`; `Sim` → `Simulation`; `Ext` → `ExtractionData`; `clean`; `pca`; `# Input` → `LoadPEG`; `Regions` → `ExportNCTC`; `Quantif` → `ExportNCTCsheets`. Finally `GetOut`.

**Example:** A sheet with `KE/eV` in A1, kinetic energies in A2:A..., counts in B2:B... and `PE: 650 eV` in B1: Ctrl+Q builds `Graph_`, asks for elements, and creates `Fit_`, without a photon-energy prompt.

**References:** —

**Things to know:**
- The checks in the "other data" list are independent `If` statements, so more than one converter can fire on a sheet.
- std lacks the `H bin` (PEEM) branch, the `FE/eV` photodiode route, and the `CasaXPS`/`VAMAS`(Casa)/`test`/`contour`/`integrate`/`intp`/`ang`/`Cycle`/`File`/`Curve`/`hist`/`Ext`/`clean`/`pca`/`# Input`/`Regions`/`Quantif` triggers; multi-pair sheets are written as `.csv`.
- pub has a much shorter dispatcher: manual `xE/eV` import (with `KeBL`; `GE/eV` → `EngBL`), CLAM2 DAQ and `Photo` files through the generic `FormatData` loader, and `LoadVAMAS`. No Avantage, SES, MultiPak, Kratos, manual-scan or beamline modes.

### `GetOut`

**Signature:** `Sub GetOut()`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** End of almost every pipeline path (53 call sites in adv): `TargetDataAnalysis`, `GetOutFit`, `GetCompare`, `PlotChem`, `ElemXPS` (on Cancel or errors), `FitAnalysis`, `FitRatioAnalysis`, the instrument converters, etc.

**What it does:** Finishes a run: activates the Graph (or Fit) sheet, shows fit or timing messages if enabled, saves the workbook as `.xlsx`, reports error codes, and restores Excel.

**How it works:**
1. `Delsheets` (removes old helper sheets `XPSFactors`, `AESFactors`, `PICFactors`, `ChemFactors` if present).
2. If CW8 of the active sheet is 0, activates `Fit_` (after `FitRatioAnalysis`) or `Graph_`; selects A1; `RestoreAppState`.
3. On a Fit sheet (and `TimeCheck` non-numeric, A1 not `EF`): if the convergence loop of `FitCurve` reached the iteration limit (CW17) it shows the remaining amplitude-ratio (`A0`) or BE-difference (`a1`) tolerance; after several iterations it shows the achieved tolerance; otherwise it warns if the mean intensity is below 1e-6 or above 1e29, or shows the Solver result text (`ShowResults`).
4. If `TimeCheck` is `yes`/`yes1`, shows the run time minus the time spent in dialogs (`skipTime`).
5. Saves as `wbpath\wb` (`.xlsx`); on Mac calls `grantFileAccess` first. On error: Mac → alerts on and `End`; Windows → shows the error and saves as `<name>_bk.xlsx`.
6. `strErr` empty → `"normal"`; an `err...` code is shown as "Error code: …" (not in `debug` mode). Clears `testMacro` and calls `RestoreAppState`.

**Example:** Set `TimeCheck = "yes"` in `CLAM2` to get "Progress time: 3.25." at the end of each run.

**References:** —

**Things to know:**
- With the default `TimeCheck = "0"` (numeric) no fit messages are shown.
- Clearing `testMacro` here is why `debugAll` must set it again for each file.
- v9.07: on Mac, a failed `SaveAs` no longer leaves `DisplayAlerts` off.
- std/pub: no `Delsheets`, no iteration-tolerance messages (only the intensity warnings/`ShowResults`), save path from `ActiveWorkbook.Path`; pub has no timing message.

### `Gcheck`

**Signature:** `Sub Gcheck()`  
**Tiers:** std · adv  
**Called by / how to trigger:** Called by `SheetNameAnalysis` when the active sheet is a `Graph_` sheet.

**What it does:** Reads the grating value in B1 of a Graph sheet and sets the grating index. It also detects whether the sheet came from CasaXPS or VG Avantage.

**How it works:** If B1 is not numeric, sets `strAna = "ana"`. Otherwise maps B1 = 600/1200/2400 lines/mm to `Gnum` = 1/2/3 and `g` = B1; any other number gives `Gnum = 0`, `g = B1`. If A1 starts with "Casa", sets `strCasa = "CasaXPS"`; if it starts with "VG", sets `strCasa = "VG Avt"`.

**Example:** B1 = 1200 gives `Gnum = 2`. B1 = "ana" gives `strAna = "ana"`, and `SheetNameAnalysis` then updates the Fit sheet.

**References:** —

**Things to know:** Not in pub. The final `Else` branch (`Gnum = 0`, `g = 0`) is unreachable because every case is already covered by `IsNumeric`.

### `Initial`

**Signature:** `Sub Initial()`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** `SheetNameAnalysis`, at the start of every Ctrl+Q (`CLAM2`) run.

**What it does:** Resets the run state, checks that Excel is set up correctly (decimal separator, Solver add-in), and removes leftovers from the previous run.

**How it works:**
- Increments `numRun` and records `iniTime` = `Timer`.
- Resets the string flags (`strAna`, `strErr`, `strBG0..3`, `strEdge`, `strscanNum`, …) and the numeric defaults: `pe` = 0, `wf` = 4 eV, `char` = 0, `off` = 0, `multi` = 1, `cmp` = −1, `cae` = 0, `varNoise` = `varSG` = 0. `strl()` is redimensioned to 0..3.
- Deletes all chart sheets of the active workbook. If that raises error 91 (no workbook open), it calls `debugAll` (batch mode from an empty Excel window) and ends.
- Windows Excel < 2013 (version < 15): if a .txt/.csv is open in a second Excel instance, it calls `ExcelRenew`; on a sheet named `renew` it switches to `debug_renew` mode.
- Windows: if the decimal separator is `,`, it switches Excel to `.` and `,` (`UseSystemSeparators = False`). If the system format still produces commas, it shows a message with instructions (`control intl.cpl`) and ends.
- Checks that `solver.xlam` is listed and installed among the add-ins; otherwise it shows a message and ends.
- Calls `Delsheets` (adv only).

**Example:** —

**References:** —

**Things to know:**
- pub does not reset `iniTime`, `skipTime`, `strEdge`, `strscanNum` or `strscanNumR`.
- std/pub do not reset `strChm`, `varNoise`, `varSG` or `numRun`, and do not call `Delsheets`.
- The Solver check ends the macro if Solver is listed but not ticked.
- The decimal-separator fix applies only on Windows (`backSlash <> "/"`).

---

---

## Data loading & import

### `FormatCLAM2`

**Signature:** `Sub FormatCLAM2()`  
**Tiers:** std · adv  
**Called by / how to trigger:** `TargetDataAnalysis` for a data sheet whose A2 starts with `CLAM2` (text file from the BL3.2Ua CLAM2 LabVIEW DAQ, version 5).

**What it does:** Parses the CLAM2 file header (photon energy, KE range and step, pass energy, grating, number of scans), locates the data block, and builds the per-scan Check sheet when several scans were recorded.

**How it works:**
1. On a new file (`graphexist = 0`): photon energy from A8 characters 20 … end-2 (stops if > 1500 eV); `wf = 4`, `char = 0`, `off = 0`, `multi = 1`. If the system decimal symbol is a comma, `.` is replaced by `,` before conversion.
2. `startEk`/`endEk` from A10 (`... start-end eV`), `stepEk` from A11, scan count from A15, pass energy `cae` from A9 (after `=`), grating `g` from A12. The run stops with `errIll-formed` if `startEk` does not match A22. Start and end are swapped if reversed.
3. $N = (E_\mathrm{end} - E_\mathrm{start})/\Delta E + 1$. If A15 is not numeric, scans are counted by stepping through blocks of $3+N$ rows from row 20. Incomplete last scans are dropped; if only one incomplete scan exists, the end energy is taken from the last filled cell (`errNegEndEk` if nothing).
4. Data block of the last scan starts at row $22 + (n_\mathrm{scan}-1)(4 + (E_\mathrm{end}-E_\mathrm{start})/\Delta E)$. X = column A (KE). Y = column G (counts/Ip) with `sca = 1e-12` if column D (Ip) > 1e-12 A, otherwise column F (counts) with `sca = 1`.
5. If `Len(NoCheck) > 2` (i.e. `"OFF"` or `"Obb"`, not `"ON"`) and the mode is CLAM2: `numMajorUnitsCheck`, `ScanRangeCheck` (scan selection in B8), `ScanCheck` (Check sheet and averaged spectrum); with `NoCheck = "Obb"` also `ObbCheck` (Time/fluence sheet).

**Example:** A CLAM2 file with header line `Excitation energy : 650.0 eV` in A8 gives `pe = 650`; `Kinetic energy range : 100-640 eV` in A10 gives 100 and 640.

**References:** —

**Things to know:**
- The header is parsed by fixed character positions; a changed DAQ header layout gives `errIll-formed`.
- The decimal-comma handling relies on `Mid$(1/2, 2, 1)` returning the separator.
- std reads the photon energy from character 19 without the comma conversion or the 1500 eV stop, always uses column G, and multiplies `scanNum * numData` as Integer (overflow possible for > 32767 points).

### `FormatData`

**Signature:** `Sub FormatData()`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** pub: `TargetDataAnalysis` for CLAM2 DAQ files (A2 starts with `CLAM2`) and XAS files (A2 starts with `Photo`). adv/std: not called (the call in `TargetDataAnalysis` is commented out); kept as a template for writing a loader for a new format.

**What it does:** A simple, position-based loader: finds the energy and intensity columns, counts repeated scans, and selects the last scan as the data to plot.

**How it works:**
1. `CLAM2` mode becomes `KE/eV` with `peX` from A8 characters 19 … end-2 (rounded with `CInt`); `Photo` mode becomes `PE/eV`.
2. For a new `KE/eV` file: asks for the photon energy if it is 0 (default 600 eV; Cancel or ≤ 0 switches to `AE/eV`), sets WF 4, Char 0, offset 0, multiplier 1, `cae = 100`, `g = 1200`.
3. Layout: `KE/eV` – X in column A, Y in column G, data from row 22; `PE/eV` – X in A, Y in G if G7 is `If/Ip` (TFY) else E (TEY), from row 12. Scan blocks are separated by 3 rows (`msgap`).
4. Counts scans by checking whether the last row of each block is filled, then points `dataKeData`/`dataIntData` at the last complete block; $\Delta E$ from the first two rows, $N = \mathrm{CInt}((E_\mathrm{end}-E_\mathrm{start})/\Delta E + 1)$; `scanNum = 1`.

**Example:** Adapt `eneCol`, `speCol`, `iniRow` and `msgap` to a new text format, then replace `Call FormatCLAM2` by `Call FormatData` in `TargetDataAnalysis`.

**References:** —

**Things to know:**
- Only the last scan is used; scans are not averaged (use `FormatCLAM2` + `ScanCheck` for averaging).
- If the first block is incomplete, `cnt = 0` and `iniRow` is moved before the data (negative block index).
- pub version: sets `off = 0` and `multi = 1e-12` for CLAM2 files (intensity per Ip in A scaled to pA), does not time the input box, and does not reset `scanNum` to 1. std differs only in not resetting `scanNum`/`numscancheck`.

### `KeBL`

**Signature:** `Sub KeBL()`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** `TargetDataAnalysis` for manually imported data with A1 = `KE/eV`, `BE/eV`, `PE/eV`, `GE/eV`, `FE/eV`, `AE/eV`, `ME/eV`, `QE/eV`, `HE/eV` (X in column A, Y in B, optional Ie/Ip in C, data from row 2).

**What it does:** Sets the photon energy and default parameters for a new manual import, finds the data rows, and sorts the data into the order the Graph sheet expects.

**How it works:**
1. New file: B1 = `AlKa` → 1486.6 eV, `MgKa` → 1253.6 eV; `PE: 650 eV` in B1 → 650; otherwise asks "Input a photon energy" (default 650; Cancel or ≤ 0 switches to `AE/eV` Auger mode). In batch mode the first file's value (`peX`) is reused. WF = 4 (1 for `QE/eV`), Char 0, pass energy 100, offset 0.
2. N = used rows − 1, trimmed from the bottom until both X and Y are numeric. Stops (Immediate-window note, `GetOut`) if N ≤ 1 or A2 is not numeric.
3. `BE/eV` data are sorted descending, all other `xE/eV` data ascending (columns A:C in place); `startEk`, `endEk`, `stepEk` from the data.

**Example:** Paste BE and counts from another program under `BE/eV` / `Intensity`, put `AlKa` in B1, press Ctrl+Q: no prompt, Graph and Fit sheets are created.

**References:** —

**Things to know:** In a `debug` batch, KeBL keeps the first file's photon energy for all files (known issue, not changed). v9.06: the "too few rows" case no longer shows a blocking MsgBox. std/pub: sorting copies the data to a `Sort_` sheet and renames headers `.../sort`; the prompt result is used without a numeric check.

---

## Instrument file import

### `ThermoAvg5BL`

**Signature:** `Sub ThermoAvg5BL()`  
**Tiers:** std · adv  
**Called by / how to trigger:** `TargetDataAnalysis` ("other data" path) on a Thermo Avantage export: H1 starts with `Acq` or `Exp`, or C2 starts with `Ele`, unless B1 is `phi`/`ang`/`multi`. `debugAll` activates the correct sheet first for `.xls` batches.

**What it does:** Converts Thermo Avantage (Alpha110) exports into two-column `BE/eV` (or `KE/eV`) data that EX3ms can analyse. It handles a single delimited-text export or every spectrum sheet of an Avantage Excel report. Multi-channel (channeltron detector) sheets are split into one workbook per detector.

**How it works:**
- **C2 = `Ele…` (delimited text export):** saves the workbook as .xlsx. Counts points as CountA(A:A) − 4, takes x from A12… and y from C12…, and BE or KE from the first letter of A10. Writes them into a new sheet `XPS`, deletes the original sheet and renames `XPS` to the workbook name without its last 5 characters.
- **Excel report:** first counts the sheets with H1 = `Acq…`/`Exp…` that `ThermoAvgDetectorRow` marks as multi-channel. Then, for each sheet with H1 = `Acq…`/`Exp…`:
  - removes a trailing " A"/" B"/" C" from the sheet name if that causes no clash;
  - saves the workbook once as .xlsx;
  - **single channel** (normal XPS data, e.g. `Cr_4min_400E.xls`): reads x from A17 and y from C17, with BE/KE from A15; writes a temporary `XPS` sheet with B1 = `<workbook>_<sheet>`, exports it to text with `Convert2Txt`, and deletes it;
  - **multi-channel** (a "Detector Number (D#)" row above the energy label, one count column per detector): `ThermoAvgDetectorPrefix` gives the name stem once per workbook, and `ThermoAvgSplitDetectors` saves each detector with non-zero counts as `<name>_ch<N>.xlsx`. If the workbook holds more than one multi-channel sheet, the stem becomes `<name>_<sheet>`.
- Saves the workbook, re-activates the starting sheet, and in interactive runs lists the detector files saved and the detectors skipped in a message.

**Example:** Open `Si2p.xls` exported from Avantage and press Ctrl+Q. One `.txt` per region (e.g. `Si2p_Survey.txt`) is written next to the workbook. Open `G2_PE650_15k_CAE050.xlsx` (detectors 1–9) and press Ctrl+Q: `G2_PE650_15k_CA_ch2.xlsx` … `_ch8.xlsx` are saved; open one and press Ctrl+Q to analyse that detector.

**References:** —

**Things to know:**
- The sheet-name derivation assumes a 5-character extension such as `.xlsx`. The Sub adds, renames and deletes sheets and can leave a different sheet active. This is why `TargetDataAnalysis` skips it when B1 holds a MultiPak flag (see the comment at that dispatch).
- Unused detectors (all zeros, e.g. 1 and 9) are skipped. In debug/batch runs the default name is used and no message is shown.
- 9.11: multi-channel sheets are detected and split. Through 9.10 such a sheet went through the single-channel path, which read only the first detector column, one row off.
- std only strips a trailing " A".

---

### `iphoto_conv`

**Signature:** `Sub iphoto_conv()`  
**Tiers:** std · adv  
**Called by / how to trigger:** `SheetNameAnalysis`, automatically on Ctrl+Q when A1 starts with `[Info` (Scienta SES-style text export).

**What it does:** Rearranges the region header lines of an "iphoto"-variant SES text file into the order that `SESdatasetup` expects.

**How it works:**
- Region count from A2 (`Number of Regions=`, characters 19–22).
- For each region it reads the point count (line 8) and the "Dimension 3" sequence count (line 14), which adds a 3-line offset.
- If line 15 of the region does not start with `Instr`, lines 35–36 are moved up to 15–16 and lines 15–34 move down by two.
- The region stride is $g + imax + 47 + q\cdot iRow + 2(iRow-1)$ rows.
- If no region was already converted, it saves a copy as text.

**Example:** —

**References:** —

**Things to know:**
- The local `Dim sh` hides the global sheet-name variable, so the copy is saved as `<folder>\b.txt` rather than `<sheet>b.txt`.
- The error label sits inline, so a normal run passes through `Resume Next` (which works only because the error trap is still active).
- It runs on every Ctrl+Q while A1 starts with `[Info`.

---

### `SESdatasetup`

**Signature:** `Sub SESdatasetup()`  
**Tiers:** std · adv  
**Called by / how to trigger:** `TargetDataAnalysis` ("other data"), when A2 starts with `Num`, on a Scienta SES (R4000) text export opened in Excel. It needs A1 = `[Info]` exactly; otherwise it ends.

**What it does:** Converts each region of an SES text file into a two-column angle-integrated spectrum (`KE/eV`, EDC) and an energy × angle matrix sheet, and saves each region as its own workbook.

**How it works:**
- Marks A1 as `[Info ]` and saves, so the conversion is not repeated.
- Shows a "Processing" sheet.
- For each region it reads the number of energy points q (line 8), angles (line 11), region name (line 6, characters 13–22), the angle list (line 12) and the Dimension-3 sequence count.
- Data lines start at line 51 + offsets and are split on double spaces. The first value is KE; the remaining values are summed into the EDC (over angles and sequences) and kept in the matrix.
- Sheets `<data>_<region>` (KE/eV, EDC) and `<data>_<region>_mat` are written. Every region except the last is saved with `SaveCopyAs <data>_<region>.xlsx`; the last region is saved with `SaveAs`.
- The status bar shows progress (v9.07: block read per sequence; status bar updated only when its text changes).

**Example:** Open `Au_VB.txt` from SES and press Ctrl+Q. After the message "Data conversion is completed", `Au_VB_Region1.xlsx`, `Au_VB_Region2.xlsx`, … appear. Run Ctrl+Q on the KE/eV sheet to analyse.

**References:** —

**Things to know:**
- It ends with `End`, so analysis does not continue automatically.
- Very large R4000 files are slow; the old notes recommend Igor Pro for those.
- It uses the globals `pe`, `wf`, `cae` and `gamma` as scratch variables.
- Single spaces inside a data line would give empty fields and a `CSng` error.

---

### `ExportPHIang`

**Signature:** `Sub ExportPHIang() ' Multipak exported ARXPS depth profile to be formatted to evalute thickness`  
**Tiers:** adv  
**Called by / how to trigger:** "Other data" dispatch when B1 starts with `ang` (type `ang` in B1 of a MultiPak ARXPS/angle-profile CSV and press Ctrl+Q).

**What it does:** Collects the stacked angle (or cycle) blocks of a MultiPak angle-resolved export side by side into one table, for thickness evaluation.

**How it works:**
- Counts the blocks stacked in column A, by date stamps or (as a fallback) repeats of A1's text; at least one block is assumed.
- Each block starts at row 5 (then advances by its length + 5). The block title (2 rows above) and its column-B values go into one column of an array.
- The array is written from D4 to the right. `strErr = "end"`, and B1 is cleared.

**Example:** Type `ang` in B1 and press Ctrl+Q. Columns D, E, … get one profile per angle, headed by the angle label.

**References:** —

**Things to know:** `ReDim Preserve C1(numDataT+1, q)` changes the first dimension, which VBA does not allow once the array exists. Files whose blocks have different lengths can therefore fail. The "at least one block" guard was added so that single-block files do not silently produce nothing.

---

### `ExportPHI`

**Signature:** `Sub ExportPHI() ' Multipak exported spectra to be exported as separated text files`  
**Tiers:** std · adv  
**Called by / how to trigger:** "Other data" dispatch when B1 starts with `phi`. Type `phi` in B1 of a MultiPak-exported ASCII CSV and press Ctrl+Q; `debugAll` sets B1 automatically for CSV batches.

**What it does:** Writes one tab-separated `.txt` file per region (and per depth step or cycle) from a MultiPak CSV export. Each file has the header `BE/eV<TAB>AlKa` and can then be opened and analysed with EX3ms.

**How it works:**
- `offsetphi` = 0 if A2 holds a single space (otherwise 1) shifts the header rows.
- The number of regions comes from the last used column of row 3 − offsetphi; columns per region come from row 4 − offsetphi.
- Stacked blocks are counted by date stamps or A1 repeats (at least 1). A numeric A1 means a depth-profile CSV.
- For each region n, block q and sub-column p, the label is `<sheet>_<region name>` (with `_d<depth>` for depth columns, and a number appended if the name repeats). The label goes through `SanitizeFileLabel` and is written to `<workbook folder>/<label>.txt` from a single block read.
- On Mac, a failed `Open` is retried once after `grantFileAccess`. Any other failure is logged with `Debug.Print` and skipped.
- At the end B1 = `multi`, so `MultipakE` runs next in the same dispatch.

**Example:** Open `sample.csv` from MultiPak, type `phi` in B1 and press Ctrl+Q. Files `sample_C1s.txt`, `sample_O1s.txt`, … appear in the folder, and a BE chart follows.

**References:** —

**Things to know:**
- Every file is labelled `AlKa`, whatever the source.
- v9.07 changes: a fresh `FreeFile` per file (the old counter ran past 511), and the error handler uses `Resume`.
- v9.06 removed `Debug.Print` output that stalled batches.
- std reads the region counts from fixed rows 2/3 (no `offsetphi`).
- The `transpose` command can be used first if MultiPak saved the data in row orientation.

---

### `MultipakE`

**Signature:** `Sub MultipakE() ' Multipak exported csv spectra with sample names in second row to plot BE graph`  
**Tiers:** std · adv  
**Called by / how to trigger:** "Other data" dispatch when B1 starts with `multi`, set by `ExportPHI` or typed by the user.

**What it does:** Draws one BE chart (reversed axis, CPS) of all regions or blocks in a MultiPak CSV sheet.

**How it works:** Deletes existing charts, then uses the same offset, region and block detection as `ExportPHI`. The first region is plotted as a new scatter chart. Each further region or block becomes a series named after its title cell; only the first scan of each depth profile is plotted. Sets `strErr = "end"` and B1 = `Analyzed`.

**Example:** After `phi` finishes, the chart appears at the top right of the data sheet.

**References:** —

**Things to know:**
- It deletes charts from the global `sheetAna` before re-assigning it. If `multi` is typed by hand with no earlier `ExportPHI`, `sheetAna` can be `Nothing` (error 91).
- The chart-delete loop runs forward by index, so with more than one chart it can run past the shrinking collection.
- std uses fixed rows 2/3 for the region counts.

---

### `MultipakF`

**Signature:** `Sub MultipakF()     ' Multipak exported fit csv data to plot all curves`  
**Tiers:** adv  
**Called by / how to trigger:** "Other data" dispatch when A1 starts with `Cycle` (MultiPak curve-fit CSV export).

**What it does:** Plots the measured data, envelope, background and every fitted component from a MultiPak fit export on one BE chart.

**How it works:** Takes the block from the last filled row of column A to the last filled column of row 2, and plots it by rows. Series names come from column A. Row 3 = data (open circles), row 4 = blue, row 5 = green, row 6 = red dotted, the rest = thin lines. BE axis reversed, y = CPS. `strErr = "end"`.

**Example:** Open the fit CSV (A1 = "Cycle 0…") and press Ctrl+Q.

**References:** —

**Things to know:** The forward chart-delete loop can fail when more than one chart exists (see `MultipakE`).

---

### `MultipakSA`

**Signature:** `Sub MultipakSA()     ' Multipak exported text summary for atomic concentration`  
**Tiers:** adv  
**Called by / how to trigger:** "Other data" dispatch when characters 6–9 of A3 are `File` (MultiPak atomic-concentration summary, spectrum format, space-delimited).

**What it does:** Splits the atomic-concentration table into columns and draws a 100 % stacked column chart of the composition of each sample.

**How it works:**
- Finds the `Atomic…` row n. The number of files is (n − 6)/4, since each file header has 4 lines. The sample name is the second-to-last `.`-separated part of each file name.
- Rows below n+2 are split with the delimiter from `InspectDelimiter`; runs of spaces are collapsed first, or a tab delimiter means the data are already in columns.
- The sample names are written next to the table, and an `xlColumnStacked100` chart is built: one series per element, samples as categories.

**Example:** Open the summary .txt, press Ctrl+Q, and read the stacked bars of C/O/N at.% for each sample.

**References:** —

**Things to know:** It depends on the exact MultiPak layout (4 header lines per file, an `Atomic` keyword). It has the same forward chart-delete loop as `MultipakE`.

---

### `MultipakSF`

**Signature:** `Sub MultipakSF()     ' Multipak exported text summary for fit`  
**Tiers:** adv  
**Called by / how to trigger:** "Other data" dispatch when the trimmed A1 starts with `Curve` (MultiPak curve-fit summary: file info, table header, by column, comma-delimited).

**What it does:** Splits a MultiPak fit summary into columns and re-tabulates it as one block per spectrum: bands across, fit parameters down.

**How it works:**
- Finds the `Spec…` header row n and splits each row with `InspectDelimiter`.
- The number of bands q is the count of `Pos` headers. Parameters per band = (columns − 2)/q; spectra = rows − 2.
- From row k+5 (k = last row) it writes, for each spectrum, a block of `paraNum`+2 rows: spectrum index and band names, then one row per parameter with its values for each band.

**Example:** Open the fit summary and press Ctrl+Q. Below the table, a block like "1 | C-C | C-O | C=O" with rows Pos, FWHM, Area, … appears for each spectrum.

**References:** —

**Things to know:** `paraNum` uses `CInt`, so a header that is not an exact multiple of the band count is rounded. It has the same forward chart-delete loop issue.

---

### `ExportNCTCsheets`

**Signature:** `Sub ExportNCTCsheets()`  
**Tiers:** adv  
**Called by / how to trigger:** "Other data" dispatch when A1 starts with `Quantif`, and `debugAll` mode 6 (NCTC batch).

**What it does:** Runs `ExportNCTC` on every sheet of a NECTEC (NCTC) XPS export workbook that holds spectrum data.

**How it works:** Loops over all sheets and calls `ExportNCTC` where A1 = `Regions`, A2 = `Binding energy (eV)` or A2 = `Creation`.

**Example:** Open the NCTC `.xlsx` (first sheet A1 = "Quantification…") and press Ctrl+Q. One `.txt` file is written per region sheet.

**References:** —

**Things to know:** It activates each sheet in turn, so a different sheet is active at the end.

---

### `ExportNCTC`

**Signature:** `Sub ExportNCTC()`  
**Tiers:** adv  
**Called by / how to trigger:** "Other data" dispatch when A1 starts with `Regions`, and `ExportNCTCsheets`.

**What it does:** Exports the BE/intensity columns of one NCTC region sheet as a two-column `BE/eV`/`AlKa` text file.

**How it works:**
- Finds the column pair "Binding energy (eV)" / "Spectrum" in row 2 (columns 1–20); exits if there is none.
- If row 1 contains "wide acquisition settings", the name is `<first 9 characters of the workbook name>_wide`; otherwise `<first 9 characters>_<sheet name cleaned by CleanSheetName>`.
- Copies the data from row 3 into a temporary sheet `temp` with the headers `BE/eV`/`AlKa`, calls `Convert2Txt("", "txt")`, and deletes `temp`.

**Example:** —

**References:** —

**Things to know:** The workbook-name trim assumes a 5-character extension (`.xlsx`). Only 9 characters of the workbook name are kept, so different files can produce the same output name.

---

### `ExportKratos`

**Signature:** `Sub ExportKratos()`  
**Tiers:** std · adv  
**Called by / how to trigger:** "Other data" dispatch when A1 starts with `Dataset` (Kratos ASCII export opened in Excel).

**What it does:** Copies the BE/intensity columns of a Kratos export into a new two-column sheet with the headers `BE/eV`/`AlKa`.

**How it works:** The number of points is the non-empty count of column A − 4. Data are copied from B5:C(n+4). The new sheet is named `<folder name>_<sheet name without spaces>`; `wb` is set to that name and `strErr = "end"`.

**Example:** Open the Kratos `.txt` (A1 = "Dataset…") and press Ctrl+Q, then run Ctrl+Q on the new sheet.

**References:** —

**Things to know:** A folder name with characters that sheet names do not allow (or a combined name over 31 characters) makes `Worksheets.Add().Name` fail; the code comment mentions this for NCTC data. No file is written.

---

### `VamasCasa`

**Signature:** `Sub VamasCasa()`  
**Tiers:** adv  
**Called by / how to trigger:** "Other data" dispatch when A1 is exactly `VAMAS` (test path for CasaXPS VAMAS files).

**What it does:** Test routine that turns a fixed block of a CasaXPS VAMAS file into two columns.

**How it works:** Reads A97:A3243 and writes alternate lines as x/y pairs (pairs of consecutive lines) into a new sheet `CasaXPStest` from A2.

**Example:** —

**References:** ISO 14976 (VAMAS format).

**Things to know:** The row range is fixed, so it only works for one file layout. The same dispatch then also calls `LoadVAMAS`, because A1 starts with `VAMAS`; `LoadVAMAS` is the real importer.

---

### `mcaPlot`

**Signature:** `Sub mcaPlot()       ' SDD software output from Amptek DppMCA`  
**Tiers:** std · adv  
**Called by / how to trigger:** "Other data" dispatch when A1 starts with `<<PMCA` (Amptek DppMCA `.mca` file opened in Excel).

**What it does:** Converts an SDD multichannel spectrum into photon energy against counts, plots it, and writes a tab-separated `.txt`.

**How it works:**
- Locates the `<<CALIBRATION>>`, `<<ROI>>`, `<<DATA>>` and `<<END>>` sections. The channel count comes from the `MCA Channels` / `MCAC=` line.
- Linear calibration from the first two calibration points: $E = a\,k + b$, with $a = \Delta E/\Delta ch$ and $b = E_1 - a\,ch_1$. A single point is paired with (0, 0). keV is converted to eV.
- Counts are zeroed below `DwLimEV` = 150 eV, and the output stops at `UpLimEV` = 2000 eV.
- The data sheet is renamed `m<name>`. A new sheet `<name>` gets `PE/eV` and counts, and `<name>.txt` is written in the workbook folder.

**Example:** Open `Fe55.mca` and press Ctrl+Q. The new sheet and `Fe55.txt` (PE/eV, counts up to 2000 eV) appear; run Ctrl+Q on that sheet for element markers.

**References:** —

**Things to know:**
- Channels are numbered from 1 in the energy formula (k = 1…), while MCA calibrations are usually defined for channels from 0, so a one-channel offset is possible.
- The energy limits are fixed in the code.
- Without a calibration section, the slope is 1 and the offset 0, so energy equals the channel number.
- v9.07 uses a block read for the export.

### `VAMAS_CleanLabel`

**Signature:** `Function VAMAS_CleanLabel(ByVal s As String) As String`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** `LoadVAMAS`, for the species and transition fields of each block, and `XY_SafeLabel`.

**What it does:** Removes invisible control characters from a VAMAS label so that sheet names and exported `.txt` file names are clean.

**How it works:** It keeps only characters with code ≥ 32, removes `?` (63) and DEL (127), then applies `Trim$`. Background, from the code comment: PHI MultiPak pads the species/transition fields with control characters. Excel accepts these in sheet names, but in Finder or Terminal the file name shows as `PVDF_C?1s?.txt`.

**Example:** `VAMAS_CleanLabel("C" & Chr(1))` returns `"C"`. `VAMAS_CleanLabel(" 1s" & Chr(0))` returns `"1s"`.

**References:** —

**Things to know:** Non-ASCII letters (code ≥ 128) are kept. Identical in all tiers.

### `VMS_Num`

**Signature:** `Function VMS_Num(ByVal v As Variant) As Double`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** `LoadVAMAS`, for every numeric VAMAS field (added in v9.08).

**What it does:** Converts one VAMAS line, as Excel stored it in a cell, to a number.

**How it works:** If Excel already sees the value as numeric (`IsNumeric`), it uses `CDbl`, which is locale-safe for values Excel has already converted. Otherwise it uses `Val(CStr(v))`, which always takes `.` as the decimal separator and stops at the first non-numeric character.

**Example:** `VMS_Num("1486.6")` returns 1486.6. `VMS_Num("12 ")` returns 12. `VMS_Num("abc")` returns 0.

**References:** —

**Things to know:** Text that is not a number returns 0 silently.

### `VMS_IsIn`

**Signature:** `Function VMS_IsIn(ByVal s As String, ByVal list As String) As Boolean`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** `LoadVAMAS`, to test the experiment mode and technique keywords.

**What it does:** Returns True if the trimmed `s` is exactly one of the `|`-separated items in `list`.

**How it works:** `InStr` of `"|" & Trim$(s) & "|"` in `"|" & list & "|"`, with binary (case-sensitive) comparison.

**Example:** `VMS_IsIn("MAPDP", "MAP|MAPDP")` returns True. `VMS_IsIn("map", "MAP|MAPDP")` returns False.

**References:** —

**Things to know:** The test is case-sensitive, matching the upper-case keywords the VAMAS standard uses.

### `LoadVAMAS`

**Signature:** `Sub LoadVAMAS()`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:**
- **Interactive:** open a `.vms`/`.iso` VAMAS text file in Excel (one field per row in column A) and run the macro. `TargetDataAnalysis` calls `LoadVAMAS` when any of A1:A5 begins with `VAMAS`.
- **From the importers:** `ImportSPE_OneFile` and `SPE_WriteOneRegion` produce VAMAS text and reach `LoadVAMAS` through `CLAM2`. `XY_*` (`.xy` import) and `VMS_ImportSplit` (debugAll batch) do the same.

**What it does:** Reads every data block of a VAMAS (ISO 14976) file. It writes each block to its own two-column sheet (energy, intensity), ready for the normal analysis. When the file has more than one block, it also saves each block as a tab-separated `.txt` file next to the workbook.

**How it works:** (rewritten in v9.08 to walk the format field by field as the standard defines it)
1. **Clean lines.** Every string line has CR, LF and tabs removed, which fixes CR+LF files read on Mac.
2. **File header.**
   - Finds the `VAMAS` line within the first 5 rows, so leading blank lines are skipped.
   - Skips the 5 fixed header lines, then n comment lines.
   - Reads the experiment mode and scan mode. Only `REGULAR` is accepted.
   - Reads the number of regions for MAP, MAPDP, NORM and SDP, and skips 3 lines for MAP modes.
   - Skips the experimental-variable labels and units ($2 n_\text{expvar}$ lines). A parameter inclusion list is rejected.
   - Skips the manually entered items and the future-upgrade experiment entries, then reads the number of future-upgrade block entries and the number of blocks.
3. **First pass over the blocks.** For each block it skips the identifiers, date and time, and comments, and reads the technique. Depending on mode and technique it skips the optional fields: x/y position, experimental variable values, sputter-source fields, map fields, field of view and `AES diff`. It records:
   - source energy $h\nu$;
   - label = species + transition (cleaned by `VAMAS_CleanLabel`);
   - abscissa label, start $x_0$ and increment $\Delta x$;
   - number of corresponding variables $n_\text{corr}$;
   - number of ordinates $N_\text{ord}$, so points = $N_\text{ord}/n_\text{corr}$;
   - first data row.

   A block that runs past the end of the file raises an error.
4. **Region count.**
   - Uses the declared count if it is valid and divides the number of blocks.
   - If one region is declared but blocks 1 and 2 have different labels (Kratos AXIS Supra), each block is treated as its own region.
5. **Second pass, one sheet per block.**
   - Sheet name:
     - `<base>_<label>` when every block is its own region;
     - `<base>_<label><cycle>` when regions repeat;
     - `<base>` for a single block.

     The name is cut to 31 characters, and a consecutive repeated label gets the region index appended. The source sheet is renamed `Vamas_<base>`.
   - Energy column:
     $$x_i = x_0 + i\,\Delta x,\quad i=0\ldots N-1,\ \text{rounded to 3 decimals}$$
     For an XPS block on a kinetic-energy axis with a valid $h\nu$, it is converted to binding energy:
     $$\text{BE} = h\nu - \text{KE}$$
     No work function is subtracted (checked against AXIS Supra files, whose KE is already referenced to the Fermi level). UPS and AES blocks stay on KE.
   - Intensity column: only the first corresponding variable of each point is used. For example, AXIS Supra Transmission values are dropped.
   - Row 1 holds `BE/eV`, `KE/eV` or `PE/eV`, and `PE: <hν> eV`.
   - If there is more than one block, writes `<workbook folder>/<sheet>.txt` with tab-separated values.
6. **Errors.** A format error jumps to `VamasFormatErr`, which prints to the Immediate window and sets `strErr = "errVAMAS: <reason>"`. `GetOut` shows this as "Error code"; in `debugAll` it is only logged.

**Example:** Open `PVDF.vms`, a PHI file with Survey, C 1s and F 1s, and run the macro. The sheet becomes `Vamas_PVDF`, and one new sheet per block appears, named `PVDF_<species><transition>` (e.g. `PVDF_C1s`, `PVDF_F1s`), together with a matching `.txt` file for each in the workbook's folder.

**References:** ISO 14976:1998, Surface chemical analysis — Data transfer format; W.A. Dench, L.B. Hazell, M.P. Seah, "VAMAS surface chemical analysis standard data transfer format with skeleton decoding programs", Surf. Interface Anal. 13, 63–122 (1988), https://doi.org/10.1002/sia.740130202

**Things to know:**
- **Not supported:** scan modes other than `REGULAR` (`IRREGULAR`, `MAPPING`), and parameter inclusion/exclusion lists.
- **Intensities are written as stored** (for example counts or c/s). They are not divided by dwell time or number of scans; the legacy `LoadVAMAS2` did divide.
- **No `.txt` for single-block files.** A single-block file writes no `.txt`, only the sheet.
- **Existing sheets are replaced.** Sheets with the same name are deleted without asking.
- **v9.08 changes:** field-by-field parsing (Kratos AXIS Supra support), skipping of leading blank lines, CR/LF clean-up on Mac, the XPS KE→BE conversion, and numeric conversion via `VMS_Num`. PHI MultiPak output was checked to be unchanged.
- **Tiers:** the pub, std and adv copies are identical apart from identifier letter case.

### `SPE_ParseFile`

**Signature:** `Sub SPE_ParseFile(ByVal path As String, ByRef info As T_SPEInfo)`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** `SPE_ImportSplit` (debugAll batch) only.

**What it does:** Parses a PHI MultiPak `.spe` file: the ASCII header, the region list and the binary layout. Results go into a `T_SPEInfo` record.

**How it works:**
1. Reads all bytes, finds `EOFH` and converts the header to lines. `tailStart` = first byte after `EOFH` and any CR/LF.
2. Takes `noReg` from the last `NoSpectralReg:` line, then reads `noReg` `SpectralRegDef:` lines. Each line has the fields `idx flag Name AtomicNum Npts Step Start Stop Start2 Stop2 Sensitivity PassEnergy Mode`, and the parser uses token indices 2, 3, 4, 5, 6, 10 and 11.
3. Binary layout:

   | `Platform` | Data format | Region header | Gap between regions |
   |---|---|---|---|
   | `PC` | float32 LE | $16 + 96\,n_\text{reg}$ bytes | none |
   | other (UNIX) | float64 BE | $104\,n_\text{reg}$ bytes | 4-byte trailer |

4. Metadata, with defaults:
   - X-ray source (default "Al 1486.6 mono"); $h\nu$ is its first number;
   - power, beam diameter and source–analyser angle;
   - analyser work function (default 4.0 eV) and analyser mode (default FAT);
   - instrument, operator and `IntensityCalCoeff` (default "50 0.371");
   - `PlatenDesc` (the first value is reused as the second);
   - `AcqFileDate` or `FileDate`, split into year, month and day.

**Example:** `Dim info As T_SPEInfo: SPE_ParseFile p, info` gives `info.noReg = 3` and `info.peVal = 1486.6`.

**References:** —

**Things to know:**
- **Errors:** raises `vbObjectError+20…23` for no EOFH, no `NoSpectralReg`, zero regions, or too few `SpectralRegDef` lines.
- **Separate copy of the parsing.** The same parsing is duplicated inline in `ImportSPE_OneFile`, which does not call this routine. A fix in one place must be made in the other.
- **Reverse-engineered layout.** The `.spe` binary layout was worked out by the author from 6 sample files (CHANGELOG v9.05).

### `ImportSPE`

**Signature:** `Sub ImportSPE()`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** Run `ImportSPE` from the Excel Macros menu (Developer → Macros). No other code calls it.

**What it does:** Asks for one or more PHI MultiPak `.spe` files. It converts each into VAMAS text on a new sheet in the current workbook and runs the normal analysis (`CLAM2` → `LoadVAMAS`).

**How it works:**
1. Sets `backSlash` if it is still empty.
2. Shows a file dialog: `Select_File_Or_Files_Mac("spe")` on Mac, or `GetOpenFilename` filtered to `*.spe` on Windows. A single selected file is wrapped into an array. If the dialog is cancelled it calls `RestoreAppState`.
3. Calls `ImportSPE_OneFile` for each file, then re-activates the starting workbook.

**Example:** Developer → Macros → `ImportSPE` → select `PVF.spe`. A sheet `Vamas_PVF` appears, then `PVF_Sur`, `PVF_C1s` and so on with BE/intensity data, plus `.txt` files.

**References:** —

**Things to know:**
- **Error trap disabled.** The per-file error trap (`On Error GoTo SkipSPEFile`) is commented out as a "TEMPORARY DIAGNOSTIC", which is still the case in v9.11 (see CHANGELOG v9.07). Any error stops with VBA's runtime-error dialog, and the friendly "Could not import" message box never appears.
- **Needs an open workbook.** At least one workbook must be open (`ActiveWorkbook.Name`).
- **Tiers:** identical in all tiers.

### `ImportSPE_OneFile`

**Signature:** `Sub ImportSPE_OneFile(ByVal path As String)`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** `ImportSPE`.

**What it does:** Converts one `.spe` file, with all its regions, into one multi-block VAMAS text on a sheet `Vamas_<file>`, then calls `CLAM2`.

**How it works:**
1. **Header** (same parsing as `SPE_ParseFile`, written inline): finds `EOFH`, reads `NoSpectralReg` and the `SpectralRegDef` lines (name, atomic number, number of points, step, start BE, sensitivity, pass energy) and the `Platform`.
2. **Data layout:**
   - PC: header $16+96n$ bytes, float32 LE, no gap.
   - UNIX: header $104n$ bytes, float64 BE, a 4-byte trailer between regions.
3. **Metadata:** $h\nu$ from `XraySource` (default 1486.6 eV), X-ray power, beam diameter, angle, work function (default 4.0 eV), analyser mode, instrument, operator, intensity calibration, platen and date.
4. **VAMAS text:**
   - Size: $20 + 50\,n_\text{reg} + \sum N_r$ lines.
   - File header: `NORM`/`REGULAR`, `noReg` regions and `noReg` blocks.
   - Per block: 50 fixed lines, with abscissa "Binding Energy" (start = region start, step = region step), and ordinate "Intensity" c/s.
   - The data values follow each block, with min/max filled in afterwards.
   - Ends with "end of experiment".
5. **Region label:** a survey (atomic number 111) gives `Sur`. Otherwise the leading letters of the name give the species, and the rest gives the transition.
6. **Output:** deletes and recreates the sheet `Vamas_<base>` (base ≤ 25 characters), writes the array to column A, sets `testMacro = ""` and calls `CLAM2`.

**Example:** See `ImportSPE`.

**References:** ISO 14976 (VAMAS) output format.

**Things to know:**
- **Validation:** the output was checked field by field against MultiPak's own `.vms` export for 6 sample files.
- **Region parsing:** for regions with unusual names, the species/transition split depends on the name starting with letters.
- **`.txt` files:** `LoadVAMAS` writes them to the folder of the active workbook. If the workbook has not been saved yet, `SheetNameAnalysis` asks for a Save As first.
- **Errors:** raises `vbObjectError+20…23` on a malformed header.

### `ImportVGD`

**Signature:** `Sub ImportVGD()`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** Run `ImportVGD` from the Excel Macros menu. No other code calls it.

**What it does:** Asks for one or more Thermo Avantage `.vgd` files and creates one raw KE/intensity sheet per file in the current workbook. At the end it shows a message saying to run the normal macro on each sheet, which then asks for the photon energy.

**How it works:**
- Sets `backSlash` if it is still empty.
- File dialog: Mac `Select_File_Or_Files_Mac("vgd")`, or Windows `GetOpenFilename` filtered to `*.vgd`.
- For each file: `On Error GoTo SkipVGDFile`, then `ImportVGD_OneFile`. On error it shows a message box and calls `Err.Clear`.
- Re-activates the starting workbook and shows a message box.

**Example:** Developer → Macros → `ImportVGD` → select `C1s.vgd` and `O1s.vgd`. Sheets `C1s` and `O1s` are created with `KE/eV` data. Select `C1s` and run the macro, then enter the photon energy.

**References:** —

**Things to know:**
- **Second failure is not trapped.** The error handler jumps to a label without `Resume`, so after the first failed file, VBA is still inside the handler. A second failing file in the same run raises an untrapped runtime error.
- **No photon energy.** A `.vgd` file does not store $h\nu$ or the work function; they are in the Avantage project `.vgx`.

### `ImportVGD_OneFile`

**Signature:** `Sub ImportVGD_OneFile(ByVal path As String)`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** `ImportVGD`.

**What it does:** Reads one `.vgd` file and writes a sheet with kinetic energy in column A and intensity in column B.

**How it works:**
1. Reads all bytes with `ReadFileBytes`, then the CFB streams with `CFB_ReadStream`:
   - `VGDataAxes` is 6 × int32: flag, 1, start index, end index, 1, npts. The point count is at byte 20.
   - `VGSpaceAxes`: start KE is a float64 at byte 30, the step a float64 at byte 38.
   - `VGData`: npts × float64 LE intensities.
2. Builds the energy axis $\text{KE}_n=\text{KE}_0+(n-1)\Delta$.
3. Deletes and recreates the sheet named after the file (≤ 25 characters). Writes `KE/eV` in A1 and "Imported from <name>.VGD (Avantage)" in B1, and the data from row 2.

**Example:** —

**References:** [MS-CFB].

**Things to know:**
- **Errors:** raises `vbObjectError+30` if npts < 1.
- **Sheet names:** the file name is not cleaned of characters that Excel rejects in sheet names.
- **Reverse-engineered offsets:** the stream offsets were worked out from 7 sample files.

### `XY_HeaderValue`

**Signature:** `Function XY_HeaderValue(ByVal s As String, ByVal key As String, ByRef v As String) As Boolean`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** `XY_ParseFile`.

**What it does:** Tests whether a Prodigy comment line has the form `# <key>: <value>` with a matching key (case-insensitive). If so it returns True and puts the trimmed value in `v`.

**How it works:** Removes the `#`, splits at the first `:` and compares the trimmed key.

**Example:** `XY_HeaderValue("# Excitation Energy: 1486.61", "Excitation Energy", v)` returns True, with `v = "1486.61"`.

**References:** —

**Things to know:** `v` is left unchanged when there is no match.

### `XY_CleanLine`

**Signature:** `Function XY_CleanLine(ByVal s As String) As String`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** `XY_IsDataLine` and `XY_ParseFile`.

**What it does:** Replaces tabs, CR, LF, NUL and non-breaking spaces (Chr 160) with ordinary spaces.

**How it works:** Five `Replace` calls (added in v9.07).

**Example:** `XY_CleanLine("284.5" & vbTab & "1200")` returns `"284.5 1200"`.

**References:** —

**Things to know:** —

### `XY_IsDataLine`

**Signature:** `Function XY_IsDataLine(ByVal s As String) As Boolean`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** `XY_ParseFile`.

**What it does:** Returns True if a line of a `.xy` file is a data line, that is, its first non-blank character is a digit, `+`, `-` or `.`.

**How it works:** Applies `XY_CleanLine` and `LTrim$`, then tests the first character against `"0123456789+-."`.

**Example:** `"  284.50  1203"` gives True. `"# Region: C1s"` gives False.

**References:** —

**Things to know:** A comment line that starts with a number would be taken as data. Prodigy comment lines always start with `#`.

### `XY_SafeLabel`

**Signature:** `Function XY_SafeLabel(ByVal s As String) As String`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** Helper. Called by `XY_BuildVamas` (species/transition label of each VAMAS block) and `XY_ImportSplit` (region label used in the per-region workbook and sheet name).

**What it does:** Turns a free-text SpecsLab Prodigy region name into a short label that is valid both as part of an Excel sheet name and as part of a file name on Windows and macOS.

**How it works:** Passes the text through `VAMAS_CleanLabel` (removes control characters), then copies every character except space and `/ \ : * ? " < > | [ ]`. If nothing is left, it returns `"Region"`.

**Example:** `XY_SafeLabel("C 1s [high res]")` returns `"C1shighres"`; `XY_SafeLabel("  ")` returns `"Region"`.

**References:** —

**Things to know:** Spaces are removed, not replaced, so "O 1s" becomes "O1s", which `XY_SplitLabel` then splits into "O" + "1s". The label is not shortened here; callers truncate the final sheet name to 25 characters. Identical in all tiers.

### `XY_SplitLabel`

**Signature:** `Sub XY_SplitLabel(ByVal label As String, ByRef species As String, ByRef transition As String)`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** Helper. Called only by `XY_BuildVamas`.

**What it does:** Splits a region label into the VAMAS "species" (element) and "transition" (orbital) fields, the same way `ImportSPE` does for .spe files.

**How it works:**
- If the lower-case label starts with `sur`, `wide` or `overview`, it returns species `"Sur"` and an empty transition (the survey sentinel that `LoadVAMAS` and the rest of EX3ms recognise).
- Otherwise the leading run of letters `[A-Za-z]` is the species and the rest is the transition.
- If the label starts with a non-letter, the whole label becomes the species and the transition is empty.

**Example:** `"C1s"` → `"C"`, `"1s"`; `"Fe2p"` → `"Fe"`, `"2p"`; `"Survey"` → `"Sur"`, `""`; `"VB"` → `"VB"`, `""`.

**References:** —

**Things to know:** There is no check against the periodic table. A region named, for example, `"Valence"` becomes species `"Valence"`. Names such as `"Sn3d_hr"` keep the suffix in the transition (`"3d_hr"`). Identical in all tiers.

### `XY_ParseFile`

**Signature:** `Sub XY_ParseFile(ByVal path As String, ByRef info As T_XYInfo)`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** Called by `ImportXY_OneFile` (interactive `ImportXY`) and `XY_ImportSplit` (debugAll modes 1/2).

**What it does:** Reads a SPECS SpecsLab Prodigy `.xy` text export and collects each region's energy axis, photon energy, pass energy, work function and intensity (averaged over repeated scans) into a `T_XYInfo` record.

**How it works:**
1. **Reading.** The file is read as bytes by `XY_ReadFileText` (UTF-8 BOM skipped; UTF-16LE read by taking the low byte). Line ends are normalised by the routine itself: if the text contains LF, all CR are removed; otherwise CR becomes LF. The text is then split on LF.
2. **Header lines** (`# key: value`, read with `XY_HeaderValue`, key case-insensitive) update the current state:
   - `Energy Axis` → `axisBE = True` if the value contains "Binding" (file-level, stays for the rest of the file);
   - `Region` → current region name, cycle reset to 0;
   - `Analysis Method` → technique text; `Excitation Energy` → hν; `Pass Energy`; `Eff. Workfunction` → Φ_eff;
   - `Analyzer`, `Source` → stored once for the VAMAS header;
   - `Acquisition Date` → year/month/day, only for ISO `yyyy-mm-dd` dates;
   - any `#` line containing `Cycle:` → current cycle number (the number after `Cycle:`).
3. **Data blocks.** A data line starts with `0-9 + - .` after `XY_CleanLine` (tabs, CR, LF, NUL, NBSP → space). A contiguous run of data lines is one block; each line is split by `TokenizeWS` and the first two tokens are read with `Val` (always "." decimal, locale-independent). Blocks with fewer than 2 points are ignored.
4. **Region vs. repeat.** The key is `regionName|cycle`. If the key is the same as the previous block's and the point count is the same, the block is a repeated scan/curve: its intensities are added to the stored sum and `regNCurves` is incremented. Otherwise a new region is created, named `<name>` or `<name>_c<cycle>` when cycle > 0.
5. **Technique.** `regTech` = "AES" if the method contains AES; "UPS" if the method contains UPS or 0 < hν < 100 eV; otherwise "XPS".
6. **Energy axis.** The step is taken from the end points, $\Delta E = (E_N - E_1)/(N-1)$, because the export rounds each energy.
   - File on a BE axis: start = $E_1$, step = $\Delta E$, `regIsBE = True`.
   - UPS, AES, or hν ≤ 0: kept on the KE axis (start = $E_1$, step = $\Delta E$).
   - XPS on a KE axis: converted with Prodigy's own relation
     $$BE_1 = h\nu - KE_1 - \Phi_{\mathrm{eff}}, \qquad \Delta BE = -\Delta KE$$
7. **Averaging.** After the loop, each region with $n > 1$ curves is divided by $n$: $\bar I_i = \frac{1}{n}\sum_{k=1}^{n} I_{k,i}$ (correct for c/s data).
8. **Failure.** If no region was found, raises `vbObjectError + 40` with a diagnostic text: file size in bytes, characters read, line count, comment-line count, the first non-comment line and its character codes ("[reader v2]").

**Example:** A file with `# Region: C1s`, `# Excitation Energy: 1486.61`, `# Eff. Workfunction: 4.5`, KE from 1188.11 to 1208.11 eV in 0.25 eV steps gives one XPS region with start BE = 1486.61 − 1188.11 − 4.5 = 294.0 eV and step −0.25 eV.

**References:** SPECS GmbH, SpecsLab Prodigy manual (`.xy` export format).

**Things to know:**
- Introduced in v9.07. The own line split replaced `SplitLinesSafe`, which left an empty line after every CRLF line on Mac Excel and cut every block to one point. Byte reading replaced a String `Get`, which did not map one byte to one character on Mac.
- "Energy Axis" is not reset per region.
- A repeated block with a different number of points becomes a new region with the same name; `XY_ImportSplit` then adds `_2`, `_3` to the label.
- Only ISO dates are read; otherwise the VAMAS date fields stay blank.
- Only the first two columns of a data line are used (extra columns, e.g. transmission, are ignored).
- Identical in all tiers.

### `XY_BuildVamas`

**Signature:** `Function XY_BuildVamas(info As T_XYInfo, ByVal rFirst As Long, ByVal rLast As Long, ByVal srcName As String) As Variant`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** Called by `ImportXY_OneFile` (all regions, `1..noReg`) and `XY_WriteOneRegion` (one region, `r..r`).

**What it does:** Builds VAMAS (ISO 14976) text for the chosen regions as a one-column array, so it can be written to a sheet in one step and then read by `LoadVAMAS` like any other VAMAS file.

**How it works:**
- Array size: `20 + 50*nReg + Σ npts` rows (18-line file header, 50 fixed lines per block, data, 2 trailer lines).
- **File header:** format identifier line; institution "SPECS GmbH"; instrument = `info.analyzer` or "SpecsLab Prodigy"; date `yyyymmdd`; 3 comment lines ("converted from SpecsLab Prodigy xy", source file name); experiment mode `NORM`; scan mode `REGULAR`; number of regions; five zeros; number of blocks.
- **Each block:** "Block No.k", "Sample ID : 1", date, `-1` for the time fields, a comment line `EffWorkfunction: <Φ> ScansAveraged: <n>`, technique (XPS/UPS/AES), source label (`info.sourceName` or "unknown"), hν, pass energy, Φ_eff, species and transition (from `XY_SafeLabel` + `XY_SplitLabel`), abscissa label `Binding Energy` or `Kinetic Energy` in `eV`, start, step, ordinate `Intensity` in `c/s` ("pulse counting"), number of points, min and max ordinate, then the intensities.
- The other fields are fixed values copied from the template that `ImportSPE_OneFile` already uses (for example `90`, `FAT`, `5`, `200`, `200`, `270`, `25`, `90`, `-0.002`), so every fixed line offset is the same as for .spe imports.
- The file ends with `end of experiment` and an empty line.

**Example:** `vmsArr = XY_BuildVamas(info, 1, info.noReg, "PTFE_sample")` then `Range("A1").Resize(UBound(vmsArr, 1)).Value = vmsArr`.

**References:** W. A. Dench, L. B. Hazell, M. P. Seah, "VAMAS surface chemical analysis standard data transfer format with skeleton decoding programs", Surf. Interface Anal. 13, 63 (1988), DOI 10.1002/sia.740130202; ISO 14976:1998.

**Things to know:** Analyser and geometry fields are placeholders, not values from the `.xy` file. The ordinate is always labelled c/s even if the export used counts. Identical in all tiers.

### `XY_BaseName`

**Signature:** `Function XY_BaseName(ByVal path As String, ByRef destFolder As String) As String`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** Helper. Called by `ImportXY_OneFile` and `XY_ImportSplit`.

**What it does:** Returns the file name without folder and extension, cut to 25 characters, and returns the folder (with its trailing separator) in `destFolder`.

**How it works:** Splits at the last `backSlash` (the module's path separator, "\" or "/"), removes everything after the last ".", and truncates to 25 characters. If the path has no separator, `destFolder` is "".

**Example:** `XY_BaseName("/Users/me/data/PTFE_C1s.xy", f)` returns `"PTFE_C1s"` and sets `f = "/Users/me/data/"`.

**References:** —

**Things to know:** Depends on the global `backSlash` having been set (`ImportXY` and `debugAll` set it). Two long file names that share the first 25 characters give the same base name, so their output workbooks overwrite each other. Identical in all tiers.

### `ImportXY`

**Signature:** `Sub ImportXY()`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** User macro: Developer > Macros > `ImportXY` > Run (no code calls it). Works with or without a workbook open.

**What it does:** Imports one or more SPECS SpecsLab Prodigy `.xy` files. All regions of each file are put into one VAMAS sheet, and the normal EX3ms analysis (`CLAM2` → `LoadVAMAS`) then splits them into their own sheets.

**How it works:**
1. Sets `backSlash` from `Application.OperatingSystem` if it is empty.
2. File picker: on Mac `Select_File_Or_Files_Mac("xy")` (UTI `public.data`, so any file can be chosen); on Windows it changes to the active workbook's folder and uses `GetOpenFilename` with filter `*.xy;*.XY`, multi-select.
3. A single String result is wrapped in an array; cancel or an empty list exits through `RestoreAppState`.
4. For each file, `ImportXY_TryOne` runs the import with its own error trap; an error is shown in a message box and the next file continues.
5. Re-activates the workbook that was active at the start.

**Example:** Open (or not) any workbook, run `ImportXY`, select `PTFE_synthetic_prodigy.xy`. A sheet `Vamas_PTFE_synthetic_prodigy` appears, then `CLAM2` creates the region sheets and graphs.

**References:** SpecsLab Prodigy `.xy` export; ISO 14976 (VAMAS).

**Things to know:** Added in v9.07 (all tiers). The interactive path runs `CLAM2` with `testMacro` empty, so the usual prompts (e.g. element list) can appear. On Mac no `grantFileAccess` is requested for the selected `.xy` files before they are read with `ReadFileBytes`; access comes from the picker. For one workbook per region (batch), use `debugAll` mode 1 or 2 instead. Identical in all tiers.

### `ImportXY_TryOne`

**Signature:** `Function ImportXY_TryOne(ByVal path As String) As String`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** Called by `ImportXY` once per selected file.

**What it does:** Runs `ImportXY_OneFile` for one file and returns "" on success or the error text on failure.

**How it works:** `On Error GoTo` a local label, calls `ImportXY_OneFile(path)`, and on error returns `Err.Description` (or `"error <number>"` if the description is empty).

**Example:** `errMsg = ImportXY_TryOne("C:\data\run1.xy"): If Len(errMsg) > 0 Then MsgBox errMsg`

**References:** —

**Things to know:** Exists so every file gets a fresh error handler. An `On Error GoTo` inside the caller's loop would stay in handler mode after the first failure without a `Resume`. Identical in all tiers.

### `ImportXY_OneFile`

**Signature:** `Sub ImportXY_OneFile(ByVal path As String)`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** Called by `ImportXY_TryOne`.

**What it does:** Parses one `.xy` file, writes all its regions as one multi-block VAMAS sheet, and runs `CLAM2` on that sheet.

**How it works:**
1. `XY_ParseFile` → `XY_BaseName` → `XY_BuildVamas(info, 1, info.noReg, baseName)`.
2. If no workbook is open, it creates one and saves it as `<folder>\<baseName>.xlsx` next to the `.xy` file (on Mac after `grantFileAccess` for that path; `DisplayAlerts` off, so an existing file of that name is overwritten).
3. Deletes an existing sheet `Vamas_<baseName>`, adds a new one with that name, and writes the array to column A.
4. Sets `testMacro = ""` and calls `CLAM2`, which recognises the VAMAS sheet and calls `LoadVAMAS`.

**Example:** `Call ImportXY_OneFile("/Users/me/xy/Au4f.xy")`

**References:** —

**Things to know:** When a workbook is already open, the sheet is added to the active workbook, which is not saved by this routine. Errors from parsing propagate to `ImportXY_TryOne`. Identical in all tiers.

### `ThermoAvgDetectorRow`

**Signature:** `Function ThermoAvgDetectorRow(ws As Worksheet) As Long`  
**Tiers:** std · adv  
**Called by / how to trigger:** `ThermoAvg5BL`, once per acquisition sheet to count the multi-channel sheets, and again for each sheet it converts.

**What it does:** Tells the two Thermo Avantage "reporting Excel" layouts apart. It returns the row of the "Detector Number" header for a multi-channel (channeltron) sheet, or 0 for a normal single-channel sheet.

**How it works:** For rows 10–30 it checks three cells. The row is returned when all three hold:
- column B starts with "Detector Number";
- column A of the next row contains "Energy" (e.g. "Kinetic Energy (E)");
- column C holds a detector number.

Error values are skipped.

**Example:** On a sheet of `G2_PE650_15k_CAE050.xlsx` it returns the row that holds "Detector Number (D#)" in column B. `Cr_4min_400E.xls` (A15 "Kinetic Energy (E)", no detector row) returns 0.

**References:** —

**Things to know:**
- 9.11: new.

### `ThermoAvgDetectorPrefix`

**Signature:** `Function ThermoAvgDetectorPrefix(wbSrc As Workbook) As String`  
**Tiers:** std · adv  
**Called by / how to trigger:** `ThermoAvg5BL`, once per workbook, at the first multi-channel sheet.

**What it does:** Returns the name stem for the per-detector workbooks `<name>_ch<N>.xlsx`.

**How it works:** The default is the workbook name without its extension, cut to its first 15 characters. In interactive runs an InputBox shows the default and asks for the name; an empty answer or Cancel keeps the default. In `debug` (batch) runs the default is used without asking.

**Example:** `G2_PE650_15k_CAE050.xlsx` gives `G2_PE650_15k_CA`, so the files become `G2_PE650_15k_CA_ch2.xlsx` … `G2_PE650_15k_CA_ch8.xlsx`.

**References:** —

**Things to know:**
- Characters that are not allowed in file or sheet names are removed later by `ThermoAvgSplitDetectors`.
- 9.11: new.

### `ThermoAvgSplitDetectors`

**Signature:** `Sub ThermoAvgSplitDetectors(ws As Worksheet, ByVal dr As Long, ByVal prefix As String, ByRef report As String)`  
**Tiers:** std · adv  
**Called by / how to trigger:** `ThermoAvg5BL`, for each acquisition sheet where `ThermoAvgDetectorRow` found a detector row `dr`.

**What it does:** Saves every detector column of a multi-channel Avantage sheet that holds any non-zero count as its own workbook `<prefix>_ch<N>.xlsx`, next to the source workbook, in the two-column layout `CLAM2` analyses directly.

**How it works:**
- **Name.** Removes `\ / ? * : [ ] < > | "` from `prefix` (empty → "detector").
- **Layout.** Row `dr` holds the detector numbers from column C, row `dr + 1` the axis name (BE if it starts with "B", else KE), row `dr + 2` the units, and the data start at row `dr + 3`. The energy column is A; one count column per detector follows from C. Points are counted down column A while it is numeric.
- **Per detector.** All-zero columns are skipped and listed. Otherwise the name `_ch<N>` is added to `prefix`, cut so the total is at most 31 characters. A new one-sheet workbook of that name gets A1 = "KE/eV" (or "BE/eV"), B1 = the name, and the energy/count pairs below. An open workbook of the same name is closed first. The new workbook is saved as .xlsx and closed.
- **Report.** One line per saved file (with the point count), per failed save (with the error) and per sheet with skipped detectors is added to `report`.
- Re-activates the source sheet, because `ThermoAvg5BL` works on the active workbook.

**Example:** `G2_PE650_15k_CAE050.xlsx` with detectors 1–9, where 1 and 9 are unused: saves `G2_PE650_15k_CA_ch2.xlsx` … `_ch8.xlsx` and reports "detectors with no counts skipped: 1 9".

**References:** —

**Things to know:**
- If fewer than 2 points or no detector numbers are found, only a "no detector data found" line is added.
- Existing files of the same name are overwritten without asking.
- 9.11: new.

---

## Graph & plotting

### `PlotCLAM2`

**Signature:** `Sub PlotCLAM2()`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** `TargetDataAnalysis` after `FormatCLAM2` (CLAM2 DAQ files), after `KeBL` (manual `xE/eV` imports) and, in pub, after `FormatData`.

**What it does:** Creates the `Graph_` sheet from the loaded data: copies energy and intensity, normalises or differentiates the intensity, applies optional denoising and smoothing, and draws the BE (or PE) chart and, for KE-based data, a second KE chart.

**How it works:**
1. Deletes any existing `Graph_` and `Fit_` sheet of this data set and adds a new `Graph_<name>` sheet. Data start in row 11: column A = KE (or PE/position), B = BE (formulas from `descriptGraph`), C = intensity.
2. Intensity in column C:
   - `AE/eV` and `PE/eV`: `C3 = Differ(wf, KE, I)` (numerical derivative with smoothing width `wf`) and the raw intensity goes to column B.
   - Other `xE/eV` imports: $I_C = I / I_p$, where $I_p$ is column C of the data sheet if C1 is `Ip` or `Ie`, otherwise column F. Empty, non-numeric or ≤ 0 values count as 1.
   - CLAM2 DAQ: $I_C = I \cdot s \cdot \mathrm{sca}$ with $s = -1$ if the mean intensity is negative and `sca` = 1e-12 (counts per A → per pA) when column G was used. If `ScanRangeCheck` selected scans, the Check-sheet average is used unscaled.
3. `GetNoiseRemover(varNoise)` if a noise threshold is set; Savitzky–Golay smoothing with window `varSG` = 5, 11 or 29 (`Savitzky`) if set.
4. Sorts A:C ascending by column A unless the mode is `BE/eV`.
5. `descriptGraph` writes the parameter cells and formulas (for XPS: $BE = PE - WF - \mathrm{Char} - KE$; second block: $I' = (I - \mathrm{offset}) \times \mathrm{multiplier}$), `scalecheck` sets `dblMin`/`dblMax`; for `ME/eV` a Check sheet is added (`SheetCheckGenerator`).
6. Rounds the KE axis limits to the major unit, then adds scatter-line charts: chart 1 = BE (reversed axis) or PE/position (normal axis); chart 2 = KE or PE, except for `Be`/`Po` data. Series names come from the `samples` sheet if present. Axis titles, dotted grid lines, legend position and size (`windowSize`, `windowRatio`) are set for each chart; for derivative (`De`) data, chart 2 uses `chkMin`/`chkMax`.
7. Colours the header cells like the series, writes file-name labels below the data, deletes any `Sort_` sheet, and sets `testMacro = "debug"` for `Pp`/`Ht` (RGA, histogram) data so no element prompt appears.

**Example:** Called automatically; the user sees `Graph_240105_1432_C1s` with a BE chart at the top and a KE chart below it.

**References:** Savitzky–Golay smoothing: A. Savitzky and M. J. E. Golay, Anal. Chem. 36, 1627 (1964), https://doi.org/10.1021/ac60214a047

**Things to know:**
- Excel resets ScreenUpdating after `Chart.Location`; the routine switches it off again after each chart (v9.05).
- v9.07 fix: the Ip validity test now checks the divisor (C4) instead of the empty output column.
- std/pub: no noise removal or smoothing; empty Ip comes from an unused far-right column; CLAM2 intensities are always multiplied by 1e-12 (std) or 1 (pub, which scales in `FormatData`). pub always names series after the workbook (no `samples` sheet).

### `PlotElem`

**Signature:** `Sub PlotElem()`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** `TargetDataAnalysis` after `ElemXPS`; `SheetNameAnalysis` and `FitAnalysis` for `Cmp_` sheets (with `strAna = "FitComp"`).

**What it does:** Draws the XPS and Auger line markers with labels on the BE and KE charts, as formulas that follow later changes of photon energy, WF, charging, offset and multiplier.

**How it works:**
1. For `Cmp_` sheets it reads counts and maxima from the copied parameter block and removes old marker series; otherwise `descriptHidden2`.
2. Writes formulas in the line table (row 51 onward):
   - XPS lines: $KE = PE - WF - \mathrm{Char} - BE$ (column `para+15`), BE with charging = BE (column `para+14`).
   - Auger lines: $KE_\mathrm{char} = KE - WF - \mathrm{Char}$, $BE = PE - KE$.
   - Height: $y = m\left(I_\mathrm{min} + r\,\mathrm{RSF}\,\dfrac{I_\mathrm{max}-I_\mathrm{min}}{\mathrm{RSF}_\mathrm{max}} - o\right)$, i.e. `R9C3*((R41 + ratio*RSF*(R42-R41)/R43) - R9C2)` with $m$ = C9, $o$ = B9; Auger lines divide by the AES maximum (R44). Derivative-mode heights for AES lines use `chkMin`.
   - Extra photon energies (C2): $BE' = PE - h\nu_n + BE$, $KE' = h\nu_n - WF - \mathrm{Char} - BE$, heights divided by $n+1$; labels get `_pe<n>`.
3. Adds scatter series "XPS peaks in BE" (marker style 2) and "AES peaks in BE" (style 9) with data labels = line names; same on chart 2 in KE ("... in KE"). In AES/derivative mode the XPS series are skipped. Legend entries for these series are deleted.

**Example:** After changing B4 (charging) on the Graph sheet, the markers move without rerunning, because their X values are formulas.

**References:** —

**Things to know:**
- `oriXPSFactors = numXPSFactors / (UBound(highpe)+1)` assumes the table was built with the same extra photon energies.
- std/pub: Auger derivative-height formula omits the atomic-ratio factor (`RC[2]`).

### `SheetCheckGenerator`

**Signature:** `Sub SheetCheckGenerator()`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** `PlotCLAM2` for `ME/eV` data, and `EngBL` at the end of a grating/photodiode scan.

**What it does:** Creates an empty `Check_` sheet template with columns X, Y and Norm and a chart (Y on the primary axis, Norm on the secondary axis) for checking a scan against a normalisation signal.

**How it works:** Exits if the Check sheet exists or `NoCheck = "ON"`. Adds the sheet, writes headers X/Y/Norm in A1:C1, and adds an XY chart of A2:B(N+1) plus a secondary-axis series C2:C(N+1). X axis from `startEb` to `endEb` with the title `strl(0)`, Y minimum 0. Header cells are coloured like the series; the Graph sheet is re-activated.

**Example:** After a `GE/eV` grating scan, paste a reference curve into `Check_<name>`!A2:C... to compare it with the measured Ip.

**References:** —

**Things to know:**
- The routine does not fill any data (the copy lines are commented out), so the chart is empty until data are pasted.
- pub bug: the routine declares local `strSheetCheckName`/`sheetCheck` that hide the module variables and has no "already exists" check, so `Worksheets.Add().Name = ""` raises a runtime error whenever it is called (pub `ME/eV` imports and `GE/eV` scans).

### `offsetmultiple`

**Signature:** `Sub offsetmultiple()`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** `GetCompare` after adding spectra, and `GetAutoScale` after changing offsets/multipliers.

**What it does:** Repositions the charts on the Graph sheet and resets their intensity axes so all (re-scaled) spectra are visible.

**How it works:** For each chart object k: top = $150 + k\cdot 500/\mathrm{windowSize}$. Value axis: minimum auto for the derivative chart (C10 = `De`, second chart) or a log axis, otherwise minimum 0; maximum always auto.

**Example:** After `auto` normalisation all spectra run from 0 to about 1 and the axes follow.

**References:** —

**Things to know:** A minimum of 0 hides negative intensities (e.g. after `offset` waterfall steps or over-subtracted offsets). Identical in all tiers.

### `descriptGraph`

**Signature:** `Sub descriptGraph()`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** Called by `PlotCLAM2` when a new `Graph_` sheet is built from a data sheet.

**What it does:** Writes the parameter header of a Graph sheet (photon energy, work function, charging, energy range, scans, offset/multiplier) and the formulas that convert the raw energy column into the plotted axis, according to the data mode.

**How it works:**
- **Header cells.** A2:A9 hold the labels PE, WF, Char, Start KE, End KE, Step KE, # scan and Offset/multp. B2:C9 hold `pe`, `wf`, `char`, `startEk`, `endEk`, `stepEk`, `scanNum` (or the selected-scan string `strscanNumR` and "n selected") and `off`/`multi`. Several photon energies (`highpe()`) are listed in C2 separated by ";". B1 holds the grating `g` (or `Gnum`). Row 10 holds the column labels (`Ke`/`Be`/`In` by default).
- **Hidden block.** Calls `descriptHidden1`, which writes the hidden parameter block at `para+9...`.
- **Formatting.** Colours the cells and adds hidden cell comments: A1 gets the `leg,auto,...` command syntax hint, C10 gets "chem displays chemical shifts", and A2..A9 get descriptions.
- **Modes (`strMode`).**
  - default (XPS KE data): $BE = PE - WF - Char - KE$ in column B (`=R2C2 - R3C2 - R4C2 - RC[-1]`). Axis title "Binding energy (eV)".
  - `BE/eV`: the original BE values are copied to column B. Column A gets $KE = PE - BE - WF$ and the plotted BE becomes $BE - Char$. Labels `Ek`/`Be`/`In`; "Ek" tells `GetCompare` the data were BE.
  - `PE/eV`, `GE/eV` (XAS): A2 becomes "PE shifts" and A3 becomes "Smoothing" (points). Labels `Pe`/`Ab`/`De`; the shifted photon energy is $PE + \text{shift}$.
  - `AE/eV` (AES): "KE shifts", smoothing, primary energy in B1 in keV (default 5; a value of 10 sets `strAES = "VG10kCrr4"`). Labels `Ke`/`Ae`/`De`.
  - `QE/eV` (mass): x offset and x multiple, $x' = m(x + x_0)$. Labels `Po`/`Pn`/`Pp`. Sets `testMacro = "debug"`.
  - `EE/eV` (energy loss): $x' = \text{shift} - x$.
  - `ME/eV`, `HE/eV`: $x' = x + \text{shift}$.
- **Plotted block.** Starts at row `10+imax` (`imax = numData + 10`) and fills down $(I - \text{offset}) \times \text{mult}$. The globals `dataBGraph`, `dataKGraph`, `dataKeGraph` and `dataBEGraph` are set to the plotted ranges. In `BE/eV` mode `startEk`/`endEk` are re-read from column A.

**Example:** Internal. After `PlotCLAM2` on sheet `C1s`, the new `Graph_C1s` shows PE = 1486.6, WF = 4.5 and Char = 0 in B2:B4, and column B holds the BE formula.

**References:** —

**Things to know:** The `EE/eV` and `HE/eV` modes and the cell comments exist only in adv. In pub, B1 is always set to `g = 0` (no grating), and the selected-scan display (`numscancheck`) is missing. The modes that set `testMacro = "debug"` (QE, EE, ME, HE) change the screen-update behaviour of later routines.

### `descriptHidden1`

**Signature:** `Sub descriptHidden1()`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** Called by `descriptGraph`, `TargetDataAnalysis` (several branches), `PhotoBL` and `HistogramPlot`.

**What it does:** Writes the hidden bookkeeping block of a Graph sheet: macro version, data count, grating, database names and the header of the element table.

**How it works:**
- **Grating.** A1 = "Grating", B1 = `g`, C1 = "lines/mm".
- **Labels.** Column `para+9`, rows 40–48: `Ver.`, `dblMin`, `dblMax`, `maxXPSFactor`, `maxAESFactor`, `ncomp`, and the XPS/AES/ChemID database labels. Column `para+11`, rows 41–45: `numData`, `numChemFactors`, `numXPSFactors`, `numAESFactors`, `Gnum`.
- **Values.** `ver` goes to (40, para+10) and `numData` to (41, para+12). `ncomp = 0` goes to (45, para+10). `Gnum` (600→1, 1200→2, 2400→3, else 0) goes to (45, para+12). `strCasa` and `strAES` go to rows 46–47.
- **Noise and smoothing.** Rows 41–43 of `para+13`/`para+14` hold "Selected scans", "Noise" = `varNoise` and "SG(5/11/29)" = `varSG`.
- **Element table header.** Row 50: Elem, BE, KE, BEchar, KEchar, RSF, Nom, aes_dif, beta, atm_rto.

**Example:** Internal. Other routines later read `Cells(40, para + 10)` for the version and `Cells(41, para + 12)` for the data count.

**References:** —

**Things to know:** `para` is a global column offset, so the block sits far to the right of the visible data. std lacks the Noise/SG rows. pub additionally lacks "Selected scans" and always writes `Gnum = 0`. `EachComp` relies on the `Ver.` label written here to locate the block.

### `numMajorUnitsCheck`

**Signature:** `Sub numMajorUnitsCheck(ByRef startEk As Single, endEk As Single)`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** `FormatCLAM2` and `scalecheck`.

**What it does:** Chooses the major tick spacing of the energy axis from the width of the energy range.

**How it works:** With $\Delta = |start - end|$ (eV), it sets the global `numMajorUnit`:

| Δ (eV) | `numMajorUnit` |
|---|---|
| 500 ≤ Δ < 1500 | 100 |
| 100 < Δ < 500 | 50·`windowSize` |
| 50 < Δ ≤ 100 | 4·`windowSize` |
| 20 < Δ ≤ 50 | 2·`windowSize` |
| 1 < Δ ≤ 20 | 1·`windowSize` |
| otherwise (including ≥ 1500) | 0 (automatic) |

**Example:** A 0–1400 eV survey gets 100 eV ticks. A 20 eV window with `windowSize` = 1.3 gets 1.3 eV ticks.

**References:** —

**Things to know:** `windowSize` (default 1.3, set in `CLAM2`) is a display-size factor, so most tick spacings are not round numbers. The routine does not change its arguments, even though the first is `ByRef`.

---

### `scalecheck`

**Signature:** `Sub scalecheck()`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** `PlotCLAM2`, `ElemXPS` and `FitInitial`.

**What it does:** Works out rounded axis limits for the energy axis, and the intensity range, of the current Graph or Fit sheet.

**How it works:**
- If `testMacro = "escapefit"` it calls `RestoreAppState` and exits.
- Reads the energy limits from column B (or A when `strl(3) = "De"` or `strl(1) = "Pe"`, i.e. XAS) at rows 20+`numData` and 19+2·`numData`.
- Calls `numMajorUnitsCheck`; `numMajorUnit` = 5 for RGA mass data (`strl(3) = "Pp"`).
- Rounds `startEb`/`endEb` outward to multiples of `numMajorUnit` with `Floor`/`Ceiling`. The sign conventions differ between the reversed BE axis and the PE/position axis.
- `dblMax`/`dblMin` = max/min of the intensity column (offset 2 from `dataKeGraph` on Graph sheets, 1 on `Fit_` sheets). For derivative data (`De`), `dblMax`/`dblMin` come from the derivative column and `chkMax`/`chkMin` hold the intensity range.

**Example:** —

**References:** —

**Things to know:** It depends on the globals `dataKeGraph`, `numData` and `strl()`. std/pub only test `strl(3) = "De"` (not `strl(1) = "Pe"`) to pick the energy column. std also keeps a commented-out block for rounding `chkMax`/`chkMin`.

---

### `PlotContour`

**Signature:** `Sub PlotContour()   ' optimize for VersaProbeII map data in csv`  
**Tiers:** adv  
**Called by / how to trigger:** "Other data" dispatch when A1 starts with `contour` (PHI VersaProbe II map CSV).

**What it does:** Draws an intensity map as an Excel top-view surface (contour) chart.

**How it works:** The number of columns is read from A6 and the number of rows from A9; data start at A10. For `SXI` images (A3) both are limited to 255. Any old chart named `contour` is removed. The new `xlSurfaceTopView` chart has a value scale from 0 to Ceiling(max) in 10 steps and is 1000 × 500 pt.

**Example:** Type `contour` in A1 of the map CSV and press Ctrl+Q.

**References:** —

**Things to know:**
- Excel surface charts accept at most 255 series, so larger maps are cropped (only for SXI).
- The formatting assumes the new chart is `ChartObjects(1)`, which is only true when no other chart is on the sheet.
- The delete loop runs forward by index.
- The colours follow the workbook theme (Page Layout → Colors).

---

### `CleanPlot`

**Signature:** `Sub CleanPlot()`  
**Tiers:** adv  
**Called by / how to trigger:** No code calls it. Run from Developer > Macros > `CleanPlot` while a `Graph_`, `Cmp_`, `Check_` or `Fit_` sheet is active.

**What it does:** Makes the spectra on every chart of the active sheet thick and semi-transparent, which helps when many overlapping spectra are compared.

**How it works:** The sheet type is the first 3 characters of the sheet name.
- `Gra`/`Cmp`/`Che`: every series except those whose name starts with "XPS peaks", "AES peaks" or "Chem shft" gets line weight 2.5 pt and transparency 0.6.
- `Fit`: series whose name equals the label in row 1, column 5+j (peak columns, case-insensitive) get weight 3 pt and transparency 0.5, in order.

**Example:** On `Graph_C1s` with 10 compared spectra, run `CleanPlot`; the spectra become 2.5 pt lines at 60 % transparency, the peak-marker series are unchanged.

**References:** —

**Things to know:** The first loop (which only counts series) compares with "Chem Shft", the second with "Chem shft"; both are binary (case-sensitive) comparisons, so only the second matches the real series name "Chem shft in BE". The count `k` is not used afterwards. Only in adv; std has the simpler `CleanPlotStd`.

### `ColorPlot`

**Signature:** `Sub ColorPlot()`  
**Tiers:** adv  
**Called by / how to trigger:** No code calls it. Run from Developer > Macros > `ColorPlot` while a `Graph_`, `Cmp_`, `Check_` or `Fit_` sheet is active.

**What it does:** Restyles the charts of the active sheet: removes gridlines, sets a white chart area and colours the spectra along a blue-to-red rainbow. The header cells of each data block get the same colour as its line.

**How it works:**
- On `Gra`/`Che` sheets each chart object is resized and stacked: left 200, width $550 \cdot \tfrac{4}{3} / 1.5$, height $500/1.5$, top $n \cdot 500/1.5 + 20$.
- Major gridlines off on both axes; plot area gets a gradient fill with transparency 1 (i.e. invisible); chart area two-colour gradient with scheme colour 2 (white) for both stops.
- `Gra`/`Cmp`/`Che`: `k` = number of series without "XPS peaks"/"AES peaks"; each other series j gets weight 1 and colour `RainbowColorValue(100*j/k)`. On Graph/Cmp sheets the 3-column header `Cells(1, 1+3j):Cells(1, 3+3j)` is filled with that colour and the offset cell `Cells(9, 2+3j)` is set to 0; on Check sheets `Cells(1, 2+j)` is coloured.
- `Fit`: `k = Cells(13,2) - 1`; series whose name matches row 1, column 5+j get rainbow colours and the label cell is coloured.

**Example:** Run on `Graph_O1s` with 6 spectra: lines coloured from blue (first) to red (last), header cells coloured to match, waterfall offsets reset to 0.

**References:** Colour scale from `RainbowColorValue` (see there).

**Things to know:**
- It sets every offset in row 9 of a Graph/Cmp sheet to 0 (`-0 * numData`), so an existing waterfall offset is lost.
- With only one data series, `k` is 1 and the colour is blue; with no data series (`k = 0`), `100*j/k` raises a division-by-zero error. On a Fit sheet, `k` comes from B13, which must hold the right count.
- "Chem shft" series are not excluded and get rainbow colours.
- Only in adv.

### `RainbowColorValue`

**Signature:** `Function RainbowColorValue(percent As Double) As Long`  
**Tiers:** adv  
**Called by / how to trigger:** Called by `ColorPlot`.

**What it does:** Returns an RGB colour on a blue → cyan → green → yellow → red scale for a value from 0 to 100.

**How it works:** Piecewise linear, with $p$ = percent:
- $p \le 0$: (0, 0, 255)
- $0 < p < 25$: $(0,\ 255p/25,\ 255)$
- $25 \le p < 50$: $(0,\ 255,\ 255 - 255(p-25)/25)$
- $50 \le p < 75$: $(255(p-50)/25,\ 255,\ 0)$
- $75 \le p < 100$: $(255,\ 255 - 255(p-75)/25,\ 0)$
- $p \ge 100$: (255, 0, 0)

**Example:** `mySeries.Border.Color = RainbowColorValue(50)` → green (0, 255, 0).

**References:** bytes.com, "color spectrum algorithm" thread.

**Things to know:** Only in adv.

### `PushChartsToPPT`

**Signature:** `Sub PushChartsToPPT()`  
**Tiers:** adv  
**Called by / how to trigger:** Run on a selected chart from the Macros dialog or by a shortcut key the user assigns (the code comment says Ctrl+P; no `OnKey` is set in the code). Also called by `debugAll` hidden mode 9 for each selected .xlsx.

**What it does:** Copies the active chart into a new slide of PowerPoint and adds a text box with the workbook name, hyperlinked to the workbook file.

**How it works:**
1. On Mac (`backSlash = "/"`) shows "not supported on Mac" and exits.
2. Stops with `End` if there is no active workbook, sheet or chart.
3. Counts the series; if the chart has a legend, sets legend left 850, width 1000, height `15*(series − 2)`.
4. Uses the running PowerPoint or starts one. Uses the active presentation, or creates one with a blank first slide.
5. Adds a slide with the "Title and Content" layout at the end, selects the object placeholder, removes major gridlines from the chart, copies the chart area and pastes it into the placeholder.
6. Adds a text box (18 pt) at the bottom right with the workbook name and a hyperlink to its full path.
7. Saves the workbook.

**Example:** Click the BE chart on `Graph_C1s`, run `PushChartsToPPT`; a new slide shows the chart and "C1s_run1.xlsx" at the bottom right.

**References:** StackOverflow, "Entering information into the notes section of a PowerPoint slide using VBA" (text-box part).

**Things to know:**
- Needs the VBA references "Microsoft PowerPoint Object Library" (and Forms); without them the module does not compile. Windows only.
- Gridlines are removed from the original chart and the workbook is saved.
- With 2 or fewer series and a legend, the legend height is 0 or negative and raises an error.
- In `debugAll` mode 9 a target workbook that opens without an active chart reaches `End`, which stops the whole batch.
- The comment "DebugAll with 7" is outdated; the batch mode is 9 and is not listed in the mode prompt.
- Only in adv.

---

## Elements & databases

### `ElemXPS`

**Signature:** `Sub ElemXPS()`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** `TargetDataAnalysis` after the Graph sheet is built, and when C10 of a Graph sheet is `elem`; `Simulation`. Shows the "Input atomic elements" box (default = previous list, e.g. `C,O`).

**What it does:** Reads the element list from the user, looks up every core level and Auger line of those elements in the selected database, corrects the XPS sensitivity factors for the actual photon energy, and writes the line table used for the BE markers and for the initial fit peaks.

**How it works:**
1. Element input (skipped in `debug` mode, which uses `ElemX`). Existing marker series are removed from the charts and the old table (row 51 onward, columns `para+9` … `para+20`) is cleared. Empty input → `FitCurve` creates a Fit sheet without peaks; Cancel → `GetOut`.
2. Group codes are expanded: `AL` (Na,K,Rb,Cs), `EA`, `TM`, `3d`, `4d`, `5d`, `SM`, `NM`, `BM`, `HA`, `NG`, `RM`, `LA`, `AC`; `all` takes every line. A number after an element is an atomic ratio, e.g. `Ti1,O2`.
3. XPS database (letter in Graph row 46): CasaXPS → `XPSCasa` (separate routine); `SCfactors.txt` (Scofield/CXRO), `TCfactors.txt` (TechDB), `VPfactors.txt` (PHI), `XPS_AMRSF.txt`, `OSfactors.txt` (Scienta), `UD.xlsx` sheet `XPS` (User Defined; column D header R/A/P = relative, absolute or photo-ionisation factors), default `VGfactors.txt`. Missing files fall back to SCfactors, then UD.xlsx. Tab-separated: element, orbital, BE, …, RSF.
4. Photon-energy correction (XPS mode). For each line it opens `webCross\<elem><orb>.txt` (Yeh–Lindau cross sections, column 1 = σ, column 4 = β) and linearly interpolates σ at the photon energy:
   $$\sigma(h\nu) = \sigma_a + (h\nu - E_a)\frac{\sigma_b - \sigma_a}{E_b - E_a}$$
   and also stores σ(1486.6 eV). The corrected sensitivity is $\mathrm{RSF}(h\nu) = \mathrm{RSF}_\mathrm{db}\,\sigma(h\nu)/\sigma(1486.6)$; for `PSF` databases or missing RSFs, σ itself is used. Below threshold σ = 0. In XAS mode (`Pe`) it reads `XAS\<elem>.nff` (Henke f2) at the edge energy instead.
5. Marker heights: $h = I_\mathrm{min} + r\,\mathrm{RSF}\,(I_\mathrm{max}-I_\mathrm{min})/\mathrm{RSF}_\mathrm{max}$ with $\mathrm{RSF}_\mathrm{max}$ multiplied by 1.2 (or 2 for ranges wider than `fitLimit`). Writes 11 columns per line (element, name, BE, KE, …, RSF, height, derivative height, β, ratio). Extra photon energies from C2 (`highpe`, see `HigherOrderCheck`) duplicate the table, labelled `pe1`, `pe2` ….
6. Auger database (row 47): `AESfactors_10.txt` (VG 10 keV CRR4), `VAfactors.txt` (PHI, Al Kα), `AES_Mrocz.txt` (Mroczkowski–Lichtman, column chosen by `aesoffset`), `AES_AMRSF.txt`, UD.xlsx sheet `AES`, default `AESfactors.txt`. Lines are appended after the XPS lines with their own heights.

**Example:** Type `Ti,O2,C0.5` → Ti 2p, Ti 3s, …, O 1s, C 1s and the Ti LMM, O KLL, C KLL Auger lines are marked; the O markers are twice as high relative to their RSF.

**References:** J. J. Yeh and I. Lindau, At. Data Nucl. Data Tables 32, 1 (1985), https://doi.org/10.1016/0092-640X(85)90016-6; J. H. Scofield, J. Electron Spectrosc. Relat. Phenom. 8, 129 (1976), https://doi.org/10.1016/0368-2048(76)80015-1; B. L. Henke, E. M. Gullikson, J. C. Davis, At. Data Nucl. Data Tables 54, 181 (1993), https://doi.org/10.1006/adnd.1993.1013; S. Mroczkowski and D. Lichtman, J. Vac. Sci. Technol. A 3, 1860 (1985), https://doi.org/10.1116/1.572933; X-ray Data Booklet, https://xdb.lbl.gov/

**Things to know:**
- An unknown element shows "No such an element in database!" and asks again; in batch mode the file is skipped (`strErrX = "skip"`).
- `Dir` is used to test files; on Mac this can fail if Excel has no access to the database folder.
- The `strAES = "ULVAC"` branch never matches any database name (dead code).
- A user-defined `UD.xlsx` that is not already open is opened and closed again each run.
- Loss lines (`...lo`) are skipped.
- std: XPS databases VG, SC/CXRO and User Defined only; AES: VG, Mrocz and User Defined; Auger derivative heights use `chkMin` instead of `chkMax - chkMin`.
- pub: only `UD.xlsx` (User Defined) for both XPS and AES; no `escapefit` handling.

### `PlotChem`

**Signature:** `Sub PlotChem()`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** Type `chem` in C10 of a Graph sheet (or a `Cmp_` sheet) and press Ctrl+Q. Also `FitAnalysis` and the `Cmp_` branch of `SheetNameAnalysis` with `strAna = "FitComp"`.

**What it does:** Adds chemical-shift reference markers (compound names with their BE) for the identified core levels to the BE and KE charts.

**How it works:**
1. Stops (`GetOut`, `End`) if the `Chem` folder is missing in the database folder. Resets C10 to `In` (or `De` for PE data). Without `chem` it just stores 0 chemical lines.
2. Database (Graph row 48): `Tech DB` (default) reads `Chem\<Elem>_ch` (tab-separated: line name, material, BE, error; first line skipped). `PHI` reads `chemid.txt` (`;`-separated) and keeps rows whose first field is element+digit and whose BE ≠ 0, matching the orbital names in the Graph table (also with `/2` appended). `all` expands to every element in the table. At most 4000 lines.
3. Writes the list to columns `para+24` … `para+29` (Chem, Mater, Shifts, Errors/Ref, KEshts, R.Int) from row 51, sorted by BE, with $KE = PE - WF - \mathrm{Char} - BE$.
4. For each XPS line it finds the matching chemical entries (exact name, or the name without its last 3 characters) and staggers their heights below the XPS marker height $H_q$:
   $$h_j = H_q - \frac{j\,(H_q - m(I_\mathrm{min} - \mathrm{off}))}{n_q},\quad j = 0 \dots n_q-1$$
5. Adds the series "Chem shft in BE" (plus markers, labels = material, X error bars = error column for Tech DB) and "Chem shft in KE" on chart 2. Ends with `GetOut` unless called for a `Cmp_` sheet.

**Example:** Graph of Ti 2p with elements `Ti,O`: type `chem` in C10, Ctrl+Q → labels such as `TiO2`, `TiN`, `Ti metal` appear at their reference BEs with ± error bars.

**References:** TechDB (http://techdb.podzone.net/), ULVAC-PHI MultiPak chemical-state database.

**Things to know:**
- Even with the PHI database the `Chem` folder must exist.
- A message "No data in ..." appears when no chemical entry matches.
- std/pub: Tech DB only, no name-without-suffix second matching pass, no sorting; column header "errors".

### `HigherOrderCheck`

**Signature:** `Sub HigherOrderCheck()`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** `SheetNameAnalysis` when C2 of a PES Graph sheet is not just `eV`.

**What it does:** Reads additional photon energies (higher grating orders, anode ghosts or satellites) from C2 so that `ElemXPS`/`PlotElem` mark the lines they produce.

**How it works:** C2 must start with `;` and end with ` eV`, containing only digits, `;` and `.`. Splits at `;` (at most 9 values) and stores each positive value in `highpe(1…n)` (`highpe(0)` is the main photon energy).

**Example:** B2 = 39.5, C2 = `;79;118.5;158 eV` → markers for the 2nd, 3rd and 4th orders. For Al Kα with O contamination: C2 = `;1476.8;524.9 eV`.

**References:** —

**Things to know:** Uses the module variables `strscanNum`, `j`, `iRow`, `strLabel` as scratch (pub uses a local string). Line heights for extra energies are scaled down by $1/(n+1)$ in `PlotElem` because their intensity is unknown.

### `descriptHidden2`

**Signature:** `Sub descriptHidden2()`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** Called by `ElemXPS` and `PlotElem` after element peak markers are calculated.

**What it does:** Stores the graph's energy limits and the element database counts in the hidden block, so a later run can restore the element markers.

**How it works:** If `dblMin` and `dblMax` are both 0, reads them back from (41/42, para+10). Otherwise stores them corrected for the Y offset/multiplier in B9/C9: $d = d/\text{mult} + \text{offset}$ (without the division when C9 = 0). Then writes `maxXPSFactor`, `maxAESFactor`, `numChemFactors` = 0, `numXPSFactors`, `numAESFactors`, `strCasa`, `strAES`, `strChm`, the element list `ElemD` in (51, para+9), and the scan count B8 in (41, para+14).

**Example:** Internal. Called after `ElemXPS` places the XPS/AES marker series.

**References:** —

**Things to know:** pub does not copy B8 into (41, para+14). The stored limits are y-axis intensities, and the offset correction assumes the plotted formula $(I - \text{offset}) \times \text{mult}$ written by `descriptGraph`.

### `libCasa`

**Signature:** `Sub libCasa()`  
**Tiers:** adv  
**Called by / how to trigger:** Name a sheet exactly `CasaXPS`, paste a CasaXPS element library (version 1 `.lib`, one field per line) into column A from row 2, and run the macro. `TargetDataAnalysis` calls it when the active sheet is named `CasaXPS`.

**What it does:** Reshapes a one-column CasaXPS library into a table with one element/line per row, on a new sheet `CasaXPSFactors`.

**How it works:**
- Reads column A from row 2 down to `UsedRange.Rows.Count` + 2.
- Takes every 10 consecutive lines as one record ($p=\lfloor n_\text{rows}/10\rfloor$ records).
- Writes line $10k+q$ to row $k+2$, column $q+2$ (B:K) of `CasaXPSFactors`, which is deleted and recreated first.

**Example:** Sheet `CasaXPS` with 11 850 lines in column A gives 1185 rows in B2:K1186 of `CasaXPSFactors`. This table can be saved as the `CasaXPS.txt` database read by `XPSCasa`.

**References:** CasaXPS element library (Casa Software Ltd.).

**Things to know:** It assumes exactly 10 lines per entry. A trailing partial record is dropped.

### `XPSCasa`

**Signature:** `Sub XPSCasa()`  
**Tiers:** adv  
**Called by / how to trigger:** `ElemXPS` calls it when the database selector (`Cells(46, para + 11)` on the Graph sheet) starts with `C` (`strCasa = "CasaXPS"`).

**What it does:** Loads the tab-separated CasaXPS database `CasaXPS.txt` from the database folder `direc` and looks up the requested elements (`ElemD`, comma separated, or `all`).

**How it works:**
1. Opens `direc + "CasaXPS.txt"` and reads it line by line into a buffer of 1186×9 cells (`Split` on Tab). Writes the buffer to A1:I of the active sheet, then clears columns J:R.
2. For each element in `ElemD` (or every row for `all`), copies database column 1 (element), column 2 (line), column 6 and column 9 into a second array `C2` (output columns 1, 2, 3 and 7).
3. Counts the matches in `numXPSFactors`.
4. An unknown element shows "No such an element in database!" and sets `strErr = "err2"`; `ElemXPS` then asks again. A file error sets `strErr = "err1"`.

**Example:** On a Graph sheet with database `CasaXPS` selected, enter `C,O` in the element box. `XPSCasa` finds the C and O rows in `CasaXPS.txt`.

**References:** CasaXPS (Casa Software Ltd.) element library.

**Things to know:**
- **Lookup result is discarded (bug).** The result array `C2` is never written back to the sheet, and `ElemXPS` exits right after the call. The CasaXPS branch therefore shows no peak markers.
- **Graph sheet is overwritten.** The whole raw database is written into A1:I of the active (Graph) sheet.
- **Last line dropped.** The loop reads ahead, so the last line of the file is never stored.
- **Size limit.** More than 1186 lines raises "subscript out of range", which the handler reports as `err1`.
- **Database folder.** `direc` is the hard-coded database folder (see `CLAM2`).

### `UDsamples`

**Signature:** `Sub UDsamples()`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** Called by `SheetNameAnalysis` (three places, Windows path) when `UD.xlsx` is missing from the database folder `direc`; the caller then saves the new workbook as `UD.xlsx`.

**What it does:** Fills a new workbook with a minimal example of the user-defined database `UD.xlsx`: an `XPS` sheet (element, orbital, BE, ASF), an `AES` sheet (element, Auger line, KE, RSF) and an empty `Notes` sheet.

**How it works:** Renames `Sheet1` to `XPS`, creates/renames `Sheet2` → `AES` and `Sheet3` → `Notes`. Splits a space-separated string into tokens and writes them 4 per row:
- XPS (adv/std): `Element Orbit BE(eV) ASF`, `C 1s 284.6 1`, `O 1s 532 2.93`
- AES: `Element Auger KE(eV) RSF`, `C KLL 266 0.6`, `O KLL 506 0.96`

**Example:** Delete `UD.xlsx` from the database folder and run CLAM2 on Windows; a new `UD.xlsx` with these sheets is created.

**References:** —

**Things to know:**
- Off-by-one bug: the row loop is `For n = 1 To UBound(tokens) / 4`. With 12 tokens, `UBound` = 11 and 11/4 = 2.75, so only 2 rows are written; the last example row (O 1s, O KLL) is never written. In pub the XPS list also has Au 4f5/2 (87.6 eV, 7.54) and Au 4f7/2 (84 eV, 9.58), and Au 4f7/2 is the row that is lost.
- Relies on the new workbook having a sheet called `Sheet1`; with a non-English Excel the default sheet name differs and the routine stops with an error.
- On Mac, `SheetNameAnalysis` does not create `UD.xlsx`; it asks the user to place the database files instead.

---

## Calibration & scaling

### `GetAutoScale`

**Signature:** `Sub GetAutoScale()`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** `SheetNameAnalysis` when A1 of a Graph or `Cmp_` sheet starts with `auto` or `offset` (Ctrl+Q).

**What it does:** Sets the offset (row 9, column 2 of each spectrum block), multiplier (row 9, column 3) or charging shift (row 4) of every spectrum on the sheet automatically, so that spectra can be compared on a common scale.

**How it works:** Loops over all spectra `dt = 0 … ncomp` (3-column blocks; X in column `1+3dt`, intensity in `3+3dt`, N = number of points). With $o$ = offset and $m$ = multiplier, the displayed intensity is $I' = (I - o)\,m$. Syntax in A1:
- `auto` (or `auto1`): PES – $o = I_N$ (last point, low-BE end), $m = 1/(I_1 - o)$; XAS (A10 = `PE`, uses column `2+3dt`) – $o = I_1$, $m = 1/(I_N - o)$.
- `auto0`: $o = 0$, $m = 1$.
- `autoK` (number K < N/2): the K-th point from each end instead of the end points.
- `auto(a,b)`: means of points a…b from each end: PES $o = \bar I_\mathrm{end}$, $m = 1/|\bar I_\mathrm{start} - o|$ (reversed for XAS, position data use the start window for the offset).
- `auto[E1:E2,E3:E4]`: means over energy windows (limits snapped to the step with FLOOR/CEILING): $o = \bar I_{[E_1,E_2]}$, $m = 1/|\bar I_{[E_3,E_4]} - o|$. `E1 = E2` → $o = 0$; `E3 = E4` → $m = 1$. Uses the calibrated BE/PE column of the second data block.
- `automax`: $o$ = end point (PES) or first point (XAS), $m = 1/(I_\mathrm{max} - o)$.
- `autowf`: $o$ = the lower of the two end points, $m = 1/(I_\mathrm{max} - o)$ (for secondary-electron cut-offs).
- `auto{E}`: charging calibration: the charging cell is set to 0, then $\mathrm{Char} = BE(I_\mathrm{max}) - E$ (default $E = 284.6$ eV), so the maximum moves to $E$. Row 2 is used instead of row 4 for `PE shifts` sheets.
- `auto'v'`: sets the charging cell of every spectrum to $v$.
- `autop`: repeats the last stored `auto` command (row 40, `para+11`).
- `offsetW`: waterfall plot: $o_{dt} \leftarrow o_{dt} - dt\cdot W/m_{dt}$, where W adds to the previous waterfall step stored in row 40, `para+13`.

Stores the command, then on a Graph sheet sets A1 to `Grating`, `strErr = "end"` and calls `offsetmultiple`; on a `Cmp_` sheet clears A1 and ends.

**Example:** Three Ti 2p spectra: `auto[450:452,470:472]` sets each pre-peak background to 0 and the post-edge level to 1. `auto{284.8}` shifts every spectrum so its C 1s maximum is at 284.8 eV.

**References:** —

**Things to know:**
- A window that does not overlap the data stops with `errAS1` … `errAS8` and a message showing the spectrum and command.
- `autowf` compares column 3 of the first spectrum for every `dt` (not the current block) when choosing the lower end.
- v9.07: `maxV` is a Double, so the search for the maximum row matches Double cell values exactly.
- std/pub: the energy-window branch treats only `pe` (not every `p...`) data as XAS; otherwise identical.

### `GetCalibrate`

**Signature:** `Sub GetCalibrate(ByRef strElem As String, strBGC As String, iniNumPeak As Integer)`  
**Tiers:** std · adv  
**Called by / how to trigger:** Type `cali` in A1 of a Graph sheet and press Ctrl+Q (`SheetNameAnalysis`):
- `cali` → C 1s, Shirley BG, 1 peak.
- `calip` → C 1s, polynomial BG.
- `cali3` / `cali4` → C 1s with 3 / 4 components.
- If the element cell (`Cells(51, para+9)`) starts with `Au`, Au 4f is used instead (2 peaks).
- If B10 = `+shift` (EELS), the elastic peak is used (`"El"`).

`debugAll` also calls it with `("C","sh",3)` or `("Au","sh",2)`.

**What it does:** Fits the reference peak on the matching `Fit_` sheet and writes the charging correction to the Graph sheet, so that C 1s is at 284.6 eV (or Au 4f7/2 at 84.0 eV, or the elastic peak at 0 eV shift).

**How it works:**
1. Reference values: C → $BE_{ref}$ = 284.6 eV, critical FWHM 1.8 eV; Au → 84 eV, 2.8 eV; El → 0, 0.7 eV. Solver FWHM limits are 0.5–3 eV.
2. On `Fit_<data>`: A1 = BG type (`sh`/`po`), B1 = `ABG`. It finds the intensity maximum and the minima on each side and puts their BE into B16/B17 (fit range).
3. It aborts (A1 of the Graph sheet reset to `Grating`) if:
   - the peak is at the edge of the data;
   - the 5-point average at the peak is within 1 % of that at the low-BE minimum (no peak);
   - the range is narrower than 3 eV.
4. Loop of up to 3 refits (`CLAM2` with `testMacro = "debug"`):
   - if FWHM ≤ 0.6 or |BE − ref| > 5 eV, it re-seeds BE at the maximum, sets FWHM = crFWHM, and switches to polynomial BG over the full range;
   - for C with 3 or 4 peaks, it sets up C–C, C–O, C=O (and C–M at 282 eV) with BE offsets `[ 1.9; 3.9]`;
   - if χ² (B26) < 5, it stops;
   - if FWHM > crFWHM, it adds `iniNumPeak` peaks and caps the FWHM.
5. Correction: $Char_{new} = Char_{old} + (BE_{fit} - BE_{ref})$, written to Graph B4. For El: $shift_{new} = shift_{old} + (0 - BE_{fit})$, written to B2. The element is added to `ElemX`, then `CLAM2` runs once more to rebuild the Graph sheet; the loop repeats once so that the Fit sheet is refitted with the new Char.

**Example:** On `Graph_sample`, type `cali` in A1 and press Ctrl+Q. B4 (Char) changes, for example from 0 to 1.23 eV, and the C 1s fit is redone at 284.6 eV.

**References:** —

**Things to know:**
- In std the signature has no `iniNumPeak` (fixed at 1 for C and 2 for Au), the C critical FWHM is 2.8 eV, and there is no `El` (EELS) or 3/4-component C 1s mode. Only `cali`/`calip` exist there.
- It needs an existing `Fit_` sheet with data from row 31, and it calls `CLAM2` recursively.
- The check whether the element is already in `ElemX` uses `Filter` on a one-element array, so it is a substring match.
- In v9.07 `maxv` became a Double (CHANGELOG).

---

---

## Comparison & normalization

### `GetCompare`

**Signature:** `Sub GetCompare()`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** `TargetDataAnalysis` when `comp` is typed in row 1 of a Graph sheet (D1, or G1, J1 … to insert at a later position) and Ctrl+Q is pressed; also for `cked`, `ckedip` and `geha` in A1.

**What it does:** Adds spectra from other processed workbooks to the current Graph sheet so they can be overlaid, offset and normalised.

**How it works:**
1. Builds the mode string `results` passed to `EachComp`: `,Pe,Ab,De,,1,` (XAS), `,Pe,Sh,Ab,,1,` (grating/PD scan), `,Ke,Be,In,,2,` or `,Be,Sh,In,,2,` (XPS), `,Ke,Ae,De,,3,` (AES), `,Po,Sh,Ab,,4,` (position data), `,Po,Pn,Pp,,5,` (RGA), followed by a marker code (2 = data only, 3 = AES, 4 = with XPS/AES lines, 5 = with chemical shifts).
2. File choice:
   - `cked...`: the gold C K-edge reference in `<database>\Gold_CK\` matching the sheet suffix `_Is`, `_Ip` or `_If` (wildcard `Dir`, Mac and Windows).
   - `geha...`: the workbook of the next harmonic in the same folder (`..._N` → `..._N+1.xlsx`).
   - otherwise a multi-select `.xlsx` dialog.
3. Refuses if the number of spectra would exceed `para/3`. Calls `EachComp` under manual calculation, which copies each file's Graph data into the next 3-column block. Then `offsetmultiple` rescales the charts, and the total count is stored in row 45, `para+10`.
4. `cked`: sets A1 to `norm`, zooms the Ip chart to 283–286 eV / 40–120, and calls `SheetNameAnalysis` again so the spectrum is normalised by the gold reference. `geha`: sets `norm` likewise. Otherwise rebuilds legends from the `samples` sheet (`CombineLegend`) and calls `GetOut`.

**Example:** On `Graph_A_C1s` type `comp` in D1, Ctrl+Q, select `B_C1s.xlsx` and `C_C1s.xlsx`: three C 1s spectra appear in the same chart; then `auto` in A1 normalises them.

**References:** —

**Things to know:**
- The `geha` file-name check (`fName = vbNullString`) can never be true, so a missing next-harmonic file is only reported later by `EachComp`.
- Comparison files are opened hidden and closed unsaved by `EachComp`.
- std: no `geha`; legends are combined before the `cked` branch; Ip zoom 25–75. pub: no `cked`/`geha` at all, only the file dialog.

### `EachComp`

**Signature:** `Sub EachComp(ByRef OpenFileName As Variant, strAna As String, fcmp As Variant, sBG As Variant, cmp As Integer, ncmp As Integer, ncomp)`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** Called by `GetCompare` (the user types `comp` in the top cell of the next free 3-column block, e.g. D1, of a `Graph_` sheet), by `FitAnalysis` (`ana` in D1 of a `Fit_` sheet; called twice) and by `FitRatioAnalysis` (`ana` in A1 of an `Ana_` sheet).

**What it does:** Opens each workbook the user selected, finds the matching Graph, Fit or Ana sheet in it, and copies its spectrum or fit results into the current workbook. For spectrum comparison it also adds the data as a new series on the active graph, with an offset/multiplier row and the energy formulas for the axis mode.

**How it works:**
- **Inputs.** `OpenFileName` is the list of full paths from the file dialog. `strAna` is the mode: `"FitAnalysis"`, `"FitRatioAnalysis"`, `"FitComp"`, `"Graph_Norm"`, `"Graph_Edge"`, `"Graph_Extr"` or a plain graph comparison. `fcmp` and `sBG` are 2-D arrays (`C3`, `C4`) that receive peak parameters and BG names. `cmp` is the first comparison slot to fill, and `ncomp` is the number of comparisons already on the graph. `ncmp` returns the slot index after the last one filled. `strl(0..6)` is rebuilt from the global CSV string `results`; `strl(5)` holds the x-axis mode of the caller.
- **Opening.** A path equal to `ActiveWorkbook.FullName` is skipped. A workbook that is not open is opened, all of its windows are made visible (hidden ones are added to `compRepairList`), it is activated, a reference `wbTarget` is captured, and then `wbTarget.Windows(1).Visible = False` hides it so it does not flash on screen. A workbook that is already open is only activated, and `j = 1` marks it as "do not close".
- **Sheet-name resolution.** The data name is the file name without `.xlsx`. If that sheet is missing, characters are removed from the end until a `Graph_<name>` sheet exists. If the name becomes empty, the routine searches backwards for any `Graph_` sheet. The expected sheet is `Fit_`/`Fit_Norm_`/`Fit_Edge_`/`Ana_` (fit modes) or `Graph_`/`Graph_Norm_`/`Graph_Edge_`/`Graph_Edge_Norm_` (graph modes). If that sheet is missing, any sheet with the right prefix whose data sheet also exists is used.
- **Axis-mode check.** A file is skipped if its A2 label does not match the caller's mode: `strl(5)` = 1 "PE shifts", 2 "PE", 3 "KE shifts", 4 "Shifts", 5 "x offset".
- **Version check.** On a Graph sheet, the version cell next to the `Ver.` label in row 40 must be ≥ 6.56, and > 8.05 for fit modes. Otherwise a message box appears and `End` stops all macros. `numData` is read from row 41.
- **FitAnalysis.** Peaks are matched by name (row 1 of the Fit sheet). For each matched peak it copies BE and FWHM. For the area it copies T.I./S.I./N.I. Area (trapezoid integrals) when T.I. Area > 0, otherwise P./S./N. Area. Blocks are spaced `spacer + UBound(OpenFileName)` rows apart. It also writes the file name, sheet name, peak count and the A1:C1 BG description.
- **FitRatioAnalysis.** Copies whole parameter blocks (BE, P/S/N Area, FWHM) from another `Ana_` sheet next to the existing ones, with no peak-name matching, and concatenates the BG names into `C4`.
- **FitComp.** Copies the energy and BG-subtracted intensity columns (columns 1 and 4 from row `20+sftfit`) into the `sheetAna` columns `4+3n...`. The labels depend on BE, PE (adds a derivative column with `Differ`) or ME mode.
- **Graph comparison.** Copies `A2:C(10+numData)` into columns `4+3n...6+3n` of the graph sheet. It writes the file name in row 1, sets `Offset/multp` = 0 / 1 in row 9, and replaces a PE typed as 1468.8 with 1486.6. It then writes R1C1 formulas for the plotted block (rows `10+imax` onward, `imax = numData+10`):
  - BE from KE: $BE = PE - WF - Char - KE$ (`=R2C - R3C - R4C - RC[-1]`)
  - BE data: $BE' = BE + Char$
  - plotted intensity: $(I - \text{offset}) \times \text{mult}$
  - for derivative (`De`) and absorption (`Ab`) modes, x is shifted by the shift value in row 2

  For the beamline undulator rows, a gap or first-harmonic formula is written using the globals `gamma`, `lambda`, `A0`, `a1`, `a2`. The series is added to chart 1, and to chart 2 if there is one (KE/derivative plots). The routine pads with `NewSeries` until index `p` exists, colours header cells with the series colour, and writes labels such as `Ke`/`Be`/`In` + `Norm_`/`Edge_`/`Extr_` + name.
- **Closing.** Every exit goes through `CloseCompWorkbook`, so a workbook this routine opened is closed without saving.

**Example:** On `Graph_C1s`, type `comp` in D1 and select two other `.xlsx` files. Columns D:F and G:I receive their spectra, and two new lines appear on the graph, named after the files.

**References:** —

**Things to know:**
- Uses `End` (stops all running VBA) for an obsolete version or a missing `Ver.` label. A batch run stops there.
- The `Ana_` branch tests `StrComp(mid$(strCpa, 1, 9), "Ana_", 1)`. This compares 9 characters with a 4-character string, so it is True only for very short names, and the `Parameters`-column search in that branch is effectively dead.
- The `Err.Number > 0` check after `Workbooks.Open` runs with `On Error GoTo 0`, so it never fires. An open error raises a normal runtime error instead.
- The version test compares a 4-character string with a number (`mid$(...,1,4) <= 8.05`), so it relies on VBA type coercion.
- v9.07: `imax` changed to Long; windows are hidden through `wbTarget`; comparison files are closed unsaved. v9.08 adds the `ns = 1` bail-out, which fixes a runtime error 5 when no `Graph_` sheet was found.
- **Tier differences.** Only adv handles `Graph_Edge_Norm_` sheets and includes the file name in the "no parameters" message. In std/pub, FitAnalysis writes 0 instead of P./S./N. Area when T.I. Area is not positive, and FitComp writes 0 instead of `pe` as the shift in BE/ME mode. pub also uses different FitComp header colours.

### `GetNormalize`

**Signature:** `Sub GetNormalize()`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** On a Graph sheet, type in A1 and press Ctrl+Q:
- `norm` / `diff`: needs exactly one comparison spectrum added with `comp`.
- `edge` / `extr`.
- `lcmb` (adv only): needs two or more comparison spectra.

Called from `SheetNameAnalysis`; `cked`/`ckedip` paths reuse it.

**What it does:** Builds a derived spectrum on the Graph sheet and copies it as values into a new sheet `Norm_`, `Diff_`, `Edge_`, `Extr_` or `Lcmb_<data>`, which can then be analysed like raw data.
- `norm`/`diff`: divides the base spectrum by, or subtracts, the comparison spectrum.
- `edge`: XAS pre-/post-edge normalisation.
- `extr`: linear extrapolation of a secondary-electron cutoff or VBM (UPS/XPS) onset.
- `lcmb`: linear-combination fit of reference spectra.

**How it works:**
- **norm/diff** (`ncomp` = 1): each base point $E_q$ is matched to a comparison point within ±step/2 of the comparison step; if none matches and that step is finer, ±step/2 of the base step is used. The result $y_1/y_2$ (or $y_1-y_2$; `NaN` if $y_2 = 0$) is written as the 3rd data set (columns G–I), with an offset/multiplier block and formulas $(y-\text{off})\cdot\text{multi}$, and plotted.
- **lcmb** (adv): for references $S_p$ (comparison slots 1..n) on the common energy range (E5/E6 of the block, defaults to the overlap; all steps must be equal or the macro ends), the fit is $F(E)=\sum_p w_p S_p(E)$. Solver (`SolverSetupEF`, GRG) minimises
  $$\chi^{2*}=\frac{\sum (O-F)^2}{(N-n)\sum O}$$
  over the weights $w_p \ge 0$ (bold = fixed). Shown: Ratio % = $100\,w_p/\sum w$, and R-factor = $\sum(O-F)^2/\sum O^2$.
- **edge/extr**: output goes to slot `n` = `ncomp` + 1.
  - Ranges: pre- and post-edge ranges (E2:E3 and F2:F3) are taken from the cells if numeric; otherwise they are set automatically (XAS: first 10 % and last 40 % of the PE range).
  - adv auto-ranges for `extr` on PES data:
    - EELS: 1.5–1.9 / 2.5–2.9 eV.
    - VB/EF when the data end below 0 eV: fixed windows.
    - 10 %-of-max threshold search for a VBM.
    - Cutoff mode for a secondary-electron cutoff.
  - Each side is a cubic $a_0+a_1E+a_2E^2+a_3E^3$. By default only $a_0, a_1$ are free ($a_2, a_3$ are bold = 0). It is fitted with Solver to minimise the mean of $(y-P)^2/y$ over the range.
  - edge output: $\mu_{norm}=(y-P_{pre})/(P_{post}-P_{pre})$.
  - extr: the two curves are reduced to straight lines through their end points ("Baseline" and "Cutoff", $a_0$, $a_1$). The onset is their intersection, $E_{on}=(a_{0,c}-a_{0,b})/(a_{1,b}-a_{1,c})$.
- Finally it sets `strErr = "end"`. The pasted sheet gets A1 = `BE/eV` or `PE/eV`.

**Example:** Graph sheet of an Au 4f/UPS spectrum: type `extr` in A1 and press Ctrl+Q. The Baseline and Cutoff lines appear, and the onset in eV is shown in the cell labelled `Onset`. For XAS, type `edge`, adjust E2:F3, and press Ctrl+Q again.

**References:** —

**Things to know:**
- **lcmb tiers:** std/pub contain the `lcmb` branch, but nothing calls it there (no `lcmb` dispatch), so it is effectively adv-only.
- **Tier differences:** std/pub detect XAS by `pe` (two characters) rather than `p`, have no EELS/VB/EF auto-ranges and no EELS y-max = 2000, and in Cutoff mode set `iniRow1 = iniRow2 + 1.5` without clamping.
- **Fallbacks:** since v9.05 the edge/extr range search widens or clamps instead of `MsgBox` + `End`. The cutoff end now steps one full data step (v9.0x fix).
- **Fixed columns:** the edge/extr formulas use fixed cells (R5C5..R8C6 for coefficients, R9C2/R9C3 for offset/multiplier, RC5/RC6 for the curves), which are only correct for slot n = 1. With comparison spectra already present (`ncomp` ≥ 1), check the result.
- Each run replaces the target sheet.

---

### `CombineLegend`

**Signature:** `Sub CombineLegend() ' no k is used because from GetCompare Sub`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** Type `leg` in A1 of a Graph or Cmp sheet and press Ctrl+Q. `GetCompare` also calls it after spectra are added, when a `samples` sheet exists (with `results = "n<ncmp>c<cmp>"`).

**What it does:** Creates or updates the `samples` sheet (one row per spectrum: name, file, PE, cutoff, WF, C 1s, Char, UpChar) and uses it to set the legend names of the compared spectra. Where the conditions are met, it also writes the corrected charge or PE shift back to the Graph sheet.

**How it works:**
- Finds the parameter column `para` from the `Ver.` marker in row 40 (it ends with a message if none is found).
- New `samples` sheet: columns No., Name ("no.k"), Sep. (`: `), File name, PE, Cutoff (0), WF $= PE - \text{Cutoff}$, C1s $= 289.58 - WF$, Char, and UpChar:
  - XPS: $Char - (C1s - 284.6)$.
  - XAS ("PE shifts" rows): PE < 350 → $Char$; grating 1200 → $Char\cdot(PE-284.6)\cdot0.012351-(1+(PE-284.6)\cdot0.0048)$; grating 2400 → $Char-(PE-531)\cdot0.025$.
- Existing sheet: rows are added for new comparisons (or rows `kcur+1..icur` when called from `GetCompare`).
- Then for each comparison n: Graph row 1 = "Name: File". If UpChar is set, it is copied into the PE shift (row 2) or Char (row 4) of that slot. The first series of every chart is renamed after row 2 of `samples`.
- A1 is reset to `Grating` (Graph sheets) or cleared.

**Example:** After adding three spectra with `comp`, type `leg` in A1. Edit the names in `samples!B2:B5`, then run `leg` again so that the legends read "Pristine: 230101_C1s.xlsx" and so on.

**References:** —

**Things to know:**
- The conditions `300 < x < 600` and `280 < x < 300` are chained comparisons that are always True (CHANGELOG v9.07 §4), so in practice only the grating (1200/2400) and other conditions decide.
- The block for the base spectrum reuses the loop variable `n` (= `ncomp` after the loop) instead of 0 when it reads row 2 of the target.
- std uses `< 300` instead of `< 350` and has no write-back of UpChar.
- pub has no PE/Cutoff/WF/C1s/Char columns; it builds the names from the existing legend text instead.

---

---

## Background functions

### `ShirleyIteratedBG`

**Signature:** `Sub ShirleyIteratedBG()`  
**Tiers:** adv  
**Called by / how to trigger:** `FitCurve`, when A1 = `sh` and B1 = `it` ("Shirley Iterated BG" in the quick reference).

**What it does:** Builds a Shirley background from live worksheet formulas and lets Excel Solver find the Shirley scale factor. The factor is then refined in an outer loop. The code itself labels this mode "slow".

**How it works:**
- **Header.** A1:C1 = "Shirley | Iterated | BG". B2 = tolerance, B3 = initial A, B4 = final A, B5 = iteration count, B6 = trial A.
- **Start values (new sheet, CW8 = 0).** $A_0 = 0.1\,|I_s - I_e| / \int I\,dE$ (trapezoid over `startR:endR`), and tolerance = 0.01·A₀.
- **Formulas.** Column CT (98) holds the normalised x, $x_n = (2E - E_s - E_e)/(E_e - E_s)$. Column C starts as the end intensity. For BE data, row by row from the high-KE end:
  - column CU: $d_i = I_i - B_i$ (`=RC2-RC3`)
  - column CW: $B'_i = I_{end} + A \sum_{j=i}^{end} d_j$

  For XAS ("Ab") the sum runs from `startR` upward.
- **Residual.** Column CV holds $(I - B')^2/I$, or $(I - B')^2$ when dblMin ≤ 0. With "absolute" in CW11 it holds $|I - B'|/I$ or $|I - B'|$. B11 (`6+sftfit2`) is the mean of CV, or the mean of the first and last `ns` points.
- **Solver.** Minimises B11 by changing B4 with $-1 \le A \le 1$. The result in CW is copied as values into column C.
- **Outer loop.** If $|A_{new} - A_{old}| >$ tolerance and fewer than 20 iterations have run, A is multiplied by $1 + 0.25\,(I_{s} - B_{s})/I_{s}$ (at the start point for BE, the end point for XAS) and the loop repeats.

**Example:** On `Fit_C1s` type `sh` in A1 and `it` in B1, then run the fit. Column C holds the Shirley BG, and B4 shows the final A.

**References:** D. A. Shirley, Phys. Rev. B 5, 4709 (1972), doi:10.1103/PhysRevB.5.4709.

**Things to know:**
- It writes one formula per row inside the loop and calls Solver on every pass, so it is slow on large ranges.
- The 20-iteration cap reads B5, which is incremented by this loop.
- adv only.

### `ShirleyActiveSetup`

**Signature:** `Sub ShirleyActiveSetup()    ' simultaneous mode`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** `FitCurve`, after `SolverOk`, for active-BG ("ABG") modes: A1 = Shirley with B1 = `ABG` or `Peak` (adv), A1 = Polynominal with B1 = Shirley and C1 = `ABG`, or A1 = Slope with C1 = `ABG`.

**What it does:** Sets up the "active" Shirley background. The BG is written as a formula of the fitted peak sum, so Solver adjusts the BG end-point intensities at the same time as the peak parameters.

**How it works:**
- **First call (CW8 = 0, `fileNum` = 1).** Appends "/I_start", "/I_end", "/Sf. eV-1" and "/% Sf varied" to the A2:A5 labels. Sets C2 = I(startR) and C3 = I(endR) unless they are bold. C4 = `SVSC_sFormula`, the SVSC parameter $s = |C_2 - C_3|/(\Delta E\,|\sum P|)$ in eV⁻¹. C5 = 40 (% allowed variation).
- **BG formula in column C.** Built in an array and written in one `FormulaR1C1` assignment. With $P$ = peak-sum column `5+j`:
  - `sh` (BE data): $B(E_k) = C_3 + (C_2 - C_3)\,\dfrac{\sum_{i=k}^{end} P_i}{\sum_{start}^{end} P_i}$. For XAS ("Ab") $B(E_k) = C_2 + (C_3 - C_2)\sum_{start}^{k} P/\sum P$. This ratio form equals the SVSC kernel $I_\mathrm{lo} + s\,\Delta E\sum_{E' \le E} P(E')$.
  - `po` (adv): $B = w\cdot B_{Shirley} + (1-w)(a_0 + a_1x_n + a_2x_n^2 + a_3x_n^3)$, with $w$ = B6, $a_0..a_3$ = B7:B10, $x_n$ = column CT.
  - `sl` (adv, Slope Shirley): column CU (99) holds the Shirley step $S_k = (C_2 - C_3)\sum_{i=k}^{end}P_i/\sum P$ (zero at the low-energy end), and $B = C_3 + B_8\,(S_k - S_{end}) + (1 - B_8)\,S_{start}\sum_{i=k}^{end} S_i/\sum S$. In "Ab" mode C2 and C3 change places and the sums run from the start.
- **Solver constraints.** C2 and C3 are fixed if bold. Otherwise C2 is bounded to ±C5 % around I(startR) and C3 to ±C5 % around I(endR), in BE and "Ab" alike. Then $s \ge 0$ is added as a cell link: C2 ≥ C3 for BE data, C3 ≥ C2 in "Ab". C4 and C5 are held fixed.
- **Objective.** Writes the BG-fit objective in B11.

**Example:** Type `sh` in A1 and `ABG` in B1, then run the fit. C2 and C3 hold the active-BG end intensities that Solver varies together with the peaks; C4 shows $s$ in eV⁻¹.

**References:** A. Herrera-Gomez et al., J. Phys. Chem. C 129, 22624 (2025), eq 3. Active background approach of A. Herrera-Gomez (old guide: doi:10.1384/jsa.22.155). Shirley, Phys. Rev. B 5, 4709 (1972).

**Things to know:**
- The s ≥ 0 constraint is left out when both C2 and C3 are bold, or when the ±C5 % limits leave no room for it (then a spectrum that slopes the other way still fits).
- The limit for C3 ≥ C2 (or C2 ≥ C3) is passed as the cell text `$C$3` (or `$C$2`), which Solver keeps as a live reference.
- C4 is a derived value that is rewritten after every fit by `GetOutFit`; in the Solver model it is held fixed.
- v9.07 writes each column with one array assignment, which is much faster on Mac Excel.
- 9.09: C4 = $|C_2 - C_3|/(\Delta E\,|\sum P|)$ (was $|B_2 - B_3|/|B_{16} - B_{17}|$); the "Ab" limits are no longer swapped (9.08 bounded C2 around I(endR) and C3 around I(startR)); the slope base level is C3/C2 instead of B6.
- 9.10: s ≥ 0 constraint added.
- std and pub support only the plain Shirley branch, and always force B1 = "ABG" and clear C1 on the first call. The `po` and `sl` branches are adv only. For Peak-Shirley (B1 = `Peak`, adv) this routine sets the C2/C3 limits and C4, and `FitCurve` then replaces column C with the per-peak sum.

### `ShirleyActiveBG`

**Signature:** `Sub ShirleyActiveBG()    ' this is pseudo shirley BG to approximate BG from point next to it`  
**Tiers:** adv  
**Called by / how to trigger:** `FitCurve` (iterative active-Shirley branch, `strBG1 = "sh"` with `strBG2 = "ab"` or `"pe"`). In v9.11 that call comes after an unconditional `GoTo ExitIter`, so it is never reached.

**What it does:** Iterative active Shirley. After a peak fit, it re-optimises only the two BG end intensities against the current peak model.

**How it works:**
- On a new sheet it labels A7:A10 (I_start, I_end, Scattering factor, % of I range) and sets B7/B8 from the data end points, B9 = |B7−B8| and B10 = 40.
- Writes $B(E_k) = I_{end} + (I_{start} - I_{end})\sum_{k}^{end}P / \sum_{start}^{end}P$ in column C, with $P$ = peak-sum column `5+j`.
- Runs Solver on the chi² cell `9+sftfit2` by changing B7:B8, bounded to ±B10 % (bold cells fixed).

**Example:** —

**References:** Active background (old guide: doi:10.1384/jsa.22.155).

**Things to know:** Effectively unreachable in v9.11. `FitCurve` uses the simultaneous mode (`ShirleyActiveSetup`) instead.

### `ShirleyVirtualBG`

**Signature:** `Sub ShirleyVirtualBG()    ' this is pseudo shirley BG to approximate BG from point next to it`  
**Tiers:** adv  
**Called by / how to trigger:** `FitCurve`, when A1 = `sh` and B1 = `vi` ("Shirley Virtual BG"; C1 = `ab` or `bg`).

**What it does:** A fast "virtual" Shirley background. The step at each point is built from the intensity of the previous point, so no Shirley iteration is needed. Solver adjusts the scale factor so that the BG meets the data at the far end.

**How it works:**
- **Setup.** Labels: Tolerance, Initial k, Final k, Initial A. On a new sheet: tolerance = 1e-4, and B5 (initial A) = I(startR) for XAS or I(endR) for BE. B3 is clamped to 0.001 when it is outside (1e-4, 0.1). B4 = B3.
- **Formulas, BG mode (BE data, from the end).** Column CU: $d_{end} = |I_{end} - I_{end}| = 0$ and $d_k = |I_{k+1} - B_{k+1}|$. Column C: $B_k = I_{end} + k_S\,(d_k + \sum_{i=k}^{end} d_i)$, with $k_S$ = B4.
- **ABG mode.** Uses B5 as the anchor instead of $I_{end}$. B5 is varied (≥ 0) and B2/B3 are held fixed.
- **Solver.** The objective (B11) is the single-point residual at the far end, $(I - B)^2/I$ (at `startR` for BE, `endR` for XAS). Solver varies B4 in [−1, 1]. Column CV still receives the per-point residuals.

**Example:** Type `sh` in A1 and `vi` in B1, then run the fit.

**References:** Old guide ("Virtual Shirley's algorithm"): Shirley 1972; A. Proctor and P. M. A. Sherwood, Anal. Chem. 54, 13 (1982), doi:10.1021/ac00238a008; J. Végh, J. Electron Spectrosc. Relat. Phenom. 151, 159 (2006).

**Things to know:**
- The `SolverOk` call has no `engine:=modeEng`, so it uses Solver's current or default engine.
- The objective ignores all points except the far end, so the result depends strongly on noise at that single point.
- adv only.

### `ShirleyTougaardBG`

**Signature:** `Sub ShirleyTougaardBG()`  
**Tiers:** adv  
**Called by / how to trigger:** `FitCurve`, when A1 = `sh` and B1 = `to`.

**What it does:** Mixes a Shirley background, a Tougaard background and a cubic polynomial baseline. Solver finds the mixing ratios and the polynomial coefficients.

**How it works:**
- **Labels.** A2:A10 = Tol/B, Max it/C, Final k sum/D, Iteration, Ratio S/T, Baseline/r P, 1st/2nd/3rd poly.
- **Tougaard parameters.** C2 = B = 2866, C3 = C = 1643, C4 = D = 1, all in eV². $C'$ (`tCd`) = ±1 is parsed from a C3 label "C (C'=±1)", default +1. The defaults are written only for non-bold cells.
- **Other defaults (new sheet).** B2 = 1e-4, B3 = 100, B6 = 0.5 (Shirley weight), C6 = 0.5 (Tougaard weight), B7 = dblMin, C7 = 0.2 (poly weight). B8:B10 are reset to 0 if larger than B7. On a new sheet C7:C10 are bolded and set to 0, which fixes them.
- **Components.**
  - $S$ = `ShirleyIteration(B2, B3, E, I, mode)` → column CU (99)
  - $T$ = `TougaardIteration(E, I, 1e-5, 100, B, C, C', D, mode)` → column CX (102)
- **BG formula (BE data, anchored at endR).**

$$B = w_S\,(S - S_{end}) + w_T\,(T - T_{end}) + r_P\,(b_0 + b_1x_n + b_2x_n^2 + b_3x_n^3)$$

  where $w_S$ = B6, $w_T$ = C6, $r_P$ = C7, $b_0..b_3$ = B7:B10.
- **Solver.** Minimises the B11 objective (squares or absolute, as in `ShirleyBG`) over B6:C10. Constraints: $0 \le w_S, w_T, r_P \le 1$; $b_1 \le b_0$, $b_2 \le b_1$, $b_3 \le b_2$; bold cells fixed.

**Example:** Type `sh` in A1 and `to` in B1, then run the fit. B6 and C6 give the fitted Shirley and Tougaard weights.

**References:** Shirley 1972; S. Tougaard, Surf. Interface Anal. 25, 137 (1997).

**Things to know:**
- B4/B5 receive the globals `A0` (last Tougaard B, because `TougaardIteration` runs after `ShirleyIteration`) and `k`. They are not the Shirley k-sum the label suggests.
- With bold C7:C10 = 0 on a new sheet, the polynomial part is off until the user un-bolds those cells.
- adv only.

### `NarrowShirleyBG`

**Signature:** `Sub NarrowShirleyBG()`  
**Tiers:** adv  
**Called by / how to trigger:** `FitCurve`, when A1 = `na` and B1 = `sh` ("Narrow Shirley"; C1 = `ab` or `bg`). With C1 = `ABG`, `FitCurve` then calls `NarrowShirleyActiveSetup`.

**What it does:** Builds the narrow-Shirley (NS) background of Herrera-Gomez et al. (2025): a Shirley step that rises over a window $T_w$ above each peak and then decays, plus a Tougaard term and a cubic polynomial. It sets up the parameters and, for a static fit or a new active fit, runs a background-only Solver pre-fit.

**How it works:**
- **Labels.** A2:A10 = Tol/B, Max it/C, Final k sum/D, Iteration bg + fit, s_NS eV-1/T ratio, Baseline/rP, 1st poly/Tw eV, 2nd poly/sd eV, 3rd poly/NS pks.
- **Parameters.** B6 = $s_\mathrm{NS}$ (eV⁻¹), C8 = $T_w$ (eV), C9 = $s_d$ (eV), C10 = number of leading peaks with an NS step (0 = all). C2:C4 = Tougaard B, C, D; C5 = norm; C6 = Tougaard ratio $r_T$; C7 = polynomial ratio $r_P$; B7:B10 = $b_0..b_3$. $C'$ = ±1 is read from a C3 label "C (C'=±1)", default +1.
- **Defaults.** New fit: B2 = 1e-4, B3 = 100. Non-bold cells: C2 = 2866 (an active refit keeps a fitted C2 > 0), C3 = 1643, C4 = 1, C5 = 1, C6 = 0.5, C7 = 0.2; $T_w$ and $s_d$ = range/5 on a new fit or when outside their limits; C10 = 0 if empty; B7 = data minimum on a new fit; B8:B10 reset to 0 when larger than B7.
- **Static P.** Column 99 = $P = \max(I - I_\mathrm{lo}, 0)$, the data above the low-energy-end level (endR for BE, startR for "Ab"). On a new fit $s_\mathrm{NS}$ starts at $0.5\,|I_\mathrm{start} - I_\mathrm{end}|/(\Delta E\sum P)$, or 0.05 if that is ≤ 0 or > 1.
- **Components.** Column 101 = `NS_Formula`; column 102 = raw-data Tougaard `TougaardIteration(E, I, 1e-5, 100, B, C, C', D, mode)`; B4 = final Tougaard B, B5 = iterations. Column 98 = $x$ normalised to −1…1.
- **BG formula (static).**

$$B = B_{\mathrm{NS}} + r_T\,\big[T_{\mathrm{raw}}(E) - T_{\mathrm{raw}}(E_{\min})\big] + r_P\,(b_0 + b_1x + b_2x^2 + b_3x^3)$$

  where $E_\mathrm{min}$ is the low-energy end of the range.
- **Pre-fit.** Objective B11 as in `ShirleyBG`. Unless this is an active refit (C1 = ABG and CW8 > 0), Solver minimises B11 over B6:C10 with `NS_AddBGConstraints`. In static mode the main fit then varies the peaks only.

**Example:** Type `na` in A1, `sh` in B1 and `ABG` in C1, set C10 to the number of photoemission peaks, then run the fit.

**References:** A. Herrera-Gomez et al., J. Phys. Chem. C 129, 22624 (2025), eqs 4–5; Tougaard, Surf. Interface Anal. 25, 137 (1997).

**Things to know:**
- Tw and sd need a window that extends past where the background stops rising. On a 20 eV window Tw ran to the range edge and sd to its lower limit (ΔE), which makes the NS an ordinary Shirley.
- In static mode the raw-data Tougaard already holds the whole step, so through $r_T$ it can take the step over from the NS. The active mode (9.10) uses the convolution Tougaard instead.
- C10 is a setting, not a fitted value: put satellites and plasmons last.
- `Range(B2:C10)` is recoloured.
- 9.09: rebuilt on Herrera-Gomez et al. (2025). 9.08 multiplied a Proctor–Sherwood Shirley of the raw data by an erf step at a fixed BE (C8 = inflection energy, C9 = step width).
- 9.10: in active mode the Tougaard is the convolution of the peaks (`NS_TougaardFormula`), C2 is fitted and an active refit keeps it.
- adv only.

### `ShirleyBG`

**Signature:** `Sub ShirleyBG() 'iteration mode`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** `FitCurve`. This is the default background. It runs when A1 = `sh` (B1 = `bg`, `ab` or `pe`), when A1 is not recognised, and in place of `ShirleyPeakBG` for B1 = `pe`. Shortcut Ctrl+Q runs the fit.

**What it does:** Calculates the standard iterative Shirley background (Proctor–Sherwood algorithm) between the fit range limits and writes it into column C. It then sets up the objective cell that measures how well the BG matches the data.

**How it works:**
- **B1 handling.**
  - starts with "a": B1 = "ABG", and the BG calculation is skipped. The active BG is built later by `ShirleyActiveSetup`.
  - starts with "p" (adv): B1 = "Peak", C1 = "ABG".
  - otherwise: B1 = "BG".
- **Defaults.** On a new sheet B2 = tolerance 1e-4 and B3 = max iteration 100.
- **Calculation.** Column C is first set to the anchor intensity. Then `ShirleyIteration(B2, B3, E, I, mode)` is written to column C. B4 = final k-sum (global `A0`) and B5 = iterations (global `k`).
- **Objective.** Column CV holds $(I - B)^2/I$, or $(I - B)^2$ if dblMin ≤ 0. In "absolute" mode it holds $|I - B|/I$ or $|I - B|$. B11 (`6+sftfit2`) is the mean over the range, or the mean of the first and last `ns` points.

**Example:** On `Fit_Fe2p` type `sh` in A1 and `bg` in B1, then press Ctrl+Q. Column C holds the Shirley BG, and column D (= B − C) holds the BG-subtracted data.

**References:** D. A. Shirley, Phys. Rev. B 5, 4709 (1972), doi:10.1103/PhysRevB.5.4709. A. Proctor and P. M. A. Sherwood, Anal. Chem. 54, 13 (1982), doi:10.1021/ac00238a008.

**Things to know:**
- If `ShirleyIteration` fails, the B4/B5 values are stale. `ShirleyIteration` returns the last iterate after `maxit` without signalling non-convergence.
- std and pub have no "Peak" option, always clear C1, label B5 "Iteration bg", and support only the squares objective (no "absolute" option).

### `ShirleyIteration`

**Signature:** `Function ShirleyIteration(Tol As Single, maxit As Integer, C1 As Variant, C2 As Variant, mode As String) As Variant`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** Helper called by `ShirleyBG`, `ShirleyTougaardBG`, `SlopeShirleyBG` and `PolynominalShirleyBG` (std/pub: `ShirleyBG` and `PolynominalShirleyBG`).

**What it does:** Computes an iterative Shirley background for an energy array `C1` and an intensity array `C2` (both n×1, 1-based). It returns the background as an n×1 array.

**How it works:** This is the Proctor–Sherwood form of the Shirley iteration.
- **Anchors.** BE data (`mode` ≠ "Ab"): base $= I_p$ (last row, low-BE/high-KE end) and end $= I_1$. XAS ("Ab"): the other way round.
- **Each iteration** (trapezoid integration over the energy grid):

$$k = \frac{I_{end} - I_{base}}{\int (I - I_{base} - B)\,dE},\qquad B_{new}(E) = k\int_{E}^{E_{base}}\big(I - I_{base} - B\big)\,dE'$$

- **Convergence.** Stops when $\tfrac1p\left|\sum (B_{new} - B)\right| <$ Tol, or when `maxit` is reached. Returns $B_{new} + I_{base}$. The global `A0` = k (only on convergence) and the global `k` = iteration count.

**Example:** `Range("C31:C230") = ShirleyIteration(0.0001, 100, Range("A31:A230").Value, Range("B31:B230").Value, "In")`

**References:** A. Proctor and P. M. A. Sherwood, Anal. Chem. 54, 13 (1982), doi:10.1021/ac00238a008. D. A. Shirley, Phys. Rev. B 5, 4709 (1972).

**Things to know:**
- The starting guess is $B = I_{base}$ rather than 0, so the first integrand is $I - 2I_{base}$. It converges to the same fixed point.
- It uses and modifies the globals `p`, `k`, `n`, `q`, `A0`. Callers read `k` and `A0` afterwards.
- If `maxit` is reached, `A0` is not updated and no error is raised.
- If the integral is 0, k is left at 0 and the BG is flat.
- v9.07 changed the inner sum to a running sum (O(p) instead of O(p²)) with bit-identical results.
- std and pub still contain active `Debug.Print` lines, one per iteration, which slow down long runs.

### `SlopeShirleyBG`

**Signature:** `Sub SlopeShirleyBG()`  
**Tiers:** adv  
**Called by / how to trigger:** `FitCurve`, when A1 = `sl` ("Slope Shirley BG", B1 = `sh`, C1 = `ab` or `bg`). With C1 = `ABG`, `FitCurve` also calls `ShirleyActiveSetup` (`sl` branch).

**What it does:** A "slope" background. The Shirley step is combined with its running sum (the slope term), so the BG can keep rising on the high-BE side of the peak. B8 sets the share of the Shirley part.

**How it works:**
- **Labels and defaults.** For BG mode the labels are Tolerance, Max iteration, Final k sum, Iteration bg + fit and baseline. A7 = "k_slope eV-2" (ABG) or "k_slope (not used)" (BG), A8 = k_shirley. On a new fit: B2 = 1e-4, B3 = 100, B6 (baseline) = the data at the low-energy end, B7 = 1, B8 = 1.
- **Shirley component.** $S$ = `ShirleyIteration(...)`, minus its value at the low-energy end, is written to column CU (99), so the step is zero there. B4 = k-sum, B5 = iterations.
- **BG formula (BE data).**

$$B_k = b + k_{sh}\,S_k + (1 - k_{sh})\,S_{start}\,\frac{\sum_{i=k}^{end} S_i}{\sum_{start}^{end} S_i}$$

  with $b$ = B6 and $k_{sh}$ = B8. "Ab" mode uses the same model with the sums running from the start and $S_{end}$ as the height.
- **Pre-fit.** Minimises the B11 objective (see `ShirleyBG`) over B6:B8 with $0 \le k_{sh} \le 1$; B7 is fixed, bold cells are fixed. In active mode it runs only on a new fit (CW8 = 0), so a refit keeps the previous B8.
- **Active mode.** `ShirleyActiveSetup` replaces the formulas: the step is built from the fitted peaks, the base level is C3 (BE) or C2 ("Ab") instead of B6, and the main fit varies C2, C3 and B8 with B2:B7 fixed. After the fit `GetOutFit` writes $k_\mathrm{slope}$ (eV⁻²) in B7 (`SlopeK_Formula`) and the Shirley-part $s$ = B8 × $s$ in C4.

**Example:** Type `sl` in A1, `sh` in B1 and `ABG` in C1, then run the fit. B8 shows the Shirley fraction and B7 the slope strength in eV⁻².

**References:** A. Herrera-Gomez et al., "The slope-background for the near-peak regimen of photoemission spectra", J. Electron Spectrosc. Relat. Phenom. 189, 76 (2013), doi:10.1016/j.elspec.2013.07.006. A. Herrera-Gomez et al., J. Phys. Chem. C 129, 22624 (2025). AAnalyzer notes (http://rdataa.com/aanalyzer/aanaWhySB.htm).

**Things to know:**
- B7 is not used by any static formula; in ABG mode it only displays the derived $k_\mathrm{slope}$.
- The labels A2:A6 are written only in BG mode, not in ABG mode.
- 9.09: column 99 holds the Shirley step only (9.08 kept the data level in it, so the slope term gained a straight ramp); BE and "Ab" use the same model (9.08 used B7 instead of $1 - B_8$ in "Ab"); B7 is fixed; B6 starts at the low-end level; the active pre-fit runs only on a new fit.
- 9.10: B7 shows $k_\mathrm{slope}$ and C4 the Shirley-part $s$ after an active fit.

### `PolynominalShirleyBG`

**Signature:** `Sub PolynominalShirleyBG()`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** `FitCurve`, when A1 = `po` and B1 = `sh` ("Polynomial Shirley BG", C1 = `ab` or `bg`).

**What it does:** A weighted mix of an iterative Shirley background and a cubic polynomial. Solver finds the weight and the polynomial coefficients.

**How it works:**
- **Labels.** A2:A10 = Tolerance, Max iteration, Final k sum, Iteration, Ratio S:P, 0th…3rd poly.
- **Defaults.** On a new sheet: B2 = 1e-4, B3 = 100, B6 = 0.5, B7 = dblMin. B8:B10 are reset to 0 if larger in magnitude than B7. Bold cells are not touched.
- **ABG mode.** If C1 = ABG (`strBG3 = "ab"`), the routine exits after the setup (via `RestoreAppState`). The active form is then built by `ShirleyActiveSetup` (`po` branch).
- **BG formula.** $S$ = `ShirleyIteration` → column CU (99). $x_n = (2E - E_s - E_e)/(E_e - E_s)$ → column CT. For BE data:

$$B = w\,(S - S_{end}) + (1 - w)\,(a_0 + a_1x_n + a_2x_n^2 + a_3x_n^3)$$

- **Solver.** Minimises the B11 objective over B6:B10 with $0 \le w \le 1$ and $a_1 \le a_0$, $a_2 \le a_1$, $a_3 \le a_2$ (non-bold cells).

**Example:** Type `po` in A1 and `sh` in B1, then run the fit. B6 shows the Shirley fraction.

**References:** Shirley 1972; Proctor & Sherwood 1982.

**Things to know:**
- The coefficient-ordering constraints (each $a_{n+1} \le a_n$) are a heuristic, not a physical condition. Un-bold or adjust the cells if the fit looks over-constrained.
- std and pub have no "absolute" objective, and their Solver call has no `engine:=modeEng`, so it uses Solver's current engine.

### `ErfBG`

**Signature:** `Sub ErfBG() ' developing phase`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** `FitCurve`, when A1 = `er` ("Erf BG").

**What it does:** An error-function step background, mainly for XAS edges: a constant, plus a linear slope, plus an erf step. Solver fits all of its parameters.

**How it works:**
- **Labels.** A2:A7 = Const. BG, Step height, Inflection, Step width, Slope, ratio R:L.
- **Defaults.** On a new sheet, when B4 is not bold: slope = 0.4, height $h$ = (dblMax − dblMin)/2, inflection $E_0$ = Start + (End − Start)/4, width $w$ = 2 eV.
- **BG formula** (lmfit StepModel form):

$$B = a_0 + (1 - r)\,s\,(E - E_0) + r\,h\,\frac{1 + \mathrm{erf}\!\big((E - E_0)/(\sqrt2\,w/2.35)\big)}{2}$$

- **Solver.** Minimises B11 over B2:B7 with Start ≤ $E_0$ ≤ End, 1 ≤ $w$ ≤ (End − Start), 0 ≤ $h$ ≤ dblMax − dblMin, $a_0$ ≥ 0, −1 ≤ $s$ ≤ 1, 0 ≤ $r$ ≤ 1. Bold cells are fixed.

**Example:** On an XAS `Fit_` sheet, type `er` in A1 and run the fit.

**References:** lmfit StepModel (https://lmfit.github.io/lmfit-py/builtin_models.html#lmfit.models.StepModel).

**Things to know:**
- The code marks it "developing phase".
- $a_0$ (B2) has no default and starts from whatever is in the cell.
- Column CU is labelled "gauss" but is not used.
- std and pub use only the squares objective and the default Solver engine.

### `TangentArcBG`

**Signature:** `Sub TangentArcBG()`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** `FitCurve`, when A1 = `ar` ("Arctan BG", B1 = `ab` or `bg`). It is also used by the `ck` preset: `descriptCK("rng")` sets A1 = "ar".

**What it does:** An arctangent step background for XAS pre-edge/edge removal: a constant, plus a slope, plus an arctan step.

**How it works:**
- **Labels.** A2:A7 = Const. BG, Step height, Inflection, Step width, Slope, ratio A:L.
- **Defaults.**
  - CK preset (`strBG0 = "ck"`): $a_0$ = dblMin, $E_0$ = 291 eV, $w$ = 1.8 eV, $s$ = 0, $r$ = 1, with B4:B7 bold (fixed).
  - otherwise, on a new sheet: $a_0$ = dblMin, $s$ = 0.4, $h$ = (dblMax − dblMin)/2, $E_0$ = Start + range/4, $w$ = 2.
- **BG formula.**

$$B = a_0 + (1 - r)\,s\,(E - E_0) + r\,h\left[\tfrac12 + \tfrac{1}{3.14}\arctan\!\frac{E - E_0}{\sqrt2\,w/2.35}\right]$$

- **Solver.** Minimises B11 over B2:B7 with Start ≤ $E_0$ ≤ End, 0.1 ≤ $w$ ≤ range, $|h|$ ≤ dblMax − dblMin, $a_0$ ≥ 0, −1 ≤ $s$ ≤ 1, 0 ≤ $r$ ≤ 1. Bold cells are fixed.

**Example:** Type `ar` in A1 of an XAS Fit sheet and run the fit. Or type `ck` for the C K-edge preset (arctan step at 291 eV).

**References:** lmfit StepModel (arctan form).

**Things to know:**
- π is approximated as 3.14, so the step height is off by about 0.05 %.
- std and pub always set B1 = "BG" (no ABG label), use only the squares objective, and do not pass `engine:=modeEng`. The CK preset is present in all tiers, although the `ck` keyword itself needs `descriptCK` (std/adv).

### `VictoreenBG`

**Signature:** `Sub VictoreenBG()`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** `FitCurve`, when A1 = `vi` ("Victoreen BG", B1 = `ab` or `bg`).

**What it does:** Fits an XAS pre-edge background as a polynomial in (E − E_pre), using only the pre-edge region when a pre-edge energy is given.

**How it works:**
- **Labels.** A2:A9 = a0 offset, a1 slope, a2–a4 (2nd–4th poly), Edge, Pre-edge, Post-edge.
- **Defaults (new sheet).** Pre-edge B8 = Start + range/20, post-edge B9 = End − range/20, $a_0$ = dblMin, $a_1$ = (dblMax − dblMin)/range/2, $a_2..a_4$ = 0, with $a_3$ and $a_4$ bold (fixed).
- **BG formula.** Column CT holds $\Delta = E - E_{pre}$. Then

$$B = a_0 + a_1\Delta + a_2\Delta^2 + a_3\Delta^3 + a_4\Delta^4$$

- **Objective window.**
  - B8 empty: the whole range ("No edge").
  - B8 inside (Start, End): only the $n = |E_{pre} - \text{Start}|/\Delta E$ points at the pre-edge end of the range.
  - otherwise: both ends ("Both ends", `ns` points each).
- **Solver.** Varies B2:B6. Bold cells are fixed.

**Example:** On `Fit_Norm_CK`, type `vi` in A1, set B8 to the last pre-edge energy (e.g. 283 eV) and run. The polynomial is fitted only below 283 eV.

**References:** —

**Things to know:**
- Despite the name, v9.11 does not use the Victoreen form $C\lambda^3 - D\lambda^4$; that version is commented out in the code. The BG is a 4th-order polynomial in Δ = E − E_pre.
- The "Edge" (B7) and "Post-edge" (B9) values are not used in the fit.
- std and pub always label B1 "BG", use only the squares objective, and do not pass `engine:=modeEng`.

### `PolynominalBG`

**Signature:** `Sub PolynominalBG()    ' x is normalized between -1 and 1, and optimized at the edges of both ends`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** `FitCurve`, when A1 = `po` and B1 is not `sh`/`to`/`no`/`ed`/`as` ("Polynomial BG", B1 = `ab` or `bg`).

**What it does:** Fits a cubic polynomial background on a normalised energy axis, using the data points at both ends of the fit range.

**How it works:**
- **Defaults** (on a new sheet, not for ME data `strl(1) = "Po"`): $a_0$ = dblMin, $a_1$ = $a_0/2$ if $|a_1| > |a_0|$, $a_2$ = 0, $a_3$ = 0 and bold (left un-bold in `debug` batch mode).
- **BG formula.** Column CU (99) holds $x_n = (2E - E_s - E_e)/(E_e - E_s)$, and

$$B = a_0 + a_1x_n + a_2x_n^2 + a_3x_n^3$$

- **Objective.** B11 is the mean of the per-point residual (squares or absolute; see `ShirleyBG`) over the first `ns` and last `ns` points. `ns` is the "Avg points" value in CW10. In ABG mode `ns` = 0, so the whole range is used.
- **Solver.** Varies B2:B5. Bold cells are fixed.

**Example:** Type `po` in A1 and `bg` in B1, then run. Un-bold B5 to free the cubic term.

**References:** —

**Things to know:**
- For ME data the defaults are not written.
- std/pub always bold $a_3$ on a new sheet, use only the squares objective, and do not pass `engine:=modeEng`.

### `PolynominalAsLSBG`

**Signature:** `Sub PolynominalAsLSBG()    ' x is normalized between -1 and 1, and optimized at the edges of both ends`  
**Tiers:** adv  
**Called by / how to trigger:** `FitCurve`, when A1 = `po` and B1 = `as` ("Polynomial AsLS BG").

**What it does:** A cubic polynomial BG fitted over the whole range with a smoothness penalty, weighted by λ.

**How it works:**
- **Defaults (new sheet).** $a_0$ = dblMin, and $a_1, a_2, a_3$ are reduced to $a_0/2$, $a_0/5$, $a_0/10$ when larger. λ (B6) = 0.
- **BG formula.** $B$ = cubic in $x_n$, as in `PolynominalBG`.
- **Penalty.** Column CW (101) holds the squared second difference $\big[(B_{k-1} - B_k) - (B_k - B_{k+1})\big]^2$, set to 0 at both ends.
- **Objective.** Per point, $r_k + \lambda\,\Delta^2B_k$, where $r_k$ is the squares or absolute residual. B11 is the mean over the full range.
- **Solver.** Varies B2:B6 with 0 ≤ λ ≤ 1e9. Bold cells are fixed.

**Example:** Type `po` in A1 and `as` in B1, then run.

**References:** The name refers to asymmetric least squares (P. H. C. Eilers and H. F. M. Boelens, "Baseline Correction with Asymmetric Least Squares Smoothing", 2005 report). The implementation here is not the Eilers method (see below).

**Things to know:**
- There is no asymmetric weighting (no separate weight for points above or below the BG), so this is a penalised least-squares polynomial, not true AsLS.
- For a cubic, the second-difference penalty only damps $a_2$ and $a_3$.
- With λ free, Solver tends to drive λ to 0, because the penalty term can only increase the objective. Bold B6 to keep a chosen λ.

### `PolynominalEdgeBG`

**Signature:** `Sub PolynominalEdgeBG()    ' x is normalized between -1 and 1, and optimized at the edges of both ends`  
**Tiers:** adv  
**Called by / how to trigger:** `FitCurve`, when A1 = `po` and B1 = `ed` ("Polynomial Edge BG").

**What it does:** A cubic polynomial BG fitted to separate numbers of pre-edge and post-edge points, with a constant post-edge offset (an edge jump) removed before fitting.

**How it works:**
- **Parameters.** B6 = post-edge offset $e_j$, B7 = pre-edge points $n_1$, B8 = post-edge points $n_2$.
  - new sheet: $e_j$ = 0 and $n_1 = n_2$ = CW10
  - later runs: read from the cells
- **BG.** $B$ = cubic in $x_n$ (B2:B5; defaults as in `PolynominalAsLSBG`).
- **Edge offset.** Column CW holds $e_j$ on the last $n_2 + 1$ rows and 0 elsewhere.
- **Objective.** Per point, $(I - e - B)^2/(I - e)$; the absolute and dblMin ≤ 0 variants are the same as in `ShirleyBG`. B11 = ½(mean over the first $n_1$ points + mean over the last $n_2$ points), or the full-range mean if either is ≤ 0.
- **Solver.** Varies only B2:B5. $e_j$ is not fitted.

**Example:** Type `po` in A1 and `ed` in B1. Set B6 to the edge jump and B7/B8 to 15/30 points, then run.

**References:** —

**Things to know:**
- If B6, B7 or B8 is bold, or the data are ME (`strl(1) = "Po"`), the local variables stay 0 and are written back, so those cells are reset to 0. With B7 or B8 = 0 the objective falls back to the full-range mean.

### `PolynominalNormalBG`

**Signature:** `Sub PolynominalNormalBG()   ' this is non-normalized x ; used for tau plot (optical band gap)`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** `FitCurve`, when A1 = `po` and B1 = `no` ("Polynomial Normal BG").

**What it does:** A cubic polynomial background on the raw (non-normalised) energy axis. The code notes it is used for Tauc-type plots (optical band gap), where the coefficients are needed in real energy units.

**How it works:**
- **Defaults.** The same as `PolynominalAsLSBG` (without λ).
- **BG formula.** $B = a_0 + a_1E + a_2E^2 + a_3E^3$, with E taken directly from column A.
- **Objective and Solver.** B11 is the standard two-end objective (`ns` points). Solver varies B2:B5; bold cells are fixed.

**Example:** For a linear Tauc extrapolation, bold B4 = 0 and B5 = 0. Type `po` in A1 and `no` in B1, then run. The band gap is $-a_0/a_1$.

**References:** J. Tauc, R. Grigorovici, A. Vancu, Phys. Status Solidi B 15, 627 (1966), doi:10.1002/pssb.19660150224.

**Things to know:**
- With E around 10²–10³ eV, the raw powers are badly scaled for Solver, so the higher-order terms are hard to fit.
- Column CU is labelled "norm x" but is not filled.
- std and pub use only the squares objective and the default engine.

### `LogNormalBG`

**Signature:** `Sub LogNormalBG()`  
**Tiers:** adv  
**Called by / how to trigger:** `FitCurve`, when A1 = `lo` ("Lognormal").

**What it does:** Models the background, for example a secondary-electron tail, as a log-normal function of kinetic energy.

**How it works:**
- **Parameters.** B2 = S (σ), B3 = M (shift), B4 = I (amplitude). Defaults on a new sheet: 1.5, 3, 10.
- **KE axis.** Column CU holds $KE = PE - WF - Char - BE$ (from CW12:CW14).
- **BG formula.**

$$B = \frac{I}{2.51\,S}\exp\!\left[-\frac12\left(\frac{\ln KE - M}{S}\right)^2\right]$$

- **Solver.** Minimises the standard objective over B2:B4 with 0.01 ≤ S ≤ 10 and 0.1 ≤ M ≤ 1000. Bold cells are fixed.

**Example:** Type `lo` in A1 of a BE Fit sheet and run.

**References:** —

**Things to know:**
- 2.51 approximates $\sqrt{2\pi}$.
- The formula has no $1/KE$ factor, so it is a Gaussian in ln KE rather than a normalised log-normal density. The amplitude absorbs the difference.
- KE must be > 0 everywhere in the range, otherwise `LN` returns #NUM!.

### `TougaardIteration`

**Signature:** `Function TougaardIteration(C1 As Variant, C2 As Variant, Tol As Single, maxit As Integer, tB As Single, tC As Single, tCd As Single, tD As Single, mode As String) As Variant`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** Helper called by `TougaardBG`, `PolynominalTougaardBG`, `ShirleyTougaardBG` and `NarrowShirleyBG`.

**What it does:** Calculates a Tougaard background using the three-parameter universal inelastic cross-section. It adjusts the scale factor B so that the BG meets the data at the high-BE end of the range.

**How it works:**
- **Precompute.** For each point $n$ (`C1` = energy, `C2` = intensity, 1-based, row $p$ = low-BE/high-KE end), and with $T = E_n - E_q$ (BE data, $E_q \le E_n$):

$$Y_n = \sum_{q=n}^{p} J(E_q)\,\frac{T\,\Delta E}{\big(C + C'T^2\big)^2 + D\,T^2}$$

  $\Delta E$ is the step between the first two points. For XAS (`mode = "Ab"`) the sign convention of T is reversed. This $O(p^2)$ sum is computed once (v9.07).
- **Iterate on B.** $B_n = B\,Y_n + J(E_p)$. Stop when $|B_1 - J_1| < \text{Tol}\cdot B_1$, or when `maxit` ≤ 1. Otherwise update $B \leftarrow B - 0.5\,B\,(B_1 - J_1)/B_1$, up to `maxit` times.
- **Return.** The BG array. The global `A0` = final B and the global `k` = iterations.

**Example:** `Range("C31:C230") = TougaardIteration(E, I, 0.0001, 10, 2866, 1643, 1, 1, "In")`

**References:** S. Tougaard, Surf. Interface Anal. 25, 137 (1997). S. Tougaard, Surf. Interface Anal. 11, 453 (1988), doi:10.1002/sia.740110902.

**Things to know:**
- This is a one-step Tougaard: the integrand uses the measured $J$, not $J - B$, the cross-section is not renormalised, and the end value $J(E_p)$ is added as an offset. Both differ from the textbook form.
- Defaults used by the callers: B = 2866 eV², C = 1643 eV², C' = +1, D = 1 eV².
- The code uses $(C + C'T^2)^2$. With C' = −1 this becomes the $(C - T^2)^2$ form used for polymers.
- It assumes an equidistant energy grid.
- It uses and modifies the globals `p`, `n`, `q`, `k`, `A0`.

### `TougaardBG`

**Signature:** `Sub TougaardBG()`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** `FitCurve`, when A1 = `to` ("Tougaard BG").

**What it does:** Calculates a Tougaard background with the universal cross-section. B is scaled so that the BG matches the data at the high-BE end.

**How it works:**
- **C' setting.** Parsed from the A6 label "C (C'=±1)" (default +1). Labels A2:A7: Tolerance, Max iteration, Final iteration, B, C (C'=…), D.
- **Defaults.** On a new sheet: B2 = 1e-4 and B3 = 10. B5 = 2866, B6 = 1643 and B7 = 1 unless bold. A bold B5 sets `maxit` = 1, which keeps B fixed.
- **Calculation.** Column C = `TougaardIteration(E, I, B2, maxit, B5, B6, C', B7, mode)`. B4 = iterations and B5 = final B.
- **Objective.** Column CV and B11, as in `ShirleyBG`. There is no Solver call; B is found by the iteration only.

**Example:** Type `to` in A1, then run the fit. To use the polymer form, change the A6 label to `C (C'=-1)`.

**References:** Tougaard 1997. Old guide: QUASES (http://www.quases.com/).

**Things to know:**
- When `ns` ≤ 0, B1 is set to "ABG" as a side effect.
- `strLabel = "a"` also forces ABG.
- The routine is the same in all tiers.

### `PolynominalTougaardBG`

**Signature:** `Sub PolynominalTougaardBG()`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** `FitCurve`, when A1 = `po` and B1 = `to` ("Polynomial Tougaard BG").

**What it does:** A weighted mix of a Tougaard background and a cubic polynomial, scaled by a normalisation factor that Solver fits.

**How it works:**
- **Labels.** B2 = B, B3 = C (A3 label "C (C'=±1)" sets C'), B4 = D, B5 = Norm, B6 = ratio T:P, B7 = Offset, B8:B10 = 1st–3rd poly.
- **Defaults.** On a new sheet B7:B10 are set to 0 and bolded. Non-bold cells get B = 2866, C = 1643, D = 1, Norm = 1, ratio = 0.9, offset = dblMin and poly = 0.
- **Calculation.** $T$ = `TougaardIteration(E, I, 1e-5, 100, B, C, C', D, mode)` → column CU (99). B2 is then overwritten with the iterated B.

$$BG = N\,\big[r\,T + (1 - r)(b_0 + b_1x_n + b_2x_n^2 + b_3x_n^3)\big]$$

- **Solver.** Minimises B11 over B5:B10 with 0 ≤ r ≤ 1. Bold cells are fixed.

**Example:** Type `po` in A1 and `to` in B1, then run. Un-bold B7:B10 to let the polynomial take part.

**References:** Tougaard 1997.

**Things to know:**
- B2 is replaced by the iterated B on every run, even if it is bold.
- The local `maxit` read from B3 is never used.
- The bold-constraint loop runs over rows 5–13, so it also touches B11 (the objective cell) if that cell is bold.
- std and pub do not pass `engine:=modeEng`.

### `XponetialBG`

**Signature:** `Sub XponetialBG()`  
**Tiers:** std · adv  
**Called by / how to trigger:** `FitCurve`, when A1 = `do` and B1 is not `si` ("Double Exponential BG").

**What it does:** Fits a background made of a constant plus two exponential decays on the normalised energy axis.

**How it works:**
- **Defaults.** On every run (not only on a new sheet) every non-bold cell is reset: $a_0$ = dblMin, $e_{1a}$ = 0.1, $e_{1x}$ = 0, $e_{1t}$ = 1, $e_{2a}$ = 0.1, $e_{2x}$ = 0, $e_{2t}$ = 1. A decay constant of 0 is replaced by 1.
- **BG formula.**

$$B = a_0 + e_{1a}\,e^{-(x_n - e_{1x})/e_{1t}} + e_{2a}\,e^{-(x_n - e_{2x})/e_{2t}}$$

- **Solver.** Minimises B11 over B2:B8. Bold cells among B2:B4 and B6:B7 are fixed.
- **After the fit.** Calls `SolverSetup` to reset Solver, then writes the labels "e2x" and "e2t" in A7:A8.

**Example:** Type `do` in A1, then run.

**References:** —

**Things to know:**
- Because non-bold parameters are reset to defaults on every call, re-running does not start from the previous result. Bold the cells to keep values.
- The decay constants (B5, B8) are not bounded away from 0, so Solver can hit a #DIV/0!.
- The labels A7:A8 are written only after the fit.
- std always sets C1 = "BG", uses only the squares objective, and runs without `engine:=modeEng`.

### `BG_StepE`

**Signature:** `Function BG_StepE() As Double`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** `SVSC_sFormula` in all tiers; in adv also `FitCurve` (Peak-Shirley), `SlopeK_Formula`, `NS_Formula`, `NS_TougaardFormula` and `NarrowShirleyBG`.

**What it does:** Returns the energy step ΔE of the fit range in eV. The active-background formulas multiply their peak sums by ΔE, which turns the sums into integrals, so the Shirley parameters come out in eV⁻¹.

**How it works:** $\Delta E = |E(\mathrm{startR}+1) - E(\mathrm{startR})|$ from column A. If the range has a single row, or the step is ≤ 0, it returns 1.

**Example:** Data at 0.05 eV steps give 0.05.

**References:** A. Herrera-Gomez et al., J. Phys. Chem. C 129, 22624 (2025).

**Things to know:**
- Only the first step is read, so the formulas assume an equidistant grid.
- 9.09: new.

### `BG_Num`

**Signature:** `Function BG_Num(ByVal v As Double) As String`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** `SVSC_sFormula` in all tiers; in adv also `FitCurve` (Peak-Shirley), `SlopeK_Formula`, `NS_Formula` and `NS_TougaardFormula`.

**What it does:** Turns a number into text for a worksheet formula, always with "." as the decimal mark.

**How it works:** `Trim$(Str$(v))`, with a leading "0" added when the text starts with "." (`Str$` gives ".05" for 0.05).

**Example:** `BG_Num(0.05)` returns `0.05`, also when Excel uses a comma as decimal separator.

**References:** —

**Things to know:**
- `Str$` ignores the locale, so formulas built with it work in any regional setting. Very small or large values come out in E notation (e.g. `1E-05`), which Excel formulas also accept.
- 9.09: new.

### `SVSC_sFormula`

**Signature:** `Function SVSC_sFormula() As String`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** `ShirleyActiveSetup` (first call of a new active fit) and `GetOutFit` (after each Shirley + ABG fit; in adv also Peak-Shirley, and slope ABG with the factor B8).

**What it does:** Returns the formula for C4, the SVSC parameter $s$ of the active Shirley background in eV⁻¹.

**How it works:** With $P$ = the peak-sum column `5+j` over the fit range:

$$s_{\mathrm{SVSC}} = \frac{|C_2 - C_3|}{\Delta E\,\left|\sum P\right|}$$

ΔE comes from `BG_StepE` and is written into the formula as a constant with `BG_Num`.

**Example:** I_start − I_end = 1200 counts and $\Delta E\sum P$ = 24000 counts·eV give C4 = 0.05 eV⁻¹.

**References:** A. Herrera-Gomez et al., J. Phys. Chem. C 129, 22624 (2025), eq 3. A. M. Salvi and J. E. Castle, J. Electron Spectrosc. Relat. Phenom. 95, 45 (1998).

**Things to know:**
- C4 is a magnitude. The sign is controlled by the s ≥ 0 constraint in `ShirleyActiveSetup` (9.10).
- ΔE is a constant in the formula, so the formula must be rewritten if the fit range changes. `GetOutFit` does this after every fit.
- 9.09: new. 9.08 showed $|B_2 - B_3|/|B_{16} - B_{17}|$ in C4, which is the tolerance and iteration cells divided by the range, not a Shirley parameter.

### `SlopeK_Formula`

**Signature:** `Function SlopeK_Formula() As String`  
**Tiers:** adv  
**Called by / how to trigger:** `GetOutFit`, after a Slope + Shirley + ABG fit. The formula goes to B7, and A7 is labelled "k_slope eV-2".

**What it does:** Returns the formula for $k_\mathrm{slope}$ (eV⁻²), the strength of the slope part of the active slope background.

**How it works:** The slope term written by `ShirleyActiveSetup` is $(1 - B_8)$ times the running sum of the SVSC step, scaled to reach the step height at the high-energy end. That is a convolution of the peaks with a ramp kernel, so

$$k_{\mathrm{slope}} = \frac{(1 - B_8)\,(I_{\mathrm{hi}} - I_{\mathrm{lo}})}{\Delta E^2 \sum_{E''} \sum_{E' \le E''} P(E')}$$

where $I_\mathrm{hi} - I_\mathrm{lo}$ is C2 − C3 for BE data and C3 − C2 in "Ab" mode. The double sum is written as one `SUMPRODUCT` of $P$ with the number of rows from each point to the high-energy end.

**Example:** After an active slope fit B7 shows, e.g., `2.1E-04` eV⁻²; B8 is the Shirley fraction.

**References:** A. Herrera-Gomez et al., J. Electron Spectrosc. Relat. Phenom. 189, 76 (2013), doi:10.1016/j.elspec.2013.07.006; A. Herrera-Gomez et al., J. Phys. Chem. C 129, 22624 (2025).

**Things to know:**
- B7 is a derived value that is rewritten after every fit. It is held fixed in the Solver model, so it does not change the fit.
- The value is signed (C2 − C3 is not taken as a magnitude).
- 9.10: new.

### `NS_Formula`

**Signature:** `Function NS_Formula() As String`  
**Tiers:** adv  
**Called by / how to trigger:** `NarrowShirleyBG` (static mode) and `NarrowShirleyActiveSetup` (active mode). The formula fills column 101 (CW) of the fit range.

**What it does:** Returns the narrow-Shirley (NS) background formula: the intensity $P$ in column 99 convolved with the NS step kernel.

**How it works:**

$$B_{\mathrm{NS}}(E) = s_{\mathrm{NS}}\,\Delta E \sum_{E'} P(E')\,S(E - E'),\qquad S(T) = \begin{cases} 0 & T < 0 \\ 1 & 0 \le T \le T_w \\ \exp\!\left[-\left(\dfrac{T - T_w}{s_d}\right)^{2}\right] & T > T_w \end{cases}$$

with $s_\mathrm{NS}$ = B6 (eV⁻¹), $T_w$ = C8 (eV), $s_d$ = C9 (eV) and $T$ measured toward higher BE (higher photon energy in "Ab" mode). The kernel uses $(x + |x|)/2 = \max(x, 0)$ inside one `SUMPRODUCT`, so it needs no IF and no array entry.

**Example:** With Tw = 2 eV and sd = 3 eV, each peak gets a full step from its centre up to 2 eV above it, which then decays as a Gaussian tail.

**References:** A. Herrera-Gomez et al., J. Phys. Chem. C 129, 22624 (2025), eqs 4–5.

**Things to know:**
- The formula is written as `EXP(-1*(...)^2)`. Excel applies a leading minus before `^`, so `EXP(-(...)^2)` would be $e^{+x^2}$ and the tail would grow.
- $P$ is the data above the low-energy-end level in static mode, and the sum of the first C10 fitted peaks in active mode.
- 9.09: new.

### `NS_TougaardFormula`

**Signature:** `Function NS_TougaardFormula() As String`  
**Tiers:** adv  
**Called by / how to trigger:** `NarrowShirleyActiveSetup` (Narrow + Shirley + ABG). The formula fills column 102 (CX) of the fit range.

**What it does:** Returns the Tougaard part of the active narrow-Shirley background, as the convolution of the fitted peaks with the Tougaard cross-section.

**How it works:**

$$B_T(E) = B\,\Delta E \sum_{E' < E} P(E')\,\frac{T}{(C + T^2)^2 + D\,T^2},\qquad T = E - E'$$

with $B$ = C2 (eV², fitted), $C$ = C3, $D$ = C4, $P$ = column 99 (the same peaks as the NS) and $T$ in the same direction as `NS_Formula`.

**Example:** With the defaults C3 = 1643 and C4 = 1, Solver fits only C2.

**References:** S. Tougaard, Surf. Interface Anal. 25, 137 (1997); A. Herrera-Gomez et al., J. Phys. Chem. C 129, 22624 (2025).

**Things to know:**
- There is no ratio and no end-point offset: the term enters column C as is.
- The C′ = −1 (polymer) form of the static Tougaard is not used here.
- 9.10: new. In 9.09 the active NS used the raw-data Tougaard scaled to the range ends, which already held the whole step and took it over from the NS through the ratio C6.

### `NarrowShirleyActiveSetup`

**Signature:** `Sub NarrowShirleyActiveSetup()`  
**Tiers:** adv  
**Called by / how to trigger:** `FitCurve`, after `SolverOk`, when A1:C1 = Narrow / Shirley / ABG.

**What it does:** Switches the narrow-Shirley background to its active form, so the NS and Tougaard terms are recalculated from the fitted peaks on every Solver trial.

**How it works:**
- **NS peaks.** $n_\mathrm{NS}$ = C10; 0, blank or more than the number of peaks means all peaks. Column 99 = sum of peak columns E…(4 + $n_\mathrm{NS}$).
- **Tougaard B start.** On a new fit (CW8 = 0) with C2 not bold, C2 = B4 × C6, the raw-data Tougaard B times the ratio from the static pre-fit, when that product is > 0. Then C6 = 1.
- **Formulas.** Column 101 = `NS_Formula`, column 102 = `NS_TougaardFormula`, and

$$B = B_{\mathrm{NS}} + B_T + r_P\,(b_0 + b_1 x + b_2 x^2 + b_3 x^3)$$

  with $r_P$ = C7, $b_0..b_3$ = B7:B10 and $x$ in column 98 (range normalised to −1…1).
- Labels row 20 + sftfit of columns 99 and 102 "NS peaks" and "tougaard (conv)".

**Example:** Ti 2p with 8 peaks (4 photoemission peaks, then satellites): set C10 = 4 and C1 = ABG, then run the fit. The NS step follows only the first four peaks.

**References:** A. Herrera-Gomez et al., J. Phys. Chem. C 129, 22624 (2025), eqs 4–5.

**Things to know:**
- `FitCurve` then fixes B2:B5 and C3:C5, keeps C2 ≥ 0 (fixed if bold) and calls `NS_AddBGConstraints` with C6 held fixed.
- Put satellites and plasmons after the photoemission peaks so that C10 can leave them out.
- 9.09: new. 9.10: adds the convolution Tougaard, the C2 start value and C6 = 1.

### `NS_AddBGConstraints`

**Signature:** `Sub NS_AddBGConstraints(ByVal rngE As Double, ByVal dE As Double, Optional ByVal convT As Boolean = False)`  
**Tiers:** adv  
**Called by / how to trigger:** `NarrowShirleyBG` (background-only pre-fit) and `FitCurve` (active narrow-Shirley fit, with `convT = True`).

**What it does:** Adds the Solver limits for the narrow-Shirley cells B6:C10. Bold cells are fixed.

**How it works:**
- B6 ($s_\mathrm{NS}$): 0 … 1 eV⁻¹. B7:B10 (polynomial): free unless bold.
- C6 (Tougaard ratio) and C7 ($r_P$): 0 … 1. With `convT = True`, C6 is fixed.
- C8 ($T_w$): 0 … `rngE` eV. C9 ($s_d$): `dE` … `rngE` eV, where `rngE` = |B17 − B16| and `dE` = `BG_StepE`.
- C10 (NS pks) is always fixed: it is a setting, not a fitted value.

**Example:** Internal. On a 20 eV window with 0.1 eV steps, Tw is kept in 0–20 eV and sd in 0.1–20 eV.

**References:** —

**Things to know:**
- The limits go to `SolverAdd` as Variant copies. `SolverAdd` writes back into its `FormulaText` argument, and a Double variable there makes Solver stop with "An unexpected internal error occurred, or available memory was exhausted".
- 9.09: new; 9.08 added the B6 limits four times and left B7:B10 out of the active fit. 9.10: `convT` added.

---

## Peak fitting & Solver

### `FitInitial`

**Signature:** `Sub FitInitial()`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** `FitCurve` when `strMode` is not `Do fit`, i.e. at the end of the normal pipeline (`TargetDataAnalysis`) when a new Graph sheet has just been built, or with C10 = `ana` on a Graph sheet.

**What it does:** Creates a fresh `Fit_` sheet from the Graph sheet: copies the calibrated energy and intensity, sets the default fit range, and draws the three fit charts (data + fit, residual, box plot).

**How it works:**
1. From the Graph sheet reads `numData` (row 41, `para+12`) and the grating (row 45, `para+12`) and takes the calibrated block (rows $20+N$ …): BE (or PE) and intensity. Derivative (`De`) data without `Pe` mode delete the Fit sheet and stop (no fit for AES derivative plots). An old Fit sheet is deleted.
2. Adds `Fit_<name>` and writes its layout with `descriptFit`. Energies are rounded to 3 decimals when the step (Graph B7) is ≥ 0.01 eV. Data go to rows 31 … 30+N (columns A, B).
3. Fit range B16/B17 (`11+sftfit2`, `12+sftfit2`) = first and last energy (order depends on BE or PE axis).
4. Chart 1: data (markers if the range is below `fitLimit`, else lines); chart 2: BG-subtracted data (column D); chart 3: a stock-type box plot from the statistics cells CY11:CZ19 (Q1, Q3, min, max, mean, median and markers) next to chart 2. BE axes are reversed; Y range = $[I_\mathrm{min} - 0.02\Delta,\ I_\mathrm{max} + 0.1\Delta]$.
5. Ends with `GetOutFit`.

**Example:** Happens automatically after the element prompt; the user then edits peaks in the Fit sheet and presses Ctrl+Q to fit.

**References:** —

**Things to know:** Grid lines are switched off in adv; std/pub use dotted grid lines and a narrower box plot. pub always sets the Y limits (no guard for $I_\mathrm{min} = I_\mathrm{max}$).

### `FitInitialGuess`

**Signature:** `Sub FitInitialGuess()`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** `FitCurve`, on the first fit of a sheet whose `# peaks` cell (B13) is still 0 or empty.

**What it does:** Creates the initial peak table from the database lines (found by `ElemXPS`) that fall inside the fit range, including automatic spin–orbit doublet constraints.

**How it works:**
1. Reads the line table of the Graph sheet (name, BE, height, RSF, β) and loops from the last line to the first. A line is used if its BE lies between the fit-range rows `startR` and `endR`.
2. For each used peak j (column 4+j): name (row 1), BE (row 2), amplitude = marker height − $I_\mathrm{min}$ (row 6), sensitivity (row 14), β (row 12).
3. Doublets: a `p3` line followed by its `p1` line gets the amplitude ratio `(2;` … `1)` in row 19 and a BE difference `[` … `Δ]` in row 20; likewise `d5`/`d3` → `(3;2)` and `f7`/`f5` → `(4;3)`. A negative difference is written as `n<Δ>`.
4. Defaults: FWHM1 = 2 eV, FWHM2 empty, shape `Gauss`; peak cells are coloured.
5. No peak in range: in batch mode one dummy peak `noid` at the range centre; interactively the user can accept one peak or cancel (then the sheet is cleared, `strErrX = "skip"`).
6. Writes the peak count to B13 and CW9.

**Example:** Ti 2p range 450–470 eV with elements `Ti,O` → peaks `Ti2p3/2` and `Ti2p1/2` with `(2;` / `1)` and `[` / `5.7]` constraints.

**References:** Spin–orbit intensity ratios $(2j+1)$: e.g. J. F. Moulder et al., Handbook of X-ray Photoelectron Spectroscopy (Perkin-Elmer, 1992).

**Things to know:** The counter `j` is the module-level variable and must be 0 on entry (set by `FitCurve`). std prints debug output; pub is identical otherwise.

### `FitRange`

**Signature:** `Sub FitRange(ByRef strCpa As String)`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** `FitCurve`, at the start of every fit.

**What it does:** Reads the Fit sheet parameters, handles wide survey spectra by creating a sub-range `Fit_BE...` sheet, converts the fit range to row numbers `startR`/`endR`, and decides whether this is an initial or repeated fit.

**How it works:**
1. Reads CW2–CW7 (min, max, number of lines, N, start/end BE), pass energy (B19), PE/WF/Char (CW12–CW14), average points (CW10). Pseudo-Voigt form in CY9: empty → `MultiPak` for 1486.6 eV, else `Sum`; also `Product`.
2. If the range is wider than `fitLimit` on a BE scale: asks "Specify the fitting range" (default `320:350eV`, or `strFitRange` in batch mode; batch without it skips). Copies the Fit sheet to `Fit_BE<a>-<b>`, stores the source name in CW1, sets the range, the major unit (1, 2, 4 or 50 × `windowSize`) and the average points (3, 5, 10 by points in range), additional BE step CY8 = range/20 (range/4 for PE). Refuses ranges still above `fitLimit` or an existing sheet.
3. Asks for confirmation with more than 29 peaks (auto-yes in batch).
4. Finds `startR`/`endR` from B16/B17 in the data column (ascending for PE/position, descending for BE), clamping to the data ends.
5. For sub-range sheets rescales the charts to the new range.
6. Background codes `strBG1/2/3` = first 2 letters of A1/B1/C1. If they match the previous fit (CW20–CY20), `strCpa = "repeat"` when CW8 > 0; if they differ, CW8 is reset and bold (fixed) BG parameters are cleared (except between Erf and Arctan).
7. Non-numeric cells in C2:D12 are cleared.

**Example:** On a 0–1000 eV survey, Ctrl+Q on the Fit sheet asks for a range; `280:295eV` creates `Fit_BE280-295eV` for the C 1s region.

**References:** —

**Things to know:** std/pub ask for a sub-range whenever the range exceeds `fitLimit` (also for non-BE data) and have no batch `strFitRange`; pub does not guard equal min/max in the chart scaling.

### `FormulaCheck`

**Signature:** `Sub FormulaCheck()`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** `FitCurve`, after `FitEquations`, before solving.

**What it does:** Repairs unbalanced constraint brackets in the amplitude-ratio row (row 19, `( … )`) and the BE-difference row (row 20, `[ … ]`) of the Fit sheet.

**How it works:** Counts cells with `(` and with `)` among the j peak columns. If the counts differ, it clears the last cell with the surplus bracket and checks again (at most 10 passes overall). Then the same for `[` and `]`.

**Example:** Row 19 = `(2;` `1)` `(1;` → the third, unmatched `(1;` is cleared.

**References:** —

**Things to know:** Only counts brackets; it does not check nesting or the number format (that is done in `FitCurve`). Uses the global `j` (number of peaks). std prints debug messages.

### `FitCurve`

**Signature:** `Sub FitCurve()`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** Ctrl+Q on a Fit sheet (`SheetNameAnalysis`, `strMode = "Do fit"`); at the end of `TargetDataAnalysis` (creates the Fit sheet via `FitInitial`); `ElemXPS` with empty input; `GetOutFit` (CK refit); batch modes of `debugAll`; nested by `FitError`.

**What it does:** Fits the spectrum in the Fit sheet: computes the selected background, builds the peak model, sets up Excel Solver with all bounds and constraints, solves (repeating until ratio/BE-difference constraints are met), and writes the results.

**How it works:**
1. Manual calculation; screen updating off (not in `debug`); error trap (`errFitRuntime`, since v9.08). If not `Do fit` → `FitInitial` and return. Stops if CW19 (layout version) is empty.
2. `ck` in A1 → CK preset (`descriptCK`). `FitRange`, `SolverSetup` (GRG Nonlinear; `modePre = 1`: MaxTime 60 s, 100 iterations, precision/convergence 0.001).
3. Background by A1/B1 codes: `si` → `FitSigmoid`; `do`+`si` → `FitDoubleSigmoid`; `sa` → `FitSAXS`; `ud` → `FitUDF`; `ef` → `FitEF` (only for a range around 0 eV on a BE axis); these return directly. `po` → Polynomial (with `sh`, `to`, `no`, `ed`, `as` variants); `na`+`sh` → narrow Shirley; `ar` Arctan; `er` Erf; `to` Tougaard; `vi` Victoreen; `do` double exponential; `lo` lognormal; `sh` → Shirley (`it` iterated, `pe` peak-Shirley, `vi` virtual, `to` Shirley+Tougaard); `sl` slope Shirley; default Shirley.
4. Column D = data − BG ($D_i = y_i - B_i$) in the fit range; cleared outside. Chart 1 gets the BG curve.
5. Peaks: unless repeating or B13 already set, `FitInitialGuess`. `FitEquations` writes the peak formulas and the χ² cell B14; `FormulaCheck`.
6. Checks that all peak parameters are numeric (else a message and stop) and that χ² is numeric (`errIll-fit-parameters`).
7. **Solver setup (label `Resolve`)**: objective B14 minimised. Changing cells: rows 2–10 of the peak columns (static BG: from column E). Active BG (`ABG`/`Peak`): `ABG_Vars`, i.e. B:C plus the peak columns, skipping the label column D, so the BG parameters are fitted too. Constraints:
   - KE row 3 held at 0 during the fit.
   - BE: bold = fixed; italic = within ± CY8; otherwise inside the fit range.
   - FWHM1 within CY3 … CY2 (bold = fixed); amplitude between $(I_\mathrm{max}-I_\mathrm{min})/1000$ and $10\,(I_\mathrm{max}-I_\mathrm{min})\cdot\mathrm{CY2}$ (±1× for bold `ME / eV` data); options a–c fixed when bold.
   - Per shape (row 7 G/L mix, row 11 code): G (0) – width2 = 0, options 0 (TG/EG: tail 0–3); L (1) – SL/V: FWHM2 within CY5 … CY4; F, DS, DSL: tail 0–3; mixed 0<m<1 – shape within CY7 … CY6 unless bold; TGL tail 0–3.
   - Active BG modes: B and C cells fixed or bounded per mode. Shirley + ABG and Peak: B2:B10 fixed, C2/C3 from `ShirleyActiveSetup` (± C5 %, s ≥ 0). Slope + ABG: B2:B7 fixed, B8 in 0–1. Narrow + Shirley + ABG: `NarrowShirleyActiveSetup`, B2:B5 and C3:C5 fixed, C2 (Tougaard B) ≥ 0, `NS_AddBGConstraints` with C6 fixed.
   - Peak-Shirley (`Peak` in B1, adv): one SVSC step per peak, written to columns 101…(100+j), $B(E) = I_\mathrm{lo} + \sum_n s_n\,\Delta E\sum_{E' \le E} P_n(E')$, with $I_\mathrm{lo}$ = C3 (BE) or C2 ("Ab") and $s_n$ in row 10 of each peak column (0–1 eV⁻¹, fixed if bold). On a new fit, or when row 10 is empty, $s_n$ starts at $|C_2 - C_3|/(\Delta E\,|\sum P|)$ (0.05 if that is > 1 or $\sum P$ = 0).
   - Amplitude ratios `(r1; r2; …; rk)` in row 19: the largest ratio $r_k$ is the reference and $A_i = A_k\,r_i/r_k$ for non-bold peaks.
   - BE differences `[ ; d2; …]` in row 20 (`n` = negative): $BE_i = BE_\mathrm{ref} + d_i$.
8. `SolverSolve` (with `ShowTrial` callback in interactive mode only), `SolverFinish KeepFinal:=1`.
9. Convergence check: relative deviation of each ratio and BE difference from its target; if above `a2` (0.01, or B2 for Shirley) and the iteration count `fileNum` < CW17 (default 10) → `Resolve` again. Accumulated deviations are reported by `GetOut`.
10. Writes FWHM2/FWHM1 ratios (row 18) and $KE = PE - WF - \mathrm{Char} - BE$ (row 3), increments CW8 (fit count), clears data outside the range, `descriptInitialFit`, `GetOutFit`.

**Example:** Ti 2p with A1 = `Shirley`, B1 = `ABG`, two peaks with `(2;` `1)` and `[` `5.7]`: Ctrl+Q fits BG and peaks simultaneously with the 2:1 area and 5.7 eV splitting enforced.

**References:** Shirley: D. A. Shirley, Phys. Rev. B 5, 4709 (1972), https://doi.org/10.1103/PhysRevB.5.4709; Tougaard: S. Tougaard, Surf. Interface Anal. 25, 137 (1997); active background: A. Herrera-Gomez et al., J. Electron Spectrosc. Relat. Phenom. 189, 76 (2013), https://doi.org/10.1016/j.elspec.2013.07.006; Abbe criterion and good practice: https://doi.org/10.1002/sia.2527; Solver: D. Fylstra et al., Interfaces 28, 29 (1998).

**Things to know:**
- Needs the Solver add-in and a VBA reference to Solver.
- The active-Shirley iteration block after `GoTo ExitIter` is unreachable.
- Known issue (changelog v9.07, not changed): the ratio constraint uses reference peak k but the convergence check divides by the group's first peak, so when the largest ratio is not first FitCurve may re-solve 10 times and report "Iteration over".
- v9.08: retired ASGL refit block removed (it broke TGL peaks with #DIV/0!); runtime errors are trapped.
- 9.09: every active-BG Solver model uses `ABG_Vars`; through 9.08 the variable range included the text labels in column D, so Solver returned "Error in model" (code 13) silently and no ABG fit ran. Peak-Shirley rebuilt (9.08 read I_start/I_end from B2/B3/B5, averaged the per-peak terms and forced row 10 to 0); the tail options no longer clear row 10 in Peak mode. Active narrow Shirley calls `NarrowShirleyActiveSetup`; active slope fixes B6 and B7.
- 9.10: active narrow Shirley fits the Tougaard B (C2 ≥ 0) of the convolution Tougaard and holds C6 fixed; the s ≥ 0 constraint comes from `ShirleyActiveSetup`.
- std/pub: no `On Error` trap; backgrounds limited to Shirley (default), Polynomial (`sh`/`to`/`no`), Erf, Arctan, Tougaard, Victoreen and Sigmoid; no EF, double sigmoid, SAXS, UDF, narrow/slope/virtual/iterated Shirley, AsLS, edge, lognormal; Solver engine not passed; pub has no CK preset.

### `FitEF`

**Signature:** `Sub FitEF()`  
**Tiers:** adv  
**Called by / how to trigger:** `FitCurve` when A1 of the Fit sheet starts with `ef`, the fit range spans 0 (B16 < 0 < B17, width < 6 eV) and the X axis is BE. Set B1 = `Convoluted` for the Gaussian-convolved fit.

**What it does:** Fits a Fermi edge with a Fermi–Dirac function on a polynomial background, optionally followed by a Gaussian convolution to separate thermal and instrumental broadening.

**How it works:**
1. On the first fit `descriptEFfit` sets defaults: E2 = $E_F$ = 0, E4 = T = 300 K (bold), E6 = Gaussian FWHM 0.1 eV, E8 = 1, B13/B14 = EF search range −0.5 … 0.5 eV, B2–B5 from the data.
2. Model (column C):
   $$I(E) = B_4 + B_5 x + B_6 x^2 + B_7 x^3 + \frac{B_2 + B_3 x}{1 + \exp(-x\,/\,k_BT)},\quad x = E - E_F,\ 1/k_B = 11604.86\ \mathrm{K/eV}$$
   Column D = squared residual, E residual %, F residual, G Abbe difference.
3. Figures of merit: B26 mean squared residual, B27 Abbe $\tfrac12\sum (r_{i+1}-r_i)^2/\sum r_i^2$, B28 R-factor $\sum r_i/\sum y_i$, B29 adjusted R². Objective B10: mean squared residual, or $1 - $ Abbe if A10 is italic.
4. Solver 1 over B2:E8 with bounds (DOS intercept 0 … range, slopes ± data slope, BG 0 … 2·min, $E_F$ within B13 … B14, T 0 … 10000 K, Gaussian width 0.1 fixed).
5. Unless B1 = `Fit`: Gaussian convolution (`descriptGConv`, column CV) $C_i = \frac1N\sum_k F_k\,\frac{\sqrt{2\pi}\,2.35}{w}\exp\!\left(-\tfrac12\left(\frac{E_k-E_i}{w/2.35}\right)^2\right)$, column H = $C_i \cdot E8$, evaluated `CW10` points inside the range. Solver 2 minimises B11 over E2:E8 (or B2:E8 if A11 is bold); $w$ between 10·CY7 and CY6, T 1 … 10000 K.
6. Increments CW8, `descriptEndfit`; on the first fit adds the FD and GC curves and residuals to the charts.

**Example:** Au valence band near 0 eV BE: A1 = `EF`, B1 = `Convoluted`, range −1 … 1 eV → E2 gives $E_F$, E6 the instrumental Gaussian width.

**References:** Abbe criterion: https://doi.org/10.1002/sia.2527

**Things to know:**
- The objective cells B10/B11 (non-italic case) are written with `.Value = "=SUM(R...)"`, i.e. R1C1 text through `.Value`; check that they do not show #NAME? (changelog v9.07 item, not changed).
- The convolution uses π ≈ 3.14 and a coarse normalisation; E8 compensates.
- The adjusted R² uses `abs(startR - endR)` (N − 1) as the point count.

### `FitSigmoid`

**Signature:** `Sub FitSigmoid()`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** `FitCurve` when A1 of the Fit sheet starts with `si` (`Sigmoid`); B1 = `Convoluted` adds the Gaussian convolution, B1 = `Fit` skips it.

**What it does:** Fits a step edge (Fermi edge or secondary-electron/work-function cut-off) with a Fermi–Dirac sigmoid whose height and background are cubic polynomials.

**How it works:**
1. First fit: `descriptSigfit` defaults (and `descriptGConv` for `Convoluted`).
2. Model with $x = E - E_2$, $k_BT = E_4/11604.86$:
   $$I = \sum_{n=0}^{3} B_{2+n}x^n + \frac{\sum_{n=0}^{3} C_{2+n}x^n}{1 + \exp(\mp x/k_BT)}$$
   The sign is − (falling edge, like EF) when the first intensity is higher than the last, + for a rising work-function cut-off.
3. Residual columns and figures of merit as in `FitEF`; objective B10 (χ² or 1 − Abbe if A10 italic).
4. Solver 1 over B2:E8: C2 0 … 2·range, C3 ± range, B2 0 … 2·min, bold cells fixed, position within B13 … B14, T 0 … 10000 K, Gaussian width fixed 0.1.
5. Unless B1 = `Fit`: Gaussian convolution column H and Solver 2 on B11 over B2:E8 with the same bounds plus width 10·CY7 … CY6, T 1 … 10000 K.
6. `descriptEndfit`; on the first fit adds curves to the charts.

**Example:** UPS secondary-electron cut-off on a KE axis: A1 = `Sigmoid`, B1 = `Fit` → E2 is the cut-off energy used for the work function.

**References:** Guide: "How to evaluate the Fermi energy" (FD width ≈ T/10000 × 10/3 eV).

**Things to know:** Same `.Value` objective-cell issue as `FitEF`. std/pub: no Abbe/R-factor/R² cells; the second Solver uses B2:E8 only if A11 is bold (else E2:E8) with fixed slope bounds ±10; no engine argument.

### `FitDoubleSigmoid`

**Signature:** `Sub FitDoubleSigmoid()`  
**Tiers:** adv  
**Called by / how to trigger:** `FitCurve` when A1 starts with `do` and B1 with `si` (`Double` / `Sigmoid`) on a Fit sheet.

**What it does:** Fits two Fermi–Dirac steps (e.g. two cut-offs or two edges) on a cubic background with a common polynomial step height.

**How it works:** First fit: `descriptDSfit`. With $x = E - E_2$ (polynomials referenced to step 1):
$$I = \sum_n B_{2+n}x^n + \Big(\sum_n C_{2+n}x^n\Big)\left[\frac{E_8}{1+e^{\mp(E-E_2)/k_BT_1}} + \frac{F_8}{1+e^{\mp(E-F_2)/k_BT_2}}\right]$$
with $T_1$ = E4, $T_2$ = F4, sign as in `FitSigmoid`. Residuals and figures of merit as in `FitEF`; objective B10. One Solver run over B2:F8: positions E2, F2 within B13 … B14, temperatures 0 … 10000 K, weights E8, F8 in 0 … 1, slope B3 ± 10, Gaussian widths fixed. Then `descriptEndfit` and chart update.

**Example:** A1 = `Double`, B1 = `Sigmoid` on a spectrum with two cut-offs from a patchy surface → E2/F2 give both onset energies, E8/F8 their weights.

**References:** —

**Things to know:** No Gaussian convolution step. Same `.Value` objective-cell issue as `FitEF`.

### `FitUDF`

**Signature:** `Sub FitUDF()`  
**Tiers:** adv  
**Called by / how to trigger:** `FitCurve` when A1 of the Fit sheet starts with `ud` (`UDF`); intended for UPS density-of-states onsets.

**What it does:** Fits a user-defined onset function: a cubic background plus a power-law rise above a threshold.

**How it works:** First fit: `descriptUDFfit` (E2 = threshold at the range centre, B6 = exponent 0.5, bold/fixed). Model with $x = E - E_2$:
$$I = B_2 + B_3x + B_4x^2 + B_5x^3 + B_8\,\max(0,x)^{B_6}$$
Residual columns and figures of merit as in `FitEF`, objective B10. Solver over B2:E8 with bounds on B2 (0 … 2·min), B3 (±10), B8 ≥ 0.0001, E2 within B13 … B14, bold cells fixed. Then `descriptEndfit` and chart update.

**Example:** Valence-band maximum: A1 = `UDF`, B6 = 0.5 (square-root onset) → E2 is the onset energy. Un-bold B6 to fit the exponent too.

**References:** —

**Things to know:** Constraints are also added for C2–C5, E4, E6 and E8, which are not used in the formula (harmless extra changing cells). To change the model, edit the formula string in this routine. Same `.Value` objective-cell issue as `FitEF`.

### `GetOutFit`

**Signature:** `Sub GetOutFit()`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** End of `FitCurve` and its special fits, `FitInitial`, `FitInitialGuess` and `FitRange` exit paths.

**What it does:** Tidies the Fit sheet after a fit: relabels and clears unused background-parameter cells for the chosen background, formats peak shape cells, counts free parameters, and calls `GetOut`.

**How it works:**
1. After a fit (CW8 > 0, not `Fit` mode) `descriptInitialFit`.
2. Per background: Polynomial+Shirley / narrow Shirley – iteration count added to B5; plain polynomial – clears rows 6+, writes total area (CV28), BG area (CW28) by `IntegrationTrapezoid`, sum of peak areas and difference; Arctan/Erf – labels `Slope` and `ratio A:L`/`R:L` (Erf also writes the area table; Arctan with CK reruns `FitCurve` for π*); Victoreen – labels the edge mode; Shirley ABG/Peak – C4 = `SVSC_sFormula`, $s = |C_2-C_3|/(\Delta E\,|\sum P|)$ (eV⁻¹); Slope + ABG (adv) – C4 = B8 × $s$ (the Shirley part) and B7 = `SlopeK_Formula`, $k_\mathrm{slope}$ in eV⁻², with A7 "k_slope eV-2"; others clear unused rows. Column C below the BG block is cleared from row 11 for narrow Shirley (C10 = NS pks is kept) and from row 6 for Shirley ABG/Peak.
3. Peak shape row 7: 0 → `Gauss`, 1 → `Lorentz`; italic/underline marks TG, EG, LN, SL/V, F, DS, DSL, TGL; unused option cells cleared.
4. Counts independent (non-bold, numeric) peak parameters in rows 2, 4–10 into CW16 (used by the adjusted R²).
5. Automatic calculation on, `GetOut`.

**Example:** —

**References:** —

**Things to know:**
- std/pub handle only their smaller background set and do not recount free parameters (CW16 keeps the value from `FitEquations`).
- C4 and B7 are written only when there are peaks and the fit range has more than one row.
- 9.09: C4 shows $s_\mathrm{SVSC}$ (was $|B_2-B_3|/|B_{16}-B_{17}|$, the tolerance and iteration cells over the range); in Peak mode the shape options no longer clear row 10 ($s_i$) and C2:C5 are kept (9.08 cleared column C from row 2); narrow Shirley keeps C10.
- 9.10 (adv): slope ABG shows $k_\mathrm{slope}$ in B7 and the Shirley-part $s$ in C4.

### `descriptFit`

**Signature:** `Sub descriptFit()`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** Called by `FitInitial` when a new `Fit_` sheet is created, which happens on the first fit run from a Graph sheet.

**What it does:** Writes the left-hand parameter panel and the hidden parameter block of a new Fit sheet: BG type, fit range, analyser and RSF-correction constants, FWHM/shape limits, residual statistics and the drop-down lists for the BG type.

**How it works:**
- **Version.** `ver` goes to CW19 (19, 101).
- **BG header A1:B5.** For `strl(1) = "Po"` (ME data), polynomial coefficients a0–a3 = 0. Otherwise "Shirley BG" with Tolerance = 1e-4 and Max iteration = 100.
- **Rows `6+sftfit2` to `24+sftfit2`** (`sftfit2 = 5` normally, 0 for sheets older than 7.58): Solve BGS, Peak fit, # peaks, Solve chi^2, Fit range, Start/End eV, CAE, Grating, IMFP, a, b, theta and the figures of merit (chi^2*, Abbe, R-factor, adjusted R²).
- **Data header.** Row `20+sftfit` (`sftfit = 10`): "PE / eV" + "Ab" for XAS, "ME / eV" + "Ab" for ME, otherwise "BE / eV" + "In".
- **Analyser.** Grating = `Gnum`. When `Gnum = 0` (VersaProbe II Al Kα): CAE = 23.5, transmission a = 180.254, b = 0.348, θ = 45°. Otherwise CAE = `cae` (100 if `Gnum` ≥ 2 and `cae` = 0), a = 1.35, b = 0.35, θ = 90°. The magic angle 54.7356° is written first and then overwritten. IMFP exponent = `mfp`.
- **Hidden block, columns CV/CW (100/101).** dblMin, dblMax, numXPSFactors, numData, startEb, endEb, fit-done flag (0), average points (10), least method "squares", pe, wf, char, #fitPara, iteration limit 10, the average of column B, and "BG".
- **Columns CX/CY (102/103).** FWHM1/FWHM2/shape limits and the BE step for added peaks:
  - manual mode (row `25+sftfit2` starts with "M"): FWHM max = range, min = range/100
  - grating 1: 2 / 0.1 eV, avg points 20, step = range/100 (range/20 for XAS)
  - other gratings: 3 / 0.5 eV, avg points 10, step = range/10 (range/4 for XAS)
  - shape limits 0.001–0.999 in all cases
- **GL form and polarisation.** GL form (CY9) = "MultiPak" when PE = 1486.6 eV, else "Sum" (also accepts "Product"). Polarisation factor CY10 = −0.5 for Al Kα (unpolarised), 1 otherwise.
- **Residual statistics.** CY12–CY19 hold Q3, Q1, median, ±1.5 IQR fences, average, min and max of the residual column `7 + #peaks`, plus a timestamp.
- **Validation lists.** A1: Shirley, Tougaard, Polynominal, Narrow, Slope, Victoreen, Erf, Arctan, Offset, Lognormal, Double, Sigmoid, UDF, SAXS, CK. B1: BG, ABG, Shirley, Tougaard, Virtual, Peak, Iterated, Normal, AsLS, Edge, Convoluted, Exponential, Sigmoid, Fit. C1: BG, ABG, Fit. A14: "Solve chi^2"/"Solve Abbe". CW11: squares/absolute.
- Adds hidden cell comments.

**Example:** Internal. A new `Fit_C1s` sheet shows "Shirley | BG" in A1:B1, Tolerance 0.0001 and Max iteration 100.

**References:** RSF correction terms follow the transmission/IMFP model described in the old guide (CasaXPS manual, http://www.casaxps.com/help_manual/).

**Things to know:**
- The cell comments use fixed row numbers that assume `sftfit2 = 5`.
- **std:** smaller A1/B1 lists (no Narrow/Slope/Offset/Lognormal/Double/UDF/SAXS; no Virtual/Peak/Iterated/AsLS/Edge/Exponential/Sigmoid/Fit), no Abbe/R-factor/R² labels, no "least method" or the A14/CW11 lists, and dblMin/dblMax are written even when equal.
- **pub:** like std, also no CK, the grating is always 0 (VersaProbe constants), and the average points are reduced to `Ceiling(numData/10)` for short data sets (≤ 50 points).

### `descriptCK`

**Signature:** `Sub descriptCK(modef As String)`  
**Tiers:** std · adv  
**Called by / how to trigger:** Called by `FitCurve` and `GetOutFit`. The user types `ck` in A1 of a Fit sheet. `FitCurve` calls it with `"rng"` at the start, then `"peak"` and `"fit"`. `GetOutFit` calls `"pi*"` when `strBG0 = "ck"`, when D25 starts with "pi*", or when E1 starts with "C1s".

**What it does:** Applies a preset model for the carbon K-edge NEXAFS spectrum (arctan step plus 15 Gaussian-type peaks), and evaluates the π* fraction after the fit.

**How it works:**
- `"rng"`: sets `strBG0 = "ck"`, `strBG1 = "ar"`, A1 = "ar" (arctan BG) and the fit range 278–320 eV.
- `"peak"`: 15 peaks, FWHM limits 1.5 (max) and 0.8 (min) in CY2/CY3.
- `"fit"`: writes fixed peak positions (285.38, 284.5, 286.25, 287.43, 288.4, 289.14, 290.28, 292.4, 295.31, 300.5, 302, 305, 308, 310, 316 eV) and FWHMs (1.25 … 12, then 5), names them `C1s_a` … `C1s_o`, and bolds the fixed values (all positions from the second peak on, and FWHMs from peak 7 on).
- `"pi*"` writes a "pi* evaluation" table at rows `20+sftfit2` to `23+sftfit2`:
  - fitted π* fraction from peak areas: $\pi^*\% = 100\,(A_a + A_b)/\sum_{a..o}A$ (row 21 = T.I. Area row)
  - integral π* fraction: the BG-subtracted spectrum (column D) is integrated with `IntegrationTrapezoid` from `startR` up to the energy Eu (G25, default 287 eV) and over the whole range, $\pi^*\%_{int} = 100\,\int_{E_s}^{E_u}/\int_{E_s}^{E_e}$

**Example:** Type `ck` in A1 of `Fit_CK` and run the fit. The sheet is set to arctan BG, 15 peaks are placed, and after the fit E26:G28 show π*% from the peak areas and from integration.

**References:** —

**Things to know:**
- The formulas in the "pi*" block hard-code rows 21, 26 and 27, so they assume `sftfit2 = 5`.
- If Eu is above the data range, G25 is reset to the start energy.
- Not in pub; std is identical apart from the variable name case.

### `descriptInitialFit`

**Signature:** `Sub descriptInitialFit()`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** Called by `FitCurve` after the initial peak table is built, and by `GetOutFit` after each fit when the BG mode is not "fit" and the fit-done flag CW8 > 0.

**What it does:** Labels the peak-parameter table, computes the trapezoid-integrated peak areas, and writes the formula for the corrected relative sensitivity factor (RSF) of every peak.

**How it works:**
- **Labels.** Column D rows 1–12: Name, BE, KE, FWHM1, FWHM2, Amplitude, Shape, Option a/b/c, Form, beta. Rows `8+sftfit2`…`19+sftfit2`: Amp+BG, RSF, P. Area, S. Area, N. Area, Asym, Amp. rat., BE diff., T.I. Area, S.I. Area, N.I. Area, Corr. RSF.
- **Residual statistics.** Q1/median/Q3, IQR fences, average, min and max of the residual column over `startR:endR`, plus a timestamp in CY11.
- **Integrals.** `IntegrationTrapezoid` of the BG-subtracted data (column D), of each peak column `4+q` (T.I. Area), and of the peak sum. Then:
  - S.I. Area = T.I. Area / RSF
  - N.I. Area = T.I. Area / Corr. RSF
- **Corrected RSF.** XAS or ME data use 1. XPS uses

$$\mathrm{RSF_{corr}} = f_n\left[1 + P\,\beta\,\tfrac12\left(3\cos^2\theta - 1\right)\right]\mathrm{RSF}\;KE^{\,m}\;\mathrm{CAE}\left[\frac{a^2}{a^2 + (KE/\mathrm{CAE})^2}\right]^{b}$$

  where $f_n$ = CW15 (norm factor), $P$ = CY10 (polarisation, −0.5 unpolarised / 1 polarised), $\beta$ = row 12 of the peak column, θ = B24 in degrees (π is taken as 3.14), $m$ = IMFP exponent B21, CAE = B19, and $a$, $b$ = B22/B23.
- **Bar chart.** If there are more than 2 charts and CW8 ≥ 0, chart 3 gets the same y-scale as the secondary axis of chart 2.

**Example:** Internal. After a fit, row 21 (T.I. Area) and row 24 (Corr. RSF) of each peak column are filled.

**References:** Asymmetry (β) and cross-section data: J. J. Yeh and I. Lindau, At. Data Nucl. Data Tables 32, 1 (1985), doi:10.1016/0092-640X(85)90016-6. IMFP model: C. J. Powell and A. Jablonski, J. Surf. Anal. 17, 170 (2011).

**Things to know:**
- `cos(3.14*θ/180)` uses 3.14, not π. The error is small (about 0.05 % at 54.7°).
- The comments use fixed rows that assume `sftfit2 = 5`.
- std and pub do not add the cell comments. The calculations are the same in all tiers.

### `SolverSetup`

**Signature:** `Sub SolverSetup()`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** `FitCurve` (before the BG step and at the start of each outer `Resolve:` pass), `FitEF`, `FitSigmoid`, `FitDoubleSigmoid`, `FitUDF` and `XponetialBG`.

**What it does:** Resets Excel Solver and sets its options according to the global precision and engine modes.

**How it works:**
- Calls `SolverReset`, then `SolverOptions`. The modes are set in the initialisation code: `modeEng = 1` (GRG Nonlinear) and `modePre = 1`.
- **`modeEng = 1`:**
  - `modePre = 1` (quick): MaxTime 60 s, Iterations 100, Precision 1e-3, Convergence 1e-3
  - `modePre = 2` (fair): 60 s, 100 iterations, 1e-4 / 1e-4
  - `modePre = 3` (accurate): 100 s, 32767 iterations, 1e-10 / 1e-10, quadratic estimates, central derivatives, conjugate search
- **Other `modeEng` (Evolutionary):** 50 s, 1000 iterations, 1e-5, RandomSeed 1000, MutationRate 1, MaxTimeNoImp 20.
- **Common options:** StepThru = False, Scaling = True, AssumeNonNeg = False, IntTolerance 5.

**Example:** `Call SolverSetup` followed by `SolverOk SetCell:=..., ByChange:=...`.

**References:** Microsoft Excel Solver VBA reference (SolverOptions).

**Things to know:**
- Fails with a compile or runtime error if the Solver add-in reference is not set (VBE → Tools → References → Solver).
- adv raised MaxTime for modePre 1/2 from 10 s to 60 s, matching std/pub. The 10 s limit had triggered Solver's native "maximum time reached" dialog, which the VBA callback cannot suppress.
- std and pub ignore `modeEng` (no Evolutionary branch).

### `SolverSetupEF`

**Signature:** `Sub SolverSetupEF()      ' Accurate results with quite long time`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** `FitEF`, `FitSigmoid`, `FitSAXS`, and `GetNormalize` (twice, for the `lcmb`/`extr` fits).

**What it does:** Resets Solver with high-precision options, for Fermi-edge, sigmoid, SAXS and linear-combination fits.

**How it works:** `SolverReset`, then `SolverOptions` MaxTime 100 s, Iterations 32767, Precision 1e-10, Convergence 1e-10, Estimates 2 (quadratic), Derivatives 2 (central), SearchOption 2 (conjugate), StepThru False, Scaling True, AssumeNonNeg False.

**Example:** `Call SolverSetupEF`

**References:** —

**Things to know:** Identical in all tiers. Each solve can take up to 100 s.

### `ShowTrial`

**Signature:** `Function ShowTrial(Reason As Integer)`  
**Tiers:** std · adv  
**Called by / how to trigger:** The Solver ShowRef callback for `FitCurve`'s outer solve in adv (`SolverSolve(UserFinish:=True, ShowRef:="ShowTrial")`). It is not wired in std.

**What it does:** Tells Solver what to do when it pauses: continue past a step-through pause, but stop silently when a time or iteration limit is hit.

**How it works:**
- Reason 1 (step-through pause) returns True, which means Continue.
- Reasons 2–5 (MaxTime, Iterations, MaxSubproblems or MaxIntegerSols reached) return False, which means Stop.

After a stop, the caller's `SolverFinish KeepFinal:=1` keeps the last trial values.

**Example:** `results = SolverSolve(UserFinish:=True, ShowRef:="ShowTrial")`

**References:** Excel Solver VBA, SolverSolve ShowRef.

**Things to know:**
- An earlier version returned True for every Reason, so Solver kept running past its limits and could end at its native Continue/Stop dialog.
- Passing any ShowRef makes Solver repaint the screen before each callback. For that reason the per-BG Solver calls no longer pass one.

### `HideWindow`

**Signature:** `Function HideWindow(Resson As Integer)`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** In std and pub it is the ShowRef callback of `FitCurve`'s outer solve (`SolverSolve UserFinish:=True, ShowRef:="HideWindow"`, marked "mac version use this"). In adv nothing passes it.

**What it does:** The same Solver callback as `ShowTrial`: continue on a step-through pause, stop silently on a limit.

**How it works:** Reason 1 returns True (continue). Any other Reason returns False (stop).

**Example:** `SolverSolve UserFinish:=True, ShowRef:="HideWindow"`

**References:** —

**Things to know:**
- Despite its name it does not hide any window. Passing it still triggers Solver's per-trial repaint.
- The parameter is spelled `Resson` in adv and `Reason` in std/pub. The behaviour is the same.

### `descriptEFfit`

**Signature:** `Sub descriptEFfit()`  
**Tiers:** adv  
**Called by / how to trigger:** `FitEF` (Fermi-edge fit, Fit sheet with `EF` in A1), only when the fit sheet has not been fitted yet (`Cells(8,101) = 0`, i.e. first fit or after the fit range changed).

**What it does:** Prepares a Fit sheet for a Fermi-edge fit: it clears the old parameter and result area, writes default starting values and labels, and colours the parameter cells.

**How it works:** Clears C1:BC(15+`sftfit2`) and the result table below row 20+`sftfit`. Writes default parameters (with `sftfit2` = 5, `sftfit` = 10 from `CLAM2`):
- B13 = −0.5 eV and B14 = +0.5 eV (BE min/max of the "EF range"); E4 = 300 K (temperature, bold, so fixed in Solver); E2 = 0 eV (EF position in BE); E6 = 0.1 eV (Gaussian width); E8 = 1 (GC normalisation).
- B2 "Int. DOS" = $(y_{startR}-y_{endR})/2$; B3 "Slope DOS" = $(B12-B11)/(y_{startR}-y_{endR})$; B4 "Int. BG" = $y_{endR}$; B5 "Slope BG" = B3/5. B6/B7 are the 2nd/3rd-order polynomial terms and B8 the FD normalisation.
- Sets A1 = `EF` and B1 = `Fit` (or C1 = `Fit` when B1 = `Convoluted`), and updates the globals `strBG2`/`strBG3` from them.
- Labels A10 "Solve FD", A11 "Solve GC", A12 "EF range", A13/A14 "BE min/max", A25–A29 figures of merit (chi^2*, Abbe, R-factor, adjusted R²), and headers for the FD and GC result columns (C–L, row 30).
- Hidden cells: `Cells(8,101)` = 0, `Cells(16,101)` = 10 (number of fit variables), and a copy of A1:C1 in row 20, columns 101–103. Deletes the comments in A11, A13 and A14.

**Example:** On `Fit_<data>` of a valence-band spectrum, type `EF` in A1 and press Ctrl+Q. On the first run this Sub fills in T = 300 K and EF = 0 eV, and then `FitEF` runs Solver.

**References:** —

**Things to know:** It is only in adv; std and pub have no `FitEF`. The initial values read the data column B at rows `startR`/`endR` and at rows 11–12 of column B, so the globals `startR`/`endR` must already be set by `FitEF`. Gaussian convolution (`B1 = Convoluted`) is set up afterwards by `descriptGConv`.

---

### `FitEq_ReadX`

**Signature:** `Sub FitEq_ReadX(ByRef xv As Variant, ByRef xc As Variant, ByVal nPk As Integer)`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** `FitEquations`, for the per-point peak shapes `LN`, `SL` and `DSL`.

**What it does:** Speed helper (added in v9.07). It reads the energy column of the active Fit sheet in one block, together with the centre of peak `nPk`.

**How it works:** `xv` = A(`startR`):A(`startR`+`numData`) as a 2-D array (one extra row, so the result stays 2-D even for `numData` = 1). `xc` = the BE of peak `nPk`, from cell (2, 4+`nPk`). Only rows 1..`numData` of `xv` are used by the caller.

**Example:** `Call FitEq_ReadX(xvFE, xcFE, n)` and then `If xvFE(k,1) <= xcFE Then …` to choose the left or right half of a split shape.

**References:** —

**Things to know:** It uses unqualified `Range/Cells`, so the Fit sheet must be the active sheet. CHANGELOG v9.07 lists it as one of the block-read speed-ups; the results are unchanged.

---

### `FitEquations`

**Signature:** `Sub FitEquations()`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** `FitCurve`, every time a peak fit is set up or redone on a `Fit_` sheet (Ctrl+Q on the Fit sheet), after the background and the initial peak guesses are in place.

**What it does:** Writes a worksheet formula for every peak component, the sum of the fit, residuals and the figures of merit (χ², Abbe, R-factor, adjusted R²), and builds the fit charts. Solver later optimises the parameters in these formulas.

**How it works:**
1. **Normalisation constant.** `Cells(15,101)` is set from B20 (grating/mode code 1/2/3 → 0.01/0.0002/0.0001; otherwise 0.001 for the VersaProbe II Al Kα mode).
2. **Peak count.** The number of peaks `j` is read from B13 (8+`sftfit2`). If it is larger than the stored count (`Cells(9,101)`), new peak columns are copied from the last one. If the last peak has `[` in row 20, they are copied in pairs (spin-orbit doublets). New columns get the suffix `_i`/`_I` and a BE offset of $n\cdot(\text{range}/j)$ (range in `Cells(8,103)`). Bold flags on FWHM (row 4) and shape (row 7) are carried over.
3. **Shape factor (row 7).** It is forced to 0 for G/TG/EG/LN and to 1 for L/DS/DSL/SL/F/V; text becomes 0.5 for GL/TGL.
4. **Peak formulas.** For each peak, a formula in R1C1 notation is filled down from row `startR`. Cell rows per peak column: 2 = BE $x_0$, 4 = FWHM1 $w$, 5 = FWHM2, 6 = amplitude/area $A$, 7 = shape $\eta$, 8 = option $\alpha$, 11 = shape code. With $\sigma = w/2.35$ and π written as 3.14:
   - `G`: $A\,\frac{1}{\sqrt{2\pi}\sigma}\exp\!\left[-\frac{(x-x_0)^2}{2\sigma^2}\right]$
   - `L`: $A\,\frac{w/2\pi}{(x-x_0)^2+(w/2)^2}$
   - `GL` (pseudo-Voigt, sum form): $A[\eta L_1 + (1-\eta) G_1]$, where $L_1$ and $G_1$ are the unit-area L and G above.
   - `TGL` / `TG`: GL or G multiplied by $1+\mathrm{erf}\!\left(\alpha\,\frac{x-x_0}{\sqrt2\,\sigma}\right)$.
   - `EG` (exponentially modified Gaussian): $\frac{A\alpha}{2}\exp\!\left[\alpha\left(x_0-x+\frac{\alpha\sigma^2}{2}\right)\right]\mathrm{erfc}\!\left(\frac{x_0-x+\alpha\sigma^2}{\sqrt2\sigma}\right)$
   - `LN` (modified log-normal; $w$ is used as the log-width): $\frac{A}{w\sqrt{2\pi}}\exp\!\left[-\frac{\ln^2(x-x_0)}{2w^2}\right]$ for $x>x_0$; for $x\le x_0$ the constant value at $\ln(0.01)$.
   - `CN` / `SN` (adv only): $A\cos(2\pi(x-x_0)/w)$ and $A\sin(\cdots)$, with FWHM1 used as the period.
   - `SL` (split Lorentzian): $\frac{2A}{w_1+w_2}\frac{(w_i/2)^2}{(x-x_0)^2+(w_i/2)^2}$, with $w_1$ for $x\le x_0$ and $w_2$ otherwise.
   - `F` (Breit–Wigner–Fano, q = α): $A\,\frac{(q w/2 + x-x_0)^2}{(x-x_0)^2+(w/2)^2}$
   - `DS` (Doniach–Šunjić, adv only): $\frac{A}{w^{1-\alpha}}\cos\!\left[\frac{\pi\alpha}{2}+(1-\alpha)\arctan\frac{x-x_0}{w}\right]\big/\left(1+\frac{x-x_0}{w}\right)^{(1-\alpha)/2}$
   - `DSL`: Lorentzian for $x\le x_0$; for $x>x_0$: $A\frac{w}{2\pi}\Gamma(1-\alpha)\cos[\frac{\pi\alpha}{2}+(1-\alpha)\arctan\frac{x-x_0}{w}]\big/[(x-x_0)^2+(w/2)^2]^{(1-\alpha)/2}$
   - `V` (v9.07, Thompson–Cox–Hastings pseudo-Voigt, exact π and ln 2): with $f_G$ = FWHM1 and $f_L$ = FWHM2,
     $$f=(f_G^5+2.69269f_G^4f_L+2.42843f_G^3f_L^2+4.47163f_G^2f_L^3+0.07842f_Gf_L^4+f_L^5)^{1/5}$$
     $$\eta=1.36603\frac{f_L}{f}-0.47719\left(\frac{f_L}{f}\right)^2+0.11116\left(\frac{f_L}{f}\right)^3$$
     $$y=A\left[\eta\frac{f/2\pi}{(x-x_0)^2+(f/2)^2}+(1-\eta)\frac{2}{f}\sqrt{\frac{\ln2}{\pi}}\,e^{-4\ln2\,(x-x_0)^2/f^2}\right]$$
   `Cells(16,101)` counts the free parameters: +3 for G/L/CN/SN, +4 for most other shapes, +5 for TGL.
5. **Per-peak extra cells.** Row 15 = area (`=R6C`); rows 16–17 = area divided by the factors in rows 14 and 24; row 3 = $KE = PE - WF - Char - BE$ (from `Cells(12..14,101)`); row 13 = marker height $A/(\sigma\sqrt{2\pi}) +$ `dblMin`. The lower block (rows `numData`+23…) holds peak + BG and "peaks+BG".
6. **Residuals.** Columns after the peaks: "SUM fits", the per-point merit term, "Residual (%)" $=100(O-E)/O$, "Residual" $O-E$, "Abbe diff" $R_{i+1}-R_i$, and "Variance" $O-\bar O$ (mean in `Cells(18,101)`). The merit term is $(O-E)^2/O$ (least squares), or $|O-E|/O$ when `Cells(11,101)` = `absolute`. The division by $O$ is dropped when the data minimum `Cells(2,101)` ≤ 0.
7. **Figures of merit** (rows for `sftfit2` = 5):
   - B14 (Solver target) = Σ merit terms, a Neyman-type χ² $\sum (O-E)^2/O$ with no σ and no degrees of freedom. When `Cells(9,103)` = `Fano`, `Cells(10,101)` points are excluded at each end.
   - B26 $\chi^{2*}$ = B14 / (N − p), with p = `Cells(16,101)`.
   - B27 Abbe = $\frac12\sum(R_{i+1}-R_i)^2/\sum R_i^2$.
   - B28 R-factor = $\sum R_i/\sum O_i$.
   - B29 adjusted $R^2 = 1-(SS_{res}/SS_{tot})\frac{N'-1}{N'-1-p}$, with $N'=|startR-endR|$.
   - If the 7th character of A14 is `a` (`Solve Abbe`), B14 becomes $1-\text{Abbe}$; otherwise A14 is set to `Solve chi^2`.
8. **Charts.** Chart 1 shows the fit plus BG and each component, with a "Peaks" marker series labelled with the peak names; the peak-name cells take the series colours. Chart 2 shows the BG-subtracted components (dash-dot), the peak markers, and Residual (%) on a secondary axis.

**Example:** On `Fit_C1s`, set B13 = 3 and the shape codes `GL`, `GL`, `V` in row 11, then press Ctrl+Q. `FitCurve` calls this Sub to write the three peak formulas and then runs Solver on B14.

**References:** Thompson, Cox & Hastings, J. Appl. Cryst. 20, 79 (1987), doi:10.1107/S0021889887087090 (V). Doniach & Šunjić, J. Phys. C 3, 285 (1970), doi:10.1088/0022-3719/3/2/010 (DS). Fano, Phys. Rev. 124, 1866 (1961), doi:10.1103/PhysRev.124.1866 (F). Abbe criterion in XPS fitting: doi:10.1002/sia.2527, doi:10.1002/sia.1925 (cited in the old notes).

**Things to know:**
- std and pub lack `CN`, `SN`, plain `DS` (a `DS` peak falls through to the `L` formula there), the least-absolute option, the Fano edge exclusion, the Abbe-diff/Variance columns, the Abbe/R-factor/adjusted-R² formulas and the `Solve Abbe` switch. They use $|O|$ in the residual-% denominator, and the secondary axis title is "Residual" instead of "Residual (%)".
- The range guards `If Not 0 < x < 3` (and `0 < x < 1`) are chained comparisons that VBA always evaluates as True, so they never fire (CHANGELOG v9.07 §4, left as is). The `ElseIf 0 < Cells(7) < 1` branch is therefore taken for any shape factor other than exactly 0 or 1.
- For `SL`, FWHM2 is overwritten with FWHM1 every time this Sub runs, so FWHM2 only starts from FWHM1 before Solver.
- The `DS` formula uses $(1+(x-x_0)/w)$ rather than the usual $(1+((x-x_0)/w)^2)$. It can return #NUM for $x < x_0 - w$.
- The R-factor sums signed residuals.
- All shapes except `V` use 3.14 and 2.35 rather than exact π and $2\sqrt{2\ln2}$.

---

### `descriptGConv`

**Signature:** `Sub descriptGConv()`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** `FitEF` (adv) and `FitSigmoid` (all tiers) when B1 = `Convoluted` (`strBG2 = "co"`).

**What it does:** Adds the numerical Gaussian convolution of the fitted Fermi–Dirac or sigmoid curve, so that instrumental broadening can be fitted.

**How it works:** For each energy $x_k$ (k = 1..N, N = endR − startR + 1), column 100+k holds $f(x)\,\frac{\sqrt{2\pi}\cdot2.35}{w}\exp[-\frac12((x-x_k)/(w/2.35))^2]$, where $f$ is the fit in column C and $w$ is the Gaussian width in E6. Column 100 (CV) then holds the convolution, approximated by
$$g(x_k)=\frac1N\sum_x f(x)\,\frac{\sqrt{2\pi}\cdot2.35}{w}e^{-(x-x_k)^2/2\sigma^2}.$$

**Example:** EF fit with B1 = `Convoluted`: the GC result columns use column CV, and E6 (Width(GC)) becomes a fitted resolution.

**References:** —

**Things to know:**
- The prefactor $\sqrt{2\pi}\cdot2.35/w$ is not the unit-area Gaussian normalisation $2.35/(\sqrt{2\pi}w)$. The absolute scale is taken up by the "Norm (GC)" factor E8.
- pub/std use neither the prefactor nor the 1/N.
- The Sub writes N² formulas, which is slow for long ranges.

---

### `ABG_Vars`

**Signature:** `Function ABG_Vars(ByVal r0 As Long) As Range`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** `FitCurve`, as the `ByChange` range of every active-background (ABG) Solver model: `ABG_Vars(2)` for Shirley, Polynomial, Arctan/Erf, Victoreen, Offset, Slope, narrow Shirley and the other ABG modes, `ABG_Vars(5)` for active Tougaard.

**What it does:** Returns the Solver variable cells of an active-background fit: the background parameters in columns B:C and the peak parameters from column E on, skipping column D.

**How it works:** Returns the union of `B(r0):C10` and `E(r0):(4+j)10`, where row 10 is `7 + sftfit2 − 2` and `j` is the number of peaks.

**Example:** With 3 peaks, `ABG_Vars(2)` is `B2:C10,E2:G10`.

**References:** —

**Things to know:**
- Column D holds the row labels ("BE", "FWHM1", …). Solver rejects a variable range that contains text: it returns code 13 ("Error in model") and changes nothing, without a message.
- 9.09: new. Through 9.08 every ABG fit used the single range `B:(4+j)`, which includes column D, so no ABG fit ever ran.

---

## Fit results & export

### `formatVamas`

**Signature:** `Sub formatVamas()`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** Type `vms` in A1 of a Graph sheet and press Ctrl+Q (`SheetNameAnalysis`). `debugAll` also calls it for each file in `vamas` (multi-region) export mode.

**What it does:** Exports the spectrum of the Graph sheet as an ISO 14976 (VAMAS) text file, `<name>_khe.vms`, that ULVAC-PHI MultiPak and other programs can import.

**How it works:**
1. Reads the 69-line header template `vamas.txt` from the database folder into a new sheet `Vms_<name>` (an older one is deleted). Sets Graph A1 to `Goto Vms_<name>`.
2. Intensities: Graph column C from row 11 (values, not formulas) are pasted from line 69 on, followed by `end of experiment`.
3. Fills header lines: 66 = number of points, 67/68 = min/max intensity, 53 = first abscissa (Graph B11, BE), 54 = abscissa step (B12 − B11), 33 = photon energy (Graph B2), 40 = pass energy (Fit sheet B19, or 50 if there is no Fit sheet), 29 = `IntensityCalCoeff: 1.350000 0.350000`, 19 = block name.
4. Date and time: for CLAM2 files from the file name `yymmdd_hhmm...` (year `20yy`); otherwise 2020-01-01 00:00.
5. Species and transition (lines 48/49): from the part of the file name after character 12 (e.g. `Ti2p` → `Ti`, `2p`), or, for short names, from the first database line whose BE lies inside the spectrum range.
6. Writes all `69 + N` lines with `Print #` to `<workbook folder>\<name>_khe.vms` and sets `strErr = "end"`.

**Example:** `Graph_240105_1432_Ti2p`: `vms` in A1, Ctrl+Q → `240105_1432_Ti2p_khe.vms` in the same folder.

**References:** ISO 14976:1998, Surface chemical analysis – Data transfer format; W. A. Dench, L. B. Hazell, M. P. Seah, Surf. Interface Anal. 13, 63 (1988), https://doi.org/10.1002/sia.740130202

**Things to know:**
- The header content (technique, units, abscissa label) comes entirely from `vamas.txt`; the routine only patches the listed lines.
- The raw intensity (column C) is exported; offset, multiplier and charging correction are not applied, but the abscissa is the BE with the charging shift of the Graph sheet.
- v9.07: the lines are read as one block (faster on Mac). std/pub are the same apart from variable names.

### `ExportCmp`

**Signature:** `Sub ExportCmp(ByRef strXas As String)`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** `SheetNameAnalysis` when A1 of a Graph or `Histo_` sheet starts with `exp`, and for `Cmp_` sheets (any other A1 text; target `Exc_` sheet). `PhotoBL` calls it with `strXas = "Is"` or `"If"`; `ThermoAvg5BL` and `ExportNCTC` also use it.

**What it does:** Copies the calibrated spectra of a Graph (or Cmp) sheet as values into an `Exp_` sheet, laid out as X/Y column pairs ready for `Convert2Txt` or for pasting into Origin.

**How it works:**
1. Reads A1:
   - `exp` – pairs labelled `BE/eV` (or `PE/eV` for XAS, `ME/eV` for position data); `expk` – X = kinetic energy, labelled `KE/eV`.
   - `expo` / `expok` – Origin layout: row 1 long name, row 2 units (`eV`, `arb. units`), row 3 sample name (from the `samples` sheet, else `no.1`, `no.2`, …).
   - `exps` – intensity columns only, one per spectrum, headed by the sample name.
2. Deletes and recreates the target sheet, sets the Graph A1 to `Goto <sheet>`.
3. For each spectrum $q = 0 … n_\mathrm{comp}$ copies the second (calibrated) data block of the Graph sheet, rows $19+N$ … $19+2N$: columns BE and $I' = (I-o)m$ (or PE and absorption for derivative/XAS layouts). Histogram sheets (B10 = `Ht`) copy 2-column blocks labelled `HE/eV`.
4. Sets `strErr = "end"` (not for the `Is`/`If` calls from `PhotoBL`).

**Example:** On `Graph_A_C1s` with two compared spectra, `exp` in A1 → `Exp_A_C1s` with columns `BE/eV`, `BeA_C1s`, `BE/eV`, `BeB_C1s`; Ctrl+Q on that sheet writes `BeA_C1s.txt` and `BeB_C1s.txt`.

**References:** —

**Things to know:**
- `exps` exports no energy column; use it only when all spectra share the same X grid and you add X yourself.
- The number of points of each block is found with `End(xlDown)` from row 11, so an empty cell inside the data truncates the export.
- std/pub: no `exps` and no histogram (`Ht`) layout.

### `ExportFit`

**Signature:** `Sub ExportFit()`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** Type `exp`, `expb`, `expn` or `expbn` in D1 of a Fit sheet and press Ctrl+Q; also the first step of `monte`/`strap` (`SheetNameAnalysis`).

**What it does:** Copies the fitted data table (energy, data, background, BG-subtracted data, peak components and their sum) as values into an `Exp_Fit_<name>` sheet with Origin-style headers.

**How it works:**
1. Deletes/creates `strSheetAnaName` (`Exp_Fit_<name>`, or `Exp_Fit_BE...` for a sub-range sheet).
2. Finds the first filled row of the fit range: if C31 (first BG cell) is empty it searches down the column; if nothing is found it exits.
3. Copies Fit rows 31+q … 30+q+N, columns 1 … 5 + (number of peaks) (BE, data, BG, data − BG, peaks, sum of peaks) to row 4 of the Exp sheet and the Fit header row 30 to row 3.
4. With `b` as 4th character of D1 (`expb`), the lower Fit block (peaks + BG, starting 2 rows below the main block) is pasted over columns 5 onward, so the peaks are exported on top of the background.
5. A1 = `BE/eV` (or `PE/eV`). Row 1 gets `<name>_<column header>`, row 2 the units (`eV`, `arb. units`). Row 3, column B gets the sample name from the `samples` sheet if present.
6. `SheetNameAnalysis` then resets D1 to `Name` and saves the workbook.

**Example:** `expb` in D1 → `Exp_Fit_Ti2p` with columns BE, data, BG, data−BG, `Ti2p3/2+BG`, … for plotting peaks on the background in Origin. Press Ctrl+Q on that sheet to write the BG-subtracted spectrum as a text file.

**References:** —

**Things to know:**
- The `n` suffix is effectively ignored: the header renaming condition contains `Or p = 2`, and `p` is always 2.
- v9.07 fix: "no fit data" test corrected from `q = N - 1` to `q >= N - 1`.
- std/pub: when C31 is filled the row count is N − 1 (last point dropped); pub does not write the sample name.

### `ExportChk`

**Signature:** `Sub ExportChk()`  
**Tiers:** std · adv  
**Called by / how to trigger:** Type `exp` or `exr` in A1 of a `Check_` or `Photo_` sheet and press Ctrl+Q (`SheetNameAnalysis`).

**What it does:** Copies each individual scan of a multi-scan measurement into an `Eck_` sheet as X/Y pairs, so every scan can be written to its own text file and analysed separately.

**How it works:** Creates `Eck_<name>` and sets A1 of the source sheet to `Goto Eck_sheet`.
- `Check_` + `exp`: the Check sheet holds 4 blocks of N+10 rows (CPS, Ie, Ip, CPS/Ip). For each scan column it copies the CPS/Ip block (block 3) next to the KE column, labels `KE/eV` and `<name>_<scan number>`.
- `Photo_` + `exp`: XAS blocks (0 Ie, 1 Ip, 2 Is, 3 Is/Ip, 4 If, 5 If/Ip); uses block 3 for `_Is` sheets, 1 for `_Ip`, 5 otherwise; X label `PE/eV`.
- `exr`: copies the first (raw) block with X label `ME/eV`.
Sets `strErr = "end"`; the workbook is saved by the caller.

**Example:** `Check_240105_1432_C1s` with 5 scans: `exp` → `Eck_...` with 10 columns; Ctrl+Q on it writes `240105_1432_C1s_1.txt` … `_5.txt`.

**References:** —

**Things to know:** Row and column counts come from `CountA` of column A and row 1, so extra text in those ranges shifts the blocks. std differs only by a leftover `Debug.Print`.

### `Convert2TxtFromSingleX`

**Signature:** `Sub Convert2TxtFromSingleX()`  
**Tiers:** adv  
**Called by / how to trigger:** Not called by code. Run it from Developer > Macros on a sheet with one X column (A) and several Y columns (B, C, …) with headers in row 1 (the comment says: use the macro menu, not Ctrl+Q).

**What it does:** Writes one tab-separated text file per Y column, each containing the shared X column and that Y column.

**How it works:** Sets `backSlash` itself (so it works without a prior `CLAM2` run). For each column q ≥ 2: the label is the row-1 header with surrounding apostrophes removed; opens `<workbook folder>\<label>.txt` and writes N lines (N = filled cells in column B from row 1): line 1 = `A1<TAB><label>`, then `X<TAB>Y`, values trimmed.

**Example:** A sheet with `KE/eV | s1 | s2 | s3` → `s1.txt`, `s2.txt`, `s3.txt`, each readable by `CLAM2` as a manual `KE/eV` import.

**References:** —

**Things to know:** N is taken from column B for every column, so Y columns of different length are truncated or padded with blanks. The file number is incremented by hand instead of using `FreeFile`, so more than about 500 columns will fail. Labels with characters not allowed in file names cause a runtime error. Exits with `End` if there is only one column.

### `Convert2Txt`

**Signature:** `Sub Convert2Txt(ByRef strXas As String, delimiter As String)`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** Ctrl+Q on an `Exp_` or `Eck_` sheet (`SheetNameAnalysis`); `TargetDataAnalysis` for a sheet with several `xE/eV` column pairs; `PhotoBL` (`Ip`/`Is`/`If`), `ThermoAvg5BL`, `ExportNCTC`.

**What it does:** Writes every X/Y column pair of the active sheet to its own text file in the workbook folder (tab-separated `.txt`, or comma-separated `.csv` when `delimiter = "csv"`). It also generates the Monte Carlo/bootstrap replica files.

**How it works:**
1. Number of pairs = (filled cells in row 1) / 2, rounded. The file name is the Y header (B1, D1, …); for sheets with ≤ 3 columns the data-set name is used (sheet name for `Ip`).
2. Each pair is read as one block and written line by line as `Trim(X) & sep & Trim(Y)`, including the header line; the length is the filled length of the Y column from row 1.
3. Monte Carlo/bootstrap: if C1 starts with `Mean` (created by `MonteExport`), only the first pair is used and `Mean<n>` gives the number of replicas n. For each replica the sheet is recalculated (new `RAND()` values); for `strap` the residual list is re-sorted by a new random key first. Files are named `<name>1.txt` … `<name>n.txt`.
4. Sets `strErr = "end"` except for the XAS calls.

**Example:** `Exp_Fit_Ti2p` prepared by `monte100` → Ctrl+Q writes `Ti2p1.txt` … `Ti2p100.txt`; fit them with `debug` in D1 of the original Fit sheet to get the spread of the fitted areas.

**References:** —

**Things to know:**
- File numbers are incremented by hand instead of `FreeFile`; very many files in one call (more than about 500 replicas or pairs) fail with "Bad file name or number".
- Existing files with the same name are overwritten without warning.
- A blank cell inside a Y column ends that file early.
- std/pub: no Monte Carlo/bootstrap replicas; pair count uses `iCol / 2` without rounding; called with `"csv"` from `Exp_` sheets, so std/pub write `.csv` files.

### `FitRatioAnalysis`

**Signature:** `Sub FitRatioAnalysis()`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** Press Ctrl+Q on an `Ana_` sheet (made by `ana` on a Fit sheet); select the `Ana_` workbooks of the other elements of the same sample series (`SheetNameAnalysis`).

**What it does:** Combines the per-element `Ana_` summaries of several elements (e.g. Ti 2p, O 1s, C 1s, each fitted for the same series of samples) into one `Rto_` sheet with total areas and element/component percentages, and plots them.

**How it works:**
1. Creates `Rto_<name>` and asks for `.xlsx` files (sorted by name on Windows when more than two are chosen). Stops if more than `para/3` files are selected.
2. Reads the layout from the Ana sheet's parameter column (`para`): spacer, number of peaks, number of fitted files. Copies the whole Ana block to the Rto sheet and stores each file's background type.
3. `EachComp` with `strAna = "FitRatioAnalysis"` appends the peak columns of each selected Ana sheet to the right of the existing peaks.
4. Writes block titles and colours, then formulas for each sample row:
   - Total of each area block: $A_\mathrm{tot} = \sum_p A_p$; average FWHM.
   - BE differences $BE_{p+1} - BE_p$ and peak-to-peak ratios $A_p/A_{p+1}$.
   - Percentages $100\,A_p/A_\mathrm{tot}$ for the S.I. and N.I. area blocks, with their total (should be 100).
5. Draws five charts (BE, T.I. area, S.I. area, N.I. area, FWHM vs sample) with differences/ratios as columns or 100 % stacked areas on the secondary axis. Ends with `GetOut`.

**Example:** For samples A–E with `Ana_Ti2p`, `Ana_O1s`, `Ana_C1s`: Ctrl+Q on `Ana_Ti2p`, select the O 1s and C 1s workbooks → `Rto_Ti2p` lists Ti, O and C components side by side with their N.I. area percentages, i.e. the atomic composition per sample.

**References:** Quantification with sensitivity factors: CasaXPS manual, http://www.casaxps.com/help_manual/

**Things to know:**
- All Ana sheets must list the samples in the same order; names are not checked.
- Doublet components should share the same S./N. area (see the guide on element ratios).
- Ctrl+Q on any `Ana_` sheet starts this routine; the A1 `ana` check is commented out.
- The Ana block is copied as a `para·3 × para·3` array (899 × 899 cells with `para = 300`), which is slow.
- std/pub: same logic.

### `ExportLmfit`

**Signature:** `Sub ExportLmfit()`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** Type `lmfit` in D1 of a Fit sheet and press Ctrl+Q (`SheetNameAnalysis`).

**What it does:** Writes a Python script fragment for the lmfit package to a `Pyt_<name>` sheet, reproducing the Excel fit model (Gaussian peaks with their constraints) so the fit can be checked in Python.

**How it works:**
1. Lines from A2: imports (`numpy`, `lmfit.models` Gaussian/Exponential/Polynomial, `matplotlib`, `xpspy`), `np.loadtxt('<name>.txt', skiprows = 1)`, fit range `xmin`/`xmax` from Fit B16/B17 and `xpy.fit_range`.
2. Background: Shirley → `xpy.shirley_calculate(x, y, 0.0001, 10)` and `y = y - x_bg`; Tougaard → `xpy.tougaard_calculate(x, y, 2866, 1643, 1, 1)`; otherwise `PolynomialModel(3, prefix='poly_')` added to the model.
3. For each peak p: `GaussianModel(prefix='g<p>_')`, `center` = BE (row 2), `sigma` = FWHM/2.35 (row 4; bounds 0.2–4), `amplitude` = row 6 (min 0). Bold cells become `vary = False`.
4. Constraints: amplitude ratios from row 19, `(a; b; c)` → `g<p>_amplitude = g<first>_amplitude * r_p / r_first`; BE differences from row 20, `[ ; d; e]` → `g<p>_center = g<first>_center + d`.
5. Writes the model sum `mod = bg_mod + gauss1 + …` and `plt.plot(x, comps['g<p>_'], 'm--')` lines for each component.

**Example:** `lmfit` in D1 → copy column A of `Pyt_Ti2p` into the template script from the "Python code fitting based on lmfit" note, export the data with `exp`, and run it in Jupyter.

**References:** M. Newville et al., LMFIT: Non-Linear Least-Squares Minimization and Curve-Fitting for Python, https://doi.org/10.5281/zenodo.11813, https://lmfit.github.io/lmfit-py/

**Things to know:**
- Gaussian peaks only; peak shapes, Lorentzian content and asymmetry in the Excel fit are not translated.
- `xpspy` is the author's helper module, not part of lmfit; the lines that need it are written with a leading apostrophe and must be edited before use.
- The fragment does not contain the `mod.fit(...)` call or the `comps = out.eval_components()` line; it is meant to be pasted into the template script.
- Parameters are rounded down to 0.01 with `Application.Floor`.
- Identical in all tiers.

### `FitAnalysis`

**Signature:** `Sub FitAnalysis()`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** Type `ana` in D1 of a fitted Fit sheet and press Ctrl+Q (not for `Fit` background types); select the other fitted workbooks of the series (`SheetNameAnalysis`, run under manual calculation).

**What it does:** Summarises the fit results (BE, areas, FWHM) of the current and the selected workbooks into an `Ana_` sheet with charts, and collects their background-subtracted spectra into a `Cmp_` sheet for overlay.

**How it works:**
1. Reads the number of peaks (Fit B13) and the peak table (rows 1–24, columns E…) of the current Fit sheet. Creates `Ana_<name>` and asks for `.xlsx` files (limit `para/3`).
2. Writes the parameter column (`para`): `Parameters`, `Spacer`, `# peaks`, `# fit files`.
3. Five blocks of `spacer + fitNum` rows: BE; T.I. area; S.I. area; N.I. area; FWHM. If the T.I. area (Fit row 21) is ≤ 0 the analytic areas P./S./N. (rows 15–17) are used instead of the integrated T.I./S.I./N.I. (rows 21–23). The background type (A1:C1) is stored too.
4. `EachComp` (`strAna = "FitAnalysis"`) appends one row per selected workbook from its Fit sheet.
5. Formulas per row: totals $\sum_p A_p$; differences $BE_{p+1}-BE_p$; peak ratios $A_p/A_{p+1}$; percentages $100\,A_p/\sum A$ and their total; mean FWHM. Five charts with secondary-axis columns or 100 % stacked areas.
6. `Cmp_<name>`: copies Fit BE (column A) and data − BG (column D) from row 30, the element/chemical-shift tables from the Graph sheet, and builds a Graph-like layout with a shift cell (B4 for BE, B2 for PE/ME data, derivative for PE data) and offset/multiplier in row 9. Draws the chart, adds line markers (`PlotElem`, `PlotChem` with `FitComp`), then `EachComp` appends the BG-subtracted spectra of the other files. Ends with `GetOut`.

**Example:** Fit the C 1s spectra of five samples with the same peak set, then on the first one type `ana` in D1 and select the other four: `Ana_C1s` shows each component's BE, FWHM and percentage per sample, and `Cmp_C1s` overlays the five BG-subtracted spectra.

**References:** Peak-area definitions (P./S./N. and T.I./S.I./N.I.): EX3ms Quick reference; CasaXPS manual, http://www.casaxps.com/help_manual/

**Things to know:**
- Peak names and order must match in all workbooks; this is not checked. Peaks beyond the base file's peak count are not shown.
- When the analytic P./S./N. areas are used, the block titles still read T.I./S.I./N.I.
- The routine stops after drawing the first chart if a selected workbook has fewer peak series (incomplete fit).
- std/pub: chart ranges for the Cmp min/max are taken from the sheet instead of the array; pub has no early stop for incomplete fits.

### `MonteExport`

**Signature:** `Sub MonteExport(numMonte As Integer, pntsStart As Integer, numFit As Long, modeMonte As String)`  
**Tiers:** adv  
**Called by / how to trigger:** Type `monte<n>` or `strap<n>` in D1 of a fitted Fit sheet (e.g. `monte100`) and press Ctrl+Q. `SheetNameAnalysis` first calls `ExportFit`, then this routine.

**What it does:** Turns the exported fit table into a generator of synthetic spectra (fit model plus random noise) for Monte Carlo or bootstrap estimation of the uncertainty of fitted parameters.

**How it works:**
1. Resets D1 to `Name`. σ = STDEV of the residual column (Fit column 8 + number of peaks). The residual-% column (7 + number of peaks) is kept for bootstrap.
2. On the `Exp_Fit_` sheet: deletes rows 1–2 so row 1 holds `BE/eV` and `PE: <hν> eV` (or `PE/eV`).
3. Adds a column `Mean<n>` = BG + sum of peaks (the fitted model $M_i$) as values, then deletes the other columns, leaving X, data, Mean.
4. `monte`: column B becomes $y_i = \mathrm{NORMINV}(\mathrm{RAND}(), M_i, \sigma)$, i.e. Gaussian noise with the fit residual's standard deviation.
5. `strap`: column D = residuals in %, column E = `RAND()`, D:E sorted by E (random permutation of the residuals), and $y_i = M_i (1 + r_{\pi(i)}/100)$.
6. Ctrl+Q on this sheet then calls `Convert2Txt`, which writes n replica files, recalculating (and re-sorting) for each.

**Example:** `monte50` → Ctrl+Q on `Exp_Fit_C1s` writes 50 files; fit them all with `debug` and take the standard deviation of each component area.

**References:** B. Singh et al., Appl. Surf. Sci. 387, 155 (2016), https://doi.org/10.1016/j.apsusc.2016.06.070; B. Efron, Ann. Stat. 7, 1 (1979), https://doi.org/10.1214/aos/1176344552

**Things to know:** σ is taken from Fit rows 31 … 30+N regardless of where the fit range starts. Residual files are written with hand-incremented file numbers (see `Convert2Txt`), so keep n below about 500.

### `FitError`

**Signature:** `Sub FitError()`  
**Tiers:** adv  
**Called by / how to trigger:** Type `error` in D1 of a fitted Fit sheet and press Ctrl+Q.

**What it does:** Estimates a ± standard error for every free peak parameter by finding how far it must move for χ² to rise by 1, and propagates these to an area uncertainty. Results go to an `Err_<name>` sheet.

**How it works:**
1. χ²₀ = Fit B14. Tested rows (`tarc = "24567890"`): BE (2), FWHM1 (4), FWHM2 (5), amplitude (6), shape (7), options a–c (8–10). Bold (fixed) parameters get error 0.
2. For each free numeric parameter $v$: start step $e = c\,v$ with $c$ = 0.0001 (BE), 0.1 (FWHM1/2, shape), 0.2 (amplitude). Set $v + e$, make it bold (fixed), and refit with a nested `CLAM2` (`testMacro = "debug"`). With $\Delta = \chi^2 - \chi^2_0$:
   - stop if $0.95 < \Delta < 1.05$ or after 10 iterations;
   - otherwise $e \leftarrow e / f$, $f = 1 + (\Delta - 1)\,k$ with $k = 1$ if $\Delta > 1$ and $0.5$ if $\Delta \le 1$; $f = 0.5$ if $\Delta < 0$.
   - If $v \pm e$ leaves its limits (BE range CW6/CW7, FWHM limits CY2–CY5, amplitude 0 … 1.5·max, shape CY6/CY7) the error is 0.
   The same is done for $v - e$. All peak parameters are restored after each test.
3. Area error: all non-BE parameters of the peak set to value + error (then − error), area integrated by `IntegrationTrapezoid` over Fit rows 31 …; $\sigma_A^\pm = |A^\pm - A_0|$ against the T.I. area (row 21).
4. Writes value, sd(+), sd(−) per peak (rows 2–10) and a log line per test (from row 17); also printed to the Immediate window.

**Example:** For a 3-peak fit, `error` in D1 runs up to 3 × 8 × 2 × 10 refits and lists e.g. `Peak: 1, Rows: 2, Value+: 284.62, SD+: 0.021, (0.0%), chi^2 diff+: 1.012, # ite: 4`.

**References:** Δχ² = 1 criterion: W. H. Press et al., Numerical Recipes, ch. 15.6; CasaXPS error estimates, http://www.casaxps.com/help_manual/casaxps2316_manual/error_estimates_in_casaxps.pdf

**Things to know:**
- Very slow: every trial is a full refit.
- The step size and limits are only set for rows 2, 4, 5, 6, 7; option rows 8–10 reuse the values left from the previous row.
- The "Initial parameters" text in row 14 labels some values wrongly (e.g. `ifwhm2:` shows `iamp`).
- The Δχ² = 1 criterion assumes a properly normalised χ². B14 is a Neyman-type sum $\sum (O-E)^2/O$ (data in the denominator, no degrees of freedom), so the errors are only approximate.
- v9.07: `IntegrationTrapezoid` no longer overwrites peak formulas (area errors from v9.01–v9.06 may have been too small).

### `ShowResults`

**Signature:** `Sub ShowResults()`  
**Tiers:** adv  
**Called by / how to trigger:** `GetOut`, when the averaged-intensity cell CW18 of a Fit sheet is not numeric after a fit.

**What it does:** Shows a message box describing the last Solver return code.

**How it works:** `Select Case results` (the global return value of the last `SolverSolve`):
- 0: solution found
- 1: converged
- 2: cannot improve
- 3: iteration limit
- 4: not converging
- 5: infeasible
- 6: stopped by user
- 7: linearity
- 8: too large
- 9: error value in target or constraint
- 10: time limit
- 11: memory
- 13: model error

**Example:** If a fit leaves #VALUE! in CW18, the user sees, for example, "Solver Error 9: Solver encountered an error value in a target or constraint cell".

**References:** —

**Things to know:** `results` is a module-level Variant, also used elsewhere as a CSV string (for example in `EachComp`). The message can therefore describe an earlier solve, or nothing at all if `results` is not a number.

### `descriptEndfit`

**Signature:** `Sub descriptEndfit()`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** the end of `FitEF`, `FitSigmoid`, `FitDoubleSigmoid`, `FitSAXS` and `FitUDF` (adv); only `FitSigmoid` in std/pub.

**What it does:** Writes the result labels and the derived-quantity formulas (KE, Fermi width, total width) after an edge or sigmoid fit, and adds residual statistics for a box plot.

**How it works:**
- Unless A1 = `SAXS`, it labels D1:D8 (Name, BE, KE, Temp, Width(FD), Width(GC), Total, Norm (GC)) and E1 = `EF` (EF fit), `Inf_1` (Sigmoid/UDF) or `Inf_1`/`Inf_2` (Double).
- Writes the formulas below. The 10–90 % width of a Fermi–Dirac edge is 4.39 kT, with k = 1/11604 eV/K.
  - E3 (and F3 for Double): $KE = (PE - WF - Char) - BE$, using the global values `pe`, `wf`, `char`.
  - E5: $W_{FD} = 4.39\,T/11604$.
  - E7: $W_{tot} = \sqrt{W_{FD}^2 + W_{GC}^2}$.
- Box-plot statistics of column J (rows `p`..`q`, the fitted range) go into column CY (103): rows 12/15/16 = 75th/25th/50th percentiles, 13/14 = upper/lower fences (Q3 + 1.5·IQR, Q1 − 1.5·IQR), 17 = mean, 18 = min, 19 = max.
- If the sheet has 3 or more charts, chart 3's y-axis is set to chart 2's y-scale.
- Sets the globals `dataData` (startR..endR, column A) and `dataIntData` (rows p..q).

**Example:** After `FitSigmoid` on an absorption edge, E3 shows the KE of the inflection point and E7 shows the total width.

**References:** —

**Things to know:** In std/pub the Sub has no `SAXS`/`Double`/`EF` branches: E1 is always `Inf_1`, and the D-column labels and E3/E5/E7 formulas are written twice (harmless). The KE formula holds `PE − WF − Char` as a number fixed at fit time, so a later change to PE/WF/Char on the Graph sheet does not update it until the next fit.

---

### `ExportXDI`

**Signature:** `Sub ExportXDI()`  
**Tiers:** adv  
**Called by / how to trigger:** Type `xdi` in A1 of a `Graph_<name>` sheet and run the macro. `SheetNameAnalysis` sets `strSheetAnaName = "Exp_<name>"` and calls it. The source comment marks it as "developing phase".

**What it does:** Meant to export a XAS spectrum in XDI (XAS Data Interchange) format. Currently it only creates an `Exp_<name>` sheet with the copied data and writes a sample XDI header.

**How it works:**
1. Deletes and recreates `Exp_<name>`, then activates the Graph sheet.
2. For dataset 0 (`ncomp` is forced to 0), counts the data in column B from row 11 (`numDataT`). It copies columns B:C of the block that starts at row 11 + `numDataT` + 8 (the processed data under the raw data) and pastes the values into `Exp_` from A31.
3. Writes the XDI keyword lines `# XDI/1.0 GSE/1.0`, `# Column.1: energy eV`, `# Element.edge`, `# Mono.d_spacing`, and so on, into A1:C25.
4. Sets `strErr = "end"`.

**Example:** On `Graph_CoK`, type `xdi` in A1 and run. `Exp_CoK` receives the processed energy/μ columns at A31.

**References:** XDI specification: B. Ravel, M. Newville, "XAS Data Interchange: A single spectrum XAFS data file format", J. Phys.: Conf. Ser. 712, 012148 (2016), https://doi.org/10.1088/1742-6596/712/1/012148; https://github.com/XraySpectroscopy/XAS-Data-Interchange

**Things to know:**
- **Header goes to the wrong sheet (bug).** The header is written to the active sheet, which is the Graph sheet, not `Exp_`. It overwrites Graph-sheet cells A1:C25, the parameter area.
- **Placeholder header values.** The values are hard-coded from the XDI example file (Co K edge, 7709 eV, Si(111), APS 13-ID-C, "Co metal foil"), not taken from the data.
- **No file output.** No `.xdi` file is written.
- **First dataset only.** Only one dataset is handled.

### `IntegrationTrapezoid`

**Signature:** `Function IntegrationTrapezoid(KnownXs As Variant, KnownYs As Variant) As Variant`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** Called by `GetOutFit` (T.I. peak areas), `FitError` (area uncertainty), `descriptInitialFit`, `descriptCK`, `ShirleyPeakBG`, `ShirleyIteratedBG`, `TargetDataAnalysis`, and `printIntegrate` (user types `integrate` in A1).

**What it does:** Returns the area under a curve given by x and y ranges, using the trapezoidal rule. This is the "T.I. area" of fitted peaks.

**How it works:** Both arguments must be Ranges (otherwise the text "Xs range is not valid" / "Ys range is not valid" is returned). The Y range is read into an array; every non-numeric Y cell is cleared on the sheet (one cell at a time) and treated as 0. Then
$$A = \sum_{n=1}^{N-1} \left| \tfrac{1}{2}\,(x_{n+1}-x_n)\,(y_n + y_{n+1}) \right|$$
If the X and Y row counts differ, it falls back to reading cell by cell.

**Example:** `area = IntegrationTrapezoid(Range("A20:A220"), Range("E20:E220"))`

**References:** Christos Samaras, myengineeringworld.net (original VBA function).

**Things to know:**
- Each segment is taken as an absolute value, so negative intensities add positive area, and the direction of the x axis (BE decreasing or increasing) does not matter.
- Side effect: non-numeric cells in the Y range are cleared.
- v9.07 fixed a v9.01 regression: the v9.01 version wrote the whole Y array back to the sheet, which replaced formulas (e.g. Fit sheet peak columns) with values and could raise *Type mismatch*. FitError area uncertainties computed with v9.01–v9.06 may be wrong.
- Identical in all tiers (declarations only differ).

---

## Batch processing

### `ReleaseBatchLock`

**Signature:** `Sub ReleaseBatchLock()`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** `debugAll`, at every early exit from inside its per-file loop (skipped file, cancelled prompt, …).

**What it does:** Releases the screen lock taken at the start of a batch and restores Excel's normal state.

**How it works:** Decrements `screenLockCount` if it is > 0, calls `RestoreAppState`, and if the count is now ≤ 0 also forces `ScreenUpdating` and `EnableEvents` back on (even in `debug` mode).

**Example:** `If strErrX = "skip" Then Call ReleaseBatchLock: Exit Sub`

**References:** —

**Things to know:** Added in v9.07: before, an early exit left the lock held, so events and screen updating stayed off for the rest of the Excel session. Identical in all tiers.

### `SPE_ImportSplit`

**Signature:** `Sub SPE_ImportSplit(ByVal path As String)`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** `debugAll` in batch modes 1/2, for each selected file with the extension `.spe`.

**What it does:** Converts each region of a `.spe` file into its own workbook `<file>_<region>.xlsx` next to the source file. It runs the normal analysis on each one and saves and closes it.

**How it works:**
1. Remembers the active workbook, if any, and parses the file with `SPE_ParseFile`.
2. Takes the base name (cut to 25 characters) and the folder from the path.
3. Computes the byte start of each region: $p_1 = \text{tailStart}+\text{headerLen}$, then $p_{r+1} = p_r + N_r\cdot\text{elemSize} + \text{interTrailer}$.
4. Region label: atomic number 111 means Survey and gives `Sur`. Otherwise the leading letters of the region name are the species and the rest is the transition, e.g. `C1s` gives `C` + `1s`.
5. Calls `SPE_WriteOneRegion` for each region, with `DoEvents` between regions.
6. Re-activates the original workbook. On a parse error it shows a message box ("debugAll: .spe import").

**Example:** In debugAll, select `PVF.spe` (Survey, C1s, F1s). It writes `PVF_Sur.xlsx`, `PVF_C1s.xlsx` and `PVF_F1s.xlsx`, each analysed.

**References:** —

**Things to know:**
- Handles the case where no workbook is open (`ActiveWorkbook Is Nothing`).
- An analysis error in one region does not stop the other regions, because `SPE_WriteOneRegion` traps it (CHANGELOG v9.06).

### `SPE_WriteOneRegion`

**Signature:** `Sub SPE_WriteOneRegion(info As T_SPEInfo, ByVal r As Long, ByVal regionPos As Long, ByVal destFolder As String, ByVal baseName As String, ByVal regLabel As String)`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** `SPE_ImportSplit`.

**What it does:** Builds a one-block VAMAS text for region r in a new workbook, saves it, runs `CLAM2` on it, then saves and closes it.

**How it works:**
- **VAMAS text** (same template as `ImportSPE_OneFile`, with 1 region and 1 block):
  - 18-line file header: "Ulvac-Phi,Inc.", instrument, operator, YYYYMMDD experiment ID (PC platform only), 3 comment lines, `NORM`, `REGULAR`.
  - 50 fixed block lines: technique XPS, source, $h\nu$, pass energy, work function, species/transition, abscissa "Binding Energy" eV with start and step, ordinate "Intensity" c/s, sensitivity, number of points, min/max.
  - The data: float32 LE or float64 BE according to `info.isPC`, then "end of experiment".
- **Workbook:**
  - Workbook name: `destFolder & baseName & "_" & regLabel & ".xlsx"`.
  - Calls `Workbooks.Add`, renames the sheet to `Vamas_<name>` (at most 25 + 6 characters), calls `grantFileAccess` on Mac, and saves as `.xlsx`.
  - Writes the text to column A.
- **Analysis:** sets `testMacro = "debug"` and calls `CLAM2`. CLAM2 reaches `LoadVAMAS`, which creates the BE/intensity sheet.
- **Errors in CLAM2** are caught locally (`CLAM2Err`): a message box, then the workbook is still saved.
- Finally closes the workbook with `SaveChanges:=True`.

**Example:** —

**References:** ISO 14976 (VAMAS).

**Things to know:**
- **Fixed placeholder values:** several VAMAS fields are constants (beam angles 0/90/270, analyser width 200, sample tilt and so on); `LoadVAMAS` ignores them.
- **Sheet rename:** the `Vamas_` rename was added because the default name "Sheet1" broke `LoadVAMAS`'s naming.
- **Error handling (v9.07):** `On Error GoTo 0` before closing prevents an error loop.

### `VGD_ImportSplit`

**Signature:** `Sub VGD_ImportSplit(ByVal path As String)`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** `debugAll` in batch modes 1/2, for files with the extension `.vgd`.

**What it does:** Converts a Thermo Avantage `.vgd` spectrum into a workbook `<file>.xlsx` with a raw KE/intensity sheet, saved next to the source. It does not run the analysis.

**How it works:**
1. Reads the CFB streams `VGDataAxes` (number of points = U32 at offset 20), `VGSpaceAxes` (start KE = float64 at 30, step at 38) and `VGData` (float64 LE intensities).
2. Builds the energy axis $\text{KE}_n = \text{KE}_0 + (n-1)\Delta$.
3. Creates and saves the workbook. Writes `KE/eV` in A1 and "Imported from <name>.VGD (Avantage)" in B1, with the data from row 2.
4. Saves, closes and re-activates the original workbook.

**Example:** debugAll with `Ti2p.vgd` creates `Ti2p.xlsx`. Open it and run the macro, then enter the photon energy when asked.

**References:** [MS-CFB].

**Things to know:**
- **Why no analysis is run:** a `.vgd` file holds no photon energy, and `KeBL` would show an InputBox for every file. `CLAM2` is therefore not called, and the user runs the analysis afterwards.
- **Existing files:** an existing `.xlsx` with the same name is overwritten silently.

### `VMS_ImportSplit`

**Signature:** `Sub VMS_ImportSplit(ByVal path As String)`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** `debugAll` in batch modes 1/2, for files with the extension `.vms` or `.iso`.

**What it does:** Loads a VAMAS text file line by line into a new workbook, saves it as `<file>.xlsx`, and runs `CLAM2`. `CLAM2` dispatches to `LoadVAMAS`, which makes the sheets and `.txt` files.

**How it works:**
1. Creates a workbook with the sheet named after the file (≤ 31 characters).
2. Reads the file with `Line Input`, removing CR and LF from each line (v9.08, CR+LF files on Mac). Lines are buffered and written to column A in one block (v9.07 speed-up).
3. Saves as `.xlsx` (base name ≤ 25 characters, `grantFileAccess` on Mac). This stops `SheetNameAnalysis` from opening a Save-As dialog.
4. Calls `CLAM2` with `testMacro = "debug"`. Errors are caught locally (`VMS_CLAM2Err`), and the workbook is still saved.
5. Closes, then re-activates the original workbook.

**Example:** —

**References:** ISO 14976.

**Things to know:**
- **Why not `Workbooks.Open`:** Excel on Mac shows a file-converter dialog for `.vms`/`.iso` files.
- **Unreadable VAMAS files:** a file `LoadVAMAS` cannot read only logs `errVAMAS` and does not stop the batch.

### `XY_ImportSplit`

**Signature:** `Sub XY_ImportSplit(ByVal path As String)`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** Called by `debugAll` (modes 1/2 in adv; the default mode in std/pub) for each selected file whose extension is `.xy`.

**What it does:** Batch import of a `.xy` file: every region becomes its own saved and analysed workbook, as `SPE_ImportSplit` does for `.spe` files.

**How it works:**
1. Remembers the active workbook name; `On Error GoTo` a local handler.
2. `XY_ParseFile`, `XY_BaseName`.
3. For each region: label = `XY_SafeLabel(regName)`; if the label was already used in this file (case-insensitive), `_2`, `_3`, ... is appended. Calls `XY_WriteOneRegion`, then `DoEvents`.
4. Re-activates the original workbook.
5. On a parse error: message box "Could not import ...", then re-activates the original workbook.

**Example:** In debugAll mode 1, selecting `sample.xy` with regions Survey, C1s, O1s writes `sample_Survey.xlsx`, `sample_C1s.xlsx`, `sample_O1s.xlsx` in the same folder.

**References:** —

**Things to know:** The error message box waits for a click and so pauses the batch. Identical in all tiers.

### `XY_WriteOneRegion`

**Signature:** `Sub XY_WriteOneRegion(info As T_XYInfo, ByVal r As Long, ByVal destFolder As String, ByVal baseName As String, ByVal regLabel As String)`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** Called by `XY_ImportSplit` once per region.

**What it does:** Creates, analyses, saves and closes one workbook for one `.xy` region.

**How it works:**
1. `vmsArr = XY_BuildVamas(info, r, r, baseName)`.
2. `Workbooks.Add`; renames the first sheet `Vamas_<baseName_regLabel>` (the part after `Vamas_` cut to 25 characters).
3. On Mac, `grantFileAccess` for the target path; saves as `<destFolder><baseName>_<regLabel>.xlsx` (alerts off, so an existing file is overwritten).
4. Writes the VAMAS array to column A, sets `testMacro = "debug"` (no prompts) and calls `CLAM2` under a local error trap.
5. If `CLAM2` fails: a message box says the region could not be fully analysed but the raw data was saved; `testMacro` is cleared.
6. Disarms the trap and closes the workbook with `SaveChanges:=True`.

**Example:** `Call XY_WriteOneRegion(info, 2, "C:\xy\", "sample", "C1s")` → `C:\xy\sample_C1s.xlsx`.

**References:** —

**Things to know:** Mirrors `SPE_WriteOneRegion`. The trap is disarmed before `Close` so a failing close cannot loop back into the handler. Identical in all tiers.

### `DebugAll_OpenTarget`

**Signature:** `Function DebugAll_OpenTarget(ByVal fullPath As String, ByVal wbName As String) As Boolean`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** Called by `debugAll` for each target workbook that is not already open.

**What it does:** Opens one batch target and returns False if it cannot be opened, so `debugAll` can skip a corrupted file and report it at the end instead of stopping.

**How it works:**
1. Turns `DisplayAlerts` off (no "repair?" prompt), `Workbooks.Open fullPath` under `On Error Resume Next`.
2. If `wbName` is now open: makes all its windows visible. If any window was hidden (files saved hidden by older "comp" runs), it saves the workbook once with `ScreenUpdating` temporarily on so the visible state is stored. Activates it and returns True.
3. If Excel opened something else (e.g. a repaired copy under another name), that workbook is closed unsaved and the function returns False.
4. Restores `DisplayAlerts`.

**Example:** `If Not DebugAll_OpenTarget(CStr(target), "run01.xlsx") Then showError = showError & "run01.xlsx: corrupted" & vbCrLf`

**References:** —

**Things to know:** Added in v9.07. It is a separate Function so its error trap does not change `debugAll`'s own `On Error` state. `wbName` must be the file name exactly as Excel will show it. Identical in all tiers.

### `debugAll`

**Signature:** `Sub debugAll()`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:**
- **No workbook open:** press the CLAM2 shortcut (Ctrl+Q; Mac Ctrl+Cmd+E as set up by the user). `Initial` gets error 91 and calls `debugAll`.
- **Triggers typed in a sheet, then Ctrl+Q** (handled in `SheetNameAnalysis`, which sets `testMacro` and calls `debugAll`):

| Cell | Text | `testMacro` | Mode | Purpose | Tiers |
|---|---|---|---|---|---|
| Graph A1 | `debug` | debugGraph | −1 | apply this Graph sheet's parameters to other raw files | all |
| Graph A1 | `debugn` | debugGraphn | −1 | add this reference spectrum for normalisation to other files | all |
| Graph A1 | `char` | debugChar | −2 | apply per-sample Char values from the `samples` sheet to other .xlsx | std, adv |
| Graph A1 | `vamas` | debugVamas | 5 | export several workbooks into one VAMAS sheet | all |
| Fit D1 | `debug` | debugFit | −1 | fit other raw files with this Fit sheet's parameters | all |
| Fit D1 | `debuga` | debugShift | −1 | fit files in sequence, each starting from the previous result | all |
| Fit D1 | `debugf` | debugPara | −2 | copy RSF settings into the Fit sheets of other .xlsx | all |
| Fit D1 | `debugc` | debugCopy | −3 | copy the complete fit setup to other .xlsx and refit | adv |
| Fit D1 | `debugp` | debugPrev | −3 | as debugc, but each file's result is the source for the next | adv |

**What it does:** Batch processing: runs the EX3ms analysis (`CLAM2`) on many files in sequence, converting raw data to analysed .xlsx workbooks, or copying graph/fit parameters from the current workbook to many others. At the end it reports how many files were processed and which ones failed.

**How it works:**
1. **Set-up.** Sets `backSlash` ("/" on Mac, "\" on Windows) unconditionally. Builds the element list H…Cm (`arrXPS`) and Auger series `KLL, LMM, MNN, NOO, KVV, LVV, MVV, NVV, OVV` (`arrAES`).
2. **Mode (`modex`).** From `testMacro` (table above). Otherwise (adv only) an input box: `0` EX3ms command, `1` XPS txt/xls/csv/spe/vgd/xy files, `2` folder, `6` NCTC XPS, `7` ME dat→xlsx (default 1). Hidden modes in the adv code: `3` (.mca), `4` (re-run .xlsx), `9` (charts → PowerPoint), `10`–`13` (fixed fit sequences), `20`–`22` (developer extractions). std/pub show no prompt and use mode 1.
3. **File selection.**
   - Mac: mode 2 → AppleScript `choose folder` + extension prompt + `listfiles`; mode 3 → "mca"; 6/7 → any file; ≤ −2, 0, 4–9, 20 → .xlsx; 1 → "spevgdtxt" (public.data + .xlsx); others → "txt". Then one `grantFileAccess(OpenFileName)` call.
   - Windows: mode 2 → folder picker + extension prompt + `listfiles`; mode 1 → `GetOpenFilename` with "All Supported" (`*.txt;*.xls*;*.csv;*.spe;*.vgd;*.vms;*.iso;*.xy`, kept under Excel's 255-character limit); ≤ −2, 0, 4–9, 20 → *.xlsx; 3 → *.mca; 6/7 → all files.
   - A single String result is wrapped in an array. An empty array or no selection shows a message box and exits.
4. **Mode-specific preparation.**
   - Mode 0: asks for a command `[sheet]range;value(+increment)`, e.g. `[Graph]L4;` (copy that range from every file into a new workbook, one row block per file) or `[Fit]B2;5+0.1` (write 5, 5.1, 5.2, … into that cell of each file).
   - Mode ≤ −1: the active workbook is the source (`wbX`); `shgX` = its Graph sheet; `shfX` = its Fit sheet (`Fit_BE<range>` if the trigger was typed on such a sheet). The prefix `Norm_`/`Diff_`/`Edge_`/`Extr_`/`Lcmb_` of the data name is kept for the targets. For debugPara, `C1` = Fit rows 14–19 (+`sftfit2`), columns A:B.
   - Mode 5: deletes and recreates `Vms_<data>` with `formatVamas`.
5. **Elements.** Mode −1 takes `ElemX` from the source Graph sheet (row 51, column `para+9`). Modes 1/2 ask once for elements if the global `ElemX` is empty ("Blank detects element in filename"). Cancel stops the batch with a message.
6. **Batch lock.** `screenLockCount += 1`, `ScreenUpdating` and `EnableEvents` off for the whole loop.
7. **Per file:**
   - Skips the source workbook itself. In the debug + X modes (mode < 0, adv) the host workbook is also matched by name, so it is skipped even when another workbook is active (9.11).
   - Modes 1/2: `.spe` → `SPE_ImportSplit`, `.vgd` → `VGD_ImportSplit`, `.vms`/`.iso` → `VMS_ImportSplit`, `.xy` → `XY_ImportSplit` (extension = text after the last dot); these never go through `Workbooks.Open`.
   - Opens other files with `DebugAll_OpenTarget`; a failure is listed as "corrupted or unreadable".
   - **Modes 1/2:** `.xls` → activates the first sheet whose H1 starts with "Acq" or "Exp" (Avantage export); `.csv` → B1 = "phi" (MultiPak csv); `EELS*.txt` → B1 = "EE/eV", C1 = A1 and column A deleted. Otherwise, if the user left the element box empty, the element is taken from the file name: `yymmdd_hhmm_<El><orb>` (e.g. `111216_0459_O1s` → O), the same with `_stop`, or the last `_`-separated token of 3–5 characters such as `Cu2p`, `Cu2p3` or `ZnLMM` (a token `ig` keeps the typed list; `Su…` is treated as survey). Names not in `arrXPS` are dropped.
   - **Mode −2, debugChar:** for each target, finds the matching row of the host's `samples` sheet (column 3 contains the file name), writes the sample name to the target's `samples` B2, runs "leg", then writes Char = host Graph row 4, column `2+3p` into the target Graph B4 and runs `CLAM2` again; saves and closes. All references go through `wbTgt` (v9.07).
   - **Mode −2, debugPara:** writes `C1` into the target Fit rows 14–19 (+`sftfit2`) A:B, labels D(19+sftfit2) "Corr. RSF" and writes, for each peak column, ratio formulas (`R15C/R14C`, `R15C/R24C`, `R21C/R14C`, `R21C/R24C`) and the corrected-RSF formula
     `=R15C101*(1-(0.25*R12C)*(3*cos(3.14*R24C2/180)^2-1))*R14C*(R3C^R21C2)*R19C2*((R22C2^2/(R22C2^2+(R3C/R19C2)^2))^R23C2)`,
     i.e. $S \cdot [1 - \tfrac{\beta}{4}(3\cos^2\theta - 1)] \cdot \sigma \cdot E^{m} \cdot a \cdot \big(\tfrac{b^2}{b^2 + (E/a)^2}\big)^{c}$ with β, σ, E taken from the peak column and θ, m, a, b, c from column B. Saves and closes.
   - **Mode −3 (debugCopy/debugPrev):** requires `Fit_<data>` in the target (else skipped with a message). Copies host Fit `CY2:CY8` (column 103); if the target was never fitted (`CW8` = 0) also copies B(11–12+sftfit2) and A1:C1 and fits once. Then copies `A1:(24+sftfit2, 4+npeaks)` from the host, sets `CW9` (peak count before) to the host's peak count and copies the stored BG type `CW20:CY20` (v9.08), deletes extra chart objects beyond 3 and runs `CLAM2`. If `strErr` starts with `errFitRuntime`, the file is listed and closed without saving (v9.08). debugCopy saves and closes. debugPrev saves the target, closes the previous source with `DebugPrev_CloseSource` and keeps the just-fitted sheet as the source for the next file; the last one is closed after the loop (9.11). A failing file is closed without saving and the previous good file stays the source.
   - **Mode 4:** activates the data sheet (workbook name, or the data sheet of the first `Graph_` sheet, or a sheet whose A1 starts with "Quanti").
   - **Mode 5:** activates the longest-named `Graph_` sheet and puts "vms" in A1; after `CLAM2` copies the `Ana` sheet column A (from row 19) to the host `Vms_` sheet and increments the block counts in A12 and A18.
   - **Mode 6:** `ExportNCTCsheets`, element from the file name. **Mode 9:** `PushChartsToPPT` (Windows only), close unsaved. **Mode 20:** copies Fit `E1:E8` into the host. **Modes 10–13:** fixed fit recipes (e.g. mode 12 Si 2p: Char −0.25 eV, 3 then 6 peaks with BE differences 0.6/0.97/1.77/2.5 eV and names Si2p3/2…SiO2; mode 13 Au 4f: grating 1200, peaks carried over from the first file).
   - Then `testMacro = "debug"` and `CLAM2`.
   - **Mode −1 after `CLAM2`:** debugGraph copies host Graph `A1:C10` and the database cells (rows 46–47, column `para+11`) and reruns; debugGraphn copies the reference block from column D, sets A1 = "norm", adds a series to chart 1 and then runs the `Norm_` sheet; debugFit/debugShift copy the Fit range rows 11–12, BG/parameter block `A1:C(19+sftfit2)` and `CY2:CY9`, then the peak block `E1:(19+sftfit2, 4+npeaks)` with formats, and fit; debugShift carries BE (row 2), amplitude (row 6) and FWHM (row 4) of each peak from file to file.
   - **Other files in CLAM2/BE mode:** if the BE range contains 284.6 eV (span ≤ 50 eV) → `GetCalibrate("C", "sh", 3)`; if it contains 84 eV → `GetCalibrate("Au", "sh", 2)`.
   - An `strErr` beginning with "err" is added to the report; the workbook is closed with `SaveChanges:=True`. In adv the debug + X modes close each target by its own name (`tgtWb`), not whatever workbook is active (9.11).
8. **End.** Releases the lock, turns screen updating and events on, and shows "Complete N files in batch processes." plus the error list.

**Example:** Close all workbooks, press Ctrl+Q, type `1`, select ten `.txt` files, type `C,O` → each file is converted to `.xlsx` with Graph/Fit/Check sheets, saved and closed; a final box reports "Complete 10 files". Or: fit one C 1s spectrum, type `debug` in D1 of its Fit sheet, press Ctrl+Q and select the other C 1s text files.

**References:** EX3ms user guides ("How to analyze the multiple files", Quick reference trigger table).

**Things to know:**
- Bare `End` statements remain in some branches (e.g. mode 22, the debugChar "Sample sheet is not available" path, and `End` after `Call debugAll` in `SheetNameAnalysis`). `End` resets all module variables and leaves the batch lock unreleased.
- `On Error GoTo SkipOpenDebug` is set for the final `Close` and never cleared; `modex >= -3 Or modex <= 30` is always True (both noted in CHANGELOG v9.07).
- `ElemX` is a module variable: if it still holds a value from an earlier run in the same session, the element prompt is not shown.
- Message boxes inside the import splitters pause the batch until clicked.
- Windows mode 2: cancelling the folder picker raises a runtime error at `.SelectedItems(1)`.
- In modes −2/−3 the unqualified `Cells()` inside `Workbooks(...).Sheets(...).Range(Cells(...))` refer to the active sheet; the code activates the right sheet first, but any change to that order breaks it.
- v9.08: mode −3 now sets the target's "peaks before" counter (`CW9`) and BG type (`CW20:CY20`) from the host so copied peaks are not overwritten by `FitEquations`, and a fit runtime error no longer saves the file.
- 9.09: the `CW9`/`CW20:CY20` copy of mode −3 also reaches std and pub.
- 9.11 (adv): `debugp` closes its targets. Through 9.10 every fitted file stayed open as the next source and was never closed, so all selected workbooks were left open; now, as with `debugc`, only the host workbook stays open. `debug`, `debuga`, `debugf` and the Graph-sheet `debug`/`debugn` close each target by name, and the host workbook is never fitted or closed even if it is in the selection.
- Mac: the `grantFileAccess(OpenFileName)` call is the v8.53 behaviour; the long comment in adv lists four variants that were tried and failed.
- **Tier differences:**
  - **std:** no mode prompt (mode 1, or 3 when any selected file ends in `mca`); no folder mode and no modes 0, 2, 4, 6, 7, 9–13, 20–22; no `debugc`/`debugp` triggers (the mode −3 code is present but unreachable; since 9.09 it has the `CW9`/BG-type copy but not the runtime-error trap); Windows filter also offers `*.mca`; Mac grants both the files and, through `GetGrantTargets`, the parent folders of .spe/.vgd/.vms/.iso files.
  - **pub:** as std, plus no `char` trigger (no debugChar), no `.mca` detection and no element-from-file-name logic (the element prompt defaults to "C,O,Au"); the unreachable mode −3 code also has no missing-Fit-sheet check and truncates names to 25 characters.

### `DebugPrev_CloseSource`

**Signature:** `Sub DebugPrev_CloseSource(ByRef wbName As String, ByVal hostName As String)`  
**Tiers:** adv  
**Called by / how to trigger:** `debugAll` in `debugp` mode (debugPrev, typed in the Fit sheet's D1): after each new target has been fitted and saved (to close the previous one), when the batch stops on a "skip" error, and once after the loop.

**What it does:** Closes the workbook that `debugp` kept open as the fit source for the next file, unless it is the host workbook.

**How it works:** Does nothing if `wbName` is empty. If `wbName` is not `hostName` and is still open, closes it without saving (with alerts off). Then clears `wbName`.

**Example:** `debugp` over five files: each file is saved after its fit, closed when the next file has taken its setup, and the last one is closed after the loop. Only the host workbook stays open.

**References:** —

**Things to know:**
- Nothing is saved here. `debugAll` saves each target right after its fit.
- 9.11: new. Through 9.10 `debugp` left every selected workbook open.

---

## Beamline (BL3.2Ua) tools

### `ExtractionData`

**Signature:** `Sub ExtractionData()`  
**Tiers:** adv  
**Called by / how to trigger:** `TargetDataAnalysis` when A1 of a sheet in a saved workbook starts with `Ext` (e.g. type `ext` in A1 of an empty sheet and press Ctrl+Q).

**What it does:** Collects the ring current Ie and the gold-mesh drain current Ip of every scan from several already-processed CLAM2 workbooks into one table, and plots both against the scan sequence. This shows beam and flux stability across a measurement session.

**How it works:**
1. Asks for `.xlsx` files (`Select_File_Or_Files_Mac` on Mac, `GetOpenFilename` with multi-select on Windows; a single selection is wrapped in an array).
2. For each file: opens it with its window hidden (unless already open), and if it has `Graph_<name>` and `Check_<name>` sheets reads `numData` (Graph row 41, `para+12`) and the number of scans (Graph B8). For each scan p it copies the Ie block (`Check` rows `numData+12` … `2*numData+11`, column 2+p) to column B and the Ip block (rows `2*numData+22` … `3*numData+21`) to column C of the calling sheet, with the label `<file>_<p>` in column A.
3. Closes only files it opened itself (`CloseCompWorkbook`, no save).
4. Deletes existing charts and draws a line chart: Ie (mA) on the primary axis and Ip (pA) on the secondary axis.

**Example:** In a new workbook saved as `session.xlsx`, type `ext` in A1, press Ctrl+Q and select all `.xlsx` files of a beamtime. Columns A–C fill with `file_scan`, `Ie (mA)`, `Ip (pA)`.

**References:** —

**Things to know:**
- Needs Check sheets, i.e. multi-scan CLAM2 files processed with `NoCheck` not `"ON"`.
- Axis limits are set from the last and first rows (`MinimumScale = last value`, `MaximumScale = first value`), which assumes the currents decay over the session; with rising values the plot is clipped.
- v9.07: all reads go through the opened workbook object, so the caller's workbook can no longer be read or closed by mistake.

### `MaxIpCked`

**Signature:** `Sub MaxIpCked()`  
**Tiers:** std · adv  
**Called by / how to trigger:** `SheetNameAnalysis` when A1 of a Graph sheet starts with `ckedip` (C K-edge XAS photon-energy calibration from the gold-mesh Ip).

**What it does:** Finds the photon energy of the maximum of the gold-mesh current Ip near the carbon K edge (284–286 eV) in the `_Ip` workbook of the same measurement and uses it to set the photon-energy shift.

**How it works:** Derives `<base>_Ip.xlsx` from the data name (strips `Norm_`, `_Is`, `_If`), opens it hidden if not already open, reads PE (column A) and Ip (column B) from row 11. Searches 284 ≤ PE < 286 eV for the maximum (and minimum) Ip; $PE_\mathrm{max} = PE + B2$ of the Ip sheet. If the current sheet is itself `_Ip`: sets offset 0, multiplier 0.98 and stores `FitIp` (CW40, `para+14`) so `SheetNameAnalysis` runs the fit-based calibration. Otherwise writes the shift $\Delta = \mathrm{maxPeRef} - PE_\mathrm{max}$ (285.32 eV in adv) to B2 of the original Graph sheet. Closes the `_Ip` file only if it opened it.

**Example:** `Graph_240105_1500_Is` with `ckedip` in A1 → B2 becomes e.g. `0.43` so that the Ip maximum aligns with 285.32 eV.

**References:** Carbon contamination dip in beamline flux at the C K edge (gold-mesh I0), e.g. J. Stöhr, NEXAFS Spectroscopy (Springer, 1992).

**Things to know:** Ends (`End`) if no points are found in 284–286 eV. The `_Ip` workbook must be in the same folder. v9.07: the lookup uses the bare file name, so an already open `_Ip` file is not reopened. std: window 282–286 eV, no minimum search or range check, shift without the Ip-sheet B2, and multiplier $70/I_\mathrm{max}$.

### `ScanCheck`

**Signature:** `Sub ScanCheck()`  
**Tiers:** std · adv  
**Called by / how to trigger:** `FormatCLAM2` for multi-scan CLAM2 files (unless `NoCheck = "ON"`); reruns when the scan selection in B8 of the Graph sheet changes.

**What it does:** Builds the `Check_` sheet with every scan's CPS, ring current Ie, mesh current Ip and CPS/Ip, their averages, and charts, and averages the selected scans for the Graph sheet.

**How it works:**
1. New sheet: four blocks of N+10 rows (CPS, Ie, Ip ×1e12 → pA, CPS/Ip ×1e-12), one column per scan (data rows $22 + (n-1)(N+3)$ of the data sheet), an `Avg` row (mean over points) and an average-over-scans column. Ip is also smoothed with Savitzky–Golay windows 5, 11, 29 (`_sg05`, `_sg11`, `_sg29` columns). One chart per block vs KE, series named `Scan#n`.
2. If `ScanRangeCheck` selected scans (`numscancheck > 0`): the last column of each block becomes the mean of the selected scans, $\bar y_i = \frac{1}{n}\sum_{s \in S} y_{s,i}$ (scans beyond the total are ignored), and `dataKeData`/`dataIntData` point at the CPS/Ip average, which `PlotCLAM2` then uses. A message reports "n/total" scans when fewer are used.

**Example:** B8 = `[1-3,5]` on the Graph sheet, Ctrl+Q → the plotted spectrum is the average of scans 1, 2, 3 and 5.

**References:** Savitzky–Golay: https://doi.org/10.1021/ac60214a047

**Things to know:** Exits early (no rebuild) if the Check sheet exists and no selection is given. std: no Savitzky–Golay columns and fewer chart settings.

### `EngBL`

**Signature:** `Sub EngBL()`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** `TargetDataAnalysis` for BL3.2Ua grating-scan files (A2 `Energ...`) and manual `GE/eV` (grating scan) or `FE/eV` (photodiode flux) imports.

**What it does:** Plots a grating/photon-energy scan normalised to ring current, or converts a photodiode current to photon flux, with major grid lines at the undulator harmonics.

**How it works:**
1. Asks for the U60 gap (default 26.5 mm; outside 25–200 → 26.5). Cancel asks for the first-harmonic energy instead (0–300 eV, default 40). Skipped in `debug` mode.
2. Undulator formulas written to the Graph sheet (gap → E1, or E1 → gap):
   $$B = A_0 + A_1 e^{A_2 g},\quad K = 0.934\,\lambda_u B,\quad E_1[\mathrm{eV}] = \frac{950\,E^2[\mathrm{GeV}]}{\lambda_u[\mathrm{cm}](1+K^2/2)}$$
   ($\gamma$ = 1.2 GeV, $\lambda_u$ = 6 cm; inverse $K = \sqrt{2(950\gamma^2/(E_1\lambda_u) - 1)}$, $g = \ln((B-A_0)/A_1)/A_2$).
3. Data: `GE/eV` – PE, Ip and Ie (if C1 = `Ie`); `FE/eV` – PE, photodiode current, and quantum efficiency `QuantumEfficiencyPD(PE)` written to column C of the data sheet; DAQ files – PE, Ip (×1e12 → pA), Ie from row 12.
4. Normalisation: $I_p\,[\mathrm{pA}]/I_e\,[\mathrm{mA}] \times 100$ (pA per 100 mA; invalid Ie → 100). Flux: $\Phi = I/(1.6\times10^{-19}\,QE)$ photons/s.
5. Graph sheet with PE shift (B2), gap (B3), E1 (B4), offset/multiplier, calibrated block, log-scale chart (linear in `debug`) with major unit = E1, then `SheetCheckGenerator`.

**Example:** Grating scan 30–300 eV at gap 26.5 mm → grid lines every E1 ≈ 40 eV show which harmonic each flux peak is.

**References:** X-ray Data Booklet, section 2.1, https://xdb.lbl.gov/; IRD AXUV100 photodiode quantum efficiency (Opto Diode Corp.).

**Things to know:** Only the first scan is plotted (message if more). v9.07: `imax` is Long (overflow above about 16k points fixed). std/pub: no `FE/eV` flux mode; pub has no scan-count message.

### `ScanRangeCheck`

**Signature:** `Sub ScanRangeCheck()`  
**Tiers:** std · adv  
**Called by / how to trigger:** `FormatCLAM2` (CLAM2 multi-scan files) and `PhotoBL` (XAS), with B8 of the Graph sheet as input.

**What it does:** Parses the scan-selection text `[list]` into the list of scan numbers to average.

**How it works:** Requires `[` … `]` and only digits, `,` and `-`. Items are split at `,`; `a-b` expands to every scan from a to b (also descending). Scans outside 1 … `scanNumR` are dropped. The numbers are stored in the module array `ratio(1…n)` and `numscancheck = n`; text without brackets gives `numscancheck = -1`, invalid text 0.

**Example:** `[1,2-4,7]` with 6 scans → scans 1, 2, 3, 4 (7 is dropped), `numscancheck = 4`.

**References:** —

**Things to know:** Reuses the module array `ratio`, which `FitCurve` also uses for amplitude ratios. Identical in std apart from debug lines.

### `ObbCheck`

**Signature:** `Sub ObbCheck(totalDataPoints As Long)`  
**Tiers:** std · adv  
**Called by / how to trigger:** `FormatCLAM2`, for multi-scan BL3.2Ua (CLAM2) data, only when the constant `NoCheck` in `CLAM2` is edited to `"Obb"` (the default is `"OFF"`).

**What it does:** Builds a `Time_<data>` sheet that puts all scans on a time axis and plots count rate, ring current, normalised counts, photon flux and fluence against time. It is used to follow beam damage and dose.

**How it works:**
- Start date and time come from data A3/A4; the sampling time is characters 11–13 of A14.
- Elapsed time per point: $t_n = a_1\cdot1.0199\,(n+p-1)$ s, where 1.0199 is the estimated time per sample and one extra sample is assumed between scans.
- Columns: KE, #scan, Time, Elapse, CPS, Ie (mA), Ip (pA), CPS/Ip, # ph./s, Fluence.
- Photon rate (×10⁹ ph/s) from the gold-mesh drain current:
  $$N_{ph}=\frac{I_p[\mathrm{pA}]\times10^{-21}}{1.6\times10^{-19}\,q_e\,(1-T)}$$
  with $q_e$ = 0.063162 electrons/photon and mesh transmission T = 0.65 (from `CLAM2`).
- Fluence is the running sum $F_n = F_{n-1}+N_{ph,n}(t_n-t_{n-1})$.
- Five charts (CPS, Ie, CPS/Ip, flux, fluence), each with Ip on the secondary axis and a time axis in hh:mm:ss.

**Example:** Set `NoCheck = "Obb"` in `CLAM2`, open a 10-scan C 1s file and press Ctrl+Q. `Time_<file>` shows the decay of CPS/Ip over the 10 scans.

**References:** —

**Things to know:**
- No beam size is applied (1 mm² is assumed).
- $q_e$ is fixed at the 39.5 eV value; the other values in the code comments are not used.
- Elapsed seconds were changed from `CInt` to `CLng` in v9.07 (the old code overflowed after about 9 h).
- The time spent here is added to `skipTime` (adv).

---

### `PhotoBL`

**Signature:** `Sub PhotoBL()`  
**Tiers:** std · adv  
**Called by / how to trigger:** `TargetDataAnalysis` (Ctrl+Q on a BL3.2Ua XAS data file) when:
- A2 starts with `Photo` or `Quick`, and D7 is not `Photon Flux`; or
- A2 starts with `Energ` and F7 is empty (simple XAS).

**What it does:** Averages the scans of a BL3.2Ua NEXAFS/XAS file and builds the Graph, Check and Photo sheets: TEY (Is/Ip) or TFY (If/Ip) against photon energy, its derivative, and per-scan diagnostics. In fluorescence mode it also writes `_Is`, `_Ip` and `_If` workbooks and text files.

**How it works:**
- **Mode** is detected from the header:
  - F7 = `If` → fluorescence. Three passes jump back to `LoopIf`: `Is` (TEY), `Ip` (mesh current), `If` (TFY).
  - F7 = `GAP` → varied-gap scan (`VG`).
  - H7 = `Upstream Gap` → Quick XAS; the grating-encoder energy is used as x.
  - Otherwise → fixed-gap TEY (`EY`).
- **Averaging.** Each scan is a block of `numData`+3 rows. `ScanRangeCheck` reads a scan selection in B8 (e.g. `[1,2-4]`). Blocks are transposed into the Photo sheet (one column per scan plus Avg); "Inf"/"NaN" averages become blank. A message shows if fewer scans are complete than recorded.
- **Normalisation** to 100 mA ring current: $I_x \to I_x\cdot10^{12}/I_e\cdot100$ (pA per 100 mA), with $I_e$ = 100 mA if missing. Negative-current modes (MCP counting, photodiode) are sign-flipped.
- **Graph sheet:** PE, Ab (Is/Ip, If/Ip or Ip), and De (derivative). The derivative is the least-squares slope over points $n-1 \ldots n+wf$ (wf = "Smoothing" points, B3, default 4):
  $$\frac{dy}{dE}\Big|_n=\frac{N\sum E y-\sum E\sum y}{N\sum E^2-(\sum E)^2}$$
  The lower block applies PE shift B2 and offset/multiplier B9/C9.
- **Check sheet:** Ie, Ip, Is, Is/Ip, "Calc. Is/Ip" (Is/Ip rescaled into the Is range), and If equivalents. Each block has its own PE shift, offset and multiplier.
- **Undulator box** for EY/Is (InputBox only for `GE/eV` data, default gap 26.5 mm):
  - $B = A_0 + a_1 e^{a_2 g}$
  - $K = 0.934\,\lambda B$
  - $E_1 = 950\,E_e^2/\big((1+K^2/2)\lambda\big)$
  - $A_0$ = −0.00044463, $a_1$ = 1.0975, $a_2$ = −0.02624, $E_e$ = 1.2 GeV, λ = 6 cm. The inverse (energy → gap) is used if the gap is cancelled.
- **Output:** the Photo sheet is deleted for single scans. In fluorescence passes the workbook is saved or copied as `_If`/`_Is`/`_Ip.xlsx`, and `ExportCmp` + `Convert2Txt` write text files.

**Example:** Open `C_K_edge_001.txt` (A2 = "Photon energy scan…") and press Ctrl+Q. `Graph_C_K_edge_001` shows Is/Ip with the derivative, and `Check_` shows Ip, Is and Ie; then `ElemXPS`/`PlotElem`/`FitCurve` run.

**References:** Standard planar-undulator first-harmonic formula, e.g. *X-ray Data Booklet* §2.1 (LBNL).

**Things to know:**
- The "Smoothing" value is the global `wf` (work function, default 4), reused as the derivative window.
- The Sub saves and renames workbooks and sheets, closes open `_Is`/`_If`/`_Ip` workbooks without saving, and uses `On Error Resume Next` around these steps.
- std differs in small ways: it tests MCP mode on Avg(If/Ip) instead of Avg(If), fills only the Ab column of the lower block, and has extra `Debug.Print` lines.
- With `NoCheck = "ON"` the Photo and Check sheets are skipped.

---

### `PEEMCheck`

**Signature:** `Sub PEEMCheck()`  
**Tiers:** adv  
**Called by / how to trigger:** `TargetDataAnalysis` when A2 starts with `H bin` (PEEM XAS export from BL3.2Ub/PEEM, 2013 format).

**What it does:** Plots the PEEM drain current (Id) against photon energy, normalised to 100 mA ring current, and the ROI intensities divided by Id.

**How it works:**
- Counts the `ROI` rows after row 12 (iCol = number of ROIs).
- Detects whether an `Ie` column exists (files before Feb 2013 have none, q = 1). Reads PE, Id, ROIs and Ie after the header; the scan count comes from column B and incomplete last scans are dropped.
- Id: with Ie, $I_d\cdot10^{14}/I_e$ (pA per 100 mA); otherwise $I_d\cdot10^{12}$ (pA).
- Graph sheet: PE, PE + shift (B2), offset/multiplier (B9/C9).
- Check sheet: raw ROIs, ROIs/Id, and Ie with Id.

**Example:** Open a PEEM `.txt` with A2 = "H bin…" and press Ctrl+Q. `Graph_` shows Id (pA/100 mA) against PE, and `Check_` shows the ROI #1…#n curves.

**References:** —

**Things to know:** It only plots the first set of complete scans. With `NoCheck = "ON"` it deletes the Check sheet without checking that it exists, which can raise an error.

---

### `QuantumEfficiencyPD`

**Signature:** `Function QuantumEfficiencyPD(Cx As Variant) As Single`  
**Tiers:** adv  
**Called by / how to trigger:** `PhotonFlux` and `EngBL` (`FE/eV` photodiode data).

**What it does:** Returns the quantum efficiency (electrons per photon) of the beamline AXUV100 photodiode with an Al 40 nm filter at photon energy `Cx` (eV).

**How it works:** Piecewise cubic $QE = c_0 + c_1E + c_2E^2 + c_3E^3$:

| E (eV) | c0 | c1 | c2 | c3 |
|---|---|---|---|---|
| 25 < E < 73.1 | −0.11995 | 0.18828 | −1.9762e−5 | 4.7059e−6 |
| 73.1 ≤ E < 74.3 | 485.58 | −6.4243 | 0 | 0 |
| 74.3 ≤ E < 171 | 25.174 | −0.37451 | 0.0021591 | −2.0826e−6 |
| 171 ≤ E < 1252 | −55.722 | 0.43315 | −1.7609e−4 | 6.4671e−8 |
| otherwise | 1 | 0 | 0 | 0 |

**Example:** `Cells(n+1,3) = QuantumEfficiencyPD(C1(n,1))`

**References:** —

**Things to know:** In std the same coefficients are written inline in `PhotonFlux`. Outside 25–1252 eV it returns 1.

---

### `PhotonFlux`

**Signature:** `Sub PhotonFlux()`  
**Tiers:** std · adv  
**Called by / how to trigger:** `TargetDataAnalysis` when A2 starts with `Photo`/`Quick` and D7 = `Photon Flux` (photodiode scan).

**What it does:** Converts a photodiode current scan into photon flux (photons/s per 100 mA ring current) against photon energy, and shows the undulator gap / first-harmonic energy.

**How it works:**
- InputBox for the U60 gap (default 26.5 mm). If it is cancelled, a second box asks for the first-harmonic energy (20–300 eV, default 40). The same undulator relations as in `PhotoBL` are written to Graph B3/B4, with B and K in hidden cells (row 41/42, col `para`+14).
- For each point, with $I_{PD}$ in A and $I_e$ in mA (100 if missing):
  $$\Phi=\frac{I_{PD}/I_e\times100}{1.6\times10^{-19}\,QE(E)}$$
  using `QuantumEfficiencyPD` at the shifted energy.
- Graph: log y-axis spanning whole decades of column D, x-axis rounded to multiples of the harmonic energy.
- Check sheet: PE, PD, Ie, PF, cPF and QE, in three charts.

**Example:** Scan the photodiode, open the file, press Ctrl+Q and enter 30 (mm). `Graph_` shows the flux, for example 10¹¹–10¹² ph/s/100 mA.

**References:** —

**Things to know:**
- It stores the gap in the global `wf` and the harmonic energy in `char`, overwriting the work-function and charge globals for that run.
- Only the first scan is used (a message shows if there are more).
- std has the QE coefficients inline.

---

### `ManualScan`

**Signature:** `Sub ManualScan()`  
**Tiers:** std · adv  
**Called by / how to trigger:** `TargetDataAnalysis` when A2 starts with `Beam ` (one picoammeter) or `Scan ` (two meters; the data are shifted by 1 column and 2 rows).

**What it does:** Plots a manual motor or position scan of beamline currents (Ip, Is, Im) against position, normalised to ring current or as a ratio Is/Ip.

**How it works:**
- Finds the start, end and step of the position column, skipping a half-finished first scan.
- Picks the columns from character 26 of A5: `+` → picoammeter + electrometer (Is, Ip, Im); `r` → electrometer only (Is); otherwise Is + Ip.
- Scales currents by $10^{iRow}$ with $iRow = -3((e-3)-1)$, where e is the decimal exponent of max(Is), and labels the unit with `OrderOfMagnitude` (m, u, n, p, …).
- With iRow = 0 it plots $I/I_e\times100$; otherwise Is/Ip.
- Rounds the axis to multiples of `char` (1–10, default 10).
- Builds Graph (Po, Po + shift, Ab) and Check sheets.

**Example:** Open a "Beam position" scan and press Ctrl+Q. `Graph_` shows Is/Ip against position (a.u.).

**References:** —

**Things to know:**
- The exponent expression maps to a unit prefix only when 12 − 3e is a multiple of 3 between −18 and 18. For raw currents far below 1 (e.g. 1e−12 A) the scale factor is very large and the label has no prefix, so check the y-axis.
- In the `+` mode the second ratio uses Is/Ip where Im/Ip was probably intended; this array is not shown anyway.
- An `ElseIf` that repeats the `Pico + Electro` test can never be reached.
- The global `iRow` (row shift) is overwritten.

---

### `M0scan`

**Signature:** `Sub M0scan()`  
**Tiers:** std · adv  
**Called by / how to trigger:** `TargetDataAnalysis` when A2 starts with `M0 Po` (M0 mirror position scan).

**What it does:** Plots the drain current Ip (µA per 100 mA ring current) against M0 mirror position, for beam alignment.

**How it works:** Position comes from A12…, Ip from B (×10⁶ → µA) and Ie from C (100 mA if missing); $I_p/I_e\times100$. Graph sheet: Po, Po + shift, Ab; the x-axis is reversed if the scan runs downward. Check sheet: Ip and Ie against position.

**Example:** Open an M0 scan and press Ctrl+Q. The maximum of `Graph_` gives the optimum mirror position.

**References:** —

**Things to know:** It sets `pe` = 0 and uses only the first scan (with a message if there are more).

---

### `LoadPEG`

**Signature:** `Sub LoadPEG()`  
**Tiers:** adv  
**Called by / how to trigger:** "Other data" dispatch when A1 starts with `# Input` (PEG grating-efficiency simulation output opened in Excel).

**What it does:** Loads a simulated grating efficiency curve as `PE/eV` data and runs the normal analysis on it, so that it can be compared with measured flux or yield spectra.

**How it works:**
- If A2 is `mode=constantIncludedAngle`, the diffraction order is read from A4 (characters 9 onward, absolute value); otherwise order 1.
- Data start at row 22 (17 columns). The output x is column 1 divided by the order, and y is column 16 (efficiency).
- The source sheet is renamed `Peg_<name>`. A new sheet `<name>` gets `PE/eV` and the values, and then `CLAM2` runs with `testMacro = "debugPEG"`.

**Example:** Open the PEG output, press Ctrl+Q, and a Graph sheet of efficiency against photon energy appears. With `peg` on another Graph sheet, harmonics can be compared (see the Quick reference).

**References:** —

**Things to know:** The column positions (16 for efficiency, 21 header rows) are fixed. B1 of the new data sheet is left empty.

---

---

## Simulation & special analysis

### `Simulation`

**Signature:** `Sub Simulation()`  
**Tiers:** std · adv  
**Called by / how to trigger:** `TargetDataAnalysis` when A1 starts with `Sim`. Type `simulation` in A1 of a blank sheet in a saved workbook and press Ctrl+Q; this creates the `Calc_` sheet. Edit it and press Ctrl+Q again on the `Calc_` sheet (B1 = `XPS` or `XAS`).

**What it does:** Builds a synthetic XPS (or XAS) spectrum from the database peak positions and sensitivity factors of chosen elements, adds a background, writes it to a `Sim_` sheet and runs the normal analysis on it.

**How it works:**
1. First run (B1 not `XPS`/`XAS`): renames the sheet to `Calc_<name>`, writes labels and defaults: PE 650 eV, WF 4, Char 0, KE 100–650 eV step 1, FWHM XPS 5 eV, FWHM AES 10 eV, XPS/AES ratio 0.1, cumulative BG factor 0.05, lognormal A0 = 100, X0 = 3, width 1.5. Then `End`.
2. Second run: reads these cells, sets `testMacro = "escapefit"` and calls `ElemXPS` with B9 as the default element list (the user can edit it in the prompt). The database rows (Graph block row 51, `para+10`…`para+20`) are copied to columns J–T of the Calc sheet; formulas give BE and KE with charging: XPS lines $KE = PE - WF - \mathrm{Char} - BE$, Auger lines $BE = PE - KE$, $KE_\mathrm{char} = KE - WF - \mathrm{Char}$; norm = RSF × ratio. Auger lines with $KE > PE - 50$ get ratio 0, and Auger RSFs are divided by the XPS/AES ratio.
3. Spectrum on a KE grid $x_j = KE_\mathrm{start} + j\,\Delta$: each line adds a Gaussian
   $$y(x) \mathrel{+}= A\,\exp\!\left(-\tfrac{1}{2}\,\frac{(x - x_0)^2}{(w/2.35)^2}\right)$$
   with $w$ = FWHM XPS or AES; a running sum (cumulative intensity from high KE) is kept in a helper column.
4. Background: $y_j \leftarrow y_j + c\,S_j + \frac{A_\mathrm{ln}}{2.51\,\sigma}\exp\!\left(-\frac{(\ln x_j - \mu)^2}{2\sigma^2}\right)$ for $x_j > 0$, where $S_j$ is the cumulative sum (inelastic step, Shirley-like), $c$ = cumulative A0, and the lognormal term models the secondary-electron tail.
5. Writes `KE/eV` (or `PE/eV`) and `PE: <hν> eV` headers to a new `Sim_<name>` sheet and calls `CLAM2` with `testMacro = "debug"`, so the simulated spectrum is plotted and analysed like a measured one.

**Example:** `Calc_test`: B2 = 1486.6, B5 = 0, B6 = 1480, B9 = `C,O,Ti`; Ctrl+Q produces `Sim_test` and `Graph_Sim_test` with C 1s, O 1s, Ti 2p and their Auger lines.

**References:** Lognormal form: https://mathworld.wolfram.com/LogNormalDistribution.html

**Things to know:**
- `wf` is read from B2 (the photon energy) instead of B3; the variable is not used later because the formulas refer to R3C2 directly.
- The constant 2.51 approximates $\sqrt{2\pi}$ and 2.35 approximates $2\sqrt{2\ln 2}$.
- Clicking Cancel in the element prompt leaves an empty spectrum (BG only); `testMacro = "escapefit"` stops `ElemXPS` from creating a Fit sheet.
- std does not reset `testMacro` after the final `CLAM2` call, so `debug` mode can stay on for the next run.

### `FitSAXS`

**Signature:** `Sub FitSAXS()`  
**Tiers:** adv  
**Called by / how to trigger:** `FitCurve` when A1 of the Fit sheet starts with `sa` (`SAXS`), for small-angle X-ray scattering data imported as `ME/eV` (q in column A).

**What it does:** Fits a SAXS curve with the form factor of non-interacting spheres whose radius follows a Gaussian size distribution.

**How it works:** First fit: `descriptSAXSfit` (B2 = C, B3 = mean radius R, B4 = FWHM of the distribution, B7 = 100 radius points, B8 = range factor). `descriptGSConv` fills columns CV… with, for each radius $R_p$ evenly spaced from $R - s\,w/2.35$ to $R + s\,w/2.35$:
$$P(q,R_p) = \left[\frac{3(\sin qR_p - qR_p\cos qR_p)}{(qR_p)^3}\right]^2 \frac{1}{\sqrt{2\pi}\,(w/2.35)}\exp\!\left(-\tfrac12\Big(\frac{R-R_p}{w/2.35}\Big)^2\right)$$
Model: $I(q) = \frac{2.35\,C\,s}{w}\sum_p P(q,R_p)$. Column D = $(y-I)^2/y$. Objective B11 = $\sum r_i^2/(N - n_\mathrm{par})$ with $n_\mathrm{par}$ = CW16 = 3. Solver (accurate settings) over B2:B4: C in 0.1·min … 10·max, R 1 … 100, w within CY3 … CY2. Then `descriptEndfit`, chart styling (data as markers).

**Example:** SAXS of nanoparticles with q in Å⁻¹: A1 = `SAXS` → B3 = mean radius in Å, B4 = FWHM of the radius distribution.

**References:** Sphere form factor: Lord Rayleigh, Proc. R. Soc. A 84, 25 (1910); A. Guinier and G. Fournet, Small-Angle Scattering of X-rays (Wiley, 1955).

**Things to know:** In Abbe mode (A10 italic) only B10 is rewritten, but Solver still minimises B11. Objective cells are written via `.Value` (see `FitEF`). The code notes that column D does not match Python results. v9.07: chart series are deleted from the end (old loop ran past the collection).

### `descriptUDFfit`

**Signature:** `Sub descriptUDFfit()`  
**Tiers:** adv  
**Called by / how to trigger:** `FitUDF`, on the first run (CW8 = 0). The user types `ud` in A1 of a Fit sheet ("User-defined function" fit, used for UPS DOS).

**What it does:** Clears the peak table and writes the initial parameter layout for the user-defined (Fermi-edge + DOS) fit.

**How it works:**
- **Clearing.** Clears C1:BC(15+sftfit2) and the data block from row `20+sftfit`.
- **BE range.** Copies B16/B17 (Start/End) into "BE min" and "BE max" (rows `8+sftfit2`, `9+sftfit2`).
- **Fermi-function column E.** E2 = |Start − End|/2 ("BE"), E4 = 1 (temperature, not bold), E6 = 0.1 (Gaussian width), E8 = 1 (GC norm).
- **BG and DOS polynomials.** BG in column B (B2 = I(startR), B3 = range slope/500) and DOS in column C (C2 = |ΔI|/2, C3 = |ΔI|/range). B6 = 0.5 (power factor, bold).
- **Labels.** A1:B1 = "UDF | Fit". A2:A6 = Int/Slope/Poly2/Poly3 BG/DOS and Power factor. Solve FD/GC, EF range, figure-of-merit labels, and column headers for the fit, least squares, residual %, residual and Abbe difference.
- **Hidden block.** CW8 = 0, #fit parameters CW16 = 7, BG type in CW20:CY20.
- **Comments.** Deletes the old cell comments on A11, A13 and A14.

**Example:** Type `ud` in A1 of `Fit_VB` and run the fit. The parameter layout appears and `FitUDF` starts.

**References:** —

**Things to know:**
- The initial E2 is half the range width, not the midpoint of the range. Set E2 to the expected E_F before the first solve.
- It uses the fixed rows 16/17 for Start/End, which assumes `sftfit2 = 5`.

### `descriptSAXSfit`

**Signature:** `Sub descriptSAXSfit()`  
**Tiers:** adv  
**Called by / how to trigger:** `FitSAXS`, on the first run (CW8 = 0). The user types `sa` in A1 of a Fit sheet ("SAXS" fit).

**What it does:** Sets up the parameter panel for the SAXS particle-size fit and switches the graph to log–log axes.

**How it works:**
- **Clearing.** Clears C1:BC(20+sftfit2) and the data block.
- **Parameters.** B2 = C (scale, 1), B3 = R (radius, 10), B4 = FWHM of the size distribution (1), B5 = start x and B6 = end x (formulas $R \mp \text{FWHM}\cdot f/2.35$), B7 = 100 x points, B8 = std factor $f$ (1).
- **Labels.** A1:B1 = "SAXS | Fit". "Solve chi^2", "Solve LS" and the figure-of-merit labels. Clears A12:B14. CW16 = 3 fit parameters, CW8 = 0.
- **Chart.** Chart 1 gets logarithmic x and y axes with auto scaling, and the y axis crosses at the minimum.
- **Bold.** Un-bolds B3:B5.

**Example:** Type `sa` in A1 of a Fit sheet holding I(q) data and run. Both chart axes become logarithmic.

**References:** —

**Things to know:** B5/B6 are formulas, so they follow R and FWHM. Un-bolding B5 does not make it a free parameter.

### `descriptDSfit`

**Signature:** `Sub descriptDSfit()`  
**Tiers:** adv  
**Called by / how to trigger:** `FitDoubleSigmoid`, on the first run (CW8 = 0). The user types `do` in A1 and `si` in B1 ("Double Sigmoid fit", for UPS cut-offs).

**What it does:** Writes the initial parameters for a fit with two Fermi–Dirac (sigmoid) edges, each with polynomial BG and DOS terms.

**How it works:**
- **Two edges, columns E and F.** Each: E2/F2 = |Start − End|/2 (edge position), E4/F4 = 1000 K (bold, fixed), E6/F6 = 0.1 (Gaussian width), E8/F8 = 1 (GC norm).
- **BG and DOS polynomials.** BG: B2 = I(startR), B3 = slope/500. DOS: C2 = |ΔI|/2, C3 = |ΔI|/range. Labels A2:A7 cover poly orders 0–5.
- **Labels.** A1:C1 = "Double | Sigmoid | Fit" (sets `strBG2` = "si", `strBG3` = "fi").
- **Hidden block.** CW16 = 14 variables, CW8 = 0. Plus the same labels, colours and comment clean-up as `descriptSigfit`.

**Example:** Type `do` in A1 and `si` in B1 of a UPS Fit sheet, then run.

**References:** —

**Things to know:** Both edges start at the same position (half the range width), so they must be separated by hand before the first fit, or Solver may merge them.

### `descriptSigfit`

**Signature:** `Sub descriptSigfit()`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** `FitSigmoid`, on the first run (CW8 = 0). The user types `si` in A1 ("Sigmoid fit + spline BG"), or `si` in A1 with `co` in B1 for the convoluted version. This is used for UPS cut-off and Fermi-edge fitting.

**What it does:** Writes the initial parameter panel for a Fermi–Dirac (sigmoid) edge fit with cubic polynomial BG and DOS terms.

**How it works:**
- **Clearing.** Clears C1:BC(15+sftfit2) and the data block.
- **BE range.** Copies Start/End (B16/B17) to "BE min"/"BE max".
- **Edge parameters, column E.** E2 = |Start − End|/2 (edge energy), E4 = 1000 K (temperature, bold), E6 = 0.1 eV (Gaussian width), E8 = 1 (GC norm).
- **Polynomials.** BG in B2:B5 (B2 = I(startR), B3 = slope/500) and DOS in C2:C5 (C2 = |ΔI|/2, C3 = |ΔI|/range).
- **Labels.** A1 = "Sigmoid". B1 = "Fit", or B1 stays "Convoluted" with C1 = "Fit". A8 = "Norm (FD)". Plus the figure-of-merit and residual column labels.
- **Hidden block.** CW16 = 3 fit parameters, CW8 = 0.
- **Model fitted by `FitSigmoid`.**

$$I(E) = P_{BG}(E - E_F) + \frac{P_{DOS}(E - E_F)}{1 + \exp\!\big(\mp (E - E_F)\cdot 11604.86/T\big)}$$

  The constant 11604.86 K/eV is $e/k_B$.

**Example:** On `Fit_UPS`, type `si` in A1 and run. E2 receives the fitted edge position and E4 the (fixed) temperature.

**References:** —

**Things to know:**
- The initial edge position is half the range width, not the midpoint.
- The Start/End rows 16/17 are hard-coded, assuming `sftfit2 = 5`.
- std does not write the Abbe/R-factor/adjusted-R² labels or the Abbe column header.

### `descriptGSConv`

**Signature:** `Sub descriptGSConv()`  
**Tiers:** adv  
**Called by / how to trigger:** `FitSAXS` (Fit sheet with `SAXS` / `sa` in A1).

**What it does:** Writes the scattering-intensity kernel of non-interacting spheres with a Gaussian size distribution, one column per sphere radius, for the SAXS fit.

**How it works:** For p = 0 … B7−1 (number of radius points), the radius is $R_p = B5 + p\,(B6-B5)/B7$, kept in rows 29–30 of column 100+p. For each q value (column A) the kernel is
$$I_p(q)=\left[\frac{3(\sin qR_p - qR_p\cos qR_p)}{(qR_p)^3}\right]^2\frac{1}{\sqrt{2\pi}\,\sigma}\exp\!\left[-\frac{(B3-R_p)^2}{2\sigma^2}\right],\quad \sigma=B4/2.35$$
This is the sphere form factor weighted by a Gaussian of mean radius B3 and FWHM B4. Formulas are filled down over `startR`..`endR`.

**Example:** —

**References:** Guinier & Fournet, *Small-Angle Scattering of X-rays* (1955) for the sphere form factor.

**Things to know:** It writes into columns CV onward (100+), which must be free. It uses π = 3.14.

---

### `HistogramPlot`

**Signature:** `Sub HistogramPlot()`  
**Tiers:** adv  
**Called by / how to trigger:** Type `hist` (1D) or `hist2d` (2D) in cell A1 of a data sheet and run the main macro. `TargetDataAnalysis` calls `HistogramPlot` when the first 4 characters of A1 are `hist`.

**What it does:** Sorts one or two columns of numbers into a histogram of 20 equal bins and plots each column as a bar chart on a new sheet `Histo_<data sheet>`. With `hist2d` and two columns, it also draws an x0–x1 scatter plot.

**How it works:**
- Reads the data sheet: the number of rows comes from `CountA(A:A)`, so `numData` = rows − 1 (row 1 is a header). Column B is used as a second dataset (`numCol = 1`) only if B2 is numeric.
- Deletes and recreates the sheet `Histo_<strSheetDataName>`. For each dataset k (0 or 1) it uses columns 1+2k and 2+2k and writes:
  - Labels in rows 2–8: `# BIN`, `Initial BIN`, `Size BIN`, `Start BIN`, `End BIN`, `Step BIN`, `# rays`, each with a colour fill.
  - Row 10 headers `Bn<k>`/`Ht<k>`, and the bin table from row 11.
  - Row 8: a `=SUM(...)` formula counting all binned points.
- Bin count and range: `numBin` = `highpe(k)` if it is ≥ 1, else 20. By default the range is the data range:
  $$x_\text{start}=\min(x),\quad \Delta=\frac{|\max(x)-\min(x)|}{N_\text{bin}}$$
  If `bediff(k)` (the "Size BIN") is non-zero, it uses $\Delta$ = `bediff(k)` and $x_\text{start}$ = `ratio(k)` instead.
- Counting rule for bin n (lower edge $x_\text{start}+(n-1)\Delta$, written in the `Bn` column):
  - n = 1: $x \le x_\text{start}+\Delta$, which includes everything below the range.
  - 1 < n < N: $x_\text{start}+(n-1)\Delta < x \le x_\text{start}+n\Delta$.
  - n = N: $x > x_\text{start}+(N-1)\Delta$, which includes everything above the range.
- Charts:
  - Each dataset gets a clustered-column chart with no gap (`GapWidth = 0`). Bar borders are drawn when there are fewer than 200 bins.
  - If the 5th character of `strMode` (the A1 text, e.g. the `2` of `hist2d`) is a digit, the layout switches: the second histogram is turned into a horizontal bar chart (`xlBarClustered`) placed to the right.
  - With `hist2d` and two columns, it also adds an XY scatter of column A against column B from `dataKGraph`.
- Ends with `descriptHidden1`, stores `numCol` in `Cells(45, para + 10)`, clears A1:C1, and runs `End`.

**Example:** Data sheet `run5`: A1 = `hist2d`, A2:A5001 = x positions, B2:B5001 = y positions. Running the macro creates `Histo_run5` with two 20-bin histograms (`Bn0/Ht0` in A:B, `Bn1/Ht1` in C:D) and an x0–x1 scatter plot. Next, type `2d` in A1 of `Histo_run5` to call `Hist2Dbinning`, or `exp` to export.

**References:** —

**Things to know:**
- Only columns A and B are used, and blank cells inside column A shorten the row count (`CountA`).
- `highpe`, `ratio` and `bediff` are `ReDim Preserve`d globals. After the `End` statement resets all globals they are empty, so in practice a run always gives 20 bins over min–max. The "Initial BIN"/"Size BIN" cells (B3/B4) are written, but no code path reads them back to re-bin a 1D histogram. Running the macro again on the `Histo_` sheet only handles `exp` and `2d`.
- The first and last bins are open-ended, so outliers pile up in them.
- `End` stops the whole macro and resets all module variables. `RestoreAppState` is not called on this path.
- The old guides list the histogram mode as `HE/eV`. The v9.11 trigger is the `hist` text in A1.

### `Hist2Dbinning`

**Signature:** `Sub Hist2Dbinning()`  
**Tiers:** adv  
**Called by / how to trigger:** On a `Histo_<name>` sheet made by `HistogramPlot` from two columns, type `2d` in A1 and run the macro. `SheetNameAnalysis` reads the bin counts `highpe(0..1)` from B2 and D2, sets `strSheetAnaName = "Bin2d_<name>"`, and calls it. Running the macro on an existing `Bin2d_` sheet re-enters this path through `CLAM2`.

**What it does:** Builds a 2D histogram (a count matrix) of the (x0, x1) pairs, using the bin edges already on the `Histo_` sheet. It writes the matrix to a new `Bin2d_<name>` sheet and plots it as a 3D surface chart.

**How it works:**
- Reads pairs (x0, x1) from columns A:B of the data sheet, rows 2 to 1+`numData`.
- Reads the bin starts from the `Histo_` sheet: column A (x0) and column C (x1), rows 11 onward. Element 1 of each edge array (row 10, the `Bn` header) is replaced by one step below the first bin start:
  $$e_1 = s_1 - |s_1 - s_2|$$
- Zeroes a `highpe(1)` × `highpe(0)` matrix, then counts every point that falls strictly inside a cell:
  $$C_{k,j} \mathrel{+}= 1 \;\text{ if }\; e^{(0)}_{j} < x_0 < e^{(0)}_{j+1} \;\wedge\; e^{(1)}_{k} < x_1 < e^{(1)}_{k+1}$$
- Writes the counts to B2 onward, the x0 edges across row 1 and the x1 edges down column A, then sets A1 to the text "2D binning data from histo sheet".
- Adds an `xlSurface` chart named "3D surface" (1000×500 pt) with axis titles x0 and x1 and a legend on the right. Clears A1 of the `Histo_` sheet and runs `End`.

**Example:** After `hist2d` on sheet `run5`, type `2d` in A1 of `Histo_run5` and run the macro. The sheet `Bin2d_run5` appears with a 20×20 count table and a surface plot.

**References:** —

**Things to know:**
- **Bins are shifted by one.** The column/row labels are the upper bin edges, so matrix cell j counts the interval $(s_j-\Delta, s_j)$. In the 1D histogram, bin j covers $(s_j, s_j+\Delta]$.
- **Strict inequalities.** Points exactly on an edge are not counted, and neither are points above the last bin start. The matrix total can therefore be lower than `numData`.
- **Runtime scales with all three counts:** it is O(numData × bins0 × bins1).
- Needs two datasets on the `Histo_` sheet.
- Ends with `End`, which resets all globals.

---

## Binary & file helpers

### `SanitizeFileLabel`

**Signature:** `Function SanitizeFileLabel(ByVal s As String) As String`  
**Tiers:** std · adv  
**Called by / how to trigger:** `ExportPHI`, before each `.txt` file name is built.

**What it does:** Replaces characters that are not allowed in Windows/Mac file names with `-`.

**How it works:** Replaces each `/ \ : * ? " < > |` with `-`, one character at a time (the length is unchanged).

**Example:** `SanitizeFileLabel("data_Sn3d5/2")` returns `data_Sn3d5-2`.

**References:** —

**Things to know:** It was added because MultiPak region names such as `Sn3d5/2` made `Open … For Output` fail with "Path not found". With no error handler upstream, that error stopped whole `debugAll` batches.

---

### `ReadFileBytes`

**Signature:** `Function ReadFileBytes(ByVal path As String) As Byte()`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** `ImportSPE_OneFile`, `SPE_ParseFile`, `ImportVGD_OneFile`, `VGD_ImportSplit` and `XY_ReadFileText`.

**What it does:** Reads a whole file into a 1-based byte array.

**How it works:** `Open … For Binary Access Read`, `LOF`, `ReDim B(1 To n)`, `Get #f, 1, B`. Convention used by all the binary helpers: callers pass 0-based file offsets, and each helper adds 1 internally.

**Example:** `b = ReadFileBytes("/Users/me/data/PVF.spe")`, then `b(1)` is the first byte.

**References:** —

**Things to know:** An empty file returns an unallocated array, so `UBound` raises an error; `XY_ReadFileText` traps this. Identical in all tiers.

### `CFB_U16`

**Signature:** `Function CFB_U16(B() As Byte, ByVal off As Long) As Long`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** `CFB_ReadStream`.

**What it does:** Reads an unsigned 16-bit little-endian integer at 0-based offset `off`.

**How it works:** $v = B_{off+1} + 256\,B_{off+2}$.

**Example:** `sectorShift = CFB_U16(fileBytes, 30)` returns 9 (512-byte sectors).

**References:** [MS-CFB] Compound File Binary File Format, Microsoft Open Specifications.

**Things to know:** —

### `CFB_U32`

**Signature:** `Function CFB_U32(B() As Byte, ByVal off As Long) As Double`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** `CFB_ReadStream`, `ImportVGD_OneFile` and `VGD_ImportSplit` (point count).

**What it does:** Reads an unsigned 32-bit little-endian integer at 0-based offset `off` and returns it as a Double.

**How it works:** $v = B_1 + 2^8 B_2 + 2^{16} B_3 + 2^{24} B_4$, computed in Double.

**Example:** `npts = CLng(CFB_U32(axesData, 20))`.

**References:** [MS-CFB].

**Things to know:** The result is a Double on purpose. The chain sentinels `ENDOFCHAIN` (&HFFFFFFFE) and `FREESECT` (&HFFFFFFFF) do not fit in a signed VBA Long.

### `BytesToSingleLE`

**Signature:** `Function BytesToSingleLE(B() As Byte, ByVal off As Long) As Single`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** `ImportSPE_OneFile` and `SPE_WriteOneRegion`, for "Platform: PC" `.spe` intensities.

**What it does:** Converts 4 bytes at 0-based offset `off` into an IEEE-754 float32 (little-endian).

**How it works:** Copies the bytes into the user type `T_Bytes4` and reinterprets them with `LSet` as `T_Single4`.

**Example:** `y = BytesToSingleLE(fileBytes, pos - 1)`.

**References:** IEEE 754.

**Things to know:** Assumes a little-endian CPU, which holds for Windows x86/x64 and Intel/Apple-silicon Macs.

### `BytesToDoubleBE`

**Signature:** `Function BytesToDoubleBE(B() As Byte, ByVal off As Long) As Double`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** `ImportSPE_OneFile` and `SPE_WriteOneRegion`, for older "Platform: UNIX" `.spe` files.

**What it does:** Converts 8 big-endian bytes at offset `off` into a float64.

**How it works:** Reverses the byte order into `T_Bytes8`, then reinterprets with `LSet` as `T_Double8`.

**Example:** `y = BytesToDoubleBE(fileBytes, pos - 1 + 8 * (n - 1))`.

**References:** IEEE 754.

**Things to know:** Assumes a little-endian host.

### `BytesToDoubleLE`

**Signature:** `Function BytesToDoubleLE(B() As Byte, ByVal off As Long) As Double`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** `ImportVGD_OneFile` and `VGD_ImportSplit` (KE start/step and intensities).

**What it does:** Converts 8 little-endian bytes at offset `off` into a float64.

**How it works:** Copies the bytes into `T_Bytes8` and reinterprets them with `LSet` as `T_Double8`.

**Example:** `startKE = BytesToDoubleLE(spaceData, 30)`.

**References:** IEEE 754.

**Things to know:** Assumes a little-endian host.

### `FindBytes4`

**Signature:** `Function FindBytes4(B() As Byte, ByVal B1 As Integer, ByVal b2 As Integer, ByVal b3 As Integer, ByVal b4 As Integer, ByVal startAt As Long) As Long`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** `ImportSPE_OneFile` and `SPE_ParseFile`, to find the `EOFH` marker of a `.spe` header.

**What it does:** Finds the first position of a 4-byte pattern, searching from `startAt`.

**How it works:** A linear scan. Returns the 1-based position of the match, or 0 if there is none.

**Example:** `FindBytes4(b, 69, 79, 70, 72, 1)` finds the ASCII "EOFH".

**References:** —

**Things to know:** —

### `BytesToAsciiString`

**Signature:** `Function BytesToAsciiString(B() As Byte, ByVal startPos As Long, ByVal endPos As Long) As String`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** `ImportSPE_OneFile` and `SPE_ParseFile` (the `.spe` text header).

**What it does:** Converts a range of 1-based byte positions into a string, one character per byte.

**How it works:** Pre-sizes the string with `String(n, " ")`, then sets each character with `Mid$(…) = Chr$(B(i))`. Returns "" if `endPos < startPos`.

**Example:** `hdr = BytesToAsciiString(b, 1, eofhPos - 1)`.

**References:** —

**Things to know:** Only meant for short text (a few KB). Bytes ≥ 128 map through `Chr$` using the system code page.

### `SplitLinesSafe`

**Signature:** `Function SplitLinesSafe(ByVal s As String) As Variant`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** `ImportSPE_OneFile` and `SPE_ParseFile`.

**What it does:** Splits text into lines whatever the line ending (CRLF, LF or CR).

**How it works:** Replaces CRLF with LF and CR with LF, then calls `Split(…, vbLf)`.

**Example:** `SplitLinesSafe("a" & vbCrLf & "b")` returns `("a","b")`.

**References:** —

**Things to know:** —

### `TokenizeWS`

**Signature:** `Function TokenizeWS(ByVal s As String) As Variant`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** `ImportSPE_OneFile`, `SPE_ParseFile`, `SPE_ExtractFirstNumber` and `XY_ParseFile`.

**What it does:** Splits a string on runs of spaces.

**How it works:** Trims, collapses double spaces until none are left, then calls `Split(s, " ")`.

**Example:** `TokenizeWS("0.959040    11.75")` returns `("0.959040","11.75")`.

**References:** —

**Things to know:** Tabs are not treated as separators; callers such as `XY_CleanLine` convert them first.

### `CFB_ReadChain`

**Signature:** `Function CFB_ReadChain(fileBytes() As Byte, fat() As Double, ByVal startSector As Long, ByVal sectorSize As Long, ByVal totalSize As Long) As Byte()`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** `CFB_ReadStream`: for the directory, the mini-stream, the mini-FAT and large streams.

**What it does:** Follows a regular FAT sector chain in an OLE2 (MS-CFB) file and returns the joined bytes.

**How it works:**
- Collects sector numbers along `fat(sec)` until a sentinel value ≥ 4294967293 (ENDOFCHAIN, FREESECT, FATSECT, DIFSECT) or 100 000 sectors.
- Copies each sector from file offset $512 + \text{sec}\cdot\text{sectorSize}$.
- Trims the result to `totalSize` (−1 means no trim).

**Example:** `dirBytes = CFB_ReadChain(fileBytes, fat, firstDirSector, 512, -1)`.

**References:** [MS-CFB] Compound File Binary File Format (Microsoft).

**Things to know:** The sector base of 512 is correct for version-3 files (512-byte sectors). Version-4 files (4096-byte sectors) would need a sector base of 4096, which is not handled. Avantage `.vgd` files are version 3.

### `CFB_ReadMiniChain`

**Signature:** `Function CFB_ReadMiniChain(miniStreamBytes() As Byte, miniFat() As Double, ByVal startSector As Long, ByVal miniSectorSize As Long, ByVal totalSize As Long) As Byte()`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** `CFB_ReadStream`, for streams smaller than the mini-stream cutoff (4096 bytes).

**What it does:** Same as `CFB_ReadChain`, but follows the mini-FAT inside the in-memory mini-stream (the root entry's data).

**How it works:** Builds the mini-sector chain from `miniFat`, copies 64-byte mini-sectors from offset $\text{sec}\cdot\text{miniSectorSize}$ in `miniStreamBytes`, and trims to `totalSize`.

**Example:** —

**References:** [MS-CFB].

**Things to know:** —

### `CFB_ReadEntryName`

**Signature:** `Function CFB_ReadEntryName(dirBytes() As Byte, ByVal baseOff As Long, ByVal nameLenBytes As Long) As String`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** `CFB_ReadStream`.

**What it does:** Reads the name of a 128-byte CFB directory entry.

**How it works:** Number of characters = `nameLenBytes \ 2 − 1` (the terminating null is excluded). It takes the low byte of each UTF-16LE code unit.

**Example:** Returns `"VGData"` for that entry.

**References:** [MS-CFB].

**Things to know:** Only correct for ASCII names, which is all the code needs.

### `CFB_ReadStream`

**Signature:** `Function CFB_ReadStream(fileBytes() As Byte, ByVal streamName As String) As Byte()`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** `ImportVGD_OneFile` and `VGD_ImportSplit`, for the streams `VGDataAxes`, `VGSpaceAxes` and `VGData`.

**What it does:** Returns the raw bytes of a named stream inside an OLE2/MS-CFB compound file (Thermo Avantage `.vgd`). It is a minimal reader written in VBA.

**How it works:**
1. **Header** (0-based offsets): sector shift @30, mini-sector shift @32, number of FAT sectors @44, first directory sector @48, mini-stream cutoff @56, first mini-FAT sector @60, number of mini-FAT sectors @64, number of DIFAT sectors @72. If there are DIFAT sectors, it stops with an error.
2. **FAT:** takes the FAT sector locations from the header DIFAT array (offset 76 + 4i) and reads every FAT sector into `fat()`.
3. **Directory:** reads the directory chain and scans its 128-byte entries for the name (@0), name length (@64), type (@66, 5 = root), start sector (@116) and size (@120).
4. **Stream data:**
   - If the size is ≥ the cutoff, the stream is read through the FAT (`CFB_ReadChain`).
   - Otherwise it loads the root mini-stream and the mini-FAT, then reads the stream with `CFB_ReadMiniChain`.

**Example:** `yData = CFB_ReadStream(ReadFileBytes(p), "VGData")`.

**References:** [MS-CFB] Compound File Binary File Format, Microsoft Open Specifications.

**Things to know:**
- **Errors:** raises `vbObjectError+1` (DIFAT not supported) or `vbObjectError+2` (stream not found).
- **Small files only:** files that need more than 109 FAT sectors are not supported.
- **Version 3 only:** v4 files (4096-byte sectors) are not handled correctly (see `CFB_ReadChain`).
- **Validation:** checked by the author on 7 real `.vgd` files (CHANGELOG v9.05).

### `SPE_LastValue`

**Signature:** `Function SPE_LastValue(headerLines() As String, ByVal key As String, ByVal defaultVal As String) As String`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** `ImportSPE_OneFile` and `SPE_ParseFile`.

**What it does:** Returns the value of the last `Key: value` line in a `.spe` header whose key matches exactly (case-insensitive), or `defaultVal` if none matches.

**How it works:** Splits each line at the first `:` and compares the trimmed key. It keeps the last match because the "Full" library of regions comes first in the header and the acquired values come last.

**Example:** `SPE_LastValue(lines, "XraySource", "Al 1486.6 mono")`.

**References:** —

**Things to know:** —

### `SPE_AllValues`

**Signature:** `Function SPE_AllValues(headerLines() As String, ByVal key As String) As Variant`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** `ImportSPE_OneFile` and `SPE_ParseFile` (key `PlatenDesc`).

**What it does:** Returns every value of a key, in file order, as a 0-based String array. If the key is absent it returns an empty array (`UBound` = −1).

**How it works:** Same key test as `SPE_LastValue`, collecting all matches.

**Example:** `p = SPE_AllValues(lines, "PlatenDesc")`, then `If UBound(p) >= 0 Then …`.

**References:** —

**Things to know:** —

### `SPE_FindLastNoSpectralRegIdx`

**Signature:** `Function SPE_FindLastNoSpectralRegIdx(headerLines() As String) As Long`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** `ImportSPE_OneFile` and `SPE_ParseFile`.

**What it does:** Returns the index of the last header line whose key is exactly `NoSpectralReg`, or −1 if there is none.

**How it works:** An exact key match, so `NoSpectralRegFull` is ignored. The region definitions (`SpectralRegDef:`) that follow this line describe the acquired regions.

**Example:** —

**References:** —

**Things to know:** —

### `SPE_ExtractFirstNumber`

**Signature:** `Function SPE_ExtractFirstNumber(ByVal s As String, ByVal defaultVal As Double) As Double`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** `ImportSPE_OneFile` and `SPE_ParseFile`.

**What it does:** Returns the first token of a free-text value that is numeric, or `defaultVal` if there is none.

**How it works:** Splits with `TokenizeWS`, then returns `CDbl` of the first token that passes `IsNumeric`.

**Example:** `"Al 1486.7 mono"` gives 1486.7. `"40.04 W"` gives 40.04.

**References:** —

**Things to know:** `IsNumeric` and `CDbl` follow the system locale. On a system that uses a decimal comma, "1486.7" may be read wrongly.

### `XY_ReadFileText`

**Signature:** `Function XY_ReadFileText(ByVal path As String) As String`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** `XY_ParseFile` (SPECS Prodigy `.xy` import).

**What it does:** Reads a whole text file as a string, one byte per character, and handles byte-order marks.

**How it works:**
- Reads the file with `ReadFileBytes`. An empty file returns "".
- Skips a UTF-8 BOM (EF BB BF).
- For UTF-16LE (FF FE), takes every second byte starting at byte 3.
- Copies the remaining bytes into a pre-sized string; NUL bytes become spaces.

**Example:** `txt = XY_ReadFileText("/data/sample.xy")`.

**References:** —

**Things to know:** v9.07 fix: the first version used `Get #f, 1, <String>`, which does not map one byte to one character on Mac Excel, so every `.xy` file failed with "No energy/intensity data blocks were found".

### `listfiles`

**Signature:** `Function listfiles(ByVal sPath As String, ext As String) As Variant`  
**Tiers:** adv  
**Called by / how to trigger:** Called by `debugAll` mode 2 (folder batch) on Mac and Windows, after the user picks a folder and types an extension.

**What it does:** Returns the full paths of all files in a folder with the given extension.

**How it works:** Adds the path separator (`backSlash`, or `Application.PathSeparator` if empty) to `sPath` if needed, then loops `Dir(sPath & "*." & ext)` / `Dir()` and collects `sPath & name` in a 1-based array. On Mac, if nothing was found, it lists the folder once with `Dir(sPath)` and keeps names whose extension matches case-insensitively (v9.07). Returns Empty if no file matches.

**Example:** `OpenFileName = listfiles("C:\data\2026\", "txt")`

**References:** StackOverflow question 31414106 ("Get list of Excel files in a folder using VBA").

**Things to know:** Rewritten with `Dir` instead of `Scripting.FileSystemObject`, which does not exist on Mac and which also left empty slots in the old array. Subfolders are not searched. On Windows, `Dir("*.xls")` also matches `.xlsx` (8.3 name matching). An Empty result makes `debugAll` show "no file(s) were selected". Only in adv (std/pub have no folder mode).

---

## Platform (Mac/Windows) helpers

### `InstanceCount`

**Signature:** `Function InstanceCount() As Integer`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** Called by `Initial` on Windows when the Excel version is below 15 (Excel 2010 or older).

**What it does:** Returns the number of running `Excel.exe` processes.

**How it works:** WMI query `select * from win32_process where name='Excel.exe'` through `GetObject("winmgmts:")` and returns `.Count`.

**Example:** `If InstanceCount > 1 Then Call ExcelRenew`

**References:** MrExcel forum thread "check if Excel already open".

**Things to know:** Windows only (WMI). `Initial` only uses it for old Excel versions, where a text file opened by double-click could start a second Excel instance that did not have the macros (bug workaround dated 2019-03-21). Identical in all tiers.

### `ExcelRenew`

**Signature:** `Sub ExcelRenew()`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** Called by `Initial` (Windows, Excel version < 15) when the active workbook is a `.txt` or `.csv` and more than one Excel instance runs.

**What it does:** Workaround for old Excel versions: saves the text file opened in a second Excel instance as `.xlsx`, closes that instance, and tries to reopen the file in the instance that holds the macros.

**How it works:** Under `On Error Resume Next`: gets the Excel instance of the active workbook, renames the active sheet to `renew`, saves the workbook as `<name>.xlsx` in the same folder, closes it and quits that instance. Then gets the running Excel with `GetObject(, "excel.application")`. If none was found, or it is the same instance, it ends with `End`. Otherwise it opens the `.xlsx` there and runs `PERSONAL.XLSB!CLAM2`. `Initial` recognises the sheet name `renew` on the next run and continues in `debug_renew` mode.

**Example:** —

**References:** access-programmers.co.uk forum thread 253555.

**Things to know:** The name is built by removing the last 4 characters, which is correct for `.txt`/`.csv` only. `.Applocation.Visible` is a typo that is silently ignored under `On Error Resume Next`. adv contains extra code after `End` (create a new instance and open `PERSONAL.xlsb` from the Windows user profile via `UserNameWindows`); it can never run. Ends with `End`, which resets all module variables. Not used with Excel 2013 or later.

### `Select_File_Or_Files_Mac`

**Signature:** `Function Select_File_Or_Files_Mac(ext As String) As Variant`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** Mac file picker used by `debugAll`, `ImportXY`, `ImportSPE`, `ImportVGD`, `GetCompare`, `FitAnalysis`, `FitRatioAnalysis`, `ExtractionData` and `LoadFile2List` (each only when `backSlash = "/"`).

**What it does:** Shows the macOS "choose file" dialog (multi-select) restricted to a file type and returns the selected POSIX paths as an array.

**How it works:** Maps `ext` to a list of Uniform Type Identifiers:
- `xlsx` → `org.openxmlformats.spreadsheetml.sheet`
- `csv` → `public.plain-text`, `public.comma-separated-values-text`
- `txt`, `mca` → `public.plain-text`
- `batch` → plain text + csv + `com.microsoft.excel.xls` (adv/std only; no longer used)
- `spe`, `vgd`, `xy` → `public.data` (no registered UTI exists for these formats)
- `spevgdtxt` → `public.data` + xlsx UTI
- any other value (e.g. "") → no type filter.

Builds an AppleScript `choose file of type {...} with prompt "Please select a file or files" default location <Desktop> with multiple selections allowed`, converts the result to POSIX paths joined by LF, runs it with `MacScript` under `On Error Resume Next`, and returns `Split(result, LF)`.

**Example:** `files = Select_File_Or_Files_Mac("xlsx"): If IsArray(files) Then ...`

**References:** Ron de Bruin, "Select files in Mac Excel" (2016).

**Things to know:**
- On Cancel or any AppleScript error the function returns an uninitialised Variant (not an array), so callers must test `IsArray`.
- `public.data` accepts any file, so the type is not enforced for .spe/.vgd/.xy.
- Combining several specific UTIs ("batch") made the picker fail on Mac; it is kept but unused.
- v9.07: an empty type list no longer produces invalid AppleScript (debugAll modes 6/7).
- `MacScript` is deprecated by Apple/Microsoft but still works in Mac Excel 2016+.
- pub lacks the `batch` branch; otherwise identical.

### `GetSpecialFolderPath_MacScript`

**Signature:** `Function GetSpecialFolderPath_MacScript() As String`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** Called by `SheetNameAnalysis` on Mac when the database path `direc` does not start with `/Users`.

**What it does:** Returns the user's home folder on Mac (e.g. `/Users/name/`), so a relative database path can be made absolute.

**How it works:** For Excel 2016+ (`Version > 14`): AppleScript `POSIX path of (path to home folder)`, with the sandbox part `/Library/Containers/com.microsoft.Excel/Data` removed. For Excel 2011: the HFS path (`Macintosh HD:Users:...`).

**Example:** `direc = GetSpecialFolderPath_MacScript & "Documents/EX3ms/"`

**References:** Ron de Bruin, "Special folders on Mac" (2017).

**Things to know:** Mac only (`MacScript`). The Excel 2011 branch returns an HFS path with ":" separators, which the rest of EX3ms does not handle. Identical in all tiers.

### `FileOrFolderExistsOnMac`

**Signature:** `Function FileOrFolderExistsOnMac(FileOrFolderstr As String) As Boolean`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** Called by `SheetNameAnalysis` (Mac: does `UD.xlsx` exist in the database folder?) and `GetCompare` (Mac, `cked`: does the `Gold_CK` folder exist? std/adv only).

**What it does:** Returns True if a file or folder exists on Mac.

**How it works:** Excel 2011 (`Version < 15`): AppleScript through System Events (`exists disk item`), which avoids the 32-character name limit of `Dir` in Office 2011. Excel 2016+: `Dir(path, vbDirectory)` under `On Error Resume Next`; non-empty means True.

**Example:** `If Not FileOrFolderExistsOnMac(direc & "UD.xlsx") Then MsgBox "Place the database files into ..."`

**References:** Ron de Bruin (2015).

**Things to know:** Mac only. On Excel 2016+ a sandbox permission problem also makes `Dir` return "", which then reads as "does not exist". Identical in all tiers.

### `grantFileAccess`

**Signature:** `Function grantFileAccess(filePermissionCandidates)`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** Called on Mac by `debugAll` (selected files), `SheetNameAnalysis`, `GetOut` and `ExportPHI` (before saving), and by the import writers `ImportXY_OneFile`, `XY_WriteOneRegion`, `SPE_WriteOneRegion`, `VGD_ImportSplit`, `VMS_ImportSplit` (before `SaveAs`).

**What it does:** Asks macOS (through Excel's sandbox API) for permission to read/write the listed files or folders.

**How it works:** Calls `GrantAccessToMultipleFiles(filePermissionCandidates)` under `On Error Resume Next` and returns its result (True if access was granted).

**Example:** `grantFileAccess (Array("/Users/me/data/run1.xlsx"))`

**References:** Warwick University, Dyer, "Excel VBA file open on Mac" (warwick.ac.uk/fac/sci/systemsbiology/staff/dyer/software/excelvbafileopen/).

**Things to know:**
- The argument must be an array of full paths. `GrantAccessToMultipleFiles` shows its own native dialog every time; it cannot tell whether access already exists.
- `Workbooks.Open`/`SaveAs` need the grant on the exact file path; low-level `Open ... For Binary` (used for .spe/.vgd/.vms/.xy) works with a folder grant (see `GetGrantTargets`).
- Errors are hidden, and on error the result is Empty.
- Identical in all tiers.

### `GetUniqueParentFolders`

**Signature:** `Function GetUniqueParentFolders(paths As Variant) As Variant`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** Called by `GetGrantTargets`.

**What it does:** Returns the list of distinct parent folders (with trailing "/") of the given paths.

**How it works:** For each path, takes the text up to the last "/", and adds it if not already in the result. Returns the input unchanged if it is not an array or yields nothing.

**Example:** `GetUniqueParentFolders(Array("/d/a.spe", "/d/b.spe", "/e/c.vgd"))` → `("/d/", "/e/")`.

**References:** —

**Things to know:** Uses "/" only, so it is meant for Mac paths. Identical in all tiers.

### `GetGrantTargets`

**Signature:** `Function GetGrantTargets(paths As Variant) As Variant`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** std and pub: called by `debugAll` on Mac after `grantFileAccess(OpenFileName)`; the result is granted in a second `grantFileAccess` call if it is an array. adv: not called (removed from `debugAll`; see there).

**What it does:** From a list of selected files, returns the parent folders of those files that need a folder-level grant (.spe, .vgd, .vms, .iso), or Empty if there are none.

**How it works:** Extension = text after the last "."; if it is one of `spe, vgd, vms, iso` (case-insensitive) the path is kept. The kept paths are reduced with `GetUniqueParentFolders`.

**Example:** `t = GetGrantTargets(OpenFileName): If IsArray(t) Then grantFileAccess (t)`

**References:** —

**Things to know:** These formats are read with low-level `Open ... For Binary/Input`, and macOS's grant dialog cannot show unregistered file types as selectable items, so the folder is granted instead. `.xy` is not in the list. The adv comments record that adding this second grant call in adv's `debugAll` did not cure the "workbook opens, then nothing happens" symptom on Mac, so adv went back to one call; std/pub still make both calls. Identical code in all tiers.

---

## Utilities

### `GetNoiseRemover`

**Signature:** `Sub GetNoiseRemover(varNS As Long)`  
**Tiers:** adv  
**Called by / how to trigger:** `PlotCLAM2` when the stored noise threshold (Graph row 42, `para+14`) is > 0. Set it by typing `noise` (threshold 5) or `noise8` (threshold 8) in A1 of a Graph sheet and pressing Ctrl+Q.

**What it does:** Removes single-point spikes (e.g. cosmic-ray or electronic glitches) from the Graph intensity column.

**How it works:** For each interior point $j$ of column C (rows 11 … 10+N):
$$a = \left|y_j - \tfrac{1}{2}(y_{j-1}+y_{j+1})\right|,\qquad b = |y_{j-1} - y_{j+1}|$$
If $a/b > \mathrm{varNS}$ (or $b = 0$ and $a > 0$), $y_j$ is replaced by $\tfrac{1}{2}(y_{j-1}+y_{j+1})$. Comparisons use the original values (no cascading). Writes the result back and stores `varNS` in row 42, column `para+14`.

**Example:** `noise3` removes more aggressively than the default `noise` (5).

**References:** —

**Things to know:** The range is read with unqualified `Cells`, so it works only while the Graph sheet is active (always true when called from `PlotCLAM2`). End points are never changed. v9.07 fix: equal neighbours no longer cause a division-by-zero error.

### `RestoreAppState`

**Signature:** `Sub RestoreAppState()`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** From almost every early exit of the pipeline (`Call RestoreAppState: Exit Sub`), from `GetOut`, `ReleaseBatchLock` and `FitCurve`'s error handler.

**What it does:** Puts Excel back into its normal interactive state after the macro has switched off screen updating, events and automatic calculation.

**How it works:** If `testMacro` does not start with `debug` and `screenLockCount <= 0`, sets `Application.ScreenUpdating = True` and `Application.EnableEvents = True`. Always sets `Application.Calculation = xlCalculationAutomatic`.

**Example:** `If Len(strErr) > 0 Then Call RestoreAppState: Exit Sub`

**References:** —

**Things to know:** Idempotent and cheap. While `debugAll` runs a batch (or the `ckedip` sequence runs), `screenLockCount > 0` keeps the screen frozen until the batch ends. Introduced in v9.05; identical in all tiers.

### `FitErr_Pct`

**Signature:** `Function FitErr_Pct(ByVal errv As Single, ByVal oriv As Single) As String`  
**Tiers:** adv  
**Called by / how to trigger:** `FitError` (report lines).

**What it does:** Returns the relative error in percent as text, $100\,\mathrm{errv}/\mathrm{oriv}$ formatted `0.0`, or `n/a` when the parameter value is 0.

**How it works:** `If oriv <> 0 Then Format(errv*100/oriv, "0.0") Else "n/a"`.

**Example:** `FitErr_Pct(0.05, 2.5)` → `"2.0"`; `FitErr_Pct(0.05, 0)` → `"n/a"`.

**References:** —

**Things to know:** Added in v9.07; the old inline expression raised Overflow (0/0) for a free parameter equal to 0.

### `ExistSheetInWb`

**Signature:** `Function ExistSheetInWb(wb As Workbook, sheetName As String) As Boolean`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** Helper. Called many times by `EachComp` (comparison loop) and by `ExtractionData`.

**What it does:** Returns True if the given workbook contains a sheet with exactly the given name.

**How it works:** Loops `r = 1 To wb.Sheets.Count` and compares `wb.Sheets(r).Name = sheetName` (case-sensitive `=` comparison). Exits on the first match.

**Example:** `If ExistSheetInWb(wbTarget, "Graph_" & strSheetDataName) Then wbTarget.Sheets("Graph_" & strSheetDataName).Activate`

**References:** —

**Things to know:** Exists because `ExistSheet` checks the implicit `ActiveWorkbook`. When `EachComp` hides the window of a comparison workbook it has just opened, Excel hands `ActiveWorkbook` back to the caller's workbook, so `ExistSheet` could return True for a sheet that exists only in the caller. The result was a "Subscript out of range" error at `Sheets(strCpa).Activate`. This function always checks an explicit workbook reference. The name match is case-sensitive, unlike Excel's own sheet-name lookup. Identical in all three tiers.

### `CloseCompWorkbook`

**Signature:** `Sub CloseCompWorkbook(ByVal wbName As String)`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** Called by `EachComp` (every exit path for a comparison workbook), `MaxIpCked` and `ExtractionData`.

**What it does:** Closes a comparison workbook that the macro opened only to read data, without saving it. If an older version had saved that file with a hidden window, it repairs the file once.

**How it works:**
1. Returns at once if `WorkbookOpen(wbName)` is False.
2. Makes every window of the workbook visible (`w.Visible = True`, errors ignored).
3. If `"|" & wbName & "|"` is in the module-level string `compRepairList`, which `EachComp` fills when it opens a file whose window was saved hidden, it removes the name from the list. It then turns `Application.ScreenUpdating` on for a moment, calls `Workbooks(wbName).Save` so the visible state is stored on disk, and restores `ScreenUpdating`.
4. Calls `Workbooks(wbName).Close SaveChanges:=False`.

**Example:** `Call CloseCompWorkbook("200101_1234_C1s.xlsx")`

**References:** —

**Things to know:** Added in v9.07. Before that, comparison files were saved after their windows were hidden, so later they opened hidden and looked corrupted. A normal comparison file is never saved. Only a file on the repair list is saved, once. The save needs `ScreenUpdating = True`, otherwise Excel can store the window as hidden again. Identical in all tiers.

### `Delsheets`

**Signature:** `Sub Delsheets() ' disabled`  
**Tiers:** adv  
**Called by / how to trigger:** `Initial` (at the start of every Ctrl+Q run) and `GetOut` (at the end of a run).

**What it does:** Deletes the temporary database sheets `XPSFactors`, `AESFactors`, `PICFactors` and `ChemFactors` if they exist in the active workbook.

**How it works:** For each name, `ExistSheet` is checked. The sheet is made visible and deleted with `DisplayAlerts` off.

**Example:** —

**References:** —

**Things to know:** The source comment says "disabled", but the Sub is active and is called twice per run. It is only in adv; std and pub do not delete these sheets here.

---

### `InspectDelimiter`

**Signature:** `Function InspectDelimiter(s As String) As String`  
**Tiers:** adv  
**Called by / how to trigger:** `MultipakSA` and `MultipakSF`.

**What it does:** Guesses the field delimiter of a text line.

**How it works:** Returns `,` if splitting on commas gives 6 or more fields, otherwise space if splitting on spaces gives 6 or more fields, otherwise tab.

**Example:** `InspectDelimiter("C1s,284.6,1.2,3000,0.3,GL")` returns `","`.

**References:** —

**Things to know:** Lines with fewer than 6 fields are always reported as tab-delimited.

---

### `CleanSheetName`

**Signature:** `Function CleanSheetName(ByVal InputName As String) As String`  
**Tiers:** adv  
**Called by / how to trigger:** `ExportNCTC`.

**What it does:** Makes a string usable as an Excel sheet name or file label.

**How it works:** Removes `\ / ? * : [ ]` and spaces, trims, and cuts to 31 characters.

**Example:** `CleanSheetName("C 1s [hi-res]")` returns `C1shi-res`.

**References:** —

**Things to know:** The comment says 7 forbidden characters, but the list also removes spaces.

---

### `TransposeSheet`

**Signature:** `Sub TransposeSheet()      ' Cells(1, 1) = "transpose" to do this macro!`  
**Tiers:** std · adv  
**Called by / how to trigger:** "Other data" dispatch when A1 starts with `transpose`.

**What it does:** Copies the used range of the active sheet, transposed, into a new sheet `TP_<data>`. This is useful when MultiPak saved spectra or fit results in row orientation.

**How it works:** Sets A1 = "Exported to TP", reads `UsedRange`, applies `Application.Transpose`, writes the result into `TP_<strSheetDataName>` (replacing any existing sheet), and clears A1 there.

**Example:** Type `transpose` in A1 and press Ctrl+Q. `TP_<data>` has rows and columns swapped; then use `phi` on it.

**References:** —

**Things to know:** The original A1 is overwritten with "Exported to TP". `Application.Transpose` has element-count limits on old Excel versions.

---

### `test`

**Signature:** `Sub test()      ' Cells(1, 1) = "test" to do this macro!`  
**Tiers:** adv  
**Called by / how to trigger:** "Other data" dispatch when A1 starts with `test`.

**What it does:** Empty development stub; it does nothing.

**How it works:** Declares two variables and returns.

**Example:** —

**References:** —

**Things to know:** It is kept as a hook for trying out code.

---

### `printIntegrate`

**Signature:** `Sub printIntegrate()`  
**Tiers:** adv  
**Called by / how to trigger:** "Other data" dispatch when A1 starts with `integrate`.

**What it does:** Integrates column B over column A with the trapezoidal rule and shows the area.

**How it works:** x = A2:A(n) and y = B2:B(n), where n = non-empty count of column A. It calls `IntegrationTrapezoid`:
$$\int y\,dx \approx \sum_i \frac{(x_{i+1}-x_i)(y_i+y_{i+1})}{2}$$
The result is written to A1 as `IT: <value>` and shown in a message box; then `GetOut` runs.

**Example:** Paste x/y into A2:B500, type `integrate` in A1 and press Ctrl+Q. A1 shows, for example, `IT: 1523.4`.

**References:** —

**Things to know:** The trigger in A1 is overwritten by the result, so type `integrate` again to recompute.

---

### `Interpolate`

**Signature:** `Sub Interpolate()      ' Cells(1, 1) = "intp" to do this macro!`  
**Tiers:** adv  
**Called by / how to trigger:** "Other data" dispatch when A1 starts with `intp`. B1 = number of sub-steps (default 10).

**What it does:** Resamples an x/y table onto a grid k times finer by linear interpolation. This is used, for example, before normalising XAS data that were measured with a coarse step.

**How it works:**
- The step is taken from A3 − A2. For every original interval, k points at step/k are generated; the last x is appended.
- y comes from `pinterp(x, y, x_new, 1)` (forced linear).
- Results are written to D2:E…, with headers `x<A1>_<k>` and `y<A1>_<k>`. Ends with `End`.

**Example:** A2:B101 hold 100 points at 0.2 eV. Type `intp` in A1 and 4 in B1, press Ctrl+Q, and D/E receive 397 points at 0.05 eV.

**References:** E. J. Geyer, PINTERP macro (LGPL), embedded in the code as `pinterp`.

**Things to know:** It assumes a uniform step. For a non-uniform x, the generated grid does not match the data spacing. B1 is rounded to an integer, and text in B1 resets it to 10.

---

### `GetPCA`

**Signature:** `Sub GetPCA()`  
**Tiers:** adv  
**Called by / how to trigger:** "Other data" dispatch when A1 starts with `pca`.

**What it does:** Despite the name, it does not do principal component analysis. It rearranges a 5-column list into side-by-side groups, starting a new group each time column A has an entry.

**How it works:** Reads A2:E(n+1), where n = non-empty count of column C. Rows are copied into L2… The block moves 5 columns to the right whenever the next row has a value in column A. The output range is L2 to row 20, so each group holds at most 19 rows. Ends with `End`.

**Example:** —

**References:** —

**Things to know:** The code after `End` (extracting `Au` rows into L:O) is never reached. Groups with more than 19 rows overflow the array.

---

### `GetClearFormat`

**Signature:** `Sub GetClearFormat()`  
**Tiers:** adv  
**Called by / how to trigger:** Type `clean` in A1 of a sheet and run the macro. `TargetDataAnalysis` calls it when the first 5 characters of A1 are `clean`.

**What it does:** Copies the active sheet's table to a new sheet `KL`. It strips invisible characters and spaces and turns every numeric cell in the data area into $1487 - \text{value}$, a KE↔BE conversion for Al Kα of about 1487 eV.

**How it works:**
- Reads `ActiveSheet.UsedRange`, then deletes and recreates the sheet `KL`.
- For every cell it applies `Trim`, `WorksheetFunction.Clean` and removes all spaces. For non-numeric text it prints the invisible characters to the Immediate window via `Invisible2visible`.
- For rows > 1 and columns > 2:
  - Numeric cells: every non-digit is dropped, the digits are read as `CInt`, and the cell is written as `1487 − value`.
  - Non-numeric cells are emptied.
- Rows 1 and columns 1–2 are copied with `.` removed. Finally A1 is cleared.

**Example:** A pasted Auger KLL table with KE values in columns C onward: type `clean` in A1 and run. The sheet `KL` holds the same layout with $1487-\text{KE}$ in the data cells.

**References:** —

**Things to know:**
- Decimal points are discarded: `1201.5` becomes 12015. It is only meaningful for integer tables.
- `CInt` overflows above 32767.
- The constant 1487 is hard-coded.
- An existing sheet named `KL` is deleted without asking.

### `Differ`

**Signature:** `Function Differ(wf As Single, C1 As Variant, C2 As Variant) As Variant`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** Called by `PlotCLAM2` for AE/eV (Auger) and PE/eV (XAS) data with `wf` = the module variable `wf` (Graph B3, default 4); by `FitAnalysis` (PE mode, width 4) and `EachComp` (FitComp in PE mode, width 4).

**What it does:** Returns the numerical first derivative dI/dE of a spectrum (used for differential Auger spectra and XAS edge derivatives).

**How it works:** `C1` = x column, `C2` = y column (both n×1 arrays). For each point i with numeric y(i) and y(i−1), a straight line is fitted by least squares over $j = \max(1, i-1) \dots \min(n, i+w)$ and its slope is returned:
$$\left.\frac{dI}{dE}\right|_i = \frac{N\sum E_j I_j - \sum E_j \sum I_j}{N\sum E_j^2 - \left(\sum E_j\right)^2}$$
Points that fail the numeric test keep their original y value.

**Example:** `C3 = Differ(4, xArr, yArr)` → slope over points i−1 … i+4.

**References:** —

**Things to know:** The window is asymmetric (1 point back, `wf` points forward), so the derivative is shifted by about `wf/2` points towards higher index. `wf` is not an energy but a point count. Duplicate x values in a window give division by zero. Identical in all tiers.

### `Savitzky`

**Signature:** `Function Savitzky(Drange As Variant, Optional Points As Long = 5)`  
**Tiers:** adv  
**Called by / how to trigger:** Called by `PlotCLAM2` when the Graph sheet smoothing cell (row 43, column `para+14`) is 5, 11 or 29, and by `ScanCheck` (Ip scans: 5-, 11- and 29-point columns `_sg05`, `_sg11`, `_sg29`).

**What it does:** Smooths a column of data with a Savitzky–Golay filter of 5, 11 or 29 points.

**How it works:** `Drange` must be a one-column Range; its `Value2` is read. The smoothed value is
$$y^{s}_i = \frac{1}{D}\sum_{j=-m}^{m} c_j\, y_{i+j}$$
with
- 5 points ($m=2$): $c = (-3, 12, 17, 12, -3)$, $D = 35$;
- 11 points ($m=5$): $c = (-36, 9, 44, 69, 84, 89, 84, 69, 44, 9, -36)$, $D = 429$;
- 29 points ($m=14$): $c = (-351, -216, \dots, 629, \dots, -351)$, $D = 8091$.

At both ends, missing neighbours are replaced by the first or last data value. Returns an n×1 array.

**Example:** `Range("C11:C210") = Savitzky(Range("C11:C210"), 11)`

**References:** A. Savitzky, M. J. E. Golay, "Smoothing and differentiation of data by simplified least squares procedures", Anal. Chem. 36, 1627 (1964), DOI 10.1021/ac60214a047.

**Things to know:** Any other `Points` value returns the text "Points must be 5, 11, or 29". Any error (e.g. a non-Range argument, a single cell, non-numeric cells) returns "Non valid entry- terminating.", which the caller then writes into every cell. The data should be evenly spaced. Only in adv.

### `WorkbookOpen`

**Signature:** `Function WorkbookOpen(WorkBookName As String) As Boolean`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** Helper, used about 30 times (e.g. `debugAll`, `ImportXY`, `XY_ImportSplit`, `XY_WriteOneRegion`, `DebugAll_OpenTarget`, `EachComp`, `CloseCompWorkbook`).

**What it does:** Returns True if a workbook with this name (file name with extension, no path) is open in the current Excel instance.

**How it works:** Tries `Application.Workbooks(WorkBookName).Name` under `On Error GoTo`; any error returns False.

**Example:** `If WorkbookOpen("run01.xlsx") Then Workbooks("run01.xlsx").Activate`

**References:** —

**Things to know:** An empty name returns False. Only the current Excel instance is checked. Identical in all tiers.

### `ExistSheet`

**Signature:** `Function ExistSheet(sheetName) As Boolean`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** Helper, used about 100 times throughout the code.

**What it does:** Returns True if the active workbook has a sheet with exactly this name.

**How it works:** Loops over `Sheets(1..Count)` of the active workbook and compares `Sheets(r).Name = sheetName`.

**Example:** `If ExistSheet("Fit_" & strSheetDataName) Then Worksheets("Fit_" & strSheetDataName).Activate`

**References:** —

**Things to know:** Uses the implicit `ActiveWorkbook`. After a workbook window is hidden, Excel may make another workbook active, so code that works on a just-opened file should use `ExistSheetInWb` instead (see `debugAll`, `EachComp`). The comparison is case-sensitive, while Excel sheet names are not. `Sheets` also includes chart sheets. Same logic in all tiers.

### `pinterp`

**Signature:** `Function pinterp(xtab As Range, ytab As Range, x, Optional Linear)`  
**Tiers:** adv  
**Called by / how to trigger:** Called by `Interpolate` (user types `intp` in A1 of a data sheet; B1 gives the subdivision), with `Linear = 1`.

**What it does:** Interpolates a y value at position x from tabulated (x, y) data, linearly or with a local quadratic.

**How it works:**
- Checks: at least 2 points ("Error1"), equal counts ("Error2"), extrapolation beyond 20 % of the first/last interval ("Error3").
- Finds the interval [lo, hi] containing x by bisection (ascending or descending tables).
- Linear (2 points or `Linear` true): $y = y_{lo} + \dfrac{x - x_{lo}}{x_{hi} - x_{lo}}\,(y_{hi} - y_{lo})$.
- Otherwise the average of the two Newton quadratics through (lo−1, lo, hi) and (lo, hi, hi+1); at an end interval only one quadratic is used:
  $q(x) = y_a + b_1(x - x_a) + b_2(x - x_a)(x - x_b)$, with divided differences $b_1, b_2$.
- Equal x values return "Error4"…"Error8".

**Example:** `=pinterp(A2:A200, B2:B200, 285.3)` in a cell, or `C1(n, 2) = pinterp(dataData, dataKeData, C1(n, 1), 1)`.

**References:** Eric J. Geyer, PINTERP 1.0.1 (LGPL v3), Excel VBA conversion of an OpenOffice macro.

**Things to know:** The bisection uses `/` instead of integer division `\` (noted in CHANGELOG v9.07), so `mid` can be fractional and Range indexing rounds it; results are still right for typical data but the search is not a clean bisection. The variable name `mid` hides the VBA `Mid` function inside this routine. Errors are returned as text, not raised. Only in adv.

### `Invisible2visible`

**Signature:** `Function Invisible2visible(strChar As String) As String`  
**Tiers:** adv  
**Called by / how to trigger:** Called by `GetClearFormat` (only inside a `Debug.Print` for non-numeric cell text).

**What it does:** Debug helper that makes control characters visible, e.g. a tab becomes `{vbTab}`.

**How it works:** For each character, if `Asc` is 0–31 it appends `{name}` from the list `vbNullChar SOH STX ETX EOT ENQ ACK BEL vbBack vbTab vbLf vbVerticalTab vbFormFeed vbCr SO … US`; otherwise the character itself.

**Example:** `Invisible2visible("1.2" & vbTab & "3")` → `"1.2{vbTab}3"`.

**References:** thom.hateblo.jp (2015-11-14).

**Things to know:** Output goes only to the Immediate window. Characters outside the ANSI code page can give a negative `Asc`, and `Chr` of that value raises an error. Only in adv.

### `OrderOfMagnitude`

**Signature:** `Function OrderOfMagnitude(ByVal jousuu As Integer) As String`  
**Tiers:** std · adv  
**Called by / how to trigger:** Called by `ManualScan` to build the unit of the scaled current axis.

**What it does:** Converts a power-of-ten scale exponent into an SI prefix letter.

**How it works:** 3 → "m", 6 → "u", 9 → "n", 12 → "p", 15 → "f", 18 → "a", −3 → "k", −6 → "M", −9 → "G", −12 → "T", −15 → "P", −18 → "E"; any other value → "". The sign is reversed from the usual convention because the argument is the factor the data are multiplied by (data × 10^6 → "u").

**Example:** `OrderOfMagnitude(6) & "A"` → `"uA"`.

**References:** —

**Things to know:** Micro is written as the ASCII letter "u", not "µ". Not in pub (pub has no `ManualScan`).

### `TestSendToLogFile`

**Signature:** `Sub TestSendToLogFile()`  
**Tiers:** std · adv  
**Called by / how to trigger:** adv: called by `SheetNameAnalysis` at every CLAM2 run on Windows (`If backSlash = "\" Then Call TestSendToLogFile`). std: the same call is commented out, so it is not called.

**What it does:** Writes one line per macro run into a usage log: workbook path, sheet name and the command that was run.

**How it works:** Determines the command text:
- `Graph_` sheet: "compare" if D1 = "comp", "update" if A1 = "Grating", otherwise the A1 text.
- `Fit_` sheet: `A1.B1.C1` (the BG setting) if D1 = "Name", otherwise the D1 text.

Builds `<FullName> : <sheet> : <command>` and calls `SendToLogFile`.

**Example:** Typing `comp` in D1 of `Graph_C1s` and pressing Ctrl+Q adds `C:\data\run.xlsx : Graph_C1s : compare <TAB> Friday, Oct 23 2026 - 10:15:02 AM`.

**References:** Wikibooks, "Visual Basic for Applications/Use Log Files from VBA".

**Things to know:** Windows only in practice (`SendToLogFile` uses FileSystemObject). On other sheets the command text is empty. Called only in adv.

### `SendToLogFile`

**Signature:** `Function SendToLogFile(ByVal sIn As String, Optional sLogFilePath As String = "") As Boolean`  
**Tiers:** std · adv  
**Called by / how to trigger:** Called by `TestSendToLogFile`.

**What it does:** Appends a line with the given text and a date/time stamp to a text log file.

**How it works:** Date/time string `Format(Now, "dddd, mmm d yyyy") & " - " & Format(Now, "hh:mm:ss AMPM")`. Default file `direc & backSlash & "User Log File.txt"` (the database folder). Opens it with `Scripting.FileSystemObject.OpenTextFile(path, 8, 1)` (append, create if missing), writes `sIn & vbTab & date & vbCrLf`, closes it, returns True. On error 76 (path not found) it retries with the default path; other errors show a message box and return False.

**Example:** `Call SendToLogFile("test entry")` → line appended to `<database folder>\User Log File.txt`.

**References:** Wikibooks, "Visual Basic for Applications/Use Log Files from VBA".

**Things to know:** Windows only (FileSystemObject is not available on Mac). `direc` already ends with a separator, so the default path contains a double backslash, which Windows accepts. The log grows without limit. Not in pub.

---

## Legacy / not called

### `LoadBinary`

**Signature:** `Sub LoadBinary()`  
**Tiers:** adv  
**Called by / how to trigger:** Nothing calls it (no reference in adv, std or pub). Could only be run by hand from the Macros dialog.

**What it does:** Old test code that dumps the bytes of a fixed binary file into the active sheet.

**How it works:** Opens `F:\temp.bin` for binary read, reads one `Byte` at a time until EOF, and writes byte number $i$ to `Cells(1 + i \ 4, 1 + i Mod 4)`, i.e. four bytes per row.

**Example:** Copy a file to `F:\temp.bin` and run `LoadBinary` from Developer > Macros; the bytes appear as numbers 0–255 in columns A–D.

**References:** —

**Things to know:** Hard-coded Windows path; fails on Mac or if drive F: does not exist. The row/column arithmetic starts at index 1, so the first byte lands in B1 and A1 stays empty. The real binary importers are `ImportSPE`/`ImportVGD` and their helpers.

### `descriptCK0`

**Signature:** `Sub descriptCK0(modef As String)`  
**Tiers:** adv  
**Called by / how to trigger:** Not called anywhere in adv, std or pub. It is the older version of `descriptCK`.

**What it does:** Fills a Fit sheet with a preset 16-peak C 1s K-edge (NEXAFS) model.

**How it works:** `modef`:
- `"rng"`: fit range 278–320 eV in B16:B17.
- `"bg"`: zeroes B4:B6 and makes them bold.
- `"peak"`: sets 16 peaks and max FWHM = 10.
- `"fit"`: sets `strBG1 = "vi"` (Victoreen). Places peaks at 285.38, 286–289 (1 eV steps), 291.65, then 293 eV + 3 eV steps, names them `C1s_a`, `C1s_b`, …, and bolds the energies.

**Example:** —

**References:** —

**Things to know:** Dead code, kept for reference. The active version is `descriptCK` (15 peaks, arctan BG).

### `ShirleyActiveSetup2`

**Signature:** `Sub ShirleyActiveSetup2()    ' simultaneous mode with Poly BG`  
**Tiers:** adv  
**Called by / how to trigger:** Not called anywhere. It is an older form of the `po` branch of `ShirleyActiveSetup`.

**What it does:** Sets up an active polynomial + Shirley BG, with the end-point intensities in B2/B3 instead of C2/C3.

**How it works:** Writes, cell by cell, $B = B6\,[\text{Shirley step from the peak sum, end points } B2/B3] + (1 - B6)(B7 + B8x_n + B9x_n^2 + B10x_n^3)$. B2 and B3 are fixed if bold, otherwise bounded to ±B5 % of the data end intensities. B4 = |B2−B3|/|B16−B17|, B5 = 40.

**Example:** —

**References:** —

**Things to know:** Dead code. It also overwrites B2:B5, which hold the tolerance and iteration parameters in other modes.

### `ShirleyPeakBG`

**Signature:** `Sub ShirleyPeakBG()`  
**Tiers:** adv  
**Called by / how to trigger:** Not called. In `FitCurve` the call for A1 = `sh`, B1 = `pe` is commented out and replaced by `ShirleyBG`.

**What it does:** A Shirley BG built from worksheet formulas. The end-point BG values are averages of several data points, and Solver optimises the Shirley factor.

**How it works:**
- Sets A1:B1 = "Shirley | Peak" and C1 = ABG or BG. Labels Tolerance, Initial A, Final A and Iteration. A₀ is set as in `ShirleyIteratedBG`.
- If the integral is 0, it calls `GetOutFit` and `RestoreAppState` and exits.
- The BG at the anchor end is an average of `ns` data points. The window position depends on how the fit range sits relative to the data edge.
- Column CU holds $|I_{i\pm1} - B_{i\pm1}|$ and column C holds $B_i = B_{anchor} + A\sum CU$.
- Solver minimises B11 by changing B4 in [−1, 1].

**Example:** —

**References:** Shirley 1972.

**Things to know:** Dead code. It is not in the Excel menu and has no keyword.

### `ShirleyIteration2`

**Signature:** `Function ShirleyIteration2(Tol As Single, iA As Single, C1 As Variant, C2 As Variant, mode As String) As Variant`  
**Tiers:** adv  
**Called by / how to trigger:** Not called. The only reference is its own return assignment.

**What it does:** An older Shirley iteration that adjusts a scale factor A instead of using the Proctor–Sherwood normalisation.

**How it works:** Repeats up to 1000 times:
1. Builds $B_n = B_{anchor} + A\sum (I - B)$ cumulatively, from the high-KE end for BE data.
2. Updates $A \leftarrow A\,[1 + 0.25\,(I_{far} - B_{far})/I_{far}]$.
3. Stops when $|\Delta A| <$ Tol and returns the BG, with `A0` = A.

It fails with `strErr = "errOverIte"` (1000 iterations or BG > 10⁶) or `"errOverA"` (|A| > 100 and |sum| > 100). On failure it switches B1 or C1 to "ABG" and resets CW8 to 0.

**Example:** —

**References:** Shirley 1972.

**Things to know:** Dead code. It also prints to the Immediate window on every call.

### `TangentArcBG2`

**Signature:** `Sub TangentArcBG2()`  
**Tiers:** adv  
**Called by / how to trigger:** Not called anywhere.

**What it does:** An older arctan background on a normalised x axis.

**How it works:** B2 = Y offset, B3 = Y multiple, B4 = X multiple, B5 = X offset. $x_n$ goes to column CU. $B = m\,[y_0 + \arctan(k_x(x_n - x_0))]$. Solver minimises B11 over B2:B5 with $k_x \le 2$. Bold cells are fixed.

**Example:** —

**References:** —

**Things to know:** Dead code, replaced by `TangentArcBG`.

### `SolverSetupWithResults`

**Signature:** `Sub SolverSetupWithResults()`  
**Tiers:** std · adv  
**Called by / how to trigger:** Not called. The only call, in `FitCurve`, is commented out.

**What it does:** A debugging Solver setup that pauses after each trial (StepThru).

**How it works:** `SolverReset`, then MaxTime 100 s, Iterations 10, Precision 1e-6, Convergence 1e-4, StepThru = True.

**Example:** —

**References:** —

**Things to know:** Dead code. With StepThru on, every iteration calls the ShowRef callback (Reason 1).

### `SolverResults`

**Signature:** `Sub SolverResults()`  
**Tiers:** adv  
**Called by / how to trigger:** Not called. The call in `FitCurve` is commented out.

**What it does:** Runs Solver and keeps or discards the result according to the Solver return code, with a message box for each error.

**How it works:** `results = SolverSolve(UserFinish:=True, ShowRef:="SolverIteration")`.
- Codes 0, 1, 2, 3 and 10: `SolverFinish KeepFinal:=1` (keep the result).
- Codes 4–9, 11 and 13: `KeepFinal:=2` (restore the original values) and a message box explaining the error.
- Then `Calculate`.

**Example:** —

**References:** Excel Solver return codes (SolverSolve).

**Things to know:** Dead code. It uses the callback `SolverIteration`, whose True/False meaning is reversed compared with `ShowTrial` (see `SolverIteration`).

### `SolverIteration`

**Signature:** `Function SolverIteration(Reason As Integer)`  
**Tiers:** adv  
**Called by / how to trigger:** Used only as the ShowRef callback of `SolverResults`, which is itself never called.

**What it does:** Intended to continue on a step-through pause and stop on Solver limits.

**How it works:** Reason 1 returns `xContinue` (= False); Reasons 2–5 return `xStopRunning` (= True).

**Example:** —

**References:** —

**Things to know:** The constants are reversed relative to Solver's contract, where True means Continue and False means Stop. If this callback were wired in, Solver would stop at a step-through pause and keep running past its limits. Dead code.

### `DelDupsheets`

**Signature:** `Sub DelDupsheets(strSheetName As String) ' disabled`  
**Tiers:** adv  
**Called by / how to trigger:** Nothing calls it in adv, std or pub.

**What it does:** Deletes one named sheet if it exists.

**How it works:** `ExistSheet(strSheetName)` → make visible → `Delete` with alerts off.

**Example:** `Call DelDupsheets("Graph_test")`

**References:** —

**Things to know:** Legacy and not called. Other routines repeat the same three-line pattern inline.

---

### `descriptGLConv`

**Signature:** `Sub descriptGLConv()`  
**Tiers:** adv  
**Called by / how to trigger:** Nothing calls it.

**What it does:** Unused prototype for a numerical Gaussian–Lorentzian convolution matrix per peak.

**How it works:** For each peak p (0..`j`−1) and each data point k, it writes a column at 100 + p(N+10) + k. The column holds a Lorentzian (FWHM row 5, centre row 2) at $x_k$, times $\frac{\sqrt{2\pi}\cdot2.35}{w_G}\exp[-\frac12((x-x_k)/\sigma)^2]$, with $w_G$ from row 4.

**Example:** —

**References:** —

**Things to know:** Legacy and not called. It would write $N^2$ formulas per peak.

---

### `descriptGFConv`

**Signature:** `Sub descriptGFConv()`  
**Tiers:** adv  
**Called by / how to trigger:** Nothing calls it.

**What it does:** Unused prototype for a numerical Gaussian convolution of a Fano (Breit–Wigner) line per peak.

**How it works:** Same matrix layout as `descriptGLConv`, but the kernel is the Fano profile $((q w/2 + x_k - x_0)^2)/((w/2)^2+(x_k-x_0)^2)$ (q = row 7, w = row 4) times a Gaussian of FWHM row 5.

**Example:** —

**References:** Fano, Phys. Rev. 124, 1866 (1961), doi:10.1103/PhysRev.124.1866.

**Things to know:** Legacy and not called.

---

### `ThermoAvg4BL`

**Signature:** `Sub ThermoAvg4BL()`  
**Tiers:** adv  
**Called by / how to trigger:** Nothing calls it; `ThermoAvg5BL` replaced it.

**What it does:** Older importer for Thermo Avantage (Alpha110) Excel exports. It split every spectrum of every "Acquisition/Experiment" sheet into its own workbook and collected all spectra in `sum.xlsx`.

**How it works:** It scans sheets whose H1 starts with `Acq`/`Exp`, reads the number of spectra (D8) and the BE/KE flag (A17; `Bin` → BE, CRR mode → AE). Each spectrum column becomes a sheet (`BE/eV` or `KE/eV` header), which is saved as `<name>.xlsx`, and pairs of columns are copied into `sum.xlsx`. Avantage 4.87 row layouts are handled with offsets.

**Example:** —

**References:** —

**Things to know:** Legacy and not called. In the `Ele` branch `numSheets` is never set, so its sheet loop would not run.

---

### `ScanDivide`

**Signature:** `Sub ScanDivide()`  
**Tiers:** adv  
**Called by / how to trigger:** Nothing calls it. Its dispatch line (D1 starts with `Elapse`, i.e. the `Time_` sheet from `ObbCheck`) is commented out.

**What it does:** Averaged the `Time_` sheet data (CPS, Ie, Ip, CPS/Ip, photons/s) over a user-given number of scans and added a cumulative fluence column.

**How it works:**
- InputBox for the number of scans (default = last value in column B).
- Each of the 5 quantities is averaged in groups of k = ⌊N/scans⌋ points into columns L–R. Fluence is the cumulative sum of the averaged photon rate.
- The `ObbCheck` charts are moved aside.

**Example:** —

**References:** —

**Things to know:** Legacy and not called. The old notes describe this feature ("ctrl+q to input the normalized scanned number in the sheet Time_"), but v9.11 does not reach it.

---

### `GetKEAugerX`

**Signature:** `Sub GetKEAugerX()`  
**Tiers:** adv  
**Called by / how to trigger:** Nothing calls it in adv, std or pub.

**What it does:** A leftover fragment that estimates Auger kinetic energies (ABC transitions) from a table of core-level binding energies.

**How it works:** It loops over shells p and k relative to the row index j and the globals `g` and `q`. When the element names in column 1 match, it writes a transition label built from `strLabel` (e.g. K1L2V) and a kinetic energy. These are the standard three-level estimates:
$$E_{KE}(ABV)\approx E_A - E_B - \tfrac{\text{char}}{2},\qquad E_{KE}(ABC)\approx E_A - E_B - E_C$$
The energies come from column 3 of `C1`, and the results go to `C2`.

**Example:** Not usable as is.

**References:** —

**Things to know:** `C1` and `C2` are declared locally and never filled, so a call would fail at once (type mismatch on `UBound`/indexing an Empty Variant). It looks like code cut out of an older Auger-energy routine. Legacy.

### `GetKEAuger`

**Signature:** `Sub GetKEAuger()`  
**Tiers:** adv  
**Called by / how to trigger:** Nothing calls it in adv, std or pub.

**What it does:** A second, unfinished variant of `GetKEAugerX` that averages spin-orbit partner levels when it estimates Auger kinetic energies.

**How it works:**
1. Searches up to 25 rows ahead for the spin-orbit partner `iRow` of row j (same column 2 and column 5 + 1).
2. Writes a `…VV` label with $E = E_j - \text{char}$.
3. Writes ABV and ABC estimates using the averaged levels:
   $$E_{KE}\approx E_A - \tfrac12(E_B+E_{B'}) - \tfrac12(E_C+E_{C'})$$
   For an ABV transition the last term is replaced by $\text{char}/2$.
4. Clears negative energies.

A code comment notes that transition metals, which skip the highest orbital, are not handled correctly.

**Example:** Not usable as is.

**References:** —

**Things to know:** Same problem as `GetKEAugerX`: the local `C1`/`C2` are never assigned, so it cannot run. Legacy.

### `VPII`

**Signature:** `Sub VPII()`  
**Tiers:** adv  
**Called by / how to trigger:** Nothing calls it. The comment `Cells(1, 1) = "test" to do this macro!` is outdated: the `test` trigger calls `Sub test`, not `VPII`.

**What it does:** A one-time tool that split a PHI VersaProbe II line table into two sheets.

**How it works:**
- Reads `ActiveSheet.UsedRange`. In column 2, removes the column-1 element symbol from the start of the name.
- Rows whose remainder starts with a space go to `VA_<data>`, with the remainder in column 2 and columns 1, 3–5 copied.
- Other rows go to `VP_<data>`. Rows that are `NULL` or equal to the element symbol are skipped.
- Sets `strErr = "end"`.

**Example:** —

**References:** —

**Things to know:** Legacy. Both target sheets are deleted and recreated without asking.

### `ExtractSubFuncCode`

**Signature:** `Sub ExtractSubFuncCode()`  
**Tiers:** adv  
**Called by / how to trigger:** Nothing calls it.

**What it does:** A developer utility that listed the `Function` declaration lines of VBA source pasted into a sheet.

**How it works:** Takes the row count from sheet `LoadCLAMv739_exl`, reads column A of the active sheet over that many rows, and copies every line starting with `Fun` to a new sheet `Test`.

**Example:** —

**References:** —

**Things to know:**
- Legacy, and tied to a v7.39 sheet name.
- It fails if sheet `LoadCLAMv739_exl` does not exist.
- The row count and the data come from different sheets unless that sheet is the active one.

### `LoadFile2List`

**Signature:** `Sub LoadFile2List()`  
**Tiers:** adv  
**Called by / how to trigger:** No code calls it. Run it from the Macros menu.

**What it does:** Asks for one or more files and writes a list of them into the active sheet: number, parent folder, file name and full path.

**How it works:**
- File selection: on Mac it uses `Select_File_Or_Files_Mac("txt")`. On Windows it first changes to the workbook's folder, then calls `GetOpenFilename(MultiSelect:=True)`.
- Writes the title "List of selected files" in A1 and headers in row 2: No., Directory, File name, Extracted, Full name.
- From row 3, writes the full paths into column E. Each path is split on `backSlash` to fill column B (parent folder) and column C (file name).

**Example:** Run it on an empty sheet and select 30 spectra. Rows 3–32 list them.

**References:** —

**Things to know:**
- Column D ("Extracted") is left empty; the code for it is commented out.
- v9.07 fixed the hard-coded `"\"` separator, so the macro now works on Mac.
- If no workbook is saved yet, the Windows `ChDrive` call can fail.

### `LoadTXT2Merge`

**Signature:** `Sub LoadTXT2Merge()`  
**Tiers:** adv  
**Called by / how to trigger:** Nothing calls it.

**What it does:** Intended to open several text files and stack their rows (columns A:D from row 2) into one sheet `strSheetGraphName` of workbook `wb`.

**How it works:** For each file in `OpenFileName`, it opens the file as a workbook, copies A2:D(last row) to the next free row of the target sheet, and closes the file without saving.

**Example:** —

**References:** —

**Things to know:** `OpenFileName` is a local Variant that is never assigned, so `For Each` fails immediately. This is a non-working fragment; legacy.

### `LoadWC2Merge`

**Signature:** `Sub LoadWC2Merge()`  
**Tiers:** adv  
**Called by / how to trigger:** Nothing calls it.

**What it does:** A variant of `LoadTXT2Merge` that stacks columns A:G of each file under a title row holding the file's sheet name. It skips files whose base name is 2 characters long.

**How it works:** Same loop as `LoadTXT2Merge`. Each block is pasted one row below the title, and the next block starts 1 row after the previous one ends.

**Example:** —

**References:** —

**Things to know:** Same defect as `LoadTXT2Merge`: `OpenFileName` is never assigned, so the routine cannot run. Legacy.

### `LoadVAMAS2`

**Signature:** `Sub LoadVAMAS2()`  
**Tiers:** adv  
**Called by / how to trigger:** Nothing calls it. It is the older fixed-offset VAMAS reader that `LoadVAMAS` replaced.

**What it does:** Splits a VAMAS file on the active sheet into one tab-separated `.txt` file per block, then reports the list of files in a message box.

**How it works:**
- **Header offsets:** walks the header with offsets taken from PHI MultiPak files.
- **Technique:** for each block, searches up to 100 lines for a known technique name (AES diff … XRF). If none is found it prints "technique is not found" and runs `End`.
- **Fields read:** $h\nu$ (`pe`), the work function `wf` (values beyond ±100 are set to 0), the axis label, the start/step, the number of corresponding variables, the collection time and the number of scans.
- **Energy:** for XPS/UPS on a KE axis it writes
  $$\text{BE} = h\nu - \phi - \text{KE}$$
- **Intensity:** each value is normalised to per-second, per-scan:
  $$I = \frac{y}{t_\text{coll}\, n_\text{scans}}$$
- **Output:** writes a temporary sheet `<data>_<ElemD>`, exports it to `.txt`, then deletes the sheet.

**Example:** —

**References:** ISO 14976 (see `LoadVAMAS`).

**Things to know:**
- Legacy.
- Many `Debug.Print` calls. These are the kind that caused "Overflow" errors in long batch runs (CHANGELOG v9.05/v9.06).
- `If p = 0 Then sheetData.Name = ...` never runs because p starts at 1.
- Names are cut to 11 + 5 characters, so duplicate labels overwrite each other.

### `ColorStyleGoogle`

**Signature:** `Sub ColorStyleGoogle()`  
**Tiers:** adv  
**Called by / how to trigger:** Not called by any code. Can only be run by hand from the Macros dialog on a sheet that lists HTML colour codes in column A.

**What it does:** Developer tool to convert a list of HTML colour codes (Google Material palette) into RGB values and colour each row with its colour.

**How it works:** For rows 2 to the last filled row of column A it writes formulas that take the last 6 characters, split them into three 2-character hex parts, convert them with `Hex2Dec`, write the text `RGB(r, g, b)` in column K and fill A:L of the row with that colour. Writes header labels in row 1 and clears columns B and G.

**Example:** Column A: `#F44336` in A2 → row 2 filled red, K2 = `RGB(244, 67, 54)` (if the formulas evaluate).

**References:** Google Material Design colour palette (http://www.google.com/design/spec/style/color.html, link no longer valid); comment refers to `Google_Color_Style.xlsx`.

**Things to know:** Not called. The worksheet formulas use `Right$` and `Mid$`, which are VBA names, not worksheet functions, so the cells evaluate to `#NAME?` and the following `RGB(...)` call fails with a type mismatch. The loop also runs one row past the last code (`n + 1` up to `q`). It uses the module-level loop variables `n`, `j`, `k`, `p`, `q`.

### `debugMacro`

**Signature:** `Sub debugMacro()`  
**Tiers:** adv  
**Called by / how to trigger:** Not called by any code. Developer test, run by hand from the Macros dialog in an open data workbook.

**What it does:** Runs a fixed sequence of `CLAM2` calls that exercises graph, chemical-shift and fitting functions (written for the O1s spectrum in the sample file `111216_0459.xlsx`).

**How it works:** Asks for elements (default "C,O,Au"; Cancel → `GetOut`), then with `testMacro = "debug"` before each call:
1. `CLAM2` (makes Graph/Fit/Check sheets);
2. Graph B4 (Char) = 4, `CLAM2`; Graph C10 = "chem", `CLAM2`;
3. Fit sheet `CLAM2`; Graph B4 = 4.2 and C10 = "ana", `CLAM2`;
4. Fit sheet: BG "po", then "sh" with 2 peaks and FWHM 2 (bold = fixed), then "to" with amplitude ratio `(4;3)` and BE difference `[3.6]` (rows 14/15 + `sftfit2`), then "po" with 4 peaks, "sh" with 2 peaks and row 7 = 0.2, then "sl"+"sh" and "sl"+"to" with row-7 cells italic, single- and double-underlined.

**Example:** Open `111216_0459.xlsx`, run `debugMacro`, type `O`.

**References:** —

**Things to know:** Not called; a regression-test script. It uses the module variables `sheetGraph`, `sheetFit` and `sftfit2` set by `CLAM2`, so it fails if the first `CLAM2` run does not create those sheets. Only in adv.

### `ErrorClear`

**Signature:** `Sub ErrorClear()`  
**Tiers:** adv  
**Called by / how to trigger:** Not called by any code.

**What it does:** Template showing how a batch step should run `CLAM2` and react to a "skip" error.

**How it works:** Sets `testMacro = "debug"`, calls `CLAM2`; if `strErrX = "skip"` it closes the active workbook without saving and calls `RestoreAppState`.

**Example:** —

**References:** —

**Things to know:** Not called. The same pattern is written inline many times in `debugAll`. Only in adv.

### `SolverInstall1`

**Signature:** `Sub SolverInstall1()`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** Not called by any code. Could be run by hand from the Macros dialog.

**What it does:** Tries to install the Solver add-in and add a VBA reference to it in the active workbook.

**How it works:** Under `On Error Resume Next`: sets `AddIns("Solver Add-In").Installed` to False then True, and calls `ActiveWorkbook.VBProject.References.AddFromFile` with `Application.LibraryPath & "\SOLVER\SOLVER.XLAM"` (adv/std build the path with `backSlash`).

**Example:** —

**References:** pcreview.co.uk thread "VBA code to add a reference to Solver".

**Things to know:** Not called. Needs "Trust access to the VBA project object model". All errors are hidden. In adv/std the path uses `backSlash`, which is empty if no other macro has run yet. pub hard-codes "\", so it is Windows-only there. The add-in name "Solver Add-In" is the English name.

### `ShadeBelow`

**Signature:** `Sub ShadeBelow(k As Integer)`  
**Tiers:** adv  
**Called by / how to trigger:** Not called by any code (it takes an argument, so it cannot be run from the Macros dialog either).

**What it does:** Draws a filled freeform shape (yellow) under series `k` of the active chart.

**How it works:** Converts each point of series `k` into chart coordinates with the plot-area inside position and size, using x limits `endEb` (min) and `startEb` (max) from module variables and fixed y limits −10 … 10; builds a closed freeform down to the bottom of the plot area and fills it with scheme colour 24, no outline.

**Example:** —

**References:** Jon Peltier, "VBA draw" (peltiertech.com/Excel/Charts/VBAdraw.html).

**Things to know:** Not called. The fixed y range −10 … 10 and the module-variable x range mean it only lines up for a chart with exactly those axis limits. The shape does not follow later axis changes. Only in adv.

### `Excels1`

**Signature:** `Sub Excels1()`  
**Tiers:** adv  
**Called by / how to trigger:** Not called by any code.

**What it does:** Demonstration of copying data between two Excel instances.

**How it works:** Gets the running Excel (`GetObject`), starts a second one (`CreateObject`), writes 1 and `=1.2*R[-1]` into a new workbook there, copies the used range, closes and quits the second instance, then pastes into a new workbook of the first instance.

**Example:** —

**References:** —

**Things to know:** Not called; test code. Windows only (COM automation). Only in adv.

### `UserNameWindows`

**Signature:** `Function UserNameWindows() As String`  
**Tiers:** adv  
**Called by / how to trigger:** Referenced only in `ExcelRenew`, in code that follows an `End` statement and is never executed.

**What it does:** Returns the Windows user name.

**How it works:** `VBA.Environ("USERNAME")`.

**Example:** `"C:\Users\" & UserNameWindows & "\AppData\Roaming\Microsoft\Excel\XLSTART\PERSONAL.xlsb"`

**References:** —

**Things to know:** Effectively not called. Returns "" on Mac (no USERNAME variable). Only in adv.

### `vNumDim`

**Signature:** `Function vNumDim(av As Variant) As Long`  
**Tiers:** adv  
**Called by / how to trigger:** Not called by any code.

**What it does:** Returns the number of dimensions of an array (0 for a non-array; for a Range 0 if one cell, else 2).

**How it works:** For an array, calls `LBound(av, d)` for d = 1, 2, … until it raises an error; the last successful count is returned.

**Example:** `vNumDim(Range("A1:B5").Value)` → 2.

**References:** —

**Things to know:** Not called. Only in adv.

### `requestFileAccess`

**Signature:** `Sub requestFileAccess()`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** Not called; the call in `Initial` (`If numRun = 1 And backSlash = "/" Then Call requestFileAccess`) is commented out.

**What it does:** Intended to ask macOS once for access to all database files listed in `file_list.xlsx` in the database folder.

**How it works:** Opens `direc & "file_list.xlsx"`, reads column E from row 5 down, joins the paths into one comma-separated string (starting with a comma), wraps that string in a one-element array and passes it to `GrantAccessToMultipleFiles`; closes the list without saving.

**Example:** —

**References:** —

**Things to know:** Not called. As written it would pass one string containing all paths instead of an array of paths, so the grant would not cover the individual files. Mac only (`GrantAccessToMultipleFiles`). Identical in all tiers.

### `CreateFolderinMacOffice2016`

**Signature:** `Function CreateFolderinMacOffice2016(NameFolder As String) As String`  
**Tiers:** pub · std · adv  
**Called by / how to trigger:** Not called; the only call in `SheetNameAnalysis` is commented out.

**What it does:** Creates a folder inside the Office group container (`~/Library/Group Containers/UBF8T346G9.Office/`), where sandboxed Mac Excel can write without asking, and returns its path.

**How it works:** Derives the home folder from the Desktop path, appends the Office container path and `NameFolder`, and calls `MkDir` if `Dir(..., vbDirectory)` finds nothing.

**Example:** —

**References:** Ron de Bruin (2016).

**Things to know:** Not called. `MkDir` creates only one level, so a nested `NameFolder` fails if the parent is missing. Mac only.

### `GetMixedGrantTargets`

**Signature:** `Function GetMixedGrantTargets(paths As Variant) As Variant`  
**Tiers:** adv  
**Called by / how to trigger:** Not called. Kept "in case it's wanted again" after being tried in `debugAll` and reverted.

**What it does:** Builds one array for a single `grantFileAccess` call: ordinary files keep their exact path, while .spe/.vgd/.vms/.iso files are replaced by their (unique) parent folder.

**How it works:** For each path, extension after the last "."; for `spe, vgd, vms, iso` adds the folder up to the last "/" once; otherwise adds the path. Returns the input if it is not an array.

**Example:** `GetMixedGrantTargets(Array("/d/a.txt", "/d/b.spe", "/d/c.spe"))` → `("/d/a.txt", "/d/")`.

**References:** —

**Things to know:** Not called. Only in adv.
