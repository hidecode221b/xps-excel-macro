# Installation guide

EX3ms is one VBA module, `LoadCLAMv911_<edition>.vb`, installed in your Personal Macro Workbook (`PERSONAL.XLSB`) so that it is available in every workbook you open. It needs the Solver add-in and a folder with the database files.

| Edition | File | Version string (`ver`) |
|:--|:--|:--|
| Public | `LoadCLAMv911_pub.vb` | `9.11p` |
| Standard | `LoadCLAMv911_std.vb` | `9.11a` |
| Advanced | `LoadCLAMv911_adv.vb` | `9.11` |

Install **one** edition. The three define the same macro names, so two of them in one VBA project do not compile.

The PDFs `How_to_install_Excel_XPS_macro_win.pdf` and `How_to_install_Excel _XPS_macro_mac.pdf` in the earlier repository show the same steps with screenshots (they were written for 8.4x, where the code was pasted in; the steps are otherwise the same).

## Contents

1. [Requirements](#1-requirements)
2. [Show the Developer tab and create PERSONAL.XLSB](#2-show-the-developer-tab-and-create-personalxlsb)
3. [Switch on the Solver add-in](#3-switch-on-the-solver-add-in)
4. [Import the module](#4-import-the-module)
5. [Add the VBA references](#5-add-the-vba-references)
6. [Set up the database folder (`direc`)](#6-set-up-the-database-folder-direc)
7. [Assign the shortcut key](#7-assign-the-shortcut-key)
8. [Macro security settings](#8-macro-security-settings)
9. [Mac: file-access grants](#9-mac-file-access-grants)
10. [Verify the installation](#10-verify-the-installation)
11. [Update to a new release](#11-update-to-a-new-release)
12. [Uninstall](#12-uninstall)
13. [Common installation errors](#13-common-installation-errors)

## 1. Requirements

- Microsoft Excel 2016 or later, or Microsoft 365, on Windows or Mac. Windows Excel is the main platform; Mac Excel works but asks for file access and is slower on large fits.
- The Solver add-in (ships with Excel).
- Decimal point `.` as the decimal symbol. The macro switches Excel to a decimal point when needed; if it asks, set the system number format to `123,456,789.00`.
- Advanced edition, PowerPoint export only: *Microsoft PowerPoint Object Library* (Windows).

## 2. Show the Developer tab and create PERSONAL.XLSB

1. Show the Developer tab: **Windows** File > Options > Customize Ribbon > tick *Developer*. **Mac** Excel > Preferences > Ribbon & Toolbar > tick *Developer*.
2. If you have no Personal Macro Workbook yet: Developer > Record Macro, set *Store macro in* to **Personal Macro Workbook**, click OK, then Developer > Stop Recording.
3. Open the VBA editor (VBE): **Windows** Alt+F11; **Mac** Developer > Visual Basic, or Tools > Macro > Visual Basic Editor. `VBAProject (PERSONAL.XLSB)` now appears in the Project window.
4. Delete the recorded macro: open `PERSONAL.XLSB` > Modules > `Module1` and either delete the module (right-click > Remove Module1, answer **No** to export) or delete its text. A leftover `Macro1` above `Option Explicit` in the same module stops the code from compiling.

## 3. Switch on the Solver add-in

- **Windows:** File > Options > Add-ins > *Manage: Excel Add-ins* > Go… > tick **Solver Add-in** > OK.
- **Mac:** Tools > Excel Add-ins… > tick **Solver Add-In** > OK.

The **Data** tab now shows *Solver*. If it does not appear, run the macro `SolverInstall1` after step 4.

## 4. Import the module

1. In the VBE, select `VBAProject (PERSONAL.XLSB)` in the Project window.
2. **File > Import File…** In the dialog set the file type to *All Files* (the `.vb` extension is not in the default filter) and choose `LoadCLAMv911_<edition>.vb`.
3. A new standard module appears under *Modules* (for example `Module1`). Its first line is `Option Explicit`.
4. If you had an earlier version installed, remove its module now (see [section 11](#11-update-to-a-new-release)).
5. Save: in the VBE click the Save button (or File > Save PERSONAL.XLSB).

Alternative: open the `.vb` file in a text editor, select all, copy, and paste it into an empty module of `PERSONAL.XLSB`. Make sure the module does not end up with two `Option Explicit` lines.

## 5. Add the VBA references

In the VBE choose **Tools > References…** with `VBAProject (PERSONAL.XLSB)` selected:

| Reference | Needed by | Without it |
|:--|:--|:--|
| **Solver** | all editions (every fit calls `SolverOk`, `SolverAdd`, `SolverSolve`) | compile error at the first Solver line |
| *Microsoft PowerPoint xx.x Object Library* | advanced only, `PushChartsToPPT` (Windows) | "User-defined type not defined" when that macro is compiled |

If *Solver* is not in the list, switch on the add-in first (section 3), close and reopen the VBE, or click Browse… and select `SOLVER.XLAM` in Excel's `Library/SOLVER` folder. `Microsoft Scripting Runtime` is not needed: the code creates `Scripting.FileSystemObject` with late binding.

## 6. Set up the database folder (`direc`)

The macro reads element lines, sensitivity factors and cross sections from one folder, set by the variable `direc` near the top of `Sub CLAM2`.

1. Unzip `database.zip`. The public package holds `UD.xlsx`, `WebCross/` and `XAS/`; the standard and advanced editions use more files in the same folder (`VGfactors.txt`, `SCfactors.txt`, `AESfactors.txt`, `Chem/`, `Gold_CK/`, `vamas.txt`, …, listed in the edition's [instruction guide](../adv/Instruction_guide.md#2-set-up-the-database-and-settings)).
2. Put all files and folders together in one folder.
3. In the VBE open the module, find `Sub CLAM2()` and edit the `direc = …` line for your platform. The defaults in 9.11 are:

| Platform | Default `direc` (9.11) | Notes |
|:--|:--|:--|
| Windows, adv | `C:\Data\Hideki\XPS\` | any local folder; avoid the Desktop and synced user folders |
| Windows, std and pub | `D:\Excel_XPS_macro\DATA\hideki\XPS\` | change the drive if you have no D: |
| Mac, all editions | `Library/Group Containers/UBF8T346G9.Office/MyExcelFolder/Data/hideki/XPS/` | relative to your home folder; the macro adds `/Users/<you>/` |

On Windows, write the path with a trailing backslash, for example `direc = "C:\EX3ms\database\"`.

On a Mac the folder should be inside Office's container, where Excel can read without asking each time:

1. In Finder hold Option and choose Go > **Library**.
2. Open `Group Containers` > `UBF8T346G9.Office`.
3. Create `MyExcelFolder` (and the subfolders you name in `direc`) and put the unzipped files there.
4. Edit only the folder names after `UBF8T346G9.Office` in the Mac `direc` line. A path that starts with `/Users/` is used as written.

What the macro does on the first run:

| Situation | Windows | Mac |
|:--|:--|:--|
| Drive in `direc` does not exist | stops with "Drive Not Found … Change a drive in direc" | — |
| Folder does not exist | "Database Not Found in …": answer Yes to create it with a sample `UD.xlsx` | stops with "Place the database files into the location: …" |
| Folder exists, no `UD.xlsx` | creates a sample `UD.xlsx` | stops with the same message |

Save `PERSONAL.XLSB` after editing.

## 7. Assign the shortcut key

1. In Excel: Developer > Macros (Windows Alt+F8; Mac Tools > Macro > Macros…).
2. Select `PERSONAL.XLSB!CLAM2` > **Options…**
3. Type a key: for example `q` (Ctrl+Q) on Windows, or `e` on Mac (Option+Cmd+E). Avoid keys Excel already uses that you need.
4. OK, close the dialog.

Everything else (Graph_/Fit_ commands) runs from this one key. `debugAll`, `ImportSPE`, `ImportVGD` and `ImportXY` are run from the Macros list; the advanced edition's `PushChartsToPPT` can get its own key (for example Ctrl+P).

## 8. Macro security settings

- **Windows:** File > Options > Trust Center > Trust Center Settings… > Macro Settings. *Disable VBA macros with notification* works for `PERSONAL.XLSB` because it is loaded from the trusted `XLSTART` folder. If macros never run, check that `%AppData%\Microsoft\Excel\XLSTART` is not blocked, or add your data folder under *Trusted Locations*. Files downloaded from the internet may open in Protected View; click *Enable Editing* before running the macro on them.
- **Mac:** Excel > Preferences > Security > Macro Security: allow macros (or *Disable with notification* and accept the prompt at start-up).
- *Trust access to the VBA project object model* is **not** needed to run EX3ms. Only `SolverInstall1`/`SolverInstall2` add a reference by code and need it.

## 9. Mac: file-access grants

Mac Excel runs in a sandbox. The first time the macro reads or writes in a folder outside Office's container, macOS shows a *Grant File Access* dialog: select the folder (or files) shown and click **Grant Access**. The batch macro asks once per folder. To grant several files in advance, list their full paths in column E (from row 5) of `file_list.xlsx` in the database folder and run the macro `requestFileAccess` (run `CLAM2` once first so that `direc` is set).

If a save fails, the message says "check that Excel has file access permission for this folder"; grant access and run again. Mac Excel cannot open `.vms`, `.spe`, `.vgd` or `.xy` files by double-click: use `ImportSPE`, `ImportVGD`, `ImportXY` or `debugAll`.

## 10. Verify the installation

1. Close and restart Excel (so `PERSONAL.XLSB` loads), then open `example/111216_0459_O1s.txt` from the earlier repository (or any two-column file with `KE/eV` in A1).
2. Press the shortcut key. Answer the photon-energy and element questions (for example `O`). A `Graph_` sheet and a `Fit_` sheet are created.
3. Check the version: the Graph_ sheet records it in **KX40** and the Fit_ sheet in **CW19**. They should read `9.11`, `9.11a` or `9.11p`. (Sheets made by an older version keep the older string.) You can also search the module in the VBE (Edit > Find) for `ver = "`.
4. On the Fit_ sheet press the shortcut key again: Solver runs and B14 (χ²) decreases.

## 11. Update to a new release

1. Open the VBE and expand `VBAProject (PERSONAL.XLSB)` > Modules.
2. Right-click the old EX3ms module (for example `Module1`) > **Remove Module1…** > **No** (do not export).
3. Import the new `LoadCLAMv9xx_<edition>.vb` (section 4).
4. Re-apply your own edits to the settings at the top of `Sub CLAM2` (`direc`, `windowSize`, `ElemD`, `TimeCheck`, `modePre`, …). Keep a note of them; they are overwritten with the defaults by the new file.
5. Check Tools > References: *Solver* stays ticked (references belong to the project, not the module).
6. The shortcut key is stored with the macro name and normally survives; if Ctrl+Q does nothing, assign it again (section 7).
7. Save `PERSONAL.XLSB`, restart Excel and verify (section 10).

Existing Graph_/Fit_ workbooks do not need converting. A Fit_ sheet from 9.08 or earlier with an ABG background should be refitted with 9.09 or later (active-background fits did not run before 9.09, see [Revision history](Revision_history.md)).

## 12. Uninstall

1. In the VBE remove the EX3ms module (right-click > Remove > No) and save `PERSONAL.XLSB`.
2. Optionally untick *Solver* under Tools > References and the Solver add-in.
3. Delete the database folder if you no longer need it. Your data workbooks are ordinary `.xlsx` files and keep their values and charts.

## 13. Common installation errors

| Message or symptom | Cause | Fix |
|:--|:--|:--|
| "Compile error: Ambiguous name detected: CLAM2" (or another name) | two EX3ms modules, or two editions, in `PERSONAL.XLSB` | remove all but one module |
| "Compile error: Sub or Function not defined" at `SolverOk`/`SolverReset` | Solver reference missing | Tools > References > *Solver* |
| "No solver installed in Excel Add-in!" | Solver add-in switched off | section 3, or run `SolverInstall1` |
| "Compile error: User-defined type not defined" at `PowerPoint.Application` (adv) | PowerPoint reference missing | tick *Microsoft PowerPoint Object Library*, or ignore if you never run `PushChartsToPPT` |
| Compile error at or near `Option Explicit` when the macro first runs | a recorded `Macro1` or other text left above `Option Explicit` in the module | delete it (section 2, step 4) |
| "Drive Not Found in X: !" | `direc` points to a missing drive | edit `direc` (section 6) |
| "Database Not Found in … Would you like to continue…?" | folder missing (Windows) | answer Yes, then copy the database files there |
| "Place the database files into the location: …" (Mac) | no `UD.xlsx` in `direc` | copy the files to the path shown, or correct `direc` |
| The shortcut key does nothing | key not assigned, or `PERSONAL.XLSB` not loaded | section 7; check that `PERSONAL.XLSB` is listed in the VBE |
| "The macro may not be available in this workbook or all macros may be disabled" | macro security | section 8 |
| No macros in the list after restart | `PERSONAL.XLSB` not saved, or an extra Excel instance still running | save from the VBE; quit all Excel processes and restart |
| "You cannot save the Personal Macro Workbook…" | Excel 2016 bug | update Excel; the change is usually saved anyway |
| Wrong numbers or "Type mismatch" with comma decimals | decimal comma in the system settings | use `.` as the decimal symbol |
