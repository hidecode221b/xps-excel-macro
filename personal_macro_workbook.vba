Option Explicit

' T_Bytes4/T_Single4/T_Bytes8/T_Double8 - fixed-size-byte-array UDTs the
' ImportSPE/ImportVGD binary helpers (BytesToSingleLE/BytesToDoubleBE/
' BytesToDoubleLE, further down this module) LSet against to reinterpret raw
' file bytes as Single/Double. Must live here, in the module's declarations
' section before any Sub/Function - VBA rejects a Type statement placed
' between two procedures ("Only comments may appear after End Sub, End
' Function, or End Property"), so these can't sit next to the functions that
' use them the way ordinary helper routines can.
Private Type T_Bytes4
    b(1 To 4) As Byte
End Type
Private Type T_Single4
    s As Single
End Type
Private Type T_Bytes8
    b(1 To 8) As Byte
End Type
Private Type T_Double8
    d As Double
End Type

' T_SPEInfo - holds one .spe file's parsed header/region metadata plus its
' raw bytes, so the header+binary-layout parsing (SPE_ParseFile, further
' down this module) can be shared between the interactive ImportSPE (one
' combined multi-block VAMAS sheet per file) and debugAll's batch splitter
' (one saved workbook per region) without duplicating that parsing logic.
' Also declared here per the same Type-placement rule as the UDTs above.
Private Type T_SPEInfo
    noReg As Long
    isPC As Boolean
    fileBytes() As Byte
    tailStart As Long
    headerLen As Long
    elemSize As Long
    interTrailer As Long
    regName() As String
    regAtomicNum() As Long
    regNpts() As Long
    regStep() As Double
    regStart() As Double
    regSens() As Double
    regPassEnergy() As Double
    peVal As Double
    srcElement As String
    srcMode As String
    xrayPower As Double
    beamDia As Double
    srcAngle As Double
    wfVal As Double
    analyserMode As String
    instrument As String
    operatorName As String
    intensityCal As String
    platen1 As String
    platen2 As String
    yearStr As String
    monthStr As String
    dayStr As String
End Type
' T_XYInfo - one SPECS SpecsLab Prodigy ".xy" export's parsed regions (see
' XY_ParseFile, further down this module). Same role as T_SPEInfo above:
' lets the interactive ImportXY (one combined multi-block VAMAS sheet per
' file) and debugAll's batch splitter XY_ImportSplit (one saved workbook per
' region) share a single parser. Declared here per the same Type-placement
' rule as the UDTs above.
Private Type T_XYInfo
    noReg As Long
    regName() As String         ' Prodigy region name, e.g. "C1s", "Survey"
    regTech() As String         ' "XPS" or "UPS" (from "# Analysis Method:")
    regHv() As Double           ' "# Excitation Energy:"
    regPass() As Double         ' "# Pass Energy:"
    regWF() As Double           ' "# Eff. Workfunction:"
    regIsBE() As Boolean        ' True if the VAMAS block is written on a binding-energy axis
    regStart() As Double        ' first abscissa value, as written to VAMAS
    regStep() As Double         ' abscissa increment, as written to VAMAS (negative for BE, descending)
    regNpts() As Long
    regNCurves() As Long        ' number of repeated scan/curve blocks averaged into this region
    regY() As Variant           ' each element: Double(1 To regNpts(r))
    analyzer As String
    sourceName As String
    yearStr As String
    monthStr As String
    dayStr As String
End Type


    Dim screenLockCount As Integer  ' >0 while debugAll's batch loop is in progress; RestoreAppState must not restore ScreenUpdating/EnableEvents until it's back at 0
    Dim screenHold As Boolean       ' v9.11: True while a CLAM2 run keeps the screen frozen; ScreenOff acts only then (or while screenLockCount > 0)
    Const keepScreenLive As Boolean = False ' v9.11: set True only to watch the sheets update while stepping through the code (developer use)
    Dim compRepairList As String    ' v9.07: "|name|" list of comparison workbooks that opened with a hidden window (saved by an older "comp" run); only these are re-saved, to repair them
    Dim highpe() As Variant, ratio() As Variant, bediff() As Variant, strl() As Variant, backSlash As String, wbpath As String, numRun As Integer
    
    Dim j As Integer, k As Integer, q As Integer, p As Integer, n As Integer, iRow As Integer, iCol As Integer, ns As Integer, fileNum As Integer
    Dim startR As Integer, endR As Integer, g As Integer, Gnum As Integer, cae As Integer, ncomp As Integer, numXPSFactors As Integer, numAESFactors As Integer
    Dim numMajorUnit As Integer, modex As Integer, para As Integer, graphexist As Integer, numData As Long, numChemFactors As Integer
    Dim idebug As Integer, spacer As Integer, sftfit As Integer, sftfit2 As Integer, cmp As Integer, scanNum As Integer, numGrant As Integer, modePre As Integer
    
    Dim wb As String, ver As String, TimeCheck As String, strAna As String, direc As String, ElemD As String, Results As String, testMacro As String, strBG0 As String
    Dim strSheetDataName As String, strSheetGraphName As String, strSheetFitName As String, strSheetAnaName As String, strBG1 As String, strBG2 As String
    Dim strMode As String, strLabel As String, strCasa As String, strAES As String, strchm As String, strErr As String, strErrX As String, ElemX As String, strBG3 As String
    
    Dim sheetData As Worksheet, sheetGraph As Worksheet, sheetFit As Worksheet, sheetAna As Worksheet
    Dim dataData As Range, dataKeData As Range, dataIntData As Range, dataBGraph As Range, dataKGraph, dataKeGraph As Range, dataBeGraph As Range
    
    Dim pe As Single, wf As Single, char As Single, off As Single, multi As Single, windowSize As Single, windowRatio As Single
    Dim startEk As Single, endEk As Single, startEb As Single, endEb As Single, stepEk As Single, dblMax As Single, dblMin As Single
    Dim chkMax As Single, chkMin As Single, gamma As Single, lambda As Single, maxXPSFactor As Single, maxAESFactor As Single
    Dim a0 As Single, a1 As Single, a2 As Single, fitLimit As Single, mfp As Single, peX As Single
    
Sub CLAM2()
    ver = "9.11p"                             ' Version of this code.
    If Application.OperatingSystem Like "*Mac*" Then
        backSlash = "/"
    Else
        backSlash = "\"
    End If
    If backSlash = "/" Then    ' location of directory for database for mac (Go from menu with option key, and click library)
        direc = "Library" + backSlash + "Group Containers" + backSlash + "UBF8T346G9.Office" + backSlash + "MyExcelFolder" + backSlash + "Data" + backSlash + "hideki" + backSlash + "XPS" + backSlash
    Else
        ' Windows
        'direc = "C:" + backSlash + "Users" + backSlash + "Public" + backSlash + "Excel_XPS_macro" + backSlash + "Data" + backSlash + "hideki" + backSlash + "XPS" + backSlash ' this is for BOOTCAMP/Parallels on MacBookAir.
        'direc = "E:" + backSlash + "Data" + backSlash + "Hideki" + backSlash + "XPS" + backSlash    ' this is for Windows PC with HDD storage.
        direc = "D:\Excel_XPS_macro\DATA\hideki\XPS\"
    End If
    
    windowSize = 1.3          ' 1 for large, 2 for small display, and so on. Larger number, smaller graph plot.
    windowRatio = 4 / 3     ' window width / height, "2/1" for eyes or "4/3" for ppt
    ElemD = "C,O"           ' Default elements to be shown up in the element analysis.
    TimeCheck = "0"        ' "yes" to display the progress time, "No" only iteration results in fitting, numeric value to suppress any display.
                            ' (mac Excel should be like "0" to be speedy)
    a0 = -0.00044463        ' Undulator parameters for harmonics or
    a1 = 1.0975             ' B vs gap equation
    a2 = -0.02624           ' B = A0 + A1 * Exp(A2 * gap)
    gamma = 1.2             ' An electron energy: GeV
    lambda = 6              ' A magnetic period: cm
    fitLimit = 500          ' Maximum fit range: eV
    modePre = 1             ' Precision mode: 1 quite, 2 moderate, 3 accurate results to be obtained in solver mode 1 GRG Nonlinear
    mfp = 0.6               ' Inelastic mean free path formula: E^(mfp), and mfp can be from 0.5 to 0.9.
    para = 100              ' position of parameters in the graph sheet with higher version of 6.56.
                            ' the limit of compared spectra depends on (para/3).
    spacer = 4              ' spacer between data tables for each parameter in FitRatioAnalysis, but it should be more than 3
    sftfit = 10
    sftfit2 = 5
    
    ' v9.11: freeze the screen for the whole run, nested runs included
    ' (calls of CLAM2 with testMacro = "debug"). See ScreenOff.
    screenHold = True
    Call ScreenOff
    
    Call SheetNameAnalysis
    If Len(strErr) > 0 Then Call RestoreAppState: Exit Sub
    
    Call TargetDataAnalysis
End Sub

Sub SheetNameAnalysis()
    Dim FSO As Object, dt As Integer, C1 As Variant, rng As Range, sh As String, flag As Boolean, strTest As String
    Dim saveAsRetried As Boolean    ' guards the one-time grantFileAccess retry in Error1 below

    If mid$(direc, Len(direc), 1) <> backSlash Then direc = direc & backSlash
    direc = Replace(direc, "/", backSlash)
    direc = Replace(direc, "*", "")
    
    If backSlash = "/" Then
        If StrComp(mid$(direc, 2, 5), "Users", 1) = 0 Then  ' /Users/hidekinakajima/ as home folder
        Else
            direc = GetSpecialFolderPath_MacScript & direc
        End If
        'CreateFolderinMacOffice2016 ("MyExcelFolder" & backSlash & "Data" & backSlash & "hideki" & backSlash & "XPS" & backSlash)
        If FileOrFolderExistsOnMac(direc & "UD.xlsx") = False Then
            TimeCheck = MsgBox("Place the database files into the location: " & direc, 4, "No database files exist")
            Call ScreenOff
            If TimeCheck = 6 Then
                
            End If
            End
        End If
        GoTo DeadInTheWater3
    End If

    Set FSO = CreateObject("Scripting.FileSystemObject")
    If FSO.DriveExists(mid$(direc, 1, 2)) = False Then
        TimeCheck = MsgBox("Drive Not Found in " + mid$(direc, 1, 2) + " !" + vbCrLf + "Change a drive in direc", 0, "Database error")
        End
    End If
    
    If FSO.FolderExists(direc) Then
        If Len(Dir(direc + "UD.xlsx")) = 0 Then
            Application.DisplayAlerts = False
            Workbooks.Add
            Call ScreenOff
            Call UDsamples
            ActiveWorkbook.SaveAs Filename:=direc & "UD.xlsx", FileFormat:=xlOpenXMLWorkbook
            Call ScreenOff
            ActiveWorkbook.Close
            Application.DisplayAlerts = True
        End If
    Else
        If Workbooks.Count = 0 Then
            TimeCheck = MsgBox("Database Not Found in " + direc + "!" + vbCrLf + "Would you like to continue and create directory?", 4, "Database error")
            Call ScreenOff
            
            If TimeCheck = 6 Then
                On Error GoTo DeadInTheWater1
                C1 = Split(direc, backSlash)
                For q = 1 To UBound(C1) - 1
                    C1(q) = C1(q - 1) & backSlash & C1(q)
                    'Debug.Print C1(q)
                    FSO.CreateFolder C1(q)
                Next q
                
                Workbooks.Add
                Call ScreenOff
                Call UDsamples
                ActiveWorkbook.SaveAs Filename:=direc & "UD.xlsx", FileFormat:=xlOpenXMLWorkbook
                Call ScreenOff
                ActiveWorkbook.Close
            Else
                End 'Call GetOut
DeadInTheWater1:
                MsgBox "A folder could not be created in the following path: " & direc & "." & vbCrLf & "Create directory manually and try again."
                End
            End If
        Else
            If Workbooks(1).Name = "PERSONAL.XLSB" Then GoTo DeadInTheWater2
            If InStr(1, ActiveSheet.Name, "Fit_") > 0 Then
DeadInTheWater2:
                TimeCheck = MsgBox("Database Not Found in " + direc + "!" + vbCrLf + "Would you like to continue?", 4, "Database error")
                Call ScreenOff
                If TimeCheck = 6 Then
                    ElemX = ""
                    On Error GoTo DeadInTheWater1
                    C1 = Split(direc, backSlash)
                    
                    For q = 1 To UBound(C1) - 1
                        C1(q) = C1(q - 1) & backSlash & C1(q)
                        FSO.CreateFolder C1(q)
                    Next q
                    
                    Workbooks.Add
                    Call ScreenOff
                    Call UDsamples
                    ActiveWorkbook.SaveAs Filename:=direc & "UD.xlsx", FileFormat:=51
                    Call ScreenOff
                    ActiveWorkbook.Close
                Else
                    End 'Call GetOut
                End If
            Else
                GoTo DeadInTheWater1
            End If
        End If
    End If
    Set FSO = Nothing
DeadInTheWater3:

    If StrComp(testMacro, "debug", 1) = 0 Then
        TimeCheck = 0
    End If
    
    Call Initial
    Call ScreenOff
    If testMacro <> "debug" Then Application.EnableEvents = False
    ' Reverted to Automatic (was changed to Manual "for speed" in a prior pass,
    ' spanning the whole pipeline until GetOut/RestoreAppState). That broke
    ' debugAll batching relative to the known-working baseline: this pipeline is
    ' full of `Cells(...).FormulaR1C1 = "..."` writes immediately followed by
    ' `Cells(...).Value` reads of that same formula's result later in the SAME
    ' call (peak areas, chi^2, IntegrationTrapezoid inputs, etc.) - under Manual
    ' calculation those reads see the last-cached value, not the just-written
    ' formula's result, unless something explicitly forces a recalc first. That
    ' silently produced empty/stale values with no error, which matches the
    ' observed "runs but nothing happens" symptom. FitCurve/GetOutFit's own
    ' nested Manual/Automatic toggle further down is unrelated and left as-is.
    Application.Calculation = xlCalculationAutomatic
    graphexist = 0
    sh = ActiveSheet.Name
    wbpath = ActiveWorkbook.Path
    
    If InStr(1, sh, "Graph_") > 0 Then
        If InStr(1, sh, "Graph_Norm_") > 0 Then
            strSheetDataName = "Norm_" & mid$(sh, 12, (Len(sh) - 11))
        ElseIf InStr(1, sh, "Graph_Edge_") > 0 Then
            strSheetDataName = "Edge_" & mid$(sh, 12, (Len(sh) - 11))
        Else
            strSheetDataName = mid$(sh, 7, (Len(sh) - 6))
        End If
        graphexist = 1       ' for trigger for Graph sheet
        
        If IsEmpty(Cells(1, 2).Value) = False Then
            If IsNumeric(Cells(1, 2).Value) = True Then
                
            Else
                Call RestoreAppState: Exit Sub
            End If
        End If
        
        If IsEmpty(Cells(2, 2).Value) Then
            Cells(2, 2).Value = 40
        Else
            If IsNumeric(Cells(2, 2).Value) = False Then
                If StrComp(Cells(2, 2).Value, "MgKa", 1) = 0 Then
                    Cells(2, 2).Value = 1253.6
                ElseIf StrComp(Cells(2, 2).Value, "AlKa", 1) = 0 Then
                    Cells(2, 2).Value = 1486.6
                Else
                    Cells(2, 2).Value = 40
                End If
            Else
                If Cells(2, 2).Value > 1500 And (Cells(10, 2).Value = "Ke" Or Cells(10, 2).Value = "Be") Then
                    Cells(2, 2).Value = 1500
                End If
            End If
        End If
        
        pe = Cells(2, 2).Value
        highpe(0) = pe
        ' if it is error in this position, you forgot to delete the Macro1 at the beginning prior to Option Explicit.
        
        If IsEmpty(Cells(2, 3).Value) Then
            Cells(2, 3).Value = "eV"
        Else
            If StrComp(Cells(2, 3).Value, "eV", 1) <> 0 And StrComp(Cells(2, 1).Value, "PE", 1) = 0 Then
                Call HigherOrderCheck           ' Formula ";79;118.5;158 eV" in C2 cell
            End If
        End If
        
        If Cells(2, 1).Value = "PE" Then
            strl(1) = "Ke"
            strl(2) = "Be"
            strl(3) = "In"
            If IsEmpty(Cells(3, 2).Value) Then
                Cells(3, 2).Value = 4
            Else
                If IsNumeric(Cells(3, 2).Value) = False Then
                    Cells(3, 2).Value = 4
                End If
            End If
            wf = Cells(3, 2).Value
            
            If IsEmpty(Cells(4, 2).Value) Then
                Cells(4, 2).Value = 0
            Else
                If IsNumeric(Cells(4, 2).Value) = False Then
                    Cells(4, 2).Value = 0
                End If
            End If
            char = Cells(4, 2).Value
        ElseIf Cells(2, 1).Value = "KE shifts" Or Cells(2, 1).Value = "PE shifts" Then ' AES mode for smoothing factor in derivative plot
            If Cells(2, 1).Value = "KE shifts" Then
                strl(1) = "Ke"
                strl(3) = "De"
            ElseIf Cells(2, 1).Value = "PE shifts" Then
                strl(1) = "Pe"
                strl(3) = "De"
            End If
            If IsEmpty(Cells(3, 2).Value) Then
                Cells(3, 2).Value = 4
            Else
                If IsNumeric(Cells(3, 2).Value) = False Then
                    Cells(3, 2).Value = 4
                ElseIf Cells(3, 2).Value < 1 Then
                    Cells(3, 2).Value = 4
                End If
            End If
            wf = Cells(3, 2).Value
        Else
            wf = Cells(3, 2).Value
        End If
        
        If IsEmpty(Cells(9, 2).Value) Then
            Cells(9, 2).Value = 0
        Else
            If IsNumeric(Cells(9, 2).Value) = False Then
                Cells(9, 2).Value = 0
            End If
        End If
        off = Cells(9, 2).Value
        
        If IsEmpty(Cells(9, 3).Value) Then
            Cells(9, 3).Value = 1
        Else
            If IsNumeric(Cells(9, 3).Value) = False Then
                Cells(9, 3).Value = 1
            End If
        End If
        multi = Cells(9, 3).Value
        strAna = Cells(10, 3).Value
        
        If Cells(40, para + 9).Value = "Ver." Then
        Else
            For q = 1 To 1000
                If StrComp(Cells(40, q + 9).Value, "Ver.", 1) = 0 Then
                    Exit For
                ElseIf q = 1000 Then
                    MsgBox "Graph sheet has no parameters to be refereced."
                    End
                End If
            Next
            para = q
        End If
        
        If IsEmpty(Cells(41, para + 12).Value) Then
            Cells(41, para + 12).Value = ((Cells(6, 2).Value - Cells(5, 2).Value) / Cells(7, 2).Value) + 1
        End If
        numData = Cells(41, para + 12).Value
        
        If IsEmpty(Cells(45, para + 10).Value) Then
            Cells(45, para + 10).Value = 0
        End If
        ncomp = Cells(45, para + 10).Value
        
        If StrComp(Cells(51, para + 9).Value, "FALSE", 1) = 0 Then
            Cells(51, para + 9).Value = "C,O"
        Else
            ElemD = Cells(51, para + 9).Value
        End If
        
        If StrComp(LCase(mid$(Cells(1, 1).Value, 1, 3)), "exp", 1) = 0 Then
            strSheetAnaName = "Exp_" + strSheetDataName
            strSheetGraphName = "Graph_" + strSheetDataName
            Call ExportCmp("")
            ActiveWorkbook.Save
            If Len(strErr) > 0 Then Call RestoreAppState: Exit Sub
        ElseIf StrComp(LCase(Cells(1, 1).Value), "vms", 1) = 0 Then
            Call formatVamas
            If Len(strErr) > 0 Then Call RestoreAppState: Exit Sub
        ElseIf StrComp(LCase(Cells(1, 1).Value), "vamas", 1) = 0 Then
            Cells(1, 1).Value = "Grating"
            testMacro = "debugVamas"
            Call debugAll
            wbpath = ActiveWorkbook.Path
            sh = ActiveSheet.Name
            Set sheetAna = Worksheets(sh)
            numData = sheetAna.UsedRange.Rows.Count + 3
            strAna = wbpath + backSlash + mid$(sh, 5, 11) & "_All_khe.vms"
            fileNum = FreeFile(0)

            ' v9.07: one block read instead of one cell read per line, and a Long
            ' line counter (a merged multi-file VAMAS sheet can pass 32767 rows,
            ' which overflowed the global Integer j; this path ends with End, so
            ' j's final value is never used).
            Dim vVmsAll As Variant, rvAll As Long
            vVmsAll = sheetAna.Range(sheetAna.Cells(1, 1), sheetAna.Cells(numData, 1)).Value
            Open strAna For Output As #fileNum
            For rvAll = 1 To numData
                strTest = vVmsAll(rvAll, 1)
                Print #fileNum, strTest
                strTest = vbNullString
            Next rvAll
            Close #fileNum
            
            strSheetGraphName = "Graph_" + mid$(sh, 5, Len(sh) - 4)
            Worksheets(strSheetGraphName).Activate
            Application.CutCopyMode = False
            Cells(1, 1).Select
    
            End
        ElseIf StrComp(LCase(Cells(1, 1).Value), "norm", 1) = 0 Or StrComp(LCase(Cells(1, 1).Value), "edge", 1) = 0 Or StrComp(LCase(Cells(1, 1).Value), "extr", 1) = 0 Or StrComp(LCase(Cells(1, 1).Value), "diff", 1) = 0 Then
            Call GetNormalize

            ' GetNormalize (for norm/edge/extr/diff) is always meant to be
            ' terminal here - it either finishes normally (setting
            ' strErr = "end" at its very end) or bails out early via one of
            ' its own internal range-detection failures (e.g. extr's VBM/
            ' cutoff detection not finding a valid range in the data), which
            ' do NOT set strErr. The silent-bail case used to fall through
            ' the rest of this Sub, ending up activating the raw data sheet
            ' and re-running the full normal XPS pipeline (FormatCLAM2/
            ' PlotCLAM2/ElemXPS/...) instead of stopping - so "extr" could
            ' silently show the "Input atomic elements" prompt instead of
            ' producing the Baseline/Cutoff table. Exiting unconditionally
            ' here matches GetNormalize's actual intent and is a no-op for
            ' the success path (which already sets strErr = "end" before
            ' returning).
            ' Also force strErr = "end" here (only if still blank, so a real
            ' "err..." code from inside GetNormalize is preserved) - CLAM2's
            ' own caller-side check is "If Len(strErr) > 0 Then Exit Sub", so
            ' exiting THIS Sub without strErr set left CLAM2 still calling
            ' TargetDataAnalysis. Since this Sub now returns before ever
            ' re-activating the raw data sheet, TargetDataAnalysis read
            ' strMode off whatever sheet GetNormalize's bail-out left active,
            ' fell into the generic "Other data" dispatch, and there
            ' Cells(1,1) = "extr" happened to prefix-match the unrelated
            ' "Ext" trigger for ExtractionData - popping its file-open dialog
            ' ("Please select a file(s)") instead of stopping.
            If Len(strErr) = 0 Then strErr = "end"
            Call RestoreAppState: Exit Sub
        ElseIf StrComp(LCase(mid$(Cells(1, 1).Value, 1, 4)), "auto", 1) = 0 Or StrComp(LCase(mid$(Cells(1, 1).Value, 1, 6)), "offset", 1) = 0 Then
            strSheetGraphName = "Graph_" + strSheetDataName
            Call GetAutoScale
            If StrComp(mid$(strErr, 1, 3), "err", 1) = 0 Then MsgBox ("Error in range: " & mid$(strErr, 4, Len(strErr) - 3))
            Call ScreenOff
            ActiveWorkbook.Save
            If Len(strErr) > 0 Then Call RestoreAppState: Exit Sub
        ElseIf StrComp(LCase(mid$(Cells(1, 1).Value, 1, 3)), "leg", 1) = 0 Then
            strSheetGraphName = "Graph_" + strSheetDataName
            Results = vbNullString
            Call CombineLegend
            ActiveWorkbook.Save
            End
        ElseIf StrComp(LCase(Cells(1, 1).Value), "debug", 1) = 0 Then
            Cells(1, 1).Value = "Grating"
            testMacro = "debugGraph"
            Call debugAll
            End
        ElseIf StrComp(LCase(Cells(1, 1).Value), "debugn", 1) = 0 Then
            Cells(1, 1).Value = "Grating"
            testMacro = "debugGraphn"
            Call debugAll
            End
        End If
        
        For k = 0 To CInt(para / 3)
            If StrComp(Cells(1, (4 + (3 * k))).Value, "comp", 1) = 0 Then Exit For
        Next
        
        If k >= CInt(para / 3) Then
            cmp = -1
        Else
            cmp = k     ' position of comp if cmp < ncomp
        End If          ' "cmp" should not be used because it preserves the starting point of comp function!
        
        g = 0
        If StrComp(strAna, "ana", 1) = 0 And StrComp(TimeCheck, "yes", 1) = 0 Then TimeCheck = vbNullString
    ElseIf InStr(1, sh, "Cmp_") > 0 Then
        strSheetDataName = mid$(sh, 5, (Len(sh) - 4))

        If StrComp(LCase(Cells(10, 3).Value), "chem", 1) = 0 Then
            Cells(10, 3).Value = "In-BG"
            strAna = "FitComp"
            
            strSheetAnaName = "Cmp_" + strSheetDataName
            strSheetGraphName = "Graph_" + strSheetDataName
            Set sheetGraph = Worksheets(strSheetGraphName)
            Set sheetAna = Worksheets(strSheetAnaName)
            
            sheetGraph.Activate
            numXPSFactors = Cells(43, para + 12).Value
            numChemFactors = Cells(42, para + 12).Value

            If IsEmpty(Cells(51, para + 10)) = False Then
                sheetGraph.Range(Cells(40, para + 9), Cells((Cells(51, para + 10).End(xlDown).Row), para + 30)).Copy Destination:=sheetAna.Cells(40, para + 9)
            End If
            
            Set sheetGraph = Worksheets(strSheetAnaName)
            sheetGraph.Activate
            If Cells(43, para + 12).Value <> numXPSFactors Then Call PlotElem
            If Cells(42, para + 12).Value <> numChemFactors Then Call PlotChem
            strErr = "end"
            If Len(strErr) > 0 Then Call RestoreAppState: Exit Sub
        ElseIf StrComp(LCase(mid$(Cells(1, 1).Value, 1, 3)), "leg", 1) = 0 Then
            strSheetGraphName = "Cmp_" + strSheetDataName
            Results = vbNullString
            Call CombineLegend
            ActiveWorkbook.Save
            End
        ElseIf StrComp(LCase(mid$(Cells(1, 1).Value, 1, 4)), "auto", 1) = 0 Then
            strSheetGraphName = "Cmp_" + strSheetDataName
            ncomp = Cells(45, para + 10).Value
            Call GetAutoScale
            If Len(strErr) > 0 Then Call RestoreAppState: Exit Sub
        Else
            strSheetAnaName = "Exc_" + strSheetDataName
            strSheetGraphName = "Cmp_" + strSheetDataName
            ncomp = Range(Cells(10, 1), Cells(10, 1).End(xlToRight)).Columns.Count / 3
            Call ExportCmp("")
            ActiveWorkbook.Save
            If Len(strErr) > 0 Then Call RestoreAppState: Exit Sub
        End If
        
        For k = 0 To CInt(para / 3)
            If StrComp(Cells(1, (4 + (3 * k))).Value, "comp", 1) = 0 Then Exit For
        Next
        
        If k >= CInt(para / 3) Then
            cmp = -1
        Else
            cmp = k     ' position of comp if cmp < ncomp
        End If          ' "cmp" should not be used because it preserves the starting point of comp function!
    ElseIf InStr(1, sh, "Fit_") > 0 Then
        If InStr(1, sh, "Fit_BE") > 0 And IsEmpty(Cells(1, 101).Value) = False Then
            strSheetDataName = Cells(1, 101).Value
        Else
            strSheetDataName = mid$(sh, 5, (Len(sh) - 4))
        End If
        
        wb = ActiveWorkbook.Name
        If Not ExistSheet("Graph_" + strSheetDataName) Then
            TimeCheck = MsgBox("Graph sheet " & "Graph_" + strSheetDataName & " is not found.", vbExclamation)
            End
        End If
        
        If Workbooks(wb).Sheets("Graph_" + strSheetDataName).Cells(40, para + 9).Value = "Ver." Then
        Else
            For q = 1 To 1000
                If StrComp(Workbooks(wb).Sheets("Graph_" + strSheetDataName).Cells(40, q + 9).Value, "Ver.", 1) = 0 Then Exit For
            Next
            para = q
        End If
        
        If LCase(Cells(1, 4).Value) = "ana" And Cells(1, 1).Value <> "Si" Then
            Cells(1, 4).Value = "Name"
            Set rng = [A:A]
            numData = Application.CountA(rng) - 19
            startEb = Cells(6, 101).Value
            endEb = Cells(7, 101).Value
            dblMax = Cells(3, 101).Value
            dblMin = Cells(2, 101).Value
            Application.Calculation = xlCalculationManual
            Call FitAnalysis
            Application.Calculation = xlCalculationAutomatic
            Application.CutCopyMode = False
            Cells(1, 1).Select
            If Len(strErr) > 0 Then Call RestoreAppState: Exit Sub
        ElseIf LCase(Cells(1, 4).Value) = "debug" Then
            Cells(1, 4).Value = "Name"
            testMacro = "debugFit"
            Call debugAll
            Application.CutCopyMode = False
            End
        ElseIf LCase(Cells(1, 4).Value) = "debuga" Then
            Cells(1, 4).Value = "Name"
            testMacro = "debugShift"
            Call debugAll
            Application.CutCopyMode = False
            End
        ElseIf LCase(Cells(1, 4).Value) = "debugf" Then
            Cells(1, 4).Value = "Name"
            testMacro = "debugPara"
            Call debugAll
            Application.CutCopyMode = False
            End
        ElseIf LCase(Cells(1, 4).Value) = "lmfit" Then
            Cells(1, 4).Value = "Name"
            Call ExportLmfit
            Application.CutCopyMode = False
            strErr = "exported"
            If Len(strErr) > 0 Then Call RestoreAppState: Exit Sub
        ElseIf mid$(LCase(Cells(1, 4).Value), 1, 3) = "exp" Then
            If InStr(1, sh, "Fit_BE") > 0 Then
                strSheetAnaName = "Exp_" & sh
                strSheetFitName = sh
            Else
                strSheetAnaName = "Exp_Fit_" & strSheetDataName
                strSheetFitName = "Fit_" & strSheetDataName
            End If
            Call ExportFit
            Cells(1, 4).Value = "Name"
            Application.CutCopyMode = False
            ActiveWorkbook.Save
            strErr = "exported"
            If Len(strErr) > 0 Then Call RestoreAppState: Exit Sub
        Else
            If InStr(1, sh, "Fit_BE") > 0 Then
                strMode = "Do fit range"
            Else
                strMode = "Do fit"
            End If
            Call FitCurve
            If Len(strErr) > 0 Then Call RestoreAppState: Exit Sub
        End If
    ElseIf InStr(1, sh, "Ana_") > 0 Then
        strSheetDataName = mid$(sh, 5, (Len(sh) - 4))
        wb = ActiveWorkbook.Name
        
        If StrComp(Cells(1, para).Value, "Parameters", 1) = 0 Then
        Else
            For q = 1 To 1000
                If Cells(1, q).Value = "Parameters" Then
                    Exit For
                ElseIf q = 1000 Then
                    MsgBox "Ana sheet has no parameters to be compared."
                    End
                End If
            Next
            para = q
        End If

        Call FitRatioAnalysis
        
        Application.CutCopyMode = False
        End
    ElseIf InStr(1, sh, "Exp_") > 0 Then
        If InStr(1, sh, "Exp_Fit_") > 0 Then
            ActiveSheet.Columns("B:C").EntireColumn.Delete
            Do While IsEmpty(Cells(1, 3).Value) = False
                ActiveSheet.Columns("C").EntireColumn.Delete
            Loop
            
            ActiveSheet.Cells(1, 2).Value = mid$(sh, 9, Len(sh) - 8) & "n"
        End If
        Call Convert2Txt("", "csv")
        TimeCheck = MsgBox("Data were exported in the csv files.", vbExclamation)
        End
    ElseIf InStr(1, sh, "Norm_") > 0 Or InStr(1, sh, "Edge_") > 0 Or InStr(1, sh, "Diff_") > 0 Then
        strSheetDataName = ActiveSheet.Name
    Else
        If InStr(ActiveWorkbook.Name, ".") < 1 Then
            flag = Application.Dialogs(xlDialogSaveAs).Show
            Call ScreenOff
            If flag = False Then
                TimeCheck = MsgBox("Save the file with the extension: xlsx!", vbExclamation)
                End
            End If
        End If
        
        strTest = mid$(ActiveWorkbook.Name, 1, InStrRev(ActiveWorkbook.Name, ".") - 1)
        strTest = mid$(strTest, 1, 19)
        
        If Not ExistSheet(strTest) Then
            If StrComp(mid$(Cells(1, 1).Value, 2, 4), "E/eV", 1) = 0 Then
                ActiveSheet.Name = strTest ' follow the name of work book
                strSheetDataName = strTest
            Else
                ActiveSheet.Name = mid$(sh, 1, 19) ' follow the name of work sheet
                strSheetDataName = mid$(sh, 1, 19)
            End If
        Else
            strSheetDataName = strTest
        End If
        
        strCasa = "User Defined"   ' default database for XPS
        strAES = "User Defined"   ' default database for AES
        strchm = "Tech DB"  ' default database for Chem
    End If
    
    If Not ExistSheet(strSheetDataName) Then End
    
    strSheetGraphName = "Graph_" + strSheetDataName
    strSheetFitName = "Fit_" + strSheetDataName
    
    Set sheetData = Worksheets(strSheetDataName)
    Worksheets(strSheetDataName).Activate
    wb = ActiveWorkbook.Name
    wb = mid$(wb, 1, InStrRev(wb, ".") - 1) + ".xlsx"
    
    Application.DisplayAlerts = False
    If Len(ActiveWorkbook.Path) < 2 Then
        Application.Dialogs(xlDialogSaveAs).Show
        Call ScreenOff
    Else
        On Error GoTo Error1
        wbpath = ActiveWorkbook.Path
        ' If a workbook already named wb happens to be open (a stale leftover
        ' from an earlier interrupted/errored batch run, since this exact
        ' filename is only ever produced by this one conversion step), close
        ' it first - SaveAs to a name that collides with a currently-open
        ' workbook fails outright (caught below as Error1/"errSaveAsFailed").
        ' Must exclude the case where the "already open" workbook named wb IS
        ' the ActiveWorkbook itself: for a raw txt/csv file, this whole SaveAs
        ' block runs on EVERY call to SheetNameAnalysis (the sheet name stays
        ' unrecognized/generic, so it keeps falling into this same shared
        ' block), and after the first call has already renamed/saved the file
        ' to wb, every later call finds wb == ActiveWorkbook.Name - that's the
        ' normal, expected state, not a stale duplicate. Closing the active
        ' workbook out from under the running macro here (as the unqualified
        ' check below used to do) discarded whatever the caller had just set
        ' on it (e.g. debugAll's Cells(1,2)="phi" flag before its second
        ' Call CLAM2 to drive ExportPHI) and aborted the run silently right
        ' after the raw-file conversion, before the file's actual dispatch
        ' (ExportPHI/MultipakE/etc.) ever ran - matching the reported "csv
        ' processing halts right after the xlsx is created" symptom exactly.
        If WorkbookOpen(wb) And StrComp(ActiveWorkbook.Name, wb, 1) <> 0 Then Workbooks(wb).Close SaveChanges:=False
        ' A prior session added an unconditional "If Mac Then grantFileAccess"
        ' call here, reasoning that macOS's app sandbox hadn't yet granted
        ' write access to this new .xlsx filename (Excel was only handed
        ' access to the originally-opened raw file's own path). But this
        ' SaveAs runs near the start of EVERY single CLAM2 call, for every
        ' file format, including files already saved as .xlsx being
        ' reprocessed - and GrantAccessToMultipleFiles always shows its own
        ' native macOS file-chooser panel with no way to detect "already
        ' granted" (same root cause documented on debugAll's own file-picker
        ' step). That made this the single most-executed code path in the
        ' whole pipeline into a per-file blocking dialog, breaking debugAll
        ' batches outright (v853, the last confirmed-working baseline for
        ' batch csv/xlsx processing, never had this call here at all -
        ' restored to match it exactly).
        ActiveWorkbook.SaveAs Filename:=wbpath + backSlash + wb, FileFormat:=xlOpenXMLWorkbook
        Call ScreenOff
    End If
    Application.DisplayAlerts = True
    ' Windows Excel silently resets ScreenUpdating/EnableEvents to True after
    ' ActiveWorkbook.SaveAs (well-documented Excel quirk - title bar/taskbar/
    ' recent-files refresh triggers it), and this SaveAs runs on essentially
    ' every CLAM2 run, near the very start of the pipeline, long before
    ' FormatCLAM2/PlotCLAM2 build the Graph sheet and its charts and long
    ' before ElemXPS's InputBox. Nothing downstream re-disabled ScreenUpdating
    ' after this point, so the entire rest of a run - here through ElemXPS -
    ' was fully visible on Windows regardless of the ScreenUpdating=False set
    ' earlier in this same Sub. Re-assert it now (skip in "debug" mode, same
    ' as RestoreAppState/ElemXPS).
    Call ScreenOff
    If mid$(testMacro, 1, 5) <> "debug" Then Application.EnableEvents = False
    Exit Sub
Error1:
    ' Previously just Err.Clear then End Sub: that skipped the
    ' "Application.DisplayAlerts = True" a few lines above (this jump lands
    ' past it), so DisplayAlerts stayed False for the rest of the run, and it
    ' never set strErr, so CLAM2's own caller-side check right after
    ' "Call SheetNameAnalysis" ("If Len(strErr) > 0 Then Exit Sub") never
    ' fired. The workbook was left exactly as opened - still backed by the
    ' ORIGINAL file on disk, since this SaveAs is what's supposed to convert
    ' it to .xlsx - yet the pipeline fell straight through into
    ' TargetDataAnalysis and ran the entire analysis (FormatCLAM2/PlotCLAM2/
    ' ElemXPS/FitCurve, new Graph/Fit/Check sheets, etc.) against that same
    ' still-unconverted workbook. With DisplayAlerts left False, any save
    ' later triggered on Close/End keeps the implicit "Yes, save" default
    ' instead of prompting, so all of that generated analysis data could get
    ' written straight back over the original file - the opposite of this
    ' pipeline's intent (convert to a separate .xlsx, leave the original
    ' input untouched), and it destroys the original file for repeat testing.
    ' Restoring DisplayAlerts and setting strErr here aborts the run right
    ' here instead, matching every other failure path in this Sub (e.g.
    ' "errIll-formed" in FormatCLAM2).
    ' On Mac, retry once with an explicit grantFileAccess before giving up:
    ' this SaveAs writes a NEW filename (the raw file's own name with its
    ' extension swapped to .xlsx) that the sandbox may never have granted
    ' write access to - Excel's Open dialog (or Select_File_Or_Files_Mac's
    ' AppleScript picker) only scopes access to the exact file the user
    ' selected, not to this derived sibling name. Retrying via Resume re-runs
    ' the SaveAs line itself, so a genuine one-off permission gap is fixed
    ' silently instead of aborting the file; a repeat failure after the
    ' retry (or any non-Mac cause) still falls through to strErr below.
    If Application.OperatingSystem Like "*Mac*" And Not saveAsRetried Then
        saveAsRetried = True
        Err.Clear
        grantFileAccess (Array(wbpath + backSlash + wb))
        Resume
    End If
    Application.DisplayAlerts = True
    Err.Clear
    If mid$(testMacro, 1, 5) <> "debug" Then MsgBox "Could not save """ & wb & """ as .xlsx (SaveAs failed" & IIf(Application.OperatingSystem Like "*Mac*", " - check that Excel has file access permission for this folder on this Mac", "") & "). Stopping here so the original file is not modified.", vbExclamation
    Call ScreenOff
    strErr = "errSaveAsFailed"
End Sub

Sub TargetDataAnalysis()
    strMode = Cells(1, 1).Value

    ' Belt-and-suspenders re-assert: whatever left ScreenUpdating/EnableEvents
    ' in an uncertain state at the end of SheetNameAnalysis (the SaveAs
    ' re-assert added there, or any other Windows modal-dialog reset not yet
    ' identified), this guarantees both are off before KeBL's own InputBox,
    ' PlotCLAM2, and ElemXPS's InputBox run - closing the gap reported as
    ' "still updating before the element dialog" even after the SaveAs fix.
    Call ScreenOff
    If mid$(testMacro, 1, 5) <> "debug" Then Application.EnableEvents = False

    If InStr(strMode, "E/eV") > 0 Then          ' Manually imported data analsysis
        Do
            If InStr(strMode, "'") > 0 Then     ' remove "'" generated in Igor produced text
                q = InStr(strMode, "'")
                strMode = Left$(strMode, q - 1) + mid$(strMode, q + 1)
            Else
                Cells(1, 1).Value = strMode
                Exit Do
            End If
        Loop
        
        If InStr(Cells(1, 3).Value, "E/eV") > 0 Then
            Call Convert2Txt("", "csv")
            TimeCheck = MsgBox("Data were exported in the text files.", vbExclamation)
            End
        End If
        
        If cmp >= 0 Then
            Call GetCompare
        ElseIf StrComp(strAna, "ana", 1) = 0 Then
            Call FitCurve
        ElseIf StrComp(strAna, "chem", 1) = 0 Then
            Call PlotChem
        ElseIf StrComp(strAna, "elem", 1) = 0 Then
            Set sheetGraph = Worksheets(strSheetGraphName)
            If LCase(sheetGraph.Cells(10, 1).Value) = "pe" Then
                sheetGraph.Cells(10, 3).Value = "De"   'strl(3)
            Else
                sheetGraph.Cells(10, 3).Value = "In"   'strl(3)
            End If
            Call ElemXPS
            Call PlotElem
        Else
            Call KeBL            ' KE, BE, PE, GE, QE, AE, ME/eV data setup
            
            If Len(strErr) > 0 Then Call RestoreAppState: Exit Sub
            
            If StrComp(strMode, "GE/eV", 1) = 0 Then        ' Grating scan with fixed gap
                Call EngBL
                Call descriptHidden1
                Call GetOut
            Else
                Call PlotCLAM2
                If Len(strErr) > 0 Then Call RestoreAppState: Exit Sub
                Call ElemXPS
                If Len(strErr) > 0 Then Call RestoreAppState: Exit Sub
                Call PlotElem
                If Len(strErr) > 0 Then Call RestoreAppState: Exit Sub
                Call FitCurve
            End If
        End If
    Else
        strMode = mid$(Cells(2, 1).Value, 1, 5)
        If StrComp(strMode, "CLAM2", 1) = 0 Or StrComp(strMode, "Photo", 1) = 0 Then
            If cmp >= 0 Then
                Call GetCompare
            Else
                Call FormatData
                If Len(strErr) > 0 Then Call RestoreAppState: Exit Sub
                Call PlotCLAM2
                If Len(strErr) > 0 Then Call RestoreAppState: Exit Sub
                Call ElemXPS
                If Len(strErr) > 0 Then Call RestoreAppState: Exit Sub
                Call PlotElem
                If Len(strErr) > 0 Then Call RestoreAppState: Exit Sub
                Call FitCurve
            End If
        Else
            For j = 1 To 5  ' check vamas in the first 5 lines
                'Debug.Print "vamas", j
                If StrComp(mid$(Cells(j, 1).Value, 1, 5), "VAMAS", 1) = 0 Then
                    Call LoadVAMAS ' Load vamas format (multipak exported iso format)
                    Exit For
                End If
            Next
            Call GetOut
        End If
    End If
End Sub

Function VAMAS_CleanLabel(ByVal s As String) As String
' PHI MultiPak's VAMAS text export pads the block-name fields LoadVAMAS reads
' into ElemD (species/transition, e.g. "C" and "1s") with non-printable
' control characters that don't show up when the text is read as a line, but
' get carried straight through into ElemD -> strSheetGraphName -> both the
' new sheet's name and (via Fname below) the exported .txt filename. Excel's
' own sheet-name validation only rejects \/?*[]: , not control characters, so
' Worksheets.Add().Name never raises on them - the corruption is invisible
' right up until Finder/Terminal render the resulting filename, where each
' control character shows as a literal "?" placeholder glyph (reported as
' "PVDF_C?1s?.txt" for a region that should have been named "PVDF_C1s.txt").
' Strip anything outside ordinary printable ASCII (and a stray literal "?",
' belt-and-suspenders) before this text is ever used to build a name.
    Dim i As Long, ch As Long, result As String
    result = ""
    For i = 1 To Len(s)
        ch = AscW(mid$(s, i, 1))
        If ch >= 32 And ch <> 63 And ch <> 127 Then result = result & mid$(s, i, 1)
    Next i
    VAMAS_CleanLabel = Trim$(result)
End Function

Function VMS_Num(ByVal v As Variant) As Double
' v9.08: a VAMAS numeric line as Excel stored it. Excel already converts a
' plain number line to a Double, so CDbl is used for those (locale-safe);
' anything else is read with Val (always "." decimal).
    If IsNumeric(v) Then
        VMS_Num = CDbl(v)
    Else
        VMS_Num = Val(CStr(v))
    End If
End Function

Function VMS_IsIn(ByVal s As String, ByVal list As String) As Boolean
' True if s is one of the "|"-separated items in list (VAMAS keyword tests).
    VMS_IsIn = (InStr(1, "|" & list & "|", "|" & Trim$(s) & "|", vbBinaryCompare) > 0)
End Function

Sub LoadVAMAS()
' v9.08: rewritten to read the VAMAS (ISO 14976) layout field by field, as the
' standard defines it, instead of at fixed offsets taken from PHI MultiPak
' exports. The old fixed offsets only fit files with no experimental
' variables and one ordinate per point, so Kratos AXIS Supra (ESCApe)
' exports - 4 experimental variables (Index, PositionX/Y/Z), 2 values per
' point (Intensity and Transmission, interleaved), and the region count left
' at 1 while each block is a different region - were read as "0 blocks" and
' nothing was written. For PHI MultiPak files every field lands on the same
' line as before, so their sheets, names and .txt files are unchanged.
'
' Other changes:
'  - Leading blank lines before the "VAMAS" line are skipped (some AXIS
'    Supra exports start with two).
'  - When a file declares one region but holds several blocks with different
'    names (AXIS Supra), each block is treated as its own region.
'  - An XPS block on a kinetic-energy axis is written as binding energy,
'    BE = source energy - KE. Checked on the AXIS Supra files: C 1s 284.7-
'    284.9 eV, O 1s 529.9 eV, Ti 2p3/2 458.5 eV. Their KE scale is already
'    referenced to the Fermi level, so the work function in the file (-4.5)
'    is not applied. UPS/AES blocks stay on kinetic energy.
'  - When a block holds several corresponding variables, only the first
'    (the intensity) is written.
'  - A .txt file is written for every block whenever the file has more than
'    one block (before: only when more than one region was declared).
    Dim C1 As Variant, C2 As Variant, rng As Range, strPath As String, strTest As String, fName As String
    Dim r As Long, nRows As Long, i As Long, b As Long, jL As Long, outV As Variant
    Dim expMode As String, scanMode As String, nRegDecl As Long, nExpVar As Long, nIncl As Long, nFutBlk As Long, numBlocks As Long
    Dim tech As String, nCorr As Long, nOrd As Long, nAdd As Long, nReg As Long, k As Long, p As Long
    Dim bLabel() As String, bTech() As String, bAxis() As String, bHv() As Double, bX0() As Double, bDx() As Double
    Dim bNpts() As Long, bNcorr() As Long, bData() As Long
    Dim sputT As String, sdpM As String, mapM As String, base As String, prevLabel As String, lab As String, xVal As Double, toBE As Boolean

    sputT = "FABMS|FABMS energy spec|ISS|SIMS|SIMS energy spec|SNMS|SNMS energy spec"
    sdpM = "MAPDP|MAPSVDP|SDP|SDPSV"
    mapM = "MAP|MAPDP"

    strPath = ActiveWorkbook.path
    strSheetDataName = ActiveSheet.Name

    Set sheetAna = Worksheets(strSheetDataName)
    Set rng = sheetAna.UsedRange
    C1 = rng
    If Not IsArray(C1) Then Exit Sub
    nRows = UBound(C1, 1)

    ' v9.08: a Windows (CR+LF) file read on Mac can keep a CR or LF at the end
    ' of each line. Remove them, so the keyword tests ("NORM", "REGULAR", the
    ' axis label, ...) still match and the numbers read as numbers.
    For i = 1 To nRows
        If VarType(C1(i, 1)) = vbString Then
            C1(i, 1) = Trim$(Replace(Replace(Replace(C1(i, 1), vbCr, ""), vbLf, ""), vbTab, " "))
        End If
    Next i

    On Error GoTo VamasFormatErr

    ' ---- header ----
    r = 1
    Do While r <= 5 And r < nRows
        If StrComp(mid$(Trim$(CStr(C1(r, 1))), 1, 5), "VAMAS", 1) = 0 Then Exit Do
        r = r + 1
    Loop
    r = r + 5                                       ' format id, institution, instrument, operator, experiment id
    r = r + 1 + CLng(VMS_Num(C1(r, 1)))             ' comment lines
    expMode = Trim$(CStr(C1(r, 1))): r = r + 1
    scanMode = Trim$(CStr(C1(r, 1))): r = r + 1
    If StrComp(scanMode, "REGULAR", 1) <> 0 Then Err.Raise vbObjectError + 50, , "only REGULAR scan mode is supported (this file: " & scanMode & ")"
    nRegDecl = 1
    If VMS_IsIn(expMode, "MAP|MAPDP|NORM|SDP") Then nRegDecl = CLng(VMS_Num(C1(r, 1))): r = r + 1
    If VMS_IsIn(expMode, mapM) Then r = r + 3        ' analysis positions, discrete x, discrete y
    nExpVar = CLng(VMS_Num(C1(r, 1))): r = r + 1 + 2 * nExpVar    ' label + unit each
    nIncl = CLng(VMS_Num(C1(r, 1))): r = r + 1 + Abs(nIncl)
    If nIncl <> 0 Then Err.Raise vbObjectError + 51, , "a parameter inclusion/exclusion list is not supported"
    r = r + 1 + CLng(VMS_Num(C1(r, 1)))             ' manually entered items
    i = CLng(VMS_Num(C1(r, 1)))                      ' future upgrade experiment entries
    nFutBlk = CLng(VMS_Num(C1(r + 1, 1)))            ' future upgrade block entries
    r = r + 2 + i
    numBlocks = CLng(VMS_Num(C1(r, 1))): r = r + 1
    If numBlocks < 1 Then Err.Raise vbObjectError + 52, , "the file declares no data blocks"

    ReDim bLabel(1 To numBlocks): ReDim bTech(1 To numBlocks): ReDim bAxis(1 To numBlocks)
    ReDim bHv(1 To numBlocks): ReDim bX0(1 To numBlocks): ReDim bDx(1 To numBlocks)
    ReDim bNpts(1 To numBlocks): ReDim bNcorr(1 To numBlocks): ReDim bData(1 To numBlocks)

    ' ---- blocks: first pass collects what each sheet needs ----
    For b = 1 To numBlocks
        r = r + 9                                    ' block id, sample id, y/m/d, h/m/s, GMT offset
        r = r + 1 + CLng(VMS_Num(C1(r, 1)))          ' block comment lines
        tech = Trim$(CStr(C1(r, 1))): r = r + 1
        bTech(b) = tech
        If VMS_IsIn(expMode, mapM) Then r = r + 2    ' x, y coordinates
        r = r + nExpVar                              ' experimental variable values
        r = r + 1                                    ' analysis source label
        If VMS_IsIn(expMode, sdpM) Or VMS_IsIn(tech, sputT) Then r = r + 3
        bHv(b) = VMS_Num(C1(r, 1)): r = r + 4        ' source energy, strength, beam width x/y
        If VMS_IsIn(expMode, "MAP|MAPDP|MAPSV|MAPSVDP|SEM") Then r = r + 2
        If VMS_IsIn(expMode, "MAPSV|MAPSVDP|SEM") Then r = r + 6
        r = r + 4                                    ' source polar/azimuth, analyser mode, pass energy
        If tech = "AES diff" Then r = r + 1
        r = r + 7                                    ' magnification, work function, target bias, width x/y, analyser polar/azimuth
        bLabel(b) = VAMAS_CleanLabel(CStr(C1(r, 1))) & VAMAS_CleanLabel(CStr(C1(r + 1, 1)))
        r = r + 3                                    ' species, transition, charge
        bAxis(b) = LCase$(Trim$(CStr(C1(r, 1))))
        bX0(b) = VMS_Num(C1(r + 2, 1))
        bDx(b) = VMS_Num(C1(r + 3, 1))
        r = r + 4
        nCorr = CLng(VMS_Num(C1(r, 1))): r = r + 1 + 2 * nCorr
        If nCorr < 1 Then nCorr = 1
        bNcorr(b) = nCorr
        r = r + 4                                    ' signal mode, collection time, # scans, time correction
        If VMS_IsIn(tech, "AES diff|AES dir|EDX|ELS|UPS|XPS|XRF") And VMS_IsIn(expMode, sdpM) Then r = r + 7
        r = r + 3                                    ' sample tilt polar/azimuth, rotation
        nAdd = CLng(VMS_Num(C1(r, 1))): r = r + 1 + 3 * nAdd
        r = r + nFutBlk
        nOrd = CLng(VMS_Num(C1(r, 1))): r = r + 1 + 2 * nCorr     ' # ordinates, then min/max per variable
        bNpts(b) = nOrd \ nCorr
        bData(b) = r
        r = r + nOrd
        If r - 1 > nRows Then Err.Raise vbObjectError + 53, , "block " & b & " runs past the end of the file"
    Next b
    On Error GoTo 0

    ' ---- region count ----
    nReg = nRegDecl
    If nReg < 1 Or nReg > numBlocks Then nReg = numBlocks
    If numBlocks Mod nReg <> 0 Then nReg = numBlocks
    If nReg = 1 And numBlocks > 1 Then
        If bLabel(1) <> bLabel(2) Then nReg = numBlocks       ' AXIS Supra: one block per region
    End If

    ' ---- second pass: one sheet (and .txt) per block ----
    If StrComp(mid$(strSheetDataName, 1, 6), "Vamas_", 1) = 0 Then strSheetDataName = mid$(strSheetDataName, 7, Len(strSheetDataName) - 6)
    base = Trim$(strSheetDataName)
    prevLabel = vbNullString
    For b = 1 To numBlocks
        k = ((b - 1) Mod nReg) + 1
        p = ((b - 1) \ nReg) + 1

        lab = bLabel(b)
        For i = 1 To Len("\/:*?[]")
            lab = Replace(lab, mid$("\/:*?[]", i, 1), "")
        Next i
        If lab = prevLabel Then
            ElemD = lab & k
        Else
            ElemD = lab
        End If
        prevLabel = lab

        pe = bHv(b)
        toBE = False
        If bAxis(b) = "binding energy" Then
            strMode = "BE/eV"
        ElseIf bAxis(b) = "kinetic energy" Then
            If bTech(b) = "XPS" And bHv(b) > 0 And bHv(b) < 1E+30 Then
                strMode = "BE/eV"
                toBE = True
            Else
                strMode = "KE/eV"
            End If
        ElseIf bAxis(b) = "photon energy" Then
            strMode = "PE/eV"
        Else
            strMode = "BE/eV"
        End If
        startEk = bX0(b)
        stepEk = bDx(b)
        numData = bNpts(b)

        If nReg > 1 And nReg = numBlocks Then
            strSheetGraphName = base + "_" + ElemD
        ElseIf nReg < numBlocks Then
            strSheetGraphName = base + "_" + ElemD + CStr(p)
        Else
            strSheetGraphName = base
        End If
        strSheetGraphName = Left$(strSheetGraphName, 31)
        If b = 1 Then sheetAna.Name = Left$("Vamas_" + base, 31)

        If ExistSheet(strSheetGraphName) Then
            Application.DisplayAlerts = False
            Worksheets(strSheetGraphName).Delete
            Application.DisplayAlerts = True
        End If

        Worksheets.Add().Name = strSheetGraphName
        Set sheetGraph = Worksheets(strSheetGraphName)
        sheetGraph.Activate

        ReDim C2(1 To 1 + numData, 1 To 2)
        For jL = 0 To numData - 1
            xVal = bX0(b) + jL * bDx(b)
            If toBE Then xVal = bHv(b) - xVal
            C2(2 + jL, 1) = WorksheetFunction.Round(xVal, 3)
            C2(2 + jL, 2) = VMS_Num(C1(bData(b) + jL * bNcorr(b), 1))     ' first corresponding variable
        Next jL
        C2(1, 1) = strMode
        C2(1, 2) = "PE: " & pe & " eV"
        sheetGraph.Range(sheetGraph.Cells(1, 1), sheetGraph.Cells(1 + numData, 2)).Value = C2

        If numBlocks > 1 Then
            fName = strPath + backSlash + strSheetGraphName & ".txt"
            fileNum = FreeFile(0)
            outV = sheetGraph.Range(sheetGraph.Cells(1, 1), sheetGraph.Cells(1 + numData, 2)).Value
            Open fName For Output As #fileNum
            For jL = 1 To 1 + numData
                strTest = outV(jL, 1) & vbTab & outV(jL, 2)
                Print #fileNum, strTest
            Next jL
            Close #fileNum
        End If
    Next b

    If numBlocks > 1 Then sheetAna.Activate
    Exit Sub

VamasFormatErr:
    ' Reported once, through GetOut's "Error code" message (silent in debugAll).
    Debug.Print "LoadVAMAS: skipped """ & ActiveWorkbook.Name & """ - " & Err.Description
    strErr = "errVAMAS: " & Err.Description
End Sub

Sub PlotCLAM2()
    Dim C1 As Variant, C2 As Variant, C3 As Variant, C4 As Variant, imax As Integer, sig As Integer, SourceRangeColor1 As Long, SourceRangeColor2 As Long, strTest As String
    
    sig = 1
    imax = numData + 10
    If ExistSheet(strSheetGraphName) Then
        Application.DisplayAlerts = False
        Worksheets(strSheetGraphName).Delete
        Application.DisplayAlerts = True
    End If

    If ExistSheet(strSheetFitName) Then
        Application.DisplayAlerts = False
        Worksheets(strSheetFitName).Delete
        Application.DisplayAlerts = True
    End If
    
    If Len(strSheetGraphName) > 30 And StrComp(mid$(strSheetGraphName, 1, 11), "Graph_Norm_") = 0 Then
        MsgBox "File name """ & mid$(strSheetGraphName, 12, Len(strSheetGraphName) - 14) & """ should be <= 16", vbOKOnly, "Error in length of filename: " & Len(mid$(strSheetGraphName, 12, Len(strSheetGraphName) - 14))
        End
    End If
    
    Worksheets.Add().Name = strSheetGraphName
    Set sheetGraph = Worksheets(strSheetGraphName)
    sheetGraph.Activate
    
    Set dataBGraph = Range(Cells(11, 2), Cells(11, 2).Offset(numData - 1, 1))
    Set dataKGraph = Union(Range(Cells(11, 1), Cells(11, 1).Offset(numData - 1, 0)), Range(Cells(11, 3), Cells(11, 3).Offset(numData - 1, 0)))
    Set dataKeGraph = Range(Cells(11, 1), Cells(11, 1).Offset(numData - 1, 0))
    Set dataBeGraph = dataKeGraph.Offset(, 1)
    dataKeGraph.Value = dataKeData.Value
    C1 = dataKeData      ' C first column
    C2 = dataIntData     ' U second column
    C3 = dataKeGraph.Offset(, 2)    ' dataIntGraph    ' A
    
    If StrComp(strMode, "AE/eV", 1) = 0 Or StrComp(strMode, "PE/eV", 1) = 0 Then
        C3 = Differ(wf, C1, C2)
        Range(Cells(11, 2), Cells((numData + 10), 2)) = C2
    ElseIf InStr(strMode, "E/eV") > 0 Then
        If StrComp(Cells(1, 3).Value, "Ip", 1) = 0 Or StrComp(Cells(1, 3).Value, "Ie", 1) = 0 Then
            C4 = dataKeData.Offset(, 2)
        Else
            C4 = dataKeData.Offset(, para + 30)      ' Empty Ip
        End If
        
        For n = 1 To numData
            If IsEmpty(C4(n, 1)) Then
                C4(n, 1) = 1
            Else
                If IsNumeric(C4(n, 1)) = False Then     ' v9.07: was C3 (the empty output column), so a text Ip cell was never caught
                    C4(n, 1) = 1
                Else
                    If C4(n, 1) <= 0 Then
                        C4(n, 1) = 1
                    End If
                End If
            End If
            
            C3(n, 1) = (C2(n, 1) / C4(n, 1))
        Next
    Else
        If WorksheetFunction.Average(C2) < 0 Then sig = -1
        For n = 1 To numData
            If IsNumeric(C2(n, 1)) = False Then Exit For
            C3(n, 1) = C2(n, 1) * sig * 1
        Next
    End If

    Range(Cells(11, 3), Cells((numData + 10), 3)) = C3
    If StrComp(strMode, "BE/eV", 1) <> 0 Then
        If Cells(11, 1).Value > Cells(12, 1).Value Then
            Range(Cells(11, 1), Cells((numData + 10), 3)).Sort key1:=Cells(11, 1), order1:=xlAscending
        End If
    End If
    
    Call descriptGraph
    Call scalecheck
    
    If strMode = "ME/eV" Then Call SheetCheckGenerator      ' Check Sheet for "ME/eV"

    If numMajorUnit > 0 Then
        If startEk > 0 Then
            startEk = Application.Floor(startEk, numMajorUnit)
        Else
            startEk = Application.Ceiling(startEk, (-1 * numMajorUnit))
        End If
    
        If endEk > 0 Then
            endEk = Application.Ceiling(endEk, numMajorUnit)
        Else
            endEk = Application.Floor(endEk, (-1 * numMajorUnit))
        End If
    End If
    
    Call AddEmbeddedChart(strSheetGraphName)
    ActiveChart.ChartType = xlXYScatterLinesNoMarkers 'xlXYScatterSmoothNoMarkers
    ActiveChart.SetSourceData Source:=dataBGraph, PlotBy:=xlColumns
    ' Charts are embedded directly by AddEmbeddedChart (v9.11): the old
    ' Charts.Add + .Location built each chart on a full-window chart sheet
    ' first and reset ScreenUpdating on Windows. Keep the screen frozen.
    Call ScreenOff
    If mid$(testMacro, 1, 5) <> "debug" Then Application.EnableEvents = False
    ActiveChart.SeriesCollection(1).Name = ActiveWorkbook.Name  '"BE graph"
    ActiveChart.ChartTitle.Delete
    
    With ActiveChart.Axes(xlCategory, xlPrimary)
        If StrComp(strl(1), "Pe", 1) = 0 Or StrComp(strl(3), "De", 1) = 0 Or StrComp(strl(1), "Po", 1) = 0 Then
            .MinimumScale = startEb
            .MaximumScale = endEb
            .Crosses = xlMinimum
        Else
            .MinimumScale = endEb
            .MaximumScale = startEb
            .ReversePlotOrder = True
            .Crosses = xlMaximum
        End If
        .HasTitle = True
        .AxisTitle.Text = strl(0)
    End With
    
    SourceRangeColor1 = ActiveChart.SeriesCollection(1).Border.Color
    
    With ActiveSheet.ChartObjects(1)
        .Top = 20
    End With

    If StrComp(strl(1), "Be", 1) = 0 Or StrComp(strl(1), "Po", 1) = 0 Then GoTo SkipGraph2
    
    Call AddEmbeddedChart(strSheetGraphName)
    ActiveChart.ChartType = xlXYScatterLinesNoMarkers 'xlXYScatterSmoothNoMarkers
    ActiveChart.SetSourceData Source:=dataKGraph, PlotBy:=xlColumns
    ' Same Location-triggered ScreenUpdating/EnableEvents reset as the BE
    ' graph above - re-assert again for this KE graph.
    Call ScreenOff
    If mid$(testMacro, 1, 5) <> "debug" Then Application.EnableEvents = False
    ActiveChart.SeriesCollection(1).Name = ActiveWorkbook.Name  '"KE graph"
    ActiveChart.ChartTitle.Delete

    With ActiveChart.Axes(xlCategory, xlPrimary)
        .MinimumScale = startEk
        .MaximumScale = endEk
        .HasTitle = True
        If StrComp(strl(1), "Pe", 1) = 0 Then
            .AxisTitle.Text = "Photon energy (eV)"
        Else
            .AxisTitle.Text = "Kinetic energy (eV)"
        End If
    End With

    ActiveChart.SeriesCollection(1).Border.ColorIndex = 22
    SourceRangeColor2 = ActiveChart.SeriesCollection(1).Border.Color

    Range(Cells(10, 1), Cells(10, 1)).Interior.Color = SourceRangeColor2
    Range(Cells(9 + (imax), 1), Cells(9 + (imax), 1)).Interior.Color = SourceRangeColor2
            
    With ActiveSheet.ChartObjects(2)
        .Top = 1 * (500 / windowSize) + 20
    End With
    
SkipGraph2:
    
    Dim myChartOBJ As ChartObject
    For Each myChartOBJ In ActiveSheet.ChartObjects
        With myChartOBJ
            .Left = 200
            .Width = (550 * windowRatio) / windowSize
            .Height = 500 / windowSize
            '.Chart.Legend.Delete
        End With
        With myChartOBJ.Chart.Axes(xlCategory, xlPrimary)
            .MinorTickMark = xlOutside
            .AxisTitle.Font.Size = 12
            .AxisTitle.Font.Bold = False
            .HasMajorGridlines = True
            If numMajorUnit <> 0 Then
                .MajorUnit = numMajorUnit
            Else
                .MinimumScaleIsAuto = True
                .MaximumScaleIsAuto = True
            End If
            .MajorGridlines.Border.LineStyle = xlDot
        End With
        With myChartOBJ.Chart.Axes(xlValue)
            If StrComp(strl(3), "De", 1) = 0 Then
                .HasTitle = True
                .AxisTitle.Text = "Intensity (arb. units)"
                .Crosses = xlMinimum
            Else
                .HasTitle = True
                If InStr(strMode, "E/eV") > 0 Then
                    .AxisTitle.Text = "Intensity (arb. units)"
                Else
                    .AxisTitle.Text = "Intensity normalized by Ip (arb. units)"
                End If
            End If
            If dblMin <> dblMax Then
                .MinimumScale = dblMin
                .MaximumScale = dblMax
            Else
                .MinimumScaleIsAuto = True
                .MaximumScaleIsAuto = True
            End If
            .AxisTitle.Font.Size = 12
            .AxisTitle.Font.Bold = False
            .MajorGridlines.Border.LineStyle = xlDot
        End With
        With myChartOBJ.Chart.Legend
            .Position = xlLegendPositionRight
            .IncludeInLayout = True
            .Left = (850 / windowSize)
            '.Width = 100
            '.Height = 100
            .Top = (50 / windowSize)
            With .Format.Fill
                .Visible = msoTrue
                .ForeColor.RGB = RGB(255, 255, 255)
                .ForeColor.TintAndShade = 0.1
            End With
        End With
        With myChartOBJ.Chart
            '.PlotArea.Height = ((500 - 40) / windowSize)
            .PlotArea.Width = (((550 * windowRatio) - 40) / windowSize)
            .ChartArea.Border.LineStyle = 0
            '.ChartArea.Interior.ColorIndex = xlNone    'transparent plot
        End With
    Next
    
    If StrComp(strl(3), "De", 1) = 0 Then
        ActiveSheet.ChartObjects(2).Activate
        With ActiveChart.Axes(xlValue)
            .MinimumScale = chkMin
            .MaximumScale = chkMax
        End With
        Cells(10, 3).Interior.Color = SourceRangeColor2
        Cells(9 + (imax), 3).Interior.Color = SourceRangeColor2
    End If
    
    Range(Cells(10, 2), Cells(10, 2)).Interior.Color = SourceRangeColor1

    If StrComp(strl(1), "Pe", 1) = 0 Or StrComp(strl(1), "Be", 1) = 0 Or StrComp(strl(1), "Po", 1) = 0 Then
        Range(Cells(10, 1), Cells(10, 1)).Interior.Color = SourceRangeColor1
        Cells(9 + (imax), 1).Interior.Color = SourceRangeColor1
    End If

    Range(Cells(9 + (imax), 2), Cells(9 + (imax), 2)).Interior.Color = SourceRangeColor1
    strTest = mid$(strSheetGraphName, InStr(strSheetGraphName, "_") + 1, Len(strSheetGraphName) - 6)
    Cells(8 + (imax), 2).Value = strTest + ".xlsx"
    Cells(9 + (imax), 1).Value = strl(1) + strTest
    Cells(9 + (imax), 2).Value = strl(2) + strTest
    Cells(9 + (imax), 3).Value = strl(3) + strTest
    
    If ExistSheet("Sort_" & strSheetDataName) Then
        Application.DisplayAlerts = False
        Worksheets("Sort_" & strSheetDataName).Delete
        Application.DisplayAlerts = True
    End If
    
    If strl(3) = "Pp" Then testMacro = "debug"
End Sub

Sub ElemXPS()
    Dim xpsoffset As Integer, aesoffset As Integer, asf As String, oriXPSFactors As Integer, rtoe As Single
    Dim Fname As Variant, Record As Variant, C1 As Variant, C2 As Variant, C3 As Variant, Elem As String, strTest As String
    Dim wbUD As Workbook, udErr As Long
    
    xpsoffset = 0
    
CheckElemAgain:

    If StrComp(mid$(testMacro, 1, 5), "debug", 1) = 0 Then
        ElemD = ElemX
    Else
        ElemD = Application.InputBox(Title:="Input atomic elements", Prompt:="Example:C,O,Co,etc ... without space!", Default:=ElemD, Type:=2)
        ' Excel silently resets ScreenUpdating/EnableEvents to True whenever a
        ' modal dialog (this InputBox) is shown, and never restores them -
        ' nothing downstream re-disabled them, so every screen operation from
        ' here through GetOut (PlotElem's chart series, sheet activations,
        ' Range writes) ran fully visible regardless of the ScreenUpdating=False
        ' set at the top of SheetNameAnalysis. Re-assert it now that the only
        ' dialog in this pipeline is closed (skip in "debug" mode, same as
        ' RestoreAppState, so stepping through code still shows live updates).
        Call ScreenOff
        If mid$(testMacro, 1, 5) <> "debug" Then Application.EnableEvents = False
    End If

    If ElemD <> "False" Then
        If ExistSheet(strSheetGraphName) Then
            Set sheetGraph = Worksheets(strSheetGraphName)
            sheetGraph.Activate
            numXPSFactors = sheetGraph.Cells(43, para + 12)
            numAESFactors = sheetGraph.Cells(44, para + 12)
            If numXPSFactors + numAESFactors > 0 Then
                With ActiveSheet.ChartObjects(1).Chart
                    For n = .SeriesCollection.Count To 1 Step -1
                        If .SeriesCollection(n).Name = "XPS peaks in BE" Or .SeriesCollection(n).Name = "AES peaks in BE" Or .SeriesCollection(n).Name = "Chem shft in BE" Then
                            .SeriesCollection(n).Delete
                        End If
                    Next n
                End With
                
                If ActiveSheet.ChartObjects.Count > 1 Then
                    With ActiveSheet.ChartObjects(2).Chart
                        For n = .SeriesCollection.Count To 1 Step -1
                            If .SeriesCollection(n).Name = "XPS peaks in KE" Or .SeriesCollection(n).Name = "AES peaks in KE" Or .SeriesCollection(n).Name = "Chem shft in KE" Then
                                .SeriesCollection(n).Delete
                            End If
                        Next n
                    End With
                End If
    
                sheetGraph.Range(Cells(51, para + 9), Cells(50 + numXPSFactors + numAESFactors, para + 20)).ClearContents
                Range(Cells(50, para + 24), Cells(51, para + 29).End(xlDown)).ClearContents
                numXPSFactors = 0
                numAESFactors = 0
                numChemFactors = 0
            End If
        End If
        If ElemD = "" Then  ' when you click "OK" without any element in box
            Call descriptHidden2
            Call FitCurve
            Exit Sub
        End If
    Else        ' when you click "cancel"
        Call GetOut
        Exit Sub
    End If
    
    n = 0
    j = 0
    k = 0
    q = 0
    
    Fname = direc + "UD.xlsx"
    xpsoffset = 2
    strCasa = "User Defined"

    ' v9.11: UD.xlsx is read through a workbook reference with its window
    ' hidden, never activated - opening and activating it showed its window
    ' (and reset ScreenUpdating) on Windows. When UD.xlsx was already open,
    ' the old code also left it as the active workbook.
    Set wbUD = Nothing
    If Not WorkbookOpen("UD.xlsx") Then
        graphexist = 0
        On Error Resume Next
        Set wbUD = Workbooks.Open(Fname, UpdateLinks:=0, ReadOnly:=True)
        udErr = Err.Number
        If Not wbUD Is Nothing Then wbUD.Windows(1).Visible = False
        On Error GoTo 0
        Call ScreenOff
        Call ScreenOff
        If udErr > 0 Or wbUD Is Nothing Then
            MsgBox "Error in " & Fname, vbOKOnly, "Error code: " & udErr
            Call ScreenOff
            Call GetOut
            If Len(strErr) > 0 Then Exit Sub
        End If
    Else
        Set wbUD = Workbooks("UD.xlsx")
        graphexist = 1
    End If

    If ExistSheetInWb(wbUD, "XPS") Then
        With wbUD.Sheets("XPS")
            iRow = .UsedRange.Rows.Count
            If iRow = 0 Then iRow = 1
            C2 = .Range(.Cells(1, 1), .Cells(1, 1).Offset(iRow - 1, 3)).Value
        End With
        
        If mid$(C2(1, 4), 1, 1) = "R" Then
            asf = "RSF"  ' Relative Sensitivity factors
        ElseIf mid$(C2(1, 4), 1, 1) = "A" Then
            asf = "ASF"  ' Absolute Sensitivity factors: no PI cross-section normalization
        ElseIf mid$(C2(1, 4), 1, 1) = "P" Then
            asf = "PSF"  ' Photo-ionization Sensitivity factors : ignore database, use WebCross data only
        Else
            asf = "ASF"
        End If
        
        If graphexist = 0 Then
            wbUD.Close False
        End If
        If ExistSheet(strSheetGraphName) Then
            Set sheetGraph = Worksheets(strSheetGraphName)
            sheetGraph.Activate
        End If
    Else
        If graphexist = 0 Then
            wbUD.Close False
        End If
        Call GetOut
        If Len(strErr) > 0 Then Exit Sub
    End If
    
    If iRow < 2 Then
        numXPSFactors = 0
        strErrX = "skip"
        Exit Sub
    End If
    
    C1 = C2
    ReDim C2(1 To iRow, 1 To 11)
    k = 0
    C3 = Split(ElemD, ",")
    
    For n = 0 To UBound(C3)
        Elem = C3(n)

        If Elem = "AL" Then
            Elem = "Na,K,Rb,Cs"
        ElseIf Elem = "EA" Then
            Elem = "Be,Mg,Ca,Sr,Ba,Ra"
        ElseIf Elem = "TM" Then
            Elem = "Sc,Ti,V,Cr,Mn,Fe,Co,Ni,Cu,Zn,Y,Zr,Nb,Mo,Tc,Ru,Rh,Pd,Ag,Cd,Lu,Hf,Ta,W,Re,Os,Ir,Pt,Au,Hg"
        ElseIf Elem = "3d" Then
            Elem = "Sc,Ti,V,Cr,Mn,Fe,Co,Ni,Cu,Zn"
        ElseIf Elem = "4d" Then
            Elem = "Y,Zr,Nb,Mo,Tc,Ru,Rh,Pd,Ag,Cd"
        ElseIf Elem = "5d" Then
            Elem = "Lu,Hf,Ta,W,Re,Os,Ir,Pt,Au,Hg"
        ElseIf Elem = "SM" Then
            Elem = "B,Si,Ge,As,Sb,Te"
        ElseIf Elem = "NM" Then
            Elem = "C,N,O,P,S,Se"
        ElseIf Elem = "BM" Then
            Elem = "Al,Ga,In,Sn,Tl,Pb,Bi"
        ElseIf Elem = "HA" Then
            Elem = "F,Cl,Br,I,At"
        ElseIf Elem = "NG" Then
            Elem = "Ne,Ar,Kr,Xe,Rn"
        ElseIf Elem = "RM" Then
            Elem = "La,Ce,Nd,Sm,Eu,Gd,Tb,Er,Tm,Yb,Th,U"
        ElseIf Elem = "LA" Then
            Elem = "La,Ce,Nd,Sm,Eu,Gd,Tb,Er,Tm,Yb"
        ElseIf Elem = "AC" Then
            Elem = "Th,U"
        Else
            k = 1
        End If
        
        If k = 0 Then
            ElemD = Replace(ElemD, C3(n), Elem)
        End If
        k = 0
    Next

    C3 = Split(ElemD, ",")
    
    k = 0
    For n = 0 To UBound(C3)
        Elem = C3(n)
        For p = 1 To Len(Elem)
            If IsNumeric(mid$(Elem, p, 1)) Then
                If IsNumeric(mid$(Elem, p, Len(Elem))) Then
                    rtoe = mid$(Elem, p, Len(Elem))
                Else
                    If StrComp(testMacro, "debug", 1) = 0 Then  ' debugAll code needs this
                        Call GetOut
                        strErrX = "skip"
                        Exit Sub
                    Else
                        TimeCheck = MsgBox(Elem + " : No such an element in database!", vbExclamation, "Input error")
                        Call ScreenOff
                        GoTo CheckElemAgain
                    End If
                End If
                Elem = mid$(Elem, 1, p - 1)
                Exit For
            Else
                rtoe = 1
            End If
        Next
        j = 1 + k
        For q = 1 To (iRow)
            If C1(q, 1) = Elem Then
                C2(j, 1) = C1(q, 1)   ' Elem
                C2(j, 2) = C1(q, 2)   ' orbit
                C2(j, 3) = C1(q, 3)   ' BE
                C2(j, 7) = C1(q, 6 - xpsoffset) ' RSF
                C2(j, 11) = rtoe                ' atomic ratio
                j = j + 1
            ElseIf LCase(Elem) = "all" And q > 1 Then
                C2(j, 1) = C1(q, 1)   ' Elem
                C2(j, 2) = C1(q, 2)   ' orbit
                C2(j, 3) = C1(q, 3)   ' BE
                C2(j, 7) = C1(q, 6 - xpsoffset) ' RSF
                C2(j, 11) = rtoe                ' atomic ratio
                j = j + 1
            End If
        Next
        
        If j = 1 + k Then
            If Elem = vbNullString Then
            Else
                If StrComp(testMacro, "debug", 1) = 0 Then  ' debugAll code needs this
                    Call GetOut
                    strErrX = "skip"
                    Exit Sub
                Else
                    TimeCheck = MsgBox(Elem + " : No such an element in database!", vbExclamation, "Input error")
                    Call ScreenOff
                    GoTo CheckElemAgain
                End If
            End If
        End If
        
        k = j - 1
    Next
    
    numXPSFactors = k
    If numXPSFactors = 0 Or strl(2) = "Ae" Then GoTo SkipXPSnumZero
    
    maxXPSFactor = 0
    ReDim C3(1 To numXPSFactors, 1 To 8)
    
    For n = 1 To numXPSFactors
        strTest = C2(n, 1) + Left$(C2(n, 2), 2)
        C3(n, 1) = strTest
        
        If Dir(direc + "webCross" + backSlash) = vbNullString Then
            q = 0
            GoTo SkipElem
        End If
        
        If strl(1) = "Pe" Then
            Fname = direc + "XAS" + backSlash + LCase(C2(n, 1)) + ".nff"
        Else
            Fname = direc + "webCross" + backSlash + LCase(strTest) + ".txt"
        End If
        
        If Dir(Fname) = vbNullString Then
            TimeCheck = MsgBox("File Not Found in " + Fname + "!", vbExclamation, "Database error")
            Call ScreenOff
            Call GetOut
            If Len(strErr) > 0 Then Exit Sub
        End If
        
        If Fname = False Then Exit Sub
        
        fileNum = FreeFile(0)
        Open Fname For Input As #fileNum
        iRow = 1
        q = 0
        
        Do
            Line Input #fileNum, Record
            C1 = Split(Record, vbTab)

            If strl(1) = "Pe" Then         ' XAS mode
                If C2(n, 3) < 10 Then    ' if PE < 10 eV, ignore it.
                ElseIf IsNumeric(C1(0)) = False Then
'                    Debug.Print C1(0), "non numeric"
                ElseIf CSng(C1(0)) >= C2(n, 3) And q = 0 Then
                    If iRow = 2 Then
                        C3(n, 2) = CSng(C1(0))      ' PE
                        C3(n, 3) = CSng(C1(2))      ' Atomic scattering factor f2 at PE
                    Else
                        C3(n, 2) = CSng(C1(0))      ' PE
                        C3(n, 3) = CSng(C1(2))      ' Atomic scattering factor f2 at PE
'                        C3(n, 2) = C2(n, 3)        ' PE at interpolation mode
'                        C3(n, 3) = C3(n, 8) + (C2(n, 3) - C3(n, 7)) * (CSng(C1(2)) - C3(n, 8)) / (CSng(C1(0)) - C3(n, 7)) 'linear interporation
                    End If
'                    C3(n, 6) = C1(4)      ' asymmetric parameter: beta
                    C3(n, 7) = CSng(C1(0))    ' check original
                    C3(n, 8) = CSng(C1(2))
                    q = 1
                ElseIf q = 0 Then
                    C3(n, 7) = CSng(C1(0))    ' store the value for interpolation
                    C3(n, 8) = CSng(C1(2))
                ElseIf q > 0 And q <= 1 Then    ' up to q value to inspect f2 is higher or not
                    If C3(n, 8) < CSng(C1(2)) Then  ' check edge is shift
                        C3(n, 2) = CSng(C1(0))      ' PE
                        C3(n, 3) = CSng(C1(2))      ' Atomic scattering factor f2 at PE
                    End If
                    q = q + 1
                End If
            Else
                If C1(0) >= pe And q = 0 And C1(0) <> 1486.6 Then
                    If iRow = 1 Then    ' under the excitation threshold
                        C3(n, 2) = C1(0)      ' PE
                        C3(n, 3) = 0      ' Cross section at PE
                    Else
                        C3(n, 2) = pe
                        C3(n, 3) = C3(n, 8) + (pe - C3(n, 7)) * (C1(1) - C3(n, 8)) / (C1(0) - C3(n, 7)) 'linear interporation
'                        C3(n, 2) = C1(0)      ' PE
'                        C3(n, 3) = C1(1)      ' Cross section at PE
                    End If
                    C3(n, 6) = C1(4)      ' asymmetric parameter: beta
                    C3(n, 7) = C1(0)    ' check original
                    C3(n, 8) = C1(1)
                    q = 1
                ElseIf C1(0) >= pe And q = 0 And C1(0) = 1486.6 Then
                    C3(n, 2) = C1(0)
                    C3(n, 3) = C1(1)
                    C3(n, 4) = C1(0)
                    C3(n, 5) = C1(1)
                    C3(n, 6) = C1(4)      ' asymmetric parameter: beta
                    q = 1
                ElseIf C1(0) = 1486.6 Then
                    C3(n, 4) = C1(0)
                    C3(n, 5) = C1(1)
                Else
                    C3(n, 7) = C1(0)    ' store the value for interpolation
                    C3(n, 8) = C1(1)
                End If
            End If
            
            iRow = iRow + 1
        Loop Until EOF(fileNum)
        
        Close #fileNum
        
SkipElem:
       
        If q = 0 Or StrComp(asf, "ASF", 1) = 0 Then
            C3(n, 2) = 0
            C3(n, 3) = 1        ' if no data in webcross, multiply this factor !
            C3(n, 4) = 0
            C3(n, 5) = 1
            C3(n, 6) = 1
        End If
    Next
    
    For n = 1 To numXPSFactors
        C2(n, 2) = C2(n, 1) + C2(n, 2)
        If C2(n, 7) = "NaN" Or C2(n, 7) = vbNullString Then
            If q = 0 Then
                C2(n, 7) = 0
            Else
                C2(n, 7) = C3(n, 3)
            End If
        ElseIf StrComp(asf, "PSF", 1) = 0 Or strl(1) = "Pe" Then
            C2(n, 7) = C3(n, 3)       ' if no RSF available, use cross section as a RSF.
        Else
            C2(n, 7) = C2(n, 7) * C3(n, 3) / C3(n, 5)
        End If
        
        C2(n, 10) = C3(n, 6)
    Next
    
    For n = 1 To numXPSFactors
        If C2(n, 7) >= maxXPSFactor Then maxXPSFactor = C2(n, 7) Else maxXPSFactor = maxXPSFactor
    Next
    
    If maxXPSFactor = 0 Then maxXPSFactor = 1   'if C2(n, 7) are all zero.
    
    If Abs(startEb - endEb) > fitLimit Then
        maxXPSFactor = maxXPSFactor * 2
    Else
        maxXPSFactor = maxXPSFactor * 1.2
    End If

    Set dataKeGraph = Range(Cells(20 + numData, 1), Cells(20 + numData, 1).Offset(numData - 1, 0))
    Call scalecheck ' to check chkMax, chkMin

    For n = 1 To numXPSFactors
        C2(n, 8) = dblMin + (C2(n, 11) * C2(n, 7) * ((dblMax - dblMin) / (maxXPSFactor)))   ' norm
        If C2(n, 7) = 0 Then
            C2(n, 8) = vbNullString
        End If
        C2(n, 9) = (C2(n, 11) * C2(n, 7) * ((chkMax) / (maxXPSFactor)))   ' aes_diff
    Next
    
    Range(Cells(51, para + 10), Cells((numXPSFactors + 50), para + 20)) = C2
            
    If StrComp(Cells(2, 1).Value, "PE", 1) = 0 Then
        If UBound(highpe) > 0 Then      ' higher order or ghost effects
            For n = 1 To UBound(highpe)
                Range(Cells(51 + numXPSFactors * (n), para + 10), Cells((50 + numXPSFactors * (n + 1)), para + 19)) = C2
                Cells(40 + n, para + 15).Value = "pe" & n
                Cells(40 + n, para + 16).Value = highpe(n)
            Next
            oriXPSFactors = numXPSFactors
            numXPSFactors = (UBound(highpe) + 1) * numXPSFactors
        End If
    End If
            
SkipXPSnumZero:
    
    If strl(1) = "Pe" Then Exit Sub

    aesoffset = 0
    
    Fname = direc + "UD.xlsx"
    strAES = "User Defined"

    ' v9.11: UD.xlsx is read through a workbook reference with its window
    ' hidden, never activated - opening and activating it showed its window
    ' (and reset ScreenUpdating) on Windows. When UD.xlsx was already open,
    ' the old code also left it as the active workbook.
    Set wbUD = Nothing
    If Not WorkbookOpen("UD.xlsx") Then
        graphexist = 0
        On Error Resume Next
        Set wbUD = Workbooks.Open(Fname, UpdateLinks:=0, ReadOnly:=True)
        udErr = Err.Number
        If Not wbUD Is Nothing Then wbUD.Windows(1).Visible = False
        On Error GoTo 0
        Call ScreenOff
        Call ScreenOff
        If udErr > 0 Or wbUD Is Nothing Then
            MsgBox "Error in " & Fname, vbOKOnly, "Error code: " & udErr
            Call ScreenOff
            Call GetOut
            If Len(strErr) > 0 Then Exit Sub
        End If
    Else
        Set wbUD = Workbooks("UD.xlsx")
        graphexist = 1
    End If

    If ExistSheetInWb(wbUD, "AES") Then
        With wbUD.Sheets("AES")
            iRow = .UsedRange.Rows.Count
            If iRow = 0 Then iRow = 1
            C2 = .Range(.Cells(1, 1), .Cells(1, 1).Offset(iRow - 1, 3 + aesoffset)).Value
        End With
        
        If graphexist = 0 Then
            wbUD.Close False
        End If
        
        If ExistSheet(strSheetGraphName) Then
            Set sheetGraph = Worksheets(strSheetGraphName)
            sheetGraph.Activate
        End If
    Else
        If graphexist = 0 Then
            wbUD.Close False
        End If
        Call GetOut
        If Len(strErr) > 0 Then Exit Sub
    End If
    
    If iRow < 2 Then
        numAESFactors = 0
        strErrX = "skip"
        Exit Sub
    End If
    
    C1 = C2
    ReDim C2(1 To iRow, 1 To 11)
    C3 = Split(ElemD, ",")
    k = 0
    
    For n = 0 To UBound(C3)
        Elem = C3(n)
        For p = 1 To Len(Elem)
            If IsNumeric(mid$(Elem, p, 1)) Then
                If IsNumeric(mid$(Elem, p, Len(Elem))) Then
                    rtoe = mid$(Elem, p, Len(Elem))
                Else
                    If StrComp(testMacro, "debug", 1) = 0 Then  ' debugAll code needs this
                        Call GetOut
                        strErrX = "skip"
                        Exit Sub
                    Else
                        TimeCheck = MsgBox(Elem + " : No such an element in database!", vbExclamation, "Input error")
                        Call ScreenOff
                        GoTo CheckElemAgain
                    End If
                End If
                Elem = mid$(Elem, 1, p - 1)
                Exit For
            Else
                rtoe = 1
            End If
        Next
        j = 1 + k
        For q = 1 To (iRow)
            If C1(q, 1) = Elem Then
                C2(j, 1) = C1(q, 1)       ' Element
                C2(j, 2) = C1(q, 2)       ' Transition
                If IsNumeric(C1(q, 3)) Then
                    C2(j, 4) = CSng(C1(q, 3))       ' KE
                Else
                    C2(j, 4) = vbNullString
                End If
                If IsNumeric(C1(q, 4 + aesoffset)) Then
                    C2(j, 7) = CSng(C1(q, 4 + aesoffset))       ' AES RSF
                Else
                    C2(j, 7) = 0
                End If
                C2(j, 11) = rtoe          ' atomic element ratio
                j = j + 1
            ElseIf LCase(Elem) = "all" And q > 1 Then
                C2(j, 1) = C1(q, 1)       ' Element
                C2(j, 2) = C1(q, 2)       ' Transition
                If IsNumeric(C1(q, 3)) Then
                    C2(j, 4) = CSng(C1(q, 3))       ' KE
                Else
                    C2(j, 4) = vbNullString
                End If
                If IsNumeric(C1(q, 4 + aesoffset)) Then
                    C2(j, 7) = CSng(C1(q, 4 + aesoffset))       ' AES RSF
                Else
                    C2(j, 7) = 0
                End If
                C2(j, 11) = rtoe          ' atomic element ratio
                j = j + 1
            End If
        Next
        k = j - 1
    Next
    
    numAESFactors = k
    maxAESFactor = 0
    
    If numAESFactors = 0 Then Exit Sub
    
    For n = 1 To k
        If C2(n, 7) = "NaN" Then C2(n, 7) = 0
        If C2(n, 7) >= maxAESFactor Then maxAESFactor = C2(n, 7) Else maxAESFactor = maxAESFactor
    Next
    
    If Abs(startEb - endEb) > fitLimit Then
        maxAESFactor = maxAESFactor * 4
    End If
    
    For n = 1 To numAESFactors
        C2(n, 8) = dblMin + (C2(n, 11) * C2(n, 7) * ((dblMax - dblMin) / (maxAESFactor)))
        C2(n, 2) = C2(n, 1) + C2(n, 2)
        C2(n, 9) = (C2(n, 11) * C2(n, 7) * ((chkMax - chkMin) / (maxAESFactor)))
    Next
    
    Range(Cells((numXPSFactors + 51), para + 10), Cells((numXPSFactors + numAESFactors + 50), para + 20)) = C2
End Sub

Sub PlotElem()
    Dim oriXPSFactors As Integer, rngElemBeX As Range, rngElemBeA As Range, numFinal As Integer, pts As Points, pt As Point
    
    oriXPSFactors = numXPSFactors / (UBound(highpe) + 1)
    sheetGraph.Activate
    
    If strAna = "FitComp" Then
        maxXPSFactor = Cells(43, para + 10).Value
        maxAESFactor = Cells(44, para + 10).Value
        numChemFactors = Cells(42, para + 12).Value
        numXPSFactors = Cells(43, para + 12).Value
        numAESFactors = Cells(44, para + 12).Value
        
        If numXPSFactors = 0 And numAESFactors = 0 Then Exit Sub
        
        With ActiveSheet.ChartObjects(1).Chart
            For n = .SeriesCollection.Count To 1 Step -1
                If .SeriesCollection(n).Name = "XPS peaks in BE" Or .SeriesCollection(n).Name = "AES peaks in BE" Or .SeriesCollection(n).Name = "Chem shft in BE" Then
                    .SeriesCollection(n).Delete
                End If
            Next n
        End With
        
        If ActiveSheet.ChartObjects.Count > 1 Then
            With ActiveSheet.ChartObjects(2).Chart
                For n = .SeriesCollection.Count To 1 Step -1
                    If .SeriesCollection(n).Name = "XPS peaks in KE" Or .SeriesCollection(n).Name = "AES peaks in KE" Or .SeriesCollection(n).Name = "Chem shft in KE" Then
                        .SeriesCollection(n).Delete
                    End If
                Next n
            End With
        End If
    Else
        Call descriptHidden2
    End If

    numFinal = numXPSFactors + numAESFactors + 50
    Set rngElemBeX = Range(Cells(51, para + 14), Cells((50 + numXPSFactors), para + 14))
    Set rngElemBeA = Range(Cells((numXPSFactors + 51), para + 14), Cells(numFinal, para + 14))
    
    If numXPSFactors + numAESFactors = 0 Then
        Exit Sub
    ElseIf numXPSFactors = 0 And numAESFactors > 0 Then
        Cells((51 + numXPSFactors), para + 15).FormulaR1C1 = "=RC[-2] - R3C2 - R4C2"        ' KE char from KE
        Cells((51 + numXPSFactors), para + 14).FormulaR1C1 = "=R2C2 - RC[-1]"      ' BE char from KE
        Cells((51 + numXPSFactors), para + 17).FormulaR1C1 = "=R9C3 * ((R41C" & (para + 10) & " + (RC[3] * RC[-1] * (R42C" & (para + 10) & " - R41C" & (para + 10) & ")/R44C" & (para + 10) & ")) - R9C2)"
        Cells((51 + numXPSFactors), para + 18).FormulaR1C1 = "= (RC[-2] * " & (chkMin) & "/R44C" & (para + 10) & ") * R9C3"     ' Sens automatic update
    ElseIf numXPSFactors > 0 And numAESFactors = 0 Then
        Cells(51, para + 15).FormulaR1C1 = "=R2C2 - R3C2 - R4C2 - RC[-3]"     ' KE char from BE
        Cells(51, para + 14).FormulaR1C1 = "=RC[-2]"      ' BE char from BE
        Cells(51, para + 17).FormulaR1C1 = "=R9C3 * ((R41C" & (para + 10) & " + (RC[3] * RC[-1] * (R42C" & (para + 10) & " - R41C" & (para + 10) & ")/R43C" & (para + 10) & ")) - R9C2)"
    Else
        Cells(51, para + 15).FormulaR1C1 = "=R2C2 - R3C2 - R4C2 - RC[-3]"     ' KE char from BE
        Cells((51 + numXPSFactors), para + 15).FormulaR1C1 = "=RC[-2] - R3C2 - R4C2"        ' KE char from KE
        Cells(51, para + 14).FormulaR1C1 = "=RC[-2]"      ' BE char from BE
        Cells((51 + numXPSFactors), para + 14).FormulaR1C1 = "=R2C2 - RC[-1]"      ' BE char from KE
        Cells(51, para + 17).FormulaR1C1 = "=R9C3 * ((R41C" & (para + 10) & " + (RC[3] * RC[-1] * (R42C" & (para + 10) & " - R41C" & (para + 10) & ")/R43C" & (para + 10) & ")) - R9C2)"
        Cells((51 + numXPSFactors), para + 17).FormulaR1C1 = "=R9C3 * ((R41C" & (para + 10) & " + (RC[3] * RC[-1] * (R42C" & (para + 10) & " - R41C" & (para + 10) & ")/R44C" & (para + 10) & ")) - R9C2)"
        Cells((51 + numXPSFactors), para + 18).FormulaR1C1 = "= (RC[-2] * " & (chkMin) & "/R44C" & (para + 10) & ") * R9C3"     ' Sens automatic update
    End If
    
    If (numAESFactors > 1) Then
        Range(Cells((51 + numXPSFactors), para + 15), Cells(numFinal, para + 15)).FillDown
        Range(Cells((51 + numXPSFactors), para + 14), Cells(numFinal, para + 14)).FillDown
        Range(Cells((51 + numXPSFactors), para + 17), Cells(numFinal, para + 17)).FillDown
        Range(Cells((51 + numXPSFactors), para + 18), Cells(numFinal, para + 18)).FillDown
    End If
    
    If (numXPSFactors > 1) Then
        Range(Cells(51, para + 15), Cells((50 + numXPSFactors), para + 15)).FillDown
        Range(Cells(51, para + 14), Cells((50 + numXPSFactors), para + 14)).FillDown
        Range(Cells(51, para + 17), Cells((50 + numXPSFactors), para + 17)).FillDown
    End If
    
    If StrComp(Cells(2, 1).Value, "PE", 1) = 0 Then
        If UBound(highpe) > 0 Then
            For n = 1 To UBound(highpe)
                For q = 0 To oriXPSFactors - 1
                    Cells(51 + q + oriXPSFactors * n, para + 11) = Cells(51 + q + oriXPSFactors * n, para + 11).Value & "_" & Cells(40 + n, para + 15).Value
                Next
                
                Cells(51 + oriXPSFactors * n, para + 14).FormulaR1C1 = "=R2C2 - R" & (40 + n) & "C" & (para + 16) & " + RC[-2]"     ' BE higher order from BE
                Cells(51 + oriXPSFactors * n, para + 15).FormulaR1C1 = "=R" & (40 + n) & "C" & (para + 16) & " - R3C2 - R4C2 - RC[-3]"     ' KE char higher order from BE
                Cells(51 + oriXPSFactors * n, para + 17).FormulaR1C1 = "=R9C3 * (R41C" & (para + 10) & " + (RC[3] * RC[-1] * (R42C" & (para + 10) & " - R41C" & (para + 10) & ")/(R43C" & (para + 10) & " * " & (n + 1) & ")))"
                
                If (oriXPSFactors > 1) Then
                    Range(Cells(51 + oriXPSFactors * n, para + 14), Cells((50 + oriXPSFactors * (n + 1)), para + 14)).FillDown
                    Range(Cells(51 + oriXPSFactors * n, para + 15), Cells((50 + oriXPSFactors * (n + 1)), para + 15)).FillDown
                    Range(Cells(51 + oriXPSFactors * n, para + 17), Cells((50 + oriXPSFactors * (n + 1)), para + 17)).FillDown
                End If
            Next
        End If
    End If
    
    ActiveSheet.ChartObjects(1).Activate
    
    If StrComp(strl(3), "De", 1) = 0 Then
        If StrComp(strl(1), "Pe", 1) = 0 Then
            j = 1
        Else
            j = 1
            GoTo AESmode1
        End If
    Else
        j = 0
    End If
    
    If numXPSFactors > 0 Then
        ActiveChart.SeriesCollection.NewSeries
        With ActiveChart.SeriesCollection(ActiveChart.SeriesCollection.Count)   '(2)
            .ChartType = xlXYScatter
            .XValues = rngElemBeX
            .Values = rngElemBeX.Offset(0, 3)
            .MarkerStyle = 2
            .MarkerSize = 10 / Sqr(windowSize)
            .HasDataLabels = True
            .Name = "XPS peaks in BE"
        n = 0
        Set pts = .Points
        For Each pt In pts
            n = n + 1
            With pt.DataLabel
                .Text = rngElemBeX.Offset(0, -3).Cells(n).Value
                .Position = xlLabelPositionAbove
                .Font.Size = 12 / Sqr(windowSize)
            End With
        Next
        
        End With
    End If
    
    If numAESFactors > 0 Then
AESmode1:
        
        ActiveChart.SeriesCollection.NewSeries
        With ActiveChart.SeriesCollection(ActiveChart.SeriesCollection.Count)   '(j * (-1) + 3)
            .ChartType = xlXYScatter
            .XValues = rngElemBeA.Offset(0, j)
            .Values = rngElemBeA.Offset(0, 3)
            .MarkerStyle = 9
            .MarkerSize = 10 / Sqr(windowSize)
            .HasDataLabels = True
            .Name = "AES peaks in BE"
        n = 0
        Set pts = .Points
        For Each pt In pts
            n = n + 1
            With pt.DataLabel
                .Text = rngElemBeA.Offset(0, -3).Cells(n).Value
                .Position = xlLabelPositionAbove
                .Font.Size = 12 / Sqr(windowSize)
            End With
        Next
        
        End With
    End If
    
    If ActiveChart.HasLegend = True Then
        With ActiveSheet.ChartObjects(1).Chart
            For n = .SeriesCollection.Count To 1 Step -1
                If .SeriesCollection(n).Name = "XPS peaks in BE" Or .SeriesCollection(n).Name = "AES peaks in BE" Then
                    .Legend.LegendEntries(n).Delete
                End If
            Next n
        End With
    End If
    
    If StrComp(strl(1), "Be", 1) = 0 Or StrComp(strl(1), "Po", 1) = 0 Then Exit Sub
    
    If ActiveSheet.ChartObjects.Count = 1 Then Exit Sub
    
    ActiveSheet.ChartObjects(2).Activate
    
    If StrComp(strl(3), "De", 1) = 0 And StrComp(strl(1), "Ke", 1) = 0 Then GoTo AESmode2
    
    If numXPSFactors > 0 Then
        ActiveChart.SeriesCollection.NewSeries
        With ActiveChart.SeriesCollection(ActiveChart.SeriesCollection.Count)   '(2)
            .ChartType = xlXYScatter
            If StrComp(strl(1), "Pe", 1) = 0 Then
                .XValues = rngElemBeX
                .Values = rngElemBeX.Offset(0, 3 + j)
            Else
                .XValues = rngElemBeX.Offset(0, 1)
                .Values = rngElemBeX.Offset(0, 3)
            End If
            .MarkerStyle = 2
            .MarkerSize = 10 / Sqr(windowSize)
            .HasDataLabels = True
            .Name = "XPS peaks in KE"
        n = 0
        Set pts = .Points
        For Each pt In pts
            n = n + 1
            With pt.DataLabel
                .Text = rngElemBeX.Offset(0, -3).Cells(n).Value
                .Position = xlLabelPositionAbove
                .Font.Size = 12 / Sqr(windowSize)
            End With
        Next
    
        End With
    End If
    
    If numAESFactors > 0 Then
AESmode2:

        ActiveChart.SeriesCollection.NewSeries
        With ActiveChart.SeriesCollection(ActiveChart.SeriesCollection.Count)   '(j * (-1) + 3)
            .ChartType = xlXYScatter
            .XValues = rngElemBeA.Offset(0, 1)
            .Values = rngElemBeA.Offset(0, 3 + j)
            .MarkerStyle = 9
            .MarkerSize = 10 / Sqr(windowSize)
            .HasDataLabels = True
            .Name = "AES peaks in KE"
        n = 0
        Set pts = .Points
        For Each pt In pts
            n = n + 1
            With pt.DataLabel
                .Text = rngElemBeA.Offset(0, -3).Cells(n).Value
                .Position = xlLabelPositionAbove
                .Font.Size = 12 / Sqr(windowSize)
            End With
        Next
    
        End With
    End If
    
    If ActiveChart.HasLegend = True Then
        With ActiveSheet.ChartObjects(2).Chart
            For n = .SeriesCollection.Count To 1 Step -1
                If .SeriesCollection(n).Name = "XPS peaks in KE" Or .SeriesCollection(n).Name = "AES peaks in KE" Then
                    .Legend.LegendEntries(n).Delete
                End If
            Next n
        End With
    End If
End Sub

Sub PlotChem()
    Dim Fname As Variant, Record As Variant, C1 As Variant, C2 As Variant, C3 As Variant, rngElemBeC As Range, pts As Points, pt As Point, strTest As String
    
    If Dir(direc + "Chem" + backSlash) = vbNullString Then
        Set sheetGraph = Worksheets("Graph_" + strSheetDataName)
        sheetGraph.Activate
        If LCase(Cells(10, 1).Value) = "pe" Then
            Cells(10, 3).Value = "De"   'strl(3)
        Else
            Cells(10, 3).Value = "In"   'strl(3)
        End If
        
        Call GetOut
        End
    End If
    
    If strAna = "FitComp" Then
        numChemFactors = Cells(42, para + 12).Value
        
        If numChemFactors > 0 Then
            GoTo SkipChemLoad
        Else
            sheetGraph.Activate
            Exit Sub
        End If
    End If
    
    Set sheetGraph = Worksheets("Graph_" + strSheetDataName)
    sheetGraph.Activate
    numChemFactors = 0
    
    If StrComp(strAna, "chem", 1) = 0 Then
        If LCase(Cells(10, 1).Value) = "pe" Then
            Cells(10, 3).Value = "De"   'strl(3)
        Else
            Cells(10, 3).Value = "In"   'strl(3)
        End If
    Else
        Cells(42, para + 12).Value = 0
        Exit Sub
    End If
    
    C3 = Split(ElemD, ",")
    If UBound(C3) < 0 Then Exit Sub
    ReDim C2(1 To 101, 1 To 6)
    iRow = 1
    
    For n = 0 To UBound(C3)
        strTest = C3(n)
        q = 0
        Fname = direc + "Chem" + backSlash + strTest + "_ch"
        
        If Dir(Fname) = vbNullString Then
            TimeCheck = MsgBox("File Not Found in " + Fname + "!", vbExclamation, "Database error")
            Call ScreenOff
            Call GetOut
            If Len(strErr) > 0 Then Exit Sub
        End If
        
        If Fname = False Then Exit Sub
        
        fileNum = FreeFile(0)
        Open Fname For Input As fileNum

        Do
            Line Input #fileNum, Record
            C1 = Split(Record, vbTab)
            If q > 0 Then
                For iCol = 1 To 4
                    C2(iRow, iCol) = C1(iCol - 1)
                Next iCol
                iRow = iRow + 1
            End If
            q = 1
        Loop Until EOF(fileNum)
        
        Close #fileNum
        iRow = iRow - 1
    Next
    
    numChemFactors = iRow
    
    Cells(42, para + 12).Value = numChemFactors
    numXPSFactors = Cells(43, para + 12).Value
    
    If numChemFactors = 0 Then
        TimeCheck = MsgBox("No data in " + Fname + "!", vbExclamation, "Database error")
        Call ScreenOff
        Call GetOut
        If Len(strErr) > 0 Then Exit Sub
    End If
    
    Range(Cells(51, para + 24), Cells((numChemFactors + 50), para + 29)) = C2
    
    Cells(51, para + 28).FormulaR1C1 = "=R2C2 - R3C2 - R4C2 - RC[-2]"     ' KE char from BE
    
    iRow = 0
    iCol = 0
    p = 1
    
    ' v9.07: the two name columns compared below are fixed during these loops
    ' (only column para+29 is written), so read each once into an array;
    ' vPkPC(q, 1) is row 50+q of column para+11 and vChPC(k, 1) is row 50+k of
    ' column para+24 (one extra row keeps k = numChemFactors+1 in range).
    Dim vPkPC As Variant, vChPC As Variant
    vPkPC = Range(Cells(51, para + 11), Cells(52 + numXPSFactors, para + 11)).Value
    vChPC = Range(Cells(51, para + 24), Cells(52 + numChemFactors, para + 24)).Value
    For q = 1 To numXPSFactors
        For k = 1 To numChemFactors + 1
            If vPkPC(q, 1) = vChPC(k, 1) And iCol = 0 Then
                iRow = k
                iCol = iCol + 1
            ElseIf vPkPC(q, 1) = vChPC(k, 1) Then
                iCol = iCol + 1
            ElseIf iCol = 0 Then
                p = k
            Else
                For j = 0 To iCol - 1
                    Cells(50 + iRow + j, para + 29).FormulaR1C1 = "=R" & (50 + q) & "C" & (para + 17) & " - (" & j & " * (R" & (50 + q) & "C" & (para + 17) & " - R9C3 * (R41C" & (para + 10) & " - R9C2)) / " & (iCol) & ")"
                Next
                iCol = 0
                p = k
                Exit For
            End If
        Next k
    Next q
    
    If numChemFactors > 1 Then
        Range(Cells(51, para + 28), Cells((50 + numChemFactors), para + 28)).FillDown
    End If

    Cells(50, para + 24).Value = "Chem"
    Cells(50, para + 25).Value = "Mater"
    Cells(50, para + 26).Value = "Shifts"
    Cells(50, para + 27).Value = "Errors"
    Cells(50, para + 28).Value = "KEshts"
    Cells(50, para + 29).Value = "R.Int"
    
SkipChemLoad:

    Set rngElemBeC = Range(Cells(51, para + 22), Cells((50 + numChemFactors), para + 22))
    
    ActiveSheet.ChartObjects(1).Activate
    For n = 1 To ActiveChart.SeriesCollection.Count
        If StrComp(ActiveChart.SeriesCollection(n).Name, "Chem shft in BE", 1) = 0 Then
            ActiveChart.SeriesCollection(n).Delete
            Exit For
        End If
    Next
    
    ActiveChart.SeriesCollection.NewSeries
    With ActiveChart.SeriesCollection(ActiveChart.SeriesCollection.Count)
        .ChartType = xlXYScatter
        .XValues = rngElemBeC
        .Values = rngElemBeC.Offset(0, 3)
        .MarkerStyle = xlMarkerStylePlus
        .MarkerSize = 3 / Sqr(windowSize)
        .HasDataLabels = True
        .ErrorBar Direction:=xlX, Include:=xlBoth, Type:=xlCustom, Amount:=rngElemBeC.Offset(0, 1), MinusValues:=rngElemBeC.Offset(0, 1)
        .Name = "Chem shft in BE"
        n = 0
        Set pts = .Points
        For Each pt In pts
            n = n + 1
            With pt.DataLabel
                .Text = rngElemBeC.Offset(0, -1).Cells(n).Value
                .Position = xlLabelPositionAbove
                .Font.Size = 8 / Sqr(windowSize)
            End With
        Next
    End With
    
    If ActiveChart.HasLegend = True Then
        With ActiveSheet.ChartObjects(1).Chart
            n = .Legend.LegendEntries.Count
            .Legend.LegendEntries(n).Delete
        End With
    End If
    
    If StrComp(strl(1), "Pe", 1) = 0 Or StrComp(strl(1), "Be", 1) = 0 Or StrComp(strl(1), "Po", 1) = 0 Or ActiveSheet.ChartObjects.Count = 1 Then

    ElseIf ActiveSheet.ChartObjects.Count = 2 Then
        ActiveSheet.ChartObjects(2).Activate
        For n = 1 To ActiveChart.SeriesCollection.Count
            If StrComp(ActiveChart.SeriesCollection(n).Name, "Chem shft in BE", 1) = 0 Then
                ActiveChart.SeriesCollection(n).Delete
                Exit For
            End If
        Next
        ActiveChart.SeriesCollection.NewSeries
        With ActiveChart.SeriesCollection(ActiveChart.SeriesCollection.Count)
            .ChartType = xlXYScatter
            .XValues = rngElemBeC.Offset(0, 2)
            .Values = rngElemBeC.Offset(0, 3)
            .MarkerStyle = xlMarkerStylePlus
            .MarkerSize = 3 / Sqr(windowSize)
            .HasDataLabels = True
            .ErrorBar Direction:=xlX, Include:=xlBoth, Type:=xlCustom, Amount:=rngElemBeC.Offset(0, 1), MinusValues:=rngElemBeC.Offset(0, 1)
            .Name = "Chem shft in KE"
        n = 0
        Set pts = .Points
        For Each pt In pts
            n = n + 1
            With pt.DataLabel
                .Text = rngElemBeC.Offset(0, -1).Cells(n).Value
                .Position = xlLabelPositionAbove
                .Font.Size = 8 / Sqr(windowSize)
            End With
        Next
        End With
        
        If ActiveChart.HasLegend = True Then
            With ActiveSheet.ChartObjects(2).Chart
                n = .Legend.LegendEntries.Count
                .Legend.LegendEntries(n).Delete
            End With
        End If
    End If
    
    If strAna = "FitComp" Then Exit Sub
    Call GetOut
End Sub

Sub GetCompare()
    Dim OpenFileName As Variant, fcmp As Variant, sBG As Variant, ncmp As Integer, rng As Range
    
    If StrComp(TimeCheck, "yes", 1) = 0 Then TimeCheck = vbNullString
    Worksheets(strSheetGraphName).Activate
    
    If StrComp(Cells(2, 1).Value, "PE shifts", 1) = 0 Then
        If StrComp(Cells(10, 2).Value, "+shift", 1) = 0 Then
            Results = ",Pe,Sh,Ab,,1," 'for grating / PD scan
        Else
            Results = ",Pe,Ab,De,,1," 'for XAS mode
        End If
    ElseIf StrComp(Cells(2, 1).Value, "PE", 1) = 0 Then
        If StrComp(Cells(10, 1).Value, "Be", 1) = 0 Then
            Results = ",Be,Sh," 'for XPS mode
        Else
            Results = ",Ke,Be," 'for XPS mode
        End If
        Results = Results & "In,,2,"
    ElseIf StrComp(Cells(2, 1).Value, "KE shifts", 1) = 0 Then
        If StrComp(Cells(1, 1).Value, "AES elec.", 1) = 0 Then
            Results = ",Ke,Ae,De,,3," ' for AES mode
        End If
    ElseIf StrComp(Cells(2, 1).Value, "Shifts", 1) = 0 Then
        Results = ",Po,Sh,Ab,,4," 'for DC mode
    ElseIf StrComp(Cells(2, 1).Value, "x offset", 1) = 0 Then
        Results = ",Po,Pn,Pp,,5," 'for RGA
    Else
        Call GetOut
        If Len(strErr) > 0 Then Call RestoreAppState: Exit Sub
    End If
    
    If Cells(51, para + 9).Value = vbNullString Then
        Results = Results & "2"   ' XPS and AES modes without any factors plots only data.
    ElseIf Cells(42, para + 12).Value > 0 Then
        Results = Results & "5"   ' XPS mode with chemical shifts plots Data, XPS, AES, and Chem factors.
    ElseIf StrComp(Cells(2, 1).Value, "KE shifts", 1) = 0 Then
        Results = Results & "3"   ' AES mode plots Data and AES factors.
    Else
        Results = Results & "4" ' XPS mode without chemical shifts plots Data, XPS, and AES factors.
    End If
            
    If backSlash = "/" Then
        OpenFileName = Select_File_Or_Files_Mac("xlsx")
        Call ScreenOff
    Else
        If mid$(ActiveWorkbook.Path, 1, 1) <> "\" Then
                ChDrive mid$(ActiveWorkbook.Path, 1, 1)
                ChDir ActiveWorkbook.Path
        End If
        OpenFileName = Application.GetOpenFilename(FileFilter:="Excel Files (*.xlsx), *.xlsx", Title:="Please select a file", MultiSelect:=True)
        Call ScreenOff
    End If
    ' GetOpenFilename with MultiSelect:=True can return a bare String instead of
    ' a 1-element array when exactly one file is picked; normalize so IsArray
    ' below doesn't silently treat a valid single-file selection as none.
    If TypeName(OpenFileName) = "String" Then OpenFileName = Array(OpenFileName)

    If IsArray(OpenFileName) Then
        If UBound(OpenFileName) + cmp > CInt(para / 3) Then
            TimeCheck = MsgBox("Stop a comparison because you select too many files: " & (UBound(OpenFileName) + ncomp - (ncomp - cmp)) & " over the total limit: " & CInt(para / 3), vbExclamation)
            Call ScreenOff
            Cells(1, 4 + (cmp * 3)).Value = vbNullString
            Call GetOut
            If Len(strErr) > 0 Then Call RestoreAppState: Exit Sub
        ElseIf UBound(OpenFileName) > 1 And backSlash = "\" Then
'            ' http://www.cpearson.com/excel/SortingArrays.aspx
'            ' put the array values on the worksheet
'            Cells(50, para + 25).Value = "List comps"
'            Set rng = ActiveSheet.Cells(51, para + 25).Resize(UBound(OpenFileName) - LBound(OpenFileName) + 1, 1)
'            rng = Application.Transpose(OpenFileName)
'
'            ' sort the range
'            rng.Sort key1:=rng, order1:=xlAscending, MatchCase:=False
'
'            ' load the worksheet values back into the array
'            For q = 1 To rng.Rows.Count
'                OpenFileName(q) = rng(q, 1)
'            Next q
'
'            Range(Cells(50, para + 25), Cells(50 + UBound(OpenFileName), para + 26)).ClearContents
        End If
        
        Application.Calculation = xlCalculationManual
        Call EachComp(OpenFileName, strAna, fcmp, sBG, cmp, ncmp, ncomp)
        Application.Calculation = xlCalculationAutomatic

        Workbooks(wb).Sheets(strSheetGraphName).Activate
        If ncmp > 0 Then Call offsetmultiple
        
        If cmp + 1 > ncomp Then ' if comp command is in the new column.
            ncmp = ncomp + (ncmp - cmp)
        ElseIf cmp + 1 <= ncomp Then    ' if comp command is within the existed data
            If ncomp - (cmp + 1) + 1 < ncmp - cmp Then  ' if selected comp data is over the previous ncomp
                ncmp = ncomp + ((ncmp - cmp) - (ncomp - (cmp + 1) + 1))
            End If
        End If
        
        If ncomp > ncmp Then
            Cells(45, para + 10).Value = ncomp ' total number of data compared but less than cmp, ncomp is original
        Else
            Cells(45, para + 10).Value = ncmp ' total number of data compared over cmp, actual compared data
        End If
    Else
        TimeCheck = "stop"
        Cells(1, 4 + (cmp * 3)).Value = vbNullString
        Call GetOut
        If Len(strErr) > 0 Then Call RestoreAppState: Exit Sub
    End If
    
    Cells(1, 4 + (cmp * 3)).Value = vbNullString
    
    If ExistSheet("samples") Then
        Results = "n" & ncmp & "c" & cmp
        Call CombineLegend
    End If
    
    Call GetOut
End Sub

Sub RestoreAppState()
' Restores Excel to its normal interactive state (ScreenUpdating/EnableEvents/
' Calculation). Centralizes what GetOut used to do only at the very end of the
' happy path - it's now also called from every early "Exit Sub" throughout the
' CLAM2 pipeline, so an error or a cancelled file dialog can no longer leave
' Excel stuck with ScreenUpdating off or Calculation left Manual. Safe/cheap to
' call from anywhere (idempotent - a no-op if state is already normal), and
' skips the ScreenUpdating/EnableEvents restore in "debug" mode to preserve the
' original behavior of leaving screen updates live while stepping through code.
' Also skips it while screenLockCount > 0 - debugAll's batch loop sets that so
' every file's own GetOut/RestoreAppState (which clears testMacro to vbNullString
' right before calling here, see GetOut) can no longer force ScreenUpdating back
' on between files; only debugAll's own final restore after the whole batch
' finishes is allowed to actually turn it back on.
    If mid$(testMacro, 1, 5) <> "debug" And screenLockCount <= 0 Then
        screenHold = False
        Application.ScreenUpdating = True
        Application.EnableEvents = True
    End If
    Application.Calculation = xlCalculationAutomatic
End Sub

Sub ScreenOff()
' v9.11: keeps the screen frozen while a run is in progress. Windows Excel
' turns ScreenUpdating back on by itself after a SaveAs, a dialog (InputBox,
' MsgBox, file picker), Workbooks.Open/Add/Activate and a Solver solve, and
' nothing switched it off again in the runs that set testMacro = "debug"
' (nested CLAM2 runs and every batch file), because every re-assert was
' skipped in "debug" mode (kept for stepping through the code). ScreenOff is
' called after each of those operations and acts whenever a run holds the
' screen (screenHold, set at the top of CLAM2) or a batch lock is taken,
' debug or not. RestoreAppState clears screenHold when it really restores the
' screen, so a ScreenOff after that (a closing message) changes nothing. Only
' ScreenUpdating is touched: Excel restores it by itself when the macro ends,
' so a stray call can never leave the screen frozen. Set the constant
' keepScreenLive = True to watch the sheets while stepping through the code.
    If keepScreenLive Then Exit Sub
    If screenHold Or screenLockCount > 0 Then
        If Application.ScreenUpdating Then Application.ScreenUpdating = False
    End If
End Sub

Sub AddEmbeddedChart(ByVal sheetName As String, Optional ByVal emptyChart As Boolean = False)
' v9.11: replaces "Charts.Add ... ActiveChart.Location Where:=xlLocationAsObject,
' Name:=sheetName". Charts.Add first builds the chart on a new full-window
' chart sheet and activates it, and Windows Excel paints that chart sheet even
' with ScreenUpdating off, so every chart flashed across the whole window
' before .Location moved it onto its worksheet. Shapes.AddChart makes the same
' chart (from the active sheet's selection, as Charts.Add does) directly as an
' embedded chart, so no chart sheet ever appears. On return the target sheet
' is active and the new chart is ActiveChart, exactly as after .Location, so
' the lines that follow (ChartType, SetSourceData, series, ChartObjects(n)
' sizing) work unchanged.
' emptyChart = True replaces "ActiveWorkbook.Charts.Add Before:=..." (FitInitial),
' which was used because it starts with no series: ChartObjects.Add makes an
' empty embedded chart on the target sheet (FitInitial sizes it afterwards).
    Dim src As Object, tgt As Worksheet, shp As Shape
    Call ScreenOff
    Set src = ActiveSheet
    Set tgt = Worksheets(sheetName)
    If emptyChart Then
        tgt.ChartObjects.Add Left:=0, Top:=0, Width:=360, Height:=216
        tgt.Activate
        tgt.ChartObjects(tgt.ChartObjects.Count).Activate
        Call ScreenOff
        Exit Sub
    End If
    Set shp = src.Shapes.AddChart
    If Not tgt Is src Then
        shp.Chart.Location Where:=xlLocationAsObject, Name:=sheetName  ' embedded to embedded: no chart sheet
        tgt.Activate
    End If
    tgt.ChartObjects(tgt.ChartObjects.Count).Activate
    Call ScreenOff
End Sub

Sub ReleaseBatchLock()
' v9.07: debugAll's early "Exit Sub"s from INSIDE its per-file loop (a file
' flagged "skip", a cancelled prompt, ...) used to call RestoreAppState while
' the screenLockCount increment taken at the top of debugAll was still held -
' so RestoreAppState skipped the ScreenUpdating/EnableEvents restore and the
' lock was never released, leaving events disabled for the rest of the Excel
' session. Release the batch lock first, then restore exactly as debugAll's
' normal end-of-batch path does.
    If screenLockCount > 0 Then screenLockCount = screenLockCount - 1
    Call RestoreAppState
    If screenLockCount <= 0 Then
        screenHold = False
        Application.ScreenUpdating = True
        Application.EnableEvents = True
    End If
End Sub

Sub GetOut()
    If Cells(8, 101).Value = 0 Then
        If ExistSheet(strSheetFitName) And strAna = "FitRatioAnalysis" Then
            Worksheets(strSheetFitName).Activate
        ElseIf ExistSheet(strSheetGraphName) Then
            Worksheets(strSheetGraphName).Activate
        End If
    End If

    Cells(1, 1).Select
    Call RestoreAppState

    If StrComp("Fit", mid$(ActiveSheet.Name, 1, 3)) = 0 And IsNumeric(TimeCheck) = False Then
        If IsEmpty(Cells(18, 101).Value) Then Cells(18, 101).FormulaR1C1 = "=Average(R21C2:R" & (20 + numData) & "C2)"
        If IsNumeric(Cells(18, 101).Value) Then
            If Abs(Cells(18, 101).Value) < 0.000001 Then
                MsgBox "Fitting does not work properly, because avaraged In data is less than 1E-6!"
                Call ScreenOff
            ElseIf Abs(Cells(18, 101).Value) > 1E+29 Then
                MsgBox "Fitting does not work properly, because avaraged In data is more than 1E+29!"
                Call ScreenOff
            End If
        End If
    End If
    
    Application.DisplayAlerts = False
    If Len(ActiveWorkbook.Path) < 2 Then
        Application.Dialogs(xlDialogSaveAs).Show
        Call ScreenOff
    Else
        On Error GoTo Error1
        If Application.OperatingSystem Like "*Mac*" Then grantFileAccess (Array(ActiveWorkbook.Path + backSlash + wb))
        ActiveWorkbook.SaveAs Filename:=wbpath + backSlash + wb, FileFormat:=xlOpenXMLWorkbook
        Call ScreenOff
    End If
    Application.DisplayAlerts = True
    If strErr = vbNullString Then
        strErr = "normal"
    ElseIf StrComp(mid$(strErr, 1, 3), "err", 1) = 0 And mid$(testMacro, 1, 5) <> "debug" Then
        MsgBox ("Error code: " & mid$(strErr, 4, Len(strErr) - 3))
        Call ScreenOff
    End If
    testMacro = vbNullString
    Call RestoreAppState: Exit Sub
Error1:

    MsgBox Error(Err)
    Call ScreenOff
    wb = mid$(ActiveWorkbook.Name, 1, InStr(ActiveWorkbook.Name, ".") - 1) + "_bk.xlsx"
    If Application.OperatingSystem Like "*Mac*" Then grantFileAccess (Array(ActiveWorkbook.Path + backSlash + wb))
    ActiveWorkbook.SaveAs Filename:=wbpath + backSlash + wb, FileFormat:=xlOpenXMLWorkbook
    Call ScreenOff
    Err.Clear
    If strErr = vbNullString Then
        strErr = "normal"
    ElseIf StrComp(mid$(strErr, 1, 3), "err", 1) = 0 And mid$(testMacro, 1, 5) <> "debug" Then
        MsgBox ("Error code: " & mid$(strErr, 4, Len(strErr) - 3))
        Call ScreenOff
    End If
    testMacro = vbNullString
    Resume Next
End Sub

Sub GetAutoScale()
    Dim numDataT As Integer, npts As Integer, pstart As Integer, pend As Integer, jc As Integer, dt As Integer, dc As Integer, rng As Range, rg As Range
    Dim iniRow1 As Single, iniRow2 As Single, endRow1 As Single, endRow2 As Single, strAuto As String, maxv As Double, calv As Single, rngx As Range, strArr() As String, strArre() As String
    Dim offset0 As Single, multiple0 As Single, waterfall As Single
    
    strAuto = LCase(Cells(1, 1).Value)
    ' "autop" to run the previous auto command
    If StrComp(strAuto, "autop", 1) = 0 And IsEmpty(Cells(40, para + 11).Value) = False Then strAuto = Cells(40, para + 11).Value

    'Use IntegrationTrapezoid(rng, dataData) to calibrate the offset and multiple factors
    ' k->npts to be number of points to be integrated from both ends
    npts = 0
    offset0 = 0
    multiple0 = 1
    
    For dt = 0 To ncomp
        Set rngx = Range(Cells(11, (1 + (dt * 3))), Cells(11, (1 + (dt * 3))).End(xlDown))
        numDataT = Application.CountA(rngx)
        
        If StrComp(mid$(strAuto, 1, 4), "auto", 1) = 0 Then
            'Debug.Print mid$(strAuto, 5, 1), mid$(strAuto, Len(strAuto), 1)
            If StrComp(mid$(strAuto, 5, 1), "(", 1) = 0 And StrComp(mid$(strAuto, Len(strAuto), 1), ")", 1) = 0 Then
                ' Point range specified in "auto(1,10)" point 1 to 10 from start and end to be calibrated
                'Debug.Print mid$(strAuto, 6, InStr(6, strAuto, ",", 1) - 6), mid$(strAuto, InStr(6, strAuto, ",", 1) + 1, Len(strAuto) - InStr(6, strAuto, ",", 1) - 1)
                If IsNumeric(mid$(strAuto, 6, InStr(6, strAuto, ",", 1) - 6)) And IsNumeric(mid$(strAuto, InStr(6, strAuto, ",", 1) + 1, Len(strAuto) - InStr(6, strAuto, ",", 1) - 1)) Then
                    pstart = Application.Floor(mid$(strAuto, 6, InStr(6, strAuto, ",", 1) - 6), 1)
                    pend = Application.Ceiling(mid$(strAuto, InStr(6, strAuto, ",", 1) + 1, Len(strAuto) - InStr(6, strAuto, ",", 1) - 1), 1)
                    'Debug.Print pstart, pend
                    
                    If pstart >= 1 And pend > pstart Then
                    
                    Else
                        pstart = 1
                        pend = 10
                    End If
                Else
                    pstart = 1
                    pend = 10
                End If
                
                Set rng = Range(Cells(11 + numDataT - pend, (3 + (dt * 3))), Cells(11 + numDataT - pstart, (3 + (dt * 3))))
                Set dataData = Range(Cells(10 + pstart, (3 + (dt * 3))), Cells(10 + pend, (3 + (dt * 3))))
                
                If Application.WorksheetFunction.Average(dataData) > Application.WorksheetFunction.Average(rng) Then  ' PES mode
                    Cells(9, 3 * dt + 2).Value = Application.WorksheetFunction.Average(rng) - offset0
                    Cells(9, 3 * dt + 3).Value = multiple0 / Abs(Application.WorksheetFunction.Average(dataData) - Cells(9, 3 * dt + 2).Value)
                ElseIf StrComp(mid$(LCase(Cells(10, 3 * dt + 1).Value), 1, 2), "po", 1) = 0 Then
                    Cells(9, 3 * dt + 2).Value = Application.WorksheetFunction.Average(dataData) - offset0
                    Cells(9, 3 * dt + 3).Value = multiple0 / Abs(Application.WorksheetFunction.Average(rng) - Cells(9, 3 * dt + 2).Value)
                Else ' XAS mode
                    Cells(9, 3 * dt + 2).Value = Application.WorksheetFunction.Average(dataData.Offset(0, -1)) - offset0
                    Cells(9, 3 * dt + 3).Value = multiple0 / Abs(Application.WorksheetFunction.Average(rng.Offset(0, -1)) - Cells(9, 3 * dt + 2).Value)
                End If
            ElseIf StrComp(mid$(strAuto, 5, 1), "[", 1) = 0 And StrComp(mid$(strAuto, Len(strAuto), 1), "]", 1) = 0 And InStr(6, strAuto, ":", 1) > 0 And InStr(6, strAuto, ",", 1) > 0 Then
                ' Check # of ":" and "," between [ and ].
                strArr() = Split(strAuto, ",")
'                Debug.Print UBound(strArr())
                If UBound(strArr()) <> 1 Then End
                For k = 0 To UBound(strArr())
                    strArre() = Split(strArr(k), ":")
'                    Debug.Print UBound(strArre())
                    If UBound(strArre()) <> 1 Then End
                Next
                        
                stepEk = Abs(Cells(7, 3 * dt + 2).Value)
                
                If stepEk <= 0 Then
                    stepEk = Abs(Cells(12, 3 * dt + 1).Value - Cells(11, 3 * dt + 1).Value)
                End If
                
'                Debug.Print stepEk
                ' BE range specified in "auto[273:274,291.5:294]" to calibrate offset in 293 and 274, and multiple in 291.5 and 294 eV as a unity
                
                If IsNumeric(mid$(strAuto, 6, InStr(6, strAuto, ":", 1) - 6)) Then
                    If mid$(strAuto, 6, InStr(6, strAuto, ":", 1) - 6) < 0 Then
                        iniRow1 = Application.Floor(mid$(strAuto, 6, InStr(6, strAuto, ":", 1) - 6), -1 * stepEk)
                    Else
                        iniRow1 = Application.Floor(mid$(strAuto, 6, InStr(6, strAuto, ":", 1) - 6), stepEk)
                    End If
                Else
                    iniRow1 = 0
                End If
                If IsNumeric(mid$(strAuto, InStr(6, strAuto, ",", 1) + 1, InStr(InStr(6, strAuto, ",", 1) + 1, strAuto, ":", 1) - InStr(6, strAuto, ",", 1) - 1)) Then
                    If mid$(strAuto, InStr(6, strAuto, ",", 1) + 1, InStr(InStr(6, strAuto, ",", 1) + 1, strAuto, ":", 1) - InStr(6, strAuto, ",", 1) - 1) < 0 Then
                        iniRow2 = Application.Floor(mid$(strAuto, InStr(6, strAuto, ",", 1) + 1, InStr(InStr(6, strAuto, ",", 1) + 1, strAuto, ":", 1) - InStr(6, strAuto, ",", 1) - 1), -1 * stepEk)
                    Else
                        iniRow2 = Application.Floor(mid$(strAuto, InStr(6, strAuto, ",", 1) + 1, InStr(InStr(6, strAuto, ",", 1) + 1, strAuto, ":", 1) - InStr(6, strAuto, ",", 1) - 1), stepEk)
                    End If
                Else
                    iniRow2 = 0
                End If
                If IsNumeric(mid$(strAuto, InStr(6, strAuto, ":", 1) + 1, InStr(InStr(6, strAuto, ":", 1) + 1, strAuto, ",", 1) - InStr(6, strAuto, ":", 1) - 1)) Then
                    If mid$(strAuto, InStr(6, strAuto, ":", 1) + 1, InStr(InStr(6, strAuto, ":", 1) + 1, strAuto, ",", 1) - InStr(6, strAuto, ":", 1) - 1) < 0 Then
                        endRow1 = Application.Ceiling(mid$(strAuto, InStr(6, strAuto, ":", 1) + 1, InStr(InStr(6, strAuto, ":", 1) + 1, strAuto, ",", 1) - InStr(6, strAuto, ":", 1) - 1), -1 * stepEk)
                    Else
                        endRow1 = Application.Ceiling(mid$(strAuto, InStr(6, strAuto, ":", 1) + 1, InStr(InStr(6, strAuto, ":", 1) + 1, strAuto, ",", 1) - InStr(6, strAuto, ":", 1) - 1), stepEk)
                    End If
                Else
                    endRow1 = 0
                End If
                If IsNumeric(mid$(strAuto, InStr(InStr(6, strAuto, ",", 1) + 1, strAuto, ":", 1) + 1, Len(strAuto) - InStr(InStr(6, strAuto, ",", 1) + 1, strAuto, ":", 1) - 1)) Then
                    If mid$(strAuto, InStr(InStr(6, strAuto, ",", 1) + 1, strAuto, ":", 1) + 1, Len(strAuto) - InStr(InStr(6, strAuto, ",", 1) + 1, strAuto, ":", 1) - 1) < 0 Then
                        endRow2 = Application.Ceiling(mid$(strAuto, InStr(InStr(6, strAuto, ",", 1) + 1, strAuto, ":", 1) + 1, Len(strAuto) - InStr(InStr(6, strAuto, ",", 1) + 1, strAuto, ":", 1) - 1), -1 * stepEk)
                    Else
                        endRow2 = Application.Ceiling(mid$(strAuto, InStr(InStr(6, strAuto, ",", 1) + 1, strAuto, ":", 1) + 1, Len(strAuto) - InStr(InStr(6, strAuto, ",", 1) + 1, strAuto, ":", 1) - 1), stepEk)
                    End If
                Else
                    endRow2 = 0
                End If
                
                If StrComp(mid$(LCase(Cells(10, 3 * dt + 1).Value), 1, 2), "pe", 1) = 0 Then
                    If iniRow1 = endRow1 Then
                        Cells(9, 3 * dt + 2).Value = 0
                    Else
                        For jc = 0 To numDataT - 1
                            If iniRow1 <= Cells(12 + numDataT + 8 + jc, 3 * dt + 2).Offset(0, -1) And IsEmpty(Cells(11 + jc, 3 * dt + 3).Offset(0, -1)) = False Then
                                pstart = jc + 1
                                Exit For
                            ElseIf jc = numDataT - 1 Then
                                strErr = "errAS1: " & vbCrLf & Cells(1, 3 * dt + 2).Value & vbCrLf & strAuto
                                Call RestoreAppState: Exit Sub
                            End If
                        Next
                        
                        For jc = 0 To numDataT - 1
                            If endRow1 <= Cells(12 + numDataT + 8 + jc, 3 * dt + 2).Offset(0, -1) And IsEmpty(Cells(11 + jc, 3 * dt + 3).Offset(0, -1)) = False Then
                                pend = jc + 1
                                Exit For
                            ElseIf jc = numDataT - 1 Then
                                strErr = "errAS2: " & vbCrLf & Cells(1, 3 * dt + 2).Value & vbCrLf & strAuto
                                Call RestoreAppState: Exit Sub
                            End If
                        Next
                        
                        'Debug.Print iniRow1, endRow1, p, q
                        
                        If pstart >= 1 And pend > pstart Then
                            If StrComp(mid$(LCase(Cells(10, 3 * dt + 1).Value), 1, 2), "pe", 1) = 0 Then
                                Set rng = Range(Cells(11 + pstart - 1, (3 + (dt * 3))), Cells(11 + pend - 1, (3 + (dt * 3)))).Offset(0, -1)
                            Else
                                Set rng = Range(Cells(11 + pstart - 1, (3 + (dt * 3))), Cells(11 + pend - 1, (3 + (dt * 3))))
                            End If
                            Cells(9, 3 * dt + 2).Value = Application.WorksheetFunction.Average(rng) - offset0
                        End If
                    End If
                    
                    If iniRow2 = endRow2 Then
                        Cells(9, 3 * dt + 3).Value = 1
                    Else
                        For jc = 0 To numDataT - 1
                            If iniRow2 >= Cells(11 + (numDataT * 2) + 8 - jc, 3 * dt + 2).Offset(0, -1) And IsEmpty(Cells(11 + jc, 3 * dt + 3).Offset(0, -1)) = False Then
                                pend = jc + 1
                                Exit For
                            ElseIf jc = numDataT - 1 Then
                                strErr = "errAS3: " & vbCrLf & Cells(1, 3 * dt + 2).Value & vbCrLf & strAuto
                                Call RestoreAppState: Exit Sub
                            End If
                        Next
                        
                        For jc = 0 To numDataT - 1
                            If endRow2 >= Cells(11 + (numDataT * 2) + 8 - jc, 3 * dt + 2).Offset(0, -1) And IsEmpty(Cells(11 + jc, 3 * dt + 3).Offset(0, -1)) = False Then
                                pstart = jc + 1
                                Exit For
                            ElseIf jc = numDataT - 1 Then
                                strErr = "errAS4: " & vbCrLf & Cells(1, 3 * dt + 2).Value & vbCrLf & strAuto
                                Call RestoreAppState: Exit Sub
                            End If
                        Next
                    
                        If pstart >= 1 And pend > pstart Then
                            If StrComp(mid$(LCase(Cells(10, 3 * dt + 1).Value), 1, 2), "pe", 1) = 0 Then
                                Set dataData = Range(Cells(10 + numDataT - pend + 1, (3 + (dt * 3))), Cells(10 + numDataT - pstart + 1, (3 + (dt * 3)))).Offset(0, -1)
                            Else
                                Set dataData = Range(Cells(10 + numDataT - pend + 1, (3 + (dt * 3))), Cells(10 + numDataT - pstart + 1, (3 + (dt * 3))))
                            End If
                            Cells(9, 3 * dt + 3).Value = multiple0 / Abs(Application.WorksheetFunction.Average(dataData) - Cells(9, 3 * dt + 2).Value)
                        End If
                    End If
                    
                    'Debug.Print iniRow2, endRow2, pstart, pend
                Else
                    If iniRow1 = endRow1 Then
                        Cells(9, 3 * dt + 2).Value = 0
                    Else
                        For jc = 0 To numDataT - 1
                            If iniRow1 <= Cells(11 + (numDataT * 2) + 8 - jc, 3 * dt + 2).Value And IsEmpty(Cells(11 + jc, 3 * dt + 3).Value) = False Then
                                pstart = jc + 1
                                Exit For
                            ElseIf jc = numDataT - 1 Then
                                strErr = "errAS5: " & vbCrLf & Cells(1, 3 * dt + 2).Value & vbCrLf & strAuto
                                Call RestoreAppState: Exit Sub
                            End If
                        Next
                        
                        For jc = 0 To numDataT - 1
                            If endRow1 <= Cells(11 + (numDataT * 2) + 8 - jc, 3 * dt + 2).Value And IsEmpty(Cells(11 + jc, 3 * dt + 3).Value) = False Then
                                pend = jc + 1
                                Exit For
                            ElseIf jc = numDataT - 1 Then
                                strErr = "errAS6: " & vbCrLf & Cells(1, 3 * dt + 2).Value & vbCrLf & strAuto
                                Call RestoreAppState: Exit Sub
                            End If
                        Next
                        
'                        Debug.Print iniRow1, endRow1, pstart, pend
                        
                        If pstart >= 1 And pend > pstart Then
                            Set rng = Range(Cells(10 + numDataT - pend + 1, (3 + (dt * 3))), Cells(10 + numDataT - pstart + 1, (3 + (dt * 3))))
                            Cells(9, 3 * dt + 2).Value = Application.WorksheetFunction.Average(rng) - offset0
                        End If
                    End If
                    
                    If iniRow2 = endRow2 Then
                        Cells(9, 3 * dt + 3).Value = 1
                    Else
                        For jc = 0 To numDataT - 1
                            If iniRow2 >= Cells(12 + numDataT + 8 + jc, 3 * dt + 2).Value And IsEmpty(Cells(11 + jc, 3 * dt + 3).Value) = False Then
                                pend = jc + 1
                                Exit For
                            ElseIf jc = numDataT - 1 Then
                                strErr = "errAS7: " & vbCrLf & Cells(1, 3 * dt + 2).Value & vbCrLf & strAuto
                                Call RestoreAppState: Exit Sub
                            End If
                        Next
                        
                        For jc = 0 To numDataT - 1
                            If endRow2 >= Cells(12 + numDataT + 8 + jc, 3 * dt + 2).Value And IsEmpty(Cells(11 + jc, 3 * dt + 3).Value) = False Then
                                pstart = jc + 1
                                Exit For
                            ElseIf jc = numDataT - 1 Then
                                strErr = "errAS8: " & vbCrLf & Cells(1, 3 * dt + 2).Value & vbCrLf & strAuto
                                Call RestoreAppState: Exit Sub
                            End If
                        Next
                        
                        If pstart >= 1 And pend > pstart Then
                            Set dataData = Range(Cells(11 + pstart - 1, (3 + (dt * 3))), Cells(11 + pend - 1, (3 + (dt * 3))))
                            Cells(9, 3 * dt + 3).Value = multiple0 / Abs(Application.WorksheetFunction.Average(dataData) - Cells(9, 3 * dt + 2).Value)
                        End If
                    End If
'                    Debug.Print iniRow2, endRow2, pstart, pend
                End If
            ElseIf StrComp(mid$(strAuto, 5, 1), "{", 1) = 0 And StrComp(mid$(strAuto, Len(strAuto), 1), "}", 1) = 0 Then ' calibrate BE at max value
                npts = 0
                jc = 0
                If StrComp(LCase(Cells(10, 3 * dt + 3).Value), "de", 1) = 0 Then jc = -1 'XAS mode
                Set rng = Range(Cells(11, (3 + (dt * 3))), Cells(10 + numDataT, (3 + (dt * 3)))).Offset(0, jc)
                maxv = Application.Max(rng)
                
                For Each rg In rng
                    If rg = maxv Then
                        pstart = rg.Row
                    End If
                Next
                
                'pstart = Application.Match(maxv, rng, 0) + 11
'                Debug.Print maxv, pstart, mid$(strAuto, 6, Len(strAuto) - 6)
                
                If IsEmpty(mid$(strAuto, 6, Len(strAuto) - 6)) = False Then
                    If IsNumeric(mid$(strAuto, 6, Len(strAuto) - 6)) Then
                        calv = mid$(strAuto, 6, Len(strAuto) - 6)
                    Else
                        calv = 284.6
                    End If
                Else
                    calv = 284.6
                End If
                
                If Cells(2, 1).Value = "PE shifts" Then
                    dc = -2
                Else
                    dc = 0
                End If
                
                Cells(4 + dc, 3 * dt + 2).Value = 0 ' reset char value to be calibrated
                Cells(4 + dc, 3 * dt + 2).Value = Cells(pstart, (2 + (dt * 3))).Value - calv
            ElseIf StrComp(mid$(strAuto, 5, 1), "'", 1) = 0 And StrComp(mid$(strAuto, Len(strAuto), 1), "'", 1) = 0 Then ' char to a value
                npts = 0
                jc = 0
                If StrComp(LCase(Cells(10, 3 * dt + 3).Value), "de", 1) = 0 Then jc = -1 'XAS mode
                Set rng = Range(Cells(11, (3 + (dt * 3))), Cells(10 + numDataT, (3 + (dt * 3)))).Offset(0, jc)
                maxv = Application.Max(rng)
                
                For Each rg In rng
                    If rg = maxv Then
                        pstart = rg.Row
                    End If
                Next
                
                'pstart = Application.Match(maxv, rng, 0) + 11
'                Debug.Print maxv, pstart, mid$(strAuto, 6, Len(strAuto) - 6)
                
                If IsEmpty(mid$(strAuto, 6, Len(strAuto) - 6)) = False Then
                    If IsNumeric(mid$(strAuto, 6, Len(strAuto) - 6)) Then
                        calv = mid$(strAuto, 6, Len(strAuto) - 6)
                    Else
                        calv = 0
                    End If
                Else
                    calv = 0
                End If
                
                If Cells(2, 1).Value = "PE shifts" Then
                    dc = -2
                Else
                    dc = 0
                End If
                
                Cells(4 + dc, 3 * dt + 2).Value = calv ' reset char value as a constant
            ElseIf IsNumeric(mid$(strAuto, 5, Len(strAuto) - 4)) = True Then
                ' point calibration in auto10 to calibrate at 10 points from start and end
                npts = mid$(strAuto, 5, Len(strAuto) - 4)
                'Debug.Print k
                If npts >= 0 And npts < numDataT / 2 Then
                Else
                    npts = 0
                End If
                
                jc = 0
                If StrComp(LCase(Cells(10, 3 * dt + 3).Value), "de", 1) = 0 Then jc = -1 'XAS mode
                
                If npts = 0 Then       ' Auto0 makes all default
                    Cells(9, 3 * dt + 2).Value = -offset0
                    Cells(9, 3 * dt + 3).Value = multiple0
                ElseIf Cells(10 + npts, (3 + (dt * 3))).Offset(0, jc) > Cells(11 + numDataT - npts, (3 + (dt * 3))).Offset(0, jc) Then  ' PES mode
                    Cells(9, 3 * dt + 2).Value = Cells(11 + numDataT - npts, (3 + (dt * 3))).Offset(0, jc) - offset0
                    Cells(9, 3 * dt + 3).Value = multiple0 / (Cells(10 + npts, (3 + (dt * 3))).Offset(0, jc) - Cells(11 + numDataT - npts, (3 + (dt * 3))).Offset(0, jc))
                Else    ' XAS mode
                    Cells(9, 3 * dt + 2).Value = Cells(10 + npts, (3 + (dt * 3))).Offset(0, jc) - offset0
                    Cells(9, 3 * dt + 3).Value = multiple0 / (Cells(11 + numDataT - npts, (3 + (dt * 3))).Offset(0, jc) - Cells(10 + npts, (3 + (dt * 3))).Offset(0, jc))
                End If
            ElseIf StrComp(strAuto, "autowf", 1) = 0 Then
                ' point calibration in "autowf" for cutoff data
                npts = 0
                jc = 0
                If StrComp(LCase(Cells(10, 3 * dt + 3).Value), "de", 1) = 0 Then jc = -1 'XAS mode
                Set rng = Range(Cells(11, (3 + (dt * 3))), Cells(10 + numDataT, (3 + (dt * 3)))).Offset(0, jc)
                maxv = Application.Max(rng)
                
                For Each rg In rng
                    If rg = maxv Then
                        pstart = rg.Row
                    End If
                Next
                
'                Debug.Print maxv, pstart
                jc = 0
                If StrComp(LCase(Cells(10, 3 * dt + 3).Value), "de", 1) = 0 Then jc = -1 'XAS mode
                If Cells(11 + npts, 3).Offset(0, jc) < Cells(10 + numDataT - npts, 3).Offset(0, jc) Then
                    Cells(9, 3 * dt + 2).Value = Cells(11 + npts, (3 + (dt * 3))).Offset(0, jc) - offset0
                    Cells(9, 3 * dt + 3).Value = multiple0 / (Cells(pstart, (3 + (dt * 3))).Offset(0, jc) - Cells(11 + npts, (3 + (dt * 3))).Offset(0, jc))
                Else
                    Cells(9, 3 * dt + 2).Value = Cells(10 + numDataT - npts, (3 + (dt * 3))).Offset(0, jc) - offset0
                    Cells(9, 3 * dt + 3).Value = multiple0 / (Cells(pstart, (3 + (dt * 3))).Offset(0, jc) - Cells(10 + numDataT - npts, (3 + (dt * 3))).Offset(0, jc))
                End If
            ElseIf StrComp(strAuto, "automax", 1) = 0 Then
                ' point calibration in "automax" for cutoff data
                npts = 0
                jc = 0
                If StrComp(LCase(Cells(10, 3 * dt + 3).Value), "de", 1) = 0 Then jc = -1 'XAS mode
                Set rng = Range(Cells(11, (3 + (dt * 3))), Cells(10 + numDataT, (3 + (dt * 3)))).Offset(0, jc)
                maxv = Application.Max(rng)
                
                For Each rg In rng
                    If rg = maxv Then
                        pstart = rg.Row
                    End If
                Next
'                Debug.Print maxv, pstart
                
                If StrComp(LCase(Cells(10, 3 * dt + 1).Value), "pe", 1) = 0 Then 'XAS mode
                    Cells(9, 3 * dt + 2).Value = Cells(11 + npts, (3 + (dt * 3))).Offset(0, jc) - offset0
                    Cells(9, 3 * dt + 3).Value = multiple0 / (Cells(pstart, (3 + (dt * 3))).Offset(0, jc) - Cells(11 + npts, (3 + (dt * 3))).Offset(0, jc))
                Else    ' PES mode
                    Cells(9, 3 * dt + 2).Value = Cells(10 + numDataT - npts, (3 + (dt * 3))).Value - offset0
                    Cells(9, 3 * dt + 3).Value = multiple0 / (Cells(pstart, (3 + (dt * 3))).Value - Cells(10 + numDataT - npts, (3 + (dt * 3))).Value)
                End If
            Else
                ' point calibration in "auto" at start and end points
                npts = 0
                
                If StrComp(LCase(Cells(10, 3 * dt + 1).Value), "pe", 1) = 0 Then 'XAS mode
                    Cells(9, 3 * dt + 2).Value = Cells(11 + npts, (3 + (dt * 3))).Offset(0, -1) - offset0
                    Cells(9, 3 * dt + 3).Value = multiple0 / (Cells(10 + numDataT - npts, (3 + (dt * 3))).Offset(0, -1) - Cells(11 + npts, (3 + (dt * 3))).Offset(0, -1))
                Else    ' PES mode
                    Cells(9, 3 * dt + 2).Value = Cells(10 + numDataT - npts, (3 + (dt * 3))).Value - offset0
                    Cells(9, 3 * dt + 3).Value = multiple0 / (Cells(11 + npts, (3 + (dt * 3))).Value - Cells(10 + numDataT - npts, (3 + (dt * 3))).Value)
                End If
            End If
        ElseIf StrComp(mid$(strAuto, 1, 6), "offset", 1) = 0 Then
            If dt = 0 Then
                If IsEmpty(Cells(40, para + 13)) = False Then
                    If IsNumeric(mid$(Cells(40, para + 13), 7, Len(Cells(40, para + 13)) - 6)) Then
                        waterfall = -1 * mid$(Cells(40, para + 13), 7, Len(Cells(40, para + 13)) - 6)
                    Else
                        waterfall = 0
                    End If
                End If

                If IsNumeric(mid$(strAuto, 7, Len(strAuto) - 6)) Then
                    waterfall = waterfall + mid$(strAuto, 7, Len(strAuto) - 6)
                Else
                    waterfall = waterfall
                End If
            End If

            Cells(9, 3 * dt + 2).Value = Cells(9, 3 * dt + 2).Value - (dt * waterfall / Cells(9, 3 * dt + 3).Value)

        End If
        'Debug.Print numData, ncomp, numDataT
    Next
    
'    Debug.Print "auto", strAuto
    If StrComp(mid$(strAuto, 1, 4), "auto", 1) = 0 Then
        Cells(40, para + 11).Value = strAuto
        Cells(40, para + 13).Value = vbNullString
    Else
        Cells(40, para + 13).Value = strAuto
    End If
    
    If StrComp(mid$(ActiveSheet.Name, 1, 4), "Cmp_", 1) = 0 Then
        Cells(1, 1).Value = vbNullString
        End
    Else
        Cells(1, 1).Value = "Grating"
        Cells(1, 1).Select
        If ncomp >= 0 Then
            strErr = "end"
            Call offsetmultiple
        Else
            off = 0
            multi = 1
        End If
    End If
End Sub

Sub formatVamas()
    Dim rng As Range, Fname As String, C1 As Variant, Record As Variant, pass_energy As Single
    Dim numDataT As Integer, strPath As String, strTest As String, strElem As String
    
    strSheetAnaName = "Vms_" + strSheetDataName
    strSheetGraphName = "Graph_" + strSheetDataName
    strSheetFitName = "Fit_" + strSheetDataName
            
    If ExistSheet(strSheetAnaName) Then
        Application.DisplayAlerts = False
        Worksheets(strSheetAnaName).Delete
        Application.DisplayAlerts = True
    End If
    
    If ExistSheet(strSheetFitName) Then
        pass_energy = Worksheets(strSheetFitName).Cells(14 + sftfit2, 2).Value
    Else
        pass_energy = 50
    End If
        
    ' template for header
    Fname = direc + "vamas.txt"
    fileNum = FreeFile(0)
    Open Fname For Input As #fileNum
    j = 1
    ReDim C1(1 To 69, 1 To 1)
    
    Do
        Line Input #fileNum, Record
        'Debug.Print Record
        C1(j, 1) = Record
        j = j + 1
    Loop Until EOF(fileNum)
    
    Close #fileNum
    
    strPath = ActiveWorkbook.Path
    Worksheets.Add().Name = strSheetAnaName
    Set sheetData = Worksheets(strSheetDataName)
    Set sheetAna = Worksheets(strSheetAnaName)
    Set sheetGraph = Worksheets(strSheetGraphName)
    
    sheetAna.Range(Cells(1, 1), Cells(69, 1)) = C1
    sheetGraph.Activate
    sheetGraph.Cells(1, 1).Value = "Goto " & strSheetAnaName
    
    Set rng = sheetGraph.Range(Cells(11, 3), Cells(11, 3).End(xlDown))
    numDataT = Application.CountA(rng)
    dblMax = Application.Max(rng)
    dblMin = Application.Min(rng)
    
    pe = sheetGraph.Cells(2, 2).Value
    startEb = sheetGraph.Cells(11, 2).Value
    stepEk = sheetGraph.Cells(12, 2).Value - sheetGraph.Cells(11, 2).Value
    'sheetGraph.Range(Cells(11 + numDataT + 8, 3), Cells(11 + (numDataT * 2) + 8, 3)).Copy
    rng.Copy
    sheetAna.Cells(69, 1).PasteSpecial Paste:=xlValues
    sheetAna.Cells(69 + numDataT, 1).Value = "end of experiment"
    sheetAna.Cells(66, 1).Value = numDataT
    sheetAna.Cells(67, 1).Value = dblMin
    sheetAna.Cells(68, 1).Value = dblMax
    sheetAna.Cells(53, 1).Value = startEb
    sheetAna.Cells(54, 1).Value = stepEk
    sheetAna.Cells(33, 1).Value = pe
    
    If StrComp(mid$(sheetData.Cells(2, 1).Value, 1, 5), "CLAM2", 1) = 0 Then
'   If CLAM2 format data use below
        sheetAna.Cells(40, 1).Value = pass_energy                           'cae from fit sheet
        sheetAna.Cells(21, 1).Value = "20" & mid$(strSheetDataName, 1, 2)   'year
        sheetAna.Cells(22, 1).Value = mid$(strSheetDataName, 3, 2)          'month
        sheetAna.Cells(23, 1).Value = mid$(strSheetDataName, 5, 2)          'date
        sheetAna.Cells(24, 1).Value = mid$(strSheetDataName, 8, 2)          'hour
        sheetAna.Cells(25, 1).Value = mid$(strSheetDataName, 10, 2)         'minute
        sheetAna.Cells(29, 1).Value = "IntensityCalCoeff: 1.350000 0.350000 "   ' A, B coefficients
    Else
        sheetAna.Cells(40, 1).Value = pass_energy   'pass energy
        sheetAna.Cells(21, 1).Value = "2020"        'year
        sheetAna.Cells(22, 1).Value = "01"          'month
        sheetAna.Cells(23, 1).Value = "01"          'date
        sheetAna.Cells(24, 1).Value = "00"          'hour
        sheetAna.Cells(25, 1).Value = "00"          'minute
        sheetAna.Cells(29, 1).Value = "IntensityCalCoeff: 1.350000 0.350000 "   ' A, B coefficients
    End If
    
    sheetAna.Cells(19, 1).Value = strSheetDataName
    
    If Len(strSheetDataName) > 12 Then
        For j = 1 To Len(strSheetDataName) - 12
            strTest = mid(strSheetDataName, j + 12, 1)
            If strTest Like "[0-9]" And j > 1 Then
                sheetAna.Cells(48, 1).Value = mid$(strSheetDataName, 13, j - 1) ' atomic element
'                sheetAna.Cells(49, 1).Value = mid$(strSheetDataName, j + 12, Len(strSheetDataName) - j - 11)    'atomic orbital
                sheetAna.Cells(49, 1).Value = mid$(strSheetDataName, j + 12, 2)    'atomic orbital
                Exit For
            End If
        Next j
    ElseIf sheetGraph.Cells(43, para + 12) > 0 Then
        For k = 1 To sheetGraph.Cells(43, para + 12)
            If sheetGraph.Cells(50 + k, para + 14) < startEb And sheetGraph.Cells(50 + k, para + 14) > startEb + stepEk * numDataT Then
                strElem = sheetGraph.Cells(50 + k, para + 11).Value
'                Debug.Print strElem
                For j = 1 To Len(strElem)
                    strTest = mid$(strElem, j, 1)
                    If strTest Like "[0-9]" Then
                        sheetAna.Cells(48, 1).Value = mid$(strElem, 1, j - 1) ' atomic element
                        sheetAna.Cells(49, 1).Value = mid$(strElem, j, 2)    'atomic orbital
                        Exit For
                    End If
                Next j
            End If
        Next k
    End If
    
    ' export worksheet
    
    Fname = strPath + backSlash + strSheetDataName & "_khe.vms"
    fileNum = FreeFile(0)
    
    ' v9.07: one block read instead of one cell read per line (same text)
    Dim vVmsFmt As Variant
    vVmsFmt = sheetAna.Range(sheetAna.Cells(1, 1), sheetAna.Cells(69 + numDataT, 1)).Value
    Open Fname For Output As #fileNum
    For j = 1 To 69 + numDataT
        strTest = vVmsFmt(j, 1)
        Print #fileNum, strTest
        strTest = vbNullString
    Next j
    Close #fileNum
    
    Application.CutCopyMode = False
    Cells(1, 1).Select
    
    strErr = "end"
End Sub

Sub ExportCmp(ByRef strXas As String)
    Dim rng As Range, numDataT As Integer, nameXaxis As Integer, sftPe As Integer, expAuger As Integer
    Dim expOgn As Integer, sheetTarget As Worksheet
    
    If StrComp(LCase(mid$(Cells(1, 1).Value, 1, 4)), "expo", 1) = 0 Then
        nameXaxis = 0   ' Export data in the Origin Pro program to be pasted
        expOgn = 2
        If StrComp(LCase(mid$(Cells(1, 1).Value, 5, 1)), "k", 1) = 0 Then
            expAuger = 1    ' export x-axis from KE
        Else
            expAuger = 0    ' export x-axis from BE
        End If
    Else
        nameXaxis = 1   ' E/eV form to export each data file in text
        expOgn = 0
        If StrComp(LCase(mid$(Cells(1, 1).Value, 4, 1)), "k", 1) = 0 Then
            expAuger = 1    ' export x-axis from KE
        Else
            expAuger = 0    ' export x-axis from BE
        End If
    End If
    
    If mid$(LCase(Cells(1, 1).Value), 1, 3) = "exp" Or strXas = "Is" Or strXas = "If" Then
        If ExistSheet(strSheetAnaName) Then
            Application.DisplayAlerts = False
            Worksheets(strSheetAnaName).Delete
            Application.DisplayAlerts = True
        End If
            
        Worksheets.Add().Name = strSheetAnaName
        Set sheetAna = Worksheets(strSheetAnaName)
        Set sheetGraph = Worksheets(strSheetGraphName)
        
        If ExistSheet("samples") Then
            Set sheetTarget = Worksheets("samples")
        Else
            sheetGraph.Activate
            ncomp = sheetGraph.Cells(45, para + 10).Value
            Results = vbNullString
            'Call CombineLegend
            'Set sheetTarget = Worksheets("samples")
            sheetAna.Activate
        End If
        
        wb = ActiveWorkbook.Name
        sheetGraph.Activate
        
        If strXas = "Is" Or strXas = "If" Then
            Cells(1, 1).Value = "Grating"
            ncomp = 0
            expOgn = 0
        Else
            Cells(1, 1).Value = "Goto " & strSheetAnaName
        End If
        
        For q = 0 To ncomp
            If mid$(Cells(10, 3).Value, 1, 2) = "De" Then
                sftPe = 0
            Else
                sftPe = 1
            End If
            
            Set rng = Range(Cells(11, (1 + (q * 3))), Cells(11, (1 + (q * 3))).End(xlDown))
            numDataT = Application.CountA(rng)
            sheetGraph.Range(Cells(11 + numDataT + 8, (1 + sftPe + (q * 3))), Cells(11 + (numDataT * 2) + 8, (2 + sftPe + (q * 3)))).Copy
            sheetAna.Cells(1 + expOgn, 1 + (q * 2)).PasteSpecial Paste:=xlValues
            
            If expOgn > 0 Then  ' for origin worksheet
                If expAuger = 1 Then
                    sheetGraph.Range(Cells(11 + numDataT + 8, 1), Cells(11 + (numDataT * 2) + 8, 1)).Copy
                    sheetAna.Cells(1 + expOgn, 1 + (q * 2)).PasteSpecial Paste:=xlValues
                End If
                sheetAna.Cells(1, 1 + (q * 2)).Value = sheetAna.Cells(1 + expOgn, 1 + (q * 2)).Value
                sheetAna.Cells(1, 2 + (q * 2)).Value = sheetAna.Cells(1 + expOgn, 2 + (q * 2)).Value
                sheetAna.Cells(2, 1 + (q * 2)).Value = "eV"
                sheetAna.Cells(2, 2 + (q * 2)).Value = "arb. units"
                If ExistSheet("samples") Then
                    sheetAna.Cells(3, 1 + (q * 2)).Value = sheetTarget.Cells(2 + q, 2).Value
                    sheetAna.Cells(3, 2 + (q * 2)).Value = sheetTarget.Cells(2 + q, 2).Value
                Else
                    sheetAna.Cells(3, 1 + (q * 2)).Value = "no." & (q + 1)
                    sheetAna.Cells(3, 2 + (q * 2)).Value = "no." & (q + 1)
                End If
            Else
                If expAuger = 1 Then
                    sheetGraph.Range(Cells(11 + numDataT + 8, 1), Cells(11 + (numDataT * 2) + 8, 1)).Copy
                    sheetAna.Cells(1 + expOgn, 1 + (q * 2)).PasteSpecial Paste:=xlValues
                    sheetAna.Cells(1, 1 + (q * 2)).Value = "KE/eV"
                ElseIf mid$(LCase(Cells(10, 1).Value), 1, 2) = "pe" Then   'XAS mode
                    sheetAna.Cells(1, 1 + (q * 2)).Value = "PE/eV"
                ElseIf mid$(LCase(Cells(10, 1).Value), 1, 2) = "po" Then   'ME mode
                    sheetAna.Cells(1, 1 + (q * 2)).Value = "ME/eV"
                Else
                    sheetAna.Cells(1, 1 + (q * 2)).Value = "BE/eV"          ' this is option if want to name with "BE/eV" on x axis name
                End If
            End If
        Next
        
    End If
    
    Application.CutCopyMode = False
    Cells(1, 1).Select
    
    If strXas = "Is" Or strXas = "If" Then
    Else
        strErr = "end"
    End If
End Sub

Sub ExportFit()
    Dim rng As Range
    
    If ExistSheet(strSheetAnaName) Then
        Application.DisplayAlerts = False
        Worksheets(strSheetAnaName).Delete
        Application.DisplayAlerts = True
    End If
        
    Worksheets.Add().Name = strSheetAnaName
    Set sheetAna = Worksheets(strSheetAnaName)
    Set sheetFit = Worksheets(strSheetFitName)

    wb = ActiveWorkbook.Name
    sheetFit.Activate
    
    If IsEmpty(sheetFit.Cells(31, 3).Value) Then
        For q = 0 To sheetFit.Cells(5, 101).Value - 1
            If IsEmpty(sheetFit.Cells(q + 31, 3)) = False Then Exit For
        Next
        If q >= sheetFit.Cells(5, 101).Value - 1 Then   ' v9.07: ">=" - after no match the loop counter is N, not N-1
            numData = sheetFit.Cells(5, 101).Value - 1
            Call RestoreAppState: Exit Sub
        Else
            Set rng = sheetFit.Range(Cells(q + 31, 3), Cells(q + 31, 3).End(xlDown))
            numData = Application.CountA(rng)
        End If
    Else
        q = 0
        numData = sheetFit.Cells(5, 101).Value - 1
    End If
    
    p = 2   ' shift row for origin worksheet
    sheetFit.Range(Cells(31 + q, 1), Cells(30 + q + numData, 5 + sheetFit.Cells(13, 2).Value)).Copy
    sheetAna.Cells(2 + p, 1).PasteSpecial Paste:=xlValues
    sheetFit.Range(Cells(30, 1), Cells(30, 5 + sheetFit.Cells(13, 2).Value)).Copy
    sheetAna.Cells(1 + p, 1).PasteSpecial Paste:=xlValues
    
    If StrComp(mid$(sheetFit.Cells(1, 4).Value, 4, 1), "b", 1) = 0 Then
        sheetFit.Range(Cells(31 + q + sheetFit.Cells(5, 101).Value + 2, 5), Cells(30 + q + sheetFit.Cells(5, 101).Value + 2 + numData, 5 + sheetFit.Cells(13, 2).Value)).Copy
        sheetAna.Cells(2 + p, 5).PasteSpecial Paste:=xlValues
'        Debug.Print 31 + q + sheetFit.Cells(5, 101).Value + 2, sheetFit.Cells(31 + q + sheetFit.Cells(5, 101).Value + 2, 5), "exp1"
    End If
    
    If mid$(LCase(sheetAna.Cells(1, 1).Value), 1, 2) = "pe" Then   'XAS mode
        sheetAna.Cells(1, 1).Value = "PE/eV"
    Else
        sheetAna.Cells(1, 1).Value = "BE/eV"          ' this is option if want to name with "BE/eV" on x axis name
    End If
    
    If StrComp(LCase(mid$(sheetFit.Cells(1, 4).Value, Len(sheetFit.Cells(1, 4).Value), 1)), "n", 1) = 0 Or p = 2 Then
        For q = 0 To sheetFit.Cells(13, 2).Value - 1 + 5
            sheetAna.Cells(1, 1 + q).Value = strSheetDataName & "_" & sheetAna.Cells(1 + p, 1 + q).Value
            If q = 0 Then
                sheetAna.Cells(2, 1 + q).Value = "eV"
            Else
                sheetAna.Cells(2, 1 + q).Value = "arb. units"
            End If
        Next
    End If

End Sub

Sub Convert2Txt(ByRef strXas As String, delimiter As String)
    Dim numDataT As Integer, numDataF As Integer, ElemT As String, rng As Range, strCpa As String, strTest As String, separator As String
    
    Set rng = [1:1]
    iCol = Application.CountA(rng)
    strCpa = ActiveWorkbook.Path
    strSheetAnaName = ActiveSheet.Name
    Set sheetAna = Worksheets(strSheetAnaName)
    ElemT = vbNullString
    numDataF = FreeFile
    ' http://www.homeandlearn.org/write_to_a_text_file.html
    For q = 0 To (iCol / 2) - 1
        If iCol <= 3 Then
            If strXas = "Ip" Then
                strLabel = strSheetAnaName
            ElseIf strXas = "Is" Or strXas = "If" Then
                strLabel = strSheetDataName
            Else
                strLabel = strSheetDataName
            End If
            iCol = 2
        Else
            strLabel = sheetAna.Cells(1, 2 + (q * 2)).Value
        End If
        
        If delimiter = "csv" Then
            separator = ","
            strTest = strCpa & backSlash & strLabel & ".csv"
        Else
            separator = vbTab
            strTest = strCpa & backSlash & strLabel & ".txt"
        End If
        
        Set rng = sheetAna.Range(Cells(1, 2 + (q * 2)), Cells(1, (2 + (q * 2))).End(xlDown))
        numDataT = Application.CountA(rng)
        
        ' v9.07: one block read of the two columns instead of two cell reads
        ' per line (same Variants, same text); j and k are still the loop
        ' counters so they end with the same values as before.
        Dim vOutC2T As Variant
        If numDataT > 0 Then vOutC2T = sheetAna.Range(sheetAna.Cells(1, 1 + (q * 2)), sheetAna.Cells(numDataT, 2 + (q * 2))).Value
        Open strTest For Output As #numDataF
        For j = 1 To numDataT
            For k = 1 To 2
                If k = 2 Then
                    ElemT = ElemT + Trim(vOutC2T(j, k))
                Else
                    ElemT = Trim(vOutC2T(j, k)) + separator
                End If
            Next k
            Print #numDataF, ElemT
            ElemT = vbNullString
        Next j
        
        Close #numDataF
        numDataF = numDataF + 1
    Next q
    
    Application.CutCopyMode = False
    
    If strXas = "Is" Or strXas = "Ip" Or strXas = "If" Then
    Else
        strErr = "end"
    End If
End Sub

Sub FitRatioAnalysis()
    Dim C1 As Variant, C2 As Variant, C3 As Variant, peakNum As Integer, fitNum As Integer, bookNum As Integer
    Dim OpenFileName As Variant, fcmp As Variant, sBG As Variant, ncmp As Integer, ncomp As Integer, rng As Range
    
    strSheetAnaName = "Ana_" + strSheetDataName
    strSheetFitName = "Rto_" + strSheetDataName
    strSheetGraphName = "Graph_" + strSheetDataName
    
    If ExistSheet(strSheetFitName) Then
        Application.DisplayAlerts = False
        Worksheets(strSheetFitName).Delete
        Application.DisplayAlerts = True
    End If
        
    Worksheets.Add().Name = strSheetFitName
    Set sheetAna = Worksheets(strSheetAnaName)
    Set sheetFit = Worksheets(strSheetFitName)
    Set sheetGraph = Worksheets(strSheetGraphName)

    If backSlash = "/" Then
        OpenFileName = Select_File_Or_Files_Mac("xlsx")
        Call ScreenOff
    Else
        If mid$(ActiveWorkbook.Path, 1, 1) <> "\" Then
            ChDrive mid$(ActiveWorkbook.Path, 1, 1)
            ChDir ActiveWorkbook.Path
        End If
        OpenFileName = Application.GetOpenFilename(FileFilter:="Excel Files (*.xlsx), *.xlsx", Title:="Please select a file", MultiSelect:=True)
        Call ScreenOff
    End If
    ' GetOpenFilename with MultiSelect:=True can return a bare String instead of
    ' a 1-element array when exactly one file is picked; normalize so IsArray
    ' below doesn't silently treat a valid single-file selection as none.
    If TypeName(OpenFileName) = "String" Then OpenFileName = Array(OpenFileName)

    If IsArray(OpenFileName) Then
        If UBound(OpenFileName) > para / 3 Then
            TimeCheck = MsgBox("Stop a comparison because you select too many files: " & UBound(OpenFileName) & " over the total limit: " & para / 3, vbExclamation)
            Call ScreenOff
            Call GetOut
            If Len(strErr) > 0 Then Call RestoreAppState: Exit Sub
        ElseIf UBound(OpenFileName) > 1 And backSlash = "\" Then
            ' http://www.cpearson.com/excel/SortingArrays.aspx
            ' put the array values on the worksheet
            Set rng = sheetFit.Range("A1").Resize(UBound(OpenFileName) - LBound(OpenFileName) + 1, 1)
            rng = Application.Transpose(OpenFileName)
            ' sort the range
            rng.Sort key1:=rng, order1:=xlAscending, MatchCase:=False
            
            ' load the worksheet values back into the array
            For q = 1 To rng.Rows.Count
                OpenFileName(q) = rng(q, 1)
            Next q
        End If
        
        strAna = "FitRatioAnalysis"
        
        sheetAna.Activate
        spacer = sheetAna.Cells(2, para + 1).Value
        peakNum = sheetAna.Cells(3, para + 1).Value         ' # of Fit peaks
        fitNum = sheetAna.Cells(4, para + 1).Value   ' # of Fit files
        sheetAna.Cells(5, para + 1).Value = UBound(OpenFileName)  ' # of Ana files
        sheetAna.Cells(5, para).Value = "# ana files"
        bookNum = UBound(OpenFileName)
        sheetAna.Cells(1, 1) = vbNullString
        C3 = sheetAna.Range(Cells(1, 1), Cells(para * 3 - 1, para * 3 - 1)) ' No check in matching among the peak names.
        sheetFit.Activate
        sheetFit.Range(Cells(1, 1), Cells(para * 3 - 1, para * 3 - 1)) = C3
        C2 = sheetFit.Range(Cells(4, para / 2), Cells(3 + fitNum, para - 1))    ' store the BGs
        
        For q = 1 To fitNum
            C2(q, 1) = C3(3 + q, peakNum + 6) & C3(3 + q, peakNum + 7) & C3(3 + q, peakNum + 8)
        Next
        
        sheetFit.Range(Cells(1, 5 + peakNum), Cells((spacer + fitNum) * 5 + 3, 10 + peakNum * 2)).ClearContents
        sheetFit.Cells(1, 5).Value = ActiveWorkbook.Name
        sheetFit.Cells(2, 5).Value = sheetAna.Name
        sheetFit.Cells(1, 1).Value = "Multiple-element ratio analysis"
        C3 = sheetFit.Range(Cells(1, 1), Cells(para * 3 - 1, para * 3 - 1))
        
        Results = "0," & strl(1) & "," & strl(2) & "," & strl(3) & ",,,"
        ncomp = 0
        cmp = 0     ' position of comp, should be zero
        fcmp = C3
        sBG = C2
        
        Call EachComp(OpenFileName, strAna, fcmp, sBG, cmp, ncmp, ncomp)       ' Copy fitting parameters in each Fit sheet
        
        C3 = fcmp
        C2 = sBG
        
        sheetFit.Activate
        peakNum = sheetFit.Cells(3, para + 1).Value    ' # of peaks
        
        C3(1, 4) = "File"
        C3(2, 4) = "Sheet"
        C3(3, peakNum + 6) = "Background"      ' G is # of peaks in the main sheet. Peaks over this # do not appear.
        C3(2, peakNum + 8 + bookNum) = "Difference"   ' bookNum represents number of BGs

        C3(3 + (spacer + fitNum - 1), peakNum + 6) = "Total peak area"
        C3(2 + (spacer + fitNum - 1), peakNum + 9) = "T.I.Area ratio"
    
        C3(3 + (spacer + fitNum - 1) * 2, peakNum + 6) = "Summation"             ' you can choose
        C3(2 + (spacer + fitNum - 1) * 2, peakNum + 9) = "S.I.Area ratio"            ' normalized by summation
        C3(3 + (spacer + fitNum - 1) * 2, 2 * peakNum + 9) = "Total ratio"
        
        C3(3 + (spacer + fitNum - 1) * 3, peakNum + 6) = "Summation"               ' you can choose
        C3(2 + (spacer + fitNum - 1) * 3, peakNum + 9) = "N.I.Area ratio"            ' normalized by summation
        C3(3 + (spacer + fitNum - 1) * 3, 2 * peakNum + 9) = "Total ratio"
        C3(3 + (spacer + fitNum - 1) * 4, peakNum + 6) = "Average"
        
        For n = 0 To 4      ' n represents # of parameters to be summarized
            Range(Cells(3 - n + (spacer + fitNum) * n, 5), Cells(3 - n + (spacer + fitNum) * n, 4 + peakNum)).Interior.ColorIndex = 38
            Cells(3 + (spacer + fitNum - 1) * n, 1).Interior.ColorIndex = 3
            Range(Cells(3 + (spacer + fitNum - 1) * n, 2), Cells(3 + (spacer + fitNum - 1) * n, 3)).Interior.ColorIndex = 4
            Cells(3 + (spacer + fitNum - 1) * n, 4).Interior.ColorIndex = 5
            
            If n = 0 Then
                Range(Cells(3 + (spacer + fitNum - 1) * n, peakNum + 6), Cells(3 + (spacer + fitNum - 1) * n, peakNum + 6 + bookNum)).Interior.ColorIndex = 6
            Else
                Range(Cells(3 + (spacer + fitNum - 1) * n, peakNum + 6), Cells(3 + (spacer + fitNum - 1) * n, peakNum + 7)).Interior.ColorIndex = 6
            End If
            Cells(3 + (spacer + fitNum - 1) * n, 4).Font.ColorIndex = 2
            
            For k = 0 To fitNum - 1
                C3(4 + k + (spacer + fitNum - 1) * n, 4) = peakNum
            Next
            
            For k = 0 To peakNum - 1
                C3(3 + (spacer + fitNum - 1) * 2, peakNum + 9 + k) = C3(3 + (spacer + fitNum - 1) * 2, 5 + k)
                C3(3 + (spacer + fitNum - 1) * 3, peakNum + 9 + k) = C3(3 + (spacer + fitNum - 1) * 3, 5 + k)
            Next
        Next
        
        Cells(1, 4).Interior.ColorIndex = 9
        Cells(2, 4).Interior.ColorIndex = 10
        
        For n = 0 To 1
            Cells(1 + n, 4).Font.ColorIndex = 2
        Next
        Range(Cells(2 + (spacer + fitNum - 1) * 0, peakNum + 8 + bookNum), Cells(2 + (spacer + fitNum - 1) * 0, peakNum + 9 + bookNum)).Interior.ColorIndex = 8  ' Difference
        
        For n = 1 To 4
            Range(Cells(2 + (spacer + fitNum - 1) * n, peakNum + 9), Cells(2 + (spacer + fitNum - 1) * n, peakNum + 10)).Interior.ColorIndex = 8   ' Area ratio
        Next
        
        Cells(3 + (spacer + fitNum - 1) * 2, 2 * peakNum + 9).Interior.ColorIndex = 26   ' Total ratio in S. Area ratio
        Cells(3 + (spacer + fitNum - 1) * 3, 2 * peakNum + 9).Interior.ColorIndex = 26   ' Total ratio in N. Area ratio
        Range(Cells(3 + (spacer + fitNum - 1) * 2, peakNum + 9), Cells(3 + (spacer + fitNum - 1) * 2, 2 * peakNum + 8)).Interior.ColorIndex = 38  ' Peak names in S. Area ratio
        Range(Cells(3 + (spacer + fitNum - 1) * 3, peakNum + 9), Cells(3 + (spacer + fitNum - 1) * 3, 2 * peakNum + 8)).Interior.ColorIndex = 38  ' Peak names in N. Area ratio
        sheetFit.Range(Cells(1, 1), Cells(para - 1, para - 1)) = C3
        sheetFit.Range(Cells(4, peakNum + 6), Cells(3 + fitNum, 2 * peakNum + 6)) = C2 ' back BG (A)
        
        For n = 0 To fitNum - 1
            Cells(4 + n + 1 * (spacer + fitNum - 1), peakNum + 6).FormulaR1C1 = "=Sum(RC5:RC" & (peakNum + 4) & ")"                     ' Total P.Area
            Cells(4 + n + 2 * (spacer + fitNum - 1), peakNum + 6).FormulaR1C1 = "=Sum(RC5:RC" & (peakNum + 4) & ")"                     ' Total S.Area
            Cells(4 + n + 3 * (spacer + fitNum - 1), peakNum + 6).FormulaR1C1 = "=Sum(RC5:RC" & (peakNum + 4) & ")"                     ' Total N.Area
            Cells(4 + n + 4 * (spacer + fitNum - 1), peakNum + 6).FormulaR1C1 = "=Average(RC5:RC" & (peakNum + 4) & ")"                 ' Avg FHHM
            
            For p = 0 To peakNum - 2
                Cells(4 + n, peakNum + 8 + bookNum + p).FormulaR1C1 = "=(RC" & (6 + p) & " - RC" & (5 + p) & ")"                             ' Difference
                Cells(4 + n + 1 * (spacer + fitNum - 1), peakNum + 9 + p).FormulaR1C1 = "=(RC" & (5 + p) & " / RC" & (6 + p) & ")"   ' P.Area ratio
            Next
            
            For p = 0 To peakNum - 1
                Cells(4 + n + 2 * (spacer + fitNum - 1), peakNum + 9 + p).FormulaR1C1 = "=(100 * RC" & (5 + p) & "/RC" & (peakNum + 6) & ")"  ' S.Area ratio
            Next
            Cells(4 + n + 2 * (spacer + fitNum - 1), 2 * peakNum + 9).FormulaR1C1 = "=Sum(RC[" & (-peakNum) & "]:RC[-1])"               ' Total S.Area ratio
            
            For p = 0 To peakNum - 1
                Cells(4 + n + 3 * (spacer + fitNum - 1), peakNum + 9 + p).FormulaR1C1 = "=(100 * RC" & (5 + p) & "/RC" & (peakNum + 6) & ")"  ' N.Area ratio
            Next
            Cells(4 + n + 3 * (spacer + fitNum - 1), 2 * peakNum + 9).FormulaR1C1 = "=Sum(RC[" & (-peakNum) & "]:RC[-1])"               ' Total N.Area ratio
        Next
        
        For n = 0 To 4
            If n > 0 Then
                For k = 0 To peakNum - 1
                    Cells(3 + (spacer + fitNum - 1) * n, k + 5).FormulaR1C1 = "=R3C" & (k + 5) & ""
                Next
            End If
            
            Set dataBGraph = Range(Cells(4 + (spacer + fitNum - 1) * n, 5), Cells(4 + (spacer + fitNum - 1) * n, 5).Offset(fitNum - 1, peakNum - 1))
            
            Call AddEmbeddedChart(strSheetFitName)
            ActiveChart.ChartType = xlLineMarkers
            ActiveChart.SetSourceData Source:=dataBGraph, PlotBy:=xlColumns

            For k = 1 To peakNum
                ActiveChart.SeriesCollection(k).Name = "='" & ActiveSheet.Name & "'!R3C" & (4 + k) & ""  ' Cells(3, 4 + k).Value
                ActiveChart.SeriesCollection(k).AxisGroup = 1
            Next
            
            If Cells(4 + (spacer + fitNum - 1) * n, 4).Value > 1 And n = 0 Then    ' difference
                For k = 1 To peakNum - 1
                    Set dataKGraph = Range(Cells(4 + (spacer + fitNum - 1) * n, 2 * peakNum + 7 + k - 1), Cells(4 + (spacer + fitNum - 1) * n + fitNum - 1, 2 * peakNum + 7 + k - 1))
                    ActiveChart.SeriesCollection.NewSeries
                    With ActiveChart.SeriesCollection(ActiveChart.SeriesCollection.Count)
                        .ChartType = xlColumnClustered
                        .Values = dataKGraph
                        Cells((3 + (spacer + fitNum - 1) * n), peakNum + 7 + k + bookNum).FormulaR1C1 = "=R3C" & (5 + k) & " & ""-"" & R3C" & (4 + k) & ""
                        Cells((3 + (spacer + fitNum - 1) * n), peakNum + 7 + k + bookNum).Interior.ColorIndex = 38
                        .Name = "='" & ActiveSheet.Name & "'!R3C" & (peakNum + 7 + k + bookNum) & ""                'Cells(3, 5 + k).Value + "-" + Cells(3, 4 + k).Value
                        .AxisGroup = 2
                    End With
                Next
            ElseIf Cells(4 + (spacer + fitNum - 1) * n, 4).Value > 1 And n = 1 Then
                For k = 1 To peakNum - 1
                    Set dataKGraph = Range(Cells(4 + (spacer + fitNum - 1) * n, peakNum + 9 + k - 1), Cells(4 + (spacer + fitNum - 1) * n + fitNum - 1, peakNum + 9 + k - 1))
                    ActiveChart.SeriesCollection.NewSeries
                    With ActiveChart.SeriesCollection(ActiveChart.SeriesCollection.Count)
                        .ChartType = xlColumnClustered
                        .Values = dataKGraph
                        Cells((3 + (spacer + fitNum - 1) * n), peakNum + 8 + k).FormulaR1C1 = "=R3C" & (4 + k) & " & ""/"" & R3C" & (5 + k) & ""
                        Cells((3 + (spacer + fitNum - 1) * n), peakNum + 8 + k).Interior.ColorIndex = 38
                        .Name = "='" & ActiveSheet.Name & "'!R" & (3 + (spacer + fitNum - 1) * n) & "C" & (peakNum + 8 + k) & ""               'Cells(3, 4 + k).Value + "/" + Cells(3, 5 + k).Value
                        .AxisGroup = 2
                    End With
                Next
            ElseIf Cells(4 + (spacer + fitNum - 1) * n, 4).Value > 0 And n >= 2 And n <= 3 Then
                For k = 1 To peakNum
                    Set dataKGraph = Range(Cells(4 + (spacer + fitNum - 1) * n, peakNum + 9 + k - 1), Cells(4 + (spacer + fitNum - 1) * n + fitNum - 1, peakNum + 9 + k - 1))
                    ActiveChart.SeriesCollection.NewSeries
                    With ActiveChart.SeriesCollection(ActiveChart.SeriesCollection.Count)
                        .ChartType = xlAreaStacked100
                        Cells((3 + (spacer + fitNum - 1) * n), peakNum + 8 + k).FormulaR1C1 = "= ""Rto_"" & R3C" & (4 + k) & ""
                        .Name = "='" & ActiveSheet.Name & "'!R" & (3 + (spacer + fitNum - 1) * n) & "C" & (peakNum + 8 + k) & ""     'Cells(3, 4 + k).Value

                        .Values = dataKGraph
                        .AxisGroup = 2
                    End With
                Next
            End If
            
            With ActiveChart.Axes(xlCategory, xlPrimary)
                .HasTitle = True
                .AxisTitle.Text = "Samples"
                .AxisTitle.Font.Size = 12
                .AxisTitle.Font.Bold = False
            End With

            With ActiveChart.Axes(xlValue, xlPrimary)
                .HasTitle = True
                If n = 0 Then
                    .AxisTitle.Text = "Binding energy (eV)"
                ElseIf n = 1 Then
                    .AxisTitle.Text = "T.I. Area"
                ElseIf n = 2 Then
                    .AxisTitle.Text = "S.I. Area"
                ElseIf n = 3 Then
                    .AxisTitle.Text = "N.I. Area"
                ElseIf n = 4 Then
                    .AxisTitle.Text = "FWHM (eV)"
                End If
                .AxisTitle.Font.Size = 12
                .AxisTitle.Font.Bold = False
            End With
            
            If n < 3 And peakNum > 1 Then
                With ActiveChart.Axes(xlValue, xlSecondary)
                    .HasTitle = True
                    If n = 0 Then
                        .AxisTitle.Text = "Difference (eV)"
                    ElseIf n = 1 Then
                        .AxisTitle.Text = "Ratio (peak-to-peak)"
                    ElseIf n = 2 Then
                        .AxisTitle.Text = "Ratio (%)"
                    End If
                    .AxisTitle.Font.Size = 12
                    .AxisTitle.Font.Bold = False
                End With
            End If
        
            With ActiveSheet.ChartObjects(1 + n)
                .Top = 20 + (500 / (windowSize * 2)) * n
                .Left = 200 * 5
                .Width = (550 * windowRatio) / (windowSize * 2)
                .Height = 500 / (windowSize * 2)
                
                With .Chart.Legend
                    .Position = xlLegendPositionRight
                    .IncludeInLayout = True
                    .Left = (850 / (windowSize * 2))
                    .Top = (50 / (windowSize * 2))
                    With .Format.Fill
                        .Visible = msoTrue
                        .ForeColor.RGB = RGB(255, 255, 255)
                        .ForeColor.TintAndShade = 0.1
                    End With
                End With
                With .Chart
                    .PlotArea.Width = (((550 * windowRatio) - 100) / (windowSize * 2))
                    .ChartArea.Border.LineStyle = 0
                End With
            End With
        Next
        
        sheetFit.Activate
    Else
        TimeCheck = "stop"
    End If
    
SkipFitRatioAnalysis:
    Call GetOut
End Sub

Sub ExportLmfit()
    Dim C0 As Variant, C1 As Variant, C2(5) As Variant, C3 As Variant, C4 As Variant, peakNum As Integer, model As String
    Dim amprat As Variant, bediff As Variant, pos As Variant, posd As Variant, inip As Integer, peaksetamp As Integer, peaksetbe As Integer
    
    peakNum = Workbooks(wb).Sheets("Fit_" + strSheetDataName).Cells(8 + sftfit2, 2).Value
    ReDim C4(peakNum)
    model = "mod = "
    
    strSheetAnaName = "Pyt_" + strSheetDataName
    strSheetFitName = "Fit_" + strSheetDataName
    strSheetGraphName = "Graph_" + strSheetDataName
    
    Set sheetFit = Worksheets(strSheetFitName)
    If ExistSheet(strSheetAnaName) Then
        Application.DisplayAlerts = False
        Worksheets(strSheetAnaName).Delete
        Application.DisplayAlerts = True
    End If
        
    Worksheets.Add().Name = strSheetAnaName
    Set sheetAna = Worksheets(strSheetAnaName)
    Set sheetFit = Worksheets(strSheetFitName)
    Set sheetGraph = Worksheets(strSheetGraphName)
    
    inip = 2    ' start A2 cell
    Cells(inip, 1).Value = "import numpy as np"
    Cells(inip + 1, 1).Value = "from lmfit.models import GaussianModel, ExponentialModel, PolynomialModel"
    Cells(inip + 2, 1).Value = "import matplotlib.pyplot as plt"
    Cells(inip + 3, 1).Value = "import xpspy as xpy"
    
    inip = inip + 5
    Cells(inip, 1).Value = "dat = np.loadtxt('" & strSheetDataName & ".txt', skiprows = 1)"
    Cells(inip + 1, 1).Value = "'x0 = dat[:, 0]"
    Cells(inip + 2, 1).Value = "'y0 = dat[:, 1]"
    
    inip = inip + 4
    Cells(inip, 1).Value = "xmin = " & sheetFit.Cells(16, 2).Value
    Cells(inip + 1, 1).Value = "xmax = " & sheetFit.Cells(17, 2).Value
    Cells(inip + 2, 1).Value = "[x, y] = xpy.fit_range(x0, y0, xmin, xmax)"
    
    inip = inip + 4
    If StrComp(sheetFit.Cells(1, 1).Value, "Shirley", 1) = 0 Then
        Cells(inip, 1).Value = "'x_bg = xpy.shirley_calculate(x, y, 0.0001, 10)"
        Cells(inip + 1, 1).Value = "y = y - x_bg"
    ElseIf StrComp(sheetFit.Cells(1, 1).Value, "Tougaard", 1) = 0 Then
        Cells(inip, 1).Value = "'x_bg = xpy.tougaard_calculate(x, y, 2866, 1643, 1, 1)"
        Cells(inip + 1, 1).Value = "y = y - x_bg"
    Else
        model = model & "bg_mod"
        Cells(inip, 1).Value = "'bg_mod = PolynomialModel(3, prefix='poly_')"
        Cells(inip + 1, 1).Value = "pars = bg_mod.guess(y, x = x)"
    End If
    
    q = 0
    k = 0
    peaksetamp = 0
    peaksetbe = 0
    ReDim C0(0)
    ReDim C1(0)
    
    inip = inip + 3
    
    For p = 1 To peakNum
        C2(0) = "gauss" & p & "  = GaussianModel(prefix='g" & p & "_')"
        If p = 1 And (StrComp(sheetFit.Cells(1, 1).Value, "Shirley", 1) = 0 Or StrComp(sheetFit.Cells(1, 1).Value, "Tougaard", 1) = 0) Then
            C2(1) = "pars = gauss1.make_params()"
        Else
            C2(1) = "pars.update( gauss" & p & ".make_params())"
        End If
        If sheetFit.Cells(2, p + 4).Font.Bold = "True" Then
            C2(2) = "pars['g" & p & "_center'].set(" & Application.Floor(sheetFit.Cells(2, p + 4), 0.01) & ", vary = False)"
        Else
            C2(2) = "pars['g" & p & "_center'].set(" & Application.Floor(sheetFit.Cells(2, p + 4), 0.01) & ")"
        End If
        
        If sheetFit.Cells(4, p + 4).Font.Bold = "True" Then
            C2(3) = "pars['g" & p & "_sigma'].set(" & Application.Floor(sheetFit.Cells(4, p + 4) / 2.35, 0.01) & ", vary = False)"
        Else
            C2(3) = "pars['g" & p & "_sigma'].set(" & Application.Floor(sheetFit.Cells(4, p + 4) / 2.35, 0.01) & ", min=0.2, max=4)"
        End If
        
        If sheetFit.Cells(6, p + 4).Font.Bold = "True" Then
            C2(4) = "pars['g" & p & "_amplitude'].set(" & Application.Floor(sheetFit.Cells(6, p + 4), 0.01) & ", vary = False)"
        Else
            C2(4) = "pars['g" & p & "_amplitude'].set(" & Application.Floor(sheetFit.Cells(6, p + 4), 0.01) & ", min=0)"
        End If
        
        C3 = Application.Transpose(C2)
        Range(Cells(inip + (p - 1) * 6, 1), Cells(inip - 1 + (p) * 6, 1)) = C3
        
        C4(p - 1) = "plt.plot(x, comps['g" & p & "_'], 'm--')"
        
        If IsEmpty(sheetFit.Cells(19, p + 4)) = False Then
            
            If StrComp(mid$(sheetFit.Cells(19, p + 4), 1, 1), "(", 1) = 0 Then
                q = 1
                ReDim amprat(q)
                ReDim pos(q)
'                ReDim C1(q)
                pos(q - 1) = p
                amprat(q - 1) = mid$(sheetFit.Cells(19, p + 4), 2, Len(sheetFit.Cells(19, p + 4)) - 2)
            ElseIf StrComp(mid$(sheetFit.Cells(19, p + 4), Len(sheetFit.Cells(19, p + 4)), 1), ")", 1) = 0 Then
                q = q + 1
                peaksetamp = peaksetamp + 1
                ReDim Preserve pos(q)
                ReDim Preserve amprat(q)
                ReDim Preserve C1(peaksetamp)
                pos(q - 1) = p
                amprat(q - 1) = mid$(sheetFit.Cells(19, p + 4), 1, Len(sheetFit.Cells(19, p + 4)) - 1)
                C1(peaksetamp - 1) = "pars.add('g" & p & "_amplitude', expr = 'g" & pos(0) & "_amplitude * " & amprat(q - 1) & " / " & amprat(0) & "')"
            ElseIf StrComp(mid$(sheetFit.Cells(19, p + 4), Len(sheetFit.Cells(19, p + 4)), 1), ";", 1) = 0 Then
                q = q + 1
                peaksetamp = peaksetamp + 1
                ReDim Preserve pos(q)
                ReDim Preserve amprat(q)
                ReDim Preserve C1(peaksetamp)
                pos(q - 1) = p
                amprat(q - 1) = mid$(sheetFit.Cells(19, p + 4), 1, Len(sheetFit.Cells(19, p + 4)) - 1)
                C1(peaksetamp - 1) = "pars.add('g" & p & "_amplitude', expr = 'g" & pos(0) & "_amplitude * " & amprat(q - 1) & " / " & amprat(0) & "')"
            End If
        End If
        
        If IsEmpty(sheetFit.Cells(20, p + 4)) = False Then
            
            If StrComp(mid$(sheetFit.Cells(20, p + 4), 1, 1), "[", 1) = 0 Then
                k = 1
                ReDim bediff(k)
                ReDim posd(k)
'                ReDim C0(k)
                posd(k - 1) = p
            ElseIf StrComp(mid$(sheetFit.Cells(20, p + 4), Len(sheetFit.Cells(20, p + 4)), 1), "]", 1) = 0 Then
                k = k + 1
                peaksetbe = peaksetbe + 1
                ReDim Preserve posd(k)
                ReDim Preserve bediff(k)
                ReDim Preserve C0(peaksetbe)
                posd(k - 1) = p
                bediff(k - 1) = mid$(sheetFit.Cells(20, p + 4), 1, Len(sheetFit.Cells(20, p + 4)) - 1)
                C0(peaksetbe - 1) = "pars.add('g" & p & "_center', expr = 'g" & posd(0) & "_center + " & bediff(k - 1) & " ')"
            ElseIf StrComp(mid$(sheetFit.Cells(20, p + 4), Len(sheetFit.Cells(20, p + 4)), 1), ";", 1) = 0 Then
                k = k + 1
                peaksetbe = peaksetbe + 1
                ReDim Preserve posd(k)
                ReDim Preserve bediff(k)
                ReDim Preserve C0(peaksetbe)
                posd(k - 1) = p
                bediff(k - 1) = mid$(sheetFit.Cells(20, p + 4), 1, Len(sheetFit.Cells(20, p + 4)) - 1)
                C0(peaksetbe - 1) = "pars.add('g" & p & "_center', expr = 'g" & posd(0) & "_center + " & bediff(k - 1) & " ')"
            End If
        End If
        
        If StrComp(mid$(model, 7, 6), "bg_mod", 1) = 0 Then
            model = model & " + gauss" & p
        ElseIf p = 1 Then
            model = model & " gauss" & p
        Else
            model = model & " + gauss" & p
        End If
    Next
    
    inip = inip + (p - 1) * 6
    'Debug.Print inip, p, UBound(C1), IsEmpty(C1)     ' v9.07: dev trace off (Immediate-window buffer)
    ' amplitude
    If UBound(C1) > 0 Then
        Range(Cells(inip, 1), Cells(inip - 1 + UBound(C1), 1)) = Application.Transpose(C1)
        inip = inip + 1 + UBound(C1)
    End If
    
    ' BE diff
    If UBound(C0) > 0 Then
        Range(Cells(inip, 1), Cells(inip - 1 + UBound(C0), 1)) = Application.Transpose(C0)
        inip = inip + 1 + UBound(C0)
    End If
    
    If IsEmpty(model) = False Then
        Cells(inip, 1) = model
        inip = inip + 2
    End If
    
    ' plot
    If IsEmpty(C4) = False Then ' plot
        Range(Cells(inip, 1), Cells(inip - 1 + UBound(C4), 1)) = Application.Transpose(C4)
    End If
    
End Sub

Sub FitAnalysis()
    Dim C1 As Variant, C2 As Variant, C3 As Variant, peakNum As Integer, fitNum As Integer, bookNum As Integer, imax As Integer
    Dim OpenFileName As Variant, fcmp As Variant, sBG As Variant, ncmp As Integer, ncomp As Integer, rng As Range, strSheetCmpName As String, strTest As String
    Dim SourceRangeColor1 As Long
            
    If Len(strSheetDataName) > 25 Then strSheetDataName = mid$(strSheetDataName, 1, 25)

    peakNum = Workbooks(wb).Sheets("Fit_" + strSheetDataName).Cells(8 + sftfit2, 2).Value
    C1 = Workbooks(wb).Sheets("Fit_" + strSheetDataName).Range(Cells(1, 5), Cells(19 + sftfit2, 4 + peakNum))
    C2 = Workbooks(wb).Sheets("Fit_" + strSheetDataName).Range(Cells(1, 1), Cells(1, 3))
            
    strSheetAnaName = "Ana_" + strSheetDataName
    strSheetFitName = "Fit_" + strSheetDataName
    strSheetGraphName = "Graph_" + strSheetDataName
    strSheetCmpName = "Cmp_" + strSheetDataName

    If ExistSheet(strSheetAnaName) Then
        Application.DisplayAlerts = False
        Worksheets(strSheetAnaName).Delete
        Application.DisplayAlerts = True
    End If
        
    Worksheets.Add().Name = strSheetAnaName
    Set sheetAna = Worksheets(strSheetAnaName)
    Set sheetFit = Worksheets(strSheetFitName)
    Set sheetGraph = Worksheets(strSheetGraphName)

    If backSlash = "/" Then
        OpenFileName = Select_File_Or_Files_Mac("xlsx")
        Call ScreenOff
    Else
        If mid$(ActiveWorkbook.Path, 1, 1) <> "\" Then
            ChDrive mid$(ActiveWorkbook.Path, 1, 1)
            ChDir ActiveWorkbook.Path
        End If
        OpenFileName = Application.GetOpenFilename(FileFilter:="Excel Files (*.xlsx), *.xlsx", Title:="Please select a file", MultiSelect:=True)
        Call ScreenOff
    End If
    ' GetOpenFilename with MultiSelect:=True can return a bare String instead of
    ' a 1-element array when exactly one file is picked; normalize so IsArray
    ' below doesn't silently treat a valid single-file selection as none.
    If TypeName(OpenFileName) = "String" Then OpenFileName = Array(OpenFileName)

    If IsArray(OpenFileName) Then
        If UBound(OpenFileName) > para / 3 Then
            TimeCheck = MsgBox("Stop a comparison because you select too many files: " & UBound(OpenFileName) & " over the total limit: " & para / 3, vbExclamation)
            Call ScreenOff
            Call GetOut
            If Len(strErr) > 0 Then Call RestoreAppState: Exit Sub
        End If
        
        strAna = "FitAnalysis"
        
        Cells(1, para).Value = "Parameters"
        Cells(2, para).Value = "Spacer"
        Cells(3, para).Value = "# peaks"
        Cells(4, para).Value = "# fit files"
        Cells(2, para + 1).Value = spacer
        Cells(3, para + 1).Value = peakNum
        fitNum = UBound(OpenFileName)
        Cells(4, para + 1).Value = fitNum + 1
        
        C3 = sheetAna.Range(Cells(1, 1), Cells((4 + spacer * 4) + 5 * fitNum, 9 + 2 * peakNum)) ' No check in matching among the peak names.

        C3(3, peakNum + 6) = "Background"      ' G is # of peaks in the main sheet. Peaks over this # do not appear.
        C3(2, peakNum + 9) = "Difference"
        C3(2, 1) = "BE"
        C3(2 + (spacer + fitNum), 1) = "T.I.Area"
        C3(3 + (spacer + fitNum), peakNum + 6) = "Total peak area"
        numData = sheetFit.Cells(5, 101).Value
        C3(2 + (spacer + fitNum), peakNum + 9) = "T.I.Area ratio"
        
        C3(2 + (spacer + fitNum) * 2, 1) = "S.I.Area"
        C3(3 + (spacer + fitNum) * 2, peakNum + 6) = "Summation"               ' you can choose
        C3(2 + (spacer + fitNum) * 2, peakNum + 9) = "S.I.Area ratio"            ' normalized by summation
        C3(3 + (spacer + fitNum) * 2, 2 * peakNum + 9) = "Total ratio"
        
        C3(2 + (spacer + fitNum) * 3, 1) = "N.I.Area"
        C3(3 + (spacer + fitNum) * 3, peakNum + 6) = "Summation"               ' you can choose
        C3(2 + (spacer + fitNum) * 3, peakNum + 9) = "N.I.Area ratio"            ' normalized by summation
        C3(3 + (spacer + fitNum) * 3, 2 * peakNum + 9) = "Total ratio"
        
        C3(2 + (spacer + fitNum) * 4, 1) = "FWHM"
        C3(3 + (spacer + fitNum) * 4, peakNum + 6) = "Average"
        
        For iCol = 0 To peakNum - 1
            C3(3, iCol + 5) = C1(1, iCol + 1)                                 ' Peak #1
            C3(4, iCol + 5) = C1(2, iCol + 1)                                 ' BE
            C3(3 + (spacer + fitNum), iCol + 5) = C1(1, iCol + 1)         ' Peak #2
            C3(3 + (spacer + fitNum) * 2, iCol + 5) = C1(1, iCol + 1)     ' Peak #3
            C3(3 + (spacer + fitNum) * 3, iCol + 5) = C1(1, iCol + 1)     ' Peak #4
            C3(3 + (spacer + fitNum) * 2, iCol + 9 + peakNum) = C1(1, iCol + 1) ' Peak #3 for ratio
            C3(3 + (spacer + fitNum) * 3, iCol + 9 + peakNum) = C1(1, iCol + 1) ' Peak #4 for ratio
            
            If C1(16 + sftfit2, iCol + 1) > 0 Then
                C3(4 + (spacer + fitNum), iCol + 5) = C1(16 + sftfit2, iCol + 1)      ' T.I.Area
                C3(4 + (spacer + fitNum) * 2, iCol + 5) = C1(17 + sftfit2, iCol + 1)  ' S.I.Area
                C3(4 + (spacer + fitNum) * 3, iCol + 5) = C1(18 + sftfit2, iCol + 1)  ' N.I.Area
            Else
                C3(4 + (spacer + fitNum), iCol + 5) = C1(10 + sftfit2, iCol + 1)      ' P.Area
                C3(4 + (spacer + fitNum) * 2, iCol + 5) = C1(11 + sftfit2, iCol + 1)  ' S.Area
                C3(4 + (spacer + fitNum) * 3, iCol + 5) = C1(12 + sftfit2, iCol + 1)  ' N.Area
            End If

            C3(3 + (spacer + fitNum) * 4, iCol + 5) = C1(1, iCol + 1)     ' Peak #5
            C3(4 + (spacer + fitNum) * 4, iCol + 5) = C1(4, iCol + 1)     ' FWHM
        Next

        For n = 0 To 4      ' n represents # of parameters to be summarized
            C3(3 + (spacer + fitNum) * n, 1) = "File"
            C3(3 + (spacer + fitNum) * n, 2) = "Sheet"
            C3(3 + (spacer + fitNum) * n, 4) = "# peaks"
            C3(4 + (spacer + fitNum) * n, 4) = sheetFit.Cells(8 + sftfit2, 2).Value
            C3(4 + (spacer + fitNum) * n, 1) = wb                  ' File name
            C3(4 + (spacer + fitNum) * n, 2) = strSheetFitName    ' Sheet name
            Range(Cells(3 + (spacer + fitNum) * n, 5), Cells(3 + (spacer + fitNum) * n, 4 + peakNum)).Interior.ColorIndex = 38
            Cells(3 + (spacer + fitNum) * n, 1).Interior.ColorIndex = 3
            Range(Cells(3 + (spacer + fitNum) * n, 2), Cells(3 + (spacer + fitNum) * n, 3)).Interior.ColorIndex = 4
            Cells(3 + (spacer + fitNum) * n, 4).Interior.ColorIndex = 33
            Range(Cells(3 + (spacer + fitNum) * n, peakNum + 6), Cells(3 + (spacer + fitNum) * n, peakNum + 7)).Interior.ColorIndex = 6
            Range(Cells(2 + (spacer + fitNum) * n, peakNum + 9), Cells(2 + (spacer + fitNum) * n, peakNum + 10)).Interior.ColorIndex = 8
        Next

        Cells(3 + (spacer + fitNum) * 2, 2 * peakNum + 9).Interior.ColorIndex = 26
        Cells(3 + (spacer + fitNum) * 3, 2 * peakNum + 9).Interior.ColorIndex = 26
        Range(Cells(3 + (spacer + fitNum) * 2, peakNum + 9), Cells(3 + (spacer + fitNum) * 2, 2 * peakNum + 8)).Interior.ColorIndex = 38
        Range(Cells(3 + (spacer + fitNum) * 3, peakNum + 9), Cells(3 + (spacer + fitNum) * 3, 2 * peakNum + 8)).Interior.ColorIndex = 38
        
        For n = 0 To 2
            C3(4, peakNum + 6 + n) = C2(1, 1 + n)                                   ' BG
        Next

        Results = "0," & strl(1) & "," & strl(2) & "," & strl(3) & ",,,"
        ncomp = 0
        cmp = 0     ' position of compared data to be added should be 0
        fcmp = C3   ' peak parameters from the base file, next to be added form the selected files
        
        Call EachComp(OpenFileName, strAna, fcmp, sBG, cmp, ncmp, ncomp)       ' Copy fitting parameters in each Fit sheet
        
        C3 = fcmp
        sheetAna.Activate
        sheetAna.Range(Cells(1, 1), Cells((4 + spacer * 4) + 5 * fitNum, 9 + 2 * peakNum)) = C3
        
        For n = 0 To fitNum - graphexist
            Cells(4 + n + spacer + fitNum, peakNum + 6).FormulaR1C1 = "=Sum(RC5:RC" & (peakNum + 4) & ")"                      ' Total P.Area
            Cells(4 + n + 2 * (spacer + fitNum), peakNum + 6).FormulaR1C1 = "=Sum(RC5:RC" & (peakNum + 4) & ")"                     ' Total S.Area
            Cells(4 + n + 3 * (spacer + fitNum), peakNum + 6).FormulaR1C1 = "=Sum(RC5:RC" & (peakNum + 4) & ")"                     ' Total N.Area
            Cells(4 + n + 4 * (spacer + fitNum), peakNum + 6).FormulaR1C1 = "=Average(RC5:RC" & (peakNum + 4) & ")"                 ' Avg FHHM
            For p = 0 To peakNum - 2
                Cells(4 + n, peakNum + 9 + p).FormulaR1C1 = "=(RC" & (6 + p) & " - RC" & (5 + p) & ")"                            ' Difference
                Cells(4 + n + spacer + fitNum, peakNum + 9 + p).FormulaR1C1 = "=(RC" & (5 + p) & " / RC" & (6 + p) & ")"    ' P.Area ratio
            Next
            
            For p = 0 To peakNum - 1
                Cells(4 + n + 2 * (spacer + fitNum), peakNum + 9 + p).FormulaR1C1 = "=(100 * RC" & (5 + p) & "/RC" & (peakNum + 6) & ")"  ' S.Area ratio
            Next
            
            Cells(4 + n + 2 * (spacer + fitNum), 2 * peakNum + 9).FormulaR1C1 = "=Sum(RC[" & (-peakNum) & "]:RC[-1])"               ' Total S.Area ratio
            
            For p = 0 To peakNum - 1
                Cells(4 + n + 3 * (spacer + fitNum), peakNum + 9 + p).FormulaR1C1 = "=(100 * RC" & (5 + p) & "/RC" & (peakNum + 6) & ")"  ' N.Area ratio
            Next
            
            Cells(4 + n + 3 * (spacer + fitNum), 2 * peakNum + 9).FormulaR1C1 = "=Sum(RC[" & (-peakNum) & "]:RC[-1])"               ' Total N.Area ratio
        Next
        
        For n = 0 To 4
            If n > 0 Then
                For k = 0 To peakNum - 1
                    Cells(3 + (spacer + fitNum) * n, k + 5).FormulaR1C1 = "=R3C" & (k + 5) & ""
                Next
            End If
            
            Set dataBGraph = Range(Cells(4 + (spacer + fitNum) * n, 5), Cells(4 + (spacer + fitNum) * n, 5).Offset(fitNum, Cells(4 + (spacer + fitNum) * n, 4) - 1))
            
            Call AddEmbeddedChart(strSheetAnaName)
            ActiveChart.ChartType = xlLineMarkers
            ActiveChart.SetSourceData Source:=dataBGraph, PlotBy:=xlColumns
            
            For k = 1 To peakNum
                If IsEmpty(Cells(3, 4 + k).Value) = True Then
                Else
                    ActiveChart.SeriesCollection(k).Name = "='" & ActiveSheet.Name & "'!R3C" & (4 + k) & ""  ' Cells(3, 4 + k).Value
                    ActiveChart.SeriesCollection(k).AxisGroup = 1
                End If
            Next
            
            If Cells(4 + (spacer + fitNum) * n, 4).Value > 1 And n < 2 Then
                For k = 1 To peakNum - 1
                    Set dataKGraph = Range(Cells(4 + (spacer + fitNum) * n, peakNum + 9 + k - 1), Cells(4 + (spacer + fitNum) * n + fitNum, peakNum + 9 + k - 1))
                    ActiveChart.SeriesCollection.NewSeries
                    With ActiveChart.SeriesCollection(ActiveChart.SeriesCollection.Count)
                        
                        .ChartType = xlColumnClustered
                        .Values = dataKGraph
                        If n = 0 Then
                            Cells(3, peakNum + 8 + k).FormulaR1C1 = "=R3C" & (5 + k) & " & ""-"" & R3C" & (4 + k) & ""
                            Cells(3, peakNum + 8 + k).Interior.ColorIndex = 38
                            .Name = "='" & ActiveSheet.Name & "'!R3C" & (peakNum + 8 + k) & ""             'Cells(3, 5 + k).Value + "-" + Cells(3, 4 + k).Value
                        ElseIf n = 1 Then
                            Cells((3 + (spacer + fitNum) * n), peakNum + 8 + k).FormulaR1C1 = "=R3C" & (4 + k) & " & ""/"" & R3C" & (5 + k) & ""
                            Cells((3 + (spacer + fitNum) * n), peakNum + 8 + k).Interior.ColorIndex = 38
                            .Name = "='" & ActiveSheet.Name & "'!R" & (3 + (spacer + fitNum) * n) & "C" & (peakNum + 8 + k) & ""            'Cells(3, 4 + k).Value + "/" + Cells(3, 5 + k).Value
                        End If
                        
                        .AxisGroup = 2
                    End With
                Next
            ElseIf Cells(4 + (spacer + fitNum) * n, 4).Value > 0 And n >= 2 And n <= 3 Then
                For k = 1 To peakNum
                    Set dataKGraph = Range(Cells(4 + (spacer + fitNum) * n, peakNum + 9 + k - 1), Cells(4 + (spacer + fitNum) * n + fitNum, peakNum + 9 + k - 1))
                    ActiveChart.SeriesCollection.NewSeries
                    With ActiveChart.SeriesCollection(ActiveChart.SeriesCollection.Count)
                        .ChartType = xlAreaStacked100
                        Cells((3 + (spacer + fitNum) * n), peakNum + 8 + k).FormulaR1C1 = "= ""Rto_"" & R3C" & (4 + k) & ""
                        .Name = "='" & ActiveSheet.Name & "'!R" & (3 + (spacer + fitNum) * n) & "C" & (peakNum + 8 + k) & ""   'Cells(3, 4 + k).Value
                        .Values = dataKGraph
                        .AxisGroup = 2
                    End With
                Next
            End If
            
            With ActiveChart.Axes(xlCategory, xlPrimary)
                .HasTitle = True
                .AxisTitle.Text = "Samples"
                .AxisTitle.Font.Size = 12
                .AxisTitle.Font.Bold = False
            End With

            With ActiveChart.Axes(xlValue, xlPrimary)
                .HasTitle = True
                If n = 0 Then
                    .AxisTitle.Text = "Binding energy (eV)"
                ElseIf n = 1 Then
                    .AxisTitle.Text = "T.I. Area"
                ElseIf n = 2 Then
                    .AxisTitle.Text = "S.I. Area"
                ElseIf n = 3 Then
                    .AxisTitle.Text = "N.I. Area"
                ElseIf n = 4 Then
                    .AxisTitle.Text = "FWHM (eV)"
                End If
                .AxisTitle.Font.Size = 12
                .AxisTitle.Font.Bold = False
            End With
            
            If n < 3 And peakNum > 1 Then
                With ActiveChart.Axes(xlValue, xlSecondary)
                    .HasTitle = True
                    If n = 0 Then
                        .AxisTitle.Text = "Difference (eV)"
                    ElseIf n = 1 Then
                        .AxisTitle.Text = "Ratio (peak-to-peak)"
                    ElseIf n = 2 Then
                        .AxisTitle.Text = "Ratio (%)"
                    End If
                    .AxisTitle.Font.Size = 12
                    .AxisTitle.Font.Bold = False
                End With
            End If
        
            With ActiveSheet.ChartObjects(1 + n)
                .Top = 20 + (500 / (windowSize * 2)) * n
                .Left = 200 * 5
                .Width = (550 * windowRatio) / (windowSize * 2)
                .Height = 500 / (windowSize * 2)
                
                With .Chart.Legend
                    .Position = xlLegendPositionRight
                    .IncludeInLayout = True
                    .Left = (850 / (windowSize * 2))
                    .Top = (50 / (windowSize * 2))
                    With .Format.Fill
                        .Visible = msoTrue
                        .ForeColor.RGB = RGB(255, 255, 255)
                        .ForeColor.TintAndShade = 0.1
                    End With
                End With
                With .Chart
                    .PlotArea.Width = (((550 * windowRatio) - 100) / (windowSize * 2))
                    .ChartArea.Border.LineStyle = 0
                End With
            End With
        Next
        
        Cells(1, 1).Select
        strSheetAnaName = strSheetCmpName
        
        If ExistSheet(strSheetAnaName) Then
            Application.DisplayAlerts = False
            Worksheets(strSheetAnaName).Delete
            Application.DisplayAlerts = True
        End If
            
        Worksheets.Add().Name = strSheetAnaName
        Set sheetAna = Worksheets(strSheetAnaName)
        sheetFit.Activate
        numData = sheetFit.Cells(5, 101).Value
        imax = numData + 10
        
        C1 = sheetFit.Range(Cells(20 + sftfit, 1), Cells(20 + sftfit + numData, 1))    ' tmp
        C2 = sheetFit.Range(Cells(20 + sftfit, 4), Cells(20 + sftfit + numData, 4))     ' en

        sheetAna.Activate
        sheetAna.Range(Cells(10, 1), Cells(10 + numData, 1)) = C1
        If StrComp(mid$(Cells(10, 1), 1, 2), "PE", 1) = 0 Then
            sheetAna.Range(Cells(10, 2), Cells(10 + numData, 2)) = C2
        Else
            sheetAna.Range(Cells(10, 3), Cells(10 + numData, 3)) = C2
        End If
        
        sheetGraph.Activate

        If IsEmpty(Cells(51, para + 10)) = False Then
            If Cells(42, para + 12) >= (Cells(43, para + 12) + Cells(42, para + 12)) Then
                sheetGraph.Range(Cells(40, para + 9), Cells((50 + Cells(42, para + 12).Value), para + 30)).Copy Destination:=sheetAna.Cells(40, para + 9)
            Else
                sheetGraph.Range(Cells(40, para + 9), Cells((50 + Cells(43, para + 12).Value + Cells(42, para + 12).Value), para + 30)).Copy Destination:=sheetAna.Cells(40, para + 9)
            End If
            
            sheetAna.Activate
            sheetAna.Cells(41, para + 10).Value = Application.Min(sheetAna.Range(Cells(11, 3), Cells(10 + numData, 3)))
            sheetAna.Cells(42, para + 10).Value = Application.Max(sheetAna.Range(Cells(11, 3), Cells(10 + numData, 3)))
            sheetAna.Cells(45, para + 10).Value = fitNum
        End If
        
        sheetAna.Activate
        Cells(1, 2).Value = wb
        Cells(9, 1).Value = "Offset/multp"
        Cells(9, 2).Value = 0
        Cells(9, 3).Value = 1
        
        If StrComp(mid$(Cells(10, 1), 1, 2), "BE", 1) = 0 Then
            strl(1) = "Be"
            strl(2) = "Sh"
            strl(3) = "In"
            
            If IsEmpty(Cells(4, 2)) Then
                Cells(4, 1) = "Shift"
                Cells(4, 2) = 0
                Cells(4, 3) = "eV"
                Cells(10, 2) = "Shift"
                Range(Cells(4, 1), Cells(4, 1)).Interior.ColorIndex = 3
                Range(Cells(4, 2), Cells(4, 3)).Interior.ColorIndex = 38
            End If
            
            Cells(11, 2).FormulaR1C1 = "=R4C + RC[-1]"
            Cells(10 + (imax), 2).FormulaR1C1 = "=R4C + R[-" & (imax - 1) & "]C[-1]"
        ElseIf StrComp(mid$(Cells(10, 1), 1, 2), "PE", 1) = 0 Then
            strl(1) = "Pe"
            strl(2) = "Ab"
            strl(3) = "De"
            ' make differentiate function here
            sheetAna.Range(Cells(10, 3), Cells(10 + numData, 3)) = Differ("4", C1, C2)
            
            If IsEmpty(Cells(2, 2)) Then
                Cells(2, 1) = "Shift"
                Cells(2, 2) = 0
                Cells(2, 3) = "eV"
                Cells(3, 1).Value = "Smoothing"
                Cells(3, 2).Value = 4
                Cells(3, 3).Value = "points"
                Cells(10, 2) = "Ab-BG"
                Cells(10, 3) = "De"
                Range(Cells(2, 1), Cells(2, 1)).Interior.ColorIndex = 3
                Range(Cells(2, 2), Cells(2, 3)).Interior.ColorIndex = 38
                [A3:A3].Interior.ColorIndex = 44
                [B3:C3].Interior.ColorIndex = 36
            End If
            
            Cells(10 + (imax), 2).FormulaR1C1 = "= (R[-" & (imax - 1) & "]C - R9C) * R9C[1]"
        ElseIf StrComp(mid$(Cells(10, 1), 1, 2), "ME", 1) = 0 Then
            strl(1) = "Po"
            strl(2) = "Sh"
            strl(3) = "Ab"
            
            If IsEmpty(Cells(2, 2)) Then
                Cells(2, 1) = "Shift"
                Cells(2, 2) = 0
                Cells(2, 3) = "a.u."
                Cells(10, 2) = "Shift"
                Range(Cells(2, 1), Cells(2, 1)).Interior.ColorIndex = 3
                Range(Cells(2, 2), Cells(2, 3)).Interior.ColorIndex = 38
            End If
            
            Cells(11, 2).FormulaR1C1 = "=R2C + RC[-1]"
            Cells(10 + (imax), 2).FormulaR1C1 = "=R2C + R[-" & (imax - 1) & "]C[-1]"
        End If
        
        If StrComp(mid$(Cells(10, 1), 1, 2), "PE", 1) = 0 Then
            Cells(10 + (imax), 1).FormulaR1C1 = "=R2C[1] + R[-" & (imax - 1) & "]C"
            Cells(10 + (imax), 3).FormulaR1C1 = "= (R[-" & (imax - 1) & "]C) * R9C"
        Else
            Range(Cells(11, 2), Cells((imax), 2)).FillDown
            Cells(10 + (imax), 1).FormulaR1C1 = "=R[-" & (imax - 1) & "]C"
            Cells(10 + (imax), 3).FormulaR1C1 = "= (R[-" & (imax - 1) & "]C - R9C[-1])*R9C"
        End If
        
        Range(Cells(10 + (imax), 1), Cells((2 * imax) - 1, 1)).FillDown
        Range(Cells(10 + (imax), 2), Cells((2 * imax) - 1, 2)).FillDown
        Range(Cells(10 + (imax), 3), Cells((2 * imax) - 1, 3)).FillDown
        [A9:A9].Interior.ColorIndex = 43
        [B9:C9].Interior.ColorIndex = 35
        If StrComp(mid$(Cells(10, 1), 1, 2), "PE", 1) = 0 Then
            Set dataBGraph = Range(Cells(10 + (imax), 1), Cells((2 * imax) - 1, 2))
        Else
            Set dataBGraph = Range(Cells(10 + (imax), 2), Cells((2 * imax) - 1, 3))
        End If
        
        Call AddEmbeddedChart(strSheetAnaName)
        ActiveChart.ChartType = xlXYScatterLinesNoMarkers 'xlXYScatterSmoothNoMarkers
        ActiveChart.SetSourceData Source:=dataBGraph, PlotBy:=xlColumns
        ActiveChart.SeriesCollection(1).Name = "='" & ActiveSheet.Name & "'!R1C2"   'ActiveWorkbook.Name  '"Fit sub BG" ' added 20160324
        ActiveChart.ChartTitle.Delete
        SourceRangeColor1 = ActiveChart.SeriesCollection(1).Border.Color
        
        With ActiveChart.Axes(xlCategory, xlPrimary)
            If StrComp(strl(1), "Pe", 1) = 0 Then
                .MinimumScale = startEb
                .MaximumScale = endEb
                strl(0) = "Photon energy (eV)"
            ElseIf StrComp(strl(1), "Po", 1) = 0 Then
                .MinimumScale = startEb
                .MaximumScale = endEb
                strl(0) = "Position (a.u.)"
            Else
                .MinimumScale = endEb
                .MaximumScale = startEb
                .ReversePlotOrder = True
                .Crosses = xlMaximum
                strl(0) = "Binding energy (eV)"
            End If
            .HasTitle = True
            .AxisTitle.Text = strl(0)
        End With
        
        With ActiveChart.Axes(xlCategory, xlPrimary)
            .MinorTickMark = xlOutside
            .AxisTitle.Font.Size = 12
            .AxisTitle.Font.Bold = False
            .HasMajorGridlines = True
            .MajorGridlines.Border.LineStyle = xlDot
        End With
        With ActiveChart.Axes(xlValue)
            .HasTitle = True
            .AxisTitle.Text = "Intensity (arb. units)"
            .AxisTitle.Font.Size = 12
            .AxisTitle.Font.Bold = False
            .MajorGridlines.Border.LineStyle = xlDot
            .Crosses = xlMinimum
        End With
    
        With ActiveSheet.ChartObjects(1)
            .Top = 20
            .Left = 200
            .Width = (550 * windowRatio) / windowSize
            .Height = 500 / windowSize
            With .Chart.Legend
                .Position = xlLegendPositionRight
                .IncludeInLayout = True
                .Left = (850 / windowSize)
                .Top = (50 / windowSize)
                With .Format.Fill
                    .Visible = msoTrue
                    .ForeColor.RGB = RGB(255, 255, 255)
                    .ForeColor.TintAndShade = 0.1
                End With
            End With
            With .Chart
                .PlotArea.Width = (((550 * windowRatio) - 40) / windowSize)
                .ChartArea.Border.LineStyle = 0
            End With
        End With
        
        Range(Cells(10, 1), Cells(10, 2)).Interior.Color = SourceRangeColor1
        Range(Cells(9 + (imax), 1), Cells(9 + (imax), 2)).Interior.Color = SourceRangeColor1
        
        strTest = mid$(Cells(1, 2).Value, 1, Len(Cells(1, 2).Value) - 5)
        Cells(8 + (imax), 2).Value = Cells(1, 2).Value
        Cells(9 + (imax), 1).Value = strl(1) + strTest
        Cells(9 + (imax), 2).Value = strl(2) + strTest
        Cells(9 + (imax), 3).Value = strl(3) + strTest
        
        strAna = "FitComp"
        Set sheetGraph = Worksheets(strSheetAnaName)
        Call PlotElem
        Call PlotChem
        Results = "0," & strl(1) & "," & strl(2) & "," & strl(3) & ",,,"
        
        Call EachComp(OpenFileName, strAna, fcmp, sBG, cmp, ncmp, ncomp)       ' Copy BG-substracted data in each Fit sheets.
        
        sheetAna.Activate
    Else
        TimeCheck = "stop"
    End If
    
    Call GetOut
End Sub

Sub SheetCheckGenerator()    ' Check scan grating data
    Dim C1 As Variant, C2 As Variant, C3 As Variant, dataCheck As Range, dataIntCheck As Range, strSheetCheckName As String, sheetCheck As Worksheet
    
    Worksheets.Add().Name = strSheetCheckName
    Set sheetCheck = Worksheets(strSheetCheckName)

    Cells(1, 1).Value = "X"
    Cells(1, 2).Value = "Y"
    Cells(1, 3).Value = "Norm"
    
    Set dataCheck = Range(Cells(2, 1), Cells(1 + numData, 2))
    Set dataIntCheck = Range(Cells(2, 3), Cells(1 + numData, 3))
        
    Call AddEmbeddedChart(strSheetCheckName)
    ActiveChart.ChartType = xlXYScatterLinesNoMarkers
    ActiveChart.SetSourceData Source:=dataCheck, PlotBy:=xlColumns
    ActiveChart.SeriesCollection(1).Border.ColorIndex = 41
    ActiveChart.SeriesCollection(1).Name = Cells(1, 2).Value
    ActiveChart.ChartTitle.Delete
    
    ActiveChart.SeriesCollection.NewSeries
    With ActiveChart.SeriesCollection(2)
        .XValues = dataIntCheck.Offset(0, -2)
        .Values = dataIntCheck
        .AxisGroup = xlSecondary
        .Border.ColorIndex = 4
        .Name = Cells(1, 3).Value
    End With
    
    With ActiveSheet.ChartObjects(1)
        .Top = 20
        .Left = 200
        .Width = (550 * windowRatio) / windowSize
        .Height = 500 / windowSize
        .Chart.Legend.Delete
    End With

    With ActiveChart.Axes(xlCategory, xlPrimary)
        .MinorTickMark = xlOutside
        .MinimumScale = startEb
        .MaximumScale = endEb
        .HasTitle = True
        .AxisTitle.Text = strl(0)
        .AxisTitle.Font.Size = 12
        .AxisTitle.Font.Bold = False
        .HasMajorGridlines = True
        .MajorGridlines.Border.LineStyle = xlDot
    End With
    With ActiveChart.Axes(xlValue, xlPrimary)
        .HasTitle = True
        .AxisTitle.Text = "Intensity (arb. unit)"
        .AxisTitle.Font.Size = 12
        .AxisTitle.Font.Bold = False
        .MajorGridlines.Border.LineStyle = xlDot
        .MinimumScale = 0
    End With
    With ActiveChart.Axes(xlValue, xlSecondary)
        .HasTitle = True
        .AxisTitle.Text = "Nomalized factor (arb.unit)"
        .AxisTitle.Font.Size = 12
        .AxisTitle.Font.Bold = False
    End With
    
    Cells(1, 2).Interior.Color = ActiveChart.SeriesCollection(1).Border.Color
    Cells(1, 3).Interior.Color = ActiveChart.SeriesCollection(2).Border.Color
    
    Cells(1, 1).Select
    
    sheetGraph.Activate
End Sub

Sub FitInitial()
    Dim C1 As Variant, mySeries As Series, myChartOBJ As ChartObject
    
    If StrComp(strl(1), "Pe", 1) = 0 Then
        Worksheets(strSheetGraphName).Activate
        Set sheetGraph = Worksheets(strSheetGraphName)
        numData = Cells(41, para + 12).Value
        Gnum = Cells(45, para + 12).Value
        Set dataBGraph = Range(Cells(20 + numData, 1), Cells(20 + numData, 1).Offset(numData - 1, 1))
        Set dataKeGraph = Range(Cells(20 + numData, 1), Cells(20 + numData, 1).Offset(numData - 1, 0))
        Call scalecheck
        If StrComp(strl(1), "Pe", 1) = 0 Then
            Cells(10, 3).Value = "De"
        End If
        If ExistSheet(strSheetFitName) Then
            Application.DisplayAlerts = False
            Worksheets(strSheetFitName).Delete
            Application.DisplayAlerts = True
        End If
    ElseIf StrComp(strl(3), "De", 1) = 0 Then
        If ExistSheet(strSheetFitName) Then
            Application.DisplayAlerts = False
            Worksheets(strSheetFitName).Delete
            Application.DisplayAlerts = True
        End If
        Call GetOut
        Call RestoreAppState: Exit Sub
    Else
        Worksheets(strSheetGraphName).Activate
        Set sheetGraph = Worksheets(strSheetGraphName)
        numData = Cells(41, para + 12).Value
        Gnum = Cells(45, para + 12).Value
        Set dataBGraph = Range(Cells(20 + numData, 2), Cells(20 + numData, 2).Offset(numData - 1, 1))
        Set dataKeGraph = Range(Cells(20 + numData, 1), Cells(20 + numData, 1).Offset(numData - 1, 0))
        Call scalecheck
        If StrComp(strl(1), "Po", 1) = 0 Then
            Cells(10, 3).Value = "Ab"
        Else
            Cells(10, 3).Value = "In"
        End If
        If ExistSheet(strSheetFitName) Then
            Application.DisplayAlerts = False
            Worksheets(strSheetFitName).Delete
            Application.DisplayAlerts = True
        End If
    End If
    
    Worksheets.Add().Name = strSheetFitName
    Set sheetFit = Worksheets(strSheetFitName)
    
    Call descriptFit
    
    C1 = dataBGraph
    
    If sheetGraph.Cells(7, 2).Value >= 0.01 Then
        For n = 1 To numData
            C1(n, 1) = Round(C1(n, 1), 3)   ' This makes round en off to third decimal places.
        Next
    End If
    
    Range(Cells(21 + sftfit, 1), Cells((numData + 20 + sftfit), 2)).Value = C1
    Set dataBGraph = Range(Cells(21 + sftfit, 1), Cells((numData + 20 + sftfit), 2))
    Set dataKGraph = Range(Cells(21 + sftfit, 1), Cells((numData + 20 + sftfit), 1))
    Set dataKeGraph = Range(Cells(11, 103), Cells(15, 104))
    
    If StrComp(strl(1), "Pe", 1) = 0 Or StrComp(strl(1), "Po", 1) = 0 Then
        Cells(11 + sftfit2, 2).Value = Cells(21 + sftfit, 1).Value
        Cells(12 + sftfit2, 2).Value = Cells(numData + 20 + sftfit, 1).Value
    Else
        Cells(11 + sftfit2, 2).Value = Cells(numData + 20 + sftfit, 1).Value
        Cells(12 + sftfit2, 2).Value = Cells(21 + sftfit, 1).Value
    End If
    
    'Charts.Add
    Call AddEmbeddedChart(strSheetFitName, True)
    
    If Abs(startEb - endEb) < fitLimit Then
        ActiveChart.ChartType = xlXYScatter
    Else
        ActiveChart.ChartType = xlXYScatterLinesNoMarkers
    End If
    ActiveChart.SetSourceData Source:=dataBGraph, PlotBy:=xlColumns
    ActiveChart.SeriesCollection(1).Name = "='" & ActiveSheet.Name & "'!R" & (20 + sftfit) & "C2"

    ' new Errorplot
    
    'Charts.Add
    Call AddEmbeddedChart(strSheetFitName, True)
    If Abs(startEb - endEb) < fitLimit Then
        ActiveChart.ChartType = xlXYScatter
    Else
        ActiveChart.ChartType = xlXYScatterLinesNoMarkers
    End If
    
    ActiveChart.SeriesCollection.NewSeries
    
    With ActiveChart.SeriesCollection(1)
        .Name = "='" & ActiveSheet.Name & "'!R" & (20 + sftfit) & "C4" ' In-BG
        .XValues = dataKGraph
        .Values = dataKGraph.Offset(, 3)
        .AxisGroup = xlPrimary
        .MarkerStyle = 8
        .MarkerSize = 7
        .MarkerForegroundColorIndex = 25    '16
        .MarkerBackgroundColorIndex = xlNone
    End With
    
    k = ActiveChart.SeriesCollection.Count
    For n = k To 2 Step -1
        ActiveChart.SeriesCollection(n).Delete
    Next
    
    For Each myChartOBJ In ActiveSheet.ChartObjects
        With myChartOBJ
            .Top = 20
            .Left = 500
            .Width = (550 * windowRatio) / windowSize
            .Height = 500 / windowSize
            '.Chart.Legend.Delete
            '.Chart.HasTitle = False
        End With

        With myChartOBJ.Chart.Axes(xlCategory, xlPrimary)
            .MinorTickMark = xlOutside
            .HasTitle = True
            If strl(1) = "Pe" Then
                .AxisTitle.Text = "Photon energy (eV)"
                .MinimumScale = startEb
                .MaximumScale = endEb
                .ReversePlotOrder = False
                .Crosses = xlMinimum
            ElseIf strl(1) = "Po" Then
                .AxisTitle.Text = "Position (a.u.)"
                .MinimumScale = startEb
                .MaximumScale = endEb
                .ReversePlotOrder = False
                .Crosses = xlMinimum
            Else
                .AxisTitle.Text = "Binding energy (eV)"
                .MinimumScale = endEb
                .MaximumScale = startEb
                .ReversePlotOrder = True
                .Crosses = xlMaximum
            End If
            
            .AxisTitle.Font.Size = 12
            .AxisTitle.Font.Bold = False
            .HasMajorGridlines = True
            If numMajorUnit <> 0 Then
                .MajorUnit = numMajorUnit
            Else
                .MinimumScaleIsAuto = True
                .MaximumScaleIsAuto = True
            End If
            .MajorGridlines.Border.LineStyle = xlDot
        End With
        
        With myChartOBJ.Chart.Axes(xlValue, xlPrimary)
            .HasTitle = True
            .AxisTitle.Text = "Intensity normalized by Ip (arb. units)"
            .AxisTitle.Font.Size = 12
            .AxisTitle.Font.Bold = False
            .MajorGridlines.Border.LineStyle = xlDot
            .MinimumScale = dblMin - (dblMax - dblMin) * 0.02
            .MaximumScale = dblMax + (dblMax - dblMin) * 0.1
        End With
        With myChartOBJ.Chart
            .ChartArea.Border.LineStyle = 0
        End With
        
        For Each mySeries In myChartOBJ.Chart.SeriesCollection
            mySeries.Format.Line.Weight = 1
            If Abs(startEb - endEb) < fitLimit Then
                mySeries.ChartType = xlXYScatter
                ' new method to make markers behind the lines
                mySeries.Format.Line.Visible = msoTrue
                mySeries.Format.Line.Weight = 0.75
                mySeries.Format.Line.Transparency = 0.99    ' new
                mySeries.Format.Line.ForeColor.RGB = RGB(255, 255, 255) 'white
                ' end new method here
                mySeries.MarkerStyle = 8
                mySeries.MarkerSize = 7
                mySeries.MarkerForegroundColor = RGB(150, 150, 150)
                mySeries.MarkerBackgroundColorIndex = xlNone
            Else
                mySeries.ChartType = xlXYScatterLinesNoMarkers
                mySeries.Border.ColorIndex = 1
                mySeries.Border.Weight = xlThin
                mySeries.Border.LineStyle = xlContinuous
            End If
        Next
    Next
    
    If ActiveSheet.ChartObjects.Count > 1 Then
        With ActiveSheet.ChartObjects(2)
            '.Top = 600 / windowSize
            .Top = 1 * (500 / windowSize) + 20
            .Height = 250 / windowSize
            With .Chart.Axes(xlValue, xlPrimary)
                .AxisTitle.Text = "BG-subtracted intensity (arb. units)"
                .MinimumScaleIsAuto = True
                .MaximumScaleIsAuto = True
            End With
        End With
    End If
    
    ActiveSheet.ChartObjects(2).Activate

    If Abs(startEb - endEb) < fitLimit Then
         With ActiveChart.SeriesCollection(1)
            .MarkerStyle = 8
            .MarkerSize = 5
            .MarkerForegroundColorIndex = xlNone
            .MarkerBackgroundColorIndex = 38    'xlNone
        End With
    Else
        With ActiveChart.SeriesCollection(1)
            .Border.ColorIndex = 1
            .Border.Weight = xlThin
            .Border.LineStyle = xlContinuous
        End With
    End If

    ' new Boxplot
    Call AddEmbeddedChart(strSheetFitName, True)
    ActiveChart.SetSourceData Source:=dataKeGraph, PlotBy:=1
    ActiveChart.ChartType = xlStockOHLC
    
    ActiveChart.SeriesCollection(1).Name = "Q3"
    ActiveChart.SeriesCollection(2).Name = "max"
    ActiveChart.SeriesCollection(3).Name = "min"
    ActiveChart.SeriesCollection(4).Name = "Q1"
    
    ActiveChart.SeriesCollection.NewSeries
    With ActiveChart.SeriesCollection(5)
        .ChartType = xlXYScatter
        .Name = "='" & ActiveSheet.Name & "'!R16C102"
        .XValues = Cells(11, 103)
        .Values = Cells(16, 103)
        .AxisGroup = xlSecondary
        .MarkerStyle = 7
        .MarkerSize = 16
        .MarkerForegroundColorIndex = xlNone    '16
        .MarkerBackgroundColorIndex = 3
    End With
    
    ActiveChart.SeriesCollection.NewSeries
    With ActiveChart.SeriesCollection(6)
        .ChartType = xlXYScatter
        .Name = "='" & ActiveSheet.Name & "'!R13C102"
        .XValues = Cells(11, 103)
        .Values = Cells(13, 103)
        .AxisGroup = xlSecondary
        .MarkerStyle = 7
        .MarkerSize = 16
        .MarkerForegroundColorIndex = xlNone    '16
        .MarkerBackgroundColorIndex = 1
    End With
    
    ActiveChart.SeriesCollection.NewSeries
    With ActiveChart.SeriesCollection(7)
        .ChartType = xlXYScatter
        .Name = "='" & ActiveSheet.Name & "'!R14C102"
        .XValues = Cells(11, 103)
        .Values = Cells(14, 103)
        .AxisGroup = xlSecondary
        .MarkerStyle = 7
        .MarkerSize = 16
        .MarkerForegroundColorIndex = xlNone    '16
        .MarkerBackgroundColorIndex = 1
    End With
    
    ActiveChart.SeriesCollection.NewSeries
    With ActiveChart.SeriesCollection(8)
        .ChartType = xlXYScatter
        .Name = "='" & ActiveSheet.Name & "'!R17C102"
        .XValues = Cells(11, 103)
        .Values = Cells(17, 103)
        .AxisGroup = xlSecondary
        .MarkerStyle = 9
        .MarkerSize = 16
        .MarkerForegroundColorIndex = 1    '16
        .MarkerBackgroundColorIndex = xlNone
    End With
    
    ActiveChart.SeriesCollection.NewSeries
    With ActiveChart.SeriesCollection(9)
        .ChartType = xlXYScatter
        .Name = "='" & ActiveSheet.Name & "'!R18C102"
        .XValues = Cells(11, 103)
        .Values = Cells(18, 103)
        .AxisGroup = xlSecondary
        .MarkerStyle = 8
        .MarkerSize = 16
        .MarkerForegroundColorIndex = 1    '16
        .MarkerBackgroundColorIndex = xlNone
    End With
    
    ActiveChart.SeriesCollection.NewSeries
    With ActiveChart.SeriesCollection(10)
        .ChartType = xlXYScatter
        .Name = "='" & ActiveSheet.Name & "'!R19C102"
        .XValues = Cells(11, 103)
        .Values = Cells(19, 103)
        .AxisGroup = xlSecondary
        .MarkerStyle = 8
        .MarkerSize = 16
        .MarkerForegroundColorIndex = 1    '16
        .MarkerBackgroundColorIndex = xlNone
    End With
    
    Range(Cells(11, 104), Cells(16, 104)).Delete

    With ActiveSheet.ChartObjects(3)
        .Top = 1 * (500 / windowSize) + 20
        .Height = 250 / windowSize
        .Left = 500 + (550 * windowRatio) / windowSize
        .Width = (50 * windowRatio) / windowSize
        .Chart.Legend.Delete
        .Chart.ChartArea.Border.LineStyle = 0
        .Chart.HasTitle = False
        .Chart.ChartGroups(1).HiLoLines.Border.ColorIndex = 1
        .Chart.ChartGroups(1).HiLoLines.Format.Line.Weight = 2
        .Chart.ChartGroups(1).DownBars.Border.ColorIndex = 1
        .Chart.ChartGroups(1).DownBars.Interior.ColorIndex = 6
        .Chart.ChartGroups(1).DownBars.Format.Line.Weight = 2
        '.Chart.Axes(xlCategory).Delete
        With .Chart.Axes(xlCategory)
            .HasTitle = True
            .AxisTitle.Text = "Boxplot"
            .TickLabelPosition = xlNone
            .AxisTitle.Font.Size = 12
            .AxisTitle.Font.Bold = False
            .MajorGridlines.Border.LineStyle = xlDot
        End With
        With .Chart.Axes(xlValue, xlSecondary)
            .MinimumScale = ActiveChart.Axes(xlValue, xlPrimary).MinimumScale
            .MaximumScale = ActiveChart.Axes(xlValue, xlPrimary).MaximumScale
            .Delete
        End With
    End With
    
    For Each myChartOBJ In ActiveSheet.ChartObjects
        With myChartOBJ
            .Chart.HasLegend = False
            .Chart.HasTitle = False
        End With
    Next
    
    Call GetOutFit
End Sub

Sub FitInitialGuess()
    Dim obchk As String, obchk2 As String, dbltchk As Single, dblt As Integer, C1 As Variant, C2 As Variant, C3 As Variant
    
    dblt = 0
    dbltchk = 0
    sheetGraph.Activate
    
    numXPSFactors = Cells(43, para + 12).Value
    C1 = Range(Cells(51, para + 10), Cells((51 + numXPSFactors), para + 12)) ' peak name and BE
    C2 = Range(Cells(51, para + 16), Cells((51 + numXPSFactors), para + 19)) ' Amp and sensitivity
    sheetFit.Activate
    C3 = Range(Cells(1, 5), Cells(15 + sftfit2 + 3, (numXPSFactors + 5)))
    
    For n = numXPSFactors To 1 Step -1
        If StrComp(strl(1), "Pe", 1) = 0 Or StrComp(strl(1), "Po", 1) = 0 Then
            If C1(n, 3) > Cells(startR, 1).Value And C1(n, 3) < Cells(endR, 1).Value Then
                j = j + 1
                C3(1, j) = C1(n, 2)
                
                If Len(C1(n, 2)) - Len(C1(n, 1)) > 2 Then
                    obchk = mid$(C1(n, 2), Len(C1(n, 1)) + 2, 2)
                    If StrComp(obchk, "p3", 1) = 0 Then
                        dbltchk = C1(n, 3)
                        obchk2 = obchk
                        dblt = j
                    ElseIf StrComp(obchk2, "p3", 1) = 0 And StrComp(obchk, "p1", 1) = 0 Then
                        C3(19, dblt) = "(2;"
                        C3(19, j) = "1)"
                        C3(20, dblt) = "["
                        If dbltchk <= C1(n, 3) Then
                            dbltchk = C1(n, 3) - dbltchk
                            C3(20, j) = dbltchk & "]"
                        Else
                            dbltchk = dbltchk - C1(n, 3)
                            C3(20, j) = "n" & dbltchk & "]"
                        End If
                        dbltchk = 0
                        obchk2 = vbNullString
                    ElseIf StrComp(obchk, "d5", 1) = 0 Then
                        dbltchk = C1(n, 3)
                        obchk2 = obchk
                        dblt = j
                    ElseIf StrComp(obchk2, "d5", 1) = 0 And StrComp(obchk, "d3", 1) = 0 Then
                        C3(19, dblt) = "(3;"
                        C3(19, j) = "2)"
                        C3(20, dblt) = "["
                        If dbltchk <= C1(n, 3) Then
                            dbltchk = C1(n, 3) - dbltchk
                            C3(20, j) = dbltchk & "]"
                        Else
                            dbltchk = dbltchk - C1(n, 3)
                            C3(20, j) = "n" & dbltchk & "]"
                        End If
                        dbltchk = 0
                        obchk2 = vbNullString
                    ElseIf StrComp(obchk, "f7", 1) = 0 Then
                        dbltchk = C1(n, 3)
                        obchk2 = obchk
                        dblt = j
                    ElseIf StrComp(obchk2, "f7", 1) = 0 And StrComp(obchk, "f5", 1) = 0 Then
                        C3(19, dblt) = "(4;"
                        C3(19, j) = "3)"
                        C3(20, dblt) = "["
                        If dbltchk <= C1(n, 3) Then
                            dbltchk = C1(n, 3) - dbltchk
                            C3(20, j) = dbltchk & "]"
                        Else
                            dbltchk = dbltchk - C1(n, 3)
                            C3(20, j) = "n" & dbltchk & "]"
                        End If
                        dbltchk = 0
                        obchk2 = vbNullString
                    ElseIf dbltchk <> 0 And obchk2 <> vbNullString Then
                        C3(19, dblt) = vbNullString
                        C3(20, dblt) = vbNullString
                        dbltchk = 0
                        obchk2 = vbNullString
                        dblt = 0
                    End If
                End If
                
                C3(2, j) = C1(n, 3)
                C3(6, j) = C2(n, 2) - Cells(2, 101).Value
                C3(9 + sftfit2, j) = C2(n, 1)
                C3(7 + sftfit2, j) = C2(n, 4) ' beta
            End If
        Else
            If C1(n, 3) < Cells(startR, 1).Value And C1(n, 3) > Cells(endR, 1).Value Then
                j = j + 1
                C3(1, j) = C1(n, 2)   ' peak name
                
                If Len(C1(n, 2)) - Len(C1(n, 1)) > 2 Then
                    obchk = mid$(C1(n, 2), Len(C1(n, 1)) + 2, 2)
                    If StrComp(obchk, "p3", 1) = 0 Then
                        dbltchk = C1(n, 3)
                        obchk2 = obchk
                        dblt = j
                    ElseIf StrComp(obchk2, "p3", 1) = 0 And StrComp(obchk, "p1", 1) = 0 Then
                        C3(19, dblt) = "(2;"
                        C3(19, j) = "1)"
                        C3(20, dblt) = "["
                        If dbltchk <= C1(n, 3) Then
                            dbltchk = C1(n, 3) - dbltchk
                            C3(20, j) = dbltchk & "]"
                        Else
                            dbltchk = dbltchk - C1(n, 3)
                            C3(20, j) = "n" & dbltchk & "]"
                        End If
                        dbltchk = 0
                        obchk2 = vbNullString
                    ElseIf StrComp(obchk, "d5", 1) = 0 Then
                        dbltchk = C1(n, 3)
                        obchk2 = obchk
                        dblt = j
                    ElseIf StrComp(obchk2, "d5", 1) = 0 And StrComp(obchk, "d3", 1) = 0 Then
                        C3(19, dblt) = "(3;"
                        C3(19, j) = "2)"
                        C3(20, dblt) = "["
                        If dbltchk <= C1(n, 3) Then
                            dbltchk = C1(n, 3) - dbltchk
                            C3(20, j) = dbltchk & "]"
                        Else
                            dbltchk = dbltchk - C1(n, 3)
                            C3(20, j) = "n" & dbltchk & "]"
                        End If
                        dbltchk = 0
                        obchk2 = vbNullString
                    ElseIf StrComp(obchk, "f7", 1) = 0 Then
                        dbltchk = C1(n, 3)
                        obchk2 = obchk
                        dblt = j
                    ElseIf StrComp(obchk2, "f7", 1) = 0 And StrComp(obchk, "f5", 1) = 0 Then
                        C3(19, dblt) = "(4;"
                        C3(19, j) = "3)"
                        C3(20, dblt) = "["
                        If dbltchk <= C1(n, 3) Then
                            dbltchk = C1(n, 3) - dbltchk
                            C3(20, j) = dbltchk & "]"
                        Else
                            dbltchk = dbltchk - C1(n, 3)
                            C3(20, j) = "n" & dbltchk & "]"
                        End If
                        dbltchk = 0
                        obchk2 = vbNullString
                    ElseIf dbltchk <> 0 And obchk2 <> vbNullString Then
                        C3(19, dblt) = vbNullString
                        C3(20, dblt) = vbNullString
                        dbltchk = 0
                        obchk2 = vbNullString
                        dblt = 0
                    End If
                End If
                
                C3(2, j) = C1(n, 3)   ' BE
                C3(6, j) = C2(n, 2) - Cells(2, 101).Value      ' Amp.
                C3(9 + sftfit2, j) = C2(n, 1) ' sensitivity
                C3(7 + sftfit2, j) = C2(n, 4) ' beta
            End If
        End If
    Next
    
    Range(Cells(1, 5), Cells(15 + sftfit2 + 3, (numXPSFactors + 5))) = C3

    If j > 0 Then
        Range(Cells(4, 5), Cells(4, (4 + j))) = 2
        Range(Cells(5, 5), Cells(5, (4 + j))) = vbNullString
        Range(Cells(7, 5), Cells(7, (4 + j))) = "Gauss"
        Range(Cells(1, 5), Cells(15 + sftfit2 + 4, (4 + j))).Interior.Color = RGB(178, 235, 242) '34
    ElseIf testMacro = "debug" And j = 0 Then      ' this is for the case if no database found and continue processing
        j = 1
        Range(Cells(4, 5), Cells(4, (4 + j))) = 2
        Range(Cells(5, 5), Cells(5, (4 + j))) = vbNullString
        Range(Cells(7, 5), Cells(7, (4 + j))) = "Gauss"
        Range(Cells(1, 5), Cells(15 + sftfit2 + 4, (4 + j))).Interior.Color = RGB(178, 235, 242) '34
        Cells(1, 5) = "noid"
        Cells(2, 5) = (Cells(11 + sftfit2, 2) + Cells(12 + sftfit2, 2)) / 2
        Cells(6, 5) = (Cells(3, 101) - Cells(2, 101))
        Cells(9 + sftfit2, 5) = 1
    ElseIf Not testMacro = "debug" Then
        TimeCheck = MsgBox("No peak in the range! Would you like to fit a peak anyway?", 4, "Fitting error")
        Call ScreenOff
        If TimeCheck = 6 Then
            j = 1
            Range(Cells(4, 5), Cells(4, (4 + j))) = 2
            Range(Cells(5, 5), Cells(5, (4 + j))) = vbNullString
            Range(Cells(7, 5), Cells(7, (4 + j))) = "Gauss"
            Range(Cells(1, 5), Cells(15 + sftfit2 + 4, (4 + j))).Interior.Color = RGB(178, 235, 242) '34
            Cells(1, 5) = "noid"
            Cells(2, 5) = (Cells(11 + sftfit2, 2) + Cells(12 + sftfit2, 2)) / 2
            Cells(6, 5) = (Cells(3, 101) - Cells(2, 101))
            Cells(9 + sftfit2, 5) = 1
        Else
            TimeCheck = 0
            j = 0
            Cells(8, 101).Value = -1
            Range(Cells(1, 4), Cells(15 + sftfit2 + 4, 55)).ClearContents
            Range(Cells(20 + sftfit, 4), Cells((2 * numData + 22 + sftfit), 55)).ClearContents
            Range(Cells(1, 4), Cells(19 + sftfit2 + 3, 55)).Interior.ColorIndex = xlNone
            Cells(20 + sftfit, 3).Value = "BG"
            strErr = vbNullString
            Call GetOutFit
            strErrX = "skip"
            Call RestoreAppState: Exit Sub
        End If
    End If
    
    Cells(8 + sftfit2, 2).Value = j
    Cells(9, 101).Value = j
End Sub

Sub FitRange(ByRef strCpa As String)
    Dim C1 As Variant, C2 As Variant, rng As Range, numDataN As Integer, myChartOBJ As ChartObject
    
    strSheetGraphName = "Graph_" + strSheetDataName

    If StrComp(mid$(strMode, 8, 5), "range", 1) = 0 Then
        strSheetFitName = ActiveSheet.Name
    Else
        strSheetFitName = "Fit_" + strSheetDataName
    End If
    
    dblMin = Cells(2, 101).Value
    dblMax = Cells(3, 101).Value
    numXPSFactors = Cells(4, 101).Value
    numData = Cells(5, 101).Value
    startEb = Cells(6, 101).Value
    endEb = Cells(7, 101).Value
    cae = Cells(14 + sftfit2, 2).Value
    
    If IsEmpty(Cells(9, 103).Value) Then
        If WorksheetFunction.Round(Cells(12, 101).Value, 1) = 1486.6 Then
            Cells(9, 103).Value = "MultiPak"
        Else
            Cells(9, 103).Value = "Sum"
        End If
    ElseIf LCase(Cells(9, 103).Value) = "multipak" Then
        Cells(9, 103).Value = "MultiPak"
    ElseIf LCase(Cells(9, 103).Value) = "product" Then
        Cells(9, 103).Value = "Product"
    Else
        Cells(9, 103).Value = "Sum"
    End If
    
    pe = Cells(12, 101).Value
    wf = Cells(13, 101).Value
    char = Cells(14, 101).Value
    ns = Cells(10, 101).Value
    
    If StrComp(LCase(Worksheets(strSheetGraphName).Cells(10, 2).Value), "ab", 1) = 0 And StrComp(LCase(Worksheets(strSheetGraphName).Cells(10, 1).Value), "pe", 1) = 0 Then
        strl(1) = "Pe"
    ElseIf StrComp(LCase(Worksheets(strSheetGraphName).Cells(10, 1).Value), "po", 1) = 0 Then
        strl(1) = "Po"
    End If
    
    If Abs(startEb - endEb) > fitLimit Then
        If StrComp(testMacro, "debug", 1) = 0 Then  ' debug mode skip fitting in the specific range.
            TimeCheck = 0
            Call GetOutFit
            strErrX = "skip"
            Call RestoreAppState: Exit Sub
        End If

        ElemD = Application.InputBox(Title:="Specify the fitting range", Prompt:="Input BE energy: 320:350eV", Default:="320:350eV", Type:=2)
        Call ScreenOff

        If ElemD = "False" Or Len(ElemD) = 0 Then
            TimeCheck = 0
            Call GetOutFit
            strErrX = "skip"
            Call RestoreAppState: Exit Sub
        Else
            C1 = Split(ElemD, ":")
            If UBound(C1) > 0 Then
                If IsNumeric(mid$(C1(1), 1, Len(C1(1)) - 2)) = True And StrComp(mid$(ElemD, Len(ElemD) - 1, 2), "eV", 1) = 0 Then
                    If mid$(C1(1), 1, Len(C1(1)) - 2) < startEb And mid$(C1(1), 1, Len(C1(1)) - 2) > endEb Then
                        startEb = mid$(C1(1), 1, Len(C1(1)) - 2)
                    End If
                End If
            Else
                TimeCheck = MsgBox("BE range format is not appropriate!")
                Call ScreenOff
                Call GetOutFit
                strErrX = "skip"
                Call RestoreAppState: Exit Sub
            End If
            
            If IsNumeric(C1(0)) = True Then
                If C1(0) < startEb And C1(0) > endEb Then
                    endEb = C1(0)
                ElseIf C1(0) > startEb Then
                    startEb = C1(0)
                    endEb = mid$(C1(1), 1, Len(C1(1)) - 2)
                End If
            Else
                TimeCheck = MsgBox("BE range format is not appropriate!")
                Call ScreenOff
                Call GetOutFit
                strErrX = "skip"
                Call RestoreAppState: Exit Sub
            End If
            If Abs(startEb - endEb) > fitLimit Then
                TimeCheck = MsgBox("BE range is over limit >" & fitLimit & "!")
                Call ScreenOff
                Call GetOutFit
                strErrX = "skip"
                Call RestoreAppState: Exit Sub
            End If
            
            Dim flag As Boolean
            flag = False
            ElemD = C1(0) & "-" & C1(1)
            For Each sheetFit In Worksheets
                If sheetFit.Name = "Fit_BE" + ElemD Then flag = True
            Next sheetFit
            If flag = True Then
                TimeCheck = MsgBox("The sheet already exists!")
                Call ScreenOff
                Worksheets("Fit_BE" + ElemD).Activate
                Call GetOutFit
                strErrX = "skip"
                Call RestoreAppState: Exit Sub
            End If
            
            Worksheets(strSheetFitName).Copy Before:=Worksheets(strSheetFitName)
            ActiveSheet.Name = "Fit_BE" + ElemD
            strSheetFitName = "Fit_BE" + ElemD
            
            Cells(1, 100).Value = "Source"
            Cells(1, 101).Value = strSheetDataName
            strSheetGraphName = "Graph_" + Cells(1, 101).Value
            Cells(11 + sftfit2, 2).Value = endEb    ' endEb < startEb
            Cells(12 + sftfit2, 2).Value = startEb
            
            If Abs(startEb - endEb) <= 100 And Abs(startEb - endEb) > 50 Then
                numMajorUnit = 4 * windowSize
            ElseIf Abs(startEb - endEb) <= 50 And Abs(startEb - endEb) > 20 Then
                numMajorUnit = 2 * windowSize
            ElseIf Abs(startEb - endEb) > 100 Then
                numMajorUnit = 50 * windowSize
            ElseIf Abs(startEb - endEb) <= 20 And Abs(startEb - endEb) > 1 Then
                numMajorUnit = 1 * windowSize
            ElseIf Abs(startEb - endEb) <= 1 Then
                numMajorUnit = 0
            End If
            
            If numMajorUnit = 0 Then
            ElseIf StrComp(strl(1), "Pe", 1) = 0 Or StrComp(strl(3), "De", 1) = 0 Or StrComp(strl(1), "Po", 1) = 0 Then
                startEb = Application.Floor(startEb, numMajorUnit)
            ElseIf startEb > 0 Then
                startEb = Application.Ceiling(startEb, numMajorUnit)
            Else
                startEb = Application.Floor(startEb, (-1 * numMajorUnit))
            End If
            
            If numMajorUnit = 0 Then
            ElseIf StrComp(strl(1), "Pe", 1) = 0 Or StrComp(strl(3), "De", 1) = 0 Or StrComp(strl(1), "Po", 1) = 0 Then
                endEb = Application.Ceiling(endEb, numMajorUnit)
            ElseIf endEb > 0 Then
                endEb = Application.Floor(endEb, numMajorUnit)
            Else
                endEb = Application.Ceiling(endEb, (-1 * numMajorUnit))
            End If
            
            Cells(6, 101).Value = startEb
            Cells(7, 101).Value = endEb
            Cells(10, 102).Value = "majorUnit"
            Cells(10, 103).Value = numMajorUnit
            If Abs(startEb - endEb) / Abs(Cells(22 + sftfit, 1).Value - Cells(21 + sftfit, 1).Value) < 30 Then
                Cells(10, 101).Value = 3     ' Average # points for Solver around startR and endR points
            ElseIf Abs(startEb - endEb) / Abs(Cells(22 + sftfit, 1).Value - Cells(21 + sftfit, 1).Value) < 60 Then
                Cells(10, 101).Value = 5
            Else
                Cells(10, 101).Value = 10
            End If
            
            If strl(1) = "Pe" Then             ' additional BE step
                Cells(8, 103).Value = Abs(Cells(7, 101).Value - Cells(6, 101).Value) / (4)
                Cells(2, 103).Value = 5       ' max FWHM1 limit
            Else
                Cells(8, 103).Value = Abs(Cells(7, 101).Value - Cells(6, 101).Value) / (20)
            End If
        End If
    End If
    
    If Cells(8 + sftfit2, 2).Value > 29 And Cells(8 + sftfit2, 1).Value = "# peaks" Then
        If testMacro = "debug" Then
            ' Automated/batch run (testMacro is set to "debug" by debugAll) -
            ' don't block waiting for input; auto-continue as if "Yes" was
            ' clicked, matching the same bypass already used a few lines above
            ' for the "No peak in the range!" dialog.
            TimeCheck = 6
        Else
            TimeCheck = MsgBox("# of peaks are over 30! Would you like to continue anyway?", 4, "Fitting suggestion")
            Call ScreenOff
        End If
        If TimeCheck = 6 Then
        Else
            TimeCheck = 0
            j = 0
            Call GetOutFit
            strErrX = "skip"
            Call RestoreAppState: Exit Sub
        End If
    End If
    
    Set sheetGraph = Worksheets(strSheetGraphName)
    Set sheetFit = Worksheets(strSheetFitName)
    
    sheetFit.Activate
    C1 = sheetFit.Range(Cells(21 + sftfit, 1), Cells((numData + 20 + sftfit), 1))

    k = 0
    j = 0
    
    ' v9.07: the fit-range limits (B16/B17 with the default sftfit2) are read
    ' once instead of 2-4 times per data point - nothing in these search
    ' loops writes to them, and a Variant from .Value compares exactly as the
    ' cell's default member did.
    Dim vLoE As Variant, vHiE As Variant
    vLoE = Cells(11 + sftfit2, 2).Value
    vHiE = Cells(12 + sftfit2, 2).Value
    If StrComp(strl(1), "Pe", 1) = 0 Or StrComp(strl(1), "Po", 1) = 0 Then
        For n = 1 To numData - 1
            If vLoE >= C1(n, 1) And vLoE < C1((n + 1), 1) Then
                startR = n + 20 + sftfit
            End If
        Next
        For n = 2 To numData
            If vHiE <= C1(n, 1) And vHiE > C1((n - 1), 1) Then
                endR = n + 20 + sftfit
            End If
        Next
        
        If startR < 1 Or CStr(startR) = vbNullString Then
            startR = 21 + sftfit
            Cells(11 + sftfit2, 2).Value = Cells(21 + sftfit, 1).Value
        End If
        
        If endR > numData + 20 + sftfit Or endR < startR Or CStr(endR) = vbNullString Then
            endR = numData + 20 + sftfit
            Cells(12 + sftfit2, 2).Value = Cells(numData + 20 + sftfit, 1).Value
        End If
        
    Else
        For n = 1 To numData - 1
            If vHiE <= C1(n, 1) And vHiE > C1((n + 1), 1) Then
                startR = n + 20 + sftfit
            End If
        Next
        For n = 2 To numData
            If vLoE >= C1(n, 1) And vLoE < C1((n - 1), 1) Then
                endR = n + 20 + sftfit
            End If
        Next
        
        If startR < 1 Or CStr(startR) = vbNullString Then
            startR = 21 + sftfit
            Cells(12 + sftfit2, 2).Value = Cells(21 + sftfit, 1).Value
        End If
        
        If endR > numData + 20 + sftfit Or endR < startR Or CStr(endR) = vbNullString Then
            endR = numData + 20 + sftfit
            Cells(11 + sftfit2, 2).Value = Cells(numData + 20 + sftfit, 1).Value
        End If
    
    End If
    
    numDataN = endR - startR + 1
    
    C1 = Range(Cells(startR, 2), Cells(endR, 2))    'C
    C2 = Range(Cells(startR, 3), Cells(endR, 3))    'A
    C2(numDataN, 1) = C1(numDataN, 1)
    C2((numDataN - 1), 1) = C1(numDataN, 1)
    
    If IsEmpty(Cells(1, 101).Value) = False Then    ' range > fitLimit eV
        Cells(2, 101).Value = Application.Min(C1)
        Cells(3, 101).Value = Application.Max(C1)
        dblMin = Cells(2, 101).Value - ((Cells(3, 101).Value - Cells(2, 101).Value) / 100)
        dblMax = Cells(3, 101).Value + ((Cells(3, 101).Value - Cells(2, 101).Value) / 10)
        n = 0
        
        For Each myChartOBJ In ActiveSheet.ChartObjects
            n = n + 1
            If n = 1 Then
                With myChartOBJ.Chart.Axes(xlCategory, xlPrimary)
                    .MinimumScale = Cells(7, 101).Value
                    .MaximumScale = Cells(6, 101).Value
                    .MajorUnit = Cells(10, 103).Value
                End With
                With myChartOBJ.Chart.Axes(xlValue)
                    .MinimumScale = dblMin
                    .MaximumScale = dblMax
                End With
            ElseIf n = 2 Then
                With myChartOBJ.Chart.Axes(xlCategory, xlPrimary)
                    .MinimumScale = Cells(7, 101).Value
                    .MaximumScale = Cells(6, 101).Value
                    .MajorUnit = Cells(10, 103).Value
                End With
                Exit For
            End If
        Next
    End If
    
    strBG1 = LCase(mid$(Cells(1, 1).Value, 1, 2))
    strBG2 = LCase(mid$(Cells(1, 2).Value, 1, 2))
    strBG3 = LCase(mid$(Cells(1, 3).Value, 1, 2))

    If strBG1 = LCase(mid$(Cells(20, 101).Value, 1, 2)) And strBG2 = LCase(mid$(Cells(20, 102).Value, 1, 2)) And strBG3 = LCase(mid$(Cells(20, 103).Value, 1, 2)) Then
        If Cells(8, 101).Value <= 0 Then
            strCpa = "initial"
        Else
            strCpa = "repeat"
        End If
    Else
        If Cells(8, 101).Value <= 0 Then
            strCpa = "initial"
        Else
            Cells(8, 101).Value = 0
            strCpa = "repeat"
        End If
        
        If (strBG1 = "er" Or strBG1 = "ar") And (LCase(mid$(Cells(20, 101).Value, 1, 2)) = "er" Or LCase(mid$(Cells(20, 101).Value, 1, 2)) = "ar") Then
            ' in case of ErfBG and ArcTanBG for previous fit, constraint will be the same even though cells(8, 101) = 0
        Else
            Range(Cells(2, 2), Cells(10, 2)).Font.Bold = "False"
        End If
    End If
    
    For Each rng In Range(Cells(2, 3), Cells(7 + sftfit2, 4)).Cells
        If IsNumeric(rng.Value) = False Then
            rng.Value = vbNullString
        End If
    Next
End Sub

Sub FormulaCheck()
    Dim numbra1 As Integer, numbra2 As Integer, numbran1 As Integer, numbran2 As Integer, cnt As Integer
    
    cnt = 0
    
recheckformua1:

    numbra1 = 0
    numbra2 = 0
    
    For n = 5 To (4 + j)
        If Not Cells(14 + sftfit2, n) = vbNullString Then
            If InStr(1, Cells(14 + sftfit2, n), "(", 1) > 0 Then
                numbra1 = numbra1 + 1
                numbran1 = n
            ElseIf InStr(1, Cells(14 + sftfit2, n), ")", 1) > 0 Then
                numbra2 = numbra2 + 1
                numbran2 = n
            End If
        End If
    Next
    
    If numbra1 <> numbra2 Then
        If numbra1 > numbra2 Then
            'Debug.Print "non match (>)"
            Cells(14 + sftfit2, numbran1) = vbNullString
        ElseIf numbra1 < numbra2 Then
            'Debug.Print "non match (<)"
            Cells(14 + sftfit2, numbran2) = vbNullString
        End If
        
        cnt = cnt + 1
        If cnt < 10 Then GoTo recheckformua1
    Else
        'Debug.Print "match (=)"
    End If
    
recheckformua2:

    numbra1 = 0
    numbra2 = 0
    
    For n = 5 To (4 + j)
        If Not Cells(15 + sftfit2, n) = vbNullString Then
            If InStr(1, Cells(15 + sftfit2, n), "[", 1) > 0 Then
                numbra1 = numbra1 + 1
                numbran1 = n
            ElseIf InStr(1, Cells(15 + sftfit2, n), "]", 1) > 0 Then
                numbra2 = numbra2 + 1
                numbran2 = n
            End If
        End If
    Next
    
    If numbra1 <> numbra2 Then
        If numbra1 > numbra2 Then
            'Debug.Print "non match [>]"
            Cells(15 + sftfit2, numbran1) = vbNullString
        ElseIf numbra1 < numbra2 Then
            'Debug.Print "non match [<]"
            Cells(15 + sftfit2, numbran2) = vbNullString
        End If
        
        cnt = cnt + 1
        If cnt < 10 Then GoTo recheckformua2
    Else
        'Debug.Print "match [=]"
    End If
        
End Sub

Sub FitCurve()
    Application.Calculation = xlCalculationManual
    ' Suppress screen redraws for the whole fitting process (BG subs called
    ' below - Shirley/Tougaard/Polynominal/Erf/Arctan/etc., FitEF, FitSigmoid,
    ' FitDoubleSigmoid, FitSAXS, FitUDF - plus the main Resolve: SolverSolve
    ' loop and FitEquations/descriptEndfit's chart rebuilding), not just the
    ' fit sheet's own creation. Skipped in "debug" mode (same convention as
    ' every other ScreenUpdating guard in this file) so stepping through code
    ' still shows live updates. Every exit from this Sub goes through either
    ' RestoreAppState directly or GetOutFit -> GetOut -> RestoreAppState,
    ' which already restores ScreenUpdating/EnableEvents (unless still in
    ' debug mode or screenLockCount > 0 from debugAll's batch loop), so no
    ' matching "turn back on" is needed here.
    ' Every individual BG-fitting Sub's own SolverSolve call below (Shirley*BG,
    ' Polynominal*BG, TougaardBG, ErfBG, TangentArcBG, VictoreenBG, XponetialBG,
    ' FitEF, FitSigmoid, FitDoubleSigmoid, FitSAXS, FitUDF, and GetNormalize's
    ' lcmb/extr fits) used to pass ShowRef:="HideWindow" - passing ANY ShowRef
    ' argument makes Solver write each trial's values to the sheet and force a
    ' screen repaint before invoking that callback, bypassing this ScreenUpdating
    ' guard entirely (a documented Solver quirk, unrelated to the callback's own
    ' logic - even a callback that does nothing but return True/False still
    ' triggers the repaint; renaming it "HideWindow" never changed that). That is
    ' why fitting still visibly redrew the sheet on every Solver trial despite
    ' ScreenUpdating being False here. Those calls are now bare
    ' `SolverSolve UserFinish:=True` (no ShowRef), matching the last confirmed
    ' flicker-free baseline (v853) - Solver then solves silently to completion
    ' or to its own Options limits without repainting per trial. Only the outer
    ' Resolve: loop's own SolverSolve a few dozen lines below keeps
    ' ShowRef:="HideWindow", since v853 kept ShowRef there too (it lets Solver
    ' stop cleanly, via HideWindow's Reason 2-5 handling, when SOLVER's own
    ' internal time/iteration limit is hit mid-solve - a different situation
    ' from this Sub's own outer fileNum/Cells(17,101) convergence-retry loop).
    Call ScreenOff
    If mid$(testMacro, 1, 5) <> "debug" Then Application.EnableEvents = False

    Dim ls As Single, ratio1 As Single, imax As Integer, rng As Range, strCpa As String
    
    If StrComp(mid$(strMode, 1, 6), "Do fit", 1) = 0 Then
    Else
        j = 0
        Call FitInitial
        Call RestoreAppState: Exit Sub
    End If

    If IsEmpty(Cells(19, 101).Value) Then
        MsgBox "VBA code version analyzed in the sheet is too old, regenerate the fit sheet from graph sheet again.", vbInformation
        Call ScreenOff
        Call GetOut
        Call RestoreAppState: Exit Sub
    End If

    Call FitRange(strCpa)
    If strErrX = "skip" Then Call RestoreAppState: Exit Sub
    Call SolverSetup
    
    If StrComp(strBG1, "to", 1) <> 0 And StrComp(strBG2, "to", 1) <> 0 Then
        Range("DG31").CurrentRegion.ClearContents
        Range("DE31").CurrentRegion.ClearContents
    End If
        
    If StrComp(strBG1, "si", 1) = 0 Then    ' change from ef to si
        Call FitSigmoid ' single sigmoid for cutoff
        Call GetOutFit
        Call RestoreAppState: Exit Sub
    ElseIf StrComp(strBG1, "po", 1) = 0 Then
        If StrComp(strBG2, "sh", 1) = 0 Then
            Call PolynominalShirleyBG
        ElseIf StrComp(strBG2, "to", 1) = 0 Then
            Call PolynominalTougaardBG
        ElseIf StrComp(strBG2, "no", 1) = 0 Then
            Call PolynominalNormalBG    ' non-normalized x axis
        Else
            Call PolynominalBG
        End If
    ElseIf StrComp(strBG1, "er", 1) = 0 Then
        Call ErfBG
    ElseIf StrComp(strBG1, "ar", 1) = 0 Then
        Call TangentArcBG
    ElseIf StrComp(strBG1, "to", 1) = 0 Then
        Call TougaardBG
    ElseIf StrComp(strBG1, "vi", 1) = 0 Then
        Call VictoreenBG
    Else
        Call ShirleyBG
    End If
    
    If strErrX = "skip" Then Call RestoreAppState: Exit Sub
    Cells(startR, 4).FormulaR1C1 = "=RC[-2] - RC[-1]"
    Range(Cells(startR, 4), Cells(endR, 4)).FillDown
    
    If startR > 21 + sftfit Then
        Range(Cells(21 + sftfit, 3), Cells(startR - 1, 4)).ClearContents
    End If
    
    If endR < numData + 20 + sftfit Then
        Range(Cells(endR + 1, 3), Cells(numData + 20 + sftfit, 4)).ClearContents
    End If
    
    Set rng = Range(Cells(startR, 1), Cells(endR, 1))
    
    ActiveSheet.ChartObjects(1).Activate
    
    k = ActiveChart.SeriesCollection.Count  ' delete previous data
    For n = k To 2 Step -1
        ActiveChart.SeriesCollection(n).Delete
    Next

    ActiveChart.SeriesCollection.NewSeries

    With ActiveChart.SeriesCollection(2)
        .ChartType = xlXYScatterLinesNoMarkers
        .Name = "='" & ActiveSheet.Name & "'!R" & (20 + sftfit) & "C3"
        .XValues = rng
        .Values = rng.Offset(0, 2)
        .Format.Line.Weight = 2
        .Border.ColorIndex = 10
    End With
    
    If strCpa = "repeat" Then
    ElseIf Cells(8, 101) < 0 Then
        Call GetOutFit
        Call RestoreAppState: Exit Sub
    ElseIf Cells(8 + sftfit2, 2).Value > 0 Then
        ' # peaks cell already holds a real count - trust it and skip re-deriving
        ' peaks from the database. FitRange forces Cells(8,101)=0 whenever the BG
        ' type row (Cells(1,1)/(1,2)/(1,3)) differs from what was stored after the
        ' last successful fit (e.g. switching BG/ABG, or any BG-type change on a
        ' sheet that was already fit) - that alone used to be enough to route back
        ' into the "Else" branch below on the very next fit, which calls
        ' FitInitialGuess and overwrites this cell with however many database
        ' entries fall in the current BE range. That silently collapsed manually
        ' set up sub-peaks (spin-orbit doublets, chemical-shift components, or any
        ' peak added beyond the raw database match) down to 1-2 peaks on "continue
        ' fitting" after a BG-type change, even though the peaks themselves were
        ' untouched. Now the peak count only gets auto-populated by
        ' FitInitialGuess on a genuinely virgin fit sheet (this cell still 0/blank);
        ' once it holds a value, it stays constant until the user changes it here.
    Else
        Call FitInitialGuess
        If strErrX = "skip" Then Call RestoreAppState: Exit Sub
    End If

    Call FitEquations
    
    j = Cells(8 + sftfit2, 2).Value 'npa
    Call FormulaCheck
    ActiveSheet.Calculate

    If IsNumeric(Cells(9 + sftfit2, 2).Value) = False Then
        strErr = "errIll-fit-parameters"
        Cells(8, 101).Value = -1
        Call GetOutFit
        Call RestoreAppState: Exit Sub
    ElseIf Cells(9 + sftfit2, 2).Value > 100000 Then
'        strErr = "errOver-fit-parameters"
'        Cells(8, 101).Value = -1
'        Call GetOutFit
'        Exit Sub
    End If

    fileNum = 0     ' # of iteration
    a0 = 0          ' Check tolerance for amp. ration
    a1 = 0          ' Check tolerance for BE diff.
    
    If Cells(1, 1).Value = "Shirley" Then
        a2 = Cells(2, 2).Value
    Else
        a2 = 0.01       ' threshold for peak ratio and BE difference (%/100)
    End If
    
    If IsEmpty(Cells(17, 101).Value) = True Then    ' for old version
        Cells(17, 100).Value = "Iteration limit"
        Cells(17, 101).Value = 10   ' limit of iteration
    End If
    
    For Each rng In Range(Cells(2, 5), Cells(6, (4 + j))).Cells
        If IsNumeric(rng.Value) = False Then
            strErr = "Error in the non-numeric initial fitting parameters."
            TimeCheck = MsgBox(strErr)
            Call ScreenOff
            Call GetOutFit
            Call RestoreAppState: Exit Sub
        End If
    Next
    
    For Each rng In Range(Cells(2, 3), Cells(7 + sftfit2, 4)).Cells
        If IsNumeric(rng.Value) = False Then
            rng.Value = vbNullString
        End If
    Next
    
Resolve:
    fileNum = fileNum + 1
    
    Call SolverSetup

    If StrComp(Cells(1, 1).Value, "Polynominal", 1) = 0 Then
        If StrComp(Cells(1, 2).Value, "Shirley", 1) = 0 Then
            If StrComp(Cells(1, 3).Value, "ABG", 1) = 0 Then
                SolverOk SetCell:=Cells(9 + sftfit2, 2), MaxMinVal:=2, ValueOf:="0", ByChange:=ABG_Vars(2) ' active Shirley
                ' Error here : No Solver reference in VBE - Tools - References - Solver checked.
                Call ShirleyActiveSetup
                
                For k = 2 To 10
                    If Cells(k, 2).Font.Bold = "True" Then
                        SolverAdd CellRef:=Cells(k, 2), Relation:=2, FormulaText:=Cells(k, 2)
                    ElseIf k < 6 Then
                        SolverAdd CellRef:=Cells(k, 2), Relation:=2, FormulaText:=Cells(k, 2)
                    ElseIf k = 6 Then
                        SolverAdd CellRef:=Cells(6, 2), Relation:=1, FormulaText:=1 ' max ratio
                        SolverAdd CellRef:=Cells(6, 2), Relation:=3, FormulaText:=0 ' min
                    End If
                Next
            Else
                SolverOk SetCell:=Cells(9 + sftfit2, 2), MaxMinVal:=2, ValueOf:="0", ByChange:=Range(Cells(2, 5), Cells(7 + sftfit2 - 2, (4 + j))) ' active Shirley
            End If
        ElseIf StrComp(Cells(1, 2).Value, "Tougaard", 1) = 0 Then
            If StrComp(Cells(1, 3).Value, "ABG", 1) = 0 Then
                SolverOk SetCell:=Cells(9 + sftfit2, 2), MaxMinVal:=2, ValueOf:="0", ByChange:=ABG_Vars(5) ' active Tougaard
            
                For k = 5 To 10
                    If Cells(k, 2).Font.Bold = "True" Then
                        SolverAdd CellRef:=Cells(k, 2), Relation:=2, FormulaText:=Cells(k, 2)
                    ElseIf k = 6 Then
                        SolverAdd CellRef:=Cells(k, 2), Relation:=1, FormulaText:=1 ' max
                        SolverAdd CellRef:=Cells(k, 2), Relation:=3, FormulaText:=0 ' min
                    End If
                Next
            Else
                SolverOk SetCell:=Cells(9 + sftfit2, 2), MaxMinVal:=2, ValueOf:="0", ByChange:=Range(Cells(2, 5), Cells(7 + sftfit2 - 2, (4 + j))) ' static Tougaard
            End If
        Else
            If StrComp(Cells(1, 2).Value, "ABG", 1) = 0 Or StrComp(Cells(1, 3).Value, "ABG", 1) = 0 Then
                SolverOk SetCell:=Cells(9 + sftfit2, 2), MaxMinVal:=2, ValueOf:="0", ByChange:=ABG_Vars(2)  ' active Poly
        
                For k = 2 To 5
                    If Cells(k, 2).Font.Bold = "True" Then
                        SolverAdd CellRef:=Cells(k, 2), Relation:=2, FormulaText:=Cells(k, 2)
                    End If
                Next
            Else
                SolverOk SetCell:=Cells(9 + sftfit2, 2), MaxMinVal:=2, ValueOf:="0", ByChange:=Range(Cells(2, 5), Cells(7 + sftfit2 - 2, (4 + j)))  ' static poly
            End If
        End If
    ElseIf StrComp(Cells(1, 1).Value, "Shirley", 1) = 0 Then
        If StrComp(Cells(1, 2).Value, "ABG", 1) = 0 Then
            SolverOk SetCell:=Cells(9 + sftfit2, 2), MaxMinVal:=2, ValueOf:="0", ByChange:=ABG_Vars(2) ' active Shirley
            Call ShirleyActiveSetup ' (simultaneous mode)
            
            For k = 2 To 10
                SolverAdd CellRef:=Cells(k, 2), Relation:=2, FormulaText:=Cells(k, 2)
            Next
            SolverAdd CellRef:=Cells(4, 3), Relation:=2, FormulaText:=Cells(4, 3)
            SolverAdd CellRef:=Cells(5, 3), Relation:=2, FormulaText:=Cells(5, 3)
        Else
            SolverOk SetCell:=Cells(9 + sftfit2, 2), MaxMinVal:=2, ValueOf:="0", ByChange:=Range(Cells(2, 5), Cells(7 + sftfit2 - 2, (4 + j)))  ' static Shirley
        End If
    ElseIf StrComp(Cells(1, 1).Value, "Tougaard") = 0 Then
        SolverOk SetCell:=Cells(9 + sftfit2, 2), MaxMinVal:=2, ValueOf:="0", ByChange:=Range(Cells(2, 5), Cells(7 + sftfit2 - 2, (4 + j))) ' static Tougaard
    ElseIf StrComp(Cells(1, 1).Value, "Victoreen", 1) = 0 Then
        SolverOk SetCell:=Cells(9 + sftfit2, 2), MaxMinVal:=2, ValueOf:="0", ByChange:=Range(Cells(2, 5), Cells(7 + sftfit2 - 2, (4 + j))) ' static
    ElseIf StrComp(Cells(1, 1).Value, "Arctan", 1) = 0 Or StrComp(Cells(1, 1).Value, "Erf", 1) = 0 Then
        SolverOk SetCell:=Cells(9 + sftfit2, 2), MaxMinVal:=2, ValueOf:="0", ByChange:=ABG_Vars(2) ' active
        SolverAdd CellRef:=Cells(4, 2), Relation:=3, FormulaText:=Cells(11 + sftfit2, 2).Value        ' This is a point to control the position of inflection
        SolverAdd CellRef:=Cells(4, 2), Relation:=1, FormulaText:=Cells(12 + sftfit2, 2).Value
        SolverAdd CellRef:=Cells(5, 2), Relation:=3, FormulaText:=1 'step width minimum
        SolverAdd CellRef:=Cells(5, 2), Relation:=1, FormulaText:=(Cells(12 + sftfit2, 2).Value - Cells(11 + sftfit2, 2).Value)
        SolverAdd CellRef:=Cells(3, 2), Relation:=3, FormulaText:=0
        SolverAdd CellRef:=Cells(3, 2), Relation:=1, FormulaText:=(Cells(3, 101).Value - Cells(2, 101).Value)
        SolverAdd CellRef:=Cells(2, 2), Relation:=3, FormulaText:=0
        SolverAdd CellRef:=Cells(6, 2), Relation:=3, FormulaText:=-1
        SolverAdd CellRef:=Cells(6, 2), Relation:=1, FormulaText:=1
        SolverAdd CellRef:=Cells(7, 2), Relation:=3, FormulaText:=0
        SolverAdd CellRef:=Cells(7, 2), Relation:=1, FormulaText:=1
        
        For k = 2 To 7
            If Cells(k, 2).Font.Bold = "True" Then
                SolverAdd CellRef:=Cells(k, 2), Relation:=2, FormulaText:=Cells(k, 2)
            End If
        Next
    Else
        SolverOk SetCell:=Cells(9 + sftfit2, 2), MaxMinVal:=2, ValueOf:="0", ByChange:=Range(Cells(2, 5), Cells(7 + sftfit2 - 2, (4 + j)))  ' static
'        SolverOk SetCell:=Cells(9 + sftfit2, 2), MaxMinVal:=2, ValueOf:="0", ByChange:=ABG_Vars(2)  ' active
'        For k = 2 To 11
'            If Cells(k, 2).Font.Bold = "True" Then
'                SolverAdd CellRef:=Cells(k, 2), Relation:=2, FormulaText:=Cells(k, 2)
'            End If
'        Next
    End If
    
    SolverAdd CellRef:=Range(Cells(3, 5), Cells(3, (4 + j))), Relation:=2, FormulaText:=0
    For n = 1 To j
        If Cells(2, (4 + n)).Font.Bold = "True" Then
            SolverAdd CellRef:=Cells(2, (4 + n)), Relation:=2, FormulaText:=Cells(2, (4 + n)).Value
        ElseIf Cells(2, (4 + n)).Font.Italic = "True" Then
            SolverAdd CellRef:=Cells(2, (4 + n)), Relation:=1, FormulaText:=Cells(2, (4 + n)) + Cells(8, 103).Value         ' max BE
            SolverAdd CellRef:=Cells(2, (4 + n)), Relation:=3, FormulaText:=Cells(2, (4 + n)) - Cells(8, 103).Value         ' min BE
        Else
            If StrComp(strl(1), "Pe", 1) = 0 Or StrComp(strl(1), "Po", 1) = 0 Then
                SolverAdd CellRef:=Cells(2, (4 + n)), Relation:=3, FormulaText:=Cells(startR, 1).Value
                SolverAdd CellRef:=Cells(2, (4 + n)), Relation:=1, FormulaText:=Cells(endR, 1).Value
            Else
                SolverAdd CellRef:=Cells(2, (4 + n)), Relation:=1, FormulaText:=Cells(startR, 1).Value
                SolverAdd CellRef:=Cells(2, (4 + n)), Relation:=3, FormulaText:=Cells(endR, 1).Value
            End If
        End If
        
        If Cells(4, (4 + n)).Font.Bold = "True" Then
            SolverAdd CellRef:=Cells(4, (4 + n)), Relation:=2, FormulaText:=Cells(4, (4 + n)).Value
        Else
            SolverAdd CellRef:=Cells(4, (4 + n)), Relation:=1, FormulaText:=Cells(2, 103).Value  ' max FWHM1
            SolverAdd CellRef:=Cells(4, (4 + n)), Relation:=3, FormulaText:=Cells(3, 103).Value  ' min FWHM1
        End If
        
        If Cells(6, (4 + n)).Font.Bold = "True" Then
            SolverAdd CellRef:=Cells(6, (4 + n)), Relation:=2, FormulaText:=Cells(6, (4 + n)).Value
        Else
            SolverAdd CellRef:=Cells(6, (4 + n)), Relation:=1, FormulaText:=10 * (Cells(3, 101).Value - Cells(2, 101).Value) * Cells(2, 103).Value ' amplitude max
            If Cells(6, (4 + n)).Value < (Cells(3, 101).Value - Cells(2, 101).Value) / 100 Then Cells(6, (4 + n)).Value = (Cells(3, 101).Value - Cells(2, 101).Value) / 100
            SolverAdd CellRef:=Cells(6, (4 + n)), Relation:=3, FormulaText:=(Cells(3, 101).Value - Cells(2, 101).Value) / 1000  ' amplitude min
        End If
        
        For k = 8 To 10
            If Cells(k, (4 + n)).Font.Bold = "True" Then
                SolverAdd CellRef:=Cells(k, (4 + n)), Relation:=2, FormulaText:=Cells(k, (4 + n))   ' constraint option a-c
            End If
        Next
    Next
        
    For n = 1 To j
        If Cells(7, (4 + n)).Value = 0 Then  ' G
            If Cells(11, (4 + n)) = "TG" Then
                SolverAdd CellRef:=Cells(7, (4 + n)), Relation:=2, FormulaText:=0
                SolverAdd CellRef:=Cells(5, (4 + n)), Relation:=2, FormulaText:=0
                SolverAdd CellRef:=Cells(8, (4 + n)), Relation:=1, FormulaText:=3         ' max a : Tail scale
                SolverAdd CellRef:=Cells(8, (4 + n)), Relation:=3, FormulaText:=0         ' min a : Tail scale
                SolverAdd CellRef:=Range(Cells(9, (4 + n)), Cells(10, (4 + n))), Relation:=2, FormulaText:=0
            ElseIf Cells(11, (4 + n)) = "EG" Then
                SolverAdd CellRef:=Cells(7, (4 + n)), Relation:=2, FormulaText:=0
                SolverAdd CellRef:=Cells(5, (4 + n)), Relation:=2, FormulaText:=0
                SolverAdd CellRef:=Cells(8, (4 + n)), Relation:=1, FormulaText:=3         ' max a : Tail scale
                SolverAdd CellRef:=Cells(8, (4 + n)), Relation:=3, FormulaText:=0         ' min a : Tail scale
                SolverAdd CellRef:=Range(Cells(9, (4 + n)), Cells(10, (4 + n))), Relation:=2, FormulaText:=0
            Else
                SolverAdd CellRef:=Cells(7, (4 + n)), Relation:=2, FormulaText:=0
                SolverAdd CellRef:=Range(Cells(8, (4 + n)), Cells(10, (4 + n))), Relation:=2, FormulaText:=0
                SolverAdd CellRef:=Cells(5, (4 + n)), Relation:=2, FormulaText:=0        ' width2
            End If
        ElseIf Cells(7, (4 + n)).Value = 1 Then
            If Cells(11, (4 + n)) = "SL" Or Cells(11, (4 + n)) = "V" Then     ' v9.07: V (Voigt) uses FWHM2 as its Lorentzian width, like SL
                SolverAdd CellRef:=Cells(7, (4 + n)), Relation:=2, FormulaText:=1
                SolverAdd CellRef:=Range(Cells(8, (4 + n)), Cells(10, (4 + n))), Relation:=2, FormulaText:=0
                If Cells(5, (4 + n)).Font.Bold = "True" Then
                    SolverAdd CellRef:=Cells(5, (4 + n)), Relation:=2, FormulaText:=Cells(5, (4 + n)).Value
                Else
                    SolverAdd CellRef:=Cells(5, (4 + n)), Relation:=1, FormulaText:=Cells(4, 103).Value  ' max FWHM2
                    SolverAdd CellRef:=Cells(5, (4 + n)), Relation:=3, FormulaText:=Cells(5, 103).Value  ' min FWHM2
                End If
            ElseIf Cells(11, (4 + n)) = "F" Then
                SolverAdd CellRef:=Cells(7, (4 + n)), Relation:=2, FormulaText:=1
                SolverAdd CellRef:=Range(Cells(9, (4 + n)), Cells(10, (4 + n))), Relation:=2, FormulaText:=0
                SolverAdd CellRef:=Cells(5, (4 + n)), Relation:=2, FormulaText:=0        ' width2
            ElseIf Cells(11, (4 + n)) = "DS" Then
                SolverAdd CellRef:=Cells(7, (4 + n)), Relation:=2, FormulaText:=1
                SolverAdd CellRef:=Cells(8, (4 + n)), Relation:=1, FormulaText:=3         ' max a : Tail scale
                SolverAdd CellRef:=Cells(8, (4 + n)), Relation:=3, FormulaText:=0         ' min a : Tail scale
                SolverAdd CellRef:=Range(Cells(9, (4 + n)), Cells(10, (4 + n))), Relation:=2, FormulaText:=0
                SolverAdd CellRef:=Cells(5, (4 + n)), Relation:=2, FormulaText:=0        ' width2
            ElseIf Cells(11, (4 + n)) = "DSL" Then
                SolverAdd CellRef:=Cells(7, (4 + n)), Relation:=2, FormulaText:=1
                SolverAdd CellRef:=Cells(8, (4 + n)), Relation:=1, FormulaText:=3         ' max a : Tail scale
                SolverAdd CellRef:=Cells(8, (4 + n)), Relation:=3, FormulaText:=0         ' min a : Tail scale
                SolverAdd CellRef:=Range(Cells(9, (4 + n)), Cells(10, (4 + n))), Relation:=2, FormulaText:=0
                SolverAdd CellRef:=Cells(5, (4 + n)), Relation:=2, FormulaText:=0        ' width2
            Else
                SolverAdd CellRef:=Cells(7, (4 + n)), Relation:=2, FormulaText:=1
                SolverAdd CellRef:=Range(Cells(8, (4 + n)), Cells(10, (4 + n))), Relation:=2, FormulaText:=0
                SolverAdd CellRef:=Cells(5, (4 + n)), Relation:=2, FormulaText:=0        ' width2
            End If
        Else
            If Cells(11, (4 + n)) = "TGL" Then       ' Asymmetric GL with exp tail
                SolverAdd CellRef:=Range(Cells(9, (4 + n)), Cells(10, (4 + n))), Relation:=2, FormulaText:=0
                SolverAdd CellRef:=Cells(5, (4 + n)), Relation:=2, FormulaText:=0        ' width2
                SolverAdd CellRef:=Cells(8, (4 + n)), Relation:=1, FormulaText:=3         ' max a : Tail scale
                SolverAdd CellRef:=Cells(8, (4 + n)), Relation:=3, FormulaText:=0         ' min a : Tail scale
            Else
                SolverAdd CellRef:=Range(Cells(8, (4 + n)), Cells(10, (4 + n))), Relation:=2, FormulaText:=0
                SolverAdd CellRef:=Cells(5, (4 + n)), Relation:=2, FormulaText:=0        ' width2
            End If

            If Cells(7, (4 + n)).Font.Bold = True Then
                SolverAdd CellRef:=Cells(7, (4 + n)), Relation:=2, FormulaText:=Cells(7, (4 + n)).Value         ' fix shape
            Else
                SolverAdd CellRef:=Cells(7, (4 + n)), Relation:=1, FormulaText:=Cells(6, 103).Value         ' max shape
                SolverAdd CellRef:=Cells(7, (4 + n)), Relation:=3, FormulaText:=Cells(7, 103).Value         ' min shape
            End If
        End If
    Next
    
    strErr = "Amp. ratio format error: (i; j; k) and i,j,k > 0"
    iRow = 1
    
    For n = 5 To (4 + j)
        If Not Cells(14 + sftfit2, n) = vbNullString Then
            If iRow = 1 And mid$(Cells(14 + sftfit2, n), 1, 1) = "(" And mid$(Cells(14 + sftfit2, n), Len(Cells(14 + sftfit2, n)), 1) = ";" Then
                If IsNumeric(mid$(Cells(14 + sftfit2, n), 2, Len(Cells(14 + sftfit2, n)) - 2)) = True Then
                    ReDim ratio(1)
                    ratio(1) = mid$(Cells(14 + sftfit2, n), 2, Len(Cells(14 + sftfit2, n)) - 2)
                    ratio1 = ratio(1)
                    iRow = iRow + 1
                Else
                    TimeCheck = MsgBox(strErr, vbCritical)
                    Call ScreenOff
                    Call GetOutFit
                    Call RestoreAppState: Exit Sub
                End If
            ElseIf iRow > 1 And mid$(Cells(14 + sftfit2, n), 1, 1) = "(" Then
                TimeCheck = MsgBox(strErr, vbCritical)
                Call ScreenOff
                Call GetOutFit
                Call RestoreAppState: Exit Sub
            ElseIf iRow > 1 And mid$(Cells(14 + sftfit2, n), Len(Cells(14 + sftfit2, n)), 1) = ";" Then
                If IsNumeric(mid$(Cells(14 + sftfit2, n), 1, Len(Cells(14 + sftfit2, n)) - 1)) = True Then
                    ReDim Preserve ratio(iRow)
                    ratio(iRow) = mid$(Cells(14 + sftfit2, n), 1, InStr(1, Cells(14 + sftfit2, n), ";") - 1)
                    iRow = iRow + 1
                Else
                    TimeCheck = MsgBox(strErr, vbCritical)
                    Call ScreenOff
                    Call GetOutFit
                    Call RestoreAppState: Exit Sub
                End If
            ElseIf iRow > 1 And mid$(Cells(14 + sftfit2, n), Len(Cells(14 + sftfit2, n)), 1) = ")" Then
                If IsNumeric(mid$(Cells(14 + sftfit2, n), 1, Len(Cells(14 + sftfit2, n)) - 1)) = True Then
                    ReDim Preserve ratio(iRow)
                    ratio(iRow) = mid$(Cells(14 + sftfit2, n), 1, Len(Cells(14 + sftfit2, n)) - 1)
                Else
                    TimeCheck = MsgBox(strErr, vbCritical)
                    Call ScreenOff
                    Call GetOutFit
                    Call RestoreAppState: Exit Sub
                End If
                For iCol = iRow - 1 To 0 Step -1        ' max amplitude ratio to be reference, not in the first bracket!
                    If IsNumeric(ratio(iRow - iCol)) = True Then
                        If ratio(iRow - iCol) >= ratio1 Then
                            ratio1 = ratio(iRow - iCol)
                            k = iRow - iCol
                        Else
                            k = 1           ' Added in ver. 7.19
                        End If
                    End If
                Next
                For iCol = iRow - 1 To 0 Step -1
                    If IsNumeric(ratio(iRow - iCol)) = True And ratio(iRow - iCol) > 0 Then
                        If iRow - iCol = k Then
                           'SolverAdd CellRef:=Cells(6, n - iRow + k), Relation:=1, FormulaText:=Cells(3, 101).Value - Cells(2, 101).Value
                           Cells(15 + sftfit2, n - iCol + 110).Value = ratio(iRow - iCol) / ratio(k)
                        Else
                            If Cells(6, n - iCol).Font.Bold = False Then
                                If Cells(6, n - iRow + k).Value < (Cells(3, 101).Value - Cells(2, 101).Value) / 100 Then Cells(6, n - iRow + k).Value = (Cells(3, 101).Value - Cells(2, 101).Value) / 100
                                ' above avoids reference amplitude to be less than minimum ((max-min)/1000), then make 10 times of amplitude min.
                                SolverAdd CellRef:=Cells(6, n - iCol), Relation:=2, FormulaText:=Cells(6, n - iRow + k) * ratio(iRow - iCol) / ratio(k)
                            End If
                           Cells(15 + sftfit2, n - iCol + 110).Value = ratio(iRow - iCol) / ratio(k)
                        End If
                    ElseIf ratio(iRow - iCol) = "NaN" Then
                        'SolverAdd CellRef:=Cells(6, n - iCol), Relation:=1, FormulaText:=Cells(3, 101).Value - Cells(2, 101).Value
                    Else
                        Range(Cells(15 + sftfit2, 4 + 110), Cells(16, 4 + j + 110)).ClearContents
                        TimeCheck = MsgBox(strErr, vbCritical)
                        Call ScreenOff
                        Call GetOutFit
                        Call RestoreAppState: Exit Sub
                    End If
                Next
                iRow = 1
            Else
                TimeCheck = MsgBox(strErr, vbCritical)
                Call ScreenOff
                Call GetOutFit
                Call RestoreAppState: Exit Sub
            End If
        ElseIf iRow > 1 Then
            ReDim Preserve ratio(iRow)
            ratio(iRow) = "NaN"
            iRow = iRow + 1
            'SolverAdd CellRef:=Cells(6, n), Relation:=1, FormulaText:=Cells(3, 101).Value - Cells(2, 101).Value
        Else
            'SolverAdd CellRef:=Cells(6, n), Relation:=1, FormulaText:=Cells(3, 101).Value - Cells(2, 101).Value
        End If
    Next
    
    strErr = "BE diff format error: [ i; nj; k] and i,j,k > 0" & vbCrLf & " *n* represents negative sign."
    iRow = 0
    
    For n = 5 To (4 + j)
        If Not Cells(15 + sftfit2, n) = vbNullString Then
            If iRow = 0 And StrComp(Cells(15 + sftfit2, n), "[", 1) = 0 Then
                ReDim bediff(1)
                iRow = iRow + 1
            ElseIf iRow > 0 And StrComp(Cells(15 + sftfit2, n), "[", 1) = 0 Then
                TimeCheck = MsgBox(strErr, vbCritical)
                Call ScreenOff
                Call GetOutFit
                Call RestoreAppState: Exit Sub
            ElseIf iRow > 0 And mid$(Cells(15 + sftfit2, n), Len(Cells(15 + sftfit2, n)), 1) = ";" Then
                If IsNumeric(mid$(Cells(15 + sftfit2, n), 1, Len(Cells(15 + sftfit2, n)) - 1)) = True Then
                    ReDim Preserve bediff(iRow)
                    bediff(iRow) = mid$(Cells(15 + sftfit2, n), 1, Len(Cells(15 + sftfit2, n)) - 1)
                    iRow = iRow + 1
                ElseIf mid$(Cells(15 + sftfit2, n), 1, 1) = "n" Then
                    If IsNumeric(mid$(Cells(15 + sftfit2, n), 2, Len(Cells(15 + sftfit2, n)) - 2)) = True Then
                        ReDim Preserve bediff(iRow)
                        bediff(iRow) = -1 * mid$(Cells(15 + sftfit2, n), 2, Len(Cells(15 + sftfit2, n)) - 2)
                        iRow = iRow + 1
                    Else
                        TimeCheck = MsgBox(strErr, vbCritical)
                        Call ScreenOff
                        Call GetOutFit
                        Call RestoreAppState: Exit Sub
                    End If
                Else
                    TimeCheck = MsgBox(strErr, vbCritical)
                    Call ScreenOff
                    Call GetOutFit
                    Call RestoreAppState: Exit Sub
                End If
            ElseIf iRow > 0 And mid$(Cells(15 + sftfit2, n), Len(Cells(15 + sftfit2, n)), 1) = "]" Then
                If IsNumeric(mid$(Cells(15 + sftfit2, n), 1, Len(Cells(15 + sftfit2, n)) - 1)) = True Then
                    ReDim Preserve bediff(iRow)
                    bediff(iRow) = mid$(Cells(15 + sftfit2, n), 1, Len(Cells(15 + sftfit2, n)) - 1)
                    iRow = iRow
                ElseIf mid$(Cells(15 + sftfit2, n), 1, 1) = "n" Then
                    If IsNumeric(mid$(Cells(15 + sftfit2, n), 2, Len(Cells(15 + sftfit2, n)) - 2)) = True Then
                        ReDim Preserve bediff(iRow)
                        bediff(iRow) = -1 * mid$(Cells(15 + sftfit2, n), 2, Len(Cells(15 + sftfit2, n)) - 2)
                        iRow = iRow
                    Else
                        TimeCheck = MsgBox(strErr, vbCritical)
                        Call ScreenOff
                        Call GetOutFit
                        Call RestoreAppState: Exit Sub
                    End If
                Else
                    TimeCheck = MsgBox(strErr, vbCritical)
                    Call ScreenOff
                    Call GetOutFit
                    Call RestoreAppState: Exit Sub
                End If
                For iCol = iRow - 1 To 0 Step -1
                    If IsNumeric(bediff(iRow - iCol)) = True Then
                        If Cells(2, n - iCol).Font.Bold = False Then
                            SolverAdd CellRef:=Cells(2, n - iCol), Relation:=2, FormulaText:=Cells(2, n - iRow) + bediff(iRow - iCol)
                        End If
                    ElseIf bediff(iRow - iCol) = "NaN" Then
                    Else
                        TimeCheck = MsgBox(strErr, vbCritical)
                        Call ScreenOff
                        Call GetOutFit
                        Call RestoreAppState: Exit Sub
                    End If
                Next
                iRow = 0
            Else
                TimeCheck = MsgBox(strErr, vbCritical)
                Call ScreenOff
                Call GetOutFit
                Call RestoreAppState: Exit Sub
            End If
        ElseIf iRow > 0 Then
            ReDim Preserve bediff(iRow)
            bediff(iRow) = "NaN" 'vbNullString
            iRow = iRow + 1
        End If
    Next

    'Results = SolverSolve(UserFinish:=True, ShowRef:="ShowTrial")  ' Results of fitting by Solver
    ' ShowRef:="HideWindow" is, despite its name, functionally identical to
    ' ShowTrial (see the HideWindow function's own comment) - it does not
    ' actually hide anything, and passing ANY ShowRef still makes Solver
    ' force a screen repaint before every trial regardless of Application.
    ' ScreenUpdating. That is why debugAll's batch loop (which locks
    ' ScreenUpdating off via screenLockCount for its whole run) could still
    ' show visible per-trial fit redraws. Skip ShowRef in that locked/batch
    ' context (screenLockCount > 0, the same flag debugAll's batch loop
    ' relies on) or already in "debug" mode - SolverFinish's KeepFinal:=1
    ' below still keeps whatever Solver last found. Ordinary interactive
    ' fitting keeps ShowRef:="HideWindow" and is unaffected.
    If screenLockCount > 0 Or mid$(testMacro, 1, 5) = "debug" Then
        SolverSolve UserFinish:=True
        Call ScreenOff
    Else
        SolverSolve UserFinish:=True, ShowRef:="HideWindow"     ' mac version use this
        Call ScreenOff
    End If
    SolverFinish KeepFinal:=1
    Call ScreenOff
    
    iRow = 1
    
    For n = 5 To (4 + j)
        If Not Cells(14 + sftfit2, n) = vbNullString Then
            If iRow = 1 And mid$(Cells(14 + sftfit2, n), 1, 1) = "(" Then
                iRow = iRow + 1
            ElseIf iRow > 1 And mid$(Cells(14 + sftfit2, n), Len(Cells(14 + sftfit2, n)), 1) = ";" Then
                iRow = iRow + 1
            ElseIf iRow > 1 And mid$(Cells(14 + sftfit2, n), Len(Cells(14 + sftfit2, n)), 1) = ")" Then
                For iCol = iRow - 1 To 0 Step -1
                    If IsNumeric(Cells(15 + sftfit2, n - iCol + 110)) = True And Cells(6, n - iCol) > 0 And Cells(6, n - iRow + 1) > 0 Then
                        Cells(16 + sftfit2, n - iCol + 110).Value = Cells(6, n - iCol) / Cells(6, n - iRow + 1)
                        If Cells(15 + sftfit2, n - iCol + 110) > 0 Then
                            If Abs((Cells(16 + sftfit2, n - iCol + 110) - Cells(15 + sftfit2, n - iCol + 110)) / Cells(15 + sftfit2, n - iCol + 110)) > a2 And fileNum < Cells(17, 101).Value Then
                                GoTo Resolve
                            ElseIf fileNum >= Cells(17, 101).Value And Abs((Cells(16 + sftfit2, n - iCol + 110) - Cells(15 + sftfit2, n - iCol + 110)) / Cells(15 + sftfit2, n - iCol + 110)) > a2 Then
                                a0 = a0 + Abs((Cells(16 + sftfit2, n - iCol + 110) - Cells(15 + sftfit2, n - iCol + 110)) / Cells(15 + sftfit2, n - iCol + 110))
                                a1 = a2
                                GoTo ExitIter
                            Else
                                a0 = a0 + Abs((Cells(16 + sftfit2, n - iCol + 110) - Cells(15 + sftfit2, n - iCol + 110)) / Cells(15 + sftfit2, n - iCol + 110))
                            End If
                        End If
                    End If
                Next
                iRow = 1
            End If
        ElseIf iRow > 1 Then
            iRow = iRow + 1
        End If
    Next
    
    iRow = 0
    
    For n = 5 To (4 + j)
        If Not Cells(15 + sftfit2, n) = vbNullString Then
            If iRow = 0 And StrComp(Cells(15 + sftfit2, n), "[", 1) = 0 Then
                iRow = iRow + 1
            ElseIf iRow > 0 And mid$(Cells(15 + sftfit2, n), Len(Cells(15 + sftfit2, n)), 1) = ";" Then
                iRow = iRow + 1
            ElseIf iRow > 0 And mid$(Cells(15 + sftfit2, n), Len(Cells(15 + sftfit2, n)), 1) = "]" Then
                For iCol = iRow - 1 To 0 Step -1
                    If IsNumeric(bediff(iRow - iCol)) = True Then
                        If Abs((bediff(iRow - iCol) - (Cells(2, n - iCol) - Cells(2, n - iRow))) / bediff(iRow - iCol)) > a2 And fileNum < Cells(17, 101).Value Then
                            GoTo Resolve
                        ElseIf fileNum >= Cells(17, 101).Value Then
                            a1 = a1 + Abs((bediff(iRow - iCol) - (Cells(2, n - iCol) - Cells(2, n - iRow))) / bediff(iRow - iCol))
                            GoTo ExitIter
                        Else
                            a1 = a1 + Abs((bediff(iRow - iCol) - (Cells(2, n - iCol) - Cells(2, n - iRow))) / bediff(iRow - iCol))
                        End If
                    End If
                Next
                iRow = 0
            End If
        ElseIf iRow > 0 Then
            iRow = iRow + 1
        End If
    Next
    
ExitIter:

    Range(Cells(15 + sftfit2, 4 + 110), Cells(16 + sftfit2, 4 + j + 110)).ClearContents
    
    For n = 1 To j
        If Cells(7, (4 + n)).Value > 0 And Cells(7, (4 + n)).Value < 1 Then
            If Cells(11, (4 + n)).Value = "GL" Or Cells(11, (4 + n)).Value = "TGL" Then
                Cells(13 + sftfit2, (4 + n)).Value = vbNullString
            Else
                Cells(13 + sftfit2, (4 + n)).Value = Cells(5, (4 + n)).Value / Cells(4, (4 + n)).Value
            End If
        ElseIf Cells(7, (4 + n)).Value = 0 Then
            Cells(13 + sftfit2, (4 + n)).Value = vbNullString
        ElseIf Cells(7, (4 + n)).Value = 1 Then
            Cells(13 + sftfit2, (4 + n)).Value = vbNullString
        End If
        
        Cells(3, (4 + n)).FormulaR1C1 = "=(R12C101 - R13C101 - R14C101 - R2C)" ' KE
    Next
    
    Cells(8, 101).Value = Cells(8, 101).Value + 1     ' means already fit once
    
    If startR > 21 + sftfit Then
        Range(Cells(23 + sftfit + numData, 5), Cells(2 + numData + startR - 1, 55)).ClearContents
    End If
    
    If endR < numData + 20 + sftfit Then
        Range(Cells(2 + numData + endR + 1, 5), Cells(2 * numData + 22 + sftfit, 55)).ClearContents
    End If
    
    Call descriptInitialFit
    
    If StrComp(strl(1), "Pe", 1) = 0 Then
        Cells(2, 4).Value = "PE"
        Range(Cells(3, 5), Cells(3, 55)).ClearContents
    ElseIf StrComp(strl(1), "Po", 1) = 0 Then
        Cells(2, 4).Value = "Po"
        Range(Cells(3, 5), Cells(3, 55)).ClearContents
    End If
    
    Call GetOutFit
End Sub

Sub FitSigmoid()
    Dim rng As Range, dataFit As Range

    If startR > 21 + sftfit Then        ' remove =
        If IsEmpty(Cells(startR - 1, 3)) = False Then
            Range(Cells(21 + sftfit, 3), Cells(startR - 1, 5)).ClearContents
            Cells(8, 101).Value = 0
        ElseIf IsEmpty(Cells(startR, 3)) = True Then
            Cells(8, 101).Value = 0
        End If
    ElseIf startR <= 21 + sftfit Then
        If IsEmpty(Cells(startR, 3)) = True Then Cells(8, 101).Value = 0
    End If
    
    If endR < numData + 20 + sftfit Then        ' remove =
        If IsEmpty(Cells(endR + 1, 3)) = False Then
            Range(Cells(endR + 1, 3), Cells(numData + 20 + sftfit, 5)).ClearContents
            Cells(8, 101).Value = 0
        ElseIf IsEmpty(Cells(endR, 3)) = True Then
            Cells(8, 101).Value = 0
        End If
    ElseIf endR >= numData + 20 + sftfit Then
        If IsEmpty(Cells(endR, 3)) = True Then Cells(8, 101).Value = 0
    End If
    
    If Cells(8, 101).Value = 0 Then
        Call descriptSigfit  ' initial parameters before the first fit
        'Debug.Print strBG2, "strBG2"     ' v9.07: dev trace off (Immediate-window buffer)
        If strBG2 = "co" Then Call descriptGConv
    End If

'   single sigmoid
    If Cells(startR, 2).Value > Cells(endR, 2).Value Then   ' equivalent to EF
        Cells(startR, 3).FormulaR1C1 = "= (((R2C2 + R3C2 * (RC[-2] - R2C5)) + (R4C2 * (RC[-2] - R2C5)^2) + (R5C2 * (RC[-2] - R2C5)^3)) +  ((R2C3 + (R3C3 * (RC[-2] - R2C5))  + (R4C3 * (RC[-2] - R2C5)^2) + (R5C3 * (RC[-2] - R2C5)^3)) / (1 + EXP(-(RC[-2] - R2C5) * 11604.86 / R4C5))))"
    Else    ' in case work function cutoff
        Cells(startR, 3).FormulaR1C1 = "= (((R2C2 + R3C2 * (RC[-2] - R2C5)) + (R4C2 * (RC[-2] - R2C5)^2) + (R5C2 * (RC[-2] - R2C5)^3)) + ((R2C3 + (R3C3 * (RC[-2] - R2C5))  + (R4C3 * (RC[-2] - R2C5)^2) + (R5C3 * (RC[-2] - R2C5)^3)) / (1 + EXP((RC[-2] - R2C5) * 11604.86 / R4C5))))"
    End If

    Range(Cells(startR, 3), Cells(endR, 3)).FillDown
    Cells(startR, 4).FormulaR1C1 = "=((RC[-2] - RC[-1])^2)"
    Range(Cells(startR, 4), Cells(endR, 4)).FillDown
    
    Cells(startR, 5).FormulaR1C1 = "=(RC[-3] - RC[-2])"     ' residual
    Range(Cells(startR, 5), Cells(endR, 5)).FillDown
    Cells(20 + sftfit, 5).Value = "Residual (%)"

    Cells(startR, 5).FormulaR1C1 = "=100*(RC2 - RC3)/abs(RC2)"    ' residual percentage
    Range(Cells(startR, 5), Cells(endR, 5)).FillDown
    Cells(20 + sftfit, 6).Value = "Residual"
    Cells(startR, 6).FormulaR1C1 = "=(RC2 - RC3)"   ' residual
    Range(Cells(startR, 6), Cells(endR, 6)).FillDown

    Cells(20 + sftfit, 7).Value = "Abbe diff"
    Cells(startR, 7).FormulaR1C1 = "=(R[1]C[-1] - RC[-1])"    ' Abbe
    Range(Cells(startR, 7), Cells(endR - 1, 7)).FillDown

    Cells(21 + sftfit2, 2).FormulaR1C1 = "=(SUM(R" & (21 + sftfit) & "C4:R" & (20 + sftfit + numData) & "C4)) /(" & (endR - startR + 1) & ")" 'Sum of LS4
    Cells(22 + sftfit2, 2).FormulaR1C1 = "=(0.5 * sumsq(R" & startR & "C7:R" & endR - 1 & "C7)/sumsq(R" & startR & "C6:R" & endR & "C6))"
    Cells(23 + sftfit2, 2).FormulaR1C1 = "=SUM(R" & startR & "C6:R" & endR & "C6)/SUM(R" & startR & "C2:R" & endR & "C2)"  ' fractional misfit (R-factor)
    Cells(24 + sftfit2, 2).FormulaR1C1 = "=1-((abs(" & (startR - endR) & "))/(abs(" & (startR - endR) & ")-1-R16C101))*SUMSQ(R" & startR & "C6:R" & endR & "C6)/SUMSQ(R" & startR & "C2:R" & endR & "C2)"  ' R-Squared

    If Cells(5 + sftfit2, 1).Font.Italic = "True" Then ' Abbe criterion
        Cells(5 + sftfit2, 2).FormulaR1C1 = "=1-(0.5 * sumsq(R" & startR & "C7:R" & endR - 1 & "C7)/sumsq(R" & startR & "C6:R" & endR & "C6))"
        ' Abbe uses a difference from 1 because the unity indicates goodness of fit!
    Else    ' reduced chi squared
        Cells(5 + sftfit2, 2).Value = "=SUM(R" & startR & "C4:R" & endR & "C4)/(" & Abs(startR - endR) + 1 & ")"
    End If

    For Each rng In Range(Cells(2, 3), Cells(6, 4)).Cells
        If IsNumeric(rng.Value) = False Then
            rng.Value = 0
        End If
    Next
    
    Call SolverSetup
    SolverOk SetCell:=Cells(5 + sftfit2, 2), MaxMinVal:=2, ValueOf:="0", ByChange:=Range(Cells(2, 2), Cells(8, 5))
    
    If Cells(2, 3).Font.Bold = "True" Then  ' Int. Dos
        SolverAdd CellRef:=Cells(2, 3), Relation:=2, FormulaText:=Cells(2, 3)
    Else
        SolverAdd CellRef:=Cells(2, 3), Relation:=1, FormulaText:=2 * Abs(Cells(3, 101).Value - Cells(2, 101).Value)
        SolverAdd CellRef:=Cells(2, 3), Relation:=3, FormulaText:=0
    End If

    If Cells(3, 3).Font.Bold = "True" Then  ' Slope dos
        SolverAdd CellRef:=Cells(3, 3), Relation:=2, FormulaText:=Cells(3, 3)
    Else
        SolverAdd CellRef:=Cells(3, 3), Relation:=1, FormulaText:=Abs(Cells(3, 101).Value - Cells(2, 101).Value)
        SolverAdd CellRef:=Cells(3, 3), Relation:=3, FormulaText:=-1 * Abs(Cells(3, 101).Value - Cells(2, 101).Value)
    End If

    If Cells(4, 3).Font.Bold = "True" Then  ' 3rd dos
        SolverAdd CellRef:=Cells(4, 3), Relation:=2, FormulaText:=Cells(4, 3)
    Else
'        SolverAdd CellRef:=Cells(4, 3), Relation:=1, FormulaText:=Abs(Cells(3, 3)) / 10
'        SolverAdd CellRef:=Cells(4, 3), Relation:=3, FormulaText:=-1 * Abs(Cells(3, 3)) / 10
    End If
    
    If Cells(5, 3).Font.Bold = "True" Then  ' 4th dos
        SolverAdd CellRef:=Cells(5, 3), Relation:=2, FormulaText:=Cells(5, 3)
    Else
'        SolverAdd CellRef:=Cells(5, 3), Relation:=1, FormulaText:=Abs(Cells(4, 2)) / 10
'        SolverAdd CellRef:=Cells(5, 3), Relation:=3, FormulaText:=-1 * Abs(Cells(4, 2)) / 10
    End If
    
    If Cells(2, 2).Font.Bold = "True" Then  ' Int BG
        SolverAdd CellRef:=Cells(2, 2), Relation:=2, FormulaText:=Cells(2, 2)
    Else
        SolverAdd CellRef:=Cells(2, 2), Relation:=1, FormulaText:=Cells(2, 101).Value * 2
        SolverAdd CellRef:=Cells(2, 2), Relation:=3, FormulaText:=0
    End If

    If Cells(3, 2).Font.Bold = "True" Then  ' slope bg
        SolverAdd CellRef:=Cells(3, 2), Relation:=2, FormulaText:=Cells(3, 2)
    Else
        SolverAdd CellRef:=Cells(3, 2), Relation:=1, FormulaText:=10
        SolverAdd CellRef:=Cells(3, 2), Relation:=3, FormulaText:=-10
    End If

    If Cells(4, 2).Font.Bold = "True" Then  ' poly 2nd bg
        SolverAdd CellRef:=Cells(4, 2), Relation:=2, FormulaText:=Cells(4, 2)
    Else
'        SolverAdd CellRef:=Cells(4, 2), Relation:=1, FormulaText:=Abs(Cells(3, 2)) / 10
'        SolverAdd CellRef:=Cells(4, 2), Relation:=3, FormulaText:=-1 * Abs(Cells(3, 2)) / 10
    End If

    If Cells(5, 2).Font.Bold = "True" Then  ' poly 3rd bg
        SolverAdd CellRef:=Cells(5, 2), Relation:=2, FormulaText:=Cells(5, 2)
    Else
'        SolverAdd CellRef:=Cells(5, 2), Relation:=1, FormulaText:=Abs(Cells(4, 2)) / 10
'        SolverAdd CellRef:=Cells(5, 2), Relation:=3, FormulaText:=-1 * Abs(Cells(4, 2)) / 10
    End If

    SolverAdd CellRef:=Cells(8, 2), Relation:=3, FormulaText:=0.0001    ' Norm fd

    If Cells(2, 5).Font.Bold = "True" Then  ' BE
        SolverAdd CellRef:=Cells(2, 5), Relation:=2, FormulaText:=Cells(2, 5)
    Else
        SolverAdd CellRef:=Cells(2, 5), Relation:=1, FormulaText:=Cells(9 + sftfit2, 2)   ' max
        SolverAdd CellRef:=Cells(2, 5), Relation:=3, FormulaText:=Cells(8 + sftfit2, 2)   ' min
    End If
    
    SolverAdd CellRef:=Cells(3, 5), Relation:=2, FormulaText:=Cells(3, 5)

    If Cells(4, 5).Font.Bold = "True" Then  ' Temp
        SolverAdd CellRef:=Cells(4, 5), Relation:=2, FormulaText:=Cells(4, 5)
    Else
        SolverAdd CellRef:=Cells(4, 5), Relation:=1, FormulaText:=10000
        SolverAdd CellRef:=Cells(4, 5), Relation:=3, FormulaText:=0
    End If
    
    SolverAdd CellRef:=Cells(5, 5), Relation:=2, FormulaText:=Cells(5, 5)
    SolverAdd CellRef:=Cells(6, 5), Relation:=2, FormulaText:=0.1   ' Gauss width
    SolverSolve UserFinish:=True
    Call ScreenOff
    SolverFinish KeepFinal:=1
    Call ScreenOff
    
SkipInitialSig:

    p = startR + Cells(10, 101).Value
    q = endR - Cells(10, 101).Value
    
    If strBG2 = "fi" Then GoTo SkipGCSig
    
    Cells(p, 8).FormulaR1C1 = "= RC100*(R8C5)"
    Range(Cells(p, 8), Cells(q, 8)).FillDown
    Cells(p, 9).FormulaR1C1 = "=((RC2 - RC[-1])^2)"
    Range(Cells(p, 9), Cells(q, 9)).FillDown
    Cells(6 + sftfit2, 2).FormulaR1C1 = "=SUM(R" & p & "C9:R" & q & "C9)/(" & Abs(p - q) + 1 & ")"
    Cells(p, 10).FormulaR1C1 = "=(RC2 - RC[-2])"
    Range(Cells(p, 10), Cells(q, 10)).FillDown
    Range(Cells(startR, 8), Cells(p - 1, 12)).ClearContents
    Range(Cells(q + 1, 8), Cells(endR, 12)).ClearContents
    Cells(20 + sftfit, 10).Value = "Residual (%)"
    Cells(p, 10).FormulaR1C1 = "=100*(RC2 - RC8)/abs(RC2)"    ' residual percentage
    Range(Cells(p, 10), Cells(q, 10)).FillDown
    Cells(20 + sftfit, 11).Value = "Residual"
    Cells(p, 11).FormulaR1C1 = "=(RC2 - RC8)"   ' residual
    Range(Cells(p, 11), Cells(q, 11)).FillDown
    Cells(20 + sftfit, 12).Value = "Abbe diff"
    Cells(p, 12).FormulaR1C1 = "=(R[1]C[-1] - RC[-1])"    ' Abbe
    Range(Cells(p, 12), Cells(q - 1, 12)).FillDown

    Cells(21 + sftfit2, 2).FormulaR1C1 = "=(SUM(R" & p & "C9:R" & q & "C9)) /(" & Abs(p - q) + 1 & ")" 'Sum of LS4
    Cells(22 + sftfit2, 2).FormulaR1C1 = "=(0.5 * sumsq(R" & p & "C12:R" & q - 1 & "C12)/sumsq(R" & p & "C11:R" & q & "C11))"

    If Cells(6 + sftfit2, 1).Font.Italic = "True" Then ' Abb criterion
        Cells(6 + sftfit2, 2).FormulaR1C1 = "=1-(0.5 * sumsq(R" & p & "C12:R" & q - 1 & "C12)/sumsq(R" & p & "C11:R" & q & "C11))"
        ' Abbe uses a difference from 1 because the unity indicates goodness of fit!
    Else    ' reduced chi squared
        Cells(6 + sftfit2, 2).Value = "=SUM(R" & p & "C9:R" & q & "C9)/(" & Abs(p - q) + 1 & ")"
    End If

    If Cells(6, 5).Value <= 0.01 Then Cells(6, 5).Value = 1
    
    Call SolverSetupEF
    
    If Cells(6 + sftfit2, 1).Font.Bold = "True" Then
        SolverOk SetCell:=Cells(6 + sftfit2, 2), MaxMinVal:=2, ValueOf:="0", ByChange:=Range(Cells(2, 2), Cells(8, 5))
        
        SolverAdd CellRef:=Cells(3, 3), Relation:=1, FormulaText:=Abs(Cells(3, 101).Value - Cells(2, 101).Value)    ' slope dos
        SolverAdd CellRef:=Cells(3, 2), Relation:=1, FormulaText:=10    ' slope bg
        SolverAdd CellRef:=Cells(3, 3), Relation:=3, FormulaText:=-1 * Abs(Cells(3, 101).Value - Cells(2, 101).Value)   ' 'slope dos
        SolverAdd CellRef:=Cells(3, 2), Relation:=3, FormulaText:=-10   ' slope bg
        SolverAdd CellRef:=Cells(2, 3), Relation:=1, FormulaText:=2 * Abs(Cells(3, 101).Value - Cells(2, 101).Value)    ' int dos
        SolverAdd CellRef:=Cells(2, 3), Relation:=3, FormulaText:=0 ' int dos
        SolverAdd CellRef:=Cells(8, 2), Relation:=3, FormulaText:=0.0001
        SolverAdd CellRef:=Cells(2, 2), Relation:=1, FormulaText:=Cells(2, 101).Value * 2   ' int bg
        SolverAdd CellRef:=Cells(2, 2), Relation:=3, FormulaText:=0 'int bg
    
        For k = 2 To 8
            If Cells(k, 2).Font.Bold = "True" Then
                SolverAdd CellRef:=Cells(k, 2), Relation:=2, FormulaText:=Cells(k, 2)
            End If
        Next
    Else
        SolverOk SetCell:=Cells(6 + sftfit2, 2), MaxMinVal:=2, ValueOf:="0", ByChange:=Range(Cells(2, 5), Cells(8, 5))
    End If
    
    SolverAdd CellRef:=Cells(6, 5), Relation:=3, FormulaText:=10 * Cells(7, 103) ' min      Gaussian width to be convoluted
    SolverAdd CellRef:=Cells(6, 5), Relation:=1, FormulaText:=Cells(6, 103)   ' max
    SolverAdd CellRef:=Cells(2, 5), Relation:=3, FormulaText:=Cells(8 + sftfit2, 2)   ' min
    SolverAdd CellRef:=Cells(2, 5), Relation:=1, FormulaText:=Cells(9 + sftfit2, 2)   ' max
    SolverAdd CellRef:=Cells(4, 5), Relation:=1, FormulaText:=10000
    SolverAdd CellRef:=Cells(4, 5), Relation:=3, FormulaText:=1
    SolverAdd CellRef:=Cells(8, 5), Relation:=3, FormulaText:=0
    
    For k = 2 To 8
        If Cells(k, 5).Font.Bold = "True" Then
            SolverAdd CellRef:=Cells(k, 5), Relation:=2, FormulaText:=Cells(k, 5)
        End If
    Next
    
    SolverSolve UserFinish:=True
    Call ScreenOff
    SolverFinish KeepFinal:=1
    Call ScreenOff
    
    ' end second solver
SkipGCSig:
    
    Cells(8, 101).Value = Cells(8, 101).Value + 1     ' means already fit once
    
    Call descriptEndfit
    
    If Cells(8, 101).Value > 1 Then Call RestoreAppState: Exit Sub
    
    Set rng = dataData
    Set dataFit = dataIntData
    
    ActiveSheet.ChartObjects(1).Activate
    ActiveChart.SeriesCollection.NewSeries  '7.45
    With ActiveChart.SeriesCollection(2)
        .ChartType = xlXYScatterLinesNoMarkers
        .XValues = rng
        .Values = rng.Offset(, 2)
        .Border.ColorIndex = 33
        .Format.Line.Weight = 3
        '.Name = "fit EF (FD)"
        .Name = "='" & ActiveSheet.Name & "'!R" & (20 + sftfit) & "C3"
    End With
    
    ActiveChart.SeriesCollection.NewSeries  '7.45
    With ActiveChart.SeriesCollection(3)
        .ChartType = xlXYScatterLinesNoMarkers
        .XValues = dataFit
        .Values = dataFit.Offset(, 7)
        .Border.ColorIndex = 41
        .Format.Line.Weight = 3
        .Name = "='" & ActiveSheet.Name & "'!R" & (20 + sftfit) & "C8"
    End With
    
    ActiveSheet.ChartObjects(2).Activate
    ActiveSheet.ChartObjects(2).Chart.Axes(xlValue, xlPrimary).AxisTitle.Text = "Residual (%)"
    With ActiveChart.SeriesCollection(1)
        .ChartType = xlXYScatterLinesNoMarkers
        .XValues = rng
        .Values = rng.Offset(, 4)
        .Border.ColorIndex = 44
        .Format.Line.Weight = 3
        .Name = "='" & ActiveSheet.Name & "'!R" & (20 + sftfit) & "C5"
    End With
    
    ActiveChart.SeriesCollection.NewSeries  '7.45
    With ActiveChart.SeriesCollection(2)
        .ChartType = xlXYScatterLinesNoMarkers
        .XValues = dataFit
        .Values = dataFit.Offset(, 9)
        .Border.ColorIndex = 43
        .Format.Line.Weight = 3
        .Name = "='" & ActiveSheet.Name & "'!R" & (20 + sftfit) & "C10"
    End With
End Sub

Sub descriptEndfit()
    Dim rng As Range, dataFit As Range, dataCheck As Range, dataIntCheck As Range
    
    j = 1
    Cells(1, 5).Value = "Inf_1"
    Cells(1, 4).Value = "Name"
    Cells(2, 4).Value = "BE"
    Cells(3, 4).Value = "KE"
    Cells(4, 4).Value = "Temp"
    Cells(5, 4).Value = "Width(FD)"
    Cells(6, 4).Value = "Width(GC)"
    Cells(7, 4).Value = "Total"
    Cells(8, 4).Value = "Norm (GC)"
    
    Cells(3, 5).FormulaR1C1 = "=(" & (pe - wf - char) & " - R2C)" ' KE
    Cells(5, 5).FormulaR1C1 = "=(4.39 * R4C/11604)" ' Width     ' kT = 0.02585 eV at 300 K, 10-90% of electrons in 4.39 kT
    Cells(7, 5).FormulaR1C1 = "=sqrt(R5C5^2 + R6C5^2)" ' Width

    Cells(1, 4).Value = "Name"
    Cells(2, 4).Value = "BE"
    Cells(3, 4).Value = "KE"
    Cells(4, 4).Value = "Temp"
    Cells(5, 4).Value = "Width(FD)"
    Cells(6, 4).Value = "Width(GC)"
    Cells(7, 4).Value = "Total"
    Cells(8, 4).Value = "Norm (GC)"
    
    Cells(3, 5).FormulaR1C1 = "=(" & (pe - wf - char) & " - R2C)" ' KE
    Cells(5, 5).FormulaR1C1 = "=(4.39 * R4C/11604)" ' Width     ' kT = 0.02585 eV at 300 K, 10-90% of electrons in 4.39 kT
    Cells(7, 5).FormulaR1C1 = "=sqrt(R5C5^2 + R6C5^2)" ' Width
    'Range(Cells(4, 3), Cells(5, 3)).ClearContents
    
    Set rng = Range(Cells(startR, 1), Cells(endR, 1))
    Set dataFit = Range(Cells(p, 1), Cells(q, 1))
    
    Cells(13, 103).FormulaR1C1 = "=R12C103 + (R12C103 - R15C103)*1.5"
    Cells(12, 103).FormulaR1C1 = "=PERCENTILE(R" & (p) & "C10:R" & (q) & "C10,0.75) "
    Cells(16, 103).FormulaR1C1 = "=PERCENTILE(R" & (p) & "C10:R" & (q) & "C10,0.5) "
    Cells(15, 103).FormulaR1C1 = "=PERCENTILE(R" & (p) & "C10:R" & (q) & "C10,0.25) "
    Cells(14, 103).FormulaR1C1 = "=R15C103 - (R12C103 - R15C103)*1.5"
    Cells(17, 103).FormulaR1C1 = "=Average(R" & (p) & "C10:R" & (q) & "C10) "
    Cells(18, 103).FormulaR1C1 = "=PERCENTILE(R" & (p) & "C10:R" & (q) & "C10,0) "
    Cells(19, 103).FormulaR1C1 = "=PERCENTILE(R" & (p) & "C10:R" & (q) & "C10,1) "
    
    Range(Cells(11, 104), Cells(16, 104)).ClearContents '.Delete
    
    If ActiveSheet.ChartObjects.Count <= 2 Then GoTo SkipBarPlotEF
    
    ActiveSheet.ChartObjects(3).Activate
    With ActiveSheet.ChartObjects(3)
        With .Chart.Axes(xlValue, xlPrimary)
            .MinimumScale = ActiveSheet.ChartObjects(2).Chart.Axes(xlValue, xlPrimary).MinimumScale
            .MaximumScale = ActiveSheet.ChartObjects(2).Chart.Axes(xlValue, xlPrimary).MaximumScale
        End With

    End With
    
SkipBarPlotEF:
    
    Set dataData = rng
    Set dataIntData = dataFit
End Sub

Sub GetOutFit()
    If Not strBG2 = "fi" And Not strBG3 = "fi" And Cells(8, 101).Value > 0 Then
        Call descriptInitialFit
    End If
    
    If StrComp(strBG1, "po", 1) = 0 Then
        If StrComp(strBG2, "sh", 1) = 0 Then
            Cells(5, 2).Value = Cells(5, 2).Value + fileNum - 1
            Cells(5, 2).Font.Bold = "False"
            Range(Cells(6, 1), Cells(10, 1)).Interior.Color = RGB(156, 204, 101)   '43
            Range(Cells(6, 2), Cells(10, 2)).Interior.Color = RGB(197, 225, 165)   '35
        ElseIf StrComp(strBG2, "to", 1) = 0 Then
        Else
            Range(Cells(6, 1), Cells(7 + sftfit2 - 2, 2)).ClearContents
            Range(Cells(6, 1), Cells(7 + sftfit2 - 2, 2)).Interior.ColorIndex = xlNone
            Cells(5, 1).Value = "a3"
            Cells(27, 100).Value = "All"
            Cells(27, 101).Value = "BG total"
            Cells(27, 102).Value = "Sum peaks"
            Cells(27, 103).Value = "Sub total"
            
            If Cells(8, 101).Value > 0 Then
                Cells(28, 100).Value = IntegrationTrapezoid(Range(Cells(startR, 1), Cells(endR, 1)), Range(Cells(startR, 2), Cells(endR, 2)))
                Cells(28, 101).Value = IntegrationTrapezoid(Range(Cells(startR, 1), Cells(endR, 1)), Range(Cells(startR, 3), Cells(endR, 3)))
                Cells(28, 102).FormulaR1C1 = "=sum(R21C5:R21C" & (4 + n) & ")"
                Cells(28, 103).FormulaR1C1 = "=RC100 - RC101"
            End If
        End If
    ElseIf StrComp(strBG1, "er", 1) = 0 Then
        Range(Cells(8, 1), Cells(7 + sftfit2 - 2, 2)).ClearContents
        Range(Cells(8, 1), Cells(7 + sftfit2 - 2, 2)).Interior.ColorIndex = xlNone
        Cells(6, 1).Value = "Slope"
        Cells(7, 1).Value = "ratio R:L"
    ElseIf StrComp(strBG1, "ar", 1) = 0 Then
        Range(Cells(8, 1), Cells(7 + sftfit2 - 2, 2)).ClearContents
        Range(Cells(8, 1), Cells(7 + sftfit2 - 2, 2)).Interior.ColorIndex = xlNone
        Cells(6, 1).Value = "Slope"
        Cells(7, 1).Value = "ratio L:A"
    ElseIf StrComp(strBG1, "to", 1) = 0 Then
        Range(Cells(8, 1), Cells(7 + sftfit2 - 2, 2)).ClearContents
        Range(Cells(8, 1), Cells(7 + sftfit2 - 2, 2)).Interior.ColorIndex = xlNone
    ElseIf StrComp(strBG1, "vi", 1) = 0 Then
        Cells(7, 2).Value = vbNullString
        If Cells(8, 2).Value = vbNullString Then
            Cells(8, 1).Value = "No edge"
        ElseIf Cells(8, 2).Value < Cells(12 + sftfit2, 2).Value And Cells(8, 2).Value > Cells(11 + sftfit2, 2).Value Then
            Cells(8, 1).Value = "Pre-edge"
        Else
            Cells(8, 1).Value = "Both ends"
        End If
        Range(Cells(10, 1), Cells(7 + sftfit2 - 2, 2)).ClearContents
        Range(Cells(10, 1), Cells(7 + sftfit2 - 2, 2)).Interior.ColorIndex = xlNone
    ElseIf StrComp(strBG1, "si", 1) = 0 Then
        If StrComp(strBG2, "fi", 1) = 0 Then
            Cells(6, 5).Value = 0
        End If

        Range(Cells(9, 4), Cells(19 + sftfit2, 5)).ClearContents
        Range(Cells(9, 4), Cells(19 + sftfit2, 5)).Interior.ColorIndex = xlNone
        Range(Cells(9, 1), Cells(9, 2)).ClearContents
        Range(Cells(6, 1), Cells(7, 3)).ClearContents
        Range(Cells(6, 1), Cells(7, 3)).Interior.ColorIndex = xlNone
    Else
        If strBG2 = "ab" Then
            If j > 0 And endR > startR Then Cells(4, 3).FormulaR1C1 = SVSC_sFormula()    ' v9.09: s_SVSC (eV-1), was |B2-B3|/range
            Range(Cells(7, 1), Cells(7 + sftfit2 - 2, 2)).ClearContents
            Range(Cells(7, 1), Cells(7 + sftfit2 - 2, 2)).Interior.ColorIndex = xlNone
        Else
            Cells(6, 2).Value = fileNum
            Cells(6, 1).Value = "Iteration fit"
            Cells(5, 1).Value = "Iteration bg"
            Cells(5, 2).Font.Bold = "False"
            Range(Cells(7, 1), Cells(7 + sftfit2 - 2, 2)).ClearContents
            Range(Cells(7, 1), Cells(7 + sftfit2 - 2, 2)).Interior.ColorIndex = xlNone
        End If
    End If
    
    For n = 1 To j
        If Cells(7, (4 + n)).Value = 0 Then
            If Cells(11, (4 + n)).Value = "TG" Then
                Cells(7, (4 + n)).Font.Italic = "True"
                Cells(7, (4 + n)).Font.Underline = xlUnderlineStyleNone
                Range(Cells(9, (4 + n)), Cells(10, (4 + n))) = vbNullString
            ElseIf Cells(11, (4 + n)).Value = "EG" Then
                Cells(7, (4 + n)).Font.Italic = "True"
                Cells(7, (4 + n)).Font.Underline = xlUnderlineStyleSingle
                Range(Cells(9, (4 + n)), Cells(10, (4 + n))) = vbNullString
            ElseIf Cells(11, (4 + n)).Value = "LN" Then
                Cells(7, (4 + n)).Font.Italic = "True"
                Cells(7, (4 + n)).Font.Underline = xlUnderlineStyleDouble
                Range(Cells(8, (4 + n)), Cells(10, (4 + n))) = vbNullString
            Else
                Cells(7, (4 + n)).Font.Italic = "False"
                Cells(7, (4 + n)).Font.Underline = xlUnderlineStyleNone
                Range(Cells(8, (4 + n)), Cells(10, (4 + n))) = vbNullString
            End If
            Cells(5, (4 + n)) = vbNullString
            Cells(7, (4 + n)).Value = "Gauss"
            'Debug.Print "G"
        ElseIf Cells(7, (4 + n)).Value = 1 Then
            If Cells(11, (4 + n)).Value = "SL" Or Cells(11, (4 + n)).Value = "V" Then   ' v9.07: V keeps FWHM2 (Lorentzian width) like SL
                Cells(7, (4 + n)).Font.Italic = "True"
                Cells(7, (4 + n)).Font.Underline = xlUnderlineStyleNone
                Range(Cells(8, (4 + n)), Cells(10, (4 + n))) = vbNullString
            ElseIf Cells(11, (4 + n)).Value = "F" Then
                Cells(7, (4 + n)).Font.Italic = "True"
                Cells(7, (4 + n)).Font.Underline = xlUnderlineStyleSingle
                Range(Cells(9, (4 + n)), Cells(10, (4 + n))) = vbNullString
                Cells(5, (4 + n)) = vbNullString
            ElseIf Cells(11, (4 + n)).Value = "DSL" Then
                Cells(7, (4 + n)).Font.Italic = "True"
                Cells(7, (4 + n)).Font.Underline = xlUnderlineStyleDouble
                Range(Cells(9, (4 + n)), Cells(10, (4 + n))) = vbNullString
                Cells(5, (4 + n)) = vbNullString
            Else
                Cells(7, (4 + n)).Font.Italic = "False"
                Cells(7, (4 + n)).Font.Underline = xlUnderlineStyleNone
                Range(Cells(8, (4 + n)), Cells(10, (4 + n))) = vbNullString
                Cells(5, (4 + n)) = vbNullString
            End If
            Cells(7, (4 + n)).Value = "Lorentz"
            'Debug.Print "L"
        ElseIf Cells(11, (4 + n)) = "TGL" Then
            Range(Cells(9, (4 + n)), Cells(10, (4 + n))) = vbNullString
            Cells(7, (4 + n)).Font.Italic = "True"
            Cells(7, (4 + n)).Font.Underline = xlUnderlineStyleNone
            Cells(5, (4 + n)) = vbNullString
            'Debug.Print "TGL"
        ElseIf Cells(11, (4 + n)) = "GL" Then
            Range(Cells(8, (4 + n)), Cells(10, (4 + n))) = vbNullString
            Cells(7, (4 + n)).Font.Italic = "False"
            Cells(7, (4 + n)).Font.Underline = xlUnderlineStyleNone
            Cells(5, (4 + n)) = vbNullString
            'Debug.Print "TGL"
        Else
            If Cells(1, 2).Value = "Fit" Or Cells(1, 3).Value = "Fit" Then
                'Cells(10, (4 + n)) = vbNullString
            Else
                Range(Cells(8, (4 + n)), Cells(10, (4 + n))) = vbNullString
                'Debug.Print "G"
            End If
        End If
    Next
    
    Cells(7 + sftfit2, 1).Value = "Peak fit"
    Cells(7 + sftfit2, 2).Value = vbNullString
    If strBG1 = "si" Or strBG2 = "si" Or strBG1 = "UDF" Then
    ElseIf (strBG1 = "sh" And strBG2 = "ab") Or (strBG2 = "sh" And strBG3 = "ab") Then
        Range(Cells(6, 3), Cells(7 + sftfit2, 3)).ClearContents
        Range(Cells(6, 3), Cells(7 + sftfit2, 3)).Interior.ColorIndex = xlNone
    Else
        Range(Cells(2, 3), Cells(7 + sftfit2, 3)).ClearContents
        Range(Cells(2, 3), Cells(7 + sftfit2, 3)).Interior.ColorIndex = xlNone
    End If
    Cells(1, 1).Select
    
    Application.Calculation = xlCalculationAutomatic
    Call GetOut
End Sub

Sub EngBL()
    Dim C1 As Variant, C2 As Variant, C3 As Variant, C4 As Variant, imax As Long, SourceRangeColor1 As Long, strTest As String     ' v9.07: imax Long
    
    If ExistSheet(strSheetGraphName) Then
        Application.DisplayAlerts = False
        Worksheets(strSheetGraphName).Delete
        Application.DisplayAlerts = True
    End If
    
    wf = 26.5
    k = 0
    
    If StrComp(testMacro, "debug", 1) = 0 Then
        
    Else
        wf = Application.InputBox(Title:="Calc. 1st har. PE", Prompt:="Input the U60 gap: mm", Default:=wf, Type:=1)
        Call ScreenOff
        If wf <= 0 Or Len(wf) = 0 Then
            k = 1
            char = Application.InputBox(Title:="Calc. U60 gap", Prompt:="Input the 1st har. photon energy: eV", Default:=char, Type:=1)
            Call ScreenOff
            If char <> False Then
                If char < 0 Or char > 300 Then char = 40
            Else
                char = 40
            End If
        ElseIf wf < 25 Or wf > 200 Then
            wf = 26.5
        End If
    End If
    
    If StrComp(strMode, "GE/eV", 1) = 0 Then
        C1 = dataKeData                                      ' PE
        C2 = dataKeData.Offset(, 1)                          ' Ip
        If StrComp(Cells(1, 3).Value, "Ie", 1) = 0 Then
            C3 = dataKeData.Offset(, 2)                      ' Ie
        Else
            C3 = dataKeData.Offset(, para + 30)              ' empty Ip
        End If
        C4 = C2
        startEb = Cells(2, 1).Value
        endEb = Cells(numData + 1, 1).Value
        stepEk = Cells(3, 1).Value - Cells(2, 1).Value
        g = 0
        maxXPSFactor = 1
    Else
        startEb = Cells(12, 1).Value
        endEb = Cells(12, 1).End(xlDown).Value
        stepEk = Abs(Cells(13, 1).Value - Cells(12, 1).Value)
        numData = ((endEb - startEb) / stepEk) + 1
        g = mid$(Cells(5, 2).Value, 1, 4)
        
        C1 = Range(Cells(12, 1), Cells(12, 1).Offset(numData - 1, 0))    ' PE
        C2 = Range(Cells(12, 2), Cells(12, 2).Offset(numData - 1, 0))    ' Ip
        C3 = Range(Cells(12, 3), Cells(12, 3).Offset(numData - 1, 0))    ' Ie
        C4 = C2
        maxXPSFactor = 1000000000000#
    End If
    
    Worksheets.Add().Name = strSheetGraphName
    Set sheetGraph = Worksheets(strSheetGraphName)
    sheetGraph.Activate
    
    If k = 0 Then
        Cells(3, 2).Value = wf
        Cells(41, para + 14).FormulaR1C1 = "= " & a0 & " + " & a1 & " * Exp(" & a2 & " * R3C2)"    ' B (T)
        Cells(42, para + 14).FormulaR1C1 = "= 0.934 * " & lambda & " * (R41C" & (para + 14) & ")"                          ' K
        Cells(4, 2).FormulaR1C1 = "=950 * ((" & gamma & ") ^ 2) / (((((R42C" & (para + 14) & ") ^ 2) / 2) + 1) * " & lambda & ")" ' 1st har.
        char = Cells(4, 2).Value
        [A4:A4].Interior.ColorIndex = 45
        [B4:C4].Interior.ColorIndex = 44
        [A3:A3].Interior.ColorIndex = 3
        [B3:C3].Interior.ColorIndex = 38
    Else
        Cells(4, 2).Value = char
        Cells(42, para + 14).FormulaR1C1 = "= Sqrt((((950 *((" & gamma & ")^2))/(R4C2 * " & lambda & "))-1) * 2)"    ' K
        Cells(41, para + 14).FormulaR1C1 = "= R42C" & (para + 14) & "/(" & lambda & " * 0.934)"                            ' B (T)
        Cells(3, 2).FormulaR1C1 = "=(Ln((R41C" & (para + 14) & " - " & a0 & ")/(" & a1 & ")))/(" & a2 & ")"   ' 1st har.
        wf = Cells(3, 2).Value
        [A3:A3].Interior.ColorIndex = 45
        [B3:C3].Interior.ColorIndex = 44
        [A4:A4].Interior.ColorIndex = 3
        [B4:C4].Interior.ColorIndex = 38
    End If

    Cells(2, 1).Value = "PE shifts"
    Cells(2, 2).Value = pe
    Cells(3, 1).Value = "U60 gap"
    Cells(3, 3).Value = "mm"
    Cells(4, 1).Value = "1st har."
    Cells(4, 3).Value = "eV"
    Cells(41, para + 13).Value = "B (T)"
    Cells(42, para + 13).Value = "K"
    Cells(5, 1).Value = "Start PE"
    Cells(6, 1).Value = "End PE"
    Cells(7, 1).Value = "Step PE"
    Cells(8, 1).Value = "# scan"
    Cells(5, 2).Value = startEb
    Cells(6, 2).Value = endEb
    Cells(7, 2).Value = stepEk
    Cells(8, 2).Value = 1
    Cells(9, 1).Value = "Offset/multp"
    Cells(9, 2).Value = off
    Cells(9, 3).Value = multi
    Cells(10, 1).Value = "PE"
    Cells(10, 2).Value = "+shift"
    Cells(10, 3).Value = "Ab"
    strl(0) = "Photon energy (eV)"
    strl(1) = "Pe"
    strl(2) = "Sh"
    strl(3) = "Ab"
    [C2:C2].Value = "eV"
    [C5:C7].Value = "eV"
    [C8:C8].Value = "times"
    [A2:A2].Interior.ColorIndex = 3
    [B2:C2].Interior.ColorIndex = 38
    [A5:A8].Interior.ColorIndex = 41
    [B5:C8].Interior.ColorIndex = 37
    [A9:A9].Interior.ColorIndex = 43
    [B9:C9].Interior.ColorIndex = 35
    
    For n = 1 To numData
        C2(n, 1) = C2(n, 1) * maxXPSFactor  ' pA unit
        
        If IsNumeric(C3(n, 1)) = True Then
            If C3(n, 1) > 0 Then
            Else
                C3(n, 1) = 100
            End If
        Else
            C3(n, 1) = 100
        End If
        
        C4(n, 1) = (C2(n, 1) / C3(n, 1)) * 100 ' normalized to 100mA
    Next
    
    Range(Cells(11, 1), Cells(10 + numData, 1)) = C1
    Range(Cells(11, 3), Cells(10 + numData, 3)) = C4
    Cells(11, 2).FormulaR1C1 = "=R2C2 + RC[-1]"
    Range(Cells(11, 2), Cells(10 + numData, 2)).FillDown
    
    imax = numData + 10
    Cells(10 + (imax), 1).FormulaR1C1 = "=R[-" & (imax - 1) & "]C"
    Range(Cells(10 + (imax), 1), Cells((2 * imax) - 1, 1)).FillDown
    Cells(10 + (imax), 2).FormulaR1C1 = "=R2C + R[-" & (imax - 1) & "]C[-1]"
    Range(Cells(10 + (imax), 2), Cells((2 * imax) - 1, 2)).FillDown
    Cells(10 + (imax), 3).FormulaR1C1 = "= (R[-" & (imax - 1) & "]C - R9C[-1]) *R9C"
    Range(Cells(10 + (imax), 3), Cells((2 * imax) - 1, 3)).FillDown
    Set dataData = Range(Cells(10 + (imax), 2), Cells(10 + (imax), 2).Offset(numData - 1, 1))
    startEb = Application.Floor(Cells(10 + (imax), 2).Value, char)
    endEb = Application.Ceiling(Cells(9 + (imax) + numData, 2).Value, char)
    
    Call AddEmbeddedChart(strSheetGraphName)
    ActiveChart.ChartType = xlXYScatterLinesNoMarkers 'xlXYScatterSmoothNoMarkers
    ActiveChart.SetSourceData Source:=dataData, PlotBy:=xlColumns
    ActiveChart.SeriesCollection(1).Name = "Ip"
    ActiveChart.ChartTitle.Delete
    
    With ActiveChart.Axes(xlCategory)
        .HasTitle = True
        .AxisTitle.Text = strl(0)
        .AxisTitle.Font.Size = 12
        .AxisTitle.Font.Bold = False
        .HasMajorGridlines = True
        .MajorUnit = (char)
        .MinimumScale = startEb
        .MaximumScale = endEb
    End With
    
    With ActiveChart.Axes(xlValue)
        .HasTitle = True
        .AxisTitle.Text = "Ip (pA/100mA)"
        .AxisTitle.Font.Size = 12
        .AxisTitle.Font.Bold = False
        If StrComp(testMacro, "debug", 1) = 0 Then
            .ScaleType = xlScaleLinear
        Else
            .HasMinorGridlines = True
            .MinorUnit = 1
            .MinimumScale = 1
            .ScaleType = xlScaleLogarithmic
        End If
    End With
    
    With ActiveSheet.ChartObjects(1)
        .Top = 20
        .Left = 200
        .Width = (550 * windowRatio) / windowSize
        .Height = 500 / windowSize
        .Chart.Legend.Delete
    End With
    
    SourceRangeColor1 = ActiveChart.SeriesCollection(1).Border.Color
    Range(Cells(10, 1), Cells(10, 2)).Interior.Color = SourceRangeColor1
    Range(Cells(9 + (imax), 1), Cells(9 + (imax), 2)).Interior.Color = SourceRangeColor1
    strTest = mid$(strSheetGraphName, InStr(strSheetGraphName, "_") + 1, Len(strSheetGraphName) - 6)
    Cells(8 + (imax), 2).Value = strTest + ".xlsx"
    Cells(9 + (imax), 1).Value = strl(1) + strTest
    Cells(9 + (imax), 2).Value = strl(2) + strTest
    Cells(9 + (imax), 3).Value = strl(3) + strTest

    Call SheetCheckGenerator
End Sub

Sub HigherOrderCheck()
    Dim strhighpe As String, C1 As Variant, strcheck As String
    
    strhighpe = Cells(2, 3).Value
    
    If Len(strhighpe) < 4 Then Call RestoreAppState: Exit Sub
    
    If mid$(strhighpe, 1, 1) = ";" And mid$(strhighpe, Len(strhighpe) - 2, 3) = " eV" Then
        n = 1
        j = 0
        strcheck = mid$(strhighpe, 2, Len(strhighpe) - 4)
        
        For iRow = 1 To Len(strcheck)
            strLabel = mid$(strcheck, iRow, 1)

            If IsNumeric(strLabel) = False Then
                If strLabel = ";" Or strLabel = "." Then
                Else
                    Call RestoreAppState: Exit Sub
                End If
            End If
        Next

        If InStr(1, strcheck, ";", 1) > 0 Then
            C1 = Split(strcheck, ";")
            If UBound(C1) > 8 Then Call RestoreAppState: Exit Sub  ' limit of higher order or ghost is 8
            For n = LBound(C1) To UBound(C1)
                If CSng(C1(n)) > 0 Then
                    ReDim Preserve highpe(j + 1)
                    highpe(j + 1) = CSng(C1(n))
                    j = j + 1
                End If
            Next
        Else
            If CSng(strcheck) > 0 Then
                ReDim Preserve highpe(j + 1)
                highpe(j + 1) = CSng(strcheck)
                j = j + 1
            End If
        End If
    End If
End Sub

Sub FormatData()   ' this is a template for data loading.
    Dim iniRow As Long, endRow As Long, totalDataPoints As Long, eneCol As Long, speCol As Long, cnt As Long, msgap As Long
    
    If StrComp(strMode, "CLAM2", 1) = 0 Then        ' XPS mode for CLAM2 user defined
        strMode = "KE/eV"
        peX = CInt(mid$(Cells(8, 1).Value, 19, (Len(Cells(8, 1).Value) - 18 - 2)))
        If graphexist = 0 Then
            off = 0
            multi = 0.000000000001
        End If
    ElseIf StrComp(strMode, "Photo", 1) = 0 Then    ' XAS mode for user defined
        strMode = "PE/eV"
    End If
    
    If graphexist = 0 And strMode = "KE/eV" Then
        ' if parameters are already specified in text, read from text. AlKa: 1486.6, MgKa: 1253.6 eV
        
        If peX = 0 Then
            peX = Application.InputBox(Title:="Manual input mode", Prompt:="Input a photon energy [eV] or cancel to switch AES mode", Default:=600, Type:=1)
            Call ScreenOff
        End If
        
        pe = peX
            
        If pe <= 0 Then
            strMode = "AE/eV"
        End If
        
        wf = 4
        char = 0
        
        ' initialize parameters adjustable
        ncomp = 0
        highpe(0) = pe
        ' optional parameters
        cae = 100       ' pass energy
        g = 1200        ' grating line density
    End If
    
    If strMode = "KE/eV" Then
        ' Data position specified here by row and column in text data
        eneCol = 1  ' kinetic energy column
        speCol = 7  ' photoelectron spectral column
    
        iniRow = 22                     ' initial row position in text data at 22 row
        endRow = Cells(iniRow, speCol).End(xlDown).Row
        numData = endRow - iniRow + 1
        msgap = 3   ' gap between multple scanned data
    ElseIf strMode = "PE/eV" Then
        If Cells(7, 7).Value = "If/Ip" Then
            eneCol = 1  ' photon energy column
            speCol = 7  ' TFY spectral column
        Else
            eneCol = 1  ' photon energy column
            speCol = 5  ' TEY spectral column
        End If
    
        iniRow = 12                     ' initial row position in text data at 12 row
        endRow = Cells(iniRow, speCol).End(xlDown).Row
        numData = endRow - iniRow + 1
        msgap = 3   ' gap between multple scanned data
    Else
        ' Data position specified here by row and column in text data
        eneCol = 1  ' kinetic energy column
        speCol = 7  ' photoelectron spectral column
    
        iniRow = 22                     ' initial row position in text data
        endRow = Cells(iniRow, speCol).End(xlDown).Row
        numData = endRow - iniRow + 1
        msgap = 3   ' gap between multple scanned data
    End If
    
    ' Check multiple scanned data
    cnt = 0
    Do
        endRow = iniRow + (numData + msgap) * cnt + numData - 1
        If IsEmpty(Cells(endRow, speCol)) = True Then Exit Do
        cnt = cnt + 1
    Loop
    
    iniRow = iniRow + (numData + msgap) * (cnt - 1)
    endRow = iniRow + numData - 1
    scanNum = cnt
    'Debug.Print cnt, iniRow, endRow, numData
    
    Set dataKeData = Range(Cells(iniRow, eneCol), Cells(endRow, eneCol))  ' x-axis: kinetic energy
    Set dataIntData = dataKeData.Offset(, speCol - 1)                  ' y-axis: spectral intensity
    
    Set dataData = Union(dataKeData, dataIntData)
    
    ' measurement parameters
    startEk = Cells(iniRow, eneCol).Value       ' start kinetic energy
    endEk = Cells(endRow, eneCol).Value         ' end kinetic energy
    stepEk = Cells(iniRow + 1, eneCol).Value - Cells(iniRow, eneCol).Value      ' step of energy
    
    numData = CInt(((endEk - startEk) / stepEk) + 1)  ' number of points
End Sub

Sub KeBL()
    Dim C1 As Variant, s As Variant
    
    If graphexist = 0 Then
        If Cells(1, 2).Value = "AlKa" Then  ' cell to specify the mode of XPS X-ray source
            pe = 1486.6
            multi = 1
        ElseIf Cells(1, 2).Value = "MgKa" Then  ' cell to specify the mode of XPS X-ray source
            pe = 1253.6
            multi = 1
        ElseIf strMode = "KE/eV" Or strMode = "BE/eV" Then
            If StrComp(testMacro, "debug", 1) = 0 Then
                If peX = 0 Then
                    If IsEmpty(Cells(1, 2).Value) = False Then
                        If StrComp(mid$(Cells(1, 2).Value, 1, 3), "PE:", 1) = 0 And StrComp(mid$(Cells(1, 2).Value, Len(Cells(1, 2).Value) - 1, 2), "eV", 1) = 0 Then
                            If IsNumeric(mid$(Cells(1, 2).Value, 4, Len(Cells(1, 2).Value) - 5)) Then
                                peX = CSng(mid$(Cells(1, 2).Value, 4, Len(Cells(1, 2).Value) - 5))
                                multi = 1
                            Else
                                peX = Application.InputBox(Title:="Manual input mode", Prompt:="Input a photon energy [eV] or cancel to switch AES mode", Default:=650, Type:=1)
                                Call ScreenOff
                            End If
                        Else
                            peX = Application.InputBox(Title:="Manual input mode", Prompt:="Input a photon energy [eV] or cancel to switch AES mode", Default:=650, Type:=1)
                            Call ScreenOff
                        End If
                    Else
                        peX = Application.InputBox(Title:="Manual input mode", Prompt:="Input a photon energy [eV] or cancel to switch AES mode", Default:=650, Type:=1)
                        Call ScreenOff
                    End If
                End If
                pe = peX
            Else
                If IsEmpty(Cells(1, 2).Value) = False Then
                    If StrComp(mid$(Cells(1, 2).Value, 1, 3), "PE:", 1) = 0 And StrComp(mid$(Cells(1, 2).Value, Len(Cells(1, 2).Value) - 1, 2), "eV", 1) = 0 Then
                        If IsNumeric(mid$(Cells(1, 2).Value, 4, Len(Cells(1, 2).Value) - 5)) Then
                            peX = CSng(mid$(Cells(1, 2).Value, 4, Len(Cells(1, 2).Value) - 5))
                            multi = 1
                        Else
                            peX = Application.InputBox(Title:="Manual input mode", Prompt:="Input a photon energy [eV] or cancel to switch AES mode", Default:=650, Type:=1)
                            Call ScreenOff
                        End If
                    Else
                        peX = Application.InputBox(Title:="Manual input mode", Prompt:="Input a photon energy [eV] or cancel to switch AES mode", Default:=650, Type:=1)
                        Call ScreenOff
                    End If
                Else
                    peX = Application.InputBox(Title:="Manual input mode", Prompt:="Input a photon energy [eV] or cancel to switch AES mode", Default:=650, Type:=1)
                    Call ScreenOff
                End If
                pe = peX
            End If
            highpe(0) = pe
            If pe <= 0 Then
                Cells(1, 1).Value = "AE/eV"
                strMode = "AE/eV"
            End If
            multi = 1
        End If
        
        If strMode = "BE/eV" Then
            wf = 4
        ElseIf strMode = "QE/eV" Then
            wf = 1
        Else
            wf = 4
        End If
        
        char = 0
        cae = 100
        off = 0
        ncomp = 0
    End If
    
    numData = ActiveSheet.UsedRange.Rows.Count - 1
    C1 = Range(Cells(2, 1), Cells(numData + 1, 3))
    
    If numData > 1 And IsNumeric(C1(1, 1)) Then
        For Each s In C1
            If IsEmpty(C1(numData, 1)) = False And IsEmpty(C1(numData, 2)) = False Then
                If IsNumeric(C1(numData, 1)) And IsNumeric(C1(numData, 2)) Then Exit For
            End If
            numData = numData - 1
        Next
    Else
        ' KeBL requires more than 1 data row below the header (row 1), with
        ' A2 numeric (the first energy value) - e.g. a sheet with only a
        ' header row, or a single data row, or a non-numeric A2, fails this
        ' check silently. A prior session added a MsgBox here (debug-mode
        ' only) to make that failure visible during batch runs - but a
        ' MsgBox is itself a blocking modal dialog, and debugAll's whole
        ' batch loop runs with testMacro set to "debug" specifically so it
        ' can proceed unattended through every other MsgBox in this file
        ' (every one of which is suppressed, not shown, when testMacro
        ' starts with "debug" - this was the one place that pattern got
        ' inverted). In an unattended/batch run this froze the ENTIRE
        ' debugAll loop right here, waiting for a click that never comes,
        ' on every file where KeBL hit this fallback - which is exactly
        ' this file's own "raw MultiPak CSV -> xlsx conversion completes,
        ' but nothing after it ever runs" symptom, just one call deeper:
        ' the per-region .txt files ExportPHI writes are themselves reopened
        ' and reprocessed through this same KeBL path later in the batch.
        ' Debug.Print keeps the diagnostic visible in the Immediate window
        ' without blocking.
        Debug.Print "KeBL: skipped """ & ActiveWorkbook.Name & """ - found " & numData & " data row(s) below the header (needs >1) or A2 is not numeric."
        Call GetOut
        Call RestoreAppState: Exit Sub
    End If

    startEk = Cells(2, 1).Value
    endEk = Cells(numData + 1, 1).Value
    stepEk = Cells(3, 1).Value - Cells(2, 1).Value

    Set dataData = Range(Cells(2, 1), Cells(numData + 1, 2))
    Set dataKeData = Range(Cells(2, 1), Cells(numData + 1, 1))
    Set dataIntData = dataKeData.Offset(, 1)
    
    If strMode = "BE/eV" Then
        If startEk < endEk Then
            C1 = Range(Cells(2, 1), Cells(numData + 1, 3))
            
            If ExistSheet("Sort_" & strSheetDataName) Then
                Application.DisplayAlerts = False
                Worksheets("Sort_" & strSheetDataName).Delete
                Application.DisplayAlerts = True
            End If
    
            Worksheets.Add().Name = "Sort_" & strSheetDataName
            Range(Cells(2, 1), Cells(numData + 1, 3)) = C1
            Range(Cells(2, 1), Cells(numData + 1, 3)).Sort key1:=Cells(2, 1), order1:=xlDescending
            Set dataData = Range(Cells(2, 1), Cells(numData + 1, 2))
            Set dataKeData = Range(Cells(2, 1), Cells(numData + 1, 1))
            Set dataIntData = dataKeData.Offset(, 1)
            startEk = Cells(2, 1).Value
            endEk = Cells(numData + 1, 1).Value
            stepEk = Cells(3, 1).Value - Cells(2, 1).Value
            Cells(1, 1).Value = strMode & "/sort"
            Cells(1, 2).Value = "Y/sort"
            Cells(1, 3).Value = "Ie/sort"
        End If
    ElseIf InStr(strMode, "E/eV") > 0 Then
        If startEk > endEk Then
            C1 = Range(Cells(2, 1), Cells(numData + 1, 3))
            
            If ExistSheet("Sort_" & strSheetDataName) Then
                Application.DisplayAlerts = False
                Worksheets("Sort_" & strSheetDataName).Delete
                Application.DisplayAlerts = True
            End If
    
            Worksheets.Add().Name = "Sort_" & strSheetDataName
            Range(Cells(2, 1), Cells(numData + 1, 3)) = C1
            Range(Cells(2, 1), Cells(numData + 1, 3)).Sort key1:=Cells(2, 1), order1:=xlAscending
            Set dataData = Range(Cells(2, 1), Cells(numData + 1, 2))
            Set dataKeData = Range(Cells(2, 1), Cells(numData + 1, 1))
            Set dataIntData = dataKeData.Offset(, 1)
            startEk = Cells(2, 1).Value
            endEk = Cells(numData + 1, 1).Value
            stepEk = Cells(3, 1).Value - Cells(2, 1).Value
            Cells(1, 1).Value = strMode & "/sort"
            Cells(1, 2).Value = "Y/sort"
            Cells(1, 3).Value = "Ie/sort"
        End If
    End If
End Sub

Sub offsetmultiple()
    Dim numCharts As Integer, myChartOBJ As ChartObject
    
    numCharts = 0
    
    For Each myChartOBJ In ActiveSheet.ChartObjects
        'If ncomp > 0 Then
            With myChartOBJ
                .Top = 150 + numCharts * (500 / windowSize)
            End With
        'End If
    
        With myChartOBJ.Chart.Axes(xlValue)
            If StrComp(Cells(10, 3).Value, "De", 1) = 0 And numCharts = 1 Then
                .MinimumScaleIsAuto = True
            Else
                If .ScaleType = xlScaleLogarithmic Then
                    .MinimumScaleIsAuto = True
                Else
                    .MinimumScale = 0
                End If
            End If
            .MaximumScaleIsAuto = True
        End With
        numCharts = numCharts + 1
    Next
End Sub

Function ExistSheetInWb(wb As Workbook, sheetName As String) As Boolean
' Same check as ExistSheet, but against an explicit workbook instead of the
' implicit ActiveWorkbook. EachComp opens a comparison workbook, then hides
' its window - and hiding the window Excel just activated hands ActiveWorkbook
' back to whichever workbook was active before (the caller), same root cause
' as MaxIpCked's "Cells(2, 2)" crash. Every ExistSheet/Sheets(...) check in
' EachComp that is meant to ask "does the comparison workbook have this
' sheet?" was actually asking the CALLER's workbook instead, so it could
' return True for a sheet that only exists in the caller and then hand that
' name to Workbooks(Target).Sheets(strCpa).Activate - which raises "Subscript
' out of range" because that sheet does not exist in Target. Use this against
' an explicit reference to the comparison workbook captured before the hide.
    Dim r As Integer
    ExistSheetInWb = False
    For r = 1 To wb.Sheets.Count
        If wb.Sheets(r).Name = sheetName Then
            ExistSheetInWb = True
            Exit For
        End If
    Next
End Function

Sub CloseCompWorkbook(ByVal wbName As String)
' v9.07: EachComp and MaxIpCked hide each comparison workbook's window right
' after opening it (so it does not flash on screen). They only read from that
' workbook, so it is now closed WITHOUT saving - the hidden window state never
' reaches the file. (Saving it, as before, stored the hidden state, so the
' file later opened hidden and looked corrupted.) Exception: a file that was
' already saved hidden by an older run (recorded in compRepairList when it was
' opened) is shown and saved once, so it is repaired on disk.
    Dim w As Window, suBefore As Boolean
    If Not WorkbookOpen(wbName) Then Exit Sub
    On Error Resume Next
    For Each w In Workbooks(wbName).Windows
        w.Visible = True
    Next w
    On Error GoTo 0
    If InStr(1, compRepairList, "|" & wbName & "|", vbTextCompare) > 0 Then
        compRepairList = Replace(compRepairList, "|" & wbName & "|", "|", , , vbTextCompare)
        ' The visible state is only taken into the save while the screen is
        ' updating - with ScreenUpdating off it could be saved hidden again.
        suBefore = Application.ScreenUpdating
        Application.ScreenUpdating = True
        Workbooks(wbName).Save
        Application.ScreenUpdating = suBefore
    End If
    Workbooks(wbName).Close SaveChanges:=False
End Sub

Sub EachComp(ByRef OpenFileName As Variant, strAna As String, fcmp As Variant, sBG As Variant, cmp As Integer, ncmp As Integer, ncomp)
    Dim SourceRangeColor1 As Long, SourceRangeColor2 As Long, strCpa As String, sheetTarget As Worksheet, strNorm As String, strTest As String
    Dim Target As Variant, C1 As Variant, C2 As Variant, C3 As Variant, C4 As Variant, imax As Long, NumSheets As Integer, peakNum As Integer, fitNum As Integer, wbTarget As Workbook
    
    If strAna = "FitRatioAnalysis" Then
        peakNum = sheetFit.Cells(3, para + 1).Value         ' # of Fit peaks
        fitNum = sheetFit.Cells(4, para + 1).Value   ' # of Fit files
    End If
        
    C3 = fcmp   ' Name of peaks
    C4 = sBG    ' Name of BGs
    C1 = Split(Results, ",")
    ReDim strl(6)
    
    For n = 0 To 6
        strl(n) = C1(n)
    Next
    
    n = cmp     ' position of comp to be continued adding
    Dim compOpened As String   ' v9.07: name of the comparison workbook this loop opened ("" if none)
    graphexist = 0
    
    For Each Target In OpenFileName
        compOpened = vbNullString
        If StrComp(Target, ActiveWorkbook.FullName, 1) = 0 Then
            graphexist = 1     ' in case the original file opens
            GoTo SkipOpen
        End If
        
        strTest = mid$(Target, InStrRev(Target, backSlash) + 1, Len(Target) - InStrRev(Target, backSlash))
        
        If Not WorkbookOpen(strTest) Then
            Workbooks.Open Target
            Call ScreenOff
            compOpened = strTest
            ' v9.07: a file saved by an older "comp" run with its window hidden
            ' opens hidden and cannot be activated - show it before Activate.
            Dim wCmp As Window
            On Error Resume Next
            For Each wCmp In Workbooks(strTest).Windows
                If Not wCmp.Visible Then compRepairList = compRepairList & "|" & strTest & "|"
                wCmp.Visible = True
            Next wCmp
            On Error GoTo 0
            Workbooks(strTest).Activate
            Call ScreenOff
            j = 0
            If Err.Number > 0 Then
                MsgBox "Error in " & Target, vbOKOnly, "Error code: " & Err.Number
                Call ScreenOff
                GoTo SkipOpen
            ElseIf StrComp(ActiveWorkbook.Name, strTest, 1) <> 0 Then
                MsgBox "Error in " & Target
                Call ScreenOff
                GoTo SkipOpen
            End If
            ' Capture an explicit reference to this workbook BEFORE hiding its
            ' window below: hiding the window Excel just activated hands
            ' ActiveWorkbook back to whichever workbook was active before this
            ' loop opened it (normally the caller) - Excel cannot leave "the
            ' active window" pointing at a hidden window. Every ExistSheet/
            ' Sheets(...) check further down in this Sub that is meant to ask
            ' "does THIS comparison workbook have this sheet?" must go through
            ' wbTarget (via ExistSheetInWb) instead of the implicit
            ' ActiveWorkbook, or it silently checks the caller's workbook
            ' instead - the root cause of the "Subscript out of range" crash
            ' at Workbooks(Target).Sheets(strCpa).Activate below.
            Set wbTarget = ActiveWorkbook
            ' Hide this window immediately - EachComp (shared by GetCompare,
            ' FitAnalysis, FitRatioAnalysis) opens/reads/closes one comparison
            ' file after another, and each Open+Activate creates/raises a
            ' genuinely separate top-level window in modern (SDI) Excel.
            ' Application.ScreenUpdating only suppresses redraws *within* a
            ' window - it can't stop a different window being created/brought
            ' forward, so every comparison file flashed on screen regardless
            ' of ScreenUpdating.
            On Error Resume Next
            wbTarget.Windows(1).Visible = False   ' v9.07: this workbook's window, not whichever is active
            On Error GoTo 0
        Else
            Workbooks(strTest).Activate
            Call ScreenOff
            Set wbTarget = ActiveWorkbook
            strLabel = ActiveSheet.Name
            j = 1
        End If

        strSheetDataName = mid$(Target, InStrRev(Target, backSlash) + 1, Len(Target) - InStrRev(Target, backSlash) - 5)
        If ExistSheetInWb(wbTarget, strSheetDataName) = False Then
            Do
                strSheetDataName = mid$(strSheetDataName, 1, Len(strSheetDataName) - 1)
                If Len(strSheetDataName) = 0 Then
                    ' This loop counts DOWN (Sheets.Count To 1), so its last
                    ' iteration is ns = 1 - but the bail-out below compared
                    ' ns to "NumSheets", a variable never assigned anywhere
                    ' above this point in the Sub (so it was stuck at its
                    ' default 0, a value ns counting down to 1 never reaches).
                    ' That made the "no Graph_ sheet found anywhere" bail-out
                    ' dead code: the loop just exhausted silently, leaving
                    ' strSheetDataName = "", which then sent the outer Do loop
                    ' into mid$(strSheetDataName, 1, Len(strSheetDataName) - 1)
                    ' with Len=0 (Length=-1) - Mid$ rejects a negative Length
                    ' with runtime error 5, crashing here instead of showing
                    ' the intended message. Checking ns = 1 (this loop's real
                    ' terminal value) restores the safety net.
                    For ns = wbTarget.Sheets.Count To 1 Step -1
                        If StrComp(mid$(wbTarget.Sheets(ns).Name, 1, 6), "Graph_", 1) = 0 Then
                            strSheetDataName = mid$(wbTarget.Sheets(ns).Name, 7, Len(wbTarget.Sheets(ns).Name) - 6)
                            'MsgBox ("No data sheet is available, but " & ActiveSheet.Name & " is found to be compared.")
                            Exit For
                        ElseIf ns = 1 Then
                            MsgBox ("No data or graph sheet are found. Check the worksheet name corresponded to the sheet names.")
                            Call ScreenOff
                            GoTo SkipOpen
                        End If
                    Next
                End If
            Loop Until ExistSheetInWb(wbTarget, "Graph_" + strSheetDataName)
        End If
        
        If StrComp(mid$(strAna, 1, 3), "Fit", 1) = 0 Then    ' FitAnalysis, FitComp, FitRatioAnalysis
            If strAna = "FitRatioAnalysis" Then
                strCpa = "Ana_" + strSheetDataName
            ElseIf mid$(strSheetFitName, 1, 9) = "Fit_Norm_" Then
                strCpa = "Fit_Norm_" + strSheetDataName
            ElseIf mid$(strSheetFitName, 1, 9) = "Fit_Edge_" Then
                strCpa = "Fit_Edge_" + strSheetDataName
            Else
                strCpa = "Fit_" + strSheetDataName
            End If
        ElseIf mid$(strSheetGraphName, 1, 11) = "Graph_Norm_" Then
            strCpa = "Graph_Norm_" + strSheetDataName    ' for Graph_Norm
        ElseIf mid$(strSheetGraphName, 1, 11) = "Graph_Edge_" Then
            strCpa = "Graph_Edge_" + strSheetDataName    ' for Graph_Norm
        Else
            strCpa = "Graph_" + strSheetDataName    ' for .xlsx
        End If
        
        Target = mid$(Target, InStrRev(Target, backSlash) + 1, Len(Target) - InStrRev(Target, backSlash) - 5) + ".xlsx"
        
        If ExistSheetInWb(wbTarget, strCpa) Then
            wbTarget.Sheets(strCpa).Activate
            If Cells(2, 1).Value = "" Then
                If j = 0 Then
                    Call CloseCompWorkbook(CStr(Target))
                Else
                    Workbooks(Target).Sheets(strLabel).Activate
                    j = 0
                End If
                GoTo SkipOpen
            End If
        Else
            NumSheets = wbTarget.Sheets.Count
            strCpa = ""
            For ns = 1 To NumSheets
                If StrComp(mid$(strAna, 1, 3), "Fit", 1) = 0 Then
                    If strAna = "FitRatioAnalysis" And mid$(wbTarget.Sheets(ns).Name, 1, 4) = "Ana_" Then
                        If ExistSheetInWb(wbTarget, mid$(wbTarget.Sheets(ns).Name, 5, Len(wbTarget.Sheets(ns).Name) - 4)) Then
                            strCpa = wbTarget.Sheets(ns).Name
                            Exit For
                        End If
                    ElseIf mid$(wbTarget.Sheets(ns).Name, 1, 9) = "Fit_Norm_" Then
                        If ExistSheetInWb(wbTarget, mid$(wbTarget.Sheets(ns).Name, 10, Len(wbTarget.Sheets(ns).Name) - 9)) Then
                            strCpa = wbTarget.Sheets(ns).Name
                            Exit For
                        End If
                    ElseIf mid$(wbTarget.Sheets(ns).Name, 1, 9) = "Fit_Edge_" Then
                        If ExistSheetInWb(wbTarget, mid$(wbTarget.Sheets(ns).Name, 10, Len(wbTarget.Sheets(ns).Name) - 9)) Then
                            strCpa = wbTarget.Sheets(ns).Name
                            Exit For
                        End If
                    Else
                        If mid$(wbTarget.Sheets(ns).Name, 1, 4) = "Fit_" Then
                            If ExistSheetInWb(wbTarget, mid$(wbTarget.Sheets(ns).Name, 5, Len(wbTarget.Sheets(ns).Name) - 4)) Then
                                strCpa = wbTarget.Sheets(ns).Name
                                Exit For
                            End If
                        End If
                    End If
                ElseIf StrComp(strAna, "Graph_Norm", 1) = 0 Then
                    If mid$(wbTarget.Sheets(ns).Name, 1, 11) = "Graph_Norm_" Then
                        If ExistSheetInWb(wbTarget, mid$(wbTarget.Sheets(ns).Name, 12, Len(wbTarget.Sheets(ns).Name) - 11)) Then
                            strCpa = wbTarget.Sheets(ns).Name
                            Exit For
                        End If
                    End If
                ElseIf StrComp(strAna, "Graph_Edge", 1) = 0 Then
                    If mid$(wbTarget.Sheets(ns).Name, 1, 11) = "Graph_Edge_" Then
                        If ExistSheetInWb(wbTarget, mid$(wbTarget.Sheets(ns).Name, 12, Len(wbTarget.Sheets(ns).Name) - 11)) Then
                            strCpa = wbTarget.Sheets(ns).Name
                            Exit For
                        End If
                    End If
                Else
                    If mid$(wbTarget.Sheets(ns).Name, 1, 6) = "Graph_" Then
                        If ExistSheetInWb(wbTarget, mid$(wbTarget.Sheets(ns).Name, 7, Len(wbTarget.Sheets(ns).Name) - 6)) Then
                            strCpa = wbTarget.Sheets(ns).Name
                            Exit For
                        End If
                    End If
                End If
            Next

            If strCpa = "" Then
                If j = 0 Then
                    Call CloseCompWorkbook(CStr(Target))
                Else
                    Workbooks(Target).Sheets(strLabel).Activate
                    j = 0
                End If
                GoTo SkipOpen
            Else
                ' strCpa was located via the fallback search above (the exact
                ' expected sheet name wasn't found in wbTarget), so - unlike
                ' the ExistSheetInWb branch above, which activates it directly
                ' - nothing has activated it yet. The strl(5) checks and the
                ' sheetTarget resolution further down both read unqualified
                ' Cells/rely on the found sheet being active, so without this
                ' they'd read whatever sheet was last active in wbTarget
                ' instead of the one just found here.
                wbTarget.Sheets(strCpa).Activate
            End If
        End If
        
        If strl(5) = 1 Then
            If Not Cells(2, 1).Value = "PE shifts" Then
                If j = 0 Then
                    Call CloseCompWorkbook(CStr(Target))
                Else
                    Workbooks(Target).Sheets(strLabel).Activate
                    j = 0
                End If
                GoTo SkipOpen
            End If
        ElseIf strl(5) = 2 Then
            If Not Cells(2, 1).Value = "PE" Then
                If j = 0 Then
                    Call CloseCompWorkbook(CStr(Target))
                Else
                    Workbooks(Target).Sheets(strLabel).Activate
                    j = 0
                End If
                GoTo SkipOpen
            End If
        ElseIf strl(5) = 3 Then
            If Not Cells(2, 1).Value = "KE shifts" Then
                If j = 0 Then
                    Call CloseCompWorkbook(CStr(Target))
                Else
                    Workbooks(Target).Sheets(strLabel).Activate
                    j = 0
                End If
                GoTo SkipOpen
            End If
        ElseIf strl(5) = 4 Then
            If Not Cells(2, 1).Value = "Shifts" Then
                If j = 0 Then
                    Call CloseCompWorkbook(CStr(Target))
                Else
                    Workbooks(Target).Sheets(strLabel).Activate
                    j = 0
                End If
                GoTo SkipOpen
            End If
        ElseIf strl(5) = 5 Then
            If Not Cells(2, 1).Value = "x offset" Then
                If j = 0 Then
                    Call CloseCompWorkbook(CStr(Target))
                Else
                    Workbooks(Target).Sheets(strLabel).Activate
                    j = 0
                End If
                GoTo SkipOpen
            End If
        End If

        If StrComp(mid$(strCpa, 1, 6), "Graph_", 1) = 0 Then
            If StrComp(mid$(strCpa, 1, 11), "Graph_Norm_", 1) = 0 Then
                If ExistSheetInWb(wbTarget, "Graph_Norm_" + strSheetDataName) Then
                    Set sheetTarget = Workbooks(Target).Worksheets("Graph_Norm_" + strSheetDataName)
                ElseIf ExistSheetInWb(wbTarget, "Graph_Norm_" + mid$(strSheetDataName, 1, 11)) Then
                    Set sheetTarget = Workbooks(Target).Worksheets("Graph_Norm_" + mid$(strSheetDataName, 1, 11))
                    strSheetDataName = mid$(strSheetDataName, 1, 11)
                Else
                    GoTo SkipOpen
                End If
'                Debug.Print "Graph_Norm_" + strSheetDataName
            ElseIf StrComp(mid$(strCpa, 1, 11), "Graph_Edge_", 1) = 0 Then
                If ExistSheetInWb(wbTarget, "Graph_Edge_" + strSheetDataName) Then
                    Set sheetTarget = Workbooks(Target).Worksheets("Graph_Edge_" + strSheetDataName)
                ElseIf ExistSheetInWb(wbTarget, "Graph_Edge_" + mid$(strSheetDataName, 1, 11)) Then
                    Set sheetTarget = Workbooks(Target).Worksheets("Graph_Edge_" + mid$(strSheetDataName, 1, 11))
                    strSheetDataName = mid$(strSheetDataName, 1, 11)
                Else
                    GoTo SkipOpen
                End If
'                Debug.Print "Graph_Norm_" + strSheetDataName
            Else
                If ExistSheetInWb(wbTarget, "Graph_" + strSheetDataName) Then
                    Set sheetTarget = Workbooks(Target).Worksheets("Graph_" + strSheetDataName)
                ElseIf ExistSheetInWb(wbTarget, "Graph_" + mid$(strSheetDataName, 1, 11)) Then
                    Set sheetTarget = Workbooks(Target).Worksheets("Graph_" + mid$(strSheetDataName, 1, 11))
                    strSheetDataName = mid$(strSheetDataName, 1, 11)
                Else
                    GoTo SkipOpen
                End If
'                Debug.Print "Graph_" + strSheetDataName
            End If
            
            If StrComp(sheetTarget.Cells(40, para + 9).Value, "Ver.", 1) = 0 Then
                iCol = para
            Else
                For iCol = 1 To 1000
                'Debug.Print sheetTarget.Cells(40, iCol + 9).Value, iCol
                    If StrComp(sheetTarget.Cells(40, iCol + 9).Value, "Ver.", 1) = 0 Then
                        Exit For
                    ElseIf iCol = 1000 Then
                        MsgBox "Graph sheet has no parameters to be compared."
                        End
                    End If
                Next
            End If
            
            If mid$(sheetTarget.Cells(40, iCol + 10).Value, 1, 4) <= 8.05 And StrComp(mid$(strAna, 1, 3), "Fit", 1) = 0 Then
                MsgBox "Macro code used in some data comparison is obsolete!"
                End
            ElseIf mid$(sheetTarget.Cells(40, iCol + 10).Value, 1, 4) >= 6.56 Then
                numData = sheetTarget.Cells(41, iCol + 12).Value
            Else
                MsgBox "Macro code used in some data comparison is obsolete!"
                End
            End If
            
            strl(4) = sheetTarget.Cells(10, 1).Value       'check whether BE/eV or KE/eV. If BE/eV, only BE graph available
        ElseIf StrComp(mid$(strCpa, 1, 4), "Fit_", 1) = 0 Then
            If StrComp(mid$(strCpa, 1, 9), "Fit_Norm_", 1) = 0 Then
                Set sheetTarget = Workbooks(Target).Worksheets("Fit_Norm_" + strSheetDataName)
                'Debug.Print "Fit_Norm_" + strSheetDataName
            ElseIf StrComp(mid$(strCpa, 1, 9), "Fit_Edge_", 1) = 0 Then
                Set sheetTarget = Workbooks(Target).Worksheets("Fit_Edge_" + strSheetDataName)
            Else
                Set sheetTarget = Workbooks(Target).Worksheets("Fit_" + strSheetDataName)
                'Debug.Print "Fit_" + strSheetDataName
            End If
            
            If StrComp(sheetTarget.Cells(19, 100).Value, "Ver.", 1) = 0 Then
                iCol = para
            Else
                MsgBox "Fit sheet has no parameters to be compared."
                End
            End If
            
            numData = sheetTarget.Cells(5, 101).Value
            
        ElseIf StrComp(mid$(strCpa, 1, 9), "Ana_", 1) = 0 Then
            'Debug.Print "Ana_" + strSheetDataName
            
            If StrComp(Cells(1, para).Value, "Parameters", 1) = 0 Then
            Else
                For iCol = 1 To 1000
                    If Cells(1, iCol).Value = "Parameters" Then
                        Exit For
                    ElseIf iCol = 1000 Then
                        MsgBox "Ana sheet has no parameters to be compared."
                        End
                    End If
                Next
                para = iCol
            End If
        End If
        
        If strAna = "FitAnalysis" Then
            peakNum = Workbooks(Target).Sheets(strCpa).Cells(8 + sftfit2, 2).Value
            C1 = Workbooks(Target).Sheets(strCpa).Range(Cells(1, 5), Cells(19 + sftfit2, 4 + peakNum))
            C2 = Workbooks(Target).Sheets(strCpa).Range(Cells(1, 1), Cells(1, 3))
            
            For iCol = 0 To peakNum - 1
                For iRow = 0 To peakNum - 1
                    If C3(3, iCol + 5) = C1(1, iRow + 1) Then                                 ' Check Name of peak
                        C3(5 + n, iCol + 5) = C1(2, iRow + 1)                                 ' BE
                        If C1(16 + sftfit2, iRow + 1) > 0 Then
                            C3(5 + n + spacer + UBound(OpenFileName), iCol + 5) = C1(16 + sftfit2, iRow + 1)      ' T.I.Area
                            C3(5 + n + 2 * (spacer + UBound(OpenFileName)), iCol + 5) = C1(17 + sftfit2, iRow + 1)  ' S.I.Area
                            C3(5 + n + 3 * (spacer + UBound(OpenFileName)), iCol + 5) = C1(18 + sftfit2, iRow + 1)    ' N.I.Area
                        Else
                            C3(5 + n + spacer + UBound(OpenFileName), iCol + 5) = 0
                            C3(5 + n + 2 * (spacer + UBound(OpenFileName)), iCol + 5) = 0  ' S.Area
                            C3(5 + n + 3 * (spacer + UBound(OpenFileName)), iCol + 5) = 0    ' N.Area
                        End If
                        
                        C3(5 + n + 4 * (spacer + UBound(OpenFileName)), iCol + 5) = C1(4, iRow + 1)     ' FWHM
                        Exit For
                    End If
                Next
            Next
    
            For p = 0 To 4
                C3(5 + (spacer + UBound(OpenFileName)) * p + n, 1) = Target
                C3(5 + (spacer + UBound(OpenFileName)) * p + n, 2) = strCpa
                C3(5 + (spacer + UBound(OpenFileName)) * p + n, 4) = Workbooks(Target).Sheets(strCpa).Cells(8 + sftfit2, 2).Value
            Next
            
            For p = 0 To 2
                C3(5 + n, peakNum + 6 + p) = C2(1, 1 + p)
            Next

            If j = 0 Then
                Call CloseCompWorkbook(CStr(Target))
            Else
                Workbooks(Target).Sheets(strLabel).Activate
                j = 0
            End If
            
            n = n + 1
            GoTo SkipOpen
        ElseIf strAna = "FitRatioAnalysis" Then
            Dim spacera As Integer
            Dim peakNuma As Integer
            Dim fitNuma As Integer
            Dim iCola As Integer
            Dim iRowa As Integer
            
            spacera = Workbooks(Target).Sheets(strCpa).Cells(2, para + 1).Value     ' spacer
            peakNuma = Workbooks(Target).Sheets(strCpa).Cells(3, para + 1).Value    ' # of peaks
            fitNuma = Workbooks(Target).Sheets(strCpa).Cells(4, para + 1).Value    ' # of files
            C1 = Workbooks(Target).Sheets(strCpa).Range(Cells(1, 1), Cells((4 + spacera * 4) + 5 * fitNuma, 9 + 2 * peakNuma)) ' No check in matching among the peak names.
            C2 = Workbooks(Target).Sheets(strCpa).Range(Cells(4, 6 + peakNuma), Cells(3 + fitNuma, 8 + peakNuma))
            C3(1, peakNum + 5) = Target
            C3(2, peakNum + 5) = strCpa

            For iCola = 0 To peakNuma - 1
                For iRowa = 0 To fitNum   ' include the peak name
                    C3(3 + iRowa, iCola + peakNum + 5) = C1(3 + iRowa, iCola + 5)                                 ' BE
                    C3(2 + iRowa + 1 * (spacer + fitNum), iCola + peakNum + 5) = C1(2 + iRowa + 1 * (spacera + fitNuma), iCola + 5)      ' P.Area
                    C3(1 + iRowa + 2 * (spacer + fitNum), iCola + peakNum + 5) = C1(1 + iRowa + 2 * (spacera + fitNuma), iCola + 5)  ' S.Area
                    C3(0 + iRowa + 3 * (spacer + fitNum), iCola + peakNum + 5) = C1(0 + iRowa + 3 * (spacera + fitNuma), iCola + 5)    ' N.Area
                    C3(-1 + iRowa + 4 * (spacer + fitNum), iCola + peakNum + 5) = C1(-1 + iRowa + 4 * (spacera + fitNuma), iCola + 5)     ' FWHM
                Next
            Next
            
            For p = 0 To fitNum - 1
                C4(p + 1, n + 2) = C2(1 + p, 1) & C2(1 + p, 2) & C2(1 + p, 3)
            Next
            
            If j = 0 Then
                Call CloseCompWorkbook(CStr(Target))
            Else
                Workbooks(Target).Sheets(strLabel).Activate
                j = 0
            End If
            
            peakNum = peakNum + peakNuma
            n = n + 1
            GoTo SkipOpen
        ElseIf strAna = "FitComp" Then
            numData = Workbooks(Target).Sheets(strCpa).Cells(5, 101).Value
            C1 = Workbooks(Target).Sheets(strCpa).Range(Cells(20 + sftfit, 1), Cells(20 + sftfit + numData, 1)).Value  'tmp
            C2 = Workbooks(Target).Sheets(strCpa).Range(Cells(20 + sftfit, 4), Cells(20 + sftfit + numData, 4)).Value   'en

            sheetAna.Activate
            sheetAna.Range(Cells(10, (4 + (n * 3))), Cells(10 + numData, (4 + (n * 3)))).Value = C1

            If StrComp(mid$(Cells(10, (4 + (n * 3))).Value, 1, 2), "BE", 1) = 0 Then
                strl(1) = "Be"
                strl(2) = "Sh"
                strl(3) = "In"
                Cells(4, (4 + (n * 3))) = "Shift"
                Cells(4, (5 + (n * 3))) = 0
                Cells(4, (6 + (n * 3))) = "eV"
                Cells(10, (5 + (n * 3))) = "Shift"
                Range(Cells(4, (4 + (n * 3))), Cells(4, (4 + (n * 3)))).Interior.ColorIndex = 3
                Range(Cells(4, (5 + (n * 3))), Cells(4, (6 + (n * 3)))).Interior.ColorIndex = 38
                
                sheetAna.Range(Cells(10, (6 + (n * 3))), Cells(10 + numData, (6 + (n * 3)))).Value = C2
            ElseIf StrComp(mid$(Cells(10, (4 + (n * 3))).Value, 1, 2), "PE", 1) = 0 Then
                strl(1) = "Pe"
                strl(2) = "Ab"
                strl(3) = "De"
                
                sheetAna.Range(Cells(10, (5 + (n * 3))), Cells(10 + numData, (5 + (n * 3)))).Value = C2
                sheetAna.Range(Cells(10, (6 + (n * 3))), Cells(10 + numData, (6 + (n * 3)))).Value = Differ("4", C1, C2)
                
                Cells(2, (4 + (n * 3))).Value = "Shift"
                Cells(2, (5 + (n * 3))).Value = 0
                Cells(2, (6 + (n * 3))).Value = "eV"
                Cells(3, (4 + (n * 3))).Value = "Smoothing"
                Cells(3, (5 + (n * 3))).Value = 4
                Cells(3, (6 + (n * 3))).Value = "points"
                Cells(10, (5 + (n * 3))).Value = "Ab-BG"
                Cells(10, (6 + (n * 3))).Value = "De"
                Range(Cells(2, (4 + (n * 3))), Cells(2, (4 + (n * 3)))).Interior.ColorIndex = 3
                Range(Cells(2, (5 + (n * 3))), Cells(2, (6 + (n * 3)))).Interior.ColorIndex = 38
                
                Range(Cells(3, (4 + (n * 3))), Cells(3, (4 + (n * 3)))).Interior.ColorIndex = 45
                Range(Cells(3, (5 + (n * 3))), Cells(3, (6 + (n * 3)))).Interior.ColorIndex = 44
                
            ElseIf StrComp(mid$(Cells(10, (4 + (n * 3))).Value, 1, 2), "ME", 1) = 0 Then
                strl(1) = "Po"
                strl(2) = "Sh"
                strl(3) = "Ab"
                Cells(2, (4 + (n * 3))).Value = "Shift"
                Cells(2, (5 + (n * 3))).Value = 0
                Cells(2, (6 + (n * 3))).Value = "a.u."
                Cells(10, (5 + (n * 3))).Value = "Shift"
                Range(Cells(2, (4 + (n * 3))), Cells(2, (4 + (n * 3)))).Interior.ColorIndex = 3
                Range(Cells(2, (5 + (n * 3))), Cells(2, (6 + (n * 3)))).Interior.ColorIndex = 38
                
                sheetAna.Range(Cells(10, (6 + (n * 3))), Cells(10 + numData, (6 + (n * 3)))).Value = C2
            End If
            
            strSheetGraphName = strSheetAnaName
            strl(6) = 2
        Else
            Workbooks(Target).Sheets(strCpa).Range(Cells(2, 1), Cells(10 + numData, 3)).Copy Destination:=Workbooks(wb).Sheets(strSheetGraphName).Cells(2, (4 + (n * 3)))
            Workbooks(wb).Sheets(strSheetGraphName).Activate
        End If
        
        strCasa = Cells(1, (5 + (n * 3))).Value
        Cells(1, (5 + (n * 3))).Value = Target
        Cells(9, (4 + (n * 3))).Value = "Offset/multp"
        Cells(9, (5 + (n * 3))).Value = 0
        Cells(9, (6 + (n * 3))).Value = 1
        
        If WorksheetFunction.Round(Cells(2, (5 + (n * 3))), 1) = 1468.8 Then    ' fix mis-spelling for Alka PE
            Cells(2, (5 + (n * 3))).Value = 1486.6
        End If

        Cells(9, (4 + (n * 3))).Interior.ColorIndex = 43
        Range(Cells(9, (5 + (n * 3))), Cells(9, (6 + (n * 3)))).Interior.ColorIndex = 35
        
        imax = numData + 10
        
        If strl(1) = "Ke" And strl(3) = "In" Then
            If strl(4) = "Be" Then
                Cells(11, (5 + (n * 3))).FormulaR1C1 = "=R4C + RC[-1]"
                Cells(10 + (imax), (5 + (n * 3))).FormulaR1C1 = "=R[-" & (imax - 1) & "]C"
            ElseIf strl(4) = "Ek" Then ' this is a trigger to handle "BE/eV" data
                Cells(11, (4 + (n * 3))).FormulaR1C1 = "=R2C[1] - RC[1] - R3C[1]"
                Cells(10 + (imax), (5 + (n * 3))).FormulaR1C1 = "=-R4C + R[-" & (imax - 1) & "]C"
            Else
                Cells(11, (5 + (n * 3))).FormulaR1C1 = "=R2C - R3C - R4C - RC[-1]"
                Cells(10 + (imax), (5 + (n * 3))).FormulaR1C1 = "=R[-" & (imax - 1) & "]C"
            End If
        ElseIf strl(1) = "Po" Then
            If strl(3) = "Pp" Then
                Cells(11, (5 + (n * 3))).FormulaR1C1 = "=R3C * (R2C + RC[-1])"
                Cells(10 + (imax), (5 + (n * 3))).FormulaR1C1 = "=R[-" & (imax - 1) & "]C"
            Else
                Cells(11, (5 + (n * 3))).FormulaR1C1 = "=R2C + RC[-1]"
                Cells(10 + (imax), (5 + (n * 3))).FormulaR1C1 = "=R[-" & (imax - 1) & "]C"
            End If
        ElseIf strl(1) = "Be" Then
            If strl(4) = "Ke" Or strl(4) = "Ek" Then  ' old data used with "Ek"
                Cells(11, (5 + (n * 3))).FormulaR1C1 = "=R2C - R3C - R4C - RC[-1]"
                Cells(10 + (imax), (5 + (n * 3))).FormulaR1C1 = "=R[-" & (imax - 1) & "]C"
            Else
                Cells(11, (5 + (n * 3))).FormulaR1C1 = "=R4C + RC[-1]"
                Cells(10 + (imax), (5 + (n * 3))).FormulaR1C1 = "=R[-" & (imax - 1) & "]C"
            End If
        ElseIf strl(3) = "De" Then
            Cells(10 + (imax), (4 + (n * 3))).FormulaR1C1 = "=R2C[1] + R[-" & (imax - 1) & "]C"
            Range(Cells(10 + (imax), (4 + (n * 3))), Cells((2 * imax) - 1, (4 + (n * 3)))).FillDown
            Cells(10 + (imax), (5 + (n * 3))).FormulaR1C1 = "= (R[-" & (imax - 1) & "]C - R9C) * R9C[1]"
            Range(Cells(10 + (imax), (5 + (n * 3))), Cells((2 * imax) - 1, (5 + (n * 3)))).FillDown
            Cells(10 + (imax), (6 + (n * 3))).FormulaR1C1 = "= (R[-" & (imax - 1) & "]C) * R9C"
            Range(Cells(10 + (imax), (6 + (n * 3))), Cells((2 * imax) - 1, (6 + (n * 3)))).FillDown
            GoTo AESmode
        ElseIf strl(3) = "Ab" Then
            Cells(10 + (imax), (4 + (n * 3))).FormulaR1C1 = "=R[-" & (imax - 1) & "]C"
            Range(Cells(10 + (imax), (4 + (n * 3))), Cells((2 * imax) - 1, (4 + (n * 3)))).FillDown
            Cells(11, (5 + (n * 3))).FormulaR1C1 = "=R2C + RC[-1]"
            Range(Cells(11, (5 + (n * 3))), Cells(imax, (5 + (n * 3)))).FillDown
            Cells(10 + (imax), (5 + (n * 3))).FormulaR1C1 = "=R[-" & (imax - 1) & "]C"
            Range(Cells(10 + (imax), (5 + (n * 3))), Cells((2 * imax) - 1, (5 + (n * 3)))).FillDown
            Cells(10 + (imax), (6 + (n * 3))).FormulaR1C1 = "= (R[-" & (imax - 1) & "]C - R9C[-1]) * R9C"
            Range(Cells(10 + (imax), (6 + (n * 3))), Cells((2 * imax) - 1, (6 + (n * 3)))).FillDown
            GoTo AESmode
        End If
        
        If strl(1) = "Ke" And strl(3) = "In" And strl(4) = "Ek" Then
            Range(Cells(11, (4 + (n * 3))), Cells((imax), (4 + (n * 3)))).FillDown
        Else
            Range(Cells(11, (5 + (n * 3))), Cells((imax), (5 + (n * 3)))).FillDown
        End If
        
        Cells(10 + (imax), (4 + (n * 3))).FormulaR1C1 = "=R[-" & (imax - 1) & "]C"
        Range(Cells(10 + (imax), (4 + (n * 3))), Cells((2 * imax) - 1, (4 + (n * 3)))).FillDown
        
        Range(Cells(10 + (imax), (5 + (n * 3))), Cells((2 * imax) - 1, (5 + (n * 3)))).FillDown
        Cells(10 + (imax), (6 + (n * 3))).FormulaR1C1 = "= (R[-" & (imax - 1) & "]C - R9C[-1]) * R9C"
        Range(Cells(10 + (imax), (6 + (n * 3))), Cells((2 * imax) - 1, (6 + (n * 3)))).FillDown
        
AESmode:
        
        Range(Cells((2 * imax), (4 + (n * 3))), Cells((2 * imax), (6 + (n * 3))).End(xlDown)).Clear
        Range(Cells((imax + 1), (4 + (n * 3))), Cells((imax + 9), (6 + (n * 3)))).Clear
        
        Set dataKeGraph = Range(Cells(10 + (imax), (4 + (n * 3))), Cells((2 * imax - 1), (4 + (n * 3))))
        
        If j = 0 Then
            Call CloseCompWorkbook(CStr(Target))
        Else
            Workbooks(Target).Sheets(strLabel).Activate
            j = 0
        End If
        
        Workbooks(wb).Sheets(strSheetGraphName).Activate
        ActiveSheet.ChartObjects(1).Activate
        
        If n > ncomp - 1 Then       ' n: position of comp to be added, ncomp: already added
            ActiveChart.SeriesCollection.NewSeries
            p = ActiveChart.SeriesCollection.Count
        Else
            p = 1
            If Cells(42, para + 12).Value > 0 Then p = p + 1
            If Cells(43, para + 12).Value > 0 Then p = p + 1
            If Cells(44, para + 12).Value > 0 Then p = p + 1
            p = p + n + 1
        End If

        ' The "Else" branch above assumes chem/XPS/AES peak-marker series
        ' already exist on this chart (from Cells(42/43/44, para+12), which
        ' can be stale leftovers copied from an earlier ElemXPS run on the
        ' raw data sheet rather than series actually plotted on THIS chart -
        ' e.g. re-running a comparison on a sheet whose chart never got
        ' XPS/AES marker series added). p then points past the last real
        ' series, and ActiveChart.SeriesCollection(p) raises a runtime error
        ' instead of overwriting a comparison series. Pad with NewSeries so
        ' the target index always exists - a no-op when Count already >= p.
        Do While ActiveChart.SeriesCollection.Count < p
            ActiveChart.SeriesCollection.NewSeries
        Loop

        With ActiveChart.SeriesCollection(p)
            .ChartType = xlXYScatterLinesNoMarkers
            If strl(3) = "De" Then
                .Name = "='" & ActiveSheet.Name & "'!R1C" & (5 + (n * 3)) & ""
                .XValues = dataKeGraph
                .Values = dataKeGraph.Offset(0, 1)
            Else
                .Name = "='" & ActiveSheet.Name & "'!R1C" & (5 + (n * 3)) & ""
                .XValues = dataKeGraph.Offset(0, 1)
                .Values = dataKeGraph.Offset(0, 2)
            End If
            SourceRangeColor1 = .Border.Color
        End With
        
        If strl(1) = "Ke" And (strl(4) = "Ke" Or strl(4) = "Ek") Or strl(3) = "De" Then
            If ActiveSheet.ChartObjects.Count = 2 Then
                ActiveSheet.ChartObjects(2).Activate
    
                If n > ncomp - 1 Then
                   ActiveChart.SeriesCollection.NewSeries
                End If

                Do While ActiveChart.SeriesCollection.Count < p
                    ActiveChart.SeriesCollection.NewSeries
                Loop

                With ActiveChart.SeriesCollection(p)
                    .ChartType = xlXYScatterLinesNoMarkers
                    '.Name = Cells(1, 5 + (n * 3)).Value
                    .Name = "='" & ActiveSheet.Name & "'!R1C" & (5 + (n * 3)) & ""
                    .XValues = dataKeGraph
                    .Values = dataKeGraph.Offset(0, 2)
                    SourceRangeColor2 = .Border.Color
                End With
            End If
            If strl(1) = "Pe" Then
                Range(Cells(10, (6 + (n * 3))), Cells(10, ((6 + (n * 3))))).Interior.Color = SourceRangeColor2
                Range(Cells(9 + (imax), (6 + (n * 3))), Cells(9 + (imax), ((6 + (n * 3))))).Interior.Color = SourceRangeColor2
            Else
                Range(Cells(10, (4 + (n * 3))), Cells(10, ((4 + (n * 3))))).Interior.Color = SourceRangeColor2
                Range(Cells(9 + (imax), (4 + (n * 3))), Cells(9 + (imax), ((4 + (n * 3))))).Interior.Color = SourceRangeColor2
            End If
            Range(Cells(10, (4 + (n * 3))), Cells(10, ((5 + (n * 3))))).Interior.Color = SourceRangeColor1
            Range(Cells(9 + (imax), (4 + (n * 3))), Cells(9 + (imax), ((5 + (n * 3))))).Interior.Color = SourceRangeColor1
        Else
            Range(Cells(10, (4 + (n * 3))), Cells(10, ((4 + (n * 3))))).Interior.Color = SourceRangeColor1
            Range(Cells(9 + (imax), (4 + (n * 3))), Cells(9 + (imax), ((4 + (n * 3))))).Interior.Color = SourceRangeColor1
        End If
        
        If StrComp(strAna, "Graph_Norm", 1) = 0 Then
            strNorm = "Norm_"
        ElseIf StrComp(strAna, "Graph_Edge", 1) = 0 Then
            strNorm = "Edge_"
        Else
            strNorm = vbNullString
        End If
        
        strTest = mid$(Cells(1, (5 + (n * 3))).Value, 1, Len(Cells(1, (5 + (n * 3))).Value) - 5)
        Cells(8 + (imax), (5 + (n * 3))).Value = Cells(1, (5 + (n * 3))).Value
        Cells(9 + (imax), (4 + (n * 3))).Value = strl(1) + strNorm + strTest
        Cells(9 + (imax), (5 + (n * 3))).Value = strl(2) + strNorm + strTest
        Cells(9 + (imax), (6 + (n * 3))).Value = strl(3) + strNorm + strTest
        n = n + 1
SkipOpen:
        ' v9.07: a comparison workbook this loop opened but did not reach a
        ' close for (one of the early GoTo SkipOpen exits above) used to stay
        ' open with its window hidden. Close it unsaved via CloseCompWorkbook
        ' (which also repairs a file that was opened hidden).
        If Len(compOpened) > 0 Then Call CloseCompWorkbook(compOpened)
    Next Target
    
    fcmp = C3       ' peak parameters added
    ncmp = n        ' number of data added over cmp
    sBG = C4        ' peak BGs
    
    If strAna = "FitRatioAnalysis" Then
        sheetFit.Cells(3, para + 1).Value = peakNum   ' # of peaks final
    End If
End Sub

Sub descriptGraph()
    Dim strhighpe As String, imax As Long
    
    strhighpe = ""
    Cells(2, 1).Value = "PE"
    Cells(3, 1).Value = "WF"
    Cells(4, 1).Value = "Char"
    Cells(5, 1).Value = "Start KE"
    Cells(6, 1).Value = "End KE"
    Cells(7, 1).Value = "Step KE"
    Cells(8, 1).Value = "# scan"
    
    If StrComp(Cells(2, 1).Value, "PE", 1) = 0 Then
        If UBound(highpe) > 0 Then
            For n = 1 To UBound(highpe)
                strhighpe = strhighpe & ";" & highpe(n)
            Next
            Cells(2, 3).Value = strhighpe & " eV"   'strhighpe
            [C3:C7].Value = "eV"
        Else
            [C2:C7].Value = "eV"
        End If
    End If
    
    Cells(10, 1).Value = "Ke"
    Cells(10, 2).Value = "Be"
    Cells(10, 3).Value = "In"
    g = 0
    Cells(1, 2).Value = g
    Cells(2, 2).Value = pe
    Cells(3, 2).Value = wf
    Cells(4, 2).Value = char
    Cells(5, 2).Value = startEk
    Cells(6, 2).Value = endEk
    Cells(7, 2).Value = stepEk
    Cells(8, 2).Value = scanNum
    Cells(8, 3).Value = "times"
    [B5:C8].Interior.Color = RGB(144, 202, 249)
    Cells(9, 1).Value = "Offset/multp"
    Cells(9, 2).Value = off
    Cells(9, 3).Value = multi
    
    Call descriptHidden1
    
    [A2:A4].Interior.Color = RGB(244, 67, 54)
    [B2:C4].Interior.Color = RGB(244, 143, 177)
    [A5:A8].Interior.Color = RGB(3, 169, 244)
    [A9:A9].Interior.ColorIndex = 43
    [B9:C9].Interior.ColorIndex = 35
    ReDim strl(3)
    imax = numData + 10
    
    If strMode = "PE/eV" Or strMode = "GE/eV" Then
        Cells(2, 2).Value = pe
        Cells(2, 1).Value = "PE shifts"
        Cells(3, 2).Value = wf
        Cells(3, 1).Value = "Smoothing"
        Cells(3, 3).Value = "points"
        Cells(5, 1).Value = "Start PE"
        Cells(6, 1).Value = "End PE"
        Cells(7, 1).Value = "Step PE"
        [C2:C2].Value = "eV"
        [C5:C7].Value = "eV"
        [A3:A3].Interior.ColorIndex = 44
        [B3:C3].Interior.ColorIndex = 36
        Range(Cells(4, 1), Cells(4, 3)).Clear
        
        Cells(10, 1).Value = "Pe"
        Cells(10, 2).Value = "Ab"
        Cells(10, 3).Value = "De"
        Cells(10 + (imax), 1).FormulaR1C1 = "=R2C2 + R[-" & (imax - 1) & "]C"
        strl(0) = "Photon energy (eV)"
        strl(1) = "Pe"
        strl(2) = "Ab"
        strl(3) = "De"
    ElseIf strMode = "QE/eV" Then
        Cells(2, 2).Value = pe
        Cells(2, 1).Value = "x offset"
        Cells(3, 2).Value = wf
        Cells(3, 1).Value = "x multiple"
        Cells(5, 1).Value = "Start"
        Cells(6, 1).Value = "End"
        Cells(7, 1).Value = "Step"
        [C2:C7].Value = "a.u."
        Range(Cells(4, 1), Cells(4, 3)).Clear
        Cells(10, 1).Value = "Mass"
        Cells(10, 2).Value = "+offset/multiple"
        Cells(10, 3).Value = "PP"
        Cells(11, 2).FormulaR1C1 = "=R3C2 * (R2C2 + RC[-1])"
        Cells(10 + (imax), 2).FormulaR1C1 = "=R[-" & (imax - 1) & "]C"
        strl(0) = "Mass (arb. unit)"
        strl(1) = "Po"
        strl(2) = "Pn"
        strl(3) = "Pp"
        testMacro = "debug"
    ElseIf strMode = "BE/eV" Then
        Cells(2, 2).Value = pe
        Cells(2, 1).Value = "PE"
        Cells(3, 1).Value = "WF"
        Cells(4, 1).Value = "Char"
        Cells(5, 1).Value = "Start BE"
        Cells(6, 1).Value = "End BE"
        Cells(7, 1).Value = "Step BE"
        Cells(10, 1).Value = "Ek"   ' this is a trigger to handle getCompare correctly
        Cells(10, 2).Value = "Be"
        Cells(10, 3).Value = "In"
        Range(Cells(11, 2), Cells(11, 2).Offset(numData - 1, 0)).Value = Range(Cells(11, 1), Cells(11, 1).Offset(numData - 1, 0)).Value
        Cells(11, 1).FormulaR1C1 = "=R2C2 - RC[1] - R3C2"
        
        Cells(10 + (imax), 2).FormulaR1C1 = "=-R4C2 + R[-" & (imax - 1) & "]C"
        strl(0) = "Binding energy (eV)"
        strl(1) = "Ke"
        strl(2) = "Be"
        strl(3) = "In"
        
    ElseIf strMode = "AE/eV" Then
        Cells(2, 2).Value = pe
        Cells(2, 1).Value = "KE shifts"
        Cells(3, 2).Value = wf
        Cells(3, 1).Value = "Smoothing"
        Cells(5, 1).Value = "Start KE"
        Cells(6, 1).Value = "End KE"
        Cells(7, 1).Value = "Step KE"
        [C2:C7].Value = "eV"
        [A3:A3].Interior.ColorIndex = 44
        [B3:C3].Interior.ColorIndex = 36

        Range(Cells(4, 1), Cells(4, 3)).Clear
        Cells(1, 1).Value = "AES elec."
        If g = 0 Then
            g = 5
        ElseIf g = 10 Then
            strAES = "VG10kCrr4"
        End If
        
        Cells(1, 2).Value = g
        Cells(1, 3).Value = "keV"
        Cells(3, 3).Value = "points"
        Cells(10, 1).Value = "Ke"
        Cells(10, 2).Value = "Ae"
        Cells(10, 3).Value = "De"

        strl(0) = "Kinetic energy (eV)"
        strl(1) = "Ke"
        strl(2) = "Ae"
        strl(3) = "De"
    ElseIf strMode = "ME/eV" Then
        Cells(2, 2).Value = pe
        Cells(2, 1).Value = "Shifts"
        Cells(5, 1).Value = "Start"
        Cells(6, 1).Value = "End"
        Cells(7, 1).Value = "Step"
        [C2:C7].Value = "a.u."
        Range(Cells(3, 1), Cells(4, 3)).Clear
        
        Cells(10, 1).Value = "Po"
        Cells(10, 2).Value = "+shift"
        Cells(10, 3).Value = "Ab"
        Cells(11, 2).FormulaR1C1 = "=R2C2 + RC[-1]"
        Cells(10 + (imax), 2).FormulaR1C1 = "=R[-" & (imax - 1) & "]C"
        strl(0) = "Position (arb. unit)"
        strl(1) = "Po"
        strl(2) = "Sh"
        strl(3) = "Ab"
        testMacro = "debug"
    Else
        Cells(11, 2).FormulaR1C1 = "=R2C2 - R3C2 - R4C2 - RC[-1]"
        Cells(10 + (imax), 2).FormulaR1C1 = "=R[-" & (imax - 1) & "]C"
        strl(0) = "Binding energy (eV)"
        strl(1) = "Ke"
        strl(2) = "Be"
        strl(3) = "In"
    End If
    
    If strl(3) = "De" Then
        Cells(10 + (imax), 1).FormulaR1C1 = "=R2C2 + R[-" & (imax - 1) & "]C"
        Range(Cells(10 + (imax), 1), Cells((2 * imax) - 1, 1)).FillDown
            
        Cells(10 + (imax), 2).FormulaR1C1 = "= (R[-" & (imax - 1) & "]C - R9C) *R9C[1]"
        Range(Cells(10 + (imax), 2), Cells((2 * imax) - 1, 2)).FillDown
        Cells(10 + (imax), 3).FormulaR1C1 = "= (R[-" & (imax - 1) & "]C) *R9C"
        Range(Cells(10 + (imax), 3), Cells((2 * imax) - 1, 3)).FillDown
        
        Set dataBGraph = Range(Cells(10 + (imax), 1), Cells(10 + (imax), 1).Offset(numData - 1, 1))
        Set dataKGraph = Union(Range(Cells(10 + (imax), 1), Cells(10 + (imax), 1).Offset(numData - 1, 0)), Range(Cells(10 + (imax), 3), Cells(10 + (imax), 3).Offset(numData - 1, 0)))
        Set dataKeGraph = Range(Cells(10 + (imax), 1), Cells(10 + (imax), 1).Offset(numData - 1, 0))
        Set dataBeGraph = dataKeGraph.Offset(, 1)
    Else
        If strMode = "BE/eV" Then
            Range(Cells(11, 1), Cells((10 + numData), 1)).FillDown
        Else
            Range(Cells(11, 2), Cells((10 + numData), 2)).FillDown
        End If
        
        Cells(10 + (imax), 1).FormulaR1C1 = "=R[-" & (imax - 1) & "]C"
        Range(Cells(10 + (imax), 1), Cells((2 * imax) - 1, 1)).FillDown
        Range(Cells(10 + (imax), 2), Cells((2 * imax) - 1, 2)).FillDown
        Cells(10 + (imax), 3).FormulaR1C1 = "= (R[-" & (imax - 1) & "]C - R9C[-1]) *R9C"
        Range(Cells(10 + (imax), 3), Cells((2 * imax) - 1, 3)).FillDown
        
        Set dataBGraph = Range(Cells(10 + (imax), 2), Cells(10 + (imax), 2).Offset(numData - 1, 1))
        Set dataKGraph = Union(Range(Cells(10 + (imax), 1), Cells(10 + (imax), 1).Offset(numData - 1, 0)), Range(Cells(10 + (imax), 3), Cells(10 + (imax), 3).Offset(numData - 1, 0)))
        Set dataKeGraph = Range(Cells(10 + (imax), 1), Cells(10 + (imax), 1).Offset(numData - 1, 0))
        Set dataBeGraph = dataKeGraph.Offset(, 1)
        
        If strMode = "BE/eV" Then
            startEk = Cells(11, 1).Value
            endEk = Cells(10 + numData, 1).Value
        End If
    End If
End Sub

Sub descriptHidden1()
    Cells(1, 1).Value = "Grating"
    Cells(1, 3).Value = "lines/mm"
    Cells(1, 2).Value = g
    Cells(40, para + 10).Value = ver
    Cells(40, para + 9).Value = "Ver."
    Cells(41, para + 9).Value = "dblMin"
    Cells(42, para + 9).Value = "dblMax"
    Cells(43, para + 9).Value = "maxXPSFactor"
    Cells(44, para + 9).Value = "maxAESFactor"
    Cells(45, para + 9).Value = "ncomp"
    Cells(46, para + 9).Value = "XPS BE database:"
    Cells(47, para + 9).Value = "AES KE database:"
    Cells(48, para + 9).Value = "ChemID database:"
    Cells(41, para + 11).Value = "numData"
    Cells(42, para + 11).Value = "numChemFactors"
    Cells(43, para + 11).Value = "numXPSFactors"
    Cells(44, para + 11).Value = "numAESFactors"
    Cells(45, para + 11).Value = "Gnum"
    Cells(41, para + 12).Value = numData
    ncomp = 0
    Cells(45, para + 10).Value = ncomp
    Cells(45, para + 12).Value = 0
    Cells(46, para + 11).Value = strCasa
    Cells(47, para + 11).Value = strAES
    Cells(50, para + 11).Value = "Elem"
    Cells(50, para + 12).Value = "BE"
    Cells(50, para + 13).Value = "KE"
    Cells(50, para + 14).Value = "BEchar"
    Cells(50, para + 15).Value = "KEchar"
    Cells(50, para + 16).Value = "RSF"
    Cells(50, para + 17).Value = "Nom"
    Cells(50, para + 18).Value = "aes_dif"
    Cells(50, para + 19).Value = "beta"
    Cells(50, para + 20).Value = "atm_rto"
End Sub

Sub descriptHidden2()
    If dblMin = 0 And dblMax = 0 Then
        dblMin = Cells(41, para + 10).Value
        dblMax = Cells(42, para + 10).Value
    ElseIf Cells(9, 3).Value <> 0 Then
        Cells(41, para + 10).Value = (dblMin / Cells(9, 3).Value) + Cells(9, 2).Value
        Cells(42, para + 10).Value = (dblMax / Cells(9, 3).Value) + Cells(9, 2).Value
    Else
        Cells(41, para + 10).Value = (dblMin) + Cells(9, 2).Value
        Cells(42, para + 10).Value = (dblMax) + Cells(9, 2).Value
    End If
    Cells(43, para + 10).Value = maxXPSFactor
    Cells(44, para + 10).Value = maxAESFactor
    Cells(42, para + 12).Value = 0      'numChemFactors
    Cells(43, para + 12).Value = numXPSFactors
    Cells(44, para + 12).Value = numAESFactors
    Cells(46, para + 11).Value = strCasa
    Cells(47, para + 11).Value = strAES
    Cells(48, para + 11).Value = strchm
    Cells(51, para + 9).Value = ElemD
End Sub

Sub descriptFit()
    Dim tfa As Single, tfb As Single

    Cells(19, 101).Value = ver
    
    If strl(1) = "Po" Then
        Cells(1, 1).Value = "Polynominal"
        Cells(1, 2).Value = "BG"
        Cells(1, 3).Value = vbNullString
        Cells(2, 1).Value = "a0"
        Cells(3, 1).Value = "a1"
        Cells(4, 1).Value = "a2"
        Cells(5, 1).Value = "a3"
        Range(Cells(2, 2), Cells(5, 2)) = 0
        Range(Cells(3, 2), Cells(5, 2)).Font.Bold = "True"
    Else
        Cells(1, 1).Value = "Shirley"
        Cells(1, 2).Value = "BG"
        Cells(1, 3).Value = vbNullString
        Cells(2, 1).Value = "Tolerance"
        Cells(3, 1).Value = "Max iteration"
        Cells(4, 1).Value = "Final k sum"
        Cells(5, 1).Value = "Iteration bg"
        Cells(6, 1).Value = "Iteration fit"
        Cells(2, 2).Value = 0.0001
        Cells(3, 2).Value = 100
    End If
    
    Cells(6 + sftfit2, 1).Value = "Solve BGS"
    Cells(7 + sftfit2, 1).Value = "Peak fit"
    Cells(8 + sftfit2, 1).Value = "# peaks"
    Cells(9 + sftfit2, 1).Value = "Solve chi^2"
    Cells(10 + sftfit2, 1).Value = "Fit range"
    Cells(11 + sftfit2, 1).Value = "Start / eV"
    Cells(12 + sftfit2, 1).Value = "End / eV"
    Cells(13 + sftfit2, 1).Value = "Factors for N.Area"
    Cells(14 + sftfit2, 1).Value = "CAE"
    Cells(15 + sftfit2, 1).Value = "Grating"
    Cells(16 + sftfit2, 1).Value = "IMFP"
    Cells(17 + sftfit2, 1).Value = "a"
    Cells(18 + sftfit2, 1).Value = "b"
    Cells(19 + sftfit2, 1).Value = "theta"
    
    Cells(20 + sftfit2, 1).Value = "Figure of merit"
    Cells(21 + sftfit2, 1).Value = "chi^2*"
    
    If IsNumeric(ver) Then
        If ver < 7.58 Then
            sftfit = 0
            sftfit2 = 0
        End If
    ElseIf IsNumeric(Left$(ver, 4)) Then
        If Left$(ver, 4) < 7.58 Then
            sftfit = 0
            sftfit2 = 0
        End If
    End If
    
    If strl(1) = "Pe" Then
        Cells(20 + sftfit, 1).Value = "PE / eV"
        Cells(20 + sftfit, 2).Value = "Ab"
    ElseIf strl(1) = "Po" Then
        Cells(20 + sftfit, 1).Value = "ME / eV"
        Cells(20 + sftfit, 2).Value = "Ab"
    Else
        Cells(20 + sftfit, 1).Value = "BE / eV"
        Cells(20 + sftfit, 2).Value = "In"
    End If
    
    Cells(15 + sftfit2, 2).Value = 0     ' Grating number, 0 means VersaProbe II
    
    If Cells(15 + sftfit2, 2).Value = 0 Then    ' VersaProbe II AlKa
        Cells(14 + sftfit2, 2).Value = 23.5     ' CAE must be setup by user
    Else
        Cells(14 + sftfit2, 2).Value = cae
    End If
                                            ' Inelastic mean free path parameter:
    Cells(16 + sftfit2, 2).Value = mfp      ' lambda is proportional to E^x, and x can be from 0.5 to 0.9.
    Cells(19 + sftfit2, 2).Value = 54.7356     ' Angle between x-ray and analyzer lens: magic angle 54.7356 deg.
    
    If Cells(15 + sftfit2, 2).Value = 0 Then    ' VersaProbe II AlKa
        tfa = 180.254
        tfb = 0.348
        Cells(19 + sftfit2, 2).Value = 45
    Else
        tfa = 1.35
        tfb = 0.35
        Cells(19 + sftfit2, 2).Value = 90
    End If
    
    Cells(17 + sftfit2, 2).Value = tfa     ' CLAM2 BL3.2Ua: 1.35, VersaProbe II: 180.2540
    Cells(18 + sftfit2, 2).Value = tfb     ' CLAM2 BL3.2Ua: 0.35, VersaProbe II: 0.3480
    Cells(2, 100).Value = "dblMin"
    Cells(3, 100).Value = "dblMax"
    Cells(4, 100).Value = "numXPSFactors"
    Cells(5, 100).Value = "numData"
    Cells(6, 100).Value = "startEb"
    Cells(7, 100).Value = "endEb"
    Cells(12, 100).Value = "pe/shift"
    Cells(13, 100).Value = "wf"
    Cells(14, 100).Value = "char"
    Cells(15, 100).Value = "nom. factor"
    Cells(16, 100).Value = "#fitPara"
    Cells(17, 100).Value = "Iteration limit"
    Cells(18, 100).Value = "Average data"
    Cells(19, 100).Value = "Ver."
    Cells(20, 100).Value = "BG type"
    Cells(8, 100).Value = "fit done"
    Cells(9, 100).Value = "#peak before"
    Cells(10, 100).Value = "Avg points"
    Cells(10, 101).Value = 10
    Cells(2, 101).Value = dblMin
    Cells(3, 101).Value = dblMax
    Cells(4, 101).Value = numXPSFactors
    Cells(5, 101).Value = numData
    Cells(6, 101).Value = startEb
    Cells(7, 101).Value = endEb
    Cells(12, 101).Value = pe
    Cells(13, 101).Value = wf
    Cells(14, 101).Value = char
    Cells(16, 101).Value = 0
    Cells(17, 101).Value = 10       ' limit of iteration
    Cells(18, 101).FormulaR1C1 = "=Average(R31C2:R" & (30 + numData) & "C2)"
    Cells(20, 101).Value = "BG"
    Cells(8, 101).Value = 0         ' trigger to change the number of peaks
    Cells(2, 102).Value = "max FWHM1 limit"
    Cells(3, 102).Value = "min FWHM1 limit"
    Cells(4, 102).Value = "max FWHM2 limit"
    Cells(5, 102).Value = "min FWHM2 limit"
    Cells(6, 102).Value = "max shape limit"
    Cells(7, 102).Value = "min shape limit"
    Cells(8, 102).Value = "factor additional peaks" ' peak BE to be added with this value/#peaks
    Cells(9, 102).Value = "GL form"
    Cells(10, 102).Value = "Polarization"
    Cells(11, 102).Value = "Update"
    
    If WorksheetFunction.Round(Cells(12, 101).Value, 1) = 1486.6 Then   ' AlKa
        Cells(10, 103).Value = -0.5             ' unpolarized for corrected RSF
    Else
        Cells(10, 103).Value = 1             ' polarized for corrected RSF
    End If

    If IsEmpty(Cells(9, 103).Value) Then
        If WorksheetFunction.Round(Cells(12, 101).Value, 1) = 1486.6 Then
            Cells(9, 103).Value = "MultiPak"
        Else
            Cells(9, 103).Value = "Sum"
        End If
    ElseIf LCase(Cells(9, 103).Value) = "multipak" Then
        Cells(9, 103).Value = "MultiPak"
    ElseIf LCase(Cells(9, 103).Value) = "product" Then
        Cells(9, 103).Value = "Product"
    Else
        Cells(9, 103).Value = "Sum"
    End If
    
    If mid$(Cells(25 + sftfit2, 1).Value, 1, 1) = "M" Then   ' manual set
        Cells(2, 103).Value = Abs(Cells(7, 101).Value - Cells(6, 101).Value)       ' max FWHM1 limit
        Cells(3, 103).Value = Abs(Cells(7, 101).Value - Cells(6, 101).Value) / 100      ' min FWHM1 limit
        Cells(4, 103).Value = Abs(Cells(7, 101).Value - Cells(6, 101).Value)        ' max FWHM2 limit
        Cells(5, 103).Value = Abs(Cells(7, 101).Value - Cells(6, 101).Value) / 100      ' min FWHM2 limit
        Cells(6, 103).Value = 0.999       ' max shape limit
        Cells(7, 103).Value = 0.001       ' min shape limit
'        Cells(10, 101).Value = 5          ' average points for poly BG
        If numData > 50 Then
            Cells(10, 101).Value = 10          ' average points for poly BG
        Else
            Cells(10, 101).Value = Application.Ceiling(numData / 10, 1)
        End If
        Cells(8, 103).Value = Abs(Cells(7, 101).Value - Cells(6, 101).Value) / (100)
    ElseIf Cells(15 + sftfit2, 2).Value = 1 Then   ' grating #1
        Cells(2, 103).Value = 2       ' max FWHM1 limit
        Cells(3, 103).Value = 0.1       ' min FWHM1 limit
        Cells(4, 103).Value = 2       ' max FWHM2 limit
        Cells(5, 103).Value = 0.1       ' min FWHM2 limit
        Cells(6, 103).Value = 0.999       ' max shape limit
        Cells(7, 103).Value = 0.001       ' min shape limit
        Cells(10, 101).Value = 20          ' average points for poly BG
        If strl(1) = "Pe" Then             ' additional BE step
            Cells(8, 103).Value = Abs(Cells(7, 101).Value - Cells(6, 101).Value) / (20)
            'Cells(2, 103).Value = 1       ' max FWHM1 limit
        Else
            Cells(8, 103).Value = Abs(Cells(7, 101).Value - Cells(6, 101).Value) / (100)
        End If
    Else        ' grating #2, 3, G = 0 for AlKa XPS
        Cells(2, 103).Value = 3       ' max FWHM1 limit
        Cells(3, 103).Value = 0.5       ' min FWHM1 limit
        Cells(4, 103).Value = 3       ' max FWHM2 limit
        Cells(5, 103).Value = 0.5      ' min FWHM2 limit
        Cells(6, 103).Value = 0.999       ' max shape limit
        Cells(7, 103).Value = 0.001       ' min shape limit
'        Cells(10, 101).Value = 10          ' average points for poly BG
        If numData > 50 Then
            Cells(10, 101).Value = 10          ' average points for poly BG
        Else
            Cells(10, 101).Value = Application.Ceiling(numData / 10, 1)
        End If
        
        If strl(1) = "Pe" Then             ' additional BE step
            Cells(8, 103).Value = Abs(Cells(7, 101).Value - Cells(6, 101).Value) / (4)
        Else
            Cells(8, 103).Value = Abs(Cells(7, 101).Value - Cells(6, 101).Value) / (10)
        End If
    End If
    
    Cells(13, 102).Value = "+1.5 IQR"
    Cells(12, 102).Value = "Q3"
    Cells(16, 102).Value = "median"
    Cells(15, 102).Value = "Q1"
    Cells(14, 102).Value = "-1.5 IQR"
    Cells(17, 102).Value = "avg"
    Cells(18, 102).Value = "min"
    Cells(19, 102).Value = "max"
    Cells(13, 103).FormulaR1C1 = "=R12C103 + (R12C103 - R15C103)*1.5"
    Cells(12, 103).FormulaR1C1 = "=PERCENTILE(R" & (21 + sftfit) & "C" & (7 + Cells(8 + sftfit2, 2).Value) & ":R" & (20 + sftfit + Cells(5, 101).Value) & "C" & (7 + Cells(8 + sftfit2, 2).Value) & ",0.75) "
    Cells(16, 103).FormulaR1C1 = "=PERCENTILE(R" & (21 + sftfit) & "C" & (7 + Cells(8 + sftfit2, 2).Value) & ":R" & (20 + sftfit + Cells(5, 101).Value) & "C" & (7 + Cells(8 + sftfit2, 2).Value) & ",0.5) "
    Cells(15, 103).FormulaR1C1 = "=PERCENTILE(R" & (21 + sftfit) & "C" & (7 + Cells(8 + sftfit2, 2).Value) & ":R" & (20 + sftfit + Cells(5, 101).Value) & "C" & (7 + Cells(8 + sftfit2, 2).Value) & ",0.25) "
    Cells(14, 103).FormulaR1C1 = "=R15C103 - (R12C103 - R15C103)*1.5"
    Cells(17, 103).FormulaR1C1 = "=Average(R" & (21 + sftfit) & "C" & (7 + Cells(8 + sftfit2, 2).Value) & ":R" & (20 + sftfit + Cells(5, 101).Value) & "C" & (7 + Cells(8 + sftfit2, 2).Value) & ") "
    'Cells(18, 103).FormulaR1C1 = "=Stdevp(R" & (21 + sftfit) & "C" & (7 + Cells(8 + sftfit2, 2).Value) & ":R" & (20 + sftfit + Cells(5, 101).Value) & "C" & (7 + Cells(8 + sftfit2, 2).Value) & ") "
    Cells(18, 103).FormulaR1C1 = "=PERCENTILE(R" & (21 + sftfit) & "C" & (7 + Cells(8 + sftfit2, 2).Value) & ":R" & (20 + sftfit + Cells(5, 101).Value) & "C" & (7 + Cells(8 + sftfit2, 2).Value) & ",0) "
    Cells(19, 103).FormulaR1C1 = "=PERCENTILE(R" & (21 + sftfit) & "C" & (7 + Cells(8 + sftfit2, 2).Value) & ":R" & (20 + sftfit + Cells(5, 101).Value) & "C" & (7 + Cells(8 + sftfit2, 2).Value) & ",1) "
    Cells(11, 103).Value = DateValue(Now) & ", " & TimeValue(Now)
    Cells(11, 104).Value = DateValue(Now) + 1
    Cells(12, 104).FormulaR1C1 = "=R12C103"
    Cells(13, 104).FormulaR1C1 = "=R13C103"
    Cells(14, 104).FormulaR1C1 = "=R14C103"
    Cells(15, 104).FormulaR1C1 = "=R15C103"
    Cells(16, 104).FormulaR1C1 = "=R16C103"
    [A2:A6].Interior.Color = RGB(156, 204, 101)    '43
    [B2:B6].Interior.Color = RGB(197, 225, 165)    '35
    Range(Cells(6 + sftfit2, 1), Cells(6 + sftfit2, 1)).Interior.Color = RGB(102, 187, 106) 'RGB(128, 203, 196) ' RGB(156, 204, 101)    '43
    Range(Cells(6 + sftfit2, 2), Cells(6 + sftfit2, 2)).Interior.Color = RGB(165, 214, 167) 'RGB(178, 223, 219) ' RGB(197, 225, 165)    '35
    Range(Cells(8 + sftfit2, 1), Cells(9 + sftfit2, 1)).Interior.Color = RGB(255, 160, 0) '45
    Range(Cells(8 + sftfit2, 2), Cells(9 + sftfit2, 2)).Interior.Color = RGB(255, 202, 40)     '44
    Range(Cells(11 + sftfit2, 1), Cells(12 + sftfit2, 1)).Interior.Color = RGB(186, 104, 200)  '39
    Range(Cells(11 + sftfit2, 2), Cells(12 + sftfit2, 2)).Interior.Color = RGB(225, 190, 231)  '38
    Range(Cells(14 + sftfit2, 1), Cells(19 + sftfit2, 1)).Interior.Color = RGB(161, 136, 127)   '16
    Range(Cells(14 + sftfit2, 2), Cells(19 + sftfit2, 2)).Interior.Color = RGB(188, 170, 164)  '15
    Range(Cells(1, 4), Cells(15 + sftfit2, 4)).Interior.Color = RGB(77, 208, 225)  '33
    Range(Cells(15 + sftfit2 + 1, 4), Cells(15 + sftfit2 + 4, 4)).Interior.Color = RGB(176, 190, 197)
    Range(Cells(1, 5), Cells(15 + sftfit2, 5)).Interior.Color = RGB(178, 235, 242) '34
    Range(Cells(15 + sftfit2 + 1, 5), Cells(15 + sftfit2 + 4, 5)).Interior.Color = RGB(207, 216, 220)
    Range(Cells(21 + sftfit2, 1), Cells(21 + sftfit2, 1)).Interior.Color = RGB(255, 0, 102)
    Range(Cells(21 + sftfit2, 2), Cells(21 + sftfit2, 2)).Interior.Color = RGB(255, 128, 179)
    
    With Cells(1, 1).Validation
        .Delete
        .Add Type:=xlValidateList, Formula1:="Shirley,Tougaard,Polynominal,Victoreen,Erf,Arctan,Sigmoid"
    End With
    With Cells(1, 2).Validation
        .Delete
        .Add Type:=xlValidateList, Formula1:="BG,ABG,Shirley,Tougaard,Normal,Convoluted"
    End With
    With Cells(1, 3).Validation
        .Delete
        .Add Type:=xlValidateList, Formula1:="BG,ABG,Fit"
    End With
End Sub

Sub descriptInitialFit()
    Cells(20 + sftfit, 3).Value = "BG"
    Cells(20 + sftfit, 4).Value = "In-BG"
    Cells(1, 4).Value = "Name"
    Cells(2, 4).Value = "BE"
    Cells(3, 4).Value = "KE"
    Cells(4, 4).Value = "FWHM1"
    Cells(5, 4).Value = "FWHM2"
    Cells(6, 4).Value = "Amplitude"
    Cells(7, 4).Value = "Shape"
    
    If sftfit2 >= 5 Then
        Cells(8, 4).Value = "Option a"
        Cells(9, 4).Value = "Option b"
        Cells(10, 4).Value = "Option c"
        Cells(11, 4).Value = "Form"
        Cells(12, 4).Value = "beta"
    End If
    
    Cells(16 + sftfit2, 4).Value = "T.I. Area"
    Cells(17 + sftfit2, 4).Value = "S.I. Area"
    Cells(18 + sftfit2, 4).Value = "N.I. Area"
    Cells(19 + sftfit2, 4).Value = "Corr. RSF"
    Cells(7 + sftfit2, 1).Value = "Peak Fit"
    Cells(8 + sftfit2, 4).Value = "Amp+BG"
    Cells(9 + sftfit2, 4).Value = "RSF"
    Cells(10 + sftfit2, 4).Value = "P. Area"
    Cells(11 + sftfit2, 4).Value = "S. Area"
    Cells(12 + sftfit2, 4).Value = "N. Area"
    Cells(13 + sftfit2, 4).Value = "Asym"
    Cells(14 + sftfit2, 4).Value = "Amp. rat."
    Cells(15 + sftfit2, 4).Value = "BE diff."
    Cells(11, 103).Value = DateValue(Now) & ", " & TimeValue(Now)   ' time stamp
    Cells(13, 103).FormulaR1C1 = "=R12C103 + (R12C103 - R15C103)*1.5"
    Cells(12, 103).FormulaR1C1 = "=PERCENTILE(R" & (startR) & "C" & (7 + Cells(8 + sftfit2, 2).Value) & ":R" & (endR) & "C" & (7 + Cells(8 + sftfit2, 2).Value) & ",0.75) "
    Cells(16, 103).FormulaR1C1 = "=PERCENTILE(R" & (startR) & "C" & (7 + Cells(8 + sftfit2, 2).Value) & ":R" & (endR) & "C" & (7 + Cells(8 + sftfit2, 2).Value) & ",0.5) "
    Cells(15, 103).FormulaR1C1 = "=PERCENTILE(R" & (startR) & "C" & (7 + Cells(8 + sftfit2, 2).Value) & ":R" & (endR) & "C" & (7 + Cells(8 + sftfit2, 2).Value) & ",0.25) "
    Cells(14, 103).FormulaR1C1 = "=R15C103 - (R12C103 - R15C103)*1.5"
    Cells(17, 103).FormulaR1C1 = "=Average(R" & (startR) & "C" & (7 + Cells(8 + sftfit2, 2).Value) & ":R" & (endR) & "C" & (7 + Cells(8 + sftfit2, 2).Value) & ") "
    Cells(18, 103).FormulaR1C1 = "=PERCENTILE(R" & (startR) & "C" & (7 + Cells(8 + sftfit2, 2).Value) & ":R" & (endR) & "C" & (7 + Cells(8 + sftfit2, 2).Value) & ",0) "
    Cells(19, 103).FormulaR1C1 = "=PERCENTILE(R" & (startR) & "C" & (7 + Cells(8 + sftfit2, 2).Value) & ":R" & (endR) & "C" & (7 + Cells(8 + sftfit2, 2).Value) & ",1) "
    Cells(21 + sftfit + numData, 4) = IntegrationTrapezoid(Range(Cells(21 + sftfit, 1), Cells(20 + sftfit + numData, 1)), Range(Cells(21 + sftfit, 4), Cells(20 + sftfit + numData, 4)))
    
    For q = 1 To j
        Cells(16 + sftfit2, 4 + q) = IntegrationTrapezoid(Range(Cells(21 + sftfit, 1), Cells(20 + sftfit + numData, 1)), Range(Cells(21 + sftfit, 4 + q), Cells(20 + sftfit + numData, 4 + q)))
        Cells(17 + sftfit2, 4 + q).FormulaR1C1 = "= R" & (16 + sftfit2) & "C / (R" & (9 + sftfit2) & "C)"
        Cells(18 + sftfit2, 4 + q).FormulaR1C1 = "= R" & (16 + sftfit2) & "C / R" & (19 + sftfit2) & "C"
        
        If strl(1) = "Pe" Or strl(1) = "Po" Then
            Cells(19 + sftfit2, 4 + q).Value = 1        ' CorrRSF
        Else
            Cells(19 + sftfit2, 4 + q).FormulaR1C1 = "= (R15C101 * (1 + R10C103 * (R" & (7 + sftfit2) & "C)*0.5*(3 * (cos(3.14*R24C2/180))^2 - 1)) * R" & (9 + sftfit2) & "C * ((R3C)^(R" & (16 + sftfit2) & "C2)) * R" & (14 + sftfit2) & "C2 * (((R" & (17 + sftfit2) & "C2^2)/((R" & (17 + sftfit2) & "C2^2)+((R3C)/(R" & (14 + sftfit2) & "C2))^2))^R" & (18 + sftfit2) & "C2))"
            ' norm factor * (1+beta*0.5*(3*cos^2 theta - 1)) * KE^(IMFP) * Trans(KE), here Trans(KE) = CAE * [(a^2)/{(a^2) + (KE/CAE)^2}]^b
            ' in simple case, KE^IMFP and Trans(KE) are cancelled out each other.
            ' revised for polarization of light factor: R10C103, if unpolarized a factor -0.5 otherwise 1.
        End If
    Next
    
    Cells(21 + sftfit + numData, 5 + j) = IntegrationTrapezoid(Range(Cells(21 + sftfit, 1), Cells(20 + sftfit + numData, 1)), Range(Cells(21 + sftfit, 5 + j), Cells(20 + sftfit + numData, 5 + j)))
    Range(Cells(11, 104), Cells(16, 104)).ClearContents
    
    If ActiveSheet.ChartObjects.Count <= 2 Or Cells(8, 101).Value < 0 Then GoTo SkipBarPlot
    ActiveSheet.ChartObjects(3).Activate
    With ActiveSheet.ChartObjects(3)
        With .Chart.Axes(xlValue, xlPrimary)
            .MinimumScale = ActiveSheet.ChartObjects(2).Chart.Axes(xlValue, xlSecondary).MinimumScale
            .MaximumScale = ActiveSheet.ChartObjects(2).Chart.Axes(xlValue, xlSecondary).MaximumScale
        End With
    End With
    
SkipBarPlot:
End Sub

Sub ShirleyBG() 'iteration mode
    Dim C1 As Variant, C2 As Variant
    
    Cells(1, 1).Value = "Shirley"
    If StrComp(mid$(LCase(Cells(1, 2).Value), 1, 1), "a", 1) = 0 Then
        Cells(1, 2).Value = "ABG"
        strBG2 = "ab"
        GoTo SkipShirley
    Else
        Cells(1, 2).Value = "BG"
        strBG2 = "bg"
    End If
    Cells(1, 3).Value = vbNullString
    strBG3 = vbNullString
    
    If Cells(8, 101).Value = 0 Then 'Or Cells(9, 101).Value > 0 Then
        Cells(2, 2).Value = 0.0001
        Cells(3, 2).Value = 100
    End If

    Cells(5, 2).Value = 0
    Cells(2, 1).Value = "Tolerance"
    Cells(3, 1).Value = "Max iteration"
    Cells(4, 1).Value = "Final k sum"
    Cells(5, 1).Value = "Iteration bg"
    
    Cells(20, 101).Value = "Shirley"
    Cells(20, 102).Value = Cells(1, 2).Value
    Cells(20, 103).Value = Cells(1, 3).Value
    
    If Cells(20 + sftfit, 2).Value = "Ab" Then ' for PE
        Range(Cells(startR, 3), Cells(endR, 3)) = Cells(startR, 2).Value
    Else
        Range(Cells(startR, 3), Cells(endR, 3)) = Cells(endR, 2).Value
    End If
    
    C1 = Range(Cells(startR, 1), Cells(endR, 1))    'C
    C2 = Range(Cells(startR, 2), Cells(endR, 2))    'A
    Range(Cells(startR, 3), Cells(endR, 3)) = ShirleyIteration(Cells(2, 2).Value, Cells(3, 2).Value, C1, C2, Cells(20 + sftfit, 2).Value)
    
    Cells(4, 2).Value = a0
    Cells(5, 2).Value = k
    
SkipShirley:
    Cells(11, 101).Value = "squares"
    Cells(20 + sftfit, 100).Value = "least squares"         ' least squares method
    If Cells(2, 101).Value <= 0 Then
        Cells(startR, 100).FormulaR1C1 = "=(RC2 - RC3)^2" ' CV this is the case for RC3 = 0
    Else
        Cells(startR, 100).FormulaR1C1 = "=(((RC2 - RC3)^2)/RC2)" ' CV
    End If
    Range(Cells(startR, 100), Cells(endR, 100)).FillDown
        
    If ns <= 0 Then
        Cells(6 + sftfit2, 2).FormulaR1C1 = "=AVERAGE(R" & startR & "C100:R" & endR & "C100)"
    Else
        Cells(6 + sftfit2, 2).FormulaR1C1 = "=(AVERAGE(R" & startR & "C100:R" & (startR + ns - 1) & "C100) + AVERAGE(R" & endR & "C100:R" & (endR - ns + 1) & "C100)) / 2"
    End If
    
    [A2:A6].Interior.Color = RGB(156, 204, 101)    '43
    [B2:B6].Interior.Color = RGB(197, 225, 165)    '35
End Sub

Function ShirleyIteration(Tol As Single, maxit As Integer, C1 As Variant, C2 As Variant, mode As String) As Variant
    ' Proctor and Sherwood algorithm 10.1021/ac00238a008 - iA should be a-b
    '
    Dim ksum As Single, ysum As Single, rsum As Single, B As Variant, Bnew As Variant, base As Single, bgend As Single
    
    p = UBound(C1)
    k = 0
    B = C2
    Bnew = C2

    If mode = "Ab" Then
        base = C2(1, 1)
        bgend = C2(p, 1)
    Else
        base = C2(p, 1)
        bgend = C2(1, 1)
    End If
    
    For n = 1 To p
        B(n, 1) = base
        Bnew(n, 1) = base
    Next
    
    Do
        k = k + 1

        If mode = "Ab" Then ' for PE
            ksum = 0
            
            For n = 1 To p - 1 Step 1
                ksum = ksum + (C1(n + 1, 1) - C1(n, 1)) * 0.5 * (C2(n, 1) + C2(n + 1, 1) - 2 * base - B(n, 1) - B(n + 1, 1))
            Next
            
            If ksum <> 0 Then ksum = (bgend - base) / ksum
            
            ' v9.07: running partial sum - for each n the old inner loop rebuilt
            ' the same q = 1..n-1 sum from zero; adding one term per n performs
            ' exactly the same sequence of Single additions (bit-identical),
            ' in O(p) instead of O(p^2) per iteration.
            ysum = 0
            For n = 1 To p
                If n > 1 Then
                    q = n - 1
                    ysum = ysum + (C1(q + 1, 1) - C1(q, 1)) * 0.5 * (C2(q, 1) + C2(q + 1, 1) - 2 * base - B(q, 1) - B(q + 1, 1))
                End If
                
                Bnew(n, 1) = ksum * ysum
            Next
            q = p       ' terminal value the old inner loop left in the global q
        Else
            ksum = 0
            
            For n = 1 To p - 1 Step 1
                ksum = ksum + (C1(n, 1) - C1(n + 1, 1)) * 0.5 * (C2(n, 1) + C2(n + 1, 1) - 2 * base - B(n, 1) - B(n + 1, 1))
            Next
            
            If ksum <> 0 Then ksum = (bgend - base) / ksum
            
            ' v9.07: running partial sum (see the PE branch above) - q = p-1..n
            ysum = 0
            For n = p To 1 Step -1
                If n < p Then
                    q = n
                    ysum = ysum + (C1(q, 1) - C1(q + 1, 1)) * 0.5 * (C2(q, 1) + C2(q + 1, 1) - 2 * base - B(q, 1) - B(q + 1, 1))
                End If
                
                Bnew(n, 1) = ksum * ysum
            Next
            q = 0       ' terminal value the old inner loop left in the global q
        End If
        
        rsum = 0
        For n = 1 To p
            rsum = rsum + (Bnew(n, 1) - B(n, 1))
        Next

        If Abs(rsum) / p < Tol Then
            For n = 1 To p
                Bnew(n, 1) = Bnew(n, 1) + base
            Next
            ShirleyIteration = Bnew
            Debug.Print k, "within tol", rsum / p
            a0 = ksum
            Exit Do
        ElseIf k = maxit Then
            For n = 1 To p
                Bnew(n, 1) = Bnew(n, 1) + base
            Next
            ShirleyIteration = Bnew
            Debug.Print k, "ite over", maxit
            Exit Do
        Else
            Debug.Print k, "loop"
            B = Bnew
        End If
    Loop
End Function

Function BG_StepE() As Double
' v9.09: energy step of the fit range (eV), used to turn the peak sums in the
' Shirley/Narrow-Shirley formulas into integrals (s in eV^-1, as in the paper).
    If endR > startR Then
        BG_StepE = Abs(Cells(startR + 1, 1).Value - Cells(startR, 1).Value)
    Else
        BG_StepE = 1
    End If
    If BG_StepE <= 0 Then BG_StepE = 1
End Function

Function BG_Num(ByVal v As Double) As String
' v9.09: number as formula text, always with "." as decimal mark.
    BG_Num = Trim$(Str$(v))
    If Left$(BG_Num, 1) = "." Then BG_Num = "0" & BG_Num
End Function

Function SVSC_sFormula() As String
' v9.09: SVSC parameter s (eV^-1) of the active Shirley background,
' s = |I_start - I_end| / (integral of the fitted peaks)   (Herrera-Gomez et al.,
' J. Phys. Chem. C 2025, 129, 22624, eq 3). The 9.08 cell showed
' |B2-B3|/range, i.e. tolerance and max iteration, not the Shirley parameter.
    SVSC_sFormula = "=ABS(R2C3-R3C3)/(" & BG_Num(BG_StepE()) & "*ABS(SUM(R" & startR & "C" & (5 + j) & ":R" & endR & "C" & (5 + j) & ")))"
End Function

Sub ShirleyActiveSetup()    ' simultaneous mode
    If Cells(8, 101).Value = 0 And fileNum = 1 Then
        Cells(1, 2).Value = "ABG"
        Cells(1, 3).Value = vbNullString
        Cells(20, 102).Value = Cells(1, 2).Value
        Cells(20, 103).Value = Cells(1, 3).Value
        
        Cells(2, 1).Value = Cells(2, 1).Value & "/I_start"
        Cells(3, 1).Value = Cells(3, 1).Value & "/I_end"
        If Cells(2, 3).Font.Bold = "False" Then Cells(2, 3).Value = Cells(startR, 2).Value
        If Cells(3, 3).Font.Bold = "False" Then Cells(3, 3).Value = Cells(endR, 2).Value
        Cells(4, 1).Value = Cells(4, 1).Value & "/Sf. eV-1"
        Cells(5, 1).Value = Cells(5, 1).Value & "/% Sf varied"
        If j > 0 And endR > startR Then Cells(4, 3).FormulaR1C1 = SVSC_sFormula()    ' v9.09: s_SVSC (eV-1), was |B2-B3|/range
        Cells(5, 3).Value = 40
    End If
    
    ' v9.07: build the per-row BG formulas in an array and write the column
    ' with ONE Range.FormulaR1C1 assignment instead of one cell write per row
    ' (this Sub runs on every pass of FitCurve's Resolve loop; single-cell
    ' formula writes are slow round trips on Mac Excel). Same formula text in
    ' every cell; the loops keep their direction, so the global k ends the same.
    Dim fA3() As Variant
    If endR >= startR Then ReDim fA3(1 To endR - startR + 1, 1 To 1)
    If Cells(20 + sftfit, 2).Value = "Ab" Then ' for PE
        For k = startR To endR Step 1
            fA3(k - startR + 1, 1) = "=R2C3 + (R3C3 - R2C3) * Sum(R" & startR & "C" & (5 + j) & ":R" & k & "C" & (5 + j) & ")/Sum(R" & startR & "C" & (5 + j) & ":R" & endR & "C" & (5 + j) & ")"
        Next
    Else        ' for BE
        For k = endR To startR Step -1
            fA3(k - startR + 1, 1) = "=R3C3 + (R2C3 - R3C3) * Sum(R" & k & "C" & (5 + j) & ":R" & endR & "C" & (5 + j) & ")/Sum(R" & startR & "C" & (5 + j) & ":R" & endR & "C" & (5 + j) & ")"
        Next
    End If
    If endR >= startR Then Range(Cells(startR, 3), Cells(endR, 3)).FormulaR1C1 = fA3
    
    If Cells(2, 3).Font.Bold = "True" Then
        SolverAdd CellRef:=Cells(2, 3), Relation:=2, FormulaText:=Cells(2, 3).Value
    Else
        ' v9.09: same limits for BE and "Ab" (C2 is the first-row level in both)
            SolverAdd CellRef:=Cells(2, 3), Relation:=1, FormulaText:=Cells(startR, 2).Value * (1 + Cells(5, 3).Value / 100) ' max
            SolverAdd CellRef:=Cells(2, 3), Relation:=3, FormulaText:=Cells(startR, 2).Value * (1 - Cells(5, 3).Value / 100) ' min
    End If
    If Cells(3, 3).Font.Bold = "True" Then
        SolverAdd CellRef:=Cells(3, 3), Relation:=2, FormulaText:=Cells(3, 3).Value
    Else
            SolverAdd CellRef:=Cells(3, 3), Relation:=1, FormulaText:=Cells(endR, 2).Value * (1 + Cells(5, 3).Value / 100) ' max
            SolverAdd CellRef:=Cells(3, 3), Relation:=3, FormulaText:=Cells(endR, 2).Value * (1 - Cells(5, 3).Value / 100) ' min
    End If
    ' v9.10: s_SVSC >= 0 as in the paper - the step only rises toward higher BE
    ' (higher photon energy in "Ab"), i.e. C2 >= C3 for BE and C3 >= C2 for
    ' "Ab". Through 9.09 the +-% limits let a weak step turn negative. Left out
    ' when both ends are fixed (bold), or when the limits leave no I_start >=
    ' I_end, so a dataset that slopes the other way still fits as before.
    Dim rHi As Long, rLo As Long, hiMax As Double, loMin As Double
    If Cells(20 + sftfit, 2).Value = "Ab" Then ' for PE: C3 (endR) is the high end
        rHi = 3: rLo = 2
    Else
        rHi = 2: rLo = 3
    End If
    If Cells(2, 3).Font.Bold = "False" Or Cells(3, 3).Font.Bold = "False" Then
        If Cells(rHi, 3).Font.Bold = "True" Then
            hiMax = Cells(rHi, 3).Value
        Else
            hiMax = Cells(IIf(rHi = 2, startR, endR), 2).Value * (1 + Cells(5, 3).Value / 100)
        End If
        If Cells(rLo, 3).Font.Bold = "True" Then
            loMin = Cells(rLo, 3).Value
        Else
            loMin = Cells(IIf(rLo = 2, startR, endR), 2).Value * (1 - Cells(5, 3).Value / 100)
        End If
        If hiMax >= loMin Then SolverAdd CellRef:=Cells(rHi, 3), Relation:=3, FormulaText:="$C$" & rLo
    End If

    SolverAdd CellRef:=Cells(4, 3), Relation:=2, FormulaText:=Cells(4, 3).Value
    SolverAdd CellRef:=Cells(5, 3), Relation:=2, FormulaText:=Cells(5, 3).Value
    [A2:A5].Interior.Color = RGB(156, 204, 101)    '43
    [B2:C5].Interior.Color = RGB(197, 225, 165)    '35
End Sub

Sub VictoreenBG()
    Cells(1, 1).Value = "Victoreen"
    Cells(1, 2).Value = "BG"
    Cells(1, 3).Value = vbNullString
    Cells(2, 1).Value = "a0: offset"
    Cells(3, 1).Value = "a1: slope"
    Cells(4, 1).Value = "a2: 2nd poly"
    Cells(5, 1).Value = "a3: 3rd poly"
    Cells(6, 1).Value = "a4: 4th poly"
    Cells(7, 1).Value = "Edge"
    Cells(8, 1).Value = "Pre-edge"
    Cells(9, 1).Value = "Post-edge"
    Cells(20, 101).Value = "Victoreen"
    Cells(20, 102).Value = Cells(1, 2).Value
    Cells(20, 103).Value = vbNullString
    
    For k = 2 To 6
        If Cells(k, 2).Font.Bold = "True" Then
        End If
    Next
    
    If Cells(8, 101).Value = 0 Then
        Cells(8, 2).Value = Cells(11 + sftfit2, 2).Value + (Cells(12 + sftfit2, 2).Value - Cells(11 + sftfit2, 2).Value) / 20
        Cells(9, 2).Value = Cells(12 + sftfit2, 2).Value - (Cells(12 + sftfit2, 2).Value - Cells(11 + sftfit2, 2).Value) / 20
        Cells(2, 2).Value = dblMin
        Cells(3, 2).Value = ((dblMax - dblMin) / (Cells(12 + sftfit2, 2).Value - Cells(11 + sftfit2, 2).Value)) / 2
        Cells(4, 2).Value = 0
        Cells(5, 2).Value = 0
        Cells(6, 2).Value = 0
        Cells(5, 2).Font.Bold = "True"
        Cells(6, 2).Font.Bold = "True"
    End If
    
    Cells(startR, 98).FormulaR1C1 = "= RC1 - R8C2"
    Range(Cells(startR, 98), Cells(endR, 98)).FillDown
    Cells(startR, 99).FormulaR1C1 = "= (2 * (RC1-R8C2) - (R" & startR & "C1 + R" & endR & "C1 -2*R8C2))/(R" & endR & "C1 - R" & startR & "C1)" ' PE
    Range(Cells(startR, 99), Cells(endR, 99)).FillDown
    Cells(startR, 3).FormulaR1C1 = "= R2C2 + (R3C2 * RC98) + (R4C2 * (RC98^2)) + (R5C2 * (RC98^3)) + (R6C2 * (RC98^4))"
    Range(Cells(startR, 3), Cells(endR, 3)).FillDown
    Cells(11, 101).Value = "squares"
    Cells(20 + sftfit, 100).Value = "least squares"         ' least squares method
    If Cells(2, 101).Value <= 0 Then
        Cells(startR, 100).FormulaR1C1 = "=(RC2 - RC3)^2" ' CV this is the case for RC3 = 0
    Else
        Cells(startR, 100).FormulaR1C1 = "=(((RC2 - RC3)^2)/RC2)" ' CV
    End If
    Range(Cells(startR, 100), Cells(endR, 100)).FillDown
    
    If Cells(8, 2).Value = vbNullString Then    ' the same as polynoial BG
        Cells(6 + sftfit2, 2).FormulaR1C1 = "=AVERAGE(R" & startR & "C100:R" & endR & "C100)"
        Cells(8, 1).Value = "No edge"
    ElseIf Cells(8, 2).Value < Cells(12 + sftfit2, 2).Value And Cells(8, 2).Value > Cells(11 + sftfit2, 2).Value Then
        If Cells(20 + sftfit, 2).Value = "In" Then
            iRow = endR - CInt(Abs(Cells(8, 2).Value - Cells(11 + sftfit2, 2).Value) / Abs(Cells(startR + 1, 1).Value - Cells(startR, 1).Value))
            Cells(6 + sftfit2, 2).FormulaR1C1 = "=AVERAGE(R" & iRow & "C100:R" & endR & "C100)"
        ElseIf Cells(20 + sftfit, 2).Value = "Ab" Then
            iRow = startR + CInt(Abs(Cells(8, 2).Value - Cells(11 + sftfit2, 2).Value) / Abs(Cells(startR + 1, 1).Value - Cells(startR, 1).Value))
            Cells(6 + sftfit2, 2).FormulaR1C1 = "=AVERAGE(R" & startR & "C100:R" & iRow & "C100)"
        End If
    Else
        Cells(8, 1).Value = "Both ends"
        If ns <= 0 Then
            Cells(6 + sftfit2, 2).FormulaR1C1 = "=AVERAGE(R" & startR & "C100:R" & endR & "C100)"
        Else
            Cells(6 + sftfit2, 2).FormulaR1C1 = "=(AVERAGE(R" & startR & "C100:R" & (startR + ns - 1) & "C100) + AVERAGE(R" & endR & "C100:R" & (endR - ns + 1) & "C100)) / 2"
        End If
    End If
        
    SolverOk SetCell:=Cells(6 + sftfit2, 2), MaxMinVal:=2, ValueOf:="0", ByChange:=Range(Cells(2, 2), Cells(6, 2))
    
    For k = 2 To 6
        If Cells(k, 2).Font.Bold = "True" Then
            SolverAdd CellRef:=Cells(k, 2), Relation:=2, FormulaText:=Cells(k, 2)
        Else
            'SolverAdd CellRef:=Cells(k, 2), Relation:=3, FormulaText:=-1 ' min
            'SolverAdd CellRef:=Cells(k, 2), Relation:=1, FormulaText:=1 ' max
        End If
    Next

    SolverSolve UserFinish:=True
    Call ScreenOff
    SolverFinish KeepFinal:=1
    Call ScreenOff
    [A2:A6].Interior.Color = RGB(156, 204, 101)    '43
    [B2:B6].Interior.Color = RGB(197, 225, 165)    '35
    [A7:B7].Interior.Color = xlNone
    [A8:A9].Interior.Color = RGB(159, 168, 218)
    [B8:B9].Interior.Color = RGB(197, 202, 233)
End Sub

Sub PolynominalShirleyBG()
    Dim C1 As Variant, C2 As Variant
    
    Cells(1, 1).Value = "Polynominal"
    Cells(1, 2).Value = "Shirley"
    
    If StrComp(mid$(LCase(Cells(1, 3).Value), 1, 1), "a", 1) = 0 Then
        Cells(1, 3).Value = "ABG"
    Else
        Cells(1, 3).Value = "BG"
    End If
    
    Cells(2, 1).Value = "Tolerance"
    Cells(3, 1).Value = "Max iteration"
    Cells(4, 1).Value = "Final k sum"
    Cells(5, 1).Value = "Iteration bg + fit"
    Cells(6, 1).Value = "Ratio S:P"
    Cells(7, 1).Value = "0th poly"
    Cells(8, 1).Value = "1st poly"
    Cells(9, 1).Value = "2nd poly"
    Cells(10, 1).Value = "3rd poly"
    
    Cells(20, 101).Value = "Polynominal"
    Cells(20, 102).Value = "Shirley"
    Cells(20, 103).Value = Cells(1, 3).Value
    
    If Cells(8, 101).Value = 0 Then
        Cells(2, 2).Value = 0.0001
        Cells(3, 2).Value = 100
    End If
    
    For k = 2 To 10
        If Cells(k, 2).Font.Bold = "True" Then

        ElseIf k = 4 Then
            'Cells(4, 2).Value = Cells(3, 2).Value
        ElseIf k = 6 Then
            If Cells(8, 101).Value = 0 Or IsEmpty(Cells(k, 2).Value) Then Cells(6, 2).Value = 0.5
        ElseIf k = 7 Then
            If Cells(8, 101).Value = 0 Or IsEmpty(Cells(k, 2).Value) Then Cells(7, 2).Value = Cells(2, 101).Value
        ElseIf k = 8 Then
            If Abs(Cells(k, 2).Value) > Abs(Cells(7, 2).Value) Or IsEmpty(Cells(k, 2).Value) Then Cells(k, 2).Value = 0
        ElseIf k = 9 Then
            If Abs(Cells(k, 2).Value) > Abs(Cells(7, 2).Value) Or IsEmpty(Cells(k, 2).Value) Then Cells(k, 2).Value = 0
        ElseIf k = 10 Then
            If Abs(Cells(k, 2).Value) > Abs(Cells(7, 2).Value) Or IsEmpty(Cells(k, 2).Value) Then Cells(k, 2).Value = 0
        End If
    Next
    
    Cells(startR, 98).FormulaR1C1 = "= (2 * RC1 - (R" & startR & "C1 + R" & endR & "C1))/(R" & endR & "C1 - R" & startR & "C1)"
    Range(Cells(startR, 98), Cells(endR, 98)).FillDown
    
    If Cells(20 + sftfit, 2).Value = "Ab" Then ' for PE
        Range(Cells(startR, 3), Cells(endR, 3)) = Cells(startR, 2).Value
    Else
        Range(Cells(startR, 3), Cells(endR, 3)) = Cells(endR, 2).Value
    End If
    
    If strBG3 = "ab" Then Call RestoreAppState: Exit Sub
    
    C1 = Range(Cells(startR, 1), Cells(endR, 1))    'C
    C2 = Range(Cells(startR, 2), Cells(endR, 2))    'A
    Range(Cells(startR, 99), Cells(endR, 99)) = ShirleyIteration(Cells(2, 2).Value, Cells(3, 2).Value, C1, C2, Cells(20 + sftfit, 2).Value)

    Cells(4, 2).Value = a0
    Cells(5, 2).Value = k

    If Cells(20 + sftfit, 2).Value = "Ab" Then ' for PE
        Cells(startR, 3).FormulaR1C1 = "=(R6C2*(RC99 - R" & startR & "C99)) + ((1-R6C2) * (R7C2 +(R8C2 * RC98) + (R9C2 * (RC98)^2) + (R10C2 * (RC98)^3)))"
    Else
        Cells(startR, 3).FormulaR1C1 = "=(R6C2*(RC99 - R" & endR & "C99)) + ((1-R6C2) * (R7C2 +(R8C2 * RC98) + (R9C2 * (RC98)^2) + (R10C2 * (RC98)^3)))"
    End If
    
    Range(Cells(startR, 3), Cells(endR, 3)).FillDown
    
    Cells(20 + sftfit, 98).Value = "norm x"
    Cells(20 + sftfit, 99).Value = "shirley"
    
    Cells(11, 101).Value = "squares"
    Cells(20 + sftfit, 100).Value = "least squares"         ' least squares method
    If Cells(2, 101).Value <= 0 Then
        Cells(startR, 100).FormulaR1C1 = "=(RC2 - RC3)^2" ' CV this is the case for RC3 = 0
    Else
        Cells(startR, 100).FormulaR1C1 = "=(((RC2 - RC3)^2)/RC2)" ' CV
    End If
    Range(Cells(startR, 100), Cells(endR, 100)).FillDown
    
    If ns <= 0 Then
        Cells(6 + sftfit2, 2).FormulaR1C1 = "=AVERAGE(R" & startR & "C100:R" & endR & "C100)"
    Else
        Cells(6 + sftfit2, 2).FormulaR1C1 = "=(AVERAGE(R" & startR & "C100:R" & (startR + ns - 1) & "C100) + AVERAGE(R" & endR & "C100:R" & (endR - ns + 1) & "C100)) / 2"
    End If
    
    SolverOk SetCell:=Cells(6 + sftfit2, 2), MaxMinVal:=2, ValueOf:="0", ByChange:=Range(Cells(6, 2), Cells(10, 2))
    SolverAdd CellRef:=Cells(6, 2), Relation:=1, FormulaText:=1 ' max ratio
    SolverAdd CellRef:=Cells(6, 2), Relation:=3, FormulaText:=0 ' min ratio
    
    For k = 6 To 10
        If Cells(k, 2).Font.Bold = "True" Then
            SolverAdd CellRef:=Cells(k, 2), Relation:=2, FormulaText:=Cells(k, 2)
        ElseIf k = 8 Then
            SolverAdd CellRef:=Cells(8, 2), Relation:=1, FormulaText:=Cells(7, 2) / 1
        ElseIf k = 9 Then
            SolverAdd CellRef:=Cells(9, 2), Relation:=1, FormulaText:=Cells(8, 2) / 1
        ElseIf k = 10 Then
            SolverAdd CellRef:=Cells(10, 2), Relation:=1, FormulaText:=Cells(9, 2) / 1
        End If
    Next
    
    SolverSolve UserFinish:=True
    Call ScreenOff
    SolverFinish KeepFinal:=1
    Call ScreenOff
    
    Range(Cells(6, 1), Cells(10, 1)).Interior.Color = RGB(156, 204, 101)   '43
    Range(Cells(6, 2), Cells(10, 2)).Interior.Color = RGB(197, 225, 165)   '35
End Sub

Sub ErfBG() ' "error function" developing phase, Fit well after the Shirley BG process.
    Cells(1, 1).Value = "Erf"
    Cells(1, 2).Value = "BG"
    Cells(1, 3).Value = vbNullString
    
    Cells(20, 101).Value = "Erf"
    Cells(20, 102).Value = "BG"
    Cells(20, 103).Value = vbNullString
    
    For k = 2 To 7
        If Cells(k, 2).Font.Bold = "True" Then
        End If
    Next
    
    Cells(2, 1).Value = "Const. BG"
    Cells(3, 1).Value = "Step height"
    Cells(4, 1).Value = "Inflection"
    Cells(5, 1).Value = "Step width"
    Cells(6, 1).Value = "Slope"
    Cells(7, 1).Value = "ratio R:L"
    
    'Debug.Print Cells(8, 101).Value
    If Cells(8, 101).Value = 0 And Cells(4, 2).Font.Bold = "False" Then
        Cells(6, 2).Value = 0.4
        Cells(3, 2).Value = (Cells(3, 101).Value - Cells(2, 101).Value) / 2
        Cells(4, 2).Value = Cells(11 + sftfit2, 2).Value + (Cells(12 + sftfit2, 2).Value - Cells(11 + sftfit2, 2).Value) / 4
        Cells(5, 2).Value = 2
    End If
    
    Cells(startR, 3).FormulaR1C1 = "=R2C2 + (1-R7C2) *(R6C2 * (RC1 - R4C2)) + R7C2 * R3C2*(1+erf((RC1 - R4C2)/(sqrt(2)*R5C2/2.35)))/2"
    Range(Cells(startR, 3), Cells(endR, 3)).FillDown
    
    Cells(11, 101).Value = "squares"
    Cells(20 + sftfit, 100).Value = "least squares"         ' least squares method
    If Cells(2, 101).Value <= 0 Then
        Cells(startR, 100).FormulaR1C1 = "=(RC2 - RC3)^2" ' CV this is the case for RC3 = 0
    Else
        Cells(startR, 100).FormulaR1C1 = "=(((RC2 - RC3)^2)/RC2)" ' CV
    End If
    
    Range(Cells(startR, 100), Cells(endR, 100)).FillDown
    
    If ns <= 0 Then
        Cells(6 + sftfit2, 2).FormulaR1C1 = "=AVERAGE(R" & startR & "C100:R" & endR & "C100)"
    Else
        Cells(6 + sftfit2, 2).FormulaR1C1 = "=(AVERAGE(R" & startR & "C100:R" & (startR + ns - 1) & "C100) + AVERAGE(R" & endR & "C100:R" & (endR - ns + 1) & "C100)) / 2"
    End If
    'Cells(6 + sftfit2, 2).FormulaR1C1 = "=AVERAGE(R" & startR & "C100:R" & endR & "C100)"
    
    SolverOk SetCell:=Cells(6 + sftfit2, 2), MaxMinVal:=2, ValueOf:="0", ByChange:=Range(Cells(2, 2), Cells(7, 2))
    SolverAdd CellRef:=Cells(4, 2), Relation:=3, FormulaText:=Cells(11 + sftfit2, 2).Value        ' This is a point to control the position of inflection
    SolverAdd CellRef:=Cells(4, 2), Relation:=1, FormulaText:=Cells(12 + sftfit2, 2).Value
    SolverAdd CellRef:=Cells(5, 2), Relation:=3, FormulaText:=1 'step width minimum
    SolverAdd CellRef:=Cells(5, 2), Relation:=1, FormulaText:=(Cells(12 + sftfit2, 2).Value - Cells(11 + sftfit2, 2).Value)
    SolverAdd CellRef:=Cells(3, 2), Relation:=3, FormulaText:=0
    SolverAdd CellRef:=Cells(3, 2), Relation:=1, FormulaText:=(Cells(3, 101).Value - Cells(2, 101).Value)
    SolverAdd CellRef:=Cells(2, 2), Relation:=3, FormulaText:=0
    SolverAdd CellRef:=Cells(6, 2), Relation:=3, FormulaText:=-1
    SolverAdd CellRef:=Cells(6, 2), Relation:=1, FormulaText:=1
    SolverAdd CellRef:=Cells(7, 2), Relation:=3, FormulaText:=0
    SolverAdd CellRef:=Cells(7, 2), Relation:=1, FormulaText:=1
    
    For k = 2 To 7
        If Cells(k, 2).Font.Bold = "True" Then
            SolverAdd CellRef:=Cells(k, 2), Relation:=2, FormulaText:=Cells(k, 2)
        End If
    Next

    SolverSolve UserFinish:=True
    Call ScreenOff
    SolverFinish KeepFinal:=1
    Call ScreenOff

    Range(Cells(6, 1), Cells(7, 1)).Interior.Color = RGB(156, 204, 101)  '43
    Range(Cells(6, 2), Cells(7, 2)).Interior.Color = RGB(197, 225, 165)  '35
End Sub

Sub TangentArcBG()
    Cells(1, 1).Value = "Arctan"
    Cells(1, 2).Value = "BG"
    Cells(1, 3).Value = vbNullString
    Cells(20, 101).Value = "Arctan"
    Cells(20, 102).Value = Cells(1, 2).Value
    Cells(20, 103).Value = vbNullString
    
    Cells(2, 1).Value = "Const. BG"
    Cells(3, 1).Value = "Step height"
    Cells(4, 1).Value = "Inflection"
    Cells(5, 1).Value = "Step width"
    Cells(6, 1).Value = "Slope"
    Cells(7, 1).Value = "ratio A:L"
    
    If strBG0 = "ck" Then
        Cells(4, 2).Value = 291
        Cells(5, 2).Value = 1.8
        Cells(6, 2).Value = 0
        Cells(7, 2).Value = 1
        Range(Cells(4, 2), Cells(7, 2)).Font.Bold = "True"
    ElseIf Cells(8, 101).Value = 0 And Cells(4, 2).Font.Bold = "False" Then
        Cells(6, 2).Value = 0.4
        Cells(3, 2).Value = (Cells(3, 101).Value - Cells(2, 101).Value) / 2
        Cells(4, 2).Value = Cells(11 + sftfit2, 2).Value + (Cells(12 + sftfit2, 2).Value - Cells(11 + sftfit2, 2).Value) / 4
        Cells(5, 2).Value = 2
    End If
    
    Cells(startR, 3).FormulaR1C1 = "=R2C2 + (1-R7C2) * (R6C2 * (RC1 - R4C2)) + R7C2 * (R3C2 * ((0.5) + (1/3.14) * ATAN((RC1 - R4C2)/(sqrt(2)*R5C2/2.35))))"
    ' https://lmfit.github.io/lmfit-py/builtin_models.html#lmfit.models.StepModel
    Range(Cells(startR, 3), Cells(endR, 3)).FillDown
    Cells(11, 101).Value = "squares"
    Cells(20 + sftfit, 100).Value = "least squares"         ' least squares method
    If Cells(2, 101).Value <= 0 Then
        Cells(startR, 100).FormulaR1C1 = "=(RC2 - RC3)^2" ' CV this is the case for RC3 = 0
    Else
        Cells(startR, 100).FormulaR1C1 = "=(((RC2 - RC3)^2)/RC2)" ' CV
    End If
    Range(Cells(startR, 100), Cells(endR, 100)).FillDown
    If ns <= 0 Then
        Cells(6 + sftfit2, 2).FormulaR1C1 = "=AVERAGE(R" & startR & "C100:R" & endR & "C100)"
    Else
        Cells(6 + sftfit2, 2).FormulaR1C1 = "=(AVERAGE(R" & startR & "C100:R" & (startR + ns - 1) & "C100) + AVERAGE(R" & endR & "C100:R" & (endR - ns + 1) & "C100)) / 2"
    End If

    SolverOk SetCell:=Cells(6 + sftfit2, 2), MaxMinVal:=2, ValueOf:="0", ByChange:=Range(Cells(2, 2), Cells(7, 2))
    SolverAdd CellRef:=Cells(4, 2), Relation:=3, FormulaText:=Cells(11 + sftfit2, 2).Value        ' This is a point to control the position of inflection
    SolverAdd CellRef:=Cells(4, 2), Relation:=1, FormulaText:=Cells(12 + sftfit2, 2).Value
    SolverAdd CellRef:=Cells(5, 2), Relation:=3, FormulaText:=0.1 'step width minimum
    SolverAdd CellRef:=Cells(5, 2), Relation:=1, FormulaText:=(Cells(12 + sftfit2, 2).Value - Cells(11 + sftfit2, 2).Value)
    SolverAdd CellRef:=Cells(3, 2), Relation:=3, FormulaText:=(Cells(2, 101).Value - Cells(3, 101).Value)
    SolverAdd CellRef:=Cells(3, 2), Relation:=1, FormulaText:=(Cells(3, 101).Value - Cells(2, 101).Value)
    SolverAdd CellRef:=Cells(2, 2), Relation:=3, FormulaText:=0
    SolverAdd CellRef:=Cells(6, 2), Relation:=3, FormulaText:=-1
    SolverAdd CellRef:=Cells(6, 2), Relation:=1, FormulaText:=1
    SolverAdd CellRef:=Cells(7, 2), Relation:=3, FormulaText:=0
    SolverAdd CellRef:=Cells(7, 2), Relation:=1, FormulaText:=1
    
    For k = 2 To 7
        If Cells(k, 2).Font.Bold = "True" Then
            SolverAdd CellRef:=Cells(k, 2), Relation:=2, FormulaText:=Cells(k, 2)
        End If
    Next

    SolverSolve UserFinish:=True
    Call ScreenOff
    SolverFinish KeepFinal:=1
    Call ScreenOff
    Range(Cells(6, 1), Cells(7, 1)).Interior.Color = RGB(156, 204, 101)  '43
    Range(Cells(6, 2), Cells(7, 2)).Interior.Color = RGB(197, 225, 165)  '35
End Sub

Sub PolynominalBG()
    If StrComp(strl(1), "Po", 1) = 0 Then
    Else
        For k = 2 To 5
            If Cells(k, 2).Font.Bold = "True" Then
            ElseIf Cells(8, 101).Value = 0 Then
                If k = 2 Then
                    'If Abs(Cells(2, 2).Value) > 10 Or Abs(Cells(2, 2).Value) < 1 Then Cells(2, 2).Value = 5
                    Cells(2, 2).Value = (Cells(2, 101).Value)
                ElseIf k = 3 Then
                    If Abs(Cells(3, 2).Value) > Abs(Cells(2, 2).Value) Then Cells(3, 2).Value = Cells(2, 2).Value / 2 '0.1
                ElseIf k = 4 Then
                    Cells(4, 2).Value = 0
                ElseIf k = 5 Then
                    Cells(5, 2).Value = 0
                    Cells(5, 2).Font.Bold = "True"
                End If
            End If
        Next
    End If
    
    Cells(1, 1).Value = "Polynominal"
    
    If StrComp(mid$(LCase(Cells(1, 2).Value), 1, 1), "a", 1) = 0 Then
        Cells(1, 2).Value = "ABG"
        ns = 0
    Else
        Cells(1, 2).Value = "BG"
    End If
    
    Cells(1, 3).Value = vbNullString
    Cells(2, 1).Value = "a0"
    Cells(3, 1).Value = "a1"
    Cells(4, 1).Value = "a2"
    Cells(5, 1).Value = "a3"
    Cells(20, 101).Value = "Polynominal"
    Cells(20, 102).Value = Cells(1, 2).Value
    Cells(20, 103).Value = vbNullString
    Cells(startR, 99).FormulaR1C1 = "= (2 * RC1 - (R" & startR & "C1 + R" & endR & "C1))/(R" & endR & "C1 - R" & startR & "C1)"
    Range(Cells(startR, 99), Cells(endR, 99)).FillDown
    Cells(startR, 3).FormulaR1C1 = "=R2C2 + (R3C2 * RC99) + (R4C2 * (RC99)^2) + (R5C2 * (RC99)^3)"
    Range(Cells(startR, 3), Cells(endR, 3)).FillDown
    
    Cells(11, 101).Value = "squares"
    Cells(20 + sftfit, 100).Value = "least squares"         ' least squares method
    If Cells(2, 101).Value <= 0 Then
        Cells(startR, 100).FormulaR1C1 = "=(RC2 - RC3)^2" ' CV this is the case for RC3 = 0
    Else
        Cells(startR, 100).FormulaR1C1 = "=(((RC2 - RC3)^2)/RC2)" ' CV
    End If
    
    Range(Cells(startR, 100), Cells(endR, 100)).FillDown
    If ns <= 0 Then
        Cells(6 + sftfit2, 2).FormulaR1C1 = "=AVERAGE(R" & startR & "C100:R" & endR & "C100)"
    Else
        Cells(6 + sftfit2, 2).FormulaR1C1 = "=(AVERAGE(R" & startR & "C100:R" & (startR + ns - 1) & "C100) + AVERAGE(R" & endR & "C100:R" & (endR - ns + 1) & "C100)) / 2"
    End If
    SolverOk SetCell:=Cells(6 + sftfit2, 2), MaxMinVal:=2, ValueOf:="0", ByChange:=Range(Cells(2, 2), Cells(5, 2))
    
    For k = 2 To 5
        If Cells(k, 2).Font.Bold = "True" Then
            SolverAdd CellRef:=Cells(k, 2), Relation:=2, FormulaText:=Cells(k, 2)
        End If
    Next
    
    SolverSolve UserFinish:=True
    Call ScreenOff
    SolverFinish KeepFinal:=1
End Sub

Sub PolynominalNormalBG()   ' this is non-normalized x ; used for tau plot (optical band gap)
    If StrComp(strl(1), "Po", 1) = 0 Then
        
    Else
        For k = 2 To 5
            If Cells(k, 2).Font.Bold = "True" Then
            ElseIf Cells(8, 101).Value = 0 Then
                If k = 2 Then
                    'If Abs(Cells(2, 2).Value) > 10 Or Abs(Cells(2, 2).Value) < 1 Then Cells(2, 2).Value = 5
                    Cells(2, 2).Value = (Cells(2, 101).Value)
                ElseIf k = 3 Then
                    If Abs(Cells(3, 2).Value) > Abs(Cells(2, 2).Value) Then Cells(3, 2).Value = Cells(2, 2).Value / 2 '0.1
                ElseIf k = 4 Then
                    If Abs(Cells(4, 2).Value) > Abs(Cells(2, 2).Value) Then Cells(4, 2).Value = Cells(2, 2).Value / 5 '0.01
                ElseIf k = 5 Then
                    If Abs(Cells(5, 2).Value) > Abs(Cells(2, 2).Value) Then Cells(5, 2).Value = Cells(2, 2).Value / 10 '0.001
                End If
            End If
        Next
    End If
    
    Cells(1, 1).Value = "Polynominal"
    Cells(1, 2).Value = "Normal"
    
    If StrComp(mid$(LCase(Cells(1, 3).Value), 1, 1), "a", 1) = 0 Then
        Cells(1, 3).Value = "ABG"
    Else
        Cells(1, 3).Value = "BG"
    End If
    
    Cells(2, 1).Value = "a0"
    Cells(3, 1).Value = "a1"
    Cells(4, 1).Value = "a2"
    Cells(5, 1).Value = "a3"
    
    Cells(20, 101).Value = "Polynominal"
    Cells(20, 102).Value = "Normal"
    Cells(20, 103).Value = Cells(1, 3).Value
    
    Cells(startR, 3).FormulaR1C1 = "=R2C2 + (R3C2 * RC1) + (R4C2 * (RC1)^2) + (R5C2 * (RC1)^3)"
    Range(Cells(startR, 3), Cells(endR, 3)).FillDown
    
    Cells(11, 101).Value = "squares"
    Cells(20 + sftfit, 100).Value = "least squares"         ' least squares method
    If Cells(2, 101).Value <= 0 Then
        Cells(startR, 100).FormulaR1C1 = "=(RC2 - RC3)^2" ' CV this is the case for RC3 = 0
    Else
        Cells(startR, 100).FormulaR1C1 = "=(((RC2 - RC3)^2)/RC2)" ' CV
    End If

    Range(Cells(startR, 100), Cells(endR, 100)).FillDown

    If ns <= 0 Then
        Cells(6 + sftfit2, 2).FormulaR1C1 = "=AVERAGE(R" & startR & "C100:R" & endR & "C100)"
    Else
        Cells(6 + sftfit2, 2).FormulaR1C1 = "=(AVERAGE(R" & startR & "C100:R" & (startR + ns - 1) & "C100) + AVERAGE(R" & endR & "C100:R" & (endR - ns + 1) & "C100)) / 2"
    End If
    
    SolverOk SetCell:=Cells(6 + sftfit2, 2), MaxMinVal:=2, ValueOf:="0", ByChange:=Range(Cells(2, 2), Cells(5, 2))
    
    For k = 2 To 5
        If Cells(k, 2).Font.Bold = "True" Then
            SolverAdd CellRef:=Cells(k, 2), Relation:=2, FormulaText:=Cells(k, 2)
        End If
    Next
    
    SolverSolve UserFinish:=True
    Call ScreenOff
    SolverFinish KeepFinal:=1
End Sub

Function TougaardIteration(C1 As Variant, C2 As Variant, Tol As Single, maxit As Integer, tB As Single, tC As Single, tCd As Single, tD As Single, mode As String) As Variant
    Dim Bnew As Variant, ysum As Single, rsum As Single, ys() As Single
    
    p = UBound(C1)
    Bnew = C1
    
    For n = 1 To p
        Bnew(n, 1) = 0
    Next

    ' v9.07: the O(p^2) Tougaard integral below depends only on C1, C2, tC,
    ' tCd and tD - none of which change inside the Do loop (only tB does) - so
    ' it is computed once here instead of on every iteration (maxit is 100 for
    ' the Shirley+Tougaard/Narrow/PolyTougaard BGs). Same expressions, same
    ' Single accumulation order, so every ys(n) - and hence every Bnew value
    ' and the final n/q/k - is bit-for-bit what the old loop produced.
    ReDim ys(1 To p)
    If mode = "Ab" Then ' for PE
        For n = p To 1 Step -1
            ysum = 0
            
            For q = p To n Step -1
                ysum = ysum + (C2(q, 1)) * (C1(q, 1) - C1(n, 1)) * (C1(2, 1) - C1(1, 1)) / ((tC + tCd * (C1(q, 1) - C1(n, 1)) ^ 2) ^ 2 + tD * (C1(q, 1) - C1(n, 1)) ^ 2)
            Next
            
            ys(n) = ysum
        Next
    Else
        For n = p To 1 Step -1
            ysum = 0
            
            For q = p To n Step -1
                ysum = ysum + (C2(q, 1)) * (C1(n, 1) - C1(q, 1)) * (C1(1, 1) - C1(2, 1)) / ((tC + tCd * (C1(n, 1) - C1(q, 1)) ^ 2) ^ 2 + tD * (C1(n, 1) - C1(q, 1)) ^ 2)
            Next
            
            ys(n) = ysum
        Next
    End If

    k = 0
    Do
        k = k + 1
        For n = p To 1 Step -1
            Bnew(n, 1) = ys(n) * tB + C2(p, 1)
        Next
        
        rsum = Bnew(1, 1) - C2(1, 1)
        If Abs(rsum) < (Tol * Bnew(1, 1)) Or maxit <= 1 Then
            TougaardIteration = Bnew
            a0 = tB
            Exit Do
        ElseIf k < maxit Then
            tB = tB - (rsum / Bnew(1, 1)) * tB * 0.5
        Else
            TougaardIteration = Bnew
            a0 = tB
            Exit Do
        End If
    Loop
End Function

Sub TougaardBG()
    Dim pnpara As String, maxit As Integer, C1 As Variant, C2 As Variant, tCd As Single
    
    If StrComp(mid$(Cells(6, 1).Value, 1, 6), "C (C'=", 1) = 0 And IsNumeric(mid$(Cells(6, 1).Value, 7, 2)) = True Then
        tCd = mid$(Cells(6, 1).Value, 7, 2)
        If tCd = 1 Then
            pnpara = "+1"
        ElseIf tCd = -1 Then
            pnpara = "-1"
        Else
            tCd = 1
            pnpara = "+1"
        End If
    Else
        tCd = 1
        pnpara = "+1"
    End If
    
    Cells(1, 1).Value = "Tougaard"
    
    If StrComp(mid$(LCase(Cells(1, 2).Value), 1, 1), "a", 1) = 0 Then
        Cells(1, 2).Value = "ABG"
    Else
        Cells(1, 2).Value = "BG"
    End If
    
'    If Cells(10, 101).Value < 1 Then Cells(10, 101).Value = 1
    If Cells(8, 101).Value = 0 Then 'Or Cells(9, 101).Value > 0 Then
        Cells(2, 2).Value = 0.0001
        Cells(3, 2).Value = 10
    End If
    
    Cells(1, 3).Value = vbNullString
    Cells(2, 1).Value = "Tolerance"
    Cells(3, 1).Value = "Max iteration"
    Cells(4, 1).Value = "Final iteration"
    Cells(5, 1).Value = "B"
    Cells(6, 1).Value = "C (C'=" & pnpara & ")"
    Cells(7, 1).Value = "D"

    maxit = Cells(3, 2).Value
    
    Cells(20, 101).Value = "Tougaard"
    Cells(20, 102).Value = Cells(1, 2).Value
    Cells(20, 103).Value = vbNullString
    
    If StrComp(strLabel, "a", 1) = 0 Then
        Cells(1, 2).Value = "ABG"
    End If
    
    For k = 5 To 7
        If Cells(k, 2).Font.Bold = "True" Then
            If k = 5 Then maxit = 1
        ElseIf k = 5 Then
            Cells(5, 2).Value = 2866    '2866 or 1840 or 736
            'If Cells(2, 2).Value > 3000 Or Cells(2, 2).Value < 200 Then Cells(2, 2).Value = 2866
        ElseIf k = 6 Then
            Cells(6, 2).Value = 1643    '1643 or 1000 or 400
            'If Cells(3, 2).Value > 2000 Or Cells(3, 2).Value < 1000 Then Cells(3, 2).Value = 1643
        ElseIf k = 7 Then
            Cells(7, 2).Value = 1       ' 1 default
            'If Cells(4, 2).Value > 1000 Or Cells(4, 2).Value < 0 Then Cells(4, 2).Value = 0
        End If
    Next
    
    C1 = Range(Cells(startR, 1), Cells(endR, 1))    'C
    C2 = Range(Cells(startR, 2), Cells(endR, 2))    'A
    
    Range(Cells(startR, 3), Cells(endR, 3)) = TougaardIteration(C1, C2, Cells(2, 2).Value, maxit, Cells(5, 2).Value, Cells(6, 2).Value, tCd, Cells(7, 2).Value, Cells(20 + sftfit, 2).Value)
    'If IsEmpty(strErr) = False Then Exit Sub    ' due to switching abg mode
    
    Cells(4, 2).Value = k
    Cells(5, 2).Value = a0
    
    Cells(20 + sftfit, 99).Value = "Toug"
    
    If StrComp(mid$(LCase(Cells(11, 101).Value), 1, 1), "a", 1) = 0 Then ' least absolute value method
        Cells(11, 101).Value = "absolute"
        Cells(20 + sftfit, 100).Value = "least absolute"
        If Cells(2, 101).Value <= 0 Then
            Cells(startR, 100).FormulaR1C1 = "= Abs(RC2 - RC3)" ' CV     ' added abs to solve sonvergence if negative data
        Else
            Cells(startR, 100).FormulaR1C1 = "= Abs((RC2 - RC3)/(RC2))" ' CV     ' added abs to solve sonvergence if negative data
        End If
    Else
        Cells(11, 101).Value = "squares"
        Cells(20 + sftfit, 100).Value = "least squares"         ' least squares method
        If Cells(2, 101).Value <= 0 Then
            Cells(startR, 100).FormulaR1C1 = "=(RC2 - RC3)^2" ' CV this is the case for RC3 = 0
        Else
            Cells(startR, 100).FormulaR1C1 = "=(((RC2 - RC3)^2)/RC2)" ' CV
        End If
    End If
    
    'Cells(startR, 100).FormulaR1C1 = "=((RC2 - RC3)^2)/((RC2 + RC3)^2)" ' CV
    'Cells(startR, 100).FormulaR1C1 = "=((RC2 - RC3)^2)/(abs(RC3))" ' CV
    Range(Cells(startR, 100), Cells(endR, 100)).FillDown
    
    If ns <= 0 Then
        Cells(1, 2).Value = "ABG"
        Cells(6 + sftfit2, 2).FormulaR1C1 = "=AVERAGE(R" & startR & "C100:R" & endR & "C100)"
    Else
        Cells(6 + sftfit2, 2).FormulaR1C1 = "=(AVERAGE(R" & startR & "C100:R" & (startR + ns - 1) & "C100) + AVERAGE(R" & endR & "C100:R" & (endR - ns + 1) & "C100)) / 2"
    End If
    
    [A2:A7].Interior.Color = RGB(156, 204, 101)    '43
    [B2:B7].Interior.Color = RGB(197, 225, 165)    '35
End Sub

Sub PolynominalTougaardBG()
    Dim pnpara As String, C1 As Variant, C2 As Variant, tCd As Single, maxit As Integer
    
    If StrComp(mid$(Cells(3, 1).Value, 1, 6), "C (C'=", 1) = 0 And IsNumeric(mid$(Cells(3, 1).Value, 7, 2)) = True Then
        tCd = mid$(Cells(3, 1).Value, 7, 2)
        If tCd = 1 Then
            pnpara = "+1"
        ElseIf tCd = -1 Then
            pnpara = "-1"
        Else
            tCd = 1
            pnpara = "+1"
        End If
    Else
        tCd = 1
        pnpara = "+1"
    End If
    
    Cells(1, 1).Value = "Polynominal"
    Cells(1, 2).Value = "Tougaard"
    
    If StrComp(mid$(LCase(Cells(1, 3).Value), 1, 1), "a", 1) = 0 Then
        Cells(1, 3).Value = "ABG"
    Else
        Cells(1, 3).Value = "BG"
    End If
    
    Cells(2, 1).Value = "B"
    Cells(3, 1).Value = "C (C'=" & pnpara & ")"
    Cells(4, 1).Value = "D"

    maxit = Cells(3, 2).Value
    Cells(5, 1).Value = "Norm"
    Cells(6, 1).Value = "ratio T:P"
    Cells(7, 1).Value = "Offset"
    Cells(8, 1).Value = "1st poly"
    Cells(9, 1).Value = "2nd poly"
    Cells(10, 1).Value = "3rd poly"
    
    Cells(20, 101).Value = "Polynominal"
    Cells(20, 102).Value = "Tougaard"
    Cells(20, 103).Value = Cells(1, 3).Value
    
    For k = 2 To 10
        If Cells(8, 101).Value = 0 And k >= 7 Then
            Cells(k, 2).Font.Bold = "True"
            Cells(k, 2).Value = 0
        End If
        
        If Cells(k, 2).Font.Bold = "True" Then
        ElseIf k = 2 Then
            Cells(k, 2).Value = 2866    '2866 or 1840 or 736
            'If Cells(2, 2).Value > 3000 Or Cells(2, 2).Value < 200 Then Cells(2, 2).Value = 2866
        ElseIf k = 3 Then
            Cells(k, 2).Value = 1643    '1643 or 1000 or 400
            'If Cells(3, 2).Value > 2000 Or Cells(3, 2).Value < 1000 Then Cells(3, 2).Value = 1643
        ElseIf k = 4 Then
            Cells(k, 2).Value = 1       ' 1 default
            'If Cells(4, 2).Value > 1000 Or Cells(4, 2).Value < 0 Then Cells(4, 2).Value = 0
        ElseIf k = 5 Then
            Cells(k, 2).Value = 1  ' Norm
        ElseIf k = 6 Then
            Cells(k, 2).Value = 0.9  ' ratio for Toug to Poly BG
        ElseIf k = 7 Then
            Cells(k, 2).Value = Cells(2, 101).Value
        ElseIf k = 8 Then
            Cells(k, 2).Value = 0   ' 1st poly
        ElseIf k = 9 Then
            Cells(k, 2).Value = 0   ' 2nd poly
        ElseIf k = 10 Then
            Cells(k, 2).Value = 0   ' 3rd poly
        End If
    Next
    
    Cells(startR, 98).FormulaR1C1 = "= (2 * RC1 - (R" & startR & "C1 + R" & endR & "C1))/(R" & endR & "C1 - R" & startR & "C1)"
    Range(Cells(startR, 98), Cells(endR, 98)).FillDown
    
    C1 = Range(Cells(startR, 1), Cells(endR, 1))    'C
    C2 = Range(Cells(startR, 2), Cells(endR, 2))    'A
    
    Range(Cells(startR, 99), Cells(endR, 99)) = TougaardIteration(C1, C2, 0.00001, 100, Cells(2, 2).Value, Cells(3, 2).Value, tCd, Cells(4, 2).Value, Cells(20 + sftfit, 2).Value)
    'If IsEmpty(strErr) = False Then Exit Sub    ' due to switching abg mode
    Cells(2, 2).Value = a0

    Cells(startR, 3).FormulaR1C1 = "=R5C2 * (R6C2 * RC99 + ((1-R6C2) * (R7C2 + R8C2 * RC98 + R9C2 * RC98^2 + R10C2 * RC98^3)))"
    Range(Cells(startR, 3), Cells(endR, 3)).FillDown
    
    Cells(20 + sftfit, 98).Value = "norm x"
    Cells(20 + sftfit, 99).Value = "toug"
    
    If StrComp(mid$(LCase(Cells(11, 101).Value), 1, 1), "a", 1) = 0 Then ' least absolute value method
        Cells(11, 101).Value = "absolute"
        Cells(20 + sftfit, 100).Value = "least absolute"
        If Cells(2, 101).Value <= 0 Then
            Cells(startR, 100).FormulaR1C1 = "= Abs(RC2 - RC3)" ' CV     ' added abs to solve sonvergence if negative data
        Else
            Cells(startR, 100).FormulaR1C1 = "= Abs((RC2 - RC3)/(RC2))" ' CV     ' added abs to solve sonvergence if negative data
        End If
    Else
        Cells(11, 101).Value = "squares"
        Cells(20 + sftfit, 100).Value = "least squares"         ' least squares method
        If Cells(2, 101).Value <= 0 Then
            Cells(startR, 100).FormulaR1C1 = "=(RC2 - RC3)^2" ' CV this is the case for RC3 = 0
        Else
            Cells(startR, 100).FormulaR1C1 = "=(((RC2 - RC3)^2)/RC2)" ' CV
        End If
    End If
    
    'Cells(startR, 100).FormulaR1C1 = "=((RC2 - RC3)^2)/((RC2 + RC3)^2)" ' CV
    'Cells(startR, 100).FormulaR1C1 = "=((RC2 - RC3)^2)/(abs(RC3))" ' CV
    Range(Cells(startR, 100), Cells(endR, 100)).FillDown
    
    If ns <= 0 Then
        Cells(6 + sftfit2, 2).FormulaR1C1 = "=AVERAGE(R" & startR & "C100:R" & endR & "C100)"
    Else
        Cells(6 + sftfit2, 2).FormulaR1C1 = "=(AVERAGE(R" & startR & "C100:R" & (startR + ns - 1) & "C100) + AVERAGE(R" & endR & "C100:R" & (endR - ns + 1) & "C100)) / 2"
    End If
    'Cells(6 + sftfit2, 2).FormulaR1C1 = "=SUM(R" & startR & "C100:R" & endR & "C100)"
    
    SolverOk SetCell:=Cells(6 + sftfit2, 2), MaxMinVal:=2, ValueOf:="0", ByChange:=Range(Cells(5, 2), Cells(10, 2))
    
    For k = 5 To 13
        If Cells(k, 2).Font.Bold = "True" Then
            SolverAdd CellRef:=Cells(k, 2), Relation:=2, FormulaText:=Cells(k, 2)
        ElseIf k = 6 Then
            SolverAdd CellRef:=Cells(k, 2), Relation:=3, FormulaText:=0
            SolverAdd CellRef:=Cells(k, 2), Relation:=1, FormulaText:=1
        End If
    Next
    
    SolverSolve UserFinish:=True
    Call ScreenOff
    SolverFinish KeepFinal:=1
    Call ScreenOff

    [A2:A10].Interior.Color = RGB(156, 204, 101)    '43
    [B2:B10].Interior.Color = RGB(197, 225, 165)    '35
End Sub

Function ABG_Vars(ByVal r0 As Long) As Range
' v9.09: variable cells of an active-background (ABG) fit - the background
' parameters in columns B:C and the peak parameters from column E on, rows r0
' to 10. Column D is left out: it holds the row labels ("BE", "FWHM1", ...),
' and Solver rejects a variable range that contains text ("Error in model",
' result 13) without changing anything. Through 9.08 every ABG fit used the
' single range B:(4+j), which includes column D, so Solver never ran in ABG
' mode and neither the background nor the peaks were fitted.
    Set ABG_Vars = Union(Range(Cells(r0, 2), Cells(7 + sftfit2 - 2, 3)), Range(Cells(r0, 5), Cells(7 + sftfit2 - 2, 4 + j)))
End Function

Sub SolverSetup()
    If modePre = 1 Then      ' simple results with quick time
        SolverReset ' Error due to the Solver installation! Check the Solver function correctly installed.
        SolverOptions MaxTime:=60, Iterations:=100, Precision:=0.001, AssumeLinear _
            :=False, StepThru:=False, Estimates:=1, Derivatives:=1, SearchOption:=1, _
            IntTolerance:=5, Scaling:=True, Convergence:=0.001, AssumeNonNeg:=False
    ElseIf modePre = 2 Then     ' fair results with moderate time
        SolverReset ' Error due to the Solver installation! Check the Solver function correctly installed.
        SolverOptions MaxTime:=60, Iterations:=100, Precision:=0.0001, AssumeLinear _
            :=False, StepThru:=False, Estimates:=1, Derivatives:=1, SearchOption:=1, _
            IntTolerance:=5, Scaling:=True, Convergence:=0.0001, AssumeNonNeg:=False
    ElseIf modePre = 3 Then      ' Accurate results with quite long time
        SolverReset ' Error due to the Solver installation! Check the Solver function correctly installed.
        SolverOptions MaxTime:=100, Iterations:=32767, Precision:=0.0000000001, AssumeLinear _
            :=False, StepThru:=False, Estimates:=2, Derivatives:=2, SearchOption:=2, _
            IntTolerance:=5, Scaling:=True, Convergence:=0.0000000001, AssumeNonNeg:=False
    End If
End Sub

Sub SolverSetupEF()      ' Accurate results with quite long time
    SolverReset ' Error due to the Solver installation! Check the Solver function correctly installed.
    SolverOptions MaxTime:=100, Iterations:=32767, Precision:=0.0000000001, AssumeLinear _
        :=False, StepThru:=False, Estimates:=2, Derivatives:=2, SearchOption:=2, _
        IntTolerance:=5, Scaling:=True, Convergence:=0.0000000001, AssumeNonNeg:=False
End Sub

Function HideWindow(Reason As Integer)
' Solver's per-trial callback. Only FitCurve's own outer Resolve: loop still
' wires this via SolverSolve's ShowRef:="HideWindow" - every individual BG-
' fitting Sub's own SolverSolve call (Shirley*BG, Polynominal*BG, TougaardBG,
' ErfBG, TangentArcBG, VictoreenBG, XponetialBG, FitEF, FitSigmoid,
' FitDoubleSigmoid, FitSAXS, FitUDF, GetNormalize's lcmb/extr fits) used to
' wire it too, but passing ANY ShowRef argument makes Solver force a screen
' repaint before every trial's callback regardless of Application.ScreenUpdating
' (see FitCurve's own comment) - removed there to stop that, leaving only
' this one call still wired. Reason 1 = the "Show
' Trial Solution" dialog would appear (only when Solver's "Show Iteration
' Results"/StepThru option is on - SolverSetup sets StepThru:=False, so this
' shouldn't fire in practice, handled here only defensively). Reason 2-5 = a
' Solver limit (max time/iterations/subproblems/integer solutions) was hit
' WITHOUT full convergence - i.e. exactly the "fitting did not converge" case.
'
' A previous fix here returned True unconditionally for every Reason,
' reasoning that True suppresses Solver's own dialog. That was backwards: per
' Solver's ShowRef contract, True means "Continue" (as if the user clicked
' Continue) and False means "Stop" (as if the user clicked Stop) - it does not
' by itself control whether a dialog is shown. Returning True for Reason 2-5
' told Solver to keep going past its own time/iteration limits instead of
' stopping, so a badly-converging fit could run very long and could still end
' up hitting Solver's native "Show Trial Solution" dialog with Continue/Stop
' buttons - and neither button gives a good outcome here: Stop leaves the
' sheet mid-fit without running the rest of FitCurve/GetOutFit, and Continue
' just resumes the same non-convergent solve.
'
' Returning False for Reason 2-5 makes Solver stop right there, silently, and
' fall through to this same Sub's `SolverFinish KeepFinal:=1` call that
' follows every SolverSolve here - which already keeps whatever trial values
' were last found. That's exactly the outcome FitCurve's own outer iteration-
' limit handling (fileNum >= Cells(17,101).Value) expects: no dialog, no long
' hang, and the rest of FitCurve/GetOutFit still runs normally on the sheet
' with the best values found so far.
    Select Case Reason
    Case 1
        HideWindow = True   ' Continue past the (disabled) step-thru pause
    Case Else
        HideWindow = False  ' Stop silently on a limit; SolverFinish keeps the last trial
    End Select
End Function

Sub descriptSigfit()
    Range(Cells(1, 3), Cells(15 + sftfit2, 55)).ClearContents
    Range(Cells(20 + sftfit, 3), Cells((2 * numData + 22 + sftfit), 55)).ClearContents
    Range(Cells(1, 3), Cells(15 + sftfit2, 55)).Interior.ColorIndex = xlNone
    
    Cells(8 + sftfit2, 2).Value = Cells(16, 2).Value
    Cells(9 + sftfit2, 2).Value = Cells(17, 2).Value
    Cells(4, 5).Value = 1000     ' temp
    Cells(4, 5).Font.Bold = "True"
    Cells(2, 5).Value = Abs(Cells(16, 2).Value - Cells(17, 2).Value) / 2     ' BE
    Cells(6, 5).Value = 0.1     ' Gauss width
    Cells(8, 5).Value = 1       ' Norm GC
    
    Cells(2, 3).Value = Abs(Cells(startR, 2) - Cells(endR, 2)) / 2  '(dblMax - dblMin) / 2     ' int dos
    Cells(3, 3).Value = Abs(Cells(startR, 2) - Cells(endR, 2)) / (Cells(12 + sftfit2, 2) - Cells(11 + sftfit2, 2))   ' slope dos
    Cells(2, 2).Value = Cells(startR, 2).Value      ' dblMin      ' int bg
    Cells(3, 2).Value = Abs(Cells(startR, 2) - Cells(endR, 2)) / (Cells(12 + sftfit2, 2) - Cells(11 + sftfit2, 2)) / 500     ' slope bg
    
    Cells(1, 1).Value = "Sigmoid"
    If Cells(1, 2).Value = "Convoluted" Then
        Cells(1, 3).Value = "Fit"
        strBG2 = LCase(mid$(Cells(1, 2).Value, 1, 2))
        strBG3 = LCase(mid$(Cells(1, 3).Value, 1, 2))
    Else
        Cells(1, 2).Value = "Fit"
        Cells(1, 3).Value = vbNullString
        strBG2 = LCase(mid$(Cells(1, 2).Value, 1, 2))
        strBG3 = vbNullString
    End If
    
    Cells(2, 1).Value = "Int BG/DOS"
    Cells(3, 1).Value = "Slope BG/DOS"
    Cells(4, 1).Value = "Poly2 BG/DOS"
    Cells(5, 1).Value = "Poly3 BG/DOS"
    Cells(6, 1).Value = "Poly4 BG/DOS"
    Cells(7, 1).Value = "Poly5 BG/DOS"

    Cells(8, 1).Value = "Norm (FD)"
    
    Cells(5 + sftfit2, 1).Value = "Solve FD"
    Cells(6 + sftfit2, 1).Value = "Solve GC"
    Cells(7 + sftfit2, 1).Value = "EF range"
    Cells(8 + sftfit2, 1).Value = "BE min"
    Cells(9 + sftfit2, 1).Value = "BE max"
    
    Cells(20 + sftfit2, 1).Value = "Figure of merit"
    Cells(21 + sftfit2, 1).Value = "chi^2*"
    Cells(22 + sftfit2, 1).Value = "Abbe"
    Cells(23 + sftfit2, 1).Value = "R-factor (Fractional misfit)"
    Cells(24 + sftfit2, 1).Value = "R^2* (Adjusted R-squared)"

    Cells(20 + sftfit, 3).Value = "FitSig (FD)"
    Cells(20 + sftfit, 4).Value = "Least fits (FD)"
    Cells(20 + sftfit, 5).Value = "Residual % (FD)"
    Cells(20 + sftfit, 6).Value = "Residual (FD)"
    Cells(20 + sftfit, 7).Value = "Abbe diff (FD)"
    
    Cells(8, 101).Value = 0     ' 7.45: revised from "-1"
    Cells(16, 101).Value = 3    ' # of fit parameters
    Cells(20, 101).Value = Cells(1, 1).Value
    Cells(20, 102).Value = Cells(1, 2).Value
    Cells(20, 103).Value = Cells(1, 3).Value
    
    Cells(1, 4).Interior.Color = RGB(77, 150, 200)    '33
    Range(Cells(2, 4), Cells(8, 4)).Interior.Color = RGB(77, 208, 225)    '33
    Cells(1, 5).Interior.Color = RGB(77, 182, 172)
    Range(Cells(2, 5), Cells(8, 5)).Interior.Color = RGB(178, 235, 242)   '34
    Range(Cells(8, 1), Cells(8, 1)).Interior.Color = RGB(156, 204, 101)   '43
    Range(Cells(8, 2), Cells(8, 2)).Interior.Color = RGB(197, 225, 165)   '35
    Range(Cells(2, 3), Cells(8, 3)).Interior.Color = RGB(197, 200, 165)   '35

    Cells(5 + sftfit2, 1).Interior.Color = RGB(102, 187, 106) 'RGB(128, 203, 196) ' RGB(156, 204, 101)    '43
    Cells(5 + sftfit2, 2).Interior.Color = RGB(165, 214, 167) 'RGB(178, 223, 219) ' RGB(197, 225, 165)    '35
    
    Range(Cells(21 + sftfit2, 1), Cells(22 + sftfit2, 1)).Interior.Color = RGB(255, 0, 102)
    Range(Cells(21 + sftfit2, 2), Cells(22 + sftfit2, 2)).Interior.Color = RGB(255, 128, 179)
    
    If Not (Cells(11, 1).Comment Is Nothing) Then Cells(11, 1).Comment.Delete
    If Not (Cells(13, 1).Comment Is Nothing) Then Cells(13, 1).Comment.Delete
    If Not (Cells(14, 1).Comment Is Nothing) Then Cells(14, 1).Comment.Delete
End Sub

Sub FitEq_ReadX(ByRef xv As Variant, ByRef xc As Variant, ByVal nPk As Integer)
' v9.07 helper for FitEquations' per-point shape loops (SL, LN, DSL): one
' block read of the energy column instead of one cell read per point. One
' extra row is read so the result is always a 2-D array (even for numData=1);
' only rows 1..numData are used. Unqualified Cells = the active Fit sheet,
' exactly as in the loops it replaces.
    xv = Range(Cells(startR, 1), Cells(startR + numData, 1)).Value
    xc = Cells(2, (4 + nPk)).Value
End Sub

Sub FitEquations()
    Dim rng As Range, imax As Integer, npa As Integer, pts As Points, pt As Point
    Dim xvFE As Variant, xcFE As Variant, fAFE() As Variant   ' v9.07: block energies / peak centre / row formulas for the SL, LN, DSL loops
    Dim vgF As String, vgE As String, vgEta As String, vgX As String            ' v9.07: pieces of the Voigt (V) formula
    
    Set rng = Range(Cells(startR, 1), Cells(endR, 1))
    
    If Cells(15 + sftfit2, 2).Value = 1 Then    ' normalized factors for each grating by gold reference measurement
        Cells(15, 101).Value = 0.01
    ElseIf Cells(15 + sftfit2, 2).Value = 2 Then
        Cells(15, 101).Value = 0.0002
    ElseIf Cells(15 + sftfit2, 2).Value = 3 Then
        Cells(15, 101).Value = 0.0001
    Else
        Cells(15, 101).Value = 0.001    ' VersaProbe II AlKa mode normalized by 1000
    End If
    
    imax = 0    '# of iteration for asymmetric voigt fit
    npa = Cells(8 + sftfit2, 2).Value
    j = npa
    q = Cells(9, 101).Value
    Range(Cells(1, (5 + npa)), Cells(15 + sftfit2 + 4, 55)).Clear
    Range(Cells(20 + sftfit, 5), Cells((2 * numData + 22 + sftfit), 55)).ClearContents
    
    Range(Cells(1, 5), Cells(15 + sftfit2, (4 + npa))).Interior.Color = RGB(178, 235, 242) '34
    Range(Cells(15 + sftfit2 + 1, 5), Cells(15 + sftfit2 + 4, (4 + npa))).Interior.Color = RGB(207, 216, 220)
    Cells(16, 101).Value = 0
    
    If q < j Then
        If (j - q) Mod 2 = 0 And StrComp(Cells(15 + sftfit2, (4 + q - 1)).Value, "[", 1) = 0 Then
            For n = 1 To (j - q) Step 2
                Range(Cells(1, (4 + q + n)), Cells(9 + sftfit2, (4 + q + n + 1))).Value = Range(Cells(1, (4 + q - 1)), Cells(9 + sftfit2, (4 + q))).Value
                Range(Cells(14 + sftfit2, (4 + q + n)), Cells(15 + sftfit2, (4 + q + n + 1))).Value = Range(Cells(14 + sftfit2, (4 + q - 1)), Cells(15 + sftfit2, (4 + q))).Value
                If InStr(1, Cells(1, (4 + q - 1 + n - 1)).Value, "_", 1) > 0 Then
                    Cells(1, (4 + q + n)).Value = Cells(1, (4 + q - 1 + n - 1)).Value + "I"
                    Cells(1, (4 + q + n + 1)).Value = Cells(1, (4 + q + n - 1)).Value + "I"
                Else
                    Cells(1, (4 + q + n)).Value = Cells(1, (4 + q - 1 + n - 1)).Value + "_I"
                    Cells(1, (4 + q + n + 1)).Value = Cells(1, (4 + q + n - 1)).Value + "_I"
                End If
                Cells(2, (4 + q + n)).Value = Cells(2, (4 + q - 1)).Value + n * (Cells(8, 103).Value / Cells(8 + sftfit2, 2).Value)
                Cells(2, (4 + q + n + 1)).Value = Cells(2, (4 + q)).Value + n * (Cells(8, 103).Value / Cells(8 + sftfit2, 2).Value)
                If Cells(4, 4 + q - 1).Font.Bold = True Then
                    Cells(4, (4 + q + n)).Font.Bold = True
                End If
                
                If Cells(4, 4 + q).Font.Bold = True Then
                    Cells(4, (4 + q + n + 1)).Font.Bold = True
                End If
                
                If Cells(7, 4 + q - 1).Font.Bold = True Then
                    Cells(7, (4 + q + n)).Font.Bold = True
                End If
                
                If Cells(7, 4 + q).Font.Bold = True Then
                    Cells(7, (4 + q + n + 1)).Font.Bold = True
                End If
            Next
        Else
            For n = 1 To (j - q)
                Range(Cells(1, (4 + q + n)), Cells(9 + sftfit2, (4 + q + n))).Value = Range(Cells(1, (4 + q)), Cells(9 + sftfit2, (4 + q))).Value
                If InStr(1, Cells(1, (4 + q + n - 1)).Value, "_", 1) > 0 Then
                    Cells(1, (4 + q + n)).Value = Cells(1, (4 + q + n - 1)).Value + "i"
                Else
                    Cells(1, (4 + q + n)).Value = Cells(1, (4 + q + n - 1)).Value + "_i"
                End If
                Cells(2, (4 + q + n)).Value = Cells(2, (4 + q)).Value + n * (Cells(8, 103).Value / Cells(8 + sftfit2, 2).Value)
                If Cells(4, 4 + q).Font.Bold = True Then
                    Cells(4, (4 + q + n)).Font.Bold = True
                End If
                If Cells(7, 4 + q).Font.Bold = True Then
                    Cells(7, (4 + q + n)).Font.Bold = True
                End If
            Next
        End If
        Cells(9, 101).Value = j
    ElseIf q > j Then
        Cells(9, 101).Value = j
    End If

    For n = 1 To j
        If IsEmpty(Cells(7, (4 + n))) = True Then Cells(7, (4 + n)) = 0
        If IsNumeric(Cells(7, (4 + n))) = False Then
            If Cells(11, (4 + n)).Value = "TGL" Or Cells(11, (4 + n)).Value = "GL" Then
                Cells(7, (4 + n)) = 0.5
            ElseIf Cells(11, (4 + n)).Value = "L" Or mid$(Cells(11, (4 + n)).Value, 1, 2) = "DS" Or Cells(11, (4 + n)).Value = "SL" Or Cells(11, (4 + n)).Value = "F" Or Cells(11, (4 + n)).Value = "V" Then
                Cells(7, (4 + n)) = 1
            Else
                Cells(7, (4 + n)) = 0
            End If
        Else
            If Cells(11, (4 + n)).Value = "G" Or Cells(11, (4 + n)).Value = "TG" Or Cells(11, (4 + n)).Value = "EG" Or Cells(11, (4 + n)).Value = "LN" Then
                Cells(7, (4 + n)) = 0
            ElseIf Cells(11, (4 + n)).Value = "L" Or mid$(Cells(11, (4 + n)).Value, 1, 2) = "DS" Or Cells(11, (4 + n)).Value = "SL" Or Cells(11, (4 + n)).Value = "F" Or Cells(11, (4 + n)).Value = "V" Then
                Cells(7, (4 + n)) = 1
            ElseIf Cells(7, (4 + n)) < 0 Or Cells(7, (4 + n)) > 1 Then
                Cells(7, (4 + n)) = 0
            End If
        End If
        
        If Cells(7, (4 + n)) = 0 Then
           If Cells(11, (4 + n)).Value = "TG" Then 'SkewedGaussianModel
                If Not 0 < Cells(8, (4 + n)).Value < 3 Or IsNumeric(Cells(8, (4 + n)).Value) = False Then Cells(8, (4 + n)).Value = 1
                Cells(startR, (4 + n)).FormulaR1C1 = "=(R6C/(sqrt(2*3.14)*R4C/2.35))*(EXP(-(1/2)*((RC[" & (-3 - n) & "]-R2C)/(R4C/2.35))^2))*(1+erf(R8C*(RC[" & (-3 - n) & "]-R2C)/(R4C*sqrt(2)/2.35)))"
                Range(Cells(startR, (4 + n)), Cells(endR, (4 + n))).FillDown
                Cells(16, 101).Value = Cells(16, 101).Value + 4
            ElseIf Cells(11, (4 + n)).Value = "EG" Then 'ExponentialGaussianModel
                If Not 0 < Cells(8, (4 + n)).Value < 3 Or IsNumeric(Cells(8, (4 + n)).Value) = False Then Cells(8, (4 + n)).Value = 1
                Cells(startR, (4 + n)).FormulaR1C1 = "=(R6C * R8C/2) * EXP(R8C * (R2C - RC[" & (-3 - n) & "] + (R8C*(R4C/2.35)^2)/2))* erfc((R2C - RC[" & (-3 - n) & "] + R8C*(R4C/2.35)^2)/(sqrt(2)*R4C/2.35))"
                Range(Cells(startR, (4 + n)), Cells(endR, (4 + n))).FillDown
                Cells(16, 101).Value = Cells(16, 101).Value + 4
            ElseIf Cells(11, (4 + n)).Value = "LN" Then 'LognormalModel (modified)
                If Not 0 < Cells(8, (4 + n)).Value < 3 Or IsNumeric(Cells(8, (4 + n)).Value) = False Then Cells(8, (4 + n)).Value = 1
                ' v9.07: block read + one Range formula write (see SL below)
                Call FitEq_ReadX(xvFE, xcFE, n)
                ReDim fAFE(1 To numData, 1 To 1)
                For k = 1 To numData
                    If xvFE(k, 1) <= xcFE Then
                        'Cells(startR - 1 + k, (4 + n)).FormulaR1C1 = "=(R6C/(RC[" & (-3 - n) & "]*R4C*sqrt(2*3.14))) * EXP(-(Log(0.01)^2)/(2*R4C^2))"
                        fAFE(k, 1) = "=(R6C/(R4C*sqrt(2*3.14))) * EXP(-(Log(0.01)^2)/(2*R4C^2))"
                    Else
                        'Cells(startR - 1 + k, (4 + n)).FormulaR1C1 = "=(R6C/(RC[" & (-3 - n) & "]*R4C*sqrt(2*3.14))) * EXP(-(Log(RC[" & (-3 - n) & "]-R2C)^2)/(2*R4C^2))"
                        fAFE(k, 1) = "=(R6C/(R4C*sqrt(2*3.14))) * EXP(-(Log(RC[" & (-3 - n) & "]-R2C)^2)/(2*R4C^2))"
                    End If
                Next
                Range(Cells(startR, (4 + n)), Cells(startR - 1 + numData, (4 + n))).FormulaR1C1 = fAFE
                'Range(Cells(startR, (4 + n)), Cells(endR, (4 + n))).FillDown
                Cells(16, 101).Value = Cells(16, 101).Value + 4
            Else 'GaussianModel
                Cells(startR, (4 + n)).FormulaR1C1 = "=(R6C/(sqrt(2*3.14)*R4C/2.35)) * EXP(-(1/2)*((RC[" & (-3 - n) & "]-R2C)/(R4C/2.35))^2)"
                Range(Cells(startR, (4 + n)), Cells(endR, (4 + n))).FillDown
                Cells(11, (4 + n)).Value = "G"
                Cells(16, 101).Value = Cells(16, 101).Value + 3
            End If
        ElseIf Cells(7, (4 + n)) = 1 Then
            If Cells(11, (4 + n)).Value = "SL" Then 'SplitLorentzianModel
                Cells(5, (4 + n)).Value = Cells(4, (4 + n)).Value
                ' v9.07: one block read of the energies + one Range formula write
                ' instead of a cell read and a cell write per point (same formula
                ' text per row, same rows startR .. startR+numData-1 as before).
                Call FitEq_ReadX(xvFE, xcFE, n)
                ReDim fAFE(1 To numData, 1 To 1)
                For k = 1 To numData
                    If xvFE(k, 1) <= xcFE Then
                        fAFE(k, 1) = "= (2*R6C/(R4C+R5C)) * (R4C/2)^2/((RC[" & (-3 - n) & "]-R2C)^2 + (R4C/2)^2)"
                    Else
                        fAFE(k, 1) = "= (2*R6C/(R4C+R5C)) * (R5C/2)^2/((RC[" & (-3 - n) & "]-R2C)^2 + (R5C/2)^2)"
                    End If
                Next
                Range(Cells(startR, (4 + n)), Cells(startR - 1 + numData, (4 + n))).FormulaR1C1 = fAFE
                
                Cells(16, 101).Value = Cells(16, 101).Value + 4
            ElseIf Cells(11, (4 + n)).Value = "F" Then  'BreitWignerModel
                Cells(startR, (4 + n)).FormulaR1C1 = "= R6C * ((R8C*R4C/2 + RC[" & (-3 - n) & "]-R2C)^2)/((RC[" & (-3 - n) & "]-R2C)^2 + (R4C/2)^2)"
                Range(Cells(startR, (4 + n)), Cells(endR, (4 + n))).FillDown
                Cells(16, 101).Value = Cells(16, 101).Value + 4
            ElseIf Cells(11, (4 + n)).Value = "DSL" Then    'DoniachModel with Lorenzian (modified)
                If Not 0 < Cells(8, (4 + n)).Value < 3 Or IsNumeric(Cells(8, (4 + n)).Value) = False Then Cells(8, (4 + n)).Value = 1
                ' v9.07: block read + one Range formula write (see SL above)
                Call FitEq_ReadX(xvFE, xcFE, n)
                ReDim fAFE(1 To numData, 1 To 1)
                For k = 1 To numData
                    If xvFE(k, 1) <= xcFE Then
                        fAFE(k, 1) = "= (R6C * R4C/(3.14*2))/((RC[" & (-3 - n) & "]-R2C)^2 + (R4C/2)^2)"
                    Else            ' R8C used as an asymmetric parameter, R9C is second normalizing factor to connect to the other half.
                        fAFE(k, 1) = "= (R6C * R4C/(3.14*2)) * Exp(Gammaln(1 - R8C)) * Cos((3.14 * R8C/2)+(1-R8C) * atan((RC[" & (-3 - n) & "]-R2C)/R4C)) / (((RC[" & (-3 - n) & "]-R2C)^2 + (R4C/2)^2)^((1-R8C)/2))"
                    End If
                Next
                Range(Cells(startR, (4 + n)), Cells(startR - 1 + numData, (4 + n))).FormulaR1C1 = fAFE
                Cells(16, 101).Value = Cells(16, 101).Value + 4
            ElseIf Cells(11, (4 + n)).Value = "V" Then  'VoigtModel (v9.07)
                ' Thompson-Cox-Hastings pseudo-Voigt (J. Appl. Cryst. 20, 79 (1987)):
                ' FWHM1 (R4C) = Gaussian FWHM, FWHM2 (R5C) = Lorentzian FWHM,
                ' amplitude (R6C) = peak area, as for the GL model. The total FWHM f
                ' and the Lorentzian fraction eta follow from the two widths, so the
                ' shape parameter (row 7) is not used (fixed to 1 by FitCurve).
                ' Exact constants (PI(), LN(2)) are used for this new model only.
                If IsNumeric(Cells(5, (4 + n)).Value) = False Or IsEmpty(Cells(5, (4 + n)).Value) Then
                    Cells(5, (4 + n)).Value = Cells(4, (4 + n)).Value / 2
                ElseIf Cells(5, (4 + n)).Value <= 0 Then
                    Cells(5, (4 + n)).Value = Cells(4, (4 + n)).Value / 2
                End If
                vgF = "(R4C^5 + 2.69269*R4C^4*R5C + 2.42843*R4C^3*R5C^2 + 4.47163*R4C^2*R5C^3 + 0.07842*R4C*R5C^4 + R5C^5)^0.2"  ' total FWHM f
                vgE = "(R5C/" & vgF & ")"                                                                        ' fL / f
                vgEta = "(1.36603*" & vgE & " - 0.47719*" & vgE & "^2 + 0.11116*" & vgE & "^3)"                   ' Lorentzian fraction
                vgX = "(RC[" & (-3 - n) & "]-R2C)"                                                             ' x - BE
                Cells(startR, (4 + n)).FormulaR1C1 = "=R6C * (" & vgEta & " * (" & vgF & "/(2*PI())) / (" & vgX & "^2 + (" & vgF & "/2)^2)" & _
                    " + (1 - " & vgEta & ") * (2*SQRT(LN(2)/PI())/" & vgF & ") * EXP(-4*LN(2)*(" & vgX & "/" & vgF & ")^2))"
                Range(Cells(startR, (4 + n)), Cells(endR, (4 + n))).FillDown
                Cells(16, 101).Value = Cells(16, 101).Value + 4
            Else 'LorentzianModel
                Cells(startR, (4 + n)).FormulaR1C1 = "= (R6C * R4C/(3.14*2))/((RC[" & (-3 - n) & "]-R2C)^2 + (R4C/2)^2)"
                Range(Cells(startR, (4 + n)), Cells(endR, (4 + n))).FillDown
                Cells(16, 101).Value = Cells(16, 101).Value + 3
            End If
        ElseIf 0 < Cells(7, (4 + n)).Value < 1 Then    ' GL sum form: SGL
            If Cells(11, (4 + n)).Value = "TGL" Then    'SkewedPseudoVoigtModel
                If Not 0 < Cells(7, (4 + n)).Value < 1 Or IsNumeric(Cells(7, (4 + n)).Value) = False Then Cells(7, (4 + n)).Value = 0.2
                If Not 0 < Cells(8, (4 + n)).Value < 3 Or IsNumeric(Cells(8, (4 + n)).Value) = False Then Cells(8, (4 + n)).Value = 1
                Cells(startR, (4 + n)).FormulaR1C1 = "=R6C * (((R7C*R4C/(3.14*2))/((RC[" & (-3 - n) & "]-R2C)^2 + (R4C/2)^2)) + ((1- R7C)/(sqrt(2*3.14)*R4C/2.35))*EXP(-(1/2)*((RC[" & (-3 - n) & "]-R2C)/(R4C/2.35))^2))*(1+erf(R8C*(RC[" & (-3 - n) & "]-R2C)/(R4C*sqrt(2)/2.35)))"
                Range(Cells(startR, (4 + n)), Cells(endR, (4 + n))).FillDown
                Cells(16, 101).Value = Cells(16, 101).Value + 5
            ElseIf Cells(11, (4 + n)).Value = "GL" Then 'PseudoVoigtModel
                If Not 0 < Cells(7, (4 + n)).Value < 1 Or IsNumeric(Cells(7, (4 + n)).Value) = False Then Cells(7, (4 + n)).Value = 0.2
                Cells(startR, (4 + n)).FormulaR1C1 = "=R6C * (((R7C*R4C/(3.14*2))/((RC[" & (-3 - n) & "]-R2C)^2 + (R4C/2)^2)) + ((1- R7C)/(sqrt(2*3.14)*R4C/2.35))*EXP(-(1/2)*((RC[" & (-3 - n) & "]-R2C)/(R4C/2.35))^2))"
                Range(Cells(startR, (4 + n)), Cells(endR, (4 + n))).FillDown
                Cells(16, 101).Value = Cells(16, 101).Value + 4
            Else 'GaussianModel
                Cells(startR, (4 + n)).FormulaR1C1 = "=(R6C/(sqrt(2*3.14)*R4C/2.35)) * EXP(-(1/2)*((RC[" & (-3 - n) & "]-R2C)/(R4C/2.35))^2)"
                Range(Cells(startR, (4 + n)), Cells(endR, (4 + n))).FillDown
                Cells(11, (4 + n)).Value = "G"
                Cells(16, 101).Value = Cells(16, 101).Value + 3
            End If
        End If
        
        Cells(10 + sftfit2, (4 + n)).FormulaR1C1 = "=R6C"
        Cells(11 + sftfit2, (4 + n)).FormulaR1C1 = "=R15C / R14C"
        Cells(12 + sftfit2, (4 + n)).FormulaR1C1 = "=R15C / R24C"
        Cells(20 + sftfit, (4 + n)).FormulaR1C1 = "=R1C" ' Peak name
        Cells(3, (4 + n)).FormulaR1C1 = "=(R12C101 - R13C101 - R14C101 - R2C)" ' KE " & (pe - wf - char) & "
        Cells((numData + 23 + sftfit), (4 + n)).FormulaR1C1 = "=R[" & (-numData - 2) & "]C + R[" & (-numData - 2) & "]C[" & -n - 1 & "]"      ' Peak + BG
        Range(Cells((numData + 23 + sftfit), (4 + n)), Cells((2 * numData + 22 + sftfit), (4 + n))).FillDown
        Cells((numData + 22 + sftfit), (4 + n)).FormulaR1C1 = "=R1C" ' Peak name"
        Cells(8 + sftfit2, (4 + n)).FormulaR1C1 = "=R6C/(R4C*sqrt(2*3.14)/2.35) + " & dblMin
    Next

    Cells(20 + sftfit, (5 + j)).Value = "SUM fits"
    Cells(20 + sftfit, (6 + j)).Value = "Least fits"
    Cells(startR, (5 + j)).FormulaR1C1 = "=SUM(RC[" & -j & "]:RC[-1])"      ' sum of peaks
    Cells((numData + 23 + sftfit), (5 + j)).FormulaR1C1 = "=R[" & (-numData - 2) & "]C + R[" & (-numData - 2) & "]C[" & -j - 2 & "]"    ' Sum of Peaks + BG
    Range(Cells((numData + 23 + sftfit), (4 + n)), Cells((2 * numData + 22 + sftfit), (4 + n))).FillDown
    Cells((numData + 22 + sftfit), (4 + n)).Value = "peaks+BG"
    If Cells(2, 101).Value <= 0 Then
        Cells(startR, (6 + j)).FormulaR1C1 = "=((RC2 - R[" & (2 + numData) & "]C[-1])^2)"
    Else
        Cells(startR, (6 + j)).FormulaR1C1 = "=((RC2 - R[" & (2 + numData) & "]C[-1])^2)/RC2"
    End If
    Cells(20 + sftfit, (7 + j)).Value = "Residual (%)"
    Cells(startR, (7 + j)).FormulaR1C1 = "=100*(RC2 - R[" & (2 + numData) & "]C[-2])/abs(RC2)"    ' residual percentage
    Cells(20 + sftfit, (8 + j)).Value = "Residual"
    Cells(startR, (8 + j)).FormulaR1C1 = "=(RC2 - R[" & (2 + numData) & "]C[-3])"    ' residual
    Range(Cells(startR, (5 + j)), Cells(endR, (8 + j))).FillDown
    Cells(9 + sftfit2, 2).FormulaR1C1 = "=SUM(R" & (21 + sftfit) & "C" & (6 + j) & ":R" & (20 + sftfit + numData) & "C" & (6 + j) & ")"
    Cells(21 + sftfit2, 2).FormulaR1C1 = "=R" & (9 + sftfit2) & "C / (" & (endR - startR + 1) & " - R16C101)"
    
    ActiveSheet.ChartObjects(1).Activate
    ActiveChart.SeriesCollection.NewSeries
    With ActiveChart.SeriesCollection(3)
        .ChartType = xlXYScatterLinesNoMarkers
        .Name = "='" & ActiveSheet.Name & "'!R" & (20 + sftfit + numData + 2) & "C" & (5 + j) & ""
        .XValues = rng
        .Values = rng.Offset((numData + 2), (4 + j))
        .Border.ColorIndex = 41
        .Format.Line.Weight = 3
    End With
    
    For n = 1 To j
        ActiveChart.SeriesCollection.NewSeries
        With ActiveChart.SeriesCollection(3 + n)
            .ChartType = xlXYScatterLinesNoMarkers
            .Name = "='" & ActiveSheet.Name & "'!R" & (20 + sftfit) & "C" & (4 + n) & ""
            .XValues = rng
            .Values = rng.Offset((numData + 2), (3 + n))
            .Format.Line.Weight = 1
        End With
    Next
    
    ActiveChart.SeriesCollection.NewSeries
    With ActiveChart.SeriesCollection(4 + j)
        .ChartType = xlXYScatter
        .Name = "Peaks"
        .XValues = Range(Cells(2, 5), Cells(2, 5).Offset(0, (j - 1)))
        .Values = Range(Cells(8 + sftfit2, 5), Cells(8 + sftfit2, 5).Offset(0, (j - 1)))
        .MarkerStyle = 2
        .MarkerSize = 10
        .Format.Fill.ForeColor.RGB = RGB(255, 0, 0)
        .HasDataLabels = True
        n = 0
        Set pts = .Points
        For Each pt In pts
            n = n + 1
            With pt.DataLabel
                .Text = Range(Cells(1, 5), Cells(1, 5).Offset(0, (j - 1))).Cells(n).Value
                .Position = xlLabelPositionAbove
                .Font.Size = 12
            End With
        Next
    End With
    
    For n = 1 To j
        Cells(1, (4 + n)).Interior.Color = ActiveChart.SeriesCollection(n + 3).Border.Color
        Cells(1, (4 + n)).Font.ColorIndex = 2
    Next
    
    If ActiveSheet.ChartObjects.Count = 1 Then Call RestoreAppState: Exit Sub
    
    ActiveSheet.ChartObjects(2).Activate
    k = ActiveChart.SeriesCollection.Count
    For n = k To 2 Step -1
        ActiveChart.SeriesCollection(n).Delete
    Next
    
    ActiveChart.SeriesCollection.NewSeries
    With ActiveChart.SeriesCollection(2)
        .ChartType = xlXYScatterLinesNoMarkers
        .Name = "='" & ActiveSheet.Name & "'!R" & (20 + sftfit) & "C" & (5 + j) & ""
        .XValues = rng
        .Values = rng.Offset(0, (4 + j))
        .AxisGroup = xlPrimary
        .Border.ColorIndex = 33
        .Format.Line.Weight = 2
    End With
    
    For n = 1 To j
        ActiveChart.SeriesCollection.NewSeries
        With ActiveChart.SeriesCollection(2 + n)
            .ChartType = xlXYScatterLinesNoMarkers
            .Name = "='" & ActiveSheet.Name & "'!R" & (20 + sftfit) & "C" & (4 + n) & ""
            .XValues = rng
            .Values = rng.Offset(0, (3 + n))
            .AxisGroup = xlPrimary
            .Format.Line.Weight = 1
            .Border.LineStyle = xlDashDot
            .HasDataLabels = False
        End With
    Next
    
    ActiveChart.SeriesCollection.NewSeries
    With ActiveChart.SeriesCollection(3 + j)
        .ChartType = xlXYScatter
        .Name = "Peaks"
        .XValues = Range(Cells(2, 5), Cells(2, 5).Offset(0, (j - 1)))
        .Values = Range(Cells(6, 5), Cells(6, 5).Offset(0, (j - 1)))
        .AxisGroup = xlPrimary
        .MarkerStyle = 2
        .MarkerSize = 10
        .MarkerForegroundColor = RGB(255, 0, 0)
        .Format.Fill.ForeColor.RGB = RGB(255, 255, 255)
        .HasDataLabels = True
        n = 0
        Set pts = .Points
        For Each pt In pts
            n = n + 1
            With pt.DataLabel
                .Text = Range(Cells(1, 5), Cells(1, 5).Offset(0, (j - 1))).Cells(n).Value
                .Position = xlLabelPositionAbove
                .Font.Size = 12
            End With
        Next
    End With
    
    For n = 1 To j
        ActiveChart.SeriesCollection(n + 2).Border.Color = Cells(1, (4 + n)).Interior.Color
    Next
    
'   ----- *Residual display* -----------
    ActiveChart.SeriesCollection.NewSeries
    With ActiveChart
        With .SeriesCollection(4 + j)
            .ChartType = xlXYScatterLinesNoMarkers
            .Name = "='" & ActiveSheet.Name & "'!R" & (20 + sftfit) & "C" & (6 + n) & ""
            .XValues = rng
            .Values = rng.Offset(, (6 + j))
            .AxisGroup = xlSecondary
            .Border.ColorIndex = 44
            .Format.Line.Weight = 2
            .HasDataLabels = False
        End With
    End With
    
    ActiveChart.HasAxis(xlCategory, xlSecondary) = True
    With ActiveChart.Axes(xlCategory, xlSecondary)
        If StrComp(mid$(Cells(20 + sftfit, 1).Value, 1, 2), "BE", 1) = 0 Then
            .MinimumScale = endEb
            .MaximumScale = startEb
            .ReversePlotOrder = True
            .Crosses = xlMinimum
        Else
            .MinimumScale = startEb
            .MaximumScale = endEb
            .ReversePlotOrder = False
            .Crosses = xlMaximum
        End If
    End With

    ActiveChart.HasAxis(xlCategory, xlSecondary) = False

    With ActiveChart.Axes(xlValue, xlSecondary)
        .HasTitle = True
        .AxisTitle.Text = "Residual"
        .AxisTitle.Font.Size = 12
        .AxisTitle.Font.Bold = False
        .MajorGridlines.Border.LineStyle = xlDot
    End With
    
    k = ActiveChart.SeriesCollection.Count
    For n = k To 5 + j Step -1
        ActiveChart.SeriesCollection(n).Delete
    Next
    
    ActiveSheet.ChartObjects(1).Activate
End Sub

Sub numMajorUnitsCheck(ByRef startEk As Single, endEk As Single)
    If Abs(startEk - endEk) >= 500 And Abs(startEk - endEk) < 1500 Then
        numMajorUnit = 100
    ElseIf Abs(startEk - endEk) > 100 And Abs(startEk - endEk) < 500 Then
        numMajorUnit = 50 * windowSize
    ElseIf Abs(startEk - endEk) <= 100 And Abs(startEk - endEk) > 50 Then
        numMajorUnit = 4 * windowSize
    ElseIf Abs(startEk - endEk) <= 50 And Abs(startEk - endEk) > 20 Then
        numMajorUnit = 2 * windowSize
    ElseIf Abs(startEk - endEk) <= 20 And Abs(startEk - endEk) > 1 Then
        numMajorUnit = 1 * windowSize
    Else
        numMajorUnit = 0
    End If
    
    'If numData >= 1500 Then numMajorUnit = 0
End Sub

Sub scalecheck()
    Dim dataIntGraph As Range, dataDeGraph As Range, jc As Integer
    ' dataKeGraph is energy column
    If testMacro = "escapefit" Then Call RestoreAppState: Exit Sub
    Set dataDeGraph = dataKeGraph.Offset(, 1)
    
    If StrComp(mid$(ActiveSheet.Name, 1, 4), "Fit_", 1) = 0 Then
        Set dataIntGraph = dataKeGraph.Offset(, 1)
    Else
        Set dataIntGraph = dataKeGraph.Offset(, 2)
    End If
    
    With Application
        If strl(3) = "De" Then
            jc = 1
        Else
            jc = 0
        End If
        
        startEb = Cells(20 + (numData), 2).Offset(0, jc * -1)
        endEb = Cells(20 + (numData), 2).Offset(numData - 1, jc * -1)

        Call numMajorUnitsCheck(startEb, endEb)
        
        If strl(3) = "Pp" Then numMajorUnit = 5 ' for RGA Qmass
    
        If strl(1) = "Pe" Or strl(3) = "De" Or strl(1) = "Po" Then
            If numMajorUnit = 0 Then
                
            ElseIf startEb < 0 Then
                startEb = .Ceiling(startEb, (-1 * numMajorUnit))
            Else
                startEb = .Floor(startEb, numMajorUnit)
            End If
        ElseIf startEb > 0 And numMajorUnit <> 0 Then
            startEb = .Ceiling(startEb, numMajorUnit)
        ElseIf numMajorUnit <> 0 Then
            startEb = .Floor(startEb, (-1 * numMajorUnit))
        End If

        If strl(1) = "Pe" Or strl(3) = "De" Or strl(1) = "Po" Then
            If numMajorUnit = 0 Then
            
            ElseIf endEb < 0 Then
                endEb = .Floor(endEb, (-1 * numMajorUnit))
            Else
                endEb = .Ceiling(endEb, numMajorUnit)
            End If
        ElseIf endEb > 0 And numMajorUnit <> 0 Then
            endEb = .Floor(endEb, numMajorUnit)
        ElseIf numMajorUnit <> 0 Then
            endEb = .Ceiling(endEb, (-1 * numMajorUnit))
        End If
        
        dblMax = .Max(dataIntGraph)
        dblMin = .Min(dataIntGraph)
        
        If strl(3) = "De" Then
            ' dataDeGraph second column
            dblMax = .Max(dataDeGraph)
            dblMin = .Min(dataDeGraph)
            chkMax = .Max(dataIntGraph)
            chkMin = .Min(dataIntGraph)
        End If
    End With
End Sub

Sub Initial()
    numRun = numRun + 1
    strLabel = ""
    strAna = ""
    strCasa = ""
    strAES = ""
    strErr = ""
    strErrX = ""
    strBG0 = ""
    strBG1 = ""
    strBG2 = ""
    strBG3 = ""
    pe = 0
    wf = 4
    char = 0
    off = 0
    multi = 1
    startR = 0
    endR = 0
    g = 0
    cae = 0
    cmp = -1
    numXPSFactors = 0
    numAESFactors = 0

    ReDim Preserve highpe(0)
    ReDim strl(3)
    'Debug.Print numRun
    'If numRun = 1 And backSlash = "/" Then Call requestFileAccess

    On Error Resume Next
    If ActiveWorkbook.Charts.Count > 0 Then
        Application.DisplayAlerts = False
        ActiveWorkbook.Charts.Delete
        Application.DisplayAlerts = True
    End If
    
    If Err.Number > 0 Then
        If Err.Number = 91 Then Call debugAll       ' if no workbook is open, go to debugAll process!
        End
    End If

    If Val(Application.Version) < 15 Then   ' if excel version < 2013, make single instance from multiple ones.
        If backSlash <> "/" Then
            Debug.Print InstanceCount, "# of instance"  ' it is required to skip bug in Excel2007 (20190321)
            If (InStr(ActiveWorkbook.Name, ".txt") > 0 Or InStr(ActiveWorkbook.Name, ".csv") > 0) And InstanceCount > 1 Then
                Call ExcelRenew ' regenerate xlsx file from text opened with different insstance
            ElseIf StrComp(ActiveSheet.Name, "renew", 1) = 0 Then
                testMacro = "debug_renew"
                ElemX = ElemD
                ActiveSheet.Name = ActiveWorkbook.Name
            End If
        End If
    End If

    If backSlash <> "/" Then
'    Debug.Print Val(Application.Version), Application.OperatingSystem
        If Application.International(xlDecimalSeparator) = "," Then
            Application.DecimalSeparator = "."
            Application.ThousandsSeparator = ","
            Application.UseSystemSeparators = False
        ElseIf StrComp(mid$(1 / 2, 2, 1), ",", 1) = 0 Then
            MsgBox ("Number format should be changed in control panel." & vbCrLf & vbCrLf & _
            "Decimal Separator > ." & vbCrLf & "Thousands Separator > ," & vbCrLf & vbCrLf & _
            "Command prompt > control intl.cpl" & vbCrLf & "Formats - Additional settings - Numbers" _
            & vbCrLf & "123,456,789.00")
            End
        End If
    End If
    
    With Application.AddIns
    For n = 1 To .Count
        If LCase(.Item(n).Name) = "solver.xlam" Then
            If Len(.Item(n).FullName) > 10 Then
                If AddIns("Solver Add-In").Installed = True Then
                    Exit For
                Else
                    MsgBox "No solver installed in Excel Add-in!" & vbCrLf & " Go to Excel Options - Add-Ins - Go Manage - Solver to be checked."
                    End
                End If
            End If
        ElseIf n = .Count And LCase(.Item(n).Name) <> "solver.xlam" Then
            MsgBox "No solver found in Excel Add-in!" & vbCrLf & " Go to Excel Options - Add-Ins - Go Manage - Solver.xlam to be browsed."
            End
        End If
    Next n
    End With
End Sub

Function InstanceCount() As Integer
    Dim objList As Object, objType As Object, strObj$
    
    strObj = "Excel.exe"
    Set objType = GetObject("winmgmts:").ExecQuery("select * from win32_process where name='" & strObj & "'")
    InstanceCount = objType.Count
' http://www.mrexcel.com/forum/excel-questions/400446-visual-basic-applications-check-if-excel-already-open.html
End Function

Sub ExcelRenew()
    Dim xlApp As Object, nxlApp As Object, wb As String, Fname As String

    Application.DisplayAlerts = False
    On Error Resume Next
    
    Set xlApp = GetObject(ActiveWorkbook.FullName).Application
    wb = mid$(xlApp.ActiveWorkbook.Name, 1, Len(xlApp.ActiveWorkbook.Name) - 4) + ".xlsx"
    Fname = xlApp.ActiveWorkbook.Path + backSlash + wb
    xlApp.ActiveSheet.Name = "renew"
    xlApp.ActiveWorkbook.SaveAs Filename:=Fname, FileFormat:=xlOpenXMLWorkbook
    Call ScreenOff
    xlApp.ActiveWorkbook.Close SaveChanges:=False
    xlApp.Quit
    xlApp.Visible = False
    
    Set nxlApp = GetObject(, "excel.application")
    
    If nxlApp Is Nothing Or xlApp Is nxlApp Then
        Set xlApp = Nothing
        Set nxlApp = Nothing
        Application.DisplayAlerts = True
        End
    End If
    
    With nxlApp
        .Applocation.Visible = True
        .UserControl = True
        .Workbooks.Open Fname
        Call ScreenOff
        .Run ("PERSONAL.XLSB!CLAM2")
    End With

    With nxlApp
        .Application.DisplayAlerts = True
        .Application.EnableEvents = True
        .Application.ScreenUpdating = True
    End With
    
    Set xlApp = Nothing
    Set nxlApp = Nothing
    
    End
' http://www.access-programmers.co.uk/forums/showthread.php?t=253555
End Sub

Sub GetNormalize()
    Dim C1 As Variant, C2 As Variant, C3 As Variant
    Dim SourceRangeColor1 As Single, SourceRangeColor2 As Single, SourceRangeColor3 As Single, rng As Range, strTest As String, imax As Integer, jc As Integer
    Dim strNorm As String, numCharts As Integer, myChartOBJ As ChartObject, formulaStr As String
    Dim iniRow1 As Single, iniRow2 As Single, endRow1 As Single, endRow2 As Single, pstart As Integer, pend As Integer
    Dim x0 As Single, x1 As Single, y0 As Single, y1 As Single, Pre_slope As Single, Pre_offset As Single, Post_slope As Single, Post_offset As Single
    
    strNorm = LCase(Cells(1, 1).Value)
    
    If mid$(LCase(strNorm), 1, 4) = "norm" Then
        strSheetAnaName = "Norm_" + strSheetDataName
    ElseIf mid$(LCase(strNorm), 1, 4) = "edge" Then
        strSheetAnaName = "Edge_" + strSheetDataName
    ElseIf mid$(LCase(strNorm), 1, 4) = "extr" Then
        strSheetAnaName = "Extr_" + strSheetDataName
    ElseIf mid$(LCase(strNorm), 1, 4) = "diff" Then
        strSheetAnaName = "Diff_" + strSheetDataName
    Else
        strSheetAnaName = "Lcmb_" + strSheetDataName
    End If
    
    strSheetGraphName = "Graph_" + strSheetDataName
    
    If ExistSheet(strSheetAnaName) Then
        Application.DisplayAlerts = False
        Worksheets(strSheetAnaName).Delete
        Application.DisplayAlerts = True
    End If
        
    Worksheets.Add().Name = strSheetAnaName
    Set sheetAna = Worksheets(strSheetAnaName)
    Set sheetGraph = Worksheets(strSheetGraphName)

    wb = ActiveWorkbook.Name
    sheetGraph.Activate
    
    If (strNorm = "norm" Or strNorm = "diff") And ncomp = 1 Then
        n = 1   ' means data to be generated on second set of data column
        k = 1   ' means data to be normalized on first set of data column
        
        off = Cells(9, (5 + (n * 3)))
        multi = Cells(9, (6 + (n * 3)))
        If multi = 0 Then
            multi = 1
        End If
        
        If LCase(Cells(10, 1).Value) = "pe" Then
            jc = 1
        Else
            jc = 0
        End If
        
        sheetGraph.Range(Cells(1, (4 + (n * 3))), Cells((2 * (numData + 10)) - 1, (6 + (n * 3)))).Clear
        Set rng = Range(Cells(11, (k + 1 - jc + ((0) * 3))), Cells(11, (k + 1 - jc + (0 * 3))).End(xlDown))
        numData = Application.CountA(rng)
        Set rng = Range(Cells(11, (k + 1 - jc + ((1) * 3))), Cells(11, (k + 1 - jc + (1 * 3))).End(xlDown))
        iCol = Application.CountA(rng)
        
        C1 = sheetGraph.Range(Cells(11 + numData + 9, (k + 1 - jc + (0 * 3))), Cells(11 + (numData * 2) + 8, (k + 2 - jc + (0 * 3)))) ' first data set
        C2 = sheetGraph.Range(Cells(11 + iCol + 9, (2 - jc + (n * 3))), Cells(11 + (iCol * 2) + 8, (3 - jc + (n * 3))))   ' second data set
        C3 = sheetGraph.Range(Cells(11, (1 + ((n + 1) * 3))), Cells(10 + numData, (3 + ((n + 1) * 3)))) ' third data set
        stepEk = Cells(7, (k + 1 + (0 * 3))).Value
        endEk = Cells(7, (k + 1 + (1 * 3))).Value
        p = 1
        For q = 1 To numData
            For j = 1 To iCol
                If C1(q, 1) > C2(j, 1) - (endEk / 2) And C1(q, 1) < C2(j, 1) + (endEk / 2) Then
                    C3(p, 1) = C1(q, 1)
                    If C2(j, 2) <> 0 Then
                        If Cells(1, 1).Value = "norm" Then
                            C3(p, 3 - jc) = C1(q, 2) / C2(j, 2) ' here is normalized
                        Else
                            C3(p, 3 - jc) = C1(q, 2) - C2(j, 2) ' difference
                        End If
                    Else
                        C3(p, 3 - jc) = "NaN"
                    End If
                    p = p + 1
                    Exit For
                End If
            Next
            If j = iCol + 1 And endEk < stepEk Then
                For j = 1 To iCol
                    If C1(q, 1) > C2(j, 1) - (stepEk / 2) And C1(q, 1) < C2(j, 1) + (stepEk / 2) Then
                        C3(p, 1) = C1(q, 1)
                        If C2(j, 2) <> 0 Then
                            If Cells(1, 1).Value = "norm" Then
                                C3(p, 3 - jc) = C1(q, 2) / C2(j, 2) ' here is normalized
                            Else
                                C3(p, 3 - jc) = C1(q, 2) - C2(j, 2) ' difference
                            End If
                        Else
                            C3(p, 3 - jc) = "NaN"
                        End If
                        p = p + 1
                        Exit For
                    End If
                Next
            Else
                
            End If
        Next
        
        numData = p - 1
        imax = numData + 10
        sheetGraph.Range(Cells(11, (1 + ((n + 1) * 3))), Cells(10 + numData, (3 + ((n + 1) * 3)))) = C3
        
        If LCase(Cells(10, 1).Value) = "pe" Then
            strl(1) = "Pe"
            strl(2) = "Ab"
            strl(3) = "De"
        Else
            strl(1) = "Ke"
            strl(2) = "Be"
            strl(3) = "In"
        End If
        
        If LCase(Cells(1, 1).Value) = "norm" Then
            strTest = strSheetDataName + "_norm"
        Else
            strTest = strSheetDataName + "_diff"
        End If
        
        Cells(1, (5 + (n * 3))).Value = strTest
        Cells(8 + (imax), (5 + (n * 3))).Value = strTest
        Cells(9 + (imax), (4 + (n * 3))).Value = strl(1) + strTest
        Cells(9 + (imax), (5 + (n * 3))).Value = strl(2) + strTest
        Cells(9 + (imax), (6 + (n * 3))).Value = strl(3) + strTest
        
        If LCase(Cells(10, 1).Value) = "pe" Then
            Cells(2, ((4 + (n * 3)))).Value = UCase(strl(1)) & " shifts"
            Cells(2, ((5 + (n * 3)))).Value = 0
            Cells(2, ((6 + (n * 3)))).Value = "eV"
            Cells(5, ((4 + (n * 3)))).Value = "Start " & UCase(strl(1))
            Cells(6, ((4 + (n * 3)))).Value = "End " & UCase(strl(1))
            Cells(7, ((4 + (n * 3)))).Value = "Step " & UCase(strl(1))
        Else
            Cells(2, ((4 + (n * 3)))).Value = UCase(strl(2)) & " shifts"
            Cells(2, ((5 + (n * 3)))).Value = 0
            Cells(2, ((6 + (n * 3)))).Value = "eV"
            Cells(5, ((4 + (n * 3)))).Value = "Start " & UCase(strl(2))
            Cells(6, ((4 + (n * 3)))).Value = "End " & UCase(strl(2))
            Cells(7, ((4 + (n * 3)))).Value = "Step " & UCase(strl(2))
        End If
        
        Cells(5, ((5 + (n * 3)))).Value = Cells(11, 7).Value
        Cells(6, ((5 + (n * 3)))).Value = Cells(10 + numData, 7).Value
        Cells(7, ((5 + (n * 3)))).Value = Cells(12, 7).Value - Cells(11, 7).Value
        Range(Cells(5, 9), Cells(7, 9)) = "eV"

        Cells(9, ((4 + (n * 3)))).Value = "Offset/multp"
        Cells(9, ((5 + (n * 3)))).Value = off
        Cells(9, ((6 + (n * 3)))).Value = multi
        Cells(10, ((4 + (n * 3)))).Value = strl(1)
        Cells(10, ((5 + (n * 3)))).Value = strl(2)
        Cells(10, ((6 + (n * 3)))).Value = strl(3)
        
        Range(Cells(5, (4 + (n * 3))), Cells(7, (4 + (n * 3)))).Interior.ColorIndex = 41
        Range(Cells(5, (5 + (n * 3))), Cells(7, (6 + (n * 3)))).Interior.ColorIndex = 37
        Range(Cells(2, (4 + (n * 3))), Cells(2, (4 + (n * 3)))).Interior.ColorIndex = 3
        Range(Cells(2, (5 + (n * 3))), Cells(2, (6 + (n * 3)))).Interior.ColorIndex = 38
        Range(Cells(9, (4 + (n * 3))), Cells(9, ((4 + (n * 3))))).Interior.ColorIndex = 43
        Range(Cells(9, (5 + (n * 3))), Cells(9, ((6 + (n * 3))))).Interior.ColorIndex = 35
        
        Cells(10 + (imax), (4 + (n * 3))).FormulaR1C1 = "=R2C[1] + R[-" & (imax - 1) & "]C"
        Range(Cells(10 + (imax), (4 + (n * 3))), Cells((2 * imax) - 1, (4 + (n * 3)))).FillDown
        Cells(10 + (imax), (5 + (n * 3))).FormulaR1C1 = "= (R[-" & (imax - 1) & "]C - R9C)*R9C[1]"
        Range(Cells(10 + (imax), (5 + (n * 3))), Cells((2 * imax) - 1, (5 + (n * 3)))).FillDown
        Cells(10 + (imax), (6 + (n * 3))).FormulaR1C1 = "= (R[-" & (imax - 1) & "]C)*R9C"
        Range(Cells(10 + (imax), (6 + (n * 3))), Cells((2 * imax) - 1, (6 + (n * 3)))).FillDown
        
        Set dataKeGraph = Range(Cells(10 + (imax), (4 + (n * 3))), Cells((2 * imax - 1), (4 + (n * 3))))
        
        ActiveSheet.ChartObjects(1).Activate
        p = ActiveChart.SeriesCollection.Count
        For j = 1 To p
            If ActiveChart.SeriesCollection(j).Name = Cells(1, 5 + (n * 3)).Value Then
                ActiveChart.SeriesCollection(j).Delete
                p = p - 1
                Exit For
            End If
        Next
        
        ActiveChart.SeriesCollection.NewSeries
        With ActiveChart.SeriesCollection(p + n)
            .ChartType = xlXYScatterLinesNoMarkers
            .Name = Cells(1, 5 + (n * 3)).Value
            .XValues = dataKeGraph.Offset(0, 1 - jc)
            .Values = dataKeGraph.Offset(0, 2 - jc)
            SourceRangeColor1 = .Border.Color
        End With
        
        Range(Cells(10, (4 + (n * 3))), Cells(10, ((4 + (n * 3))))).Interior.Color = SourceRangeColor1
        Range(Cells(9 + (imax), (4 + (n * 3))), Cells(9 + (imax), ((4 + (n * 3))))).Interior.Color = SourceRangeColor1
        Range(Cells(10, (5 + (n * 3))), Cells(10, ((5 + (n * 3))))).Interior.Color = SourceRangeColor1
        Range(Cells(9 + (imax), (5 + (n * 3))), Cells(9 + (imax), ((5 + (n * 3))))).Interior.Color = SourceRangeColor1
        
        sheetGraph.Range(Cells(11 + numData + 8, (5 - jc + (n * 3))), Cells(11 + (numData * 2) + 8, (6 - jc + (n * 3)))).Copy
        sheetAna.Cells(1, 1 + ((n - 1) * 2)).PasteSpecial Paste:=xlValues
        If strl(1) = "Pe" Then
            sheetAna.Cells(1, 1).Value = "PE/eV"
        Else
            sheetAna.Cells(1, 1).Value = "BE/eV"
        End If
        
        sheetGraph.Activate
        
        If Len(strErr) > 0 Then Call RestoreAppState: Exit Sub
        
    ElseIf strNorm = "lcmb" And ncomp >= 2 Then
        n = ncomp   ' means data to be generated on second set of data column
        k = 1   ' means data to be normalized on first set of data column
        'Debug.Print "lcmb process", n, ncomp     ' v9.07: dev trace off (Immediate-window buffer)
        
        If LCase(Cells(10, 1).Value) = "pe" Then
            jc = 1
        Else
            jc = 0
        End If
        
        sheetGraph.Range(Cells(11, (4 + (n * 3))), Cells((2 * (numData + 10)) - 1, (8 + (n * 3)))).Clear
        sheetGraph.Cells(1, 5 + (n * 3)).Value = "lcmb_" & strSheetDataName
        
        For p = 1 To n
            sheetGraph.Cells(2, (4 + p + (n * 3))) = sheetGraph.Cells(1, (2 + (p * 3)))
            sheetGraph.Range(Cells(2, (4 + p + (n * 3))), Cells(4, (4 + p + (n * 3)))).Interior.Color = sheetGraph.Cells(10, (2 + (p * 3))).Interior.Color
        Next
        
        sheetGraph.Cells(2, (4 + (n * 3))) = "Name"
        sheetGraph.Cells(3, (4 + (n * 3))) = "Weight"
        sheetGraph.Cells(4, (4 + (n * 3))) = "Ratio %"

        sheetGraph.Cells(5, (4 + (n * 3))) = "Start"
        sheetGraph.Cells(6, (4 + (n * 3))) = "End"
        sheetGraph.Cells(5, (6 + (n * 3))) = "eV"
        sheetGraph.Cells(6, (6 + (n * 3))) = "eV"
        sheetGraph.Cells(8, (4 + (n * 3))) = "chi^2*"
        sheetGraph.Cells(9, (4 + (n * 3))) = "R-factor"
        sheetGraph.Cells(10, (4 + (n * 3))) = Cells(10, 2 - jc).Value
        sheetGraph.Cells(10, (5 + (n * 3))) = Cells(10, 3 - jc).Value
        sheetGraph.Cells(10, (6 + (n * 3))) = "LS"
        sheetGraph.Cells(10, (7 + (n * 3))) = "Ob"
        sheetGraph.Cells(10, (8 + (n * 3))) = "Sq"
        Range(Cells(2, (4 + (n * 3))), Cells(4, (4 + (n * 3)))).Interior.ColorIndex = 15
        Range(Cells(5, (4 + (n * 3))), Cells(6, (4 + (n * 3)))).Interior.ColorIndex = 3
        Range(Cells(5, (5 + (n * 3))), Cells(6, (6 + (n * 3)))).Interior.ColorIndex = 38
        Range(Cells(8, (4 + (n * 3))), Cells(8, (4 + (n * 3)))).Interior.ColorIndex = 4
        Range(Cells(8, (5 + (n * 3))), Cells(8, (6 + (n * 3)))).Interior.ColorIndex = 35
        Range(Cells(9, (4 + (n * 3))), Cells(9, (4 + (n * 3)))).Interior.ColorIndex = 10
        Range(Cells(9, (5 + (n * 3))), Cells(9, (6 + (n * 3)))).Interior.ColorIndex = 50
        Range(Cells(10, (6 + (n * 3))), Cells(10, (8 + (n * 3)))).Interior.ColorIndex = 15
                
        startEk = 0
        endEk = 0
        numData = 0
        For p = 0 To n
            Set rng = Range(Cells(11, (k + 1 - jc + (p * 3))), Cells(11, (k + 1 - jc + (p * 3))).End(xlDown))
            iCol = Application.CountA(rng)
            C1 = sheetGraph.Range(Cells(11 + iCol + 9, (k + 1 - jc + (p * 3))), Cells(11 + (iCol * 2) + 8, (k + 1 - jc + (p * 3))))
            If p = 0 Then
                stepEk = Cells(7, (k + 1 + (p * 3))).Value
            Else
                If stepEk <> Cells(7, (k + 1 + (p * 3))).Value Then End
            End If
            
            If p = 0 Then
                startEk = C1(1, 1)
                endEk = C1(iCol, 1)
            Else
                If jc = 1 Then
                    If startEk >= C1(1, 1) Then
                    Else
                        startEk = C1(1, 1)
                    End If
                    
                    If endEk <= C1(iCol, 1) Then
                    Else
                        endEk = C1(iCol, 1)
                    End If
                Else
                    If startEk <= C1(1, 1) Then
                    Else
                        startEk = C1(1, 1)
                    End If
                    
                    If endEk >= C1(iCol, 1) Then
                    Else
                        endEk = C1(iCol, 1)
                    End If
                End If
            End If
        Next
        
        For p = 1 To n
            If IsEmpty(Cells(3, 4 + p + (n * 3))) Then
                Cells(3, 4 + p + (n * 3)) = 1 / n   'default weight
            End If
        Next
        
        If IsEmpty(Cells(5, 5 + (n * 3))) Or IsEmpty(Cells(6, 5 + (n * 3))) Then
            Cells(5, 5 + (n * 3)) = startEk ' default start
            Cells(6, 5 + (n * 3)) = endEk ' default end
        Else
            If jc = 1 Then
                If Cells(5, 5 + (n * 3)) < startEk Then Cells(5, 5 + (n * 3)) = startEk
                If Cells(6, 5 + (n * 3)) > endEk Then Cells(6, 5 + (n * 3)) = endEk
            Else
                If Cells(5, 5 + (n * 3)) > startEk Then Cells(5, 5 + (n * 3)) = startEk
                If Cells(6, 5 + (n * 3)) < endEk Then Cells(6, 5 + (n * 3)) = endEk
            End If
        End If
        
        startEk = Cells(5, 5 + (n * 3))
        endEk = Cells(6, 5 + (n * 3))
        numData = Abs((startEk - endEk) / stepEk) + 1
        formulaStr = ""
        
        For p = 0 To n
            Set rng = Range(Cells(11, (k + 1 - jc + (p * 3))), Cells(11, (k + 1 - jc + (p * 3))).End(xlDown))
            iCol = Application.CountA(rng)
                
            If jc = 1 Then
                For j = 0 To iCol - 1
                    If startEk <= Cells(12 + iCol + 8 + j, (k + (p * 3))) And IsEmpty(Cells(11 + j, (k + 1 + (p * 3)))) = False Then
                        pstart = j + 1
                        Exit For
                    ElseIf j = iCol - 1 Then
                        Call RestoreAppState: Exit Sub
                    End If
                Next
            Else
                For j = 0 To iCol - 1
                    If startEk >= Cells(12 + iCol + 8 + j, (k + 1 + (p * 3))).Value And IsEmpty(Cells(11 + j, (k + 2 + (p * 3))).Value) = False Then
                        pstart = j + 1
                        Exit For
                    ElseIf j = iCol - 1 Then
                        Call RestoreAppState: Exit Sub
                    End If
                Next
            End If
            
            If p = 0 Then
                Cells(11, (4 + (n * 3))).FormulaR1C1 = "=R[" & (iCol + 10 - 1 + pstart - 1) & "]C" & (2 - jc) & ""
                Cells(11, (7 + (n * 3))).FormulaR1C1 = "=R[" & (iCol + 10 - 1 + pstart - 1) & "]C" & (3 - jc) & ""
                Cells(11, (8 + (n * 3))).FormulaR1C1 = "=(RC[-1])^2"
            Else
                If p = 1 Then
                    formulaStr = "=R3C" & (4 + p + (n * 3)) & "*" & "R[" & (iCol + 10 - 1 + pstart - 1) & "]C" & (((p + 1) * 3) - jc) & ""
                Else
                    formulaStr = formulaStr & "+R3C" & (4 + p + (n * 3)) & "*" & "R[" & (iCol + 10 - 1 + pstart - 1) & "]C" & (((p + 1) * 3) - jc) & ""
                End If
            End If
        Next
        
        Cells(11, (5 + (n * 3))).FormulaR1C1 = "" & (formulaStr) & ""
        
        For p = 1 To n
            Cells(4, (4 + p + (n * 3))).FormulaR1C1 = "=100*R[-1]C/Sum(R[-1]C" & (5 + (n * 3)) & ":R[-1]C" & (4 + n + (n * 3)) & ")"
        Next
        
        Cells(11, (6 + (n * 3))).FormulaR1C1 = "=((RC[1] - RC[-1])^2)"
        Cells(8, (5 + (n * 3))).FormulaR1C1 = "=SUM(R11C[1]:R" & (10 + numData) & "C[1])/(" & (numData - n) & " * SUM(R11C[2]:R" & (10 + numData) & "C[2]))"
        Cells(9, (5 + (n * 3))).FormulaR1C1 = "=SUM(R11C[1]:R" & (10 + numData) & "C[1])/SUM(R11C[3]:R" & (10 + numData) & "C[3])"
        Range(Cells(11, (4 + (n * 3))), Cells(10 + numData, (8 + (n * 3)))).FillDown
        
        Call SolverSetupEF
        SolverOk SetCell:=Cells(8, 5 + (n * 3)), MaxMinVal:=2, ValueOf:="0", ByChange:=Range(Cells(3, 5 + (n * 3)), Cells(3, 4 + n + (n * 3)))
        SolverAdd CellRef:=Range(Cells(3, 5 + (n * 3)), Cells(3, 4 + n + (n * 3))), Relation:=3, FormulaText:=0 ' min
        For p = 1 To n
            If Cells(3, 4 + p + (n * 3)).Font.Bold = "True" Then
                SolverAdd CellRef:=Cells(3, 4 + p + (n * 3)), Relation:=2, FormulaText:=Cells(3, 4 + p + (n * 3))
            End If
        Next
        SolverSolve UserFinish:=True
        Call ScreenOff
        SolverFinish KeepFinal:=1
        Call ScreenOff

        If LCase(Cells(10, 1).Value) = "pe" Then
            strl(1) = "Pe"
            strl(2) = "Ab"
            strl(3) = "Ls"
        Else
            strl(1) = "Be"
            strl(2) = "In"
            strl(3) = "Ls"
        End If
        
        strTest = strSheetDataName + "_lcmb"
        Cells(10, ((4 + (n * 3)))).Value = strl(1)
        Cells(10, ((5 + (n * 3)))).Value = strl(2)
        Cells(10, ((6 + (n * 3)))).Value = strl(3)
        
        Set dataKeGraph = Range(Cells(11, (4 + (n * 3))), Cells(11 + numData, (4 + (n * 3))))
        
        ActiveSheet.ChartObjects(1).Activate
        p = ActiveChart.SeriesCollection.Count
        For j = 1 To p
            If ActiveChart.SeriesCollection(j).Name = Cells(1, 5 + (n * 3)).Value Then
                ActiveChart.SeriesCollection(j).Delete
                p = p - 1
                Exit For
            End If
        Next
        
        ActiveChart.SeriesCollection.NewSeries
        With ActiveChart.SeriesCollection(p + 1)
            .ChartType = xlXYScatterLinesNoMarkers
            .Name = Cells(1, 5 + (n * 3)).Value
            .XValues = dataKeGraph
            .Values = dataKeGraph.Offset(0, 1)
            With .Format.Line
                .Weight = 2
                .DashStyle = msoLineDashDotDot
            End With
            SourceRangeColor1 = .Border.Color
        End With

        For Each myChartOBJ In ActiveSheet.ChartObjects
            With myChartOBJ
                .Top = 150 + numCharts * (500 / windowSize)
            End With
            numCharts = numCharts + 1
        Next
        
        Range(Cells(10, (4 + (n * 3))), Cells(10, ((5 + (n * 3))))).Interior.Color = SourceRangeColor1
        sheetGraph.Range(Cells(10 + pstart, (4 + (n * 3))), Cells(11 + numData - pend, (5 + (n * 3)))).Copy
        sheetAna.Cells(2, 1).PasteSpecial Paste:=xlValues
        If strl(1) = "Pe" Then
            sheetAna.Cells(1, 1).Value = "PE/eV"
        Else
            sheetAna.Cells(1, 1).Value = "BE/eV"
        End If
        
        sheetGraph.Activate
        
        If Len(strErr) > 0 Then Call RestoreAppState: Exit Sub
        
    ElseIf (strNorm = "edge" Or strNorm = "extr") Then
        ' "extr"/"edge" only ever reads the base spectrum (hardcoded "(0 * 3)"
        ' offsets below) - it never depends on any added "comp" spectrum, so it
        ' has no real reason to require ncomp = 0. That gate read ncomp from
        ' this Graph sheet's own persisted Cells(45, para+10) (see SheetName-
        ' Analysis), which is only ever reset to 0 when the whole Graph sheet
        ' is rebuilt from scratch (PlotCLAM2/descriptHidden1) - never when
        ' just adding/removing "comp" data from the sheet itself. So once a
        ' sheet had ever had a single comparison added, ncomp stayed >0
        ' forever, and this whole branch (and the "extr"/"edge" request) was
        ' silently skipped - no error, nothing - every time after that.
        ' Fix: write into the next free comparison-column slot instead of a
        ' fixed position - BUT this branch's own "Pre edge"/"Post edge"
        ' parameter table (further below) is written one slot *before* its
        ' output curve: the table uses columns (1+n*3)-(3+n*3) while the
        ' curve data uses (4+n*3)-(6+n*3), i.e. the table for slot n reuses
        ' the column range of comparison-data slot (n-1). So "n = ncomp"
        ' (which is 0 on the ordinary case of no "comp" added yet) would put
        ' that parameter table at columns A:C - directly on top of this
        ' Graph sheet's own base-spectrum metadata block (Gnum at B1, PE at
        ' B2, WF at B3, etc., written by descriptGraph) - corrupting the
        ' sheet instead of merely being silently skipped. "n = ncomp + 1"
        ' reproduces the original hardcoded n=1 exactly when ncomp=0 (matching
        ' the known-good legacy behavior), and for ncomp>=1 it lands the
        ' parameter table on slot ncomp (the first free comparison slot,
        ' unused since existing comps occupy only slots 0..ncomp-1) and the
        ' curve data one slot further at ncomp+1 - so it still never
        ' overwrites a real "comp" spectrum.
        n = ncomp + 1   ' next free comparison-column slot, reserving room before it for this branch's own parameter table
        k = 1   ' means data to be normalized on first set of data column
        'Debug.Print "edge process"     ' v9.07: dev trace off (Immediate-window buffer)
        off = Cells(9, (5 + (n * 3)))
        multi = Cells(9, (6 + (n * 3)))
        If multi = 0 Then
            multi = 1
        End If
        'Debug.Print off, multi
        
        If LCase(Cells(10, 1).Value) = "pe" Then
            jc = 1
        Else
            jc = 0
        End If
        
        sheetGraph.Range(Cells(1, (4 + (n * 3))), Cells((2 * (numData + 10)) - 1, (6 + (n * 3)))).Clear
        Set rng = Range(Cells(11, (k + 1 - jc + ((0) * 3))), Cells(11, (k + 1 - jc + (0 * 3))).End(xlDown))
        numData = Application.CountA(rng)   ' first data set
        'Debug.Print numData, iCol
        
        stepEk = Cells(7, (k + 1 + (0 * 3))).Value

        If stepEk <= 0 Then
            stepEk = Abs(Cells(12, 2 - jc).Value - Cells(11, 2 - jc).Value)
        End If
        
        If StrComp(mid$(LCase(Cells(10, 1).Value), 1, 2), "pe", 1) = 0 Then
            If IsEmpty(Cells(2, 5)) Or IsEmpty(Cells(3, 5)) Or IsEmpty(Cells(2, 6)) Or IsEmpty(Cells(3, 6)) Then
                iniRow1 = Cells(5, 2).Value + Cells(2, 2).Value
                endRow1 = Cells(5, 2).Value + Cells(2, 2).Value + (Cells(6, 2).Value - Cells(5, 2).Value) * 1 / 10
                iniRow2 = Cells(6, 2).Value + Cells(2, 2).Value - (Cells(6, 2).Value - Cells(5, 2).Value) * 4 / 10
                endRow2 = Cells(6, 2).Value + Cells(2, 2).Value
                Cells(2, 5).Value = iniRow1
                Cells(3, 5).Value = endRow1
                Cells(2, 6).Value = iniRow2
                Cells(3, 6).Value = endRow2
            ElseIf IsNumeric(Cells(2, 5)) And IsNumeric(Cells(3, 5)) And IsNumeric(Cells(2, 6)) And IsNumeric(Cells(3, 6)) Then
                iniRow1 = Cells(2, 5).Value
                endRow1 = Cells(3, 5).Value
                iniRow2 = Cells(2, 6).Value
                endRow2 = Cells(3, 6).Value
            Else
                iniRow1 = Cells(5, 2).Value + Cells(2, 2).Value
                endRow1 = Cells(5, 2).Value + Cells(2, 2).Value + (Cells(6, 2).Value - Cells(5, 2).Value) / 5
                iniRow2 = Cells(6, 2).Value + Cells(2, 2).Value - (Cells(6, 2).Value - Cells(5, 2).Value) / 5
                endRow2 = Cells(6, 2).Value + Cells(2, 2).Value
                Cells(2, 5).Value = iniRow1
                Cells(3, 5).Value = endRow1
                Cells(2, 6).Value = iniRow2
                Cells(3, 6).Value = endRow2
            End If
            
'        If StrComp(mid$(LCase(Cells(10, 1).Value), 1, 2), "pe", 1) = 0 Then
            If iniRow1 = endRow1 Then
                ' Fallback (was: MsgBox "no range found" + Exit Sub): the computed
                ' pre-edge range collapsed to a single point. Widen it slightly so
                ' the boundary search below can still find a usable (if narrow) sub-range,
                ' instead of aborting edge/extr outright. Detection above is unchanged.
                endRow1 = iniRow1 + IIf(Abs(stepEk) > 0, Abs(stepEk) * 5, 0.5)
            End If
            If True Then
                For j = 0 To numData - 1
                    If iniRow1 <= Cells(12 + numData + 8 + j, 2).Offset(0, -1) And IsEmpty(Cells(11 + j, 3).Offset(0, -1)) = False Then
                        pstart = j + 1
                        Exit For
                    ElseIf j = numData - 1 Then
                        ' Fallback (was: MsgBox "no range found" + Exit Sub): no data point
                        ' crossed the computed threshold across the whole scan. Clamp to the
                        ' last point scanned instead of aborting edge/extr.
                        pstart = numData
                    End If
                Next
                
                For j = 0 To numData - 1
                    If endRow1 <= Cells(12 + numData + 8 + j, 2).Offset(0, -1) And IsEmpty(Cells(11 + j, 3).Offset(0, -1)) = False Then
                        pend = j + 1
                        Exit For
                    ElseIf j = numData - 1 Then
                        ' Fallback (was: MsgBox "no range found" + Exit Sub): no data point
                        ' crossed the computed threshold across the whole scan. Clamp to the
                        ' last point scanned instead of aborting edge/extr.
                        pend = numData
                    End If
                Next
                
                'Debug.Print iniRow1, endRow1, p, q
                
                If pstart = pend Then
                    ' Fallback (was: MsgBox "no range found" + Exit Sub): the two boundary
                    ' searches above landed on the same data point (zero-width sub-range).
                    ' Nudge to a minimal 2-point range instead of aborting edge/extr.
                    If pstart > 1 Then pstart = pstart - 1 Else pend = pend + 1
                End If
                If pstart >= 1 And pend > pstart Then
                    x0 = Cells(11 + pstart - 1, 2).Offset(0, -1)
                    x1 = Cells(11 + pend - 1, 2).Offset(0, -1)
                    y0 = Cells(11 + pstart - 1, 3).Offset(0, -1)
                    y1 = Cells(11 + pend - 1, 3).Offset(0, -1)
                    Pre_slope = (y1 - y0) / (x1 - x0)
                    Pre_offset = y1 - Pre_slope * x1
                    Cells(9, 2 + (n * 3)).FormulaR1C1 = "=Sum(R" & (19 + numData + pstart) & "C:R" & (19 + numData + pend) & "C)/(" & (Abs(pend - pstart) + 1) & ")"
                End If
            End If
            
            If iniRow2 = endRow2 Then
                ' Fallback (was: MsgBox "no range found" + Exit Sub): the computed
                ' post-edge range collapsed to a single point. Widen it slightly so
                ' the boundary search below can still find a usable (if narrow) sub-range,
                ' instead of aborting edge/extr outright. Detection above is unchanged.
                endRow2 = iniRow2 + IIf(Abs(stepEk) > 0, Abs(stepEk) * 5, 0.5)
            End If
            If True Then
                For j = 0 To numData - 1
                    If iniRow2 >= Cells(11 + (numData * 2) + 8 - j, 2).Offset(0, -1) And IsEmpty(Cells(11 + j, 3).Offset(0, -1)) = False Then
                        pend = j + 1
                        Exit For
                    ElseIf j = numData - 1 Then
                        ' Fallback (was: MsgBox "no range found" + Exit Sub): no data point
                        ' crossed the computed threshold across the whole scan. Clamp to the
                        ' last point scanned instead of aborting edge/extr.
                        pend = numData
                    End If
                Next
                
                For j = 0 To numData - 1
                    If endRow2 >= Cells(11 + (numData * 2) + 8 - j, 2).Offset(0, -1) And IsEmpty(Cells(11 + j, 3).Offset(0, -1)) = False Then
                        pstart = j + 1
                        Exit For
                    ElseIf j = numData - 1 Then
                        ' Fallback (was: MsgBox "no range found" + Exit Sub): no data point
                        ' crossed the computed threshold across the whole scan. Clamp to the
                        ' last point scanned instead of aborting edge/extr.
                        pstart = numData
                    End If
                Next
            
                If pstart = pend Then
                    ' Fallback (was: MsgBox "no range found" + Exit Sub): the two boundary
                    ' searches above landed on the same data point (zero-width sub-range).
                    ' Nudge to a minimal 2-point range instead of aborting edge/extr.
                    If pstart > 1 Then pstart = pstart - 1 Else pend = pend + 1
                End If
                If pstart >= 1 And pend > pstart Then
                    x0 = Cells(10 + numData - pstart, 2).Offset(0, -1)
                    x1 = Cells(10 + numData - pend, 2).Offset(0, -1)
                    y0 = Cells(10 + numData - pstart, 3).Offset(0, -1)
                    y1 = Cells(10 + numData - pend, 3).Offset(0, -1)
                    Post_slope = (y1 - y0) / (x1 - x0)
                    Post_offset = y1 - Post_slope * x1
                    Cells(9, 3 + (n * 3)).FormulaR1C1 = "=Sum(R" & ((10 + numData) * 2 - 1 - pstart) & "C:R" & ((10 + numData) * 2 - 1 - pend) & "C)/(" & (Abs(pend - pstart) + 1) & ")"
                End If
            End If
            
            'Debug.Print "Post", x0, x1, y0, y1, iniRow2, endRow2, pstart, pend     ' v9.07: dev trace off (Immediate-window buffer)
        Else
            If IsEmpty(Cells(2, 5)) Or IsEmpty(Cells(3, 5)) Or IsEmpty(Cells(2, 6)) Or IsEmpty(Cells(3, 6)) Then
                If StrComp(mid$(Cells(5, 1).Value, 7, 2), "BE", 1) = 0 Then
                    iniRow1 = Cells(6, 2).Value - Cells(4, 2).Value
                    endRow1 = Cells(6, 2).Value - Cells(4, 2).Value - (Cells(6, 2).Value - Cells(5, 2).Value) * 1 / 10
                    iniRow2 = Cells(5, 2).Value - Cells(4, 2).Value + (Cells(6, 2).Value - Cells(5, 2).Value) * 4 / 10
                    endRow2 = Cells(5, 2).Value - Cells(4, 2).Value
                Else
                    If strNorm = "extr" Then
                        If Cells(10 + numData, 2).Value < 0 Then    ' VBM in the UPS mode
                            iniRow1 = Cells(10 + numData, 2).Value
                            endRow1 = Cells(10 + numData - 20, 2).Value
                            iniRow2 = Cells(10 + numData - Int(numData / 5), 2).Value
                            endRow2 = Cells(10 + numData - Int(numData / 5) - 20, 2).Value
                            
                            For p = numData To 1 Step -1
                                If Cells(10 + p, 3).Value > 5 * WorksheetFunction.Average(Cells(10 + numData, 3), Cells(10 + numData - 20, 3)) Then
                                    iniRow2 = Cells(10 + p, 2).Value
                                    endRow2 = Cells(10 + p + 15, 2).Value
                                    Exit For
                                End If
                            Next
                        Else    ' cutoff in the UPS mode
                            iniRow1 = Cells(11, 2).Value
                            'endRow1 = Cells(11 + Int(numData / 3), 2).Value
                            endRow1 = iniRow1 - 1
                            iniRow2 = Cells(11 + Int(numData / 2), 2).Value
                            endRow2 = Cells(11 + Int(numData / 2) + 5, 2).Value
                            chkMax = Application.WorksheetFunction.Max(Range(Cells(11, 3), Cells(10 + numData, 3)))
                            chkMin = Application.WorksheetFunction.Min(Range(Cells(11, 3), Cells(10 + numData, 3)))
                            
                            For p = 1 To numData
                                'If Cells(10 + p, 3).Value > 5 * WorksheetFunction.Average(Cells(11, 3), Cells(11 + Int(numData / 3), 3)) Then
                                If Cells(10 + p, 3).Value > (chkMax - chkMin) / 10 + chkMin Then
                                    iniRow2 = Cells(10 + p, 2).Value
                                    'endRow2 = Cells(10 + p + 15, 2).Value
                                    ' Was a fixed "- 0.1" - for typical XPS/UPS step sizes
                                    ' (0.1 eV or coarser) that put endRow2 within the SAME data
                                    ' step as iniRow2. The pstart/pend lookup below finds the
                                    ' first data row crossing each of iniRow2/endRow2, so with
                                    ' both landing in one step they resolved to the same row
                                    ' (pstart = pend), hitting "If pstart = pend Then End" a few
                                    ' lines down - a bare `End`, which kills the whole macro
                                    ' silently (no error, no message). This is why "extr" run on
                                    ' a fresh Graph sheet (whenever this cutoff-detection branch
                                    ' actually finds a cutoff feature) appeared to just do
                                    ' nothing, while running "edge" first "fixed" it - edge uses
                                    ' a different range formula that never hits this branch, and
                                    ' once it fills Cells(2,5)/(3,5)/(2,6)/(3,6) a later "extr"
                                    ' just reuses edge's already-good range instead of
                                    ' recomputing this one. Subtracting a full data step instead
                                    ' guarantees endRow2 lands on a different row than iniRow2.
                                    endRow2 = iniRow2 - Abs(stepEk)
                                    iniRow1 = iniRow2 + 1.5
                                    endRow1 = iniRow2 + 0.5
                                    Exit For
                                End If
                            Next
                        End If
                    Else
                        iniRow1 = Cells(2, 2).Value - Cells(3, 2).Value - Cells(4, 2).Value - Cells(6, 2).Value
                        endRow1 = Cells(2, 2).Value - Cells(3, 2).Value - Cells(4, 2).Value - Cells(6, 2).Value + (Cells(6, 2).Value - Cells(5, 2).Value) * 1 / 10
                        iniRow2 = Cells(2, 2).Value - Cells(3, 2).Value - Cells(4, 2).Value - Cells(5, 2).Value - (Cells(6, 2).Value - Cells(5, 2).Value) * 4 / 10
                        endRow2 = Cells(2, 2).Value - Cells(3, 2).Value - Cells(4, 2).Value - Cells(5, 2).Value
                    End If
                End If
                Cells(2, 5).Value = iniRow1
                Cells(3, 5).Value = endRow1
                Cells(2, 6).Value = iniRow2
                Cells(3, 6).Value = endRow2
            ElseIf IsNumeric(Cells(2, 5)) And IsNumeric(Cells(3, 5)) And IsNumeric(Cells(2, 6)) And IsNumeric(Cells(3, 6)) Then
                iniRow1 = Cells(2, 5).Value
                endRow1 = Cells(3, 5).Value
                iniRow2 = Cells(2, 6).Value
                endRow2 = Cells(3, 6).Value
            Else
                If StrComp(mid$(Cells(5, 1).Value, 7, 2), "BE", 1) = 0 Then
                    iniRow1 = Cells(6, 2).Value - Cells(4, 2).Value
                    endRow1 = Cells(6, 2).Value - Cells(4, 2).Value - (Cells(6, 2).Value - Cells(5, 2).Value) * 1 / 10
                    iniRow2 = Cells(5, 2).Value - Cells(4, 2).Value + (Cells(6, 2).Value - Cells(5, 2).Value) * 4 / 10
                    endRow2 = Cells(5, 2).Value - Cells(4, 2).Value
                Else
                    If strNorm = "extr" Then
                        If Cells(10 + numData, 2).Value < 0 Then
                            iniRow1 = Cells(10 + numData, 2).Value
                            endRow1 = Cells(10 + numData - 20, 2).Value
                            iniRow2 = Cells(10 + numData - Int(numData / 5), 2).Value
                            endRow2 = Cells(10 + numData - Int(numData / 5) - 20, 2).Value
                        Else
                            iniRow1 = Cells(11, 2).Value
                            endRow1 = Cells(11 + Int(numData / 3), 2).Value
                            iniRow2 = Cells(11 + Int(numData / 2), 2).Value
                            endRow2 = Cells(11 + Int(numData / 2) + 5, 2).Value
                        End If
                    Else
                        iniRow1 = Cells(2, 2).Value - Cells(3, 2).Value - Cells(4, 2).Value - Cells(6, 2).Value
                        endRow1 = Cells(2, 2).Value - Cells(3, 2).Value - Cells(4, 2).Value - Cells(6, 2).Value + (Cells(6, 2).Value - Cells(5, 2).Value) * 1 / 10
                        iniRow2 = Cells(2, 2).Value - Cells(3, 2).Value - Cells(4, 2).Value - Cells(5, 2).Value - (Cells(6, 2).Value - Cells(5, 2).Value) * 4 / 10
                        endRow2 = Cells(2, 2).Value - Cells(3, 2).Value - Cells(4, 2).Value - Cells(5, 2).Value
                    End If
                End If
                Cells(2, 5).Value = iniRow1
                Cells(3, 5).Value = endRow1
                Cells(2, 6).Value = iniRow2
                Cells(3, 6).Value = endRow2
            End If

            'Debug.Print iniRow1, endRow1, iniRow2, endRow2, "sadf"     ' v9.07: dev trace off (Immediate-window buffer)
            If iniRow1 = endRow1 Then
                ' Fallback (was: MsgBox "no range found" + Exit Sub): the computed
                ' pre-edge range collapsed to a single point. Widen it slightly so
                ' the boundary search below can still find a usable (if narrow) sub-range,
                ' instead of aborting edge/extr outright. Detection above is unchanged.
                endRow1 = iniRow1 + IIf(Abs(stepEk) > 0, Abs(stepEk) * 5, 0.5)
            End If
            If True Then
                For j = 0 To numData - 1
                    If iniRow1 <= Cells(11 + (numData * 2) + 8 - j, 2).Value And IsEmpty(Cells(11 + j, 3).Value) = False Then
                        pstart = j + 1
                        Exit For
                    ElseIf j = numData - 1 Then
                        ' Fallback (was: MsgBox "no range found" + Exit Sub): no data point
                        ' crossed the computed threshold across the whole scan. Clamp to the
                        ' last point scanned instead of aborting edge/extr.
                        pstart = numData
                    End If
                Next
                
                For j = 0 To numData - 1
                    If endRow1 <= Cells(11 + (numData * 2) + 8 - j, 2).Value And IsEmpty(Cells(11 + j, 3).Value) = False Then
                        pend = j + 1
                        Exit For
                    ElseIf j = numData - 1 Then
                        ' Fallback (was: MsgBox "no range found" + Exit Sub): no data point
                        ' crossed the computed threshold across the whole scan. Clamp to the
                        ' last point scanned instead of aborting edge/extr.
                        pend = numData
                    End If
                Next
                
                'Debug.Print iniRow2, endRow2, pstart, pend     ' v9.07: dev trace off (Immediate-window buffer)
                
                If pstart = pend Then
                    ' Fallback (was: MsgBox "no range found" + Exit Sub): the two boundary
                    ' searches above landed on the same data point (zero-width sub-range).
                    ' Nudge to a minimal 2-point range instead of aborting edge/extr.
                    If pstart > 1 Then pstart = pstart - 1 Else pend = pend + 1
                End If
                If pstart >= 1 Then
                    x0 = Cells(11 + numData - pstart, 2)
                    x1 = Cells(11 + numData - pend, 2)
                    y0 = Cells(11 + numData - pstart, 3)
                    y1 = Cells(11 + numData - pend, 3)
                    Pre_slope = (y1 - y0) / (x1 - x0)
                    Pre_offset = y1 - Pre_slope * x1
                    Cells(9, 2 + (n * 3)).FormulaR1C1 = "=Sum(R" & ((10 + numData) * 2 - 1 - pstart) & "C:R" & ((10 + numData) * 2 - 1 - pend) & "C)/(" & (Abs(pend - pstart) + 1) & ")"
                End If
            End If
            
            If iniRow2 = endRow2 Then
                ' Fallback (was: MsgBox "no range found" + Exit Sub): the computed
                ' post-edge range collapsed to a single point. Widen it slightly so
                ' the boundary search below can still find a usable (if narrow) sub-range,
                ' instead of aborting edge/extr outright. Detection above is unchanged.
                endRow2 = iniRow2 + IIf(Abs(stepEk) > 0, Abs(stepEk) * 5, 0.5)
            End If
            If True Then
                For j = 0 To numData - 1
                    If iniRow2 >= Cells(12 + numData + 8 + j, 2).Value And IsEmpty(Cells(11 + j, 3).Value) = False Then
                        pend = j + 1
                        Exit For
                    ElseIf j = numData - 1 Then
                        ' Fallback (was: MsgBox "no range found" + Exit Sub): no data point
                        ' crossed the computed threshold across the whole scan. Clamp to the
                        ' last point scanned instead of aborting edge/extr.
                        pend = numData
                    End If
                Next
                
                For j = 0 To numData - 1
                    If endRow2 >= Cells(12 + numData + 8 + j, 2).Value And IsEmpty(Cells(11 + j, 3).Value) = False Then
                        pstart = j + 1
                        Exit For
                    ElseIf j = numData - 1 Then
                        ' Fallback (was: MsgBox "no range found" + Exit Sub): no data point
                        ' crossed the computed threshold across the whole scan. Clamp to the
                        ' last point scanned instead of aborting edge/extr.
                        pstart = numData
                    End If
                Next
                
                If pstart = pend Then
                    ' Fallback (was: MsgBox "no range found" + Exit Sub): the two boundary
                    ' searches above landed on the same data point (zero-width sub-range).
                    ' Nudge to a minimal 2-point range instead of aborting edge/extr.
                    If pstart > 1 Then pstart = pstart - 1 Else pend = pend + 1
                End If
                If pstart >= 1 Then
                    x0 = Cells(10 + pstart, 2)
                    x1 = Cells(10 + pend, 2)
                    y0 = Cells(10 + pstart, 3)
                    y1 = Cells(10 + pend, 3)
                    Post_slope = (y1 - y0) / (x1 - x0)
                    Post_offset = y1 - Post_slope * x1
                    Cells(9, 3 + (n * 3)).FormulaR1C1 = "=Sum(R" & (19 + numData + pstart) & "C:R" & (19 + numData + pend) & "C)/(" & (Abs(pend - pstart) + 1) & ")"
                End If
            End If
    '                    Debug.Print iniRow2, endRow2, pstart, pend
        End If
        
        If sheetGraph.Cells(9, (1 + (n * 3))) <> "chi^2" Then
            Cells(5, 5).Value = 0   'Pre_offset
            Cells(6, 5).Value = 0   'Pre_slope
            Cells(5, 6).Value = Post_offset
            Cells(6, 6).Value = Post_slope
            Cells(7, 5).Value = 0
            Cells(8, 5).Value = 0
            Cells(7, 6).Value = 0
            Cells(8, 6).Value = 0
            Cells(7, 5).Font.Bold = "True"
            Cells(7, 6).Font.Bold = "True"
            Cells(8, 6).Font.Bold = "True"
            Cells(8, 5).Font.Bold = "True"
        End If
        
        sheetGraph.Cells(1, (2 + (n * 3))) = "Pre edge"
        sheetGraph.Cells(1, (3 + (n * 3))) = "Post edge"
        sheetGraph.Cells(2, (1 + (n * 3))) = "Start, eV"
        sheetGraph.Cells(3, (1 + (n * 3))) = "End, eV"
        sheetGraph.Cells(4, (2 + (n * 3))) = "Polynominal coeff"
        sheetGraph.Cells(5, (1 + (n * 3))) = "a0"
        sheetGraph.Cells(6, (1 + (n * 3))) = "a1"
        sheetGraph.Cells(7, (1 + (n * 3))) = "a2"
        sheetGraph.Cells(8, (1 + (n * 3))) = "a3"
        sheetGraph.Cells(9, (1 + (n * 3))) = "chi^2"
        
        sheetGraph.Cells(10, (1 + (n * 3))) = Cells(10, 2 - jc).Value
        sheetGraph.Cells(10, (2 + (n * 3))) = "Pre-edge"
        sheetGraph.Cells(10, (3 + (n * 3))) = "Post-edge"
        
'        Range(Cells(1, (1 + (n * 3))), Cells(1, (1 + (n * 3)))).Interior.ColorIndex = 48
        Range(Cells(1, (2 + (n * 3))), Cells(1, (3 + (n * 3)))).Interior.ColorIndex = 15
        Range(Cells(2, (1 + (n * 3))), Cells(3, (1 + (n * 3)))).Interior.ColorIndex = 14
        Range(Cells(2, (2 + (n * 3))), Cells(3, (2 + (n * 3)))).Interior.ColorIndex = 42
        Range(Cells(2, (3 + (n * 3))), Cells(3, (3 + (n * 3)))).Interior.ColorIndex = 8
'        Range(Cells(4, (1 + (n * 3))), Cells(4, (1 + (n * 3)))).Interior.ColorIndex = 48
        Range(Cells(4, (2 + (n * 3))), Cells(4, (3 + (n * 3)))).Interior.ColorIndex = 15
        Range(Cells(5, (1 + (n * 3))), Cells(8, (1 + (n * 3)))).Interior.ColorIndex = 45
        Range(Cells(5, (2 + (n * 3))), Cells(8, (2 + (n * 3)))).Interior.ColorIndex = 44
        Range(Cells(5, (3 + (n * 3))), Cells(8, (3 + (n * 3)))).Interior.ColorIndex = 36
        Range(Cells(9, (1 + (n * 3))), Cells(9, (1 + (n * 3)))).Interior.ColorIndex = 7
        Range(Cells(9, (2 + (n * 3))), Cells(9, (3 + (n * 3)))).Interior.ColorIndex = 38
        
        If strNorm = "extr" Or Cells(1, 5).Value = "Baseline" Then
            sheetGraph.Cells(1, (2 + (n * 3))) = "Baseline"
            sheetGraph.Cells(1, (3 + (n * 3))) = "Cutoff"
            
            sheetGraph.Cells(10, (2 + (n * 3))) = "Baseline"
            sheetGraph.Cells(10, (3 + (n * 3))) = "Cutoff"
            
            sheetGraph.Cells(1, (9 + (n * 3))) = "Baseline"
            sheetGraph.Cells(1, (10 + (n * 3))) = "Cutoff"
            sheetGraph.Cells(2, (8 + (n * 3))) = "a0"
            sheetGraph.Cells(3, (8 + (n * 3))) = "a1"
            sheetGraph.Cells(4, (8 + (n * 3))) = "Onset"
            sheetGraph.Cells(4, (10 + (n * 3))) = "eV"
            
            Range(Cells(1, (9 + (n * 3))), Cells(1, (10 + (n * 3)))).Interior.ColorIndex = 44
            Range(Cells(2, (9 + (n * 3))), Cells(3, (10 + (n * 3)))).Interior.ColorIndex = 27
            Range(Cells(2, (8 + (n * 3))), Cells(3, (8 + (n * 3)))).Interior.ColorIndex = 44
            Range(Cells(4, (8 + (n * 3))), Cells(4, (8 + (n * 3)))).Interior.ColorIndex = 38
            Range(Cells(4, (9 + (n * 3))), Cells(4, (10 + (n * 3)))).Interior.ColorIndex = 39
            
            Cells(2, (9 + (n * 3))).FormulaR1C1 = "=R11C5 - R[1]C * R11C4"
            Cells(2, (10 + (n * 3))).FormulaR1C1 = "=R11C6 - R[1]C * R11C4"
            Cells(3, (9 + (n * 3))).FormulaR1C1 = "=(R11C5 - R" & (10 + numData) & "C5)/(R11C4 - R" & (10 + numData) & "C4)"
            Cells(3, (10 + (n * 3))).FormulaR1C1 = "=(R11C6 - R" & (10 + numData) & "C6)/(R11C4 - R" & (10 + numData) & "C4)"
            Cells(4, (9 + (n * 3))).FormulaR1C1 = "=(R[-2]C[1] - R[-2]C)/(R[-1]C - R[-1]C[1])"
        End If
        
        imax = numData + 10
        
        Cells(11, (1 + (n * 3))).FormulaR1C1 = "=R[" & (imax - 1) & "]C[" & (-2 - jc) & "]"
        Cells(11, (2 + (n * 3))).FormulaR1C1 = "=(R5C5+R6C5*R[" & (imax - 1) & "]C[-1]+R7C5*(R[" & (imax - 1) & "]C[-1]^2)+R8C5*(R[" & (imax - 1) & "]C[-1]^3)-R9C2)*R9C3"
        Cells(11, (3 + (n * 3))).FormulaR1C1 = "=(R5C6+R6C6*R[" & (imax - 1) & "]C[-2]+R7C6*(R[" & (imax - 1) & "]C[-2]^2)+R8C6*(R[" & (imax - 1) & "]C[-2]^3)-R9C2)*R9C3"
        Cells(11, (4 + (n * 3))).FormulaR1C1 = "=R[" & (imax - 1) & "]C1"
        If jc = 0 Then
            Cells(11, (5 + (n * 3))).FormulaR1C1 = "=RC4"
        End If
        Cells(11, (6 + (n * 3) - jc)).FormulaR1C1 = "=(R[" & (imax - 1) & "]C[-6] - RC5)/(RC6 - RC5)"
        Range(Cells(11, (1 + (n * 3))), Cells(10 + numData, (6 + (n * 3)))).FillDown
        
        Cells(10 + (imax), (1 + (n * 3))).FormulaR1C1 = "= (2 * R[-" & (imax - 1) & "]C - (R11C + R" & (10 + numData) & "C))/(R" & (10 + numData) & "C - R11C)"
        Cells(10 + (imax), (2 + (n * 3))).FormulaR1C1 = "= (RC" & (3 - jc) & " - R[-" & (imax - 1) & "]C)^2/RC" & (3 - jc) & ""
        Cells(10 + (imax), (3 + (n * 3))).FormulaR1C1 = "= (RC" & (3 - jc) & " - R[-" & (imax - 1) & "]C)^2/RC" & (3 - jc) & ""
        Range(Cells(10 + (imax), (1 + (n * 3))), Cells((2 * imax) - 1, (3 + (n * 3)))).FillDown
        
        For q = 0 To 1
            Call SolverSetupEF
            SolverOk SetCell:=Cells(9, 2 + q + (n * 3)), MaxMinVal:=2, ValueOf:="0", ByChange:=Range(Cells(5, 2 + q + (n * 3)), Cells(8, 2 + q + (n * 3)))
            For p = 0 To 3
                If Cells(5 + p, 2 + q + (n * 3)).Font.Bold = "True" Then
                    SolverAdd CellRef:=Cells(5 + p, 2 + q + (n * 3)), Relation:=2, FormulaText:=Cells(5 + p, 2 + q + (n * 3))
                End If
            Next
            SolverSolve UserFinish:=True
            Call ScreenOff
            SolverFinish KeepFinal:=1
            Call ScreenOff
        Next

        If LCase(Cells(10, 1).Value) = "pe" Then
            strl(1) = "Pe"
            strl(2) = "Ab"
            strl(3) = "De"
        Else
            strl(1) = "Ke"
            strl(2) = "Be"
            strl(3) = "In"
        End If
        
        If mid$(LCase(strNorm), 1, 4) = "norm" Then
            strTest = strSheetDataName + "_norm"
        ElseIf mid$(LCase(strNorm), 1, 4) = "edge" Then
            strTest = strSheetDataName + "_edge"
        ElseIf mid$(LCase(strNorm), 1, 4) = "extr" Then
            strTest = strSheetDataName + "_extr"
        Else
            strTest = strSheetDataName + "_diff"
        End If
        
        Cells(1, (5 + (n * 3))).Value = strTest
        Cells(8 + (imax), (5 + (n * 3))).Value = strTest
        Cells(9 + (imax), (4 + (n * 3))).Value = strl(1) + strTest
        Cells(9 + (imax), (5 + (n * 3))).Value = strl(2) + strTest
        Cells(9 + (imax), (6 + (n * 3))).Value = strl(3) + strTest
        
        Cells(8 + (imax), (2 + (n * 3))).Value = strTest & "s"
        Cells(9 + (imax), (1 + (n * 3))).Value = "norm_" + strl(1) + strTest & "s"
        Cells(9 + (imax), (2 + (n * 3))).Value = "chi^2Pre" + strTest
        Cells(9 + (imax), (3 + (n * 3))).Value = "chi^2Post" + strTest
        
        If LCase(Cells(10, 1).Value) = "pe" Then
            Cells(2, ((4 + (n * 3)))).Value = UCase(strl(1)) & " shifts"
            Cells(2, ((5 + (n * 3)))).Value = 0
            Cells(2, ((6 + (n * 3)))).Value = "eV"
            Cells(5, ((4 + (n * 3)))).Value = "Start " & UCase(strl(1))
            Cells(6, ((4 + (n * 3)))).Value = "End " & UCase(strl(1))
            Cells(7, ((4 + (n * 3)))).Value = "Step " & UCase(strl(1))
            Cells(5, ((5 + (n * 3)))).Value = Cells(11, 7).Value
            Cells(6, ((5 + (n * 3)))).Value = Cells(10 + numData, 7).Value
        Else
            Cells(2, ((4 + (n * 3)))).Value = UCase(strl(2)) & " shifts"
            Cells(2, ((5 + (n * 3)))).Value = 0
            Cells(2, ((6 + (n * 3)))).Value = "eV"
            Cells(5, ((4 + (n * 3)))).Value = "Start " & UCase(strl(2))
            Cells(6, ((4 + (n * 3)))).Value = "End " & UCase(strl(2))
            Cells(7, ((4 + (n * 3)))).Value = "Step " & UCase(strl(2))
            Cells(5, ((5 + (n * 3)))).Value = Cells(11, 8).Value
            Cells(6, ((5 + (n * 3)))).Value = Cells(10 + numData, 8).Value
        End If
        
        Cells(7, ((5 + (n * 3)))).Value = Cells(12, 7).Value - Cells(11, 7).Value
        Range(Cells(5, 9), Cells(7, 9)) = "eV"

        Cells(9, ((4 + (n * 3)))).Value = "Offset/multp"
        Cells(9, ((5 + (n * 3)))).Value = off
        Cells(9, ((6 + (n * 3)))).Value = multi
        Cells(10, ((4 + (n * 3)))).Value = strl(1)
        Cells(10, ((5 + (n * 3)))).Value = strl(2)
        Cells(10, ((6 + (n * 3)))).Value = strl(3)
        
        Range(Cells(5, (4 + (n * 3))), Cells(7, (4 + (n * 3)))).Interior.ColorIndex = 41
        Range(Cells(5, (5 + (n * 3))), Cells(7, (6 + (n * 3)))).Interior.ColorIndex = 37
        Range(Cells(2, (4 + (n * 3))), Cells(2, (4 + (n * 3)))).Interior.ColorIndex = 3
        Range(Cells(2, (5 + (n * 3))), Cells(2, (6 + (n * 3)))).Interior.ColorIndex = 38
        Range(Cells(9, (4 + (n * 3))), Cells(9, ((4 + (n * 3))))).Interior.ColorIndex = 43
        Range(Cells(9, (5 + (n * 3))), Cells(9, ((6 + (n * 3))))).Interior.ColorIndex = 35
    
        If LCase(Cells(10, 1).Value) = "pe" Then
            Cells(10 + (imax), (4 + (n * 3))).FormulaR1C1 = "=R2C[1] + R[-" & (imax - 1) & "]C"
            Cells(10 + (imax), (5 + (n * 3))).FormulaR1C1 = "= (R[-" & (imax - 1) & "]C - R9C)*R9C[1]"
            Cells(10 + (imax), (6 + (n * 3))).FormulaR1C1 = "= (R[-" & (imax - 1) & "]C)*R9C"
            Range(Cells(10 + (imax), (4 + (n * 3))), Cells((2 * imax) - 1, (6 + (n * 3)))).FillDown
        Else
            Cells(10 + (imax), (4 + (n * 3))).FormulaR1C1 = "=R2C[1] + R[-" & (imax - 1) & "]C"
            Cells(10 + (imax), (5 + (n * 3))).FormulaR1C1 = "=R2C + R[-" & (imax - 1) & "]C"
            Cells(10 + (imax), (6 + (n * 3))).FormulaR1C1 = "= (R[-" & (imax - 1) & "]C - R9C[-1])*R9C"
            Range(Cells(10 + (imax), (4 + (n * 3))), Cells((2 * imax) - 1, (6 + (n * 3)))).FillDown
        End If
        
        Set dataKeGraph = Range(Cells(11, (4 + (n * 3))), Cells(10 + numData, (4 + (n * 3))))
        
        ActiveSheet.ChartObjects(1).Activate
        For j = ActiveChart.SeriesCollection.Count To 2 Step -1
            ActiveChart.SeriesCollection(j).Delete
        Next
        
        p = ActiveChart.SeriesCollection.Count
        ActiveChart.SeriesCollection.NewSeries
        With ActiveChart.SeriesCollection(p + n + 0)
            .ChartType = xlXYScatterLinesNoMarkers
            .Name = Cells(10, 5).Value
            .XValues = dataKeGraph.Offset(0, -3)
            .Values = dataKeGraph.Offset(0, -2)
            .Border.ColorIndex = 50
            .Format.Line.DashStyle = msoLineSysDash
            .Format.Line.Weight = 1
        End With
        
        ActiveChart.SeriesCollection.NewSeries
        With ActiveChart.SeriesCollection(p + n + 1)
            .ChartType = xlXYScatterLinesNoMarkers
            .Name = Cells(10, 6).Value
            .XValues = dataKeGraph.Offset(0, -3)
            .Values = dataKeGraph.Offset(0, -1)
            .Border.ColorIndex = 54
            .Format.Line.DashStyle = msoLineSysDash
            .Format.Line.Weight = 1
        End With
        
        If sheetGraph.Cells(1, (2 + (n * 3))) <> "Baseline" Then
            ActiveChart.SeriesCollection.NewSeries
            With ActiveChart.SeriesCollection(p + n + 2)
                .ChartType = xlXYScatterLinesNoMarkers
                .Name = Cells(1, 5 + (n * 3)).Value
                .XValues = dataKeGraph.Offset(imax - 1, 1 - jc)
                .Values = dataKeGraph.Offset(imax - 1, 2 - jc)
                .Border.ColorIndex = 45
                .AxisGroup = xlSecondary
                .Format.Line.Weight = 1
            End With

            If jc = 0 Then
                With ActiveChart
                    .HasAxis(xlCategory, xlSecondary) = True
                    With .Axes(xlCategory, xlSecondary)
                        .ReversePlotOrder = True
                        .Crosses = xlMinimum
                    End With
                End With
            End If
                
            With ActiveChart
                .HasAxis(xlCategory, xlSecondary) = False
                With .Axes(xlValue, xlPrimary)
                    .HasMajorGridlines = False
                End With
                With .Axes(xlValue, xlSecondary)
                    .HasMajorGridlines = True
                    .MajorGridlines.Border.LineStyle = xlDot
                End With
            End With
        Else
            With ActiveChart.SeriesCollection(1)
                .Border.LineStyle = xlLineStyleNone

                With .Format.Fill
'                    .BackColor.RGB = RGB(68, 114, 194)
'                    .ForeColor.RGB = RGB(218, 227, 243)
                    .Solid
                    .Visible = True
                    .Transparency = 0.5
                End With
                .MarkerStyle = 8 'round points
                .MarkerSize = 6 'size of the points
                .MarkerForegroundColor = RGB(68, 114, 194) 'Border colour of the points
                .MarkerBackgroundColor = RGB(218, 227, 243) 'Colour of the points themselves
            End With
        End If

        Range(Cells(10, (4 + (n * 3))), Cells(10, ((4 + (n * 3))))).Interior.ColorIndex = 45
        Range(Cells(9 + (imax), (4 + (n * 3))), Cells(9 + (imax), ((4 + (n * 3))))).Interior.ColorIndex = 45
        Range(Cells(10, (2 + (n * 3))), Cells(10, ((2 + (n * 3))))).Interior.ColorIndex = 50
        Range(Cells(9 + (imax), (2 + (n * 3))), Cells(9 + (imax), ((2 + (n * 3))))).Interior.ColorIndex = 50
        Range(Cells(10, (3 + (n * 3))), Cells(10, ((3 + (n * 3))))).Interior.ColorIndex = 54
        Range(Cells(9 + (imax), (3 + (n * 3))), Cells(9 + (imax), ((3 + (n * 3))))).Interior.ColorIndex = 54

        Range(Cells(10, (5 + (n * 3))), Cells(10, ((5 + (n * 3))))).Interior.ColorIndex = 45
        Range(Cells(9 + (imax), (5 + (n * 3))), Cells(9 + (imax), ((5 + (n * 3))))).Interior.ColorIndex = 45

        For Each myChartOBJ In ActiveSheet.ChartObjects
            With myChartOBJ
                .Top = 150 + numCharts * (500 / windowSize)
            End With
            numCharts = numCharts + 1
        Next
        
        sheetGraph.Range(Cells(11 + numData + 8, (5 - jc + (n * 3))), Cells(11 + (numData * 2) + 8, (6 - jc + (n * 3)))).Copy
        sheetAna.Cells(1, 1 + ((n - 1) * 2)).PasteSpecial Paste:=xlValues
        If strl(1) = "Pe" Then
            sheetAna.Cells(1, 1).Value = "PE/eV"
        Else
            sheetAna.Cells(1, 1).Value = "BE/eV"
        End If
        
        sheetGraph.Activate
    End If
    
    Cells(1, 1).Select
    Application.CutCopyMode = False
    strErr = "end"
End Sub

Sub CombineLegend() ' no k is used because from GetCompare Sub
    Dim spr As String, strSheetSampleName As String, strSheetTargetName As String, strSeriesName As String
    Dim sheetSample As Worksheet, sheetTarget As Worksheet, icur As Integer, kcur As Integer
    
    If mid$(Results, 1, 1) = "n" Then
        icur = CInt(mid$(Results, 2, Len(Results) - InStr(1, Results, "c"))) ' number of comp in each comp
        kcur = CInt(mid$(Results, InStr(1, Results, "c") + 1, Len(Results) - InStr(1, Results, "c")))            ' position of comp from 0
        Results = vbNullString
    Else
        icur = -1
        kcur = -1
    End If

    If Cells(40, para + 9).Value = "Ver." Then        ' check para is the same as that in the file analyzed previously
    Else
        For n = 1 To 1000
            If StrComp(Cells(40, n + 9).Value, "Ver.", 1) = 0 Then
                Exit For
            ElseIf n = 1000 Then
                MsgBox "Graph sheet has no parameters to be referenced."
                End
            End If
        Next
        para = n
    End If
        
    spr = ": "
    strSheetTargetName = ActiveSheet.Name
    strSheetSampleName = "samples"
    
    Set sheetTarget = Worksheets(strSheetTargetName)
    ncomp = sheetTarget.Cells(45, para + 10).Value
    
    If ncomp >= 0 Then
        If ExistSheet(strSheetSampleName) = False Then
            Worksheets.Add().Name = strSheetSampleName
            Set sheetSample = Worksheets(strSheetSampleName)
            Cells(1, 1).Value = "No."
            Cells(1, 2).Value = "Name"
            Cells(1, 3).Value = "Sep."
            Cells(1, 4).Value = "File name"

            For n = 0 To ncomp
                Cells(2 + n, 1).Value = n + 1
                If n > 0 And InStr(1, sheetTarget.Cells(1, 2 + n * 3), spr) > 0 Then
                    Cells(2 + n, 2).Value = mid$(sheetTarget.Cells(1, 2 + n * 3).Value, 1, InStr(1, sheetTarget.Cells(1, 2 + n * 3).Value, spr) - 1)
                    Cells(2 + n, 4).Value = mid$(sheetTarget.Cells(1, 2 + n * 3).Value, InStr(1, sheetTarget.Cells(1, 2 + n * 3).Value, spr) + Len(spr), Len(sheetTarget.Cells(1, 2 + n * 3).Value))
                ElseIf n = 0 Then
                    sheetTarget.Activate
                    If ActiveSheet.ChartObjects.Count > 0 Then
                        ActiveSheet.ChartObjects(1).Activate
                        strSeriesName = ActiveChart.SeriesCollection(1).Name
                        If InStr(1, ActiveChart.SeriesCollection(1).Name, spr) > 0 Then
                            sheetSample.Activate
                            Cells(2 + n, 2).Value = mid$(strSeriesName, 1, InStr(1, strSeriesName, spr) - 1)
                            Cells(2 + n, 4).Value = mid$(strSeriesName, InStr(1, strSeriesName, spr) + Len(spr), Len(strSeriesName))
                        Else
                            sheetSample.Activate
                            Cells(2 + n, 2).Value = "no." & n + 1
                            Cells(2 + n, 4).Value = strSeriesName
                        End If
                    End If
                Else
                    Cells(2 + n, 2).Value = "no." & n + 1
                    Cells(2 + n, 4).Value = sheetTarget.Cells(1, 2 + n * 3).Value
                End If
                Cells(2 + n, 3).Value = spr
            Next
            Cells(2, 2).Select
        Else
            Set sheetSample = Worksheets(strSheetSampleName)
            sheetSample.Activate

            If ncomp + 2 > sheetSample.UsedRange.Rows.Count Then
                For n = sheetSample.UsedRange.Rows.Count - 1 To ncomp
                    Cells(2 + n, 1).Value = n + 1
                    Cells(2 + n, 2).Value = "no." & n + 1
                    Cells(2 + n, 3).Value = spr
                    Cells(2 + n, 4).Value = sheetTarget.Cells(1, 2 + n * 3).Value
                Next
            ElseIf kcur >= 0 And kcur + 3 < sheetSample.UsedRange.Rows.Count Then
                For n = kcur + 1 To icur   ' comp in the middle until number of comp (icur) from kcur
                    Cells(2 + n, 1).Value = n + 1
                    Cells(2 + n, 2).Value = "no." & n + 1
                    Cells(2 + n, 3).Value = spr
                    Cells(2 + n, 4).Value = sheetTarget.Cells(1, 2 + n * 3).Value
                Next
            End If
        End If
        
        Set sheetSample = Worksheets(strSheetSampleName)
        sheetTarget.Activate
                
        If ncomp > 0 Then
            For n = 0 To ncomp - 1
                sheetTarget.Cells(1, 5 + n * 3) = sheetSample.Cells(n + 3, 2).Value & spr & sheetSample.Cells(n + 3, 4).Value
            Next
        End If
        
        If ActiveSheet.ChartObjects.Count > 0 Then
            For n = 0 To ActiveSheet.ChartObjects.Count - 1
                ActiveSheet.ChartObjects(1 + n).Activate
                With ActiveChart.SeriesCollection(1)
                    .Name = sheetSample.Cells(2, 2).Value & spr & sheetSample.Cells(2, 4).Value
                End With
            Next
        End If
    End If
    
    sheetTarget.Activate
    If mid$(strSheetGraphName, 1, 6) = "Graph_" Then
        Cells(1, 1).Value = "Grating"
    Else
        Cells(1, 1).Value = vbNullString
    End If
    Cells(1, 1).Select
End Sub

Sub descriptGConv()
    For k = 1 To (endR - startR + 1)
        Cells(startR, 100 + k).FormulaR1C1 = "=RC3 * Exp(-(1/2)*((RC1-R" & (startR + k - 1) & "C1)/(R6C5/2.35))^2)" ' CV
        Range(Cells(startR, 100 + k), Cells(endR, 100 + k)).FillDown
        Cells(startR + k - 1, 100).FormulaR1C1 = "=Sum(R" & (startR) & "C" & (100 + k) & ":R" & (endR) & "C" & (100 + k) & ")"
    Next k
End Sub

Function DebugAll_OpenTarget(ByVal fullPath As String, ByVal wbName As String) As Boolean
' v9.07: opens one debugAll target and returns False if it cannot be opened
' (a corrupted or unreadable workbook), so debugAll can skip it and list it in
' its end-of-batch message instead of stopping on a runtime error part-way.
' Kept in its own Function so this error trap cannot disturb debugAll's own
' On Error state. Alerts are off during the open so Excel does not stop the
' batch with its "found a problem with some content / repair?" prompt.
    Dim nBefore As Long, alertsBefore As Boolean
    nBefore = Workbooks.Count
    alertsBefore = Application.DisplayAlerts
    Application.DisplayAlerts = False
    On Error Resume Next
    Workbooks.Open fullPath
    On Error GoTo 0
    If WorkbookOpen(wbName) Then
        ' A workbook saved with a hidden window (as older "comp" runs left
        ' them) opens hidden and cannot become ActiveWorkbook - show it first.
        Dim w As Window
        Dim wasHidden As Boolean, suBefore As Boolean
        For Each w In Workbooks(wbName).Windows
            If Not w.Visible Then wasHidden = True
            w.Visible = True
        Next w
        If wasHidden Then
            ' Repair it on disk now: save with the screen updating, because the
            ' visible state is not reliably stored by a save made while
            ' debugAll's batch lock has ScreenUpdating off.
            suBefore = Application.ScreenUpdating
            Application.ScreenUpdating = True
            On Error Resume Next
            Workbooks(wbName).Save
            On Error GoTo 0
            Application.ScreenUpdating = suBefore
        End If
        Workbooks(wbName).Activate
        DebugAll_OpenTarget = True
    ElseIf Workbooks.Count > nBefore Then
        ' Excel opened something other than the target (e.g. a repaired copy
        ' under a different name) - close it unsaved, the target is skipped.
        Workbooks(Workbooks.Count).Close SaveChanges:=False
    End If
    Application.DisplayAlerts = alertsBefore
End Function

Sub debugAll()      ' multiple file analysis in sequence
    Dim be4all() As Variant, am4all() As Variant, fw4all() As Variant, wbX As String, shgX As Worksheet, shfX As Worksheet, strSheetDataNameX As String, numpeakX As Integer, numDataO As Integer, numDataV As Integer
    Dim Target As Variant, C1 As Variant, C2 As Variant, OpenFileName As Variant, debugMode As String, seriesnum As Integer, SourceRangeColor1 As Long, rng As Range, strNorm As String, showError As String
    Dim debugcp As Integer, shf As Worksheet, strTest As String, ElemXbef As String, ElemT As String, AElist As String, AElist1 As String, AElist2 As String
    Dim strElem() As String, AESlist As String
    
    ' Was Mac-only ("Then backSlash = ""/"""), leaving backSlash at its
    ' uninitialized "" on Windows whenever debugAll is the first macro run in
    ' the session (the normal way to kick off a batch) - or whenever a prior
    ' bare `End` statement elsewhere in this codebase has reset all module
    ' variables since CLAM2 last set it. With backSlash = "", the very first
    ' file in the loop hits InStrRev(target, backSlash) below, which returns
    ' Len(target)+1 for an empty search string, driving Mid$'s length
    ' argument negative - an immediate runtime error, before any per-file
    ' logic runs. That crashes batch processing identically for every file
    ' format, on the very first file, which is why the whole batch appeared
    ' to never start regardless of what files were selected.
    If Application.OperatingSystem Like "*Mac*" Then
        backSlash = "/"
    Else
        backSlash = "\"
    End If
    AElist1 = "H,He,Li,Be,B,C,N,O,F,Ne,Na,Mg,Al,Si,P,S,Cl,Ar,K,Ca,Sc,Ti,V,Cr,Mn,Fe,Co,Ni,Cu,Zn,Ga,Ge,As,Se,Br,Kr,Rb,Sr,Y,Zr,Nb,Mo,Tc,Ru,Rh,Pd,Ag,Cd,In,Sn,Sb,Te,I,Xe,Cs,Ba,La"
    AElist2 = "Ce,Pr,Nd,Pm,Sm,Eu,Gd,Tb,Dy,Ho,Er,Tm,Yb,Lu,Hf,Ta,W,Re,Os,Ir,Pt,Au,Hg,Tl,Pb,Bi,Po,At,Rn,Fr,Ra,Ac,Th,Pa,U,Np,Pu,Am,Cm"
    AElist = AElist1 & "," & AElist2
    
    AESlist = "KLL,LMM,MNN,NOO,KVV,LVV,MVV,NVV,OVV"
    showError = vbNullString
    
    If mid$(testMacro, 1, 5) = "debug" Then
        modex = -1
        If testMacro = "debugGraph" Then
            debugMode = "debugGraph"
        ElseIf testMacro = "debugGraphn" Then
            debugMode = "debugGraphn"
        ElseIf testMacro = "debugFit" Then
            debugMode = "debugFit"
        ElseIf testMacro = "debugShift" Then
            debugMode = "debugShift"
        ElseIf testMacro = "debugPara" Then
            debugMode = "debugPara"
            modex = -2
        ElseIf testMacro = "debugCopy" Then ' fit the spectrum based on the fitted sheet
            debugMode = "debugCopy"
            modex = -3
        ElseIf testMacro = "debugVamas" Then
            debugMode = "vamas"
            modex = 5
        End If
    Else
        modex = 1
    End If
    
    strErrX = ""
    
    If modex <= -2 Or modex = 5 Then
        If backSlash = "/" Then
            OpenFileName = Select_File_Or_Files_Mac("xlsx")
            Call ScreenOff
            ' Restored (see the matching comment on the "spevgdtxt" picker
            ' below in this same Sub for the full explanation): a prior
            ' session stopped calling grantFileAccess on the raw selection,
            ' reasoning the AppleScript picker's own "choose file" already
            ' grants Excel's Workbooks.Open sufficient sandbox access. It does
            ' not - "choose file" only returns a path string, it never creates
            ' the sandbox-scoped bookmark Workbooks.Open actually relies on -
            ' so every selected file silently failed to open with no dialog
            ' and no error. Unconditional grantFileAccess(OpenFileName) here
            ' matches v853, the last confirmed-working baseline.
            grantFileAccess (OpenFileName)
            Dim grantTargets As Variant
            grantTargets = GetGrantTargets(OpenFileName)
            If IsArray(grantTargets) Then grantFileAccess (grantTargets)
        Else
            If mid$(ActiveWorkbook.Path, 1, 1) <> "\" Then
                ChDrive mid$(ActiveWorkbook.Path, 1, 1)
                ChDir ActiveWorkbook.Path
            End If
            OpenFileName = Application.GetOpenFilename(FileFilter:="Excel Files (*.xlsx), *.xlsx", Title:="Please select a file", MultiSelect:=True)
            Call ScreenOff
        End If
    Else
        If backSlash = "/" Then
            OpenFileName = Select_File_Or_Files_Mac("spevgdtxt")
            Call ScreenOff
            ' A prior session stopped calling grantFileAccess on the raw
            ' OpenFileName selection here, reasoning that Select_File_Or_Files_Mac's
            ' own AppleScript "choose file" picker already grants this session
            ' transient access sufficient for Workbooks.Open, so a second call
            ' was pure redundancy - and that the "additional selection
            ' dialogue" users kept hitting right after choosing files was just
            ' that redundant repeat. That reasoning was wrong: AppleScript's
            ' "choose file" panel only returns a path string - it does not
            ' itself create a sandbox-scoped bookmark Excel's own
            ' Workbooks.Open can rely on. Without this call, every selected
            ' .txt/.csv/.xlsx file failed to open with no dialog and no error
            ' (Workbooks.Open simply couldn't read it), which is why v853 -
            ' the last confirmed-working baseline for debugAll batches of
            ' csv/xlsx/txt - calls grantFileAccess(OpenFileName)
            ' unconditionally right here, on every run, before opening
            ' anything. Restored that exactly. The second dialog this
            ' reintroduces is that same necessary sandbox grant, not a
            ' redundant repeat of the picker.
            grantFileAccess (OpenFileName)
            ' .spe/.vgd/.vms/.iso ALSO get a supplementary grant on their
            ' parent folder (GetGrantTargets/GetUniqueParentFolders), since
            ' their own file-reading code uses low-level VBA
            ' `Open ... For Binary`/`Open ... For Input` outside Excel's
            ' normal document-opening entitlements, and macOS's Grant Access
            ' panel may not let those unregistered file types be selected
            ' directly by their own exact path.
            grantTargets = GetGrantTargets(OpenFileName)
            If IsArray(grantTargets) Then grantFileAccess (grantTargets)
        Else
            If modex <= -1 Then
                 If mid$(ActiveWorkbook.Path, 1, 1) <> "\" Then
                    ChDrive mid$(ActiveWorkbook.Path, 1, 1)
                    ChDir ActiveWorkbook.Path
                End If
            End If
            ' .vms/.iso are MultiPak's native VAMAS export extensions - the
            ' content is identical to a plain VAMAS .txt file (TargetData-
            ' Analysis's own "For j = 1 To 5 ... VAMAS" content check already
            ' dispatches any such file to LoadVAMAS regardless of extension),
            ' so no new parsing Sub is needed, only picker support.
            ' Was missing ".xlsx" entirely, and listed every extension as its
            ' own SEPARATE filter-dropdown entry with no combined entry - on
            ' Windows, Explorer's Open dialog only shows files matching
            ' whichever ONE entry is currently selected in that dropdown
            ' (defaulting to the first, "Text Files"), so selecting mixed
            ' formats (e.g. .txt together with .csv or .xlsx) in one pass
            ' required manually switching the dropdown for each type in turn -
            ' easy to mistake for "the dialogue popped up again". Leading
            ' "All Supported Files" entry (selected by default) shows every
            ' recognized extension at once; the per-type entries remain
            ' after it for a narrower view if wanted.
            ' v9.07: Excel string arguments are limited to 255 characters - the
            ' previous 366-character filter made GetOpenFilename return False
            ' without ever showing the dialog. Keep this string under 255.
            OpenFileName = Application.GetOpenFilename(FileFilter:="All Supported, *.txt;*.xlsx;*.csv;*.spe;*.vgd;*.vms;*.iso;*.xy, Text (*.txt), *.txt, Excel (*.xlsx), *.xlsx, CSV (*.csv), *.csv, SPE/VGD (*.spe;*.vgd), *.spe;*.vgd, VAMAS (*.vms;*.iso), *.vms;*.iso, XY (*.xy), *.xy", Title:="Please select a file", MultiSelect:=True)
            Call ScreenOff
        End If
    End If

    ' Application.GetOpenFilename with MultiSelect:=True is documented to
    ' return an array of paths - but on some Excel builds/locales, when the
    ' user selects exactly ONE file, it returns a plain String instead of a
    ' 1-element array (a long-known VBA quirk, distinct from the Mac picker
    ' issue fixed separately in Select_File_Or_Files_Mac). Without this
    ' normalization, IsArray(OpenFileName) is False in that single-file case,
    ' so debugAll silently exits right here - before opening any file, before
    ' any dialog, before CLAM2 ever runs - even though the picker appeared and
    ' a file was chosen. This is why the whole batch looked like "nothing
    ' happens" on Windows specifically when only one file was picked.
    If TypeName(OpenFileName) = "String" Then OpenFileName = Array(OpenFileName)

    If IsArray(OpenFileName) Then
        ' IsArray can be True for a genuinely EMPTY array (UBound < 0) - this
        ' happens on Mac when Select_File_Or_Files_Mac's AppleScript "choose
        ' file ... with multiple selections allowed" returns a result that
        ' doesn't survive the repeat-loop/Split round trip as a populated
        ' list (e.g. a single selection that AppleScript hands back in a
        ' shape the repeat loop silently produces zero entries for). In that
        ' case "For Each target In OpenFileName" below has ZERO files to
        ' iterate over, so nothing happens afterward - indistinguishable from
        ' every other kind of silent stop in this codebase without this
        ' explicit check (matching the fix applied in LoadCLAMv901_adv.vb).
        If UBound(OpenFileName) < 0 Then
            MsgBox "debugAll stopped: the file picker reported success but handed back an EMPTY file list (0 files)." & vbCrLf & "Try selecting the file(s) again; if this keeps happening, it points to Select_File_Or_Files_Mac's AppleScript picker on this Mac/Excel build.", vbExclamation, "debugAll: empty file list"
            Call ScreenOff
            Call RestoreAppState: Exit Sub
        End If
    Else
        ' Application.GetOpenFilename (Windows) and Select_File_Or_Files_Mac
        ' both return Boolean False here when the user cancels the file-open
        ' dialog, OR when they picked a file whose extension doesn't match
        ' the filter for the chosen mode (e.g. an already-formatted .xlsx
        ' test file while mode "1" only offers *.txt/*.xls/*.csv, so the
        ' file simply can't be selected there). Previously this exited the
        ' whole batch silently - no error, no message - immediately after
        ' the "Choose the code by digit" and "Input atomic elements" prompts
        ' had already been answered, making it indistinguishable from
        ' debugAll hanging or a deeper bug.
        MsgBox "debugAll stopped: no file(s) were selected." & vbCrLf & "Either the file-open dialog was cancelled, or no file matched the type expected for this mode (mode 1 only shows .txt/.xls/.csv)." & vbCrLf & "No files were processed.", vbExclamation, "debugAll: no files selected"
        Call ScreenOff
        Call RestoreAppState: Exit Sub
    End If

    If modex <= -1 Then
        wb = ActiveWorkbook.Name
        wbX = wb
        If StrComp(mid$(strSheetDataName, 1, 5), "Norm_", 1) = 0 Then
            strNorm = "Norm_"
        ElseIf StrComp(mid$(strSheetDataName, 1, 5), "Diff_", 1) = 0 Then
            strNorm = "Diff_"
        ElseIf StrComp(mid$(strSheetDataName, 1, 5), "Edge_", 1) = 0 Then
            strNorm = "Edge_"
        ElseIf StrComp(mid$(strSheetDataName, 1, 5), "Lcmb_", 1) = 0 Then
            strNorm = "Lcmb_"
        Else
            strNorm = vbNullString
        End If
        strSheetDataNameX = strSheetDataName
        Set shgX = Workbooks(wbX).Sheets("Graph_" + strSheetDataNameX)
        peX = Workbooks(wb).Sheets("Graph_" + strSheetDataName).Cells(2, 2).Value
        If debugMode = "debugFit" Or debugMode = "debugShift" Then
            Set shfX = Workbooks(wbX).Sheets("Fit_" + strSheetDataNameX)
            numpeakX = Workbooks(wb).Sheets("Fit_" + strSheetDataName).Cells(8 + sftfit2, 2).Value
        ElseIf debugMode = "debugPara" Then
            Set shfX = Workbooks(wbX).Sheets("Fit_" + strSheetDataNameX)
            C1 = Workbooks(wb).Sheets("Fit_" + strSheetDataName).Range(Cells(14 + sftfit2, 1), Cells(19 + sftfit2, 2)).Value
        ElseIf debugMode = "debugCopy" Then
            Set shfX = Workbooks(wbX).Sheets("Fit_" + strSheetDataNameX)
        End If
    ElseIf modex = 5 Then
        wbX = ActiveWorkbook.Name
        strSheetDataNameX = "Vms_" & strSheetDataName
        If ExistSheet(strSheetDataNameX) Then
            Application.DisplayAlerts = False
            Worksheets(strSheetDataNameX).Delete
            Application.DisplayAlerts = True
        End If
        Call formatVamas
        Set shfX = Workbooks(wbX).Sheets(strSheetDataNameX)
        shfX.Activate
        numDataO = shfX.UsedRange.Rows.Count
    End If
    
    If modex = -1 Then
        ElemX = Workbooks(wbX).Sheets("Graph_" + strSheetDataName).Cells(51, para + 9).Value
    ElseIf modex <= -2 Or modex = 5 Then
    ElseIf Len(ElemX) > 0 Then
        'Debug.Print ElemX, "ElemX", Len(ElemX)
    Else
        ElemX = Application.InputBox(Title:="Input atomic elements", Prompt:="Example:C,O,Co,etc ... without space!", Default:="C,O,Au", Type:=2)
        Call ScreenOff
    End If
    
    If modex <= -2 Then
    ElseIf modex = 1 Then
        ElemXbef = ElemX
        If ElemX <> "False" Then
        Else
            ' Application.InputBox returns Boolean False on Cancel/Escape, which
            ' ElemX (declared As String) silently coerces into the literal text
            ' "False" - so this branch fires whenever the "Input atomic elements"
            ' box is dismissed with Cancel/Escape instead of OK/Enter. Previously
            ' this exited the whole batch (Call GetOut: Exit Sub) with zero
            ' feedback: no error, no message, the picker and element prompts had
            ' already appeared, then debugAll just stopped - indistinguishable
            ' from a hang or a deeper bug. This MsgBox makes that exact, easy-to-
            ' hit dismissal visible instead of silent.
            MsgBox "debugAll stopped: the ""Input atomic elements"" box was cancelled (Cancel/Escape), not answered with OK." & vbCrLf & "No files were processed. Run debugAll again and click OK (even with the default text) instead of Cancel.", vbExclamation, "debugAll cancelled"
            Call ScreenOff
            Call GetOut
            Call RestoreAppState: Exit Sub
        End If
    End If

    idebug = 0
    ' Locks RestoreAppState (see there) so the per-file GetOut inside the loop
    ' below can no longer force ScreenUpdating back on between files - that was
    ' the actual remaining flicker source in batch runs (GetOut always clears
    ' testMacro right before its final RestoreAppState call, which otherwise
    ' defeats the "debug" mode check no matter what this loop sets testMacro to).
    screenLockCount = screenLockCount + 1
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    ' No Calculation=Manual here (dropped - see SheetNameAnalysis for why):
    ' Automatic is the known-working baseline for debugAll's whole batch loop.

    For Each Target In OpenFileName
        If ActiveWorkbook Is Nothing Then
        Else
            If StrComp(Target, ActiveWorkbook.FullName, 1) = 0 Or StrComp(mid$(Target, 1, Len(Target) - 4), mid$(ActiveWorkbook.FullName, 1, Len(ActiveWorkbook.FullName) - 5), 1) = 0 Then GoTo SkipOpenDebug
        End If

        strTest = mid$(Target, InStrRev(Target, backSlash) + 1, Len(Target) - InStrRev(Target, backSlash))

        ' .spe (PHI MultiPak), .vgd (Thermo Avantage), and .vms/.iso (PHI
        ' MultiPak VAMAS text export) are not Excel-openable formats -
        ' Workbooks.Open below would fail on them outright, falling back to
        ' Excel's own native file-open/converter prompt (reported as a
        ' "text file selection dialogue" appearing right after the file was
        ' already chosen in this debugAll's own picker) instead of silently
        ' importing the file. Intercept before that call and hand them to
        ' their own batch splitters instead, which create, populate, save,
        ' and close their own workbook(s) directly (SPE_ImportSplit can
        ' produce several, one per region in the file; VGD_ImportSplit and
        ' VMS_ImportSplit each produce exactly one - see VGD_ImportSplit's
        ' own header comment for why it specifically doesn't call CLAM2 the
        ' way every other path here does: a .vgd snapshot carries no photon
        ' energy, and KeBL's own energy prompt would otherwise pop up
        ' unattended once per file in a batch run).
        If InStrRev(strTest, ".") > 0 Then
            Select Case LCase$(mid$(strTest, InStrRev(strTest, ".") + 1, Len(strTest) - InStrRev(strTest, ".")))
                Case "spe"
                    Call SPE_ImportSplit(CStr(Target))
                    GoTo SkipOpenDebug
                Case "vgd"
                    Call VGD_ImportSplit(CStr(Target))
                    GoTo SkipOpenDebug
                Case "vms", "iso"
                    Call VMS_ImportSplit(CStr(Target))
                    GoTo SkipOpenDebug
                Case "xy"       ' v9.07: SPECS SpecsLab Prodigy export
                    Call XY_ImportSplit(CStr(Target))
                    GoTo SkipOpenDebug
            End Select
        End If

        If Not WorkbookOpen(strTest) Then
            If Not DebugAll_OpenTarget(CStr(target), strTest) Then
                showError = showError & strTest & ": corrupted or unreadable - not processed" & vbCrLf
                GoTo SkipOpenDebug
            End If
            ' Deliberately NOT hiding this window the way ExtractionData/
            ' ElemXPS/MaxIpCked/EachComp hide theirs after their own
            ' Workbooks.Open: in each of those, the code captures an explicit
            ' object reference to the just-opened workbook (Set wbTarget =
            ' ActiveWorkbook, etc.) BEFORE hiding, and uses that reference for
            ' everything afterward - because hiding a window Excel just
            ' activated hands ActiveWorkbook/ActiveSheet back to whichever
            ' workbook was active before (Excel can't leave "the active
            ' window" pointing at a hidden one). A prior session added the
            ' same ActiveWindow.Visible = False here too, but this whole rest
            ' of the per-file loop - every modex branch below, through the
            ' final Workbooks(ActiveWorkbook.Name).Close - relies entirely on
            ' bare Cells()/ActiveSheet/ActiveWorkbook.Name still meaning THIS
            ' target file, with no such explicit reference ever captured.
            ' Hiding the window here silently reverted Active* back to
            ' whatever workbook was active before this loop started (normally
            ' the workbook debugAll itself is running from), so every
            ' ordinary file (.txt/.csv/.xls/.xlsx, opened via this exact
            ' Workbooks.Open) got dispatched, analyzed, and closed against the
            ' WRONG workbook while the real target sat open-and-invisible
            ' with nothing done to it - matching "select a file, picker
            ' closes, then nothing happens" exactly. .spe/.vgd/.vms/.iso never
            ' hit this bug because their own import Subs (SPE_ImportSplit/
            ' VGD_ImportSplit/VMS_ImportSplit) never call Workbooks.Open or
            ' hide a window at all. Threading an explicit reference through
            ' this entire multi-hundred-line dispatch would be a much larger,
            ' riskier change than the cosmetic window-flash this was trying
            ' to fix, so this call site is left showing its window, matching
            ' the last confirmed-working baseline (v853).
        Else
            Workbooks(strTest).Activate
            Call ScreenOff
            strLabel = ActiveSheet.Name
        End If
        
        If modex = 1 Then
            ' Was empty - this Sub's own Windows/Mac pickers both list
            ' "MultiPak Files (*.csv)" as a selectable, intended format for
            ' this mode, but nothing here ever flagged a selected .csv for
            ' TargetDataAnalysis to actually dispatch it (Cells(1,2) starting
            ' with "phi" is what routes a sheet to ExportPHI). Every .csv
            ' file opened, got silently converted to .xlsx by the "1st Code
            ' to run in each Target" CLAM2 call just below, and was never
            ' actually analyzed or exported - "no reaction" with no error.
            If LCase$(mid$(strTest, InStrRev(strTest, ".") + 1)) = "csv" Then
                Cells(1, 2).Value = "phi"
            End If
        ElseIf modex = 5 Then
            If StrComp(mid$(ActiveSheet.Name, 1, 6), "Graph_", 1) = 0 Then
            Else
                strTest = vbNullString
                For p = 1 To Sheets.Count
                    If mid$(Sheets(p).Name, 1, 6) = "Graph_" And Len(Sheets(p).Name) > Len(strTest) Then
                        Worksheets(Sheets(p).Name).Activate
                        strTest = Sheets(p).Name
'                        Exit For
                    End If
                Next
            End If
            
            Cells(1, 1).Value = "vms"
        ElseIf modex = -2 Then
            Application.DisplayAlerts = False
            strSheetDataName = strNorm + mid$(Target, InStrRev(Target, backSlash) + 1, Len(Target) - InStrRev(Target, backSlash) - 5)
            Workbooks(ActiveWorkbook.Name).Sheets("Fit_" + strSheetDataName).Range(Cells(14 + sftfit2, 1), Cells(19 + sftfit2, 2)) = C1
            Workbooks(ActiveWorkbook.Name).Sheets("Fit_" + strSheetDataName).Cells(19 + sftfit2, 4) = "Corr. RSF"
            j = Workbooks(ActiveWorkbook.Name).Sheets("Fit_" + strSheetDataName).Cells(8 + sftfit2, 2).Value

            For q = 1 To j
                Cells(11 + sftfit2, (4 + q)).FormulaR1C1 = "=R15C / R14C"
                Cells(12 + sftfit2, (4 + q)).FormulaR1C1 = "=R15C / R24C"
                Cells(17 + sftfit2, 4 + q).FormulaR1C1 = "= R21C / R14C"
                Cells(18 + sftfit2, 4 + q).FormulaR1C1 = "= R21C / R24C"
                Cells(19 + sftfit2, 4 + q).FormulaR1C1 = "= (R15C101 * (1 - (0.25 * R12C)*(3 * (cos(3.14*R24C2/180))^2 - 1)) * R14C * ((R3C)^(R21C2)) * R19C2 * (((R22C2^2)/((R22C2^2)+((R3C)/(R19C2))^2))^R23C2))"
            Next
            Workbooks(ActiveWorkbook.Name).Close SaveChanges:=True
            Application.DisplayAlerts = True
            GoTo SkipOpenDebug
        ElseIf modex = -3 Then
            Application.DisplayAlerts = False
            strSheetDataName = strNorm + mid$(Target, InStrRev(Target, backSlash) + 1, Len(Target) - InStrRev(Target, backSlash) - 5)
            If Len(strSheetDataName) > 25 Then strSheetDataName = mid$(strSheetDataName, 1, 25)
            'Debug.Print strSheetDataName
            
            Set shf = Workbooks(strTest).Sheets("Fit_" + strSheetDataName)
            shf.Activate
            
            If shf.Cells(8, 101).Value = 0 Then
                shfX.Activate
                shfX.Range(Cells(11 + sftfit2, 2), Cells(12 + sftfit2, 2)).Copy
                
                shf.Activate
                shf.Paste Destination:=shf.Range(Cells(11 + sftfit2, 2), Cells(12 + sftfit2, 2))
                
                testMacro = "debug"     ' This is a trigger to run the debugAll code in sequence
                Call CLAM2              ' This is a main code. First run makes Graph, Fit, and Check sheets
                ' Code until here
    
                ' Error handling process here
                If StrComp(strErrX, "skip", 1) = 0 Then
                    Workbooks(ActiveWorkbook.Name).Close SaveChanges:=False
                    'Debug.Print "strErrX"
                    Call ReleaseBatchLock: Exit Sub
                End If
                'Error handling process end
            End If
            
            shfX.Activate
            debugcp = shfX.Cells(8 + sftfit2, 2).Value
            shfX.Range(Cells(1, 1), Cells(24 + sftfit2, 4 + debugcp)).Copy
            
            shf.Activate
            shf.Paste Destination:=shf.Range(Cells(1, 1), Cells(24 + sftfit2, 4 + debugcp))

            ' v9.08: set "# peaks before" (Cells(9,101)) to the host's count, so
            ' FitEquations keeps the copied peaks instead of overwriting the
            ' extra ones with copies of the target's last peak (name, BE, shape,
            ' Form). Also take the host's stored BG type (row 20, cols 101-103)
            ' so FitRange does not reset the fit and clear the fixed (bold) BG
            ' parameters copied from the host.
            shf.Cells(9, 101).Value = debugcp
            shf.Range(shf.Cells(20, 101), shf.Cells(20, 103)).Value = shfX.Range(shfX.Cells(20, 101), shfX.Cells(20, 103)).Value
            
            If ActiveSheet.ChartObjects.Count > 3 Then
                For q = ActiveSheet.ChartObjects.Count To 4 Step -1
                    ActiveSheet.ChartObjects(q).Delete      ' delete the chart copied from the source, no idea how to remove it!
                Next
            End If
            
            testMacro = "debug"     ' This is a trigger to run the debugAll code in sequence
            Call CLAM2              ' This is a main code. First run makes Graph, Fit, and Check sheets
            ' Code until here
            
            ' Error handling process here
            If StrComp(strErrX, "skip", 1) = 0 Then
                Workbooks(ActiveWorkbook.Name).Close SaveChanges:=False
                'Debug.Print "strErrX"
                Call ReleaseBatchLock: Exit Sub
            End If
            ' Error handling process end
            
            Workbooks(ActiveWorkbook.Name).Close SaveChanges:=True
            Application.DisplayAlerts = True
            Set shf = Nothing
            GoTo SkipOpenDebug
        End If
        
        ' 1st Code to run in each Target
        testMacro = "debug"     ' This is a trigger to run the debugAll code in sequence
        Call CLAM2              ' This is a main code. First run makes Graph, Fit, and Check sheets
        ' Code until here
        
        ' Error handling process here
        'If StrComp(strErrX, "skip", 1) = 0 Then
        '    Workbooks(ActiveWorkbook.Name).Close SaveChanges:=False
        '    Exit Sub
        'End If
        ' Error handling process end
        
        If modex = -1 Then
            testMacro = "debug"     ' This is a trigger to run the debugAll code in sequence
            sheetGraph.Activate     ' activate Graph sheet
            shgX.Activate
            
            If debugMode = "debugGraphn" Then
                Set rng = [D:D]
                numpeakX = (Application.CountA(rng) - 8) / 2
                shgX.Range(Cells(1, 4), Cells(2 * numpeakX + 19, 6)).Copy   ' C1 =
                sheetGraph.Activate
                sheetGraph.Cells(1, 4).PasteSpecial
                sheetGraph.Cells(1, 1).Value = "norm"
                sheetGraph.Cells(45, para + 10).Value = 1
                ActiveSheet.ChartObjects(1).Activate
                ActiveChart.SeriesCollection.NewSeries
                seriesnum = ActiveChart.SeriesCollection.Count
                
                With ActiveChart.SeriesCollection(seriesnum)
                    .ChartType = xlXYScatterLinesNoMarkers
                    .Name = "='" & ActiveSheet.Name & "'!R1C5"
                    .XValues = sheetGraph.Range(Cells(20 + numpeakX, 4), Cells(19 + 2 * numpeakX, 4))
                    .Values = sheetGraph.Range(Cells(20 + numpeakX, 6), Cells(19 + 2 * numpeakX, 6))
                    SourceRangeColor1 = .Border.Color
                End With
                
                With ActiveChart.Axes(xlValue)
                    .MinimumScaleIsAuto = True
                    .MaximumScaleIsAuto = True
                End With
                
                With ActiveSheet.ChartObjects(1)
                    .Top = 150
                End With
        
                Cells(1, 1).Select
            Else
                C1 = shgX.Range(Cells(1, 1), Cells(10, 3))                  ' basic parameters
                C2 = shgX.Range(Cells(46, para + 11), Cells(47, para + 11)) ' database
                sheetGraph.Activate
                sheetGraph.Range(Cells(1, 1), Cells(10, 3)) = C1
                sheetGraph.Range(Cells(46, para + 11), Cells(47, para + 11)) = C2
            End If
            
            Call CLAM2

            If StrComp(strErrX, "skip", 1) = 0 Then
                Workbooks(ActiveWorkbook.Name).Close SaveChanges:=False
                Call ReleaseBatchLock: Exit Sub
            End If
            
            If debugMode = "debugGraphn" Then
                Workbooks(ActiveWorkbook.Name).Close SaveChanges:=True
                GoTo SkipOpenDebug
            ElseIf debugMode = "debugFit" Or debugMode = "debugShift" Then
                testMacro = "debug"     ' This is a trigger to run the debugAll code in sequence
                shfX.Activate
                shfX.Range(Cells(11 + sftfit2, 2), Cells(12 + sftfit2, 2)).Copy
                
                sheetFit.Activate        ' activate fit sheet for fitting with Shirley BG
                sheetFit.Paste Destination:=sheetFit.Range(Cells(11 + sftfit2, 2), Cells(12 + sftfit2, 2))
                Call CLAM2

                If StrComp(strErrX, "skip", 1) = 0 Then
                    Workbooks(ActiveWorkbook.Name).Close SaveChanges:=False
                    Call ReleaseBatchLock: Exit Sub
                End If
                
                shfX.Activate
                C1 = shfX.Range(Cells(1, 1), Cells(19 + sftfit2, 3))
                C2 = shfX.Range(Cells(2, 103), Cells(9, 103))
                sheetFit.Activate
                sheetFit.Range(Cells(1, 1), Cells(19 + sftfit2, 3)) = C1
                sheetFit.Range(Cells(2, 103), Cells(9, 103)) = C2
                
                testMacro = "debug"     ' This is a trigger to run the debugAll code in sequence
                Call CLAM2
                
                shfX.Activate
                If debugMode = "debugShift" And idebug = 0 Then
                    ReDim Preserve be4all(j)
                    ReDim Preserve am4all(j)
                    ReDim Preserve fw4all(j)
                    For k = 0 To j - 1
                        be4all(k) = Cells(2, k + 5).Value   ' record first fitted BEs for second fit in the first file
                        am4all(k) = Cells(6, k + 5).Value
                        fw4all(k) = Cells(4, k + 5).Value
                    Next
                End If
                
                C1 = shfX.Range(Cells(1, 5), Cells(15 + sftfit2 + 4, numpeakX + 4))
                sheetFit.Activate
                sheetFit.Range(Cells(1, 5), Cells(15 + sftfit2 + 4, numpeakX + 4)) = C1
                shfX.Activate
                shfX.Range(Cells(1, 5), Cells(15 + sftfit2 + 4, numpeakX + 4)).Copy
                sheetFit.Activate
                sheetFit.Cells(1, 5).PasteSpecial (xlPasteFormats)
                Application.CutCopyMode = False
                
                testMacro = "debug"     ' This is a trigger to run the debugAll code in sequence
                
                If debugMode = "debugShift" And idebug >= 0 Then
                    For k = 0 To j - 1
                        Cells(2, 5 + k).Value = be4all(k)             ' BE: 4f7/2, 5/2
                        Cells(6, 5 + k).Value = am4all(k)             ' AM: 4f7/2, 5/2
                        Cells(4, 5 + k).Value = fw4all(k)             ' FW: 4f7/2, 5/2
                    Next
                End If
                
                Call CLAM2
                
                If debugMode = "debugShift" Then
                    For k = 0 To j - 1
                        be4all(k) = Cells(2, k + 5).Value       ' record BEs for fitting in the next openning file
                        am4all(k) = Cells(6, k + 5).Value
                        fw4all(k) = Cells(4, k + 5).Value
                    Next
                End If
                
                If StrComp(strErrX, "skip", 1) = 0 Then
                    Workbooks(ActiveWorkbook.Name).Close SaveChanges:=False
                    Call ReleaseBatchLock: Exit Sub
                End If
            End If
        ElseIf modex = 1 Then
            ' Restored to match v853 (the last confirmed-working baseline for
            ' debugAll batches of csv/xlsx): a raw MultiPak-exported .csv gets
            ' CLAM2 called a SECOND time here, re-forcing "phi" and running
            ' the whole SheetNameAnalysis/TargetDataAnalysis pass again. This
            ' post-call chain never had a modex=1 branch at all after a prior
            ' session's refactor moved the "phi" flag decision earlier (into
            ' the pre-call per-file block) and treated the second call as
            ' redundant - an unverified change to code nobody has run since,
            ' so it's restored here rather than trusted away. `target` (the
            ' loop's own full path, never mutated) is used instead of a
            ' persisted extStr, since this file's per-file block doesn't keep
            ' one around.
            If LCase$(mid$(CStr(target), InStrRev(CStr(target), ".") + 1)) = "csv" Then
                Cells(1, 2).Value = "phi"
                testMacro = "debug"     ' This is a trigger to run the debugAll code in sequence

                Call CLAM2
                ' Code until here

                ' Error handling process here
                If StrComp(strErrX, "skip", 1) = 0 Then
                    Workbooks(ActiveWorkbook.Name).Close SaveChanges:=False
                    Call ReleaseBatchLock: Exit Sub
                End If
                ' Error handling process end
            End If
        ElseIf modex = 5 Then
            sheetAna.Activate
            Set rng = sheetAna.Range(Cells(19, 1), Cells(19, 1).End(xlDown))
            numDataV = Application.CountA(rng)
            rng.Copy
            
            shfX.Activate
            shfX.Cells(numDataO, 1).PasteSpecial Paste:=xlValues
            numDataO = numDataO + numDataV - 1
            
            shfX.Cells(12, 1).Value = shfX.Cells(12, 1).Value + 1
            shfX.Cells(18, 1).Value = shfX.Cells(18, 1).Value + 1
            sheetAna.Activate
            Application.CutCopyMode = False
            Workbooks(ActiveWorkbook.Name).Save
        End If
        
        If StrComp(mid$(strErr, 1, 3), "err", 1) = 0 Then showError = showError & ActiveWorkbook.Name & ":" & mid$(strErr, 4, Len(strErr) - 3) & vbCrLf
        On Error GoTo SkipOpenDebug
        Workbooks(ActiveWorkbook.Name).Close SaveChanges:=False
SkipOpenDebug:
        idebug = idebug + 1
    Next Target

    ' Release the lock from the top of this Sub - only now is it correct for
    ' RestoreAppState to actually turn ScreenUpdating back on again.
    If screenLockCount > 0 Then screenLockCount = screenLockCount - 1
    screenHold = False
    Application.ScreenUpdating = True
    Application.EnableEvents = True

    If Len(showError) > 0 Then
        MsgBox "Complete " & idebug & " files in batch processes." & vbCrLf & UBound(Split(showError, vbCrLf)) & " error found in the followings;" & vbCrLf & showError, vbInformation
        Call ScreenOff
    Else
        MsgBox "Complete " & idebug & " files in batch processes.", vbInformation
        Call ScreenOff
    End If
End Sub

Sub UDsamples()         ' user defined database examples
    Sheets("Sheet1").Name = "XPS"
    If ExistSheet("Sheet2") = False Then ActiveWorkbook.Sheets.Add().Name = "Sheet2"
    Sheets("Sheet2").Name = "AES"
    If ExistSheet("Sheet3") = False Then ActiveWorkbook.Sheets.Add().Name = "Sheet3"
    Sheets("Sheet3").Name = "Notes"
    
    Dim xpsdb() As String, aesdb() As String
    xpsdb = Split("Element Orbit BE(eV) ASF C 1s 284.6 1 O 1s 532 2.93 Au 4f5/2 87.6 7.54 Au 4f7/2 84 9.58", " ")
    aesdb = Split("Element Auger KE(eV) RSF C KLL 266 0.6 O KLL 506 0.96", " ")
    
    Sheets("XPS").Activate
    k = 0
    For n = 1 To UBound(xpsdb) / 4
        For j = 1 To 4
            Cells(n, j).Value = xpsdb(k)
            k = k + 1
        Next
    Next

    Sheets("AES").Activate
    k = 0
    For n = 1 To UBound(aesdb) / 4
        For j = 1 To 4
            Cells(n, j).Value = aesdb(k)
            k = k + 1
        Next
    Next
End Sub

Function Differ(wf As Single, C1 As Variant, C2 As Variant) As Variant
    Dim dfData As Variant, dfPara() As Variant, nd As Integer, jd As Integer
    Dim startSm As Single, endSm As Single, numDsm As Single

    ReDim dfPara(5)

    dfData = C2 'C1 is x data, C2 is y data

    numDsm = UBound(C1)
        
    For nd = 1 To numDsm
        If IsNumeric(C2(nd, 1)) = False Then
            GoTo SkipDiffer
        ElseIf nd > 1 Then
            If IsNumeric(C2(nd - 1, 1)) = False Then GoTo SkipDiffer
        End If
        
        startSm = nd - 1
        If (nd - 1) < 1 Then startSm = 1
        endSm = nd + wf
        If (nd + wf) > numDsm Then endSm = numDsm

        For jd = 1 To 5
            dfPara(jd) = 0
        Next

        For jd = startSm To endSm
            dfPara(1) = dfPara(1) + C1(jd, 1) * C1(jd, 1)
            dfPara(2) = dfPara(2) + C1(jd, 1)
            dfPara(3) = dfPara(3) + 1
            dfPara(4) = dfPara(4) + C1(jd, 1) * C2(jd, 1)
            dfPara(5) = dfPara(5) + C2(jd, 1)
        Next

        dfData(nd, 1) = (dfPara(3) * dfPara(4) - dfPara(2) * dfPara(5)) / (dfPara(1) * dfPara(3) - dfPara(2) * dfPara(2))
SkipDiffer:
    Next

    Differ = dfData
End Function


' "EX3ms" is a set of VBA codes based on Windows/Mac Excel 2016 for
' soft x-ray XPS/XAS data analysis working with a bunch of database files
'
' Copyright (C) 2012 - 2019 Hideki NAKAJIMA
'
' This program is free software; you can redistribute it and/or modify
' it under the terms of the GNU General Public License as published by
' the Free Software Foundation; either version 3 of the License, or
' (at your option) any later version.
'
' This program is distributed in the hope that it will be useful,
' but WITHOUT ANY WARRANTY; without even the implied warranty of
' MERCHANTABILITY or FITNESS FOR A PARTICULAR PURPOSE. See the
' GNU General Public License for more details.
'
' You should have received a copy of the GNU General Public License
' along with this program. If not, see <http://www.gnu.org/licenses/>.




' ============================================================================
' Binary/byte-array helpers shared by ImportSPE (PHI MultiPak .spe) and
' ImportVGD (Thermo Avantage .vgd). Added to let this codebase read those two
' proprietary binary formats directly, without needing the source programs -
' MultiPak already has a native "Export VAMAS" (handled by LoadVAMAS above),
' but Avantage has no equivalent, and .spe's own binary spectral data blocks
' are undocumented, so both needed independent reverse-engineering (validated
' against real sample files and, for .spe, against real MultiPak-exported
' .vms files field-by-field before writing any of this).
' (T_Bytes4/T_Single4/T_Bytes8/T_Double8 - the UDTs these helpers LSet
' between - are declared at the top of the module, in the declarations
' section: VBA requires Type statements to precede every Sub/Function in
' their module, they cannot be interspersed among procedures like this
' comment block's neighbors.)
' ============================================================================

Function ReadFileBytes(ByVal path As String) As Byte()
' Reads an entire file into a 1-based Byte array. Every offset used by the
' functions below is expressed as a 0-based byte offset (matching how the
' PHI/MS-CFB binary layouts are documented/discovered), so callers pass
' 0-based offsets and each helper does the "+1" conversion to this 1-based
' array internally - keep that convention consistent when adding to this.
    Dim fnum As Integer, n As Long, b() As Byte
    fnum = FreeFile
    Open path For Binary Access Read As #fnum
    n = LOF(fnum)
    If n > 0 Then
        ReDim b(1 To n)
        Get #fnum, 1, b
    End If
    Close #fnum
    ReadFileBytes = b
End Function

Function CFB_U16(b() As Byte, ByVal off As Long) As Long
    CFB_U16 = CLng(b(off + 1)) + CLng(b(off + 2)) * 256&
End Function

Function CFB_U32(b() As Byte, ByVal off As Long) As Double
' Returns a Double, not Long: sector-chain sentinel values like ENDOFCHAIN
' (&HFFFFFFFF) and FREESECT (&HFFFFFFFE) overflow a signed 32-bit Long when
' reconstructed by byte-shifting, so Double (exact for integers this size)
' is used throughout the CFB reader instead.
    CFB_U32 = CDbl(b(off + 1)) + CDbl(b(off + 2)) * 256# + CDbl(b(off + 3)) * 65536# + CDbl(b(off + 4)) * 16777216#
End Function

Function BytesToSingleLE(b() As Byte, ByVal off As Long) As Single
' Little-endian IEEE754 float32 reconstruction via the standard VBA LSet
' byte-reinterpretation trick (relies on the host CPU being little-endian,
' true for every platform this codebase targets: Windows x86/x64 and both
' Intel and Apple Silicon Mac).
    Dim src As T_Bytes4, dst As T_Single4, i As Long
    For i = 1 To 4
        src.b(i) = b(off + i)
    Next i
    LSet dst = src
    BytesToSingleLE = dst.s
End Function

Function BytesToDoubleBE(b() As Byte, ByVal off As Long) As Double
' Big-endian IEEE754 float64 (used by the older "Platform: UNIX"-flavored
' .spe files) - byte-reverse into the little-endian layout LSet expects,
' then reuse the same reinterpretation trick as BytesToDoubleLE.
    Dim src As T_Bytes8, dst As T_Double8, i As Long
    For i = 1 To 8
        src.b(i) = b(off + (8 - i) + 1)
    Next i
    LSet dst = src
    BytesToDoubleBE = dst.d
End Function

Function BytesToDoubleLE(b() As Byte, ByVal off As Long) As Double
    Dim src As T_Bytes8, dst As T_Double8, i As Long
    For i = 1 To 8
        src.b(i) = b(off + i)
    Next i
    LSet dst = src
    BytesToDoubleLE = dst.d
End Function

Function FindBytes4(b() As Byte, ByVal b1 As Integer, ByVal b2 As Integer, ByVal b3 As Integer, ByVal b4 As Integer, ByVal startAt As Long) As Long
' Scans for a specific 4-byte marker (used to find "EOFH" in .spe files).
' startAt/return value are 1-based positions in b(), matching ReadFileBytes.
    Dim i As Long, n As Long
    n = UBound(b)
    For i = startAt To n - 3
        If b(i) = b1 And b(i + 1) = b2 And b(i + 2) = b3 And b(i + 3) = b4 Then
            FindBytes4 = i
            Exit Function
        End If
    Next i
    FindBytes4 = 0
End Function

Function BytesToAsciiString(b() As Byte, ByVal startPos As Long, ByVal endPos As Long) As String
' Converts a range of 1-based byte positions to a plain-ASCII String. Only
' used on the .spe text header (a few KB at most), never on the binary data
' section, so building it a character at a time is fast enough here.
    Dim s As String, i As Long
    If endPos < startPos Then BytesToAsciiString = "": Exit Function
    s = String(endPos - startPos + 1, " ")
    For i = startPos To endPos
        Mid$(s, i - startPos + 1, 1) = Chr$(b(i))
    Next i
    BytesToAsciiString = s
End Function

Function SplitLinesSafe(ByVal s As String) As Variant
' Splits on CRLF or bare LF (both appear across the sample .spe files - PC-
' platform exports use CRLF, the older UNIX-platform export uses bare LF).
    Dim s2 As String
    s2 = Replace(s, vbCrLf, vbLf)
    s2 = Replace(s2, vbCr, vbLf)
    SplitLinesSafe = Split(s2, vbLf)
End Function

Function TokenizeWS(ByVal s As String) As Variant
' Whitespace tokenizer that collapses runs of multiple spaces (the .spe
' header pads fields with variable amounts of whitespace, e.g.
' "0.959040    11.75") before a plain single-space Split.
    Dim s2 As String
    s2 = Trim$(s)
    Do While InStr(s2, "  ") > 0
        s2 = Replace(s2, "  ", " ")
    Loop
    TokenizeWS = Split(s2, " ")
End Function

' ---- Compound File Binary Format (OLE2/"structured storage") reader -------
' Thermo Avantage's .vgd files are small OLE2 containers (same wrapper format
' as legacy .doc/.xls) holding a handful of named streams (VGData,
' VGDataAxes, VGSpaceAxes, ...). VBA has no built-in support for this format
' (unlike, say, Python's olefile), so this is a minimal from-scratch reader:
' just enough of the MS-CFB spec to walk the FAT/Mini-FAT chains and pull out
' one named stream's raw bytes. Validated against 7 real Avantage-exported
' .vgd files, including streams both under and over the 4096-byte mini-stream
' cutoff (so both the regular-FAT and mini-FAT paths below are exercised).

Function CFB_ReadChain(fileBytes() As Byte, fat() As Double, ByVal startSector As Long, ByVal sectorSize As Long, ByVal totalSize As Long) As Byte()
' Follows a regular FAT sector chain starting at startSector and returns the
' concatenated bytes, trimmed to totalSize (pass -1 to keep every sector's
' bytes untrimmed, used for the directory stream which has no simple size).
    Dim chunks() As Long, cnt As Long, sec As Long, nextVal As Double
    ReDim chunks(0 To 255)
    cnt = 0
    sec = startSector
    Do While sec >= 0 And cnt < 100000
        If cnt > UBound(chunks) Then ReDim Preserve chunks(0 To (UBound(chunks) + 1) * 2 - 1)
        chunks(cnt) = sec
        cnt = cnt + 1
        nextVal = fat(sec)
        If nextVal >= 4294967293# Then Exit Do   ' ENDOFCHAIN/FREESECT/FATSECT/DIFSECT sentinels
        sec = CLng(nextVal)
    Loop

    Dim totalBytes As Long, result() As Byte, i As Long, k As Long, srcOff As Long
    totalBytes = cnt * sectorSize
    ReDim result(1 To totalBytes)
    For i = 0 To cnt - 1
        srcOff = 512 + chunks(i) * sectorSize   ' sector 0 begins right after the 512-byte header
        For k = 1 To sectorSize
            result(i * sectorSize + k) = fileBytes(srcOff + k)
        Next k
    Next i

    If totalSize >= 0 And totalSize < totalBytes Then
        Dim trimmed() As Byte, t As Long
        ReDim trimmed(1 To totalSize)
        For t = 1 To totalSize
            trimmed(t) = result(t)
        Next t
        CFB_ReadChain = trimmed
    Else
        CFB_ReadChain = result
    End If
End Function

Function CFB_ReadMiniChain(miniStreamBytes() As Byte, miniFat() As Double, ByVal startSector As Long, ByVal miniSectorSize As Long, ByVal totalSize As Long) As Byte()
' Same idea as CFB_ReadChain, but for streams small enough (< the mini-stream
' cutoff, typically 4096 bytes) to live in the mini-FAT/mini-stream instead -
' reads from an in-memory buffer (the root storage's own regular-FAT stream)
' rather than the file directly.
    Dim chunks() As Long, cnt As Long, sec As Long, nextVal As Double
    ReDim chunks(0 To 255)
    cnt = 0
    sec = startSector
    Do While sec >= 0 And cnt < 100000
        If cnt > UBound(chunks) Then ReDim Preserve chunks(0 To (UBound(chunks) + 1) * 2 - 1)
        chunks(cnt) = sec
        cnt = cnt + 1
        nextVal = miniFat(sec)
        If nextVal >= 4294967293# Then Exit Do
        sec = CLng(nextVal)
    Loop

    Dim totalBytes As Long, result() As Byte, i As Long, k As Long, srcOff As Long
    totalBytes = cnt * miniSectorSize
    ReDim result(1 To totalBytes)
    For i = 0 To cnt - 1
        srcOff = chunks(i) * miniSectorSize   ' 0-based offset within miniStreamBytes
        For k = 1 To miniSectorSize
            result(i * miniSectorSize + k) = miniStreamBytes(srcOff + k)
        Next k
    Next i

    If totalSize >= 0 And totalSize < totalBytes Then
        Dim trimmed() As Byte, t As Long
        ReDim trimmed(1 To totalSize)
        For t = 1 To totalSize
            trimmed(t) = result(t)
        Next t
        CFB_ReadMiniChain = trimmed
    Else
        CFB_ReadMiniChain = result
    End If
End Function

Function CFB_ReadEntryName(dirBytes() As Byte, ByVal baseOff As Long, ByVal nameLenBytes As Long) As String
' Directory entry names are UTF-16LE; every stream name this codebase looks
' for (VGData, VGDataAxes, VGSpaceAxes, ...) is plain ASCII, so only the low
' byte of each UTF-16 code unit is read.
    Dim nChars As Long, i As Long, s As String
    nChars = (nameLenBytes \ 2) - 1
    If nChars < 0 Then nChars = 0
    s = ""
    For i = 0 To nChars - 1
        s = s & Chr$(dirBytes(baseOff + i * 2 + 1))
    Next i
    CFB_ReadEntryName = s
End Function

Function CFB_ReadStream(fileBytes() As Byte, ByVal streamName As String) As Byte()
' Main entry point: returns the raw bytes of the named stream inside an
' MS-CFB (OLE2) compound file. Raises an error (via Err.Raise) if the
' stream isn't found or the file uses a DIFAT chain (i.e. is large/complex
' enough to need more than 109 FAT sectors) - real .vgd single-spectrum
' snapshot files are far too small (10s of KB) for that to occur.
    Dim sectorShift As Long, sectorSize As Long
    Dim miniSectorShift As Long, miniSectorSize As Long
    Dim numFatSectors As Long, firstDirSector As Double
    Dim miniStreamCutoff As Double, firstMiniFatSector As Double, numMiniFatSectors As Long
    Dim numDifatSectors As Long
    Dim i As Long

    sectorShift = CFB_U16(fileBytes, 30)
    sectorSize = CLng(2 ^ sectorShift)
    miniSectorShift = CFB_U16(fileBytes, 32)
    miniSectorSize = CLng(2 ^ miniSectorShift)
    numFatSectors = CLng(CFB_U32(fileBytes, 44))
    firstDirSector = CFB_U32(fileBytes, 48)
    miniStreamCutoff = CFB_U32(fileBytes, 56)
    firstMiniFatSector = CFB_U32(fileBytes, 60)
    numMiniFatSectors = CLng(CFB_U32(fileBytes, 64))
    numDifatSectors = CLng(CFB_U32(fileBytes, 72))

    If numDifatSectors > 0 Then
        Err.Raise vbObjectError + 1, "CFB_ReadStream", "This .vgd file is larger/more complex than expected (uses a DIFAT chain) - not supported."
    End If

    Dim fatSectorLocs() As Double
    ReDim fatSectorLocs(0 To numFatSectors - 1)
    For i = 0 To numFatSectors - 1
        fatSectorLocs(i) = CFB_U32(fileBytes, 76 + i * 4)   ' first 109 DIFAT entries live in the header itself
    Next i

    Dim entriesPerSector As Long
    entriesPerSector = sectorSize \ 4
    Dim fat() As Double, secBase As Long, j As Long
    ReDim fat(0 To numFatSectors * entriesPerSector - 1)
    For i = 0 To numFatSectors - 1
        secBase = 512 + CLng(fatSectorLocs(i)) * sectorSize
        For j = 0 To entriesPerSector - 1
            fat(i * entriesPerSector + j) = CFB_U32(fileBytes, secBase + j * 4)
        Next j
    Next i

    Dim dirBytes() As Byte
    dirBytes = CFB_ReadChain(fileBytes, fat, CLng(firstDirSector), sectorSize, -1)

    Dim numDirEntries As Long
    numDirEntries = (UBound(dirBytes) - LBound(dirBytes) + 1) \ 128

    Dim rootStartSector As Double, rootSize As Double
    Dim targetStartSector As Double, targetSize As Double
    Dim foundTarget As Boolean
    foundTarget = False

    Dim baseOff As Long, nameLen As Long, nm As String, objType As Long, startSec As Double, sz As Double
    For i = 0 To numDirEntries - 1
        baseOff = i * 128
        nameLen = CFB_U16(dirBytes, baseOff + 64)
        If nameLen > 0 Then
            nm = CFB_ReadEntryName(dirBytes, baseOff, nameLen)
            objType = dirBytes(baseOff + 66 + 1)
            startSec = CFB_U32(dirBytes, baseOff + 116)
            sz = CFB_U32(dirBytes, baseOff + 120)
            If objType = 5 Then    ' root storage entry
                rootStartSector = startSec
                rootSize = sz
            End If
            If StrComp(nm, streamName, vbBinaryCompare) = 0 Then
                targetStartSector = startSec
                targetSize = sz
                foundTarget = True
            End If
        End If
    Next i

    If Not foundTarget Then
        Err.Raise vbObjectError + 2, "CFB_ReadStream", "Stream '" & streamName & "' not found in this .vgd file."
    End If

    Dim outBytes() As Byte
    If targetSize >= miniStreamCutoff Then
        outBytes = CFB_ReadChain(fileBytes, fat, CLng(targetStartSector), sectorSize, CLng(targetSize))
    Else
        Dim miniStreamBytes() As Byte
        miniStreamBytes = CFB_ReadChain(fileBytes, fat, CLng(rootStartSector), sectorSize, CLng(rootSize))

        Dim miniFatBytes() As Byte, miniFat() As Double, mfi As Long
        miniFatBytes = CFB_ReadChain(fileBytes, fat, CLng(firstMiniFatSector), sectorSize, -1)
        ReDim miniFat(0 To (UBound(miniFatBytes) \ 4) - 1)
        For mfi = 0 To UBound(miniFat)
            miniFat(mfi) = CFB_U32(miniFatBytes, mfi * 4)
        Next mfi

        outBytes = CFB_ReadMiniChain(miniStreamBytes, miniFat, CLng(targetStartSector), miniSectorSize, CLng(targetSize))
    End If

    CFB_ReadStream = outBytes
End Function

' ---- PHI MultiPak .spe header helpers --------------------------------------

Function SPE_LastValue(headerLines() As String, ByVal key As String, ByVal defaultVal As String) As String
' .spe headers list a "Full" library of every possible region definition
' first, then the actually-acquired list last (both under similarly-named
' keys, e.g. "NoSpectralRegFull:"/"NoSpectralReg:") - scanning the whole
' header and keeping the LAST match for an exact key naturally lands on the
' real, acquired value.
    Dim i As Long, colonPos As Long, lineKey As String, result As String
    result = defaultVal
    For i = LBound(headerLines) To UBound(headerLines)
        colonPos = InStr(headerLines(i), ":")
        If colonPos > 0 Then
            lineKey = Trim$(mid$(headerLines(i), 1, colonPos - 1))
            If StrComp(lineKey, key, vbTextCompare) = 0 Then
                result = Trim$(mid$(headerLines(i), colonPos + 1))
            End If
        End If
    Next i
    SPE_LastValue = result
End Function

Function SPE_AllValues(headerLines() As String, ByVal key As String) As Variant
' Like SPE_LastValue but returns every matching line's value in order
' (needed for "PlatenDesc:", which can appear twice with different content).
    Dim results() As String, cnt As Long, i As Long, colonPos As Long, lineKey As String
    ReDim results(0 To UBound(headerLines))
    cnt = 0
    For i = LBound(headerLines) To UBound(headerLines)
        colonPos = InStr(headerLines(i), ":")
        If colonPos > 0 Then
            lineKey = Trim$(mid$(headerLines(i), 1, colonPos - 1))
            If StrComp(lineKey, key, vbTextCompare) = 0 Then
                results(cnt) = Trim$(mid$(headerLines(i), colonPos + 1))
                cnt = cnt + 1
            End If
        End If
    Next i
    If cnt = 0 Then
        SPE_AllValues = Split("", ",")   ' zero-length array
    Else
        ReDim Preserve results(0 To cnt - 1)
        SPE_AllValues = results
    End If
End Function

Function SPE_FindLastNoSpectralRegIdx(headerLines() As String) As Long
' Exact-key match only ("NoSpectralReg:", not "NoSpectralRegFull:") - see
' SPE_LastValue's comment for why the LAST occurrence is the real one.
    Dim i As Long, colonPos As Long, lineKey As String, result As Long
    result = -1
    For i = LBound(headerLines) To UBound(headerLines)
        colonPos = InStr(headerLines(i), ":")
        If colonPos > 0 Then
            lineKey = Trim$(mid$(headerLines(i), 1, colonPos - 1))
            If StrComp(lineKey, "NoSpectralReg", vbTextCompare) = 0 Then result = i
        End If
    Next i
    SPE_FindLastNoSpectralRegIdx = result
End Function

Function SPE_ExtractFirstNumber(ByVal s As String, ByVal defaultVal As Double) As Double
' Pulls the first numeric token out of a free-text header value, e.g.
' "Al 1486.7 mono" -> 1486.7, or "40.04 W" -> 40.04.
    Dim toks As Variant, i As Long
    toks = TokenizeWS(s)
    For i = LBound(toks) To UBound(toks)
        If IsNumeric(toks(i)) Then
            SPE_ExtractFirstNumber = CDbl(toks(i))
            Exit Function
        End If
    Next i
    SPE_ExtractFirstNumber = defaultVal
End Function

Sub SPE_ParseFile(ByVal path As String, ByRef info As T_SPEInfo)
' Shared .spe header + binary-layout parser, factored out of ImportSPE_OneFile
' so debugAll's batch splitter (SPE_ImportSplit, below) parses identically to
' the interactive ImportSPE path without duplicating ~60 lines of header/
' region-metadata parsing. ImportSPE_OneFile is left doing its own inline
' parsing, unchanged, so this addition carries zero risk to that already-
' validated path - only SPE_ImportSplit calls this.
    Dim eofhPos As Long
    Dim headerText As String, headerLines() As String
    Dim noRegIdx As Long
    Dim i As Long, colonPos As Long, lineKey As String, gotRegions As Long, r As Long
    Dim regionLines() As String
    Dim toks As Variant, xraySrc As String, xToks As Variant, icToks As Variant
    Dim platenLines As Variant, acqDate As String, dToks As Variant, platform As String

    info.fileBytes = ReadFileBytes(path)

    eofhPos = FindBytes4(info.fileBytes, 69, 79, 70, 72, 1)   ' "EOFH"
    If eofhPos = 0 Then
        Err.Raise vbObjectError + 20, "SPE_ParseFile", "Could not find the EOFH marker - not a recognized PHI MultiPak .spe file."
    End If

    headerText = BytesToAsciiString(info.fileBytes, 1, eofhPos - 1)
    headerLines = SplitLinesSafe(headerText)

    info.tailStart = eofhPos + 4
    Do While info.tailStart <= UBound(info.fileBytes) And (info.fileBytes(info.tailStart) = 13 Or info.fileBytes(info.tailStart) = 10)
        info.tailStart = info.tailStart + 1
    Loop

    noRegIdx = SPE_FindLastNoSpectralRegIdx(headerLines)
    If noRegIdx = -1 Then
        Err.Raise vbObjectError + 21, "SPE_ParseFile", "No 'NoSpectralReg:' field found in the .spe header."
    End If
    info.noReg = CLng(Trim$(mid$(headerLines(noRegIdx), InStr(headerLines(noRegIdx), ":") + 1)))
    If info.noReg < 1 Then
        Err.Raise vbObjectError + 22, "SPE_ParseFile", "This .spe file declares zero spectral regions."
    End If

    ReDim regionLines(1 To info.noReg)
    gotRegions = 0
    For i = noRegIdx + 1 To UBound(headerLines)
        If gotRegions >= info.noReg Then Exit For
        colonPos = InStr(headerLines(i), ":")
        If colonPos > 0 Then
            lineKey = Trim$(mid$(headerLines(i), 1, colonPos - 1))
            If StrComp(lineKey, "SpectralRegDef", vbTextCompare) = 0 Then
                gotRegions = gotRegions + 1
                regionLines(gotRegions) = Trim$(mid$(headerLines(i), colonPos + 1))
            End If
        End If
    Next i
    If gotRegions < info.noReg Then
        Err.Raise vbObjectError + 23, "SPE_ParseFile", "Expected " & info.noReg & " 'SpectralRegDef:' lines but only found " & gotRegions & "."
    End If

    ReDim info.regName(1 To info.noReg): ReDim info.regAtomicNum(1 To info.noReg): ReDim info.regNpts(1 To info.noReg)
    ReDim info.regStep(1 To info.noReg): ReDim info.regStart(1 To info.noReg): ReDim info.regSens(1 To info.noReg): ReDim info.regPassEnergy(1 To info.noReg)
    For r = 1 To info.noReg
        toks = TokenizeWS(regionLines(r))
        info.regName(r) = toks(2)
        info.regAtomicNum(r) = CLng(toks(3))
        info.regNpts(r) = CLng(toks(4))
        info.regStep(r) = CDbl(toks(5))
        info.regStart(r) = CDbl(toks(6))
        info.regSens(r) = CDbl(toks(10))
        info.regPassEnergy(r) = CDbl(toks(11))
    Next r

    platform = SPE_LastValue(headerLines, "Platform", "PC")
    info.isPC = (StrComp(platform, "PC", vbTextCompare) <> 0) = False   ' isPC = True iff platform = "PC"

    If info.isPC Then
        info.headerLen = 16 + 96 * info.noReg
        info.elemSize = 4
        info.interTrailer = 0
    Else
        info.headerLen = 104 * info.noReg
        info.elemSize = 8
        info.interTrailer = 4
    End If

    xraySrc = SPE_LastValue(headerLines, "XraySource", "Al 1486.6 mono")
    info.peVal = SPE_ExtractFirstNumber(xraySrc, 1486.6)
    xToks = TokenizeWS(xraySrc)
    info.srcElement = xToks(0)
    info.srcMode = xToks(UBound(xToks))
    info.xrayPower = SPE_ExtractFirstNumber(SPE_LastValue(headerLines, "XrayPower", "0"), 0)
    info.beamDia = SPE_ExtractFirstNumber(SPE_LastValue(headerLines, "XrayBeamDiameter", "0"), 0)
    info.srcAngle = SPE_ExtractFirstNumber(SPE_LastValue(headerLines, "SourceAnalyserAngle", "0"), 0)
    info.wfVal = SPE_ExtractFirstNumber(SPE_LastValue(headerLines, "AnalyserWorkFcn", "4.0"), 4#)
    info.analyserMode = SPE_LastValue(headerLines, "AnalyserMode", "FAT")
    info.instrument = SPE_LastValue(headerLines, "InstrumentModel", "PHI Instrument")
    info.operatorName = SPE_LastValue(headerLines, "Operator", "")
    icToks = TokenizeWS(SPE_LastValue(headerLines, "IntensityCalCoeff", "50.000 0.371"))
    If UBound(icToks) >= 1 Then
        info.intensityCal = CStr(CDbl(icToks(0))) & " " & CStr(CDbl(icToks(1)))
    Else
        info.intensityCal = "50 0.371"
    End If
    platenLines = SPE_AllValues(headerLines, "PlatenDesc")
    info.platen1 = ""
    If UBound(platenLines) >= 0 Then info.platen1 = platenLines(0)
    info.platen2 = info.platen1

    acqDate = SPE_LastValue(headerLines, "AcqFileDate", SPE_LastValue(headerLines, "FileDate", ""))
    dToks = Split(Trim$(acqDate), " ")
    info.yearStr = "": info.monthStr = "": info.dayStr = ""
    If UBound(dToks) >= 2 Then
        info.yearStr = dToks(0): info.monthStr = dToks(1): info.dayStr = dToks(2)
    End If
End Sub

Sub SPE_ImportSplit(ByVal path As String)
' Used by debugAll's batch modes (modex=1/2) in place of Workbooks.Open,
' since .spe is not an Excel-openable format. Unlike the interactive
' ImportSPE (which combines every region of a file into one multi-block
' VAMAS sheet in the CURRENT workbook), debugAll's own convention is one
' saved .xlsx per unit of work - and a single .spe file can hold several
' regions (e.g. a survey plus multiple narrow scans), so here each region
' becomes its OWN workbook: parsed, written, analyzed via the normal
' CLAM2/LoadVAMAS pipeline (SPE embeds its own photon energy, so - unlike
' .vgd below - this can run unattended), saved, and closed before moving on
' to the next region.
    Dim info As T_SPEInfo
    Dim baseName As String, slashPos As Long, dotPos As Long, destFolder As String
    Dim r As Long, regionByteStart() As Long, curPos As Long
    Dim species As String, transition As String, m As String, ci As Long
    Dim wbNameOnEntry As String

    ' debugAll runs this with NO workbook open at all in one real scenario
    ' (Sub Initial's own "Err.Number = 91 -> Call debugAll" fallback, for
    ' exactly that case) - ActiveWorkbook.Name would itself raise error 91
    ' right here, before SPEImportSplit_Err below is even armed, silently
    ' unwinding all the way up to Initial's still-active On Error Resume
    ' Next and abandoning the rest of this Sub (and the whole debugAll
    ' loop) with no dialog. Match the "ActiveWorkbook Is Nothing" check
    ' debugAll's own loop already uses instead of assuming one exists.
    wbNameOnEntry = ""
    If Not ActiveWorkbook Is Nothing Then wbNameOnEntry = ActiveWorkbook.Name
    On Error GoTo SPEImportSplit_Err
    Call SPE_ParseFile(path, info)

    baseName = path
    slashPos = InStrRev(baseName, backSlash)
    If slashPos > 0 Then
        destFolder = mid$(baseName, 1, slashPos)
        baseName = mid$(baseName, slashPos + 1)
    Else
        destFolder = ""
    End If
    dotPos = InStrRev(baseName, ".")
    If dotPos > 0 Then baseName = mid$(baseName, 1, dotPos - 1)
    If Len(baseName) > 25 Then baseName = mid$(baseName, 1, 25)

    ' Per-region starting byte offset into the file's binary data section -
    ' same accumulation ImportSPE_OneFile does inline, computed once here
    ' since every region needs it (not just the one being written this pass).
    ReDim regionByteStart(1 To info.noReg)
    curPos = info.tailStart + info.headerLen
    For r = 1 To info.noReg
        regionByteStart(r) = curPos
        curPos = curPos + info.regNpts(r) * info.elemSize
        If r < info.noReg Then curPos = curPos + info.interTrailer
    Next r

    For r = 1 To info.noReg
        If info.regAtomicNum(r) = 111 Then   ' 111 is the sentinel for a wide "Survey" region
            species = "Sur": transition = ""
        Else
            m = info.regName(r)
            species = ""
            ci = 1
            Do While ci <= Len(m) And mid$(m, ci, 1) Like "[A-Za-z]"
                ci = ci + 1
            Loop
            species = mid$(m, 1, ci - 1)
            transition = mid$(m, ci)
        End If

        Call SPE_WriteOneRegion(info, r, regionByteStart(r), destFolder, baseName, species & transition)
        DoEvents    ' let Excel fully settle the just-closed workbook (window teardown,
                    ' file handle release) before the next region's Workbooks.Add fires -
                    ' running this loop at full speed without a breath between regions
                    ' reproduced an intermittent Overflow inside LoadVAMAS for the 2nd+
                    ' region that a manually-stepped-through run (naturally slower) did not.
    Next r

    If WorkbookOpen(wbNameOnEntry) Then Workbooks(wbNameOnEntry).Activate
    Exit Sub

SPEImportSplit_Err:
    MsgBox "Could not import """ & path & """: " & Err.Description, vbExclamation, "debugAll: .spe import"
    Call ScreenOff
    On Error Resume Next
    If WorkbookOpen(wbNameOnEntry) Then Workbooks(wbNameOnEntry).Activate
    Call ScreenOff
    On Error GoTo 0
End Sub

Sub SPE_WriteOneRegion(info As T_SPEInfo, ByVal r As Long, ByVal regionPos As Long, ByVal destFolder As String, ByVal baseName As String, ByVal regLabel As String)
' Builds a single-region VAMAS text block (numRegions=1, numBlocks=1 in the
' file-level header, unlike ImportSPE_OneFile's combined multi-block form)
' in a brand-new workbook, saves it next to the source .spe file, and runs
' it through the normal CLAM2/LoadVAMAS pipeline before closing it.
    Dim totalLines As Long
    totalLines = 20 + 50 + info.regNpts(r)   ' 18-line file header + 2 trailer lines + 50 fixed lines, single region

    Dim vmsArr() As Variant, rowIdx As Long
    ReDim vmsArr(1 To totalLines, 1 To 1)

    Dim expIdField As String
    If Len(info.yearStr) > 0 And info.isPC Then
        expIdField = info.yearStr & Format(Val(info.monthStr), "00") & Format(Val(info.dayStr), "00") & " "
    Else
        expIdField = " "
    End If

    vmsArr(1, 1) = "VAMAS Surface Chemical Analysis Standard Data Transfer Format 1988 May 4"
    vmsArr(2, 1) = "Ulvac-Phi,Inc."
    vmsArr(3, 1) = info.instrument & " "
    vmsArr(4, 1) = IIf(Len(info.operatorName) > 0, info.operatorName & " ", " ")
    vmsArr(5, 1) = expIdField
    vmsArr(6, 1) = 3
    vmsArr(7, 1) = "exported from PHI-MultiPak"
    vmsArr(8, 1) = IIf(Len(info.platen1) > 0, info.platen1 & " ", " ")
    vmsArr(9, 1) = IIf(Len(info.platen2) > 0, info.platen2 & " ", " ")
    vmsArr(10, 1) = "NORM"
    vmsArr(11, 1) = "REGULAR"
    vmsArr(12, 1) = "1 "
    vmsArr(13, 1) = 0: vmsArr(14, 1) = 0: vmsArr(15, 1) = 0: vmsArr(16, 1) = 0: vmsArr(17, 1) = 0
    vmsArr(18, 1) = "1 "
    rowIdx = 19

    vmsArr(rowIdx, 1) = "Block No.1 ": rowIdx = rowIdx + 1
    vmsArr(rowIdx, 1) = "Sample ID : 1": rowIdx = rowIdx + 1
    vmsArr(rowIdx, 1) = info.yearStr & " ": rowIdx = rowIdx + 1
    vmsArr(rowIdx, 1) = info.monthStr & " ": rowIdx = rowIdx + 1
    vmsArr(rowIdx, 1) = info.dayStr & " ": rowIdx = rowIdx + 1
    vmsArr(rowIdx, 1) = "-1": rowIdx = rowIdx + 1
    vmsArr(rowIdx, 1) = "-1": rowIdx = rowIdx + 1
    vmsArr(rowIdx, 1) = "-1": rowIdx = rowIdx + 1
    vmsArr(rowIdx, 1) = "-1": rowIdx = rowIdx + 1
    vmsArr(rowIdx, 1) = 2: rowIdx = rowIdx + 1
    vmsArr(rowIdx, 1) = "IntensityCalCoeff: " & info.intensityCal & " ": rowIdx = rowIdx + 1
    vmsArr(rowIdx, 1) = 0: rowIdx = rowIdx + 1
    vmsArr(rowIdx, 1) = "XPS": rowIdx = rowIdx + 1
    vmsArr(rowIdx, 1) = info.srcElement & " " & info.srcMode: rowIdx = rowIdx + 1
    vmsArr(rowIdx, 1) = info.peVal: rowIdx = rowIdx + 1
    vmsArr(rowIdx, 1) = info.xrayPower: rowIdx = rowIdx + 1
    vmsArr(rowIdx, 1) = info.beamDia: rowIdx = rowIdx + 1
    vmsArr(rowIdx, 1) = info.beamDia: rowIdx = rowIdx + 1
    vmsArr(rowIdx, 1) = 0: rowIdx = rowIdx + 1
    vmsArr(rowIdx, 1) = 90: rowIdx = rowIdx + 1
    vmsArr(rowIdx, 1) = info.analyserMode: rowIdx = rowIdx + 1
    vmsArr(rowIdx, 1) = info.regPassEnergy(r): rowIdx = rowIdx + 1
    vmsArr(rowIdx, 1) = 5: rowIdx = rowIdx + 1
    vmsArr(rowIdx, 1) = info.wfVal: rowIdx = rowIdx + 1
    vmsArr(rowIdx, 1) = 0: rowIdx = rowIdx + 1
    vmsArr(rowIdx, 1) = 200: rowIdx = rowIdx + 1
    vmsArr(rowIdx, 1) = 200: rowIdx = rowIdx + 1
    vmsArr(rowIdx, 1) = info.srcAngle: rowIdx = rowIdx + 1
    vmsArr(rowIdx, 1) = 270: rowIdx = rowIdx + 1

    ' regLabel already holds species & transition concatenated (computed once
    ' by the caller so it can also be reused for the saved-file name) - split
    ' it back apart the same way ImportSPE_OneFile does, rather than
    ' recomputing from info.regName(r) a second time with different logic
    ' that could drift out of sync.
    Dim species As String, transition As String, ci2 As Long
    If info.regAtomicNum(r) = 111 Then
        species = "Sur": transition = ""
    Else
        ci2 = 1
        Do While ci2 <= Len(regLabel) And mid$(regLabel, ci2, 1) Like "[A-Za-z]"
            ci2 = ci2 + 1
        Loop
        species = mid$(regLabel, 1, ci2 - 1)
        transition = mid$(regLabel, ci2)
    End If

    vmsArr(rowIdx, 1) = species: rowIdx = rowIdx + 1
    vmsArr(rowIdx, 1) = transition: rowIdx = rowIdx + 1
    vmsArr(rowIdx, 1) = "-1": rowIdx = rowIdx + 1
    vmsArr(rowIdx, 1) = "Binding Energy": rowIdx = rowIdx + 1
    vmsArr(rowIdx, 1) = "eV": rowIdx = rowIdx + 1
    vmsArr(rowIdx, 1) = info.regStart(r): rowIdx = rowIdx + 1
    vmsArr(rowIdx, 1) = info.regStep(r): rowIdx = rowIdx + 1
    vmsArr(rowIdx, 1) = 1: rowIdx = rowIdx + 1
    vmsArr(rowIdx, 1) = "Intensity": rowIdx = rowIdx + 1
    vmsArr(rowIdx, 1) = "c/s": rowIdx = rowIdx + 1
    vmsArr(rowIdx, 1) = "pulse counting": rowIdx = rowIdx + 1
    vmsArr(rowIdx, 1) = info.regSens(r): rowIdx = rowIdx + 1
    vmsArr(rowIdx, 1) = 1: rowIdx = rowIdx + 1
    vmsArr(rowIdx, 1) = 0: rowIdx = rowIdx + 1
    vmsArr(rowIdx, 1) = 25: rowIdx = rowIdx + 1
    vmsArr(rowIdx, 1) = 90: rowIdx = rowIdx + 1
    vmsArr(rowIdx, 1) = -0.002: rowIdx = rowIdx + 1
    vmsArr(rowIdx, 1) = 0: rowIdx = rowIdx + 1
    vmsArr(rowIdx, 1) = info.regNpts(r): rowIdx = rowIdx + 1

    Dim minRow As Long, maxRow As Long, minV As Double, maxV As Double, n As Long, yVal As Double
    minRow = rowIdx: rowIdx = rowIdx + 1
    maxRow = rowIdx: rowIdx = rowIdx + 1

    minV = 0: maxV = 0
    For n = 1 To info.regNpts(r)
        If info.isPC Then
            yVal = BytesToSingleLE(info.fileBytes, regionPos - 1 + (n - 1) * info.elemSize)
        Else
            yVal = BytesToDoubleBE(info.fileBytes, regionPos - 1 + (n - 1) * info.elemSize)
        End If
        vmsArr(rowIdx, 1) = yVal
        rowIdx = rowIdx + 1
        If n = 1 Then
            minV = yVal: maxV = yVal
        Else
            If yVal < minV Then minV = yVal
            If yVal > maxV Then maxV = yVal
        End If
    Next n
    vmsArr(minRow, 1) = minV
    vmsArr(maxRow, 1) = maxV

    vmsArr(rowIdx, 1) = "end of experiment": rowIdx = rowIdx + 1
    vmsArr(rowIdx, 1) = ""

    Dim wbFullPath As String, sheetNameNew As String
    wbFullPath = destFolder & baseName & "_" & regLabel & ".xlsx"

    Workbooks.Add
    Call ScreenOff
    ' ImportSPE_OneFile (the already-validated interactive path) always
    ' renames its fresh sheet to "Vamas_<name>" before writing the VAMAS text
    ' and calling CLAM2 - this Sub was missing that rename entirely, leaving
    ' Workbooks.Add's default sheet name ("Sheet1") in place. LoadVAMAS's own
    ' single-region branch (numRegions=1, the "Else" case) does
    ' "If StrComp(mid$(strSheetDataName, 1, 6), ""Vamas_"", 1) = 0 Then
    ' strSheetDataName = mid$(strSheetDataName, 7, ...)" to strip a "Vamas_"
    ' prefix it expects to already be there from that same validated rename -
    ' without it, strSheetDataName stayed "Sheet1", so the sheet this Sub's
    ' own CLAM2 call was analyzing didn't match the naming convention every
    ' other part of this pipeline (LoadVAMAS included) assumes a VAMAS-import
    ' sheet has.
    sheetNameNew = baseName & "_" & regLabel
    If Len(sheetNameNew) > 25 Then sheetNameNew = mid$(sheetNameNew, 1, 25)
    ActiveSheet.Name = "Vamas_" & sheetNameNew
    If Application.OperatingSystem Like "*Mac*" Then grantFileAccess (Array(wbFullPath))
    Application.DisplayAlerts = False
    ActiveWorkbook.SaveAs Filename:=wbFullPath, FileFormat:=xlOpenXMLWorkbook
    Call ScreenOff
    Application.DisplayAlerts = True

    Range(Cells(1, 1), Cells(totalLines, 1)).Value = vmsArr

    ' Local error trap around Call CLAM2 only: SPE_ImportSplit's own
    ' "On Error GoTo SPEImportSplit_Err" stays armed for its ENTIRE per-region
    ' loop (it's a Sub-level handler, not scoped to just the header-parsing
    ' call at the top) - so an error raised anywhere inside CLAM2's call chain
    ' (LoadVAMAS, FormatCLAM2, ElemXPS, ...) for THIS region, with no handler
    ' of its own active in between, propagates straight up to that caller and
    ' aborts the WHOLE loop via its Exit Sub, abandoning every remaining
    ' region - exactly what happened here: the first region (C1s) succeeded,
    ' then a genuine data-dependent Overflow in a later region's own CLAM2 run
    ' (not the earlier DoEvents/timing theory - that fix made no difference)
    ' unwound past this whole Sub and silently dropped Survey/O1s from the
    ' batch. Catching it locally, right here, means SPE_WriteOneRegion always
    ' returns normally to its caller regardless of what CLAM2 does, so the
    ' per-region loop in SPE_ImportSplit keeps going through every remaining
    ' region even if one of them fails.
    On Error GoTo CLAM2Err
    testMacro = "debug"     ' batch mode: no interactive prompts (matches every other debugAll dispatch path)
    Call CLAM2
    testMacro = vbNullString
    On Error GoTo 0
    GoTo SPE_WriteOneRegion_SaveAndClose

CLAM2Err:
    MsgBox "Region """ & regLabel & """ from """ & baseName & """ could not be fully analyzed: " & Err.Description & " (Err.Number=" & Err.Number & ")" & vbCrLf & "The raw region data was still saved to """ & wbFullPath & """; other regions in this file will continue to be processed.", vbExclamation, "debugAll: .spe import"
    Call ScreenOff
    testMacro = vbNullString
    Resume SPE_WriteOneRegion_SaveAndClose

SPE_WriteOneRegion_SaveAndClose:
    On Error GoTo 0     ' v9.07: disarm CLAM2Err - a failing Close must not loop back into it
    Application.DisplayAlerts = False
    If WorkbookOpen(mid$(wbFullPath, InStrRev(wbFullPath, backSlash) + 1)) Then
        Workbooks(mid$(wbFullPath, InStrRev(wbFullPath, backSlash) + 1)).Close SaveChanges:=True
    End If
    Application.DisplayAlerts = True
End Sub

Sub VGD_ImportSplit(ByVal path As String)
' Used by debugAll's batch modes (modex=1/2), in place of Workbooks.Open,
' since .vgd is not an Excel-openable format either. Unlike SPE_ImportSplit
' above, this deliberately does NOT call CLAM2: a .vgd snapshot carries no
' photon energy (see ImportVGD's own header comment), and KeBL's photon-
' energy InputBox has no silent-skip path under testMacro="debug" the way
' ElemXPS's does - it only skips prompting when Cells(1,2) already holds a
' "PE: <value> eV" string, which a raw KE/eV import never has. Running
' CLAM2 here would therefore pop an unattended InputBox once per file, which
' defeats batch automation - so this only creates and saves the raw KE/eV
' workbook, exactly like the interactive ImportVGD, and leaves running the
' analysis macro (with its photon-energy prompt) to the user afterward.
    Dim fileBytes() As Byte, axesData() As Byte, spaceData() As Byte, yData() As Byte
    Dim npts As Long, startKE As Double, stepKE As Double
    Dim n As Long
    Dim baseName As String, slashPos As Long, dotPos As Long, destFolder As String
    Dim wbFullPath As String, wbNameOnEntry As String

    ' Same "no workbook open at all" case as SPE_ImportSplit above - see its
    ' comment for why this must check Is Nothing rather than assume
    ' ActiveWorkbook.Name is safe to read.
    wbNameOnEntry = ""
    If Not ActiveWorkbook Is Nothing Then wbNameOnEntry = ActiveWorkbook.Name
    On Error GoTo VGDImportSplit_Err

    fileBytes = ReadFileBytes(path)
    axesData = CFB_ReadStream(fileBytes, "VGDataAxes")
    spaceData = CFB_ReadStream(fileBytes, "VGSpaceAxes")
    yData = CFB_ReadStream(fileBytes, "VGData")

    npts = CLng(CFB_U32(axesData, 20))
    If npts < 1 Then
        Err.Raise vbObjectError + 30, "VGD_ImportSplit", "Could not determine the number of data points from VGDataAxes."
    End If

    startKE = BytesToDoubleLE(spaceData, 30)
    stepKE = BytesToDoubleLE(spaceData, 38)

    baseName = path
    slashPos = InStrRev(baseName, backSlash)
    If slashPos > 0 Then
        destFolder = mid$(baseName, 1, slashPos)
        baseName = mid$(baseName, slashPos + 1)
    Else
        destFolder = ""
    End If
    dotPos = InStrRev(baseName, ".")
    If dotPos > 0 Then baseName = mid$(baseName, 1, dotPos - 1)

    wbFullPath = destFolder & baseName & ".xlsx"

    Workbooks.Add
    Call ScreenOff
    If Application.OperatingSystem Like "*Mac*" Then grantFileAccess (Array(wbFullPath))
    Application.DisplayAlerts = False
    ActiveWorkbook.SaveAs Filename:=wbFullPath, FileFormat:=xlOpenXMLWorkbook
    Call ScreenOff
    Application.DisplayAlerts = True

    Cells(1, 1).Value = "KE/eV"
    Cells(1, 2).Value = "Imported from " & baseName & ".VGD (Avantage)"

    Dim outArr() As Variant
    ReDim outArr(1 To npts, 1 To 2)
    For n = 1 To npts
        outArr(n, 1) = startKE + (n - 1) * stepKE
        outArr(n, 2) = BytesToDoubleLE(yData, (n - 1) * 8)
    Next n
    Range(Cells(2, 1), Cells(1 + npts, 2)).Value = outArr

    Application.DisplayAlerts = False
    ActiveWorkbook.Save
    Workbooks(ActiveWorkbook.Name).Close SaveChanges:=False
    Application.DisplayAlerts = True

    If WorkbookOpen(wbNameOnEntry) Then Workbooks(wbNameOnEntry).Activate
    Exit Sub

VGDImportSplit_Err:
    MsgBox "Could not import """ & path & """: " & Err.Description, vbExclamation, "debugAll: .vgd import"
    Call ScreenOff
    On Error Resume Next
    If WorkbookOpen(wbNameOnEntry) Then Workbooks(wbNameOnEntry).Activate
    Call ScreenOff
    On Error GoTo 0
End Sub

Sub VMS_ImportSplit(ByVal path As String)
' MultiPak VAMAS text exports (.vms/.iso) ARE just plain text (ISO 14976 -
' one field per line), but neither extension is a document type Mac Excel
' recognizes, so they hit the exact fallback already documented at this
' Sub's own call site in debugAll: an unrecognized format falling through to
' Workbooks.Open pops Excel's own native file-open/converter prompt instead
' of silently importing the text - the "one more selection dialogue" (this
' one filtered to text-ish files, since that's what Excel's own fallback
' panel shows for content it can't otherwise identify) reported appearing
' AFTER the file was already chosen in Select_File_Or_Files_Mac's own
' picker. Sidestep Workbooks.Open entirely for .vms/.iso, the same way
' SPE_ImportSplit/VGD_ImportSplit already do for .spe/.vgd - but far more
' simply here, since there is no binary layout to decode: just read the
' file's lines directly into a fresh sheet's column A with ordinary VBA
' line-based I/O, reproducing exactly the "one line per row" shape Excel's
' own native text-file Open would have produced. LoadVAMAS (reached via the
' normal CLAM2 pipeline below, same as for any manually-opened VAMAS text
' file on Windows) does all the actual VAMAS parsing and its own multi-
' region sheet splitting from there - nothing VAMAS-specific is duplicated
' in this Sub.
    Dim fileNum As Integer, oneLine As String, rowIdx As Long
    Dim baseName As String, slashPos As Long, dotPos As Long, destFolder As String, wbFullPath As String
    Dim sheetNameNew As String, wbNameOnEntry As String
    Dim lineBuf() As Variant, bufCap As Long, li As Long, outArr() As Variant

    wbNameOnEntry = ""
    If Not ActiveWorkbook Is Nothing Then wbNameOnEntry = ActiveWorkbook.Name
    On Error GoTo VMSImportSplit_Err

    baseName = path
    slashPos = InStrRev(baseName, backSlash)
    If slashPos > 0 Then
        destFolder = mid$(baseName, 1, slashPos)
        baseName = mid$(baseName, slashPos + 1)
    Else
        destFolder = ""
    End If
    dotPos = InStrRev(baseName, ".")
    If dotPos > 0 Then baseName = mid$(baseName, 1, dotPos - 1)

    sheetNameNew = baseName
    If Len(sheetNameNew) > 31 Then sheetNameNew = mid$(sheetNameNew, 1, 31)

    Workbooks.Add
    Call ScreenOff
    ActiveSheet.Name = sheetNameNew

    ' v9.07: same Line Input splitting as before (so every line lands in the
    ' same row as it always did), but buffered and written to column A in ONE
    ' Range.Value transfer instead of one cell write per line - a VAMAS file
    ' is thousands of lines, and each single-cell write is a slow round trip
    ' on Mac Excel. Excel parses each string exactly as a per-cell write does.
    fileNum = FreeFile
    Open path For Input As #fileNum
    rowIdx = 0
    bufCap = 4096
    ReDim lineBuf(1 To bufCap)
    Do While Not EOF(fileNum)
        Line Input #fileNum, oneLine
        oneLine = Replace(Replace(oneLine, vbCr, ""), vbLf, "")    ' v9.08: CR+LF files read on Mac
        rowIdx = rowIdx + 1
        If rowIdx > bufCap Then
            bufCap = bufCap * 2
            ReDim Preserve lineBuf(1 To bufCap)
        End If
        lineBuf(rowIdx) = oneLine
    Loop
    Close #fileNum
    If rowIdx > 0 Then
        ReDim outArr(1 To rowIdx, 1 To 1)
        For li = 1 To rowIdx
            outArr(li, 1) = lineBuf(li)
        Next li
        Range(Cells(1, 1), Cells(rowIdx, 1)).Value = outArr
    End If
    Erase lineBuf

    ' Give the workbook a real saved path/name BEFORE Call CLAM2 - a brand
    ' new Workbooks.Add'd workbook has no Path yet, and SheetNameAnalysis's
    ' own "If Len(ActiveWorkbook.Path) < 2" check falls through to
    ' Application.Dialogs(xlDialogSaveAs).Show otherwise: a second,
    ' different interactive dialog blocking unattended batch use, distinct
    ' from (but just as disruptive as) the Workbooks.Open fallback prompt
    ' this whole Sub exists to avoid in the first place.
    If Len(baseName) > 25 Then baseName = mid$(baseName, 1, 25)
    wbFullPath = destFolder & baseName & ".xlsx"
    If Application.OperatingSystem Like "*Mac*" Then grantFileAccess (Array(wbFullPath))
    Application.DisplayAlerts = False
    ActiveWorkbook.SaveAs Filename:=wbFullPath, FileFormat:=xlOpenXMLWorkbook
    Call ScreenOff
    Application.DisplayAlerts = True

    ' v9.07: local trap around CLAM2 only (same reason as SPE_WriteOneRegion's
    ' CLAM2Err) - an analysis error in this file used to jump straight to
    ' VMSImportSplit_Err, leaving this workbook open and unsaved and
    ' testMacro stuck at "debug" for the next file in the batch.
    On Error GoTo VMS_CLAM2Err
    testMacro = "debug"
    Call CLAM2
    testMacro = vbNullString
    GoTo VMS_SaveAndClose

VMS_CLAM2Err:
    MsgBox """" & baseName & """ could not be fully analyzed: " & Err.Description & " (Err.Number=" & Err.Number & ")" & vbCrLf & "The raw data was still saved to """ & wbFullPath & """; the remaining files will continue to be processed.", vbExclamation, "debugAll: .vms import"
    Call ScreenOff
    testMacro = vbNullString
    Resume VMS_SaveAndClose

VMS_SaveAndClose:
    On Error GoTo VMSImportSplit_Err
    Application.DisplayAlerts = False
    If WorkbookOpen(mid$(wbFullPath, InStrRev(wbFullPath, backSlash) + 1)) Then
        Workbooks(mid$(wbFullPath, InStrRev(wbFullPath, backSlash) + 1)).Close SaveChanges:=True
    End If
    Application.DisplayAlerts = True

    If WorkbookOpen(wbNameOnEntry) Then Workbooks(wbNameOnEntry).Activate
    Exit Sub

VMSImportSplit_Err:
    MsgBox "Could not import """ & path & """: " & Err.Description, vbExclamation, "debugAll: .vms import"
    Call ScreenOff
    On Error Resume Next
    If WorkbookOpen(wbNameOnEntry) Then Workbooks(wbNameOnEntry).Activate
    Call ScreenOff
    On Error GoTo 0
End Sub

Sub ImportSPE()
' Converts one or more PHI MultiPak .spe files into genuine VAMAS
' (ISO 14976) text, loaded straight into a new worksheet, then hands off to
' the exact same Call CLAM2 -> SheetNameAnalysis -> TargetDataAnalysis ->
' LoadVAMAS path a real, manually-opened .vms file already goes through -
' no separate/duplicate VAMAS parsing logic is added here.
'
' .spe itself is a documented-enough, self-contained ASCII-header format (a
' "SOFH"..."EOFH" block of "Key: value" lines, including this region's own
' photon energy and BE window) followed by a binary Y-intensity array per
' region (float64 big-endian if the header says "Platform: UNIX", float32
' little-endian if "Platform: PC"). Both the header field layout and the
' binary array's exact byte offsets (region-header size, and whether a
' trailer separates regions) were reverse-engineered and validated against
' 6 real sample files by decoding real, recognizable XPS peak shapes, then
' cross-checked field-for-field against real MultiPak-exported .vms files
' for the same spectra (matching on every field LoadVAMAS actually reads,
' after correcting two byte-offset mistakes that first-pass "the spectrum
' still looks plausible" smoothness checks alone had missed).
    Dim OpenFileName As Variant, target As Variant
    Dim wbName As String

    ' backSlash is only ever set as a side effect of CLAM2 having run first
    ' (see CLAM2's own Application.OperatingSystem check) - initialize it
    ' here too so this Sub works even if called before CLAM2 ever runs.
    If Len(backSlash) = 0 Then
        If Application.OperatingSystem Like "*Mac*" Then
            backSlash = "/"
        Else
            backSlash = "\"
        End If
    End If

    If backSlash = "/" Then
        OpenFileName = Select_File_Or_Files_Mac("spe")
        Call ScreenOff
    Else
        If mid$(ActiveWorkbook.Path, 1, 1) <> "\" Then
            ChDrive mid$(ActiveWorkbook.Path, 1, 1)
            ChDir ActiveWorkbook.Path
        End If
        OpenFileName = Application.GetOpenFilename(FileFilter:="PHI MultiPak SPE Files (*.spe;*.SPE), *.spe;*.SPE", Title:="Please select file(s)", MultiSelect:=True)
        Call ScreenOff
    End If
    ' Same MultiSelect single-file quirk documented elsewhere in this file:
    ' picking exactly one file can return a bare String instead of a
    ' 1-element array.
    If TypeName(OpenFileName) = "String" Then OpenFileName = Array(OpenFileName)
    If Not IsArray(OpenFileName) Then Call RestoreAppState: Exit Sub
    If UBound(OpenFileName) < 0 Then Call RestoreAppState: Exit Sub

    wbName = ActiveWorkbook.Name

    For Each target In OpenFileName
        ' TEMPORARY DIAGNOSTIC: error trap disabled so an "Overflow" (or any
        ' other) error raised inside ImportSPE_OneFile/CLAM2 surfaces as
        ' VBA's own native runtime-error dialog (with a "Debug" button that
        ' highlights the exact failing line), instead of being swallowed
        ' into the generic MsgBox below. Re-enable the "On Error GoTo
        ' SkipSPEFile" line once the failing line has been identified.
        'On Error GoTo SkipSPEFile
        Call ImportSPE_OneFile(CStr(target))
SkipSPEFile:
        If Err.Number <> 0 Then
            MsgBox "Could not import """ & target & """: " & Err.Description, vbExclamation, "ImportSPE"
            Call ScreenOff
            Err.Clear
        End If
    Next target

    If WorkbookOpen(wbName) Then Workbooks(wbName).Activate
End Sub

Sub ImportSPE_OneFile(ByVal path As String)
    Dim fileBytes() As Byte, eofhPos As Long, tailStart As Long
    Dim headerText As String, headerLines() As String
    Dim noRegIdx As Long, noReg As Long
    Dim i As Long, colonPos As Long, lineKey As String, gotRegions As Long, r As Long
    Dim regionLines() As String

    fileBytes = ReadFileBytes(path)

    eofhPos = FindBytes4(fileBytes, 69, 79, 70, 72, 1)   ' "EOFH"
    If eofhPos = 0 Then
        Err.Raise vbObjectError + 20, "ImportSPE_OneFile", "Could not find the EOFH marker - not a recognized PHI MultiPak .spe file."
    End If

    headerText = BytesToAsciiString(fileBytes, 1, eofhPos - 1)
    headerLines = SplitLinesSafe(headerText)

    tailStart = eofhPos + 4
    Do While tailStart <= UBound(fileBytes) And (fileBytes(tailStart) = 13 Or fileBytes(tailStart) = 10)
        tailStart = tailStart + 1
    Loop

    noRegIdx = SPE_FindLastNoSpectralRegIdx(headerLines)
    If noRegIdx = -1 Then
        Err.Raise vbObjectError + 21, "ImportSPE_OneFile", "No 'NoSpectralReg:' field found in the .spe header."
    End If
    noReg = CLng(Trim$(mid$(headerLines(noRegIdx), InStr(headerLines(noRegIdx), ":") + 1)))
    If noReg < 1 Then
        Err.Raise vbObjectError + 22, "ImportSPE_OneFile", "This .spe file declares zero spectral regions."
    End If

    ReDim regionLines(1 To noReg)
    gotRegions = 0
    For i = noRegIdx + 1 To UBound(headerLines)
        If gotRegions >= noReg Then Exit For
        colonPos = InStr(headerLines(i), ":")
        If colonPos > 0 Then
            lineKey = Trim$(mid$(headerLines(i), 1, colonPos - 1))
            If StrComp(lineKey, "SpectralRegDef", vbTextCompare) = 0 Then
                gotRegions = gotRegions + 1
                regionLines(gotRegions) = Trim$(mid$(headerLines(i), colonPos + 1))
            End If
        End If
    Next i
    If gotRegions < noReg Then
        Err.Raise vbObjectError + 23, "ImportSPE_OneFile", "Expected " & noReg & " 'SpectralRegDef:' lines but only found " & gotRegions & "."
    End If

    ' Per-region scalar fields, parsed from "SpectralRegDef: idx flag Name
    ' AtomicNum Npts Step Start1 Stop1 Start2 Stop2 Sensitivity PassEnergy Mode"
    Dim regName() As String, regAtomicNum() As Long, regNpts() As Long
    Dim regStep() As Double, regStart() As Double, regSens() As Double, regPassEnergy() As Double
    Dim toks As Variant
    ReDim regName(1 To noReg): ReDim regAtomicNum(1 To noReg): ReDim regNpts(1 To noReg)
    ReDim regStep(1 To noReg): ReDim regStart(1 To noReg): ReDim regSens(1 To noReg): ReDim regPassEnergy(1 To noReg)
    For r = 1 To noReg
        toks = TokenizeWS(regionLines(r))
        regName(r) = toks(2)
        regAtomicNum(r) = CLng(toks(3))
        regNpts(r) = CLng(toks(4))
        regStep(r) = CDbl(toks(5))
        regStart(r) = CDbl(toks(6))
        regSens(r) = CDbl(toks(10))
        regPassEnergy(r) = CDbl(toks(11))
    Next r

    Dim platform As String, isPC As Boolean
    platform = SPE_LastValue(headerLines, "Platform", "PC")
    isPC = (StrComp(platform, "PC", vbTextCompare) <> 0) = False   ' isPC = True iff platform = "PC"

    ' Region-header size and inter-region gap, in bytes - reverse-engineered
    ' and confirmed against real .vms exports of 6 sample files (2 platform
    ' variants, 1/2/3-region files, narrow + wide-survey regions):
    '   PC (float32, little-endian): header = 16 + 96*NoSpectralReg, then
    '     every region's data is back-to-back with NO trailer in between.
    '   UNIX (float64, big-endian, an older/simpler export variant): header
    '     = 104*NoSpectralReg, with a 4-byte trailer after each region.
    Dim headerLen As Long, elemSize As Long, interTrailer As Long
    If isPC Then
        headerLen = 16 + 96 * noReg
        elemSize = 4
        interTrailer = 0
    Else
        headerLen = 104 * noReg
        elemSize = 8
        interTrailer = 4
    End If

    ' ---- metadata used only for cosmetic/free-text VAMAS fields ----
    Dim xraySrc As String, peVal As Double, srcElement As String, srcMode As String, xToks As Variant
    Dim xrayPower As Double, beamDia As Double, srcAngle As Double, wfVal As Double
    Dim analyserMode As String, instrument As String, operatorName As String
    Dim intensityCal As String, icToks As Variant
    Dim platenLines As Variant, platen1 As String, platen2 As String
    Dim acqDate As String, dToks As Variant, yearStr As String, monthStr As String, dayStr As String

    xraySrc = SPE_LastValue(headerLines, "XraySource", "Al 1486.6 mono")
    peVal = SPE_ExtractFirstNumber(xraySrc, 1486.6)
    xToks = TokenizeWS(xraySrc)
    srcElement = xToks(0)
    srcMode = xToks(UBound(xToks))
    xrayPower = SPE_ExtractFirstNumber(SPE_LastValue(headerLines, "XrayPower", "0"), 0)
    beamDia = SPE_ExtractFirstNumber(SPE_LastValue(headerLines, "XrayBeamDiameter", "0"), 0)
    srcAngle = SPE_ExtractFirstNumber(SPE_LastValue(headerLines, "SourceAnalyserAngle", "0"), 0)
    wfVal = SPE_ExtractFirstNumber(SPE_LastValue(headerLines, "AnalyserWorkFcn", "4.0"), 4#)
    analyserMode = SPE_LastValue(headerLines, "AnalyserMode", "FAT")
    instrument = SPE_LastValue(headerLines, "InstrumentModel", "PHI Instrument")
    operatorName = SPE_LastValue(headerLines, "Operator", "")
    icToks = TokenizeWS(SPE_LastValue(headerLines, "IntensityCalCoeff", "50.000 0.371"))
    If UBound(icToks) >= 1 Then
        intensityCal = CStr(CDbl(icToks(0))) & " " & CStr(CDbl(icToks(1)))
    Else
        intensityCal = "50 0.371"
    End If
    platenLines = SPE_AllValues(headerLines, "PlatenDesc")
    platen1 = ""
    If UBound(platenLines) >= 0 Then platen1 = platenLines(0)
    platen2 = platen1   ' matches observed real-export behavior: 2nd line repeats the 1st when present, blank otherwise

    acqDate = SPE_LastValue(headerLines, "AcqFileDate", SPE_LastValue(headerLines, "FileDate", ""))
    dToks = Split(Trim$(acqDate), " ")
    yearStr = "": monthStr = "": dayStr = ""
    If UBound(dToks) >= 2 Then
        yearStr = dToks(0): monthStr = dToks(1): dayStr = dToks(2)
    End If

    ' ---- assemble the VAMAS text as a (rows x 1) Variant array ----
    Dim totalLines As Long, sumNpts As Long
    sumNpts = 0
    For r = 1 To noReg: sumNpts = sumNpts + regNpts(r): Next r
    totalLines = 20 + 50 * noReg + sumNpts   ' 18-line file header + 2 trailer lines + 50 fixed lines/region

    Dim vmsArr() As Variant, rowIdx As Long
    ReDim vmsArr(1 To totalLines, 1 To 1)
    rowIdx = 1

    Dim expIdField As String
    If Len(yearStr) > 0 And isPC Then
        ' Real PC-platform exports use a YYYYMMDD "experiment ID"; the older
        ' UNIX-platform sample kept this field blank even though it also had
        ' a usable date, so this is gated on platform to match both.
        expIdField = yearStr & Format(Val(monthStr), "00") & Format(Val(dayStr), "00") & " "
    Else
        expIdField = " "
    End If

    vmsArr(1, 1) = "VAMAS Surface Chemical Analysis Standard Data Transfer Format 1988 May 4"
    vmsArr(2, 1) = "Ulvac-Phi,Inc."
    vmsArr(3, 1) = instrument & " "
    vmsArr(4, 1) = IIf(Len(operatorName) > 0, operatorName & " ", " ")
    vmsArr(5, 1) = expIdField
    vmsArr(6, 1) = 3
    vmsArr(7, 1) = "exported from PHI-MultiPak"
    vmsArr(8, 1) = IIf(Len(platen1) > 0, platen1 & " ", " ")
    vmsArr(9, 1) = IIf(Len(platen2) > 0, platen2 & " ", " ")
    vmsArr(10, 1) = "NORM"
    vmsArr(11, 1) = "REGULAR"
    vmsArr(12, 1) = noReg & " "
    vmsArr(13, 1) = 0: vmsArr(14, 1) = 0: vmsArr(15, 1) = 0: vmsArr(16, 1) = 0: vmsArr(17, 1) = 0
    vmsArr(18, 1) = noReg & " "
    rowIdx = 19

    Dim pos As Long, n As Long, yVal As Double, species As String, transition As String
    Dim m As String, ci As Long
    Dim minRow As Long, maxRow As Long, minV As Double, maxV As Double
    pos = tailStart + headerLen   ' 1-based VBA index of region 1's first data byte
    For r = 1 To noReg
        vmsArr(rowIdx, 1) = "Block No." & r & " ": rowIdx = rowIdx + 1
        vmsArr(rowIdx, 1) = "Sample ID : 1": rowIdx = rowIdx + 1
        vmsArr(rowIdx, 1) = yearStr & " ": rowIdx = rowIdx + 1
        vmsArr(rowIdx, 1) = monthStr & " ": rowIdx = rowIdx + 1
        vmsArr(rowIdx, 1) = dayStr & " ": rowIdx = rowIdx + 1
        vmsArr(rowIdx, 1) = "-1": rowIdx = rowIdx + 1
        vmsArr(rowIdx, 1) = "-1": rowIdx = rowIdx + 1
        vmsArr(rowIdx, 1) = "-1": rowIdx = rowIdx + 1
        vmsArr(rowIdx, 1) = "-1": rowIdx = rowIdx + 1
        vmsArr(rowIdx, 1) = 2: rowIdx = rowIdx + 1
        vmsArr(rowIdx, 1) = "IntensityCalCoeff: " & intensityCal & " ": rowIdx = rowIdx + 1
        vmsArr(rowIdx, 1) = 0: rowIdx = rowIdx + 1
        vmsArr(rowIdx, 1) = "XPS": rowIdx = rowIdx + 1
        vmsArr(rowIdx, 1) = srcElement & " " & srcMode: rowIdx = rowIdx + 1
        vmsArr(rowIdx, 1) = peVal: rowIdx = rowIdx + 1
        vmsArr(rowIdx, 1) = xrayPower: rowIdx = rowIdx + 1
        vmsArr(rowIdx, 1) = beamDia: rowIdx = rowIdx + 1
        vmsArr(rowIdx, 1) = beamDia: rowIdx = rowIdx + 1
        vmsArr(rowIdx, 1) = 0: rowIdx = rowIdx + 1
        vmsArr(rowIdx, 1) = 90: rowIdx = rowIdx + 1
        vmsArr(rowIdx, 1) = analyserMode: rowIdx = rowIdx + 1
        vmsArr(rowIdx, 1) = regPassEnergy(r): rowIdx = rowIdx + 1
        vmsArr(rowIdx, 1) = 5: rowIdx = rowIdx + 1
        vmsArr(rowIdx, 1) = wfVal: rowIdx = rowIdx + 1
        vmsArr(rowIdx, 1) = 0: rowIdx = rowIdx + 1
        vmsArr(rowIdx, 1) = 200: rowIdx = rowIdx + 1
        vmsArr(rowIdx, 1) = 200: rowIdx = rowIdx + 1
        vmsArr(rowIdx, 1) = srcAngle: rowIdx = rowIdx + 1
        vmsArr(rowIdx, 1) = 270: rowIdx = rowIdx + 1

        If regAtomicNum(r) = 111 Then   ' 111 is the sentinel for a wide "Survey" region
            species = "Sur": transition = ""
        Else
            m = regName(r)
            species = ""
            ci = 1
            Do While ci <= Len(m) And mid$(m, ci, 1) Like "[A-Za-z]"
                ci = ci + 1
            Loop
            species = mid$(m, 1, ci - 1)
            transition = mid$(m, ci)
        End If
        vmsArr(rowIdx, 1) = species: rowIdx = rowIdx + 1
        vmsArr(rowIdx, 1) = transition: rowIdx = rowIdx + 1
        vmsArr(rowIdx, 1) = "-1": rowIdx = rowIdx + 1
        vmsArr(rowIdx, 1) = "Binding Energy": rowIdx = rowIdx + 1
        vmsArr(rowIdx, 1) = "eV": rowIdx = rowIdx + 1
        vmsArr(rowIdx, 1) = regStart(r): rowIdx = rowIdx + 1
        vmsArr(rowIdx, 1) = regStep(r): rowIdx = rowIdx + 1
        vmsArr(rowIdx, 1) = 1: rowIdx = rowIdx + 1
        vmsArr(rowIdx, 1) = "Intensity": rowIdx = rowIdx + 1
        vmsArr(rowIdx, 1) = "c/s": rowIdx = rowIdx + 1
        vmsArr(rowIdx, 1) = "pulse counting": rowIdx = rowIdx + 1
        vmsArr(rowIdx, 1) = regSens(r): rowIdx = rowIdx + 1
        vmsArr(rowIdx, 1) = 1: rowIdx = rowIdx + 1
        vmsArr(rowIdx, 1) = 0: rowIdx = rowIdx + 1
        vmsArr(rowIdx, 1) = 25: rowIdx = rowIdx + 1
        vmsArr(rowIdx, 1) = 90: rowIdx = rowIdx + 1
        vmsArr(rowIdx, 1) = -0.002: rowIdx = rowIdx + 1
        vmsArr(rowIdx, 1) = 0: rowIdx = rowIdx + 1
        vmsArr(rowIdx, 1) = regNpts(r): rowIdx = rowIdx + 1

        minRow = rowIdx: rowIdx = rowIdx + 1   ' min/max ordinate placeholders, filled in after the data loop
        maxRow = rowIdx: rowIdx = rowIdx + 1

        minV = 0: maxV = 0
        For n = 1 To regNpts(r)
            If isPC Then
                yVal = BytesToSingleLE(fileBytes, pos - 1 + (n - 1) * elemSize)
            Else
                yVal = BytesToDoubleBE(fileBytes, pos - 1 + (n - 1) * elemSize)
            End If
            vmsArr(rowIdx, 1) = yVal
            rowIdx = rowIdx + 1
            If n = 1 Then
                minV = yVal: maxV = yVal
            Else
                If yVal < minV Then minV = yVal
                If yVal > maxV Then maxV = yVal
            End If
        Next n
        vmsArr(minRow, 1) = minV
        vmsArr(maxRow, 1) = maxV

        pos = pos + regNpts(r) * elemSize
        If r < noReg Then pos = pos + interTrailer
    Next r

    vmsArr(rowIdx, 1) = "end of experiment": rowIdx = rowIdx + 1
    vmsArr(rowIdx, 1) = ""

    Dim baseName As String, slashPos As Long, dotPos As Long
    baseName = path
    slashPos = InStrRev(baseName, backSlash)
    If slashPos > 0 Then baseName = mid$(baseName, slashPos + 1)
    dotPos = InStrRev(baseName, ".")
    If dotPos > 0 Then baseName = mid$(baseName, 1, dotPos - 1)
    If Len(baseName) > 25 Then baseName = mid$(baseName, 1, 25)

    Dim sheetNameNew As String
    sheetNameNew = "Vamas_" & baseName
    If ExistSheet(sheetNameNew) Then
        Application.DisplayAlerts = False
        Worksheets(sheetNameNew).Delete
        Application.DisplayAlerts = True
    End If
    Worksheets.Add().Name = sheetNameNew
    Worksheets(sheetNameNew).Activate
    Range(Cells(1, 1), Cells(totalLines, 1)).Value = vmsArr

    testMacro = vbNullString
    Call CLAM2
End Sub

Sub ImportVGD()
' Converts one or more Thermo Avantage .vgd files directly into this
' codebase's native raw-KE worksheet format (Cells(1,1)="KE/eV", energy in
' column A, intensity in column B from row 2) - the same shape TargetData-
' Analysis's "E/eV" dispatch (-> KeBL) already reads for any manually
' entered/imported spectrum, so the normal analysis macro can just be run
' on the resulting sheet afterward exactly as it would on hand-typed data.
'
' Unlike .spe, a .vgd snapshot does not carry the photon energy or work
' function used to acquire it (those live only in the separate, not-
' provided, Avantage "Experiment.VGX" project file) - so this deliberately
' does NOT attempt to build a VAMAS block (which needs that energy) and
' instead leaves photon energy to be entered the same way this pipeline
' already asks for it on any other raw KE import (KeBL's own InputBox).
'
' .vgd itself is an MS-CFB ("OLE2") container; see CFB_ReadStream above for
' the reader. The three streams used here (VGDataAxes for point count,
' VGSpaceAxes for start/step kinetic energy, VGData for the Y-intensity
' array) were reverse-engineered and cross-validated across 7 real sample
' files - point count and Y-values by directly decoding recognizable peak
' shapes, and the KE start/step fields by checking that the implied photon
' energy (from each region's own known BE line position) came out
' consistent across all 7 spectra, which a synchrotron beamline experiment
' run at one fixed photon energy should - and did.
    Dim OpenFileName As Variant, target As Variant
    Dim wbName As String

    ' backSlash is only ever set as a side effect of CLAM2 having run first
    ' (see CLAM2's own Application.OperatingSystem check) - initialize it
    ' here too so this Sub works even if called before CLAM2 ever runs.
    If Len(backSlash) = 0 Then
        If Application.OperatingSystem Like "*Mac*" Then
            backSlash = "/"
        Else
            backSlash = "\"
        End If
    End If

    If backSlash = "/" Then
        OpenFileName = Select_File_Or_Files_Mac("vgd")
        Call ScreenOff
    Else
        If mid$(ActiveWorkbook.Path, 1, 1) <> "\" Then
            ChDrive mid$(ActiveWorkbook.Path, 1, 1)
            ChDir ActiveWorkbook.Path
        End If
        OpenFileName = Application.GetOpenFilename(FileFilter:="Avantage VGD Files (*.vgd;*.VGD), *.vgd;*.VGD", Title:="Please select file(s)", MultiSelect:=True)
        Call ScreenOff
    End If
    If TypeName(OpenFileName) = "String" Then OpenFileName = Array(OpenFileName)
    If Not IsArray(OpenFileName) Then Call RestoreAppState: Exit Sub
    If UBound(OpenFileName) < 0 Then Call RestoreAppState: Exit Sub

    wbName = ActiveWorkbook.Name

    For Each target In OpenFileName
        On Error GoTo SkipVGDFile
        Call ImportVGD_OneFile(CStr(target))
SkipVGDFile:
        If Err.Number <> 0 Then
            MsgBox "Could not import """ & target & """: " & Err.Description, vbExclamation, "ImportVGD"
            Call ScreenOff
            Err.Clear
        End If
    Next target

    If WorkbookOpen(wbName) Then Workbooks(wbName).Activate
    Call ScreenOff
    MsgBox "VGD import complete. Run the normal analysis macro on each new sheet to continue - you'll be prompted for photon energy the same as any other manually imported KE data.", vbInformation
End Sub

Sub ImportVGD_OneFile(ByVal path As String)
    Dim fileBytes() As Byte, axesData() As Byte, spaceData() As Byte, yData() As Byte
    Dim npts As Long, startKE As Double, stepKE As Double
    Dim n As Long

    fileBytes = ReadFileBytes(path)
    axesData = CFB_ReadStream(fileBytes, "VGDataAxes")
    spaceData = CFB_ReadStream(fileBytes, "VGSpaceAxes")
    yData = CFB_ReadStream(fileBytes, "VGData")

    ' VGDataAxes: 6 x int32 LE = [flag, 1, startIndex, endIndex, 1, npts]
    npts = CLng(CFB_U32(axesData, 20))
    If npts < 1 Then
        Err.Raise vbObjectError + 30, "ImportVGD_OneFile", "Could not determine the number of data points from VGDataAxes."
    End If

    ' VGSpaceAxes: start-KE (float64 LE) at byte offset 30, step-KE at 38
    startKE = BytesToDoubleLE(spaceData, 30)
    stepKE = BytesToDoubleLE(spaceData, 38)

    Dim baseName As String, slashPos As Long, dotPos As Long
    baseName = path
    slashPos = InStrRev(baseName, backSlash)
    If slashPos > 0 Then baseName = mid$(baseName, slashPos + 1)
    dotPos = InStrRev(baseName, ".")
    If dotPos > 0 Then baseName = mid$(baseName, 1, dotPos - 1)

    Dim sheetNameNew As String
    sheetNameNew = baseName
    If Len(sheetNameNew) > 25 Then sheetNameNew = mid$(sheetNameNew, 1, 25)
    If ExistSheet(sheetNameNew) Then
        Application.DisplayAlerts = False
        Worksheets(sheetNameNew).Delete
        Application.DisplayAlerts = True
    End If
    Worksheets.Add().Name = sheetNameNew
    Worksheets(sheetNameNew).Activate

    Cells(1, 1).Value = "KE/eV"
    Cells(1, 2).Value = "Imported from " & baseName & ".VGD (Avantage)"

    Dim outArr() As Variant
    ReDim outArr(1 To npts, 1 To 2)
    For n = 1 To npts
        outArr(n, 1) = startKE + (n - 1) * stepKE
        outArr(n, 2) = BytesToDoubleLE(yData, (n - 1) * 8)
    Next n
    Range(Cells(2, 1), Cells(1 + npts, 2)).Value = outArr
End Sub

' ---- SPECS SpecsLab Prodigy ".xy" import (added in v9.07) -----------------
' SpecsLab Prodigy's ASCII ".xy" export is a plain-text format: "# Key: value"
' comment lines describing each region (Region, Analysis Method, Excitation
' Energy, Pass Energy, Eff. Workfunction, Values/Curve, ...), a
' "# Cycle: c, Curve: k[, Scan: s]" line, then one "energy  intensity" pair
' per line, blocks separated by blank lines. A file-level "# Energy Axis:"
' line says whether the energy column is kinetic or binding energy (Prodigy's
' default is kinetic energy when that line is absent).
'
' Same approach as ImportSPE: each region is converted into genuine VAMAS
' (ISO 14976) text using exactly the block template ImportSPE_OneFile/
' SPE_WriteOneRegion already validated against LoadVAMAS, then handed to the
' normal CLAM2 -> SheetNameAnalysis -> TargetDataAnalysis -> LoadVAMAS
' pipeline - no separate analysis path, and the photon energy is carried in
' the VAMAS block, so batch runs need no photon-energy prompt.
'
' Energy-axis handling:
'  - XPS data exported on a kinetic-energy axis is written as binding energy
'    using Prodigy's own relation BE = hv - KE - (Eff. Workfunction), so the
'    BE scale matches what Prodigy itself displays for the same spectrum.
'  - UPS data (Analysis Method contains "UPS", or hv < 100 eV) and AES data
'    are kept on their native kinetic-energy axis, since the UPS analyses in
'    this code (secondary-electron cutoff, Fermi edge) work from KE.
'  - Data already exported on a binding-energy axis is written as is.
' Repeated blocks of the same region and cycle (Prodigy's "separate scans"
' export) are averaged point by point (correct for counts/s data); a
' different cycle number starts a new region, labelled "<region>_c<cycle>".

Function XY_ReadFileText(ByVal path As String) As String
' Whole-file read as a Byte array (ReadFileBytes, the same route the .spe
' importer uses), converted one byte per character. v9.07 fix: the first
' version did "Get #f, 1, <String>", which on Mac Excel does not map one file
' byte to one character, so no line was ever recognized and every .xy file
' failed with "No energy/intensity data blocks were found".
' A UTF-8 byte-order mark is skipped; a UTF-16LE file (FF FE BOM) is read by
' taking the low byte of each 2-byte character (Prodigy writes plain ASCII).
    Dim b() As Byte, n As Long, i As Long, k As Long, i0 As Long, stp As Long, s As String
    b = ReadFileBytes(path)
    On Error Resume Next
    n = UBound(b)                       ' an empty file gives an unallocated array
    If Err.Number <> 0 Then n = 0
    On Error GoTo 0
    If n = 0 Then Exit Function
    i0 = 1: stp = 1
    If n >= 3 Then
        If b(1) = &HEF And b(2) = &HBB And b(3) = &HBF Then i0 = 4
    End If
    If n >= 2 Then
        If b(1) = &HFF And b(2) = &HFE Then i0 = 3: stp = 2
    End If
    If i0 > n Then Exit Function
    s = Space$((n - i0) \ stp + 1)
    k = 0
    For i = i0 To n Step stp
        k = k + 1
        If b(i) <> 0 Then Mid$(s, k, 1) = Chr$(b(i))
    Next i
    XY_ReadFileText = Left$(s, k)
End Function

Function XY_HeaderValue(ByVal s As String, ByVal key As String, ByRef v As String) As Boolean
' If comment line s is "# <key>: <value>" (key compared case-insensitively),
' returns True and puts the trimmed value in v.
    Dim t As String, colonPos As Long
    t = Trim$(s)
    If Left$(t, 1) <> "#" Then Exit Function
    t = Trim$(mid$(t, 2))
    colonPos = InStr(t, ":")
    If colonPos = 0 Then Exit Function
    If StrComp(Trim$(Left$(t, colonPos - 1)), key, vbTextCompare) <> 0 Then Exit Function
    v = Trim$(mid$(t, colonPos + 1))
    XY_HeaderValue = True
End Function

Function XY_CleanLine(ByVal s As String) As String
' v9.07: tabs, stray CR/LF, NUL and non-breaking spaces -> plain spaces, so the
' data-line test and the number split work whatever whitespace the export used.
    s = Replace(s, vbTab, " ")
    s = Replace(s, vbCr, " ")
    s = Replace(s, vbLf, " ")
    s = Replace(s, Chr$(0), " ")
    s = Replace(s, Chr$(160), " ")
    XY_CleanLine = s
End Function

Function XY_IsDataLine(ByVal s As String) As Boolean
    Dim c As String
    c = Left$(LTrim$(XY_CleanLine(s)), 1)
    XY_IsDataLine = (Len(c) = 1 And InStr("0123456789+-.", c) > 0)
End Function

Function XY_SafeLabel(ByVal s As String) As String
' Region names in Prodigy are free text - strip control characters, spaces
' and every character Excel rejects in a sheet name or either OS rejects in
' a file name, so the label is safe for both.
    Dim i As Long, ch As String, result As String
    s = VAMAS_CleanLabel(s)
    For i = 1 To Len(s)
        ch = mid$(s, i, 1)
        If InStr(" /\:*?""<>|[]", ch) = 0 Then result = result & ch
    Next i
    If Len(result) = 0 Then result = "Region"
    XY_SafeLabel = result
End Function

Sub XY_SplitLabel(ByVal label As String, ByRef species As String, ByRef transition As String)
' Same species/transition split as ImportSPE ("C1s" -> "C" + "1s"), with a
' survey/wide region mapped to "Sur" as ImportSPE does for its survey sentinel.
    Dim ci As Long, lc As String
    lc = LCase$(label)
    If Left$(lc, 3) = "sur" Or Left$(lc, 4) = "wide" Or Left$(lc, 8) = "overview" Then
        species = "Sur": transition = ""
        Exit Sub
    End If
    ci = 1
    Do While ci <= Len(label) And mid$(label, ci, 1) Like "[A-Za-z]"
        ci = ci + 1
    Loop
    species = mid$(label, 1, ci - 1)
    transition = mid$(label, ci)
    If Len(species) = 0 Then species = label: transition = ""
End Sub

Sub XY_ParseFile(ByVal path As String, ByRef info As T_XYInfo)
    Dim lines As Variant, i As Long, s As String, v As String, toks As Variant
    Dim axisBE As Boolean, curName As String, curTech As String, curHv As Double, curPass As Double, curWF As Double
    Dim curCycle As Long, prevKey As String, key As String
    Dim eArr() As Double, yArr() As Double, nPts As Long, cap As Long
    Dim r As Long, n As Long, sumY() As Double, isUPS As Boolean, isAES As Boolean, stepE As Double

    Dim txtXY As String, nCommentXY As Long, firstDataXY As String, diagXY As String, ci As Long
    txtXY = XY_ReadFileText(path)
    ' v9.07: own line split. SplitLinesSafe left an empty line between every
    ' CRLF line on Mac Excel (778 lines for a 390-line file), and an empty line
    ' ends a data block, so every block stopped after one point. CR is removed
    ' when the file has LF line ends; a CR-only file has CR turned into LF.
    If InStr(txtXY, Chr$(10)) > 0 Then
        txtXY = Replace(txtXY, Chr$(13), "")
    Else
        txtXY = Replace(txtXY, Chr$(13), Chr$(10))
    End If
    lines = Split(txtXY, Chr$(10))
    info.noReg = 0
    ReDim info.regName(1 To 1): ReDim info.regTech(1 To 1): ReDim info.regHv(1 To 1)
    ReDim info.regPass(1 To 1): ReDim info.regWF(1 To 1): ReDim info.regIsBE(1 To 1)
    ReDim info.regStart(1 To 1): ReDim info.regStep(1 To 1): ReDim info.regNpts(1 To 1)
    ReDim info.regNCurves(1 To 1): ReDim info.regY(1 To 1)

    axisBE = False
    curName = "Region": curTech = "XPS": curHv = 0: curPass = 0: curWF = 0: curCycle = 0
    prevKey = ""

    i = LBound(lines)
    Do While i <= UBound(lines)
        s = lines(i)
        If XY_IsDataLine(s) Then
            ' ---- one contiguous data block ----
            cap = 256: nPts = 0
            ReDim eArr(1 To cap): ReDim yArr(1 To cap)
            Do While i <= UBound(lines)
                If Not XY_IsDataLine(lines(i)) Then Exit Do
                toks = TokenizeWS(XY_CleanLine(lines(i)))
                If UBound(toks) >= 1 Then
                    nPts = nPts + 1
                    If nPts > cap Then
                        cap = cap * 2
                        ReDim Preserve eArr(1 To cap): ReDim Preserve yArr(1 To cap)
                    End If
                    eArr(nPts) = Val(toks(0))       ' Val: always "." decimal, independent of the OS locale
                    yArr(nPts) = Val(toks(1))
                End If
                i = i + 1
            Loop

            If nPts >= 2 Then
                key = curName & "|" & curCycle
                r = info.noReg
                If r > 0 And key = prevKey Then
                    If info.regNpts(r) <> nPts Then r = 0   ' not a repeat of the same grid: new region
                End If
                If r > 0 And key = prevKey Then
                    ' repeated scan/curve of the same region: accumulate for the average
                    sumY = info.regY(r)
                    For n = 1 To nPts
                        sumY(n) = sumY(n) + yArr(n)
                    Next n
                    info.regY(r) = sumY
                    info.regNCurves(r) = info.regNCurves(r) + 1
                Else
                    info.noReg = info.noReg + 1
                    r = info.noReg
                    If r > 1 Then
                        ReDim Preserve info.regName(1 To r): ReDim Preserve info.regTech(1 To r): ReDim Preserve info.regHv(1 To r)
                        ReDim Preserve info.regPass(1 To r): ReDim Preserve info.regWF(1 To r): ReDim Preserve info.regIsBE(1 To r)
                        ReDim Preserve info.regStart(1 To r): ReDim Preserve info.regStep(1 To r): ReDim Preserve info.regNpts(1 To r)
                        ReDim Preserve info.regNCurves(1 To r): ReDim Preserve info.regY(1 To r)
                    End If
                    info.regName(r) = curName
                    If curCycle > 0 Then info.regName(r) = curName & "_c" & curCycle
                    isUPS = (InStr(1, curTech, "UPS", vbTextCompare) > 0) Or (curHv > 0 And curHv < 100)
                    isAES = (InStr(1, curTech, "AES", vbTextCompare) > 0)
                    info.regTech(r) = IIf(isAES, "AES", IIf(isUPS, "UPS", "XPS"))
                    info.regHv(r) = curHv
                    info.regPass(r) = curPass
                    info.regWF(r) = curWF
                    info.regNpts(r) = nPts
                    info.regNCurves(r) = 1
                    ' step from the end points, not the first pair: the text
                    ' export rounds each energy, so (E(n)-E(1))/(n-1) is the
                    ' accurate regular-grid increment VAMAS needs.
                    stepE = (eArr(nPts) - eArr(1)) / (nPts - 1)
                    If axisBE Then
                        info.regIsBE(r) = True
                        info.regStart(r) = eArr(1)
                        info.regStep(r) = stepE
                    ElseIf isUPS Or isAES Or curHv <= 0 Then
                        info.regIsBE(r) = False
                        info.regStart(r) = eArr(1)
                        info.regStep(r) = stepE
                    Else
                        info.regIsBE(r) = True
                        info.regStart(r) = curHv - eArr(1) - curWF
                        info.regStep(r) = -stepE
                    End If
                    ReDim sumY(1 To nPts)
                    For n = 1 To nPts
                        sumY(n) = yArr(n)
                    Next n
                    info.regY(r) = sumY
                End If
                prevKey = key
            End If
        Else
            ' ---- comment / header line ----
            If XY_HeaderValue(s, "Energy Axis", v) Then
                axisBE = (InStr(1, v, "Binding", vbTextCompare) > 0)
            ElseIf XY_HeaderValue(s, "Region", v) Then
                curName = v: curCycle = 0: prevKey = ""
            ElseIf XY_HeaderValue(s, "Analysis Method", v) Then
                curTech = v
            ElseIf XY_HeaderValue(s, "Excitation Energy", v) Then
                curHv = Val(v)
            ElseIf XY_HeaderValue(s, "Pass Energy", v) Then
                curPass = Val(v)
            ElseIf XY_HeaderValue(s, "Eff. Workfunction", v) Then
                curWF = Val(v)
            ElseIf XY_HeaderValue(s, "Analyzer", v) Then
                info.analyzer = v
            ElseIf XY_HeaderValue(s, "Source", v) Then
                info.sourceName = v
            ElseIf XY_HeaderValue(s, "Acquisition Date", v) Then
                ' ISO "yyyy-mm-dd ..." only; other layouts leave the VAMAS date blank
                If Len(info.yearStr) = 0 And mid$(v, 5, 1) = "-" And mid$(v, 8, 1) = "-" Then
                    info.yearStr = Left$(v, 4): info.monthStr = mid$(v, 6, 2): info.dayStr = mid$(v, 9, 2)
                End If
            ElseIf InStr(1, s, "Cycle:", vbTextCompare) > 0 And Left$(Trim$(s), 1) = "#" Then
                curCycle = CLng(Val(mid$(s, InStr(1, s, "Cycle:", vbTextCompare) + 6)))
            End If
            i = i + 1
        End If
    Loop

    If info.noReg = 0 Then
        ' v9.07: say what was actually read, so a failure can be diagnosed from
        ' the message alone (file size vs characters read, lines, first
        ' non-comment line with its character codes).
        For i = LBound(lines) To UBound(lines)
            If Left$(Trim$(lines(i)), 1) = "#" Then
                nCommentXY = nCommentXY + 1
            ElseIf Len(firstDataXY) = 0 And Len(Trim$(lines(i))) > 0 Then
                firstDataXY = Left$(lines(i), 24)
            End If
        Next i
        diagXY = ""
        For ci = 1 To Len(firstDataXY)
            diagXY = diagXY & Asc(mid$(firstDataXY, ci, 1)) & " "
        Next ci
        Err.Raise vbObjectError + 40, "XY_ParseFile", "No energy/intensity data blocks were found - not a recognized SpecsLab Prodigy .xy export." & vbCrLf & _
            "[reader v2] file bytes: " & FileLen(path) & ", characters read: " & Len(txtXY) & ", lines: " & (UBound(lines) - LBound(lines) + 1) & ", comment lines: " & nCommentXY & vbCrLf & _
            "first non-comment line: """ & firstDataXY & """" & vbCrLf & "character codes: " & diagXY
    End If

    ' finish the averages of repeated scans
    For r = 1 To info.noReg
        If info.regNCurves(r) > 1 Then
            sumY = info.regY(r)
            For n = 1 To info.regNpts(r)
                sumY(n) = sumY(n) / info.regNCurves(r)
            Next n
            info.regY(r) = sumY
        End If
    Next r
End Sub

Function XY_BuildVamas(info As T_XYInfo, ByVal rFirst As Long, ByVal rLast As Long, ByVal srcName As String) As Variant
' Builds VAMAS text for regions rFirst..rLast as a (rows x 1) Variant array,
' line for line the same block template ImportSPE_OneFile writes (so every
' fixed offset LoadVAMAS reads is unchanged) - only the values differ.
    Dim nReg As Long, sumNpts As Long, totalLines As Long, r As Long, n As Long
    Dim vmsArr() As Variant, rowIdx As Long, y() As Double
    Dim species As String, transition As String, label As String
    Dim minRow As Long, maxRow As Long, minV As Double, maxV As Double

    nReg = rLast - rFirst + 1
    For r = rFirst To rLast: sumNpts = sumNpts + info.regNpts(r): Next r
    totalLines = 20 + 50 * nReg + sumNpts   ' 18-line file header + 2 trailer lines + 50 fixed lines/region
    ReDim vmsArr(1 To totalLines, 1 To 1)

    vmsArr(1, 1) = "VAMAS Surface Chemical Analysis Standard Data Transfer Format 1988 May 4"
    vmsArr(2, 1) = "SPECS GmbH"
    vmsArr(3, 1) = IIf(Len(info.analyzer) > 0, info.analyzer & " ", "SpecsLab Prodigy ")
    vmsArr(4, 1) = " "
    vmsArr(5, 1) = IIf(Len(info.yearStr) > 0, info.yearStr & info.monthStr & info.dayStr & " ", " ")
    vmsArr(6, 1) = 3
    vmsArr(7, 1) = "converted from SpecsLab Prodigy xy"
    vmsArr(8, 1) = srcName & " "
    vmsArr(9, 1) = " "
    vmsArr(10, 1) = "NORM"
    vmsArr(11, 1) = "REGULAR"
    vmsArr(12, 1) = nReg & " "
    vmsArr(13, 1) = 0: vmsArr(14, 1) = 0: vmsArr(15, 1) = 0: vmsArr(16, 1) = 0: vmsArr(17, 1) = 0
    vmsArr(18, 1) = nReg & " "
    rowIdx = 19

    For r = rFirst To rLast
        vmsArr(rowIdx, 1) = "Block No." & (r - rFirst + 1) & " ": rowIdx = rowIdx + 1
        vmsArr(rowIdx, 1) = "Sample ID : 1": rowIdx = rowIdx + 1
        vmsArr(rowIdx, 1) = info.yearStr & " ": rowIdx = rowIdx + 1
        vmsArr(rowIdx, 1) = info.monthStr & " ": rowIdx = rowIdx + 1
        vmsArr(rowIdx, 1) = info.dayStr & " ": rowIdx = rowIdx + 1
        vmsArr(rowIdx, 1) = "-1": rowIdx = rowIdx + 1
        vmsArr(rowIdx, 1) = "-1": rowIdx = rowIdx + 1
        vmsArr(rowIdx, 1) = "-1": rowIdx = rowIdx + 1
        vmsArr(rowIdx, 1) = "-1": rowIdx = rowIdx + 1
        vmsArr(rowIdx, 1) = 2: rowIdx = rowIdx + 1
        vmsArr(rowIdx, 1) = "EffWorkfunction: " & info.regWF(r) & " ScansAveraged: " & info.regNCurves(r) & " ": rowIdx = rowIdx + 1
        vmsArr(rowIdx, 1) = 0: rowIdx = rowIdx + 1
        vmsArr(rowIdx, 1) = info.regTech(r): rowIdx = rowIdx + 1
        vmsArr(rowIdx, 1) = IIf(Len(info.sourceName) > 0, info.sourceName, "unknown"): rowIdx = rowIdx + 1
        vmsArr(rowIdx, 1) = info.regHv(r): rowIdx = rowIdx + 1
        vmsArr(rowIdx, 1) = 0: rowIdx = rowIdx + 1
        vmsArr(rowIdx, 1) = 0: rowIdx = rowIdx + 1
        vmsArr(rowIdx, 1) = 0: rowIdx = rowIdx + 1
        vmsArr(rowIdx, 1) = 0: rowIdx = rowIdx + 1
        vmsArr(rowIdx, 1) = 90: rowIdx = rowIdx + 1
        vmsArr(rowIdx, 1) = "FAT": rowIdx = rowIdx + 1
        vmsArr(rowIdx, 1) = info.regPass(r): rowIdx = rowIdx + 1
        vmsArr(rowIdx, 1) = 5: rowIdx = rowIdx + 1
        vmsArr(rowIdx, 1) = info.regWF(r): rowIdx = rowIdx + 1
        vmsArr(rowIdx, 1) = 0: rowIdx = rowIdx + 1
        vmsArr(rowIdx, 1) = 200: rowIdx = rowIdx + 1
        vmsArr(rowIdx, 1) = 200: rowIdx = rowIdx + 1
        vmsArr(rowIdx, 1) = 0: rowIdx = rowIdx + 1
        vmsArr(rowIdx, 1) = 270: rowIdx = rowIdx + 1

        label = XY_SafeLabel(info.regName(r))
        Call XY_SplitLabel(label, species, transition)
        vmsArr(rowIdx, 1) = species: rowIdx = rowIdx + 1
        vmsArr(rowIdx, 1) = transition: rowIdx = rowIdx + 1
        vmsArr(rowIdx, 1) = "-1": rowIdx = rowIdx + 1
        vmsArr(rowIdx, 1) = IIf(info.regIsBE(r), "Binding Energy", "Kinetic Energy"): rowIdx = rowIdx + 1
        vmsArr(rowIdx, 1) = "eV": rowIdx = rowIdx + 1
        vmsArr(rowIdx, 1) = info.regStart(r): rowIdx = rowIdx + 1
        vmsArr(rowIdx, 1) = info.regStep(r): rowIdx = rowIdx + 1
        vmsArr(rowIdx, 1) = 1: rowIdx = rowIdx + 1
        vmsArr(rowIdx, 1) = "Intensity": rowIdx = rowIdx + 1
        vmsArr(rowIdx, 1) = "c/s": rowIdx = rowIdx + 1
        vmsArr(rowIdx, 1) = "pulse counting": rowIdx = rowIdx + 1
        vmsArr(rowIdx, 1) = 1: rowIdx = rowIdx + 1
        vmsArr(rowIdx, 1) = 1: rowIdx = rowIdx + 1
        vmsArr(rowIdx, 1) = 0: rowIdx = rowIdx + 1
        vmsArr(rowIdx, 1) = 25: rowIdx = rowIdx + 1
        vmsArr(rowIdx, 1) = 90: rowIdx = rowIdx + 1
        vmsArr(rowIdx, 1) = -0.002: rowIdx = rowIdx + 1
        vmsArr(rowIdx, 1) = 0: rowIdx = rowIdx + 1
        vmsArr(rowIdx, 1) = info.regNpts(r): rowIdx = rowIdx + 1

        minRow = rowIdx: rowIdx = rowIdx + 1   ' min/max ordinate placeholders, filled in after the data loop
        maxRow = rowIdx: rowIdx = rowIdx + 1
        y = info.regY(r)
        minV = y(1): maxV = y(1)
        For n = 1 To info.regNpts(r)
            vmsArr(rowIdx, 1) = y(n)
            rowIdx = rowIdx + 1
            If y(n) < minV Then minV = y(n)
            If y(n) > maxV Then maxV = y(n)
        Next n
        vmsArr(minRow, 1) = minV
        vmsArr(maxRow, 1) = maxV
    Next r

    vmsArr(rowIdx, 1) = "end of experiment": rowIdx = rowIdx + 1
    vmsArr(rowIdx, 1) = ""
    XY_BuildVamas = vmsArr
End Function

Function XY_BaseName(ByVal path As String, ByRef destFolder As String) As String
    Dim slashPos As Long, dotPos As Long, baseName As String
    baseName = path
    slashPos = InStrRev(baseName, backSlash)
    If slashPos > 0 Then
        destFolder = mid$(baseName, 1, slashPos)
        baseName = mid$(baseName, slashPos + 1)
    Else
        destFolder = ""
    End If
    dotPos = InStrRev(baseName, ".")
    If dotPos > 0 Then baseName = mid$(baseName, 1, dotPos - 1)
    If Len(baseName) > 25 Then baseName = mid$(baseName, 1, 25)
    XY_BaseName = baseName
End Function

Sub ImportXY()
' Interactive import of one or more SpecsLab Prodigy .xy files (run from the
' Macros menu, like ImportSPE): every region of a file goes into one combined
' multi-block VAMAS sheet in the current workbook, then CLAM2 runs on it,
' which lets LoadVAMAS split the regions into their own sheets/.txt files.
    Dim OpenFileName As Variant, target As Variant
    Dim wbName As String, errMsg As String

    If Len(backSlash) = 0 Then
        If Application.OperatingSystem Like "*Mac*" Then
            backSlash = "/"
        Else
            backSlash = "\"
        End If
    End If

    If backSlash = "/" Then
        OpenFileName = Select_File_Or_Files_Mac("xy")
        Call ScreenOff
    Else
        If ActiveWorkbook Is Nothing Then
        ElseIf mid$(ActiveWorkbook.Path, 1, 1) <> "\" Then
            ChDrive mid$(ActiveWorkbook.Path, 1, 1)
            ChDir ActiveWorkbook.Path
        End If
        OpenFileName = Application.GetOpenFilename(FileFilter:="SPECS Prodigy XY Files (*.xy;*.XY), *.xy;*.XY", Title:="Please select file(s)", MultiSelect:=True)
        Call ScreenOff
    End If
    If TypeName(OpenFileName) = "String" Then OpenFileName = Array(OpenFileName)
    If Not IsArray(OpenFileName) Then Call RestoreAppState: Exit Sub
    If UBound(OpenFileName) < 0 Then Call RestoreAppState: Exit Sub

    wbName = ""     ' v9.07: no workbook open is fine - ImportXY_OneFile creates one
    If Not ActiveWorkbook Is Nothing Then wbName = ActiveWorkbook.Name

    For Each target In OpenFileName
        errMsg = ImportXY_TryOne(CStr(target))
        If Len(errMsg) > 0 Then MsgBox "Could not import """ & target & """: " & errMsg, vbExclamation, "ImportXY"
        Call ScreenOff
    Next target

    If WorkbookOpen(wbName) Then Workbooks(wbName).Activate
End Sub

Function ImportXY_TryOne(ByVal path As String) As String
' Runs one file with its own error trap and returns "" or the error text, so
' every file starts with a fresh handler (an On Error GoTo inside the caller's
' loop stays in handler mode after the first failure without a Resume).
    On Error GoTo ImportXY_Failed
    Call ImportXY_OneFile(path)
    Exit Function
ImportXY_Failed:
    ImportXY_TryOne = Err.Description
    If Len(ImportXY_TryOne) = 0 Then ImportXY_TryOne = "error " & Err.Number
End Function

Sub ImportXY_OneFile(ByVal path As String)
    Dim info As T_XYInfo, vmsArr As Variant, baseName As String, destFolder As String, sheetNameNew As String

    Call XY_ParseFile(path, info)
    baseName = XY_BaseName(path, destFolder)
    vmsArr = XY_BuildVamas(info, 1, info.noReg, baseName)

    If ActiveWorkbook Is Nothing Then
        ' v9.07: run with no workbook open - make one and save it next to the
        ' .xy file, so CLAM2 does not stop at a Save As dialog.
        Workbooks.Add
        Call ScreenOff
        If Application.OperatingSystem Like "*Mac*" Then grantFileAccess (Array(destFolder & baseName & ".xlsx"))
        Application.DisplayAlerts = False
        ActiveWorkbook.SaveAs Filename:=destFolder & baseName & ".xlsx", FileFormat:=xlOpenXMLWorkbook
        Call ScreenOff
        Application.DisplayAlerts = True
    End If

    sheetNameNew = "Vamas_" & baseName
    If ExistSheet(sheetNameNew) Then
        Application.DisplayAlerts = False
        Worksheets(sheetNameNew).Delete
        Application.DisplayAlerts = True
    End If
    Worksheets.Add().Name = sheetNameNew
    Worksheets(sheetNameNew).Activate
    Range(Cells(1, 1), Cells(UBound(vmsArr, 1), 1)).Value = vmsArr

    testMacro = vbNullString
    Call CLAM2
End Sub

Sub XY_ImportSplit(ByVal path As String)
' debugAll's batch modes (modex=1/2): one saved, analyzed workbook per region,
' exactly as SPE_ImportSplit/SPE_WriteOneRegion do for .spe (see there for
' why each region is its own workbook and why CLAM2 is trapped locally).
    Dim info As T_XYInfo, baseName As String, destFolder As String
    Dim r As Long, label As String, usedLabels As String, dup As Long, wbNameOnEntry As String

    wbNameOnEntry = ""
    If Not ActiveWorkbook Is Nothing Then wbNameOnEntry = ActiveWorkbook.Name
    On Error GoTo XYImportSplit_Err
    Call XY_ParseFile(path, info)
    baseName = XY_BaseName(path, destFolder)

    usedLabels = "|"
    For r = 1 To info.noReg
        label = XY_SafeLabel(info.regName(r))
        ' two regions with the same name in one file would otherwise save over each other
        dup = 1
        Do While InStr(1, usedLabels, "|" & label & IIf(dup > 1, "_" & dup, "") & "|", vbTextCompare) > 0
            dup = dup + 1
        Loop
        If dup > 1 Then label = label & "_" & dup
        usedLabels = usedLabels & label & "|"

        Call XY_WriteOneRegion(info, r, destFolder, baseName, label)
        DoEvents    ' same settle-time breath between regions as SPE_ImportSplit
    Next r

    If WorkbookOpen(wbNameOnEntry) Then Workbooks(wbNameOnEntry).Activate
    Exit Sub

XYImportSplit_Err:
    MsgBox "Could not import """ & path & """: " & Err.Description, vbExclamation, "debugAll: .xy import"
    Call ScreenOff
    On Error Resume Next
    If WorkbookOpen(wbNameOnEntry) Then Workbooks(wbNameOnEntry).Activate
    Call ScreenOff
    On Error GoTo 0
End Sub

Sub XY_WriteOneRegion(info As T_XYInfo, ByVal r As Long, ByVal destFolder As String, ByVal baseName As String, ByVal regLabel As String)
    Dim vmsArr As Variant, wbFileName As String, wbFullPath As String, sheetNameNew As String

    vmsArr = XY_BuildVamas(info, r, r, baseName)
    wbFileName = baseName & "_" & regLabel & ".xlsx"
    wbFullPath = destFolder & wbFileName

    Workbooks.Add
    Call ScreenOff
    sheetNameNew = baseName & "_" & regLabel
    If Len(sheetNameNew) > 25 Then sheetNameNew = mid$(sheetNameNew, 1, 25)
    ActiveSheet.Name = "Vamas_" & sheetNameNew
    If Application.OperatingSystem Like "*Mac*" Then grantFileAccess (Array(wbFullPath))
    Application.DisplayAlerts = False
    ActiveWorkbook.SaveAs Filename:=wbFullPath, FileFormat:=xlOpenXMLWorkbook
    Call ScreenOff
    Application.DisplayAlerts = True

    Range(Cells(1, 1), Cells(UBound(vmsArr, 1), 1)).Value = vmsArr

    On Error GoTo CLAM2Err
    testMacro = "debug"     ' batch mode: no interactive prompts (matches every other debugAll dispatch path)
    Call CLAM2
    testMacro = vbNullString
    On Error GoTo 0
    GoTo XY_WriteOneRegion_SaveAndClose

CLAM2Err:
    MsgBox "Region """ & regLabel & """ from """ & baseName & """ could not be fully analyzed: " & Err.Description & " (Err.Number=" & Err.Number & ")" & vbCrLf & "The raw region data was still saved to """ & wbFullPath & """; other regions in this file will continue to be processed.", vbExclamation, "debugAll: .xy import"
    Call ScreenOff
    testMacro = vbNullString
    Resume XY_WriteOneRegion_SaveAndClose

XY_WriteOneRegion_SaveAndClose:
    On Error GoTo 0     ' disarm CLAM2Err before closing (as in SPE_WriteOneRegion)
    Application.DisplayAlerts = False
    If WorkbookOpen(wbFileName) Then Workbooks(wbFileName).Close SaveChanges:=True
    Application.DisplayAlerts = True
End Sub

Function WorkbookOpen(WorkBookName As String) As Boolean
' returns TRUE if the workbook is open
    WorkbookOpen = False
    On Error GoTo WorkBookNotOpen
    If Len(Application.Workbooks(WorkBookName).Name) > 0 Then
        WorkbookOpen = True
        Exit Function
    End If
WorkBookNotOpen:
End Function

Function ExistSheet(sheetName) As Boolean
    Dim r As Integer, cnt As Integer
    
    cnt = Sheets.Count
    ExistSheet = False
    For r = 1 To cnt
        If Sheets(r).Name = sheetName Then
            ExistSheet = True
            Exit For
        End If
    Next
End Function

Function IntegrationTrapezoid(KnownXs As Variant, KnownYs As Variant) As Variant
    'Calculates the area under a curve using the trapezoidal rule.
    'KnownXs and KnownYs are the known (x,y) points of the curve.
    'By Christos Samaras : http://www.myengineeringworld.net
    Dim n As Long, rng As Range
    
    If Not TypeName(KnownXs) = "Range" Then    'Check if the X values are range.
        IntegrationTrapezoid = "Xs range is not valid"
        Exit Function
    End If
    
    If Not TypeName(KnownYs) = "Range" Then    'Check if the Y values are range.
        IntegrationTrapezoid = "Ys range is not valid"
        Exit Function
    End If
    
    IntegrationTrapezoid = 0

    ' Bulk read/clear/write instead of one COM round trip per cell - the
    ' original `For Each rng In KnownYs.Cells` plus per-cell KnownXs/KnownYs
    ' .Cells(n,1) reads in the trapezoid loop below meant O(rows) individual
    ' COM calls, and this function can run many times over up to thousands of
    ' data points. Reading each range into an array once and writing back once
    ' produces the same end state on the sheet with far fewer COM round trips.
    Dim xs As Variant, ys As Variant, numX As Long, numY As Long
    numY = KnownYs.Rows.Count
    If numY = 1 Then
        If IsNumeric(KnownYs.Value) = False Then KnownYs.Value = vbNullString
        ys = KnownYs.Value
    Else
        ' v9.07: clear ONLY the non-numeric cells, one by one, exactly as the
        ' original (v8.53) For Each loop did. The v9.01 bulk version wrote the
        ' whole array back (KnownYs.Value = ys), which silently replaced every
        ' formula in the Y range with its current value - e.g. a Fit sheet's
        ' peak columns, which FitError integrates again after perturbing the
        ' peak parameters - and left "" (a String) in ys, which raises Type
        ' mismatch in the sum below. A cleared cell reads back as Empty (= 0),
        ' so Empty is what goes into ys here.
        ys = KnownYs.Value
        For n = 1 To numY
            If IsNumeric(ys(n, 1)) = False Then
                KnownYs.Cells(n, 1).Value = vbNullString
                ys(n, 1) = Empty
            End If
        Next n
    End If

    numX = KnownXs.Rows.Count

    If numX > 1 Then
        If numX = numY Then
            xs = KnownXs.Value
            For n = 1 To numX - 1
                IntegrationTrapezoid = IntegrationTrapezoid + Abs(0.5 * (xs(n + 1, 1) - xs(n, 1)) * (ys(n, 1) + ys(n + 1, 1)))
            Next n
        Else
            ' Row-count mismatch shouldn't normally happen - fall back to the
            ' original cell-by-cell behavior rather than guessing an alignment.
            For n = 1 To numX - 1
                IntegrationTrapezoid = IntegrationTrapezoid + Abs(0.5 * (KnownXs.Cells(n + 1, 1) _
                - KnownXs.Cells(n, 1)) * (KnownYs.Cells(n, 1) + KnownYs.Cells(n + 1, 1)))
            Next n
        End If
    End If
End Function

Sub SolverInstall1()
    On Error Resume Next
    Dim wb As Workbook, SolverPath As String
    
    Set wb = ActiveWorkbook ' Set a Reference to the workbook that will hold Solver
    SolverPath = Application.LibraryPath & "\SOLVER\SOLVER.XLAM"
    
    With AddIns("Solver Add-In")
        .Installed = False
        .Installed = True
    End With
    
    'Solver itself has 'focus' at this point.
    'Make sure you point to the correct Workbook for Solver
    wb.VBProject.References.AddFromFile SolverPath
    ' http://www.pcreview.co.uk/threads/vba-code-to-add-a-reference-to-solver.973572/
End Sub

Sub SolverInstall2()
    Dim wb As Workbook  '// Dana DeLouis
    
    On Error Resume Next
    Set wb = ActiveWorkbook ' Set a Reference to the workbook that will hold Solver
    
    With wb.VBProject.References
        .Remove.Item ("SOLVER")
    End With
    
    With AddIns("Solver Add-In")
        .Installed = False
        .Installed = True
        wb.VBProject.References.AddFromFile .FullName
    End With
    
    Application.Run "Solver.xlam!Solver.Solver2.Auto_open"    ' initialize Solver
End Sub

Sub requestFileAccess()
    Dim fileAccessGranted As Boolean, filePermissionCandidates, p As Integer, strt As String
    'Create an array with file paths for the permissions that are needed.
    Workbooks.Open Filename:=direc & "file_list.xlsx"
    Call ScreenOff
    numGrant = Cells(5, 5).End(xlDown).Row - 4
    'filePermissionCandidates = Application.Transpose(Range(Cells(5, 5), Cells(numGrant + 4, 5)).Value)
    strt = vbNullString
    For p = 1 To numGrant
        strt = strt & "," & Cells(4 + p, 5).Value
    Next p
    filePermissionCandidates = Array(strt)
    'Request access from user.
    fileAccessGranted = GrantAccessToMultipleFiles(filePermissionCandidates)
    ActiveWorkbook.Close SaveChanges:=False
    'Returns true if access is granted; otherwise, false.
    'MsgBox "Access granted on " & numGrant & " files.", vbInformation
End Sub

Function Select_File_Or_Files_Mac(ext As String) As Variant
    'Select files in Mac Excel with the format that you want
    'Working in Mac Excel 2011 and 2016
    'Ron de Bruin, 20 March 2016
    Dim MyPath As String, MyScript As String, MyFiles As String, MySplit As Variant
    Dim Fname As String, OneFile As Boolean, FileFormat As String

    'In this example you can only select xlsx files
    'See my webpage how to use other and more formats.
    If ext = "xlsx" Then
        FileFormat = "{""org.openxmlformats.spreadsheetml.sheet""}"
    ElseIf ext = "csv" Then
        FileFormat = "{""public.plain-text"","" public.comma-separated-values-text""}"
    ElseIf ext = "txt" Or ext = "mca" Then
        FileFormat = "{""public.plain-text""}"
    ElseIf ext = "spe" Or ext = "vgd" Or ext = "xy" Then
        ' Neither PHI MultiPak's .spe nor Thermo Avantage's .vgd has a dedicated
        ' macOS UTI (they're proprietary formats with no Apple-registered type).
        ' Using "public.data" (the root binary-data UTI every file conforms to)
        ' avoids silently breaking the picker by guessing at a specific-but-
        ' wrong UTI (combining several specific UTIs in one "choose file of
        ' type" list is known to silently break this AppleScript picker).
        FileFormat = "{""public.data""}"
    ElseIf ext = "spevgdtxt" Then
        ' debugAll's batch picker needs to offer .txt/.csv (its original
        ' scope) plus .spe/.vgd in one dialog. Same reasoning as the "spe"/
        ' "vgd" case above: .spe/.vgd have no dedicated UTI, and combining
        ' several specific UTIs in one list is known to silently break this
        ' picker - so use "public.data" alone here too, same as that case,
        ' rather than trying to list "public.plain-text"/"public.data"
        ' together.
        ' Also explicitly listing the .xlsx UTI (already independently
        ' proven to work alone via the "xlsx" case above) alongside
        ' "public.data" here - a UTI list in "choose file of type" is an OR
        ' filter, so this can only WIDEN what's selectable, never narrow it,
        ' unlike the risky combination described above. Removes any doubt
        ' about whether an already-converted/output .xlsx sitting in the
        ' same folder as raw files is reliably selectable through this same
        ' combined picker.
        FileFormat = "{""public.data"",""org.openxmlformats.spreadsheetml.sheet""}"
    End If

    ' Set to True if you only want to be able to select one file
    ' And to False to be able to select one or more files
    OneFile = False

    On Error Resume Next
    MyPath = MacScript("return (path to desktop folder) as String")
    'Or use A full path with as separator the :
    'MyPath = "HarddriveName:Users:<UserName>:Desktop:YourFolder:"

    'Building the applescript string, do not change this
    'This is Mac Excel 2016
    If OneFile = True Then
        MyScript = _
            "set theFile to (choose file " & IIf(Len(FileFormat) > 0, "of type " & FileFormat & " ", "") & _
            "with prompt ""Please select a file"" default location alias """ & _
            MyPath & """ without multiple selections allowed) as string" & vbNewLine & _
            "return posix path of theFile"
    Else
        MyScript = _
            "set theFiles to (choose file " & IIf(Len(FileFormat) > 0, "of type " & FileFormat & " ", "") & _
            "with prompt ""Please select a file or files"" default location alias """ & _
            MyPath & """ with multiple selections allowed)" & vbNewLine & _
            "set thePOSIXFiles to {}" & vbNewLine & _
            "repeat with aFile in theFiles" & vbNewLine & _
            "set end of thePOSIXFiles to POSIX path of aFile" & vbNewLine & _
            "end repeat" & vbNewLine & _
            "set {TID, text item delimiters} to {text item delimiters, ASCII character 10}" & vbNewLine & _
            "set thePOSIXFiles to thePOSIXFiles as text" & vbNewLine & _
            "set text item delimiters to TID" & vbNewLine & _
            "return thePOSIXFiles"
    End If

    MyFiles = MacScript(MyScript)
    On Error GoTo 0

    'If you select one or more files MyFiles is not empty
    'We can do things with the file paths now like I show you below
    If MyFiles <> "" Then
        Select_File_Or_Files_Mac = Split(MyFiles, Chr(10))
    End If
End Function

Function GetSpecialFolderPath_MacScript() As String
'Return the path of special folders on you Mac
'Ron de Bruin, 21-Sept-2017
'Is working in Excel 2011 and 2016
    Dim NameFolder As String, specialFolder As String

    NameFolder = "home folder"
    ' /Users/<username>/
    If Int(Val(Application.Version)) > 14 Then
    'You run Mac Excel 2016
    specialFolder = _
    MacScript("return POSIX path of (path to " & NameFolder & ") as string")
    'Replace line needed for the special folders Home and documents
    specialFolder = _
    Replace(specialFolder, "/Library/Containers/com.microsoft.Excel/Data", "")
    Else
    'You run Mac Excel 2011
    specialFolder = MacScript("return (path to " & NameFolder & ") as string")
    End If

    GetSpecialFolderPath_MacScript = specialFolder
    
    '***Other folders that you can use are***
'applications folder
'desktop folder
'desktop pictures folder
'documents folder
'downloads folder
'favorites folder
'Folder Action scripts
'Fonts
'Help
'home folder
'internet plugins folder from user domain
'keychain folder
'library folder
'modem scripts folder from user domain
'movies folder
'music folder
'Pictures folder
'preferences
'printer descriptions from local domain
'Public folder
'scripting additions folder
'scripts folder
'services folder
'shared documents
'shared libraries folder from user domain
'sites folder
'startup disk
'startup items
'system folder
'system preferences
'temporary items
'trash
'users folder
'utilities folder
'workflows folder
'voices
End Function

Function CreateFolderinMacOffice2016(NameFolder As String) As String
    'Function to create folder if it not exists in the Microsoft Office Folder
    'Ron de Bruin : 8-Jan-2016
    Dim OfficeFolder As String
    Dim PathToFolder As String
    Dim TestStr As String

    OfficeFolder = MacScript("return POSIX path of (path to desktop folder) as string")
    OfficeFolder = Replace(OfficeFolder, "/Desktop", "") & _
        "Library/Group Containers/UBF8T346G9.Office/"

    PathToFolder = OfficeFolder & NameFolder

    On Error Resume Next
    TestStr = Dir(PathToFolder, vbDirectory)
    On Error GoTo 0
    If TestStr = vbNullString Then
        MkDir PathToFolder
        'You can use this msgbox line for testing if you want
        'MsgBox "You find the new folder in this location :" & PathToFolder
    End If
    CreateFolderinMacOffice2016 = PathToFolder
End Function

Function FileOrFolderExistsOnMac(FileOrFolderstr As String) As Boolean
'Ron de Bruin : 26-June-2015
'Function to test whether a file or folder exist on a Mac in office 2011 and up
'Uses AppleScript to avoid the problem with long names in Office 2011,
'limit is max 32 characters including the extension in 2011.
    Dim ScriptToCheckFileFolder As String
    Dim TestStr As String

    If Val(Application.Version) < 15 Then
        ScriptToCheckFileFolder = "tell application " & Chr(34) & "System Events" & Chr(34) & _
         "to return exists disk item (" & Chr(34) & FileOrFolderstr & Chr(34) & " as string)"
        FileOrFolderExistsOnMac = MacScript(ScriptToCheckFileFolder)
    Else
        On Error Resume Next
        TestStr = Dir(FileOrFolderstr, vbDirectory)
        On Error GoTo 0
        If Not TestStr = vbNullString Then FileOrFolderExistsOnMac = True
    End If
End Function

Function grantFileAccess(filePermissionCandidates)
'https://warwick.ac.uk/fac/sci/systemsbiology/staff/dyer/software/excelvbafileopen/
    On Error Resume Next
    grantFileAccess = GrantAccessToMultipleFiles(filePermissionCandidates) 'returns true if access granted, false otherwise_
    On Error GoTo 0
End Function

Function GetUniqueParentFolders(paths As Variant) As Variant
' The native GrantAccessToMultipleFiles call inside grantFileAccess (above)
' shows its own macOS file picker for the user to confirm/grant access -
' and for extensions macOS has no registered document type for (.spe/.vgd/
' .vms/.iso are all proprietary, unregistered formats - the same reason
' Select_File_Or_Files_Mac had to fall back to the generic "public.data" UTI
' for them), that picker can show the target files as ungrantable/
' unselectable, leaving the user stuck on a second dialog with no file they
' can pick and no way to click through it. A folder is always selectable
' there regardless of what file types it contains, and granting access to a
' folder covers every file inside it for the rest of this Excel session - so
' request access one parent folder at a time instead of one (possibly
' unselectable) file at a time. This is broader than needed for ordinary
' extensions (txt/csv/xlsx) - granting the containing folder is a superset
' of granting the individual file - so GetGrantTargets (below) only routes
' files through this function for the extensions that actually require the
' folder-level workaround, and grants everything else by its own exact path
' instead (see GetGrantTargets's own comment for why that distinction
' matters, not just "works either way").
    Dim result() As String, cnt As Long, i As Long, p As String, folder As String, found As Boolean, k As Long

    If Not IsArray(paths) Then
        GetUniqueParentFolders = paths
        Exit Function
    End If

    cnt = 0
    ReDim result(0 To UBound(paths) - LBound(paths))
    For i = LBound(paths) To UBound(paths)
        p = CStr(paths(i))
        If InStrRev(p, "/") > 0 Then
            folder = mid$(p, 1, InStrRev(p, "/"))
        Else
            folder = p
        End If

        found = False
        For k = 0 To cnt - 1
            If result(k) = folder Then
                found = True
                Exit For
            End If
        Next k

        If Not found Then
            result(cnt) = folder
            cnt = cnt + 1
        End If
    Next i

    If cnt = 0 Then
        GetUniqueParentFolders = paths
    Else
        ReDim Preserve result(0 To cnt - 1)
        GetUniqueParentFolders = result
    End If
End Function

Function GetGrantTargets(paths As Variant) As Variant
' debugAll's own file-picker step used to call grantFileAccess on EVERY
' selected file, ordinary formats included, on the theory that re-granting
' an already-granted exact path is a silent no-op. It is not:
' GrantAccessToMultipleFiles (the underlying helper grantFileAccess calls)
' has no way to check "is this already accessible" - it always shows its
' own native file-chooser panel to establish a security-scoped bookmark,
' regardless of whether the user already selected that exact file a moment
' earlier in Select_File_Or_Files_Mac's own AppleScript picker. That picker's
' own selection already grants this session transient access sufficient for
' Workbooks.Open on ordinary formats (.txt/.xls/.xlsx/.csv/.mca/...) - no
' further grant call is needed for those at all, and making one anyway is
' exactly what produced the "additional selection dialogue" users kept
' hitting right after choosing files: a second, redundant file-chooser, not
' a simple Allow/Deny prompt.
'
' Only .spe/.vgd/.vms/.iso genuinely need an explicit grant, because their
' own file-reading code (ReadFileBytes / VMS_ImportSplit) uses low-level VBA
' `Open ... For Binary`/`Open ... For Input`, which falls outside Excel's
' normal document-opening entitlements and needs a real sandbox extension -
' and being proprietary/unregistered formats with no macOS UTI, macOS's own
' Grant Access dialog can't even display the individual file as a selectable
' item, so the PARENT FOLDER (via GetUniqueParentFolders, above) is the only
' thing that CAN be granted for them.
'
' Returns an array of parent folders to grant for just those files, or
' Empty when the selection contains none of them - callers must check
' IsArray() on the result before calling grantFileAccess, since calling it
' with nothing to grant would itself show a picker with nothing meaningful
' to select.
    Dim proprietaryExt As String
    proprietaryExt = ",spe,vgd,vms,iso,"

    If Not IsArray(paths) Then
        GetGrantTargets = Empty
        Exit Function
    End If

    Dim needFolders() As String, needFoldersCnt As Long
    Dim i As Long, p As String, ext As String, dotPos As Long

    ReDim needFolders(0 To UBound(paths) - LBound(paths))
    needFoldersCnt = 0

    For i = LBound(paths) To UBound(paths)
        p = CStr(paths(i))
        dotPos = InStrRev(p, ".")
        If dotPos > 0 Then
            ext = LCase$(mid$(p, dotPos + 1))
        Else
            ext = ""
        End If

        If InStr(1, proprietaryExt, "," & ext & ",", vbTextCompare) > 0 Then
            needFolders(needFoldersCnt) = p
            needFoldersCnt = needFoldersCnt + 1
        End If
    Next i

    If needFoldersCnt = 0 Then
        GetGrantTargets = Empty
    Else
        ReDim Preserve needFolders(0 To needFoldersCnt - 1)
        GetGrantTargets = GetUniqueParentFolders(needFolders)
    End If
End Function








































