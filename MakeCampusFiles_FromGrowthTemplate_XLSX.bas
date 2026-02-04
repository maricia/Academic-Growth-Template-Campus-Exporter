Attribute VB_Name = "Module1"
Option Explicit

Sub MakeCampusFiles_FromGrowthTemplate_XLSX()
    On Error GoTo ErrHandler

    Dim wbSrc As Workbook
    Set wbSrc = ActiveWorkbook   'Run this while the TEMPLATE workbook is active

    Dim wsData As Worksheet, wsCamp As Worksheet, wsInfo As Worksheet
    Set wsData = wbSrc.Worksheets("student_data")
    Set wsCamp = wbSrc.Worksheets("ag_camp")
    Set wsInfo = wbSrc.Worksheets("Info_Sheet")

    Dim campusCol As Long: campusCol = 3      'Column C = Current Campus
    Dim headerRow As Long: headerRow = 2      'Headers on row 2

    'Read dropdown selections from Info_Sheet (so options can change without code edits)
    Dim staarChoice As String, localChoice As String
    staarChoice = Trim$(CStr(wsInfo.Range("B5").Value))
    localChoice = Trim$(CStr(wsInfo.Range("B6").Value))

    If staarChoice = "" Then
        MsgBox "Select a 2025 STAAR assessment in Info_Sheet!B5, then run again.", vbExclamation
        Exit Sub
    End If
    If localChoice = "" Then
        MsgBox "Select a 2025-26 Local assessment in Info_Sheet!B6, then run again.", vbExclamation
        Exit Sub
    End If

    'Pick output folder
    Dim outFolder As String
    With Application.FileDialog(msoFileDialogFolderPicker)
        .title = "Select folder to save campus .xlsx files"
        If .Show <> -1 Then Exit Sub
        outFolder = .SelectedItems(1)
    End With

    'Collect unique campuses
    Dim dict As Object
    Set dict = CreateObject("Scripting.Dictionary")

    Dim lastRow As Long, r As Long
    lastRow = wsData.Cells(wsData.Rows.count, campusCol).End(xlUp).Row

    If lastRow <= headerRow Then
        MsgBox "No campus values found in student_data column C. (Header row set to 2)", vbExclamation
        Exit Sub
    End If

    For r = headerRow + 1 To lastRow
        Dim campus As String
        campus = CleanCampusValue(wsData.Cells(r, campusCol).Value)
        If campus <> "" Then
            If Not dict.Exists(campus) Then dict.Add campus, True
        End If
    Next r

    If dict.count = 0 Then
        MsgBox "No campus names found in student_data column C.", vbExclamation
        Exit Sub
    End If

    'Performance & stability
    Dim oldCalc As XlCalculation
    oldCalc = Application.Calculation
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    Application.Calculation = xlCalculationManual

    Dim key As Variant
    Dim i As Long: i = 0

    For Each key In dict.Keys
        i = i + 1

        'Set campus + keep dropdown selections in the file
        wsCamp.Range("K1").Value = CStr(key)
        wsInfo.Range("E1").Value = CStr(key)
        wsInfo.Range("B5").Value = staarChoice
        wsInfo.Range("B6").Value = localChoice

        'Filter student_data to campus
        With wsData
            If .AutoFilterMode = False Then .Range("A2").AutoFilter
            .Range("A2").AutoFilter Field:=3, Criteria1:=CStr(key)
        End With

        'Force full recalc so cut points and summaries populate
        Application.Calculation = xlCalculationAutomatic
        Application.CalculateFullRebuild
        Application.Calculation = xlCalculationManual

        'TEMP file path (xlsx) - we will delete it after final save
        Dim tempPath As String
        tempPath = outFolder & "\~temp_growth_export_" & Format(i, "000") & ".xlsx"
        tempPath = GetNonOverwritingPath(tempPath)

        'Make a temp copy of the current state
        wbSrc.SaveCopyAs tempPath

        'Open the temp copy and save it as TRUE .xlsx (macro-free)
        Dim wbTemp As Workbook
        Set wbTemp = Workbooks.Open(fileName:=tempPath, UpdateLinks:=False)

        Application.Calculation = xlCalculationAutomatic
        Application.CalculateFullRebuild

        Dim fileBase As String
        fileBase = BuildOutputFileBase(localChoice, CStr(key))  'Local dropdown + Campus

        Dim finalPath As String
        finalPath = outFolder & "\" & fileBase & ".xlsx"
        finalPath = GetNonOverwritingPath(finalPath)

        wbTemp.SaveAs fileName:=finalPath, FileFormat:=xlOpenXMLWorkbook
        wbTemp.Close SaveChanges:=False

        'Delete temp file (if OneDrive is syncing, some may remain; safe to delete later)
        On Error Resume Next
        Kill tempPath
        On Error GoTo ErrHandler
    Next key

    'Cleanup
    wsData.AutoFilterMode = False
    Application.Calculation = oldCalc
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True

    MsgBox "Done! Created " & dict.count & " campus .xlsx files in:" & vbCrLf & outFolder, vbInformation
    Exit Sub

ErrHandler:
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    MsgBox "Macro stopped with error: " & Err.Number & " - " & Err.Description, vbCritical
End Sub

'========================
' Helpers
'========================
Private Function CleanCampusValue(v As Variant) As String
    Dim s As String
    s = Trim$(CStr(v))
    s = Replace(s, Chr(160), " ")
    s = Replace(s, vbCr, " ")
    s = Replace(s, vbLf, " ")
    s = Replace(s, vbTab, " ")
    CleanCampusValue = Trim$(s)
End Function

Private Function MakeSafeFileName(ByVal s As String) As String
    s = CleanCampusValue(s)

    Dim badChars As Variant, ch As Variant
    badChars = Array("\", "/", ":", "*", "?", """", "<", ">", "|")
    For Each ch In badChars
        s = Replace(s, ch, "_")
    Next ch

    Do While Len(s) > 0 And (Right$(s, 1) = "." Or Right$(s, 1) = " ")
        s = Left$(s, Len(s) - 1)
    Loop

    If Len(s) = 0 Then s = "Campus"
    If Len(s) > 120 Then s = Left$(s, 120)

    MakeSafeFileName = s
End Function

Private Function GetNonOverwritingPath(ByVal fullPath As String) As String
    Dim base As String, ext As String, folder As String
    Dim n As Long, candidate As String

    folder = Left$(fullPath, InStrRev(fullPath, "\") - 1)
    base = Mid$(fullPath, InStrRev(fullPath, "\") + 1)

    If InStr(base, ".") > 0 Then
        ext = Mid$(base, InStrRev(base, "."))
        base = Left$(base, InStrRev(base, ".") - 1)
    Else
        ext = ""
    End If

    candidate = fullPath
    n = 2
    Do While Dir(candidate) <> ""
        candidate = folder & "\" & base & " (" & n & ")" & ext
        n = n + 1
    Loop

    GetNonOverwritingPath = candidate
End Function

Private Function BuildOutputFileBase(ByVal localAssessment As String, ByVal campus As String) As String
    Dim s As String
    s = Trim$(CStr(localAssessment)) & " - " & Trim$(CStr(campus))

    'Make filename safe
    s = MakeSafeFileName(s)

    'Optional: keep filenames from getting ridiculous
    If Len(s) > 180 Then s = Left$(s, 180)

    BuildOutputFileBase = s
End Function

