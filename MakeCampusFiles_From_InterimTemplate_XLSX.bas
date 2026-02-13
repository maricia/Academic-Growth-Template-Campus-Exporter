Option Explicit

Public Sub Split_Interim_Template_ByCampus_ToCampusFolders_MATCHED()

    Dim srcWB As Workbook
    Dim wsLA As Worksheet, wsLP As Worksheet, wsInfo As Worksheet
    Dim dictA As Object, dictP As Object, dictBoth As Object
    Dim lastRow As Long, r As Long
    Dim campus As String
    
    Dim rootFolder As String
    Dim campusFolder As String
    Dim fd As FileDialog
    
    Dim tmpPath As String, finalPath As String
    Dim copyWB As Workbook
    Dim baseName As String
    
    Dim skipped As Collection
    Dim key As Variant
    
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    
    Set srcWB = ThisWorkbook
    Set wsLA = srcWB.Worksheets("list_actual")
    Set wsLP = srcWB.Worksheets("list_predicted")
    Set wsInfo = srcWB.Worksheets("Info_Sheet")
    Set skipped = New Collection
    
    '==============================
    ' Build BASE FILE NAME (prevent Spanish/English overwrite)
    '==============================
    Dim testName As String
    Dim langTag As String
    
    baseName = Trim$(CStr(wsInfo.Range("B6").Value))   'ex: Grade 4 Math
    If Len(baseName) = 0 Then
        MsgBox "Info_Sheet!B6 is blank. Please enter the file name before running the macro.", vbExclamation
        GoTo CleanExit
    End If
    
    testName = Trim$(CStr(wsInfo.Range("B2").Value))   'ex: "... Math Spanish ...", or "... English 2 EOC ..."
    langTag = GetLanguageTag(testName)                 'returns "Spanish", "English", or ""
    
    If Len(langTag) > 0 Then
        baseName = baseName & " " & langTag
    End If
    
    '==============================
    ' Pick ROOT output folder
    '==============================
    Set fd = Application.FileDialog(msoFileDialogFolderPicker)
    fd.Title = "Pick ROOT folder (campus folders inside it)"
    If fd.Show <> -1 Then GoTo CleanExit
    rootFolder = fd.SelectedItems(1)
    
    '==============================
    ' Build campus sets
    '==============================
    Set dictA = CreateObject("Scripting.Dictionary")
    Set dictP = CreateObject("Scripting.Dictionary")
    Set dictBoth = CreateObject("Scripting.Dictionary")
    
    dictA.CompareMode = vbTextCompare
    dictP.CompareMode = vbTextCompare
    dictBoth.CompareMode = vbTextCompare
    
    'list_actual campuses (Column C)
    lastRow = wsLA.Cells(wsLA.Rows.Count, 3).End(xlUp).Row
    For r = 3 To lastRow
        campus = Trim$(CStr(wsLA.Cells(r, 3).Value))
        If Len(campus) > 0 Then
            If Not dictA.Exists(campus) Then dictA.Add campus, 1
        End If
    Next r
    
    'list_predicted campuses (Column C)
    lastRow = wsLP.Cells(wsLP.Rows.Count, 3).End(xlUp).Row
    For r = 3 To lastRow
        campus = Trim$(CStr(wsLP.Cells(r, 3).Value))
        If Len(campus) > 0 Then
            If Not dictP.Exists(campus) Then dictP.Add campus, 1
        End If
    Next r
    
    'Intersection
    For Each key In dictA.Keys
        If dictP.Exists(CStr(key)) Then
            dictBoth.Add CStr(key), 1
        Else
            skipped.Add "Missing in list_predicted: " & CStr(key)
        End If
    Next key
    
    For Each key In dictP.Keys
        If Not dictA.Exists(CStr(key)) Then
            skipped.Add "Missing in list_actual: " & CStr(key)
        End If
    Next key
    
    If dictBoth.Count = 0 Then
        MsgBox "No campuses matched between list_actual and list_predicted (Column C).", vbExclamation
        GoTo CleanExit
    End If
    
    '==============================
    ' Create campus files
    '==============================
    For Each key In dictBoth.Keys
        campus = CStr(key)
        
        campusFolder = rootFolder & Application.PathSeparator & CleanFileName(campus)
        EnsureFolderExists campusFolder
        
        tmpPath = campusFolder & Application.PathSeparator & "TMP_" & CleanFileName(campus) & ".xlsx"
        If Len(Dir(tmpPath)) > 0 Then Kill tmpPath
        
        srcWB.SaveCopyAs tmpPath
        Set copyWB = Workbooks.Open(tmpPath)
        
        'Set campus on tabs
        On Error Resume Next
        copyWB.Worksheets("C_actual_PLs").Range("K1").Value = campus
        copyWB.Worksheets("C_predicted_PLs").Range("K1").Value = campus
        copyWB.Worksheets("C_stu_grps").Range("O3").Value = campus
        On Error GoTo 0
        
        'Filter lists (Row 2 is headers)
        FilterCampus copyWB.Worksheets("list_actual"), campus
        FilterCampus copyWB.Worksheets("list_predicted"), campus
        
        Application.Calculate
        
        finalPath = campusFolder & Application.PathSeparator & _
                    CleanFileName(baseName) & " - " & CleanFileName(campus) & ".xlsx"
        
        'Never overwrite
        finalPath = NextAvailablePath(finalPath)
        
        copyWB.SaveAs Filename:=finalPath, FileFormat:=xlOpenXMLWorkbook
        copyWB.Close SaveChanges:=False
        
        If Len(Dir(tmpPath)) > 0 Then Kill tmpPath
    Next key
    
    '==============================
    ' Log skipped campuses
    '==============================
    If skipped.Count > 0 Then
        WriteSkipLog rootFolder, CleanFileName(baseName), skipped
        MsgBox "Done! Created " & dictBoth.Count & " campus files." & vbCrLf & _
               "Some campuses were skipped. See the log in the root folder.", vbInformation
    Else
        MsgBox "Done! Created " & dictBoth.Count & " campus files.", vbInformation
    End If

CleanExit:
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True

End Sub

'==================================================
' Helpers
'==================================================

Private Function GetLanguageTag(ByVal s As String) As String
    Dim t As String
    t = LCase$(Trim$(s))
    
    'Your real examples:
    'English: "... Interim English 2 EOC Assessment ..."
    'Spanish: "... Interim Math Spanish Assessment, Grade 4 ..."
    If InStr(1, t, "spanish", vbTextCompare) > 0 Then
        GetLanguageTag = "Spanish"
    ElseIf InStr(1, t, "interim english", vbTextCompare) > 0 _
        Or InStr(1, t, " english ", vbTextCompare) > 0 Then
        GetLanguageTag = "English"
    Else
        GetLanguageTag = vbNullString
    End If
End Function

Private Function NextAvailablePath(ByVal fullPath As String) As String
    Dim base As String, ext As String
    Dim n As Long
    
    If Len(Dir(fullPath)) = 0 Then
        NextAvailablePath = fullPath
        Exit Function
    End If
    
    ext = Mid$(fullPath, InStrRev(fullPath, "."))
    base = Left$(fullPath, Len(fullPath) - Len(ext))
    
    n = 1
    Do
        NextAvailablePath = base & " (" & n & ")" & ext
        n = n + 1
    Loop While Len(Dir(NextAvailablePath)) > 0
End Function

Private Sub EnsureFolderExists(ByVal folderPath As String)
    If Len(Dir(folderPath, vbDirectory)) = 0 Then MkDir folderPath
End Sub

Private Sub FilterCampus(ByVal ws As Worksheet, ByVal campus As String)
    Dim lastRow As Long, lastCol As Long
    Dim rng As Range
    
    'Clear any existing filter
    If ws.AutoFilterMode Then
        On Error Resume Next
        ws.ShowAllData
        On Error GoTo 0
        ws.AutoFilterMode = False
    End If
    
    'Headers are on row 2
    lastRow = ws.Cells(ws.Rows.Count, "C").End(xlUp).Row
    lastCol = ws.Cells(2, ws.Columns.Count).End(xlToLeft).Column
    
    If lastRow < 2 Or lastCol < 1 Then Exit Sub
    
    Set rng = ws.Range(ws.Cells(2, 1), ws.Cells(lastRow, lastCol))
    rng.AutoFilter Field:=3, Criteria1:=campus
    
    'Helps the saved file open with headers in view
    ws.Activate
    ws.Range("A2").Select
End Sub

Private Sub WriteSkipLog(ByVal rootFolder As String, ByVal baseName As String, ByVal skipped As Collection)
    Dim f As Integer, i As Long, path As String
    
    path = rootFolder & Application.PathSeparator & baseName & "_CampusMismatchLog.txt"
    f = FreeFile
    
    Open path For Output As #f
    Print #f, "Campus mismatch log - " & Format(Now, "yyyy-mm-dd hh:nn:ss")
    Print #f, "Rule: campus must exist in BOTH list_actual and list_predicted (Column C)."
    Print #f, ""
    
    For i = 1 To skipped.Count
        Print #f, skipped(i)
    Next i
    
    Close #f
End Sub

Private Function CleanFileName(ByVal s As String) As String
    Dim bad As Variant, i As Long
    bad = Array("\", "/", ":", "*", "?", """", "<", ">", "|")
    For i = LBound(bad) To UBound(bad)
        s = Replace(s, bad(i), "_")
    Next i
    s = Trim$(s)
    If Len(s) = 0 Then s = "Campus"
    CleanFileName = s
End Function



