Attribute VB_Name = "DealDataAutomation"
' ==========================================================================
' DealDataAutomation.bas
' VBA module for triggering the Deal_Data Python pipeline from Excel.
'
' Installation:
'   1. Open the sizing model (.xlsm) in Excel.
'   2. Press Alt+F11 to open the VBA editor.
'   3. File > Import File > select this .bas file.
'   4. Close the VBA editor.
'   5. Assign RunDealData() to a button on the control sheet.
'
' Control sheet layout (any sheet named "DD Control" or first sheet):
'   B3  : Deal ID (string)
'   B4  : Run Email   (TRUE/FALSE)
'   B5  : Run OM      (TRUE/FALSE)
'   B6  : Run Spreadsheet (TRUE/FALSE)
'   B7  : Overwrite Existing (TRUE/FALSE)
'   B9  : Status (written by macro)
'   B10 : Last Run   (written by macro)
'
' The macro auto-detects the Deal_Data folder relative to the model location
' by walking up to find the Z_Automations\Deal_Data directory.
' ==========================================================================
Option Explicit

Private Const DEAL_DATA_FOLDER_NAME As String = "Deal_Data"
Private Const AUTOMATIONS_FOLDER_NAME As String = "Z_Automations"
Private Const PROJECT_TAG As String = "DEAL_DATA"

' --------------------------------------------------------------------------
' Public macro — assign to a Run button on the control sheet
' --------------------------------------------------------------------------
Public Sub RunDealData()
    Dim dealDataDir As String
    dealDataDir = FindDealDataDir()
    If dealDataDir = "" Then
        MsgBox "Could not locate the Deal_Data automation folder. " & _
               "Expected to find Z_Automations\Deal_Data relative to this workbook.", _
               vbCritical, "Deal_Data"
        Exit Sub
    End If

    ' ---- No control sheet needed — all defaults hardcoded ----
    ' dealId is derived from the model file path by Python (deal folder name).
    ' All sources run by default; overwrite is always True.
    Dim dealId As String
    dealId = ThisWorkbook.Name
    If InStr(dealId, ".") > 0 Then
        dealId = Left(dealId, InStrRev(dealId, ".") - 1)
    End If

    Dim runEmail As Boolean
    Dim runOM As Boolean
    Dim runSpreadsheet As Boolean
    Dim overwriteExisting As Boolean
    runEmail        = True
    runOM           = True
    runSpreadsheet  = True
    overwriteExisting = True

    ' ---- Build request JSON ----
    Dim modelPath As String
    modelPath = Replace(GetLocalModelPath(), "\", "\\")  ' escape backslashes for JSON

    Dim requestJson As String
    requestJson = "{" & vbNewLine
    requestJson = requestJson & "  ""deal_id"": """ & EscapeJson(dealId) & """," & vbNewLine
    requestJson = requestJson & "  ""model_file_path"": """ & modelPath & """," & vbNewLine
    requestJson = requestJson & "  ""run_email"": " & LCase(CStr(runEmail)) & "," & vbNewLine
    requestJson = requestJson & "  ""run_om"": " & LCase(CStr(runOM)) & "," & vbNewLine
    requestJson = requestJson & "  ""run_spreadsheet"": " & LCase(CStr(runSpreadsheet)) & "," & vbNewLine
    requestJson = requestJson & "  ""overwrite_existing"": " & LCase(CStr(overwriteExisting)) & "," & vbNewLine
    requestJson = requestJson & "  ""use_ai_resolver"": true," & vbNewLine

    ' ---- Allocate TEMP file paths (same timestamp so filenames are paired) ----
    Dim ts As String
    ts = Format(Now, "yyyymmddhhnnss")
    Dim resultsFile As String
    resultsFile = Environ("TEMP") & "\dd_results_" & ts & ".json"

    requestJson = requestJson & "  ""results_file"": """ & Replace(resultsFile, "\", "\\") & """" & vbNewLine
    requestJson = requestJson & "}"

    ' ---- Write request to TEMP (no spaces, no permission issues) ----
    Dim requestFile As String
    requestFile = Environ("TEMP") & "\dd_request_" & ts & ".json"
    WriteTextFile requestFile, requestJson

    ' ---- Ensure runs\ folder exists before launching ----
    Dim fso2 As Object
    Set fso2 = CreateObject("Scripting.FileSystemObject")
    Dim runsDir As String
    runsDir = dealDataDir & "\runs"
    If Not fso2.FolderExists(runsDir) Then fso2.CreateFolder runsDir

    ' ---- Use TEMP for output file (no spaces, no permission issues) ----
    Dim outputFile As String
    outputFile = Environ("TEMP") & "\dd_output_" & Format(Now, "yyyymmddhhnnss") & ".txt"

    ' ---- Get 8.3 short paths to survive spaces in Deal_Data dir ----
    Dim shortDealDataDir As String
    shortDealDataDir = fso2.GetFolder(dealDataDir).ShortPath

    Dim shortRequestFile As String
    shortRequestFile = requestFile  ' written to TEMP already — use as-is

    ' ---- Build cmd /c command (mirrors RentRoll pattern) ----
    Dim fullCmd As String
    fullCmd = Environ("COMSPEC") & " /c " & _
              "cd /d """ & shortDealDataDir & """ && " & _
              "python Deal_Data.py --request """ & shortRequestFile & """ " & _
              "--project-tag " & PROJECT_TAG & _
              " > """ & outputFile & """ 2>&1"

    ' ---- Launch via WScript.Shell.Run (more reliable than Shell() for hidden windows) ----
    Dim exitCode As Long
    exitCode = 0
    Dim launched As Boolean
    launched = False
    Dim pid As Double
    pid = 1   ' non-zero sentinel so polling loop runs

    On Error Resume Next
    Dim wsh As Object
    Set wsh = CreateObject("WScript.Shell")
    ' Run async (bWaitOnReturn=False) so we can poll; window style 1=normal briefly, 0=hidden
    wsh.Run fullCmd, 0, False
    If Err.Number = 0 Then
        launched = True
    Else
        Err.Clear
        ' Last resort: VBA Shell with normal window
        pid = Shell(fullCmd, vbNormalFocus)
        If Err.Number = 0 And pid <> 0 Then launched = True Else Err.Clear
    End If
    On Error GoTo 0

    If Not launched Then
        MsgBox "Failed to launch Deal_Data. Check that Python is on your PATH.", vbCritical, "Deal_Data"
        Exit Sub
    End If

    ' ---- Poll for completion: wait until DD_RESULT: appears in output file ----
    If pid <> 0 Then
        Dim waitStart As Double
        waitStart = Timer
        Do
            DoEvents
            Application.Wait Now + TimeValue("00:00:03")
            If fso2.FileExists(outputFile) Then
                Dim fileContent As String
                fileContent = ReadTextFile(outputFile)
                If InStr(fileContent, "DD_RESULT:") > 0 Then Exit Do
            End If
            If Timer - waitStart > 300 Then Exit Do  ' 5-minute timeout
        Loop
    End If

    ' ---- Parse Python result line (for status / error reporting) ----
    Dim resultLine As String
    resultLine = ExtractResultLine(outputFile)
    Dim runStatus As String
    runStatus = ExtractJsonString(resultLine, "status")
    If runStatus = "" Then runStatus = IIf(exitCode = 0, "success", "failed")

    ' ---- Apply cell plan — Python extracted, VBA writes (workbook stays open) ----
    Dim sumPgSheet As Worksheet
    On Error Resume Next
    Set sumPgSheet = ThisWorkbook.Sheets("Sum. Pg")
    On Error GoTo 0

    Dim nWritten As Long, nSkipped As Long, nConflicts As Long
    nWritten = 0: nSkipped = 0: nConflicts = 0

    If runStatus = "success" Or runStatus = "partial" Then
        If Not sumPgSheet Is Nothing Then
            Application.Calculation = xlCalculationManual
            Application.ScreenUpdating = False
            ApplyCellPlan resultsFile, sumPgSheet, overwriteExisting, nWritten, nSkipped, nConflicts
            Application.Calculation = xlCalculationAutomatic
            Application.ScreenUpdating = True
        End If
        MsgBox "Deal_Data extraction complete." & _
               IIf(nWritten = 0, " NOTE: 0 fields extracted — check that source files exist in the deal folder.", "") & _
               IIf(runStatus = "partial", " Some warnings in output log.", ""), _
               vbInformation, "Deal_Data"
    Else
        MsgBox "Deal_Data pipeline failed." & vbNewLine & _
               "Check output log: " & outputFile, vbCritical, "Deal_Data"
    End If
End Sub

' --------------------------------------------------------------------------
' Helpers
' --------------------------------------------------------------------------

Private Function GetLocalModelPath() As String
    ' Returns the local file system path to this workbook.
    ' Handles the case where Excel reports a SharePoint/OneDrive URL
    ' instead of a local path (same fix used in RentRollImport).
    Dim fullName As String
    fullName = ThisWorkbook.FullName

    ' Not a URL — already a local path
    If Left(fullName, 4) <> "http" Then
        GetLocalModelPath = fullName
        Exit Function
    End If

    ' SharePoint URL: extract relative path after the /Deals/Deals/ segment
    Dim marker As String
    marker = "/Deals/Deals/"
    Dim pos As Long
    pos = InStr(fullName, marker)
    If pos > 0 Then
        Dim relativePath As String
        relativePath = Mid(fullName, pos + Len(marker))
        relativePath = Replace(relativePath, "%20", " ")   ' URL-decode spaces
        relativePath = Replace(relativePath, "/", "\")
        GetLocalModelPath = Environ("USERPROFILE") & _
            "\Saluda Grade Advisory LLC\Saluda Grade CRE - Deals\Deals\" & relativePath
        Exit Function
    End If

    ' Fallback: build from known base + workbook name (last resort)
    GetLocalModelPath = Environ("USERPROFILE") & _
        "\Saluda Grade Advisory LLC\Saluda Grade CRE - Deals\Deals\" & ThisWorkbook.Name
End Function



Private Function FindDealDataDir() As String
    ' Walk up from the workbook location looking for Z_Automations\Deal_Data
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")

    Dim dir As String
    dir = ThisWorkbook.Path

    Dim i As Integer
    For i = 1 To 10
        Dim candidate As String
        candidate = dir & "\" & AUTOMATIONS_FOLDER_NAME & "\" & DEAL_DATA_FOLDER_NAME
        If fso.FolderExists(candidate) Then
            FindDealDataDir = candidate
            Exit Function
        End If
        ' Walk up one level
        Dim slashPos As Long
        slashPos = InStrRev(dir, "\")
        If slashPos <= 1 Then Exit For
        Dim parentDir As String
        parentDir = Left(dir, slashPos - 1)
        If parentDir = dir Or parentDir = "" Then Exit For
        dir = parentDir
    Next i

    ' Hardcoded fallback — resolve relative to this workbook's Deals root
    Dim fallback As String
    fallback = fso.GetParentFolderName(ThisWorkbook.Path)  ' one up from model folder
    fallback = fso.GetParentFolderName(fallback)            ' two up — should be Deals\
    fallback = fallback & "\" & AUTOMATIONS_FOLDER_NAME & "\" & DEAL_DATA_FOLDER_NAME
    If fso.FolderExists(fallback) Then
        FindDealDataDir = fallback
        Exit Function
    End If

    ' Last resort: try the known absolute path
    Dim absolute As String
    absolute = "C:\Users\JonahLevy\Saluda Grade Advisory LLC\Saluda Grade CRE - Deals\Deals\" & _
               AUTOMATIONS_FOLDER_NAME & "\" & DEAL_DATA_FOLDER_NAME
    If fso.FolderExists(absolute) Then
        FindDealDataDir = absolute
        Exit Function
    End If

    FindDealDataDir = ""
End Function


Private Function FolderExists(path As String) As Boolean
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    FolderExists = fso.FolderExists(path)
End Function


Private Sub WriteTextFile(filePath As String, content As String)
    ' Ensure directory exists
    Dim dir As String
    dir = Left(filePath, InStrRev(filePath, "\") - 1)
    On Error Resume Next
    MkDir dir
    On Error GoTo 0

    Dim fileNo As Integer
    fileNo = FreeFile
    Open filePath For Output As #fileNo
    Print #fileNo, content
    Close #fileNo
End Sub


Private Function ReadTextFile(filePath As String) As String
    On Error GoTo Fail
    Dim fileNo As Integer
    fileNo = FreeFile
    Dim content As String
    Dim line As String
    Open filePath For Input As #fileNo
    Do While Not EOF(fileNo)
        Line Input #fileNo, line
        content = content & line & vbNewLine
    Loop
    Close #fileNo
    ReadTextFile = content
    Exit Function
Fail:
    ReadTextFile = ""
End Function


Private Function ExtractResultLine(outputFile As String) As String
    Dim content As String
    content = ReadTextFile(outputFile)
    Dim lines() As String
    lines = Split(content, vbNewLine)
    Dim i As Integer
    For i = UBound(lines) To 0 Step -1
        If Left(lines(i), 10) = "DD_RESULT:" Then
            ExtractResultLine = Mid(lines(i), 11)
            Exit Function
        End If
    Next i
    ExtractResultLine = ""
End Function



Private Function EscapeJson(s As String) As String
    s = Replace(s, "\", "\\")
    s = Replace(s, """", "\""")
    EscapeJson = s
End Function


Private Function ExtractJsonNumber(json As String, key As String) As String
    Dim pattern As String
    pattern = """" & key & """:\s*(\d+)"
    ' Simple search without regex — find key then read digits
    Dim pos As Long
    pos = InStr(json, """" & key & """:")
    If pos = 0 Then
        ExtractJsonNumber = "0"
        Exit Function
    End If
    pos = pos + Len(key) + 3  ' skip past ":"
    ' Skip whitespace
    Do While Mid(json, pos, 1) = " " Or Mid(json, pos, 1) = Chr(9)
        pos = pos + 1
    Loop
    Dim numStr As String
    numStr = ""
    Do While IsNumeric(Mid(json, pos, 1)) Or Mid(json, pos, 1) = "."
        numStr = numStr & Mid(json, pos, 1)
        pos = pos + 1
    Loop
    ExtractJsonNumber = IIf(numStr = "", "0", numStr)
End Function


Private Function ExtractJsonString(json As String, key As String) As String
    ' Extract a string value from a simple flat JSON line: "key": "value"
    Dim searchFor As String
    searchFor = """" & key & """"
    Dim pos As Long
    pos = InStr(json, searchFor)
    If pos = 0 Then
        ExtractJsonString = ""
        Exit Function
    End If
    pos = pos + Len(searchFor) + 1  ' skip past the key and colon
    ' Skip whitespace and colon
    Do While pos <= Len(json) And (Mid(json, pos, 1) = " " Or Mid(json, pos, 1) = ":")
        pos = pos + 1
    Loop
    If Mid(json, pos, 1) <> """" Then
        ExtractJsonString = ""
        Exit Function
    End If
    pos = pos + 1  ' skip opening quote
    Dim result As String
    result = ""
    Do While pos <= Len(json) And Mid(json, pos, 1) <> """"
        result = result & Mid(json, pos, 1)
        pos = pos + 1
    Loop
    ExtractJsonString = result
End Function


' --------------------------------------------------------------------------
' ApplyCellPlan — reads dd_results_*.json and writes to Sum. Pg directly.
' Each line of the file is a compact JSON object:
'   {"cell":"C7","value":"Atria at Crabtree Valley","source":"spreadsheet","conflict_comment":""}
' VBA writes cell values and adds comments; the .xlsm never needs to close.
' --------------------------------------------------------------------------
Private Sub ApplyCellPlan(resultsFile As String, ws As Worksheet, _
                          overwriteExisting As Boolean, _
                          ByRef nWritten As Long, ByRef nSkipped As Long, _
                          ByRef nConflicts As Long)
    If ws Is Nothing Then Exit Sub
    If Len(Dir(resultsFile)) = 0 Then Exit Sub   ' file not created = no candidates found

    Dim f As Integer
    f = FreeFile
    Open resultsFile For Input As #f
    Do While Not EOF(f)
        Dim ln As String
        Line Input #f, ln
        ln = Trim(ln)
        If Left(ln, 1) = "{" Then
            Dim cellAddr As String
            cellAddr = ExtractJsonString(ln, "cell")
            Dim cellVal As String
            cellVal = ExtractJsonString(ln, "value")
            Dim conflictComment As String
            conflictComment = ExtractJsonString(ln, "conflict_comment")

            If cellAddr <> "" And cellVal <> "" Then
                Dim existing As String
                existing = Trim(CStr(ws.Range(cellAddr).Value))
                If existing = "" Or overwriteExisting Then
                    ' Coerce to number if the value looks numeric
                    Dim writeVal As Variant
                    If IsNumeric(cellVal) Then
                        writeVal = CDbl(cellVal)
                    Else
                        writeVal = cellVal
                    End If
                    ws.Range(cellAddr).Value = writeVal
                    nWritten = nWritten + 1

                    ' Add conflict comment if present
                    If conflictComment <> "" Then
                        nConflicts = nConflicts + 1
                        On Error Resume Next
                        If ws.Range(cellAddr).Comment Is Nothing Then
                            ws.Range(cellAddr).AddComment conflictComment
                        Else
                            ws.Range(cellAddr).Comment.Text conflictComment
                        End If
                        On Error GoTo 0
                    End If
                Else
                    nSkipped = nSkipped + 1
                End If
            End If
        End If
    Loop
    Close #f
End Sub
