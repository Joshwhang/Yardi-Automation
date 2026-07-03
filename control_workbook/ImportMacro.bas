Attribute VB_Name = "ImportMacro"
Option Explicit

Sub RunMonthlyImport()
    Dim period As String
    Dim basePath As String
    Dim cmd As String
    Dim shellObj As Object
    Dim exitCode As Long
    Dim fso As Object
    Dim cleanFile As String
    Dim reviewFile As String
    Dim cleanCount As Long
    Dim reviewCount As Long

    period = InputBox("Enter the period to process (e.g. 2025-06):", "Run Monthly Import")
    If period = "" Then Exit Sub

    basePath = ThisWorkbook.Path

    cmd = "python -m engine.cli --inbox """ & basePath & _
          "\Inbox"" --master """ & basePath & "\master_building_list.xlsx"" --period """ & _
          period & """ --outdir """ & basePath & "\Output"""

    Set shellObj = CreateObject("WScript.Shell")
    shellObj.CurrentDirectory = basePath
    exitCode = shellObj.Run(cmd, 0, True)

    If exitCode <> 0 Then
        MsgBox "Import failed (exit code " & exitCode & ")." & vbCrLf & _
               "Check that Python is installed and on PATH, and that the Inbox/master list exist.", _
               vbCritical, "Monthly Import Failed"
        Exit Sub
    End If

    Set fso = CreateObject("Scripting.FileSystemObject")
    cleanFile = basePath & "\Output\yardi_import_" & period & ".csv"
    reviewFile = basePath & "\Output\review_log_" & period & ".csv"

    cleanCount = CountDataRows(fso, cleanFile)
    reviewCount = CountDataRows(fso, reviewFile)

    MsgBox cleanCount & " buildings processed successfully." & vbCrLf & _
           reviewCount & " flagged for review." & vbCrLf & vbCrLf & _
           "See the Output folder for details.", _
           vbInformation, "Monthly Import Complete"
End Sub

Private Function CountDataRows(fso As Object, filePath As String) As Long
    Dim ts As Object
    Dim lineCount As Long

    If Not fso.FileExists(filePath) Then
        CountDataRows = 0
        Exit Function
    End If

    Set ts = fso.OpenTextFile(filePath, 1)
    lineCount = -1 ' first line is the header
    Do While Not ts.AtEndOfStream
        ts.ReadLine
        lineCount = lineCount + 1
    Loop
    ts.Close

    If lineCount < 0 Then lineCount = 0
    CountDataRows = lineCount
End Function
