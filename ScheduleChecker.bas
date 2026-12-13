Attribute VB_Name = "Module1"
Sub BackupSchedule()
    Dim backupFolder As String
    Dim fileName As String
        ' Path to a Backups folder next to this workbook
    backupFolder = ThisWorkbook.Path & Application.PathSeparator & "Backups"

    ' Create the Backups folder if it doesn't exist yet
    If Dir(backupFolder, vbDirectory) = "" Then MkDir backupFolder

    ' Name the copy with the current date and time
    fileName = backupFolder & Application.PathSeparator & _
        "Schedule_Backup_" & Format(Now, "yyyy-mm-dd_hhmm") & ".xlsm"

    ' Save a copy without changing the open file
    ThisWorkbook.SaveCopyAs fileName

    MsgBox "Backup saved to:" & vbCrLf & fileName
    

End Sub

Sub HealthCheck()
    Dim ws As Worksheet
    Dim lastRow As Long
    Dim r As Long
    Dim issueCount As Long
    Dim notes As String

    ' Find the sheet and its last filled row
    Set ws = ThisWorkbook.Sheets("Schedule")
    lastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row

    ' Clear old highlights and notes so each run starts fresh
    ws.Range("A2:G" & lastRow).Interior.ColorIndex = xlNone
    ws.Range("G2:G" & lastRow).ClearContents
    ws.Range("G1").Value = "Health Check"

    ' Check each task row
    For r = 2 To lastRow
        notes = ""

        ' Check 1: missing owner
        If Trim(ws.Cells(r, "C").Value) = "" Then
            ws.Cells(r, "C").Interior.Color = RGB(255, 199, 206)
            notes = notes & "Missing owner. "
        End If

        ' Check 2: finish date before start date
        If ws.Cells(r, "E").Value < ws.Cells(r, "D").Value Then
            ws.Range(ws.Cells(r, "D"), ws.Cells(r, "E")).Interior.Color = RGB(255, 199, 206)
            notes = notes & "Finish before start. "
        End If

        ' Check 3: overdue and not done
        If ws.Cells(r, "E").Value < Date And ws.Cells(r, "F").Value <> "Done" Then
            ws.Cells(r, "E").Interior.Color = RGB(255, 199, 206)
            notes = notes & "Overdue. "
        End If

        ' If this row had any problem, write the note and count it
        If notes <> "" Then
            ws.Cells(r, "G").Value = notes
            issueCount = issueCount + 1
        End If
    Next r

    MsgBox "Health check complete." & vbCrLf & issueCount & " task(s) need attention."
End Sub
