Attribute VB_Name = "Module1"
Sub SendWhatsAppMessages()

    Dim ws As Worksheet
    Set ws = ThisWorkbook.Sheets("Sheet1")

    Dim lastRow As Long
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row

    Dim todayCol As Long
    Dim col As Long

    ' ===== FIND TODAY'S DATE COLUMN (ULTRA SAFE VERSION) =====
For col = 1 To ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    
    If IsDate(ws.Cells(1, col).Value) Then
        
        If Int(CDate(ws.Cells(1, col).Value)) = Int(Date) Then
            todayCol = col
            Exit For
        End If
        
    End If
    
Next col

If todayCol = 0 Then
    MsgBox "Today's date column not found!", vbCritical
    Exit Sub
End If
' ==========================================================

    Dim i As Long
    Dim sentCount As Long
    sentCount = 0

    For i = 2 To lastRow

        If UCase(Trim(ws.Cells(i, todayCol).Value)) = "A" Then

            Dim studentName As String
            Dim year As String
            Dim section As String
            Dim parentMobile As String
            Dim message As String
            Dim url As String

            studentName = ws.Cells(i, 2).Value
            year = ws.Cells(i, 5).Value
            section = ws.Cells(i, 4).Value
            parentMobile = Trim(ws.Cells(i, 7).Value)

            ' Skip if mobile number is empty
            If parentMobile <> "" Then

                message = "Dear Parents," & "%0A" & _
                          "Your Child " & studentName & _
                          " of " & year & " " & section & _
                          " is absent on " & Format(Date, "dd-mm-yyyy") & "." & "%0A" & _
                          "- CollegeName"

                url = "https://wa.me/" & parentMobile & "?text=" & message

                ThisWorkbook.FollowHyperlink url

                Application.Wait Now + TimeValue("00:00:05")

                sentCount = sentCount + 1

            End If

        End If

    Next i

    MsgBox sentCount & " WhatsApp message windows opened successfully!", vbInformation

End Sub

