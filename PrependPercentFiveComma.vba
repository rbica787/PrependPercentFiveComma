Option Explicit

Public Sub PrependPercentFiveComma()

    Dim ws As Worksheet
    Dim lastRow As Long
    Dim r As Long
    Dim cellText As String
    Const prefix As String = "%5, "

    Set ws = ActiveSheet

    'Verify that A5 contains the expected worksheet heading.
    If StrComp(Trim$(CStr(ws.Range("A5").Value)), _
               "Alarm Description", vbTextCompare) <> 0 _
       And StrComp(Trim$(CStr(ws.Range("A5").Value)), _
                   "Log Description", vbTextCompare) <> 0 Then
        Exit Sub
    End If

    Application.ScreenUpdating = False

    On Error GoTo CleanUp

    lastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row

    For r = 6 To lastRow

        With ws.Cells(r, "A")

            If Not .HasFormula Then

                cellText = CStr(.Value)

                If Len(cellText) > 0 Then

                    'Only add the prefix if "%5" is not already present anywhere in the cell.
                    If InStr(1, cellText, "%5", vbTextCompare) = 0 Then
                        .Value = prefix & cellText
                    End If

                End If

            End If

        End With

    Next r

CleanUp:
    Application.ScreenUpdating = True

End Sub
