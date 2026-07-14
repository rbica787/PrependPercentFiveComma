Option Explicit

Public Sub PrependPercentFiveComma()

    Dim ws As Worksheet
    Dim c As Range
    Dim sheetType As String

    Set ws = ActiveSheet

    'Only run on Alarm Object or Host Information sheets.
    sheetType = Trim$(CStr(ws.Range("A4").Value))

    If StrComp(sheetType, "Alarm Object", vbTextCompare) <> 0 And _
       StrComp(sheetType, "Host Information", vbTextCompare) <> 0 Then
        Exit Sub
    End If

    Application.ScreenUpdating = False

    On Error Resume Next

    For Each c In Selection

        If Not c.HasFormula Then

            If Len(CStr(c.Value)) > 0 Then
                c.Value = "%5, " & c.Value
            Else
                c.Value = "%5, "
            End If

        End If

    Next c

    On Error GoTo 0

    Application.ScreenUpdating = True

End Sub
