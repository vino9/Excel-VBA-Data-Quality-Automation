
Option Explicit

Sub DataQualityCheck()

    Dim ws As Worksheet
    Dim lastRow As Long
    Dim i As Long
    Dim studentID As String
    Dim marks As Variant
    Dim issues As String
    Dim dict As Object

    Set ws = ThisWorkbook.Worksheets("Sheet1")
    Set dict = CreateObject("Scripting.Dictionary")

    lastRow = ws.Cells(ws.Rows.Count, "B").End(xlUp).Row

    'Add output headers
    ws.Range("E1").Value = "Result"
    ws.Range("F1").Value = "Data Quality Issues"

    'First pass: count student IDs
    For i = 2 To lastRow

        studentID = Trim(CStr(ws.Cells(i, "A").Value))

        If studentID <> "" Then
            If dict.Exists(studentID) Then
                dict(studentID) = dict(studentID) + 1
            Else
                dict.Add studentID, 1
            End If
        End If

    Next i

    'Second pass: validate each record
    For i = 2 To lastRow

        issues = ""
        studentID = Trim(CStr(ws.Cells(i, "A").Value))
        marks = ws.Cells(i, "D").Value

        If studentID = "" Then
            issues = issues & "Missing Student ID; "
        ElseIf dict(studentID) > 1 Then
            issues = issues & "Duplicate Student ID; "
        End If

        If Trim(CStr(marks)) = "" Then
            issues = issues & "Missing Marks; "
        ElseIf Not IsNumeric(marks) Then
            issues = issues & "Invalid Marks; "
        ElseIf CDbl(marks) < 0 Or CDbl(marks) > 100 Then
            issues = issues & "Marks Out of Range; "
        End If

        If issues = "" Then

            If CDbl(marks) >= 50 Then
                ws.Cells(i, "E").Value = "Pass"
            Else
                ws.Cells(i, "E").Value = "Fail"
            End If

            ws.Cells(i, "F").Value = "Valid"

        Else

            ws.Cells(i, "E").Value = "Review"
            ws.Cells(i, "F").Value = issues

        End If

    Next i

    MsgBox "Data quality validation completed!", vbInformation

End Sub

