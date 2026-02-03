Attribute VB_Name = "TestExcel"
Option Explicit

' Test module for Excel VBA
' ProcessCells - working macro (uses Debug.Print, no MsgBox)
' CauseError - causes runtime error (to test Break Mode handling)

Sub ProcessCells()
    ' Working macro - fills A1:A5 with numbers and doubles them
    Dim ws As Worksheet
    Dim i As Long

    Set ws = ActiveSheet

    ' Fill and process cells A1 to A5
    For i = 1 To 5
        ws.Cells(i, 1).Value = i * 10
    Next i

    ' Double the values
    For i = 1 To 5
        ws.Cells(i, 1).Value = ws.Cells(i, 1).Value * 2
    Next i

    Debug.Print "SUCCESS: ProcessCells completed"
End Sub

Sub CauseError()
    ' This macro causes a runtime error (Division by zero)
    ' Used to test Break Mode handling
    Dim x As Long
    Dim y As Long

    Debug.Print "Starting CauseError..."

    x = 10
    y = 0

    ' This will cause "Division by zero" error
    Debug.Print x / y

    Debug.Print "This line will never execute"
End Sub
