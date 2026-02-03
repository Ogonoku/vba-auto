Attribute VB_Name = "TestExcelError"
Option Explicit

' Test module for Excel VBA — with deliberate COMPILE error
' Used to test compile_check_excel.py (error detection)

Sub ProcessCells()
    Dim ws As Worksheet
    Set ws = ActiveSheet
    ws.Cells(1, 1).Value = 1
    Debug.Print "OK"
End Sub

Sub CauseCompileError()
    ' Compile error: LBound expects an array, x is not an array -> "Expected array"
    Dim x As Long
    x = 10
    Dim bad As Long
    bad = LBound(x)
End Sub
