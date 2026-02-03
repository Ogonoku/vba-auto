Attribute VB_Name = "TestWordError"
Option Explicit

' Test module for Word VBA — with deliberate COMPILE error
' Used to test compile_check_word.py (error detection)

Sub ProcessDocument()
    Dim doc As Document
    Set doc = ActiveDocument
    doc.Content.InsertAfter "Test"
    Debug.Print "OK"
End Sub

Sub CauseCompileError()
    ' Compile error: UBound expects an array, x is not an array -> "Expected array"
    Dim x As Long
    x = 10
    Dim bad As Long
    bad = UBound(x)
End Sub
