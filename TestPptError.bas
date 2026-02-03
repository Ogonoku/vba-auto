Attribute VB_Name = "TestPptError"
Option Explicit

' Test module for PowerPoint VBA — with deliberate COMPILE error
' Used to test compile_check_ppt.py (error detection)

Sub ProcessSlide()
    Dim sld As Object
    Set sld = ActiveWindow.View.Slide
    Debug.Print "OK"
End Sub

Sub CauseCompileError()
    ' Compile error: UBound expects an array, x is not an array -> "Expected array"
    Dim x As Long
    x = 10
    Dim bad As Long
    bad = UBound(x)
End Sub
