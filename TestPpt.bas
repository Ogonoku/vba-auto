Attribute VB_Name = "TestPpt"
Option Explicit

' Simple test module for PowerPoint VBA
' ProcessSlide: adds [PROCESSED] to first text shape
' CreateTestSlide: creates a new slide with test text

Sub ProcessSlide()
    Dim sld As Object
    Dim shp As Object

    On Error Resume Next
    Set sld = ActiveWindow.View.Slide
    On Error GoTo 0

    If sld Is Nothing Then
        Debug.Print "ERROR: No active slide"
        Exit Sub
    End If

    For Each shp In sld.Shapes
        If shp.HasTextFrame Then
            If shp.TextFrame.HasText Then
                shp.TextFrame.TextRange.Text = shp.TextFrame.TextRange.Text & " [PROCESSED]"
                Debug.Print "SUCCESS: Text modified"
                Exit Sub
            End If
        End If
    Next shp

    ' No text found - create test shape
    Set shp = sld.Shapes.AddTextbox(1, 100, 100, 300, 50)
    shp.TextFrame.TextRange.Text = "Test text created by macro"
    Debug.Print "SUCCESS: Test shape created"
End Sub

Sub CreateTestSlide()
    Dim pres As Object
    Dim sld As Object
    Dim shp As Object

    Set pres = ActivePresentation
    Set sld = pres.Slides.Add(pres.Slides.Count + 1, 12)

    Set shp = sld.Shapes.AddTextbox(1, 100, 100, 400, 100)
    shp.TextFrame.TextRange.Text = "Test slide for VBA automation"
    shp.TextFrame.TextRange.Font.Size = 24

    ActiveWindow.View.GotoSlide sld.SlideIndex
    Debug.Print "SUCCESS: Test slide created"
End Sub

Sub CauseError()
    ' Runtime error for testing DialogCloser and Reset
    Dim x As Long, y As Long
    x = 10
    y = 0
    Debug.Print x / y
End Sub
