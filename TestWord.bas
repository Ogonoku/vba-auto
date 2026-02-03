Attribute VB_Name = "TestWord"
Option Explicit

' Test module for Word VBA
' ProcessDocument - working macro (uses Debug.Print, no MsgBox)
' CauseError - causes runtime error (to test Break Mode handling)

Sub ProcessDocument()
    ' Working macro - adds text to the document
    Dim doc As Document
    Dim rng As Range

    Set doc = ActiveDocument

    ' Go to end of document
    Set rng = doc.Content
    rng.Collapse wdCollapseEnd

    ' Add test text
    rng.InsertAfter "Test line added by VBA macro" & vbCrLf

    Debug.Print "SUCCESS: ProcessDocument completed"
End Sub

Sub CauseError()
    ' This macro causes a runtime error (Invalid index)
    ' Used to test Break Mode handling
    Dim doc As Document
    Dim para As Paragraph

    Debug.Print "Starting CauseError..."

    Set doc = ActiveDocument

    ' Try to access paragraph at invalid index (causes error)
    Set para = doc.Paragraphs(99999)

    Debug.Print "This line will never execute"
End Sub
