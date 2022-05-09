Attribute VB_Name = "CounterLib"
' Score Counter (+/-)
Sub Plus()
With ActivePresentation.Slides(10).Shapes("RedCounter").TextFrame.TextRange
.Text = .Text + 1
End With
On Error Resume Next
Next
End Sub
Sub Minus()
With ActivePresentation.Slides(10).Shapes("RedCounter").TextFrame.TextRange
.Text = .Text - 1
End With
On Error Resume Next
Next
End Sub
' Score Counter with Text Resizing
Sub Plus()
With ActivePresentation.Slides(1).Shapes("score").TextFrame.TextRange
    If .Text >= 99 Then
    .Text = .Text + 1
    .Font.Size = 96
    Else
    .Text = .Text + 1
    End If
End With
On Error Resume Next
Next
End Sub
Sub Minus()
With ActivePresentation.Slides(1).Shapes("score").TextFrame.TextRange
    If .Text <= 100 Then
    .Text = .Text - 1
    .Font.Size = 138
    Else
    .Text = .Text - 1
    End If
End With
On Error Resume Next
Next
End Sub
' Slide Counter
Sub Numb()
Dim sFormat As String
sFormat = "000"
With ActivePresentation.Slides(1).Shapes("num").TextFrame.TextRange
.Text = Format(ActivePresentation.Slides(1).SlideNumber, sFormat)
End With
On Error Resume Next
Next
End Sub
' Offset Challenge Counter
Sub Numb()
Dim sFormat As String
Dim x As Long
Dim FirstChall As Long
FirstChall = 1
sFormat = "000"
For x = FirstChall To ActivePresentation.Slides.count
With ActivePresentation.Slides(x).Shapes("num").TextFrame.TextRange
.Text = Format(ActivePresentation.Slides(x).SlideNumber, sFormat)
End With
On Error Resume Next
Next
End Sub
' Offset Score Counter (+/-)
Sub Plus()
Dim x As Long
Dim FirstChall As Long
FirstChall = Y
For x = FirstChall To ActivePresentation.Slides.count
With ActivePresentation.Slides(X).Shapes("Cou").TextFrame.TextRange
.Text = .Text + 1
End With
On Error Resume Next
Next
End Sub
Sub Minus()
Dim x As Long
Dim FirstChall As Long
FirstChall = Y
For x = FirstChall To ActivePresentation.Slides.count
With ActivePresentation.Slides(X).Shapes("Cou").TextFrame.TextRange
.Text = .Text - 1
End With
On Error Resume Next
Next
End Sub
