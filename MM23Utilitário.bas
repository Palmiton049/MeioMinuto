Attribute VB_Name = "Utilitário"
Dim FirstChall As Long
Sub Num()
Dim sFormat As String
Dim x As Long
FirstChall = 8
sFormat = "000"
For x = FirstChall To ActivePresentation.Slides.count
With ActivePresentation.Slides(x).Shapes("Num").TextFrame.TextRange
.Text = Format(ActivePresentation.Slides(x).SlideNumber - FirstChall + 1, sFormat)
End With
On Error Resume Next
Next
End Sub
Sub RedLabel()
Dim x As Long
Dim y As String
FirstChall = 8
y = InputBox("Nome do jogador vermelho", "RED", "Red")
For x = FirstChall To ActivePresentation.Slides.count
With ActivePresentation.Slides(x).Shapes("redtag").TextFrame.TextRange
.Text = y
End With
On Error Resume Next
Next
End Sub
Sub GreLabel()
Dim x As Long
Dim y As String
FirstChall = 8
y = InputBox("Nome do jogador verde", "GRE", "Green")
For x = FirstChall To ActivePresentation.Slides.count
With ActivePresentation.Slides(x).Shapes("gretag").TextFrame.TextRange
.Text = y
End With
On Error Resume Next
Next
End Sub
Sub ScoreReset()
Dim x As Long
FirstChall = 8
For x = FirstChall To ActivePresentation.Slides.count
With ActivePresentation.Slides(x).Shapes("Red").TextFrame.TextRange
.Text = 0
End With
With ActivePresentation.Slides(x).Shapes("Gre").TextFrame.TextRange
.Text = 0
End With
On Error Resume Next
Next
End Sub
Sub RedResetLives()
Dim x As Long
FirstChall = 8
For x = FirstChall To ActivePresentation.Slides.count
ActivePresentation.Slides(x).Shapes("redlives").TextFrame.TextRange.Text = 3
ActivePresentation.Slides(x).Shapes("red3li").Visible = True
ActivePresentation.Slides(x).Shapes("red2li").Visible = False
ActivePresentation.Slides(x).Shapes("red1li").Visible = False
ActivePresentation.Slides(x).Shapes("redassist").Visible = False
On Error Resume Next
Next
End Sub
Sub GreResetLives()
Dim x As Long
FirstChall = 8
For x = FirstChall To ActivePresentation.Slides.count
ActivePresentation.Slides(x).Shapes("grelives").TextFrame.TextRange.Text = 3
ActivePresentation.Slides(x).Shapes("gre3li").Visible = True
ActivePresentation.Slides(x).Shapes("gre2li").Visible = False
ActivePresentation.Slides(x).Shapes("gre1li").Visible = False
ActivePresentation.Slides(x).Shapes("greassist").Visible = False
On Error Resume Next
Next
End Sub
Sub HideRiddles()
Dim x As Long
FirstChall = 8
For x = FirstChall To ActivePresentation.Slides.count
ActivePresentation.Slides(x).Shapes("Tampa").Visible = True
On Error Resume Next
Next
End Sub
