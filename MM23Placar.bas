Attribute VB_Name = "Placar"
Dim FirstChall As Long
Dim time As Date
Dim rtime As Date
Dim gtime As Date
Dim ptime As Date
Dim count As Long
Dim timecount As Integer
Dim gre As Integer
Dim red As Integer
Dim pause As Boolean
Dim redchance As Boolean
Dim grechance As Boolean
Dim x As Long
Dim actvar As Boolean
Sub Clockstart()
ActivePresentation.SlideShowWindow.View.Slide.Shapes("clock").TextFrame.TextRange.Font.Color.RGB = RGB(0, 0, 0)
ActivePresentation.SlideShowWindow.View.Slide.Shapes("clock").Fill.ForeColor.RGB = RGB(255, 255, 255)
ActivePresentation.SlideShowWindow.View.Slide.Shapes("clockmarks").Fill.ForeColor.RGB = RGB(0, 0, 0)
ActivePresentation.SlideShowWindow.View.Slide.Shapes("Tampa").Visible = False
pause = False
redchance = False
grechance = False
'ActivePresentation.SlideShowWindow.View.Slide.Shapes("pause").TextFrame.TextRange.Text = "PAUSE"
timecount = 30
time = Now()
time = DateAdd("s", timecount, time)
Do Until time < Now()
DoEvents
If pause = False Then
ActivePresentation.SlideShowWindow.View.Slide.Shapes("clock").TextFrame.TextRange = DateDiff("s", Now(), time)
End If
Loop
If time < Now() Then
If pause = False Then
ActivePresentation.SlideShowWindow.View.Slide.Shapes("clock").TextFrame.TextRange.Font.Color.RGB = RGB(255, 255, 255)
ActivePresentation.SlideShowWindow.View.Slide.Shapes("clock").TextFrame.TextRange = "0"
ActivePresentation.SlideShowWindow.View.Slide.Shapes("clock").Fill.ForeColor.RGB = RGB(0, 0, 0)
ActivePresentation.SlideShowWindow.View.Slide.Shapes("clockmarks").Fill.ForeColor.RGB = RGB(255, 255, 255)
End If
End If
End Sub
Sub Clockpause()
If pause = False Then
pause = True
ptime = time - Now()
timecount = ActivePresentation.SlideShowWindow.View.Slide.Shapes("clock").TextFrame.TextRange
'ActivePresentation.SlideShowWindow.View.Slide.Shapes("pause").TextFrame.TextRange.Text = "PAUSED"
Else
'ActivePresentation.SlideShowWindow.View.Slide.Shapes("pause").TextFrame.TextRange.Text = "PAUSE"
Clockresume
End If
End Sub
Sub Clockresume()
pause = False
redchance = False
grechance = False
time = DateAdd("s", timecount, Now())
Do Until time < Now()
DoEvents
If pause = False Then
ActivePresentation.SlideShowWindow.View.Slide.Shapes("clock").TextFrame.TextRange = DateDiff("s", Now(), time)
End If
Loop
If time < Now() Then
If pause = False Then
ActivePresentation.SlideShowWindow.View.Slide.Shapes("clock").TextFrame.TextRange.Font.Color.RGB = RGB(255, 255, 255)
ActivePresentation.SlideShowWindow.View.Slide.Shapes("clock").TextFrame.TextRange = "0"
ActivePresentation.SlideShowWindow.View.Slide.Shapes("clock").Fill.ForeColor.RGB = RGB(0, 0, 0)
ActivePresentation.SlideShowWindow.View.Slide.Shapes("clockmarks").Fill.ForeColor.RGB = RGB(255, 255, 255)
End If
End If
End Sub
Sub RedTry()
Clockpause
FirstChall = 8
For x = FirstChall To ActivePresentation.Slides.count
redchance = True
red = ActivePresentation.SlideShowWindow.View.Slide.Shapes("Red").TextFrame.TextRange.Text
rtime = DateAdd("s", red, Now())
Do Until rtime < Now()
DoEvents
If redchance = True Then
If ActivePresentation.SlideShowWindow.View.Slide.Shapes("Red").TextFrame.TextRange.Text > 0 Then
ActivePresentation.Slides(x).Shapes("Red").TextFrame.TextRange = DateDiff("s", Now(), rtime)
End If
End If
Loop
Next
End Sub
Sub RedWin()
FirstChall = 8
redchance = False
red = ActivePresentation.SlideShowWindow.View.Slide.Shapes("Red").TextFrame.TextRange.Text
For x = FirstChall To ActivePresentation.Slides.count
If timecount = 0 Then
If ActivePresentation.SlideShowWindow.View.Slide.Shapes("clock").Fill.ForeColor.RGB = RGB(0, 0, 0) Then
ActivePresentation.Slides(x).Shapes("Red").TextFrame.TextRange.Text = red
Else
ActivePresentation.Slides(x).Shapes("Red").TextFrame.TextRange.Text = red + 1
End If
Else
ActivePresentation.Slides(x).Shapes("Red").TextFrame.TextRange.Text = red + timecount
End If
On Error Resume Next
Next
End Sub
Sub GreTry()
Clockpause
FirstChall = 8
For x = FirstChall To ActivePresentation.Slides.count
grechance = True
gre = ActivePresentation.SlideShowWindow.View.Slide.Shapes("Gre").TextFrame.TextRange.Text
gtime = DateAdd("s", gre, Now())
Do Until gtime < Now()
DoEvents
If grechance = True Then
If ActivePresentation.SlideShowWindow.View.Slide.Shapes("Gre").TextFrame.TextRange.Text > 0 Then
ActivePresentation.Slides(x).Shapes("Gre").TextFrame.TextRange = DateDiff("s", Now(), gtime)
End If
End If
Loop
Next
End Sub
Sub GreWin()
FirstChall = 8
grechance = False
gre = ActivePresentation.SlideShowWindow.View.Slide.Shapes("Gre").TextFrame.TextRange.Text
For x = FirstChall To ActivePresentation.Slides.count
If timecount = 0 Then
If ActivePresentation.SlideShowWindow.View.Slide.Shapes("clock").Fill.ForeColor.RGB = RGB(0, 0, 0) Then
ActivePresentation.Slides(x).Shapes("Gre").TextFrame.TextRange.Text = gre
Else
ActivePresentation.Slides(x).Shapes("Gre").TextFrame.TextRange.Text = gre + 1
End If
Else
ActivePresentation.Slides(x).Shapes("Gre").TextFrame.TextRange.Text = gre + timecount
End If
On Error Resume Next
Next
End Sub
Sub RedLose()
FirstChall = 8
redchance = False
red = ActivePresentation.SlideShowWindow.View.Slide.Shapes("Red").TextFrame.TextRange.Text
For x = FirstChall To ActivePresentation.Slides.count
ActivePresentation.Slides(x).Shapes("Red").TextFrame.TextRange.Text = red
If ActivePresentation.Slides(x).Shapes("redlives").TextFrame.TextRange.Text > 0 Then
With ActivePresentation.Slides(x).Shapes("redlives").TextFrame.TextRange
If .Text > 0 Then
.Text = .Text - 1
Else
.Text = 0
End If
End With
With ActivePresentation.Slides(x)
If .Shapes("redlives").TextFrame.TextRange.Text = 3 Then
.Shapes("red3li").Visible = True
.Shapes("red2li").Visible = False
.Shapes("red1li").Visible = False
.Shapes("redassist").Visible = False
ElseIf .Shapes("redlives").TextFrame.TextRange.Text = 2 Then
.Shapes("red3li").Visible = False
.Shapes("red2li").Visible = True
.Shapes("red1li").Visible = False
.Shapes("redassist").Visible = False
ElseIf .Shapes("redlives").TextFrame.TextRange.Text = 1 Then
.Shapes("red3li").Visible = False
.Shapes("red2li").Visible = False
.Shapes("red1li").Visible = True
.Shapes("redassist").Visible = False
ElseIf .Shapes("redlives").TextFrame.TextRange.Text = 0 Then
.Shapes("red3li").Visible = False
.Shapes("red2li").Visible = False
.Shapes("red1li").Visible = False
.Shapes("redassist").Visible = True
End If
End With
End If
On Error Resume Next
Next
Clockpause
End Sub
Sub RedLifeLost()
FirstChall = 8
For x = FirstChall To ActivePresentation.Slides.count
If ActivePresentation.Slides(x).Shapes("redlives").TextFrame.TextRange.Text = 0 Then
ActivePresentation.Slides(x).Shapes("redlives").TextFrame.TextRange.Text = 3
ActivePresentation.Slides(x).Shapes("red3li").Visible = True
ActivePresentation.Slides(x).Shapes("red2li").Visible = False
ActivePresentation.Slides(x).Shapes("red1li").Visible = False
ActivePresentation.Slides(x).Shapes("redassist").Visible = False
If ActivePresentation.Slides(x).Shapes("Red").TextFrame.TextRange.Text < 10 Then
ActivePresentation.Slides(x).Shapes("Red").TextFrame.TextRange.Text = 0
Else
ActivePresentation.Slides(x).Shapes("Red").TextFrame.TextRange.Text = ActivePresentation.Slides(x).Shapes("Red").TextFrame.TextRange.Text - 10
End If
End If
On Error Resume Next
Next
End Sub
Sub GreLose()
FirstChall = 8
redchance = False
gre = ActivePresentation.SlideShowWindow.View.Slide.Shapes("Gre").TextFrame.TextRange.Text
For x = FirstChall To ActivePresentation.Slides.count
ActivePresentation.Slides(x).Shapes("Gre").TextFrame.TextRange.Text = gre
If ActivePresentation.Slides(x).Shapes("grelives").TextFrame.TextRange.Text > 0 Then
With ActivePresentation.Slides(x).Shapes("grelives").TextFrame.TextRange
If .Text > 0 Then
.Text = .Text - 1
Else
.Text = 0
End If
End With
With ActivePresentation.Slides(x)
If .Shapes("grelives").TextFrame.TextRange.Text = 3 Then
.Shapes("gre3li").Visible = True
.Shapes("gre2li").Visible = False
.Shapes("gre1li").Visible = False
.Shapes("greassist").Visible = False
ElseIf .Shapes("grelives").TextFrame.TextRange.Text = 2 Then
.Shapes("gre3li").Visible = False
.Shapes("gre2li").Visible = True
.Shapes("gre1li").Visible = False
.Shapes("greassist").Visible = False
ElseIf .Shapes("grelives").TextFrame.TextRange.Text = 1 Then
.Shapes("gre3li").Visible = False
.Shapes("gre2li").Visible = False
.Shapes("gre1li").Visible = True
.Shapes("greassist").Visible = False
ElseIf .Shapes("grelives").TextFrame.TextRange.Text = 0 Then
.Shapes("gre3li").Visible = False
.Shapes("gre2li").Visible = False
.Shapes("gre1li").Visible = False
.Shapes("greassist").Visible = True
End If
End With
End If
On Error Resume Next
Next
Clockpause
End Sub
Sub GreLifeLost()
FirstChall = 8
For x = FirstChall To ActivePresentation.Slides.count
If ActivePresentation.Slides(x).Shapes("grelives").TextFrame.TextRange.Text = 0 Then
ActivePresentation.Slides(x).Shapes("grelives").TextFrame.TextRange.Text = 3
ActivePresentation.Slides(x).Shapes("gre3li").Visible = True
ActivePresentation.Slides(x).Shapes("gre2li").Visible = False
ActivePresentation.Slides(x).Shapes("gre1li").Visible = False
ActivePresentation.Slides(x).Shapes("greassist").Visible = False
If ActivePresentation.Slides(x).Shapes("Gre").TextFrame.TextRange.Text < 10 Then
ActivePresentation.Slides(x).Shapes("Gre").TextFrame.TextRange.Text = 0
Else
ActivePresentation.Slides(x).Shapes("Gre").TextFrame.TextRange.Text = ActivePresentation.Slides(x).Shapes("Gre").TextFrame.TextRange.Text - 10
End If
End If
On Error Resume Next
Next
End Sub
Sub ActivateVAR()
If actvar = False Then
actvar = True
ActivePresentation.SlideShowWindow.View.Slide.Shapes("VARbg").Visible = True
ActivePresentation.SlideShowWindow.View.Slide.Shapes("VARalert").Visible = True
ActivePresentation.SlideShowWindow.View.Slide.Shapes("VARrev").Visible = True
Else
actvar = False
ActivePresentation.SlideShowWindow.View.Slide.Shapes("VARbg").Visible = False
ActivePresentation.SlideShowWindow.View.Slide.Shapes("VARalert").Visible = False
ActivePresentation.SlideShowWindow.View.Slide.Shapes("VARrev").Visible = False
End If
End Sub
