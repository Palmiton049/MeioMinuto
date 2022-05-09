Attribute VB_Name = "DevPanel"
Sub Numb()
Dim sFormat As String
Dim x As Long
Dim FirstChall As Long
FirstChall = 10
sFormat = "00"
For x = FirstChall To ActivePresentation.Slides.Count
With ActivePresentation.Slides(x).Shapes("ChallNum").TextFrame.TextRange
.Text = "Desafio " & Format(ActivePresentation.Slides(x).SlideNumber - 9, sFormat)
End With
On Error Resume Next
Next
End Sub
Sub RedLabel()
Dim x As Long
Dim y As String
Dim FirstChall As Long
FirstChall = 10
y = InputBox("Nome do jogador vermelho", "RED", "Red")
For x = FirstChall To ActivePresentation.Slides.Count
With ActivePresentation.Slides(x).Shapes("rLabel").TextFrame.TextRange
.Text = y
End With
On Error Resume Next
Next
End Sub
Sub GreLabel()
Dim x As Long
Dim y As String
Dim FirstChall As Long
FirstChall = 10
y = InputBox("Nome do jogador verde", "GRE", "Green")
For x = FirstChall To ActivePresentation.Slides.Count
With ActivePresentation.Slides(x).Shapes("gLabel").TextFrame.TextRange
.Text = y
End With
On Error Resume Next
Next
End Sub
Sub BluLabel()
Dim x As Long
Dim y As String
Dim FirstChall As Long
FirstChall = 10
y = InputBox("Nome do jogador azul", "BLU", "Blue")
For x = FirstChall To ActivePresentation.Slides.Count
With ActivePresentation.Slides(x).Shapes("bLabel").TextFrame.TextRange
.Text = y
End With
On Error Resume Next
Next
End Sub
Sub YlwLabel()
Dim x As Long
Dim y As String
Dim FirstChall As Long
FirstChall = 10
y = InputBox("Nome do jogador amarelo", "YLW", "Yellow")
For x = FirstChall To ActivePresentation.Slides.Count
With ActivePresentation.Slides(x).Shapes("yLabel").TextFrame.TextRange
.Text = y
End With
On Error Resume Next
Next
End Sub
Sub MgnLabel()
Dim x As Long
Dim y As String
Dim FirstChall As Long
FirstChall = 10
y = InputBox("Nome do jogador rosa", "MGN", "Magenta")
For x = FirstChall To ActivePresentation.Slides.Count
With ActivePresentation.Slides(x).Shapes("mLabel").TextFrame.TextRange
.Text = y
End With
On Error Resume Next
Next
End Sub
Sub ScoreReset()
Dim x As Long
Dim FirstChall As Long
FirstChall = 10
For x = FirstChall To ActivePresentation.Slides.Count
With ActivePresentation.Slides(x).Shapes("Red").TextFrame.TextRange
.Text = 0
End With
With ActivePresentation.Slides(x).Shapes("Gre").TextFrame.TextRange
.Text = 0
End With
With ActivePresentation.Slides(x).Shapes("Blu").TextFrame.TextRange
.Text = 0
End With
With ActivePresentation.Slides(x).Shapes("Ylw").TextFrame.TextRange
.Text = 0
End With
With ActivePresentation.Slides(x).Shapes("Mgn").TextFrame.TextRange
.Text = 0
End With
On Error Resume Next
Next
End Sub
Sub Bonus()
Dim b1 As String
Dim b2 As String
Dim b3 As String
Dim b4 As String
Dim b5 As String
Dim b6 As String
Dim b7 As String
Dim BSB As Long
BSB = 42
b1 = InputBox("Jogador com mais acertos", , "Jogador1")
b2 = InputBox("Jogador com menos vidas perdidas", , "Jogador2")
b3 = InputBox("Jogador com mais vidas perdidas", , "Jogador3")
b4 = InputBox("Jogador com o acerto mais rápido", , "Jogador4")
b5 = InputBox("Jogador com o acerto mais devagar", , "Jogador5")
b6 = InputBox("Time com o menor número de prêmios bônus", , "Jogador6")
b7 = InputBox("Time com o maior número de prêmios bônus", , "Jogador7")
With ActivePresentation.Slides(BSB).Shapes("bonus1").TextFrame.TextRange
.Text = b1
End With
With ActivePresentation.Slides(BSB).Shapes("bonus2").TextFrame.TextRange
.Text = b2
End With
With ActivePresentation.Slides(BSB).Shapes("bonus3").TextFrame.TextRange
.Text = b3
End With
With ActivePresentation.Slides(BSB).Shapes("bonus4").TextFrame.TextRange
.Text = b4
End With
With ActivePresentation.Slides(BSB).Shapes("bonus5").TextFrame.TextRange
.Text = b5
End With
With ActivePresentation.Slides(BSB).Shapes("bonus6").TextFrame.TextRange
.Text = b6
End With
With ActivePresentation.Slides(BSB).Shapes("bonus7").TextFrame.TextRange
.Text = b7
End With
On Error Resume Next
End Sub
Sub BonusColor()
Dim b1 As String
Dim b2 As String
Dim b3 As String
Dim b4 As String
Dim b5 As String
Dim b6 As String
Dim b7 As String
Dim c1 As String
Dim c2 As String
Dim c3 As String
Dim c4 As String
Dim c5 As String
Dim c6 As String
Dim c7 As String
Dim Red, Gre, Blu, Ylw, Mgn
Dim BSB As Long
BSB = 42
b1 = InputBox("Jogador com mais acertos", , "Jogador1")
c1 = InputBox("Time do jogador", "Escolher entre Red, Gre, Blu, Ylw, Mgn", "Cor")
b2 = InputBox("Jogador com menos vidas perdidas", , "Jogador2")
c2 = InputBox("Time do jogador", "Escolher entre Red, Gre, Blu, Ylw, Mgn", "Cor")
b3 = InputBox("Jogador com mais vidas perdidas", , "Jogador3")
c3 = InputBox("Time do jogador", "Escolher entre Red, Gre, Blu, Ylw, Mgn", "Cor")
b4 = InputBox("Jogador com o acerto mais rápido", , "Jogador4")
c4 = InputBox("Time do jogador", "Escolher entre Red, Gre, Blu, Ylw, Mgn", "Cor")
b5 = InputBox("Jogador com o acerto mais devagar", , "Jogador5")
c5 = InputBox("Time do jogador", "Escolher entre Red, Gre, Blu, Ylw, Mgn", "Cor")
b6 = InputBox("Time com o menor número de prêmios bônus", , "Jogador6")
c6 = InputBox("Time do jogador", "Escolher entre Red, Gre, Blu, Ylw, Mgn", "Cor")
b7 = InputBox("Time com o maior número de prêmios bônus", , "Jogador7")
c7 = InputBox("Time do jogador", "Escolher entre Red, Gre, Blu, Ylw, Mgn", "Cor")
Red = RGB(191, 0, 0)
Gre = RGB(0, 191, 0)
Blu = RGB(0, 0, 191)
Ylw = RGB(191, 191, 0)
Mgn = RGB(191, 0, 191)
With ActivePresentation.Slides(BSB).Shapes("bonus1").TextFrame.TextRange
.Text = b1
If c1 = "Red" Then
.Font.Color.RGB = Red
ElseIf c1 = "Gre" Then
.Font.Color.RGB = Gre
ElseIf c1 = "Blu" Then
.Font.Color.RGB = Blu
ElseIf c1 = "Ylw" Then
.Font.Color.RGB = Ylw
ElseIf c1 = "Mgn" Then
.Font.Color.RGB = Mgn
Else
.Font.Color.RGB = RGB(0, 0, 0)
End If
End With
With ActivePresentation.Slides(BSB).Shapes("bonus2").TextFrame.TextRange
.Text = b2
If c2 = "Red" Then
.Font.Color.RGB = Red
ElseIf c2 = "Gre" Then
.Font.Color.RGB = Gre
ElseIf c2 = "Blu" Then
.Font.Color.RGB = Blu
ElseIf c2 = "Ylw" Then
.Font.Color.RGB = Ylw
ElseIf c2 = "Mgn" Then
.Font.Color.RGB = Mgn
Else
.Font.Color.RGB = RGB(0, 0, 0)
End If
End With
With ActivePresentation.Slides(BSB).Shapes("bonus3").TextFrame.TextRange
.Text = b3
If c3 = "Red" Then
.Font.Color.RGB = Red
ElseIf c3 = "Gre" Then
.Font.Color.RGB = Gre
ElseIf c3 = "Blu" Then
.Font.Color.RGB = Blu
ElseIf c3 = "Ylw" Then
.Font.Color.RGB = Ylw
ElseIf c3 = "Mgn" Then
.Font.Color.RGB = Mgn
Else
.Font.Color.RGB = RGB(0, 0, 0)
End If
End With
With ActivePresentation.Slides(BSB).Shapes("bonus4").TextFrame.TextRange
.Text = b4
If c4 = "Red" Then
.Font.Color.RGB = Red
ElseIf c4 = "Gre" Then
.Font.Color.RGB = Gre
ElseIf c4 = "Blu" Then
.Font.Color.RGB = Blu
ElseIf c4 = "Ylw" Then
.Font.Color.RGB = Ylw
ElseIf c4 = "Mgn" Then
.Font.Color.RGB = Mgn
Else
.Font.Color.RGB = RGB(0, 0, 0)
End If
End With
With ActivePresentation.Slides(BSB).Shapes("bonus5").TextFrame.TextRange
.Text = b5
If c5 = "Red" Then
.Font.Color.RGB = Red
ElseIf c5 = "Gre" Then
.Font.Color.RGB = Gre
ElseIf c5 = "Blu" Then
.Font.Color.RGB = Blu
ElseIf c5 = "Ylw" Then
.Font.Color.RGB = Ylw
ElseIf c5 = "Mgn" Then
.Font.Color.RGB = Mgn
Else
.Font.Color.RGB = RGB(0, 0, 0)
End If
End With
With ActivePresentation.Slides(BSB).Shapes("bonus6").TextFrame.TextRange
.Text = b6
If c6 = "Red" Then
.Font.Color.RGB = Red
ElseIf c6 = "Gre" Then
.Font.Color.RGB = Gre
ElseIf c6 = "Blu" Then
.Font.Color.RGB = Blu
ElseIf c6 = "Ylw" Then
.Font.Color.RGB = Ylw
ElseIf c6 = "Mgn" Then
.Font.Color.RGB = Mgn
Else
.Font.Color.RGB = RGB(0, 0, 0)
End If
End With
With ActivePresentation.Slides(BSB).Shapes("bonus7").TextFrame.TextRange
.Text = b7
If c7 = "Red" Then
.Font.Color.RGB = Red
ElseIf c7 = "Gre" Then
.Font.Color.RGB = Gre
ElseIf c7 = "Blu" Then
.Font.Color.RGB = Blu
ElseIf c7 = "Ylw" Then
.Font.Color.RGB = Ylw
ElseIf c7 = "Mgn" Then
.Font.Color.RGB = Mgn
Else
.Font.Color.RGB = RGB(0, 0, 0)
End If
End With
On Error Resume Next
End Sub
