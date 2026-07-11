VERSION 5.00
Object = "{1147E550-A208-11DE-ABF2-002421116FB2}#1.1#0"; "DaControl.dll"
Begin VB.Form Form4 
   BackColor       =   &H00FFFFFF&
   ClientHeight    =   7950
   ClientLeft      =   225
   ClientTop       =   570
   ClientWidth     =   10560
   Icon            =   "Form4.frx":0000
   LinkTopic       =   "Form4"
   Picture         =   "Form4.frx":000C
   ScaleHeight     =   7950
   ScaleWidth      =   10560
   StartUpPosition =   3  'Windows Default
   WindowState     =   2  'Maximized
   Begin VB.Image Image5 
      Height          =   990
      Left            =   7920
      Picture         =   "Form4.frx":7799
      Top             =   7440
      Width           =   4395
   End
   Begin VB.Image Image4 
      Height          =   2100
      Left            =   0
      Picture         =   "Form4.frx":8C5B
      Stretch         =   -1  'True
      Top             =   0
      Width           =   2280
   End
   Begin VB.Image Image1 
      Height          =   1200
      Left            =   6120
      Picture         =   "Form4.frx":1FEA9
      Stretch         =   -1  'True
      Top             =   360
      Width           =   1080
   End
   Begin VB.Image Image2 
      DragMode        =   1  'Automatic
      Height          =   1440
      Left            =   9120
      Picture         =   "Form4.frx":22F9D
      Stretch         =   -1  'True
      Top             =   0
      Width           =   1320
   End
   Begin VB.Image Image3 
      DragMode        =   1  'Automatic
      Height          =   1080
      Left            =   1200
      Picture         =   "Form4.frx":26953
      Stretch         =   -1  'True
      Top             =   3960
      Width           =   1200
   End
   Begin VB.Shape Shape1 
      Height          =   1815
      Left            =   5160
      Top             =   0
      Width           =   2775
   End
   Begin VB.Shape Shape2 
      Height          =   1815
      Left            =   5160
      Top             =   2040
      Width           =   2775
   End
   Begin VB.Shape Shape3 
      Height          =   1815
      Left            =   5160
      Top             =   4320
      Width           =   2775
   End
   Begin DoubleAgentCtl.DaControl agent1 
      Left            =   0
      Top             =   360
      _Version        =   257
      _ExtentX        =   1720
      _ExtentY        =   1931
      RaiseRequestErrors=   -1  'True
      AutoConnect     =   32
      AutoSize        =   0   'False
      BackColor       =   -2147483643
      BorderColor     =   -2147483640
      BorderStyle     =   0
      BorderVisible   =   -1  'True
      BorderWidth     =   1
      MousePointer    =   0
   End
End
Attribute VB_Name = "Form4"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Form_DragDrop(Source As Control, x As Single, y As Single)
Source.Move x, y

If (Image2.Top > 2520 And Image2.Top < 3060) Then

Set merlain = agent1.Characters("merlain")
merlain.Play "Pleased"
merlain.MoveTo 300, 180
merlain.Play "GestureLeft"
merlain.MoveTo 300, 280
merlain.Speak "put third number in this box"
merlain.Play "GestureLeft"
Form5.Show
Me.Hide

End If
End Sub



Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
Select Case KeyCode
Case vbKeyRight
Call toright

Case vbKeyLeft
Call toleft

Case vbKeyUp
Call toup

Case vbKeyDown
Call todown
End Select
End Sub
 Private Sub toright()
 Image1.Left = Image1.Left + 100
 
 End Sub
 
 Private Sub toleft()
  Image1.Left = Image1.Left - 100
 
 End Sub
  Private Sub toup()
  Image1.Top = Image1.Top - 100
 
 End Sub
  Private Sub todown()
  Image1.Top = Image1.Top + 100
 
 End Sub

Private Sub Form_Load()
agent1.Characters.Load "merlain"
Set merlain = agent1.Characters("merlain")
merlain.Show

End Sub
