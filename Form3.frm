VERSION 5.00
Object = "{1147E550-A208-11DE-ABF2-002421116FB2}#1.1#0"; "DaControl.dll"
Begin VB.Form Form3 
   BackColor       =   &H00FFFFFF&
   ClientHeight    =   8145
   ClientLeft      =   225
   ClientTop       =   570
   ClientWidth     =   14055
   Icon            =   "Form3.frx":0000
   LinkTopic       =   "Form3"
   Picture         =   "Form3.frx":137B6
   ScaleHeight     =   8145
   ScaleWidth      =   14055
   StartUpPosition =   3  'Windows Default
   WindowState     =   2  'Maximized
   Begin VB.Image Image5 
      Height          =   990
      Left            =   7080
      Picture         =   "Form3.frx":1018CF
      Top             =   7200
      Width           =   4395
   End
   Begin VB.Image Image4 
      Height          =   1740
      Left            =   120
      Picture         =   "Form3.frx":102D91
      Stretch         =   -1  'True
      Top             =   0
      Width           =   2160
   End
   Begin DoubleAgentCtl.DaControl agent1 
      Left            =   480
      Top             =   2160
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
   Begin VB.Shape Shape3 
      Height          =   1815
      Left            =   5160
      Top             =   4320
      Width           =   2775
   End
   Begin VB.Shape Shape2 
      Height          =   1815
      Left            =   5160
      Top             =   2040
      Width           =   2775
   End
   Begin VB.Shape Shape1 
      Height          =   1815
      Left            =   5160
      Top             =   0
      Width           =   2775
   End
   Begin VB.Image Image3 
      DragMode        =   1  'Automatic
      Height          =   1080
      Left            =   600
      Picture         =   "Form3.frx":119FDF
      Stretch         =   -1  'True
      Top             =   4320
      Width           =   1200
   End
   Begin VB.Image Image2 
      DragMode        =   1  'Automatic
      Height          =   1320
      Left            =   9120
      Picture         =   "Form3.frx":11DAFA
      Stretch         =   -1  'True
      Top             =   4200
      Width           =   1080
   End
   Begin VB.Image Image1 
      DragMode        =   1  'Automatic
      Height          =   960
      Left            =   12240
      Picture         =   "Form3.frx":1214B0
      Stretch         =   -1  'True
      Top             =   7320
      Width           =   1320
   End
End
Attribute VB_Name = "Form3"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Form_DragDrop(Source As Control, x As Single, y As Single)
Source.Move x, y

If (Image1.Top > 600 And Image1.Top < 1080) Then

Set merlain = agent1.Characters("merlain")
merlain.Play "Pleased"
merlain.MoveTo 300, 180
merlain.Play "GestureLeft"
merlain.Speak "put second number in this box"
Form4.Show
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
merlain.MoveTo 300, 0
merlain.Speak "put firt number in this box"

End Sub

Private Sub Timer1_Timer()
Label1.Caption = Date
End Sub
