VERSION 5.00
Object = "{1147E550-A208-11DE-ABF2-002421116FB2}#1.1#0"; "DaControl.dll"
Object = "{6BF52A50-394A-11D3-B153-00C04F79FAA6}#1.0#0"; "wmp.dll"
Begin VB.Form Form2 
   BackColor       =   &H00FFFFFF&
   Caption         =   "Form2"
   ClientHeight    =   7965
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   15615
   LinkTopic       =   "Form2"
   ScaleHeight     =   7965
   ScaleWidth      =   15615
   WindowState     =   2  'Maximized
   Begin VB.CommandButton Command5 
      Caption         =   "Command5"
      Height          =   375
      Left            =   12840
      TabIndex        =   10
      Top             =   480
      Width           =   615
   End
   Begin VB.CommandButton Command4 
      Caption         =   "Command4"
      Height          =   615
      Left            =   3840
      TabIndex        =   7
      Top             =   6840
      Width           =   2055
   End
   Begin VB.Frame Frame2 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BorderStyle     =   0  'None
      ClipControls    =   0   'False
      ForeColor       =   &H80000008&
      Height          =   4695
      Left            =   2400
      TabIndex        =   5
      Top             =   600
      Visible         =   0   'False
      Width           =   4335
      Begin WMPLibCtl.WindowsMediaPlayer an2 
         Height          =   4995
         Left            =   -120
         TabIndex        =   6
         Top             =   -360
         Visible         =   0   'False
         Width           =   4320
         URL             =   "D:\center\agent\system\3.mov"
         rate            =   1
         balance         =   0
         currentPosition =   0
         defaultFrame    =   ""
         playCount       =   1
         autoStart       =   -1  'True
         currentMarker   =   0
         invokeURLs      =   -1  'True
         baseURL         =   ""
         volume          =   50
         mute            =   0   'False
         uiMode          =   "full"
         stretchToFit    =   -1  'True
         windowlessVideo =   0   'False
         enabled         =   -1  'True
         enableContextMenu=   -1  'True
         fullScreen      =   0   'False
         SAMIStyle       =   ""
         SAMILang        =   ""
         SAMIFilename    =   ""
         captioningID    =   ""
         enableErrorDialogs=   0   'False
         _cx             =   7620
         _cy             =   8811
      End
   End
   Begin VB.Frame Frame1 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H80000008&
      Height          =   4935
      Left            =   9120
      TabIndex        =   4
      Top             =   1320
      Visible         =   0   'False
      Width           =   4335
      Begin WMPLibCtl.WindowsMediaPlayer an3 
         Height          =   5055
         Left            =   0
         TabIndex        =   9
         Top             =   0
         Visible         =   0   'False
         Width           =   4335
         URL             =   "D:\center\agent\system\1.mov"
         rate            =   1
         balance         =   0
         currentPosition =   0
         defaultFrame    =   ""
         playCount       =   1
         autoStart       =   -1  'True
         currentMarker   =   0
         invokeURLs      =   -1  'True
         baseURL         =   ""
         volume          =   50
         mute            =   0   'False
         uiMode          =   "full"
         stretchToFit    =   0   'False
         windowlessVideo =   0   'False
         enabled         =   -1  'True
         enableContextMenu=   -1  'True
         fullScreen      =   0   'False
         SAMIStyle       =   ""
         SAMILang        =   ""
         SAMIFilename    =   ""
         captioningID    =   ""
         enableErrorDialogs=   0   'False
         _cx             =   7646
         _cy             =   8916
      End
   End
   Begin VB.CommandButton Command3 
      Caption         =   "Command3"
      Height          =   975
      Left            =   720
      TabIndex        =   3
      Top             =   5760
      Width           =   2295
   End
   Begin VB.CommandButton Command2 
      Caption         =   "Command2"
      Height          =   735
      Left            =   8520
      TabIndex        =   2
      Top             =   240
      Width           =   2175
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Command1"
      Height          =   855
      Left            =   120
      TabIndex        =   1
      Top             =   1800
      Width           =   2175
   End
   Begin VB.Label Label1 
      BackColor       =   &H00FFFFFF&
      Height          =   2175
      Left            =   7560
      TabIndex        =   8
      Top             =   2160
      Width           =   1215
   End
   Begin WMPLibCtl.WindowsMediaPlayer an1 
      Height          =   15
      Left            =   6480
      TabIndex        =   0
      Top             =   0
      Visible         =   0   'False
      Width           =   15
      URL             =   "D:\center\agent\system\1.mov"
      rate            =   1
      balance         =   0
      currentPosition =   0
      defaultFrame    =   ""
      playCount       =   1
      autoStart       =   -1  'True
      currentMarker   =   0
      invokeURLs      =   -1  'True
      baseURL         =   ""
      volume          =   50
      mute            =   0   'False
      uiMode          =   "invisible"
      stretchToFit    =   0   'False
      windowlessVideo =   0   'False
      enabled         =   -1  'True
      enableContextMenu=   -1  'True
      fullScreen      =   0   'False
      SAMIStyle       =   ""
      SAMILang        =   ""
      SAMIFilename    =   ""
      captioningID    =   ""
      enableErrorDialogs=   0   'False
      _cx             =   26
      _cy             =   26
   End
   Begin DoubleAgentCtl.DaControl agent1 
      Left            =   360
      Top             =   360
      _Version        =   257
      _ExtentX        =   661
      _ExtentY        =   1296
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
Attribute VB_Name = "Form2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Command1_Click()
an1.Controls.Play

End Sub

Private Sub Command2_Click()
an3.Controls.pause

End Sub

Private Sub Command3_Click()
Frame1.Visible = True
Frame2.Visible = False




End Sub

Private Sub Command4_Click()
Frame2.Visible = True
Frame1.Visible = False
End Sub

Private Sub Command5_Click()
an3.Controls.Play
an3.Controls.pause

End Sub

