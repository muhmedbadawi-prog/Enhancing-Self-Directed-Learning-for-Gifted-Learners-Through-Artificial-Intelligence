VERSION 5.00
Begin VB.Form frmMain 
   Caption         =   "BADAWI I-AGENT - AESDL Framework"
   ClientHeight    =   4485
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   7185
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdStart 
      Caption         =   "Start Session"
      Height          =   495
      Left            =   2640
      TabIndex        =   5
      Top             =   3480
      Width           =   1935
   End
   Begin VB.ComboBox cboLanguage 
      Height          =   315
      Left            =   2640
      Style           =   2  'Dropdown List
      TabIndex        =   3
      Top             =   2280
      Width           =   2295
   End
   Begin VB.TextBox txtLearnerID 
      Height          =   375
      Left            =   2640
      TabIndex        =   1
      Top             =   1440
      Width           =   2295
   End
   Begin VB.Label lblStatus 
      Alignment       =   2  'Center
      Caption         =   ""
      Height          =   375
      Left            =   600
      TabIndex        =   6
      Top             =   4020
      Width           =   6015
   End
   Begin VB.Label Label2 
      Caption         =   "Instruction Language:"
      Height          =   255
      Left            =   600
      TabIndex        =   2
      Top             =   2320
      Width           =   1935
   End
   Begin VB.Label Label1 
      Caption         =   "Learner ID:"
      Height          =   255
      Left            =   600
      TabIndex        =   0
      Top             =   1480
      Width           =   1935
   End
   Begin VB.Label lblTitle 
      Alignment       =   2  'Center
      Caption         =   "AI-Enhanced Self-Directed Learning (AESDL)"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   360
      TabIndex        =   4
      Top             =   480
      Width           =   6495
   End
End
Attribute VB_Name = "frmMain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' ===========================================================================
' Form Name : frmMain
' Purpose   : Main system interface (Fig. 2) - adaptive configuration of
'             learner ID and instruction language, then session start.
'             This is the "interface" package entry point in the UML
'             Package Diagram (Fig. 7).
' ===========================================================================
Option Explicit

Private Sub Form_Load()
    cboLanguage.AddItem "Arabic"
    cboLanguage.AddItem "English"
    cboLanguage.ListIndex = 0
    lblStatus.Caption = ""
End Sub

Private Sub cmdStart_Click()
    If Trim(txtLearnerID.Text) = "" Then
        MsgBox "Please enter a Learner ID.", vbExclamation
        Exit Sub
    End If

    lblStatus.Caption = "Initialising session..."
    modMultiAgentDispatcher.InitialiseSession Trim(txtLearnerID.Text)

    NavigateToNextAgent
End Sub

' ---------------------------------------------------------------------------
' NavigateToNextAgent - runs one orchestration tick and opens the form for
' whichever agent the Gemini Controller + Expert System dispatched.
' ---------------------------------------------------------------------------
Public Sub NavigateToNextAgent()
    Dim decision As modGeminiController.DispatchDecision
    decision = modMultiAgentDispatcher.RunSessionTick()

    Me.Hide

    Select Case decision.Agent
        Case "TEACHING"
            frmTeachingAgent.ShowDirective decision
            frmTeachingAgent.Show
        Case "TESTING"
            frmTestingAgent.ShowDirective decision
            frmTestingAgent.Show
        Case "GAMES"
            frmGamesAgent.ShowDirective decision
            frmGamesAgent.Show
        Case "SEMINARS"
            frmSeminars.ShowDirective decision
            frmSeminars.Show
        Case Else
            frmGuidance.ShowDirective decision
            frmGuidance.Show
    End Select
End Sub

Private Sub Form_Unload(Cancel As Integer)
    On Error Resume Next
    modMultiAgentDispatcher.EndSession
End Sub
