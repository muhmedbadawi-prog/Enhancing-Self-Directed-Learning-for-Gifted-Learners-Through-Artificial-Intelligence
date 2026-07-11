VERSION 5.00
Begin VB.Form frmTeachingAgent 
   Caption         =   "AESDL - Teaching Agent (Expert System)"
   ClientHeight    =   5580
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   8355
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdMarkUnderstood 
      Caption         =   "I Understand - Continue"
      Height          =   375
      Left            =   5760
      TabIndex        =   2
      Top             =   4920
      Width           =   2415
   End
   Begin VB.TextBox txtContent 
      Height          =   4095
      Left            =   240
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   1
      Top             =   600
      Width           =   7935
   End
   Begin VB.Label lblAgentDirective 
      Caption         =   "Teaching Agent"
      Height          =   255
      Left            =   240
      TabIndex        =   0
      Top             =   240
      Width           =   7935
   End
End
Attribute VB_Name = "frmTeachingAgent"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' ===========================================================================
' Form Name : frmTeachingAgent
' Purpose   : Expert System integration (Fig. 6): the Teaching Agent
'             delivers rule-based, annotated instructional content derived
'             from the Expert System's forward-chaining pathway.
' ===========================================================================
Option Explicit

Private m_Decision As modGeminiController.DispatchDecision

Public Sub ShowDirective(ByRef decision As modGeminiController.DispatchDecision)
    m_Decision = decision
    lblAgentDirective.Caption = "Teaching | Topic: " & decision.Topic
    txtContent.Text = decision.NarrativePrompt
    modASR.Speak decision.NarrativePrompt
End Sub

Private Sub cmdMarkUnderstood_Click()
    modMultiAgentDispatcher.SubmitPerformance 55  ' comprehension checkpoint score
    Me.Hide
    frmMain.NavigateToNextAgent
End Sub
