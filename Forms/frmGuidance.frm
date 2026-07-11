VERSION 5.00
Begin VB.Form frmGuidance 
   Caption         =   "AESDL - Guidance Agent (Cognitive Computing)"
   ClientHeight    =   5580
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   8355
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdContinue 
      Caption         =   "Continue"
      Height          =   375
      Left            =   6600
      TabIndex        =   4
      Top             =   5040
      Width           =   1575
   End
   Begin VB.CommandButton cmdSend 
      Caption         =   "Send"
      Height          =   375
      Left            =   6600
      TabIndex        =   3
      Top             =   4560
      Width           =   1575
   End
   Begin VB.TextBox txtQuery 
      Height          =   375
      Left            =   240
      TabIndex        =   2
      Top             =   4560
      Width           =   6135
   End
   Begin VB.ListBox lstChat 
      Height          =   3765
      Left            =   240
      TabIndex        =   1
      Top             =   600
      Width           =   7935
   End
   Begin VB.Label lblAgentDirective 
      Caption         =   "Guidance Agent"
      Height          =   255
      Left            =   240
      TabIndex        =   0
      Top             =   240
      Width           =   7935
   End
End
Attribute VB_Name = "frmGuidance"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' ===========================================================================
' Form Name : frmGuidance
' Purpose   : Cognitive Computing / Guidance stage (Fig. 3): natural
'             language interaction with the pedagogical agent, real-time
'             corrective NLP feedback, and SAPI/ASR bidirectional speech.
'             Implements the ILM "Guidance" component (Section 5.2.A).
' ===========================================================================
Option Explicit

Private m_Decision As modGeminiController.DispatchDecision

Public Sub ShowDirective(ByRef decision As modGeminiController.DispatchDecision)
    m_Decision = decision
    lblAgentDirective.Caption = "Guidance | Topic: " & decision.Topic
    lstChat.Clear
    lstChat.AddItem "Agent: " & decision.NarrativePrompt
    modASR.Speak decision.NarrativePrompt
End Sub

Private Sub cmdSend_Click()
    Dim reply As String

    If Trim(txtQuery.Text) = "" Then Exit Sub

    lstChat.AddItem "You: " & txtQuery.Text

    If modGeminiController.SendToGemini(txtQuery.Text, reply) Then
        lstChat.AddItem "Agent: " & reply
        modASR.Speak reply
    Else
        lstChat.AddItem "Agent: (offline) I've noted your question - let's continue with " & m_Decision.Topic & "."
    End If

    txtQuery.Text = ""
End Sub

Private Sub cmdContinue_Click()
    modMultiAgentDispatcher.SubmitPerformance 60  ' baseline engagement score for guidance stage
    Me.Hide
    frmMain.NavigateToNextAgent
End Sub
