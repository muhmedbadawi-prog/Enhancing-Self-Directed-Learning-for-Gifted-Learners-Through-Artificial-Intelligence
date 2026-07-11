VERSION 5.00
Begin VB.Form frmTestingAgent 
   Caption         =   "AESDL - Testing Agent (Mastery Gate)"
   ClientHeight    =   4695
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   7185
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdSubmit 
      Caption         =   "Submit Answer"
      Height          =   375
      Left            =   4920
      TabIndex        =   3
      Top             =   3720
      Width           =   1935
   End
   Begin VB.TextBox txtAnswer 
      Height          =   375
      Left            =   360
      TabIndex        =   2
      Top             =   3720
      Width           =   4335
   End
   Begin VB.Label lblQuestion 
      Caption         =   "Question text appears here."
      Height          =   1935
      Left            =   360
      TabIndex        =   1
      Top             =   1200
      Width           =   6495
   End
   Begin VB.Label lblAgentDirective 
      Caption         =   "Testing Agent"
      Height          =   255
      Left            =   240
      TabIndex        =   0
      Top             =   240
      Width           =   7935
   End
End
Attribute VB_Name = "frmTestingAgent"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' ===========================================================================
' Form Name : frmTestingAgent
' Purpose   : Formative Assessment / mastery-gating gate (Fig. 4): requires
'             a correct response before lesson progression, implementing
'             the Self-Development ILM component (Section 5.2.B).
' ===========================================================================
Option Explicit

Private m_Decision As modGeminiController.DispatchDecision

Public Sub ShowDirective(ByRef decision As modGeminiController.DispatchDecision)
    m_Decision = decision
    lblAgentDirective.Caption = "Testing | Topic: " & decision.Topic
    lblQuestion.Caption = decision.NarrativePrompt
    txtAnswer.Text = ""
    modASR.Speak decision.NarrativePrompt
End Sub

Private Sub cmdSubmit_Click()
    Dim feedback As String
    Dim score As Double

    If Trim(txtAnswer.Text) = "" Then
        MsgBox "Please enter an answer before submitting.", vbExclamation
        Exit Sub
    End If

    ' In a full deployment the answer would be checked against the Expert
    ' System's rule base; here we ask Gemini to grade it (elaborative
    ' feedback, Section 4.4) and derive a 0-100 score from its verdict.
    Dim gradingPrompt As String
    gradingPrompt = "Grade this learner answer on the topic '" & m_Decision.Topic & _
        "' from 0 to 100 and give one sentence of elaborative feedback. " & _
        "Learner answer: " & txtAnswer.Text & ". " & _
        "Respond in the form: SCORE:<number> FEEDBACK:<text>"

    If modGeminiController.SendToGemini(gradingPrompt, feedback) Then
        score = ExtractScore(feedback)
        MsgBox feedback, vbInformation
    Else
        score = 50
        MsgBox "(offline) Answer recorded.", vbInformation
    End If

    Dim resultMsg As String
    resultMsg = modMultiAgentDispatcher.SubmitPerformance(score)
    MsgBox resultMsg, vbInformation

    Me.Hide
    frmMain.NavigateToNextAgent
End Sub

Private Function ExtractScore(ByVal txt As String) As Double
    Dim p As Long
    p = InStr(1, txt, "SCORE:")
    If p = 0 Then
        ExtractScore = 50
    Else
        ExtractScore = Val(Mid(txt, p + 6))
    End If
End Function
