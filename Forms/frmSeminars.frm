VERSION 5.00
Begin VB.Form frmSeminars 
   Caption         =   "AESDL - Seminars / In-Depth Study Agent"
   ClientHeight    =   5580
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   8355
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdSubmitInvestigation 
      Caption         =   "Submit Investigation"
      Height          =   375
      Left            =   5760
      TabIndex        =   3
      Top             =   4920
      Width           =   2415
   End
   Begin VB.TextBox txtInvestigation 
      Height          =   3495
      Left            =   240
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   2
      Top             =   1200
      Width           =   7935
   End
   Begin VB.Label lblPrompt 
      Caption         =   "Independent investigation prompt appears here."
      Height          =   495
      Left            =   240
      TabIndex        =   1
      Top             =   600
      Width           =   7935
   End
   Begin VB.Label lblAgentDirective 
      Caption         =   "Seminars / In-Depth Study Agent"
      Height          =   255
      Left            =   240
      TabIndex        =   0
      Top             =   240
      Width           =   7935
   End
End
Attribute VB_Name = "frmSeminars"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' ===========================================================================
' Form Name : frmSeminars
' Purpose   : Enrichment / Seminars-In-Depth-Study stage (Section 5.2.C/D):
'             supports autonomous deep investigation with minimal
'             system-imposed structure and knowledge generation via the
'             Expert System + Gemini working in concert.
' ===========================================================================
Option Explicit

Private m_Decision As modGeminiController.DispatchDecision

Public Sub ShowDirective(ByRef decision As modGeminiController.DispatchDecision)
    m_Decision = decision
    lblAgentDirective.Caption = "Seminars | Topic: " & decision.Topic
    lblPrompt.Caption = decision.NarrativePrompt
    txtInvestigation.Text = ""
    modASR.Speak decision.NarrativePrompt
End Sub

Private Sub cmdSubmitInvestigation_Click()
    Dim feedback As String
    Dim prompt As String

    If Trim(txtInvestigation.Text) = "" Then
        MsgBox "Please record your investigation notes first.", vbExclamation
        Exit Sub
    End If

    prompt = "A gifted learner submitted this independent investigation on '" & _
        m_Decision.Topic & "': " & txtInvestigation.Text & _
        ". Give brief (2-3 sentence) feedback that extends their thinking further."

    If modGeminiController.SendToGemini(prompt, feedback) Then
        MsgBox feedback, vbInformation
    Else
        MsgBox "(offline) Investigation notes saved.", vbInformation
    End If

    modMultiAgentDispatcher.SubmitPerformance 90  ' autonomous work scores highest SDL weighting
    Me.Hide
    frmMain.NavigateToNextAgent
End Sub
