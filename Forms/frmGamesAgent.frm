VERSION 5.00
Begin VB.Form frmGamesAgent 
   Caption         =   "AESDL - Games Agent (Gamified Reinforcement)"
   ClientHeight    =   4695
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   7185
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdFail 
      Caption         =   "Try Again"
      Height          =   375
      Left            =   3720
      TabIndex        =   3
      Top             =   3720
      Width           =   1575
   End
   Begin VB.CommandButton cmdWin 
      Caption         =   "Solved It!"
      Height          =   375
      Left            =   1800
      TabIndex        =   2
      Top             =   3720
      Width           =   1575
   End
   Begin VB.Label lblDifficulty 
      Caption         =   "Difficulty: Medium"
      Height          =   255
      Left            =   360
      TabIndex        =   1
      Top             =   1560
      Width           =   3495
   End
   Begin VB.Label lblAgentDirective 
      Caption         =   "Games Agent"
      Height          =   615
      Left            =   240
      TabIndex        =   0
      Top             =   240
      Width           =   7935
   End
End
Attribute VB_Name = "frmGamesAgent"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' ===========================================================================
' Form Name : frmGamesAgent
' Purpose   : Gamified learning environment (Fig. 5): adaptive challenge,
'             real-time performance monitoring, and motivational feedback,
'             consistent with flow theory (Section 5.3.2).
' ===========================================================================
Option Explicit

Private m_Decision As modGeminiController.DispatchDecision

Public Sub ShowDirective(ByRef decision As modGeminiController.DispatchDecision)
    m_Decision = decision
    lblAgentDirective.Caption = "Games | Topic: " & decision.Topic & vbCrLf & decision.NarrativePrompt
    lblDifficulty.Caption = "Difficulty: " & modMultiAgentDispatcher.AdaptDifficulty( _
        modExpertSystem.ComputeMastery(modMultiAgentDispatcher.Session), _
        modExpertSystem.MasteryThreshold())
    modASR.Speak decision.NarrativePrompt
End Sub

Private Sub cmdWin_Click()
    modMultiAgentDispatcher.SubmitPerformance 85
    Me.Hide
    frmMain.NavigateToNextAgent
End Sub

Private Sub cmdFail_Click()
    MsgBox "That's alright - every attempt builds understanding. Let's adjust the challenge.", vbInformation
    modMultiAgentDispatcher.SubmitPerformance 35
    Me.Hide
    frmMain.NavigateToNextAgent
End Sub
