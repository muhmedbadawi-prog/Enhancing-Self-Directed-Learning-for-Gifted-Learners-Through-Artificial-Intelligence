Attribute VB_Name = "modMultiAgentDispatcher"
' ===========================================================================
' Module Name : modMultiAgentDispatcher
' Purpose     : Implements Algorithm 1 (Section 5.5) as an event-driven VB6
'               state machine. VB6 forms are event-driven rather than
'               single-threaded loops, so RunAdaptiveSession's WHILE loop is
'               expressed here as one "tick" per learner action (an answer
'               submitted, a game round completed, a seminar note saved).
'               Each form calls RunSessionTick after the learner acts;
'               the dispatcher decides which agent/form to show next.
' Part of     : BADAWI I-AGENT / AESDL Framework - Agent Dispatch Layer
' ===========================================================================
Option Explicit

Public Session As modStudentModel.StudentProfile
Public LastDispatch As modGeminiController.DispatchDecision

' ---------------------------------------------------------------------------
' InitialiseSession - PROCEDURE InitialiseSession(learnerID) from Algorithm 1
' ---------------------------------------------------------------------------
Public Sub InitialiseSession(ByVal learnerID As String)
    modXMLConfig.LoadConfig
    modASR.ASR_Init
    Session = modStudentModel.LoadProfile(learnerID)
    modGeminiController.LogSystemActivity learnerID, "SESSION_START"
End Sub

' ---------------------------------------------------------------------------
' RunSessionTick - one iteration of the adaptive lesson-assessment-feedback
' cycle. Returns the DispatchDecision so the caller (typically frmMain) can
' navigate to the correct agent form.
' ---------------------------------------------------------------------------
Public Function RunSessionTick() As modGeminiController.DispatchDecision
    LastDispatch = modGeminiController.OrchestrateSession(Session)
    modGeminiController.LogSystemActivity Session.LearnerID, "DISPATCH_" & LastDispatch.Agent
    RunSessionTick = LastDispatch
End Function

' ---------------------------------------------------------------------------
' SubmitPerformance - called by an agent form (Testing/Games/Seminars) after
' the learner completes an episode. Implements the mastery-gating and
' adaptive-reinforcement branch of Algorithm 1 (mastery >= threshold =>
' advance stage + Gemini progress summary; else => Games Agent
' reinforcement with difficulty adapted to the mastery gap).
' ---------------------------------------------------------------------------
Public Function SubmitPerformance(ByVal performanceScore As Double) As String
    Dim mastery As Double
    Dim threshold As Double
    Dim resultMsg As String

    modStudentModel.UpdateFromPerformance Session, performanceScore
    mastery = modExpertSystem.ComputeMastery(Session)
    threshold = modExpertSystem.MasteryThreshold()

    If mastery >= threshold Then
        modStudentModel.AdvanceStage Session
        resultMsg = modGeminiController.GenerateProgressSummary(Session)
        modGeminiController.LogSystemActivity Session.LearnerID, "STAGE_ADVANCE"
    Else
        resultMsg = "Not quite mastery yet - let's reinforce with a game at difficulty " & _
                    AdaptDifficulty(mastery, threshold) & "."
        modGeminiController.LogSystemActivity Session.LearnerID, "REINFORCEMENT"
    End If

    modStudentModel.SaveProfile Session
    SubmitPerformance = resultMsg
End Function

' ---------------------------------------------------------------------------
' AdaptDifficulty - Games Agent difficulty calibration (Section 5.3.2,
' "adjusts game difficulty to maintain productive challenge consistent with
' flow theory").
' ---------------------------------------------------------------------------
Public Function AdaptDifficulty(ByVal mastery As Double, ByVal threshold As Double) As String
    Dim gap As Double
    gap = threshold - mastery

    If gap > 15 Then
        AdaptDifficulty = "Easy"
    ElseIf gap > 5 Then
        AdaptDifficulty = "Medium"
    Else
        AdaptDifficulty = "Hard"
    End If
End Function

' ---------------------------------------------------------------------------
' EndSession - final housekeeping, called on frmMain.Form_Unload
' ---------------------------------------------------------------------------
Public Sub EndSession()
    modStudentModel.SaveProfile Session
    modGeminiController.LogSystemActivity Session.LearnerID, "SESSION_END"
End Sub
