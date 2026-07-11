Attribute VB_Name = "modStudentModel"
' ===========================================================================
' Module Name : modStudentModel
' Purpose     : Implements the "Student Model" package from the UML Package
'               Diagram (Fig. 7): the learner's profile, current ILM stage,
'               SDL readiness score, knowledge-state vector and performance
'               history. Profiles persist as JSON under Data\Profiles\.
' Part of     : BADAWI I-AGENT / AESDL Framework - Student Model Layer
' ===========================================================================
Option Explicit

' --- ILM Stages (Treffinger's Independent Learner Model) -------------------
Public Enum ILMStage
    ILM_GUIDANCE = 0
    ILM_SELF_DEV = 1
    ILM_ENRICHMENT = 2
    ILM_SEMINARS = 3
End Enum

' --- Learner Profile --------------------------------------------------------
Public Type StudentProfile
    LearnerID As String
    LearnerName As String
    CurrentStage As ILMStage
    SDLScore As Double         ' Self-Directed Learning readiness (0-50 scale, per paper)
    ProblemSolvingScore As Double
    AchievementScore As Double
    KnowledgeVectorJSON As String  ' opaque JSON blob: per-topic mastery
    AffectState As String          ' e.g. "engaged", "frustrated", "neutral"
    SessionCount As Integer
End Type

Private Const PROFILE_DIR As String = "\Data\Profiles\"

' ---------------------------------------------------------------------------
' LoadProfile - loads an existing profile by LearnerID, or creates a fresh
' default profile (Stage = GUIDANCE) if none exists yet.
' ---------------------------------------------------------------------------
Public Function LoadProfile(ByVal learnerID As String) As StudentProfile
    Dim p As StudentProfile
    Dim filePath As String
    Dim json As String

    filePath = App.Path & PROFILE_DIR & learnerID & ".json"

    If Dir(filePath) = "" Then
        p.LearnerID = learnerID
        p.LearnerName = learnerID
        p.CurrentStage = ILM_GUIDANCE
        p.SDLScore = 0
        p.ProblemSolvingScore = 0
        p.AchievementScore = 0
        p.KnowledgeVectorJSON = "{}"
        p.AffectState = "neutral"
        p.SessionCount = 0
        LoadProfile = p
        SaveProfile p
        Exit Function
    End If

    json = modJSON.JSON_LoadFromFile(filePath)

    p.LearnerID = learnerID
    p.LearnerName = modJSON.JSON_GetString(json, "learnerName")
    p.CurrentStage = CLng(modJSON.JSON_GetNumber(json, "currentStage"))
    p.SDLScore = modJSON.JSON_GetNumber(json, "sdlScore")
    p.ProblemSolvingScore = modJSON.JSON_GetNumber(json, "problemSolvingScore")
    p.AchievementScore = modJSON.JSON_GetNumber(json, "achievementScore")
    p.KnowledgeVectorJSON = modJSON.JSON_GetString(json, "knowledgeVector")
    p.AffectState = modJSON.JSON_GetString(json, "affectState")
    p.SessionCount = CInt(modJSON.JSON_GetNumber(json, "sessionCount"))

    If p.KnowledgeVectorJSON = "" Then p.KnowledgeVectorJSON = "{}"
    If p.AffectState = "" Then p.AffectState = "neutral"

    LoadProfile = p
End Function

' ---------------------------------------------------------------------------
' SaveProfile - persists the learner profile as JSON
' ---------------------------------------------------------------------------
Public Sub SaveProfile(ByRef p As StudentProfile)
    Dim json As String
    Dim dirPath As String

    dirPath = App.Path & PROFILE_DIR
    If Dir(dirPath, vbDirectory) = "" Then MkDirRecursive dirPath

    json = modJSON.JSON_Object( _
        modJSON.JSON_Pair("learnerId", p.LearnerID) & "," & _
        modJSON.JSON_Pair("learnerName", p.LearnerName) & "," & _
        modJSON.JSON_PairNum("currentStage", p.CurrentStage) & "," & _
        modJSON.JSON_PairNum("sdlScore", p.SDLScore) & "," & _
        modJSON.JSON_PairNum("problemSolvingScore", p.ProblemSolvingScore) & "," & _
        modJSON.JSON_PairNum("achievementScore", p.AchievementScore) & "," & _
        modJSON.JSON_PairRaw("knowledgeVector", IIf(p.KnowledgeVectorJSON = "", "{}", p.KnowledgeVectorJSON)) & "," & _
        modJSON.JSON_Pair("affectState", p.AffectState) & "," & _
        modJSON.JSON_PairNum("sessionCount", p.SessionCount))

    modJSON.JSON_SaveToFile App.Path & PROFILE_DIR & p.LearnerID & ".json", json
End Sub

' ---------------------------------------------------------------------------
' UpdateFromPerformance - updates mastery/affect after an agent episode.
' performanceScore: 0-100 raw item/episode score.
' ---------------------------------------------------------------------------
Public Sub UpdateFromPerformance(ByRef p As StudentProfile, ByVal performanceScore As Double)
    ' Simple exponential-moving-average update of SDL readiness, scaled to
    ' the paper's 50-point outcome scale.
    Dim scaled As Double
    scaled = (performanceScore / 100#) * 50#

    p.SDLScore = (p.SDLScore * 0.7) + (scaled * 0.3)

    If performanceScore < 50 Then
        p.AffectState = "frustrated"
    ElseIf performanceScore > 80 Then
        p.AffectState = "engaged"
    Else
        p.AffectState = "neutral"
    End If

    p.SessionCount = p.SessionCount + 1
End Sub

' ---------------------------------------------------------------------------
' AdvanceStage - progresses the learner to the next ILM stage
' ---------------------------------------------------------------------------
Public Sub AdvanceStage(ByRef p As StudentProfile)
    If p.CurrentStage < ILM_SEMINARS Then
        p.CurrentStage = p.CurrentStage + 1
    End If
End Sub

Public Function StageName(ByVal stage As ILMStage) As String
    Select Case stage
        Case ILM_GUIDANCE: StageName = "Guidance"
        Case ILM_SELF_DEV: StageName = "Self-Development"
        Case ILM_ENRICHMENT: StageName = "Enrichment"
        Case ILM_SEMINARS: StageName = "Seminars / In-Depth Study"
        Case Else: StageName = "Unknown"
    End Select
End Function

' ---------------------------------------------------------------------------
' MkDirRecursive - VB6 has no MkDir -p, so build the path piece by piece
' ---------------------------------------------------------------------------
Private Sub MkDirRecursive(ByVal fullPath As String)
    Dim parts() As String
    Dim current As String
    Dim i As Integer

    parts = Split(fullPath, "\")
    current = parts(0)
    For i = 1 To UBound(parts)
        If Len(parts(i)) > 0 Then
            current = current & "\" & parts(i)
            If Dir(current, vbDirectory) = "" Then
                On Error Resume Next
                MkDir current
                On Error GoTo 0
            End If
        End If
    Next i
End Sub
