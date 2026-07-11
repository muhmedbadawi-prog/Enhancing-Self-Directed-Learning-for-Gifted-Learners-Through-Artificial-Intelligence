Attribute VB_Name = "modGeminiController"
' ===========================================================================
' Module Name : modGeminiController
' Description : Central AI Orchestration Controller (Section 5.3.5).
'               Cognitive hub of the AESDL system: holistic learner-state
'               interpretation, cross-subsystem coordination/agent dispatch,
'               and adaptive natural-language feedback generation.
'               This module supersedes the original GeminiBDI_Module.bas
'               uploaded with the project - the BDI Belief/Desire/Intention
'               plumbing is preserved and extended with full ILM-aware
'               orchestration (Algorithm 1, Section 5.5).
' Author      : Dr. Mohamed Badawi (AI Research Center)
' Version     : 3.0 (AESDL Integrated Edition)
' Part of     : BADAWI I-AGENT / AESDL Framework - AI Controller Layer
' ===========================================================================
Option Explicit

' --- API Configuration ------------------------------------------------------
' NOTE: do not hardcode a real key here. Populate Config\config.xml
' (//Gemini/ApiKey) instead - GetApiKey() reads it at run time.
Private Const GEMINI_URL As String = "https://generativelanguage.googleapis.com/v1beta/models/gemini-2.0-flash:generateContent?key="

' --- BDI Agent State (Belief-Desire-Intention) ------------------------------
Public Type AgentState
    Belief As String        ' Gemini's current read on the learner
    Desire As String        ' active pedagogical goal (scaffolding goal)
    Intention As String     ' next planned response/action
    Latency As Single       ' round-trip time, for research logging
End Type

Public CurrentAgent As AgentState

' --- Dispatch decision returned by OrchestrateSession -----------------------
Public Type DispatchDecision
    Agent As String          ' TEACHING | TESTING | GAMES | SEMINARS
    Topic As String
    NarrativePrompt As String
End Type

' ===========================================================================
' Function: OrchestrateSession
' Purpose : Implements PROCEDURE RunAdaptiveSession's per-iteration dispatch
'           (Algorithm 1): consults the Expert System for a rule-derived
'           pathway, then asks Gemini to translate that pathway into a
'           learner-facing instructional directive.
' ===========================================================================
Public Function OrchestrateSession(ByRef Profile As modStudentModel.StudentProfile) As DispatchDecision
    Dim decision As DispatchDecision
    Dim pathwayJson As String
    Dim prompt As String
    Dim geminiText As String

    ApplyBDI_Logic Profile.SDLScore

    pathwayJson = modExpertSystem.DerivePathway(Profile)
    decision.Agent = modJSON.JSON_GetString(pathwayJson, "agent")
    decision.Topic = modJSON.JSON_GetString(pathwayJson, "topic")

    prompt = "You are the AESDL pedagogical controller for a gifted learner. " & _
             "Learner stage: " & modStudentModel.StageName(Profile.CurrentStage) & ". " & _
             "SDL readiness score (0-50): " & Profile.SDLScore & ". " & _
             "Affect state: " & Profile.AffectState & ". " & _
             "Expert-system recommended topic: " & decision.Topic & ". " & _
             "Belief: " & CurrentAgent.Belief & ". Desire: " & CurrentAgent.Desire & ". " & _
             "In 2-3 sentences, write the instructional directive the " & decision.Agent & _
             " agent should present to the learner next, in a warm, encouraging tone."

    If SendToGemini(prompt, geminiText) Then
        decision.NarrativePrompt = geminiText
    Else
        decision.NarrativePrompt = "Let's continue with " & decision.Topic & "."
    End If

    OrchestrateSession = decision
End Function

' ===========================================================================
' Function: GenerateProgressSummary
' Purpose : Synthesises the session-end summary (ILM stage advancement, SDL
'           skill development, knowledge gains) referenced in Section 5.3.5.
' ===========================================================================
Public Function GenerateProgressSummary(ByRef Profile As modStudentModel.StudentProfile) As String
    Dim prompt As String
    Dim geminiText As String

    prompt = "Write a short, encouraging end-of-session summary (3-4 sentences) for a gifted " & _
             "learner named " & Profile.LearnerName & ". Current ILM stage: " & _
             modStudentModel.StageName(Profile.CurrentStage) & ". SDL readiness score: " & _
             Profile.SDLScore & " out of 50. Sessions completed: " & Profile.SessionCount & ". " & _
             "Mention concrete progress and one specific next step."

    If SendToGemini(prompt, geminiText) Then
        GenerateProgressSummary = geminiText
    Else
        GenerateProgressSummary = "Great work this session, " & Profile.LearnerName & "! " & _
            "You're now at the " & modStudentModel.StageName(Profile.CurrentStage) & " stage."
    End If
End Function

' ===========================================================================
' Function: SendToGemini
' Purpose : Sends the instructional stimulus and receives the AI response.
' ===========================================================================
Public Function SendToGemini(ByVal UserPrompt As String, Optional ByRef OutResponse As String) As Boolean
    On Error GoTo ErrorHandler

    Dim jsonPayload As String
    Dim responseBody As String
    Dim startTime As Single
    Dim apiKey As String

    startTime = Timer
    apiKey = GetApiKey()

    If apiKey = "" Or apiKey = "YOUR_GEMINI_API_KEY_HERE" Then
        OutResponse = ""
        SendToGemini = False
        Exit Function
    End If

    jsonPayload = "{""contents"": [{""parts"":[{""text"": """ & modJSON.JSON_Escape(UserPrompt) & """}]}]}"

    If modWebService.WS_Call(GEMINI_URL & apiKey, "POST", jsonPayload, responseBody) Then
        OutResponse = ParseGeminiResponse(responseBody)
        CurrentAgent.Latency = Timer - startTime
        SendToGemini = True
    Else
        SendToGemini = False
    End If
    Exit Function

ErrorHandler:
    SendToGemini = False
End Function

' ---------------------------------------------------------------------------
' GetApiKey - reads the Gemini API key from Config\config.xml so it is never
' hardcoded into source (see uploaded GeminiBDI_Module.bas for the pattern
' this replaces).
' ---------------------------------------------------------------------------
Private Function GetApiKey() As String
    GetApiKey = modXMLConfig.GetConfigValue("//Gemini/ApiKey", "")
End Function

' ===========================================================================
' Function: ParseGeminiResponse
' Purpose : Extracts the plain-text answer from the Gemini REST response.
' ===========================================================================
Private Function ParseGeminiResponse(ByVal rawJson As String) As String
    Dim txt As String
    txt = modJSON.JSON_GetString(rawJson, "text")
    If txt = "" Then
        ParseGeminiResponse = "Error: Text content not found in response."
    Else
        ParseGeminiResponse = txt
    End If
End Function

' ===========================================================================
' Sub: LogSystemActivity
' Purpose : Persists system logs both locally (CSV, for research
'           triangulation, as in the original module) and via the web
'           service layer (JSON, for the Data/persistence package).
' ===========================================================================
Public Sub LogSystemActivity(ByVal StudentID As String, ByVal ActionType As String)
    Dim fNum As Integer
    Dim logPath As String
    Dim logJson As String

    logPath = App.Path & "\Data\System_Logs.csv"
    fNum = FreeFile
    Open logPath For Append As #fNum
    Print #fNum, Now & "," & StudentID & "," & ActionType & "," & CurrentAgent.Latency
    Close #fNum

    logJson = modJSON.JSON_Object( _
        modJSON.JSON_Pair("studentId", StudentID) & "," & _
        modJSON.JSON_Pair("action", ActionType) & "," & _
        modJSON.JSON_PairNum("latency", CurrentAgent.Latency) & "," & _
        modJSON.JSON_Pair("timestamp", CStr(Now)))

    modWebService.WS_PostSessionLog logJson
End Sub

' ===========================================================================
' Sub: ApplyBDI_Logic
' Purpose : Updates Belief/Desire/Intention ahead of each Gemini dispatch,
'           now driven by the learner's live SDL score rather than a single
'           pass/fail flag.
' ===========================================================================
Public Sub ApplyBDI_Logic(ByVal CurrentSDLScore As Double)
    If CurrentSDLScore < 20 Then
        CurrentAgent.Belief = "Learner is early-stage and needs foundational scaffolding."
        CurrentAgent.Desire = "Simplify tasks and increase guided explanation."
    ElseIf CurrentSDLScore < 35 Then
        CurrentAgent.Belief = "Learner is building independent competence."
        CurrentAgent.Desire = "Balance guidance with opportunities for self-direction."
    Else
        CurrentAgent.Belief = "Learner is mastering self-directed inquiry."
        CurrentAgent.Desire = "Encourage independent decision-making and deeper investigation."
    End If

    CurrentAgent.Intention = "Modify AI prompt to align with the learner's zone of proximal development."
End Sub
