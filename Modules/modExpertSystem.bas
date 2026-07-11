Attribute VB_Name = "modExpertSystem"
' ===========================================================================
' Module Name : modExpertSystem
' Purpose     : Implements the Expert System package (Fig. 7 - "knowledge"
'               stereotype): a dynamic knowledge base plus a simple
'               forward-chaining rule engine, as described in Section 5.3.3
'               of the paper. Produces a recommended learning pathway that
'               the Gemini Controller uses to dispatch the correct agent.
' Part of     : BADAWI I-AGENT / AESDL Framework - Expert System Layer
' ===========================================================================
Option Explicit

Private Type Rule
    RuleID As String
    ConditionField As String   ' "SDLScore" | "AffectState" | "Stage"
    Operator As String         ' "<" | ">=" | "="
    ConditionValue As String
    ActionTopic As String
    ActionAgent As String      ' TEACHING | TESTING | GAMES | SEMINARS
End Type

Private m_Rules(1 To 8) As Rule
Private m_RulesLoaded As Boolean

' ---------------------------------------------------------------------------
' InitKnowledgeBase - seeds the production-rule knowledge base.
' In a full deployment this would be loaded from Config\rules.xml; a compact
' in-memory seed is provided here so the system is immediately runnable.
' ---------------------------------------------------------------------------
Private Sub InitKnowledgeBase()
    If m_RulesLoaded Then Exit Sub

    m_Rules(1) = MakeRule("R1", "AffectState", "=", "frustrated", "Scaffolding_Review", "GAMES")
    m_Rules(2) = MakeRule("R2", "SDLScore", "<", "20", "Foundational_Concepts", "TEACHING")
    m_Rules(3) = MakeRule("R3", "SDLScore", ">=", "20", "Guided_Practice", "TESTING")
    m_Rules(4) = MakeRule("R4", "SDLScore", ">=", "35", "Enrichment_Project", "SEMINARS")
    m_Rules(5) = MakeRule("R5", "Stage", "=", "0", "Learner_Onboarding", "TEACHING")
    m_Rules(6) = MakeRule("R6", "Stage", "=", "1", "Mastery_Check", "TESTING")
    m_Rules(7) = MakeRule("R7", "Stage", "=", "2", "Exploratory_Challenge", "GAMES")
    m_Rules(8) = MakeRule("R8", "Stage", "=", "3", "Independent_Investigation", "SEMINARS")

    m_RulesLoaded = True
End Sub

Private Function MakeRule(RuleID As String, Field As String, Op As String, _
                           Value As String, Topic As String, Agent As String) As Rule
    Dim r As Rule
    r.RuleID = RuleID
    r.ConditionField = Field
    r.Operator = Op
    r.ConditionValue = Value
    r.ActionTopic = Topic
    r.ActionAgent = Agent
    MakeRule = r
End Function

' ---------------------------------------------------------------------------
' DerivePathway - forward-chains through the rule set against the learner
' profile and returns the recommended {agent, topic} pathway as JSON.
' Affect-based rules fire first (highest priority: address disengagement
' before content sequencing), followed by SDL-readiness rules, with the
' current ILM stage as the final tie-breaker - mirroring Algorithm 1 /
' Section 5.5 of the paper.
' ---------------------------------------------------------------------------
Public Function DerivePathway(ByRef p As modStudentModel.StudentProfile) As String
    Dim i As Integer
    Dim chosen As Rule
    Dim found As Boolean

    InitKnowledgeBase

    ' Priority 1: affective state
    For i = 1 To 8
        If m_Rules(i).ConditionField = "AffectState" Then
            If EvaluateCondition(p.AffectState, m_Rules(i).Operator, m_Rules(i).ConditionValue) Then
                chosen = m_Rules(i)
                found = True
                Exit For
            End If
        End If
    Next i

    ' Priority 2: SDL readiness thresholds
    If Not found Then
        For i = 1 To 8
            If m_Rules(i).ConditionField = "SDLScore" Then
                If EvaluateCondition(CStr(p.SDLScore), m_Rules(i).Operator, m_Rules(i).ConditionValue) Then
                    chosen = m_Rules(i)
                    found = True
                End If
            End If
        Next i
    End If

    ' Priority 3: current ILM stage (fallback / default sequencing)
    If Not found Then
        For i = 1 To 8
            If m_Rules(i).ConditionField = "Stage" Then
                If EvaluateCondition(CStr(p.CurrentStage), m_Rules(i).Operator, m_Rules(i).ConditionValue) Then
                    chosen = m_Rules(i)
                    found = True
                    Exit For
                End If
            End If
        Next i
    End If

    If Not found Then
        chosen.ActionAgent = "TEACHING"
        chosen.ActionTopic = "General_Review"
        chosen.RuleID = "DEFAULT"
    End If

    DerivePathway = modJSON.JSON_Object( _
        modJSON.JSON_Pair("rule", chosen.RuleID) & "," & _
        modJSON.JSON_Pair("agent", chosen.ActionAgent) & "," & _
        modJSON.JSON_Pair("topic", chosen.ActionTopic))
End Function

' ---------------------------------------------------------------------------
' EvaluateCondition - tiny condition evaluator supporting =, <, >=
' ---------------------------------------------------------------------------
Private Function EvaluateCondition(ByVal actual As String, ByVal op As String, ByVal target As String) As Boolean
    Select Case op
        Case "="
            EvaluateCondition = (LCase(Trim(actual)) = LCase(Trim(target)))
        Case "<"
            EvaluateCondition = (Val(actual) < Val(target))
        Case ">="
            EvaluateCondition = (Val(actual) >= Val(target))
        Case Else
            EvaluateCondition = False
    End Select
End Function

' ---------------------------------------------------------------------------
' ComputeMastery - mastery-gating check used by the Testing Agent
' (Section 5.4.2, messages 19-25 of the sequence diagram).
' ---------------------------------------------------------------------------
Public Function ComputeMastery(ByRef p As modStudentModel.StudentProfile) As Double
    ComputeMastery = p.SDLScore
End Function

Public Function MasteryThreshold() As Double
    MasteryThreshold = modXMLConfig.GetConfigValueDbl("//ILM/MasteryThreshold", 35)
End Function
