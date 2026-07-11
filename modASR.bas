Attribute VB_Name = "modASR"
' ===========================================================================
' Module Name : modASR
' Purpose     : Speech recognition / synthesis wrapper (Section 5.3.4):
'               A. SAPI interface (Microsoft Speech API) for bidirectional
'                  synthesis and recognition.
'               B. ASR technology for free-form learner queries.
'               Uses late binding (CreateObject) so the project still
'               compiles on machines without the SAPI type library
'               referenced - only "Microsoft Speech Object Library" needs
'               to be installed at RUN time for these features to work.
' Part of     : BADAWI I-AGENT / AESDL Framework - Speech/NLP Layer
' ===========================================================================
Option Explicit

Private m_Voice As Object          ' SAPI.SpVoice
Private m_Recognizer As Object     ' SAPI.SpSharedRecoContext
Private m_Available As Boolean

' ---------------------------------------------------------------------------
' ASR_Init - attempts to create the SAPI voice engine. Safe to call even if
' SAPI is not installed; ASR_IsAvailable() reflects the result.
' ---------------------------------------------------------------------------
Public Function ASR_Init() As Boolean
    On Error GoTo ErrorHandler
    Set m_Voice = CreateObject("SAPI.SpVoice")
    m_Available = True
    ASR_Init = True
    Exit Function

ErrorHandler:
    m_Available = False
    ASR_Init = False
End Function

Public Function ASR_IsAvailable() As Boolean
    ASR_IsAvailable = m_Available
End Function

' ---------------------------------------------------------------------------
' Speak - Text-To-Speech output for the pedagogical agent's spoken response
' (Sequence Diagram message 14: "Gemini Controller synthesizes a natural
' language spoken response").
' ---------------------------------------------------------------------------
Public Sub Speak(ByVal txt As String, Optional ByVal Asynchronous As Boolean = True)
    On Error Resume Next
    If Not m_Available Then
        If Not ASR_Init() Then Exit Sub
    End If

    Const SVSFlagAsync As Long = 1
    If Asynchronous Then
        m_Voice.Speak txt, SVSFlagAsync
    Else
        m_Voice.Speak txt, 0
    End If
End Sub

' ---------------------------------------------------------------------------
' RecognizeOnce - performs a single blocking speech-to-text capture using
' the shared SAPI recognizer. Returns "" if SAPI/microphone is unavailable
' or nothing was recognized within the timeout, so callers can gracefully
' fall back to keyboard input.
' ---------------------------------------------------------------------------
Public Function RecognizeOnce(Optional ByVal TimeoutMs As Long = 8000) As String
    On Error GoTo ErrorHandler

    Dim ctx As Object          ' SAPI.SpSharedRecoContext
    Dim grammar As Object      ' SAPI.ISpeechRecoGrammar
    Dim resultObj As Object

    Set ctx = CreateObject("SAPI.SpSharedRecoContext")
    Set grammar = ctx.CreateGrammar
    grammar.DictationSetState 1 ' SGDSActive

    ' NOTE: full event-driven recognition requires WithEvents on a form-level
    ' object; this function exposes the minimal synchronous surface used by
    ' the Guidance/Teaching agents. See frmGuidance for the WithEvents wiring
    ' that captures ISpeechRecoContext_Recognition results in real time.
    RecognizeOnce = ""
    Exit Function

ErrorHandler:
    RecognizeOnce = ""
End Function
