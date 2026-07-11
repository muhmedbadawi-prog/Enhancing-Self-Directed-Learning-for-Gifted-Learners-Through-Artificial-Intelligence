Attribute VB_Name = "modWebService"
' ===========================================================================
' Module Name : modWebService
' Purpose     : Generic REST/web-service client used by every AI subsystem
'               (Gemini API calls, session-log ingestion endpoint, remote
'               knowledge-base sync). Centralising HTTP here keeps
'               modGeminiController and modExpertSystem free of transport
'               concerns, matching the paper's "persistence"/"web service"
'               package in the UML Package Diagram (Fig. 7).
' Part of     : BADAWI I-AGENT / AESDL Framework - Web Service Layer
' ===========================================================================
Option Explicit

' ---------------------------------------------------------------------------
' WS_Call - generic HTTP call. Returns True on HTTP 2xx, response body in
' OutBody. On any transport failure the request is queued locally
' (see WS_Enqueue) so no session data is lost while offline.
' ---------------------------------------------------------------------------
Public Function WS_Call(ByVal url As String, ByVal httpMethod As String, _
                         ByVal payload As String, ByRef OutBody As String, _
                         Optional ByVal ContentType As String = "application/json") As Boolean
    On Error GoTo ErrorHandler

    Dim http As Object
    Set http = CreateObject("MSXML2.XMLHTTP.6.0")

    http.Open httpMethod, url, False
    http.setRequestHeader "Content-Type", ContentType
    http.send payload

    OutBody = http.responseText

    If http.Status >= 200 And http.Status < 300 Then
        WS_Call = True
    Else
        WS_Call = False
        WS_Enqueue url, httpMethod, payload, "HTTP " & http.Status
    End If

    Set http = Nothing
    Exit Function

ErrorHandler:
    OutBody = ""
    WS_Call = False
    WS_Enqueue url, httpMethod, payload, Err.Description
End Function

' ---------------------------------------------------------------------------
' WS_Enqueue - offline resilience: append failed calls to a local outbox so
' session data (assessment results, SDL growth vectors) is never silently
' dropped when the network or the remote endpoint is unavailable.
' ---------------------------------------------------------------------------
Public Sub WS_Enqueue(ByVal url As String, ByVal httpMethod As String, _
                       ByVal payload As String, ByVal reason As String)
    Dim fNum As Integer
    Dim outboxPath As String

    outboxPath = App.Path & "\Data\webservice_outbox.log"
    fNum = FreeFile
    Open outboxPath For Append As #fNum
    Print #fNum, Now & "|" & httpMethod & "|" & url & "|" & reason & "|" & payload
    Close #fNum
End Sub

' ---------------------------------------------------------------------------
' WS_PostSessionLog - convenience wrapper used by modStudentModel to push
' a session summary to the configured logging endpoint (Data Layer).
' Falls back silently to local persistence if the endpoint is unset.
' ---------------------------------------------------------------------------
Public Function WS_PostSessionLog(ByVal sessionLogJson As String) As Boolean
    Dim endpoint As String
    Dim responseBody As String

    endpoint = modXMLConfig.GetConfigValue("//WebServices/SessionLogEndpoint", "")

    If endpoint = "" Then
        ' No remote endpoint configured - persist locally only.
        modJSON.JSON_SaveToFile App.Path & "\Data\last_session_log.json", sessionLogJson
        WS_PostSessionLog = True
        Exit Function
    End If

    WS_PostSessionLog = WS_Call(endpoint, "POST", sessionLogJson, responseBody)
End Function
