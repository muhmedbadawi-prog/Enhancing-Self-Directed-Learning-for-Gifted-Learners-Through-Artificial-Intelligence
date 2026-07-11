Attribute VB_Name = "modXMLConfig"
' ===========================================================================
' Module Name : modXMLConfig
' Purpose     : Loads AESDL system configuration from Config\config.xml
'               using MSXML2.DOMDocument (Microsoft XML, v6.0).
' Reference   : Project must include "Microsoft XML, v6.0" (msxml6.dll)
' Part of     : BADAWI I-AGENT / AESDL Framework - Configuration Layer
' ===========================================================================
Option Explicit

Private m_ConfigDoc As Object      ' MSXML2.DOMDocument60
Private m_Loaded As Boolean

' ---------------------------------------------------------------------------
' LoadConfig - loads (or reloads) config.xml from App.Path\Config\config.xml
' ---------------------------------------------------------------------------
Public Function LoadConfig(Optional ByVal ConfigPath As String = "") As Boolean
    On Error GoTo ErrorHandler

    If ConfigPath = "" Then
        ConfigPath = App.Path & "\Config\config.xml"
    End If

    Set m_ConfigDoc = CreateObject("MSXML2.DOMDocument.6.0")
    m_ConfigDoc.async = False
    m_ConfigDoc.validateOnParse = False

    If m_ConfigDoc.Load(ConfigPath) Then
        m_Loaded = True
        LoadConfig = True
    Else
        m_Loaded = False
        LoadConfig = False
    End If
    Exit Function

ErrorHandler:
    m_Loaded = False
    LoadConfig = False
End Function

' ---------------------------------------------------------------------------
' GetConfigValue - reads a value via a simple XPath, with a fallback default
' Example: GetConfigValue("//Gemini/Endpoint", "")
' ---------------------------------------------------------------------------
Public Function GetConfigValue(ByVal xPath As String, Optional ByVal defaultValue As String = "") As String
    Dim oNode As Object

    If Not m_Loaded Then
        If Not LoadConfig() Then
            GetConfigValue = defaultValue
            Exit Function
        End If
    End If

    On Error GoTo ErrorHandler
    Set oNode = m_ConfigDoc.selectSingleNode(xPath)
    If oNode Is Nothing Then
        GetConfigValue = defaultValue
    Else
        GetConfigValue = oNode.Text
    End If
    Exit Function

ErrorHandler:
    GetConfigValue = defaultValue
End Function

' ---------------------------------------------------------------------------
' GetConfigValueDbl - numeric convenience wrapper (e.g. mastery threshold)
' ---------------------------------------------------------------------------
Public Function GetConfigValueDbl(ByVal xPath As String, Optional ByVal defaultValue As Double = 0) As Double
    Dim raw As String
    raw = GetConfigValue(xPath, "")
    If raw = "" Then
        GetConfigValueDbl = defaultValue
    Else
        GetConfigValueDbl = CDbl(raw)
    End If
End Function

Public Property Get IsLoaded() As Boolean
    IsLoaded = m_Loaded
End Property
