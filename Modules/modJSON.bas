Attribute VB_Name = "modJSON"
' ===========================================================================
' Module Name : modJSON
' Purpose     : Lightweight JSON encode/decode helpers for VB6.
'               VB6 has no native JSON support, so this module provides a
'               minimal, dependency-free encoder/decoder sufficient for the
'               AESDL data contracts (learner profile, session log,
'               Gemini payloads, web-service messages).
' Part of     : BADAWI I-AGENT / AESDL Framework - Data Layer
' ===========================================================================
Option Explicit

' ---------------------------------------------------------------------------
' JSON_Escape - escapes a string for safe embedding inside a JSON value
' ---------------------------------------------------------------------------
Public Function JSON_Escape(ByVal txt As String) As String
    Dim s As String
    s = Replace(txt, "\", "\\")
    s = Replace(s, """", "\""")
    s = Replace(s, vbCrLf, "\n")
    s = Replace(s, vbCr, "\n")
    s = Replace(s, vbLf, "\n")
    s = Replace(s, vbTab, "\t")
    JSON_Escape = s
End Function

' ---------------------------------------------------------------------------
' JSON_Pair - builds a single "key":"value" pair (string value)
' ---------------------------------------------------------------------------
Public Function JSON_Pair(ByVal keyName As String, ByVal value As String) As String
    JSON_Pair = """" & keyName & """:""" & JSON_Escape(value) & """"
End Function

' ---------------------------------------------------------------------------
' JSON_PairNum - builds a single "key":value pair (numeric value, unquoted)
' ---------------------------------------------------------------------------
Public Function JSON_PairNum(ByVal keyName As String, ByVal value As Double) As String
    JSON_PairNum = """" & keyName & """:" & Format(value, "0.####")
End Function

' ---------------------------------------------------------------------------
' JSON_PairRaw - builds a "key":<raw> pair where <raw> is already valid JSON
' (used to nest objects/arrays built elsewhere)
' ---------------------------------------------------------------------------
Public Function JSON_PairRaw(ByVal keyName As String, ByVal rawJson As String) As String
    JSON_PairRaw = """" & keyName & """:" & rawJson
End Function

' ---------------------------------------------------------------------------
' JSON_Object - wraps a comma-joined list of pairs in braces
' ---------------------------------------------------------------------------
Public Function JSON_Object(ByVal pairsCsv As String) As String
    JSON_Object = "{" & pairsCsv & "}"
End Function

' ---------------------------------------------------------------------------
' JSON_GetString - extracts a flat string value for "key":"value"
' Not a full parser - sufficient for flat/shallow AESDL payloads and for
' pulling fields out of the Gemini REST response.
' ---------------------------------------------------------------------------
Public Function JSON_GetString(ByVal json As String, ByVal keyName As String) As String
    Dim searchKey As String
    Dim startPos As Long, endPos As Long
    Dim scanPos As Long

    searchKey = """" & keyName & """"
    startPos = InStr(1, json, searchKey)
    If startPos = 0 Then
        JSON_GetString = ""
        Exit Function
    End If

    startPos = InStr(startPos + Len(searchKey), json, ":")
    If startPos = 0 Then
        JSON_GetString = ""
        Exit Function
    End If

    ' skip whitespace and the opening quote
    startPos = startPos + 1
    Do While Mid(json, startPos, 1) = " "
        startPos = startPos + 1
    Loop
    If Mid(json, startPos, 1) <> """" Then
        JSON_GetString = ""
        Exit Function
    End If
    startPos = startPos + 1

    ' walk forward respecting escaped quotes
    scanPos = startPos
    Do While scanPos <= Len(json)
        If Mid(json, scanPos, 1) = "\" Then
            scanPos = scanPos + 2
        ElseIf Mid(json, scanPos, 1) = """" Then
            Exit Do
        Else
            scanPos = scanPos + 1
        End If
    Loop
    endPos = scanPos

    JSON_GetString = Mid(json, startPos, endPos - startPos)
    JSON_GetString = Replace(JSON_GetString, "\n", vbCrLf)
    JSON_GetString = Replace(JSON_GetString, "\""", """")
    JSON_GetString = Replace(JSON_GetString, "\\", "\")
End Function

' ---------------------------------------------------------------------------
' JSON_GetNumber - extracts a flat numeric value for "key":value
' ---------------------------------------------------------------------------
Public Function JSON_GetNumber(ByVal json As String, ByVal keyName As String) As Double
    Dim searchKey As String
    Dim startPos As Long, endPos As Long
    Dim raw As String

    searchKey = """" & keyName & """"
    startPos = InStr(1, json, searchKey)
    If startPos = 0 Then
        JSON_GetNumber = 0
        Exit Function
    End If
    startPos = InStr(startPos + Len(searchKey), json, ":")
    If startPos = 0 Then
        JSON_GetNumber = 0
        Exit Function
    End If
    startPos = startPos + 1

    endPos = startPos
    Do While endPos <= Len(json) And InStr("0123456789.-", Mid(json, endPos, 1)) = 0
        endPos = endPos + 1
    Loop
    startPos = endPos
    Do While endPos <= Len(json) And InStr("0123456789.-", Mid(json, endPos, 1)) > 0
        endPos = endPos + 1
    Loop

    raw = Mid(json, startPos, endPos - startPos)
    If Len(raw) = 0 Then
        JSON_GetNumber = 0
    Else
        JSON_GetNumber = CDbl(raw)
    End If
End Function

' ---------------------------------------------------------------------------
' JSON_SaveToFile / JSON_LoadFromFile - simple persistence helpers
' ---------------------------------------------------------------------------
Public Sub JSON_SaveToFile(ByVal filePath As String, ByVal json As String)
    Dim fNum As Integer
    fNum = FreeFile
    Open filePath For Output As #fNum
    Print #fNum, json
    Close #fNum
End Sub

Public Function JSON_LoadFromFile(ByVal filePath As String) As String
    Dim fNum As Integer
    Dim line As String
    Dim buffer As String

    If Dir(filePath) = "" Then
        JSON_LoadFromFile = ""
        Exit Function
    End If

    fNum = FreeFile
    Open filePath For Input As #fNum
    Do While Not EOF(fNum)
        Line Input #fNum, line
        buffer = buffer & line
    Loop
    Close #fNum
    JSON_LoadFromFile = buffer
End Function
