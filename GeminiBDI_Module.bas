Attribute VB_Name = "GeminiBDI_Module"
' ===========================================================================
' Module Name: GeminiBDI_Core
' Description: Advanced Integration Module for Gemini API & BDI Agent Logic
' Author: Dr. Mohamed Badawi (AI Research Center)
' Version: 2.0 (Academic Research Edition - JIS 2026)
' ===========================================================================

Option Explicit

' --- API Configuration ---
Private Const API_KEY As String = "YOUR_GEMINI_API_KEY_HERE"
Private Const GEMINI_URL As String = "https://generativelanguage.googleapis.com/v1beta/models/gemini-pro:generateContent?key="

' --- BDI Agent States (Belief-Desire-Intention) ---
Public Type AgentState
    Belief As String      ' معرفة الوكيل عن مستوى الطالب الحالي
    Desire As String      ' الهدف التعليمي للجلسة (Scaffolding Goal)
    Intention As String   ' خطة الاستجابة القادمة
    Latency As Single     ' زمن الاستجابة (لأغراض سجلات النظام)
End Type

Public CurrentAgent As AgentState

' --- System Logs Structure ---
Public Type SystemLog
    StudentID As String
    SessionID As Integer
    PromptCount As Integer
    ErrorCount As Integer
    ResponseTime As Single
End Type

' ===========================================================================
' Function: SendToGemini
' Purpose: ارسال المثير التعليمي واستقبال استجابة الذكاء الاصطناعي
' ===========================================================================
Public Function SendToGemini(ByVal UserPrompt As String, Optional ByRef OutResponse As String) As Boolean
    On Error GoTo ErrorHandler
    
    Dim http As Object
    Dim jsonPayload As String
    Dim startTime As Single
    
    ' تفعيل منطق التوقيت لسجلات النظام (System Logs)
    startTime = Timer
    
    Set http = CreateObject("MSXML2.XMLHTTP")
    
    ' بناء جسم الطلب (JSON Payload) متوافق مع Gemini API
    ' ملاحظة: تم تضمين تعليمات الوكيل (System Instructions) ضمن الـ Prompt
    jsonPayload = "{""contents"": [{""parts"":[{""text"": """ & EscapeJSON(UserPrompt) & """}]}]}"
    
    With http
        .Open "POST", GEMINI_URL & API_KEY, False
        .setRequestHeader "Content-Type", "application/json"
        .Send jsonPayload
        
        If .Status = 200 Then
            OutResponse = ParseGeminiResponse(.responseText)
            CurrentAgent.Latency = Timer - startTime
            SendToGemini = True
        Else
            MsgBox "API Error: " & .Status & " - " & .responseText, vbCritical
            SendToGemini = False
        End If
    End With
    
    Set http = Nothing
    Exit Function

ErrorHandler:
    MsgBox "Connection Failure: " & Err.Description, vbCritical
    SendToGemini = False
End Function

' ===========================================================================
' Function: ParseGeminiResponse
' Purpose: استخراج النص الصافي من استجابة JSON المعقدة
' ===========================================================================
Private Function ParseGeminiResponse(ByVal rawJson As String) As String
    ' في VB6، نستخدم معالجة النصوص البسيطة لاستخراج المحتوى (لضمان السرعة)
    Dim startPos As Long, endPos As Long
    Dim searchKey As String
    
    searchKey = """text"": """
    startPos = InStr(1, rawJson, searchKey)
    
    If startPos > 0 Then
        startPos = startPos + Len(searchKey)
        endPos = InStr(startPos, rawJson, """")
        ParseGeminiResponse = Mid(rawJson, startPos, endPos - startPos)
        ' تنظيف النصوص من رموز الهروب
        ParseGeminiResponse = Replace(ParseGeminiResponse, "\n", vbCrLf)
    Else
        ParseGeminiResponse = "Error: Text content not found in response."
    End If
End Function

' ===========================================================================
' Sub: LogSystemActivity
' Purpose: حفظ سجلات النظام آلياً لتعزيز موثوقية البحث (Triangulation)
' ===========================================================================
Public Sub LogSystemActivity(ByVal StudentID As String, ByVal ActionType As String)
    Dim fNum As Integer
    Dim logPath As String
    
    logPath = App.Path & "\System_Logs.csv"
    fNum = FreeFile
    
    Open logPath For Append As #fNum
    ' تنسيق السجل: التاريخ، معرف الطالب، الفعل، زمن الاستجابة
    Print #fNum, Now & "," & StudentID & "," & ActionType & "," & CurrentAgent.Latency
    Close #fNum
End Sub

' ===========================================================================
' Utility: EscapeJSON
' Purpose: تنظيف النص المدخل ليتوافق مع صيغة JSON
' ===========================================================================
Private Function EscapeJSON(ByVal txt As String) As String
    Dim s As String
    s = Replace(txt, "\", "\\")
    s = Replace(s, """", "\""")
    s = Replace(s, vbCr, "")
    s = Replace(s, vbLf, "\n")
    EscapeJSON = s
End Function

' ===========================================================================
' Function: ApplyBDI_Logic
' Purpose: تنفيذ منطق (Belief-Desire-Intention) قبل إرسال الطلب
' ===========================================================================
Public Sub ApplyBDI_Logic(ByVal CurrentPerformance As Integer)
    ' تحديث المعتقدات (Beliefs) بناءً على أداء الطالب
    If CurrentPerformance < 50 Then
        CurrentAgent.Belief = "Student is struggling with cognitive load."
        CurrentAgent.Desire = "Simplify task and increase audio scaffolding."
    Else
        CurrentAgent.Belief = "Student is mastering the task."
        CurrentAgent.Desire = "Encourage independent decision-making."
    End If
    
    ' تحديد النية (Intention)
    CurrentAgent.Intention = "Modify AI prompt to align with ZPD."
End Sub