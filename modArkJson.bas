Attribute VB_Name = "modArkJson"
Option Explicit
Option Private Module

' 仅解析数据，禁止通过脚本引擎执行模型返回内容。
Public Function ParseObject(ByVal source As String) As Object
    Dim position As Long
    position = 1
    If Len(source) > 1048576 Then FailJson
    SkipSpace source, position
    If Mid$(source, position, 1) <> "{" Then FailJson
    Set ParseObject = ReadValue(source, position, 0)
    SkipSpace source, position
    If position <= Len(source) Then FailJson
End Function

Public Function Quote(ByVal value As String) As String
    Dim i As Long
    Dim ch As String
    Dim code As Long
    Dim result As String
    For i = 1 To Len(value)
        ch = Mid$(value, i, 1)
        code = AscW(ch) And &HFFFF&
        Select Case ch
            Case """": result = result & "\"""
            Case "\": result = result & "\\"
            Case Else
                If code < 32 Then
                    result = result & "\u" & Right$("0000" & Hex$(code), 4)
                Else
                    result = result & ch
                End If
        End Select
    Next i
    Quote = """" & result & """"
End Function

Private Function ReadValue(ByVal source As String, ByRef pos As Long, _
                           ByVal depth As Long) As Variant
    Dim obj As Object
    Dim items As Collection
    Dim key As String
    Dim token As String
    Dim start As Long
    Dim pattern As Object
    If depth > 32 Then FailJson
    SkipSpace source, pos
    Select Case Mid$(source, pos, 1)
        Case "{"
            Set obj = CreateObject("Scripting.Dictionary")
            pos = pos + 1
            SkipSpace source, pos
            If Mid$(source, pos, 1) <> "}" Then
                Do
                    SkipSpace source, pos
                    If Mid$(source, pos, 1) <> """" Then FailJson
                    key = ReadString(source, pos)
                    If obj.Exists(key) Then FailJson
                    SkipSpace source, pos
                    Expect source, pos, ":"
                    obj.Add key, ReadValue(source, pos, depth + 1)
                    SkipSpace source, pos
                    If Mid$(source, pos, 1) = "}" Then Exit Do
                    Expect source, pos, ","
                Loop
            End If
            Expect source, pos, "}"
            Set ReadValue = obj
        Case "["
            Set items = New Collection
            pos = pos + 1
            SkipSpace source, pos
            If Mid$(source, pos, 1) <> "]" Then
                Do
                    items.Add ReadValue(source, pos, depth + 1)
                    SkipSpace source, pos
                    If Mid$(source, pos, 1) = "]" Then Exit Do
                    Expect source, pos, ","
                Loop
            End If
            Expect source, pos, "]"
            Set ReadValue = items
        Case """"
            ReadValue = ReadString(source, pos)
        Case "t"
            Expect source, pos, "true"
            ReadValue = True
        Case "f"
            Expect source, pos, "false"
            ReadValue = False
        Case "n"
            Expect source, pos, "null"
            ReadValue = Null
        Case Else
            start = pos
            Do While pos <= Len(source)
                If InStr(1, "0123456789.eE+-", Mid$(source, pos, 1), vbBinaryCompare) = 0 Then
                    Exit Do
                End If
                pos = pos + 1
            Loop
            token = Mid$(source, start, pos - start)
            Set pattern = CreateObject("VBScript.RegExp")
            pattern.Pattern = "^-?(0|[1-9][0-9]*)(\.[0-9]+)?([eE][+-]?[0-9]+)?$"
            If Not pattern.Test(token) Then FailJson
            ReadValue = Val(token)
    End Select
End Function

Private Function ReadString(ByVal source As String, ByRef pos As Long) As String
    Dim result As String
    Dim ch As String
    Dim hexText As String
    Dim i As Long
    Expect source, pos, """"
    Do While pos <= Len(source)
        ch = Mid$(source, pos, 1)
        pos = pos + 1
        If ch = """" Then
            ReadString = result
            Exit Function
        End If
        If ch = "\" Then
            ch = Mid$(source, pos, 1)
            pos = pos + 1
            Select Case ch
                Case """", "\", "/": result = result & ch
                Case "b": result = result & Chr$(8)
                Case "f": result = result & Chr$(12)
                Case "n": result = result & vbLf
                Case "r": result = result & vbCr
                Case "t": result = result & vbTab
                Case "u"
                    hexText = Mid$(source, pos, 4)
                    If Len(hexText) <> 4 Then FailJson
                    For i = 1 To 4
                        If InStr(1, "0123456789abcdef", _
                                 LCase$(Mid$(hexText, i, 1)), vbBinaryCompare) = 0 Then FailJson
                    Next i
                    result = result & ChrW$(CLng("&H" & hexText))
                    pos = pos + 4
                Case Else: FailJson
            End Select
        Else
            If (AscW(ch) And &HFFFF&) < 32 Then FailJson
            result = result & ch
        End If
    Loop
    FailJson
End Function

Private Sub SkipSpace(ByVal source As String, ByRef pos As Long)
    Do While pos <= Len(source)
        Select Case Mid$(source, pos, 1)
            Case " ", vbTab, vbCr, vbLf: pos = pos + 1
            Case Else: Exit Do
        End Select
    Loop
End Sub

Private Sub Expect(ByVal source As String, ByRef pos As Long, ByVal token As String)
    If Mid$(source, pos, Len(token)) <> token Then FailJson
    pos = pos + Len(token)
End Sub

Private Sub FailJson()
    Err.Raise vbObjectError + 2810, "modArkJson", "返回内容不是有效 JSON。"
End Sub
