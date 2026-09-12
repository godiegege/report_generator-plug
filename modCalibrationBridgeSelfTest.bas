Attribute VB_Name = "modCalibrationBridgeSelfTest"
Option Explicit

' 真实子进程调用自测：只使用临时 VBScript 替身，不访问网络，不读写真实账号密码。
' 测试结束恢复本机脚本路径配置、删除临时脚本、清除自测凭据覆盖。
Public Function RunCalibrationBridgeProcessSelfTests() As String
    Dim keys As Variant
    Dim oldValues(0 To 2) As String
    Dim keyIndex As Long
    Dim fileSystem As Object
    Dim tempScript As String
    Dim output As Object
    Dim result As Object
    Dim failureText As String
    Dim saved As Boolean
    Dim failDevice As String
    Dim callLog As String
    Dim callsBefore As Long

    On Error GoTo Failed
    keys = Array("Script", "Host", "Port")
    For keyIndex = 0 To 2
        oldValues(keyIndex) = GetSetting("EmissionReport", "CalibrationBridge", _
            CStr(keys(keyIndex)), "__MISSING__")
    Next keyIndex
    saved = True

    ' 替身脚本：回显请求中的 Base64 设备编号；设备为 FAIL 时返回认证失败；
    ' 用户名为空时返回 CREDENTIAL_UNAVAILABLE（用于验证 VBA 未在缺凭据时启动进程）
    failDevice = modQueryAdapter.ToBase64Unicode("FAIL")
    Set fileSystem = CreateObject("Scripting.FileSystemObject")
    tempScript = fileSystem.BuildPath(fileSystem.GetSpecialFolder(2), _
        Replace(fileSystem.GetTempName, ".tmp", ".vbs"))
    callLog = tempScript & ".calls"
    Set output = fileSystem.CreateTextFile(tempScript, True, False)
    output.WriteLine "Option Explicit"
    output.WriteLine "Dim doc, d, u, status, dt, msg, fso"
    ' 每启动一次进程就追加一行，VBA 侧据此断言缺凭据时没有启动子进程
    output.WriteLine "Set fso = CreateObject(""Scripting.FileSystemObject"")"
    output.WriteLine "fso.OpenTextFile(""" & callLog & """, 8, True).WriteLine ""call"""
    output.WriteLine "Set doc = CreateObject(""MSXML2.DOMDocument.6.0"")"
    output.WriteLine "doc.async = False"
    output.WriteLine "doc.loadXML WScript.StdIn.ReadAll"
    output.WriteLine "d = doc.documentElement.selectSingleNode(""device"").text"
    output.WriteLine "u = doc.documentElement.selectSingleNode(""user"").text"
    output.WriteLine "status = ""QUERY_SUCCESS"": dt = ""2027-05-29"": msg = """""
    output.WriteLine "If d = """ & failDevice & """ Then status = ""QUERY_FAILED"": " & _
        "dt = """": msg = ""AUTH_REJECTED"""
    output.WriteLine "If u = """" Then status = ""QUERY_FAILED"": dt = """": " & _
        "msg = ""CREDENTIAL_UNAVAILABLE"""
    output.WriteLine "WScript.StdOut.Write ""<result><device>"" & d & ""</device><status>"" & " & _
        "status & ""</status><date>"" & dt & ""</date><message>"" & msg & " & _
        """</message></result>"""
    output.Close

    modCalibrationBridge.ConfigureCalibrationBridge tempScript, "localhost", 8081
    modQueryAdapter.EnableRealAdapters
    modDeviceExpiryRefresh.InitializeDeviceRefreshRound
    modQueryAdapter.OverrideRoundCredential "selftest", "selftest-secret"

    ' 1. 成功路径：含 XML 特殊字符的编号经 Base64 往返后仍与请求一致
    Set result = modQueryAdapter.QueryDeviceViaAdapter("001&002", Nothing)
    If CStr(result("Status")) <> modDeviceExpiryRefresh.QS_SUCCESS Then
        Err.Raise vbObjectError + 3512, , "真实进程调用没有返回成功状态：" & _
            CStr(result("ErrorMessage"))
    End If
    If CDate(result("ValidDate")) <> DateSerial(2027, 5, 29) Then
        Err.Raise vbObjectError + 3513, , "进程返回日期解析失败。"
    End If

    ' 2. 非 ASCII 编号经标准输入/输出往返不被系统代码页破坏
    Set result = modQueryAdapter.QueryDeviceViaAdapter( _
        ChrW$(&H8BBE) & ChrW$(&H5907) & ChrW$(&H7532) & "-1", Nothing)
    If CStr(result("Status")) <> modDeviceExpiryRefresh.QS_SUCCESS Then
        Err.Raise vbObjectError + 3516, , "非 ASCII 设备编号往返失败：" & _
            CStr(result("ErrorMessage"))
    End If

    ' 3. 桥接返回的失败状态原样保留
    Set result = modQueryAdapter.QueryDeviceViaAdapter("FAIL", Nothing)
    If CStr(result("Status")) <> modDeviceExpiryRefresh.QS_QUERY_FAILED Or _
       CStr(result("ErrorCode")) <> "AUTH_REJECTED" Then
        Err.Raise vbObjectError + 3514, , "进程认证失败未保留失败状态。"
    End If

    ' 4. 凭据不可用时 VBA 直接返回 CREDENTIAL_UNAVAILABLE，不启动子进程。
    '    判定只认稳定错误码 ErrorCode；展示文案可以追加操作提示，不参与断言。
    modQueryAdapter.OverrideRoundCredential vbNullString, vbNullString
    callsBefore = BridgeCallCount(fileSystem, callLog)
    Set result = modQueryAdapter.QueryDeviceViaAdapter("001", Nothing)
    If CStr(result("Status")) <> modDeviceExpiryRefresh.QS_QUERY_FAILED Or _
       CStr(result("ErrorCode")) <> "CREDENTIAL_UNAVAILABLE" Then
        Err.Raise vbObjectError + 3517, , "缺少凭据时未返回 CREDENTIAL_UNAVAILABLE 错误码：" & _
            CStr(result("Status")) & "/" & CStr(result("ErrorCode"))
    End If
    If BridgeCallCount(fileSystem, callLog) <> callsBefore Then
        Err.Raise vbObjectError + 3518, , "缺少凭据时不得启动桥接子进程。"
    End If
    If Len(CStr(result("ErrorMessage"))) = 0 Then
        Err.Raise vbObjectError + 3519, , "缺少凭据时必须给出可照做的操作提示。"
    End If

    ' 5. 预算耗尽后不再发起查询
    modQueryAdapter.OverrideRoundCredential "selftest", "selftest-secret"
    modQueryAdapter.StartRoundBudget 0
    callsBefore = BridgeCallCount(fileSystem, callLog)
    Set result = modQueryAdapter.QueryDeviceViaAdapter("001", Nothing)
    If CStr(result("Status")) <> modDeviceExpiryRefresh.QS_QUERY_FAILED Or _
       CStr(result("ErrorCode")) <> "ROUND_TIMEOUT" Then
        Err.Raise vbObjectError + 3515, , "预算耗尽后未返回 ROUND_TIMEOUT 错误码：" & _
            CStr(result("Status")) & "/" & CStr(result("ErrorCode"))
    End If
    If BridgeCallCount(fileSystem, callLog) <> callsBefore Then
        Err.Raise vbObjectError + 3520, , "预算耗尽后不得启动桥接子进程。"
    End If
    RunCalibrationBridgeProcessSelfTests = "PASS"
    GoTo Cleanup

Failed:
    failureText = CStr(Err.Number) & " - " & Err.Description
    RunCalibrationBridgeProcessSelfTests = "FAIL: " & failureText
Cleanup:
    On Error Resume Next
    If Not output Is Nothing Then output.Close
    If tempScript <> vbNullString Then fileSystem.DeleteFile tempScript
    If callLog <> vbNullString Then fileSystem.DeleteFile callLog
    If saved Then
        For keyIndex = 0 To 2
            If oldValues(keyIndex) = "__MISSING__" Then
                DeleteSetting "EmissionReport", "CalibrationBridge", CStr(keys(keyIndex))
            Else
                SaveSetting "EmissionReport", "CalibrationBridge", _
                    CStr(keys(keyIndex)), oldValues(keyIndex)
            End If
        Next keyIndex
    End If
    modQueryAdapter.ClearCredentialCache
    modQueryAdapter.EnableRealAdapters
    modDeviceExpiryRefresh.InitializeDeviceRefreshRound
    On Error GoTo 0
End Function

' 替身脚本每启动一次就追加一行；文件不存在即从未启动过进程
Private Function BridgeCallCount( _
    ByVal fileSystem As Object, _
    ByVal logPath As String) As Long

    Dim stream As Object
    Dim content As String

    If logPath = vbNullString Then Exit Function
    If Not fileSystem.FileExists(logPath) Then Exit Function

    Set stream = fileSystem.OpenTextFile(logPath, 1)
    content = stream.ReadAll
    stream.Close
    If Len(content) = 0 Then Exit Function

    BridgeCallCount = UBound(Split(Replace(content, vbCrLf, vbLf), vbLf))
End Function
