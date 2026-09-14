Attribute VB_Name = "modCalibrationBridgeSelfTest"
Option Explicit

' 真实子进程调用自测：只使用临时 VBScript 替身，不访问网络，不读写真实账号密码。
' 测试结束恢复本机脚本路径配置、删除临时脚本、清除自测凭据覆盖。
Public Function RunCalibrationBridgeProcessSelfTests() As String
    Dim keys As Variant
    Dim oldValues As Variant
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
    oldValues = Array("__MISSING__", "__MISSING__", "__MISSING__")
    For keyIndex = 0 To 2
        oldValues(keyIndex) = GetSetting("EmissionReport", "CalibrationBridge", _
            CStr(keys(keyIndex)), "__MISSING__")
    Next keyIndex
    saved = True

    ' 替身脚本：回显请求中的 Base64 设备编号；设备为 FAIL 时返回认证失败；
    ' 用户名为空时返回 CREDENTIAL_UNAVAILABLE（用于验证 VBA 未在缺凭据时启动进程）；
    ' 接入账号缺失或与业务账号相同时返回 BOOTSTRAP_NOT_SEPARATE，
    ' 据此断言握手凭据没有退回业务账号
    failDevice = modQueryAdapter.ToBase64Unicode("FAIL")
    Set fileSystem = CreateObject("Scripting.FileSystemObject")
    tempScript = fileSystem.BuildPath(fileSystem.GetSpecialFolder(2), _
        Replace(fileSystem.GetTempName, ".tmp", ".vbs"))
    callLog = tempScript & ".calls"
    Set output = fileSystem.CreateTextFile(tempScript, True, False)
    output.WriteLine "Option Explicit"
    output.WriteLine "Dim doc, d, u, b, node, status, dt, msg, fso"
    ' 每启动一次进程就追加一行，VBA 侧据此断言缺凭据时没有启动子进程
    output.WriteLine "Set fso = CreateObject(""Scripting.FileSystemObject"")"
    output.WriteLine "fso.OpenTextFile(""" & callLog & """, 8, True).WriteLine ""call"""
    output.WriteLine "Set doc = CreateObject(""MSXML2.DOMDocument.6.0"")"
    output.WriteLine "doc.async = False"
    output.WriteLine "doc.loadXML WScript.StdIn.ReadAll"
    output.WriteLine "d = doc.documentElement.selectSingleNode(""device"").text"
    output.WriteLine "u = doc.documentElement.selectSingleNode(""user"").text"
    output.WriteLine "Set node = doc.documentElement.selectSingleNode(""bootstrap_user"")"
    output.WriteLine "If node Is Nothing Then b = """" Else b = node.text"
    output.WriteLine "status = ""QUERY_SUCCESS"": dt = ""2027-05-29"": msg = """""
    output.WriteLine "If b = """" Or b = u Then status = ""QUERY_FAILED"": " & _
        "dt = """": msg = ""BOOTSTRAP_NOT_SEPARATE"""
    output.WriteLine "If d = """ & failDevice & """ Then status = ""QUERY_FAILED"": " & _
        "dt = """": msg = ""AUTH_REJECTED"""
    output.WriteLine "If u = """" Then status = ""QUERY_FAILED"": dt = """": " & _
        "msg = ""CREDENTIAL_UNAVAILABLE"""
    output.WriteLine "WScript.StdOut.Write ""<result><device>"" & d & ""</device><status>"" & " & _
        "status & ""</status><date>"" & dt & ""</date><message>"" & msg & " & _
        """</message><padding>"" & String(8192, ""x"") & ""</padding></result>"""
    output.Close

    modCalibrationBridge.ConfigureCalibrationBridge tempScript, "localhost", 8081
    modQueryAdapter.EnableRealAdapters
    modDeviceExpiryRefresh.InitializeDeviceRefreshRound
    modQueryAdapter.OverrideRoundCredential "selftest", "selftest-secret"
    modQueryAdapter.OverrideRoundBootstrapCredential "selftest-boot", "selftest-boot-secret"

    ' 1. 成功路径：含 XML 特殊字符的编号经 Base64 往返后仍与请求一致
    '    替身脚本同时确认请求里的接入账号与业务账号不是同一个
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
        Err.Raise vbObjectError + 3514, , "进程认证失败未保留失败状态：" & _
            CStr(result("Status")) & "/" & CStr(result("ErrorCode")) & "/" & _
            CStr(result("ErrorMessage"))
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

    ' 5. 缺少接入账号时 VBA 直接返回 BOOTSTRAP_CREDENTIAL_UNAVAILABLE，不启动子进程
    modQueryAdapter.OverrideRoundCredential "selftest", "selftest-secret"
    modQueryAdapter.OverrideRoundBootstrapCredential vbNullString, vbNullString
    callsBefore = BridgeCallCount(fileSystem, callLog)
    Set result = modQueryAdapter.QueryDeviceViaAdapter("001", Nothing)
    If CStr(result("Status")) <> modDeviceExpiryRefresh.QS_QUERY_FAILED Or _
       CStr(result("ErrorCode")) <> "BOOTSTRAP_CREDENTIAL_UNAVAILABLE" Then
        Err.Raise vbObjectError + 3521, , "缺少接入账号时未返回 BOOTSTRAP_CREDENTIAL_UNAVAILABLE 错误码：" & _
            CStr(result("Status")) & "/" & CStr(result("ErrorCode"))
    End If
    If BridgeCallCount(fileSystem, callLog) <> callsBefore Then
        Err.Raise vbObjectError + 3522, , "缺少接入账号时不得启动桥接子进程。"
    End If
    If Len(CStr(result("ErrorMessage"))) = 0 Then
        Err.Raise vbObjectError + 3523, , "缺少接入账号时必须给出可照做的操作提示。"
    End If

    ' 6. 预算耗尽后不再发起查询
    modQueryAdapter.OverrideRoundBootstrapCredential "selftest-boot", "selftest-boot-secret"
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

    ' 7. 启动失败重试的触发条件
    '    实测子进程偶发以 0xC0000142（DLL 初始化失败）退出，脚本一行没执行、
    '    标准输出和标准错误都是空的；这种情况必须重试，其余情况一律不许重试，
    '    否则会把已经发出去的查询再发一遍。
    If Not modCalibrationBridge.IsProcessStartupFailureForSelfTest( _
        &HC0000142, vbNullString, vbNullString) Then
        Err.Raise vbObjectError + 3524, , "无任何输出的 0xC0000142 必须判定为启动失败。"
    End If
    If modCalibrationBridge.IsProcessStartupFailureForSelfTest( _
        &HC0000142, "<result/>", vbNullString) Then
        Err.Raise vbObjectError + 3525, , "脚本已经有标准输出时不得判定为启动失败。"
    End If
    If modCalibrationBridge.IsProcessStartupFailureForSelfTest( _
        &HC0000142, vbNullString, "script error") Then
        Err.Raise vbObjectError + 3526, , "脚本已经有标准错误时不得判定为启动失败。"
    End If
    If modCalibrationBridge.IsProcessStartupFailureForSelfTest( _
        -3, vbNullString, vbNullString) Then
        Err.Raise vbObjectError + 3527, , "整轮超时是确定结果，不得触发重试。"
    End If
    If modCalibrationBridge.IsProcessStartupFailureForSelfTest( _
        -2, vbNullString, vbNullString) Then
        Err.Raise vbObjectError + 3528, , "桥接未就绪是确定结果，不得触发重试。"
    End If
    If modCalibrationBridge.IsProcessStartupFailureForSelfTest( _
        1, vbNullString, vbNullString) Then
        Err.Raise vbObjectError + 3529, , "脚本正常报错退出不得触发重试。"
    End If

    RunCalibrationBridgeProcessSelfTests = "PASS"
    GoTo Cleanup

Failed:
    failureText = CStr(Err.Number) & " - " & Err.Description
    RunCalibrationBridgeProcessSelfTests = "FAIL: " & failureText
Cleanup:
    ' 同上：清理放进独立过程，失败路径上的清理错误不会升级成模态对话框
    SafeCloseTextStream output
    SafeDeleteFile tempScript
    SafeDeleteFile callLog
    If saved Then RestoreBridgeSettings keys, oldValues
    SafeResetAdapters
End Function

Private Sub SafeResetAdapters()
    On Error Resume Next
    modQueryAdapter.ClearCredentialCache
    modQueryAdapter.EnableRealAdapters
    modDeviceExpiryRefresh.InitializeDeviceRefreshRound
    On Error GoTo 0
End Sub

' 内嵌桥接脚本自测：验证 Base64 完整性、释放结果、真实可执行性和解析优先级。
' 不访问网络，不读写真实凭据；用无效标准输入让脚本走本地 CONFIG_INVALID 分支。
Public Function RunEmbeddedBridgeScriptSelfTests() As String
    Dim keys As Variant
    Dim oldValues As Variant
    Dim keyIndex As Long
    Dim saved As Boolean
    Dim fileSystem As Object
    Dim decoder As Object
    Dim decodedBytes As Long
    Dim scriptPath As String
    Dim recoveredPath As String
    Dim placeholderPath As String
    Dim placeholderFile As Object
    Dim shell As Object
    Dim process As Object
    Dim stdOutText As String
    Dim failureText As String

    On Error GoTo Failed

    keys = Array("Script", "Host", "Port")
    oldValues = Array("__MISSING__", "__MISSING__", "__MISSING__")
    For keyIndex = 0 To 2
        oldValues(keyIndex) = GetSetting("EmissionReport", "CalibrationBridge", _
            CStr(keys(keyIndex)), "__MISSING__")
    Next keyIndex
    saved = True

    ' 1. 内嵌 Base64 解码后的字节数与生成脚本声明的一致
    Set decoder = CreateObject("MSXML2.DOMDocument.6.0").createElement("b")
    decoder.dataType = "bin.base64"
    decoder.Text = modCalibrationBridgeScript.BridgeScriptBase64()
    decodedBytes = UBound(decoder.nodeTypedValue) - LBound(decoder.nodeTypedValue) + 1
    If decodedBytes <> modCalibrationBridgeScript.BRIDGE_SCRIPT_BYTES Then
        Err.Raise vbObjectError + 3530, , _
            "内嵌脚本字节数不符，请重新运行 tools/build_bridge_script_module.py：" & _
            CStr(decodedBytes) & " / " & CStr(modCalibrationBridgeScript.BRIDGE_SCRIPT_BYTES)
    End If

    ' 2. 强制写出内嵌副本，不受部署目录或既有缓存影响。
    SafeDeleteBridgeSetting "Script"
    Set fileSystem = CreateObject("Scripting.FileSystemObject")
    scriptPath = modCalibrationBridge.MaterializeEmbeddedBridgeScriptForSelfTest()
    If StrComp(scriptPath, Environ$("LOCALAPPDATA") & _
        "\EmissionReport\bridge\" & _
        Left$(modCalibrationBridgeScript.BRIDGE_SCRIPT_SHA1, 16) & "\bridge.vbs", _
        vbTextCompare) <> 0 Then
        Err.Raise vbObjectError + 3537, , "自测未使用内嵌缓存目录。"
    End If
    If Len(scriptPath) = 0 Then
        Err.Raise vbObjectError + 3531, , "内嵌脚本释放失败，未得到可用脚本路径。"
    End If
    If Not fileSystem.FileExists(scriptPath) Then
        Err.Raise vbObjectError + 3532, , "释放后的脚本文件不存在：" & scriptPath
    End If
    If FileLen(scriptPath) <> modCalibrationBridgeScript.BRIDGE_SCRIPT_BYTES Then
        Err.Raise vbObjectError + 3533, , "释放后的脚本字节数不符：" & CStr(FileLen(scriptPath))
    End If

    ' 3. 释放出来的脚本必须能被 cscript 真正执行：
    '    空标准输入会走 CONFIG_INVALID 分支，全程不联网
    Set shell = CreateObject("WScript.Shell")
    Set process = shell.Exec(Chr$(34) & Environ$("SystemRoot") & _
        "\System32\cscript.exe" & Chr$(34) & " //NoLogo //E:VBScript //T:20 " & _
        Chr$(34) & scriptPath & Chr$(34))
    process.StdIn.Close
    ' 直接读到流结束：子进程退出即返回，不做 Status 轮询，
    ' 脚本自身卡住时由 cscript 的 //T:20 兜底结束，等待始终有上界。
    stdOutText = process.StdOut.ReadAll
    If InStr(1, stdOutText, "<result>", vbTextCompare) = 0 Or _
       InStr(1, stdOutText, "CONFIG_INVALID", vbTextCompare) = 0 Then
        Err.Raise vbObjectError + 3534, , _
            "释放出的脚本未能正常执行，标准输出：" & Left$(stdOutText, 200)
    End If

    ' 4. 已部署副本优先于内嵌副本：配置一个占位脚本后必须解析到它
    placeholderPath = fileSystem.BuildPath(fileSystem.GetSpecialFolder(2), _
        Replace(fileSystem.GetTempName, ".tmp", ".vbs"))
    Set placeholderFile = fileSystem.CreateTextFile(placeholderPath, True, False)
    placeholderFile.WriteLine "' placeholder"
    placeholderFile.Close
    Set placeholderFile = Nothing

    modCalibrationBridge.ConfigureCalibrationBridge placeholderPath, "localhost", 8081
    If StrComp(modCalibrationBridge.ResolveBridgeScriptPath(), placeholderPath, _
        vbTextCompare) <> 0 Then

        Err.Raise vbObjectError + 3535, , "已配置路径未优先于内嵌副本。"
    End If

    ' 5. 共享凭据文件不得跟到内嵌释放目录：否则共享盘上配好的账号会静默失效
    SafeDeleteBridgeSetting "Script"
    If InStr(1, modQueryAdapter.GetSharedCredentialPath(), _
        Environ$("LOCALAPPDATA") & "\EmissionReport\bridge\", vbTextCompare) > 0 Then

        Err.Raise vbObjectError + 3536, , "共享凭据文件被指到了内嵌脚本释放目录。"
    End If

    ' 6. 缓存失效回归：缓存文件被清理后必须重新释放，不能返回已不存在的旧路径
    scriptPath = modCalibrationBridge.MaterializeEmbeddedBridgeScriptForSelfTest()
    If Len(scriptPath) = 0 Then
        Err.Raise vbObjectError + 3538, , "缓存失效回归准备失败，未得到内嵌脚本路径。"
    End If
    fileSystem.DeleteFile scriptPath
    recoveredPath = _
        modCalibrationBridge.MaterializeEmbeddedBridgeScriptCachedForSelfTest()
    If Len(recoveredPath) = 0 Then
        Err.Raise vbObjectError + 3539, , "缓存文件被清理后未能重新释放内嵌脚本。"
    End If
    If Not fileSystem.FileExists(recoveredPath) Then
        Err.Raise vbObjectError + 3542, , "缓存失效后仍返回不存在的脚本路径：" & _
            recoveredPath
    End If
    If FileLen(recoveredPath) <> modCalibrationBridgeScript.BRIDGE_SCRIPT_BYTES Then
        Err.Raise vbObjectError + 3543, , "重新释放后的脚本字节数不符：" & _
            CStr(FileLen(recoveredPath))
    End If

    RunEmbeddedBridgeScriptSelfTests = "PASS"
    GoTo Cleanup

Failed:
    failureText = CStr(Err.Number) & " - " & Err.Description
    RunEmbeddedBridgeScriptSelfTests = "FAIL: " & failureText
Cleanup:
    ' 清理动作全部放进独立过程：错误处理器处于活动状态时，
    ' 本过程内的 On Error Resume Next 不生效，清理出错会变成无人应答的模态对话框。
    SafeCloseTextStream placeholderFile
    SafeDeleteFile placeholderPath
    If saved Then RestoreBridgeSettings keys, oldValues
End Function

' DeleteSetting 在键或节不存在时抛运行时错误 5，这里按"不存在即已删除"处理
Private Sub SafeDeleteBridgeSetting(ByVal keyName As String)
    On Error Resume Next
    DeleteSetting "EmissionReport", "CalibrationBridge", keyName
    On Error GoTo 0
End Sub

Private Sub SafeDeleteFile(ByVal filePath As String)
    If Len(filePath) = 0 Then Exit Sub
    On Error Resume Next
    CreateObject("Scripting.FileSystemObject").DeleteFile filePath
    On Error GoTo 0
End Sub

Private Sub SafeCloseTextStream(ByVal textStream As Object)
    If textStream Is Nothing Then Exit Sub
    On Error Resume Next
    textStream.Close
    On Error GoTo 0
End Sub

' 恢复测试前的注册表配置；缺失项按"删除"恢复，删除本身不得再抛错
Private Sub RestoreBridgeSettings(ByVal keys As Variant, ByVal oldValues As Variant)
    Dim keyIndex As Long

    For keyIndex = 0 To 2
        If CStr(oldValues(keyIndex)) = "__MISSING__" Then
            SafeDeleteBridgeSetting CStr(keys(keyIndex))
        Else
            On Error Resume Next
            SaveSetting "EmissionReport", "CalibrationBridge", _
                CStr(keys(keyIndex)), CStr(oldValues(keyIndex))
            On Error GoTo 0
        End If
    Next keyIndex
End Sub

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
