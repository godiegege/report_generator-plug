Attribute VB_Name = "modCalibrationBridge"
Option Explicit
Option Private Module

'==========================================================================
' 生产查询桥接（VBScript 版）
'
' 调用工作簿旁的 calibration_bridge\bridge.vbs，由 Windows 脚本宿主 cscript 执行，
' 不再依赖 Python 运行环境。
'
' 凭据由 modQueryAdapter 每轮从 Windows 凭据管理器读取一次（运行时缓存），
' 与设备编号一起以 UTF-16LE Base64 编码经标准输入传给桥接进程；
' 命令行上只有经过校验的脚本宿主与脚本路径，不出现设备、账号或密码。
' 桥接进程完成登录、固定参数化只读查询和二进制解码，标准输出只返回
' 设备编号（Base64）、状态、有效期和错误代码；会话 Cookie 与 apicode 随进程退出释放。
'==========================================================================

Private Const SETTINGS_APP As String = "EmissionReport"
Private Const SETTINGS_SECTION As String = "CalibrationBridge"
Private Const DEFAULT_HOST As String = "192.168.133.24"
Private Const DEFAULT_PORT As String = "8081"
Private Const PROBE_BUDGET_MS As Long = 8000

' RunBridgeProcess 的内部返回码（真实进程退出码为 0 或正数）
Private Const BRIDGE_LAUNCH_FAILED As Long = -1
Private Const BRIDGE_NOT_READY As Long = -2
Private Const BRIDGE_TIMED_OUT As Long = -3

' 脚本路径和服务地址保存到当前用户注册表，不随工作簿传播；不保存任何凭据。
Public Sub ConfigureCalibrationBridge( _
    ByVal scriptPath As String, ByVal host As String, Optional ByVal port As Long = 8081)

    If Not CreateObject("Scripting.FileSystemObject").FileExists(scriptPath) Then
        Err.Raise vbObjectError + 3510, , "查询脚本路径不存在。"
    End If
    If host = vbNullString Or port < 1 Or port > 65535 Then
        Err.Raise vbObjectError + 3511, , "计量服务器地址或端口无效。"
    End If
    SaveSetting SETTINGS_APP, SETTINGS_SECTION, "Script", scriptPath
    SaveSetting SETTINGS_APP, SETTINGS_SECTION, "Host", host
    SaveSetting SETTINGS_APP, SETTINGS_SECTION, "Port", CStr(port)
    ' 清理 Python 版遗留的解释器路径配置
    On Error Resume Next
    DeleteSetting SETTINGS_APP, SETTINGS_SECTION, "Python"
    On Error GoTo 0
End Sub

' 当前生效的脚本路径（默认工作簿旁的 calibration_bridge\bridge.vbs）
Public Function GetCalibrationBridgeScriptPath() As String
    GetCalibrationBridgeScriptPath = GetSetting(SETTINGS_APP, SETTINGS_SECTION, "Script", _
        ThisWorkbook.Path & "\calibration_bridge\bridge.vbs")
End Function

' 桥接程序与脚本宿主是否就绪
Public Function IsCalibrationBridgeReady() As Boolean
    Dim fileSystem As Object
    Set fileSystem = CreateObject("Scripting.FileSystemObject")
    IsCalibrationBridgeReady = fileSystem.FileExists(ScriptHostPath()) And _
        fileSystem.FileExists(GetCalibrationBridgeScriptPath())
End Function

' 生产查询入口：返回 modDeviceExpiryRefresh.CreateQueryResult 格式的结果
Public Function QueryDevice(ByVal deviceNumber As String) As Object
    Dim credential As Object
    Dim response As Object
    Dim remainingMs As Long
    Dim exitCode As Long
    Dim stdOutText As String
    Dim stdErrText As String
    Dim status As String
    Dim expiryText As String
    Dim expiryDate As Date
    Dim message As String
    Dim parts As Variant

    On Error GoTo Failed
    If Not IsCalibrationBridgeReady() Then
        Set QueryDevice = modDeviceExpiryRefresh.CreateQueryResult( _
            deviceNumber, modDeviceExpiryRefresh.QS_ADAPTER_NOT_READY, , False, _
            "请安装并配置本机计量查询脚本（calibration_bridge\bridge.vbs）。", _
            "BRIDGE_NOT_READY")
        Exit Function
    End If

    ' 凭据每轮只读取一次；缺失时不启动子进程
    Set credential = modQueryAdapter.GetQueryCredential()
    If credential Is Nothing Then GoTo CredentialUnavailable
    If Len(CStr(credential("UserName"))) = 0 Or Len(CStr(credential("Password"))) = 0 Then
        GoTo CredentialUnavailable
    End If

    remainingMs = modQueryAdapter.GetRoundRemainingMs()
    If remainingMs <= 0 Then GoTo TimedOut

    exitCode = RunBridgeProcess( _
        BuildRequestXml("query", deviceNumber, CStr(credential("UserName")), _
            CStr(credential("Password")), remainingMs), _
        remainingMs, stdOutText, stdErrText)
    Set credential = Nothing
    If exitCode = BRIDGE_TIMED_OUT Then GoTo TimedOut
    If exitCode <> 0 Then GoTo Failed

    Set response = ParseResultXml(stdOutText)
    If response Is Nothing Then GoTo Failed
    If modQueryAdapter.FromBase64Unicode(NodeText(response, "device")) <> deviceNumber Then
        GoTo Failed
    End If
    status = NodeText(response, "status")
    message = NodeText(response, "message")
    Select Case status
        Case modDeviceExpiryRefresh.QS_SUCCESS
            expiryText = NodeText(response, "date")
            parts = Split(expiryText, "-")
            If UBound(parts) <> 2 Then GoTo Failed
            expiryDate = DateSerial(CInt(parts(0)), CInt(parts(1)), CInt(parts(2)))
            If Format$(expiryDate, "yyyy-mm-dd") <> expiryText Then GoTo Failed
            Set QueryDevice = modDeviceExpiryRefresh.CreateQueryResult( _
                deviceNumber, status, expiryDate, True)
        Case modDeviceExpiryRefresh.QS_NOT_FOUND, modDeviceExpiryRefresh.QS_MULTIPLE, _
             modDeviceExpiryRefresh.QS_NO_VALID_DATE, modDeviceExpiryRefresh.QS_QUERY_FAILED
            ' 桥接回传的 message 本身就是协议错误码，同时作为错误码和展示文案
            Set QueryDevice = modDeviceExpiryRefresh.CreateQueryResult( _
                deviceNumber, status, , False, message, message)
        Case Else
            GoTo Failed
    End Select
    Exit Function

CredentialUnavailable:
    ' 程序判定只看 ErrorCode 字段；展示文案在错误码之外补上操作员能照做的提示。
    ' 只带路径和凭据目标名，不带账号和密码。
    Set QueryDevice = modDeviceExpiryRefresh.CreateQueryResult( _
        deviceNumber, modDeviceExpiryRefresh.QS_QUERY_FAILED, , False, _
        "CREDENTIAL_UNAVAILABLE 未读到查询账号，请导入 modQueryCredentialLocal 模块，" & _
        "或填写 " & modQueryAdapter.GetSharedCredentialPath() & _
        "，或配置 Windows 凭据管理器的 EmissionReport_DeviceQuery", _
        "CREDENTIAL_UNAVAILABLE")
    Exit Function
TimedOut:
    Set QueryDevice = modDeviceExpiryRefresh.CreateQueryResult( _
        deviceNumber, modDeviceExpiryRefresh.QS_QUERY_FAILED, , False, _
        "ROUND_TIMEOUT", "ROUND_TIMEOUT")
    Exit Function
Failed:
    Set QueryDevice = modDeviceExpiryRefresh.CreateQueryResult( _
        deviceNumber, modDeviceExpiryRefresh.QS_QUERY_FAILED, , False, _
        BridgeFailureMessage(stdErrText), "BRIDGE_FAILED")
End Function

' 连接检查（不需要凭据）：返回 "REACHABLE HTTP_404" 一类的状态与代码文本
Public Function ProbeCalibrationService() As String
    Dim host As String
    Dim port As String
    Dim exitCode As Long
    Dim stdOutText As String
    Dim stdErrText As String
    Dim response As Object

    On Error GoTo Failed
    If Not IsCalibrationBridgeReady() Then
        ProbeCalibrationService = "BRIDGE_NOT_READY"
        Exit Function
    End If
    modQueryAdapter.StartRoundBudget PROBE_BUDGET_MS
    exitCode = RunBridgeProcess( _
        BuildRequestXml("probe", vbNullString, vbNullString, vbNullString, PROBE_BUDGET_MS), _
        PROBE_BUDGET_MS, stdOutText, stdErrText)
    If exitCode = BRIDGE_TIMED_OUT Then
        ProbeCalibrationService = "QUERY_FAILED ROUND_TIMEOUT"
        Exit Function
    End If
    If exitCode <> 0 Then GoTo Failed
    Set response = ParseResultXml(stdOutText)
    If response Is Nothing Then GoTo Failed
    ProbeCalibrationService = Trim$(NodeText(response, "status") & " " & NodeText(response, "message"))
    Exit Function

Failed:
    ProbeCalibrationService = "QUERY_FAILED " & BridgeFailureMessage(stdErrText)
End Function

' ---- 内部辅助 ----

Private Function ScriptHostPath() As String
    ScriptHostPath = Environ$("SystemRoot") & "\System32\cscript.exe"
End Function

' 请求 XML：device/user/password 为 UTF-16LE Base64，其余为 ASCII，整体不含非 ASCII 字符
Private Function BuildRequestXml( _
    ByVal operation As String, ByVal deviceNumber As String, _
    ByVal userName As String, ByVal password As String, ByVal budgetMs As Long) As String

    Dim request As Object
    Set request = CreateObject("MSXML2.DOMDocument.6.0")
    request.appendChild request.createElement("request")
    AppendValue request, "device", modQueryAdapter.ToBase64Unicode(deviceNumber)
    AppendValue request, "user", modQueryAdapter.ToBase64Unicode(userName)
    AppendValue request, "password", modQueryAdapter.ToBase64Unicode(password)
    AppendValue request, "host", GetSetting(SETTINGS_APP, SETTINGS_SECTION, "Host", DEFAULT_HOST)
    AppendValue request, "port", GetSetting(SETTINGS_APP, SETTINGS_SECTION, "Port", DEFAULT_PORT)
    AppendValue request, "budget_ms", CStr(budgetMs)
    AppendValue request, "operation", operation
    BuildRequestXml = request.XML
End Function

' 启动 cscript 执行桥接脚本；请求经标准输入传入，超出整轮预算时终止子进程
' 返回真实退出码，或 BRIDGE_* 负数内部码
Private Function RunBridgeProcess( _
    ByVal stdInText As String, ByVal budgetMs As Long, _
    ByRef stdOutText As String, ByRef stdErrText As String) As Long

    Dim hostPath As String
    Dim scriptPath As String
    Dim process As Object
    Dim hostTimeoutSec As Long

    stdOutText = vbNullString
    stdErrText = vbNullString
    RunBridgeProcess = BRIDGE_LAUNCH_FAILED
    On Error GoTo LaunchFailed

    hostPath = ScriptHostPath()
    scriptPath = GetCalibrationBridgeScriptPath()
    If Not IsCalibrationBridgeReady() Then
        RunBridgeProcess = BRIDGE_NOT_READY
        Exit Function
    End If
    If InStr(scriptPath, Chr$(34)) > 0 Then Exit Function

    ' //T 作为脚本宿主自身的兜底超时，防止 Excel 异常退出后子进程残留
    hostTimeoutSec = budgetMs \ 1000 + 5
    Set process = CreateObject("WScript.Shell").Exec( _
        Chr$(34) & hostPath & Chr$(34) & " //NoLogo //E:VBScript //T:" & CStr(hostTimeoutSec) & _
        " " & Chr$(34) & scriptPath & Chr$(34))
    process.StdIn.Write stdInText
    process.StdIn.Close
    Do While process.Status = 0
        DoEvents
        If modQueryAdapter.IsRoundBudgetExpired() Then
            process.Terminate
            RunBridgeProcess = BRIDGE_TIMED_OUT
            Exit Function
        End If
    Loop
    stdOutText = process.StdOut.ReadAll
    stdErrText = process.StdErr.ReadAll
    RunBridgeProcess = process.exitCode
    Exit Function

LaunchFailed:
    On Error Resume Next
    If Not process Is Nothing Then
        If process.Status = 0 Then process.Terminate
    End If
    On Error GoTo 0
    RunBridgeProcess = BRIDGE_LAUNCH_FAILED
End Function

' 解析桥接输出；格式不符返回 Nothing
Private Function ParseResultXml(ByVal xmlText As String) As Object
    Dim response As Object
    Set response = CreateObject("MSXML2.DOMDocument.6.0")
    response.async = False
    response.validateOnParse = False
    response.resolveExternals = False
    response.setProperty "ProhibitDTD", True
    If Not response.LoadXML(xmlText) Then Exit Function
    If response.documentElement Is Nothing Then Exit Function
    If response.documentElement.nodeName <> "result" Then Exit Function
    Set ParseResultXml = response
End Function

' 缺少节点时抛错，由调用方的错误处理归为 BRIDGE_FAILED
Private Function NodeText(ByVal response As Object, ByVal name As String) As String
    NodeText = response.SelectSingleNode("/result/" & name).Text
End Function

' 失败消息只附带脚本宿主 stderr 的第一行（脚本错误位置），不含业务数据
Private Function BridgeFailureMessage(ByVal stdErrText As String) As String
    Dim firstLine As String
    firstLine = Trim$(Replace(Split(stdErrText & vbLf, vbLf)(0), vbCr, vbNullString))
    If Len(firstLine) = 0 Then
        BridgeFailureMessage = "BRIDGE_FAILED"
    Else
        BridgeFailureMessage = "BRIDGE_FAILED: " & Left$(firstLine, 200)
    End If
End Function

Private Sub AppendValue(ByVal document As Object, ByVal key As String, ByVal value As String)
    Dim element As Object
    Set element = document.createElement(key)
    element.Text = value
    document.documentElement.appendChild element
End Sub
