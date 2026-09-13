Attribute VB_Name = "modCalibrationBridge"
Option Explicit
Option Private Module

'==========================================================================
' 生产查询桥接（VBScript 版）
'
' 由 Windows 脚本宿主 cscript 执行桥接脚本，不依赖 Python 运行环境。
'
' 脚本按三级解析，前者不存在才用后者：
'   1) ConfigureCalibrationBridge 写入当前用户注册表的显式路径（IT 统一部署用）
'   2) 工作簿旁的 calibration_bridge\bridge.vbs
'   3) modCalibrationBridgeScript 中的内嵌副本，首次使用时释放到
'      %LOCALAPPDATA%\EmissionReport\bridge\<脚本SHA-1前16位>\bridge.vbs
' 因此工作簿可以单独复制到任何目录使用，不必带着 calibration_bridge 文件夹。
' 共享凭据文件 credential.ini 只在"已部署目录"里找，不跟随内嵌释放目录。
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

' 内嵌脚本释放目录（%LOCALAPPDATA% 下），按脚本 SHA-1 分目录，脚本一变就落到新目录
Private Const EMBEDDED_CACHE_RELATIVE As String = "\EmissionReport\bridge\"

' ADODB.Stream 常量（后期绑定，不引用类型库）
Private Const ADO_TYPE_BINARY As Long = 1
Private Const ADO_SAVE_OVERWRITE As Long = 2

' 本次 Excel 会话已释放并校验过的内嵌脚本路径，避免每台设备都重复写盘
Private mEmbeddedScriptPath As String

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

' 已部署脚本路径：注册表显式配置优先，其次工作簿旁的 calibration_bridge\bridge.vbs。
' 两者都不存在时返回空串——此时由内嵌副本兜底，本函数不做释放，保持无副作用。
Public Function GetCalibrationBridgeScriptPath() As String
    Dim fileSystem As Object
    Dim configuredPath As String
    Dim adjacentPath As String

    Set fileSystem = CreateObject("Scripting.FileSystemObject")

    configuredPath = GetSetting(SETTINGS_APP, SETTINGS_SECTION, "Script", vbNullString)
    If Len(configuredPath) > 0 Then
        If fileSystem.FileExists(configuredPath) Then
            GetCalibrationBridgeScriptPath = configuredPath
            Exit Function
        End If
    End If

    If Len(ThisWorkbook.Path) > 0 Then
        adjacentPath = ThisWorkbook.Path & "\calibration_bridge\bridge.vbs"
        If fileSystem.FileExists(adjacentPath) Then
            GetCalibrationBridgeScriptPath = adjacentPath
        End If
    End If
End Function

' 已部署的桥接目录（不含内嵌释放目录）。共享凭据文件 credential.ini 只在这里找：
' 内嵌副本释放到本机缓存目录，把凭据也跟过去会让共享盘部署的账号失效。
Public Function GetDeployedBridgeFolder() As String
    Dim deployedScript As String
    Dim separatorPos As Long

    deployedScript = GetCalibrationBridgeScriptPath()
    If Len(deployedScript) = 0 Then
        If Len(ThisWorkbook.Path) > 0 Then
            GetDeployedBridgeFolder = ThisWorkbook.Path & "\calibration_bridge\"
        End If
        Exit Function
    End If

    separatorPos = InStrRev(deployedScript, "\")
    If separatorPos = 0 Then Exit Function
    GetDeployedBridgeFolder = Left$(deployedScript, separatorPos)
End Function

' 实际交给 cscript 的脚本路径：已部署副本优先，都没有时释放内嵌副本。
' 返回空串表示脚本不可用（内嵌释放也失败）。
Public Function ResolveBridgeScriptPath() As String
    Dim deployedScript As String

    deployedScript = GetCalibrationBridgeScriptPath()
    If Len(deployedScript) > 0 Then
        ResolveBridgeScriptPath = deployedScript
        Exit Function
    End If

    ResolveBridgeScriptPath = MaterializeEmbeddedBridgeScript()
End Function

' 当前脚本来源描述（诊断与设置界面用，不含任何凭据）。
' materializeIfNeeded = False 时不触发内嵌释放，只说明"将在首次查询时释放"，
' 避免每次打开工作流就往磁盘写一次脚本。
Public Function GetCalibrationBridgeSourceDescription( _
    Optional ByVal materializeIfNeeded As Boolean = True) As String

    Dim deployedScript As String
    Dim embeddedPath As String

    deployedScript = GetCalibrationBridgeScriptPath()
    If Len(deployedScript) > 0 Then
        If StrComp(deployedScript, _
            GetSetting(SETTINGS_APP, SETTINGS_SECTION, "Script", vbNullString), _
            vbTextCompare) = 0 Then

            GetCalibrationBridgeSourceDescription = "已配置路径（" & deployedScript & "）"
        Else
            GetCalibrationBridgeSourceDescription = "工作簿旁目录（" & deployedScript & "）"
        End If
        Exit Function
    End If

    ' 不允许释放时，缓存失效等同于还没释放：只说明将在首次查询时释放，不写盘
    If Not materializeIfNeeded Then
        If Not IsEmbeddedScriptFileUsable(mEmbeddedScriptPath) Then
            GetCalibrationBridgeSourceDescription = "内嵌副本（首次查询时释放到本机缓存目录）"
            Exit Function
        End If
    End If

    embeddedPath = MaterializeEmbeddedBridgeScript()
    If Len(embeddedPath) = 0 Then
        GetCalibrationBridgeSourceDescription = "不可用（内嵌脚本释放失败）"
    Else
        GetCalibrationBridgeSourceDescription = "内嵌副本（" & embeddedPath & "）"
    End If
End Function

' 桥接程序与脚本宿主是否就绪
Public Function IsCalibrationBridgeReady() As Boolean
    If Not CreateObject("Scripting.FileSystemObject").FileExists(ScriptHostPath()) Then
        Exit Function
    End If
    IsCalibrationBridgeReady = (Len(ResolveBridgeScriptPath()) > 0)
End Function

' 把内嵌脚本释放到 %LOCALAPPDATA%\EmissionReport\bridge\<sha1>\bridge.vbs。
' 目录名带脚本哈希，升级后自动落到新目录，不会复用旧副本；
' 同一会话只释放一次，字节数不符视为释放失败，不返回半截脚本；
' 复用前校验缓存文件，缓存被清理或截断时重新释放。
' 仅供自测：跳过部署副本和缓存，实际执行内嵌脚本写盘。
Public Function MaterializeEmbeddedBridgeScriptForSelfTest() As String
    MaterializeEmbeddedBridgeScriptForSelfTest = MaterializeEmbeddedBridgeScript(True)
End Function

' 仅供自测：走正常缓存分支，用于验证缓存失效后会重新释放。
Public Function MaterializeEmbeddedBridgeScriptCachedForSelfTest() As String
    MaterializeEmbeddedBridgeScriptCachedForSelfTest = MaterializeEmbeddedBridgeScript()
End Function

Private Function MaterializeEmbeddedBridgeScript( _
    Optional ByVal forceWrite As Boolean = False) As String
    Dim fileSystem As Object
    Dim folderPath As String
    Dim filePath As String
    Dim localAppData As String

    ' 会话缓存只在文件仍然有效时复用：缓存目录被清理后必须重新释放，
    ' 否则就绪检查通过但后续查询会一直失败
    If Not forceWrite And Len(mEmbeddedScriptPath) > 0 Then
        If IsEmbeddedScriptFileUsable(mEmbeddedScriptPath) Then
            MaterializeEmbeddedBridgeScript = mEmbeddedScriptPath
            Exit Function
        End If
        mEmbeddedScriptPath = vbNullString
    End If

    On Error GoTo MaterializeFailed

    localAppData = Environ$("LOCALAPPDATA")
    If Len(localAppData) = 0 Then Exit Function

    Set fileSystem = CreateObject("Scripting.FileSystemObject")
    folderPath = localAppData & EMBEDDED_CACHE_RELATIVE & _
        Left$(modCalibrationBridgeScript.BRIDGE_SCRIPT_SHA1, 16)
    EnsureFolderTree fileSystem, folderPath
    filePath = folderPath & "\bridge.vbs"

    ' 已释放且字节数一致就直接复用，不必每轮重写
    If Not forceWrite Then
        If IsEmbeddedScriptFileUsable(filePath) Then
            mEmbeddedScriptPath = filePath
            MaterializeEmbeddedBridgeScript = filePath
            Exit Function
        End If
    End If

    WriteEmbeddedScriptFile filePath

    If Not fileSystem.FileExists(filePath) Then GoTo MaterializeFailed
    If FileLen(filePath) <> modCalibrationBridgeScript.BRIDGE_SCRIPT_BYTES Then
        GoTo MaterializeFailed
    End If

    mEmbeddedScriptPath = filePath
    MaterializeEmbeddedBridgeScript = filePath
    Exit Function

MaterializeFailed:
    MaterializeEmbeddedBridgeScript = vbNullString
End Function

' 缓存副本是否仍可复用：文件存在且字节数与内嵌脚本一致。
' 自带错误处理，磁盘异常时按不可用处理，不影响调用方的错误分支。
Private Function IsEmbeddedScriptFileUsable(ByVal filePath As String) As Boolean
    Dim fileSystem As Object

    If Len(filePath) = 0 Then Exit Function

    On Error GoTo CheckFailed
    Set fileSystem = CreateObject("Scripting.FileSystemObject")
    If Not fileSystem.FileExists(filePath) Then Exit Function
    IsEmbeddedScriptFileUsable = _
        (FileLen(filePath) = modCalibrationBridgeScript.BRIDGE_SCRIPT_BYTES)
    Exit Function

CheckFailed:
    IsEmbeddedScriptFileUsable = False
End Function

' 逐级创建目录：FileSystemObject.CreateFolder 不会自动建父目录
Private Sub EnsureFolderTree(ByVal fileSystem As Object, ByVal folderPath As String)
    Dim parentPath As String

    If Len(folderPath) = 0 Then Exit Sub
    If fileSystem.FolderExists(folderPath) Then Exit Sub

    parentPath = fileSystem.GetParentFolderName(folderPath)
    If Len(parentPath) > 0 Then EnsureFolderTree fileSystem, parentPath
    fileSystem.CreateFolder folderPath
End Sub

' 按二进制写出内嵌脚本：Base64 解码后直接写字节，
' 脚本内的 UTF-8 中文注释不经过任何代码页转换
Private Sub WriteEmbeddedScriptFile(ByVal filePath As String)
    Dim decoder As Object
    Dim stream As Object

    Set decoder = CreateObject("MSXML2.DOMDocument.6.0").createElement("b")
    decoder.dataType = "bin.base64"
    decoder.Text = modCalibrationBridgeScript.BridgeScriptBase64()

    Set stream = CreateObject("ADODB.Stream")
    stream.Type = ADO_TYPE_BINARY
    stream.Open
    stream.Write decoder.nodeTypedValue
    stream.SaveToFile filePath, ADO_SAVE_OVERWRITE
    stream.Close
End Sub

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
        ' 内嵌副本已随工作簿分发，走到这里通常是脚本宿主缺失或释放目录不可写
        Set QueryDevice = modDeviceExpiryRefresh.CreateQueryResult( _
            deviceNumber, modDeviceExpiryRefresh.QS_ADAPTER_NOT_READY, , False, _
            "BRIDGE_NOT_READY 计量查询脚本不可用：请确认已启用 Windows 的 VBScript 功能" & _
            "（cscript.exe 存在），且 %LOCALAPPDATA% 可写；也可用 ConfigureCalibrationBridge " & _
            "指定已部署的 bridge.vbs。", _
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
    scriptPath = ResolveBridgeScriptPath()
    If Len(scriptPath) = 0 Or Not IsCalibrationBridgeReady() Then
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
