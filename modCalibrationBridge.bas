Attribute VB_Name = "modCalibrationBridge"
Option Explicit
Option Private Module

#If VBA7 Then
Private Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal milliseconds As LongPtr)
#Else
Private Declare Sub Sleep Lib "kernel32" (ByVal milliseconds As Long)
#End If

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
' 登录分两层，两套账号分别读取：接入账号只用于握手换取会话，
' 业务账号只用于查询业务用户记录，业务密码在桥接进程内与 rsb.pwd 本地比对，
' 不会发送给服务端。接入账号有内置默认值（见 modQueryAdapter），现场通常只配业务账号；
' 任一套账号缺失都直接返回错误码，不启动子进程。
' 两套凭据由 modQueryAdapter 每轮各读取一次（运行时缓存），
' 与设备编号一起以 UTF-16LE Base64 编码经标准输入传给桥接进程；
' 命令行上只有经过校验的脚本宿主与脚本路径，不出现设备、账号或密码。
' 桥接进程完成两层认证、固定参数化只读查询和二进制解码，标准输出只返回
' 设备编号（Base64）、状态、有效期和错误代码；会话 Cookie 与 apicode 随进程退出释放。
'==========================================================================

Private Const SETTINGS_APP As String = "EmissionReport"
Private Const SETTINGS_SECTION As String = "CalibrationBridge"
Private Const DEFAULT_HOST As String = "192.168.133.24"
Private Const DEFAULT_PORT As String = "8081"
Private Const PROBE_BUDGET_MS As Long = 8000

' 协议容量（与 calibration_bridge/bridge.vbs 的 MAX_BATCH_DEVICES / MAX_REQUEST_CHARS 对齐）：
' 任一项超出，桥接在建立会话之前就判 CONFIG_INVALID，整批设备一台也查不成。
' 调用方（记录单扫描）没有同样的上限，因此由本模块按容量切批，绝不把超限请求发出去。
Private Const MAX_BATCH_DEVICES As Long = 256
Private Const MAX_REQUEST_CHARS As Long = 65536

' 结果序列化宽限：子脚本在自己的预算末尾才把整批结果一次性写出（见 bridge.vbs 的
' ExecuteBatch），所以父进程的强杀截止时间必须晚于交给子脚本的业务截止时间，
' 否则"预算中途耗尽时已查到的结果照常带回"会被强杀抵消，整批都登记成 ROUND_TIMEOUT。
' 这段宽限只留给"收尾 + 序列化 + 写出"：覆盖父子两侧起表时点之差（cscript 启动、
' 载入 MSXML、读标准输入）加上写出耗时，不用于发起新的设备查询。
Private Const BRIDGE_SERIALIZE_GRACE_MS As Long = 1500

' RunBridgeProcess 的内部返回码（真实进程退出码为 0 或正数）
' 子进程偶发根本起不来：实测同一台机器上连跑 80 次有 2 次退出码 0xC0000142
' （STATUS_DLL_INIT_FAILED），标准输出和标准错误都是空的，脚本一行都没执行。
' 不重试的话现场表现为设备查询随机失败一次；无输出也可能是脚本执行中途崩溃，
' 因此不能保证请求未发出。桥接只做只读查询，重复调用没有写入副作用。
Private Const BRIDGE_LAUNCH_ATTEMPTS As Long = 3
Private Const BRIDGE_LAUNCH_RETRY_MS As Long = 150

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
        Err.Raise vbObjectError + 3510, , DecodeU("67E5,8BE2,811A,672C,8DEF,5F84,4E0D,5B58,5728,3002")
    End If
    If host = vbNullString Or port < 1 Or port > 65535 Then
        Err.Raise vbObjectError + 3511, , DecodeU("8BA1,91CF,670D,52A1,5668,5730,5740,6216,7AEF,53E3,65E0,6548,3002")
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

            GetCalibrationBridgeSourceDescription = DecodeU("5DF2,914D,7F6E,8DEF,5F84,FF08") & _
                deployedScript & DecodeU("FF09")
        Else
            GetCalibrationBridgeSourceDescription = DecodeU("5DE5,4F5C,7C3F,65C1,76EE,5F55,FF08") & _
                deployedScript & DecodeU("FF09")
        End If
        Exit Function
    End If

    ' 不允许释放时，缓存失效等同于还没释放：只说明将在首次查询时释放，不写盘
    If Not materializeIfNeeded Then
        If Not IsEmbeddedScriptFileUsable(mEmbeddedScriptPath) Then
            GetCalibrationBridgeSourceDescription = DecodeU("5185,5D4C,526F,672C,FF08,9996,6B21,67E5,8BE2,65F6,91CA,653E,5230,672C,673A,7F13,5B58,76EE,5F55,FF09")
            Exit Function
        End If
    End If

    embeddedPath = MaterializeEmbeddedBridgeScript()
    If Len(embeddedPath) = 0 Then
        GetCalibrationBridgeSourceDescription = DecodeU("4E0D,53EF,7528,FF08,5185,5D4C,811A,672C,91CA,653E,5931,8D25,FF09")
    Else
        GetCalibrationBridgeSourceDescription = DecodeU("5185,5D4C,526F,672C,FF08") & _
            embeddedPath & DecodeU("FF09")
    End If
End Function

' 脚本来源短标签（设置界面状态行用；完整路径见连接检查弹窗）。
' 与 GetCalibrationBridgeSourceDescription 同口径，只是不带路径。
Public Function GetCalibrationBridgeSourceShortText( _
    Optional ByVal materializeIfNeeded As Boolean = True) As String

    Dim deployedScript As String

    deployedScript = GetCalibrationBridgeScriptPath()
    If Len(deployedScript) > 0 Then
        If StrComp(deployedScript, _
            GetSetting(SETTINGS_APP, SETTINGS_SECTION, "Script", vbNullString), _
            vbTextCompare) = 0 Then

            GetCalibrationBridgeSourceShortText = DecodeU("5DF2,90E8,7F72")
        Else
            GetCalibrationBridgeSourceShortText = DecodeU("5DE5,4F5C,7C3F,65C1")
        End If
        Exit Function
    End If

    If Not materializeIfNeeded Then
        If Not IsEmbeddedScriptFileUsable(mEmbeddedScriptPath) Then
            GetCalibrationBridgeSourceShortText = DecodeU("5185,5D4C")
            Exit Function
        End If
    End If

    If Len(MaterializeEmbeddedBridgeScript()) = 0 Then
        GetCalibrationBridgeSourceShortText = DecodeU("4E0D,53EF,7528")
    Else
        GetCalibrationBridgeSourceShortText = DecodeU("5185,5D4C")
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

' 生产查询入口（单台）：返回 modDeviceExpiryRefresh.CreateQueryResult 格式的结果。
' 单台就是一台的批量：走同一条请求与解析路径，不另留一套。
Public Function QueryDevice(ByVal deviceNumber As String) As Object
    Dim deviceNumbers As Collection
    Dim results As Object

    Set deviceNumbers = New Collection
    deviceNumbers.Add deviceNumber

    Set results = QueryDevices(deviceNumbers)
    If results.Exists(deviceNumber) Then
        Set QueryDevice = results(deviceNumber)
        Exit Function
    End If

    Set QueryDevice = modDeviceExpiryRefresh.CreateQueryResult( _
        deviceNumber, modDeviceExpiryRefresh.QS_QUERY_FAILED, , False, _
        "BRIDGE_FAILED", "BRIDGE_FAILED")
End Function

' 生产查询入口（批量）：按协议容量切批，每批一个子进程查完该批全部设备编号，
' 握手与两层认证每批只做一次。返回 Dictionary（键为传入的设备编号原文，值为查询结果）。
' 计量系统每次登录的固定开销（握手 + 业务用户查询 + 设备检索共三次 HTTP）原先按台数
' 重复，一台慢设备就能吃光整轮预算；批量后这笔开销从 N 次降到每批 1 次。
' 调用方负责去重：同一编号在集合里出现多次时只回一条结果。
Public Function QueryDevices(ByVal deviceNumbers As Collection) As Object
    Dim credential As Object
    Dim bootstrapCredential As Object
    Dim results As Object
    Dim chunkNumbers As Collection
    Dim deviceNumber As Variant

    Set results = CreateObject("Scripting.Dictionary")
    results.CompareMode = vbBinaryCompare
    Set QueryDevices = results

    If deviceNumbers Is Nothing Then Exit Function
    If deviceNumbers.Count = 0 Then Exit Function

    On Error GoTo Failed
    If Not IsCalibrationBridgeReady() Then
        ' 内嵌副本已随工作簿分发，走到这里通常是脚本宿主缺失或释放目录不可写
        FillBatchResults results, deviceNumbers, _
            modDeviceExpiryRefresh.QS_ADAPTER_NOT_READY, _
            "BRIDGE_NOT_READY " & _
            DecodeU("8BA1,91CF,67E5,8BE2,811A,672C,4E0D,53EF,7528,FF1A,8BF7,786E,8BA4,5DF2,542F,7528") & _
            " Windows " & DecodeU("7684") & " VBScript " & DecodeU("529F,80FD,FF08") & _
            "cscript.exe " & DecodeU("5B58,5728,FF09,FF0C,4E14") & _
            " %LOCALAPPDATA% " & DecodeU("53EF,5199,FF1B,4E5F,53EF,7528") & _
            " ConfigureCalibrationBridge " & DecodeU("6307,5B9A,5DF2,90E8,7F72,7684") & _
            " bridge.vbs" & DecodeU("3002"), _
            "BRIDGE_NOT_READY"
        Exit Function
    End If

    ' 两套凭据每轮各只读取一次；任一缺失都不启动子进程。
    ' 接入账号只用于握手，业务账号只用于查询 rsb 并在子进程内本地校验密码。
    Set bootstrapCredential = modQueryAdapter.GetBootstrapCredential()
    If bootstrapCredential Is Nothing Then GoTo BootstrapUnavailable
    If Len(CStr(bootstrapCredential("UserName"))) = 0 Or _
       Len(CStr(bootstrapCredential("Password"))) = 0 Then
        GoTo BootstrapUnavailable
    End If

    Set credential = modQueryAdapter.GetQueryCredential()
    If credential Is Nothing Then GoTo CredentialUnavailable
    If Len(CStr(credential("UserName"))) = 0 Or Len(CStr(credential("Password"))) = 0 Then
        GoTo CredentialUnavailable
    End If

    ' 按协议容量切批：超过 MAX_BATCH_DEVICES 台的请求会被桥接整批判 CONFIG_INVALID，
    ' 而记录单扫描一个区段能收集多少台并无上限（表头数量不封顶），所以上限必须在这里兜住。
    ' 每批各起一个子进程，批与批之间重新看整轮预算：预算中途耗尽时剩下的批不再启动，
    ' 由 QueryDeviceChunk 逐台登记 ROUND_TIMEOUT，已经查完的批结果照常留在 results 里。
    Set chunkNumbers = New Collection
    For Each deviceNumber In deviceNumbers
        chunkNumbers.Add CStr(deviceNumber)
        If chunkNumbers.Count >= MAX_BATCH_DEVICES Then
            QueryDeviceChunk results, chunkNumbers, _
                CStr(bootstrapCredential("UserName")), CStr(bootstrapCredential("Password")), _
                CStr(credential("UserName")), CStr(credential("Password"))
            Set chunkNumbers = New Collection
        End If
    Next deviceNumber
    If chunkNumbers.Count > 0 Then
        QueryDeviceChunk results, chunkNumbers, _
            CStr(bootstrapCredential("UserName")), CStr(bootstrapCredential("Password")), _
            CStr(credential("UserName")), CStr(credential("Password"))
    End If

    Set credential = Nothing
    Set bootstrapCredential = Nothing
    Exit Function

BootstrapUnavailable:
    ' 缺的是握手用的接入账号，和业务查询账号分开配置，提示里说清配置位置。
    ' 工作表不再是接入账号的来源（第 10 行是状态行），提示里不能再指向那一行。
    FillBatchResults results, deviceNumbers, _
        modDeviceExpiryRefresh.QS_QUERY_FAILED, _
        "BOOTSTRAP_CREDENTIAL_UNAVAILABLE " & DecodeU("672A,8BFB,5230,8BA1,91CF,7CFB,7EDF,63A5,5165,8D26,53F7,FF0C,8BF7,5728") & _
        modQueryAdapter.GetSharedCredentialPath() & DecodeU("4E2D,586B,5199") & _
        " BootstrapUserName/BootstrapPassword" & DecodeU("FF0C,6216,6267,884C") & _
        " modQueryAdapter.ConfigureBootstrapCredentialStore " & DecodeU("914D,7F6E,51ED,636E,7BA1,7406,5668,7684") & _
        modQueryAdapter.GetBootstrapCredentialTargetName(), _
        "BOOTSTRAP_CREDENTIAL_UNAVAILABLE"
    Exit Function
CredentialUnavailable:
    ' 程序判定只看 ErrorCode 字段；展示文案在错误码之外补上操作员能照做的提示。
    ' 只带路径和凭据目标名，不带账号和密码。
    FillBatchResults results, deviceNumbers, _
        modDeviceExpiryRefresh.QS_QUERY_FAILED, _
        "CREDENTIAL_UNAVAILABLE " & DecodeU("672A,8BFB,5230,67E5,8BE2,8D26,53F7,FF0C,8BF7,5728,81EA,52A8,5316,8BBE,7F6E,8868,7B2C,0020,0039,0020,884C,586B,5199,8D26,53F7,548C,5BC6,7801,FF0C,6216,5BFC,5165") & _
        " modQueryCredentialLocal " & DecodeU("6A21,5757,FF0C") & _
        DecodeU("6216,586B,5199") & " " & modQueryAdapter.GetSharedCredentialPath() & _
        DecodeU("FF0C,6216,914D,7F6E,0057,0069,006E,0064,006F,0077,0073,51ED,636E,7BA1,7406,5668,7684") & _
        " EmissionReport_DeviceQuery", _
        "CREDENTIAL_UNAVAILABLE"
    Exit Function
Failed:
    ' 切批之外的失败（就绪判定、凭据读取抛错）对整批成立；
    ' 子进程本身的失败由 QueryDeviceChunk 按批登记，不会走到这里。
    FillBatchResults results, deviceNumbers, _
        modDeviceExpiryRefresh.QS_QUERY_FAILED, "BRIDGE_FAILED", "BRIDGE_FAILED"
End Function

' 单批执行：把一批（不超过协议容量）设备编号交给一个桥接子进程，结果直接回填 results。
' 本批没能拿到结果的设备由各分支兜底登记，绝不留空。
' 凭据按值传入：整轮只读一次，切批不重复读，也不把凭据对象带进更深的调用层。
Private Sub QueryDeviceChunk( _
    ByVal results As Object, _
    ByVal chunkNumbers As Collection, _
    ByVal bootstrapUserName As String, ByVal bootstrapPassword As String, _
    ByVal userName As String, ByVal password As String)

    Dim remainingMs As Long
    Dim chunkBudgetMs As Long
    Dim requestXml As String
    Dim splitIndex As Long
    Dim exitCode As Long
    Dim stdOutText As String
    Dim stdErrText As String

    If chunkNumbers Is Nothing Then Exit Sub
    If chunkNumbers.Count = 0 Then Exit Sub

    On Error GoTo Failed
    remainingMs = modQueryAdapter.GetRoundRemainingMs()
    If remainingMs <= 0 Then GoTo TimedOut

    ' 子脚本的业务截止时间早于父进程的强杀截止时间（remainingMs），
    ' 两者之差就是它收尾并把整批结果写出的时间
    chunkBudgetMs = ScriptBudgetMs(remainingMs)

    requestXml = BuildBatchRequestXml(chunkNumbers, _
        bootstrapUserName, bootstrapPassword, userName, password, chunkBudgetMs)

    ' 请求长度与台数同属协议容量。编号异常长时按台数切出来的批仍可能超长，
    ' 这里对半再拆；拆到只剩一台还超长就照常发出去，CONFIG_INVALID 只落到那一台。
    If Len(requestXml) > MAX_REQUEST_CHARS And chunkNumbers.Count > 1 Then
        splitIndex = chunkNumbers.Count \ 2
        QueryDeviceChunk results, SubCollection(chunkNumbers, 1, splitIndex), _
            bootstrapUserName, bootstrapPassword, userName, password
        QueryDeviceChunk results, _
            SubCollection(chunkNumbers, splitIndex + 1, chunkNumbers.Count), _
            bootstrapUserName, bootstrapPassword, userName, password
        Exit Sub
    End If

    exitCode = RunBridgeProcess(requestXml, remainingMs, stdOutText, stdErrText)
    If exitCode = BRIDGE_TIMED_OUT Then
        ApplyTimedOutBatch results, chunkNumbers, stdOutText
        Exit Sub
    End If
    If exitCode <> 0 Then GoTo Failed

    ApplyBatchResponse results, chunkNumbers, stdOutText
    Exit Sub

TimedOut:
    ' 还没启动子进程就已经超时，没有任何输出可回填
    ApplyTimedOutBatch results, chunkNumbers, vbNullString
    Exit Sub
Failed:
    FillBatchResults results, chunkNumbers, _
        modDeviceExpiryRefresh.QS_QUERY_FAILED, _
        BridgeFailureMessage(stdErrText, exitCode), "BRIDGE_FAILED"
End Sub

' 交给子脚本的业务截止时间：从剩余预算里扣掉结果序列化宽限。
' 父进程的强杀截止时间仍按剩余预算算，两者之差就是子脚本收尾并写出结果的时间。
' 剩余预算不够一段宽限时给 0：子脚本会立刻把整批逐台登记成 ROUND_TIMEOUT
' 并正常写出，而不是被杀在半路，什么都带不回来。
Private Function ScriptBudgetMs(ByVal remainingMs As Long) As Long
    ScriptBudgetMs = remainingMs - BRIDGE_SERIALIZE_GRACE_MS
    If ScriptBudgetMs < 0 Then ScriptBudgetMs = 0
End Function

' 整轮超时的结果归集：强杀之前子脚本可能已经把整批结果写完（它自己的预算先到期，
' 或恰好赶在这一轮轮询之间退出），先按响应回填，已经查到的设备照常带回；
' 回填不到的设备再逐台登记 ROUND_TIMEOUT。
' 回填本身出错不得把超时改判成桥接失败：已回填的设备留下，其余照走超时兜底。
Private Sub ApplyTimedOutBatch( _
    ByVal results As Object, _
    ByVal chunkNumbers As Collection, _
    ByVal stdOutText As String)

    On Error Resume Next
    MergeBatchResponse results, chunkNumbers, stdOutText
    On Error GoTo 0
    FillBatchResults results, chunkNumbers, _
        modDeviceExpiryRefresh.QS_QUERY_FAILED, "ROUND_TIMEOUT", "ROUND_TIMEOUT"
End Sub

' 仅供自测：暴露业务截止时间的算法，钉住"子脚本的截止时间必须早于父进程强杀"这条口径
Public Function ScriptBudgetMsForSelfTest(ByVal remainingMs As Long) As Long
    ScriptBudgetMsForSelfTest = ScriptBudgetMs(remainingMs)
End Function

' 取集合的一段（含首尾下标），供请求超长时对半拆分
Private Function SubCollection( _
    ByVal source As Collection, _
    ByVal firstIndex As Long, _
    ByVal lastIndex As Long) As Collection

    Dim result As Collection
    Dim itemIndex As Long

    Set result = New Collection
    For itemIndex = firstIndex To lastIndex
        result.Add source(itemIndex)
    Next itemIndex
    Set SubCollection = result
End Function

' 整批兜底：每台还没有结果的设备各记一条同样的状态与错误代码，设备编号各归各的。
' 已经有结果的设备不覆盖——批量响应里单台已查到的结果优先于兜底。
Private Sub FillBatchResults( _
    ByVal results As Object, _
    ByVal deviceNumbers As Collection, _
    ByVal status As String, _
    ByVal message As String, _
    ByVal errorCode As String)

    Dim deviceNumber As Variant

    For Each deviceNumber In deviceNumbers
        If Not results.Exists(CStr(deviceNumber)) Then
            results.Add CStr(deviceNumber), modDeviceExpiryRefresh.CreateQueryResult( _
                CStr(deviceNumber), status, , False, message, errorCode)
        End If
    Next deviceNumber
End Sub

' 解析批量响应并兜底：响应里没有出现的设备一律按 BRIDGE_FAILED 记，
' 不留空、不静默放行。整轮超时那条路径不走这里——那时兜底码是 ROUND_TIMEOUT，
' 只复用 MergeBatchResponse 的回填部分。
Private Sub ApplyBatchResponse( _
    ByVal results As Object, _
    ByVal deviceNumbers As Collection, _
    ByVal stdOutText As String)

    MergeBatchResponse results, deviceNumbers, stdOutText
    FillBatchResults results, deviceNumbers, _
        modDeviceExpiryRefresh.QS_QUERY_FAILED, "BRIDGE_FAILED", "BRIDGE_FAILED"
End Sub

' 按响应回填能认出来的结果，不做兜底：results 根节点按 result 列表逐台回填。
' result 根节点是桥接在建立会话之前就失败的形状（如 CONFIG_INVALID）：该失败对整批
' 成立，逐台登记；但成功的单结果只认它自己那台设备，绝不把一台的成功套到别的设备上。
' 响应不可解析（被强杀截断、空输出）时一台也不回填，全交给调用方兜底。
Private Sub MergeBatchResponse( _
    ByVal results As Object, _
    ByVal deviceNumbers As Collection, _
    ByVal stdOutText As String)

    Dim response As Object
    Dim resultNodes As Object
    Dim nodeIndex As Long
    Dim resultNode As Object
    Dim deviceText As String
    Dim requested As Object
    Dim deviceNumber As Variant

    Set response = ParseResponseXml(stdOutText)
    If response Is Nothing Then Exit Sub

    Set requested = CreateObject("Scripting.Dictionary")
    requested.CompareMode = vbBinaryCompare
    For Each deviceNumber In deviceNumbers
        If Not requested.Exists(CStr(deviceNumber)) Then requested.Add CStr(deviceNumber), True
    Next deviceNumber

    If response.documentElement.nodeName = "results" Then
        Set resultNodes = response.documentElement.SelectNodes("result")
        For nodeIndex = 0 To resultNodes.Length - 1
            Set resultNode = resultNodes.Item(nodeIndex)
            deviceText = modQueryAdapter.FromBase64Unicode(NodeTextOf(resultNode, "device"))
            If requested.Exists(deviceText) Then
                If Not results.Exists(deviceText) Then
                    results.Add deviceText, BuildQueryResult(resultNode, deviceText)
                End If
            End If
        Next nodeIndex
        Exit Sub
    End If

    Set resultNode = response.documentElement
    deviceText = modQueryAdapter.FromBase64Unicode(NodeTextOf(resultNode, "device"))
    If NodeTextOf(resultNode, "status") = modDeviceExpiryRefresh.QS_SUCCESS Then
        If requested.Exists(deviceText) Then
            If Not results.Exists(deviceText) Then
                results.Add deviceText, BuildQueryResult(resultNode, deviceText)
            End If
        End If
        Exit Sub
    End If

    For Each deviceNumber In deviceNumbers
        If Not results.Exists(CStr(deviceNumber)) Then
            results.Add CStr(deviceNumber), BuildQueryResult(resultNode, CStr(deviceNumber))
        End If
    Next deviceNumber
End Sub

' 把一个 result 节点转成查询结果；缺字段或日期不可解析时按桥接失败处理
Private Function BuildQueryResult( _
    ByVal resultNode As Object, _
    ByVal deviceNumber As String) As Object

    Dim status As String
    Dim message As String
    Dim expiryText As String
    Dim expiryDate As Date
    Dim parts As Variant
    Dim queryResult As Object
    Dim calibrationText As String
    Dim calibrationDate As Date
    Dim calibrationAvailable As Boolean

    On Error GoTo Failed
    status = NodeTextOf(resultNode, "status")
    message = NodeTextOf(resultNode, "message")
    Select Case status
        Case modDeviceExpiryRefresh.QS_SUCCESS
            expiryText = NodeTextOf(resultNode, "date")
            parts = Split(expiryText, "-")
            If UBound(parts) <> 2 Then GoTo Failed
            expiryDate = DateSerial(CInt(parts(0)), CInt(parts(1)), CInt(parts(2)))
            If Format$(expiryDate, "yyyy-mm-dd") <> expiryText Then GoTo Failed
            ' 最近校准日期是写回门槛的依据：缺失或不可解析时按"不可用"传下去，由工作流拒绝替换
            calibrationText = OptionalNodeTextOf(resultNode, "calibration_date")
            calibrationAvailable = TryParseIsoDate(calibrationText, calibrationDate)
            Set queryResult = modDeviceExpiryRefresh.CreateQueryResult( _
                deviceNumber, status, expiryDate, True, vbNullString, vbNullString, _
                calibrationDate, calibrationAvailable)
            ' 计量系统记录的附加信息（管理编号、仪器名称、检定日期、内部 sid）：
            ' 只供更新记录展示与核对，不参与有效期判定；旧脚本或自测替身缺节点时为空
            queryResult("ManagementNumber") = OptionalNodeTextOf(resultNode, "management_number")
            queryResult("MatchedFactoryNumber") = modQueryAdapter.FromBase64Unicode( _
                OptionalNodeTextOf(resultNode, "matched_factory_number"))
            queryResult("DeviceName") = modQueryAdapter.FromBase64Unicode( _
                OptionalNodeTextOf(resultNode, "device_name"))
            queryResult("CalibrationDate") = OptionalNodeTextOf(resultNode, "calibration_date")
            queryResult("Sid") = OptionalNodeTextOf(resultNode, "sid")
            Set BuildQueryResult = queryResult
        Case modDeviceExpiryRefresh.QS_NOT_FOUND, modDeviceExpiryRefresh.QS_MULTIPLE, _
             modDeviceExpiryRefresh.QS_NO_VALID_DATE, modDeviceExpiryRefresh.QS_QUERY_FAILED
            ' 桥接回传的 message 本身就是协议错误码，同时作为错误码和展示文案
            Set BuildQueryResult = modDeviceExpiryRefresh.CreateQueryResult( _
                deviceNumber, status, , False, message, message)
        Case Else
            GoTo Failed
    End Select
    Exit Function

Failed:
    Set BuildQueryResult = modDeviceExpiryRefresh.CreateQueryResult( _
        deviceNumber, modDeviceExpiryRefresh.QS_QUERY_FAILED, , False, _
        "BRIDGE_FAILED", "BRIDGE_FAILED")
End Function

' 连接检查（不需要凭据）：返回 "REACHABLE HTTP_404" 一类的状态与代码文本
Public Function ProbeCalibrationService() As String
    Dim exitCode As Long
    Dim stdOutText As String
    Dim stdErrText As String
    Dim response As Object
    Dim previousBudget As Object

    On Error GoTo Failed
    Set previousBudget = modQueryAdapter.CaptureRoundBudgetState()
    If Not IsCalibrationBridgeReady() Then
        ProbeCalibrationService = "BRIDGE_NOT_READY"
        GoTo Cleanup
    End If
    modQueryAdapter.StartRoundBudget PROBE_BUDGET_MS
    ' 计时段必须包住子进程：整轮预算只累计计时段内的耗时（见
    ' modQueryAdapter.GetRoundElapsedMs），不开计时段的话 RunBridgeProcess 里的
    ' 看门狗永远看不到预算耗尽，服务端挂死时要等 cscript //T 的 13 秒兜底，
    ' 错误码也不再是 ROUND_TIMEOUT。计时段的合上由 Cleanup 兜底，抛错同样走到那里。
    modQueryAdapter.BeginQuerySegment
    ' 交给子脚本的业务截止时间同样早于父进程的强杀截止时间，留出写出结果的宽限
    exitCode = RunBridgeProcess( _
        BuildRequestXml("probe", vbNullString, vbNullString, vbNullString, _
            vbNullString, vbNullString, ScriptBudgetMs(PROBE_BUDGET_MS)), _
        PROBE_BUDGET_MS, stdOutText, stdErrText)
    modQueryAdapter.EndQuerySegment
    If exitCode = BRIDGE_TIMED_OUT Then
        ProbeCalibrationService = "QUERY_FAILED ROUND_TIMEOUT"
        GoTo Cleanup
    End If
    If exitCode <> 0 Then GoTo Failed
    Set response = ParseResultXml(stdOutText)
    If response Is Nothing Then GoTo Failed
    ProbeCalibrationService = Trim$(NodeText(response, "status") & " " & NodeText(response, "message"))
    GoTo Cleanup

Failed:
    ProbeCalibrationService = "QUERY_FAILED " & BridgeFailureMessage(stdErrText, exitCode)
Cleanup:
    On Error Resume Next
    ' 整份预算状态（含计时段深度）按探测前的快照还原：探测不属于校对轮次，
    ' 抛错路径上没合上的计时段也一并复位，不会把探测耗时算进后面的校对轮。
    modQueryAdapter.RestoreRoundBudgetState previousBudget
    On Error GoTo 0
End Function

' ---- 内部辅助 ----

Private Function ScriptHostPath() As String
    ScriptHostPath = Environ$("SystemRoot") & "\System32\cscript.exe"
End Function

' 请求 XML：设备编号与两套账号密码均为 UTF-16LE Base64，其余为 ASCII，
' 整体不含非 ASCII 字符。bootstrap_* 是握手用的接入账号，user/password 是业务账号。
Private Function BuildRequestXml( _
    ByVal operation As String, ByVal deviceNumber As String, _
    ByVal bootstrapUserName As String, ByVal bootstrapPassword As String, _
    ByVal userName As String, ByVal password As String, ByVal budgetMs As Long) As String

    Dim request As Object
    Set request = CreateObject("MSXML2.DOMDocument.6.0")
    request.appendChild request.createElement("request")
    AppendValue request, "device", modQueryAdapter.ToBase64Unicode(deviceNumber)
    AppendValue request, "bootstrap_user", _
        modQueryAdapter.ToBase64Unicode(bootstrapUserName)
    AppendValue request, "bootstrap_password", _
        modQueryAdapter.ToBase64Unicode(bootstrapPassword)
    AppendValue request, "user", modQueryAdapter.ToBase64Unicode(userName)
    AppendValue request, "password", modQueryAdapter.ToBase64Unicode(password)
    AppendValue request, "host", GetSetting(SETTINGS_APP, SETTINGS_SECTION, "Host", DEFAULT_HOST)
    AppendValue request, "port", GetSetting(SETTINGS_APP, SETTINGS_SECTION, "Port", DEFAULT_PORT)
    AppendValue request, "budget_ms", CStr(budgetMs)
    AppendValue request, "operation", operation
    BuildRequestXml = request.XML
End Function

' 批量请求 XML：devices 带全部编号，device 仍写列表首项。
' 两者并存是有意的——device 与旧请求同形，桥接以 devices 为准。
' 编号一律经 UTF-16LE Base64 传递：前导零、非 ASCII 和 XML 特殊字符都原样往返。
Private Function BuildBatchRequestXml( _
    ByVal deviceNumbers As Collection, _
    ByVal bootstrapUserName As String, ByVal bootstrapPassword As String, _
    ByVal userName As String, ByVal password As String, ByVal budgetMs As Long) As String

    Dim request As Object
    Dim devicesNode As Object
    Dim deviceNode As Object
    Dim deviceNumber As Variant

    Set request = CreateObject("MSXML2.DOMDocument.6.0")
    request.appendChild request.createElement("request")
    AppendValue request, "device", _
        modQueryAdapter.ToBase64Unicode(CStr(deviceNumbers(1)))
    AppendValue request, "bootstrap_user", _
        modQueryAdapter.ToBase64Unicode(bootstrapUserName)
    AppendValue request, "bootstrap_password", _
        modQueryAdapter.ToBase64Unicode(bootstrapPassword)
    AppendValue request, "user", modQueryAdapter.ToBase64Unicode(userName)
    AppendValue request, "password", modQueryAdapter.ToBase64Unicode(password)
    AppendValue request, "host", GetSetting(SETTINGS_APP, SETTINGS_SECTION, "Host", DEFAULT_HOST)
    AppendValue request, "port", GetSetting(SETTINGS_APP, SETTINGS_SECTION, "Port", DEFAULT_PORT)
    AppendValue request, "budget_ms", CStr(budgetMs)
    AppendValue request, "operation", "query"

    Set devicesNode = request.createElement("devices")
    request.documentElement.appendChild devicesNode
    For Each deviceNumber In deviceNumbers
        Set deviceNode = request.createElement("device")
        deviceNode.Text = modQueryAdapter.ToBase64Unicode(CStr(deviceNumber))
        devicesNode.appendChild deviceNode
    Next deviceNumber

    BuildBatchRequestXml = request.XML
End Function

' 启动 cscript 执行桥接脚本；请求经标准输入传入，超出整轮预算时终止子进程。
' 返回真实退出码，或 BRIDGE_* 负数内部码。
' 无输出的启动或崩溃类失败在预算内重试，其余结果原样返回。
Private Function RunBridgeProcess( _
    ByVal stdInText As String, ByVal budgetMs As Long, _
    ByRef stdOutText As String, ByRef stdErrText As String) As Long

    Dim attempt As Long
    Dim exitCode As Long

    For attempt = 1 To BRIDGE_LAUNCH_ATTEMPTS
        exitCode = RunBridgeProcessOnce(stdInText, budgetMs, stdOutText, stdErrText)
        If Not IsProcessStartupFailure(exitCode, stdOutText, stdErrText) Then Exit For
        If attempt = BRIDGE_LAUNCH_ATTEMPTS Then Exit For
        ' 预算已经用完就不再重试，超时判定仍由调用方按 BRIDGE_TIMED_OUT 处理
        If modQueryAdapter.IsRoundBudgetExpired() Then Exit For
        Sleep BRIDGE_LAUNCH_RETRY_MS
    Next attempt

    RunBridgeProcess = exitCode
End Function

' 判定可重试的子进程失败：退出码落在 NTSTATUS 失败段（0xCxxxxxxx，
' 例如 0xC0000142 DLL 初始化失败），且标准输出和标准错误都为空。
' 无输出无法区分启动失败与脚本中途崩溃；只读请求允许重复执行。
' 脚本只要输出过任何内容就说明它执行过，一律不重试，避免重复发请求。
' 就绪失败和整轮超时是确定性结果，也不重试。
Private Function IsProcessStartupFailure( _
    ByVal exitCode As Long, _
    ByVal stdOutText As String, _
    ByVal stdErrText As String) As Boolean

    If exitCode = BRIDGE_NOT_READY Then Exit Function
    If exitCode = BRIDGE_TIMED_OUT Then Exit Function
    If Len(stdOutText) > 0 Or Len(stdErrText) > 0 Then Exit Function
    If exitCode = BRIDGE_LAUNCH_FAILED Then
        IsProcessStartupFailure = True
        Exit Function
    End If
    If exitCode >= 0 Then Exit Function

    IsProcessStartupFailure = ((exitCode And &HC0000000) = &HC0000000)
End Function

' 仅供自测：暴露启动失败判定，便于覆盖重试触发条件而不必真造一次启动失败
Public Function IsProcessStartupFailureForSelfTest( _
    ByVal exitCode As Long, _
    ByVal stdOutText As String, _
    ByVal stdErrText As String) As Boolean

    IsProcessStartupFailureForSelfTest = _
        IsProcessStartupFailure(exitCode, stdOutText, stdErrText)
End Function

Private Function RunBridgeProcessOnce( _
    ByVal stdInText As String, ByVal budgetMs As Long, _
    ByRef stdOutText As String, ByRef stdErrText As String) As Long

    Dim hostPath As String
    Dim scriptPath As String
    Dim process As Object
    Dim fileSystem As Object
    Dim stdOutPath As String
    Dim stdErrPath As String
    Dim commandLine As String
    Dim processId As Long
    Dim hostTimeoutSec As Long

    stdOutText = vbNullString
    stdErrText = vbNullString
    RunBridgeProcessOnce = BRIDGE_LAUNCH_FAILED
    On Error GoTo LaunchFailed

    Set fileSystem = CreateObject("Scripting.FileSystemObject")
    hostPath = ScriptHostPath()
    scriptPath = ResolveBridgeScriptPath()

    ' 就绪判定就地完成：IsCalibrationBridgeReady 会再解析一次脚本路径，
    ' 首次调用还会触发内嵌副本写盘，同一次查询没必要重复解析三遍。
    If Len(scriptPath) = 0 Or Len(hostPath) = 0 Then
        RunBridgeProcessOnce = BRIDGE_NOT_READY
        Exit Function
    End If
    If Not fileSystem.FileExists(hostPath) Then
        RunBridgeProcessOnce = BRIDGE_NOT_READY
        Exit Function
    End If
    If InStr(scriptPath, Chr$(34)) > 0 Then Exit Function

    ' //T 作为脚本宿主自身的兜底超时，防止 Excel 异常退出后子进程残留
    hostTimeoutSec = budgetMs \ 1000 + 5
    stdOutPath = fileSystem.BuildPath( _
        fileSystem.GetSpecialFolder(2), fileSystem.GetTempName & ".out")
    stdErrPath = fileSystem.BuildPath( _
        fileSystem.GetSpecialFolder(2), fileSystem.GetTempName & ".err")
    CreateEmptyBridgeTempFile fileSystem, stdOutPath
    CreateEmptyBridgeTempFile fileSystem, stdErrPath

    ' 让 cmd 重定向子进程输出到临时文件；请求正文仍从当前进程的 stdin 传入。
    commandLine = Chr$(34) & Environ$("ComSpec") & Chr$(34) & " /d /s /c " & _
        Chr$(34) & Chr$(34) & hostPath & Chr$(34) & _
        " //NoLogo //E:VBScript //T:" & CStr(hostTimeoutSec) & " " & _
        Chr$(34) & scriptPath & Chr$(34) & " >" & Chr$(34) & stdOutPath & Chr$(34) & _
        " 2>" & Chr$(34) & stdErrPath & Chr$(34) & Chr$(34)
    Set process = CreateObject("WScript.Shell").Exec( _
        commandLine)
    processId = process.ProcessID
    process.StdIn.Write stdInText
    process.StdIn.Close
    Do While process.Status = 0
        If modQueryAdapter.IsRoundBudgetExpired() Then
            TerminateBridgeProcessTree process, processId
            stdOutText = ReadBridgeTempText(fileSystem, stdOutPath)
            stdErrText = ReadBridgeTempText(fileSystem, stdErrPath)
            RunBridgeProcessOnce = BRIDGE_TIMED_OUT
            GoTo Cleanup
        End If
        DoEvents
        Sleep 15
    Loop

    stdOutText = ReadBridgeTempText(fileSystem, stdOutPath)
    stdErrText = ReadBridgeTempText(fileSystem, stdErrPath)
    RunBridgeProcessOnce = process.exitCode
    GoTo Cleanup

LaunchFailed:
    On Error Resume Next
    If Not process Is Nothing Then
        If process.Status = 0 Then TerminateBridgeProcessTree process, processId
    End If
    SafeDeleteBridgeTempFile fileSystem, stdOutPath
    SafeDeleteBridgeTempFile fileSystem, stdErrPath
    On Error GoTo 0
    RunBridgeProcessOnce = BRIDGE_LAUNCH_FAILED
    Exit Function

Cleanup:
    SafeDeleteBridgeTempFile fileSystem, stdOutPath
    SafeDeleteBridgeTempFile fileSystem, stdErrPath
End Function

' Exec 拿到的是 cmd.exe，Terminate 只杀这一层，重定向输出的 cscript 会变成孤儿进程：
' 它继续持有临时文件句柄，导致读到半截 XML、临时文件也删不掉。
' 因此先按进程树终止，taskkill 不可用时再退回单进程 Terminate。
Private Sub TerminateBridgeProcessTree( _
    ByVal process As Object, _
    ByVal processId As Long)

    Dim shell As Object

    On Error Resume Next
    If processId > 0 Then
        Set shell = CreateObject("WScript.Shell")
        shell.Run "taskkill /F /T /PID " & CStr(processId), 0, True
    End If
    If process.Status = 0 Then process.Terminate
    On Error GoTo 0

    ' 给句柄释放留一点时间，否则紧接着的读取和删除仍会撞上占用
    Sleep 50
End Sub

Private Sub CreateEmptyBridgeTempFile( _
    ByVal fileSystem As Object, _
    ByVal filePath As String)

    Dim outputFile As Object

    Set outputFile = fileSystem.CreateTextFile(filePath, True, False)
    outputFile.Close
End Sub

Private Function ReadBridgeTempText( _
    ByVal fileSystem As Object, _
    ByVal filePath As String) As String

    Dim inputFile As Object

    On Error GoTo Done
    If fileSystem Is Nothing Then Exit Function
    If Len(filePath) = 0 Or Not fileSystem.FileExists(filePath) Then Exit Function
    Set inputFile = fileSystem.OpenTextFile(filePath, 1, False, -2)
    ReadBridgeTempText = inputFile.ReadAll
    inputFile.Close

Done:
    On Error Resume Next
    If Not inputFile Is Nothing Then inputFile.Close
    On Error GoTo 0
End Function

' 删除临时文件；句柄可能还没完全释放，重试几次再放弃，避免每次超时都往 %TEMP% 里漏文件
Private Sub SafeDeleteBridgeTempFile( _
    ByVal fileSystem As Object, _
    ByVal filePath As String)

    Dim attempt As Long

    If fileSystem Is Nothing Then Exit Sub
    If Len(filePath) = 0 Then Exit Sub

    On Error Resume Next
    For attempt = 1 To 3
        If Not fileSystem.FileExists(filePath) Then Exit For
        fileSystem.DeleteFile filePath, True
        If Not fileSystem.FileExists(filePath) Then Exit For
        Sleep 40
    Next attempt
    On Error GoTo 0
End Sub

' 解析桥接输出；格式不符返回 Nothing
Private Function ParseResultXml(ByVal xmlText As String) As Object
    Dim response As Object

    Set response = ParseResponseXml(xmlText)
    If response Is Nothing Then Exit Function
    If response.documentElement.nodeName <> "result" Then Exit Function
    Set ParseResultXml = response
End Function

' 批量响应的根节点可能是 results（逐台结果）或 result（整批性失败与单台形状）
Private Function ParseResponseXml(ByVal xmlText As String) As Object
    Dim response As Object

    Set response = CreateObject("MSXML2.DOMDocument.6.0")
    response.async = False
    response.validateOnParse = False
    response.resolveExternals = False
    response.setProperty "ProhibitDTD", True
    If Not response.LoadXML(xmlText) Then Exit Function
    If response.documentElement Is Nothing Then Exit Function
    If response.documentElement.nodeName <> "result" And _
       response.documentElement.nodeName <> "results" Then Exit Function
    Set ParseResponseXml = response
End Function

' 缺少节点时抛错，由调用方的错误处理归为 BRIDGE_FAILED
Private Function NodeText(ByVal response As Object, ByVal name As String) As String
    NodeText = NodeTextOf(response.documentElement, name)
End Function

' 节点级读取：批量响应里每个 result 是一台设备，读取必须相对该节点，
' 不能再按 /result/xxx 的绝对路径取——那样只会取到第一台。
Private Function NodeTextOf(ByVal resultNode As Object, ByVal name As String) As String
    NodeTextOf = resultNode.SelectSingleNode(name).Text
End Function

Private Function OptionalNodeTextOf( _
    ByVal resultNode As Object, ByVal name As String) As String

    Dim node As Object

    Set node = resultNode.SelectSingleNode(name)
    If node Is Nothing Then Exit Function
    OptionalNodeTextOf = node.Text
End Function

' yyyy-mm-dd 文本转日期；空串、格式不符或日期不存在都返回 False
Private Function TryParseIsoDate(ByVal text As String, ByRef dateValue As Date) As Boolean
    Dim parts As Variant

    On Error GoTo ParseFailed
    If Len(text) <> 10 Then Exit Function
    parts = Split(text, "-")
    If UBound(parts) <> 2 Then Exit Function
    If Not IsNumeric(parts(0)) Or Not IsNumeric(parts(1)) Or Not IsNumeric(parts(2)) Then
        Exit Function
    End If
    dateValue = DateSerial(CInt(parts(0)), CInt(parts(1)), CInt(parts(2)))
    TryParseIsoDate = (Format$(dateValue, "yyyy-mm-dd") = text)
    Exit Function

ParseFailed:
    TryParseIsoDate = False
End Function

' 可选节点：旧版脚本或自测替身不输出该节点时返回空串，不报错
' 失败消息只附带脚本宿主 stderr 的第一行（脚本错误位置），不含业务数据
' 失败文案：标准错误有内容就带首行，否则带退出码。
' 退出码是区分"脚本报错"和"进程没起来"的唯一线索，空着会让现场无从下手。
Private Function BridgeFailureMessage( _
    ByVal stdErrText As String, _
    Optional ByVal exitCode As Long = 0) As String

    Dim firstLine As String

    firstLine = Trim$(Replace(Split(stdErrText & vbLf, vbLf)(0), vbCr, vbNullString))
    If Len(firstLine) > 0 Then
        BridgeFailureMessage = "BRIDGE_FAILED: " & Left$(firstLine, 200)
        Exit Function
    End If

    If exitCode = 0 Then
        BridgeFailureMessage = "BRIDGE_FAILED"
    Else
        BridgeFailureMessage = "BRIDGE_FAILED: exit=0x" & Hex$(exitCode)
    End If
End Function

Private Sub AppendValue(ByVal document As Object, ByVal key As String, ByVal value As String)
    Dim element As Object
    Set element = document.createElement(key)
    element.Text = value
    document.documentElement.appendChild element
End Sub

' 本地化无关的 Unicode 文本解码。实现统一放在 modEmissionReportCore，
' 四个模块共用同一份缓存，解码口径要改也只落一处。
Private Function DecodeU(ByVal hexUnits As String) As String
    DecodeU = modEmissionReportCore.DecodeUnicodeText(hexUnits)
End Function
