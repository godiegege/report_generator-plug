Attribute VB_Name = "modQueryAdapter"
Option Explicit
Option Private Module

' Windows 原生凭据对话框：密码掩码输入，不经过工作表或公式解析。
Private Type QueryCredentialUiInfo
    cbSize As Long
#If VBA7 Then
    hwndParent As LongPtr
    pszMessageText As LongPtr
    pszCaptionText As LongPtr
    hbmBanner As LongPtr
#Else
    hwndParent As Long
    pszMessageText As Long
    pszCaptionText As Long
    hbmBanner As Long
#End If
End Type

#If VBA7 Then
Private Declare PtrSafe Function CredUIPromptForCredentialsW Lib "credui.dll" ( _
    ByRef uiInfo As QueryCredentialUiInfo, ByVal targetName As LongPtr, _
    ByVal reserved As LongPtr, ByVal authError As Long, _
    ByVal userBuffer As LongPtr, ByVal userChars As Long, _
    ByVal passwordBuffer As LongPtr, ByVal passwordChars As Long, _
    ByRef saveChecked As Long, ByVal flags As Long) As Long
#Else
Private Declare Function CredUIPromptForCredentialsW Lib "credui.dll" ( _
    ByRef uiInfo As QueryCredentialUiInfo, ByVal targetName As Long, _
    ByVal reserved As Long, ByVal authError As Long, _
    ByVal userBuffer As Long, ByVal userChars As Long, _
    ByVal passwordBuffer As Long, ByVal passwordChars As Long, _
    ByRef saveChecked As Long, ByVal flags As Long) As Long
#End If

'==========================================================================
' 本机查询适配器模块（票据 07）
'
' 提供可替换的查询适配器框架，包括：
'   - 系统凭据管理器读写（Windows Credential Manager，CredRead/CredWrite）
'   - 认证与会话管理适配器
'   - 只读业务查询与响应解码适配器
'   - 普通与特殊设备日期来源可替换映射
'   - 时间预算（连接 3s、响应 5s、整轮 30s）
'   - 受控/真实查询适配器注册与调度
'
' 默认模式：真实适配器。未实现的环节显式返回 ADAPTER_NOT_READY，
' 绝不回退到受控模拟成功，避免把虚构有效期写进记录单并解除出具阻断。
' 受控模拟只能由 EnableControlledAdapters 显式开启，供离线自测使用。
'
' 生产路径：modCalibrationBridge 通过 cscript 调用独立的 VBScript 桥接进程
' （calibration_bridge\bridge.vbs），不依赖 Python。
' 本模块每轮读取一次本机凭据并交给桥接进程；认证、固定参数化查询、
' 日期来源选择和 zlib/MessagePack/MIDAS 解码均由桥接程序完成。
' 受控模式仅保留离线自测；真实在线验证见票据 09。
'==========================================================================

' ---- 适配器类型常量 ----
Private Const ADAPTER_TYPE_CREDENTIAL As String = "CREDENTIAL"
Private Const ADAPTER_TYPE_AUTH As String = "AUTH"
Private Const ADAPTER_TYPE_QUERY As String = "QUERY"
Private Const ADAPTER_TYPE_DATE_MAPPER As String = "DATE_MAPPER"

' ---- 适配器状态常量 ----
Private Const ADAPTER_READY As String = "READY"
Private Const ADAPTER_NOT_READY As String = "NOT_READY"

' ---- 适配器实现键 ----
Private Const IMPL_CONTROLLED_CREDENTIAL As String = "ControlledCredentialAdapter"
Private Const IMPL_CONTROLLED_AUTH As String = "ControlledAuthAdapter"
Private Const IMPL_CONTROLLED_QUERY As String = "ControlledQueryAdapter"
Private Const IMPL_CONTROLLED_MAPPER As String = "ControlledDateSourceMapper"
Private Const IMPL_REAL_CREDENTIAL As String = "RealCredentialAdapter"
Private Const IMPL_REAL_AUTH As String = "CalibrationBridge.Authentication"
Private Const IMPL_REAL_QUERY As String = "CalibrationBridge.DeviceQuery"
Private Const IMPL_REAL_MAPPER As String = "CalibrationBridge.EffectiveExpiryDate"

' ---- Windows 凭据管理器目标名称 ----
Private Const CRED_TARGET_NAME As String = "EmissionReport_DeviceQuery"

' ---- 共享凭据文件名（与 bridge.vbs 同目录，部署一次全员可用） ----
' 该文件明文保存查询账号，必须留在内网部署目录里：
' 不入 Git（见 .gitignore）、不随工作簿分发、不写进任何日志。
Private Const CRED_FILE_NAME As String = "credential.ini"

' ---- 本地凭据模块名（只需导入一个 .bas，无需额外配置文件） ----
' 该模块明文保存账号，已加入 .gitignore；未导入时自动跳过，不影响编译。
Private Const CRED_LOCAL_MODULE As String = "modQueryCredentialLocal"

' ---- 外部进程等待上限（秒），防止 PowerShell 卡住整轮校对 ----
Private Const HELPER_WAIT_LIMIT_SECONDS As Double = 20#

' ---- 适配器注册表 ----
Private mAdapterRegistry As Object ' Dictionary(adapterType -> adapterImplKey)

' ---- 时间预算状态 ----
Private mBudgetStartTime As Double
Private mBudgetTotalMs As Long
Private mBudgetExpired As Boolean
Private mBudgetStarted As Boolean

' ---- 共享凭据文件路径覆盖（仅供自测，避免写生产部署目录） ----
Private mCredentialPathOverride As String

' ---- 凭据缓存（仅运行时内存） ----
Private mRuntimeCredential As Object ' Dictionary
Private mCredentialLoaded As Boolean

' ---- 适配器模式 ----
' False=受控适配器（仅离线自测，需显式开启）
' True=真实适配器（默认；未就绪环节显式报错）
Private mUseRealAdapters As Boolean
Private mModeSelected As Boolean

' ============ 初始化与配置 ============

' 初始化适配器注册表（每轮校对开始时调用）
' 保留调用方已选择的模式，不把受控模拟重新设为默认
Public Sub InitializeQueryAdapters()
    EnsureRegistry
    mAdapterRegistry.RemoveAll

    If Not mModeSelected Then mUseRealAdapters = True

    ' 每轮重新读取凭据，避免长期驻留内存
    mCredentialLoaded = False
    Set mRuntimeCredential = Nothing

    If mUseRealAdapters Then
        RegisterRealAdapters
    Else
        RegisterControlledAdapters
    End If
End Sub

Private Sub EnsureRegistry()
    If mAdapterRegistry Is Nothing Then
        Set mAdapterRegistry = CreateObject("Scripting.Dictionary")
        mAdapterRegistry.CompareMode = vbTextCompare
    End If
End Sub

' 切换到真实适配器模式（默认模式）
Public Sub EnableRealAdapters()
    mUseRealAdapters = True
    mModeSelected = True
    EnsureRegistry
    mAdapterRegistry.RemoveAll
    RegisterRealAdapters
End Sub

' 切换到受控适配器模式（仅离线自测使用）
Public Sub EnableControlledAdapters()
    mUseRealAdapters = False
    mModeSelected = True
    EnsureRegistry
    mAdapterRegistry.RemoveAll
    RegisterControlledAdapters
End Sub

' 当前是否使用真实适配器
Public Function IsUsingRealAdapters() As Boolean
    IsUsingRealAdapters = mUseRealAdapters
End Function

' 当前是否已显式开启受控模拟
Public Function IsControlledModeEnabled() As Boolean
    IsControlledModeEnabled = (mModeSelected And Not mUseRealAdapters)
End Function

' 适配器注册表是否已初始化
Public Function IsAdapterInitialized() As Boolean
    IsAdapterInitialized = (Not mAdapterRegistry Is Nothing)
    If IsAdapterInitialized Then
        IsAdapterInitialized = (mAdapterRegistry.Count > 0)
    End If
End Function

' ============ 适配器注册 ============

' 注册受控适配器（仅离线自测）
Private Sub RegisterControlledAdapters()
    mAdapterRegistry(ADAPTER_TYPE_CREDENTIAL) = IMPL_CONTROLLED_CREDENTIAL
    mAdapterRegistry(ADAPTER_TYPE_AUTH) = IMPL_CONTROLLED_AUTH
    mAdapterRegistry(ADAPTER_TYPE_QUERY) = IMPL_CONTROLLED_QUERY
    mAdapterRegistry(ADAPTER_TYPE_DATE_MAPPER) = IMPL_CONTROLLED_MAPPER
End Sub

' 注册真实适配器（默认）
' 生产认证与查询由独立桥接程序实现。
Private Sub RegisterRealAdapters()
    mAdapterRegistry(ADAPTER_TYPE_CREDENTIAL) = IMPL_REAL_CREDENTIAL
    mAdapterRegistry(ADAPTER_TYPE_AUTH) = IMPL_REAL_AUTH
    mAdapterRegistry(ADAPTER_TYPE_QUERY) = IMPL_REAL_QUERY
    mAdapterRegistry(ADAPTER_TYPE_DATE_MAPPER) = IMPL_REAL_MAPPER
End Sub

' ============ 凭据管理 ============

' 对话框不自行持久化凭据；调用方确认后沿用已有保存路径。
Public Function PromptQueryCredential( _
    ByRef userName As String, ByRef password As String) As Boolean

    Dim info As QueryCredentialUiInfo
    Dim caption As String
    Dim message As String
    Dim target As String
    Dim userBuffer As String
    Dim passwordBuffer As String
    Dim saveChecked As Long
    Dim result As Long

    On Error GoTo Failed
    password = vbNullString
    caption = "计量系统凭据配置"
    message = "请输入查询账号和密码，确认后保存到 Windows 凭据管理器。"
    target = CRED_TARGET_NAME
    userBuffer = Left$(userName, 512) & String$(513 - Len(Left$(userName, 512)), vbNullChar)
    passwordBuffer = String$(256, vbNullChar)
    info.cbSize = LenB(info)
    info.hwndParent = Application.hwnd
    info.pszMessageText = StrPtr(message)
    info.pszCaptionText = StrPtr(caption)
    ' GENERIC_CREDENTIALS | ALWAYS_SHOW_UI | DO_NOT_PERSIST
    result = CredUIPromptForCredentialsW(info, StrPtr(target), 0, 0, _
        StrPtr(userBuffer), 513, StrPtr(passwordBuffer), 256, saveChecked, &H40082)
    If result = 1223 Then GoTo Cleanup
    If result <> 0 Then
        Err.Raise vbObjectError + 3540, , "凭据输入窗口失败：" & CStr(result)
    End If
    userName = Left$(userBuffer, InStr(userBuffer, vbNullChar) - 1)
    password = Left$(passwordBuffer, InStr(passwordBuffer, vbNullChar) - 1)
    PromptQueryCredential = (Len(Trim$(userName)) > 0 And Len(password) > 0)
Cleanup:
    passwordBuffer = String$(256, vbNullChar)
    If Not PromptQueryCredential Then password = vbNullString
    Exit Function
Failed:
    passwordBuffer = String$(256, vbNullChar)
    password = vbNullString
    Err.Raise vbObjectError + 3541, , "无法打开凭据输入窗口，请使用 Windows 凭据管理器配置。"
End Function

' 首次配置：把凭据写入 Windows 凭据管理器
' 密码只经标准输入传给 PowerShell 辅助进程，不出现在命令行、工作簿、配置或日志中
Public Sub ConfigureCredentialStore(Optional ByVal showSuccess As Boolean = True)
    Dim userName As String
    Dim password As String

    On Error GoTo ConfigFailed

    If Not PromptQueryCredential(userName, password) Then Exit Sub

    If WriteCredentialToWindowsManager(CRED_TARGET_NAME, userName, password) Then
        password = vbNullString
        ClearCredentialCache

        If showSuccess Then
            MsgBox "凭据已保存到 Windows 凭据管理器。" & vbCrLf & vbCrLf & _
                "目标名称：" & CRED_TARGET_NAME & vbCrLf & _
                "用户名：" & userName & vbCrLf & vbCrLf & _
                "后续查询将自动读取此凭据，无需再次输入。", vbInformation
        End If
    Else
        password = vbNullString
        If showSuccess Then
            MsgBox "保存凭据失败。" & vbCrLf & _
                "可以在 Windows 凭据管理器中手动添加通用凭据。" & vbCrLf & vbCrLf & _
                "目标名称：" & CRED_TARGET_NAME, vbExclamation
        End If
    End If

    Exit Sub

ConfigFailed:
    password = vbNullString
    MsgBox "凭据配置过程出错：" & Err.Description, vbCritical
End Sub

' 供设置界面调用：把账号密码直接写入 Windows 凭据管理器，不弹输入框。
' 密码只在本次调用的参数里出现，写入后立即清空运行时缓存以便下一轮生效；
' 失败返回 False，由调用方提示，不在任何路径回显密码。
Public Function SaveQueryCredential( _
    ByVal userName As String, ByVal password As String) As Boolean

    Dim saved As Boolean

    If Len(Trim$(userName)) = 0 Or Len(password) = 0 Then Exit Function

    saved = WriteCredentialToWindowsManager(CRED_TARGET_NAME, Trim$(userName), password)
    password = vbNullString
    If saved Then ClearCredentialCache

    SaveQueryCredential = saved
End Function

' 系统凭据管理器中的目标名称（设置界面提示用）
Public Function GetCredentialTargetName() As String
    GetCredentialTargetName = CRED_TARGET_NAME
End Function

' 当前实际生效的查询账号名（设置界面回填用，永不回显密码）
Public Function GetConfiguredQueryUserName() As String
    Dim cred As Object

    Set cred = LoadCredentialFromAnySource()
    If cred Is Nothing Then Exit Function
    GetConfiguredQueryUserName = CStr(cred("UserName"))
End Function

' 检查凭据是否已配置（共享凭据文件或系统凭据管理器任一可用即算已配置）
Public Function IsCredentialConfigured() As Boolean
    Dim cred As Object
    Set cred = LoadCredentialFromAnySource()
    If cred Is Nothing Then Exit Function
    IsCredentialConfigured = (Len(CStr(cred("UserName"))) > 0)
End Function

' 凭据来源描述（诊断用，只说来源，不带账号和密码）
Public Function GetCredentialSourceDescription() As String
    Dim cred As Object

    Set cred = LoadCredentialFromAnySource()
    If cred Is Nothing Then
        GetCredentialSourceDescription = "未配置"
        Exit Function
    End If

    Select Case CStr(cred("Source"))
        Case "SharedCredentialFile"
            GetCredentialSourceDescription = "共享凭据文件（" & GetSharedCredentialPath() & "）"
        Case "LocalCredentialModule"
            GetCredentialSourceDescription = "本地凭据模块（" & CRED_LOCAL_MODULE & "）"
        Case Else
            GetCredentialSourceDescription = "系统凭据管理器（" & CRED_TARGET_NAME & "）"
    End Select
End Function

' 按顺序取凭据，前者读不到才回退后者：
'   1) 共享凭据文件 credential.ini（改密只改一处，优先级最高）
'   2) 本地凭据模块 modQueryCredentialLocal（只需导入一个 .bas）
'   3) Windows 凭据管理器 EmissionReport_DeviceQuery
Private Function LoadCredentialFromAnySource() As Object
    Dim cred As Object

    Set cred = ReadCredentialFromSharedFile()
    If cred Is Nothing Then Set cred = ReadCredentialFromLocalModule()
    If cred Is Nothing Then Set cred = ReadCredentialFromWindowsManager(CRED_TARGET_NAME)

    Set LoadCredentialFromAnySource = cred
End Function

' 读取本地凭据模块。用 Application.Run 晚绑定调用：
' 没导入该模块的工作簿照常编译运行，只是这一步返回 Nothing 并回退下一来源。
' 失败路径不带出任何凭据内容。
Private Function ReadCredentialFromLocalModule() As Object
    Dim rawCredential As Object
    Dim userName As String
    Dim password As String
    Dim result As Object

    On Error Resume Next
    Set rawCredential = Application.Run( _
        "'" & ThisWorkbook.Name & "'!" & CRED_LOCAL_MODULE & ".GetLocalQueryCredential")
    Err.Clear
    On Error GoTo 0

    If rawCredential Is Nothing Then Exit Function

    On Error GoTo LocalModuleFailed
    userName = Trim$(CStr(rawCredential("UserName")))
    password = CStr(rawCredential("Password"))
    On Error GoTo 0

    If userName = vbNullString Then Exit Function

    Set result = CreateObject("Scripting.Dictionary")
    result.CompareMode = vbTextCompare
    result("UserName") = userName
    result("Password") = password
    result("PasswordAvailable") = (Len(password) > 0)
    result("Source") = "LocalCredentialModule"
    Set ReadCredentialFromLocalModule = result
    Exit Function

LocalModuleFailed:
    Set ReadCredentialFromLocalModule = Nothing
End Function

' 共享凭据文件的完整路径：与"已部署"的 bridge.vbs 同目录。
' 桥接脚本走内嵌释放时不把凭据带到本机缓存目录，否则共享盘上配好的账号会失效；
' 此时退回工作簿旁的 calibration_bridge 目录，共享盘部署与单工作簿部署都能命中。
Public Function GetSharedCredentialPath() As String
    Dim folderPath As String

    If mCredentialPathOverride <> vbNullString Then
        GetSharedCredentialPath = mCredentialPathOverride
        Exit Function
    End If

    folderPath = modCalibrationBridge.GetDeployedBridgeFolder()
    If Len(folderPath) = 0 Then Exit Function

    GetSharedCredentialPath = folderPath & CRED_FILE_NAME
End Function

' 仅供自测：把共享凭据文件指到临时路径，空字符串恢复默认
Public Sub OverrideSharedCredentialPath(ByVal filePath As String)
    mCredentialPathOverride = filePath
End Sub

' 读取共享凭据文件（UTF-8，key=value，; 和 # 开头为注释）。
' 文件不存在、读取出错或没有账号都返回 Nothing，由调用方回退系统凭据管理器。
' 任何失败路径都不把文件内容带进错误信息，避免密码进日志。
Private Function ReadCredentialFromSharedFile() As Object
    Dim filePath As String
    Dim fileText As String
    Dim lines As Variant
    Dim i As Long
    Dim lineText As String
    Dim separatorPos As Long
    Dim keyText As String
    Dim valueText As String
    Dim userName As String
    Dim password As String
    Dim result As Object

    On Error GoTo ReadFailed

    filePath = GetSharedCredentialPath()
    If filePath = vbNullString Then Exit Function
    If Not CreateObject("Scripting.FileSystemObject").FileExists(filePath) Then Exit Function

    fileText = ReadUtf8TextFile(filePath)
    If fileText = vbNullString Then Exit Function

    fileText = Replace(fileText, vbCrLf, vbLf)
    fileText = Replace(fileText, vbCr, vbLf)
    lines = Split(fileText, vbLf)
    fileText = vbNullString

    For i = LBound(lines) To UBound(lines)
        lineText = Trim$(CStr(lines(i)))
        If lineText <> vbNullString Then
            If Left$(lineText, 1) <> ";" And Left$(lineText, 1) <> "#" Then
                separatorPos = InStr(lineText, "=")
                If separatorPos > 1 Then
                    keyText = LCase$(Trim$(Left$(lineText, separatorPos - 1)))
                    valueText = Trim$(Mid$(lineText, separatorPos + 1))
                    Select Case keyText
                        Case "username", "user"
                            userName = valueText
                        Case "password", "pass"
                            password = valueText
                    End Select
                End If
            End If
        End If
    Next i

    Erase lines
    If userName = vbNullString Then Exit Function

    Set result = CreateObject("Scripting.Dictionary")
    result.CompareMode = vbTextCompare
    result("UserName") = userName
    result("Password") = password
    result("PasswordAvailable") = (Len(password) > 0)
    result("Source") = "SharedCredentialFile"
    Set ReadCredentialFromSharedFile = result
    Exit Function

ReadFailed:
    Set ReadCredentialFromSharedFile = Nothing
End Function

' 按 UTF-8 读取文本文件（自动跳过 BOM）
Private Function ReadUtf8TextFile(ByVal filePath As String) As String
    Dim stream As Object

    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 2
    stream.Charset = "utf-8"
    stream.Open
    stream.LoadFromFile filePath
    ReadUtf8TextFile = stream.ReadText(-1)
    stream.Close
End Function

' 获取当前凭据（运行时缓存优先，其次共享凭据文件，最后系统凭据管理器）
' 返回 Dictionary：UserName, Password, PasswordAvailable；Nothing 表示凭据不可用
' 同一轮内只读取一次：读取失败的结果同样缓存，避免每个设备都重新启动 PowerShell
Public Function GetQueryCredential() As Object
    If mCredentialLoaded Then
        Set GetQueryCredential = mRuntimeCredential
        Exit Function
    End If

    Set mRuntimeCredential = LoadCredentialFromAnySource()
    mCredentialLoaded = True

    Set GetQueryCredential = mRuntimeCredential
End Function

' 清除运行时凭据缓存
Public Sub ClearCredentialCache()
    mCredentialLoaded = False
    Set mRuntimeCredential = Nothing
End Sub

' 仅供离线自测：用给定凭据替换本轮运行时凭据缓存，不读写 Windows 凭据管理器。
' 用户名为空表示模拟“凭据不可用”；下一次 InitializeQueryAdapters 或
' ClearCredentialCache 会清除该覆盖。
Public Sub OverrideRoundCredential(ByVal userName As String, ByVal password As String)
    Dim credential As Object

    mCredentialLoaded = True
    If Len(userName) = 0 Then
        Set mRuntimeCredential = Nothing
        Exit Sub
    End If

    Set credential = CreateObject("Scripting.Dictionary")
    credential.CompareMode = vbTextCompare
    credential("UserName") = userName
    credential("Password") = password
    credential("PasswordAvailable") = (Len(password) > 0)
    credential("Source") = "SelfTestOverride"
    Set mRuntimeCredential = credential
End Sub

' ---- Windows 凭据管理器读写（PowerShell + CredRead/CredWrite） ----

' 写入通用凭据。用户名和密码以 Base64 形式嵌入脚本正文，脚本经标准输入送入
' PowerShell，因此不会出现在命令行参数、临时文件或日志中。
Private Function WriteCredentialToWindowsManager( _
    ByVal targetName As String, _
    ByVal userName As String, _
    ByVal password As String) As Boolean

    Dim script As String
    Dim stdOutText As String
    Dim exitCode As Long

    script = BuildCredentialTypeScript()
    script = script & "$t = " & PowerShellDecodeExpression(targetName) & vbCrLf
    script = script & "$u = " & PowerShellDecodeExpression(userName) & vbCrLf
    script = script & "$p = " & PowerShellDecodeExpression(password) & vbCrLf
    script = script & "if ([ErCredStore]::Save($t, $u, $p)) { exit 0 } else { exit 1 }" & vbCrLf

    exitCode = RunPowerShellScript(script, stdOutText)
    script = vbNullString

    WriteCredentialToWindowsManager = (exitCode = 0)
End Function

' 读取通用凭据，返回 Dictionary：UserName, Password, PasswordAvailable, Source
' 返回 Nothing 表示凭据不存在或不可读
Private Function ReadCredentialFromWindowsManager( _
    ByVal targetName As String) As Object

    Dim script As String
    Dim stdOutText As String
    Dim exitCode As Long
    Dim decoded As String
    Dim separatorPos As Long
    Dim userName As String
    Dim password As String
    Dim result As Object

    script = BuildCredentialTypeScript()
    script = script & "$t = " & PowerShellDecodeExpression(targetName) & vbCrLf
    script = script & "$r = [ErCredStore]::Load($t)" & vbCrLf
    script = script & "if ($r.Length -eq 0) { exit 2 }" & vbCrLf
    script = script & "[Console]::Out.Write(" & _
        "[Convert]::ToBase64String([Text.Encoding]::Unicode.GetBytes($r)))" & vbCrLf
    script = script & "exit 0" & vbCrLf

    exitCode = RunPowerShellScript(script, stdOutText)
    If exitCode <> 0 Then Exit Function

    decoded = FromBase64Unicode(Trim$(stdOutText))
    If decoded = vbNullString Then Exit Function

    separatorPos = InStr(1, decoded, ChrW$(1))
    If separatorPos = 0 Then
        userName = decoded
    Else
        userName = Left$(decoded, separatorPos - 1)
        password = Mid$(decoded, separatorPos + 1)
    End If
    decoded = vbNullString

    Set result = CreateObject("Scripting.Dictionary")
    result.CompareMode = vbTextCompare
    result("UserName") = userName
    result("Password") = password
    result("PasswordAvailable") = (Len(password) > 0)
    result("Source") = "WindowsCredentialManager"

    Set ReadCredentialFromWindowsManager = result
End Function

' CredRead/CredWrite 的 P/Invoke 声明，供上面两个函数共用
Private Function BuildCredentialTypeScript() As String
    Dim s As String

    s = "$ErrorActionPreference = 'Stop'" & vbCrLf
    s = s & "if (-not ('ErCredStore' -as [type])) {" & vbCrLf
    s = s & "Add-Type -TypeDefinition @'" & vbCrLf
    s = s & "using System;" & vbCrLf
    s = s & "using System.Runtime.InteropServices;" & vbCrLf
    s = s & "public class ErCredStore {" & vbCrLf
    s = s & "  [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]" & vbCrLf
    s = s & "  public struct CRED {" & vbCrLf
    s = s & "    public uint Flags; public uint Type; public IntPtr TargetName;" & vbCrLf
    s = s & "    public IntPtr Comment; public long LastWritten;" & vbCrLf
    s = s & "    public uint CredentialBlobSize; public IntPtr CredentialBlob;" & vbCrLf
    s = s & "    public uint Persist; public uint AttributeCount; public IntPtr Attributes;" & vbCrLf
    s = s & "    public IntPtr TargetAlias; public IntPtr UserName;" & vbCrLf
    s = s & "  }" & vbCrLf
    s = s & "  [DllImport(""advapi32.dll"", EntryPoint = ""CredWriteW""," & vbCrLf
    s = s & "    CharSet = CharSet.Unicode, SetLastError = true)]" & vbCrLf
    s = s & "  private static extern bool CredWriteW(ref CRED cred, uint flags);" & vbCrLf
    s = s & "  [DllImport(""advapi32.dll"", EntryPoint = ""CredReadW""," & vbCrLf
    s = s & "    CharSet = CharSet.Unicode, SetLastError = true)]" & vbCrLf
    s = s & "  private static extern bool CredReadW(string target, uint type," & vbCrLf
    s = s & "    uint flags, out IntPtr cred);" & vbCrLf
    s = s & "  [DllImport(""advapi32.dll"", EntryPoint = ""CredFree"")]" & vbCrLf
    s = s & "  private static extern void CredFree(IntPtr cred);" & vbCrLf
    s = s & "  public static bool Save(string target, string user, string pwd) {" & vbCrLf
    s = s & "    byte[] blob = System.Text.Encoding.Unicode.GetBytes(pwd);" & vbCrLf
    s = s & "    CRED c = new CRED();" & vbCrLf
    s = s & "    c.Type = 1; c.Persist = 2;" & vbCrLf
    s = s & "    c.TargetName = Marshal.StringToCoTaskMemUni(target);" & vbCrLf
    s = s & "    c.UserName = Marshal.StringToCoTaskMemUni(user);" & vbCrLf
    s = s & "    c.CredentialBlob = Marshal.AllocCoTaskMem(blob.Length);" & vbCrLf
    s = s & "    Marshal.Copy(blob, 0, c.CredentialBlob, blob.Length);" & vbCrLf
    s = s & "    c.CredentialBlobSize = (uint)blob.Length;" & vbCrLf
    s = s & "    try { return CredWriteW(ref c, 0); }" & vbCrLf
    s = s & "    finally {" & vbCrLf
    s = s & "      Array.Clear(blob, 0, blob.Length);" & vbCrLf
    s = s & "      Marshal.FreeCoTaskMem(c.TargetName);" & vbCrLf
    s = s & "      Marshal.FreeCoTaskMem(c.UserName);" & vbCrLf
    s = s & "      Marshal.FreeCoTaskMem(c.CredentialBlob);" & vbCrLf
    s = s & "    }" & vbCrLf
    s = s & "  }" & vbCrLf
    s = s & "  public static string Load(string target) {" & vbCrLf
    s = s & "    IntPtr p = IntPtr.Zero;" & vbCrLf
    s = s & "    if (!CredReadW(target, 1, 0, out p)) { return """"; }" & vbCrLf
    s = s & "    try {" & vbCrLf
    s = s & "      CRED c = (CRED)Marshal.PtrToStructure(p, typeof(CRED));" & vbCrLf
    s = s & "      string u = c.UserName == IntPtr.Zero ? """" :" & vbCrLf
    s = s & "        Marshal.PtrToStringUni(c.UserName);" & vbCrLf
    s = s & "      string w = """";" & vbCrLf
    s = s & "      if (c.CredentialBlobSize > 1 && c.CredentialBlob != IntPtr.Zero) {" & vbCrLf
    s = s & "        w = Marshal.PtrToStringUni(c.CredentialBlob," & vbCrLf
    s = s & "          (int)(c.CredentialBlobSize / 2));" & vbCrLf
    s = s & "      }" & vbCrLf
    s = s & "      return u + """" + w;" & vbCrLf
    s = s & "    } finally { CredFree(p); }" & vbCrLf
    s = s & "  }" & vbCrLf
    s = s & "}" & vbCrLf
    s = s & "'@" & vbCrLf
    s = s & "}" & vbCrLf

    BuildCredentialTypeScript = s
End Function

' 生成一段 PowerShell 表达式，把 Base64 还原为原始字符串
' 用它传递用户名和密码，脚本正文保持纯 ASCII，且不经过命令行或磁盘
Private Function PowerShellDecodeExpression(ByVal value As String) As String
    PowerShellDecodeExpression = _
        "[Text.Encoding]::Unicode.GetString([Convert]::FromBase64String('" & _
        ToBase64Unicode(value) & "'))"
End Function

' 通过标准输入执行 PowerShell 脚本，返回退出码；-1 表示启动失败或等待超时
Private Function RunPowerShellScript( _
    ByVal scriptText As String, _
    ByRef stdOutText As String) As Long

    Dim wshShell As Object
    Dim execObj As Object
    Dim startTime As Double
    Dim elapsed As Double

    stdOutText = vbNullString
    RunPowerShellScript = -1

    On Error GoTo RunFailed

    Set wshShell = CreateObject("WScript.Shell")
    Set execObj = wshShell.Exec( _
        "powershell.exe -NoProfile -NonInteractive -ExecutionPolicy Bypass -Command -")

    execObj.StdIn.Write scriptText & vbCrLf
    execObj.StdIn.Close

    startTime = Timer

    Do While execObj.Status = 0
        DoEvents
        elapsed = Timer - startTime
        If elapsed < 0 Then elapsed = elapsed + 86400# ' 跨午夜
        If elapsed > HELPER_WAIT_LIMIT_SECONDS Then
            execObj.Terminate
            Exit Function
        End If
    Loop

    stdOutText = execObj.StdOut.ReadAll
    RunPowerShellScript = execObj.exitCode
    Exit Function

RunFailed:
    RunPowerShellScript = -1
End Function

' ---- Base64 编解码（UTF-16LE），同时供离线自测验证往返 ----

Public Function ToBase64Unicode(ByVal value As String) As String
    Dim node As Object
    Dim bytes() As Byte

    If Len(value) = 0 Then Exit Function

    bytes = value
    Set node = CreateBase64Node()
    If node Is Nothing Then Exit Function

    node.nodeTypedValue = bytes
    ToBase64Unicode = Replace(Replace(node.Text, vbCr, vbNullString), vbLf, vbNullString)
End Function

Public Function FromBase64Unicode(ByVal encoded As String) As String
    Dim node As Object
    Dim bytes() As Byte
    Dim i As Long
    Dim codePoint As Long
    Dim resultText As String

    If Len(encoded) = 0 Then Exit Function

    Set node = CreateBase64Node()
    If node Is Nothing Then Exit Function

    On Error GoTo DecodeFailed
    node.Text = encoded
    bytes = node.nodeTypedValue

    For i = LBound(bytes) To UBound(bytes) - 1 Step 2
        codePoint = CLng(bytes(i)) + CLng(bytes(i + 1)) * 256
        If codePoint > 32767 Then codePoint = codePoint - 65536
        resultText = resultText & ChrW$(codePoint)
    Next i

    FromBase64Unicode = resultText
    Exit Function

DecodeFailed:
    FromBase64Unicode = vbNullString
End Function

Private Function CreateBase64Node() As Object
    Dim doc As Object

    On Error Resume Next
    Set doc = CreateObject("MSXML2.DOMDocument.6.0")
    If doc Is Nothing Then Set doc = CreateObject("MSXML2.DOMDocument")
    On Error GoTo 0

    If doc Is Nothing Then Exit Function

    Set CreateBase64Node = doc.createElement("b64")
    CreateBase64Node.DataType = "bin.base64"
End Function

' ============ 适配器查询接口 ============

' 通过已注册适配器执行设备查询
' 统一返回 modDeviceExpiryRefresh.CreateQueryResult 的查询结果格式：
' 任一环节未就绪都返回 ADAPTER_NOT_READY，不返回适配器内部结构
Public Function QueryDeviceViaAdapter( _
    ByVal deviceNumber As String, _
    ByVal deviceInfo As Object) As Object

    Dim credResult As Object
    Dim authResult As Object
    Dim dateSourceParams As Object
    Dim queryAdapterResult As Object
    Dim queryResult As Object

    If mAdapterRegistry Is Nothing Then
        Set QueryDeviceViaAdapter = NotReadyQueryResult( _
            deviceNumber, "适配器注册表未初始化，请先调用 InitializeQueryAdapters。")
        Exit Function
    End If

    ' 第一步：凭据适配器
    ' 生产模式由独立进程完成凭据读取、认证、固定查询和二进制解码。
    If mUseRealAdapters Then
        Set QueryDeviceViaAdapter = modCalibrationBridge.QueryDevice(deviceNumber)
        Exit Function
    End If

    Set credResult = ExecuteCredentialAdapter()
    If Not IsAdapterReady(credResult) Then
        Set QueryDeviceViaAdapter = NotReadyQueryResult( _
            deviceNumber, "凭据适配器未就绪：" & AdapterMessageOf(credResult))
        Exit Function
    End If

    ' 第二步：认证适配器
    Set authResult = ExecuteAuthAdapter(credResult)
    If Not IsAdapterReady(authResult) Then
        Set QueryDeviceViaAdapter = NotReadyQueryResult( _
            deviceNumber, "认证适配器未就绪：" & AdapterMessageOf(authResult))
        Exit Function
    End If

    ' 第三步：日期来源映射
    Set dateSourceParams = ExecuteDateSourceMapper(deviceNumber, deviceInfo)
    If Not IsAdapterReady(dateSourceParams) Then
        Set QueryDeviceViaAdapter = NotReadyQueryResult( _
            deviceNumber, "日期来源映射器未就绪：" & AdapterMessageOf(dateSourceParams))
        Exit Function
    End If

    ' 第四步：查询适配器
    Set queryAdapterResult = ExecuteQueryAdapter(deviceNumber, deviceInfo, dateSourceParams)
    If Not IsAdapterReady(queryAdapterResult) Then
        Set QueryDeviceViaAdapter = NotReadyQueryResult( _
            deviceNumber, "查询适配器未就绪：" & AdapterMessageOf(queryAdapterResult))
        Exit Function
    End If

    If Not queryAdapterResult.Exists("QueryResult") Then
        Set QueryDeviceViaAdapter = NotReadyQueryResult( _
            deviceNumber, "查询适配器未返回查询结果。")
        Exit Function
    End If

    Set queryResult = queryAdapterResult("QueryResult")
    If queryResult Is Nothing Then
        Set QueryDeviceViaAdapter = NotReadyQueryResult( _
            deviceNumber, "查询适配器返回空的查询结果。")
        Exit Function
    End If

    Set QueryDeviceViaAdapter = queryResult
End Function

Private Function IsAdapterReady(ByVal adapterResult As Object) As Boolean
    If adapterResult Is Nothing Then Exit Function
    If Not adapterResult.Exists("AdapterStatus") Then Exit Function
    IsAdapterReady = (CStr(adapterResult("AdapterStatus")) = ADAPTER_READY)
End Function

Private Function AdapterMessageOf(ByVal adapterResult As Object) As String
    If adapterResult Is Nothing Then
        AdapterMessageOf = "适配器返回空结果。"
        Exit Function
    End If
    If Not adapterResult.Exists("AdapterMessage") Then Exit Function
    AdapterMessageOf = CStr(adapterResult("AdapterMessage"))
End Function

Private Function NotReadyQueryResult( _
    ByVal deviceNumber As String, _
    ByVal message As String) As Object

    Set NotReadyQueryResult = modDeviceExpiryRefresh.CreateQueryResult( _
        deviceNumber, modDeviceExpiryRefresh.QS_ADAPTER_NOT_READY, , False, message)
End Function

' ============ 凭据适配器实现 ============

Private Function ExecuteCredentialAdapter() As Object
    Dim implKey As String
    implKey = CStr(mAdapterRegistry(ADAPTER_TYPE_CREDENTIAL))

    Select Case implKey
        Case IMPL_CONTROLLED_CREDENTIAL
            Set ExecuteCredentialAdapter = ControlledCredentialAdapter()
        Case Else
            Set ExecuteCredentialAdapter = AdapterNotReadyResult( _
                ADAPTER_TYPE_CREDENTIAL, "未知凭据适配器实现：" & implKey)
    End Select
End Function

' 受控凭据适配器——模拟凭据已就绪，仅离线自测使用
Private Function ControlledCredentialAdapter() As Object
    Dim result As Object

    If Not IsControlledModeEnabled() Then
        Set ControlledCredentialAdapter = AdapterNotReadyResult( _
            ADAPTER_TYPE_CREDENTIAL, "受控模拟未开启，不提供模拟凭据。")
        Exit Function
    End If

    Set result = CreateObject("Scripting.Dictionary")
    result.CompareMode = vbTextCompare
    result("AdapterStatus") = ADAPTER_READY
    result("AdapterType") = ADAPTER_TYPE_CREDENTIAL
    result("AdapterImpl") = IMPL_CONTROLLED_CREDENTIAL
    result("UserName") = "controlled_user"
    result("PasswordAvailable") = True
    result("AdapterMessage") = "受控凭据适配器：模拟凭据已就绪。"
    Set ControlledCredentialAdapter = result
End Function

' 生产凭据由桥接进程直接读取，不再经适配器字典传递。

' ============ 认证适配器实现 ============

Private Function ExecuteAuthAdapter(ByVal credResult As Object) As Object
    Dim implKey As String
    implKey = CStr(mAdapterRegistry(ADAPTER_TYPE_AUTH))

    Select Case implKey
        Case IMPL_CONTROLLED_AUTH
            Set ExecuteAuthAdapter = ControlledAuthAdapter(credResult)
        Case Else
            Set ExecuteAuthAdapter = AdapterNotReadyResult( _
                ADAPTER_TYPE_AUTH, "未知认证适配器实现：" & implKey)
    End Select
End Function

' 受控认证适配器——模拟会话已建立，仅离线自测使用
Private Function ControlledAuthAdapter(ByVal credResult As Object) As Object
    Dim result As Object

    If Not IsControlledModeEnabled() Then
        Set ControlledAuthAdapter = AdapterNotReadyResult( _
            ADAPTER_TYPE_AUTH, "受控模拟未开启，不提供模拟会话。")
        Exit Function
    End If

    Set result = CreateObject("Scripting.Dictionary")
    result.CompareMode = vbTextCompare
    result("AdapterStatus") = ADAPTER_READY
    result("AdapterType") = ADAPTER_TYPE_AUTH
    result("AdapterImpl") = IMPL_CONTROLLED_AUTH
    result("SessionExpiry") = DateAdd("n", 30, Now)
    result("AdapterMessage") = "受控认证适配器：模拟会话已建立。"
    Set ControlledAuthAdapter = result
End Function

' ============ 日期来源映射器 ============

Private Function ExecuteDateSourceMapper( _
    ByVal deviceNumber As String, _
    ByVal deviceInfo As Object) As Object

    Dim implKey As String
    implKey = CStr(mAdapterRegistry(ADAPTER_TYPE_DATE_MAPPER))

    Select Case implKey
        Case IMPL_CONTROLLED_MAPPER
            Set ExecuteDateSourceMapper = ControlledDateSourceMapper(deviceNumber)
        Case Else
            Set ExecuteDateSourceMapper = AdapterNotReadyResult( _
                ADAPTER_TYPE_DATE_MAPPER, "未知日期来源映射器实现：" & implKey)
    End Select
End Function

' 受控日期来源映射器：按编号后缀模拟"特殊标志设备"，仅离线自测使用
Private Function ControlledDateSourceMapper(ByVal deviceNumber As String) As Object
    Dim result As Object

    If Not IsControlledModeEnabled() Then
        Set ControlledDateSourceMapper = AdapterNotReadyResult( _
            ADAPTER_TYPE_DATE_MAPPER, "受控模拟未开启，不提供模拟日期来源。")
        Exit Function
    End If

    Set result = CreateObject("Scripting.Dictionary")
    result.CompareMode = vbTextCompare
    result("AdapterStatus") = ADAPTER_READY
    result("AdapterType") = ADAPTER_TYPE_DATE_MAPPER
    result("AdapterImpl") = IMPL_CONTROLLED_MAPPER

    ' 对应附件规则：jddw2 = 3 → bzyqb.yqrq；其他 → bzyqsyb_max_view.yxrq
    If InStr(1, deviceNumber, "-SP", vbTextCompare) > 0 Then
        result("DateSource") = "bzyqb.yqrq"
        result("DateSourceDescription") = "特殊标志设备（jddw2=3）：取 bzyqb.yqrq"
        result("IsSpecialDevice") = True
    Else
        result("DateSource") = "bzyqsyb_max_view.yxrq"
        result("DateSourceDescription") = "普通设备（jddw2<>3）：取 bzyqsyb_max_view.yxrq"
        result("IsSpecialDevice") = False
    End If

    result("AdapterMessage") = "受控日期来源映射：" & CStr(result("DateSourceDescription"))

    Set ControlledDateSourceMapper = result
End Function

' 生产日期来源选择已移至桥接程序固定查询。

' ============ 查询适配器实现 ============

Private Function ExecuteQueryAdapter( _
    ByVal deviceNumber As String, _
    ByVal deviceInfo As Object, _
    ByVal dateSourceParams As Object) As Object

    Dim implKey As String
    implKey = CStr(mAdapterRegistry(ADAPTER_TYPE_QUERY))

    Select Case implKey
        Case IMPL_CONTROLLED_QUERY
            Set ExecuteQueryAdapter = ControlledQueryAdapter( _
                deviceNumber, deviceInfo, dateSourceParams)
        Case Else
            Set ExecuteQueryAdapter = AdapterNotReadyResult( _
                ADAPTER_TYPE_QUERY, "未知查询适配器实现：" & implKey)
    End Select
End Function

' 受控查询适配器——委托给 modDeviceExpiryRefresh 的受控查询场景
Private Function ControlledQueryAdapter( _
    ByVal deviceNumber As String, _
    ByVal deviceInfo As Object, _
    ByVal dateSourceParams As Object) As Object

    Dim queryResult As Object
    Dim result As Object

    If Not IsControlledModeEnabled() Then
        Set ControlledQueryAdapter = AdapterNotReadyResult( _
            ADAPTER_TYPE_QUERY, "受控模拟未开启，不提供模拟查询结果。")
        Exit Function
    End If

    Set queryResult = modDeviceExpiryRefresh.ControlledQueryExtension(deviceNumber, deviceInfo)

    Set result = CreateObject("Scripting.Dictionary")
    result.CompareMode = vbTextCompare
    result("AdapterStatus") = ADAPTER_READY
    result("AdapterType") = ADAPTER_TYPE_QUERY
    result("AdapterImpl") = IMPL_CONTROLLED_QUERY

    If queryResult Is Nothing Then
        Set result("QueryResult") = modDeviceExpiryRefresh.CreateQueryResult( _
            deviceNumber, modDeviceExpiryRefresh.QS_QUERY_FAILED, , False, _
            "受控查询适配器：查询结果为空。")
        result("AdapterMessage") = "受控查询适配器：查询返回空结果。"
    Else
        Set result("QueryResult") = queryResult
        result("AdapterMessage") = "受控查询适配器：查询已返回结果。"
    End If

    If Not dateSourceParams Is Nothing Then
        If dateSourceParams.Exists("DateSource") Then
            result("DateSource") = CStr(dateSourceParams("DateSource"))
            result("IsSpecialDevice") = CBool(dateSourceParams("IsSpecialDevice"))
        End If
    End If

    Set ControlledQueryAdapter = result
End Function

' ============ 适配器未就绪结果 ============

' 创建适配器未就绪结果：未知或缺失的环节一律显式报错，不猜造默认成功
Private Function AdapterNotReadyResult( _
    ByVal adapterType As String, _
    ByVal message As String) As Object

    Dim result As Object
    Set result = CreateObject("Scripting.Dictionary")
    result.CompareMode = vbTextCompare
    result("AdapterStatus") = ADAPTER_NOT_READY
    result("AdapterType") = adapterType
    result("AdapterMessage") = message

    Set AdapterNotReadyResult = result
End Function

' ============ 时间预算管理 ============

' 启动整轮时间预算（一轮 = 一次报告校对执行）
' totalMs: 整轮预算毫秒数（默认 30000ms = 30s）
' 默认值与 modDeviceExpiryRefresh.DEFAULT_ROUND_BUDGET_MS 保持一致
Public Sub StartRoundBudget(Optional ByVal totalMs As Long = 30000)
    mBudgetStartTime = Timer
    mBudgetTotalMs = totalMs
    mBudgetExpired = False
    mBudgetStarted = True
End Sub

' 本进程是否已经启动过整轮预算
Public Function IsRoundBudgetStarted() As Boolean
    IsRoundBudgetStarted = mBudgetStarted
End Function

' 检查整轮预算是否已耗尽
Public Function IsRoundBudgetExpired() As Boolean
    If mBudgetExpired Then
        IsRoundBudgetExpired = True
        Exit Function
    End If

    If GetRoundElapsedMs() >= mBudgetTotalMs Then
        mBudgetExpired = True
        IsRoundBudgetExpired = True
    End If
End Function

' 获取整轮已用时间（毫秒）
Public Function GetRoundElapsedMs() As Long
    Dim elapsedSec As Double
    elapsedSec = Timer - mBudgetStartTime
    If elapsedSec < 0 Then elapsedSec = elapsedSec + 86400# ' 跨午夜
    GetRoundElapsedMs = CLng(elapsedSec * 1000)
End Function

' 获取整轮剩余预算毫秒数
Public Function GetRoundRemainingMs() As Long
    Dim remaining As Long
    remaining = mBudgetTotalMs - GetRoundElapsedMs()
    If remaining < 0 Then remaining = 0
    GetRoundRemainingMs = remaining
End Function

' 获取整轮预算总毫秒数
Public Function GetRoundTotalBudgetMs() As Long
    GetRoundTotalBudgetMs = mBudgetTotalMs
End Function

' 单次连接预算（默认 3s）：剩余整轮预算不足以完成一次连接时返回 True
Public Function IsConnectionBudgetExpired( _
    Optional ByVal connectionTimeoutMs As Long = 3000) As Boolean

    If IsRoundBudgetExpired() Then
        IsConnectionBudgetExpired = True
        Exit Function
    End If

    IsConnectionBudgetExpired = (GetRoundRemainingMs() < connectionTimeoutMs)
End Function

' 单次响应预算（默认 5s）：剩余整轮预算不足以等待一次响应时返回 True
Public Function IsResponseBudgetExpired( _
    Optional ByVal responseTimeoutMs As Long = 5000) As Boolean

    If IsRoundBudgetExpired() Then
        IsResponseBudgetExpired = True
        Exit Function
    End If

    IsResponseBudgetExpired = (GetRoundRemainingMs() < responseTimeoutMs)
End Function

' 在预算内等待，预算耗尽返回 False；用于受控测试模拟连接与响应等待
Public Function WaitWithinBudget(ByVal waitMs As Long) As Boolean
    Dim remaining As Long
    Dim startTick As Double
    Dim elapsed As Double

    remaining = GetRoundRemainingMs()
    If remaining <= 0 Then Exit Function

    If waitMs > remaining Then waitMs = remaining

    startTick = Timer

    Do
        elapsed = (Timer - startTick) * 1000
        If elapsed < 0 Then elapsed = elapsed + 86400000# ' 跨午夜
        If elapsed >= waitMs Then Exit Do

        If IsRoundBudgetExpired() Then Exit Function

        DoEvents
    Loop

    WaitWithinBudget = True
End Function

' 预算检查点：已耗尽时返回标准查询结果，充足时返回 Nothing
Public Function CheckBudgetAtCheckpoint( _
    ByVal deviceNumber As String, _
    ByVal checkpointName As String) As Object

    If Not IsRoundBudgetExpired() Then Exit Function

    Set CheckBudgetAtCheckpoint = modDeviceExpiryRefresh.CreateQueryResult( _
        deviceNumber, modDeviceExpiryRefresh.QS_QUERY_FAILED, , False, _
        "整轮查询预算已耗尽（" & CStr(mBudgetTotalMs) & "ms），" & _
        "在【" & checkpointName & "】阶段到达上限。未完成设备保留原值。")
End Function

' ============ 描述信息 ============

' 获取当前适配器配置描述（用于文档和日志）
Public Function GetAdapterConfigDescription() As String
    Dim sb As String

    sb = "查询适配器配置：" & vbCrLf
    sb = sb & "  - 模式：" & _
        IIf(mUseRealAdapters, "真实适配器（默认）", "受控适配器（离线自测）") & vbCrLf

    If Not mAdapterRegistry Is Nothing Then
        sb = sb & "  - 凭据适配器：" & CStr(mAdapterRegistry(ADAPTER_TYPE_CREDENTIAL)) & vbCrLf
        sb = sb & "  - 认证适配器：" & CStr(mAdapterRegistry(ADAPTER_TYPE_AUTH)) & vbCrLf
        sb = sb & "  - 查询适配器：" & CStr(mAdapterRegistry(ADAPTER_TYPE_QUERY)) & vbCrLf
        sb = sb & "  - 日期映射器：" & CStr(mAdapterRegistry(ADAPTER_TYPE_DATE_MAPPER)) & vbCrLf
    End If

    sb = sb & "  - 凭据来源：" & GetCredentialSourceDescription() & vbCrLf
    sb = sb & "  - 整轮预算：" & CStr(mBudgetTotalMs) & "ms" & vbCrLf
    sb = sb & "  - 已用时间：" & CStr(GetRoundElapsedMs()) & "ms"

    GetAdapterConfigDescription = sb
End Function

' 获取未就绪适配器列表（供票据 09 参考）
Public Function GetNotReadyAdapterInfo() As String
    GetNotReadyAdapterInfo = _
        "生产查询由 CalibrationBridge.Authentication、CalibrationBridge.DeviceQuery" & _
        " 和 CalibrationBridge.EffectiveExpiryDate 实现。" & vbCrLf & _
        "需部署 calibration_bridge\bridge.vbs（Windows 脚本宿主执行，无需 Python）、" & _
        "配置本机凭据，并在可达内网验证单设备查询。"
End Function
