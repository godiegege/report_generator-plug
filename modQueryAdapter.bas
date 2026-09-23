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
' 本模块每轮各读取一次接入（Bootstrap）凭据和业务凭据并交给桥接进程；
' 两层认证、固定参数化查询、日期来源选择和 zlib/MessagePack/MIDAS 解码
' 均由桥接程序完成。接入凭据只用于握手，业务密码只在桥接进程内本地比对。
' 接入凭据内置了官方客户端使用的默认值，现场通常只需配置业务账号。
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
' 业务账号：查询 rsb 用户记录并在本地校验密码时使用
Private Const CRED_TARGET_NAME As String = "EmissionReport_DeviceQuery"

' 接入（Bootstrap）账号：只用于 /api/dssAuthentication/shake 握手，
' 与业务账号分开保存，业务密码绝不参与握手。
Private Const BOOTSTRAP_CRED_TARGET_NAME As String = "QYMIS_BOOTSTRAP"
' 单值密钥（PromptSecret/SaveSecret）在凭据中的用户名，仅作标签
Private Const SECRET_USER_NAME As String = "API Key"

' ---- 内置默认接入账号 ----
' 官方客户端向 /api/dssAuthentication/shake 握手用的是程序内置的接入凭据，
' 各工位相同（2026-09-15 抓取客户端流量并在 192.168.133.24 在线联调确认）。
' 因此作为最低优先级的默认值内置：现场只需填业务账号，不必再配接入账号，
' 工作表的接入账号输入区也随之取消（见下面的工作表凭据输入区）。
' 共享凭据文件、本地凭据模块或凭据管理器任一配置了接入账号即覆盖本默认值。
' 注意本模块随仓库入库，这组凭据会随源码一起分发；接入账号变更时改这两个常量并重新导入。
Private Const BUILTIN_BOOTSTRAP_USER As String = "001"
Private Const BUILTIN_BOOTSTRAP_PASSWORD As String = "123"

' ---- 共享凭据文件名（与 bridge.vbs 同目录，部署一次全员可用） ----
' 该文件明文保存查询账号，必须留在内网部署目录里：
' 不入 Git（见 .gitignore）、不随工作簿分发、不写进任何日志。
Private Const CRED_FILE_NAME As String = "credential.ini"

' ---- 本地凭据模块名（只需导入一个 .bas，无需额外配置文件） ----
' 该模块明文保存账号，已加入 .gitignore；未导入时自动跳过，不影响编译。
Private Const CRED_LOCAL_MODULE As String = "modQueryCredentialLocal"

' ---- 工作表凭据输入区（自动化设置表第 9 行） ----
' 多个工位共用同一套账号时，填在随工作簿分发的表里就能一处配置、全员可用，
' 因此优先级排在其余来源之前。代价是密码以明文留在工作簿内：本工作簿不得外发。
' 出具产物（工作版与归档版）由 modEmissionReportCore 清掉这两格并复查，不带出凭据。
' 不想让密码落在表里就把两格留空，自动回退共享凭据文件、本地凭据模块和
' Windows 凭据管理器。
' 表里只填业务账号：接入账号有内置默认值（见 BUILTIN_BOOTSTRAP_USER），
' 上一版第 10 行的接入账号输入区已取消，第 10 行整行是状态行，不再作为凭据来源读取；
' 确需覆盖接入账号时用共享凭据文件、本地凭据模块或 QYMIS_BOOTSTRAP。
Private Const CRED_SHEET_UNITS As String = "81EA,52A8,5316,8BBE,7F6E"
Private Const CRED_SHEET_LEGACY_NAME As String = "AutomationSettings"
Private Const CRED_SHEET_USER_CELL As String = "B9"
Private Const CRED_SHEET_PASSWORD_CELL As String = "D9"

' ---- 外部进程等待上限（秒），防止 PowerShell 卡住整轮校对 ----
Private Const HELPER_WAIT_LIMIT_SECONDS As Double = 20#

' ---- 适配器注册表 ----
Private mAdapterRegistry As Object ' Dictionary(adapterType -> adapterImplKey)

' ---- 时间预算状态 ----
' 整轮查询预算只计"花在查询上的时间"：这条预算挡的是计量系统慢，不是记录单大。
' 记录单扫描是本机 Excel 遍历单元格，再慢也会自己结束，不该把查询额度吃掉；
' 反过来查询耗时也不计入记录单扫描预算（见
' modDeviceExpiryRefresh.GetCalibrationScanElapsedMs）。两个预算各自只计自己
' 那一类时间，互不侵占——共用一段墙钟时，一次慢查询会把扫描预算一并吃光。
Private mBudgetTotalMs As Long
Private mBudgetExpired As Boolean
Private mBudgetStarted As Boolean
' 查询计时段：mQueryElapsedMs 是已结束计时段的累计毫秒，mQuerySegmentStart 是
' 当前计时段起点（仅 mQuerySegmentDepth > 0 时有效）。嵌套调用按最外层计时，
' 不重复累计。
Private mQueryElapsedMs As Double
Private mQuerySegmentStart As Double
Private mQuerySegmentDepth As Long

' ---- 共享凭据文件路径覆盖（仅供自测，避免写生产部署目录） ----
Private mCredentialPathOverride As String

' ---- 工作表凭据来源覆盖（仅供自测，避免依赖真实的自动化设置表） ----
Private mCredentialSheetOverride As Object
Private mCredentialWorkbookOverride As Workbook

' ---- 内置默认接入账号开关（仅供自测，验证其余来源都缺失时的失败路径） ----
Private mBuiltInBootstrapDisabled As Boolean

' ---- 凭据缓存（仅运行时内存） ----
Private mRuntimeCredential As Object ' Dictionary
Private mCredentialLoaded As Boolean
Private mRuntimeBootstrapCredential As Object ' Dictionary
Private mBootstrapCredentialLoaded As Boolean

' ---- 适配器模式 ----
' False=受控适配器（仅离线自测，需显式开启）
' True=真实适配器（默认；未就绪环节显式报错）
Private mUseRealAdapters As Boolean
Private mModeSelected As Boolean
Private mControlledWritebackFixtureEnabled As Boolean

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
    mBootstrapCredentialLoaded = False
    Set mRuntimeBootstrapCredential = Nothing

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
    mControlledWritebackFixtureEnabled = False
    EnsureRegistry
    mAdapterRegistry.RemoveAll
    RegisterRealAdapters
End Sub

' 切换到受控适配器模式（仅离线自测使用）
Public Sub EnableControlledAdapters()
    mUseRealAdapters = False
    mModeSelected = True
    mControlledWritebackFixtureEnabled = False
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

' 受控自测写回夹具：只在显式自测作用域内允许模拟日期写回。
' 作用域由 Begin/End 成对管理，不随 InitializeQueryAdapters 撤销——
' 校对入口内部会重新初始化一轮适配器，撤销标记会让自测无法跨过该入口。
' 生产始终是真实适配器模式，IsControlledWritebackFixtureEnabled 因此恒为 False；
' 切回真实模式或重新开启受控模式都会撤销标记。
Public Sub BeginControlledWritebackFixture()
    If Not IsControlledModeEnabled() Then
        Err.Raise vbObjectError + 3542, "BeginControlledWritebackFixture", _
            DecodeU("53D7,63A7,5199,56DE,5931,8D25,FF1A,672A,5F00,542F,53D7,63A7,6A21,62DF,3002")
    End If
    mControlledWritebackFixtureEnabled = True
End Sub

Public Sub EndControlledWritebackFixture()
    mControlledWritebackFixtureEnabled = False
End Sub

Public Function IsControlledWritebackFixtureEnabled() As Boolean
    IsControlledWritebackFixtureEnabled = _
        (IsControlledModeEnabled() And mControlledWritebackFixtureEnabled)
End Function

' 适配器来源代码写入更新记录：REAL 或 CONTROLLED。
Public Function GetAdapterSourceCode() As String
    If IsControlledModeEnabled() Then
        GetAdapterSourceCode = "CONTROLLED"
    Else
        GetAdapterSourceCode = "REAL"
    End If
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
' forBootstrap = True 时输入的是接入（Bootstrap）账号，弹窗文案和凭据目标同步切换
Public Function PromptQueryCredential( _
    ByRef userName As String, ByRef password As String, _
    Optional ByVal forBootstrap As Boolean = False) As Boolean

    Dim caption As String
    Dim message As String
    Dim target As String

    caption = DecodeU("8BA1,91CF,7CFB,7EDF,51ED,636E,914D,7F6E")
    message = DecodeU("8BF7,8F93,5165,67E5,8BE2,8D26,53F7,548C,5BC6,7801,FF0C,786E,8BA4,540E,4FDD,5B58,5230,51ED,636E,7BA1,7406,5668,3002")
    target = CRED_TARGET_NAME
    If forBootstrap Then
        caption = DecodeU("8BA1,91CF,7CFB,7EDF,63A5,5165,8D26,53F7,914D,7F6E")
        message = DecodeU("8BF7,8F93,5165,8BA1,91CF,7CFB,7EDF,63A5,5165,8D26,53F7,548C,5BC6,7801,FF0C,786E,8BA4,540E,4FDD,5B58,5230,51ED,636E,7BA1,7406,5668,3002")
        target = BOOTSTRAP_CRED_TARGET_NAME
    End If
    If ShowCredentialDialog(caption, message, target, userName, password) Then
        PromptQueryCredential = (Len(Trim$(userName)) > 0 And Len(password) > 0)
    End If
    If Not PromptQueryCredential Then password = vbNullString
End Function

' 通用单值密钥（如结果识别的大模型 API Key）：借系统凭据对话框掩码输入，
' 用户名栏只作标签、不参与保存。取消或未输入返回 False；对话框不自行持久化。
Public Function PromptSecret( _
    ByVal caption As String, ByVal message As String, _
    ByVal targetName As String, ByRef secret As String) As Boolean

    Dim userName As String

    userName = SECRET_USER_NAME
    If ShowCredentialDialog(caption, message, targetName, userName, secret) Then
        PromptSecret = (Len(secret) > 0)
    End If
    If Not PromptSecret Then secret = vbNullString
End Function

' 把单值密钥写入 Windows 凭据管理器（通用凭据，用户名固定为 SECRET_USER_NAME）。
Public Function SaveSecret(ByVal targetName As String, ByVal secret As String) As Boolean
    If Len(targetName) = 0 Or Len(secret) = 0 Then Exit Function
    SaveSecret = WriteCredentialToWindowsManager(targetName, SECRET_USER_NAME, secret)
    secret = vbNullString
End Function

' 从 Windows 凭据管理器读出单值密钥；不存在或不可读时返回空串。
Public Function LoadSecret(ByVal targetName As String) As String
    Dim credential As Object
    Set credential = ReadCredentialFromWindowsManager(targetName)
    If credential Is Nothing Then Exit Function
    LoadSecret = CStr(credential("Password"))
End Function

' 系统凭据对话框本体：按确定返回 True 并带回输入，取消返回 False。
Private Function ShowCredentialDialog( _
    ByVal caption As String, ByVal message As String, ByVal target As String, _
    ByRef userName As String, ByRef password As String) As Boolean

    Dim info As QueryCredentialUiInfo
    Dim userBuffer As String
    Dim passwordBuffer As String
    Dim saveChecked As Long
    Dim result As Long

    On Error GoTo Failed
    password = vbNullString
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
        Err.Raise vbObjectError + 3540, , _
            DecodeU("51ED,636E,8F93,5165,7A97,53E3,5931,8D25,FF1A") & CStr(result)
    End If
    userName = Left$(userBuffer, InStr(userBuffer, vbNullChar) - 1)
    password = Left$(passwordBuffer, InStr(passwordBuffer, vbNullChar) - 1)
    ShowCredentialDialog = True
Cleanup:
    passwordBuffer = String$(256, vbNullChar)
    If Not ShowCredentialDialog Then password = vbNullString
    Exit Function
Failed:
    passwordBuffer = String$(256, vbNullChar)
    password = vbNullString
    Err.Raise vbObjectError + 3541, , _
        DecodeU("65E0,6CD5,6253,5F00,51ED,636E,8F93,5165,7A97,53E3,FF0C,8BF7,4F7F,7528,51ED,636E,7BA1,7406,5668,914D,7F6E,3002")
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
            MsgBox DecodeU("51ED,636E,5DF2,4FDD,5B58,5230,51ED,636E,7BA1,7406,5668,3002") & _
                vbCrLf & vbCrLf & DecodeU("76EE,6807,540D,79F0,FF1A") & CRED_TARGET_NAME & vbCrLf & _
                DecodeU("7528,6237,540D,FF1A") & userName & vbCrLf & vbCrLf & _
                DecodeU("540E,7EED,67E5,8BE2,5C06,81EA,52A8,8BFB,53D6,6B64,51ED,636E,FF0C,65E0,9700,518D,6B21,8F93,5165,3002"), vbInformation
        End If
    Else
        password = vbNullString
        If showSuccess Then
            MsgBox DecodeU("4FDD,5B58,51ED,636E,5931,8D25,3002") & vbCrLf & _
                DecodeU("53EF,4EE5,5728,51ED,636E,7BA1,7406,5668,4E2D,624B,52A8,6DFB,52A0,901A,7528,51ED,636E,3002") & _
                vbCrLf & vbCrLf & DecodeU("76EE,6807,540D,79F0,FF1A") & CRED_TARGET_NAME, vbExclamation
        End If
    End If

    Exit Sub

ConfigFailed:
    password = vbNullString
    MsgBox DecodeU("51ED,636E,914D,7F6E,8FC7,7A0B,51FA,9519,FF1A") & Err.Description, vbCritical
End Sub

' 首次配置接入（Bootstrap）账号：写入 Windows 凭据管理器的 QYMIS_BOOTSTRAP。
' 接入账号不是业务账号，两者分别保存、分别使用。
Public Sub ConfigureBootstrapCredentialStore(Optional ByVal showSuccess As Boolean = True)
    Dim userName As String
    Dim password As String

    On Error GoTo ConfigFailed

    If Not PromptQueryCredential(userName, password, True) Then Exit Sub

    If WriteCredentialToWindowsManager(BOOTSTRAP_CRED_TARGET_NAME, userName, password) Then
        password = vbNullString
        ClearCredentialCache

        If showSuccess Then
            MsgBox DecodeU("63A5,5165,8D26,53F7,5DF2,4FDD,5B58,5230,51ED,636E,7BA1,7406,5668,3002") & _
                vbCrLf & vbCrLf & DecodeU("76EE,6807,540D,79F0,FF1A") & BOOTSTRAP_CRED_TARGET_NAME & vbCrLf & _
                DecodeU("7528,6237,540D,FF1A") & userName, vbInformation
        End If
    Else
        password = vbNullString
        If showSuccess Then
            MsgBox DecodeU("4FDD,5B58,63A5,5165,8D26,53F7,5931,8D25,3002,53EF,5728,51ED,636E,7BA1,7406,5668,4E2D,624B,52A8,6DFB,52A0,901A,7528,51ED,636E,3002") & _
                vbCrLf & vbCrLf & DecodeU("76EE,6807,540D,79F0,FF1A") & BOOTSTRAP_CRED_TARGET_NAME, vbExclamation
        End If
    End If

    Exit Sub

ConfigFailed:
    password = vbNullString
    MsgBox DecodeU("63A5,5165,8D26,53F7,914D,7F6E,8FC7,7A0B,51FA,9519,FF1A") & Err.Description, vbCritical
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

' 保存接入（Bootstrap）账号；与业务账号走同一写入路径，目标名称不同
Public Function SaveBootstrapCredential( _
    ByVal userName As String, ByVal password As String) As Boolean

    Dim saved As Boolean

    If Len(Trim$(userName)) = 0 Or Len(password) = 0 Then Exit Function

    saved = WriteCredentialToWindowsManager( _
        BOOTSTRAP_CRED_TARGET_NAME, Trim$(userName), password)
    password = vbNullString
    If saved Then ClearCredentialCache

    SaveBootstrapCredential = saved
End Function

' 系统凭据管理器中的目标名称（设置界面提示用）
Public Function GetCredentialTargetName() As String
    GetCredentialTargetName = CRED_TARGET_NAME
End Function

' 接入（Bootstrap）账号在系统凭据管理器中的目标名称
Public Function GetBootstrapCredentialTargetName() As String
    GetBootstrapCredentialTargetName = BOOTSTRAP_CRED_TARGET_NAME
End Function

' 接入（Bootstrap）账号是否已配置
Public Function IsBootstrapCredentialConfigured() As Boolean
    Dim cred As Object
    Set cred = LoadBootstrapCredentialFromAnySource()
    If cred Is Nothing Then Exit Function
    IsBootstrapCredentialConfigured = (Len(CStr(cred("UserName"))) > 0)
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
    GetCredentialSourceDescription = _
        CredentialSourceText(LoadCredentialFromAnySource(), CRED_TARGET_NAME)
End Function

' 接入（Bootstrap）凭据来源描述（诊断用，只说来源，不带账号和密码）
Public Function GetBootstrapCredentialSourceDescription() As String
    GetBootstrapCredentialSourceDescription = CredentialSourceText( _
        LoadBootstrapCredentialFromAnySource(), BOOTSTRAP_CRED_TARGET_NAME)
End Function

' 来源短标签：设置界面状态行只有三列宽，放不下完整路径；
' 完整描述由"检查连接"弹窗按行显示。
Public Function GetCredentialSourceShortText() As String
    GetCredentialSourceShortText = _
        CredentialSourceShortText(LoadCredentialFromAnySource())
End Function

Public Function GetBootstrapCredentialSourceShortText() As String
    GetBootstrapCredentialSourceShortText = _
        CredentialSourceShortText(LoadBootstrapCredentialFromAnySource())
End Function

Private Function CredentialSourceShortText(ByVal cred As Object) As String
    If cred Is Nothing Then
        CredentialSourceShortText = DecodeU("672A,914D,7F6E")
        Exit Function
    End If

    Select Case CStr(cred("Source"))
        Case "SettingsSheet"
            ' 明文两个字必须留在短标签里：这是表内直填唯一的现场提醒
            CredentialSourceShortText = DecodeU("5DE5,4F5C,8868,0028,660E,6587,0029")
        Case "SharedCredentialFile"
            CredentialSourceShortText = DecodeU("5171,4EAB,6587,4EF6")
        Case "LocalCredentialModule"
            CredentialSourceShortText = DecodeU("672C,5730,6A21,5757")
        Case "BuiltInDefault"
            CredentialSourceShortText = DecodeU("5185,7F6E,9ED8,8BA4")
        Case Else
            CredentialSourceShortText = DecodeU("51ED,636E,7BA1,7406,5668")
    End Select
End Function

Private Function CredentialSourceText( _
    ByVal cred As Object, ByVal targetName As String) As String

    If cred Is Nothing Then
        CredentialSourceText = DecodeU("672A,914D,7F6E")
        Exit Function
    End If

    Select Case CStr(cred("Source"))
        Case "SettingsSheet"
            CredentialSourceText = DecodeU("81EA,52A8,5316,8BBE,7F6E,5DE5,4F5C,8868,FF08") & _
                CStr(cred("SourceDetail")) & DecodeU("FF0C,660E,6587,FF09")
        Case "SharedCredentialFile"
            CredentialSourceText = DecodeU("5171,4EAB,51ED,636E,6587,4EF6,FF08") & _
                GetSharedCredentialPath() & DecodeU("FF09")
        Case "LocalCredentialModule"
            CredentialSourceText = DecodeU("672C,5730,51ED,636E,6A21,5757,FF08") & _
                CRED_LOCAL_MODULE & DecodeU("FF09")
        Case "BuiltInDefault"
            ' 内置默认（插件内置的接入账号，共享凭据文件、本地凭据模块或
            ' 凭据管理器填写后覆盖）
            CredentialSourceText = DecodeU( _
                "5185,7F6E,9ED8,8BA4,FF08,63D2,4EF6,5185,7F6E,7684,63A5,5165,8D26,53F7,FF0C," & _
                "5171,4EAB,51ED,636E,6587,4EF6,3001,672C,5730,51ED,636E,6A21,5757,6216,51ED," & _
                "636E,7BA1,7406,5668,586B,5199,540E,8986,76D6,FF09")
        Case Else
            CredentialSourceText = DecodeU("7CFB,7EDF,51ED,636E,7BA1,7406,5668,FF08") & _
                targetName & DecodeU("FF09")
    End Select
End Function

' 按顺序取业务账号，前者读不到才回退后者：
'   1) 自动化设置工作表第 9 行（随工作簿分发，填了就用，优先级最高）
'   2) 共享凭据文件 credential.ini（改密只改一处）
'   3) 本地凭据模块 modQueryCredentialLocal（只需导入一个 .bas）
'   4) Windows 凭据管理器 EmissionReport_DeviceQuery
Private Function LoadCredentialFromAnySource() As Object
    Dim cred As Object

    Set cred = ReadCredentialFromSheet()
    If cred Is Nothing Then Set cred = ReadCredentialFromSharedFile()
    If cred Is Nothing Then Set cred = ReadCredentialFromLocalModule()
    If cred Is Nothing Then Set cred = ReadCredentialFromWindowsManager(CRED_TARGET_NAME)

    Set LoadCredentialFromAnySource = cred
End Function

' 按顺序取接入（Bootstrap）账号：
'   1) 共享凭据文件的 BootstrapUserName / BootstrapPassword
'   2) 本地凭据模块的 GetLocalBootstrapCredential
'   3) Windows 凭据管理器 QYMIS_BOOTSTRAP
'   4) 内置默认接入账号（官方客户端内置的握手凭据，现场无需配置）
' 工作表不在这条链里：接入账号与操作员无关、各工位相同，现场只填业务账号，
' 第 10 行整行是状态行（见 CRED_SHEET_USER_CELL 上面的说明）。
' 四者都读不到（只在自测关闭内置默认时发生）就返回 Nothing，
' 由调用方按 BOOTSTRAP_CREDENTIAL_UNAVAILABLE 处理，绝不退回用业务账号去握手。
Private Function LoadBootstrapCredentialFromAnySource() As Object
    Dim cred As Object

    Set cred = ReadBootstrapCredentialFromSharedFile()
    If cred Is Nothing Then
        Set cred = ReadLocalModuleCredential("GetLocalBootstrapCredential")
    End If
    If cred Is Nothing Then
        Set cred = ReadCredentialFromWindowsManager(BOOTSTRAP_CRED_TARGET_NAME)
    End If
    If cred Is Nothing Then Set cred = BuiltInBootstrapCredential()

    Set LoadBootstrapCredentialFromAnySource = cred
End Function

' 内置默认接入账号；自测关闭或常量留空时返回 Nothing
Private Function BuiltInBootstrapCredential() As Object
    Dim result As Object

    If mBuiltInBootstrapDisabled Then Exit Function
    If BUILTIN_BOOTSTRAP_USER = vbNullString Then Exit Function
    If BUILTIN_BOOTSTRAP_PASSWORD = vbNullString Then Exit Function

    Set result = CreateObject("Scripting.Dictionary")
    result.CompareMode = vbTextCompare
    result("UserName") = BUILTIN_BOOTSTRAP_USER
    result("Password") = BUILTIN_BOOTSTRAP_PASSWORD
    result("PasswordAvailable") = True
    result("Source") = "BuiltInDefault"
    Set BuiltInBootstrapCredential = result
End Function

' 仅供自测：True 关闭内置默认接入账号，验证其余来源都缺失时的
' BOOTSTRAP_CREDENTIAL_UNAVAILABLE 路径仍然可达；False 恢复。
' 只影响后续读取，调用后需 ClearCredentialCache 才能清掉已缓存的结果。
Public Sub OverrideBuiltInBootstrapDefault(ByVal disabled As Boolean)
    mBuiltInBootstrapDisabled = disabled
End Sub

' 读取本地凭据模块。用 Application.Run 晚绑定调用：
' 没导入该模块的工作簿照常编译运行，只是这一步返回 Nothing 并回退下一来源。
' 失败路径不带出任何凭据内容。
Private Function ReadCredentialFromLocalModule() As Object
    Set ReadCredentialFromLocalModule = _
        ReadLocalModuleCredential("GetLocalQueryCredential")
End Function

' functionName 不存在时同样返回 Nothing 并回退下一来源，不影响编译
Private Function ReadLocalModuleCredential(ByVal functionName As String) As Object
    Dim rawCredential As Object
    Dim userName As String
    Dim password As String
    Dim result As Object

    On Error Resume Next
    Set rawCredential = Application.Run( _
        "'" & ThisWorkbook.Name & "'!" & CRED_LOCAL_MODULE & "." & functionName)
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
    Set ReadLocalModuleCredential = result
    Exit Function

LocalModuleFailed:
    Set ReadLocalModuleCredential = Nothing
End Function

' 凭据输入区所在工作表；工作簿里没有这张表时返回 Nothing，由调用方回退下一来源。
' 旧工作簿的设置表还叫 AutomationSettings（尚未执行过中文改名），一并按旧名找一次，
' 否则表里填好的账号会因为改名时机不对而"填了不生效"。
Private Function CredentialSheet() As Object
    Dim sheetObject As Object
    Dim sourceWorkbook As Workbook

    If Not mCredentialSheetOverride Is Nothing Then
        Set CredentialSheet = mCredentialSheetOverride
        Exit Function
    End If

    Set sourceWorkbook = ThisWorkbook
    If Not mCredentialWorkbookOverride Is Nothing Then
        Set sourceWorkbook = mCredentialWorkbookOverride
    End If

    On Error Resume Next
    Set sheetObject = sourceWorkbook.Worksheets(DecodeU(CRED_SHEET_UNITS))
    If sheetObject Is Nothing Then
        Set sheetObject = sourceWorkbook.Worksheets(CRED_SHEET_LEGACY_NAME)
    End If
    Err.Clear
    On Error GoTo 0

    Set CredentialSheet = sheetObject
End Function

' 仅供自测：把工作表凭据来源指到临时工作表，Nothing 恢复默认
Public Sub OverrideCredentialSheet(ByVal sheetObject As Object)
    Set mCredentialSheetOverride = sheetObject
End Sub

' 仅供自测：在临时工作簿里验证默认表名定位，Nothing 恢复本工作簿
Public Sub OverrideCredentialWorkbook(ByVal workbookObject As Workbook)
    Set mCredentialWorkbookOverride = workbookObject
End Sub

' 业务账号：取工作表输入区第 9 行
Private Function ReadCredentialFromSheet() As Object
    Set ReadCredentialFromSheet = SheetCredential( _
        CRED_SHEET_USER_CELL, CRED_SHEET_PASSWORD_CELL)
End Function

' 从工作表输入区取一组账号密码。
' 账号和密码必须同时填写才算配置：只填账号就生效的话，"账号存入凭据管理器"
' 把密码搬进凭据管理器并清空密码格之后，残留的账号会一直挡住后面的来源，
' 现场只看到 CREDENTIAL_UNAVAILABLE，很难想到是表里剩了半组账号。
' 账号按惯例去掉首尾空白；密码原样使用，不做任何裁剪。
Private Function SheetCredential( _
    ByVal userCell As String, ByVal passwordCell As String) As Object

    Dim sheetObject As Object
    Dim userName As String
    Dim password As String
    Dim result As Object

    Set sheetObject = CredentialSheet()
    If sheetObject Is Nothing Then Exit Function

    On Error GoTo SheetReadFailed
    userName = Trim$(CellText(sheetObject.Range(userCell).Value2))
    password = CellText(sheetObject.Range(passwordCell).Value2)
    On Error GoTo 0

    If userName = vbNullString Or password = vbNullString Then Exit Function

    Set result = CreateObject("Scripting.Dictionary")
    result.CompareMode = vbTextCompare
    result("UserName") = userName
    result("Password") = password
    result("PasswordAvailable") = True
    result("Source") = "SettingsSheet"
    result("SourceDetail") = userCell & "/" & passwordCell
    Set SheetCredential = result
    Exit Function

SheetReadFailed:
    Set SheetCredential = Nothing
End Function

' 单元格取文本：四个输入格都设成文本格式，这里再兜一层，
' 避免误改格式后纯数字密码被当成数值、以科学计数法读出来。
Private Function CellText(ByVal cellValue As Variant) As String
    If IsError(cellValue) Then Exit Function
    If IsEmpty(cellValue) Then Exit Function
    If IsNull(cellValue) Then Exit Function

    Select Case VarType(cellValue)
        Case vbDouble, vbSingle, vbCurrency, vbDecimal
            CellText = Format$(cellValue, "0.###############")
        Case Else
            CellText = CStr(cellValue)
    End Select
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

' 业务账号：取共享凭据文件的 UserName / Password
Private Function ReadCredentialFromSharedFile() As Object
    Set ReadCredentialFromSharedFile = SharedFileCredential("UserName", "Password")
End Function

' 接入账号：取共享凭据文件的 BootstrapUserName / BootstrapPassword
Private Function ReadBootstrapCredentialFromSharedFile() As Object
    Set ReadBootstrapCredentialFromSharedFile = _
        SharedFileCredential("BootstrapUserName", "BootstrapPassword")
End Function

' 从已解析的共享凭据文件里取一组账号密码；账号为空视为未配置
Private Function SharedFileCredential( _
    ByVal userKey As String, ByVal passwordKey As String) As Object

    Dim values As Object
    Dim userName As String
    Dim password As String
    Dim result As Object

    Set values = ReadSharedCredentialFile()
    If values Is Nothing Then Exit Function

    ' 账号按惯例去掉首尾空白；密码原样使用，不做任何裁剪
    userName = Trim$(CStr(values(userKey)))
    password = CStr(values(passwordKey))
    If userName = vbNullString Then Exit Function

    Set result = CreateObject("Scripting.Dictionary")
    result.CompareMode = vbTextCompare
    result("UserName") = userName
    result("Password") = password
    result("PasswordAvailable") = (Len(password) > 0)
    result("Source") = "SharedCredentialFile"
    Set SharedFileCredential = result
End Function

' 读取共享凭据文件（UTF-8，key=value，; 和 # 开头为注释）。
' 一次解析出业务账号和接入账号两组键值，由调用方各取所需。
' 文件不存在或读取出错返回 Nothing，由调用方回退下一个来源。
' 任何失败路径都不把文件内容带进错误信息，避免密码进日志。
Private Function ReadSharedCredentialFile() As Object
    Dim filePath As String
    Dim fileText As String
    Dim lines As Variant
    Dim i As Long
    Dim lineText As String
    Dim rawLine As String
    Dim separatorPos As Long
    Dim keyText As String
    Dim valueText As String
    Dim values As Object

    On Error GoTo ReadFailed

    Set values = CreateObject("Scripting.Dictionary")
    values.CompareMode = vbTextCompare
    values("UserName") = vbNullString
    values("Password") = vbNullString
    values("BootstrapUserName") = vbNullString
    values("BootstrapPassword") = vbNullString

    filePath = GetSharedCredentialPath()
    If filePath = vbNullString Then Exit Function
    If Not CreateObject("Scripting.FileSystemObject").FileExists(filePath) Then Exit Function

    fileText = ReadUtf8TextFile(filePath)
    If fileText = vbNullString Then Exit Function

    fileText = Replace(fileText, vbCrLf, vbLf)
    fileText = Replace(fileText, vbCr, vbLf)
    lines = Split(fileText, vbLf)
    fileText = vbNullString

    ' Key = value 的等号两侧空格作为分隔格式；Password= value 则保留前导空格。
    ' 其余值原样保留，避免把真正含空格的密码悄悄改掉。
    For i = LBound(lines) To UBound(lines)
        rawLine = CStr(lines(i))
        lineText = Trim$(rawLine)
        If lineText <> vbNullString Then
            If Left$(lineText, 1) <> ";" And Left$(lineText, 1) <> "#" Then
                separatorPos = InStr(rawLine, "=")
                If separatorPos > 1 Then
                    keyText = LCase$(Trim$(Left$(rawLine, separatorPos - 1)))
                    valueText = Mid$(rawLine, separatorPos + 1)
                    If Right$(Left$(rawLine, separatorPos - 1), 1) = " " Then
                        valueText = LTrim$(valueText)
                    End If
                    Select Case keyText
                        Case "username", "user"
                            values("UserName") = valueText
                        Case "password", "pass"
                            values("Password") = valueText
                        Case "bootstrapusername", "bootstrapuser"
                            values("BootstrapUserName") = valueText
                        Case "bootstrappassword", "bootstrappass"
                            values("BootstrapPassword") = valueText
                    End Select
                End If
            End If
        End If
    Next i

    Erase lines

    Set ReadSharedCredentialFile = values
    Exit Function

ReadFailed:
    Set ReadSharedCredentialFile = Nothing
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

' 接入（Bootstrap）凭据：同一轮内也只读取一次，读取失败同样缓存
Public Function GetBootstrapCredential() As Object
    If mBootstrapCredentialLoaded Then
        Set GetBootstrapCredential = mRuntimeBootstrapCredential
        Exit Function
    End If

    Set mRuntimeBootstrapCredential = LoadBootstrapCredentialFromAnySource()
    mBootstrapCredentialLoaded = True

    Set GetBootstrapCredential = mRuntimeBootstrapCredential
End Function

' 清除运行时凭据缓存（业务账号和接入账号一并清除）
Public Sub ClearCredentialCache()
    mCredentialLoaded = False
    Set mRuntimeCredential = Nothing
    mBootstrapCredentialLoaded = False
    Set mRuntimeBootstrapCredential = Nothing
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

' 仅供离线自测：同样方式覆盖本轮接入（Bootstrap）凭据
Public Sub OverrideRoundBootstrapCredential( _
    ByVal userName As String, ByVal password As String)

    Dim credential As Object

    mBootstrapCredentialLoaded = True
    If Len(userName) = 0 Then
        Set mRuntimeBootstrapCredential = Nothing
        Exit Sub
    End If

    Set credential = CreateObject("Scripting.Dictionary")
    credential.CompareMode = vbTextCompare
    credential("UserName") = userName
    credential("Password") = password
    credential("PasswordAvailable") = (Len(password) > 0)
    credential("Source") = "SelfTestOverride"
    Set mRuntimeBootstrapCredential = credential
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
            deviceNumber, _
            DecodeU("9002,914D,5668,6CE8,518C,8868,672A,521D,59CB,5316,FF0C,8BF7,5148,8C03,7528") & _
            " InitializeQueryAdapters" & DecodeU("3002"))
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
            deviceNumber, DecodeU("51ED,636E,9002,914D,5668,672A,5C31,7EEA,FF1A") & _
                AdapterMessageOf(credResult))
        Exit Function
    End If

    ' 第二步：认证适配器
    Set authResult = ExecuteAuthAdapter(credResult)
    If Not IsAdapterReady(authResult) Then
        Set QueryDeviceViaAdapter = NotReadyQueryResult( _
            deviceNumber, DecodeU("8BA4,8BC1,9002,914D,5668,672A,5C31,7EEA,FF1A") & _
                AdapterMessageOf(authResult))
        Exit Function
    End If

    ' 第三步：日期来源映射
    Set dateSourceParams = ExecuteDateSourceMapper(deviceNumber, deviceInfo)
    If Not IsAdapterReady(dateSourceParams) Then
        Set QueryDeviceViaAdapter = NotReadyQueryResult( _
            deviceNumber, DecodeU("65E5,671F,6765,6E90,6620,5C04,5668,672A,5C31,7EEA,FF1A") & _
                AdapterMessageOf(dateSourceParams))
        Exit Function
    End If

    ' 第四步：查询适配器
    Set queryAdapterResult = ExecuteQueryAdapter(deviceNumber, deviceInfo, dateSourceParams)
    If Not IsAdapterReady(queryAdapterResult) Then
        Set QueryDeviceViaAdapter = NotReadyQueryResult( _
            deviceNumber, DecodeU("67E5,8BE2,9002,914D,5668,672A,5C31,7EEA,FF1A") & _
                AdapterMessageOf(queryAdapterResult))
        Exit Function
    End If

    If Not queryAdapterResult.Exists("QueryResult") Then
        Set QueryDeviceViaAdapter = NotReadyQueryResult( _
            deviceNumber, DecodeU("67E5,8BE2,9002,914D,5668,672A,8FD4,56DE,67E5,8BE2,7ED3,679C,3002"))
        Exit Function
    End If

    Set queryResult = queryAdapterResult("QueryResult")
    If queryResult Is Nothing Then
        Set QueryDeviceViaAdapter = NotReadyQueryResult( _
            deviceNumber, DecodeU("67E5,8BE2,9002,914D,5668,8FD4,56DE,7A7A,7684,67E5,8BE2,7ED3,679C,3002"))
        Exit Function
    End If

    Set QueryDeviceViaAdapter = queryResult
End Function

' 批量查询：真实模式把全部编号交给一个桥接子进程，握手与两层认证只做一次，
' 各台设备复用同一会话；受控模式没有登录开销，按编号逐台走单台路径，
' 结果形状与真实模式一致（受控查询计数口径因此不变）。
' deviceInfoByNumber：Dictionary（键为查询编号，值为设备信息对象，可为 Nothing）。
' 返回 Dictionary（键为查询编号，值为查询结果）；每个传入编号都必有一条结果。
Public Function QueryDevicesViaAdapter(ByVal deviceInfoByNumber As Object) As Object
    Dim results As Object
    Dim deviceNumbers As Collection
    Dim key As Variant

    Set results = CreateObject("Scripting.Dictionary")
    results.CompareMode = vbBinaryCompare
    Set QueryDevicesViaAdapter = results

    If deviceInfoByNumber Is Nothing Then Exit Function
    If deviceInfoByNumber.Count = 0 Then Exit Function

    If mAdapterRegistry Is Nothing Then
        For Each key In deviceInfoByNumber.Keys
            results.Add CStr(key), NotReadyQueryResult(CStr(key), _
                DecodeU("9002,914D,5668,6CE8,518C,8868,672A,521D") & _
                DecodeU("59CB,5316,FF0C,8BF7,5148,8C03,7528") & _
                " InitializeQueryAdapters" & DecodeU("3002"))
        Next key
        Exit Function
    End If

    If mUseRealAdapters Then
        Set deviceNumbers = New Collection
        For Each key In deviceInfoByNumber.Keys
            deviceNumbers.Add CStr(key)
        Next key
        Set QueryDevicesViaAdapter = modCalibrationBridge.QueryDevices(deviceNumbers)
        Exit Function
    End If

    For Each key In deviceInfoByNumber.Keys
        results.Add CStr(key), _
            QueryDeviceViaAdapter(CStr(key), deviceInfoByNumber(key))
    Next key
End Function

Private Function IsAdapterReady(ByVal adapterResult As Object) As Boolean
    If adapterResult Is Nothing Then Exit Function
    If Not adapterResult.Exists("AdapterStatus") Then Exit Function
    IsAdapterReady = (CStr(adapterResult("AdapterStatus")) = ADAPTER_READY)
End Function

Private Function AdapterMessageOf(ByVal adapterResult As Object) As String
    If adapterResult Is Nothing Then
        AdapterMessageOf = DecodeU("9002,914D,5668,8FD4,56DE,7A7A,7ED3,679C,3002")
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
                ADAPTER_TYPE_CREDENTIAL, DecodeU("672A,77E5,51ED,636E,9002,914D,5668,5B9E,73B0,FF1A") & implKey)
    End Select
End Function

' 受控凭据适配器——模拟凭据已就绪，仅离线自测使用
Private Function ControlledCredentialAdapter() As Object
    Dim result As Object

    If Not IsControlledModeEnabled() Then
        Set ControlledCredentialAdapter = AdapterNotReadyResult( _
            ADAPTER_TYPE_CREDENTIAL, DecodeU("53D7,63A7,6A21,62DF,672A,5F00,542F,FF0C,4E0D,63D0,4F9B,6A21,62DF,51ED,636E,3002"))
        Exit Function
    End If

    Set result = CreateObject("Scripting.Dictionary")
    result.CompareMode = vbTextCompare
    result("AdapterStatus") = ADAPTER_READY
    result("AdapterType") = ADAPTER_TYPE_CREDENTIAL
    result("AdapterImpl") = IMPL_CONTROLLED_CREDENTIAL
    result("UserName") = "controlled_user"
    result("PasswordAvailable") = True
    result("AdapterMessage") = DecodeU("53D7,63A7,51ED,636E,9002,914D,5668,FF1A,6A21,62DF,51ED,636E,5DF2,5C31,7EEA,3002")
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
                ADAPTER_TYPE_AUTH, DecodeU("672A,77E5,8BA4,8BC1,9002,914D,5668,5B9E,73B0,FF1A") & implKey)
    End Select
End Function

' 受控认证适配器——模拟会话已建立，仅离线自测使用
Private Function ControlledAuthAdapter(ByVal credResult As Object) As Object
    Dim result As Object

    If Not IsControlledModeEnabled() Then
        Set ControlledAuthAdapter = AdapterNotReadyResult( _
            ADAPTER_TYPE_AUTH, DecodeU("53D7,63A7,6A21,62DF,672A,5F00,542F,FF0C,4E0D,63D0,4F9B,6A21,62DF,4F1A,8BDD,3002"))
        Exit Function
    End If

    Set result = CreateObject("Scripting.Dictionary")
    result.CompareMode = vbTextCompare
    result("AdapterStatus") = ADAPTER_READY
    result("AdapterType") = ADAPTER_TYPE_AUTH
    result("AdapterImpl") = IMPL_CONTROLLED_AUTH
    result("SessionExpiry") = DateAdd("n", 30, Now)
    result("AdapterMessage") = DecodeU("53D7,63A7,8BA4,8BC1,9002,914D,5668,FF1A,6A21,62DF,4F1A,8BDD,5DF2,5EFA,7ACB,3002")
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
                ADAPTER_TYPE_DATE_MAPPER, DecodeU("672A,77E5,65E5,671F,6765,6E90,6620,5C04,5668,5B9E,73B0,FF1A") & implKey)
    End Select
End Function

' 受控日期来源映射器：按编号后缀模拟"特殊标志设备"，仅离线自测使用
Private Function ControlledDateSourceMapper(ByVal deviceNumber As String) As Object
    Dim result As Object

    If Not IsControlledModeEnabled() Then
        Set ControlledDateSourceMapper = AdapterNotReadyResult( _
            ADAPTER_TYPE_DATE_MAPPER, DecodeU("53D7,63A7,6A21,62DF,672A,5F00,542F,FF0C,4E0D,63D0,4F9B,6A21,62DF,65E5,671F,6765,6E90,3002"))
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
        result("DateSourceDescription") = DecodeU("7279,6B8A,6807,5FD7,8BBE,5907,FF08") & _
            "jddw2=3" & DecodeU("FF09,FF1A,53D6") & " bzyqb.yqrq"
        result("IsSpecialDevice") = True
    Else
        result("DateSource") = "bzyqsyb_max_view.yxrq"
        result("DateSourceDescription") = DecodeU("666E,901A,8BBE,5907,FF08") & _
            "jddw2<>3" & DecodeU("FF09,FF1A,53D6") & " bzyqsyb_max_view.yxrq"
        result("IsSpecialDevice") = False
    End If

    result("AdapterMessage") = DecodeU("53D7,63A7,65E5,671F,6765,6E90,6620,5C04,FF1A") & _
        CStr(result("DateSourceDescription"))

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
                ADAPTER_TYPE_QUERY, DecodeU("672A,77E5,67E5,8BE2,9002,914D,5668,5B9E,73B0,FF1A") & implKey)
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
            ADAPTER_TYPE_QUERY, DecodeU("53D7,63A7,6A21,62DF,672A,5F00,542F,FF0C,4E0D,63D0,4F9B,6A21,62DF,67E5,8BE2,7ED3,679C,3002"))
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
            DecodeU("53D7,63A7,67E5,8BE2,9002,914D,5668,FF1A,67E5,8BE2,7ED3,679C,4E3A,7A7A,3002"))
        result("AdapterMessage") = DecodeU("53D7,63A7,67E5,8BE2,9002,914D,5668,FF1A,67E5,8BE2,8FD4,56DE,7A7A,7ED3,679C,3002")
    Else
        Set result("QueryResult") = queryResult
        result("AdapterMessage") = DecodeU("53D7,63A7,67E5,8BE2,9002,914D,5668,FF1A,67E5,8BE2,5DF2,8FD4,56DE,7ED3,679C,3002")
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
' totalMs: 整轮预算毫秒数（默认 30000ms = 30s），只计查询计时段内的耗时
' 默认值与 modDeviceExpiryRefresh.DEFAULT_ROUND_BUDGET_MS 保持一致
Public Sub StartRoundBudget(Optional ByVal totalMs As Long = 30000)
    mBudgetTotalMs = totalMs
    mBudgetExpired = False
    mBudgetStarted = True
    mQueryElapsedMs = 0
    mQuerySegmentStart = 0
    mQuerySegmentDepth = 0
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

' 获取整轮已用的查询时间（毫秒）：只累计查询计时段内的耗时，
' 计时段之外的记录单扫描、写回和界面刷新都不计入。
Public Function GetRoundElapsedMs() As Long
    Dim totalMs As Double

    totalMs = mQueryElapsedMs
    If mQuerySegmentDepth > 0 Then
        totalMs = totalMs + ElapsedMsSince(mQuerySegmentStart)
    End If
    GetRoundElapsedMs = CLng(totalMs)
End Function

' 开始一个查询计时段：此后到 EndQuerySegment 之间的时间计入整轮查询预算。
' 必须成对调用，查询抛错也要先合上计时段再上抛（见
' modDeviceExpiryRefresh.QueryDeviceExpiryTimed）——计时段一直开着，
' 之后的所有时间都会被当成查询时间。
Public Sub BeginQuerySegment()
    If mQuerySegmentDepth = 0 Then mQuerySegmentStart = Timer
    mQuerySegmentDepth = mQuerySegmentDepth + 1
End Sub

' 结束当前查询计时段，把耗时累计进整轮查询预算；未开始计时段时静默返回
Public Sub EndQuerySegment()
    If mQuerySegmentDepth = 0 Then Exit Sub

    mQuerySegmentDepth = mQuerySegmentDepth - 1
    If mQuerySegmentDepth > 0 Then Exit Sub

    mQueryElapsedMs = mQueryElapsedMs + ElapsedMsSince(mQuerySegmentStart)
End Sub

' 当前是否处在查询计时段内（供自测与诊断判断计时段是否成对合上）
Public Function IsQuerySegmentOpen() As Boolean
    IsQuerySegmentOpen = (mQuerySegmentDepth > 0)
End Function

' 自 startTick（Timer 值）以来的毫秒数，跨午夜按 24 小时回绕修正
Private Function ElapsedMsSince(ByVal startTick As Double) As Double
    Dim elapsedSec As Double

    elapsedSec = Timer - startTick
    If elapsedSec < 0 Then elapsedSec = elapsedSec + 86400# ' 跨午夜
    ElapsedMsSince = elapsedSec * 1000#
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

' 保存/恢复整轮预算状态，供不属于校对轮次的连接探测使用。
Public Function CaptureRoundBudgetState() As Object
    Dim state As Object

    Set state = CreateObject("Scripting.Dictionary")
    state.CompareMode = vbTextCompare
    state("TotalMs") = mBudgetTotalMs
    state("Expired") = mBudgetExpired
    state("Started") = mBudgetStarted
    state("QueryElapsedMs") = mQueryElapsedMs
    state("SegmentStart") = mQuerySegmentStart
    state("SegmentDepth") = mQuerySegmentDepth
    Set CaptureRoundBudgetState = state
End Function

Public Sub RestoreRoundBudgetState(ByVal state As Object)
    If state Is Nothing Then Exit Sub

    mBudgetTotalMs = CLng(state("TotalMs"))
    mBudgetExpired = CBool(state("Expired"))
    mBudgetStarted = CBool(state("Started"))
    mQueryElapsedMs = CDbl(state("QueryElapsedMs"))
    mQuerySegmentStart = CDbl(state("SegmentStart"))
    mQuerySegmentDepth = CLng(state("SegmentDepth"))
End Sub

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
        DecodeU("6574,8F6E,67E5,8BE2,9884,7B97,5DF2,8017,5C3D,FF08") & _
        CStr(mBudgetTotalMs) & "ms" & DecodeU("FF09,FF0C") & _
        DecodeU("5728,3010") & checkpointName & DecodeU("3011,9636,6BB5,5230,8FBE,4E0A,9650,3002,672A,5B8C,6210,8BBE,5907,4FDD,7559,539F,503C,3002"))
End Function

' ============ 描述信息 ============

' 获取当前适配器配置描述（用于文档和日志）
Public Function GetAdapterConfigDescription() As String
    Dim sb As String

    sb = DecodeU("67E5,8BE2,9002,914D,5668,914D,7F6E,FF1A") & vbCrLf
    sb = sb & DecodeU("0020,0020,002D,0020,6A21,5F0F,FF1A") & _
        IIf(mUseRealAdapters, DecodeU("771F,5B9E,9002,914D,5668,FF08,9ED8,8BA4,FF09"), _
        DecodeU("53D7,63A7,9002,914D,5668,FF08,79BB,7EBF,81EA,6D4B,FF09")) & vbCrLf

    If Not mAdapterRegistry Is Nothing Then
        sb = sb & DecodeU("0020,0020,002D,0020,51ED,636E,9002,914D,5668,FF1A") & _
            CStr(mAdapterRegistry(ADAPTER_TYPE_CREDENTIAL)) & vbCrLf
        sb = sb & DecodeU("0020,0020,002D,0020,8BA4,8BC1,9002,914D,5668,FF1A") & _
            CStr(mAdapterRegistry(ADAPTER_TYPE_AUTH)) & vbCrLf
        sb = sb & DecodeU("0020,0020,002D,0020,67E5,8BE2,9002,914D,5668,FF1A") & _
            CStr(mAdapterRegistry(ADAPTER_TYPE_QUERY)) & vbCrLf
        sb = sb & DecodeU("0020,0020,002D,0020,65E5,671F,6620,5C04,5668,FF1A") & _
            CStr(mAdapterRegistry(ADAPTER_TYPE_DATE_MAPPER)) & vbCrLf
    End If

    sb = sb & DecodeU("0020,0020,002D,0020,51ED,636E,6765,6E90,FF1A") & _
        GetCredentialSourceDescription() & vbCrLf
    sb = sb & DecodeU("0020,0020,002D,0020,6574,8F6E,9884,7B97,FF1A") & _
        CStr(mBudgetTotalMs) & "ms" & vbCrLf
    sb = sb & DecodeU("0020,0020,002D,0020,5DF2,7528,65F6,95F4,FF1A") & _
        CStr(GetRoundElapsedMs()) & "ms"

    GetAdapterConfigDescription = sb
End Function

' 获取未就绪适配器列表（供票据 09 参考）
Public Function GetNotReadyAdapterInfo() As String
    GetNotReadyAdapterInfo = _
        DecodeU("751F,4EA7,67E5,8BE2,7531") & _
        " CalibrationBridge.Authentication" & DecodeU("3001") & _
        "CalibrationBridge.DeviceQuery" & DecodeU("548C") & _
        " CalibrationBridge.EffectiveExpiryDate " & DecodeU("5B9E,73B0,3002") & vbCrLf & _
        DecodeU("9700,90E8,7F72") & " calibration_bridge\bridge.vbs" & _
        DecodeU("FF08,0057,0069,006E,0064,006F,0077,0073,0020,811A,672C,5BBF,4E3B,6267,884C,FF0C,65E0,9700,0020,0050,0079,0074,0068,006F,006E,FF09,3001") & _
        DecodeU("914D,7F6E,672C,673A,51ED,636E,FF0C,5E76,5728,53EF,8FBE,5185,7F51,9A8C,8BC1,5355,8BBE,5907,67E5,8BE2,3002")
End Function

' 本地化无关的 Unicode 文本解码。实现统一放在 modEmissionReportCore，
' 四个模块共用同一份缓存，解码口径要改也只落一处。
Private Function DecodeU(ByVal hexUnits As String) As String
    DecodeU = modEmissionReportCore.DecodeUnicodeText(hexUnits)
End Function
