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
    Dim legacyDevice As String
    Dim legacyOkDevice As String
    Dim budgetDevice As String
    Dim hangDevice As String
    Dim bulkInfos As Object
    Dim bulkIndex As Long
    Dim expectedCalls As Long
    Dim probeResult As String
    Dim probeStart As Double
    Dim probeElapsedMs As Double
    Dim batchInfos As Object
    Dim batchResults As Object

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
    legacyDevice = modQueryAdapter.ToBase64Unicode("LEGACY")
    legacyOkDevice = modQueryAdapter.ToBase64Unicode("LEGACY-OK")
    budgetDevice = modQueryAdapter.ToBase64Unicode("BUDGET")
    hangDevice = modQueryAdapter.ToBase64Unicode("HANG")
    Set output = fileSystem.CreateTextFile(tempScript, True, False)
    output.WriteLine "Option Explicit"
    output.WriteLine "Dim doc, d, u, b, node, nodes, i, fso, out, bm, hang"
    ' 每启动一次进程就追加一行，VBA 侧据此断言缺凭据时没有启动子进程，
    ' 以及批量查询多台设备只启动一次
    output.WriteLine "Set fso = CreateObject(""Scripting.FileSystemObject"")"
    output.WriteLine "fso.OpenTextFile(""" & callLog & """, 8, True).WriteLine ""call"""
    output.WriteLine "Set doc = CreateObject(""MSXML2.DOMDocument.6.0"")"
    output.WriteLine "doc.async = False"
    output.WriteLine "doc.loadXML WScript.StdIn.ReadAll"
    output.WriteLine "u = doc.documentElement.selectSingleNode(""user"").text"
    output.WriteLine "Set node = doc.documentElement.selectSingleNode(""bootstrap_user"")"
    output.WriteLine "If node Is Nothing Then b = """" Else b = node.text"
    ' 回显收到的业务预算，VBA 侧据此断言子脚本的截止时间早于父进程的强杀截止时间
    output.WriteLine "Set node = doc.documentElement.selectSingleNode(""budget_ms"")"
    output.WriteLine "If node Is Nothing Then bm = """" Else bm = node.text"
    ' 连接探测挂住不退：用于验证父进程的预算看门狗自己收手，不必等 cscript //T 兜底
    output.WriteLine "Set node = doc.documentElement.selectSingleNode(""operation"")"
    output.WriteLine "If Not node Is Nothing Then"
    output.WriteLine "  If node.text = ""probe"" Then WScript.Sleep 60000"
    output.WriteLine "End If"
    output.WriteLine "Set nodes = doc.documentElement.selectNodes(""devices/device"")"
    output.WriteLine "If nodes.length = 0 Then"
    output.WriteLine "  d = doc.documentElement.selectSingleNode(""device"").text"
    output.WriteLine "  WScript.StdOut.Write ResultFor(d, u, b, True)"
    ' LEGACY / LEGACY-OK：替身按旧形状只回一条 result，用于钉住
    ' 「整批性失败套到每台设备、单台成功不得外溢」两条规则
    output.WriteLine "ElseIf nodes.item(0).text = """ & legacyDevice & """ Then"
    output.WriteLine "  WScript.StdOut.Write ""<result><device>"" & nodes.item(0).text & " & _
        """</device><status>QUERY_FAILED</status><date></date>"" & " & _
        """<message>CONFIG_INVALID</message></result>"""
    output.WriteLine "ElseIf nodes.item(0).text = """ & legacyOkDevice & """ Then"
    output.WriteLine "  WScript.StdOut.Write ""<result><device>"" & nodes.item(0).text & " & _
        """</device><status>QUERY_SUCCESS</status><date>2027-05-29</date>"" & " & _
        """<message></message></result>"""
    output.WriteLine "Else"
    output.WriteLine "  hang = False"
    output.WriteLine "  For i = 0 To nodes.length - 1"
    output.WriteLine "    If nodes.item(i).text = """ & hangDevice & """ Then hang = True"
    output.WriteLine "  Next"
    output.WriteLine "  out = ""<results>"""
    ' HANG：模拟预算在批量中途耗尽——已经查完的设备照常写出，最后一台留空，
    ' 然后挂住不退等父进程强杀。写出的结果必须照常带回，留空的那台才记 ROUND_TIMEOUT。
    output.WriteLine "  If hang Then"
    output.WriteLine "    For i = 0 To nodes.length - 2"
    output.WriteLine "      out = out & ResultFor(nodes.item(i).text, u, b, False)"
    output.WriteLine "    Next"
    output.WriteLine "    WScript.StdOut.Write out & ""</results>"""
    output.WriteLine "    WScript.Sleep 60000"
    output.WriteLine "  End If"
    ' 台数多时不再补零碎填充：切批用例一次几百台，填充只会把响应撑到几兆
    output.WriteLine "  For i = 0 To nodes.length - 1"
    output.WriteLine "    out = out & ResultFor(nodes.item(i).text, u, b, nodes.length <= 8)"
    output.WriteLine "  Next"
    output.WriteLine "  WScript.StdOut.Write out & ""</results>"""
    output.WriteLine "End If"
    output.WriteLine "Function ResultFor(d, u, b, pad)"
    output.WriteLine "  Dim status, dt, msg, tail"
    output.WriteLine "  status = ""QUERY_SUCCESS"": dt = ""2027-05-29"": msg = """""
    output.WriteLine "  If b = """" Or b = u Then status = ""QUERY_FAILED"": " & _
        "dt = """": msg = ""BOOTSTRAP_NOT_SEPARATE"""
    output.WriteLine "  If d = """ & failDevice & """ Then status = ""QUERY_FAILED"": " & _
        "dt = """": msg = ""AUTH_REJECTED"""
    output.WriteLine "  If d = """ & budgetDevice & """ Then status = ""QUERY_FAILED"": " & _
        "dt = """": msg = ""BUDGET_"" & bm"
    output.WriteLine "  If u = """" Then status = ""QUERY_FAILED"": dt = """": " & _
        "msg = ""CREDENTIAL_UNAVAILABLE"""
    output.WriteLine "  tail = """""
    output.WriteLine "  If pad Then tail = ""<padding>"" & String(8192, ""x"") & " & _
        """</padding>"""
    output.WriteLine "  ResultFor = ""<result><device>"" & d & ""</device><status>"" & " & _
        "status & ""</status><date>"" & dt & ""</date><message>"" & msg & " & _
        """</message>"" & tail & ""</result>"""
    output.WriteLine "End Function"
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

    ' 3b. 批量查询：多台设备只启动一次子进程（握手与两层认证因此只做一次），
    '     各台设备各得其结果，单台失败不影响同批其余设备。
    callsBefore = BridgeCallCount(fileSystem, callLog)
    Set batchInfos = CreateObject("Scripting.Dictionary")
    batchInfos.CompareMode = vbBinaryCompare
    batchInfos.Add "B-001", Nothing
    batchInfos.Add "FAIL", Nothing
    batchInfos.Add "B-003", Nothing
    Set batchResults = modQueryAdapter.QueryDevicesViaAdapter(batchInfos)
    If BridgeCallCount(fileSystem, callLog) <> callsBefore + 1 Then
        Err.Raise vbObjectError + 3550, , "批量查询 3 台设备必须只启动一次桥接子进程，实测启动 " & _
            CStr(BridgeCallCount(fileSystem, callLog) - callsBefore) & " 次。"
    End If
    If batchResults.Count <> 3 Then
        Err.Raise vbObjectError + 3551, , "批量查询必须逐台回结果，实测 " & _
            CStr(batchResults.Count) & " 条。"
    End If
    If CStr(batchResults("B-001")("Status")) <> modDeviceExpiryRefresh.QS_SUCCESS Or _
       CStr(batchResults("B-003")("Status")) <> modDeviceExpiryRefresh.QS_SUCCESS Then
        Err.Raise vbObjectError + 3552, , "同批内正常设备必须各自返回成功。"
    End If
    If CDate(batchResults("B-003")("ValidDate")) <> DateSerial(2027, 5, 29) Then
        Err.Raise vbObjectError + 3553, , "批量结果必须按设备各自解析日期。"
    End If
    If CStr(batchResults("FAIL")("ErrorCode")) <> "AUTH_REJECTED" Then
        Err.Raise vbObjectError + 3554, , "同批内单台失败必须保留自己的错误码：" & _
            CStr(batchResults("FAIL")("ErrorCode"))
    End If

    ' 3c. 桥接只回一条结果时：失败对整批成立（会话建立之前就失败的形状）
    Set batchInfos = CreateObject("Scripting.Dictionary")
    batchInfos.CompareMode = vbBinaryCompare
    batchInfos.Add "LEGACY", Nothing
    batchInfos.Add "LEGACY-2", Nothing
    Set batchResults = modQueryAdapter.QueryDevicesViaAdapter(batchInfos)
    If CStr(batchResults("LEGACY")("ErrorCode")) <> "CONFIG_INVALID" Or _
       CStr(batchResults("LEGACY-2")("ErrorCode")) <> "CONFIG_INVALID" Then
        Err.Raise vbObjectError + 3555, , "单条失败结果必须套到同批每台设备上：" & _
            CStr(batchResults("LEGACY")("ErrorCode")) & "/" & _
            CStr(batchResults("LEGACY-2")("ErrorCode"))
    End If

    ' 3d. 反向：单条成功结果只认它自己那台设备，绝不外溢到没查过的设备
    Set batchInfos = CreateObject("Scripting.Dictionary")
    batchInfos.CompareMode = vbBinaryCompare
    batchInfos.Add "LEGACY-OK", Nothing
    batchInfos.Add "LEGACY-OTHER", Nothing
    Set batchResults = modQueryAdapter.QueryDevicesViaAdapter(batchInfos)
    If CStr(batchResults("LEGACY-OK")("Status")) <> modDeviceExpiryRefresh.QS_SUCCESS Then
        Err.Raise vbObjectError + 3556, , "单条成功结果必须归到它自己那台设备。"
    End If
    If CStr(batchResults("LEGACY-OTHER")("Status")) = modDeviceExpiryRefresh.QS_SUCCESS Then
        Err.Raise vbObjectError + 3557, , "一台设备的成功结果不得套到同批其他设备上。"
    End If
    If CStr(batchResults("LEGACY-OTHER")("ErrorCode")) <> "BRIDGE_FAILED" Then
        Err.Raise vbObjectError + 3558, , "桥接没有回结果的设备必须按桥接失败记：" & _
            CStr(batchResults("LEGACY-OTHER")("ErrorCode"))
    End If

    ' 3e. 交给子脚本的业务截止时间必须早于父进程的强杀截止时间。
    '     子脚本在自己的预算末尾才把整批结果一次性写出，两个截止时间相同的话，
    '     结果还没写完进程就被杀了，已经查到的设备也会被当成整轮超时。
    If modCalibrationBridge.ScriptBudgetMsForSelfTest(30000) >= 30000 Then
        Err.Raise vbObjectError + 3560, , _
            "交给子脚本的业务截止时间必须早于父进程的强杀截止时间。"
    End If
    If modCalibrationBridge.ScriptBudgetMsForSelfTest(0) < 0 Then
        Err.Raise vbObjectError + 3561, , "剩余预算不足一段宽限时业务截止时间不得为负。"
    End If
    modQueryAdapter.StartRoundBudget 30000
    Set batchInfos = CreateObject("Scripting.Dictionary")
    batchInfos.CompareMode = vbBinaryCompare
    batchInfos.Add "BUDGET", Nothing
    Set batchResults = modQueryAdapter.QueryDevicesViaAdapter(batchInfos)
    If CStr(batchResults("BUDGET")("ErrorCode")) <> "BUDGET_" & _
        CStr(modCalibrationBridge.ScriptBudgetMsForSelfTest(30000)) Then
        Err.Raise vbObjectError + 3562, , "请求里的业务预算不是扣掉序列化宽限后的口径：" & _
            CStr(batchResults("BUDGET")("ErrorCode"))
    End If

    ' 3f. 预算在批量中途耗尽：替身写出已经查完的设备后挂住不退，等父进程的预算
    '     看门狗强杀。已经写出的结果必须照常带回，只有没写出的那台才记 ROUND_TIMEOUT。
    Set batchInfos = CreateObject("Scripting.Dictionary")
    batchInfos.CompareMode = vbBinaryCompare
    batchInfos.Add "T-001", Nothing
    batchInfos.Add "HANG", Nothing
    batchInfos.Add "T-003", Nothing
    ' 预算要真的走表才会到期：计时段之外的时间一律不计（见 modQueryAdapter.GetRoundElapsedMs）
    modQueryAdapter.StartRoundBudget 3500
    modQueryAdapter.BeginQuerySegment
    Set batchResults = modQueryAdapter.QueryDevicesViaAdapter(batchInfos)
    modQueryAdapter.EndQuerySegment
    If CStr(batchResults("T-001")("Status")) <> modDeviceExpiryRefresh.QS_SUCCESS Or _
       CStr(batchResults("HANG")("Status")) <> modDeviceExpiryRefresh.QS_SUCCESS Then
        Err.Raise vbObjectError + 3563, , "强杀之前已经写出的结果必须照常带回：" & _
            CStr(batchResults("T-001")("ErrorCode")) & "/" & _
            CStr(batchResults("HANG")("ErrorCode"))
    End If
    If CStr(batchResults("T-003")("ErrorCode")) <> "ROUND_TIMEOUT" Then
        Err.Raise vbObjectError + 3564, , "没能写出结果的设备必须逐台登记 ROUND_TIMEOUT：" & _
            CStr(batchResults("T-003")("ErrorCode"))
    End If

    ' 3g. 超过协议台数上限（桥接的 MAX_BATCH_DEVICES = 256）时必须按容量切批：
    '     一次把全部设备发出去会被整批判 CONFIG_INVALID，一台也查不成。
    modQueryAdapter.StartRoundBudget 30000
    Set bulkInfos = CreateObject("Scripting.Dictionary")
    bulkInfos.CompareMode = vbBinaryCompare
    For bulkIndex = 1 To 300
        bulkInfos.Add "BULK-" & Format$(bulkIndex, "000"), Nothing
    Next bulkIndex
    callsBefore = BridgeCallCount(fileSystem, callLog)
    Set batchResults = modQueryAdapter.QueryDevicesViaAdapter(bulkInfos)
    expectedCalls = BridgeCallCount(fileSystem, callLog) - callsBefore
    If expectedCalls <> 2 Then
        Err.Raise vbObjectError + 3565, , "300 台设备必须按 256 台上限切成 2 批，实测启动 " & _
            CStr(expectedCalls) & " 次。"
    End If
    If batchResults.Count <> 300 Then
        Err.Raise vbObjectError + 3566, , "切批后每台设备都要有结果，实测 " & _
            CStr(batchResults.Count) & " 条。"
    End If
    For bulkIndex = 1 To 300
        If CStr(batchResults("BULK-" & Format$(bulkIndex, "000"))("Status")) <> _
            modDeviceExpiryRefresh.QS_SUCCESS Then
            Err.Raise vbObjectError + 3567, , "切批后不得出现整批失败（第 " & _
                CStr(bulkIndex) & " 台）：" & _
                CStr(batchResults("BULK-" & Format$(bulkIndex, "000"))("ErrorCode"))
        End If
    Next bulkIndex

    ' 3h. 请求长度上限（桥接的 MAX_REQUEST_CHARS = 65536）与台数上限同属协议容量：
    '     编号异常长时按台数切出来的批仍会超长，必须对半再拆，不能整批判 CONFIG_INVALID。
    Set batchInfos = CreateObject("Scripting.Dictionary")
    batchInfos.CompareMode = vbBinaryCompare
    batchInfos.Add String$(10000, "A"), Nothing
    batchInfos.Add String$(10000, "B"), Nothing
    callsBefore = BridgeCallCount(fileSystem, callLog)
    Set batchResults = modQueryAdapter.QueryDevicesViaAdapter(batchInfos)
    expectedCalls = BridgeCallCount(fileSystem, callLog) - callsBefore
    If expectedCalls <> 2 Then
        Err.Raise vbObjectError + 3568, , "超长请求必须对半拆开分别发出，实测启动 " & _
            CStr(expectedCalls) & " 次。"
    End If
    If CStr(batchResults(String$(10000, "A"))("Status")) <> _
        modDeviceExpiryRefresh.QS_SUCCESS Or _
       CStr(batchResults(String$(10000, "B"))("Status")) <> _
        modDeviceExpiryRefresh.QS_SUCCESS Then
        Err.Raise vbObjectError + 3569, , "拆开后每台设备都必须各自返回成功：" & _
            CStr(batchResults(String$(10000, "A"))("ErrorCode")) & "/" & _
            CStr(batchResults(String$(10000, "B"))("ErrorCode"))
    End If

    ' 3i. 连接探测同样受探测预算控制：替身挂住不退时，父进程的预算看门狗要自己收手
    '     并返回 ROUND_TIMEOUT，不能一直等到脚本宿主 //T 的兜底超时（预算 + 5 秒）。
    '     探测不属于校对轮次，结束后整份预算状态要按探测前的快照还原。
    modQueryAdapter.StartRoundBudget 30000
    probeStart = Timer
    probeResult = modCalibrationBridge.ProbeCalibrationService()
    probeElapsedMs = (Timer - probeStart) * 1000#
    If probeElapsedMs < 0 Then probeElapsedMs = probeElapsedMs + 86400000#
    If probeResult <> "QUERY_FAILED ROUND_TIMEOUT" Then
        Err.Raise vbObjectError + 3570, , "探测挂死时必须按整轮超时收手：" & probeResult
    End If
    If probeElapsedMs > 12000# Then
        Err.Raise vbObjectError + 3571, , "探测没有受预算控制，等到了脚本宿主的兜底超时：" & _
            CStr(CLng(probeElapsedMs)) & "ms"
    End If
    If modQueryAdapter.IsQuerySegmentOpen() Then
        Err.Raise vbObjectError + 3572, , "探测结束后查询计时段必须已经合上。"
    End If
    If modQueryAdapter.GetRoundTotalBudgetMs() <> 30000 Then
        Err.Raise vbObjectError + 3573, , "探测结束后必须还原探测前的整轮预算：" & _
            CStr(modQueryAdapter.GetRoundTotalBudgetMs())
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

    ' 3b. 真实脚本的批量形状（全程不联网）：缺接入账号时在建立会话之前就失败，
    '     必须回 results 根节点并逐台各一条结果，而不是只回一条把其余设备丢掉。
    Set process = shell.Exec(Chr$(34) & Environ$("SystemRoot") & _
        "\System32\cscript.exe" & Chr$(34) & " //NoLogo //E:VBScript //T:20 " & _
        Chr$(34) & scriptPath & Chr$(34))
    process.StdIn.Write OfflineBatchRequestXml()
    process.StdIn.Close
    stdOutText = process.StdOut.ReadAll
    If InStr(1, stdOutText, "<results>", vbTextCompare) = 0 Then
        Err.Raise vbObjectError + 3544, , _
            "批量请求未返回 results 根节点，标准输出：" & Left$(stdOutText, 200)
    End If
    If CountOccurrences(stdOutText, "<result>") <> 3 Then
        Err.Raise vbObjectError + 3545, , "批量请求必须逐台各回一条结果，实测 " & _
            CStr(CountOccurrences(stdOutText, "<result>")) & " 条。"
    End If
    If CountOccurrences(stdOutText, "BOOTSTRAP_CREDENTIAL_UNAVAILABLE") <> 3 Then
        Err.Raise vbObjectError + 3546, , _
            "整批性失败必须逐台登记，标准输出：" & Left$(stdOutText, 300)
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

' 离线批量请求：三台设备、空凭据。桥接在握手之前就会判定接入账号缺失，
' 因此不会发出任何网络请求，但仍必须按批量形状逐台回结果。
Private Function OfflineBatchRequestXml() As String
    Dim xml As String
    Dim i As Long

    xml = "<request><device>" & _
        modQueryAdapter.ToBase64Unicode("BATCH-1") & "</device>" & _
        "<bootstrap_user></bootstrap_user><bootstrap_password></bootstrap_password>" & _
        "<user></user><password></password>" & _
        "<host>localhost</host><port>8081</port>" & _
        "<budget_ms>3000</budget_ms><operation>query</operation><devices>"
    For i = 1 To 3
        xml = xml & "<device>" & _
            modQueryAdapter.ToBase64Unicode("BATCH-" & CStr(i)) & "</device>"
    Next i
    OfflineBatchRequestXml = xml & "</devices></request>"
End Function

' 子串出现次数：批量响应要数 result 条数，断言与失败消息共用同一个计数
Private Function CountOccurrences( _
    ByVal text As String, ByVal token As String) As Long

    If Len(token) = 0 Then Exit Function
    CountOccurrences = (Len(text) - Len(Replace(text, token, ""))) \ Len(token)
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
