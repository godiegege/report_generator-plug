' calibration_bridge/bridge.vbs
' 计量系统固定设备查询桥接（VBScript 版，由 Windows 脚本宿主 cscript 执行）。
' 只接受设备编号（记录单"编号"列的出厂编号），内部固定按 bzyqb.ccbh 参数化只读包含匹配；
' 凭据仅在进程内存中。标准输出返回设备编号、状态、有效期和错误代码，
' 查询成功时另带管理编号 yqbh、仪器名称 yqmc、检定日期 jdrq 和内部 sid。
' 设备编号全程按文本处理，只做首尾去空格，不转数字，前导零原样保留。
' 不提供任意查询语句接口，不调用写操作接口。
' 说明：本文件保存为无 BOM 的 UTF-8，全部字符串字面量均为 ASCII，
' 中文只出现在注释中，因此在任何系统代码页下均可被 cscript 正确执行。
Option Explicit

Dim BRIDGE_ERROR
BRIDGE_ERROR = vbObjectError + 4096

Const MAX_BODY = 8388608        ' HTTP 响应体上限 8 MB
Const MAX_DECODED = 33554432    ' zlib 解压后上限 32 MB
Const MAX_REQUEST_CHARS = 65536
Const ROUND_BUDGET_CAP_MS = 30000
Const CONNECT_TIMEOUT_MS = 3000
Const RESPONSE_TIMEOUT_MS = 5000
' 单次认证过程内两层认证的次数上限：首次 + 会话被拒后重认证一次，禁止无限重试。
' 认证成功后计数归零：一次运行要连查多台设备，会话中途过期时后面的设备仍须能重认证。
Const MAX_AUTH_ATTEMPTS = 2
' 一次运行最多处理的设备台数：请求本身已受 MAX_REQUEST_CHARS 限制，这里再挡一道
Const MAX_BATCH_DEVICES = 256

' 设备查询：出厂编号不区分大小写的字面包含匹配；管理编号不参与匹配
Dim DEVICE_SQL
DEVICE_SQL = "select" & vbLf & _
    "    bzyqb.yqbh, bzyqb.ccbh, bzyqb.yqmc," & vbLf & _
    "    case when bzyqb.jddw2='3' then bzyqb.jdsj1" & vbLf & _
    "         else bzyqsyb_max_view.jdrq end as jdrq," & vbLf & _
    "    case when bzyqb.jddw2='3' then bzyqb.yqrq" & vbLf & _
    "         else bzyqsyb_max_view.yxrq end as yxrq," & vbLf & _
    "    bzyqb.jddw2, bzyqb.sid" & vbLf & _
    "from bzyqb" & vbLf & _
    "left join bzyqsyb_max_view on bzyqsyb_max_view.yqid = bzyqb.sid" & vbLf & _
    "where upper(bzyqb.ccbh) like upper(:deviceNo) escape '!'"

' 业务用户查询（第二层）：固定语句 + 参数化登录标识，只读不写
Dim USER_SQL
USER_SQL = "select" & vbLf & _
    "    rsb.ry_xh, rsb.ry_code, rsb.name, rsb.ksdm," & vbLf & _
    "    rsb.pwd, rsb.ycwcs, rsb.canload, rjsydwb.sid" & vbLf & _
    "from rsb" & vbLf & _
    "left join ksdmb on rsb.ksdm = ksdmb.ksdm" & vbLf & _
    "left join rjsydwb on ksdmb.dwbh = rjsydwb.sid" & vbLf & _
    "where (" & vbLf & _
    "    ry_code = :yfdm" & vbLf & _
    "    or Name = :Name" & vbLf & _
    "    or (ry_code + zym = :ayfdm)" & vbLf & _
    ")" & vbLf & _
    "and isnull(canload, '') <> '1'"

' 业务密码本地编码掩码：stored(i) = password(i) XOR mask(i)。
' 只对当前已取得实样的 8 字节 ASCII 密码验证过，其他长度一律显式拒绝。
Dim PASSWORD_XOR_MASK
PASSWORD_XOR_MASK = Array(8, 5, 1, 14, 7, 3, 8, 5)

' ---- 2 的幂表（位运算用） ----
Dim gPow2(30)
Dim gPowIndex
For gPowIndex = 0 To 30
    gPow2(gPowIndex) = CLng(2 ^ gPowIndex)
Next

' ---- 客户端会话状态（仅本进程内存） ----
' gCookie + gApicode 为协议会话；gBusinessUser 为业务认证通过后的用户代码；
' gAuthenticated 表示两层认证均已完成，可直接复用当前会话。
Dim gHost, gPort, gCookie, gApicode, gLocalIp
Dim gBusinessUser, gAuthenticated, gAuthAttempts
Dim gBudgetStart, gBudgetSec

' ---- 最近一次 HTTP 响应 ----
Dim gHttpStatus, gHttpHeaders, gHttpBody, gHttpBodyLen

' ==================================================================
' 通用错误：描述只含固定错误代码，不带服务器响应或会话信息
' ==================================================================
Sub Fail(code)
    Err.Raise BRIDGE_ERROR, "bridge", code
End Sub

Function MinLng(a, b)
    If a < b Then MinLng = a Else MinLng = b
End Function

' ==================================================================
' 时间预算
' ==================================================================
Sub StartBudget(budgetMs)
    Dim ms
    ms = budgetMs
    If ms < 0 Then ms = 0
    If ms > ROUND_BUDGET_CAP_MS Then ms = ROUND_BUDGET_CAP_MS
    gBudgetStart = Timer
    gBudgetSec = ms / 1000
End Sub

Function RemainingMs(limitMs)
    Dim remain
    remain = RemainingBudgetMs()
    If remain <= 0 Then Fail "ROUND_TIMEOUT"
    RemainingMs = MinLng(limitMs, remain)
End Function

' 剩余预算（毫秒），不抛错：批量查询在每台设备之前自行判断，
' 预算耗尽的设备逐台登记 ROUND_TIMEOUT，已经查完的设备结果照常带回。
Function RemainingBudgetMs()
    Dim elapsed
    elapsed = Timer - gBudgetStart
    If elapsed < 0 Then elapsed = elapsed + 86400
    RemainingBudgetMs = CLng((gBudgetSec - elapsed) * 1000)
End Function

' ==================================================================
' 字节工具：字节数组 <-> 十六进制字符串 <-> Long 数组
' VBScript 不能直接按下标访问 Byte 数组，因此统一转成 Long 数组处理
' ==================================================================
Function NewHexNode()
    Dim doc
    Set doc = CreateObject("MSXML2.DOMDocument.6.0")
    Set NewHexNode = doc.createElement("b")
    NewHexNode.dataType = "bin.hex"
End Function

Function NewBase64Node()
    Dim doc
    Set doc = CreateObject("MSXML2.DOMDocument.6.0")
    Set NewBase64Node = doc.createElement("b")
    NewBase64Node.dataType = "bin.base64"
End Function

Function Hex2(v)
    Hex2 = Right("0" & Hex(v), 2)
End Function

' 字节数组 -> Long 数组（0..255）
Function BytesToArray(bytes)
    Dim node, hx, n, i, arr
    If IsEmpty(bytes) Or IsNull(bytes) Then
        BytesToArray = Array()
        Exit Function
    End If
    n = LenB(bytes)
    If n = 0 Then
        BytesToArray = Array()
        Exit Function
    End If
    Set node = NewHexNode()
    node.nodeTypedValue = bytes
    hx = node.text
    ReDim arr(n - 1)
    For i = 0 To n - 1
        arr(i) = CLng("&H" & Mid(hx, 2 * i + 1, 2))
    Next
    BytesToArray = arr
End Function

' 十六进制字符串 -> 字节数组
Function HexToBytes(hx)
    Dim node
    Set node = NewHexNode()
    node.text = hx
    HexToBytes = node.nodeTypedValue
End Function

Function BytesToBase64(bytes)
    Dim node
    Set node = NewBase64Node()
    node.nodeTypedValue = bytes
    BytesToBase64 = Replace(Replace(node.text, vbCr, ""), vbLf, "")
End Function

Function Base64ToArray(b64)
    Dim node
    If Len(Trim(b64)) = 0 Then
        Base64ToArray = Array()
        Exit Function
    End If
    Set node = NewBase64Node()
    node.text = b64
    Base64ToArray = BytesToArray(node.nodeTypedValue)
End Function

' UTF-16LE Base64 -> 字符串（VBA 侧使用 modQueryAdapter.ToBase64Unicode 编码）
Function Utf16Base64ToString(b64)
    Dim arr, i, s
    arr = Base64ToArray(b64)
    s = ""
    For i = 0 To UBound(arr) - 1 Step 2
        s = s & ChrW(arr(i) + arr(i + 1) * 256)
    Next
    Utf16Base64ToString = s
End Function

' 字符串 -> UTF-16LE Base64
Function StringToUtf16Base64(s)
    Dim i, cp, hx
    If Len(s) = 0 Then
        StringToUtf16Base64 = ""
        Exit Function
    End If
    hx = ""
    For i = 1 To Len(s)
        cp = AscW(Mid(s, i, 1))
        If cp < 0 Then cp = cp + 65536
        hx = hx & Hex2(cp And 255) & Hex2(cp \ 256)
    Next
    StringToUtf16Base64 = BytesToBase64(HexToBytes(hx))
End Function

' 字符串 -> UTF-8 十六进制
Function Utf8Hex(s)
    Dim i, cp, lo, hx
    hx = ""
    i = 1
    Do While i <= Len(s)
        cp = AscW(Mid(s, i, 1))
        If cp < 0 Then cp = cp + 65536
        If cp >= &HD800 And cp <= &HDBFF And i < Len(s) Then
            lo = AscW(Mid(s, i + 1, 1))
            If lo < 0 Then lo = lo + 65536
            If lo >= &HDC00 And lo <= &HDFFF Then
                cp = 65536 + (cp - &HD800) * 1024 + (lo - &HDC00)
                i = i + 1
            End If
        End If
        If cp < 128 Then
            hx = hx & Hex2(cp)
        ElseIf cp < 2048 Then
            hx = hx & Hex2(192 + cp \ 64) & Hex2(128 + (cp And 63))
        ElseIf cp < 65536 Then
            hx = hx & Hex2(224 + cp \ 4096) & Hex2(128 + ((cp \ 64) And 63)) & _
                Hex2(128 + (cp And 63))
        Else
            hx = hx & Hex2(240 + cp \ 262144) & Hex2(128 + ((cp \ 4096) And 63)) & _
                Hex2(128 + ((cp \ 64) And 63)) & Hex2(128 + (cp And 63))
        End If
        i = i + 1
    Loop
    Utf8Hex = hx
End Function

' 严格 UTF-8 解码；非法序列抛出 UTF8_INVALID
Function Utf8Decode(arr, offset, length)
    Dim i, b, cp, extra, k, s, endPos
    s = ""
    i = offset
    endPos = offset + length
    Do While i < endPos
        b = arr(i)
        If b < 128 Then
            cp = b
            extra = 0
        ElseIf b >= 194 And b <= 223 Then
            cp = b And 31
            extra = 1
        ElseIf b >= 224 And b <= 239 Then
            cp = b And 15
            extra = 2
        ElseIf b >= 240 And b <= 244 Then
            cp = b And 7
            extra = 3
        Else
            Fail "UTF8_INVALID"
        End If
        If i + extra >= endPos Then Fail "UTF8_INVALID"
        For k = 1 To extra
            b = arr(i + k)
            If b < 128 Or b > 191 Then Fail "UTF8_INVALID"
            cp = cp * 64 + (b And 63)
        Next
        If extra = 2 And cp < 2048 Then Fail "UTF8_INVALID"
        If extra = 3 And (cp < 65536 Or cp > 1114111) Then Fail "UTF8_INVALID"
        If cp >= &HD800 And cp <= &HDFFF Then Fail "UTF8_INVALID"
        If cp < 65536 Then
            s = s & ChrW(cp)
        Else
            cp = cp - 65536
            s = s & ChrW(&HD800 + cp \ 1024) & ChrW(&HDC00 + (cp And 1023))
        End If
        i = i + extra + 1
    Loop
    Utf8Decode = s
End Function

' 按指定 ADODB 字符集解码字节片段
Function DecodeWithCharset(arr, offset, length, charset)
    Dim hx, i, stream
    hx = ""
    For i = offset To offset + length - 1
        hx = hx & Hex2(arr(i))
    Next
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 1
    stream.Open
    If Len(hx) > 0 Then stream.Write HexToBytes(hx)
    stream.Position = 0
    stream.Type = 2
    stream.Charset = charset
    DecodeWithCharset = stream.ReadText
    stream.Close
End Function

' 参考实现 _decode_ansi：去除尾部 0 后依次尝试 utf-8、cp936、latin1
Function DecodeAnsi(arr, offset, length)
    Dim n, s, i
    n = length
    Do While n > 0
        If arr(offset + n - 1) <> 0 Then Exit Do
        n = n - 1
    Loop
    On Error Resume Next
    s = Utf8Decode(arr, offset, n)
    If Err.Number = 0 Then
        On Error GoTo 0
        DecodeAnsi = s
        Exit Function
    End If
    Err.Clear
    s = DecodeWithCharset(arr, offset, n, "gb2312")
    If Err.Number = 0 Then
        On Error GoTo 0
        DecodeAnsi = s
        Exit Function
    End If
    Err.Clear
    On Error GoTo 0
    s = ""
    For i = offset To offset + n - 1
        s = s & ChrW(arr(i))
    Next
    DecodeAnsi = s
End Function

Function DecodeUtf16(arr, offset, length)
    Dim s, i
    If length Mod 2 <> 0 Then
        DecodeUtf16 = DecodeAnsi(arr, offset, length)
        Exit Function
    End If
    s = ""
    For i = offset To offset + length - 1 Step 2
        s = s & ChrW(arr(i) + arr(i + 1) * 256)
    Next
    Do While Len(s) > 0
        If Right(s, 1) <> ChrW(0) Then Exit Do
        s = Left(s, Len(s) - 1)
    Loop
    DecodeUtf16 = s
End Function

' ==================================================================
' 最小 JSON 解析（登录响应）
' 对象与数组均以 Dictionary 表示；数组键为 0 起的整数
' ==================================================================
Dim gJson, gJsonPos

Sub JsonSkipWs()
    Do While gJsonPos <= Len(gJson)
        If InStr(" " & vbTab & vbCr & vbLf, Mid(gJson, gJsonPos, 1)) = 0 Then Exit Do
        gJsonPos = gJsonPos + 1
    Loop
End Sub

' 解析一个值写入 holder；返回值仅用于区分对象与标量
Function JsonValueHolder(ByRef holder)
    Dim ch
    If gJsonPos > Len(gJson) Then Fail "AUTH_RESPONSE_INVALID"
    ch = Mid(gJson, gJsonPos, 1)
    If ch = "{" Then
        Set holder = JsonObject()
    ElseIf ch = "[" Then
        Set holder = JsonArray()
    ElseIf ch = """" Then
        holder = JsonString()
    ElseIf ch = "t" Then
        JsonExpect "true"
        holder = True
    ElseIf ch = "f" Then
        JsonExpect "false"
        holder = False
    ElseIf ch = "n" Then
        JsonExpect "null"
        holder = Null
    Else
        holder = JsonNumber()
    End If
    If IsObject(holder) Then Set JsonValueHolder = holder Else JsonValueHolder = holder
End Function

Sub JsonExpect(word)
    If Mid(gJson, gJsonPos, Len(word)) <> word Then Fail "AUTH_RESPONSE_INVALID"
    gJsonPos = gJsonPos + Len(word)
End Sub

Function JsonObject()
    Dim dict, key, v
    Set dict = CreateObject("Scripting.Dictionary")
    gJsonPos = gJsonPos + 1
    JsonSkipWs
    If Mid(gJson, gJsonPos, 1) = "}" Then
        gJsonPos = gJsonPos + 1
        Set JsonObject = dict
        Exit Function
    End If
    Do
        JsonSkipWs
        If Mid(gJson, gJsonPos, 1) <> """" Then Fail "AUTH_RESPONSE_INVALID"
        key = JsonString()
        JsonSkipWs
        If Mid(gJson, gJsonPos, 1) <> ":" Then Fail "AUTH_RESPONSE_INVALID"
        gJsonPos = gJsonPos + 1
        JsonSkipWs
        v = Empty
        If IsObject(JsonValueHolder(v)) Then Set dict(key) = v Else dict(key) = v
        JsonSkipWs
        If Mid(gJson, gJsonPos, 1) = "," Then
            gJsonPos = gJsonPos + 1
        ElseIf Mid(gJson, gJsonPos, 1) = "}" Then
            gJsonPos = gJsonPos + 1
            Exit Do
        Else
            Fail "AUTH_RESPONSE_INVALID"
        End If
    Loop
    Set JsonObject = dict
End Function

Function JsonArray()
    Dim list, v, index
    Set list = CreateObject("Scripting.Dictionary")
    gJsonPos = gJsonPos + 1
    JsonSkipWs
    index = 0
    If Mid(gJson, gJsonPos, 1) = "]" Then
        gJsonPos = gJsonPos + 1
        Set JsonArray = list
        Exit Function
    End If
    Do
        JsonSkipWs
        v = Empty
        If IsObject(JsonValueHolder(v)) Then Set list(index) = v Else list(index) = v
        index = index + 1
        JsonSkipWs
        If Mid(gJson, gJsonPos, 1) = "," Then
            gJsonPos = gJsonPos + 1
        ElseIf Mid(gJson, gJsonPos, 1) = "]" Then
            gJsonPos = gJsonPos + 1
            Exit Do
        Else
            Fail "AUTH_RESPONSE_INVALID"
        End If
    Loop
    Set JsonArray = list
End Function

Function JsonString()
    Dim s, ch, code
    s = ""
    gJsonPos = gJsonPos + 1
    Do
        If gJsonPos > Len(gJson) Then Fail "AUTH_RESPONSE_INVALID"
        ch = Mid(gJson, gJsonPos, 1)
        gJsonPos = gJsonPos + 1
        If ch = """" Then Exit Do
        If ch = "\" Then
            ch = Mid(gJson, gJsonPos, 1)
            gJsonPos = gJsonPos + 1
            Select Case ch
                Case """", "\", "/"
                    s = s & ch
                Case "b"
                    s = s & ChrW(8)
                Case "f"
                    s = s & ChrW(12)
                Case "n"
                    s = s & vbLf
                Case "r"
                    s = s & vbCr
                Case "t"
                    s = s & vbTab
                Case "u"
                    code = Mid(gJson, gJsonPos, 4)
                    If Len(code) < 4 Or Not IsHex4(code) Then Fail "AUTH_RESPONSE_INVALID"
                    s = s & ChrW(CLng("&H" & code))
                    gJsonPos = gJsonPos + 4
                Case Else
                    Fail "AUTH_RESPONSE_INVALID"
            End Select
        ElseIf AscW(ch) < 32 And AscW(ch) >= 0 Then
            Fail "AUTH_RESPONSE_INVALID"
        Else
            s = s & ch
        End If
    Loop
    JsonString = s
End Function

Function IsHex4(text)
    Dim i
    IsHex4 = False
    For i = 1 To 4
        If InStr("0123456789abcdefABCDEF", Mid(text, i, 1)) = 0 Then Exit Function
    Next
    IsHex4 = True
End Function

Function JsonNumber()
    Dim startPos, text, ch
    startPos = gJsonPos
    Do While gJsonPos <= Len(gJson)
        ch = Mid(gJson, gJsonPos, 1)
        If InStr("+-0123456789.eE", ch) = 0 Then Exit Do
        gJsonPos = gJsonPos + 1
    Loop
    text = Mid(gJson, startPos, gJsonPos - startPos)
    If Len(text) = 0 Or Not IsNumeric(text) Then Fail "AUTH_RESPONSE_INVALID"
    If InStr(text, ".") = 0 And InStr(text, "e") = 0 And InStr(text, "E") = 0 Then
        If Len(text) > 10 Then
            JsonNumber = CDbl(text)
        Else
            JsonNumber = CLng(text)
        End If
    Else
        JsonNumber = CDbl(text)
    End If
End Function

Function JsonParseHolder(text, ByRef holder)
    gJson = text
    gJsonPos = 1
    JsonSkipWs
    If IsObject(JsonValueHolder(holder)) Then Set JsonParseHolder = holder Else JsonParseHolder = holder
    JsonSkipWs
    If gJsonPos <= Len(gJson) Then Fail "AUTH_RESPONSE_INVALID"
End Function

Function IsIntegerValue(v)
    IsIntegerValue = (VarType(v) = vbInteger Or VarType(v) = vbLong)
End Function

' ==================================================================
' MessagePack 编码（请求 envelope），输出十六进制字符串
' ==================================================================
Function Hex16BE(n)
    Hex16BE = Hex2(n \ 256) & Hex2(n And 255)
End Function

Function Hex32BE(n)
    Dim d
    d = CDbl(n)
    Hex32BE = Hex2(Int(d / 16777216)) & Hex2(Int(d / 65536) And 255) & _
        Hex2(Int(d / 256) And 255) & Hex2(d - Int(d / 256) * 256)
End Function

Function MpStr(s)
    Dim hx, n
    hx = Utf8Hex(s)
    n = Len(hx) \ 2
    If n < 32 Then
        MpStr = Hex2(160 + n) & hx
    ElseIf n < 256 Then
        MpStr = "D9" & Hex2(n) & hx
    ElseIf n < 65536 Then
        MpStr = "DA" & Hex16BE(n) & hx
    Else
        MpStr = "DB" & Hex32BE(n) & hx
    End If
End Function

Function MpMapHeader(n)
    If n < 16 Then MpMapHeader = Hex2(128 + n) Else MpMapHeader = "DE" & Hex16BE(n)
End Function

Function MpArrayHeader(n)
    If n < 16 Then MpArrayHeader = Hex2(144 + n) Else MpArrayHeader = "DC" & Hex16BE(n)
End Function

' 通用 db_query envelope，键顺序与官方客户端抓包一致。
' __user/__usertag/__usermodule 属于可选审计元数据：user 为空时整组省略。
Function DbQueryEnvelopeHex(sqlScript, paramCount, paramsHex, user, tag)
    Dim hx
    If Len(user) = 0 Then hx = MpMapHeader(3) Else hx = MpMapHeader(6)
    hx = hx & _
        MpStr("list") & MpArrayHeader(1) & MpMapHeader(3) & _
            MpStr("__obj") & "C0" & _
            MpStr("id") & MpStr("main") & _
            MpStr("sql") & MpMapHeader(2) & _
                MpStr("script") & MpStr(sqlScript) & _
                MpStr("params") & MpMapHeader(paramCount) & paramsHex & _
        MpStr("datasource") & MpStr("xdamis") & _
        MpStr("response") & MpStr("cds.data")
    If Len(user) > 0 Then
        hx = hx & _
            MpStr("__user") & MpStr(user) & _
            MpStr("__usertag") & MpStr(tag) & _
            MpStr("__usermodule") & MpStr("mizhcxjm")
    End If
    DbQueryEnvelopeHex = hx
End Function

' 仅两端添加通配符，编号自身的 !、%、_、[ 均按普通字符匹配
Function FactoryNumberPattern(device)
    Dim literal
    literal = Replace(device, "!", "!!")
    literal = Replace(literal, "%", "!%")
    literal = Replace(literal, "_", "!_")
    literal = Replace(literal, "[", "![")
    FactoryNumberPattern = "%" & literal & "%"
End Function

' 固定 SQL + 参数化出厂编号包含模式；审计字段用业务认证得到的用户代码
Function DeviceQueryEnvelopeHex(device, user, tag)
    DeviceQueryEnvelopeHex = DbQueryEnvelopeHex(DEVICE_SQL, 1, _
        MpStr("deviceNo") & MpStr(FactoryNumberPattern(device)), user, tag)
End Function

' 业务用户查询：登录标识同时作为三个参数；此时业务用户尚未确定，不带审计元数据
Function UserQueryEnvelopeHex(loginName)
    UserQueryEnvelopeHex = DbQueryEnvelopeHex(USER_SQL, 3, _
        MpStr("yfdm") & MpStr(loginName) & _
        MpStr("Name") & MpStr(loginName) & _
        MpStr("ayfdm") & MpStr(loginName), "", "")
End Function

' ==================================================================
' MessagePack 解码（响应 envelope）
' bin 类型不复制数据，返回 Dictionary{bin=True, offset, length}
' ==================================================================
Dim gMp, gMpPos, gMpEnd

Sub MpNeed(n)
    If gMpPos + n > gMpEnd Then Fail "RESPONSE_PARSE_FAILED"
End Sub

Function MpUInt(n)
    Dim i, d
    MpNeed n
    d = 0
    For i = 0 To n - 1
        d = d * 256 + gMp(gMpPos + i)
    Next
    gMpPos = gMpPos + n
    If d <= 2147483647 Then MpUInt = CLng(d) Else MpUInt = d
End Function

Function MpSInt(n)
    Dim d, limit
    d = CDbl(MpUInt(n))
    limit = 2 ^ (8 * n)
    If d >= limit / 2 Then d = d - limit
    If d >= -2147483648 And d <= 2147483647 Then MpSInt = CLng(d) Else MpSInt = d
End Function

' 大端字节序 IEEE754 双精度；Inf/NaN 返回 Null
Function Float64FromBytes(b0, b1, b2, b3, b4, b5, b6, b7)
    Dim sign, expo, mant
    sign = b0 \ 128
    expo = (b0 And 127) * 16 + b1 \ 16
    mant = CDbl(b1 And 15)
    mant = mant * 256 + b2
    mant = mant * 256 + b3
    mant = mant * 256 + b4
    mant = mant * 256 + b5
    mant = mant * 256 + b6
    mant = mant * 256 + b7
    If expo = 2047 Then
        Float64FromBytes = Null
        Exit Function
    ElseIf expo = 0 Then
        Float64FromBytes = mant * 2 ^ (-1074)
    Else
        Float64FromBytes = (1 + mant / 4503599627370496) * 2 ^ (expo - 1023)
    End If
    If sign = 1 Then Float64FromBytes = -Float64FromBytes
End Function

Function MpFloat64BE()
    Dim p
    MpNeed 8
    p = gMpPos
    gMpPos = gMpPos + 8
    MpFloat64BE = Float64FromBytes(gMp(p), gMp(p + 1), gMp(p + 2), gMp(p + 3), _
        gMp(p + 4), gMp(p + 5), gMp(p + 6), gMp(p + 7))
End Function

Function MpFloat32BE()
    Dim p, sign, expo, mant
    MpNeed 4
    p = gMpPos
    gMpPos = gMpPos + 4
    sign = gMp(p) \ 128
    expo = (gMp(p) And 127) * 2 + gMp(p + 1) \ 128
    mant = CDbl(gMp(p + 1) And 127) * 65536 + gMp(p + 2) * 256 + gMp(p + 3)
    If expo = 255 Then
        MpFloat32BE = Null
        Exit Function
    ElseIf expo = 0 Then
        MpFloat32BE = mant * 2 ^ (-149)
    Else
        MpFloat32BE = (1 + mant / 8388608) * 2 ^ (expo - 127)
    End If
    If sign = 1 Then MpFloat32BE = -MpFloat32BE
End Function

Sub MpSkip(n)
    MpNeed n
    gMpPos = gMpPos + n
End Sub

Function MpString(n)
    Dim s
    MpNeed n
    On Error Resume Next
    s = Utf8Decode(gMp, gMpPos, n)
    If Err.Number <> 0 Then
        Err.Clear
        On Error GoTo 0
        Fail "RESPONSE_PARSE_FAILED"
    End If
    On Error GoTo 0
    gMpPos = gMpPos + n
    MpString = s
End Function

Function MpBin(n)
    Dim dict
    MpNeed n
    Set dict = CreateObject("Scripting.Dictionary")
    dict("bin") = True
    dict("offset") = gMpPos
    dict("length") = n
    gMpPos = gMpPos + n
    Set MpBin = dict
End Function

Function MpArray(n)
    Dim list, i, v
    Set list = CreateObject("Scripting.Dictionary")
    For i = 0 To n - 1
        v = Empty
        If IsObject(MpValueHolder(v)) Then Set list(i) = v Else list(i) = v
    Next
    Set MpArray = list
End Function

Function MpMap(n)
    Dim dict, i, key, v
    Set dict = CreateObject("Scripting.Dictionary")
    For i = 0 To n - 1
        key = Empty
        If IsObject(MpValueHolder(key)) Then Fail "RESPONSE_PARSE_FAILED"
        If VarType(key) <> vbString Then Fail "RESPONSE_PARSE_FAILED"
        v = Empty
        If IsObject(MpValueHolder(v)) Then Set dict(key) = v Else dict(key) = v
    Next
    Set MpMap = dict
End Function

Function MpValueHolder(ByRef holder)
    Dim b
    MpNeed 1
    b = gMp(gMpPos)
    gMpPos = gMpPos + 1
    If b <= 127 Then
        holder = CLng(b)
    ElseIf b >= 224 Then
        holder = CLng(b - 256)
    ElseIf b >= 160 And b <= 191 Then
        holder = MpString(b And 31)
    ElseIf b >= 144 And b <= 159 Then
        Set holder = MpArray(b And 15)
    ElseIf b >= 128 And b <= 143 Then
        Set holder = MpMap(b And 15)
    Else
        Select Case b
            Case 192
                holder = Null
            Case 194
                holder = False
            Case 195
                holder = True
            Case 196
                Set holder = MpBin(MpUInt(1))
            Case 197
                Set holder = MpBin(MpUInt(2))
            Case 198
                Set holder = MpBin(MpUInt(4))
            Case 199
                MpSkip MpUInt(1) + 1
                holder = Null
            Case 200
                MpSkip MpUInt(2) + 1
                holder = Null
            Case 201
                MpSkip MpUInt(4) + 1
                holder = Null
            Case 202
                holder = MpFloat32BE()
            Case 203
                holder = MpFloat64BE()
            Case 204
                holder = MpUInt(1)
            Case 205
                holder = MpUInt(2)
            Case 206
                holder = MpUInt(4)
            Case 207
                holder = MpUInt(8)
            Case 208
                holder = MpSInt(1)
            Case 209
                holder = MpSInt(2)
            Case 210
                holder = MpSInt(4)
            Case 211
                holder = MpSInt(8)
            Case 212
                MpSkip 2
                holder = Null
            Case 213
                MpSkip 3
                holder = Null
            Case 214
                MpSkip 5
                holder = Null
            Case 215
                MpSkip 9
                holder = Null
            Case 216
                MpSkip 17
                holder = Null
            Case 217
                holder = MpString(MpUInt(1))
            Case 218
                holder = MpString(MpUInt(2))
            Case 219
                holder = MpString(MpUInt(4))
            Case 220
                Set holder = MpArray(MpUInt(2))
            Case 221
                Set holder = MpArray(MpUInt(4))
            Case 222
                Set holder = MpMap(MpUInt(2))
            Case 223
                Set holder = MpMap(MpUInt(4))
            Case Else
                Fail "RESPONSE_PARSE_FAILED"
        End Select
    End If
    If IsObject(holder) Then Set MpValueHolder = holder Else MpValueHolder = holder
End Function

' 解码整段数据；尾随多余字节视为无效
Function MpDecodeAllHolder(arr, offset, length, ByRef holder)
    gMp = arr
    gMpPos = offset
    gMpEnd = offset + length
    If IsObject(MpValueHolder(holder)) Then Set MpDecodeAllHolder = holder Else MpDecodeAllHolder = holder
    If gMpPos <> gMpEnd Then Fail "RESPONSE_PARSE_FAILED"
End Function

Function IsBinValue(v)
    IsBinValue = False
    If Not IsObject(v) Then Exit Function
    If TypeName(v) <> "Dictionary" Then Exit Function
    If Not v.Exists("bin") Then Exit Function
    IsBinValue = True
End Function

' ==================================================================
' zlib 解压（纯 VBScript inflate，参照 zlib 附带的 puff.c）
' ==================================================================
Dim gIn, gInPos, gInEnd, gBitBuf, gBitCnt
Dim gOut, gOutLen, gOutCap
Dim gHCount(1, 15)
Dim gHSymbol(1, 287)
Dim gLenBase, gLenExtra, gDistBase, gDistExtra, gCodeOrder

gLenBase = Array(3, 4, 5, 6, 7, 8, 9, 10, 11, 13, 15, 17, 19, 23, 27, 31, _
    35, 43, 51, 59, 67, 83, 99, 115, 131, 163, 195, 227, 258)
gLenExtra = Array(0, 0, 0, 0, 0, 0, 0, 0, 1, 1, 1, 1, 2, 2, 2, 2, _
    3, 3, 3, 3, 4, 4, 4, 4, 5, 5, 5, 5, 0)
gDistBase = Array(1, 2, 3, 4, 5, 7, 9, 13, 17, 25, 33, 49, 65, 97, 129, 193, _
    257, 385, 513, 769, 1025, 1537, 2049, 3073, 4097, 6145, 8193, 12289, 16385, 24577)
gDistExtra = Array(0, 0, 0, 0, 1, 1, 2, 2, 3, 3, 4, 4, 5, 5, 6, 6, _
    7, 7, 8, 8, 9, 9, 10, 10, 11, 11, 12, 12, 13, 13)
gCodeOrder = Array(16, 17, 18, 0, 8, 7, 9, 6, 10, 5, 11, 4, 12, 3, 13, 2, 14, 1, 15)

Sub OutByte(v)
    If gOutLen > gOutCap Then
        If gOutLen >= MAX_DECODED Then Fail "ZLIB_INVALID_OR_TOO_LARGE"
        gOutCap = gOutCap * 2 + 1024
        ReDim Preserve gOut(gOutCap)
    End If
    gOut(gOutLen) = v
    gOutLen = gOutLen + 1
End Sub

Function Bits(need)
    Dim v
    If need = 0 Then
        Bits = 0
        Exit Function
    End If
    Do While gBitCnt < need
        If gInPos > gInEnd Then Fail "ZLIB_INVALID_OR_TOO_LARGE"
        gBitBuf = gBitBuf + gIn(gInPos) * gPow2(gBitCnt)
        gInPos = gInPos + 1
        gBitCnt = gBitCnt + 8
    Loop
    v = gBitBuf And (gPow2(need) - 1)
    gBitBuf = gBitBuf \ gPow2(need)
    gBitCnt = gBitCnt - need
    Bits = v
End Function

' 构造规范 Huffman 表；返回值同 puff：0 完整，>0 不完整，<0 过度订阅
Function Construct(which, lengths, start, n)
    Dim offs(16), sym, len, left
    For len = 0 To 15
        gHCount(which, len) = 0
    Next
    For sym = 0 To n - 1
        gHCount(which, lengths(start + sym)) = gHCount(which, lengths(start + sym)) + 1
    Next
    If gHCount(which, 0) = n Then
        Construct = 0
        Exit Function
    End If
    left = 1
    For len = 1 To 15
        left = left * 2 - gHCount(which, len)
        If left < 0 Then
            Construct = left
            Exit Function
        End If
    Next
    offs(1) = 0
    For len = 1 To 14
        offs(len + 1) = offs(len) + gHCount(which, len)
    Next
    For sym = 0 To n - 1
        If lengths(start + sym) <> 0 Then
            gHSymbol(which, offs(lengths(start + sym))) = sym
            offs(lengths(start + sym)) = offs(lengths(start + sym)) + 1
        End If
    Next
    Construct = left
End Function

Function DecodeSym(which)
    Dim code, first, index, len, count
    code = 0
    first = 0
    index = 0
    For len = 1 To 15
        If gBitCnt = 0 Then
            If gInPos > gInEnd Then Fail "ZLIB_INVALID_OR_TOO_LARGE"
            gBitBuf = gIn(gInPos)
            gInPos = gInPos + 1
            gBitCnt = 8
        End If
        code = code + (gBitBuf And 1)
        gBitBuf = gBitBuf \ 2
        gBitCnt = gBitCnt - 1
        count = gHCount(which, len)
        If code - count < first Then
            DecodeSym = gHSymbol(which, index + (code - first))
            Exit Function
        End If
        index = index + count
        first = (first + count) * 2
        code = code * 2
    Next
    Fail "ZLIB_INVALID_OR_TOO_LARGE"
End Function

Sub InflateCodes()
    Dim symbol, length, dist, k, src, copied
    Do
        symbol = DecodeSym(0)
        If symbol < 256 Then
            OutByte symbol
        ElseIf symbol = 256 Then
            Exit Do
        Else
            symbol = symbol - 257
            If symbol >= 29 Then Fail "ZLIB_INVALID_OR_TOO_LARGE"
            length = gLenBase(symbol) + Bits(gLenExtra(symbol))
            symbol = DecodeSym(1)
            If symbol >= 30 Then Fail "ZLIB_INVALID_OR_TOO_LARGE"
            dist = gDistBase(symbol) + Bits(gDistExtra(symbol))
            If dist > gOutLen Then Fail "ZLIB_INVALID_OR_TOO_LARGE"
            src = gOutLen - dist
            For k = 1 To length
                ' 先取值再写入：直接传 gOut(src) 会在 ReDim Preserve 时锁住数组
                copied = gOut(src)
                OutByte copied
                src = src + 1
            Next
        End If
    Loop
End Sub

Sub InflateStored()
    Dim length, nlength, k
    gBitBuf = 0
    gBitCnt = 0
    If gInPos + 3 > gInEnd Then Fail "ZLIB_INVALID_OR_TOO_LARGE"
    length = gIn(gInPos) + gIn(gInPos + 1) * 256
    nlength = gIn(gInPos + 2) + gIn(gInPos + 3) * 256
    gInPos = gInPos + 4
    If length <> ((Not nlength) And 65535) Then Fail "ZLIB_INVALID_OR_TOO_LARGE"
    If gInPos + length - 1 > gInEnd Then Fail "ZLIB_INVALID_OR_TOO_LARGE"
    For k = 1 To length
        OutByte gIn(gInPos)
        gInPos = gInPos + 1
    Next
End Sub

Sub InflateFixed()
    Dim lengths(287), sym
    For sym = 0 To 143
        lengths(sym) = 8
    Next
    For sym = 144 To 255
        lengths(sym) = 9
    Next
    For sym = 256 To 279
        lengths(sym) = 7
    Next
    For sym = 280 To 287
        lengths(sym) = 8
    Next
    Construct 0, lengths, 0, 288
    For sym = 0 To 29
        lengths(sym) = 5
    Next
    Construct 1, lengths, 0, 30
    InflateCodes
End Sub

Sub InflateDynamic()
    Dim nlen, ndist, ncode, index, symbol, len, rep, err
    Dim lengths(319)
    nlen = Bits(5) + 257
    ndist = Bits(5) + 1
    ncode = Bits(4) + 4
    If nlen > 286 Or ndist > 30 Then Fail "ZLIB_INVALID_OR_TOO_LARGE"
    For index = 0 To 18
        lengths(index) = 0
    Next
    For index = 0 To ncode - 1
        lengths(gCodeOrder(index)) = Bits(3)
    Next
    err = Construct(0, lengths, 0, 19)
    If err <> 0 Then Fail "ZLIB_INVALID_OR_TOO_LARGE"
    index = 0
    Do While index < nlen + ndist
        symbol = DecodeSym(0)
        If symbol < 16 Then
            lengths(index) = symbol
            index = index + 1
        Else
            len = 0
            If symbol = 16 Then
                If index = 0 Then Fail "ZLIB_INVALID_OR_TOO_LARGE"
                len = lengths(index - 1)
                rep = 3 + Bits(2)
            ElseIf symbol = 17 Then
                rep = 3 + Bits(3)
            Else
                rep = 11 + Bits(7)
            End If
            If index + rep > nlen + ndist Then Fail "ZLIB_INVALID_OR_TOO_LARGE"
            Do While rep > 0
                lengths(index) = len
                index = index + 1
                rep = rep - 1
            Loop
        End If
    Loop
    If lengths(256) = 0 Then Fail "ZLIB_INVALID_OR_TOO_LARGE"
    err = Construct(0, lengths, 0, nlen)
    If err < 0 Then Fail "ZLIB_INVALID_OR_TOO_LARGE"
    If err > 0 And nlen <> gHCount(0, 0) + gHCount(0, 1) Then Fail "ZLIB_INVALID_OR_TOO_LARGE"
    err = Construct(1, lengths, nlen, ndist)
    If err < 0 Then Fail "ZLIB_INVALID_OR_TOO_LARGE"
    If err > 0 And ndist <> gHCount(1, 0) + gHCount(1, 1) Then Fail "ZLIB_INVALID_OR_TOO_LARGE"
    InflateCodes
End Sub

' 解压 zlib 流（含头部与 Adler-32 校验），返回 Long 数组，有效长度写入 gOutLen
Function ZlibInflate(arr, offset, length)
    Dim cmf, flg, last, blockType, a, b, i, expected, actual
    If length < 6 Then Fail "ZLIB_INVALID_OR_TOO_LARGE"
    cmf = arr(offset)
    flg = arr(offset + 1)
    If (cmf And 15) <> 8 Or (cmf \ 16) > 7 Then Fail "ZLIB_INVALID_OR_TOO_LARGE"
    If (cmf * 256 + flg) Mod 31 <> 0 Then Fail "ZLIB_INVALID_OR_TOO_LARGE"
    If (flg And 32) <> 0 Then Fail "ZLIB_INVALID_OR_TOO_LARGE"
    gIn = arr
    gInPos = offset + 2
    gInEnd = offset + length - 5
    gBitBuf = 0
    gBitCnt = 0
    gOutLen = 0
    gOutCap = length * 4 + 4096
    ReDim gOut(gOutCap)
    Do
        last = Bits(1)
        blockType = Bits(2)
        Select Case blockType
            Case 0
                InflateStored
            Case 1
                InflateFixed
            Case 2
                InflateDynamic
            Case Else
                Fail "ZLIB_INVALID_OR_TOO_LARGE"
        End Select
    Loop Until last = 1
    ' 压缩数据之后必须紧跟 4 字节 Adler-32，且不得再有多余数据
    If gInPos <> gInEnd + 1 Then Fail "ZLIB_INVALID_OR_TOO_LARGE"
    a = 1
    b = 0
    For i = 0 To gOutLen - 1
        a = (a + gOut(i)) Mod 65521
        b = (b + a) Mod 65521
    Next
    actual = CDbl(b) * 65536 + a
    expected = CDbl(arr(gInPos)) * 16777216 + CDbl(arr(gInPos + 1)) * 65536 + _
        arr(gInPos + 2) * 256 + arr(gInPos + 3)
    If actual <> expected Then Fail "ZLIB_INVALID_OR_TOO_LARGE"
    ZlibInflate = gOut
End Function

' ==================================================================
' MIDAS DataPacket 解析（按协议验证包第三版参考实现移植）
' 只解码 wanted 中列出的字段值，其余字段仅按结构跳过
' ==================================================================
Dim gMd, gMdPos, gMdEnd, gMidasFieldCount

Const MASK_FIELD_TYPE = 63
Const MASK_VARYNG_FLD = 64
Const MASK_ARRAY_FLD = 128

Sub MdNeed(n)
    If n < 0 Then Fail "RESPONSE_PARSE_FAILED"
    If gMdPos + n > gMdEnd Then Fail "RESPONSE_PARSE_FAILED"
End Sub

Function MdU8()
    MdNeed 1
    MdU8 = gMd(gMdPos)
    gMdPos = gMdPos + 1
End Function

Function MdU16()
    MdNeed 2
    MdU16 = gMd(gMdPos) + gMd(gMdPos + 1) * 256
    gMdPos = gMdPos + 2
End Function

' 小端无符号整数（Double，避免 32 位溢出）
Function MdUInt(n)
    Dim i, d
    MdNeed n
    d = 0
    For i = n - 1 To 0 Step -1
        d = d * 256 + gMd(gMdPos + i)
    Next
    gMdPos = gMdPos + n
    MdUInt = d
End Function

Function MdSInt(n)
    Dim d, limit
    d = CDbl(MdUInt(n))
    limit = 2 ^ (8 * n)
    If d >= limit / 2 Then d = d - limit
    MdSInt = d
End Function

Function MdF64()
    Dim p
    MdNeed 8
    p = gMdPos
    gMdPos = gMdPos + 8
    MdF64 = Float64FromBytes(gMd(p + 7), gMd(p + 6), gMd(p + 5), gMd(p + 4), _
        gMd(p + 3), gMd(p + 2), gMd(p + 1), gMd(p))
End Function

' 跳过 n 字节并返回起始偏移
Function MdRead(n)
    MdNeed n
    MdRead = gMdPos
    gMdPos = gMdPos + n
End Function

Function MdAscii(n)
    Dim p, s, i
    p = MdRead(n)
    s = ""
    For i = p To p + n - 1
        If gMd(i) < 128 Then s = s & ChrW(gMd(i)) Else s = s & "?"
    Next
    MdAscii = s
End Function

Sub MdReadProp()
    Dim n, size, fieldType, count, actual
    n = MdU8()
    MdRead n
    size = MdU16()
    fieldType = MdU16()
    If (fieldType And MASK_ARRAY_FLD) <> 0 Then
        count = MdUInt(4)
        If count * size > gMdEnd - gMdPos Then Fail "RESPONSE_PARSE_FAILED"
        MdRead CLng(count * size)
    ElseIf size > 0 Then
        actual = size
        If (fieldType And MASK_VARYNG_FLD) <> 0 Then actual = MdUInt(size)
        If actual > gMdEnd - gMdPos Then Fail "RESPONSE_PARSE_FAILED"
        MdRead CLng(actual)
    End If
End Sub

' 返回 rows：Dictionary(index -> Dictionary(fieldName -> value))，只含 wanted 字段
Function ParseMidas(arr, offset, length, wanted)
    Dim signature, version, fieldCount, recordCount, metaSize
    Dim names(), sizes(), types(), i, k, propCount, packetPropCount
    Dim statusBytes, rows, rowIndex, row, statusStart, status
    Dim size, ftype, base, varying, n, p, value
    gMd = arr
    gMdPos = offset
    gMdEnd = offset + length
    ' 0xBDE01996（小端）= 3185580438
    signature = MdUInt(4)
    If signature <> 3185580438 Then Fail "RESPONSE_PARSE_FAILED"
    version = MdSInt(4)
    MdSInt 4
    fieldCount = MdU16()
    recordCount = MdUInt(4)
    MdSInt 4
    metaSize = MdU16()
    If version <> 1 Or fieldCount < 1 Or fieldCount > 1024 Or recordCount > 100000 Then
        Fail "RESPONSE_PARSE_FAILED"
    End If
    If metaSize > length Then Fail "RESPONSE_PARSE_FAILED"
    ReDim names(fieldCount - 1)
    ReDim sizes(fieldCount - 1)
    ReDim types(fieldCount - 1)
    For i = 0 To fieldCount - 1
        n = MdU8()
        names(i) = MdAscii(n)
        sizes(i) = MdU16()
        types(i) = MdU16()
        MdU16
        propCount = MdU16()
        For k = 1 To propCount
            MdReadProp
        Next
    Next
    packetPropCount = MdU16()
    For k = 1 To packetPropCount
        MdReadProp
    Next
    If gMdPos - offset <> metaSize Then Fail "RESPONSE_PARSE_FAILED"
    gMidasFieldCount = fieldCount
    statusBytes = fieldCount \ 4
    If fieldCount Mod 4 <> 0 Then statusBytes = statusBytes + 1
    Set rows = CreateObject("Scripting.Dictionary")
    For rowIndex = 0 To CLng(recordCount) - 1
        MdU8
        statusStart = MdRead(statusBytes)
        Set row = CreateObject("Scripting.Dictionary")
        For i = 0 To fieldCount - 1
            status = (gMd(statusStart + i \ 4) \ gPow2((i Mod 4) * 2)) And 3
            If status <> 0 Then
                If wanted.Exists(names(i)) Then row(names(i)) = Null
            Else
                size = sizes(i)
                ftype = types(i)
                base = ftype And MASK_FIELD_TYPE
                varying = ((ftype And MASK_VARYNG_FLD) <> 0)
                If (ftype And MASK_ARRAY_FLD) <> 0 Then Fail "RESPONSE_PARSE_FAILED"
                value = Empty
                Select Case base
                    Case 1
                        value = MdSInt(size)
                    Case 2
                        value = MdUInt(size)
                    Case 3
                        value = (MdSInt(size) <> 0)
                    Case 4
                        If size <> 8 Then Fail "RESPONSE_PARSE_FAILED"
                        value = MdF64()
                    Case 9, 10, 11
                        If varying Then
                            n = MdUInt(size)
                            If n > gMdEnd - gMdPos Then Fail "RESPONSE_PARSE_FAILED"
                            n = CLng(n)
                        Else
                            n = size
                        End If
                        p = MdRead(n)
                        If wanted.Exists(names(i)) Then
                            If base = 11 Then
                                Set value = CreateObject("Scripting.Dictionary")
                                value("bin") = True
                                value("offset") = p
                                value("length") = n
                            ElseIf base = 10 Then
                                value = DecodeUtf16(gMd, p, n)
                            Else
                                value = DecodeAnsi(gMd, p, n)
                            End If
                        End If
                    Case 6, 7
                        value = MdSInt(4)
                    Case 8
                        value = MdF64()
                    Case 5
                        MdRead size
                        value = Null
                    Case Else
                        Fail "RESPONSE_PARSE_FAILED"
                End Select
                If wanted.Exists(names(i)) Then
                    If IsObject(value) Then Set row(names(i)) = value Else row(names(i)) = value
                End If
            End If
        Next
        Set rows(rowIndex) = row
    Next
    If gMdPos <> gMdEnd Then Fail "RESPONSE_PARSE_FAILED"
    Set ParseMidas = rows
End Function

' ==================================================================
' 响应体解码：zlib -> MessagePack -> MIDAS
' ==================================================================
Function DecodeBody(bodyArr, bodyLen, encoding, wanted)
    Dim arr, length, outer, main, v
    If bodyLen > MAX_BODY Then Fail "RESPONSE_TOO_LARGE"
    If LCase(encoding) = "zlib" Then
        arr = ZlibInflate(bodyArr, 0, bodyLen)
        length = gOutLen
    ElseIf encoding = "" Or LCase(encoding) = "identity" Then
        arr = bodyArr
        length = bodyLen
    Else
        Fail "CONTENT_ENCODING_UNSUPPORTED"
    End If
    v = Empty
    If Not IsObject(MpDecodeAllHolder(arr, 0, length, v)) Then Fail "QUERY_ENVELOPE_INVALID"
    Set outer = v
    If TypeName(outer) <> "Dictionary" Or IsBinValue(outer) Then Fail "QUERY_ENVELOPE_INVALID"
    If Not outer.Exists("__result") Then Fail "QUERY_ENVELOPE_INVALID"
    If IsObject(outer("__result")) Then Fail "QUERY_ENVELOPE_INVALID"
    If Not IsIntegerValue(outer("__result")) Then Fail "QUERY_ENVELOPE_INVALID"
    If outer("__result") <> 0 Then Fail "QUERY_SERVER_REJECTED"
    If Not outer.Exists("main") Then Fail "MIDAS_PACKET_MISSING"
    If Not IsBinValue(outer("main")) Then Fail "MIDAS_PACKET_MISSING"
    Set main = outer("main")
    Set DecodeBody = ParseMidas(arr, main("offset"), main("length"), wanted)
End Function

' ==================================================================
' 日期解析：只接受明确的日期字符串
' 支持 yyyy-mm-dd 与 yyyymmdd，可带 T 或空格分隔的时间部分
' ==================================================================
Function ParseExpiryDate(text)
    Dim re, matches, m, y, mo, d, dt
    Set re = New RegExp
    re.Pattern = "^(\d{4})-(\d{2})-(\d{2})([T ]\d{2}:\d{2}(:\d{2}(\.\d{1,6})?)?)?$"
    Set matches = re.Execute(text)
    If matches.Count = 0 Then
        re.Pattern = "^(\d{4})(\d{2})(\d{2})([T ]\d{2}:\d{2}(:\d{2}(\.\d{1,6})?)?)?$"
        Set matches = re.Execute(text)
    End If
    If matches.Count = 0 Then Fail "EXPIRY_DATE_INVALID"
    Set m = matches(0)
    y = CLng(m.SubMatches(0))
    mo = CLng(m.SubMatches(1))
    d = CLng(m.SubMatches(2))
    If y < 1900 Or mo < 1 Or mo > 12 Or d < 1 Or d > 31 Then Fail "EXPIRY_DATE_INVALID"
    dt = DateSerial(y, mo, d)
    If Year(dt) <> y Or Month(dt) <> mo Or Day(dt) <> d Then Fail "EXPIRY_DATE_INVALID"
    ParseExpiryDate = IsoDate(dt)
End Function

Function IsoDate(dt)
    IsoDate = CStr(Year(dt)) & "-" & Right("0" & Month(dt), 2) & "-" & Right("0" & Day(dt), 2)
End Function

' ==================================================================
' 设备结果判定（与原 Python 版 device_result 规则一致）
' ==================================================================
Function NewResult(device, status, dateText, message)
    Dim r
    Set r = CreateObject("Scripting.Dictionary")
    r("device") = device
    r("status") = status
    r("date") = dateText
    r("message") = message
    ' 查询成功时的附加信息，其余情况保持空串
    r("management_number") = ""
    r("matched_factory_number") = ""
    r("device_name") = ""
    r("calibration_date") = ""
    r("sid") = ""
    Set NewResult = r
End Function

' 设备结果判定：返回的出厂编号必须包含请求编号（不区分大小写）
'   0 条 -> DEVICE_NOT_FOUND；1 条 -> 取该记录；多条 -> DEVICE_MULTIPLE_MATCHES，不自动选择
'   任一返回记录的 ccbh 不包含请求编号 -> DEVICE_NUMBER_MISMATCH
Function DeviceResult(device, rows)
    Dim i, row, key, value, result
    If rows.Count = 0 Then
        Set DeviceResult = NewResult(device, "DEVICE_NOT_FOUND", "", "")
        Exit Function
    End If
    For i = 0 To rows.Count - 1
        Set row = rows(i)
        key = RowKeyOf(row, "ccbh")
        If key = "" Then Fail "DEVICE_NUMBER_MISMATCH"
        If IsObject(row(key)) Then Fail "DEVICE_NUMBER_MISMATCH"
        If IsNull(row(key)) Then Fail "DEVICE_NUMBER_MISMATCH"
        If VarType(row(key)) <> vbString Then Fail "DEVICE_NUMBER_MISMATCH"
        If InStr(1, row(key), device, vbTextCompare) = 0 Then Fail "DEVICE_NUMBER_MISMATCH"
    Next
    If rows.Count <> 1 Then
        Set DeviceResult = NewResult(device, "DEVICE_MULTIPLE_MATCHES", "", "")
        Exit Function
    End If
    Set row = rows(0)
    key = RowKeyOf(row, "yxrq")
    If key = "" Then
        Set DeviceResult = NewResult(device, "NO_VALID_DATE", "", "")
        Exit Function
    End If
    If IsObject(row(key)) Then Fail "EXPIRY_DATE_TYPE_UNSUPPORTED"
    If IsNull(row(key)) Then
        Set DeviceResult = NewResult(device, "NO_VALID_DATE", "", "")
        Exit Function
    End If
    value = row(key)
    If VarType(value) <> vbString Then Fail "EXPIRY_DATE_TYPE_UNSUPPORTED"
    If value = "" Then
        Set DeviceResult = NewResult(device, "NO_VALID_DATE", "", "")
        Exit Function
    End If
    Set result = NewResult(device, "QUERY_SUCCESS", ParseExpiryDate(Trim(value)), "")
    ' 附加信息只供展示与核对，不参与有效期判定
    result("management_number") = RowText(row, "yqbh")
    result("matched_factory_number") = RowText(row, "ccbh")
    result("device_name") = RowText(row, "yqmc")
    result("calibration_date") = OptionalIsoDate(RowText(row, "jdrq"))
    result("sid") = RowScalarText(row, "sid")
    Set DeviceResult = result
End Function

' 附加信息用的日期：能解析就转成 yyyy-mm-dd，解析不了返回空串，不影响主结果
Function OptionalIsoDate(text)
    On Error Resume Next
    OptionalIsoDate = ""
    If Len(text) = 0 Then Exit Function
    OptionalIsoDate = ParseExpiryDate(text)
    If Err.Number <> 0 Then
        Err.Clear
        OptionalIsoDate = ""
    End If
End Function

' 行内取标量字段文本：字符串去首尾空格，数值转文本，其余返回空串
Function RowScalarText(row, name)
    Dim key
    RowScalarText = ""
    key = RowKeyOf(row, name)
    If key = "" Then Exit Function
    If IsObject(row(key)) Then Exit Function
    If IsNull(row(key)) Then Exit Function
    If VarType(row(key)) = vbString Then
        RowScalarText = Trim(row(key))
    ElseIf IsNumeric(row(key)) Then
        RowScalarText = CStr(row(key))
    End If
End Function

' 空串不编码，避免结果 XML 出现无意义的 Base64
Function Utf16Base64OrEmpty(text)
    If Len(text) = 0 Then
        Utf16Base64OrEmpty = ""
    Else
        Utf16Base64OrEmpty = StringToUtf16Base64(text)
    End If
End Function

' ==================================================================
' HTTP 客户端（WinHTTP）：每次请求新建对象，不依赖自动 Cookie
' ==================================================================
Sub InitClient(host, port, budgetMs)
    Dim i, ch
    If Len(host) = 0 Or Len(host) > 253 Then Fail "CONFIG_INVALID"
    For i = 1 To Len(host)
        ch = Mid(host, i, 1)
        If InStr("/\@:?# " & vbCr & vbLf & vbTab, ch) > 0 Then Fail "CONFIG_INVALID"
        If AscW(ch) < 33 Or AscW(ch) > 126 Then Fail "CONFIG_INVALID"
    Next
    If Not IsNumeric(port) Then Fail "CONFIG_INVALID"
    If CDbl(port) < 1 Or CDbl(port) > 65535 Or CDbl(port) <> Int(CDbl(port)) Then Fail "CONFIG_INVALID"
    gHost = host
    gPort = CLng(port)
    gLocalIp = ""
    ResetSession
    ' 认证次数只在新建客户端时归零；ResetSession 用于重认证，不得重置该计数
    gAuthAttempts = 0
    StartBudget budgetMs
End Sub

Sub HttpRequest(method, path, bodyHex, headers)
    Dim http, connectMs, receiveMs, key, body
    If path <> "/" And path <> "/api/dssAuthentication/shake" And path <> "/api/db_query" Then
        Fail "ENDPOINT_NOT_ALLOWED"
    End If
    connectMs = RemainingMs(CONNECT_TIMEOUT_MS)
    receiveMs = RemainingMs(RESPONSE_TIMEOUT_MS)
    Set http = CreateObject("WinHttp.WinHttpRequest.5.1")
    http.SetTimeouts connectMs, connectMs, receiveMs, receiveMs
    http.Option(6) = False
    http.Open method, "http://" & gHost & ":" & CStr(gPort) & path, False
    For Each key In headers.Keys
        http.SetRequestHeader key, headers(key)
    Next
    If Len(bodyHex) > 0 Then
        http.Send HexToBytes(bodyHex)
    Else
        http.Send
    End If
    gHttpStatus = CLng(http.Status)
    gHttpHeaders = http.GetAllResponseHeaders()
    body = http.ResponseBody
    If IsEmpty(body) Or IsNull(body) Then
        gHttpBodyLen = 0
        gHttpBody = Array()
    Else
        gHttpBodyLen = LenB(body)
        If gHttpBodyLen > MAX_BODY Then Fail "RESPONSE_TOO_LARGE"
        gHttpBody = BytesToArray(body)
    End If
    RemainingMs 1
End Sub

' 取响应头（首个匹配，不存在返回空串）
Function HeaderValue(name)
    Dim lines, line, p
    HeaderValue = ""
    lines = Split(gHttpHeaders, vbLf)
    For Each line In lines
        line = Replace(line, vbCr, "")
        p = InStr(line, ":")
        If p > 0 Then
            If LCase(Trim(Left(line, p - 1))) = LCase(name) Then
                HeaderValue = Trim(Mid(line, p + 1))
                Exit Function
            End If
        End If
    Next
End Function

' 从全部 Set-Cookie 中取 diocp_sid=<value>；请求 Cookie 只带名称和值
Function SessionCookie()
    Dim lines, line, p, pair, eq
    SessionCookie = ""
    lines = Split(gHttpHeaders, vbLf)
    For Each line In lines
        line = Replace(line, vbCr, "")
        p = InStr(line, ":")
        If p > 0 Then
            If LCase(Trim(Left(line, p - 1))) = "set-cookie" Then
                pair = Trim(Split(Mid(line, p + 1), ";")(0))
                eq = InStr(pair, "=")
                If eq > 1 Then
                    If Trim(Left(pair, eq - 1)) = "diocp_sid" And Len(Mid(pair, eq + 1)) > 0 Then
                        SessionCookie = "diocp_sid=" & Mid(pair, eq + 1)
                        Exit Function
                    End If
                End If
            End If
        End If
    Next
End Function

' ==================================================================
' 认证：第一层 Bootstrap 握手 + 第二层业务用户本地校验
' 业务密码只参与本地 rsb.pwd 比较，不出现在任何请求里
' ==================================================================
Sub ResetSession()
    gCookie = ""
    gApicode = ""
    gBusinessUser = ""
    gAuthenticated = False
End Sub

' authentication = Base64(UTF-8(bootstrapUser:bootstrapPassword))
' 该字段只承载 Bootstrap 凭据，业务账号密码禁止出现在这里
Function MakeAuthentication(username, password)
    MakeAuthentication = BytesToBase64(HexToBytes(Utf8Hex(username & ":" & password)))
End Function

' 第一层：Bootstrap 握手，取得协议会话 diocp_sid + apicode
Sub BootstrapSession(bootstrapUser, bootstrapPassword)
    Dim headers, result, token, bodyText, parsed, resultKey
    gCookie = ""
    gApicode = ""
    Set headers = CreateObject("Scripting.Dictionary")
    headers("Content-Type") = "application/json"
    headers("Accept") = "application/json"
    HttpRequest "POST", "/api/dssAuthentication/shake", _
        Utf8Hex("{""authentication"":""" & _
            MakeAuthentication(bootstrapUser, bootstrapPassword) & """}"), headers
    If gHttpStatus <> 200 Then Fail "AUTH_HTTP_REJECTED"
    On Error Resume Next
    bodyText = Utf8Decode(gHttpBody, 0, gHttpBodyLen)
    If Err.Number <> 0 Then
        Err.Clear
        On Error GoTo 0
        Fail "AUTH_RESPONSE_INVALID"
    End If
    On Error GoTo 0
    If Left(bodyText, 1) = ChrW(65279) Then bodyText = Mid(bodyText, 2)
    parsed = Empty
    If Not IsObject(JsonParseHolder(bodyText, parsed)) Then Fail "AUTH_RESPONSE_INVALID"
    Set result = parsed
    ' 抓包样本与实现文档分别记为 _result 和 __result，两种写法都接受，但必须存在其一
    resultKey = ""
    If result.Exists("__result") Then
        resultKey = "__result"
    ElseIf result.Exists("_result") Then
        resultKey = "_result"
    End If
    If resultKey = "" Then Fail "AUTH_RESPONSE_INVALID"
    If IsObject(result(resultKey)) Then Fail "AUTH_RESPONSE_INVALID"
    If Not IsIntegerValue(result(resultKey)) Then Fail "AUTH_RESPONSE_INVALID"
    If result(resultKey) <> 0 Then Fail "AUTH_REJECTED"
    gCookie = SessionCookie()
    If gCookie = "" Then Fail "AUTH_SESSION_MISSING"
    If Not result.Exists("apicode") Then Fail "AUTH_TOKEN_INVALID"
    If IsObject(result("apicode")) Then Fail "AUTH_TOKEN_INVALID"
    token = result("apicode")
    If VarType(token) <> vbString Then Fail "AUTH_TOKEN_INVALID"
    If Len(token) = 0 Or InStr(token, vbCr) > 0 Or InStr(token, vbLf) > 0 Then Fail "AUTH_TOKEN_INVALID"
    gApicode = token
End Sub

' 业务密码本地编码：只支持已实样验证的 8 字节 ASCII 密码，其余长度和字符显式拒绝
Function EncodeBusinessPassword(password)
    Dim i, cp, s
    If Len(password) <> UBound(PASSWORD_XOR_MASK) + 1 Then Fail "AUTH_ALGORITHM_UNCONFIRMED"
    s = ""
    For i = 1 To Len(password)
        cp = AscW(Mid(password, i, 1))
        If cp < 0 Then cp = cp + 65536
        If cp > 127 Then Fail "AUTH_ALGORITHM_UNCONFIRMED"
        s = s & ChrW(cp Xor PASSWORD_XOR_MASK(i - 1))
    Next
    EncodeBusinessPassword = s
End Function

' 定长比较：不按首个不同字符提前返回，长度不同也走完整轮循环
Function BusinessPasswordMatches(plain, stored)
    Dim encoded, i, diff, other
    encoded = EncodeBusinessPassword(plain)
    diff = 0
    If Len(encoded) <> Len(stored) Then diff = 1
    For i = 1 To Len(encoded)
        If i <= Len(stored) Then other = AscW(Mid(stored, i, 1)) Else other = -1
        diff = diff Or (AscW(Mid(encoded, i, 1)) Xor other)
    Next
    BusinessPasswordMatches = (diff = 0)
End Function

' 按不区分大小写取实际字段名；服务端字段大小写未固定，取不到返回空串
Function RowKeyOf(row, name)
    Dim key
    RowKeyOf = ""
    For Each key In row.Keys
        If LCase(key) = LCase(name) Then
            RowKeyOf = key
            Exit Function
        End If
    Next
End Function

' 行内取字符串字段；缺字段、空值或非字符串一律返回空串
Function RowText(row, name)
    Dim key
    RowText = ""
    key = RowKeyOf(row, name)
    If key = "" Then Exit Function
    If IsObject(row(key)) Then Exit Function
    If IsNull(row(key)) Then Exit Function
    If VarType(row(key)) <> vbString Then Exit Function
    RowText = Trim(row(key))
End Function

' 第二层：查询 rsb 业务用户记录，并在本地比对业务密码。
' 返回 False 表示协议会话被明确拒绝（401/403），由调用方按上限决定是否重认证；
' 其他失败一律直接以固定错误代码结束。
Function AuthenticateBusinessUser(loginName, password)
    Dim headers, wanted, rows, row, key, stored, code
    AuthenticateBusinessUser = False
    If Len(loginName) = 0 Or Len(loginName) > 256 Then Fail "BUSINESS_USER_RECORD_INVALID"
    Set wanted = CreateObject("Scripting.Dictionary")
    wanted.CompareMode = vbTextCompare
    wanted("ry_xh") = True
    wanted("ry_code") = True
    wanted("name") = True
    wanted("ksdm") = True
    wanted("pwd") = True
    wanted("ycwcs") = True
    wanted("canload") = True
    wanted("sid") = True
    Set headers = CreateObject("Scripting.Dictionary")
    headers("Cookie") = gCookie
    headers("apicode") = gApicode
    headers("Content-Type") = "application/msgpack"
    headers("Accept") = "application/msgpack"
    headers("Accept-Encoding") = "zlib"
    HttpRequest "POST", "/api/db_query", UserQueryEnvelopeHex(loginName), headers
    If gHttpStatus = 401 Or gHttpStatus = 403 Then Exit Function
    If gHttpStatus <> 200 Then Fail "BUSINESS_USER_QUERY_REJECTED"
    Set rows = DecodeBody(gHttpBody, gHttpBodyLen, HeaderValue("Content-Encoding"), wanted)
    If rows.Count = 0 Then Fail "BUSINESS_USER_NOT_FOUND"
    If rows.Count > 1 Then Fail "BUSINESS_USER_AMBIGUOUS"
    Set row = rows(0)
    key = RowKeyOf(row, "pwd")
    If key = "" Then Fail "BUSINESS_USER_RECORD_INVALID"
    If IsObject(row(key)) Then Fail "BUSINESS_USER_RECORD_INVALID"
    If IsNull(row(key)) Then Fail "BUSINESS_AUTH_REJECTED"
    If VarType(row(key)) <> vbString Then Fail "BUSINESS_USER_RECORD_INVALID"
    stored = row(key)
    If Not BusinessPasswordMatches(password, stored) Then Fail "BUSINESS_AUTH_REJECTED"
    stored = ""
    ' 设备查询的审计字段必须来自业务用户记录本身。
    ' 字段缺失、为空或不是字符串都说明记录不可用，按记录无效处理，
    ' 不用登录标识顶替，避免把不同的身份写进服务端审计字段。
    code = RowText(row, "ry_code")
    If code = "" Then Fail "BUSINESS_USER_RECORD_INVALID"
    gBusinessUser = code
    AuthenticateBusinessUser = True
End Function

' EnsureAuthenticatedSession：会话可用就复用，否则重新完成两层认证。
' 业务用户查询被会话层拒绝时清空会话重来，累计认证次数受 MAX_AUTH_ATTEMPTS 限制。
Sub EnsureAuthenticatedSession(bootstrapUser, bootstrapPassword, loginName, password)
    If gAuthenticated And Len(gCookie) > 0 And Len(gApicode) > 0 Then Exit Sub
    Do
        If gAuthAttempts >= MAX_AUTH_ATTEMPTS Then Fail "AUTH_SESSION_EXPIRED"
        ResetSession
        gAuthAttempts = gAuthAttempts + 1
        BootstrapSession bootstrapUser, bootstrapPassword
        If AuthenticateBusinessUser(loginName, password) Then
            gAuthenticated = True
            ' 认证成功即归零：上限约束的是"连续失败的重认证次数"，
            ' 不是一次运行里的认证总次数——批量查询中途会话过期仍须能重新建立。
            gAuthAttempts = 0
            Exit Sub
        End If
    Loop
End Sub

' 本机 IPv4（仅用于审计字段 __usertag），取不到时返回 0.0.0.0
Function LocalIpAddress()
    Dim wmi, items, item
    LocalIpAddress = "0.0.0.0"
    On Error Resume Next
    Set wmi = GetObject("winmgmts:\\.\root\cimv2")
    Set items = wmi.ExecQuery("SELECT * FROM Win32_NetworkAdapterConfiguration WHERE IPEnabled = TRUE")
    For Each item In items
        If Not IsNull(item.IPAddress) Then
            If UBound(item.IPAddress) >= 0 Then
                If InStr(item.IPAddress(0), ".") > 0 Then
                    LocalIpAddress = item.IPAddress(0)
                    Exit For
                End If
            End If
        End If
    Next
    Err.Clear
    On Error GoTo 0
End Function

Function ComputerName()
    ComputerName = CreateObject("WScript.Shell").ExpandEnvironmentStrings("%COMPUTERNAME%")
    If ComputerName = "%COMPUTERNAME%" Then ComputerName = ""
End Function

Function QueryDevice(device, bootstrapUser, bootstrapPassword, username, password)
    Dim attempt, headers, wanted, rows, i, tag
    ' 出厂编号始终按字符串处理：只去首尾空格，绝不 CLng/CInt/Val，前导零是编号的一部分
    device = Trim(CStr(device))
    If Len(device) = 0 Or Len(device) > 256 Then Fail "DEVICE_NUMBER_INVALID"
    For i = 1 To Len(device)
        If AscW(Mid(device, i, 1)) < 32 And AscW(Mid(device, i, 1)) >= 0 Then Fail "DEVICE_NUMBER_INVALID"
    Next
    Set wanted = CreateObject("Scripting.Dictionary")
    wanted.CompareMode = vbTextCompare
    wanted("ccbh") = True
    wanted("yqbh") = True
    wanted("yqmc") = True
    wanted("jdrq") = True
    wanted("yxrq") = True
    wanted("sid") = True
    For attempt = 0 To 1
        EnsureAuthenticatedSession bootstrapUser, bootstrapPassword, username, password
        If gLocalIp = "" Then gLocalIp = LocalIpAddress()
        tag = gLocalIp & ";" & ComputerName()
        Set headers = CreateObject("Scripting.Dictionary")
        headers("Cookie") = gCookie
        headers("apicode") = gApicode
        headers("Content-Type") = "application/msgpack"
        headers("Accept") = "application/msgpack"
        headers("Accept-Encoding") = "zlib"
        HttpRequest "POST", "/api/db_query", _
            DeviceQueryEnvelopeHex(device, gBusinessUser, tag), headers
        If (gHttpStatus = 401 Or gHttpStatus = 403) And attempt = 0 Then
            ' 认证明确被拒绝：清空协议会话，重新完成两层认证后只重试一次
            ResetSession
        Else
            If gHttpStatus <> 200 Then Fail "QUERY_HTTP_REJECTED"
            Set rows = DecodeBody(gHttpBody, gHttpBodyLen, HeaderValue("Content-Encoding"), wanted)
            Set QueryDevice = DeviceResult(device, rows)
            Exit Function
        End If
    Next
    Fail "AUTH_SESSION_EXPIRED"
End Function

' 连接检查：根路径任意 HTTP 状态均可，只要求 Server 头为 DIOCP
Function ProbeService()
    Dim headers
    Set headers = CreateObject("Scripting.Dictionary")
    HttpRequest "GET", "/", "", headers
    If Left(HeaderValue("Server"), 5) <> "DIOCP" Then Fail "UNEXPECTED_SERVICE"
    Set ProbeService = NewResult("", "REACHABLE", "", "HTTP_" & CStr(gHttpStatus))
End Function

' ==================================================================
' 执行入口：所有异常映射为固定错误代码
' ==================================================================
Function RunOperation(request)
    Dim encodedPassword
    InitClient request("host"), request("port"), request("budget_ms")
    If request("operation") = "probe" Then
        Set RunOperation = ProbeService()
        Exit Function
    End If
    If Len(request("bootstrap_user")) = 0 Or Len(request("bootstrap_password")) = 0 Then
        Fail "BOOTSTRAP_CREDENTIAL_UNAVAILABLE"
    End If
    If Len(request("user")) = 0 Or Len(request("password")) = 0 Then Fail "CREDENTIAL_UNAVAILABLE"
    ' 本地算法未确认的密码在握手和业务用户查询之前拒绝。
    encodedPassword = EncodeBusinessPassword(request("password"))
    encodedPassword = ""
    Set RunOperation = QueryDevice(request("device"), _
        request("bootstrap_user"), request("bootstrap_password"), _
        request("user"), request("password"))
End Function

Function Execute(request)
    Dim result, errNumber, errText
    Set result = Nothing
    On Error Resume Next
    Set result = RunOperation(request)
    errNumber = Err.Number
    errText = Err.Description
    On Error GoTo 0
    If errNumber = 0 And Not result Is Nothing Then
        Set Execute = result
        Exit Function
    End If
    Set Execute = NewResult(request("device"), "QUERY_FAILED", "", _
        ErrorCodeFor(errNumber, errText))
End Function

' 异常到固定错误代码的映射：单台查询与批量查询共用同一张表
Function ErrorCodeFor(errNumber, errText)
    If errNumber = BRIDGE_ERROR Then
        ErrorCodeFor = errText
    ElseIf errNumber = -2147012894 Then
        ' ERROR_WINHTTP_TIMEOUT (12002)
        ErrorCodeFor = "NETWORK_TIMEOUT"
    ElseIf errNumber >= -2147012896 And errNumber <= -2147012609 Then
        ' 其他 WinHTTP 错误（12xxx）
        ErrorCodeFor = "NETWORK_ERROR"
    Else
        ErrorCodeFor = "RESPONSE_PARSE_FAILED"
        WScript.StdErr.WriteLine "bridge internal error " & CStr(errNumber) & ": " & errText
    End If
End Function

' 批量准备：客户端初始化、凭据校验和两层认证对整批只做一次。
' 这一步失败对整批成立（凭据不可用、握手被拒等），由调用方逐台登记同一个代码。
Sub PrepareBatchSession(request)
    Dim encodedPassword
    InitClient request("host"), request("port"), request("budget_ms")
    If Len(request("bootstrap_user")) = 0 Or Len(request("bootstrap_password")) = 0 Then
        Fail "BOOTSTRAP_CREDENTIAL_UNAVAILABLE"
    End If
    If Len(request("user")) = 0 Or Len(request("password")) = 0 Then Fail "CREDENTIAL_UNAVAILABLE"
    ' 本地算法未确认的密码在握手和业务用户查询之前拒绝
    encodedPassword = EncodeBusinessPassword(request("password"))
    encodedPassword = ""
    EnsureAuthenticatedSession request("bootstrap_user"), request("bootstrap_password"), _
        request("user"), request("password")
End Sub

' 批量执行：握手与两层认证只做一次，其后各台设备共用同一会话依次查询。
' 单台设备自身的失败只归它自己，后面的设备继续查；预算耗尽的设备登记 ROUND_TIMEOUT。
Function ExecuteBatch(request)
    Dim devices, results(), i, errNumber, errText, code, result
    devices = request("devices")
    ReDim results(UBound(devices))

    Set result = Nothing
    On Error Resume Next
    PrepareBatchSession request
    errNumber = Err.Number
    errText = Err.Description
    On Error GoTo 0
    If errNumber <> 0 Then
        code = ErrorCodeFor(errNumber, errText)
        For i = 0 To UBound(devices)
            Set results(i) = NewResult(devices(i), "QUERY_FAILED", "", code)
        Next
        ExecuteBatch = results
        Exit Function
    End If

    For i = 0 To UBound(devices)
        If RemainingBudgetMs() <= 0 Then
            Set results(i) = NewResult(devices(i), "QUERY_FAILED", "", "ROUND_TIMEOUT")
        Else
            Set result = Nothing
            On Error Resume Next
            Set result = QueryDevice(devices(i), request("bootstrap_user"), _
                request("bootstrap_password"), request("user"), request("password"))
            errNumber = Err.Number
            errText = Err.Description
            On Error GoTo 0
            If errNumber = 0 And Not result Is Nothing Then
                Set results(i) = result
            Else
                Set results(i) = NewResult(devices(i), "QUERY_FAILED", "", _
                    ErrorCodeFor(errNumber, errText))
            End If
        End If
    Next
    ExecuteBatch = results
End Function

' ==================================================================
' 输入输出
' ==================================================================
Function XmlEscape(text)
    Dim i, ch, cp, s
    s = ""
    For i = 1 To Len(text)
        ch = Mid(text, i, 1)
        cp = AscW(ch)
        If cp < 0 Then cp = cp + 65536
        If ch = "&" Then
            s = s & "&amp;"
        ElseIf ch = "<" Then
            s = s & "&lt;"
        ElseIf ch = ">" Then
            s = s & "&gt;"
        ElseIf cp < 32 Or cp > 126 Then
            s = s & "&#" & CStr(cp) & ";"
        Else
            s = s & ch
        End If
    Next
    XmlEscape = s
End Function

' 结果 XML：device 以 UTF-16LE Base64 传回，其余均为 ASCII 代码
Function ResultXml(result)
    ResultXml = "<result>" & _
        "<device>" & XmlEscape(StringToUtf16Base64(result("device"))) & "</device>" & _
        "<status>" & XmlEscape(result("status")) & "</status>" & _
        "<date>" & XmlEscape(result("date")) & "</date>" & _
        "<message>" & XmlEscape(result("message")) & "</message>" & _
        "<management_number>" & XmlEscape(result("management_number")) & "</management_number>" & _
        "<matched_factory_number>" & _
        XmlEscape(Utf16Base64OrEmpty(result("matched_factory_number"))) & _
        "</matched_factory_number>" & _
        "<device_name>" & XmlEscape(Utf16Base64OrEmpty(result("device_name"))) & "</device_name>" & _
        "<calibration_date>" & XmlEscape(result("calibration_date")) & "</calibration_date>" & _
        "<sid>" & XmlEscape(result("sid")) & "</sid>" & _
        "</result>"
End Function

' 批量结果 XML：根节点 results，内含与请求同序的 result 列表
Function ResultsXml(results)
    Dim i, s
    s = "<results>"
    For i = 0 To UBound(results)
        s = s & ResultXml(results(i))
    Next
    ResultsXml = s & "</results>"
End Function

Function ElementText(doc, name)
    Dim node
    Set node = doc.documentElement.selectSingleNode(name)
    If node Is Nothing Then ElementText = "" Else ElementText = node.text
End Function

Function NewRequest()
    Dim r
    Set r = CreateObject("Scripting.Dictionary")
    r("device") = ""
    r("bootstrap_user") = ""
    r("bootstrap_password") = ""
    r("user") = ""
    r("password") = ""
    r("host") = ""
    r("port") = ""
    r("budget_ms") = ROUND_BUDGET_CAP_MS
    r("operation") = "query"
    r("devices") = Array()
    r("batch") = False
    Set NewRequest = r
End Function

' 标准输入 XML（device、两套账号和密码均为 UTF-16LE Base64）：
' <request><device>..</device>
'   <bootstrap_user>..</bootstrap_user><bootstrap_password>..</bootstrap_password>
'   <user>..</user><password>..</password>
'   <host>..</host><port>..</port><budget_ms>..</budget_ms><operation>query|probe</operation></request>
' bootstrap_* 是握手用的接入凭据，user/password 是业务账号；业务密码只在本进程内比对。
Function ReadStdinRequest()
    Dim text, doc, request, budget, deviceNodes, deviceList(), i
    Set request = NewRequest()
    text = ""
    ' 标准输入为空时 ReadAll 会报“超出文件尾”，按无效请求处理
    On Error Resume Next
    If Not WScript.StdIn.AtEndOfStream Then text = WScript.StdIn.ReadAll
    Err.Clear
    On Error GoTo 0
    If Len(text) = 0 Or Len(text) > MAX_REQUEST_CHARS Then
        request("operation") = "invalid"
        Set ReadStdinRequest = request
        Exit Function
    End If
    Set doc = CreateObject("MSXML2.DOMDocument.6.0")
    doc.async = False
    doc.validateOnParse = False
    doc.resolveExternals = False
    doc.setProperty "ProhibitDTD", True
    If Not doc.loadXML(text) Then
        request("operation") = "invalid"
        Set ReadStdinRequest = request
        Exit Function
    End If
    If doc.documentElement Is Nothing Then
        request("operation") = "invalid"
        Set ReadStdinRequest = request
        Exit Function
    End If
    If doc.documentElement.nodeName <> "request" Then
        request("operation") = "invalid"
        Set ReadStdinRequest = request
        Exit Function
    End If
    On Error Resume Next
    request("device") = Utf16Base64ToString(ElementText(doc, "device"))
    request("bootstrap_user") = Utf16Base64ToString(ElementText(doc, "bootstrap_user"))
    request("bootstrap_password") = Utf16Base64ToString(ElementText(doc, "bootstrap_password"))
    request("user") = Utf16Base64ToString(ElementText(doc, "user"))
    request("password") = Utf16Base64ToString(ElementText(doc, "password"))
    If Err.Number <> 0 Then
        Err.Clear
        On Error GoTo 0
        request("operation") = "invalid"
        Set ReadStdinRequest = request
        Exit Function
    End If
    On Error GoTo 0

    ' devices/device 列表存在即按批量处理；device 单节点仍保留（与旧请求同形，
    ' 批量请求里它等于列表首项），两者都在时以列表为准。
    Set deviceNodes = doc.documentElement.selectNodes("devices/device")
    If deviceNodes.length > 0 Then
        If deviceNodes.length > MAX_BATCH_DEVICES Then
            request("operation") = "invalid"
            Set ReadStdinRequest = request
            Exit Function
        End If
        ReDim deviceList(deviceNodes.length - 1)
        On Error Resume Next
        For i = 0 To deviceNodes.length - 1
            deviceList(i) = Utf16Base64ToString(deviceNodes.item(i).text)
        Next
        If Err.Number <> 0 Then
            Err.Clear
            On Error GoTo 0
            request("operation") = "invalid"
            Set ReadStdinRequest = request
            Exit Function
        End If
        On Error GoTo 0
        request("devices") = deviceList
        request("batch") = True
    End If

    request("host") = Trim(ElementText(doc, "host"))
    request("port") = Trim(ElementText(doc, "port"))
    budget = Trim(ElementText(doc, "budget_ms"))
    If IsNumeric(budget) Then
        request("budget_ms") = CLng(CDbl(budget))
    Else
        request("operation") = "invalid"
    End If
    If ElementText(doc, "operation") = "probe" Then request("operation") = "probe"
    Set ReadStdinRequest = request
End Function

' 离线解码回归：/decode:<文件> [/encoding:zlib|identity]
' 只输出记录数、字段数和 yqbh 出现次数，不输出业务内容
Sub RunDecodeFile(path, encoding)
    Dim stream, arr, wanted, rows, i, present, startTime
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 1
    stream.Open
    stream.LoadFromFile path
    arr = BytesToArray(stream.Read)
    stream.Close
    Set wanted = CreateObject("Scripting.Dictionary")
    wanted("yqbh") = True
    wanted("yxrq") = True
    startTime = Timer
    Set rows = DecodeBody(arr, UBound(arr) + 1, encoding, wanted)
    present = 0
    For i = 0 To rows.Count - 1
        If rows(i).Exists("yqbh") Then present = present + 1
    Next
    WScript.Echo "rows=" & rows.Count & " fields=" & gMidasFieldCount & _
        " yqbh_present=" & present & " seconds=" & FormatNumber(Timer - startTime, 2)
End Sub

Sub Main()
    Dim named, request, result
    Set named = WScript.Arguments.Named
    If named.Exists("decode") Then
        If named.Exists("encoding") Then
            RunDecodeFile named("decode"), named("encoding")
        Else
            RunDecodeFile named("decode"), "zlib"
        End If
        Exit Sub
    End If
    If named.Exists("probe") Or named.Exists("interactive") Then
        Set request = NewRequest()
        If named.Exists("host") Then request("host") = named("host")
        If named.Exists("port") Then request("port") = named("port") Else request("port") = "8081"
        ' 设备编号只做首尾去空格，不转数字，前导零原样保留
        If named.Exists("device") Then request("device") = Trim(CStr(named("device")))
        If named.Exists("probe") Then
            request("operation") = "probe"
        Else
            If named.Exists("bootstrapuser") Then
                request("bootstrap_user") = named("bootstrapuser")
            Else
                WScript.StdOut.Write "Bootstrap user: "
                request("bootstrap_user") = WScript.StdIn.ReadLine
            End If
            WScript.StdOut.Write "Bootstrap password (console input is echoed): "
            request("bootstrap_password") = WScript.StdIn.ReadLine
            If named.Exists("username") Then
                request("user") = named("username")
            Else
                WScript.StdOut.Write "Business user: "
                request("user") = WScript.StdIn.ReadLine
            End If
            WScript.StdOut.Write "Business password (console input is echoed): "
            request("password") = WScript.StdIn.ReadLine
        End If
        Set result = Execute(request)
        WScript.Echo "device=" & result("device")
        WScript.Echo "status=" & result("status")
        WScript.Echo "date=" & result("date")
        WScript.Echo "message=" & result("message")
        WScript.Echo "management_number=" & result("management_number")
        WScript.Echo "matched_factory_number=" & result("matched_factory_number")
        WScript.Echo "device_name=" & result("device_name")
        WScript.Echo "calibration_date=" & result("calibration_date")
        WScript.Echo "sid=" & result("sid")
        Exit Sub
    End If
    Set request = ReadStdinRequest()
    If request("operation") = "invalid" Then
        ' 请求本身不可用：只回一条结果，调用方按"整批失败"套到每台设备上
        Set result = NewResult(request("device"), "QUERY_FAILED", "", "CONFIG_INVALID")
        WScript.StdOut.Write ResultXml(result)
    ElseIf request("batch") And request("operation") = "query" Then
        WScript.StdOut.Write ResultsXml(ExecuteBatch(request))
    Else
        Set result = Execute(request)
        WScript.StdOut.Write ResultXml(result)
    End If
End Sub

Main
WScript.Quit 0
