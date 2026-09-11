Attribute VB_Name = "modDeviceCalibrationRefresh"
Option Explicit

' 设备有效期自动更新：按设备编号查询有效期的业务边界。
'
' 本模块只提供一个可替换的外部依赖入口，不解析计量协议，也不读写工作簿。
' 插件侧只消费查询结果，协议、认证与会话管理由本机查询组件承担（见 07 号票据）。
'
' 重要：真实查询组件尚未接入。02 号票据核查记录确认服务端字段口径、认证链路与
' 响应解码均未取得实测证据，因此本模块默认不注入任何查询提供者。未注入时
' QueryDeviceValidity 返回 Nothing，调用方不得发起查询，校对沿用原有过期阻断行为。

' 查询结果的五类语义，必须可区分，不得统一显示为更新成功。
Public Const DEVICE_VALIDITY_UNIQUE_WITH_DATE As String = "UNIQUE_WITH_DATE"
Public Const DEVICE_VALIDITY_UNIQUE_NO_DATE As String = "UNIQUE_NO_DATE"
Public Const DEVICE_VALIDITY_NOT_FOUND As String = "NOT_FOUND"
Public Const DEVICE_VALIDITY_MULTIPLE_MATCH As String = "MULTIPLE_MATCH"
Public Const DEVICE_VALIDITY_QUERY_FAILED As String = "QUERY_FAILED"

' 查询提供者需实现 QueryDeviceValidity(deviceNumber) As Object，
' 返回由 CreateDeviceValidityResult 构造的结果字典。
Private mQueryProvider As Object

' 本轮（一次报告校对执行）的查询结果缓存，按设备编号去重。
Private mRoundResults As Object
Private mRoundQueryCount As Long

Public Sub SetDeviceValidityQueryProvider(ByVal provider As Object)
    Set mQueryProvider = provider
End Sub

Public Sub ClearDeviceValidityQueryProvider()
    Set mQueryProvider = Nothing
End Sub

Public Function HasDeviceValidityQueryProvider() As Boolean
    HasDeviceValidityQueryProvider = Not (mQueryProvider Is Nothing)
End Function

' 开始新一轮校对：清空上一轮缓存。
' 失败或仍过期的结果不得跨轮复用，因此缓存只在本轮内有效。
Public Sub BeginDeviceValidityRound()
    Set mRoundResults = CreateObject("Scripting.Dictionary")
    mRoundResults.CompareMode = vbTextCompare
    mRoundQueryCount = 0
End Sub

Public Sub EndDeviceValidityRound()
    Set mRoundResults = Nothing
    mRoundQueryCount = 0
End Sub

' 本轮实际向查询组件发起的请求次数，用于验证同编号只查询一次。
Public Function DeviceValidityRoundQueryCount() As Long
    DeviceValidityRoundQueryCount = mRoundQueryCount
End Function

' 构造查询结果。查询组件与受控替身都应通过本函数构造返回值，
' 以保证结果字段一致。
Public Function CreateDeviceValidityResult( _
    ByVal status As String, _
    ByVal deviceNumber As String, _
    ByVal validUntil As Variant, _
    ByVal failureReason As String) As Object

    Dim resultInfo As Object

    Set resultInfo = CreateObject("Scripting.Dictionary")
    resultInfo("Status") = status
    resultInfo("DeviceNumber") = deviceNumber
    resultInfo("HasValidUntil") = IsDate(validUntil)
    If IsDate(validUntil) Then
        resultInfo("ValidUntil") = CDate(validUntil)
    Else
        resultInfo("ValidUntil") = Empty
    End If
    resultInfo("QueriedAt") = Now
    resultInfo("FailureReason") = failureReason

    Set CreateDeviceValidityResult = resultInfo
End Function

' 按设备编号查询有效期。
' 未注入查询提供者时返回 Nothing，表示"本次不查询"，与查询失败不同。
' 同一轮内同编号只向提供者请求一次，其余调用复用本轮结果。
Public Function QueryDeviceValidity(ByVal deviceNumber As String) As Object

    Dim cacheKey As String
    Dim resultInfo As Object

    If mQueryProvider Is Nothing Then Exit Function

    cacheKey = UCase$(Trim$(deviceNumber))
    If cacheKey = vbNullString Then Exit Function

    If mRoundResults Is Nothing Then BeginDeviceValidityRound

    If mRoundResults.Exists(cacheKey) Then
        Set QueryDeviceValidity = mRoundResults(cacheKey)
        Exit Function
    End If

    mRoundQueryCount = mRoundQueryCount + 1

    On Error GoTo QueryFailed
    Set resultInfo = mQueryProvider.QueryDeviceValidity(Trim$(deviceNumber))
    On Error GoTo 0

    If resultInfo Is Nothing Then
        Set resultInfo = CreateDeviceValidityResult( _
            DEVICE_VALIDITY_QUERY_FAILED, Trim$(deviceNumber), Empty, vbNullString)
    End If

    Set mRoundResults(cacheKey) = resultInfo
    Set QueryDeviceValidity = resultInfo
    Exit Function

QueryFailed:
    Set resultInfo = CreateDeviceValidityResult( _
        DEVICE_VALIDITY_QUERY_FAILED, Trim$(deviceNumber), Empty, Err.Description)
    Set mRoundResults(cacheKey) = resultInfo
    Set QueryDeviceValidity = resultInfo
End Function
