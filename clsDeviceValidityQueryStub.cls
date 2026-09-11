VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsDeviceValidityQueryStub"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' 受控业务查询替身：按 02 号票据给出的五类结果语义返回固定响应，
' 只用于隔离工作簿下的自测。
'
' 受控结果不得被当作真实计量验证：本类不连接计量系统，不做认证，
' 也不解析任何真实响应。真实查询组件的验证属于 07 号票据。

Private mResponses As Object
Private mCallCount As Long

Private Sub Class_Initialize()
    Set mResponses = CreateObject("Scripting.Dictionary")
    mResponses.CompareMode = vbTextCompare
End Sub

' 登记某设备编号的受控响应。未登记的编号一律返回"按编号未找到"。
Public Sub SetResponse( _
    ByVal deviceNumber As String, _
    ByVal status As String, _
    ByVal validUntil As Variant, _
    Optional ByVal failureReason As String = vbNullString)

    Dim responseInfo As Object

    Set responseInfo = CreateObject("Scripting.Dictionary")
    responseInfo("Status") = status
    responseInfo("ValidUntil") = validUntil
    responseInfo("FailureReason") = failureReason
    Set mResponses(UCase$(Trim$(deviceNumber))) = responseInfo
End Sub

' 替身实际被调用的次数，用于验证同轮同编号只查询一次。
Public Property Get CallCount() As Long
    CallCount = mCallCount
End Property

Public Sub ResetCallCount()
    mCallCount = 0
End Sub

Public Function QueryDeviceValidity(ByVal deviceNumber As String) As Object

    Dim responseKey As String
    Dim responseInfo As Object

    mCallCount = mCallCount + 1
    responseKey = UCase$(Trim$(deviceNumber))

    If Not mResponses.Exists(responseKey) Then
        Set QueryDeviceValidity = _
            modDeviceCalibrationRefresh.CreateDeviceValidityResult( _
                modDeviceCalibrationRefresh.DEVICE_VALIDITY_NOT_FOUND, _
                deviceNumber, Empty, vbNullString)
        Exit Function
    End If

    Set responseInfo = mResponses(responseKey)
    Set QueryDeviceValidity = _
        modDeviceCalibrationRefresh.CreateDeviceValidityResult( _
            CStr(responseInfo("Status")), deviceNumber, _
            responseInfo("ValidUntil"), CStr(responseInfo("FailureReason")))
End Function
