Attribute VB_Name = "modOfficeSafety"
Option Explicit
Option Private Module

Private Const MSO_AUTOMATION_SECURITY_FORCE_DISABLE As Long = 3
Private mForcedRestoreFailure As Boolean
Private mForcedRestoreSkipCount As Long

Public Sub BeginForcedRestoreFailureFixture(Optional ByVal skipCount As Long = 0)
    mForcedRestoreFailure = True
    If skipCount > 0 Then
        mForcedRestoreSkipCount = skipCount
    Else
        mForcedRestoreSkipCount = 0
    End If
End Sub

Public Sub EndForcedRestoreFailureFixture()
    mForcedRestoreFailure = False
    mForcedRestoreSkipCount = 0
End Sub

Public Function CaptureExcelState() As Object

    Dim state As Object

    Set state = CreateObject("Scripting.Dictionary")
    state("ScreenUpdating") = Application.ScreenUpdating
    state("DisplayAlerts") = Application.DisplayAlerts
    state("EnableEvents") = Application.EnableEvents
    state("Calculation") = Application.Calculation
    state("StatusBar") = Application.StatusBar

    On Error GoTo AutomationSecurityUnavailable
    state("AutomationSecurity") = Application.AutomationSecurity
    Set CaptureExcelState = state
    Exit Function

AutomationSecurityUnavailable:
    Err.Raise vbObjectError + 3310, "CaptureExcelState", _
        modEmissionReportCore.DecodeUnicodeText( _
            "0045,0078,0063,0065,006C,0020,81EA,52A8,5316,5B89,5168,8BBE,7F6E,4E0D,53EF,7528,FF0C,65E0,6CD5,7EE7,7EED,5B89,5168,6253,5F00,6587,6863,3002")
End Function

Public Sub RestoreExcelState(ByVal state As Object)

    Dim failureText As String

    If state Is Nothing Then Exit Sub

    On Error Resume Next
    Application.AutomationSecurity = state("AutomationSecurity")
    AppendRestoreFailure failureText, "AutomationSecurity"
    Application.EnableEvents = state("EnableEvents")
    AppendRestoreFailure failureText, "EnableEvents"
    Application.DisplayAlerts = state("DisplayAlerts")
    AppendRestoreFailure failureText, "DisplayAlerts"
    Application.Calculation = state("Calculation")
    AppendRestoreFailure failureText, "Calculation"
    Application.ScreenUpdating = state("ScreenUpdating")
    AppendRestoreFailure failureText, "ScreenUpdating"
    Application.StatusBar = state("StatusBar")
    AppendRestoreFailure failureText, "StatusBar"
    On Error GoTo 0

    If mForcedRestoreFailure Then
        If mForcedRestoreSkipCount > 0 Then
            mForcedRestoreSkipCount = mForcedRestoreSkipCount - 1
        Else
            If failureText <> vbNullString Then failureText = failureText & ", "
            failureText = failureText & "ForcedRestoreFixture"
        End If
    End If

    If failureText <> vbNullString Then
        Err.Raise vbObjectError + 3311, "RestoreExcelState", _
            modEmissionReportCore.DecodeUnicodeText( _
                "0045,0078,0063,0065,006C,0020,72B6,6001,6062,590D,5931,8D25,FF1A") & failureText
    End If
End Sub

Public Function TryRestoreExcelStateOnce( _
    ByRef state As Object, _
    ByRef restoreFailureText As String) As Boolean

    Dim pendingState As Object

    restoreFailureText = vbNullString
    If state Is Nothing Then
        TryRestoreExcelStateOnce = True
        Exit Function
    End If

    Set pendingState = state
    Set state = Nothing

    On Error Resume Next
    RestoreExcelState pendingState
    If Err.Number <> 0 Then
        restoreFailureText = Err.Description
        Err.Clear
    End If
    On Error GoTo 0

    TryRestoreExcelStateOnce = (restoreFailureText = vbNullString)
End Function

Public Function OpenWorkbookSafely( _
    ByVal filePath As String, _
    Optional ByVal updateLinks As Long = 0, _
    Optional ByVal readOnly As Boolean = True, _
    Optional ByVal ignoreReadOnlyRecommended As Boolean = True, _
    Optional ByVal addToMru As Boolean = False, _
    Optional ByVal notify As Boolean = False) As Workbook

    Dim state As Object
    Dim openedWorkbook As Workbook
    Dim failureNumber As Long
    Dim failureText As String
    Dim restoreFailureText As String

    Set state = CaptureExcelState()

    On Error GoTo Failed
    Application.AutomationSecurity = MSO_AUTOMATION_SECURITY_FORCE_DISABLE
    Application.EnableEvents = False

    Set openedWorkbook = Workbooks.Open( _
        Filename:=filePath, _
        UpdateLinks:=updateLinks, _
        ReadOnly:=readOnly, _
        IgnoreReadOnlyRecommended:=ignoreReadOnlyRecommended, _
        AddToMru:=addToMru, _
        Notify:=notify)

    RestoreExcelState state
    Set OpenWorkbookSafely = openedWorkbook
    Exit Function

Failed:
    failureNumber = Err.Number
    failureText = Err.Description

    On Error Resume Next
    If Not openedWorkbook Is Nothing Then openedWorkbook.Close SaveChanges:=False
    Err.Clear
    RestoreExcelState state
    If Err.Number <> 0 Then restoreFailureText = Err.Description
    On Error GoTo 0

    Err.Raise vbObjectError + 3312, "OpenWorkbookSafely", _
        modEmissionReportCore.DecodeUnicodeText( _
            "5B89,5168,6253,5F00,0020,0045,0078,0063,0065,006C,0020,6587,4EF6,5931,8D25,FF1A") & CStr(failureNumber) & " - " & _
        failureText & IIf(restoreFailureText = vbNullString, vbNullString, _
        modEmissionReportCore.DecodeUnicodeText( _
            "FF1B,72B6,6001,6062,590D,5931,8D25,FF1A") & restoreFailureText)
End Function

Public Function OpenWordDocumentSafely( _
    ByVal wordApplication As Object, _
    ByVal templatePath As String) As Object

    Dim originalAutomationSecurity As Variant
    Dim wordDocument As Object
    Dim failureNumber As Long
    Dim failureText As String
    Dim restoreFailureText As String
    Dim automationSecurityCaptured As Boolean

    If wordApplication Is Nothing Then
        Err.Raise vbObjectError + 3313, "OpenWordDocumentSafely", _
            modEmissionReportCore.DecodeUnicodeText( _
                "9700,8981,0020,0057,006F,0072,0064,0020,5E94,7528,7A0B,5E8F,5B9E,4F8B,3002")
    End If

    On Error GoTo Failed
    originalAutomationSecurity = wordApplication.AutomationSecurity
    automationSecurityCaptured = True
    wordApplication.AutomationSecurity = MSO_AUTOMATION_SECURITY_FORCE_DISABLE
    Set wordDocument = wordApplication.Documents.Open(templatePath, False, False, False)
    wordApplication.AutomationSecurity = originalAutomationSecurity
    Set OpenWordDocumentSafely = wordDocument
    Exit Function

Failed:
    failureNumber = Err.Number
    failureText = Err.Description

    On Error Resume Next
    If Not wordDocument Is Nothing Then wordDocument.Close False
    If automationSecurityCaptured Then
        wordApplication.AutomationSecurity = originalAutomationSecurity
        If Err.Number <> 0 Then restoreFailureText = Err.Description
    End If
    On Error GoTo 0

    Err.Raise vbObjectError + 3314, "OpenWordDocumentSafely", _
        modEmissionReportCore.DecodeUnicodeText( _
            "5B89,5168,6253,5F00,0020,0057,006F,0072,0064,0020,6587,6863,5931,8D25,FF1A") & CStr(failureNumber) & " - " & _
        failureText & IIf(restoreFailureText = vbNullString, vbNullString, _
        modEmissionReportCore.DecodeUnicodeText( _
            "FF1B,72B6,6001,6062,590D,5931,8D25,FF1A") & restoreFailureText)
End Function

Public Sub VerifyExcelStateRoundTrip()

    Dim state As Object
    Dim failureNumber As Long
    Dim failureText As String
    Dim restoreFailureText As String

    Set state = CaptureExcelState()
    On Error GoTo RestoreState
    Application.ScreenUpdating = Not CBool(state("ScreenUpdating"))
    Application.StatusBar = "Office safety test"
    On Error GoTo 0
    RestoreExcelState state
    Exit Sub

RestoreState:
    failureNumber = Err.Number
    failureText = Err.Description
    On Error Resume Next
    Err.Clear
    RestoreExcelState state
    If Err.Number <> 0 Then restoreFailureText = Err.Description
    On Error GoTo 0
    Err.Raise vbObjectError + 3314, "VerifyExcelStateRoundTrip", _
        modEmissionReportCore.DecodeUnicodeText( _
            "6062,590D,72B6,6001,5931,8D25,FF1A") & _
        CStr(failureNumber) & " - " & failureText & _
        IIf(restoreFailureText = vbNullString, vbNullString, _
            modEmissionReportCore.DecodeUnicodeText( _
                "FF1B,6062,590D,5931,8D25,FF1A") & restoreFailureText)
End Sub

Private Sub AppendRestoreFailure( _
    ByRef failureText As String, _
    ByVal stateName As String)

    If Err.Number = 0 Then Exit Sub

    If failureText <> vbNullString Then failureText = failureText & ", "
    failureText = failureText & stateName & " (" & CStr(Err.Number) & ")"
    Err.Clear
End Sub
