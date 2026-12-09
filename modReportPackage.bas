Attribute VB_Name = "modReportPackage"
Option Explicit
Option Private Module

Private Const STATUS_STARTED As String = "STARTED"
Private Const STATUS_COMPLETED As String = "COMPLETED"
Private Const STATUS_BLOCKED As String = "BLOCKED"
Private Const STATUS_FAILED_RECOVERABLE As String = "FAILED_RECOVERABLE"
Private Const STATUS_CANCELLED As String = "CANCELLED"
Private Const SCOPE_BATCH As String = "BATCH"
Private Const SCOPE_SINGLE As String = "SINGLE"
Private Const SCOPE_CUSTOM_LINKS As String = "CUSTOM_LINKS"
Private Const LOG_MARKER_CELL As String = "XFD1"
Private Const LOG_MARKER_VALUE As String = "REPORT_PACKAGE_LOG_V1"

Public Function CreateReportPackageRequest() As Object

    Dim request As Object

    Set request = CreateObject("Scripting.Dictionary")
    request.CompareMode = vbTextCompare
    Set CreateReportPackageRequest = request
End Function

Public Function ExecuteReportPackage( _
    ByVal workbook As Workbook, _
    ByVal scope As String, _
    Optional ByVal request As Object = Nothing) As Object

    Dim packageResult As Object
    Dim failureNumber As Long
    Dim failureText As String

    Set packageResult = StartReportPackage(workbook, scope)

    On Error GoTo Failed

    Select Case UCase$(Trim$(scope))
        Case SCOPE_BATCH
            modEmissionReportCore.ExecuteBatchReportPackageCore packageResult, request

        Case SCOPE_SINGLE
            modEmissionReportCore.ExecuteSingleReportPackageCore packageResult, request

        Case SCOPE_CUSTOM_LINKS
            modEmissionReportCore.ExecuteCustomLinksReportPackageCore packageResult, request

        Case Else
            MarkReportPackageBlocked packageResult, "UNSUPPORTED_SCOPE", _
                modEmissionReportCore.DecodeUnicodeText( _
                    "4E0D,652F,6301,7684,62A5,544A,5305,8303,56F4,FF1A") & scope
    End Select

    Set ExecuteReportPackage = packageResult
    Exit Function

Failed:
    failureNumber = Err.Number
    failureText = Err.Description
    MarkReportPackageFailed packageResult, "UNEXPECTED_EXECUTION_FAILURE", _
        CStr(failureNumber) & " - " & failureText
    Set ExecuteReportPackage = packageResult
End Function

Public Function ResolveReportPackageWarningConfirmation( _
    ByVal packageResult As Object, _
    ByVal confirmed As Boolean, _
    Optional ByVal request As Object = Nothing) As Object

    Dim scopeText As String
    Dim failureNumber As Long
    Dim failureText As String

    If packageResult Is Nothing Then Exit Function
    Set ResolveReportPackageWarningConfirmation = packageResult

    On Error GoTo Failed

    scopeText = UCase$(Trim$(CStr(packageResult("Scope"))))
    Select Case scopeText
        Case SCOPE_CUSTOM_LINKS
            modEmissionReportCore.ContinueCustomLinksReportPackageCore _
                packageResult, confirmed, request

        Case Else
            MarkReportPackageBlocked packageResult, "UNSUPPORTED_SCOPE", _
                modEmissionReportCore.DecodeUnicodeText( _
                    "4E0D,652F,6301,7684,62A5,544A,5305,8303,56F4,FF1A") & scopeText
    End Select

    Exit Function

Failed:
    failureNumber = Err.Number
    failureText = Err.Description
    MarkReportPackageFailed packageResult, "UNEXPECTED_EXECUTION_FAILURE", _
        CStr(failureNumber) & " - " & failureText
End Function

Public Function StartReportPackage( _
    ByVal workbook As Workbook, _
    ByVal scope As String) As Object

    Dim packageResult As Object

    If workbook Is Nothing Then
        Err.Raise vbObjectError + 3301, "StartReportPackage", _
            modEmissionReportCore.DecodeUnicodeText( _
                "62A5,544A,5305,9700,8981,5DE5,4F5C,7C3F,3002")
    End If

    Set packageResult = CreateObject("Scripting.Dictionary")
    packageResult.CompareMode = vbTextCompare
    packageResult("BatchId") = BuildBatchId()
    packageResult("Scope") = UCase$(Trim$(scope))
    packageResult("Status") = STATUS_STARTED
    packageResult("StartedAt") = Now
    packageResult("FinishedAt") = Empty
    packageResult("ArtifactSummary") = vbNullString
    packageResult("Detail") = vbNullString
    packageResult("ProblemCode") = vbNullString
    packageResult("UserMessage") = vbNullString
    packageResult("RestoreFailure") = vbNullString
    packageResult.Add "Workbook", workbook

    AppendReportPackageLog workbook, packageResult
    Set StartReportPackage = packageResult
End Function

Public Sub MarkReportPackageBlocked( _
    ByVal packageResult As Object, _
    ByVal problemCode As String, _
    ByVal detailText As String)

    SetReportPackageStatus packageResult, STATUS_BLOCKED, _
        problemCode & ": " & detailText, vbNullString, False, problemCode
End Sub

Public Sub MarkReportPackageCompleted( _
    ByVal packageResult As Object, _
    ByVal artifactSummary As String, _
    Optional ByVal confirmationDetail As String = vbNullString)

    Dim completedDetail As String

    completedDetail = modEmissionReportCore.DecodeUnicodeText( _
        "5168,90E8,5FC5,9700,62A5,544A,5305,4EA7,7269,5DF2,751F,6210,3002")
    completedDetail = CombineReportPackageDetail(completedDetail, confirmationDetail)
    SetReportPackageStatus packageResult, STATUS_COMPLETED, _
        completedDetail, artifactSummary
End Sub

Public Sub MarkReportPackageFailed( _
    ByVal packageResult As Object, _
    ByVal problemCode As String, _
    ByVal detailText As String)

    SetReportPackageStatus packageResult, STATUS_FAILED_RECOVERABLE, _
        problemCode & ": " & detailText, vbNullString, True, problemCode
End Sub

Public Sub MarkReportPackageCancelled( _
    ByVal packageResult As Object, _
    ByVal detailText As String)

    SetReportPackageStatus packageResult, STATUS_CANCELLED, detailText, vbNullString
End Sub

Public Function CombineReportPackageDetail( _
    ByVal primaryText As String, _
    ByVal secondaryText As String) As String

    If Trim$(secondaryText) = vbNullString Then
        CombineReportPackageDetail = primaryText
    ElseIf Trim$(primaryText) = vbNullString Then
        CombineReportPackageDetail = secondaryText
    ElseIf InStr(1, primaryText, secondaryText, vbTextCompare) > 0 Then
        CombineReportPackageDetail = primaryText
    Else
        CombineReportPackageDetail = primaryText & "; " & secondaryText
    End If
End Function

Public Function RecordReportPackageFailure( _
    ByVal packageResult As Object, _
    ByVal problemCode As String, _
    ByVal primaryFailureText As String, _
    Optional ByVal restoreFailureText As String = vbNullString) As String

    Dim combinedDetail As String

    combinedDetail = CombineReportPackageDetail(primaryFailureText, restoreFailureText)
    MarkReportPackageFailed packageResult, problemCode, combinedDetail
    If Trim$(restoreFailureText) <> vbNullString Then
        AppendReportPackageRecoveryFailure packageResult, restoreFailureText
    End If
    If Not packageResult Is Nothing Then
        packageResult("RestoreFailure") = restoreFailureText
    End If
    RecordReportPackageFailure = combinedDetail
End Function

Public Sub AppendReportPackageRecoveryFailure( _
    ByVal packageResult As Object, _
    ByVal restoreFailureText As String)

    Dim workbook As Workbook
    Dim currentDetail As String
    Dim updatedDetail As String

    If packageResult Is Nothing Then Exit Sub
    If Trim$(restoreFailureText) = vbNullString Then Exit Sub

    packageResult("RestoreFailure") = restoreFailureText
    currentDetail = CStr(packageResult("Detail"))
    updatedDetail = CombineReportPackageDetail(currentDetail, restoreFailureText)
    If StrComp(currentDetail, updatedDetail, vbBinaryCompare) = 0 Then Exit Sub

    packageResult("Detail") = updatedDetail
    packageResult("FinishedAt") = Now

    Set workbook = packageResult("Workbook")
    AppendReportPackageLog workbook, packageResult
End Sub

Public Sub RecordReportPackageArtifact( _
    ByVal packageResult As Object, _
    ByVal artifactType As String, _
    ByVal artifactPath As String, _
    Optional ByVal stateText As String = "COMMITTED")

    Dim workbook As Workbook
    Dim artifactSummary As String

    If packageResult Is Nothing Then Exit Sub
    If IsReportPackageTerminal(packageResult) Then Exit Sub

    artifactSummary = CStr(packageResult("ArtifactSummary"))
    If artifactSummary <> vbNullString Then artifactSummary = artifactSummary & "; "
    artifactSummary = artifactSummary & artifactType & "=" & artifactPath & _
        " [" & stateText & "]"
    packageResult("ArtifactSummary") = artifactSummary

    Set workbook = packageResult("Workbook")
    AppendReportPackageLog workbook, packageResult
End Sub

' 交付工作簿：自定义外链流程建立工作版副本后登记；此后产物登记与终态同时写入模板与副本，
' 交付出去的工作版才带完整批次记录。副本关闭前必须解除，避免向已关闭的工作簿写日志。
Public Sub AttachReportPackageDeliveryWorkbook( _
    ByVal packageResult As Object, _
    ByVal deliveryWorkbook As Workbook)

    If packageResult Is Nothing Then Exit Sub
    If packageResult.Exists("DeliveryWorkbook") Then
        Set packageResult("DeliveryWorkbook") = deliveryWorkbook
    Else
        packageResult.Add "DeliveryWorkbook", deliveryWorkbook
    End If
End Sub

Public Sub DetachReportPackageDeliveryWorkbook(ByVal packageResult As Object)
    If packageResult Is Nothing Then Exit Sub
    If packageResult.Exists("DeliveryWorkbook") Then packageResult.Remove "DeliveryWorkbook"
End Sub

Public Sub SetReportPackageValidation( _
    ByVal packageResult As Object, _
    ByVal validationResult As Object)

    If packageResult Is Nothing Then Exit Sub
    If validationResult Is Nothing Then Exit Sub

    If packageResult.Exists("Validation") Then
        Set packageResult("Validation") = validationResult
    Else
        packageResult.Add "Validation", validationResult
    End If
End Sub

Public Function IsReportPackageTerminal(ByVal packageResult As Object) As Boolean
    If packageResult Is Nothing Then Exit Function

    Select Case CStr(packageResult("Status"))
        Case STATUS_COMPLETED, STATUS_BLOCKED, STATUS_FAILED_RECOVERABLE, STATUS_CANCELLED
            IsReportPackageTerminal = True
    End Select
End Function

Public Function ReportPackageLogContains( _
    ByVal workbook As Workbook, _
    ByVal batchId As String, _
    ByVal statusText As String) As Boolean

    Dim logSheet As Worksheet
    Dim lastRow As Long
    Dim rowIndex As Long

    Set logSheet = GetReportPackageLogSheet(workbook, False)
    If logSheet Is Nothing Then Exit Function

    lastRow = logSheet.Cells(logSheet.Rows.Count, "A").End(xlUp).Row
    For rowIndex = 2 To lastRow
        If StrComp(CStr(logSheet.Cells(rowIndex, "A").Value2), batchId, vbTextCompare) = 0 And _
           StrComp(CStr(logSheet.Cells(rowIndex, "D").Value2), statusText, vbTextCompare) = 0 Then

            ReportPackageLogContains = True
            Exit Function
        End If
    Next rowIndex
End Function

Public Sub RemoveReportPackageLogForArchive(ByVal workbook As Workbook)

    Dim logSheet As Worksheet
    Dim oldDisplayAlerts As Boolean
    Dim failureNumber As Long
    Dim failureText As String

    If workbook Is Nothing Then Exit Sub

    Set logSheet = GetReportPackageLogSheet(workbook, False)
    If logSheet Is Nothing Then Exit Sub

    oldDisplayAlerts = Application.DisplayAlerts
    On Error GoTo DeleteFailed
    Application.DisplayAlerts = False
    logSheet.Visible = xlSheetVisible
    logSheet.Delete
    Application.DisplayAlerts = oldDisplayAlerts
    Exit Sub

DeleteFailed:
    failureNumber = Err.Number
    failureText = Err.Description
    On Error Resume Next
    Application.DisplayAlerts = oldDisplayAlerts
    On Error GoTo 0
    Err.Raise failureNumber, "RemoveReportPackageLogForArchive", failureText
End Sub

Private Sub SetReportPackageStatus( _
    ByVal packageResult As Object, _
    ByVal statusText As String, _
    ByVal detailText As String, _
    ByVal artifactSummary As String, _
    Optional ByVal allowCompletedFailure As Boolean = False, _
    Optional ByVal problemCode As String = vbNullString)

    Dim workbook As Workbook

    If packageResult Is Nothing Then Exit Sub
    If IsReportPackageTerminal(packageResult) Then
        If Not (allowCompletedFailure And _
                CStr(packageResult("Status")) = STATUS_COMPLETED And _
                statusText = STATUS_FAILED_RECOVERABLE) Then
            Exit Sub
        End If
    End If

    Set workbook = packageResult("Workbook")
    packageResult("Status") = statusText
    packageResult("FinishedAt") = Now
    packageResult("Detail") = detailText
    If problemCode <> vbNullString Then packageResult("ProblemCode") = problemCode
    If artifactSummary <> vbNullString Then _
        packageResult("ArtifactSummary") = artifactSummary

    AppendReportPackageLog workbook, packageResult
End Sub

Private Sub AppendReportPackageLog( _
    ByVal workbook As Workbook, _
    ByVal packageResult As Object)

    Dim deliveryWorkbook As Workbook

    WriteReportPackageLogRow workbook, packageResult

    ' 交付副本已登记且仍打开时同步写一行；副本与模板是同一个工作簿时不重复写
    Set deliveryWorkbook = OpenDeliveryWorkbook(packageResult)
    If deliveryWorkbook Is Nothing Then Exit Sub
    If deliveryWorkbook Is workbook Then Exit Sub
    WriteReportPackageLogRow deliveryWorkbook, packageResult
End Sub

' 已登记且仍打开的交付副本；未登记或已关闭返回 Nothing
Private Function OpenDeliveryWorkbook(ByVal packageResult As Object) As Workbook
    Dim candidate As Workbook
    Dim probeName As String

    If Not packageResult.Exists("DeliveryWorkbook") Then Exit Function
    If packageResult("DeliveryWorkbook") Is Nothing Then Exit Function
    Set candidate = packageResult("DeliveryWorkbook")
    On Error Resume Next
    probeName = candidate.Name
    If Err.Number <> 0 Then
        Err.Clear
        On Error GoTo 0
        Exit Function
    End If
    On Error GoTo 0
    Set OpenDeliveryWorkbook = candidate
End Function

Private Sub WriteReportPackageLogRow( _
    ByVal workbook As Workbook, _
    ByVal packageResult As Object)

    Dim logSheet As Worksheet
    Dim outputRow As Long

    Set logSheet = GetReportPackageLogSheet(workbook, True)
    outputRow = logSheet.Cells(logSheet.Rows.Count, "A").End(xlUp).Row + 1

    logSheet.Cells(outputRow, "A").Value = packageResult("BatchId")
    logSheet.Cells(outputRow, "B").Value = packageResult("Scope")
    logSheet.Cells(outputRow, "C").Value = packageResult("StartedAt")
    logSheet.Cells(outputRow, "D").Value = packageResult("Status")
    logSheet.Cells(outputRow, "E").Value = packageResult("FinishedAt")
    logSheet.Cells(outputRow, "F").Value = packageResult("ArtifactSummary")
    logSheet.Cells(outputRow, "G").Value = packageResult("Detail")
End Sub

Private Function GetReportPackageLogSheet( _
    ByVal workbook As Workbook, _
    ByVal createIfMissing As Boolean) As Worksheet

    Dim logSheet As Worksheet

    On Error Resume Next
    Set logSheet = workbook.Worksheets(ReportPackageLogSheetName())
    On Error GoTo 0

    If Not logSheet Is Nothing Then
        If StrComp(CStr(logSheet.Range(LOG_MARKER_CELL).Value2), _
            LOG_MARKER_VALUE, vbBinaryCompare) <> 0 Then

            Err.Raise vbObjectError + 3302, "GetReportPackageLogSheet", _
                modEmissionReportCore.DecodeUnicodeText( _
                    "62A5,544A,5305,6267,884C,65E5,5FD7,5DE5,4F5C,8868,540D,79F0,5DF2,88AB,7528,6237,5185,5BB9,5360,7528,3002")
        End If
    End If

    If logSheet Is Nothing And createIfMissing Then
        Set logSheet = workbook.Worksheets.Add(After:= _
            workbook.Worksheets(workbook.Worksheets.Count))
        logSheet.Name = ReportPackageLogSheetName()
        logSheet.Range("A1:G1").Value = Array( _
            "BatchId", "Scope", "StartedAt", "Status", "FinishedAt", _
            "ArtifactSummary", "Detail")
        logSheet.Range("A1:G1").Font.Bold = True
        logSheet.Range(LOG_MARKER_CELL).Value = LOG_MARKER_VALUE
        logSheet.Visible = xlSheetVeryHidden
    End If

    Set GetReportPackageLogSheet = logSheet
End Function

Public Function ReportPackageLogSheetName() As String
    ReportPackageLogSheetName = ChrW$(&H62A5) & ChrW$(&H544A) & _
        ChrW$(&H5305) & ChrW$(&H6267) & ChrW$(&H884C) & _
        ChrW$(&H65E5) & ChrW$(&H5FD7)
End Function

Private Function BuildBatchId() As String
    Randomize
    BuildBatchId = Format$(Now, "yyyymmdd-hhnnss") & "-" & _
        Format$(CLng(Rnd() * 99999#), "00000")
End Function
