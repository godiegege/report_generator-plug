Attribute VB_Name = "modArkImageMapping"
Option Explicit
Option Private Module

' 结果识别的确认写入（modArkImageResults 核对页上的"确认写入选中项"按钮）。
' 只处理 modArkImageResults.IsImageReviewSheet 认定的核对页；只有"确认写入"列填"是"的行
' 才落笔，缺失/不确定项、单位不一致、报告编号缺失或与报告页不符、目标配置不完整或非法
' 的行一律拒绝并写回确认结果列。每一行写入都在核对页留痕（CONTEXT.md 人工覆盖留痕）：
' 报告编号、覆盖字段、原值/公式、新值、操作人、操作时间、覆盖原因、确认结果，并按报告
' 内容变更口径登记，使下一轮校对重新执行。核对页列位统一取 ArkReviewColumn 枚举。
' 试验日期项按 yyyy-mm-dd 校验、写成真实日期；其余识别项按非负测量数值写成文本。

Private Const APPLIED_PREFIX As String = "已写入"

Public Sub ApplyReviewedImageResults()
    Dim review As Worksheet
    Dim lastRow As Long
    Dim r As Long
    Dim applied As Long
    Dim rejected As Long
    Dim skipped As Long
    Dim priorWrites As Long
    Dim summary As String

    On Error GoTo Failed
    Set review = ActiveReviewSheet()
    If review Is Nothing Then
        Fail "请先在结果识别核对页上点击本按钮。"
    End If

    lastRow = review.Cells(review.Rows.Count, 1).End(xlUp).Row
    If lastRow < ARK_REVIEW_FIRST_DATA_ROW Then
        Fail "核对页没有可写入的识别结果。"
    End If

    For r = ARK_REVIEW_FIRST_DATA_ROW To lastRow
        If Not IsRowConfirmed(review, r) Then
            skipped = skipped + 1
        ElseIf HasPriorWrite(review, r) Then
            skipped = skipped + 1 ' 已写入过的行不重复落笔。
            priorWrites = priorWrites + 1
        ElseIf ApplyRow(review, r) Then
            applied = applied + 1
        Else
            rejected = rejected + 1
        End If
    Next r

    If applied = 0 And rejected = 0 Then
        If priorWrites > 0 Then
            MsgBox "已写入过，未重复写入。", vbInformation, "结果写入"
        Else
            MsgBox "没有可写入的行：请把要写入行的确认写入列填为是。", _
                   vbExclamation, "结果写入"
        End If
        Exit Sub
    End If

    summary = "已写入 " & applied & " 项"
    If rejected > 0 Then summary = summary & "；拒绝 " & rejected & " 项（见确认结果列）"
    If skipped > 0 Then summary = summary & "；未处理 " & skipped & " 项"
    MsgBox summary & "。", vbInformation, "结果写入"
    Exit Sub
Failed:
    ' 按钮入口：与 modArkImageResults 其他入口一致，报错走提示框而不是 VBA 调试框。
    MsgBox Err.Description, vbExclamation, "结果写入"
End Sub

Private Function HasPriorWrite(ByVal review As Worksheet, ByVal r As Long) As Boolean
    Dim column As Long

    ' 只要已有写入留痕，就要求人工复核，避免重复写入。
    For column = arcField To arcWritten
        If Len(CStr(review.Cells(r, column).Value2)) > 0 Then
            HasPriorWrite = True
            Exit Function
        End If
    Next column
    HasPriorWrite = Left$(CStr(review.Cells(r, arcResult).Value2), _
                          Len(APPLIED_PREFIX)) = APPLIED_PREFIX
End Function

' 当前活动工作表是核对页时返回它；否则仅当工作簿里只有一张核对页时返回它，
' 多张核对页时要求先激活目标页，避免写错页。
Private Function ActiveReviewSheet() As Worksheet
    Dim wb As Workbook
    Dim ws As Worksheet
    Dim found As Worksheet
    Set wb = ThisWorkbook
    If TypeName(ActiveSheet) = "Worksheet" Then
        If modArkImageResults.IsImageReviewSheet(ActiveSheet) Then
            Set ActiveReviewSheet = ActiveSheet
            Exit Function
        End If
    End If
    For Each ws In wb.Worksheets
        If modArkImageResults.IsImageReviewSheet(ws) Then
            If Not found Is Nothing Then Exit Function
            Set found = ws
        End If
    Next ws
    Set ActiveReviewSheet = found
End Function

Private Function IsRowConfirmed(ByVal review As Worksheet, ByVal r As Long) As Boolean
    IsRowConfirmed = (Trim$(CStr(review.Cells(r, arcConfirm).Value2)) = "是")
End Function

' 校验并写入一行；返回 False 表示该行被拒绝（原因写回确认结果列）。
Private Function ApplyRow(ByVal review As Worksheet, ByVal r As Long) As Boolean
    Dim targetSheetName As String
    Dim targetCellAddress As String
    Dim targetUnit As String
    Dim reportNumber As String
    Dim reason As String
    Dim targetSheet As Worksheet
    Dim targetCell As Range
    Dim originalText As String
    Dim writtenText As String
    Dim operatorName As String
    Dim targetWritten As Boolean
    Dim errorText As String

    ApplyRow = False
    On Error GoTo Failed
    If Not PrecheckRow(review, r, targetSheetName, targetCellAddress, targetUnit, _
                       reportNumber, reason) Then
        WriteResult review, r, "拒绝：" & reason
        Exit Function
    End If

    Set targetSheet = ThisWorkbook.Worksheets(targetSheetName)
    Set targetCell = targetSheet.Range(targetCellAddress)
    If targetCell.MergeCells Then Set targetCell = targetCell.MergeArea.Cells(1, 1)
    If targetCell.Cells.Count <> 1 Then
        WriteResult review, r, "拒绝：" & TargetText(targetSheetName, targetCellAddress) & _
                               " 目标单元格无效。"
        Exit Function
    End If

    If Len(targetUnit) > 0 And _
       Trim$(CStr(review.Cells(r, arcUnit).Value2)) <> targetUnit Then
        WriteResult review, r, "拒绝：" & TargetText(targetSheetName, targetCellAddress) & _
                               " 原单位与目标单位不一致，不自动换算。"
        Exit Function
    End If

    originalText = TargetOriginalText(targetCell)
    writtenText = Trim$(CStr(review.Cells(r, arcValue).Value2))
    operatorName = CurrentOperatorName()

    ' 先留痕后落笔：留痕写不进去就不改目标，避免出现无记录修改。
    review.Cells(r, arcReportNumber).Value2 = reportNumber
    review.Cells(r, arcField).Value2 = modArkImageResults.ReviewFieldName( _
        review, r, TargetText(targetSheetName, targetCellAddress))
    review.Cells(r, arcOriginal).Value2 = originalText
    review.Cells(r, arcTime).Value2 = Format$(Now, "yyyy-mm-dd hh:nn:ss")
    review.Cells(r, arcOperator).Value2 = operatorName
    review.Cells(r, arcWritten).Value2 = writtenText

    If modArkImageResults.IsTestDateMetric(CStr(review.Cells(r, arcMetric).Value2)) Then
        ' 试验日期写成真实日期，校对链路按日期读取；目标已是日期格式时沿用其显示格式。
        If Not IsDateNumberFormat(CStr(targetCell.NumberFormat)) Then
            targetCell.NumberFormat = "yyyy-mm-dd"
        End If
        targetCell.Value = modArkImageResults.TestDateValue(writtenText)
    Else
        targetCell.NumberFormat = "@"
        targetCell.Value2 = writtenText
    End If
    targetWritten = True

    WriteResult review, r, APPLIED_PREFIX & " " & _
        TargetText(targetSheetName, targetCellAddress) & "。"
    ' 与人工改动同口径：报告内容已变，下一轮校对必须重新执行。
    modEmissionReportCore.MarkReportContentChanged ThisWorkbook, targetSheet
    ApplyRow = True
    Exit Function
Failed:
    errorText = Err.Description
    Resume HandleFailure
HandleFailure:
    ' 已退出错误处理状态：收尾写入失败不再向外抛，最多丢失结果文字。
    On Error Resume Next
    If targetWritten Then
        ' 目标已落笔且留痕齐全，只是后续登记失败，不能说成写入失败。
        WriteResult review, r, APPLIED_PREFIX & " " & _
            TargetText(targetSheetName, targetCellAddress) & _
            "；内容变更登记未完成——" & errorText
    Else
        ' 目标未改动：清掉可能已写入一半的留痕，免得看起来像写过。
        review.Range(review.Cells(r, arcField), review.Cells(r, arcWritten)).ClearContents
        WriteResult review, r, "拒绝：" & TargetText(targetSheetName, targetCellAddress) & _
                               " 写入目标失败——" & errorText
    End If
End Function

Private Function TargetText(ByVal targetSheetName As String, _
                            ByVal targetCellAddress As String) As String
    TargetText = targetSheetName & "!" & targetCellAddress
End Function

' 写入前的全部检查；通过时带出规范化后的目标信息与覆盖原因。
Private Function PrecheckRow(ByVal review As Worksheet, ByVal r As Long, _
                             ByRef targetSheetName As String, _
                             ByRef targetCellAddress As String, _
                             ByRef targetUnit As String, _
                             ByRef reportNumber As String, _
                             ByRef reason As String) As Boolean
    Dim state As String
    Dim valueText As String
    Dim sheetReportNumber As String

    PrecheckRow = False
    state = Trim$(CStr(review.Cells(r, arcState).Value2))
    If state <> "待核对" Then
        reason = "识别状态为" & state & "，缺失或不确定项不能写入。"
        Exit Function
    End If

    reason = Trim$(CStr(review.Cells(r, arcReason).Value2))
    If Len(reason) = 0 Then
        reason = "未填写覆盖原因。"
        Exit Function
    End If

    targetSheetName = Trim$(CStr(review.Cells(r, arcTargetSheet).Value2))
    targetCellAddress = UCase$(Trim$(CStr(review.Cells(r, arcTargetCell).Value2)))
    targetCellAddress = Replace(targetCellAddress, "$", "")
    targetUnit = Trim$(CStr(review.Cells(r, arcTargetUnit).Value2))
    If Len(targetSheetName) = 0 Or Len(targetCellAddress) = 0 Then
        reason = "目标工作表或目标单元格未配置。"
        Exit Function
    End If

    If Not IsValidCellAddress(targetCellAddress) Then
        reason = "目标单元格地址无效：" & targetCellAddress
        Exit Function
    End If

    If Not SheetExists(ThisWorkbook, targetSheetName) Then
        reason = "目标工作表不存在：" & targetSheetName
        Exit Function
    End If

    ' 人工覆盖留痕必须能落到具体报告：记录单等非报告页由人工填写报告编号，
    ' 设置页登记的报告页则以该页解析出的编号为准，填写不符即拒绝。
    reportNumber = Trim$(CStr(review.Cells(r, arcReportNumber).Value2))
    If Not modEmissionReportCore.IsReportNumberEligibleForPdf(reportNumber) Then
        reason = "报告编号未填写或无效（须多于三位）。"
        Exit Function
    End If
    On Error Resume Next
    sheetReportNumber = modEmissionReportCore.GetConfiguredReportNumberForSheet( _
        ThisWorkbook, targetSheetName)
    If Err.Number <> 0 Then
        reason = "无法解析目标报告页的报告编号：" & Err.Description
        On Error GoTo 0
        Exit Function
    End If
    On Error GoTo 0
    If Len(sheetReportNumber) > 0 And _
       StrComp(sheetReportNumber, reportNumber, vbTextCompare) <> 0 Then
        reason = "报告编号 " & reportNumber & " 与目标报告页的报告编号 " & _
                 sheetReportNumber & " 不一致。"
        Exit Function
    End If

    valueText = Trim$(CStr(review.Cells(r, arcValue).Value2))
    If Len(valueText) = 0 Then
        reason = "识别值为空，不能写入。"
        Exit Function
    End If
    If modArkImageResults.IsTestDateMetric(CStr(review.Cells(r, arcMetric).Value2)) Then
        If Not modArkImageResults.IsTestDateText(valueText) Then
            reason = "识别值不是有效试验日期（yyyy-mm-dd，且不晚于今天）：" & valueText
            Exit Function
        End If
    ElseIf Not modArkImageResults.IsMeasurementNumber(valueText) Then
        reason = "识别值不是非负测量数值：" & valueText
        Exit Function
    End If

    PrecheckRow = True
End Function

' 目标单元格已是日期显示格式（含中文"年"格式）时沿用，否则改为 yyyy-mm-dd。
Private Function IsDateNumberFormat(ByVal formatText As String) As Boolean
    Dim plain As String
    plain = LCase$(formatText)
    If plain = "general" Or plain = "@" Then Exit Function
    IsDateNumberFormat = (InStr(plain, "y") > 0 Or InStr(plain, "e") > 0 Or _
                          InStr(plain, "年") > 0) And InStr(plain, "d") + InStr(plain, "日") > 0
End Function

Private Function IsValidCellAddress(ByVal address As String) As Boolean
    Dim regex As Object
    Dim match As Object
    Dim letters As String
    Dim columnNumber As Long
    Dim i As Long

    Set regex = CreateObject("VBScript.RegExp")
    regex.Pattern = "^([A-Z]{1,3})([1-9][0-9]{0,6})$"
    If Not regex.Test(address) Then Exit Function
    Set match = regex.Execute(address)(0)
    letters = match.SubMatches(0)
    For i = 1 To Len(letters)
        columnNumber = columnNumber * 26 + Asc(Mid$(letters, i, 1)) - Asc("A") + 1
    Next i
    IsValidCellAddress = columnNumber <= 16384 And CLng(match.SubMatches(1)) <= 1048576
End Function

Private Function SheetExists(ByVal wb As Workbook, ByVal name As String) As Boolean
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = wb.Worksheets(name)
    On Error GoTo 0
    SheetExists = Not ws Is Nothing
End Function

' 目标单元格写入前的原文：公式带前缀标记，空单元格写"(空)"。
Private Function TargetOriginalText(ByVal targetCell As Range) As String
    If targetCell.HasFormula Then
        TargetOriginalText = "公式: " & targetCell.Formula
    ElseIf Len(CStr(targetCell.Value2)) = 0 Then
        TargetOriginalText = "(空)"
    Else
        TargetOriginalText = CStr(targetCell.Value2)
    End If
End Function

Private Sub WriteResult(ByVal review As Worksheet, ByVal r As Long, ByVal text As String)
    review.Cells(r, arcResult).Value2 = text
End Sub

' 操作人：优先计量系统查询账号，其次本机登录名。
Private Function CurrentOperatorName() As String
    On Error Resume Next
    CurrentOperatorName = Trim$(modQueryAdapter.GetConfiguredQueryUserName())
    On Error GoTo 0
    If Len(CurrentOperatorName) = 0 Then CurrentOperatorName = Environ$("USERNAME")
End Function

Private Sub Fail(ByVal message As String)
    Err.Raise vbObjectError + 2812, "modArkImageMapping", message
End Sub
