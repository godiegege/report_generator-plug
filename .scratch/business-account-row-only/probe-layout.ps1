# 在全新的 Excel 实例里生成设置表的凭据区，打印改版后第 9/10 行的真实内容。
$ErrorActionPreference = 'Stop'
$root = (Resolve-Path (Join-Path $PSScriptRoot '../..')).Path
$excel = New-Object -ComObject Excel.Application
$book = $null
try {
    $excel.Visible = $false
    $excel.DisplayAlerts = $true   # 合并前若没清空，Excel 会弹确认框，这里故意不屏蔽
    $book = $excel.Workbooks.Add()
    $files = Get-ChildItem -LiteralPath $root -File | Where-Object {
        $_.Extension -in '.bas', '.cls' -and $_.Name -ne 'modQueryCredentialLocal.bas'
    }
    foreach ($file in $files) {
        $source = [IO.File]::ReadAllText($file.FullName)
        $type = 1
        if ($file.Extension -eq '.cls') {
            $type = 2
            $source = $source.Substring($source.IndexOf('Option Explicit'))
        }
        $source = [regex]::Replace($source, '(?m)^Attribute[^\r\n]*\r?\n', '')
        $component = $book.VBProject.VBComponents.Add($type)
        $component.Name = $file.BaseName
        $component.CodeModule.AddFromString($source)
    }
    $book.VBProject.VBComponents.Item('modEmissionReportCore').CodeModule.AddFromString(@'

Public Function ProbeCredentialLayout(ByVal simulatePrevious As Boolean) As String
    Dim ws As Worksheet
    Dim report As String
    Dim oneButton As Object

    On Error GoTo ProbeFailed
    Set ws = ThisWorkbook.Worksheets.Add
    ws.Name = "ProbeSheet" & Format$(Now, "hhnnss") & CStr(simulatePrevious)

    If simulatePrevious Then
        ' 上一版布局：第 10 行是接入账号输入区，状态行在 E10:G10
        ws.Range("A9").Value2 = "计量查询账号"
        ws.Range("C9").Value2 = "密码"
        ws.Range("A10").Value2 = "计量接入账号"
        ws.Range("C10").Value2 = "密码"
        ws.Range("B9").Value2 = "PFSCXZH"
        ws.Range("D9").Value2 = "bizpw001"
        ws.Range("B10").Value2 = "001"
        ws.Range("D10").Value2 = "123"
        ws.Range("E10:G10").Merge
        ws.Range("E10").Value2 = "凭据：工作表（明文） | 接入：内置默认 | 脚本：内嵌"
    End If

    EnsureQueryCredentialUi ws

    report = "A9=[" & CStr(ws.Range("A9").Value2) & "]" & _
        "|B9=[" & CStr(ws.Range("B9").Value2) & "]" & _
        "|C9=[" & CStr(ws.Range("C9").Value2) & "]" & _
        "|D9=[" & CStr(ws.Range("D9").Value2) & "]" & _
        "|A10=[" & CStr(ws.Range("A10").Value2) & "]" & _
        "|B10=[" & CStr(ws.Range("B10").Value2) & "]" & _
        "|C10=[" & CStr(ws.Range("C10").Value2) & "]" & _
        "|D10=[" & CStr(ws.Range("D10").Value2) & "]" & _
        "|E10=[" & CStr(ws.Range("E10").Value2) & "]" & _
        "|merge=" & ws.Range("B10").MergeArea.Address(False, False) & _
        "|fmtB9=" & ws.Range("B9").NumberFormat & "|fmtD9=" & ws.Range("D9").NumberFormat
    For Each oneButton In ws.Buttons
        report = report & "|btn " & oneButton.Caption & "@" & _
            oneButton.TopLeftCell.Address(False, False) & ":" & _
            oneButton.BottomRightCell.Address(False, False)
    Next oneButton

    ' 删表本身会弹确认框，这一步单独关掉提示：
    ' EnsureQueryCredentialUi 期间的提示要留着，才能看出合并有没有弹框
    Application.DisplayAlerts = False
    ws.Delete
    Application.DisplayAlerts = True

    ProbeCredentialLayout = report
    Exit Function

ProbeFailed:
    Application.DisplayAlerts = False
    ProbeCredentialLayout = "PROBE_ERROR " & CStr(Err.Number) & " - " & Err.Description
End Function
'@)
    foreach ($mode in @($false, $true)) {
        $value = $excel.Run("'$($book.Name)'!ProbeCredentialLayout", $mode)
        Write-Host ("simulatePrevious={0}`n{1}`n" -f $mode, ($value -replace '\|', "`n  "))
    }
} finally {
    if ($null -ne $book) { try { $book.Close($false) } catch {} }
    try { $excel.Quit() } catch {}
    [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel)
}
