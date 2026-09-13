$ErrorActionPreference = 'Stop'
$reviewRoot = (Resolve-Path (Join-Path $PSScriptRoot '../..')).Path
$resultPath = Join-Path $PSScriptRoot 'device-return.txt'
$progressPath = Join-Path $PSScriptRoot 'device-import-progress.txt'
Set-Content -LiteralPath $progressPath -Value 'START' -Encoding utf8
$reviewExcel = New-Object -ComObject Excel.Application
$reviewBook = $null
try {
    $reviewExcel.Visible = $false
    $reviewExcel.DisplayAlerts = $false
    $reviewBook = $reviewExcel.Workbooks.Add()
    $reviewFiles = Get-ChildItem -LiteralPath $reviewRoot -File | Where-Object {
        $_.Extension -in '.bas', '.cls' -and $_.Name -ne 'modQueryCredentialLocal.bas'
    }
    foreach ($reviewFile in $reviewFiles) {
        Add-Content -LiteralPath $progressPath -Value ("BEFORE " + $reviewFile.Name) -Encoding utf8
        $reviewSource = [IO.File]::ReadAllText($reviewFile.FullName)
        $reviewType = 1
        if ($reviewFile.Extension -eq '.cls') {
            $reviewType = 2
            $reviewSource = $reviewSource.Substring($reviewSource.IndexOf('Option Explicit'))
        }
        $reviewSource = [regex]::Replace($reviewSource, '(?m)^Attribute[^\r\n]*\r?\n', '')
        $reviewComponent = $reviewBook.VBProject.VBComponents.Add($reviewType)
        $reviewComponent.Name = $reviewFile.BaseName
        $reviewComponent.CodeModule.AddFromString($reviewSource)
        Add-Content -LiteralPath $progressPath -Value ("AFTER " + $reviewFile.Name) -Encoding utf8
    }
    Add-Content -LiteralPath $progressPath -Value 'BEFORE RUN' -Encoding utf8
    $result = $reviewExcel.Run("'$($reviewBook.Name)'!RunInitProbe")
    Add-Content -LiteralPath $progressPath -Value 'AFTER RUN' -Encoding utf8
    Set-Content -LiteralPath $resultPath -Value ([string]$result) -Encoding utf8
    Write-Output $result
} finally {
    if ($null -ne $reviewBook) { $reviewBook.Close($false) }
    $reviewExcel.Quit()
    [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($reviewExcel)
}
