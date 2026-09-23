<#
把仓库根目录的插件模块导入指定工作簿，另存为新文件，原文件不改动。

同名旧模块（标准模块、类模块）先移除再导入，避免 Excel 生成带 "1" 后缀的副本。
默认导入全部 *.bas / *.cls，但不含 *SelfTest 模块；本机存在 modQueryCredentialLocal.bas
时一并导入（该模块含明文业务账号，导入后的工作簿不得外发）。

用法（在仓库根目录执行）：
  powershell -NoProfile -ExecutionPolicy Bypass -File tools\import_modules_into_workbook.ps1 `
      -Source "C:\path\报告.xlsm"
  可选参数：
    -Output <路径>        输出文件；默认与原文件同目录，文件名加 "-新模块"
    -IncludeSelfTests     同时导入 *SelfTest 模块
    -SkipLocalCredential  不导入 modQueryCredentialLocal.bas
    -NoVerify             导入后不调用凭据/脚本来源诊断函数
    -KeepRetiredApiKey    保留已退役结果识别功能存下的 API Key 凭据（默认保存成功后删除）

Legacy workbook upgrades remove only the five explicitly retired modules:
modArkImageResults, modArkImageMapping, modArkFileText, modArkJson, and
modArkResultTextScript. The migration macro then removes marked panels and
retired buttons while preserving review sheets, their source images and audit trails.
After a successful save, the retired API Key credential (EmissionReport_LlmApiKey)
is deleted from Windows Credential Manager unless -KeepRetiredApiKey is given.

前提：Excel 信任中心已勾选"信任对 VBA 工程对象模型的访问"。
#>
param(
    [Parameter(Mandatory = $true)][string]$Source,
    [string]$Output = '',
    [switch]$IncludeSelfTests,
    [switch]$SkipLocalCredential,
    [switch]$NoVerify,
    [switch]$KeepRetiredApiKey
)

$ErrorActionPreference = 'Stop'
# VBE 按系统 ANSI 代码页保存源码字节，而工程代码页记录仍是 936。系统开启"Beta 版：使用 Unicode UTF-8
# 提供全球语言支持"（ACP=65001）时，中文会以 UTF-8 字节写入，在普通中文 Windows 上打开即乱码并报语法错误。
$acp = [Text.Encoding]::Default.CodePage
if ($acp -ne 936) {
    throw ("系统 ANSI 代码页为 $acp，不是 936（GBK），生成的工作簿在中文 Windows 上会乱码。" +
        '请在"区域 → 管理 → 更改系统区域设置"中取消勾选"Beta 版：使用 Unicode UTF-8 提供全球语言支持"，重启后再运行。')
}
$root = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
$Source = (Resolve-Path -LiteralPath $Source).Path

# Remove only these retired modules, never modules absent from the repository.
$retiredModuleNames = @(
    'modArkImageResults',
    'modArkImageMapping',
    'modArkFileText',
    'modArkJson',
    'modArkResultTextScript'
)
# 已退役的结果识别功能把大模型 API Key 存在这个 Windows 通用凭据里。
$retiredApiKeyTarget = 'EmissionReport_LlmApiKey'
if ($Output -eq '') {
    $Output = Join-Path (Split-Path -Parent $Source) `
        ([IO.Path]::GetFileNameWithoutExtension($Source) + '-新模块.xlsm')
}
if (Test-Path -LiteralPath $Output) { throw "输出文件已存在，先删除或改用 -Output：$Output" }

# 源文件按 UTF-8 读取（带或不带 BOM），不是合法 UTF-8 时退回 GBK。
function Read-ModuleSource([string]$path) {
    $bytes = [IO.File]::ReadAllBytes($path)
    if ($bytes.Length -ge 3 -and $bytes[0] -eq 0xEF -and $bytes[1] -eq 0xBB -and $bytes[2] -eq 0xBF) {
        return [Text.Encoding]::UTF8.GetString($bytes, 3, $bytes.Length - 3)
    }
    try {
        $strict = New-Object Text.UTF8Encoding($false, $true)
        return $strict.GetString($bytes)
    } catch {
        return [Text.Encoding]::GetEncoding(936).GetString($bytes)
    }
}

# 去掉 VBE 导出文件的头部：VERSION/BEGIN/MultiUse/END 与所有 Attribute 行。
# 返回 @{ Name; Body }，Name 取 Attribute VB_Name，没有时用文件名。
function Split-ModuleSource([string]$text, [string]$fallbackName) {
    $name = $fallbackName
    $m = [regex]::Match($text, '(?m)^Attribute\s+VB_Name\s*=\s*"([^"]+)"')
    if ($m.Success) { $name = $m.Groups[1].Value }
    $lines = $text -split "`r?`n"
    $body = New-Object Collections.Generic.List[string]
    $inHeader = $true
    foreach ($line in $lines) {
        if ($inHeader -and $line -match '^(VERSION\b|BEGIN\b|\s+MultiUse\b|END\b|\s*$)') { continue }
        if ($line -match '^Attribute\s') { continue }
        $inHeader = $false
        $body.Add($line)
    }
    return @{ Name = $name; Body = ($body -join "`r`n") }
}

$files = Get-ChildItem -LiteralPath $root -File | Where-Object {
    $_.Extension -in '.bas', '.cls'
} | Where-Object {
    ($IncludeSelfTests -or $_.BaseName -notlike '*SelfTest') -and
    (-not $SkipLocalCredential -or $_.Name -ne 'modQueryCredentialLocal.bas')
} | Sort-Object Name
if ($files.Count -eq 0) { throw "仓库根目录没有找到 .bas/.cls 模块：$root" }

$excel = New-Object -ComObject Excel.Application
$book = $null
try {
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.EnableEvents = $false
    $excel.AskToUpdateLinks = $false
    $excel.AutomationSecurity = 1   # msoAutomationSecurityLow：允许后面的诊断函数运行
    # Workbooks.Open(FileName, UpdateLinks=0 不更新外部链接, ReadOnly=True 原文件只读)
    $book = $excel.Workbooks.Open($Source, 0, $true)
    $excel.Calculation = -4135      # xlCalculationManual
    $excel.CalculateBeforeSave = $false

    try { $null = $book.VBProject.VBComponents.Count }
    catch { throw '无法访问 VBA 工程：请在 Excel 信任中心勾选"信任对 VBA 工程对象模型的访问"后重试' }
    $components = $book.VBProject.VBComponents

    $wanted = @{}
    $parsed = @()
    foreach ($file in $files) {
        $item = Split-ModuleSource (Read-ModuleSource $file.FullName) $file.BaseName
        $item.Type = 1
        if ($file.Extension -eq '.cls') { $item.Type = 2 }
        $parsed += $item
        $wanted[$item.Name] = $true
    }

    # Replace modules with matching source names and remove the explicit retired set.
    # Collect first to avoid modifying the collection during enumeration.
    $toRemove = @()
    foreach ($component in $components) {
        if (($wanted.ContainsKey($component.Name) -or
             $retiredModuleNames -contains $component.Name) -and
            ($component.Type -eq 1 -or $component.Type -eq 2)) {
            $toRemove += $component
        }
    }
    foreach ($component in $toRemove) {
        if (-not $wanted.ContainsKey($component.Name)) {
            Write-Host ("retire   {0}" -f $component.Name)
        } else {
            Write-Host ("remove  {0}" -f $component.Name)
        }
        $components.Remove($component)
    }

    foreach ($item in $parsed) {
        $component = $components.Add($item.Type)
        $component.Name = $item.Name
        $module = $component.CodeModule
        # VBE 可能按"要求变量声明"自动写入 Option Explicit，先清空再整体写入
        if ($module.CountOfLines -gt 0) { $module.DeleteLines(1, $module.CountOfLines) }
        $module.AddFromString($item.Body)
        Write-Host ("import  {0}  ({1} lines)" -f $item.Name, $module.CountOfLines)
    }

    $macroBookName = $book.Name.Replace("'", "''")
    $migration = [string]$excel.Run("'" + $macroBookName +
        "'!modEmissionReportMenu.MigrateRetiredResultRecognition")
    if ($migration -ne 'OK') { throw "退役页面清理失败：$migration" }
    Write-Host 'retired sheets and buttons: CLEANED'

    if (-not $NoVerify) {
        # 只读诊断：确认新模块能编译运行，并回显两套凭据与桥接脚本的来源（不含账号密码）
        $probes = @(
            'modQueryAdapter.GetCredentialSourceDescription',
            'modQueryAdapter.GetBootstrapCredentialSourceDescription',
            'modCalibrationBridge.GetCalibrationBridgeSourceDescription'
        )
        foreach ($probe in $probes) {
            try   { $value = $excel.Run("'" + $macroBookName + "'!" + $probe) }
            catch { $value = 'ERROR: ' + ($_.Exception.Message -replace '\s+', ' ') }
            Write-Host ("verify  {0} => {1}" -f $probe, $value)
        }
    }

    # Fail before saving if a retired module survived removal.
    $leftover = @()
    foreach ($component in $components) {
        if (($component.Type -eq 1 -or $component.Type -eq 2) -and
            $retiredModuleNames -contains $component.Name) {
            $leftover += $component.Name
        }
    }
    if ($leftover.Count -gt 0) {
        throw ("退役模块移除失败，仍残留：{0}" -f ($leftover -join ', '))
    }
    Write-Host 'retired modules: NONE'

    $book.SaveAs($Output, 52)   # xlOpenXMLWorkbookMacroEnabled
    Write-Host ("saved   {0}" -f $Output)
    Write-Host 'modules now in workbook:'
    foreach ($component in $components) {
        if ($component.Type -eq 1 -or $component.Type -eq 2) { Write-Host ("  " + $component.Name) }
    }

    if (-not $KeepRetiredApiKey) {
        # 只在另存成功后清理；cmdkey 找不到凭据时同样返回非 0，因此不据此报错。
        $null = & cmdkey.exe "/delete:$retiredApiKeyTarget"
        if ($LASTEXITCODE -eq 0) {
            Write-Host ("retire   credential {0}" -f $retiredApiKeyTarget)
        } else {
            Write-Host ("retired credential: absent or not removed ({0})" -f $retiredApiKeyTarget)
        }
    }
} finally {
    if ($null -ne $book) { try { $book.Close($false) } catch {} }
    try { $excel.Quit() } catch {}
    [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel)
}
