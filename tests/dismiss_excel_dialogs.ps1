# Dismiss modal dialogs for the targeted Excel process during automation.
param([string]$PidFile, [string]$StopFile, [string]$LogFile)
Add-Type @"
using System;
using System.Text;
using System.Runtime.InteropServices;
public class DW {
    [DllImport("user32.dll")]
    public static extern bool EnumWindows(EnumWindowsProc cb, IntPtr p);
    [DllImport("user32.dll")]
    public static extern bool EnumChildWindows(IntPtr h, EnumWindowsProc cb, IntPtr p);
    [DllImport("user32.dll", CharSet=CharSet.Unicode)]
    public static extern int GetWindowTextW(IntPtr h, StringBuilder s, int n);
    [DllImport("user32.dll", CharSet=CharSet.Unicode)]
    public static extern int GetClassNameW(IntPtr h, StringBuilder s, int n);
    [DllImport("user32.dll")]
    public static extern int GetWindowThreadProcessId(IntPtr h, out int pid);
    [DllImport("user32.dll")]
    public static extern IntPtr SendMessage(IntPtr h, uint m, IntPtr w, IntPtr l);
    [DllImport("user32.dll")]
    public static extern bool PostMessage(IntPtr h, uint m, IntPtr w, IntPtr l);
    public delegate bool EnumWindowsProc(IntPtr h, IntPtr p);
}
"@
function Get-Text([IntPtr]$h) {
    $b = New-Object Text.StringBuilder 4096
    [void][DW]::GetWindowTextW($h, $b, 4096)
    return $b.ToString()
}
while (-not (Test-Path $StopFile)) {
    if (Test-Path $PidFile) {
        $targetPid = 0
        [void][int]::TryParse((Get-Content $PidFile -Raw).Trim(), [ref]$targetPid)
        if ($targetPid -gt 0) {
            [DW]::EnumWindows({ param($h, $p)
                $wpid = 0; [void][DW]::GetWindowThreadProcessId($h, [ref]$wpid)
                if ($wpid -ne $targetPid) { return $true }
                $cls = New-Object Text.StringBuilder 128
                [void][DW]::GetClassNameW($h, $cls, 128)
                if ($cls.ToString() -ne '#32770') { return $true }
                $parts = [Collections.Generic.List[string]]::new()
                $okBtn = [IntPtr]::Zero
                [DW]::EnumChildWindows($h, { param($ch, $cp)
                    $ct = New-Object Text.StringBuilder 128
                    [void][DW]::GetClassNameW($ch, $ct, 128)
                    $txt = Get-Text $ch
                    if ($ct.ToString() -eq 'Static' -and $txt.Trim()) { $parts.Add($txt) }
                    if ($ct.ToString() -eq 'Button' -and
                        ($txt -match '确定|OK|结束|End')) {
                        if ($script:okBtn -eq $null -or
                            $script:okBtn -eq [IntPtr]::Zero) {
                            $script:okBtn = $ch
                        }
                    }
                    return $true }, [IntPtr]::Zero) | Out-Null
                $msg = ($parts -join ' | ') -replace '\s+', ' '
                Add-Content -LiteralPath $LogFile -Encoding utf8 -Value (
                    "[{0}] DIALOG pid={1} :: {2}" -f (Get-Date -Format o), $targetPid, $msg)
                if ($script:okBtn -and $script:okBtn -ne [IntPtr]::Zero) {
                    [void][DW]::SendMessage($script:okBtn, 0x00F5, [IntPtr]::Zero, [IntPtr]::Zero)
                    $script:okBtn = [IntPtr]::Zero
                } else {
                    [void][DW]::PostMessage($h, 0x0010, [IntPtr]::Zero, [IntPtr]::Zero)
                }
                return $true }, [IntPtr]::Zero) | Out-Null
        }
    }
    Start-Sleep -Milliseconds 400
}
