# doc2docx.ps1 - batch-convert legacy Word files (.doc/.rtf/...) to .docx through Word COM.
# Usage: powershell -NoProfile -ExecutionPolicy Bypass -File doc2docx.ps1 -ListFile <list.txt> [-PidFile <pid.txt>]
#   list.txt : UTF-8, one "<input path>|<output .docx path>" per line.
#   stdout   : one line per file: "OK|<in>|<out>" or "FAIL|<in>|<reason>"; exit code 0 unless Word cannot start (2).
# Word is started once for the whole batch, hidden, read-only, no prompts, macros disabled.
param(
    [Parameter(Mandatory = $true)][string]$ListFile,
    [string]$PidFile = ''
)
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = New-Object System.Text.UTF8Encoding($false)

$before = @(Get-Process -Name WINWORD -ErrorAction SilentlyContinue | ForEach-Object { $_.Id })
try {
    $word = New-Object -ComObject Word.Application
} catch {
    Write-Output ('FAIL||Word COM unavailable: ' + $_.Exception.Message)
    exit 2
}
if ($PidFile) {
    $mine = @(Get-Process -Name WINWORD -ErrorAction SilentlyContinue | Where-Object { $before -notcontains $_.Id } | ForEach-Object { $_.Id })
    Set-Content -LiteralPath $PidFile -Value ($mine -join "`n") -Encoding ASCII
}
$missing = [Type]::Missing
try {
    $word.Visible = $false
    $word.DisplayAlerts = 0
    $word.AutomationSecurity = 3   # msoAutomationSecurityForceDisable: never run macros
    foreach ($line in [System.IO.File]::ReadAllLines($ListFile, [System.Text.Encoding]::UTF8)) {
        if (-not $line.Trim()) { continue }
        $parts = $line.Split('|', 2)
        $in = $parts[0]; $out = $parts[1]
        $doc = $null
        try {
            # Open(FileName, ConfirmConversions, ReadOnly, AddToRecentFiles, PasswordDocument, PasswordTemplate,
            #      Revert, WritePasswordDocument, WritePasswordTemplate, Format, Encoding, Visible)
            # A dummy password makes protected files fail fast instead of opening a hidden dialog.
            $doc = $word.Documents.Open($in, $false, $true, $false, 'doc2md-nopw', 'doc2md-nopw', $false, 'doc2md-nopw', 'doc2md-nopw', 0, $missing, $false)
            $doc.SaveAs2($out, 16)    # wdFormatXMLDocument (.docx)
            Write-Output ("OK|$in|$out")
        } catch {
            Write-Output ("FAIL|$in|" + ($_.Exception.Message -replace '[\r\n|]+', ' ').Trim())
        } finally {
            # NB: Windows PowerShell 5.1 rejects Close(0)/Quit(0) on COM (needs [ref]); call them without arguments.
            if ($doc) { try { $doc.Saved = $true; $doc.Close() } catch {} ; [void][Runtime.InteropServices.Marshal]::ReleaseComObject($doc) }
        }
    }
} finally {
    try { $word.Quit() } catch {}
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($word)
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
}
