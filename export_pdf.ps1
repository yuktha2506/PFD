# Converts an edited PFD / PFMEA / Control Plan workbook to a customer PDF
# using Excel on this PC. Called by server.py; can also be run by hand:
#
#   powershell -ExecutionPolicy Bypass -File export_pdf.ps1 -InFile "C:\path\file.xlsm" -OutFile "C:\path\file.pdf"
#
# Page numbering: every visible sheet is one "page" (PFD = 1, PFMEA = 2,
# CONTROL PLAN = 3, extra Control Plan sheets 4, 5, ...). When a sheet needs
# more than one sheet of paper, its PDF pages are numbered "Page 1 of N",
# "Page 2 of N", ... where N is the sheet's page number.
# The uploaded file itself is never changed.

param(
    [Parameter(Mandatory = $true)][string]$InFile,
    [Parameter(Mandatory = $true)][string]$OutFile,
    [string]$PidFile = "",
    # When given, each sheet is saved as its own PDF in this folder (01.pdf, 02.pdf, ...)
    # for server.py to join. Needed because Excel ignores "different first page"
    # when it exports several sheets in one go.
    [string]$PartsDir = ""
)
$ErrorActionPreference = "Stop"

# Excel answers "busy" while it is still loading or calculating; wait and retry.
function Invoke-Excel([scriptblock]$Action) {
    for ($try = 1; ; $try++) {
        try { return & $Action }
        catch {
            $busy = $_.Exception.Message -match "0x800AC472|0x8001010A|RPC_E_CALL_REJECTED"
            if (-not $busy -or $try -ge 60) { throw }
            Start-Sleep -Milliseconds 500
        }
    }
}

$code = 'using System; using System.Runtime.InteropServices; public class XlPid { [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr h, out uint p); }'
Add-Type -TypeDefinition $code

$xl = $null
$wb = $null
$xlPid = [uint32]0
$failed = $false
try {
    $xl = New-Object -ComObject Excel.Application
    [void][XlPid]::GetWindowThreadProcessId([IntPtr]$xl.Hwnd, [ref]$xlPid)
    if ($PidFile) { Set-Content -Path $PidFile -Value $xlPid }   # lets server.py stop this Excel if it hangs
    $xl.Visible = $false
    $xl.DisplayAlerts = $false
    $xl.AutomationSecurity = 3          # msoAutomationSecurityForceDisable: never run the file's macros
    $wb = Invoke-Excel { $xl.Workbooks.Open($InFile, 0, $true) }   # no link updates, read-only

    $count = Invoke-Excel { $wb.Worksheets.Count }
    $n = 0
    $sheets = @()
    for ($i = 1; $i -le $count; $i++) {
        $ws = Invoke-Excel { $wb.Worksheets.Item($i) }
        if ($ws.Visible -ne -1) { continue }          # skip hidden sheets (e.g. CP_TEMPLATE)
        if ($xl.WorksheetFunction.CountA($ws.Cells) -eq 0 -and $ws.Shapes.Count -eq 0) { continue }   # skip empty sheets
        $n++
        $sheets += ,$ws
        $title = ""
        try { $title = ($ws.Range("E2").MergeArea.Cells(1, 1).Text + " " + $ws.Range("D2").MergeArea.Cells(1, 1).Text).ToUpper() } catch {}
        $ps = $ws.PageSetup
        Invoke-Excel {
            $ps.FirstPageNumber = 1
            $ps.LeftHeader = ""
            $ps.CenterHeader = ""
            $ps.RightHeader = "Page &P of $n"
        }
        if ($title -match "CONTROL PLAN") {
            # The Control Plan shows its page number in cell P1 on its first page.
            Invoke-Excel {
                $ws.Range("P1").Value2 = "Page : 1 of $n"
                $ps.DifferentFirstPageHeaderFooter = $true
                $ps.FirstPage.RightHeader.Text = ""
            }
        }
    }
    if ($n -eq 0) { throw "The workbook has no visible sheets." }

    if ($PartsDir) {
        for ($k = 0; $k -lt $sheets.Count; $k++) {
            $part = Join-Path $PartsDir ("{0:D2}.pdf" -f ($k + 1))
            $sh = $sheets[$k]
            Invoke-Excel { $sh.ExportAsFixedFormat(0, $part, 0, $true, $false) }
        }
    }
    else {
        # One PDF with every visible sheet, in tab order, using each sheet's print area.
        Invoke-Excel { $wb.ExportAsFixedFormat(0, $OutFile, 0, $true, $false) }
    }
    Write-Output "OK $n sheets"
}
catch {
    [Console]::Error.WriteLine("line " + $_.InvocationInfo.ScriptLineNumber + ": " + $_.Exception.Message)
    $failed = $true
}
finally {
    if ($wb) { try { $wb.Close($false) } catch {} }
    if ($xl) { try { $xl.Quit() } catch {} }
    $ps = $null; $ws = $null; $sh = $null; $sheets = $null; $wb = $null; $xl = $null
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    # Make sure the hidden Excel started above is gone (only that one).
    if ($xlPid -gt 0) {
        $p = Get-Process -Id $xlPid -ErrorAction SilentlyContinue
        if ($p -and -not $p.WaitForExit(5000)) { Stop-Process -Id $xlPid -Force -ErrorAction SilentlyContinue }
    }
}
if ($failed) { exit 1 }
