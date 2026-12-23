# Converts an edited PFD / PFMEA / Control Plan workbook to a customer PDF
# using Excel on this PC. Called by server.py; can also be run by hand:
#
#   powershell -ExecutionPolicy Bypass -File export_pdf.ps1 -InFile "C:\path\file.xlsm" -OutFile "C:\path\file.pdf"
#
# Page numbering: every visible sheet is one "page" (PFD = 1, PFMEA = 2,
# CONTROL PLAN = 3, extra Control Plan sheets 4, 5, ...). When a sheet needs
# more than one sheet of paper, its PDF pages are numbered "Page 1 of N",
# "Page 2 of N", ... where N is the sheet's page number.
# Red input cells are printed white, and a merged cell that runs across a page break
# is printed on each page. The uploaded file itself is never changed.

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

# A merged cell (e.g. a PFMEA process name next to its rows) that runs across a page
# break would print its text on one page only. For the PDF, split it at every page
# break and repeat the text, so each page shows the name next to its rows.
function Split-MergesAtBreaks($ws) {
    # Excel only lists every page break (its own and the manual ones) reliably
    # while the sheet is shown in Page Break Preview.
    $rows = @()
    try {
        Invoke-Excel { $ws.Activate(); $ws.Parent.Windows.Item(1).View = 2 }
        $hb = $ws.HPageBreaks
        $cnt = $hb.Count
        for ($i = 1; $i -le $cnt; $i++) { $rows += [int]$hb.Item($i).Location.Row }
    }
    catch { [Console]::Error.WriteLine("page breaks of " + $ws.Name + ": " + $_.Exception.Message) }
    if ($rows.Count -eq 0) { return }
    $ur = $ws.UsedRange
    $lastCol = $ur.Column + $ur.Columns.Count - 1
    foreach ($b in $rows) {
        for ($c = 1; $c -le $lastCol; $c++) {
            $cell = $ws.Cells.Item($b, $c)
            if (-not $cell.MergeCells) { continue }
            $area = $cell.MergeArea
            $top = $area.Row
            $left = $area.Column
            $right = $left + $area.Columns.Count - 1
            if ($top -lt $b) {
                $bottom = $top + $area.Rows.Count - 1
                $f = $area.Cells.Item(1, 1).Formula
                $area.UnMerge()
                $up = $ws.Range($ws.Cells.Item($top, $left), $ws.Cells.Item($b - 1, $right))
                $dn = $ws.Range($ws.Cells.Item($b, $left), $ws.Cells.Item($bottom, $right))
                foreach ($g in @($up, $dn)) {
                    if ($g.Cells.Count -gt 1) { $g.Merge() }
                    $g.VerticalAlignment = -4108      # centre the name on each page
                }
                $dn.Cells.Item(1, 1).Formula = $f
                $e = $up.Borders.Item(9); $e.LineStyle = 1; $e.Weight = 2   # close the cell at the page end
                $e = $dn.Borders.Item(8); $e.LineStyle = 1; $e.Weight = 2
            }
            $c = $right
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

    # Red input cells (from the format file) print white: find cells filled
    # pure red and replace just their fill with "no fill".
    Invoke-Excel {
        $xl.FindFormat.Clear()
        $xl.FindFormat.Interior.Color = 255
        $xl.ReplaceFormat.Clear()
        $xl.ReplaceFormat.Interior.ColorIndex = -4142
    }

    $count = Invoke-Excel { $wb.Worksheets.Count }
    $n = 0
    $sheets = @()
    for ($i = 1; $i -le $count; $i++) {
        $ws = Invoke-Excel { $wb.Worksheets.Item($i) }
        if ($ws.Visible -ne -1) { continue }          # skip hidden sheets (e.g. CP_TEMPLATE)
        if ($xl.WorksheetFunction.CountA($ws.Cells) -eq 0 -and $ws.Shapes.Count -eq 0) { continue }   # skip empty sheets
        # The website protects its sheets (no password) so only the input cells can be typed in.
        # The changes below are for printing only (the file is opened read-only and never saved),
        # so lift the protection in this copy.
        if ($ws.ProtectContents -or $ws.ProtectDrawingObjects) {
            try { Invoke-Excel { $ws.Unprotect() } }
            catch { throw "Sheet '" + $ws.Name + "' is protected with a password. Remove the password (Review > Unprotect Sheet) and try again." }
        }
        $n++
        $sheets += ,$ws
        $title = ""
        try { $title = ($ws.Range("E2").MergeArea.Cells(1, 1).Text + " " + $ws.Range("D2").MergeArea.Cells(1, 1).Text).ToUpper() } catch {}
        [void](Invoke-Excel { $ws.Cells.Replace("", "", 2, 1, $false, $false, $true, $true) })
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
    foreach ($sh in $sheets) { Split-MergesAtBreaks $sh }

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
