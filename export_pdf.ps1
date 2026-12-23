# Converts an edited PFD / PFMEA / Control Plan workbook to a customer PDF
# using Excel on this PC. Called by server.py; can also be run by hand:
#
#   powershell -ExecutionPolicy Bypass -File export_pdf.ps1 -InFile "C:\path\file.xlsm" -OutFile "C:\path\file.pdf"
#
# The sheets form three documents: the PFD, the PFMEA and the Control Plan (every
# CONTROL PLAN sheet). Each document numbers its own pages "Page 1 of N", "Page 2 of N", ...
# (N = that document's number of pages); the Control Plan shows it in cell P1.
# Every sheet prints on its format's paper (A3 or A4), fitted to the page width, so nothing
# is cut off at the side; a long sheet continues on more pages. On the PFD and the Control
# Plan a page never starts in the middle of a process step: the break moves up to the step.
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
# With -PartsDir, parts.txt lists each part as "01.pdf|group|sheet name"; group is pfd, pfmea,
# cp or other (a sheet that is none of the three).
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

# Does a step (a merged cell in column B over several rows) start in rows $r1..$r2?
function Test-StepStart($ws, $r1, $r2) {
    for ($r = $r1; $r -le $r2; $r++) {
        $m = $ws.Cells.Item($r, 2).MergeArea
        if ($m.Rows.Count -gt 1 -and [int]$m.Row -eq $r) { return $true }
    }
    return $false
}

# A page break inside a process step (a merged cell in column B, e.g. the step number running
# over the step's rows) moves up to the first row of that step, if the step fits on a page.
function Keep-StepsTogether($ws) {
    for ($round = 0; $round -lt 200; $round++) {
        $moved = $false
        try {
            Invoke-Excel { $ws.Activate(); $ws.Parent.Windows.Item(1).View = 2 }
            $hb = $ws.HPageBreaks
            $prev = 1
            for ($i = 1; $i -le $hb.Count; $i++) {
                $b = [int]$hb.Item($i).Location.Row
                $area = $ws.Cells.Item($b, 2).MergeArea
                $top = [int]$area.Row
                # only when another step starts on this page above it (else the step is longer than
                # the room left after the title block, and moving the break would leave a near-empty page)
                if ($area.Rows.Count -gt 1 -and $top -lt $b -and $top -gt $prev -and (Test-StepStart $ws $prev ($top - 1))) {
                    [void]$ws.HPageBreaks.Add($ws.Cells.Item($top, 1))
                    $moved = $true
                    break
                }
                $prev = $b
            }
        }
        catch { [Console]::Error.WriteLine("page breaks of " + $ws.Name + ": " + $_.Exception.Message); return }
        if (-not $moved) { return }
    }
}

# Number of sheets of paper the sheet prints on.
function Get-PageCount($ws) {
    try {
        Invoke-Excel { $ws.Activate(); $ws.Parent.Windows.Item(1).View = 2 }
        return [int]$ws.HPageBreaks.Count + 1
    }
    catch { return 1 }
}

# Which document a sheet belongs to: from its title (D2 / E2) or its name.
function Get-Group($ws, $title) {
    $t = ($title + " " + $ws.Name).ToUpper()
    if ($t -match "CONTROL PLAN") { return "cp" }
    if ($t -match "FMEA|FAILURE MODE") { return "pfmea" }
    if ($t -match "PROCESS FLOW|PFD") { return "pfd" }
    return "other"
}

$code = 'using System; using System.Runtime.InteropServices; public class XlPid { [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr h, out uint p); }'
Add-Type -TypeDefinition $code

$xl = $null
$wb = $null
$xlPid = [uint32]0
$failed = $false
try {
    try { $xl = New-Object -ComObject Excel.Application }
    catch {
        # The name "Excel.Application" is not registered for this process (e.g. a 32-bit process with
        # 64-bit Office): try Excel's class id directly before giving up.
        try { $xl = [Activator]::CreateInstance([Type]::GetTypeFromCLSID([Guid]"00024500-0000-0000-C000-000000000046")) }
        catch {
            $bits = if ([Environment]::Is64BitProcess) { "64" } else { "32" }
            throw ("Excel could not be started by this server (" + $_.Exception.Message.Split([char]10)[0].Trim() + "). " +
                "Account: " + [Environment]::UserDomainName + "\" + [Environment]::UserName + ", " + $bits + "-bit PowerShell. " +
                "Desktop Excel must be installed on the server PC and started once by this account; " +
                "see 'Running under IIS' in server.py.")
        }
    }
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
    $groups = @()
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
        $groups += Get-Group $ws $title
        [void](Invoke-Excel { $ws.Cells.Replace("", "", 2, 1, $false, $false, $true, $true) })
        # Paper: the format's A3 / A4 (anything else becomes A4), the whole width on the page.
        $ps = $ws.PageSetup
        Invoke-Excel {
            if ($ps.PaperSize -ne 8 -and $ps.PaperSize -ne 9) { $ps.PaperSize = 9 }
            $ps.Zoom = $false
            $ps.FitToPagesWide = 1
            $ps.FitToPagesTall = $false
        }
    }
    if ($n -eq 0) { throw "The workbook has no visible sheets." }
    for ($k = 0; $k -lt $sheets.Count; $k++) {
        if ($groups[$k] -eq "pfd" -or $groups[$k] -eq "cp") { Keep-StepsTogether $sheets[$k] }
    }
    foreach ($sh in $sheets) { Split-MergesAtBreaks $sh }

    # Page numbers, counted per document (PFD, PFMEA, Control Plan).
    $pages = @(); foreach ($sh in $sheets) { $pages += Get-PageCount $sh }
    $total = @{}
    for ($k = 0; $k -lt $sheets.Count; $k++) { $total[$groups[$k]] = [int]$total[$groups[$k]] + $pages[$k] }
    $done = @{}
    for ($k = 0; $k -lt $sheets.Count; $k++) {
        $g = $groups[$k]; $sh = $sheets[$k]; $ps = $sh.PageSetup
        $first = [int]$done[$g] + 1
        $all = $total[$g]
        $done[$g] = [int]$done[$g] + $pages[$k]
        Invoke-Excel {
            $ps.FirstPageNumber = $first
            $ps.LeftHeader = ""
            $ps.CenterHeader = ""
            $ps.RightHeader = "Page &P of $all"
        }
        if ($g -eq "cp") {
            # The Control Plan shows its page number in cell P1 on its first page.
            Invoke-Excel {
                $sh.Range("P1").Value2 = "Page : $first of $all"
                $ps.DifferentFirstPageHeaderFooter = $true
                $ps.FirstPage.RightHeader.Text = ""
            }
        }
    }

    if ($PartsDir) {
        $list = @()
        for ($k = 0; $k -lt $sheets.Count; $k++) {
            $file = "{0:D2}.pdf" -f ($k + 1)
            $part = Join-Path $PartsDir $file
            $sh = $sheets[$k]
            Invoke-Excel { $sh.ExportAsFixedFormat(0, $part, 0, $true, $false) }
            $list += $file + "|" + $groups[$k] + "|" + $sh.Name
        }
        Set-Content -Path (Join-Path $PartsDir "parts.txt") -Value $list -Encoding UTF8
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
