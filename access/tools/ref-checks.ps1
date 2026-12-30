# Checks that references come from the shared Reference library, on copies of a data file
# and a Personnel folder that tools\seed-demo.ps1 filled (Invoke-VmTest.ps1's seed and
# seed-docs tests run it). See tools\modRefChecks.bas for the data checks. Then it opens a
# copy of the front end as a user does and opens the pages that show references.
#
#   tools\ref-checks.ps1 -BackEnd <data file> -Personnel <Personnel_be.accdb> -Work <folder>
#   -FrontEnd <file>   the front end built with -BackEnd on that data file; left out, the
#                      pages aren't opened
#
# The Reference library is References_be.accdb in the Personnel file's folder. It writes
# only under -Work (made again each time) and TEMP, but the page checks sign in to the data
# file itself through the front end. Page pictures go to <Work>\screens, for a person to
# look at; a picture that can't be taken doesn't fail the check.
# Exits 0 when every check passed. Requires Microsoft Access.
param(
    [Parameter(Mandatory = $true)][string]$BackEnd,
    [Parameter(Mandatory = $true)][string]$Personnel,
    [Parameter(Mandatory = $true)][string]$Work,
    [string]$FrontEnd = ''
)
$ErrorActionPreference = 'Stop'
$tools = Split-Path -Parent $MyInvocation.MyCommand.Path
$here = Split-Path -Parent $tools
foreach ($f in $BackEnd, $Personnel) { if (-not (Test-Path -LiteralPath $f)) { throw "No file at $f." } }
if (Test-Path -LiteralPath $Work) { Remove-Item -LiteralPath $Work -Recurse -Force }
New-Item -ItemType Directory -Force -Path (Join-Path $Work 'data') | Out-Null
$Work = (Resolve-Path -LiteralPath $Work).Path

$be = Join-Path $Work 'data\ExamGen_BE.accdb'
Copy-Item -LiteralPath $BackEnd -Destination $be
Copy-Item -LiteralPath (Split-Path -Parent (Resolve-Path -LiteralPath $Personnel).Path) -Destination (Join-Path $Work 'Personnel') -Recurse
$people = Join-Path $Work ('Personnel\' + (Split-Path -Leaf $Personnel))
$lib = Join-Path $Work 'Personnel\References_be.accdb'
if (-not (Test-Path -LiteralPath $lib)) { Write-Host 'FAIL  the seed made no References_be.accdb beside the Personnel file'; exit 1 }
$away = Join-Path $Work 'Personnel\References_away.accdb'
Move-Item -LiteralPath $lib -Destination $away

. (Join-Path $tools 'VbaLineNumbers.ps1')
. (Join-Path $tools 'AccessWatch.ps1')

# ---- The data checks: the app's modules and modRefChecks in a throwaway database ----
$scratch = Join-Path $env:TEMP ('ExamGen_refs_' + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Force $scratch | Out-Null
$acc = $null; $watch = $null; $dialogs = $null; $passed = $false
try {
    $acc = New-Object -ComObject Access.Application
    $watch = Start-AccessWatch $acc -TimeoutSec 900
    $acc.Visible = $false
    $acc.AutomationSecurity = 1
    $acc.NewCurrentDatabase((Join-Path $scratch 'checks.accdb'))
    $files = @(Get-ChildItem (Join-Path $here 'kit\modules') -Filter *.bas) +
             @(Get-Item (Join-Path $here 'kit\adapters\modTextMeasure.bas')) +
             @(Get-ChildItem (Join-Path $here 'src\modules') -Filter *.bas) +
             @(Get-Item (Join-Path $here 'src\themes\light\modTheme.bas')) +
             @(Get-Item (Join-Path $tools 'modRefChecks.bas'))
    foreach ($f in $files) {
        $tmp = Join-Path $scratch ('m_' + $f.Name)
        $text = [IO.File]::ReadAllText($f.FullName) -replace "`r?`n", "`r`n"
        if ($text -match '[^\x00-\x7F]') { throw "$($f.Name) has a character outside ASCII; write it with ChrW() instead." }
        [IO.File]::WriteAllText($tmp, (Add-VbaLineNumbers $text), [Text.Encoding]::ASCII)
        $acc.LoadFromText(5, $f.BaseName, $tmp)
        Remove-Item $tmp
    }
    $bad = Test-AccessCompiles $acc $watch
    if ($bad) { throw "Compile error: $bad" }
    $a1 = [string]$be; $a2 = [string]$people; $a3 = [string]$away; $a4 = [string]$Work
    $result = [string]$acc.Run('RefChecksRun', [ref]$a1, [ref]$a2, [ref]$a3, [ref]$a4)
    $result -split "`r?`n" | Where-Object { $_ } | ForEach-Object { Write-Host $_ }
    $passed = $result -cmatch '(?m)^Reference library checks: PASS'
}
catch {
    if (-not ($watch -and $watch.Killed)) { Write-Host "FAIL  stopped: $($_.Exception.Message)" }
}
finally {
    if ($watch) { $dialogs = Stop-AccessWatch $watch $acc }
    elseif ($acc) { try { $acc.Quit() } catch { } }
    Remove-Item $scratch -Recurse -Force -ErrorAction SilentlyContinue
}
if ($dialogs) { $dialogs | ForEach-Object { Write-Host "FAIL  Access showed: $_" } }
if ($dialogs -or -not $passed) { exit 1 }
if (-not $FrontEnd) { exit 0 }

# ---- The pages: a copy of the front end, opened and signed in to as a user does ----
$fe = Join-Path $Work 'ExamGenerator.accdb'
Copy-Item -LiteralPath $FrontEnd -Destination $fe
$screens = Join-Path $Work 'screens'
New-Item -ItemType Directory -Force $screens | Out-Null
$script:pageFails = 0

function Test-Page([bool]$ok, [string]$what) {
    if ($ok) { Write-Host "ok    $what" } else { Write-Host "FAIL  $what"; $script:pageFails++ }
}
# Wait until $test gives true: a page is swapped by a form's timer, after the call returns.
function Wait-For([scriptblock]$test, [int]$seconds = 60) {
    $until = (Get-Date).AddSeconds($seconds)
    do {
        try { if (& $test) { return $true } } catch { }
        if ($script:watch.Killed) { return $false }
        Start-Sleep -Milliseconds 400
    } while ((Get-Date) -lt $until)
    return $false
}
function Test-FormOpen([string]$name) { return ($script:acc.SysCmd(10, 2, $name) -ne 0) }   # acSysCmdGetObjectState, acForm
# A form's own public procedure: late bound, as PowerShell doesn't list it.
function Invoke-FormMethod($form, [string]$name, [object[]]$values) {
    [void][System.__ComObject].InvokeMember($name, [Reflection.BindingFlags]::InvokeMethod, $null, $form, $values)
}
function Save-Screen([string]$name) {
    try {
        Add-Type -AssemblyName System.Windows.Forms, System.Drawing
        Start-Sleep -Milliseconds 700
        $b = [System.Windows.Forms.Screen]::PrimaryScreen.Bounds
        $bmp = New-Object System.Drawing.Bitmap $b.Width, $b.Height
        $g = [System.Drawing.Graphics]::FromImage($bmp)
        $g.CopyFromScreen($b.Location, [System.Drawing.Point]::Empty, $b.Size)
        $bmp.Save((Join-Path $screens "$name.png"), [System.Drawing.Imaging.ImageFormat]::Png)
        $g.Dispose(); $bmp.Dispose()
    } catch { Write-Host "note  no picture of $name ($($_.Exception.Message))" }
}

$script:acc = $null; $script:watch = $null; $dialogs = $null; $at = 'opening the front end'
try {
    $script:acc = New-Object -ComObject Access.Application
    $script:watch = Start-AccessWatch $script:acc -TimeoutSec 420
    $acc = $script:acc
    $acc.Visible = $true
    $acc.AutomationSecurity = 1
    $acc.OpenCurrentDatabase($fe)
    $up = Wait-For { (Test-FormOpen 'frmMain') -and ([string]$acc.Run('ShellPageKey') -eq 'dash') } 120
    Test-Page $up 'the app opens and signs in'
    if (-not $up) { throw 'the app did not reach its Dashboard' }
    $errs = [int]$acc.DCount('*', 'error_log')
    $main = $acc.Forms.Item('frmMain')

    $at = 'the sidebar'
    $nav = $main.Controls.Item('nb_reflib')
    Test-Page ($nav.Visible -and $main.Controls.Item('nt_reflib').Caption -eq 'Reference library') 'the sidebar has Reference library'
    # No two sidebar items overlap, in a window of any height the app allows.
    $items = @(foreach ($c in $main.Controls) { if ($c.Name -like 'nb_*' -and $c.Visible) { [pscustomobject]@{ Name = $c.Name; Top = [int]$c.Top; End = [int]$c.Top + [int]$c.Height } } }) | Sort-Object Top
    $over = @(for ($i = 1; $i -lt $items.Count; $i++) { if ($items[$i].Top -lt $items[$i - 1].End) { "$($items[$i - 1].Name) and $($items[$i].Name)" } })
    Test-Page ($items.Count -ge 13 -and $over.Count -eq 0) "its $($items.Count) items don't overlap $($over -join ', ')"

    $at = 'the References tab'
    $key = 'questions'
    [void]$acc.Run('ShellGo', [ref]$key)
    Test-Page (Wait-For { [string]$acc.Run('ShellPageKey') -eq 'questions' }) 'the Question bank opens'
    $page = $main.Controls.Item('sfPage').Form
    Invoke-FormMethod $page 'TabPick' @('r')
    $rows = $page.Controls.Item('sfRefs').Form.RecordsetClone
    if (-not $rows.EOF) { $rows.MoveLast() }
    Test-Page ($rows.RecordCount -eq 7) "its References tab lists the library's 7 publications ($($rows.RecordCount))"
    Test-Page ([bool]$page.Controls.Item('sfRefs').Visible -and $page.Controls.Item('lblRListHdr').Caption -eq 'References') 'and says the library is connected'
    Test-Page (([string]$page.Controls.Item('lblRefTitle').Caption).Length -gt 0) "and shows one: $($page.Controls.Item('lblRefTitle').Caption)"
    Save-Screen '1-references-tab'

    $at = 'the Reference library'
    $expr = 'OpenReferenceLibrary()'
    [void]$acc.Run('ShellRunLater', [ref]$main, [ref]$expr)       # what the sidebar's item runs, without waiting for the window
    $open = Wait-For { Test-FormOpen 'dlgReferences' }
    Test-Page $open 'Reference library in the sidebar opens the shared library'
    if ($open) {
        Save-Screen '2-reference-library'
        $acc.DoCmd.Close(2, 'dlgReferences', 2)
        Test-Page (Wait-For { -not (Test-FormOpen 'dlgReferences') }) 'and it closes'
    }

    $at = 'the question editor'
    $key = 'qedit'
    [void]$acc.Run('ShellGo', [ref]$key)
    Test-Page (Wait-For { [string]$acc.Run('ShellPageKey') -eq 'qedit' }) 'the question editor opens'
    $m = [Type]::Missing
    $acc.DoCmd.OpenForm('dlgCite', 0, $m, $m, -1, 0, 'mode=cite')
    $ok = Wait-For { Test-FormOpen 'dlgCite' }
    Test-Page $ok 'Cite a reference opens'
    if ($ok) {
        $cite = $acc.Forms.Item('dlgCite')
        Test-Page ([bool]$cite.Controls.Item('btnAddLib').Visible -and ([string]$cite.Controls.Item('txtRef').Tag) -like '*kit_reference*') 'and lists the shared library'
        Save-Screen '3-cite-a-reference'
        $acc.DoCmd.Close(2, 'dlgCite', 2)
    }
    $at = 'the end'
    $new = [int]$acc.DCount('*', 'error_log') - $errs
    $last = ''
    if ($new -gt 0) { $id = [int]$acc.DMax('id', 'error_log'); $last = "$($acc.DLookup('source', 'error_log', "id=$id")): $($acc.DLookup('description', 'error_log', "id=$id"))" }
    Test-Page ($new -eq 0) "nothing went into the error log $last"
}
catch {
    $script:pageFails++
    if (-not ($script:watch -and $script:watch.Killed)) { Write-Host "FAIL  stopped at ${at}: $($_.Exception.Message)" }
    else { Write-Host "FAIL  Access was stopped at $at" }
}
finally {
    $nav = $null; $page = $null; $rows = $null; $main = $null; $cite = $null; $items = $null; $c = $null
    if ($script:watch) { $dialogs = Stop-AccessWatch $script:watch $script:acc }
    elseif ($script:acc) { try { $script:acc.Quit() } catch { } }
}
if ($dialogs) { $dialogs | ForEach-Object { Write-Host "FAIL  Access showed: $_" } }
if ($dialogs -or $script:pageFails -gt 0) { Write-Host 'Reference pages: FAIL'; exit 1 }
Write-Host 'Reference pages: PASS'
exit 0
