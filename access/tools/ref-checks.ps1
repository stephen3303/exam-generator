# Checks that references come from the shared Reference library, on copies of a data file
# and a Personnel folder that tools\seed-demo.ps1 filled (Invoke-VmTest.ps1's seed and
# seed-docs tests run it). See tools\modRefChecks.bas for the data checks. Then it opens a
# copy of the front end as a user does and opens the pages that show references
# (tools\modRefPages.bas).
#
#   tools\ref-checks.ps1 -BackEnd <data file> -Personnel <Personnel_be.accdb> -Work <folder>
#   -FrontEnd <file>   the front end built with -BackEnd on that data file; left out, the
#                      pages aren't opened
#
# The Reference library is References_be.accdb in the Personnel file's folder. It writes
# only under -Work (made again each time) and TEMP, but the page checks sign in to the data
# file itself through the front end, and for a moment link a document to a publication in the
# library beside the Personnel file (its history keeps a Fingerprint row). Page pictures go to
# <Work>\screens, for a person to look at; a picture that can't be taken doesn't fail the check.
# The pages are opened even when a data check failed, so one run tells everything.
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

# Every line that fails is said again at the end, as only a run's last lines are easy to see.
$script:failed = @()
function Write-Result([string]$line) {
    Write-Host $line
    if ($line -cmatch '^FAIL |: FAIL, stopped') { $script:failed += $line }
}
function Exit-Checks {
    if (-not $script:failed.Count) { exit 0 }
    Write-Host "What failed, again ($($script:failed.Count)):"
    $script:failed | ForEach-Object { Write-Host $_ }
    exit 1
}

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
    $result -split "`r?`n" | Where-Object { $_ } | ForEach-Object { Write-Result $_ }
    $passed = $result -cmatch '(?m)^Reference library checks: PASS'
}
catch {
    if (-not ($watch -and $watch.Killed)) { Write-Result "FAIL  stopped: $($_.Exception.Message)" }
}
finally {
    if ($watch) { $dialogs = Stop-AccessWatch $watch $acc }
    elseif ($acc) { try { $acc.Quit() } catch { } }
    Remove-Item $scratch -Recurse -Force -ErrorAction SilentlyContinue
}
if ($dialogs) { $dialogs | ForEach-Object { Write-Result "FAIL  Access showed: $_" } }
if (-not $passed -and -not $script:failed.Count) { Write-Result 'FAIL  the data checks did not finish' }
if (-not $FrontEnd) { Exit-Checks }

# ---- The pages: a copy of the front end, opened and signed in to as a user does ----
$fe = Join-Path $Work 'ExamGenerator.accdb'
Copy-Item -LiteralPath $FrontEnd -Destination $fe
$screens = Join-Path $Work 'screens'
New-Item -ItemType Directory -Force $screens | Out-Null
$before = $script:failed.Count

function Test-Page([bool]$ok, [string]$what) { Write-Result ($(if ($ok) { 'ok    ' } else { 'FAIL  ' }) + $what) }
# One step in the app, by modRefPages: prints its ok and FAIL lines.
function Invoke-Page([string]$step) {
    $script:at = $step
    ([string]$script:acc.Run('RefPageDo', [ref]$step)) -split "`r?`n" | Where-Object { $_ } | ForEach-Object { Write-Result $_ }
}
# Waits until modRefPages says $state is so, and says what was so instead when it isn't in
# time. A call that fails counts as not yet: Access may be busy.
function Wait-Page([string]$state, [string]$what, [int]$seconds = 60) {
    $script:at = $what
    $until = (Get-Date).AddSeconds($seconds)
    do {
        try { $is = [string]$script:acc.Run('RefPageIs', [ref]$state) } catch { $is = $_.Exception.Message }
        if ($is -eq 'yes') { Test-Page $true $what; return }
        if ($script:watch.Killed) { throw 'Access was stopped' }
        Start-Sleep -Milliseconds 400
    } while ((Get-Date) -lt $until)
    throw "it didn't happen in $seconds seconds: $is"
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

$script:acc = $null; $script:watch = $null; $dialogs = $null; $script:at = 'opening the front end'
$tmp = Join-Path $env:TEMP ('modRefPages_' + [guid]::NewGuid().ToString('N') + '.bas')
try {
    $script:acc = New-Object -ComObject Access.Application
    $script:watch = Start-AccessWatch $script:acc -TimeoutSec 420
    $acc = $script:acc
    $acc.Visible = $true
    $acc.AutomationSecurity = 1
    $acc.OpenCurrentDatabase($fe)
    $text = [IO.File]::ReadAllText((Join-Path $tools 'modRefPages.bas')) -replace "`r?`n", "`r`n"
    [IO.File]::WriteAllText($tmp, $text, [Text.Encoding]::ASCII)
    $acc.LoadFromText(5, 'modRefPages', $tmp)
    $bad = Test-AccessCompiles $acc $script:watch
    if ($bad) { throw "Compile error: $bad" }

    # The app's start-up macro does nothing when a script opens Access (TrustStartup), so
    # open the splash as it would: that opens frmMain, which signs this account in.
    $acc.DoCmd.OpenForm('frmSplash')
    Wait-Page 'start' 'the app opens and signs in' 120
    Invoke-Page 'started'
    Invoke-Page 'sidebar'

    Invoke-Page 'go questions'
    Wait-Page 'questions' 'the Question bank opens'
    Invoke-Page 'references tab'
    Save-Screen '1-references-tab'

    Invoke-Page 'link document'
    Invoke-Page 'open library'
    Wait-Page 'library' 'Reference library in the sidebar opens the shared library'
    Wait-Page 'fingerprints made' 'it finishes the missing fingerprints by itself'
    Invoke-Page 'fingerprints'
    Save-Screen '2-reference-library'
    Invoke-Page 'close library'
    Wait-Page 'library closed' 'and it closes'
    Invoke-Page 'unlink document'

    Invoke-Page 'go qedit'
    Wait-Page 'qedit' 'the question editor opens'
    Invoke-Page 'open cite'
    Wait-Page 'cite' 'Cite a reference opens'
    Save-Screen '3-cite-a-reference'
    Invoke-Page 'cite'
    Invoke-Page 'errors'
}
catch {
    if (-not ($script:watch -and $script:watch.Killed)) { Write-Result "FAIL  stopped at ${script:at}: $($_.Exception.Message)" }
    else { Write-Result "FAIL  Access was stopped at $($script:at)" }
}
finally {
    Remove-Item $tmp -ErrorAction SilentlyContinue
    if ($script:watch) { $dialogs = Stop-AccessWatch $script:watch $script:acc }
    elseif ($script:acc) { try { $script:acc.Quit() } catch { } }
}
if ($dialogs) { $dialogs | ForEach-Object { Write-Result "FAIL  Access showed: $_" } }
Write-Host "Reference pages: $(if ($script:failed.Count -gt $before) { 'FAIL' } else { 'PASS' })"
Exit-Checks
