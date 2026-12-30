# Topic list test: opens a built front end as a user does, goes to a new question, and
# checks that its Topic box (cboTopic) lists every topic in use, by name, and none that
# is turned off.
#
#   tools\Test-TopicList.ps1 -FrontEnd <ExamGenerator.accdb> -Out <folder>
#
# Build the front end with build.ps1 -BackEnd on a data file seed-demo.ps1 filled on this
# computer: the app then signs this Windows account in by itself, as the demo's owner.
# Use only a data file just seeded: nothing is typed or saved here, but opening the app
# runs its own start-up work, which on a data file in use can move a waiting question on
# and send emails. A fresh seed leaves it nothing to move.
# It opens the list and saves a picture of the screen, topic-list.png, in -Out. The
# picture is for people to look at: a session with no screen has none, which is noted
# and is not a failure.
# tools\AccessWatch.ps1 ends the run and fails it if Access shows a dialog of its own or
# hangs. Prints "Topic list: PASS" and exits 0, or says what was wrong and exits 1.
# Needs Microsoft Access (2016+ / Microsoft 365).
param(
    [Parameter(Mandatory = $true)][string]$FrontEnd,
    [Parameter(Mandatory = $true)][string]$Out
)
$ErrorActionPreference = 'Stop'
$FrontEnd = (Resolve-Path -LiteralPath $FrontEnd).Path
New-Item -ItemType Directory -Force -Path $Out | Out-Null
$Out = (Resolve-Path -LiteralPath $Out).Path
. (Join-Path (Split-Path -Parent $MyInvocation.MyCommand.Path) 'AccessWatch.ps1')

# The names of the forms open in Access now, for the waits below and what they report.
function Get-OpenForms {
    $names = @()
    for ($i = 0; $i -lt $acc.Forms.Count; $i++) { $names += [string]$acc.Forms.Item($i).Name }
    return $names
}

# Waits until $test says true, or fails after $seconds, naming the open forms (a message
# of the app's own is the form dlgMessage). A call Access is too busy to answer counts
# as not yet.
function Wait-App([scriptblock]$test, [string]$what, [int]$seconds = 60) {
    $end = (Get-Date).AddSeconds($seconds)
    while ((Get-Date) -lt $end) {
        if ($watch.Killed) { throw "Access was closed while waiting for $what" }
        $ok = $false
        try { $ok = [bool](& $test) } catch { }
        if ($ok) { return }
        Start-Sleep -Milliseconds 250
    }
    $open = ''
    try { $open = (Get-OpenForms) -join ', ' } catch { }
    throw "$what didn't happen in $seconds seconds. Open forms: $open"
}

# Goes to page $key and waits until its form shows. Asked again until it does: the page
# before may still be loading and refuse a call. A message of the app's own that stops it
# is named in the failure (dlgMessage).
function Open-Page([string]$key, [string]$form) {
    Wait-App {
        if ($acc.Forms.Item('frmMain').Controls.Item('sfPage').Form.Name -eq $form) { return $true }
        if ((Get-OpenForms) -notcontains 'dlgMessage') { [void]$acc.Run('NavTo', [ref]$key) }
        Start-Sleep -Milliseconds 750
        return $false
    } "the page $form opening"
}

# A picture of the whole screen, with the list open.
function Save-Screen([string]$path) {
    Add-Type -AssemblyName System.Windows.Forms, System.Drawing
    $b = [System.Windows.Forms.SystemInformation]::VirtualScreen
    $bmp = New-Object System.Drawing.Bitmap $b.Width, $b.Height
    $g = [System.Drawing.Graphics]::FromImage($bmp)
    try {
        $g.CopyFromScreen($b.X, $b.Y, 0, 0, $bmp.Size)
        $bmp.Save($path, [System.Drawing.Imaging.ImageFormat]::Png)
    } finally { $g.Dispose(); $bmp.Dispose() }
}

$acc = New-Object -ComObject Access.Application
$watch = Start-AccessWatch $acc -TimeoutSec 240
$failure = ''
$dialogs = $null
try {
    $acc.AutomationSecurity = 1   # let the app's VBA run
    $acc.Visible = $true
    $acc.OpenCurrentDatabase($FrontEnd)
    # The splash opens frmMain, which signs this account in; then the splash closes.
    Wait-App { $f = Get-OpenForms; ($f -contains 'frmMain') -and ($f -notcontains 'frmSplash') } 'the app opening'
    Open-Page 'qedit' 'pgQuestionEdit'
    # Leaving it untouched, with the focus not in the page, asks and says nothing.
    Open-Page 'dash' 'pgDash'
    Open-Page 'qedit' 'pgQuestionEdit'
    $page = $acc.Forms.Item('frmMain').Controls.Item('sfPage').Form
    $box = $page.Controls.Item('cboTopic')
    if ($box.Locked) { throw 'The Topic box is locked on a new question' }

    # What the list should hold, in order, from the data file itself.
    $db = $acc.CurrentDb()
    $rs = $db.OpenRecordset('SELECT TopicID, TopicName FROM tblTopics WHERE IsActive ORDER BY TopicName')
    $want = @()
    while (-not $rs.EOF) { $want += "$($rs.Fields.Item('TopicID').Value) $($rs.Fields.Item('TopicName').Value)"; $rs.MoveNext() }
    $rs.Close()
    $rs = $db.OpenRecordset('SELECT Count(*) AS n FROM tblTopics WHERE Not IsActive')
    $off = [int]$rs.Fields.Item('n').Value
    $rs.Close()
    if ($want.Count -lt 2 -or $off -lt 1) { throw "The data file has $($want.Count) topics in use and $off turned off, too few to test with; seed it first" }

    $acc.Forms.Item('frmMain').Controls.Item('sfPage').SetFocus()
    $box.SetFocus()
    $have = @()
    for ($i = 0; $i -lt $box.ListCount; $i++) { $have += "$($box.ItemData($i)) $($box.Column(1, $i))" }
    if (($have -join '; ') -ne ($want -join '; ')) {
        throw "The Topic list holds: $($have -join '; '). The topics in use are: $($want -join '; ')"
    }
    $box.Dropdown()
    try {
        Start-Sleep -Milliseconds 700
        Save-Screen (Join-Path $Out 'topic-list.png')
        Write-Host "Picture of the open list: $(Join-Path $Out 'topic-list.png')"
    } catch { Write-Host "No picture of the open list: $($_.Exception.Message)" }
}
catch { $failure = $_.Exception.Message }
finally {
    $page = $null; $box = $null; $rs = $null; $db = $null
    $dialogs = Stop-AccessWatch $watch $acc
}
if ($dialogs) { Write-Host 'FAIL: Access showed the dialog(s) above.' }
if ($failure) { Write-Host "FAIL: $failure" }
if ($dialogs -or $failure) { exit 1 }
Write-Host "Topic list: PASS. A new question's Topic list holds the $($want.Count) topics in use, by name, and none of the $off turned off."
exit 0
