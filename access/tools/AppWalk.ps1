# The functions the tests that walk through the app share (Test-EmptyStart.ps1 and
# Test-Upgrade.ps1): they use the app's own pages by modWalk.bas, which Add-Walk loads
# into a copy of the front end. What a person couldn't use is refused there too.
#
# Dot-source it at the top of the test. The test sets, before it calls them:
#   $tools      this folder             $screens   where pictures go
#   $acc        the Access that has the front end open
#   $watch      its watch (AccessWatch.ps1)
# and reads $script:fails, how many checks have failed. $script:at says where it is.

$script:fails = 0
$script:failed = @()
$script:shots = 0
$script:at = ''
$script:how = 0                 # how buttons are pressed (modWalk.m_how): in windows of the app
$script:pageHow = 0             # and on pages
function Test-That([bool]$ok, [string]$what) {
    if ($ok) { Write-Host "ok    $what" } else { Write-Host "FAIL  $what"; $script:fails++; $script:failed += "FAIL  $what" }
}
# Say every failed check again at the end: only a run's last lines are easy to see.
function Write-Failed {
    if ($script:failed.Count) { Write-Host "What failed, again ($($script:failed.Count)):"; $script:failed | ForEach-Object { Write-Host $_ } }
}
function Write-Step([string]$what) { $script:at = $what; Write-Host "-- $what" }

# ---------------------------------------------------------------------------
# The app (modWalk.bas)
# ---------------------------------------------------------------------------

# What the app's function $name returns, as text; asked again while Access is too busy to answer.
function Read-App([string]$name, [object[]]$with = @()) {
    for ($try = 1; ; $try++) {
        try {
            $a = @($with) + @($null, $null, $null)
            $p = $a[0]; $q = $a[1]; $r = $a[2]
            # What comes from a cmdlet (Join-Path, Where-Object) is wrapped in an object that Access
            # refuses (type mismatch): pass the text or the number itself.
            if ($p -is [int]) { $p = 0 + $p }
            if ($q -is [int]) { $q = 0 + $q }
            if ($r -is [int]) { $r = 0 + $r }
            if ($p -is [string]) { $p = [string]::Concat($p, '') }
            if ($q -is [string]) { $q = [string]::Concat($q, '') }
            if ($r -is [string]) { $r = [string]::Concat($r, '') }
            switch ($with.Count) {
                0 { return [string]$acc.Run($name) }
                1 { return [string]$acc.Run($name, [ref]$p) }
                2 { return [string]$acc.Run($name, [ref]$p, [ref]$q) }
                3 { return [string]$acc.Run($name, [ref]$p, [ref]$q, [ref]$r) }
            }
        } catch { if ($try -ge 20 -or $watch.Killed) { throw }; Start-Sleep -Milliseconds 300 }
    }
}
# The same for a function that returns "" when it is done; stops the test otherwise.
function Invoke-App([string]$name, [object[]]$with) {
    $said = Read-App $name $with
    if ($said) { throw $said }
}
function Get-Shown([string]$where, [string]$name, [string]$prop = 'Value') { return Read-App 'WalkRead' @($where, $name, $prop) }
function Test-Open([string]$form) { return [bool]$acc.Run('IsFormOpen', [ref]$form) }
function Get-Count([string]$table, [string]$where = '') {
    if ($where) { return [int]$acc.DCount('*', $table, $where) } else { return [int]$acc.DCount('*', $table) }
}
function Get-Value([string]$what, [string]$table, [string]$where) { return [string]$acc.DLookup($what, $table, $where) }

# Wait until $test gives true. A test that fails counts as not yet. The app saying
# something nobody expects here ends the wait at once: it is what went wrong.
function Wait-That([scriptblock]$test, [string]$what, [int]$seconds = 45, [switch]$MessageOk) {
    $until = (Get-Date).AddSeconds($seconds)
    $last = ''; $says = ''
    do {
        try { if (& $test) { Test-That $true $what; return } } catch { $last = $_.Exception.Message }
        if ($watch.Killed) { throw "Access was stopped while waiting: $what" }
        if (-not $MessageOk) {
            try { $says = Read-App 'WalkMessage' } catch { }
            if ($says -like 'couldn''t read*') { $says = '' }       # it was just closing
            if ($says) { break }
        }
        Start-Sleep -Milliseconds 300
    } while ((Get-Date) -lt $until)
    $page = ''; $state = ''
    try { $page = Read-App 'WalkPage' } catch { $page = $_.Exception.Message }
    try { $state = Read-App 'WalkState' } catch { }
    Save-Screen 'stopped'
    if ($says) { throw "instead of ""$what"", the app says: $says (page: $page. $state)" }
    throw "not so in $seconds seconds: $what. Page: $page. $state Last error: $last"
}

# Press a button once. Windows of the app take presses the way the first one did ($how),
# pages the way that last worked there ($pageHow).
function Push-Button([string]$where, [string]$name) {
    Invoke-App 'WalkHow' @($(if ($where -like 'dlg*') { $script:how } else { $script:pageHow }))
    Invoke-App 'WalkClick' @($where, $name)
    Start-Sleep -Milliseconds 250
}
# Press a button on a page until $test gives true: when nothing comes of it, again in another
# way (the space bar; a switch's own function). Only for buttons that may be pressed twice.
# Whoever calls checks what came of it, and says so when it is nothing.
function Push-Until([string]$where, [string]$name, [scriptblock]$test) {
    $first = $script:pageHow
    foreach ($way in @($first) + @(0, 1, 2 | Where-Object { $_ -ne $first })) {
        if ($way -ne $first) { Write-Host "note  $name didn't take the press, trying another way ($way). $(Read-App 'WalkState')" }
        Invoke-App 'WalkHow' @($way)
        Invoke-App 'WalkClick' @($where, $name)
        $until = (Get-Date).AddSeconds(8)
        do {
            Start-Sleep -Milliseconds 250
            try {
                if (& $test) { if ($way -ne 2) { $script:pageHow = $way }; return }
                if (Read-App 'WalkMessage') { return }
            } catch { if ($watch.Killed) { throw } }
        } while ((Get-Date) -lt $until)
    }
}
$asks = { (Read-App 'WalkPrompt') -or (Read-App 'WalkMessage') }        # a question or message shows
function Set-Box([string]$where, [string]$name, [string]$text) { Invoke-App 'WalkType' @($where, $name, $text) }
function Select-Pick([string]$where, [string]$name, [string]$text) { Invoke-App 'WalkPick' @($where, $name, $text) }
function Select-Row([string]$where, [string]$sf, [int]$id) { Invoke-App 'WalkRow' @($where, $sf, $id) }
function Select-Tab([int]$n) { Invoke-App 'WalkTab' @('page', 'tabQ', $n) }

# Go to a page by its sidebar item.
function Open-Page([string]$key, [string]$form) {
    Push-Button 'shell' "nb_$key"
    Wait-That { (Read-App 'WalkPage') -eq $form } "the page $form opens"
    Start-Sleep -Milliseconds 400           # its own start-up timer
}
# Wait for the app's message, check that it is like $like and press its button $answer.
function Send-Answer([string]$like, [string]$answer) {
    Wait-That { [bool](Read-App 'WalkMessage') } "the app asks before it goes on" 45 -MessageOk
    Start-Sleep -Milliseconds 300           # its buttons are set as it opens
    $says = Read-App 'WalkMessage'
    if ($says -notlike $like) { throw "the app says ""$says"", not something like ""$like""" }
    $btn = Read-App 'WalkAnswer' @($answer)
    if (-not $btn) { throw "the message has no button ${answer}: $says" }
    Save-Screen 'message'
    Push-Answer $btn
}
# Press button $btn of the app's message until it is taken: when the message stays, again the
# other way (the space bar). Windows of the app then take presses the way that worked ($how).
function Push-Answer([string]$btn) {
    $says = Read-App 'WalkMessage'
    foreach ($way in $script:how, (1 - $script:how)) {
        Invoke-App 'WalkHow' @($way)
        Invoke-App 'WalkClick' @('dlgMessage', $btn)
        $until = (Get-Date).AddSeconds(5)
        do {
            Start-Sleep -Milliseconds 250
            try { $now = Read-App 'WalkMessage' } catch { $now = '' }       # the app closes on this answer
            if ($now -ne $says) { $script:how = $way; return }
        } while ((Get-Date) -lt $until)
        Write-Host "note  the message's $btn didn't take the press ($way). $(Read-App 'WalkState')"
    }
    throw "the message's $btn takes no press: $says"
}
# Wait for the app's question window, check what it asks and answer it with $text.
function Send-Text([string]$like, [string]$text) {
    Wait-That { (Read-App 'WalkPrompt') -like $like } "the app asks: $like"
    Set-Box 'dlgInput' 'txtValue' $text
    Push-Button 'dlgInput' 'btnOK'
    Wait-That { (Read-App 'WalkPrompt') -notlike $like } 'and takes the answer'
}
# Every text on the form fits where it is and lies over no other (measured by modWalk).
function Test-Fit([string]$where, [string]$what) {
    $bad = Read-App 'WalkFit' @($where)
    Test-That (-not $bad) "every text on $what fits$bad"
}
function Wait-Closed([string]$form, [int]$seconds = 45) { Wait-That { -not (Test-Open $form) } "$form closes" $seconds }

function Save-Screen([string]$name) {
    try {
        Add-Type -AssemblyName System.Windows.Forms, System.Drawing
        Start-Sleep -Milliseconds 500
        $script:shots++
        $b = [System.Windows.Forms.Screen]::PrimaryScreen.Bounds
        $bmp = New-Object System.Drawing.Bitmap $b.Width, $b.Height
        $g = [System.Drawing.Graphics]::FromImage($bmp)
        $g.CopyFromScreen($b.Location, [System.Drawing.Point]::Empty, $b.Size)
        $bmp.Save((Join-Path $screens ('{0:00}-{1}.png' -f $script:shots, $name)), [System.Drawing.Imaging.ImageFormat]::Png)
        $g.Dispose(); $bmp.Dispose()
    } catch { Write-Host "note  no picture of $name ($($_.Exception.Message))" }
}

function Get-Person([string]$user) { return [int]$acc.Run('PersonIdFor', [ref]$user) }

# The size of the log file errors go to when the data file can't take them (modErrors.LogFilePath).
function Get-LogSize {
    $f = Get-Item -LiteralPath (Join-Path $env:LOCALAPPDATA 'Exam Generator\logs\errors.log') -ErrorAction SilentlyContinue
    if ($f) { return $f.Length } else { return 0 }
}

# Load modWalk.bas into the front end $acc has open, and compile it.
function Add-Walk {
    $text = [IO.File]::ReadAllText((Join-Path $tools 'modWalk.bas')) -replace "`r?`n", "`r`n"
    $tmp = Join-Path $env:TEMP ('modWalk_' + [guid]::NewGuid().ToString('N') + '.txt')
    [IO.File]::WriteAllText($tmp, $text, [Text.Encoding]::ASCII)
    try { $acc.LoadFromText(5, 'modWalk', $tmp) } finally { Remove-Item -LiteralPath $tmp }      # 5: acModule
    $bad = Test-AccessCompiles $acc $watch
    if ($bad) { throw "Compile error: $bad" }
}
