# Upgrade test: a shared data file that an older release made and used is opened by this
# build, as at a site that updates.
#
#   tools\Test-Upgrade.ps1 -FrontEnd <folder with ExamGenerator.accdb and .accde> -Work <folder>
#   -From <commit>      the older release's commit (default: 1.1.0, the last one)
#
# FrontEnd is this build's, made by build.ps1 -Release on a data file that is gone by now, so
# each copy finds the site's data file beside itself, as a new copy handed out does.
# The older release comes from this clone's history (git archive), and its own scripts make
# its data file, the demo data in it and its front end, so nothing here guesses what its files
# look like. The site has a Personnel file and no Reference library yet.
#
# What it does:
#   1. The older release opens the data file and stays on its References tab.
#   2. This build opens it too: the older copy is in the way, so it says to close the others
#      and closes, and the data file is as it was.
#   3. The older copy saves something more and is closed, and this build opens again: the data
#      file is updated, with a backup from each try beside it. No question, citation, exam or person changed, and the help reads as
#      this build's.
#   4. The owner makes the Reference library: every reference moves into it, and every
#      citation stays. Every page opens, and every text on it fits.
#   5. The older release opens again: it says it is out of date and closes.
#   6. The locked .accde, the file users get, opens on it.
# The Access windows are this script's own. modWalk.bas is loaded into the copies, never into
# the .accde (AppWalk.ps1). Everything is made up, and no email is sent: the demo data turns
# them off.
# Pictures of the pages go to <Work>\screens, for a person to look at; one that can't be taken
# doesn't fail the test.
# Prints "Upgrade: PASS" and exits 0, or says what was wrong and exits 1.
# Needs git, and Microsoft Access (2016+ / Microsoft 365).
param(
    [Parameter(Mandatory = $true)][string]$FrontEnd,
    [Parameter(Mandatory = $true)][string]$Work,
    [string]$From = '11983fdcaa6169701243c089e54fa566ecb35935'
)
$ErrorActionPreference = 'Stop'
$FrontEnd = (Resolve-Path -LiteralPath $FrontEnd).Path
$tools = Split-Path -Parent $MyInvocation.MyCommand.Path
$repo = Split-Path -Parent (Split-Path -Parent $tools)
$OLD_VERSION = 4                # the data version the older release writes
foreach ($d in 'data', 'Personnel', 'old', 'screens') {
    $p = Join-Path $Work $d
    if (Test-Path -LiteralPath $p) { Remove-Item -LiteralPath $p -Recurse -Force }
    if ($d -ne 'Personnel') { New-Item -ItemType Directory -Force $p | Out-Null }
}
$Work = (Resolve-Path -LiteralPath $Work).Path
$screens = Join-Path $Work 'screens'
$be = Join-Path $Work 'data\ExamGen_BE.accdb'
$people = Join-Path $Work 'Personnel\Personnel_be.accdb'
$bak = "$be.v$OLD_VERSION.bak"
. (Join-Path $tools 'AccessWatch.ps1')
. (Join-Path $tools 'AppWalk.ps1')

# ---------------------------------------------------------------------------
# The older release
# ---------------------------------------------------------------------------

# Run one of its scripts in a PowerShell of its own; stop unless it says $says.
function Invoke-Old([string]$script, [string[]]$with, [string]$says) {
    Write-Host "== the older release's $script"
    $argList = @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', (Join-Path $Work "old\access\$script")) + $with
    # Continue while it runs: under Stop, PowerShell 5.1 turns the first line the script
    # writes to stderr into an error that ends this one.
    $ErrorActionPreference = 'Continue'
    $lines = @(& powershell.exe @argList 2>&1 | ForEach-Object { [string]$_ })
    $code = $LASTEXITCODE
    $ErrorActionPreference = 'Stop'
    $lines | Set-Content -Path (Join-Path $Work ('old-' + [IO.Path]::GetFileNameWithoutExtension($script) + '.log')) -Encoding UTF8
    $all = ($lines -join '') -replace '\s', ''          # the console may wrap a line anywhere
    if ($code -ne 0 -or -not $all.Contains(($says -replace '\s', ''))) {
        $lines | Select-Object -Last 15 | ForEach-Object { Write-Host $_ }
        throw "the older release's $script stopped (exit code $code)"
    }
}

# ---------------------------------------------------------------------------
# Copies of the app
# ---------------------------------------------------------------------------

$script:copies = @()            # every Access opened here: @{ Acc; Watch; Name }
# Open front end $path in an Access of its own, which $acc and $watch then are.
function Open-Copy([string]$path, [string]$name, [bool]$walk) {
    $script:acc = New-Object -ComObject Access.Application
    $script:watch = Start-AccessWatch $script:acc -TimeoutSec 600
    $script:copies += @{ Acc = $script:acc; Watch = $script:watch; Name = $name }
    $acc.AutomationSecurity = 1             # let the app's VBA run
    $acc.Visible = $true
    $acc.OpenCurrentDatabase($path)
    try { $acc.DoCmd.RunCommand(10) } catch { }     # acCmdAppMaximize: refused when it is already
    if ($walk) { Add-Walk }
    # The start-up macro does nothing when a script opens Access (modTrust.TrustStartup),
    # so open the splash as it would.
    $acc.DoCmd.OpenForm('frmSplash')
}
# Close the copy called $name; a dialog Access showed counts as a failure.
function Close-Copy([string]$name) {
    $c = @($script:copies | Where-Object { $_.Name -eq $name })[0]
    $script:copies = @($script:copies | Where-Object { $_.Name -ne $name })
    foreach ($d in @(Stop-AccessWatch $c.Watch $c.Acc)) { if ($d) { Test-That $false "Access showed: $d ($name)" } }
}
# The app has said something like $like: press OK, and it closes by itself.
function Wait-Refusal([string]$like, [string]$name) {
    Wait-That { [bool](Read-App 'WalkMessage') } 'the app says why it can''t open' 120 -MessageOk
    $says = Read-App 'WalkMessage'
    Test-That ($says -like $like) "and the reason is right ($($says -replace '\s+', ' '))"
    Save-Screen "refused-$name"
    $btn = Read-App 'WalkAnswer' @('OK')
    if (-not $btn) { throw 'the message has no OK' }
    Push-Answer $btn
    $gone = $false; $dead = 0
    for ($i = 0; $i -lt 120 -and -not $gone; $i++) {
        Start-Sleep -Milliseconds 500
        # Access may stay, with nothing open, for as long as this script holds it. It then
        # answers every call with an error; one that is only busy answers again soon.
        if (-not (Get-Process -Id $watch.Pid -ErrorAction SilentlyContinue)) { $gone = $true }
        else {
            try { $gone = -not (Test-Open 'frmMain') -and -not (Test-Open 'frmSplash'); $dead = 0 }
            catch { $dead++; $gone = ($dead -ge 20) }
        }
    }
    Test-That $gone 'then it closes'
    Close-Copy $name
}

# ---------------------------------------------------------------------------
# The data file, read by itself (while no copy has to be asked)
# ---------------------------------------------------------------------------

$TABLES = 'tblPeople', 'tblPersonRoles', 'tblTopics', 'tblTopicSMEs', 'tblTemplates', 'tblTemplateTopics', 'tblQuestions', 'tblQuestionParts',
    'tblMCOptions', 'tblSourceRefs', 'tblQuestionRefs', 'tblExams', 'tblExamTopics', 'tblExamQuestions', 'tblTasks'
# What must be the same after the update, as text lines: how many rows each table has, each
# question's text, state and answer, what each citation cites, each exam's state, and each
# person's access and roles.
function Get-Facts {
    $db = $acc.CurrentDb()
    foreach ($t in $TABLES) { "$t $([int]$acc.DCount('*', $t))" }
    foreach ($sql in 'SELECT QuestionID, StatusID, TopicID, TotalPoints, QuestionText, ReferenceAnswer FROM tblQuestions ORDER BY QuestionID',
            ('SELECT x.QuestionID, x.RefID, x.Paragraph, s.RefTitle, s.RefNumber FROM tblQuestionRefs AS x INNER JOIN tblSourceRefs AS s ' +
             'ON x.RefID=s.RefID ORDER BY x.QuestionID, x.RefID'),
            'SELECT ExamID, StatusID, RecipientName FROM tblExams ORDER BY ExamID',
            'SELECT PersonID, IsAdmin, IsActive, NotifyDashboard, NotifyEmail FROM tblPeople ORDER BY PersonID',
            'SELECT PersonID, RoleID FROM tblPersonRoles ORDER BY PersonID, RoleID') {
        $rs = $db.OpenRecordset($sql, 4)            # dbOpenSnapshot
        while (-not $rs.EOF) {
            $line = @(for ($i = 0; $i -lt $rs.Fields.Count; $i++) { [string]$rs.Fields.Item($i).Value }) -join '|'
            $line
            $rs.MoveNext()
        }
        $rs.Close()
    }
}
function Test-SameFacts([string[]]$now, [string]$what) {
    $diff = @(Compare-Object $facts $now -CaseSensitive)
    Test-That ($facts.Count -gt 60 -and $diff.Count -eq 0) "$what ($($facts.Count) facts, $($diff.Count) differ)"
    $diff | Select-Object -First 6 | ForEach-Object { Write-Host "note  $($_.SideIndicator) $($_.InputObject)" }
}
function Get-DataVersion { return [int](Get-Value 'SettingValue' 'tblSettings' "SettingKey='SchemaVersion'") }

# ---------------------------------------------------------------------------

$logged = Get-LogSize
$acc = $null; $watch = $null; $script:at = 'the older release'
try {
    Write-Step 'the older release and its data file'
    $zip = Join-Path $Work 'old.zip'
    & git -C $repo archive --format=zip -o $zip $From access
    if ($LASTEXITCODE -ne 0) { throw "this clone doesn't have the older release's commit $From" }
    Expand-Archive -LiteralPath $zip -DestinationPath (Join-Path $Work 'old') -Force
    Remove-Item -LiteralPath $zip
    Invoke-Old 'backend\new-backend.ps1' @('-Path', $be) 'Created:'
    Invoke-Old 'tools\seed-demo.ps1' @('-BackEnd', $be, '-NoDocs') 'Seeded:'
    Invoke-Old 'build.ps1' @('-OutDir', (Join-Path $Work 'old\fe'), '-BackEnd', $be) 'Built:'
    Test-That (Test-Path -LiteralPath $people) 'the site has a Personnel file'
    $oldFe = Join-Path $Work 'old\fe\ExamGenerator.accdb'

    Open-Copy $oldFe 'older' $true
    Wait-That { (Read-App 'WalkPage') -eq 'pgDash' } 'the older release opens on it' 120
    $v = Get-DataVersion
    Test-That ($v -eq $OLD_VERSION) "its data version is $OLD_VERSION ($v)"
    $facts = @(Get-Facts)
    $errs = Get-Count 'error_log'
    $refs = Get-Count 'tblSourceRefs'
    Open-Page 'questions' 'pgQuestions'
    Push-Button 'page' 'tab_r'              # its References tab, which keeps the list open
    Start-Sleep -Seconds 1
    Save-Screen 'older-references'

    Write-Step 'this build, while the older release has the data file open'
    foreach ($f in 'ExamGenerator.accdb', 'ExamGenerator.accde') {
        Copy-Item -LiteralPath (Join-Path $FrontEnd $f) -Destination (Join-Path $Work "data\$f")
    }
    $newFe = Join-Path $Work 'data\ExamGenerator.accdb'
    Open-Copy $newFe 'blocked' $true
    Wait-Refusal '*needs an update*Close*on every other computer*' 'blocked'

    $older = @($script:copies | Where-Object { $_.Name -eq 'older' })[0]
    $acc = $older.Acc; $watch = $older.Watch
    $v = Get-DataVersion
    Test-That ($v -eq $OLD_VERSION) "the data file stays at version $OLD_VERSION ($v)"
    Test-SameFacts @(Get-Facts) 'and nothing in it changed'
    Open-Page 'exams' 'pgExams'             # the older release still works
    # Something saved after the try that was refused: the backup made by the next one has it.
    $acc.CurrentDb().Execute("INSERT INTO tblSettings (SettingKey, SettingValue) VALUES ('UpgradeTestMark', 'saved later')", 128)     # dbFailOnError
    # Help as release 1.0.0 wrote it: a data file that release made still has it, and the
    # release after it changed these topics without putting them in.
    $acc.CurrentDb().Execute("UPDATE help_topic SET body='Older text' WHERE updated_by='help.txt' AND " +
        "topic_key IN ('approvals', 'approvals.reject', 'exams', 'topics', 'people')", 128)
    $n = Get-Count 'help_topic' "body='Older text'"
    Test-That ($n -eq 5) "five help topics have older text ($n)"
    $tries = (Get-Count 'error_log') - $errs
    Test-That ($tries -le 1) "the error log has a row for the update that couldn't be made, at most ($tries)"
    Close-Copy 'older'

    Write-Step 'this build updates the data file'
    Open-Copy $newFe 'new' $true
    Wait-That { (Read-App 'WalkPage') -eq 'pgDash' } 'it opens, on the data file beside it' 120
    $where = @($TABLES + 'tblSettings', 'tblAuditTrail', 'help_topic', 'error_log' | ForEach-Object { Read-App 'KitBackendPath' @($_) } | Sort-Object -Unique)
    Test-That ($where.Count -eq 1 -and $where[0] -eq $be) "every link is to it ($($where -join ', '))"
    $where = Read-App 'KitBackendPath' @('kit_person')
    Test-That ($where -eq $people) "and to the site's Personnel file ($where)"
    $v = Get-DataVersion
    Test-That ($v -gt $OLD_VERSION) "the data version is now $v"
    $later = @(Get-ChildItem -LiteralPath (Split-Path -Parent $be) -File | Where-Object { $_.Name -like "ExamGen_BE.accdb.v$OLD_VERSION.*-*.bak" })
    Test-That ($later.Count -eq 1) "the second try made one backup of its own ($($later.Count))"
    foreach ($b in @($bak, 0, 'the backup from the try that was refused'), @($later[0].FullName, 1, 'the one from this try, with what was saved in between')) {
        Test-That (Test-Path -LiteralPath $b[0]) "$($b[2]) is beside it"
        $db = $acc.DBEngine.OpenDatabase($b[0], $false, $true)
        $rs = $db.OpenRecordset("SELECT SettingValue FROM tblSettings WHERE SettingKey='SchemaVersion'", 4)
        $v = [string]$rs.Fields.Item(0).Value
        $rs.Close()
        $rs = $db.OpenRecordset("SELECT Count(*) FROM tblSettings WHERE SettingKey='UpgradeTestMark'", 4)
        $n = [int]$rs.Fields.Item(0).Value
        $rs.Close(); $db.Close(); $rs = $null; $db = $null
        Test-That ($v -eq "$OLD_VERSION" -and $n -eq $b[1]) "and is at version $OLD_VERSION ($v, $n)"
    }
    Test-That ((Get-Count 'tblSettings' "SettingKey='UpgradeSkipped'") -eq 0) 'no check was left out'
    Test-SameFacts @(Get-Facts) 'no question, citation, exam or person changed'
    $old = $acc.CurrentDb().OpenRecordset('SELECT b.topic_key FROM zz_help_build AS b LEFT JOIN help_topic AS h ON b.topic_key=h.topic_key ' +
        'WHERE h.topic_key Is Null Or StrComp(Nz(h.body,""), Nz(b.body,""), 0)<>0', 4)
    $keys = @(while (-not $old.EOF) { [string]$old.Fields.Item(0).Value; $old.MoveNext() })
    $old.Close(); $old = $null
    Test-That ($keys.Count -eq 0) "the help reads as this build's, every topic ($($keys -join ', '))"
    $todo = Get-Shown 'page' 'alShort_msg' 'Caption'
    Test-That ($todo -like '*Reference library: not made yet*') "the Dashboard says the Reference library is still to be made ($todo)"
    Save-Screen 'dashboard'
    Test-Fit 'page' 'the Dashboard'

    Write-Step 'the references, before there is a library'
    Open-Page 'questions' 'pgQuestions'
    Push-Button 'page' 'tab_r'
    Start-Sleep -Seconds 1
    $n = [int]$acc.Run('BankRefsCount')
    Test-That ($n -eq $refs) "the References tab still lists all $refs ($n)"
    Save-Screen 'references-no-library'
    Test-Fit 'page' 'the References tab'

    Write-Step 'the owner makes the Reference library'
    Push-Button 'shell' 'nb_reflib'
    Send-Answer '*isn''t set up yet. Make it now*' 'Yes'
    Wait-That { Test-Open 'dlgReferences' } 'the library is made and opens' 60
    Push-Button 'dlgReferences' 'btnClose'
    Wait-Closed 'dlgReferences'
    Wait-That { (Get-Count 'tblSourceRefs' 'LibRefID Is Null') -eq 0 } "every reference is linked to the library"
    $n = Get-Count 'kit_reference'
    Test-That ($n -eq $refs) "which has all $refs, none twice ($n)"
    Test-SameFacts @(Get-Facts) 'and no citation changed'
    Start-Sleep -Seconds 1
    Save-Screen 'references-in-library'
    Test-Fit 'page' 'the References tab with a library'
    Push-Button 'shell' 'nb_reflib'
    Wait-That { Test-Open 'dlgReferences' } 'the library opens again' 60
    Start-Sleep -Seconds 1
    Save-Screen 'library'
    Test-Fit 'dlgReferences' 'the Reference library'
    Push-Button 'dlgReferences' 'btnClose'
    Wait-Closed 'dlgReferences'

    Write-Step 'every page on the updated data file'
    # All but My reviews: the demo data's owner is no topic's SME.
    foreach ($p in @('dash', 'pgDash'), @('approvals', 'pgApprovals'), @('exams', 'pgExams'), @('questions', 'pgQuestions'),
            @('stats', 'pgStats'), @('topics', 'pgAdmTopics'), @('templates', 'pgAdmTemplates'), @('people', 'pgAdmPeople'), @('rules', 'pgAdmRules'),
            @('helptopics', 'pgAdmHelp'), @('logs', 'pgAdmLogs'), @('settings', 'pgMySettings')) {
        Open-Page $p[0] $p[1]
        Test-That (-not (Read-App 'WalkMessage')) 'and says nothing is wrong'
        Save-Screen "page-$($p[0])"
        Test-Fit 'page' $p[1]
    }
    Push-Until 'page' 'btnFiles' { (Read-App 'WalkPage') -eq 'pgDataFiles' }
    Wait-That { (Read-App 'WalkPage') -eq 'pgDataFiles' } 'Data files opens'
    Save-Screen 'page-datafiles'
    Test-Fit 'page' 'Data files'
    $n = (Get-Count 'error_log') - $errs - $tries
    Test-That ($n -eq 0) "nothing went into the error log since ($n)"
    Close-Copy 'new'

    Write-Step 'the older release on the updated data file'
    Open-Copy $oldFe 'older again' $true
    Wait-Refusal '*updated for a newer version*out of date*' 'older again'

    Write-Step 'the locked copy users get'
    Open-Copy (Join-Path $Work 'data\ExamGenerator.accde') 'locked' $false
    $until = (Get-Date).AddSeconds(120); $on = ''; $who = 0
    do {
        Start-Sleep -Milliseconds 500
        try { $on = [string]$acc.Run('ShellPageKey'); $who = [int]$acc.Run('SignedInPersonID') } catch { }
    } while ((Get-Date) -lt $until -and -not ($on -eq 'dash' -and $who -gt 0 -and -not (Test-Open 'frmSplash')) -and -not $watch.Killed)
    Test-That ($on -eq 'dash' -and $who -gt 0) "it opens on the Dashboard, signed in ($on, $who)"
    Test-That (-not (Test-Open 'dlgMessage')) 'and says nothing is wrong'
    $n = Get-Count 'kit_reference'
    Test-That ($n -eq $refs) "with the same Reference library ($n)"
    $n = (Get-Count 'error_log') - $errs - $tries
    Test-That ($n -eq 0) "nothing went into the error log ($n)"
    Save-Screen 'locked-copy'
    Close-Copy 'locked'
    Test-That ((Get-LogSize) -eq $logged) 'nor into the log file kept for errors the data file couldn''t take'
}
catch {
    $script:fails++
    if ($watch -and $watch.Killed) { Write-Host "FAIL  Access was stopped at: $($script:at)" }
    else { Write-Host "FAIL  stopped at: $($script:at): $($_.Exception.Message)" }
    if ($watch -and -not $watch.Killed) {
        # What the app logged says more than what it showed.
        try {
            $rs = $acc.CurrentDb().OpenRecordset('SELECT TOP 5 id, source, description FROM error_log ORDER BY id DESC')
            while (-not $rs.EOF) {
                Write-Host "note  error log $($rs.Fields.Item('id').Value): $($rs.Fields.Item('source').Value): $($rs.Fields.Item('description').Value)"
                $rs.MoveNext()
            }
            $rs.Close()
        } catch { Write-Host "note  the error log can't be read: $($_.Exception.Message)" }
    }
}
$rs = $null; $old = $null
# What is still open here was left by a stop: a window of its own may be waiting for an
# answer, so it can't be asked to close.
foreach ($c in $script:copies) {
    if (-not $c.Watch.Killed) { Stop-Process -Id $c.Watch.Pid -Force -ErrorAction SilentlyContinue; $c.Watch.Killed = $true }
    foreach ($d in @(Stop-AccessWatch $c.Watch $c.Acc)) { if ($d) { Write-Host "FAIL  Access showed: $d ($($c.Name))" } }
}
if ($script:fails -gt 0) { Write-Failed; Write-Host 'Upgrade: FAIL'; exit 1 }
Write-Host 'Upgrade: PASS'
exit 0
