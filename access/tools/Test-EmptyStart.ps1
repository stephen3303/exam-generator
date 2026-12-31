# Empty start test: takes a built front end and a new, empty data file, and does through
# the app's own pages what its first users do: sets up the Personnel file and the
# Reference library, gives people their roles, makes topics and a template, writes
# questions and gets them approved, generates an exam from them, has it signed off and
# approved to the end, and checks the Word document that comes out.
#
#   tools\Test-EmptyStart.ps1 -FrontEnd <ExamGenerator.accdb> -BackEnd <data file> -Work <folder>
#
# FrontEnd is built with -BackEnd on that data file, which backend\new-backend.ps1 has just
# made. There must be no Personnel file beside the data file's folder: the app makes it
# there, with this Windows account as its admin. Everyone else signs in with a password.
# modWalk.bas is loaded into a copy of the front end, to press its buttons, type in its
# boxes and read what it shows. Nothing is written to the data file but by the app.
# Every name, question and publication here is made up.
#
# Who does what (one person a step, so every hand-over is seen):
#   the owner       this Windows account: people, topics, template, Reference library
#   sbaker          SME of the first topic; writes all four questions. The first topic's go
#                   to the DH at once (its author is its SME), the second's to privers first
#   privers         SME of the second topic
#   dhale, xoren, mstone   the DH, the XO and the SM; dhale also generates the exam
#
# Pictures of the pages go to <Work>\screens and the exam's Word document to <Work>, for a
# person to look at; a picture that can't be taken doesn't fail the test. No email is sent:
# emails are off for everyone until they turn them on.
# Prints "Empty start: PASS" and exits 0, or says what was wrong and exits 1.
# Needs Microsoft Access and Word (2016+ / Microsoft 365).
param(
    [Parameter(Mandatory = $true)][string]$FrontEnd,
    [Parameter(Mandatory = $true)][string]$BackEnd,
    [Parameter(Mandatory = $true)][string]$Work
)
$ErrorActionPreference = 'Stop'
$FrontEnd = (Resolve-Path -LiteralPath $FrontEnd).Path
$BackEnd = (Resolve-Path -LiteralPath $BackEnd).Path
New-Item -ItemType Directory -Force (Join-Path $Work 'screens') | Out-Null
$Work = (Resolve-Path -LiteralPath $Work).Path
$screens = Join-Path $Work 'screens'
$tools = Split-Path -Parent $MyInvocation.MyCommand.Path
. (Join-Path $tools 'AccessWatch.ps1')
$people = Join-Path (Split-Path -Parent (Split-Path -Parent $BackEnd)) 'Personnel\Personnel_be.accdb'
if (Test-Path -LiteralPath $people) { throw "There is already a Personnel file at $people. Start with none." }

$ONE_TIME = 'OneTime-2026'      # what the admin sets for each made-up person
$OWN = 'WalkDemo-2026'          # what each of them then chooses
$TOPIC1 = 'Damage control (made up)'
$TOPIC2 = 'Radio procedures (made up)'
$TEMPLATE = 'Quarterly exam (made up)'
$FOR = 'Training Boat 1 (made up)'

$script:fails = 0
$script:shots = 0
function Test-That([bool]$ok, [string]$what) {
    if ($ok) { Write-Host "ok    $what" } else { Write-Host "FAIL  $what"; $script:fails++ }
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
            # Text from a cmdlet comes wrapped in an object that Access refuses (type mismatch): pass the text itself.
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
    Push-Button 'dlgMessage' $btn
}
# Wait for the app's question window, check what it asks and answer it with $text.
function Send-Text([string]$like, [string]$text) {
    Wait-That { (Read-App 'WalkPrompt') -like $like } "the app asks: $like"
    Set-Box 'dlgInput' 'txtValue' $text
    Push-Button 'dlgInput' 'btnOK'
    Wait-That { (Read-App 'WalkPrompt') -notlike $like } 'and takes the answer'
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

# ---------------------------------------------------------------------------
# What people do
# ---------------------------------------------------------------------------

$script:how = 0                 # how buttons are pressed (modWalk.m_how): in windows of the app
$script:pageHow = 0             # and on pages
$script:known = @()             # who has signed in before
# Sign out in My settings and sign in as $user, who chooses their own password the first time.
function Switch-Person([string]$user) {
    Write-Step "signing in as $user"
    Open-Page 'settings' 'pgMySettings'
    Push-Until 'page' 'btnSignOut' { Test-Open 'dlgSignIn' }
    Wait-That { Test-Open 'dlgSignIn' } 'Sign out shows the sign-in screen'
    $first = $script:known -notcontains $user
    Set-Box 'dlgSignIn' 'txtUser' $user
    Set-Box 'dlgSignIn' 'txtPwd' $(if ($first) { $ONE_TIME } else { $OWN })
    Push-Button 'dlgSignIn' 'btnSignIn'
    if ($first) {
        Send-Text 'Your password was set by an admin*' $OWN
        Send-Text 'Type the same password again*' $OWN
        $script:known += $user
    }
    Wait-That {
        if (Test-Open 'dlgSignIn') { $e = Get-Shown 'dlgSignIn' 'lblError' 'Caption'; if ($e) { throw "the sign-in screen says: $e" } }
        (Read-App 'WalkPage') -eq 'pgDash' -and [int]$acc.Run('SignedInPersonID') -eq (Get-Person $user)
    } "$user is signed in" 90
    Start-Sleep -Milliseconds 500
}
function Get-Person([string]$user) { return [int]$acc.Run('PersonIdFor', [ref]$user) }

# Add one person in the Add person window, which stays open for the next.
function Add-Person([string]$first, [string]$last, [string]$rank, [string]$user) {
    Set-Box 'dlgPerson' 'txtFirst' $first
    Set-Box 'dlgPerson' 'txtLast' $last
    Set-Box 'dlgPerson' 'txtRank' $rank
    Set-Box 'dlgPerson' 'txtUser' $user
    Set-Box 'dlgPerson' 'txtPwd' $ONE_TIME
    Set-Box 'dlgPerson' 'txtPwd2' $ONE_TIME
    Push-Button 'dlgPerson' 'btnSave'
    Wait-That {
        $e = Get-Shown 'dlgPerson' 'lblError' 'Caption'
        if ($e) { throw "Add person says: $e" }
        (Get-Person $user) -gt 0 -and -not (Get-Shown 'dlgPerson' 'txtUser')
    } "$first $last is added to the Personnel file"
}

# Write a question in the editor, cite the publication, save it and submit it.
#   $q.Type       mc, tf or sa;  $q.Options (mc): the first is the correct one
#   $q.Parts      @(points, text) pairs, for a question with parts
#   $goesTo       what the editor says it waits on then
function New-Question([hashtable]$q, [string]$goesTo) {
    Write-Step "writing a question: $($q.Text)"
    $before = Get-Count 'tblQuestions'
    Open-Page 'questions' 'pgQuestions'
    Push-Until 'page' 'btnNew' { (Read-App 'WalkPage') -eq 'pgQuestionEdit' }
    Wait-That { (Read-App 'WalkPage') -eq 'pgQuestionEdit' } 'New question opens the editor'
    Set-Box 'page' 'cboTopic' $q.Topic
    if ((Get-Shown 'page' 'segType_val') -ne $q.Type) {
        Push-Until 'page' ('segType_b' + @{ mc = 0; tf = 1; sa = 2 }[$q.Type]) { (Get-Shown 'page' 'segType_val') -eq $q.Type }
    }
    Wait-That { (Get-Shown 'page' 'segType_val') -eq $q.Type } "its type is $($q.Type)"
    Set-Box 'page' 'cboDiff' $q.Level
    Set-Box 'page' 'txtPoints' $q.Points
    if (-not $q.Parts) { Set-Box 'page' 'cboMark' 'UNCLASSIFIED' }
    Select-Tab 0
    Set-Box 'page' 'txtText' $q.Text
    if ($q.Parts) {
        Select-Tab 1
        foreach ($part in $q.Parts) {
            $n = Get-Count 'wq_part'
            Push-Until 'page' 'btnAddPart' { Test-Open 'dlgPart' }
            Wait-That { Test-Open 'dlgPart' } 'Add part opens'
            Set-Box 'dlgPart' 'txtPartPoints' $part[0]
            Set-Box 'dlgPart' 'cboPartMark' 'UNCLASSIFIED'
            Set-Box 'dlgPart' 'txtPartText' $part[1]
            Push-Button 'dlgPart' 'btnOK'
            Wait-That { -not (Test-Open 'dlgPart') -and (Get-Count 'wq_part') -eq $n + 1 } 'and adds it'
        }
        Save-Screen 'question-parts'
    }
    if ($q.Options) {
        Select-Tab 2
        foreach ($o in $q.Options) {
            Push-Until 'page' 'btnAddOption' $asks
            Send-Text 'Text of option*' $o
        }
        Wait-That { (Get-Count 'wq_option') -eq $q.Options.Count } "it has $($q.Options.Count) answer options"
        Select-Row 'page' 'sfOptions' ([int]$acc.DMin('id', 'wq_option'))
        Push-Until 'page' 'btnCorrectOption' { (Get-Count 'wq_option' 'IsCorrect') -eq 1 }
        Wait-That { (Get-Count 'wq_option' 'IsCorrect') -eq 1 } 'and one is marked correct'
        Save-Screen 'question-options'
    }
    Select-Tab 3
    Push-Until 'page' 'btnAddRef' { Test-Open 'dlgCite' }
    Wait-That { Test-Open 'dlgCite' } 'Cite a reference opens'
    Select-Pick 'dlgCite' 'txtRef' 'handbook'
    Set-Box 'dlgCite' 'txtPara' $q.Para
    Push-Button 'dlgCite' 'btnOK'
    Wait-That { -not (Test-Open 'dlgCite') -and (Get-Count 'wq_ref') -eq 1 } 'and the publication is cited'
    Select-Tab 4
    Set-Box 'page' 'txtRefAns' $q.Answer
    Select-Tab 0
    Push-Until 'page' 'btnSave' { (Get-Count 'tblQuestions') -eq $before + 1 }
    Wait-That { (Get-Count 'tblQuestions') -eq $before + 1 -and (Get-Shown 'page' 'lblSubtitle' 'Caption') -notlike '*nsaved*' } 'Save keeps it as a draft'
    Push-Until 'page' 'btnSubmit' $asks
    Send-Answer 'Submit *for approval?*' 'OK'
    Wait-That { (Get-Shown 'page' 'lblSubtitle' 'Caption') -like "*Waiting on $goesTo*" } "Submit sends it to $goesTo"
    Save-Screen 'question-submitted'
}

# Approve every question waiting for the person signed in; there must be $n of them.
function Approve-Questions([int]$n, [string]$as) {
    Write-Step "approving questions as the $as"
    Open-Page 'approvals' 'pgApprovals'
    $have = [int]$acc.Run('ApprovalCount')
    Test-That ($have -eq $n) "$n questions wait for the $as ($have)"
    Save-Screen "approvals-questions-$as"
    for ($i = $have; $i -gt 0; $i--) {
        $ref = Get-Shown 'page' 'lblQRef' 'Caption'
        Push-Until 'page' 'btnApprove' { [int]$acc.Run('ApprovalCount') -eq $i - 1 }
        Wait-That { [int]$acc.Run('ApprovalCount') -eq $i - 1 } "the $as approves $ref"
        Start-Sleep -Milliseconds 1600      # a second press within a second is taken as a double-click
    }
}

# Approve the exam, the only one waiting for the person signed in.
function Approve-Exam([string]$as) {
    Write-Step "approving the exam as the $as"
    Open-Page 'approvals' 'pgApprovals'
    $have = [int]$acc.Run('ExamApprovalCount')
    Test-That ($have -eq 1) "1 exam waits for the $as ($have)"
    Push-Button 'page' 'tab_x'
    Wait-That { (Get-Shown 'page' 'btnXApprove' 'Visible') -eq 'True' } 'the Exams tab shows it'
    $shows = Get-Shown 'page' 'txtXPreview'
    Test-That ($shows -like '*valve*' -and $shows -like '*goes quiet*') 'with the questions of both topics'
    Save-Screen "approvals-exam-$as"
    Push-Button 'page' 'btnXApprove'
    if ($as -eq 'SM') {
        Send-Answer 'Give *final approval?*UNCLASSIFIED*Word document*' 'OK'
        Wait-That { (Get-ExamStatus) -eq 'Approved' } 'the exam is approved' 240     # Word may keep Access busy first
        Wait-That { (Get-Value 'OutputFile' 'tblExams' "ExamID=$exam") -and -not (Test-Open 'dlgBusy') } 'and its Word document is made' 240
    } else {
        Wait-That { [int]$acc.Run('ExamApprovalCount') -eq 0 } "the $as approves it"
    }
}
function Get-ExamStatus { return Get-Value 'StatusName' 'tblStatuses' ('StatusID=' + (Get-Value 'StatusID' 'tblExams' "ExamID=$exam")) }

# Sign off the only exam topic waiting for the SME signed in.
function Approve-Topic([string]$topic) {
    Write-Step "signing off $topic"
    $n = Get-Count 'tblExamTopics' 'SignedOffByPersonID Is Not Null'
    Open-Page 'review' 'pgReview'
    $rows = Read-App 'WalkRows' @('page', 'sfList')
    Test-That ($rows -match '^\d+$') "one exam topic waits for them ($rows)"
    $qs = @((Read-App 'WalkRows' @('page', 'sfQs')) -split ',')
    Test-That ($qs.Count -eq 2) "with its 2 questions ($($qs.Count))"
    Save-Screen 'my-reviews'
    Push-Until 'page' 'btnSignOff' $asks
    Send-Answer "Sign off *$topic*" 'OK'
    Wait-That { (Get-Count 'tblExamTopics' 'SignedOffByPersonID Is Not Null') -eq $n + 1 } "$topic is signed off"
    Save-Screen 'my-reviews-done'
}

# ---------------------------------------------------------------------------

# The size of the log file errors go to when the data file can't take them (modErrors.LogFilePath).
function Get-LogSize {
    $f = Get-Item -LiteralPath (Join-Path $env:LOCALAPPDATA 'Exam Generator\logs\errors.log') -ErrorAction SilentlyContinue
    if ($f) { return $f.Length } else { return 0 }
}
$logged = Get-LogSize

$acc = $null; $watch = $null; $dialogs = @(); $script:at = 'opening the app'; $exam = 0
try {
    $fe = Join-Path $Work 'ExamGenerator.accdb'
    Copy-Item -LiteralPath $FrontEnd -Destination $fe -Force
    $wordBefore = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object { $_.Id })
    $acc = New-Object -ComObject Access.Application
    $watch = Start-AccessWatch $acc -TimeoutSec 1500
    $acc.AutomationSecurity = 1     # let the app's VBA run
    $acc.Visible = $true
    $acc.OpenCurrentDatabase($fe)
    try { $acc.DoCmd.RunCommand(10) } catch { }     # acCmdAppMaximize: refused when it is already
    $text = [IO.File]::ReadAllText((Join-Path $tools 'modWalk.bas')) -replace "`r?`n", "`r`n"
    $tmp = Join-Path $Work 'modWalk.txt'
    [IO.File]::WriteAllText($tmp, $text, [Text.Encoding]::ASCII)
    $acc.LoadFromText(5, 'modWalk', $tmp)          # acModule
    Remove-Item -LiteralPath $tmp
    $bad = Test-AccessCompiles $acc $watch
    if ($bad) { throw "Compile error: $bad" }
    $n = (Get-Count 'tblQuestions') + (Get-Count 'tblExams') + (Get-Count 'tblTopics') + (Get-Count 'tblTemplates') + (Get-Count 'tblPeople')
    if ($n -ne 0) { throw "The data file isn't empty ($n rows)." }

    # The app's start-up macro does nothing when a script opens Access (modTrust.TrustStartup),
    # so open the splash as it would: that opens frmMain, which finds no Personnel file.
    Write-Step 'the first start: the Personnel file'
    $acc.DoCmd.OpenForm('frmSplash')
    Wait-That { Test-Open 'dlgPersonnelSetup' } 'the app asks for a Personnel file' 120
    Save-Screen 'personnel-setup'
    Push-Button 'dlgPersonnelSetup' 'btnCreate'
    $shown = { (Get-Shown 'dlgPersonnelSetup' 'txtFirst' 'Visible') -eq 'True' }
    for ($i = 0; $i -lt 20 -and -not (& $shown); $i++) { Start-Sleep -Milliseconds 300 }
    if (-not (& $shown)) {
        Write-Host "note  a button's default action does nothing here, so buttons are pressed with the space bar. $(Read-App 'WalkState')"
        $script:how = 1
        Invoke-App 'WalkHow' @($script:how)
        if ((Get-Shown 'dlgPersonnelSetup' 'btnCreate' 'Visible') -eq 'True') { Push-Button 'dlgPersonnelSetup' 'btnCreate' }
    }
    Wait-That $shown 'Create asks who the first admin is'
    Set-Box 'dlgPersonnelSetup' 'txtFirst' 'Olive'
    Set-Box 'dlgPersonnelSetup' 'txtLast' 'Owner'
    Set-Box 'dlgPersonnelSetup' 'txtPwd' $OWN
    Set-Box 'dlgPersonnelSetup' 'txtPwd2' $OWN
    Save-Screen 'personnel-create'
    Push-Button 'dlgPersonnelSetup' 'btnCreateGo'
    Wait-That { Test-Open 'dlgPerson' } 'the file is made and Add person opens' 90
    Test-That (Test-Path -LiteralPath $people) 'the Personnel file is beside the data file''s folder'
    Add-Person 'Sam' 'Baker' 'ETC' 'sbaker'
    Add-Person 'Pat' 'Rivers' 'ITC' 'privers'
    Add-Person 'Dana' 'Hale' 'LT' 'dhale'
    Add-Person 'Xan' 'Oren' 'LCDR' 'xoren'
    Add-Person 'Morgan' 'Stone' 'CDR' 'mstone'
    Save-Screen 'personnel-add-person'
    Push-Button 'dlgPerson' 'btnClose'
    Wait-That { (Read-App 'WalkPage') -eq 'pgDash' } 'the app opens on the Dashboard' 90
    $me = [int]$acc.Run('SignedInPersonID')
    Test-That ((Get-Count 'tblPeople') -eq 1 -and (Get-Count 'tblPeople' "PersonID=$me And IsAdmin And IsActive") -eq 1) 'who made it is the Exam Generator''s admin'
    $todo = Get-Shown 'page' 'alShort_msg' 'Caption'
    Test-That ($todo -like 'People and routing: nobody holds DH, XO, SM; Topics:*; Templates:*; Reference library:*') "the Dashboard says what to set up ($todo)"
    Save-Screen 'dashboard-empty'

    Write-Step 'every page with nothing in it'
    foreach ($p in @('questions', 'pgQuestions'), @('exams', 'pgExams'), @('stats', 'pgStats'), @('topics', 'pgAdmTopics'),
            @('templates', 'pgAdmTemplates'), @('people', 'pgAdmPeople'), @('rules', 'pgAdmRules'), @('helptopics', 'pgAdmHelp'), @('logs', 'pgAdmLogs')) {
        Open-Page $p[0] $p[1]
        Test-That (-not (Read-App 'WalkMessage')) 'and says nothing is wrong'
        Save-Screen "empty-$($p[0])"
    }

    Write-Step 'the Reference library'
    Push-Button 'shell' 'nb_reflib'
    Send-Answer '*isn''t set up yet. Make it now*' 'Yes'
    Wait-That { Test-Open 'dlgReferences' } 'the library is made and opens' 60
    Push-Button 'dlgReferences' 'btnAdd'
    Wait-That { Test-Open 'dlgReference' } 'Add reference opens'
    Set-Box 'dlgReference' 'txtNumber' 'TB-100 (made up)'
    Set-Box 'dlgReference' 'txtTitle' 'Training Boat Handbook'
    Push-Button 'dlgReference' 'btnSave'
    Wait-That {
        if (-not (Test-Open 'dlgReference')) { return $true }
        $e = Get-Shown 'dlgReference' 'lblError' 'Caption'
        if ($e) { throw "Add reference says: $e" }
    } 'it is saved'
    Test-That ((Get-Count 'kit_reference') -eq 1) 'and the library has it'
    Save-Screen 'reference-library'
    Push-Button 'dlgReferences' 'btnClose'
    Wait-Closed 'dlgReferences'

    Write-Step 'people and their roles'
    Open-Page 'people' 'pgAdmPeople'
    foreach ($p in @('Hale', 'dhale', 'DH'), @('Oren', 'xoren', 'XO'), @('Stone', 'mstone', 'SM')) {
        $id = Get-Person $p[1]
        Select-Pick 'page' 'txtPerson' $p[0]
        Push-Until 'page' 'btnAdd' { (Get-Shown 'page' 'lblName' 'Caption') -like "*$($p[0])" }
        Wait-That { (Get-Shown 'page' 'lblName' 'Caption') -like "*$($p[0])" } "$($p[1]) is listed and open"
        Push-Until 'page' "tg$($p[2])" { (Get-Shown 'page' "tg$($p[2])_val") -in '-1', 'True' }
        Wait-That { (Get-Shown 'page' "lblRoute$($p[2])" 'Caption') -like "*$($p[0])*" } "and holds the $($p[2]) step"
    }
    Save-Screen 'people-and-routing'

    Write-Step 'topics'
    Open-Page 'topics' 'pgAdmTopics'
    foreach ($t in @($TOPIC1, 'Baker', 'sbaker'), @($TOPIC2, 'Rivers', 'privers')) {
        Push-Until 'page' 'btnNew' $asks
        Send-Text 'Name of the new topic*' $t[0]
        Wait-That { (Get-Shown 'page/sfDetail' 'txtName') -eq $t[0] } "$($t[0]) is added and open"
        Set-Box 'page/sfDetail' 'txtCount' '2'
        Push-Until 'page/sfDetail' 'btnSave' { (Get-Value 'DefaultCount' 'tblTopics' "TopicName='$($t[0])'") -eq '2' }
        Wait-That { (Get-Value 'DefaultCount' 'tblTopics' "TopicName='$($t[0])'") -eq '2' } 'with 2 questions an exam'
        Select-Pick 'page' 'txtSME' $t[1]
        Push-Until 'page' 'btnAddSME' { (Get-Count 'tblTopicSMEs' "PersonID=$(Get-Person $t[2])") -eq 1 }
        $id = Get-Person $t[2]
        Wait-That { (Get-Count 'tblTopicSMEs' "PersonID=$id") -eq 1 } "and $($t[2]) as its SME"
    }
    Save-Screen 'topics'

    Write-Step 'a template'
    Open-Page 'templates' 'pgAdmTemplates'
    Push-Until 'page' 'btnNew' $asks
    Send-Text 'Name of the new template*' $TEMPLATE
    Wait-That { (Get-Shown 'page/sfDetail' 'txtName') -eq $TEMPLATE } 'it is added and open'
    foreach ($t in $TOPIC1, $TOPIC2) {
        $n = Get-Count 'tblTemplateTopics'
        Push-Until 'page' 'btnAddTopic' { Test-Open 'dlgTemplateTopic' }
        Wait-That { Test-Open 'dlgTemplateTopic' } 'Add topic opens'
        Select-Pick 'dlgTemplateTopic' 'txtTopic' $t
        Wait-That { (Get-Shown 'dlgTemplateTopic' 'sldCount_val') -eq '2' } 'and starts at the topic''s 2 questions'
        Save-Screen 'template-topic'
        Push-Button 'dlgTemplateTopic' 'btnOK'
        Wait-That { -not (Test-Open 'dlgTemplateTopic') -and (Get-Count 'tblTemplateTopics') -eq $n + 1 } "$t is on the template"
    }
    Save-Screen 'template'

    Open-Page 'dash' 'pgDash'
    $todo = Get-Shown 'page' 'alShort_title' 'Caption'
    Test-That ($todo -notlike 'Still to set up*') "nothing is left to set up on the Dashboard ($todo)"
    $todo = [string]$acc.Run('SetupLeft')
    Test-That (-not $todo) "and the app finds nothing left to set up ($todo)"
    Save-Screen 'dashboard-set-up'
    Open-Page 'settings' 'pgMySettings'
    $user = [string]$acc.DLookup('username', 'kit_person', "person_id=$me")
    Test-That ((Get-Shown 'page' 'lblSignedIn' 'Caption') -like "*sign-in name $user)*") 'My settings shows the name to sign back in with'

    # Questions
    Switch-Person 'sbaker'
    New-Question @{ Topic = $TOPIC1; Type = 'mc'; Level = 'Easy'; Points = '1'; Para = '1.2'
        Text = 'Which valve on the training boat is shut first when the made-up pump room floods?'
        Options = 'The red valve', 'The blue valve', 'The green valve'; Answer = 'The red valve.' } 'the DH'
    New-Question @{ Topic = $TOPIC1; Type = 'tf'; Level = 'Medium'; Points = '1'; Para = '1.3'
        Text = 'True or false: the made-up red valve is turned to the right to shut it.'; Answer = 'True.' } 'the DH'
    New-Question @{ Topic = $TOPIC2; Type = 'sa'; Level = 'Medium'; Points = '2'; Para = '2.1'
        Text = 'What does the watch say first on the made-up training circuit?'; Answer = 'The boat''s made-up call sign.' } 'its topic''s SMEs'
    New-Question @{ Topic = $TOPIC2; Type = 'sa'; Level = 'Hard'; Points = '3'; Para = '2.4'
        Text = 'The made-up training circuit goes quiet.'; Answer = 'See the parts.'
        Parts = @('1', 'Say who is told first.'), @('2', 'List the two checks that come next.') } 'its topic''s SMEs'

    Switch-Person 'privers'
    Approve-Questions 2 'SME'
    Switch-Person 'dhale'
    Approve-Questions 4 'DH'
    Switch-Person 'xoren'
    Approve-Questions 4 'XO'
    Switch-Person 'mstone'
    Approve-Questions 4 'SM'
    $approved = Get-Value 'StatusID' 'tblStatuses' "StatusName='Approved' And AppliesTo='Question'"
    $n = Get-Count 'tblQuestions' "StatusID=$approved And IsCurrent"
    Test-That ($n -eq 4) "the bank holds 4 approved questions ($n)"

    # The exam
    Switch-Person 'dhale'
    Write-Step 'the exam'
    Open-Page 'exams' 'pgExams'
    Push-Until 'page' 'btnNew' { Test-Open 'dlgNewExam' }
    Wait-That { Test-Open 'dlgNewExam' } 'New exam opens'
    Set-Box 'dlgNewExam' 'cboTemplate' $TEMPLATE
    Set-Box 'dlgNewExam' 'txtRecipient' $FOR
    Wait-That { (Get-Shown 'dlgNewExam' 'btnGenerate' 'Enabled') -eq 'True' } 'the template can be drawn'
    Save-Screen 'new-exam'
    Push-Button 'dlgNewExam' 'btnGenerate'
    Wait-That { -not (Test-Open 'dlgNewExam') -and (Get-Count 'tblExams') -eq 1 } 'Generate draws the exam' 90
    $exam = [int]$acc.DMax('ExamID', 'tblExams')
    $n = Get-Count 'tblExamQuestions' "ExamID=$exam"
    Test-That ($n -eq 4) "it has 4 questions ($n)"
    Save-Screen 'exam-generated'

    Switch-Person 'sbaker'
    Approve-Topic $TOPIC1
    Test-That ((Get-ExamStatus) -like '*SME*') "the exam still waits for the other topic ($(Get-ExamStatus))"
    Switch-Person 'privers'
    Approve-Topic $TOPIC2
    Switch-Person 'dhale'
    Approve-Exam 'DH'
    Switch-Person 'xoren'
    Approve-Exam 'XO'
    Switch-Person 'mstone'
    Approve-Exam 'SM'

    Write-Step 'the finished exam'
    Open-Page 'exams' 'pgExams'
    Test-That ((Get-Shown 'page' 'lblState' 'Caption') -like 'Approved on *') "the Exams page says it is approved ($(Get-Shown 'page' 'lblState' 'Caption'))"
    Test-That ((Get-Shown 'page' 'btnDownload' 'Enabled') -eq 'True') 'and offers a copy'
    Save-Screen 'exam-approved'
    Push-Until 'page' 'btnHistory' { Test-Open 'dlgHistory' }
    Wait-That { Test-Open 'dlgHistory' } 'its History opens'
    Save-Screen 'exam-history'
    $form = 'dlgHistory'
    $acc.DoCmd.Close(2, $form, 2)
    # Download a copy asks where in Windows' own window, so the copy is made as it does after that.
    $copy = [IO.Path]::Combine($Work, 'exam.docx')
    $said = Read-App 'WalkCopy' @($exam, $copy)
    Test-That (-not $said -and (Test-Path -LiteralPath $copy)) "a copy of the Word document is made $said"
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $zip = [IO.Compression.ZipFile]::OpenRead($copy)
    $entry = New-Object IO.StreamReader ($zip.GetEntry('word/document.xml').Open())
    $xml = $entry.ReadToEnd()
    $entry.Dispose(); $zip.Dispose()
    $words = ($xml -replace '</w:p>', "`n" -replace '<[^>]+>', '') -replace '&amp;', '&'
    foreach ($s in 'Which valve on the training boat', 'The blue valve', 'the made-up red valve is turned', 'What does the watch say first',
            'goes quiet', 'Say who is told first', 'List the two checks', $FOR) {
        Test-That ($words.Contains($s)) "it has: $s"
    }
    foreach ($s in 'call sign', 'See the parts', 'True.', '[correct]') { Test-That (-not $words.Contains($s)) "and not the answer: $s" }
    Set-Content -LiteralPath (Join-Path $Work 'exam.txt') -Value $words -Encoding UTF8
    if ($script:fails -gt 0) { Write-Host "note  the document reads: $($words -replace '\s+', ' ')" }

    foreach ($p in @('dash', 'pgDash'), @('stats', 'pgStats')) {
        Open-Page $p[0] $p[1]
        Save-Screen "after-$($p[0])"
    }

    Write-Step 'the end'
    $n = Get-Count 'error_log'
    Test-That ($n -eq 0) "nothing went into the error log ($n)"
    Test-That ((Get-LogSize) -eq $logged) 'nor into the log file kept for errors the data file couldn''t take'
    $n = Get-Count 'tblPeople' 'NotifyEmail'
    Test-That ($n -eq 0) 'nobody has emails turned on'
}
catch {
    $script:fails++
    if ($watch -and $watch.Killed) { Write-Host "FAIL  Access was stopped at: $($script:at)" }
    else { Write-Host "FAIL  stopped at: $($script:at): $($_.Exception.Message)" }
}
if ($watch -and $script:fails -gt 0 -and -not $watch.Killed) {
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
$rs = $null
# Stopped with a window open, Access can't be asked to close: it waits for the answer.
if ($watch -and $script:fails -gt 0 -and -not $watch.Killed) {
    Stop-Process -Id $watch.Pid -Force -ErrorAction SilentlyContinue
    # Nor can the hidden Word it was making the exam's document with.
    Get-Process WINWORD -ErrorAction SilentlyContinue | Where-Object { $wordBefore -notcontains $_.Id -and -not $_.MainWindowTitle } |
        Stop-Process -Force -ErrorAction SilentlyContinue
    $watch.Killed = $true
}
if ($watch) { $dialogs = @(Stop-AccessWatch $watch $acc) }
elseif ($acc) { try { $acc.Quit() } catch { } }
if ($dialogs) { $dialogs | ForEach-Object { Write-Host "FAIL  Access showed: $_" } }
if ($dialogs -or $script:fails -gt 0) { Write-Host 'Empty start: FAIL'; exit 1 }
Write-Host 'Empty start: PASS'
exit 0
