# Data files page test: opens a built front end as a user does, goes to My settings and
# its Data files page, and changes the files it is linked to, on copies.
#
#   tools\Test-DataFiles.ps1 -FrontEnd <ExamGenerator.accdb> -BackEnd <data file>
#       -Personnel <Personnel folder> -Work <folder>
#
# FrontEnd is built with -BackEnd on that data file, which seed-demo.ps1 filled on this
# computer, so the app signs this Windows account in by itself as the demo's owner (a
# Personnel admin). Personnel is the folder holding Personnel_be.accdb and its key.
# The app first opens on BackEnd itself, which its start-up may add help topics to. All
# else it changes is a copy under -Work (made again each time):
#   moved     the data file and its Personnel folder, as after a move
#   older     the same, one data version back; its Personnel file has no app password for the owner
#   norole    the same, with everyone's access turned off
#   oldrole   both: a version back, nobody has access and no app password for the owner
#   far       the data file with no Personnel folder beside it
#   newer, web, notes   data files the page must refuse
#   others    a Personnel folder that lists other people
# In moved, older and oldrole, srivera is a Personnel admin too: an admin on a computer whose
# Windows account isn't theirs.
# modDataFilesTest.bas is loaded into the copy of the front end, to read and use its forms.
# The windows a person would answer (Windows' Open window, the question and the page's
# messages) are answered by DataFilesTestPick in modDataFiles; the app's own message when
# it can't open is read from its dialog and closed.
# Pictures of the pages go to <Work>\screens, for a person to look at; one that can't be
# taken doesn't fail the test. No email is sent: the seed turns them off.
# Prints "Data files page: PASS" and exits 0, or says what was wrong and exits 1.
# Needs Microsoft Access (2016+ / Microsoft 365).
param(
    [Parameter(Mandatory = $true)][string]$FrontEnd,
    [Parameter(Mandatory = $true)][string]$BackEnd,
    [Parameter(Mandatory = $true)][string]$Personnel,
    [Parameter(Mandatory = $true)][string]$Work
)
$ErrorActionPreference = 'Stop'
foreach ($f in $FrontEnd, $BackEnd, $Personnel) { if (-not (Test-Path -LiteralPath $f)) { throw "Nothing at $f." } }
$BackEnd = (Resolve-Path -LiteralPath $BackEnd).Path
$Personnel = (Resolve-Path -LiteralPath $Personnel).Path
if (Test-Path -LiteralPath $Work) { Remove-Item -LiteralPath $Work -Recurse -Force }
$screens = Join-Path $Work 'screens'
New-Item -ItemType Directory -Force $screens | Out-Null
$Work = (Resolve-Path -LiteralPath $Work).Path
$screens = Join-Path $Work 'screens'
$tools = Split-Path -Parent $MyInvocation.MyCommand.Path
. (Join-Path $tools 'AccessWatch.ps1')

# A copy of the data file, and of the Personnel folder with it when $people.
function New-Site([string]$name, [bool]$people) {
    New-Item -ItemType Directory -Force (Join-Path $Work "$name\data") | Out-Null
    Copy-Item -LiteralPath $BackEnd -Destination (Get-Data $name)
    if ($people) { Copy-Item -LiteralPath $Personnel -Destination (Join-Path $Work "$name\Personnel") -Recurse }
}
function Get-Data([string]$name) { return (Join-Path $Work "$name\data\ExamGen_BE.accdb") }
function Get-People([string]$name) { return (Join-Path $Work "$name\Personnel\Personnel_be.accdb") }

$script:fails = 0
function Test-That([bool]$ok, [string]$what) {
    if ($ok) { Write-Host "ok    $what" } else { Write-Host "FAIL  $what"; $script:fails++ }
}
# Wait until $test gives true: the app changes pages, and starts again, from a form's timer.
# A test that fails counts as not yet. What comes after needs it, so when it isn't so in time
# the script stops, with what the app shows instead.
function Wait-That([scriptblock]$test, [string]$what, [int]$seconds = 60) {
    $until = (Get-Date).AddSeconds($seconds)
    $last = ''
    do {
        try { if (& $test) { Test-That $true $what; return } } catch { $last = $_.Exception.Message }
        if ($watch.Killed) { throw "Access was stopped while waiting: $what" }
        Start-Sleep -Milliseconds 400
    } while ((Get-Date) -lt $until)
    $page = ''; $says = ''; $log = ''
    try { $page = Get-PageName } catch { $page = $_.Exception.Message }
    try { $says = [string]$acc.Run('DfTestMessage') } catch { }
    try { $log = [string]$acc.Run('DataFilesTestLog') } catch { }
    throw "not so in $seconds seconds: $what. Page: $page. Message open: $says. Said: $log Last error: $last"
}
function Test-FormOpen([string]$name) { return [bool]$acc.Run('IsFormOpen', [ref]$name) }
function Get-PageName { return [string]$acc.Run('DfTestPage') }
# Stop when a modDataFilesTest function that does something says it couldn't.
function Assert-Done([string]$said) { if ($said) { throw $said } }
# A property of a control on the page (or, with $shell, the main window), as text.
function Get-Prop([string]$control, [string]$prop, [bool]$shell = $false) {
    return [string]$acc.Run('DfTestRead', [ref]$control, [ref]$prop, [ref]$shell)
}
function Open-Page([string]$key, [string]$form) {
    [void]$acc.Run('ShellGo', [ref]$key)
    Wait-That { (Get-PageName) -eq $form } "the page $form opens"
}
function Set-Person([int]$id) { Assert-Done ($acc.Run('DfTestBe', [ref]$id)) }
function Get-Linked([string]$table) { return [string]$acc.Run('KitBackendPath', [ref]$table) }
# Every table of the data file is linked to $path, and none to another file.
# $db: the front end to look in, when it isn't the one open in the app.
function Test-AllLinked([string]$path, $db = $null) {
    if (-not $db) { $db = $acc.CurrentDb() }
    $n = 0
    foreach ($td in $db.TableDefs) {
        $cn = [string]$td.Connect
        if ($cn -and [string]$td.Name -notlike 'kit_*') {
            $n++
            if ($cn -notlike "*DATABASE=$path") { return $false }
        }
    }
    return ($n -gt 10)
}
# Click Change on file $key's card, with $path as the file picked and $yes as the answer;
# returns what the page said and asked.
function Invoke-Change([string]$key, [string]$path, [bool]$yes) {
    [void]$acc.Run('DataFilesTestPick', [ref]$path, [ref]$yes)
    Assert-Done ($acc.Run('DfTestChange', [ref]$key))
    return (Read-App 'DataFilesTestLog')
}
# What the app's function $name returns, as text, asked again while Access is too busy to
# answer (it may be closing and opening its main window).
function Read-App([string]$name) {
    for ($try = 1; ; $try++) {
        try { return [string]$acc.Run($name) }
        catch { if ($try -ge 20 -or $watch.Killed) { throw }; Start-Sleep -Milliseconds 300 }
    }
}
# Rows in the error log of the data file at $path.
function Get-Errors([string]$path) {
    $db = $acc.DBEngine.OpenDatabase($path, $false, $true)
    $rs = $db.OpenRecordset('SELECT Count(*) AS n FROM error_log')
    $n = [int]$rs.Fields.Item('n').Value
    $rs.Close(); $db.Close()
    return $n
}
# The app has started again on the page and shows $path on card $card.
function Wait-Restart([int]$card, [string]$path, [string]$what) {
    Wait-That {
        (Get-PageName) -eq 'pgDataFiles' -and (Get-Prop "txtPath$card" 'Value') -eq $path -and [int]$acc.Run('SignedInPersonID') -gt 0
    } $what 90
}
# Wait for one of the app's own messages, check that it is like $like and close it.
function Close-Message([string]$like, [string]$what) {
    Wait-That { Test-FormOpen 'dlgMessage' } 'the app shows a message'
    $text = Read-App 'DfTestMessage'
    Test-That ($text -like $like) "$what ($text)"
    $name = 'dlgMessage'
    Assert-Done ($acc.Run('DfTestClose', [ref]$name))
}
# Sign in on the sign-in screen, once it is open, as person $id without typing.
function Complete-SignIn([int]$id, [string]$what) {
    Wait-That { Test-FormOpen 'dlgSignIn' } $what
    Assert-Done ($acc.Run('DfTestSignIn', [ref]$id))
}
# Give the owner ($me) password hash $hash in site $name's Personnel file ('' for none).
function Set-OwnerPassword([string]$name, [string]$hash) {
    $key = @(Get-Content -LiteralPath (Join-Path $Work "$name\Personnel\Personnel.key"))[0].Trim()
    $db = $acc.DBEngine.OpenDatabase((Get-People $name), $false, $false, ";PWD=$key")
    $value = if ($hash) { "'" + $hash.Replace("'", "''") + "'" } else { 'Null' }
    $db.Execute("UPDATE kit_person SET password_hash=$value WHERE person_id=$me")
    $db.Close()
}
function Test-Refused([string]$path, [string]$why, [string]$what) {
    $was = Get-Linked 'tblSettings'
    $said = Invoke-Change 'data' $path $true
    Test-That (($said -like "MSG: *$why*Nothing was changed*") -and (Test-AllLinked $was)) "$what is refused, and the links stay ($($said.Trim()))"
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

$acc = $null; $watch = $null; $dialogs = @(); $at = 'the copies'
try {
    foreach ($s in 'moved', 'older', 'norole', 'oldrole') { New-Site $s $true }
    foreach ($s in 'newer', 'web', 'far') { New-Site $s $false }
    New-Item -ItemType Directory -Force (Join-Path $Work 'others') | Out-Null
    Copy-Item -LiteralPath $Personnel -Destination (Join-Path $Work 'others\Personnel') -Recurse
    $notes = Join-Path $Work 'notes.accdb'
    Set-Content -LiteralPath $notes -Value 'Not a database.'
    $fe = Join-Path $Work 'ExamGenerator.accdb'
    Copy-Item -LiteralPath $FrontEnd -Destination $fe

    $acc = New-Object -ComObject Access.Application
    $watch = Start-AccessWatch $acc -TimeoutSec 1200
    $acc.AutomationSecurity = 1     # let the app's VBA run
    $db = $acc.DBEngine.OpenDatabase((Get-Data 'older'))
    $rs = $db.OpenRecordset("SELECT SettingValue FROM tblSettings WHERE SettingKey='SchemaVersion'")
    $version = [int]$rs.Fields.Item('SettingValue').Value
    $rs.Close()
    $db.Execute("UPDATE tblSettings SET SettingValue='$($version - 1)' WHERE SettingKey='SchemaVersion'")
    $db.Close()
    $db = $acc.DBEngine.OpenDatabase((Get-Data 'newer'))
    $db.Execute("UPDATE tblSettings SET SettingValue='$($version + 1)' WHERE SettingKey='SchemaVersion'")
    $db.Close()
    $db = $acc.DBEngine.OpenDatabase((Get-Data 'web'))
    $db.Execute("INSERT INTO tblSettings (SettingKey, SettingValue) VALUES ('EgRolesVersion', '2')")
    $db.Close()
    $db = $acc.DBEngine.OpenDatabase((Get-Data 'norole'))
    $db.Execute('UPDATE tblPeople SET IsActive=False')
    $db.Close()
    $db = $acc.DBEngine.OpenDatabase((Get-Data 'oldrole'))
    $db.Execute('UPDATE tblPeople SET IsActive=False')
    $db.Execute("UPDATE tblSettings SET SettingValue='$($version - 1)' WHERE SettingKey='SchemaVersion'")
    $db.Close()
    $key = @(Get-Content -LiteralPath (Join-Path $Work 'others\Personnel\Personnel.key'))[0].Trim()
    $db = $acc.DBEngine.OpenDatabase((Get-People 'others'), $false, $false, ";PWD=$key")
    $db.Execute("UPDATE kit_person SET username='other' & person_id")
    $db.Close()
    foreach ($s in 'moved', 'older', 'oldrole') {
        $db = $acc.DBEngine.OpenDatabase((Get-People $s), $false, $false, ";PWD=$key")
        $db.Execute("UPDATE kit_person SET is_admin=True WHERE username='srivera'")
        $db.Close()
    }
    $db = $null; $rs = $null

    $at = 'opening the app'
    $acc.Visible = $true
    $errs = Get-Errors $BackEnd                             # what the copies hold too
    $acc.OpenCurrentDatabase($fe)
    $text = [IO.File]::ReadAllText((Join-Path $tools 'modDataFilesTest.bas')) -replace "`r?`n", "`r`n"
    $tmp = Join-Path $Work 'modDataFilesTest.txt'
    [IO.File]::WriteAllText($tmp, $text, [Text.Encoding]::ASCII)
    $acc.LoadFromText(5, 'modDataFilesTest', $tmp)          # acModule
    $bad = Test-AccessCompiles $acc $watch
    if ($bad) { throw "Compile error: $bad" }
    # The app's start-up macro does nothing when a script opens Access (modTrust.TrustStartup),
    # so open the splash as it would: that opens frmMain, which signs this account in.
    $acc.DoCmd.OpenForm('frmSplash')
    Wait-That { (Get-PageName) -eq 'pgDash' } 'the app opens and signs in' 120
    $me = [int]$acc.Run('SignedInPersonID')
    Set-OwnerPassword 'older' ''
    Set-OwnerPassword 'oldrole' ''

    $at = 'the page'
    Open-Page 'settings' 'pgMySettings'
    Test-That ((Get-Prop 'btnFiles' 'OnClick') -like '*datafiles*') 'My settings has a Data files button'
    Save-Screen '1-my-settings'
    Open-Page 'datafiles' 'pgDataFiles'
    $hasLib = [bool](Get-Linked 'kit_reference')
    $n = [int][string]$acc.Run('DfTestCards')
    $cards = @(for ($i = 1; $i -le $n; $i++) { Get-Prop "txtPath$i" 'Value' })
    Test-That ($n -eq $(if ($hasLib) { 3 } else { 2 })) "it has a card for each linked file ($n)"
    Test-That ($cards[0] -eq $BackEnd) "the first card shows the data file ($($cards[0]))"
    Test-That ($cards[1] -eq (Join-Path $Personnel 'Personnel_be.accdb')) "the second shows the Personnel file ($($cards[1]))"
    if ($hasLib) { Test-That ($cards[2] -eq (Join-Path $Personnel 'References_be.accdb')) "the third shows the Reference library ($($cards[2]))" }
    for ($i = 1; $i -le $cards.Count; $i++) {
        $s = Get-Prop "lblState$i" 'Caption'
        Test-That ($s -like 'Connected.*') "card $i says the file opens ($s)"
    }
    Test-That ((Get-Prop 'lblState1' 'Caption') -like "*Data version $version.*") 'and the data file''s version'
    Test-That ((Get-Prop 'alNote' 'Visible') -eq 'False') 'nothing under the cards needs a look'
    Save-Screen '2-data-files'

    $at = 'files to refuse'
    Test-Refused (Join-Path $Personnel 'Personnel_be.accdb') 'can''t be opened' 'the Personnel file as the data file'
    Test-Refused $notes 'can''t be opened' 'a file that isn''t a database'
    Test-Refused (Join-Path $Work 'gone.accdb') 'doesn''t exist' 'a file that isn''t there'
    Test-Refused (Get-Data 'newer') 'newer version' 'a data file for a newer version'
    Test-Refused (Get-Data 'web') 'web edition' 'a data file the web edition has taken over'
    Test-Refused (Get-Data 'oldrole') 'don''t have access' 'an older data file with no access'
    Test-That (-not (Test-Path -LiteralPath ((Get-Data 'oldrole') + ".v$($version - 1).bak"))) 'and it wasn''t updated'
    $said = Invoke-Change 'data' $BackEnd $true
    Test-That ($said -like 'MSG: *already uses*') 'the file it uses already changes nothing'
    $said = Invoke-Change 'data' '' $true
    Test-That ($said -eq '') 'cancelling the Open window changes nothing'
    $said = Invoke-Change 'data' (Get-Data 'moved') $false
    Test-That (($said -like 'ASK: *') -and (Test-AllLinked $BackEnd)) 'answering No changes nothing'

    $at = 'a data file that moved'
    $said = Invoke-Change 'data' (Get-Data 'moved') $true
    Test-That ($said -like "ASK: *$(Get-Data 'moved')*$(Get-People 'moved')*") 'the question names the data file and the Personnel file with it'
    Wait-Restart 1 (Get-Data 'moved') 'the app starts again on the data file picked, on the same page'
    Test-That (Test-AllLinked (Get-Data 'moved')) 'every table of the data file is linked to it'
    Test-That ((Get-Linked 'kit_person') -eq (Get-People 'moved') -and (Get-Linked 'kit_person_app') -eq (Get-People 'moved')) 'the Personnel file kept with it is used'
    if ($hasLib) { Test-That ((Get-Linked 'kit_reference') -eq (Join-Path $Work 'moved\Personnel\References_be.accdb')) 'and the Reference library beside that' }
    Test-That ([int]$acc.Run('SignedInPersonID') -eq $me) 'the same person is signed in'
    Test-That ((Get-Prop 'alNote' 'Visible') -eq 'True') 'the page says the file was changed'
    Save-Screen '3-after-a-change'

    $at = 'a data file with no access'
    $said = Invoke-Change 'data' (Get-Data 'norole') $true
    Close-Message '*access is turned off*' 'the app says why it can''t open with it'
    Wait-Restart 1 (Get-Data 'moved') 'and goes back to the data file it used before'
    Test-That ((Test-AllLinked (Get-Data 'moved')) -and (Get-Linked 'kit_person') -eq (Get-People 'moved')) 'with every link as it was'
    Test-That ((Read-App 'DataFilesTestLog') -like '*went back to the files it used before*') 'and says so'
    Test-That ((Get-Prop 'nb_dash' 'Visible' $true) -eq 'True') 'the sidebar shows the pages again'

    $at = 'an older data file'
    $said = Invoke-Change 'data' (Get-Data 'older') $true
    Test-That ($said -like 'ASK: *older version*') 'the question says an older data file will be updated'
    Wait-Restart 1 (Get-Data 'older') 'the app starts again on it'
    Test-That ([int]$acc.DLookup('SettingValue', 'tblSettings', "SettingKey='SchemaVersion'") -eq $version) 'it has been updated'
    Test-That (Test-Path -LiteralPath ((Get-Data 'older') + ".v$($version - 1).bak")) 'and backed up first'

    $at = 'the Personnel file'
    $said = Invoke-Change 'personnel' (Get-People 'others') $false
    Test-That ($said -like 'ASK: *different people*') 'a Personnel file with other people comes with a warning'
    Test-That ((Get-Linked 'kit_person') -eq (Get-People 'older')) 'and No keeps the one used now'
    $said = Invoke-Change 'personnel' (Get-Data 'moved') $true
    Test-That ($said -like 'MSG: *Nothing was changed*') 'a data file as the Personnel file is refused'
    $name = 'achen'
    $sme = [int]$acc.Run('PersonIdFor', [ref]$name)
    Set-Person $sme
    $said = Invoke-Change 'personnel' (Get-People 'moved') $true
    Test-That (($sme -gt 0) -and ($said -like 'MSG: *Only a Personnel admin*') -and (Get-Linked 'kit_person') -eq (Get-People 'older')) 'someone who isn''t a Personnel admin can''t change it'
    $said = Invoke-Change 'data' (Get-Data 'moved') $true
    Test-That (($said -like 'MSG: *Only a Personnel admin*still opens the old one*asks you for the new one*') -and (Test-AllLinked (Get-Data 'older'))) "nor the data file, and is told who can ($($said.Trim()))"
    $seen = @(for ($i = 1; $i -le $n; $i++) { Get-Prop "txtPath$i" 'Value' })
    $want = @((Get-Data 'older'), (Get-People 'older'))
    if ($hasLib) { $want += Get-Linked 'kit_reference' }
    Test-That (($seen -join '|') -eq ($want -join '|')) "but still sees each linked file ($($seen -join '; '))"
    Set-Person $me
    $said = Invoke-Change 'personnel' (Get-People 'moved') $true
    Test-That (($said -like 'ASK: *') -and ($said -notlike '*different people*')) 'a copy of the same Personnel file comes without one'
    Wait-Restart 2 (Get-People 'moved') 'the app starts again on it'
    Test-That ((Test-AllLinked (Get-Data 'older')) -and [int]$acc.Run('SignedInPersonID') -eq $me) 'the data file stays, and the same person is signed in from it'

    $at = 'a data file with no Personnel file beside it'
    $said = Invoke-Change 'data' (Get-Data 'far') $true
    Test-That ($said -like "ASK: *no Personnel file kept with it*$(Get-People 'moved')*") 'an admin is asked, with the Personnel file that stays in use named'
    Wait-Restart 1 (Get-Data 'far') 'the app starts again on it'
    Test-That ((Get-Linked 'kit_person') -eq (Get-People 'moved')) 'with that Personnel file'
    $said = Invoke-Change 'data' (Get-Data 'older') $true
    Wait-Restart 1 (Get-Data 'older') 'then on the older data file again'
    Test-That ((Get-Linked 'kit_person') -eq (Get-People 'moved')) 'with the Personnel file it was last used with, not the one beside it'
    $said = Invoke-Change 'personnel' (Get-People 'older') $true
    Wait-Restart 2 (Get-People 'older') 'which an admin can change'
    $nm = 'DataFilesKnown'
    $known = [string]$acc.Run('DataFilesKept', [ref]$nm)
    $gone = Join-Path $Work 'gone\Personnel\Personnel_be.accdb'
    $lost = $known.Replace("$(Get-Data 'far')|$(Get-People 'moved')|", "$(Get-Data 'far')|$gone|")
    [void]$acc.Run('DataFilesKeep', [ref]$nm, [ref]$lost)
    Test-That ($lost -ne $known) 'this copy remembers the Personnel file of the one with none beside it'
    Test-Refused (Get-Data 'far') $gone 'a data file whose own Personnel file can''t be opened, even for an admin,'
    [void]$acc.Run('DataFilesKeep', [ref]$nm, [ref]$known)
    $said = Invoke-Change 'data' (Get-Data 'far') $true
    Test-That ($said -like "ASK: *$(Get-People 'moved')*") 'going back to the one with none beside it names the Personnel file it was used with'
    Wait-Restart 1 (Get-Data 'far') 'the app starts again on it'
    Test-That ((Get-Linked 'kit_person') -eq (Get-People 'moved') -and (Get-Linked 'kit_person_app') -eq (Get-People 'moved')) 'and people sign in from that file, not the other site''s'

    $at = 'an admin signed in with a password'
    $name = 'srivera'
    $other = [int]$acc.Run('PersonIdFor', [ref]$name)
    Set-Person $other                                           # whose Windows account this isn't
    $said = Invoke-Change 'data' (Get-Data 'moved') $true
    Wait-Restart 1 (Get-Data 'moved') 'a change that keeps the Personnel file keeps them signed in'
    Test-That ([int](Read-App 'SignedInPersonID') -eq $other) 'as themselves'
    Test-Refused (Get-Data 'oldrole') 'no app password' 'an older data file whose Personnel file has none for the Windows account''s owner'
    $said = Invoke-Change 'data' (Get-Data 'older') $true
    Close-Message '*no app password*' 'one to a Personnel file where they could choose the Windows account''s owner''s password is stopped'
    Complete-SignIn $other 'and they are asked to sign in again'
    Wait-Restart 1 (Get-Data 'moved') 'which opens for them'
    Test-That ([int](Read-App 'SignedInPersonID') -eq $other) 'as themselves'
    Set-OwnerPassword 'older' ([string]$acc.DLookup('password_hash', 'kit_person', "person_id=$me"))
    $said = Invoke-Change 'data' (Get-Data 'older') $true
    Complete-SignIn $me 'once the owner has one, they get the sign-in screen, not the owner''s session'
    Wait-Restart 1 (Get-Data 'older') 'and the app goes on once someone has signed in'
    Test-That ((Get-Linked 'kit_person') -eq (Get-People 'older')) 'with the Personnel file this data file was used with'
    $said = Invoke-Change 'data' $BackEnd $true
    Wait-Restart 1 $BackEnd 'the owner gets back to the first data file without it'
    Test-That ((Get-Linked 'kit_person') -eq (Join-Path $Personnel 'Personnel_be.accdb')) 'and its Personnel file'

    $at = 'a change cut short'
    # As a crash in the middle leaves it: the note says "changing", two tables are linked to
    # the other file, and so is half of the Personnel file.
    $db = $acc.CurrentDb()
    foreach ($nm in 'tblExams', 'tblTopics') {
        $td = $db.TableDefs.Item($nm)
        $td.Connect = ";DATABASE=$(Get-Data 'moved')"
        $td.RefreshLink()
    }
    $db.TableDefs.Delete('kit_person_app')
    $td = $null; $db = $null
    $nm = 'DataFilesBefore'
    $note = "changing`ndata|$BackEnd`npersonnel|" + (Join-Path $Personnel 'Personnel_be.accdb')
    if ($hasLib) { $note += "`nlibrary|" + (Join-Path $Personnel 'References_be.accdb') }
    [void]$acc.Run('DataFilesKeep', [ref]$nm, [ref]$note)
    $none = ''; $yes = $true
    [void]$acc.Run('DataFilesTestPick', [ref]$none, [ref]$yes)
    $pg = 'datafiles'; $out = $false
    [void]$acc.Run('AppRestart', [ref]$pg, [ref]$out)
    Wait-That { (Read-App 'DataFilesTestLog') -like '*didn''t finish*went back*' } 'the next start says the change didn''t finish'
    Wait-Restart 1 $BackEnd 'and opens'
    Test-That ((Test-AllLinked $BackEnd) -and (Get-Linked 'kit_person_app') -eq (Join-Path $Personnel 'Personnel_be.accdb')) 'with every table linked to the files used before'

    $at = 'the end'
    foreach ($p in $BackEnd, (Get-Data 'moved'), (Get-Data 'older'), (Get-Data 'norole'), (Get-Data 'far')) {
        $new = (Get-Errors $p) - $errs
        Test-That ($new -eq 0) "nothing went into the error log of $p"
    }
    if ($script:fails -gt 0) {
        $id = $acc.DMax('id', 'error_log')
        if ($id -is [int]) { Write-Host "note  the last error logged: $($acc.DLookup('source', 'error_log', "id=$id")): $($acc.DLookup('description', 'error_log', "id=$id"))" }
    }

    # Last, because the app closes: it can't open with the new files, and the data file to go
    # back to is gone by then (the note is changed to name one that isn't there). No table may
    # move, or the next start would use one site's people with the other's data file.
    $at = 'files to go back to that are gone'
    $said = Invoke-Change 'data' (Get-Data 'norole') $true
    Wait-That { Test-FormOpen 'dlgMessage' } 'the app says why it can''t open'
    $nm = 'DataFilesBefore'
    $note = "changed`ndata|" + (Join-Path $Work 'gone\data\ExamGen_BE.accdb') + "`npersonnel|" + (Join-Path $Personnel 'Personnel_be.accdb')
    if ($hasLib) { $note += "`nlibrary|" + (Join-Path $Personnel 'References_be.accdb') }
    [void]$acc.Run('DataFilesKeep', [ref]$nm, [ref]$note)
    $name = 'dlgMessage'
    try { [void]$acc.Run('DfTestClose', [ref]$name) } catch { }     # Access may be gone before it answers
    $p = Get-Process -Id $watch.Pid -ErrorAction SilentlyContinue
    if ($p) { [void]$p.WaitForExit(30000) }
    $dialogs += @(Stop-AccessWatch $watch $acc)
    $acc = New-Object -ComObject Access.Application
    $watch = Start-AccessWatch $acc -TimeoutSec 300
    $db = $acc.DBEngine.OpenDatabase($fe, $false, $true)    # only looks: the app doesn't start
    Test-That (Test-AllLinked (Get-Data 'norole') $db) 'every table of the data file stays with the new one'
    Test-That ([string]$db.TableDefs.Item('kit_person').Connect -like "*DATABASE=$(Get-People 'norole')*") 'and so does the Personnel file, so they still belong together'
    Test-That ([string]$db.Properties.Item($nm).Value -eq $note) 'and the next start still knows which files to go back to'
    $db.Close()
}
catch {
    $script:fails++
    if ($watch -and $watch.Killed) { Write-Host "FAIL  Access was stopped at $at" }
    else { Write-Host "FAIL  stopped at ${at}: $($_.Exception.Message)" }
}
finally {
    $db = $null; $rs = $null; $c = $null
    if ($watch) { $dialogs += @(Stop-AccessWatch $watch $acc) }
    elseif ($acc) { try { $acc.Quit() } catch { } }
}
if ($dialogs) { $dialogs | ForEach-Object { Write-Host "FAIL  Access showed: $_" } }
if ($dialogs -or $script:fails -gt 0) { Write-Host 'Data files page: FAIL'; exit 1 }
Write-Host 'Data files page: PASS'
exit 0
