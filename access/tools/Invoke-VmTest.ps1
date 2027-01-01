# One named test of the Exam Generator for the review VMs' test queue
# (.github/vm-tests.json; the runner is tools\review-vm-runner in
# navy-access-programs). Run from the repository's root, in Windows PowerShell 5.1:
#
#   access\tools\Invoke-VmTest.ps1 -Name <test> -Out <folder>
#
#   build      builds the front end with no data file: every module and form
#              compiles, and Access shows no dialog
#   seed       makes a new data file, seeds it with the demo data (no Word
#              documents), checks the seed's own checks passed and its Error log
#              is empty, then builds a front end linked to it, and checks on copies
#              that references come from the shared Reference library and the
#              pages that show them (tools\ref-checks.ps1), then on the front end
#              itself a new question's Topic list (tools\Test-TopicList.ps1), and
#              on copies the Data files page (tools\Test-DataFiles.ps1)
#   seed-docs  the same with the Word documents made (exam documents, page
#              markings), so Word must be installed, and then a second, empty data
#              file taken through the app's pages from nothing to an approved exam
#              (tools\Test-EmptyStart.ps1)
#   release    builds the locked .accde users get (build.ps1 -Release), which
#              also checks the release lock settings stick, then has this build open
#              a data file the last release made and used, as at a site that updates
#              (tools\Test-Upgrade.ps1; it takes that release from this clone's history)
#
# It writes only under -Out (the data file, the Personnel file and Reference
# library the seed makes beside it, the Word documents, the front end, the logs),
# apart from the scratch files the scripts it calls keep in TEMP and delete, and the
# app's own error log file when something fails. A rerun on the same folder starts clean. No step
# sends an email: the seed turns emails off for every made-up person, and the VMs
# run no Outlook tests.
# Exits 0 when the test passed, 1 when it failed; the last lines say why.
param(
    [Parameter(Mandatory = $true)]
    [ValidateSet('build', 'seed', 'seed-docs', 'release')]
    [string]$Name,
    [Parameter(Mandatory = $true)]
    [string]$Out
)
$ErrorActionPreference = 'Stop'
$access = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)
New-Item -ItemType Directory -Force -Path $Out | Out-Null
$Out = (Resolve-Path -LiteralPath $Out).Path
# A retest of the same commit reuses the folder: start from nothing, or the new
# data file would refuse to be made over the old one. A file still locked stops
# the test here, which is right.
foreach ($d in 'data', 'Personnel', 'fe', 'refcheck', 'datafiles', 'empty', 'ship', 'upgrade') {
    $p = Join-Path $Out $d
    if (Test-Path -LiteralPath $p) { Remove-Item -LiteralPath $p -Recurse -Force }
}

# Runs one of the app's scripts in its own PowerShell, so its exit code and
# every line it prints (to the log too) come back here. Returns the lines.
function Invoke-Step([string]$label, [string]$script, [string[]]$scriptArgs) {
    $log = Join-Path $Out ($label + '.log')
    Write-Host "== $label"
    $argList = @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', (Join-Path $access $script)) + $scriptArgs
    # Continue while it runs: under Stop, PowerShell 5.1 turns the first line the
    # script writes to stderr into an error that ends this one.
    $ErrorActionPreference = 'Continue'
    $lines = @(& powershell.exe @argList 2>&1 | ForEach-Object { [string]$_ })
    $code = $LASTEXITCODE
    $ErrorActionPreference = 'Stop'
    $lines | Set-Content -Path $log -Encoding UTF8
    $lines | ForEach-Object { Write-Host $_ }
    if ($code -ne 0) { Write-Host "FAIL: $label exited with $code (log: $log)"; exit 1 }
    return $lines
}

# Whether the output holds text. Spaces and line breaks are ignored on both sides,
# because the console may wrap a long report line anywhere.
function Expect([string[]]$lines, [string]$text, [string]$why) {
    $all = (($lines -join '') -replace '\s', '')
    if (-not $all.Contains(($text -replace '\s', ''))) { Write-Host "FAIL: $why (no '$text' in the output)"; exit 1 }
}

switch ($Name) {
    'build' {
        $l = Invoke-Step 'build' 'build.ps1' @('-OutDir', (Join-Path $Out 'fe'))
        Expect $l 'Built:' 'the build did not finish'
    }
    'release' {
        # On a new data file, as a release is built.
        $be = Join-Path $Out 'ship\ExamGen_BE.accdb'
        New-Item -ItemType Directory -Force -Path (Split-Path -Parent $be) | Out-Null
        $l = Invoke-Step 'new-backend' 'backend\new-backend.ps1' @('-Path', $be)
        Expect $l 'Created:' 'the data file was not made'
        $l = Invoke-Step 'build-release' 'build.ps1' @('-OutDir', (Join-Path $Out 'fe'), '-BackEnd', $be, '-Release')
        Expect $l 'Built:' 'the build did not finish'
        if (-not (Test-Path (Join-Path $Out 'fe\ExamGenerator.accde'))) { Write-Host 'FAIL: no ExamGenerator.accde was made'; exit 1 }
        # A site's copies can't reach the data file the release was built on, so it goes.
        Remove-Item -LiteralPath (Join-Path $Out 'ship') -Recurse -Force
        # Pictures are left in <Out>\upgrade\screens.
        New-Item -ItemType Directory -Force -Path (Join-Path $Out 'upgrade') | Out-Null
        $l = Invoke-Step 'upgrade' 'tools\Test-Upgrade.ps1' @('-FrontEnd', (Join-Path $Out 'fe'), '-Work', (Join-Path $Out 'upgrade'))
        Expect $l 'Upgrade: PASS' 'the last release''s data file did not upgrade cleanly'
    }
    default {
        # seed and seed-docs. The Personnel file is made in <Out>\Personnel, beside
        # the data file's folder, with this Windows account as its admin.
        $be = Join-Path $Out 'data\ExamGen_BE.accdb'
        New-Item -ItemType Directory -Force -Path (Split-Path -Parent $be) | Out-Null
        $l = Invoke-Step 'new-backend' 'backend\new-backend.ps1' @('-Path', $be)
        Expect $l 'Created:' 'the data file was not made'
        $seedArgs = @('-BackEnd', $be)
        if ($Name -eq 'seed') { $seedArgs += '-NoDocs' }
        $l = Invoke-Step 'seed' 'tools\seed-demo.ps1' $seedArgs
        Expect $l 'Seeded:' 'the seed did not finish'
        Expect $l 'Open topic checks: PASS' 'the seed''s open topic checks did not pass'
        Expect $l 'Error log rows: 0.' 'the seed left rows in the Error log'
        if ($Name -eq 'seed-docs') {
            # A Word failure is reported in the seed's lines, not as an error, so
            # check the documents themselves: the seed approves four exams (E1 to E4).
            if (@($l | Where-Object { $_ -cmatch 'FAILED' }).Count -gt 0) { Write-Host 'FAIL: the seed could not make a Word document (FAILED in its report)'; exit 1 }
            $docDir = Join-Path $Out 'data\Exam documents'
            $docs = @(Get-ChildItem -LiteralPath $docDir -Filter *.docx -ErrorAction SilentlyContinue)
            if ($docs.Count -lt 4) { Write-Host "FAIL: $($docs.Count) Word documents in $docDir; the seed makes 4 (E1 to E4)"; exit 1 }
        }
        $l = Invoke-Step 'build' 'build.ps1' @('-OutDir', (Join-Path $Out 'fe'), '-BackEnd', $be)
        Expect $l 'Built:' 'the build did not finish'
        $l = Invoke-Step 'ref-checks' 'tools\ref-checks.ps1' @('-BackEnd', $be, '-Personnel', (Join-Path $Out 'Personnel\Personnel_be.accdb'),
            '-Work', (Join-Path $Out 'refcheck'), '-FrontEnd', (Join-Path $Out 'fe\ExamGenerator.accdb'))
        Expect $l 'Reference library checks: PASS' 'the Reference library checks did not pass'
        Expect $l 'Reference pages: PASS' 'the pages that show references did not pass'
        # A picture of the open list is left in <Out>\topic-list.png.
        $l = Invoke-Step 'topic-list' 'tools\Test-TopicList.ps1' @('-FrontEnd', (Join-Path $Out 'fe\ExamGenerator.accdb'), '-Out', $Out)
        Expect $l 'Topic list: PASS' 'the Topic list check did not pass'
        # Pictures of the page are left in <Out>\datafiles\screens.
        $l = Invoke-Step 'data-files' 'tools\Test-DataFiles.ps1' @('-FrontEnd', (Join-Path $Out 'fe\ExamGenerator.accdb'), '-BackEnd', $be,
            '-Personnel', (Join-Path $Out 'Personnel'), '-Work', (Join-Path $Out 'datafiles'))
        Expect $l 'Data files page: PASS' 'the Data files page checks did not pass'
        if ($Name -eq 'seed-docs') {
            # From nothing: a new data file, no Personnel file, and the app's own pages. Pictures
            # are left in <Out>\empty\screens, the exam in <Out>\empty\exam.docx.
            $be = Join-Path $Out 'empty\data\ExamGen_BE.accdb'
            New-Item -ItemType Directory -Force -Path (Split-Path -Parent $be) | Out-Null
            $l = Invoke-Step 'empty-backend' 'backend\new-backend.ps1' @('-Path', $be)
            Expect $l 'Created:' 'the empty data file was not made'
            $l = Invoke-Step 'empty-build' 'build.ps1' @('-OutDir', (Join-Path $Out 'empty\fe'), '-BackEnd', $be)
            Expect $l 'Built:' 'the build on the empty data file did not finish'
            $l = Invoke-Step 'empty-start' 'tools\Test-EmptyStart.ps1' @('-FrontEnd', (Join-Path $Out 'empty\fe\ExamGenerator.accdb'), '-BackEnd', $be,
                '-Work', (Join-Path $Out 'empty'))
            Expect $l 'Empty start: PASS' 'the walk from an empty data file to an approved exam did not pass'
        }
    }
}
Write-Host "PASS: $Name"
exit 0
