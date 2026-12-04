<#
  selfcheck.ps1  (bid-doc-builder)
  Run as the FIRST step of every use of this skill, before reading anything else.

  What it does:
    1. asks status.ps1 whether this machine is behind, has unpushed edits,
       or has skills that differ from the repo copy
    2. lists the exact files that differ (relative to this skill folder)
    3. if anything differs, runs sync-all.ps1 once and re-checks
    4. prints CHANGED FILES so the caller can re-read SKILL.md / references

  Never touches the project folder. Never edits skills directly: all writes
  go through sync-all.ps1, which backs up before replacing anything.

  Exit codes: 0 = ok (including "offline, carried on"), 2 = conflict, needs a human

  ASCII-only on purpose (Windows PowerShell 5.1 reads BOM-less files as ANSI).
#>
[CmdletBinding()]
param(
    [string]$SkillName = 'bid-doc-builder'
)

$ErrorActionPreference = 'Stop'

$repo = Join-Path $env:USERPROFILE 'Documents\workbuddy-skill-sync'
$statusPs1 = Join-Path $repo 'status.ps1'
$syncPs1 = Join-Path $repo 'sync-all.ps1'
$localSkill = Join-Path $env:USERPROFILE ('.workbuddy\skills\' + $SkillName)
$repoSkill = Join-Path $repo ('skills\' + $SkillName)

if (-not (Test-Path -LiteralPath $statusPs1)) {
    Write-Host 'SYNC skipped: workbuddy-skill-sync not found on this machine'
    exit 0
}

$excludes = @('_skillhub_meta.json', '*.log')

function Get-FileMap {
    param([string]$Root)
    $map = @{}
    if (-not (Test-Path -LiteralPath $Root)) { return $map }
    foreach ($f in (Get-ChildItem -LiteralPath $Root -Recurse -File -Force -ErrorAction SilentlyContinue)) {
        $skip = $false
        foreach ($pat in $excludes) {
            if ($pat.StartsWith('*.')) {
                if ($f.Name.EndsWith($pat.Substring(1), [System.StringComparison]::OrdinalIgnoreCase)) { $skip = $true; break }
            }
            elseif ($f.Name -eq $pat) { $skip = $true; break }
        }
        if ($skip) { continue }
        $rel = $f.FullName.Substring($Root.Length).TrimStart('\').Replace('\', '/')
        $map[$rel] = (Get-FileHash -LiteralPath $f.FullName -Algorithm SHA256).Hash
    }
    return $map
}

# Files that differ between the installed copy and the repo copy: added,
# removed or edited, in either direction.
function Compare-Skill {
    param([string]$LocalRoot, [string]$RepoRoot)
    $l = Get-FileMap $LocalRoot
    $r = Get-FileMap $RepoRoot
    $keys = @{}
    foreach ($k in $l.Keys) { $keys[$k] = $true }
    foreach ($k in $r.Keys) { $keys[$k] = $true }
    $out = @()
    foreach ($k in ($keys.Keys | Sort-Object)) {
        $lh = $l[$k]
        $rh = $r[$k]
        if ($lh -ne $rh) {
            if (-not $lh) { $out += ('only in repo: ' + $k) }
            elseif (-not $rh) { $out += ('only here:    ' + $k) }
            else { $out += ('edited:       ' + $k) }
        }
    }
    return $out
}

$out = & powershell -NoProfile -ExecutionPolicy Bypass -File $statusPs1 2>&1
$code = $LASTEXITCODE
foreach ($line in @($out)) { Write-Host ([string]$line) }

if ($code -eq 3) {
    Write-Host 'SYNC offline: cannot verify whether another machine pushed; carried on'
    exit 0
}

$before = @(Compare-Skill -LocalRoot $localSkill -RepoRoot $repoSkill)

if ($code -eq 2 -or $before.Count -gt 0) {
    Write-Host '--- running sync ---'
    $syncOut = & powershell -NoProfile -ExecutionPolicy Bypass -File $syncPs1 -IgnoreAppRunning 2>&1
    foreach ($line in @($syncOut)) {
        $t = [string]$line
        if ($t -match 'RESULT|conflict|pushed |pulled |offline|deleted') { Write-Host $t }
    }
    $resultLine = (@($syncOut) | Where-Object { [string]$_ -match 'RESULT' } | Select-Object -Last 1)
    if ($resultLine -and ([string]$resultLine) -match 'conflicts=(\d+)' -and [int]$Matches[1] -gt 0) {
        Write-Host 'SYNC conflict: another machine edited the same file; stop and ask the user'
        exit 2
    }
    if ($resultLine -and ([string]$resultLine) -match 'offline=True') {
        Write-Host 'SYNC offline: sync did not run; carried on with the current copy'
        exit 0
    }
}

$after = @(Compare-Skill -LocalRoot $localSkill -RepoRoot $repoSkill)

if ($before.Count -gt 0) {
    Write-Host 'CHANGED FILES (re-read SKILL.md or the reference before continuing):'
    foreach ($f in $before) { Write-Host ('  ' + $f) }
}
else {
    Write-Host 'SYNC ok: this copy is current'
}

if ($after.Count -gt 0) {
    Write-Host 'STILL DIFFERENT after sync (unresolved):'
    foreach ($f in $after) { Write-Host ('  ' + $f) }
    exit 2
}

exit 0
