<#
wb_slim.ps1 - WorkBuddy runtime residue slimming (plan A)
Part of skill: disk-cleanup (C:\Users\张谦\AISkills\disk-cleanup)

WHITELIST ONLY. Only the categories listed in $CATS below can ever be touched.
Protected (never touched): binaries, skills, plugins, projects, blobs, app,
workspace, memory, claw-state, and any project-level .workbuddy folder.

Safety model:
  1. -DryRun reports only, changes nothing.
  2. Real run MOVES old files to -TrashRoot\<date>\<category>\<relative path>.
     Restore = copy the subtree back. Nothing is shredded and nothing is compressed
     (Add-Type is blocked by the host policy, so no zip API is used here).
  3. Files newer than the per-category retention window are never selected.
  4. Locked / in-use files are skipped, never forced.
  5. Trash folders older than -TrashKeepDays are purged.

Usage:
  powershell -File wb_slim.ps1 -DryRun
  powershell -File wb_slim.ps1
  powershell -File wb_slim.ps1 -Only file-history -DryRun
#>

[CmdletBinding()]
param(
    [switch]$DryRun,
    [string]$Root       = (Join-Path $env:USERPROFILE '.workbuddy'),
    [string]$TrashRoot  = 'D:\_wb_trash',
    # retention in days, per category
    [int]$LogDays       = 3,
    [int]$TraceDays     = 3,
    [int]$SnapDays      = 3,
    [int]$CacheDays     = 3,
    [int]$ChangesDays   = 7,
    [int]$FileHistDays  = 7,
    [int]$ClipDays      = 7,
    [int]$AuditDays     = 7,
    [int]$TrashKeepDays = 60,
    # optional: only process these categories (comma separated), default = all
    [string[]]$Only     = @()
)

$ErrorActionPreference = 'Continue'
# -File invocation passes "a,b" as ONE string -> normalise to a real array
if ($Only.Count -eq 1 -and $Only[0] -like '*,*') { $Only = $Only[0] -split ',' }
$Only = @($Only | ForEach-Object { $_.Trim() } | Where-Object { $_ -ne '' })
$stamp   = Get-Date -Format 'yyyy-MM-dd'
$hhmmss  = Get-Date -Format 'HHmmss'
$now     = Get-Date
$report  = New-Object System.Collections.ArrayList

function Add-Report([string]$line) {
    [void]$report.Add($line)
    Write-Output $line
}

$CATS = @(
    @{ Name = 'logs';             Days = $LogDays },
    @{ Name = 'traces';           Days = $TraceDays },
    @{ Name = 'shell-snapshots';  Days = $SnapDays },
    @{ Name = 'cache';            Days = $CacheDays },
    @{ Name = 'changes-detail';   Days = $ChangesDays },
    @{ Name = 'file-history';     Days = $FileHistDays },
    @{ Name = 'clipboard-images'; Days = $ClipDays },
    @{ Name = 'audit-log';        Days = $AuditDays }
)

# hard denylist - defence in depth, even if $CATS is edited
$DENY = @('binaries','skills','plugins','projects','blobs','app','workspace','memory','claw-state')

$rootFull = (Resolve-Path -LiteralPath $Root -ErrorAction Stop).Path.TrimEnd('\')

$freeBefore = (Get-PSDrive C).Free
$modeTxt = 'REAL'
if ($DryRun) { $modeTxt = 'DRY-RUN (read only)' }
Add-Report ("MODE      : " + $modeTxt)
Add-Report ("ROOT      : " + $rootFull)
Add-Report ("TRASHROOT : " + $TrashRoot)
Add-Report ("C: free   : " + [math]::Round($freeBefore/1GB,2) + " GB")
Add-Report "------------------------------------------------------------"

if (-not $DryRun) {
    Write-Output "############################################################"
    Write-Output "# WARNING: files will be MOVED off C: into the trash folder."
    Write-Output ("# Restore = copy back from " + $TrashRoot + "\" + $stamp + "\")
    Write-Output "############################################################"
}

$grandTotalMB = 0.0
$grandFiles   = 0
$skippedLock  = 0
$catSummary   = @()

foreach ($cat in $CATS) {
    $name = $cat.Name
    if ($DENY -contains $name) { Add-Report ("SKIP-DENY $name"); continue }
    if ($Only.Count -gt 0 -and -not ($Only -contains $name)) { continue }
    $catPath = Join-Path $rootFull $name
    if (-not (Test-Path -LiteralPath $catPath)) { continue }

    $cutoff = $now.AddDays(-1 * $cat.Days)
    $files = @(Get-ChildItem -LiteralPath $catPath -Recurse -File -Force -ErrorAction SilentlyContinue |
               Where-Object { $_.LastWriteTime -lt $cutoff -and $_.Name -notlike '*.tmp-*' })

    if ($files.Count -eq 0) {
        $catSummary += [PSCustomObject]@{ Cat=$name; Days=$cat.Days; Files=0; MB=0.0; Status='nothing' }
        Add-Report ("[-- ] {0,-18} >{1,2}d       0 MB      0 files" -f $name, $cat.Days)
        continue
    }

    $sizeMB = [math]::Round((($files | Measure-Object Length -Sum).Sum)/1MB, 1)
    $grandTotalMB += $sizeMB
    $grandFiles   += $files.Count

    if ($DryRun) {
        $catSummary += [PSCustomObject]@{ Cat=$name; Days=$cat.Days; Files=$files.Count; MB=$sizeMB; Status='would-clean' }
        Add-Report ("[DRY] {0,-18} >{1,2}d  {2,7} MB  {3,5} files" -f $name, $cat.Days, $sizeMB, $files.Count)
        continue
    }

    # ---- real run: move to trash, preserving relative path ----
    $destBase = Join-Path (Join-Path $TrashRoot $stamp) $name
    if (-not (Test-Path -LiteralPath $destBase)) {
        New-Item -ItemType Directory -Path $destBase -Force | Out-Null
    }

    $moved = 0
    $movedBytes = 0
    foreach ($f in $files) {
        $rel = $f.FullName.Substring($catPath.Length).TrimStart('\')
        $dst = Join-Path $destBase $rel
        $dstDir = Split-Path -Parent $dst
        try {
            if (-not (Test-Path -LiteralPath $dstDir)) {
                New-Item -ItemType Directory -Path $dstDir -Force -ErrorAction Stop | Out-Null
            }
            $sz = $f.Length
            Move-Item -LiteralPath $f.FullName -Destination $dst -Force -ErrorAction Stop
            $moved++
            $movedBytes += $sz
        } catch {
            $skippedLock++
        }
    }

    # drop now-empty sub folders left behind (only inside this category)
    Get-ChildItem -LiteralPath $catPath -Recurse -Directory -Force -ErrorAction SilentlyContinue |
        Sort-Object { $_.FullName.Length } -Descending |
        ForEach-Object {
            try {
                if (-not (Get-ChildItem -LiteralPath $_.FullName -Force -ErrorAction SilentlyContinue)) {
                    Remove-Item -LiteralPath $_.FullName -Force -ErrorAction Stop
                }
            } catch { }
        }

    $catSummary += [PSCustomObject]@{ Cat=$name; Days=$cat.Days; Files=$moved; MB=[math]::Round($movedBytes/1MB,1); Status='cleaned' }
    Add-Report ("[OK ] {0,-18} >{1,2}d  {2,7} MB  {3,5}/{4,5} moved" -f $name, $cat.Days, [math]::Round($movedBytes/1MB,1), $moved, $files.Count)
}

Add-Report "------------------------------------------------------------"
$freeAfter = (Get-PSDrive C).Free
Add-Report ("SELECTED  : " + [math]::Round($grandTotalMB,1) + " MB / " + $grandFiles + " files")
$doneMB = [math]::Round((($catSummary | Measure-Object MB -Sum).Sum),1)
if (-not $DryRun) { Add-Report ("RECLAIMED : " + $doneMB + " MB") }
if ($skippedLock -gt 0) { Add-Report ("LOCKED    : " + $skippedLock + " files skipped (in use, caught next run)") }
Add-Report ("C: free   : " + [math]::Round($freeAfter/1GB,2) + " GB  (delta " + [math]::Round(($freeAfter-$freeBefore)/1MB,1) + " MB)")

# ---- purge old trash ----
if (-not $DryRun -and (Test-Path -LiteralPath $TrashRoot)) {
    $oldCut = $now.AddDays(-1 * $TrashKeepDays)
    $oldDirs = @(Get-ChildItem -LiteralPath $TrashRoot -Directory -ErrorAction SilentlyContinue |
                 Where-Object { $_.LastWriteTime -lt $oldCut })
    if ($oldDirs.Count -gt 0) {
        foreach ($od in $oldDirs) { try { Remove-Item -LiteralPath $od.FullName -Recurse -Force -ErrorAction Stop } catch { } }
        Add-Report ("TRASH     : purged " + $oldDirs.Count + " trash folders older than " + $TrashKeepDays + " days")
    }
}

# ---- write report file ----
try {
    $repDir = Join-Path $TrashRoot $stamp
    if (-not (Test-Path -LiteralPath $repDir)) { New-Item -ItemType Directory -Path $repDir -Force | Out-Null }
    $repPath = Join-Path $repDir ("wb_slim_report_{0}.txt" -f $hhmmss)
    ($report -join "`r`n") | Set-Content -LiteralPath $repPath -Encoding UTF8
    Write-Output ("report -> " + $repPath)
} catch { Write-Output ("report write failed: " + $_.Exception.Message) }

$catSummary | Format-Table -AutoSize
