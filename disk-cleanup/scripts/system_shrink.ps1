#requires -Version 5.1
<#
  system_shrink.ps1 -- elevated system-level space reclaim (Plan A: phases 2/3/4)

  Covers three things user-level cleaning cannot reach:
    -Drivers           DriverStore duplicate removal via pnputil (keep newest per INF)
    -ComponentStore    WinSxS superseded components via DISM (optional /ResetBase)
    -Logs              Windows event logs + Delivery Optimization cache

  DEFAULT IS DRY RUN. Pass -Apply to execute. Requires Administrator.

  Usage:
    .\system_shrink.ps1                              # dry run, all three
    .\system_shrink.ps1 -Apply                       # execute all three
    .\system_shrink.ps1 -Apply -Drivers              # only driver dedupe
    .\system_shrink.ps1 -Apply -ComponentStore -NoResetBase
    .\system_shrink.ps1 -Apply -Logs

  Real-world baseline (2026-10-29, this machine):
    Drivers          17 dup INF groups / 38 removable packages  -> 2.10 GB
    ComponentStore   WinSxS 12.00 GB                            -> 2-4 GB
    Logs             winevt\Logs 0.35 GB                        -> 0.35 GB

  NOTE: /ResetBase makes installed updates non-uninstallable. Choose deliberately.
#>
[CmdletBinding()]
param(
  [switch]$Apply,
  [switch]$Drivers,
  [switch]$ComponentStore,
  [switch]$Logs,
  [switch]$NoResetBase
)

$ErrorActionPreference = 'Continue'

function GB([double]$b) { "{0,8:N2} GB" -f ($b / 1GB) }

function Write-Head($t) {
  Write-Host ""
  Write-Host ("=" * 78) -ForegroundColor DarkCyan
  Write-Host $t -ForegroundColor Cyan
  Write-Host ("=" * 78) -ForegroundColor DarkCyan
}

$isAdmin = ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
$vol = Get-Volume -DriveLetter C
$freeBefore = $vol.SizeRemaining

Write-Head "SYSTEM SHRINK -- mode: $(if($Apply){'APPLY (WILL MODIFY SYSTEM)'}else{'DRY RUN (read-only)'})"
Write-Host ("  C: free before : {0}" -f (GB $freeBefore))
Write-Host ("  Elevated       : {0}" -f $isAdmin) -ForegroundColor $(if($isAdmin){'Green'}else{'Yellow'})

if (-not ($Drivers -or $ComponentStore -or $Logs)) {
  $Drivers = $ComponentStore = $Logs = $true
  Write-Host "  (no switch selected -> running all three)"
}

if ($Apply -and -not $isAdmin) {
  Write-Host ""
  Write-Host "  [ABORT] -Apply requires Administrator. Re-run from an elevated prompt." -ForegroundColor Red
  Write-Host "          This session cannot self-elevate: Start-Process -Verb RunAs is" -ForegroundColor Red
  Write-Host "          blocked by local security policy." -ForegroundColor Red
  exit 2
}

# ---------------------------------------------------------------- drivers
if ($Drivers) {
  Write-Head "PHASE 2  DriverStore duplicate removal"

  $raw = pnputil /enum-drivers 2>&1 | Out-String
  $blocks = $raw -split "(?m)^\s*$" | Where-Object { $_ -match '(Published Name|发布名称)' }

  $drv = foreach ($b in $blocks) {
    $oem = if ($b -match '(?:Published Name|发布名称)\s*:\s*(\S+)') { $matches[1] } else { $null }
    $inf = if ($b -match '(?:Original Name|原始名称)\s*:\s*(\S+)') { $matches[1] } else { $null }
    $ver = if ($b -match '(?:Driver Version|驱动程序版本)\s*:\s*(\S+)') { $matches[1] } else { '0' }
    if ($oem -and $inf) { [pscustomobject]@{ Oem = $oem; Inf = $inf; Ver = $ver } }
  }
  Write-Host ("  packages enumerated : {0}" -f $drv.Count)

  $groups = $drv | Group-Object Inf | Where-Object { $_.Count -gt 1 }
  Write-Host ("  duplicate INF groups: {0}" -f $groups.Count)

  $targets = @()
  foreach ($g in $groups) {
    $sorted = $g.Group | Sort-Object { try { [version]$_.Ver } catch { [version]'0.0.0.0' } }
    $keep = $sorted[-1]
    $drop = $sorted[0..($sorted.Count - 2)]
    Write-Host ("    {0,-26} keep {1} ({2})  drop {3}" -f $g.Name, $keep.Oem, $keep.Ver, ($drop.Oem -join ','))
    $targets += $drop
  }
  Write-Host ("  removable old packages: {0}" -f $targets.Count)

  if ($Apply) {
    $ok = 0; $fail = 0
    foreach ($d in $targets) {
      $null = pnputil /delete-driver $d.Oem /uninstall 2>&1
      if ($LASTEXITCODE -eq 0) { $ok++ }
      else {
        $fail++
        Write-Host ("    [in use / failed] {0} ({1})" -f $d.Oem, $d.Inf) -ForegroundColor DarkGray
      }
    }
    Write-Host ("  deleted {0}, skipped {1}" -f $ok, $fail) -ForegroundColor Green
  } else {
    Write-Host "  (dry run - nothing deleted)" -ForegroundColor Yellow
  }
}

# ---------------------------------------------------------------- WinSxS
if ($ComponentStore) {
  Write-Head "PHASE 3  WinSxS component store"

  $winsxs = Join-Path $env:SystemRoot 'WinSxS'
  if (Test-Path $winsxs) {
    $s = (Get-ChildItem $winsxs -Recurse -Force -File -ErrorAction SilentlyContinue |
          Measure-Object -Property Length -Sum).Sum
    Write-Host ("  WinSxS on-disk : {0}  (hard-linked, not all reclaimable)" -f (GB $s))
  }

  Write-Host "  -- AnalyzeComponentStore --" -ForegroundColor DarkGray
  & Dism.exe /Online /Cleanup-Image /AnalyzeComponentStore | Select-Object -Last 16

  if ($Apply) {
    if ($NoResetBase) {
      Write-Host "  -- StartComponentCleanup (update rollback PRESERVED) --" -ForegroundColor Yellow
      & Dism.exe /Online /Cleanup-Image /StartComponentCleanup
    } else {
      Write-Host "  -- StartComponentCleanup /ResetBase (IRREVERSIBLE) --" -ForegroundColor Red
      & Dism.exe /Online /Cleanup-Image /StartComponentCleanup /ResetBase
    }
  } else {
    Write-Host ("  (dry run - would run StartComponentCleanup{0})" -f $(if($NoResetBase){''}else{' /ResetBase'})) -ForegroundColor Yellow
  }
}

# ---------------------------------------------------------------- logs
if ($Logs) {
  Write-Head "PHASE 4  event logs + delivery optimization"

  $logDir = Join-Path $env:SystemRoot 'System32\winevt\Logs'
  if (Test-Path $logDir) {
    $s = (Get-ChildItem $logDir -Recurse -Force -File -ErrorAction SilentlyContinue |
          Measure-Object -Property Length -Sum).Sum
    Write-Host ("  event log dir : {0}" -f (GB $s))
  }

  if ($Apply) {
    $cleared = 0
    Get-WinEvent -ListLog * -ErrorAction SilentlyContinue |
      Where-Object { $_.RecordCount -gt 0 } |
      ForEach-Object {
        try {
          [void][System.Diagnostics.Eventing.Reader.EventLogSession]::GlobalSession.ClearLog($_.LogName)
          $cleared++
        } catch { }
      }
    Write-Host ("  logs cleared  : {0}" -f $cleared) -ForegroundColor Green
    if (Test-Path $logDir) {
      $s = (Get-ChildItem $logDir -Recurse -Force -File -ErrorAction SilentlyContinue |
            Measure-Object -Property Length -Sum).Sum
      Write-Host ("  event log dir : {0}" -f (GB $s))
    }
    try { Delete-DeliveryOptimizationCache -Force -ErrorAction Stop } catch { Write-Host "  [warn] DO cache: $($_.Exception.Message)" }
  } else {
    Write-Host "  (dry run - would clear all event logs + DO cache)" -ForegroundColor Yellow
  }
}

# ---------------------------------------------------------------- summary
Write-Head "SUMMARY"
$freeAfter = (Get-Volume -DriveLetter C).SizeRemaining
Write-Host ("  free before : {0}" -f (GB $freeBefore))
Write-Host ("  free after  : {0}" -f (GB $freeAfter))
Write-Host ("  delta       : {0}" -f (GB ($freeAfter - $freeBefore))) -ForegroundColor Green

if (-not $Apply) {
  Write-Host ""
  Write-Host "  DRY RUN COMPLETE - nothing was modified." -ForegroundColor Yellow
  Write-Host "  Re-run with -Apply from an ELEVATED prompt." -ForegroundColor Yellow
}
Write-Host ""
