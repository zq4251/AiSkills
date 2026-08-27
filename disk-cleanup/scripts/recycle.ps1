<#
.SYNOPSIS
    Safely move files/folders into the Windows Recycle Bin (never permanently delete).

.DESCRIPTION
    This helper is the ONLY destructive primitive used by the disk-cleanup skill.
    It uses Microsoft.VisualBasic.FileIO.FileSystem (DeleteFile / DeleteDirectory with
    RecycleOption.SendToRecycleBin) so items always go to the Recycle Bin and can be
    restored, instead of being permanently erased with rm -rf.

    Safety guarantees:
      - No-Go Zones are refused outright (Windows, Program Files, System32,
        System Volume Information, Recovery, pagefile/hiberfil, Desktop,
        Downloads, Documents, the user Home dir).
      - Optional backup via robocopy before recycling personal-dir items.
      - Each path is processed individually so one failure cannot cascade.
      - After recycling, the path is verified to no longer exist.

.PARAMETER Path
    One or more file/folder paths to move to the Recycle Bin.

.PARAMETER Backup
    If set, copy each item to -BackupDir with robocopy before recycling.

.PARAMETER BackupDir
    Destination for backups when -Backup is used. Defaults to
    $env:TEMP\disk-cleanup-backup.

.PARAMETER DryRun
    Report what WOULD be recycled without touching anything.

.EXAMPLE
    .\recycle.ps1 -Path "C:\Users\me\AppData\Local\Temp\old.tmp"
    .\recycle.ps1 -Path "C:\Users\me\AppData\Local\Temp\*"  # NOT ALLOWED - use explicit items
#>

[CmdletBinding()]
param(
    [Parameter(Mandatory = $true, ValueFromPipeline = $true, ValueFromPipelineByPropertyName = $true)]
    [string[]] $Path,

    [switch] $Backup,
    [string] $BackupDir = "$env:TEMP\disk-cleanup-backup",

    [switch] $DryRun
)

$ErrorActionPreference = 'Stop'

# ---------------------------------------------------------------------------
# No-Go Zones: never ever recycle (or recurse into) these.
# ---------------------------------------------------------------------------
$NoGoRoots = @(
    $env:SystemRoot,                                   # C:\Windows
    [System.IO.Path]::Combine($env:SystemDrive, 'Program Files'),
    [System.IO.Path]::Combine($env:SystemDrive, 'Program Files (x86)'),
    [System.IO.Path]::Combine($env:SystemDrive, 'ProgramData'),
    [System.IO.Path]::Combine($env:SystemDrive, 'System32'),
    [System.IO.Path]::Combine($env:SystemDrive, 'Windows'),
    [System.IO.Path]::Combine($env:SystemDrive, 'Recovery'),
    [System.IO.Path]::Combine($env:SystemDrive, 'System Volume Information'),
    [System.IO.Path]::Combine($env:USERPROFILE, 'Desktop'),
    [System.IO.Path]::Combine($env:USERPROFILE, 'Downloads'),
    [System.IO.Path]::Combine($env:USERPROFILE, 'Documents'),
    $env:USERPROFILE
)

function Test-NoGo {
    param([string] $p)
    $resolved = $null
    try { $resolved = (Resolve-Path -LiteralPath $p -ErrorAction Stop).ProviderPath } catch { return $false }
    foreach ($root in $NoGoRoots) {
        if (-not $root) { continue }
        if ($resolved -eq $root) { return $true }
        # directory containment check
        if ($resolved.Length -gt $root.Length -and $resolved.StartsWith($root, [System.StringComparison]::OrdinalIgnoreCase)) {
            $after = $resolved[$root.Length]
            if ($after -eq [System.IO.Path]::DirectorySeparatorChar -or $after -eq [System.IO.Path]::AltDirectorySeparatorChar) {
                return $true
            }
        }
    }
    return $false
}

# ---------------------------------------------------------------------------
# Send-to-Recycle-Bin using Microsoft.VisualBasic (no C# compilation needed,
# avoids the "environment block too large" issue with Add-Type)
# ---------------------------------------------------------------------------
Add-Type -AssemblyName Microsoft.VisualBasic

function Move-ToRecycleBin {
    param([string] $itemPath)
    # DeleteDirectory / DeleteFile with RecycleOption.SendToRecycleBin and
    # UIOption.OnlyErrorDialogs (silent unless something goes wrong).
    if (Test-Path -LiteralPath $itemPath -PathType Container) {
        [Microsoft.VisualBasic.FileIO.FileSystem]::DeleteDirectory(
            $itemPath,
            [Microsoft.VisualBasic.FileIO.UIOption]::OnlyErrorDialogs,
            [Microsoft.VisualBasic.FileIO.RecycleOption]::SendToRecycleBin
        )
    } else {
        [Microsoft.VisualBasic.FileIO.FileSystem]::DeleteFile(
            $itemPath,
            [Microsoft.VisualBasic.FileIO.UIOption]::OnlyErrorDialogs,
            [Microsoft.VisualBasic.FileIO.RecycleOption]::SendToRecycleBin
        )
    }
}

# ---------------------------------------------------------------------------
# Main loop
# ---------------------------------------------------------------------------
$ok = 0; $skip = 0; $fail = 0

if ($Backup) {
    if (-not (Test-Path -LiteralPath $BackupDir)) {
        New-Item -ItemType Directory -Path $BackupDir -Force | Out-Null
    }
}

foreach ($raw in $Path) {
    $item = $raw.Trim().TrimEnd('*')  # guard against wildcard trailing chars
    if ([string]::IsNullOrWhiteSpace($item)) { continue }

    # Resolve to a real path
    $resolved = $null
    try { $resolved = (Resolve-Path -LiteralPath $item -ErrorAction Stop).ProviderPath }
    catch {
        Write-Output "[SKIP] $item :: 路径不存在或无法解析"
        $skip++
        continue
    }

    if (Test-NoGo -p $resolved) {
        Write-Output "[SKIP] $resolved :: 命中 No-Go Zone，禁止操作"
        $skip++
        continue
    }

    if ($DryRun) {
        Write-Output "[DRYRUN] $resolved :: 将移入回收站（不执行）"
        continue
    }

    # Optional backup for items inside user profile
    if ($Backup -and $resolved.StartsWith($env:USERPROFILE, [System.StringComparison]::OrdinalIgnoreCase)) {
        $stamp = Get-Date -Format 'yyyyMMdd-HHmmss'
        $dest = Join-Path $BackupDir ($stamp + '_' + (Split-Path $resolved -Leaf))
        try {
            robocopy.exe "$resolved" "$dest" /E /COPYALL /R:1 /W:1 /NFL /NDL /NJH /NJS | Out-Null
            Write-Output "[BACKUP] $resolved -> $dest"
        } catch {
            Write-Output "[SKIP] $resolved :: 备份失败，已跳过以防数据丢失: $_"
            $skip++
            continue
        }
    }

        try {
            Move-ToRecycleBin -itemPath $resolved
            # verify removal
            if (Test-Path -LiteralPath $resolved) {
                Write-Output "[FAIL] $resolved :: 已调用回收但仍存在（可能被占用）"
                $fail++
            } else {
                Write-Output "[OK] $resolved :: 已移入回收站"
                $ok++
            }
        } catch {
            Write-Output "[FAIL] $resolved :: 回收操作异常: $_"
            $fail++
        }
}

Write-Output "[SUMMARY] OK=$ok SKIP=$skip FAIL=$fail"
exit 0
