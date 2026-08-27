<#
.SYNOPSIS
    Read-only disk analysis helper for the disk-cleanup skill.

.DESCRIPTION
    Produces a structured, human-readable report of disk space usage and
    cleanup candidates. This script NEVER deletes or modifies anything.

    Default (fast) scan:
      - Drive overview (used / free / total)
      - Temp / cache / recycle-bin sizes for known Windows locations
    -ScanTop (slow): top-level directory full recursion per directory

    Optional deep scans (opt-in via switches, can be slow):
      - -ScanDuplicates <dir> : hash files in a dir, list duplicate groups
      - -ScanLarge [-BigGB 1] [-TopN 20] : largest files on the drive
      - -ScanEmpty : zero-byte files and empty folders
      - -ScanBrokenLinks : reparse points pointing to missing targets

.PARAMETER Drive
    Drive letter, e.g. "C". Defaults to the system drive.

.PARAMETER ReportPath
    If set, also write the report as Markdown to this file.

.EXAMPLE
    .\scan.ps1 -Drive C
    .\scan.ps1 -Drive D -ScanLarge -BigGB 2 -TopN 30
    .\scan.ps1 -Drive C -ScanDuplicates "D:\Photos" -ScanEmpty
#>

[CmdletBinding()]
param(
    [string] $Drive = ($env:SystemDrive[0]),
    [string] $ReportPath,
    [string] $ScanDuplicates,
    [switch] $ScanTop,
    [switch] $ScanLarge,
    [double] $BigGB = 1,
    [int] $TopN = 20,
    [switch] $ScanEmpty,
    [switch] $ScanBrokenLinks
)

$ErrorActionPreference = 'SilentlyContinue'
$root = "$($Drive):\"

function fmt($bytes) {
    if ($null -eq $bytes) { return 'n/a' }
    $b = [double]$bytes
    $units = @('B', 'KB', 'MB', 'GB', 'TB', 'PB')
    $i = 0
    while ($b -ge 1024 -and $i -lt ($units.Length - 1)) { $b /= 1024; $i++ }
    return ('{0:N2} {1}' -f $b, $units[$i])
}

function dirSize($path) {
    $files = Get-ChildItem -LiteralPath $path -Recurse -File -Force -ErrorAction SilentlyContinue
    $sum = 0
    foreach ($f in $files) { $sum += $f.Length }
    return $sum
}

$lines = @()
$lines += "# Disk Cleanup Scan Report — ${Drive}:  ($(Get-Date -Format 'yyyy-MM-dd HH:mm'))"
$lines += ''

# ---- Drive overview ----
$lines += '## 1. 磁盘总览'
try {
    $d = Get-PSDrive -Name $Drive -ErrorAction Stop
    $used = $d.Used; $free = $d.Free; $total = $used + $free
    $pct = if ($total -gt 0) { '{0:N1}%' -f (100 * $used / $total) } else { 'n/a' }
    $lines += ("- 总容量: {0}" -f (fmt $total))
    $lines += ("- 已使用: {0} ({1})" -f (fmt $used), $pct)
    $lines += ("- 可用:   {0}" -f (fmt $free))
} catch {
    $lines += "- 无法读取驱动器信息: $_"
}
$lines += ''

# ---- Top-level dirs (opt-in, slow) ----
if ($ScanTop) {
    $lines += '## 2. 顶层目录体积（-ScanTop，全递归，较慢）'
    Write-Warning '正在全递归统计顶层目录体积，这可能需要几分钟...'
    $top = @()
    foreach ($d in Get-ChildItem -LiteralPath $root -Directory -Force -ErrorAction SilentlyContinue) {
        $sz = dirSize $d.FullName
        $top += [PSCustomObject]@{ Name = $d.Name; Path = $d.FullName; Size = $sz }
    }
    $top = $top | Sort-Object Size -Descending
    foreach ($t in $top) {
        $lines += ("- {0,-28} {1}" -f $t.Name, (fmt $t.Size))
    }
} else {
    $lines += '## 2. 顶层目录体积（跳过，加 -ScanTop 开启全递归扫描）'
}
$lines += ''

# ---- Known temp / cache / recycle targets ----
$lines += '## 3. 已知临时文件 / 缓存 / 回收站'
$candidates = @(
    @{ Label = '用户 Temp';            Path = $env:TEMP },
    @{ Label = '系统 Temp';            Path = "$env:SystemRoot\Temp" },
    @{ Label = '回收站 ($RECYCLE.BIN)'; Path = "$root`$RECYCLE.BIN" },
    @{ Label = 'NVIDIA DXCache';       Path = "$env:LOCALAPPDATA\NVIDIA\DXCache" },
    @{ Label = 'NVIDIA GLCache';       Path = "$env:LOCALAPPDATA\NVIDIA\GLCache" },
    @{ Label = 'NVIDIA Downloader';    Path = "$env:ProgramData\NVIDIA Corporation\Downloader" },
    @{ Label = 'Chrome Cache';         Path = "$env:LOCALAPPDATA\Google\Chrome\User Data\Default\Cache" },
    @{ Label = 'Edge Cache';           Path = "$env:LOCALAPPDATA\Microsoft\Edge\User Data\Default\Cache" },
    @{ Label = 'CrashDumps';           Path = "$env:LOCALAPPDATA\CrashDumps" },
    @{ Label = 'Windows Update 下载';  Path = "$env:SystemRoot\SoftwareDistribution\Download" },
    @{ Label = 'Steam 下载中';         Path = "$env:ProgramFiles\Steam\steamapps\downloading" }
)
foreach ($c in $candidates) {
    if (Test-Path -LiteralPath $c.Path) {
        $sz = dirSize $c.Path
        $lines += ("- {0,-24} {1,-14} {2}" -f $c.Label, (fmt $sz), $c.Path)
    }
}
$lines += ''

# ---- Deep: duplicates ----
if ($ScanDuplicates) {
    $lines += "## 4. 重复文件（按哈希，扫描目录: $ScanDuplicates）"
    if (Test-Path -LiteralPath $ScanDuplicates) {
        $groups = Get-ChildItem -LiteralPath $ScanDuplicates -Recurse -File -Force -ErrorAction SilentlyContinue |
            Group-Object Length |
            Where-Object { $_.Count -gt 1 } |
            ForEach-Object {
                $_.Group | Get-FileHash -Algorithm SHA256 -ErrorAction SilentlyContinue
            } |
            Group-Object Hash |
            Where-Object { $_.Count -gt 1 }

        if ($groups) {
            $groups = $groups | Sort-Object { ($_.Group | Measure-Object -Property Length -Sum).Sum } -Descending
            $dupTotal = 0
            foreach ($g in $groups) {
                $sz = ($g.Group | Select-Object -First 1).Hash
                $waste = (($g.Group | Measure-Object -Property Length -Sum).Sum) - ($g.Group | Select-Object -First 1).Length
                $dupTotal += $waste
                $lines += ("- 重复组 {0} 个文件, 可释放 {1}" -f $g.Count, (fmt $waste))
                foreach ($f in $g.Group) { $lines += ("    - {0}" -f $f.Path) }
            }
            $lines += ("- 重复文件合计可释放: {0}" -f (fmt $dupTotal))
        } else {
            $lines += '- 未检测到重复文件。'
        }
    } else {
        $lines += "- 目录不存在: $ScanDuplicates"
    }
    $lines += ''
}

# ---- Deep: large files ----
if ($ScanLarge) {
    $lines += "## 5. 大文件 (>= $(fmt ([long]($BigGB * 1GB))), 前 $TopN 个)"
    $big = Get-ChildItem -LiteralPath $root -Recurse -File -Force -ErrorAction SilentlyContinue |
        Where-Object { $_.Length -ge ([long]($BigGB * 1GB)) } |
        Sort-Object Length -Descending | Select-Object -First $TopN
    foreach ($f in $big) {
        $lines += ("- {0,-14} {1}" -f (fmt $f.Length), $f.FullName)
    }
    if (-not $big) { $lines += '- 未找到符合条件的大文件。' }
    $lines += ''
}

# ---- Deep: empty files / folders ----
if ($ScanEmpty) {
    $lines += '## 6. 空文件 / 空文件夹'
    $emptyFiles = Get-ChildItem -LiteralPath $root -Recurse -File -Force -ErrorAction SilentlyContinue |
        Where-Object { $_.Length -eq 0 }
    $emptyDirs = Get-ChildItem -LiteralPath $root -Recurse -Directory -Force -ErrorAction SilentlyContinue |
        Where-Object { @(Get-ChildItem -LiteralPath $_.FullName -Force -ErrorAction SilentlyContinue).Count -eq 0 }
    $lines += ("- 空文件数量: {0}" -f @($emptyFiles).Count)
    $lines += ("- 空文件夹数量: {0}" -f @($emptyDirs).Count)
    foreach ($e in $emptyFiles | Select-Object -First 15) { $lines += ("    - [empty file] {0}" -f $e.FullName) }
    foreach ($e in $emptyDirs | Select-Object -First 15) { $lines += ("    - [empty dir]  {0}" -f $e.FullName) }
    if (@($emptyFiles).Count -gt 15) { $lines += ('    - ... 其余 {0} 个空文件省略' -f (@($emptyFiles).Count - 15)) }
    if (@($emptyDirs).Count -gt 15) { $lines += ('    - ... 其余 {0} 个空文件夹省略' -f (@($emptyDirs).Count - 15)) }
    $lines += ''
}

# ---- Deep: broken links ----
if ($ScanBrokenLinks) {
    $lines += '## 7. 无效符号链接 / 重解析点'
    $broken = Get-ChildItem -LiteralPath $root -Recurse -Force -ErrorAction SilentlyContinue |
        Where-Object { $_.Attributes -band [System.IO.FileAttributes]::ReparsePoint } |
        Where-Object { -not (Test-Path -LiteralPath $_.FullName -ErrorAction SilentlyContinue) }
    $lines += ("- 无效链接数量: {0}" -f @($broken).Count)
    foreach ($b in $broken | Select-Object -First 20) { $lines += ("    - {0}" -f $b.FullName) }
    if (@($broken).Count -gt 20) { $lines += ('    - ... 其余 {0} 个省略' -f (@($broken).Count - 20)) }
    $lines += ''
}

# ---- Output ----
$report = $lines -join "`n"
Write-Output $report

if ($ReportPath) {
    Set-Content -LiteralPath $ReportPath -Value $report -Encoding UTF8
    Write-Output "`n[REPORT] 已写入 $ReportPath"
}
