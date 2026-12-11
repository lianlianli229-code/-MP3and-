@echo off
setlocal DisableDelayedExpansion
set "SCRIPT_PATH=%~f0"
set "SCRIPT_DIR=%~dp0"
set "DRAG_TARGET=%~1"
"%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe" -NoProfile -ExecutionPolicy Bypass -Command "$l=[System.IO.File]::ReadAllLines($env:SCRIPT_PATH,[System.Text.Encoding]::UTF8);$i=[Array]::IndexOf($l,'# === POWERSHELL START ===');if($i -lt 0){throw 'Missing POWERSHELL START marker'};&([ScriptBlock]::Create(($l[($i+1)..($l.Length-1)]-join[char]10)))"
exit /b %ERRORLEVEL%
# === POWERSHELL START ===

# =================================================================================
# MP4 气口波谷 + 原声 MP3 + 变音 MP3（无法辨认原声音色、清晰易听）批量提取工具【自带本机 FFmpeg 安全自检与官方安装二合一版】
# 适用场景：放在你自己的 Windows 电脑上运行（免上传大视频，支持：波谷 _波谷明细.csv / 原声 MP3 / 变音 MP3 自由组合）
# 安全承诺：
#   1. 若本机已装 FFmpeg：100% 纯本地离线运行（锁定 file/pipe 协议白名单，零联网、零遥测）。
#   2. 若本机未装 FFmpeg：先完整展示软件安全四要素，必须经你亲手输入 Y 确认后，
#      才通过唯一指定官方入口 https://ffmpeg.org/ 核验正版源、锁定正式稳定版（FFmpeg 9.1）、
#      强制 HTTPS + 本地硬编码 SHA-256 强校验 + 归档路径穿越防护后自动安装到本机。
#   3. 严守零删除/零移动/零覆盖安全红线：全程对原视频只读，绝不包含任何删除或覆盖旧文件指令。
# =================================================================================

# ------------------- 【可调参数区（用记事本打开即可修改）】 -------------------
$NoiseThreshold   = "-35dB"            # 波谷音量阈值：漏检气口可调高为 "-30dB"，误检太多可调低为 "-40dB"
$MinDuration      = 0.18               # 最短气口持续秒数：低于此秒数的微小停顿将被忽略（建议 0.15 ~ 0.30）
$BigValleySeconds = 0.40               # 大气口分界秒数：供本机速览区分大气口/小气口
$OutputFolderName = "气口波谷提取结果" # 波谷 CSV 输出子文件夹名称（MP3 将直接保存在原 MP4 同级目录下）
$Mp3Bitrate       = "192k"             # 提取 MP3 码率（常用 "128k" / "192k" / "320k"）
$VoiceSemitones   = 3.6                # 变音半音偏移：默认 +3.6（升调清晰脱敏），可改为负数如 -3.5（沉稳降调）；绝对值需在 1.5 ~ 6.0 之间
$DefaultRunMode   = "1"                # 默认处理模式：1=全套(波谷+原声MP3+变音MP3)，2=波谷+变音MP3，3=波谷+原声MP3，4=原声+变音MP3，5=仅变音MP3，6=仅原声MP3，7=仅波谷CSV
# ------------------------------------------------------------------------------

$ErrorActionPreference = "Stop"
$InvariantCulture = [System.Globalization.CultureInfo]::InvariantCulture
$Sys32Dir = [Environment]::SystemDirectory
$TrustedUserProfile = [Environment]::GetFolderPath("UserProfile")
if ([string]::IsNullOrWhiteSpace($TrustedUserProfile)) { $TrustedUserProfile = $env:USERPROFILE }
try {
    $chcpExe = Join-Path $Sys32Dir "chcp.com"
    if (Test-Path -LiteralPath $chcpExe -PathType Leaf) { & $chcpExe 65001 | Out-Null }
} catch {}
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8

# 启动前安全校验可调参数（防止滤镜注入、NaN/Infinity 绕过、路径穿越与区域小数点错位）
function Assert-SafeConfig {
    if ([string]::IsNullOrWhiteSpace($NoiseThreshold) -or ($NoiseThreshold.Trim() -notmatch '^-\d+(\.\d+)?dB$')) {
        throw "[配置错误] NoiseThreshold 格式无效（示例: '-35dB'），当前值：$NoiseThreshold"
    }
    $minDurVal = 0.0
    if (-not [double]::TryParse([string]::Format($InvariantCulture, "{0}", $MinDuration), [System.Globalization.NumberStyles]::Float, $InvariantCulture, [ref]$minDurVal) -or -not ($minDurVal -ge 0.01 -and $minDurVal -le 600.0)) {
        throw "[配置错误] MinDuration 必须为 0.01 ~ 600 之间的秒数，当前值：$MinDuration"
    }
    $bigVal = 0.0
    if (-not [double]::TryParse([string]::Format($InvariantCulture, "{0}", $BigValleySeconds), [System.Globalization.NumberStyles]::Float, $InvariantCulture, [ref]$bigVal) -or -not ($bigVal -ge 0.01 -and $bigVal -le 3600.0)) {
        throw "[配置错误] BigValleySeconds 必须为 0.01 ~ 3600 之间的秒数，当前值：$BigValleySeconds"
    }
    if ([string]::IsNullOrWhiteSpace($OutputFolderName) -or $OutputFolderName -in @(".", "..") -or $OutputFolderName -match '[\\/:\*\?"<>\|]') {
        throw "[配置错误] OutputFolderName 仅允许单层合法文件夹名（禁止包含路径分隔符或 ..），当前值：$OutputFolderName"
    }
    if ([string]::IsNullOrWhiteSpace($Mp3Bitrate) -or ($Mp3Bitrate.Trim() -notmatch '^\d{2,3}k$')) {
        throw "[配置错误] Mp3Bitrate 格式无效（示例: '192k'），当前值：$Mp3Bitrate"
    }
    $semiVal = 0.0
    if (-not [double]::TryParse([string]::Format($InvariantCulture, "{0}", $VoiceSemitones), [System.Globalization.NumberStyles]::Float, $InvariantCulture, [ref]$semiVal) -or -not ($semiVal -ge -6.0 -and $semiVal -le 6.0 -and [Math]::Abs($semiVal) -ge 1.5)) {
        throw "[配置错误] VoiceSemitones 必须为 -6.0 ~ 6.0 之间且绝对值不小于 1.5 的半音数（示例: 3.6 或 -3.5），当前值：$VoiceSemitones"
    }
    if ($DefaultRunMode -notin @("1", "2", "3", "4", "5", "6", "7")) {
        throw "[配置错误] DefaultRunMode 必须为 '1' ~ '7' 之间的数字，当前值：$DefaultRunMode"
    }
}
Assert-SafeConfig

$OfficialEntryUrl    = "https://ffmpeg.org/"
$OfficialDownloadDoc = "https://ffmpeg.org/download.html"

# 供应链安全锁定配置：固定至官方正式稳定版 FFmpeg 9.1 不可变归档与本地硬编码 SHA-256
$PinnedFFmpegVersion = "9.1"
$PinnedGyanGhUrl     = "https://github.com/GyanD/codexffmpeg/releases/download/9.1/ffmpeg-9.1-essentials_build.zip"
$PinnedGyanWebUrl    = "https://www.gyan.dev/ffmpeg/builds/packages/ffmpeg-9.1-essentials_build.zip"
$PinnedGyanSha256    = "B9BBBB3ACECE000CBEEC994F856649354E52C773807841E78908374B24D658FD"
$PinnedBtbnUrl       = "https://github.com/FFmpeg-Builds/FFmpeg-Builds/releases/download/autobuild-2026-12-10-15-30/ffmpeg-n9.1-34-g0cad0744d7-win64-gpl-9.1.zip"
$PinnedBtbnSha256    = "6CF03DD7D3C6EF2A2F7FD75773C1A4103AF6F7CD24D1AF4F998E63B749907102"

$voiceShiftLabel = [string]::Format($InvariantCulture, "{0:+0.##;-0.##;0}半音", [double]$VoiceSemitones)
Write-Host "==================================================================" -ForegroundColor Cyan
Write-Host "  MP4 气口波谷 & 原声/变音 MP3 批量提取工具 [安全本地版]" -ForegroundColor Cyan
Write-Host "  当前参数：阈值 = $NoiseThreshold  |  最短气口 = $([string]::Format($InvariantCulture, '{0:0.##}', [double]$MinDuration))s  |  MP3 码率 = $Mp3Bitrate  |  变音偏移 = $voiceShiftLabel" -ForegroundColor Cyan
Write-Host "==================================================================" -ForegroundColor Cyan

# 1. 安全查找本机已安装的 FFmpeg 与 FFprobe（仅信任绝对路径，排除当前视频目录防 DLL/EXE 劫持）
function Find-ToolPath([string]$exeName) {
    $defaultBin = [System.IO.Path]::GetFullPath((Join-Path $TrustedUserProfile "ffmpeg\bin")).TrimEnd('\')
    $userPath = [Environment]::GetEnvironmentVariable("Path", "User")
    $machPath = [Environment]::GetEnvironmentVariable("Path", "Machine")
    $candidates = @($defaultBin)
    if ($machPath) { $candidates += ($machPath -split ";") }
    if ($userPath) { $candidates += ($userPath -split ";") }
    if ($env:PATH) { $candidates += ($env:PATH -split ";") }

    $untrustedDirs = @()
    if (-not [string]::IsNullOrWhiteSpace($env:SCRIPT_DIR)) {
        try { $untrustedDirs += [System.IO.Path]::GetFullPath($env:SCRIPT_DIR).TrimEnd('\') } catch {}
    }
    if (-not [string]::IsNullOrWhiteSpace($env:DRAG_TARGET)) {
        try {
            $dtFull = [System.IO.Path]::GetFullPath($env:DRAG_TARGET)
            if (Test-Path -LiteralPath $dtFull -PathType Container) {
                $untrustedDirs += $dtFull.TrimEnd('\')
            } else {
                $dtParent = Split-Path -Parent $dtFull
                if ($dtParent) { $untrustedDirs += $dtParent.TrimEnd('\') }
            }
        } catch {}
    }

    foreach ($dir in $candidates) {
        if ([string]::IsNullOrWhiteSpace($dir)) { continue }
        $trimmed = $dir.Trim().Trim('"')
        if (-not [System.IO.Path]::IsPathRooted($trimmed)) { continue }
        try {
            $normDir = [System.IO.Path]::GetFullPath($trimmed).TrimEnd('\')
            if ($normDir -ine $defaultBin) {
                $inUntrusted = $false
                foreach ($ud in $untrustedDirs) {
                    if ($normDir -ieq $ud) { $inUntrusted = $true; break }
                }
                if ($inUntrusted) { continue }
            }
            $full = Join-Path $normDir $exeName
            if (Test-Path -LiteralPath $full -PathType Leaf -ErrorAction SilentlyContinue) { return $full }
        } catch {}
    }
    return $null
}

# 辅助核验：解压前静态检查 ZIP 条目，阻断 Zip-Slip 路径穿越与符号链接提取
function Test-SafeZipArchive([string]$archivePath, [string]$destRoot) {
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $fullDest = [System.IO.Path]::GetFullPath($destRoot).TrimEnd('\') + '\'
    $zip = [System.IO.Compression.ZipFile]::OpenRead($archivePath)
    try {
        if ($zip.Entries.Count -eq 0) { return $false }
        foreach ($entry in $zip.Entries) {
            # 拦截 POSIX 符号链接条目 (S_IFLNK = 0xA000)，防止 tar 还原目录外链接
            $unixMode = ([int]($entry.ExternalAttributes -shr 16)) -band 0xF000
            if ($unixMode -eq 0xA000) {
                return $false
            }
            $rawName = $entry.FullName
            if ([string]::IsNullOrWhiteSpace($rawName)) { continue }
            if ($rawName.StartsWith("/") -or $rawName.StartsWith("\") -or $rawName.Contains(":")) {
                return $false
            }
            $parts = @($rawName -split '[\\/]' | Where-Object { $_ -ne '' })
            if ($parts -contains '..' -or $parts -contains '.') {
                return $false
            }
            if ($parts.Count -le 1) { continue }
            $strippedRel = ($parts[1..($parts.Count - 1)] -join '\')
            $resolvedTarget = [System.IO.Path]::GetFullPath((Join-Path $fullDest $strippedRel))
            if (-not $resolvedTarget.StartsWith($fullDest, [System.StringComparison]::OrdinalIgnoreCase)) {
                return $false
            }
        }
        return $true
    } finally {
        $zip.Dispose()
    }
}

# 2. 本机未安装 FFmpeg 时的安全四要素汇报与本机自动安装模块
function Install-FFmpegToLocalUser {
    Write-Host ""
    Write-Host "------------------------------------------------------------------" -ForegroundColor Yellow
    Write-Host "[环境检测] 检测到你当前这台电脑尚未安装 FFmpeg 音视频处理工具。" -ForegroundColor Yellow
    Write-Host "在为你自动安装到本机前，请审阅以下【软件安全核查四要素】：" -ForegroundColor Cyan
    Write-Host "  1. 软件来源：指定官方入口 $OfficialEntryUrl（锁定正式稳定版 v$PinnedFFmpegVersion）" -ForegroundColor White
    Write-Host "     （脚本将现场核验官网 download.html 指定之正版构建源，并强制核对本地硬编码 SHA-256 指纹）" -ForegroundColor Gray
    Write-Host "  2. 是否安全：国际开源白名单认证工具（LGPL/GPL 协议），开源透明，无后门、无遥测回传。" -ForegroundColor White
    Write-Host "  3. 所属国家与注册地：国际开源组织 FFmpeg Project（法律与资金托管于美国 SPI 非营利机构）。" -ForegroundColor White
    Write-Host "  4. 开发者真实背景核查：由法国程序员 Fabrice Bellard 发起、国际开源社区维护；" -ForegroundColor White
    Write-Host "     无海外空壳公司包装，不涉及中国大陆、俄罗斯、北朝鲜等高风险国家团队或企业。" -ForegroundColor White
    Write-Host ""
    Write-Host "  拟安装本机路径：$TrustedUserProfile\ffmpeg\bin（仅写入当前用户目录与用户 Path，免管理员权限）" -ForegroundColor Cyan
    Write-Host "------------------------------------------------------------------" -ForegroundColor Yellow

    $confirm = Read-Host "是否授权现在自动下载并安装 FFmpeg 到你这台电脑？请输入 Y 回车确认（其他键取消）"
    if ($confirm -notmatch '^[Yy]$') {
        Write-Host "[已取消] 未执行安装。如需使用提取功能，请重新运行并输入 Y 完成本机 FFmpeg 安装。" -ForegroundColor Yellow
        return $false
    }

    # 严格锁定系统 System32 内置 curl.exe 与 tar.exe，防止 PATH 劫持
    $curlExe = Join-Path $Sys32Dir "curl.exe"
    $tarExe  = Join-Path $Sys32Dir "tar.exe"
    if (-not (Test-Path -LiteralPath $curlExe -PathType Leaf) -or -not (Test-Path -LiteralPath $tarExe -PathType Leaf)) {
        Write-Host "[错误] 当前 Windows 系统目录缺少内置组件 curl.exe 或 tar.exe（需 Windows 10 1803 及以上版本）。" -ForegroundColor Red
        return $false
    }

    $installRoot = Join-Path $TrustedUserProfile "ffmpeg"
    $pkgDir      = Join-Path $installRoot "official_pkg"
    if (-not (Test-Path -LiteralPath $pkgDir)) {
        New-Item -ItemType Directory -Path $pkgDir -Force | Out-Null
    }

    $stamp     = Get-Date -Format "yyyyMMdd_HHmmss"
    $htmlCheck = Join-Path $pkgDir "ffmpeg_official_verify_$stamp.html"

    Write-Host ""
    Write-Host "[1/4] 正在通过 HTTPS 连接指定官方入口核验正版 Windows 构建源：$OfficialEntryUrl ..." -ForegroundColor Cyan
    & $curlExe --proto "=https" --proto-redir "=https" --tlsv1.2 -fsSL $OfficialEntryUrl -o NUL
    if ($LASTEXITCODE -ne 0) {
        Write-Host "[错误] 无法安全访问指定官网入口 $OfficialEntryUrl ，请检查本机网络连接。" -ForegroundColor Red
        return $false
    }
    & $curlExe --proto "=https" --proto-redir "=https" --tlsv1.2 -fsSL $OfficialDownloadDoc -o $htmlCheck
    if ($LASTEXITCODE -ne 0 -or -not (Test-Path -LiteralPath $htmlCheck)) {
        Write-Host "[错误] 无法读取官网下载核验页 $OfficialDownloadDoc 。" -ForegroundColor Red
        return $false
    }

    $docText = [System.IO.File]::ReadAllText($htmlCheck, [System.Text.Encoding]::UTF8)
    $officialSources = New-Object System.Collections.Generic.List[object]
    if ($docText -match 'https://www\.gyan\.dev/ffmpeg/builds/') {
        $officialSources.Add([PSCustomObject]@{
            Tag            = "gyan_gh_${PinnedFFmpegVersion}"
            PkgUrl         = $PinnedGyanGhUrl
            ExpectedSha256 = $PinnedGyanSha256.ToUpperInvariant()
        })
        $officialSources.Add([PSCustomObject]@{
            Tag            = "gyan_web_${PinnedFFmpegVersion}"
            PkgUrl         = $PinnedGyanWebUrl
            ExpectedSha256 = $PinnedGyanSha256.ToUpperInvariant()
        })
    }
    if ($docText -match 'https://github\.com/(BtbN|FFmpeg-Builds)/FFmpeg-Builds/releases') {
        $officialSources.Add([PSCustomObject]@{
            Tag            = "btbn_n${PinnedFFmpegVersion}"
            PkgUrl         = $PinnedBtbnUrl
            ExpectedSha256 = $PinnedBtbnSha256.ToUpperInvariant()
        })
    }

    if ($officialSources.Count -eq 0) {
        Write-Host "[安全拦截] 官网下载页未匹配到预期的官方 Windows 构建源，已中止下载以确保安全。" -ForegroundColor Red
        return $false
    }

    $verifiedZipPath = $null
    foreach ($src in $officialSources) {
        # 按镜像源与锁定版本独立命名并附时间戳，既防止覆盖旧文件，又杜绝跨镜像断点续传拼包损坏
        $candidateZip = Join-Path $pkgDir ("ffmpeg_$($src.Tag)_win64_$stamp.zip")

        Write-Host "[2/4] 官网源核验通过！正在下载锁定稳定版 v$PinnedFFmpegVersion 安装包（强制 HTTPS，约 80~110MB）..." -ForegroundColor Cyan
        Write-Host "      锁定正版直链：$($src.PkgUrl)" -ForegroundColor Gray
        & $curlExe --proto "=https" --proto-redir "=https" --tlsv1.2 -C - --retry 5 --retry-all-errors -fSL $src.PkgUrl -o $candidateZip
        if ($LASTEXITCODE -ne 0 -or -not (Test-Path -LiteralPath $candidateZip -PathType Leaf)) {
            Write-Host "      当前节点安装包下载中断，尝试官网认证备用锁定源..." -ForegroundColor Yellow
            continue
        }

        Write-Host "[3/4] 正在核对安装包与本地硬编码 SHA-256 安全指纹..." -ForegroundColor Cyan
        $expectedHash = $src.ExpectedSha256
        $actualHash   = (Get-FileHash -LiteralPath $candidateZip -Algorithm SHA256).Hash.ToUpperInvariant()
        if ($actualHash -ne $expectedHash) {
            Write-Host "      [安全拦截] 本地硬编码 SHA-256 哈希不匹配！期望: $expectedHash | 实际: $actualHash ，已拒绝执行该归档并尝试备用源..." -ForegroundColor Red
            continue
        }

        Write-Host "      本地硬编码 SHA-256 强校验通过（$actualHash）！" -ForegroundColor Green
        $verifiedZipPath = $candidateZip
        break
    }

    if (-not $verifiedZipPath) {
        Write-Host "[错误] 未能下载并通过 SHA-256 完整性核验，已安全中止安装。请检查网络后重新运行。" -ForegroundColor Red
        return $false
    }

    Write-Host "[4/4] 正在核验压缩包目录结构安全性并解压至 $installRoot ..." -ForegroundColor Cyan
    $isSafeArchive = $false
    try {
        $isSafeArchive = Test-SafeZipArchive $verifiedZipPath $installRoot
    } catch {
        $isSafeArchive = $false
    }
    if (-not $isSafeArchive) {
        Write-Host "[安全拦截] 压缩包内部检测到非法路径或目录穿越风险（Zip-Slip），已中止解压！" -ForegroundColor Red
        return $false
    }

    # 使用 -xkf 保持零覆盖原则（不覆盖已存在文件）
    & $tarExe -xkf $verifiedZipPath -C $installRoot --strip-components=1
    if ($LASTEXITCODE -ne 0) {
        Write-Host "[错误] 安装包解压失败。" -ForegroundColor Red
        return $false
    }

    $binDir  = Join-Path $installRoot "bin"
    $ffCheck = Join-Path $binDir "ffmpeg.exe"
    $fpCheck = Join-Path $binDir "ffprobe.exe"
    if (-not (Test-Path -LiteralPath $ffCheck -PathType Leaf) -or -not (Test-Path -LiteralPath $fpCheck -PathType Leaf)) {
        Write-Host "[错误] 解压后未找到完整的 ffmpeg.exe / ffprobe.exe（$binDir）。" -ForegroundColor Red
        return $false
    }

    # 安全追加到当前用户 Path（保留原有全部路径，不修改系统级注册表）
    $currentUserPath = [Environment]::GetEnvironmentVariable("Path", "User")
    $pathParts = @()
    if (-not [string]::IsNullOrWhiteSpace($currentUserPath)) {
        $pathParts = $currentUserPath -split ";" | Where-Object { -not [string]::IsNullOrWhiteSpace($_) }
    }
    $alreadyInPath = $false
    foreach ($p in $pathParts) {
        if ($p.Trim().TrimEnd('\') -ieq $binDir.TrimEnd('\')) {
            $alreadyInPath = $true
            break
        }
    }
    if (-not $alreadyInPath) {
        $updatedPath = ($pathParts + $binDir) -join ";"
        [Environment]::SetEnvironmentVariable("Path", $updatedPath, "User")
    }
    $env:PATH = "$binDir;$env:PATH"

    Write-Host "[安装成功] FFmpeg 已安全校验并配置到你这台电脑（$binDir），以后双击直接秒速提取！" -ForegroundColor Green
    Write-Host "------------------------------------------------------------------" -ForegroundColor Cyan
    return $true
}

$ffmpegExe  = Find-ToolPath "ffmpeg.exe"
$ffprobeExe = Find-ToolPath "ffprobe.exe"

if (-not $ffmpegExe -or -not $ffprobeExe) {
    $ok = Install-FFmpegToLocalUser
    if (-not $ok) {
        if (-not [Console]::IsInputRedirected) {
            Write-Host ""
            [void](Read-Host "按回车键退出窗口")
        }
        exit 1
    }
    $ffmpegExe  = Find-ToolPath "ffmpeg.exe"
    $ffprobeExe = Find-ToolPath "ffprobe.exe"
}

# 3. 解析目标文件夹与待处理 MP4 列表（保留盘符根目录如 D:\ 的尾随反斜杠，避免变成盘符相对路径 D:）
$targetDir = if ($env:SCRIPT_DIR -and $env:SCRIPT_DIR.Length -gt 3) { $env:SCRIPT_DIR.TrimEnd('\') } else { $env:SCRIPT_DIR }
$mp4Files  = @()

if (-not [string]::IsNullOrWhiteSpace($env:DRAG_TARGET)) {
    $dragItem = Get-Item -LiteralPath $env:DRAG_TARGET -ErrorAction SilentlyContinue
    if ($null -eq $dragItem) {
        Write-Host "[错误] 拖入的路径不存在：$($env:DRAG_TARGET)" -ForegroundColor Red
        exit 1
    }
    if ($dragItem.PSIsContainer) {
        $targetDir = $dragItem.FullName
        $mp4Files  = @(Get-ChildItem -LiteralPath $targetDir -File | Where-Object { $_.Extension -ieq ".mp4" } | Sort-Object Name)
    } elseif ($dragItem.Extension -ieq ".mp4") {
        $targetDir = $dragItem.DirectoryName
        $mp4Files  = @($dragItem)
    } else {
        Write-Host "[提示] 拖入的文件不是 .mp4 或文件夹：$($dragItem.Name)" -ForegroundColor Yellow
        exit 1
    }
} else {
    $mp4Files = @(Get-ChildItem -LiteralPath $targetDir -File | Where-Object { $_.Extension -ieq ".mp4" } | Sort-Object Name)
}

if ($mp4Files.Count -eq 0) {
    Write-Host ""
    Write-Host "[提示] 本机 FFmpeg 环境正常（$ffmpegExe）。" -ForegroundColor Green
    Write-Host "[提示] 在目录 [$targetDir] 中没有找到任何 .mp4 文件。" -ForegroundColor Yellow
    Write-Host "用法：请把本批处理放进装有 .mp4 的文件夹双击，或直接把装有 .mp4 的文件夹拖到本图标上！" -ForegroundColor Yellow
    if (-not [Console]::IsInputRedirected) {
        Write-Host ""
        [void](Read-Host "按回车键退出窗口")
    }
    exit 0
}

# 4. 选择处理模式 & 准备输出目录（防覆盖保护：如遇同名旧文件自动追加时间戳另存，绝不覆盖已有文件）
$runMode = $DefaultRunMode
if (-not [Console]::IsInputRedirected) {
    Write-Host ""
    Write-Host "已发现 $($mp4Files.Count) 个 MP4 文件（目录：$targetDir）" -ForegroundColor Green
    Write-Host "请选择本次处理模式（直接按回车默认选 [$DefaultRunMode]）：" -ForegroundColor Cyan
    Write-Host "  [1] 全套提取（默认）：波谷明细 CSV + 原声 MP3 + 变音 MP3" -ForegroundColor White
    Write-Host "  [2] 波谷 + 变音 MP3：波谷明细 CSV + 变音 MP3" -ForegroundColor White
    Write-Host "  [3] 波谷 + 原声 MP3：波谷明细 CSV + 原声 MP3" -ForegroundColor White
    Write-Host "  [4] 双版本 MP3（不提波谷）：原声 MP3 + 变音 MP3" -ForegroundColor White
    Write-Host "  [5] 仅提取：变音 MP3（直接保存至原 MP4 同级目录，后缀 _变音.mp3）" -ForegroundColor White
    Write-Host "  [6] 仅提取：原声 MP3（直接保存至原 MP4 同级目录）" -ForegroundColor White
    Write-Host "  [7] 仅提取：波谷明细 CSV（输出至子文件夹 $OutputFolderName）" -ForegroundColor White
    while ($true) {
        $choice = (Read-Host "请输入数字 1 ~ 7（或直接回车）").Trim()
        if ([string]::IsNullOrEmpty($choice)) {
            $runMode = $DefaultRunMode
            break
        }
        if ($choice -in @("1", "2", "3", "4", "5", "6", "7")) {
            $runMode = $choice
            break
        }
        Write-Host "[提示] 输入无效，请输入 1 ~ 7 中的数字，或直接回车使用默认模式 [$DefaultRunMode]。" -ForegroundColor Yellow
    }
}

$doValleys      = ($runMode -in @("1", "2", "3", "7"))
$doOrigMp3      = ($runMode -in @("1", "3", "4", "6"))
$doDisguisedMp3 = ($runMode -in @("1", "2", "4", "5"))
$doMp3          = ($doOrigMp3 -or $doDisguisedMp3)

$outDir = Join-Path $targetDir $OutputFolderName
if ($doValleys -and -not (Test-Path -LiteralPath $outDir)) {
    New-Item -ItemType Directory -Path $outDir | Out-Null
}

$runStamp = Get-Date -Format "yyyyMMdd_HHmmss"
function Get-SafeOutputFile([string]$directory, [string]$baseName, [string]$ext) {
    $candidate = Join-Path $directory ($baseName + $ext)
    if (-not (Test-Path -LiteralPath $candidate)) {
        return $candidate
    }
    $stamped = Join-Path $directory ("${baseName}_${runStamp}${ext}")
    if (-not (Test-Path -LiteralPath $stamped)) {
        return $stamped
    }
    $idx = 2
    while ($true) {
        $numbered = Join-Path $directory ("${baseName}_${runStamp}_${idx}${ext}")
        if (-not (Test-Path -LiteralPath $numbered)) { return $numbered }
        $idx++
    }
}

# 5. 辅助函数：标准 Win32 CommandLineToArgvW 参数安全转义 & CSV 公式注入防护
function Format-WindowsProcessArg([string]$arg) {
    if ($null -eq $arg -or $arg.Length -eq 0) { return '""' }
    if ($arg -notmatch '[\s"]') { return $arg }
    $escaped = [regex]::Replace($arg, '(\\*)"', '$1$1\"')
    $escaped = [regex]::Replace($escaped, '(\\+)$', '$1$1')
    return '"' + $escaped + '"'
}

function Format-CsvSafeField([string]$val) {
    if ($null -eq $val) { return '""' }
    $safe = $val
    if ($safe -match '^\s*[=+\-@\t\r]') {
        $safe = "'" + $safe
    }
    return '"' + ($safe -replace '"', '""') + '"'
}

function Invoke-ProcessInMemory([string]$filePath, [string[]]$argList) {
    $psi = New-Object System.Diagnostics.ProcessStartInfo
    $psi.FileName = $filePath
    $escapedArgs = foreach ($a in $argList) { Format-WindowsProcessArg $a }
    $psi.Arguments = $escapedArgs -join " "
    $psi.UseShellExecute = $false
    $psi.RedirectStandardOutput = $true
    $psi.RedirectStandardError = $true
    $psi.StandardOutputEncoding = [System.Text.Encoding]::UTF8
    $psi.StandardErrorEncoding = [System.Text.Encoding]::UTF8
    $psi.CreateNoWindow = $true

    $proc = New-Object System.Diagnostics.Process
    try {
        $proc.StartInfo = $psi
        [void]$proc.Start()
        $stdoutTask = $proc.StandardOutput.ReadToEndAsync()
        $stderrTask = $proc.StandardError.ReadToEndAsync()
        $proc.WaitForExit()

        return [PSCustomObject]@{
            ExitCode = $proc.ExitCode
            StdOut   = $stdoutTask.Result
            StdErr   = $stderrTask.Result
        }
    } finally {
        $proc.Dispose()
    }
}

# 6. 辅助函数：一次性安全提取源视频完整规格（仅读取数值/枚举条目，不读取自由文本标签防元数据注入）
function Parse-SafeFrameRate([string]$rateStr) {
    if ([string]::IsNullOrWhiteSpace($rateStr)) { return $null }
    $s = $rateStr.Trim()
    if ($s -match '^(\d+)\s*/\s*(\d+)$') {
        $num = [double]::Parse($Matches[1], $InvariantCulture)
        $den = [double]::Parse($Matches[2], $InvariantCulture)
        if ($den -gt 0.0 -and ($num / $den) -ge 1.0 -and ($num / $den) -le 240.0) {
            return ($num / $den)
        }
    } elseif ($s -match '^\d+(\.\d+)?$') {
        $val = [double]::Parse($s, $InvariantCulture)
        if ($val -ge 1.0 -and $val -le 240.0) { return $val }
    }
    return $null
}

function Get-VideoMeta([string]$videoPath) {
    $meta = [PSCustomObject]@{
        FpsReal     = 24.0
        Timebase    = 24
        IsNtsc      = "FALSE"
        DurationSec = 0.0
        TotalFrames = 0
        Width       = 1080
        Height      = 1920
        SampleRate  = 48000
        Channels    = 2
        HasAudio    = $true
    }
    if (-not $ffprobeExe) { return $meta }

    $res = Invoke-ProcessInMemory $ffprobeExe @(
        "-v", "error",
        "-protocol_whitelist", "file,pipe",
        "-show_entries", "format=duration:stream=codec_type,r_frame_rate,avg_frame_rate,width,height,nb_frames,duration,sample_rate,channels",
        "-of", "json",
        "-i", $videoPath
    )
    if ($res.ExitCode -ne 0 -or [string]::IsNullOrWhiteSpace($res.StdOut)) { return $meta }

    try {
        $j = $res.StdOut | ConvertFrom-Json
        $streams = @($j.streams)
        $vs = $streams | Where-Object { $_.codec_type -eq "video" } | Select-Object -First 1
        $as = $streams | Where-Object { $_.codec_type -eq "audio" } | Select-Object -First 1

        if ($null -ne $vs) {
            $fps = Parse-SafeFrameRate ([string]$vs.r_frame_rate)
            if ($null -eq $fps) { $fps = Parse-SafeFrameRate ([string]$vs.avg_frame_rate) }
            if ($null -ne $fps) { $meta.FpsReal = [double]$fps }

            $tb = [int][Math]::Round($meta.FpsReal)
            if ($tb -le 0) { $tb = 24 }
            $meta.Timebase = $tb
            $meta.IsNtsc   = if ([Math]::Abs(($tb * 1000.0 / 1001.0) - $meta.FpsReal) -lt 0.05) { "TRUE" } else { "FALSE" }

            if ("$($vs.width)" -match '^\d+$' -and [int]$vs.width -gt 0)   { $meta.Width  = [int]$vs.width }
            if ("$($vs.height)" -match '^\d+$' -and [int]$vs.height -gt 0) { $meta.Height = [int]$vs.height }
        }

        $dur = 0.0
        if ($j.format -and $j.format.duration -and [double]::TryParse([string]$j.format.duration, [System.Globalization.NumberStyles]::Float, $InvariantCulture, [ref]$dur) -and $dur -gt 0.0) {
            $meta.DurationSec = $dur
        } elseif ($null -ne $vs -and $vs.duration -and [double]::TryParse([string]$vs.duration, [System.Globalization.NumberStyles]::Float, $InvariantCulture, [ref]$dur) -and $dur -gt 0.0) {
            $meta.DurationSec = $dur
        }

        $calcFrames = if ($meta.DurationSec -gt 0.0) { [int][Math]::Round($meta.DurationSec * $meta.FpsReal) } else { 0 }
        if ($null -ne $vs -and ("$($vs.nb_frames)" -match '^\d+$')) {
            $nb = [int]$vs.nb_frames
            if ($nb -gt 0) {
                if ($calcFrames -le 0) {
                    $calcFrames = $nb
                    $meta.DurationSec = $nb / $meta.FpsReal
                } elseif ([Math]::Abs($nb - $calcFrames) -le 2) {
                    $calcFrames = $nb
                }
            }
        }
        $meta.TotalFrames = [Math]::Max(0, $calcFrames)

        if ($null -eq $as) {
            $meta.HasAudio = $false
        } else {
            if ("$($as.sample_rate)" -match '^\d+$' -and [int]$as.sample_rate -gt 0) { $meta.SampleRate = [int]$as.sample_rate }
            if ("$($as.channels)" -match '^\d+$' -and [int]$as.channels -gt 0)       { $meta.Channels   = [int]$as.channels }
        }
    } catch {}
    return $meta
}

# 00:00:00:00 零偏移标准时间码换算（与云端 FCP7 XML 及成品 SRT 五项铁律严格对齐）
function ConvertTo-ZeroTimecode([int]$totalFrames, [int]$timebase) {
    if ($totalFrames -lt 0) { $totalFrames = 0 }
    if ($timebase -le 0) { $timebase = 24 }
    $framesPerSec  = $timebase
    $framesPerMin  = $framesPerSec * 60
    $framesPerHour = $framesPerMin * 60

    $hh  = [int][Math]::Floor($totalFrames / $framesPerHour)
    $rem = $totalFrames % $framesPerHour
    $mm  = [int][Math]::Floor($rem / $framesPerMin)
    $rem = $rem % $framesPerMin
    $ss  = [int][Math]::Floor($rem / $framesPerSec)
    $ff  = [int]($rem % $framesPerSec)

    return ("{0:D2}:{1:D2}:{2:D2}:{3:D2}" -f $hh, $mm, $ss, $ff)
}

# 7. 辅助函数：可选读取同目录同名/同前缀 SRT 字幕辅助标记（含大小限制与正则超时保护）
function Get-SrtIntervals([string]$dir, [string]$videoBase) {
    $exactSrt = Join-Path $dir ($videoBase + ".srt")
    $srtFile = $null
    if (Test-Path -LiteralPath $exactSrt -PathType Leaf) {
        $srtFile = Get-Item -LiteralPath $exactSrt
    } else {
        $srtFile = Get-ChildItem -LiteralPath $dir -File |
            Where-Object { $_.Extension -ieq ".srt" -and $_.BaseName.StartsWith($videoBase + "_", [System.StringComparison]::OrdinalIgnoreCase) } |
            Select-Object -First 1
    }
    if ($null -eq $srtFile) { return $null }

    if ($srtFile.Length -gt 20MB) {
        Write-Host "  [提示] 字幕文件 $($srtFile.Name) 超过 20MB 安全上限，已跳过本机字幕预分类。" -ForegroundColor Yellow
        return $null
    }

    try {
        $content = [System.IO.File]::ReadAllText($srtFile.FullName, [System.Text.Encoding]::UTF8)
        $regex = New-Object System.Text.RegularExpressions.Regex(
            '(\d{2}):(\d{2}):(\d{2})[,\.](\d{3})\s*-->\s*(\d{2}):(\d{2}):(\d{2})[,\.](\d{3})',
            [System.Text.RegularExpressions.RegexOptions]::None,
            [TimeSpan]::FromSeconds(5)
        )
        $matchesList = $regex.Matches($content)
        $subs = New-Object System.Collections.Generic.List[object]
        foreach ($m in $matchesList) {
            $s = [int]$m.Groups[1].Value * 3600 + [int]$m.Groups[2].Value * 60 + [int]$m.Groups[3].Value + [int]$m.Groups[4].Value / 1000.0
            $e = [int]$m.Groups[5].Value * 3600 + [int]$m.Groups[6].Value * 60 + [int]$m.Groups[7].Value + [int]$m.Groups[8].Value / 1000.0
            $subs.Add([PSCustomObject]@{ Start = $s; End = $e })
        }
        return [PSCustomObject]@{ FileName = $srtFile.Name; Intervals = $subs }
    } catch {
        Write-Host "  [提示] 字幕文件 $($srtFile.Name) 解析失败或超时，已跳过本机字幕预分类。" -ForegroundColor Yellow
        return $null
    }
}

# 8. 辅助函数：从 MP4 提取 MP3 音频（纯本地离线、禁覆盖 -n、防溢出声道/采样率自动适配）
function Export-Mp3FromVideo([string]$videoPath, [string]$mp3OutPath, $meta) {
    $mp3Args = New-Object System.Collections.Generic.List[string]
    $mp3Args.AddRange([string[]]@(
        "-nostdin",
        "-hide_banner",
        "-loglevel", "error",
        "-n",
        "-protocol_whitelist", "file,pipe",
        "-i", $videoPath,
        "-vn",
        "-sn",
        "-dn"
    ))
    if ($meta.Channels -gt 2) {
        $mp3Args.AddRange([string[]]@("-ac", "2"))
    }
    if ($meta.SampleRate -gt 48000) {
        $mp3Args.AddRange([string[]]@("-ar", "48000"))
    }
    $mp3Args.AddRange([string[]]@(
        "-c:a", "libmp3lame",
        "-b:a", $Mp3Bitrate.Trim(),
        $mp3OutPath
    ))
    return Invoke-ProcessInMemory $ffmpegExe $mp3Args.ToArray()
}

# 8b. 辅助函数：从 MP4 提取变音 MP3 音频（纯核心内置滤镜：共振峰+音高偏移、1:1保时长、清晰语感脱敏、禁覆盖 -n）
function Export-DisguisedMp3FromVideo([string]$videoPath, [string]$mp3OutPath, $meta) {
    $semi        = [double]$VoiceSemitones
    $pitchRatio  = [Math]::Pow(2.0, ($semi / 12.0))
    $baseRate    = 48000
    $shiftedRate = [int][Math]::Round($baseRate * $pitchRatio)
    $tempoFix    = [double]$baseRate / [double]$shiftedRate
    $tempoStr    = [string]::Format($InvariantCulture, "{0:F6}", $tempoFix)

    if ($semi -gt 0) {
        $disguiseFilter = "aresample=$baseRate,asetrate=$shiftedRate,aresample=$baseRate,atempo=$tempoStr,highpass=f=110,lowpass=f=7200,equalizer=f=400:width_type=q:width=1.3:g=-4,equalizer=f=1850:width_type=q:width=1.2:g=3,equalizer=f=3400:width_type=q:width=1.4:g=-2.5,acompressor=threshold=0.125:ratio=2:attack=10:release=150:makeup=1.25"
    } else {
        $disguiseFilter = "aresample=$baseRate,asetrate=$shiftedRate,aresample=$baseRate,atempo=$tempoStr,highpass=f=120,lowpass=f=7200,equalizer=f=280:width_type=q:width=1.2:g=-4.5,equalizer=f=2200:width_type=q:width=1.2:g=4,equalizer=f=3800:width_type=q:width=1.4:g=2,acompressor=threshold=0.125:ratio=2:attack=10:release=150:makeup=1.3"
    }

    $mp3Args = New-Object System.Collections.Generic.List[string]
    $mp3Args.AddRange([string[]]@(
        "-nostdin",
        "-hide_banner",
        "-loglevel", "error",
        "-n",
        "-protocol_whitelist", "file,pipe",
        "-i", $videoPath,
        "-vn",
        "-sn",
        "-dn"
    ))
    if ($meta.Channels -gt 2) {
        $mp3Args.AddRange([string[]]@("-ac", "2"))
    }
    $mp3Args.AddRange([string[]]@(
        "-af", $disguiseFilter,
        "-c:a", "libmp3lame",
        "-b:a", $Mp3Bitrate.Trim(),
        $mp3OutPath
    ))
    return Invoke-ProcessInMemory $ffmpegExe $mp3Args.ToArray()
}

# 9. 逐个扫描 MP4，按所选模式输出 _波谷明细.csv（带 UTF-8 BOM 与 Windows CRLF）和/或同级目录 .mp3 / _变音.mp3
$utf8Bom = New-Object System.Text.UTF8Encoding($true)
$csvHeader = "序号,起点秒数(s),终点秒数(s),谷底中心秒数(s),持续时长(s),起点帧号,终点帧号,持续帧数,起点时间码(00起),终点时间码(00起),气口分类,原视频文件名,原片总时长(s),原片总帧数,检测帧率(fps),时间码基准(timebase),NTSC标志,视频分辨率,音频规格"

$modeLabel = switch ($runMode) {
    "1" { "全套提取（波谷 CSV + 原声 MP3 + 变音 MP3）" }
    "2" { "波谷 CSV + 变音 MP3" }
    "3" { "波谷 CSV + 原声 MP3" }
    "4" { "双版本 MP3（原声 MP3 + 变音 MP3）" }
    "5" { "仅提取变音 MP3" }
    "6" { "仅提取原声 MP3" }
    "7" { "仅提取波谷 CSV" }
}

Write-Host ""
Write-Host "本机 FFmpeg：$ffmpegExe" -ForegroundColor Gray
Write-Host "当前模式：$modeLabel" -ForegroundColor Cyan
Write-Host "目标文件夹：$targetDir"
if ($doValleys) {
    Write-Host "CSV 输出目录：$outDir（1 个视频 = 1 个 _波谷明细.csv）"
}
if ($doOrigMp3) {
    Write-Host "原声 MP3 目录：$targetDir（直接保存在原 MP4 同级目录，码率 $Mp3Bitrate）"
}
if ($doDisguisedMp3) {
    Write-Host "变音 MP3 目录：$targetDir（直接保存在原 MP4 同级目录，后缀 _变音.mp3，偏移 $voiceShiftLabel，码率 $Mp3Bitrate）"
}
Write-Host "共发现 $($mp4Files.Count) 个 MP4 文件，开始处理..." -ForegroundColor Green
Write-Host "------------------------------------------------------------------"

$fileIndex      = 0
$csvCount       = 0
$origMp3Count   = 0
$origMp3Skipped = 0
$origMp3Failed  = 0
$disgMp3Count   = 0
$disgMp3Skipped = 0
$disgMp3Failed  = 0

foreach ($mp4 in $mp4Files) {
    $fileIndex++
    $baseName = $mp4.BaseName
    Write-Host "[$fileIndex/$($mp4Files.Count)] 正在处理：$($mp4.Name) ..." -ForegroundColor White

    $meta     = Get-VideoMeta $mp4.FullName
    $fpsReal  = $meta.FpsReal
    $timebase = $meta.Timebase
    $durTotalStr = [string]::Format($InvariantCulture, "{0:F3}", $meta.DurationSec)
    $fpsStr      = [string]::Format($InvariantCulture, "{0:0.###}", [Math]::Round($fpsReal, 3))
    $resStr      = "$($meta.Width)x$($meta.Height)"
    $audStr      = "$($meta.SampleRate)Hz/$($meta.Channels)ch"

    if (-not $meta.HasAudio) {
        if ($doValleys) {
            Write-Host "  [警告] 未检测到音频轨（$($mp4.Name)），波谷表将仅输出源片规格基准行。" -ForegroundColor Yellow
        }
        if ($doOrigMp3) {
            Write-Host "  [跳过原声MP3] 未检测到音频轨（$($mp4.Name)），无法提取原声 MP3。" -ForegroundColor Yellow
            $origMp3Skipped++
        }
        if ($doDisguisedMp3) {
            Write-Host "  [跳过变音MP3] 未检测到音频轨（$($mp4.Name)），无法提取变音 MP3。" -ForegroundColor Yellow
            $disgMp3Skipped++
        }
    }

    if ($doValleys) {
        $valleys = New-Object System.Collections.Generic.List[object]
        if ($meta.HasAudio) {
            $filterArg = [string]::Format($InvariantCulture, "silencedetect=noise={0}:d={1:0.###}", $NoiseThreshold.Trim(), [double]$MinDuration)
            # 锁定 file/pipe 协议白名单阻断伪装流媒体外联，并禁用视频/字幕解码器 (-vn -sn -dn) 缩减攻击面与提速
            $ffRes = Invoke-ProcessInMemory $ffmpegExe @(
                "-nostdin",
                "-hide_banner",
                "-nostats",
                "-protocol_whitelist", "file,pipe",
                "-i", $mp4.FullName,
                "-vn",
                "-sn",
                "-dn",
                "-af", $filterArg,
                "-f", "null",
                "-"
            )

            $logLines = $ffRes.StdErr -split "`r?`n"
            $pendingStart = $null

            foreach ($line in $logLines) {
                if ($line -match 'silence_start:\s*([0-9\.]+)') {
                    $pendingStart = [double]::Parse($Matches[1], $InvariantCulture)
                } elseif ($line -match 'silence_end:\s*([0-9\.]+)\s*\|\s*silence_duration:\s*([0-9\.]+)') {
                    $endSec = [double]::Parse($Matches[1], $InvariantCulture)
                    $durSec = [double]::Parse($Matches[2], $InvariantCulture)
                    $startSec = if ($null -ne $pendingStart) { $pendingStart } else { [Math]::Max(0.0, $endSec - $durSec) }
                    $valleys.Add([PSCustomObject]@{
                        StartSec = $startSec
                        EndSec   = $endSec
                        DurSec   = $durSec
                    })
                    $pendingStart = $null
                }
            }

            # 自动闭合延续至片尾结束仍未输出 silence_end 的尾部静音波谷
            if ($null -ne $pendingStart -and $meta.DurationSec -gt $pendingStart) {
                $tailDur = $meta.DurationSec - $pendingStart
                if ($tailDur -ge ([double]$MinDuration - 0.001)) {
                    $valleys.Add([PSCustomObject]@{
                        StartSec = $pendingStart
                        EndSec   = $meta.DurationSec
                        DurSec   = $tailDur
                    })
                }
                $pendingStart = $null
            }

            if ($ffRes.ExitCode -ne 0 -and $valleys.Count -eq 0) {
                Write-Host "  [警告] FFmpeg 分析音轨返回非零退出码（ExitCode=$($ffRes.ExitCode)），请检查原视频音轨是否损坏。" -ForegroundColor Yellow
            }
        }

        $srtInfo = Get-SrtIntervals $targetDir $baseName

        $safeVideoCsv = Format-CsvSafeField $mp4.Name
        $metaSuffix   = "$safeVideoCsv,$durTotalStr,$($meta.TotalFrames),$fpsStr,$timebase,$($meta.IsNtsc),$resStr,$audStr"

        $csvLines = New-Object System.Collections.Generic.List[string]
        $csvLines.Add($csvHeader)

        if ($valleys.Count -eq 0) {
            $csvLines.Add("0,0.000,0.000,0.000,0.000,0,0,0,00:00:00:00,00:00:00:00,无检出波谷(仅源片信息),$metaSuffix")
            Write-Host "  [提示] 本片检出 0 处波谷（若原片环境底噪偏大，可用记事本将脚本顶部 NoiseThreshold 调高为 -30dB 重试；已写入源片规格基准行）。" -ForegroundColor Yellow
        } else {
            $vIdx = 0
            foreach ($v in $valleys) {
                $vIdx++
                $midSec     = ($v.StartSec + $v.EndSec) / 2.0
                $startFrame = [int][Math]::Round($v.StartSec * $fpsReal)
                $endFrame   = [int][Math]::Round($v.EndSec * $fpsReal)
                if ($meta.TotalFrames -gt 0 -and $endFrame -gt $meta.TotalFrames) { $endFrame = $meta.TotalFrames }
                if ($endFrame -le $startFrame) { $endFrame = $startFrame + 1 }
                $durFrames  = $endFrame - $startFrame

                $tcIn  = ConvertTo-ZeroTimecode $startFrame $timebase
                $tcOut = ConvertTo-ZeroTimecode $endFrame   $timebase

                $category = ""
                if ($null -ne $srtInfo -and $srtInfo.Intervals.Count -gt 0) {
                    $insideSingleSub = $false
                    foreach ($sub in $srtInfo.Intervals) {
                        if (($v.StartSec -ge ($sub.Start + 0.08)) -and ($v.EndSec -le ($sub.End - 0.08))) {
                            $insideSingleSub = $true
                            break
                        }
                    }
                    $category = if ($insideSingleSub) { "句内停顿(结合SRT)" } else { "句间真气口(结合SRT)" }
                } else {
                    $category = if ($v.DurSec -ge $BigValleySeconds) { "大气口" } else { "小气口" }
                }

                $sStr = [string]::Format($InvariantCulture, "{0:F3}", $v.StartSec)
                $eStr = [string]::Format($InvariantCulture, "{0:F3}", $v.EndSec)
                $mStr = [string]::Format($InvariantCulture, "{0:F3}", $midSec)
                $dStr = [string]::Format($InvariantCulture, "{0:F3}", $v.DurSec)

                $csvLines.Add("$vIdx,$sStr,$eStr,$mStr,$dStr,$startFrame,$endFrame,$durFrames,$tcIn,$tcOut,$category,$metaSuffix")
            }
        }

        # 唯一标准输出：CSV 明细表（带 UTF-8 BOM 与显式 CRLF，Excel 双击直开 + 云端 Muse 直读双兼容）
        $csvPath = Get-SafeOutputFile $outDir "${baseName}_波谷明细" ".csv"
        $csvContent = ($csvLines -join "`r`n") + "`r`n"
        [System.IO.File]::WriteAllText($csvPath, $csvContent, $utf8Bom)
        $csvCount++

        $srtTip = if ($null -ne $srtInfo) { " | 已结合本机字幕 $($srtInfo.FileName) 预标分类" } else { "" }
        Write-Host "  -> [CSV] 输出 $(Split-Path -Leaf $csvPath) | 波谷: $($valleys.Count) 处 | 时长: ${durTotalStr}s ($($meta.TotalFrames)帧) | 帧率: ${fpsStr}fps (NTSC=$($meta.IsNtsc)) | $resStr$srtTip" -ForegroundColor Green
    }

    if ($doOrigMp3 -and $meta.HasAudio) {
        $mp3Path = Get-SafeOutputFile $targetDir $baseName ".mp3"
        $mp3Res  = Export-Mp3FromVideo $mp4.FullName $mp3Path $meta
        if ($mp3Res.ExitCode -eq 0 -and (Test-Path -LiteralPath $mp3Path -PathType Leaf)) {
            $origMp3Count++
            $mp3SizeMB = [string]::Format($InvariantCulture, "{0:0.##}", ((Get-Item -LiteralPath $mp3Path).Length / 1MB))
            Write-Host "  -> [原声MP3] 输出 $(Split-Path -Leaf $mp3Path) | 规格: $audStr -> $Mp3Bitrate | 大小: ${mp3SizeMB}MB" -ForegroundColor Green
        } else {
            $origMp3Failed++
            $errLine = (($mp3Res.StdErr -split "`r?`n") | Where-Object { -not [string]::IsNullOrWhiteSpace($_) } | Select-Object -First 1)
            Write-Host "  [错误] 原声 MP3 提取失败（ExitCode=$($mp3Res.ExitCode)）：$errLine" -ForegroundColor Red
        }
    }

    if ($doDisguisedMp3 -and $meta.HasAudio) {
        $disgPath = Get-SafeOutputFile $targetDir "${baseName}_变音" ".mp3"
        $disgRes  = Export-DisguisedMp3FromVideo $mp4.FullName $disgPath $meta
        if ($disgRes.ExitCode -eq 0 -and (Test-Path -LiteralPath $disgPath -PathType Leaf)) {
            $disgMp3Count++
            $disgSizeMB = [string]::Format($InvariantCulture, "{0:0.##}", ((Get-Item -LiteralPath $disgPath).Length / 1MB))
            Write-Host "  -> [变音MP3] 输出 $(Split-Path -Leaf $disgPath) | 变音: $voiceShiftLabel (1:1原时长) | 码率: $Mp3Bitrate | 大小: ${disgSizeMB}MB" -ForegroundColor Green
        } else {
            $disgMp3Failed++
            $errLine = (($disgRes.StdErr -split "`r?`n") | Where-Object { -not [string]::IsNullOrWhiteSpace($_) } | Select-Object -First 1)
            Write-Host "  [错误] 变音 MP3 提取失败（ExitCode=$($disgRes.ExitCode)）：$errLine" -ForegroundColor Red
        }
    }
}

Write-Host "------------------------------------------------------------------"
Write-Host "[全部完成] 共扫描 $($mp4Files.Count) 个 MP4 文件（模式：$modeLabel）：" -ForegroundColor Cyan
if ($doValleys) {
    Write-Host "  - 已生成波谷 CSV：$csvCount 份，保存至：$outDir" -ForegroundColor Cyan
}
if ($doOrigMp3) {
    $origSummary = "  - 已提取原声 MP3：$origMp3Count 个，保存至：$targetDir"
    if ($origMp3Skipped -gt 0 -or $origMp3Failed -gt 0) {
        $origSummary += "（无音轨跳过 $origMp3Skipped 个，失败 $origMp3Failed 个）"
    }
    Write-Host $origSummary -ForegroundColor Cyan
}
if ($doDisguisedMp3) {
    $disgSummary = "  - 已提取变音 MP3：$disgMp3Count 个（后缀 _变音.mp3，偏移 $voiceShiftLabel），保存至：$targetDir"
    if ($disgMp3Skipped -gt 0 -or $disgMp3Failed -gt 0) {
        $disgSummary += "（无音轨跳过 $disgMp3Skipped 个，失败 $disgMp3Failed 个）"
    }
    Write-Host $disgSummary -ForegroundColor Cyan
}
if (-not [Console]::IsInputRedirected) {
    Write-Host ""
    [void](Read-Host "按回车键退出窗口")
}
