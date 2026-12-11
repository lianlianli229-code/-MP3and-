$ErrorActionPreference = "Stop"

$repoRoot = Split-Path -Parent $PSScriptRoot
$batPath  = Join-Path $repoRoot "批量提取MP4气口波谷与MP3_自带FFmpeg安装版.bat"

if (-not (Test-Path -LiteralPath $batPath -PathType Leaf)) {
    throw "未找到批处理文件：$batPath"
}

# 1. 编码与换行符检查（Windows .bat 必须为 UTF-8 无 BOM + 全 CRLF）
$bytes  = [System.IO.File]::ReadAllBytes($batPath)
$hasBom = ($bytes.Length -ge 3 -and $bytes[0] -eq 0xEF -and $bytes[1] -eq 0xBB -and $bytes[2] -eq 0xBF)
if ($hasBom) {
    throw "编码检查失败：.bat 不得包含 UTF-8 BOM。"
}

$rawText = [System.Text.Encoding]::UTF8.GetString($bytes)
$lfOnly  = ([regex]::Matches($rawText, '(?<!\r)\n')).Count
$crlfCnt = ([regex]::Matches($rawText, '\r\n')).Count
if ($lfOnly -gt 0 -or $crlfCnt -eq 0) {
    throw "换行符检查失败：CRLF=$crlfCnt, LF_Only=$lfOnly（需全量 CRLF）。"
}

# 2. PowerShell AST 语法解析校验
$lines = [System.IO.File]::ReadAllLines($batPath, [System.Text.Encoding]::UTF8)
$idx   = [Array]::IndexOf($lines, "# === POWERSHELL START ===")
if ($idx -lt 0) {
    throw "未找到 # === POWERSHELL START === 标记。"
}

$psCode = $lines[($idx + 1)..($lines.Length - 1)] -join "`n"
$tokens = $null
$errors = $null
$ast    = [System.Management.Automation.Language.Parser]::ParseInput($psCode, [ref]$tokens, [ref]$errors)
if ($errors.Count -gt 0) {
    $errors | Format-List | Out-String | Write-Error
    throw "PowerShell 语法解析存在 $($errors.Count) 个错误。"
}

# 3. 安全辅助函数单元测试（仅在内存中实例化函数并做边界断言）
$InvariantCulture = [System.Globalization.CultureInfo]::InvariantCulture
$NoiseThreshold   = "-35dB"
$MinDuration      = 0.18
$BigValleySeconds = 0.40
$OutputFolderName = "气口波谷提取结果"
$Mp3Bitrate       = "192k"
$VoiceSemitones   = 3.6
$DefaultRunMode   = "1"

$targetFns = @("Assert-SafeConfig", "Format-CsvSafeField", "Test-SafeZipArchive")
$fnDefs = $ast.FindAll({
    param($n)
    $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and ($n.Name -in $targetFns)
}, $false)
foreach ($fn in $fnDefs) {
    . ([ScriptBlock]::Create($fn.Extent.Text))
}

Assert-SafeConfig

foreach ($badCase in @(
    { $script:MinDuration = "NaN"; Assert-SafeConfig },
    { $script:BigValleySeconds = "Infinity"; Assert-SafeConfig },
    { $script:VoiceSemitones = "3,6"; Assert-SafeConfig },
    { $script:VoiceSemitones = 0.5; Assert-SafeConfig },
    { $script:DefaultRunMode = "9"; Assert-SafeConfig }
)) {
    $threw = $false
    try { & $badCase } catch { $threw = $true }
    if (-not $threw) { throw "Assert-SafeConfig 未拦截非法配置用例。" }
    $MinDuration = 0.18; $BigValleySeconds = 0.40; $VoiceSemitones = 3.6; $DefaultRunMode = "1"
}

if ((Format-CsvSafeField " =cmd|calc.mp4") -ne "`"' =cmd|calc.mp4`"") {
    throw "Format-CsvSafeField 未能正确拦截含前导空白的公式注入。"
}

# 4. ZIP 路径穿越与符号链接防护测试
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem
$tmpDir = Join-Path ([System.IO.Path]::GetTempPath()) ("bat_verify_" + [guid]::NewGuid().ToString("N"))
New-Item -ItemType Directory -Path $tmpDir | Out-Null
try {
    $goodZip = Join-Path $tmpDir "good.zip"
    $z1 = [System.IO.Compression.ZipFile]::Open($goodZip, [System.IO.Compression.ZipArchiveMode]::Create)
    $e1 = $z1.CreateEntry("ffmpeg-9.1/bin/ffmpeg.exe"); $e1.ExternalAttributes = 0x20; $z1.Dispose()

    $symZip = Join-Path $tmpDir "sym.zip"
    $z2 = [System.IO.Compression.ZipFile]::Open($symZip, [System.IO.Compression.ZipArchiveMode]::Create)
    $e2 = $z2.CreateEntry("ffmpeg-9.1/bin/link"); $e2.ExternalAttributes = (0xA1FF -shl 16); $z2.Dispose()

    $travZip = Join-Path $tmpDir "trav.zip"
    $z3 = [System.IO.Compression.ZipFile]::Open($travZip, [System.IO.Compression.ZipArchiveMode]::Create)
    $null = $z3.CreateEntry("ffmpeg-9.1/../../evil.txt"); $z3.Dispose()

    if (-not (Test-SafeZipArchive $goodZip $tmpDir)) { throw "Test-SafeZipArchive 误拒了合法 ZIP。" }
    if (Test-SafeZipArchive $symZip $tmpDir)       { throw "Test-SafeZipArchive 未拦截符号链接条目。" }
    if (Test-SafeZipArchive $travZip $tmpDir)      { throw "Test-SafeZipArchive 未拦截路径穿越条目。" }
} finally {
    Remove-Item -LiteralPath $tmpDir -Recurse -Force -ErrorAction SilentlyContinue
}

Write-Host "[PASS] 编码无BOM、全CRLF(${crlfCnt}行)、语法树0报错、配置与ZIP安全测试全部通过！" -ForegroundColor Green
