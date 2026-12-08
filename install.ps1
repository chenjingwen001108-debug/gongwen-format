<#
.SYNOPSIS
    gongwen-format 一键安装脚本（Windows）

.DESCRIPTION
    自动检测 Python、安装 python-docx、把“党政机关公文排版”技能复制到
    DSH 技能目录，并跑一次自检。可以在解压后的仓库目录里直接运行，
    也可以单独运行本脚本（会自动从 GitHub 下载仓库）。

.EXAMPLE
    powershell -ExecutionPolicy Bypass -File .\install.ps1

.EXAMPLE
    powershell -ExecutionPolicy Bypass -File .\install.ps1 -TargetDir "D:\skills\gongwen-format"
#>
[CmdletBinding()]
param(
    [string]$TargetDir = (Join-Path $env:USERPROFILE ".dsh\skills\gongwen-format"),
    [string]$PythonExe = "",
    [switch]$SkipSelfTest
)

$ErrorActionPreference = "Stop"
$ProgressPreference = "SilentlyContinue"
$env:PYTHONUTF8 = "1"
$env:PYTHONIOENCODING = "utf-8"
try { [Console]::OutputEncoding = [System.Text.Encoding]::UTF8 } catch {}
try { [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12 } catch {}

$RepoUrl = "https://github.com/chenjingwen001108-debug/gongwen-format"
$ZipUrl = "$RepoUrl/archive/refs/heads/main.zip"

function Step($msg) { Write-Host "`n>>> $msg" -ForegroundColor Cyan }
function Ok($msg) { Write-Host "    [OK] $msg" -ForegroundColor Green }
function Warn2($msg) { Write-Host "    [!] $msg" -ForegroundColor Yellow }

# ---------------------------------------------------------------------------
# 1. 定位源文件
# ---------------------------------------------------------------------------
Step "定位安装文件"
$SourceDir = $null
if ($PSScriptRoot -and (Test-Path (Join-Path $PSScriptRoot "scripts\format_gongwen.py"))) {
    $SourceDir = $PSScriptRoot
    Ok "使用当前目录：$SourceDir"
}
else {
    $tmp = Join-Path $env:TEMP ("gongwen-install-" + [Guid]::NewGuid().ToString("N"))
    New-Item -ItemType Directory -Force -Path $tmp | Out-Null
    Write-Host "    正在从 GitHub 下载仓库..."
    $zip = Join-Path $tmp "repo.zip"
    Invoke-WebRequest -Uri $ZipUrl -OutFile $zip -UseBasicParsing
    Expand-Archive -Path $zip -DestinationPath $tmp -Force
    $SourceDir = Get-ChildItem $tmp -Directory |
        Where-Object { Test-Path (Join-Path $_.FullName "scripts\format_gongwen.py") } |
        Select-Object -First 1 -ExpandProperty FullName
    if (-not $SourceDir) { throw "压缩包里没有找到 scripts\format_gongwen.py" }
    Ok "已下载到临时目录"
}

# ---------------------------------------------------------------------------
# 2. 检测 Python（要求 3.9+）
# ---------------------------------------------------------------------------
Step "检测 Python"
$PyExe = $null
$PyArgList = @()

function Try-Python([string]$exe, [string[]]$prefix) {
    try {
        $v = & $exe @prefix -c "import sys; print('%d.%d' % sys.version_info[:2])" 2>$null
        if ($LASTEXITCODE -eq 0 -and $v) { return [string]$v }
    }
    catch {}
    return $null
}

$candidates = @()
if ($PythonExe) { $candidates += , @($PythonExe, @()) }
$candidates += , @("py", @("-3"))
$candidates += , @((Join-Path $env:USERPROFILE ".dsh\dsh-runtimes\dsh-primary-runtime\dependencies\python\python.exe"), @())
$candidates += , @("python", @())

foreach ($c in $candidates) {
    $exe = $c[0]
    $prefix = @($c[1])
    if ($exe -ne "py" -and $exe -ne "python" -and -not (Test-Path $exe)) { continue }
    $ver = Try-Python $exe $prefix
    if (-not $ver) { continue }
    $parts = $ver.Split(".")
    if ([int]$parts[0] -lt 3 -or ([int]$parts[0] -eq 3 -and [int]$parts[1] -lt 9)) {
        Warn2 "找到 Python $ver，版本过低（需要 3.9+）：$exe"
        continue
    }
    $PyExe = $exe
    $PyArgList = $prefix
    Ok "找到 Python $ver：$exe"
    break
}

if (-not $PyExe) {
    Write-Host ""
    Write-Host "没有找到可用的 Python（需要 3.9 或更高版本）。" -ForegroundColor Red
    Write-Host "请先安装 Python：https://www.python.org/downloads/ （安装时勾选 Add Python to PATH）"
    Write-Host "或者先安装 DeepSeek Harness，它会自带 Python。"
    exit 1
}

# ---------------------------------------------------------------------------
# 3. 安装依赖 python-docx
# ---------------------------------------------------------------------------
Step "检查依赖 python-docx"
& $PyExe @PyArgList -c "import docx" 2>$null
if ($LASTEXITCODE -eq 0) {
    Ok "python-docx 已安装"
}
else {
    Write-Host "    正在安装 python-docx ..."
    & $PyExe @PyArgList -m pip install --user --disable-pip-version-check --quiet python-docx
    if ($LASTEXITCODE -ne 0) {
        Warn2 "pip 安装失败，尝试使用国内镜像..."
        & $PyExe @PyArgList -m pip install --user --disable-pip-version-check --quiet -i https://pypi.tuna.tsinghua.edu.cn/simple python-docx
    }
    & $PyExe @PyArgList -c "import docx" 2>$null
    if ($LASTEXITCODE -ne 0) {
        throw "python-docx 安装失败，请手动执行：$PyExe -m pip install python-docx"
    }
    Ok "python-docx 安装完成"
}

# ---------------------------------------------------------------------------
# 4. 复制技能文件
# ---------------------------------------------------------------------------
Step "安装到技能目录"
$srcFull = [System.IO.Path]::GetFullPath($SourceDir).TrimEnd("\")
$dstFull = [System.IO.Path]::GetFullPath($TargetDir).TrimEnd("\")
if ($srcFull -ieq $dstFull) {
    Ok "源目录就是目标目录，跳过复制"
}
else {
    New-Item -ItemType Directory -Force -Path $TargetDir | Out-Null
    $items = @("SKILL.md", "README.md", "LICENSE", "install.ps1", "scripts", "references", "examples")
    foreach ($item in $items) {
        $src = Join-Path $SourceDir $item
        if (Test-Path $src) {
            Copy-Item $src -Destination $TargetDir -Recurse -Force
        }
    }
    Ok "已复制到：$TargetDir"
}

# ---------------------------------------------------------------------------
# 5. 自检
# ---------------------------------------------------------------------------
if (-not $SkipSelfTest) {
    Step "运行自检（排版一份示例公文）"
    $sample = Join-Path $TargetDir "examples\sample_input.docx"
    $testOut = Join-Path $env:TEMP ("gongwen-selftest-" + [Guid]::NewGuid().ToString("N") + ".docx")
    if (Test-Path $sample) {
        & $PyExe @PyArgList (Join-Path $TargetDir "scripts\format_gongwen.py") $sample $testOut
        if ((Test-Path $testOut) -and (Get-Item $testOut).Length -gt 0) {
            Ok "自检通过，生成的测试文件：$testOut"
            Remove-Item $testOut -Force -ErrorAction SilentlyContinue
        }
        else {
            Warn2 "自检未通过，请把上面的报错发给我"
        }
    }
    else {
        Warn2 "没有找到示例文件，跳过自检"
    }
}

# ---------------------------------------------------------------------------
# 6. 完成提示
# ---------------------------------------------------------------------------
Write-Host ""
Write-Host "================ 安装完成 ================" -ForegroundColor Green
Write-Host "技能目录：$TargetDir"
Write-Host ""
Write-Host "怎么用："
Write-Host "  1) DeepSeek Harness：新开一个会话，上传 Word，说“按公文格式排版”"
Write-Host "  2) 命令行：& `"$PyExe`" `"$TargetDir\scripts\format_gongwen.py`" 输入.docx 输出.docx"
Write-Host ""
Write-Host "提示：本机没有方正小标宋、仿宋_GB2312、楷体_GB2312 时，会自动替换为等效字体，不影响使用。"
Write-Host "如需要在 DSH 中使用，安装后请重启 DSH 或新开会话。"
Write-Host "==========================================" -ForegroundColor Green
