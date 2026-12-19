# OmniView 安装器：按用户勾选安装编程语言运行环境
# 用法: powershell -ExecutionPolicy Bypass -File install_runtimes.ps1 -Langs "py,node,jdk,go"
param(
    [string]$Langs = ""
)

$ErrorActionPreference = "Continue"
$log = Join-Path (Split-Path -Parent $PSScriptRoot) "runtime_install.log"
function Log($msg) {
    $line = "[{0}] {1}" -f (Get-Date -Format "yyyy-MM-dd HH:mm:ss"), $msg
    Add-Content -Path $log -Value $line -Encoding UTF8
    Write-Host $line
}

$items = @{
    "py"   = @{ Name = "Python 3.12";    Winget = "Python.Python.3.12" }
    "node" = @{ Name = "Node.js LTS";    Winget = "OpenJS.NodeJS.LTS" }
    "jdk"  = @{ Name = "JDK 17 (Temurin)"; Winget = "EclipseAdoptium.Temurin.17.JDK" }
    "go"   = @{ Name = "Go";             Winget = "GoLang.Go" }
}

$want = @()
foreach ($k in ($Langs -split ",")) {
    $k = $k.Trim().ToLower()
    if ($items.ContainsKey($k)) { $want += $k }
}

if ($want.Count -eq 0) {
    Log "未选择运行环境，跳过。"
    exit 0
}

Log ("开始安装运行环境: " + ($want -join ", "))

$winget = Get-Command winget -ErrorAction SilentlyContinue
if (-not $winget) {
    $cand = Join-Path $env:LOCALAPPDATA "Microsoft\WindowsApps\winget.exe"
    if (Test-Path $cand) { $winget = $cand }
}

foreach ($k in $want) {
    $it = $items[$k]
    Log ("==> 安装 " + $it.Name)
    if ($winget) {
        $exe = if ($winget -is [string]) { $winget } else { $winget.Source }
        & $exe install --id $it.Winget -e --silent --disable-interactivity `
            --accept-package-agreements --accept-source-agreements 2>&1 |
            ForEach-Object { Add-Content -Path $log -Value ("    " + $_) -Encoding UTF8 }
        $code = $LASTEXITCODE
        if ($code -eq 0) {
            Log ("    OK (winget)")
            continue
        }
        Log ("    winget 返回 $code，尝试直接下载安装…")
    }

    # 无 winget / winget 失败时的回退：直接下载官方安装包并静默安装
    $tmp = Join-Path $env:TEMP ("omniview_rt_" + $k)
    New-Item -ItemType Directory -Force -Path $tmp | Out-Null
    try {
        if ($k -eq "py") {
            $url = "https://www.python.org/ftp/python/3.12.10/python-3.12.10-amd64.exe"
            $f = Join-Path $tmp "python.exe"
            Invoke-WebRequest -Uri $url -OutFile $f -UseBasicParsing
            Start-Process -FilePath $f -ArgumentList "/quiet","InstallAllUsers=1","PrependPath=1","Include_test=0","TargetDir=D:\APP\python312" -Wait
        } elseif ($k -eq "node") {
            $url = "https://nodejs.org/dist/v22.14.0/node-v22.14.0-x64.msi"
            $f = Join-Path $tmp "node.msi"
            Invoke-WebRequest -Uri $url -OutFile $f -UseBasicParsing
            Start-Process -FilePath "msiexec.exe" -ArgumentList "/i","`"$f`"","/qn","INSTALLDIR=D:\APP\nodejs" -Wait
        } elseif ($k -eq "jdk") {
            $url = "https://api.adoptium.net/v3/binary/latest/17/ga/windows/x64/jdk/hotspot/normal/eclipse"
            $f = Join-Path $tmp "jdk17.msi"
            Invoke-WebRequest -Uri $url -OutFile $f -UseBasicParsing
            Start-Process -FilePath "msiexec.exe" -ArgumentList "/i","`"$f`"","/qn","INSTALLDIR=D:\APP\jdk17" -Wait
        } elseif ($k -eq "go") {
            $url = "https://go.dev/dl/go1.23.6.windows-amd64.msi"
            $f = Join-Path $tmp "go.msi"
            Invoke-WebRequest -Uri $url -OutFile $f -UseBasicParsing
            Start-Process -FilePath "msiexec.exe" -ArgumentList "/i","`"$f`"","/qn","INSTALLDIR=D:\APP\go" -Wait
        }
        Log ("    OK (直接下载)")
    } catch {
        Log ("    安装失败: " + $_.Exception.Message)
    }
}

Log "运行环境安装流程结束。"
exit 0