param([string]$Platform = "x86")
$ErrorActionPreference = "Stop"
try { [Console]::OutputEncoding = New-Object System.Text.UTF8Encoding($false) } catch { }
$out = Join-Path $PSScriptRoot "..\src\PartyLedger\bin\$Platform\Release"
$must = @(
    "PartyLedger.exe", "PartyLedger.exe.config", "NLog.config", "System.Data.SQLite.dll",
    "$Platform\SQLite.Interop.dll", "ClosedXML.dll", "ClosedXML.Parser.dll",
    "DocumentFormat.OpenXml.dll", "DocumentFormat.OpenXml.Framework.dll",
    "ExcelNumberFormat.dll", "Microsoft.Bcl.HashCode.dll", "RBush.dll", "RBush.Signed.dll",
    "SixLabors.Fonts.dll", "System.Buffers.dll", "System.Memory.dll", "System.IO.Packaging.dll",
    "System.Numerics.Vectors.dll", "System.Runtime.CompilerServices.Unsafe.dll", "NLog.dll"
)
$missing = @($must | Where-Object { -not (Test-Path -LiteralPath (Join-Path $out $_)) -or (Get-Item -LiteralPath (Join-Path $out $_)).Length -le 0 })
if ($missing.Count -gt 0) {
    Write-Host "X 缺失或为空的必需文件：" -ForegroundColor Red
    $missing | ForEach-Object { Write-Host "   $_" -ForegroundColor Red }
    exit 1
}
Write-Host ("OK 全部 {0} 项必需文件就位" -f $must.Count) -ForegroundColor Green

$exePath = Join-Path $out "PartyLedger.exe"
$bytes = [System.IO.File]::ReadAllBytes($exePath)
$peOffset = [BitConverter]::ToInt32($bytes, 0x3C)
$machine = [BitConverter]::ToUInt16($bytes, $peOffset + 4)
$expected = if ($Platform -eq "x64") { 0x8664 } else { 0x014C }
if ($machine -ne $expected) { Write-Host ("X PE Machine 不符（期望 0x{0:X4}，实际 0x{1:X4}）" -f $expected, $machine) -ForegroundColor Red; exit 1 }
$ascii = [System.Text.Encoding]::ASCII.GetString($bytes)
if (-not $ascii.Contains(".NETFramework,Version=v4.8")) { Write-Host "X 缺少 net48 目标框架标记" -ForegroundColor Red; exit 1 }
Write-Host ("OK 可执行文件 PE Machine=0x{0:X4}，目标框架 v4.8" -f $machine) -ForegroundColor Green

$cfgPath = Join-Path $out "PartyLedger.exe.config"
[xml]$cfg = Get-Content -LiteralPath $cfgPath -Raw -Encoding UTF8
$startup = $cfg.configuration.startup.supportedRuntime
if ($startup.version -ne "v4.0" -or $startup.sku -ne ".NETFramework,Version=v4.8") { Write-Host "X supportedRuntime 必须为 v4.0 / .NETFramework,Version=v4.8" -ForegroundColor Red; exit 1 }
$raw = Get-Content -LiteralPath $cfgPath -Raw -Encoding UTF8
foreach ($asm in @("System.Memory", "System.Buffers", "System.Runtime.CompilerServices.Unsafe", "System.Numerics.Vectors")) {
    if ($raw -notmatch ('name="' + [regex]::Escape($asm) + '"')) { Write-Host ("X exe.config 缺少 " + $asm + " 的 bindingRedirect") -ForegroundColor Red; exit 1 }
}
if ($raw -notmatch "PerMonitorV2") { Write-Host "X exe.config 缺少 PerMonitorV2" -ForegroundColor Red; exit 1 }
Write-Host "OK exe.config：v4.8 supportedRuntime / bindingRedirect / PerMonitorV2" -ForegroundColor Green
$manifestPath = Join-Path $PSScriptRoot "..\src\PartyLedger\app.manifest"
$manifestRaw = Get-Content -LiteralPath $manifestPath -Raw -Encoding UTF8
if ($manifestRaw.ToLowerInvariant().Contains("dpiaware")) { Write-Host "X app.manifest 含有 DPI 节点字样！" -ForegroundColor Red; exit 1 }
if ($manifestRaw -notmatch "35138b9a-5d96-4fbd-8e2d-a2440225f93a") { Write-Host "X app.manifest 缺少 Win7 supportedOS GUID" -ForegroundColor Red; exit 1 }
Write-Host "绿色交付自检全部通过：$out" -ForegroundColor Green
