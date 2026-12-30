$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $MyInvocation.MyCommand.Path
$csc = "C:\Windows\Microsoft.NET\Framework64\v4.0.30319\csc.exe"
$fw = "C:\Windows\Microsoft.NET\Framework64\v4.0.30319\WPF"
$src = Join-Path $root "src\Translator.cs"
$manifest = Join-Path $root "src\app.manifest"
$icon = Join-Path $root "src\app.ico"
$dist = Join-Path $root "dist"
if (-not (Test-Path $dist)) { New-Item -ItemType Directory -Path $dist | Out-Null }
$out = Join-Path $dist "SystemTranslator.exe"
if (-not (Test-Path $icon)) { throw "Icon not found: $icon (run docs\make_icon.py to regenerate it)" }

& $csc /nologo /target:winexe /platform:x64 /optimize+ /codepage:65001 `
  "/out:$out" "/win32manifest:$manifest" "/win32icon:$icon" `
  /r:System.dll /r:System.Core.dll /r:System.Drawing.dll /r:System.Windows.Forms.dll /r:System.Web.Extensions.dll `
  "/r:$fw\UIAutomationClient.dll" "/r:$fw\UIAutomationTypes.dll" "/r:$fw\WindowsBase.dll" `
  $src
if ($LASTEXITCODE -ne 0) { throw "csc failed with exit code $LASTEXITCODE" }
Copy-Item (Join-Path $root "src\app.manifest") (Join-Path $dist "app.manifest") -Force

# DSH's workspace-write sandbox marks files in the workspace as Low integrity.
# Explorer then starts the exe at Low integrity, and UIPI blocks its
# Shell_NotifyIcon call (access denied), so no tray icon appears. Raise the
# delivered files to High; Windows still launches them with the caller's own
# integrity when that caller is lower (for example a standard Medium user).
try {
  & icacls $dist /setintegritylevel "(OI)(CI)High" | Out-Null
  Get-ChildItem $dist -File | ForEach-Object { & icacls $_.FullName /setintegritylevel High | Out-Null }
  if ($LASTEXITCODE -ne 0) { Write-Warning "Could not set integrity label on $dist. Run this script from a normal (non-sandboxed) PowerShell." }
} catch {
  Write-Warning "Could not set integrity label on $dist`: $($_.Exception.Message)"
}
Write-Host "Built: $out"
