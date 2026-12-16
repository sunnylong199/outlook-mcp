$ErrorActionPreference='Stop'
Push-Location (Split-Path $PSScriptRoot -Parent)
try {
    $compiler="$env:windir\Microsoft.NET\Framework64\v4.0.30319\csc.exe"
    New-Item -ItemType Directory -Force -Path package-test,release | Out-Null
    $opts=@('/nologo','/optimize+','/r:System.Web.Extensions.dll','/r:Microsoft.CSharp.dll','/r:System.Drawing.dll','/r:System.Windows.Forms.dll')
    & $compiler @opts /target:winexe /out:package-test\OutlookMcp.exe OutlookMcp.cs Tray.cs
    if($LASTEXITCODE){ throw 'Worker build failed' }
    $opts+='/resource:package-test\OutlookMcp.exe,worker'
    & $compiler @opts /define:SETUP_TEST /out:package-test\Check.exe distribution\Setup.cs
    if($LASTEXITCODE){throw 'Test build failed'}
    & .\package-test\Check.exe
    if($LASTEXITCODE){throw 'Isolated setup test failed'}
    & $compiler @opts /target:winexe /out:release\OutlookMcpSetup.exe distribution\Setup.cs
    if($LASTEXITCODE){throw 'Setup build failed'}
    Copy-Item distribution\START-HERE.txt release\START-HERE.txt -Force
    $zip='release\Outlook-MCP-1.1.0-Windows.zip'
    Compress-Archive -LiteralPath release\OutlookMcpSetup.exe,release\START-HERE.txt -DestinationPath $zip -Force
    $hash=(Get-FileHash $zip).Hash
    "$hash  Outlook-MCP-1.1.0-Windows.zip" | Set-Content "$zip.sha256" -Encoding ascii
    Get-ChildItem release
} finally {Pop-Location}
