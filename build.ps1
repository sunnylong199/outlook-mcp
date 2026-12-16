$ErrorActionPreference='Stop'
& "$env:windir\Microsoft.NET\Framework64\v4.0.30319\csc.exe" /nologo /target:winexe /optimize+ /r:System.Web.Extensions.dll /r:Microsoft.CSharp.dll /r:System.Drawing.dll /r:System.Windows.Forms.dll "/out:$PSScriptRoot\OutlookMcp.exe" "$PSScriptRoot\OutlookMcp.cs" "$PSScriptRoot\Tray.cs"
if ($LASTEXITCODE) { throw 'Compilation failed' }
