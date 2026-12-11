param(
    [ValidatePattern('^\d+\.\d+\.\d+$')]
    [string]$Version = '5.0.0',
    [string]$Output = (Join-Path $PSScriptRoot 'dist')
)
$ErrorActionPreference = 'Stop'
New-Item -ItemType Directory -Force $Output | Out-Null
$Output = (Resolve-Path $Output).Path
$versionFile = Join-Path $Output 'BuildVersion.cs'
Set-Content -Encoding UTF8 $versionFile "[assembly: System.Reflection.AssemblyVersion(`"$Version.0`")]"
$compiler = Join-Path $env:WINDIR 'Microsoft.NET\Framework64\v4.0.30319\csc.exe'
$references = 'System.Windows.Forms', 'System.Drawing', 'System.Xml.Linq', 'System.IO.Compression',
    'System.IO.Compression.FileSystem', 'Microsoft.CSharp', 'System.Net.Http', 'System.Web.Extensions'
$references = $references | ForEach-Object { "/r:$_.dll" }
& $compiler /nologo /target:winexe "/out:$Output\OutlookEmailLooper.exe" "/win32manifest:$PSScriptRoot\Mailer.manifest" @references (Join-Path $PSScriptRoot 'Mailer.cs') (Join-Path $PSScriptRoot 'ReleaseUpdates.cs') $versionFile
if ($LASTEXITCODE -ne 0) { throw 'Build fehlgeschlagen.' }
Remove-Item -LiteralPath $versionFile
