param([Parameter(Mandatory=$true)][string]$Dll)
$ErrorActionPreference='Stop'
$dllPath=(Resolve-Path -LiteralPath $Dll).Path
if([Reflection.AssemblyName]::GetAssemblyName($dllPath).FullName -ne 'WordOutline15, Version=1.5.0.0, Culture=neutral, PublicKeyToken=null'){throw '版本或程序集名称不匹配'}
$fx=Join-Path $env:SystemRoot 'Microsoft.NET\Framework64\v4.0.30319\csc.exe'
$dist=Join-Path $PSScriptRoot 'out\share'
[void][IO.Directory]::CreateDirectory($dist)
$exe=Join-Path $dist 'WordOutline-1.5-Setup.exe'
$source=Join-Path $PSScriptRoot 'Setup.cs'
& $fx /nologo /target:winexe /platform:x64 /optimize+ "/out:$exe" /reference:System.Windows.Forms.dll,System.Drawing.dll "/resource:$dllPath,WordOutline15.dll" $source
if($LASTEXITCODE -ne 0){throw '编译安装程序失败'}
$doc=Join-Path $dist '使用说明.md'
Copy-Item -LiteralPath (Join-Path $PSScriptRoot '使用说明.md') -Destination $doc -Force
$hash=Join-Path $dist 'SHA256.txt'
@((Get-FileHash -LiteralPath $exe).Hash+'  WordOutline-1.5-Setup.exe'
  (Get-FileHash -LiteralPath $doc).Hash+'  使用说明.md')|Set-Content -LiteralPath $hash -Encoding UTF8
$zip=Join-Path $PSScriptRoot 'out\WordOutline-1.5-x64.zip'
Compress-Archive -LiteralPath @($exe,$doc,$hash) -DestinationPath $zip -Force
Write-Output $zip

