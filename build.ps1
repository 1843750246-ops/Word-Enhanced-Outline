param([string]$WordPia,[string]$OfficePia,[string]$TypeLib,[string]$TlbImp)
$ErrorActionPreference='Stop'
$fx=Join-Path $env:SystemRoot 'Microsoft.NET\Framework64\v4.0.30319\csc.exe'
if(!$WordPia){$WordPia=Join-Path $env:SystemRoot 'assembly\GAC_MSIL\Microsoft.Office.Interop.Word\15.0.0.0__71e9bce111e9429c\Microsoft.Office.Interop.Word.dll'}
if(!$OfficePia){$OfficePia=Join-Path $env:SystemRoot 'assembly\GAC_MSIL\office\15.0.0.0__71e9bce111e9429c\OFFICE.DLL'}
if(!$TypeLib){$TypeLib=Join-Path $env:CommonProgramFiles 'designer\MSADDNDR.OLB'}
if(!$TlbImp){
 $sdk=[Environment]::GetEnvironmentVariable('ProgramFiles(x86)')+'\Microsoft SDKs\Windows'
 $TlbImp=Get-ChildItem -LiteralPath $sdk -Recurse -Filter TlbImp.exe -ErrorAction SilentlyContinue | Where-Object { $_.FullName -match '\\NETFX 4.*\\x64\\TlbImp.exe$' } | Sort-Object FullName -Descending | Select-Object -First 1 -ExpandProperty FullName
}
if(!$TlbImp){throw '未找到 Windows SDK 的 TlbImp.exe，请用 -TlbImp 指明路径。'}
foreach($file in @($fx,$WordPia,$OfficePia,$TypeLib,$TlbImp)){
 if(!(Test-Path -LiteralPath $file -PathType Leaf)){throw "缺少编译依赖 $file"}
}
$bin=Join-Path $PSScriptRoot 'out'
$work=Join-Path $PSScriptRoot 'obj'
[void][IO.Directory]::CreateDirectory($bin)
[void][IO.Directory]::CreateDirectory($work)
$ext=Join-Path $work 'Extensibility.dll'
$dll=Join-Path $bin 'WordOutline15.dll'
$source=Join-Path $PSScriptRoot 'WordOutline.cs'
& $TlbImp $TypeLib /nologo /sysarray /machine:x64 /namespace:Extensibility "/out:$ext"
if($LASTEXITCODE -ne 0){throw '导入 COM 类型库失败'}
& $fx /nologo /target:library /platform:x64 /optimize+ "/out:$dll" /reference:System.Windows.Forms.dll,System.Drawing.dll "/reference:$WordPia,$OfficePia" "/link:$ext" $source
if($LASTEXITCODE -ne 0){throw '编译失败'}
& (Join-Path $PSScriptRoot 'pack.ps1') -Dll $dll


