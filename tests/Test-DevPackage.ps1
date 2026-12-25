# Read-only smoke test of the locally built DEV package. Run in Windows PowerShell.
[CmdletBinding()]
param([Parameter(Mandatory)][string]$Package)
Set-StrictMode -Version Latest
$ErrorActionPreference='Stop'
$Package=(Resolve-Path -LiteralPath $Package).Path
$scriptPath=Join-Path $Package 'ExcelinkDev.ps1'
$setup=Get-Content -LiteralPath $scriptPath -Raw -Encoding UTF8
foreach($name in 'Check','Install','Start','Uninstall'){
    $bat=Get-Content -LiteralPath (Join-Path $Package "$name-Dev.bat") -Raw
    if(!$bat.Contains("ExcelinkDev.ps1"" -Mode $name")){throw "Wrong DEV launcher: $name"}
}
$files=@(Get-ChildItem -LiteralPath $Package -Recurse -File)
$code=@($files | Where-Object Extension -In '.ps1','.bat','.dll','.exe')
if($code.Count -ne 7 -or ![IO.File]::Exists((Join-Path $Package 'ExcelinkDev.Update.exe'))){throw 'Unexpected executables in DEV package'}
foreach($name in '财报.docx','字段映射.xlsx','财报底稿.xlsx'){
    if(!(Test-Path -LiteralPath (Join-Path $Package "examples\$name") -PathType Leaf)){throw "Missing example: $name"}
}
$dll=Join-Path $Package 'bin\ExcelinkDev.dll'
$bytes=[IO.File]::ReadAllBytes($dll)
$sha=[Security.Cryptography.SHA256]::Create()
try{$hash=[BitConverter]::ToString($sha.ComputeHash($bytes)).Replace('-','')}finally{$sha.Dispose()}
if(!$setup.Contains($hash) -or !$setup.Contains('LoadBehavior=0') -or
    !$setup.Contains('$progid=''ExcelinkDev.Word.Connect''') -or
    $setup -match 'A74F61DC-F399|05D3806F-79B7|@HASH@|@COMMON@'){
    throw 'Invalid DEV hash, registration or defaults'
}
# A mixed old/new launcher and DLL must not pass the package check.
$wait=$setup.IndexOf('$ready.WaitOne(')
if (!$setup.Contains('Local\ExcelinkDev.Ready.$processId') -or $wait -lt 0 -or
    $setup.IndexOf('$app.Visible=$true') -le $wait) {
    throw 'DEV must wait for pane isolation before showing Word'
}
$assembly=[Reflection.Assembly]::Load($bytes)
if (!$assembly.GetType('Excelink.Word.DevPane')){throw 'Missing DEV pane isolation'}
$updater=[Reflection.AssemblyName]::GetAssemblyName((Join-Path $Package 'ExcelinkDev.Update.exe'))
if($updater.Name -cne 'ExcelinkDev.Update' -or $updater.Version -ne $assembly.GetName().Version){throw 'DEV updater identity mismatch'}
$toolHash=(Get-FileHash -LiteralPath (Join-Path $Package 'ExcelinkDev.Update.exe') -Algorithm SHA256).Hash
if (!$setup.Contains('$worker=Join-Path $dest ') -or !$setup.Contains('[IO.File]::Copy($workerSource,$worker,$false)')){throw 'DEV must use its installed local updater'}
if (!$setup.Contains($toolHash) -or !$setup.Contains('--session') -or !$assembly.GetType('Excelink.Word.DevUpgradeBar')){throw 'Missing DEV session or updater digest'}
if($assembly.GetType('Excelink.Word.Updater')){throw 'The updater must not run inside Word'}
if($assembly.GetName().Name -cne 'ExcelinkDev'){throw 'Wrong assembly'}
foreach($class in 'Connect','TaskPaneControl'){
    $type=$assembly.GetType("Excelink.Word.$class",$true)
    $id=$type.GetCustomAttributes([Runtime.InteropServices.ProgIdAttribute],$false)[0].Value
    $expected='ExcelinkDev.Word.'+$class.Replace('Control','')
    if($id -cne $expected -or !$setup.Contains($type.GUID.ToString('B').ToUpperInvariant())){
        throw "DEV COM identity mismatch: $class"
    }
}
Write-Host "DEV PACKAGE PASS  $hash"
