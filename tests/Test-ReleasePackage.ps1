# Read-only. Validate an extracted stable package without starting Word or installing it.
[CmdletBinding()]
param([Parameter(Mandatory=$true)][string]$Package)
Set-StrictMode -Version Latest
$ErrorActionPreference='Stop'
$dir=(Resolve-Path -LiteralPath $Package).Path
$files=@(Get-ChildItem -LiteralPath $dir -File -Recurse -Force)
if(@($files | Where-Object Extension -in '.exe','.msi','.com','.scr','.vbs','.js','.pdb').Count){
    throw 'Unexpected executable or debug file in stable package.'
}
if(@($files | Where-Object Extension -eq '.dll').Count -ne 1){throw 'Expected one DLL.'}
foreach($item in 'Check.bat','Install.bat','Restore.bat','QuickStart.txt','Updates.md',
                 'examples\财报.docx','examples\财报底稿.xlsx','examples\字段映射.xlsx'){
    if(![IO.File]::Exists((Join-Path $dir $item))){throw "Missing $item"}
}
$file=Join-Path $dir 'bin\Excelink.dll'
$asm=[Reflection.Assembly]::Load([IO.File]::ReadAllBytes($file))
$setup=Get-Content -LiteralPath (Join-Path $dir 'Excelink.ps1') -Raw -Encoding UTF8
$version=$asm.GetName().Version.ToString(3)
if($asm.GetName().Name -cne 'Excelink' -or !$setup.Contains((Get-FileHash -LiteralPath $file).Hash) -or
    !$setup.Contains("version='$version'") -or !$setup.Contains('LoadBehavior=3') -or
    $setup -match 'ExcelinkDev|Start-Process|CurrentVersion\\Run|@VERSION@|@HASH@'){
    throw 'Stable package identity, setup or version mismatch.'
}
if(!$asm.GetType('Excelink.Word.ReleaseSession') -or $asm.EntryPoint){throw 'Expected in-process stable updates.'}
foreach($typeName in 'Connect','TaskPaneControl'){
    $type=$asm.GetType("Excelink.Word.$typeName",$true)
    $id=$type.GetCustomAttributes([Runtime.InteropServices.ProgIdAttribute],$false)[0].Value
    if($id -cne ('Excelink.Word.'+$typeName.Replace('Control','')) -or !$setup.Contains($type.GUID.ToString('B').ToUpperInvariant())){
        throw "Unexpected COM identity $typeName"
    }
}
Write-Output "Stable v$version PASS. Correct COM identity, version, single DLL and no standalone executable."
