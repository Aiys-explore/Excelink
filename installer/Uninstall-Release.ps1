# Standalone release-only tool. Defaults to a read-only inspection.
[CmdletBinding()]
param(
    [string]$Package,
    [switch]$Uninstall
)
Set-StrictMode -Version Latest
$ErrorActionPreference='Stop'
. "$PSScriptRoot\Common.ps1"
. "$PSScriptRoot\ReleaseRegistry.ps1"

function Remove-ReleaseRegistration {
    $before=@(Get-WordState)
    if(!@($before | Where-Object {$null -ne $_.Value}).Count){Write-Host 'RELEASE NOT INSTALLED';return}
    foreach($row in $before){
        $expected=$plan[$row.Path][$row.Name]
        if($row.Path -eq $addin -and $row.Name -eq 'LoadBehavior' -and $row.Value -eq 2){continue}
        if(![object]::Equals($row.Value,$expected)){throw '正式版注册状态与所选安装包不一致，已停止。'}
    }
    foreach($p in $root,$dest,$dll){
        if((Get-Item -LiteralPath $p -Force).Attributes -band [IO.FileAttributes]::ReparsePoint){throw '正式版路径为重解析点，已停止。'}
    }
    if((Get-WordFileDigest $dll) -ne $hash){throw '正式版文件不匹配。'}
    Write-Host "RELEASE MATCH  $dll"
    if(!$Uninstall){Write-Host '仅检查，未更改文件或注册表。';return}
    Test-WordClosed
    Write-Host '仅卸载上面的正式版，保留开发版、历史快照、文档和底稿。'
    if((Read-Host '输入 UNINSTALL 确认') -cne 'UNINSTALL'){return}
    Test-WordClosed
    $now=@(Get-WordState)
    foreach($i in 0..($before.Count-1)){
        if(![object]::Equals($before[$i].Value,$now[$i].Value)){throw '注册状态已变化，已取消。'}
    }
    $backup=Join-Path $root ('uninstall-'+[Guid]::NewGuid().ToString('N'))
    [void][IO.Directory]::CreateDirectory($backup)
    $before | ConvertTo-Json -Depth 3 | Set-Content -Encoding UTF8 -LiteralPath "$backup\registry.json"
    [IO.File]::Copy($dll,"$backup\Excelink.dll",$false)
    if((Get-WordFileDigest "$backup\Excelink.dll") -ne $hash){throw '备份校验不符。'}
    $changed=[Collections.Generic.List[object]]::new()
    try{
        foreach($row in $before){
            $changed.Add($row)
            Set-WordValue $row $null
        }
        [IO.File]::Delete($dll)
    }catch{
        foreach($row in $changed){Set-WordValue $row $row.Value}
        throw
    }
    Remove-EmptyRegistrationKeys $plan @('Excelink.Word.Connect','Excelink.Word.TaskPane')
    if(![IO.Directory]::GetFileSystemEntries($dest).Length){[IO.Directory]::Delete($dest,$false)}
    Write-Host "RELEASE UNINSTALLED  $backup"
}

if(!$Package){$Package=$PSScriptRoot}
$Package=(Resolve-Path -LiteralPath $Package -ErrorAction Stop).Path
$packageDll=Join-Path $Package 'bin\Excelink.dll'
$assembly=[Reflection.AssemblyName]::GetAssemblyName($packageDll)
if($assembly.Name -cne 'Excelink'){throw '请选择解压后的正式版安装包。'}
$assemblyVersion=$assembly.Version.ToString()
$version=$assembly.Version.ToString(3)
$hash=Get-WordFileDigest $packageDll
$root=Join-Path ([Environment]::GetFolderPath('LocalApplicationData')) 'Excelink'
$dest=Join-Path $root ('v'+$version+'-'+$hash.Substring(0,12))
$dll=Join-Path $dest 'Excelink.dll'
$progid='Excelink.Word.'
$addin='Software\Microsoft\Office\Word\Addins\'+$progid+'Connect'
$plan=[ordered]@{}
Initialize-ReleasePlan
$hk=[Microsoft.Win32.RegistryKey]::OpenBaseKey('CurrentUser',(Get-WordView))
try{Remove-ReleaseRegistration}finally{$hk.Dispose()}
