param(
    [ValidateSet('Dev','Release')][string]$Channel='Dev',
    [string]$MSBuild,
    [string]$OfficePath,
    [string]$ExtensibilityPath = "${env:ProgramFiles(x86)}\Common Files\Microsoft Shared\MSEnv\PublicAssemblies\extensibility.dll",
    [string]$FrameworkPathOverride,
    [string]$Version
)
$ErrorActionPreference='Stop'
Set-Location -LiteralPath $PSScriptRoot
if (!$PSBoundParameters.ContainsKey('Version')) {
    $project = [xml](Get-Content -Raw src\Excelink.csproj)
    $Version = if($Channel -eq 'Release'){'1.2.0'}else{$project.Project.PropertyGroup.ExcelinkVersion.InnerText}
}
if ($Version -notmatch '^(0|[1-9][0-9]*)\.(0|[1-9][0-9]*)\.(0|[1-9][0-9]*)\z') { throw "Version must look like 1.1.0: $Version" }
$assemblyVersion = "$Version.0"
if (!$MSBuild) {
    $vswhere="${env:ProgramFiles(x86)}\Microsoft Visual Studio\Installer\vswhere.exe"
    $MSBuild= & $vswhere -latest -products '*' -requires Microsoft.Component.MSBuild -find 'MSBuild\**\Bin\MSBuild.exe' | Select-Object -First 1
}
if (!$OfficePath) {
    $officeCandidates = @(
        "$env:ProgramFiles\Microsoft Office\root\vfs\ProgramFilesX86\Microsoft Office\Office16\DCF\office.dll",
        "${env:ProgramFiles(x86)}\Microsoft Office\root\vfs\ProgramFilesX86\Microsoft Office\Office16\DCF\office.dll",
        "$env:ProgramFiles\Microsoft Office\Office16\DCF\office.dll",
        "${env:ProgramFiles(x86)}\Microsoft Office\Office16\DCF\office.dll"
    )
    $OfficePath = $officeCandidates | Where-Object { Test-Path -LiteralPath $_ -PathType Leaf } | Select-Object -First 1
}
foreach($f in @($MSBuild,$OfficePath,$ExtensibilityPath)){
    if(!$f -or !(Test-Path -LiteralPath $f -PathType Leaf)){throw "Build dependency missing: $f"}
}
$options=@('/nologo','/t:Rebuild','/v:minimal',"/p:ExcelinkChannel=$Channel","/p:ExcelinkVersion=$Version","/p:OfficePath=$OfficePath","/p:ExtensibilityPath=$ExtensibilityPath")
if ($FrameworkPathOverride){$options+="/p:FrameworkPathOverride=$FrameworkPathOverride"}
& $MSBuild src\Excelink.csproj @options
if ($LASTEXITCODE -ne 0){throw 'Build failed'}
$dev = $Channel -eq 'Dev'
$name = if($dev){'ExcelinkDev'}else{'Excelink'}
$dll="src\bin\$Channel\$name.dll"
$file = Get-Item -LiteralPath $dll
if ([Reflection.AssemblyName]::GetAssemblyName($file.FullName).Version.ToString() -ne $assemblyVersion -or
    $file.VersionInfo.FileVersion -ne $assemblyVersion -or $file.VersionInfo.ProductVersion -ne $Version) {
    throw "Built DLL version does not match package version $Version"
}
$algorithm=[Security.Cryptography.SHA256]::Create()
try{$hash=[BitConverter]::ToString($algorithm.ComputeHash([IO.File]::ReadAllBytes($file.FullName))).Replace('-','')}
finally{$algorithm.Dispose()}
$short=$hash.Substring(0,12)
$folder=Join-Path $PSScriptRoot "dist\$Channel\v$Version-$short"
if(Test-Path -LiteralPath $folder){$folder+='-'+[Guid]::NewGuid().ToString('N').Substring(0,8)}
$dir=Join-Path $folder $name
$zip=Join-Path $folder "$name-v$Version-Windows.zip"
if(Test-Path -LiteralPath $folder){throw "Build already exists. Preserve or move $folder first."}
New-Item -Type Directory "$dir\bin" -Force | Out-Null
Copy-Item $dll "$dir\bin"

$common=Get-Content installer\Common.ps1 -Encoding UTF8 -Raw
if($dev){
    & $MSBuild src\Updater.csproj @options
    if ($LASTEXITCODE -ne 0){throw 'Updater build failed'}
    Copy-Item "src\bin\$Channel\$name.Update.exe" $dir
    $workerHash=(Get-FileHash -LiteralPath "$dir\ExcelinkDev.Update.exe" -Algorithm SHA256).Hash
    $script=(Get-Content installer\Dev.ps1.in -Encoding UTF8 -Raw).Replace('@UPDATER_HASH@',$workerHash)
    $batch=Get-Content installer\Dev.bat.in -Encoding ASCII -Raw
    foreach($mode in 'Check','Install','Uninstall','Start'){
        [IO.File]::WriteAllText("$dir\$mode-Dev.bat",$batch.Replace('@MODE@',$mode),[Text.Encoding]::ASCII)
    }
    Copy-Item docs\Development.md $dir
}else{
    Copy-Item installer\*.bat $dir
    Copy-Item installer\Common.ps1,installer\ReleaseRegistry.ps1,installer\Uninstall-Release.ps1 $dir
    $script=Get-Content installer\Excelink.ps1.in -Encoding UTF8 -Raw
    $script=$script.Replace('@RELEASE_REGISTRY@',(Get-Content installer\ReleaseRegistry.ps1 -Encoding UTF8 -Raw))
    Copy-Item docs\Excelink-Guide.pdf,docs\Excelink-Guide.docx,docs\QuickStart.txt $dir
}
$final=$script.Replace('@COMMON@',$common).Replace('@HASH@',$hash).Replace('@SHORT@',$short).Replace('@VERSION@',$Version).Replace('@ASSEMBLYVERSION@',$assemblyVersion)
[IO.File]::WriteAllText("$dir\$name.ps1",$final,[Text.UTF8Encoding]::new($true))
Copy-Item examples $dir -Recurse
Copy-Item LICENSE,docs\Updates.md $dir
Add-Type -AssemblyName System.IO.Compression.FileSystem
[IO.Compression.ZipFile]::CreateFromDirectory($dir,$zip,[IO.Compression.CompressionLevel]::Optimal,$true)
$digest=(Get-FileHash -LiteralPath $zip -Algorithm SHA256).Hash.ToLowerInvariant()
[IO.File]::WriteAllText("$folder\SHA256SUMS.txt","$digest  $([IO.Path]::GetFileName($zip))" + [Environment]::NewLine,[Text.Encoding]::ASCII)
Write-Host "$name.dll  SHA256  $hash"
Write-Host "Package  $zip"
