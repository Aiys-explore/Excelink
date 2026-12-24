param(
    [string]$MSBuild,
    [string]$OfficePath = "$env:ProgramFiles\Microsoft Office\root\vfs\ProgramFilesX86\Microsoft Office\Office16\DCF\office.dll",
    [string]$ExtensibilityPath = "${env:ProgramFiles(x86)}\Common Files\Microsoft Shared\MSEnv\PublicAssemblies\extensibility.dll",
    [string]$FrameworkPathOverride
)
$ErrorActionPreference='Stop'
Set-Location -LiteralPath $PSScriptRoot
if (!$MSBuild) {
    $vswhere="${env:ProgramFiles(x86)}\Microsoft Visual Studio\Installer\vswhere.exe"
    $MSBuild= & $vswhere -latest -products '*' -requires Microsoft.Component.MSBuild -find 'MSBuild\**\Bin\MSBuild.exe' | Select-Object -First 1
}
foreach($f in @($MSBuild,$OfficePath,$ExtensibilityPath)){
    if(!$f -or !(Test-Path -LiteralPath $f -PathType Leaf)){throw "Build dependency missing: $f"}
}
$options=@('/nologo','/t:Rebuild','/v:minimal',"/p:OfficePath=$OfficePath","/p:ExtensibilityPath=$ExtensibilityPath")
if ($FrameworkPathOverride){$options+="/p:FrameworkPathOverride=$FrameworkPathOverride"}
& $MSBuild src\Excelink.csproj @options
if ($LASTEXITCODE -ne 0){throw 'Build failed'}
$dll='src\bin\Excelink.dll'
$hash=(Get-FileHash $dll -Algorithm SHA256).Hash
$dir="dist\Excelink"
if (Test-Path $dir){throw 'Move previous dist/Excelink to a safe location first.'}
New-Item -Type Directory "$dir\bin" -Force | Out-Null
Copy-Item $dll "$dir\bin"
Copy-Item installer\*.bat $dir
$script=Get-Content installer\Excelink.ps1.in -Encoding UTF8 -Raw
$final=$script.Replace('@HASH@',$hash).Replace('@SHORT@',$hash.Substring(0,12))
[IO.File]::WriteAllText((Join-Path $PSScriptRoot "$dir\Excelink.ps1"),$final,[Text.UTF8Encoding]::new($true))
Copy-Item examples $dir -Recurse
Copy-Item LICENSE $dir
if(Test-Path 'docs\Excelink-Guide.pdf'){Copy-Item docs\Excelink-Guide.pdf,docs\Excelink-Guide.docx $dir}
Add-Type -AssemblyName System.IO.Compression.FileSystem
[IO.Compression.ZipFile]::CreateFromDirectory((Resolve-Path $dir).Path,(Join-Path $PSScriptRoot 'dist\Excelink-v1.0.0-Windows.zip'),[IO.Compression.CompressionLevel]::Optimal,$true)
Write-Host "Excelink.dll  SHA256  $hash"
