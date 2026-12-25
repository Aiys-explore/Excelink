function Test-DotNet48 {
    $key=Get-ItemProperty -LiteralPath 'HKLM:\SOFTWARE\Microsoft\NET Framework Setup\NDP\v4\Full' -ErrorAction SilentlyContinue
    if(!$key -or [int]$key.Release -lt 528040){throw '需要 .NET Framework 4.8。请先安装后再运行。'}
}
function Get-WordView {
    foreach($v in 'Registry64','Registry32'){
        if($v -eq 'Registry64' -and ![Environment]::Is64BitOperatingSystem){continue}
        $cr=[Microsoft.Win32.RegistryKey]::OpenBaseKey('ClassesRoot',$v)
        try {
            $k=$cr.OpenSubKey('CLSID\{000209FF-0000-0000-C000-000000000046}\LocalServer32')
            if(!$k){continue}
            try {$cmd=[string]$k.GetValue('')} finally {$k.Dispose()}
        } finally {$cr.Dispose()}
        if($cmd -notmatch '^\s*"?(.+?\\WINWORD\.EXE)(?:"|\s|$)'){continue}
        $file=$Matches[1]
        if(![IO.File]::Exists($file)){continue}
        $fs=[IO.File]::Open($file,'Open','Read','ReadWrite')
        try {
            if($fs.Length -lt 64){throw "Word 可执行文件过短，无法识别架构。 $file"}
            $br=[IO.BinaryReader]::new($fs)
            try {
                if($br.ReadUInt16() -ne 0x5A4D){throw "Word 可执行文件不是有效的 PE 文件。 $file"}
                $fs.Position=60
                $pe=$br.ReadInt32()
                if($pe -lt 64 -or ($pe+6) -gt $fs.Length){throw "Word 可执行文件 PE 头无效。 $file"}
                $fs.Position=$pe
                if($br.ReadUInt32() -ne 0x00004550){throw "Word 可执行文件 PE 签名无效。 $file"}
                $machine=$br.ReadUInt16()
            } finally {$br.Dispose()}
        } finally {$fs.Dispose()}
        Write-Host "Word  $file"
        if($machine -eq 0x8664){return 'Registry64'}
        if($machine -eq 0x14c){return 'Registry32'}
        throw '仅支持 x86 或 x64 架构的桌面 Word。'
    }
    throw '请先安装 Windows 桌面 Word 并启动一次。'
}
function Get-WordFileDigest($file){
    $alg=[Security.Cryptography.SHA256]::Create()
    try{
        $stream=[IO.File]::OpenRead($file)
        try{return [BitConverter]::ToString($alg.ComputeHash($stream)).Replace('-','')}
        finally{$stream.Dispose()}
    } finally {$alg.Dispose()}
}
function Set-WordValue($row,$value){
    $k=$hk.CreateSubKey($row.Path)
    try {
        if($null -eq $value){$k.DeleteValue($row.Name,$false)}
        elseif($value -is [string]){$k.SetValue($row.Name,$value,'String')}
        else {$k.SetValue($row.Name,[int]$value,'DWord')}
        $actual=$k.GetValue($row.Name,$null)
        if(![object]::Equals($actual,$value)){throw "注册校验失败。$($row.Path)"}
    } finally {$k.Dispose()}
}
function Remove-EmptyRegistrationKeys($plan,$ids) {
    $paths=@($plan.Keys)+@($ids | ForEach-Object {"Software\Classes\$_"})
    foreach($path in ($paths | Sort-Object Length -Descending)){
        $key=$hk.OpenSubKey($path)
        if(!$key){continue}
        try{$empty=($key.ValueCount -eq 0 -and $key.SubKeyCount -eq 0)}finally{$key.Dispose()}
        if($empty){$hk.DeleteSubKey($path,$false)}
    }
}
