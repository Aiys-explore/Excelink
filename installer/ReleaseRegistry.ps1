function Add-WordClass($clsid,$suffix,$type){
    $id=$progid+$suffix
    $key='Software\Classes\CLSID\'+$clsid
    $plan[$key]=[ordered]@{''=$type; ProgID=$id}
    $plan[$key+'\ProgID']=[ordered]@{''=$id}
    $plan[$key+'\InprocServer32']=[ordered]@{
        ''='mscoree.dll'; ThreadingModel='Both'
        Assembly=('Excelink, Version='+$assemblyVersion+', Culture=neutral, PublicKeyToken=null')
        Class=$type; RuntimeVersion='v4.0.30319'; CodeBase=$dll
    }
    $plan['Software\Classes\'+$id+'\CLSID']=[ordered]@{''=$clsid}
}
function Test-ExcelinkAssembly($value){
    return $value -is [string] -and $value -match '^Excelink, Version=\d+\.\d+\.\d+\.\d+, Culture=neutral, PublicKeyToken=null$'
}
function Test-ExcelinkCodeBase($value){
    return $value -is [string] -and $value -match '^[A-Za-z]:\\.*\\Excelink\\.+\\Excelink\.dll$'
}
function Get-WordState {
    foreach($path in $plan.Keys){
        $k=$hk.OpenSubKey($path)
        try {
            foreach($name in $plan[$path].Keys){
                $value=$null
                if($null -ne $k){
                    $value=$k.GetValue($name,$null,[Microsoft.Win32.RegistryValueOptions]::DoNotExpandEnvironmentNames)
                    if($null -ne $value -and $k.GetValueKind($name).ToString() -notin 'String','DWord'){
                        throw "存在非预期的注册类型，请交由 IT 处理。 $path"
                    }
                }
                $wanted=$plan[$path][$name]
                if($null -ne $value -and $value -ne $wanted){
                    $allowed=$name -in 'Description','LoadBehavior','CommandLineSafe'
                    if($name -eq 'Assembly' -and (Test-ExcelinkAssembly $value)){$allowed=$true}
                    if($name -eq 'CodeBase' -and ((Test-ExcelinkCodeBase $value) -or $value -eq $wanted)){$allowed=$true}
                    if(-not $allowed){throw "已有其他组件占用注册项。$path  $name"}
                }
                [pscustomobject]@{Path=$path;Name=$name;Value=$value}
            }
        } finally {if($null -ne $k){$k.Dispose()}}
    }
}
function Test-WordClosed {
    $sid=[Diagnostics.Process]::GetCurrentProcess().SessionId
    $open=@(Get-Process -Name WINWORD -ErrorAction SilentlyContinue | Where-Object { $_.SessionId -eq $sid })
    if($open.Count -gt 0){throw '请保存并关闭所有 Word 进程后再运行，包括后台或隐藏窗口。脚本不会关闭窗口。'}
}
function Initialize-ReleasePlan {
    Add-WordClass '{A74F61DC-F399-4E89-8A51-6A8C0BBCB78F}' 'Connect' 'Excelink.Word.Connect'
    Add-WordClass '{05D3806F-79B7-4DBE-BD13-B63855F0C063}' 'TaskPane' 'Excelink.Word.TaskPaneControl'
    $plan[$addin]=[ordered]@{FriendlyName='Excelink';Description='从已保存的 Excel 底稿更新 Word 字段';LoadBehavior=3;CommandLineSafe=0}
}
