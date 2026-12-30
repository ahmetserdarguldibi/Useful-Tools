param([switch]$Remove)
$ErrorActionPreference='Stop'
if (![Environment]::Is64BitProcess){throw 'Use 64-bit PowerShell.'}
$id='{17E760CA-24F6-405C-8744-14DA070865DF}'
$prog='UsefulTools.EquationReview'
$cls="Software\Classes\CLSID\$id"
$aliasKey="Software\Classes\$prog"
$addin="Software\Microsoft\Office\Word\Addins\$prog"
if($Remove){
    foreach($key in @($addin,$aliasKey,$cls)){[Microsoft.Win32.Registry]::CurrentUser.DeleteSubKeyTree($key,$false)}
    return
}
$stage=if(Test-Path 'E:\Temp_X'){'E:\Temp_X\Useful-Tools_x\equation_x'}else{Join-Path $env:TEMP 'UsefulTools_x\equation_x'}
& "$PSScriptRoot\build.ps1" -stage $stage
$dest=Join-Path $env:LOCALAPPDATA "UsefulTools\EquationReview\$(Get-Date -Format yyyyMMddHHmmssfff)"
New-Item -ItemType Directory -Force -Path $dest | Out-Null
Copy-Item "$stage\EquationReview.dll","$stage\useful_equation_scan.dll" -Destination $dest
$dll=Join-Path $dest 'EquationReview.dll'
function Set-EquationReviewKey($path,$values){
    $key=[Microsoft.Win32.Registry]::CurrentUser.CreateSubKey($path)
    try{foreach($item in $values.GetEnumerator()){$key.SetValue($item.Key,$item.Value)}}finally{$key.Dispose()}
}
Set-EquationReviewKey "$aliasKey\CLSID" @{''=$id}
Set-EquationReviewKey "$cls\ProgID" @{''=$prog}
Set-EquationReviewKey "$cls\InprocServer32" @{
    ''='mscoree.dll'; ThreadingModel='Both'; Class='EquationReview.Addin'
    Assembly=[Reflection.AssemblyName]::GetAssemblyName($dll).FullName
    RuntimeVersion='v4.0.30319'; CodeBase=([uri]$dll).AbsoluteUri.Replace('%20',' ')
}
Set-EquationReviewKey $addin @{FriendlyName='Denklem Önizleme';Description='Sayfadaki denklemleri inceleyip seçerek dönüştürün.';LoadBehavior=3}
Write-Output $dest
