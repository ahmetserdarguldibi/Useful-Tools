param([Parameter(Mandatory=$true)][string]$Package)
$ErrorActionPreference='Stop'
$msi=(Resolve-Path $Package).Path
if([IO.Path]::GetFileName($msi) -ne 'Denklem-Onizleme-x64-Test.msi'){throw 'Use the isolated -Smoke build'}
$stage=Split-Path $msi
$cls='HKCU:\Software\Classes\CLSID\{F09D3BD3-485D-4025-89A8-31A34BE394B2}\InprocServer32'
$key='HKCU:\Software\Microsoft\Office\Word\Addins\UsefulTools.EquationReviewSmoke'
$dir="$env:LOCALAPPDATA\UsefulTools\EquationReviewSmoke\WordAddin"
if((Test-Path $key) -or (Test-Path $dir) -or (Test-Path $cls)){throw 'Test registration already exists'}
function Invoke-ReviewMsi([string]$action) {
    $log=Join-Path $stage "smoke-$action.log"
    $p=Start-Process msiexec.exe -ArgumentList "/$action ""$msi"" /qn /norestart /L*v ""$log""" -Wait -PassThru -WindowStyle Hidden
    if($p.ExitCode){throw "MSI $action failed ($($p.ExitCode)). See $log"}
}
Invoke-ReviewMsi i
try{
    if((Get-ItemProperty $key).LoadBehavior -ne 3){throw 'Word registration failed'}
    if(([uri](Get-ItemProperty $cls).CodeBase).LocalPath -ne "$dir\EquationReview.dll"){throw 'COM registration failed'}
    foreach($file in 'EquationReview.dll','useful_equation_scan.dll'){
        if((Get-FileHash "$dir\$file").Hash -ne (Get-FileHash "$stage\$file").Hash){throw "Incorrect payload $file"}
    }
    # Run activation in a short-lived process so the DLL is released before uninstall.
    & powershell.exe -NoProfile -NonInteractive -Command '$a=New-Object -ComObject UsefulTools.EquationReviewSmoke -ErrorAction Stop; if(!$a.ReviewImage($null)){exit 1}'
    if($LASTEXITCODE){throw 'COM activation failed'}
    Write-Output 'Install and registration passed'
}finally{Invoke-ReviewMsi x}
if((Test-Path $key) -or (Test-Path $dir) -or (Get-ItemProperty $cls -Name CodeBase -ErrorAction SilentlyContinue)){throw 'Uninstall incomplete'}
Write-Output 'Uninstall passed'
