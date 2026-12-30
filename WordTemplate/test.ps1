$ErrorActionPreference='Stop'
$stage=if(Test-Path 'E:\Temp_X'){'E:\Temp_X\Useful-Tools_x\equation_test_x'}else{Join-Path $env:TEMP 'UsefulTools_x\equation_test_x'}
New-Item -ItemType Directory -Path $stage -Force | Out-Null
& rustc --edition 2021 --test "$PSScriptRoot\scanner.rs" -o "$stage\scanner_test.exe"
if($LASTEXITCODE){throw 'Scanner tests could not be built'}
& "$stage\scanner_test.exe"
if($LASTEXITCODE){throw 'Scanner tests failed'}
& "$PSScriptRoot\build.ps1" -stage $stage -Test
Add-Type -Path "$stage\EquationReview.dll"
$w=New-Object -ComObject Word.Application
if($w.Visible -or $w.Documents.Count){throw 'Expected isolated Word'}
try{
 $w.DisplayAlerts=0
 [EquationReview.Checks]::Run($w)
}finally{$w.Quit([ref]0)}
