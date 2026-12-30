param([string]$WixBin = "$env:WIX\bin", [switch]$Smoke)
$ErrorActionPreference = 'Stop'
$base = if (Test-Path 'E:\Temp_X') {'E:\Temp_X\Useful-Tools_x'} else {Join-Path $env:TEMP 'UsefulTools_x'}
$stage = Join-Path $base 'msi_x'
$name = 'Denklem-Onizleme-x64'
$options = @()
if ($Smoke) {
    $name += '-Test'
    $options += '-dSmoke=1'
}
& "$PSScriptRoot\build.ps1" -stage $stage -Smoke:$Smoke
& "$WixBin\candle.exe" -nologo -arch x64 "-dStage=$stage" @options -out "$stage\$name.wixobj" "$PSScriptRoot\WordAddin.wxs"
if ($LASTEXITCODE) {throw 'WiX compile failed'}
& "$WixBin\light.exe" -nologo -out "$stage\$name.msi" "$stage\$name.wixobj"
if ($LASTEXITCODE) {throw 'WiX link failed'}
Write-Output "$stage\$name.msi"
