param([string]$stage,[switch]$Test,[switch]$Smoke)
$ErrorActionPreference='Stop'
if(!$stage){$stage=if(Test-Path 'E:\Temp_X'){ 'E:\Temp_X\Useful-Tools_x\equation_x' }else{Join-Path $env:TEMP 'UsefulTools_x\equation_x'}}
New-Item -ItemType Directory -Force -Path $stage | Out-Null
$office=(Get-ChildItem "$env:windir\assembly\GAC_MSIL\office\*\OFFICE.DLL" | Select-Object -Last 1).FullName
$word=(Get-ChildItem "$env:windir\assembly\GAC_MSIL\Microsoft.Office.Interop.Word\*\Microsoft.Office.Interop.Word.dll" | Select-Object -Last 1).FullName
$ext=(Get-ChildItem "$env:windir\assembly\GAC\Extensibility\*\extensibility.dll" | Select-Object -Last 1).FullName
$sysroot=(& rustc --print sysroot).Trim()
& rustc --edition 2021 --crate-type cdylib -O -C target-feature=+crt-static -C strip=symbols --remap-path-prefix "$sysroot=/rust" --remap-path-prefix "$PSScriptRoot=/WordTemplate" "$PSScriptRoot\scanner.rs" -o "$stage\useful_equation_scan.dll"
if($LASTEXITCODE){throw 'Rust build failed'}
$files=@("$PSScriptRoot\Addin.cs","$PSScriptRoot\ReviewForm.cs","$PSScriptRoot\Navigation.cs")
if($Smoke){
    # Exercise COM activation without replacing the user's installed add-in.
    $testSource=Join-Path $stage 'SmokeAddin.cs'
    (Get-Content $files[0] -Raw).Replace('17E760CA-24F6-405C-8744-14DA070865DF','F09D3BD3-485D-4025-89A8-31A34BE394B2').Replace('UsefulTools.EquationReview"','UsefulTools.EquationReviewSmoke"') | Set-Content $testSource -Encoding UTF8
    $files[0]=$testSource
}
if($Test){$files+="$PSScriptRoot\Checks.cs"}
& "$env:windir\Microsoft.NET\Framework64\v4.0.30319\csc.exe" /nologo /codepage:65001 /target:library /optimize+ /platform:x64 "/link:$office" "/link:$ext" "/link:$word" /r:System.Windows.Forms.dll /r:System.Drawing.dll "/lib:$env:windir\Microsoft.NET\Framework64\v4.0.30319\WPF" /r:UIAutomationClient.dll /r:UIAutomationTypes.dll /r:WindowsBase.dll "/out:$stage\EquationReview.dll" $files
if($LASTEXITCODE){throw 'C# build failed'}
