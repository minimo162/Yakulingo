#requires -Version 5.1
param([ValidateSet('Capture','Pipeline','Jobs','Browser','Distribution')][string[]]$Only)
. "$PSScriptRoot\tests\TestHarness.ps1"
. "$dev\tests\Guards.Tests.ps1"
. "$dev\tests\OcrFixtures.ps1"
foreach($suite in 'Capture','Pipeline','Jobs','Browser','Distribution'){
    if(!$Only -or $suite -in $Only){. "$dev\tests\Ocr$suite.Tests.ps1"}
}
Complete-TestRun
