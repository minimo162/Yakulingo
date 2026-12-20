#requires -Version 5.1
param([ValidateSet('Unit','Assets','Jobs','Bridge','Browser')][string[]]$Only)
. "$PSScriptRoot\tests\TestHarness.ps1"
. "$dev\tests\Guards.Tests.ps1"
. "$dev\tests\PdfFixtures.ps1"
foreach($suite in 'Unit','Assets','Jobs','Bridge','Browser'){
    if(!$Only -or $suite -in $Only){. "$dev\tests\Pdf$suite.Tests.ps1"}
}
Complete-TestRun
