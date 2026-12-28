#requires -Version 5.1
param([string[]]$Only)
. "$PSScriptRoot\tests\TestHarness.ps1"
foreach ($suite in 'Guards','Server','Translation','Bridge','BridgeLifecycle','Files','Workbook','XlsxLayout','Modes','Update','Distribution','Interface','Browser','Upgrade','Ownership','Integrity','AppWindow') {
    if(!$Only -or $suite -in $Only -or $suite -eq 'Guards' -or ($suite -eq 'Server' -and ('Browser' -in $Only -or 'Upgrade' -in $Only -or 'Ownership' -in $Only -or 'Distribution' -in $Only)) -or ($suite -eq 'Translation' -and 'Workbook' -in $Only)){. "$dev\tests\$suite.Tests.ps1"}
}
Complete-TestRun
