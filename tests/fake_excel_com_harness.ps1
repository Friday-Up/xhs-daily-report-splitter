param(
    [Parameter(Mandatory = $true)]
    [string]$ScriptPath,

    [Parameter(Mandatory = $true)]
    [string]$PathListFile
)

$ErrorActionPreference = "Stop"
$global:FakeOpened = 0
$global:FakeRefreshed = 0
$global:FakeAsyncWaited = 0
$global:FakeCalculated = 0
$global:FakeSaved = 0
$global:FakeClosed = 0
$global:FakeQuit = 0

$global:FakeWorkbook = [pscustomobject]@{}
$global:FakeWorkbook | Add-Member -MemberType ScriptMethod -Name RefreshAll -Value {
    $global:FakeRefreshed += 1
}
$global:FakeWorkbook | Add-Member -MemberType ScriptMethod -Name Save -Value {
    $global:FakeSaved += 1
}
$global:FakeWorkbook | Add-Member -MemberType ScriptMethod -Name Close -Value {
    param([bool]$SaveChanges)
    $global:FakeClosed += 1
}

$workbooks = [pscustomobject]@{}
$workbooks | Add-Member -MemberType ScriptMethod -Name Open -Value {
    param(
        [string]$Path,
        [int]$UpdateLinks,
        [bool]$ReadOnly
    )
    $global:FakeOpened += 1
    return $global:FakeWorkbook
}

$global:FakeExcel = [pscustomobject]@{
    Visible = $true
    DisplayAlerts = $true
    AskToUpdateLinks = $true
    EnableEvents = $true
    AutomationSecurity = 0
    CalculationState = 0
    Workbooks = $workbooks
}
$global:FakeExcel | Add-Member -MemberType ScriptMethod -Name CalculateUntilAsyncQueriesDone -Value {
    $global:FakeAsyncWaited += 1
}
$global:FakeExcel | Add-Member -MemberType ScriptMethod -Name CalculateFull -Value {
    $global:FakeCalculated += 1
}
$global:FakeExcel | Add-Member -MemberType ScriptMethod -Name Quit -Value {
    $global:FakeQuit += 1
}

function global:New-Object {
    param([string]$ComObject)
    if ($ComObject -ne "Excel.Application") {
        throw "Unexpected New-Object call: $ComObject"
    }
    return $global:FakeExcel
}

try {
    & $ScriptPath -PathListFile $PathListFile
}
finally {
    Remove-Item Function:\global:New-Object -ErrorAction SilentlyContinue
}

$expected = @(
    Get-Content -LiteralPath $PathListFile -Encoding UTF8 |
        ForEach-Object { $_.Trim() } |
        Where-Object { $_ }
).Count

$actual = @{
    opened = $global:FakeOpened
    refreshed = $global:FakeRefreshed
    asyncWaited = $global:FakeAsyncWaited
    calculated = $global:FakeCalculated
    saved = $global:FakeSaved
    closed = $global:FakeClosed
}
foreach ($entry in $actual.GetEnumerator()) {
    if ($entry.Value -ne $expected) {
        throw "$($entry.Key) count was $($entry.Value), expected $expected"
    }
}
if ($global:FakeQuit -ne 1) {
    throw "quit count was $global:FakeQuit, expected 1"
}

Write-Host "PASS: fake Excel COM flow completed for $expected workbooks."
