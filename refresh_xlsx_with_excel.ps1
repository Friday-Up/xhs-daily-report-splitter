param(
    [Parameter(Mandatory = $true)]
    [string]$PathListFile,

    [int]$TimeoutSeconds = 180
)

$ErrorActionPreference = "Stop"
$excel = $null

function Test-ComCallRejected {
    param([object]$ErrorRecord)

    $exception = $ErrorRecord.Exception
    while ($null -ne $exception) {
        if (
            $exception.HResult -eq -2147418111 -or
            $exception.HResult -eq -2147417846
        ) {
            return $true
        }
        $exception = $exception.InnerException
    }
    return $false
}

function Invoke-ComWithRetry {
    param(
        [scriptblock]$Action,
        [string]$Operation,
        [int]$RetryCount = 120,
        [int]$RetryDelayMilliseconds = 500
    )

    for ($attempt = 1; $attempt -le $RetryCount; $attempt += 1) {
        try {
            return & $Action
        }
        catch {
            if (
                -not (Test-ComCallRejected -ErrorRecord $_) -or
                $attempt -eq $RetryCount
            ) {
                throw
            }
            if ($attempt -eq 1) {
                Write-Host "$Operation is waiting for Excel..."
            }
            Start-Sleep -Milliseconds $RetryDelayMilliseconds
        }
    }
}

function Release-ComObject {
    param([object]$Object)
    if ($null -ne $Object) {
        [void][System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($Object)
    }
}

function Wait-ForExcel {
    param(
        [object]$Excel,
        [datetime]$Deadline
    )

    while (
        (Invoke-ComWithRetry -Operation "Calculation status" -Action {
            $Excel.CalculationState
        }) -ne 0
    ) {
        if ([datetime]::UtcNow -ge $Deadline) {
            throw "Timed out while waiting for Excel calculation."
        }
        Start-Sleep -Milliseconds 250
    }
}

$failure = $null
try {
    if (-not (Test-Path -LiteralPath $PathListFile -PathType Leaf)) {
        throw "Workbook path list does not exist: $PathListFile"
    }

    $paths = @(
        Get-Content -LiteralPath $PathListFile -Encoding UTF8 |
            ForEach-Object { $_.Trim() } |
            Where-Object { $_ }
    )
    if ($paths.Count -eq 0) {
        throw "Workbook path list is empty."
    }

    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.AskToUpdateLinks = $false
    $excel.EnableEvents = $false
    $excel.AutomationSecurity = 3

    $index = 0
    foreach ($path in $paths) {
        $index += 1
        $fullPath = [System.IO.Path]::GetFullPath($path)
        if (-not (Test-Path -LiteralPath $fullPath -PathType Leaf)) {
            throw "Workbook does not exist: $fullPath"
        }

        $workbook = $null
        $workbookFailure = $null
        try {
            Write-Host "[Excel $index/$($paths.Count)] Refreshing workbook..."
            $workbook = Invoke-ComWithRetry -Operation "Open workbook" -Action {
                $excel.Workbooks.Open($fullPath, 0, $false)
            }
            Invoke-ComWithRetry -Operation "Refresh workbook" -Action {
                $workbook.RefreshAll()
            }

            try {
                Invoke-ComWithRetry -Operation "Async query wait" -Action {
                    $excel.CalculateUntilAsyncQueriesDone()
                }
            }
            catch {
                Write-Host "Async query wait is unavailable; continuing with full calculation."
            }

            $deadline = [datetime]::UtcNow.AddSeconds($TimeoutSeconds)
            Wait-ForExcel -Excel $excel -Deadline $deadline
            Invoke-ComWithRetry -Operation "Workbook calculation" -Action {
                $excel.CalculateFull()
            }
            Wait-ForExcel -Excel $excel -Deadline $deadline

            Invoke-ComWithRetry -Operation "Save workbook" -Action {
                $workbook.Save()
            }
            Write-Host "[Excel $index/$($paths.Count)] Saved."
        }
        catch {
            $workbookFailure = $_
        }
        finally {
            if ($null -ne $workbook) {
                try {
                    Invoke-ComWithRetry -Operation "Close workbook" -Action {
                        $workbook.Close($false)
                    }
                }
                catch {
                    if ($null -eq $workbookFailure) {
                        $workbookFailure = $_
                    }
                    else {
                        Write-Warning "Excel also rejected workbook cleanup."
                    }
                }
                try {
                    Release-ComObject -Object $workbook
                }
                catch {
                    Write-Warning "Workbook COM release failed."
                }
            }
        }
        if ($null -ne $workbookFailure) {
            throw $workbookFailure
        }
    }
}
catch {
    $failure = $_
}
finally {
    if ($null -ne $excel) {
        try {
            Invoke-ComWithRetry -Operation "Quit Excel" -Action {
                $excel.Quit()
            }
        }
        catch {
            if ($null -eq $failure) {
                $failure = $_
            }
            else {
                Write-Warning "Excel also rejected application cleanup."
            }
        }
        try {
            Release-ComObject -Object $excel
        }
        catch {
            Write-Warning "Excel COM release failed."
        }
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}

if ($null -ne $failure) {
    throw $failure
}
