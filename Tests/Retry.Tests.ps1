BeforeAll { Import-Module (Join-Path $PSScriptRoot '..\Modules\WinTuner.Retry.psm1') -Force }

Describe 'Bounded transient retries' {
    It 'does not retry a hash mismatch even when its digest contains HTTP-like digits' {
        $calls=@{Count=0}
        $operation={ $calls.Count++; throw 'Hash mismatch: expected A429B500C but got D503E' }.GetNewClosure()
        { Invoke-WinTunerRetry -Operation $operation -Wait { throw 'Must not wait' } } | Should -Throw '*Hash mismatch*'
        $calls.Count | Should -Be 1
    }
    It 'retries a transient failure and reports the wait before returning success' {
        $state = @{ Calls = 0 }
        $waits = [Collections.Generic.List[int]]::new()
        $reports = [Collections.Generic.List[object]]::new()
        $result = Invoke-WinTunerRetry -Operation {
            $state.Calls++
            if ($state.Calls -eq 1) { throw 'HTTP 429 Too Many Requests' }
            'success'
        }.GetNewClosure() -Wait { param($ms) $waits.Add($ms) }.GetNewClosure() -ReportRetry { param($info) $reports.Add($info) }.GetNewClosure()
        $result | Should -Be 'success'
        $state.Calls | Should -Be 2
        ($waits | Measure-Object -Sum).Sum | Should -Be 15000
        $reports[0].Attempt | Should -Be 2
        $reports[0].StatusCode | Should -Be 429
    }

    It 'honors Retry-After and never retries earlier than requested' {
        $response = [Net.Http.HttpResponseMessage]::new([Net.HttpStatusCode]::TooManyRequests)
        $response.Headers.Add('Retry-After','7')
        $exception = [Exception]::new('Throttle')
        $exception | Add-Member -NotePropertyName Response -NotePropertyValue $response
        $failure = [Management.Automation.ErrorRecord]::new($exception,'Throttled',[Management.Automation.ErrorCategory]::LimitsExceeded,$null)
        $state = @{ Calls = 0 }
        $waits = [Collections.Generic.List[int]]::new()
        try {
            $null = Invoke-WinTunerRetry -Operation { $state.Calls++; if ($state.Calls -eq 1) { throw $failure }; 'ok' }.GetNewClosure() -Wait { param($ms) $waits.Add($ms) }.GetNewClosure()
            ($waits | Measure-Object -Sum).Sum | Should -Be 7000
        } finally { $response.Dispose() }
    }

    It 'backs off for 15 and 30 seconds on repeated 429 responses, then stops after three attempts' {
        $state = @{ Calls = 0 }
        $waits = [Collections.Generic.List[int]]::new()
        $reports = [Collections.Generic.List[object]]::new()
        $operation = { $state.Calls++; throw 'HTTP 429 Too Many Requests' }.GetNewClosure()
        $wait = { param($ms) $waits.Add($ms) }.GetNewClosure()
        $report = { param($info) $reports.Add($info) }.GetNewClosure()
        { Invoke-WinTunerRetry -Operation $operation -Wait $wait -ReportRetry $report } | Should -Throw '*429*'
        $state.Calls | Should -Be 3
        ($waits | Measure-Object -Sum).Sum | Should -Be 45000
        $reports.Count | Should -Be 2
        $reports[0].DelaySeconds | Should -Be 15
        $reports[1].DelaySeconds | Should -Be 30
    }

    It 'keeps the shorter fallback delays for other transient server errors' {
        $state = @{ Calls = 0 }
        $waits = [Collections.Generic.List[int]]::new()
        $null = Invoke-WinTunerRetry -Operation {
            $state.Calls++
            if ($state.Calls -lt 3) { throw 'HTTP 503 Service Unavailable' }
        }.GetNewClosure() -Wait { param($ms) $waits.Add($ms) }.GetNewClosure()
        $state.Calls | Should -Be 3
        ($waits | Measure-Object -Sum).Sum | Should -Be 8000
    }

    It 'does not shorten a Retry-After that exceeds the remaining wait budget' {
        $response = [Net.Http.HttpResponseMessage]::new([Net.HttpStatusCode]::TooManyRequests)
        $response.Headers.Add('Retry-After','121')
        $exception = [Exception]::new('Throttle')
        $exception | Add-Member -NotePropertyName Response -NotePropertyValue $response
        $failure = [Management.Automation.ErrorRecord]::new($exception,'Throttled',[Management.Automation.ErrorCategory]::LimitsExceeded,$null)
        $state = @{ Calls = 0 }
        $operation = { $state.Calls++; throw $failure }.GetNewClosure()
        try {
            { Invoke-WinTunerRetry -Operation $operation -Wait { throw 'Must not wait' } } | Should -Throw '*Throttle*'
            $state.Calls | Should -Be 1
        } finally { $response.Dispose() }
    }

    It 'fails without retrying authentication, validation or permanent lookup errors' -TestCases @(
        @{ Message = 'HTTP 401 Unauthorized' }, @{ Message = 'HTTP 403 Forbidden' },
        @{ Message = '404 Not Found' }, @{ Message = 'Hash mismatch' }
    ) {
        param($Message)
        $state = @{ Calls = 0 }
        $failureOperation = { $state.Calls++; throw $Message }.GetNewClosure()
        { Invoke-WinTunerRetry -Operation $failureOperation -Wait { throw 'Must not wait' } } | Should -Throw $Message
        $state.Calls | Should -Be 1
    }

    It 'limits attempts and stops during a retry wait when canceled' {
        $state = @{ Calls = 0 }
        $failureOperation = { $state.Calls++; throw '503 Service Unavailable' }.GetNewClosure()
        { Invoke-WinTunerRetry -Operation $failureOperation -Wait {} } | Should -Throw '*503*'
        $state.Calls | Should -Be 3
        $cancel = @{ Requested = $false }
        $cancelCheck = { $cancel.Requested }.GetNewClosure()
        $cancelWait = { $cancel.Requested = $true }.GetNewClosure()
        { Invoke-WinTunerRetry -Operation { throw '429 Too Many Requests' } -ShouldCancel $cancelCheck -Wait $cancelWait } | Should -Throw '*canceled*'
    }

    It 'stops when the next retry would exceed the wait budget' {
        $attempts = @{ Count = 0 }
        $operation = { $attempts.Count++; throw '429 Too Many Requests' }.GetNewClosure()
        { Invoke-WinTunerRetry -Operation $operation -MaxTotalWaitSeconds 1 -Wait { throw 'Must not wait' } } | Should -Throw '*429*'
        $attempts.Count | Should -Be 1
    }
}
