param(
    [string]$FunctionAppName,
    [string]$BaseUrl,
    [int]$DelaySeconds = 60
)

$ErrorActionPreference = "Stop"
$utf8 = New-Object System.Text.UTF8Encoding $false
[Console]::OutputEncoding = $utf8
$OutputEncoding = $utf8

$projectRoot = Split-Path -Parent $PSScriptRoot

function Vi {
    param(
        [string]$Value
    )

    [System.Text.Encoding]::UTF8.GetString([System.Convert]::FromBase64String($Value))
}

function Write-Section {
    param(
        [string]$Title
    )

    Write-Host ""
    Write-Host "== $Title =="
}

function Write-Table {
    param(
        [object[]]$Rows
    )

    if ($Rows.Count -eq 0) {
        Write-Host (Vi "KGtow7RuZyBjw7MgZOG7ryBsaeG7h3Up")
        return
    }

    Write-Host (($Rows | Format-Table -AutoSize | Out-String).TrimEnd())
}

function New-SummaryRow {
    param(
        [string]$Scope,
        [object[]]$Readings
    )

    if ($Readings.Count -eq 0) {
        return [pscustomobject]@{
            Scope = $Scope
            TotalReadings = 0
            AvgTempC = $null
            AvgHumidityPct = $null
            WarningCount = 0
            LatestReadingAt = $null
            Sensors = ""
        }
    }

    $avgTemp = ($Readings | Measure-Object -Property temperature -Average).Average
    $avgHumidity = ($Readings | Measure-Object -Property humidity -Average).Average
    $warningCount = @($Readings | Where-Object { $_.alertLevel -eq "warning" }).Count
    $latestReading = $Readings | Sort-Object { [datetime]$_.receivedAt } -Descending | Select-Object -First 1
    $sensors = @($Readings | ForEach-Object { $_.sensorId } | Sort-Object -Unique) -join ", "

    [pscustomobject]@{
        Scope = $Scope
        TotalReadings = $Readings.Count
        AvgTempC = [Math]::Round($avgTemp, 2)
        AvgHumidityPct = [Math]::Round($avgHumidity, 2)
        WarningCount = $warningCount
        LatestReadingAt = $latestReading.receivedAt
        Sensors = $sensors
    }
}

if ([string]::IsNullOrWhiteSpace($BaseUrl)) {
    if ([string]::IsNullOrWhiteSpace($FunctionAppName)) {
        throw "Provide either -BaseUrl or -FunctionAppName."
    }

    $BaseUrl = "https://$FunctionAppName.azurewebsites.net/api"
}

$payloads = @(
    @{
        sensorId = "sensor-lab-01"
        temperature = 31.2
        humidity = 65.4
        pressure = 1008.5
        location = "Lab A"
    },
    @{
        sensorId = "sensor-lab-02"
        temperature = 36.1
        humidity = 81.7
        pressure = 1007.8
        location = "Lab B"
    },
    @{
        sensorId = "sensor-lab-01"
        temperature = 29.4
        humidity = 59.3
        pressure = 1009.2
        location = "Lab A"
    }
)

Write-Host (Vi "xJBhbmcga2nhu4NtIHRyYSBlbmRwb2ludCBoZWFsdGguLi4=")
$health = Invoke-RestMethod -Method Get -Uri "$BaseUrl/health"

$ingestResponses = foreach ($payload in $payloads) {
    Write-Host "$(Vi "xJBhbmcgZ+G7rWkgZOG7ryBsaeG7h3UgY2hv") $($payload.sensorId)..."
    Invoke-RestMethod `
        -Method Post `
        -Uri "$BaseUrl/readings" `
        -ContentType "application/json" `
        -Body ($payload | ConvertTo-Json -Depth 5)
}

Write-Host "$(Vi "xJBhbmcgY2jhu50gdOG7kWkgxJFh") $DelaySeconds $(Vi "Z2nDonkgxJHhu4MgcXVldWUgeOG7rSBsw70uLi4=")"
$submittedReadings = @($ingestResponses | ForEach-Object { $_.reading })
$submittedReadingIds = @($submittedReadings | ForEach-Object { $_.id })
$recent = $null
$processedCount = 0
$deadline = (Get-Date).AddSeconds($DelaySeconds)

do {
    Start-Sleep -Seconds 2
    $recent = Invoke-RestMethod -Method Get -Uri "$BaseUrl/readings/recent?limit=10"
    $recentIds = @($recent.readings | ForEach-Object { $_.id })
    $processedCount = @($submittedReadingIds | Where-Object { $recentIds -contains $_ }).Count
} while ($processedCount -lt $submittedReadingIds.Count -and (Get-Date) -lt $deadline)

if ($processedCount -lt $submittedReadingIds.Count) {
    Write-Warning "$(Vi "Q2jhu4kgdGjhuqV5") $processedCount/$($submittedReadingIds.Count) $(Vi "YuG6o24gZ2hpIHbhu6thIGfhu61pIHRyb25nIGRhbmggc8OhY2ggZ+G6p24gbmjhuqV0Lg==")"
}

$summary = Invoke-RestMethod -Method Get -Uri "$BaseUrl/readings/summary?limit=20"

$result = [pscustomobject]@{
    BaseUrl = $BaseUrl
    Health = $health
    IngestResponses = $ingestResponses
    ProcessedSubmittedReadings = $processedCount
    Recent = $recent
    Summary = $summary
    CapturedAt = (Get-Date).ToString("o")
}

$resultPath = Join-Path $projectRoot "demo-output.json"
$result | ConvertTo-Json -Depth 8 | Set-Content -Path $resultPath

$healthRows = @(
    [pscustomobject]@{
        Status = $health.status
        Service = $health.service
        Queue = $health.queueName
        Table = $health.tableName
        CheckedAt = $health.checkedAt
    }
)

$ingestRows = @(
    $submittedReadings | ForEach-Object {
        [pscustomobject]@{
            Sensor = $_.sensorId
            TempC = $_.temperature
            HumidityPct = $_.humidity
            Alert = $_.alertLevel
            Location = $_.location
            ReceivedAt = $_.receivedAt
        }
    }
)

$recentRows = @(
    $recent.readings | ForEach-Object {
        [pscustomobject]@{
            Sensor = $_.sensorId
            TempC = $_.temperature
            HumidityPct = $_.humidity
            Alert = $_.alertLevel
            Location = $_.location
            ReceivedAt = $_.receivedAt
        }
    }
)

$submittedSummaryRows = @(New-SummaryRow -Scope (Vi "TMO0IHbhu6thIGfhu61p") -Readings $submittedReadings)

$summaryData = $summary.summary
$summaryRows = @(
    [pscustomobject]@{
        Scope = "Table Storage"
        TotalReadings = $summaryData.totalReadings
        AvgTempC = $summaryData.averageTemperature
        AvgHumidityPct = $summaryData.averageHumidity
        WarningCount = $summaryData.warningCount
        LatestReadingAt = $summaryData.latestReadingAt
        Sensors = (@($summaryData.sensors) -join ", ")
    }
)

Write-Section "API"
Write-Table @(
    [pscustomobject]@{
        BaseUrl = $BaseUrl
        (Vi "xJDDoyB44butIGzDvQ==") = "$processedCount/$($submittedReadingIds.Count)"
        CapturedAt = $result.CapturedAt
        OutputFile = $resultPath
    }
)

Write-Section "Health"
Write-Table $healthRows

Write-Section (Vi "ROG7ryBsaeG7h3UgduG7q2EgZ+G7rWk=")
Write-Table $ingestRows

Write-Section (Vi "VOG7lW5nIGjhu6NwIGzDtCB24burYSBn4butaQ==")
Write-Table $submittedSummaryRows

Write-Section (Vi "MTAgYuG6o24gZ2hpIGfhuqduIG5o4bqldA==")
Write-Table $recentRows

Write-Section (Vi "VOG7lW5nIGjhu6NwIHRyw6puIFRhYmxlIFN0b3JhZ2U=")
Write-Table $summaryRows
