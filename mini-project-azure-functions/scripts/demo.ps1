param(
    [string]$FunctionAppName,
    [string]$BaseUrl,
    [int]$DelaySeconds = 15
)

$ErrorActionPreference = "Stop"
$projectRoot = Split-Path -Parent $PSScriptRoot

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

Write-Host "Checking health endpoint..."
$health = Invoke-RestMethod -Method Get -Uri "$BaseUrl/health"

$ingestResponses = foreach ($payload in $payloads) {
    Write-Host "Posting reading for $($payload.sensorId)..."
    Invoke-RestMethod `
        -Method Post `
        -Uri "$BaseUrl/readings" `
        -ContentType "application/json" `
        -Body ($payload | ConvertTo-Json -Depth 5)
}

Write-Host "Waiting $DelaySeconds seconds for queue processing..."
Start-Sleep -Seconds $DelaySeconds

$recent = Invoke-RestMethod -Method Get -Uri "$BaseUrl/readings/recent?limit=10"
$summary = Invoke-RestMethod -Method Get -Uri "$BaseUrl/readings/summary?limit=20"

$result = [pscustomobject]@{
    BaseUrl = $BaseUrl
    Health = $health
    IngestResponses = $ingestResponses
    Recent = $recent
    Summary = $summary
    CapturedAt = (Get-Date).ToString("o")
}

$resultPath = Join-Path $projectRoot "demo-output.json"
$result | ConvertTo-Json -Depth 8 | Set-Content -Path $resultPath

Write-Host "Demo output saved to $resultPath"
$result
