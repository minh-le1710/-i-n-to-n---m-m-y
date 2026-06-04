[CmdletBinding()]
param(
    [string]$FunctionAppName,
    [string]$BaseUrl,
    [int]$DelaySeconds = 60
)

$ErrorActionPreference = "Stop"

$projectRoot = $PSScriptRoot
$miniProjectRoot = Join-Path $projectRoot "mini-project-azure-functions"
$demoScript = Join-Path $miniProjectRoot "scripts\demo.ps1"

if (-not (Test-Path $demoScript)) {
    throw "Demo script not found at $demoScript"
}

if ([string]::IsNullOrWhiteSpace($BaseUrl) -and [string]::IsNullOrWhiteSpace($FunctionAppName)) {
    $BaseUrl = "https://func-cc-mini-05115199.azurewebsites.net/api"
}

$demoParams = @{
    DelaySeconds = $DelaySeconds
}

if (-not [string]::IsNullOrWhiteSpace($BaseUrl)) {
    $demoParams.BaseUrl = $BaseUrl
} else {
    $demoParams.FunctionAppName = $FunctionAppName
}

& $demoScript @demoParams
