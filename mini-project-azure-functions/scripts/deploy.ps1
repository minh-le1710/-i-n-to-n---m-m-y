param(
    [Parameter(Mandatory = $true)]
    [string]$ResourceGroupName,
    [Parameter(Mandatory = $true)]
    [string]$FunctionAppName,
    [switch]$SkipInstall
)

$ErrorActionPreference = "Stop"
$projectRoot = Split-Path -Parent $PSScriptRoot
$timestamp = Get-Date -Format "yyyyMMddHHmmss"
$stagingDir = Join-Path $env:TEMP "funcdeploy-$FunctionAppName-$timestamp"
$zipPath = Join-Path $env:TEMP "$FunctionAppName-$timestamp.zip"

function Assert-LastExitCode {
    param(
        [string]$Operation
    )

    if ($LASTEXITCODE -ne 0) {
        throw "$Operation failed with exit code $LASTEXITCODE."
    }
}

try {
    Push-Location $projectRoot

    if (-not $SkipInstall) {
        Write-Host "Installing dependencies..."
        npm.cmd install
        Assert-LastExitCode "Installing npm dependencies"
    }

    if (Test-Path $stagingDir) {
        Remove-Item -LiteralPath $stagingDir -Recurse -Force
    }

    New-Item -ItemType Directory -Path $stagingDir | Out-Null

    Copy-Item -LiteralPath ".funcignore" -Destination $stagingDir
    Copy-Item -LiteralPath "host.json" -Destination $stagingDir
    Copy-Item -LiteralPath "package.json" -Destination $stagingDir

    if (Test-Path "package-lock.json") {
        Copy-Item -LiteralPath "package-lock.json" -Destination $stagingDir
    }

    Copy-Item -LiteralPath "src" -Destination $stagingDir -Recurse

    if (Test-Path "node_modules") {
        Copy-Item -LiteralPath "node_modules" -Destination $stagingDir -Recurse
    }

    if (Test-Path $zipPath) {
        Remove-Item -LiteralPath $zipPath -Force
    }

    Compress-Archive -Path (Join-Path $stagingDir "*") -DestinationPath $zipPath

    Write-Host "Deploying package to Azure Functions..."
    az functionapp deployment source config-zip `
        --resource-group $ResourceGroupName `
        --name $FunctionAppName `
        --src $zipPath `
        --build-remote false `
        --output none
    Assert-LastExitCode "Deploying function app package"

    $hostname = az functionapp show `
        --resource-group $ResourceGroupName `
        --name $FunctionAppName `
        --query "defaultHostName" `
        --output tsv
    Assert-LastExitCode "Reading deployed function app hostname"

    [pscustomobject]@{
        FunctionAppName = $FunctionAppName
        BaseUrl = "https://$hostname/api"
        ZipPath = $zipPath
    }
}
finally {
    Pop-Location

    if (Test-Path $stagingDir) {
        Remove-Item -LiteralPath $stagingDir -Recurse -Force
    }
}
