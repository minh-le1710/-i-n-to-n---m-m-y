param(
    [string]$ResourceGroupName = "rg-cc-mini-project",
    [string]$Location = "southeastasia",
    [string]$Suffix = "",
    [string]$QueueName = "sensor-ingest",
    [string]$TableName = "SensorReadings"
)

$ErrorActionPreference = "Stop"

function Assert-LastExitCode {
    param(
        [string]$Operation
    )

    if ($LASTEXITCODE -ne 0) {
        throw "$Operation failed with exit code $LASTEXITCODE."
    }
}

if ([string]::IsNullOrWhiteSpace($Suffix)) {
    $Suffix = "{0}{1}" -f (Get-Date -Format "MMdd"), (Get-Random -Minimum 1000 -Maximum 9999)
}

$normalizedSuffix = ($Suffix.ToLower() -replace "[^a-z0-9]", "")
if ($normalizedSuffix.Length -lt 6) {
    $normalizedSuffix = $normalizedSuffix.PadRight(6, "0")
}

$storageAccountName = "stcc$normalizedSuffix"
if ($storageAccountName.Length -gt 24) {
    $storageAccountName = $storageAccountName.Substring(0, 24)
}

$functionAppName = "func-cc-mini-$normalizedSuffix"

Write-Host "Ensuring Microsoft.Storage provider is registered..."
$storageProviderState = az provider show `
    -n Microsoft.Storage `
    --query "registrationState" `
    --output tsv
Assert-LastExitCode "Checking Microsoft.Storage provider"

if ($storageProviderState -ne "Registered") {
    az provider register `
        -n Microsoft.Storage `
        --wait `
        --output none
    Assert-LastExitCode "Registering Microsoft.Storage provider"
}

Write-Host "Creating resource group $ResourceGroupName in $Location..."
az group create `
    --name $ResourceGroupName `
    --location $Location `
    --output none
Assert-LastExitCode "Creating resource group"

Write-Host "Creating storage account $storageAccountName..."
az storage account create `
    --name $storageAccountName `
    --resource-group $ResourceGroupName `
    --location $Location `
    --sku Standard_LRS `
    --kind StorageV2 `
    --https-only true `
    --min-tls-version TLS1_2 `
    --allow-blob-public-access false `
    --encryption-services blob file queue table `
    --output none
Assert-LastExitCode "Creating storage account"

Write-Host "Creating function app $functionAppName..."
az functionapp create `
    --resource-group $ResourceGroupName `
    --name $functionAppName `
    --storage-account $storageAccountName `
    --consumption-plan-location $Location `
    --os-type Windows `
    --runtime node `
    --runtime-version 22 `
    --functions-version 4 `
    --output none
Assert-LastExitCode "Creating function app"

Write-Host "Creating queue and table..."
az storage queue create `
    --name $QueueName `
    --account-name $storageAccountName `
    --auth-mode login `
    --output none
Assert-LastExitCode "Creating storage queue"

az storage table create `
    --name $TableName `
    --account-name $storageAccountName `
    --auth-mode login `
    --output none
Assert-LastExitCode "Creating storage table"

Write-Host "Applying app settings..."
az functionapp config appsettings set `
    --resource-group $ResourceGroupName `
    --name $functionAppName `
    --settings SENSOR_QUEUE_NAME=$QueueName SENSOR_TABLE_NAME=$TableName WEBSITE_RUN_FROM_PACKAGE=1 `
    --output none
Assert-LastExitCode "Configuring function app settings"

$hostname = az functionapp show `
    --resource-group $ResourceGroupName `
    --name $functionAppName `
    --query "defaultHostName" `
    --output tsv
Assert-LastExitCode "Reading function app hostname"

[pscustomobject]@{
    ResourceGroupName = $ResourceGroupName
    Location = $Location
    StorageAccountName = $storageAccountName
    FunctionAppName = $functionAppName
    QueueName = $QueueName
    TableName = $TableName
    BaseUrl = "https://$hostname/api"
}
