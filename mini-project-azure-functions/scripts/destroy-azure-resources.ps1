param(
    [string]$ResourceGroupName = "rg-cc-mini-project"
)

$ErrorActionPreference = "Stop"

az group delete `
    --name $ResourceGroupName `
    --yes `
    --no-wait

if ($LASTEXITCODE -ne 0) {
    throw "Deleting resource group $ResourceGroupName failed with exit code $LASTEXITCODE."
}

Write-Host "Deletion requested for resource group $ResourceGroupName."
