param(
    [string]$RepoRoot,
    [string]$SecretMapPath,
    [Parameter(Mandatory = $true)]
    [string]$CommandLine,
    [string]$WorkingDirectory
)

$ErrorActionPreference = 'Stop'

if (-not $RepoRoot) {
    $RepoRoot = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
}
if (-not $SecretMapPath) {
    $SecretMapPath = Join-Path $RepoRoot '.migration\keyvault-secrets.json'
}

function Get-KeyVaultAccessToken {
    if ($env:AZURE_TENANT_ID -and $env:AZURE_CLIENT_ID -and $env:AZURE_CLIENT_SECRET) {
        $body = @{
            client_id     = $env:AZURE_CLIENT_ID
            client_secret = $env:AZURE_CLIENT_SECRET
            grant_type    = 'client_credentials'
            scope         = 'https://vault.azure.net/.default'
        }
        $tokenResponse = Invoke-RestMethod -Method Post `
            -Uri "https://login.microsoftonline.com/$($env:AZURE_TENANT_ID)/oauth2/v2.0/token" `
            -Body $body `
            -ContentType 'application/x-www-form-urlencoded'
        return $tokenResponse.access_token
    }

    $miUri = 'http://169.254.169.254/metadata/identity/oauth2/token?api-version=2018-02-01&resource=https%3A%2F%2Fvault.azure.net'
    if ($env:AZURE_CLIENT_ID) {
        $miUri += "&client_id=$([uri]::EscapeDataString($env:AZURE_CLIENT_ID))"
    }
    try {
        $tokenResponse = Invoke-RestMethod -Method Get -Uri $miUri -Headers @{ Metadata = 'true' }
        return $tokenResponse.access_token
    } catch {
        $az = Get-Command az -ErrorAction SilentlyContinue
        if (-not $az) {
            $azPath = 'C:\Program Files (x86)\Microsoft SDKs\Azure\CLI2\wbin\az.cmd'
            if (Test-Path -LiteralPath $azPath) {
                $az = [pscustomobject]@{ Source = $azPath }
            }
        }
        if (-not $az) {
            throw
        }
        $tokenJson = & $az.Source account get-access-token --resource https://vault.azure.net -o json
        if ($LASTEXITCODE -ne 0) {
            throw
        }
        return ($tokenJson | ConvertFrom-Json).accessToken
    }
}

function Get-KeyVaultSecretValue {
    param(
        [Parameter(Mandatory = $true)][string]$VaultName,
        [Parameter(Mandatory = $true)][string]$SecretName,
        [Parameter(Mandatory = $true)][string]$AccessToken
    )

    $encodedName = [uri]::EscapeDataString($SecretName)
    $secretUri = "https://$VaultName.vault.azure.net/secrets/${encodedName}?api-version=7.4"
    $secretResponse = Invoke-RestMethod -Method Get -Uri $secretUri -Headers @{ Authorization = "Bearer $AccessToken" }
    return [string]$secretResponse.value
}

$vaultName = if ($env:AZURE_KEY_VAULT_NAME) { $env:AZURE_KEY_VAULT_NAME } else { 'ingest-prod' }
if (-not (Test-Path -LiteralPath $SecretMapPath)) {
    throw "Secret map not found: $SecretMapPath"
}

$secretMap = Get-Content -LiteralPath $SecretMapPath -Raw | ConvertFrom-Json
$accessToken = Get-KeyVaultAccessToken

foreach ($property in $secretMap.PSObject.Properties) {
    $value = Get-KeyVaultSecretValue -VaultName $vaultName -SecretName $property.Value -AccessToken $accessToken
    [Environment]::SetEnvironmentVariable($property.Name, $value, 'Process')
}

if (-not $WorkingDirectory) {
    $WorkingDirectory = $RepoRoot
}
Set-Location -LiteralPath $WorkingDirectory

cmd.exe /d /s /c $CommandLine
exit $LASTEXITCODE
