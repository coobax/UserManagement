using namespace System.Net

param($Request, $TriggerMetadata)

$authCode     = $Request.Query.code
$vaultName    = "KvHrMasterData" 
$secretName   = "FactorialResponseCode" 

# Authentifizieren
try {
    Write-Host "connect az account" 
    Connect-AzAccount -Identity -ErrorAction Stop
}
catch {
    Push-OutputBinding -Name Response -Value ([HttpResponseContext]@{
        StatusCode = [HttpStatusCode]::Forbidden
        Body       = "AD connection failed: $($error[0].Exception.Message)"
    })
    return
}

# Prüfen, ob code übergeben wurde
if (-not $authCode) {
    Push-OutputBinding -Name Response -Value ([HttpResponseContext]@{
        StatusCode = [HttpStatusCode]::BadRequest
        Body       = "Missing 'code' query parameter."
    })
    return
}

<# ShareCode validieren
$ShareCode = Get-AzKeyVaultSecret -VaultName $vaultName -Name 'HrMasterDataShareCode' -AsPlainText -ErrorAction Stop
if ($ShareCode -ne $authCode) {
    Push-OutputBinding -Name Response -Value ([HttpResponseContext]@{
        StatusCode = [HttpStatusCode]::NotAcceptable
        Body       = "HrMasterDataShareCode mismatched"
    })
    return
}#>

# Secrets speichern
try {
    Write-Host "store secret '$authCode'" 
    Set-AzKeyVaultSecret -VaultName $vaultName -Name $secretName -SecretValue (ConvertTo-SecureString -String $authCode -AsPlainText -Force) -ErrorAction Stop
    
}
catch {
    Write-Host $error[0]
    Push-OutputBinding -Name Response -Value ([HttpResponseContext]@{
        StatusCode = [HttpStatusCode]::NotAcceptable
        Body       = "Could not store key vault secret: $($error[0].Exception.Message)"
    })
    return
}

# Erfolgreiche Antwort
Push-OutputBinding -Name Response -Value ([HttpResponseContext]@{
    StatusCode = [HttpStatusCode]::OK
    Body       = "secret stored successfully"
    Headers    = @{ "Content-Type" = "application/json" }
})
