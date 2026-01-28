using namespace System.Net

# Input bindings are passed in via param block.
param($Request, $TriggerMetadata)

$authCode = $Request.Query.code
$vaultName = "KvHrMasterData"
$secretName = "FactorialResponseCode"

  # Authenticate using Managed Identity
    try {
        Connect-AzAccount -Identity -ErrorAction Stop
    }
    catch{
        Push-OutputBinding -Name Response -Value ([HttpResponseContext]@{
        StatusCode = [HttpStatusCode]::Forbidden
        Body       = "AD connection failed: $($_.Exception.Message)"
    })
    return
    }


if (-not $authCode) {
    Push-OutputBinding -Name Response -Value ([HttpResponseContext]@{
        StatusCode = [HttpStatusCode]::BadRequest
        Body       = "Missing 'secret' query parameter."
    })
    return
}
else
{
    $ShareCode = Get-AzKeyVaultSecret -VaultName $vaultName -Name 'HrMasterDataShareCode' -AsPlainText -ErrorAction Stop
    If($ShareCode -ne $authCode)
    {
        Push-OutputBinding -Name Response -Value ([HttpResponseContext]@{
            StatusCode = [HttpStatusCode]::NotAcceptable
            Body       = "HrMasterDataShareCode mismatched"
        })
        Write-Verbose "stop execution - on share code mismatch"
    }
}



    Write-Verbose "continue execution - "
    # Set the secret in Key Vault
    try {
        $body = @{
            client_id      = (Get-AzKeyVaultSecret -VaultName $vaultName -Name "factorialClientID" -Version (Get-AzKeyVaultSecret -VaultName $vaultName -Name "factorialClientID" -IncludeVersions | Sort-Object created | Select-Object -Last 1).Version -AsPlainText)
            client_secret  = (Get-AzKeyVaultSecret -VaultName $vaultName -Name "factorialClientSecret" -Version (Get-AzKeyVaultSecret -VaultName $vaultName -Name "factorialClientSecret" -IncludeVersions | Sort-Object created | Select-Object -Last 1).Version -AsPlainText)
            response_code  = (Get-AzKeyVaultSecret -VaultName $vaultName -Name "FactorialResponseCode" -Version (Get-AzKeyVaultSecret -VaultName $vaultName -Name "FactorialResponseCode" -IncludeVersions | Sort-Object created | Select-Object -Last 1).Version -AsPlainText)
            } | ConvertTo-Json
        }
        
    catch{
        Push-OutputBinding -Name Response -Value ([HttpResponseContext]@{
        StatusCode = [HttpStatusCode]::Forbidden
        Body       = "Could not get key vault secret: $($_.Exception.Message)"
        })
        return
    }

    # Associate values to output bindings by calling 'Push-OutputBinding'.
    Write-Host "$body"
    Push-OutputBinding -Name Response -Value ([HttpResponseContext]@{
        StatusCode = [HttpStatusCode]::OK
        Body       = $body
        Headers    = @{ "Content-Type" = "application/json" }
    })

