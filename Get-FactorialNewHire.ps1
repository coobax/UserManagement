function Get-FactorialNewHire {
<#
    .SYNOPSIS
    Performs an advanced task with robust parameter handling and logging.
 
    .DESCRIPTION
    This function demonstrates a template for advanced PowerShell scripting, including parameter validation,
    pipeline support, error handling, and logging.
 
    .EXAMPLE
    Invoke-AdvancedTask -InputObject "Test" -Path "C:\Temp" -Force
    .NOTES
    Author: 
    Date: July 2025
    #>
 
    [CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'Medium')]
    param (
        # token for factorial API (Get-AcsFactorialToken)
        [Parameter(Mandatory=$true)]
        [PSCustomObject]$factorialToken
    )
 
    begin {
        Send-CmdbMessage -message "get fact api token" -messageType Information

        $counter = 1
        $headers=@{}
        $headers.Add("accept", "application/json")
        $headers.Add("authorization", "Bearer $($factorialToken.access_token)")
    }
 
    process {
        try{
            $response = Invoke-WebRequest -Uri "$($global:factorialApiUriBase)$($global:factorialApiUriNewHire)" -Method GET -Headers $headers | Select-Object -ExpandProperty Content | ConvertFrom-Json
            if($response.data)
            {
                Write-Host "new hire to add"
                New-ADUser -GivenName -Surname -
                #region create new tickets

                #endregion
            }
            else
            {
                Write-Host "no new hire found"
            }
        }
        catch{ Send-CmdbMessage -messageType Error -message "error while getting new hire"}
    }
 
    end {
        Write-Verbose "Function Invoke-AdvancedTask completed"
    }
}