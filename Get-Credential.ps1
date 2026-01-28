function Get-Credential {
    <#
        .SYNOPSIS
        Gets credentials from local Windows credential store.
     
        .DESCRIPTION
        Use the switch parameter to load the needed credentials.
     
        .EXAMPLE
        Get-LocalCredential -load Factorial
    
        UserName                                 Password
        --------                                 --------
        					 System.Security.SecureString
    
        #>
     
    [CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'Medium')]
    param (
        # Factorial will get the factrial client_secret - client_id & redirect_uri are already set while module loading
        [Parameter(Mandatory = $true, Position = 0)]
        [ValidateSet("Factorial")]
        [string]$load
    )
     
    begin {
        Send-CmdbMessage -messageType System -message "start $($MyInvocation.MyCommand.Name)"             
    }
     
    process {
        #get factorial credentials from azure key vault
        switch ($load) {
            'Factorial' {
                $credentials = Get-AzKeyVaultSecret -VaultName KvHrMasterData -Name factorialClientSecret -AsPlainText
            }
            Default {
                Write-Host "no credentials were loaded"
            }
        }
    }
    end {
        if($returnSecretAsPlainText)
        {
            Write-Output (ConvertFrom-SecureStringToPlainText -SecureString $credentials.Password)
        }
        else{
            Write-Output ($credentials.Password | ConvertFrom-SecureString)
        }
        
    }
}