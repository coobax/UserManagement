function Get-LocalCredential {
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
        #Factorial will get the factrial client_secret - client_id & redirect_uri are already set while module loading
        [Parameter(Mandatory = $true, Position = 0)]
        [ValidateSet("Factorial")]
        [string]$load,
        [switch]$returnSecretAsPlainText
    )
     
    begin {
        Send-CmdbMessage -messageType System -message "start $($MyInvocation.MyCommand.Name)"     

        #region decrypt password
        function ConvertFrom-SecureStringToPlainText {
            param (
                [Parameter(Mandatory = $true)]
                [System.Security.SecureString]$SecureString
            )

            $ptr = [System.Runtime.InteropServices.Marshal]::SecureStringToBSTR($SecureString)
            try {
                [System.Runtime.InteropServices.Marshal]::PtrToStringBSTR($ptr)
            }
            finally {
                [System.Runtime.InteropServices.Marshal]::ZeroFreeBSTR($ptr)
            }
        }
    }#endregion
     
    process {
        switch ($load) {
            'Factorial' {
                $credentials = Get-StoredCredential -Target FactorialClientSecret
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