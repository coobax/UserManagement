function Set-LocalCredential {
    <#
        .SYNOPSIS
        Stores credentials into local Windows credential store.
     
        .DESCRIPTION
        Use the switch parameter to set the needed credentials.
     
        .EXAMPLE
        Set-LocalCredential -load Factorial
    
        #>
     
    [CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'Medium')]
    param (
        #Factorial will set the factrial client_secret - client_id & redirect_uri are already set while module loading
        [Parameter(Mandatory = $true, Position = 0)]
        [ValidateSet('Factorial')]
        [string]$load
    )
     
    begin {
     
    }
     
    process {
    
    
        switch ($load) {
            'Factorial' {
                Send-CmdbMessage -messageType System -message "start $($MyInvocation.MyCommand.Name) -Factorial"
                
                $credentials = Get-Credential -Message "please input UserManagement Factorial client secret"
                New-StoredCredential -Target "FactorialClientSecret" -UserName "$env:USERDOMAIN\$env:USERNAME" -SecurePassword $credentials.Password -Comment "UserManagement Factorial client secret" -Persist LocalMachine
            }
            Default {
                Send-CmdbMessage -messageType SystemError -message "no credentials were saved" 
            }
        }
    }
    end {
        Write-Output $credentials
    }
}