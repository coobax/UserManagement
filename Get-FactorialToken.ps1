function Get-FactorialToken {
    <#
        .SYNOPSIS
        loads factorial Token
     
        .DESCRIPTION
        Gets new Token from factorial API, refreshes existing Token or loads locally stored Token
     
        .EXAMPLE
        Get-FactorialToken -client_id user -client_secret secret -response_code randomresponsecode
        Get-FactorialToken -Refresh
        Get-FactorialToken -Remove -Force

        .NOTES
        Author: 
        Date: July 2025
        #>
     
    [CmdletBinding(DefaultParameterSetName = 'Default',SupportsShouldProcess = $true, ConfirmImpact = 'Medium')]
    param (
        # client_id loaded from init or specified via parameter
        [Parameter(Mandatory   = $false, Position = 0)]
        [string]$client_id     = $global:factorialCredential.client_id,
        # # client_secret loaded from init or specified via parameter
        [Parameter(Mandatory   = $false, Position = 1)]
        [string]$client_secret = $global:factorialCredential.client_secret,
        # response_code loaded from init or specified via parameter
        [Parameter(Mandatory   = $false, Position = 2)]
        [string]$response_code = $global:factorialCredential.response_code,
        # redirect_uri loaded from init or specified via parameter
        [Parameter(Mandatory   = $false, Position = 3)]
        [string]$redirect_uri  = $global:factorialRedirecUri,
        # grant_type loaded from init or specified via parameter
        [Parameter(Mandatory   = $false, Position = 4)]
        [string]$grant_type    = $global:factorialGrantType,
        # Force command
        [Parameter(Mandatory   = $false , ParameterSetName = 'ForceGet')]
        [switch]$Force,
        # Refresh expired Token
        [Parameter(Mandatory   = $false , ParameterSetName = 'RefreshGet')]
        [switch]$Refresh,
        # Revoke existing Token
        [Parameter(Mandatory   = $false , ParameterSetName = 'Revoke')]
        [switch]$Revoke,
        # remove existing local Token
        [Parameter(Mandatory   = $false , ParameterSetName = 'removeLocal')]
        [switch]$removeLocal
    )
     
    begin {
        Send-CmdbMessage -messageType System -message "start $($MyInvocation.MyCommand.Name)"

        function GetFreshToken {
            param($client_id,$client_secret,$redirect_uri,$response_code,$grant_type)
            #region get fresh online token
            Send-CmdbMessage -messageType System -message "get fresh acs factorial api token - 'client_id=$client_id&client_secret=`$client_secret&redirect_uri=`$redirect_uri&code=`$response_code&grant_type=`$grant_type'"
            $body = "client_id=$client_id&client_secret=$client_secret&code=$response_code&grant_type=$grant_type&redirect_uri=$redirect_uri"
            try {
                $tokenContent = Invoke-WebRequest -Uri $global:FactorialAuthUri -Method POST -Body $body -ContentType "application/x-www-form-urlencoded" -ErrorAction Stop
            }
            catch {
                Send-CmdbMessage -messageType SystemError -message "could not get fresh factorial api token"
                Write-Host $tokenContent
                throw "could not get factorial api token"
            }#endregion
            Write-Output ($tokenContent.Content | ConvertFrom-Json)
        }

        function RefreshToken {
            param($client_id,$client_secret,$refreshToken)
            #region get fresh online token
            Send-CmdbMessage -messageType System -message "refresh acs factorial api token - client_id=$client_id&client_secret=`$client_secret&refresh_token=`$refreshToken&grant_type=refresh_token"
            $body = "client_id=$client_id&client_secret=$client_secret&refresh_token=$refreshToken&grant_type=refresh_token"
            try {
                $tokenContent = Invoke-WebRequest -Uri $global:FactorialAuthUri -Method POST -Body $body -ContentType "application/x-www-form-urlencoded" -ErrorAction Stop
            }
            catch {
                Send-CmdbMessage -message "could not refresh factorial api token" -messageType SystemError
                throw "could not refresh factorial api token"
            }#endregion
            Write-Output ($tokenContent.Content | ConvertFrom-Json)
        }
        
        function StoreTokenLocal {
            param($token)
            Write-Host "store factorial api token to local"
            #region set token to local            
            foreach($prop in ($token | Get-Member -MemberType NoteProperty))
            {
                switch ($prop.Name)
                {
                    'access_token'   {$null = New-StoredCredential -Target "tokenContent" -UserName "$env:USERDOMAIN\$env:USERNAME" -SecurePassword (ConvertTo-SecureString $token.access_token -AsPlainText -Force) -Comment "tokenContent" -Persist LocalMachine}
                    'created_at'     {$null = New-StoredCredential -Target "tokenCreatedAt" -UserName "$env:USERDOMAIN\$env:USERNAME" -SecurePassword (ConvertTo-SecureString $token.created_at -AsPlainText -Force) -Comment "tokenCreatedAt" -Persist LocalMachine}
                    'refresh_token'  {$null = New-StoredCredential -Target "tokenRefresh" -UserName "$env:USERDOMAIN\$env:USERNAME" -SecurePassword (ConvertTo-SecureString $token.refresh_token -AsPlainText -Force) -Comment "tokenRefresh" -Persist LocalMachine}
                    'expires_in'     {$null = New-StoredCredential -Target "tokenExpiresIn" -UserName "$env:USERDOMAIN\$env:USERNAME" -SecurePassword (ConvertTo-SecureString $token.expires_in -AsPlainText -Force) -Comment "tokenExpiresIn" -Persist LocalMachine}#>
                    <#'access_token'   {New-StoredCredential -Target "tokenContent" -UserName "$env:USERDOMAIN\$env:USERNAME" -SecurePassword (ConvertTo-SecureString $token.access_token -AsPlainText -Force) -Comment "tokenContent" -Persist LocalMachine}
                    'created_at'     {New-StoredCredential -Target "tokenCreatedAt" -UserName "$env:USERDOMAIN\$env:USERNAME" -SecurePassword (ConvertTo-SecureString $token.created_at -AsPlainText -Force) -Comment "tokenCreatedAt" -Persist LocalMachine}
                    'refresh_token'  {New-StoredCredential -Target "tokenRefresh" -UserName "$env:USERDOMAIN\$env:USERNAME" -SecurePassword (ConvertTo-SecureString $token.refresh_token -AsPlainText -Force) -Comment "tokenRefresh" -Persist LocalMachine}
                    'expires_in'     {New-StoredCredential -Target "tokenExpiresIn" -UserName "$env:USERDOMAIN\$env:USERNAME" -SecurePassword (ConvertTo-SecureString $token.expires_in -AsPlainText -Force) -Comment "tokenExpiresIn" -Persist LocalMachine}#>
                }
            }
            #endregion
        }

        function GetTokenLocal {
            #region set token to local
            Write-Host "get factorial api token from local"
            $ltoken = New-Object PSObject
            $ltoken | Add-Member -MemberType NoteProperty -Name "access_token" -Value (Get-StoredCredential -Target "tokenContent" | ForEach-Object { ConvertFrom-SecureStringToPlainText -SecureString $_.Password })
            $ltoken | Add-Member -MemberType NoteProperty -Name "refresh_token" -Value (Get-StoredCredential -Target "tokenRefresh" | ForEach-Object { ConvertFrom-SecureStringToPlainText -SecureString $_.Password })
            $ltoken | Add-Member -MemberType NoteProperty -Name "created_at" -Value (Get-StoredCredential -Target "tokenCreatedAt" | ForEach-Object { ConvertFrom-SecureStringToPlainText -SecureString $_.Password })
            $ltoken | Add-Member -MemberType NoteProperty -Name "expires_in" -Value (Get-StoredCredential -Target "tokenExpiresIn" | ForEach-Object { ConvertFrom-SecureStringToPlainText -SecureString $_.Password })
            #endregion

            if($ltoken.access_token -gt "")
            { Write-Output $ltoken }
        }

        function RemoveTokenLocal {
            param($removeToken)
            #region remove token from local
            Write-Host "remove factorial api token from local"
            Remove-StoredCredential -Target "tokenContent" 
            Remove-StoredCredential -Target "tokenRefresh" 
            Remove-StoredCredential -Target "tokenCreatedAt" 
            Remove-StoredCredential -Target "tokenExpiresIn" 
            #endregion

        }

        function DatetimeConverter {
            param($timestamp)
            $datetimeUtc = [System.DateTimeOffset]::FromUnixTimeSeconds($timestamp).DateTime
            $datetimeLocal = $datetimeUtc.ToLocalTime()
            Write-Output $datetimeLocal
        }

        function RevokeToken {
            param($client_id,$client_secret,$revokeToken)
            #region get fresh online token
            Send-CmdbMessage -messageType System -message "revoke acs factorial api token - client_id=$client_id&client_secret=`$client_secret&refresh_token=`$refreshToken&grant_type=refresh_token"
            $body = "client_id=$client_id&client_secret=$client_secret&token=$revokeToken"
            try {
                $tokenContent = Invoke-WebRequest -Uri $global:FactorialAuthRevokeUri -Method POST -Body $body -ContentType "application/x-www-form-urlencoded" -ErrorAction Stop 
            }
            catch {
                Send-CmdbMessage -message "could not revoke factorial api token" -messageType SystemError
                throw "could not revoke factorial api token"
            }#endregion
            Write-Output ($tokenContent.Content | ConvertFrom-Json)
        }

        $localToken = GetTokenLocal
        if($localToken){$expireDateTime = (DatetimeConverter -timestamp $localToken.created_at).AddSeconds(([int]($localToken.expires_in) - 600))}
    }
    process {
        
        switch ($PSCmdlet.ParameterSetName)
        {
            'ForceGet' { $apiToken = GetFreshToken -client_id $client_id -client_secret $client_secret -redirect_uri $redirect_uri -response_code $response_code -grant_type $grant_type }
            'RefreshGet' {$apiToken = RefreshToken -client_id $client_id -client_secret $client_secret -refreshToken $localToken.refresh_token}
            'Revoke' {
                RevokeToken -client_id $client_id -client_secret $client_secret -revokeToken $localToken.refresh_token
                if($? -eq $true)
                {
                    RemoveTokenLocal
                }
            }
            'removeLocal' {RemoveTokenLocal}
            'Default' {
                if($expireDateTime.Ticks -lt (Get-Date).Ticks)
                {
                    $apiToken = RefreshToken -client_id $client_id -client_secret $client_secret -refreshToken $localToken.refresh_token
                }
                elseif(!$localToken.access_token)
                {
                    $apiToken = GetFreshToken -client_id $client_id -client_secret $client_secret -redirect_uri $redirect_uri -response_code $response_code -grant_type $grant_type
                }
                else{$apiToken = $localToken}
            }
        }

    }
    end {
        #store token to local
        if($apiToken)
        {
            StoreTokenLocal -token $apiToken
        }
        
        #output token
        if($apiToken)
        {
            Write-Output $apiToken
        }
    }
}