function Send-CmdbMessage {
    <#
        .SYNOPSIS
        Logging function for UserManagement module.
     
        .DESCRIPTION
        logging is configured for CSV and DB
     
        .EXAMPLE
        Send-CmdbMessage -messageType System -message "start $($MyInvocation.MyCommand.Name)" -messageType Information   
        
        #>
     
    [CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'Medium')]
    param (
        #netto message
        [Parameter(Mandatory=$true)]
        [string]$message,
        #messaging operation type
        [Parameter(Mandatory=$false)]
        [ValidateSet('CSV', 'DB')]
        [string[]]$mode = @('CSV', 'DB'),
        #messageType
        [Parameter(Mandatory=$true)]
        [ValidateSet('Information','Error','Verbose','VerboseGreen','System','SystemError')]
        [string]$messageType,
        #UserManagement action
        [Parameter(Mandatory=$false)]
        [ValidateSet('createdUser','changedUserProperty','disabledUser')]
        $action,
        #affected user in AD
        [Parameter(Mandatory=$false)]
        $affectedUser
    )
     
    begin {
    if ($PSCmdlet.MyInvocation.BoundParameters["Verbose"]){
        Write-Verbose "Message - $message"
    }
    else
    {
        switch ($messageType)
        {
            'VerboseGreen' {
                Write-Host "Message - $message" -ForegroundColor Green
            }
            'Verbose' {
                Write-Host "Message - $message" -ForegroundColor Yellow
            }
            'Error' {
                Write-Host "Message - $message" -ForegroundColor Red
            }
            'SystemError' {
                Write-Host "Message - $message" -ForegroundColor Red -BackgroundColor Black
            }
            Default {
                Write-Host "Message - $message" 
            }
        }
    }
        
        #$body = '{    "GUID": "'+(New-Guid)+'",    "timeStamp": "'+(get-date).Ticks+'",    "message": "$($message)"}'
        $messageObj = [PSCustomObject]@{
            GUID      = [guid]::NewGuid().ToString()
            Timestamp = (Get-Date).Ticks
            UserName = "$env:USERDOMAIN\$env:USERNAME"
            ComputerName = "$env:COMPUTERNAME"
            type = $messageType
            action = $action
            affectedUser = $affectedUser
            Message   = $message
            
        }

    }
        process {
        #writing log to csv or db, depending on added parameter
        switch ($mode)
        {
            'CSV' {
                New-Item $Global:LogFilePath -ItemType Directory -ErrorAction SilentlyContinue -Verbose
                If(!(Get-Item (Join-Path $Global:LogFilePath $Global:LogFileName) -ErrorAction SilentlyContinue))
                {
                    New-Item (Join-Path $Global:LogFilePath $Global:LogFileName) -ItemType File -Verbose
                }
                #$currentLog = Import-Csv -Path (Join-Path $Global:LogFilePath $Global:LogFileName)
                Export-Csv -InputObject $messageObj -LiteralPath (Join-Path $Global:LogFilePath $Global:LogFileName) -Append -NoTypeInformation
            }

            'DB'{
                if($Global:RunningUserName -eq 'acsg\sa_onboarding')
                {                    
                    $oldPref = $ProgressPreference
                    $ProgressPreference = 'SilentlyContinue'
                    $messageObj | Write-SqlTableData -ServerInstance $global:DbServerInstance -DatabaseName $global:DbDatabaseName -SchemaName "dbo" -TableName $global:DbTableName 
                    $ProgressPreference = $oldPref  

                }
                else
                { Send-CmdbMessage -mode CSV -message "running user is not 'sa_onboarding' - sql access will not work!" -messageType SystemError}
            }

            
            Default {
                    if ($PSCmdlet.MyInvocation.BoundParameters["Verbose"]){
                       Write-Verbose "no message send nowhere"
                    }
                    else
                    {
                        Write-Host "no message send nowhere"
                    }
            }
        }
    }
     
    end {
        Write-Verbose "wrote Log into $($mode)"
    }
}