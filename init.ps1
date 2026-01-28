
##set module vars
$global:PsModules = @('TUN.CredentialManager', 'SqlServer', 'Az', 'ExchangeOnlineManagement','ScheduledTasks')
$global:ServerFeature = @('RSAT-AD-PowerShell')
$global:LogFileName = "UserManagement_log_$((Get-Date).Year)$((Get-Date).Month)$((Get-Date).Day).csv"
$global:LogFilePath = "$($env:SystemDrive)\Temp"
$global:DbServerInstance = ""
$global:DbDatabaseName = ""
$global:DbTableName = ""
$global:AdController = ""
$global:adUserProps = @('GivenName', 'Surname', 'EmailAddress', 'UserPrincipalName', 'City', 'Manager', 'Company', 'State', 'StreetAddress', 'Country', 'MemberOf','accountExpires','AccountExpirationDate','Description','Title','Department')
$global:FactorialAuthUri = ''
$global:FactorialAuthRevokeUri = ''
$global:factorialRedirecUri = ""
$global:factorialGrantType = "authorization_code"
$global:factorialCredentialUri = ""
$global:factorialApiUriBase = ""
$global:factorialApiUriEmployee = "employees/employees"
$global:factorialApiUriNewHire = "employee_updates/new_hires"
$global:factorialApiUriEmployeeMapping = @(
@{"Name" = "employeeManager"; "URI" = "$($global:factorialApiUriBase)$($global:factorialApiUriEmployee)?only_active=true&only_managers=true"},
@{"Name" = "employees"; "URI" = "$($global:factorialApiUriBase)$($global:factorialApiUriEmployee)?only_active=true&only_managers=false"}
)
$global:factorialApiUriLegalEntities = "companies/legal_entities"
$global:factorialApiUriLocations = "locations/locations"
$global:factorialApiUriJobCatalogRole = "job_catalog/roles"
$global:factorialApiUriJobCatalogLevel = "job_catalog/levels"
$global:factorialApiUriTeams = "teams/teams"
$global:factorialApiUriContractVersion = "contracts/contract_versions"

$global:factorialSideDataMapping = @(
@{"Name" = "LegalEntity"; "URI" = "$($global:factorialApiUriBase)$($global:factorialApiUriLegalEntities)"},
@{"Name" = "Locations"; "URI" = "$($global:factorialApiUriBase)$($global:factorialApiUriLocations)"},
@{"Name" = "jobCatalogRole"; "URI" = "$($global:factorialApiUriBase)$($global:factorialApiUriJobCatalogRole)"},
@{"Name" = "jobCatalogLevel"; "URI" = "$($global:factorialApiUriBase)$($global:factorialApiUriJobCatalogLevel)"},
@{"Name" = "Teams"; "URI" = "$($global:factorialApiUriBase)$($global:factorialApiUriTeams)"},
@{"Name" = "contractVersion"; "URI" = "$($global:factorialApiUriBase)$($global:factorialApiUriContractVersion)"}
)
$global:factorialComparisonPropertyName = "email"
$global:AzAdTentantId = ""
$global:RollenMatrixAppRegClientId = ""
$global:RollenMatrixSourceFileName = ""
$global:RollenMatrixLocalFilePathName = "$env:TMP\$global:RollenMatrixSourceFileName"
$global:RollenMatrixSiteId = "" 
$global:RollenMatrixDriveId = ""
$global:RollenMatrixFilePath = ""
$global:ExchangeLoginCertificateLocation = ""
$global:ExchangeLoginAppId = ''
$global:ExchangeLoginOrganization = ''
$global:AutoTaskName = '' 
$global:AutoTaskAction = ""
$global:AutoTaskTrigger = ([datetime]"06:30:00")
$global:AutoTaskRepetitionInt = ([TimeSpan]"12:00:00")
$global:AutoTaskPrincipal = ''
$global:AutoTaskExecTimeLimit = ([TimeSpan]"04:00:00")
$global:AutoTaskPrio = 7
$global:AutoTaskRunLvl = 'Highest'
$global:AutoTaskNetwork = 'gruppe.int'
$global:AutoTaskNetworkId = '{}'
$global:AutoTaskPrncplId = 'Author'



#region support function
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
#endregion


#region prepare running user variables
If ("$env:USERDOMAIN\$env:USERNAME" -ne "") { 
    $IAmMyself = Get-AdUser $env:USERNAME -ErrorAction SilentlyContinue
    If (!$IAmMyself) {
        do {
            do {
                Write-Host "You $($env:USERNAME) could not load yourself in AD"
                $reTry = Read-Host "Do you want to connect to AD with another user? [Y]es"
                If (@('y', 'Y') -contains $reTry) {
                    Write-Host "Please provide an AD User Administrator information"
                    $AddAdCreds = Get-Credential -Message "Please provide an AD User Administrator"
                
                }
            
                If ($AddAdCreds) {
                    $reGetUserName = ($AddAdCreds.UserName.Split('\')[1])
                    Write-Host "try to reget $($reGetUserName)"
                    Try { 
                        $IAmMyself = Get-ADUser $reGetUserName -ErrorAction Stop -Credential $AddAdCreds -Server $AdController 
                        $reTry = $false
                    }
                    Catch { 
                        Write-Host -ForegroundColor Red $Error[0].Exception.Message 
                        $reTry = 'y'
                    }
                    Finally {
                        if ($IAmMyself) { 
                            $global:RunningUserName = "\$($IAmMyself.SamAccountName)"
                        }
                    }
                }
            }while (!$IAmMyself)
        }while (@('y', 'Y') -contains $reTry)
    }
    #Throw "wrong user detected - stop module loading - break" 
}
else {
    $global:RunningUserName = ""
}#endregion


#region request start on 
If ("$env:USERDOMAIN\$env:USERNAME" -ne "") {
    Write-Host "You are not '\<service account>' - do you want to start your shell as this service user?"
    $answer = Read-Host "[Y]es or [N]o"
    if (@('y', 'Y') -contains $answer) {
        $startCred = Get-Credential -UserName "\<service account>" -Message "provide onboarding service user credential"
        if ($startCred) {
            if ((Get-Host).Name -eq 'Windows PowerShell ISE Host') {
                Start-Process -FilePath C:\Windows\System32\WindowsPowerShell\v1.0\powershell_ise.exe  -Credential $startCred #-ArgumentList '-noprofile -command &{ Import-Module UserManagement }'
                #Stop-Process $PID
            }
            elseif ((Get-Host).Name -eq 'ConsoleHost') {
                Start-Process -FilePath C:\Windows\System32\WindowsPowerShell\v1.0\powershell.exe -Credential $startCred
                #Stop-Process $PID
            }
        }
        
    }
}
#endregion

## Initialization script for UserManagement
Send-CmdbMessage -message  "Initializing UserManagement Module ... " -messageType System 


#region request start on elevated 
$currentUser = New-Object Security.Principal.WindowsPrincipal([Security.Principal.WindowsIdentity]::GetCurrent())
if ($currentUser.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)) {
    Write-Host -ForegroundColor Green "session is running with administrative privileges"
}
else {
    Write-Host -ForegroundColor Red "session is NOT running with administrative privileges - restart session"
    Start-Sleep -Seconds 10
    if ((Get-Host).Name -eq 'Windows PowerShell ISE Host') {
        Start-Process powershell_ise -verb runas
        Stop-Process $PID
    }
    elseif ((Get-Host).Name -eq 'ConsoleHost') {
        Start-Process powershell -verb runas
        Stop-Process $PID
    }
}
#endregion

#region prepare local resources
if ((Get-Module ActiveDirectory -ListAvailable).installed -eq $false) {
    Install-AutomationServer 
}

##set logic vars
#set module path
$global:moduleEnvVar = $env:PSModulePath.Split(";") -contains (Split-Path -Path $PSScriptRoot -Parent)
Send-CmdbMessage -message  "module script root in env var - $($global:moduleEnvVar)" -messageType System
if ($global:moduleEnvVar -eq $false) {
    Install-AutomationServer
}
#endregion
 
#region set factorial HrMasterDataCode & credential
$HrMasterDataCode = Get-StoredCredential -Target HrMasterDataCode
if (!$HrMasterDataCode) {
    Install-AutomationServer
    Send-CmdbMessage -message  "could not get HrMasterDataCode - run code: $([System.Environment]::NewLine ) $([System.Environment]::NewLine ) $('$HrMasterDataCode = Read-Host "input HrMasterDataCode" -AsSecureString;New-StoredCredential -Target "HrMasterDataCode" -UserName "$env:USERDOMAIN\$env:USERNAME" -SecurePassword $HrMasterDataCode -Comment "HrMasterDataCode" -Persist LocalMachine')" -messageType SystemError
    Throw "stop module loading - break"
}
else {
    if(!$global:factorialCredential)
    {
        Send-CmdbMessage -message "getting factorial response code" -messageType Information -mode CSV
        $HrMasterDataCode = ConvertFrom-SecureStringToPlainText -SecureString $HrMasterDataCode.Password
        $response = invoke-WebRequest -Uri "$($global:factorialCredentialUri)code=$HrMasterDataCode"
        $global:factorialCredential = $response.Content | ConvertFrom-Json
    }
    else
    {
        Send-CmdbMessage -message "factorial response code already loaded" -messageType Information -mode CSV
    }
}
#endregion

#region set RollenMatrix AppReg client id, secret
$RollenMatrixAppRegClientSecret = Get-StoredCredential -Target RollenMatrixAppRegClientSecret
if (!$RollenMatrixAppRegClientSecret) {
    Install-AutomationServer
    Send-CmdbMessage -message  "could not get RollenMatrixAppRegClientSecret - run code: $([System.Environment]::NewLine ) $([System.Environment]::NewLine ) $('$RollenMatrixAppRegClientSecret = Read-Host "input RollenMatrixAppRegClientSecret" -AsSecureString;New-StoredCredential -Target "RollenMatrixAppRegClientSecret" -UserName "$env:USERDOMAIN\$env:USERNAME" -SecurePassword $RollenMatrixAppRegClientSecret -Comment "RollenMatrixAppRegClientSecret" -Persist LocalMachine')" -messageType SystemError
    Throw "stop module loading - break"
}
else {
    $global:RollenMatrixAppRegClientSecret = ConvertFrom-SecureStringToPlainText -SecureString $RollenMatrixAppRegClientSecret.Password 
}
#endregion

#region Prepare PSCustomObject
function prepPSCustomObject {
    param($InputObject)
    If($InputObject.Manager){
        $manager_email = (Get-ADUser -LDAPFilter "(distinguishedName=$($InputObject.Manager))" -ErrorAction SilentlyContinue).UserPrincipalName
    }
    else
    {
        $manager_email = ""
    }
    $entraGroups = $global:allAzAdGroups | Where-Object { $_.members.UserPrincipalName -contains $InputObject.UserPrincipalName }
    $tempObj = [PSCustomObject]@{}
        If($InputObject.GivenName)          { $setValue = $InputObject.GivenName } else {$setValue = ""}; $tempObj | add-member -MemberType NoteProperty -Name "FirstName" -Value $setValue
        If($InputObject.Surname)            { $setValue = $InputObject.Surname } else {$setValue = ""} ; $tempObj | add-member -MemberType NoteProperty -Name "LastName" -Value $setValue
        If($InputObject.UserPrincipalName)  { $setValue = $InputObject.UserPrincipalName } else {$setValue = ""} ; $tempObj | add-member -MemberType NoteProperty -Name "Email" -Value $setValue
        #If($InputObject.telephoneNumber)    { $setValue = $InputObject.telephoneNumber } else {$setValue = ""} ; $tempObj | Add-Member -MemberType NoteProperty -Name "PhoneNumber" -Value $setValue
        If($manager_email)                  { $setValue = $manager_email } else {$setValue = ""} ; $tempObj | Add-Member -MemberType NoteProperty -Name "manager_email" -Value $setValue
        If($InputObject.StreetAddress)      { $setValue = $InputObject.StreetAddress } else {$setValue = ""} ; $tempObj | Add-Member -MemberType NoteProperty -Name "address_line_1" -Value $setValue
        If($InputObject.Company)            { $setValue = $InputObject.Company } else {$setValue = ""} ; $tempObj | Add-Member -MemberType NoteProperty -Name "legal_entity_name" -Value $setValue
        If($InputObject.Country)            { $setValue = $InputObject.Country.toLower() } else {$setValue = ""} ; $tempObj | Add-Member -MemberType NoteProperty -Name "country" -Value $setValue
        If($InputObject.MemberOf)           { $setValue = ($InputObject.MemberOf | ForEach-Object { Get-ADGroup -Identity $_ } | Select-Object -ExpandProperty SID) } else {$setValue = ""} ; $tempObj | Add-Member -MemberType NoteProperty -Name "MemberOf" -Value $setValue
        #If($InputObject.MemberOf)           { $setValue = $InputObject.MemberOf | Sort-Object } else {$setValue = ""} ; $tempObj | Add-Member -MemberType NoteProperty -Name "MemberOf" -Value $setValue
        $tempObj | Add-Member -MemberType NoteProperty -Name "AzMemberof" -Value (($global:allAzAdGroups | Where-Object { $_.members.UserPrincipalName -contains $InputObject.UserPrincipalName }) |Select-Object * | Sort-Object).Id
        #If($entraGroups)                 { $setValue = $entraGroups } else {$setValue = ""} ; $tempObj | Add-Member -MemberType NoteProperty -Name "AzMemberof" -Value $setValue
        If($InputObject.State)              { $setValue = $InputObject.State } else {$setValue = ""} ; $tempObj | Add-Member -MemberType NoteProperty -Name "state" -Value $setValue
        If($InputObject.City)               { $setValue = $InputObject.City } else {$setValue = ""} ; $tempObj | Add-Member -MemberType NoteProperty -Name "city" -Value $setValue
        If($InputObject.AccountExpirationDate) { $setValue = $InputObject.AccountExpirationDate } else {$setValue = ""} ; $tempObj | Add-Member -MemberType NoteProperty -Name "terminatedOn" -Value $setValue
        If($InputObject.Department) { $setValue = $InputObject.Department } else {$setValue = ""} ; $tempObj | Add-Member -MemberType NoteProperty -Name "department" -Value $setValue
        If($InputObject.Title) { $setValue = $InputObject.Title } else {$setValue = ""} ; $tempObj | Add-Member -MemberType NoteProperty -Name "job_role" -Value $setValue
    Write-Output $tempObj
}
#endregion

#region country mapping ad properties
$global:CountryCodes = @()
$DE = @{ "Name" = "Germany" ; "Code2" = "DE" ; "Code3" = "DEU" ; "numeric" = 276 }
$global:CountryCodes += $DE
#endregion

#region function prepAzGroupObject
function prepAzGroupObject {
    param(
    [Parameter(mandatory = $false)]
    $groupId
    )
    if(!$global:allAzAdGroups)
    {
        $global:allAzAdGroups = Get-AzADGroup
        $global:allAzAdGroups | Add-Member -MemberType NoteProperty -Name Members -Value $null
        Send-CmdbMessage -message "getting members for $($global:allAzAdGroups.count)) entra id groups'" -messageType Information

        $start = get-date
        $counter = 1
        foreach($grp in $global:allAzAdGroups)
        {
            Send-CmdbMessage -message "($($counter)/$($global:allAzAdGroups.count)) - get members from az group '$($grp.DisplayName)'" -mode CSV -messageType Information
            $tempmember = Get-AzADGroupMember -GroupObjectId $grp.id
            if($tempmember)
            {
                $grp.Members = $tempmember
            }
            $counter = $counter + 1
        }
        $end = get-date
        Send-CmdbMessage -message "took $(New-TimeSpan $start $end) to get az groups" -messageType Information
    }

    if($groupId)
    {
        Send-CmdbMessage -message "update group '$($groupId)' in `$allAzAdGroups" -mode CSV -messageType Information
        ($global:allAzAdGroups | Where-Object {$_.Id -eq $groupId}).Members = Get-AzADGroupMember -GroupObjectId $groupId
    }

}

#endregion
