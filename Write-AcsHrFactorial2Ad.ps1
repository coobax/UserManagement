function Write-Factorial2Ad {
    <#
        .SYNOPSIS
        Writes differences in factorial User from AD User to AD.
     
        .DESCRIPTION
        Use comparisonResults to Identify and apply required changes in Properties of compared Users.
     
        .EXAMPLE
        Write-Factorial2Ad -comparisonResults(Compare-FactorialEmployee(Get-FactorialEmployee))

        .NOTES
        Author: 
        Date: July 2025
        #>
     
    [CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'Medium')]
    param (
       <# [parameter(mandatory = $true)]
        [ValidateNotNullOrEmpty()]
        [object[]]$comparisonResults,#>
        # specify userdata to write
        [Parameter(mandatory = $true)]
        [ValidateNotNullOrEmpty()]
        [object[]]$factorialEmployee
    )
     
    begin {
        $setWhatIf = $PSCmdlet.MyInvocation.BoundParameters.ContainsKey('WhatIf')
        #prep az ad groups
        prepAzGroupObject

        #get resources
        $matrix = Get-RollenMatrix
        $save = Compare-FactorialEmployee -factorialEmployee $factorialEmployee -matrix $matrix | ForEach-Object { Get-ADUser ($_.email).split('@')[0] -Properties $adUserProps }

        try
        {
            Send-CmdbMessage -messageType Information -message "login into exchange online"
            $cert = Get-ChildItem $global:ExchangeLoginCertificateLocation
            $null = Connect-ExchangeOnline -CertificateThumbprint $cert.Thumbprint -AppId $global:ExchangeLoginAppId -Organization $global:ExchangeLoginOrganization -ShowBanner:$false | Out-Null
        }
        catch 
        {
            Send-CmdbMessage -messageType SystemError -message "could not login into exchange online - $($error[0].Exception.Message)"
            $ExoConError = $true
        }
    }
     
    process {
        foreach ($compUser in $save) {
            #prepare compare objects
            $compUser = prepPSCustomObject($compUser)
            $factUser = $factorialEmployee | Where-Object Email -eq $compUser.Email

            #compare object properties        
            foreach ($prop in $compUser.PSObject.Members.Where{ $_.MemberType -eq 'NoteProperty' }.name) {
                Send-CmdbMessage -affectedUser $($factUser.Email) -messageType Information -message  "compare user $($factuser.email) with prop $($prop)"
                if ($factUser.$prop -and ($compUser.$prop -ne $null)) { 
                    try { 
                        switch ($prop)
                        {
                            'AzMemberof' {$null = $tempProp = Compare-Object $compUser.$prop $factUser.$prop  -ErrorAction Stop }
                            Default {$null = $tempProp = Compare-Object $compUser.$prop $factUser.$prop  -ErrorAction Stop }
                        }
                    }
                    catch { 
                        Write-Host -ForegroundColor Red "could not compare!!!"
                        $tempProp = $null
                    }
                }
    
                if (($compUser.$prop -eq $factUser.$prop) -or ($prop -eq "MemberOf" -and !$tempProp)) { 
                    Send-CmdbMessage -affectedUser $($factUser.Email) -messageType VerboseGreen -message  "same prop $($prop) for $($compUser.Email): '$($compUser.$prop)'(ad) | '$($factUser.$prop)'(fact)" 
                }
                elseif (!$tempProp) {
                    Send-CmdbMessage -affectedUser $($factUser.Email) -messageType Error -message "empty prop $($prop) for $($compUser.Email): $($compUser.$prop)(ad) | $($factUser.$prop)(fact)" 
                }
                elseif ($compUser.$prop -ne $factUser.$prop) {
                    if($prop -eq 'AzMemberOf' ){
                        Send-CmdbMessage -affectedUser $($factUser.Email) -messageType Verbose -message "diff prop $($prop) for $($compUser.Email): '$($compUser.AzMemberof -join ', ')'(ad) | '$($factUser.AzMemberof -join ', ')'(fact)"
                    }
                    else{
                        Send-CmdbMessage -affectedUser $($factUser.Email) -messageType Verbose -message "diff prop $($prop) for $($compUser.Email): '$($compUser.$prop)'(ad) | '$($factUser.$prop)'(fact)"
                    }
                    
                    if ($prop) {
                        if ($prop -eq 'PhoneNumber') {
                            Send-CmdbMessage -affectedUser $($factUser.Email) -messageType Verbose -message "Writing $prop = $($factUser.$prop) to AD"
                            Set-ADUser -Identity $compUser.Email.Split('@')[0] -OfficePhone $factUser.$prop #
                        }
                        if ($prop -eq 'city') {
                            Send-CmdbMessage -affectedUser $($factUser.Email) -messageType Verbose -message "Writing $prop = $($factUser.$prop) to AD"
                            Set-ADUser -Identity $compUser.Email.Split('@')[0] -City $factUser.$prop #
                        }
                        if ($prop -eq 'manager_email') {
                            $managerObj =  (Get-ADUser -Identity $factUser.$prop.Split('@')[0])
                            Send-CmdbMessage -affectedUser $($factUser.Email) -messageType Verbose -message "Writing $prop = $($managerObj.SamAccountName) to AD"
                            Set-ADUser -Identity $compUser.Email.Split('@')[0] -Manager $managerObj #
                        }
                        if ($prop -eq 'legal_entity_name') {
                            Send-CmdbMessage -affectedUser $($factUser.Email) -messageType Verbose -message "Writing $prop = $($factUser.$prop) to AD"
                            Set-ADUser -Identity $compUser.Email.Split('@')[0] -Company $factUser.legal_entity_name -Verbose #
                        }
                        if ($prop -eq 'department') {
                            Send-CmdbMessage -affectedUser $($factUser.Email) -messageType Verbose -message "Writing $prop = $($factUser.$prop) to AD"
                            Set-ADUser -Identity $compUser.Email.Split('@')[0] -Department $($factUser.department -join ', ') -Verbose 
                        }
                        if ($prop -eq 'job_role') {
                            Send-CmdbMessage -affectedUser $($factUser.Email) -messageType Verbose -message "Writing $prop = $($factUser.$prop) to AD"
                            Set-ADUser -Identity $compUser.Email.Split('@')[0] -Title $($factUser.job_role) -Verbose #
                        }
                        if ($prop -eq 'country') {
                            Send-CmdbMessage -affectedUser $($factUser.Email) -messageType Verbose -message "Writing $prop = $($factUser.$prop) to AD"
                            $curCountryCode = $CountryCodes | Where-Object { $_.Code2.tolower() -eq $factUser.country.tolower() }
                            Set-ADUser -Identity $compUser.Email.Split('@')[0] -Replace @{c = "$($curCountryCode.Code2)"; co = "$($curCountryCode.Name)"; countrycode = $($curCountryCode.numeric) } -Verbose #
                        }
                        if ($prop -eq 'state') {
                            Send-CmdbMessage -affectedUser $($factUser.Email) -messageType Verbose -message "Writing $prop = $($factUser.$prop) to AD"
                            Set-ADUser -Identity $compUser.Email.Split('@')[0] -state $factUser.state -Verbose 
                        }
                        if ($prop -eq 'postal_code') {
                            Send-CmdbMessage -affectedUser $($factUser.Email) -messageType Verbose -message "Writing $prop = $($factUser.$prop) to AD"
                            Set-ADUser -Identity $compUser.Email.Split('@')[0] -postalcode $factuser.postal_code -Verbose 
                        }
                        if ($prop -eq 'address_line_1') {
                            Send-CmdbMessage -affectedUser $($factUser.Email) -messageType Verbose -message "Writing $prop = $($factUser.$prop) to AD"
                            Set-ADUser -Identity $compUser.Email.Split('@')[0] -streetAddress $factUser.address_line_1 -Verbose 
                        }
                        if ($prop -eq 'MemberOf') {    
                            Send-CmdbMessage -affectedUser $($factUser.Email) -messageType Verbose -message "Writing $prop = $($factUser.$prop) to AD"
                            #remove groups
                            $group2remove = $compUser.$prop | Where-Object {$factUser.$prop -notcontains $_ }
                            $group2remove | ForEach-Object { 
                                if($_ -ne $null -and $_ -ne "")
                                { 
                                    Send-CmdbMessage -messageType Information -affectedUser $($factUser.Email) -message "remove user from ad group '$($_)'"
                                    Remove-ADGroupMember -Identity (Get-ADGroup $_) -Members $compUser.Email.Split("@")[0] -Confirm:$false  
                                }
                            }

                            #add groups
                            $group2add = $factUser.$prop | Where-Object {$compUser.$prop -notcontains $_ }
                            $group2add | ForEach-Object { 
                                Send-CmdbMessage -messageType Information -affectedUser $($factUser.Email) -message "add user to ad group '$($_)'"
                                Add-ADGroupMember -Identity (Get-ADGroup $_ ) -Members $compUser.Email.Split("@")[0] -Confirm:$false
                            }
                        }
                        if ($prop -eq 'AzMemberOf') {
                            $entraIdUserObj = Get-AzADUser -UserPrincipalName $compUser.Email
                            Send-CmdbMessage -affectedUser $($factUser.Email) -messageType Verbose -message "Writing $prop = $($factUser.$prop -join ', ') to Entra ID" 
                            #remove groups
                            $group2remove = $compUser.$prop | Where-Object {$factUser.$prop -notcontains $_ }
                            ForEach($grpId in $group2remove)
                            { 
                                #$grpId = $grp
                                $tempGrpObj = $global:allAzAdGroups | Where-Object{$_.id -eq $grpId}
                                if($tempgrpobj.GroupType -contains "DynamicMembership")
                                {
                                    Send-CmdbMessage -message "removing - skip group - dynamic group - grpName '$($tempGrpObj.DisplayName)'" -mode CSV -messageType Verbose
                                    continue
                                }
                                elseif($tempGrpObj.MailEnabled -eq $true -and !$tempGrpObj.GroupType -and !$ExoConError)
                                    {
                                        Send-CmdbMessage -message "removing '$($entraIdUserObj.Id)' from distribution group '$($tempGrpObj.DisplayName)'" -messageType Verbose -affectedUser $($entraIdUserObj.UserPrincipalName)
                                        Remove-DistributionGroupMember -Identity $grpId -Member $compUser.Email -Confirm:$false
                                        prepAzGroupObject -groupId $grpId
                                    }
                                elseif($tempGrpObj.MailEnabled -eq $true -and $tempGrpObj.GroupType -contains 'Unified' -and !$ExoConError)
                                    {
                                        Send-CmdbMessage -message "TRY removing '$($entraIdUserObj.Id)' to group mailbox '$($tempGrpObj.DisplayName)'" -messageType Verbose -affectedUser $($entraIdUserObj.UserPrincipalName)
                                        #Add-UnifiedGroupLinks -Identity $grp.objDisplayName -LinkType Members -Links $compUser.Email
                                        #prepAzGroupObject -groupId $grpId
                                    }
                                elseif($grpId -ne $null -and $grpId -ne "") {
                                    Send-CmdbMessage -message "remove user '$($entraIdUserObj.Id)' from az group '$($grpId)'" -messageType Information -affectedUser $($factUser.Email)
                                    $removeResult = Remove-AzADGroupMember -GroupObjectId $grpId -MemberObjectId $entraIdUserObj.id -Confirm:$false  2>&1                                    
                                    
                                    if($removeResult -ne $null)
                                    {
                                        Send-CmdbMessage -message "could not remove user '$($entraIdUserObj.Id)' from az group '$($grpId)'" -messageType Error -affectedUser $($factUser.Email)
                                        Send-CmdbMessage -message $removeResult -messageType Error
                                    }
                                    else
                                    {
                                        prepAzGroupObject -groupId $grpId 
                                    }
                                }
                            }

                            #add groups
                            $group2add = $factUser.$prop | Where-Object {$compUser.$prop -notcontains $_ }
                            ForEach($grp in $group2add)
                            { 
                                $grpId = $grp.GroupId
                                if($grpId -ne $null) {
                                    $tempAzGroup = Get-AzADGroup -ObjectId $grpId
                                    if($grp.origin -eq 'entra')
                                    {
                                        Send-CmdbMessage -message "adding '$($entraIdUserObj.Id)' to az group '$($grpId)'" -messageType Information -affectedUser $($entraIdUserObj.UserPrincipalName)
                                        $addResult = Add-AzADGroupMember -TargetGroupObjectId $grpId -MemberObjectId $entraIdUserObj.id  2>&1
                                        if($addResult -ne $null)
                                        {
                                            Send-CmdbMessage -message "could not add '$($entraIdUserObj.Id)' to az group '$($grpId)'" -messageType Error -affectedUser $($entraIdUserObj.UserPrincipalName)
                                            Send-CmdbMessage -message $addResult  -messageType SystemError
                                        }
                                        else
                                        {
                                            prepAzGroupObject -groupId $grpId 
                                        }
                                    }
                                    elseif($grp.origin -eq 'entraDistributionGroup' -and !$ExoConError)
                                    {
                                        Send-CmdbMessage -message "adding '$($entraIdUserObj.Id)' to distribution group '$($grpId)'" -messageType Verbose -affectedUser $($entraIdUserObj.UserPrincipalName)
                                        Add-DistributionGroupMember -Identity $grpId -Member $compUser.Email 
                                        prepAzGroupObject -groupId $grpId
                                    }
                                    elseif($grp.origin -eq 'entraGroupMailBox' -and !$ExoConError)
                                    {
                                        Send-CmdbMessage -message "adding '$($entraIdUserObj.Id)' to group mailbox '$($grpId)'" -messageType Verbose -affectedUser $($entraIdUserObj.UserPrincipalName)
                                        Add-UnifiedGroupLinks -Identity $grp.GroupName -LinkType Members -Links $compUser.Email
                                        prepAzGroupObject -groupId $grpId
                                    }
                                    else
                                    {
                                        Send-CmdbMessage -message "adding - skip group - dynamic group - grpName '$($grpId)'" -mode CSV -messageType Verbose
                                    }
                                }
                            }
                        }
                        if($prop -eq 'terminatedOn' -and $factUser.isTerminating -eq 'True'){
                            Send-CmdbMessage -affectedUser $($factUser.Email) -messageType Information -message "User $($factUser.Email) is set for deactivation on $([datetime]$factUser.terminatedOn)"
                            Set-ADAccountExpiration -Identity $factUser.Email.split('@')[0] -DateTime $factUser.terminatedOn
                        }
                    }
                }
                else{Write-Host "wie bitte???"}
            }
        }
    }
     
    end {
        Write-Host -ForegroundColor Magenta "Finished Processing Users"
    }
}