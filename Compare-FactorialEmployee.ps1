function Compare-FactorialEmployee {
<#
    .SYNOPSIS
    Compares factorial Employee Database to AD OU=Organisation
    adding memberships
 
    .DESCRIPTION
    Use factorialEmployee to set up a comparable Object
    User group mapping is apllying while preparing ad user to be compared to factorial user.
 
    .EXAMPLE
    Compare-FactorialEmployee(Get-FactorialEmployee)

    .NOTES
    Author: 
    Date: July 2025
    #>
 
    [CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'Medium')]
    param (
        # user data to compare with AD/Entra
        [Parameter(Mandatory = $true, Position = 0)]
        [ValidateNotNullOrEmpty()]
        [object[]]$factorialEmployee,
        # Groups and Memberships from RollenMatrix 
        [Parameter(Mandatory = $true, Position = 1)]
        [ValidateNotNullOrEmpty()]
        [object[]]$matrix
 
        
    )
 
    begin {
        #AdUser to PsCustomObject
        Send-CmdbMessage -message "prepare factorialEmployee and adUser" -messageType Information
        $adObjects = @()
        foreach($item in $factorialEmployee){
            
            $email = $item.email.ToLower()
            $adUser = Get-ADUser -Filter "UserPrincipalName -eq '$email'" -Properties $adUserProps -ErrorAction Stop 
            
            if ($adUser){
                $tempObj = prepPSCustomObject $adUser            
                $adObjects += $tempObj 
            }
        }
        
        $sourceGroups = $matrix[2]
        $userExcl = $matrix[1]
        $matrix = $matrix[0]
        
    }
   
 process {
        #comparing factorial to AD
        Send-CmdbMessage -message "compare factorialEmployee and adUser" -messageType Information
        $outObj = @()
        $propsToCompare = $factorialEmployee | Get-Member -MemberType NoteProperty | Select-Object -ExpandProperty Name
        foreach($compUser in $adObjects){
            Write-Host "Proceed User $($compUser.email)"
            $factUser = $factorialEmployee| Where-Object -Property Email -ieq $compUser.Email
            if($factUser){
                $tempmemberof = @()
                $temAzMemberof = @()
                foreach($column in $factUser.department)
                {
                    $tempmemberof += $matrix | Where-Object {$_.$($column) -ne $null -and $_.GroupName -ne $null -and $_.origin -eq 'ad'} | Select-Object -ExpandProperty GroupId
                    $temAzMemberof += $matrix | Where-Object {$_.$($column) -ne $null -and $_.GroupName -ne $null -and $_.origin -like 'entra*'} | Select-Object -ExpandProperty GroupId
                }
                
                try{
                    $factUser | Add-Member -MemberType NoteProperty -Name memberOf -Value $tempmemberof -ErrorAction Stop
                }
                catch{
                    $factUser.memberOf = $tempmemberof
                }

                try{
                    $factUser | Add-Member -MemberType NoteProperty -Name AzMemberof -Value $temAzMemberof -ErrorAction Stop
                }
                catch{
                    $factUser.AzMemberof = @()
                }

                foreach($line in ($userExcl | Where-Object {$_.UserPrincipalName -eq $factUser.Email})){
                    $refEntry = $sourceGroups | Where-Object {$_.GroupName -eq $line.GroupName -and $_.GroupId -eq $line.GroupId}
                    if($line.permission -eq 'allow' ){                        
                        if($refEntry.origin -eq "ad")
                        {
                            Send-CmdbMessage -messageType Verbose -message "UserExclusionProcess - add $($factUser.Email) to AD group $($line.GroupName)" -mode CSV
                            $factUser.memberOf   = $factUser.memberOf + $refEntry.GroupId
                        }
                        elseif($refEntry.origin -like "entra*")
                        {
                            Send-CmdbMessage -messageType Verbose -message "UserExclusionProcess - add $($factUser.Email) to EntraId group $($line.GroupName)" -mode CSV
                            $factUser.AzMemberOf = $factUser.AzMemberOf + $refEntry.GroupId
                        }
                    }
                    if($line.permission -eq 'deny'){
                        if($refEntry.origin -eq "ad")
                        {
                            Send-CmdbMessage -messageType Verbose -message "UserExclusionProcess - remove $($factUser.Email) to AD group $($line.GroupName)" -mode CSV
                            $factUser.memberOf = $factUser.memberOf | Where-Object {$_ -ne $refEntry.GroupName} | Sort-Object
                        }
                        elseif($refEntry.origin -like "entra*")
                        {
                            Send-CmdbMessage -messageType Verbose -message "UserExclusionProcess - remove $($factUser.Email) to EntraId group $($line.GroupName)" -mode CSV
                            $factUser.AzMemberOf = $factUser.AzMemberOf | Where-Object {$_.GroupName -ne $refEntry.GroupName} | Sort-Object
                        }
                    }
                }
                $factUser.MemberOf = $factUser.MemberOf | Sort-Object -Unique
                $factUser.AzMemberOf = $factUser.AzMemberOf | Get-Unique #-AsString
                
                if($factUser.terminatedOn)
                { $factUser.terminatedOn = [datetime]$factUser.terminatedOn }

                If($factUser.department)
                {$factUser.department = $($factUser.department -join ', ')}
                
                $compResults = Compare-Object $compUser $factUser -Property $propsToCompare | Where-Object {$_.SideIndicator -eq '<='}
            }
            if($compResults){
                $outObj += $compResults
            }
        }
    }
 
    end {
        if($outObj){
            Write-Output $outObj
        }
        Write-Host -ForegroundColor Magenta "Finished comparing factorial to AD" 
    }
}