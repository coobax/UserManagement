function Get-FactorialEmployee {
<#
    .SYNOPSIS
    loads factorial Employee Data
 
    .DESCRIPTION
    use multiple or single to specify targets
 
    .EXAMPLE
    single user selection
    Get-FactorialEmployee -factorialToken $token -Employee_Id 5

    .EXAMPLE
    multi user selection (all available factorial users)
    Get-FactorialEmployee -factorialToken $token 

    .NOTES
    Author: 
    Date: July 2025
    #>
 
    [CmdletBinding()]
    param (
        # id from factorial user object
        [Parameter(Mandatory=$false)]
        [int]$Employee_Id,
        # token for factorial API (Get-AcsFactorialToken)
        [Parameter(Mandatory=$true)]
        [PSCustomObject]$factorialToken


    )
 
    begin {
        Send-CmdbMessage -message "get fact api token" -messageType Information
        $FactorialUsers_Full_raw = @()

        $counter = 1
        $headers=@{}
        $headers.Add("accept", "application/json")
        $headers.Add("authorization", "Bearer $($factorialToken.access_token)")

        Get-FactorialSideData -factorialToken $factorialToken
    }
 
    process {

        if($Employee_Id) {
            $executionMode = "single"            
            Send-CmdbMessage -message "get fact employee single target - on employee_id $($Employee_Id.ToString())" -messageType Information
            $response = Invoke-WebRequest -Uri "$($global:factorialApiUriBase)$($global:factorialApiUriEmployee)/$($Employee_Id)" -Method GET -Headers $headers
            $response_converted = $response.Content | ConvertFrom-Json
            $FactorialUsers_Full_raw += $response_converted #| Select-Object -ExpandProperty data
        }
        else{
            $executionMode = "multi"  
            Send-CmdbMessage -message "get fact employee multiple targets" -messageType Information
           
            foreach($dataType in $global:factorialApiUriEmployeeMapping)
            {
             
                    Send-CmdbMessage -message "get fact $($dataType.Name)" -messageType System
                    try{
                        $response_raw = Invoke-WebRequest -Uri "$($dataType.Uri)" -Method GET -Headers $headers -ErrorAction Stop  
                        $counter = 2
                        $setValue = $null
                        do{
                            $response_meta = $response_raw | Select-Object -ExpandProperty Content | ConvertFrom-Json | Select-Object -ExpandProperty meta 
                            $response_data = $response_raw | Select-Object -ExpandProperty Content | ConvertFrom-Json | Select-Object -ExpandProperty data 
    
                            $setValue = $setValue + $response_data
                        
                            if($response_meta.has_next_page -eq 'True')
                            {
                                $response_raw = Invoke-WebRequest -Uri "$($dataType.Uri)&after_id=$($response_meta.end_cursor)" -Method GET -Headers $headers -ErrorAction Stop  
                            }
                            else
                            {
                                Set-Variable -Name "factorialApiUriEmployeeMapping_$($dataType.Name)" -Value $setValue
                            }
                            $counter += 1
                        }while($response_meta.has_next_page -eq 'True')
                    }
                    catch{
                        Send-CmdbMessage -message "could not get factorial $($dataType.Name) - $($error[0].Exception.Message)" -messageType SystemError
                    }
            }
            $FactorialUsers_Full_raw = Get-Variable -Name "factorialApiUriEmployeeMapping_*" | Select-Object -ExpandProperty Value
        }
    }
 
    end {
        Send-CmdbMessage -message "convert $($uniqueUserIds.count) factorial users to PSCustomObject" -messageType Information 
        
        $uniqueUserIds = ($FactorialUsers_Full_raw.id | Sort-Object | Get-Unique)
        $outObj = @()
        $userCounter = 0
        foreach ($itemId in $uniqueUserIds)
        {
            $userCounter = $userCounter + 1
            Send-CmdbMessage -message "convert user $($userCounter)/$($uniqueUserIds.count) - $($item.full_name)" -mode CSV -messageType Information
            
            $item = $FactorialUsers_Full_raw | Where-Object {$_.id -eq $itemId} | Select-Object -First 1
            $tempObj = New-Object -TypeName psobject
            $ObjProp = ($item | Get-Member -MemberType NoteProperty).Name
            
            $tempObj | Add-Member -MemberType NoteProperty -Name 'id' -Value $item.id
            $tempObj | Add-Member -MemberType NoteProperty -Name 'active' -Value $item.active
            #non employee props
            
            
            if(!($global:FactorialcontractVersion | Where-Object {$_.employee_id -eq $($item.id)}))
            {
                $contracts = (Invoke-WebRequest -Uri "$($global:factorialApiUriBase)$($global:factorialApiUriContractVersion)?employee_ids[]=$($item.id)" -Method GET -Headers $headers).Content | ConvertFrom-Json | Select-Object -ExpandProperty data    
            }
            else{
                $contracts = ($global:FactorialcontractVersion | Where-Object {$_.employee_id -eq $($item.id)})
            }
            
            # job role
            if($contracts)
            {            
                $JobCatalogLevelId = $contracts | Sort-Object effective_on -Descending | Select-Object -First 1 -ExpandProperty job_catalog_level_id
                $JobLevel = ($global:FactorialjobCatalogLevel | Where-Object {$_.id -eq $($JobCatalogLevelId)})
                $tempObj | Add-Member -MemberType NoteProperty -Name 'starts_on' -Value ($contracts | Sort-Object effective_on -Descending | Select-Object -First 1 -ExpandProperty starts_on)
                $tempObj | Add-Member -MemberType NoteProperty -Name 'ends_on' -Value ($contracts | Sort-Object effective_on -Descending | Select-Object -First 1 -ExpandProperty ends_on)
            }
            if(@('__default__','Mid-Level') -contains $JobLevel.name)
            { $tempObj | Add-Member -MemberType NoteProperty -Name 'job_role' -Value $JobLevel.role_name }
            else
            { $tempObj | Add-Member -MemberType NoteProperty -Name 'job_role' -Value "$($JobLevel.name) $($JobLevel.role_name)" }
            
            #department
            $tempObj | Add-Member -MemberType NoteProperty -Name 'department' -Value ($global:FactorialTeams | Where-Object {$_.employee_ids -contains $item.id}).name
            
            foreach($prop in $ObjProp)
            {
               <# if ($prop -eq 'id'){
                    $tempObj | Add-Member -MemberType NoteProperty -Name 'id' -Value $item.$prop
                }#>
              
                if ($prop -eq 'last_name'){
                    $tempObj | Add-Member -MemberType NoteProperty -Name 'LastName' -Value $item.$prop
                }
                if ($prop -eq 'first_name'){
                    $tempObj | Add-Member -MemberType NoteProperty -Name 'FirstName' -Value $item.$prop
                }
                if ($prop -eq 'email'){
                    $tempObj | Add-Member -MemberType NoteProperty -Name 'Email' -Value $item.$global:factorialComparisonPropertyName
                }
                <#if ($prop -eq 'phone_number'){
                    $tempObj | Add-Member -MemberType NoteProperty -Name 'PhoneNumber' -Value $item.$prop
                }#>
                if ($prop -eq 'manager_id' -and ($item.$prop) -and $item.$prop -ne $null){
                    
                    if($executionMode -eq 'multi')
                    {
                        $inputvalue = $FactorialUsers_Full_raw.where{$_.id -eq $item.$prop}[0].email
                    }
                    else{
                        $inputvalue = (Get-FactorialEmployee -Employee_Id $item.$prop -factorialToken $factorialToken).email
                    }
                    #$tempObj | Add-Member -MemberType NoteProperty -Name 'manager_id' -Value $item.$prop
                    $tempObj | Add-Member -MemberType NoteProperty -Name 'manager_email' -Value $inputvalue
                    
                }
                if ($prop -eq 'legal_entity_id'){
                    $tempObj | Add-Member -MemberType NoteProperty -Name 'legal_entity_name' -Value ($global:FactorialLegalEntity | Where-Object {$_.id -eq $item.$prop }).legal_name
                }
                if ($prop -eq 'location_id'){
                    $locationObj = $global:FactorialLocations | Where-Object {$_.id -eq $item.$prop }
                    $tempObj | Add-Member -MemberType NoteProperty -Name 'country' -Value $locationObj.country
                    $tempObj | Add-Member -MemberType NoteProperty -Name 'state' -Value $locationObj.state
                    $tempObj | Add-Member -MemberType NoteProperty -Name 'city' -Value $locationObj.city
                    $tempObj | Add-Member -MemberType NoteProperty -Name 'postal_code' -Value $locationObj.postal_code
                    $tempObj | Add-Member -MemberType NoteProperty -Name 'address_line_1' -Value $locationObj.address_line_1
                    $tempObj | Add-Member -MemberType NoteProperty -Name 'address_line_2' -Value $locationObj.address_line_2
                }
                if ($prop -eq 'terminated_on'){
                    $tempObj | Add-Member -MemberType NoteProperty -Name 'terminatedOn' -Value $item.$prop
                    }
                if ($prop -eq 'is_terminating'){
                    $tempObj | Add-Member -MemberType NoteProperty -Name 'isTerminating' -Value $item.$prop
                    }  
            }
            $outObj += $tempObj
        }
        Write-Output $outObj
        Send-CmdbMessage -message "Finished loading factorial Employees - $($outObj.count) users found" -messageType Information
        
    }
}