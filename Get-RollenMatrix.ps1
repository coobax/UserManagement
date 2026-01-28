function Get-RollenMatrix {
<#
    .SYNOPSIS
    loads RollenMatrix.xlsx
 
    .DESCRIPTION
    variables are loaded in init $global:RollenMatrix*
 
    .EXAMPLE
    Get-RollenMatrix
    Get-RollenMatrix -prepSourceGroups

    .NOTES
    Author: 
    Date: July 2025
    #>
 
    [CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'Medium')]
    param (
        [Parameter(mandatory = $false)]
        [switch]$prepSourceGroups
    )
 
    begin {
        Send-CmdbMessage -messageType System -message "start $($MyInvocation.MyCommand.Name)"

        #prepare AD and AzAD information
        $allAdGroup = Get-ADGroup -Filter * -Properties Description
        $allEntraIdGroup = Get-AzAdGroup
        If(!$allAdGroup) {
            Send-CmdbMessage -message "could not load ad groups" -messageType SystemError
        }
        If(!$allEntraIdGroup) {
            Send-CmdbMessage -message "could not load entra id groups" -messageType SystemError
        }
    }
 
    process {
        #request access token
        $body = @{
            grant_type    = "client_credentials"
            client_id     = $global:RollenMatrixAppRegClientId
            client_secret = $global:RollenMatrixAppRegClientSecret
            scope         = "https://graph.microsoft.com/.default"
        }
 
        $tokenResponse = Invoke-RestMethod -Method Post -Uri "https://login.microsoftonline.com/$global:AzAdTentantId/oauth2/v2.0/token" -Body $body
        $accessToken = $tokenResponse.access_token
        
        #request data and convert to csv
        if($accessToken)
        {
            $headers = @{
                Authorization = "Bearer $accessToken"
            }
            
            $fileUrl = "https://graph.microsoft.com/v1.0/drives/$global:RollenMatrixDriveId/root:/HR%20Masterdata:/children" 
            $response = Invoke-RestMethod -Uri $fileUrl -Headers $headers 
            $SharePointFile = $response.value.where{$_.Name -eq $global:RollenMatrixSourceFileName}
            $downloadFileUrl = $SharePointFile.'@microsoft.graph.downloadUrl'
            
            
            Remove-Item $global:RollenMatrixLocalFilePathName -Force -ErrorAction SilentlyContinue
            $response = Invoke-RestMethod -Uri $downloadFileUrl -Headers $headers -OutFile $global:RollenMatrixLocalFilePathName
            $data = Import-Excel $global:RollenMatrixLocalFilePathName -Raw
            $data_user_excl = Import-Excel $global:RollenMatrixLocalFilePathName -WorksheetName 'user_exclusions' -Raw
            $data_sourceGroups = Import-Excel $global:RollenMatrixLocalFilePathName -WorksheetName 'sourceGroups' -Raw
        }

        #process data, add members and associated values
        If($data)
        {
            #$data | Add-Member -MemberType NoteProperty -Name origin -Value "notFound"
            #$data | Add-Member -MemberType NoteProperty -Name GroupId -Value $null
            $data | Add-Member -MemberType NoteProperty -Name objDistinguishedName -Value $null
            $data | Add-Member -MemberType NoteProperty -Name objDisplayName -Value $null
            $data | Add-Member -MemberType NoteProperty -Name EntraMember -Value $null

            <#foreach($line in $data){
                if(($data | Where-Object {$_.GroupName -eq $line.GroupName -and $_.GroupId -eq $line.GroupId}).GroupName -ne $null){
                ($data | Where-Object {$_.GroupName -eq $line.GroupName -and $_.GroupId -eq $line.GroupId}).GroupName = $line.GroupName.trim()}
                if(($data | Where-Object {$_.GroupName -eq $line.GroupName -and $_.GroupId -eq $line.GroupId}).GroupId -ne $null ) {
                ($data | Where-Object {$_.GroupName -eq $line.GroupName -and $_.GroupId -eq $line.GroupId}).GroupId = $line.GroupId.trim()}
            }#>


            foreach($line in $data)
            {
                $AdHit = $allAdGroup | Where-Object {$_.Name -eq $line.GroupName -or $_.Name -eq $line.GroupId}
                $EntraHit = $allEntraIdGroup | Where-Object {$_.DisplayName -eq $line.GroupName -or $_.DisplayName -eq $line.GroupId}
                if($AdHit)
                {
                    ($data |Where-Object {$_.GroupName -eq $line.GroupName -and $_.GroupId -eq $line.GroupId}).origin = "ad"
                    ($data |Where-Object {$_.GroupName -eq $line.GroupName -and $_.GroupId -eq $line.GroupId}).GroupId = $AdHit.SID.Value
                    ($data |Where-Object {$_.GroupName -eq $line.GroupName -and $_.GroupId -eq $line.GroupId}).objDistinguishedName = $AdHit.DistinguishedName
                }
                elseif($EntraHit)
                {
                    if($EntraHit.GroupType -contains "DynamicMembership")
                    {($data |Where-Object {$_.GroupName -eq $line.GroupName -and $_.GroupId -eq $line.GroupId}).origin = "entraDynamicGroup"}
                    elseif($EntraHit.MailEnabled -eq $true -and !$EntraHit.GroupType)
                    {
                        ($data |Where-Object {$_.GroupName -eq $line.GroupName -and $_.GroupId -eq $line.GroupId}).origin = "entraDistributionGroup"
                    }
                    elseif($EntraHit.MailEnabled -eq $true -and $EntraHit.GroupType -contains 'Unified')
                    {
                        ($data |Where-Object {$_.GroupName -eq $line.GroupName -and $_.GroupId -eq $line.GroupId}).origin = "entraGroupMailBox"
                    }
                    else
                    {
                        ($data |Where-Object {$_.GroupName -eq $line.GroupName -and $_.GroupId -eq $line.GroupId}).origin = "entra"
                    }
                    ($data |Where-Object {$_.GroupName -eq $line.GroupName -and $_.GroupId -eq $line.GroupId}).GroupId = $EntraHit.Id
                    ($data |Where-Object {$_.GroupName -eq $line.GroupName -and $_.GroupId -eq $line.GroupId}).objDisplayName = $EntraHit.DisplayName
                    ($data |Where-Object {$_.GroupName -eq $line.GroupName -and $_.GroupId -eq $line.GroupId}).EntraMember = (Get-AzADGroupMember -GroupObjectId $EntraHit.Id).UserPrincipalName
                }
            }

            #get sourceGroups for RollenMatrix
            if($prepSourceGroups){
                $oldGroups = $data_sourceGroups | Where-Object { -not [string]::IsNullOrWhiteSpace($_.groupName) }
                #clear existing 'sourceGroups' table
                if($data_sourceGroups){
                    try{
                        $pkg = Open-ExcelPackage -Path $global:RollenMatrixLocalFilePathName
                        $ws  = $pkg.Workbook.Worksheets['sourceGroups']          ; if (-not $ws)  { throw "Worksheet 'sourceGroups' nicht gefunden." }
                        $tbl = $ws.Tables['sourceGroups']                        ; if (-not $tbl) { throw "Tabelle 'sourceGroups' nicht gefunden." }
                            $ws.Cells[($tbl.Address.Start.Row + 1), $tbl.Address.Start.Column, $tbl.Address.End.Row, $tbl.Address.End.Column].Value = $null
                    }
                    catch{
                        Send-CmdbMessage -messageType SystemError -message "skipped clearing sourceGroups: $($_.Exception.Message)"    
                    }
                    finally {if ($pkg){Close-ExcelPackage -ExcelPackage $pkg -SaveAs $global:RollenMatrixLocalFilePathName}}
                }
                #prepare objects with updated group list
                $groupList = @(
                  $allAdGroup | Select-Object `
                    @{n='UID';e={'init'}},
                    @{n='origin';e={'AD'}},
                    @{n='groupname';e={$_.Name}},
                    @{n='description';e={$_.Description}},
                    @{n='GroupId';e={[string]$_.SID.Value}} 
                  $allEntraIdGroup | Select-Object `
                    @{n='UID';e={'init'}},
                    @{n='groupname';e={$_.DisplayName}},
                    @{n='description';e={$_.Description}},
                    @{n='GroupId';e={$_.Id}},
                    @{n='origin';e={ if ($_.MailEnabled -eq $true -and $_.GroupTypes -contains 'Unified') {'entraGroupMailBox'}
                                    elseif ($_.SecurityEnabled) {'entraSecurity'}
                                    elseif ($_.MailEnabled -eq $true -and -not $_.SecurityEnabled -and -not $_.GroupTypes) {'entraDistributionGroup'}
                                    elseif ($_.GroupTypes -contains 'DynamicMembership') {'entraDynamicGroup'}
                                    else {'entra'} 
                                   }}
                )
                # Create ID`s for $groupList
                $i = 0
                foreach ($line in $groupList){
                    $i = $i + 1
                    $line.UID = $i   
                }
                # separate sorting for proper value allocation
                $lstGroupName    = $groupList  | Sort-Object groupname | Select-Object -ExpandProperty groupname
                $lstOrigin       = $groupList  | Sort-Object groupname | Select-Object -ExpandProperty origin
                $lstGroupId = $groupList  | Sort-Object groupname | Select-Object -ExpandProperty GroupId
                $lstDescription  = $groupList  | Sort-Object groupname | ForEach-Object { if ($_.Description -eq $null) { '' } else { $_.Description } }
               
                $getTable = [pscustomobject]@{
                    ID = $groupList.UID
                    groupName = $lstGroupName
                    origin = $lstOrigin
                    GroupId = $lstGroupId
                    description = $lstDescription
                }
                # export each line separately
                $getTable.ID            | Export-Excel -Path $global:RollenMatrixLocalFilePathName -WorksheetName 'sourceGroups' -StartColumn 1 -StartRow 2 -Autosize 
                $getTable.groupName     | Export-Excel -Path $global:RollenMatrixLocalFilePathName -WorksheetName 'sourceGroups' -StartColumn 2 -StartRow 2 -Autosize 
                $getTable.origin        | Export-Excel -Path $global:RollenMatrixLocalFilePathName -WorksheetName 'sourceGroups' -StartColumn 3 -StartRow 2 -Autosize 
                $getTable.GroupId       | Export-Excel -Path $global:RollenMatrixLocalFilePathName -WorksheetName 'sourceGroups' -StartColumn 4 -StartRow 2 -Autosize 
                $getTable.description   | Export-Excel -Path $global:RollenMatrixLocalFilePathName -WorksheetName 'sourceGroups' -StartColumn 5 -StartRow 2 -Autosize -HideSheet 'sourceGroups'

                Send-CmdbMessage -messageType Information -message "sourceGroups updated and exported"

                # check 'Rollenmatrix' for deleted AD/EntraID-Groupname entries
                if($oldGroups.count -ne $getTable.ID.Count){
                    try{
                        $pkg = Open-ExcelPackage -Path $global:RollenMatrixLocalFilePathName
                        $ws  = $pkg.Workbook.Worksheets['Rollenmatrix']                          ; if (-not $ws)  { throw "Worksheet 'Rollenmatrix' nicht gefunden." }
                        $tbl = $ws.Tables['Rollenmatrix']                                        ; if (-not $tbl) { throw "Tabelle 'Rollenmatrix' nicht gefunden." }
                        $colRange = $ws.Cells[($tbl.Address.Start.Row + 1), 2, $tbl.Address.End.Row, 2]
                        foreach ($cell in $colRange) {
                            $name = $cell.Text.Trim()
                            if ($name -and -not ($lstGroupName -contains $name)) {
                                $cell.Value = $null
                                Send-CmdbMessage -messageType Information -message "old AD/EntraID-Group in Cell $cell cleared"
                            }
                        }    
                    }
                    catch{
                        Send-CmdbMessage -messageType SystemError -message "skipped checking Column 2 'GroupName' for invalid Groupnames: $($_.Exception.Message)"    
                    }
                    finally {if ($pkg){Close-ExcelPackage -ExcelPackage $pkg -SaveAs $global:RollenMatrixLocalFilePathName}}
                }
                
                $uploadFileUrl = "https://graph.microsoft.com/v1.0/drives/$($global:RollenMatrixDriveId)/items/$($SharePointFile.id)/content?@microsoft.graph.conflictBehavior=replace"
                $responseUpload = Invoke-RestMethod -Uri $uploadFileUrl -Headers $headers -Method PUT -InFile $global:RollenMatrixLocalFilePathName     
            }   
        }
    }
 
    end {
        <#if($data)
        {
            Write-Output $data
        }
       if($data_user_excl)
        {
            Write-Output $data_user_excl
        }#>
        Write-Output $data, $data_user_excl, $data_sourceGroups
    }
}

