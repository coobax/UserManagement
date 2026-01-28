function Get-FactorialSideData {
<#
    .SYNOPSIS
    loads factorial Side Data
 
    .DESCRIPTION
    loads legal_entities, locations and jobcatalog 
 
    .EXAMPLE
    Get-FactorialSideData -factorialToken $token
    

    #>
 
    [CmdletBinding()]
    param (
        # token for factorial API (Get-AcsFactorialToken)
        [Parameter(Mandatory=$true)]
        [PSCustomObject]$factorialToken,
        [Parameter(Mandatory=$false)]
        [switch]$Force
    )
 
    begin {
        $FactorialData_Full_raw = @()

        $counter = 1
        $headers=@{}
        $headers.Add("accept", "application/json")
        $headers.Add("authorization", "Bearer $($factorialToken.access_token)")
    }
 
    process {
    #get json objects from factorial
        foreach($dataType in $global:factorialSideDataMapping)
        {
             
             If(!(Get-Variable -Scope global -Name "Factorial$($dataType.Name)" -ErrorAction SilentlyContinue) -or $Force) {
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
                            $response_raw = Invoke-WebRequest -Uri "$($dataType.Uri)?after_id=$($response_meta.end_cursor)" -Method GET -Headers $headers -ErrorAction Stop  
                        }
                        else
                        {
                            Set-Variable -Scope global -Name "Factorial$($dataType.Name)" -Value $setValue
                        }
                        $counter += 1
                    }while($response_meta.has_next_page -eq 'True')
                }
                catch{
                    Send-CmdbMessage -message "could not get factorial $($dataType.Name) - $($error[0].Exception.Message)" -messageType SystemError
                }
            }
            else {
                Send-CmdbMessage -message "Factorial$($dataType.Name) already loaded" -mode CSV -messageType System
            }
        }
        
    }
 
    end {
        Send-CmdbMessage -message "Finished loading SideData" -messageType System 
    }
}