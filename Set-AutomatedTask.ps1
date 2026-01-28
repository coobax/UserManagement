function Set-AutomatedTask {
<#
    .SYNOPSIS
    creates new task or sets task settings back to defaults
 
    .DESCRIPTION
    Ensures the Automation Task is live and running
 
    .EXAMPLE
    Set-AutomatedTask

    .NOTES
    Author: 
    Date: July 2025
    #>
 
    [CmdletBinding()]
    param (
    )
 
    begin {
        $task = Get-ScheduledTask | Where-Object TaskName -eq $global:AutoTaskName -ErrorAction SilentlyContinue
        $action = New-ScheduledTaskAction -Execute $global:AutoTaskAction
        $trigger1 = New-ScheduledTaskTrigger -Daily -DaysInterval 1 -At $global:AutoTaskTrigger
        $trigger2 = New-ScheduledTaskTrigger -Once -At $global:AutoTaskTrigger -RepetitionInterval (New-TimeSpan -Hours 12)
        $trigger1.Repetition = $trigger2.Repetition
        $principal = New-ScheduledTaskPrincipal -Id $global:AutoTaskPrncplId -UserId $global:AutoTaskPrincipal -RunLevel $global:AutoTaskRunLvl -LogonType S4U
        $settings = New-ScheduledTaskSettingsSet -RunOnlyIfNetworkAvailable -NetworkName $global:AutoTaskNetwork -NetworkId $global:AutoTaskNetworkId -Priority $global:AutoTaskPrio -ExecutionTimeLimit $global:AutoTaskExecTimeLimit -Disable
    }
 
    process {
        #create new task if no task is found
        if(!$task){
            Send-CmdbMessage -messageType Information -message "AutomatedTask '$global:AutoTaskName' not found, creating new Automated Task"
            $task = New-ScheduledTask -Action $action -Principal $principal -Trigger $trigger1 -Settings $settings -Description 'Automated AD and EntraID updating'
            Register-ScheduledTask -TaskName $global:AutoTaskName -InputObject $task
            Send-CmdbMessage -messageType Information -message "New AutomatedTask '$global:AutoTaskName' created"
        }
        else{
            #compare task settings with set defaults
            Send-CmdbMessage -messageType Information -message "checking AutomatedTask 'HrMasterData' for changes"
            if($task.Settings.NetworkSettings.Id -ne $settings.NetworkSettings.Id){
                Set-ScheduledTask -TaskName $global:AutoTaskName -Settings $settings
                Send-CmdbMessage -messageType Information -message "set Settings back to -RunOnlyIfNetworkAvailable -NetworkName $global:AutoTaskNetwork -NetworkId $global:AutoTaskNetworkId -Priority $global:AutoTaskPrio -ExecutionTimeLimit $global:AutoTaskExecTimeLimit"
            }
            elseif($task.Settings.RunOnlyIfNetworkAvailable -ne $settings.RunOnlyIfNetworkAvailable){
                Set-ScheduledTask -TaskName $global:AutoTaskName -Settings $settings
                Send-CmdbMessage -messageType Information -message "set Settings back to -RunOnlyIfNetworkAvailable -NetworkName $global:AutoTaskNetwork -NetworkId $global:AutoTaskNetworkId -Priority $global:AutoTaskPrio -ExecutionTimeLimit $global:AutoTaskExecTimeLimit"
            }
            elseif($task.Settings.NetworkSettings.Name -ne $settings.NetworkSettings.Name){
                Set-ScheduledTask -TaskName $global:AutoTaskName -Settings $settings
                Send-CmdbMessage -messageType Information -message "set Settings back to -RunOnlyIfNetworkAvailable -NetworkName $global:AutoTaskNetwork -NetworkId $global:AutoTaskNetworkId -Priority $global:AutoTaskPrio -ExecutionTimeLimit $global:AutoTaskExecTimeLimit"
            }
            elseif($task.Settings.Priority -ne $settings.Priority){
                Set-ScheduledTask -TaskName $global:AutoTaskName -Settings $settings
                Send-CmdbMessage -messageType Information -message "set Settings back to -RunOnlyIfNetworkAvailable -NetworkName $global:AutoTaskNetwork -NetworkId $global:AutoTaskNetworkId -Priority $global:AutoTaskPrio -ExecutionTimeLimit $global:AutoTaskExecTimeLimit"
            }
            elseif($task.Settings.ExecutionTimeLimit -ne $settings.ExecutionTimeLimit){
                Set-ScheduledTask -TaskName $global:AutoTaskName -Settings $settings
                Send-CmdbMessage -messageType Information -message "set Settings back to -RunOnlyIfNetworkAvailable -NetworkName $global:AutoTaskNetwork -NetworkId $global:AutoTaskNetworkId -Priority $global:AutoTaskPrio -ExecutionTimeLimit $global:AutoTaskExecTimeLimit"
            }

            if($task.Actions.Execute -ne $action.Execute){
                Set-ScheduledTask -TaskName $global:AutoTaskName -Action $action
                Send-CmdbMessage -messageType Information -message "set Actions.Execute back to $($action.Execute)"
            }

            if($task.Triggers.Enabled -ne $trigger1.Enabled){
                Set-ScheduledTask -TaskName $global:AutoTaskName -Trigger $trigger1
                Send-CmdbMessage -messageType Information -message "set Triggers back to -Daily -DaysInterval 1 -At $global:AutoTaskTrigger -RepetitionInterval (New-TimeSpan -Hours 12)"
            }
            elseif($task.Triggers.Repetition.Interval -ne $trigger1.Repetition.Interval){
                Set-ScheduledTask -TaskName $global:AutoTaskName -Trigger $trigger1
                Send-CmdbMessage -messageType Information -message "set Triggers back to -Daily -DaysInterval 1 -At $global:AutoTaskTrigger -RepetitionInterval (New-TimeSpan -Hours 12)"
            }
            elseif($task.Triggers.DaysInterval -ne $trigger1.DaysInterval){
                Set-ScheduledTask -TaskName $global:AutoTaskName -Trigger $trigger1
                Send-CmdbMessage -messageType Information -message "set Triggers back to -Daily -DaysInterval 1 -At $global:AutoTaskTrigger -RepetitionInterval (New-TimeSpan -Hours 12)"
            }

            if($task.Principal.Id -ne $principal.Id){
                Set-ScheduledTask -TaskName $global:AutoTaskName -Principal $principal
                Send-CmdbMessage -messageType Information -message "set Principal back to -Id $global:AutoTaskPrncplId -UserId $global:AutoTaskPrincipal -RunLevel $global:AutoTaskRunLvl -LogonType S4U"
            }
            elseif($task.Principal.RunLevel -ne $principal.RunLevel){
                Set-ScheduledTask -TaskName $global:AutoTaskName -Principal $principal
                Send-CmdbMessage -messageType Information -message "set Principal back to -Id $global:AutoTaskPrncplId -UserId $global:AutoTaskPrincipal -RunLevel $global:AutoTaskRunLvl -LogonType S4U"
            }
            elseif($task.Principal.UserId -ne $principal.UserId){
                Set-ScheduledTask -TaskName $global:AutoTaskName -Principal $principal
                Send-CmdbMessage -messageType Information -message "set Principal back to -Id $global:AutoTaskPrncplId -UserId $global:AutoTaskPrincipal -RunLevel $global:AutoTaskRunLvl -LogonType S4U"
            }
        }
    }
 
    end {
        Write-Output $task, $task.Actions, $task.Principal, $task.Settings, $task.Triggers | fl
        
        Write-Host -ForegroundColor Magenta "Finished checking AutomatedTask"
    }
}
