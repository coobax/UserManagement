# load module functions
. $PSScriptRoot\Install-AcsHrAutomationServer.ps1
. $PSScriptRoot\Get-AcsHrFactorialToken.ps1
. $PSScriptRoot\Get-AcsHrCredential.ps1
. $PSScriptRoot\Send-AcsHrCmdbMessage.ps1
. $PSScriptRoot\Rename-AcsHrSpecialCharacters.ps1
. $PSScriptRoot\Get-AcsHrFactorialEmployee.ps1
. $PSScriptRoot\Write-AcsHrFactorial2Ad.ps1
. $PSScriptRoot\Compare-AcsHrFactorialEmployee.ps1
. $PSScriptRoot\Get-AcsHrRollenMatrix.ps1
. $PSScriptRoot\Get-AcsHrFactorialSideData.ps1
. $PSScriptRoot\runAutomatedTask.ps1
. $PSScriptRoot\Set-AcsHrAutomatedTask.ps1
. $PSScriptRoot\Get-AcsHrFactorialNewHire.ps1


# load module init
. $PSScriptRoot\init.ps1

$OnRemoveScript = {
    # perform cleanup
    $global:allAzAdGroups = $Null
}
$ExecutionContext.SessionState.Module.OnRemove += $OnRemoveScript
<#
$registerEngineEventSplat = @{
    SourceIdentifier = ([System.Management.Automation.PSEngineEvent]::Exiting)
    Action = $OnRemoveScript
}
Register-EngineEvent @registerEngineEventSplat#>