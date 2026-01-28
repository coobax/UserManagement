#Requires -RunAsAdministrator
function Install-AutomationServer {
    <#
        .SYNOPSIS
        Installation function for Automation Server.
     
        .DESCRIPTION
        Coming Soon
     
        .EXAMPLE
        Invoke-AdvancedTask -InputObject "Test" -Path "C:\Temp" -Force
        #>
     
    [CmdletBinding()]
    param (
            
    )
     
    begin {
        Send-CmdbMessage -messageType System -message "start $($MyInvocation.MyCommand.Name)"
    }
     
    process {
        #region chocolatey load
        if (!(Get-Command choco -ErrorAction SilentlyContinue)) {
            #set netsecurity
            Write-Verbose "Install TLS 1.2"
            [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
     
            #install NuGet
            Write-Verbose "Install NuGet"
            Install-PackageProvider -Name NuGet -Verbose -Force
     
            #install Chocolatey
            Write-Verbose "Install Chocolatey"
            Set-ExecutionPolicy Unrestricted -Scope Process -Force
            [System.Net.ServicePointManager]::SecurityProtocol = [System.Net.ServicePointManager]::SecurityProtocol -bor 3072
            Invoke-Expression ((New-Object System.Net.WebClient).DownloadString('https://community.chocolatey.org/install.ps1'))
                
        }
    
        if ((Get-Command choco -ErrorAction SilentlyContinue)) {
            $installedPackages = choco list
            $packages = @("git.install", "pwsh")
            foreach ($package in $packages) {
                if ($installedPackages -like "*$package*") {
                    Send-CmdbMessage -messageType System -message "choco package '$package' already installed"
                }
                else {
                    Write-Verbose "Install Choco Package $package"
                    if ($package -eq 'git.install') {
                        choco install $package -y --acceptlicense --force --params "/NoAutoCrlf"
                    }
                    else {
                        choco install $package -y --acceptlicense --force
                    }
                }
            }
                
        }
        #endregion
    
    
        #region install module       
        foreach ($moduleName in $Global:PsModules) {
            if (((Get-Module -ListAvailable $moduleName) -eq $null) -or ($moduleName -eq "Az" -and (!(Get-Module -ListAvailable "Az.Accounts")))){
                Send-CmdbMessage -messageType System -message "install module $moduleName"
                Install-Module -Name $moduleName -Scope AllUsers
            }
            else {
                Write-Verbose "module $moduleName already installed"
            }
        }
        #endregion

        #region install windows features
        foreach($feature in $global:ServerFeature)
        {
            if((Get-WindowsFeature $feature).Installed -eq $false)
            {
                Send-CmdbMessage -messageType System -message "install feature $feature"
                Install-WindowsFeature $feature -Verbose
            }
        }
        #endregion
    
        #region work on envVar
        if ($global:moduleEnvVar -eq $false) {
            $current = [Environment]::GetEnvironmentVariable("PSModulePath", [EnvironmentVariableTarget]::Machine)
            $modulePath = (Get-Item $PSScriptRoot).Parent.FullName
            if (-not ($current -split ';' | ForEach-Object { $_.Trim() } | Where-Object { $_ -eq $modulePath })) {
                $newValue = "$current;$modulePath"
                [Environment]::SetEnvironmentVariable("PSModulePath", $newValue, [EnvironmentVariableTarget]::Machine)
                Write-Verbose "Path '$modulePath' added to system PSModulePath."
            }
            else {
                Write-Verbose "Path '$modulePath' already exists in PSModulePath."
            }
        }
        else {
            Write-Verbose "Path '$modulePath' already exists in PSModulePath."
        }
        #endregion
    }
    end {
           
    }
}
    
    