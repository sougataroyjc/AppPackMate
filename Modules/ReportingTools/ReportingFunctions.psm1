# ReportingFunctions.psm1 - Functions for generating reports and interacting with the UI

function Append-Output {
    param(
        [string]$Text,
        [System.Windows.Controls.TextBox]$OutputBox,
        [string]$LogFile
    )
    if ($OutputBox -ne $null) {
        $OutputBox.Dispatcher.Invoke([Windows.Threading.DispatcherPriority]::Background, [action] {
            $timestamp = Get-Date -Format "HH:mm:ss"
            $OutputBox.AppendText("[$timestamp] $Text`n")
            $OutputBox.ScrollToEnd()
        }) | Out-Null
    }
    if ($LogFile) {
        $timestamp = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
        Add-Content -Path $LogFile -Value "[$timestamp] $Text"
    }
}

function Get-VersionReport {
    param(
        [string]$JsonPath,
        [System.Windows.Controls.TextBox]$OutputBox,
        [ref]$AttentionApps,
        [ref]$CancelFlag,
        [System.Windows.Controls.ProgressBar]$ProgressBar,
        [string]$LogFile,
        [scriptblock]$OnComplete
    )
    
    if (-not (Test-Path $JsonPath)) {
        Append-Output "JSON file not found at: $JsonPath" $OutputBox $LogFile
        return
    }
    
    $softwareList = Get-Content $JsonPath | ConvertFrom-Json
    $total = $softwareList.Count
    $index = 0
    
    Append-Output "Starting version report generation..." $OutputBox $LogFile
    Append-Output "Checking $total applications..." $OutputBox $LogFile
    
    foreach ($software in $softwareList) {
        if ($CancelFlag.Value) {
            Append-Output "Operation cancelled by user." $OutputBox $LogFile
            break
        }
        
        $index++
        $percentComplete = [math]::Round(($index / $total) * 100)
        if ($ProgressBar -ne $null) {
            $ProgressBar.Dispatcher.Invoke([action]{ $ProgressBar.Value = $percentComplete })
        }
        
        $name = $software.SoftwareName
        $primaryVersion = $software.PrimaryVersion
        $wingetID = $software.WingetID
        $appOwner = if ($software.AppOwner) { $software.AppOwner } else { "" }
        
        Append-Output "  Checking: $name ($wingetID) - Owner: $appOwner" $OutputBox $LogFile
        
        Append-Output "[$index/$total] Checking: $name" $OutputBox $LogFile
        
        try {
            $output = winget show --id $wingetID --exact 2>&1
            # FIX: Corrected syntax - added opening backtick
            $versionLine = ($output -split "`r?`n") | Where-Object { $_ -match "^Version\s*:" }
            
            if ($versionLine) {
                $latestVersion = ($versionLine -split ":\s*", 2)[1].Trim()
            } else {
                $latestVersion = "Unknown"
            }
        } catch {
            $latestVersion = "Unknown"
            Append-Output "   Failed to retrieve version for $name" $OutputBox $LogFile
        }
        
        $needsAttention = $false
        
        # Improved version comparison logic
        if ($latestVersion -ne "Unknown" -and $primaryVersion) {
            try {
                $v1 = [version]$latestVersion
                $v2 = [version]$primaryVersion
                
                if ($v1 -gt $v2) {
                    $needsAttention = $true
                }
            } catch {
                # If version parsing fails, try string comparison as fallback
                Append-Output "   Version comparison failed for $name (Latest: $latestVersion, Current: $primaryVersion)" $OutputBox $LogFile
                
                # Only mark as needing attention if versions are clearly different strings
                if ($latestVersion -ne $primaryVersion) {
                    $needsAttention = $true
                }
            }
        }
        
        if ($needsAttention) {
            Append-Output "   Update available: $primaryVersion → $latestVersion" $OutputBox $LogFile
            
            # Add to ObservableCollection (thread-safe)
            $AttentionApps.Value.Add([PSCustomObject] @{
                Name = $name
                WingetID = $wingetID
                PrimaryVersion = $primaryVersion
                LatestVersion = $latestVersion
                AppOwner = $appOwner
            }) | Out-Null
        } else {
            Append-Output "   Up to date ($primaryVersion)" $OutputBox $LogFile
        }
    }
    
    if ($ProgressBar -ne $null) {
        $ProgressBar.Dispatcher.Invoke([action]{ $ProgressBar.Value = 0 })
    }
    
    $attentionCount = $AttentionApps.Value.Count
    Append-Output "----------------------------------------" $OutputBox $LogFile
    Append-Output "Scan completed: $attentionCount application(s) need attention" $OutputBox $LogFile
    
    if ($OnComplete) {
        & $OnComplete
    }
}

Export-ModuleMember -Function Append-Output, Get-VersionReport