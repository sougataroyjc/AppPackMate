# IntuneRationalization.psm1 - Intune CSV Data Rationalization Module

function Write-IntuneLog {
    param ([string]$Message)
    $logFile = Join-Path $PSScriptRoot "..\..\Logs\IntuneRationalization.log"
    $timestamp = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
    "$timestamp - $Message" | Out-File -FilePath $logFile -Append -Encoding utf8
}

function Import-IntuneCSV {
    param(
        [Parameter(Mandatory=$true)]
        [string]$CSVPath,
        
        [System.Windows.Controls.TextBox]$OutputBox,
        [string]$LogFile
    )
    
    Write-IntuneLog "Starting Intune CSV import from: $CSVPath"
    
    if (-not (Test-Path $CSVPath)) {
        Write-IntuneLog "ERROR: CSV file not found at $CSVPath"
        throw "CSV file not found"
    }
    
    # Get file size
    $fileInfo = Get-Item $CSVPath
    $fileSizeMB = [math]::Round($fileInfo.Length / 1MB, 2)
    
    Write-IntuneLog "File size: $fileSizeMB MB"
    
    if ($OutputBox) {
        Append-Output -Text "Loading Intune CSV file ($fileSizeMB MB)..." -OutputBox $OutputBox -LogFile $LogFile
    }
    
    try {
        # Import CSV with progress indication
        $csvData = Import-Csv -Path $CSVPath -Encoding UTF8
        
        $totalRecords = $csvData.Count
        Write-IntuneLog "Total records imported: $totalRecords"
        
        if ($OutputBox) {
            Append-Output -Text "Loaded $totalRecords records from Intune" -OutputBox $OutputBox -LogFile $LogFile
        }
        
        return $csvData
    }
    catch {
        Write-IntuneLog "ERROR importing CSV: $_"
        throw "Failed to import CSV: $_"
    }
}

function Get-WindowsApplications {
    param(
        [Parameter(Mandatory=$true)]
        $IntuneData,
        
        [System.Windows.Controls.TextBox]$OutputBox,
        [string]$LogFile
    )
    
    Write-IntuneLog "Filtering Windows applications..."
    
    if ($OutputBox) {
        Append-Output -Text "Filtering Windows platform applications..." -OutputBox $OutputBox -LogFile $LogFile
    }
    
    # Filter for Windows platform only
    $windowsApps = $IntuneData | Where-Object { 
        $_.Platform -like "*Windows*" -or 
        $_.Platform -eq "Windows" -or
        $_.OSVersion -like "*Windows*"
    }
    
    Write-IntuneLog "Windows applications found: $($windowsApps.Count)"
    
    if ($OutputBox) {
        Append-Output -Text "Found $($windowsApps.Count) Windows application entries" -OutputBox $OutputBox -LogFile $LogFile
    }
    
    return $windowsApps
}

function Get-ApplicationRationalization {
    param(
        [Parameter(Mandatory=$true)]
        $WindowsApps,
        
        [System.Windows.Controls.TextBox]$OutputBox,
        [string]$LogFile
    )
    
    Write-IntuneLog "Starting application rationalization..."
    
    if ($OutputBox) {
        Append-Output -Text "Rationalizing application versions..." -OutputBox $OutputBox -LogFile $LogFile
    }
    
    # Group by ApplicationName
    $groupedByName = $WindowsApps | Group-Object -Property ApplicationName
    
    $rationalizationResult = @()
    $processedCount = 0
    
    foreach ($appGroup in $groupedByName) {
        $processedCount++
        
        # Progress indication every 100 apps
        if ($processedCount % 100 -eq 0 -and $OutputBox) {
            Append-Output -Text "Processed $processedCount of $($groupedByName.Count) applications..." -OutputBox $OutputBox -LogFile $LogFile
        }
        
        $appName = $appGroup.Name
        
        # Skip if app name is empty or null
        if ([string]::IsNullOrWhiteSpace($appName)) {
            continue
        }
        
        # Group by ApplicationVersion within this app
        $versionGroups = $appGroup.Group | Group-Object -Property ApplicationVersion
        
        # Count total devices with this app
        $totalDevices = ($appGroup.Group | Select-Object -Property DeviceID -Unique).Count
        
        # Create version breakdown
        $versionBreakdown = @()
        
        foreach ($versionGroup in $versionGroups) {
            $version = $versionGroup.Name
            $deviceCount = ($versionGroup.Group | Select-Object -Property DeviceID -Unique).Count
            
            # Calculate percentage
            $percentage = if ($totalDevices -gt 0) { 
                [math]::Round(($deviceCount / $totalDevices) * 100, 2) 
            } else { 
                0 
            }
            
            $versionBreakdown += [PSCustomObject]@{
                Version = if ([string]::IsNullOrWhiteSpace($version)) { "Unknown" } else { $version }
                DeviceCount = $deviceCount
                Percentage = $percentage
            }
        }
        
        # Sort versions by device count (highest first)
        $versionBreakdown = $versionBreakdown | Sort-Object -Property DeviceCount -Descending
        
        # Determine most common version
        $mostCommonVersion = $versionBreakdown | Select-Object -First 1
        
        # Create rationalization entry
        $rationalizationResult += [PSCustomObject]@{
            ApplicationName = $appName
            TotalDevices = $totalDevices
            UniqueVersions = $versionGroups.Count
            MostCommonVersion = $mostCommonVersion.Version
            MostCommonCount = $mostCommonVersion.DeviceCount
            MostCommonPercentage = $mostCommonVersion.Percentage
            VersionBreakdown = $versionBreakdown
            NeedsAttention = ($versionGroups.Count -gt 3)  # Flag if more than 3 versions
        }
    }
    
    # Sort by total devices (most deployed first)
    $rationalizationResult = $rationalizationResult | Sort-Object -Property TotalDevices -Descending
    
    Write-IntuneLog "Rationalization complete. Total applications: $($rationalizationResult.Count)"
    
    if ($OutputBox) {
        Append-Output -Text "Rationalization complete: $($rationalizationResult.Count) unique applications found" -OutputBox $OutputBox -LogFile $LogFile
    }
    
    return $rationalizationResult
}

function Export-RationalizationReport {
    param(
        [Parameter(Mandatory=$true)]
        $RationalizationData,
        
        [Parameter(Mandatory=$true)]
        [string]$ExportPath,
        
        [System.Windows.Controls.TextBox]$OutputBox,
        [string]$LogFile
    )
    
    Write-IntuneLog "Exporting rationalization report to: $ExportPath"
    
    if ($OutputBox) {
        Append-Output -Text "Exporting rationalization report..." -OutputBox $OutputBox -LogFile $LogFile
    }
    
    try {
        # Create detailed report
        $reportLines = @()
        $reportLines += "Intune Application Rationalization Report"
        $reportLines += "Generated: $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')"
        $reportLines += "="*80
        $reportLines += ""
        
        foreach ($app in $RationalizationData) {
            $reportLines += "Application: $($app.ApplicationName)"
            $reportLines += "  Total Devices: $($app.TotalDevices)"
            $reportLines += "  Unique Versions: $($app.UniqueVersions)"
            $reportLines += "  Most Common: $($app.MostCommonVersion) ($($app.MostCommonCount) devices, $($app.MostCommonPercentage)%)"
            $reportLines += ""
            $reportLines += "  Version Breakdown:"
            
            foreach ($version in $app.VersionBreakdown) {
                $reportLines += "    - $($version.Version): $($version.DeviceCount) devices ($($version.Percentage)%)"
            }
            
            $reportLines += ""
            $reportLines += "-"*80
            $reportLines += ""
        }
        
        # Save to file
        $reportLines | Out-File -FilePath $ExportPath -Encoding UTF8
        
        Write-IntuneLog "Report exported successfully"
        
        if ($OutputBox) {
            Append-Output -Text "Report exported to: $ExportPath" -OutputBox $OutputBox -LogFile $LogFile
        }
        
        return $true
    }
    catch {
        Write-IntuneLog "ERROR exporting report: $_"
        return $false
    }
}

function Get-VersionDistributionSummary {
    param(
        [Parameter(Mandatory=$true)]
        $RationalizationData
    )
    
    $summary = @{
        TotalApplications = $RationalizationData.Count
        TotalDevices = ($RationalizationData | Measure-Object -Property TotalDevices -Sum).Sum
        AppsNeedingAttention = ($RationalizationData | Where-Object { $_.NeedsAttention }).Count
        AvgVersionsPerApp = [math]::Round(($RationalizationData | Measure-Object -Property UniqueVersions -Average).Average, 2)
    }
    
    return $summary
}

# Helper function for output (reused from other modules)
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

Export-ModuleMember -Function Import-IntuneCSV, Get-WindowsApplications, Get-ApplicationRationalization, Export-RationalizationReport, Get-VersionDistributionSummary