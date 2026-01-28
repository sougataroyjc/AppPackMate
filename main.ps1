# Main.ps1 - Entry point for Winget Reporting Tool (Redesigned)
# Resolve base paths
$ScriptBasePath = Split-Path -Path $MyInvocation.MyCommand.Definition -Parent

# ProgramData path for writable data (MSIX-compatible)
$AppDataRoot = "C:\ProgramData\AppPackMate"
$LogDir = Join-Path $AppDataRoot "Logs"
$DownloadBaseDir = Join-Path $AppDataRoot "Downloads"
$JsonDir = Join-Path $AppDataRoot "JSON"

# Source JSON path (read-only, bundled with app)
$SourceJsonPath = Join-Path $ScriptBasePath "JSON\Winget.json"

# First-launch initialization: Create ProgramData folder structure
if (-not (Test-Path $AppDataRoot)) {
    New-Item -Path $AppDataRoot -ItemType Directory -Force | Out-Null
    Write-Host "Created AppPackMate data folder: $AppDataRoot"
}

# Create necessary subfolders if not existing
foreach ($folder in @($LogDir, $DownloadBaseDir, $JsonDir)) {
    if (-not (Test-Path $folder)) {
        New-Item -Path $folder -ItemType Directory -Force | Out-Null
    }
}

# Copy JSON template on first launch (if not already present in ProgramData)
$TargetJsonPath = Join-Path $JsonDir "Winget.json"
if (-not (Test-Path $TargetJsonPath)) {
    if (Test-Path $SourceJsonPath) {
        Copy-Item -Path $SourceJsonPath -Destination $TargetJsonPath -Force
        Write-Host "Copied initial JSON configuration to: $TargetJsonPath"
    } else {
        Write-Host "WARNING: Source JSON template not found at: $SourceJsonPath"
    }
}

# Import modules with Global scope
Import-Module ".\Modules\UITools\LoadUI.psm1" -Force -Global
Import-Module ".\Modules\WingetTools\WingetFunctions.psm1" -Force -Global
Import-Module ".\Modules\ReportingTools\ReportingFunctions.psm1" -Force -Global
Import-Module ".\Modules\AnalyzeAppTools\AnalyzeAppTools.psm1" -Force -Global
Import-Module ".\Modules\SendEmail\SendEmail.psm1" -Force -Global
Import-Module ".\Modules\ImportExportTools\ImportExportTools.psm1" -Force -Global


# Initialize global attention apps collection
$GlobalAttentionApps = New-Object System.Collections.ObjectModel.ObservableCollection[Object]
$script:CancelRequested = $false

# ITSM/ServiceNow URL for raising requests (#TODO - to map the URL)
$script:ITSMRequestURL = "https://www.servicenow.com"

# Show main window and get UI controls
$window = Show-MainWindow
$generateReportBtn = $window.FindName('GenerateReportBtn')
$cancelBtn = $window.FindName('CancelBtn')
$reportOutputBox = $window.FindName('ReportOutputBox')
$attentionListBox = $window.FindName('AttentionListBox')
$attentionCountText = $window.FindName('AttentionCountText')
$statusText = $window.FindName('StatusText')
$searchBox = $window.FindName('SearchBox')
$importExportBtn = $window.FindName('ImportExportBtn')

# Set ItemsSource for the attention list
$attentionListBox.ItemsSource = $GlobalAttentionApps

# Prepare path variables (use ProgramData for writable JSON)
$jsonPath = $TargetJsonPath
$logFile = Join-Path $LogDir ("AppPackMate_{0}.log" -f (Get-Date -Format "yyyy-MM-dd"))

# Helper function to update status
function Update-Status {
    param([string]$Text, [string]$Color = "#27AE60")
    $statusText.Dispatcher.Invoke([action]{
        $statusText.Text = $Text
        $statusText.Foreground = $Color
    })
}

# Helper function to update attention count
function Update-AttentionCount {
    $count = $GlobalAttentionApps.Count
    $attentionCountText.Dispatcher.Invoke([action]{
        $attentionCountText.Text = if ($count -eq 0) { "No updates found" } 
                                   elseif ($count -eq 1) { "1 application needs attention" }
                                   else { "$count applications need attention" }
    })
}

# Search functionality - define placeholder text as variable
$searchPlaceholder = "Search applications..."

$searchBox.Add_GotFocus({
    if ($searchBox.Text -eq $searchPlaceholder) {
        $searchBox.Text = ""
        $searchBox.Foreground = "#2C3E50"
    }
})

$searchBox.Add_LostFocus({
    if ($searchBox.Text -eq "") {
        $searchBox.Text = $searchPlaceholder
        $searchBox.Foreground = "#95A5A6"
    }
})

$searchBox.Add_TextChanged({
    if ($searchBox.Text -ne $searchPlaceholder -and $searchBox.Text -ne "") {
        $filter = $searchBox.Text.ToLower()
        $view = [System.Windows.Data.CollectionViewSource]::GetDefaultView($GlobalAttentionApps)
        $view.Filter = {
            param($item)
            $item.AppName.ToLower().Contains($filter)
        }
    } else {
        $view = [System.Windows.Data.CollectionViewSource]::GetDefaultView($GlobalAttentionApps)
        $view.Filter = $null
    }
})

# Button click: Generate Report (Async version with runspaces)
$generateReportBtn.Add_Click({
    $script:CancelRequested = $false
    $cancelBtn.Visibility = "Visible"
    $generateReportBtn.IsEnabled = $false
    $reportOutputBox.Clear()
    $GlobalAttentionApps.Clear()
    Update-Status "Scanning applications..." "#E67E22"
    Update-AttentionCount

    # Add initial test message
    Append-Output -Text "Initializing scan..." -OutputBox $reportOutputBox -LogFile $logFile

    try {
        Get-VersionReportAsync -JsonPath $jsonPath `
                          -OutputBox $reportOutputBox `
                          -AttentionApps $GlobalAttentionApps `
                          -CancelFlag ([ref]$script:CancelRequested) `
                          -ProgressBar $null `
                          -LogFile $logFile `
                          -OnAppFound {
                              Update-AttentionCount
                          } `
                          -OnComplete {
                              Update-AttentionCount
                              Update-Status "Scan completed" "#27AE60"
                              $cancelBtn.Visibility = "Collapsed"
                              $generateReportBtn.IsEnabled = $true
                          }
    } catch {
        Append-Output -Text "Error during scan: $_" -OutputBox $reportOutputBox -LogFile $logFile
        Update-Status "Scan failed" "#E74C3C"
        $cancelBtn.Visibility = "Collapsed"
        $generateReportBtn.IsEnabled = $true
    }
})

# Button click: Cancel operation
$cancelBtn.Add_Click({
    $script:CancelRequested = $true
    Append-Output -Text "Cancel requested..." -OutputBox $reportOutputBox -LogFile $logFile
    Update-Status "Scan cancelled" "#E74C3C"
})

# Button click: Import/Export Apps
$importExportBtn.Add_Click({
    Update-Status "Import/Export..." "#27AE60"
    Append-Output -Text "Opening Import/Export dialog..." -OutputBox $reportOutputBox -LogFile $logFile

    try {
        Show-ImportExportDialog -JsonPath $jsonPath -OutputBox $reportOutputBox -LogFile $logFile
        Update-Status "Ready" "#27AE60"
    } catch {
        Append-Output -Text "Import/Export error: $_" -OutputBox $reportOutputBox -LogFile $logFile
        Update-Status "Import/Export failed" "#E74C3C"
    }
})

# Handle Release Notes, Download, and Send Email buttons dynamically
$window.Add_Loaded({
    # Use event delegation for dynamically created buttons
    $attentionListBox.AddHandler(
        [System.Windows.Controls.Button]::ClickEvent,
        [System.Windows.RoutedEventHandler]{
            param($sender, $e)
            
            # Get the button that was clicked
            $button = $e.OriginalSource -as [System.Windows.Controls.Button]
            
            # Debug: Log what was clicked
            Write-Host "Button clicked: $($button.Content)"
            Append-Output -Text "Button clicked: $($button.Content)" -OutputBox $reportOutputBox -LogFile $logFile
            
            if ($button -ne $null -and $button.Tag -ne $null) {
                $app = $button.Tag
                
                Write-Host "Button clicked for app:"
                Write-Host "  AppName: $($app.AppName)"
                Write-Host "  winget_id: $($app.winget_id)"
                Write-Host "  version: $($app.version)"
                Write-Host "  LatestVersion: $($app.LatestVersion)"
                Write-Host "  appowner: '$($app.appowner)'"
                Write-Host "  appowner IsNull: $($app.appowner -eq $null)"
                Write-Host "  appowner IsEmpty: $([string]::IsNullOrWhiteSpace($app.appowner))"
                
                if ($button.Content -like "*Release Notes*") {
                    # Show Release Notes
                    Update-Status "Loading release notes for $($app.AppName)..." "#9B59B6"
                    try {
                        $rawOutput = winget show --id $app.winget_id --exact --accept-source-agreements 2>&1 | Out-String
                        $output = Clean-ReleaseNoteOutput $rawOutput
                        Show-TextWindow -title "Release Notes: $($app.AppName)" -text $output
                        Append-Output -Text "Displayed release notes for $($app.AppName)" -OutputBox $reportOutputBox -LogFile $logFile
                        Update-Status "Ready" "#27AE60"
                    } catch {
                        Append-Output -Text "Failed to retrieve release notes for $($app.AppName): $_" -OutputBox $reportOutputBox -LogFile $logFile
                        Update-Status "Error loading release notes" "#E74C3C"
                    }
                }
                elseif ($button.Content -like "*Download*") {
                    # Download Content
                    Update-Status "Downloading $($app.AppName)..." "#16A085"
                    try {
                        Download-AppMedia -App $app -DownloadBaseDir $DownloadBaseDir -OutputBox $reportOutputBox -LogFile $logFile
                        Update-Status "Download completed" "#27AE60"
                    } catch {
                        Append-Output -Text "Download failed for $($app.AppName): $_" -OutputBox $reportOutputBox -LogFile $logFile
                        Update-Status "Download failed" "#E74C3C"
                    }
                }
                elseif ($button.Content -like "*Email*") {
                    # Send Email to App Owner
                    Write-Host "Send Email button detected for $($app.AppName)"
                    Update-Status "Opening email for $($app.AppName)..." "#E67E22"

                    try {
                        # Check if appowner exists
                        if ([string]::IsNullOrWhiteSpace($app.appowner)) {
                            $errorMsg = "Warning: No app owner defined for $($app.AppName)"
                            Write-Host $errorMsg
                            Append-Output -Text $errorMsg -OutputBox $reportOutputBox -LogFile $logFile
                            Update-Status "No app owner defined" "#E74C3C"
                            [System.Windows.MessageBox]::Show("No app owner email address is defined for $($app.AppName) in the JSON configuration.", "Missing App Owner", "OK", "Warning")
                        } else {
                            Write-Host "Calling Send-AppUpdateEmail with Owner: $($app.appowner)"

                            $result = Send-AppUpdateEmail -AppOwner $app.appowner `
                                                          -ApplicationName $app.AppName `
                                                          -OlderVersion $app.version `
                                                          -LatestVersion $app.LatestVersion

                            if ($result) {
                                $successMsg = "Email draft opened for $($app.AppName) - Recipient: $($app.appowner)"
                                Write-Host $successMsg
                                Append-Output -Text $successMsg -OutputBox $reportOutputBox -LogFile $logFile
                                Update-Status "Email draft opened" "#27AE60"
                            } else {
                                $failMsg = "Failed to open email for $($app.AppName)"
                                Write-Host $failMsg
                                Append-Output -Text $failMsg -OutputBox $reportOutputBox -LogFile $logFile
                                Update-Status "Email failed" "#E74C3C"
                            }
                        }
                    } catch {
                        $errorMsg = "Error opening email for $($app.AppName): $_"
                        Write-Host $errorMsg
                        Append-Output -Text $errorMsg -OutputBox $reportOutputBox -LogFile $logFile
                        Update-Status "Email error" "#E74C3C"
                        [System.Windows.MessageBox]::Show("Failed to open email: $_`n`nCheck the logs for details.", "Email Error", "OK", "Error")
                    }
                }
                elseif ($button.Content -like "*Raise*Request*" -or $button.Content -like "*Packaging Request*") {
                    # Open ITSM/ServiceNow to raise a request
                    Write-Host "Raise Request button detected for $($app.AppName)"
                    Update-Status "Opening ITSM portal for $($app.AppName)..." "#3498DB"

                    try {
                        # Open the ITSM URL in the default browser
                        Start-Process $script:ITSMRequestURL
                        $successMsg = "Opened ITSM portal for $($app.AppName)"
                        Write-Host $successMsg
                        Append-Output -Text $successMsg -OutputBox $reportOutputBox -LogFile $logFile
                        Update-Status "ITSM portal opened" "#27AE60"
                    } catch {
                        $errorMsg = "Error opening ITSM portal for $($app.AppName): $_"
                        Write-Host $errorMsg
                        Append-Output -Text $errorMsg -OutputBox $reportOutputBox -LogFile $logFile
                        Update-Status "ITSM error" "#E74C3C"
                        [System.Windows.MessageBox]::Show("Failed to open ITSM portal: $_", "ITSM Error", "OK", "Error")
                    }
                }
                else {
                    Write-Host "Unknown button: $($button.Content)"
                }
            }
        }
    )
})

# Initialize status
Update-Status "Ready" "#27AE60"

# Display the main window UI, blocking call
$window.ShowDialog() | Out-Null