# Main.ps1 - Entry point for Winget Reporting Tool (Redesigned)
# Resolve base paths
$ScriptBasePath = Split-Path -Path $MyInvocation.MyCommand.Definition -Parent
$LogDir = Join-Path $ScriptBasePath "Logs"
$DownloadBaseDir = Join-Path $ScriptBasePath "Downloads"

# Create necessary folders if not existing
foreach ($folder in @($LogDir, $DownloadBaseDir)) {
    if (-not (Test-Path $folder)) {
        New-Item -Path $folder -ItemType Directory | Out-Null
    }
}

# Import modules with Global scope
Import-Module ".\Modules\UITools\LoadUI.psm1" -Force -Global
Import-Module ".\Modules\WingetTools\WingetFunctions.psm1" -Force -Global
Import-Module ".\Modules\ReportingTools\ReportingFunctions.psm1" -Force -Global
Import-Module ".\Modules\AnalyzeAppTools\AnalyzeAppTools.psm1" -Force -Global

# Import SendEmail module
$sendEmailPath = Join-Path $ScriptBasePath "Modules\SendEmail\SendEmail.psm1"
if (Test-Path $sendEmailPath) {
    Import-Module $sendEmailPath -Force -Global
    Write-Host "SendEmail module loaded successfully from: $sendEmailPath"
} else {
    Write-Host "WARNING: SendEmail module not found at: $sendEmailPath"
}

# Initialize global attention apps collection
$GlobalAttentionApps = New-Object System.Collections.ObjectModel.ObservableCollection[Object]
$script:CancelRequested = $false

# Show main window and get UI controls
$window = Show-MainWindow
$generateReportBtn = $window.FindName('GenerateReportBtn')
$cancelBtn = $window.FindName('CancelBtn')
$reportOutputBox = $window.FindName('ReportOutputBox')
$attentionListBox = $window.FindName('AttentionListBox')
$attentionCountText = $window.FindName('AttentionCountText')
$statusText = $window.FindName('StatusText')
$searchBox = $window.FindName('SearchBox')

# Set ItemsSource for the attention list
$attentionListBox.ItemsSource = $GlobalAttentionApps

# Prepare path variables
$jsonPath = Join-Path $ScriptBasePath "JSON\Tool_Final_JSON.json"
$logFile = Join-Path $LogDir ("Winget_Log_{0}.txt" -f (Get-Date -Format "yyyyMMdd_HHmmss"))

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
            $item.Name.ToLower().Contains($filter)
        }
    } else {
        $view = [System.Windows.Data.CollectionViewSource]::GetDefaultView($GlobalAttentionApps)
        $view.Filter = $null
    }
})

# Button click: Generate Report (Simple synchronous version with DoEvents)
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
        Get-VersionReport -JsonPath $jsonPath `
                          -OutputBox $reportOutputBox `
                          -AttentionApps ([ref]$GlobalAttentionApps) `
                          -CancelFlag ([ref]$script:CancelRequested) `
                          -ProgressBar $null `
                          -LogFile $logFile `
                          -OnComplete {
                              Update-AttentionCount
                              Update-Status "Scan completed" "#27AE60"
                          }
    } catch {
        Append-Output -Text "Error during scan: $_" -OutputBox $reportOutputBox -LogFile $logFile
        Update-Status "Scan failed" "#E74C3C"
    }
    
    $cancelBtn.Visibility = "Collapsed"
    $generateReportBtn.IsEnabled = $true
})

# Button click: Cancel operation
$cancelBtn.Add_Click({
    $script:CancelRequested = $true
    Append-Output -Text "Cancel requested..." -OutputBox $reportOutputBox -LogFile $logFile
    Update-Status "Scan cancelled" "#E74C3C"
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
                Write-Host "  Name: $($app.Name)"
                Write-Host "  WingetID: $($app.WingetID)"
                Write-Host "  PrimaryVersion: $($app.PrimaryVersion)"
                Write-Host "  LatestVersion: $($app.LatestVersion)"
                Write-Host "  AppOwner: '$($app.AppOwner)'"
                Write-Host "  AppOwner IsNull: $($app.AppOwner -eq $null)"
                Write-Host "  AppOwner IsEmpty: $([string]::IsNullOrWhiteSpace($app.AppOwner))"
                
                if ($button.Content -like "*Release Notes*") {
                    # Show Release Notes
                    Update-Status "Loading release notes for $($app.Name)..." "#9B59B6"
                    try {
                        $rawOutput = winget show --id $app.WingetID --exact 2>&1 | Out-String
                        $output = Clean-ReleaseNoteOutput $rawOutput
                        Show-TextWindow -title "Release Notes: $($app.Name)" -text $output
                        Append-Output -Text "Displayed release notes for $($app.Name)" -OutputBox $reportOutputBox -LogFile $logFile
                        Update-Status "Ready" "#27AE60"
                    } catch {
                        Append-Output -Text "Failed to retrieve release notes for $($app.Name): $_" -OutputBox $reportOutputBox -LogFile $logFile
                        Update-Status "Error loading release notes" "#E74C3C"
                    }
                }
                elseif ($button.Content -like "*Download*") {
                    # Download Content
                    Update-Status "Downloading $($app.Name)..." "#16A085"
                    try {
                        Download-AppMedia -App $app -DownloadBaseDir $DownloadBaseDir -OutputBox $reportOutputBox -LogFile $logFile
                        Update-Status "Download completed" "#27AE60"
                    } catch {
                        Append-Output -Text "Download failed for $($app.Name): $_" -OutputBox $reportOutputBox -LogFile $logFile
                        Update-Status "Download failed" "#E74C3C"
                    }
                }
                elseif ($button.Content -like "*Send Email*" -or $button.Content -eq "Send Email") {
                    # Send Email to App Owner
                    Write-Host "Send Email button detected for $($app.Name)"
                    Update-Status "Opening email for $($app.Name)..." "#E67E22"
                    
                    try {
                        # Check if AppOwner exists
                        if ([string]::IsNullOrWhiteSpace($app.AppOwner)) {
                            $errorMsg = "Warning: No app owner defined for $($app.Name)"
                            Write-Host $errorMsg
                            Append-Output -Text $errorMsg -OutputBox $reportOutputBox -LogFile $logFile
                            Update-Status "No app owner defined" "#E74C3C"
                            [System.Windows.MessageBox]::Show("No app owner email address is defined for $($app.Name) in the JSON configuration.", "Missing App Owner", "OK", "Warning")
                        } else {
                            Write-Host "Calling Send-AppUpdateEmail with Owner: $($app.AppOwner)"
                            
                            $result = Send-AppUpdateEmail -AppOwner $app.AppOwner `
                                                          -ApplicationName $app.Name `
                                                          -OlderVersion $app.PrimaryVersion `
                                                          -LatestVersion $app.LatestVersion
                            
                            if ($result) {
                                $successMsg = "Email draft opened for $($app.Name) - Recipient: $($app.AppOwner)"
                                Write-Host $successMsg
                                Append-Output -Text $successMsg -OutputBox $reportOutputBox -LogFile $logFile
                                Update-Status "Email draft opened" "#27AE60"
                            } else {
                                $failMsg = "Failed to open email for $($app.Name)"
                                Write-Host $failMsg
                                Append-Output -Text $failMsg -OutputBox $reportOutputBox -LogFile $logFile
                                Update-Status "Email failed" "#E74C3C"
                            }
                        }
                    } catch {
                        $errorMsg = "Error opening email for $($app.Name): $_"
                        Write-Host $errorMsg
                        Append-Output -Text $errorMsg -OutputBox $reportOutputBox -LogFile $logFile
                        Update-Status "Email error" "#E74C3C"
                        [System.Windows.MessageBox]::Show("Failed to open email: $_`n`nCheck the logs for details.", "Email Error", "OK", "Error")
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