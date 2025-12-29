# ImportExportTools.psm1 - Functions for importing and exporting application data

function Write-ImportExportLog {
    param ([string]$Message)
    $logDir = "C:\ProgramData\AppPackMate\Logs"
    if (-not (Test-Path $logDir)) {
        New-Item -Path $logDir -ItemType Directory -Force | Out-Null
    }
    $logFile = Join-Path $logDir "ImportExport.log"
    $timestamp = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
    "$timestamp - $Message" | Out-File -FilePath $logFile -Append -Encoding utf8
}

function Show-ImportExportDialog {
    param(
        [string]$JsonPath,
        [System.Windows.Controls.TextBox]$OutputBox,
        [string]$LogFile
    )

    Add-Type -AssemblyName PresentationFramework

    $xamlDialog = @"
<Window xmlns='http://schemas.microsoft.com/winfx/2006/xaml/presentation'
        Title='Import/Export Applications' Height='160' Width='400' WindowStartupLocation='CenterScreen'
        Background='#F5F5F5' FontFamily='Segoe UI' ResizeMode='NoResize'>
    <Grid Margin='20'>
        <Grid.RowDefinitions>
            <RowDefinition Height='Auto'/>
            <RowDefinition Height='*'/>
        </Grid.RowDefinitions>

        <!-- Header -->
        <TextBlock Grid.Row='0' Text='What would you like to do?' FontSize='16' FontWeight='SemiBold'
                   Foreground='#2C3E50' Margin='0,0,0,20' HorizontalAlignment='Center'/>

        <!-- Buttons -->
        <StackPanel Grid.Row='1' Orientation='Horizontal' HorizontalAlignment='Center' VerticalAlignment='Center'>
            <Button Name='ImportBtn' Content='Import Apps' Width='140' Height='50' Margin='0,0,20,0'
                    Background='#3498DB' Foreground='White' BorderThickness='0' Cursor='Hand' FontSize='14' FontWeight='SemiBold'>
                <Button.Style>
                    <Style TargetType='Button'>
                        <Setter Property='Background' Value='#3498DB'/>
                        <Setter Property='Template'>
                            <Setter.Value>
                                <ControlTemplate TargetType='Button'>
                                    <Border Background='{TemplateBinding Background}' CornerRadius='6' Padding='15,10'>
                                        <ContentPresenter HorizontalAlignment='Center' VerticalAlignment='Center'/>
                                    </Border>
                                </ControlTemplate>
                            </Setter.Value>
                        </Setter>
                        <Style.Triggers>
                            <Trigger Property='IsMouseOver' Value='True'>
                                <Setter Property='Background' Value='#2980B9'/>
                            </Trigger>
                        </Style.Triggers>
                    </Style>
                </Button.Style>
            </Button>
            <Button Name='ExportBtn' Content='Export Apps' Width='140' Height='50'
                    Background='#27AE60' Foreground='White' BorderThickness='0' Cursor='Hand' FontSize='14' FontWeight='SemiBold'>
                <Button.Style>
                    <Style TargetType='Button'>
                        <Setter Property='Background' Value='#27AE60'/>
                        <Setter Property='Template'>
                            <Setter.Value>
                                <ControlTemplate TargetType='Button'>
                                    <Border Background='{TemplateBinding Background}' CornerRadius='6' Padding='15,10'>
                                        <ContentPresenter HorizontalAlignment='Center' VerticalAlignment='Center'/>
                                    </Border>
                                </ControlTemplate>
                            </Setter.Value>
                        </Setter>
                        <Style.Triggers>
                            <Trigger Property='IsMouseOver' Value='True'>
                                <Setter Property='Background' Value='#229954'/>
                            </Trigger>
                        </Style.Triggers>
                    </Style>
                </Button.Style>
            </Button>
        </StackPanel>
    </Grid>
</Window>
"@

    try {
        $reader = (New-Object System.Xml.XmlNodeReader ([xml]$xamlDialog))
        $dialog = [Windows.Markup.XamlReader]::Load($reader)

        $importBtn = $dialog.FindName("ImportBtn")
        $exportBtn = $dialog.FindName("ExportBtn")

        $script:dialogResult = $null

        $importBtn.Add_Click({
            $script:dialogResult = "Import"
            $dialog.Close()
        })

        $exportBtn.Add_Click({
            $script:dialogResult = "Export"
            $dialog.Close()
        })

        $dialog.ShowDialog() | Out-Null

        if ($script:dialogResult -eq "Import") {
            Import-Applications -JsonPath $JsonPath -OutputBox $OutputBox -LogFile $LogFile
        }
        elseif ($script:dialogResult -eq "Export") {
            Export-Applications -JsonPath $JsonPath -OutputBox $OutputBox -LogFile $LogFile
        }
    }
    catch {
        Write-ImportExportLog "Error showing import/export dialog: $_"
        [System.Windows.MessageBox]::Show("Error: $_", "Import/Export Error", "OK", "Error")
    }
}

function Import-Applications {
    param(
        [string]$JsonPath,
        [System.Windows.Controls.TextBox]$OutputBox,
        [string]$LogFile
    )

    Add-Type -AssemblyName System.Windows.Forms

    $openFileDialog = New-Object System.Windows.Forms.OpenFileDialog
    $openFileDialog.Title = "Select CSV or Excel file to import"
    $openFileDialog.Filter = "CSV files (*.csv)|*.csv|Excel files (*.xlsx)|*.xlsx|All files (*.*)|*.*"
    $openFileDialog.FilterIndex = 1

    if ($openFileDialog.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
        $filePath = $openFileDialog.FileName
        $extension = [System.IO.Path]::GetExtension($filePath).ToLower()

        Write-ImportExportLog "Importing from: $filePath"

        try {
            $importedApps = @()

            if ($extension -eq ".csv") {
                $importedApps = Import-Csv -Path $filePath
            }
            elseif ($extension -eq ".xlsx") {
                # Check if ImportExcel module is available
                if (-not (Get-Module -ListAvailable -Name ImportExcel)) {
                    [System.Windows.MessageBox]::Show("The ImportExcel module is required for Excel file import.`n`nPlease install it using:`nInstall-Module -Name ImportExcel -Scope CurrentUser", "Module Required", "OK", "Warning")
                    return
                }
                Import-Module ImportExcel
                $importedApps = Import-Excel -Path $filePath
            }
            else {
                [System.Windows.MessageBox]::Show("Unsupported file format. Please use CSV or XLSX files.", "Invalid Format", "OK", "Warning")
                return
            }

            if ($importedApps.Count -eq 0) {
                [System.Windows.MessageBox]::Show("No data found in the selected file.", "Empty File", "OK", "Warning")
                return
            }

            # Validate and process imported data
            $result = Process-ImportedApps -ImportedApps $importedApps -JsonPath $JsonPath -OutputBox $OutputBox -LogFile $LogFile

            if ($result.Success) {
                $msg = "Import completed successfully!`n`nAdded: $($result.Added) app(s)`nUpdated: $($result.Updated) app(s)`nSkipped: $($result.Skipped) app(s)"
                [System.Windows.MessageBox]::Show($msg, "Import Complete", "OK", "Information")
            }
        }
        catch {
            Write-ImportExportLog "Import error: $_"
            [System.Windows.MessageBox]::Show("Error importing file: $_", "Import Error", "OK", "Error")
        }
    }
}

function Process-ImportedApps {
    param(
        $ImportedApps,
        [string]$JsonPath,
        [System.Windows.Controls.TextBox]$OutputBox,
        [string]$LogFile
    )

    $result = @{
        Success = $false
        Added = 0
        Updated = 0
        Skipped = 0
        Errors = @()
    }

    # Required columns (case-insensitive check)
    # CSV columns: AppName, AppID, WingetID, AppVersion, AppOwner
    $requiredColumns = @("AppName", "WingetID", "AppID")

    # Get the first item to check columns
    $firstItem = $ImportedApps | Select-Object -First 1
    $availableColumns = $firstItem.PSObject.Properties.Name

    # Check for required columns (case-insensitive)
    $missingColumns = @()
    foreach ($reqCol in $requiredColumns) {
        $found = $availableColumns | Where-Object { $_ -ieq $reqCol }
        if (-not $found) {
            $missingColumns += $reqCol
        }
    }

    if ($missingColumns.Count -gt 0) {
        $msg = "Missing required columns: $($missingColumns -join ', ')`n`nRequired columns are: AppName, AppID, WingetID`nOptional columns: AppVersion, AppOwner"
        [System.Windows.MessageBox]::Show($msg, "Missing Columns", "OK", "Warning")
        return $result
    }

    # Load existing JSON
    $existingData = @{ applications = @() }
    if (Test-Path $JsonPath) {
        $jsonContent = Get-Content $JsonPath -Raw | ConvertFrom-Json
        if ($jsonContent.applications) {
            $existingData.applications = @($jsonContent.applications)
        }
    }

    # Create a hashtable for quick lookup by application_id
    $existingAppsHash = @{}
    foreach ($app in $existingData.applications) {
        $existingAppsHash[$app.application_id] = $app
    }

    $rowNumber = 1
    foreach ($importedApp in $ImportedApps) {
        $rowNumber++

        # Get values with case-insensitive property access
        # CSV columns: AppName, AppID, WingetID, AppVersion, AppOwner
        $appName = Get-PropertyValue -Object $importedApp -PropertyName "AppName"
        $wingetId = Get-PropertyValue -Object $importedApp -PropertyName "WingetID"
        $applicationId = Get-PropertyValue -Object $importedApp -PropertyName "AppID"
        $version = Get-PropertyValue -Object $importedApp -PropertyName "AppVersion"
        $appOwner = Get-PropertyValue -Object $importedApp -PropertyName "AppOwner"

        # Validate required fields
        $errors = @()
        if ([string]::IsNullOrWhiteSpace($appName)) {
            $errors += "AppName is missing"
        }
        if ([string]::IsNullOrWhiteSpace($wingetId)) {
            $errors += "WingetID is missing"
        }
        if ([string]::IsNullOrWhiteSpace($applicationId)) {
            $errors += "AppID is missing"
        }

        if ($errors.Count -gt 0) {
            $errorMsg = "Row $rowNumber skipped: $($errors -join '; ')"
            Write-ImportExportLog $errorMsg
            if ($OutputBox) {
                Append-ImportOutput -Text $errorMsg -OutputBox $OutputBox -LogFile $LogFile
            }
            $result.Skipped++
            continue
        }

        # Set default appowner if blank
        if ([string]::IsNullOrWhiteSpace($appOwner)) {
            $appOwner = "appowner"
        }

        # Set default version if blank
        if ([string]::IsNullOrWhiteSpace($version)) {
            $version = "0.0.0"
        }

        # Create new app object
        $newApp = [PSCustomObject]@{
            AppName = $appName.Trim()
            winget_id = $wingetId.Trim()
            version = $version.Trim()
            appowner = $appOwner.Trim()
            application_id = $applicationId.Trim()
        }

        # Check if application_id already exists
        if ($existingAppsHash.ContainsKey($applicationId)) {
            $existingApp = $existingAppsHash[$applicationId]

            # Check if version is different (update needed)
            if ($existingApp.version -ne $newApp.version) {
                # Update the existing app
                $existingApp.AppName = $newApp.AppName
                $existingApp.winget_id = $newApp.winget_id
                $existingApp.version = $newApp.version
                $existingApp.appowner = $newApp.appowner

                $msg = "Updated: $appName (ID: $applicationId) - Version: $($existingApp.version) -> $($newApp.version)"
                Write-ImportExportLog $msg
                if ($OutputBox) {
                    Append-ImportOutput -Text $msg -OutputBox $OutputBox -LogFile $LogFile
                }
                $result.Updated++
            }
            else {
                $msg = "Skipped (no changes): $appName (ID: $applicationId)"
                Write-ImportExportLog $msg
                if ($OutputBox) {
                    Append-ImportOutput -Text $msg -OutputBox $OutputBox -LogFile $LogFile
                }
                $result.Skipped++
            }
        }
        else {
            # Add new app
            $existingData.applications += $newApp
            $existingAppsHash[$applicationId] = $newApp

            $msg = "Added: $appName (ID: $applicationId)"
            Write-ImportExportLog $msg
            if ($OutputBox) {
                Append-ImportOutput -Text $msg -OutputBox $OutputBox -LogFile $LogFile
            }
            $result.Added++
        }
    }

    # Save updated JSON
    try {
        $existingData | ConvertTo-Json -Depth 10 | Set-Content -Path $JsonPath -Encoding UTF8
        Write-ImportExportLog "JSON file saved successfully"
        $result.Success = $true
    }
    catch {
        Write-ImportExportLog "Error saving JSON: $_"
        [System.Windows.MessageBox]::Show("Error saving JSON file: $_", "Save Error", "OK", "Error")
    }

    return $result
}

function Get-PropertyValue {
    param(
        $Object,
        [string]$PropertyName
    )

    # Try exact match first
    if ($Object.PSObject.Properties[$PropertyName]) {
        return $Object.$PropertyName
    }

    # Try case-insensitive match
    $prop = $Object.PSObject.Properties | Where-Object { $_.Name -ieq $PropertyName } | Select-Object -First 1
    if ($prop) {
        return $prop.Value
    }

    return $null
}

function Append-ImportOutput {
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

function Export-Applications {
    param(
        [string]$JsonPath,
        [System.Windows.Controls.TextBox]$OutputBox,
        [string]$LogFile
    )

    Add-Type -AssemblyName System.Windows.Forms

    if (-not (Test-Path $JsonPath)) {
        [System.Windows.MessageBox]::Show("No application data found to export.", "No Data", "OK", "Warning")
        return
    }

    $saveFileDialog = New-Object System.Windows.Forms.SaveFileDialog
    $saveFileDialog.Title = "Export Applications"
    $saveFileDialog.Filter = "CSV files (*.csv)|*.csv|Excel files (*.xlsx)|*.xlsx"
    $saveFileDialog.FilterIndex = 1
    $saveFileDialog.FileName = "AppPackMate_Export_$(Get-Date -Format 'yyyyMMdd_HHmmss')"

    if ($saveFileDialog.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
        $filePath = $saveFileDialog.FileName
        $extension = [System.IO.Path]::GetExtension($filePath).ToLower()

        Write-ImportExportLog "Exporting to: $filePath"

        try {
            $jsonContent = Get-Content $JsonPath -Raw | ConvertFrom-Json
            $apps = $jsonContent.applications

            if ($apps.Count -eq 0) {
                [System.Windows.MessageBox]::Show("No applications to export.", "No Data", "OK", "Warning")
                return
            }

            # Prepare export data with proper column order
            # CSV columns: AppName, AppID, WingetID, AppVersion, AppOwner
            $exportData = $apps | Select-Object @{N='AppName';E={$_.AppName}}, @{N='AppID';E={$_.application_id}}, @{N='WingetID';E={$_.winget_id}}, @{N='AppVersion';E={$_.version}}, @{N='AppOwner';E={$_.appowner}}

            if ($extension -eq ".csv") {
                $exportData | Export-Csv -Path $filePath -NoTypeInformation -Encoding UTF8
            }
            elseif ($extension -eq ".xlsx") {
                if (-not (Get-Module -ListAvailable -Name ImportExcel)) {
                    [System.Windows.MessageBox]::Show("The ImportExcel module is required for Excel file export.`n`nPlease install it using:`nInstall-Module -Name ImportExcel -Scope CurrentUser", "Module Required", "OK", "Warning")
                    return
                }
                Import-Module ImportExcel
                $exportData | Export-Excel -Path $filePath -AutoSize -TableName "Applications" -WorksheetName "Apps"
            }

            $msg = "Exported $($apps.Count) application(s) successfully!"
            Write-ImportExportLog $msg
            if ($OutputBox) {
                Append-ImportOutput -Text $msg -OutputBox $OutputBox -LogFile $LogFile
            }
            [System.Windows.MessageBox]::Show($msg, "Export Complete", "OK", "Information")

            # Open the folder containing the exported file
            Start-Process "explorer.exe" "/select,`"$filePath`""
        }
        catch {
            Write-ImportExportLog "Export error: $_"
            [System.Windows.MessageBox]::Show("Error exporting file: $_", "Export Error", "OK", "Error")
        }
    }
}

Export-ModuleMember -Function Show-ImportExportDialog, Import-Applications, Export-Applications, Write-ImportExportLog
