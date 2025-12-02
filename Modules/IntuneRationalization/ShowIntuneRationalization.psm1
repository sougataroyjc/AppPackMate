# ShowIntuneRationalization.psm1 - Display Intune Rationalization Results

$script:RationalizationMappingFile = $null

function Show-IntuneRationalizationWindow {
    param(
        [Parameter(Mandatory=$true)]
        $RationalizationData,
        
        [Parameter(Mandatory=$true)]
        $Summary,
        
        [Parameter(Mandatory=$true)]
        [string]$MappingFilePath,
        
        [System.Windows.Controls.TextBox]$OutputBox,
        [string]$LogFile
    )
    
    Add-Type -AssemblyName PresentationFramework
    Add-Type -AssemblyName System.Windows.Forms
    
    $script:RationalizationMappingFile = $MappingFilePath
    
    # Load existing mappings if file exists
    $mappings = @{}
    if (Test-Path $MappingFilePath) {
        try {
            $mappingsData = Get-Content $MappingFilePath | ConvertFrom-Json
            foreach ($mapping in $mappingsData) {
                $mappings[$mapping.ApplicationName] = @{
                    WingetID = $mapping.WingetID
                    LatestVersion = $mapping.LatestVersion
                    LastChecked = $mapping.LastChecked
                }
            }
            Write-Host "Loaded $($mappings.Count) existing app mappings"
        }
        catch {
            Write-Host "Could not load mappings: $_"
        }
    }
    
    # Add serial numbers and apply mappings
    $serialNumber = 1
    foreach ($app in $RationalizationData) {
        $app | Add-Member -MemberType NoteProperty -Name "SerialNumber" -Value $serialNumber -Force
        
        # Apply existing mapping if available
        if ($mappings.ContainsKey($app.ApplicationName)) {
            $app | Add-Member -MemberType NoteProperty -Name "WingetID" -Value $mappings[$app.ApplicationName].WingetID -Force
            $app | Add-Member -MemberType NoteProperty -Name "MappedLatestVersion" -Value $mappings[$app.ApplicationName].LatestVersion -Force
        }
        else {
            $app | Add-Member -MemberType NoteProperty -Name "WingetID" -Value "" -Force
            $app | Add-Member -MemberType NoteProperty -Name "MappedLatestVersion" -Value "" -Force
        }
        
        $serialNumber++
    }
    
    # Create window
    $window = New-Object System.Windows.Window
    $window.Title = "Intune Application Rationalization"
    $window.Width = 1400
    $window.Height = 800
    $window.WindowStartupLocation = "CenterScreen"
    $window.Background = [System.Windows.Media.Brushes]::WhiteSmoke
    
    # Create main grid
    $mainGrid = New-Object System.Windows.Controls.Grid
    $mainGrid.Margin = New-Object System.Windows.Thickness(20)
    
    # Add row definitions
    $row1 = New-Object System.Windows.Controls.RowDefinition
    $row1.Height = [System.Windows.GridLength]::Auto
    $row2 = New-Object System.Windows.Controls.RowDefinition
    $row2.Height = [System.Windows.GridLength]::Auto
    $row3 = New-Object System.Windows.Controls.RowDefinition
    $row3.Height = New-Object System.Windows.GridLength(1, [System.Windows.GridUnitType]::Star)
    $row4 = New-Object System.Windows.Controls.RowDefinition
    $row4.Height = [System.Windows.GridLength]::Auto
    
    $mainGrid.RowDefinitions.Add($row1)
    $mainGrid.RowDefinitions.Add($row2)
    $mainGrid.RowDefinitions.Add($row3)
    $mainGrid.RowDefinitions.Add($row4)
    
    # Header with Export button
    $headerPanel = New-Object System.Windows.Controls.Grid
    $headerPanel.Margin = New-Object System.Windows.Thickness(0, 0, 0, 20)
    [System.Windows.Controls.Grid]::SetRow($headerPanel, 0)
    
    $headerCol1 = New-Object System.Windows.Controls.ColumnDefinition
    $headerCol1.Width = New-Object System.Windows.GridLength(1, [System.Windows.GridUnitType]::Star)
    $headerCol2 = New-Object System.Windows.Controls.ColumnDefinition
    $headerCol2.Width = [System.Windows.GridLength]::Auto
    $headerPanel.ColumnDefinitions.Add($headerCol1)
    $headerPanel.ColumnDefinitions.Add($headerCol2)
    
    $headerStack = New-Object System.Windows.Controls.StackPanel
    [System.Windows.Controls.Grid]::SetColumn($headerStack, 0)
    
    $headerText = New-Object System.Windows.Controls.TextBlock
    $headerText.Text = "Intune Application Rationalization"
    $headerText.FontSize = 28
    $headerText.FontWeight = "Bold"
    $headerText.Foreground = [System.Windows.Media.Brushes]::DarkSlateGray
    $headerStack.Children.Add($headerText)
    
    $subHeaderText = New-Object System.Windows.Controls.TextBlock
    $subHeaderText.Text = "Application version distribution - Use Deep Dive button to map"
    $subHeaderText.FontSize = 14
    $subHeaderText.Foreground = [System.Windows.Media.Brushes]::Gray
    $subHeaderText.Margin = New-Object System.Windows.Thickness(0, 5, 0, 0)
    $headerStack.Children.Add($subHeaderText)
    
    $headerPanel.Children.Add($headerStack)
    
    # Button stack
    $buttonStack = New-Object System.Windows.Controls.StackPanel
    $buttonStack.Orientation = "Horizontal"
    [System.Windows.Controls.Grid]::SetColumn($buttonStack, 1)
    
    # Refresh button with modern styling
    $refreshButton = New-Object System.Windows.Controls.Button
    $refreshButton.Content = "Refresh"
    $refreshButton.Width = 100
    $refreshButton.Height = 40
    $refreshButton.Background = [System.Windows.Media.BrushConverter]::new().ConvertFromString("#3498DB")
    $refreshButton.Foreground = [System.Windows.Media.Brushes]::White
    $refreshButton.BorderThickness = 0
    $refreshButton.FontSize = 14
    $refreshButton.FontWeight = "SemiBold"
    $refreshButton.Cursor = "Hand"
    $refreshButton.Margin = New-Object System.Windows.Thickness(0, 0, 10, 0)
    
    # Add rounded corners template
    $refreshTemplate = [System.Windows.Controls.ControlTemplate]::new([System.Windows.Controls.Button])
    $refreshBorder = [System.Windows.FrameworkElementFactory]::new([System.Windows.Controls.Border])
    $refreshBorder.SetValue([System.Windows.Controls.Border]::BackgroundProperty, [System.Windows.TemplateBindingExtension]::new([System.Windows.Controls.Border]::BackgroundProperty))
    $refreshBorder.SetValue([System.Windows.Controls.Border]::CornerRadiusProperty, [System.Windows.CornerRadius]::new(6))
    $refreshBorder.SetValue([System.Windows.Controls.Border]::PaddingProperty, [System.Windows.Thickness]::new(15, 10, 15, 10))
    $refreshPresenter = [System.Windows.FrameworkElementFactory]::new([System.Windows.Controls.ContentPresenter])
    $refreshPresenter.SetValue([System.Windows.Controls.ContentPresenter]::HorizontalAlignmentProperty, [System.Windows.HorizontalAlignment]::Center)
    $refreshPresenter.SetValue([System.Windows.Controls.ContentPresenter]::VerticalAlignmentProperty, [System.Windows.VerticalAlignment]::Center)
    $refreshBorder.AppendChild($refreshPresenter)
    $refreshTemplate.VisualTree = $refreshBorder
    $refreshButton.Template = $refreshTemplate
    
    $buttonStack.Children.Add($refreshButton)
    
    # Export button with modern styling
    $exportButton = New-Object System.Windows.Controls.Button
    $exportButton.Content = "Export Report"
    $exportButton.Width = 140
    $exportButton.Height = 40
    $exportButton.Background = [System.Windows.Media.BrushConverter]::new().ConvertFromString("#16A085")
    $exportButton.Foreground = [System.Windows.Media.Brushes]::White
    $exportButton.BorderThickness = 0
    $exportButton.FontSize = 14
    $exportButton.FontWeight = "SemiBold"
    $exportButton.Cursor = "Hand"
    
    # Add rounded corners template
    $exportTemplate = [System.Windows.Controls.ControlTemplate]::new([System.Windows.Controls.Button])
    $exportBorder = [System.Windows.FrameworkElementFactory]::new([System.Windows.Controls.Border])
    $exportBorder.SetValue([System.Windows.Controls.Border]::BackgroundProperty, [System.Windows.TemplateBindingExtension]::new([System.Windows.Controls.Border]::BackgroundProperty))
    $exportBorder.SetValue([System.Windows.Controls.Border]::CornerRadiusProperty, [System.Windows.CornerRadius]::new(6))
    $exportBorder.SetValue([System.Windows.Controls.Border]::PaddingProperty, [System.Windows.Thickness]::new(15, 10, 15, 10))
    $exportPresenter = [System.Windows.FrameworkElementFactory]::new([System.Windows.Controls.ContentPresenter])
    $exportPresenter.SetValue([System.Windows.Controls.ContentPresenter]::HorizontalAlignmentProperty, [System.Windows.HorizontalAlignment]::Center)
    $exportPresenter.SetValue([System.Windows.Controls.ContentPresenter]::VerticalAlignmentProperty, [System.Windows.VerticalAlignment]::Center)
    $exportBorder.AppendChild($exportPresenter)
    $exportTemplate.VisualTree = $exportBorder
    $exportButton.Template = $exportTemplate
    
    $buttonStack.Children.Add($exportButton)
    [System.Windows.Controls.Grid]::SetColumn($buttonStack, 1)
    
    $exportButton.Add_Click({
        $saveFileDialog = New-Object System.Windows.Forms.SaveFileDialog
        $saveFileDialog.Filter = "CSV files (*.csv)|*.csv"
        $saveFileDialog.Title = "Export Rationalization Report"
        $saveFileDialog.FileName = "IntuneRationalizationReport_$(Get-Date -Format 'yyyyMMdd_HHmmss').csv"
        
        if ($saveFileDialog.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
            $result = Export-RationalizationReport -RationalizationData $RationalizationData -ExportPath $saveFileDialog.FileName -OutputBox $OutputBox -LogFile $LogFile
            if ($result) {
                [System.Windows.MessageBox]::Show("Report exported successfully to:`n$($saveFileDialog.FileName)", "Export Complete", "OK", "Information")
            }
            else {
                [System.Windows.MessageBox]::Show("Failed to export report. Check the logs for details.", "Export Failed", "OK", "Error")
            }
        }
    })
    
    # Function to update mapped count
    $updateMappedCount = {
        if (Test-Path $MappingFilePath) {
            $jsonContent = Get-Content $MappingFilePath | ConvertFrom-Json
            if ($jsonContent -is [Array]) {
                $mappedValue.Text = $jsonContent.Count
            } elseif ($jsonContent) {
                $mappedValue.Text = 1
            } else {
                $mappedValue.Text = 0
            }
        } else {
            $mappedValue.Text = 0
        }
    }
    
    # Refresh button click handler
    $refreshButton.Add_Click({
        & $updateMappedCount
        $dataGrid.Items.Refresh()
    })
    
    $headerPanel.Children.Add($buttonStack)
    $mainGrid.Children.Add($headerPanel)
    
    # Summary Panel (same as before)
    $summaryBorder = New-Object System.Windows.Controls.Border
    $summaryBorder.Background = [System.Windows.Media.Brushes]::White
    $summaryBorder.CornerRadius = 8
    $summaryBorder.Padding = New-Object System.Windows.Thickness(20)
    $summaryBorder.Margin = New-Object System.Windows.Thickness(0, 0, 0, 20)
    [System.Windows.Controls.Grid]::SetRow($summaryBorder, 1)
    
    $summaryGrid = New-Object System.Windows.Controls.Grid
    $col1 = New-Object System.Windows.Controls.ColumnDefinition
    $col2 = New-Object System.Windows.Controls.ColumnDefinition
    $col3 = New-Object System.Windows.Controls.ColumnDefinition
    $col4 = New-Object System.Windows.Controls.ColumnDefinition
    $summaryGrid.ColumnDefinitions.Add($col1)
    $summaryGrid.ColumnDefinitions.Add($col2)
    $summaryGrid.ColumnDefinitions.Add($col3)
    $summaryGrid.ColumnDefinitions.Add($col4)
    
    # Summary statistics (abbreviated for space)
    $appsPanel = New-Object System.Windows.Controls.StackPanel
    [System.Windows.Controls.Grid]::SetColumn($appsPanel, 0)
    $appsLabel = New-Object System.Windows.Controls.TextBlock
    $appsLabel.Text = "Total Applications"
    $appsLabel.FontSize = 12
    $appsLabel.Foreground = [System.Windows.Media.Brushes]::Gray
    $appsPanel.Children.Add($appsLabel)
    $appsValue = New-Object System.Windows.Controls.TextBlock
    $appsValue.Text = $Summary.TotalApplications
    $appsValue.FontSize = 32
    $appsValue.FontWeight = "Bold"
    $appsValue.Foreground = [System.Windows.Media.Brushes]::DodgerBlue
    $appsPanel.Children.Add($appsValue)
    $summaryGrid.Children.Add($appsPanel)
    
    $devicesPanel = New-Object System.Windows.Controls.StackPanel
    [System.Windows.Controls.Grid]::SetColumn($devicesPanel, 1)
    $devicesLabel = New-Object System.Windows.Controls.TextBlock
    $devicesLabel.Text = "Total Devices"
    $devicesLabel.FontSize = 12
    $devicesLabel.Foreground = [System.Windows.Media.Brushes]::Gray
    $devicesPanel.Children.Add($devicesLabel)
    $devicesValue = New-Object System.Windows.Controls.TextBlock
    $devicesValue.Text = $Summary.TotalDevices
    $devicesValue.FontSize = 32
    $devicesValue.FontWeight = "Bold"
    $devicesValue.Foreground = [System.Windows.Media.Brushes]::SeaGreen
    $devicesPanel.Children.Add($devicesValue)
    $summaryGrid.Children.Add($devicesPanel)
    
    $versionPanel = New-Object System.Windows.Controls.StackPanel
    [System.Windows.Controls.Grid]::SetColumn($versionPanel, 2)
    $versionLabel = New-Object System.Windows.Controls.TextBlock
    $versionLabel.Text = "Version Sprawl (3+)"
    $versionLabel.FontSize = 12
    $versionLabel.Foreground = [System.Windows.Media.Brushes]::Gray
    $versionPanel.Children.Add($versionLabel)
    $versionValue = New-Object System.Windows.Controls.TextBlock
    $versionValue.Text = $Summary.AppsNeedingAttention
    $versionValue.FontSize = 32
    $versionValue.FontWeight = "Bold"
    $versionValue.Foreground = [System.Windows.Media.Brushes]::OrangeRed
    $versionPanel.Children.Add($versionValue)
    $summaryGrid.Children.Add($versionPanel)
    
    $mappedPanel = New-Object System.Windows.Controls.StackPanel
    [System.Windows.Controls.Grid]::SetColumn($mappedPanel, 3)
    $mappedLabel = New-Object System.Windows.Controls.TextBlock
    $mappedLabel.Text = "Winget Mapped"
    $mappedLabel.FontSize = 12
    $mappedLabel.Foreground = [System.Windows.Media.Brushes]::Gray
    $mappedPanel.Children.Add($mappedLabel)
    $mappedValue = New-Object System.Windows.Controls.TextBlock
    # Load count from JSON file
    if (Test-Path $MappingFilePath) {
        try {
            $jsonContent = Get-Content $MappingFilePath | ConvertFrom-Json
            if ($jsonContent -is [Array]) {
                $mappedValue.Text = $jsonContent.Count
            } elseif ($jsonContent) {
                $mappedValue.Text = 1
            } else {
                $mappedValue.Text = 0
            }
        } catch {
            $mappedValue.Text = 0
        }
    } else {
        $mappedValue.Text = 0
    }
    $mappedValue.FontSize = 32
    $mappedValue.FontWeight = "Bold"
    $mappedValue.Foreground = [System.Windows.Media.Brushes]::MediumPurple
    $mappedPanel.Children.Add($mappedValue)
    $summaryGrid.Children.Add($mappedPanel)
    
    $summaryBorder.Child = $summaryGrid
    $mainGrid.Children.Add($summaryBorder)
    
    # Data Grid
    $dataGrid = New-Object System.Windows.Controls.DataGrid
    $dataGrid.AutoGenerateColumns = $false
    $dataGrid.IsReadOnly = $true
    $dataGrid.CanUserAddRows = $false
    $dataGrid.CanUserDeleteRows = $false
    $dataGrid.CanUserResizeRows = $false
    $dataGrid.SelectionMode = "Single"
    $dataGrid.HeadersVisibility = "Column"
    $dataGrid.GridLinesVisibility = "Horizontal"
    $dataGrid.Background = [System.Windows.Media.Brushes]::White
    $dataGrid.RowBackground = [System.Windows.Media.Brushes]::White
    $dataGrid.AlternatingRowBackground = [System.Windows.Media.Brushes]::WhiteSmoke
    $dataGrid.FontSize = 13
    [System.Windows.Controls.Grid]::SetRow($dataGrid, 2)
    
    # Define columns - NO Winget columns initially
    $colSerial = New-Object System.Windows.Controls.DataGridTextColumn
    $colSerial.Header = "#"
    $colSerial.Binding = New-Object System.Windows.Data.Binding("SerialNumber")
    $colSerial.Width = 50
    $dataGrid.Columns.Add($colSerial)
    
    $colName = New-Object System.Windows.Controls.DataGridTextColumn
    $colName.Header = "Application Name"
    $colName.Binding = New-Object System.Windows.Data.Binding("ApplicationName")
    $colName.Width = 350
    $dataGrid.Columns.Add($colName)
    
    $colDevices = New-Object System.Windows.Controls.DataGridTextColumn
    $colDevices.Header = "Total Devices"
    $colDevices.Binding = New-Object System.Windows.Data.Binding("TotalDevices")
    $colDevices.Width = 120
    $dataGrid.Columns.Add($colDevices)
    
    $colVersions = New-Object System.Windows.Controls.DataGridTextColumn
    $colVersions.Header = "Unique Versions"
    $colVersions.Binding = New-Object System.Windows.Data.Binding("UniqueVersions")
    $colVersions.Width = 130
    $dataGrid.Columns.Add($colVersions)
    
    $colCommon = New-Object System.Windows.Controls.DataGridTextColumn
    $colCommon.Header = "Most Common Version"
    $colCommon.Binding = New-Object System.Windows.Data.Binding("MostCommonVersion")
    $colCommon.Width = 180
    $dataGrid.Columns.Add($colCommon)
    
    $colCount = New-Object System.Windows.Controls.DataGridTextColumn
    $colCount.Header = "Count"
    $colCount.Binding = New-Object System.Windows.Data.Binding("MostCommonCount")
    $colCount.Width = 80
    $dataGrid.Columns.Add($colCount)
    
    $colPercentage = New-Object System.Windows.Controls.DataGridTextColumn
    $colPercentage.Header = "%"
    $colPercentage.Binding = New-Object System.Windows.Data.Binding("MostCommonPercentage")
    $colPercentage.Width = 80
    $dataGrid.Columns.Add($colPercentage)
    
    # Add Deep Dive button column
    $colAction = New-Object System.Windows.Controls.DataGridTemplateColumn
    $colAction.Header = "Actions"
    $colAction.Width = 120
    
    # Create modern button template with rounded corners
    $buttonTemplate = [System.Windows.DataTemplate]::new()
    $buttonFactory = [System.Windows.FrameworkElementFactory]::new([System.Windows.Controls.Button])
    $buttonFactory.SetValue([System.Windows.Controls.Button]::ContentProperty, "Deep Dive")
    
    # Modern styling
    $bgBrush = [System.Windows.Media.BrushConverter]::new().ConvertFromString("#9B59B6")
    $buttonFactory.SetValue([System.Windows.Controls.Button]::BackgroundProperty, $bgBrush)
    $buttonFactory.SetValue([System.Windows.Controls.Button]::ForegroundProperty, [System.Windows.Media.Brushes]::White)
    $buttonFactory.SetValue([System.Windows.Controls.Button]::BorderThicknessProperty, [System.Windows.Thickness]::new(0))
    $buttonFactory.SetValue([System.Windows.Controls.Button]::PaddingProperty, [System.Windows.Thickness]::new(12, 6, 12, 6))
    $buttonFactory.SetValue([System.Windows.Controls.Button]::CursorProperty, [System.Windows.Input.Cursors]::Hand)
    $buttonFactory.SetValue([System.Windows.Controls.Button]::FontSizeProperty, 12.0)
    $buttonFactory.SetValue([System.Windows.Controls.Button]::FontWeightProperty, [System.Windows.FontWeights]::SemiBold)
    
    # Rounded corners template
    $ctrlTemplate = [System.Windows.Controls.ControlTemplate]::new([System.Windows.Controls.Button])
    $borderFactory = [System.Windows.FrameworkElementFactory]::new([System.Windows.Controls.Border])
    $borderFactory.SetValue([System.Windows.Controls.Border]::BackgroundProperty, [System.Windows.TemplateBindingExtension]::new([System.Windows.Controls.Border]::BackgroundProperty))
    $borderFactory.SetValue([System.Windows.Controls.Border]::CornerRadiusProperty, [System.Windows.CornerRadius]::new(5))
    $borderFactory.SetValue([System.Windows.Controls.Border]::PaddingProperty, [System.Windows.TemplateBindingExtension]::new([System.Windows.Controls.Border]::PaddingProperty))
    $presenterFactory = [System.Windows.FrameworkElementFactory]::new([System.Windows.Controls.ContentPresenter])
    $presenterFactory.SetValue([System.Windows.Controls.ContentPresenter]::HorizontalAlignmentProperty, [System.Windows.HorizontalAlignment]::Center)
    $presenterFactory.SetValue([System.Windows.Controls.ContentPresenter]::VerticalAlignmentProperty, [System.Windows.VerticalAlignment]::Center)
    $borderFactory.AppendChild($presenterFactory)
    $ctrlTemplate.VisualTree = $borderFactory
    $buttonFactory.SetValue([System.Windows.Controls.Button]::TemplateProperty, $ctrlTemplate)
    
    $buttonFactory.AddHandler([System.Windows.Controls.Button]::ClickEvent, [System.Windows.RoutedEventHandler]{
        param($sender, $e)
        $button = $sender
        $app = $button.DataContext
        if ($app) {
            Show-DeepDiveWindow -App $app -MappingFile $script:RationalizationMappingFile -OutputBox $OutputBox -LogFile $LogFile -DataGrid $dataGrid
        }
    })
    $buttonTemplate.VisualTree = $buttonFactory
    $colAction.CellTemplate = $buttonTemplate
    $dataGrid.Columns.Add($colAction)
    
    # Set data source
    $dataGrid.ItemsSource = $RationalizationData
    
    # Handle double-click to show version breakdown
    $dataGrid.Add_MouseDoubleClick({
        param($sender, $e)
        $selectedApp = $dataGrid.SelectedItem
        if ($selectedApp) {
            Show-VersionBreakdownWindow -App $selectedApp
        }
    })
    
    # Handle right-click for Deep Dive
    $dataGrid.Add_MouseRightButtonUp({
        param($sender, $e)
        $selectedApp = $dataGrid.SelectedItem
        if ($selectedApp) {
            $contextMenu = New-Object System.Windows.Controls.ContextMenu
            
            $menuItem = New-Object System.Windows.Controls.MenuItem
            $menuItem.Header = "Deep Dive (Map to Winget)"
            $menuItem.Add_Click({
                Show-DeepDiveWindow -App $selectedApp -MappingFile $script:RationalizationMappingFile -OutputBox $OutputBox -LogFile $LogFile -DataGrid $dataGrid
            })
            
            $contextMenu.Items.Add($menuItem)
            $dataGrid.ContextMenu = $contextMenu
        }
    })
    
    $mainGrid.Children.Add($dataGrid)
    
    # Footer
    $footerBorder = New-Object System.Windows.Controls.Border
    $footerBorder.Background = [System.Windows.Media.Brushes]::White
    $footerBorder.CornerRadius = 4
    $footerBorder.Padding = New-Object System.Windows.Thickness(15)
    $footerBorder.Margin = New-Object System.Windows.Thickness(0, 20, 0, 0)
    [System.Windows.Controls.Grid]::SetRow($footerBorder, 3)
    
    $footerText = New-Object System.Windows.Controls.TextBlock
    $footerText.Text = "Double-click: View version details | Right-click: Deep Dive analysis with Winget"
    $footerText.FontSize = 13
    $footerText.Foreground = [System.Windows.Media.Brushes]::Gray
    $footerText.FontStyle = "Italic"
    $footerText.HorizontalAlignment = "Center"
    
    $footerBorder.Child = $footerText
    $mainGrid.Children.Add($footerBorder)
    
    $window.Content = $mainGrid
    $window.ShowDialog() | Out-Null
}

function Show-VersionBreakdownWindow {
    param($App)
    
    $window = New-Object System.Windows.Window
    $window.Title = "Version Breakdown - $($App.ApplicationName)"
    $window.Width = 700
    $window.Height = 550
    $window.WindowStartupLocation = "CenterScreen"
    $window.Background = [System.Windows.Media.Brushes]::WhiteSmoke
    
    $grid = New-Object System.Windows.Controls.Grid
    $grid.Margin = New-Object System.Windows.Thickness(20)
    
    $row1 = New-Object System.Windows.Controls.RowDefinition
    $row1.Height = [System.Windows.GridLength]::Auto
    $row2 = New-Object System.Windows.Controls.RowDefinition
    $row2.Height = New-Object System.Windows.GridLength(1, [System.Windows.GridUnitType]::Star)
    $row3 = New-Object System.Windows.Controls.RowDefinition
    $row3.Height = [System.Windows.GridLength]::Auto
    
    $grid.RowDefinitions.Add($row1)
    $grid.RowDefinitions.Add($row2)
    $grid.RowDefinitions.Add($row3)
    
    # Header
    $headerBorder = New-Object System.Windows.Controls.Border
    $headerBorder.Background = [System.Windows.Media.Brushes]::White
    $headerBorder.CornerRadius = 8
    $headerBorder.Padding = New-Object System.Windows.Thickness(20)
    $headerBorder.Margin = New-Object System.Windows.Thickness(0, 0, 0, 20)
    [System.Windows.Controls.Grid]::SetRow($headerBorder, 0)
    
    $headerStack = New-Object System.Windows.Controls.StackPanel
    
    $header = New-Object System.Windows.Controls.TextBlock
    $header.Text = $App.ApplicationName
    $header.FontSize = 22
    $header.FontWeight = "Bold"
    $header.Foreground = [System.Windows.Media.Brushes]::DarkSlateGray
    $headerStack.Children.Add($header)
    
    $subHeader = New-Object System.Windows.Controls.TextBlock
    $subHeader.Text = "Total: $($App.TotalDevices) devices across $($App.UniqueVersions) versions"
    $subHeader.FontSize = 14
    $subHeader.Foreground = [System.Windows.Media.Brushes]::Gray
    $subHeader.Margin = New-Object System.Windows.Thickness(0, 5, 0, 0)
    $headerStack.Children.Add($subHeader)
    
    $headerBorder.Child = $headerStack
    $grid.Children.Add($headerBorder)
    
    # Version DataGrid
    $versionGrid = New-Object System.Windows.Controls.DataGrid
    $versionGrid.AutoGenerateColumns = $false
    $versionGrid.IsReadOnly = $true
    $versionGrid.CanUserAddRows = $false
    $versionGrid.Background = [System.Windows.Media.Brushes]::White
    $versionGrid.AlternatingRowBackground = [System.Windows.Media.Brushes]::WhiteSmoke
    $versionGrid.FontSize = 13
    [System.Windows.Controls.Grid]::SetRow($versionGrid, 1)
    
    $vcol1 = New-Object System.Windows.Controls.DataGridTextColumn
    $vcol1.Header = "Version"
    $vcol1.Binding = New-Object System.Windows.Data.Binding("Version")
    $vcol1.Width = 250
    $versionGrid.Columns.Add($vcol1)
    
    $vcol2 = New-Object System.Windows.Controls.DataGridTextColumn
    $vcol2.Header = "Device Count"
    $vcol2.Binding = New-Object System.Windows.Data.Binding("DeviceCount")
    $vcol2.Width = 150
    $versionGrid.Columns.Add($vcol2)
    
    $vcol3 = New-Object System.Windows.Controls.DataGridTextColumn
    $vcol3.Header = "Percentage"
    $vcol3.Binding = New-Object System.Windows.Data.Binding("Percentage")
    $vcol3.Width = 120
    $versionGrid.Columns.Add($vcol3)
    
    $versionGrid.ItemsSource = $App.VersionBreakdown
    $grid.Children.Add($versionGrid)
    
    # Close button
    $closeButton = New-Object System.Windows.Controls.Button
    $closeButton.Content = "Close"
    $closeButton.Width = 100
    $closeButton.Height = 35
    $closeButton.Margin = New-Object System.Windows.Thickness(0, 20, 0, 0)
    $closeButton.Background = [System.Windows.Media.Brushes]::DodgerBlue
    $closeButton.Foreground = [System.Windows.Media.Brushes]::White
    $closeButton.FontSize = 14
    $closeButton.FontWeight = "SemiBold"
    $closeButton.Cursor = "Hand"
    $closeButton.Add_Click({ $window.Close() })
    [System.Windows.Controls.Grid]::SetRow($closeButton, 2)
    
    $grid.Children.Add($closeButton)
    
    $window.Content = $grid
    $window.ShowDialog() | Out-Null
}

function Show-DeepDiveWindow {
    param(
        $App,
        [string]$MappingFile,
        [System.Windows.Controls.TextBox]$OutputBox,
        [string]$LogFile,
        $DataGrid
    )
    
    # Create Deep Dive window
    $window = New-Object System.Windows.Window
    $window.Title = "Deep Dive - $($App.ApplicationName)"
    $window.Width = 900
    $window.Height = 700
    $window.WindowStartupLocation = "CenterScreen"
    $window.Background = [System.Windows.Media.Brushes]::WhiteSmoke
    
    $mainGrid = New-Object System.Windows.Controls.Grid
    $mainGrid.Margin = New-Object System.Windows.Thickness(20)
    
    # Define rows
    $row1 = New-Object System.Windows.Controls.RowDefinition
    $row1.Height = [System.Windows.GridLength]::Auto
    $row2 = New-Object System.Windows.Controls.RowDefinition
    $row2.Height = [System.Windows.GridLength]::Auto
    $row3 = New-Object System.Windows.Controls.RowDefinition
    $row3.Height = New-Object System.Windows.GridLength(1, [System.Windows.GridUnitType]::Star)
    $row4 = New-Object System.Windows.Controls.RowDefinition
    $row4.Height = [System.Windows.GridLength]::Auto
    $row5 = New-Object System.Windows.Controls.RowDefinition
    $row5.Height = [System.Windows.GridLength]::Auto
    
    $mainGrid.RowDefinitions.Add($row1)
    $mainGrid.RowDefinitions.Add($row2)
    $mainGrid.RowDefinitions.Add($row3)
    $mainGrid.RowDefinitions.Add($row4)
    $mainGrid.RowDefinitions.Add($row5)
    
    # Header
    $headerBorder = New-Object System.Windows.Controls.Border
    $headerBorder.Background = [System.Windows.Media.Brushes]::White
    $headerBorder.CornerRadius = 8
    $headerBorder.Padding = New-Object System.Windows.Thickness(20)
    $headerBorder.Margin = New-Object System.Windows.Thickness(0, 0, 0, 15)
    [System.Windows.Controls.Grid]::SetRow($headerBorder, 0)
    
    $headerStack = New-Object System.Windows.Controls.StackPanel
    
    $headerText = New-Object System.Windows.Controls.TextBlock
    $headerText.Text = "Deep Dive Analysis"
    $headerText.FontSize = 22
    $headerText.FontWeight = "Bold"
    $headerText.Foreground = [System.Windows.Media.Brushes]::DarkSlateGray
    $headerStack.Children.Add($headerText)
    
    $appNameText = New-Object System.Windows.Controls.TextBlock
    $appNameText.Text = $App.ApplicationName
    $appNameText.FontSize = 16
    $appNameText.Foreground = [System.Windows.Media.Brushes]::Gray
    $appNameText.Margin = New-Object System.Windows.Thickness(0, 5, 0, 0)
    $headerStack.Children.Add($appNameText)
    
    $headerBorder.Child = $headerStack
    $mainGrid.Children.Add($headerBorder)
    
    # Search Section
    $searchBorder = New-Object System.Windows.Controls.Border
    $searchBorder.Background = [System.Windows.Media.Brushes]::White
    $searchBorder.CornerRadius = 8
    $searchBorder.Padding = New-Object System.Windows.Thickness(15)
    $searchBorder.Margin = New-Object System.Windows.Thickness(0, 0, 0, 15)
    [System.Windows.Controls.Grid]::SetRow($searchBorder, 1)
    
    $searchStack = New-Object System.Windows.Controls.StackPanel
    
    $searchLabel = New-Object System.Windows.Controls.TextBlock
    $searchLabel.Text = "Step 1: Search Winget Repository"
    $searchLabel.FontSize = 14
    $searchLabel.FontWeight = "SemiBold"
    $searchLabel.Foreground = [System.Windows.Media.Brushes]::DarkSlateGray
    $searchLabel.Margin = New-Object System.Windows.Thickness(0, 0, 0, 10)
    $searchStack.Children.Add($searchLabel)
    
    $searchGrid = New-Object System.Windows.Controls.Grid
    $scol1 = New-Object System.Windows.Controls.ColumnDefinition
    $scol1.Width = New-Object System.Windows.GridLength(1, [System.Windows.GridUnitType]::Star)
    $scol2 = New-Object System.Windows.Controls.ColumnDefinition
    $scol2.Width = [System.Windows.GridLength]::Auto
    $searchGrid.ColumnDefinitions.Add($scol1)
    $searchGrid.ColumnDefinitions.Add($scol2)
    
    $searchBox = New-Object System.Windows.Controls.TextBox
    $searchBox.Text = $App.ApplicationName
    $searchBox.FontSize = 14
    $searchBox.Padding = New-Object System.Windows.Thickness(10)
    $searchBox.Margin = New-Object System.Windows.Thickness(0, 0, 10, 0)
    [System.Windows.Controls.Grid]::SetColumn($searchBox, 0)
    $searchGrid.Children.Add($searchBox)
    
    $searchButton = New-Object System.Windows.Controls.Button
    $searchButton.Content = "Search Winget"
    $searchButton.Width = 150
    $searchButton.Height = 38
    $searchButton.Background = [System.Windows.Media.Brushes]::DodgerBlue
    $searchButton.Foreground = [System.Windows.Media.Brushes]::White
    $searchButton.FontSize = 14
    $searchButton.FontWeight = "SemiBold"
    $searchButton.Cursor = "Hand"
    [System.Windows.Controls.Grid]::SetColumn($searchButton, 1)
    $searchGrid.Children.Add($searchButton)
    
    $searchStack.Children.Add($searchGrid)
    $searchBorder.Child = $searchStack
    $mainGrid.Children.Add($searchBorder)
    
    # Results Section
    $resultsBorder = New-Object System.Windows.Controls.Border
    $resultsBorder.Background = [System.Windows.Media.Brushes]::White
    $resultsBorder.CornerRadius = 8
    $resultsBorder.Padding = New-Object System.Windows.Thickness(15)
    $resultsBorder.Margin = New-Object System.Windows.Thickness(0, 0, 0, 15)
    [System.Windows.Controls.Grid]::SetRow($resultsBorder, 2)
    
    $resultsStack = New-Object System.Windows.Controls.StackPanel
    
    $resultsLabel = New-Object System.Windows.Controls.TextBlock
    $resultsLabel.Text = "Step 2: Select Matching Winget Package"
    $resultsLabel.FontSize = 14
    $resultsLabel.FontWeight = "SemiBold"
    $resultsLabel.Foreground = [System.Windows.Media.Brushes]::DarkSlateGray
    $resultsLabel.Margin = New-Object System.Windows.Thickness(0, 0, 0, 10)
    $resultsStack.Children.Add($resultsLabel)
    
    $resultsDataGrid = New-Object System.Windows.Controls.DataGrid
    $resultsDataGrid.AutoGenerateColumns = $false
    $resultsDataGrid.IsReadOnly = $true
    $resultsDataGrid.CanUserAddRows = $false
    $resultsDataGrid.Background = [System.Windows.Media.Brushes]::White
    $resultsDataGrid.SelectionMode = "Single"
    $resultsDataGrid.FontSize = 13
    
    $col1 = New-Object System.Windows.Controls.DataGridTextColumn
    $col1.Header = "Package ID"
    $col1.Binding = New-Object System.Windows.Data.Binding("Id")
    $col1.Width = 250
    $resultsDataGrid.Columns.Add($col1)
    
    $col2 = New-Object System.Windows.Controls.DataGridTextColumn
    $col2.Header = "Name"
    $col2.Binding = New-Object System.Windows.Data.Binding("Name")
    $col2.Width = 300
    $resultsDataGrid.Columns.Add($col2)
    
    $col3 = New-Object System.Windows.Controls.DataGridTextColumn
    $col3.Header = "Version"
    $col3.Binding = New-Object System.Windows.Data.Binding("Version")
    $col3.Width = 150
    $resultsDataGrid.Columns.Add($col3)
    
    $resultsStack.Children.Add($resultsDataGrid)
    $resultsBorder.Child = $resultsStack
    $mainGrid.Children.Add($resultsBorder)
    
    # Analysis Section
    $analysisBorder = New-Object System.Windows.Controls.Border
    $analysisBorder.Background = [System.Windows.Media.Brushes]::LightYellow
    $analysisBorder.CornerRadius = 8
    $analysisBorder.Padding = New-Object System.Windows.Thickness(15)
    $analysisBorder.Margin = New-Object System.Windows.Thickness(0, 0, 0, 15)
    $analysisBorder.Visibility = "Collapsed"
    [System.Windows.Controls.Grid]::SetRow($analysisBorder, 3)
    
    $analysisStack = New-Object System.Windows.Controls.StackPanel
    
    $analysisTitle = New-Object System.Windows.Controls.TextBlock
    $analysisTitle.Text = "Analysis & Recommendation"
    $analysisTitle.FontSize = 14
    $analysisTitle.FontWeight = "Bold"
    $analysisTitle.Foreground = [System.Windows.Media.Brushes]::DarkGoldenrod
    $analysisTitle.Margin = New-Object System.Windows.Thickness(0, 0, 0, 10)
    $analysisStack.Children.Add($analysisTitle)
    
    $analysisText = New-Object System.Windows.Controls.TextBlock
    $analysisText.TextWrapping = "Wrap"
    $analysisText.FontSize = 13
    $analysisText.Foreground = [System.Windows.Media.Brushes]::DarkSlateGray
    $analysisStack.Children.Add($analysisText)
    
    $analysisBorder.Child = $analysisStack
    $mainGrid.Children.Add($analysisBorder)
    
    # Button Panel
    $buttonPanel = New-Object System.Windows.Controls.StackPanel
    $buttonPanel.Orientation = "Horizontal"
    $buttonPanel.HorizontalAlignment = "Right"
    [System.Windows.Controls.Grid]::SetRow($buttonPanel, 4)
    
    $saveButton = New-Object System.Windows.Controls.Button
    $saveButton.Content = "Save Mapping"
    $saveButton.Width = 120
    $saveButton.Height = 38
    $saveButton.Background = [System.Windows.Media.Brushes]::Green
    $saveButton.Foreground = [System.Windows.Media.Brushes]::White
    $saveButton.FontSize = 14
    $saveButton.FontWeight = "SemiBold"
    $saveButton.Cursor = "Hand"
    $saveButton.Margin = New-Object System.Windows.Thickness(0, 0, 10, 0)
    $saveButton.IsEnabled = $false
    $buttonPanel.Children.Add($saveButton)
    
    $cancelButton = New-Object System.Windows.Controls.Button
    $cancelButton.Content = "Cancel"
    $cancelButton.Width = 100
    $cancelButton.Height = 38
    $cancelButton.Background = [System.Windows.Media.Brushes]::Gray
    $cancelButton.Foreground = [System.Windows.Media.Brushes]::White
    $cancelButton.FontSize = 14
    $cancelButton.FontWeight = "SemiBold"
    $cancelButton.Cursor = "Hand"
    $cancelButton.Add_Click({ $window.Close() })
    $buttonPanel.Children.Add($cancelButton)
    
    $mainGrid.Children.Add($buttonPanel)
    
    # Search button click event
    $searchButton.Add_Click({
        $searchButton.IsEnabled = $false
        $searchButton.Content = "Searching..."
        $resultsDataGrid.ItemsSource = $null
        
        $searchQuery = $searchBox.Text
        
        try {
            # Try multiple search strategies
            $searchStrategies = @(
                $searchQuery,                                    # Original
                ($searchQuery -replace '\s+', ''),              # No spaces
                ($searchQuery -replace '\s+', '.'),             # Spaces to dots
                ($searchQuery -split '\s+')[0]                  # First word only
            ) | Select-Object -Unique
            
            $packages = @()
            
            foreach ($strategy in $searchStrategies) {
                if ($packages.Count -ge 50) { break }
                
                Write-Host "Trying search: $strategy"
                $searchResults = winget search $strategy --accept-source-agreements 2>&1 | Out-String
                
                # Parse results
                $lines = $searchResults -split "`n"
                $foundHeader = $false
                
                foreach ($line in $lines) {
                    if ($line -match "^Name\s+Id\s+Version") {
                        $foundHeader = $true
                        continue
                    }
                    
                    if ($foundHeader -and $line.Trim() -ne "" -and $line -notmatch "^-+" -and $packages.Count -lt 50) {
                        # Parse the line (Name, Id, Version are separated by spaces)
                        if ($line -match "^(.+?)\s{2,}([\w\.-]+\.\w+[\w\.-]*)\s+(.+)$") {
                            $newPackage = [PSCustomObject]@{
                                Name = $matches[1].Trim()
                                Id = $matches[2].Trim()
                                Version = $matches[3].Trim()
                            }
                            # Avoid duplicates
                            if (-not ($packages | Where-Object { $_.Id -eq $newPackage.Id })) {
                                $packages += $newPackage
                            }
                        }
                    }
                }
                
                # If we found results, no need to try more strategies
                if ($packages.Count -gt 0) { break }
            }
            
            if ($packages.Count -eq 0) {
                [System.Windows.MessageBox]::Show("No packages found for '$searchQuery'. Try a different search term.", "No Results", "OK", "Information")
            } else {
                $resultsDataGrid.ItemsSource = $packages
                Write-Host "Found $($packages.Count) packages"
            }
        }
        catch {
            [System.Windows.MessageBox]::Show("Error searching Winget: $_", "Search Error", "OK", "Error")
            Write-Host "Error: $_"
        }
        finally {
            $searchButton.IsEnabled = $true
            $searchButton.Content = "Search Winget"
        }
    })
    
    # Results selection changed event
    $resultsDataGrid.Add_SelectionChanged({
        $selectedPackage = $resultsDataGrid.SelectedItem
        if ($selectedPackage) {
            # Get detailed info about selected package
            try {
                Write-Host "Getting details for: $($selectedPackage.Id)"
                $detailOutput = winget show --id $selectedPackage.Id --exact 2>&1 | Out-String
                
                # Extract version from details
                $latestVersion = "Unknown"
                if ($detailOutput -match "Version:\s+(.+)") {
                    $latestVersion = $matches[1].Trim()
                }
                
                # Compare with environment versions
                $mostCommonVersion = $App.MostCommonVersion
                $totalDevices = $App.TotalDevices
                $uniqueVersions = $App.UniqueVersions
                
                # Generate recommendation
                $recommendation = ""
                if ($latestVersion -ne "Unknown") {
                    if ($uniqueVersions -gt 3) {
                        $recommendation = "HIGH PRIORITY: This application has $uniqueVersions different versions across $totalDevices devices.`n`n"
                    } else {
                        $recommendation = "MODERATE PRIORITY: This application has $uniqueVersions versions across $totalDevices devices.`n`n"
                    }
                    
                    $recommendation += "Winget Package: $($selectedPackage.Id)`n"
                    $recommendation += "Latest Available Version: $latestVersion`n"
                    $recommendation += "Most Common in Environment: $mostCommonVersion ($($App.MostCommonCount) devices, $($App.MostCommonPercentage)%)`n`n"
                    
                    if ($mostCommonVersion -eq $latestVersion) {
                        $recommendation += "RECOMMENDATION: Most devices are already on the latest version. Focus on standardizing the remaining devices."
                    } elseif ($mostCommonVersion -lt $latestVersion) {
                        $recommendation += "RECOMMENDATION: Update devices to version $latestVersion for latest features and security patches."
                    } else {
                        $recommendation += "RECOMMENDATION: Most common version ($mostCommonVersion) is newer than Winget's latest ($latestVersion). Verify version numbers or check for beta releases."
                    }
                }
                
                $analysisText.Text = $recommendation
                $analysisBorder.Visibility = "Visible"
                $saveButton.IsEnabled = $true
                
            }
            catch {
                [System.Windows.MessageBox]::Show("Error getting package details: $_", "Error", "OK", "Error")
            }
        }
    })
    
    # Save button click event
    $saveButton.Add_Click({
        $selectedPackage = $resultsDataGrid.SelectedItem
        if ($selectedPackage) {
            try {
                # Get latest version
                $detailOutput = winget show --id $selectedPackage.Id --exact 2>&1 | Out-String
                $latestVersion = "Unknown"
                if ($detailOutput -match "Version:\s+(.+)") {
                    $latestVersion = $matches[1].Trim()
                }
                
                # Load existing mappings
                $mappings = @()
                if (Test-Path $MappingFile) {
                    $jsonContent = Get-Content $MappingFile | ConvertFrom-Json
                    # Ensure it's always an array
                    if ($jsonContent -is [Array]) {
                        $mappings = [System.Collections.ArrayList]@($jsonContent)
                    } else {
                        $mappings = [System.Collections.ArrayList]@($jsonContent)
                    }
                } else {
                    $mappings = [System.Collections.ArrayList]@()
                }
                
                # Remove existing mapping for this app OR this WingetID (no duplicates)
                $itemsToRemove = $mappings | Where-Object { 
                    $_.ApplicationName -eq $App.ApplicationName -or $_.WingetID -eq $selectedPackage.Id 
                }
                foreach ($item in $itemsToRemove) {
                    $mappings.Remove($item) | Out-Null
                }
                
                # Add new mapping
                $newMapping = [PSCustomObject]@{
                    ApplicationName = $App.ApplicationName
                    WingetID = $selectedPackage.Id
                    LatestVersion = $latestVersion
                    LastChecked = (Get-Date -Format "yyyy-MM-dd HH:mm:ss")
                }
                
                $mappings.Add($newMapping) | Out-Null
                
                # Ensure directory exists
                $mappingDir = Split-Path $MappingFile -Parent
                if (-not (Test-Path $mappingDir)) {
                    New-Item -Path $mappingDir -ItemType Directory -Force | Out-Null
                }
                
                # Save to file as array
                @($mappings.ToArray()) | ConvertTo-Json | Out-File $MappingFile -Encoding UTF8
                
                Write-Host "Mapping saved: $($App.ApplicationName) -> $($selectedPackage.Id)"
                
                # Refresh the DataGrid in parent window if possible
                if ($DataGrid) {
                    $DataGrid.Items.Refresh()
                }
                
                [System.Windows.MessageBox]::Show("Mapping saved successfully!`n`nApplication: $($App.ApplicationName)`nWinget ID: $($selectedPackage.Id)`nVersion: $latestVersion", "Success", "OK", "Information")
                
                $window.Close()
            }
            catch {
                [System.Windows.MessageBox]::Show("Error saving mapping: $_", "Error", "OK", "Error")
            }
        }
    })
    
    # Trigger search automatically when window loads
    $window.Add_Loaded({
        $searchButton.RaiseEvent([System.Windows.RoutedEventArgs]::new([System.Windows.Controls.Button]::ClickEvent))
    })
    
    $window.Content = $mainGrid
    $window.ShowDialog() | Out-Null
}

Export-ModuleMember -Function Show-IntuneRationalizationWindow, Show-VersionBreakdownWindow, Show-DeepDiveWindow