# AnalyzeAppTools.psm1 - Helper functions for app analysis

Import-Module (Join-Path $PSScriptRoot "..\WingetTools\WingetFunctions.psm1")

function Write-Log {
    param ([string]$Message)
    # Use ProgramData for writable logs (MSIX-compatible)
    $logDir = "C:\ProgramData\AppPackMate\Logs"
    if (-not (Test-Path $logDir)) {
        New-Item -Path $logDir -ItemType Directory -Force | Out-Null
    }
    $logFile = Join-Path $logDir "AnalyzeAppTools.log"
    $timestamp = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
    "$timestamp - $Message" | Out-File -FilePath $logFile -Append -Encoding utf8
}

function Show-TextWindow {
    param($title, $text)
    Add-Type -AssemblyName PresentationFramework
    
    $xamlTextWin = @"
<Window xmlns='http://schemas.microsoft.com/winfx/2006/xaml/presentation'
        Title='$title' Height='700' Width='900' WindowStartupLocation='CenterScreen' 
        Background='#F5F5F5' FontFamily='Segoe UI'>
    <Grid Margin='0'>
        <Grid.RowDefinitions>
            <RowDefinition Height='Auto'/>
            <RowDefinition Height='*'/>
            <RowDefinition Height='Auto'/>
        </Grid.RowDefinitions>
        
        <!-- Header -->
        <Border Grid.Row='0' Background='#3498DB' Padding='20,15'>
            <TextBlock Text='$title' FontSize='18' FontWeight='Bold' Foreground='White'/>
        </Border>
        
        <!-- Content -->
        <Border Grid.Row='1' Background='White' Margin='0'>
            <TextBox Name='TextBoxContent' IsReadOnly='True' TextWrapping='Wrap' 
                     VerticalScrollBarVisibility='Auto' AcceptsReturn='True'
                     Background='White' BorderThickness='0' 
                     FontFamily='Consolas' FontSize='13' Foreground='#2C3E50'
                     Padding='20'/>
        </Border>
        
        <!-- Footer -->
        <Border Grid.Row='2' Background='#ECF0F1' Padding='15' BorderBrush='#BDC3C7' BorderThickness='0,1,0,0'>
            <Button Content='Close' Width='100' Height='35' HorizontalAlignment='Right'
                    Background='#95A5A6' Foreground='White' BorderThickness='0' 
                    Cursor='Hand' FontSize='13' Name='CloseBtn'>
                <Button.Style>
                    <Style TargetType='Button'>
                        <Setter Property='Background' Value='#95A5A6'/>
                        <Setter Property='Template'>
                            <Setter.Value>
                                <ControlTemplate TargetType='Button'>
                                    <Border Background='{TemplateBinding Background}' CornerRadius='4' Padding='15,8'>
                                        <ContentPresenter HorizontalAlignment='Center' VerticalAlignment='Center'/>
                                    </Border>
                                </ControlTemplate>
                            </Setter.Value>
                        </Setter>
                        <Style.Triggers>
                            <Trigger Property='IsMouseOver' Value='True'>
                                <Setter Property='Background' Value='#7F8C8D'/>
                            </Trigger>
                        </Style.Triggers>
                    </Style>
                </Button.Style>
            </Button>
        </Border>
    </Grid>
</Window>
"@
    
    $reader = (New-Object System.Xml.XmlNodeReader ([xml]$xamlTextWin))
    $win = [Windows.Markup.XamlReader]::Load($reader)
    $textBox = $win.FindName("TextBoxContent")
    $closeBtn = $win.FindName("CloseBtn")
    
    $textBox.Dispatcher.Invoke([action]{ $textBox.Text = $text })
    $closeBtn.Add_Click({ $win.Close() })
    
    $win.ShowDialog() | Out-Null
}

function Clean-ReleaseNoteOutput {
    param([string]$rawOutput)
    $lines = $rawOutput -split "`r?`n"
    $filteredLines = $lines | Where-Object {
        ($_ -notmatch '^[\s\-\/|]+$') -and ($_.Trim() -ne "")
    }
    return $filteredLines -join "`n"
}

Export-ModuleMember -Function Show-TextWindow, Clean-ReleaseNoteOutput, Write-Log