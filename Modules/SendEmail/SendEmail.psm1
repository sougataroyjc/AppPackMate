# SendEmail.psm1 - Email functionality for notifying app owners

function Send-AppUpdateEmail {
    param(
        [Parameter(Mandatory=$true)]
        [string]$AppOwner,
        
        [Parameter(Mandatory=$true)]
        [string]$ApplicationName,
        
        [Parameter(Mandatory=$true)]
        [string]$OlderVersion,
        
        [Parameter(Mandatory=$true)]
        [string]$LatestVersion
    )
    
    # Build email subject and body
    $subject = "Application Requires Update, please raise packaging request"
    
    $mailBody = @"
Hi,

This is to inform you that $ApplicationName is updated from $OlderVersion to $LatestVersion. Requesting you to please review the latest version of app and raise a packaging request.

Regards,
Application Packaging Team
"@
    
    # Try to use Outlook first
    try {
        Write-EmailLog "Attempting to open Outlook for $ApplicationName"
        
        # Check if Outlook is available
        $outlook = New-Object -ComObject Outlook.Application -ErrorAction Stop
        
        # Create a new mail item
        $mail = $outlook.CreateItem(0)  # 0 = olMailItem
        
        # Set recipient
        $mail.To = $AppOwner
        
        # Set subject
        $mail.Subject = $subject
        
        # Set body
        $mail.Body = $mailBody
        
        # Display the email (doesn't send automatically)
        $mail.Display()
        
        Write-EmailLog "Outlook email draft opened successfully for $ApplicationName to $AppOwner"
        return $true
    }
    catch {
        Write-EmailLog "Outlook not available on this machine: $_"
        Write-EmailLog "Opening draft email window instead for $ApplicationName"
        
        # Fallback: Show email in a custom window
        Show-EmailDraftWindow -To $AppOwner -Subject $subject -Body $mailBody -AppName $ApplicationName
        
        return $true
    }
}

function Show-EmailDraftWindow {
    param(
        [string]$To,
        [string]$Subject,
        [string]$Body,
        [string]$AppName
    )
    
    Add-Type -AssemblyName PresentationFramework
    
    $xamlEmailWindow = @"
<Window xmlns='http://schemas.microsoft.com/winfx/2006/xaml/presentation'
        Title='Email Draft - $AppName' Height='600' Width='800' WindowStartupLocation='CenterScreen' 
        Background='#F5F5F5' FontFamily='Segoe UI'>
    <Grid Margin='0'>
        <Grid.RowDefinitions>
            <RowDefinition Height='Auto'/>
            <RowDefinition Height='Auto'/>
            <RowDefinition Height='Auto'/>
            <RowDefinition Height='*'/>
            <RowDefinition Height='Auto'/>
        </Grid.RowDefinitions>
        
        <!-- Header -->
        <Border Grid.Row='0' Background='#E67E22' Padding='20,15'>
            <StackPanel>
                <TextBlock Text='Email Draft' FontSize='18' FontWeight='Bold' Foreground='White'/>
                <TextBlock Text='Outlook is not available - Email details displayed below' FontSize='12' Foreground='White' Opacity='0.9' Margin='0,3,0,0'/>
            </StackPanel>
        </Border>
        
        <!-- To Field -->
        <Border Grid.Row='1' Background='White' Padding='20,15' BorderBrush='#E0E0E0' BorderThickness='0,0,0,1'>
            <Grid>
                <Grid.ColumnDefinitions>
                    <ColumnDefinition Width='80'/>
                    <ColumnDefinition Width='*'/>
                </Grid.ColumnDefinitions>
                <TextBlock Grid.Column='0' Text='To:' FontWeight='SemiBold' FontSize='14' Foreground='#2C3E50' VerticalAlignment='Center'/>
                <TextBox Grid.Column='1' Name='ToBox' Text='$To' FontSize='14' Foreground='#2C3E50' 
                         Background='#F8F9FA' BorderThickness='1' BorderBrush='#BDC3C7' Padding='8,5' IsReadOnly='True'/>
            </Grid>
        </Border>
        
        <!-- Subject Field -->
        <Border Grid.Row='2' Background='White' Padding='20,15' BorderBrush='#E0E0E0' BorderThickness='0,0,0,1'>
            <Grid>
                <Grid.ColumnDefinitions>
                    <ColumnDefinition Width='80'/>
                    <ColumnDefinition Width='*'/>
                </Grid.ColumnDefinitions>
                <TextBlock Grid.Column='0' Text='Subject:' FontWeight='SemiBold' FontSize='14' Foreground='#2C3E50' VerticalAlignment='Center'/>
                <TextBox Grid.Column='1' Name='SubjectBox' Text='$Subject' FontSize='14' Foreground='#2C3E50' 
                         Background='#F8F9FA' BorderThickness='1' BorderBrush='#BDC3C7' Padding='8,5' IsReadOnly='True'/>
            </Grid>
        </Border>
        
        <!-- Body Field -->
        <Border Grid.Row='3' Background='White' Padding='20'>
            <Grid>
                <Grid.RowDefinitions>
                    <RowDefinition Height='Auto'/>
                    <RowDefinition Height='*'/>
                </Grid.RowDefinitions>
                <TextBlock Grid.Row='0' Text='Message Body:' FontWeight='SemiBold' FontSize='14' Foreground='#2C3E50' Margin='0,0,0,10'/>
                <TextBox Grid.Row='1' Name='BodyBox' TextWrapping='Wrap' AcceptsReturn='True'
                         VerticalScrollBarVisibility='Auto' FontSize='13' Foreground='#2C3E50'
                         Background='#F8F9FA' BorderThickness='1' BorderBrush='#BDC3C7' Padding='10' IsReadOnly='True'/>
            </Grid>
        </Border>
        
        <!-- Footer with Buttons -->
        <Border Grid.Row='4' Background='#ECF0F1' Padding='20,15' BorderBrush='#BDC3C7' BorderThickness='0,1,0,0'>
            <Grid>
                <StackPanel Orientation='Horizontal' HorizontalAlignment='Left'>
                    <TextBlock Text='Note: Outlook is not installed on this machine.' FontSize='12' Foreground='#7F8C8D' VerticalAlignment='Center'/>
                </StackPanel>
                <StackPanel Orientation='Horizontal' HorizontalAlignment='Right'>
                    <Button Content='Copy Email Details' Name='CopyBtn' Width='140' Height='35' Margin='0,0,10,0'
                            Background='#3498DB' Foreground='White' BorderThickness='0' 
                            Cursor='Hand' FontSize='13' FontWeight='SemiBold'>
                        <Button.Style>
                            <Style TargetType='Button'>
                                <Setter Property='Background' Value='#3498DB'/>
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
                                        <Setter Property='Background' Value='#2980B9'/>
                                    </Trigger>
                                </Style.Triggers>
                            </Style>
                        </Button.Style>
                    </Button>
                    <Button Content='Close' Name='CloseBtn' Width='100' Height='35'
                            Background='#95A5A6' Foreground='White' BorderThickness='0' 
                            Cursor='Hand' FontSize='13' FontWeight='SemiBold'>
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
                </StackPanel>
            </Grid>
        </Border>
    </Grid>
</Window>
"@
    
    try {
        $reader = (New-Object System.Xml.XmlNodeReader ([xml]$xamlEmailWindow))
        $win = [Windows.Markup.XamlReader]::Load($reader)
        
        $toBox = $win.FindName("ToBox")
        $subjectBox = $win.FindName("SubjectBox")
        $bodyBox = $win.FindName("BodyBox")
        $copyBtn = $win.FindName("CopyBtn")
        $closeBtn = $win.FindName("CloseBtn")
        
        # Set the body text
        $bodyBox.Text = $Body
        
        # Copy button click handler
        $copyBtn.Add_Click({
            $clipboardText = @"
To: $To
Subject: $Subject

$Body
"@
            [System.Windows.Clipboard]::SetText($clipboardText)
            $copyBtn.Content = "Copied!"
            $copyBtn.Background = "#27AE60"
            
            # Reset button text after 2 seconds
            $timer = New-Object System.Windows.Threading.DispatcherTimer
            $timer.Interval = [TimeSpan]::FromSeconds(2)
            $timer.Add_Tick({
                $copyBtn.Content = "Copy Email Details"
                $copyBtn.Background = "#3498DB"
                $timer.Stop()
            })
            $timer.Start()
        })
        
        # Close button click handler
        $closeBtn.Add_Click({
            $win.Close()
        })
        
        Write-EmailLog "Email draft window displayed for $AppName"
        $win.ShowDialog() | Out-Null
    }
    catch {
        Write-EmailLog "Error showing email draft window: $_"
        [System.Windows.MessageBox]::Show("Error displaying email draft: $_", "Error", "OK", "Error")
    }
}

function Write-EmailLog {
    param ([string]$Message)
    $logDir = Join-Path $PSScriptRoot "..\..\Logs"
    if (-not (Test-Path $logDir)) {
        New-Item -Path $logDir -ItemType Directory | Out-Null
    }
    $logFile = Join-Path $logDir "SendEmail.log"
    $timestamp = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
    "$timestamp - $Message" | Out-File -FilePath $logFile -Append -Encoding utf8
}

Export-ModuleMember -Function Send-AppUpdateEmail, Show-EmailDraftWindow, Write-EmailLog