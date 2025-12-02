# LoadUI.psm1 - UI functions and window loaders for Winget Tool

function Set-WindowIcon {
    param($window)
    Add-Type -AssemblyName PresentationCore
    $iconPath = Join-Path $PSScriptRoot "icon.png"
    if (Test-Path $iconPath) {
        $iconUri = New-Object System.Uri($iconPath, [System.UriKind]::Absolute)
        $icon = [System.Windows.Media.Imaging.BitmapFrame]::Create($iconUri)
        $window.Icon = $icon
    }
}

function Show-MainWindow {
    Add-Type -AssemblyName PresentationFramework
    
    $xamlPath = Join-Path $PSScriptRoot "..\..\UIXAML\MainWindow.xaml"
    if (-not (Test-Path $xamlPath)) {
        throw "XAML file not found: $xamlPath"
    }
    
    $reader = (New-Object System.Xml.XmlNodeReader ([xml](Get-Content $xamlPath)))
    $window = [Windows.Markup.XamlReader]::Load($reader)
    
    Set-WindowIcon -window $window
    
    return $window
}

Export-ModuleMember -Function Show-MainWindow