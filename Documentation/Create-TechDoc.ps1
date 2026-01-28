# Script to create AppPackMate Technical Documentation Word Document
# Run this script to generate the .docx file

Add-Type -AssemblyName 'Microsoft.Office.Interop.Word'

$docPath = Join-Path $PSScriptRoot "AppPackMate_DataFlow_ProcessFlow_Guide.docx"

# Create Word Application
$word = New-Object -ComObject Word.Application
$word.Visible = $false

try {
    $doc = $word.Documents.Add()
    $selection = $word.Selection

    # Helper function to add heading
    function Add-Heading {
        param($Text, $Level)
        $selection.Style = "Heading $Level"
        $selection.TypeText($Text)
        $selection.TypeParagraph()
    }

    # Helper function to add normal text
    function Add-Text {
        param($Text, [switch]$Bold, [switch]$NoNewLine)
        $selection.Style = "Normal"
        if ($Bold) { $selection.Font.Bold = $true }
        $selection.TypeText($Text)
        if ($Bold) { $selection.Font.Bold = $false }
        if (-not $NoNewLine) { $selection.TypeParagraph() }
    }

    # Helper function to add bullet point
    function Add-Bullet {
        param($Text)
        $selection.Range.ListFormat.ApplyBulletDefault()
        $selection.TypeText($Text)
        $selection.TypeParagraph()
        $selection.Range.ListFormat.RemoveNumbers()
    }

    # Helper function to add code block
    function Add-CodeBlock {
        param($Text)
        $selection.Font.Name = "Consolas"
        $selection.Font.Size = 9
        $selection.ParagraphFormat.LeftIndent = 36
        $selection.Shading.BackgroundPatternColor = 15066597  # Light gray
        $selection.TypeText($Text)
        $selection.TypeParagraph()
        $selection.Font.Name = "Calibri"
        $selection.Font.Size = 11
        $selection.ParagraphFormat.LeftIndent = 0
        $selection.Shading.BackgroundPatternColor = 0
    }

    # ============================================
    # TITLE PAGE
    # ============================================
    $selection.Font.Size = 28
    $selection.Font.Bold = $true
    $selection.ParagraphFormat.Alignment = 1  # Center
    $selection.TypeText("AppPackMate")
    $selection.TypeParagraph()
    $selection.Font.Size = 20
    $selection.TypeText("Data Flow & Process Flow")
    $selection.TypeParagraph()
    $selection.TypeText("Technical Guide")
    $selection.TypeParagraph()
    $selection.TypeParagraph()
    $selection.Font.Size = 14
    $selection.Font.Bold = $false
    $selection.TypeText("Security Team Presentation Document")
    $selection.TypeParagraph()
    $selection.TypeText("Version 1.0 - January 2025")
    $selection.TypeParagraph()
    $selection.ParagraphFormat.Alignment = 0  # Left
    $selection.Font.Size = 11
    $selection.InsertBreak(7)  # Page break

    # ============================================
    # TABLE OF CONTENTS
    # ============================================
    Add-Heading "Table of Contents" 1
    Add-Text "1. Executive Summary"
    Add-Text "2. Application Architecture Overview"
    Add-Text "3. Application Startup Sequence"
    Add-Text "4. Module Loading Architecture"
    Add-Text "5. UI Initialization Flow"
    Add-Text "6. Core Feature Data Flows"
    Add-Text "7. User Interaction Flows"
    Add-Text "8. File System Operations"
    Add-Text "9. External System Integrations"
    Add-Text "10. Security Considerations"
    Add-Text "11. Error Handling Patterns"
    Add-Text "12. Data Structures"
    $selection.InsertBreak(7)

    # ============================================
    # 1. EXECUTIVE SUMMARY
    # ============================================
    Add-Heading "1. Executive Summary" 1
    Add-Text "AppPackMate is a Windows application version management tool built with PowerShell and WPF. It monitors installed applications via Windows Package Manager (winget), compares versions against a configured application list, and facilitates update notifications to application owners."
    $selection.TypeParagraph()

    Add-Heading "Key Security Characteristics" 2
    Add-Bullet "MSIX-Compliant Architecture: Installation directory is read-only; all writable data stored in C:\ProgramData\AppPackMate"
    Add-Bullet "No Credential Storage: Email operations leverage Outlook COM (Windows security context)"
    Add-Bullet "External Command Isolation: Winget calls use quoted package IDs to prevent injection"
    Add-Bullet "Comprehensive Logging: All operations logged with timestamps for audit trails"
    $selection.InsertBreak(7)

    # ============================================
    # 2. APPLICATION ARCHITECTURE OVERVIEW
    # ============================================
    Add-Heading "2. Application Architecture Overview" 1

    Add-Heading "Directory Structure" 2
    Add-Text "INSTALLATION DIRECTORY (Read-Only for MSIX):" -Bold
    Add-CodeBlock @"
AppPackMate/
  main.ps1                    Entry point
  AppPackMate.exe             Compiled executable
  UIXAML/
    MainWindow.xaml           WPF UI definition
  Modules/
    UITools/LoadUI.psm1
    WingetTools/WingetFunctions.psm1
    ReportingTools/ReportingFunctions.psm1
    AnalyzeAppTools/AnalyzeAppTools.psm1
    SendEmail/SendEmail.psm1
    ImportExportTools/ImportExportTools.psm1
  JSON/
    Winget.json               Template (copied on first launch)
"@

    Add-Text "DATA DIRECTORY (Writable):" -Bold
    Add-CodeBlock @"
C:\ProgramData\AppPackMate/
  JSON/
    Winget.json               Working configuration
  Downloads/                  Downloaded installers
  Logs/                       Application logs
    AppPackMate_YYYY-MM-DD.log
    SendEmail.log
    ImportExport.log
"@

    Add-Heading "Architecture Components" 2
    Add-Bullet "main.ps1: Entry point that orchestrates all modules"
    Add-Bullet "Module Layer: Six PowerShell modules for separation of concerns"
    Add-Bullet "WPF Window: XAML-defined user interface"
    Add-Bullet "External Interfaces: Winget CLI, Outlook COM, File System, Default Browser"
    $selection.InsertBreak(7)

    # ============================================
    # 3. APPLICATION STARTUP SEQUENCE
    # ============================================
    Add-Heading "3. Application Startup Sequence" 1

    Add-Heading "Step 1: Path Resolution (main.ps1:3-12)" 2
    Add-Bullet "Resolve script base path using `$MyInvocation"
    Add-Bullet "Set `$ScriptBasePath = Split-Path -Path ... -Parent"
    Add-Bullet "Define `$DataPath = C:\ProgramData\AppPackMate"

    Add-Heading "Step 2: First-Launch Directory Creation (main.ps1:14-36)" 2
    Add-Text "IF C:\ProgramData\AppPackMate does NOT exist:"
    Add-Bullet "Create C:\ProgramData\AppPackMate"
    Add-Bullet "Create subdirectories: Logs, Downloads, JSON"
    Add-Bullet "Copy .\JSON\Winget.json to C:\ProgramData\AppPackMate\JSON\"

    Add-Heading "Step 3: Module Loading (main.ps1:38-44)" 2
    Add-Text "Import-Module with -Force -Global flags:"
    Add-Bullet "UITools\LoadUI.psm1"
    Add-Bullet "WingetTools\WingetFunctions.psm1"
    Add-Bullet "ReportingTools\ReportingFunctions.psm1"
    Add-Bullet "AnalyzeAppTools\AnalyzeAppTools.psm1"
    Add-Bullet "SendEmail\SendEmail.psm1"
    Add-Bullet "ImportExportTools\ImportExportTools.psm1"

    Add-Heading "Step 4: UI Initialization" 2
    Add-Bullet "Call Show-MainWindow function (LoadUI.psm1)"
    Add-Bullet "Load and parse MainWindow.xaml"
    Add-Bullet "Create WPF window object"
    Add-Bullet "Initialize ObservableCollection for data binding"
    Add-Bullet "Register event handlers for UI controls"
    Add-Bullet "Display window (maximized)"
    $selection.InsertBreak(7)

    # ============================================
    # 4. MODULE LOADING ARCHITECTURE
    # ============================================
    Add-Heading "4. Module Loading Architecture" 1

    Add-Heading "Module Functions Summary" 2
    Add-Text "LoadUI.psm1:" -Bold
    Add-Bullet "Show-MainWindow - Loads XAML, creates WPF window"

    Add-Text "WingetFunctions.psm1:" -Bold
    Add-Bullet "Download-AppMedia - Downloads application via winget"
    Add-Bullet "Get-WingetInfo - Queries package information"

    Add-Text "ReportingFunctions.psm1:" -Bold
    Add-Bullet "Get-VersionReport - Scans all apps, compares versions"
    Add-Bullet "Append-Output - Thread-safe UI logging"

    Add-Text "AnalyzeAppTools.psm1:" -Bold
    Add-Bullet "Clean-ReleaseNoteOutput - Removes ANSI codes from output"
    Add-Bullet "Show-TextWindow - Displays modal text window"

    Add-Text "SendEmail.psm1:" -Bold
    Add-Bullet "Send-AppUpdateEmail - Creates email via Outlook COM"
    Add-Bullet "Show-EmailDraftWindow - Fallback email UI"

    Add-Text "ImportExportTools.psm1:" -Bold
    Add-Bullet "Show-ImportExportDialog - Import/Export dialog"
    Add-Bullet "Process-ImportedApps - Processes imported data"
    $selection.InsertBreak(7)

    # ============================================
    # 5. UI INITIALIZATION FLOW
    # ============================================
    Add-Heading "5. UI Initialization Flow" 1

    Add-Heading "XAML Loading Process" 2
    Add-Text "1. Load XAML file from .\UIXAML\MainWindow.xaml"
    Add-Text "2. Create XML Reader: New-Object System.Xml.XmlNodeReader"
    Add-Text "3. Instantiate WPF Window: [Windows.Markup.XamlReader]::Load()"
    Add-Text "4. Set window properties (icon, maximized state)"
    Add-Text "5. Return window object"

    Add-Heading "UI Component Hierarchy" 2
    Add-Text "Window (1400x800, Maximized)" -Bold
    Add-Bullet "Row 0 - HEADER: Title, Scan for Updates, Import/Export, Cancel buttons"
    Add-Bullet "Row 1 - MAIN CONTENT:"
    Add-Text "    - Left Panel (2/3): Applications list with search, data grid"
    Add-Text "    - Right Panel (1/3): Activity Log text box"
    Add-Bullet "Row 2 - FOOTER: Developer credit, attention count, status text"

    Add-Heading "Action Buttons per Application Item" 2
    Add-Bullet "Release Notes (Purple) - Views release notes"
    Add-Bullet "Download (Teal) - Downloads application"
    Add-Bullet "Email (Orange) - Sends notification to app owner"
    Add-Bullet "Raise Request (Blue) - Opens ITSM portal"
    $selection.InsertBreak(7)

    # ============================================
    # 6. CORE FEATURE DATA FLOWS
    # ============================================
    Add-Heading "6. Core Feature Data Flows" 1

    Add-Heading "6.1 Scan for Updates (Version Report Generation)" 2
    Add-Text "PHASE 1: UI PREPARATION" -Bold
    Add-Bullet "Set CancelRequested = false"
    Add-Bullet "Clear GlobalAttentionApps collection"
    Add-Bullet "Clear ReportOutputBox"
    Add-Bullet "Update StatusText: 'Scanning applications...' (Orange)"
    Add-Bullet "Disable GenerateReportBtn, Show CancelBtn"

    Add-Text "PHASE 2: LOAD CONFIGURATION" -Bold
    Add-CodeBlock "`$jsonData = Get-Content `$JsonPath | ConvertFrom-Json"

    Add-Text "PHASE 3: ITERATE APPLICATIONS" -Bold
    Add-Text "For each application in the JSON:"
    Add-Bullet "Check CancelRequested flag (break if true)"
    Add-Bullet "Log: [HH:mm:ss] [n/total] Checking: AppName"
    Add-Bullet "Execute: winget show --id [winget_id] --exact 2>&1"
    Add-Bullet "Parse version from output"
    Add-Bullet "Compare versions using algorithm"
    Add-Bullet "Add to GlobalAttentionApps if update available"

    Add-Text "PHASE 4: UPDATE UI (Real-time via Dispatcher)" -Bold
    Add-CodeBlock "`$control.Dispatcher.Invoke([Action]{ # Update UI })"

    Add-Text "PHASE 5: COMPLETION" -Bold
    Add-Bullet "Update StatusText: 'Scan completed' (Green)"
    Add-Bullet "Update AttentionCountText: 'X applications need attention'"
    Add-Bullet "Enable GenerateReportBtn, Hide CancelBtn"
    Add-Bullet "Write to log file"

    Add-Heading "6.2 Version Comparison Algorithm" 2
    Add-Text "INPUT: latestVersion (from winget), currentVersion (from JSON)"
    Add-Text "STEP 1: Check if latestVersion = 'Unknown' - Skip if true"
    Add-Text "STEP 2: TRY version object comparison:"
    Add-CodeBlock @"
`$v1 = [version]`$latestVersion
`$v2 = [version]`$currentVersion
IF `$v1 -gt `$v2 THEN needsAttention = TRUE
"@
    Add-Text "STEP 3: CATCH - Use string comparison as fallback"
    Add-CodeBlock "IF `$latestVersion -ne `$currentVersion THEN needsAttention = TRUE"

    Add-Heading "6.3 Download Application Flow" 2
    Add-Bullet "Get application context from button.Tag"
    Add-Bullet "Prepare download directory: C:\ProgramData\AppPackMate\Downloads\[winget_id]"
    Add-Bullet "Execute: winget download --id=[winget_id] --exact --download-directory=[path]"
    Add-Bullet "Capture stdout/stderr to temp files"
    Add-Bullet "Open Windows Explorer to download folder"
    Add-Bullet "Cleanup temp files"

    Add-Heading "6.4 Email Notification Flow" 2
    Add-Text "VALIDATION:" -Bold
    Add-Bullet "Check if appowner field is not empty"
    Add-Bullet "Show warning if no owner defined"

    Add-Text "TRY: Outlook COM Integration" -Bold
    Add-CodeBlock @"
`$outlook = New-Object -ComObject Outlook.Application
`$mail = `$outlook.CreateItem(0)  # olMailItem
`$mail.To = `$app.appowner
`$mail.Subject = 'Application Requires Update...'
`$mail.Body = [Email Template]
`$mail.Display()  # Opens draft (does NOT send)
"@

    Add-Text "FALLBACK: Email Draft Window" -Bold
    Add-Bullet "Show WPF window with email fields (read-only)"
    Add-Bullet "Note: 'Outlook is not installed on this machine'"
    Add-Bullet "'Copy Email Details' button copies to clipboard"

    Add-Heading "6.5 Import/Export Flow" 2
    Add-Text "IMPORT:" -Bold
    Add-Bullet "Open file dialog (CSV or XLSX)"
    Add-Bullet "Parse file content"
    Add-Bullet "Validate required columns: AppName, WingetID, AppID"
    Add-Bullet "Process each row: Add new / Update existing / Skip unchanged"
    Add-Bullet "Save updated JSON"
    Add-Bullet "Show results: Added: X, Updated: Y, Skipped: Z"

    Add-Text "EXPORT:" -Bold
    Add-Bullet "Open save dialog (CSV or XLSX)"
    Add-Bullet "Read JSON applications"
    Add-Bullet "Transform to export format"
    Add-Bullet "Write file and open Explorer"
    $selection.InsertBreak(7)

    # ============================================
    # 7. USER INTERACTION FLOWS
    # ============================================
    Add-Heading "7. User Interaction Flows" 1

    Add-Heading "7.1 Search/Filter Applications" 2
    Add-CodeBlock @"
TextChanged Event Handler (main.ps1:108-120)
`$filterText = `$SearchBox.Text.ToLower()
`$view = [CollectionViewSource]::GetDefaultView(`$GlobalAttentionApps)
`$view.Filter = { `$_.AppName.ToLower().Contains(`$filterText) }
`$view.Refresh()
"@

    Add-Heading "7.2 Cancel Operation" 2
    Add-Bullet "Set `$script:CancelRequested = `$true"
    Add-Bullet "On next iteration: IF (CancelRequested) { break }"
    Add-Bullet "Update StatusText: 'Scan cancelled' (Red)"

    Add-Heading "7.3 View Release Notes" 2
    Add-Bullet "Get app from button.Tag"
    Add-Bullet "Execute: winget show --id [winget_id] --exact"
    Add-Bullet "Clean output via Clean-ReleaseNoteOutput"
    Add-Bullet "Display in modal window via Show-TextWindow"

    Add-Heading "7.4 Raise ITSM Request" 2
    Add-CodeBlock @"
`$ITSMRequestURL = 'https://www.servicenow.com'
Start-Process `$ITSMRequestURL  # Opens in default browser
"@
    $selection.InsertBreak(7)

    # ============================================
    # 8. FILE SYSTEM OPERATIONS
    # ============================================
    Add-Heading "8. File System Operations" 1

    Add-Heading "Read Operations" 2
    Add-Text ".\UIXAML\MainWindow.xaml - Load UI definition (startup)"
    Add-Text "C:\ProgramData\AppPackMate\JSON\Winget.json - Application config (scan, import)"
    Add-Text ".\JSON\Winget.json - Template JSON (first launch only)"

    Add-Heading "Write Operations" 2
    Add-Text "C:\ProgramData\AppPackMate\ - Base data directory (first launch)"
    Add-Text "C:\ProgramData\AppPackMate\Logs\ - Log directory (first launch)"
    Add-Text "C:\ProgramData\AppPackMate\Downloads\ - Download directory (first launch)"
    Add-Text "C:\ProgramData\AppPackMate\JSON\Winget.json - Working config (first launch, import)"
    Add-Text "C:\ProgramData\AppPackMate\Logs\AppPackMate_*.log - Main log (every operation)"
    Add-Text "C:\ProgramData\AppPackMate\Logs\SendEmail.log - Email log"
    Add-Text "C:\ProgramData\AppPackMate\Logs\ImportExport.log - Import/Export log"
    Add-Text "C:\ProgramData\AppPackMate\Downloads\[winget_id]\ - Downloaded files"

    Add-Heading "File I/O Patterns" 2
    Add-CodeBlock @"
# Directory Creation (Safe)
if (-not (Test-Path `$path)) {
    New-Item -Path `$path -ItemType Directory -Force
}

# File Writing (UTF-8)
`$content | Out-File -FilePath `$logFile -Append -Encoding UTF8

# JSON Writing
`$jsonData | ConvertTo-Json -Depth 10 | Set-Content -Path `$JsonPath -Encoding UTF8
"@
    $selection.InsertBreak(7)

    # ============================================
    # 9. EXTERNAL SYSTEM INTEGRATIONS
    # ============================================
    Add-Heading "9. External System Integrations" 1

    Add-Heading "9.1 Windows Package Manager (Winget)" 2
    Add-Text "Commands Executed:" -Bold
    Add-Bullet "winget show --id [id] --exact - Query package info"
    Add-Bullet "winget download --id=[id] --exact --download-directory=[path] - Download installer"

    Add-Text "Security Measures:" -Bold
    Add-Bullet "Package IDs are quoted to prevent shell injection"
    Add-Bullet "STDERR captured separately for error handling"
    Add-Bullet "Output sanitized via Clean-ReleaseNoteOutput"

    Add-Heading "9.2 Outlook COM Integration" 2
    Add-CodeBlock @"
`$outlook = New-Object -ComObject Outlook.Application
`$mail = `$outlook.CreateItem(0)  # olMailItem
"@
    Add-Bullet "No credentials stored by AppPackMate"
    Add-Bullet "Authentication handled by Windows/Outlook"
    Add-Bullet "User must manually send email (no auto-send)"

    Add-Heading "9.3 Default Browser Integration" 2
    Add-Bullet "ITSM Portal: Start-Process `$ITSMRequestURL"
    Add-Bullet "Explorer: Start-Process 'explorer.exe' -ArgumentList `$downloadDir"
    $selection.InsertBreak(7)

    # ============================================
    # 10. SECURITY CONSIDERATIONS
    # ============================================
    Add-Heading "10. Security Considerations" 1

    Add-Heading "10.1 File Access Security" 2
    Add-Bullet "Read-only installation: MSIX packages install to read-only WindowsApps"
    Add-Bullet "Writable data isolation: All writes to C:\ProgramData\AppPackMate"
    Add-Bullet "No path traversal: Full absolute paths used throughout"
    Add-Bullet "Temp file cleanup: Temp files removed after use"

    Add-Heading "10.2 External Command Security" 2
    Add-Bullet "Command injection prevention: Package IDs quoted"
    Add-Bullet "Shell metacharacter handling: No user input contains shell operators"
    Add-Bullet "Output sanitization: ANSI escape codes removed"
    Add-Bullet "Error isolation: STDERR captured separately"

    Add-Heading "10.3 Sensitive Data Handling" 2
    Add-Bullet "App owner emails: Stored in JSON, displayed in UI"
    Add-Bullet "Email credentials: Not managed by app (Outlook handles)"
    Add-Bullet "Log files: Timestamped, accessible in ProgramData"
    Add-Bullet "Downloaded installers: Stored in known location"

    Add-Heading "10.4 Permission Model" 2
    Add-Text "AppPackMate runs with user privileges (no elevation required)" -Bold
    Add-Text "Required Permissions:"
    Add-Bullet "Read: Installation directory (WindowsApps)"
    Add-Bullet "Read/Write: C:\ProgramData\AppPackMate"
    Add-Bullet "Execute: winget.exe (must be installed)"
    Add-Bullet "COM: Outlook.Application (optional)"
    Add-Bullet "Network: Default browser for ITSM URL"
    Add-Text "NO ELEVATED PRIVILEGES REQUIRED" -Bold
    Add-Text "NO ADMIN RIGHTS REQUIRED (unless ProgramData is restricted)" -Bold
    $selection.InsertBreak(7)

    # ============================================
    # 11. ERROR HANDLING PATTERNS
    # ============================================
    Add-Heading "11. Error Handling Patterns" 1

    Add-Heading "Pattern 1: Try-Catch with Logging" 2
    Add-CodeBlock @"
try {
    `$result = Some-Operation
}
catch {
    Append-Output 'Error: `$_' -OutputBox `$OutputBox -LogFile `$logFile
    Update-Status 'Operation failed' '#E74C3C'  # Red
}
"@

    Add-Heading "Pattern 2: Null/Empty Validation" 2
    Add-CodeBlock @"
if ([string]::IsNullOrWhiteSpace(`$app.appowner)) {
    [System.Windows.MessageBox]::Show(
        'No app owner defined for `$(`$app.AppName)',
        'Warning', 'OK', 'Warning'
    )
    return
}
"@

    Add-Heading "Pattern 3: File Existence Check" 2
    Add-CodeBlock @"
if (-not (Test-Path `$path)) {
    New-Item -Path `$path -ItemType Directory -Force | Out-Null
}
"@

    Add-Heading "Pattern 4: Version Parsing Fallback" 2
    Add-CodeBlock @"
try {
    `$v1 = [version]`$latestVersion
    `$v2 = [version]`$currentVersion
    `$needsAttention = `$v1 -gt `$v2
}
catch {
    # Fallback to string comparison
    `$needsAttention = `$latestVersion -ne `$currentVersion
}
"@

    Add-Heading "Status Color Coding" 2
    Add-Bullet "Green (#27AE60): Success / Ready"
    Add-Bullet "Orange (#E67E22): In Progress"
    Add-Bullet "Red (#E74C3C): Error / Cancelled"
    Add-Bullet "Purple (#9B59B6): Loading"
    Add-Bullet "Blue (#3498DB): ITSM Operations"
    Add-Bullet "Teal (#16A085): Downloads"
    $selection.InsertBreak(7)

    # ============================================
    # 12. DATA STRUCTURES
    # ============================================
    Add-Heading "12. Data Structures" 1

    Add-Heading "12.1 ObservableCollection for UI Binding" 2
    Add-CodeBlock "`$GlobalAttentionApps = New-Object System.Collections.ObjectModel.ObservableCollection[Object]"
    Add-Text "Purpose: Enables real-time UI updates when items are added/removed"

    Add-Heading "12.2 Application Object Structure" 2
    Add-CodeBlock @"
[PSCustomObject]@{
    AppName        = 'Microsoft Visual Studio Code'
    winget_id      = 'Microsoft.VisualStudioCode'
    version        = '1.85.0'                 # Current tracked version
    LatestVersion  = '1.86.0'                 # From winget query
    appowner       = 'dev-team@company.com'
    application_id = 'SoftwareID0001'
}
"@

    Add-Heading "12.3 JSON Configuration Structure" 2
    Add-CodeBlock @"
{
  'applications': [
    {
      'AppName': 'Microsoft Visual Studio Code',
      'winget_id': 'Microsoft.VisualStudioCode',
      'version': '1.85.0',
      'appowner': 'dev-team@company.com',
      'application_id': 'SoftwareID0001'
    }
  ]
}
"@

    Add-Heading "12.4 Import Result Object" 2
    Add-CodeBlock @"
@{
    Success = `$true
    Added   = 5
    Updated = 3
    Skipped = 2
    Errors  = @()
}
"@
    $selection.InsertBreak(7)

    # ============================================
    # QUICK REFERENCE
    # ============================================
    Add-Heading "Quick Reference Card" 1

    Add-Heading "Key File Locations" 2
    Add-Bullet "Main Entry Point: .\main.ps1"
    Add-Bullet "UI Definition: .\UIXAML\MainWindow.xaml"
    Add-Bullet "Working Config: C:\ProgramData\AppPackMate\JSON\Winget.json"
    Add-Bullet "Main Log: C:\ProgramData\AppPackMate\Logs\AppPackMate_YYYY-MM-DD.log"
    Add-Bullet "Downloads: C:\ProgramData\AppPackMate\Downloads\[winget_id]\"

    Add-Heading "Key Functions" 2
    Add-Bullet "Show-MainWindow (LoadUI) - Load and display UI"
    Add-Bullet "Get-VersionReport (ReportingFunctions) - Scan all applications"
    Add-Bullet "Download-AppMedia (WingetFunctions) - Download via winget"
    Add-Bullet "Send-AppUpdateEmail (SendEmail) - Create email notification"
    Add-Bullet "Show-ImportExportDialog (ImportExportTools) - Import/Export UI"

    Add-Heading "External Commands" 2
    Add-Bullet "winget show --id [id] --exact - Query package info"
    Add-Bullet "winget download --id=[id] --exact --download-directory=[path] - Download installer"

    # Save the document
    $saveFormat = [Microsoft.Office.Interop.Word.WdSaveFormat]::wdFormatDocumentDefault
    $doc.SaveAs2($docPath, $saveFormat)
    Write-Host "Document created successfully: $docPath" -ForegroundColor Green
}
catch {
    Write-Host "Error creating document: $_" -ForegroundColor Red
    Write-Host $_.ScriptStackTrace -ForegroundColor Yellow
}
finally {
    try { $doc.Close($false) } catch {}
    try { $word.Quit() } catch {}
    try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($word) | Out-Null } catch {}
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}
