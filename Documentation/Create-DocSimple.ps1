# Simple Word Document Generator
$docPath = "C:\Temp\Apppackmate-MSIX\AppPackMate\Documentation\AppPackMate_DataFlow_ProcessFlow_Guide.docx"

$word = New-Object -ComObject Word.Application
$word.Visible = $false

$doc = $word.Documents.Add()
$sel = $word.Selection

# Title
$sel.Font.Size = 28
$sel.Font.Bold = 1
$sel.ParagraphFormat.Alignment = 1
$sel.TypeText("AppPackMate")
$sel.TypeParagraph()
$sel.Font.Size = 20
$sel.TypeText("Data Flow & Process Flow Technical Guide")
$sel.TypeParagraph()
$sel.TypeParagraph()
$sel.Font.Size = 14
$sel.Font.Bold = 0
$sel.TypeText("Security Team Presentation Document")
$sel.TypeParagraph()
$sel.TypeText("Version 1.0 - January 2025")
$sel.TypeParagraph()
$sel.ParagraphFormat.Alignment = 0
$sel.Font.Size = 11
$sel.InsertBreak(7)

# Section 1
$sel.Style = "Heading 1"
$sel.TypeText("1. Executive Summary")
$sel.TypeParagraph()
$sel.Style = "Normal"
$sel.TypeText("AppPackMate is a Windows application version management tool built with PowerShell and WPF. It monitors installed applications via Windows Package Manager (winget), compares versions against a configured application list, and facilitates update notifications to application owners.")
$sel.TypeParagraph()
$sel.TypeParagraph()

$sel.Style = "Heading 2"
$sel.TypeText("Key Security Characteristics")
$sel.TypeParagraph()
$sel.Style = "Normal"
$sel.TypeText("- MSIX-Compliant Architecture: Installation directory is read-only; all writable data stored in C:\ProgramData\AppPackMate")
$sel.TypeParagraph()
$sel.TypeText("- No Credential Storage: Email operations leverage Outlook COM (Windows security context)")
$sel.TypeParagraph()
$sel.TypeText("- External Command Isolation: Winget calls use quoted package IDs to prevent injection")
$sel.TypeParagraph()
$sel.TypeText("- Comprehensive Logging: All operations logged with timestamps for audit trails")
$sel.TypeParagraph()
$sel.InsertBreak(7)

# Section 2
$sel.Style = "Heading 1"
$sel.TypeText("2. Application Architecture Overview")
$sel.TypeParagraph()

$sel.Style = "Heading 2"
$sel.TypeText("Directory Structure")
$sel.TypeParagraph()
$sel.Style = "Normal"

$sel.Font.Bold = 1
$sel.TypeText("INSTALLATION DIRECTORY (Read-Only for MSIX)")
$sel.TypeParagraph()
$sel.Font.Bold = 0
$sel.Font.Name = "Consolas"
$sel.Font.Size = 9
$sel.TypeText("AppPackMate/")
$sel.TypeParagraph()
$sel.TypeText("  main.ps1                    Entry point")
$sel.TypeParagraph()
$sel.TypeText("  AppPackMate.exe             Compiled executable")
$sel.TypeParagraph()
$sel.TypeText("  UIXAML/")
$sel.TypeParagraph()
$sel.TypeText("    MainWindow.xaml           WPF UI definition")
$sel.TypeParagraph()
$sel.TypeText("  Modules/")
$sel.TypeParagraph()
$sel.TypeText("    UITools/LoadUI.psm1")
$sel.TypeParagraph()
$sel.TypeText("    WingetTools/WingetFunctions.psm1")
$sel.TypeParagraph()
$sel.TypeText("    ReportingTools/ReportingFunctions.psm1")
$sel.TypeParagraph()
$sel.TypeText("    AnalyzeAppTools/AnalyzeAppTools.psm1")
$sel.TypeParagraph()
$sel.TypeText("    SendEmail/SendEmail.psm1")
$sel.TypeParagraph()
$sel.TypeText("    ImportExportTools/ImportExportTools.psm1")
$sel.TypeParagraph()
$sel.TypeText("  JSON/")
$sel.TypeParagraph()
$sel.TypeText("    Winget.json               Template (copied on first launch)")
$sel.TypeParagraph()
$sel.TypeParagraph()
$sel.Font.Name = "Calibri"
$sel.Font.Size = 11

$sel.Font.Bold = 1
$sel.TypeText("DATA DIRECTORY (Writable)")
$sel.TypeParagraph()
$sel.Font.Bold = 0
$sel.Font.Name = "Consolas"
$sel.Font.Size = 9
$sel.TypeText("C:\ProgramData\AppPackMate/")
$sel.TypeParagraph()
$sel.TypeText("  JSON/")
$sel.TypeParagraph()
$sel.TypeText("    Winget.json               Working configuration")
$sel.TypeParagraph()
$sel.TypeText("  Downloads/                  Downloaded installers")
$sel.TypeParagraph()
$sel.TypeText("  Logs/                       Application logs")
$sel.TypeParagraph()
$sel.Font.Name = "Calibri"
$sel.Font.Size = 11
$sel.TypeParagraph()

$sel.Style = "Heading 2"
$sel.TypeText("Architecture Components")
$sel.TypeParagraph()
$sel.Style = "Normal"
$sel.TypeText("- main.ps1: Entry point that orchestrates all modules")
$sel.TypeParagraph()
$sel.TypeText("- Module Layer: Six PowerShell modules for separation of concerns")
$sel.TypeParagraph()
$sel.TypeText("- WPF Window: XAML-defined user interface")
$sel.TypeParagraph()
$sel.TypeText("- External Interfaces: Winget CLI, Outlook COM, File System, Default Browser")
$sel.TypeParagraph()
$sel.InsertBreak(7)

# Section 3
$sel.Style = "Heading 1"
$sel.TypeText("3. Application Startup Sequence")
$sel.TypeParagraph()

$sel.Style = "Heading 2"
$sel.TypeText("Step 1: Path Resolution (main.ps1:3-12)")
$sel.TypeParagraph()
$sel.Style = "Normal"
$sel.TypeText("- Resolve script base path using `$MyInvocation")
$sel.TypeParagraph()
$sel.TypeText("- Set `$ScriptBasePath = Split-Path -Path ... -Parent")
$sel.TypeParagraph()
$sel.TypeText("- Define `$DataPath = C:\ProgramData\AppPackMate")
$sel.TypeParagraph()
$sel.TypeParagraph()

$sel.Style = "Heading 2"
$sel.TypeText("Step 2: First-Launch Directory Creation (main.ps1:14-36)")
$sel.TypeParagraph()
$sel.Style = "Normal"
$sel.TypeText("IF C:\ProgramData\AppPackMate does NOT exist:")
$sel.TypeParagraph()
$sel.TypeText("- Create C:\ProgramData\AppPackMate")
$sel.TypeParagraph()
$sel.TypeText("- Create subdirectories: Logs, Downloads, JSON")
$sel.TypeParagraph()
$sel.TypeText("- Copy .\JSON\Winget.json to C:\ProgramData\AppPackMate\JSON\")
$sel.TypeParagraph()
$sel.TypeParagraph()

$sel.Style = "Heading 2"
$sel.TypeText("Step 3: Module Loading (main.ps1:38-44)")
$sel.TypeParagraph()
$sel.Style = "Normal"
$sel.TypeText("Import-Module with -Force -Global flags:")
$sel.TypeParagraph()
$sel.TypeText("- UITools\LoadUI.psm1")
$sel.TypeParagraph()
$sel.TypeText("- WingetTools\WingetFunctions.psm1")
$sel.TypeParagraph()
$sel.TypeText("- ReportingTools\ReportingFunctions.psm1")
$sel.TypeParagraph()
$sel.TypeText("- AnalyzeAppTools\AnalyzeAppTools.psm1")
$sel.TypeParagraph()
$sel.TypeText("- SendEmail\SendEmail.psm1")
$sel.TypeParagraph()
$sel.TypeText("- ImportExportTools\ImportExportTools.psm1")
$sel.TypeParagraph()
$sel.TypeParagraph()

$sel.Style = "Heading 2"
$sel.TypeText("Step 4: UI Initialization")
$sel.TypeParagraph()
$sel.Style = "Normal"
$sel.TypeText("- Call Show-MainWindow function (LoadUI.psm1)")
$sel.TypeParagraph()
$sel.TypeText("- Load and parse MainWindow.xaml")
$sel.TypeParagraph()
$sel.TypeText("- Create WPF window object")
$sel.TypeParagraph()
$sel.TypeText("- Initialize ObservableCollection for data binding")
$sel.TypeParagraph()
$sel.TypeText("- Register event handlers for UI controls")
$sel.TypeParagraph()
$sel.TypeText("- Display window (maximized)")
$sel.TypeParagraph()
$sel.InsertBreak(7)

# Section 4
$sel.Style = "Heading 1"
$sel.TypeText("4. Module Loading Architecture")
$sel.TypeParagraph()

$sel.Style = "Heading 2"
$sel.TypeText("Module Functions Summary")
$sel.TypeParagraph()
$sel.Style = "Normal"

$sel.Font.Bold = 1
$sel.TypeText("LoadUI.psm1:")
$sel.TypeParagraph()
$sel.Font.Bold = 0
$sel.TypeText("- Show-MainWindow: Loads XAML, creates WPF window")
$sel.TypeParagraph()
$sel.TypeParagraph()

$sel.Font.Bold = 1
$sel.TypeText("WingetFunctions.psm1:")
$sel.TypeParagraph()
$sel.Font.Bold = 0
$sel.TypeText("- Download-AppMedia: Downloads application via winget")
$sel.TypeParagraph()
$sel.TypeText("- Get-WingetInfo: Queries package information")
$sel.TypeParagraph()
$sel.TypeParagraph()

$sel.Font.Bold = 1
$sel.TypeText("ReportingFunctions.psm1:")
$sel.TypeParagraph()
$sel.Font.Bold = 0
$sel.TypeText("- Get-VersionReport: Scans all apps, compares versions")
$sel.TypeParagraph()
$sel.TypeText("- Append-Output: Thread-safe UI logging")
$sel.TypeParagraph()
$sel.TypeParagraph()

$sel.Font.Bold = 1
$sel.TypeText("AnalyzeAppTools.psm1:")
$sel.TypeParagraph()
$sel.Font.Bold = 0
$sel.TypeText("- Clean-ReleaseNoteOutput: Removes ANSI codes from output")
$sel.TypeParagraph()
$sel.TypeText("- Show-TextWindow: Displays modal text window")
$sel.TypeParagraph()
$sel.TypeParagraph()

$sel.Font.Bold = 1
$sel.TypeText("SendEmail.psm1:")
$sel.TypeParagraph()
$sel.Font.Bold = 0
$sel.TypeText("- Send-AppUpdateEmail: Creates email via Outlook COM")
$sel.TypeParagraph()
$sel.TypeText("- Show-EmailDraftWindow: Fallback email UI")
$sel.TypeParagraph()
$sel.TypeParagraph()

$sel.Font.Bold = 1
$sel.TypeText("ImportExportTools.psm1:")
$sel.TypeParagraph()
$sel.Font.Bold = 0
$sel.TypeText("- Show-ImportExportDialog: Import/Export dialog")
$sel.TypeParagraph()
$sel.TypeText("- Process-ImportedApps: Processes imported data")
$sel.TypeParagraph()
$sel.InsertBreak(7)

# Section 5
$sel.Style = "Heading 1"
$sel.TypeText("5. UI Initialization Flow")
$sel.TypeParagraph()

$sel.Style = "Heading 2"
$sel.TypeText("XAML Loading Process")
$sel.TypeParagraph()
$sel.Style = "Normal"
$sel.TypeText("1. Load XAML file from .\UIXAML\MainWindow.xaml")
$sel.TypeParagraph()
$sel.TypeText("2. Create XML Reader: New-Object System.Xml.XmlNodeReader")
$sel.TypeParagraph()
$sel.TypeText("3. Instantiate WPF Window: [Windows.Markup.XamlReader]::Load()")
$sel.TypeParagraph()
$sel.TypeText("4. Set window properties (icon, maximized state)")
$sel.TypeParagraph()
$sel.TypeText("5. Return window object")
$sel.TypeParagraph()
$sel.TypeParagraph()

$sel.Style = "Heading 2"
$sel.TypeText("UI Component Hierarchy")
$sel.TypeParagraph()
$sel.Style = "Normal"
$sel.Font.Bold = 1
$sel.TypeText("Window (1400x800, Maximized)")
$sel.TypeParagraph()
$sel.Font.Bold = 0
$sel.TypeText("- Row 0 - HEADER: Title, Scan for Updates, Import/Export, Cancel buttons")
$sel.TypeParagraph()
$sel.TypeText("- Row 1 - MAIN CONTENT:")
$sel.TypeParagraph()
$sel.TypeText("    Left Panel (2/3): Applications list with search, data grid")
$sel.TypeParagraph()
$sel.TypeText("    Right Panel (1/3): Activity Log text box")
$sel.TypeParagraph()
$sel.TypeText("- Row 2 - FOOTER: Developer credit, attention count, status text")
$sel.TypeParagraph()
$sel.TypeParagraph()

$sel.Style = "Heading 2"
$sel.TypeText("Action Buttons per Application Item")
$sel.TypeParagraph()
$sel.Style = "Normal"
$sel.TypeText("- Release Notes (Purple): Views release notes from winget")
$sel.TypeParagraph()
$sel.TypeText("- Download (Teal): Downloads application installer")
$sel.TypeParagraph()
$sel.TypeText("- Email (Orange): Sends notification to app owner")
$sel.TypeParagraph()
$sel.TypeText("- Raise Request (Blue): Opens ITSM portal")
$sel.TypeParagraph()
$sel.InsertBreak(7)

# Section 6
$sel.Style = "Heading 1"
$sel.TypeText("6. Core Feature Data Flows")
$sel.TypeParagraph()

$sel.Style = "Heading 2"
$sel.TypeText("6.1 Scan for Updates (Version Report Generation)")
$sel.TypeParagraph()
$sel.Style = "Normal"

$sel.Font.Bold = 1
$sel.TypeText("PHASE 1: UI PREPARATION")
$sel.TypeParagraph()
$sel.Font.Bold = 0
$sel.TypeText("- Set CancelRequested = false")
$sel.TypeParagraph()
$sel.TypeText("- Clear GlobalAttentionApps collection")
$sel.TypeParagraph()
$sel.TypeText("- Clear ReportOutputBox")
$sel.TypeParagraph()
$sel.TypeText("- Update StatusText: 'Scanning applications...' (Orange)")
$sel.TypeParagraph()
$sel.TypeText("- Disable GenerateReportBtn, Show CancelBtn")
$sel.TypeParagraph()
$sel.TypeParagraph()

$sel.Font.Bold = 1
$sel.TypeText("PHASE 2: LOAD CONFIGURATION")
$sel.TypeParagraph()
$sel.Font.Bold = 0
$sel.Font.Name = "Consolas"
$sel.Font.Size = 9
$sel.TypeText("`$jsonData = Get-Content `$JsonPath | ConvertFrom-Json")
$sel.TypeParagraph()
$sel.Font.Name = "Calibri"
$sel.Font.Size = 11
$sel.TypeParagraph()

$sel.Font.Bold = 1
$sel.TypeText("PHASE 3: ITERATE APPLICATIONS")
$sel.TypeParagraph()
$sel.Font.Bold = 0
$sel.TypeText("For each application in the JSON:")
$sel.TypeParagraph()
$sel.TypeText("- Check CancelRequested flag (break if true)")
$sel.TypeParagraph()
$sel.TypeText("- Log: [HH:mm:ss] [n/total] Checking: AppName")
$sel.TypeParagraph()
$sel.TypeText("- Execute: winget show --id [winget_id] --exact 2>&1")
$sel.TypeParagraph()
$sel.TypeText("- Parse version from output")
$sel.TypeParagraph()
$sel.TypeText("- Compare versions using algorithm")
$sel.TypeParagraph()
$sel.TypeText("- Add to GlobalAttentionApps if update available")
$sel.TypeParagraph()
$sel.TypeParagraph()

$sel.Font.Bold = 1
$sel.TypeText("PHASE 4: UPDATE UI (Real-time via Dispatcher)")
$sel.TypeParagraph()
$sel.Font.Bold = 0
$sel.Font.Name = "Consolas"
$sel.Font.Size = 9
$sel.TypeText("`$control.Dispatcher.Invoke([Action]{ # Update UI })")
$sel.TypeParagraph()
$sel.Font.Name = "Calibri"
$sel.Font.Size = 11
$sel.TypeParagraph()

$sel.Font.Bold = 1
$sel.TypeText("PHASE 5: COMPLETION")
$sel.TypeParagraph()
$sel.Font.Bold = 0
$sel.TypeText("- Update StatusText: 'Scan completed' (Green)")
$sel.TypeParagraph()
$sel.TypeText("- Update AttentionCountText: 'X applications need attention'")
$sel.TypeParagraph()
$sel.TypeText("- Enable GenerateReportBtn, Hide CancelBtn")
$sel.TypeParagraph()
$sel.TypeText("- Write to log file")
$sel.TypeParagraph()
$sel.TypeParagraph()

$sel.Style = "Heading 2"
$sel.TypeText("6.2 Version Comparison Algorithm")
$sel.TypeParagraph()
$sel.Style = "Normal"
$sel.TypeText("INPUT: latestVersion (from winget), currentVersion (from JSON)")
$sel.TypeParagraph()
$sel.TypeParagraph()
$sel.TypeText("STEP 1: Check if latestVersion = 'Unknown' - Skip if true")
$sel.TypeParagraph()
$sel.TypeParagraph()
$sel.TypeText("STEP 2: TRY version object comparison:")
$sel.TypeParagraph()
$sel.Font.Name = "Consolas"
$sel.Font.Size = 9
$sel.TypeText("`$v1 = [version]`$latestVersion")
$sel.TypeParagraph()
$sel.TypeText("`$v2 = [version]`$currentVersion")
$sel.TypeParagraph()
$sel.TypeText("IF `$v1 -gt `$v2 THEN needsAttention = TRUE")
$sel.TypeParagraph()
$sel.Font.Name = "Calibri"
$sel.Font.Size = 11
$sel.TypeParagraph()
$sel.TypeText("STEP 3: CATCH - Use string comparison as fallback")
$sel.TypeParagraph()
$sel.Font.Name = "Consolas"
$sel.Font.Size = 9
$sel.TypeText("IF `$latestVersion -ne `$currentVersion THEN needsAttention = TRUE")
$sel.TypeParagraph()
$sel.Font.Name = "Calibri"
$sel.Font.Size = 11
$sel.TypeParagraph()

$sel.Style = "Heading 2"
$sel.TypeText("6.3 Download Application Flow")
$sel.TypeParagraph()
$sel.Style = "Normal"
$sel.TypeText("1. Get application context from button.Tag")
$sel.TypeParagraph()
$sel.TypeText("2. Prepare download directory: C:\ProgramData\AppPackMate\Downloads\[winget_id]")
$sel.TypeParagraph()
$sel.TypeText("3. Execute: winget download --id=[winget_id] --exact --download-directory=[path]")
$sel.TypeParagraph()
$sel.TypeText("4. Capture stdout/stderr to temp files")
$sel.TypeParagraph()
$sel.TypeText("5. Open Windows Explorer to download folder")
$sel.TypeParagraph()
$sel.TypeText("6. Cleanup temp files")
$sel.TypeParagraph()
$sel.TypeParagraph()

$sel.Style = "Heading 2"
$sel.TypeText("6.4 Email Notification Flow")
$sel.TypeParagraph()
$sel.Style = "Normal"

$sel.Font.Bold = 1
$sel.TypeText("VALIDATION:")
$sel.TypeParagraph()
$sel.Font.Bold = 0
$sel.TypeText("- Check if appowner field is not empty")
$sel.TypeParagraph()
$sel.TypeText("- Show warning if no owner defined")
$sel.TypeParagraph()
$sel.TypeParagraph()

$sel.Font.Bold = 1
$sel.TypeText("TRY: Outlook COM Integration")
$sel.TypeParagraph()
$sel.Font.Bold = 0
$sel.Font.Name = "Consolas"
$sel.Font.Size = 9
$sel.TypeText("`$outlook = New-Object -ComObject Outlook.Application")
$sel.TypeParagraph()
$sel.TypeText("`$mail = `$outlook.CreateItem(0)  # olMailItem")
$sel.TypeParagraph()
$sel.TypeText("`$mail.To = `$app.appowner")
$sel.TypeParagraph()
$sel.TypeText("`$mail.Subject = 'Application Requires Update...'")
$sel.TypeParagraph()
$sel.TypeText("`$mail.Body = [Email Template]")
$sel.TypeParagraph()
$sel.TypeText("`$mail.Display()  # Opens draft (does NOT send)")
$sel.TypeParagraph()
$sel.Font.Name = "Calibri"
$sel.Font.Size = 11
$sel.TypeParagraph()

$sel.Font.Bold = 1
$sel.TypeText("FALLBACK: Email Draft Window")
$sel.TypeParagraph()
$sel.Font.Bold = 0
$sel.TypeText("- Show WPF window with email fields (read-only)")
$sel.TypeParagraph()
$sel.TypeText("- Note: 'Outlook is not installed on this machine'")
$sel.TypeParagraph()
$sel.TypeText("- 'Copy Email Details' button copies to clipboard")
$sel.TypeParagraph()
$sel.TypeParagraph()

$sel.Style = "Heading 2"
$sel.TypeText("6.5 Import/Export Flow")
$sel.TypeParagraph()
$sel.Style = "Normal"

$sel.Font.Bold = 1
$sel.TypeText("IMPORT:")
$sel.TypeParagraph()
$sel.Font.Bold = 0
$sel.TypeText("- Open file dialog (CSV or XLSX)")
$sel.TypeParagraph()
$sel.TypeText("- Parse file content")
$sel.TypeParagraph()
$sel.TypeText("- Validate required columns: AppName, WingetID, AppID")
$sel.TypeParagraph()
$sel.TypeText("- Process each row: Add new / Update existing / Skip unchanged")
$sel.TypeParagraph()
$sel.TypeText("- Save updated JSON")
$sel.TypeParagraph()
$sel.TypeText("- Show results: Added: X, Updated: Y, Skipped: Z")
$sel.TypeParagraph()
$sel.TypeParagraph()

$sel.Font.Bold = 1
$sel.TypeText("EXPORT:")
$sel.TypeParagraph()
$sel.Font.Bold = 0
$sel.TypeText("- Open save dialog (CSV or XLSX)")
$sel.TypeParagraph()
$sel.TypeText("- Read JSON applications")
$sel.TypeParagraph()
$sel.TypeText("- Transform to export format")
$sel.TypeParagraph()
$sel.TypeText("- Write file and open Explorer")
$sel.TypeParagraph()
$sel.InsertBreak(7)

# Section 7
$sel.Style = "Heading 1"
$sel.TypeText("7. User Interaction Flows")
$sel.TypeParagraph()

$sel.Style = "Heading 2"
$sel.TypeText("7.1 Search/Filter Applications")
$sel.TypeParagraph()
$sel.Style = "Normal"
$sel.Font.Name = "Consolas"
$sel.Font.Size = 9
$sel.TypeText("TextChanged Event Handler (main.ps1:108-120)")
$sel.TypeParagraph()
$sel.TypeText("`$filterText = `$SearchBox.Text.ToLower()")
$sel.TypeParagraph()
$sel.TypeText("`$view = [CollectionViewSource]::GetDefaultView(`$GlobalAttentionApps)")
$sel.TypeParagraph()
$sel.TypeText("`$view.Filter = { `$_.AppName.ToLower().Contains(`$filterText) }")
$sel.TypeParagraph()
$sel.TypeText("`$view.Refresh()")
$sel.TypeParagraph()
$sel.Font.Name = "Calibri"
$sel.Font.Size = 11
$sel.TypeParagraph()

$sel.Style = "Heading 2"
$sel.TypeText("7.2 Cancel Operation")
$sel.TypeParagraph()
$sel.Style = "Normal"
$sel.TypeText("- Set `$script:CancelRequested = `$true")
$sel.TypeParagraph()
$sel.TypeText("- On next iteration: IF (CancelRequested) { break }")
$sel.TypeParagraph()
$sel.TypeText("- Update StatusText: 'Scan cancelled' (Red)")
$sel.TypeParagraph()
$sel.TypeParagraph()

$sel.Style = "Heading 2"
$sel.TypeText("7.3 View Release Notes")
$sel.TypeParagraph()
$sel.Style = "Normal"
$sel.TypeText("- Get app from button.Tag")
$sel.TypeParagraph()
$sel.TypeText("- Execute: winget show --id [winget_id] --exact")
$sel.TypeParagraph()
$sel.TypeText("- Clean output via Clean-ReleaseNoteOutput")
$sel.TypeParagraph()
$sel.TypeText("- Display in modal window via Show-TextWindow")
$sel.TypeParagraph()
$sel.TypeParagraph()

$sel.Style = "Heading 2"
$sel.TypeText("7.4 Raise ITSM Request")
$sel.TypeParagraph()
$sel.Style = "Normal"
$sel.Font.Name = "Consolas"
$sel.Font.Size = 9
$sel.TypeText("`$ITSMRequestURL = 'https://www.servicenow.com'")
$sel.TypeParagraph()
$sel.TypeText("Start-Process `$ITSMRequestURL  # Opens in default browser")
$sel.TypeParagraph()
$sel.Font.Name = "Calibri"
$sel.Font.Size = 11
$sel.InsertBreak(7)

# Section 8
$sel.Style = "Heading 1"
$sel.TypeText("8. File System Operations")
$sel.TypeParagraph()

$sel.Style = "Heading 2"
$sel.TypeText("Read Operations")
$sel.TypeParagraph()
$sel.Style = "Normal"
$sel.TypeText("- .\UIXAML\MainWindow.xaml: Load UI definition (startup)")
$sel.TypeParagraph()
$sel.TypeText("- C:\ProgramData\AppPackMate\JSON\Winget.json: Application config (scan, import)")
$sel.TypeParagraph()
$sel.TypeText("- .\JSON\Winget.json: Template JSON (first launch only)")
$sel.TypeParagraph()
$sel.TypeParagraph()

$sel.Style = "Heading 2"
$sel.TypeText("Write Operations")
$sel.TypeParagraph()
$sel.Style = "Normal"
$sel.TypeText("- C:\ProgramData\AppPackMate\: Base data directory (first launch)")
$sel.TypeParagraph()
$sel.TypeText("- C:\ProgramData\AppPackMate\Logs\: Log directory (first launch)")
$sel.TypeParagraph()
$sel.TypeText("- C:\ProgramData\AppPackMate\Downloads\: Download directory (first launch)")
$sel.TypeParagraph()
$sel.TypeText("- C:\ProgramData\AppPackMate\JSON\Winget.json: Working config (first launch, import)")
$sel.TypeParagraph()
$sel.TypeText("- C:\ProgramData\AppPackMate\Logs\AppPackMate_*.log: Main log (every operation)")
$sel.TypeParagraph()
$sel.TypeText("- C:\ProgramData\AppPackMate\Logs\SendEmail.log: Email log")
$sel.TypeParagraph()
$sel.TypeText("- C:\ProgramData\AppPackMate\Logs\ImportExport.log: Import/Export log")
$sel.TypeParagraph()
$sel.TypeText("- C:\ProgramData\AppPackMate\Downloads\[winget_id]\: Downloaded files")
$sel.TypeParagraph()
$sel.TypeParagraph()

$sel.Style = "Heading 2"
$sel.TypeText("File I/O Patterns")
$sel.TypeParagraph()
$sel.Style = "Normal"
$sel.Font.Name = "Consolas"
$sel.Font.Size = 9
$sel.TypeText("# Directory Creation (Safe)")
$sel.TypeParagraph()
$sel.TypeText("if (-not (Test-Path `$path)) {")
$sel.TypeParagraph()
$sel.TypeText("    New-Item -Path `$path -ItemType Directory -Force")
$sel.TypeParagraph()
$sel.TypeText("}")
$sel.TypeParagraph()
$sel.TypeParagraph()
$sel.TypeText("# File Writing (UTF-8)")
$sel.TypeParagraph()
$sel.TypeText("`$content | Out-File -FilePath `$logFile -Append -Encoding UTF8")
$sel.TypeParagraph()
$sel.TypeParagraph()
$sel.TypeText("# JSON Writing")
$sel.TypeParagraph()
$sel.TypeText("`$jsonData | ConvertTo-Json -Depth 10 | Set-Content -Path `$JsonPath -Encoding UTF8")
$sel.TypeParagraph()
$sel.Font.Name = "Calibri"
$sel.Font.Size = 11
$sel.InsertBreak(7)

# Section 9
$sel.Style = "Heading 1"
$sel.TypeText("9. External System Integrations")
$sel.TypeParagraph()

$sel.Style = "Heading 2"
$sel.TypeText("9.1 Windows Package Manager (Winget)")
$sel.TypeParagraph()
$sel.Style = "Normal"

$sel.Font.Bold = 1
$sel.TypeText("Commands Executed:")
$sel.TypeParagraph()
$sel.Font.Bold = 0
$sel.TypeText("- winget show --id [id] --exact: Query package info")
$sel.TypeParagraph()
$sel.TypeText("- winget download --id=[id] --exact --download-directory=[path]: Download installer")
$sel.TypeParagraph()
$sel.TypeParagraph()

$sel.Font.Bold = 1
$sel.TypeText("Security Measures:")
$sel.TypeParagraph()
$sel.Font.Bold = 0
$sel.TypeText("- Package IDs are quoted to prevent shell injection")
$sel.TypeParagraph()
$sel.TypeText("- STDERR captured separately for error handling")
$sel.TypeParagraph()
$sel.TypeText("- Output sanitized via Clean-ReleaseNoteOutput")
$sel.TypeParagraph()
$sel.TypeParagraph()

$sel.Style = "Heading 2"
$sel.TypeText("9.2 Outlook COM Integration")
$sel.TypeParagraph()
$sel.Style = "Normal"
$sel.Font.Name = "Consolas"
$sel.Font.Size = 9
$sel.TypeText("`$outlook = New-Object -ComObject Outlook.Application")
$sel.TypeParagraph()
$sel.TypeText("`$mail = `$outlook.CreateItem(0)  # olMailItem")
$sel.TypeParagraph()
$sel.Font.Name = "Calibri"
$sel.Font.Size = 11
$sel.TypeParagraph()
$sel.TypeText("- No credentials stored by AppPackMate")
$sel.TypeParagraph()
$sel.TypeText("- Authentication handled by Windows/Outlook")
$sel.TypeParagraph()
$sel.TypeText("- User must manually send email (no auto-send)")
$sel.TypeParagraph()
$sel.TypeParagraph()

$sel.Style = "Heading 2"
$sel.TypeText("9.3 Default Browser Integration")
$sel.TypeParagraph()
$sel.Style = "Normal"
$sel.TypeText("- ITSM Portal: Start-Process `$ITSMRequestURL")
$sel.TypeParagraph()
$sel.TypeText("- Explorer: Start-Process 'explorer.exe' -ArgumentList `$downloadDir")
$sel.TypeParagraph()
$sel.InsertBreak(7)

# Section 10
$sel.Style = "Heading 1"
$sel.TypeText("10. Security Considerations")
$sel.TypeParagraph()

$sel.Style = "Heading 2"
$sel.TypeText("10.1 File Access Security")
$sel.TypeParagraph()
$sel.Style = "Normal"
$sel.TypeText("- Read-only installation: MSIX packages install to read-only WindowsApps")
$sel.TypeParagraph()
$sel.TypeText("- Writable data isolation: All writes to C:\ProgramData\AppPackMate")
$sel.TypeParagraph()
$sel.TypeText("- No path traversal: Full absolute paths used throughout")
$sel.TypeParagraph()
$sel.TypeText("- Temp file cleanup: Temp files removed after use")
$sel.TypeParagraph()
$sel.TypeParagraph()

$sel.Style = "Heading 2"
$sel.TypeText("10.2 External Command Security")
$sel.TypeParagraph()
$sel.Style = "Normal"
$sel.TypeText("- Command injection prevention: Package IDs quoted")
$sel.TypeParagraph()
$sel.TypeText("- Shell metacharacter handling: No user input contains shell operators")
$sel.TypeParagraph()
$sel.TypeText("- Output sanitization: ANSI escape codes removed")
$sel.TypeParagraph()
$sel.TypeText("- Error isolation: STDERR captured separately")
$sel.TypeParagraph()
$sel.TypeParagraph()

$sel.Style = "Heading 2"
$sel.TypeText("10.3 Sensitive Data Handling")
$sel.TypeParagraph()
$sel.Style = "Normal"
$sel.TypeText("- App owner emails: Stored in JSON, displayed in UI")
$sel.TypeParagraph()
$sel.TypeText("- Email credentials: Not managed by app (Outlook handles)")
$sel.TypeParagraph()
$sel.TypeText("- Log files: Timestamped, accessible in ProgramData")
$sel.TypeParagraph()
$sel.TypeText("- Downloaded installers: Stored in known location")
$sel.TypeParagraph()
$sel.TypeParagraph()

$sel.Style = "Heading 2"
$sel.TypeText("10.4 Permission Model")
$sel.TypeParagraph()
$sel.Style = "Normal"
$sel.Font.Bold = 1
$sel.TypeText("AppPackMate runs with user privileges (no elevation required)")
$sel.TypeParagraph()
$sel.Font.Bold = 0
$sel.TypeParagraph()
$sel.TypeText("Required Permissions:")
$sel.TypeParagraph()
$sel.TypeText("- Read: Installation directory (WindowsApps)")
$sel.TypeParagraph()
$sel.TypeText("- Read/Write: C:\ProgramData\AppPackMate")
$sel.TypeParagraph()
$sel.TypeText("- Execute: winget.exe (must be installed)")
$sel.TypeParagraph()
$sel.TypeText("- COM: Outlook.Application (optional)")
$sel.TypeParagraph()
$sel.TypeText("- Network: Default browser for ITSM URL")
$sel.TypeParagraph()
$sel.TypeParagraph()
$sel.Font.Bold = 1
$sel.TypeText("NO ELEVATED PRIVILEGES REQUIRED")
$sel.TypeParagraph()
$sel.TypeText("NO ADMIN RIGHTS REQUIRED (unless ProgramData is restricted)")
$sel.TypeParagraph()
$sel.Font.Bold = 0
$sel.InsertBreak(7)

# Section 11
$sel.Style = "Heading 1"
$sel.TypeText("11. Error Handling Patterns")
$sel.TypeParagraph()

$sel.Style = "Heading 2"
$sel.TypeText("Pattern 1: Try-Catch with Logging")
$sel.TypeParagraph()
$sel.Style = "Normal"
$sel.Font.Name = "Consolas"
$sel.Font.Size = 9
$sel.TypeText("try {")
$sel.TypeParagraph()
$sel.TypeText("    `$result = Some-Operation")
$sel.TypeParagraph()
$sel.TypeText("}")
$sel.TypeParagraph()
$sel.TypeText("catch {")
$sel.TypeParagraph()
$sel.TypeText("    Append-Output 'Error: `$_' -OutputBox `$OutputBox -LogFile `$logFile")
$sel.TypeParagraph()
$sel.TypeText("    Update-Status 'Operation failed' '#E74C3C'  # Red")
$sel.TypeParagraph()
$sel.TypeText("}")
$sel.TypeParagraph()
$sel.Font.Name = "Calibri"
$sel.Font.Size = 11
$sel.TypeParagraph()

$sel.Style = "Heading 2"
$sel.TypeText("Pattern 2: Null/Empty Validation")
$sel.TypeParagraph()
$sel.Style = "Normal"
$sel.Font.Name = "Consolas"
$sel.Font.Size = 9
$sel.TypeText("if ([string]::IsNullOrWhiteSpace(`$app.appowner)) {")
$sel.TypeParagraph()
$sel.TypeText("    [System.Windows.MessageBox]::Show(")
$sel.TypeParagraph()
$sel.TypeText("        'No app owner defined for `$(`$app.AppName)',")
$sel.TypeParagraph()
$sel.TypeText("        'Warning', 'OK', 'Warning'")
$sel.TypeParagraph()
$sel.TypeText("    )")
$sel.TypeParagraph()
$sel.TypeText("    return")
$sel.TypeParagraph()
$sel.TypeText("}")
$sel.TypeParagraph()
$sel.Font.Name = "Calibri"
$sel.Font.Size = 11
$sel.TypeParagraph()

$sel.Style = "Heading 2"
$sel.TypeText("Pattern 3: Version Parsing Fallback")
$sel.TypeParagraph()
$sel.Style = "Normal"
$sel.Font.Name = "Consolas"
$sel.Font.Size = 9
$sel.TypeText("try {")
$sel.TypeParagraph()
$sel.TypeText("    `$v1 = [version]`$latestVersion")
$sel.TypeParagraph()
$sel.TypeText("    `$v2 = [version]`$currentVersion")
$sel.TypeParagraph()
$sel.TypeText("    `$needsAttention = `$v1 -gt `$v2")
$sel.TypeParagraph()
$sel.TypeText("}")
$sel.TypeParagraph()
$sel.TypeText("catch {")
$sel.TypeParagraph()
$sel.TypeText("    # Fallback to string comparison")
$sel.TypeParagraph()
$sel.TypeText("    `$needsAttention = `$latestVersion -ne `$currentVersion")
$sel.TypeParagraph()
$sel.TypeText("}")
$sel.TypeParagraph()
$sel.Font.Name = "Calibri"
$sel.Font.Size = 11
$sel.TypeParagraph()

$sel.Style = "Heading 2"
$sel.TypeText("Status Color Coding")
$sel.TypeParagraph()
$sel.Style = "Normal"
$sel.TypeText("- Green (#27AE60): Success / Ready")
$sel.TypeParagraph()
$sel.TypeText("- Orange (#E67E22): In Progress")
$sel.TypeParagraph()
$sel.TypeText("- Red (#E74C3C): Error / Cancelled")
$sel.TypeParagraph()
$sel.TypeText("- Purple (#9B59B6): Loading")
$sel.TypeParagraph()
$sel.TypeText("- Blue (#3498DB): ITSM Operations")
$sel.TypeParagraph()
$sel.TypeText("- Teal (#16A085): Downloads")
$sel.TypeParagraph()
$sel.InsertBreak(7)

# Section 12
$sel.Style = "Heading 1"
$sel.TypeText("12. Data Structures")
$sel.TypeParagraph()

$sel.Style = "Heading 2"
$sel.TypeText("12.1 ObservableCollection for UI Binding")
$sel.TypeParagraph()
$sel.Style = "Normal"
$sel.Font.Name = "Consolas"
$sel.Font.Size = 9
$sel.TypeText("`$GlobalAttentionApps = New-Object System.Collections.ObjectModel.ObservableCollection[Object]")
$sel.TypeParagraph()
$sel.Font.Name = "Calibri"
$sel.Font.Size = 11
$sel.TypeText("Purpose: Enables real-time UI updates when items are added/removed")
$sel.TypeParagraph()
$sel.TypeParagraph()

$sel.Style = "Heading 2"
$sel.TypeText("12.2 Application Object Structure")
$sel.TypeParagraph()
$sel.Style = "Normal"
$sel.Font.Name = "Consolas"
$sel.Font.Size = 9
$sel.TypeText("[PSCustomObject]@{")
$sel.TypeParagraph()
$sel.TypeText("    AppName        = 'Microsoft Visual Studio Code'")
$sel.TypeParagraph()
$sel.TypeText("    winget_id      = 'Microsoft.VisualStudioCode'")
$sel.TypeParagraph()
$sel.TypeText("    version        = '1.85.0'")
$sel.TypeParagraph()
$sel.TypeText("    LatestVersion  = '1.86.0'")
$sel.TypeParagraph()
$sel.TypeText("    appowner       = 'dev-team@company.com'")
$sel.TypeParagraph()
$sel.TypeText("    application_id = 'SoftwareID0001'")
$sel.TypeParagraph()
$sel.TypeText("}")
$sel.TypeParagraph()
$sel.Font.Name = "Calibri"
$sel.Font.Size = 11
$sel.TypeParagraph()

$sel.Style = "Heading 2"
$sel.TypeText("12.3 JSON Configuration Structure")
$sel.TypeParagraph()
$sel.Style = "Normal"
$sel.Font.Name = "Consolas"
$sel.Font.Size = 9
$sel.TypeText("{")
$sel.TypeParagraph()
$sel.TypeText("  `"applications`": [")
$sel.TypeParagraph()
$sel.TypeText("    {")
$sel.TypeParagraph()
$sel.TypeText("      `"AppName`": `"Microsoft Visual Studio Code`",")
$sel.TypeParagraph()
$sel.TypeText("      `"winget_id`": `"Microsoft.VisualStudioCode`",")
$sel.TypeParagraph()
$sel.TypeText("      `"version`": `"1.85.0`",")
$sel.TypeParagraph()
$sel.TypeText("      `"appowner`": `"dev-team@company.com`",")
$sel.TypeParagraph()
$sel.TypeText("      `"application_id`": `"SoftwareID0001`"")
$sel.TypeParagraph()
$sel.TypeText("    }")
$sel.TypeParagraph()
$sel.TypeText("  ]")
$sel.TypeParagraph()
$sel.TypeText("}")
$sel.TypeParagraph()
$sel.Font.Name = "Calibri"
$sel.Font.Size = 11
$sel.InsertBreak(7)

# Quick Reference
$sel.Style = "Heading 1"
$sel.TypeText("Quick Reference Card")
$sel.TypeParagraph()

$sel.Style = "Heading 2"
$sel.TypeText("Key File Locations")
$sel.TypeParagraph()
$sel.Style = "Normal"
$sel.TypeText("- Main Entry Point: .\main.ps1")
$sel.TypeParagraph()
$sel.TypeText("- UI Definition: .\UIXAML\MainWindow.xaml")
$sel.TypeParagraph()
$sel.TypeText("- Working Config: C:\ProgramData\AppPackMate\JSON\Winget.json")
$sel.TypeParagraph()
$sel.TypeText("- Main Log: C:\ProgramData\AppPackMate\Logs\AppPackMate_YYYY-MM-DD.log")
$sel.TypeParagraph()
$sel.TypeText("- Downloads: C:\ProgramData\AppPackMate\Downloads\[winget_id]\")
$sel.TypeParagraph()
$sel.TypeParagraph()

$sel.Style = "Heading 2"
$sel.TypeText("Key Functions")
$sel.TypeParagraph()
$sel.Style = "Normal"
$sel.TypeText("- Show-MainWindow (LoadUI): Load and display UI")
$sel.TypeParagraph()
$sel.TypeText("- Get-VersionReport (ReportingFunctions): Scan all applications")
$sel.TypeParagraph()
$sel.TypeText("- Download-AppMedia (WingetFunctions): Download via winget")
$sel.TypeParagraph()
$sel.TypeText("- Send-AppUpdateEmail (SendEmail): Create email notification")
$sel.TypeParagraph()
$sel.TypeText("- Show-ImportExportDialog (ImportExportTools): Import/Export UI")
$sel.TypeParagraph()
$sel.TypeParagraph()

$sel.Style = "Heading 2"
$sel.TypeText("External Commands")
$sel.TypeParagraph()
$sel.Style = "Normal"
$sel.TypeText("- winget show --id [id] --exact: Query package info")
$sel.TypeParagraph()
$sel.TypeText("- winget download --id=[id] --exact --download-directory=[path]: Download installer")
$sel.TypeParagraph()

# Save
$doc.SaveAs($docPath)
$doc.Close()
$word.Quit()

Write-Host "Document created: $docPath"
