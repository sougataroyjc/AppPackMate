# AppPackMate

**Windows Application Version Management Tool**

AppPackMate is a PowerShell-based desktop application with a modern WPF interface designed for IT administrators and application packaging teams. It monitors installed applications via Windows Package Manager (winget), compares versions against a configured application list, and provides tools for managing application updates.

---

## Table of Contents

1. [Features](#features)
2. [System Requirements](#system-requirements)
3. [Installation](#installation)
4. [Project Structure](#project-structure)
5. [Configuration](#configuration)
6. [User Guide](#user-guide)
7. [Technical Documentation](#technical-documentation)
8. [Module Reference](#module-reference)
9. [Troubleshooting](#troubleshooting)

---

## Features

- **Version Scanning**: Automatically checks installed applications against winget repository
- **Update Detection**: Identifies applications with newer versions available
- **Import/Export**: Bulk import and export application lists via CSV/Excel
- **Email Notifications**: Send update notifications to application owners via Outlook
- **Download Management**: Download application installers directly via winget
- **Release Notes**: View detailed release notes for each application
- **ITSM Integration**: Quick link to raise packaging requests in ServiceNow
- **Activity Logging**: Comprehensive logging of all operations
- **Search & Filter**: Real-time search functionality for application lists
- **MSIX Compatible**: Designed for deployment via MSIX packaging

---

## System Requirements

- Windows 10/11
- PowerShell 5.1 or later
- Windows Package Manager (winget) installed
- .NET Framework 4.7.2 or later (for WPF)
- Microsoft Outlook (optional, for email integration)
- ImportExcel PowerShell module (optional, for Excel import/export)

---

## Installation

### Running Locally

```powershell
cd C:\Path\To\AppPackMate
.\main.ps1
```

### MSIX Deployment

The application is designed for MSIX packaging:
- Installation folder (WindowsApps) is **read-only**
- All writable data is stored in `C:\ProgramData\AppPackMate`
- On first launch, the JSON template is copied from the install directory to ProgramData

---

## Project Structure

```
AppPackMate/
├── main.ps1                              # Entry point - initializes UI and orchestrates modules
├── AppPackMate.exe                       # Compiled executable (PS2EXE)
├── README.md                             # This documentation file
├── CLAUDE.md                             # Development instructions
│
├── UIXAML/
│   └── MainWindow.xaml                   # WPF UI definition with styling
│
├── Modules/
│   ├── UITools/
│   │   └── LoadUI.psm1                   # XAML loading and UI initialization
│   │
│   ├── WingetTools/
│   │   └── WingetFunctions.psm1          # Winget package queries and downloads
│   │
│   ├── ReportingTools/
│   │   └── ReportingFunctions.psm1       # Version comparison and reporting
│   │
│   ├── AnalyzeAppTools/
│   │   └── AnalyzeAppTools.psm1          # App analysis and text display utilities
│   │
│   ├── SendEmail/
│   │   └── SendEmail.psm1                # Outlook/email notification system
│   │
│   └── ImportExportTools/
│       └── ImportExportTools.psm1        # CSV/Excel import and export
│
└── JSON/
    └── Winget.json                       # Template application database
```

### Data Directory (Writable)

```
C:\ProgramData\AppPackMate/
├── JSON/
│   └── Winget.json                       # Working copy of application database
├── Downloads/                            # Downloaded application installers
└── Logs/                                 # Timestamped log files
    ├── AppPackMate_YYYY-MM-DD.log        # Main application log
    ├── AnalyzeAppTools.log               # Analysis operations log
    ├── SendEmail.log                     # Email operations log
    └── ImportExport.log                  # Import/Export operations log
```

---

## Configuration

### JSON Schema

The application database is stored in `Winget.json` with the following structure:

```json
{
    "applications": [
        {
            "AppName": "Application Display Name",
            "winget_id": "Publisher.AppName",
            "version": "1.0.0",
            "appowner": "owner@company.com",
            "application_id": "SoftwareID0001"
        }
    ]
}
```

#### Field Descriptions

| Field | Type | Required | Description |
|-------|------|----------|-------------|
| `AppName` | string | Yes | Display name of the application |
| `winget_id` | string | Yes | Winget package identifier (e.g., "Google.Chrome") |
| `version` | string | Yes | Current/expected version number |
| `appowner` | string | No | Email address of the application owner |
| `application_id` | string | Yes | Unique identifier for the application |

### CSV/Excel Import Format

When importing applications, use the following column headers:

| Column | Required | Description |
|--------|----------|-------------|
| `AppName` | Yes | Application display name |
| `AppID` | Yes | Unique application identifier |
| `WingetID` | Yes | Winget package ID |
| `AppVersion` | No | Version number (defaults to "0.0.0") |
| `AppOwner` | No | Owner email (defaults to "appowner") |

**Example CSV:**
```csv
AppName,AppID,WingetID,AppVersion,AppOwner
Google Chrome,SoftwareID0001,Google.Chrome,131,IT Department
Mozilla Firefox,SoftwareID0002,Mozilla.Firefox,132,IT Department
```

---

## User Guide

### Main Interface

The application window is divided into three main sections:

1. **Header**: Contains the title and action buttons
2. **Main Content**: Split into Applications List (left) and Activity Log (right)
3. **Footer**: Shows developer credit and current status

### Scanning for Updates

1. Click the **"Scan for Updates"** button
2. The application will query winget for each configured application
3. Applications with available updates appear in the "Applications Requiring Attention" list
4. Progress is displayed in the Activity Log panel

### Managing Application List

#### Import Applications
1. Click **"Import/Export Apps"**
2. Select **"Import Apps"**
3. Choose a CSV or Excel file with the required columns
4. The system will:
   - Add new applications (if `AppID` doesn't exist)
   - Update existing applications (if version differs)
   - Skip unchanged entries
5. A summary shows the number of added, updated, and skipped entries

#### Export Applications
1. Click **"Import/Export Apps"**
2. Select **"Export Apps"**
3. Choose save location and format (CSV or Excel)
4. The exported file opens in File Explorer

### Application Actions

For each application requiring attention, four action buttons are available:

| Button | Color | Action |
|--------|-------|--------|
| **Release Notes** | Purple | View winget package details and release notes |
| **Download** | Teal | Download the installer via winget to Downloads folder |
| **Send Email** | Orange | Open email draft to notify the application owner |
| **Raise Packaging Request** | Blue | Open ITSM portal in browser |

### Email Notifications

When clicking "Send Email":
- If Outlook is installed: Opens a new email draft in Outlook
- If Outlook is not available: Shows a custom email preview window with copy functionality

**Email Template:**
```
Subject: Application Requires Update, please raise packaging request

Hi,

This is to inform you that [Application] is updated from [OldVersion] to [NewVersion].
Requesting you to please review the latest version of app and raise a packaging request.

Regards,
Application Packaging Team
```

### Searching Applications

Use the search box in the upper right to filter applications by name. The filter applies in real-time as you type.

---

## Technical Documentation

### Entry Point: main.ps1

The `main.ps1` file serves as the application entry point and orchestrates all modules.

#### Initialization Flow

1. **Path Resolution**: Determines script location and sets up data paths
2. **Directory Creation**: Creates `C:\ProgramData\AppPackMate` folder structure
3. **JSON Initialization**: Copies template JSON on first launch
4. **Module Loading**: Imports all PowerShell modules with global scope
5. **UI Initialization**: Loads and displays the main window
6. **Event Binding**: Connects UI controls to handler functions

#### Key Variables

| Variable | Description |
|----------|-------------|
| `$AppDataRoot` | `C:\ProgramData\AppPackMate` |
| `$LogDir` | Log files directory |
| `$DownloadBaseDir` | Downloaded files directory |
| `$JsonDir` | JSON configuration directory |
| `$GlobalAttentionApps` | ObservableCollection of apps needing updates |
| `$script:CancelRequested` | Flag for cancellation requests |
| `$script:ITSMRequestURL` | ServiceNow portal URL |

#### Helper Functions

##### Update-Status
```powershell
function Update-Status {
    param([string]$Text, [string]$Color = "#27AE60")
}
```
Updates the status bar text with optional color.

##### Update-AttentionCount
```powershell
function Update-AttentionCount
```
Updates the attention count display based on `$GlobalAttentionApps.Count`.

---

## Module Reference

### UITools/LoadUI.psm1

Handles XAML loading and window initialization.

#### Functions

##### Set-WindowIcon
```powershell
function Set-WindowIcon {
    param($window)
}
```
Sets the application window icon from `icon.png` if available.

**Parameters:**
- `$window`: WPF Window object

##### Show-MainWindow
```powershell
function Show-MainWindow
```
Loads the MainWindow.xaml file and returns the initialized WPF Window object.

**Returns:** `System.Windows.Window` - The main application window

---

### WingetTools/WingetFunctions.psm1

Provides functions for interacting with Windows Package Manager (winget).

#### Functions

##### Clean-WingetOutput
```powershell
function Clean-WingetOutput {
    param([string]$rawOutput)
}
```
Cleans winget command output by removing control characters and empty lines.

**Parameters:**
- `$rawOutput`: Raw string output from winget command

**Returns:** `string` - Cleaned output text

##### Get-DownloadPath
```powershell
function Get-DownloadPath {
    param(
        $app,
        [Parameter(Mandatory=$true)]
        [string]$DownloadBaseDir
    )
}
```
Creates and returns the download directory path for an application.

**Parameters:**
- `$app`: Application object with `winget_id` property
- `$DownloadBaseDir`: Base directory for downloads

**Returns:** `string` - Full path to application download directory

##### Append-Output
```powershell
function Append-Output {
    param(
        [string]$Text,
        [System.Windows.Controls.TextBox]$OutputBox,
        [string]$LogFile
    )
}
```
Appends timestamped text to both the UI output box and log file.

**Parameters:**
- `$Text`: Message to append
- `$OutputBox`: WPF TextBox control (optional)
- `$LogFile`: Path to log file (optional)

##### Download-AppMedia
```powershell
function Download-AppMedia {
    param(
        $App,
        [Parameter(Mandatory=$true)]
        [string]$DownloadBaseDir,
        [System.Windows.Controls.TextBox]$OutputBox,
        [string]$LogFile
    )
}
```
Downloads application installer using winget's download command.

**Parameters:**
- `$App`: Application object with `AppName` and `winget_id` properties
- `$DownloadBaseDir`: Base directory for downloads
- `$OutputBox`: WPF TextBox for status output
- `$LogFile`: Path to log file

**Behavior:**
1. Creates application-specific download folder
2. Executes `winget download --id [ID] --exact`
3. Opens File Explorer to download location on success

---

### ReportingTools/ReportingFunctions.psm1

Handles version comparison and report generation.

#### Functions

##### Append-Output
```powershell
function Append-Output {
    param(
        [string]$Text,
        [System.Windows.Controls.TextBox]$OutputBox,
        [string]$LogFile
    )
}
```
Same as WingetFunctions version - appends timestamped output.

##### Get-VersionReport
```powershell
function Get-VersionReport {
    param(
        [string]$JsonPath,
        [System.Windows.Controls.TextBox]$OutputBox,
        [ref]$AttentionApps,
        [ref]$CancelFlag,
        [System.Windows.Controls.ProgressBar]$ProgressBar,
        [string]$LogFile,
        [scriptblock]$OnComplete
    )
}
```
Main scanning function that checks all configured applications for updates.

**Parameters:**
- `$JsonPath`: Path to Winget.json configuration
- `$OutputBox`: WPF TextBox for status output
- `$AttentionApps`: Reference to ObservableCollection for results
- `$CancelFlag`: Reference to cancellation flag
- `$ProgressBar`: Optional progress bar control
- `$LogFile`: Path to log file
- `$OnComplete`: Scriptblock to execute on completion

**Process Flow:**
1. Loads application list from JSON
2. For each application:
   - Queries winget for latest version
   - Compares with configured version
   - Adds to AttentionApps if update available
3. Calls OnComplete callback when finished

**Version Comparison Logic:**
- Attempts to parse as `[version]` type for accurate comparison
- Falls back to string comparison if parsing fails
- Only flags if newer version is greater

---

### AnalyzeAppTools/AnalyzeAppTools.psm1

Provides utility functions for application analysis and display.

#### Functions

##### Write-Log
```powershell
function Write-Log {
    param ([string]$Message)
}
```
Writes timestamped messages to `AnalyzeAppTools.log`.

**Parameters:**
- `$Message`: Log message text

##### Show-TextWindow
```powershell
function Show-TextWindow {
    param($title, $text)
}
```
Displays a modal window with scrollable text content.

**Parameters:**
- `$title`: Window title
- `$text`: Content to display

**Window Features:**
- 900x700 pixels, centered on screen
- Blue header with title
- Scrollable text area with Consolas font
- Close button in footer

##### Clean-ReleaseNoteOutput
```powershell
function Clean-ReleaseNoteOutput {
    param([string]$rawOutput)
}
```
Cleans winget show output for display as release notes.

**Parameters:**
- `$rawOutput`: Raw output from `winget show` command

**Returns:** `string` - Cleaned release notes text

---

### SendEmail/SendEmail.psm1

Handles email notification functionality.

#### Functions

##### Send-AppUpdateEmail
```powershell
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
}
```
Sends an update notification email to the application owner.

**Parameters:**
- `$AppOwner`: Recipient email address
- `$ApplicationName`: Name of the application
- `$OlderVersion`: Current version
- `$LatestVersion`: New available version

**Returns:** `bool` - True if email draft was opened successfully

**Behavior:**
1. Attempts to use Outlook COM object
2. If successful: Creates and displays email draft in Outlook
3. If Outlook unavailable: Shows custom email preview window

##### Show-EmailDraftWindow
```powershell
function Show-EmailDraftWindow {
    param(
        [string]$To,
        [string]$Subject,
        [string]$Body,
        [string]$AppName
    )
}
```
Displays a fallback email preview window when Outlook is not available.

**Parameters:**
- `$To`: Recipient email address
- `$Subject`: Email subject line
- `$Body`: Email body text
- `$AppName`: Application name for window title

**Window Features:**
- Orange header indicating Outlook unavailable
- Read-only To, Subject, and Body fields
- "Copy Email Details" button (copies all to clipboard)
- Close button

##### Write-EmailLog
```powershell
function Write-EmailLog {
    param ([string]$Message)
}
```
Writes timestamped messages to `SendEmail.log`.

---

### ImportExportTools/ImportExportTools.psm1

Handles bulk import and export of application data.

#### Functions

##### Write-ImportExportLog
```powershell
function Write-ImportExportLog {
    param ([string]$Message)
}
```
Writes timestamped messages to `ImportExport.log`.

##### Show-ImportExportDialog
```powershell
function Show-ImportExportDialog {
    param(
        [string]$JsonPath,
        [System.Windows.Controls.TextBox]$OutputBox,
        [string]$LogFile
    )
}
```
Displays the Import/Export selection dialog.

**Parameters:**
- `$JsonPath`: Path to Winget.json
- `$OutputBox`: WPF TextBox for status output
- `$LogFile`: Path to log file

**Dialog Options:**
- "Import Apps" button (blue)
- "Export Apps" button (green)

##### Import-Applications
```powershell
function Import-Applications {
    param(
        [string]$JsonPath,
        [System.Windows.Controls.TextBox]$OutputBox,
        [string]$LogFile
    )
}
```
Handles the file selection and import process.

**Supported Formats:**
- CSV (.csv)
- Excel (.xlsx) - requires ImportExcel module

##### Process-ImportedApps
```powershell
function Process-ImportedApps {
    param(
        $ImportedApps,
        [string]$JsonPath,
        [System.Windows.Controls.TextBox]$OutputBox,
        [string]$LogFile
    )
}
```
Processes imported application data and updates the JSON file.

**Returns:** Hashtable with:
- `Success`: Boolean indicating operation success
- `Added`: Count of new applications added
- `Updated`: Count of existing applications updated
- `Skipped`: Count of unchanged/invalid entries
- `Errors`: Array of error messages

**Import Logic:**
1. Validates required columns exist
2. For each row:
   - Validates required fields (AppName, WingetID, AppID)
   - Sets defaults for optional fields
   - If AppID exists: updates if version changed
   - If AppID new: adds to list
3. Saves updated JSON

##### Get-PropertyValue
```powershell
function Get-PropertyValue {
    param(
        $Object,
        [string]$PropertyName
    )
}
```
Case-insensitive property value retrieval.

**Parameters:**
- `$Object`: PSObject to query
- `$PropertyName`: Property name to find

**Returns:** Property value or `$null` if not found

##### Export-Applications
```powershell
function Export-Applications {
    param(
        [string]$JsonPath,
        [System.Windows.Controls.TextBox]$OutputBox,
        [string]$LogFile
    )
}
```
Exports application list to CSV or Excel file.

**Export Columns:** AppName, AppID, WingetID, AppVersion, AppOwner

**Behavior:**
1. Shows save file dialog
2. Exports in selected format
3. Opens File Explorer to exported file

---

## UI Reference: MainWindow.xaml

### Window Properties
- **Size**: 1400 x 800 pixels
- **Font**: Segoe UI
- **Background**: #F5F5F5 (light gray)

### Named Controls

| Name | Type | Purpose |
|------|------|---------|
| `GenerateReportBtn` | Button | Starts version scan |
| `ImportExportBtn` | Button | Opens import/export dialog |
| `CancelBtn` | Button | Cancels running scan |
| `ReportOutputBox` | TextBox | Activity log display |
| `AttentionListBox` | ItemsControl | List of apps needing updates |
| `AttentionCountText` | TextBlock | Shows count of attention items |
| `StatusText` | TextBlock | Current status indicator |
| `SearchBox` | TextBox | Search filter input |

### Data Bindings

The AttentionListBox uses data binding to display application information:

| Binding | Property |
|---------|----------|
| `{Binding AppName}` | Application name |
| `{Binding version}` | Current version |
| `{Binding LatestVersion}` | Available version |
| `{Binding}` (Tag) | Full object for button actions |

### Color Scheme

| Color | Hex | Usage |
|-------|-----|-------|
| Blue | #3498DB | Primary buttons, links |
| Green | #27AE60 | Success, export button |
| Orange | #E67E22 | Warnings, email button |
| Purple | #9B59B6 | Release notes button |
| Teal | #16A085 | Download button |
| Red | #E74C3C | Cancel, errors |
| Gray | #95A5A6 | Secondary elements |

---

## Troubleshooting

### Common Issues

#### "JSON file not found"
- Ensure `C:\ProgramData\AppPackMate\JSON\Winget.json` exists
- Delete the ProgramData folder to trigger first-launch copy from source

#### "Winget not recognized"
- Ensure Windows Package Manager is installed
- Run `winget --version` in PowerShell to verify

#### Excel Import/Export Not Working
- Install the ImportExcel module:
  ```powershell
  Install-Module -Name ImportExcel -Scope CurrentUser
  ```

#### Outlook Email Not Opening
- The application falls back to a custom window if Outlook is unavailable
- Use "Copy Email Details" to copy content to clipboard

#### Scan Shows No Results
- Verify application winget_id values are correct
- Run `winget show --id [ID] --exact` manually to test

### Log Files

Check these log files for debugging:

| Log File | Contents |
|----------|----------|
| `AppPackMate_YYYY-MM-DD.log` | Main application activity |
| `AnalyzeAppTools.log` | Analysis operations |
| `SendEmail.log` | Email operations |
| `ImportExport.log` | Import/Export operations |

---

## License

Developed by Sougata Roy

---

## Version History

| Version | Date | Changes |
|---------|------|---------|
| 1.0 | 2024 | Initial release |
| 1.1 | 2024 | Added Import/Export functionality |
| 1.2 | 2024 | Updated JSON schema for compatibility |
