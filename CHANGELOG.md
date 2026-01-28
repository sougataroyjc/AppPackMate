# Changelog

All notable changes to AppPackMate will be documented in this file.

## [Unreleased]

### 2025-01-19 - Async Scanning & Winget Source Agreement Fix

#### Bug Fix: Winget hangs on first run (source agreement acceptance)

**Problem:** On machines where winget has never been run, the app would hang during scan because winget prompts for license/agreement acceptance which couldn't be seen in the UI.

**Solution:** Added `--accept-source-agreements` flag to all winget commands.

**Files Changed:**

1. **`Modules/ReportingTools/ReportingFunctions.psm1`** (line 68, 311)
   ```powershell
   # Before:
   $output = winget show --id $wingetID --exact 2>&1

   # After:
   $output = winget show --id $wingetID --exact --accept-source-agreements 2>&1
   ```

2. **`main.ps1`** (line 207)
   ```powershell
   # Before:
   $rawOutput = winget show --id $app.winget_id --exact 2>&1 | Out-String

   # After:
   $rawOutput = winget show --id $app.winget_id --exact --accept-source-agreements 2>&1 | Out-String
   ```

3. **`Modules/WingetTools/WingetFunctions.psm1`** (line 71)
   ```powershell
   # Before:
   $arguments = @("download", "--id=$quotedID", "--exact", "--download-directory", $fullDownloadPath)

   # After:
   $arguments = @("download", "--id=$quotedID", "--exact", "--accept-source-agreements", "--download-directory", $fullDownloadPath)
   ```

---

#### Enhancement: Asynchronous scanning with real-time UI updates

**Problem:** When scanning apps, the UI would freeze and apps would only appear all at once after the entire scan completed. With 50+ apps, this would result in a blank screen for a long time.

**Solution:** Implemented asynchronous scanning using PowerShell runspaces with a DispatcherTimer for UI updates.

**Files Changed:**

1. **`Modules/ReportingTools/ReportingFunctions.psm1`** - Added new `Get-VersionReportAsync` function

   **New function signature:**
   ```powershell
   function Get-VersionReportAsync {
       param(
           [string]$JsonPath,
           [System.Windows.Controls.TextBox]$OutputBox,
           [System.Collections.ObjectModel.ObservableCollection[Object]]$AttentionApps,
           [ref]$CancelFlag,
           [System.Windows.Controls.ProgressBar]$ProgressBar,
           [string]$LogFile,
           [scriptblock]$OnComplete,
           [scriptblock]$OnAppFound  # NEW: fires each time an app needing update is found
       )
   ```

   **Key implementation details:**
   - Creates a runspace pool with 1-5 concurrent threads:
     ```powershell
     $runspacePool = [runspacefactory]::CreateRunspacePool(1, 5)
     $runspacePool.Open()
     ```

   - Uses synchronized hashtable for thread-safe state:
     ```powershell
     $syncHash = [hashtable]::Synchronized(@{
         CancelRequested = $false
         CompletedCount = 0
         Total = $total
     })
     ```

   - Each app check runs in its own runspace:
     ```powershell
     $powershell = [powershell]::Create()
     $powershell.RunspacePool = $runspacePool
     [void]$powershell.AddScript({ ... })
     $runspaces += @{
         PowerShell = $powershell
         Handle = $powershell.BeginInvoke()
         Index = $currentIndex
     }
     ```

   - DispatcherTimer polls for completed results every 100ms:
     ```powershell
     $timer = New-Object System.Windows.Threading.DispatcherTimer
     $timer.Interval = [TimeSpan]::FromMilliseconds(100)
     $timer.Add_Tick({ ... })
     $timer.Start()
     ```

   - Results are processed and UI updated as each runspace completes:
     ```powershell
     if ($rs.Handle.IsCompleted) {
         $result = $rs.PowerShell.EndInvoke($rs.Handle)
         # Update UI immediately
         $ctx.AttentionApps.Add([PSCustomObject]@{ ... })
         if ($ctx.OnAppFound) { & $ctx.OnAppFound }
     }
     ```

   **Exported functions updated:**
   ```powershell
   Export-ModuleMember -Function Append-Output, Get-VersionReport, Get-VersionReportAsync
   ```

2. **`main.ps1`** - Updated button click handler (lines 122-157)

   **Before:**
   ```powershell
   # Button click: Generate Report (Simple synchronous version with DoEvents)
   $generateReportBtn.Add_Click({
       # ... setup code ...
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
       } catch { ... }

       $cancelBtn.Visibility = "Collapsed"
       $generateReportBtn.IsEnabled = $true
   })
   ```

   **After:**
   ```powershell
   # Button click: Generate Report (Async version with runspaces)
   $generateReportBtn.Add_Click({
       # ... setup code ...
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
       } catch { ... }
   })
   ```

   **Key changes:**
   - Changed from `Get-VersionReport` to `Get-VersionReportAsync`
   - `AttentionApps` passed directly (not as `[ref]`) since async function handles ObservableCollection
   - Added `OnAppFound` callback for real-time attention count updates
   - Moved button re-enable logic into `OnComplete` callback (function returns immediately)

**Benefits:**
- UI remains responsive during scan
- Apps appear in the list immediately as they're found
- Up to 5 winget queries run in parallel (faster overall scan)
- Progress updates in real-time
- Cancel button works properly
