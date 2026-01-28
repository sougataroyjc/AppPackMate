# ReportingFunctions.psm1 - Functions for generating reports and interacting with the UI

function Append-Output {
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

function Get-VersionReportAsync {
    param(
        [string]$JsonPath,
        [System.Windows.Controls.TextBox]$OutputBox,
        [System.Collections.ObjectModel.ObservableCollection[Object]]$AttentionApps,
        [ref]$CancelFlag,
        [System.Windows.Controls.ProgressBar]$ProgressBar,
        [string]$LogFile,
        [scriptblock]$OnComplete,
        [scriptblock]$OnAppFound
    )

    if (-not (Test-Path $JsonPath)) {
        Append-Output "JSON file not found at: $JsonPath" $OutputBox $LogFile
        return
    }

    $jsonData = Get-Content $JsonPath | ConvertFrom-Json
    $softwareList = $jsonData.applications
    $total = $softwareList.Count

    Append-Output "Starting version report generation..." $OutputBox $LogFile
    Append-Output "Checking $total applications..." $OutputBox $LogFile

    # Create a synchronized hashtable for thread-safe communication
    $syncHash = [hashtable]::Synchronized(@{
        CancelRequested = $false
        CompletedCount = 0
        Total = $total
    })

    # Create runspace pool for parallel execution
    $runspacePool = [runspacefactory]::CreateRunspacePool(1, 5)
    $runspacePool.Open()

    $runspaces = @()
    $index = 0

    foreach ($software in $softwareList) {
        $index++
        $currentIndex = $index

        $powershell = [powershell]::Create()
        $powershell.RunspacePool = $runspacePool

        [void]$powershell.AddScript({
            param($software, $currentIndex, $total, $syncHash)

            if ($syncHash.CancelRequested) {
                return @{
                    Cancelled = $true
                    Index = $currentIndex
                }
            }

            $name = $software.AppName
            $primaryVersion = $software.version
            $wingetID = $software.winget_id
            $appOwner = if ($software.appowner) { $software.appowner } else { "" }

            $latestVersion = "Unknown"
            $errorMsg = $null

            try {
                $output = winget show --id $wingetID --exact --accept-source-agreements 2>&1
                $versionLine = ($output -split "`r?`n") | Where-Object { $_ -match "^Version\s*:" }

                if ($versionLine) {
                    $latestVersion = ($versionLine -split ":\s*", 2)[1].Trim()
                }
            } catch {
                $errorMsg = $_.Exception.Message
            }

            $needsAttention = $false
            $comparisonError = $null

            if ($latestVersion -ne "Unknown" -and $primaryVersion) {
                try {
                    $v1 = [version]$latestVersion
                    $v2 = [version]$primaryVersion

                    if ($v1 -gt $v2) {
                        $needsAttention = $true
                    }
                } catch {
                    $comparisonError = "Version comparison failed (Latest: $latestVersion, Current: $primaryVersion)"
                    if ($latestVersion -ne $primaryVersion) {
                        $needsAttention = $true
                    }
                }
            }

            $syncHash.CompletedCount++

            return @{
                Index = $currentIndex
                Total = $total
                AppName = $name
                WingetId = $wingetID
                PrimaryVersion = $primaryVersion
                LatestVersion = $latestVersion
                AppOwner = $appOwner
                NeedsAttention = $needsAttention
                Error = $errorMsg
                ComparisonError = $comparisonError
                Cancelled = $false
            }
        })

        [void]$powershell.AddArgument($software)
        [void]$powershell.AddArgument($currentIndex)
        [void]$powershell.AddArgument($total)
        [void]$powershell.AddArgument($syncHash)

        $runspaces += @{
            PowerShell = $powershell
            Handle = $powershell.BeginInvoke()
            Index = $currentIndex
        }
    }

    # Process results as they complete using a timer
    $timer = New-Object System.Windows.Threading.DispatcherTimer
    $timer.Interval = [TimeSpan]::FromMilliseconds(100)

    $timerContext = @{
        Runspaces = $runspaces
        RunspacePool = $runspacePool
        SyncHash = $syncHash
        OutputBox = $OutputBox
        AttentionApps = $AttentionApps
        CancelFlag = $CancelFlag
        ProgressBar = $ProgressBar
        LogFile = $LogFile
        OnComplete = $OnComplete
        OnAppFound = $OnAppFound
        Total = $total
        ProcessedIndices = @{}
    }

    $timer.Add_Tick({
        $ctx = $timerContext

        # Check for cancellation
        if ($ctx.CancelFlag.Value) {
            $ctx.SyncHash.CancelRequested = $true
        }

        $allComplete = $true
        $anyProcessed = $false

        foreach ($rs in $ctx.Runspaces) {
            if ($rs.Handle.IsCompleted) {
                # Only process each result once
                if (-not $ctx.ProcessedIndices.ContainsKey($rs.Index)) {
                    $ctx.ProcessedIndices[$rs.Index] = $true
                    $anyProcessed = $true

                    try {
                        $result = $rs.PowerShell.EndInvoke($rs.Handle)

                        if ($result -and -not $result.Cancelled) {
                            $r = $result

                            # Update progress
                            $percentComplete = [math]::Round(($ctx.SyncHash.CompletedCount / $ctx.Total) * 100)
                            if ($ctx.ProgressBar -ne $null) {
                                $ctx.ProgressBar.Value = $percentComplete
                            }

                            # Log the check
                            Append-Output "[$($r.Index)/$($r.Total)] Checking: $($r.AppName)" $ctx.OutputBox $ctx.LogFile

                            if ($r.Error) {
                                Append-Output "   Failed to retrieve version for $($r.AppName): $($r.Error)" $ctx.OutputBox $ctx.LogFile
                            }

                            if ($r.ComparisonError) {
                                Append-Output "   $($r.ComparisonError)" $ctx.OutputBox $ctx.LogFile
                            }

                            if ($r.NeedsAttention) {
                                Append-Output "   Update available: $($r.PrimaryVersion) -> $($r.LatestVersion)" $ctx.OutputBox $ctx.LogFile

                                # Add to attention list immediately (UI updates in real-time)
                                $ctx.AttentionApps.Add([PSCustomObject]@{
                                    AppName = $r.AppName
                                    winget_id = $r.WingetId
                                    version = $r.PrimaryVersion
                                    LatestVersion = $r.LatestVersion
                                    appowner = $r.AppOwner
                                })

                                if ($ctx.OnAppFound) {
                                    & $ctx.OnAppFound
                                }
                            } else {
                                Append-Output "   Up to date ($($r.PrimaryVersion))" $ctx.OutputBox $ctx.LogFile
                            }
                        } elseif ($result -and $result.Cancelled) {
                            Append-Output "   Skipped (cancelled): App at index $($result.Index)" $ctx.OutputBox $ctx.LogFile
                        }
                    } catch {
                        Append-Output "   Error processing result: $_" $ctx.OutputBox $ctx.LogFile
                    }

                    $rs.PowerShell.Dispose()
                }
            } else {
                $allComplete = $false
            }
        }

        if ($allComplete) {
            $timer.Stop()

            $ctx.RunspacePool.Close()
            $ctx.RunspacePool.Dispose()

            if ($ctx.ProgressBar -ne $null) {
                $ctx.ProgressBar.Value = 0
            }

            $attentionCount = $ctx.AttentionApps.Count
            Append-Output "----------------------------------------" $ctx.OutputBox $ctx.LogFile

            if ($ctx.CancelFlag.Value) {
                Append-Output "Scan cancelled. $attentionCount application(s) found needing attention." $ctx.OutputBox $ctx.LogFile
            } else {
                Append-Output "Scan completed: $attentionCount application(s) need attention" $ctx.OutputBox $ctx.LogFile
            }

            if ($ctx.OnComplete) {
                & $ctx.OnComplete
            }
        }
    }.GetNewClosure())

    $timer.Start()
}

# Keep the old synchronous version for backwards compatibility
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

    if (-not (Test-Path $JsonPath)) {
        Append-Output "JSON file not found at: $JsonPath" $OutputBox $LogFile
        return
    }

    $jsonData = Get-Content $JsonPath | ConvertFrom-Json
    $softwareList = $jsonData.applications
    $total = $softwareList.Count
    $index = 0

    Append-Output "Starting version report generation..." $OutputBox $LogFile
    Append-Output "Checking $total applications..." $OutputBox $LogFile

    foreach ($software in $softwareList) {
        if ($CancelFlag.Value) {
            Append-Output "Operation cancelled by user." $OutputBox $LogFile
            break
        }

        $index++
        $percentComplete = [math]::Round(($index / $total) * 100)
        if ($ProgressBar -ne $null) {
            $ProgressBar.Dispatcher.Invoke([action]{ $ProgressBar.Value = $percentComplete })
        }

        $name = $software.AppName
        $primaryVersion = $software.version
        $wingetID = $software.winget_id
        $appOwner = if ($software.appowner) { $software.appowner } else { "" }

        Append-Output "  Checking: $name ($wingetID) - Owner: $appOwner" $OutputBox $LogFile

        Append-Output "[$index/$total] Checking: $name" $OutputBox $LogFile

        try {
            $output = winget show --id $wingetID --exact --accept-source-agreements 2>&1
            $versionLine = ($output -split "`r?`n") | Where-Object { $_ -match "^Version\s*:" }

            if ($versionLine) {
                $latestVersion = ($versionLine -split ":\s*", 2)[1].Trim()
            } else {
                $latestVersion = "Unknown"
            }
        } catch {
            $latestVersion = "Unknown"
            Append-Output "   Failed to retrieve version for $name" $OutputBox $LogFile
        }

        $needsAttention = $false

        if ($latestVersion -ne "Unknown" -and $primaryVersion) {
            try {
                $v1 = [version]$latestVersion
                $v2 = [version]$primaryVersion

                if ($v1 -gt $v2) {
                    $needsAttention = $true
                }
            } catch {
                Append-Output "   Version comparison failed for $name (Latest: $latestVersion, Current: $primaryVersion)" $OutputBox $LogFile

                if ($latestVersion -ne $primaryVersion) {
                    $needsAttention = $true
                }
            }
        }

        if ($needsAttention) {
            Append-Output "   Update available: $primaryVersion -> $latestVersion" $OutputBox $LogFile

            $AttentionApps.Value.Add([PSCustomObject] @{
                AppName = $name
                winget_id = $wingetID
                version = $primaryVersion
                LatestVersion = $latestVersion
                appowner = $appOwner
            }) | Out-Null
        } else {
            Append-Output "   Up to date ($primaryVersion)" $OutputBox $LogFile
        }
    }

    if ($ProgressBar -ne $null) {
        $ProgressBar.Dispatcher.Invoke([action]{ $ProgressBar.Value = 0 })
    }

    $attentionCount = $AttentionApps.Value.Count
    Append-Output "----------------------------------------" $OutputBox $LogFile
    Append-Output "Scan completed: $attentionCount application(s) need attention" $OutputBox $LogFile

    if ($OnComplete) {
        & $OnComplete
    }
}

Export-ModuleMember -Function Append-Output, Get-VersionReport, Get-VersionReportAsync