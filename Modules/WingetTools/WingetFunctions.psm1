# WingetFunctions.psm1 - Functions to interact with Winget with UI and logging support

function Clean-WingetOutput {
    param([string]$rawOutput)
    # FIX: Corrected syntax - added opening backtick
    $lines = $rawOutput -split "`r?`n"
    $filteredLines = $lines | Where-Object {
        ($_ -notmatch "[\x1B\x07\x08]|[\u2588\u25A0]|[\/|]") -and ($_.Trim() -ne "")
    }
    return $filteredLines -join "`n"
}

function Get-DownloadPath {
    param(
        $app,
        [Parameter(Mandatory=$true)]
        [string]$DownloadBaseDir
    )
    if (-not (Test-Path $DownloadBaseDir)) {
        New-Item -Path $DownloadBaseDir -ItemType Directory | Out-Null
    }
    $safeFolderName = $app.WingetID
    $appDownloadDir = Join-Path $DownloadBaseDir $safeFolderName
    if (-not (Test-Path $appDownloadDir)) {
        New-Item -ItemType Directory -Path $appDownloadDir | Out-Null
    }
    return $appDownloadDir
}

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

function Download-AppMedia {
    param(
        $App,
        [Parameter(Mandatory=$true)]
        [string]$DownloadBaseDir,
        [System.Windows.Controls.TextBox]$OutputBox,
        [string]$LogFile
    )
    
    $appDownloadDir = Get-DownloadPath -app $App -DownloadBaseDir $DownloadBaseDir
    $fullDownloadPath = [System.IO.Path]::GetFullPath($appDownloadDir)
    
    # IMPROVEMENT: Use unique temp files to avoid collisions
    $tempOut = [System.IO.Path]::GetTempFileName()
    $tempErr = [System.IO.Path]::GetTempFileName()
    
    try {
        $message = "Starting download of $($App.Name) to $fullDownloadPath..."
        Write-Host $message
        Append-Output -Text $message -OutputBox $OutputBox -LogFile $LogFile
        
        $quotedID = '"' + $App.WingetID + '"'
        $arguments = @("download", "--id=$quotedID", "--exact", "--download-directory", $fullDownloadPath)
        
        $message = "Running: winget $($arguments -join ' ')"
        Write-Host $message
        Append-Output -Text $message -OutputBox $OutputBox -LogFile $LogFile
        
        $process = Start-Process -FilePath "winget" -ArgumentList $arguments -NoNewWindow -Wait -PassThru `
            -RedirectStandardOutput $tempOut -RedirectStandardError $tempErr
        
        $stdoutRaw = Get-Content $tempOut -Raw -ErrorAction SilentlyContinue
        $stderr = Get-Content $tempErr -Raw -ErrorAction SilentlyContinue
        
        if ($stdoutRaw) {
            $cleanStdOut = Clean-WingetOutput $stdoutRaw
            $message = "Winget output: $cleanStdOut"
            Write-Host $message
            Append-Output -Text $message -OutputBox $OutputBox -LogFile $LogFile
        }
        
        if ($stderr) { 
            Write-Host "Winget STDERR: $stderr" 
            Append-Output -Text "Winget STDERR: $stderr" -OutputBox $OutputBox -LogFile $LogFile
        }
        
        $downloadedFiles = Get-ChildItem -Path $fullDownloadPath -Recurse -ErrorAction SilentlyContinue
        if ($downloadedFiles -and $downloadedFiles.Count -gt 0) {
            $message = " Download completed for $($App.Name). Files saved in $fullDownloadPath."
            Write-Host $message
            Append-Output -Text $message -OutputBox $OutputBox -LogFile $LogFile
            Start-Process "explorer.exe" $fullDownloadPath
        } else {
            $message = " Warning: No files found in $fullDownloadPath after winget download."
            Write-Host $message
            Append-Output -Text $message -OutputBox $OutputBox -LogFile $LogFile
        }
    } catch {
        $errorMsg = " Download failed for $($App.Name): $_"
        Write-Host $errorMsg
        Append-Output -Text $errorMsg -OutputBox $OutputBox -LogFile $LogFile
        throw $_
    } finally {
        # IMPROVEMENT: Clean up temp files
        Remove-Item $tempOut, $tempErr -ErrorAction SilentlyContinue
    }
}

Export-ModuleMember -Function Clean-WingetOutput, Get-DownloadPath, Append-Output, Download-AppMedia