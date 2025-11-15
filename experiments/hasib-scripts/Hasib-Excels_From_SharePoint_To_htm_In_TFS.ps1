# Hasib-Excels_From_SharePoint_To_htm_In_TFS.ps1
# Script to convert Excel files from SharePoint to HTML in TFS with logging and timestamp-based filtering
#
# DESCRIPTION:
#   This script processes Excel files (.xlsx, .xls) from a source directory and converts them to HTML format
#   in a target directory. It includes comprehensive logging and timestamp-based filtering to only process
#   files that have been modified since the last successful run.
#
# FEATURES:
#   - Logs all operations to CSV format with headers: Timestamp, Source, Target, Status, Notes
#   - Appends to log file (never overwrites) for audit trail
#   - Timestamp-based filtering to process only updated files
#   - Graceful handling of missing Excel COM objects (provides fallback HTML generation)
#   - Comprehensive error handling and reporting
#
# USAGE:
#   ./Hasib-Excels_From_SharePoint_To_htm_In_TFS.ps1 -SourcePath "C:\SharePoint\Excel" -TargetPath "C:\TFS\HTML"
#
# REQUIREMENTS:
#   - PowerShell 5.0 or higher
#   - For full Excel conversion: Microsoft Excel installed (Windows only)
#   - Read access to source directory
#   - Write access to target directory and script directory (for log file)
#
# LOG FILE:
#   - Name: Hasib-Excels_From_SharePoint_To_htm_In_TFS_log.CSV
#   - Location: Same directory as the script
#   - Format: CSV with headers (Timestamp, Source, Target, Status, Notes)
#   - Behavior: Append only (never overwrites existing entries)

param(
    [Parameter(Mandatory = $true)]
    [string]$SourcePath,
    
    [Parameter(Mandatory = $true)]
    [string]$TargetPath
)

# Configuration
$LogFile = Join-Path (Split-Path $MyInvocation.MyCommand.Path) "Hasib-Excels_From_SharePoint_To_htm_In_TFS_log.CSV"
$LogHeaders = @("Timestamp", "Source", "Target", "Status", "Notes")

# Function to write log entry
function Write-LogEntry {
    param(
        [string]$Source,
        [string]$Target,
        [string]$Status,
        [string]$Notes = ""
    )
    
    $LogEntry = [PSCustomObject]@{
        Timestamp = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
        Source = $Source
        Target = $Target
        Status = $Status
        Notes = $Notes
    }
    
    # Create log file with headers if it doesn't exist
    if (-not (Test-Path $LogFile)) {
        $LogEntry | Export-Csv -Path $LogFile -NoTypeInformation -Force
        Write-Host "Created log file: $LogFile" -ForegroundColor Green
    } else {
        # Append to existing log file
        $LogEntry | Export-Csv -Path $LogFile -NoTypeInformation -Append
    }
    
    Write-Host "[$($LogEntry.Timestamp)] $Status - $Source -> $Target" -ForegroundColor $(if ($Status -eq "Success") { "Green" } else { "Red" })
    if ($Notes) {
        Write-Host "  Notes: $Notes" -ForegroundColor Yellow
    }
}

# Function to get last timestamp from log
function Get-LastTimestamp {
    if (-not (Test-Path $LogFile)) {
        Write-Host "Log file does not exist. Processing all files." -ForegroundColor Yellow
        return $null
    }
    
    try {
        $LogEntries = Import-Csv -Path $LogFile
        if ($LogEntries.Count -eq 0) {
            Write-Host "Log file is empty. Processing all files." -ForegroundColor Yellow
            return $null
        }
        
        # Get the most recent successful timestamp
        $LastSuccessfulEntry = $LogEntries | Where-Object { $_.Status -eq "Success" } | Sort-Object Timestamp -Descending | Select-Object -First 1
        
        if ($LastSuccessfulEntry) {
            $LastTimestamp = [DateTime]::ParseExact($LastSuccessfulEntry.Timestamp, "yyyy-MM-dd HH:mm:ss", $null)
            Write-Host "Last successful processing timestamp: $($LastTimestamp.ToString('yyyy-MM-dd HH:mm:ss'))" -ForegroundColor Cyan
            return $LastTimestamp
        } else {
            Write-Host "No successful entries found in log. Processing all files." -ForegroundColor Yellow
            return $null
        }
    } catch {
        Write-Host "Error reading log file: $($_.Exception.Message)" -ForegroundColor Red
        Write-LogEntry -Source "Log" -Target $LogFile -Status "Error" -Notes "Failed to read log file: $($_.Exception.Message)"
        return $null
    }
}

# Function to convert Excel to HTML
function Convert-ExcelToHtml {
    param(
        [string]$ExcelFilePath,
        [string]$HtmlFilePath
    )
    
    try {
        # Check if Excel file exists
        if (-not (Test-Path $ExcelFilePath)) {
            throw "Excel file not found: $ExcelFilePath"
        }
        
        # Create target directory if it doesn't exist
        $TargetDir = Split-Path $HtmlFilePath
        if (-not (Test-Path $TargetDir)) {
            New-Item -ItemType Directory -Path $TargetDir -Force | Out-Null
        }
        
        # Check if running on Windows with COM support
        if ($IsWindows -or ($PSVersionTable.PSEdition -eq 'Desktop')) {
            # Windows PowerShell or PowerShell Core on Windows with COM support
            try {
                # Create Excel COM object
                $Excel = New-Object -ComObject Excel.Application
                $Excel.Visible = $false
                $Excel.DisplayAlerts = $false
                
                # Open workbook
                $Workbook = $Excel.Workbooks.Open($ExcelFilePath)
                
                # Save as HTML (file format 44 = HTML)
                $Workbook.SaveAs($HtmlFilePath, 44)
                
                # Close workbook and Excel
                $Workbook.Close($false)
                $Excel.Quit()
                
                # Clean up COM objects
                [System.Runtime.Interopservices.Marshal]::ReleaseComObject($Workbook) | Out-Null
                [System.Runtime.Interopservices.Marshal]::ReleaseComObject($Excel) | Out-Null
                [System.GC]::Collect()
                [System.GC]::WaitForPendingFinalizers()
                
                return $true
            } catch {
                # Clean up COM objects in case of error
                try {
                    if ($Workbook) { $Workbook.Close($false) }
                    if ($Excel) { $Excel.Quit() }
                    if ($Workbook) { [System.Runtime.Interopservices.Marshal]::ReleaseComObject($Workbook) | Out-Null }
                    if ($Excel) { [System.Runtime.Interopservices.Marshal]::ReleaseComObject($Excel) | Out-Null }
                } catch {}
                
                throw $_.Exception.Message
            }
        } else {
            # Alternative method for non-Windows or when COM is not available
            # This is a placeholder for alternative conversion methods
            # In a real environment, you might use:
            # - LibreOffice headless conversion
            # - Python with openpyxl/xlsxwriter
            # - Node.js libraries
            # - Azure/AWS conversion services
            
            Write-Warning "Excel COM objects not available. Creating placeholder HTML file."
            
            # Create a basic HTML file as placeholder
            $HtmlContent = @"
<!DOCTYPE html>
<html>
<head>
    <title>Excel File: $(Split-Path $ExcelFilePath -Leaf)</title>
    <style>
        body { font-family: Arial, sans-serif; margin: 20px; }
        .info { background: #f0f8ff; padding: 10px; border-left: 4px solid #0066cc; }
    </style>
</head>
<body>
    <h1>Excel File Conversion</h1>
    <div class="info">
        <p><strong>Source File:</strong> $ExcelFilePath</p>
        <p><strong>Conversion Time:</strong> $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')</p>
        <p><strong>Note:</strong> This is a placeholder HTML file. Excel COM objects were not available for full conversion.</p>
        <p><strong>File Size:</strong> $([math]::Round((Get-Item $ExcelFilePath).Length / 1KB, 2)) KB</p>
        <p><strong>Last Modified:</strong> $((Get-Item $ExcelFilePath).LastWriteTime.ToString('yyyy-MM-dd HH:mm:ss'))</p>
    </div>
</body>
</html>
"@
            
            $HtmlContent | Out-File -FilePath $HtmlFilePath -Encoding UTF8
            return $true
        }
    } catch {
        throw $_.Exception.Message
    }
}

# Main script execution
try {
    Write-Host "Starting Excel to HTML conversion process..." -ForegroundColor Green
    Write-Host "Source Path: $SourcePath" -ForegroundColor Cyan
    Write-Host "Target Path: $TargetPath" -ForegroundColor Cyan
    Write-Host "Log File: $LogFile" -ForegroundColor Cyan
    
    # Validate source path
    if (-not (Test-Path $SourcePath)) {
        throw "Source path does not exist: $SourcePath"
    }
    
    # Get last timestamp from log
    $LastTimestamp = Get-LastTimestamp
    
    # Get Excel files from source path
    $ExcelFiles = Get-ChildItem -Path $SourcePath -Filter "*.xlsx" -Recurse
    $ExcelFiles += Get-ChildItem -Path $SourcePath -Filter "*.xls" -Recurse
    
    # Filter files based on last timestamp if available
    if ($LastTimestamp) {
        $ExcelFiles = $ExcelFiles | Where-Object { $_.LastWriteTime -gt $LastTimestamp }
        Write-Host "Found $($ExcelFiles.Count) Excel files modified after $($LastTimestamp.ToString('yyyy-MM-dd HH:mm:ss'))" -ForegroundColor Cyan
    } else {
        Write-Host "Found $($ExcelFiles.Count) Excel files to process" -ForegroundColor Cyan
    }
    
    if ($ExcelFiles.Count -eq 0) {
        Write-Host "No Excel files to process." -ForegroundColor Yellow
        Write-LogEntry -Source $SourcePath -Target $TargetPath -Status "Success" -Notes "No files to process"
        exit 0
    }
    
    $SuccessCount = 0
    $ErrorCount = 0
    
    # Process each Excel file
    foreach ($ExcelFile in $ExcelFiles) {
        $RelativePath = $ExcelFile.FullName.Replace($SourcePath, "").TrimStart('\', '/')
        $HtmlFileName = [System.IO.Path]::ChangeExtension($ExcelFile.Name, ".html")
        $HtmlFilePath = Join-Path $TargetPath $RelativePath.Replace($ExcelFile.Name, $HtmlFileName)
        
        Write-Host "`nProcessing: $($ExcelFile.Name)" -ForegroundColor Yellow
        
        try {
            # Convert Excel to HTML
            $ConversionResult = Convert-ExcelToHtml -ExcelFilePath $ExcelFile.FullName -HtmlFilePath $HtmlFilePath
            
            if ($ConversionResult) {
                Write-LogEntry -Source $ExcelFile.FullName -Target $HtmlFilePath -Status "Success" -Notes ""
                $SuccessCount++
            }
        } catch {
            Write-LogEntry -Source $ExcelFile.FullName -Target $HtmlFilePath -Status "Error" -Notes $_.Exception.Message
            $ErrorCount++
        }
    }
    
    # Final summary
    Write-Host "`n=== Conversion Summary ===" -ForegroundColor Green
    Write-Host "Total files processed: $($ExcelFiles.Count)" -ForegroundColor Cyan
    Write-Host "Successful conversions: $SuccessCount" -ForegroundColor Green
    Write-Host "Failed conversions: $ErrorCount" -ForegroundColor $(if ($ErrorCount -gt 0) { "Red" } else { "Green" })
    
    if ($ErrorCount -eq 0) {
        Write-LogEntry -Source $SourcePath -Target $TargetPath -Status "Success" -Notes "Batch completed successfully. $SuccessCount files converted."
    } else {
        Write-LogEntry -Source $SourcePath -Target $TargetPath -Status "Error" -Notes "Batch completed with errors. $SuccessCount successful, $ErrorCount failed."
    }
    
} catch {
    Write-Host "Script execution failed: $($_.Exception.Message)" -ForegroundColor Red
    Write-LogEntry -Source $SourcePath -Target $TargetPath -Status "Error" -Notes "Script execution failed: $($_.Exception.Message)"
    exit 1
}