# Example usage of Hasib-Excels_From_SharePoint_To_htm_In_TFS.ps1
# This script demonstrates how to use the Excel to HTML conversion script

# Example 1: Basic usage with local directories
$SourcePath = "C:\SharePoint\ExcelFiles"
$TargetPath = "C:\TFS\HTMLFiles"

# Run the conversion script
& ".\Hasib-Excels_From_SharePoint_To_htm_In_TFS.ps1" -SourcePath $SourcePath -TargetPath $TargetPath

# Example 2: Usage with UNC paths for SharePoint and TFS
$SharePointPath = "\\sharepoint.company.com\sites\documents\Excel"
$TFSPath = "\\tfs.company.com\project\html"

& ".\Hasib-Excels_From_SharePoint_To_htm_In_TFS.ps1" -SourcePath $SharePointPath -TargetPath $TFSPath

# Example 3: Usage in a scheduled task or automation script
try {
    & ".\Hasib-Excels_From_SharePoint_To_htm_In_TFS.ps1" -SourcePath $SourcePath -TargetPath $TargetPath -ErrorAction Stop
    Write-Host "Excel to HTML conversion completed successfully." -ForegroundColor Green
} catch {
    Write-Host "Excel to HTML conversion failed: $($_.Exception.Message)" -ForegroundColor Red
    # Add notification logic here (email, log to event log, etc.)
}

# To check the log file after execution:
$LogFile = Join-Path (Get-Location) "Hasib-Excels_From_SharePoint_To_htm_In_TFS_log.CSV"
if (Test-Path $LogFile) {
    Write-Host "`nRecent log entries:" -ForegroundColor Cyan
    Import-Csv $LogFile | Select-Object -Last 10 | Format-Table -AutoSize
}