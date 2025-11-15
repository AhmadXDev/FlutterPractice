# Excel to HTML Conversion Script

## Overview
The `Hasib-Excels_From_SharePoint_To_htm_In_TFS.ps1` script converts Excel files from SharePoint to HTML format for TFS with comprehensive logging and timestamp-based filtering.

## Features
- **CSV Logging**: All operations logged with timestamp, source, target, status, and notes
- **Incremental Processing**: Only processes files modified since last successful run
- **Cross-Platform**: Works on Windows (with Excel) and other platforms (with fallback)
- **Error Handling**: Comprehensive error handling and reporting
- **Append-Only Logging**: Never overwrites existing log entries

## Usage

### Basic Usage
```powershell
.\Hasib-Excels_From_SharePoint_To_htm_In_TFS.ps1 -SourcePath "C:\SharePoint\Excel" -TargetPath "C:\TFS\HTML"
```

### Parameters
- **SourcePath** (Required): Path to directory containing Excel files
- **TargetPath** (Required): Path to directory where HTML files will be created

### Log File
- **Name**: `Hasib-Excels_From_SharePoint_To_htm_In_TFS_log.CSV`
- **Location**: Same directory as the script
- **Headers**: Timestamp, Source, Target, Status, Notes
- **Behavior**: Append-only (preserves history)

## Log File Format
```csv
Timestamp,Source,Target,Status,Notes
2025-01-15 10:30:00,C:\Source\file1.xlsx,C:\Target\file1.html,Success,
2025-01-15 10:30:05,C:\Source\file2.xlsx,C:\Target\file2.html,Error,File is locked
2025-01-15 10:30:10,C:\Source,C:\Target,Success,Batch completed successfully. 1 files converted.
```

## How Timestamp Filtering Works
1. Script reads the log file to find the most recent successful timestamp
2. Only Excel files modified after this timestamp are processed
3. This ensures incremental processing and avoids reprocessing unchanged files
4. If no successful entries exist or log is empty, all files are processed

## Conversion Methods
- **Windows with Excel**: Uses Excel COM objects for full conversion
- **Other Platforms**: Creates placeholder HTML files with metadata
- The script automatically detects the available conversion method

## Requirements
- PowerShell 5.0 or higher
- Read access to source directory
- Write access to target directory and script directory
- For full Excel conversion: Microsoft Excel (Windows only)

## Error Handling
- Individual file errors are logged and don't stop processing
- Script continues with remaining files even if some fail
- Comprehensive error messages in log file
- Returns appropriate exit codes for automation

## Example Output
```
Starting Excel to HTML conversion process...
Source Path: C:\SharePoint\Excel
Target Path: C:\TFS\HTML
Log File: C:\Scripts\Hasib-Excels_From_SharePoint_To_htm_In_TFS_log.CSV
Last successful processing timestamp: 2025-01-15 09:00:00
Found 3 Excel files modified after 2025-01-15 09:00:00

Processing: report1.xlsx
[2025-01-15 10:30:00] Success - C:\SharePoint\Excel\report1.xlsx -> C:\TFS\HTML\report1.html

=== Conversion Summary ===
Total files processed: 3
Successful conversions: 3
Failed conversions: 0
```

## Automation
This script is designed for scheduled execution (Task Scheduler, cron, etc.). The timestamp-based filtering ensures efficient incremental processing.

See `Example-Usage.ps1` for usage examples and automation patterns.