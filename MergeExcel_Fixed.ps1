# PowerShell script to merge Excel files
# Fixed version addressing syntax errors

# Add necessary .NET types at the beginning
Add-Type -AssemblyName System.Runtime.InteropServices
Add-Type -AssemblyName System.Text

# Define P/Invoke signatures using Add-Type with C# code
$signature = @"
using System;
using System.Runtime.InteropServices;
using System.Text;
using System.Collections.Generic;

public class Win32API
{
    [DllImport("user32.dll", SetLastError = true)]
    public static extern IntPtr FindWindow(string lpClassName, string lpWindowName);
    
    [DllImport("user32.dll", SetLastError = true)]
    public static extern bool SetForegroundWindow(IntPtr hWnd);
    
    [DllImport("user32.dll", SetLastError = true)]
    public static extern bool ShowWindow(IntPtr hWnd, int nCmdShow);
}
"@

Add-Type -TypeDefinition $signature

# Function to merge Excel files
function Merge-ExcelFiles {
    param(
        [Parameter(Mandatory=$true)]
        [string[]]$SourceFiles,
        
        [Parameter(Mandatory=$true)]
        [string]$OutputFile
    )
    
    try {
        # Create Excel application object
        $excel = New-Object -ComObject Excel.Application
        $excel.Visible = $false
        $excel.DisplayAlerts = $false
        
        # Create new workbook for merged data
        $mergedWorkbook = $excel.Workbooks.Add()
        $mergedWorksheet = $mergedWorkbook.Worksheets.Item(1)
        
        $currentRow = 1
        $isFirstFile = $true
        
        foreach ($file in $SourceFiles) {
            if (Test-Path $file) {
                Write-Host "Processing file: $file"
                
                # Open source workbook
                $sourceWorkbook = $excel.Workbooks.Open($file)
                $sourceWorksheet = $sourceWorkbook.Worksheets.Item(1)
                
                # Get used range
                $usedRange = $sourceWorksheet.UsedRange
                
                if ($usedRange) {
                    $rowCount = $usedRange.Rows.Count
                    $columnCount = $usedRange.Columns.Count
                    
                    # Skip header row for subsequent files
                    $startRow = if ($isFirstFile) { 1 } else { 2 }
                    $rowsToCopy = if ($isFirstFile) { $rowCount } else { $rowCount - 1 }
                    
                    if ($rowsToCopy -gt 0) {
                        # Copy data
                        $sourceRange = $sourceWorksheet.Range(
                            $sourceWorksheet.Cells.Item($startRow, 1),
                            $sourceWorksheet.Cells.Item($rowCount, $columnCount)
                        )
                        
                        $destinationRange = $mergedWorksheet.Range(
                            $mergedWorksheet.Cells.Item($currentRow, 1),
                            $mergedWorksheet.Cells.Item($currentRow + $rowsToCopy - 1, $columnCount)
                        )
                        
                        $sourceRange.Copy()
                        $destinationRange.PasteSpecial(-4163) # xlPasteValues
                        
                        $currentRow += $rowsToCopy
                    }
                    
                    $isFirstFile = $false
                }
                
                # Close source workbook
                $sourceWorkbook.Close($false)
            }
            else {
                Write-Warning "File not found: $file"
            }
        }
        
        # Save merged workbook
        $mergedWorkbook.SaveAs($OutputFile)
        $mergedWorkbook.Close($false)
        
        Write-Host "Successfully merged files into: $OutputFile"
        
    }
    catch {
        Write-Error "Error merging Excel files: $($_.Exception.Message)"
    }
    finally {
        # Clean up
        if ($excel) {
            $excel.Quit()
            [System.Runtime.Interopservices.Marshal]::ReleaseComObject($excel) | Out-Null
        }
        
        # Force garbage collection
        [System.GC]::Collect()
        [System.GC]::WaitForPendingFinalizers()
    }
}

# Example usage
# $sourceFiles = @("C:\path\to\file1.xlsx", "C:\path\to\file2.xlsx", "C:\path\to\file3.xlsx")
# $outputFile = "C:\path\to\merged_output.xlsx"
# Merge-ExcelFiles -SourceFiles $sourceFiles -OutputFile $outputFile

# If you want to merge all Excel files in a directory:
function Merge-ExcelFilesInDirectory {
    param(
        [Parameter(Mandatory=$true)]
        [string]$DirectoryPath,
        
        [Parameter(Mandatory=$true)]
        [string]$OutputFile,
        
        [string]$FilePattern = "*.xlsx"
    )
    
    $excelFiles = Get-ChildItem -Path $DirectoryPath -Filter $FilePattern | Select-Object -ExpandProperty FullName
    
    if ($excelFiles.Count -gt 0) {
        Write-Host "Found $($excelFiles.Count) Excel files to merge"
        Merge-ExcelFiles -SourceFiles $excelFiles -OutputFile $OutputFile
    }
    else {
        Write-Warning "No Excel files found in directory: $DirectoryPath"
    }
}

# Example usage for directory merge:
# Merge-ExcelFilesInDirectory -DirectoryPath "C:\path\to\excel\files" -OutputFile "C:\path\to\merged_output.xlsx"