# Enhanced Excel Merge Tool - Windows 10/11 & Excel 2016+ Compatible Version (Fixed)
# Purpose: Select multiple Excel files and merge them into a new Excel file
# Enhanced for Windows 10/11, Excel 2016+ with advanced activation popup handling
# Author: Enhanced by AI Assistant
# Version: 2.1 - Fixed COM Object Issues

#Requires -Version 5.1

# Set strict mode for better error handling
Set-StrictMode -Version Latest

# Windows 10/11 PowerShell compatibility check
if ($PSVersionTable.PSVersion.Major -lt 5) {
    Write-Host "错误: 此脚本需要PowerShell 5.1或更高版本 (Windows 10/11默认版本)" -ForegroundColor Red
    Write-Host "当前版本: $($PSVersionTable.PSVersion)" -ForegroundColor Yellow
    Read-Host "按Enter键退出"
    exit 1
}

# Windows version detection and optimization
$osVersion = [System.Environment]::OSVersion.Version
$isWindows11 = $osVersion.Build -ge 22000
$isWindows10 = $osVersion.Major -eq 10 -and $osVersion.Build -lt 22000

# Windows 10/11 execution policy check and auto-fix
try {
    $executionPolicy = Get-ExecutionPolicy -Scope CurrentUser
    if ($executionPolicy -eq 'Restricted') {
        Write-Host "检测到受限的执行策略，正在设置为RemoteSigned..." -ForegroundColor Yellow
        Set-ExecutionPolicy -ExecutionPolicy RemoteSigned -Scope CurrentUser -Force
        Write-Host "执行策略已更新" -ForegroundColor Green
    }
}
catch {
    Write-Host "警告: 无法检查执行策略，可能影响脚本运行" -ForegroundColor Yellow
}

# Enhanced console encoding setup for Windows 10/11
$OutputEncoding = [System.Text.Encoding]::UTF8
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
[Console]::InputEncoding = [System.Text.Encoding]::UTF8
$PSDefaultParameterValues['*:Encoding'] = 'utf8'

# Windows 10/11 console optimization
if ($Host.Name -eq "ConsoleHost") {
    try {
        $windowTitle = if ($isWindows11) {
            "Excel文件合并工具 - Windows 11增强版 (修复版)"
        } else {
            "Excel文件合并工具 - Windows 10增强版 (修复版)"
        }
        $Host.UI.RawUI.WindowTitle = $windowTitle
        
        # Windows 11 specific console features
        if ($isWindows11) {
            try {
                # Enable Windows Terminal features if available
                $Host.UI.RawUI.BackgroundColor = 'DarkBlue'
                $Host.UI.RawUI.ForegroundColor = 'White'
            }
            catch {
                # Fallback for older terminals
            }
        }
        
        [System.Console]::OutputEncoding = [System.Text.Encoding]::UTF8
    }
    catch {
        # Ignore console setup errors
    }
}

# Add necessary assemblies with enhanced error handling
try {
    Add-Type -AssemblyName System.Windows.Forms
    Add-Type -AssemblyName System.Drawing
    Add-Type -AssemblyName System.Runtime.InteropServices
    Write-Host "已加载Windows UI组件" -ForegroundColor Green
}
catch {
    Write-Host "警告: 部分UI组件加载失败，可能影响文件选择对话框" -ForegroundColor Yellow
}

# Enhanced Windows API for popup handling with Windows 11 support
try {
    Add-Type @"
using System;
using System.Runtime.InteropServices;
using System.Text;
using System.Collections.Generic;

public class Enhanced_Win32API {
    [DllImport("user32.dll", SetLastError = true)]
    public static extern IntPtr FindWindow(string lpClassName, string lpWindowName);
    
    [DllImport("user32.dll", SetLastError = true)]
    public static extern IntPtr FindWindowEx(IntPtr hwndParent, IntPtr hwndChildAfter, string lpszClass, string lpszWindow);
    
    [DllImport("user32.dll")]
    public static extern bool IsWindowVisible(IntPtr hWnd);
    
    [DllImport("user32.dll")]
    public static extern bool PostMessage(IntPtr hWnd, uint Msg, int wParam, int lParam);
    
    [DllImport("user32.dll")]
    public static extern bool SendMessage(IntPtr hWnd, uint Msg, int wParam, int lParam);
    
    [DllImport("user32.dll")]
    public static extern bool ShowWindow(IntPtr hWnd, int nCmdShow);
    
    [DllImport("user32.dll", CharSet = CharSet.Unicode)]
    public static extern int GetWindowText(IntPtr hWnd, StringBuilder strText, int maxCount);
    
    [DllImport("user32.dll", CharSet = CharSet.Unicode)]
    public static extern int GetWindowTextLength(IntPtr hWnd);
    
    [DllImport("user32.dll")]
    public static extern bool EnumWindows(EnumWindowsProc enumProc, IntPtr lParam);
    
    [DllImport("user32.dll")]
    public static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint lpdwProcessId);
    
    public delegate bool EnumWindowsProc(IntPtr hWnd, IntPtr lParam);
    
    public const int WM_CLOSE = 0x0010;
    public const int WM_KEYDOWN = 0x0100;
    public const int VK_ESCAPE = 0x1B;
    public const int VK_RETURN = 0x0D;
    public const int SW_HIDE = 0;
    public const int SW_MINIMIZE = 6;
    
    public static string GetWindowTitle(IntPtr hWnd) {
        int length = GetWindowTextLength(hWnd);
        if (length == 0) return string.Empty;
        
        StringBuilder buffer = new StringBuilder(length + 1);
        GetWindowText(hWnd, buffer, buffer.Capacity);
        return buffer.ToString();
    }
    
    public static List<IntPtr> FindWindowsByProcessId(uint processId) {
        List<IntPtr> windows = new List<IntPtr>();
        EnumWindows((hWnd, lParam) => {
            uint windowProcessId;
            GetWindowThreadProcessId(hWnd, out windowProcessId);
            if (windowProcessId == processId && IsWindowVisible(hWnd)) {
                windows.Add(hWnd);
            }
            return true;
        }, IntPtr.Zero);
        return windows;
    }
}
"@
    Write-Host "已加载增强的Windows API功能" -ForegroundColor Green
}
catch {
    Write-Host "警告: 增强Windows API加载失败，激活弹窗处理功能可能不可用" -ForegroundColor Yellow
}

# Enhanced function: Handle Excel activation popups with advanced detection
function Handle-ExcelActivationPopups {
    param(
        [System.Diagnostics.Process]$ExcelProcess,
        [int]$TimeoutSeconds = 15,
        [switch]$AggressiveMode
    )
    
    if (-not $ExcelProcess) { return $false }
    
    $startTime = Get-Date
    $popupsDetected = 0
    
    while ((Get-Date) - $startTime -lt [TimeSpan]::FromSeconds($TimeoutSeconds)) {
        try {
            # Enhanced list of activation window patterns for Excel 2016+
            $activationPatterns = @(
                "Microsoft Excel",
                "Microsoft Office", 
                "Office 激活",
                "Product Activation",
                "Activation Wizard",
                "激活向导",
                "Office Activation",
                "Microsoft Office Activation Wizard",
                "激活 Microsoft Office",
                "Office 365",
                "Microsoft 365",
                "激活产品",
                "Product Key",
                "产品密钥",
                "License",
                "许可证",
                "Subscription",
                "订阅"
            )
            
            # Get all windows for the Excel process
            $processWindows = [Enhanced_Win32API]::FindWindowsByProcessId($ExcelProcess.Id)
            
            foreach ($window in $processWindows) {
                $windowTitle = [Enhanced_Win32API]::GetWindowTitle($window)
                
                if ([string]::IsNullOrEmpty($windowTitle)) { continue }
                
                # Check if window title contains activation-related keywords
                $isActivationWindow = $false
                foreach ($pattern in $activationPatterns) {
                    if ($windowTitle -like "*$pattern*") {
                        $isActivationWindow = $true
                        break
                    }
                }
                
                if ($isActivationWindow -and [Enhanced_Win32API]::IsWindowVisible($window)) {
                    $popupsDetected++
                    Write-Host "检测到激活弹窗: '$windowTitle'" -ForegroundColor Yellow
                    
                    if ($AggressiveMode) {
                        # Try multiple closure methods
                        [Enhanced_Win32API]::PostMessage($window, [Enhanced_Win32API]::WM_CLOSE, 0, 0)
                        Start-Sleep -Milliseconds 200
                        [Enhanced_Win32API]::SendMessage($window, [Enhanced_Win32API]::WM_KEYDOWN, [Enhanced_Win32API]::VK_ESCAPE, 0)
                        Start-Sleep -Milliseconds 200
                        [Enhanced_Win32API]::ShowWindow($window, [Enhanced_Win32API]::SW_MINIMIZE)
                    } else {
                        # Standard closure method
                        [Enhanced_Win32API]::PostMessage($window, [Enhanced_Win32API]::WM_CLOSE, 0, 0)
                    }
                    
                    Start-Sleep -Milliseconds 500
                }
            }
            
            # Also check for standalone activation windows
            foreach ($pattern in $activationPatterns) {
                $hwnd = [Enhanced_Win32API]::FindWindow($null, $pattern)
                if ($hwnd -ne [IntPtr]::Zero -and [Enhanced_Win32API]::IsWindowVisible($hwnd)) {
                    $windowTitle = [Enhanced_Win32API]::GetWindowTitle($hwnd)
                    Write-Host "检测到独立激活弹窗: '$windowTitle'" -ForegroundColor Yellow
                    [Enhanced_Win32API]::PostMessage($hwnd, [Enhanced_Win32API]::WM_CLOSE, 0, 0)
                    $popupsDetected++
                    Start-Sleep -Milliseconds 300
                }
            }
            
        }
        catch {
            # Continue on errors
        }
        Start-Sleep -Milliseconds 200
    }
    
    if ($popupsDetected -gt 0) {
        Write-Host "已处理 $popupsDetected 个激活弹窗" -ForegroundColor Green
        return $true
    }
    
    return $false
}

# Enhanced function: Show file selection dialog with Windows 11 styling
function Show-FileDialog {
    try {
        $fileDialog = New-Object System.Windows.Forms.OpenFileDialog
        $fileDialog.Filter = "Excel Files (*.xlsx;*.xls;*.xlsm)|*.xlsx;*.xls;*.xlsm|Excel Workbook (*.xlsx)|*.xlsx|Excel 97-2003 (*.xls)|*.xls|Excel Macro-Enabled (*.xlsm)|*.xlsm|All Files (*.*)|*.*"
        $fileDialog.Title = "选择要合并的Excel文件"
        $fileDialog.Multiselect = $true
        $fileDialog.InitialDirectory = $PWD.Path
        $fileDialog.CheckFileExists = $true
        $fileDialog.CheckPathExists = $true
        $fileDialog.RestoreDirectory = $true
        
        # Windows 11 specific enhancements
        if ($isWindows11) {
            try {
                $fileDialog.AutoUpgradeEnabled = $true
            }
            catch {
                # Not supported in older .NET versions
            }
        }
        
        Write-Host "正在打开文件选择对话框..." -ForegroundColor Cyan
        $result = $fileDialog.ShowDialog()
        
        if ($result -eq [System.Windows.Forms.DialogResult]::OK) {
            Write-Host "已选择 $($fileDialog.FileNames.Count) 个文件" -ForegroundColor Green
            return $fileDialog.FileNames
        } else {
            Write-Host "用户取消了文件选择" -ForegroundColor Yellow
            return $null
        }
    }
    catch {
        Write-Host "错误: 无法打开文件选择对话框 - $($_.Exception.Message)" -ForegroundColor Red
        return $null
    }
    finally {
        if ($fileDialog) {
            $fileDialog.Dispose()
        }
    }
}

# Enhanced function: Select output folder with Windows 11 features
function Select-OutputFolder {
    param([string]$DefaultPath)
    
    try {
        $folderDialog = New-Object System.Windows.Forms.FolderBrowserDialog
        if ([string]::IsNullOrWhiteSpace($DefaultPath)) {
            $DefaultPath = $PWD.Path
        }
        $folderDialog.SelectedPath = $DefaultPath
        $folderDialog.Description = "选择保存合并文件的文件夹 (取消将使用默认路径)"
        $folderDialog.ShowNewFolderButton = $true
        
        # Windows 11 optimizations
        if ($isWindows11) {
            $folderDialog.RootFolder = [System.Environment+SpecialFolder]::Desktop
        }
        
        Write-Host "正在打开文件夹选择对话框..." -ForegroundColor Cyan
        $result = $folderDialog.ShowDialog()
        
        if ($result -eq [System.Windows.Forms.DialogResult]::OK -and -not [string]::IsNullOrWhiteSpace($folderDialog.SelectedPath)) {
            Write-Host "已选择输出文件夹: $($folderDialog.SelectedPath)" -ForegroundColor Green
            return $folderDialog.SelectedPath
        } else {
            Write-Host "使用默认文件夹: $DefaultPath" -ForegroundColor Yellow
            return $DefaultPath
        }
    }
    catch {
        Write-Host "错误: 无法处理文件夹选择 - $($_.Exception.Message)" -ForegroundColor Red
        return $DefaultPath
    }
    finally {
        if ($folderDialog) {
            $folderDialog.Dispose()
        }
    }
}

# Enhanced function: Check Excel availability with version-specific optimizations
function Test-ExcelAvailable {
    try {
        Write-Host "正在检测Excel应用程序..." -ForegroundColor Cyan
        
        # Try to detect Excel installation via registry first
        $detectedVersion = ""
        
        try {
            $officeKeys = @(
                "HKLM:\SOFTWARE\Microsoft\Office\16.0\Excel\InstallRoot",  # Office 2016/2019/365
                "HKLM:\SOFTWARE\Microsoft\Office\15.0\Excel\InstallRoot",  # Office 2013
                "HKLM:\SOFTWARE\WOW6432Node\Microsoft\Office\16.0\Excel\InstallRoot",  # 32-bit on 64-bit
                "HKLM:\SOFTWARE\WOW6432Node\Microsoft\Office\15.0\Excel\InstallRoot"   # 32-bit on 64-bit
            )
            
            foreach ($key in $officeKeys) {
                if (Test-Path $key) {
                    $installPath = (Get-ItemProperty -Path $key -Name "Path" -ErrorAction SilentlyContinue).Path
                    if ($installPath -and (Test-Path (Join-Path $installPath "EXCEL.EXE"))) {
                        if ($key -like "*16.0*") {
                            $detectedVersion = "16.0+ (Office 2016/2019/365)"
                        } else {
                            $detectedVersion = "15.0 (Office 2013)"
                        }
                        break
                    }
                }
            }
        }
        catch {
            # Continue with COM object test
        }
        
        # Test COM object creation
        $excel = New-Object -ComObject Excel.Application -ErrorAction Stop
        $version = $excel.Version
        $excel.Quit()
        [System.Runtime.Interopservices.Marshal]::ReleaseComObject($excel) | Out-Null
        
        Write-Host "Excel版本: $version" -ForegroundColor Green
        if ($detectedVersion) {
            Write-Host "检测到的安装: $detectedVersion" -ForegroundColor Green
        }
        
        $versionNumber = [double]$version
        if ($versionNumber -ge 16.0) {
            $compatibilityLevel = if ($isWindows11) { "完全兼容Windows 11" } else { "完全兼容Windows 10" }
            Write-Host "Excel 2016或更高版本 - $compatibilityLevel" -ForegroundColor Green
            return $true
        } elseif ($versionNumber -ge 15.0) {
            Write-Host "Excel 2013 - 基本兼容，建议升级到2016或更高版本" -ForegroundColor Yellow
            return $true
        } else {
            Write-Host "Excel版本过旧，强烈建议升级到2016或更高版本" -ForegroundColor Yellow
            return $true
        }
    }
    catch {
        Write-Host "Excel检测失败: $($_.Exception.Message)" -ForegroundColor Red
        Write-Host "请确保已安装Microsoft Office Excel" -ForegroundColor Yellow
        return $false
    }
}

# Enhanced function: Clean up Excel processes with better process management
function Clean-ExcelProcesses {
    try {
        Start-Sleep -Seconds 2
        $excelProcesses = Get-Process -Name "EXCEL" -ErrorAction SilentlyContinue
        if ($excelProcesses) {
            Write-Host "清理残留的Excel进程..." -ForegroundColor Yellow
            foreach ($process in $excelProcesses) {
                try {
                    # Try graceful shutdown first
                    $process.CloseMainWindow()
                    if (-not $process.WaitForExit(5000)) {
                        # Force kill if needed
                        $process.Kill()
                        $process.WaitForExit(3000)
                    }
                }
                catch {
                    # Process may have already exited
                }
            }
            Start-Sleep -Seconds 2
        }
        
        # Clean up any remaining COM objects
        [System.GC]::Collect()
        [System.GC]::WaitForPendingFinalizers()
        [System.GC]::Collect()
        [System.GC]::WaitForPendingFinalizers()
    }
    catch {
        # Ignore cleanup errors
    }
}

# Enhanced function: Validate file path for COM compatibility
function Test-FilePathCompatibility {
    param([string]$FilePath)
    
    # Check for problematic characters in file path
    $problematicChars = @('(', ')', '[', ']', '{', '}', '&', '%', '#', '@', '!', '~', '`')
    $pathIssues = @()
    
    foreach ($char in $problematicChars) {
        if ($FilePath.Contains($char)) {
            $pathIssues += $char
        }
    }
    
    # Check for very long paths
    if ($FilePath.Length -gt 255) {
        $pathIssues += "路径过长"
    }
    
    # Check for non-ASCII characters that might cause issues
    $encoding = [System.Text.Encoding]::ASCII
    $bytes = $encoding.GetBytes($FilePath)
    $asciiPath = $encoding.GetString($bytes)
    if ($asciiPath -ne $FilePath) {
        $pathIssues += "包含非ASCII字符"
    }
    
    return @{
        IsCompatible = ($pathIssues.Count -eq 0)
        Issues = $pathIssues
        OriginalPath = $FilePath
    }
}

# Enhanced function: Create safe temporary copy of file if needed
function Get-SafeFilePath {
    param([string]$OriginalPath)
    
    $pathCheck = Test-FilePathCompatibility -FilePath $OriginalPath
    
    if ($pathCheck.IsCompatible) {
        return @{
            Path = $OriginalPath
            IsTemporary = $false
            CleanupRequired = $false
        }
    }
    
    # Create safe temporary copy
    try {
        $tempDir = [System.IO.Path]::GetTempPath()
        $safeFileName = [System.IO.Path]::GetFileNameWithoutExtension($OriginalPath) -replace '[^\w\-_\.]', '_'
        $extension = [System.IO.Path]::GetExtension($OriginalPath)
        $tempPath = Join-Path $tempDir "$safeFileName$extension"
        
        # Ensure unique name
        $counter = 1
        while (Test-Path $tempPath) {
            $tempPath = Join-Path $tempDir "$safeFileName`_$counter$extension"
            $counter++
        }
        
        Copy-Item -Path $OriginalPath -Destination $tempPath -Force
        
        Write-Host "  ⚠️ 创建安全临时副本: $(Split-Path $tempPath -Leaf)" -ForegroundColor Yellow
        
        return @{
            Path = $tempPath
            IsTemporary = $true
            CleanupRequired = $true
            OriginalPath = $OriginalPath
        }
    }
    catch {
        Write-Host "  ❌ 无法创建安全副本: $($_.Exception.Message)" -ForegroundColor Red
        return @{
            Path = $OriginalPath
            IsTemporary = $false
            CleanupRequired = $false
            Error = $_.Exception.Message
        }
    }
}

# Enhanced function: Create Excel application with Windows 10/11 optimizations
function New-ExcelApplication {
    $maxRetries = 5
    $retryCount = 0
    
    while ($retryCount -lt $maxRetries) {
        try {
            Write-Host "正在启动Excel应用程序 (尝试 $($retryCount + 1)/$maxRetries)..." -ForegroundColor Cyan
            
            if ($retryCount -gt 0) {
                Clean-ExcelProcesses
                Start-Sleep -Seconds (3 + $retryCount)
            }
            
            # Force cleanup before creating new instance
            [System.GC]::Collect()
            [System.GC]::WaitForPendingFinalizers()
            
            $excel = New-Object -ComObject Excel.Application -ErrorAction Stop
            
            # Excel 2016+ specific settings with error handling
            try {
                $excel.Visible = $false
                $excel.DisplayAlerts = $false
                $excel.ScreenUpdating = $false
                $excel.EnableEvents = $false
                $excel.AskToUpdateLinks = $false
                $excel.AlertBeforeOverwriting = $false
                
                # Try advanced settings
                try {
                    $excel.AutomationSecurity = 3  # msoAutomationSecurityForceDisable
                    $excel.Application.AutoRecover.Enabled = $false
                    $excel.Application.UserControl = $false
                    $excel.Application.Interactive = $false
                }
                catch {
                    Write-Host "部分高级Excel设置跳过 (版本兼容性)" -ForegroundColor Yellow
                }
                
                # Windows 11 specific optimizations
                if ($isWindows11) {
                    try {
                        $excel.Application.FeatureInstall = 0  # msoFeatureInstallNone
                    }
                    catch {
                        # Not available in all versions
                    }
                }
            }
            catch {
                Write-Host "Excel基础设置配置失败，继续执行" -ForegroundColor Yellow
            }
            
            # Get Excel process for popup handling
            Start-Sleep -Milliseconds 500
            $excelProcess = Get-Process | Where-Object { $_.ProcessName -eq "EXCEL" } | Select-Object -Last 1
            
            # Immediate popup check after startup
            if ($excelProcess) {
                $null = Handle-ExcelActivationPopups -ExcelProcess $excelProcess -TimeoutSeconds 5 -AggressiveMode
            }
            
            Write-Host "Excel应用程序启动成功" -ForegroundColor Green
            return [pscustomobject]@{
                Excel = $excel
                Process = $excelProcess
            }
        }
        catch {
            $retryCount++
            Write-Host "Excel启动失败 (尝试 $retryCount/$maxRetries): $($_.Exception.Message)" -ForegroundColor Red
            
            if ($retryCount -lt $maxRetries) {
                Write-Host "等待重试..." -ForegroundColor Yellow
                Clean-ExcelProcesses
                Start-Sleep -Seconds (3 + $retryCount * 2)  # Progressive delay
            }
        }
    }
    
    throw "无法启动Excel应用程序，已达到最大重试次数"
}

# Enhanced function: Open Excel file with improved error handling
function Open-ExcelFileSecure {
    param(
        [Parameter(Mandatory)]$ExcelApp,
        [Parameter(Mandatory)][string]$FilePath,
        [System.Diagnostics.Process]$ExcelProcess
    )
    
    $maxRetries = 3
    $retryCount = 0
    
    while ($retryCount -lt $maxRetries) {
        try {
            # Handle activation popups before opening
            if ($ExcelProcess) {
                $null = Handle-ExcelActivationPopups -ExcelProcess $ExcelProcess -TimeoutSeconds 3
            }
            
            # Convert to absolute path to avoid relative path issues
            $absolutePath = [System.IO.Path]::GetFullPath($FilePath)
            
            Write-Host "  📂 正在打开文件... (尝试 $($retryCount + 1)/$maxRetries)" -ForegroundColor White
            
            # Use more explicit parameters for better compatibility
            $workbook = $ExcelApp.Workbooks.Open(
                $absolutePath,      # Filename
                0,                  # UpdateLinks (don't update)
                $true,              # ReadOnly
                $null,              # Format
                $null,              # Password
                $null,              # WriteResPassword
                $true,              # IgnoreReadOnlyRecommended
                $null,              # Origin
                $null,              # Delimiter
                $true,              # Editable
                $false,             # Notify
                $null,              # Converter
                $false,             # AddToMru
                $null,              # Local
                $null               # CorruptLoad
            )
            
            # Handle activation popups after opening
            if ($ExcelProcess) {
                $null = Handle-ExcelActivationPopups -ExcelProcess $ExcelProcess -TimeoutSeconds 3
            }
            
            Write-Host "  ✅ 文件打开成功" -ForegroundColor Green
            return $workbook
        }
        catch {
            $retryCount++
            $errorMsg = $_.Exception.Message
            Write-Host "  ❌ 文件打开失败 (尝试 $retryCount/$maxRetries): $errorMsg" -ForegroundColor Red
            
            if ($retryCount -lt $maxRetries) {
                Write-Host "  🔄 等待重试..." -ForegroundColor Yellow
                
                # Handle potential popups that might be blocking
                if ($ExcelProcess) {
                    $null = Handle-ExcelActivationPopups -ExcelProcess $ExcelProcess -TimeoutSeconds 5 -AggressiveMode
                }
                
                Start-Sleep -Seconds (2 * $retryCount)
            } else {
                throw "无法打开文件 '$FilePath': $errorMsg"
            }
        }
    }
}

# Enhanced function: Merge Excel files with improved error handling and performance
function Merge-ExcelFiles {
    param([string[]]$SourceFiles)
    
    $excelApp = $null
    $excelProcess = $null
    $newWorkbook = $null
    $tempFiles = @()
    
    try {
        Write-Host "正在初始化Excel应用程序..." -ForegroundColor Cyan
        $excelInfo = New-ExcelApplication
        $excelApp = $excelInfo.Excel
        $excelProcess = $excelInfo.Process
        
        # Generate output file path
        $currentDate = Get-Date -Format "yyyy-MM-dd"
        $currentTime = Get-Date -Format "HHmm"
        $defaultOutputDir = Split-Path $SourceFiles[0] -Parent
        $outputDir = Select-OutputFolder -DefaultPath $defaultOutputDir
        
        $baseFileName = "负荷曲线合并-$currentDate-$currentTime"
        $outputFileName = "$baseFileName.xlsx"
        $outputPath = Join-Path $outputDir $outputFileName
        
        # Handle duplicate file names
        $counter = 1
        while (Test-Path $outputPath) {
            $fileName = "$baseFileName($counter).xlsx"
            $outputPath = Join-Path $outputDir $fileName
            $counter++
        }
        
        Write-Host "正在创建新Excel工作簿: $(Split-Path $outputPath -Leaf)" -ForegroundColor Cyan
        
        $newWorkbook = $excelApp.Workbooks.Add()
        
        # Remove extra worksheets, keep only one
        while ($newWorkbook.Worksheets.Count -gt 1) {
            $newWorkbook.Worksheets.Item($newWorkbook.Worksheets.Count).Delete()
        }
        
        $isFirstSheet = $true
        $processedCount = 0
        $totalRows = 0
        $totalCells = 0
        $successfulFiles = 0
        
        Write-Host "开始处理 $($SourceFiles.Count) 个文件..." -ForegroundColor Green
        Write-Host ""
        
        foreach ($sourceFile in $SourceFiles) {
            $processedCount++
            $fileName = Split-Path $sourceFile -Leaf
            Write-Host "[$processedCount/$($SourceFiles.Count)] 处理: $fileName" -ForegroundColor Cyan
            
            $sourceWorkbook = $null
            $safeFileInfo = $null
            
            try {
                if (-not (Test-Path $sourceFile)) {
                    Write-Host "  ❌ 警告: 文件不存在，跳过" -ForegroundColor Yellow
                    continue
                }
                
                # Check file path compatibility and create safe copy if needed
                $safeFileInfo = Get-SafeFilePath -OriginalPath $sourceFile
                if ($safeFileInfo.CleanupRequired) {
                    $tempFiles += $safeFileInfo.Path
                }
                
                if ($safeFileInfo.Error) {
                    Write-Host "  ❌ 路径处理错误: $($safeFileInfo.Error)" -ForegroundColor Red
                    continue
                }
                
                # Open file with enhanced error handling
                $sourceWorkbook = Open-ExcelFileSecure -ExcelApp $excelApp -FilePath $safeFileInfo.Path -ExcelProcess $excelProcess
                
                if ($sourceWorkbook.Worksheets.Count -eq 0) {
                    Write-Host "  ❌ 警告: 工作簿为空，跳过" -ForegroundColor Yellow
                    continue
                }
                
                $sourceSheet = $sourceWorkbook.Worksheets.Item(1)
                
                # Generate unique sheet name
                $originalFileName = if ($safeFileInfo.IsTemporary) { 
                    [System.IO.Path]::GetFileNameWithoutExtension($safeFileInfo.OriginalPath)
                } else {
                    [System.IO.Path]::GetFileNameWithoutExtension($sourceFile)
                }
                
                $sheetName = $originalFileName
                if ($sheetName.Length -gt 31) {
                    $sheetName = $sheetName.Substring(0, 31)
                }
                
                $originalSheetName = $sheetName
                $nameCounter = 1
                while ($newWorkbook.Worksheets | Where-Object { $_.Name -eq $sheetName }) {
                    $suffix = "($nameCounter)"
                    if (($originalSheetName.Length + $suffix.Length) -gt 31) {
                        $maxLength = 31 - $suffix.Length
                        $sheetName = $originalSheetName.Substring(0, $maxLength) + $suffix
                    } else {
                        $sheetName = $originalSheetName + $suffix
                    }
                    $nameCounter++
                }
                
                # Create or rename worksheet
                if ($isFirstSheet) {
                    $newSheet = $newWorkbook.Worksheets.Item(1)
                    $newSheet.Name = $sheetName
                    $isFirstSheet = $false
                } else {
                    $newSheet = $newWorkbook.Worksheets.Add()
                    $newSheet.Name = $sheetName
                }
                
                # Copy data with enhanced error handling
                $usedRange = $sourceSheet.UsedRange
                if ($null -ne $usedRange) {
                    try {
                        Write-Host "  📋 正在复制数据 ($($usedRange.Rows.Count) 行 x $($usedRange.Columns.Count) 列)..." -ForegroundColor White
                        
                        # Enhanced copy method with retry logic
                        $copyRetries = 3
                        $copySuccess = $false
                        
                        for ($i = 1; $i -le $copyRetries; $i++) {
                            try {
                                $usedRange.Copy()
                                $newSheet.Range("A1").PasteSpecial(-4104)  # xlPasteValues
                                $excelApp.CutCopyMode = $false
                                $copySuccess = $true
                                break
                            }
                            catch {
                                if ($i -eq $copyRetries) {
                                    throw
                                }
                                Write-Host "  ⚠️ 复制重试 $i/$copyRetries..." -ForegroundColor Yellow
                                Start-Sleep -Seconds 1
                            }
                        }
                        
                        if ($copySuccess) {
                            $totalRows += $usedRange.Rows.Count
                            $totalCells += ($usedRange.Rows.Count * $usedRange.Columns.Count)
                            $successfulFiles++
                            Write-Host "  ✅ 数据复制完成" -ForegroundColor Green
                        }
                    }
                    catch {
                        Write-Host "  ❌ 错误: 数据复制失败 - $($_.Exception.Message)" -ForegroundColor Red
                        continue
                    }
                } else {
                    Write-Host "  ⚠️ 警告: 工作表为空" -ForegroundColor Yellow
                }
                
            }
            catch {
                Write-Host "  ❌ 错误: 无法处理文件 - $($_.Exception.Message)" -ForegroundColor Red
                continue
            }
            finally {
                if ($sourceWorkbook) {
                    try {
                        $sourceWorkbook.Close($false)
                        [System.Runtime.Interopservices.Marshal]::ReleaseComObject($sourceWorkbook) | Out-Null
                    }
                    catch {
                        # Ignore close errors
                    }
                }
            }
            
            Write-Host ""
        }
        
        if ($successfulFiles -eq 0) {
            Write-Host "❌ 错误: 没有成功处理任何文件" -ForegroundColor Red
            return $false
        }
        
        Write-Host "💾 正在保存合并文件..." -ForegroundColor Cyan
        
        try {
            # Use Excel 2016+ format with fallback
            try {
                $xlOpenXMLWorkbook = 51  # Excel 2016+ format
                $newWorkbook.SaveAs($outputPath, $xlOpenXMLWorkbook)
                Write-Host "✅ 文件保存成功" -ForegroundColor Green
            }
            catch {
                Write-Host "⚠️ 警告: 使用新格式保存失败，尝试默认格式..." -ForegroundColor Yellow
                $newWorkbook.SaveAs($outputPath)
                Write-Host "✅ 文件保存成功 (默认格式)" -ForegroundColor Green
            }
        }
        catch {
            Write-Host "❌ 错误: 无法保存文件 - $($_.Exception.Message)" -ForegroundColor Red
            return $false
        }
        
        # Get file size for summary
        $fileInfo = Get-Item $outputPath
        $fileSizeMB = [math]::Round($fileInfo.Length / 1MB, 2)
        
        Write-Host ""
        Write-Host "🎉 合并完成!" -ForegroundColor Green
        Write-Host "📁 输出文件: $outputPath" -ForegroundColor Green
        Write-Host "📊 统计信息:" -ForegroundColor Cyan
        Write-Host "   - 成功合并文件数: $successfulFiles / $($SourceFiles.Count)" -ForegroundColor White
        Write-Host "   - 工作表数量: $($newWorkbook.Worksheets.Count)" -ForegroundColor White
        Write-Host "   - 总数据行数: $totalRows" -ForegroundColor White
        Write-Host "   - 总单元格数: $totalCells" -ForegroundColor White
        Write-Host "   - 文件大小: $fileSizeMB MB" -ForegroundColor White
        
        return $true
        
    }
    catch {
        Write-Host "❌ 合并过程中发生错误: $($_.Exception.Message)" -ForegroundColor Red
        return $false
    }
    finally {
        # Cleanup temporary files
        foreach ($tempFile in $tempFiles) {
            try {
                if (Test-Path $tempFile) {
                    Remove-Item $tempFile -Force
                    Write-Host "清理临时文件: $(Split-Path $tempFile -Leaf)" -ForegroundColor Gray
                }
            }
            catch {
                # Ignore cleanup errors
            }
        }
        
        # Cleanup Excel objects
        if ($newWorkbook) {
            try {
                $newWorkbook.Close($false)
                [System.Runtime.Interopservices.Marshal]::ReleaseComObject($newWorkbook) | Out-Null
            }
            catch {
                # Ignore errors
            }
        }
        
        if ($excelApp) {
            try {
                $excelApp.Quit()
                [System.Runtime.Interopservices.Marshal]::ReleaseComObject($excelApp) | Out-Null
            }
            catch {
                # Ignore errors
            }
        }
        
        Clean-ExcelProcesses
    }
}

# Enhanced function: Show system info with Windows 11 detection
function Show-SystemInfo {
    try {
        $osInfo = Get-CimInstance -ClassName Win32_OperatingSystem
        $computerInfo = Get-CimInstance -ClassName Win32_ComputerSystem
        
        Write-Host "🖥️ 系统信息:" -ForegroundColor Cyan
        Write-Host "   操作系统: $($osInfo.Caption) (版本 $($osInfo.Version), Build $($osInfo.BuildNumber))" -ForegroundColor White
        Write-Host "   计算机名: $($computerInfo.Name)" -ForegroundColor White
        Write-Host "   PowerShell: $($PSVersionTable.PSVersion)" -ForegroundColor White
        
        if ($isWindows11) {
            Write-Host "   🆕 Windows 11 环境 - 启用增强功能" -ForegroundColor Green
        } elseif ($isWindows10) {
            Write-Host "   ✅ Windows 10 环境 - 完全兼容" -ForegroundColor Green
        } else {
            Write-Host "   ⚠️ 非Windows 10/11环境，可能存在兼容性问题" -ForegroundColor Yellow
        }
        Write-Host ""
    }
    catch {
        Write-Host "⚠️ 无法获取详细系统信息" -ForegroundColor Yellow
        Write-Host ""
    }
}

# Main program execution
Clear-Host
Write-Host "=================================================" -ForegroundColor Green
if ($isWindows11) {
    Write-Host "     Excel文件合并工具 - Windows 11 (修复版)" -ForegroundColor Green
} else {
    Write-Host "     Excel文件合并工具 - Windows 10 (修复版)" -ForegroundColor Green
}
Write-Host "=================================================" -ForegroundColor Green
Write-Host ""

Show-SystemInfo

Write-Host "🔍 正在检查Excel应用程序..." -ForegroundColor Cyan
if (-not (Test-ExcelAvailable)) {
    Write-Host "❌ 错误: 无法访问Microsoft Excel。请确保已安装Excel 2016或更高版本。" -ForegroundColor Red
    Read-Host "按Enter键退出"
    exit 1
}
Write-Host "✅ Excel检查完成" -ForegroundColor Green
Write-Host ""

Write-Host "📂 请在对话框中选择要合并的Excel文件..." -ForegroundColor Cyan
$selectedFiles = Show-FileDialog

if ($null -eq $selectedFiles -or $selectedFiles.Count -eq 0) {
    Write-Host "⚠️ 未选择文件，操作已取消" -ForegroundColor Yellow
    Read-Host "按Enter键退出"
    exit 0
}

if ($selectedFiles.Count -eq 1) {
    Write-Host "⚠️ 警告: 只选择了1个文件，需要至少2个文件进行合并" -ForegroundColor Yellow
    Read-Host "按Enter键退出"
    exit 0
}

Write-Host "📋 已选择 $($selectedFiles.Count) 个文件:" -ForegroundColor Green
foreach ($file in $selectedFiles) {
    Write-Host "   📄 $(Split-Path $file -Leaf)" -ForegroundColor White
    
    # Show path compatibility check
    $pathCheck = Test-FilePathCompatibility -FilePath $file
    if (-not $pathCheck.IsCompatible) {
        Write-Host "      ⚠️ 路径兼容性问题: $($pathCheck.Issues -join ', ')" -ForegroundColor Yellow
        Write-Host "      📝 将自动创建安全副本" -ForegroundColor Yellow
    }
}
Write-Host ""

Write-Host "🚀 开始文件合并..." -ForegroundColor Green
Write-Host ""

$success = Merge-ExcelFiles -SourceFiles $selectedFiles

Write-Host ""
if ($success) {
    Write-Host "=================================================" -ForegroundColor Green
    Write-Host "               🎉 合并完成!" -ForegroundColor Green
    Write-Host "=================================================" -ForegroundColor Green
} else {
    Write-Host "=================================================" -ForegroundColor Red
    Write-Host "               ❌ 合并失败!" -ForegroundColor Red
    Write-Host "=================================================" -ForegroundColor Red
}

Read-Host "按Enter键退出"
exit $(if ($success) { 0 } else { 1 })