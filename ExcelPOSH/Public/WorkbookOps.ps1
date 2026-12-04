# Public/WorkbookOps.ps1 — Workbook lifecycle: open, close, new, save, info, repair, copy

function Open-ExcelWorkbook {
    <#
    .SYNOPSIS
        Open an Excel workbook and establish a COM session.
    .PARAMETER WorkbookPath
        Path to the .xlsx/.xlsm/.xlsb/.xls file.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Open-ExcelWorkbook -WorkbookPath "C:\data.xlsx" -AsJson
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$WorkbookPath,
        [switch]$ReadOnly,
        [switch]$EnableMacros,
        [switch]$AttachToRunning,
        [switch]$AsJson
    )

    $wb = Get-ExcelWorkbookObject -WorkbookPath $WorkbookPath -ReadOnly:$ReadOnly -EnableMacros:$EnableMacros -AttachToRunning:$AttachToRunning

    $result = @{
        status       = 'ok'
        workbook     = $wb.Name
        path         = $wb.FullName
        sheetCount   = $wb.Worksheets.Count
        activeSheet  = $wb.ActiveSheet.Name
        readOnly     = $wb.ReadOnly
    }
    Format-ExcelOutput -Data $result -AsJson:$AsJson
}

function Close-ExcelWorkbook {
    <#
    .SYNOPSIS
        Close workbooks opened by ExcelPOSH and release the COM session.
    .DESCRIPTION
        Closes only workbooks opened by this module. Refuses to discard unsaved
        changes unless -Discard is specified. Quits Excel (with PID cleanup) only
        when ExcelPOSH launched the Excel instance (OwnsApp=$true); adopted user
        instances are released without closing the user's workbooks or window.
    .PARAMETER Discard
        Close workbooks with unsaved changes without saving.
    .EXAMPLE
        Close-ExcelWorkbook
    .EXAMPLE
        Close-ExcelWorkbook -Discard
    #>
    [CmdletBinding()]
    param(
        [switch]$Discard
    )

    if ($null -ne $script:ExcelSession.App) {
        Write-Verbose 'Closing Excel...'
        $ownsApp = [bool]$script:ExcelSession.OwnsApp

        # Check for unsaved changes in workbooks we opened before closing anything
        $toClose = [System.Collections.Generic.List[object]]::new()
        try {
            foreach ($wb in @($script:ExcelSession.App.Workbooks)) {
                $wbPath = $null
                try { $wbPath = $wb.FullName } catch {}
                if ($wbPath -and $script:ExcelSession.Opened.Contains($wbPath)) {
                    if (-not $Discard -and -not $wb.Saved) {
                        throw "Unsaved changes in '$wbPath'. Call Save-ExcelWorkbook first, or call Close-ExcelWorkbook -Discard to close without saving."
                    }
                    $toClose.Add($wb)
                }
            }
        } catch {
            if ($_.Exception.Message -like 'Unsaved changes in*') { throw }
            Write-Verbose "Error inspecting open workbooks: $_"
        }

        # Capture PID before releasing COM (only used if we own the instance)
        $excelPid = $null
        if ($ownsApp) {
            try {
                $hwnd = Get-ExcelHwnd -App $script:ExcelSession.App
                [uint32]$procId = 0
                $null = [ExcelPoshNative]::GetWindowThreadProcessId([IntPtr]::new($hwnd), [ref]$procId)
                if ($procId -gt 0) { $excelPid = [int]$procId }
            } catch {}
        }

        try { $script:ExcelSession.App.DisplayAlerts = $false } catch {}

        # Close only workbooks we opened
        foreach ($wb in $toClose) {
            try { $wb.Close($false) } catch {}
        }

        if ($ownsApp) {
            try { $script:ExcelSession.App.ScreenUpdating = $true } catch {}
            try { $script:ExcelSession.App.EnableEvents = $true } catch {}
            try {
                $script:ExcelSession.App.Quit()
                Write-Verbose 'Excel quit OK'
            } catch {
                Write-Verbose "Error quitting Excel: $_"
            }
        } else {
            Write-Verbose 'Releasing adopted Excel instance without quitting user window.'
        }

        try {
            [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($script:ExcelSession.App)
        } catch {}

        $script:ExcelSession.App          = $null
        $script:ExcelSession.WorkbookPath = $null
        $script:ExcelSession.OwnsApp      = $false
        $script:ExcelSession.Opened.Clear()
        Clear-ExcelCaches

        if ($ownsApp -and $null -ne $excelPid) {
            Start-Sleep -Milliseconds 500
            $proc = Get-Process -Id $excelPid -ErrorAction SilentlyContinue
            if ($null -ne $proc -and -not $proc.HasExited) {
                Write-Verbose "Excel process $excelPid still alive after Quit — terminating"
                Stop-Process -Id $excelPid -Force -ErrorAction SilentlyContinue
            }
        }
        Write-Verbose 'Excel closed OK'
    }
}

function New-ExcelWorkbook {
    <#
    .SYNOPSIS
        Create a new empty Excel workbook.
    .PARAMETER WorkbookPath
        Full path for the new workbook file. Extension determines format (.xlsx, .xlsm, .xlsb, .xls).
    .PARAMETER SheetNames
        Optional array of sheet names. Default: one sheet named "Sheet1".
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        New-ExcelWorkbook -WorkbookPath "C:\data\new.xlsx"
    .EXAMPLE
        New-ExcelWorkbook -WorkbookPath "C:\data\new.xlsx" -SheetNames @("Data","Summary")
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$WorkbookPath,
        [string[]]$SheetNames,
        [switch]$AsJson
    )

    $resolved = [System.IO.Path]::GetFullPath($WorkbookPath)
    if (Test-Path -LiteralPath $resolved) {
        throw "File already exists: $resolved"
    }

    # Ensure parent directory exists
    $dir = [System.IO.Path]::GetDirectoryName($resolved)
    if (-not (Test-Path -LiteralPath $dir)) {
        $null = New-Item -Path $dir -ItemType Directory -Force
    }

    # Launch Excel if needed
    if ($null -eq $script:ExcelSession.App) {
        $script:ExcelSession.App = New-Object -ComObject 'Excel.Application'
        $script:ExcelSession.OwnsApp = $true
        try { $script:ExcelSession.App.DisplayAlerts = $false } catch {}
        try { $script:ExcelSession.App.AutomationSecurity = $script:ExcelSession.AutomationSecurity } catch {}
        try { $script:ExcelSession.App.EnableEvents = [bool]$script:ExcelSession.EnableEvents } catch {}
        Set-ExcelVisibleBestEffort -Visible $true
    }

    $app = $script:ExcelSession.App
    $wb  = $app.Workbooks.Add()

    # Set up sheet names if provided
    if ($null -ne $SheetNames -and $SheetNames.Count -gt 0) {
        # Add sheets as needed
        while ($wb.Worksheets.Count -lt $SheetNames.Count) {
            $null = $wb.Worksheets.Add([System.Reflection.Missing]::Value, $wb.Worksheets.Item($wb.Worksheets.Count))
        }
        # Remove extras
        while ($wb.Worksheets.Count -gt $SheetNames.Count) {
            $wb.Worksheets.Item($wb.Worksheets.Count).Delete()
        }
        # Rename
        for ($i = 0; $i -lt $SheetNames.Count; $i++) {
            $wb.Worksheets.Item($i + 1).Name = $SheetNames[$i]
        }
    }

    # Determine file format from extension
    $ext = [System.IO.Path]::GetExtension($resolved).ToLower().TrimStart('.')
    $fmt = if ($script:XL_FILE_FORMAT.ContainsKey($ext)) {
        $script:XL_FILE_FORMAT[$ext]
    } else {
        $script:XL_FILE_FORMAT['xlsx']
    }

    $wb.SaveAs($resolved, $fmt)
    $script:ExcelSession.WorkbookPath = $resolved
    [void]$script:ExcelSession.Opened.Add($resolved)

    $result = @{
        status     = 'created'
        path       = $resolved
        format     = $ext
        sheetCount = $wb.Worksheets.Count
    }
    Format-ExcelOutput -Data $result -AsJson:$AsJson
}

function Save-ExcelWorkbook {
    <#
    .SYNOPSIS
        Save the current workbook, optionally as a new file (Save As).
    .PARAMETER WorkbookPath
        Path to the open workbook.
    .PARAMETER SaveAsPath
        Optional new path for Save As. Extension determines format.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Save-ExcelWorkbook -WorkbookPath "C:\data.xlsx"
    .EXAMPLE
        Save-ExcelWorkbook -WorkbookPath "C:\data.xlsx" -SaveAsPath "C:\backup.xlsm"
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$WorkbookPath,
        [string]$SaveAsPath,
        [switch]$AsJson
    )

    $wb = Get-ExcelWorkbookObject -WorkbookPath $WorkbookPath

    if ([string]::IsNullOrWhiteSpace($SaveAsPath)) {
        $wb.Save()
        $result = @{ status = 'saved'; path = $wb.FullName }
    } else {
        $resolvedNew = [System.IO.Path]::GetFullPath($SaveAsPath)
        $ext = [System.IO.Path]::GetExtension($resolvedNew).ToLower().TrimStart('.')
        $fmt = if ($script:XL_FILE_FORMAT.ContainsKey($ext)) {
            $script:XL_FILE_FORMAT[$ext]
        } else {
            $script:XL_FILE_FORMAT['xlsx']
        }
        $wb.SaveAs($resolvedNew, $fmt)
        $script:ExcelSession.WorkbookPath = $resolvedNew
        [void]$script:ExcelSession.Opened.Add($resolvedNew)
        $result = @{ status = 'saved_as'; path = $resolvedNew; format = $ext }
    }
    Format-ExcelOutput -Data $result -AsJson:$AsJson
}

function Get-ExcelWorkbookInfo {
    <#
    .SYNOPSIS
        Get metadata about the current workbook.
    .PARAMETER WorkbookPath
        Path to the workbook.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Get-ExcelWorkbookInfo -WorkbookPath "C:\data.xlsx" -AsJson
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$WorkbookPath,
        [switch]$AsJson
    )

    $wb = Get-ExcelWorkbookObject -WorkbookPath $WorkbookPath

    $sheets = @()
    foreach ($ws in $wb.Worksheets) {
        $sheets += @{
            name    = $ws.Name
            index   = $ws.Index
            visible = $ws.Visible -eq -1  # xlSheetVisible = -1
        }
    }

    $result = @{
        name         = $wb.Name
        path         = $wb.FullName
        sheetCount   = $wb.Worksheets.Count
        sheets       = $sheets
        activeSheet  = $wb.ActiveSheet.Name
        readOnly     = $wb.ReadOnly
        saved        = $wb.Saved
        fileFormat   = $wb.FileFormat
    }
    Format-ExcelOutput -Data $result -AsJson:$AsJson
}

function Repair-ExcelWorkbook {
    <#
    .SYNOPSIS
        Open a workbook with CorruptLoad = xlRepairFile (1) to attempt repair.
        Creates a timestamped backup copy first unless -NoBackup is specified.
    .PARAMETER WorkbookPath
        Path to the workbook to repair.
    .PARAMETER NoBackup
        Skip creating a backup copy before repairing.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Repair-ExcelWorkbook -WorkbookPath "C:\data.xlsx" -AsJson
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$WorkbookPath,
        [switch]$NoBackup,
        [switch]$AsJson
    )

    $resolved = [System.IO.Path]::GetFullPath($WorkbookPath)
    if (-not (Test-Path -LiteralPath $resolved -PathType Leaf)) {
        throw "Workbook file not found: $resolved"
    }

    # Close existing handle for this workbook if already open in session
    if ($null -ne $script:ExcelSession.App) {
        try {
            foreach ($openWb in @($script:ExcelSession.App.Workbooks)) {
                if ($openWb.FullName -ieq $resolved) {
                    $openWb.Close($false)
                    [void]$script:ExcelSession.Opened.Remove($resolved)
                    break
                }
            }
        } catch {}
    }

    $backupPath = $null
    if (-not $NoBackup) {
        $dir   = [System.IO.Path]::GetDirectoryName($resolved)
        $base  = [System.IO.Path]::GetFileNameWithoutExtension($resolved)
        $ext   = [System.IO.Path]::GetExtension($resolved)
        $stamp = (Get-Date).ToString('yyyyMMdd_HHmmss')
        $backupPath = Join-Path $dir "${base}_backup_${stamp}${ext}"
        Copy-Item -LiteralPath $resolved -Destination $backupPath -Force
    }

    # Launch dedicated Excel if needed
    if ($null -eq $script:ExcelSession.App -or -not (Test-ExcelAlive)) {
        $script:ExcelSession.App = New-Object -ComObject 'Excel.Application'
        $script:ExcelSession.OwnsApp = $true
        try { $script:ExcelSession.App.DisplayAlerts = $false } catch {}
        try { $script:ExcelSession.App.AutomationSecurity = $script:ExcelSession.AutomationSecurity } catch {}
        try { $script:ExcelSession.App.EnableEvents = [bool]$script:ExcelSession.EnableEvents } catch {}
        Set-ExcelVisibleBestEffort -Visible $true
    }

    $app = $script:ExcelSession.App
    # XlCorruptLoad: 0=xlNormalLoad, 1=xlRepairFile, 2=xlExtractData
    $wb = $app.Workbooks.Open($resolved, [System.Reflection.Missing]::Value,
        [System.Reflection.Missing]::Value, [System.Reflection.Missing]::Value,
        [System.Reflection.Missing]::Value, [System.Reflection.Missing]::Value,
        [System.Reflection.Missing]::Value, [System.Reflection.Missing]::Value,
        [System.Reflection.Missing]::Value, [System.Reflection.Missing]::Value,
        [System.Reflection.Missing]::Value, [System.Reflection.Missing]::Value,
        [System.Reflection.Missing]::Value, [System.Reflection.Missing]::Value,
        1)  # CorruptLoad = xlRepairFile

    $script:ExcelSession.WorkbookPath = $resolved
    [void]$script:ExcelSession.Opened.Add($resolved)

    $result = @{
        status     = 'repaired'
        path       = $wb.FullName
        sheetCount = $wb.Worksheets.Count
    }
    if ($backupPath) { $result['backupPath'] = $backupPath }
    Format-ExcelOutput -Data $result -AsJson:$AsJson
}

function Copy-ExcelWorkbook {
    <#
    .SYNOPSIS
        Copy/backup a workbook file.
    .PARAMETER WorkbookPath
        Path to the source workbook.
    .PARAMETER DestinationPath
        Path for the copy.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Copy-ExcelWorkbook -WorkbookPath "C:\data.xlsx" -DestinationPath "C:\backup\data_backup.xlsx"
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$WorkbookPath,
        [Parameter(Mandatory)][string]$DestinationPath,
        [switch]$AsJson
    )

    $resolvedSrc  = [System.IO.Path]::GetFullPath($WorkbookPath)
    $resolvedDest = [System.IO.Path]::GetFullPath($DestinationPath)

    if (-not (Test-Path -LiteralPath $resolvedSrc -PathType Leaf)) {
        throw "Source workbook not found: $resolvedSrc"
    }

    # Ensure destination directory exists
    $destDir = [System.IO.Path]::GetDirectoryName($resolvedDest)
    if (-not (Test-Path -LiteralPath $destDir)) {
        $null = New-Item -Path $destDir -ItemType Directory -Force
    }

    Copy-Item -LiteralPath $resolvedSrc -Destination $resolvedDest -Force

    $result = @{
        status      = 'copied'
        source      = $resolvedSrc
        destination = $resolvedDest
        sizeBytes   = (Get-Item -LiteralPath $resolvedDest).Length
    }
    Format-ExcelOutput -Data $result -AsJson:$AsJson
}

function Invoke-ExcelMacro {
    <#
    .SYNOPSIS  Run a VBA macro in the workbook.
    .PARAMETER WorkbookPath  Path to the Excel workbook (.xlsm or .xlsb).
    .PARAMETER MacroName     Full macro name (e.g. "Sheet1.MyMacro" or just "MyMacro").
    .PARAMETER Arguments     Up to 30 arguments to pass to the macro.
    .PARAMETER AsJson        Return JSON string.
    .EXAMPLE   Invoke-ExcelMacro -WorkbookPath C:\data.xlsm -MacroName "CleanData" -AsJson
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$WorkbookPath,
        [Parameter(Mandatory)][string]$MacroName,
        [ValidateCount(0, 30)][object[]]$Arguments,
        [switch]$AsJson
    )

    $app = Connect-ExcelWorkbook -WorkbookPath $WorkbookPath -EnableMacros

    # Build argument list: macro name + up to 30 args
    $runArgs = @($MacroName) + @($Arguments)

    $result = $app.GetType().InvokeMember(
        'Run',
        [System.Reflection.BindingFlags]::InvokeMethod,
        $null,
        $app,
        $runArgs
    )

    $output = @{
        status    = 'ok'
        macroName = $MacroName
        result    = $result
    }
    Format-ExcelOutput -Data $output -AsJson:$AsJson
}

function Set-ExcelStatusBar {
    <#
    .SYNOPSIS
        Set or reset the Excel status bar text.
    .DESCRIPTION
        Useful for showing progress during long agent operations. Use -Reset to hand the
        status bar back to Excel.
    .PARAMETER WorkbookPath
        Path to the Excel workbook.
    .PARAMETER Text
        Status bar message.
    .PARAMETER Reset
        Restore the default status bar (sets StatusBar = $false).
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Set-ExcelStatusBar -WorkbookPath C:\data.xlsx -Text "Processing row 500 of 10000..." -AsJson
    .EXAMPLE
        Set-ExcelStatusBar -WorkbookPath C:\data.xlsx -Reset -AsJson
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$WorkbookPath,
        [string]$Text,
        [switch]$Reset,
        [switch]$AsJson
    )

    $app = Connect-ExcelWorkbook -WorkbookPath $WorkbookPath

    if ($Reset) {
        $app.StatusBar = $false
        $state = 'reset'
    } else {
        $app.StatusBar = $Text
        $state = 'set'
    }

    $result = @{
        status    = 'ok'
        statusBar = $state
        text      = if ($Reset) { $null } else { $Text }
    }
    Format-ExcelOutput -Data $result -AsJson:$AsJson
}
