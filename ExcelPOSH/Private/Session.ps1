# Private/Session.ps1 — COM session management helpers

function Get-RunningComApp {
    <#
    .SYNOPSIS
        Try to attach to an already-running COM application via the Running Object Table.
        Returns the COM object or $null.  Works on Windows PowerShell 5.1 (Desktop);
        gracefully degrades on PowerShell 7+ where [Marshal]::GetActiveObject is unavailable.
    #>
    param(
        [Parameter(Mandatory)][string]$ProgId,
        [Parameter(Mandatory)][string]$ProcessName
    )

    # Fast exit: if the host process isn't running, skip the COM probe entirely
    if (-not (Get-Process -Name $ProcessName -ErrorAction SilentlyContinue)) {
        Write-Verbose "Get-RunningComApp: no $ProcessName process found — skipping ROT lookup."
        return $null
    }

    try {
        $app = [System.Runtime.InteropServices.Marshal]::GetActiveObject($ProgId)
        Write-Verbose "Get-RunningComApp: attached to existing $ProgId instance."
        return $app
    }
    catch [System.Management.Automation.MethodException] {
        # .NET Core / PS7 — fall back to Win32 ole32/oleaut32 P/Invoke
        try {
            $app = [ExcelPoshNative]::GetActive($ProgId)
            if ($null -ne $app) {
                Write-Verbose "Get-RunningComApp: attached to existing $ProgId instance via P/Invoke."
                return $app
            }
        } catch {
            Write-Verbose "Get-RunningComApp: P/Invoke GetActiveObject failed — $($_.Exception.Message)"
        }
        return $null
    }
    catch {
        # No ROT entry, or stale/dead entry
        Write-Verbose "Get-RunningComApp: could not attach to $ProgId — $($_.Exception.Message)"
        return $null
    }
}

function Test-ExcelAlive {
    <#
    .SYNOPSIS
        Best-effort COM liveness check for Excel.
    #>
    if ($null -eq $script:ExcelSession.App) { return $false }
    $alive = $false
    try {
        $null = $script:ExcelSession.App.Hwnd
        $alive = $true
    }
    catch {
        try {
            $null = $script:ExcelSession.App.Version
            $alive = $true
        }
        catch {
            $alive = $false
        }
    }
    return $alive
}

function Get-ExcelHwnd {
    <#
    .SYNOPSIS
        Get the Excel window handle.
    #>
    param([Parameter(Mandatory)]$App)
    return [long]$App.Hwnd
}

function Set-ExcelVisibleBestEffort {
    <#
    .SYNOPSIS
        Try to set Excel visibility. Never fail startup if unsupported.
    #>
    param([bool]$Visible = $true)
    if ($null -eq $script:ExcelSession.App) { return }
    try {
        $script:ExcelSession.App.Visible = $Visible
    } catch {
        Write-Verbose "Could not set Excel.Visible=$Visible (continuing): $_"
    }
}

function Clear-ExcelCaches {
    <#
    .SYNOPSIS
        Reserved for future cache clearing. Currently a no-op.
    #>
    # No caches in current scope (no VBE/control caches)
}

function Connect-ExcelWorkbook {
    <#
    .SYNOPSIS
        Internal: ensure Excel COM is running and the requested workbook is open.
        Returns the COM Application object.
        Launches a dedicated Excel instance by default (OwnsApp=$true) so user
        workbooks are never touched; pass -AttachToRunning to opt in to adopting
        an already-running Excel instance. Never silently closes other workbooks.
    #>
    param(
        [Parameter(Mandatory)]
        [string]$WorkbookPath,
        [switch]$AttachToRunning,
        [switch]$ForceNewInstance,
        [switch]$ReadOnly,
        [switch]$EnableMacros
    )

    $resolved = [System.IO.Path]::GetFullPath($WorkbookPath)

    # If we have an existing session, check liveness
    if ($null -ne $script:ExcelSession.App) {
        if (-not (Test-ExcelAlive)) {
            Write-Verbose 'COM session stale — auto-reconnecting...'
            $script:ExcelSession.App          = $null
            $script:ExcelSession.WorkbookPath = $null
            $script:ExcelSession.OwnsApp      = $false
            $script:ExcelSession.Opened.Clear()
            Clear-ExcelCaches
        }
    }

    # Acquire Excel instance if needed (dedicated instance by default; opt-in attach)
    if ($null -eq $script:ExcelSession.App) {
        $adopted = $false

        if ($AttachToRunning -and -not $ForceNewInstance) {
            $existing = Get-RunningComApp -ProgId 'Excel.Application' -ProcessName 'EXCEL'
            if ($null -ne $existing) {
                Write-Verbose 'Adopting existing Excel instance (-AttachToRunning)'
                $script:ExcelSession.App     = $existing
                $script:ExcelSession.OwnsApp = $false
                $adopted = $true
                try { $script:ExcelSession.App.DisplayAlerts = $false } catch {}
                Set-ExcelVisibleBestEffort -Visible $true
                Write-Verbose 'Adopted existing Excel instance OK'
            }
        }

        if (-not $adopted) {
            Write-Verbose 'Launching dedicated Excel.Application...'
            try {
                $script:ExcelSession.App = New-Object -ComObject 'Excel.Application'
            } catch {
                throw "Failed to create Excel.Application COM object. Is Microsoft Excel installed? Error: $_"
            }
            $script:ExcelSession.OwnsApp = $true
            try { $script:ExcelSession.App.DisplayAlerts = $false } catch {}
            try {
                $script:ExcelSession.App.AutomationSecurity = if ($EnableMacros) { 1 } else { $script:ExcelSession.AutomationSecurity }
            } catch {}
            try { $script:ExcelSession.App.EnableEvents = [bool]$script:ExcelSession.EnableEvents } catch {}
            Set-ExcelVisibleBestEffort -Visible $true
            Write-Verbose 'Excel launched OK'
        }
    } elseif ($EnableMacros) {
        try { $script:ExcelSession.App.AutomationSecurity = 1 } catch {}
    }

    # Check if the requested workbook is already open in this instance (case-insensitive)
    $alreadyOpen = $false
    try {
        foreach ($wb in $script:ExcelSession.App.Workbooks) {
            if ($wb.FullName -ieq $resolved) {
                Write-Verbose "Workbook already open in this instance: $resolved"
                $alreadyOpen = $true
                break
            }
        }
    } catch {
        Write-Verbose "Error checking open workbooks: $_"
    }

    # Open workbook if not already open — never close other open workbooks!
    if (-not $alreadyOpen) {
        if (-not (Test-Path -LiteralPath $resolved -PathType Leaf)) {
            throw "Workbook file not found: $resolved"
        }
        Write-Verbose "Opening workbook: $resolved (ReadOnly=$ReadOnly)"
        try {
            if ($ReadOnly) {
                # UpdateLinks = 0 (no link update), ReadOnly = $true
                $null = $script:ExcelSession.App.Workbooks.Open($resolved, 0, $true)
            } else {
                $null = $script:ExcelSession.App.Workbooks.Open($resolved)
            }
            [void]$script:ExcelSession.Opened.Add($resolved)
        } catch {
            throw "Failed to open workbook '$resolved': $_"
        }
    }

    $script:ExcelSession.WorkbookPath = $resolved
    Clear-ExcelCaches
    return $script:ExcelSession.App
}

function Get-ExcelWorkbookObject {
    <#
    .SYNOPSIS
        Internal: ensure the requested workbook is open and return its exact COM
        Workbook object (never relying on $app.ActiveWorkbook).
    #>
    param(
        [Parameter(Mandatory)]
        [string]$WorkbookPath,
        [switch]$ReadOnly,
        [switch]$EnableMacros,
        [switch]$AttachToRunning
    )

    $app = Connect-ExcelWorkbook -WorkbookPath $WorkbookPath -ReadOnly:$ReadOnly -EnableMacros:$EnableMacros -AttachToRunning:$AttachToRunning
    $resolved = [System.IO.Path]::GetFullPath($WorkbookPath)
    foreach ($wb in $app.Workbooks) {
        if ($wb.FullName -ieq $resolved) {
            return $wb
        }
    }
    throw "Workbook '$resolved' is not open in the current Excel session."
}
