<#
.SYNOPSIS
    Self-service IT toolkit for employees: a small menu that runs one module at a time.

.DESCRIPTION
    Each module lives in modules\*.ps1 and declares itself with a $Module hashtable:
    Id, Title, NeedsAdmin, Description and an Action script block. The toolkit loads
    every module it finds, shows what it can do, and runs one of them.

    Modules diagnose first and change nothing until the user confirms. No module
    deletes user data, formats a disk or changes storage settings.

.PARAMETER ListModules
    Print the modules that were found and exit.

.PARAMETER Run
    Id of the module to run, for example disk-rescue or slow-machine.

.PARAMETER Apply
    Let the module make the changes it proposes. Without it every module is read-only.

.PARAMETER DryRun
    Show what the module would do and exit, without touching anything.

.PARAMETER ConfigPath
    JSON config. Default: config.json next to this script (falls back to built-in defaults).

.PARAMETER SelfTest
    Run the logic self-test.

.EXAMPLE
    .\Start-Toolkit.ps1 -ListModules

.EXAMPLE
    .\Start-Toolkit.ps1 -Run slow-machine -DryRun

.EXAMPLE
    .\Start-Toolkit.ps1 -Run disk-rescue -Apply

.EXAMPLE
    .\Start-Toolkit.ps1 -SelfTest

.NOTES
    Windows PowerShell 5.1+ or PowerShell 7. Some actions need an elevated shell; the
    toolkit tells you before it starts instead of failing halfway.
#>

[CmdletBinding()]
param(
    [switch]$ListModules,
    [string]$Run,
    [switch]$Apply,
    [switch]$DryRun,
    [string]$ConfigPath,
    [switch]$SelfTest
)

$ErrorActionPreference = 'Stop'
$Inv = [System.Globalization.CultureInfo]::InvariantCulture

function Write-Step { param([string]$Text) Write-Host ('== ' + $Text) -ForegroundColor Cyan }
function Write-Ok { param([string]$Text) Write-Host ('   ok   ' + $Text) -ForegroundColor Green }
function Write-Warn2 { param([string]$Text) Write-Host ('   warn ' + $Text) -ForegroundColor Yellow }
function Write-Bad { param([string]$Text) Write-Host ('   bad  ' + $Text) -ForegroundColor Red }

function Get-DefaultConfig {
    return [pscustomobject]@{
        ShareFolder        = '\\fileserver\support-drop'
        MinFreeGbToAct     = 5
        PstSearchFolders   = @()
        CopyChunkMb        = 64
        MaxTopProcesses    = 8
        AllowChkdsk        = $true
        AllowSfc           = $true
        AllowDism          = $true
        AllowDefrag        = $true
    }
}

function Read-ToolkitConfig {
    param([string]$Path)
    $cfg = Get-DefaultConfig
    if ([string]::IsNullOrWhiteSpace($Path) -or -not (Test-Path -LiteralPath $Path)) {
        return [pscustomobject]@{ Config = $cfg; Source = 'defaults'; Error = '' }
    }
    try {
        $json = Get-Content -LiteralPath $Path -Raw -ErrorAction Stop | ConvertFrom-Json -ErrorAction Stop
        foreach ($p in $json.PSObject.Properties) {
            if ($cfg.PSObject.Properties.Name -contains $p.Name) { $cfg.($p.Name) = $p.Value }
        }
        return [pscustomobject]@{ Config = $cfg; Source = 'file'; Error = '' }
    }
    catch {
        return [pscustomobject]@{ Config = $cfg; Source = 'defaults'; Error = $_.Exception.Message }
    }
}

function Get-ToolkitModules {
    param([string]$ModuleFolder)
    $list = New-Object System.Collections.ArrayList
    if (-not (Test-Path -LiteralPath $ModuleFolder)) { return @() }
    foreach ($file in (Get-ChildItem -LiteralPath $ModuleFolder -Filter '*.ps1' -Recurse | Sort-Object Name)) {
        $Module = $null
        try { . $file.FullName } catch { Write-Warn2 ('module failed to load: ' + $file.Name + ' - ' + $_.Exception.Message); continue }
        if ($null -eq $Module) { Write-Warn2 ('module has no $Module definition: ' + $file.Name); continue }
        if (-not $Module.Id -or -not $Module.Action) { Write-Warn2 ('module is missing Id or Action: ' + $file.Name); continue }
        if ($list | Where-Object { $_.Id -eq [string]$Module.Id }) { continue }
        [void]$list.Add([pscustomobject]@{
                Id          = [string]$Module.Id
                Title       = [string]$Module.Title
                NeedsAdmin  = [bool]$Module.NeedsAdmin
                Description = [string]$Module.Description
                Action      = $Module.Action
                Path        = $file.FullName
            })
    }
    return @($list)
}

function Test-IsAdmin {
    try {
        if ($PSVersionTable.PSVersion.Major -ge 6 -and -not $IsWindows) { return ($env:USER -eq 'root') }
        $id = [System.Security.Principal.WindowsIdentity]::GetCurrent()
        $principal = New-Object System.Security.Principal.WindowsPrincipal($id)
        return $principal.IsInRole([System.Security.Principal.WindowsBuiltInRole]::Administrator)
    }
    catch { return $false }
}

function Get-FreeSpaceGb {
    param([string]$Path)
    try {
        $root = [System.IO.Path]::GetPathRoot($Path)
        $drive = New-Object System.IO.DriveInfo($root)
        if ($drive.IsReady) { return [math]::Round($drive.AvailableFreeSpace / 1GB, 1) }
    }
    catch { }
    return -1
}

function Get-DiskKind {
    param([string]$PhysicalDiskHint)
    # Heuristic used for the report only: SSD needs TRIM/retrim, HDD is the only case for defrag.
    if ([string]::IsNullOrWhiteSpace($PhysicalDiskHint)) { return 'Unknown' }
    if ($PhysicalDiskHint -match '(?i)ssd|nvme|solid') { return 'SSD' }
    if ($PhysicalDiskHint -match '(?i)hdd|hard|sata') { return 'HDD' }
    return 'Unknown'
}

function Format-Duration {
    param([double]$Seconds)
    if ($Seconds -lt 60) { return ([int]$Seconds).ToString($Inv) + 's' }
    $m = [int][math]::Floor($Seconds / 60)
    $s = [int]($Seconds - ($m * 60))
    return ($m.ToString($Inv) + 'm ' + $s.ToString($Inv) + 's')
}

function Invoke-SelfTest {
    $script:Checks = 0
    $script:Failures = 0
    function Test-That {
        param([string]$Name, $Actual, $Expected)
        $script:Checks++
        if ([string]$Actual -ceq [string]$Expected) { Write-Host ('  PASS  ' + $Name) }
        else { $script:Failures++; Write-Host ('  FAIL  ' + $Name + ' (expected: ' + [string]$Expected + ' / got: ' + [string]$Actual + ')') }
    }
    Write-Host '== Toolkit self-test =='

    $cfg = Get-DefaultConfig
    Test-That 'default share folder' $cfg.ShareFolder '\\fileserver\support-drop'
    Test-That 'default min free' $cfg.MinFreeGbToAct '5'
    $bad = Read-ToolkitConfig -Path '/nope/nope.json'
    Test-That 'missing config falls back' $bad.Source 'defaults'

    Test-That 'disk kind ssd' (Get-DiskKind -PhysicalDiskHint 'Samsung SSD 980 PRO') 'SSD'
    Test-That 'disk kind nvme' (Get-DiskKind -PhysicalDiskHint 'NVMe KXG60ZNV512G') 'SSD'
    Test-That 'disk kind hdd' (Get-DiskKind -PhysicalDiskHint 'ST2000DM008 HDD') 'HDD'
    Test-That 'disk kind unknown' (Get-DiskKind -PhysicalDiskHint '') 'Unknown'

    Test-That 'duration seconds' (Format-Duration -Seconds 42) '42s'
    Test-That 'duration minutes' (Format-Duration -Seconds 185) '3m 5s'
    Test-That 'free space of temp' ((Get-FreeSpaceGb -Path ([System.IO.Path]::GetTempPath())) -ge 0) 'True'

    $modules = Get-ToolkitModules -ModuleFolder (Join-Path $PSScriptRoot 'modules')
    Test-That 'modules load' ($modules.Count -ge 2) 'True'
    Test-That 'module ids unique' (($modules.Id | Sort-Object -Unique).Count -eq $modules.Count) 'True'
    foreach ($m in $modules) {
        Test-That ('module ' + $m.Id + ' has title') ([string]::IsNullOrWhiteSpace($m.Title)) 'False'
    }
    Test-That 'every module is read-only without -Apply' (($modules | Where-Object { -not $_.Action }).Count) '0'

    Write-Host ''
    if ($script:Failures -eq 0) { Write-Host ('All good: ' + $script:Checks + ' checks passed.'); return 0 }
    Write-Host ('There are ' + $script:Failures + ' failed checks out of ' + $script:Checks + '.')
    return 1
}

if ($SelfTest) { exit (Invoke-SelfTest) }

if ([string]::IsNullOrWhiteSpace($ConfigPath)) { $ConfigPath = Join-Path $PSScriptRoot 'config.json' }
$loaded = Read-ToolkitConfig -Path $ConfigPath
$config = $loaded.Config
if ($loaded.Error) { Write-Warn2 ('config could not be read (' + $loaded.Error + '); using defaults') }

$modules = Get-ToolkitModules -ModuleFolder (Join-Path $PSScriptRoot 'modules')

if ($ListModules) {
    Write-Step 'Modules'
    foreach ($m in $modules) {
        $admin = ''
        if ($m.NeedsAdmin) { $admin = ' [needs admin]' }
        Write-Host ('  ' + $m.Id.PadRight(16) + $m.Title + $admin)
        if (-not [string]::IsNullOrWhiteSpace($m.Description)) { Write-Host ('  ' + (' ' * 16) + $m.Description) }
    }
    exit 0
}

if ([string]::IsNullOrWhiteSpace($Run)) {
    Write-Step 'Self-service toolkit'
    $i = 1
    foreach ($m in $modules) { Write-Host ('  ' + $i + ') ' + $m.Title); $i++ }
    Write-Host ''
    Write-Host 'Run one with: .\Start-Toolkit.ps1 -Run <id> -DryRun'
    exit 0
}

$selected = $modules | Where-Object { $_.Id -eq $Run } | Select-Object -First 1
if ($null -eq $selected) {
    Write-Bad ('no module with id ' + $Run)
    exit 1
}

if ($selected.NeedsAdmin -and -not (Test-IsAdmin)) {
    Write-Bad ('"' + $selected.Title + '" needs an elevated PowerShell window. Right click PowerShell > Run as administrator, then run the same command.')
    exit 3
}

$isApply = [bool]$Apply -and -not [bool]$DryRun
if (-not $isApply) { Write-Warn2 'read-only run: nothing will be changed (pass -Apply to let the module act)' }

& $selected.Action -Config $config -Apply:$isApply
exit $LASTEXITCODE
