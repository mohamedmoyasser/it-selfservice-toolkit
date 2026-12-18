<#
.SYNOPSIS
    "The PC is slow": diagnose first, then offer the repairs one by one, each with a
    confirmation. Nothing heavy starts on its own.

.DESCRIPTION
    Diagnosis (always read-only): top processes by memory and CPU, disk type and free
    space, uptime, pending reboot, whether the system files check is due.

    Proposed actions (only with -Apply, and each asks Y/N):
      - sfc /scannow, and DISM /RestoreHealth when sfc reports corruption
      - chkdsk in scan mode on the system drive (no repair, no reboot)
      - SSD: Optimize-Volume -ReTrim. HDD: Optimize-Volume -Defrag
      - RAMMap: only reports whether it is installed; it is never downloaded

    Nothing here formats a disk, deletes user files or changes storage settings.
#>

$Module = @{
    Id          = 'slow-machine'
    Title       = 'The PC is slow: find out why, then fix it step by step'
    NeedsAdmin  = $true
    Description = 'Shows what is eating CPU, RAM and disk, then offers sfc, DISM, chkdsk scan and the right disk optimization for SSD or HDD.'
    Action      = {
        param($Config, [switch]$Apply)

        function Get-TopProcesses {
            param([int]$Count = 8)
            $procs = Get-Process -ErrorAction SilentlyContinue | Where-Object { $_.Id -ne 0 }
            $byMem = @($procs | Sort-Object -Property WorkingSet64 -Descending | Select-Object -First $Count)
            $rows = foreach ($p in $byMem) {
                [pscustomobject]@{
                    Name    = $p.ProcessName
                    Id      = $p.Id
                    MemMB   = [math]::Round($p.WorkingSet64 / 1MB, 0)
                    CpuSec  = [math]::Round(($p.CPU), 0)
                }
            }
            return @($rows)
        }

        function Get-SystemDriveInfo {
            $root = [System.IO.Path]::GetPathRoot($env:SystemRoot)
            $d = New-Object System.IO.DriveInfo($root)
            return [pscustomobject]@{
                Root   = $root
                FreeGb = [math]::Round($d.AvailableFreeSpace / 1GB, 1)
                TotalGb = [math]::Round($d.TotalSize / 1GB, 1)
            }
        }

        function Get-PhysicalDiskKind {
            param([string]$Root)
            try {
                $disk = Get-PhysicalDisk -ErrorAction Stop | Select-Object -First 1
                return (Get-DiskKind -PhysicalDiskHint ([string]$disk.MediaType + ' ' + [string]$disk.Model))
            }
            catch { return 'Unknown' }
        }

        function Get-UptimeDays {
            try {
                $os = Get-CimInstance -ClassName Win32_OperatingSystem -ErrorAction Stop
                return [math]::Round(((Get-Date) - $os.LastBootUpTime).TotalDays, 1)
            }
            catch { return -1 }
        }

        function Test-PendingReboot {
            $keys = @(
                'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Component Based Servicing\RebootPending',
                'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\WindowsUpdate\Auto Update\RebootRequired'
            )
            foreach ($k in $keys) { if (Test-Path -LiteralPath $k) { return $true } }
            return $false
        }

        function Test-RammapInstalled {
            $paths = @(
                (Join-Path $env:ProgramFiles 'RAMMap\RAMMap.exe'),
                (Join-Path ${env:ProgramFiles(x86)} 'RAMMap\RAMMap.exe')
            )
            foreach ($p in $paths) { if ($p -and (Test-Path -LiteralPath $p)) { return $p } }
            return ''
        }

        function Get-ActionPlan {
            param($DiskKind, $FreeGb, [bool]$PendingReboot, [double]$UptimeDays)
            $plan = New-Object System.Collections.ArrayList
            if ($FreeGb -lt 15) { [void]$plan.Add('Low free space on the system drive - clear temp files and move data before anything else') }
            [void]$plan.Add('Check system files: sfc /scannow (DISM /RestoreHealth only if sfc reports corruption)')
            [void]$plan.Add('Check the disk surface: chkdsk <drive> /scan (read-only scan, no repair, no reboot)')
            if ($DiskKind -eq 'SSD') { [void]$plan.Add('Optimize-Volume -ReTrim on the system drive (SSD: retrim, never defrag)') }
            elseif ($DiskKind -eq 'HDD') { [void]$plan.Add('Optimize-Volume -Defrag on the system drive (HDD)') }
            else { [void]$plan.Add('Disk type unknown - no optimization will be run until it is known') }
            if ($UptimeDays -ge 7) { [void]$plan.Add('The machine has been up for ' + $UptimeDays + ' days - a restart is part of the fix') }
            if ($PendingReboot) { [void]$plan.Add('A reboot is already pending - finish it before diagnosing further') }
            return @($plan)
        }

        Write-Step 'Diagnosis'
        $drive = Get-SystemDriveInfo
        Write-Host ('   system drive : ' + $drive.Root + ' ' + $drive.FreeGb + ' GB free of ' + $drive.TotalGb + ' GB')
        $kind = Get-PhysicalDiskKind -Root $drive.Root
        Write-Host ('   disk type    : ' + $kind)
        $uptime = Get-UptimeDays
        if ($uptime -ge 0) { Write-Host ('   uptime       : ' + $uptime + ' days') }
        $pending = Test-PendingReboot
        Write-Host ('   pending reboot: ' + $pending)

        Write-Step ('top ' + $Config.MaxTopProcesses + ' processes by memory')
        $top = Get-TopProcesses -Count ([int]$Config.MaxTopProcesses)
        $top | Format-Table -AutoSize Name, Id, MemMB, CpuSec | Out-String | Write-Host

        $rammap = Test-RammapInstalled
        if ([string]::IsNullOrWhiteSpace($rammap)) {
            Write-Warn2 'RAMMap is not installed. If IT wants working-set cleanup, RAMMap must be downloaded from Microsoft by IT; this toolkit does not download it.'
        }
        else { Write-Ok ('RAMMap found: ' + $rammap) }

        Write-Step 'Plan'
        $i = 1
        foreach ($step in (Get-ActionPlan -DiskKind $kind -FreeGb $drive.FreeGb -PendingReboot $pending -UptimeDays $uptime)) {
            Write-Host ('   ' + $i + ') ' + $step); $i++
        }

        if (-not $Apply) {
            Write-Warn2 'read-only: no repair was started. Run again with -Apply to be offered each step with a Y/N question.'
            return 0
        }

        function Read-YesNo {
            param([string]$Question)
            $answer = Read-Host ($Question + ' [y/N]')
            return ($answer -match '^(?i)y(es)?$')
        }

        Write-Step 'Repairs (each one asks first)'
        if ($Config.AllowSfc -and (Read-YesNo 'Run sfc /scannow now? It can take 10-30 minutes.')) {
            Write-Host '   running sfc /scannow ...'
            $sfc = & sfc.exe /scannow
            $sfc | Out-String | Write-Host
            if (($sfc | Out-String) -match 'did not find any integrity violations') { Write-Ok 'sfc found no problems' }
            else {
                Write-Warn2 'sfc reported something - DISM may be needed'
                if ($Config.AllowDism -and (Read-YesNo 'Run DISM /Online /Cleanup-Image /RestoreHealth now?')) {
                    Write-Host '   running DISM ...'
                    & dism.exe /Online /Cleanup-Image /RestoreHealth | Out-String | Write-Host
                }
            }
        }
        if (Read-YesNo 'Run a read-only disk scan (chkdsk <drive> /scan)? No repair, no reboot.') {
            & chkdsk.exe $drive.Root /scan | Out-String | Write-Host
        }
        if ($kind -eq 'SSD' -and $Config.AllowDefrag -and (Read-YesNo 'Retrim the SSD (Optimize-Volume -ReTrim)?')) {
            & Optimize-Volume -DriveLetter $drive.Root.Substring(0, 1) -ReTrim -Verbose | Out-String | Write-Host
        }
        elseif ($kind -eq 'HDD' -and $Config.AllowDefrag -and (Read-YesNo 'Defragment the HDD (Optimize-Volume -Defrag)?')) {
            & Optimize-Volume -DriveLetter $drive.Root.Substring(0, 1) -Defrag -Verbose | Out-String | Write-Host
        }
        Write-Ok 'done'
        return 0
    }
}
