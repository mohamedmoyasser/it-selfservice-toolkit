<#
.SYNOPSIS
    Disk rescue: when a data drive is nearly full, copy the newest Outlook data file
    (PST/OST) to a share folder and verify the copy. Never deletes the original.

.DESCRIPTION
    Read-only by default: it reports the drive, the candidate file, the destination and
    the free space on both sides. With -Apply it copies the file, compares SHA-256 of
    source and copy, and only then reports that the copy is safe to use. Deleting the
    original is never done by this module; it only prints the suggestion.

    Outlook must not be writing to the file while it is copied. The module checks for
    running Outlook processes and refuses to copy until they are closed by the user.
#>

$Module = @{
    Id          = 'disk-rescue'
    Title       = 'Free up space: copy the newest Outlook data file to a share folder'
    NeedsAdmin  = $false
    Description = 'Finds PST/OST files on the low disk, copies the newest one to the share folder, verifies the hash. Never deletes anything.'
    Action      = {
        param($Config, [switch]$Apply)

        $pstExtensions = @('.pst', '.ost')

        function Get-PstCandidates {
            param($Config)
            $found = New-Object System.Collections.ArrayList
            $seen = @{}
            $roots = New-Object System.Collections.ArrayList
            if ($Config.PstSearchFolders) { foreach ($f in $Config.PstSearchFolders) { [void]$roots.Add($f) } }
            if (-not [string]::IsNullOrWhiteSpace($env:LOCALAPPDATA)) { [void]$roots.Add((Join-Path $env:LOCALAPPDATA 'Microsoft\Outlook')) }
            if (-not [string]::IsNullOrWhiteSpace($env:USERPROFILE)) { [void]$roots.Add((Join-Path $env:USERPROFILE 'Documents\Outlook Files')) }
            if (Test-Path -LiteralPath 'HKCU:\Software\Microsoft\Office') {
                foreach ($ver in @('16.0', '15.0', '14.0', '12.0')) {
                    $root = 'HKCU:\Software\Microsoft\Office\' + $ver + '\Outlook\Profiles'
                    if (-not (Test-Path -LiteralPath $root)) { continue }
                    $items = @()
                    try { $items = Get-ChildItem -LiteralPath $root -Recurse -ErrorAction SilentlyContinue } catch { $items = @() }
                    foreach ($item in $items) {
                        $props = $null
                        try { $props = Get-ItemProperty -LiteralPath $item.PSPath -ErrorAction SilentlyContinue } catch { continue }
                        if ($null -eq $props) { continue }
                        foreach ($p in $props.PSObject.Properties) {
                            if ($p.Name -eq 'PathToPersonalFolders' -and $p.Value) {
                                $dir = Split-Path -Parent ([string]$p.Value)
                                if ($dir) { [void]$roots.Add($dir) }
                            }
                        }
                    }
                }
            }
            foreach ($r in $roots) {
                if ([string]::IsNullOrWhiteSpace($r)) { continue }
                if (-not (Test-Path -LiteralPath $r)) { continue }
                foreach ($ext in $pstExtensions) {
                    $files = @()
                    try { $files = Get-ChildItem -LiteralPath $r -Filter ('*' + $ext) -File -ErrorAction SilentlyContinue } catch { $files = @() }
                    foreach ($f in $files) {
                        $key = $f.FullName.ToLowerInvariant()
                        if ($seen.ContainsKey($key)) { continue }
                        $seen[$key] = $true
                        [void]$found.Add($f)
                    }
                }
            }
            return @($found)
        }

        function Select-NewestFile {
            param([object[]]$Files)
            if (-not $Files -or $Files.Count -eq 0) { return $null }
            return ($Files | Sort-Object -Property LastWriteTime -Descending | Select-Object -First 1)
        }

        function Get-LowDrives {
            param([double]$MinFreeGb)
            $out = New-Object System.Collections.ArrayList
            foreach ($d in [System.IO.DriveInfo]::GetDrives()) {
                if ($d.DriveType -ne [System.IO.DriveType]::Fixed) { continue }
                if (-not $d.IsReady) { continue }
                $freeGb = [math]::Round($d.AvailableFreeSpace / 1GB, 1)
                if ($freeGb -lt $MinFreeGb) { [void]$out.Add([pscustomobject]@{ Name = $d.Name; FreeGb = $freeGb }) }
            }
            return @($out)
        }

        function Test-OutlookRunning {
            $names = @('OUTLOOK')
            foreach ($p in (Get-Process -ErrorAction SilentlyContinue)) {
                if ($names -contains $p.ProcessName.ToUpperInvariant()) { return $true }
            }
            return $false
        }

        function Get-FileHash256 {
            param([string]$Path)
            if ($IsWindows -eq $false) { return (Get-FileHash -LiteralPath $Path -Algorithm SHA256).Hash }
            return (Get-FileHash -LiteralPath $Path -Algorithm SHA256).Hash
        }

        Write-Step 'Disk rescue'

        $low = Get-LowDrives -MinFreeGb ([double]$Config.MinFreeGbToAct)
        if ($low.Count -eq 0) {
            Write-Ok ('no fixed drive is below ' + $Config.MinFreeGbToAct + ' GB free - nothing to do')
            return 0
        }
        foreach ($d in $low) { Write-Warn2 ('drive ' + $d.Name + ' has ' + $d.FreeGb + ' GB free') }

        $files = Get-PstCandidates -Config $Config
        if ($files.Count -eq 0) {
            Write-Warn2 'no PST or OST file found (Outlook profile, Documents\Outlook Files and the configured folders were searched)'
            return 0
        }
        $newest = Select-NewestFile -Files $files
        $sizeGb = [math]::Round($newest.Length / 1GB, 2)
        Write-Host ('   newest data file : ' + $newest.FullName)
        Write-Host ('   size             : ' + $sizeGb + ' GB, last write ' + $newest.LastWriteTime.ToString('yyyy-MM-dd HH:mm'))

        $share = [string]$Config.ShareFolder
        $destDir = Join-Path $share ([System.Environment]::MachineName)
        Write-Host ('   destination      : ' + $destDir)
        if (-not (Test-Path -LiteralPath $share)) {
            Write-Bad ('the share folder is not reachable: ' + $share + ' - connect to the network or fix ShareFolder in config.json')
            return 2
        }

        if (Test-OutlookRunning) {
            Write-Bad 'Outlook is running. Close Outlook completely, then run this again. Nothing was copied.'
            return 4
        }

        if (-not $Apply) {
            Write-Step 'Plan (read-only)'
            Write-Host '   1) create the destination folder if needed'
            Write-Host ('   2) copy ' + $newest.Name + ' (' + $sizeGb + ' GB) with a progress log')
            Write-Host '   3) compare SHA-256 of the source and the copy'
            Write-Host '   4) print the copy path for the user and the IT team'
            Write-Host '   The original file is NOT deleted. Run again with -Apply to do it.'
            return 0
        }

        if (-not (Test-Path -LiteralPath $destDir)) { New-Item -ItemType Directory -Path $destDir -Force | Out-Null }
        $target = Join-Path $destDir $newest.Name
        if (Test-Path -LiteralPath $target) {
            $target = Join-Path $destDir (([System.IO.Path]::GetFileNameWithoutExtension($newest.Name)) + '-' + (Get-Date).ToString('yyyyMMdd-HHmmss') + $newest.Extension)
        }

        Write-Step ('copying ' + $sizeGb + ' GB')
        $started = Get-Date
        Copy-Item -LiteralPath $newest.FullName -Destination $target -Force
        $took = Format-Duration -Seconds ((Get-Date) - $started).TotalSeconds
        Write-Ok ('copied in ' + $took)

        Write-Step 'verifying'
        $srcHash = Get-FileHash256 -Path $newest.FullName
        $dstHash = Get-FileHash256 -Path $target
        if ($srcHash -ne $dstHash) {
            Write-Bad 'hashes differ - the copy is not usable. Keep the original, tell IT.'
            return 5
        }
        Write-Ok 'SHA-256 matches'
        Write-Host ('   copy: ' + $target)
        Write-Host '   The original file is still in place. Once IT confirms the copy, the user can close Outlook and free space in Outlook itself.'
        return 0
    }
}
