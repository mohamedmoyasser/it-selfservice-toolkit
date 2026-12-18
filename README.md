# it-selfservice-toolkit

A small toolkit an employee can run without calling the helpdesk first: one menu, one module at a time, and every module diagnoses before it touches anything.

The rule that shapes the whole repo: **nothing changes without the user's confirmation, and nothing ever deletes user data.** Modules print what they found, print what they propose, and only act when started with `-Apply` — and then they ask before each step.

## Modules

| Id | What it does | Needs admin |
| --- | --- | --- |
| `disk-rescue` | Finds the newest Outlook data file (PST/OST) on a nearly full drive, copies it to a share folder, verifies the copy with SHA-256. **Never deletes the original.** | no |
| `slow-machine` | Diagnoses why a PC is slow (top processes, disk type, free space, uptime, pending reboot), then offers sfc, DISM, a read-only chkdsk scan, and the right disk optimisation: retrim on SSD, defrag only on HDD. | yes |

## Usage

```powershell
# What is installed here?
.\Start-Toolkit.ps1 -ListModules

# Read-only run: shows the diagnosis and the plan, changes nothing
.\Start-Toolkit.ps1 -Run disk-rescue -DryRun
.\Start-Toolkit.ps1 -Run slow-machine -DryRun

# Let the module act (it still asks before each step)
.\Start-Toolkit.ps1 -Run disk-rescue -Apply
.\Start-Toolkit.ps1 -Run slow-machine -Apply

# Logic self-test: no window, no admin, no network
.\Start-Toolkit.ps1 -SelfTest
```

Exit codes: `0` done, `1` unknown module, `2` destination not reachable, `3` needs an elevated shell, `4` Outlook is still running, `5` hash mismatch.

## disk-rescue, step by step

1. List every fixed drive below `MinFreeGbToAct` (default 5 GB).
2. Find PST/OST files in the Outlook profile (registry `PathToPersonalFolders`), `%LOCALAPPDATA%\Microsoft\Outlook`, `Documents\Outlook Files`, and any folder in `PstSearchFolders`.
3. Pick the newest file by last write time and show its size.
4. Refuse to continue while Outlook is running — a half-written PST is worse than a full disk.
5. With `-Apply`: create `<ShareFolder>\<ComputerName>`, copy the file, then compare SHA-256 of source and copy.
6. Report the copy path. The original stays where it is; freeing space inside Outlook is a separate, deliberate step that IT does with the user.

## slow-machine, step by step

Diagnosis is always read-only:

- system drive free and total
- disk type (SSD / HDD / unknown) from `Get-PhysicalDisk`
- uptime in days, and whether a reboot is already pending
- the top processes by memory with their CPU seconds
- whether RAMMap is installed (it is never downloaded by this toolkit)

Then a plan, then — only with `-Apply` — one Y/N question per step:

- `sfc /scannow`, and `DISM /Online /Cleanup-Image /RestoreHealth` only when sfc reports corruption
- `chkdsk <drive> /scan` (read-only scan: no repair, no reboot)
- `Optimize-Volume -ReTrim` on an SSD, `Optimize-Volume -Defrag` on an HDD, nothing at all when the disk type is unknown

Each heavy step is printed before it starts so the user knows it can take 10-30 minutes.

## What it prints

Real output:

```
PS> .\Start-Toolkit.ps1 -ListModules

== Modules
  disk-rescue     Free up space: copy the newest Outlook data file to a share folder
                  Finds PST/OST files on the low disk, copies the newest one to the share folder, verifies the hash. Never deletes anything.
  slow-machine    The PC is slow: find out why, then fix it step by step [needs admin]
                  Shows what is eating CPU, RAM and disk, then offers sfc, DISM, chkdsk scan and the right disk optimization for SSD or HDD.
```

```
PS> .\Start-Toolkit.ps1 -Run disk-rescue -DryRun

   warn read-only run: nothing will be changed (pass -Apply to let the module act)
== Disk rescue
   ok   no fixed drive is below 5 GB free - nothing to do
```

```
PS> .\Start-Toolkit.ps1 -SelfTest
...
All good: 15 checks passed.
```

## Configuration

`config.json` next to the script (copy `config.example.json`). Missing keys fall back to the defaults below.

```json
{
  "ShareFolder": "\\\\fileserver\\support-drop",
  "MinFreeGbToAct": 5,
  "PstSearchFolders": [],
  "MaxTopProcesses": 8,
  "AllowChkdsk": true,
  "AllowSfc": true,
  "AllowDism": true,
  "AllowDefrag": true
}
```

Sample paths use `fileserver` and `contoso` style names only. Put your real share in the config file on your network, not in this repository.

## Adding a module

Drop a file in `modules\`. It must define one `$Module` hashtable:

```powershell
$Module = @{
    Id          = 'temp-cleanup'
    Title       = 'Clear the temp folders'
    NeedsAdmin  = $false
    Description = 'Deletes files in %TEMP% older than 7 days.'
    Action      = { param($Config, [switch]$Apply) ... }
}
```

The toolkit loads every `modules\*.ps1`, checks it has `Id` and `Action`, lists it, and runs it with `-Config` and `-Apply`. A module that fails to load is reported and skipped; the rest still work.

## Self-test

```powershell
.\Start-Toolkit.ps1 -SelfTest
```

15 checks: config defaults and fallback, disk-type detection (SSD/NVMe/HDD/unknown), duration formatting, free-space reading, module loading, unique ids, and that every module exposes an Action. The module logic that needs real disks (copy, hash, sfc) is exercised by running the modules themselves in `-DryRun` first.

## Limits

- Windows only for the repair steps. The toolkit and its self-test also run on PowerShell 7 on other platforms, where the Windows-specific steps report "not available" instead of failing.
- `slow-machine` needs an elevated shell and says so before starting.
- `disk-rescue` copies; it never deletes, moves or compacts a PST.
- No network calls, no downloads, no telemetry.

## License

MIT. See [LICENSE](LICENSE).
