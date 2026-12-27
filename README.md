# Export-MspEolInventory.ps1

Offline, read-only PowerShell script that turns an **RMM device export** (NinjaOne, Datto RMM, ConnectWise Automate, or any CSV with comparable columns) into a clean **Windows Server 2016 end-of-support inventory** plus hardware details, ready for a client QBR or a CFO refresh quote.

- **Windows Server 2016 end of support: `2027-01-12`** (Microsoft published date, last monthly update). The script flags every Server 2016 device with days remaining and a risk bucket (`EXPIRED`, `<=90d`, `<=180d`, `<=365d`, `>365d`).
- **License:** MIT (see below).
- **Privacy:** zero network calls, zero telemetry, zero admin rights, never modifies the input file.

## Why it exists

MSPs that already pay for an RMM (NinjaOne / Datto / ConnectWise) already have the raw data needed to answer *"what does a Server 2016 refresh cost across three years?"*. This script extracts that inventory offline; if you want the client-facing 3-year CapEx proposal, [MspAssetPitchPDF](https://msp-lifecycle.auditchecktools.com) does that in the browser with the same CSV.

## Quick start

```powershell
# 1. Export devices to CSV from your RMM (read-only report export)
# 2. Run the script (no admin required)
.\Export-MspEolInventory.ps1 -InputPath .\ninjaone_devices.csv

# Only Server 2016 rows, custom output folder, fixed reference date
.\Export-MspEolInventory.ps1 -InputPath .\datto_rmm_audit.csv -OutputDir .\out -Server2016Only -AsOf 2026-12-26

# Check syntax only / inspect parameters
Get-Help .\Export-MspEolInventory.ps1 -Detailed
```

If your workstation blocks local scripts:

```powershell
Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass
.\Export-MspEolInventory.ps1 -InputPath .\connectwise_automate.csv
```

## Parameters

| Parameter | Default | Meaning |
| --- | --- | --- |
| `-InputPath` | *(required)* | CSV export from your RMM (UTF-8 or Windows-1252, comma or semicolon). |
| `-OutputDir` | `.\eol-inventory-output` | Where the inventory CSV + JSON summary are written. |
| `-EolDate` | `2027-01-12` | Windows Server 2016 end-of-support date. |
| `-AsOf` | today | Reference date (`yyyy-MM-dd`) for days-until-EOL. |
| `-Server2016Only` | off | Output only devices detected as Windows Server 2016. |

## Column auto-detection

| Field | Recognised headers (examples) |
| --- | --- |
| Hostname | `Device Name`, `Hostname`, `Computer`, `System Name`, `Node`, `Name` |
| OS | `Operating System`, `OS`, `OS Name`, `Platform` |
| OS version / build | `OS Version`, `Version`, `Build`, `Build Number` |
| CPU | `CPU`, `CPU Model`, `Processor`, `Processor Name` |
| Memory | `Memory`, `RAM`, `Total Memory`, `Memory (GB)` (auto-converts MB/GB/TB) |
| Disk | `Disk`, `Total Disk`, `Hard Drive Size`, `Storage` (auto-converts) |
| Hardware | `Manufacturer`, `Model`, `Serial Number` / `Service Tag`, `IP Address`, `Domain`, `Last Seen` |

Server 2016 detection matches `Server 2016`, `Windows Server` + `1607`, `Windows Server` + build `14393`, or `10.0.14393`.

## Output

- `msp-eol-inventory_<timestamp>.csv` — one row per device: hostname, RMM source, OS, `IsServer2016`, `EolDate`, `DaysUntilEol`, `EolBucket`, CPU, memory GB, disk GB, manufacturer, model, serial, IP, domain, last seen.
- `msp-eol-summary_<timestamp>.json` — counts, bucket breakdown, mapped columns, RMM fingerprint, `network_calls: 0`, `telemetry: "none"`.

## Privacy / safety guarantees (verifiable)

```powershell
# No network or telemetry cmdlets anywhere in the script:
Select-String -Path .\Export-MspEolInventory.ps1 -Pattern 'Invoke-WebRequest|Invoke-RestMethod|WebClient|HttpClient|Net\.Sockets|Send-MailMessage|Write-EventLog'
# Expected: no output
```

- Uses only `Import-Csv`, `Get-Content`, `Export-Csv`, `ConvertTo-Json`, `Set-Content`, `New-Item`.
- Opens the input file read-only (`Import-Csv -LiteralPath`), never writes back.
- No `Start-Process`, no registry writes, no service changes, no elevation prompt.

## Included samples (self-test)

| File | Simulated RMM | Rows | Server 2016 detected |
| --- | --- | --- | --- |
| `samples/ninjaone_devices.csv` | NinjaOne (`Node Class`, `Last Contact`) | 3 | 1 |
| `samples/datto_rmm_audit.csv` | Datto RMM (`Hard Drive Size`, `Service Tag`, `Last Audit`) | 2 | 1 |
| `samples/connectwise_automate.csv` | ConnectWise Automate (`Computer`, `Location`, `Last Contact`) | 2 | 2 |

## License

MIT License

Copyright (c) 2026 AuditCheckTools

Permission is hereby granted, free of charge, to any person obtaining a copy of this software and associated documentation files (the "Software"), to deal in the Software without restriction, including without limitation the rights to use, copy, modify, merge, publish, distribute, sublicense, and/or sell copies of the Software, and to permit persons to whom the Software is furnished to do so, subject to the following conditions:

The above copyright notice and this permission notice shall be included in all copies or substantial portions of the Software.

THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY, FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM, OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE SOFTWARE.

Windows, Windows Server, NinjaOne, Datto, ConnectWise and other marks are property of their respective owners. This project is independent and not affiliated with or endorsed by any of them.
