<#
.SYNOPSIS
    Printers: spooler, printers en drivers, standaardprinter, vastgelopen jobs,
    bereikbaarheid van TCP/IP-printers en recente PrintService-fouten.
#>
[CmdletBinding()]
param([string]$Melding = "", [switch]$Vraag, [switch]$GeenKlembord)

. (Join-Path $PSScriptRoot 'lib\TriageCommon.ps1')
Start-Report -Titel "PRINTER-RAPPORT" -Melding $Melding -Vraag:$Vraag

Add-Section "Spooler"
Invoke-Check "Spooler" {
    $svc = Get-Service -Name Spooler
    Add-Line "  Status       : $($svc.Status) (opstarttype $($svc.StartType))"
    if ($svc.Status -ne 'Running') { Add-Warn "Print Spooler draait niet." }
    $spool = "$env:SystemRoot\System32\spool\PRINTERS"
    $files = Get-ChildItem $spool -File -ErrorAction SilentlyContinue
    if ($files) {
        Add-Line "  Spoolmap     : $(@($files).Count) bestand(en), oudste $((($files | Sort-Object LastWriteTime | Select-Object -First 1).LastWriteTime).ToString('yyyy-MM-dd HH:mm'))"
    }
}

Add-Section "Standaardprinter"
Invoke-Check "Default" {
    $def = Get-CimInstance Win32_Printer -Filter 'Default=TRUE' -ErrorAction SilentlyContinue
    Add-Line "  Standaard    : $(if ($def) { $def.Name } else { 'geen' })"
    $legacy = (Get-ItemProperty 'HKCU:\Software\Microsoft\Windows NT\CurrentVersion\Windows' -ErrorAction SilentlyContinue).LegacyDefaultPrinterMode
    $managed = if ($legacy -eq 1) { 'nee (gebruiker kiest zelf)' } else { 'ja (wisselt naar laatst gebruikte printer)' }
    Add-Line "  Windows beheert standaard: $managed"
}

Add-Section "Printers"
$tcpPorts = @{}
Invoke-Check "Poorten" {
    Get-PrinterPort -ErrorAction SilentlyContinue | Where-Object { $_.PrinterHostAddress } | ForEach-Object {
        $script:tcpPorts[$_.Name] = @{ Host = $_.PrinterHostAddress; Port = $_.PortNumber }
    }
}
Invoke-Check "Printers" {
    $printers = Get-Printer -ErrorAction Stop
    if (-not $printers) { Add-Line "  Geen printers."; return }
    foreach ($p in $printers | Sort-Object Name) {
        $jobs = @(Get-PrintJob -PrinterObject $p -ErrorAction SilentlyContinue)
        Add-Line "  $($p.Name)"
        Add-Line "      Driver: $($p.DriverName) | Poort: $($p.PortName) | Type: $($p.Type) | Status: $($p.PrinterStatus) | Jobs: $($jobs.Count)"
        if ($jobs.Count) {
            $oldest = $jobs | Sort-Object SubmittedTime | Select-Object -First 1
            $age = [math]::Round(((Get-Date) - $oldest.SubmittedTime).TotalMinutes)
            if ($age -gt 15) { Add-Warn "$($p.Name): job staat al $age min in de wachtrij ('$($oldest.DocumentName)')." }
        }
        if ($p.PrinterStatus -match 'Error|Offline|PaperJam|PaperOut|TonerLow|NoToner') { Add-Warn "$($p.Name) meldt status $($p.PrinterStatus)." }
        if ($tcpPorts.ContainsKey($p.PortName)) {
            $t = $tcpPorts[$p.PortName]
            $port = if ($t.Port) { [int]$t.Port } else { 9100 }
            $ok = Test-TcpPort $t.Host $port 1500
            Add-Line "      Netwerk: $($t.Host):$port -> $(if ($ok) { 'bereikbaar' } else { 'NIET BEREIKBAAR' })"
            if (-not $ok) { Add-Warn "$($p.Name) ($($t.Host):$port) niet bereikbaar: uit, ander IP of ander VLAN?" }
        }
    }
}

Add-Section "PrintService-fouten laatste 7 dagen"
Invoke-Check "Eventlog" {
    $ev = Get-WinEvent -FilterHashtable @{ LogName = 'Microsoft-Windows-PrintService/Admin'; Level = 1, 2, 3; StartTime = (Get-Date).AddDays(-7) } -MaxEvents 200 -ErrorAction SilentlyContinue
    if (-not $ev) { Add-Line "  Geen fouten of waarschuwingen."; return }
    $ev | Group-Object Id | Sort-Object Count -Descending | Select-Object -First 5 | ForEach-Object {
        $first = $_.Group[0]
        $msg = if ($first.Message) { ($first.Message -split "`r?`n")[0] } else { '(geen tekst)' }
        if ($msg.Length -gt 90) { $msg = $msg.Substring(0, 87) + '...' }
        Add-Line ("  {0,3}x ID {1}: {2}" -f $_.Count, $first.Id, $msg)
    }
}

Complete-Report -Naam 'printers' -GeenKlembord:$GeenKlembord
