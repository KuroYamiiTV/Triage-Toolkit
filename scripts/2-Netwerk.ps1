<#
.SYNOPSIS
    Netwerk in de diepte: adapters, wifi-signaal, latency/packet loss, DNS per server,
    proxy, VPN en klokafwijking (Kerberos/M365-login faalt bij > 5 min verschil).
#>
[CmdletBinding()]
param([string]$Melding = "", [switch]$Vraag, [switch]$GeenKlembord)

. (Join-Path $PSScriptRoot 'lib\TriageCommon.ps1')
Start-Report -Titel "NETWERK-RAPPORT" -Melding $Melding -Vraag:$Vraag

$gateway = $null
$dnsServers = @()

Add-Section "Adapters"
Invoke-Check "Adapters" {
    Get-NetAdapter | Where-Object { $_.Status -ne 'Not Present' } | Sort-Object Status | ForEach-Object {
        Add-Line ("  {0,-28} {1,-12} {2,-10} {3}" -f $_.Name, $_.Status, $_.LinkSpeed, $_.InterfaceDescription)
    }
    $cfg = Get-NetIPConfiguration | Where-Object { $_.IPv4DefaultGateway -and $_.NetAdapter.Status -eq 'Up' } | Select-Object -First 1
    if ($cfg) {
        $script:gateway = ($cfg.IPv4DefaultGateway | Select-Object -First 1).NextHop
        $script:dnsServers = @(($cfg.DNSServer | Where-Object AddressFamily -eq 2).ServerAddresses)
        $prof = Get-NetConnectionProfile -InterfaceIndex $cfg.InterfaceIndex -ErrorAction SilentlyContinue
        Add-Line ""
        Add-Line "  Primair      : $($cfg.InterfaceAlias), gateway $script:gateway"
        if ($prof) {
            Add-Line "  Profiel      : $($prof.Name) ($($prof.NetworkCategory))"
            if ($prof.NetworkCategory -eq 'Public') { Add-Warn "Netwerkprofiel is Public: bestandsdeling/printers kunnen door firewall geblokkeerd worden." }
        }
    } else { Add-Warn "Geen actieve adapter met default gateway." }
}

Add-Section "Wifi"
Invoke-Check "Wifi" {
    $out = & netsh.exe wlan show interfaces 2>$null
    $ssid = $out | Select-String -Pattern '^\s*SSID\s*:\s*(.+)$' | Select-Object -First 1
    if (-not $ssid) { Add-Line "  Geen actieve wifi-verbinding (of geen wifi-adapter)."; return }
    # Labels verschillen per taal (Signal/Signaal), dus op het %-teken matchen.
    $sig  = $out | Select-String -Pattern '^\s*Sig\w*\s*:\s*(\d+)%' | Select-Object -First 1
    $band = $out | Select-String -Pattern '^\s*(Band|Radio type|Type radio)\s*:\s*(.+)$' | Select-Object -First 1
    $chan = $out | Select-String -Pattern '^\s*(Channel|Kanaal)\s*:\s*(\d+)' | Select-Object -First 1
    Add-Line "  SSID         : $($ssid.Matches[0].Groups[1].Value.Trim())"
    if ($sig) {
        $pct = [int]$sig.Matches[0].Groups[1].Value
        Add-Line "  Signaal      : $pct%"
        if ($pct -lt 50) { Add-Warn "Zwak wifi-signaal ($pct%): dichter bij access point of kabel proberen." }
    }
    if ($band) { Add-Line "  Radio/band   : $($band.Matches[0].Groups[2].Value.Trim())" }
    if ($chan) { Add-Line "  Kanaal       : $($chan.Matches[0].Groups[2].Value.Trim())" }
}

Add-Section "Latency en packet loss (10 pings)"
Invoke-Check "Ping" {
    $targets = @()
    if ($gateway) { $targets += $gateway }
    $targets += '1.1.1.1', '8.8.8.8'
    foreach ($t in $targets) {
        $p = Get-PingStats $t 10
        $lossPct = [math]::Round(100 * $p.Lost / $p.Sent)
        $res = if ($p.AvgMs -ne $null) { "gem $($p.AvgMs) ms, max $($p.MaxMs) ms, verlies $lossPct%" } else { "geen antwoord" }
        Add-Line ("  {0,-16}: {1}" -f $t, $res)
        if ($lossPct -ge 10 -and $lossPct -lt 100) { Add-Warn "Packet loss naar $t ($lossPct%)." }
        if ($t -eq $gateway -and $p.AvgMs -gt 20) { Add-Warn "Hoge latency naar eigen gateway ($($p.AvgMs) ms): lokaal netwerk/wifi verdacht." }
    }
}

Add-Section "DNS per server (login.microsoftonline.com)"
Invoke-Check "DNS" {
    $servers = @(@($dnsServers) + '1.1.1.1' | Select-Object -Unique)
    foreach ($s in $servers) {
        try {
            $sw = [Diagnostics.Stopwatch]::StartNew()
            Resolve-DnsName -Name 'login.microsoftonline.com' -Server $s -DnsOnly -QuickTimeout | Out-Null
            $sw.Stop()
            Add-Line ("  {0,-16}: OK ({1} ms)" -f $s, $sw.ElapsedMilliseconds)
        } catch {
            Add-Line ("  {0,-16}: MISLUKT" -f $s)
            if ($s -ne '1.1.1.1') { Add-Warn "Ingestelde DNS-server $s beantwoordt geen queries." }
        }
    }
}

Add-Section "Proxy en VPN"
Invoke-Check "Proxy" {
    $ie = Get-ItemProperty 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Internet Settings' -ErrorAction SilentlyContinue
    $userProxy = if ($ie.ProxyEnable -eq 1) { $ie.ProxyServer } else { 'uit' }
    Add-Line "  Gebruiker    : proxy $userProxy"
    if ($ie.AutoConfigURL) { Add-Line "  PAC-bestand  : $($ie.AutoConfigURL)" }
    $wh = (& netsh.exe winhttp show proxy 2>$null | Where-Object { $_ -match '\S' } | Select-Object -Last 1)
    if ($wh) { Add-Line "  WinHTTP      : $($wh.Trim())" }
}
Invoke-Check "VPN" {
    $vpnAdapters = Get-NetAdapter | Where-Object { $_.InterfaceDescription -match 'VPN|TAP|WireGuard|Fortinet|AnyConnect|GlobalProtect|Wintun|PANGP|Zscaler' }
    if ($vpnAdapters) {
        foreach ($v in $vpnAdapters) { Add-Line "  VPN-adapter  : $($v.InterfaceDescription) ($($v.Status))" }
    } else { Add-Line "  VPN-adapter  : geen gevonden" }
    $vpn = Get-VpnConnection -ErrorAction SilentlyContinue
    foreach ($c in $vpn) { Add-Line "  Windows VPN  : $($c.Name) ($($c.ConnectionStatus))" }
}

Add-Section "Tijd"
Invoke-Check "Tijd" {
    # Vergelijk lokale klok met de Date-header van Microsoft (HEAD-request, geen data verstuurd).
    $req = [System.Net.HttpWebRequest]::Create('https://login.microsoftonline.com/')
    $req.Method = 'HEAD'; $req.Timeout = 5000; $req.AllowAutoRedirect = $false
    try { $resp = $req.GetResponse() } catch [System.Net.WebException] { $resp = $_.Exception.Response }
    if (-not $resp) { Add-Line "  Kon servertijd niet ophalen."; return }
    # 'r' = RFC1123 met InvariantCulture; [datetime]::Parse faalt op Engelse dagnamen in NL-Windows.
    $serverTime = [DateTimeOffset]::ParseExact($resp.Headers['Date'], 'r', [Globalization.CultureInfo]::InvariantCulture).UtcDateTime
    $resp.Close()
    $skew = [math]::Round(((Get-Date).ToUniversalTime() - $serverTime).TotalSeconds)
    Add-Line "  Afwijking    : $skew s t.o.v. Microsoft"
    $src = (& w32tm.exe /query /source 2>$null | Select-Object -First 1)
    if ($LASTEXITCODE -ne 0 -or $src -match '0x8') { Add-Line "  Tijdbron     : W32Time-service niet gestart (normaal op een losse pc; start bij synchronisatie)" }
    elseif ($src) { Add-Line "  Tijdbron     : $($src.Trim())" }
    if ([math]::Abs($skew) -gt 120) { Add-Warn "Klok wijkt $skew s af: login/Kerberos/MFA kunnen falen." }
}

Complete-Report -Naam 'netwerk' -GeenKlembord:$GeenKlembord
