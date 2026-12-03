<#
.SYNOPSIS
    Basis-triage van een werkplek: systeem, netwerk, M365, Entra ID, Office, OneDrive, schijf, eventlog.
.EXAMPLE
    .\1-Triage.ps1 -Melding "Outlook blijft hangen op 'Verbinding maken'"
#>
[CmdletBinding()]
param([string]$Melding = "", [switch]$Vraag, [switch]$GeenKlembord)

. (Join-Path $PSScriptRoot 'lib\TriageCommon.ps1')
Start-Report -Titel "TRIAGE-RAPPORT" -Melding $Melding -Vraag:$Vraag

# ---------------------------------------------------------------- Systeem
Add-Section "Systeem"
Invoke-Check "Systeem" {
    $os = Get-CimInstance Win32_OperatingSystem
    $cs = Get-CimInstance Win32_ComputerSystem
    $nt = Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion'
    $uptime = (Get-Date) - $os.LastBootUpTime

    # Bij RMM/remote support draait het script vaak als SYSTEM; dit geeft de echte ingelogde gebruiker.
    $loggedOn = if ($cs.UserName) { $cs.UserName } else { "(geen interactieve gebruiker)" }

    Add-Line "  Ingelogd     : $loggedOn"
    Add-Line "  Model        : $($cs.Manufacturer) $($cs.Model)"
    Add-Line "  OS           : $($os.Caption) $($nt.DisplayVersion) (build $($os.BuildNumber).$($nt.UBR))"
    Add-Line ("  Uptime       : {0}d {1}u {2}m (sinds {3:yyyy-MM-dd HH:mm})" -f $uptime.Days, $uptime.Hours, $uptime.Minutes, $os.LastBootUpTime)
    if ($uptime.TotalDays -gt 7) { Add-Warn "Uptime > 7 dagen: eerst laten herstarten (Snel opstarten telt niet als herstart)." }

    $pending = @()
    if (Test-Path 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Component Based Servicing\RebootPending') { $pending += 'CBS' }
    if (Test-Path 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\WindowsUpdate\Auto Update\RebootRequired') { $pending += 'Windows Update' }
    $pfro = (Get-ItemProperty 'HKLM:\SYSTEM\CurrentControlSet\Control\Session Manager' -Name PendingFileRenameOperations -ErrorAction SilentlyContinue).PendingFileRenameOperations
    if ($pfro) { $pending += 'PendingFileRename' }
    $hard = @($pending | Where-Object { $_ -ne 'PendingFileRename' })
    if ($hard.Count) {
        Add-Line "  Herstart     : NODIG ($($pending -join ', '))"
        Add-Warn "Herstart staat open ($($hard -join ', '))."
    } elseif ($pending.Count) {
        Add-Line "  Herstart     : mogelijk (alleen PendingFileRename; vaak ruis van installers)"
    } else { Add-Line "  Herstart     : niet nodig" }
}

# ---------------------------------------------------------------- Netwerk
Add-Section "Netwerk"
$gateway = $null
Invoke-Check "Netwerk" {
    $cfgs = Get-NetIPConfiguration | Where-Object { $_.IPv4DefaultGateway -and $_.NetAdapter.Status -eq 'Up' }
    if (-not $cfgs) { Add-Line "  Geen actieve adapter met default gateway."; Add-Warn "Geen netwerkverbinding met gateway."; return }
    foreach ($c in $cfgs) {
        $ip  = ($c.IPv4Address | Select-Object -First 1).IPAddress
        $pfx = ($c.IPv4Address | Select-Object -First 1).PrefixLength
        $gw  = ($c.IPv4DefaultGateway | Select-Object -First 1).NextHop
        $dns = ($c.DNSServer | Where-Object AddressFamily -eq 2).ServerAddresses -join ', '
        Add-Line "  Adapter      : $($c.InterfaceAlias) ($($c.NetAdapter.LinkSpeed))"
        Add-Line "  IP / gateway : $ip/$pfx  ->  $gw"
        Add-Line "  DNS-servers  : $dns"
        if ($ip -like '169.254.*') { Add-Warn "APIPA-adres ($ip): geen DHCP-lease." }
        if (-not $script:gateway) { $script:gateway = $gw }
    }
}

Invoke-Check "Ping" {
    $targets = @()
    if ($gateway) { $targets += $gateway }
    $targets += '8.8.8.8'
    foreach ($t in $targets) {
        $p = Get-PingStats $t 2
        $res = if ($p.Lost -lt $p.Sent) { "OK ($($p.AvgMs) ms)" } else { 'MISLUKT' }
        Add-Line ("  Ping {0,-17}: {1}" -f $t, $res)
        if ($p.Lost -eq $p.Sent) { Add-Warn "Ping naar $t mislukt (kan ook ICMP-blokkade zijn; zie M365-test)." }
    }
}

Invoke-Check "DNS" {
    $sw = [Diagnostics.Stopwatch]::StartNew()
    Resolve-DnsName -Name 'outlook.office365.com' -Type A -DnsOnly -QuickTimeout | Out-Null
    $sw.Stop()
    Add-Line ("  DNS-test     : OK (outlook.office365.com in {0} ms)" -f $sw.ElapsedMilliseconds)
}

Add-Section "Microsoft 365 bereikbaarheid (TCP 443)"
Invoke-Check "M365" {
    foreach ($e in 'login.microsoftonline.com', 'outlook.office365.com', 'graph.microsoft.com', 'teams.microsoft.com', 'officecdn.microsoft.com') {
        $ok = Test-TcpPort $e 443
        Add-Line ("  {0,-28}: {1}" -f $e, $(if ($ok) { 'OK' } else { 'GEEN VERBINDING' }))
        if (-not $ok) { Add-Warn "$e niet bereikbaar op 443 (firewall/proxy?)." }
    }
}

# ---------------------------------------------------------------- Entra ID
Add-Section "Entra ID / domein"
Invoke-Check "dsregcmd" {
    $out = & dsregcmd.exe /status 2>$null
    foreach ($key in 'AzureAdJoined', 'DomainJoined', 'WorkplaceJoined', 'TenantName', 'AzureAdPrt') {
        $m = $out | Select-String -Pattern "^\s*$key\s*:\s*(.+)$" | Select-Object -First 1
        if ($m) { Add-Line ("  {0,-16}: {1}" -f $key, $m.Matches[0].Groups[1].Value.Trim()) }
    }
    $noPrt = $out | Select-String -Pattern '^\s*AzureAdPrt\s*:\s*NO' -Quiet
    $aad   = $out | Select-String -Pattern '^\s*AzureAdJoined\s*:\s*YES' -Quiet
    if ($aad -and $noPrt) { Add-Warn "Entra-joined maar geen PRT: SSO/MFA-problemen waarschijnlijk (als SYSTEM is PRT altijd NO)." }
}

# ---------------------------------------------------------------- Office
Add-Section "Microsoft 365 Apps"
Invoke-Check "Office" {
    $c2r = Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Office\ClickToRun\Configuration' -ErrorAction SilentlyContinue
    if (-not $c2r) { Add-Line "  Geen Click-to-Run Office gevonden."; return }
    $channels = @{
        '492350f6-3a01-4f97-b9c0-c7c6ddf67d60' = 'Current Channel'
        '64256afe-f5d9-4f86-8936-8840a6a4f5be' = 'Current Channel (Preview)'
        '55336b82-a18d-4dd6-b5f6-9e5095c314a6' = 'Monthly Enterprise Channel'
        '7ffbc6bf-bc32-4f92-8982-f9dd17fd3114' = 'Semi-Annual Enterprise Channel'
        'b8f9b850-328d-4355-9145-c59439a0c4cf' = 'Semi-Annual Enterprise Channel (Preview)'
        '5440fd1f-7ecb-4221-8110-145efaa6372f' = 'Beta Channel'
    }
    $src = if ($c2r.UpdateChannel) { $c2r.UpdateChannel } else { $c2r.CDNBaseUrl }
    $chan = 'onbekend'
    foreach ($g in $channels.Keys) { if ($src -match $g) { $chan = $channels[$g] } }
    Add-Line "  Versie       : $($c2r.VersionToReport) ($($c2r.Platform))"
    Add-Line "  Kanaal       : $chan"
    Add-Line "  Producten    : $($c2r.ProductReleaseIds)"
}

# ---------------------------------------------------------------- OneDrive
Add-Section "OneDrive"
Invoke-Check "OneDrive" {
    $proc = Get-Process -Name OneDrive -ErrorAction SilentlyContinue
    Add-Line "  Proces       : $(if ($proc) { 'draait' } else { 'DRAAIT NIET' })"
    $accounts = @(Get-ChildItem 'HKCU:\Software\Microsoft\OneDrive\Accounts' -ErrorAction SilentlyContinue |
        Where-Object { $_.PSChildName -like 'Business*' } |
        ForEach-Object { Get-ItemProperty $_.PSPath } | Where-Object { $_.UserEmail })
    if (-not $accounts.Count) { Add-Line "  Zakelijk     : geen account gekoppeld (of script draait niet als gebruiker)" }
    foreach ($p in $accounts) { Add-Line "  $($p.PSChildName)    : $($p.UserEmail) -> $($p.UserFolder)" }
    if ($accounts.Count -and -not $proc) { Add-Warn "OneDrive draait niet terwijl er een zakelijk account gekoppeld is." }
    Add-Line "  Let op       : syncstatus is niet betrouwbaar uit te lezen; check het wolkje bij de gebruiker."
}

# ---------------------------------------------------------------- Opslag
Add-Section "Schijfruimte"
Invoke-Check "Schijf" {
    Get-CimInstance Win32_LogicalDisk -Filter 'DriveType=3' | ForEach-Object {
        $freeGB = [math]::Round($_.FreeSpace / 1GB, 1)
        $pct = if ($_.Size) { [math]::Round(100 * $_.FreeSpace / $_.Size) } else { 0 }
        Add-Line ("  {0} {1,7} GB vrij van {2,7} GB ({3}%)" -f $_.DeviceID, $freeGB, [math]::Round($_.Size / 1GB, 1), $pct)
        if ($freeGB -lt 10 -or ($pct -lt 10 -and $freeGB -lt 50)) { Add-Warn "Weinig ruimte op $($_.DeviceID) ($freeGB GB)." }
    }
}

# ---------------------------------------------------------------- Eventlog
Add-Section "Fouten laatste 24 uur (System + Application, top 5)"
Invoke-Check "Eventlog" {
    $ev = Get-WinEvent -FilterHashtable @{ LogName = 'System', 'Application'; Level = 1, 2; StartTime = (Get-Date).AddHours(-24) } -MaxEvents 500 -ErrorAction SilentlyContinue
    $noise = @($ev | Where-Object { $_.ProviderName -eq 'Microsoft-Windows-DistributedCOM' -and $_.Id -in 10010, 10016 })
    $ev = @($ev | Where-Object { -not ($_.ProviderName -eq 'Microsoft-Windows-DistributedCOM' -and $_.Id -in 10010, 10016) })
    if ($noise.Count) { Add-Line "  ($($noise.Count)x DCOM 10010/10016 weggelaten: bekende ruis)" }
    if (-not $ev.Count) { Add-Line "  Geen kritieke fouten/errors."; return }
    $ev | Group-Object ProviderName, Id | Sort-Object Count -Descending | Select-Object -First 5 | ForEach-Object {
        $first = $_.Group[0]
        $msg = if ($first.Message) { ($first.Message -split "`r?`n")[0] } else { '(geen tekst)' }
        if ($msg.Length -gt 90) { $msg = $msg.Substring(0, 87) + '...' }
        Add-Line ("  {0,3}x {1} (ID {2}): {3}" -f $_.Count, $first.ProviderName, $first.Id, $msg)
    }
}

Complete-Report -Naam 'triage' -GeenKlembord:$GeenKlembord
