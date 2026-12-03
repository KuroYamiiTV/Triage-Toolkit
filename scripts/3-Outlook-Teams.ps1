<#
.SYNOPSIS
    Outlook en Teams: classic vs nieuwe Outlook, profielen, OST/PST-groottes, add-ins,
    uitgeschakelde add-ins, Office-accounts, autodiscover en Teams-cache.
    Draaien als de GEBRUIKER (niet als SYSTEM), want bijna alles staat in HKCU/AppData.
#>
[CmdletBinding()]
param([string]$Melding = "", [switch]$Vraag, [switch]$GeenKlembord)

. (Join-Path $PSScriptRoot 'lib\TriageCommon.ps1')
Start-Report -Titel "OUTLOOK/TEAMS-RAPPORT" -Melding $Melding -Vraag:$Vraag

if ($env:USERNAME -eq "$env:COMPUTERNAME`$" -or $env:USERNAME -eq 'SYSTEM') {
    Add-Warn "Script draait als SYSTEM: gebruikersgegevens hieronder kloppen niet. Draai als de gebruiker."
}

$upn = $null
# Lokale accounts hebben geen UPN; whoami geeft dan een fout. Stil afvangen.
try { $u = & whoami.exe /upn 2>$null; if ($LASTEXITCODE -eq 0 -and $u -match '@') { $upn = "$u".Trim() } } catch { }

Add-Section "Outlook"
Invoke-Check "Outlook" {
    $path = (Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\OUTLOOK.EXE' -ErrorAction SilentlyContinue).'(default)'
    if ($path -and (Test-Path $path)) {
        Add-Line "  Classic      : $((Get-Item $path).VersionInfo.ProductVersion)"
    } else { Add-Line "  Classic      : niet geinstalleerd" }
    $new = Get-AppxPackage -Name 'Microsoft.OutlookForWindows' -ErrorAction SilentlyContinue
    Add-Line "  Nieuwe Outlook: $(if ($new) { $new.Version } else { 'niet geinstalleerd' })"
    $running = @()
    if (Get-Process -Name OUTLOOK -ErrorAction SilentlyContinue) { $running += 'classic' }
    if (Get-Process -Name olk -ErrorAction SilentlyContinue) { $running += 'nieuw' }
    Add-Line "  Actief       : $(if ($running) { $running -join ' + ' } else { 'geen' })"
    if ($upn) { Add-Line "  UPN          : $upn" }
}

Invoke-Check "Profielen" {
    $base = 'HKCU:\Software\Microsoft\Office\16.0\Outlook'
    $default = (Get-ItemProperty $base -ErrorAction SilentlyContinue).DefaultProfile
    $profiles = Get-ChildItem "$base\Profiles" -ErrorAction SilentlyContinue
    if (-not $profiles) { Add-Line "  Profielen    : geen"; return }
    foreach ($p in $profiles) {
        $mark = if ($p.PSChildName -eq $default) { ' (standaard)' } else { '' }
        Add-Line "  Profiel      : $($p.PSChildName)$mark"
    }
    if (@($profiles).Count -gt 1) { Add-Line "  Let op       : meerdere profielen; check welke bij opstarten gekozen wordt." }
}

Add-Section "Datafiles (OST/PST)"
Invoke-Check "Datafiles" {
    $paths = @("$env:LOCALAPPDATA\Microsoft\Outlook", "$([Environment]::GetFolderPath('MyDocuments'))\Outlook Files")
    $files = foreach ($p in $paths) { if (Test-Path $p) { Get-ChildItem $p -File -Include *.ost, *.pst -Recurse -ErrorAction SilentlyContinue } }
    if (-not $files) { Add-Line "  Geen OST/PST gevonden."; return }
    foreach ($f in $files | Sort-Object Length -Descending) {
        Add-Line ("  {0,-45} {1,10}  gewijzigd {2:yyyy-MM-dd HH:mm}" -f $f.Name, (Format-Size $f.Length), $f.LastWriteTime)
        if ($f.Length -gt 40GB) { Add-Warn "$($f.Name) is $(Format-Size $f.Length) (standaardlimiet 50 GB): traagheid/sync-problemen." }
        if ($f.Extension -eq '.pst' -and $f.FullName -like '\\*') { Add-Warn "PST op netwerkshare ($($f.Name)): niet ondersteund door Microsoft." }
    }
}

Add-Section "Add-ins"
Invoke-Check "Addins" {
    $roots = 'HKCU:\Software\Microsoft\Office\Outlook\Addins',
             'HKLM:\SOFTWARE\Microsoft\Office\Outlook\Addins',
             'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Office\Outlook\Addins'
    $found = 0
    foreach ($r in $roots) {
        Get-ChildItem $r -ErrorAction SilentlyContinue | ForEach-Object {
            $p = Get-ItemProperty $_.PSPath
            $state = switch ($p.LoadBehavior) { 3 { 'laadt bij start' } 2 { 'uit' } 0 { 'uit' } 16 { 'eenmalig' } 9 { 'op aanvraag' } default { "LoadBehavior $($p.LoadBehavior)" } }
            $name = if ($p.FriendlyName) { $p.FriendlyName } else { $_.PSChildName }
            Add-Line ("  {0} -> {1}" -f $name, $state); $found++
        }
    }
    if (-not $found) { Add-Line "  Geen COM-add-ins gevonden." }
    $disabled = Get-ItemProperty 'HKCU:\Software\Microsoft\Office\16.0\Outlook\Resiliency\DisabledItems' -ErrorAction SilentlyContinue
    $count = if ($disabled) { @($disabled.PSObject.Properties | Where-Object { $_.Name -notlike 'PS*' }).Count } else { 0 }
    if ($count) {
        Add-Line "  Door Outlook uitgeschakeld: $count item(s)"
        Add-Warn "Outlook heeft $count add-in(s) uitgeschakeld na crash/traagheid (Bestand > Opties > Invoegtoepassingen > Uitgeschakelde items)."
    }
}

Add-Section "Office-accounts en autodiscover"
Invoke-Check "Identities" {
    $ids = Get-ChildItem 'HKCU:\Software\Microsoft\Office\16.0\Common\Identity\Identities' -ErrorAction SilentlyContinue
    if (-not $ids) {
        Add-Line "  Geen aangemelde Office-accounts."
        if (Test-Path 'HKLM:\SOFTWARE\Microsoft\Office\ClickToRun\Configuration') { Add-Warn "Office is geinstalleerd maar niemand is aangemeld: licentie-/activatieproblemen waarschijnlijk." }
        return
    }
    $emails = @()
    foreach ($i in $ids) {
        $p = Get-ItemProperty $i.PSPath
        if ($p.EmailAddress -and $emails -notcontains $p.EmailAddress) { $emails += $p.EmailAddress; Add-Line "  Account      : $($p.EmailAddress) ($($p.ProviderId))" }
    }
    if ($emails.Count -gt 1) { Add-Line "  Let op       : meerdere accounts aangemeld; verkeerde licentie mogelijk." }
}
Invoke-Check "Autodiscover" {
    if (-not $upn -or $upn -notmatch '@(.+)$') { Add-Line "  Geen UPN (lokaal account?): autodiscover-check overgeslagen."; return }
    $domain = $Matches[1]
    $r = Resolve-DnsName -Name "autodiscover.$domain" -DnsOnly -QuickTimeout -ErrorAction SilentlyContinue | Where-Object Type -eq 'CNAME' | Select-Object -First 1
    if ($r) {
        Add-Line "  autodiscover.$domain -> $($r.NameHost)"
        if ($r.NameHost -notlike '*outlook.com') { Add-Warn "Autodiscover van $domain wijst niet naar Exchange Online ($($r.NameHost))." }
    } else {
        Add-Line "  autodiscover.$domain : geen CNAME"
        Add-Warn "Geen autodiscover-CNAME voor ${domain}: profiel aanmaken kan falen."
    }
}

Add-Section "Teams"
Invoke-Check "Teams" {
    $t = Get-AppxPackage -Name 'MSTeams' -ErrorAction SilentlyContinue
    Add-Line "  Nieuwe Teams : $(if ($t) { $t.Version } else { 'niet geinstalleerd' })"
    Add-Line "  Actief       : $(if (Get-Process -Name 'ms-teams' -ErrorAction SilentlyContinue) { 'ja' } else { 'nee' })"
    $cache = "$env:LOCALAPPDATA\Packages\MSTeams_8wekyb3d8bbwe\LocalCache"
    $size = Get-FolderSize $cache
    if ($size -ne $null) {
        Add-Line "  Cache        : $(Format-Size $size)"
        if ($size -gt 2GB) { Add-Warn "Teams-cache is $(Format-Size $size): cache legen kan helpen (wel eerst met gebruiker overleggen)." }
    }
    if (Test-Path "$env:APPDATA\Microsoft\Teams") { Add-Line "  Classic Teams: restanten gevonden in AppData (classic Teams is uitgefaseerd)." }
}

Complete-Report -Naam 'outlook-teams' -GeenKlembord:$GeenKlembord
