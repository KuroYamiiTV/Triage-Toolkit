<#
.SYNOPSIS
    Beveiliging en updates: Defender/antivirus, firewall, BitLocker, Secure Boot/TPM,
    Windows Update-historie en lokale administrators.
    Sommige checks (BitLocker-details, TPM, Secure Boot) hebben adminrechten nodig.
#>
[CmdletBinding()]
param([string]$Melding = "", [switch]$Vraag, [switch]$GeenKlembord)

. (Join-Path $PSScriptRoot 'lib\TriageCommon.ps1')
Start-Report -Titel "BEVEILIGINGS-RAPPORT" -Melding $Melding -Vraag:$Vraag
$isAdmin = Test-IsAdmin

Add-Section "Antivirus"
Invoke-Check "AV" {
    $av = Get-CimInstance -Namespace root/SecurityCenter2 -ClassName AntiVirusProduct -ErrorAction SilentlyContinue
    foreach ($a in $av) { Add-Line "  Geregistreerd: $($a.displayName)" }
    $mp = Get-MpComputerStatus -ErrorAction SilentlyContinue
    if (-not $mp) { Add-Line "  Defender     : status niet uitleesbaar"; return }
    $sigAge = [math]::Round(((Get-Date) - $mp.AntivirusSignatureLastUpdated).TotalDays, 1)
    Add-Line "  Defender     : modus $($mp.AMRunningMode), realtime $(if ($mp.RealTimeProtectionEnabled) { 'aan' } else { 'UIT' })"
    Add-Line "  Definities   : $sigAge dag(en) oud"
    Add-Line "  Tamper prot. : $(if ($mp.IsTamperProtected) { 'aan' } else { 'uit' })"
    if ($mp.AMRunningMode -eq 'Normal' -and -not $mp.RealTimeProtectionEnabled) { Add-Warn "Defender realtime-bescherming staat UIT." }
    if ($sigAge -gt 3) { Add-Warn "Defender-definities zijn $sigAge dagen oud." }
}

Add-Section "Firewall"
Invoke-Check "Firewall" {
    Get-NetFirewallProfile | ForEach-Object {
        Add-Line ("  {0,-8}: {1}" -f $_.Name, $(if ($_.Enabled) { 'aan' } else { 'UIT' }))
        if (-not $_.Enabled) { Add-Warn "Firewallprofiel $($_.Name) staat uit." }
    }
    Get-NetConnectionProfile -ErrorAction SilentlyContinue | ForEach-Object {
        Add-Line "  Actief netwerk: $($_.Name) ($($_.NetworkCategory))"
    }
}

Add-Section "BitLocker (systeemschijf)"
Invoke-Check "BitLocker" {
    if ($isAdmin) {
        $v = Get-BitLockerVolume -MountPoint $env:SystemDrive
        Add-Line "  Status       : $($v.ProtectionStatus), $($v.VolumeStatus), $($v.EncryptionPercentage)%"
        $prot = ($v.KeyProtector | ForEach-Object { $_.KeyProtectorType }) -join ', '
        Add-Line "  Protectors   : $(if ($prot) { $prot } else { 'geen' })"
        if ($v.VolumeStatus -eq 'FullyDecrypted') { Add-Warn "BitLocker staat uit op $env:SystemDrive (schijf niet versleuteld)." }
        else {
            if ($v.ProtectionStatus -ne 'On') { Add-Warn "BitLocker op $env:SystemDrive is versleuteld maar bescherming staat UIT (gepauzeerd?)." }
            if (-not ($v.KeyProtector | Where-Object KeyProtectorType -eq 'RecoveryPassword')) { Add-Warn "Geen recovery-wachtwoord als protector op $env:SystemDrive." }
        }
    } else {
        # Zonder admin: via de Shell-eigenschap (1 = aan, 2 = uit, 3 = versleutelen, 4 = ontsleutelen, 5 = gepauzeerd).
        $val = (New-Object -ComObject Shell.Application).NameSpace("$env:SystemDrive\").Self.ExtendedProperty('System.Volume.BitLockerProtection')
        $txt = switch ($val) { 1 { 'aan' } 2 { 'UIT' } 3 { 'bezig met versleutelen' } 4 { 'bezig met ontsleutelen' } 5 { 'GEPAUZEERD' } 6 { 'aan (vergrendeld)' } default { "onbekend ($val)" } }
        Add-Line "  Status       : $txt (details vereisen admin)"
        if ($val -eq 2 -or $val -eq 5) { Add-Warn "BitLocker op schijf $env:SystemDrive staat $txt." }
    }
}

Add-Section "Secure Boot / TPM"
Invoke-Check "SecureBoot" {
    if (-not $isAdmin) { Add-Line "  Overgeslagen (adminrechten nodig)."; return }
    $sb = 'niet ondersteund (legacy BIOS?)'
    try { $sb = if (Confirm-SecureBootUEFI) { 'aan' } else { 'UIT' } } catch { }
    if ($sb -eq 'UIT') { Add-Warn "Secure Boot staat uit." }
    Add-Line "  Secure Boot  : $sb"
    $tpm = Get-Tpm
    Add-Line "  TPM          : aanwezig $($tpm.TpmPresent), gereed $($tpm.TpmReady)"
    if (-not $tpm.TpmReady) { Add-Warn "TPM is niet gereed." }
}

Add-Section "Windows Update (laatste 5)"
Invoke-Check "Updates" {
    $session  = New-Object -ComObject Microsoft.Update.Session
    $searcher = $session.CreateUpdateSearcher()
    $total = $searcher.GetTotalHistoryCount()
    if (-not $total) { Add-Line "  Geen updatehistorie."; return }
    # Alleen installaties (Operation 1); historie bevat ook Defender-definities.
    $hist = $searcher.QueryHistory(0, [math]::Min($total, 100)) | Where-Object { $_.Operation -eq 1 -and $_.Title -notmatch 'Security Intelligence|Defender Antivirus' -and $_.Title -notmatch '^9[A-Z0-9]{11}-' -and $_.ClientApplicationID -notmatch 'Store' }
    $seen = @{}
    $hist = @($hist | Where-Object { if ($seen.ContainsKey($_.Title)) { $false } else { $seen[$_.Title] = $true; $true } })
    if (-not $hist.Count) { Add-Line "  Geen Windows-updates in de recente historie (alleen Store-apps)."; return }
    $resultText = @{ 1 = 'bezig'; 2 = 'OK'; 3 = 'OK (met fouten)'; 4 = 'MISLUKT'; 5 = 'afgebroken' }
    $hist | Select-Object -First 5 | ForEach-Object {
        $title = if ($_.Title.Length -gt 70) { $_.Title.Substring(0, 67) + '...' } else { $_.Title }
        Add-Line ("  {0:yyyy-MM-dd}  {1,-14} {2}" -f $_.Date.ToLocalTime(), $resultText[[int]$_.ResultCode], $title)
    }
    $lastOk = $hist | Where-Object { $_.ResultCode -eq 2 } | Select-Object -First 1
    if ($lastOk) {
        $days = [math]::Round(((Get-Date) - $lastOk.Date).TotalDays)
        if ($days -gt 35) { Add-Warn "Laatste geslaagde Windows-update is $days dagen geleden." }
    }
    $failed = @($hist | Select-Object -First 10 | Where-Object { $_.ResultCode -eq 4 }).Count
    if ($failed) { Add-Warn "$failed mislukte update(s) in de laatste 10 installaties." }
}

Add-Section "Lokale administrators"
Invoke-Check "Admins" {
    $sid = New-Object Security.Principal.SecurityIdentifier('S-1-5-32-544')
    $groupName = $sid.Translate([Security.Principal.NTAccount]).Value.Split('\')[-1]   # groepsnaam verschilt per taal, SID niet
    # ADSI i.p.v. Get-LocalGroupMember: die laatste crasht op verweesde SIDs (bekende bug).
    $group = [ADSI]"WinNT://./$groupName,group"
    $members = @($group.Invoke('Members')) | ForEach-Object {
        $path = $_.GetType().InvokeMember('ADsPath', 'GetProperty', $null, $_, $null)
        $path -replace '^WinNT://', '' -replace '/', '\'
    }
    foreach ($m in $members) { Add-Line "  $m" }
    $cs = Get-CimInstance Win32_ComputerSystem
    if ($cs.UserName) {
        $short = $cs.UserName.Split('\')[-1]
        if ($members | Where-Object { $_ -like "*\$short" }) { Add-Warn "Ingelogde gebruiker $($cs.UserName) is lokaal administrator." }
    }
}

Complete-Report -Naam 'beveiliging' -GeenKlembord:$GeenKlembord
