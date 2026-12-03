# Gedeelde functies voor alle triage-scripts. Wordt ge-dot-sourced, niet los uitvoeren.
# Alles in deze toolkit is ALLEEN-LEZEN: er wordt niets gewijzigd aan het systeem.

$ErrorActionPreference = 'Stop'
$script:TriageStart       = Get-Date
$script:TriageLines       = New-Object System.Collections.Generic.List[string]
$script:TriageWarnings    = New-Object System.Collections.Generic.List[string]
$script:TriageHeaderIndex = 0

function Add-Line([string]$Text) { $script:TriageLines.Add($Text) }
function Add-Warn([string]$Text) { $script:TriageWarnings.Add($Text) }
function Add-Section([string]$Title) { Add-Line ""; Add-Line "== $Title ==" }

# Een fout in een check stopt het script niet; het wordt in het rapport vermeld.
function Invoke-Check([string]$Name, [scriptblock]$Block) {
    try { & $Block }
    catch { Add-Line "  [$Name] kon niet worden uitgelezen: $($_.Exception.Message)" }
}

function Test-IsAdmin {
    $id = [Security.Principal.WindowsIdentity]::GetCurrent()
    (New-Object Security.Principal.WindowsPrincipal($id)).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
}

function Test-TcpPort([string]$HostName, [int]$Port = 443, [int]$TimeoutMs = 2000) {
    $client = New-Object System.Net.Sockets.TcpClient
    try {
        $iar = $client.BeginConnect($HostName, $Port, $null, $null)
        if ($iar.AsyncWaitHandle.WaitOne($TimeoutMs, $false) -and $client.Connected) {
            $client.EndConnect($iar); return $true
        }
        return $false
    }
    catch { return $false }
    finally { $client.Close() }
}

# Ping via .NET: zelfde gedrag in Windows PowerShell 5.1 en PowerShell 7.
function Get-PingStats([string]$Target, [int]$Count = 4, [int]$TimeoutMs = 1500) {
    $ping = New-Object System.Net.NetworkInformation.Ping
    $times = @(); $lost = 0
    for ($i = 0; $i -lt $Count; $i++) {
        try {
            $r = $ping.Send($Target, $TimeoutMs)
            if ($r.Status -eq 'Success') { $times += $r.RoundtripTime } else { $lost++ }
        } catch { $lost++ }
    }
    $avg = if ($times.Count) { [math]::Round(($times | Measure-Object -Average).Average) } else { $null }
    $max = if ($times.Count) { ($times | Measure-Object -Maximum).Maximum } else { $null }
    [pscustomobject]@{ Target = $Target; Sent = $Count; Lost = $lost; AvgMs = $avg; MaxMs = $max }
}

function Format-Size([double]$Bytes) {
    if ($Bytes -ge 1GB) { return ('{0:N1} GB' -f ($Bytes / 1GB)) }
    if ($Bytes -ge 1MB) { return ('{0:N0} MB' -f ($Bytes / 1MB)) }
    return ('{0:N0} KB' -f ($Bytes / 1KB))
}

function Get-FolderSize([string]$Path) {
    if (-not (Test-Path $Path)) { return $null }
    $sum = (Get-ChildItem $Path -Recurse -File -Force -ErrorAction SilentlyContinue | Measure-Object Length -Sum).Sum
    if ($sum) { return $sum } else { return 0 }
}

function Start-Report([string]$Titel, [string]$Melding, [switch]$Vraag) {
    if ($Vraag -and -not $Melding) {
        $Melding = Read-Host "Omschrijving van de melding (Enter = overslaan)"
    }
    $rechten = if (Test-IsAdmin) { 'administrator' } else { 'standaardgebruiker' }
    Add-Line "$Titel  |  $env:COMPUTERNAME  |  $(Get-Date -Format 'yyyy-MM-dd HH:mm')"
    Add-Line "Uitgevoerd als: $env:USERDOMAIN\$env:USERNAME ($rechten)"
    if ($Melding) { Add-Line "Melding: $Melding" }
    $script:TriageHeaderIndex = $script:TriageLines.Count
}

function Complete-Report([string]$Naam, [switch]$GeenKlembord) {
    $header = New-Object System.Collections.Generic.List[string]
    $header.Add("")
    $header.Add("== Aandachtspunten ==")
    if ($script:TriageWarnings.Count) { foreach ($w in $script:TriageWarnings) { $header.Add("  ! $w") } }
    else { $header.Add("  Geen opvallende zaken gevonden.") }
    $script:TriageLines.InsertRange($script:TriageHeaderIndex, $header)

    Add-Line ""
    Add-Line ("(gegenereerd in {0:N1} s, alleen-lezen)" -f ((Get-Date) - $script:TriageStart).TotalSeconds)

    $report = $script:TriageLines -join [Environment]::NewLine
    Write-Output $report

    $dir = Join-Path $env:TEMP 'Triage'
    if (-not (Test-Path $dir)) { New-Item -ItemType Directory -Path $dir | Out-Null }
    $file = Join-Path $dir ("{0}_{1}_{2:yyyyMMdd_HHmmss}.txt" -f $Naam, $env:COMPUTERNAME, (Get-Date))
    $report | Out-File -FilePath $file -Encoding UTF8
    Write-Host "`nOpgeslagen: $file" -ForegroundColor DarkGray

    if (-not $GeenKlembord) {
        try { $report | Set-Clipboard; Write-Host "Gekopieerd naar klembord - plak in het ticket." -ForegroundColor Green }
        catch { Write-Host "Klembord niet beschikbaar (sessie zonder desktop?)." -ForegroundColor Yellow }
    }
}
