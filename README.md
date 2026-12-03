# 1e-lijn Triage Toolkit

Dit zijn vijf PowerShell-scripts voor de servicedesk. Elk script verzamelt in een paar seconden de gegevens over een probleem en maakt er een ticketblok van dat je direct kunt plakken. Het blok gaat ook naar het klembord, en bovenaan staan de **aandachtspunten**.

**Alles is alleen-lezen.** De scripts veranderen niets aan het systeem.

## Demo

Animatie van een echte testrun (geanonimiseerd: pc-naam, gebruiker en IP vervangen): [16:9](demo/demo-16x9.mp4) / [9:16](demo/demo-9x16.mp4).

## Starten

Dubbelklik op `Start-Toolkit.bat` en kies een script in het menu. Het script vraagt eerst om een korte omschrijving van de melding. Die mag je leeg laten.

Je kunt een script ook los starten, bijvoorbeeld vanuit een RMM-tool:

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\1-Triage.ps1 -Melding "Outlook hangt" -GeenKlembord
```

De rapporten worden opgeslagen in `%TEMP%\Triage\`. Met optie **[O]** in het menu open je die map.

## Scripts

| # | Script | Wat het controleert | Typische melding |
|---|---|---|---|
| 1 | `1-Triage.ps1` | uptime, openstaande herstart, IP/DNS, M365 op poort 443, Entra-join/PRT, Office-kanaal, OneDrive, schijfruimte, eventlog | "Er werkt iets niet" |
| 2 | `2-Netwerk.ps1` | adapters, wifi-signaal, latency en packet loss, DNS per server, proxy/PAC, VPN, **klokafwijking** | "Internet is traag", "Ik kan niet inloggen" |
| 3 | `3-Outlook-Teams.ps1` | classic of nieuwe Outlook, profielen, OST/PST-grootte, add-ins en uitgeschakelde add-ins, Office-accounts, autodiscover, Teams-cache | "Outlook is traag of start niet" |
| 4 | `4-Printers.ps1` | spooler, standaardprinter (en of Windows die beheert), vastgelopen jobs, of de printer bereikbaar is op TCP 9100, PrintService-log | "Ik kan niet printen" |
| 5 | `5-Beveiliging.ps1` | Defender, firewall, netwerkprofiel, BitLocker, Secure Boot/TPM, updatehistorie, lokale admins | Security-check, compliance |

## Opbouw

```
Start-Toolkit.bat          keuzemenu
scripts\
  lib\TriageCommon.ps1     gedeelde functies (rapport, klembord, ping, TCP-test)
  1-Triage.ps1 ... 5-Beveiliging.ps1
```

Elke check draait in een eigen `try/catch`. Als een check mislukt, staat dat in het rapport en draait de rest gewoon door.

## Bekende beperkingen

- **Draaien als SYSTEM** (via een RMM-tool): de gegevens uit HKCU en AppData horen dan bij SYSTEM, niet bij de gebruiker. Script 3 waarschuwt hiervoor. Draai scripts 1 en 3 in de context van de gebruiker.
- **Adminrechten**: de details over BitLocker, Secure Boot en TPM zijn alleen zichtbaar met adminrechten. Zonder die rechten slaat het script deze checks over of toont het een beperkte status.
- **OneDrive-syncstatus** kun je niet betrouwbaar uitlezen. Kijk daarvoor naar het wolkje.
- **Ping mislukt** kan betekenen dat ICMP geblokkeerd is. De TCP 443-test is betrouwbaarder.
- **Wifi-gegevens** komen uit `netsh` en die output verschilt per taal. Het script vangt Nederlands en Engels af.
- De scripts werken met Windows PowerShell 5.1 en met PowerShell 7. De bestanden bevatten alleen ASCII-tekens, zodat er geen problemen met de codering ontstaan.

## Disclaimer

Dit is een oefenproject dat ik heb gemaakt om sneller en vollediger te leren troubleshooten. Het is alleen getest op mijn eigen machines en homelab.
