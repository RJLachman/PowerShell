# Microsoft 365 – Intune – Windows Autopilot

[← Terug naar Intune](../README.md)

Scripts om apparaten voor te bereiden op Windows Autopilot in Microsoft Intune.

> Laat `GetAutoPilot.cmd` en `Get-AutopilotHardwareHash.ps1` altijd samen in dezelfde map staan: het `.cmd`-bestand zoekt het script naast zichzelf.

| Bestand | Omschrijving |
|---|---|
| [Get-AutopilotHardwareHash.ps1](Get-AutopilotHardwareHash.ps1) | Leest het serienummer en de Autopilot hardware hash uit en schrijft een CSV dat Intune direct kan importeren. Zonder WinRM, zonder lege regels en zonder dubbele apparaten. |
| [GetAutoPilot.cmd](GetAutoPilot.cmd) | Dubbelklikbestand (bijv. op een USB-stick) dat zelf om beheerdersrechten vraagt en het script start. |

## Snel aan de slag (USB-stick)

1. Zet **`GetAutoPilot.cmd`** en **`Get-AutopilotHardwareHash.ps1`** samen in één map op een USB-stick.
2. Start op het apparaat:
   - **Bestaande Windows-installatie:** dubbelklik `GetAutoPilot.cmd` en bevestig de UAC-vraag.
   - **Tijdens de installatie (OOBE):** druk op **Shift+F10**, ga naar de USB-stick (bijv. `E:`) en typ `GetAutoPilot.cmd`.
3. Het apparaat wordt toegevoegd aan **`AutopilotHWID.csv`** in dezelfde map. Herhaal dit op elk apparaat; dezelfde stick verzamelt alle apparaten in één bestand.
4. Importeer het bestand in het [Intune admin center](https://intune.microsoft.com): **Apparaten > Windows > Inschrijving > Windows Autopilot > Apparaten > Importeren**.

Het venster blijft open met een duidelijke uitslag (**GELUKT**, **MISLUKT** of **AFGEBROKEN**). Lukt het uitlezen niet, dan wordt er **niets** naar het CSV geschreven.

> Gebruik een lokale schijf of USB-stick, geen gekoppelde netwerkschijf: in een venster met beheerdersrechten zijn gekoppelde stationsletters vaak niet zichtbaar.

## Gebruik in PowerShell

Start PowerShell als Administrator.

```powershell
.\Get-AutopilotHardwareHash.ps1                                   # AutopilotHWID.csv naast het script (vraagt J/N als het bestand al bestaat)
.\Get-AutopilotHardwareHash.ps1 -Append                           # toevoegen aan het bestaande bestand
.\Get-AutopilotHardwareHash.ps1 -Append -GroupTag 'Kantoor'       # met Group Tag
.\Get-AutopilotHardwareHash.ps1 -OutputFile 'C:\HWID\AutopilotHWID.csv' -Append -Shutdown   # na succes afsluiten (J/N)
.\Get-AutopilotHardwareHash.ps1 -WhatIf                           # alleen uitlezen en tonen, niets wegschrijven
.\Get-AutopilotHardwareHash.ps1 -ComputerName 'PC-VOORBEELD01' -Credential (Get-Credential) -OutputFile 'C:\temp\AutopilotHWID.csv' -Append
```

Is de execution policy `Restricted`, start het script dan zo (alleen voor dit ene script):

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\Get-AutopilotHardwareHash.ps1 -Append
```

| Parameter | Omschrijving |
|---|---|
| `-OutputFile` | Pad van het CSV-bestand (standaard `AutopilotHWID.csv` naast het script). De map wordt zo nodig aangemaakt. |
| `-Append` | Voegt toe aan een bestaand bestand. Bestaande geldige regels blijven staan; hetzelfde apparaat wordt niet dubbel toegevoegd. |
| `-GroupTag` | Optionele Autopilot Group Tag (alleen ASCII, geen komma/puntkomma/aanhalingsteken). |
| `-ComputerName` | Optioneel: externe computer(s). Werkt alleen als WinRM daar **al** aan staat. Standaard de lokale computer, zonder WinRM. |
| `-Credential` | Referenties voor `-ComputerName`. |
| `-ShowHash` | Toont de volledige hash. Standaard alleen begin en eind (`QUJDREVGR0...kwYWJjZGVm (4096 tekens)`). |
| `-Shutdown` | Sluit de lokale computer af na een geslaagde uitlezing, na een J/N-vraag. |
| `-Force` | Slaat de J/N-vragen over (overschrijven, omzetten, afsluiten). |
| `-PassThru` | Geeft per computer een resultaatobject terug. |
| `-WhatIf` | Leest uit en toont het resultaat, maar schrijft geen CSV/log en sluit niet af. |

Exitcodes: `0` gelukt, `1` hash niet uitgelezen, `2` probleem met het CSV-bestand, `3` geen beheerdersrechten of geen volledige Windows, `4` afgebroken.

## Het CSV-bestand

Het script schrijft precies het formaat dat [Intune verwacht](https://learn.microsoft.com/autopilot/add-devices#ensure-that-the-csv-file-meets-requirements):

```csv
Device Serial Number,Windows Product ID,Hardware Hash
SN-VOORBEELD01,,T0FCQ0RFRkdIS...(fictief)...
```

- Komma's als scheidingsteken, geen aanhalingstekens, geen extra kolommen.
- ANSI/ASCII zonder BOM (geen Unicode/UTF-16).
- Met `-GroupTag` komt er een kolom `Group Tag` bij.
- De `Windows Product ID` blijft leeg; die is voor beheerders niet nodig.
- Intune importeert maximaal 500 apparaten per bestand; het script waarschuwt als je daarboven komt.

> ⚠️ **Open en bewaar het CSV-bestand niet in Excel.** De Nederlandse Excel maakt er puntkomma's van (`Device Serial Number;Windows Product ID;Hardware Hash`) en kan lege regels toevoegen. Intune weigert zo'n bestand. Bekijk of bewerk het in Kladblok.

Kom je toch een bestand tegen dat met Excel is opgeslagen (puntkomma's, lege regels zoals `;;`, aanhalingstekens of Unicode), dan meldt het script dat bij `-Append`. Na een **J/N-vraag** maakt het een back-up (`AutopilotHWID_backup_<datum>.csv`) en zet het bestand om, waarbij alle geldige apparaten behouden blijven. Bij onbekende kolommen, half gevulde regels of speciale tekens stopt het script zonder iets te wijzigen.

## Wat er beter is dan de oude versie

De oude map bevatte `GetAutoPilot.cmd`, `shutdown.cmd` en een kopie van Microsofts `Get-WindowsAutoPilotInfo.ps1` (versie 1.6 uit 2020). Bij het herschrijven is het volgende veranderd:

| Oud | Nieuw |
|---|---|
| `Enable-PSRemoting -SkipNetworkProfileCheck -Force` op elk apparaat | WinRM wordt **niet** aangezet. Voor de lokale computer is het niet nodig, en het liet op elk apparaat een extra open beheerpoort (WinRM) achter, ook bij een netwerkprofiel *Openbaar*. |
| Geen controle op beheerdersrechten | `GetAutoPilot.cmd` vraagt zelf om rechten; het script stopt met een duidelijke melding zonder rechten. |
| Lukte het uitlezen niet, dan kon er toch een (lege) regel of een leeg bestand ontstaan | Zonder hash wordt er niets weggeschreven en zie je een duidelijke foutmelding met mogelijke oorzaken. |
| `-Append` las het oude bestand altijd met komma's in. Een met Excel opgeslagen bestand met puntkomma's werd daardoor verminkt herschreven (lege regels). Dubbele apparaten werden gewoon opnieuw toegevoegd. | Het bestaande bestand wordt eerst gecontroleerd; omzetten gebeurt alleen na J/N en met back-up. Hetzelfde apparaat wordt niet dubbel toegevoegd; een nieuwe hash vervangt de oude regel. |
| `Out-File` schreef in Windows PowerShell 5.1 standaard Unicode (UTF-16) | ANSI/ASCII zonder BOM, zoals Intune voorschrijft. |
| `shutdown.cmd`: dubbelklikken = na 10 seconden uit, ook als het uitlezen mislukt was | Afsluiten alleen met `-Shutdown`, alleen na succes en alleen na een J/N-vraag. |

## Wat bewust niet in deze repo staat

- **`Get-WindowsAutoPilotInfo.ps1` van Microsoft.** Dat script is niet van mij; ik publiceer het niet opnieuw. De gebruikte versie (1.6, 2020) is bovendien verouderd. De actuele versie installeer je uit de PowerShell Gallery:

  ```powershell
  Install-Script -Name Get-WindowsAutopilotInfo -Scope CurrentUser
  Get-WindowsAutopilotInfo -OutputFile AutopilotHWID.csv   # lokaal CSV
  Get-WindowsAutopilotInfo -Online                         # direct uploaden naar Intune (Microsoft Graph-login, Intune-beheerder)
  ```

  Op het moment van schrijven is dat versie 3.9 (juli 2023). Er is ook een community-vervolg, `get-windowsautopilotinfocommunity`. `Get-AutopilotHardwareHash.ps1` is een eigen, kleinere implementatie die alleen lokaal een CSV maakt en niets uploadt.
- **`shutdown.cmd`.** Een los dubbelklikbestand dat de computer na 10 seconden uitzet is te makkelijk per ongeluk te starten. Gebruik `-Shutdown` (met J/N-vraag) of `GetAutoPilot.cmd -Shutdown`.
- **CSV-bestanden met hashes of serienummers** (zoals `comphash.csv` of `AutopilotHWID.csv`). Een hardware hash identificeert een apparaat en hoort niet in een openbare repo. `*.csv` en `*.log` staan in `.gitignore`.

## Problemen oplossen

| Melding | Oorzaak / oplossing |
|---|---|
| *Geen beheerdersrechten* | Start `GetAutoPilot.cmd` opnieuw en bevestig de UAC-vraag, of start PowerShell als Administrator. |
| *De MDM-klasse met de hardware hash is niet beschikbaar* | Je zit in WinPE of een uitgeklede Windows. Gebruik volledige Windows 10/11, bijv. tijdens OOBE via Shift+F10. |
| *Windows gaf geen hardware hash terug* | Vaak een virtuele machine zonder (v)TPM-ondersteuning, ontbrekende rechten of een beschadigde WMI-repository. Draai het script op het fysieke apparaat zelf. |
| *Het moederbord geeft geen fabrikant of serienummer door* | Intune kan het apparaat weigeren met `InvalidZtdHardwareHash`. Neem contact op met de leverancier. |
| *Het serienummer is nietszeggend* (bijv. `To be filled by O.E.M.`) | De hash is wel bruikbaar, maar controleer het apparaat na de import in Intune. Ontdubbelen gebeurt dan alleen op hash. |
| *Kan niet veilig worden aangevuld* | Het bestaande CSV heeft onbekende kolommen, half gevulde regels of speciale tekens. Herstel het in Kladblok of gebruik een ander `-OutputFile`. |
| *Opslaan mislukt* (bijv. schrijfbeveiligde USB-stick) | Het nieuw uitgelezen apparaat wordt dan opgeslagen in `C:\HWID\AutopilotHWID_<computer>_<datum>.csv`. |

Intune-foutcodes bij de import (zoals `ZtdDeviceAlreadyAssigned` en `ZtdDeviceDuplicated`) staan uitgelegd in [Manually register devices with Windows Autopilot](https://learn.microsoft.com/autopilot/add-devices).

## Vereisten

- Windows 10/11 (volledige Windows, niet WinPE)
- Windows PowerShell 5.1 (standaard aanwezig) of PowerShell 7+
- Lokaal: beheerdersrechten. Extern (`-ComputerName`): WinRM ingeschakeld op de doelcomputer en beheerdersrechten daar.
- Voor de import in Intune: rol *Intune Administrator* of *Policy and Profile Manager* (of een eigen RBAC-rol voor Autopilot).
