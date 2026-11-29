# Microsoft 365 – Intune

Scripts voor Microsoft Intune. Elk Intune-onderwerp heeft een eigen submap met een eigen README, zodat scripts voor verschillende onderwerpen niet door elkaar staan.

| Map | Inhoud |
|---|---|
| [Autopilot](Autopilot) | [Get-AutopilotHardwareHash.ps1](Autopilot/Get-AutopilotHardwareHash.ps1) en [GetAutoPilot.cmd](Autopilot/GetAutoPilot.cmd): Windows Autopilot hardware hash uitlezen en een Intune-importbestand (CSV) maken. Zie de [Autopilot-README](Autopilot/README.md). |

## Indeling

```text
Microsoft365/Intune/
├── README.md          ← dit overzicht
└── Autopilot/
    ├── README.md
    ├── Get-AutopilotHardwareHash.ps1
    └── GetAutoPilot.cmd
```

Nieuwe Intune-scripts komen in een submap per onderwerp (bijv. `Intune/Compliance/` of `Intune/Apps/`), elk met een eigen README.
