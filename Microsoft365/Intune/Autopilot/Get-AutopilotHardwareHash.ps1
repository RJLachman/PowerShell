<#
.SYNOPSIS
    Leest de Windows Autopilot hardware hash en het serienummer uit en schrijft een Intune-importbestand (CSV).

.DESCRIPTION
    Haalt via CIM/WMI het serienummer (Win32_BIOS) en de hardware hash
    (MDM_DevDetail_Ext01 in root/cimv2/mdm/dmmap) op en schrijft die naar een CSV-bestand
    dat je direct in Intune kunt importeren:
    Apparaten > Windows > Inschrijving > Windows Autopilot > Apparaten > Importeren.

    Het CSV-bestand voldoet aan de eisen van Intune:
      - kommagescheiden, zonder aanhalingstekens;
      - kopregel precies 'Device Serial Number,Windows Product ID,Hardware Hash'
        (plus 'Group Tag' als je -GroupTag gebruikt);
      - ANSI/ASCII-tekst, zonder BOM en niet in Unicode (UTF-16).

    Beveiligingen ("idiot proof"):
      - Lokaal uitlezen werkt zonder WinRM; het script zet WinRM/PowerShell Remoting nooit aan.
      - Lokaal uitlezen vereist beheerdersrechten; zonder rechten stopt het script met een duidelijke melding.
      - Zonder hardware hash wordt er GEEN (lege) regel weggeschreven.
      - Met -Append worden bestaande geldige regels behouden en wordt hetzelfde apparaat
        (zelfde serienummer en hash) niet dubbel toegevoegd. Heeft een apparaat een nieuwe
        hash gekregen, dan wordt de oude regel vervangen.
      - Een bestaand bestand met puntkomma's (bijv. opgeslagen met Nederlandse Excel), lege
        regels, aanhalingstekens of Unicode-codering wordt pas omgezet na een J/N-vraag en
        nadat er een back-up van het origineel is gemaakt. Onbekende kolommen of half gevulde
        regels worden nooit 'gerepareerd'; dan stopt het script zonder iets te wijzigen.
      - De volledige hash verschijnt niet op het scherm of in het logbestand (tenzij -ShowHash).
      - Afsluiten gebeurt alleen met -Shutdown, alleen na succes en alleen na een J/N-vraag.

    Exitcodes (handig voor GetAutoPilot.cmd of andere automatisering):
      0 = gelukt (of -WhatIf)        1 = hash/serienummer niet kunnen uitlezen
      2 = probleem met het CSV-bestand 3 = geen beheerdersrechten of ontbrekende vereisten
      4 = afgebroken door de gebruiker

.PARAMETER OutputFile
    Pad van het CSV-bestand. Standaard AutopilotHWID.csv in de map van het script
    (handig op een USB-stick). Bestaat de map nog niet, dan wordt die aangemaakt.

.PARAMETER Append
    Voegt het apparaat toe aan een bestaand CSV-bestand in plaats van het te overschrijven.
    Bestaande geldige regels blijven behouden; dubbele apparaten worden niet opnieuw toegevoegd.

.PARAMETER GroupTag
    Optionele Group Tag voor Autopilot (bijv. 'Kantoor'). Voegt de kolom 'Group Tag' toe.
    Alleen gewone tekens (ASCII), zonder komma of aanhalingsteken.

.PARAMETER ComputerName
    Optioneel: een of meer externe computers. Standaard wordt de lokale computer uitgelezen
    (zonder WinRM). Voor externe computers moet WinRM/PowerShell Remoting daar AL
    ingeschakeld zijn en heb je beheerdersrechten op die computer nodig. Dit script zet
    remoting nergens aan.

.PARAMETER Credential
    Optionele referenties voor -ComputerName. Wordt niet gebruikt voor de lokale computer.

.PARAMETER ShowHash
    Toont de volledige hardware hash op het scherm. Standaard alleen het begin en eind.

.PARAMETER Shutdown
    Sluit de lokale computer na een geslaagde uitlezing af (na een J/N-vraag).
    Wordt overgeslagen bij fouten, bij -WhatIf of bij externe computers.

.PARAMETER Force
    Slaat de J/N-vragen over (overschrijven, omzetten van een bestaand bestand, afsluiten).

.PARAMETER PassThru
    Geeft per computer een object met het resultaat terug (voor verdere verwerking).

.EXAMPLE
    .\Get-AutopilotHardwareHash.ps1

    Leest de lokale computer uit en schrijft AutopilotHWID.csv naast het script.
    Bestaat het bestand al, dan wordt eerst gevraagd of het overschreven mag worden.

.EXAMPLE
    .\Get-AutopilotHardwareHash.ps1 -Append -GroupTag 'Kantoor'

    Voegt dit apparaat met Group Tag 'Kantoor' toe aan AutopilotHWID.csv naast het script
    (zoals GetAutoPilot.cmd doet). Handig om met één USB-stick meerdere apparaten te verzamelen.

.EXAMPLE
    .\Get-AutopilotHardwareHash.ps1 -OutputFile 'C:\HWID\AutopilotHWID.csv' -Append -Shutdown

    Leest uit, voegt toe aan C:\HWID\AutopilotHWID.csv en vraagt daarna (J/N) of de
    computer mag afsluiten.

.EXAMPLE
    .\Get-AutopilotHardwareHash.ps1 -ComputerName 'PC-VOORBEELD01', 'PC-VOORBEELD02' -Credential (Get-Credential) -OutputFile 'C:\temp\AutopilotHWID.csv' -Append

    Leest twee externe computers uit via CIM/WinRM (remoting moet daar al aan staan).

.EXAMPLE
    .\Get-AutopilotHardwareHash.ps1 -WhatIf

    Leest uit en toont het resultaat, maar schrijft geen CSV-bestand en sluit niet af.

.INPUTS
    Geen.

.OUTPUTS
    Een CSV-bestand voor Intune, een logbestand (<naam>.log) naast het CSV-bestand en,
    met -PassThru, één object per computer.

.NOTES
    Auteur   : RJ Lachman
    Versie   : 1.4.0
    Vereisten: Windows 10/11 (volledige Windows, niet WinPE), Windows PowerShell 5.1 of PowerShell 7+,
               lokaal uitvoeren als Administrator. Draai het script op het apparaat zelf.
    Eigen implementatie; bevat geen code uit Microsofts Get-WindowsAutopilotInfo.ps1.
    Intune-eisen voor het CSV-bestand: https://learn.microsoft.com/autopilot/add-devices
#>
[CmdletBinding(SupportsShouldProcess, ConfirmImpact = 'Medium')]
param(
    [Parameter()]
    [ValidateNotNullOrEmpty()]
    [ValidatePattern('\.csv$')]
    [string]$OutputFile = (Join-Path -Path $PSScriptRoot -ChildPath 'AutopilotHWID.csv'),

    [Parameter()]
    [switch]$Append,

    [Parameter()]
    [ValidateLength(1, 200)]
    [ValidateScript({
            if ($_ -match '^[\x20-\x7E]+$' -and $_ -notmatch '[,";]' -and $_.Trim() -eq $_) { $true }
            else { throw 'Gebruik alleen gewone tekens (ASCII) zonder komma, puntkomma, aanhalingsteken of spaties aan begin/eind.' }
        })]
    [string]$GroupTag,

    [Parameter()]
    [ValidateNotNullOrEmpty()]
    [string[]]$ComputerName = @('localhost'),

    [Parameter()]
    [System.Management.Automation.PSCredential]
    [System.Management.Automation.Credential()]
    $Credential = [System.Management.Automation.PSCredential]::Empty,

    [Parameter()]
    [switch]$ShowHash,

    [Parameter()]
    [switch]$Shutdown,

    [Parameter()]
    [switch]$Force,

    [Parameter()]
    [switch]$PassThru
)

# --- Constanten ---------------------------------------------------------------
$script:ColSerial = 'Device Serial Number'
$script:ColProductId = 'Windows Product ID'
$script:ColHash = 'Hardware Hash'
$script:ColGroupTag = 'Group Tag'
$script:ColAssignedUser = 'Assigned User'
# Volgorde zoals Intune die verwacht (headers zijn hoofdlettergevoelig).
$script:KnownColumns = @($script:ColSerial, $script:ColProductId, $script:ColHash, $script:ColGroupTag, $script:ColAssignedUser)
# Serienummers die fabrikanten als 'leeg' gebruiken: hierop niet ontdubbelen.
$script:GenericSerials = @('', '0', 'none', 'default string', 'to be filled by o.e.m.', 'system serial number',
    'not specified', 'not applicable', 'chassis serial number', '0123456789', '1234567890', 'n/a')
$script:IntuneMaxRows = 500

$whatIfRequested = [bool]$WhatIfPreference
$script:LogFile = $null

# --- Hulpfuncties -------------------------------------------------------------
function Write-HwidLog {
    <#
    .SYNOPSIS
        Schrijft een regel naar het scherm en (indien mogelijk) naar het logbestand.
    #>
    param(
        [Parameter(Mandatory)]
        [AllowEmptyString()]
        [string]$Message,

        [Parameter()]
        [ValidateSet('INFO', 'OK', 'WARN', 'FOUT')]
        [string]$Level = 'INFO'
    )
    $color = switch ($Level) {
        'OK' { 'Green' }
        'WARN' { 'Yellow' }
        'FOUT' { 'Red' }
        default { 'Cyan' }
    }
    $line = '[{0}] [{1}] {2}' -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $Level, $Message
    Write-Host $line -ForegroundColor $color
    if ($script:LogFile) {
        try {
            # Bewust geen Add-Content: dat zou onder -WhatIf alleen 'What if'-meldingen geven.
            [System.IO.File]::AppendAllText($script:LogFile, $line + [Environment]::NewLine, [System.Text.UTF8Encoding]::new($false))
        }
        catch {
            Write-Warning "Kan niet naar logbestand schrijven ($($script:LogFile)): $($_.Exception.Message). Loggen naar bestand wordt uitgeschakeld."
            $script:LogFile = $null
        }
    }
}

function Test-IsAdministrator {
    <#
    .SYNOPSIS
        Geeft $true terug als de huidige sessie verhoogde beheerdersrechten heeft.
    #>
    $identity = [System.Security.Principal.WindowsIdentity]::GetCurrent()
    $principal = [System.Security.Principal.WindowsPrincipal]::new($identity)
    return $principal.IsInRole([System.Security.Principal.WindowsBuiltInRole]::Administrator)
}

function Test-IsLocalComputer {
    <#
    .SYNOPSIS
        Bepaalt of een computernaam naar de lokale computer verwijst.
    #>
    param(
        [Parameter(Mandatory)]
        [string]$Name
    )
    $n = $Name.Trim().ToLowerInvariant()
    $local = @('localhost', '.', '127.0.0.1', '::1', $env:COMPUTERNAME.ToLowerInvariant())
    if ($n -in $local) { return $true }
    return ($n.Split('.')[0] -eq $env:COMPUTERNAME.ToLowerInvariant() -and $n.Contains('.'))
}

function Get-MaskedHash {
    <#
    .SYNOPSIS
        Verkort een hash voor weergave: begin...eind (lengte).
    #>
    param(
        [Parameter(Mandatory)]
        [string]$Hash
    )
    if ($Hash.Length -le 24) { return $Hash }
    return '{0}...{1} ({2} tekens)' -f $Hash.Substring(0, 10), $Hash.Substring($Hash.Length - 10), $Hash.Length
}

function Test-GenericSerial {
    <#
    .SYNOPSIS
        Geeft $true terug voor nietszeggende serienummers (bijv. 'To be filled by O.E.M.').
    #>
    param(
        [Parameter()]
        [AllowEmptyString()]
        [string]$Serial
    )
    return ([string]$Serial).Trim().ToLowerInvariant() -in $script:GenericSerials
}

function Read-YesNoAnswer {
    <#
    .SYNOPSIS
        Stelt een J/N-vraag tot er een geldig antwoord is. Geeft $true terug bij J/j/Ja/ja.
    #>
    param(
        [Parameter(Mandatory)]
        [string]$Question
    )
    $answer = $null
    while ($answer -notin @('J', 'j', 'Ja', 'ja', 'N', 'n', 'Nee', 'nee')) {
        $answer = Read-Host "$Question (J/N)"
        if ($null -eq $answer) { return $false }
        $answer = $answer.Trim()
    }
    return ($answer -in @('J', 'j', 'Ja', 'ja'))
}

function Get-HwidRecord {
    <#
    .SYNOPSIS
        Leest serienummer, hardware hash en wat extra info uit van één computer.
    #>
    param(
        [Parameter(Mandatory)]
        [string]$Computer,

        [Parameter()]
        [System.Management.Automation.PSCredential]
        $Cred = [System.Management.Automation.PSCredential]::Empty
    )

    $result = [pscustomobject]@{
        ComputerName  = $Computer
        SerialNumber  = $null
        HardwareHash  = $null
        Manufacturer  = $null
        Model         = $null
        HashPresent   = $false
        Status        = 'Mislukt'
        Message       = $null
    }

    $session = $null
    $cimParams = @{ ErrorAction = 'Stop' }
    try {
        if (-not (Test-IsLocalComputer -Name $Computer)) {
            # Extern: CIM via WinRM. Remoting moet op de doelcomputer al aan staan.
            $sessionParams = @{ ComputerName = $Computer; ErrorAction = 'Stop' }
            if ($Cred -and $Cred -ne [System.Management.Automation.PSCredential]::Empty) { $sessionParams['Credential'] = $Cred }
            try {
                $session = New-CimSession @sessionParams
            }
            catch {
                $result.Message = "Geen CIM/WinRM-verbinding met $Computer ($($_.Exception.Message)). Controleer of WinRM daar aan staat, of draai het script op het apparaat zelf."
                return $result
            }
            $cimParams['CimSession'] = $session
        }
        # Lokaal: geen -CimSession/-ComputerName, dus geen WinRM nodig.

        $bios = Get-CimInstance @cimParams -ClassName Win32_BIOS
        $result.SerialNumber = ([string]$bios.SerialNumber).Trim()

        try {
            $cs = Get-CimInstance @cimParams -ClassName Win32_ComputerSystem
            $result.Manufacturer = ([string]$cs.Manufacturer).Trim()
            $result.Model = ([string]$cs.Model).Trim()
        }
        catch {
            Write-Verbose "Merk/model niet beschikbaar: $($_.Exception.Message)"
        }

        try {
            $board = Get-CimInstance @cimParams -ClassName Win32_BaseBoard
            if ([string]::IsNullOrWhiteSpace([string]$board.Manufacturer) -or [string]::IsNullOrWhiteSpace([string]$board.SerialNumber)) {
                Write-HwidLog "$($Computer): het moederbord geeft geen fabrikant of serienummer door. Intune kan dit apparaat weigeren met 'InvalidZtdHardwareHash'." -Level WARN
            }
        }
        catch {
            Write-Verbose "Win32_BaseBoard niet beschikbaar: $($_.Exception.Message)"
        }

        try {
            $devDetail = Get-CimInstance @cimParams -Namespace 'root/cimv2/mdm/dmmap' -ClassName 'MDM_DevDetail_Ext01' `
                -Filter "InstanceID='Ext' AND ParentID='./DevDetail'"
        }
        catch {
            $result.Message = "De MDM-klasse met de hardware hash is niet beschikbaar ($($_.Exception.Message)). " +
            'Draai het script in volledige Windows 10/11 (niet in WinPE) en als Administrator.'
            return $result
        }

        $hash = if ($devDetail) { ([string]$devDetail.DeviceHardwareData).Trim() } else { '' }
        if ([string]::IsNullOrWhiteSpace($hash)) {
            $result.Message = 'Windows gaf geen hardware hash terug. Mogelijke oorzaken: geen beheerdersrechten, een virtuele machine ' +
            'zonder (v)TPM/ondersteuning, WinPE in plaats van volledige Windows, of een beschadigde WMI-repository.'
            return $result
        }
        if ($hash -notmatch '^[A-Za-z0-9+/=]+$') {
            $result.Message = 'De uitgelezen hardware hash bevat onverwachte tekens en is daarom niet weggeschreven.'
            return $result
        }
        $result.HardwareHash = $hash
        $result.HashPresent = $true

        if ([string]::IsNullOrWhiteSpace($result.SerialNumber)) {
            $result.Message = 'Hardware hash gevonden, maar het BIOS geeft geen serienummer. Intune vereist een serienummer; regel niet weggeschreven.'
            return $result
        }
        if ($result.SerialNumber -notmatch '^[\x20-\x7E]+$' -or $result.SerialNumber -match '[,";]') {
            $result.Message = "Het serienummer '$($result.SerialNumber)' bevat tekens die niet in een Intune-CSV passen; regel niet weggeschreven."
            return $result
        }

        $result.Status = 'Gelukt'
        return $result
    }
    catch {
        $result.Message = "Uitlezen mislukt: $($_.Exception.Message)"
        return $result
    }
    finally {
        if ($session) { Remove-CimSession -CimSession $session -ErrorAction SilentlyContinue -WhatIf:$false }
    }
}

function Read-AutopilotCsv {
    <#
    .SYNOPSIS
        Leest en controleert een bestaand Autopilot-CSV-bestand.
    .DESCRIPTION
        Geeft een object terug met de kolommen, de regels (als hashtables), of het bestand
        omgezet moet worden (en waarom) en eventuele blokkerende fouten.
    #>
    param(
        [Parameter(Mandatory)]
        [string]$Path
    )

    $info = [pscustomobject]@{
        Columns      = [System.Collections.Generic.List[string]]::new()
        Rows         = [System.Collections.Generic.List[hashtable]]::new()
        Issues       = [System.Collections.Generic.List[string]]::new()   # te repareren
        Errors       = [System.Collections.Generic.List[string]]::new()   # blokkerend
    }

    $bytes = [System.IO.File]::ReadAllBytes($Path)
    if ($bytes.Length -ge 2 -and (($bytes[0] -eq 0xFF -and $bytes[1] -eq 0xFE) -or ($bytes[0] -eq 0xFE -and $bytes[1] -eq 0xFF))) {
        $info.Issues.Add('bestand is opgeslagen als Unicode (UTF-16); Intune wil ANSI')
    }
    elseif ($bytes.Length -ge 3 -and $bytes[0] -eq 0xEF -and $bytes[1] -eq 0xBB -and $bytes[2] -eq 0xBF) {
        $info.Issues.Add('bestand begint met een UTF-8 BOM; Intune wil ANSI zonder BOM')
    }

    # ReadAllLines herkent de BOM (UTF-8/UTF-16) zelf.
    $lines = @([System.IO.File]::ReadAllLines($Path) | ForEach-Object { $_.TrimEnd("`r") })
    $nonEmpty = @($lines | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })
    if ($nonEmpty.Count -eq 0) {
        # Leeg bestand: niets te behouden, gewoon opnieuw opbouwen.
        return $info
    }

    $header = $nonEmpty[0]
    $delimiter = $null
    if ($header.Contains(',')) { $delimiter = ',' }
    elseif ($header.Contains(';')) { $delimiter = ';'; $info.Issues.Add('puntkomma als scheidingsteken (bijv. opgeslagen met Nederlandse Excel); Intune wil komma''s') }
    elseif ($header.Contains("`t")) { $delimiter = "`t"; $info.Issues.Add('tab als scheidingsteken; Intune wil komma''s') }
    else {
        $info.Errors.Add("de kopregel '$header' heeft geen herkenbaar scheidingsteken")
        return $info
    }
    $quoteIssue = 'aanhalingstekens in het bestand; Intune wil geen aanhalingstekens'
    if ($header.Contains('"')) { $info.Issues.Add($quoteIssue) }

    foreach ($rawName in $header.Split($delimiter)) {
        $name = $rawName.Trim().Trim('"').Trim()
        $known = $script:KnownColumns | Where-Object { $_ -eq $name }   # -eq is hoofdletterongevoelig
        if (-not $known) {
            $info.Errors.Add("onbekende kolom '$name' (toegestaan: $($script:KnownColumns -join ', '))")
            continue
        }
        if (-not ($script:KnownColumns -ccontains $name)) { $info.Issues.Add("kolomnaam '$name' heeft verkeerde hoofdletters (moet '$known' zijn)") }
        if ($info.Columns -contains $known) { $info.Errors.Add("kolom '$known' komt dubbel voor"); continue }
        $info.Columns.Add([string]$known)
    }
    foreach ($required in @($script:ColSerial, $script:ColProductId, $script:ColHash)) {
        if ($info.Columns -notcontains $required) { $info.Errors.Add("verplichte kolom '$required' ontbreekt") }
    }
    if ($info.Errors.Count -gt 0) { return $info }

    $emptyRows = 0
    $headerIndex = [array]::IndexOf($lines, $header)
    for ($i = $headerIndex + 1; $i -lt $lines.Count; $i++) {
        $lineNumber = $i + 1
        $line = $lines[$i]
        if ([string]::IsNullOrWhiteSpace($line)) { $emptyRows++; continue }
        if ($line -match '[^\x00-\x7F]') {
            # ASCII-uitvoer zou deze tekens stilletjes in '?' veranderen: liever stoppen.
            $info.Errors.Add("regel $($lineNumber): bevat speciale tekens (geen ASCII), bijv. letters met accenten")
            continue
        }
        if ($line.Contains('"') -and $info.Issues -notcontains $quoteIssue) { $info.Issues.Add($quoteIssue) }
        $fields = @($line.Split($delimiter) | ForEach-Object { $_.Trim().Trim('"').Trim() })
        if ($fields.Count -gt $info.Columns.Count) {
            # Alleen lege extra velden (bijv. 'a,b,c,,') zijn onschuldig.
            $extra = @($fields[$info.Columns.Count..($fields.Count - 1)] | Where-Object { $_ -ne '' })
            if ($extra.Count -gt 0) {
                $info.Errors.Add("regel $($lineNumber): meer velden ($($fields.Count)) dan kolommen ($($info.Columns.Count))")
                continue
            }
        }
        $row = @{}
        for ($c = 0; $c -lt $info.Columns.Count; $c++) {
            $row[$info.Columns[$c]] = if ($c -lt $fields.Count) { $fields[$c] } else { '' }
        }
        $serial = $row[$script:ColSerial]
        $hash = $row[$script:ColHash]
        if ([string]::IsNullOrWhiteSpace($serial) -and [string]::IsNullOrWhiteSpace($hash)) {
            # Bijv. ';;' of ',,' : een lege regel zonder apparaat.
            $emptyRows++
            continue
        }
        if ([string]::IsNullOrWhiteSpace($serial) -or [string]::IsNullOrWhiteSpace($hash)) {
            $info.Errors.Add("regel $($lineNumber): serienummer of hardware hash ontbreekt (half gevulde regel)")
            continue
        }
        if ($hash -notmatch '^[A-Za-z0-9+/=]+$') {
            $info.Errors.Add("regel $($lineNumber): de hardware hash bevat onverwachte tekens")
            continue
        }
        $info.Rows.Add($row)
    }
    if ($emptyRows -gt 0) { $info.Issues.Add("$emptyRows lege regel(s) zonder apparaat") }
    return $info
}

function ConvertTo-AutopilotCsvText {
    <#
    .SYNOPSIS
        Zet kolommen en regels om naar Intune-CSV-tekst (komma, geen aanhalingstekens, CRLF).
    #>
    param(
        [Parameter(Mandatory)]
        [string[]]$Columns,

        [Parameter()]
        [AllowEmptyCollection()]
        [hashtable[]]$Rows = @()
    )
    $sb = [System.Text.StringBuilder]::new()
    [void]$sb.Append(($Columns -join ',')).Append("`r`n")
    foreach ($row in $Rows) {
        $values = foreach ($col in $Columns) { if ($row.ContainsKey($col) -and $null -ne $row[$col]) { [string]$row[$col] } else { '' } }
        [void]$sb.Append(($values -join ',')).Append("`r`n")
    }
    return $sb.ToString()
}

function Save-AutopilotCsv {
    <#
    .SYNOPSIS
        Schrijft de CSV-tekst veilig weg (eerst naar een tijdelijk bestand, daarna vervangen).
    #>
    param(
        [Parameter(Mandatory)]
        [string]$Path,

        [Parameter(Mandatory)]
        [string]$Content
    )
    # ASCII = ANSI-compatibel voor deze inhoud (alles is vooraf op ASCII gecontroleerd), zonder BOM.
    $encoding = [System.Text.Encoding]::ASCII
    $tempFile = "$Path.tmp"
    [System.IO.File]::WriteAllText($tempFile, $Content, $encoding)
    if ([System.IO.File]::Exists($Path)) { [System.IO.File]::Delete($Path) }
    [System.IO.File]::Move($tempFile, $Path)
}

# --- Start --------------------------------------------------------------------
$exitCode = 0
$results = [System.Collections.Generic.List[object]]::new()

try {
    if ($PSVersionTable.PSEdition -eq 'Core' -and -not $IsWindows) {
        Write-Host 'Dit script werkt alleen op Windows.' -ForegroundColor Red
        exit 3
    }

    # Pad normaliseren (relatief pad t.o.v. de huidige map).
    $OutputFile = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutputFile)
    $outputDir = Split-Path -Path $OutputFile -Parent

    if (-not $whatIfRequested -and (Test-Path -LiteralPath $outputDir -PathType Container)) {
        $script:LogFile = Join-Path -Path $outputDir -ChildPath (([System.IO.Path]::GetFileNameWithoutExtension($OutputFile)) + '.log')
    }

    $mode = if ($whatIfRequested) { ' (WhatIf: er wordt niets weggeschreven)' } else { '' }
    Write-HwidLog "Autopilot hardware hash uitlezen gestart door $env:USERDOMAIN\$env:USERNAME op $env:COMPUTERNAME$mode"
    Write-HwidLog "Uitvoerbestand: $OutputFile"

    $hasLocal = @($ComputerName | Where-Object { Test-IsLocalComputer -Name $_ }).Count -gt 0
    if ($hasLocal -and -not (Test-IsAdministrator)) {
        Write-HwidLog 'Geen beheerdersrechten. Start PowerShell met "Als administrator uitvoeren" of gebruik GetAutoPilot.cmd (vraagt zelf om rechten).' -Level FOUT
        exit 3
    }
    if ($hasLocal -and (Test-Path -LiteralPath 'HKLM:\SYSTEM\CurrentControlSet\Control\MiniNT')) {
        Write-HwidLog 'Dit lijkt WinPE te zijn. De hardware hash is alleen in volledige Windows (bijv. tijdens OOBE via Shift+F10) uit te lezen.' -Level FOUT
        exit 3
    }
    if ($Credential -ne [System.Management.Automation.PSCredential]::Empty -and -not ($ComputerName | Where-Object { -not (Test-IsLocalComputer -Name $_) })) {
        Write-HwidLog '-Credential wordt genegeerd voor de lokale computer.' -Level WARN
    }

    # --- Uitlezen -------------------------------------------------------------
    foreach ($computer in ($ComputerName | ForEach-Object { $_.Trim() } | Where-Object { $_ } | Select-Object -Unique)) {
        Write-HwidLog "Uitlezen: $computer"
        $record = Get-HwidRecord -Computer $computer -Cred $Credential
        $results.Add($record)

        $hashText = if ($record.HardwareHash) { if ($ShowHash) { $record.HardwareHash } else { Get-MaskedHash -Hash $record.HardwareHash } } else { '-' }
        Write-Host ''
        Write-Host "  Computer      : $($record.ComputerName)"
        Write-Host "  Merk / model  : $($record.Manufacturer) / $($record.Model)"
        Write-Host "  Serienummer   : $($record.SerialNumber)"
        Write-Host "  Hash aanwezig : $(if ($record.HashPresent) { 'Ja' } else { 'Nee' })" -ForegroundColor $(if ($record.HashPresent) { 'Green' } else { 'Red' })
        if ($ShowHash -or $record.HardwareHash) { Write-Host "  Hardware hash : $hashText" }
        Write-Host ''

        if ($record.Status -eq 'Gelukt') {
            Write-HwidLog "$($computer): serienummer $($record.SerialNumber), hash $(Get-MaskedHash -Hash $record.HardwareHash)" -Level OK
            if (Test-GenericSerial -Serial $record.SerialNumber) {
                Write-HwidLog "$($computer): het serienummer '$($record.SerialNumber)' is nietszeggend; controleer het apparaat in Intune na de import." -Level WARN
            }
        }
        else {
            Write-HwidLog "$($computer): $($record.Message)" -Level FOUT
            $exitCode = 1
        }
    }

    $good = @($results | Where-Object { $_.Status -eq 'Gelukt' })
    if ($good.Count -eq 0) {
        Write-HwidLog 'Er is niets uitgelezen. Er is GEEN regel naar het CSV-bestand geschreven.' -Level FOUT
        exit 1
    }

    # --- Bestaand bestand controleren ----------------------------------------------
    $columns = [System.Collections.Generic.List[string]]::new()
    $columns.AddRange([string[]]@($script:ColSerial, $script:ColProductId, $script:ColHash))
    $rows = [System.Collections.Generic.List[hashtable]]::new()
    $needsBackup = $false
    $fileExists = Test-Path -LiteralPath $OutputFile -PathType Leaf

    if ($fileExists -and $Append) {
        $existing = Read-AutopilotCsv -Path $OutputFile
        if ($existing.Errors.Count -gt 0) {
            Write-HwidLog "Het bestaande bestand $OutputFile kan niet veilig worden aangevuld:" -Level FOUT
            $existing.Errors | ForEach-Object { Write-HwidLog "  - $_" -Level FOUT }
            Write-HwidLog 'Er is niets gewijzigd. Herstel het bestand in Kladblok of kies een ander bestand met -OutputFile.' -Level FOUT
            exit 2
        }
        if ($existing.Columns.Count -gt 0) {
            $columns.Clear()
            $columns.AddRange([string[]]@($script:KnownColumns | Where-Object { $existing.Columns -contains $_ }))
        }
        foreach ($r in $existing.Rows) { $rows.Add($r) }
        if ($existing.Issues.Count -gt 0) {
            Write-HwidLog "Het bestaande bestand moet worden omgezet naar het Intune-formaat:" -Level WARN
            $existing.Issues | ForEach-Object { Write-HwidLog "  - $_" -Level WARN }
            Write-HwidLog "De $($rows.Count) geldige apparaatregel(s) blijven behouden; er wordt eerst een back-up gemaakt." -Level WARN
            $needsBackup = $true
            if (-not $whatIfRequested -and -not $Force) {
                if (-not (Read-YesNoAnswer -Question 'Bestand omzetten en daarna aanvullen?')) {
                    Write-HwidLog 'Afgebroken. Er is niets gewijzigd.' -Level WARN
                    exit 4
                }
            }
        }
    }
    elseif ($fileExists -and -not $Append) {
        Write-HwidLog "Het bestand $OutputFile bestaat al. Gebruik -Append om het apparaat toe te voegen." -Level WARN
        if (-not $whatIfRequested -and -not $Force) {
            if (-not (Read-YesNoAnswer -Question 'Bestaand bestand overschrijven? (Kies N en gebruik -Append om toe te voegen)')) {
                Write-HwidLog 'Afgebroken. Er is niets gewijzigd.' -Level WARN
                exit 4
            }
        }
        $needsBackup = $true
    }

    if ($GroupTag -and $columns -notcontains $script:ColGroupTag) {
        if ($rows.Count -gt 0) { Write-HwidLog "Kolom '$($script:ColGroupTag)' wordt toegevoegd; bestaande regels krijgen een lege Group Tag." -Level WARN }
        $wanted = @($columns) + $script:ColGroupTag
        $columns.Clear()
        $columns.AddRange([string[]]@($script:KnownColumns | Where-Object { $wanted -contains $_ }))
    }

    # --- Regels samenvoegen (zonder dubbelingen) ----------------------------------
    $added = 0; $replaced = 0; $skipped = 0
    foreach ($rec in $good) {
        $newRow = @{
            $script:ColSerial    = $rec.SerialNumber
            $script:ColProductId = ''
            $script:ColHash      = $rec.HardwareHash
        }
        if ($GroupTag) { $newRow[$script:ColGroupTag] = $GroupTag }

        $sameHash = @($rows | Where-Object { $_[$script:ColHash] -ceq $rec.HardwareHash })
        if ($sameHash.Count -gt 0) {
            $tagChanged = $GroupTag -and ($sameHash[0][$script:ColGroupTag] -cne $GroupTag)
            if ($tagChanged) {
                $sameHash[0][$script:ColGroupTag] = $GroupTag
                Write-HwidLog "$($rec.ComputerName): staat al in het bestand; Group Tag bijgewerkt naar '$GroupTag'." -Level WARN
                $replaced++
            }
            else {
                Write-HwidLog "$($rec.ComputerName): staat al in het bestand (zelfde hash), niet opnieuw toegevoegd." -Level OK
                $skipped++
            }
            continue
        }

        if (-not (Test-GenericSerial -Serial $rec.SerialNumber)) {
            $sameSerial = @($rows | Where-Object { $_[$script:ColSerial] -eq $rec.SerialNumber })
            if ($sameSerial.Count -gt 0) {
                # Zelfde apparaat, nieuwe hash (bijv. na moederbord- of TPM-wissel): oude regel op dezelfde plek vervangen.
                # Group Tag / Assigned User van de oude regel blijven behouden als je ze nu niet opgeeft.
                $first = $sameSerial[0]
                foreach ($col in @($script:ColGroupTag, $script:ColAssignedUser)) {
                    if (-not $newRow.ContainsKey($col) -and $first.ContainsKey($col)) { $newRow[$col] = $first[$col] }
                }
                $rows[$rows.IndexOf($first)] = $newRow
                foreach ($old in @($sameSerial | Select-Object -Skip 1)) { [void]$rows.Remove($old) }
                Write-HwidLog "$($rec.ComputerName): serienummer $($rec.SerialNumber) stond er al met een andere hash; oude regel vervangen." -Level WARN
                $replaced++
                continue
            }
        }
        $rows.Add($newRow)
        $added++
    }

    if ($rows.Count -gt $script:IntuneMaxRows) {
        Write-HwidLog "Het bestand bevat $($rows.Count) apparaten. Intune importeert maximaal $($script:IntuneMaxRows) per CSV; splits het bestand." -Level WARN
    }

    # --- Wegschrijven ---------------------------------------------------------------
    $content = ConvertTo-AutopilotCsvText -Columns $columns.ToArray() -Rows $rows.ToArray()
    $summary = "$added toegevoegd, $replaced bijgewerkt, $skipped al aanwezig; totaal $($rows.Count) apparaat/apparaten"

    if ($PSCmdlet.ShouldProcess($OutputFile, "Intune-CSV schrijven ($summary)")) {
        $WhatIfPreference = $false
        try {
            if (-not (Test-Path -LiteralPath $outputDir -PathType Container)) {
                New-Item -Path $outputDir -ItemType Directory -Force -ErrorAction Stop | Out-Null
                $script:LogFile = Join-Path -Path $outputDir -ChildPath (([System.IO.Path]::GetFileNameWithoutExtension($OutputFile)) + '.log')
            }
            if ($needsBackup -and (Test-Path -LiteralPath $OutputFile -PathType Leaf)) {
                $backup = Join-Path -Path $outputDir -ChildPath ('{0}_backup_{1}.csv' -f [System.IO.Path]::GetFileNameWithoutExtension($OutputFile), (Get-Date -Format 'yyyyMMdd_HHmmss'))
                Copy-Item -LiteralPath $OutputFile -Destination $backup -ErrorAction Stop
                Write-HwidLog "Back-up van het oude bestand: $backup"
            }
            Save-AutopilotCsv -Path $OutputFile -Content $content
            Write-HwidLog "CSV opgeslagen: $OutputFile ($summary)." -Level OK
        }
        catch {
            Write-HwidLog "Opslaan in $OutputFile mislukt: $($_.Exception.Message)" -Level FOUT
            # Terugvaloptie: lokale schijf, zodat de uitgelezen hash niet verloren gaat (bijv. bij een schrijfbeveiligde USB-stick).
            $fallbackDir = Join-Path -Path $env:SystemDrive -ChildPath 'HWID'
            $fallback = Join-Path -Path $fallbackDir -ChildPath ('AutopilotHWID_{0}_{1}.csv' -f $env:COMPUTERNAME, (Get-Date -Format 'yyyyMMdd_HHmmss'))
            try {
                if (-not (Test-Path -LiteralPath $fallbackDir)) { New-Item -Path $fallbackDir -ItemType Directory -Force -ErrorAction Stop | Out-Null }
                $fallbackRows = @($rows | Where-Object { $r = $_; $good | Where-Object { $_.HardwareHash -ceq $r[$script:ColHash] } })
                Save-AutopilotCsv -Path $fallback -Content (ConvertTo-AutopilotCsvText -Columns $columns.ToArray() -Rows $fallbackRows)
                Write-HwidLog "Alleen het/de nieuw uitgelezen apparaat/apparaten is/zijn opgeslagen in: $fallback" -Level WARN
            }
            catch {
                Write-HwidLog "Ook opslaan in $fallback is mislukt: $($_.Exception.Message)" -Level FOUT
            }
            exit 2
        }
    }
    else {
        Write-HwidLog "WhatIf: zou $OutputFile schrijven ($summary)."
    }

    if ($PassThru) {
        $results | Select-Object ComputerName, SerialNumber, Manufacturer, Model, HashPresent, Status, Message
    }

    # --- Optioneel afsluiten -----------------------------------------------------------
    if ($Shutdown) {
        if ($exitCode -ne 0) {
            Write-HwidLog 'Niet afgesloten: niet alle computers zijn gelukt.' -Level WARN
        }
        elseif (-not $hasLocal) {
            Write-HwidLog '-Shutdown geldt alleen voor de lokale computer; er wordt niets afgesloten.' -Level WARN
        }
        elseif ($whatIfRequested) {
            Write-HwidLog "WhatIf: zou $env:COMPUTERNAME afsluiten."
        }
        else {
            $doIt = $Force -or (Read-YesNoAnswer -Question "Het CSV-bestand is opgeslagen. $env:COMPUTERNAME nu afsluiten?")
            if ($doIt -and $PSCmdlet.ShouldProcess($env:COMPUTERNAME, 'Computer afsluiten')) {
                Write-HwidLog "$env:COMPUTERNAME wordt afgesloten." -Level WARN
                Stop-Computer -Force -ErrorAction Stop
            }
            else {
                Write-HwidLog 'Niet afgesloten.'
            }
        }
    }
}
catch {
    Write-HwidLog "Onverwachte fout: $($_.Exception.Message)" -Level FOUT
    exit 1
}

exit $exitCode
