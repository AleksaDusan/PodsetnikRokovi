<#
.SYNOPSIS
    Registruje (ili uklanja) zakazani zadatak koji vise puta dnevno pokrece PodsetnikRokovi.ps1.

.DESCRIPTION
    Zadatak se pravi u nalogu trenutnog korisnika, bez admin prava i bez cuvanja sifre.
    Pokrece se samo kada je korisnik prijavljen - to je uslov da moze da pristupi Excelu
    i Outlook profilu.

    Podrazumevano se pokrece u 08:00 i u 14:00, budi racunar iz spavanja (WakeToRun) i
    nadoknadjuje propusteno pokretanje ako racunar tada nije radio (StartWhenAvailable).

.PARAMETER Vremena
    Vremena dnevnog pokretanja, format HH:mm. Podrazumevano 08:00 i 14:00.

.PARAMETER Konfiguracija
    Putanja do konfiguracije koju zadatak prosledjuje skripti. Prazno = podsetnik.config.json
    pored skripte.

.PARAMETER BezBudjenja
    Ne trazi budjenje racunara - zadatak se izvrsava samo ako je racunar budan.

.PARAMETER UkljuciBudjenje
    Pokusava da u aktivnom planu napajanja ukljuci "Allow wake timers".

.PARAMETER Ukloni
    Brise postojeci zadatak.

.EXAMPLE
    powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\Instaliraj-Zadatak.ps1

.EXAMPLE
    powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\Instaliraj-Zadatak.ps1 -Vremena 08:00,14:00,17:30

.EXAMPLE
    powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\Instaliraj-Zadatak.ps1 -Ukloni
#>
[CmdletBinding()]
param(
    [string[]]$Vremena = @('08:00', '14:00'),
    [string]$ImeZadatka = 'Podsetnik rokovi (Excel - Outlook)',
    [string]$Konfiguracija = '',
    [switch]$BezBudjenja,
    [switch]$UkljuciBudjenje,
    [switch]$Ukloni
)

$ErrorActionPreference = 'Stop'

# GUID-ovi iz Windows plana napajanja: Sleep -> Allow wake timers
$GUID_SPAVANJE = '238C9FA8-0AAD-41ED-83F4-97BE242C8F20'
$GUID_TAJMERI  = 'BD3B718A-0680-4D9D-8AB2-E1D2B4AC806D'

function Procitaj-StanjeTajmera {
    <# Vraca 0 = iskljuceno, 1 = ukljuceno, 2 = samo vazni, $null = ne moze da se procita. #>
    try {
        $izlaz = & powercfg /query SCHEME_CURRENT $GUID_SPAVANJE $GUID_TAJMERI 2>&1
    } catch {
        return $null
    }
    $mreza = $null; $baterija = $null
    foreach ($linija in @($izlaz)) {
        $t = [string]$linija
        if ($t -match 'AC Power Setting Index:\s*0x([0-9a-fA-F]+)') {
            $mreza = [Convert]::ToInt32($Matches[1], 16)
        } elseif ($t -match 'DC Power Setting Index:\s*0x([0-9a-fA-F]+)') {
            $baterija = [Convert]::ToInt32($Matches[1], 16)
        }
    }
    if ($null -eq $mreza -and $null -eq $baterija) { return $null }
    return [pscustomobject]@{ Mreza = $mreza; Baterija = $baterija }
}

function Opisi-Tajmer {
    param($Vrednost)
    switch ($Vrednost) {
        0       { return 'isključeno' }
        1       { return 'uključeno' }
        2       { return 'samo važni tajmeri' }
        default { return 'nepoznato' }
    }
}

$folder  = $PSScriptRoot
if (-not $folder) { $folder = (Get-Location).Path }
$skripta = Join-Path $folder 'PodsetnikRokovi.ps1'

# ---------------------------------------------------------------- uklanjanje
if ($Ukloni) {
    try {
        Unregister-ScheduledTask -TaskName $ImeZadatka -Confirm:$false
        Write-Host "Zadatak '$ImeZadatka' je uklonjen." -ForegroundColor Green
    } catch {
        Write-Host "Zadatak nije uklonjen: $($_.Exception.Message)" -ForegroundColor Red
    }
    return
}

if (-not (Test-Path -LiteralPath $skripta)) {
    throw "Ne nalazim PodsetnikRokovi.ps1 u folderu '$folder'. Drži oba fajla na istom mestu."
}

# ---------------------------------------------------------------- budjenje
if ($UkljuciBudjenje) {
    Write-Host 'Uključujem "Allow wake timers" u aktivnom planu napajanja...'
    foreach ($komanda in @('setacvalueindex', 'setdcvalueindex')) {
        & powercfg "/$komanda" SCHEME_CURRENT $GUID_SPAVANJE $GUID_TAJMERI 1 2>&1 | Out-Null
    }
    & powercfg /setactive SCHEME_CURRENT 2>&1 | Out-Null
    $stanje = Procitaj-StanjeTajmera
    if ($stanje -and $stanje.Mreza -eq 1) {
        Write-Host '  uspelo.' -ForegroundColor Green
    } else {
        Write-Host '  nije uspelo - plan napajanja je verovatno zaključan politikom firme. Traži od IT-a "Allow wake timers".' -ForegroundColor Yellow
    }
}

# ---------------------------------------------------------------- okidaci
$trigeri = @()
foreach ($v in $Vremena) {
    $vreme = [datetime]::MinValue
    if (-not [datetime]::TryParseExact(([string]$v).Trim(), 'HH:mm',
            [Globalization.CultureInfo]::InvariantCulture,
            [Globalization.DateTimeStyles]::None, [ref]$vreme)) {
        throw "Vreme mora biti u formatu HH:mm (na primer 08:00). Dobijeno: '$v'"
    }
    $trigeri += New-ScheduledTaskTrigger -Daily -At ([datetime]::Today.Add($vreme.TimeOfDay))
}
if ($trigeri.Count -eq 0) { throw 'Nije zadato nijedno vreme pokretanja.' }

# ---------------------------------------------------------------- zadatak
$powershell = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'
$argumenti  = '-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File "{0}"' -f $skripta
if ($Konfiguracija) {
    $putanjaKonf = $Konfiguracija
    if (-not [IO.Path]::IsPathRooted($putanjaKonf)) { $putanjaKonf = Join-Path $folder $putanjaKonf }
    $argumenti += ' -Konfiguracija "{0}"' -f $putanjaKonf
}

$akcija = New-ScheduledTaskAction -Execute $powershell -Argument $argumenti -WorkingDirectory $folder

$postavkeArg = @{
    StartWhenAvailable         = $true
    AllowStartIfOnBatteries    = $true
    DontStopIfGoingOnBatteries = $true
    MultipleInstances          = 'IgnoreNew'
    ExecutionTimeLimit         = (New-TimeSpan -Hours 1)
    RestartCount               = 2
    RestartInterval            = (New-TimeSpan -Minutes 10)
}
if (-not $BezBudjenja) { $postavkeArg['WakeToRun'] = $true }
$postavke = New-ScheduledTaskSettingsSet @postavkeArg

$princip = New-ScheduledTaskPrincipal -UserId "$env:USERDOMAIN\$env:USERNAME" `
                                      -LogonType Interactive -RunLevel Limited

try {
    Register-ScheduledTask -TaskName $ImeZadatka `
                           -Action $akcija `
                           -Trigger $trigeri `
                           -Settings $postavke `
                           -Principal $princip `
                           -Description ('Cita Excel sa rokovima i salje mail podsetnik. Pokretanja: {0}.' -f ($Vremena -join ', ')) `
                           -Force | Out-Null

    $opisBudjenja = 'da (iz spavanja ili hibernacije)'
    if ($BezBudjenja) { $opisBudjenja = 'ne' }

    Write-Host ''
    Write-Host "Zadatak '$ImeZadatka' je registrovan." -ForegroundColor Green
    Write-Host ("  pokretanja:     {0}, svakog dana" -f ($Vremena -join ' i '))
    Write-Host ("  budi računar:   {0}" -f $opisBudjenja)
    Write-Host  '  propušteno:     nadoknađuje se čim se računar upali'
    Write-Host  '  radi samo dok si prijavljen (uslov za Excel i Outlook)'
    Write-Host ''
    Write-Host "Provera:          Get-ScheduledTask -TaskName '$ImeZadatka' | Get-ScheduledTaskInfo"
    Write-Host "Ručno pokretanje: Start-ScheduledTask -TaskName '$ImeZadatka'"
    Write-Host "Uklanjanje:       .\Instaliraj-Zadatak.ps1 -Ukloni"
}
catch {
    Write-Host ''
    Write-Host "Registracija preko PowerShell-a nije prošla: $($_.Exception.Message)" -ForegroundColor Red
    Write-Host 'Onda ručno, kroz Task Scheduler (taskschd.msc) -> Create Task:' -ForegroundColor Yellow
    Write-Host "  Program:   $powershell"
    Write-Host "  Argumenti: $argumenti"
    Write-Host "  Start in:  $folder"
    Write-Host '  General  -> "Run only when user is logged on"'
    Write-Host ('  Triggers -> po jedan Daily okidac za svako vreme: {0}' -f ($Vremena -join ', '))
    Write-Host '  Conditions -> "Wake the computer to run this task"'
    Write-Host '  Settings -> "Run task as soon as possible after a scheduled start is missed"'
    return
}

# ---------------------------------------------------------------- upozorenja o budjenju
if (-not $BezBudjenja) {
    Write-Host ''
    $stanje = Procitaj-StanjeTajmera
    if ($null -eq $stanje) {
        Write-Host 'Nisam uspeo da pročitam podešavanje "Allow wake timers" iz plana napajanja.' -ForegroundColor Yellow
        Write-Host 'Proveri ručno: powercfg /query SCHEME_CURRENT SUB_SLEEP' -ForegroundColor Yellow
    } else {
        Write-Host ("Buđenje tajmerima u planu napajanja - na mreži: {0}, na bateriji: {1}" -f `
                    (Opisi-Tajmer $stanje.Mreza), (Opisi-Tajmer $stanje.Baterija))
        if ($stanje.Mreza -ne 1 -or $stanje.Baterija -ne 1) {
            Write-Host 'Dok je ovo isključeno, zadatak neće probuditi računar. Uključi sa:' -ForegroundColor Yellow
            Write-Host '  .\Instaliraj-Zadatak.ps1 -UkljuciBudjenje' -ForegroundColor Yellow
        }
    }
    Write-Host ''
    Write-Host 'Napomena: zadatak budi računar iz SPAVANJA ili HIBERNACIJE.' -ForegroundColor Cyan
    Write-Host 'Ugašen (shut down) računar Windows ne može sam da upali - za to postoji samo' -ForegroundColor Cyan
    Write-Host 'BIOS alarm ili Wake-on-LAN. Zato laptop uveče ostavljaj da spava umesto da ga gasiš;' -ForegroundColor Cyan
    Write-Host 'ako ipak bude ugašen, provera se izvrši čim ga sledeci put upališ.' -ForegroundColor Cyan
}
