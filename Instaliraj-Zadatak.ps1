<#
.SYNOPSIS
    Registruje (ili uklanja) dnevni zakazani zadatak koji pokrece PodsetnikRokovi.ps1.

.DESCRIPTION
    Zadatak se pravi u nalogu trenutnog korisnika, bez admin prava i bez cuvanja sifre.
    Pokrece se samo kada je korisnik ulogovan - to je i uslov da moze da pristupi
    Excelu na mreznom disku i Outlook profilu.

.PARAMETER Vreme
    Vreme dnevnog pokretanja u formatu HH:mm. Podrazumevano 09:00.

.PARAMETER ImeZadatka
    Naziv zadatka u Task Scheduler-u.

.PARAMETER Ukloni
    Umesto registracije, brise postojeci zadatak.

.EXAMPLE
    powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\Instaliraj-Zadatak.ps1 -Vreme 08:30

.EXAMPLE
    powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\Instaliraj-Zadatak.ps1 -Ukloni
#>
[CmdletBinding()]
param(
    [string]$Vreme = '09:00',
    [string]$ImeZadatka = 'Podsetnik rokovi (Excel - Outlook)',
    [switch]$Ukloni
)

$ErrorActionPreference = 'Stop'

$folder  = $PSScriptRoot
if (-not $folder) { $folder = (Get-Location).Path }
$skripta = Join-Path $folder 'PodsetnikRokovi.ps1'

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

$vremePokretanja = [datetime]::MinValue
if (-not [datetime]::TryParseExact($Vreme, 'HH:mm', [Globalization.CultureInfo]::InvariantCulture,
        [Globalization.DateTimeStyles]::None, [ref]$vremePokretanja)) {
    throw "Vreme mora biti u formatu HH:mm (na primer 08:30). Dobijeno: '$Vreme'"
}
$vremePokretanja = [datetime]::Today.Add($vremePokretanja.TimeOfDay)

$powershell = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'
$argumenti  = '-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File "{0}"' -f $skripta

$akcija = New-ScheduledTaskAction -Execute $powershell -Argument $argumenti -WorkingDirectory $folder
$triger = New-ScheduledTaskTrigger -Daily -At $vremePokretanja
$postavke = New-ScheduledTaskSettingsSet `
                -StartWhenAvailable `
                -AllowStartIfOnBatteries `
                -DontStopIfGoingOnBatteries `
                -MultipleInstances IgnoreNew `
                -ExecutionTimeLimit (New-TimeSpan -Hours 1)
$princip = New-ScheduledTaskPrincipal -UserId "$env:USERDOMAIN\$env:USERNAME" -LogonType Interactive -RunLevel Limited

try {
    Register-ScheduledTask -TaskName $ImeZadatka `
                           -Action $akcija `
                           -Trigger $triger `
                           -Settings $postavke `
                           -Principal $princip `
                           -Description 'Svakog radnog dana cita Excel sa rokovima i salje mail podsetnik 3 dana pre roka.' `
                           -Force | Out-Null

    Write-Host ''
    Write-Host "Zadatak '$ImeZadatka' je registrovan za svaki dan u $Vreme." -ForegroundColor Green
    Write-Host "Provera:   Get-ScheduledTask -TaskName '$ImeZadatka' | Get-ScheduledTaskInfo"
    Write-Host "Ručno pokretanje:  Start-ScheduledTask -TaskName '$ImeZadatka'"
    Write-Host "Uklanjanje:        .\Instaliraj-Zadatak.ps1 -Ukloni"
}
catch {
    Write-Host ''
    Write-Host "Registracija preko PowerShell-a nije prošla: $($_.Exception.Message)" -ForegroundColor Red
    Write-Host 'Pokušaj ručno, iz Command Prompt-a (bez admin prava):' -ForegroundColor Yellow
    Write-Host ''
    Write-Host ('schtasks /create /tn "{0}" /tr "\"{1}\" {2}" /sc daily /st {3} /it /f' -f `
                $ImeZadatka, $powershell, ($argumenti -replace '"', '\"'), $Vreme)
    Write-Host ''
    Write-Host 'Ili kroz Task Scheduler (taskschd.msc) -> Create Task:' -ForegroundColor Yellow
    Write-Host "  Program:   $powershell"
    Write-Host "  Argumenti: $argumenti"
    Write-Host "  Start in:  $folder"
    Write-Host '  General -> "Run only when user is logged on"'
    Write-Host '  Settings -> "Run task as soon as possible after a scheduled start is missed"'
}
