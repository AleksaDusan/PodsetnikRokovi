<#
.SYNOPSIS
    Dnevna provera rokova iz Excel tabele i slanje mail podsetnika preko Outlook-a.

.DESCRIPTION
    Skripta svakog dana:
      1. procita Excel tabelu sa rokovima (sa mreznog diska, read-only),
      2. uporedi je sa stanjem od proslog pokretanja (fajl stanje\stanje.json),
      3. zabelezi promene (novi redovi, promenjeni rokovi, uklonjeni redovi),
      4. za svaki dokument kome je rok za N dana (podrazumevano 3) posalje mail
         po sablonu iz konfiguracije - i to samo jednom po roku.
    Ako se rok u Excelu promeni, podsetnik za taj dokument se ponovo aktivira.

.PARAMETER Konfiguracija
    Putanja do podsetnik.config.json. Podrazumevano: isti folder kao skripta.

.PARAMETER Pregled
    Samo prikaze sta bi se poslalo. Ne salje mailove i ne menja fajl stanja.

.PARAMETER Kolone
    Ispise tacna imena kolona iz zaglavlja tabele i izadje. Korisno da se imena
    prepisu u konfiguraciju bez kucanja (narocito kod cirilicnih naziva).

.PARAMETER SamoUcitajFunkcije
    Sluzi za testiranje - ucita funkcije i izadje bez izvrsavanja.

.EXAMPLE
    powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\PodsetnikRokovi.ps1 -Pregled

.NOTES
    Zahteva: Windows, instaliran Excel i Outlook, Windows PowerShell 5.1.
    Outlook treba da je pokrenut da bi mail zaista izasao iz Outbox-a.
#>
[CmdletBinding()]
param(
    [string]$Konfiguracija,
    [switch]$Pregled,
    [switch]$Kolone,
    [switch]$SamoUcitajFunkcije
)

$script:LogFajl = $null

# ---------------------------------------------------------------------------
#  Pomocne funkcije
# ---------------------------------------------------------------------------

function Zapisi {
    param(
        [Parameter(Mandatory = $true)][AllowEmptyString()][string]$Tekst,
        [ValidateSet('INFO', 'PROMENA', 'MAIL', 'UPOZORENJE', 'GRESKA')][string]$Nivo = 'INFO'
    )
    $linija = '{0} [{1}] {2}' -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $Nivo.PadRight(10), $Tekst
    if ($Nivo -eq 'GRESKA') { Write-Host $linija -ForegroundColor Red }
    elseif ($Nivo -eq 'UPOZORENJE') { Write-Host $linija -ForegroundColor Yellow }
    elseif ($Nivo -eq 'MAIL') { Write-Host $linija -ForegroundColor Cyan }
    else { Write-Host $linija }

    if ($script:LogFajl) {
        try { Add-Content -LiteralPath $script:LogFajl -Value $linija -Encoding UTF8 } catch { }
    }
}

function Procitaj-TekstFajla {
    param([Parameter(Mandatory = $true)][string]$Putanja)
    $tekst = Get-Content -LiteralPath $Putanja -Raw -Encoding UTF8
    if ($null -eq $tekst) { return '' }
    return $tekst.TrimStart([char]0xFEFF)   # skloni BOM ako ga ima
}

function Razresi-Putanju {
    <#
      Dozvoljava %DESKTOP% i obicne Windows promenljive (%USERPROFILE%, %OneDrive%...)
      u putanjama iz konfiguracije. %DESKTOP% daje stvarni Desktop i kad je preusmeren
      na OneDrive, pa konfiguracija ne mora da zna korisnicko ime.
    #>
    param([AllowEmptyString()][string]$Putanja)

    if ([string]::IsNullOrWhiteSpace($Putanja)) { return '' }
    $desktop = [Environment]::GetFolderPath('Desktop')
    $p = $Putanja.Replace('%DESKTOP%', $desktop).Replace('%desktop%', $desktop)
    return [Environment]::ExpandEnvironmentVariables($p)
}

function Pretvori-UDatum {
    <# Prihvata Excel serijski broj, DateTime ili tekst i vraca datum bez vremena (ili $null). #>
    param($Vrednost)

    if ($null -eq $Vrednost) { return $null }
    if ($Vrednost -is [datetime]) { return $Vrednost.Date }

    if ($Vrednost -is [double] -or $Vrednost -is [single] -or $Vrednost -is [int] -or
        $Vrednost -is [long] -or $Vrednost -is [decimal]) {
        try {
            $broj = [double]$Vrednost
            if ($broj -lt 1 -or $broj -gt 2958465) { return $null }   # izvan opsega Excel datuma
            return ([datetime]::FromOADate($broj)).Date
        } catch { return $null }
    }

    $tekst = ([string]$Vrednost).Trim()
    if ($tekst -eq '') { return $null }
    $tekst = $tekst.TrimEnd('.').Trim()

    # Napomena: ako su celije pravi datumi (a jesu kad Excel racuna sa njima), ovde stize
    # serijski broj i formati nisu u igri. Tekstualni datumi se probaju ovim redom.
    $formati = @('d.M.yyyy', 'dd.MM.yyyy', 'd.M.yy', 'dd.MM.yy', 'yyyy-MM-dd',
                 'M/d/yyyy', 'MM/dd/yyyy', 'd/M/yyyy', 'dd/MM/yyyy',
                 'd-M-yyyy', 'dd-MM-yyyy')
    $kultura = [Globalization.CultureInfo]::InvariantCulture
    $datum = [datetime]::MinValue
    foreach ($f in $formati) {
        if ([datetime]::TryParseExact($tekst, $f, $kultura, [Globalization.DateTimeStyles]::None, [ref]$datum)) {
            return $datum.Date
        }
    }
    if ([datetime]::TryParse($tekst, [ref]$datum)) { return $datum.Date }
    return $null
}

function Napravi-Kljuc {
    param([Parameter(Mandatory = $true)][AllowEmptyString()][string]$Dokument)
    return (($Dokument -replace '\s+', ' ').Trim()).ToLowerInvariant()
}

function Je-Stiklirano {
    <#
      Prazna celija znaci "nije stiklirano". Bilo kakva oznaka u njoj znaci "stiklirano",
      osim izricitih odrecnih vrednosti. Tako radi i prava Excel kvacica (celija dobije
      TRUE/FALSE) i rucno upisano "x" ili "DA".
    #>
    param($Vrednost)

    if ($null -eq $Vrednost) { return $false }
    if ($Vrednost -is [bool]) { return [bool]$Vrednost }

    $tekst = ([string]$Vrednost).Trim()
    if ($tekst -eq '') { return $false }

    $odrecno = @('false', '0', '-', 'ne', 'не', 'netacno', 'нетачно', 'no', 'n')
    if ($odrecno -contains $tekst.ToLowerInvariant()) { return $false }
    return $true
}

function Zameni-Oznake {
    param(
        [Parameter(Mandatory = $true)][AllowEmptyString()][string]$Sablon,
        [Parameter(Mandatory = $true)]$Stavka
    )
    $t = $Sablon

    # svaka pracena kolona je dostupna kao {ИМЕ КОЛОНЕ}
    if ($Stavka.Pracene) {
        foreach ($imeKol in @($Stavka.Pracene.Keys)) {
            $t = $t.Replace(('{' + $imeKol + '}'), [string]$Stavka.Pracene[$imeKol])
        }
    }

    $t = $t.Replace('{Dokument}',     [string]$Stavka.Dokument)
    $t = $t.Replace('{RokIzTabele}',  [string]$Stavka.RokIzTabeleTekst)
    $t = $t.Replace('{Rok}',          [string]$Stavka.RokTekst)
    $t = $t.Replace('{DanaDoRoka}', [string]$Stavka.DanaDoRoka)
    $t = $t.Replace('{Napomena}',   [string]$Stavka.Napomena)
    $t = $t.Replace('{Danas}',      (Get-Date -Format 'dd.MM.yyyy'))
    return $t
}

# ---------------------------------------------------------------------------
#  Citanje Excela (preko Excel COM, read-only)
# ---------------------------------------------------------------------------

function Procitaj-Rokove {
    param(
        [Parameter(Mandatory = $true)][string]$Putanja,
        [string]$ImeListe = '',
        [int]$RedSaZaglavljem = 1,
        [string]$KolonaDokument = 'Dokument',
        [string]$KolonaRok = 'Rok',
        [string]$KolonaNapomena = 'Napomena',
        [string[]]$KoloneZaPracenje = @(),
        [string[]]$KoloneStiklirano = @(),
        [switch]$SamoZaglavlje
    )

    if (-not (Test-Path -LiteralPath $Putanja)) {
        throw "Excel fajl nije pronađen ili nema pristupa: $Putanja"
    }

    $excel = $null; $wb = $null; $ws = $null; $ur = $null
    try {
        try {
            $excel = New-Object -ComObject Excel.Application
        } catch {
            throw "Ne mogu da pokrenem Excel preko COM-a. Da li je Excel instaliran? ($($_.Exception.Message))"
        }
        $excel.Visible = $false
        $excel.DisplayAlerts = $false
        $excel.AskToUpdateLinks = $false
        try { $excel.AutomationSecurity = 3 } catch { }   # makroi u tudjem fajlu ostaju isključeni

        # Open(Filename, UpdateLinks = 0, ReadOnly = $true)
        $wb = $excel.Workbooks.Open($Putanja, 0, $true)

        if ($ImeListe) {
            foreach ($list in $wb.Worksheets) {
                if ($list.Name -eq $ImeListe) { $ws = $list; break }
            }
            if ($null -eq $ws) {
                $imena = @()
                foreach ($list in $wb.Worksheets) { $imena += $list.Name }
                throw "List '$ImeListe' ne postoji. Postojeći listovi: $($imena -join ', ')"
            }
        } else {
            $ws = $wb.Worksheets.Item(1)
        }

        $ur = $ws.UsedRange
        $prviRed    = [int]$ur.Row
        $prvaKolona = [int]$ur.Column
        $brRedova   = [int]$ur.Rows.Count
        $brKolona   = [int]$ur.Columns.Count
        $vrednosti  = $ur.Value2

        if ($null -eq $vrednosti -or $vrednosti -isnot [array]) {
            throw "Tabela '$($ws.Name)' je prazna (ili ima samo jednu ćeliju)."
        }

        $zagIdx = $RedSaZaglavljem - $prviRed + 1
        if ($zagIdx -lt 1 -or $zagIdx -gt $brRedova) {
            throw "Red sa zaglavljem ($RedSaZaglavljem) je izvan popunjenog dela tabele (redovi $prviRed - $($prviRed + $brRedova - 1))."
        }

        # mapa: naziv kolone (mala slova) -> indeks u nizu
        $mapa = @{}
        $naslovi = @()
        for ($c = 1; $c -le $brKolona; $c++) {
            $naslov = ([string]$vrednosti[$zagIdx, $c]).Trim()
            if ($naslov -ne '') {
                $naslovi += $naslov
                $klj = $naslov.ToLowerInvariant()
                if (-not $mapa.ContainsKey($klj)) { $mapa[$klj] = $c }
            }
        }

        if ($SamoZaglavlje) {
            Zapisi "Kolone u listu '$($ws.Name)', red $RedSaZaglavljem (prepiši ih tačno u konfiguraciju):"
            foreach ($n in $naslovi) { Zapisi "    $n" }
            return ,@()
        }

        $kolDokument = $mapa[$KolonaDokument.ToLowerInvariant()]
        $kolRok      = $mapa[$KolonaRok.ToLowerInvariant()]
        $kolNapomena = $null
        if ($KolonaNapomena) { $kolNapomena = $mapa[$KolonaNapomena.ToLowerInvariant()] }

        # kolone koje se prate zbog evidencije promena
        $indeksiPracenih = [ordered]@{}
        foreach ($imeKol in $KoloneZaPracenje) {
            $ime = ([string]$imeKol).Trim()
            if ($ime -eq '') { continue }
            $idx = $mapa[$ime.ToLowerInvariant()]
            if ($null -eq $idx) {
                Zapisi "Kolona za praćenje '$ime' ne postoji u zaglavlju - preskačem je." 'UPOZORENJE'
            } else {
                $indeksiPracenih[$ime] = $idx
            }
        }

        # kolone sa kvacicom: stiklirano = posao je odradjen = ne salje se mail
        $indeksiStikliranih = [ordered]@{}
        foreach ($imeKol in $KoloneStiklirano) {
            $ime = ([string]$imeKol).Trim()
            if ($ime -eq '') { continue }
            $idx = $mapa[$ime.ToLowerInvariant()]
            if ($null -eq $idx) {
                Zapisi "Kolona sa kvačicom '$ime' ne postoji u zaglavlju. Dok se ne uskladi ime, podsetnici se šalju kao da nije štiklirana." 'UPOZORENJE'
            } else {
                $indeksiStikliranih[$ime] = $idx
            }
        }

        if ($null -eq $kolDokument) {
            throw "U zaglavlju nema kolone '$KolonaDokument'. Nađene kolone: $($naslovi -join ' | ')"
        }
        if ($null -eq $kolRok) {
            throw "U zaglavlju nema kolone '$KolonaRok'. Nađene kolone: $($naslovi -join ' | ')"
        }

        $rezultat = New-Object System.Collections.Generic.List[object]
        for ($r = $zagIdx + 1; $r -le $brRedova; $r++) {
            $dokument = ([string]$vrednosti[$r, $kolDokument]).Trim()
            $rokSirovo = $vrednosti[$r, $kolRok]
            if ($dokument -eq '' -and $null -eq $rokSirovo) { continue }   # prazan red

            $rok = Pretvori-UDatum $rokSirovo
            $rokTekst = ([string]$rokSirovo).Trim()
            if ($rok) { $rokTekst = $rok.ToString('dd.MM.yyyy') }

            $napomena = ''
            if ($kolNapomena) { $napomena = ([string]$vrednosti[$r, $kolNapomena]).Trim() }

            # vrednosti pracenih kolona, svedene na tekst radi poredjenja
            $pracene = [ordered]@{}
            foreach ($imeKol in @($indeksiPracenih.Keys)) {
                $sirovo = $vrednosti[$r, $indeksiPracenih[$imeKol]]
                $datum = Pretvori-UDatum $sirovo
                if ($datum) { $pracene[$imeKol] = $datum.ToString('dd.MM.yyyy') }
                else        { $pracene[$imeKol] = ([string]$sirovo).Trim() }
            }

            $stiklirano = [ordered]@{}
            foreach ($imeKol in @($indeksiStikliranih.Keys)) {
                $stiklirano[$imeKol] = Je-Stiklirano $vrednosti[$r, $indeksiStikliranih[$imeKol]]
            }

            $rezultat.Add([pscustomobject]@{
                Red        = $prviRed + $r - 1
                Dokument   = $dokument
                Rok        = $rok
                RokTekst   = $rokTekst
                Napomena   = $napomena
                Pracene    = $pracene
                Stiklirano = $stiklirano
            })
        }

        Zapisi "Pročitano iz '$([IO.Path]::GetFileName($Putanja))', list '$($ws.Name)': $($rezultat.Count) redova."
        return ,$rezultat.ToArray()   # zapeta cuva niz i kad ima 0 ili 1 red
    }
    finally {
        if ($wb) { try { $wb.Close($false) } catch { } }
        if ($excel) { try { $excel.Quit() } catch { } }
        foreach ($o in @($ur, $ws, $wb, $excel)) {
            if ($o) { try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($o) } catch { } }
        }
        $ur = $null; $ws = $null; $wb = $null; $excel = $null
        [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    }
}

# ---------------------------------------------------------------------------
#  Stanje (pamti sta je vec poslato i koji su rokovi bili)
# ---------------------------------------------------------------------------

function Ucitaj-Stanje {
    param([Parameter(Mandatory = $true)][string]$Putanja)

    $stanje = @{}
    if (-not (Test-Path -LiteralPath $Putanja)) { return $stanje }
    try {
        $tekst = Procitaj-TekstFajla -Putanja $Putanja
        if ($tekst.Trim() -eq '') { return $stanje }
        $obj = $tekst | ConvertFrom-Json
        if ($obj.Stavke) {
            foreach ($p in $obj.Stavke.PSObject.Properties) { $stanje[$p.Name] = $p.Value }
        }
    } catch {
        Zapisi "Fajl stanja se ne može pročitati ($Putanja): $($_.Exception.Message). Krećem od praznog stanja." 'UPOZORENJE'
        return @{}
    }
    return $stanje
}

function Sacuvaj-Stanje {
    param(
        [Parameter(Mandatory = $true)][string]$Putanja,
        [Parameter(Mandatory = $true)][hashtable]$Stanje
    )
    $izlaz = [ordered]@{
        AzuriranoU = (Get-Date -Format 'yyyy-MM-dd HH:mm:ss')
        Stavke     = $Stanje
    }
    $json = $izlaz | ConvertTo-Json -Depth 6
    Set-Content -LiteralPath $Putanja -Value $json -Encoding UTF8
}

# ---------------------------------------------------------------------------
#  Srce logike: uporedi tabelu sa stanjem i odluci sta se salje
# ---------------------------------------------------------------------------

function Uporedi-IOdluci {
    param(
        [AllowNull()]$Rokovi = @(),
        [Parameter(Mandatory = $true)][hashtable]$Stanje,
        [datetime]$Danas = (Get-Date).Date,
        [int]$DanaPreRoka = 3,
        [bool]$SaljiIZaProsleRokove = $true,
        [int]$PomerajRokaDana = 0,
        [bool]$NeSalji = $false,
        [ValidateSet('sve', 'bilo koja')][string]$StikliranoPrekidaKad = 'sve'
    )

    $promene    = New-Object System.Collections.Generic.List[string]
    $zaSlanje   = New-Object System.Collections.Generic.List[object]
    $novoStanje = @{}
    $brojaci    = @{}
    $preskoceno = 0

    foreach ($red in @($Rokovi)) {
        if ($null -eq $red) { continue }
        if ([string]::IsNullOrWhiteSpace($red.Dokument)) {
            $promene.Add("Red $($red.Red): nema imena dokumenta - preskačem.")
            continue
        }

        $kljuc = Napravi-Kljuc $red.Dokument
        if ($brojaci.ContainsKey($kljuc)) {
            $brojaci[$kljuc] = $brojaci[$kljuc] + 1
            $kljuc = '{0}#{1}' -f $kljuc, $brojaci[$kljuc]
            $promene.Add("Red $($red.Red): dokument '$($red.Dokument)' se ponavlja u tabeli - vodi se posebno.")
        } else {
            $brojaci[$kljuc] = 1
        }

        if ($null -eq $red.Rok) {
            $promene.Add("Red $($red.Red): '$($red.Dokument)' - datum roka nije prepoznat ('$($red.RokTekst)') - preskačem.")
            continue
        }

        # rok iz tabele je ono sto se poredi; stvarni rok moze biti pomeren (npr. zakonski rok
        # je N dana pre datuma iz tabele -> PomerajRokaDana = -N)
        $rokIzTabele  = $red.Rok
        $rokStvarni   = $rokIzTabele.AddDays($PomerajRokaDana)
        $rokKljuc     = $rokIzTabele.ToString('yyyy-MM-dd')

        $staro = $null
        if ($Stanje.ContainsKey($kljuc)) { $staro = $Stanje[$kljuc] }

        $poslatoZaRok = $null
        $poslatoU     = $null
        if ($staro) {
            if ($staro.PoslatoZaRok) { $poslatoZaRok = [string]$staro.PoslatoZaRok }
            if ($staro.PoslatoU)     { $poslatoU     = [string]$staro.PoslatoU }
        }

        if ($null -eq $staro) {
            $promene.Add("NOVO: '$($red.Dokument)', rok $($rokIzTabele.ToString('dd.MM.yyyy'))")
        } elseif ([string]$staro.Rok -ne $rokKljuc) {
            $promene.Add("PROMENA ROKA: '$($red.Dokument)': $([string]$staro.Rok) -> $rokKljuc (podsetnik se ponovo aktivira)")
            $poslatoZaRok = $null
            $poslatoU     = $null
        }

        # promene u ostalim pracenim kolonama - samo se beleze, ne pokrecu mail
        if ($staro -and $staro.Pracene -and $red.Pracene) {
            foreach ($imeKol in @($red.Pracene.Keys)) {
                $novaVrednost = [string]$red.Pracene[$imeKol]
                $staraVrednost = ''
                $svojstvo = $staro.Pracene.PSObject.Properties[$imeKol]
                if ($svojstvo) { $staraVrednost = [string]$svojstvo.Value }
                if ($staraVrednost -ne $novaVrednost) {
                    $promene.Add("PROMENA: '$($red.Dokument)' | ${imeKol}: '$staraVrednost' -> '$novaVrednost'")
                }
            }
        }

        # kvacice: stiklirano znaci da je posao odradjen, pa podsetnik ne ide
        $preskociZbogKvacice = $false
        if ($red.Stiklirano -and $red.Stiklirano.Count -gt 0) {
            $vrednostiKvacica = @()
            foreach ($imeKol in @($red.Stiklirano.Keys)) {
                $vrednostiKvacica += [bool]$red.Stiklirano[$imeKol]
            }
            if ($StikliranoPrekidaKad -eq 'bilo koja') {
                $preskociZbogKvacice = ($vrednostiKvacica -contains $true)
            } else {
                $preskociZbogKvacice = (-not ($vrednostiKvacica -contains $false))
            }
        }

        $danaDoRoka = ($rokStvarni - $Danas).Days
        $trebaPoslati = $false
        if (-not $NeSalji -and -not $preskociZbogKvacice -and $poslatoZaRok -ne $rokKljuc) {
            if ($danaDoRoka -ge 0 -and $danaDoRoka -le $DanaPreRoka) { $trebaPoslati = $true }
            elseif ($danaDoRoka -lt 0 -and $SaljiIZaProsleRokove)    { $trebaPoslati = $true }
        }
        if ($preskociZbogKvacice) { $preskoceno++ }

        $novoStanje[$kljuc] = [ordered]@{
            Dokument     = $red.Dokument
            Rok          = $rokKljuc
            PoslatoZaRok = $poslatoZaRok
            PoslatoU     = $poslatoU
            Pracene      = $red.Pracene
        }

        if ($trebaPoslati) {
            $zaSlanje.Add([pscustomobject]@{
                Kljuc            = $kljuc
                Red              = $red.Red
                Dokument         = $red.Dokument
                Rok              = $rokStvarni
                RokKljuc         = $rokKljuc
                RokTekst         = $rokStvarni.ToString('dd.MM.yyyy')
                RokIzTabeleTekst = $rokIzTabele.ToString('dd.MM.yyyy')
                DanaDoRoka       = $danaDoRoka
                Napomena         = $red.Napomena
                Pracene          = $red.Pracene
                Kasni            = ($danaDoRoka -lt 0)
            })
        }
    }

    foreach ($k in $Stanje.Keys) {
        if (-not $novoStanje.ContainsKey($k)) {
            $promene.Add("UKLONJENO iz tabele: '$([string]$Stanje[$k].Dokument)'")
        }
    }

    return [pscustomobject]@{
        Promene    = $promene
        ZaSlanje   = $zaSlanje
        NovoStanje = $novoStanje
        Preskoceno = $preskoceno
    }
}

# ---------------------------------------------------------------------------
#  Outlook
# ---------------------------------------------------------------------------

function Dobavi-Outlook {
    $ol = $null
    try { $ol = [Runtime.InteropServices.Marshal]::GetActiveObject('Outlook.Application') } catch { $ol = $null }
    if ($null -eq $ol) {
        Zapisi "Outlook nije pokrenut - pokrećem ga preko COM-a (mail ostaje u Outbox-u dok se Outlook ne otvori)." 'UPOZORENJE'
        $ol = New-Object -ComObject Outlook.Application
    }
    return $ol
}

function Napravi-Mail {
    param(
        [Parameter(Mandatory = $true)]$Outlook,
        [Parameter(Mandatory = $true)][string]$Kome,
        [AllowEmptyString()][string]$Kopija = '',
        [Parameter(Mandatory = $true)][string]$Naslov,
        [Parameter(Mandatory = $true)][string]$TeloHtml,
        [ValidateSet('Posalji', 'Nacrt', 'Prikazi')][string]$Rezim = 'Nacrt',
        [AllowEmptyString()][string]$KlasifikacijaSvojstvo = '',
        [AllowEmptyString()][string]$KlasifikacijaVrednost = ''
    )

    $mail = $Outlook.CreateItem(0)      # 0 = olMailItem
    $mail.To = $Kome
    if ($Kopija) { $mail.CC = $Kopija }
    $mail.Subject = $Naslov
    $mail.HTMLBody = $TeloHtml

    # TITUS klasifikacija: isto svojstvo i vrednost koje TITUS sam upisuje kad se
    # poruka rucno obelezi (dobijeno od IT-a). Kad je vec postavljeno, Outlook
    # poruku tretira kao vec klasifikovanu.
    if ($KlasifikacijaSvojstvo -and $KlasifikacijaVrednost) {
        $up = $mail.UserProperties.Find($KlasifikacijaSvojstvo)
        if ($null -eq $up) { $up = $mail.UserProperties.Add($KlasifikacijaSvojstvo, 1) }  # 1 = olText
        $up.Value = $KlasifikacijaVrednost
    }

    switch ($Rezim) {
        'Posalji' { $mail.Send();         return 'poslato' }
        'Prikazi' { $mail.Display($false); return 'otvoreno u Outlooku' }
        default   { $mail.Save();         return 'sačuvano kao nacrt' }
    }
}

# ---------------------------------------------------------------------------
#  SMTP (interni relej) - ne ide kroz Outlook, pa nema Titus prozora
# ---------------------------------------------------------------------------

function Posalji-Mail-SMTP {
    param(
        [Parameter(Mandatory = $true)][string]$Server,
        [int]$Port = 25,
        [bool]$SSL = $false,
        [Parameter(Mandatory = $true)][string]$Od,
        [Parameter(Mandatory = $true)][string]$Kome,
        [AllowEmptyString()][string]$Kopija = '',
        [Parameter(Mandatory = $true)][string]$Naslov,
        [Parameter(Mandatory = $true)][string]$TeloHtml,
        [ValidateSet('anonimno', 'windows')][string]$Autentifikacija = 'anonimno'
    )

    $poruka = New-Object System.Net.Mail.MailMessage
    $klijent = $null
    try {
        $poruka.From = New-Object System.Net.Mail.MailAddress($Od)
        foreach ($adr in ($Kome -split '[;,]')) {
            $a = $adr.Trim(); if ($a) { $poruka.To.Add($a) }
        }
        if ($Kopija) {
            foreach ($adr in ($Kopija -split '[;,]')) {
                $a = $adr.Trim(); if ($a) { $poruka.CC.Add($a) }
            }
        }
        if ($poruka.To.Count -eq 0) { throw "Nema nijedne ispravne adrese primaoca." }

        $poruka.Subject = $Naslov
        $poruka.Body = $TeloHtml
        $poruka.IsBodyHtml = $true
        $poruka.BodyEncoding = [Text.Encoding]::UTF8
        $poruka.SubjectEncoding = [Text.Encoding]::UTF8

        $klijent = New-Object System.Net.Mail.SmtpClient($Server, $Port)
        $klijent.EnableSsl = $SSL
        if ($Autentifikacija -eq 'windows') {
            # salje pod prijavljenim Windows nalogom - bez cuvanja sifre
            $klijent.UseDefaultCredentials = $true
        } else {
            $klijent.UseDefaultCredentials = $false
        }
        $klijent.Send($poruka)
        return 'poslato (SMTP)'
    }
    finally {
        if ($klijent) { try { $klijent.Dispose() } catch { } }
        if ($poruka)  { try { $poruka.Dispose()  } catch { } }
    }
}

# ---------------------------------------------------------------------------
#  Glavni tok
# ---------------------------------------------------------------------------

if ($SamoUcitajFunkcije) { return }

$osnovniFolder = $PSScriptRoot
if (-not $osnovniFolder) { $osnovniFolder = (Get-Location).Path }
if (-not $Konfiguracija) { $Konfiguracija = Join-Path $osnovniFolder 'podsetnik.config.json' }

$izlazniKod = 0
try {
    if (-not (Test-Path -LiteralPath $Konfiguracija)) {
        throw "Nema konfiguracionog fajla: $Konfiguracija"
    }
    $konf = Procitaj-TekstFajla -Putanja $Konfiguracija | ConvertFrom-Json

    # --- podrazumevane vrednosti ---
    $danaPreRoka = 3
    if ($null -ne $konf.DanaPreRoka) { $danaPreRoka = [int]$konf.DanaPreRoka }
    $redZaglavlja = 1
    if ($null -ne $konf.RedSaZaglavljem) { $redZaglavlja = [int]$konf.RedSaZaglavljem }
    $saljiIZaProsle = $true
    if ($null -ne $konf.SaljiIZaProsleRokove) { $saljiIZaProsle = [bool]$konf.SaljiIZaProsleRokove }
    $samoRadnimDanima = $true
    if ($null -ne $konf.SamoRadnimDanima) { $samoRadnimDanima = [bool]$konf.SamoRadnimDanima }
    $rezim = 'Nacrt'
    if ($konf.Rezim) { $rezim = [string]$konf.Rezim }
    if ($rezim -notin @('Posalji', 'Nacrt', 'Prikazi')) {
        throw "Nepoznat 'Rezim' u konfiguraciji: '$rezim'. Dozvoljeno: Posalji, Nacrt, Prikazi."
    }
    $pomerajRoka = 0
    if ($null -ne $konf.PomerajRokaDana) { $pomerajRoka = [int]$konf.PomerajRokaDana }
    $prvoNeSalje = $true
    if ($null -ne $konf.PrvoPokretanjeNeSalje) { $prvoNeSalje = [bool]$konf.PrvoPokretanjeNeSalje }
    $koloneZaPracenje = @()
    if ($konf.KoloneZaPracenje) { $koloneZaPracenje = @($konf.KoloneZaPracenje) }
    $koloneStiklirano = @()
    if ($konf.KoloneStiklirano) { $koloneStiklirano = @($konf.KoloneStiklirano) }
    $stikliranoPrekidaKad = 'sve'
    if ($konf.StikliranoPrekidaKad) { $stikliranoPrekidaKad = [string]$konf.StikliranoPrekidaKad }
    if ($stikliranoPrekidaKad -notin @('sve', 'bilo koja')) {
        throw "Nepoznat 'StikliranoPrekidaKad': '$stikliranoPrekidaKad'. Dozvoljeno: sve, bilo koja."
    }

    # nacin slanja: Outlook (podrazumevano) ili SMTP (interni relej, bez Outlooka i Titusa)
    $transport = 'Outlook'
    if ($konf.Transport) { $transport = [string]$konf.Transport }
    if ($transport -notin @('Outlook', 'SMTP')) {
        throw "Nepoznat 'Transport': '$transport'. Dozvoljeno: Outlook, SMTP."
    }
    $smtpServer = [string]$konf.SmtpServer
    $smtpPort = 25
    if ($null -ne $konf.SmtpPort) { $smtpPort = [int]$konf.SmtpPort }
    $smtpSSL = $false
    if ($null -ne $konf.SmtpSSL) { $smtpSSL = [bool]$konf.SmtpSSL }
    $smtpOd = [string]$konf.SmtpOd
    if (-not $smtpOd) { $smtpOd = [string]$konf.Primaoci }   # ako nije zadato, salje sa adrese primaoca
    $smtpAuth = 'anonimno'
    if ($konf.SmtpAutentifikacija) { $smtpAuth = [string]$konf.SmtpAutentifikacija }
    if ($smtpAuth -notin @('anonimno', 'windows')) {
        throw "Nepoznat 'SmtpAutentifikacija': '$smtpAuth'. Dozvoljeno: anonimno, windows."
    }
    if ($transport -eq 'SMTP' -and -not $smtpServer) {
        throw "Transport je 'SMTP', ali 'SmtpServer' nije popunjen. Upiši ime internog relej servera."
    }

    # TITUS klasifikacija (samo za Outlook transport): svojstvo + vrednost koje je dao IT
    $klasSvojstvo = ''
    $klasVrednost = ''
    if ($konf.Klasifikacija) {
        $klasSvojstvo = [string]$konf.Klasifikacija.Svojstvo
        $klasVrednost = [string]$konf.Klasifikacija.Vrednost
    }

    $folderStanja = Razresi-Putanju ([string]$konf.FolderZaStanje)
    if (-not $folderStanja) { $folderStanja = Join-Path $osnovniFolder 'stanje' }
    if (-not (Test-Path -LiteralPath $folderStanja)) {
        New-Item -ItemType Directory -Path $folderStanja -Force | Out-Null
    }
    $script:LogFajl = Join-Path $folderStanja ('log-{0}.txt' -f (Get-Date -Format 'yyyy-MM'))
    $fajlStanja = Join-Path $folderStanja 'stanje.json'

    Zapisi ('=' * 70)
    if ($transport -eq 'SMTP') {
        Zapisi "Pokretanje. Slanje: SMTP relej ($smtpServer`:$smtpPort). Pregled: $([bool]$Pregled). Dana pre roka: $danaPreRoka."
    } else {
        $opisKlas = 'bez klasifikacije (Titus traži ručno)'
        if ($klasSvojstvo -and $klasVrednost) { $opisKlas = "klasifikacija '$klasSvojstvo' se postavlja automatski" }
        Zapisi "Pokretanje. Slanje: Outlook, režim '$rezim', $opisKlas. Pregled: $([bool]$Pregled). Dana pre roka: $danaPreRoka."
    }

    if (-not $konf.ExcelPutanja) { throw "U konfiguraciji nije popunjeno 'ExcelPutanja'." }
    $putanjaExcela = Razresi-Putanju ([string]$konf.ExcelPutanja)
    if (-not $konf.Primaoci -and $rezim -eq 'Posalji') { throw "U konfiguraciji nije popunjeno 'Primaoci'." }

    # --- 1. citanje tabele ---
    $kolDokument = 'Dokument';  if ($konf.KolonaDokument) { $kolDokument = [string]$konf.KolonaDokument }
    $kolRok      = 'Rok';       if ($konf.KolonaRok)      { $kolRok      = [string]$konf.KolonaRok }
    $kolNapomena = 'Napomena';  if ($konf.KolonaNapomena) { $kolNapomena = [string]$konf.KolonaNapomena }

    if ($Kolone) {
        Procitaj-Rokove -Putanja $putanjaExcela `
                        -ImeListe ([string]$konf.ImeListe) `
                        -RedSaZaglavljem $redZaglavlja `
                        -SamoZaglavlje | Out-Null
        exit 0
    }

    $rokovi = Procitaj-Rokove -Putanja $putanjaExcela `
                              -ImeListe ([string]$konf.ImeListe) `
                              -RedSaZaglavljem $redZaglavlja `
                              -KolonaDokument $kolDokument `
                              -KolonaRok $kolRok `
                              -KolonaNapomena $kolNapomena `
                              -KoloneZaPracenje $koloneZaPracenje `
                              -KoloneStiklirano $koloneStiklirano

    # --- 2. uporedjivanje sa stanjem ---
    $prviPut = -not (Test-Path -LiteralPath $fajlStanja)
    $neSalji = ($prviPut -and $prvoNeSalje)

    $stanje = Ucitaj-Stanje -Putanja $fajlStanja
    $odluka = Uporedi-IOdluci -Rokovi $rokovi -Stanje $stanje `
                              -DanaPreRoka $danaPreRoka `
                              -SaljiIZaProsleRokove $saljiIZaProsle `
                              -PomerajRokaDana $pomerajRoka `
                              -NeSalji $neSalji `
                              -StikliranoPrekidaKad $stikliranoPrekidaKad

    if ($odluka.Preskoceno -gt 0) {
        $kadPrekida = 'obe kolone štiklirane'
        if ($stikliranoPrekidaKad -eq 'bilo koja') { $kadPrekida = 'bar jedna kolona štiklirana' }
        Zapisi "Štiklirano, pa podsetnik ne ide: $($odluka.Preskoceno) redova ($kadPrekida)."
    }

    if ($neSalji) {
        Zapisi "PRVO POKRETANJE: upisujem zatečeno stanje tabele i ne šaljem nijedan mail. Od sledećeg pokretanja se šalju samo podsetnici za rokove koji tek dolaze." 'UPOZORENJE'
    }

    if ($odluka.Promene.Count -eq 0) {
        Zapisi "Nema promena u tabeli u odnosu na prošlo pokretanje."
    } elseif ($prviPut) {
        Zapisi "Učitano $($odluka.Promene.Count) redova u početno stanje."
    } else {
        foreach ($p in $odluka.Promene) { Zapisi $p 'PROMENA' }
    }

    # --- 3. slanje ---
    $danas = (Get-Date).Date
    $jeVikend = ($danas.DayOfWeek -eq [DayOfWeek]::Saturday -or $danas.DayOfWeek -eq [DayOfWeek]::Sunday)

    if ($odluka.ZaSlanje.Count -eq 0) {
        Zapisi "Nema dokumenata za podsetnik danas."
    }
    elseif ($Pregled) {
        Zapisi "PREGLED - ovo bi bilo poslato (ništa se ne šalje i stanje se ne menja):" 'MAIL'
        foreach ($s in $odluka.ZaSlanje) {
            $dodatak = ''
            if ($s.Kasni) { $dodatak = ' (ROK JE PROŠAO)' }
            Zapisi ("  - {0} | rok {1} | za {2} dana{3}" -f $s.Dokument, $s.RokTekst, $s.DanaDoRoka, $dodatak) 'MAIL'
        }
    }
    elseif ($samoRadnimDanima -and $jeVikend) {
        Zapisi "Vikend je - mailovi se ne šalju, stanje je ažurirano. Čeka $($odluka.ZaSlanje.Count) podsetnik(a) za prvi radni dan." 'UPOZORENJE'
        Sacuvaj-Stanje -Putanja $fajlStanja -Stanje $odluka.NovoStanje
        Zapisi "Završeno."
        exit 0
    }
    else {
        $sada = Get-Date -Format 'yyyy-MM-dd HH:mm:ss'
        # da li slanje stvarno izlazi iz racunara (pa se belezi u stanje)
        $stvarnoSalje = ($transport -eq 'SMTP') -or ($rezim -eq 'Posalji')

        $outlook = $null
        if ($transport -eq 'Outlook') { $outlook = Dobavi-Outlook }

        foreach ($s in $odluka.ZaSlanje) {
            try {
                $naslov = Zameni-Oznake -Sablon ([string]$konf.Naslov) -Stavka $s
                $telo   = Zameni-Oznake -Sablon ([string]$konf.TeloHtml) -Stavka $s
                if ($s.Kasni -and $konf.NaslovZaProsliRok) {
                    $naslov = Zameni-Oznake -Sablon ([string]$konf.NaslovZaProsliRok) -Stavka $s
                }

                if ($transport -eq 'SMTP') {
                    $ishod = Posalji-Mail-SMTP -Server $smtpServer -Port $smtpPort -SSL $smtpSSL `
                                               -Od $smtpOd `
                                               -Kome ([string]$konf.Primaoci) `
                                               -Kopija ([string]$konf.Kopija) `
                                               -Naslov $naslov `
                                               -TeloHtml $telo `
                                               -Autentifikacija $smtpAuth
                } else {
                    $ishod = Napravi-Mail -Outlook $outlook `
                                          -Kome ([string]$konf.Primaoci) `
                                          -Kopija ([string]$konf.Kopija) `
                                          -Naslov $naslov `
                                          -TeloHtml $telo `
                                          -Rezim $rezim `
                                          -KlasifikacijaSvojstvo $klasSvojstvo `
                                          -KlasifikacijaVrednost $klasVrednost
                }

                Zapisi "$ishod - '$($s.Dokument)' (rok $($s.RokTekst), za $($s.DanaDoRoka) dana) -> $($konf.Primaoci)" 'MAIL'

                if ($stvarnoSalje) {
                    $odluka.NovoStanje[$s.Kljuc]['PoslatoZaRok'] = $s.RokKljuc
                    $odluka.NovoStanje[$s.Kljuc]['PoslatoU'] = $sada
                }
            } catch {
                Zapisi "Mail za '$($s.Dokument)' nije prošao: $($_.Exception.Message)" 'GRESKA'
                $izlazniKod = 1
            }
        }

        if (-not $stvarnoSalje) {
            Zapisi "Režim je '$rezim' - mailovi nisu poslati, pa podsetnici ostaju aktivni i za sledeće pokretanje." 'UPOZORENJE'
        }

        if ($outlook) {
            try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($outlook) } catch { }
        }
    }

    # --- 4. upis stanja ---
    if (-not $Pregled) {
        Sacuvaj-Stanje -Putanja $fajlStanja -Stanje $odluka.NovoStanje
    }

    Zapisi "Završeno."
}
catch {
    Zapisi "GREŠKA: $($_.Exception.Message)" 'GRESKA'
    if ($_.ScriptStackTrace) { Zapisi $_.ScriptStackTrace 'GRESKA' }
    $izlazniKod = 1
}

exit $izlazniKod
