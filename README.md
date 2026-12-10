# PodsetnikRokovi

Dnevni podsetnik za rokove dostave dokumenata. Skripta svakog radnog dana pročita Excel
tabelu sa rokovima (sa mrežnog diska, read-only), uporedi je sa stanjem od prošlog dana i
pošalje mail po šablonu kroz Outlook za svaki dokument kome je rok za 3 dana — jednom po roku.

- **Nema promena u tabeli** → ne radi ništa, samo zapiše u log.
- **Promena u praćenoj koloni** → upiše se u log sa starom i novom vrednošću, mail ne ide.
- **Rok promenjen** → upamti novi datum i podsetnik se ponovo aktivira.
- **Rok za 3 dana** → mail po šablonu iz konfiguracije.
- **Kolone sa kvačicom štiklirane** (`ИЦЕ`, `УРП`) → posao je odrađen, mail ne ide.
- **Prvo pokretanje** → samo snimi zatečeno stanje tabele, bez ijednog maila.

Radi nad postojećom tabelom takvom kakva jeste: imena kolona se upisuju u konfiguraciju,
dodatne kolone ne smetaju, a sam fajl se otvara read-only i nikad ne menja. Primer
konfiguracije je podešen za tabelu bušotina (`БУШОТИНА`, `ДОСТАВЉЕНО У ПОКРАЈИНУ`,
`РАДОВИ ПОЧИЊУ`).

Radi na običnom poslovnom Windows računaru: Windows PowerShell 5.1, instaliran Excel i
Outlook, **bez admin prava**. Zakazani zadatak se pravi u nalogu prijavljenog korisnika.

## Sadržaj

| Fajl | Čemu služi |
|---|---|
| `PodsetnikRokovi.ps1` | Glavna skripta. |
| `podsetnik.config.primer.json` | Primer konfiguracije — kopirati u `podsetnik.config.json` i popuniti. |
| `podsetnik.config.test.json` | Probna konfiguracija za malu tabelu `БУШОТИНЕ.xlsx` na desktopu. |
| `Instaliraj-Zadatak.ps1` | Registruje dnevni zadatak u Task Scheduler-u. |
| `Rokovi-sablon.xlsx` | Šablon tabele sa ispravnim kolonama. |
| `UPUTSTVO.md` | Podešavanje korak po korak, testiranje i rešavanje problema. |

## Brzi start

```powershell
# 1. kopiraj primer konfiguracije i popuni ExcelPutanja i Primaoci
Copy-Item .\podsetnik.config.primer.json .\podsetnik.config.json

# 2. ispisi tacna imena kolona iz zaglavlja i prekopiraj ih u konfiguraciju
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\PodsetnikRokovi.ps1 -Kolone

# 3. probno pokretanje - samo ispisuje sta bi poslalo, ne salje nista
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\PodsetnikRokovi.ps1 -Pregled

# 4. mailovi kao nacrti u Outlook Drafts (Rezim = "Nacrt" u konfiguraciji)
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\PodsetnikRokovi.ps1

# 5. kad je tekst maila kako treba: Rezim = "Posalji", pa zakazi dnevno pokretanje
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\Instaliraj-Zadatak.ps1 -Vreme 08:40
```

Detalji, oznake u šablonu maila (`{Dokument}`, `{Rok}`, `{DanaDoRoka}`, `{Napomena}`) i
šta raditi kad ExecutionPolicy ili Outlook Trust Center zakoče skriptu — u
[UPUTSTVO.md](UPUTSTVO.md).

## Šta se ne nalazi u repozitorijumu

`podsetnik.config.json` (prava UNC putanja i mail adrese) i folder `stanje\`
(`stanje.json` + mesečni logovi) su u `.gitignore` i ostaju samo na računaru gde skripta radi.
