# PodsetnikRokovi

Dnevni podsetnik za rokove na bušotinama. Skripta svakog radnog dana pročita Excel tabelu
(read-only, tabela može ostati otvorena), uporedi je sa stanjem od prošlog dana i pošalje mail
kroz Outlook za svaku bušotinu kojoj je rok za 3 dana, ako posao već nije štikliran kao odrađen.

Radi na običnom poslovnom Windows računaru: Windows PowerShell 5.1, instaliran Excel i Outlook,
**bez admin prava**. Dnevni zadatak se registruje u nalogu prijavljenog korisnika.

## Tabela

Skripta je podešena za tabelu `БУШОТИНЕ.xlsx`, list `Sheet1`, sa zaglavljem u prvom redu:

| Kolona | Uloga | Primer |
|---|---|---|
| `БУШОТИНА` | Oznaka bušotine. Po njoj se red prepoznaje i ona ulazi u mail. Treba da je jedinstvena. | `kg-001` |
| `ПОЉЕ` | Polje; ulazi u mail. | `Kikinda` |
| `РАДОВИ ПОЧИЊУ` | Rok. Od ovog datuma se broje 3 dana unazad. | `13.12.2026` |
| `УРП` | Kvačica. Prazno = nije odrađeno, mail ide. Štiklirano = odrađeno, mail ne ide. | `ne` |

Imena kolona nisu ugrađena u skriptu nego stoje u konfiguraciji, pa se menjaju bez diranja koda.
Dodatne kolone između ili sa strane („колико дана до", `ПРИЈАВА`, `ОБАВЕШТЕЊЕ`, `НАПОМЕНА`…)
skripta ignoriše — čita samo one koje su navedene u konfiguraciji.

Tačna imena iz zaglavlja ispisuje:

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\PodsetnikRokovi.ps1 -Kolone
```

## Kada mail ide, a kada ne

| Situacija | Šta skripta uradi |
|---|---|
| Rok je za 3 dana ili manje, `УРП` prazno | **Šalje mail** — jednom po roku, ne ponavlja ga sutradan. |
| `УРП` štiklirano | Ne šalje. Red se i dalje prati zbog evidencije. |
| Rok je dalji od 3 dana | Ne šalje, samo zabeleži stanje reda. |
| Rok je prošao | Ne šalje (`SaljiIZaProsleRokove: false`). Uključivo opcijom, tada ide drugi naslov. |
| Datum u tabeli promenjen | Upiše promenu u log i ponovo aktivira podsetnik za novi rok. |
| Promena u bilo kojoj praćenoj koloni | Samo upiše u log, mail ne ide. |
| Nema promena | Ništa, samo zapis u log. |
| Prvo pokretanje nad punom tabelom | Samo snimi zatečeno stanje, bez ijednog maila (`PrvoPokretanjeNeSalje: true`). |
| Subota i nedelja | Ne šalje, podsetnik čeka prvi radni dan. |

Štiklirano je **bilo šta upisano** u ćeliju — prava Excel kvačica (koja daje `TRUE`), slovo `x`,
`DA`, `1`, `✓`. Prazno, `ne`, `0`, `-` i `FALSE` znače da posao nije odrađen.

## Kako izgleda mail

Za red `kg-001 | Kikinda | 13.12.2026 | ne`, pokrenuto 10.12.2026:

> **Подсетник: kg-001 (Kikinda) - радови почињу 13.12.2026**
>
> Поштовани,
>
> Бушотина: **kg-001**
> Поље: **Kikinda**
> Радови почињу: **13.12.2026** (за 3 дана)
>
> Срдачан поздрав

Naslov i telo se pišu u konfiguraciji. U njih ulazi `{Dokument}` (bušotina), `{Rok}`,
`{DanaDoRoka}`, `{Danas}` i **svaka praćena kolona pod svojim imenom** — `{ПОЉЕ}`, `{УРП}`
i tako redom.

## Sadržaj

| Fajl | Čemu služi |
|---|---|
| `PodsetnikRokovi.ps1` | Glavna skripta. |
| `podsetnik.config.test.json` | Konfiguracija za tabelu `БУШОТИНЕ.xlsx` na desktopu. |
| `podsetnik.config.primer.json` | Konfiguracija za veliku tabelu sa više datumskih kolona. |
| `Instaliraj-Zadatak.ps1` | Registruje dnevni zadatak u Task Scheduler-u. |
| `Rokovi-sablon.xlsx` | Šablon tabele, ako se pravi nova. |
| `UPUTSTVO.md` | Podešavanje korak po korak, testiranje i rešavanje problema. |

## Brzi start

```powershell
# 1. ispisi tacna imena kolona iz zaglavlja
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\PodsetnikRokovi.ps1 -Konfiguracija .\podsetnik.config.test.json -Kolone

# 2. probno pokretanje - samo ispisuje sta bi poslalo, ne salje nista
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\PodsetnikRokovi.ps1 -Konfiguracija .\podsetnik.config.test.json -Pregled

# 3. mail kao nacrt u Outlook Drafts (Rezim = "Nacrt")
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\PodsetnikRokovi.ps1 -Konfiguracija .\podsetnik.config.test.json

# 4. kad je tekst maila kako treba: Rezim = "Posalji", pa zakazi dnevno pokretanje
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\Instaliraj-Zadatak.ps1 -Vreme 08:40
```

Pre prvog pokretanja popuniti `Primaoci` u konfiguraciji. Putanje razumeju `%DESKTOP%` i ostale
Windows promenljive, pa `%DESKTOP%\БУШОТИНЕ.xlsx` radi na svakom nalogu; za tabelu na mrežnom
disku ide puna UNC putanja (`\\server\odeljenje\...`), ne slovo mapiranog diska.

## Ako se rok veže za drugu kolonu

`KolonaRok` bira kolonu sa datumom, a `PomerajRokaDana` pomera rok u odnosu na nju. Ako pravilo
glasi „обавештење мора 15 дана пре почетка радова", onda je `KolonaRok` i dalje `РАДОВИ ПОЧИЊУ`,
a `PomerajRokaDana` je `-15` — podsetnik tada stiže 3 dana pre tog zakonskog roka. Isto tako,
`KoloneStiklirano` prima više kolona (`ИЦЕ`, `УРП`), a `StikliranoPrekidaKad` kaže da li mail
staje kad su sve štiklirane ili već kad je jedna.

## Šta se ne nalazi u repozitorijumu

`podsetnik.config.json` (prava putanja i mail adrese) i folder sa stanjem (`stanje.json`
i mesečni logovi) su u `.gitignore` i ostaju samo na računaru gde skripta radi.
