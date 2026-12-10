# Podsetnik rokova — Excel ➜ Outlook

Svakog radnog dana skripta pročita Excel tabelu sa rokovima (sa mrežnog diska, bez
otvaranja i bez izmena), uporedi je sa stanjem od prošlog dana i pošalje mail po
šablonu za svaki dokument kome je rok za 3 dana. Jedan dokument = jedan mail po roku.

## Šta je u folderu

| Fajl | Čemu služi |
|---|---|
| `PodsetnikRokovi.ps1` | Glavna skripta. Ne dira se. |
| `podsetnik.config.json` | Sva podešavanja: putanja do Excela, primaoci, tekst maila, režim rada. |
| `Instaliraj-Zadatak.ps1` | Registruje dnevni zakazani zadatak (Task Scheduler). |
| `Rokovi-sablon.xlsx` | Šablon tabele sa ispravnim kolonama (ako tabela još ne postoji). |
| `stanje\` | Pravi se automatski: `stanje.json` (šta je poslato) i mesečni log fajlovi. |

## Šta treba da postoji

- Windows sa instaliranim Excelom i Outlookom (Outlook podešen na njegov nalog).
- Windows PowerShell 5.1 — onaj koji je svuda u Windowsu, ne treba ništa instalirati.
- Pristup mrežnom disku na kom je tabela.
- **Bez admin prava.** Zakazani zadatak se pravi u njegovom nalogu.

## Podešavanje, korak po korak

**1. Kopiraj folder na njegov računar**, na primer u `C:\Alati\PodsetnikRokovi`.
Nemoj ga držati na mrežnom disku — skripta se pokreće lokalno.

**2. Tabela se ne dira.** Skripta radi nad postojećom tabelom takvom kakva jeste — treba joj
samo jedan red zaglavlja i kolona sa jedinstvenom oznakom reda (kod tabele bušotina to je
**БУШОТИНА**). Imena kolona se upisuju u konfiguraciju, ne moraju biti „Dokument" i „Rok", a
dodatne kolone ne smetaju. `Rokovi-sablon.xlsx` je samo primer za slučaj da se pravi nova tabela.

**3. Pročitaj tačna imena kolona.** Imena u konfiguraciji moraju se poklapati sa zaglavljem
slovo u slovo, a kod ćiriličnih naziva je lako promašiti. Zato:

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\PodsetnikRokovi.ps1 -Kolone
```

Ispisaće imena iz zaglavlja, pa se prekopiraju u konfiguraciju.

**4. Popuni `podsetnik.config.json`** (otvoriti u Notepad-u). Ako je folder skinut iz
repozitorijuma, prvo kopiraj `podsetnik.config.primer.json` u `podsetnik.config.json`:

| Polje | Objašnjenje |
|---|---|
| `ExcelPutanja` | Puna UNC putanja, npr. `\\\\server\\odeljenje\\Busotine.xlsx`. U JSON-u svaki `\` ide duplo. Radi i `%DESKTOP%\\Busotine.xlsx` ili bilo koja `%PROMENLJIVA%`. |
| `ImeListe` | Naziv lista u Excelu. Ostavi `""` za prvi list. |
| `RedSaZaglavljem` | Broj reda u kom su imena kolona (obično `1`). |
| `KolonaDokument` | Kolona sa jedinstvenom oznakom reda — po njoj se red prepoznaje i ona ulazi u mail. |
| `KolonaRok` | Kolona sa datumom od kog se broje dani do podsetnika. |
| `KolonaNapomena` | Neobavezno; dostupno u šablonu kao `{Napomena}`. |
| `KoloneZaPracenje` | Spisak kolona čije se promene upisuju u log. Ne šalju mail, samo se beleže. |
| `KoloneStiklirano` | Kolone sa kvačicom (`ИЦЕ`, `УРП`). Štiklirano = odrađeno = mail ne ide. |
| `StikliranoPrekidaKad` | `sve` — mail staje tek kad su sve te kolone štiklirane. `bilo koja` — staje čim je jedna štiklirana. |
| `DanaPreRoka` | `3` — koliko dana pre roka ide mail. |
| `PomerajRokaDana` | `0` = rok je datum iz kolone. `-15` = rok je 15 dana pre tog datuma. |
| `SaljiIZaProsleRokove` | `false` — rokovi koji su već prošli se preskaču. `true` šalje i za njih, sa drugim naslovom. |
| `PrvoPokretanjeNeSalje` | `true` — prvo pokretanje samo upamti zatečeno stanje tabele i ne pošalje nijedan mail. |
| `SamoRadnimDanima` | `true` — subotom i nedeljom ne šalje, podsetnik čeka ponedeljak. |
| `Primaoci` | Adrese odvojene `;`. |
| `Naslov`, `TeloHtml` | Šablon maila. Oznake: `{Dokument}`, `{Rok}`, `{RokIzTabele}`, `{DanaDoRoka}`, `{Napomena}`, `{Danas}` — i **bilo koja kolona iz `KoloneZaPracenje` pod svojim imenom**, npr. `{ПОЉЕ}`. |
| `FolderZaStanje` | Gde se prave `stanje.json` i logovi. Prazno = podfolder `stanje\` pored skripte. Može i `%DESKTOP%\\PodsetnikRokovi-log`. |
| `Rezim` | `Nacrt` dok se testira, `Posalji` kad je sve u redu. (`Prikazi` otvara mail na ekranu.) |

> **Pazi na prvo pokretanje nad popunjenom tabelom.** Tabela sa stotinak redova čiji su rokovi
> uglavnom u prošlosti može da ispali gomilu mailova odjednom. Zato su `PrvoPokretanjeNeSalje`
> i `SaljiIZaProsleRokove: false` tako podešeni — prvo pokretanje samo snimi stanje, a stari
> rokovi se nikad ne oglašavaju. Prvo pokretanje ipak uradi u režimu `Nacrt`.

**5. Prvi test — ništa se ne šalje.** Otvori PowerShell u tom folderu i pokreni:

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\PodsetnikRokovi.ps1 -Pregled
```

Ispisaće koliko je redova pročitao, koje je promene uočio i koji bi mailovi otišli.
U režimu `-Pregled` ne šalje ništa i ne upisuje stanje, pa se može pokretati slobodno.

**6. Drugi test — mailovi kao nacrti.** Sa `"Rezim": "Nacrt"` u konfiguraciji pokreni bez `-Pregled`:

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\PodsetnikRokovi.ps1
```

Mailovi se pojave u Outlook folderu **Drafts**. Tu se vidi kako izgleda naslov i telo,
pa se tekst u konfiguraciji doradi. U ovom režimu se ne pamti da je mail poslat, pa se
nacrti prave i pri sledećem pokretanju (stare nacrte obrisati ručno).

**7. Pravo slanje.** U konfiguraciji postavi `"Rezim": "Posalji"` i registruj zadatak:

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\Instaliraj-Zadatak.ps1
```

Podrazumevano se pokreće **svakog dana u 08:00 i u 14:00**. Druga vremena:
`-Vremena 07:30,13:00`. Druga konfiguracija: `-Konfiguracija .\podsetnik.config.test.json`.
Uklanjanje: `-Ukloni`.

## Buđenje računara

Zadatak je registrovan sa opcijom „Wake the computer to run this task", pa budi laptop iz
**spavanja ili hibernacije**, odradi proveru i vrati se. Za to moraju da se poklope tri stvari:

1. **Zadatak** — podešeno automatski, osim ako se registruje sa `-BezBudjenja`.
2. **Plan napajanja** — „Allow wake timers" mora biti uključeno, i na mreži i na bateriji.
   Instalacija to proverava i ispiše stanje. Uključivanje: `.\Instaliraj-Zadatak.ps1 -UkljuciBudjenje`.
   Ako je plan zaključan politikom firme, traži od IT-a da uključe tu stavku.
3. **BIOS** — mora da podržava buđenje tajmerom; na poslovnim laptopovima je to po pravilu uključeno.

> **Ugašen računar Windows ne može sam da upali.** Buđenje radi samo iz spavanja i hibernacije —
> za pravo paljenje postoji jedino BIOS alarm ili Wake-on-LAN, a i jedno i drugo podešava IT.
> Zato laptop uveče ostavi da spava umesto da ga gasiš. Ako ipak bude ugašen, propušteno
> pokretanje se nadoknađuje čim ga sledeći put upališ („Run task as soon as possible after a
> scheduled start is missed"), pa se podsetnik ne gubi — samo kasni.

Pošto zadatak radi samo dok si prijavljen, posle buđenja sesija je i dalje tvoja i Excel i Outlook
rade normalno, makar ekran bio zaključan. Ako Outlook u tom trenutku nije bio pokrenut, mail čeka
u Outbox-u dok se ne otvori; zato zadatak ima i dva ponovna pokušaja na po 10 minuta.

## Brza proba na malom fajlu

U repozitorijumu je `podsetnik.config.test.json` — podešen za probnu tabelu `БУШОТИНЕ.xlsx`
na desktopu, sa kolonama `БУШОТИНА`, `ПОЉЕ`, `РАДОВИ ПОЧИЊУ`, `УРП` i rokom koji je za tri dana:

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\PodsetnikRokovi.ps1 -Konfiguracija .\podsetnik.config.test.json -Pregled
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\PodsetnikRokovi.ps1 -Konfiguracija .\podsetnik.config.test.json
```

Prvo pokretanje ispiše šta bi poslalo, drugo napravi nacrt u Outlook folderu **Drafts**.
Log i `stanje.json` se naprave u `PodsetnikRokovi-log` na desktopu. U probnoj konfiguraciji je
`PrvoPokretanjeNeSalje` namerno `false` da prvo pokretanje odmah napravi mail — za pravu tabelu
to vratiti na `true`.

## Kolone sa kvačicom

Kolone navedene u `KoloneStiklirano` rade kao prekidač: dok je ćelija prazna, red se smatra
neodrađenim i podsetnik ide; čim se štiklira, mail za taj red prestaje.

Šta skripta čita kao štiklirano:

- **prazno** (ili `NE`, `0`, `-`, `FALSE`) → nije odrađeno, mail ide;
- **bilo šta upisano** (prava Excel kvačica koja daje `TRUE`, slovo `x`, `DA`, `1`, `✓`) → odrađeno, mail ne ide.

> **Ako se koristi prava kvačica iz Excela**, mora da bude vezana za ćeliju. Starije kontrole
> (Developer → Insert → Check Box) same po sebi ne upisuju ništa u ćeliju — treba im desni klik →
> Format Control → **Cell link** na tu istu ćeliju. Novija Excel kvačica (Insert → Checkbox)
> već upisuje `TRUE`/`FALSE` i radi odmah. Najsigurnije i najprostije je slovo `x`.

Dodatne kolone između (na primer „колико дана до") skripta ignoriše — čita samo one koje su
navedene u konfiguraciji.

Ako se ime kolone iz `KoloneStiklirano` ne poklopi sa zaglavljem, u log ide upozorenje i red se
tretira kao neštikliran — dakle mail ipak ide. Tako greška u imenu ne može tiho da ugasi podsetnike.

## Kako zna šta je već poslato

U `stanje\stanje.json` se za svaki red pamti rok, za koji rok je mail poslat i vrednosti
praćenih kolona.

- **Nema promena** — ne radi ništa, samo zapiše u log.
- **Nov red** — upamti ga; mail ide kad rok dođe na 3 dana.
- **Rok promenjen** — upamti novi datum i podsetnik se ponovo aktivira (mail ide i ako je za stari rok već bio poslat).
- **Promena u praćenoj koloni** (npr. РАДОВИ ПОЧИЊУ) — upiše se u log sa starom i novom vrednošću, mail ne ide.
- **Red izbrisan** — ispada iz stanja, zapisano u log.
- **Mail već poslat za taj rok** — ne ponavlja se.

Prepoznavanje ide **po vrednosti iz `KolonaDokument`** (kod tabele bušotina — oznaka bušotine),
pa te vrednosti treba da su jedinstvene. Dva reda sa istom oznakom skripta vodi odvojeno, ali ih razlikuje
po redu u tabeli, pa premeštanje redova može izazvati jedan mail viška.

Ako treba da se podsetnici pošalju iznova (na primer posle testiranja), obriši `stanje\stanje.json`.

Log je `stanje\log-GGGG-MM.txt`, jedan fajl po mesecu, i tu se vidi svaki mail i svaka greška.

## Ako nešto ne radi

**„... cannot be loaded because running scripts is disabled"** — politika izvršavanja skripti.
`-ExecutionPolicy Bypass` u komandi obično rešava; ako ne, politika je postavljena preko GPO
i treba pitati IT da dozvoli skripte za tog korisnika (ili se ide na VBA varijantu, videti ispod).

**Outlook iskoči upozorenje „A program is trying to send an e-mail on your behalf"** —
Outlookova zaštita programskog pristupa. Javlja se kad antivirus nije prepoznat kao ažuran.
Rešava IT kroz Trust Center, a do tada radi režim `Nacrt` (nacrt se pravi bez upozorenja).

**Mail ostane u Outbox-u** — Outlook nije bio pokrenut. Zadatak najbolje da ide u vreme kad
je on za računarom i Outlook otvoren.

**„Excel fajl nije pronađen"** — mrežni disk nije bio povezan u tom momentu. Koristi UNC putanju
(`\\server\...`), ne slovo diska (`P:\...`) — mapirana slova ponekad ne postoje u zakazanom zadatku.

**Zadatak se „izvrši" a ništa se nije dogodilo** — proveri log u `stanje\`. Ako loga nema,
zadatak nije uhvatio folder: u Task Scheduler-u, u polju „Start in" mora biti folder sa skriptom.

## Ako PowerShell skripte nisu dozvoljene

Ista logika može da stane u VBA makro u Outlooku (`ThisOutlookSession`), koji se pokreće
jednom dnevno dok je Outlook otvoren. Prednost: nema zakazanog zadatka i nema ExecutionPolicy.
Nedostatak: radi samo dok je Outlook otvoren i makroi moraju biti dozvoljeni. Reci i napraviću
tu verziju.
