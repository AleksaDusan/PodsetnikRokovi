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

**2. Pripremi tabelu.** Ako je tek pravi, uzmi `Rokovi-sablon.xlsx`, preimenuj po želji
i ostavi na mrežnom disku. Ako tabela već postoji, treba samo da ima jedan red zaglavlja
sa kolonama za ime dokumenta i za rok — imena kolona se upisuju u konfiguraciju, ne moraju
biti „Dokument" i „Rok".

**3. Popuni `podsetnik.config.json`** (otvoriti u Notepad-u). Ako je folder skinut iz
repozitorijuma, prvo kopiraj `podsetnik.config.primer.json` u `podsetnik.config.json`:

| Polje | Objašnjenje |
|---|---|
| `ExcelPutanja` | Puna UNC putanja, npr. `\\\\server\\odeljenje\\Rokovi\\Rokovi.xlsx`. U JSON-u svaki `\` ide duplo. |
| `ImeListe` | Naziv lista u Excelu. Ostavi `""` za prvi list. |
| `RedSaZaglavljem` | Broj reda u kom su imena kolona (obično `1`). |
| `KolonaDokument`, `KolonaRok`, `KolonaNapomena` | Tačna imena kolona iz zaglavlja. Napomena je neobavezna. |
| `DanaPreRoka` | `3` — koliko dana pre roka ide mail. |
| `SaljiIZaProsleRokove` | `true` — ako rok prođe a mail nije otišao (računar bio ugašen), šalje sa drugim naslovom. |
| `SamoRadnimDanima` | `true` — subotom i nedeljom ne šalje, podsetnik čeka ponedeljak. |
| `Primaoci` | Adrese odvojene `;`. |
| `Naslov`, `TeloHtml` | Šablon maila. Oznake: `{Dokument}`, `{Rok}`, `{DanaDoRoka}`, `{Napomena}`, `{Danas}`. |
| `Rezim` | `Nacrt` dok se testira, `Posalji` kad je sve u redu. (`Prikazi` otvara mail na ekranu.) |

**4. Prvi test — ništa se ne šalje.** Otvori PowerShell u tom folderu i pokreni:

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\PodsetnikRokovi.ps1 -Pregled
```

Ispisaće koliko je redova pročitao, koje je promene uočio i koji bi mailovi otišli.
U režimu `-Pregled` ne šalje ništa i ne upisuje stanje, pa se može pokretati slobodno.

**5. Drugi test — mailovi kao nacrti.** Sa `"Rezim": "Nacrt"` u konfiguraciji pokreni bez `-Pregled`:

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\PodsetnikRokovi.ps1
```

Mailovi se pojave u Outlook folderu **Drafts**. Tu se vidi kako izgleda naslov i telo,
pa se tekst u konfiguraciji doradi. U ovom režimu se ne pamti da je mail poslat, pa se
nacrti prave i pri sledećem pokretanju (stare nacrte obrisati ručno).

**6. Pravo slanje.** U konfiguraciji postavi `"Rezim": "Posalji"` i registruj zadatak:

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\Instaliraj-Zadatak.ps1 -Vreme 08:40
```

Zadatak se pokreće svaki dan u to vreme, a ako je računar tada bio ugašen — prvog sledećeg
puta kad se uključi. Uklanjanje: isti fajl sa `-Ukloni`.

## Kako zna šta je već poslato

U `stanje\stanje.json` se za svaki dokument pamti rok i za koji rok je mail poslat.

- **Nema promena** — ne radi ništa, samo zapiše u log.
- **Nov red** — upamti ga; mail ide kad rok dođe na 3 dana.
- **Rok promenjen** — upamti novi datum i podsetnik se ponovo aktivira (mail ide i ako je za stari rok već bio poslat).
- **Red izbrisan** — ispada iz stanja, zapisano u log.
- **Mail već poslat za taj rok** — ne ponavlja se.

Prepoznavanje ide **po imenu dokumenta**, pa imena u tabeli treba da su različita. Ako se isti
dokument javlja više puta (mesečni izveštaj za novembar i za decembar), stavi period u ime —
„Mesečni izveštaj 11/2026". Dva reda sa identičnim imenom skripta vodi odvojeno, ali ih razlikuje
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
