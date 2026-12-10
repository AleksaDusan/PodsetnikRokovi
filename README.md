# PodsetnikRokovi

Pokrene se, pročita Excel, upiše promene u log i pošalje mail za bušotinu kojoj je rok za 3 dana
ako `УРП` nije štiklirano. Pokretanje zakazuje Windows Task Scheduler.

Dva fajla, u istom folderu:

| Fajl | |
|---|---|
| `PodsetnikRokovi.ps1` | program |
| `podsetnik.config.json` | podešavanja |

## Task Scheduler

Create Task (ne „Create Basic Task"):

```
Program:   C:\Windows\System32\WindowsPowerShell\v1.0\powershell.exe
Argumenti: -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File "C:\putanja\do\PodsetnikRokovi.ps1"
Start in:  C:\putanja\do
```

Triggers: Daily 08:00 i Daily 14:00. Conditions: „Wake the computer to run this task".
Settings: „Run task as soon as possible after a scheduled start is missed".
General: „Run only when user is logged on" — bez toga nema pristupa Excelu i Outlooku.

## podsetnik.config.json

| Ključ | |
|---|---|
| `ExcelPutanja` | putanja do tabele; razume `%DESKTOP%` i ostale Windows promenljive |
| `ImeListe` | naziv lista; prazno = prvi list |
| `KolonaDokument` | kolona po kojoj se red prepoznaje i koja ide u mail |
| `KolonaRok` | kolona sa datumom od kog se broje dani |
| `KoloneZaPracenje` | kolone čije se promene upisuju u log; dostupne su u mailu kao `{ИМЕ}` |
| `KoloneStiklirano` | kolone sa kvačicom; štiklirano = mail ne ide |
| `DanaPreRoka` | 3 |
| `SaljiIZaProsleRokove` | `false` = prošli rokovi se preskaču |
| `PrvoPokretanjeNeSalje` | `true` = prvo pokretanje samo snimi stanje, bez maila |
| `Primaoci` | adrese odvojene `;` |
| `Naslov`, `TeloHtml` | šablon; oznake `{Dokument}`, `{Rok}`, `{DanaDoRoka}`, `{Danas}` i svaka praćena kolona |
| `Rezim` | za Outlook: `Nacrt` = mail u Drafts, `Posalji` = šalje |
| `FolderZaStanje` | gde se prave `stanje.json` i log |

Provera bez slanja: `-Pregled`. Ispis imena kolona iz zaglavlja: `-Kolone`.

## Slanje: Outlook ili SMTP

`Transport` bira kako se mail šalje:

- **`Outlook`** (podrazumevano) — ide kroz Outlook; ako firma koristi Titus, on traži ručni izbor klasifikacije pri svakom slanju, pa `Posalji` praktično radi samo uz čoveka. Za automatiku ovde služi `Nacrt` (mail čeka u Drafts, pošalje se ručno).
- **`SMTP`** — interni relej za automatske poruke. Ne ide kroz Outlook, pa Titus i ne iskače, i šalje potpuno automatski — i kad je Outlook zatvoren i kad niko nije prijavljen.

Za SMTP se popunjava:

| Ključ | |
|---|---|
| `Transport` | `"SMTP"` |
| `SmtpServer` | ime internog relej servera (dobija se od IT-a / tima za aplikacije) |
| `SmtpPort` | obično `25`; za autentifikovano slanje često `587` |
| `SmtpSSL` | `true` ako relej traži TLS |
| `SmtpOd` | adresa pošiljaoca; prazno = koristi se adresa iz `Primaoci` |
| `SmtpAutentifikacija` | `anonimno` (relej ne traži prijavu) ili `windows` (šalje pod prijavljenim Windows nalogom) |

Sifra se nigde ne čuva: podržani su samo anonimni relej i Windows autentifikacija prijavljenog
naloga. Ako relej zahteva korisničko ime i lozinku, to se rešava sa IT-om (anonimni relej za ovu
adresu ili Windows auth), ne upisivanjem lozinke u fajl.
