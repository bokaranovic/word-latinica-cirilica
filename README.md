# Латиница ⇄ Ћирилица за Microsoft Word

**Besplatan dodatak za Word koji jednim klikom prebacuje tekst iz latinice u ćirilicu i nazad.**
Napravljen za srpski jezik, **ijekavicu**, prema potrebama Bosne i Hercegovine.

Radi u Wordu 2016, 2019, 2021, 2024 i Microsoft 365 (Windows).

---

## ⬇️ Preuzimanje i instalacija

1. Otvorite stranicu **[Releases](../../releases/latest)** i preuzmite fajl
   **`Latinica-Cirilica-Word.zip`**.
2. Raspakujte ZIP (desni klik → *Extract All* / *Izdvoji sve*).
3. **Zatvorite Word.**
4. Dvaput kliknite na **`Instaliraj.bat`**.
   - Ako Windows prikaže plavi prozor *"Windows protected your PC"*,
     kliknite **More info → Run anyway** (instaler je obična skripta koja
     samo kopira jedan fajl – možete je otvoriti u Notepadu i pogledati).
5. Otvorite Word → kartica **View (Prikaz)** → grupa **Pismo**.

To je sve. Dodatak se učitava automatski pri svakom pokretanju Worda.

**Uklanjanje:** zatvorite Word i dvaput kliknite na `Deinstaliraj.bat`.

---

## 🖱️ Korištenje

| Dugme (kartica View → Pismo) | Prečica | Šta radi |
|---|---|---|
| **Latinica → Ćirilica** | `Ctrl+Alt+Shift+C` | prebacuje u ćirilicu |
| **Ćirilica → Latinica** | `Ctrl+Alt+Shift+L` | prebacuje u latinicu |

- Ako je tekst **označen** – pretvara se samo označeni dio.
- Ako **ništa nije označeno** – pretvara se **cijeli dokument**
  (uključujući zaglavlja, podnožja, fusnote i tekstualne okvire).
- Sve se poništava jednim **Ctrl+Z**.
- Formatiranje (podebljano, kurziv, veličina, boja, tabele) ostaje isto.
- Komentari i obilježivači (bookmarks) ostaju na svom mjestu.
- Brzo je: 100 strana običnog teksta za nekoliko sekundi. Dokumenti sa mnogo
  linkova, slika ili komentara, ili sa uključenim *Track Changes*, traju duže.

---

## ✅ Pravila pretvaranja

**Latinica → Ćirilica**

| Primjer | Rezultat | Napomena |
|---|---|---|
| Ljubljana, NJEGOŠ, džep | Љубљана, ЊЕГОШ, џеп | lj, nj, dž → љ, њ, џ |
| Djordje, takodje, izmedju, rodjen | Ђорђе, такође, између, рођен | „dj" napisano umjesto „đ" postaje ђ |
| djeca, gdje, odjeća, podjela, odjava | дјеца, гдје, одјећа, подјела, одјава | **ijekavica** i prefiksi: „dj" ostaje Д+Ј |
| injekcija, konjunkcija, nadživjeti, podžupan | инјекција, конјункција, надживјети, поджупан | izuzeci gdje lj/nj/dž nisu jedno slovo |
| Windows, Excel, YouTube | Windows, Excel, YouTube | strane riječi (sa q, w, x, y) ostaju |
| www.vlada.ba, info@opstina.ba | ostaje latinicom | web i e-mail adrese, putanje do fajlova, linkovi |
| VI razred, XIV vijek | VI разред, XIV вијек | rimski brojevi ostaju |
| VI STE NAŠI (naslov velikim slovima) | ВИ СТЕ НАШИ | u naslovima „VI" je riječ |

**Ćirilica → Latinica**

| Primjer | Rezultat |
|---|---|
| Љубљана, Џемал | Ljubljana, Džemal |
| ЉЕШЊАК, ЏЕП | LJEŠNJAK, DŽEP |
| ИСТОЧНИ ДРВАР | ISTOČNI DRVAR |

Pretvorenom tekstu se automatski postavlja jezik **srpski (ćirilica, BiH)**
odnosno **srpski (latinica, BiH)**, da bi provjera pravopisa radila ispravno.

---

## ❓ Česta pitanja

**Da li je bezbjedno? Word kaže da sadrži makroe.**
Dodatak je napisan u VBA (makro). Kompletan izvorni kod je u folderu
[`src/`](src/Transliteracija.bas) – nema interneta, nema slanja podataka,
radi samo sa tekstom u otvorenom dokumentu. Instalira se u Wordov
*Startup* folder (`%APPDATA%\Microsoft\Word\STARTUP`) koji Word smatra
pouzdanim, pa ne traži dozvolu za makroe.

**Ne vidim grupu „Pismo".**
- Provjerite da je Word bio zatvoren dok ste pokretali `Instaliraj.bat`, pa ga ponovo otvorite.
- *File → Options → Add-ins → Manage: Templates → Go* – `Cirilica.dotm` treba biti označen.
- Ako vaša firma centralno zabranjuje makroe, dodatak neće raditi.

**Neka riječ se pogrešno pretvara (npr. treba „нј" a ne „њ").**
Otvorite [issue](../../issues) sa primjerom riječi – dodaćemo je u listu izuzetaka.

**Kako da pređem na novu verziju?**
Isto kao prva instalacija: preuzmite novi ZIP, zatvorite Word i pokrenite
`Instaliraj.bat`. Stara verzija se zamjenjuje.

**Kako dodatak zna kada je „dj" ђ, a kada дј?**
Po pravilima i spisku riječi, pa rijetka riječ ili prezime može ispasti pogrešno
(npr. „Djelić" ostaje Дјелић). Ako napišete pravo „đ", uvijek dobijate ђ.

**Komentar je ostao u starom pismu.**
Tekst komentara koji u sebi ima link ili polje može ostati nepretvoren.

---

## 📋 Verzije

**v1.2**
- „dj" napisano umjesto „đ" sada postaje ђ (Djordje → Ђорђе, takodje → такође),
  a ijekavske riječi ostaju ispravne (djeca → дјеца, gdje → гдје).

**v1.1**
- Mnogo brže pretvaranje dugačkih dokumenata.
- Ispravljeno: v1.0 je brisala komentare i obilježivače postavljene tačno na jednu riječ.

**v1.0** – prva verzija.

---

## 🛠️ Za programere

```
src/Transliteracija.bas   VBA kod (sva logika)
src/customUI14.xml        dugmad na traci (Ribbon)
build.ps1                 pravi Cirilica.dotm iz src/ (potreban Word)
test.ps1                  automatski test instaliranog dodatka
Instaliraj.bat            instaler za korisnike
Deinstaliraj.bat          deinstaler
```

Build (privremeno uključuje *Trust access to the VBA project object model*
i na kraju ga vraća kako je bilo):

```powershell
powershell -ExecutionPolicy Bypass -File build.ps1            # samo napravi Cirilica.dotm
powershell -ExecutionPolicy Bypass -File build.ps1 -Install   # napravi i instaliraj
powershell -ExecutionPolicy Bypass -File test.ps1             # test -> test_rezultat.txt
```

Pravila za „dj" (ђ ili дј) su u konstantama `DJ_DVA` i `DJ_JEDNO`, a izuzeci
(riječi gdje lj/nj/dž nisu jedno slovo) u konstanti `IZUZECI`
na vrhu fajla `src/Transliteracija.bas`.

## Licenca

[MIT](LICENSE) – slobodno koristite, mijenjajte i dijelite.
