# INPRO GROUP – Projektna dokumentacija (prototip)

## Zagon

```
npm install
npm start
```

Pred prvim zagonom v `.env.local` nastavite `ACCESS_CODE` (najmanj 16 znakov) in `SESSION_SECRET` (najmanj 32 bajtov). Strežnik se brez veljavnih vrednosti ne zažene; vgrajenih ali šibkih privzetih skrivnosti ni.

V PowerShellu lahko ustvarite naključno dostopno kodo in skrivnost seje, nato obe vrednosti ročno vnesete v `.env.local`:

```
node -e "const c=require('node:crypto'); console.log('ACCESS_CODE='+c.randomBytes(24).toString('base64url')); console.log('SESSION_SECRET='+c.randomBytes(32).toString('base64url'))"
```

Odprite **http://localhost:5000** – po prijavi se odpre **AI Asistent**. Seja velja 12 ur, je podpisana in shranjena v `HttpOnly` piškotku; napačne kode so omejene na pet poskusov v 15 minutah na naslov. Odjava prekliče sejo ter počisti lokalno in sejno shrambo brskalnika.
Ta strežnik je namenjen lokalni uporabi na `localhost`; objava na Vercel ni podprta.

## Zasebnost in AI

Dokumenti, poslani v Gemini, se pošljejo zunanjemu ponudniku za obdelavo. Pred uporabo resničnih podatkov strank preverite pogoje hrambe, pogodbo o obdelavi podatkov (DPA) in odobritev podjetja. Navodila, vdelana v dokumente, obravnava AI kot nezaupljivo vsebino, vendar to ni absolutno jamstvo proti prompt injection.

## Glavni meni

Aplikacija je razdeljena na štiri vstopne točke: **AI Asistent**, **Projekti**, **Predloge & Ponudbe** in **Nastavitve**.
V razdelkih Projekti ter Predloge & Ponudbe so povezave do dokumentov, e-pošte, knjižnice predlog, priprave ponudb in združevanja PDF.
Starejše strani so še vedno dosegljive prek svojih naslovov.

## AI Asistent (prva stran)

Enoten delovni prostor za nalaganje, pogovor in rezultate:

1. **Datoteke:** povlecite datoteke, cele mape ali ZIP (do 25 MB na datoteko).
   Podprto: PDF, Word (.docx), Excel (.xlsx), CSV, TXT, e-pošta (.eml), slike (JPG, PNG, WEBP) in ASCII CAD (`.dxf`).
   Binarni `.dwg` ni podprt (načrt v CAD programu shranite kot `.dxf` ali izvozite v `.pdf`). S kljukicami izberete, kaj AI vidi;
   z ikono zaznamka označite Word predlogo (mušter).
2. **Pogovor:** izberite opravilo – pregled in povzetek, preverjanje neskladij, združevanje PDF, dopolnitev Word predloge ali pripravo osnutka – oziroma napišite svoj ukaz.
   Spodnja vrstica stanja sproti kaže, kaj se bere (lokalno ali z AI OCR) in koliko AI klicev je bilo porabljenih.
3. **Rezultati:** vsak rezultat je nova datoteka (izvirniki ostanejo nespremenjeni). Pred prenosom ga lahko
   popravite (imena datotek, vrstni red strani, besedilo in cene, celice v Excelu) – vsaka sprememba je nova različica.

Začasne datoteke asistenta so v `data/assistant-tmp/` in se samodejno izbrišejo po 24 urah.
V Dokumentih lahko izbrane datoteke pošljete v asistenta (gumb »Pošlji v AI Asistenta«),
rezultat pa iz asistenta shranite v projekt (»Shrani v projekt«).

## Gemini AI (neobvezno)

1. Brezplačen ključ ustvarite na https://aistudio.google.com/apikey
2. Odprite datoteko `.env.local` in ključ prilepite v vrstico:
   ```
   GEMINI_API_KEY=vaš_ključ
   ```
3. Ponovno zaženite strežnik (`npm start`). Zgoraj desno se oznaka »Demo način« zamenja z »Gemini AI«.

Brez ključa aplikacija deluje v demo načinu: podatki se preberejo s pravili, brez AI, skenirani dokumenti pa se ne preberejo.
Privzeto je hitri način za plačljivi API (`GEMINI_TIER=paid`). Za brezplačni ključ izberite »Brezplačni API (varčni način)« v Nastavitvah ali nastavite `GEMINI_TIER=free`.
Vse nastavitve so opisane v `.env.example`.

## Preverjanje

```
npm test            # samodejni testi (ZIP, preimenovanje, PDF, Word, Excel …)
npm run typecheck   # preverjanje tipov
npm run build       # produkcijska gradnja v dist/
npm run start:prod  # zagon iz dist/
```

Naložene datoteke projektov se shranijo v `data/uploads/`. Projekti, e-pošta, ponudbe in besedila so v `data/projects.json`.
Nastavitve → »Izbriši vse podatke« pred brisanjem shrani varnostno kopijo v `data/backups/`.
