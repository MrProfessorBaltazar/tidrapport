# Ändra appen själv

Den här guiden visar hur du gör små ändringar i Tidrapport utan att något går sönder. Gör en sak i taget och testa innan du laddar upp.

## Så gör du varje gång

1. Öppna mappen `tidrapport` i VS Code.
2. Sök med **Ctrl+Shift+F** efter texten eller ordet du vill ändra. Ändra och spara med **Ctrl+S**.
3. Öppna `index.html`, gå längst ner och höj siffran efter `v=` på **alla tre** raderna, till exempel från 12 till 13. Annars kan telefonen använda den gamla koden.
4. Testa på datorn. Skriv i terminalen i mappen `tidrapport`:

   ```
   py -m http.server 5500 --bind 127.0.0.1
   ```

   Öppna http://localhost:5500/ i webbläsaren. Tiderna på din telefon påverkas inte, för datorn har sitt eget minne. Lägg in ett påhittat projekt, spara en tid, exportera och öppna filen i Excel. Ladda om med **Ctrl+F5** efter varje ändring och stoppa med **Ctrl+C** i terminalen.
5. Ladda upp när det fungerar:

   ```
   git add .
   git commit -m "Beskriv ändringen kort"
   git push
   ```

6. Vänta någon minut, stäng appen på telefonen helt och öppna den igen.

## Om något går fel

- **Sidan är tom eller knapparna gör inget:** Oftast saknas ett citattecken, ett komma eller en parentes. Tryck **F12** i webbläsaren och välj **Console**. Det röda meddelandet visar fil och rad.
- **Ångra en fil som du inte har gjort commit på:** `git restore app.js`. Allt du har ändrat i filen sedan förra uppladdningen försvinner.
- **Ångra den senaste uppladdningen:** `git revert HEAD --no-edit` och sedan `git push`.
- Tiderna i telefonen försvinner inte av ett skrivfel i koden. **Ta aldrig bort appen från hemskärmen för att lösa ett problem**, för då försvinner allt som inte är exporterat.

## Tre saker om koden

- Text står mellan citattecken: `"Spara"`. Ändra bara det som står mellan dem.
- Decimaler skrivs med punkt i koden: `7.5`, inte `7,5`.
- Allt efter `//`, och allt mellan `/*` och `*/` eller `<!--` och `-->`, är förklaringar som appen hoppar över.

## Vilken fil gör vad

| Fil | Innehåll |
| --- | --- |
| `index.html` | Sidornas fasta texter, knappar, färger och storlekar |
| `app.js` | Det som händer när man trycker, sparar, exporterar och återställer |
| `sheets.js` | Vad som står i Excel-filen: Tid, Fakturaunderlag och dagböckerna |
| `excel.js` | Tekniken som skapar och läser Excel-filer. Behöver normalt inte ändras |
| `icon.png` | Ikonen på hemskärmen, 180 gånger 180 bildpunkter |
| `README.md` | Hur appen används och läggs ut, på engelska |
| `CLAUDE.md` | Regler för Claude i VS Code. Laddas inte upp |

När en tid sparas går det till så här: `index.html` visar formuläret, `app.js` kontrollerar och sparar i telefonen. Vid export samlar `app.js` månadens tider, `sheets.js` ställer upp flikarna och `excel.js` gör dem till en fil.

## Vanliga ändringar

### Inställningar överst i `app.js`

| Rad | Betyder |
| --- | --- |
| `const DAY = 8;` | Timmar på en hel dag. Styr varningen och kalenderns färger |
| `const MAX_COMMENT = 100;` | Högsta antal tecken i en kommentar |
| `const REMIND_AFTER = 7 * 864e5;` | Dagar till påminnelsen om export. Ändra bara 7 |
| `const SHOWN = 20;` | Antal poster i listan Senaste innan Visa fler |

Ändrar du `DAY` ska du också ändra texten "Grön är 8 timmar" i `index.html`.

### Förifyllt kilometerpris

Ändra `const KM_PRICE = 7.5;` överst i `sheets.js`.

### Texter och knappar

Sök efter texten. Fasta texter finns i `index.html` och meddelanden i `app.js`. Ändra inte det som står i `id="..."`, för koden hittar rätt med hjälp av det.

### Färger

Färgerna finns överst i `index.html`. En färg skrivs som `#ffd21f`. Klicka på den lilla färgrutan bredvid koden i VS Code för att välja en ny.

- **Det gula:** Sök efter `#ffd21f` i `index.html` och använd ersätt alla (**Ctrl+H**). Den gula färgen i kalendern ändras också. Välj en ljus färg, för texten på den är svart.
- **Kalendern:** Raderna som börjar med `#calendar .green`, `#calendar .red` och `#calendar .yellow`. Byt färgen efter både `background` och `border-color`.

### Rubriker i dagboken

Sök efter till exempel `"Ekonomiavdelning"` i `sheets.js` och ändra texten. Kolon läggs till automatiskt. Vill du byta ordning flyttar du hela raden. Varje rad utom den sista i listan ska sluta med ett komma. Fältens namn på sidan Användare ändras för sig, i listan `USER` i `app.js`.

### Loggans storlek i dagboken

Sök efter `220 / user.logo.width` i `sheets.js`. 220 är största bredd och 100 är största höjd, i bildpunkter.

### Ny uppgift på projekten

Lägg en rad **sist** i listan `DETAILS` i `app.js` och sätt ett komma efter raden ovanför. Exempel:

```js
  ["rate", "Debitering per timme", "number"],     // kronor, sparas som text med punkt: "650.5"
  ["floor", "Våning"]
```

Fältet syns på projektet och som sista kolumn på fliken Tid. Det första ordet (`floor`) är namnet i koden. Använd bara a till z, välj ett som inte redan finns och ändra det aldrig efteråt. Lägg till `"number"` om det bara får vara en siffra eller `"check"` för en kryssruta.

Ska uppgiften också stå i dagboken lägger du till en rad i `sheets.js`, i listan där `"Kundens ordernummer"` står:

```js
        ["Kundens ordernummer", p.order],
        ["Våning", p.floor]
```

### Ny uppgift på sidan Användare

Lägg en rad i listan `USER` i `app.js`, till exempel `["orgnr", "Organisationsnummer", "off"],` ovanför raden med `"address"`. Lägg sedan `["Organisationsnummer", user.orgnr],` i `letterhead` i `sheets.js`, ovanför raden med `"Email"`.

## Var försiktig med det här

- **`KEY` i `app.js`:** Ändras den hittar appen inte tiderna som redan är sparade.
- **Webbadressen:** Byter du namn på GitHub-kontot eller på repot får appen en ny adress och börjar tom.
- **Fliken `Tid`, dess rubriker och filnamnet:** Återställ och Power Query letar efter dem. Fliken ska vara först och nya kolumner ska ligga sist.
- **Texterna i `DETAILS`:** De är också rubriker på fliken Tid. Måste du byta en lägger du den gamla i `OLD_NAMES`, precis under listan, så att äldre filer går att återställa. Byter du `"Kundens referens"` till `"Referens"` skriver du till `"Referens": "Kundens referens"` där. Använder Power Query kolumnen måste frågan också ändras.
- **Formler i `sheets.js`:** Efter `f:` står formeln och efter `v:` det uträknade värdet, som visas i telefonen. Ändra alltid båda.
- **`navigator.share` i `app.js`:** Lägg inget `await` före den. Då slutar dela-menyn att fungera på iPhone.
- **Alla kan läsa filerna på GitHub:** Skriv aldrig in kunder, priser, lösenord eller egna uppgifter i koden.

Exportera alla månader från telefonen innan du laddar upp en ändring som rör något i den här listan.

## Större ändringar

Öppna mappen i VS Code och be Claude om hjälp. Claude läser `CLAUDE.md`, där reglerna för appen står. Beskriv vad du vill och be att få se ändringen innan den laddas upp.
