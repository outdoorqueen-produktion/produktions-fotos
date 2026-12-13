# Produktions-Fotos – installatie

Web-app voor de werkvloer: **Laufzettel scannen → stap kiezen → foto's maken → automatisch in SharePoint**.
App-teksten in het Duits. Geen extra licenties nodig; iedereen met een Microsoft 365-account en bewerkrechten op de SharePoint-site kan hem gebruiken.

## Bestanden

| Bestand | Wat |
|---|---|
| `config.js` | **Het enige bestand dat je invult**: tenant, app-ID, SharePoint-site, stappen |
| `index.html`, `style.css`, `app.js` | De app zelf |
| `auth.js` | Inloggen met Microsoft (zonder extra bibliotheek) |
| `graph.js` | Uploaden naar SharePoint via Microsoft Graph |
| `manifest.webmanifest`, `icon-*.png` | Zodat hij als app op het beginscherm kan |
| `staticwebapp.config.json` | Instellingen voor Azure Static Web Apps |

Snel proberen zonder inloggen: open de app met `?demo` achter het adres. Er wordt dan niets geüpload.

## Stap 1 – SharePoint-bibliotheek

Bibliotheek **Produktionsfotos** met de kolommen:
- `Auftragsnummer`: één regel tekst, geïndexeerd
- `Schritt`: keuze (Kleinteile, Gesägt, Verpackt, Versandbereit)
- `Bemerkung`: meerdere regels tekst

De app maakt per order zelf een map aan (`Produktionsfotos/VA-104518/`). Bestandsnaam: `VA-104518_Gesaegt_2026-12-14_093012_1.jpg`. Wie en wanneer staat automatisch in *Erstellt von* / *Erstellt*.

## Stap 2 – App-registratie in Microsoft Entra (± 10 min, beheerdersaccount)

1. Ga naar **entra.microsoft.com → Anwendungen → App-Registrierungen → Neue Registrierung**.
2. Naam: `Produktions-Fotos`. Kontotypen: **Nur Konten in diesem Organisationsverzeichnis**.
3. Umleitungs-URI: platform **Single-Page-Anwendung (SPA)**, adres `http://localhost:4280/`. Na stap 3 voeg je hier ook het echte adres toe.
4. Klik **Registrieren**. Neem de **Anwendungs-ID (Client)** en **Verzeichnis-ID (Mandant)** over in `config.js`.
5. **API-Berechtigungen → Berechtigung hinzufügen → Microsoft Graph → Delegierte Berechtigungen → `Sites.ReadWrite.All`**. Klik daarna **Administratorzustimmung erteilen**.

> "Delegiert" betekent: de app doet nooit meer dan de ingelogde medewerker zelf mag. De app uploadt alleen naar de bibliotheek uit `config.js`.

## Stap 3 – Online zetten met Azure Static Web Apps (gratis)

1. Ga naar **portal.azure.com → Static Web Apps → Erstellen**. Plan **Free**, regio **West Europe**. Bij de bron voor de implementatie kies je **Andere**.
2. Na het aanmaken krijg je een adres, bijvoorbeeld `https://xxx.azurestaticapps.net`. Voeg dat adres, **met `/` aan het eind**, toe als SPA-Umleitungs-URI bij de app-registratie (stap 2.3).
3. Klik **Bereitstellungstoken verwalten** en kopieer de token.
4. Online zetten (Node.js nodig), vanuit deze map:
   ```
   npx @azure/static-web-apps-cli deploy . --deployment-token <TOKEN> --env production
   ```
   Elke wijziging zet je met hetzelfde commando opnieuw online.

## config.js invullen

```js
tenantId: '<Verzeichnis-ID>',
clientId: '<Anwendungs-ID>',
sharepointHost: 'jullienaam.sharepoint.com',
sitePath: '/sites/Produktion',
library: 'Produktionsfotos',
orderPattern: 'AB\\d{2}-\\d{5}'
```

**orderPattern**: het enige toegestane formaat voor ordernummers (nu AB + 2 cijfers + streepje + 5 cijfers, bijvoorbeeld `AB26-00050`). Andere nummers worden geweigerd, of ze nu gescand, gelezen of ingetypt zijn. Foto's met een ongeldig nummer worden ook niet geüpload.

## Nummer lezen (tekstherkenning)

- **Nummer lesen**: houd het AB-nummer in het kader en tik op de knop. De app leest het nummer van het camerabeeld en vraagt ter controle *„stimmt sie?"*.
- Werkt de live camera niet, dan verschijnt **Laufzettel fotografieren**. De app leest het nummer dan uit de foto.
- **Intypen**: AB staat er al voor. Je typt alleen 7 cijfers; het streepje komt er vanzelf bij.
- De herkenning (Tesseract.js) draait op de telefoon zelf. Bij de eerste keer wordt ± 5 MB van cdn.jsdelivr.net geladen.

## Übersicht (overzicht)

Tabblad **Übersicht** onderin: alle orders waarvan in de laatste 14 dagen foto's zijn gemaakt, op alle telefoons samen, met per order welke stappen al klaar zijn. Filters: *In Arbeit*, *Versandbereit* en *Alle*. Zoeken kan op een deel van het nummer.
De gegevens komen uit de SharePoint-bibliotheek, dus er is geen BC-koppeling voor nodig. Leverweek en statuscode uit BC volgen in fase 2.
Tip voor later: indexeer in de bibliotheek ook de kolom *Erstellt* (Bibliothekseinstellungen → Indizierte Spalten). Dan blijft het overzicht ook bij meer dan 5.000 foto's snel.

## Updates en testen

- `main` = de versie voor de werkvloer (GitHub Pages).
- `test` = de testversie. Probeer die in demomodus via
  `https://raw.githack.com/outdoorqueen-produktion/produktions-fotos/test/index.html?demo`
- Onderin de app staat het versienummer. Bij een nieuwe versie wordt `appVersion` in `config.js` en `?v=` in `index.html` verhoogd, zodat telefoons de nieuwe bestanden ophalen.

## Testen op de telefoon

1. Open het Azure-adres in Safari (iPhone) of Chrome (Android).
2. Log in met je Microsoft-account en sta toegang tot de camera toe.
3. Scan een Laufzettel, kies een stap, maak 2 foto's en upload ze.
4. Check in SharePoint of de map voor die order bestaat en of de kolommen gevuld zijn.
5. Zet de app op het beginscherm: **iPhone**: Delen → *Zum Home-Bildschirm*. **Android**: menu ⋮ → *App installieren* / *Zum Startbildschirm hinzufügen*.

## Goed om te weten

- Foto's worden verkleind tot maximaal 2048 px (± 0,5–1 MB). Dat is genoeg om details te zien, en het uploaden gaat snel, ook op wifi in de hal.
- Mislukt de upload (geen netwerk), dan blijven de foto's in de app staan en tik je opnieuw op *Hochladen*. Wat al geüpload is, wordt niet nog een keer verstuurd.
- Ingelogd blijven: de inlog wordt automatisch verlengd. Ongeveer één keer per dag stuurt de app je kort langs Microsoft; meestal zonder dat je opnieuw een wachtwoord hoeft in te typen.
- De barcodescanner (html5-qrcode) wordt geladen van cdn.jsdelivr.net. Werkt die niet, dan kun je het nummer nog altijd intypen.
