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
orderPattern: ''   // zie hieronder
```

**orderPattern**: als de barcode meer bevat dan alleen het ordernummer (bijvoorbeeld `VA-104518/1`), haalt een patroon zoals `'VA-?\\d+'` het nummer eruit. Leeg laten betekent dat de hele barcode als ordernummer wordt gebruikt.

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
