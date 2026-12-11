// Einstellungen der Produktions-Foto-App.
// Nur diese Datei muss angepasst werden.
window.APP_CONFIG = {
  // Aus der App-Registrierung in Microsoft Entra (Übersicht-Seite)
  tenantId: '2389f1c8-0fae-4d3f-8c7e-301d642ad555',
  clientId: 'ac740909-2d27-41cc-bf96-432ffff9dc8f',

  // SharePoint-Ziel
  sharepointHost: 'outdoorqueen.sharepoint.com',
  sitePath: '/sites/Produktion',
  library: 'Produktionsfotos',

  // Spaltennamen in der Bibliothek
  columns: { order: 'Auftragsnummer', step: 'Schritt', note: 'Bemerkung' },

  // Prozessschritte in Reihenfolge. "name" muss exakt einer Auswahl in der Spalte "Schritt" entsprechen.
  steps: [
    { key: 'kleinteile',    name: 'Kleinteile',    file: 'Kleinteile',    hint: 'Schrauben, Beschläge, Zubehör vollständig' },
    { key: 'gesaegt',       name: 'Gesägt',        file: 'Gesaegt',       hint: 'Profile auf Maß, auf dem Wagen' },
    { key: 'verpackt',      name: 'Verpackt',      file: 'Verpackt',      hint: 'Foliert und etikettiert' },
    { key: 'versandbereit', name: 'Versandbereit', file: 'Versandbereit', hint: 'Draußen am Ladeplatz' }
  ],

  // Optional: regulärer Ausdruck, der die Auftragsnummer aus dem Barcode holt, z. B. 'VA-?\\d+'.
  // Leer lassen = der ganze Barcode-Inhalt ist die Auftragsnummer.
  orderPattern: '',

  // Fotos werden vor dem Hochladen verkleinert (längste Seite in Pixel) und als JPEG gespeichert.
  maxImageSize: 2048,
  jpegQuality: 0.85
};
