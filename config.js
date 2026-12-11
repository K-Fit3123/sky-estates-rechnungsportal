// Sky Estates Rechnungsportal – Einstellungen für die SharePoint-Ablage
// clientId: «Anwendungs-ID (Client)» der App-Registrierung in Microsoft Entra (kein Geheimnis).
// Solange clientId leer ist, läuft das Portal im Vorschau-Modus (Daten nur im Browser).
window.SKY_CONFIG = {
  tenant: 'kolumbusfreizeitsportag.onmicrosoft.com',
  clientId: '',
  spHost: 'kolumbusfreizeitsportag.sharepoint.com',
  spSite: '/sites/Finanzen',
  baseFolder: 'Intern/Sky Estates AG',
  scopes: ['Sites.ReadWrite.All']
};
