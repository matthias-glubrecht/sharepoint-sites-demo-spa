// Konfiguration für die Demo-SPA.
// Nach dem Anlegen der App-Registration in Entra ID hier die Werte eintragen.
// Siehe README.md für den Setup-Pfad.

window.AppConfig = {
  // Application (client) ID der App-Registration im Tenant notforsale.onmicrosoft.com.
  // Wird im Entra-Portal angezeigt unter:
  //   Microsoft Entra ID → App registrations → <eure App> → Overview
  clientId: "14aaff19-41b2-42d4-a47a-119cfbcb71ce",

  // Authority — bestimmt, welche Tenants sich einloggen dürfen.
  //   "https://login.microsoftonline.com/organizations" → alle Work-/School-Tenants (Default)
  //   "https://login.microsoftonline.com/common"        → zusätzlich personal Microsoft-Accounts
  //   "https://login.microsoftonline.com/notforsale.onmicrosoft.com" → nur euer Tenant
  authority: "https://login.microsoftonline.com/organizations",

  // Redirect-URI — MUSS exakt (inkl. Trailing-Slash) als "Single-page application"-Redirect
  // in der App-Registration eingetragen sein.
  redirectUri: "https://glubrecht.net/demo-spa",
};