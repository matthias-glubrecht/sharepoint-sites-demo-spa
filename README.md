# SharePoint Sites Demo (SPA)

Statische **Single-Page-App**, die das klassische Browser-Auth-Muster zeigt:
**App-Registrierung → delegierte Berechtigung → Microsoft Graph → Daten im Browser** —
ganz ohne Client-Secret und ohne Backend.

Begleitend zum Workshop *Developer Workshop: Azure & Microsoft 365*. Die App ist
bewusst der **Gegenpol** zum app-only-Ansatz mit Managed Identity: Hier „handelt"
der angemeldete Benutzer, nicht ein Dienst.

> **Installation in Azure inkl. App-Registrierung im Entra Portal:**
> **[→ INSTALLATION.md](INSTALLATION.md)** — vollständige Schritt-für-Schritt-Anleitung.

---

## Was die App tut

1. **Anmelden** mit einem Work-/School-Account (`User.Read`) — jeder Endanwender
   kann selbst zustimmen. Name, UPN und Tenant-ID kommen direkt aus dem ID-Token.
2. **Sitecollections laden** (`Sites.Read.All`) — ruft
   `GET https://graph.microsoft.com/v1.0/sites?search=*` auf. Diese Berechtigung
   ist **Admin-Consent-pflichtig** — genau das ist der didaktische Schlüsselmoment.

```mermaid
flowchart LR
    User([Benutzer im Browser])
    SWA[Azure Static Web App]
    Entra[Microsoft Entra ID]
    Graph[Microsoft Graph]

    User -->|Seite laden| SWA
    User -->|Login OAuth2 + PKCE| Entra
    Entra -->|ID- und Access-Token| User
    User -->|GET /sites mit Bearer-Token| Graph
    Graph -->|JSON Site-Liste| User
```

---

## Delegated vs. app-only — der didaktische Kontrast

| Aspekt | Diese Demo (delegated) | Workshop-Sample (app-only + MI) |
|---|---|---|
| Wer „handelt"? | Der eingeloggte Benutzer | Die Azure Function selbst |
| Auth-Flow | OAuth2 Auth-Code + PKCE im Browser | IMDS / Managed Identity |
| Credentials der App | Nur Client-ID (kein Secret dank SPA + PKCE) | Gar nichts — von Azure verwaltet |
| Berechtigungstyp | **Delegated** (User muss berechtigt sein) | **Application** (App ist berechtigt) |
| Wann passend? | Benutzer-Tools, UIs, Browser-Apps | Backend-Services, Hintergrund-Jobs |

In einer einzigen Seite werden so sichtbar: klassisches App-Reg-Modell, OAuth2 +
PKCE im Browser, ID-Token vs. Access-Token, delegierte Berechtigungen,
Benutzer-Consent vs. Admin-Consent und ein Microsoft-Graph-Aufruf mit Bearer-Token.

---

## Projektstruktur

```
demo-spa/
  index.html        Layout, Buttons, MSAL.js per CDN
  app.js            MSAL-Setup, Login, Token-Acquire, Graph-Call
  config.js         Client-ID / Authority / Redirect-URI  ← HIER eigene Werte eintragen
  styles.css        minimal-modernes Styling
  INSTALLATION.md   vollständige Installationsanleitung (Azure + Entra)
  README.md         diese Datei
```

Keine Server-Komponente, kein Build-Schritt, keine Abhängigkeiten außer MSAL.js
(per CDN eingebunden). Statisches Hosting genügt.

---

## Schnellstart

1. **Hosten** — als Azure Static Web App (Free) deployen → öffentliche HTTPS-URL.
2. **Registrieren** — App im Entra Portal anlegen, Plattform **SPA**, Redirect-URI
   = die URL aus Schritt 1.
3. **Berechtigen** — delegiert `User.Read` + `Sites.Read.All`, Admin-Consent
   erteilen.
4. **Konfigurieren** — `clientId` und `redirectUri` in `config.js` eintragen.
5. **Testen** — URL öffnen, anmelden, Sites laden.

Jeder Schritt ausführlich (Portal- **und** CLI-Weg) in
**[INSTALLATION.md](INSTALLATION.md)**.

---

## Konfiguration

Alle anzupassenden Werte stehen in [`config.js`](config.js):

```js
window.AppConfig = {
  clientId:    "<deine Application (client) ID>",
  authority:   "https://login.microsoftonline.com/organizations",
  redirectUri: "<deine Static-Web-App-URL>",
};
```

`authority`-Optionen:

- `/organizations` → alle Work-/School-Tenants (Default, multitenant)
- `/common` → zusätzlich private Microsoft-Konten
- `/<tenant>.onmicrosoft.com` → nur dein Tenant

---

## Sicherheitshinweise

- **Kein Secret im Repo** — SPA + PKCE brauchen keins.
- **Die Client-ID ist öffentlich** — by design für SPAs (im Browser ohnehin
  auslesbar). Die Redirect-URI-Allowlist schützt den Token-Austausch.
- **`Sites.Read.All` ist lesend** und wirkt **delegiert**: Der Benutzer sieht nur,
  was er in SharePoint ohnehin sehen darf.
- **Deployment-Geheimnisse** (SWA-Token, SFTP-/FTP-Zugangsdaten) gehören **nicht**
  ins Repository — sie sind über `.gitignore` ausgeschlossen.
- Für produktive Apps zusätzlich die
  [Best Practices für App-Registrierungen](https://learn.microsoft.com/entra/identity-platform/security-best-practices-for-app-registration)
  beachten.

---

## Lizenz

[MIT](LICENSE) © 2026 Matthias Glubrecht
