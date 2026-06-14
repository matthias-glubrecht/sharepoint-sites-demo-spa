# Installationsanleitung — SharePoint Sites Demo (SPA)

Diese Anleitung führt **Schritt für Schritt** durch die komplette Installation der
Demo-App in **Microsoft Azure** — von der App-Registrierung im **Microsoft Entra
Portal** über das Hosting als **Azure Static Web App** bis zum ersten erfolgreichen
Login und Microsoft-Graph-Aufruf.

Sie richtet sich an Workshop-Teilnehmer und setzt **kein Vorwissen** zu Entra ID
oder Azure voraus. Jeder Schritt ist sowohl über das **Azure-Portal** (Klick-Weg)
als auch optional über die **Azure CLI** (Befehlszeile) beschrieben.

> **Lesezeit/Dauer:** ca. 30–45 Minuten beim ersten Mal.
> **Kosten:** 0 € — alle verwendeten Dienste laufen im kostenlosen Kontingent
> (Azure Static Web Apps *Free*-Tarif, App-Registrierung ist gratis).

---

## Inhaltsverzeichnis

1. [Was am Ende läuft](#was-am-ende-läuft)
2. [Architektur in Kürze](#architektur-in-kürze)
3. [Voraussetzungen](#voraussetzungen)
4. [Schritt 0 — Quellcode beschaffen](#schritt-0--quellcode-beschaffen)
5. [Schritt 1 — In Azure hosten (Azure Static Web Apps)](#schritt-1--in-azure-hosten-azure-static-web-apps)
6. [Schritt 2 — App-Registrierung im Entra Portal](#schritt-2--app-registrierung-im-entra-portal)
7. [Schritt 3 — API-Berechtigungen vergeben](#schritt-3--api-berechtigungen-vergeben)
8. [Schritt 4 — `config.js` befüllen](#schritt-4--configjs-befüllen)
9. [Schritt 5 — Redirect-URI abgleichen und neu deployen](#schritt-5--redirect-uri-abgleichen-und-neu-deployen)
10. [Schritt 6 — Testen](#schritt-6--testen)
11. [Admin-Consent für fremde Tenants (Multi-Tenant)](#admin-consent-für-fremde-tenants-multi-tenant)
12. [Lokal ausführen (optional)](#lokal-ausführen-optional)
13. [Troubleshooting](#troubleshooting)
14. [Aufräumen](#aufräumen)
15. [Sicherheitshinweise](#sicherheitshinweise)

---

## Was am Ende läuft

Eine **statische Single-Page-App** (nur `index.html`, `app.js`, `config.js`,
`styles.css` — kein Server, kein Build-Schritt), die

1. öffentlich unter einer HTTPS-Adresse wie
   `https://<name>.azurestaticapps.net` erreichbar ist,
2. den Benutzer per **Microsoft Entra ID** anmeldet (OAuth2 Auth-Code-Flow + PKCE,
   **ohne Client-Secret**),
3. mit dem erhaltenen Token **Microsoft Graph** aufruft und SharePoint-Sites
   auflistet.

---

## Architektur in Kürze

```mermaid
flowchart LR
    User([Benutzer im Browser])
    SWA[Azure Static Web App<br/>statische Dateien + HTTPS]
    Entra[Microsoft Entra ID<br/>Login + Token]
    Graph[Microsoft Graph<br/>/sites?search=*]

    User -->|1. Seite laden| SWA
    SWA -->|2. App-Code läuft im Browser| User
    User -->|3. Login Popup<br/>OAuth2 + PKCE| Entra
    Entra -->|4. ID- und Access-Token| User
    User -->|5. GET mit Bearer-Token| Graph
    Graph -->|6. JSON Site-Liste| User
```

| Baustein | Rolle | Azure-/Entra-Dienst |
|---|---|---|
| Hosting | Liefert die statischen Dateien per HTTPS aus | Azure Static Web Apps (Free) |
| Identität | Meldet den Benutzer an, stellt Tokens aus | Microsoft Entra ID (App-Registrierung) |
| Daten | Liefert die SharePoint-Sites | Microsoft Graph |

Wichtig: Es gibt **kein Backend**. Der gesamte Auth-Flow läuft im Browser. Die
**Client-ID ist öffentlich** (das ist bei SPAs so vorgesehen), ein **Secret gibt es
bewusst nicht** — PKCE schützt den Token-Austausch.

---

## Voraussetzungen

| # | Voraussetzung | Hinweis |
|---|---|---|
| 1 | **Azure-Abonnement** | Ein kostenloses Abo genügt. <https://azure.microsoft.com/free> |
| 2 | **Microsoft-Entra-ID-Tenant**, in dem du eine App registrieren darfst | Üblicherweise derselbe Tenant wie das Azure-Abo. Du brauchst mindestens die Rolle **Application Developer**. |
| 3 | **Admin-Consent für `Sites.Read.All`** | Diese Berechtigung erfordert eine **Administrator-Zustimmung**. Entweder bist du selbst **Global-/Privileged-Role-Administrator**, oder du brauchst jemanden, der einmalig zustimmt (siehe [Schritt 3](#schritt-3--api-berechtigungen-vergeben)). |
| 4 | **Webbrowser** | Edge, Chrome, Firefox — aktuell. |
| 5 | *Optional:* **Git** | Für `git clone` und den GitHub-gestützten Deploy. <https://git-scm.com> |
| 6 | *Optional:* **Azure CLI** | Für den Befehlszeilen-Weg. <https://learn.microsoft.com/cli/azure/install-azure-cli> |
| 7 | *Optional:* **Node.js + SWA CLI** | Nur für lokales Testen / manuelles Deployen. <https://nodejs.org> |

> **Welcher Weg ist der richtige?** Wer es klickt, folgt überall dem
> **Portal-Weg**. Wer die Befehlszeile mag, nimmt die **CLI-Boxen**. Beide führen
> zum selben Ergebnis — nicht mischen ist am übersichtlichsten.

---

## Schritt 0 — Quellcode beschaffen

Klone dieses Repository oder lade es als ZIP herunter.

```bash
git clone https://github.com/<dein-konto>/sharepoint-sites-demo-spa.git
cd sharepoint-sites-demo-spa
```

Für den **GitHub-gestützten Azure-Deploy** (empfohlen, siehe Schritt 1a) brauchst
du eine **eigene Kopie unter deinem GitHub-Konto** — am einfachsten per **Fork**
über die GitHub-Weboberfläche (Button *Fork* oben rechts).

---

## Schritt 1 — In Azure hosten (Azure Static Web Apps)

Azure Static Web Apps ist der ideale Dienst für eine reine Browser-App: kostenlos,
automatisches HTTPS, eine fertige öffentliche URL. Du erhältst am Ende dieses
Schritts eine Adresse wie `https://<name>.azurestaticapps.net` — **diese URL wird
in Schritt 2 als Redirect-URI gebraucht.**

> **Reihenfolge ist Absicht:** Erst hosten (URL bekommen), dann die
> App-Registrierung mit genau dieser URL anlegen. So muss die Redirect-URI nur
> einmal eingetragen werden.

### Weg 1a — Azure-Portal mit GitHub-Anbindung (empfohlen)

Voraussetzung: Du hast das Repo unter deinem GitHub-Konto (Fork aus Schritt 0).

1. Im [Azure-Portal](https://portal.azure.com) oben **Ressource erstellen** →
   nach **Static Web App** suchen → **Erstellen**.
2. Formular **Grundlagen** ausfüllen:

   | Feld | Wert |
   |---|---|
   | Abonnement | dein Abo |
   | Ressourcengruppe | **Neu erstellen** → `rg-demo-spa` |
   | Name | z. B. `swa-demo-spa-<deine-initialen>` |
   | Plantyp | **Free** |
   | Region für Azure Functions … | nächstgelegene Region (z. B. *West Europe*) |
   | Quelle bereitstellen | **GitHub** |

3. **Bei GitHub anmelden**, dann auswählen:

   | Feld | Wert |
   |---|---|
   | Organisation | dein GitHub-Konto |
   | Repository | `sharepoint-sites-demo-spa` |
   | Branch | `main` |

4. Abschnitt **Builddetails**:

   | Feld | Wert |
   |---|---|
   | Buildvoreinstellungen | **Custom** |
   | App location | `/` |
   | Api location | *(leer lassen)* |
   | Output location | *(leer lassen)* |

5. **Überprüfen + erstellen** → **Erstellen**.

Azure legt jetzt automatisch im GitHub-Repo einen Workflow unter
`.github/workflows/` an und startet das erste Deployment (sichtbar im Repo unter
*Actions*). Nach 1–2 Minuten ist die App online.

Die URL findest du im Portal auf der **Übersichtsseite** der Static Web App unter
**URL** (z. B. `https://gentle-bush-0abc123.azurestaticapps.net`). **Notiere sie.**

> **Tipp:** Weil das Deployment an den `main`-Branch gekoppelt ist, genügt später
> ein `git push`, um Änderungen (z. B. an `config.js`) zu veröffentlichen.

### Weg 1b — Azure CLI (ohne GitHub, manuelles Deployment)

Wer keinen GitHub-Workflow möchte, erstellt die Static Web App „leer" und lädt die
Dateien manuell hoch.

```bash
# Anmelden
az login

# Ressourcengruppe anlegen
az group create --name rg-demo-spa --location westeurope

# Static Web App (Free) ohne Quellanbindung erstellen
az staticwebapp create \
  --name swa-demo-spa \
  --resource-group rg-demo-spa \
  --location westeurope \
  --sku Free

# Deployment-Token abrufen (geheim halten!)
az staticwebapp secrets list \
  --name swa-demo-spa \
  --resource-group rg-demo-spa \
  --query "properties.apiKey" -o tsv
```

Anschließend mit der **SWA CLI** (`npm install -g @azure/static-web-apps-cli`) aus
dem Projektordner heraus deployen:

```bash
swa deploy ./ --env production --deployment-token <token-aus-dem-befehl-oben>
```

Die öffentliche URL liefert:

```bash
az staticwebapp show --name swa-demo-spa --resource-group rg-demo-spa \
  --query "defaultHostname" -o tsv
```

> Die Ausgabe ist nur der Hostname (`<name>.azurestaticapps.net`). Die vollständige
> URL ist `https://` + dieser Hostname.

### Alternative: Azure Storage Static Website

Geht ebenfalls (Storage-Konto → **Static website** aktivieren → Dateien in den
Container `$web` laden). Der Static-Web-Apps-Weg ist für diese Demo aber einfacher
und liefert direkt HTTPS — daher hier nicht weiter ausgeführt.

---

## Schritt 2 — App-Registrierung im Entra Portal

Jetzt registrieren wir die App in **Microsoft Entra ID**. Diese Registrierung ist
die „Identität" der Anwendung: Sie definiert, **wer sich anmelden darf**, **wohin
Entra die Tokens zurückschickt** (Redirect-URI) und **welche Berechtigungen** die
App anfragen darf.

### Weg 2 — Azure-Portal (empfohlen)

1. Im [Azure-Portal](https://portal.azure.com) nach **Microsoft Entra ID** suchen
   und öffnen.
2. Links **App-Registrierungen** → oben **+ Neue Registrierung**.
3. Formular ausfüllen:

   | Feld | Wert |
   |---|---|
   | **Name** | `SharePoint Sites Demo SPA` (frei wählbar) |
   | **Unterstützte Kontotypen** | **Konten in einem beliebigen Organisationsverzeichnis (mehrinstanzenfähig / multitenant)** |
   | **Umleitungs-URI (Redirect URI)** | Plattform **Single-page application (SPA)** auswählen, Wert = **deine Static-Web-App-URL aus Schritt 1**, z. B. `https://gentle-bush-0abc123.azurestaticapps.net` |

   > **Wichtig — exakte Übereinstimmung:** Die Redirect-URI muss **zeichengenau**
   > mit dem Wert übereinstimmen, den du später in `config.js` als `redirectUri`
   > einträgst — inkl. Groß-/Kleinschreibung und **ohne** abschließenden
   > Schrägstrich, wenn du auch in `config.js` keinen verwendest. Wähle eine Form
   > und nutze sie an **beiden** Stellen identisch.
   >
   > **Plattform muss „SPA" sein**, nicht „Web". Bei „Web" verlangt Entra ein
   > Secret und blockiert den Browser-Flow (Fehler `AADSTS9002326`).

4. **Registrieren** klicken.
5. Auf der **Übersichtsseite** der neuen App-Registrierung die
   **Anwendungs-(Client-)ID** kopieren — die brauchst du in
   [Schritt 4](#schritt-4--configjs-befüllen).

### Weg 2 — Azure CLI (alternativ)

```bash
# App-Registrierung anlegen (multitenant)
az ad app create \
  --display-name "SharePoint Sites Demo SPA" \
  --sign-in-audience AzureADMultipleOrgs

# Die zurückgegebene appId notieren, dann die SPA-Redirect-URI setzen:
az ad app update --id <appId> \
  --set "spa={\"redirectUris\":[\"https://gentle-bush-0abc123.azurestaticapps.net\"]}"
```

> Der CLI-Support für **SPA**-Redirect-URIs ist umständlich (eigenes `spa`-Objekt,
> JSON-Escaping auf Windows heikel). Im Zweifel die Redirect-URI im **Portal**
> unter *Authentifizierung → Plattformkonfigurationen* nachpflegen.

---

## Schritt 3 — API-Berechtigungen vergeben

Die App benötigt zwei **delegierte** Microsoft-Graph-Berechtigungen:

| Berechtigung | Consent-Typ | Wozu |
|---|---|---|
| `User.Read` | **Benutzer-Consent** (jeder darf selbst zustimmen) | Login + Anzeige von Name/UPN |
| `Sites.Read.All` | **Admin-Consent erforderlich** | SharePoint-Sites lesen |

### Weg 3 — Azure-Portal

1. In der App-Registrierung links **API-Berechtigungen** öffnen.
2. **+ Berechtigung hinzufügen** → **Microsoft Graph** → **Delegierte
   Berechtigungen**.
3. Nacheinander suchen und anhaken:
   - `User.Read`
   - `Sites.Read.All`
4. **Berechtigungen hinzufügen**.
5. **Administratorzustimmung für \<Tenant\> erteilen** klicken und bestätigen.
   In der Spalte **Status** muss bei beiden Einträgen ein **grüner Haken**
   („Gewährt für \<Tenant\>") erscheinen.

> **Du bist nicht Admin?** Dann gib `User.Read` reicht für den Login — der
> Sites-Button schlägt ohne Admin-Consent fehl. Die App zeigt dann automatisch
> eine **Admin-Consent-URL** an, die du an deine IT-Administration weitergeben
> kannst (siehe [Abschnitt Multi-Tenant](#admin-consent-für-fremde-tenants-multi-tenant)).

### Weg 3 — Azure CLI (alternativ)

```bash
# Microsoft Graph = 00000003-0000-0000-c000-000000000000
# User.Read (delegiert)       = e1fe6dd8-ba31-4d61-89e7-88639da4683d
# Sites.Read.All (delegiert)  = 205e70e5-aba6-4c52-a976-6d2d46c48043

az ad app permission add --id <appId> \
  --api 00000003-0000-0000-c000-000000000000 \
  --api-permissions \
    e1fe6dd8-ba31-4d61-89e7-88639da4683d=Scope \
    205e70e5-aba6-4c52-a976-6d2d46c48043=Scope

# Admin-Consent (erfordert Administrator-Rechte)
az ad app permission admin-consent --id <appId>
```

> Die oben genannten GUIDs sind die **festen, well-known IDs** von Microsoft Graph
> und seinen Berechtigungen. Im Portal kannst du sie alternativ einfach **per Name
> suchen** — das ist weniger fehleranfällig.

---

## Schritt 4 — `config.js` befüllen

Öffne `config.js` im Projektordner und trage **deine** Werte ein. Standardmäßig
steht hier die App-Registrierung des Trainers — **ersetze mindestens `clientId` und
`redirectUri` durch deine eigenen Werte.**

```js
window.AppConfig = {
  // Anwendungs-(Client-)ID aus Schritt 2 (Übersichtsseite der App-Registrierung).
  clientId: "00000000-0000-0000-0000-000000000000",

  // Authority — wer sich anmelden darf:
  //   ".../organizations"            → alle Work-/School-Tenants (Default, multitenant)
  //   ".../common"                   → zusätzlich private Microsoft-Konten
  //   ".../<dein-tenant>.onmicrosoft.com" → nur dein Tenant
  authority: "https://login.microsoftonline.com/organizations",

  // MUSS exakt der in Schritt 2 registrierten SPA-Redirect-URI entsprechen.
  redirectUri: "https://gentle-bush-0abc123.azurestaticapps.net",
};
```

**Checkliste:**

- [ ] `clientId` = die **Client-ID deiner** App-Registrierung
- [ ] `redirectUri` = die **URL deiner** Static Web App (zeichengleich zur
      registrierten Redirect-URI)
- [ ] `authority` passt zur gewünschten Zielgruppe (Default `organizations` ist
      für den Workshop in Ordnung)

---

## Schritt 5 — Redirect-URI abgleichen und neu deployen

Stelle sicher, dass **diese drei Werte exakt übereinstimmen**:

1. die als **SPA-Redirect-URI** in der App-Registrierung eingetragene Adresse
   (Schritt 2),
2. der `redirectUri` in `config.js` (Schritt 4),
3. die tatsächliche **URL deiner Static Web App** (Schritt 1).

Dann die geänderte `config.js` veröffentlichen:

- **GitHub-Weg (1a):** committen und pushen — der Workflow deployt automatisch:

  ```bash
  git add config.js
  git commit -m "config: eigene Client-ID und Redirect-URI"
  git push
  ```

- **Manueller Weg (1b):** erneut deployen:

  ```bash
  swa deploy ./ --env production --deployment-token <token>
  ```

---

## Schritt 6 — Testen

1. Öffne die **URL deiner Static Web App** im Browser.
2. **Sign in mit Work/School-Account** klicken → im Popup mit einem
   Microsoft-365-Konto anmelden. Beim ersten Mal fragt Entra nach Zustimmung zu
   `User.Read` → **Akzeptieren**.
3. Name, UPN und Tenant-ID erscheinen. ✅
4. **Sitecollections laden (Sites.Read.All)** klicken.
   - **Im eigenen Tenant mit erteiltem Admin-Consent:** eine Tabelle mit
     SharePoint-Sites erscheint. ✅
   - **Ohne Admin-Consent / fremder Tenant:** Fehlermeldung + automatisch
     eingeblendete Admin-Consent-URL (siehe nächster Abschnitt).

Das **Log**-Feld unten zeigt jeden Schritt mit Zeitstempel — hilfreich bei der
Fehlersuche.

---

## Admin-Consent für fremde Tenants (Multi-Tenant)

Weil die App **multitenant** registriert ist, kann sich ein Benutzer aus einem
**fremden** Microsoft-365-Tenant anmelden. `User.Read` (Login) funktioniert dann
sofort per Benutzer-Consent. Für `Sites.Read.All` ist jedoch die Zustimmung eines
**Administrators des fremden Tenants** nötig.

Schlägt „Sitecollections laden" mit einem Code wie `AADSTS65001` fehl, baut die App
**automatisch** eine Admin-Consent-URL nach diesem Muster und zeigt sie an:

```
https://login.microsoftonline.com/<TENANT_ID>/adminconsent?client_id=<CLIENT_ID>&redirect_uri=<REDIRECT_URI>
```

Diesen Link gibt der Benutzer an seinen Tenant-Administrator weiter. Nach **einer**
Zustimmung funktioniert die App für **alle** Benutzer dieses Tenants.

> **Didaktischer Kern der Demo:** Genau hier wird der Unterschied zwischen
> **Benutzer-Consent** (`User.Read`) und **Admin-Consent** (`Sites.Read.All`)
> greifbar.

---

## Lokal ausführen (optional)

Zum Entwickeln/Ausprobieren ohne Azure: MSAL erlaubt `http://localhost` (nur dort
auch ohne HTTPS). Du brauchst einen kleinen statischen Webserver.

```bash
# Variante A: Node
npx http-server -p 5173

# Variante B: Python
python -m http.server 5173
```

Dann:

1. In der App-Registrierung eine **zweite SPA-Redirect-URI** ergänzen:
   `http://localhost:5173`
2. In `config.js` `redirectUri` (vorübergehend) auf `http://localhost:5173` setzen.
3. <http://localhost:5173> öffnen.

> Vor dem Deploy nach Azure den `redirectUri` wieder auf die Static-Web-App-URL
> zurückstellen.

---

## Troubleshooting

| Symptom / Fehlercode | Ursache | Lösung |
|---|---|---|
| **`AADSTS50011` — redirect URI mismatch** | Die `redirectUri` in `config.js` steht nicht (zeichengenau) als SPA-Redirect-URI in der App-Registrierung. | Beide Werte exakt angleichen (Groß-/Kleinschreibung, Schrägstrich). |
| **`AADSTS9002326` — cross-origin token redemption … 'Single-Page Application'** | Redirect-URI ist als Plattform **Web** statt **SPA** registriert. | In *Authentifizierung* die URI unter **Single-page application** eintragen, den Web-Eintrag entfernen. |
| **`AADSTS65001` — consent required** (beim Sites-Laden) | `Sites.Read.All` hat keinen Admin-Consent (im aktuellen Tenant). | Admin-Consent erteilen ([Schritt 3](#schritt-3--api-berechtigungen-vergeben)) bzw. die eingeblendete Admin-Consent-URL an den Admin geben. |
| **Login-Popup öffnet sich nicht** | Popup-Blocker. | Popups für die Seite erlauben und erneut klicken. |
| **Leere Seite / „AppConfig is not defined"** | `config.js` wird nicht geladen (falscher Pfad / nicht mit deployt). | Sicherstellen, dass `config.js` neben `index.html` im Output liegt; Browser-Cache leeren. |
| **`Sites.Read.All` gewährt, trotzdem leere Liste** | Im Tenant existieren (für diesen User sichtbar) keine Sites, oder die delegierte Berechtigung filtert auf die User-Rechte. | Mit einem berechtigten Konto testen; in SharePoint vorhandene Sites prüfen. |
| **HTTP 403 von Graph** | Token ohne passenden Scope / fehlender Consent. | Abmelden, neu anmelden (frisches Token), Consent prüfen. |
| **App lädt nur über `http://` lokal nicht** | MSAL verlangt HTTPS außer auf `localhost`. | Lokal exakt `http://localhost:<port>` verwenden; in Azure ist HTTPS automatisch aktiv. |

---

## Aufräumen

Damit nach dem Workshop nichts liegen bleibt:

```bash
# Azure-Ressourcen löschen (Static Web App + alles in der Gruppe)
az group delete --name rg-demo-spa --yes --no-wait
```

Die **App-Registrierung** im Entra Portal separat entfernen:
**Microsoft Entra ID → App-Registrierungen → \<deine App\> → Löschen.**

---

## Sicherheitshinweise

- **Kein Secret im Repo nötig.** Eine SPA mit PKCE kommt ohne Client-Secret aus.
  Lege niemals ein Secret in `config.js` oder ins Repository.
- **Die Client-ID ist öffentlich** — das ist bei SPAs vorgesehen (sie ist im
  Browser ohnehin auslesbar). Die Redirect-URI-Allowlist verhindert, dass Tokens
  an fremde Adressen ausgeliefert werden.
- **`Sites.Read.All` ist lesend** und wirkt **delegiert**: Der angemeldete
  Benutzer sieht nur, was er in SharePoint ohnehin sehen darf.
- **Geringstmögliche Rechte:** Nur die zwei tatsächlich benötigten Berechtigungen
  vergeben — nicht „auf Vorrat" mehr anfordern.
- **Niemals Deployment-Geheimnisse veröffentlichen:** Das SWA-Deployment-Token und
  jegliche SFTP-/FTP-Zugangsdaten gehören **nicht** ins Repository (sie sind hier
  über `.gitignore` ausgeschlossen).
- Für produktive Apps zusätzlich die
  [Best Practices für App-Registrierungen](https://learn.microsoft.com/entra/identity-platform/security-best-practices-for-app-registration)
  beachten.
