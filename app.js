// SharePoint Sites Demo · glubrecht.net
// MSAL-Browser 3.x · OAuth2 Auth-Code-Flow + PKCE · Multi-Tenant SPA

const { AppConfig } = window;

// --- UI-Elemente ------------------------------------------------------------
const signInBtn        = document.getElementById("signin");
const signOutBtn       = document.getElementById("signout");
const userInfoEl       = document.getElementById("user-info");
const userNameEl       = document.getElementById("user-name");
const userUpnEl        = document.getElementById("user-upn");
const userTenantEl     = document.getElementById("user-tenant");
const sitesSection     = document.getElementById("sites");
const loadSitesBtn     = document.getElementById("load-sites");
const sitesStatusEl    = document.getElementById("sites-status");
const sitesTableEl     = document.getElementById("sites-table");
const sitesListEl      = document.getElementById("sites-list");
const adminConsentBox  = document.getElementById("admin-consent-help");
const adminConsentUrl  = document.getElementById("admin-consent-url");
const logEl            = document.getElementById("log-output");

const SCOPES_LOGIN = ["User.Read"];
const SCOPES_SITES = ["Sites.Read.All"];

// --- Helpers ----------------------------------------------------------------
function log(msg) {
  const ts = new Date().toISOString().slice(11, 19);
  logEl.textContent += `[${ts}] ${msg}\n`;
  logEl.scrollTop = logEl.scrollHeight;
}

function buildAdminConsentUrl(tenantId) {
  const params = new URLSearchParams({
    client_id: AppConfig.clientId,
    redirect_uri: AppConfig.redirectUri,
  });
  return `https://login.microsoftonline.com/${tenantId}/adminconsent?${params}`;
}

// --- MSAL-Setup -------------------------------------------------------------
const msalConfig = {
  auth: {
    clientId: AppConfig.clientId,
    authority: AppConfig.authority,
    redirectUri: AppConfig.redirectUri,
    navigateToLoginRequestUrl: false,
  },
  cache: {
    cacheLocation: "sessionStorage",
  },
};

const pca = new msal.PublicClientApplication(msalConfig);

async function initialize() {
  await pca.initialize();

  // Redirect-Flow-Resultat einsammeln (wir nutzen Popup, aber sicher ist sicher).
  try {
    const result = await pca.handleRedirectPromise();
    if (result?.account) {
      pca.setActiveAccount(result.account);
      log(`Login (Redirect) erfolgreich: ${result.account.username}`);
    }
  } catch (err) {
    log(`handleRedirectPromise: ${err.message}`);
  }

  // Active-Account aus dem Cache, falls vorhanden.
  const existing = pca.getAllAccounts()[0];
  if (existing) {
    pca.setActiveAccount(existing);
    log(`Bestehende Session gefunden: ${existing.username}`);
  }

  updateUi();
}

function updateUi() {
  const account = pca.getActiveAccount();
  if (!account) {
    signInBtn.hidden = false;
    signOutBtn.hidden = true;
    userInfoEl.hidden = true;
    sitesSection.hidden = true;
    return;
  }
  signInBtn.hidden = true;
  signOutBtn.hidden = false;
  userInfoEl.hidden = false;
  sitesSection.hidden = false;
  userNameEl.textContent   = account.name ?? "(no name)";
  userUpnEl.textContent    = account.username ?? "";
  userTenantEl.textContent = account.tenantId ?? "";
}

// --- Sign-in / Sign-out -----------------------------------------------------
signInBtn.addEventListener("click", async () => {
  try {
    log("Sign-in (Popup) gestartet …");
    const result = await pca.loginPopup({ scopes: SCOPES_LOGIN });
    pca.setActiveAccount(result.account);
    log(`Eingeloggt als ${result.account.username} (Tenant ${result.account.tenantId})`);
    updateUi();
  } catch (err) {
    log(`Sign-in fehlgeschlagen: ${err.errorCode ?? ""} ${err.message}`);
  }
});

signOutBtn.addEventListener("click", async () => {
  const account = pca.getActiveAccount();
  try {
    await pca.logoutPopup({ account, mainWindowRedirectUri: AppConfig.redirectUri });
  } catch (err) {
    log(`Sign-out: ${err.message}`);
  }
  log("Ausgeloggt.");
  updateUi();
});

// --- Token-Acquire (silent first, popup on fallback) ------------------------
async function acquireToken(scopes) {
  const account = pca.getActiveAccount();
  if (!account) throw new Error("Kein aktiver Account.");
  try {
    const result = await pca.acquireTokenSilent({ scopes, account });
    return result.accessToken;
  } catch (err) {
    log(`Silent Token (${err.errorCode ?? "unknown"}) → Popup-Fallback`);
    const result = await pca.acquireTokenPopup({ scopes, account });
    return result.accessToken;
  }
}

// --- Graph-Call: Sitecollections --------------------------------------------
loadSitesBtn.addEventListener("click", async () => {
  sitesListEl.innerHTML = "";
  sitesTableEl.hidden = true;
  sitesStatusEl.textContent = "";
  adminConsentBox.hidden = true;

  try {
    log("Token für Sites.Read.All anfordern …");
    const token = await acquireToken(SCOPES_SITES);
    log("Token erhalten. → GET /v1.0/sites?search=*");

    const resp = await fetch("https://graph.microsoft.com/v1.0/sites?search=*", {
      headers: { Authorization: `Bearer ${token}` },
    });

    if (!resp.ok) {
      const body = await resp.text();
      throw new Error(`HTTP ${resp.status}: ${body}`);
    }

    const data = await resp.json();
    const sites = data.value ?? [];
    sitesStatusEl.textContent = `${sites.length} Sitecollections gefunden.`;
    log(`Graph-Antwort: ${sites.length} Sites.`);

    for (const site of sites) {
      const tr = document.createElement("tr");
      const name = site.displayName ?? site.name ?? "(no name)";

      const titleTd = document.createElement("td");
      titleTd.className = "site-title";
      titleTd.textContent = name;

      const urlTd = document.createElement("td");
      const link = document.createElement("a");
      link.href = site.webUrl;
      link.target = "_blank";
      link.rel = "noopener";
      link.textContent = site.webUrl;
      urlTd.appendChild(link);

      tr.append(titleTd, urlTd);
      sitesListEl.appendChild(tr);
    }
    sitesTableEl.hidden = sites.length === 0;
  } catch (err) {
    const msg = err.message ?? String(err);
    sitesStatusEl.textContent = `Fehler: ${msg}`;
    log(`Sites-Load fehlgeschlagen: ${msg}`);

    // Häufige Codes, die auf fehlenden Admin-Consent hindeuten.
    if (/AADSTS65001|AADSTS90008|admin.?consent/i.test(msg)) {
      const account = pca.getActiveAccount();
      if (account?.tenantId) {
        adminConsentUrl.textContent = buildAdminConsentUrl(account.tenantId);
        adminConsentBox.hidden = false;
      }
    }
  }
});

initialize().catch((err) => log(`Initialisierungs-Fehler: ${err.message}`));
