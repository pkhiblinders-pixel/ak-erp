/* Ak's ERP: Microsoft 365 sign-in and SharePoint lists as the shared store.
 *
 * Needs config.js (clientId, tenantId, siteUrl) and msal-browser.min.js next to index.html.
 * Data lives in three lists on the SharePoint site, created the first time a site owner signs in:
 *   ErpData     shared data: projects, staff (without HR fields), register, check-ins, leave
 *   ErpHR       PAN, Aadhaar, bank, DOB, parents, salary. Only the site's Owners group can open it.
 *   ErpPrivate  onboarding forms and name links. Members see and edit only their own; owners see all.
 *   ErpDocs     a document library: each employee's files in a folder of their own (p<id>). Owners only.
 * Each document is one list item: Title holds its path ("reg/p4"), Payload holds JSON.
 */
(function () {
  "use strict";
  var C = window.AKERP_CONFIG || {};
  var LISTS = { data: "ErpData", hr: "ErpHR", priv: "ErpPrivate" };
  var FULL_CONTROL = 1073741829, POLL_MS = 8000;
  var bad = function (v) { return !v || /x{4}|paste|your-|<|>/i.test(String(v)); };
  var missing = ["clientId", "tenantId", "siteUrl"].filter(function (k) { return bad(C[k]); });
  var WEB = String(C.siteUrl || "").replace(/\/+$/, "");
  var ORIGIN = "";
  try { ORIGIN = new URL(WEB).origin; } catch (e) { if (missing.indexOf("siteUrl") < 0) missing.push("siteUrl"); }
  var SCOPE = ORIGIN + "/.default"; // every SharePoint permission the admin granted the app registration
  var pca = null, account = null;

  /* ---------- sign-in gate ---------- */
  var gateEl = null;
  function esc(s) { return String(s == null ? "" : s).replace(/[&<>"']/g, function (c) { return { "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]; }); }
  function gate(kind, detail) {
    document.documentElement.classList.add("erplock");
    if (!gateEl) { gateEl = document.createElement("div"); gateEl.id = "erpgate"; document.body.appendChild(gateEl); }
    var T = {
      loading: ["Signing you in", "Checking your Microsoft 365 account.", ""],
      signin: ["Sign in to Ak's ERP", "Use your work Microsoft 365 account.", '<button type="button" class="eg-btn" id="eg-signin">Sign in with Microsoft</button>'],
      setup: ["Ak's ERP isn't connected yet", (detail || ("config.js is missing: <b>" + esc(missing.join(", ")) + "</b>.")) + " Fix it on GitHub, wait a minute or two, then reload.", '<button type="button" class="eg-btn" id="eg-reload">Reload</button>'],
      denied: ["No access to the ERP site", "You're signed in as <b>" + esc(detail || "") + "</b>, but the SharePoint site refused access. Ask management to add you to the site, then reload.", '<button type="button" class="eg-btn" id="eg-reload">Reload</button><button type="button" class="eg-btn ghost" id="eg-out">Use another account</button>'],
      perm: ["One more permission needed", "You're an owner of the ERP site, but the app's sign-in is only allowed to edit list items. Setting up the ERP lists needs more. In <b>Entra ID \u203a App registrations \u203a (this app) \u203a API permissions</b>, add <b>SharePoint \u203a Delegated \u203a AllSites.FullControl</b> and choose <b>Grant admin consent</b>. Then sign out and sign in again here." + (detail ? '<br><span style="opacity:.7;font-size:13px">' + esc(detail) + '</span>' : ""), '<button type="button" class="eg-btn" id="eg-out">Sign out and sign in again</button>'],
      error: ["Couldn't connect", esc(detail || "Something went wrong reaching SharePoint.") + " Check your connection and reload.", '<button type="button" class="eg-btn" id="eg-reload">Reload</button><button type="button" class="eg-btn ghost" id="eg-out">Sign out</button>']
    }[kind];
    gateEl.innerHTML = '<div class="eg-card"><div class="eg-mark">AK</div><h1>' + T[0] + '</h1><p>' + T[1] + '</p><div class="eg-acts">' + T[2] + '</div></div>';
    var b = gateEl.querySelector("#eg-signin"); if (b) b.onclick = signIn;
    var r = gateEl.querySelector("#eg-reload"); if (r) r.onclick = function () { location.reload(); };
    var o = gateEl.querySelector("#eg-out"); if (o) o.onclick = signOut;
  }
  // Read config.js straight from the web and say exactly what is wrong with it
  async function probeConfig() {
    var msg;
    try {
      var r = await fetch("config.js?t=" + Date.now(), { cache: "no-store" });
      if (r.status === 404) msg = "There is no <b>config.js</b> next to index.html on GitHub. Upload config.js to the same folder as index.html.";
      else if (!r.ok) msg = "config.js could not be read (" + r.status + ").";
      else {
        var txt = await r.text(), syntax = "";
        try { new Function(txt); } catch (e) { syntax = e.message; }
        var val = function (k) { var m = txt.match(new RegExp(k + "\\s*:\\s*[\"']([^\"']*)[\"']", "i")); return m ? m[1].trim() : ""; };
        var got = { clientId: val("clientId"), tenantId: val("tenantId"), siteUrl: val("siteUrl") };
        var empty = Object.keys(got).filter(function (k) { return bad(got[k]); });
        if (syntax) msg = "config.js has a typo: <b>" + esc(syntax) + "</b>. Check that each value is in \"quotes\" and each line ends with a comma except the last.";
        else if (!/AKERP_CONFIG/.test(txt)) msg = "config.js on GitHub isn't the Ak's ERP one (it doesn't contain <b>window.AKERP_CONFIG</b>). It may be AK Planner's. Use the template from config.example.js.";
        else if (empty.length) msg = "config.js on GitHub still has the example text in: <b>" + esc(empty.join(", ")) + "</b>. It was probably replaced by the blank copy from the zip. Fill those in again and commit.";
        else msg = "config.js on GitHub is filled in correctly (site " + esc(got.siteUrl) + "), but this browser is still using an old copy. Wait a minute, then reload. If it persists, clear this site's data in the browser.";
      }
    } catch (e) { msg = "config.js could not be downloaded (" + esc(e.message || e) + ")."; }
    if (gateEl) gate("setup", msg);
  }
  function ungate() { document.documentElement.classList.remove("erplock"); if (gateEl) { gateEl.remove(); gateEl = null; } }
  function signIn() { pca.loginRedirect({ scopes: [SCOPE], prompt: "select_account" }); }
  function signOut() { if (pca) pca.logoutRedirect({ account: account || undefined }); else location.reload(); }
  window.AKERP_SIGNOUT = signOut;

  var signedIn = (async function () {
    if (missing.length) { gate("setup"); probeConfig(); return new Promise(function () {}); }
    if (!window.msal) { gate("error", "The sign-in library (msal-browser.min.js) did not load."); return new Promise(function () {}); }
    gate("loading");
    pca = new msal.PublicClientApplication({
      auth: { clientId: C.clientId, authority: "https://login.microsoftonline.com/" + C.tenantId, redirectUri: location.origin + location.pathname, navigateToLoginRequestUrl: false },
      cache: { cacheLocation: "localStorage" }
    });
    await pca.initialize();
    var res = null;
    try { res = await pca.handleRedirectPromise(); } catch (e) { gate("error", e.message); return new Promise(function () {}); }
    account = (res && res.account) || pca.getActiveAccount() || pca.getAllAccounts()[0] || null;
    if (!account) { gate("signin"); return new Promise(function () {}); }
    pca.setActiveAccount(account);
    return true;
  })();

  async function token() {
    try { return (await pca.acquireTokenSilent({ scopes: [SCOPE], account: account })).accessToken; }
    catch (e) {
      if (window.msal && e instanceof msal.InteractionRequiredAuthError) { await pca.acquireTokenRedirect({ scopes: [SCOPE], account: account }); }
      throw e;
    }
  }
  async function call(method, url, headers, body) {
    var h = Object.assign({ Authorization: "Bearer " + (await token()) }, headers || {});
    return fetch(url, { method: method, headers: h, body: body, credentials: "omit" });
  }
  function get(u) { return call("GET", u, { Accept: "application/json;odata=nometadata" }); }
  function post(u, body, extra) {
    return call("POST", u, Object.assign({ Accept: "application/json;odata=verbose", "Content-Type": "application/json;odata=verbose" }, extra || {}), body === undefined ? undefined : JSON.stringify(body));
  }
  function lurl(list, rest) { return WEB + "/_api/web/lists/getbytitle('" + list + "')" + (rest || ""); }
  function listFor(path) { var c = path.split("/")[0]; return c === "hr" ? LISTS.hr : (c === "ob" || c === "link") ? LISTS.priv : LISTS.data; }

  /* ---------- the store ---------- */
  var S = { cache: {}, listeners: [], loaded: {}, missing: {}, lastWrite: {}, types: {}, isAdmin: false, isOwner: false, userId: null, email: null };

  var connected = signedIn.then(async function () {
    var r = await get(WEB + "/_api/web/currentuser?$select=Id,Email,UserPrincipalName,IsSiteAdmin");
    if (r.status === 401 || r.status === 403 || r.status === 404) { gate("denied", account.username); return new Promise(function () {}); }
    if (!r.ok) { gate("error", "SharePoint answered " + r.status + "."); return new Promise(function () {}); }
    var me = await r.json();
    S.userId = "u" + me.Id;
    S.email = String(me.Email || me.UserPrincipalName || account.username || "").toLowerCase();
    var p = await get(WEB + "/_api/web/effectivebasepermissions");
    var low = 0;
    if (p.ok) { var pj = await p.json(); low = Number(pj.Low) >>> 0; }
    // Who counts as management: a site owner, a site collection admin, or someone listed in config.js admins.
    // (effectivebasepermissions alone isn't enough: it is limited by what the app's sign-in may do.)
    var inOwners = false;
    try {
      var og = await get(WEB + "/_api/web/associatedownergroup?$select=Id");
      var ug = await get(WEB + "/_api/web/currentuser/groups?$select=Id");
      if (og.ok && ug.ok) { var oid = (await og.json()).Id; inOwners = ((await ug.json()).value || []).some(function (x) { return x.Id === oid; }); }
    } catch (e) {}
    var listed = (C.admins || []).map(function (x) { return String(x).trim().toLowerCase(); }).indexOf(S.email) > -1;
    S.isAdmin = !!me.IsSiteAdmin || !!(low & 2048) || inOwners || listed;
    S.isOwner = S.isAdmin;
    try { await provision(); }
    catch (e) { if (e && e.perm) { gate("perm", e.message); return new Promise(function () {}); } throw e; }
    await pollOnce();
    ungate();
    setInterval(function () { if (document.visibilityState === "visible") pollOnce(); }, POLL_MS);
    document.addEventListener("visibilitychange", function () { if (document.visibilityState === "visible") pollOnce(); });
    return true;
  }).catch(function (e) { gate("error", e && e.message); return new Promise(function () {}); });

  async function provision() {
    var all = [LISTS.data, LISTS.hr, LISTS.priv];
    for (var i = 0; i < all.length; i++) {
      var list = all[i];
      var r = await get(lurl(list, "?$select=Id,ListItemEntityTypeFullName,HasUniqueRoleAssignments"));
      if (r.ok) {
        var info = await r.json();
        S.types[list] = info.ListItemEntityTypeFullName;
        if (list === LISTS.hr && S.isAdmin && info.HasUniqueRoleAssignments === false) await lockHR(false);
        continue;
      }
      if (!S.isAdmin) { S.missing[list] = true; continue; }
      var c = await post(WEB + "/_api/web/lists", { __metadata: { type: "SP.List" }, Title: list, BaseTemplate: 100, NoCrawl: true, Description: "Ak's ERP data. Managed by the Ak's ERP app; do not edit by hand." });
      if (!c.ok) { var pe = new Error("SharePoint refused to create the " + list + " list (" + c.status + ")."); pe.perm = c.status === 401 || c.status === 403; throw pe; }
      await post(lurl(list, "/fields/createfieldasxml"), { parameters: { __metadata: { type: "SP.XmlSchemaFieldCreationInformation" }, SchemaXml: '<Field Type="Note" Name="Payload" StaticName="Payload" DisplayName="Payload" NumLines="6" RichText="FALSE" />' } });
      if (list === LISTS.priv) await post(lurl(list), { __metadata: { type: "SP.List" }, ReadSecurity: 2, WriteSecurity: 2 }, { "X-HTTP-Method": "MERGE", "IF-MATCH": "*" });
      if (list === LISTS.hr) await lockHR(true);
      var t = await get(lurl(list, "?$select=ListItemEntityTypeFullName"));
      if (t.ok) S.types[list] = (await t.json()).ListItemEntityTypeFullName;
    }
  }

  // HR details must never sit in a list that members can read: give it its own permissions (owners only)
  async function lockHR(isNew, listName) {
    var L = listName || LISTS.hr;
    var b = await post(lurl(L, "/breakroleinheritance(copyRoleAssignments=false,clearSubscopes=true)"));
    if (!b.ok) {
      if (isNew) await post(lurl(L), undefined, { "X-HTTP-Method": "DELETE", "IF-MATCH": "*" }).catch(function () {});
      var e = new Error("Couldn't lock the " + L + " list to owners (" + b.status + ")."); e.perm = true; throw e;
    }
    var g = await get(WEB + "/_api/web/associatedownergroup?$select=Id");
    if (g.ok) { var gid = (await g.json()).Id; await post(lurl(L, "/roleassignments/addroleassignment(principalid=" + gid + ",roledefid=" + FULL_CONTROL + ")")); }
  }

  /* ---------- employee documents: a document library, one folder per employee, owners only ---------- */
  var DOCLIB = "ErpDocs", docRoot = null;
  function q(s) { return encodeURIComponent(String(s).replace(/'/g, "''")); }
  function cleanName(n) { return String(n || "file").replace(/["*:<>?\/|#%~&{}]/g, " ").replace(/\s+/g, " ").replace(/^[\s.]+|[\s.]+$/g, "").slice(0, 120) || "file"; }
  async function ensureLib() {
    await connected;
    if (docRoot) return docRoot;
    if (!S.isAdmin) { var x = new Error("Only site owners can open employee documents."); x.code = "denied"; throw x; }
    var r = await get(lurl(DOCLIB, "?$select=Id,HasUniqueRoleAssignments&$expand=RootFolder"));
    if (r.status === 404) {
      var c = await post(WEB + "/_api/web/lists", { __metadata: { type: "SP.List" }, Title: DOCLIB, BaseTemplate: 101, NoCrawl: true, Description: "Ak's ERP employee documents. Managed by the Ak's ERP app." });
      if (!c.ok) { var e = new Error("SharePoint refused to create the " + DOCLIB + " library (" + c.status + ")."); e.code = "denied"; throw e; }
      await lockHR(true, DOCLIB);
      r = await get(lurl(DOCLIB, "?$select=Id,HasUniqueRoleAssignments&$expand=RootFolder"));
    }
    if (!r.ok) throw new Error("Couldn't open the documents library (" + r.status + ").");
    var j = await r.json();
    if (j.HasUniqueRoleAssignments === false) await lockHR(false, DOCLIB);
    docRoot = (j.RootFolder && j.RootFolder.ServerRelativeUrl) || "";
    return docRoot;
  }
  function folderOf(pid) { return docRoot + "/p" + String(pid).replace(/[^\w-]/g, ""); }
  async function listDocs(pid) {
    await ensureLib();
    var r = await get(WEB + "/_api/web/GetFolderByServerRelativePath(decodedurl='" + q(folderOf(pid)) + "')/Files?$select=Name,ServerRelativeUrl,Length,TimeCreated,TimeLastModified,Author/Title&$expand=Author");
    if (r.status === 404) return [];
    if (!r.ok) throw new Error("Couldn't list documents (" + r.status + ").");
    var j = await r.json();
    return (j.value || []).map(function (f) { return { name: f.Name, path: f.ServerRelativeUrl, size: +f.Length || 0, created: f.TimeCreated, modified: f.TimeLastModified, by: f.Author && f.Author.Title || "" }; })
      .sort(function (a, b) { return String(b.created).localeCompare(String(a.created)); });
  }
  async function uploadDoc(pid, file, label) {
    await ensureLib();
    var folder = folderOf(pid);
    await post(WEB + "/_api/web/folders/AddUsingPath(decodedurl='" + q(folder) + "',overwrite=false)").catch(function () {});
    var base = cleanName(file.name), dot = base.lastIndexOf("."), stem = dot > 0 ? base.slice(0, dot) : base, ext = dot > 0 ? base.slice(dot) : "";
    if (label) stem = cleanName(label) + " - " + stem;
    var buf = await file.arrayBuffer();
    for (var n = 1; n < 50; n++) {
      var name = stem + (n > 1 ? " (" + n + ")" : "") + ext;
      var r = await call("POST", WEB + "/_api/web/GetFolderByServerRelativePath(decodedurl='" + q(folder) + "')/Files/AddUsingPath(decodedurl='" + q(name) + "',overwrite=false)", { Accept: "application/json;odata=nometadata" }, buf);
      if (r.ok) return name;
      var t = ""; try { t = await r.text(); } catch (e) {}
      if (!(r.status === 400 || r.status === 409 || r.status === 500) || !/exist/i.test(t)) throw new Error("Upload failed (" + r.status + ").");
    }
    throw new Error("Too many files with that name.");
  }
  async function fetchDoc(path) {
    var r = await get(WEB + "/_api/web/GetFileByServerRelativePath(decodedurl='" + q(path) + "')/$value");
    if (!r.ok) throw new Error("Couldn't open the file (" + r.status + ").");
    return r.blob();
  }
  async function removeDoc(path) {
    var r = await post(WEB + "/_api/web/GetFileByServerRelativePath(decodedurl='" + q(path) + "')/recycle()");
    if (!r.ok) throw new Error("Couldn't delete the file (" + r.status + ").");
  }
  window.AKERP_FILES = { list: listDocs, upload: uploadDoc, fetch: fetchDoc, remove: removeDoc, webUrl: function (path) { return ORIGIN + path; } };

  async function readList(list) {
    if (S.missing[list]) { S.loaded[list] = true; return; }
    var started = Date.now(), items = [], next = lurl(list, "/items?$select=Id,Title,Payload,Modified&$top=4999");
    while (next) {
      var r = await get(next);
      if (!r.ok) { if (r.status === 401 || r.status === 403 || r.status === 404) break; throw new Error("Read failed (" + r.status + ")"); }
      var j = await r.json();
      items = items.concat(j.value || []);
      next = j["odata.nextLink"] || j["@odata.nextLink"] || null;
    }
    var fresh = {};
    items.forEach(function (it) {
      if (!it.Title || !it.Payload) return;
      var body; try { body = JSON.parse(it.Payload); } catch (e) { return; }
      var prev = fresh[it.Title];
      if (!prev || prev.mod < it.Modified) fresh[it.Title] = { id: it.Id, body: body, mod: it.Modified };
    });
    Object.keys(S.cache).forEach(function (p) { if (listFor(p) === list && !fresh[p] && !((S.lastWrite[p] || 0) > started)) delete S.cache[p]; });
    Object.keys(fresh).forEach(function (p) { if ((S.lastWrite[p] || 0) > started) return; S.cache[p] = fresh[p]; });
    S.loaded[list] = true;
  }

  function deliver(col) {
    S.listeners.forEach(function (l) {
      if (col && l.col !== col) return;
      if (!S.loaded[listFor(l.col + "/x")]) return;
      var docs = Object.keys(S.cache).filter(function (p) { return p.indexOf(l.col + "/") === 0; }).map(function (p) {
        var body = S.cache[p].body;
        return { id: p.slice(l.col.length + 1), exists: true, data: function () { return body; }, metadata: { fromCache: false, hasPendingWrites: false } };
      });
      try { l.next({ docs: docs, size: docs.length, empty: !docs.length, metadata: { fromCache: false, hasPendingWrites: false }, docChanges: function () { return []; } }); }
      catch (e) { console.error(e); }
    });
  }

  var polling = false;
  async function pollOnce() {
    if (polling) return; polling = true;
    try {
      var lists = [LISTS.data, LISTS.priv].concat(S.isAdmin ? [LISTS.hr] : []);
      for (var i = 0; i < lists.length; i++) await readList(lists[i]);
      deliver();
    } catch (e) {
      S.listeners.forEach(function (l) { if (l.err) l.err({ code: "unavailable", message: String(e) }); });
    } finally { polling = false; }
  }

  async function write(path, body) {
    var list = listFor(path), prev = S.cache[path], type = S.types[list], r;
    S.lastWrite[path] = Date.now() + 60000;
    if (body) S.cache[path] = { id: prev ? prev.id : 0, body: body, mod: new Date().toISOString() }; else delete S.cache[path];
    deliver(path.split("/")[0]);
    try {
      if (body && prev && prev.id) {
        r = await post(lurl(list, "/items(" + prev.id + ")"), { __metadata: { type: type }, Payload: JSON.stringify(body) }, { "X-HTTP-Method": "MERGE", "IF-MATCH": "*" });
        if (r.status === 404) {
          r = await post(lurl(list, "/items"), { __metadata: { type: type }, Title: path, Payload: JSON.stringify(body) });
          if (r.ok && S.cache[path]) S.cache[path].id = (await r.json()).d.Id;
        }
      } else if (body) {
        r = await post(lurl(list, "/items"), { __metadata: { type: type }, Title: path, Payload: JSON.stringify(body) });
        if (r.ok && S.cache[path]) S.cache[path].id = (await r.json()).d.Id;
      } else if (prev && prev.id) {
        r = await post(lurl(list, "/items(" + prev.id + ")"), undefined, { "X-HTTP-Method": "DELETE", "IF-MATCH": "*" });
        if (r.status === 404) r = { ok: true };
      } else { S.lastWrite[path] = Date.now(); return; }
      S.lastWrite[path] = Date.now();
      if (!r.ok) {
        if (prev) S.cache[path] = prev; else delete S.cache[path];
        deliver(path.split("/")[0]);
        var err = new Error("SharePoint said " + r.status);
        err.code = (r.status === 401 || r.status === 403) ? "invalid_argument" : "unavailable";
        throw err;
      }
    } catch (e) { S.lastWrite[path] = Date.now(); throw e; }
  }

  /* ---------- the surface the page uses (same shape as the Claude page's store) ---------- */
  var db = {
    collection: function (col) {
      return {
        onSnapshot: function (next, err) {
          var l = { col: col, next: next, err: err };
          S.listeners.push(l);
          setTimeout(function () { deliver(col); }, 0);
          return function () { S.listeners = S.listeners.filter(function (x) { return x !== l; }); };
        }
      };
    },
    doc: function (path) { return { set: function (b) { return write(path, b); }, delete: function () { return write(path, null); } }; }
  };
  var user = {
    canEdit: async function () { return S.isAdmin; },
    isOwner: async function () { return S.isOwner; },
    id: async function () { return S.userId; },
    email: async function () { return S.email; }
  };
  window.claude = { use: async function (n) { await connected; return n === "db" ? db : n === "user" ? user : null; } };
})();
