/* GCSWA Metro Site Compliance – website runtime.
   Signs people in with their GCSWA Microsoft 365 account (MSAL) and reads
   compliance data from SharePoint lists through Microsoft Graph. It provides
   the same window.claude interface the dashboard was written against, so the
   dashboard code itself is unchanged.

   This is a READ-ONLY runtime — no write operations, no Outlook drafts. */
(function () {
  "use strict";
  var C = window.GCS_CONFIG;
  var SCOPES = ["User.Read", "Sites.Read.All"];
  var GRAPH = "https://graph.microsoft.com/v1.0";
  var POLL_MS = 15000;

  /* ---------- sign-in ---------- */
  var app = new msal.PublicClientApplication({
    auth: { clientId: C.clientId, authority: "https://login.microsoftonline.com/" + C.tenantId, redirectUri: location.origin + location.pathname.replace(/index\.html$/, "") },
    cache: { cacheLocation: "localStorage" }
  });
  var account = null;
  function overlay(msg, err) {
    var o = document.getElementById("gcsAuth");
    if (!o) {
      o = document.createElement("div"); o.id = "gcsAuth";
      o.style.cssText = "position:fixed;inset:0;z-index:9999;display:flex;align-items:center;justify-content:center;background:rgba(35,31,32,.86);color:#fff;font:600 16px/1.5 Roboto,Arial,sans-serif;text-align:center;padding:24px";
      (document.body || document.documentElement).appendChild(o);
    }
    o.innerHTML = '<div style="max-width:440px"><div style="font-size:20px;font-weight:800;margin-bottom:8px">GCSWA Metro Site Compliance</div><div>' + msg + '</div>' +
      (err ? '<button id="gcsRetry" style="margin-top:16px;padding:10px 18px;border:0;border-radius:8px;background:#ED1C25;color:#fff;font:inherit;cursor:pointer">Sign in again</button>' : "") + "</div>";
    if (err) document.getElementById("gcsRetry").onclick = function () { app.loginRedirect({ scopes: SCOPES, prompt: "select_account" }); };
  }
  function hideOverlay() { var o = document.getElementById("gcsAuth"); if (o) o.remove(); }

  var ready = app.initialize()
    .then(function () { return app.handleRedirectPromise(); })
    .then(function (res) {
      account = (res && res.account) || app.getActiveAccount() || app.getAllAccounts()[0] || null;
      if (!account) { overlay("Signing you in with your GCSWA Microsoft account…"); return app.loginRedirect({ scopes: SCOPES }).then(function () { return new Promise(function () {}); }); }
      app.setActiveAccount(account);
      return resolveSite();
    })
    .then(function () { hideOverlay(); })
    .catch(function (e) {
      console.error(e);
      var m = String((e && (e.errorMessage || e.message)) || e);
      if (/AADSTS65001|consent/i.test(m)) overlay("Your Microsoft account needs approval to use this dashboard. Ask IT to grant admin consent for "GCSWA Metro Site Compliance", then try again.", true);
      else if (/403|accessDenied|invalid_argument/i.test(m)) overlay("You're signed in, but you don't have access to the Training & Compliance SharePoint site yet. Ask Chey to add you as a member.", true);
      else overlay("Couldn't sign you in or reach SharePoint. Check your connection and try again.", true);
      throw e;
    });

  function token() {
    return app.acquireTokenSilent({ scopes: SCOPES, account: account }).then(function (r) { return r.accessToken; })
      .catch(function (e) { if (e instanceof msal.InteractionRequiredAuthError) return app.acquireTokenRedirect({ scopes: SCOPES }); throw e; });
  }
  function graph(method, path, body) {
    return token().then(function (t) {
      return fetch(path.indexOf("http") === 0 ? path : GRAPH + path, {
        method: method,
        headers: { Authorization: "Bearer " + t, "Content-Type": "application/json", Prefer: "HonorNonIndexedQueriesWarningMayFailRandomly" },
        body: body ? JSON.stringify(body) : undefined
      });
    }).then(function (r) {
      if (r.status === 429 || r.status >= 500) throw { code: "unavailable", status: r.status };
      if (r.status === 401 || r.status === 403) throw { code: "invalid_argument", status: r.status };
      if (r.status === 404) throw { code: "not_found", status: 404 };
      if (!r.ok) return r.text().then(function (t) { throw { code: "unknown", status: r.status, detail: t }; });
      return r.status === 204 ? null : r.json();
    });
  }

  /* ---------- SharePoint lists (read-only) ---------- */
  var siteId = null, LISTS = {};
  var DATA_COL = { _config: "Data" };
  function resolveSite() {
    if (!C.siteHost || !C.sitePath) return Promise.resolve();
    return graph("GET", "/sites/" + C.siteHost + ":" + C.sitePath + "?$select=id").then(function (s) {
      siteId = s.id;
      if (!C.lists || Object.keys(C.lists).length === 0) return;
      return graph("GET", "/sites/" + siteId + "/lists?$select=id,displayName&$top=500");
    }).then(function (r) {
      if (!r) return;
      var byName = {}; r.value.forEach(function (l) { byName[l.displayName] = l.id; });
      Object.keys(C.lists).forEach(function (k) {
        if (!byName[C.lists[k]]) { console.warn("SharePoint list not found: " + C.lists[k]); return; }
        LISTS[k] = byName[C.lists[k]];
      });
    });
  }
  function listKey(coll) { return coll !== "_config" && C.lists && C.lists[coll] ? coll : "_config"; }

  var cache = {};
  function bucket(k) { return cache[k] || (cache[k] = { loaded: false, byPath: {}, loading: null }); }
  function parse(item, k) {
    var f = item.fields || {}, col = DATA_COL[k] || "Data", raw = f[col];
    if (!raw) return null;
    try { var d = JSON.parse(raw); } catch (e) { return null; }
    var path = d.__path; if (!path) return null; delete d.__path;
    return { path: path, itemId: item.id, data: d };
  }
  function loadList(k) {
    var b = bucket(k);
    if (b.loading) return b.loading;
    if (!LISTS[k]) { b.loaded = true; return Promise.resolve(); }
    var next = {};
    function page(u) {
      return graph("GET", u).then(function (r) {
        r.value.forEach(function (it) { var p = parse(it, k); if (p) next[p.path] = { itemId: p.itemId, data: p.data }; });
        if (r["@odata.nextLink"]) return page(r["@odata.nextLink"]);
      });
    }
    var col = DATA_COL[k] || "Data";
    b.loading = ready.then(function () { return page("/sites/" + siteId + "/lists/" + LISTS[k] + "/items?$expand=fields($select=Title," + col + ")&$top=999"); }).then(function () {
      var changed = !b.loaded || JSON.stringify(b.byPath) !== JSON.stringify(next);
      b.byPath = next; b.loaded = true; b.loading = null;
      if (changed) notify(k);
    }, function (e) { b.loading = null; notifyErr(k, e); throw e; });
    return b.loading;
  }

  /* ---------- subscriptions ---------- */
  var collSubs = [], docSubs = [];
  function collDocs(coll) {
    var k = listKey(coll), pre = coll + "/", by = bucket(k).byPath;
    return Object.keys(by).filter(function (p) { return p.indexOf(pre) === 0 && p.split("/").length === 2; }).map(function (p) {
      var d = by[p].data; return { id: p.split("/")[1], data: function () { return JSON.parse(JSON.stringify(d)); } };
    });
  }
  function notify(k) {
    collSubs.forEach(function (s) { if (listKey(s.coll) === k) s.f({ docs: collDocs(s.coll), metadata: { fromCache: false } }); });
    docSubs.forEach(function (s) { if (listKey(s.path.split("/")[0]) === k) { var e = bucket(k).byPath[s.path]; s.f({ exists: !!e, data: function () { return e ? JSON.parse(JSON.stringify(e.data)) : undefined; } }); } });
  }
  function notifyErr(k, e) {
    collSubs.concat(docSubs).forEach(function (s) { var c = s.coll || s.path.split("/")[0]; if (listKey(c) === k && s.err) s.err(e); });
  }
  function watched() {
    var ks = {}; collSubs.forEach(function (s) { ks[listKey(s.coll)] = 1; }); docSubs.forEach(function (s) { ks[listKey(s.path.split("/")[0])] = 1; }); return Object.keys(ks);
  }
  function pollAll() { if (document.hidden) return; watched().forEach(function (k) { loadList(k).catch(function () {}); }); }
  setInterval(pollAll, POLL_MS);
  document.addEventListener("visibilitychange", function () { if (!document.hidden) pollAll(); });
  window.addEventListener("focus", pollAll);

  /* ---------- db API (read-only) ---------- */
  function doc(path) {
    var coll = path.split("/")[0], k = listKey(coll);
    return {
      get: function () { return loadList(k).then(function () { var e = bucket(k).byPath[path]; return { exists: !!e, data: function () { return e ? JSON.parse(JSON.stringify(e.data)) : undefined; } }; }); },
      onSnapshot: function (f, err) {
        var s = { path: path, f: f, err: err }; docSubs.push(s);
        var b = bucket(k);
        if (b.loaded) setTimeout(function () { var e = b.byPath[path]; f({ exists: !!e, data: function () { return e ? JSON.parse(JSON.stringify(e.data)) : undefined; } }); }, 0);
        else loadList(k).catch(function () {});
        return function () { docSubs.splice(docSubs.indexOf(s), 1); };
      }
    };
  }
  var db = {
    doc: doc,
    collection: function (name) {
      return {
        doc: function (id) { return doc(name + "/" + id); },
        onSnapshot: function (f, err) {
          var s = { coll: name, f: f, err: err }; collSubs.push(s);
          var k = listKey(name), b = bucket(k);
          if (b.loaded) setTimeout(function () { f({ docs: collDocs(name), metadata: { fromCache: false } }); }, 0);
          else loadList(k).catch(function () {});
          return function () { collSubs.splice(collSubs.indexOf(s), 1); };
        }
      };
    }
  };

  /* ---------- user ---------- */
  var EDITORS = (C.editors || []).map(function (e) { return e.toLowerCase(); });
  var user = {
    id: function () { return account ? account.localAccountId || account.homeAccountId : null; },
    me: function () { return Promise.resolve(account ? { name: account.name || "", email: (account.username || "").toLowerCase() } : null); },
    can: function () { return true; },
    canEdit: function () { return !!account && EDITORS.indexOf((account.username || "").toLowerCase()) >= 0; }
  };

  window.claude = {
    use: function (name) {
      if (name === "db") return ready.then(function () { return db; });
      if (name === "user") return ready.then(function () { return user; });
      return Promise.resolve(null);
    }
  };
  window.gcsSignOut = function () { app.logoutRedirect({ account: account }); };
})();
