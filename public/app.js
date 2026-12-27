/* Todo app client: groups (OneNote pages), checkboxes, typed and handwritten to-dos,
   and an offline queue so ticks and new to-dos made without a connection go out later. */
(function () {
  "use strict";
  var $ = function (id) { return document.getElementById(id); };
  var LS = window.localStorage;
  var S = { state: null, pageId: null, page: null, items: [], syncing: false, outbox: load("outbox", []) };

  function load(k, d) { try { var v = LS.getItem(k); return v ? JSON.parse(v) : d; } catch (e) { return d; } }
  function save(k, v) { try { LS.setItem(k, JSON.stringify(v)); } catch (e) {} }
  function uuid() { return crypto.randomUUID ? crypto.randomUUID() : "10000000-1000-4000-8000-100000000000".replace(/[018]/g, function (c) { return (c ^ crypto.getRandomValues(new Uint8Array(1))[0] & 15 >> c / 4).toString(16); }); }
  function el(tag, cls, text) { var e = document.createElement(tag); if (cls) e.className = cls; if (text != null) e.textContent = text; return e; }
  function svg(path) { var s = document.createElementNS("http://www.w3.org/2000/svg", "svg"); s.setAttribute("viewBox", "0 0 24 24"); s.setAttribute("aria-hidden", "true"); s.innerHTML = path; return s; }
  function toast(msg) { var t = $("toast"); t.textContent = msg; t.hidden = false; clearTimeout(toast._t); toast._t = setTimeout(function () { t.hidden = true; }, 3500); }
  function ago(iso) {
    if (!iso) return "never";
    var s = Math.max(0, (Date.now() - Date.parse(iso)) / 1000);
    if (s < 60) return "just now";
    if (s < 3600) return Math.round(s / 60) + " min ago";
    if (s < 86400) return Math.round(s / 3600) + " h ago";
    return new Date(iso).toLocaleDateString();
  }

  // Microsoft returns to /. The sign-in tab must not run a second copy of
  // the offline queue while the first tab still owns the user's draft.
  if (location.hash === "#/sign-back-in") {
    sessionStorage.setItem("todo-login-tab", "1");
    location.replace("/auth/login");
    return;
  }
  var loginTab = window.sessionStorage && sessionStorage.getItem("todo-login-tab");
  if (loginTab) sessionStorage.removeItem("todo-login-tab");

  function connection(problem) {
    $("connection").hidden = !problem;
    $("connectionText").textContent = problem || "";
  }

  var expiry = 0;
  function signedOut() {
    expiry++;
    if (!S.signedOut) {
      S.signedOut = true;
      // Commit an inline edit to the local queue before hiding private data.
      if (document.activeElement?.isContentEditable) document.activeElement.blur();
      if ($("inkSheet").open) { S.wasWriting = true; $("inkSheet").close(); }
      if ($("settings").open) $("settings").close();
      $("app").hidden = true;
      $("signin").hidden = false;
      if (S.state || S.outbox.length) {
        $("signTitle").textContent = "You’re signed out";
        $("signDetail").textContent = "Sync is paused. Sign in with Microsoft in the new tab, then come back here to continue.";
        $("login").textContent = "Sign back in";
        $("login").href = "/#/sign-back-in";
        $("login").target = "_blank";
      }
    }
    connection("");
    throw Object.assign(new Error("signed-out"), { status: 401 });
  }

  async function api(method, url, body) {
    var ink = url === "/api/ink", headers = { "X-Requested-With": "XMLHttpRequest" };
    if (body) headers["Content-Type"] = ink ? "image/png" : "application/json";
    var r;
    try {
      r = await fetch(url, { method: method, credentials: "same-origin", redirect: "manual", cache: "no-store",
        headers: headers, body: body ? (ink ? body : JSON.stringify(body)) : undefined });
    } catch (e) {
      if (!S.signedOut || url === "/api/state") connection("Can’t connect to Todo. Check your connection.");
      throw e;
    }
    if (r.status === 401 || r.type === "opaqueredirect" || [301, 302, 303, 307, 308].includes(r.status)) signedOut();
    var j;
    if (/text\/html/i.test(r.headers.get("Content-Type"))) {
      if (/<title[^>]*>[^<]*(?:sign in|log in)[^<]*Cloudflare Access|\/cdn-cgi\/access\/login/i.test(await r.text())) signedOut();
    } else {
      j = await r.json().catch(function () { return null; });
    }
    // Never acknowledge a queued edit on a login page or invalid response.
    if (r.ok && (!j || typeof j !== "object" || (url === "/api/state" && !Array.isArray(j.pages)))) {
      connection("Todo returned an unexpected response.");
      throw new Error("Unexpected response");
    }
    if (!r.ok) {
      if (url === "/api/state") connection(r.status === 403 ? "Access denied." : "Todo is unavailable.");
      var err = new Error(j?.error || ("Error " + r.status));
      err.status = r.status;
      err.retryAfterMs = retryAfterMs(r);
      throw err;
    }
    // A valid app cookie can outlive the Microsoft connection (src/sync.ts).
    if (url === "/api/sync" && j.result?.error === "Not signed in to Microsoft") {
      S.microsoftExpired = true;
      signedOut();
    }
    return j;
  }
  function retryAfterMs(r) {
    var h = r.headers && r.headers.get ? r.headers.get("Retry-After") : null;
    if (!h) return null;
    var secs = Number(h);
    if (Number.isFinite(secs)) return Math.max(0, secs * 1000);
    var at = Date.parse(h);
    return Number.isFinite(at) ? Math.max(0, at - Date.now()) : null;
  }

  // ---------- offline queue ----------
  function enqueue(method, url, body) {
    S.outbox.push({ method: method, url: url, body: body });
    save("outbox", S.outbox);
    flush();
  }
  var RETRY_BASE_MS = 2000, RETRY_MAX_MS = 60000;
  function flushDelayMs(e) {
    if (e && e.retryAfterMs != null) return e.retryAfterMs;
    flush._failures = (flush._failures || 0) + 1;
    return Math.min(RETRY_MAX_MS, RETRY_BASE_MS * Math.pow(2, flush._failures - 1));
  }
  function scheduleFlushRetry(ms) {
    clearTimeout(flush._retryT);
    flush.retryAt = Date.now() + ms;
    flush._retryT = setTimeout(function () { flush.retryAt = 0; flush._retryT = null; flush(); }, ms);
  }
  function isRetryable(e) { return e.status === 429 || (e.status >= 500 && e.status < 600); }
  function isNetworkError(e) { return !e.status || /Failed to fetch|NetworkError|Load failed/i.test(e.message || ""); }
  async function flush() {
    if (flush.busy || S.signedOut || !navigator.onLine) return renderSync();
    if (flush.retryAt && flush.retryAt > Date.now()) return renderSync();
    flush.busy = true;
    try {
      while (S.outbox.length && !S.signedOut) {
        var op = S.outbox[0];
        try { await api(op.method, op.url, op.body); flush._failures = 0; }
        catch (e) {
          if (e.message === "signed-out") break;
          if (!navigator.onLine || isNetworkError(e) || isRetryable(e)) { scheduleFlushRetry(flushDelayMs(e)); break; }
          toast("Couldn't save a change: " + e.message);
        }
        S.outbox.shift();
        save("outbox", S.outbox);
      }
    } finally { flush.busy = false; renderSync(); }
  }
  window.addEventListener("online", resume);
  window.addEventListener("offline", renderSync);

  // ---------- state ----------
  async function resume() {
    if (document.hidden || S.checking || S.microsoftExpired) return;
    var started = expiry;
    S.checking = $("tryAgain").disabled = true;
    try {
      var state = await api("GET", "/api/state");
      if (started !== expiry) return;
      connection("");
      if (loginTab) {
        save("todo-signed-in", Date.now());
        $("signin").hidden = false;
        $("signTitle").textContent = "You’re signed in";
        $("signDetail").textContent = "Return to your original Todo tab to continue.";
        $("login").hidden = true;
        return;
      }
      if (S.state && state.account !== S.state.account) signedOut();
      S.signedOut = false;
      S.state = state;
      save("state", S.state);
      showApp();
      if (S.wasWriting) { S.wasWriting = false; $("inkSheet").showModal(); pad?.resize(); }
      flush();
      syncNow();
    } catch (e) { if (e.message !== "signed-out" && $("connection").hidden) connection("Todo is unavailable."); }
    finally { S.checking = $("tryAgain").disabled = false; }
  }

  function showApp() {
    $("signin").hidden = true; $("app").hidden = false;
    renderGroups(); renderSync();
    var m = location.hash.match(/^#\/page\/(.+)$/);
    var id = m ? decodeURIComponent(m[1]) : (window.innerWidth > 760 && S.state.pages[0] ? S.state.pages[0].page_id : null);
    if (id && id !== S.pageId) openPage(id, false);
  }

  async function syncNow() {
    if (S.syncing || S.signedOut || loginTab || !navigator.onLine) return;
    S.syncing = true; renderSync();
    try {
      var r = await api("POST", "/api/sync", S.pageId ? { pageId: S.pageId } : {});
      S.state = r.state; save("state", S.state);
      if (r.result && r.result.error) toast("Sync problem: " + r.result.error);
      renderGroups();
      if (S.pageId) await refreshPage();
    } catch (e) { if (e.message !== "signed-out") toast("Couldn't reach the server"); }
    finally { S.syncing = false; renderSync(); }
  }

  function renderSync() {
    var chips = ["syncChip", "syncChipPage"].map(function (id) { return $(id); }).filter(Boolean);
    if (!chips.length) return;
    var queuedIds = {};
    S.outbox.forEach(function (op) { if (op.method === "PATCH") queuedIds[op.url.split("/").pop()] = 1; else if (op.body && op.body.id) queuedIds[op.body.id] = 1; });
    var waiting = S.outbox.length + (S.items || []).filter(function (i) { return i.unsent && !queuedIds[i.id]; }).length;
    var conflicts = (S.items || []).filter(function (i) { return i.conflictText; }).length;
    var cls = "", text;
    if (S.syncing) { cls = "busy"; text = "Syncing with OneNote…"; }
    else if (conflicts) { cls = "conflict"; text = "Conflict: changed in both places (" + conflicts + ")"; }
    else if (!navigator.onLine) { cls = "offline"; text = "Offline: no connection" + (S.outbox.length ? " · " + S.outbox.length + " change(s) saved on this phone" : ""); }
    else if ((flush.retryAt && flush.retryAt > Date.now()) || (S.state && S.state.backoffUntil && S.state.backoffUntil > Date.now())) { cls = "warn"; text = "OneNote asked us to slow down · retrying soon"; }
    else if (waiting) { cls = "waiting"; text = "Waiting to sync: " + waiting + " change(s) not in OneNote yet"; }
    else { text = "Synced with OneNote " + ago(S.state && S.state.lastSync); }
    chips.forEach(function (c) {
      c.className = "sync-chip" + (cls ? " " + cls : "");
      c.textContent = text;
      c.setAttribute("aria-label", text + ". Sync now");
    });
  }

  function renderGroups() {
    var list = $("groupList"); list.textContent = "";
    var pages = (S.state && S.state.pages) || [];
    $("noGroups").hidden = pages.length > 0;
    var bySection = {};
    pages.forEach(function (p) { if (p.hidden) return; var k = p.notebook + " · " + p.section; (bySection[k] = bySection[k] || []).push(p); });
    Object.keys(bySection).forEach(function (k) {
      var sec = el("div", "grp-section");
      sec.appendChild(el("h3", null, k));
      bySection[k].forEach(function (p) {
        var a = el("a", "grp" + (p.page_id === S.pageId ? " active" : ""));
        a.href = "#/page/" + encodeURIComponent(p.page_id);
        a.appendChild(el("span", null, p.title));
        if (p.unsent) a.appendChild(el("span", "pend", p.unsent + " waiting"));
        a.appendChild(el("span", "count" + (p.open_count ? "" : " zero"), p.open_count ? String(p.open_count) : "done"));
        a.addEventListener("click", function (e) { e.preventDefault(); openPage(p.page_id, true); });
        sec.appendChild(a);
      });
      list.appendChild(sec);
    });
  }

  // ---------- a page (group) ----------
  async function openPage(id, push) {
    S.pageId = id;
    if (push) history.pushState(null, "", "#/page/" + encodeURIComponent(id));
    $("app").classList.add("show-page");
    var meta = ((S.state && S.state.pages) || []).find(function (p) { return p.page_id === id; });
    $("pageTitle").textContent = meta ? meta.title : "";
    $("crumb").textContent = meta ? meta.notebook + " › " + meta.section : "";
    var cached = load("page:" + id, null);
    if (cached) { S.page = cached.page; S.items = cached.items; renderItems(); }
    renderGroups();
    await refreshPage();
  }

  async function refreshPage() {
    if (!S.pageId || S.signedOut || !navigator.onLine || document.activeElement?.isContentEditable) return;
    try {
      var r = await api("GET", "/api/pages/" + encodeURIComponent(S.pageId));
      if (S.signedOut || document.activeElement?.isContentEditable) return;
      // Keep local edits that are still in the outbox.
      S.page = r.page; S.items = r.items;
      applyOutboxTo(S.items);
      save("page:" + S.pageId, { page: S.page, items: S.items });
      $("pageTitle").textContent = S.page.title;
      var a = $("openInOneNote");
      if (S.page.web_url && /^https:\/\//.test(S.page.web_url)) { a.href = S.page.web_url; a.hidden = false; } else a.hidden = true;
      renderItems();
    } catch (e) {}
  }

  function applyOutboxTo(items) {
    S.outbox.forEach(function (op) {
      if (op.method === "PATCH") {
        var id = op.url.split("/").pop();
        var it = items.find(function (i) { return i.id === id; });
        if (it) { if ("done" in op.body) it.done = op.body.done; if ("text" in op.body) it.text = op.body.text; if (op.body.hidden) it._gone = true; it.unsent = true; }
      } else if (op.method === "POST" && op.url === "/api/items" && op.body.pageId === S.pageId && !items.some(function (i) { return i.id === op.body.id; })) {
        items.push({ id: op.body.id, text: op.body.text, done: false, heading: op.body.heading || "", position: 1e9, unsent: true });
      }
    });
  }

  function headingsInOrder() {
    var seen = [];
    S.items.forEach(function (i) { if (seen.indexOf(i.heading) < 0) seen.push(i.heading); });
    return seen;
  }

  function renderItems() {
    var box = $("items"); box.textContent = "";
    var items = S.items.filter(function (i) { return !i._gone; });
    if (!items.length) { box.appendChild(el("p", "empty", "No to-dos on this page yet. Add one below.")); renderSync(); return; }
    headingsInOrder().forEach(function (h) {
      var sec = el("section", "sec");
      if (h) sec.appendChild(el("h2", null, h));
      items.filter(function (i) { return i.heading === h; }).sort(function (a, b) { return a.position - b.position; }).forEach(function (it) { sec.appendChild(renderItem(it)); });
      box.appendChild(sec);
    });
    renderSync();
  }

  function renderItem(it) {
    var row = el("div", "item" + (it.done ? " done" : ""));
    var b = el("button", "box"); b.type = "button";
    b.setAttribute("aria-label", it.done ? "Mark not done" : "Mark done");
    b.setAttribute("aria-pressed", it.done ? "true" : "false");
    var sq = el("span"); sq.appendChild(svg('<path d="M5 12l5 5L20 7"/>')); b.appendChild(sq);
    b.addEventListener("click", function () { change(it, { done: !it.done }); });
    row.appendChild(b);

    var body = el("div", "body");
    var t = el("div", "text", it.text);
    t.tabIndex = 0; t.setAttribute("role", "textbox"); t.setAttribute("aria-label", "To-do text");
    t.addEventListener("click", function () { if (t.contentEditable !== "true") { t.contentEditable = "true"; t.focus(); } });
    t.addEventListener("keydown", function (e) { if (e.key === "Enter") { e.preventDefault(); t.blur(); } if (e.key === "Escape") { t.textContent = it.text; t.blur(); } });
    t.addEventListener("blur", function () { t.contentEditable = "false"; var v = t.textContent.replace(/\s+/g, " ").trim(); if (v && v !== it.text) change(it, { text: v }); else t.textContent = it.text; });
    body.appendChild(t);
    if (it.ink || it.unsent) {
      var m = el("div", "meta");
      if (it.ink) { var img = el("img", "ink-thumb"); img.src = it.ink; img.alt = "Your handwriting for this to-do"; m.appendChild(img); }
      if (it.unsent) m.appendChild(el("span", null, navigator.onLine ? "Waiting to sync: not in OneNote yet" : "Offline: not in OneNote yet"));
      body.appendChild(m);
    }
    if (it.conflictText) {
      var c = el("div", "conflict");
      c.appendChild(el("span", null, "Conflict: changed in both places. OneNote's words kept; yours were: “" + it.conflictText + "”"));
      var mine = el("button", "link", "Use mine"); mine.type = "button";
      mine.addEventListener("click", function () { change(it, { text: it.conflictText, dismissConflict: true }); });
      var ok = el("button", "link", "Keep OneNote's"); ok.type = "button";
      ok.addEventListener("click", function () { change(it, { dismissConflict: true }); });
      c.appendChild(mine); c.appendChild(ok); body.appendChild(c);
    }
    row.appendChild(body);

    var more = el("button", "icon-btn more"); more.type = "button"; more.setAttribute("aria-label", "Hide this to-do in the app (it stays in OneNote)");
    more.appendChild(svg('<path d="M17.9 17.9A10 10 0 0 1 12 20c-7 0-10-8-10-8a18 18 0 0 1 5-5.9M9.9 4.2A9 9 0 0 1 12 4c7 0 10 8 10 8a18 18 0 0 1-2.2 3.2M1 1l22 22"/>'));
    more.addEventListener("click", function () { change(it, { hidden: true }); it._gone = true; renderItems(); toast("Hidden here. It's still in OneNote."); });
    row.appendChild(more);
    return row;
  }

  function change(it, patch) {
    if ("done" in patch) it.done = patch.done;
    if ("text" in patch) it.text = patch.text;
    if (patch.dismissConflict) it.conflictText = null;
    if ("done" in patch || "text" in patch) it.unsent = true;
    save("page:" + S.pageId, { page: S.page, items: S.items });
    renderItems();
    enqueue("PATCH", "/api/items/" + it.id, patch);
    scheduleRefresh();
  }

  function addTodo(text, heading, inkKey) {
    var id = uuid();
    var body = { id: id, pageId: S.pageId, text: text, heading: heading };
    if (inkKey) body.inkKey = inkKey;
    S.items.push({ id: id, text: text, done: false, heading: heading, position: 1e9, unsent: true, ink: inkKey ? "/api/ink/" + encodeURIComponent(inkKey) : null });
    save("page:" + S.pageId, { page: S.page, items: S.items });
    renderItems();
    enqueue("POST", "/api/items", body);
    scheduleRefresh();
  }

  // The Worker writes to OneNote in the background; read the page back shortly after.
  function scheduleRefresh() { clearTimeout(scheduleRefresh._t); scheduleRefresh._t = setTimeout(refreshPage, 6000); }

  function defaultHeading() { var hs = headingsInOrder(); return hs.length ? hs[hs.length - 1] : ""; }

  $("newText").addEventListener("keydown", function (e) {
    if (e.key !== "Enter") return;
    var v = e.target.value.trim(); if (!v || !S.pageId) return;
    addTodo(v, defaultHeading()); e.target.value = "";
  });

  // ---------- handwriting ----------
  var pad = null, inkKey = null, readSeq = 0;
  function setCandidates(list, picked) {
    var c = $("candidates"); c.textContent = "";
    list.forEach(function (txt) {
      var b = el("button", "chip" + (txt === picked ? " on" : ""), txt); b.type = "button";
      b.addEventListener("click", function () { $("inkText").value = txt; setCandidates(list, txt); updateAdd(); });
      c.appendChild(b);
    });
  }
  function updateAdd() { $("inkAdd").disabled = !$("inkText").value.trim(); }

  async function readInk() {
    if (S.signedOut) return;
    var seq = ++readSeq;
    var png = await pad.toPng(); if (!png) return;
    if (!navigator.onLine) { $("readAsLabel").textContent = "Offline: type what you wrote"; return; }
    $("readAsLabel").textContent = "Reading…";
    try {
      var j = await api("POST", "/api/ink", png);
      if (seq !== readSeq) return;
      inkKey = j.key;
      if (j.candidates && j.candidates.length) {
        $("readAsLabel").textContent = "Read as";
        if (!$("inkText").dataset.touched) $("inkText").value = j.candidates[0];
        setCandidates(j.candidates, $("inkText").value);
      } else {
        $("readAsLabel").textContent = j.engine ? "Couldn't read that; type it below" : "Handwriting reader isn't set up; type it below";
        setCandidates([], null);
      }
      updateAdd();
    } catch (e) { if (seq === readSeq) $("readAsLabel").textContent = "Couldn't read that; type it below"; }
  }

  $("writeBtn").addEventListener("click", function () {
    if (!S.pageId) return;
    var sel = $("inkHeading"); sel.textContent = "";
    var hs = headingsInOrder(); if (!hs.length) hs = [""];
    hs.forEach(function (h) { var o = el("option", null, h || "(top of page)"); o.value = h; sel.appendChild(o); });
    sel.value = defaultHeading();
    $("inkText").value = ""; delete $("inkText").dataset.touched; inkKey = null; setCandidates([], null);
    $("readAsLabel").textContent = "Read as"; updateAdd();
    $("inkSheet").showModal();
    if (!pad) pad = new window.InkPad($("pad"), { onIdle: readInk, onChange: function () { inkKey = null; } });
    pad.clear(); requestAnimationFrame(function () { pad.resize(); });
  });
  window.addEventListener("resize", function () { if (pad && $("inkSheet").open) pad.resize(); });
  $("inkText").addEventListener("input", function (e) { e.target.dataset.touched = "1"; updateAdd(); });
  $("inkUndo").addEventListener("click", function () { pad.undo(); });
  $("inkClear").addEventListener("click", function () { pad.clear(); setCandidates([], null); });
  $("inkCancel").addEventListener("click", function () { $("inkSheet").close(); });
  $("inkAdd").addEventListener("click", async function () {
    var text = $("inkText").value.trim(); if (!text) return;
    if ($("keepInk").checked && !pad.isEmpty() && !inkKey && navigator.onLine) await readInk();
    if (S.signedOut) return;
    addTodo(text, $("inkHeading").value, $("keepInk").checked ? inkKey : null);
    $("inkSheet").close();
  });

  // ---------- settings ----------
  $("settingsBtn").addEventListener("click", async function () {
    $("account").textContent = S.state ? "Signed in as " + S.state.account : "";
    $("settings").showModal();
    var box = $("sectionList");
    try {
      var secs = await api("GET", "/api/sections");
      box.textContent = "";
      var nb = null;
      secs.sort(function (a, b) { return (a.notebook + a.name).localeCompare(b.notebook + b.name); }).forEach(function (s) {
        if (s.notebook !== nb) { nb = s.notebook; box.appendChild(el("h3", null, nb)); }
        var l = el("label"); var cb = el("input"); cb.type = "checkbox"; cb.checked = s.tracked;
        cb.addEventListener("change", async function () {
          try { await api("PUT", "/api/sections/" + encodeURIComponent(s.id), { tracked: cb.checked }); toast(cb.checked ? "Tracking " + s.name + ". Its pages show up after the next sync." : "Stopped tracking " + s.name); }
          catch (e) { cb.checked = !cb.checked; toast("Couldn't change that: " + e.message); }
        });
        l.appendChild(cb); l.appendChild(document.createTextNode(s.name)); box.appendChild(l);
      });
    } catch (e) { box.textContent = "Couldn't load your notebooks: " + e.message; }
  });
  $("mcpUrl").textContent = location.origin + "/mcp";
  $("mcpCopy").addEventListener("click", function () {
    (navigator.clipboard ? navigator.clipboard.writeText(location.origin + "/mcp") : Promise.reject()).then(function () { toast("Copied"); }, function () { toast("Couldn't copy; select the address instead"); });
  });
  async function loadConnections() {
    var box = $("connList"); box.textContent = "";
    try {
      var list = await api("GET", "/api/connections");
      if (!list.length) { box.appendChild(el("p", "muted small", "Nothing connected yet.")); return; }
      list.forEach(function (g) {
        var row = el("div", "conn");
        row.appendChild(el("span", null, g.client + (g.since ? " · since " + new Date(g.since).toLocaleDateString() : "")));
        var b = el("button", "link", "Disconnect"); b.type = "button";
        b.addEventListener("click", async function () {
          b.disabled = true;
          try { await api("DELETE", "/api/connections/" + encodeURIComponent(g.id)); toast("Disconnected " + g.client); loadConnections(); }
          catch (e) { b.disabled = false; toast("Couldn't disconnect: " + e.message); }
        });
        row.appendChild(b); box.appendChild(row);
      });
    } catch (e) { box.appendChild(el("p", "muted small", "Couldn't load connected apps: " + e.message)); }
  }
  $("settingsBtn").addEventListener("click", loadConnections);
  $("settingsClose").addEventListener("click", function () { $("settings").close(); syncNow(); });
  $("signOut").addEventListener("click", async function () { await fetch("/auth/logout", { method: "POST" }); LS.clear(); location.href = "/"; });

  // ---------- navigation and refresh ----------
  $("backBtn").addEventListener("click", function () { S.pageId = null; $("app").classList.remove("show-page"); history.pushState(null, "", "#/"); renderGroups(); });
  window.addEventListener("popstate", function () {
    var m = location.hash.match(/^#\/page\/(.+)$/);
    if (m) openPage(decodeURIComponent(m[1]), false); else { S.pageId = null; $("app").classList.remove("show-page"); renderGroups(); }
  });
  $("syncChip").addEventListener("click", syncNow);
  $("syncChipPage").addEventListener("click", syncNow);
  $("tryAgain").addEventListener("click", resume);
  window.addEventListener("storage", function (e) {
    // A return signal only triggers a fresh identity check. It cannot unlock
    // the app or send queued edits by itself.
    if (e.key === "todo-signed-in" && e.newValue && S.signedOut) {
      S.microsoftExpired = false;
      resume();
    }
  });
  window.addEventListener("focus", function () { if (S.signedOut || !$("connection").hidden) resume(); });
  document.addEventListener("visibilitychange", resume);
  setInterval(function () { if (!document.hidden) { renderSync(); refreshPage(); } }, 60000);
  setInterval(function () { if (!document.hidden && !loginTab) resume(); }, 5 * 60000);

  if ("serviceWorker" in navigator) navigator.serviceWorker.register("/sw.js").catch(function () {});
  if (!loginTab) {
    S.state = load("state", null);
    if (S.state) showApp();
  }
  resume();
})();

document.getElementById('items').addEventListener('click', event => {
  const row = event.target.closest('.item');
  if (!row) return;
  for (const previous of event.currentTarget.querySelectorAll('.item.selected')) previous.classList.remove('selected');
  row.classList.add('selected');
});
