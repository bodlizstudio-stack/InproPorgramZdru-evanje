// INPRO GROUP — skupna logika: stanje demo podatkov, meni, glava, tema, iskanje, pogovorna okna
(function () {
  "use strict";

  const STORE_KEY = "inpro-data-v3";
  const BROWSER_STATE_KEY = "inpro-browser-state-v1";
  const IDB_NAME = "inpro-browser-files-v1";
  const IDB_STORE = "files";
  const THEME_KEY = "inpro-theme";
  const clone = (o) => JSON.parse(JSON.stringify(o));

  function openIdb() {
    return new Promise((resolve, reject) => {
      if (typeof indexedDB === "undefined") return reject(new Error("no-idb"));
      const req = indexedDB.open(IDB_NAME, 1);
      req.onupgradeneeded = () => {
        if (!req.result.objectStoreNames.contains(IDB_STORE)) req.result.createObjectStore(IDB_STORE);
      };
      req.onsuccess = () => resolve(req.result);
      req.onerror = () => reject(req.error || new Error("idb-error"));
    });
  }
  async function idbPut(key, blob) {
    try {
      const db = await openIdb();
      await new Promise((res, rej) => {
        const tx = db.transaction(IDB_STORE, "readwrite");
        tx.objectStore(IDB_STORE).put(blob, key);
        tx.oncomplete = () => res();
        tx.onerror = () => rej(tx.error);
      });
      db.close();
    } catch (e) { /* */ }
  }
  async function idbGet(key) {
    try {
      const db = await openIdb();
      const val = await new Promise((res, rej) => {
        const tx = db.transaction(IDB_STORE, "readonly");
        const req = tx.objectStore(IDB_STORE).get(key);
        req.onsuccess = () => res(req.result || null);
        req.onerror = () => rej(req.error);
      });
      db.close();
      return val;
    } catch (e) { return null; }
  }
  async function idbDelete(key) {
    try {
      const db = await openIdb();
      await new Promise((res, rej) => {
        const tx = db.transaction(IDB_STORE, "readwrite");
        tx.objectStore(IDB_STORE).delete(key);
        tx.oncomplete = () => res();
        tx.onerror = () => rej(tx.error);
      });
      db.close();
    } catch (e) { /* */ }
  }
  async function idbClear() {
    try {
      const db = await openIdb();
      await new Promise((res, rej) => {
        const tx = db.transaction(IDB_STORE, "readwrite");
        tx.objectStore(IDB_STORE).clear();
        tx.oncomplete = () => res();
        tx.onerror = () => rej(tx.error);
      });
      db.close();
    } catch (e) { /* */ }
  }

  // ---------- Stanje (lokalno: data/projects.json; spletno gostovanje: localStorage / IndexedDB) ----------
  const SHARED = ["projects", "documents", "emails", "offers", "fields", "checklist", "linked", "merge", "texts"];
  const LISTS = ["projects", "documents", "emails", "offers"];
  const state = clone(window.INPRO_DEMO);
  if (!state.merge) state.merge = [];
  if (!state.linked) state.linked = {};
  if (!state.texts) state.texts = {}; // ročno urejena besedila ponudb in dokumentov
  let rev = 0, offline = false, storageMode = "local", dirty = false, failed = false, inflight = null;
  const shared = () => Object.fromEntries(SHARED.map((k) => [k, state[k]]));
  const hasData = (s) => !!s && LISTS.some((k) => Array.isArray(s[k]) && s[k].length);
  const apply = (s) => { for (const k of SHARED) if (s[k] != null) state[k] = s[k]; };

  const activeBlobUrls = new Set();
  function revokeBlobUrl(url) {
    if (!url) return;
    try { URL.revokeObjectURL(url); } catch (e) { /* */ }
    activeBlobUrls.delete(url);
  }
  function revokeAllBlobUrls() {
    for (const u of [...activeBlobUrls]) revokeBlobUrl(u);
  }
  function clearBrowserTempStorage() {
    revokeAllBlobUrls();
    try {
      for (const k of ["inpro-asst-sid", "inpro-asst-import", "inpro-asst-tpl-import", "inpro-cad-job-id"]) {
        localStorage.removeItem(k);
      }
      for (const k of Object.keys(localStorage)) {
        if (k.startsWith("inpro-asst-prefs-") || k.startsWith("inpro-asst-chat-")) localStorage.removeItem(k);
      }
    } catch (e) { /* */ }
    try {
      const resetMsg = sessionStorage.getItem("inpro-reset-msg");
      sessionStorage.clear();
      if (resetMsg) sessionStorage.setItem("inpro-reset-msg", resetMsg);
    } catch (e) { /* */ }
  }
  window.addEventListener("pagehide", () => revokeAllBlobUrls());
  function persistOffline() {
    try { localStorage.setItem(storageMode === "browser" ? BROWSER_STATE_KEY : STORE_KEY, JSON.stringify(shared())); } catch (e) { /* */ }
  }
  function cleanLocalImportRefs(fileIds) {
    const drop = new Set((fileIds || []).filter(Boolean));
    if (!drop.size) return;
    try {
      const raw = localStorage.getItem("inpro-asst-import");
      if (!raw) return;
      const arr = JSON.parse(raw);
      if (!Array.isArray(arr)) return;
      const next = arr.filter((id) => !drop.has(id));
      if (next.length) localStorage.setItem("inpro-asst-import", JSON.stringify(next));
      else localStorage.removeItem("inpro-asst-import");
    } catch (e) { /* */ }
  }

  /** Shrani stanje (na strežnik v lokalnem načinu ali v localStorage v spletnem načinu). */
  function save() {
    refreshCounts();
    if (offline || storageMode === "browser") { persistOffline(); return Promise.resolve(); }
    dirty = true; failed = false;
    return flush();
  }
  function flush() {
    if (inflight) return inflight.then(() => (dirty && !failed ? flush() : undefined));
    if (!dirty || offline) return Promise.resolve();
    dirty = false;
    const body = JSON.stringify({ rev, ...shared() });
    inflight = fetch("/api/state", { method: "PUT", headers: { "Content-Type": "application/json" }, body, keepalive: body.length < 60000 })
      .then(async (r) => {
        if (r.status === 409) {
          toast("Podatki so bili medtem spremenjeni v drugem oknu – nalagam najnovejše.", "sync");
          setTimeout(() => location.reload(), 1200);
          return;
        }
        if (!r.ok) throw new Error(await apiError(r));
        const j = await r.json().catch(() => ({}));
        rev = j.rev;
      })
      .catch((e) => { dirty = true; failed = true; toast("Shranjevanje na strežnik ni uspelo: " + e.message, "error"); })
      .finally(() => { inflight = null; });
    // po napaki ne ponavljamo samodejno (naslednja sprememba poskusi znova)
    return inflight.then(() => (dirty && !failed ? flush() : undefined));
  }
  // Nedokončano shranjevanje ob zapiranju strani
  window.addEventListener("beforeunload", (e) => { if (inflight || dirty) { e.preventDefault(); e.returnValue = ""; } });

  /** Izbriše datoteke iz data/uploads/, če jih ne uporablja noben drug zapis (dokument ali e-pošta). */
  async function releaseUploads(ids) {
    await save();
    if (failed) throw new Error("Sprememb ni bilo mogoče shraniti na strežnik.");
    const used = new Set([...state.documents, ...state.emails].map((x) => x.fileId).filter(Boolean));
    let removed = 0, missing = 0, failedCount = 0;
    for (const id of new Set((ids || []).filter(Boolean))) {
      if (used.has(id)) continue;
      if (storageMode === "browser") await idbDelete(id);
      if (offline) continue;
      try {
        const r = await fetch("/api/uploads/" + encodeURIComponent(id), { method: "DELETE" });
        if (r.ok) removed++;
        else if (r.status === 404) missing++;
        else failedCount++;
      } catch (e) { failedCount++; }
    }
    return { removed, missing, failed: failedCount };
  }

  /** Enotno slovensko potrditveno okno pred vsakim brisanjem dokumenta ali projekta. */
  function confirmDelete({ title, body, okLabel, onConfirm }) {
    const dlg = modal({
      title: title || "Izbriši dokument",
      body: body || "<p>Ali ste prepričani, da želite trajno izbrisati izbrani dokument?</p>",
      actions: `<button type="button" class="btn" data-close>Prekliči</button><button type="button" class="btn btn-danger" id="cd-ok">${icon("delete", "sm")}${esc(okLabel || "Izbriši")}</button>`,
    });
    const ok = dlg.el.querySelector("#cd-ok");
    ok.addEventListener("click", async () => {
      ok.disabled = true;
      try {
        await onConfirm();
        dlg.close();
      } catch (err) {
        ok.disabled = false;
        toast((err && err.message) || "Brisanje ni uspelo. Poskusite znova.", "error");
      }
    });
    return dlg;
  }

  async function deleteDocuments(docIds) {
    const idSet = new Set((docIds || []).filter(Boolean));
    if (!idSet.size) return { count: 0, removed: 0, missing: 0, failed: 0 };
    const snapDocs = clone(state.documents), snapMerge = clone(state.merge);
    const removedDocs = state.documents.filter((d) => idSet.has(d.id));
    const fileIds = removedDocs.map((d) => d.fileId).filter(Boolean);
    state.documents = state.documents.filter((d) => !idSet.has(d.id));
    state.merge = state.merge.filter((id) => !idSet.has(id));
    cleanLocalImportRefs(fileIds);
    revokeAllBlobUrls();
    await save();
    if (failed) {
      state.documents = snapDocs; state.merge = snapMerge;
      refreshCounts();
      throw new Error("Brisanje ni uspelo, ker povezava s strežnikom ni uspela.");
    }
    const rel = fileIds.length ? await releaseUploads(fileIds) : { removed: 0, missing: 0, failed: 0 };
    refreshCounts();
    window.dispatchEvent(new CustomEvent("inpro-state-changed"));
    return { count: removedDocs.length, ...rel };
  }

  async function deleteEmails(emailIds) {
    const idSet = new Set((emailIds || []).filter(Boolean));
    if (!idSet.size) return { count: 0, removed: 0, missing: 0, failed: 0 };
    const snapEmails = clone(state.emails), snapLinked = clone(state.linked);
    const removedMails = state.emails.filter((m) => idSet.has(m.id));
    const fileIds = removedMails.map((m) => m.fileId).filter(Boolean);
    state.emails = state.emails.filter((m) => !idSet.has(m.id));
    for (const id of idSet) delete state.linked[id];
    cleanLocalImportRefs(fileIds);
    revokeAllBlobUrls();
    await save();
    if (failed) {
      state.emails = snapEmails; state.linked = snapLinked;
      refreshCounts();
      throw new Error("Brisanje ni uspelo, ker povezava s strežnikom ni uspela.");
    }
    const rel = fileIds.length ? await releaseUploads(fileIds) : { removed: 0, missing: 0, failed: 0 };
    refreshCounts();
    window.dispatchEvent(new CustomEvent("inpro-state-changed"));
    return { count: removedMails.length, ...rel };
  }

  async function deleteOffers(offerIds, opts) {
    const idSet = new Set((offerIds || []).filter(Boolean));
    if (!idSet.size) return { count: 0 };
    const snapOffers = clone(state.offers), snapTexts = clone(state.texts);
    const removedOffers = state.offers.filter((o) => idSet.has(o.id));
    state.offers = state.offers.filter((o) => !idSet.has(o.id));
    const pids = new Set(removedOffers.map((o) => o.project).filter(Boolean));
    for (const pid of pids) {
      if ((opts && opts.clearText) || !state.offers.some((o) => o.project === pid)) {
        delete state.texts[pid + "|Ponudba"];
      }
    }
    await save();
    if (failed) {
      state.offers = snapOffers; state.texts = snapTexts;
      refreshCounts();
      throw new Error("Brisanje ponudbe ni uspelo, ker povezava s strežnikom ni uspela.");
    }
    refreshCounts();
    window.dispatchEvent(new CustomEvent("inpro-state-changed"));
    return { count: removedOffers.length };
  }

  async function deleteProject(projectId) {
    if (!projectId) return { ok: false };
    const snap = clone(shared());
    const projDocs = state.documents.filter((d) => d.project === projectId);
    const docIds = new Set(projDocs.map((d) => d.id));
    const fileIds = projDocs.map((d) => d.fileId).filter(Boolean);
    if (!offline && storageMode !== "browser") {
      if (dirty || inflight) {
        await flush();
        if (dirty || failed) throw new Error("Zadnjih sprememb ni bilo mogoče shraniti na strežnik.");
      }
      const r = await fetch("/api/projects/" + encodeURIComponent(projectId), { method: "DELETE" });
      if (!r.ok) throw new Error(await apiError(r));
      const j = await r.json().catch(() => ({}));
      if (typeof j.rev === "number") rev = j.rev;
    }
    state.projects = state.projects.filter((p) => p.id !== projectId);
    state.documents = state.documents.filter((d) => d.project !== projectId);
    state.merge = state.merge.filter((id) => !docIds.has(id));
    state.offers = state.offers.filter((o) => o.project !== projectId);
    delete state.fields[projectId];
    delete state.checklist[projectId];
    state.emails.forEach((m) => {
      if (m.project === projectId) m.project = null;
      if (state.linked[m.id] === projectId) delete state.linked[m.id];
    });
    Object.keys(state.texts).forEach((k) => {
      if (k.startsWith(projectId + "|")) delete state.texts[k];
    });
    cleanLocalImportRefs(fileIds);
    revokeAllBlobUrls();
    if (storageMode === "browser") {
      for (const fid of new Set(fileIds)) await idbDelete(fid);
    }
    if (offline || storageMode === "browser") {
      await save();
      if (failed) {
        apply(snap);
        refreshCounts();
        throw new Error("Brisanje projekta ni uspelo, ker povezava s strežnikom ni uspela.");
      }
    }
    refreshCounts();
    window.dispatchEvent(new CustomEvent("inpro-state-changed"));
    return { ok: true, docs: projDocs.length };
  }

  const isArchived = (p) => !!p && (p.archived === true || String(p.status || "").toLowerCase() === "arhivirano");

  async function archiveProject(projectId) {
    const p = project(projectId);
    if (!p) return false;
    const prevStatus = p.status, prevArchived = p.archived, prevPrev = p.prevStatus, prevUpdated = p.updated;
    if (!isArchived(p)) p.prevStatus = p.status;
    p.status = "Arhivirano";
    p.archived = true;
    p.updated = today();
    await save();
    if (failed) {
      p.status = prevStatus; p.archived = prevArchived; p.prevStatus = prevPrev; p.updated = prevUpdated;
      refreshCounts();
      throw new Error("Arhiviranje projekta ni uspelo.");
    }
    refreshCounts();
    window.dispatchEvent(new CustomEvent("inpro-state-changed"));
    return true;
  }

  async function unarchiveProject(projectId) {
    const p = project(projectId);
    if (!p) return false;
    const prevStatus = p.status, prevArchived = p.archived, prevPrev = p.prevStatus, prevUpdated = p.updated;
    p.status = (p.prevStatus && String(p.prevStatus).toLowerCase() !== "arhivirano") ? p.prevStatus : "V pripravi";
    delete p.archived;
    delete p.prevStatus;
    p.updated = today();
    await save();
    if (failed) {
      p.status = prevStatus; p.archived = prevArchived; p.prevStatus = prevPrev; p.updated = prevUpdated;
      refreshCounts();
      throw new Error("Ponovno odpiranje projekta ni uspelo.");
    }
    refreshCounts();
    window.dispatchEvent(new CustomEvent("inpro-state-changed"));
    return true;
  }

  /** Izbriše vse podatke. Strežnik pred tem sam shrani varnostno kopijo (predloge in AI Asistent ostanejo). */
  function reset() {
    const d = modal({
      title: "Izbriši vse podatke",
      body: `<p>Izbrisani bodo <b>vsi projekti, dokumenti, e-poštna sporočila, ponudbe in naložene datoteke projektov</b> – za vse uporabnike te aplikacije.</p>
        <p class="muted small" style="margin-top:8px">Pred brisanjem se samodejno shrani varnostna kopija. Knjižnica predlog in AI Asistent ostaneta nespremenjena.</p>`,
      actions: `<button class="btn" data-close>Prekliči</button><button class="btn btn-danger" id="reset-ok">${icon("delete_forever", "sm")}Izbriši vse podatke</button>`,
    });
    d.el.querySelector("#reset-ok").addEventListener("click", async (e) => {
      const b = e.currentTarget; b.disabled = true;
      try {
        if (storageMode === "browser") {
          try {
            localStorage.removeItem(BROWSER_STATE_KEY);
            localStorage.removeItem(STORE_KEY);
            localStorage.removeItem("inpro-browser-templates-v1");
            await idbClear();
            clearBrowserTempStorage();
            sessionStorage.setItem("inpro-reset-msg", "Podatki v brskalniku so izbrisani.");
          } catch (err) { /* */ }
          location.reload();
          return;
        }
        if (dirty || inflight) { await flush(); if (dirty) throw new Error("zadnjih sprememb ni mogoče shraniti v varnostno kopijo"); }
        const r = await fetch("/api/state/reset", { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ confirm: true }) });
        const j = await r.json().catch(() => ({}));
        if (!r.ok) throw new Error(j.error || "napaka " + r.status);
        let msg = `Podatki so izbrisani. Varnostna kopija je shranjena v ${j.backup}.`;
        if (j.notDeleted) msg += ` Datotek, ki jih ni bilo mogoče izbrisati: ${j.notDeleted} (verjetno so odprte v drugem programu).`;
        try {
          localStorage.removeItem(STORE_KEY);
          clearBrowserTempStorage();
          await idbClear();
          sessionStorage.setItem("inpro-reset-msg", msg);
        } catch (err) { /* */ }
        location.reload();
      } catch (err) { b.disabled = false; toast("Podatki niso izbrisani: " + err.message, "error"); }
    });
  }

  /** Nalaganje stanja s strežnika ali iz brskalnika (strani počakajo na INPRO.ready). */
  const ready = (async () => {
    let old = null, browserSaved = null;
    try { old = JSON.parse(localStorage.getItem(STORE_KEY)); } catch (e) { old = null; }
    try { browserSaved = JSON.parse(localStorage.getItem(BROWSER_STATE_KEY)); } catch (e) { browserSaved = null; }
    try {
      const r = await fetch("/api/state", { cache: "no-store" });
      if (!r.ok) throw new Error("napaka " + r.status);
      const s = await r.json();
      if (s.storageMode === "browser") {
        storageMode = "browser";
        if (browserSaved && browserSaved.projects) apply(browserSaved);
        else if (old && old.projects) { apply(old); persistOffline(); }
        return;
      }
      apply(s); rev = s.rev || 0;
      if (old && old.projects) {
        // enkratni prenos starih podatkov iz tega brskalnika, če je strežnik še prazen
        if (!hasData(s) && hasData(old)) { apply(old); await save(); setTimeout(() => toast("Podatki iz tega brskalnika so preneseni na strežnik.", "cloud_upload"), 300); }
        try { localStorage.setItem(STORE_KEY + "-varnostna-kopija", JSON.stringify(old)); localStorage.removeItem(STORE_KEY); } catch (e) { /* */ }
      }
    } catch (e) {
      offline = true;
      if (browserSaved && browserSaved.projects) apply(browserSaved);
      else if (old && old.projects) apply(old);
      setTimeout(() => toast("Strežnik trenutno ni dosegljiv – spremembe se ne bodo shranile. Osvežite stran ali preverite povezavo.", "error"), 300);
    }
  })();

  // Ko se zavihek znova prikaže, preveri, ali je drugo okno medtem kaj spremenilo
  document.addEventListener("visibilitychange", async () => {
    if (document.visibilityState !== "visible" || offline || storageMode === "browser" || dirty || inflight) return;
    try {
      const s = await (await fetch("/api/state", { cache: "no-store" })).json();
      if (s.rev !== rev && !dirty && !inflight && !document.querySelector(".modal-bg")) location.reload();
    } catch (e) { /* */ }
  });

  // ---------- Pomočniki ----------
  const esc = (s) => String(s == null ? "" : s).replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
  const icon = (name, cls) => `<span class="ms${cls ? " " + cls : ""}" aria-hidden="true">${name}</span>`;
  const page = (dir, query) => `../${dir}/code.html${query ? "?" + query : ""}`;
  const param = (k) => new URLSearchParams(location.search).get(k);
  const today = () => new Date().toLocaleDateString("sl-SI", { day: "2-digit", month: "2-digit", year: "numeric" }).replace(/\s/g, "");
  const eur = (n) => (n == null || n === "" || isNaN(n)) ? "—" :
    new Intl.NumberFormat("sl-SI", { style: "currency", currency: "EUR", useGrouping: "always" }).format(Number(n));

  const PAGES = {
    asistent: "00_ai_asistent", cad: "13_cad_popis", pregled: "01_pregled_dela", projekt: "03_enodru_inska_hi_a_dom_ale", eposta: "04_e_po_ta",
    dokumenti: "06_dokumenti", predloge: "07_predloge", zdruzi: "08_zdru_evanje_dokumentov", dokumentacija: "12_projektna_dokumentacija",
  };

  const STATUS = {
    "Potrjeno": ["ok", "check_circle"],
    "Zaključeno": ["ok", "task_alt"],
    "Preveri": ["warn", "error"],
    "Za pregled": ["warn", "visibility"],
    "Čaka na dokumentacijo": ["warn", "hourglass_top"],
    "Čaka na potrditev": ["warn", "schedule"],
    "Manjka": ["danger", "do_not_disturb_on"],
    "Neskladje": ["danger", "report"],
    "V pripravi": ["accent", "edit_note"],
    "Novo": ["accent", "fiber_new"],
    "V obdelavi": ["neutral", "hourglass_empty"],
    "Arhivirano": ["neutral", "archive"],
    "Napaka": ["danger", "error"],
  };
  function badge(status) {
    const [tone, ic] = STATUS[status] || ["neutral", "radio_button_unchecked"];
    return `<span class="badge ${tone}">${icon(ic)}${esc(status)}</span>`;
  }

  const project = (id) => state.projects.find((p) => p.id === id);
  const fieldsOf = (id) => state.fields[id] || [];
  const checklistOf = (id) => state.checklist[id] || [];
  function completeness(id) {
    const f = fieldsOf(id), c = checklistOf(id);
    const total = f.length + c.length;
    if (!total) return 0;
    const ok = f.filter((x) => x.status === "Potrjeno").length + c.filter((x) => x.done).length;
    return Math.round((ok / total) * 100);
  }
  function counts() {
    const activeIds = new Set(state.projects.filter((p) => !isArchived(p)).map((p) => p.id));
    return {
      unread: state.emails.filter((m) => !m.read).length,
      review: state.documents.filter((d) => d.status !== "Potrjeno" && (!d.project || activeIds.has(d.project))).length,
      missing: Object.entries(state.fields).filter(([pid]) => activeIds.has(pid)).flatMap(([, fs]) => fs || []).filter((f) => f.status === "Manjka").length,
      offers: state.offers.filter((o) => o.status === "V pripravi" && (!o.project || activeIds.has(o.project))).length,
    };
  }

  // ---------- Obvestilo ----------
  let toastTimer;
  function toast(msg, ic) {
    document.querySelectorAll(".toast").forEach((n) => n.remove());
    const t = document.createElement("div");
    t.className = "toast"; t.setAttribute("role", "status");
    t.innerHTML = icon(ic || "check_circle") + `<span>${esc(msg)}</span>`;
    document.body.appendChild(t);
    clearTimeout(toastTimer);
    toastTimer = setTimeout(() => t.remove(), 2600);
  }

  // ---------- Pogovorno okno ----------
  function modal({ title, body, actions, wide }) {
    const bg = document.createElement("div");
    bg.className = "modal-bg";
    bg.innerHTML = `<div class="modal${wide ? " wide" : ""}" role="dialog" aria-modal="true" aria-label="${esc(title)}">
      <div class="card-head"><h2>${esc(title)}</h2><button class="btn btn-ghost btn-sm btn-icon" data-close aria-label="Zapri">${icon("close", "sm")}</button></div>
      <div class="card-body">${body}</div>
      ${actions ? `<div class="card-foot" style="justify-content:flex-end">${actions}</div>` : ""}</div>`;
    const prev = document.activeElement;
    const close = () => { bg.remove(); document.removeEventListener("keydown", onKey); if (prev && prev.focus) prev.focus(); };
    const onKey = (e) => { if (e.key === "Escape") close(); };
    bg.addEventListener("click", (e) => { if (e.target === bg || e.target.closest("[data-close]")) close(); });
    document.addEventListener("keydown", onKey);
    document.body.appendChild(bg);
    const first = bg.querySelector("input, select, textarea, .btn-primary");
    if (first) setTimeout(() => first.focus(), 20);
    return { el: bg, close };
  }

  // ---------- Prenos datotek ----------
  function download(blob, name) {
    const url = URL.createObjectURL(blob);
    activeBlobUrls.add(url);
    const a = document.createElement("a");
    a.href = url; a.download = name;
    document.body.appendChild(a); a.click(); a.remove();
    setTimeout(() => revokeBlobUrl(url), 2000);
  }
  // Preprost PDF (A4, pisava Helvetica). Šumniki se pretvorijo, ker osnovne pisave PDF nimajo č.
  const ascii = (s) => String(s).replace(/[čć]/g, "c").replace(/[ČĆ]/g, "C").replace(/š/g, "s").replace(/Š/g, "S")
    .replace(/ž/g, "z").replace(/Ž/g, "Z").replace(/đ/g, "d").replace(/Đ/g, "D").replace(/€/g, "EUR").replace(/²/g, "2")
    .replace(/[–—]/g, "-").replace(/[^\x20-\x7E]/g, "?");
  function makePdf(pages) {
    const pe = (s) => ascii(s).replace(/[\\()]/g, "\\$&");
    const obj = [];
    obj[1] = "<< /Type /Catalog /Pages 2 0 R >>";
    obj[3] = "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>";
    obj[4] = "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold /Encoding /WinAnsiEncoding >>";
    const kids = []; let n = 5;
    pages.forEach((lines) => {
      const c = "0.06 0.46 0.43 RG 2 w 56 790 m 539 790 l S\n" + lines.map((l) =>
        `BT /${l.bold ? "F2" : "F1"} ${l.size || 11} Tf ${l.x || 56} ${l.y} Td (${pe(l.text)}) Tj ET`).join("\n");
      obj[n] = `<< /Length ${c.length} >>\nstream\n${c}\nendstream`;
      obj[n + 1] = `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 595 842] /Resources << /Font << /F1 3 0 R /F2 4 0 R >> >> /Contents ${n} 0 R >>`;
      kids.push(`${n + 1} 0 R`); n += 2;
    });
    obj[2] = `<< /Type /Pages /Kids [${kids.join(" ")}] /Count ${kids.length} >>`;
    let out = "%PDF-1.4\n"; const off = [];
    for (let i = 1; i < n; i++) { off[i] = out.length; out += `${i} 0 obj\n${obj[i]}\nendobj\n`; }
    const x = out.length;
    out += `xref\n0 ${n}\n0000000000 65535 f \n` + off.slice(1).map((o) => String(o).padStart(10, "0") + " 00000 n \n").join("") +
      `trailer\n<< /Size ${n} /Root 1 0 R >>\nstartxref\n${x}\n%%EOF`;
    return new Blob([out], { type: "application/pdf" });
  }
  function demoDocPdf(doc, pageNo, total) {
    const p = project(doc.project);
    return [
      { text: "INPRO GROUP d.o.o.", y: 800, bold: true, size: 10 },
      { text: "Demo dokument", y: 800, x: 450, size: 9 },
      { text: doc.kind, y: 740, bold: true, size: 20 },
      { text: doc.name, y: 712, size: 11 },
      { text: "Projekt: " + (p ? p.name + " (" + p.id + ")" : "-"), y: 680 },
      { text: "Datum: " + doc.date, y: 662 },
      { text: `Stran ${pageNo} od ${total}`, y: 644 },
      { text: "To je sinteticni demo dokument. Ne vsebuje podatkov resnicnih strank.", y: 600, size: 10 },
      { text: "INPRO GROUP d.o.o. - Projektna dokumentacija", y: 40, size: 8 },
    ];
  }

  // ---------- Tema ----------
  function setTheme(mode) {
    document.documentElement.classList.toggle("dark", mode === "dark");
    try { localStorage.setItem(THEME_KEY, mode); } catch (e) { /* */ }
    const b = document.getElementById("theme-btn");
    if (b) {
      b.innerHTML = icon(mode === "dark" ? "light_mode" : "dark_mode", "sm");
      b.setAttribute("aria-label", mode === "dark" ? "Preklopi na svetlo temo" : "Preklopi na temno temo");
      b.title = b.getAttribute("aria-label");
    }
  }
  const isDark = () => document.documentElement.classList.contains("dark");

  // ---------- Meni in glava ----------
  const NAV = [
    { id: "asistent", label: "AI Asistent", ic: "smart_toy" },
    { id: "cad", label: "Dokumenti → Excel", ic: "architecture" },
    { id: "pregled", label: "Projekti", ic: "folder_open", group: "projects" },
    { id: "predloge", label: "Predloge & Ponudbe", ic: "edit_document", group: "offers" },
    { id: "settings", label: "Nastavitve", ic: "settings", action: "settings" },
  ];

  function renderShell() {
    const current = document.body.dataset.page;
    const activeGroup = ["pregled", "projekt", "eposta", "dokumenti"].includes(current) ? "projects"
      : ["predloge", "dokumentacija", "zdruzi"].includes(current) ? "offers" : "";
    const sidebar = document.getElementById("sidebar");
    const topbar = document.getElementById("topbar");
    const u = state.company.user;

    sidebar.innerHTML = `
      <a class="brand" href="${page(PAGES.asistent)}" aria-label="INPRO GROUP – AI Asistent">
        <span class="brand-mark">IG</span>
        <span><span class="brand-name">INPRO GROUP</span><br><span class="brand-sub">Projektna dokumentacija</span></span>
      </a>
      <nav class="nav" aria-label="Glavni meni">
        ${NAV.map((n) => n.action
          ? `<button type="button" class="nav-action" id="settings-btn" title="${n.label}">${icon(n.ic, "sm")}<span>${n.label}</span></button>`
          : `<a href="${page(PAGES[n.id])}" title="${n.label}" ${n.id === current || (n.group && n.group === activeGroup) ? 'aria-current="page"' : ""}>
              ${icon(n.ic, "sm")}<span>${n.label}</span></a>`).join("")}
      </nav>
      <div class="sidebar-foot">
        <div class="user"><span class="avatar">${esc(u.initials)}</span>
          <span><span class="user-name">${esc(u.name)}</span><br><span class="user-org">${esc(state.company.name)}</span></span></div>
      </div>`;
    const subnavs = {
      projects: [
        ["pregled", "Pregled projektov", PAGES.pregled],
        ["dokumenti", "Dokumenti", PAGES.dokumenti],
        ["eposta", "E-pošta", PAGES.eposta],
      ],
      offers: [
        ["predloge", "Knjižnica predlog", PAGES.predloge],
        ["dokumentacija", "Ponudbe in dokumentacija", PAGES.dokumentacija],
        ["zdruzi", "Združi PDF", PAGES.zdruzi],
      ],
    };
    if (activeGroup) {
      const nav = document.createElement("nav");
      nav.className = "workspace-nav";
      nav.setAttribute("aria-label", activeGroup === "projects" ? "Projekti in dokumenti" : "Predloge in ponudbe");
      nav.innerHTML = `<div class="workspace-nav-in">${subnavs[activeGroup].map(([id, label, target]) =>
        `<a href="${page(target)}" ${current === id ? 'aria-current="page"' : ""}>${label}</a>`).join("")}</div>`;
      topbar.after(nav);
    }

    const topLinks = NAV.filter((n) => !n.action).map((n) =>
      `<a href="${page(PAGES[n.id])}" ${n.id === current || (n.group && n.group === activeGroup) ? 'aria-current="page"' : ""}>${n.label}</a>`).join("");

    topbar.innerHTML = `<div class="topbar-in">
      <div class="top-left">
        <button type="button" class="icon-btn menu-btn" id="menu-btn" aria-label="Odpri meni">${icon("menu", "sm")}</button>
        <a class="brand" href="${page(PAGES.asistent)}" aria-label="INPRO GROUP – AI Asistent">
          <span class="brand-mark">IG</span>
          <span><span class="brand-name">INPRO GROUP</span><br><span class="brand-sub">Delovni prostor</span></span>
        </a>
        <nav class="top-nav" aria-label="Glavna navigacija">${topLinks}</nav>
      </div>
      <div class="top-right">
        <span class="demo-chip" id="ai-chip" title="Osnovna obdelava deluje s pravili (brez napredne AI obdelave)."><span class="status-dot"></span><span>Osnovni način</span></span>
        <div class="search" role="search">
          ${icon("search", "sm")}
          <input id="global-search" type="search" autocomplete="off" placeholder="Iskanje …" aria-label="Iskanje">
          <kbd>${/Mac|iPhone|iPad/.test(navigator.platform) ? "⌘K" : "Ctrl K"}</kbd>
          <div class="search-results" id="search-results" hidden></div>
        </div>
        <button type="button" class="icon-btn" id="top-settings-btn" title="Nastavitve" aria-label="Nastavitve">${icon("settings", "sm")}</button>
        <button type="button" class="icon-btn" id="logout-btn" title="Odjava" aria-label="Odjava" hidden>${icon("logout", "sm")}</button>
        <button type="button" class="icon-btn" id="theme-btn"></button>
        <button type="button" class="btn btn-primary btn-sm new-btn" id="new-project-btn">${icon("add", "xs")}<span>Nov projekt</span></button>
      </div>
    </div>`;

    setTheme(isDark() ? "dark" : "light");
    document.getElementById("theme-btn").addEventListener("click", () => setTheme(isDark() ? "light" : "dark"));
    document.getElementById("menu-btn").addEventListener("click", () => document.body.classList.toggle("drawer-open"));
    document.addEventListener("click", (e) => {
      if (e.target.closest("[data-action='new-project']")) {
        e.preventDefault();
        document.getElementById("new-project-btn").click();
      }
      if (document.body.classList.contains("drawer-open") && !e.target.closest("#sidebar") && !e.target.closest("#menu-btn")) {
        document.body.classList.remove("drawer-open");
      }
    });
    document.getElementById("new-project-btn").addEventListener("click", newProjectDialog);
    document.getElementById("settings-btn").addEventListener("click", settingsDialog);
    document.getElementById("top-settings-btn").addEventListener("click", settingsDialog);
    setupLogout();
    setupSearch();
  }

  function setupLogout() {
    const button = document.getElementById("logout-btn");
    fetch("/api/auth/mode", { cache: "no-store" }).then((r) => r.ok ? r.json() : null)
      .then((mode) => { button.hidden = !mode?.enabled; })
      .catch(() => { button.hidden = true; });
    button.addEventListener("click", async () => {
      button.disabled = true;
      try {
        if (dirty || inflight) {
          await flush();
          if (dirty || failed) throw new Error("sprememb ni bilo mogoče shraniti");
        }
        const response = await fetch("/api/auth/logout", { method: "POST" });
        if (!response.ok) throw new Error("odjava ni uspela");
        revokeAllBlobUrls();
        let storageError = false;
        try { localStorage.clear(); } catch { storageError = true; }
        try { sessionStorage.clear(); } catch { storageError = true; }
        if (typeof indexedDB !== "undefined" && typeof indexedDB.databases === "function") {
          try {
            const databases = await indexedDB.databases();
            await Promise.all(databases.map((database) => database.name ? new Promise((resolve) => {
              const request = indexedDB.deleteDatabase(database.name);
              request.onsuccess = () => resolve(undefined);
              request.onerror = request.onblocked = () => { storageError = true; resolve(undefined); };
            }) : Promise.resolve()));
          } catch { storageError = true; }
        }
        if (storageError) toast("Odjava je uspela, vendar lokalnega pomnilnika ni bilo mogoče v celoti počistiti.", "error");
        location.replace("/");
      } catch (error) {
        button.disabled = false;
        toast("Odjava ni uspela: " + error.message, "error");
      }
    });
  }

  function refreshCounts() {
    const c = counts();
    document.querySelectorAll("[data-count]").forEach((el) => {
      const v = c[el.dataset.count];
      el.textContent = v; el.hidden = !v;
    });
  }

  // ---------- Iskanje ----------
  function setupSearch() {
    const input = document.getElementById("global-search");
    const box = document.getElementById("search-results");
    let active = -1;
    function render() {
      const q = input.value.trim().toLowerCase();
      if (!q) { box.hidden = true; return; }
      const has = (...xs) => xs.some((x) => String(x || "").toLowerCase().includes(q));
      const groups = [
        ["Projekti", state.projects.filter((p) => has(p.name, p.id, p.client, p.location)).slice(0, 5)
          .map((p) => [page(PAGES.projekt, "id=" + p.id), "folder_open", esc(p.name), `<span class="mono">${esc(p.id)}</span>`])],
        ["Dokumenti", state.documents.filter((d) => has(d.name, d.kind)).slice(0, 5)
          .map((d) => [page(PAGES.dokumenti, "q=" + encodeURIComponent(d.name)), "description", `<span class="mono">${esc(d.name)}</span>`, esc(d.kind)])],
        ["E-pošta", state.emails.filter((m) => has(m.subject, m.from)).slice(0, 5)
          .map((m) => [page(PAGES.eposta, "id=" + m.id), "mail", esc(m.subject), esc(m.from)])],
      ].filter((g) => g[1].length);
      box.innerHTML = groups.length ? groups.map(([g, items]) => `<div class="grp">${g}</div>` +
        items.map(([href, ic, t, meta]) => `<a href="${href}">${icon(ic, "sm")}<span>${t}</span><span class="r-meta">${meta}</span></a>`).join("")).join("")
        : `<div class="empty" style="padding:20px">Ni zadetkov za »${esc(input.value)}«.</div>`;
      box.hidden = false; active = -1;
    }
    input.addEventListener("input", render);
    input.addEventListener("focus", render);
    input.addEventListener("keydown", (e) => {
      const links = [...box.querySelectorAll("a")];
      if (e.key === "ArrowDown" || e.key === "ArrowUp") {
        e.preventDefault();
        if (!links.length) return;
        active = (active + (e.key === "ArrowDown" ? 1 : -1) + links.length) % links.length;
        links.forEach((l, i) => l.classList.toggle("active", i === active));
      } else if (e.key === "Enter" && links.length) {
        location.href = links[Math.max(active, 0)].href;
      } else if (e.key === "Escape") { input.value = ""; box.hidden = true; input.blur(); }
    });
    document.addEventListener("click", (e) => { if (!e.target.closest(".search")) box.hidden = true; });
    document.addEventListener("keydown", (e) => {
      if ((e.metaKey || e.ctrlKey) && e.key.toLowerCase() === "k") { e.preventDefault(); input.focus(); input.select(); }
      if (e.key === "Escape") document.body.classList.remove("drawer-open");
    });
  }

  // ---------- Nov projekt ----------
  function newProjectDialog() {
    const m = modal({
      title: "Nov projekt",
      body: `<form id="np-form">
        <div class="field"><label class="label" for="np-name">Ime projekta</label><input class="input" id="np-name" required placeholder="npr. Enodružinska hiša Vrhnika"></div>
        <div class="field"><label class="label" for="np-client">Naročnik</label><input class="input" id="np-client" required placeholder="Ime in priimek ali podjetje"></div>
        <div class="field"><label class="label" for="np-loc">Lokacija</label><input class="input" id="np-loc" placeholder="Kraj"></div>
        <div class="field"><label class="label" for="np-type">Vrsta dokumentacije</label>
          <select class="select" id="np-type"><option>DGD</option><option>PZI</option><option>PID</option></select></div>
      </form>`,
      actions: `<button class="btn" data-close>Prekliči</button><button class="btn btn-primary" type="submit" form="np-form">${icon("add", "sm")}Ustvari projekt</button>`,
    });
    m.el.querySelector("#np-form").addEventListener("submit", (e) => {
      e.preventDefault();
      const v = (id) => m.el.querySelector(id).value.trim();
      const max = Math.max(0, ...state.projects.map((p) => Number(p.id.slice(-4)) || 0));
      const id = "PRJ-" + new Date().getFullYear() + "-" + String(max + 1).padStart(4, "0");
      const loc = v("#np-loc");
      state.projects.unshift({ id, name: v("#np-name"), client: v("#np-client"), location: loc || "—", type: v("#np-type"), status: "V pripravi", updated: today() });
      state.fields[id] = [
        { key: "narocnik", label: "Naročnik", value: v("#np-client"), source: "Ročni vnos", status: "Potrjeno" },
        { key: "izvajalec", label: "Izvajalec", value: state.company.name, source: "Nastavitve podjetja", status: "Potrjeno" },
        { key: "lokacija", label: "Lokacija objekta", value: loc, source: loc ? "Ročni vnos" : "—", status: loc ? "Potrjeno" : "Manjka" },
        { key: "parcela", label: "Parcelna številka", value: "", mono: true, source: "—", status: "Manjka" },
      ];
      state.checklist[id] = [{ label: "Lokacijska informacija", done: false }, { label: "Zemljiškoknjižni izpisek", done: false }, { label: "Projektna naloga", done: false }];
      save().then(() => { location.href = page(PAGES.projekt, "id=" + id); });
    });
  }

  // ---------- Nastavitve ----------
  // Način Gemini API: izbira uporabnika v brskalniku, sicer privzeti način strežnika (GEMINI_TIER)
  const TIER_KEY = "inpro-asst-tier";
  let serverTier = "paid";
  try {
    // enkratni preklop: stari privzeti »free« se opusti, poznejša ročna izbira pa ostane
    if (!localStorage.getItem("inpro-tier-v2")) {
      if (localStorage.getItem(TIER_KEY) === "free") localStorage.setItem(TIER_KEY, "paid");
      localStorage.setItem("inpro-tier-v2", "1");
    }
  } catch (e) { /* */ }
  function tierOf() {
    let t = null;
    try { t = localStorage.getItem(TIER_KEY); } catch (e) { /* */ }
    return t === "paid" || t === "free" ? t : serverTier;
  }
  const tierChanged = () => { renderAiChip(); window.dispatchEvent(new CustomEvent("inpro-tier")); };
  function setTier(t) { try { localStorage.setItem(TIER_KEY, t); } catch (e) { /* */ } tierChanged(); }

  const DEPTH_KEY = "inpro-asst-depth";
  function depthOf() {
    let d = null;
    try { d = localStorage.getItem(DEPTH_KEY); } catch (e) { /* */ }
    return d === "fast" ? "fast" : "thorough";
  }
  const depthChanged = () => { window.dispatchEvent(new CustomEvent("inpro-depth")); };
  function setDepth(d) {
    const val = d === "fast" ? "fast" : "thorough";
    try { localStorage.setItem(DEPTH_KEY, val); } catch (e) { /* */ }
    depthChanged();
  }
  window.addEventListener("storage", (e) => { if (e.key === TIER_KEY) tierChanged(); if (e.key === DEPTH_KEY) depthChanged(); });
  function settingsDialog() {
    const m = modal({
      title: "Nastavitve",
      body: `<div class="field"><span class="label">Videz</span>
          <div class="seg" role="group" aria-label="Tema">
            <button type="button" data-theme="light" aria-pressed="${!isDark()}">${icon("light_mode", "xs")} Svetla</button>
            <button type="button" data-theme="dark" aria-pressed="${isDark()}">${icon("dark_mode", "xs")} Temna</button></div></div>
        <div class="field" style="margin-top:18px"><span class="label">AI Asistent – način analize</span>
          <div class="seg" role="group" aria-label="Način analize">
            <button type="button" data-depth="thorough" aria-pressed="${depthOf() === "thorough"}">${icon("verified", "xs")} Temeljit pregled (privzeto)</button>
            <button type="button" data-depth="fast" aria-pressed="${depthOf() === "fast"}">${icon("bolt", "xs")} Hitri pregled</button></div>
          <div class="muted small" style="margin-top:6px">Temeljit pregled v 3 korakih najprej prebere vse strani dokumentov, nato navzkrižno preveri neskladja med njimi in šele na koncu sestavi izvoz ali odgovor. Hitri pregled odgovori v enem prehodu za preprosta vprašanja.</div></div>
        <div class="field" style="margin-top:18px"><span class="label">AI Asistent – hitrost obdelave</span>
          <div class="seg" role="group" aria-label="Hitrost obdelave">
            <button type="button" data-tier="free" aria-pressed="${tierOf() === "free"}">Varčni način</button>
            <button type="button" data-tier="paid" aria-pressed="${tierOf() === "paid"}">Hitri način</button></div>
          <div class="muted small" style="margin-top:6px">Hitri način obdeluje brez čakanja. Varčni način naredi kratek premor med koraki, da prihrani omejitev storitve.</div></div>
        <div class="field" style="margin-top:18px"><span class="label">Podjetje</span><div>${esc(state.company.name)}</div></div>
        <div class="field"><span class="label">E-pošta</span><div class="muted">Demo način – prava e-pošta še ni povezana.</div></div>
        <div class="field" style="margin-top:18px"><span class="label">Shranjevanje map in datotek</span>
          <div class="muted small">${storageMode === "browser"
            ? "Shranjevanje v spletne/oblačne mape je izklopljeno. Podatki so samo v tem brskalniku in začasnih mapah seje."
            : "Shranjevanje v spletne/oblačne mape je izklopljeno. Datoteke projektov so omejene izključno na lokalni disk (mapa data/) in prijavljeno sejo."}</div></div>
        <div class="field" style="margin-top:18px"><span class="label">Podatki in začasne mape</span>
          <div style="display:flex;gap:8px;flex-wrap:wrap">
            <button type="button" class="btn" id="clean-temp-btn">${icon("cleaning_services", "sm")}Počisti začasne mape</button>
            <button type="button" class="btn btn-danger" id="reset-data">${icon("delete_forever", "sm")}Izbriši vse podatke</button>
          </div>
          <div class="muted small" style="margin-top:6px">»Počisti začasne mape« odstrani začasne seje in predpomnilnik (shranjeni projekti ostanejo). »Izbriši vse podatke« prej ustvari varnostno kopijo.</div></div>`,
    });
    m.el.querySelectorAll("[data-theme]").forEach((b) => b.addEventListener("click", () => {
      setTheme(b.dataset.theme);
      m.el.querySelectorAll("[data-theme]").forEach((x) => x.setAttribute("aria-pressed", x === b));
    }));
    m.el.querySelectorAll("[data-depth]").forEach((b) => b.addEventListener("click", () => {
      setDepth(b.dataset.depth);
      m.el.querySelectorAll("[data-depth]").forEach((x) => x.setAttribute("aria-pressed", x === b));
    }));
    m.el.querySelectorAll("[data-tier]").forEach((b) => b.addEventListener("click", () => {
      setTier(b.dataset.tier);
      m.el.querySelectorAll("[data-tier]").forEach((x) => x.setAttribute("aria-pressed", x === b));
    }));
    m.el.querySelector("#clean-temp-btn").addEventListener("click", async (e) => {
      const btn = e.currentTarget;
      btn.disabled = true;
      try {
        const r = await fetch("/api/cleanup/temp", { method: "POST" });
        if (!r.ok) throw new Error(await apiError(r));
        clearBrowserTempStorage();
        toast("Začasne mape in začasni podatki so počiščeni.", "cleaning_services");
      } catch (err) {
        toast("Čiščenje ni uspelo: " + ((err && err.message) || "napaka"), "error");
      } finally {
        btn.disabled = false;
      }
    });
    m.el.querySelector("#reset-data").addEventListener("click", reset);
  }

  // ---------- Strežnik (API) ----------
  async function apiError(res) {
    try { const j = await res.json(); if (j && j.error) return j.error; } catch (e) { /* */ }
    return res.status === 413 ? "Datoteka je prevelika." : res.status === 401 ? "Seja je potekla – osvežite stran." : "Zahteve ni bilo mogoče izvesti.";
  }
  /** Naloži PDF ali Word na strežnik (v mapo projekta, če je podan projectId); v spletnem načinu shrani tudi v IndexedDB */
  async function uploadPdf(file, projectId) {
    const headers = { "X-File-Name": encodeURIComponent(file.name) };
    if (projectId) headers["X-Project-Id"] = String(projectId);
    const res = await fetch("/api/upload", { method: "POST", headers, body: file });
    if (!res.ok) throw new Error(await apiError(res));
    const meta = await res.json();
    if (storageMode === "browser" && meta && meta.id) {
      await idbPut(meta.id, file);
    }
    return meta;
  }
  /** Pošlje JSON in prenese vrnjeno datoteko */
  async function postDownload(url, body, fallbackName) {
    const res = await fetch(url, { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify(body) });
    if (!res.ok) throw new Error(await apiError(res));
    const cd = res.headers.get("Content-Disposition") || "";
    const m = cd.match(/filename\*=UTF-8''([^;]+)/);
    const name = m ? decodeURIComponent(m[1]) : fallbackName;
    download(await res.blob(), name);
    return name;
  }
  const fmtSize = (b) => b >= 1048576 ? (b / 1048576).toFixed(1).replace(".", ",") + " MB" : Math.max(1, Math.round(b / 1024)) + " KB";

  // Status AI v glavi
  let aiMode = "demo", aiModel = "";
  function renderAiChip() {
    const chip = document.getElementById("ai-chip");
    if (!chip || aiMode !== "gemini") return;
    const fast = tierOf() === "paid";
    chip.innerHTML = `<span class="status-dot"></span><span>Pripravljeno · ${fast ? "hitri način" : "varčni način"}</span>`;
    chip.title = `Napredna AI obdelava je vklopljena – ${fast ? "hitri način (brez premorov)" : "varčni način (s kratkimi premori)"}.`;
    chip.classList.add("ai-on");
  }
  fetch("/api/status").then((r) => r.json()).then((s) => {
    aiMode = s.mode; aiModel = s.model || "";
    if (s.tier === "paid" || s.tier === "free") serverTier = s.tier;
    if (s.storageMode === "browser") storageMode = "browser";
    return ready.then(tierChanged);
  }).catch(() => { /* strežnik brez API – ostane demo */ });

  // ---------- AI analiza: povezava rezultata s projektom ----------
  const FIELD_MAP = {
    narocnik: ["narocnik", "Naročnik"],
    naslovNarocnika: ["naslov", "Naslov naročnika"],
    lokacijaObjekta: ["lokacija", "Lokacija objekta"],
    parcelnaStevilka: ["parcela", "Parcelna številka", true],
    katastrskaObcina: ["ko", "Katastrska občina", true],
    vrstaObjekta: ["objekt", "Vrsta objekta"],
    brutoTlorisnaPovrsina: ["povrsina", "Bruto tlorisna površina", true],
  };
  const norm = (s) => String(s).toLowerCase().replace(/m2\b/g, "m²").replace(/[\s.,]/g, "");

  /** Zapiše najdene podatke v projekt. Potrjenih polj nikoli ne prepiše – ob razliki označi Neskladje. */
  function applyExtraction(projectId, docName, data) {
    if (!state.fields[projectId]) state.fields[projectId] = [];
    const fields = state.fields[projectId];
    const out = { filled: 0, conflicts: [], same: 0 };
    Object.entries(FIELD_MAP).forEach(([k, [key, label, mono]]) => {
      const v = data[k] == null ? null : String(data[k]).trim();
      if (!v) return;
      // Dodatna zaščita: lastno podjetje ni naročnik, parcela mora biti številčna (npr. 412/3)
      if ((key === "narocnik" || key === "naslov") && /\binpro\s*group\b/i.test(v)) return;
      if (key === "parcela" && !/^\d{1,5}(\/\d{1,4})?(\s*,\s*\d{1,5}(\/\d{1,4})?)*$/.test(v)) return;
      let f = fields.find((x) => x.key === key);
      if (!f) { f = { key, label, value: "", mono: !!mono, source: "—", status: "Manjka" }; fields.push(f); }
      if (!f.value) {
        Object.assign(f, { value: v, source: docName, status: "Preveri" }); delete f.note; delete f.conflict; out.filled++;
      } else if (norm(f.value) === norm(v)) {
        out.same++;
      } else {
        f.status = "Neskladje"; f.conflict = v; f.conflictSource = docName;
        f.note = `Neskladje: ${f.value} (vir: ${f.source}) ali ${v} (vir: ${docName})`;
        out.conflicts.push(label);
      }
    });
    (data.manjkajociDokumenti || []).forEach((name) => {
      const list = state.checklist[projectId] || (state.checklist[projectId] = []);
      if (!list.some((c) => norm(c.label) === norm(name))) list.push({ label: name, done: false });
    });
    const p = project(projectId); if (p) p.updated = today();
    return out;
  }

  /** Ko v projektu ni več neskladij, se neskladni dokumenti označijo kot potrjeni. */
  function settleConflicts(projectId) {
    if (fieldsOf(projectId).some((f) => f.status === "Neskladje")) return 0;
    const docs = state.documents.filter((d) => d.project === projectId && d.status === "Neskladje");
    docs.forEach((d) => { d.status = "Potrjeno"; delete d.note; });
    return docs.length;
  }

  // Zaporedna vrsta analiz (1 naenkrat; premor samo v varčnem načinu)
  let chain = Promise.resolve();
  function analyseDoc(doc, onDone) {
    doc.status = "V obdelavi"; save();
    chain = chain.then(async () => {
      try {
        const res = await fetch("/api/extract", { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ fileId: doc.fileId, tier: tierOf() }) });
        if (!res.ok) throw new Error(await apiError(res));
        const r = await res.json();
        const fresh = state.documents.find((d) => d.id === doc.id) || doc;
        const found = Object.keys(FIELD_MAP).filter((k) => r.data[k] != null).length;
        let msg;
        if (fresh.project) {
          const out = applyExtraction(fresh.project, fresh.name, r.data);
          fresh.status = out.conflicts.length ? "Neskladje" : "Za pregled";
          fresh.note = out.conflicts.length ? "Neskladje v poljih: " + out.conflicts.join(", ") : (r.warning || undefined);
          msg = `${fresh.name}: najdenih podatkov ${found}` + (out.conflicts.length ? `, neskladja: ${out.conflicts.length}` : "");
        } else {
          fresh.status = "Za pregled"; msg = `${fresh.name}: analizirano – dodelite projekt.`;
        }
        if (r.warning) msg += " " + r.warning;
        fresh.analysis = { mode: r.mode, model: r.model, found, date: today() };
        save(); toast(msg, out_icon(r.mode));
      } catch (e) {
        const fresh = state.documents.find((d) => d.id === doc.id) || doc;
        fresh.status = "Napaka"; fresh.note = e.message; save();
        toast("Analiza ni uspela: " + e.message, "error");
      }
      if (onDone) onDone();
      if (tierOf() === "free") await new Promise((r) => setTimeout(r, 800));
    });
    return chain;
  }
  const out_icon = (mode) => mode === "gemini" ? "auto_awesome" : "science";

  window.INPRO = {
    uploadPdf, postDownload, fmtSize, applyExtraction, settleConflicts, analyseDoc, aiMode: () => aiMode,
    state, save, reset, esc, icon, page, param, today, eur, PAGES, badge, project, fieldsOf, checklistOf, completeness, counts,
    toast, modal, download, makePdf, demoDocPdf, ascii, refreshCounts, settingsDialog, tier: tierOf, setTier, depth: depthOf, setDepth,
    releaseUploads, confirmDelete, deleteDocuments, deleteEmails, deleteOffers, deleteProject, isArchived, archiveProject, unarchiveProject,
    storageMode: () => storageMode, getLocalFileBlob: idbGet, putLocalFileBlob: idbPut, deleteLocalFileBlob: idbDelete, clearBrowserTempStorage, revokeBlobUrl, ready,
  };

  ready.then(renderShell).then(() => {
    renderAiChip();
    // obvestilo po izbrisu podatkov (pogovorno okno, da uporabnik lahko prebere pot do kopije)
    let msg = null;
    try { msg = sessionStorage.getItem("inpro-reset-msg"); sessionStorage.removeItem("inpro-reset-msg"); } catch (e) { /* */ }
    if (msg) modal({ title: "Podatki so izbrisani", body: `<p style="overflow-wrap:anywhere">${esc(msg)}</p>`, actions: `<button class="btn btn-primary" data-close>V redu</button>` });
  });
})();
