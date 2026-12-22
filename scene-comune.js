// scene-comune.js
// Usato da Schermo.html e Gestione.html.
// Contiene: le regole per gli indirizzi, il salvataggio delle scene e l'editor delle scene.
//
// Una scena = una disposizione (1, 2 o 4 spazi) + una durata in secondi + per ogni spazio
// una lista di massimo 5 cose da mostrare a rotazione. Le scene si alternano in ordine.
(function (global) {
  "use strict";

  const KEY_SCENES = "tv_rotator_scenes_v1";
  const LAYOUTS = { "1": 1, "2v": 2, "2h": 2, "4": 4 };   // disposizione -> spazi visibili
  const LAYOUT_NAMES = { "1": "1 spazio", "2v": "2 affiancati", "2h": "2 sopra e sotto", "4": "4 spazi" };
  const MAX_SPACES = 4;
  const MAX_URLS = 5;
  const MIN_SECONDS = 3;
  const MAX_SECONDS = 3600;
  const DEFAULT_SECONDS = 15;          // secondi per ogni cosa dentro uno spazio
  const DEFAULT_SCENE_SECONDS = 60;    // durata di una scena
  const MAX_SCENE_SECONDS = 86400;
  const DEFAULT_URLS = [
    "./locandina.pdf#toolbar=0&navpanes=0&view=FitH",
    "https://meteo.it"
  ];

  // ---------- Indirizzi ----------
  function stripOuterQuotes(value) {
    let s = String(value || "").trim();
    if (s.length >= 2) {
      const pairs = [['"', '"'], ["'", "'"], ["\u201c", "\u201d"], ["\u2018", "\u2019"]];
      for (const [open, close] of pairs) {
        if (s.startsWith(open) && s.endsWith(close)) {
          s = s.slice(1, -1).trim();
          break;
        }
      }
    }
    return s.replace(/^["'\u201c\u2018]+|["'\u201d\u2019]+$/g, "").trim();
  }

  function normalizeUrl(raw) {
    const excel = global.ExcelPdf && ExcelPdf.parse(raw);
    if (excel) return ExcelPdf.entry(excel); // Excel: si salva il percorso, si mostra il PDF
    const clean = stripOuterQuotes(raw);
    if (!clean || clean.startsWith("#")) return "";
    if (/^[a-zA-Z]:[\\/]/.test(clean)) {                 // C:\cartella\file.pdf
      const encoded = encodeURI(clean.replace(/\\/g, "/")).replace(/#/g, "%23");
      return `file:///${encoded}`;
    }
    if (/^\\\\[^\\]/.test(clean)) {                       // \\server\cartella\file.pdf
      const encoded = encodeURI(clean.replace(/\\/g, "/").replace(/^\/+/, "")).replace(/#/g, "%23");
      return `file://${encoded}`;
    }
    if (/^file:\/\//i.test(clean)) return clean.replace(/\\/g, "/");
    if (/^www\./i.test(clean)) return `https://${clean}`;
    return clean;
  }

  // Mostra i file locali come percorso Windows leggibile
  function displayUrl(url) {
    const m = /^file:\/\/\/([a-zA-Z]:\/.*)$/i.exec(url || "");
    if (!m) return url || "";
    try { return decodeURI(m[1].replace(/%23/g, "#")).replace(/\//g, "\\"); } catch (_) { return url; }
  }

  function clampNumber(value, def, min, max) {
    const n = Math.round(Number(value));
    if (!Number.isFinite(n) || String(value).trim() === "") return def;
    return Math.min(max, Math.max(min, n));
  }

  // ---------- Salvataggio ----------
  function storageGet(key) {
    try { return localStorage.getItem(key); } catch (_) { return null; }
  }
  function storageSet(key, value) {
    try { localStorage.setItem(key, value); return true; } catch (_) { return false; }
  }

  function cleanSpace(sp) {
    const urls = Array.isArray(sp && sp.urls) ? sp.urls.map(normalizeUrl).filter(Boolean).slice(0, MAX_URLS) : [];
    return { urls, seconds: clampNumber(sp && sp.seconds, DEFAULT_SECONDS, MIN_SECONDS, MAX_SECONDS) };
  }

  function cleanScene(sc, i) {
    const layout = sc && LAYOUTS[sc.layout] ? sc.layout : "4";
    const spaces = [];
    for (let k = 0; k < MAX_SPACES; k++) spaces.push(cleanSpace(sc && Array.isArray(sc.spaces) ? sc.spaces[k] : null));
    const name = String((sc && sc.name) || "").trim() || `Scena ${i + 1}`;
    return {
      name,
      layout,
      duration: clampNumber(sc && sc.duration, DEFAULT_SCENE_SECONDS, MIN_SECONDS, MAX_SCENE_SECONDS),
      spaces
    };
  }

  // Prima versione senza scene: le 4 liste e la disposizione diventano la "Scena 1"
  function fromOldSettings() {
    const spaces = [];
    for (let n = 1; n <= MAX_SPACES; n++) {
      let urls = [];
      try {
        const saved = JSON.parse(storageGet(`tv_rotator_urls_v1_video${n}`) || "null");
        if (Array.isArray(saved)) urls = saved;
      } catch (_) {}
      const sec = storageGet(`tv_rotator_seconds_v1_video${n}`);
      spaces.push({ urls: urls.length ? urls : DEFAULT_URLS.slice(), seconds: sec === null ? DEFAULT_SECONDS : sec });
    }
    const layout = storageGet("tv_rotator_layout_v1");
    return [cleanScene({ name: "Scena 1", layout: LAYOUTS[layout] ? layout : "4", duration: DEFAULT_SCENE_SECONDS, spaces }, 0)];
  }

  function loadScenes() {
    try {
      const saved = JSON.parse(storageGet(KEY_SCENES) || "null");
      if (Array.isArray(saved) && saved.length) return saved.map(cleanScene);
    } catch (_) {}
    return fromOldSettings();
  }

  function saveScenes(scenes) {
    return storageSet(KEY_SCENES, JSON.stringify(scenes.map(cleanScene)));
  }

  function blankScene(i) {
    return cleanScene({ name: `Scena ${i + 1}`, layout: "1", duration: DEFAULT_SCENE_SECONDS, spaces: [] }, i);
  }

  // ---------- Editor delle scene ----------
  // Disegna l'editor dentro "container". Le modifiche restano in una bozza finche' non si chiama read().
  function createEditor(container) {
    let draft = [];       // scene in modifica; ogni spazio tiene il testo dei 5 campi cosi' come scritto
    let selected = 0;
    let dirty = false;

    const esc = (s) => String(s).replace(/&/g, "&amp;").replace(/"/g, "&quot;").replace(/</g, "&lt;");

    function toDraft(scenes) {
      return scenes.map((sc) => ({
        name: sc.name,
        layout: sc.layout,
        duration: sc.duration,
        spaces: sc.spaces.map((sp) => ({
          fields: Array.from({ length: MAX_URLS }, (_, i) => displayUrl(sp.urls[i] || "")),
          seconds: sp.seconds
        }))
      }));
    }

    function render() {
      if (selected >= draft.length) selected = draft.length - 1;
      const sc = draft[selected];
      const visible = LAYOUTS[sc.layout];
      const many = draft.length > 1;

      container.innerHTML = `
        <div class="scene-tabs">
          ${draft.map((s, i) => `
            <button type="button" class="scene-tab${i === selected ? " selected" : ""}" data-tab="${i}">
              <span class="mini l${s.layout}">${"<i></i>".repeat(LAYOUTS[s.layout])}</span>${esc(s.name)}
            </button>`).join("")}
          <button type="button" class="scene-tab add" data-act="add">+ Nuova scena</button>
        </div>

        <div class="scene-head">
          <label>Nome <input type="text" class="scene-name" value="${esc(sc.name)}"></label>
          <label>Durata della scena (secondi)
            <input type="number" class="scene-duration" min="${MIN_SECONDS}" max="${MAX_SCENE_SECONDS}" value="${sc.duration}"${many ? "" : " disabled"}>
          </label>
          <span class="scene-note">${many ? "" : "Con una sola scena resta sempre visibile."}</span>
          <div class="scene-actions">
            <button type="button" class="action" data-act="left"${selected === 0 ? " disabled" : ""} title="Sposta prima">&#9664;</button>
            <button type="button" class="action" data-act="right"${selected === draft.length - 1 ? " disabled" : ""} title="Sposta dopo">&#9654;</button>
            <button type="button" class="action" data-act="dup">Duplica</button>
            <button type="button" class="action danger" data-act="del"${many ? "" : " disabled"}>Elimina scena</button>
          </div>
        </div>

        <div class="layout-choice">
          <span>Disposizione:</span>
          ${Object.keys(LAYOUTS).map((l) => `
            <button type="button" data-layout="${l}" class="${l === sc.layout ? "selected" : ""}">
              <span class="mini l${l}">${"<i></i>".repeat(LAYOUTS[l])}</span>${LAYOUT_NAMES[l]}
            </button>`).join("")}
        </div>

        <div class="space-editors layout-${sc.layout}">
          ${sc.spaces.slice(0, visible).map((sp, k) => `
            <section class="space-editor">
              <h4>Spazio ${k + 1}${visible === 1 ? "" : ` <small>(${spaceWhere(sc.layout, k)})</small>`}</h4>
              ${sp.fields.map((v, i) => `
                <label class="url-field"><span>${i + 1}</span>
                  <input class="url-input" data-space="${k}" data-field="${i}" type="text" spellcheck="false" autocomplete="off"
                    placeholder="${i === 0 ? "https://... oppure C:\\cartella\\file.pdf" : "(vuoto = non usato)"}" value="${esc(v)}">
                </label>`).join("")}
              <label class="interval-box">Secondi per ogni elemento:
                <input class="seconds-input" data-space="${k}" type="number" min="${MIN_SECONDS}" max="${MAX_SECONDS}" value="${sp.seconds}">
              </label>
            </section>`).join("")}
        </div>`;
    }

    function spaceWhere(layout, k) {
      if (layout === "2v") return ["sinistra", "destra"][k];
      if (layout === "2h") return ["sopra", "sotto"][k];
      return ["in alto a sinistra", "in alto a destra", "in basso a sinistra", "in basso a destra"][k];
    }

    // le modifiche scritte vanno subito nella bozza
    container.addEventListener("input", (e) => {
      const sc = draft[selected];
      const t = e.target;
      dirty = true;
      if (t.classList.contains("scene-name")) {
        sc.name = t.value;
        const tab = container.querySelector(`.scene-tab[data-tab="${selected}"]`);
        if (tab) tab.lastChild.textContent = t.value || `Scena ${selected + 1}`;
      } else if (t.classList.contains("scene-duration")) {
        sc.duration = t.value;
      } else if (t.classList.contains("url-input")) {
        sc.spaces[Number(t.dataset.space)].fields[Number(t.dataset.field)] = t.value;
      } else if (t.classList.contains("seconds-input")) {
        sc.spaces[Number(t.dataset.space)].seconds = t.value;
      }
    });

    container.addEventListener("click", (e) => {
      const b = e.target.closest("button");
      if (!b || b.disabled) return;
      if (b.dataset.tab !== undefined) { selected = Number(b.dataset.tab); render(); return; }
      if (b.dataset.layout) { draft[selected].layout = b.dataset.layout; dirty = true; render(); return; }
      const act = b.dataset.act;
      if (!act) return;
      dirty = true;
      if (act === "add") {
        draft.push(toDraft([blankScene(draft.length)])[0]);
        selected = draft.length - 1;
      } else if (act === "dup") {
        const copy = JSON.parse(JSON.stringify(draft[selected]));
        copy.name = `${draft[selected].name} (copia)`;
        draft.splice(selected + 1, 0, copy);
        selected++;
      } else if (act === "del") {
        if (draft.length > 1 && confirmDelete(draft[selected].name)) {
          draft.splice(selected, 1);
          selected = Math.max(0, selected - 1);
        }
      } else if (act === "left" && selected > 0) {
        [draft[selected - 1], draft[selected]] = [draft[selected], draft[selected - 1]];
        selected--;
      } else if (act === "right" && selected < draft.length - 1) {
        [draft[selected + 1], draft[selected]] = [draft[selected], draft[selected + 1]];
        selected++;
      }
      render();
    });

    // conferma dentro la pagina (niente finestre del browser)
    let pendingDelete = null;
    function confirmDelete(name) {
      if (pendingDelete === selected) { pendingDelete = null; return true; }
      pendingDelete = selected;
      setTimeout(() => {
        const btn = container.querySelector('[data-act="del"]');
        if (btn) btn.textContent = `Clic di nuovo per eliminare "${name}"`;
      }, 0);
      setTimeout(() => { if (pendingDelete !== null) { pendingDelete = null; render(); } }, 4000);
      return false;
    }

    return {
      load(scenes, selectIndex) {
        draft = toDraft(scenes);
        selected = Math.min(Math.max(0, selectIndex || 0), draft.length - 1);
        dirty = false;
        pendingDelete = null;
        render();
      },
      // restituisce le scene pulite, pronte da salvare
      read() {
        return draft.map((sc, i) => cleanScene({
          name: sc.name,
          layout: sc.layout,
          duration: sc.duration,
          spaces: sc.spaces.map((sp) => ({ urls: sp.fields, seconds: sp.seconds }))
        }, i));
      },
      get selected() { return selected; },
      get dirty() { return dirty; },
      set dirty(v) { dirty = !!v; }
    };
  }

  global.Scene = {
    KEY_SCENES, LAYOUTS, MAX_SPACES,
    normalizeUrl, displayUrl, loadScenes, saveScenes, createEditor
  };
})(window);
