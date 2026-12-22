// excel-comune.js
// Usato da Schermo.html e Gestione.html.
// Permette di incollare in un campo il percorso di un Excel ("C:\cartella\Turni.xlsx",
// eventualmente seguito da "| NomeFoglio"). La pagina mostra il PDF che lo script
// ExcelPDF\Esporta-Excel-PDF.ps1 crea in ExcelPDF\PDF\ a ogni salvataggio, e scrive
// l'elenco degli Excel usati in ExcelPDF\excel-dai-video.txt, cosi' lo script sa cosa convertire.
(function (global) {
  "use strict";

  const EXCEL_RE = /\.(xlsx|xlsm|xlsb|xls)$/i;
  const LIST_FILE = "excel-dai-video.txt";
  const LIST_KEY = "tv_rotator_excel_list_written";
  const URLS_PREFIX = "tv_rotator_urls_v1_";
  const SCENES_KEY = "tv_rotator_scenes_v1";

  function stripQuotes(value) {
    return String(value || "").trim()
      .replace(/^["'\u201c\u201d\u2018\u2019]+|["'\u201c\u201d\u2018\u2019]+$/g, "")
      .trim();
  }

  // Restituisce { path, sheet } se il testo e' un file Excel, altrimenti null
  function parse(raw) {
    const s = String(raw || "").trim();
    if (!s) return null;
    const parts = s.split("|");
    let path = stripQuotes(parts[0]);
    const sheet = parts.length > 1 ? stripQuotes(parts.slice(1).join("|")) : "";
    if (/^file:\/\/\//i.test(path)) {
      try { path = decodeURI(path.replace(/^file:\/\/\//i, "")).replace(/%23/g, "#").replace(/\//g, "\\"); } catch (_) {}
    }
    if (!EXCEL_RE.test(path.split(/[?#]/)[0])) return null;
    return { path, sheet };
  }

  // Forma salvata e mostrata nei campi
  function entry(x) {
    return x.sheet ? `${x.path} | ${x.sheet}` : x.path;
  }

  // Stesse regole di Pulisci-Nome nello script PowerShell
  function cleanName(s) {
    return s.replace(/[\\/:*?"<>|]/g, "_").trim().replace(/\.+$/, "");
  }

  // Percorso del PDF corrispondente, relativo alla cartella SlideShow
  function pdfUrl(x) {
    let name;
    if (/^https?:\/\//i.test(x.path)) {
      name = x.path.split(/[?#]/)[0].split("/").pop();
      try { name = decodeURIComponent(name); } catch (_) {}
    } else {
      name = x.path.split(/[\\/]/).pop();
    }
    name = name.replace(/\.[^.]*$/, "");
    if (x.sheet) name += " - " + x.sheet;
    return "./ExcelPDF/PDF/" + encodeURIComponent(cleanName(name)) + ".pdf#toolbar=0&navpanes=0&scrollbar=0&view=Fit";
  }

  // Se il valore e' un Excel restituisce il PDF da mostrare, altrimenti il valore com'e'
  function playable(value) {
    const x = parse(value);
    return x ? pdfUrl(x) : value;
  }

  // ---------- Elenco degli Excel usati da tutti gli spazi ----------
  function collectLines() {
    const lines = new Set();
    const add = (arr) => {
      if (!Array.isArray(arr)) return;
      for (const v of arr) {
        const x = parse(v);
        if (x) lines.add(x.sheet ? `"${x.path}" | ${x.sheet}` : `"${x.path}"`);
      }
    };
    let scenes = null;
    try { scenes = JSON.parse(localStorage.getItem(SCENES_KEY) || "null"); } catch (_) {}
    if (Array.isArray(scenes)) {
      // Scene: tutti gli spazi di tutte le scene
      for (const sc of scenes) {
        if (sc && Array.isArray(sc.spaces)) sc.spaces.forEach((sp) => add(sp && sp.urls));
      }
    } else {
      // Versione precedente senza scene
      for (let i = 0; i < localStorage.length; i++) {
        const key = localStorage.key(i);
        if (!key || !key.startsWith(URLS_PREFIX)) continue;
        try { add(JSON.parse(localStorage.getItem(key))); } catch (_) {}
      }
    }
    return Array.from(lines).sort();
  }

  function buildContent(lines) {
    return [
      "# Scritto in automatico da Schermo.html e Gestione.html: non modificarlo a mano.",
      "# Per aggiungere Excel a mano usa excel-da-convertire.txt.",
      ...lines
    ].join("\r\n") + "\r\n";
  }

  // ---------- Memorizza la cartella ExcelPDF scelta (IndexedDB) ----------
  function idb() {
    return new Promise((resolve, reject) => {
      const req = indexedDB.open("tv_rotator", 1);
      req.onupgradeneeded = () => req.result.createObjectStore("handles");
      req.onsuccess = () => resolve(req.result);
      req.onerror = () => reject(req.error);
    });
  }
  async function idbGet(key) {
    const db = await idb();
    return new Promise((resolve) => {
      const r = db.transaction("handles").objectStore("handles").get(key);
      r.onsuccess = () => resolve(r.result || null);
      r.onerror = () => resolve(null);
    });
  }
  async function idbSet(key, value) {
    const db = await idb();
    return new Promise((resolve, reject) => {
      const tx = db.transaction("handles", "readwrite");
      tx.objectStore("handles").put(value, key);
      tx.oncomplete = () => resolve();
      tx.onerror = () => reject(tx.error);
    });
  }

  async function getFolder(onStatus) {
    if (!global.showDirectoryPicker) throw new Error("nosupport");
    let dir = null;
    try { dir = await idbGet("excelpdf-dir"); } catch (_) {}
    if (dir) {
      let perm = await dir.queryPermission({ mode: "readwrite" });
      if (perm !== "granted") perm = await dir.requestPermission({ mode: "readwrite" });
      if (perm === "granted") return dir;
    }
    if (onStatus) onStatus("Scegli la cartella ExcelPDF (serve solo la prima volta).", "#fcd34d");
    let picked = await global.showDirectoryPicker({ id: "excelpdf", mode: "readwrite" });
    if (picked.name.toLowerCase() !== "excelpdf") {
      // ha scelto la cartella SlideShow: prende ExcelPDF al suo interno
      try { picked = await picked.getDirectoryHandle("ExcelPDF"); }
      catch (_) { throw new Error("wrongdir"); }
    }
    try { await idbSet("excelpdf-dir", picked); } catch (_) {}
    return picked;
  }

  function download(content) {
    const a = document.createElement("a");
    a.href = URL.createObjectURL(new Blob([content], { type: "text/plain" }));
    a.download = LIST_FILE;
    document.body.appendChild(a);
    a.click();
    setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 1000);
  }

  // Da chiamare dopo ogni salvataggio (dentro il clic, perche' il browser chiede il permesso).
  // Restituisce: "unchanged" | "written" | "downloaded" | "error"
  async function syncList(onStatus) {
    const content = buildContent(collectLines());
    if (localStorage.getItem(LIST_KEY) === content) return "unchanged";
    try {
      const dir = await getFolder(onStatus);
      const fh = await dir.getFileHandle(LIST_FILE, { create: true });
      const w = await fh.createWritable();
      await w.write(content);
      await w.close();
      localStorage.setItem(LIST_KEY, content);
      return "written";
    } catch (err) {
      if (err && err.message === "wrongdir") {
        if (onStatus) onStatus("Quella non e' la cartella ExcelPDF: riprova salvando di nuovo.", "#fca5a5");
        return "error";
      }
      if (err && err.name === "AbortError") {
        if (onStatus) onStatus("Cartella non scelta: l'Excel non verra' convertito finche' non salvi di nuovo.", "#fca5a5");
        return "error";
      }
      // Browser senza accesso alle cartelle: scarica il file da spostare a mano
      download(content);
      localStorage.setItem(LIST_KEY, content);
      if (onStatus) onStatus(`Sposta il file ${LIST_FILE} appena scaricato nella cartella ExcelPDF.`, "#fcd34d");
      return "downloaded";
    }
  }

  global.ExcelPdf = { parse, entry, pdfUrl, playable, syncList };
})(window);
