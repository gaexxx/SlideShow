// excel-comune.js
// Usato da Schermo.html e Gestione.html.
// Permette di incollare in un campo il percorso di un Excel ("C:\cartella\Turni.xlsx",
// eventualmente seguito da "| NomeFoglio"). La pagina mostra il PDF che lo script
// ExcelPDF\Esporta-Excel-PDF.ps1 crea in ExcelPDF\PDF\ a ogni salvataggio, e scrive
// l'elenco degli Excel usati in ExcelPDF\excel-dai-video.txt, cosi' lo script sa cosa convertire.
(function (global) {
  "use strict";

  const EXCEL_RE = /\.(xlsx|xlsm|xlsb|xls)$/i;
  const LIST_URL = "http://localhost:48710/";   // stessa porta di Sorveglia-Excel.ps1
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

    // Da chiamare dopo ogni salvataggio. Se gli Excel usati sono cambiati, passa l'elenco a
  // Sorveglia-Excel.ps1 (sempre attivo su questo PC), che lo scrive in ExcelPDF\excel-dai-video.txt.
  // Restituisce: "unchanged" | "written" | "error"
  async function syncList(onStatus) {
    const lines = collectLines();
    const content = buildContent(lines);
    const last = localStorage.getItem(LIST_KEY);
    if (last === content || (last === null && !lines.length)) return "unchanged";
    try {
      const res = await fetch(LIST_URL, { method: "POST", body: content, signal: AbortSignal.timeout(5000) });
      if (!res.ok) throw new Error("HTTP " + res.status);
      localStorage.setItem(LIST_KEY, content);
      return "written";
    } catch (_) {
      if (onStatus) onStatus("Scene salvate, ma la conversione degli Excel non e' attiva: avvia ExcelPDF\\Installa.bat e salva di nuovo.", "#fca5a5");
      return "error";
    }
  }

  global.ExcelPdf = { parse, entry, pdfUrl, playable, syncList };
})(window);
