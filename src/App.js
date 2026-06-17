import "./FTAutoFiller.css";
import { useState, useRef, useCallback } from "react";
import * as XLSX from "xlsx";

// ─── UTILS ────────────────────────────────────────────────────────────────────
function formatDate(v) {
  if (!v) return "";
  if (v instanceof Date) {
    const d = new Date(v.getTime() - v.getTimezoneOffset() * 60000);
    return d.toISOString().slice(0, 10);
  }
  const s = String(v).trim();
  if (/^\d{4}-\d{2}-\d{2}$/.test(s)) return s;
  if (/^\d{2}-\d{2}-\d{4}$/.test(s))
    return `${s.slice(6)}-${s.slice(3, 5)}-${s.slice(0, 2)}`;
  if (/^\d{5}$/.test(s)) {
    const d = new Date(Math.round((Number(s) - 25569) * 86400 * 1000));
    return d.toISOString().slice(0, 10);
  }
  const d = new Date(s);
  if (!isNaN(d)) {
    const fixed = new Date(d.getTime() - d.getTimezoneOffset() * 60000);
    return fixed.toISOString().slice(0, 10);
  }
  return s;
}

function extractDimension(pn) {
  const parts = pn.split("|");
  if (parts.length >= 6) {
    const seg = parts[5].trim();
    if (seg !== "1x1" && /^\d+x\d+$/i.test(seg)) return seg;
  }
  for (const s of parts) {
    const t = s.trim();
    if (t !== "1x1" && /^\d+x\d+$/i.test(t)) return t;
  }
  return "1x1";
}

function extractPublisherFromPlacement(pn) {
  if (!pn.includes("|")) return "";
  return pn.split("|")[1]?.trim() || "";
}

function nonCheilKey(pn) {
  return String(pn).toLowerCase().replace(/[ _]/g, "");
}
function cheilKey(pn) {
  const parts = pn.split("|");
  if (parts.length < 6) return pn.toLowerCase().trim();
  return parts
    .filter((_, i) => i !== 5)
    .join("|")
    .toLowerCase()
    .trim();
}
function isCheil(pn) {
  const parts = pn.split("|");
  if (parts.length < 6) return false;
  const seg = parts[5].trim();
  if (!seg) return false;
  if (/^(\d+)x(\d+)$/i.test(seg)) return true;
  return /selfie|camera|bespoke/i.test(seg);
}

function xmlEsc(s) {
  return String(s ?? "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

// ─── PUBLISHER RESOLUTION ─────────────────────────────────────────────────────
function getCandidates(query, siteList) {
  if (!query?.trim()) return [];
  const q = query.trim().toLowerCase();
  const asNum = parseInt(q, 10);
  if (!isNaN(asNum) && String(asNum) === q) {
    const byId = siteList.filter((s) => s.id === asNum);
    if (byId.length) return byId;
  }
  const results = [],
    seen = new Set();
  for (const s of siteList) {
    if (s.name.toLowerCase().includes(q) && !seen.has(s.id)) {
      seen.add(s.id);
      results.push(s);
    }
  }
  if (!results.length) {
    for (let len = q.length - 1; len >= 3; len--) {
      const tok = q.slice(0, len);
      for (const s of siteList) {
        if (!seen.has(s.id) && s.name.toLowerCase().includes(tok)) {
          seen.add(s.id);
          results.push(s);
        }
      }
      if (results.length) break;
    }
  }
  results.sort((a, b) => {
    const an = a.name.toLowerCase(),
      bn = b.name.toLowerCase();
    const aEx = an === q || an.startsWith(q + " (") ? 0 : 1;
    const bEx = bn === q || bn.startsWith(q + " (") ? 0 : 1;
    if (aEx !== bEx) return aEx - bEx;
    return (
      (/\bin[\s(]/i.test(a.name) ? 0 : 1) - (/\bin[\s(]/i.test(b.name) ? 0 : 1)
    );
  });
  return results;
}

function pickBest(candidates) {
  if (!candidates.length) return null;
  return candidates.find((s) => /\bin[\s(]/i.test(s.name)) || candidates[0];
}

// ─── READ FILE ────────────────────────────────────────────────────────────────
async function readXlsx(file) {
  return new Promise((res, rej) => {
    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        const buf = e.target.result;
        const wb = XLSX.read(buf, { type: "array", cellDates: true });
        const sheets = {};
        wb.SheetNames.forEach((n) => {
          sheets[n] = XLSX.utils.sheet_to_json(wb.Sheets[n], {
            header: 1,
            defval: "",
          });
        });
        res({ sheets, rawBuf: buf });
      } catch (err) {
        rej(err);
      }
    };
    reader.onerror = rej;
    reader.readAsArrayBuffer(file);
  });
}

// ─── PREREQ PARSERS ───────────────────────────────────────────────────────────
function parsePrereq(sheets) {
  const ws = Object.values(sheets)[0];
  if (!ws || ws.length < 2) return { placements: [], fmt: "unknown" };
  const maxScan = Math.min(30, ws.length);
  let hasPN = false,
    urlCol = -1;
  for (let r = 0; r < maxScan; r++)
    for (let c = 0; c < Math.min(20, (ws[r] || []).length); c++) {
      const cv = String(ws[r][c] || "")
        .toLowerCase()
        .trim();
      if (cv.includes("placement name") || cv === "placement") hasPN = true;
      if (cv.includes("http") && urlCol < 0) urlCol = c;
    }
  if (!hasPN && urlCol >= 0) return parseMergedFormat(ws, urlCol);
  for (let r = 0; r < maxScan; r++)
    for (let c = 0; c < Math.min(20, (ws[r] || []).length); c++) {
      const cv = String(ws[r][c] || "")
        .toLowerCase()
        .trim();
      if (cv.includes("placement name") || cv === "placement") {
        const nonEmpty = ws[r].filter((x) => String(x).trim()).length;
        return nonEmpty >= 3
          ? parseColumnFormat(ws, r, c)
          : parseVerticalFormat(ws);
      }
    }
  return parseMediaPlanFormat(ws);
}

function parseColumnFormat(ws, hdrRow, pnCol) {
  let pubCol = -1,
    lpCol = -1,
    sdCol = -1,
    edCol = -1,
    campSD = "",
    campED = "";
  for (let c = 0; c < Math.min(20, (ws[hdrRow] || []).length); c++) {
    const h = String(ws[hdrRow][c] || "")
      .toLowerCase()
      .trim();
    if ((h.includes("publisher") || h === "site") && pubCol < 0) pubCol = c;
    if (
      (h.includes("landing") || h.includes("click") || h.includes("url")) &&
      lpCol < 0
    )
      lpCol = c;
    if (h.includes("start") && h.includes("date")) sdCol = c;
    if (h.includes("end") && h.includes("date")) edCol = c;
  }
  for (let r = 0; r < hdrRow; r++) {
    const k = String(ws[r][0] || ws[r][1] || "")
      .toLowerCase()
      .replace(/[\s_]/g, "");
    if (k.includes("startdate") && !campSD)
      campSD = formatDate(ws[r][1] || ws[r][2]);
    if (k.includes("enddate") && !campED)
      campED = formatDate(ws[r][1] || ws[r][2]);
  }
  const placements = [];
  for (let r = hdrRow + 1; r < ws.length; r++) {
    const pn = String(ws[r][pnCol] || "").trim();
    if (!pn) continue;
    placements.push({
      pn,
      pub: pubCol >= 0 ? String(ws[r][pubCol] || "").trim() : "",
      lp: lpCol >= 0 ? String(ws[r][lpCol] || "").trim() : "",
      sd: sdCol >= 0 && ws[r][sdCol] ? formatDate(ws[r][sdCol]) : campSD,
      ed: edCol >= 0 && ws[r][edCol] ? formatDate(ws[r][edCol]) : campED,
    });
  }
  return { placements, fmt: "column" };
}

function parseVerticalFormat(ws) {
  let campSD = "",
    campED = "",
    curPN = "",
    curLP = "",
    curPub = "";
  const placements = [];
  for (const row of ws) {
    const k = String(row[0] || row[1] || "")
      .toLowerCase()
      .trim();
    const v = String(row[1] || row[2] || "").trim();
    if (!campSD && k.includes("start") && k.includes("date"))
      campSD = formatDate(row[1] || row[2]);
    if (!campED && k.includes("end") && k.includes("date"))
      campED = formatDate(row[1] || row[2]);
    if (k.includes("placement name") || k === "placement") {
      if (curPN)
        placements.push({
          pn: curPN,
          pub: curPub,
          lp: curLP,
          sd: campSD,
          ed: campED,
        });
      curPN = v;
      curLP = "";
      curPub = "";
    } else if (
      (k.includes("landing") || k.includes("click") || k.includes("url")) &&
      curPN
    ) {
      curLP = v;
    } else if ((k.includes("publisher") || k === "site") && curPN) {
      curPub = v;
    }
  }
  if (curPN)
    placements.push({
      pn: curPN,
      pub: curPub,
      lp: curLP,
      sd: campSD,
      ed: campED,
    });
  return { placements, fmt: "vertical" };
}

function parseMergedFormat(ws, urlCol) {
  const pubCol = Math.max(0, urlCol - 2),
    adTypeCol = pubCol + 1;
  const placements = [];
  let lastPub = "";
  for (const row of ws) {
    const pubV = String(row[pubCol] || "").trim();
    if (pubV) lastPub = pubV;
    const adT = String(row[adTypeCol] || "").trim();
    const lpV = String(row[urlCol] || "").trim();
    if (!adT || !lpV || !lpV.toLowerCase().includes("http")) continue;
    placements.push({
      pn: `${lastPub}_${adT.replace(/[\s-]/g, "")}_Tracker`,
      pub: lastPub,
      lp: lpV,
      sd: "",
      ed: "",
    });
  }
  return { placements, fmt: "merged" };
}

function parseMediaPlanFormat(ws) {
  let hdrRow = -1,
    pubCol = -1,
    adTypeCol = -1,
    lpCol = -1,
    sdCol = -1,
    edCol = -1;
  for (let r = 0; r < Math.min(20, ws.length); r++) {
    let foundPub = false;
    for (let c = 0; c < Math.min(20, (ws[r] || []).length); c++) {
      const h = String(ws[r][c] || "")
        .toLowerCase()
        .trim();
      if (
        (h.includes("publisher") || h === "site" || h === "media owner") &&
        pubCol < 0
      ) {
        pubCol = c;
        foundPub = true;
        hdrRow = r;
      }
      if (
        (h.includes("ad type") ||
          h.includes("adtype") ||
          h.includes("ad unit") ||
          h.includes("format")) &&
        adTypeCol < 0
      )
        adTypeCol = c;
      if (
        (h.includes("landing") || h.includes("click") || h.includes("url")) &&
        lpCol < 0
      )
        lpCol = c;
      if (h.includes("start") && h.includes("date")) sdCol = c;
      if (h.includes("end") && h.includes("date")) edCol = c;
    }
    if (foundPub && adTypeCol >= 0) break;
  }
  if (hdrRow < 0 || pubCol < 0 || adTypeCol < 0)
    return { placements: [], fmt: "unknown" };
  let campSD = "",
    campED = "";
  for (let r = 0; r < hdrRow; r++) {
    const k = String(ws[r][0] || ws[r][1] || "")
      .toLowerCase()
      .replace(/[\s_]/g, "");
    if (k.includes("startdate") && !campSD)
      campSD = formatDate(ws[r][1] || ws[r][2]);
    if (k.includes("enddate") && !campED)
      campED = formatDate(ws[r][1] || ws[r][2]);
  }
  const placements = [];
  for (let r = hdrRow + 1; r < ws.length; r++) {
    const pub = String(ws[r][pubCol] || "").trim();
    const adT = String(ws[r][adTypeCol] || "").trim();
    if (!pub || !adT) continue;
    placements.push({
      pn: `${pub}_${adT.replace(/[\s-]/g, "")}_Tracker`,
      pub,
      lp: lpCol >= 0 ? String(ws[r][lpCol] || "").trim() : "",
      sd: sdCol >= 0 && ws[r][sdCol] ? formatDate(ws[r][sdCol]) : campSD,
      ed: edCol >= 0 && ws[r][edCol] ? formatDate(ws[r][edCol]) : campED,
    });
  }
  return { placements, fmt: "mediaPlan" };
}

function parseDentsuPrereq(sheets) {
  const placements = [];
  for (const [sheetType, isTag] of [
    ["Tag Requirement", true],
    ["Tracker Requirement", false],
  ]) {
    const ws = sheets[sheetType];
    if (!ws) continue;
    let hdrRow = -1;
    for (let r = 0; r < Math.min(10, ws.length); r++) {
      if (
        String(ws[r][0] || "")
          .toLowerCase()
          .includes("publisher")
      ) {
        hdrRow = r;
        break;
      }
    }
    if (hdrRow < 0) continue;
    let campSD = "",
      campED = "";
    for (let r = 0; r < hdrRow; r++) {
      const k = String(ws[r][0] || "")
        .toLowerCase()
        .replace(/[\s_]/g, "");
      if (k.includes("startdate") && !campSD) campSD = formatDate(ws[r][1]);
      if (k.includes("enddate") && !campED) campED = formatDate(ws[r][1]);
    }
    for (let r = hdrRow + 1; r < ws.length; r++) {
      const pn = String(ws[r][1] || "").trim();
      if (!pn) continue;
      placements.push({
        pn,
        pub: String(ws[r][0] || "").trim(),
        lp: String(ws[r][isTag ? 4 : 3] || "").trim(),
        sd: campSD,
        ed: campED,
        placType: isTag ? "HTML" : "Pixel",
        dim: isTag ? String(ws[r][2] || "").trim() || "1x1" : "1x1",
      });
    }
  }
  return placements;
}

// ─── FT SHEET PARSER ──────────────────────────────────────────────────────────
function parseFTSheet(sheets) {
  const importSheet = sheets["Import"];
  if (!importSheet) return null;

  const sitesSheet = sheets["Site Lookups"];
  const siteList = [];
  if (sitesSheet)
    for (let r = 1; r < sitesSheet.length; r++) {
      const name = String(sitesSheet[r][0] || "").trim();
      const id = Number(sitesSheet[r][1]);
      if (name) siteList.push({ name, id: isNaN(id) ? 0 : id });
    }

  const HDR_IDX = 9,
    TMPL_IDX = 10,
    DATA_IDX = 11;
  const hdrRow = importSheet[HDR_IDX] || [];
  const tmplRow = importSheet[TMPL_IDX] || [];

  const cols = {};
  hdrRow.forEach((h, i) => {
    const lh = String(h).toLowerCase().trim();
    if (lh === "site_id") cols.siteID = i;
    if (lh === "placement_id") cols.placID = i;
    if (lh === "site") cols.site = i;
    if (lh === "placement") cols.pn = i;
    if (lh === "dimensions") cols.dim = i;
    if (lh === "start_date") cols.sd = i;
    if (lh === "end_date") cols.ed = i;
    if (lh === "placement_type") cols.type = i;
    if (lh === "status") cols.status = i;
    if (lh === "hidden") cols.hidden = i;
    if (lh === "stopped") cols.stopped = i;
    if (lh === "booked_units") cols.booked = i;
    if (lh === "clicktag_1") cols.ct = i;
  });

  // col index → Excel letter
  const colLetter = (n) => {
    let s = "";
    n++;
    while (n > 0) {
      n--;
      s = String.fromCharCode(65 + (n % 26)) + s;
      n = Math.floor(n / 26);
    }
    return s;
  };

  const sdLetter = cols.sd !== undefined ? colLetter(cols.sd) : "F";
  const edLetter = cols.ed !== undefined ? colLetter(cols.ed) : "G";

  // In parseFTSheet, replace the outRowIdx calculation with this:
  // Instead of scanning the parsed AOA (which XLSX.js may report blank rows
  // as having length but no real placement data), we now rely ONLY on
  // existNonCheil/existCheil — i.e. count of actual placement names found.
  // outRowIdx = DATA_IDX + number of real existing placements (compact, no gaps)

  let outRowIdx = DATA_IDX;
  let realDataRowCount = 0;
  for (let r = DATA_IDX; r < importSheet.length; r++) {
    const row = importSheet[r] || [];
    const pn = cols.pn !== undefined ? String(row[cols.pn] || "").trim() : "";
    if (pn) realDataRowCount++;
  }
  outRowIdx = DATA_IDX + realDataRowCount; // tightly packed, no gaps

  const existNonCheil = new Set();
  const existCheil = new Set();
  for (let r = TMPL_IDX; r < importSheet.length; r++) {
    const row = importSheet[r] || [];
    const pn = cols.pn !== undefined ? String(row[cols.pn] || "").trim() : "";
    if (!pn) continue;
    if (isCheil(pn)) existCheil.add(cheilKey(pn));
    else existNonCheil.add(nonCheilKey(pn));
  }

  const tmplDim =
    cols.dim !== undefined ? String(tmplRow[cols.dim] || "1x1") : "1x1";
  const tmplType =
    cols.type !== undefined ? String(tmplRow[cols.type] || "Pixel") : "Pixel";
  const tmplSD = cols.sd !== undefined ? formatDate(tmplRow[cols.sd]) : "";
  const tmplED = cols.ed !== undefined ? formatDate(tmplRow[cols.ed]) : "";

  let sheetSD = "",
    sheetED = "";
  for (let r = 0; r < HDR_IDX; r++) {
    const row = importSheet[r] || [];
    const k = String(row[0] || "")
      .toLowerCase()
      .replace(/[\s_:]/g, "");
    if (k.includes("startdate") && !sheetSD) sheetSD = formatDate(row[1]);
    if (k.includes("enddate") && !sheetED) sheetED = formatDate(row[1]);
  }

  return {
    cols,
    hdrRow,
    tmplRow,
    colLetter,
    sdLetter,
    edLetter,
    HDR_IDX,
    TMPL_IDX,
    DATA_IDX,
    outRowIdx,
    existNonCheil,
    existCheil,
    importSheet,
    siteList,
    tmplDim,
    tmplType,
    tmplSD,
    tmplED,
    sheetSD,
    sheetED,
  };
}

// ─── BUILD OUTPUT ROWS ────────────────────────────────────────────────────────
function buildOutputRows(placements, ftData, mode, overrides) {
  const {
    siteList,
    existNonCheil,
    existCheil,
    tmplSD,
    tmplED,
    tmplDim,
    tmplType,
    sheetSD,
    sheetED,
  } = ftData;
  const writtenNonCheil = new Set();
  const writtenCheil = new Set();
  const results = [];

  for (const p of placements) {
    const pn = p.pn?.trim();
    if (!pn) continue;

    let skipped = false,
      skipReason = "";
    if (isCheil(pn)) {
      const key = cheilKey(pn);
      if (existCheil.has(key) || writtenCheil.has(key)) {
        skipped = true;
        skipReason = existCheil.has(key)
          ? "already in sheet"
          : "duplicate in prereq";
      } else {
        writtenCheil.add(key);
      }
    } else {
      const key = nonCheilKey(pn);
      if (existNonCheil.has(key) || writtenNonCheil.has(key)) {
        skipped = true;
        skipReason = existNonCheil.has(key)
          ? "already in sheet"
          : "duplicate in prereq";
      } else {
        writtenNonCheil.add(key);
      }
    }

    const pubRaw = p.pub || overrides.pub || extractPublisherFromPlacement(pn);
    const effectivePub = overrides.pub?.trim() ? overrides.pub.trim() : pubRaw;
    const candidates = getCandidates(effectivePub, siteList);
    const best = pickBest(candidates);

    const sd = overrides.sd || p.sd || tmplSD || sheetSD;
    const ed = overrides.ed || p.ed || tmplED || sheetED;
    const dim = p.dim || (mode === "tags" ? extractDimension(pn) : tmplDim);
    const type = p.placType || (mode === "tags" ? "HTML" : tmplType);

    results.push({
      pn,
      pub: pubRaw,
      effectivePub,
      sd,
      ed,
      dim,
      type,
      lp: p.lp || "",
      skipped,
      skipReason,
      siteID: best?.id || 0,
      siteName: best?.name || "",
      candidates,
      noMatch: !best && !!effectivePub.trim(),
      _originalPub: pubRaw,
    });
  }
  return results;
}

// ─── GENERATE XLSX via Pyodide (Python zipfile in browser) ───────────────────
// This uses Python's zipfile module running in WebAssembly (Pyodide).
// Python zipfile correctly handles all ZIP quirks (deflate, data descriptors,
// extended local headers, zip64) and preserves every byte of every file
// except the one sheet we patch — identical to how VBA works.
async function generateXlsx(outputRows, ftData, rawBuf) {
  const { cols, sdLetter, edLetter, colLetter, tmplRow } = ftData;

  // ── ZIP helpers (unchanged) ──
  const CRC_T = (() => {
    const t = new Uint32Array(256);
    for (let i = 0; i < 256; i++) {
      let c = i;
      for (let j = 0; j < 8; j++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
      t[i] = c;
    }
    return t;
  })();
  const crc32 = (d) => {
    let c = 0xffffffff;
    for (let i = 0; i < d.length; i++) c = CRC_T[(c ^ d[i]) & 0xff] ^ (c >>> 8);
    return (c ^ 0xffffffff) >>> 0;
  };
  const r16 = (b, o) => b[o] | (b[o + 1] << 8);
  const r32 = (b, o) =>
    (b[o] | (b[o + 1] << 8) | (b[o + 2] << 16) | (b[o + 3] << 24)) >>> 0;
  const w16 = (v) => [v & 0xff, (v >> 8) & 0xff];
  const w32 = (v) => [
    v & 0xff,
    (v >> 8) & 0xff,
    (v >> 16) & 0xff,
    (v >> 24) & 0xff,
  ];
  const cat = (arrays) => {
    const total = arrays.reduce((s, a) => s + a.length, 0);
    const out = new Uint8Array(total);
    let off = 0;
    for (const a of arrays) {
      out.set(a, off);
      off += a.length;
    }
    return out;
  };

  // Column letter → numeric index (for sorting cells)
  const colIndex = (letter) => {
    let n = 0;
    for (const ch of letter) n = n * 26 + (ch.charCodeAt(0) - 64);
    return n;
  };

  // ── Parse ZIP (unchanged) ──
  const b = new Uint8Array(rawBuf);
  const len = b.length;
  let eocdPos = -1;
  for (let i = len - 22; i >= Math.max(0, len - 65557); i--) {
    if (
      b[i] === 0x50 &&
      b[i + 1] === 0x4b &&
      b[i + 2] === 0x05 &&
      b[i + 3] === 0x06
    ) {
      eocdPos = i;
      break;
    }
  }
  if (eocdPos < 0) throw new Error("Not a valid ZIP/XLSM file");
  const entryCount = r16(b, eocdPos + 10);
  const cdOffset = r32(b, eocdPos + 16);
  const entries = [];
  let cdPos = cdOffset;
  for (let i = 0; i < entryCount; i++) {
    if (r32(b, cdPos) !== 0x02014b50)
      throw new Error("Bad ZIP central directory");
    const compression = r16(b, cdPos + 10);
    const compSize = r32(b, cdPos + 20);
    const fnLen = r16(b, cdPos + 28);
    const extraLen = r16(b, cdPos + 30);
    const commentLen = r16(b, cdPos + 32);
    const localOffset = r32(b, cdPos + 42);
    const fname = new TextDecoder().decode(
      b.slice(cdPos + 46, cdPos + 46 + fnLen),
    );
    const lhFnLen = r16(b, localOffset + 26);
    const lhExtraLen = r16(b, localOffset + 28);
    const dataStart = localOffset + 30 + lhFnLen + lhExtraLen;
    const compData = b.slice(dataStart, dataStart + compSize);
    entries.push({ fname, compression, compData });
    cdPos += 46 + fnLen + extraLen + commentLen;
  }

  const decompress = async (entry) => {
    if (entry.compression === 0) return entry.compData;
    const ds = new DecompressionStream("deflate-raw");
    const w = ds.writable.getWriter();
    w.write(entry.compData);
    w.close();
    const chunks = [];
    const r = ds.readable.getReader();
    while (true) {
      const { done, value } = await r.read();
      if (done) break;
      chunks.push(value);
    }
    return cat(chunks);
  };

  const fileMap = {};
  for (const entry of entries) fileMap[entry.fname] = await decompress(entry);

  // ── Find Import sheet (unchanged) ──
  let importPath = null;
  if (fileMap["xl/workbook.xml"] && fileMap["xl/_rels/workbook.xml.rels"]) {
    const wbStr = new TextDecoder().decode(fileMap["xl/workbook.xml"]);
    const relsStr = new TextDecoder().decode(
      fileMap["xl/_rels/workbook.xml.rels"],
    );
    const rIdM =
      wbStr.match(/name="Import"[^>]+r:id="([^"]+)"/i) ||
      wbStr.match(/r:id="([^"]+)"[^>]+name="Import"/i);
    if (rIdM) {
      const rId = rIdM[1];
      const tM =
        relsStr.match(new RegExp(`Id="${rId}"[^>]+Target="([^"]+)"`)) ||
        relsStr.match(new RegExp(`Target="([^"]+)"[^>]+Id="${rId}"`));
      if (tM) {
        let t = tM[1].replace(/^\//, "");
        if (!t.startsWith("xl/")) t = "xl/" + t;
        if (fileMap[t]) importPath = t;
      }
    }
    if (!importPath) {
      const sheetMatches = [...wbStr.matchAll(/<sheet [^>]+>/g)];
      const idx = sheetMatches.findIndex((m) => /name="Import"/i.test(m[0]));
      if (idx >= 0) {
        const c = `xl/worksheets/sheet${idx + 1}.xml`;
        if (fileMap[c]) importPath = c;
      }
    }
  }
  if (!importPath) {
    for (const [fname, data] of Object.entries(fileMap)) {
      if (!fname.startsWith("xl/worksheets/sheet") || !fname.endsWith(".xml"))
        continue;
      const xml = new TextDecoder().decode(data);
      if (/site_id|placement_id|Site_ID|Placement_ID/i.test(xml)) {
        importPath = fname;
        break;
      }
    }
  }
  if (!importPath) {
    const found = Object.keys(fileMap).find(
      (k) => k.startsWith("xl/worksheets/sheet") && k.endsWith(".xml"),
    );
    if (found) importPath = found;
  }
  if (!importPath) throw new Error("Cannot find Import sheet in file");

  let sheetXml = new TextDecoder().decode(fileMap[importPath]);

  // ═══════════════════════════════════════════════════════════════════════════
  // ── FIX #1: Strip ALL empty rows in/after the data area (rows >= DATA_IDX+1)
  // A row is "empty" if it has no <v>, no <is>, and no <f>. Style-only ghost
  // rows like <row r="15"><c r="A15" s="3"/></row> ARE removed.
  // We keep rows above DATA_IDX (headers, template, metadata) untouched.
  // ═══════════════════════════════════════════════════════════════════════════
  const firstDataRow1Based = ftData.DATA_IDX + 1; // Excel 1-based row where data starts

  sheetXml = sheetXml.replace(
    /<row\s[^>]*r="(\d+)"[^>]*>[\s\S]*?<\/row>|<row\s[^>]*r="(\d+)"[^>]*\/>/g,
    (match, r1, r2) => {
      const rowNum = parseInt(r1 || r2, 10);
      if (rowNum < firstDataRow1Based) return match; // keep header/template area
      if (/<v>|<is>|<f>/.test(match)) return match; // keep rows with real values/formulas
      return ""; // drop empty/ghost row
    },
  );

  // ═══════════════════════════════════════════════════════════════════════════
  // ── FIX #1b: After stripping, compute nextRowNum as MAX of any remaining
  // <row r="N"> in the data area + 1. This guarantees no collisions.
  // ═══════════════════════════════════════════════════════════════════════════
  let maxExistingRow = ftData.DATA_IDX; // 0-based fallback (Excel row = DATA_IDX+1 = first data row, minus 1)
  const allRowMatches = [...sheetXml.matchAll(/<row\s[^>]*r="(\d+)"/g)];
  for (const m of allRowMatches) {
    const n = parseInt(m[1], 10);
    if (n >= firstDataRow1Based)
      maxExistingRow = Math.max(maxExistingRow, n - 1);
  }
  let nextRowNum = maxExistingRow + 2; // +1 to 1-based, +1 to next row

  // Actually: if no data rows survived, start exactly at firstDataRow1Based
  const hasSurvivingDataRows = allRowMatches.some(
    (m) => parseInt(m[1], 10) >= firstDataRow1Based,
  );
  if (!hasSurvivingDataRows) nextRowNum = firstDataRow1Based;

  // ═══════════════════════════════════════════════════════════════════════════
  // ── FIX #3: Read the template row's style indexes per column so we can
  // copy them onto new cells (especially for the date columns).
  // ═══════════════════════════════════════════════════════════════════════════
  const tmplRowNum = ftData.TMPL_IDX + 1;
  const tmplStyles = {}; // colLetter -> s="N"
  const tmplCellRe = new RegExp(`<c\\s+r="([A-Z]+)${tmplRowNum}"([^>]*)`, "g");
  let tm;
  while ((tm = tmplCellRe.exec(sheetXml)) !== null) {
    const col = tm[1];
    const attrs = tm[2];
    const sM = attrs.match(/\bs="(\d+)"/);
    if (sM) tmplStyles[col] = sM[1];
  }

  // ═══════════════════════════════════════════════════════════════════════════
  // ── FIX #2: Build cells per row, then SORT by column index before joining.
  // ── FIX #4: Drop x14ac:dyDescent (and the spans attribute too).
  // ═══════════════════════════════════════════════════════════════════════════
  const newRowXmls = [];
  for (const row of outputRows) {
    if (row.skipped) continue;
    const cells = []; // [{col, letter, xml}]

    const pushNumeric = (colIdx, val) => {
      if (
        colIdx === undefined ||
        val === "" ||
        val === null ||
        val === undefined
      )
        return;
      const letter = colLetter(colIdx);
      const sAttr = tmplStyles[letter] ? ` s="${tmplStyles[letter]}"` : "";
      cells.push({
        col: colIndex(letter),
        xml: `<c r="${letter}${nextRowNum}"${sAttr}><v>${Number(val)}</v></c>`,
      });
    };

    const pushStr = (colIdx, val) => {
      if (
        colIdx === undefined ||
        val === "" ||
        val === null ||
        val === undefined
      )
        return;
      const letter = colLetter(colIdx);
      const sAttr = tmplStyles[letter] ? ` s="${tmplStyles[letter]}"` : "";
      cells.push({
        col: colIndex(letter),
        xml: `<c r="${letter}${nextRowNum}"${sAttr} t="inlineStr"><is><t xml:space="preserve">${xmlEsc(String(val))}</t></is></c>`,
      });
    };

    if (cols.siteID !== undefined && row.siteID)
      pushNumeric(cols.siteID, row.siteID);
    pushStr(cols.site, row.siteName || "");
    pushStr(cols.pn, row.pn);
    pushStr(cols.dim, row.dim || "1x1");
    pushStr(cols.sd, row.sd || "");
    pushStr(cols.ed, row.ed || "");
    pushStr(cols.type, row.type || "Pixel");
    pushStr(cols.ct, row.lp || "");

    if (cells.length) {
      cells.sort((a, b) => a.col - b.col); // ✅ ascending column order
      newRowXmls.push(
        `<row r="${nextRowNum}">${cells.map((c) => c.xml).join("")}</row>`,
      );
    }
    nextRowNum++;
  }

  if (newRowXmls.length > 0) {
    const insertAt = sheetXml.lastIndexOf("</sheetData>");
    if (insertAt < 0)
      throw new Error("Malformed sheet XML: no </sheetData> found");
    sheetXml =
      sheetXml.slice(0, insertAt) +
      newRowXmls.join("") +
      sheetXml.slice(insertAt);

    const finalLastRow = nextRowNum - 1;
    const maxCol = Math.max(
      0,
      ...Object.values(cols).filter((v) => v !== undefined),
    );
    sheetXml = sheetXml.replace(
      /<dimension ref="[^"]*"/,
      `<dimension ref="A1:${colLetter(maxCol)}${finalLastRow}"`,
    );
  }

  fileMap[importPath] = new TextEncoder().encode(sheetXml);

  // ── Rebuild ZIP (unchanged) ──
  const locals = [],
    cds = [];
  let offset = 0;
  const enc = new TextEncoder();
  for (const [fname, data] of Object.entries(fileMap)) {
    const fn = enc.encode(fname);
    const crc = crc32(data);
    const sz = data.length;
    const lh = new Uint8Array([
      0x50,
      0x4b,
      0x03,
      0x04,
      0x14,
      0x00,
      0x00,
      0x00,
      0x00,
      0x00,
      0x00,
      0x00,
      0x00,
      0x00,
      ...w32(crc),
      ...w32(sz),
      ...w32(sz),
      ...w16(fn.length),
      0x00,
      0x00,
      ...fn,
    ]);
    const cd = new Uint8Array([
      0x50,
      0x4b,
      0x01,
      0x02,
      0x14,
      0x00,
      0x14,
      0x00,
      0x00,
      0x00,
      0x00,
      0x00,
      0x00,
      0x00,
      0x00,
      0x00,
      ...w32(crc),
      ...w32(sz),
      ...w32(sz),
      ...w16(fn.length),
      0x00,
      0x00,
      0x00,
      0x00,
      0x00,
      0x00,
      0x00,
      0x00,
      0x00,
      0x00,
      0x00,
      0x00,
      ...w32(offset),
      ...fn,
    ]);
    locals.push(lh, data);
    cds.push(cd);
    offset += lh.length + sz;
  }
  const cdData = cat(cds);
  const n = Object.keys(fileMap).length;
  const eocd = new Uint8Array([
    0x50,
    0x4b,
    0x05,
    0x06,
    0x00,
    0x00,
    0x00,
    0x00,
    ...w16(n),
    ...w16(n),
    ...w32(cdData.length),
    ...w32(offset),
    0x00,
    0x00,
  ]);
  const newZip = cat([...locals, cdData, eocd]);
  return new Blob([newZip.buffer], {
    type: "application/vnd.ms-excel.sheet.macroEnabled.12",
  });
}
// ─── CLEAN XLSX IN-PLACE (preserves formatting like generateXlsx) ─────────────
async function cleanXlsxInPlace(rawBuf) {
  // ── ZIP helpers (same as generateXlsx) ──
  const CRC_T = (() => {
    const t = new Uint32Array(256);
    for (let i = 0; i < 256; i++) {
      let c = i;
      for (let j = 0; j < 8; j++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
      t[i] = c;
    }
    return t;
  })();
  const crc32 = (d) => {
    let c = 0xffffffff;
    for (let i = 0; i < d.length; i++) c = CRC_T[(c ^ d[i]) & 0xff] ^ (c >>> 8);
    return (c ^ 0xffffffff) >>> 0;
  };
  const r16 = (b, o) => b[o] | (b[o + 1] << 8);
  const r32 = (b, o) =>
    (b[o] | (b[o + 1] << 8) | (b[o + 2] << 16) | (b[o + 3] << 24)) >>> 0;
  const w16 = (v) => [v & 0xff, (v >> 8) & 0xff];
  const w32 = (v) => [
    v & 0xff,
    (v >> 8) & 0xff,
    (v >> 16) & 0xff,
    (v >> 24) & 0xff,
  ];
  const cat = (arrays) => {
    const total = arrays.reduce((s, a) => s + a.length, 0);
    const out = new Uint8Array(total);
    let off = 0;
    for (const a of arrays) {
      out.set(a, off);
      off += a.length;
    }
    return out;
  };

  // ── unzip ──
  const b = new Uint8Array(rawBuf);
  const len = b.length;
  let eocdPos = -1;
  for (let i = len - 22; i >= Math.max(0, len - 65557); i--) {
    if (
      b[i] === 0x50 &&
      b[i + 1] === 0x4b &&
      b[i + 2] === 0x05 &&
      b[i + 3] === 0x06
    ) {
      eocdPos = i;
      break;
    }
  }
  if (eocdPos < 0) throw new Error("Not a valid xlsx/zip file");
  const entryCount = r16(b, eocdPos + 10);
  const cdOffset = r32(b, eocdPos + 16);
  const entries = [];
  let cdPos = cdOffset;
  for (let i = 0; i < entryCount; i++) {
    if (r32(b, cdPos) !== 0x02014b50) throw new Error("Bad central directory");
    const compression = r16(b, cdPos + 10);
    const compSize = r32(b, cdPos + 20);
    const fnLen = r16(b, cdPos + 28);
    const extraLen = r16(b, cdPos + 30);
    const commentLen = r16(b, cdPos + 32);
    const localOffset = r32(b, cdPos + 42);
    const fname = new TextDecoder().decode(
      b.slice(cdPos + 46, cdPos + 46 + fnLen),
    );
    const lhFnLen = r16(b, localOffset + 26);
    const lhExtraLen = r16(b, localOffset + 28);
    const dataStart = localOffset + 30 + lhFnLen + lhExtraLen;
    entries.push({
      fname,
      compression,
      compData: b.slice(dataStart, dataStart + compSize),
    });
    cdPos += 46 + fnLen + extraLen + commentLen;
  }

  const decompress = async (entry) => {
    if (entry.compression === 0) return entry.compData;
    const ds = new DecompressionStream("deflate-raw");
    const w = ds.writable.getWriter();
    w.write(entry.compData);
    w.close();
    const chunks = [];
    const r = ds.readable.getReader();
    while (true) {
      const { done, value } = await r.read();
      if (done) break;
      chunks.push(value);
    }
    return cat(chunks);
  };

  const fileMap = {};
  for (const entry of entries) fileMap[entry.fname] = await decompress(entry);

  // ── XML <-> text entity helpers ──
  const decodeEnt = (s) =>
    s
      .replace(/&amp;/g, "&")
      .replace(/&lt;/g, "<")
      .replace(/&gt;/g, ">")
      .replace(/&quot;/g, '"')
      .replace(/&apos;/g, "'");
  const encodeEnt = (s) =>
    s
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;");

  // ── 1. Clean us_privacy from sharedStrings.xml + find Static_Clicktag* indices ──
  const staticSstIdxs = new Set();
  let urlsFixed = 0;
  if (fileMap["xl/sharedStrings.xml"]) {
    let sst = new TextDecoder().decode(fileMap["xl/sharedStrings.xml"]);
    // Locate <si> indices whose <t> text is Static_Clicktag*
    let siIdx = 0;
    sst.replace(/<si>([\s\S]*?)<\/si>/g, (full, inner) => {
      const tM = inner.match(/<t[^>]*>([\s\S]*?)<\/t>/);
      if (tM && /^static_clicktag\d*$/i.test(decodeEnt(tM[1]).trim()))
        staticSstIdxs.add(siIdx);
      siIdx++;
      return full;
    });
    // Strip us_privacy params from every <t> content
    sst = sst.replace(/<t([^>]*)>([\s\S]*?)<\/t>/g, (full, attrs, content) => {
      const txt = decodeEnt(content);
      if (!/us_privacy/i.test(txt)) return full;
      const cleaned = txt
        .replace(/[?&]us_privacy=[^&#\s"'<>]*/gi, "")
        .replace(/\?&/g, "?")
        .replace(/&&+/g, "&")
        .replace(/[?&]$/, "");
      if (cleaned === txt) return full;
      urlsFixed++;
      return `<t${attrs}>${encodeEnt(cleaned)}</t>`;
    });
    fileMap["xl/sharedStrings.xml"] = new TextEncoder().encode(sst);
  }

  // ── 2. Find Import sheet path (same logic as generateXlsx) ──
  let sheetPath = null;
  if (fileMap["xl/workbook.xml"] && fileMap["xl/_rels/workbook.xml.rels"]) {
    const wb = new TextDecoder().decode(fileMap["xl/workbook.xml"]);
    const rels = new TextDecoder().decode(
      fileMap["xl/_rels/workbook.xml.rels"],
    );
    const ridM =
      wb.match(/name="Import"[^>]+r:id="([^"]+)"/i) ||
      wb.match(/r:id="([^"]+)"[^>]+name="Import"/i);
    if (ridM) {
      const tM =
        rels.match(new RegExp(`Id="${ridM[1]}"[^>]+Target="([^"]+)"`)) ||
        rels.match(new RegExp(`Target="([^"]+)"[^>]+Id="${ridM[1]}"`));
      if (tM) {
        let t = tM[1].replace(/^\//, "");
        if (!t.startsWith("xl/")) t = "xl/" + t;
        if (fileMap[t]) sheetPath = t;
      }
    }
  }
  // Fallback: first worksheet
  if (!sheetPath)
    sheetPath = Object.keys(fileMap).find(
      (k) => k.startsWith("xl/worksheets/sheet") && k.endsWith(".xml"),
    );
  if (!sheetPath) throw new Error("No worksheet found in file");

  let sheetXml = new TextDecoder().decode(fileMap[sheetPath]);

  // ── 3. Locate Static_Clicktag* column letter ──
  const colToNum = (s) => {
    let n = 0;
    for (const ch of s) n = n * 26 + (ch.charCodeAt(0) - 64);
    return n;
  };
  const numToCol = (n) => {
    let s = "";
    while (n > 0) {
      n--;
      s = String.fromCharCode(65 + (n % 26)) + s;
      n = Math.floor(n / 26);
    }
    return s;
  };

  const staticCols = new Set();
  // Scan every <c ...> to find header cells referencing a Static_Clicktag* shared string
  // OR inline string == Static_Clicktag*
  const cellScanRe = /<c\s+r="([A-Z]+)(\d+)"([^>]*)(\/>|>([\s\S]*?)<\/c>)/g;
  let m;
  while ((m = cellScanRe.exec(sheetXml)) !== null) {
    const col = m[1],
      attrs = m[3],
      inner = m[5] || "";
    if (/\bt="s"/.test(attrs)) {
      const vM = inner.match(/<v>(\d+)<\/v>/);
      if (vM && staticSstIdxs.has(parseInt(vM[1], 10))) staticCols.add(col);
    } else if (/\bt="(?:inlineStr|str)"/.test(attrs)) {
      const tM = inner.match(/<t[^>]*>([\s\S]*?)<\/t>/);
      if (tM && /^static_clicktag\d*$/i.test(decodeEnt(tM[1]).trim()))
        staticCols.add(col);
    }
  }

  // ── 4. Clean us_privacy from inline strings in sheet XML ──
  sheetXml = sheetXml.replace(
    /<t([^>]*)>([\s\S]*?)<\/t>/g,
    (full, attrs, content) => {
      const txt = decodeEnt(content);
      if (!/us_privacy/i.test(txt)) return full;
      const cleaned = txt
        .replace(/[?&]us_privacy=[^&#\s"'<>]*/gi, "")
        .replace(/\?&/g, "?")
        .replace(/&&+/g, "&")
        .replace(/[?&]$/, "");
      if (cleaned === txt) return full;
      urlsFixed++;
      return `<t${attrs}>${encodeEnt(cleaned)}</t>`;
    },
  );

  // ── 5. Remove Static_Clicktag* columns AND shift later columns left ──
  let colsRemoved = 0;
  if (staticCols.size > 0) {
    // Process highest column first so earlier shifts don't break indices
    const sortedNums = [...staticCols].map(colToNum).sort((a, b) => b - a);
    for (const removeNum of sortedNums) {
      // Drop every cell in that column, shift later cols left by 1
      sheetXml = sheetXml.replace(
        /<c\s+r="([A-Z]+)(\d+)"([^>]*)(\/>|>[\s\S]*?<\/c>)/g,
        (full, col, row, attrs, body) => {
          const n = colToNum(col);
          if (n === removeNum) return "";
          if (n > removeNum)
            return `<c r="${numToCol(n - 1)}${row}"${attrs}${body}`;
          return full;
        },
      );
      // Adjust row spans
      sheetXml = sheetXml.replace(
        /(<row\s+[^>]*?)spans="(\d+):(\d+)"/g,
        (full, pre, s, e) => {
          const en = parseInt(e, 10);
          return en >= removeNum
            ? `${pre}spans="${s}:${Math.max(parseInt(s, 10), en - 1)}"`
            : full;
        },
      );
      // Adjust dimension
      sheetXml = sheetXml.replace(
        /<dimension\s+ref="([A-Z]+)(\d+):([A-Z]+)(\d+)"/,
        (full, sc, sr, ec, er) => {
          const en = colToNum(ec);
          return en >= removeNum
            ? `<dimension ref="${sc}${sr}:${numToCol(Math.max(colToNum(sc), en - 1))}${er}"`
            : full;
        },
      );
      // Adjust <col min="N" max="M" .../> entries
      sheetXml = sheetXml.replace(/<col\s+([^/]*?)\/>/g, (full, inside) => {
        const mnM = inside.match(/\bmin="(\d+)"/),
          mxM = inside.match(/\bmax="(\d+)"/);
        if (!mnM || !mxM) return full;
        let lo = parseInt(mnM[1], 10),
          hi = parseInt(mxM[1], 10);
        if (lo === removeNum && hi === removeNum) return "";
        if (hi >= removeNum) hi = Math.max(lo, hi - 1);
        if (lo > removeNum) lo -= 1;
        if (lo > hi) return "";
        const newInside = inside
          .replace(/\bmin="\d+"/, `min="${lo}"`)
          .replace(/\bmax="\d+"/, `max="${hi}"`);
        return `<col ${newInside}/>`;
      });
      colsRemoved++;
    }
  }

  fileMap[sheetPath] = new TextEncoder().encode(sheetXml);

  // ── 6. Rebuild ZIP (same as generateXlsx) ──
  const locals = [],
    cds = [];
  let offset = 0;
  const enc = new TextEncoder();
  for (const [fname, data] of Object.entries(fileMap)) {
    const fn = enc.encode(fname);
    const c = crc32(data),
      sz = data.length;
    const lh = new Uint8Array([
      0x50,
      0x4b,
      0x03,
      0x04,
      0x14,
      0x00,
      0x00,
      0x00,
      0x00,
      0x00,
      0x00,
      0x00,
      0x00,
      0x00,
      ...w32(c),
      ...w32(sz),
      ...w32(sz),
      ...w16(fn.length),
      0x00,
      0x00,
      ...fn,
    ]);
    const cd = new Uint8Array([
      0x50,
      0x4b,
      0x01,
      0x02,
      0x14,
      0x00,
      0x14,
      0x00,
      0x00,
      0x00,
      0x00,
      0x00,
      0x00,
      0x00,
      0x00,
      0x00,
      ...w32(c),
      ...w32(sz),
      ...w32(sz),
      ...w16(fn.length),
      0x00,
      0x00,
      0x00,
      0x00,
      0x00,
      0x00,
      0x00,
      0x00,
      0x00,
      0x00,
      0x00,
      0x00,
      ...w32(offset),
      ...fn,
    ]);
    locals.push(lh, data);
    cds.push(cd);
    offset += lh.length + sz;
  }
  const cdData = cat(cds);
  const n = Object.keys(fileMap).length;
  const eocd = new Uint8Array([
    0x50,
    0x4b,
    0x05,
    0x06,
    0x00,
    0x00,
    0x00,
    0x00,
    ...w16(n),
    ...w16(n),
    ...w32(cdData.length),
    ...w32(offset),
    0x00,
    0x00,
  ]);
  const newZip = cat([...locals, cdData, eocd]);

  return {
    blob: new Blob([newZip.buffer], {
      type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    }),
    stats: { urlsFixed, colsRemoved, sheetsTouched: 1 },
  };
}

function generateCleanedXlsx(cleanedSheets) {
  const wb = XLSX.utils.book_new();
  Object.keys(cleanedSheets).forEach((n) =>
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.aoa_to_sheet(cleanedSheets[n]),
      n,
    ),
  );
  return new Blob([XLSX.write(wb, { bookType: "xlsx", type: "array" })], {
    type: "application/octet-stream",
  });
}

// ─── UI COMPONENTS ────────────────────────────────────────────────────────────
function DropZone({ label, hint, step, file, onFile, accept }) {
  const inputRef = useRef();
  const [drag, setDrag] = useState(false);
  const onDrop = useCallback(
    (e) => {
      e.preventDefault();
      setDrag(false);
      const f = e.dataTransfer.files[0];
      if (f) onFile(f);
    },
    [onFile],
  );
  return (
    <div style={{ flex: 1, minWidth: 0 }}>
      <div
        style={{
          display: "flex",
          alignItems: "center",
          gap: 8,
          marginBottom: 8,
        }}
      >
        <span
          style={{
            width: 28,
            height: 28,
            borderRadius: 8,
            background: file
              ? "var(--color-background-success)"
              : "var(--color-background-info)",
            display: "flex",
            alignItems: "center",
            justifyContent: "center",
            fontSize: 13,
            fontWeight: 600,
            color: file
              ? "var(--color-text-success)"
              : "var(--color-text-info)",
            flexShrink: 0,
          }}
        >
          {file ? <i className="ti ti-check" style={{ fontSize: 14 }} /> : step}
        </span>
        <div>
          <div style={{ fontSize: 13, fontWeight: 600 }}>{label}</div>
          {hint && (
            <div
              style={{
                fontSize: 11,
                color: "var(--color-text-secondary)",
                marginTop: 1,
              }}
            >
              {hint}
            </div>
          )}
        </div>
      </div>
      <div
        onClick={() => inputRef.current.click()}
        onDragOver={(e) => {
          e.preventDefault();
          setDrag(true);
        }}
        onDragLeave={() => setDrag(false)}
        onDrop={onDrop}
        style={{
          border: `1.5px dashed ${drag ? "var(--color-border-info)" : file ? "var(--color-border-success)" : "var(--color-border-secondary)"}`,
          borderRadius: 10,
          padding: "10px 14px",
          cursor: "pointer",
          background: drag
            ? "var(--color-background-info)"
            : "var(--color-background-secondary)",
          display: "flex",
          alignItems: "center",
          gap: 10,
          minHeight: 48,
        }}
      >
        <i
          className={`ti ${file ? "ti-file-check" : "ti-upload"}`}
          style={{
            fontSize: 18,
            color: file
              ? "var(--color-text-success)"
              : "var(--color-text-secondary)",
            flexShrink: 0,
          }}
        />
        <span
          style={{
            fontSize: 12,
            flex: 1,
            overflow: "hidden",
            textOverflow: "ellipsis",
            whiteSpace: "nowrap",
            color: file
              ? "var(--color-text-primary)"
              : "var(--color-text-secondary)",
          }}
        >
          {file ? file.name : "Drop file here, or click to browse"}
        </span>
        {file && (
          <span
            style={{
              fontSize: 11,
              color: "var(--color-text-secondary)",
              flexShrink: 0,
            }}
          >
            {(file.size / 1024).toFixed(0)} KB
          </span>
        )}
        {file && (
          <button
            onClick={(e) => {
              e.stopPropagation();
              onFile(null);
            }}
            style={{
              background: "none",
              border: "none",
              cursor: "pointer",
              color: "var(--color-text-secondary)",
              padding: "2px 4px",
              flexShrink: 0,
            }}
          >
            <i className="ti ti-x" style={{ fontSize: 14 }} />
          </button>
        )}
      </div>
      <input
        ref={inputRef}
        type="file"
        accept={accept}
        style={{ display: "none" }}
        onChange={(e) => onFile(e.target.files[0] || null)}
      />
    </div>
  );
}

function StatusBar({ status }) {
  if (!status) return null;
  const icons = {
    success: "ti-circle-check",
    error: "ti-alert-circle",
    warning: "ti-alert-triangle",
    info: "ti-info-circle",
  };
  const t = status.type === "info" ? "secondary" : status.type;
  return (
    <div
      style={{
        padding: "9px 14px",
        borderRadius: 8,
        marginBottom: "1rem",
        background: `var(--color-background-${t})`,
        border: `0.5px solid var(--color-border-${t})`,
        color: `var(--color-text-${t})`,
        fontSize: 13,
        display: "flex",
        alignItems: "center",
        gap: 8,
      }}
    >
      <i
        className={`ti ${icons[status.type]}`}
        style={{ fontSize: 14, flexShrink: 0 }}
      />
      {status.msg}
    </div>
  );
}

function PreviewTable({ rows, onChangeRow }) {
  return (
    <div
      style={{
        borderRadius: 10,
        border: "0.5px solid var(--color-border-secondary)",
        overflow: "hidden",
      }}
    >
      <div style={{ overflowX: "auto" }}>
        <table
          style={{ width: "100%", borderCollapse: "collapse", fontSize: 13 }}
        >
          <thead>
            <tr style={{ background: "var(--color-background-secondary)" }}>
              {[
                ["Placement", "36%"],
                ["Publisher", "12%"],
                ["Site & ID", "27%"],
                ["Dim", "7%"],
                ["Start", "9%"],
                ["End", "9%"],
              ].map(([h, w]) => (
                <th
                  key={h}
                  style={{
                    padding: "8px 12px",
                    textAlign: "left",
                    fontSize: 11,
                    fontWeight: 600,
                    color: "var(--color-text-secondary)",
                    borderBottom: "0.5px solid var(--color-border-secondary)",
                    width: w,
                    whiteSpace: "nowrap",
                  }}
                >
                  {h}
                </th>
              ))}
            </tr>
          </thead>
          <tbody>
            {rows.slice(0, 120).map((r, i) => (
              <tr
                key={i}
                style={{
                  borderBottom: "0.5px solid var(--color-border-tertiary)",
                  background: "var(--color-background-primary)",
                }}
              >
                <td style={{ padding: "9px 12px", maxWidth: 0 }}>
                  <div
                    style={{ display: "flex", alignItems: "center", gap: 8 }}
                  >
                    <span
                      style={{
                        overflow: "hidden",
                        textOverflow: "ellipsis",
                        whiteSpace: "nowrap",
                        color: r.skipped
                          ? "var(--color-text-secondary)"
                          : "var(--color-text-primary)",
                        fontSize: 12,
                      }}
                      title={r.pn}
                    >
                      {r.pn}
                    </span>
                    {r.skipped && (
                      <span
                        style={{
                          flexShrink: 0,
                          fontSize: 11,
                          padding: "2px 7px",
                          borderRadius: 5,
                          background: "var(--color-background-secondary)",
                          border: "0.5px solid var(--color-border-secondary)",
                          color: "var(--color-text-secondary)",
                          whiteSpace: "nowrap",
                        }}
                      >
                        {r.skipReason || "already in sheet"}
                      </span>
                    )}
                  </div>
                </td>
                <td style={{ padding: "9px 12px", whiteSpace: "nowrap" }}>
                  {r.pub ? (
                    <span
                      style={{
                        fontSize: 11,
                        padding: "2px 7px",
                        borderRadius: 5,
                        background: "var(--color-background-info)",
                        color: "var(--color-text-info)",
                        border: "0.5px solid var(--color-border-info)",
                      }}
                    >
                      {r.pub}
                    </span>
                  ) : (
                    <span style={{ color: "var(--color-text-secondary)" }}>
                      —
                    </span>
                  )}
                </td>
                <td style={{ padding: "9px 12px" }}>
                  {r.skipped ? (
                    <span
                      style={{
                        color: "var(--color-text-secondary)",
                        fontSize: 12,
                      }}
                    >
                      —
                    </span>
                  ) : (
                    <div>
                      <select
                        value={String(r.siteID || "")}
                        onChange={(e) => {
                          const val = e.target.value;
                          if (!val) {
                            onChangeRow(i, { siteID: 0, siteName: "" });
                          } else {
                            const chosen = r.candidates.find(
                              (c) => String(c.id) === val,
                            );
                            if (chosen)
                              onChangeRow(i, {
                                siteID: chosen.id,
                                siteName: chosen.name,
                              });
                          }
                        }}
                        style={{
                          fontSize: 12,
                          width: "100%",
                          maxWidth: 235,
                          padding: "4px 6px",
                          borderRadius: 6,
                          border:
                            r.noMatch && !r.siteID
                              ? "0.5px solid var(--color-border-warning)"
                              : r.candidates.length > 1
                                ? "0.5px solid var(--color-border-info)"
                                : "0.5px solid var(--color-border-secondary)",
                          background: "var(--color-background-primary)",
                          color: "var(--color-text-primary)",
                          cursor: "pointer",
                        }}
                      >
                        <option value="">— leave blank —</option>
                        {r.candidates.map((s) => (
                          <option key={s.id} value={String(s.id)}>
                            {s.name}
                          </option>
                        ))}
                        {r.siteID > 0 &&
                          !r.candidates.find((c) => c.id === r.siteID) && (
                            <option value={String(r.siteID)}>
                              {r.siteName} ({r.siteID})
                            </option>
                          )}
                      </select>
                      <div
                        style={{
                          fontSize: 11,
                          color: "var(--color-text-secondary)",
                          marginTop: 3,
                        }}
                      >
                        {r.noMatch && r.candidates.length === 0 ? (
                          <span style={{ color: "var(--color-text-warning)" }}>
                            <i
                              className="ti ti-alert-triangle"
                              style={{ marginRight: 3 }}
                            />
                            no match
                          </span>
                        ) : r.siteID ? (
                          `ID ${r.siteID} · ${r.candidates.length} option${r.candidates.length !== 1 ? "s" : ""}`
                        ) : (
                          `${r.candidates.length} option${r.candidates.length !== 1 ? "s" : ""}`
                        )}
                      </div>
                    </div>
                  )}
                </td>
                <td
                  style={{
                    padding: "9px 12px",
                    color: "var(--color-text-secondary)",
                    fontSize: 12,
                    whiteSpace: "nowrap",
                  }}
                >
                  {r.dim}
                </td>
                <td
                  style={{
                    padding: "9px 12px",
                    color: "var(--color-text-secondary)",
                    fontSize: 12,
                    whiteSpace: "nowrap",
                  }}
                >
                  {r.sd || "—"}
                </td>
                <td
                  style={{
                    padding: "9px 12px",
                    color: "var(--color-text-secondary)",
                    fontSize: 12,
                    whiteSpace: "nowrap",
                  }}
                >
                  {r.ed || "—"}
                </td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>
      {rows.length > 120 && (
        <div
          style={{
            padding: "8px 12px",
            background: "var(--color-background-secondary)",
            borderTop: "0.5px solid var(--color-border-tertiary)",
            fontSize: 12,
            color: "var(--color-text-secondary)",
          }}
        >
          + {rows.length - 120} more rows — all included in download
        </div>
      )}
    </div>
  );
}

function StatCards({ rows }) {
  const written = rows.filter((r) => !r.skipped).length;
  const skipped = rows.filter((r) => r.skipped).length;
  const attention = rows.filter(
    (r) => !r.skipped && (r.noMatch || r.candidates.length > 1),
  ).length;
  return (
    <div
      style={{
        display: "grid",
        gridTemplateColumns: "repeat(3,1fr)",
        gap: 8,
        marginBottom: "1rem",
      }}
    >
      {[
        { label: "New rows", value: written, color: "success" },
        { label: "Already in sheet", value: skipped, color: "secondary" },
        {
          label: "Need attention",
          value: attention,
          color: attention > 0 ? "warning" : "secondary",
        },
      ].map((s) => (
        <div
          key={s.label}
          style={{
            padding: "10px 14px",
            borderRadius: 10,
            background: "var(--color-background-secondary)",
            border: "0.5px solid var(--color-border-tertiary)",
          }}
        >
          <div
            style={{
              fontSize: 11,
              color: "var(--color-text-secondary)",
              marginBottom: 3,
            }}
          >
            {s.label}
          </div>
          <div
            style={{
              fontSize: 24,
              fontWeight: 600,
              color:
                s.color === "secondary"
                  ? "var(--color-text-primary)"
                  : `var(--color-text-${s.color})`,
            }}
          >
            {s.value}
          </div>
        </div>
      ))}
    </div>
  );
}

function FillerTab({ mode }) {
  const [prereqFile, setPrereqFile] = useState(null);
  const [ftFile, setFtFile] = useState(null);
  const [overrides, setOverrides] = useState({ sd: "", ed: "", pub: "" });
  const [status, setStatus] = useState(null);
  const [preview, setPreview] = useState(null);
  const [processing, setProcessing] = useState(false);
  const [siteList, setSiteList] = useState([]);
  const rawBufRef = useRef(null);

  const reset = () => {
    setPrereqFile(null);
    setFtFile(null);
    setPreview(null);
    setStatus(null);
    setOverrides({ sd: "", ed: "", pub: "" });
    setSiteList([]);
    rawBufRef.current = null;
  };

  const applyOverridePub = (newPub, cur, curSL) => {
    if (!cur) return;
    const newRows = cur.rows.map((r) => {
      if (r.skipped) return r;
      const ep = newPub?.trim() ? newPub.trim() : r._originalPub;
      const cands = getCandidates(ep, curSL);
      const best = pickBest(cands);
      return {
        ...r,
        effectivePub: ep,
        candidates: cands,
        siteID: best?.id || 0,
        siteName: best?.name || "",
        noMatch: !best && !!ep.trim(),
      };
    });
    setPreview({ ...cur, rows: newRows });
  };

  const handlePreview = async () => {
    if (!prereqFile || !ftFile) return;
    setProcessing(true);
    setStatus({ type: "info", msg: "Reading files…" });
    try {
      const [prereqResult, ftResult] = await Promise.all([
        readXlsx(prereqFile),
        readXlsx(ftFile),
      ]);
      rawBufRef.current = ftResult.rawBuf;

      let placements, fmt;
      if (mode === "dentsu") {
        placements = parseDentsuPrereq(prereqResult.sheets);
        fmt = "dentsu";
        if (!placements.length)
          throw new Error(
            "No placements found. Check 'Tag Requirement' or 'Tracker Requirement' sheets.",
          );
      } else {
        ({ placements, fmt } = parsePrereq(prereqResult.sheets));
        if (!placements.length)
          throw new Error("No placements found. Check format.");
      }

      const ftData = parseFTSheet(ftResult.sheets);
      if (!ftData)
        throw new Error("Could not find Import sheet in the FT file.");

      setSiteList(ftData.siteList);
      const outputRows = buildOutputRows(placements, ftData, mode, overrides);
      const attention = outputRows.filter(
        (r) => !r.skipped && (r.noMatch || r.candidates.length > 1),
      ).length;

      setPreview({ rows: outputRows, ftData, fmt });
      setStatus({
        type: attention > 0 ? "warning" : "success",
        msg: `Format: ${fmt} — ${outputRows.filter((r) => !r.skipped).length} new · ${outputRows.filter((r) => r.skipped).length} already in sheet${attention > 0 ? ` · ${attention} need attention` : ""}.`,
      });
    } catch (err) {
      setStatus({ type: "error", msg: err.message });
    }
    setProcessing(false);
  };

  const handleDownload = async () => {
    if (!preview || !rawBufRef.current) return;
    setStatus({ type: "info", msg: "Building file…" });
    try {
      const blob = await generateXlsx(
        preview.rows,
        preview.ftData,
        rawBufRef.current,
      );
      const a = document.createElement("a");
      a.href = URL.createObjectURL(blob);
      a.download =
        ftFile.name.replace(/\.(xlsx?|xlsm)$/i, "") + "_updated.xlsm";
      a.click();
      URL.revokeObjectURL(a.href);
      setStatus({ type: "success", msg: "File downloaded successfully." });
    } catch (err) {
      setStatus({ type: "error", msg: "Failed: " + err.message });
    }
  };
  const handleChangeRow = (i, patch) => {
    if (!preview) return;
    const rows = [...preview.rows];
    rows[i] = { ...rows[i], ...patch };
    setPreview({ ...preview, rows });
  };

  const written = preview?.rows.filter((r) => !r.skipped).length ?? 0;
  const attention =
    preview?.rows.filter(
      (r) => !r.skipped && (r.noMatch || r.candidates.length > 1),
    ).length ?? 0;
  const overrideCandidates = overrides.pub.trim()
    ? getCandidates(overrides.pub, siteList)
    : [];

  const hintMap = {
    trackers: {
      prereq: 'The .xlsx with "Placement Name" + "Publisher" columns.',
      ft: 'The .xlsm with Import + "Site Lookups" sheets.',
    },
    tags: {
      prereq: "The .xlsx with HTML placement names + dimensions.",
      ft: "The .xlsm campaign import sheet.",
    },
    dentsu: {
      prereq:
        'AMFI prereq with "Tag Requirement" / "Tracker Requirement" sheets.',
      ft: "The .xlsm campaign import sheet.",
    },
  };

  return (
    <div>
      <div style={{ display: "flex", gap: 16, marginBottom: "1.5rem" }}>
        <DropZone
          step="1"
          label="Prerequisites / media plan"
          hint={hintMap[mode]?.prereq}
          file={prereqFile}
          onFile={(f) => {
            setPrereqFile(f);
            setPreview(null);
            setStatus(null);
          }}
          accept=".xlsx,.xls,.xlsm"
        />
        <DropZone
          step="2"
          label="Campaign import sheet"
          hint={hintMap[mode]?.ft}
          file={ftFile}
          onFile={(f) => {
            setFtFile(f);
            setPreview(null);
            setStatus(null);
          }}
          accept=".xlsx,.xls,.xlsm"
        />
      </div>

      <details style={{ marginBottom: "1.25rem" }}>
        <summary
          style={{
            fontSize: 12,
            color: "var(--color-text-secondary)",
            cursor: "pointer",
            padding: "5px 0",
            userSelect: "none",
          }}
        >
          <i
            className="ti ti-settings"
            style={{ marginRight: 5, fontSize: 13 }}
          />{" "}
          Manual overrides (optional)
        </summary>
        <div
          style={{
            marginTop: 8,
            padding: "12px 14px",
            background: "var(--color-background-secondary)",
            borderRadius: 8,
            border: "0.5px solid var(--color-border-tertiary)",
          }}
        >
          <div
            style={{
              display: "grid",
              gridTemplateColumns: "1fr 1fr 1fr",
              gap: 12,
            }}
          >
            {[
              { key: "sd", label: "Start date", ph: "YYYY-MM-DD" },
              { key: "ed", label: "End date", ph: "YYYY-MM-DD" },
            ].map((f) => (
              <div key={f.key}>
                <label
                  style={{
                    display: "block",
                    fontSize: 11,
                    color: "var(--color-text-secondary)",
                    marginBottom: 4,
                    fontWeight: 500,
                  }}
                >
                  {f.label}
                </label>
                <input
                  placeholder={f.ph}
                  value={overrides[f.key]}
                  onChange={(e) =>
                    setOverrides((p) => ({ ...p, [f.key]: e.target.value }))
                  }
                  style={{
                    width: "100%",
                    boxSizing: "border-box",
                    fontSize: 13,
                  }}
                />
              </div>
            ))}
            <div>
              <label
                style={{
                  display: "block",
                  fontSize: 11,
                  color: "var(--color-text-secondary)",
                  marginBottom: 4,
                  fontWeight: 500,
                }}
              >
                Publisher override{" "}
                <span style={{ fontWeight: 400 }}>(name or ID)</span>
              </label>
              <input
                placeholder="e.g. Sony LIV or 19744"
                value={overrides.pub}
                onChange={(e) => {
                  const val = e.target.value;
                  setOverrides((p) => ({ ...p, pub: val }));
                  if (preview) applyOverridePub(val, preview, siteList);
                }}
                style={{ width: "100%", boxSizing: "border-box", fontSize: 13 }}
              />
              {overrides.pub.trim() && (
                <div
                  style={{
                    fontSize: 11,
                    marginTop: 4,
                    color: overrideCandidates.length
                      ? "var(--color-text-success)"
                      : "var(--color-text-warning)",
                  }}
                >
                  {overrideCandidates.length
                    ? `✓ ${overrideCandidates.length} match${overrideCandidates.length > 1 ? "es" : ""}: ${overrideCandidates
                        .slice(0, 2)
                        .map((s) => s.name)
                        .join(", ")}${overrideCandidates.length > 2 ? "…" : ""}`
                    : siteList.length
                      ? "⚠ No match in site lookups"
                      : "Load FT file first to validate"}
                </div>
              )}
            </div>
          </div>
        </div>
      </details>

      <StatusBar status={status} />

      {preview && !processing && (
        <div
          style={{
            display: "flex",
            alignItems: "center",
            justifyContent: "space-between",
            padding: "12px 16px",
            borderRadius: 10,
            background: "var(--color-background-secondary)",
            border: "0.5px solid var(--color-border-tertiary)",
            marginBottom: "1rem",
          }}
        >
          <div>
            <div style={{ fontSize: 14, fontWeight: 600, marginBottom: 2 }}>
              Match each publisher to a site
            </div>
            <div style={{ fontSize: 12, color: "var(--color-text-secondary)" }}>
              {written} new placement{written !== 1 ? "s" : ""} ·{" "}
              {preview.rows.filter((r) => r.skipped).length} already in sheet
            </div>
          </div>
          <button
            onClick={handleDownload}
            style={{
              fontWeight: 600,
              display: "flex",
              alignItems: "center",
              gap: 7,
              padding: "9px 18px",
              borderRadius: 8,
              fontSize: 13,
              flexShrink: 0,
            }}
          >
            Apply &amp; build file{" "}
            <i className="ti ti-arrow-right" style={{ fontSize: 14 }} />
          </button>
        </div>
      )}

      <div
        style={{ display: "flex", gap: 8, marginBottom: preview ? "1rem" : 0 }}
      >
        <button
          onClick={handlePreview}
          disabled={!prereqFile || !ftFile || processing}
          style={{
            opacity: !prereqFile || !ftFile ? 0.4 : 1,
            display: "flex",
            alignItems: "center",
            gap: 6,
          }}
        >
          <i className="ti ti-eye" style={{ fontSize: 14 }} />
          {processing ? "Processing…" : "Preview"}
        </button>
        {(prereqFile || ftFile || preview) && (
          <button
            onClick={reset}
            style={{
              marginLeft: "auto",
              color: "var(--color-text-secondary)",
              display: "flex",
              alignItems: "center",
              gap: 6,
            }}
          >
            <i className="ti ti-refresh" style={{ fontSize: 14 }} /> Reset
          </button>
        )}
      </div>

      {preview && (
        <div>
          <StatCards rows={preview.rows} />
          {attention > 0 && (
            <div
              style={{
                padding: "8px 12px",
                borderRadius: 8,
                background: "var(--color-background-warning)",
                border: "0.5px solid var(--color-border-warning)",
                fontSize: 13,
                color: "var(--color-text-warning)",
                marginBottom: "1rem",
                display: "flex",
                gap: 8,
                alignItems: "center",
              }}
            >
              <i className="ti ti-alert-triangle" style={{ flexShrink: 0 }} />
              Use the Site &amp; ID dropdown to resolve publishers before
              downloading.
            </div>
          )}
          <PreviewTable rows={preview.rows} onChangeRow={handleChangeRow} />
        </div>
      )}
    </div>
  );
}

function TagCleanerTab() {
  const [file, setFile] = useState(null);
  const [status, setStatus] = useState(null);
  const [preview, setPreview] = useState(null);
  const [processing, setProcessing] = useState(false);
  const cleanedBlobRef = useRef(null);

  const reset = () => {
    setFile(null);
    setPreview(null);
    setStatus(null);
    cleanedBlobRef.current = null;
  };

  const handlePreview = async () => {
    if (!file) return;
    setProcessing(true);
    setStatus({ type: "info", msg: "Cleaning file…" });
    try {
      const rawBuf = await file.arrayBuffer();
      const { blob, stats } = await cleanXlsxInPlace(rawBuf);
      cleanedBlobRef.current = blob;

      const cleanedBuf = await blob.arrayBuffer();
      const wb = XLSX.read(cleanedBuf, { type: "array", cellDates: true });
      const firstSheet = wb.SheetNames[0];
      const aoa = XLSX.utils.sheet_to_json(wb.Sheets[firstSheet], {
        header: 1,
        defval: "",
      });

      setPreview({ sheetName: firstSheet, rows: aoa, stats });
      setStatus({
        type: "success",
        msg: `${stats.urlsFixed} URL(s) cleaned, ${stats.colsRemoved} Static_Clicktag column(s) removed.`,
      });
    } catch (err) {
      setStatus({ type: "error", msg: err.message });
    }
    setProcessing(false);
  };

  const handleDownload = () => {
    if (!cleanedBlobRef.current || !file) return;
    const a = document.createElement("a");
    a.href = URL.createObjectURL(cleanedBlobRef.current);
    a.download = file.name.replace(/\.(xlsx?|xlsm)$/i, "") + "_cleaned.xlsx";
    a.click();
    URL.revokeObjectURL(a.href);
  };

  const handleLiveTracker = async () => {
    if (!cleanedBlobRef.current) return;
    setProcessing(true);
    setStatus({ type: "info", msg: "Building live trackers…" });
    try {
      const rawBuf = await cleanedBlobRef.current.arrayBuffer();

      // ── ZIP helpers ──────────────────────────────────────────────────────
      const CRC_T = (() => {
        const t = new Uint32Array(256);
        for (let i = 0; i < 256; i++) {
          let c = i;
          for (let j = 0; j < 8; j++)
            c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
          t[i] = c;
        }
        return t;
      })();
      const crc32 = (d) => {
        let c = 0xffffffff;
        for (let i = 0; i < d.length; i++)
          c = CRC_T[(c ^ d[i]) & 0xff] ^ (c >>> 8);
        return (c ^ 0xffffffff) >>> 0;
      };
      const r16 = (b, o) => b[o] | (b[o + 1] << 8);
      const r32 = (b, o) =>
        (b[o] | (b[o + 1] << 8) | (b[o + 2] << 16) | (b[o + 3] << 24)) >>> 0;
      const w16 = (v) => [v & 0xff, (v >> 8) & 0xff];
      const w32 = (v) => [
        v & 0xff,
        (v >> 8) & 0xff,
        (v >> 16) & 0xff,
        (v >> 24) & 0xff,
      ];
      const cat = (arrays) => {
        const total = arrays.reduce((s, a) => s + a.length, 0);
        const out = new Uint8Array(total);
        let off = 0;
        for (const a of arrays) {
          out.set(a, off);
          off += a.length;
        }
        return out;
      };

      // ── Parse ZIP ────────────────────────────────────────────────────────
      const b = new Uint8Array(rawBuf);
      const len = b.length;
      let eocdPos = -1;
      for (let i = len - 22; i >= Math.max(0, len - 65557); i--) {
        if (
          b[i] === 0x50 &&
          b[i + 1] === 0x4b &&
          b[i + 2] === 0x05 &&
          b[i + 3] === 0x06
        ) {
          eocdPos = i;
          break;
        }
      }
      if (eocdPos < 0) throw new Error("Not a valid xlsx file");
      const entryCount = r16(b, eocdPos + 10);
      const cdOffset = r32(b, eocdPos + 16);
      const entries = [];
      let cdPos = cdOffset;
      for (let i = 0; i < entryCount; i++) {
        if (r32(b, cdPos) !== 0x02014b50)
          throw new Error("Bad central directory");
        const compression = r16(b, cdPos + 10);
        const compSize = r32(b, cdPos + 20);
        const fnLen = r16(b, cdPos + 28);
        const extraLen = r16(b, cdPos + 30);
        const commentLen = r16(b, cdPos + 32);
        const localOffset = r32(b, cdPos + 42);
        const fname = new TextDecoder().decode(
          b.slice(cdPos + 46, cdPos + 46 + fnLen),
        );
        const lhFnLen = r16(b, localOffset + 26);
        const lhExtraLen = r16(b, localOffset + 28);
        const dataStart = localOffset + 30 + lhFnLen + lhExtraLen;
        entries.push({
          fname,
          compression,
          compData: b.slice(dataStart, dataStart + compSize),
        });
        cdPos += 46 + fnLen + extraLen + commentLen;
      }

      const decompress = async (entry) => {
        if (entry.compression === 0) return entry.compData;
        const ds = new DecompressionStream("deflate-raw");
        const w = ds.writable.getWriter();
        w.write(entry.compData);
        w.close();
        const chunks = [];
        const r = ds.readable.getReader();
        while (true) {
          const { done, value } = await r.read();
          if (done) break;
          chunks.push(value);
        }
        return cat(chunks);
      };

      const fileMap = {};
      for (const entry of entries)
        fileMap[entry.fname] = await decompress(entry);

      // ── Read AOA from sharedStrings + sheet to extract metadata ──────────
      // Use XLSX.js on the cleaned blob to get structured data
      const wb = XLSX.read(rawBuf, { type: "array", cellDates: true });

      // Find the sheet (first sheet that has "pixel" column)
      let targetSheetName = null;
      let aoa = null;
      for (const sn of wb.SheetNames) {
        const rows = XLSX.utils.sheet_to_json(wb.Sheets[sn], {
          header: 1,
          defval: "",
        });
        // Look for header row with "pixel" column
        const hdrRowIdx = rows.findIndex((row) =>
          row.some((cell) => String(cell).toLowerCase().trim() === "pixel"),
        );
        if (hdrRowIdx >= 0) {
          targetSheetName = sn;
          aoa = rows;
          break;
        }
      }
      if (!targetSheetName || !aoa)
        throw new Error(
          "No sheet with 'pixel' column found in the cleaned file.",
        );

      // ── Extract advertiser ID from row 5 (index 4): e.g. "Sleepwell (EV) [37035]" ──
      // Scan rows 0-9 for a cell containing [...] with a number
      let advertiserID = "";
      for (let r = 0; r < Math.min(10, aoa.length); r++) {
        for (const cell of aoa[r]) {
          const m = String(cell).match(/\[(\d+)\]/);
          if (m) {
            advertiserID = m[1];
            break;
          }
        }
        if (advertiserID) break;
      }
      if (!advertiserID)
        throw new Error(
          "Could not find Advertiser ID (expected [number] in first 10 rows).",
        );

      // ── Extract campaign ID from row 7 (index 6): a standalone number cell ──
      let campaignID = "";
      // Scan rows 5-9 for a cell that is purely numeric and looks like a campaign ID
      for (let r = 4; r < Math.min(12, aoa.length); r++) {
        for (const cell of aoa[r]) {
          const s = String(cell).trim();
          if (/^\d{5,7}$/.test(s)) {
            campaignID = s;
            break;
          }
        }
        if (campaignID) break;
      }
      if (!campaignID)
        throw new Error(
          "Could not find Campaign ID (expected 5-7 digit number in rows 5-12).",
        );

      // ── Find header row and column indices ───────────────────────────────
      let hdrRowIdx = -1;
      let placIDCol = -1,
        pixelCol = -1;
      for (let r = 0; r < aoa.length; r++) {
        const row = aoa[r];
        for (let c = 0; c < row.length; c++) {
          const h = String(row[c]).toLowerCase().trim();
          if (h === "placement_id") placIDCol = c;
          if (h === "pixel") pixelCol = c;
        }
        if (placIDCol >= 0 && pixelCol >= 0) {
          hdrRowIdx = r;
          break;
        }
      }
      if (hdrRowIdx < 0)
        throw new Error(
          "Could not find header row with 'placement_id' and 'pixel' columns.",
        );

      // ── Find sheet XML path ──────────────────────────────────────────────
      let sheetPath = null;
      if (fileMap["xl/workbook.xml"] && fileMap["xl/_rels/workbook.xml.rels"]) {
        const wbStr = new TextDecoder().decode(fileMap["xl/workbook.xml"]);
        const relsStr = new TextDecoder().decode(
          fileMap["xl/_rels/workbook.xml.rels"],
        );
        // Find the target sheet name
        const escapedName = targetSheetName.replace(
          /[.*+?^${}()|[\]\\]/g,
          "\\$&",
        );
        const rIdM =
          wbStr.match(
            new RegExp(`name="${escapedName}"[^>]+r:id="([^"]+)"`, "i"),
          ) ||
          wbStr.match(
            new RegExp(`r:id="([^"]+)"[^>]+name="${escapedName}"`, "i"),
          );
        if (rIdM) {
          const rId = rIdM[1];
          const tM =
            relsStr.match(new RegExp(`Id="${rId}"[^>]+Target="([^"]+)"`)) ||
            relsStr.match(new RegExp(`Target="([^"]+)"[^>]+Id="${rId}"`));
          if (tM) {
            let t = tM[1].replace(/^\//, "");
            if (!t.startsWith("xl/")) t = "xl/" + t;
            if (fileMap[t]) sheetPath = t;
          }
        }
        if (!sheetPath) {
          const allSheets = [...wbStr.matchAll(/<sheet [^>]+>/g)];
          const idx = allSheets.findIndex((m) =>
            new RegExp(`name="${targetSheetName}"`, "i").test(m[0]),
          );
          if (idx >= 0) {
            const c = `xl/worksheets/sheet${idx + 1}.xml`;
            if (fileMap[c]) sheetPath = c;
          }
        }
      }
      if (!sheetPath) {
        sheetPath = Object.keys(fileMap).find(
          (k) => k.startsWith("xl/worksheets/sheet") && k.endsWith(".xml"),
        );
      }
      if (!sheetPath) throw new Error("Cannot find sheet XML.");

      // ── Patch the sheet XML: replace pixel column cells with live tracker URLs ──
      let sheetXml = new TextDecoder().decode(fileMap[sheetPath]);

      // Build a map: Excel row number → placement ID
      // hdrRowIdx is 0-based in aoa; Excel row = hdrRowIdx + 1 (1-based)
      // Data rows start at hdrRowIdx + 1 in aoa = Excel row hdrRowIdx + 2
      const placIDsByExcelRow = {};
      for (let r = hdrRowIdx + 1; r < aoa.length; r++) {
        const placID = String(aoa[r][placIDCol] || "").trim();
        if (placID && /^\d+$/.test(placID)) {
          const excelRow = r + 1; // 0-based aoa → 1-based Excel
          placIDsByExcelRow[excelRow] = placID;
        }
      }

      // Column letter for pixelCol
      const numToCol = (n) => {
        let s = "";
        n++;
        while (n > 0) {
          n--;
          s = String.fromCharCode(65 + (n % 26)) + s;
          n = Math.floor(n / 26);
        }
        return s;
      };
      const pixelColLetter = numToCol(pixelCol);

      let trackerCount = 0;

      // Replace each pixel cell with live tracker URL
      // Match <c r="COL{ROW}" ...>...</c> where COL === pixelColLetter
      sheetXml = sheetXml.replace(
        new RegExp(
          `<c\\s+r="${pixelColLetter}(\\d+)"([^>]*?)(?:\\/>|>([\\s\\S]*?)<\\/c>)`,
          "g",
        ),
        (match, rowNum, attrs, inner) => {
          const excelRow = parseInt(rowNum, 10);
          const placID = placIDsByExcelRow[excelRow];
          if (!placID) return match; // no placement ID for this row — leave unchanged

          const url = `https://ad-events.flashtalking.com/ft.event?${advertiserID};${campaignID};${placID};50126;201;[cachebuster]`;
          trackerCount++;

          // Write as inline string cell, preserving any style attribute
          const sM = attrs.match(/\bs="(\d+)"/);
          const sAttr = sM ? ` s="${sM[1]}"` : "";
          return `<c r="${pixelColLetter}${excelRow}"${sAttr} t="inlineStr"><is><t xml:space="preserve">${url}</t></is></c>`;
        },
      );

      // Also handle rows where pixel cell doesn't exist yet (empty) — insert new cells
      // We need to inject cells for rows in placIDsByExcelRow that weren't matched above
      const matchedRows = new Set();
      const checkRe = new RegExp(`<c\\s+r="${pixelColLetter}(\\d+)"`, "g");
      let checkM;
      while ((checkM = checkRe.exec(sheetXml)) !== null) {
        matchedRows.add(parseInt(checkM[1], 10));
      }

      // For unmatched rows, inject the cell into the existing <row r="N"> element
      for (const [excelRowStr, placID] of Object.entries(placIDsByExcelRow)) {
        const excelRow = parseInt(excelRowStr, 10);
        if (matchedRows.has(excelRow)) continue;

        const url = `https://ad-events.flashtalking.com/ft.event?${advertiserID};${campaignID};${placID};50126;201;[cachebuster]`;
        const newCell = `<c r="${pixelColLetter}${excelRow}" t="inlineStr"><is><t xml:space="preserve">${url}</t></is></c>`;

        // Find the row and append cell before </row>
        sheetXml = sheetXml.replace(
          new RegExp(`(<row[^>]+r="${excelRow}"[^>]*>)([\\s\\S]*?)(<\\/row>)`),
          (full, open, cells, close) => {
            trackerCount++;
            return open + cells + newCell + close;
          },
        );
      }

      fileMap[sheetPath] = new TextEncoder().encode(sheetXml);

      // ── Rebuild ZIP ──────────────────────────────────────────────────────
      const locals = [],
        cds = [];
      let offset = 0;
      const enc = new TextEncoder();
      for (const [fname, data] of Object.entries(fileMap)) {
        const fn = enc.encode(fname);
        const crc = crc32(data);
        const sz = data.length;
        const lh = new Uint8Array([
          0x50,
          0x4b,
          0x03,
          0x04,
          0x14,
          0x00,
          0x00,
          0x00,
          0x00,
          0x00,
          0x00,
          0x00,
          0x00,
          0x00,
          ...w32(crc),
          ...w32(sz),
          ...w32(sz),
          ...w16(fn.length),
          0x00,
          0x00,
          ...fn,
        ]);
        const cd = new Uint8Array([
          0x50,
          0x4b,
          0x01,
          0x02,
          0x14,
          0x00,
          0x14,
          0x00,
          0x00,
          0x00,
          0x00,
          0x00,
          0x00,
          0x00,
          0x00,
          0x00,
          ...w32(crc),
          ...w32(sz),
          ...w32(sz),
          ...w16(fn.length),
          0x00,
          0x00,
          0x00,
          0x00,
          0x00,
          0x00,
          0x00,
          0x00,
          0x00,
          0x00,
          0x00,
          0x00,
          ...w32(offset),
          ...fn,
        ]);
        locals.push(lh, data);
        cds.push(cd);
        offset += lh.length + sz;
      }
      const cdData = cat(cds);
      const n = Object.keys(fileMap).length;
      const eocd = new Uint8Array([
        0x50,
        0x4b,
        0x05,
        0x06,
        0x00,
        0x00,
        0x00,
        0x00,
        ...w16(n),
        ...w16(n),
        ...w32(cdData.length),
        ...w32(offset),
        0x00,
        0x00,
      ]);
      const newZip = cat([...locals, cdData, eocd]);

      const blob = new Blob([newZip.buffer], {
        type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      });

      // ── Download ─────────────────────────────────────────────────────────
      const a = document.createElement("a");
      a.href = URL.createObjectURL(blob);
      a.download =
        file.name.replace(/\.(xlsx?|xlsm)$/i, "") + "_live_trackers.xlsx";
      a.click();
      URL.revokeObjectURL(a.href);

      setStatus({
        type: "success",
        msg: `Done — ${trackerCount} live tracker URL${trackerCount !== 1 ? "s" : ""} written. Advertiser ID: ${advertiserID}, Campaign ID: ${campaignID}.`,
      });
    } catch (err) {
      setStatus({ type: "error", msg: "Live tracker failed: " + err.message });
    }
    setProcessing(false);
  };

  return (
    <div>
      <p
        style={{
          margin: "0 0 1.25rem",
          fontSize: 13,
          color: "var(--color-text-secondary)",
        }}
      >
        Removes{" "}
        <code
          style={{
            fontSize: 12,
            padding: "1px 5px",
            borderRadius: 4,
            background: "var(--color-background-secondary)",
          }}
        >
          &us_privacy=${"{US_PRIVACY}"}
        </code>{" "}
        from every URL in the sheet, and deletes the{" "}
        <code
          style={{
            fontSize: 12,
            padding: "1px 5px",
            borderRadius: 4,
            background: "var(--color-background-secondary)",
          }}
        >
          Static_Clicktag1
        </code>{" "}
        column. Formatting, styles and column widths are preserved.
      </p>

      <DropZone
        step="1"
        label="FT tags file (.xlsx)"
        file={file}
        onFile={(f) => {
          setFile(f);
          setPreview(null);
          setStatus(null);
          cleanedBlobRef.current = null;
        }}
        accept=".xlsx,.xls,.xlsm"
      />

      <StatusBar status={status} />

      <div
        style={{
          display: "flex",
          gap: 8,
          marginBottom: preview ? "1.25rem" : 0,
          flexWrap: "wrap",
        }}
      >
        <button
          onClick={handlePreview}
          disabled={!file || processing}
          style={{
            opacity: !file ? 0.4 : 1,
            display: "flex",
            alignItems: "center",
            gap: 6,
          }}
        >
          <i className="ti ti-eye" style={{ fontSize: 14 }} />
          {processing ? "Processing…" : "Preview & Clean"}
        </button>

        {preview && (
          <button
            onClick={handleDownload}
            style={{
              fontWeight: 500,
              display: "flex",
              alignItems: "center",
              gap: 6,
            }}
          >
            <i className="ti ti-download" style={{ fontSize: 14 }} /> Download
            cleaned file
          </button>
        )}

        {preview && (
          <button
            onClick={handleLiveTracker}
            disabled={processing}
            style={{
              fontWeight: 500,
              display: "flex",
              alignItems: "center",
              gap: 6,
              background: "var(--color-background-success)",
              color: "var(--color-text-success)",
              border: "0.5px solid var(--color-border-success)",
            }}
          >
            <i className="ti ti-broadcast" style={{ fontSize: 14 }} />
            {processing ? "Building…" : "Create Live Trackers"}
          </button>
        )}

        {(file || preview) && (
          <button
            onClick={reset}
            style={{
              marginLeft: "auto",
              color: "var(--color-text-secondary)",
              display: "flex",
              alignItems: "center",
              gap: 6,
            }}
          >
            <i className="ti ti-refresh" style={{ fontSize: 14 }} /> Reset
          </button>
        )}
      </div>

      {preview && (
        <div>
          <div
            style={{
              display: "grid",
              gridTemplateColumns: "repeat(3,1fr)",
              gap: 8,
              marginBottom: "1rem",
            }}
          >
            {[
              { label: "Sheet", value: preview.sheetName },
              { label: "URLs fixed", value: preview.stats.urlsFixed },
              { label: "Columns removed", value: preview.stats.colsRemoved },
            ].map((s) => (
              <div
                key={s.label}
                style={{
                  padding: "10px 14px",
                  borderRadius: 10,
                  background: "var(--color-background-secondary)",
                  border: "0.5px solid var(--color-border-tertiary)",
                }}
              >
                <div
                  style={{
                    fontSize: 11,
                    color: "var(--color-text-secondary)",
                    marginBottom: 3,
                  }}
                >
                  {s.label}
                </div>
                <div style={{ fontSize: 20, fontWeight: 600 }}>{s.value}</div>
              </div>
            ))}
          </div>

          {/* Live tracker info banner */}
          <div
            style={{
              padding: "8px 12px",
              borderRadius: 8,
              background: "var(--color-background-info)",
              border: "0.5px solid var(--color-border-info)",
              fontSize: 12,
              color: "var(--color-text-info)",
              marginBottom: "1rem",
            }}
          >
            <i className="ti ti-info-circle" style={{ marginRight: 6 }} />
            After downloading the cleaned file, click{" "}
            <strong>Create Live Trackers</strong> to generate a new file with
            live tracker URLs in the pixel column.
          </div>

          <div
            style={{
              fontSize: 12,
              fontWeight: 500,
              marginBottom: 8,
              color: "var(--color-text-secondary)",
            }}
          >
            Preview: {preview.sheetName} (first 20 rows of the cleaned file)
          </div>
          <div
            style={{
              overflowX: "auto",
              borderRadius: 8,
              border: "0.5px solid var(--color-border-secondary)",
            }}
          >
            <table
              style={{
                width: "100%",
                borderCollapse: "collapse",
                fontSize: 12,
              }}
            >
              <tbody>
                {preview.rows.slice(0, 20).map((row, ri) => (
                  <tr
                    key={ri}
                    style={{
                      borderBottom: "0.5px solid var(--color-border-tertiary)",
                    }}
                  >
                    {row.slice(0, 12).map((cell, ci) => (
                      <td
                        key={ci}
                        style={{
                          padding: "5px 10px",
                          maxWidth: 220,
                          overflow: "hidden",
                          textOverflow: "ellipsis",
                          whiteSpace: "nowrap",
                        }}
                        title={String(cell)}
                      >
                        {String(cell)}
                      </td>
                    ))}
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </div>
      )}
    </div>
  );
}
export default function FTAutoFiller() {
  const [tab, setTab] = useState("trackers");
  const TABS = [
    { id: "trackers", label: "Trackers", icon: "ti-target" },
    { id: "tags", label: "Tags", icon: "ti-code" },
    { id: "dentsu", label: "Dentsu", icon: "ti-building" },
    { id: "cleaner", label: "Tag Cleaner", icon: "ti-sparkles" },
  ];
  return (
    <div style={{ padding: "1.5rem 0", maxWidth: 820 }}>
      <div style={{ marginBottom: "1.25rem" }}>
        <h2 style={{ margin: "0 0 4px", fontSize: 18, fontWeight: 600 }}>
          FT AutoFiller
        </h2>
        <p
          style={{
            margin: 0,
            fontSize: 13,
            color: "var(--color-text-secondary)",
          }}
        >
          Flashtalking placement filler + tag cleaner.
        </p>
      </div>
      <div
        style={{
          display: "flex",
          gap: 2,
          marginBottom: "1.5rem",
          borderBottom: "0.5px solid var(--color-border-tertiary)",
        }}
      >
        {TABS.map((t) => (
          <button
            key={t.id}
            onClick={() => setTab(t.id)}
            style={{
              padding: "7px 16px",
              background: "none",
              cursor: "pointer",
              border: "none",
              borderBottom:
                tab === t.id
                  ? "2px solid var(--color-text-primary)"
                  : "2px solid transparent",
              fontSize: 13,
              fontWeight: tab === t.id ? 600 : 400,
              color:
                tab === t.id
                  ? "var(--color-text-primary)"
                  : "var(--color-text-secondary)",
              marginBottom: "-0.5px",
              borderRadius: 0,
              display: "flex",
              alignItems: "center",
              gap: 6,
            }}
          >
            <i className={`ti ${t.icon}`} style={{ fontSize: 14 }} />
            {t.label}
          </button>
        ))}
      </div>
      {tab === "cleaner" ? (
        <TagCleanerTab key="cleaner" />
      ) : (
        <FillerTab key={tab} mode={tab} />
      )}
    </div>
  );
}
