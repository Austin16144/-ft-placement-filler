import "./FTAutoFiller.css";
import {
  useState,
  useRef,
  useCallback,
  useEffect,
  useLayoutEffect,
} from "react";
import { createPortal } from "react-dom";
import * as XLSX from "xlsx";

const MONTH_MAP = {
  jan: "01",
  january: "01",
  feb: "02",
  february: "02",
  mar: "03",
  march: "03",
  apr: "04",
  april: "04",
  may: "05",
  jun: "06",
  june: "06",
  jul: "07",
  july: "07",
  aug: "08",
  august: "08",
  sep: "09",
  sept: "09",
  september: "09",
  oct: "10",
  october: "10",
  nov: "11",
  november: "11",
  dec: "12",
  december: "12",
};

function pad2(n) {
  return String(n).padStart(2, "0");
}

function formatDate(v) {
  if (!v) return "";
  if (v instanceof Date) {
    const d = new Date(v.getTime() - v.getTimezoneOffset() * 60000);
    return d.toISOString().slice(0, 10);
  }
  let s = String(v).trim();
  if (!s) return "";
  if (/^\d{4}-\d{2}-\d{2}$/.test(s)) return s;
  if (/^\d{2}-\d{2}-\d{4}$/.test(s))
    return `${s.slice(6)}-${s.slice(3, 5)}-${s.slice(0, 2)}`;
  if (/^\d{5}$/.test(s)) {
    const d = new Date(Math.round((Number(s) - 25569) * 86400 * 1000));
    return d.toISOString().slice(0, 10);
  }
  // Strip ordinal suffixes like "19th", "22nd", "1st", "3rd" which break
  // native Date parsing (e.g. "19th Jun 2026", "22nd July 2026").
  const cleaned = s.replace(/\b(\d{1,2})(st|nd|rd|th)\b/gi, "$1");
  // "19 Jun 2026" / "19 June 2026" (day month year, textual month)
  let m = cleaned.match(/^(\d{1,2})\s+([A-Za-z]+)\s+(\d{4})$/);
  if (m) {
    const mon = MONTH_MAP[m[2].toLowerCase()];
    if (mon) return `${m[3]}-${mon}-${pad2(m[1])}`;
  }
  // "Jun 19, 2026" / "June 19 2026" (month day year, textual month)
  m = cleaned.match(/^([A-Za-z]+)\s+(\d{1,2}),?\s+(\d{4})$/);
  if (m) {
    const mon = MONTH_MAP[m[1].toLowerCase()];
    if (mon) return `${m[3]}-${mon}-${pad2(m[2])}`;
  }
  const d = new Date(cleaned);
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
  return "1x1";
}

function isCheil(pn) {
  return /cheil/i.test(pn);
}

function cheilKey(pn) {
  return pn.toLowerCase().trim();
}

function nonCheilKey(pn) {
  return pn.toLowerCase().trim().replace(/\s+/g, " ");
}

function extractPublisherFromPlacement(pn) {
  const parts = pn.split(/[_|]/);
  return parts[0] || "";
}

// Tags-mode placements are formatted as 5 pipe-delimited segments, e.g.
// "x|gdn|x|x|x" — the publisher lives in the second segment (index 1),
// not the first. This is distinct from trackers/dentsu naming, where the
// publisher leads the string (handled by extractPublisherFromPlacement above).
function extractPublisherFromTagPlacement(pn) {
  const parts = pn.split("|");
  if (parts.length >= 2) {
    const seg = parts[1].trim();
    if (seg) return seg;
  }
  return extractPublisherFromPlacement(pn);
}

function xmlEsc(str) {
  return str
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&apos;");
}

function colIndex(letter) {
  let n = 0;
  for (const ch of letter) {
    n = n * 26 + (ch.charCodeAt(0) - 64);
  }
  return n - 1;
}

// Publishers that should always resolve to Vodafone_VI-IM, site ID 23031,
// regardless of which of these variant names appears in the prereq sheet.
// Matching is done on an alphanumeric-only, lowercased version of the string,
// so "infomoads", "infomo ads", "Infomo-Ads", "INFOMO_ADS" etc. all match.
const VODAFONE_VI_IM_ALIASES = ["infomoads", "viads", "vodafoneviads", "ctv"];
const VODAFONE_VI_IM_NAME = "Vodafone_VI-IM";
const VODAFONE_VI_IM_ID = 23031;

// Jio Hotstar / MyJio special-case -> always force Jio IN by ID.
const JIO_IN_ID = 22859;

// Samsung TV -> Samsung Ads special-case.
const SAMSUNG_ADS_ID = 19855;

function alnumKey(s) {
  return String(s || "")
    .toLowerCase()
    .replace(/[^a-z0-9]/g, "");
}

function applyPublisherOverrideRules(rawPub, siteList) {
  if (!rawPub) return null;
  const q = alnumKey(rawPub);
  if (!q) return null;

  // Rule: Infomo Ads / VI Ads / Vodafone VI Ads / CTV -> Vodafone_VI-IM (23031)
  if (
    VODAFONE_VI_IM_ALIASES.some((alias) => q === alias || q.includes(alias))
  ) {
    const forced = siteList.find((s) => s.id === VODAFONE_VI_IM_ID);
    return forced || { name: VODAFONE_VI_IM_NAME, id: VODAFONE_VI_IM_ID };
  }

  // Rule: MyJio -> Jio IN (never Jio Hotstar), matched strictly by site ID.
  if (q.includes("myjio")) {
    const forced = siteList.find((s) => s.id === JIO_IN_ID);
    if (forced) return forced;
    return { name: "Jio IN", id: JIO_IN_ID };
  }

  // Rule: Samsung TV -> Samsung Ads (19855)
  if (q.includes("samsung")) {
    const forced = siteList.find((s) => s.id === SAMSUNG_ADS_ID);
    if (forced) return forced;
  }

  return null;
}

function getCandidates(q, siteList) {
  if (!q || !siteList || !siteList.length) return [];
  q = q.toLowerCase().trim();
  const results = [];
  const seen = new Set();
  for (const s of siteList) {
    if (!seen.has(s.id) && s.name.toLowerCase().startsWith(q)) {
      seen.add(s.id);
      results.push(s);
    }
  }
  if (!results.length) {
    for (const s of siteList) {
      if (!seen.has(s.id) && s.name.toLowerCase().includes(q)) {
        seen.add(s.id);
        results.push(s);
      }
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
    const an = a.name.toLowerCase();
    const bn = b.name.toLowerCase();
    const aEx = an === q || an.startsWith(q + " (") ? 0 : 1;
    const bEx = bn === q || bn.startsWith(q + " (") ? 0 : 1;
    if (aEx !== bEx) return aEx - bEx;
    return (/\bin\b/i.test(a.name) ? 0 : 1) - (/\bin\b/i.test(b.name) ? 0 : 1);
  });
  return results;
}

function pickBest(candidates, rawPub, siteList) {
  // Forced overrides take absolute priority, for ALL publishers/placements.
  const forced = applyPublisherOverrideRules(rawPub, siteList || []);
  if (forced) return forced;
  if (!candidates.length) return null;
  // Strictly prefer the "IN" variant whenever duplicate-style names exist
  // (e.g. "Adsock" vs "Adsock IN" -> pick "Adsock IN").
  return candidates.find((s) => /\bin\b/i.test(s.name)) || candidates[0];
}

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
  let lastDataRowIdx = DATA_IDX - 1;
  for (let r = DATA_IDX; r < importSheet.length; r++) {
    const row = importSheet[r] || [];
    const pn = cols.pn !== undefined ? String(row[cols.pn] || "").trim() : "";
    if (pn) lastDataRowIdx = r;
  }
  const outRowIdx = lastDataRowIdx + 1;
  const existNonCheil = new Set();
  const existCheil = new Set();
  // Track existing rows that are already in the sheet but have no landing
  // page (Clicktag_1) filled in. A matching prereq entry can later be used
  // to fill in just that one missing cell — every other field on the
  // existing row (site, dimensions, dates, type, etc.) is left completely
  // untouched no matter what.
  const incompleteByNonCheilKey = new Map();
  const incompleteByCheilKey = new Map();
  for (let r = TMPL_IDX; r < importSheet.length; r++) {
    const row = importSheet[r] || [];
    const pn = cols.pn !== undefined ? String(row[cols.pn] || "").trim() : "";
    if (!pn) continue;
    if (isCheil(pn)) existCheil.add(cheilKey(pn));
    else existNonCheil.add(nonCheilKey(pn));

    const get = (idx) =>
      idx !== undefined ? String(row[idx] || "").trim() : "";
    const missingLP = cols.ct !== undefined && !get(cols.ct);
    if (missingLP) {
      const rowInfo = { rowNum: r + 1, pn };
      if (isCheil(pn)) incompleteByCheilKey.set(cheilKey(pn), rowInfo);
      else incompleteByNonCheilKey.set(nonCheilKey(pn), rowInfo);
    }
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
    incompleteByNonCheilKey,
    incompleteByCheilKey,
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

function mergeBestIntoCandidates(candidates, best) {
  if (!best) return candidates;
  if (candidates.some((c) => c.id === best.id)) return candidates;
  return [best, ...candidates];
}

function buildOutputRows(placements, ftData, mode, overrides) {
  const {
    siteList,
    existNonCheil,
    existCheil,
    incompleteByNonCheilKey,
    incompleteByCheilKey,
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
      skipReason = "",
      patchRowNum = 0;
    if (isCheil(pn)) {
      const key = cheilKey(pn);
      if (existCheil.has(key) || writtenCheil.has(key)) {
        skipped = true;
        skipReason = existCheil.has(key)
          ? "already in sheet"
          : "duplicate in prereq";
        const incomplete = incompleteByCheilKey.get(key);
        if (existCheil.has(key) && incomplete) {
          patchRowNum = incomplete.rowNum;
        }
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
        const incomplete = incompleteByNonCheilKey.get(key);
        if (existNonCheil.has(key) && incomplete) {
          patchRowNum = incomplete.rowNum;
        }
      } else {
        writtenNonCheil.add(key);
      }
    }
    const pubRaw =
      p.pub ||
      overrides.pub ||
      (mode === "tags"
        ? extractPublisherFromTagPlacement(pn)
        : extractPublisherFromPlacement(pn));
    const effectivePub = overrides.pub?.trim() ? overrides.pub.trim() : pubRaw;
    const rawCandidates = getCandidates(effectivePub, siteList);
    const best = pickBest(rawCandidates, effectivePub, siteList);
    const candidates = mergeBestIntoCandidates(rawCandidates, best);
    const sd = formatDate(overrides.sd || p.sd || tmplSD || sheetSD);
    const ed = formatDate(overrides.ed || p.ed || tmplED || sheetED);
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
      selected: true,
      patchRowNum,
      isPatch: !!patchRowNum,
    });
  }
  return results;
}

async function generateXlsx(outputRows, ftData, rawBuf) {
  const { cols, colLetter } = ftData;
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
  const startRow1Based = ftData.outRowIdx + 1;
  sheetXml = sheetXml.replace(
    /<row\s[^>]*r="(\d+)"[^>]*>[\s\S]*?<\/row>|<row\s[^>]*r="(\d+)"[^>]*\/>/g,
    (match, r1, r2) => {
      const rowNum = parseInt(r1 || r2, 10);
      if (rowNum >= startRow1Based) return "";
      return match;
    },
  );
  // Patch existing rows that are already in the sheet but are missing one
  // or more required fields (site, dim, dates, type, landing page). Only
  // the missing cells are inserted — any field that already has a value on
  // the existing row is left completely untouched, and the site is never
  // changed on a row, per request.
  // Fill in the landing page (Clicktag_1) on existing rows that are already
  // in the sheet but don't have one yet. This is the ONLY field ever
  // touched on an existing row — site, dimensions, dates, and placement
  // type are never modified for a placement that's already in the sheet.
  const colLetterToNum = (letters) => {
    let n = 0;
    for (const ch of letters) n = n * 26 + (ch.charCodeAt(0) - 64);
    return n;
  };
  const colNumToLetterGx = (n) => {
    let s = "";
    while (n > 0) {
      n--;
      s = String.fromCharCode(65 + (n % 26)) + s;
      n = Math.floor(n / 26);
    }
    return s;
  };
  const patchRowMap = new Map();
  for (const row of outputRows) {
    if (!row.isPatch || !row.patchRowNum) continue;
    if (row.selected === false) continue;
    if (!row.lp) continue;
    patchRowMap.set(row.patchRowNum, row);
  }
  let patchedCount = 0;
  if (patchRowMap.size > 0 && cols.ct !== undefined) {
    const ctColLetter = colLetter(cols.ct);
    const ctColNum = colLetterToNum(ctColLetter);
    const cellTagRe = /<c\s+r="([A-Z]+)\d+"[^>]*(?:\/>|>[\s\S]*?<\/c>)/g;
    let maxPatchedRow = 0;
    sheetXml = sheetXml.replace(
      /(<row[^>]+r="(\d+)"[^>]*>)([\s\S]*?)(<\/row>)/g,
      (full, open, rowNumStr, cells, close) => {
        const rowNum = parseInt(rowNumStr, 10);
        const row = patchRowMap.get(rowNum);
        if (!row) return full;
        // Find the existing Clicktag_1 cell for this row, if any. Excel
        // commonly leaves a present-but-empty placeholder tag for a blank
        // cell (e.g. <c r="M12" t="inlineStr"></c> with no <is><t>...
        // inside) — a tag merely existing does NOT mean it has real
        // content, so we check the actual inner text, not just presence.
        const existingCtRe = new RegExp(
          `<c r="${ctColLetter}${rowNum}"[^>]*(?:/>|>([\\s\\S]*?)<\\/c>)`,
        );
        const existingMatch = cells.match(existingCtRe);
        const existingInner = existingMatch ? existingMatch[1] || "" : null;
        const hasRealLp =
          existingInner && /<t[^>]*>[^<]*\S[^<]*<\/t>/.test(existingInner);
        if (hasRealLp) return full;
        const newCellXml = `<c r="${ctColLetter}${rowNum}" t="inlineStr"><is><t xml:space="preserve">${xmlEsc(row.lp)}</t></is></c>`;
        patchedCount++;
        maxPatchedRow = Math.max(maxPatchedRow, rowNum);
        let newCells;
        if (existingMatch) {
          // A cell tag already exists for this column but is empty —
          // replace just that tag in place rather than inserting a second
          // one, which would create a duplicate <c r="..."> in the row.
          newCells =
            cells.slice(0, existingMatch.index) +
            newCellXml +
            cells.slice(existingMatch.index + existingMatch[0].length);
        } else {
          // No cell tag exists yet for this column — insert a brand-new
          // one at the correct ascending-column position.
          let insertAt = cells.length;
          let m;
          cellTagRe.lastIndex = 0;
          while ((m = cellTagRe.exec(cells)) !== null) {
            if (colLetterToNum(m[1]) > ctColNum) {
              insertAt = m.index;
              break;
            }
          }
          newCells =
            cells.slice(0, insertAt) + newCellXml + cells.slice(insertAt);
        }
        // Widen this row's spans attribute (if present) so it covers the
        // clicktag column — a stale spans range that excludes a real cell
        // is exactly the kind of inconsistency Excel treats as corrupt.
        const newOpen = open.replace(
          /spans="(\d+):(\d+)"/,
          (spanFull, lo, hi) => {
            const newLo = Math.min(parseInt(lo, 10), ctColNum);
            const newHi = Math.max(parseInt(hi, 10), ctColNum);
            return `spans="${newLo}:${newHi}"`;
          },
        );
        return newOpen + newCells + close;
      },
    );
    // Widen the worksheet's overall <dimension> so it covers the clicktag
    // column for every patched row — the same inconsistency as above, but
    // at the whole-sheet level. This is the most common reason Excel
    // reports "unreadable content" even when the cell data itself is fine.
    if (maxPatchedRow > 0) {
      const dimM = sheetXml.match(
        /<dimension ref="([A-Z]+)(\d+):([A-Z]+)(\d+)"/,
      );
      if (dimM) {
        const [, startCol, startRow, endCol, endRow] = dimM;
        const newStartColNum = Math.min(colLetterToNum(startCol), ctColNum);
        const newEndColNum = Math.max(colLetterToNum(endCol), ctColNum);
        const newEndRow = Math.max(parseInt(endRow, 10), maxPatchedRow);
        sheetXml = sheetXml.replace(
          /<dimension ref="[^"]*"/,
          `<dimension ref="${colNumToLetterGx(newStartColNum)}${startRow}:${colNumToLetterGx(newEndColNum)}${newEndRow}"`,
        );
      }
    }
  }
  let nextRowNum = startRow1Based;
  const tmplRowNum = ftData.TMPL_IDX + 1;
  const tmplStyles = {};
  const tmplCellRe = new RegExp(`<c\s+r="([A-Z]+)${tmplRowNum}"([^>]*)`, "g");
  let tm;
  while ((tm = tmplCellRe.exec(sheetXml)) !== null) {
    const col = tm[1];
    const attrs = tm[2];
    const sM = attrs.match(/\bs="(\d+)"/);
    if (sM) tmplStyles[col] = sM[1];
  }
  const newRowXmls = [];
  for (const row of outputRows) {
    if (row.skipped) continue;
    if (row.selected === false) continue;
    const cells = [];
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
    pushStr(cols.sd, formatDate(row.sd) || "");
    pushStr(cols.ed, formatDate(row.ed) || "");
    pushStr(cols.type, row.type || "Pixel");
    pushStr(cols.ct, row.lp || "");
    if (cells.length) {
      cells.sort((a, b) => a.col - b.col);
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
  return {
    blob: new Blob([newZip.buffer], {
      type: "application/vnd.ms-excel.sheet.macroEnabled.12",
    }),
    patchedCount,
  };
}

async function cleanXlsxInPlace(rawBuf) {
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
  const staticSstIdxs = new Set();
  let urlsFixed = 0;
  if (fileMap["xl/sharedStrings.xml"]) {
    let sst = new TextDecoder().decode(fileMap["xl/sharedStrings.xml"]);
    let siIdx = 0;
    sst.replace(/<si>([\s\S]*?)<\/si>/g, (full, inner) => {
      const tM = inner.match(/<t[^>]*>([\s\S]*?)<\/t>/);
      if (tM && /^static_clicktag\d*$/i.test(decodeEnt(tM[1]).trim()))
        staticSstIdxs.add(siIdx);
      siIdx++;
      return full;
    });
    sst = sst.replace(/<t([^>]*)>([\s\S]*?)<\/t>/g, (full, attrs, content) => {
      const txt = decodeEnt(content);
      if (!/us_privacy/i.test(txt)) return full;
      const cleaned = txt
        .replace(/[?&]us_privacy=[^#\s"'<>]*/gi, "")
        .replace(/\?&/g, "?")
        .replace(/&&+/g, "&")
        .replace(/[?&]$/, "");
      if (cleaned === txt) return full;
      urlsFixed++;
      return `<t${attrs}>${encodeEnt(cleaned)}</t>`;
    });
    fileMap["xl/sharedStrings.xml"] = new TextEncoder().encode(sst);
  }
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
      const rId = ridM[1];
      const tM =
        rels.match(new RegExp(`Id="${rId}"[^>]+Target="([^"]+)"`)) ||
        rels.match(new RegExp(`Target="([^"]+)"[^>]+Id="${rId}"`));
      if (tM) {
        let t = tM[1].replace(/^\//, "");
        if (!t.startsWith("xl/")) t = "xl/" + t;
        if (fileMap[t]) sheetPath = t;
      }
    }
  }
  if (!sheetPath)
    sheetPath = Object.keys(fileMap).find(
      (k) => k.startsWith("xl/worksheets/sheet") && k.endsWith(".xml"),
    );
  if (!sheetPath) throw new Error("No worksheet found in file");
  let sheetXml = new TextDecoder().decode(fileMap[sheetPath]);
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
  sheetXml = sheetXml.replace(
    /<t([^>]*)>([\s\S]*?)<\/t>/g,
    (full, attrs, content) => {
      const txt = decodeEnt(content);
      if (!/us_privacy/i.test(txt)) return full;
      const cleaned = txt
        .replace(/[?&]us_privacy=[^#\s"'<>]*/gi, "")
        .replace(/\?&/g, "?")
        .replace(/&&+/g, "&")
        .replace(/[?&]$/, "");
      if (cleaned === txt) return full;
      urlsFixed++;
      return `<t${attrs}>${encodeEnt(cleaned)}</t>`;
    },
  );
  let colsRemoved = 0;
  if (staticCols.size > 0) {
    const sortedNums = [...staticCols].map(colToNum).sort((a, b) => b - a);
    for (const removeNum of sortedNums) {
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
      sheetXml = sheetXml.replace(
        /(<row\s+[^>]*?)spans="(\d+):(\d+)"/g,
        (full, pre, s, e) => {
          const en = parseInt(e, 10);
          return en >= removeNum
            ? `${pre}spans="${s}:${Math.max(parseInt(s, 10), en - 1)}"`
            : full;
        },
      );
      sheetXml = sheetXml.replace(
        /<dimension\s+ref="([A-Z]+)(\d+):([A-Z]+)(\d+)"/,
        (full, sc, sr, ec, er) => {
          const en = colToNum(ec);
          return en >= removeNum
            ? `<dimension ref="${sc}${sr}:${numToCol(Math.max(colToNum(sc), en - 1))}${er}"`
            : full;
        },
      );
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

function SitePicker({ row, rowIndex, siteList, onChangeRow }) {
  const [query, setQuery] = useState("");
  const [open, setOpen] = useState(false);
  const [rect, setRect] = useState(null);
  const inputWrapRef = useRef(null);
  const dropdownRef = useRef(null);

  const matches = (() => {
    const q = query.trim().toLowerCase();
    if (!q) return [];
    const starts = [];
    const contains = [];
    for (const s of siteList) {
      const ln = s.name.toLowerCase();
      if (ln.startsWith(q)) starts.push(s);
      else if (ln.includes(q)) contains.push(s);
    }
    return [...starts, ...contains].slice(0, 30);
  })();

  const updateRect = useCallback(() => {
    if (!inputWrapRef.current) return;
    const r = inputWrapRef.current.getBoundingClientRect();
    setRect({ top: r.bottom, left: r.left, width: r.width });
  }, []);

  useLayoutEffect(() => {
    if (open) updateRect();
  }, [open, updateRect]);

  useEffect(() => {
    if (!open) return;
    const handler = () => updateRect();
    window.addEventListener("scroll", handler, true);
    window.addEventListener("resize", handler);
    return () => {
      window.removeEventListener("scroll", handler, true);
      window.removeEventListener("resize", handler);
    };
  }, [open, updateRect]);

  // Close the picker when clicking anywhere outside the input or the
  // portal-rendered dropdown (which lives outside this component's DOM tree).
  useEffect(() => {
    if (!open) return;
    const handleClick = (e) => {
      if (
        inputWrapRef.current?.contains(e.target) ||
        dropdownRef.current?.contains(e.target)
      ) {
        return;
      }
      setOpen(false);
    };
    document.addEventListener("mousedown", handleClick);
    return () => document.removeEventListener("mousedown", handleClick);
  }, [open]);

  const pick = (s) => {
    onChangeRow(rowIndex, { siteID: s.id, siteName: s.name });
    setQuery("");
    setOpen(false);
  };

  return (
    <div style={{ marginBottom: 5 }}>
      <div style={{ position: "relative" }} ref={inputWrapRef}>
        <i
          className="ti ti-search"
          style={{
            position: "absolute",
            left: 7,
            top: "50%",
            transform: "translateY(-50%)",
            fontSize: 12,
            color: "var(--color-text-secondary)",
            pointerEvents: "none",
          }}
        />
        <input
          value={query}
          onChange={(e) => {
            setQuery(e.target.value);
            setOpen(true);
          }}
          onFocus={() => setOpen(true)}
          placeholder="Search all sites..."
          style={{
            fontSize: 12,
            width: "100%",
            maxWidth: 235,
            boxSizing: "border-box",
            padding: "4px 6px 4px 24px",
            borderRadius: 6,
            border: "0.5px solid var(--color-border-secondary)",
            background: "var(--color-background-primary)",
            color: "var(--color-text-primary)",
          }}
        />
      </div>
      {open &&
        query.trim() &&
        rect &&
        createPortal(
          <div
            ref={dropdownRef}
            style={{
              position: "fixed",
              zIndex: 9999,
              top: rect.top + 2,
              left: rect.left,
              width: "max-content",
              minWidth: rect.width,
              maxWidth: 320,
              maxHeight: 220,
              overflowY: "auto",
              background: "var(--color-background-primary)",
              border: "0.5px solid var(--color-border-secondary)",
              borderRadius: 8,
              boxShadow: "0 4px 14px rgba(0,0,0,0.35)",
            }}
          >
            {matches.length ? (
              matches.map((s) => (
                <div
                  key={s.id}
                  onMouseDown={(e) => {
                    e.preventDefault();
                    pick(s);
                  }}
                  style={{
                    padding: "6px 10px",
                    fontSize: 12,
                    cursor: "pointer",
                    color: "var(--color-text-primary)",
                    background:
                      s.id === row.siteID
                        ? "var(--color-background-info)"
                        : "transparent",
                    whiteSpace: "nowrap",
                  }}
                  onMouseEnter={(e) =>
                    (e.currentTarget.style.background =
                      "var(--color-background-secondary)")
                  }
                  onMouseLeave={(e) =>
                    (e.currentTarget.style.background =
                      s.id === row.siteID
                        ? "var(--color-background-info)"
                        : "transparent")
                  }
                >
                  {s.name} <span style={{ opacity: 0.6 }}>({s.id})</span>
                </div>
              ))
            ) : (
              <div
                style={{
                  padding: "6px 10px",
                  fontSize: 12,
                  color: "var(--color-text-secondary)",
                }}
              >
                No sites found
              </div>
            )}
          </div>,
          document.body,
        )}
    </div>
  );
}

function PreviewTable({
  rows,
  onChangeRow,
  selectMode,
  onToggleSelect,
  siteList,
  onApplyToPublisher,
}) {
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
              {selectMode && (
                <th
                  style={{
                    padding: "8px 8px",
                    textAlign: "center",
                    fontSize: 11,
                    fontWeight: 600,
                    color: "var(--color-text-secondary)",
                    borderBottom: "0.5px solid var(--color-border-secondary)",
                    width: "3%",
                    whiteSpace: "nowrap",
                  }}
                >
                  <i className="ti ti-check" style={{ fontSize: 12 }} />
                </th>
              )}
              {[
                ["Placement", "33%"],
                ["Publisher", "11%"],
                ["Site & ID", "24%"],
                ["Dim", "6%"],
                ["Start date", "11%"],
                ["End date", "11%"],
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
                  opacity: selectMode && !r.skipped && !r.selected ? 0.45 : 1,
                }}
              >
                {selectMode && (
                  <td style={{ padding: "9px 8px", textAlign: "center" }}>
                    {!r.skipped && (
                      <input
                        type="checkbox"
                        checked={!!r.selected}
                        onChange={(e) => onToggleSelect(i, e.target.checked)}
                        style={{ cursor: "pointer" }}
                      />
                    )}
                  </td>
                )}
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
                          background: r.isPatch
                            ? "var(--color-background-warning)"
                            : "var(--color-background-secondary)",
                          border: r.isPatch
                            ? "0.5px solid var(--color-border-warning)"
                            : "0.5px solid var(--color-border-secondary)",
                          color: r.isPatch
                            ? "var(--color-text-warning)"
                            : "var(--color-text-secondary)",
                          whiteSpace: "nowrap",
                        }}
                        title={
                          r.isPatch
                            ? "This placement is already in the sheet but has no landing page yet"
                            : undefined
                        }
                      >
                        {r.isPatch
                          ? "in sheet - missing LP"
                          : r.skipReason || "already in sheet"}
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
                      -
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
                      -
                    </span>
                  ) : (
                    <div>
                      {siteList && siteList.length > 0 && (
                        <SitePicker
                          row={r}
                          rowIndex={i}
                          siteList={siteList}
                          onChangeRow={onChangeRow}
                        />
                      )}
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
                        <option value="">- leave blank -</option>
                        {r.candidates.map((s) => (
                          <option key={s.id} value={String(s.id)}>
                            {s.name}
                          </option>
                        ))}
                        {r.siteID > 0 &&
                          !r.candidates.find((c) => c.id === r.siteID) && (
                            <option value={String(r.siteID)}>
                              {new RegExp(`\\(${r.siteID}\\)\\s*$`).test(
                                r.siteName,
                              )
                                ? r.siteName
                                : `${r.siteName} (${r.siteID})`}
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
                          `ID ${r.siteID} - ${r.candidates.length} option${r.candidates.length !== 1 ? "s" : ""}`
                        ) : (
                          `${r.candidates.length} option${r.candidates.length !== 1 ? "s" : ""}`
                        )}
                      </div>
                      {r.siteID > 0 && onApplyToPublisher && (
                        <button
                          onClick={() =>
                            onApplyToPublisher(
                              i,
                              r.effectivePub || r.pub,
                              r.siteID,
                              r.siteName,
                            )
                          }
                          title={`Apply ${r.siteName} to every other row with publisher "${r.effectivePub || r.pub}"`}
                          style={{
                            marginTop: 4,
                            fontSize: 11,
                            padding: "3px 8px",
                            borderRadius: 6,
                            border: "0.5px solid var(--color-border-info)",
                            background: "var(--color-background-info)",
                            color: "var(--color-text-info)",
                            cursor: "pointer",
                            display: "flex",
                            alignItems: "center",
                            gap: 4,
                          }}
                        >
                          <i className="ti ti-copy" style={{ fontSize: 11 }} />
                          Apply to all "{r.effectivePub || r.pub}"
                        </button>
                      )}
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
                  {r.sd || "-"}
                </td>
                <td
                  style={{
                    padding: "9px 12px",
                    color: "var(--color-text-secondary)",
                    fontSize: 12,
                    whiteSpace: "nowrap",
                  }}
                >
                  {r.ed || "-"}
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
          + {rows.length - 120} more rows - all included in download
        </div>
      )}
    </div>
  );
}

function StatCards({ rows, selectMode }) {
  const written = rows.filter(
    (r) => !r.skipped && (!selectMode || r.selected),
  ).length;
  const skipped = rows.filter((r) => r.skipped && !r.isPatch).length;
  const toPatch = rows.filter((r) => r.isPatch).length;
  const attention = rows.filter(
    (r) =>
      !r.skipped &&
      (!selectMode || r.selected) &&
      (r.noMatch || r.candidates.length > 1),
  ).length;
  return (
    <div
      style={{
        display: "grid",
        gridTemplateColumns: toPatch > 0 ? "repeat(4,1fr)" : "repeat(3,1fr)",
        gap: 8,
        marginBottom: "1rem",
      }}
    >
      {[
        {
          label: selectMode ? "Selected to write" : "New rows",
          value: written,
          color: "success",
        },
        { label: "Already in sheet", value: skipped, color: "secondary" },
        ...(toPatch > 0
          ? [{ label: "Missing LP to fill", value: toPatch, color: "warning" }]
          : []),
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
  const [selectMode, setSelectMode] = useState(false);
  const rawBufRef = useRef(null);

  const reset = () => {
    setPrereqFile(null);
    setFtFile(null);
    setPreview(null);
    setStatus(null);
    setOverrides({ sd: "", ed: "", pub: "" });
    setSiteList([]);
    setSelectMode(false);
    rawBufRef.current = null;
  };

  const applyOverridePub = (newPub, cur, curSL) => {
    if (!cur) return;
    const newRows = cur.rows.map((r) => {
      if (r.skipped) return r;
      const ep = newPub?.trim() ? newPub.trim() : r._originalPub;
      const rawCands = getCandidates(ep, curSL);
      const best = pickBest(rawCands, ep, curSL);
      const cands = mergeBestIntoCandidates(rawCands, best);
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
    setStatus({ type: "info", msg: "Reading files..." });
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
      const patchCount = outputRows.filter((r) => r.isPatch).length;
      const plainSkipCount = outputRows.filter(
        (r) => r.skipped && !r.isPatch,
      ).length;
      setPreview({ rows: outputRows, ftData, fmt });
      setStatus({
        type: attention > 0 ? "warning" : "success",
        msg: `Format: ${fmt} - ${outputRows.filter((r) => !r.skipped).length} new · ${plainSkipCount} already in sheet${patchCount > 0 ? ` · ${patchCount} in sheet missing LP` : ""}${attention > 0 ? ` · ${attention} need attention` : ""}.`,
      });
    } catch (err) {
      setStatus({ type: "error", msg: err.message });
    }
    setProcessing(false);
  };

  const handleDownload = async () => {
    if (!preview || !rawBufRef.current) return;
    setStatus({ type: "info", msg: "Building file..." });
    try {
      const { blob, patchedCount } = await generateXlsx(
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
      setStatus({
        type: "success",
        msg:
          patchedCount > 0
            ? `File downloaded successfully. Also filled in the landing page for ${patchedCount} placement${patchedCount !== 1 ? "s" : ""} already in the sheet.`
            : "File downloaded successfully.",
      });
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

  const handleApplyToPublisher = (sourceIndex, pubKeyRaw, siteID, siteName) => {
    if (!preview || !pubKeyRaw) return;
    const targetKey = pubKeyRaw.trim().toLowerCase();
    if (!targetKey) return;
    const rows = preview.rows.map((r, idx) => {
      if (idx === sourceIndex) return r;
      // Never touch rows that are already in the sheet (including LP-only
      // patch rows) — site is never modified for an existing placement.
      const isEditable = !r.skipped;
      if (!isEditable) return r;
      const rowPub = (r.effectivePub || r.pub || "").trim().toLowerCase();
      if (rowPub !== targetKey) return r;
      return { ...r, siteID, siteName, noMatch: false };
    });
    const appliedCount = rows.filter(
      (r, idx) =>
        idx !== sourceIndex &&
        r.siteID === siteID &&
        (r.effectivePub || r.pub || "").trim().toLowerCase() === targetKey,
    ).length;
    setPreview({ ...preview, rows });
    setStatus({
      type: "success",
      msg: `Applied ${siteName} to ${appliedCount} other row${appliedCount !== 1 ? "s" : ""} with publisher "${pubKeyRaw}".`,
    });
  };

  const handleToggleSelect = (i, checked) => {
    if (!preview) return;
    const rows = [...preview.rows];
    rows[i] = { ...rows[i], selected: checked };
    setPreview({ ...preview, rows });
  };

  const handleSelectAll = (checked) => {
    if (!preview) return;
    const rows = preview.rows.map((r) =>
      r.skipped ? r : { ...r, selected: checked },
    );
    setPreview({ ...preview, rows });
  };

  const written = selectMode
    ? (preview?.rows.filter((r) => !r.skipped && r.selected).length ?? 0)
    : (preview?.rows.filter((r) => !r.skipped).length ?? 0);
  const attention = selectMode
    ? (preview?.rows.filter(
        (r) =>
          !r.skipped && r.selected && (r.noMatch || r.candidates.length > 1),
      ).length ?? 0)
    : (preview?.rows.filter(
        (r) => !r.skipped && (r.noMatch || r.candidates.length > 1),
      ).length ?? 0);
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
                        .join(
                          ", ",
                        )}${overrideCandidates.length > 2 ? "..." : ""}`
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
            gap: 12,
            flexWrap: "wrap",
          }}
        >
          <div>
            <div style={{ fontSize: 14, fontWeight: 600, marginBottom: 2 }}>
              Match each publisher to a site
            </div>
            <div style={{ fontSize: 12, color: "var(--color-text-secondary)" }}>
              {written} {selectMode ? "selected" : "new"} placement
              {written !== 1 ? "s" : ""} ·{" "}
              {preview.rows.filter((r) => r.skipped).length} already in sheet
            </div>
          </div>
          <div style={{ display: "flex", gap: 8, alignItems: "center" }}>
            <label
              style={{
                display: "flex",
                alignItems: "center",
                gap: 6,
                fontSize: 12,
                color: "var(--color-text-secondary)",
                cursor: "pointer",
                whiteSpace: "nowrap",
              }}
            >
              <input
                type="checkbox"
                checked={selectMode}
                onChange={(e) => {
                  const checked = e.target.checked;
                  setSelectMode(checked);
                  if (checked) handleSelectAll(true);
                }}
                style={{ cursor: "pointer" }}
              />
              Choose specific placements
            </label>
            {selectMode && (
              <>
                <button
                  onClick={() => handleSelectAll(true)}
                  style={{
                    fontSize: 12,
                    padding: "5px 10px",
                    color: "var(--color-text-secondary)",
                  }}
                >
                  Select all
                </button>
                <button
                  onClick={() => handleSelectAll(false)}
                  style={{
                    fontSize: 12,
                    padding: "5px 10px",
                    color: "var(--color-text-secondary)",
                  }}
                >
                  Deselect all
                </button>
              </>
            )}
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
              Apply and build file{" "}
              <i className="ti ti-arrow-right" style={{ fontSize: 14 }} />
            </button>
          </div>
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
          {processing ? "Processing..." : "Preview"}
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
          <StatCards rows={preview.rows} selectMode={selectMode} />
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
              Use the Site and ID dropdown to resolve publishers before
              downloading.
            </div>
          )}
          <PreviewTable
            rows={preview.rows}
            onChangeRow={handleChangeRow}
            selectMode={selectMode}
            onToggleSelect={handleToggleSelect}
            siteList={siteList}
            onApplyToPublisher={handleApplyToPublisher}
          />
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
    setStatus({ type: "info", msg: "Cleaning file..." });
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
    setStatus({ type: "info", msg: "Building live trackers..." });
    try {
      const rawBuf = await cleanedBlobRef.current.arrayBuffer();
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
      const wb = XLSX.read(rawBuf, { type: "array", cellDates: true });
      let targetSheetName = null;
      let aoa = null;
      for (const sn of wb.SheetNames) {
        const rows = XLSX.utils.sheet_to_json(wb.Sheets[sn], {
          header: 1,
          defval: "",
        });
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
      let campaignID = "";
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
      let hdrRowIdx = -1,
        placIDCol = -1,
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
      let sheetPath = null;
      if (fileMap["xl/workbook.xml"] && fileMap["xl/_rels/workbook.xml.rels"]) {
        const wbStr = new TextDecoder().decode(fileMap["xl/workbook.xml"]);
        const relsStr = new TextDecoder().decode(
          fileMap["xl/_rels/workbook.xml.rels"],
        );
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
      let sheetXml = new TextDecoder().decode(fileMap[sheetPath]);
      const placIDsByExcelRow = {};
      for (let r = hdrRowIdx + 1; r < aoa.length; r++) {
        const placID = String(aoa[r][placIDCol] || "").trim();
        if (placID && /^\d+$/.test(placID)) {
          const excelRow = r + 1;
          placIDsByExcelRow[excelRow] = placID;
        }
      }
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
      sheetXml = sheetXml.replace(
        new RegExp(
          `<c\\s+r="${pixelColLetter}(\\d+)"([^>]*?)(?:\\/>|>([\\s\\S]*?)<\\/c>)`,
          "g",
        ),
        (match, rowNum, attrs, inner) => {
          const excelRow = parseInt(rowNum, 10);
          const placID = placIDsByExcelRow[excelRow];
          if (!placID) return match;
          const url = `https://ad-events.flashtalking.com/ft.event?${advertiserID};${campaignID};${placID};50126;201;[cachebuster]`;
          trackerCount++;
          const sM = attrs.match(/\bs="(\d+)"/);
          const sAttr = sM ? ` s="${sM[1]}"` : "";
          return `<c r="${pixelColLetter}${excelRow}"${sAttr} t="inlineStr"><is><t xml:space="preserve">${url}</t></is></c>`;
        },
      );
      const matchedRows = new Set();
      const checkRe = new RegExp(`<c\\s+r="${pixelColLetter}(\\d+)"`, "g");
      let checkM;
      while ((checkM = checkRe.exec(sheetXml)) !== null) {
        matchedRows.add(parseInt(checkM[1], 10));
      }
      // Only inject a brand-new cell for rows whose pixel cell did NOT
      // already exist (and therefore wasn't touched by the first pass above).
      // Without this filter, rows already handled by pass 1 would get a
      // second <c r="..."> at the same coordinate, producing invalid OOXML
      // that Excel flags as "unreadable content" and silently repairs.
      const injectMap = {};
      for (const [rowNum, placID] of Object.entries(placIDsByExcelRow)) {
        if (!matchedRows.has(parseInt(rowNum, 10))) injectMap[rowNum] = placID;
      }
      const colLetterToNum = (letters) => {
        let n = 0;
        for (const ch of letters) n = n * 26 + (ch.charCodeAt(0) - 64);
        return n;
      };
      const pixelColNum = colLetterToNum(pixelColLetter);
      const cellTagRe = /<c\s+r="([A-Z]+)\d+"[^>]*(?:\/>|>[\s\S]*?<\/c>)/g;
      const colNumToLetter = (n) => {
        let s = "";
        while (n > 0) {
          n--;
          s = String.fromCharCode(65 + (n % 26)) + s;
          n = Math.floor(n / 26);
        }
        return s;
      };
      let maxInjectedRow = 0;
      sheetXml = sheetXml.replace(
        /(<row[^>]+r="(\d+)"[^>]*>)([\s\S]*?)(<\/row>)/g,
        (full, open, rowNum, cells, close) => {
          const placID = injectMap[rowNum];
          if (!placID) return full;
          const url = `https://ad-events.flashtalking.com/ft.event?${advertiserID};${campaignID};${placID};50126;201;[cachebuster]`;
          const newCell = `<c r="${pixelColLetter}${rowNum}" t="inlineStr"><is><t xml:space="preserve">${url}</t></is></c>`;
          trackerCount++;
          maxInjectedRow = Math.max(maxInjectedRow, parseInt(rowNum, 10));
          // Insert in ascending column order, as required by OOXML, instead
          // of always appending at the end (which corrupts the row when the
          // pixel column isn't the last column present).
          let insertAt = cells.length;
          let m;
          cellTagRe.lastIndex = 0;
          while ((m = cellTagRe.exec(cells)) !== null) {
            if (colLetterToNum(m[1]) > pixelColNum) {
              insertAt = m.index;
              break;
            }
          }
          // Widen this row's spans attribute (if present) so it covers the
          // pixel column — a stale spans range that excludes a real cell is
          // exactly the kind of inconsistency Excel treats as corrupt content.
          let newOpen = open.replace(
            /spans="(\d+):(\d+)"/,
            (spanFull, lo, hi) => {
              const newLo = Math.min(parseInt(lo, 10), pixelColNum);
              const newHi = Math.max(parseInt(hi, 10), pixelColNum);
              return `spans="${newLo}:${newHi}"`;
            },
          );
          return (
            newOpen +
            cells.slice(0, insertAt) +
            newCell +
            cells.slice(insertAt) +
            close
          );
        },
      );
      // Widen the worksheet's overall <dimension> so its column/row range
      // covers every injected pixel cell. Leaving the old (narrower) range
      // in place is the same class of inconsistency as the spans issue
      // above, and is the most common reason Excel reports "unreadable
      // content" even when the underlying cell data is otherwise correct.
      if (maxInjectedRow > 0) {
        const dimM = sheetXml.match(
          /<dimension ref="([A-Z]+)(\d+):([A-Z]+)(\d+)"/,
        );
        if (dimM) {
          const [, startCol, startRow, endCol, endRow] = dimM;
          const newStartColNum = Math.min(
            colLetterToNum(startCol),
            pixelColNum,
          );
          const newEndColNum = Math.max(colLetterToNum(endCol), pixelColNum);
          const newEndRow = Math.max(parseInt(endRow, 10), maxInjectedRow);
          sheetXml = sheetXml.replace(
            /<dimension ref="[^"]*"/,
            `<dimension ref="${colNumToLetter(newStartColNum)}${startRow}:${colNumToLetter(newEndColNum)}${newEndRow}"`,
          );
        }
      }
      fileMap[sheetPath] = new TextEncoder().encode(sheetXml);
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
      const a = document.createElement("a");
      a.href = URL.createObjectURL(blob);
      a.download =
        file.name.replace(/\.(xlsx?|xlsm)$/i, "") + "_live_trackers.xlsx";
      a.click();
      URL.revokeObjectURL(a.href);
      setStatus({
        type: "success",
        msg: `Done - ${trackerCount} live tracker URL${trackerCount !== 1 ? "s" : ""} written. Advertiser ID: ${advertiserID}, Campaign ID: ${campaignID}.`,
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
          {processing ? "Processing..." : "Preview & Clean"}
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
            {processing ? "Building..." : "Create Live Trackers"}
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
    <div style={{ padding: "1.5rem 0", width: "100%" }}>
      <div style={{ marginBottom: "1.25rem" }}>
        <h2 style={{ margin: "0 0 4px", fontSize: 18, fontWeight: 600 }}>
          FLASHTALKING IN.
        </h2>
        <p
          style={{
            margin: 0,
            fontSize: 13,
            color: "var(--color-text-secondary)",
          }}
        >
          Flashtalking Placement filler.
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
