import { useState, useRef, useMemo } from "react";
import * as XLSX from "xlsx";

// ============================================================
// CONSTANTS & HELPERS
// ============================================================
const fmt = (n) => (!n || n === 0 ? "—" : Number(n).toLocaleString("vi-VN"));
const fmtDec = (n, d = 2) => (!n || n === 0 ? "—" : Number(n).toLocaleString("vi-VN", { maximumFractionDigits: d }));
const STEPS = ["Upload File Excel", "Đọc cấu trúc", "AI Phân tích", "Tổng hợp & Mã hóa", "Xuất dữ liệu"];

// Regex for định mức codes: AA.11112, AB.51313, AD.11222, EC.4212, etc.
const DM_REGEX = /^[A-Z]{2}\.\d{3,5}[a-z]{0,3}$/;

// ============================================================
// TCVN3 → UNICODE DECODER
// Empirically derived from DGT1.xlsx + standard TCVN3 encoding
// TCVN3 bytes are read as Latin-1 by Excel/openpyxl.
// ============================================================
const TCVN3_TBL = {
  0xA1:'Ă',0xA2:'Â',0xA3:'Ê',0xA4:'Ô',0xA5:'Ơ',0xA6:'Ư',0xA7:'Đ',
  0xA8:'ă',0xA9:'â',0xAA:'ê',0xAB:'ô',0xAC:'ơ',0xAD:'ư',0xAE:'đ',
  // a tones
  0xB0:'à',0xB1:'á',0xB2:'ả',0xB3:'ã',0xB4:'ạ',
  0xB5:'à',0xB6:'ả',0xB7:'ã',0xB8:'á',0xB9:'ạ',
  // ă tones
  0xBA:'ặ',0xBB:'ằ',0xBC:'ắ',0xBD:'ẵ',0xBE:'ẳ',0xBF:'ặ',
  // â tones
  0xC0:'ầ',0xC1:'ấ',0xC2:'ẫ',0xC3:'ẩ',0xC4:'ậ',
  0xC5:'ầ',0xC6:'ặ',0xC7:'ầ',0xC8:'ấ',0xC9:'ẫ',0xCA:'ấ',0xCB:'ẩ',0xCC:'ậ',
  // e/ê tones
  0xCD:'è',0xCE:'é',0xCF:'ẻ',
  0xD0:'ề',0xD1:'ế',0xD2:'ề',0xD3:'ể',0xD4:'ễ',0xD5:'ế',0xD6:'ệ',
  // i tones
  0xD7:'ì',0xD8:'í',0xD9:'ỉ',0xDA:'ĩ',0xDB:'ị',0xDC:'ì',0xDD:'í',0xDE:'ị',
  // o/ô/ơ tones
  0xDF:'ò',0xE0:'ò',0xE1:'ó',0xE2:'ỏ',0xE3:'õ',0xE4:'ọ',
  0xE5:'ồ',0xE6:'ố',0xE7:'ổ',0xE8:'ố',0xE9:'ộ',
  0xEA:'ờ',0xEB:'ớ',0xEC:'ở',0xED:'ỡ',0xEE:'ợ',
  // u/ư tones
  0xEF:'ù',0xF0:'ú',0xF1:'ủ',0xF2:'ũ',0xF3:'ụ',
  0xF4:'ừ',0xF5:'ừ',0xF6:'ứ',0xF7:'ữ',0xF8:'ử',0xF9:'ự',
  // y tones
  0xFA:'ỳ',0xFB:'ý',0xFC:'ỷ',0xFD:'ỹ',0xFE:'ỵ',
};

const decodeTCVN3 = (s) => {
  if (!s || typeof s !== "string") return s || "";
  // Quick check: any byte > 0x7E that isn't already a valid Vietnamese Unicode char?
  const needsDecode = /[À-ÿ\x80-\x9f]/.test(s);
  if (!needsDecode) return s;
  let out = "";
  for (let i = 0; i < s.length; i++) {
    const c = s.charCodeAt(i);
    out += (c > 0x7E && TCVN3_TBL[c]) ? TCVN3_TBL[c] : s[i];
  }
  return out;
};

// ============================================================
// HM SHEET DETECTION + EXTRACTION
// HM sheet = dự toán chi tiết with MA1/MA2/code columns
// Returns {workItems, nhomCongViec} or null if not found
// ============================================================
const detectHMSheet = (parsed) => {
  let best = null, bestScore = 0;
  for (const name of parsed.sheetNames) {
    const rows = parsed.sheets[name] || [];
    let score = 0;
    for (const row of rows) {
      if (!row) continue;
      const ma1 = row[1]; const ma2 = row[2]; const code = row[3];
      if (typeof ma1 === "number" && ma1 > 0 && ma1 < 30) score += 1;
      if (typeof ma2 === "number" && ma2 > 0 && ma2 < 30) score += 1;
      if (typeof code === "string" && DM_REGEX.test(code.trim())) score += 3;
    }
    if (score > bestScore) { bestScore = score; best = name; }
  }
  return bestScore > 50 ? best : null;
};

// Build lookup: code → {vat_lieu, nhan_cong, may_thi_cong, don_gia info}
// from KL sheet (Unicode, B+/C+ markers)
const buildKLLookup = (klRows) => {
  const map = {};
  let curCode = null;
  let section = null;

  for (let ri = 0; ri < klRows.length; ri++) {
    const row = klRows[ri] || [];
    const col1 = typeof row[1] === "string" ? row[1].trim() : "";
    const col2 = typeof row[2] === "string" ? row[2].trim() : "";
    const col3 = typeof row[3] === "string" ? row[3].trim() : "";

    if (DM_REGEX.test(col1)) {
      curCode = col1;
      section = null;
      if (!map[curCode]) map[curCode] = { ten: col2, don_vi: col3, vat_lieu: [], nhan_cong: [], may_thi_cong: [] };
      continue;
    }
    if (!curCode) continue;

    if (/^A[+\-]/i.test(col2)) { section = "VL"; continue; }
    if (/^B[+\-]/i.test(col2)) { section = "NC"; continue; }
    if (/^C[+\-]/i.test(col2)) { section = "MAY"; continue; }

    if (section && (col2.startsWith("+") || col2.startsWith("   +"))) {
      const ten = col2.replace(/^[+\s]+/, "").trim();
      if (!ten) continue;
      const nums = row.filter(v => typeof v === "number" && v > 0);
      const dm = nums.length > 0 ? Math.min(...nums) : 0;
      const hp = nums.length > 0 ? Math.max(...nums) : 0;
      const comp = { ten, don_vi: col3 || "", dinh_muc: dm, hao_phi: hp, don_gia: 0, thanh_tien: 0 };
      if (section === "VL") map[curCode].vat_lieu.push(comp);
      else if (section === "NC") map[curCode].nhan_cong.push(comp);
      else if (section === "MAY") map[curCode].may_thi_cong.push(comp);
    }
  }
  return map;
};

// Build lookup: code → [{section, compName, donGia}] from PT DG sheet
const buildPTLookup = (ptRows) => {
  const map = {};
  let curCode = null;
  let section = null;
  let compIdx = { VL: 0, NC: 0, MAY: 0 };

  for (const row of ptRows) {
    if (!row) continue;
    const col1 = typeof row[1] === "string" ? row[1].trim() : "";
    const col2 = typeof row[2] === "string" ? row[2].trim() : "";

    if (DM_REGEX.test(col1)) {
      curCode = col1; section = null;
      compIdx = { VL: 0, NC: 0, MAY: 0 };
      if (!map[curCode]) map[curCode] = { VL: [], NC: [], MAY: [] };
      continue;
    }
    if (!curCode) continue;

    if (/^[Aa][-–]/.test(col2) || /^A-/i.test(col2)) { section = "VL"; continue; }
    if (/^[Bb][-–]/.test(col2) || /^B-/i.test(col2)) { section = "NC"; continue; }
    if (/^[Cc][-–]/.test(col2) || /^C-/i.test(col2)) { section = "MAY"; continue; }

    if (section && typeof row[5] === "number" && row[5] > 0) {
      const idx = compIdx[section]++;
      if (!map[curCode][section][idx]) map[curCode][section][idx] = { donGia: 0 };
      map[curCode][section][idx].donGia = row[5];
    }
  }
  return map;
};

const extractFromHMKL = (parsed) => {
  // 1. Find HM sheet (MA1/MA2 structure)
  const hmSheetName = detectHMSheet(parsed);
  if (!hmSheetName) return null;

  const hmRows = parsed.sheets[hmSheetName] || [];

  // 2. Find KL sheet (Unicode, B+/C+ markers)
  const klSheetName = parsed.sheetNames.find(n => {
    if (n === hmSheetName) return false;
    const rows = parsed.sheets[n] || [];
    const bCount = rows.filter(r => r && r.some(v => typeof v === "string" && /^[BC]\+/.test(v.trim()))).length;
    return bCount > 10;
  });

  // 3. Find PT DG sheet (unit prices, many numeric cells in col 5)
  const ptSheetName = parsed.sheetNames.find(n => {
    if (n === hmSheetName || n === klSheetName) return false;
    const rows = parsed.sheets[n] || [];
    const priceCount = rows.filter(r => r && typeof r[5] === "number" && r[5] > 1000).length;
    return priceCount > 20;
  });

  const klLookup = klSheetName ? buildKLLookup(parsed.sheets[klSheetName] || []) : {};
  const ptLookup = ptSheetName ? buildPTLookup(parsed.sheets[ptSheetName] || []) : {};

  // 4. Walk HM to extract all 219 work items with MA1/MA2 context
  const workItems = [];
  let curMa1 = null, curMa2 = null, curNhom1 = "", curNhom2 = "";
  let ctCounter = 0;
  const nhomMap1 = {}, nhomMap2 = {};
  let congTrinh = "";

  for (const row of hmRows) {
    if (!row) continue;
    // Try to detect project name
    if (!congTrinh && row[4] && typeof row[4] === "string") {
      const t = decodeTCVN3(row[4]).trim();
      if (/c[ôo]ng\s*tr[ìi]nh/i.test(decodeTCVN3(row[0] || "")) || /c[ôo]ng\s*tr[ìi]nh/i.test(decodeTCVN3(row[1] || ""))) {
        congTrinh = t;
      }
    }

    const ma1 = typeof row[1] === "number" && row[1] > 0 && row[1] < 30 ? row[1] : null;
    const ma2 = typeof row[2] === "number" && row[2] > 0 && row[2] < 30 ? row[2] : null;
    const rawCode = typeof row[3] === "string" ? row[3].trim() : "";
    const rawName = typeof row[4] === "string" ? row[4].trim() : "";
    const name = decodeTCVN3(rawName);
    const unit = typeof row[5] === "string" ? row[5].trim() : "";
    const kl = typeof row[6] === "number" ? row[6] : 0;
    const tt_vl = typeof row[10] === "number" ? row[10] : 0;
    const tt_nc = typeof row[11] === "number" ? row[11] : 0;
    const tt_may = typeof row[12] === "number" ? row[12] : 0;

    if (!DM_REGEX.test(rawCode)) {
      // Section header row
      if (ma1 && !ma2 && name) {
        curMa1 = ma1;
        curMa2 = null;
        curNhom1 = name.replace(/^\*\\?\s*|\*\s*/g, "").replace(/^\s*\*\\\s*/, "").trim();
        curNhom2 = "";
        nhomMap1[ma1] = curNhom1;
      } else if (ma1 && ma2 && name) {
        if (ma1 !== curMa1) { curMa1 = ma1; }
        curMa2 = ma2;
        curNhom2 = name.replace(/^\*\s*/, "").replace(/^-\s*/, "").trim();
        nhomMap2[`${ma1}-${ma2}`] = curNhom2;
      }
      continue;
    }

    // Work item row
    if (ma1) curMa1 = ma1;
    if (ma2) curMa2 = ma2;
    ctCounter++;

    // Get Unicode name + VL/NC/MAY breakdown from KL lookup
    const klEntry = klLookup[rawCode] || {};
    const ptEntry = ptLookup[rawCode] || {};

    // Enrich VL/NC/MAY with unit prices
    const vl = (klEntry.vat_lieu || []).map((c, i) => ({
      ...c, don_gia: ptEntry.VL?.[i]?.donGia || c.don_gia || 0,
      thanh_tien: c.hao_phi * (ptEntry.VL?.[i]?.donGia || c.don_gia || 0),
    }));
    const nc = (klEntry.nhan_cong || []).map((c, i) => ({
      ...c, don_gia: ptEntry.NC?.[i]?.donGia || c.don_gia || 0,
      thanh_tien: c.hao_phi * (ptEntry.NC?.[i]?.donGia || c.don_gia || 0),
    }));
    const may = (klEntry.may_thi_cong || []).map((c, i) => ({
      ...c, don_gia: ptEntry.MAY?.[i]?.donGia || c.don_gia || 0,
      thanh_tien: c.hao_phi * (ptEntry.MAY?.[i]?.donGia || c.don_gia || 0),
    }));

    workItems.push({
      ma_ct: `CT-${String(ctCounter).padStart(3, "0")}`,
      so_hieu: rawCode,
      ten: klEntry.ten || name,        // prefer KL Unicode name
      don_vi: unit || klEntry.don_vi || "",
      khoi_luong: kl,
      ma1: curMa1,
      ma2: curMa2,
      ten_nhom1: nhomMap1[curMa1] || `Nhóm ${curMa1}`,
      ten_nhom2: nhomMap2[`${curMa1}-${curMa2}`] || (curMa2 ? `Mục ${curMa2}` : ""),
      vat_lieu_thanh_tien: tt_vl,
      nhan_cong_thanh_tien: tt_nc,
      xe_may_thanh_tien: tt_may,
      tong_thanh_tien: tt_vl + tt_nc + tt_may,
      chi_tiet_vl: vl,
      chi_tiet_nc: nc,
      chi_tiet_may: may,
    });
  }

  if (workItems.length === 0) return null;

  // Build nhom_cong_viec tree
  const nhom_cong_viec = Object.entries(nhomMap1).map(([ma1, ten]) => ({
    ma1: Number(ma1),
    ten,
    nhom2: Object.entries(nhomMap2)
      .filter(([k]) => k.startsWith(`${ma1}-`))
      .map(([k, t]) => ({ ma2: Number(k.split("-")[1]), ten: t })),
  }));

  // Aggregate materials, labor, machines across all items
  const matMap = {}, labMap = {}, mayMap = {};
  for (const wi of workItems) {
    for (const vl of wi.chi_tiet_vl || []) {
      if (!vl.ten) continue;
      const k = vl.ten;
      if (!matMap[k]) matMap[k] = { ten: k, don_vi: vl.don_vi, khoi_luong: 0, don_gia: vl.don_gia, thanh_tien: 0, used_by: [] };
      matMap[k].khoi_luong += vl.hao_phi || 0;
      matMap[k].thanh_tien += vl.thanh_tien || 0;
      if (vl.don_gia && !matMap[k].don_gia) matMap[k].don_gia = vl.don_gia;
      matMap[k].used_by.push(wi.ma_ct);
    }
    for (const nc of wi.chi_tiet_nc || []) {
      if (!nc.ten) continue;
      const k = nc.ten;
      if (!labMap[k]) labMap[k] = { ten: k, don_vi: nc.don_vi, khoi_luong: 0, don_gia: nc.don_gia, thanh_tien: 0, used_by: [] };
      labMap[k].khoi_luong += nc.hao_phi || 0;
      labMap[k].thanh_tien += nc.thanh_tien || 0;
      if (nc.don_gia && !labMap[k].don_gia) labMap[k].don_gia = nc.don_gia;
      labMap[k].used_by.push(wi.ma_ct);
    }
    for (const my of wi.chi_tiet_may || []) {
      if (!my.ten) continue;
      const k = my.ten;
      if (!mayMap[k]) mayMap[k] = { ten: k, don_vi: my.don_vi, khoi_luong: 0, don_gia: my.don_gia, thanh_tien: 0, used_by: [] };
      mayMap[k].khoi_luong += my.hao_phi || 0;
      mayMap[k].thanh_tien += my.thanh_tien || 0;
      if (my.don_gia && !mayMap[k].don_gia) mayMap[k].don_gia = my.don_gia;
      mayMap[k].used_by.push(wi.ma_ct);
    }
  }

  const materials = Object.values(matMap).sort((a, b) => b.thanh_tien - a.thanh_tien)
    .map((m, i) => ({ ...m, ma_vl: `VL-${String(i + 1).padStart(3, "0")}`, stt: i + 1 }));
  const labor = Object.values(labMap).sort((a, b) => b.thanh_tien - a.thanh_tien)
    .map((m, i) => ({ ...m, ma_nc: `NC-${String(i + 1).padStart(3, "0")}`, stt: i + 1 }));
  const machines = Object.values(mayMap).sort((a, b) => b.thanh_tien - a.thanh_tien)
    .map((m, i) => ({ ...m, ma_may: `MAY-${String(i + 1).padStart(3, "0")}`, stt: i + 1 }));

  const cong_tac_list = workItems.map(wi => ({
    ma: wi.ma_ct,
    so_hieu: wi.so_hieu,
    ten: wi.ten,
    don_vi: wi.don_vi,
    khoi_luong: wi.khoi_luong,
    ma1: wi.ma1,
    ma2: wi.ma2,
    ten_nhom1: wi.ten_nhom1,
    ten_nhom2: wi.ten_nhom2,
    vat_lieu_thanh_tien: wi.vat_lieu_thanh_tien,
    nhan_cong_thanh_tien: wi.nhan_cong_thanh_tien,
    xe_may_thanh_tien: wi.xe_may_thanh_tien,
    tong_thanh_tien: wi.tong_thanh_tien,
    chi_tiet_vl: wi.chi_tiet_vl,
    chi_tiet_nc: wi.chi_tiet_nc,
    chi_tiet_may: wi.chi_tiet_may,
  }));

  return {
    cong_trinh: congTrinh,
    analysisSheet: hmSheetName,
    estimateSheet: hmSheetName,
    priceSheet: ptSheetName || null,
    nhom_cong_viec,
    cong_tac_list,
    tong_hop_vat_lieu: materials,
    tong_hop_nhan_cong: labor,
    tong_hop_xe_may: machines,
    tong_tien_vat_lieu: materials.reduce((s, x) => s + x.thanh_tien, 0),
    tong_tien_nhan_cong: labor.reduce((s, x) => s + x.thanh_tien, 0),
    tong_tien_xe_may: machines.reduce((s, x) => s + x.thanh_tien, 0),
    tong_gia_tri_du_toan: workItems.reduce((s, w) => s + (w.tong_thanh_tien || 0), 0),
  };
};

const TABS = [
  { id: "tongquan", label: "📋 Tổng Quan", color: "#f97316" },
  { id: "congtac", label: "🏗️ Công Tác", color: "#a855f7" },
  { id: "vatlieu", label: "📦 Vật Liệu", color: "#3b82f6" },
  { id: "nhancong", label: "👷 Nhân Công", color: "#22c55e" },
  { id: "xemay", label: "🚜 Xe Máy", color: "#f97316" },
  { id: "mahoa", label: "🏷️ Mã Hóa", color: "#ec4899" },
];

const S = {
  wrap: { background: "#0d1117", minHeight: "100vh", fontFamily: "'Segoe UI',system-ui,sans-serif", color: "#e6edf3", fontSize: 13 },
  hdr: { background: "linear-gradient(135deg,#0d1117,#1a2332)", borderBottom: "1px solid #30363d", padding: "12px 18px", display: "flex", alignItems: "center", gap: 12 },
  main: { maxWidth: 1280, margin: "0 auto", padding: "16px" },
  stepsRow: { display: "flex", background: "#161b22", border: "1px solid #30363d", borderRadius: 10, overflow: "hidden", marginBottom: 16 },
  card: { background: "#161b22", border: "1px solid #30363d", borderRadius: 10, overflow: "hidden", marginBottom: 14 },
  btnP: { background: "linear-gradient(135deg,#f97316,#dc2626)", color: "#fff", border: "none", padding: "9px 20px", borderRadius: 7, fontWeight: 700, cursor: "pointer", fontSize: 13, display: "inline-flex", alignItems: "center", gap: 7 },
  btnS: { background: "transparent", border: "1px solid #30363d", color: "#8b949e", padding: "7px 14px", borderRadius: 6, cursor: "pointer", fontSize: 12 },
  btnG: { background: "linear-gradient(135deg,#22c55e,#15803d)", color: "#fff", border: "none", padding: "9px 20px", borderRadius: 7, fontWeight: 700, cursor: "pointer", fontSize: 13, display: "inline-flex", alignItems: "center", gap: 7 },
  th: (color) => ({ background: "#1c2330", padding: "9px 12px", textAlign: "left", color: color || "#8b949e", fontWeight: 600, borderBottom: "1px solid #30363d", whiteSpace: "nowrap", fontSize: 11, position: "sticky", top: 0, zIndex: 1 }),
  td: { padding: "8px 12px", borderBottom: "1px solid rgba(48,54,61,.4)", color: "#e6edf3", fontSize: 12 },
  scroll: { overflowX: "auto", maxHeight: 480, overflowY: "auto" },
  tabs: { display: "flex", gap: 4, background: "#161b22", padding: 5, borderRadius: 10, border: "1px solid #30363d", marginBottom: 14, flexWrap: "wrap" },
  sgrid: { display: "grid", gridTemplateColumns: "repeat(auto-fit,minmax(220px,1fr))", gap: 10, marginBottom: 16 },
  err: { background: "rgba(239,68,68,.08)", border: "1px solid rgba(239,68,68,.3)", borderRadius: 10, padding: "12px 16px", display: "flex", gap: 10, marginBottom: 14 },
  ok: { background: "rgba(34,197,94,.08)", border: "1px solid rgba(34,197,94,.3)", borderRadius: 10, padding: "12px 16px", display: "flex", gap: 10, marginBottom: 14 },
  xbar: { padding: "10px 14px", background: "#1c2330", borderTop: "1px solid #30363d", display: "flex", gap: 8, flexWrap: "wrap" },
  input: { background: "#0d1117", border: "1px solid #30363d", color: "#e6edf3", padding: "6px 10px", borderRadius: 6, fontSize: 12, outline: "none" },
};

const Bdg = ({ t, c = "#c084fc", bg = "rgba(168,85,247,.12)", bc = "rgba(168,85,247,.3)" }) => (
  <span style={{ background: bg, border: `1px solid ${bc}`, color: c, fontFamily: "monospace", fontSize: 10, padding: "2px 6px", borderRadius: 3, whiteSpace: "nowrap", display: "inline-block" }}>{t}</span>
);

// ============================================================
// EXCEL PARSING LOGIC (client-side with SheetJS)
// ============================================================
const parseExcelFile = async (file) => {
  const buf = await file.arrayBuffer();
  const wb = XLSX.read(buf, { type: "array", cellDates: true });
  const sheets = {};
  for (const name of wb.SheetNames) {
    const ws = wb.Sheets[name];
    const data = XLSX.utils.sheet_to_json(ws, { header: 1, defval: null, raw: true });
    sheets[name] = data;
  }
  return { sheetNames: wb.SheetNames, sheets };
};

// Detect detailed-estimate sheet: has rows with định mức codes (AA.11112 pattern)
// and numeric columns that look like quantities and thành tiền
const analyzeSheets = (parsed) => {
  const info = {};
  for (const name of parsed.sheetNames) {
    const rows = parsed.sheets[name];
    let dmCount = 0;
    let compCount = 0;
    let numCols = new Set();
    let totalCells = 0;
    for (const row of rows) {
      if (!row) continue;
      for (let j = 0; j < row.length; j++) {
        const v = row[j];
        if (v === null || v === undefined || v === "") continue;
        totalCells++;
        if (typeof v === "string" && DM_REGEX.test(v.trim())) {
          dmCount++;
        }
        if (typeof v === "string" && /^\s*\+\s/.test(v)) compCount++;
        if (typeof v === "number") numCols.add(j);
      }
    }
    info[name] = {
      rows: rows.length,
      cells: totalCells,
      dmCount, compCount, numCols: [...numCols].sort((a, b) => a - b),
      isDetailEstimate: dmCount > 20 && numCols.size >= 3,
      isSummary: dmCount < 5 && numCols.size >= 2 && rows.length < 50,
    };
  }
  return info;
};

// ============================================================
// GROUP INFO EXTRACTION — reads MA1/MA2 columns from TH/estimate sheet
// ============================================================
const extractGroupInfo = (parsed) => {
  // A "summary" sheet with MA1/MA2 has:
  //   - Small integers (1-100) in columns 1 and/or 2
  //   - Định mức codes in column 3
  //   - Section header rows (MA1 set, code empty)
  let bestSheet = null;
  let bestScore = 0;

  for (const name of parsed.sheetNames) {
    const rows = parsed.sheets[name] || [];
    let smallIntCol1 = 0, smallIntCol2 = 0, codeCol3 = 0;
    for (const row of rows) {
      if (!row) continue;
      if (typeof row[1] === "number" && row[1] > 0 && row[1] < 200) smallIntCol1++;
      if (typeof row[2] === "number" && row[2] > 0 && row[2] < 200) smallIntCol2++;
      if (typeof row[3] === "string" && DM_REGEX.test((row[3] || "").trim())) codeCol3++;
    }
    const score = smallIntCol1 + smallIntCol2 + codeCol3 * 2;
    if (score > bestScore) { bestScore = score; bestSheet = name; }
  }

  if (!bestSheet || bestScore < 20) return {};

  // Walk the best sheet, tracking current MA1/MA2 context + section names
  const rows = parsed.sheets[bestSheet] || [];
  const map = {}; // so_hieu → { ma1, ma2, ten_nhom1, ten_nhom2 }
  let curMa1 = null, curMa2 = null;
  let curNhom1 = "", curNhom2 = "";

  for (const row of rows) {
    if (!row) continue;
    const ma1 = typeof row[1] === "number" && row[1] > 0 ? row[1] : null;
    const ma2 = typeof row[2] === "number" && row[2] > 0 ? row[2] : null;
    const code = typeof row[3] === "string" ? row[3].trim() : "";
    const name = typeof row[4] === "string" ? row[4].trim()
              : (typeof row[3] === "string" && !DM_REGEX.test(row[3].trim()) ? row[3].trim() : "");

    // Section header: has MA1 but no code (or only MA2)
    if (ma1 && !ma2 && !DM_REGEX.test(code)) {
      curMa1 = ma1; curMa2 = null;
      curNhom1 = name || curNhom1;
      curNhom2 = "";
      continue;
    }
    if (ma1 && ma2 && !DM_REGEX.test(code)) {
      if (ma1 !== curMa1) { curMa1 = ma1; curNhom1 = name || curNhom1; }
      curMa2 = ma2;
      curNhom2 = name || curNhom2;
      continue;
    }
    // Work-item row: has a định mức code
    if (DM_REGEX.test(code)) {
      if (ma1) curMa1 = ma1;
      if (ma2) curMa2 = ma2;
      map[code] = {
        ma1: curMa1,
        ma2: curMa2,
        ten_nhom1: curNhom1,
        ten_nhom2: curNhom2,
      };
    }
  }

  return map;
};
// Section markers A+/B+/C+ indicate Vật liệu / Nhân công / Máy thi công.
const extractStructured = (parsed, sheetInfo) => {
  // Find the "analysis" sheet that has section markers (A+/B+/C+)
  // and the "estimate" sheet that has công tác + thành tiền columns
  const analysisSheetName = parsed.sheetNames.find(n =>
    (sheetInfo[n].compCount || 0) > 20 && sheetInfo[n].isDetailEstimate
  );
  const estimateSheetName = parsed.sheetNames.find(n =>
    sheetInfo[n].isDetailEstimate && n !== analysisSheetName
  ) || analysisSheetName;

  // Also find a price-analysis sheet (phân tích đơn giá) with unit-price column.
  // Must NOT be the same as estimate sheet. Prefer sheets row-aligned with analysis sheet.
  const priceSheetName = parsed.sheetNames.find(n => {
    if (n === estimateSheetName) return false;
    const r = parsed.sheets[n];
    if (!r || r.length < 20) return false;
    // Prefer sheet with same row count as analysis sheet (row-aligned)
    if (analysisSheetName && r.length !== parsed.sheets[analysisSheetName].length) return false;
    let hits = 0;
    for (const row of r) {
      if (!row) continue;
      if (typeof row[5] === "number" && row[5] > 1000 && typeof row[6] === "number") hits++;
    }
    return hits > 50;
  }) || parsed.sheetNames.find(n => {
    // Fallback: any sheet (except estimate) with many unit-price-looking rows
    if (n === estimateSheetName || n === analysisSheetName) return false;
    const r = parsed.sheets[n];
    if (!r || r.length < 20) return false;
    let hits = 0;
    for (const row of r) {
      if (!row) continue;
      if (typeof row[5] === "number" && row[5] > 1000 && typeof row[6] === "number") hits++;
    }
    return hits > 50;
  });

  const workItems = [];
  const currentSection = { v: null };

  if (analysisSheetName) {
    const rows = parsed.sheets[analysisSheetName];
    const priceRows = priceSheetName ? parsed.sheets[priceSheetName] : null;

    for (let r = 0; r < rows.length; r++) {
      const row = rows[r] || [];
      // Find a định-mức code in the row
      let codeIdx = -1;
      let code = null;
      for (let j = 0; j < row.length; j++) {
        if (typeof row[j] === "string" && DM_REGEX.test(row[j].trim())) {
          codeIdx = j;
          code = row[j].trim();
          break;
        }
      }
      if (code) {
        // This is a work-item row
        const nameIdx = codeIdx + 1;
        const name = (row[nameIdx] && String(row[nameIdx]).trim()) || "";
        const unit = row[nameIdx + 1] || "";
        // The quantity is usually in a later column
        let qty = 0;
        for (let j = nameIdx + 2; j < row.length; j++) {
          if (typeof row[j] === "number" && row[j] > 0) {
            qty = row[j];
            break;
          }
        }
        workItems.push({
          so_hieu: code, ten: name, don_vi: unit, khoi_luong: qty,
          vat_lieu: [], nhan_cong: [], may_thi_cong: [],
          row_idx: r
        });
        currentSection.v = null;
        continue;
      }
      // Check for section markers
      const firstText = row.find(v => typeof v === "string" && v.trim());
      if (firstText && typeof firstText === "string") {
        const t = firstText.trim();
        if (/^A\s*\+/.test(t) || /^A-/.test(t)) currentSection.v = "VL";
        else if (/^B\s*\+/.test(t) || /^B-/.test(t)) currentSection.v = "NC";
        else if (/^C\s*\+/.test(t) || /^C-/.test(t)) currentSection.v = "MAY";
        else if (/^\+/.test(t) && currentSection.v && workItems.length) {
          // Component row. Column layout typically:
          //   col 3: đơn vị (Công/Ca/Kg/m3 etc)
          //   col 4: định mức (small decimal)
          //   col 5-6: khối lượng & hao phí
          // Most robust: định mức = smallest positive number, hao phí = largest number
          const compName = t.replace(/^\+\s*/, "").trim();
          const compUnit = row.find((v, i) => typeof v === "string" && v.trim() && i > row.indexOf(firstText));
          const positiveNums = row.filter(v => typeof v === "number" && v > 0);
          const dm = positiveNums.length ? Math.min(...positiveNums) : 0;
          const hp = positiveNums.length ? Math.max(...positiveNums) : 0;
          // Lookup unit price from the price-sheet at the same row index.
          // In BANG4-style sheets: col 4 = định mức/khối lượng, col 5 = ĐƠN GIÁ, col 6 = thành tiền.
          // So take col 5 specifically. Fallback: second-largest number (not the max which is thành tiền).
          let donGia = 0;
          if (priceRows && priceRows[r]) {
            const pr = priceRows[r];
            if (typeof pr[5] === "number" && pr[5] > 0) {
              donGia = pr[5];
            } else {
              // Fallback: take the median of positive numbers > 100
              const priceNums = pr.filter(v => typeof v === "number" && v > 100).sort((a, b) => a - b);
              if (priceNums.length >= 2) {
                // Take second-largest to avoid picking thành tiền
                donGia = priceNums[Math.max(0, priceNums.length - 2)];
              } else if (priceNums.length === 1) {
                donGia = priceNums[0];
              }
            }
          }
          const entry = {
            ten: compName, don_vi: compUnit || "", dinh_muc: dm,
            hao_phi: hp, don_gia: donGia,
            thanh_tien: hp * donGia
          };
          const wi = workItems[workItems.length - 1];
          if (currentSection.v === "VL") wi.vat_lieu.push(entry);
          else if (currentSection.v === "NC") wi.nhan_cong.push(entry);
          else if (currentSection.v === "MAY") wi.may_thi_cong.push(entry);
        }
      }
    }
  }

  // Extract cost totals (thành tiền) from the estimate sheet by code matching
  const costByCode = {};
  if (estimateSheetName && estimateSheetName !== analysisSheetName) {
    const rows = parsed.sheets[estimateSheetName];
    for (const row of rows) {
      if (!row) continue;
      let code = null;
      for (let j = 0; j < row.length; j++) {
        if (typeof row[j] === "string" && DM_REGEX.test(row[j].trim())) { code = row[j].trim(); break; }
      }
      if (!code) continue;
      // Find last 3 numbers in the row (usually TT_VL, TT_NC, TT_MAY)
      const nums = row.filter(v => typeof v === "number");
      if (nums.length < 3) continue;
      const tt_may = nums[nums.length - 1] || 0;
      const tt_nc = nums[nums.length - 2] || 0;
      const tt_vl = nums[nums.length - 3] || 0;
      if (!costByCode[code]) costByCode[code] = { tt_vl: 0, tt_nc: 0, tt_may: 0 };
      costByCode[code].tt_vl += tt_vl;
      costByCode[code].tt_nc += tt_nc;
      costByCode[code].tt_may += tt_may;
    }
  }

  // Merge cost into work items
  for (const wi of workItems) {
    const c = costByCode[wi.so_hieu];
    if (c) {
      wi.tt_vl = c.tt_vl; wi.tt_nc = c.tt_nc; wi.tt_may = c.tt_may;
    } else {
      wi.tt_vl = wi.vat_lieu.reduce((s, x) => s + (x.thanh_tien || 0), 0);
      wi.tt_nc = wi.nhan_cong.reduce((s, x) => s + (x.thanh_tien || 0), 0);
      wi.tt_may = wi.may_thi_cong.reduce((s, x) => s + (x.thanh_tien || 0), 0);
    }
    wi.tt_tong = wi.tt_vl + wi.tt_nc + wi.tt_may;
    wi.ma_ct = ""; // to be assigned later
  }

  // Filter out items whose code repeats (keep only unique, first occurrence with the most complete breakdown)
  const seen = new Set();
  const unique = [];
  for (const wi of workItems) {
    if (seen.has(wi.so_hieu)) continue;
    seen.add(wi.so_hieu);
    unique.push(wi);
  }

  // Assign CT codes
  unique.forEach((wi, i) => { wi.ma_ct = `CT-${String(i + 1).padStart(3, "0")}`; });

  // Tên mơ hồ: "Vật liệu khác", "Máy khác"... xuất hiện ở nhiều công tác khác nhau
  // → dùng key riêng theo từng CT để không gộp nhầm
  const AMBIGUOUS = /^(vật\s*liệu\s*khác|vl\s*khác|máy\s*khác|xe\s*khác|thiết\s*bị\s*khác|nhân\s*công\s*khác|nc\s*khác|khác|other|misc)$/i;
  const ambigKey = (ten, ma_ct) => AMBIGUOUS.test((ten || "").trim()) ? `${ten}|${ma_ct}` : ten;
  const ambigTen = (ten, ma_ct) => AMBIGUOUS.test((ten || "").trim()) ? `${ten} (${ma_ct})` : ten;

  // Aggregate materials, labor, machines
  // Tên rõ ràng → gộp chung toàn dự án; tên mơ hồ → tách riêng từng công tác
  const matMap = {}, labMap = {}, mayMap = {};
  for (const wi of unique) {
    for (const vl of wi.vat_lieu) {
      if (!vl.ten) continue;
      const k = ambigKey(vl.ten, wi.ma_ct);
      const displayTen = ambigTen(vl.ten, wi.ma_ct);
      if (!matMap[k]) matMap[k] = { ten: displayTen, don_vi: vl.don_vi, khoi_luong: 0, don_gia: vl.don_gia, thanh_tien: 0, used_by: [] };
      matMap[k].khoi_luong += vl.hao_phi || 0;
      matMap[k].thanh_tien += vl.thanh_tien || 0;
      if (vl.don_gia && !matMap[k].don_gia) matMap[k].don_gia = vl.don_gia;
      matMap[k].used_by.push(wi.ma_ct);
    }
    for (const nc of wi.nhan_cong) {
      if (!nc.ten) continue;
      const k = ambigKey(nc.ten, wi.ma_ct);
      const displayTen = ambigTen(nc.ten, wi.ma_ct);
      if (!labMap[k]) labMap[k] = { ten: displayTen, don_vi: nc.don_vi, khoi_luong: 0, don_gia: nc.don_gia, thanh_tien: 0, used_by: [] };
      labMap[k].khoi_luong += nc.hao_phi || 0;
      labMap[k].thanh_tien += nc.thanh_tien || 0;
      if (nc.don_gia && !labMap[k].don_gia) labMap[k].don_gia = nc.don_gia;
      labMap[k].used_by.push(wi.ma_ct);
    }
    for (const my of wi.may_thi_cong) {
      if (!my.ten) continue;
      const k = ambigKey(my.ten, wi.ma_ct);
      const displayTen = ambigTen(my.ten, wi.ma_ct);
      if (!mayMap[k]) mayMap[k] = { ten: displayTen, don_vi: my.don_vi, khoi_luong: 0, don_gia: my.don_gia, thanh_tien: 0, used_by: [] };
      mayMap[k].khoi_luong += my.hao_phi || 0;
      mayMap[k].thanh_tien += my.thanh_tien || 0;
      if (my.don_gia && !mayMap[k].don_gia) mayMap[k].don_gia = my.don_gia;
      mayMap[k].used_by.push(wi.ma_ct);
    }
  }

  // Recompute thành tiền from authoritative khối lượng × đơn giá
  for (const m of Object.values(matMap)) m.thanh_tien = m.khoi_luong * (m.don_gia || 0);
  for (const m of Object.values(labMap)) m.thanh_tien = m.khoi_luong * (m.don_gia || 0);
  for (const m of Object.values(mayMap)) m.thanh_tien = m.khoi_luong * (m.don_gia || 0);

  const materials = Object.values(matMap).sort((a, b) => b.thanh_tien - a.thanh_tien)
    .map((m, i) => ({ ...m, ma_vl: `VL-${String(i + 1).padStart(3, "0")}`, stt: i + 1 }));
  const labor = Object.values(labMap).sort((a, b) => b.thanh_tien - a.thanh_tien)
    .map((m, i) => ({ ...m, ma_nc: `NC-${String(i + 1).padStart(3, "0")}`, stt: i + 1 }));
  const machines = Object.values(mayMap).sort((a, b) => b.thanh_tien - a.thanh_tien)
    .map((m, i) => ({ ...m, ma_may: `MAY-${String(i + 1).padStart(3, "0")}`, stt: i + 1 }));

  const tong_tien_vat_lieu = materials.reduce((s, x) => s + x.thanh_tien, 0);
  const tong_tien_nhan_cong = labor.reduce((s, x) => s + x.thanh_tien, 0);
  const tong_tien_xe_may = machines.reduce((s, x) => s + x.thanh_tien, 0);
  const tong_ct = unique.reduce((s, x) => s + (x.tt_tong || 0), 0);

  // Try to extract project name from the first few rows of any sheet.
  // Handles both Unicode Vietnamese and TCVN3-encoded strings.
  let cong_trinh = "";
  // Try Unicode sheet names first (they usually have readable project info)
  const orderedSheets = [...parsed.sheetNames].sort((a, b) => {
    // Prefer sheets whose header rows have proper Unicode Vietnamese
    const aHas = (parsed.sheets[a] || []).slice(0, 5).some(r => (r || []).some(v => typeof v === "string" && /[àáảãạâầấẩẫậăằắẳẵặèéẻẽẹêềếểễệìíỉĩịòóỏõọôồốổỗộơờớởỡợùúủũụưừứửữựỳýỷỹỵđ]/i.test(v)));
    const bHas = (parsed.sheets[b] || []).slice(0, 5).some(r => (r || []).some(v => typeof v === "string" && /[àáảãạâầấẩẫậăằắẳẵặèéẻẽẹêềếểễệìíỉĩịòóỏõọôồốổỗộơờớởỡợùúủũụưừứửữựỳýỷỹỵđ]/i.test(v)));
    return (bHas ? 1 : 0) - (aHas ? 1 : 0);
  });
  for (const name of orderedSheets) {
    const rows = parsed.sheets[name];
    for (let i = 0; i < Math.min(8, rows.length); i++) {
      const row = rows[i] || [];
      for (const v of row) {
        if (typeof v !== "string") continue;
        // Match "Công trình" in Unicode, TCVN3 garbled ("C«ng tr×nh"), or CAPS
        if (/c[ôo«]ng\s*tr[ìi×]nh/i.test(v)) {
          const cleaned = v.replace(/^.*?c[ôo«]ng\s*tr[ìi×]nh\s*:?\s*/i, "").trim();
          if (cleaned && cleaned.length > 3) { cong_trinh = cleaned; break; }
        }
      }
      if (cong_trinh) break;
    }
    if (cong_trinh) break;
  }

  return {
    cong_trinh,
    analysisSheet: analysisSheetName,
    estimateSheet: estimateSheetName,
    priceSheet: priceSheetName,
    cong_tac_list: unique.map(wi => ({
      ma: wi.ma_ct, so_hieu: wi.so_hieu, ten: wi.ten, don_vi: wi.don_vi,
      khoi_luong: wi.khoi_luong,
      vat_lieu_thanh_tien: wi.tt_vl,
      nhan_cong_thanh_tien: wi.tt_nc,
      xe_may_thanh_tien: wi.tt_may,
      tong_thanh_tien: wi.tt_tong,
      chi_tiet_vl: wi.vat_lieu,
      chi_tiet_nc: wi.nhan_cong,
      chi_tiet_may: wi.may_thi_cong,
    })),
    tong_hop_vat_lieu: materials,
    tong_hop_nhan_cong: labor,
    tong_hop_xe_may: machines,
    tong_tien_vat_lieu,
    tong_tien_nhan_cong,
    tong_tien_xe_may,
    tong_gia_tri_du_toan: Math.max(tong_ct, tong_tien_vat_lieu + tong_tien_nhan_cong + tong_tien_xe_may),
  };
};

// ============================================================
// EXPORT HELPERS
// ============================================================
const downloadCSV = (filename, headers, rows) => {
  const escape = (v) => {
    if (v === null || v === undefined) return "";
    const s = String(v).replace(/"/g, '""');
    return /[,"\n]/.test(s) ? `"${s}"` : s;
  };
  const csv = "\uFEFF" + [headers, ...rows].map(r => r.map(escape).join(",")).join("\n");
  const b64 = btoa(unescape(encodeURIComponent(csv)));
  const a = document.createElement("a");
  a.href = "data:text/csv;charset=utf-8;base64," + b64;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
};

const downloadXLSX = (filename, sheets) => {
  const wb = XLSX.utils.book_new();
  for (const { name, headers, rows } of sheets) {
    const data = [headers, ...rows];
    const ws = XLSX.utils.aoa_to_sheet(data);
    // Column widths
    ws["!cols"] = headers.map(h => ({ wch: Math.min(Math.max(String(h).length + 2, 10), 50) }));
    XLSX.utils.book_append_sheet(wb, ws, name.substring(0, 30));
  }
  XLSX.writeFile(wb, filename);
};

const downloadJSON = (filename, obj) => {
  const str = JSON.stringify(obj, null, 2);
  const b64 = btoa(unescape(encodeURIComponent(str)));
  const a = document.createElement("a");
  a.href = "data:application/json;base64," + b64;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
};

// ============================================================
// MAIN COMPONENT
// ============================================================
export default function App() {
  const [step, setStep] = useState(0);
  const [selFile, setSelFile] = useState(null);
  const [loading, setLoading] = useState(false);
  const [loadMsg, setLoadMsg] = useState("");
  const [parsed, setParsed] = useState(null);        // raw SheetJS parsed data
  const [sheetInfo, setSheetInfo] = useState(null);
  const [result, setResult] = useState(null);
  const [aiEnhancement, setAiEnhancement] = useState(null);
  const [error, setError] = useState(null);
  const [tab, setTab] = useState("tongquan");
  const [drag, setDrag] = useState(false);
  const [search, setSearch] = useState("");
  const [previewSheet, setPreviewSheet] = useState(null);
  const inputRef = useRef();

  // --------------------------------------------------------
  const handleFile = (file) => {
    if (!file) return;
    if (!/\.(xlsx|xls|xlsm)$/i.test(file.name)) {
      setError("Vui lòng chọn file .xlsx .xls hoặc .xlsm");
      return;
    }
    setError(null);
    setSelFile(file);
    setResult(null);
    setParsed(null);
    setSheetInfo(null);
    setAiEnhancement(null);
    setStep(1);
  };

  const reset = () => {
    setSelFile(null); setResult(null); setParsed(null); setSheetInfo(null);
    setAiEnhancement(null); setError(null); setStep(0); setSearch("");
    if (inputRef.current) inputRef.current.value = "";
  };

  // --------------------------------------------------------
  // STEP 1 → 2: Parse file with SheetJS
  const doParse = async () => {
    if (!selFile) return;
    setLoading(true); setError(null); setLoadMsg("Đọc file Excel...");
    try {
      const p = await parseExcelFile(selFile);
      setParsed(p);
      setPreviewSheet(p.sheetNames[0]);
      setLoadMsg("Phân tích cấu trúc các sheet...");
      await new Promise(r => setTimeout(r, 200));
      const info = analyzeSheets(p);
      setSheetInfo(info);
      setStep(2);
    } catch (e) {
      setError("Không đọc được file: " + e.message);
      setStep(1);
    }
    setLoading(false);
  };

  // STEP 2 → 3: Extract + (optional) AI enhancement
  const doExtract = async (useAI = true) => {
    if (!parsed || !sheetInfo) return;
    setLoading(true); setError(null); setLoadMsg("Trích xuất công tác và đơn giá...");
    try {
      await new Promise(r => setTimeout(r, 300));

      // Try new HM+KL extraction first (handles MA1/MA2 grouping)
      let extracted = extractFromHMKL(parsed);

      // Fall back to original extraction for other file formats
      if (!extracted) {
        extracted = extractStructured(parsed, sheetInfo);
        if (!extracted.cong_tac_list.length) {
          throw new Error("Không tìm thấy công tác nào trong file. Kiểm tra file có phải là dự toán chi tiết không.");
        }
        // Enrich with MA1/MA2 from summary sheet (best-effort for non-HM files)
        const groupMap = extractGroupInfo(parsed);
        const nhomSet1 = {}, nhomSet2 = {};
        extracted.cong_tac_list = extracted.cong_tac_list.map((ct) => {
          const g = groupMap[ct.so_hieu] || {};
          if (g.ma1) nhomSet1[g.ma1] = g.ten_nhom1 || `Nhóm ${g.ma1}`;
          if (g.ma2) nhomSet2[`${g.ma1}-${g.ma2}`] = g.ten_nhom2 || `Mục ${g.ma2}`;
          return { ...ct, ma1: g.ma1 || null, ma2: g.ma2 || null, ten_nhom1: g.ten_nhom1 || null, ten_nhom2: g.ten_nhom2 || null };
        });
        extracted.nhom_cong_viec = Object.entries(nhomSet1).map(([ma1, ten]) => ({
          ma1: Number(ma1), ten,
          nhom2: Object.entries(nhomSet2).filter(([k]) => k.startsWith(`${ma1}-`)).map(([k, t]) => ({ ma2: Number(k.split("-")[1]), ten: t })),
        }));
      }

      if (!extracted.cong_tac_list.length) {
        throw new Error("Không tìm thấy công tác nào trong file. Kiểm tra file có phải là dự toán chi tiết không.");
      }

      setResult(extracted);
      setStep(3);

      // Auto-save to storage so Module 2 can pick it up
      try {
        if (typeof window !== "undefined" && window.storage) {
          await window.storage.set("module1:latest", JSON.stringify(extracted));
        }
      } catch (e) { /* storage optional */ }

      if (useAI) {
        setLoadMsg("AI đang phân tích & phân loại hạng mục...");
        setStep(3);
        try {
          const enhancement = await runAIEnhancement(extracted);
          setAiEnhancement(enhancement);
        } catch (e) {
          console.warn("AI enhancement failed:", e);
          // Non-fatal — data extraction already worked
        }
      }
      setStep(4);
      setTab("tongquan");
    } catch (e) {
      setError(e.message);
    }
    setLoading(false);
  };

  // --------------------------------------------------------
  // AI ENHANCEMENT: classify work items into hạng mục, flag anomalies
  const runAIEnhancement = async (data) => {
    const res = await fetch("https://api.anthropic.com/v1/messages", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({
        model: "claude-sonnet-4-20250514",
        max_tokens: 1500,
        system: `Bạn là chuyên gia dự toán xây dựng Việt Nam. Phân nhóm công tác vào HẠNG MỤC lớn. Trả JSON THUẦN (không markdown, không giải thích):
{"hang_muc":[{"ma_hm":"HM-01","ten":"Tên hạng mục ngắn","cong_tac_ids":["CT-001","CT-002"]}],"nhan_xet":"1-2 câu","canh_bao":["cảnh báo nếu có"],"loai_cong_trinh":"loại công trình"}
QUY TẮC: AA.*=Chuẩn bị mặt bằng, AB.*=Đào đắp, AD.*=Mặt đường, AE.*=Đá xây/rãnh, AF.*=BTCT, AG.*=Cống, AK.*=Vật liệu đệm, AL.*=Vận chuyển, EC.*=Lớp nhựa. Nếu tên chứa "cống"→Cống, "cầu"→Cầu, "biển báo"/"cọc tiêu"→ATGT.`,
        messages: [{
          role: "user",
          content: `${data.cong_tac_list.length} công tác (${Math.round(data.tong_gia_tri_du_toan / 1e6)}tr VNĐ):\n${data.cong_tac_list.map(c => `${c.ma}|${c.so_hieu}|${c.ten}`).join("\n")}`
        }]
      })
    });
    if (!res.ok) {
      const t = await res.text();
      throw new Error(`API ${res.status}: ${t.substring(0, 200)}`);
    }
    const d = await res.json();
    let text = d.content.map(b => b.text || "").join("").trim();
    text = text.replace(/```json/gi, "").replace(/```/g, "").trim();
    const s = text.indexOf("{"), e = text.lastIndexOf("}");
    if (s !== -1 && e !== -1) text = text.substring(s, e + 1);
    return JSON.parse(text);
  };

  // --------------------------------------------------------
  // EXPORTS
  const exportCurrent = (kind) => {
    if (!result) return;
    const maps = {
      tongquan: {
        fn: "cong_tac.csv",
        hdr: ["STT", "Mã CT", "Số hiệu ĐM", "Tên Công Tác", "ĐVT", "Khối lượng", "VL(đ)", "NC(đ)", "Máy(đ)", "Tổng(đ)"],
        rows: result.cong_tac_list.map((c, i) => [
          i + 1, c.ma, c.so_hieu, c.ten, c.don_vi, c.khoi_luong,
          Math.round(c.vat_lieu_thanh_tien), Math.round(c.nhan_cong_thanh_tien),
          Math.round(c.xe_may_thanh_tien), Math.round(c.tong_thanh_tien)
        ])
      },
      vatlieu: {
        fn: "vat_lieu.csv",
        hdr: ["STT", "Mã VL", "Tên Vật Liệu", "ĐVT", "Khối lượng", "Đơn Giá", "Thành Tiền", "Dùng cho (mã CT)"],
        rows: result.tong_hop_vat_lieu.map((v, i) => [
          v.stt, v.ma_vl, v.ten, v.don_vi, v.khoi_luong,
          Math.round(v.don_gia), Math.round(v.thanh_tien), (v.used_by || []).join("; ")
        ])
      },
      nhancong: {
        fn: "nhan_cong.csv",
        hdr: ["STT", "Mã NC", "Loại Nhân Công", "ĐVT", "Số Công", "Đơn Giá", "Thành Tiền", "Dùng cho"],
        rows: result.tong_hop_nhan_cong.map((v) => [
          v.stt, v.ma_nc, v.ten, v.don_vi, v.khoi_luong,
          Math.round(v.don_gia), Math.round(v.thanh_tien), (v.used_by || []).join("; ")
        ])
      },
      xemay: {
        fn: "xe_may.csv",
        hdr: ["STT", "Mã MAY", "Tên Thiết Bị", "ĐVT", "Số Ca", "Đơn Giá", "Thành Tiền", "Dùng cho"],
        rows: result.tong_hop_xe_may.map((v) => [
          v.stt, v.ma_may, v.ten, v.don_vi, v.khoi_luong,
          Math.round(v.don_gia), Math.round(v.thanh_tien), (v.used_by || []).join("; ")
        ])
      },
    };
    const m = maps[kind] || maps.tongquan;
    downloadCSV(m.fn, m.hdr, m.rows);
  };

  const exportAllXLSX = () => {
    if (!result) return;
    const sheets = [
      {
        name: "1_Cong_Tac",
        headers: ["STT", "Mã CT", "Số hiệu ĐM", "Tên Công Tác", "ĐVT", "Khối lượng", "VL", "NC", "Máy", "Tổng"],
        rows: result.cong_tac_list.map((c, i) => [
          i + 1, c.ma, c.so_hieu, c.ten, c.don_vi, c.khoi_luong,
          Math.round(c.vat_lieu_thanh_tien), Math.round(c.nhan_cong_thanh_tien),
          Math.round(c.xe_may_thanh_tien), Math.round(c.tong_thanh_tien)
        ])
      },
      {
        name: "2_Vat_Lieu",
        headers: ["STT", "Mã VL", "Tên", "ĐVT", "Khối lượng", "Đơn giá", "Thành tiền"],
        rows: result.tong_hop_vat_lieu.map(v => [v.stt, v.ma_vl, v.ten, v.don_vi, v.khoi_luong, Math.round(v.don_gia), Math.round(v.thanh_tien)])
      },
      {
        name: "3_Nhan_Cong",
        headers: ["STT", "Mã NC", "Loại", "ĐVT", "Số công", "Đơn giá", "Thành tiền"],
        rows: result.tong_hop_nhan_cong.map(v => [v.stt, v.ma_nc, v.ten, v.don_vi, v.khoi_luong, Math.round(v.don_gia), Math.round(v.thanh_tien)])
      },
      {
        name: "4_Xe_May",
        headers: ["STT", "Mã MAY", "Tên", "ĐVT", "Số ca", "Đơn giá", "Thành tiền"],
        rows: result.tong_hop_xe_may.map(v => [v.stt, v.ma_may, v.ten, v.don_vi, v.khoi_luong, Math.round(v.don_gia), Math.round(v.thanh_tien)])
      },
    ];
    downloadXLSX("module1_tong_hop_du_toan.xlsx", sheets);
  };

  // --------------------------------------------------------
  // FILTERED DATA (search)
  const filtered = useMemo(() => {
    if (!result) return null;
    const q = search.trim().toLowerCase();
    if (!q) return result;
    const match = (s) => String(s || "").toLowerCase().includes(q);
    return {
      ...result,
      cong_tac_list: result.cong_tac_list.filter(c => match(c.ten) || match(c.ma) || match(c.so_hieu)),
      tong_hop_vat_lieu: result.tong_hop_vat_lieu.filter(v => match(v.ten) || match(v.ma_vl)),
      tong_hop_nhan_cong: result.tong_hop_nhan_cong.filter(v => match(v.ten) || match(v.ma_nc)),
      tong_hop_xe_may: result.tong_hop_xe_may.filter(v => match(v.ten) || match(v.ma_may)),
    };
  }, [result, search]);

  const TR = ({ cols, color }) => (
    <tr style={{ background: `${color}18`, borderTop: `2px solid ${color}` }}>
      {cols.map((c, i) => (
        <td key={i} style={{ ...S.td, fontFamily: i > 0 ? "monospace" : "inherit", textAlign: i > 0 ? "right" : "left", color, fontWeight: 700 }}>{c}</td>
      ))}
    </tr>
  );

  // ============================================================
  // RENDER
  // ============================================================
  return (
    <div style={S.wrap}>
      {/* HEADER */}
      <div style={S.hdr}>
        <div style={{ width: 36, height: 36, background: "linear-gradient(135deg,#f97316,#dc2626)", borderRadius: 8, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 20, flexShrink: 0 }}>🏗️</div>
        <div>
          <div style={{ fontWeight: 800, fontSize: 16 }}>HỆ THỐNG QUẢN LÝ DỰ TOÁN XÂY DỰNG</div>
          <div style={{ fontSize: 10, color: "#8b949e", letterSpacing: 2 }}>MODULE 1 — UPLOAD & AI PHÂN TÍCH FILE EXCEL</div>
        </div>
        <div style={{ marginLeft: "auto", display: "flex", gap: 8 }}>
          <div style={{ background: "rgba(34,197,94,.12)", border: "1px solid rgba(34,197,94,.3)", color: "#22c55e", fontSize: 11, padding: "3px 9px", borderRadius: 4 }}>● v2.0</div>
          <div style={{ background: "rgba(249,115,22,.12)", border: "1px solid rgba(249,115,22,.3)", color: "#f97316", fontSize: 11, padding: "3px 9px", borderRadius: 4 }}>SheetJS + AI</div>
        </div>
      </div>

      <div style={S.main}>
        {/* STEPS */}
        <div style={S.stepsRow}>
          {STEPS.map((lbl, i) => {
            const done = step > i;
            const active = step === i;
            return (
              <div key={i} style={{ flex: 1, padding: "10px 12px", display: "flex", alignItems: "center", gap: 7, fontSize: 12, color: done ? "#22c55e" : active ? "#f97316" : "#484f58", background: done ? "rgba(34,197,94,.04)" : active ? "rgba(249,115,22,.06)" : "transparent", borderRight: i < STEPS.length - 1 ? "1px solid #30363d" : "none" }}>
                <div style={{ width: 21, height: 21, borderRadius: "50%", border: `1.5px solid ${done ? "#22c55e" : active ? "#f97316" : "#484f58"}`, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 10, fontWeight: 700, background: done ? "#22c55e" : active ? "#f97316" : "transparent", color: (done || active) ? "#fff" : "#484f58", flexShrink: 0 }}>
                  {done ? "✓" : i + 1}
                </div>
                <span style={{ fontWeight: 500, fontSize: 11 }}>{lbl}</span>
              </div>
            );
          })}
        </div>

        {/* HIDDEN FILE INPUT */}
        <input ref={inputRef} type="file" accept=".xlsx,.xls,.xlsm" style={{ display: "none" }} onChange={e => { if (e.target.files && e.target.files[0]) handleFile(e.target.files[0]); }} />

        {/* ERROR */}
        {error && (
          <div style={S.err}>
            <span style={{ fontSize: 18 }}>⚠️</span>
            <div>
              <div style={{ color: "#fca5a5", fontWeight: 600, marginBottom: 3 }}>Có lỗi xảy ra</div>
              <div style={{ color: "#8b949e", fontSize: 11, fontFamily: "monospace" }}>{error}</div>
            </div>
          </div>
        )}

        {/* STEP 0: DROP ZONE */}
        {!selFile && (
          <div
            style={{ border: `2px dashed ${drag ? "#f97316" : "#30363d"}`, borderRadius: 12, padding: "50px 20px", textAlign: "center", cursor: "pointer", background: drag ? "rgba(249,115,22,.05)" : "#161b22", transition: ".2s", marginBottom: 14 }}
            onDragOver={e => { e.preventDefault(); setDrag(true); }}
            onDragLeave={() => setDrag(false)}
            onDrop={e => { e.preventDefault(); setDrag(false); if (e.dataTransfer.files[0]) handleFile(e.dataTransfer.files[0]); }}
            onClick={() => inputRef.current?.click()}
          >
            <div style={{ fontSize: 52, marginBottom: 14 }}>📂</div>
            <div style={{ fontSize: 20, fontWeight: 800, marginBottom: 6 }}>Kéo & Thả File Dự Toán Excel Vào Đây</div>
            <div style={{ color: "#8b949e", marginBottom: 18, fontSize: 12 }}>Hỗ trợ file dự toán có bảng chi tiết (BANG5 / BANG4) với các định mức AA.*, AB.*, AD.*, AE.*, AF.*, AG.*...</div>
            <div style={{ display: "flex", gap: 8, justifyContent: "center", marginBottom: 18 }}>
              {[".xlsx", ".xls", ".xlsm"].map(f => <span key={f} style={{ background: "#1c2330", border: "1px solid #30363d", padding: "3px 9px", borderRadius: 4, fontSize: 11, fontFamily: "monospace", color: "#8b949e" }}>{f}</span>)}
            </div>
            <button style={S.btnP} onClick={e => { e.stopPropagation(); inputRef.current?.click(); }}>📁 Chọn File Excel</button>
          </div>
        )}

        {/* STEP 1: FILE SELECTED → PARSE */}
        {selFile && !parsed && !loading && (
          <div style={{ ...S.card, padding: "14px 16px", display: "flex", alignItems: "center", gap: 12, flexWrap: "wrap" }}>
            <span style={{ fontSize: 28 }}>📊</span>
            <div style={{ flex: 1, minWidth: 200 }}>
              <div style={{ fontWeight: 700, fontSize: 14 }}>{selFile.name}</div>
              <div style={{ color: "#8b949e", fontSize: 11, fontFamily: "monospace", marginTop: 2 }}>{(selFile.size / 1024).toFixed(1)} KB</div>
            </div>
            <span style={{ color: "#22c55e", fontWeight: 600, fontSize: 12 }}>✓ Đã tải lên</span>
            <button style={S.btnP} onClick={doParse}>🔍 Đọc File Excel</button>
            <button style={S.btnS} onClick={reset}>✕ Bỏ chọn</button>
          </div>
        )}

        {/* STEP 2: SHEET PREVIEW + EXTRACT */}
        {parsed && sheetInfo && !result && !loading && (
          <>
            <div style={S.ok}>
              <span style={{ fontSize: 18 }}>✅</span>
              <div style={{ flex: 1 }}>
                <div style={{ color: "#86efac", fontWeight: 600, marginBottom: 3 }}>Đọc file thành công</div>
                <div style={{ color: "#8b949e", fontSize: 11 }}>Phát hiện <b style={{ color: "#e6edf3" }}>{parsed.sheetNames.length} sheet</b>. Hãy xem trước rồi nhấn "Trích xuất dữ liệu" để tiến hành phân tích.</div>
              </div>
              <button style={S.btnP} onClick={() => doExtract(true)}>🤖 Trích xuất + AI Phân Tích</button>
              <button style={S.btnS} onClick={() => doExtract(false)}>⚡ Trích xuất nhanh (không AI)</button>
            </div>

            <div style={S.card}>
              <div style={{ padding: "10px 14px", background: "#1c2330", borderBottom: "1px solid #30363d", display: "flex", alignItems: "center", gap: 8 }}>
                <b>📋 Cấu trúc các Sheet</b>
                <span style={{ background: "rgba(255,255,255,.06)", border: "1px solid #30363d", padding: "1px 7px", borderRadius: 4, fontSize: 11, color: "#8b949e" }}>{parsed.sheetNames.length} sheet</span>
              </div>
              <div style={{ display: "flex", gap: 6, padding: "10px 14px", borderBottom: "1px solid #30363d", flexWrap: "wrap", background: "#0d1117" }}>
                {parsed.sheetNames.map(n => {
                  const info = sheetInfo[n];
                  const isImportant = info.isDetailEstimate;
                  return (
                    <button key={n} onClick={() => setPreviewSheet(n)}
                      style={{ background: previewSheet === n ? "#1c2330" : "transparent", border: `1px solid ${isImportant ? "rgba(249,115,22,.4)" : "#30363d"}`, color: previewSheet === n ? "#e6edf3" : "#8b949e", padding: "4px 10px", borderRadius: 4, cursor: "pointer", fontSize: 11, display: "inline-flex", alignItems: "center", gap: 5 }}>
                      {isImportant && <span style={{ color: "#f97316" }}>★</span>}
                      {n}
                      <span style={{ color: "#484f58", fontSize: 9 }}>{info.rows}r</span>
                    </button>
                  );
                })}
              </div>
              {previewSheet && (
                <div style={{ padding: "8px 14px", background: "#1c2330", borderBottom: "1px solid #30363d", fontSize: 11, color: "#8b949e", display: "flex", gap: 12, flexWrap: "wrap" }}>
                  <span>📐 {sheetInfo[previewSheet].rows} dòng × {(parsed.sheets[previewSheet][5] || []).length} cột</span>
                  <span>🏷️ {sheetInfo[previewSheet].dmCount} định mức</span>
                  <span>🔢 {sheetInfo[previewSheet].numCols.length} cột số</span>
                  {sheetInfo[previewSheet].compCount > 0 && <span>🧱 {sheetInfo[previewSheet].compCount} thành phần VL/NC/Máy</span>}
                  {sheetInfo[previewSheet].isDetailEstimate && <span style={{ color: "#f97316" }}>★ Sheet dự toán chi tiết</span>}
                </div>
              )}
              {previewSheet && (
                <div style={{ ...S.scroll, maxHeight: 320 }}>
                  <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 11 }}>
                    <tbody>
                      {(parsed.sheets[previewSheet] || []).slice(0, 50).map((row, i) => (
                        <tr key={i} style={{ background: i % 2 ? "rgba(255,255,255,.015)" : "transparent" }}>
                          <td style={{ ...S.td, color: "#484f58", fontFamily: "monospace", padding: "4px 8px", width: 30 }}>{i + 1}</td>
                          {(row || []).slice(0, 12).map((c, j) => (
                            <td key={j} style={{ ...S.td, padding: "4px 8px", maxWidth: 200, overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap", fontFamily: typeof c === "number" ? "monospace" : "inherit", textAlign: typeof c === "number" ? "right" : "left", color: typeof c === "number" ? "#fcd34d" : "#e6edf3" }}>
                              {c === null || c === undefined ? <span style={{ color: "#30363d" }}>·</span> : typeof c === "number" ? fmtDec(c, 2) : String(c).substring(0, 60)}
                            </td>
                          ))}
                        </tr>
                      ))}
                    </tbody>
                  </table>
                  {(parsed.sheets[previewSheet] || []).length > 50 && (
                    <div style={{ padding: "8px 14px", color: "#484f58", fontSize: 11, textAlign: "center", background: "#0d1117" }}>
                      ...và {(parsed.sheets[previewSheet] || []).length - 50} dòng nữa (chỉ xem trước 50 dòng đầu)
                    </div>
                  )}
                </div>
              )}
            </div>
          </>
        )}

        {/* LOADING */}
        {loading && (
          <div style={{ ...S.card, padding: "40px 20px", textAlign: "center" }}>
            <div style={{ width: 44, height: 44, border: "3px solid #30363d", borderTopColor: "#f97316", borderRadius: "50%", animation: "spin .8s linear infinite", margin: "0 auto 16px" }} />
            <div style={{ fontSize: 17, fontWeight: 800, marginBottom: 8 }}>Đang xử lý...</div>
            <div style={{ color: "#f97316", fontSize: 13 }}>{loadMsg}</div>
          </div>
        )}

        {/* STEP 4: RESULTS */}
        {result && !loading && filtered && (
          <>
            {/* PROJECT INFO */}
            {result.cong_trinh && (
              <div style={{ ...S.card, padding: "14px 18px", display: "flex", alignItems: "center", gap: 14, flexWrap: "wrap" }}>
                <span style={{ fontSize: 22 }}>🏗️</span>
                <div style={{ flex: 1, minWidth: 200 }}>
                  <div style={{ fontSize: 10, color: "#8b949e", textTransform: "uppercase", letterSpacing: 1, marginBottom: 2 }}>Công trình</div>
                  <div style={{ fontWeight: 700, fontSize: 14 }}>{result.cong_trinh}</div>
                </div>
                {aiEnhancement?.loai_cong_trinh && <Bdg t={aiEnhancement.loai_cong_trinh} c="#fbbf24" bg="rgba(251,191,36,.12)" bc="rgba(251,191,36,.3)" />}
                <div style={{ fontSize: 10, color: "#484f58", fontFamily: "monospace" }}>Sheet: {result.analysisSheet}{result.estimateSheet && result.estimateSheet !== result.analysisSheet ? ` + ${result.estimateSheet}` : ""}</div>
              </div>
            )}

            {/* AI INSIGHT */}
            {aiEnhancement?.nhan_xet && (
              <div style={{ ...S.card, padding: "14px 18px", borderLeft: "3px solid #a855f7" }}>
                <div style={{ display: "flex", gap: 10, alignItems: "flex-start" }}>
                  <span style={{ fontSize: 20 }}>🤖</span>
                  <div style={{ flex: 1 }}>
                    <div style={{ fontSize: 10, color: "#c084fc", textTransform: "uppercase", letterSpacing: 1, marginBottom: 4, fontWeight: 700 }}>Nhận xét của AI</div>
                    <div style={{ color: "#e6edf3", fontSize: 12, lineHeight: 1.6 }}>{aiEnhancement.nhan_xet}</div>
                    {aiEnhancement.canh_bao && aiEnhancement.canh_bao.length > 0 && (
                      <div style={{ marginTop: 8, paddingTop: 8, borderTop: "1px solid #30363d" }}>
                        <div style={{ fontSize: 10, color: "#fca5a5", textTransform: "uppercase", letterSpacing: 1, marginBottom: 4, fontWeight: 700 }}>⚠️ Cảnh báo</div>
                        {aiEnhancement.canh_bao.map((w, i) => (
                          <div key={i} style={{ color: "#fca5a5", fontSize: 11, marginBottom: 3 }}>• {w}</div>
                        ))}
                      </div>
                    )}
                  </div>
                </div>
              </div>
            )}

            {/* KPI CARDS */}
            <div style={S.sgrid}>
              {[
                { lbl: "Tổng Dự Toán", val: result.tong_gia_tri_du_toan, color: "#f97316", icon: "💰", sub: `${result.cong_tac_list.length} công tác` },
                { lbl: "Vật Liệu", val: result.tong_tien_vat_lieu, color: "#3b82f6", icon: "📦", sub: `${result.tong_hop_vat_lieu.length} loại` },
                { lbl: "Nhân Công", val: result.tong_tien_nhan_cong, color: "#22c55e", icon: "👷", sub: `${result.tong_hop_nhan_cong.length} loại bậc` },
                { lbl: "Xe Máy & TB", val: result.tong_tien_xe_may, color: "#fb923c", icon: "🚜", sub: `${result.tong_hop_xe_may.length} loại` },
              ].map(c => (
                <div key={c.lbl} style={{ background: "#161b22", border: "1px solid #30363d", borderRadius: 10, padding: 14, borderLeft: `3px solid ${c.color}`, position: "relative", overflow: "hidden" }}>
                  <div style={{ fontSize: 10, color: "#8b949e", textTransform: "uppercase", letterSpacing: 1, marginBottom: 3 }}>{c.lbl}</div>
                  <div style={{ fontSize: c.val > 1e10 ? 14 : c.val > 1e8 ? 16 : 18, fontWeight: 800, color: c.color, wordBreak: "break-all" }}>{c.val > 0 ? fmt(c.val) + " đ" : c.sub}</div>
                  <div style={{ fontSize: 10, color: "#484f58", marginTop: 2 }}>{c.sub}</div>
                  <div style={{ position: "absolute", right: 8, top: "50%", transform: "translateY(-50%)", fontSize: 26, opacity: .1 }}>{c.icon}</div>
                </div>
              ))}
            </div>

            {/* TABS + SEARCH */}
            <div style={{ display: "flex", gap: 10, marginBottom: 14, flexWrap: "wrap", alignItems: "center" }}>
              <div style={S.tabs}>
                {TABS.map(t => (
                  <button key={t.id} onClick={() => setTab(t.id)}
                    style={{ ...S.btnS, background: tab === t.id ? "#0d1117" : "transparent", color: tab === t.id ? t.color : "#8b949e", borderColor: tab === t.id ? t.color : "transparent", boxShadow: tab === t.id ? `0 1px 4px ${t.color}40` : "none", padding: "6px 14px", fontWeight: tab === t.id ? 700 : 400 }}>
                    {t.label}
                  </button>
                ))}
              </div>
              <input type="search" placeholder="🔍 Tìm kiếm..." value={search} onChange={e => setSearch(e.target.value)}
                style={{ ...S.input, flex: 1, minWidth: 180, maxWidth: 280 }} />
              <button style={S.btnG} onClick={exportAllXLSX}>⬇ Xuất Excel (4 sheet)</button>
              <button style={{ ...S.btnB || S.btnG, background: "linear-gradient(135deg,#3b82f6,#1e40af)" }} onClick={() => downloadJSON(`module1_${(result.cong_trinh || "du_toan").substring(0, 30).replace(/[^a-zA-Z0-9]/g, "_")}.json`, result)}>⬇ Xuất JSON (cho M2)</button>
            </div>

            {/* TAB: TỔNG QUAN */}
            {tab === "tongquan" && (
              <div style={S.card}>
                <div style={{ padding: "10px 14px", background: "#1c2330", borderBottom: "1px solid #30363d", display: "flex", alignItems: "center", gap: 8 }}>
                  <b>📋 Tổng hợp công tác & chi phí</b>
                  <span style={{ background: "rgba(255,255,255,.06)", border: "1px solid #30363d", padding: "1px 7px", borderRadius: 4, fontSize: 11, color: "#8b949e" }}>{filtered.cong_tac_list.length}/{result.cong_tac_list.length} công tác</span>
                </div>
                <div style={S.scroll}>
                  <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 12 }}>
                    <thead>
                      <tr>
                        <th style={S.th()}>STT</th>
                        <th style={S.th()}>Mã CT</th>
                        <th style={S.th()}>Số hiệu ĐM</th>
                        <th style={S.th()}>Tên công tác</th>
                        <th style={S.th()}>ĐVT</th>
                        <th style={S.th()}>Khối lượng</th>
                        <th style={S.th("#60a5fa")}>VL (đ)</th>
                        <th style={S.th("#4ade80")}>NC (đ)</th>
                        <th style={S.th("#fb923c")}>Máy (đ)</th>
                        <th style={S.th("#f97316")}>Tổng (đ)</th>
                      </tr>
                    </thead>
                    <tbody>
                      {filtered.cong_tac_list.map((ct, i) => (
                        <tr key={i} style={{ background: i % 2 ? "rgba(255,255,255,.015)" : "transparent" }}>
                          <td style={S.td}>{i + 1}</td>
                          <td style={S.td}><Bdg t={ct.ma} /></td>
                          <td style={{ ...S.td, fontFamily: "monospace", color: "#c084fc" }}>{ct.so_hieu}</td>
                          <td style={{ ...S.td, maxWidth: 280, whiteSpace: "normal" }}>{ct.ten}</td>
                          <td style={{ ...S.td, textAlign: "center", color: "#8b949e" }}>{ct.don_vi}</td>
                          <td style={{ ...S.td, fontFamily: "monospace", textAlign: "right" }}>{fmtDec(ct.khoi_luong)}</td>
                          <td style={{ ...S.td, fontFamily: "monospace", textAlign: "right", color: "#60a5fa" }}>{fmt(Math.round(ct.vat_lieu_thanh_tien))}</td>
                          <td style={{ ...S.td, fontFamily: "monospace", textAlign: "right", color: "#4ade80" }}>{fmt(Math.round(ct.nhan_cong_thanh_tien))}</td>
                          <td style={{ ...S.td, fontFamily: "monospace", textAlign: "right", color: "#fb923c" }}>{fmt(Math.round(ct.xe_may_thanh_tien))}</td>
                          <td style={{ ...S.td, fontFamily: "monospace", textAlign: "right", color: "#f97316", fontWeight: 700 }}>{fmt(Math.round(ct.tong_thanh_tien))}</td>
                        </tr>
                      ))}
                      {!search && <TR color="#f97316" cols={["CỘNG", "", "", "", "", "", fmt(Math.round(result.tong_tien_vat_lieu)), fmt(Math.round(result.tong_tien_nhan_cong)), fmt(Math.round(result.tong_tien_xe_may)), fmt(Math.round(result.tong_gia_tri_du_toan))]} />}
                    </tbody>
                  </table>
                </div>
                <div style={S.xbar}><button style={S.btnP} onClick={() => exportCurrent("tongquan")}>⬇ Xuất CSV</button></div>
              </div>
            )}

            {/* TAB: CÔNG TÁC (hạng mục do AI phân) */}
            {tab === "congtac" && (
              <div style={S.card}>
                <div style={{ padding: "10px 14px", background: "#1c2330", borderBottom: "1px solid #30363d", display: "flex", alignItems: "center", gap: 8 }}>
                  <b style={{ color: "#c084fc" }}>🏗️ Phân nhóm theo Hạng mục</b>
                  {aiEnhancement?.hang_muc && <span style={{ background: "rgba(168,85,247,.12)", border: "1px solid rgba(168,85,247,.3)", padding: "1px 7px", borderRadius: 4, fontSize: 11, color: "#c084fc" }}>{aiEnhancement.hang_muc.length} hạng mục (AI)</span>}
                </div>
                {aiEnhancement?.hang_muc ? (
                  <div style={{ padding: 14 }}>
                    {aiEnhancement.hang_muc.map((hm, i) => {
                      const ctList = result.cong_tac_list.filter(c => (hm.cong_tac_ids || []).includes(c.ma));
                      const hmTotal = ctList.reduce((s, c) => s + (c.tong_thanh_tien || 0), 0);
                      return (
                        <div key={i} style={{ background: "#0d1117", border: "1px solid #30363d", borderRadius: 8, marginBottom: 10, overflow: "hidden" }}>
                          <div style={{ padding: "10px 14px", background: "linear-gradient(90deg,rgba(168,85,247,.08),transparent)", borderBottom: "1px solid #30363d", display: "flex", alignItems: "center", gap: 10 }}>
                            <Bdg t={hm.ma_hm} c="#c084fc" bg="rgba(168,85,247,.12)" bc="rgba(168,85,247,.4)" />
                            <div style={{ flex: 1 }}>
                              <div style={{ fontWeight: 700, fontSize: 13 }}>{hm.ten}</div>
                              {hm.mo_ta && <div style={{ fontSize: 11, color: "#8b949e", marginTop: 2 }}>{hm.mo_ta}</div>}
                            </div>
                            <div style={{ textAlign: "right" }}>
                              <div style={{ fontSize: 10, color: "#8b949e" }}>{ctList.length} công tác</div>
                              <div style={{ fontFamily: "monospace", color: "#f97316", fontWeight: 700, fontSize: 13 }}>{fmt(Math.round(hmTotal))} đ</div>
                            </div>
                          </div>
                          <div style={{ padding: "8px 14px", fontSize: 11, color: "#8b949e", display: "flex", gap: 6, flexWrap: "wrap" }}>
                            {ctList.map(c => <Bdg key={c.ma} t={`${c.ma}: ${c.ten.substring(0, 40)}${c.ten.length > 40 ? "..." : ""}`} />)}
                          </div>
                        </div>
                      );
                    })}
                  </div>
                ) : (
                  <div style={{ padding: 30, textAlign: "center", color: "#8b949e", fontSize: 12 }}>
                    Phân nhóm hạng mục chưa có (chế độ trích xuất nhanh). Nhấn "Phân tích lại với AI" để tạo.
                  </div>
                )}
              </div>
            )}

            {/* TAB: VẬT LIỆU */}
            {tab === "vatlieu" && (
              <div style={S.card}>
                <div style={{ padding: "10px 14px", background: "#1c2330", borderBottom: "1px solid #30363d", display: "flex", alignItems: "center", gap: 8 }}>
                  <b style={{ color: "#60a5fa" }}>📦 Tổng hợp Vật Liệu</b>
                  <span style={{ background: "rgba(255,255,255,.06)", border: "1px solid #30363d", padding: "1px 7px", borderRadius: 4, fontSize: 11, color: "#8b949e" }}>{filtered.tong_hop_vat_lieu.length}/{result.tong_hop_vat_lieu.length} loại</span>
                </div>
                <div style={S.scroll}>
                  <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 12 }}>
                    <thead>
                      <tr>
                        <th style={S.th()}>STT</th>
                        <th style={S.th()}>Mã VL</th>
                        <th style={S.th()}>Tên vật liệu</th>
                        <th style={S.th()}>ĐVT</th>
                        <th style={S.th("#60a5fa")}>Khối lượng</th>
                        <th style={S.th()}>Đơn giá (đ)</th>
                        <th style={S.th("#60a5fa")}>Thành tiền (đ)</th>
                        <th style={S.th()}>% tổng VL</th>
                      </tr>
                    </thead>
                    <tbody>
                      {filtered.tong_hop_vat_lieu.map((vl, i) => (
                        <tr key={i} style={{ background: i % 2 ? "rgba(255,255,255,.015)" : "transparent" }}>
                          <td style={S.td}>{vl.stt}</td>
                          <td style={S.td}><Bdg t={vl.ma_vl} c="#93c5fd" bg="rgba(59,130,246,.1)" bc="rgba(59,130,246,.3)" /></td>
                          <td style={{ ...S.td, maxWidth: 280, whiteSpace: "normal" }}>{vl.ten}</td>
                          <td style={{ ...S.td, textAlign: "center", color: "#8b949e" }}>{vl.don_vi}</td>
                          <td style={{ ...S.td, fontFamily: "monospace", textAlign: "right", color: "#60a5fa" }}>{fmtDec(vl.khoi_luong)}</td>
                          <td style={{ ...S.td, fontFamily: "monospace", textAlign: "right" }}>{fmt(Math.round(vl.don_gia))}</td>
                          <td style={{ ...S.td, fontFamily: "monospace", textAlign: "right", color: "#60a5fa", fontWeight: 600 }}>{fmt(Math.round(vl.thanh_tien))}</td>
                          <td style={{ ...S.td, fontFamily: "monospace", textAlign: "right", color: "#8b949e" }}>{((vl.thanh_tien / result.tong_tien_vat_lieu) * 100).toFixed(1)}%</td>
                        </tr>
                      ))}
                      {!search && <TR color="#3b82f6" cols={["TỔNG CỘNG VẬT LIỆU", "", "", "", "", "", fmt(Math.round(result.tong_tien_vat_lieu)), "100%"]} />}
                    </tbody>
                  </table>
                </div>
                <div style={S.xbar}><button style={S.btnP} onClick={() => exportCurrent("vatlieu")}>⬇ Xuất CSV</button></div>
              </div>
            )}

            {/* TAB: NHÂN CÔNG */}
            {tab === "nhancong" && (
              <div style={S.card}>
                <div style={{ padding: "10px 14px", background: "#1c2330", borderBottom: "1px solid #30363d", display: "flex", alignItems: "center", gap: 8 }}>
                  <b style={{ color: "#4ade80" }}>👷 Tổng hợp Nhân Công</b>
                  <span style={{ background: "rgba(255,255,255,.06)", border: "1px solid #30363d", padding: "1px 7px", borderRadius: 4, fontSize: 11, color: "#8b949e" }}>{filtered.tong_hop_nhan_cong.length}/{result.tong_hop_nhan_cong.length} loại</span>
                </div>
                <div style={S.scroll}>
                  <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 12 }}>
                    <thead>
                      <tr>
                        <th style={S.th()}>STT</th>
                        <th style={S.th()}>Mã NC</th>
                        <th style={S.th()}>Loại nhân công</th>
                        <th style={S.th()}>ĐVT</th>
                        <th style={S.th("#4ade80")}>Số công</th>
                        <th style={S.th()}>Đơn giá (đ)</th>
                        <th style={S.th("#4ade80")}>Thành tiền (đ)</th>
                        <th style={S.th()}>% tổng NC</th>
                      </tr>
                    </thead>
                    <tbody>
                      {filtered.tong_hop_nhan_cong.map((nc, i) => (
                        <tr key={i} style={{ background: i % 2 ? "rgba(255,255,255,.015)" : "transparent" }}>
                          <td style={S.td}>{nc.stt}</td>
                          <td style={S.td}><Bdg t={nc.ma_nc} c="#86efac" bg="rgba(34,197,94,.1)" bc="rgba(34,197,94,.3)" /></td>
                          <td style={{ ...S.td, maxWidth: 280, whiteSpace: "normal" }}>{nc.ten}</td>
                          <td style={{ ...S.td, textAlign: "center", color: "#8b949e" }}>{nc.don_vi}</td>
                          <td style={{ ...S.td, fontFamily: "monospace", textAlign: "right", color: "#4ade80" }}>{fmtDec(nc.khoi_luong)}</td>
                          <td style={{ ...S.td, fontFamily: "monospace", textAlign: "right" }}>{fmt(Math.round(nc.don_gia))}</td>
                          <td style={{ ...S.td, fontFamily: "monospace", textAlign: "right", color: "#4ade80", fontWeight: 600 }}>{fmt(Math.round(nc.thanh_tien))}</td>
                          <td style={{ ...S.td, fontFamily: "monospace", textAlign: "right", color: "#8b949e" }}>{((nc.thanh_tien / result.tong_tien_nhan_cong) * 100).toFixed(1)}%</td>
                        </tr>
                      ))}
                      {!search && <TR color="#22c55e" cols={["TỔNG CỘNG NHÂN CÔNG", "", "", "", "", "", fmt(Math.round(result.tong_tien_nhan_cong)), "100%"]} />}
                    </tbody>
                  </table>
                </div>
                <div style={S.xbar}><button style={S.btnP} onClick={() => exportCurrent("nhancong")}>⬇ Xuất CSV</button></div>
              </div>
            )}

            {/* TAB: XE MÁY */}
            {tab === "xemay" && (
              <div style={S.card}>
                <div style={{ padding: "10px 14px", background: "#1c2330", borderBottom: "1px solid #30363d", display: "flex", alignItems: "center", gap: 8 }}>
                  <b style={{ color: "#fb923c" }}>🚜 Tổng hợp Xe Máy & Thiết Bị</b>
                  <span style={{ background: "rgba(255,255,255,.06)", border: "1px solid #30363d", padding: "1px 7px", borderRadius: 4, fontSize: 11, color: "#8b949e" }}>{filtered.tong_hop_xe_may.length}/{result.tong_hop_xe_may.length} loại</span>
                </div>
                <div style={S.scroll}>
                  <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 12 }}>
                    <thead>
                      <tr>
                        <th style={S.th()}>STT</th>
                        <th style={S.th()}>Mã MAY</th>
                        <th style={S.th()}>Tên thiết bị</th>
                        <th style={S.th()}>ĐVT</th>
                        <th style={S.th("#fb923c")}>Số ca</th>
                        <th style={S.th()}>Đơn giá (đ)</th>
                        <th style={S.th("#fb923c")}>Thành tiền (đ)</th>
                        <th style={S.th()}>% tổng Máy</th>
                      </tr>
                    </thead>
                    <tbody>
                      {filtered.tong_hop_xe_may.map((m, i) => (
                        <tr key={i} style={{ background: i % 2 ? "rgba(255,255,255,.015)" : "transparent" }}>
                          <td style={S.td}>{m.stt}</td>
                          <td style={S.td}><Bdg t={m.ma_may} c="#fdba74" bg="rgba(249,115,22,.1)" bc="rgba(249,115,22,.3)" /></td>
                          <td style={{ ...S.td, maxWidth: 280, whiteSpace: "normal" }}>{m.ten}</td>
                          <td style={{ ...S.td, textAlign: "center", color: "#8b949e" }}>{m.don_vi}</td>
                          <td style={{ ...S.td, fontFamily: "monospace", textAlign: "right", color: "#fb923c" }}>{fmtDec(m.khoi_luong)}</td>
                          <td style={{ ...S.td, fontFamily: "monospace", textAlign: "right" }}>{fmt(Math.round(m.don_gia))}</td>
                          <td style={{ ...S.td, fontFamily: "monospace", textAlign: "right", color: "#fb923c", fontWeight: 600 }}>{fmt(Math.round(m.thanh_tien))}</td>
                          <td style={{ ...S.td, fontFamily: "monospace", textAlign: "right", color: "#8b949e" }}>{((m.thanh_tien / result.tong_tien_xe_may) * 100).toFixed(1)}%</td>
                        </tr>
                      ))}
                      {!search && <TR color="#f97316" cols={["TỔNG CỘNG XE MÁY", "", "", "", "", "", fmt(Math.round(result.tong_tien_xe_may)), "100%"]} />}
                    </tbody>
                  </table>
                </div>
                <div style={S.xbar}><button style={S.btnP} onClick={() => exportCurrent("xemay")}>⬇ Xuất CSV</button></div>
              </div>
            )}

            {/* TAB: MÃ HÓA */}
            {tab === "mahoa" && (
              <div style={S.card}>
                <div style={{ padding: "10px 14px", background: "#1c2330", borderBottom: "1px solid #30363d", display: "flex", alignItems: "center", gap: 8 }}>
                  <b style={{ color: "#ec4899" }}>🏷️ Bảng mã hóa</b>
                  <span style={{ background: "rgba(255,255,255,.06)", border: "1px solid #30363d", padding: "1px 7px", borderRadius: 4, fontSize: 11, color: "#8b949e" }}>
                    {result.cong_tac_list.length} CT + {result.tong_hop_vat_lieu.length} VL + {result.tong_hop_nhan_cong.length} NC + {result.tong_hop_xe_may.length} MAY
                  </span>
                </div>
                <div style={S.scroll}>
                  <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 12 }}>
                    <thead>
                      <tr>
                        <th style={S.th()}>STT</th>
                        <th style={S.th()}>Mã CT</th>
                        <th style={S.th()}>Số hiệu ĐM</th>
                        <th style={S.th()}>Tên hạng mục</th>
                        <th style={S.th()}>ĐVT</th>
                        <th style={S.th()}>KL</th>
                        <th style={S.th()}>Có VL/NC/Máy</th>
                        <th style={S.th("#f97316")}>Tổng (đ)</th>
                      </tr>
                    </thead>
                    <tbody>
                      {filtered.cong_tac_list.map((ct, i) => (
                        <tr key={i} style={{ background: i % 2 ? "rgba(255,255,255,.015)" : "transparent" }}>
                          <td style={S.td}>{i + 1}</td>
                          <td style={S.td}><Bdg t={ct.ma} /></td>
                          <td style={{ ...S.td, fontFamily: "monospace", color: "#c084fc" }}>{ct.so_hieu}</td>
                          <td style={{ ...S.td, maxWidth: 300, whiteSpace: "normal" }}>{ct.ten}</td>
                          <td style={{ ...S.td, textAlign: "center", color: "#8b949e" }}>{ct.don_vi}</td>
                          <td style={{ ...S.td, fontFamily: "monospace", textAlign: "right" }}>{fmtDec(ct.khoi_luong)}</td>
                          <td style={S.td}>
                            {(ct.vat_lieu_thanh_tien || 0) > 0 && <><Bdg t="VL" c="#93c5fd" bg="rgba(59,130,246,.1)" bc="rgba(59,130,246,.25)" />{" "}</>}
                            {(ct.nhan_cong_thanh_tien || 0) > 0 && <><Bdg t="NC" c="#86efac" bg="rgba(34,197,94,.1)" bc="rgba(34,197,94,.25)" />{" "}</>}
                            {(ct.xe_may_thanh_tien || 0) > 0 && <Bdg t="MÁY" c="#fdba74" bg="rgba(249,115,22,.1)" bc="rgba(249,115,22,.25)" />}
                          </td>
                          <td style={{ ...S.td, fontFamily: "monospace", textAlign: "right", color: "#f97316", fontWeight: 700 }}>{fmt(Math.round(ct.tong_thanh_tien))}</td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
                <div style={S.xbar}>
                  <button style={S.btnG} onClick={exportAllXLSX}>⬇ Xuất Tất Cả (Excel 4 sheet)</button>
                  <button style={S.btnS} onClick={reset}>🔄 Phân tích file khác</button>
                  <div style={{ marginLeft: "auto", display: "flex", alignItems: "center", gap: 10, color: "#8b949e", fontSize: 11 }}>
                    ✓ Module 1 đã hoàn thành
                    <span style={{ color: "#22c55e" }}>→</span>
                    <span style={{ color: "#22c55e", fontWeight: 700 }}>Sẵn sàng chuyển sang Module 2</span>
                  </div>
                </div>
              </div>
            )}
          </>
        )}
      </div>
      <style>{`@keyframes spin{to{transform:rotate(360deg)}}`}</style>
    </div>
  );
}
