import ExcelJS from "exceljs";
import { cellKey, parseKey, parseA1, isNumericString } from "./engine.js";

function getExcelLib() {
  const lib = ExcelJS?.Workbook ? ExcelJS : ExcelJS?.default?.Workbook ? ExcelJS.default : globalThis.ExcelJS;
  if (!lib?.Workbook) {
    throw new Error("تعذّر تحميل محرك ExcelJS.");
  }
  return lib;
}

export function hexToArgb(hex) {
  if (!hex || typeof hex !== "string") return null;
  const h = hex.trim().replace("#", "");
  if (h.length === 6) return `FF${h.toUpperCase()}`;
  if (h.length === 8) return h.toUpperCase();
  return null;
}

export function argbToHex(colorObj) {
  if (!colorObj?.argb || typeof colorObj.argb !== "string") return null;
  const a = colorObj.argb.replace("#", "");
  if (a.length === 8) return `#${a.slice(2).toLowerCase()}`;
  if (a.length === 6) return `#${a.toLowerCase()}`;
  return null;
}

function sanitizeSheetName(name, used) {
  let clean = String(name || "Sheet").replace(/[\\/*?:\[\]]/g, "_").trim().slice(0, 31) || "Sheet";
  let candidate = clean;
  let i = 2;
  while (used.has(candidate.toLowerCase())) {
    const suffix = `_${i}`;
    candidate = `${clean.slice(0, 31 - suffix.length)}${suffix}`;
    i++;
  }
  used.add(candidate.toLowerCase());
  return candidate;
}

function downloadBlob(blob, filename) {
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

export async function exportWorkbookXlsx(state, engine) {
  const Excel = getExcelLib();
  const wb = new Excel.Workbook();
  wb.creator = "JadwalPro";
  wb.created = new Date();

  const usedNames = new Set();

  for (const sh of state.sheets) {
    const wsName = sanitizeSheetName(sh.name, usedNames);
    const view = {
      rightToLeft: sh.dir === "rtl",
      showGridLines: state.showGridlines !== false,
    };
    if (sh.freeze?.rows || sh.freeze?.cols) {
      view.state = "frozen";
      view.xSplit = sh.freeze.cols || 0;
      view.ySplit = sh.freeze.rows || 0;
    }

    const opts = { views: [view] };
    if (sh.tabColor) {
      const tc = hexToArgb(sh.tabColor);
      if (tc) opts.properties = { tabColor: { argb: tc } };
    }
    const ws = wb.addWorksheet(wsName, opts);

    for (const [colIdx, widthPx] of sh.colWidths.entries()) {
      ws.getColumn(colIdx + 1).width = Math.max(4, Math.round((widthPx / 7.5) * 10) / 10);
    }
    for (const [rowIdx, heightPx] of sh.rowHeights.entries()) {
      ws.getRow(rowIdx + 1).height = Math.max(12, Math.round(heightPx * 0.75 * 10) / 10);
    }

    const touchedKeys = new Set([...sh.raw.keys(), ...sh.styles.keys()]);
    for (const k of touchedKeys) {
      const { r, c } = parseKey(k);
      const cell = ws.getCell(r + 1, c + 1);
      const raw = sh.raw.get(k);
      const st = sh.styles.get(k);

      if (raw !== undefined && raw !== "") {
        const s = String(raw);
        if (s.startsWith("=")) {
          const ev = engine.getEvaluated(sh, r, c);
          const result = !ev.isError && ev.value !== "" ? ev.value : undefined;
          cell.value = result !== undefined ? { formula: s.slice(1), result } : { formula: s.slice(1) };
        } else if (s.startsWith("'")) {
          cell.value = s.slice(1);
        } else if (st?.numFmt === "@") {
          cell.value = s;
        } else if (s.toUpperCase() === "TRUE") {
          cell.value = true;
        } else if (s.toUpperCase() === "FALSE") {
          cell.value = false;
        } else if (isNumericString(s)) {
          cell.value = Number(s);
        } else {
          cell.value = s;
        }
      }

      if (st) {
        const font = {};
        if (st.fontFamily) font.name = st.fontFamily;
        if (st.fontSize) font.size = Math.round(st.fontSize * 0.78 * 10) / 10;
        if (st.bold) font.bold = true;
        if (st.italic) font.italic = true;
        if (st.underline) font.underline = true;
        const fc = hexToArgb(st.color);
        if (fc) font.color = { argb: fc };
        if (Object.keys(font).length) cell.font = font;

        const bg = hexToArgb(st.bg);
        if (bg) {
          cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: bg } };
        }

        const alignment = { readingOrder: sh.dir === "rtl" ? "rtl" : "ltr" };
        if (st.align) alignment.horizontal = st.align;
        if (st.valign) alignment.vertical = st.valign;
        if (st.wrap) alignment.wrapText = true;
        if (st.rotation) alignment.textRotation = st.rotation;
        cell.alignment = alignment;

        if (st.borders) {
          const b = {};
          const mk = (side) => {
            if (!side) return undefined;
            const bColor = hexToArgb(side.color || "#333333") || "FF333333";
            return { style: side.style || "thin", color: { argb: bColor } };
          };
          if (st.borders.top) b.top = mk(st.borders.top);
          if (st.borders.bottom) b.bottom = mk(st.borders.bottom);
          if (st.borders.left) b.left = mk(st.borders.left);
          if (st.borders.right) b.right = mk(st.borders.right);
          if (Object.keys(b).length) cell.border = b;
        }

        if (st.numFmt && st.numFmt !== "General") {
          cell.numFmt = st.numFmt;
        }
      }
    }

    for (const m of sh.merges) {
      try {
        ws.mergeCells(m.r1 + 1, m.c1 + 1, m.r2 + 1, m.c2 + 1);
      } catch {
        /* تجاهل تعارض دمج إن وجد */
      }
    }

    for (const [k, rule] of sh.validations.entries()) {
      const { r, c } = parseKey(k);
      const cell = ws.getCell(r + 1, c + 1);
      if (rule.type === "list" && rule.values?.length) {
        const joined = rule.values.map((v) => String(v).replace(/"/g, "")).join(",");
        cell.dataValidation = {
          type: "list",
          allowBlank: true,
          formulae: [`"${joined}"`],
        };
      } else if (rule.type === "number") {
        cell.dataValidation = {
          type: "decimal",
          operator: rule.op || "between",
          allowBlank: true,
          formulae: [Number(rule.min ?? 0), Number(rule.max ?? 100)],
        };
      }
    }

    if (sh.filter?.enabled && sh.filter.row >= 0) {
      let maxC = 0;
      for (const k of sh.raw.keys()) {
        const { c } = parseKey(k);
        if (c > maxC) maxC = c;
      }
      ws.autoFilter = {
        from: { row: sh.filter.row + 1, column: 1 },
        to: { row: sh.rows, column: maxC + 1 },
      };
    }
  }

  const buffer = await wb.xlsx.writeBuffer();
  const blob = new Blob([buffer], {
    type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
  });
  const baseName = (state.docTitle || "JadwalPro").replace(/[\\/:*?"<>|]/g, "_").trim() || "JadwalPro";
  downloadBlob(blob, `${baseName}.xlsx`);
}

function formatExcelDate(d) {
  const pad = (n) => String(n).padStart(2, "0");
  return `${d.getUTCFullYear()}-${pad(d.getUTCMonth() + 1)}-${pad(d.getUTCDate())}`;
}

export async function importWorkbookXlsx(file, createEmptySheet) {
  const Excel = getExcelLib();
  const wb = new Excel.Workbook();
  const buf = await file.arrayBuffer();
  await wb.xlsx.load(buf);

  const importedSheets = [];
  wb.eachSheet((ws) => {
    const view = ws.views?.[0] || {};
    const sh = createEmptySheet(ws.name || "Sheet");
    sh.dir = view.rightToLeft === false ? "ltr" : "rtl";
    if (view.state === "frozen") {
      sh.freeze = { rows: view.ySplit || 0, cols: view.xSplit || 0 };
    }
    const tabHex = argbToHex(ws.properties?.tabColor);
    if (tabHex) sh.tabColor = tabHex;

    let maxR = 119;
    let maxC = 25;

    ws.columns?.forEach((col, i) => {
      if (col?.width) {
        sh.colWidths.set(i, Math.max(48, Math.round(col.width * 7.5)));
      }
    });

    ws.eachRow({ includeEmpty: false }, (row, rowNumber) => {
      const r = rowNumber - 1;
      if (r > maxR) maxR = r;
      if (row.height) {
        sh.rowHeights.set(r, Math.max(20, Math.round(row.height / 0.75)));
      }

      row.eachCell({ includeEmpty: false }, (cell, colNumber) => {
        const c = colNumber - 1;
        if (c > maxC) maxC = c;
        const k = cellKey(r, c);

        const v = cell.value;
        if (v !== null && v !== undefined) {
          if (v instanceof Date) {
            sh.raw.set(k, formatExcelDate(v));
          } else if (typeof v === "object") {
            if (v.formula) {
              sh.raw.set(k, `=${v.formula}`);
            } else if (v.sharedFormula) {
              sh.raw.set(k, v.result !== undefined && v.result !== null ? String(v.result) : "");
            } else if (Array.isArray(v.richText)) {
              sh.raw.set(k, v.richText.map((t) => t.text || "").join(""));
            } else if ("hyperlink" in v) {
              sh.raw.set(k, String(v.text ?? v.hyperlink ?? ""));
            } else if ("error" in v) {
              sh.raw.set(k, String(v.error));
            } else if ("result" in v && v.result !== undefined) {
              sh.raw.set(k, String(v.result));
            }
          } else {
            sh.raw.set(k, String(v));
          }
        }

        const st = {};
        if (cell.font) {
          if (cell.font.name) st.fontFamily = cell.font.name;
          if (cell.font.size) st.fontSize = Math.round(cell.font.size / 0.78);
          if (cell.font.bold) st.bold = true;
          if (cell.font.italic) st.italic = true;
          if (cell.font.underline) st.underline = true;
          const fc = argbToHex(cell.font.color);
          if (fc) st.color = fc;
        }
        if (cell.fill?.type === "pattern" && cell.fill.pattern === "solid") {
          const bg = argbToHex(cell.fill.fgColor);
          if (bg && bg !== "#ffffff") st.bg = bg;
        }
        if (cell.alignment) {
          if (cell.alignment.horizontal) st.align = cell.alignment.horizontal;
          if (cell.alignment.vertical) st.valign = cell.alignment.vertical;
          if (cell.alignment.wrapText) st.wrap = true;
          if (typeof cell.alignment.textRotation === "number") st.rotation = cell.alignment.textRotation;
        }
        if (cell.border) {
          const borders = {};
          for (const side of ["top", "bottom", "left", "right"]) {
            const sObj = cell.border[side];
            if (sObj?.style) {
              borders[side] = { style: sObj.style, color: argbToHex(sObj.color) || "#333333" };
            }
          }
          if (Object.keys(borders).length) st.borders = borders;
        }
        if (cell.numFmt && cell.numFmt !== "General") {
          st.numFmt = cell.numFmt;
        }
        if (Object.keys(st).length) sh.styles.set(k, st);
      });
    });

    for (const ref of ws.model?.merges || []) {
      const [aStr, bStr] = ref.split(":");
      const a = parseA1(aStr);
      const b = parseA1(bStr);
      if (a && b) {
        sh.merges.push({
          r1: Math.min(a.r, b.r),
          r2: Math.max(a.r, b.r),
          c1: Math.min(a.c, b.c),
          c2: Math.max(a.c, b.c),
        });
      }
    }

    const dvModel = ws.dataValidations?.model || {};
    for (const [addr, dv] of Object.entries(dvModel)) {
      if (!dv) continue;
      let rule = null;
      if (dv.type === "list" && dv.formulae?.[0]) {
        const rawList = String(dv.formulae[0]).replace(/^"|"$/g, "");
        if (rawList) rule = { type: "list", values: rawList.split(",").map((s) => s.trim()) };
      } else if (dv.type === "decimal" || dv.type === "whole") {
        rule = { type: "number", op: dv.operator || "between", min: Number(dv.formulae?.[0] ?? 0), max: Number(dv.formulae?.[1] ?? 100) };
      }
      if (!rule) continue;

      if (addr.includes(":")) {
        const [aStr, bStr] = addr.split(":");
        const a = parseA1(aStr);
        const b = parseA1(bStr);
        if (a && b) {
          for (let r = Math.min(a.r, b.r); r <= Math.max(a.r, b.r); r++) {
            for (let c = Math.min(a.c, b.c); c <= Math.max(a.c, b.c); c++) {
              sh.validations.set(cellKey(r, c), rule);
            }
          }
        }
      } else {
        const p = parseA1(addr);
        if (p) sh.validations.set(cellKey(p.r, p.c), rule);
      }
    }

    sh.rows = Math.min(Math.max(maxR + 20, 120), 2000);
    sh.cols = Math.min(Math.max(maxC + 6, 26), 100);
    importedSheets.push(sh);
  });

  if (!importedSheets.length) {
    importedSheets.push(createEmptySheet("ورقة 1"));
  }
  return importedSheets;
}

function escapeCsvCell(val) {
  const s = String(val ?? "");
  if (/[",\r\n]/.test(s)) return `"${s.replace(/"/g, '""')}"`;
  return s;
}

export function exportSheetCsv(sheet, engine, docTitle) {
  let maxR = 0;
  let maxC = 0;
  for (const k of sheet.raw.keys()) {
    const { r, c } = parseKey(k);
    if (r > maxR) maxR = r;
    if (c > maxC) maxC = c;
  }
  const lines = [];
  for (let r = 0; r <= maxR; r++) {
    const cols = [];
    for (let c = 0; c <= maxC; c++) {
      const disp = engine.getDisplay(sheet, r, c);
      cols.push(escapeCsvCell(disp.display ?? ""));
    }
    lines.push(cols.join(","));
  }
  const blob = new Blob(["\uFEFF" + lines.join("\r\n")], { type: "text/csv;charset=utf-8;" });
  const name = `${(docTitle || "JadwalPro").replace(/[\\/:*?"<>|]/g, "_")}_${sheet.name}.csv`;
  downloadBlob(blob, name);
}

export function parseCsvText(text) {
  const clean = text.replace(/^\uFEFF/, "");
  const rows = [];
  let row = [];
  let field = "";
  let inQuotes = false;

  for (let i = 0; i < clean.length; i++) {
    const ch = clean[i];
    const next = clean[i + 1];
    if (inQuotes) {
      if (ch === '"' && next === '"') {
        field += '"';
        i++;
      } else if (ch === '"') {
        inQuotes = false;
      } else {
        field += ch;
      }
    } else {
      if (ch === '"') {
        inQuotes = true;
      } else if (ch === ",") {
        row.push(field);
        field = "";
      } else if (ch === "\r" && next === "\n") {
        row.push(field);
        rows.push(row);
        row = [];
        field = "";
        i++;
      } else if (ch === "\n") {
        row.push(field);
        rows.push(row);
        row = [];
        field = "";
      } else {
        field += ch;
      }
    }
  }
  if (field !== "" || row.length > 0) {
    row.push(field);
    rows.push(row);
  }
  return rows;
}

function escapeHtml(s) {
  return String(s ?? "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

export function printSheetWithOptions(sheet, engine, opts = {}) {
  const orientation = opts.orientation === "portrait" ? "portrait" : "landscape";
  const repeatHeader = opts.repeatHeader !== false;
  const showBorders = opts.gridlines !== false;
  const title = opts.title || sheet.name;

  let maxR = -1;
  let maxC = -1;
  for (const [k, v] of sheet.raw.entries()) {
    if (v === "" || v === undefined) continue;
    const { r, c } = parseKey(k);
    if (r > maxR) maxR = r;
    if (c > maxC) maxC = c;
  }
  for (const m of sheet.merges) {
    if (m.r2 > maxR) maxR = m.r2;
    if (m.c2 > maxC) maxC = m.c2;
  }

  if (maxR < 0 || maxC < 0) {
    throw new Error("الشيت فارغ — لا توجد بيانات للطباعة.");
  }

  const mergeHead = new Map();
  const skip = new Set();
  for (const m of sheet.merges) {
    mergeHead.set(cellKey(m.r1, m.c1), m);
    for (let r = m.r1; r <= m.r2; r++) {
      for (let c = m.c1; c <= m.c2; c++) {
        if (r !== m.r1 || c !== m.c1) skip.add(cellKey(r, c));
      }
    }
  }

  const renderRow = (r, isHeader) => {
    let html = "<tr>";
    for (let c = 0; c <= maxC; c++) {
      const k = cellKey(r, c);
      if (skip.has(k)) continue;
      const m = mergeHead.get(k);
      const attrs = [];
      if (m) {
        if (m.r2 > m.r1) attrs.push(`rowspan="${m.r2 - m.r1 + 1}"`);
        if (m.c2 > m.c1) attrs.push(`colspan="${m.c2 - m.c1 + 1}"`);
      }
      const st = sheet.styles.get(k) || {};
      const css = [];
      if (st.bold || isHeader) css.push("font-weight:700");
      if (st.italic) css.push("font-style:italic");
      if (st.underline) css.push("text-decoration:underline");
      if (st.color) css.push(`color:${st.color}`);
      if (st.bg) css.push(`background:${st.bg}`);
      if (st.align) css.push(`text-align:${st.align}`);
      if (st.fontSize) css.push(`font-size:${Math.max(9, st.fontSize - 1)}px`);
      if (st.wrap) css.push("white-space:pre-wrap");
      const val = engine.getDisplay(sheet, r, c).display ?? "";
      const tag = isHeader ? "th" : "td";
      html += `<${tag} ${attrs.join(" ")} style="${css.join(";")}">${escapeHtml(val)}</${tag}>`;
    }
    html += "</tr>";
    return html;
  };

  let theadHtml = "";
  let tbodyHtml = "";
  for (let r = 0; r <= maxR; r++) {
    if (sheet.hiddenRows?.has(r)) continue;
    if (r === 0 && repeatHeader) theadHtml = `<thead>${renderRow(r, true)}</thead>`;
    else tbodyHtml += renderRow(r, false);
  }

  const iframe = document.createElement("iframe");
  iframe.style.cssText = "position:fixed;right:0;bottom:0;width:0;height:0;border:0;";
  document.body.appendChild(iframe);

  const doc = iframe.contentDocument || iframe.contentWindow.document;
  doc.open();
  doc.write(`<!doctype html>
<html lang="ar" dir="${sheet.dir}">
<head>
<meta charset="UTF-8" />
<title>${escapeHtml(title)}</title>
<style>
  @page { size: ${orientation}; margin: 10mm; }
  body { font-family: "Segoe UI", Tahoma, sans-serif; color: #111; margin: 0; }
  h2 { font-size: 14px; margin: 0 0 8px; }
  table { border-collapse: collapse; width: 100%; font-size: 11px; }
  th, td { border: ${showBorders ? "1px solid #888" : "none"}; padding: 4px 6px; vertical-align: middle; }
  thead th { background: #e6f4ee; }
</style>
</head>
<body>
  <h2>${escapeHtml(title)}</h2>
  <table>${theadHtml}<tbody>${tbodyHtml}</tbody></table>
</body>
</html>`);
  doc.close();

  setTimeout(() => {
    iframe.contentWindow.focus();
    iframe.contentWindow.print();
    setTimeout(() => iframe.remove(), 2000);
  }, 250);
}
