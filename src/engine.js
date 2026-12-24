import { HyperFormula } from "hyperformula";

export function colToIndex(letters) {
  let idx = 0;
  const up = String(letters).toUpperCase();
  for (let i = 0; i < up.length; i++) {
    idx = idx * 26 + (up.charCodeAt(i) - 64);
  }
  return idx - 1;
}

export function indexToCol(index) {
  let s = "";
  let n = index + 1;
  while (n > 0) {
    const r = (n - 1) % 26;
    s = String.fromCharCode(65 + r) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

export function cellKey(r, c) {
  return `${r},${c}`;
}

export function parseKey(key) {
  const [r, c] = String(key).split(",").map(Number);
  return { r, c };
}

export function a1Ref(r, c) {
  return `${indexToCol(c)}${r + 1}`;
}

export function parseA1(ref) {
  if (!ref) return null;
  const m = String(ref).trim().replace(/\$/g, "").match(/^([A-Za-z]{1,3})(\d{1,7})$/);
  if (!m) return null;
  const c = colToIndex(m[1]);
  const r = parseInt(m[2], 10) - 1;
  if (r < 0 || c < 0 || c > 16383) return null;
  return { r, c };
}

export function isNumericString(val) {
  if (typeof val !== "string") return typeof val === "number" && Number.isFinite(val);
  const s = val.trim();
  if (s === "") return false;
  if (/^0\d+$/.test(s)) return false;
  return /^-?\d+(\.\d+)?([eE][+-]?\d+)?$/.test(s);
}

export function normalizeArabic(str) {
  return String(str ?? "")
    .toLowerCase()
    .replace(/[\u064B-\u065F\u0670]/g, "")
    .replace(/[أإآٱ]/g, "ا")
    .replace(/ة/g, "ه")
    .replace(/[ىئ]/g, "ي")
    .replace(/ؤ/g, "و")
    .replace(/\s+/g, " ")
    .trim();
}

export function shiftFormulaRefs(formula, dr, dc) {
  if (typeof formula !== "string" || !formula.startsWith("=")) return formula;
  const re = /("(?:""|[^"])*")|((?:'(?:''|[^'])*'!|[A-Za-z0-9_\u0600-\u06FF]+!)?(\$?)([A-Za-z]{1,3})(\$?)(\d{1,7})(?![A-Za-z0-9_(]))/g;
  return formula.replace(re, (match, quoted, refToken, absCol, colLetters, absRow, rowStr, offset, whole) => {
    if (quoted) return quoted;
    const prefixEnd = refToken.lastIndexOf("!") + 1;
    const prefix = prefixEnd > 0 ? refToken.slice(0, prefixEnd) : "";
    if (!prefix && offset > 0 && /[A-Za-z0-9_]/.test(whole[offset - 1])) {
      return match;
    }
    const c = colToIndex(colLetters);
    if (c < 0 || c > 16383) return match;
    const r = parseInt(rowStr, 10) - 1;
    if (r < 0) return match;

    const nc = absCol ? c : c + dc;
    const nr = absRow ? r : r + dr;
    if (nc < 0 || nr < 0 || nc > 16383) return "#REF!";
    return `${prefix}${absCol}${indexToCol(nc)}${absRow}${nr + 1}`;
  });
}

export function extractFormulaRefs(formula) {
  if (typeof formula !== "string" || !formula.startsWith("=")) return [];
  const results = [];
  const re = /("(?:""|[^"])*")|((?:'(?:''|[^'])*'!|[A-Za-z0-9_\u0600-\u06FF]+!)?\$?[A-Za-z]{1,3}\$?\d{1,7}(?::\$?[A-Za-z]{1,3}\$?\d{1,7})?)/g;
  let m;
  while ((m = re.exec(formula)) !== null) {
    if (m[1] || !m[2]) continue;
    const token = m[2];
    const bang = token.lastIndexOf("!");
    if (bang !== -1) continue;
    if (m.index > 0 && /[A-Za-z0-9_]/.test(formula[m.index - 1])) continue;
    const nextChar = formula[m.index + token.length];
    if (nextChar === "(") continue;

    if (token.includes(":")) {
      const [aStr, bStr] = token.split(":");
      const a = parseA1(aStr);
      const b = parseA1(bStr);
      if (a && b) {
        results.push({
          r1: Math.min(a.r, b.r),
          r2: Math.max(a.r, b.r),
          c1: Math.min(a.c, b.c),
          c2: Math.max(a.c, b.c),
        });
      }
    } else {
      const a = parseA1(token);
      if (a) results.push({ r1: a.r, r2: a.r, c1: a.c, c2: a.c });
    }
  }
  return results;
}

export const FUNCTION_CATALOG = [
  { name: "SUM", syntax: "SUM(A1:A10)", desc: "مجموع الأرقام" },
  { name: "AVERAGE", syntax: "AVERAGE(A1:A10)", desc: "المتوسط الحسابي" },
  { name: "COUNT", syntax: "COUNT(A1:A10)", desc: "عدد الخلايا الرقمية" },
  { name: "COUNTA", syntax: "COUNTA(A1:A10)", desc: "عدد الخلايا غير الفارغة" },
  { name: "COUNTBLANK", syntax: "COUNTBLANK(A1:A10)", desc: "عدد الخلايا الفارغة" },
  { name: "MIN", syntax: "MIN(A1:A10)", desc: "أقل قيمة" },
  { name: "MAX", syntax: "MAX(A1:A10)", desc: "أعلى قيمة" },
  { name: "MEDIAN", syntax: "MEDIAN(A1:A10)", desc: "الوسيط" },
  { name: "ROUND", syntax: "ROUND(A1, 2)", desc: "تقريب الرقم" },
  { name: "ROUNDUP", syntax: "ROUNDUP(A1, 0)", desc: "تقريب لأعلى" },
  { name: "ROUNDDOWN", syntax: "ROUNDDOWN(A1, 0)", desc: "تقريب لأسفل" },
  { name: "INT", syntax: "INT(A1)", desc: "الجزء الصحيح" },
  { name: "ABS", syntax: "ABS(A1)", desc: "القيمة المطلقة" },
  { name: "MOD", syntax: "MOD(A1, 2)", desc: "باقي القسمة" },
  { name: "IF", syntax: 'IF(A1>=50, "ناجح", "راسب")', desc: "شرط منطقي" },
  { name: "IFS", syntax: 'IFS(A1>=90,"ممتاز", A1>=75,"جيد جداً", TRUE,"مقبول")', desc: "شروط متعددة" },
  { name: "AND", syntax: "AND(A1>0, B1>0)", desc: "تحقق كل الشروط" },
  { name: "OR", syntax: "OR(A1>0, B1>0)", desc: "تحقق أي شرط" },
  { name: "NOT", syntax: "NOT(A1=0)", desc: "عكس الشرط" },
  { name: "IFERROR", syntax: "IFERROR(A1/B1, 0)", desc: "قيمة بديلة عند الخطأ" },
  { name: "IFNA", syntax: "IFNA(VLOOKUP(...), \"غير موجود\")", desc: "بديل خطأ #N/A" },
  { name: "SUMIF", syntax: 'SUMIF(A1:A20, "نقدي", B1:B20)', desc: "مجموع بشرط" },
  { name: "SUMIFS", syntax: "SUMIFS(C1:C20, A1:A20, \"x\", B1:B20, \">10\")", desc: "مجموع بعدة شروط" },
  { name: "COUNTIF", syntax: 'COUNTIF(A1:A20, "غ")', desc: "عدد بشرط" },
  { name: "COUNTIFS", syntax: "COUNTIFS(A1:A20, \"x\", B1:B20, \">0\")", desc: "عدد بعدة شروط" },
  { name: "AVERAGEIF", syntax: 'AVERAGEIF(A1:A20, "قسم1", B1:B20)', desc: "متوسط بشرط" },
  { name: "AVERAGEIFS", syntax: "AVERAGEIFS(C1:C20, A1:A20, \"x\", B1:B20, \">0\")", desc: "متوسط بعدة شروط" },
  { name: "VLOOKUP", syntax: "VLOOKUP(A2, D1:F20, 2, FALSE)", desc: "بحث رأسي" },
  { name: "HLOOKUP", syntax: "HLOOKUP(A2, A1:F5, 2, FALSE)", desc: "بحث أفقي" },
  { name: "INDEX", syntax: "INDEX(A1:C10, 2, 3)", desc: "قيمة حسب صف وعمود" },
  { name: "MATCH", syntax: "MATCH(A1, D1:D20, 0)", desc: "ترتيب عنصر في نطاق" },
  { name: "LEFT", syntax: "LEFT(A1, 3)", desc: "أول حروف من اليسار" },
  { name: "RIGHT", syntax: "RIGHT(A1, 3)", desc: "آخر حروف من اليمين" },
  { name: "MID", syntax: "MID(A1, 2, 4)", desc: "جزء من النص" },
  { name: "LEN", syntax: "LEN(A1)", desc: "طول النص" },
  { name: "TRIM", syntax: "TRIM(A1)", desc: "إزالة المسافات الزائدة" },
  { name: "CONCATENATE", syntax: 'CONCATENATE(A1, " ", B1)', desc: "دمج النصوص" },
  { name: "UPPER", syntax: "UPPER(A1)", desc: "حروف كبيرة" },
  { name: "LOWER", syntax: "LOWER(A1)", desc: "حروف صغيرة" },
  { name: "SUBSTITUTE", syntax: 'SUBSTITUTE(A1, "قديم", "جديد")', desc: "استبدال نص" },
  { name: "FIND", syntax: 'FIND("ب", A1)', desc: "موقع حرف في نص" },
  { name: "TEXT", syntax: 'TEXT(A1, "0.00")', desc: "تنسيق رقم كنص" },
  { name: "TODAY", syntax: "TODAY()", desc: "تاريخ اليوم" },
  { name: "NOW", syntax: "NOW()", desc: "التاريخ والوقت الحالي" },
  { name: "DATE", syntax: "DATE(2026, 12, 24)", desc: "إنشاء تاريخ" },
  { name: "YEAR", syntax: "YEAR(A1)", desc: "السنة من تاريخ" },
  { name: "MONTH", syntax: "MONTH(A1)", desc: "الشهر من تاريخ" },
  { name: "DAY", syntax: "DAY(A1)", desc: "اليوم من تاريخ" },
  { name: "NETWORKDAYS", syntax: "NETWORKDAYS(A1, B1)", desc: "أيام العمل بين تاريخين" },
];

export function formatNumberValue(val, fmt) {
  if (val === null || val === undefined || val === "") return "";
  if (typeof val !== "number" || !Number.isFinite(val)) return String(val);
  if (!fmt || fmt === "General" || fmt === "@") {
    return String(Math.round(val * 1e10) / 1e10);
  }
  if (fmt === "0%") return `${Math.round(val * 100)}%`;
  if (fmt === "0.0%") return `${(val * 100).toFixed(1)}%`;
  if (fmt === "0") return String(Math.round(val));
  if (fmt === "0.00") return val.toFixed(2);
  if (fmt === "#,##0") return Math.round(val).toLocaleString("en-US");
  if (fmt === "#,##0.00") {
    return val.toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 });
  }
  if (fmt.includes("ج.م")) {
    return `${val.toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 })} ج.م`;
  }
  if (fmt.startsWith("$")) {
    return `$${val.toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 })}`;
  }
  const decMatch = fmt.match(/0\.(0+)/);
  if (decMatch) {
    const d = decMatch[1].length;
    const useComma = fmt.includes(",");
    return useComma
      ? val.toLocaleString("en-US", { minimumFractionDigits: d, maximumFractionDigits: d })
      : val.toFixed(d);
  }
  return String(Math.round(val * 1e10) / 1e10);
}

export class SpreadsheetEngine {
  constructor() {
    this.hf = HyperFormula.buildEmpty({
      licenseKey: "gpl-v3",
      smartRounding: true,
    });
  }

  getAllRegisteredFunctions() {
    try {
      return HyperFormula.getRegisteredFunctionNames("enGB");
    } catch {
      return FUNCTION_CATALOG.map((f) => f.name);
    }
  }

  toHfValue(raw, numFmt) {
    if (raw === null || raw === undefined || raw === "") return null;
    const s = String(raw);
    if (s.startsWith("=")) return s;
    if (s.startsWith("'")) return s;
    if (numFmt === "@") return s;
    if (s.toUpperCase() === "TRUE") return true;
    if (s.toUpperCase() === "FALSE") return false;
    if (isNumericString(s)) return Number(s.trim());
    return s;
  }

  syncAllSheets(sheets) {
    this.hf = HyperFormula.buildEmpty({
      licenseKey: "gpl-v3",
      smartRounding: true,
    });
    for (const sh of sheets) {
      if (!this.hf.doesSheetExist(sh.name)) {
        this.hf.addSheet(sh.name);
      }
      const sid = this.hf.getSheetId(sh.name);
      if (sid === undefined) continue;
      for (const [k, raw] of sh.raw.entries()) {
        if (raw === "" || raw === null || raw === undefined) continue;
        const { r, c } = parseKey(k);
        const st = sh.styles.get(k);
        const val = this.toHfValue(raw, st?.numFmt);
        this.hf.setCellContents({ sheet: sid, row: r, col: c }, [[val]]);
      }
    }
  }

  addSheet(name) {
    if (!this.hf.doesSheetExist(name)) {
      this.hf.addSheet(name);
    }
  }

  removeSheet(name) {
    const sid = this.hf.getSheetId(name);
    if (sid !== undefined) this.hf.removeSheet(sid);
  }

  renameSheet(oldName, newName) {
    const sid = this.hf.getSheetId(oldName);
    if (sid !== undefined) this.hf.renameSheet(sid, newName);
  }

  setCell(sheet, r, c, rawVal) {
    const sid = this.hf.getSheetId(sheet.name);
    if (sid === undefined) return;
    const k = cellKey(r, c);
    const st = sheet.styles.get(k);
    const hfVal = this.toHfValue(rawVal, st?.numFmt);
    this.hf.setCellContents({ sheet: sid, row: r, col: c }, [[hfVal]]);
  }

  getEvaluated(sheet, r, c) {
    const k = cellKey(r, c);
    const raw = sheet.raw.get(k);
    if (raw === undefined || raw === "") {
      return { value: "", raw: "", isError: false };
    }
    if (typeof raw === "string" && raw.startsWith("'")) {
      return { value: raw.slice(1), raw, isError: false };
    }
    const sid = this.hf.getSheetId(sheet.name);
    if (sid === undefined) return { value: raw, raw, isError: false };

    try {
      const val = this.hf.getCellValue({ sheet: sid, row: r, col: c });
      if (val === null || val === undefined) {
        return { value: "", raw, isError: false };
      }
      if (typeof val === "object" && "value" in val && "type" in val) {
        return { value: String(val.value), raw, isError: true };
      }
      return { value: val, raw, isError: false };
    } catch {
      return { value: "#ERROR!", raw, isError: true };
    }
  }

  getDisplay(sheet, r, c) {
    const res = this.getEvaluated(sheet, r, c);
    if (res.isError) return res;
    const st = sheet.styles.get(cellKey(r, c));
    const display =
      typeof res.value === "number"
        ? formatNumberValue(res.value, st?.numFmt)
        : String(res.value ?? "");
    return { ...res, display };
  }
}
