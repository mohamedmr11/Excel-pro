import { Chart, registerables } from "chart.js";
import {
  cellKey,
  parseKey,
  a1Ref,
  indexToCol,
  isNumericString,
  normalizeArabic,
  shiftFormulaRefs,
  FUNCTION_CATALOG,
} from "./engine.js";
import { printSheetWithOptions } from "./io.js";

Chart.register(...registerables);

const CHART_COLORS = [
  "#107c55",
  "#2563eb",
  "#d97706",
  "#dc2626",
  "#7c3aed",
  "#0891b2",
  "#65a30d",
  "#db2777",
];

function escHtml(s) {
  return String(s ?? "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function toFiniteNum(val) {
  if (typeof val === "number") return Number.isFinite(val) ? val : null;
  if (val === null || val === undefined || val === "") return null;
  const s = String(val).trim().replace(/,/g, "");
  if (s === "") return null;
  const n = Number(s);
  return Number.isFinite(n) ? n : null;
}

function hexToRgb(hex) {
  const h = String(hex || "#107c55").replace("#", "");
  if (h.length !== 6) return { r: 16, g: 124, b: 85 };
  return {
    r: parseInt(h.slice(0, 2), 16),
    g: parseInt(h.slice(2, 4), 16),
    b: parseInt(h.slice(4, 6), 16),
  };
}

function lerpColor(c1, c2, t) {
  const p = Math.max(0, Math.min(1, t));
  const a = hexToRgb(c1);
  const b = hexToRgb(c2);
  const r = Math.round(a.r + (b.r - a.r) * p);
  const g = Math.round(a.g + (b.g - a.g) * p);
  const bl = Math.round(a.b + (b.b - a.b) * p);
  return `rgb(${r}, ${g}, ${bl})`;
}

/* ==================== Conditional Formatting ==================== */

export function buildCondCache(sheet, engine) {
  const caches = [];
  for (const rule of sheet.condRules || []) {
    const info = { min: Infinity, max: -Infinity, counts: new Map() };
    if (rule.type === "duplicate" || rule.type === "colorScale" || rule.type === "dataBar") {
      for (let r = rule.r1; r <= rule.r2; r++) {
        for (let c = rule.c1; c <= rule.c2; c++) {
          const ev = engine.getEvaluated(sheet, r, c);
          if (ev.isError || ev.value === "" || ev.value === null || ev.value === undefined) continue;
          if (rule.type === "duplicate") {
            const norm = normalizeArabic(ev.value);
            info.counts.set(norm, (info.counts.get(norm) || 0) + 1);
          } else {
            const n = toFiniteNum(ev.value);
            if (n !== null) {
              if (n < info.min) info.min = n;
              if (n > info.max) info.max = n;
            }
          }
        }
      }
    }
    caches.push(info);
  }
  return caches;
}

export function evaluateCondFormat(sheet, r, c, value, condCache) {
  const rules = sheet.condRules;
  if (!rules || !rules.length) return null;

  let result = null;
  for (let i = 0; i < rules.length; i++) {
    const rule = rules[i];
    if (r < rule.r1 || r > rule.r2 || c < rule.c1 || c > rule.c2) continue;
    if (value === "" || value === null || value === undefined) continue;

    const info = condCache?.[i];
    const num = toFiniteNum(value);
    let matched = false;

    if (rule.type === "gt" && num !== null) matched = num > Number(rule.val1);
    else if (rule.type === "lt" && num !== null) matched = num < Number(rule.val1);
    else if (rule.type === "eq") {
      const target = toFiniteNum(rule.val1);
      matched = target !== null && num !== null ? num === target : normalizeArabic(value) === normalizeArabic(rule.val1);
    } else if (rule.type === "neq") {
      const target = toFiniteNum(rule.val1);
      matched = target !== null && num !== null ? num !== target : normalizeArabic(value) !== normalizeArabic(rule.val1);
    } else if (rule.type === "between" && num !== null) {
      const lo = Math.min(Number(rule.val1), Number(rule.val2));
      const hi = Math.max(Number(rule.val1), Number(rule.val2));
      matched = num >= lo && num <= hi;
    } else if (rule.type === "contains") {
      matched = normalizeArabic(value).includes(normalizeArabic(rule.val1));
    } else if (rule.type === "duplicate" && info) {
      matched = (info.counts.get(normalizeArabic(value)) || 0) > 1;
    } else if (rule.type === "colorScale" && info && num !== null && Number.isFinite(info.min) && info.max >= info.min) {
      const span = info.max - info.min || 1;
      const t = (num - info.min) / span;
      result = result || {};
      result.bg = t < 0.5 ? lerpColor("#fecaca", "#fef08a", t * 2) : lerpColor("#fef08a", "#bbf7d0", (t - 0.5) * 2);
      result.color = "#1c2128";
      continue;
    } else if (rule.type === "dataBar" && info && num !== null && Number.isFinite(info.min) && info.max > 0) {
      const base = Math.min(0, info.min);
      const pct = Math.max(2, Math.min(100, ((num - base) / (info.max - base || 1)) * 100));
      result = result || {};
      result.dataBar = { pct, color: rule.bg || "rgba(16, 124, 85, 0.24)" };
      continue;
    }

    if (matched) {
      result = result || {};
      if (rule.bg) result.bg = rule.bg;
      if (rule.color) result.color = rule.color;
      if (rule.bold) result.bold = true;
    }
  }
  return result;
}

const COND_LABELS = {
  gt: "أكبر من",
  lt: "أقل من",
  eq: "يساوي",
  neq: "لا يساوي",
  between: "بين قيمتين",
  contains: "يحتوي على نص",
  duplicate: "قيم مكررة",
  colorScale: "تدرج لوني (أحمر←أخضر)",
  dataBar: "أشرطة بيانات",
};

export function openCondFormatModal(ctx) {
  const sheet = ctx.getActiveSheet();
  const b = ctx.getRangeBounds();
  const rangeStr = `${a1Ref(b.r1, b.c1)}:${a1Ref(b.r2, b.c2)}`;

  const existingHtml = (sheet.condRules || [])
    .map(
      (r, idx) => `
      <div class="field-row" style="justify-content:space-between;border:1px solid var(--border);border-radius:6px;padding:6px 8px;">
        <span style="font-size:12px;">
          <b>${a1Ref(r.r1, r.c1)}:${a1Ref(r.r2, r.c2)}</b> — ${COND_LABELS[r.type] || r.type}
          ${r.val1 !== undefined && r.val1 !== "" ? `(${escHtml(r.val1)}${r.val2 !== undefined && r.val2 !== "" ? ` : ${escHtml(r.val2)}` : ""})` : ""}
        </span>
        <button class="btn btn-sm" data-del-rule="${idx}" type="button">حذف</button>
      </div>`
    )
    .join("");

  const body = `
    <div style="font-size:12px;color:var(--muted);">النطاق المحدد حالياً: <b>${rangeStr}</b></div>
    <label class="field">
      <span>نوع القاعدة</span>
      <select id="cf-type">
        <option value="gt">أكبر من</option>
        <option value="lt">أقل من</option>
        <option value="eq">يساوي</option>
        <option value="neq">لا يساوي</option>
        <option value="between">بين قيمتين</option>
        <option value="contains">يحتوي على نص (بحث عربي ذكي)</option>
        <option value="duplicate">تمييز القيم المكررة</option>
        <option value="colorScale">تدرج لوني تلقائي</option>
        <option value="dataBar">أشرطة بيانات داخل الخلية</option>
      </select>
    </label>
    <div class="field-row" id="cf-vals-row">
      <label class="field" style="flex:1;">
        <span>القيمة</span>
        <input id="cf-v1" type="text" placeholder="مثال: 50 أو غ" />
      </label>
      <label class="field hidden" id="cf-v2-wrap" style="flex:1;">
        <span>إلى</span>
        <input id="cf-v2" type="text" placeholder="مثال: 100" />
      </label>
    </div>
    <div class="field-row" id="cf-colors-row">
      <label class="field" style="flex:1;">
        <span>لون الخلفية / الشريط</span>
        <input id="cf-bg" type="color" value="#fff3a1" style="height:32px;padding:2px;" />
      </label>
      <label class="field" style="flex:1;">
        <span>لون النص</span>
        <input id="cf-fg" type="color" value="#1c2128" style="height:32px;padding:2px;" />
      </label>
      <label style="display:flex;align-items:center;gap:6px;margin-top:16px;font-size:12.5px;">
        <input id="cf-bold" type="checkbox" checked /> خط عريض
      </label>
    </div>
    ${
      existingHtml
        ? `<div style="border-top:1px solid var(--border);padding-top:8px;display:flex;flex-direction:column;gap:6px;">
             <div style="font-size:12px;font-weight:600;">القواعد الحالية في الشيت:</div>
             ${existingHtml}
           </div>`
        : ""
    }
  `;

  ctx.openModal({
    title: "التنسيق الشرطي",
    bodyHtml: body,
    buttons: [
      { label: "إلغاء", onClick: () => ctx.closeModal() },
      {
        label: "إضافة القاعدة",
        primary: true,
        onClick: (root) => {
          const type = root.querySelector("#cf-type").value;
          const val1 = root.querySelector("#cf-v1").value.trim();
          const val2 = root.querySelector("#cf-v2").value.trim();
          if (["gt", "lt", "eq", "neq", "contains"].includes(type) && val1 === "") {
            ctx.toast("اكتب القيمة المطلوبة للشرط أولاً.", true);
            return;
          }
          if (type === "between" && (val1 === "" || val2 === "")) {
            ctx.toast("اكتب الحدين الأدنى والأعلى.", true);
            return;
          }
          ctx.pushUndo();
          sheet.condRules = sheet.condRules || [];
          const rule = {
            r1: b.r1,
            r2: b.r2,
            c1: b.c1,
            c2: b.c2,
            type,
            val1,
            val2,
            bg: type === "dataBar" ? `${root.querySelector("#cf-bg").value}55` : root.querySelector("#cf-bg").value,
            color: root.querySelector("#cf-fg").value,
            bold: root.querySelector("#cf-bold").checked,
          };
          sheet.condRules.push(rule);
          ctx.renderValues();
          ctx.scheduleAutosave();
          ctx.closeModal();
          ctx.toast("تمت إضافة قاعدة التنسيق الشرطي.");
        },
      },
    ],
    onMount: (root) => {
      const typeSel = root.querySelector("#cf-type");
      const valsRow = root.querySelector("#cf-vals-row");
      const v2Wrap = root.querySelector("#cf-v2-wrap");
      const colorsRow = root.querySelector("#cf-colors-row");
      const syncUi = () => {
        const t = typeSel.value;
        valsRow.classList.toggle("hidden", ["duplicate", "colorScale", "dataBar"].includes(t));
        v2Wrap.classList.toggle("hidden", t !== "between");
        colorsRow.classList.toggle("hidden", t === "colorScale");
      };
      typeSel.addEventListener("change", syncUi);
      syncUi();

      root.querySelectorAll("[data-del-rule]").forEach((btn) => {
        btn.addEventListener("click", () => {
          ctx.pushUndo();
          const idx = Number(btn.dataset.delRule);
          sheet.condRules.splice(idx, 1);
          ctx.renderValues();
          ctx.scheduleAutosave();
          openCondFormatModal(ctx);
        });
      });
    },
  });
}

/* ==================== Data Validation ==================== */

export function openValidationModal(ctx) {
  const sheet = ctx.getActiveSheet();
  const b = ctx.getRangeBounds();
  const rangeStr = `${a1Ref(b.r1, b.c1)}:${a1Ref(b.r2, b.c2)}`;
  const existing = sheet.validations.get(cellKey(b.r1, b.c1));

  const body = `
    <div style="font-size:12px;color:var(--muted);">النطاق المحدد: <b>${rangeStr}</b></div>
    <label class="field">
      <span>نوع التحقق</span>
      <select id="dv-type">
        <option value="list" ${existing?.type === "list" ? "selected" : ""}>قائمة منسدلة (Dropdown)</option>
        <option value="number" ${existing?.type === "number" ? "selected" : ""}>شرط رقمي (نطاق أرقام)</option>
        <option value="clear">إزالة التحقق من النطاق</option>
      </select>
    </label>
    <div id="dv-list-wrap">
      <label class="field">
        <span>عناصر القائمة (افصل بينها بفاصلة , أو ، أو سطر جديد)</span>
        <textarea id="dv-values" rows="4" placeholder="ناجح, راسب, غائب">${escHtml(existing?.values?.join(", ") || "")}</textarea>
      </label>
    </div>
    <div id="dv-num-wrap" class="hidden">
      <div class="field-row">
        <label class="field" style="flex:1;">
          <span>الشرط</span>
          <select id="dv-op">
            <option value="between" ${existing?.op === "between" ? "selected" : ""}>بين قيمتين</option>
            <option value="greaterThan" ${existing?.op === "greaterThan" ? "selected" : ""}>أكبر من</option>
            <option value="lessThan" ${existing?.op === "lessThan" ? "selected" : ""}>أقل من</option>
          </select>
        </label>
        <label class="field" style="flex:1;">
          <span>القيمة / الحد الأدنى</span>
          <input id="dv-min" type="number" value="${existing?.min ?? 0}" />
        </label>
        <label class="field" id="dv-max-wrap" style="flex:1;">
          <span>الحد الأعلى</span>
          <input id="dv-max" type="number" value="${existing?.max ?? 100}" />
        </label>
      </div>
    </div>
  `;

  ctx.openModal({
    title: "قائمة منسدلة وتحقق من البيانات",
    bodyHtml: body,
    buttons: [
      { label: "إلغاء", onClick: () => ctx.closeModal() },
      {
        label: "تطبيق",
        primary: true,
        onClick: (root) => {
          const type = root.querySelector("#dv-type").value;
          ctx.pushUndo();
          if (type === "clear") {
            for (let r = b.r1; r <= b.r2; r++) {
              for (let c = b.c1; c <= b.c2; c++) {
                sheet.validations.delete(cellKey(r, c));
              }
            }
            ctx.toast("تمت إزالة التحقق من النطاق.");
          } else if (type === "list") {
            const raw = root.querySelector("#dv-values").value;
            const values = raw
              .split(/[,،\n]+/)
              .map((s) => s.trim())
              .filter(Boolean);
            if (!values.length) {
              ctx.toast("أدخل عنصراً واحداً على الأقل.", true);
              return;
            }
            const rule = { type: "list", values };
            for (let r = b.r1; r <= b.r2; r++) {
              for (let c = b.c1; c <= b.c2; c++) {
                sheet.validations.set(cellKey(r, c), rule);
              }
            }
            ctx.toast("تم تطبيق القائمة المنسدلة.");
          } else if (type === "number") {
            const op = root.querySelector("#dv-op").value;
            const min = Number(root.querySelector("#dv-min").value);
            const max = Number(root.querySelector("#dv-max").value);
            const rule = { type: "number", op, min, max };
            for (let r = b.r1; r <= b.r2; r++) {
              for (let c = b.c1; c <= b.c2; c++) {
                sheet.validations.set(cellKey(r, c), rule);
              }
            }
            ctx.toast("تم تطبيق شرط التحقق الرقمي.");
          }
          ctx.renderSelection();
          ctx.scheduleAutosave();
          ctx.closeModal();
        },
      },
    ],
    onMount: (root) => {
      const sel = root.querySelector("#dv-type");
      const opSel = root.querySelector("#dv-op");
      const sync = () => {
        root.querySelector("#dv-list-wrap").classList.toggle("hidden", sel.value !== "list");
        root.querySelector("#dv-num-wrap").classList.toggle("hidden", sel.value !== "number");
        root.querySelector("#dv-max-wrap").classList.toggle("hidden", opSel.value !== "between");
      };
      sel.addEventListener("change", sync);
      opSel.addEventListener("change", sync);
      sync();
    },
  });
}

/* ==================== Audit Tool ==================== */

export function runAudit(sheet, engine) {
  const flags = new Map();
  const summary = { errors: 0, textInNum: 0, blanksInNum: 0, extraSpaces: 0, total: 0 };

  let maxR = -1;
  let maxC = -1;
  for (const [k, raw] of sheet.raw.entries()) {
    if (raw === "" || raw === undefined) continue;
    const { r, c } = parseKey(k);
    if (r > maxR) maxR = r;
    if (c > maxC) maxC = c;
  }
  if (maxR < 0) return { flags, summary };

  const colStats = new Map();
  for (let c = 0; c <= maxC; c++) {
    let nums = 0;
    let texts = 0;
    let firstRow = Infinity;
    let lastRow = -1;
    for (let r = 1; r <= maxR; r++) {
      const ev = engine.getEvaluated(sheet, r, c);
      if (ev.value !== "" && ev.value !== null && ev.value !== undefined) {
        if (r < firstRow) firstRow = r;
        if (r > lastRow) lastRow = r;
        if (!ev.isError) {
          if (typeof ev.value === "number") nums++;
          else texts++;
        }
      }
    }
    colStats.set(c, { nums, texts, firstRow, lastRow, isNumericCol: nums >= 3 && nums >= texts });
  }

  for (let r = 0; r <= maxR; r++) {
    for (let c = 0; c <= maxC; c++) {
      const k = cellKey(r, c);
      const raw = sheet.raw.get(k);
      const ev = engine.getEvaluated(sheet, r, c);
      const reasons = [];

      if (ev.isError) {
        reasons.push(`خطأ معادلة (${ev.value})`);
        summary.errors++;
      }

      if (typeof raw === "string" && raw !== "" && !raw.startsWith("=")) {
        if (raw !== raw.trim() || /\s{2,}/.test(raw)) {
          reasons.push("مسافات زائدة في النص");
          summary.extraSpaces++;
        }
      }

      const cs = colStats.get(c);
      if (r >= 1 && cs?.isNumericCol && r >= cs.firstRow && r <= cs.lastRow) {
        if (raw === undefined || raw === "") {
          reasons.push("خلية فارغة وسط عمود أرقام");
          summary.blanksInNum++;
        } else if (!ev.isError && typeof ev.value !== "number") {
          reasons.push("نص داخل عمود رقمي");
          summary.textInNum++;
        }
      }

      if (reasons.length) {
        flags.set(k, reasons.join(" | "));
        summary.total++;
      }
    }
  }
  return { flags, summary };
}

export function openAuditModal(ctx) {
  const sheet = ctx.getActiveSheet();
  const { flags, summary } = runAudit(sheet, ctx.engine);
  sheet.auditFlags = flags;
  ctx.renderValues();

  const previewRows = Array.from(flags.entries())
    .slice(0, 60)
    .map(([k, reason]) => {
      const { r, c } = parseKey(k);
      return `<tr><td><button class="btn btn-sm" data-jump-r="${r}" data-jump-c="${c}" type="button">${a1Ref(r, c)}</button></td><td>${escHtml(reason)}</td></tr>`;
    })
    .join("");

  const body =
    summary.total === 0
      ? `<div style="padding:12px;background:var(--accent-soft);color:var(--accent);border-radius:8px;font-weight:600;">الشيت نظيف! لم يتم اكتشاف أخطاء معادلات أو خلايا فارغة وسط الأرقام أو مسافات زائدة.</div>`
      : `
      <div class="field-row" style="gap:12px;font-size:12.5px;">
        <span>أخطاء معادلات: <b>${summary.errors}</b></span>
        <span>نص مكان رقم: <b>${summary.textInNum}</b></span>
        <span>فراغات وسط أرقام: <b>${summary.blanksInNum}</b></span>
        <span>مسافات زائدة: <b>${summary.extraSpaces}</b></span>
      </div>
      <div style="max-height:260px;overflow-y:auto;border:1px solid var(--border);border-radius:6px;">
        <table class="summary-table">
          <thead><tr><th style="width:90px;">الخلية</th><th>الملاحظة</th></tr></thead>
          <tbody>${previewRows}</tbody>
        </table>
      </div>
      <div style="font-size:11.5px;color:var(--muted);">تم تظليل الخلايا باللون الأصفر في الشيت. مرّر الماوس على أي خلية لقراءة السبب، أو استخدم زر «إزالة التظليل» لاحقاً.</div>
    `;

  const buttons = [{ label: "إغلاق", onClick: () => ctx.closeModal() }];
  if (summary.extraSpaces > 0) {
    buttons.unshift({
      label: "تنظيف المسافات الزائدة تلقائياً",
      onClick: () => {
        ctx.pushUndo();
        for (const [k, raw] of sheet.raw.entries()) {
          if (typeof raw === "string" && !raw.startsWith("=")) {
            const cleaned = raw.trim().replace(/\s{2,}/g, " ");
            if (cleaned !== raw) {
              const { r, c } = parseKey(k);
              sheet.raw.set(k, cleaned);
              ctx.engine.setCell(sheet, r, c, cleaned);
            }
          }
        }
        ctx.scheduleAutosave();
        openAuditModal(ctx);
      },
    });
  }

  ctx.openModal({
    title: `نتيجة التدقيق (${summary.total} ملاحظة)`,
    bodyHtml: body,
    wide: summary.total > 0,
    buttons,
    onMount: (root) => {
      root.querySelectorAll("[data-jump-r]").forEach((btn) => {
        btn.addEventListener("click", () => {
          ctx.goToCell(Number(btn.dataset.jumpR), Number(btn.dataset.jumpC));
          ctx.closeModal();
        });
      });
    },
  });
}

/* ==================== Smart Arabic Find & Replace ==================== */

export function openFindReplaceModal(ctx, focusReplace = false) {
  const body = `
    <label class="field">
      <span>بحث عن</span>
      <input id="fr-query" type="text" placeholder="اكتب النص أو الرقم..." />
    </label>
    <label class="field">
      <span>استبدال بـ (اختياري)</span>
      <input id="fr-replace" type="text" placeholder="القيمة الجديدة..." />
    </label>
    <div class="field-row" style="font-size:12.5px;gap:14px;">
      <label style="display:flex;align-items:center;gap:5px;">
        <input id="fr-smart" type="checkbox" checked /> بحث عربي ذكي (يتجاهل أ/إ/آ/ا وة/ه وى/ي والتشكيل)
      </label>
      <label style="display:flex;align-items:center;gap:5px;">
        <input id="fr-all-sheets" type="checkbox" /> في جميع الشيتات
      </label>
    </div>
    <div id="fr-results" style="max-height:220px;overflow-y:auto;border:1px solid var(--border);border-radius:6px;padding:6px;font-size:12px;color:var(--muted);">
      اكتب كلمة البحث ثم اضغط «بحث».
    </div>
  `;

  const findMatches = (root) => {
    const qRaw = root.querySelector("#fr-query").value;
    if (!qRaw) return [];
    const smart = root.querySelector("#fr-smart").checked;
    const allSheets = root.querySelector("#fr-all-sheets").checked;
    const qNorm = smart ? normalizeArabic(qRaw) : qRaw.toLowerCase();
    const targetSheets = allSheets
      ? ctx.state.sheets.map((s, i) => ({ s, i }))
      : [{ s: ctx.getActiveSheet(), i: ctx.state.activeSheetIndex }];

    const matches = [];
    for (const { s, i } of targetSheets) {
      for (const [k, raw] of s.raw.entries()) {
        if (raw === "" || raw === undefined) continue;
        const { r, c } = parseKey(k);
        const disp = ctx.engine.getDisplay(s, r, c).display ?? String(raw);
        const hayRaw = String(raw);
        const hay = smart ? normalizeArabic(disp) : disp.toLowerCase();
        const hayR = smart ? normalizeArabic(hayRaw) : hayRaw.toLowerCase();
        if (hay.includes(qNorm) || hayR.includes(qNorm)) {
          matches.push({ sheetIndex: i, sheetName: s.name, r, c, raw: hayRaw, disp });
        }
      }
    }
    return matches;
  };

  ctx.openModal({
    title: "بحث واستبدال ذكي",
    bodyHtml: body,
    buttons: [
      { label: "إغلاق", onClick: () => ctx.closeModal() },
      {
        label: "بحث",
        onClick: (root) => {
          const box = root.querySelector("#fr-results");
          const matches = findMatches(root);
          if (!matches.length) {
            box.innerHTML = "لم يتم العثور على نتائج.";
            return;
          }
          box.innerHTML =
            `<div style="margin-bottom:6px;color:var(--text);">عدد النتائج: <b>${matches.length}</b></div>` +
            `<table class="summary-table"><tbody>` +
            matches
              .slice(0, 80)
              .map(
                (m) =>
                  `<tr>
                    <td style="width:110px;"><button class="btn btn-sm" data-fr-si="${m.sheetIndex}" data-fr-r="${m.r}" data-fr-c="${m.c}" type="button">${escHtml(m.sheetName)}!${a1Ref(m.r, m.c)}</button></td>
                    <td>${escHtml(m.disp)}</td>
                  </tr>`
              )
              .join("") +
            `</tbody></table>`;

          box.querySelectorAll("[data-fr-r]").forEach((btn) => {
            btn.addEventListener("click", () => {
              const si = Number(btn.dataset.frSi);
              if (si !== ctx.state.activeSheetIndex) ctx.switchSheet(si);
              ctx.goToCell(Number(btn.dataset.frR), Number(btn.dataset.frC));
              ctx.closeModal();
            });
          });
        },
      },
      {
        label: "استبدال الكل",
        primary: true,
        onClick: (root) => {
          const qRaw = root.querySelector("#fr-query").value;
          const rep = root.querySelector("#fr-replace").value;
          const smart = root.querySelector("#fr-smart").checked;
          if (!qRaw) {
            ctx.toast("اكتب كلمة البحث أولاً.", true);
            return;
          }
          const matches = findMatches(root);
          if (!matches.length) {
            ctx.toast("لا توجد مطابقات للاستبدال.");
            return;
          }
          ctx.pushUndo();
          let count = 0;
          const escRe = qRaw.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
          const re = new RegExp(escRe, "gi");
          for (const m of matches) {
            const sh = ctx.state.sheets[m.sheetIndex];
            const k = cellKey(m.r, m.c);
            const cur = String(sh.raw.get(k) ?? "");
            let next;
            if (re.test(cur)) {
              re.lastIndex = 0;
              next = cur.replace(re, rep);
            } else if (smart) {
              next = normalizeArabic(cur) === normalizeArabic(qRaw) ? rep : cur;
            } else {
              next = cur;
            }
            if (next !== cur) {
              if (next === "") sh.raw.delete(k);
              else sh.raw.set(k, next);
              ctx.engine.setCell(sh, m.r, m.c, next);
              count++;
            }
          }
          ctx.renderValues();
          ctx.scheduleAutosave();
          ctx.toast(`تم استبدال ${count} خلية.`);
        },
      },
    ],
    onMount: (root) => {
      setTimeout(() => {
        const el = root.querySelector(focusReplace ? "#fr-replace" : "#fr-query");
        el?.focus();
      }, 40);
    },
  });
}

/* ==================== Sort, Dedupe, Text to Columns ==================== */

export function sortSheetByColumn(ctx, colIdx, asc = true) {
  const sheet = ctx.getActiveSheet();
  const b = ctx.getRangeBounds();
  const singleCell = b.r1 === b.r2 && b.c1 === b.c2;

  let startRow;
  let endRow;
  let startCol;
  let endCol;

  if (singleCell) {
    startRow = sheet.filter?.enabled ? sheet.filter.row + 1 : 1;
    endRow = -1;
    endCol = colIdx;
    startCol = 0;
    for (const [k, raw] of sheet.raw.entries()) {
      if (raw === "" || raw === undefined) continue;
      const { r, c } = parseKey(k);
      if (r > endRow) endRow = r;
      if (c > endCol) endCol = c;
    }
  } else {
    startRow = b.r1;
    endRow = b.r2;
    startCol = b.c1;
    endCol = b.c2;
  }

  if (endRow <= startRow) {
    ctx.toast("لا توجد صفوف كافية للفرز.");
    return;
  }

  ctx.pushUndo();

  const rowsData = [];
  for (let r = startRow; r <= endRow; r++) {
    const cells = [];
    for (let c = startCol; c <= endCol; c++) {
      const k = cellKey(r, c);
      cells.push({
        c,
        raw: sheet.raw.get(k),
        style: sheet.styles.get(k) ? JSON.parse(JSON.stringify(sheet.styles.get(k))) : undefined,
        validation: sheet.validations.get(k),
      });
    }
    const ev = ctx.engine.getEvaluated(sheet, r, colIdx);
    rowsData.push({ origR: r, cells, sortVal: ev.isError ? "" : ev.value });
  }

  rowsData.sort((a, bRow) => {
    const va = a.sortVal;
    const vb = bRow.sortVal;
    const emptyA = va === "" || va === null || va === undefined;
    const emptyB = vb === "" || vb === null || vb === undefined;
    if (emptyA && emptyB) return 0;
    if (emptyA) return 1;
    if (emptyB) return -1;

    const na = toFiniteNum(va);
    const nb = toFiniteNum(vb);
    let cmp;
    if (na !== null && nb !== null) cmp = na - nb;
    else cmp = String(va).localeCompare(String(vb), "ar");
    return asc ? cmp : -cmp;
  });

  rowsData.forEach((rowObj, idx) => {
    const targetR = startRow + idx;
    const dr = targetR - rowObj.origR;
    for (const item of rowObj.cells) {
      const k = cellKey(targetR, item.c);
      if (item.raw === undefined || item.raw === "") {
        sheet.raw.delete(k);
      } else {
        const nextRaw = typeof item.raw === "string" && item.raw.startsWith("=") ? shiftFormulaRefs(item.raw, dr, 0) : item.raw;
        sheet.raw.set(k, nextRaw);
      }
      if (item.style) sheet.styles.set(k, item.style);
      else sheet.styles.delete(k);
      if (item.validation) sheet.validations.set(k, item.validation);
      else sheet.validations.delete(k);
    }
  });

  ctx.engine.syncAllSheets(ctx.state.sheets);
  ctx.renderValues();
  ctx.scheduleAutosave();
  ctx.toast(`تم الفرز ${asc ? "التصاعدي" : "التنازلي"} حسب العمود ${indexToCol(colIdx)}.`);
}

export function openDedupeModal(ctx) {
  const sheet = ctx.getActiveSheet();
  const b = ctx.getRangeBounds();
  const single = b.r1 === b.r2 && b.c1 === b.c2;

  let r1 = b.r1;
  let r2 = b.r2;
  let c1 = b.c1;
  let c2 = b.c2;
  if (single) {
    r1 = 0;
    c1 = 0;
    r2 = 0;
    c2 = 0;
    for (const [k, raw] of sheet.raw.entries()) {
      if (raw === "" || raw === undefined) continue;
      const p = parseKey(k);
      if (p.r > r2) r2 = p.r;
      if (p.c > c2) c2 = p.c;
    }
  }

  ctx.openModal({
    title: "إزالة التكرارات",
    bodyHtml: `
      <div style="font-size:13px;">سيتم فحص النطاق <b>${a1Ref(r1, c1)}:${a1Ref(r2, c2)}</b> وحذف الصفوف المكررة مع الاحتفاظ بأول ظهور فقط.</div>
      <label style="display:flex;align-items:center;gap:6px;font-size:12.5px;">
        <input id="dd-header" type="checkbox" checked /> الصف الأول عناوين أعمدة (لا يُفحص)
      </label>
      <label style="display:flex;align-items:center;gap:6px;font-size:12.5px;">
        <input id="dd-arabic" type="checkbox" checked /> تجاهل فروق الهمزات والتاء المربوطة والمسافات
      </label>
    `,
    buttons: [
      { label: "إلغاء", onClick: () => ctx.closeModal() },
      {
        label: "حذف المكرر",
        primary: true,
        onClick: (root) => {
          const hasHeader = root.querySelector("#dd-header").checked;
          const smart = root.querySelector("#dd-arabic").checked;
          const startR = hasHeader ? r1 + 1 : r1;
          if (r2 <= startR) {
            ctx.closeModal();
            return;
          }

          ctx.pushUndo();
          const seen = new Set();
          const kept = [];
          let removed = 0;

          for (let r = startR; r <= r2; r++) {
            const sigParts = [];
            let allEmpty = true;
            for (let c = c1; c <= c2; c++) {
              const raw = String(sheet.raw.get(cellKey(r, c)) ?? "");
              if (raw !== "") allEmpty = false;
              sigParts.push(smart ? normalizeArabic(raw) : raw.trim().toLowerCase());
            }
            if (allEmpty) continue;
            const sig = sigParts.join("||");
            if (seen.has(sig)) {
              removed++;
            } else {
              seen.add(sig);
              const rowSnap = [];
              for (let c = c1; c <= c2; c++) {
                const k = cellKey(r, c);
                rowSnap.push({
                  c,
                  raw: sheet.raw.get(k),
                  style: sheet.styles.get(k),
                });
              }
              kept.push(rowSnap);
            }
          }

          for (let r = startR; r <= r2; r++) {
            for (let c = c1; c <= c2; c++) {
              const k = cellKey(r, c);
              sheet.raw.delete(k);
              sheet.styles.delete(k);
            }
          }

          kept.forEach((snap, idx) => {
            const targetR = startR + idx;
            for (const item of snap) {
              const k = cellKey(targetR, item.c);
              if (item.raw !== undefined && item.raw !== "") sheet.raw.set(k, item.raw);
              if (item.style) sheet.styles.set(k, item.style);
            }
          });

          ctx.engine.syncAllSheets(ctx.state.sheets);
          ctx.renderValues();
          ctx.scheduleAutosave();
          ctx.closeModal();
          ctx.toast(`تم حذف ${removed} صف مكرر.`);
        },
      },
    ],
  });
}

export function openTextToColsModal(ctx) {
  const sheet = ctx.getActiveSheet();
  const b = ctx.getRangeBounds();
  const colIdx = b.c1;

  ctx.openModal({
    title: "تحويل النص إلى أعمدة",
    bodyHtml: `
      <div style="font-size:12.5px;color:var(--muted);">سيتم تقسيم نصوص العمود <b>${indexToCol(colIdx)}</b> بدءاً من الصف <b>${b.r1 + 1}</b> إلى <b>${b.r2 + 1}</b>.</div>
      <label class="field">
        <span>اختر الفاصل</span>
        <select id="t2c-delim">
          <option value=",">فاصلة (,)</option>
          <option value=";">فاصلة منقوطة (;)</option>
          <option value=" ">مسافة</option>
          <option value="\t">Tab</option>
          <option value="-">شرطة (-)</option>
          <option value="custom">فاصل مخصص</option>
        </select>
      </label>
      <label class="field hidden" id="t2c-custom-wrap">
        <span>الفاصل المخصص</span>
        <input id="t2c-custom" type="text" placeholder="مثال: |" />
      </label>
    `,
    buttons: [
      { label: "إلغاء", onClick: () => ctx.closeModal() },
      {
        label: "تقسيم الآن",
        primary: true,
        onClick: (root) => {
          const mode = root.querySelector("#t2c-delim").value;
          const delim = mode === "custom" ? root.querySelector("#t2c-custom").value : mode;
          if (!delim) {
            ctx.toast("أدخل الفاصل أولاً.", true);
            return;
          }
          ctx.pushUndo();
          let changed = 0;
          for (let r = b.r1; r <= b.r2; r++) {
            const k = cellKey(r, colIdx);
            const raw = sheet.raw.get(k);
            if (!raw || typeof raw !== "string") continue;
            const parts = raw.split(delim).map((s) => s.trim());
            if (parts.length <= 1) continue;
            while (colIdx + parts.length > sheet.cols) sheet.cols += 5;
            parts.forEach((p, idx) => {
              const targetC = colIdx + idx;
              const tk = cellKey(r, targetC);
              if (p === "") sheet.raw.delete(tk);
              else sheet.raw.set(tk, p);
            });
            changed++;
          }
          ctx.engine.syncAllSheets(ctx.state.sheets);
          ctx.rebuildGrid();
          ctx.scheduleAutosave();
          ctx.closeModal();
          ctx.toast(`تم تقسيم ${changed} خلية إلى أعمدة.`);
        },
      },
    ],
    onMount: (root) => {
      const sel = root.querySelector("#t2c-delim");
      sel.addEventListener("change", () => {
        root.querySelector("#t2c-custom-wrap").classList.toggle("hidden", sel.value !== "custom");
      });
    },
  });
}

/* ==================== Quick Summary (Pivot-like) ==================== */

function detectDataBounds(sheet, bounds) {
  const isSingle = bounds.r1 === bounds.r2 && bounds.c1 === bounds.c2;
  if (!isSingle) return bounds;
  let maxR = 0;
  let maxC = 0;
  for (const [k, raw] of sheet.raw.entries()) {
    if (raw === "" || raw === undefined) continue;
    const p = parseKey(k);
    if (p.r > maxR) maxR = p.r;
    if (p.c > maxC) maxC = p.c;
  }
  return { r1: 0, r2: maxR, c1: 0, c2: maxC };
}

export function openPivotSummaryModal(ctx) {
  const sheet = ctx.getActiveSheet();
  const bounds = detectDataBounds(sheet, ctx.getRangeBounds());
  if (bounds.r2 <= bounds.r1) {
    ctx.toast("أضف صف عناوين وبيانات أولاً قبل التجميع السريع.");
    return;
  }

  const colOptions = [];
  for (let c = bounds.c1; c <= bounds.c2; c++) {
    const h = ctx.engine.getDisplay(sheet, bounds.r1, c).display || `عمود ${indexToCol(c)}`;
    colOptions.push(`<option value="${c}">${escHtml(h)} (${indexToCol(c)})</option>`);
  }

  const body = `
    <div style="font-size:12px;color:var(--muted);">نطاق البيانات: <b>${a1Ref(bounds.r1, bounds.c1)}:${a1Ref(bounds.r2, bounds.c2)}</b></div>
    <div class="field-row">
      <label class="field" style="flex:1;">
        <span>التجميع حسب عمود</span>
        <select id="pv-group">${colOptions.join("")}</select>
      </label>
      <label class="field" style="flex:1;">
        <span>عمود القيم</span>
        <select id="pv-val">${colOptions.join("")}</select>
      </label>
      <label class="field" style="flex:1;">
        <span>العملية</span>
        <select id="pv-agg">
          <option value="SUM">المجموع (SUM)</option>
          <option value="AVERAGE">المتوسط (AVERAGE)</option>
          <option value="COUNT">العدد (COUNT)</option>
          <option value="MIN">أقل قيمة (MIN)</option>
          <option value="MAX">أعلى قيمة (MAX)</option>
        </select>
      </label>
    </div>
    <div id="pv-preview" style="max-height:280px;overflow-y:auto;"></div>
  `;

  let lastSummary = null;

  const compute = (root) => {
    const gCol = Number(root.querySelector("#pv-group").value);
    const vCol = Number(root.querySelector("#pv-val").value);
    const agg = root.querySelector("#pv-agg").value;
    const gTitle = ctx.engine.getDisplay(sheet, bounds.r1, gCol).display || indexToCol(gCol);
    const vTitle = ctx.engine.getDisplay(sheet, bounds.r1, vCol).display || indexToCol(vCol);

    const groups = new Map();
    for (let r = bounds.r1 + 1; r <= bounds.r2; r++) {
      const gDisp = String(ctx.engine.getDisplay(sheet, r, gCol).display ?? "").trim() || "(فارغ)";
      const ev = ctx.engine.getEvaluated(sheet, r, vCol);
      if (!groups.has(gDisp)) groups.set(gDisp, { nums: [], count: 0 });
      const entry = groups.get(gDisp);
      if (ev.value !== "" && ev.value !== null && ev.value !== undefined) entry.count++;
      const n = toFiniteNum(ev.value);
      if (n !== null) entry.nums.push(n);
    }

    const rows = [];
    for (const [label, entry] of groups.entries()) {
      let val = 0;
      if (agg === "COUNT") val = entry.count;
      else if (agg === "SUM") val = entry.nums.reduce((a, b) => a + b, 0);
      else if (agg === "AVERAGE") val = entry.nums.length ? entry.nums.reduce((a, b) => a + b, 0) / entry.nums.length : 0;
      else if (agg === "MIN") val = entry.nums.length ? Math.min(...entry.nums) : 0;
      else if (agg === "MAX") val = entry.nums.length ? Math.max(...entry.nums) : 0;
      rows.push([label, Math.round(val * 100) / 100]);
    }
    rows.sort((a, b) => b[1] - a[1]);

    const aggHeader = `${agg} (${vTitle})`;
    lastSummary = { headers: [gTitle, aggHeader], rows, title: `ملخص_${gTitle}` };

    const preview = root.querySelector("#pv-preview");
    preview.innerHTML = `
      <table class="summary-table">
        <thead><tr><th>${escHtml(gTitle)}</th><th>${escHtml(aggHeader)}</th></tr></thead>
        <tbody>${rows.map((r) => `<tr><td>${escHtml(r[0])}</td><td><b>${r[1]}</b></td></tr>`).join("")}</tbody>
      </table>
    `;
  };

  ctx.openModal({
    title: "تجميع سريع (بديل Pivot Table)",
    bodyHtml: body,
    wide: true,
    buttons: [
      { label: "إغلاق", onClick: () => ctx.closeModal() },
      {
        label: "إدراج في شيت جديد",
        primary: true,
        onClick: () => {
          if (!lastSummary) return;
          ctx.addNewSheetWithData(lastSummary.title, lastSummary.headers, lastSummary.rows);
          ctx.closeModal();
          ctx.toast("تم إنشاء شيت الملخص.");
        },
      },
    ],
    onMount: (root) => {
      if (bounds.c2 > bounds.c1) root.querySelector("#pv-val").value = String(bounds.c1 + 1);
      ["#pv-group", "#pv-val", "#pv-agg"].forEach((id) => {
        root.querySelector(id).addEventListener("change", () => compute(root));
      });
      compute(root);
    },
  });
}

/* ==================== Charts (Chart.js) ==================== */

export function openChartModal(initialType, ctx) {
  const sheet = ctx.getActiveSheet();
  const bounds = detectDataBounds(sheet, ctx.getRangeBounds());
  if (bounds.r2 <= bounds.r1 || bounds.c2 <= bounds.c1) {
    ctx.toast("حدد جدولاً فيه عمود للتسميات وعمود واحد على الأقل للأرقام.");
    return;
  }

  const firstHeaderVal = ctx.engine.getEvaluated(sheet, bounds.r1, bounds.c1 + 1).value;
  const hasHeader = typeof firstHeaderVal !== "number";
  const dataStartR = hasHeader ? bounds.r1 + 1 : bounds.r1;

  const labels = [];
  for (let r = dataStartR; r <= bounds.r2; r++) {
    labels.push(String(ctx.engine.getDisplay(sheet, r, bounds.c1).display || `صف ${r + 1}`));
  }

  const datasets = [];
  for (let c = bounds.c1 + 1; c <= bounds.c2; c++) {
    const label = hasHeader
      ? String(ctx.engine.getDisplay(sheet, bounds.r1, c).display || indexToCol(c))
      : `سلسلة ${indexToCol(c)}`;
    const data = [];
    for (let r = dataStartR; r <= bounds.r2; r++) {
      const n = toFiniteNum(ctx.engine.getEvaluated(sheet, r, c).value);
      data.push(n ?? 0);
    }
    const color = CHART_COLORS[(c - bounds.c1 - 1) % CHART_COLORS.length];
    datasets.push({ label, data, color });
  }

  let chartInst = null;

  const destroyChart = () => {
    if (chartInst) {
      chartInst.destroy();
      chartInst = null;
    }
  };

  const renderChart = (root) => {
    destroyChart();
    const typeChoice = root.querySelector("#ch-type").value;
    const title = root.querySelector("#ch-title").value.trim();
    const canvas = root.querySelector("#ch-canvas");

    const chartJsType = typeChoice === "hbar" ? "bar" : typeChoice;
    const isPie = chartJsType === "pie";
    const usedDatasets = isPie
      ? [
          {
            label: datasets[0].label,
            data: datasets[0].data,
            backgroundColor: labels.map((_, idx) => CHART_COLORS[idx % CHART_COLORS.length]),
          },
        ]
      : datasets.map((ds) => ({
          label: ds.label,
          data: ds.data,
          backgroundColor: chartJsType === "line" ? ds.color + "33" : ds.color,
          borderColor: ds.color,
          borderWidth: 2,
          tension: 0.28,
          fill: chartJsType === "line",
        }));

    chartInst = new Chart(canvas, {
      type: chartJsType,
      data: { labels, datasets: usedDatasets },
      options: {
        responsive: true,
        maintainAspectRatio: false,
        indexAxis: typeChoice === "hbar" ? "y" : "x",
        plugins: {
          title: { display: Boolean(title), text: title, font: { size: 15 } },
          legend: { display: true, position: "top" },
        },
        scales: isPie ? {} : { y: { beginAtZero: true } },
      },
    });
  };

  ctx.openModal({
    title: "رسم بياني",
    wide: true,
    bodyHtml: `
      <div class="field-row">
        <label class="field" style="flex:1;">
          <span>نوع الرسم</span>
          <select id="ch-type">
            <option value="bar" ${initialType === "bar" ? "selected" : ""}>عمودي</option>
            <option value="hbar" ${initialType === "hbar" ? "selected" : ""}>شريطي أفقي</option>
            <option value="line" ${initialType === "line" ? "selected" : ""}>خطي</option>
            <option value="pie" ${initialType === "pie" ? "selected" : ""}>دائري</option>
          </select>
        </label>
        <label class="field" style="flex:2;">
          <span>عنوان الرسم</span>
          <input id="ch-title" type="text" placeholder="مثال: مقارنة النتائج" value="${escHtml(sheet.name)}" />
        </label>
      </div>
      <div class="chart-stage"><canvas id="ch-canvas"></canvas></div>
    `,
    buttons: [
      {
        label: "إغلاق",
        onClick: () => {
          destroyChart();
          ctx.closeModal();
        },
      },
      {
        label: "تحميل كصورة PNG",
        primary: true,
        onClick: () => {
          if (!chartInst) return;
          const a = document.createElement("a");
          a.href = chartInst.toBase64Image("image/png", 1);
          a.download = `${sheet.name || "chart"}.png`;
          a.click();
          ctx.toast("تم حفظ الرسم البياني كصورة.");
        },
      },
    ],
    onClose: destroyChart,
    onMount: (root) => {
      root.querySelector("#ch-type").addEventListener("change", () => renderChart(root));
      root.querySelector("#ch-title").addEventListener("input", () => renderChart(root));
      renderChart(root);
    },
  });
}

/* ==================== Function Browser ==================== */

export function openFunctionBrowserModal(ctx) {
  const allNames = ctx.engine.getAllRegisteredFunctions();
  const catalogMap = new Map(FUNCTION_CATALOG.map((f) => [f.name.toUpperCase(), f]));
  const merged = Array.from(new Set([...FUNCTION_CATALOG.map((f) => f.name), ...allNames])).sort();

  const body = `
    <label class="field">
      <span>ابحث عن دالة (من أصل ${merged.length} دالة متاحة)</span>
      <input id="fn-search" type="text" placeholder="مثال: SUMIF أو VLOOKUP أو DATE" />
    </label>
    <div id="fn-list" style="max-height:300px;overflow-y:auto;border:1px solid var(--border);border-radius:6px;"></div>
  `;

  const renderList = (root) => {
    const q = root.querySelector("#fn-search").value.trim().toLowerCase();
    const listEl = root.querySelector("#fn-list");
    const items = merged
      .filter((name) => {
        if (!q) return true;
        const info = catalogMap.get(name.toUpperCase());
        return name.toLowerCase().includes(q) || (info?.desc && info.desc.includes(q));
      })
      .slice(0, 80);

    listEl.innerHTML =
      `<table class="summary-table"><tbody>` +
      items
        .map((name) => {
          const info = catalogMap.get(name.toUpperCase());
          const syntax = info?.syntax || `${name}(`;
          const desc = info?.desc || "دالة Excel مدعومة";
          return `<tr>
            <td style="width:120px;"><b>${escHtml(name)}</b></td>
            <td style="direction:ltr;text-align:left;font-family:Consolas,monospace;font-size:11.5px;">${escHtml(syntax)}</td>
            <td>${escHtml(desc)}</td>
            <td style="width:72px;"><button class="btn btn-sm" data-ins-fn="${escHtml(name)}" type="button">إدراج</button></td>
          </tr>`;
        })
        .join("") +
      `</tbody></table>`;

    listEl.querySelectorAll("[data-ins-fn]").forEach((btn) => {
      btn.addEventListener("click", () => {
        ctx.insertFormulaText(`=${btn.dataset.insFn}(`);
        ctx.closeModal();
      });
    });
  };

  ctx.openModal({
    title: "مكتبة الدوال",
    wide: true,
    bodyHtml: body,
    buttons: [{ label: "إغلاق", onClick: () => ctx.closeModal() }],
    onMount: (root) => {
      root.querySelector("#fn-search").addEventListener("input", () => renderList(root));
      renderList(root);
      setTimeout(() => root.querySelector("#fn-search")?.focus(), 40);
    },
  });
}

/* ==================== Print / PDF Modal ==================== */

export function openPrintModal(ctx) {
  const sheet = ctx.getActiveSheet();
  ctx.openModal({
    title: "إعدادات الطباعة / تصدير PDF",
    bodyHtml: `
      <label class="field">
        <span>عنوان الصفحة</span>
        <input id="pr-title" type="text" value="${escHtml(ctx.state.docTitle + " - " + sheet.name)}" />
      </label>
      <label class="field">
        <span>اتجاه الورقة</span>
        <select id="pr-orient">
          <option value="landscape" selected>أفقي (Landscape) — الأفضل للجداول العريضة</option>
          <option value="portrait">عمودي (Portrait)</option>
        </select>
      </label>
      <label style="display:flex;align-items:center;gap:6px;font-size:12.5px;">
        <input id="pr-repeat" type="checkbox" checked /> تكرار الصف الأول (العناوين) في كل صفحة
      </label>
      <label style="display:flex;align-items:center;gap:6px;font-size:12.5px;">
        <input id="pr-grid" type="checkbox" checked /> إظهار حدود الخلايا
      </label>
      <div style="font-size:11.5px;color:var(--muted);">لحفظ الملف كـ PDF، اختر <b>Save as PDF</b> أو <b>Microsoft Print to PDF</b> من نافذة الطباعة.</div>
    `,
    buttons: [
      { label: "إلغاء", onClick: () => ctx.closeModal() },
      {
        label: "طباعة / PDF",
        primary: true,
        onClick: (root) => {
          try {
            printSheetWithOptions(sheet, ctx.engine, {
              title: root.querySelector("#pr-title").value.trim() || sheet.name,
              orientation: root.querySelector("#pr-orient").value,
              repeatHeader: root.querySelector("#pr-repeat").checked,
              gridlines: root.querySelector("#pr-grid").checked,
            });
            ctx.closeModal();
          } catch (err) {
            ctx.toast(err?.message || "تعذرت الطباعة.", true);
          }
        },
      },
    ],
  });
}

/* ==================== Templates ==================== */

const TEMPLATES = [
  {
    id: "grades",
    title: "كشف درجات طلاب (قسمة على 12)",
    desc: "جدول عربي RTL فيه واجب وكراسة وتقييم ومواظبة ومجموع ومتوسط (/12) وتنسيق جاهز.",
    build: () => {
      const rows = [
        ["م", "اسم الطالب", "واجب", "كراسة الحصة", "تقييم أسبوعي", "مواظبة وسلوك", "المجموع", "المعدل (/12)"],
      ];
      for (let i = 1; i <= 10; i++) {
        const r = i + 1;
        rows.push([String(i), `طالب ${i}`, "0", "0", "0", "0", `=SUM(C${r}:F${r})`, `=ROUND(G${r}/12,2)`]);
      }
      rows.push(["", "الإجمالي العام", "=SUM(C2:C11)", "=SUM(D2:D11)", "=SUM(E2:E11)", "=SUM(F2:F11)", "=SUM(G2:G11)", "=ROUND(AVERAGE(H2:H11),2)"]);
      return { name: "كشف الدرجات", rows, colWidths: [46, 170, 90, 105, 110, 115, 95, 105], numFmtCols: { 7: "0.00" } };
    },
  },
  {
    id: "budget",
    title: "ميزانية ومصروفات شهرية",
    desc: "تتبع الدخل والمصروفات وصافي الرصيد والنسبة تلقائياً.",
    build: () => ({
      name: "الميزانية",
      rows: [
        ["البند", "النوع", "المبلغ", "النسبة من الإجمالي", "ملاحظات"],
        ["الراتب الأساسي", "دخل", "10000", "=IFERROR(C2/$C$5,0)", ""],
        ["عمل إضافي", "دخل", "2500", "=IFERROR(C3/$C$5,0)", ""],
        ["مصروفات البيت", "مصروف", "4500", "=IFERROR(C4/$C$5,0)", ""],
        ["إجمالي الدخل", "", "=SUMIF(B2:B4,\"دخل\",C2:C4)", "", ""],
        ["إجمالي المصروفات", "", "=SUMIF(B2:B4,\"مصروف\",C2:C4)", "", ""],
        ["صافي المتبقي", "", "=C5-C6", "", ""],
      ],
      colWidths: [160, 90, 110, 120, 160],
      numFmtCols: { 2: '#,##0.00" ج.م"', 3: "0.0%" },
    }),
  },
  {
    id: "invoice",
    title: "فاتورة مبيعات بالضريبة",
    desc: "أصناف وكميات وأسعار وحساب الإجمالي وضريبة 14%.",
    build: () => ({
      name: "فاتورة",
      rows: [
        ["الصنف", "الكمية", "سعر الوحدة", "الإجمالي"],
        ["منتج 1", "2", "150", "=B2*C2"],
        ["منتج 2", "1", "320", "=B3*C3"],
        ["منتج 3", "3", "75", "=B4*C4"],
        ["", "", "المجموع الفرعي", "=SUM(D2:D4)"],
        ["", "", "ضريبة 14%", "=D5*0.14"],
        ["", "", "الإجمالي النهائي", "=D5+D6"],
      ],
      colWidths: [180, 90, 120, 130],
      numFmtCols: { 2: '#,##0.00" ج.م"', 3: '#,##0.00" ج.م"' },
    }),
  },
  {
    id: "attendance",
    title: "سجل حضور وغياب",
    desc: "تسجيل (ح) للحضور و(غ) للغياب مع حساب تلقائي لكل طالب أو موظف.",
    build: () => ({
      name: "الحضور",
      rows: [
        ["الاسم", "يوم 1", "يوم 2", "يوم 3", "يوم 4", "يوم 5", "عدد الحضور", "عدد الغياب", "نسبة الحضور"],
        ["أحمد", "ح", "ح", "غ", "ح", "ح", '=COUNTIF(B2:F2,"ح")', '=COUNTIF(B2:F2,"غ")', "=G2/5"],
        ["سارة", "ح", "ح", "ح", "ح", "ح", '=COUNTIF(B3:F3,"ح")', '=COUNTIF(B3:F3,"غ")', "=G3/5"],
      ],
      colWidths: [150, 70, 70, 70, 70, 70, 95, 90, 105],
      numFmtCols: { 8: "0%" },
    }),
  },
];

export function openTemplatesModal(ctx) {
  const listHtml = TEMPLATES.map(
    (t) => `
      <div style="display:flex;align-items:center;justify-content:space-between;gap:12px;border:1px solid var(--border);border-radius:8px;padding:10px 12px;">
        <div>
          <div style="font-weight:700;font-size:13.5px;">${escHtml(t.title)}</div>
          <div style="font-size:12px;color:var(--muted);margin-top:2px;">${escHtml(t.desc)}</div>
        </div>
        <button class="btn btn-primary btn-sm" data-tpl="${t.id}" type="button">إنشاء</button>
      </div>`
  ).join("");

  ctx.openModal({
    title: "قوالب جاهزة",
    bodyHtml: listHtml,
    buttons: [{ label: "إغلاق", onClick: () => ctx.closeModal() }],
    onMount: (root) => {
      root.querySelectorAll("[data-tpl]").forEach((btn) => {
        btn.addEventListener("click", () => {
          const tpl = TEMPLATES.find((x) => x.id === btn.dataset.tpl);
          if (!tpl) return;
          ctx.applyTemplate(tpl.build());
          ctx.closeModal();
        });
      });
    },
  });
}
