import React, { useState, useEffect, useMemo, useRef } from "react";
import {
  Camera, Video, Clock, Users, FileText, FileSpreadsheet, Play, Square,
  CalendarDays, Plus, Trash2, Printer, Download, ShieldCheck, CircleDot,
  ChevronLeft, LayoutGrid, ListChecks, X, UserCircle2, Coffee, Droplet, BarChart3,
  AlertTriangle, LogOut, Undo2
} from "lucide-react";
import * as XLSX from "xlsx-js-style";

import companyLogoFile from "./assets/logo.png";

/* ---------------------------------------------------------------------
   تخزين دائم (Local Storage)
--------------------------------------------------------------------- */
const STORAGE_KEYS = {
  sessions: "cam_app_sessions",
  permits: "cam_app_permits",
  leaves: "cam_app_leaves",
  activeTimers: "cam_app_active_timers",
  absences: "cam_app_absences",
  activeAbsences: "cam_app_active_absences",
  overtimes: "cam_app_overtimes",
  hrNotes: "cam_app_hr_notes",
  incidents: "cam_app_incidents",
  superviseAll: "cam_app_supervise_all",
};

function loadFromStorage(key, fallback) {
  try {
    const raw = localStorage.getItem(key);
    if (!raw) return fallback;
    const parsed = JSON.parse(raw);
    return parsed ?? fallback;
  } catch (e) {
    return fallback;
  }
}
function saveToStorage(key, value) {
  try {
    localStorage.setItem(key, JSON.stringify(value));
  } catch (e) {}
}

/* ---------------------------------------------------------------------
   بيانات المصنع
--------------------------------------------------------------------- */
const COMPANY_NAME = "مصنع عين الصقر للأنظمة الأمنية";
const COMPANY_LOGO = companyLogoFile;

/* ---------------------------------------------------------------------
   بيانات أولية
--------------------------------------------------------------------- */
// team: 'male' | 'female' — تحدّد مين المشرف الافتراضي المسؤول عن الفني
const initialTechnicians = [
  { name: "وحيد عبد العزيز", team: "male" },
  { name: "احمد عبد العزيز", team: "male" },
  { name: "محمود محمد", team: "male" },
  { name: "احمد السيد", team: "male" },
  { name: "محمد وجيه", team: "male" },
  { name: "محمد سليمان", team: "male" },
  { name: "محمود اشرف", team: "male" },
  { name: "امير فرج", team: "male" },
  { name: "احمد الغرباوي", team: "male" },
  { name: "محمود مسلم", team: "male" },
  { name: "شهد علاء", team: "female" },
  { name: "هاجر عرفة", team: "female" },
  { name: "اميرة محمد", team: "female" },
  { name: "الاء", team: "female" },
].map((t, i) => ({ id: "t" + (i + 1), name: t.name, team: t.team }));

// كل مشرف له فريق افتراضي (أسامة = الرجالة، صباح = البنات)
const initialSupervisors = [
  { name: "أسامة محمد", team: "male" },
  { name: "صباح محمود", team: "female" },
].map((s, i) => ({ id: "s" + (i + 1), name: s.name, team: s.team }));

const TEAM_LABEL = { male: "الرجالة", female: "البنات" };

const initialCategories = [
  {
    id: "nvr",
    name: "NVR",
    color: "#4FA3E3",
    stages: ["تجهيز الجهاز", "تسجيل الكاميرات", "ضبط الإعدادات", "اختبار التسجيل"],
  },
  {
    id: "in",
    name: "كاميرات IN",
    color: "#F2A93B",
    stages: ["تجميع الكاميرا", "تركيب وتثبيت", "توصيل الكابلات", "ضبط الزاوية", "اختبار الاتصال"],
  },
  {
    id: "out",
    name: "كاميرات OUT",
    color: "#E2574C",
    stages: ["تجميع الكاميرا", "تركيب وتثبيت", "توصيل الكابلات", "ضبط الزاوية", "اختبار الاتصال"],
  },
];

const PERMIT_TYPES = [
  "إذن تأخير صباحي",
  "إذن انصراف مبكر",
  "إذن خروج مؤقت",
  "إذن دورة مياه",
  "إذن استراحة (بريك)",
];
const SHORT_PERMIT_TYPES = ["إذن دورة مياه", "إذن استراحة (بريك)"];
function isShortPermit(type) {
  return SHORT_PERMIT_TYPES.includes(type);
}
const LEAVE_TYPES = ["إجازة اعتيادية", "إجازة عارضة", "إجازة مرضية", "إجازة بدون مرتب"];

/* ---------------------------------------------------------------------
   أنواع ملاحظات/تقارير المشرف عن الفنيين (تُرفع للـ HR ومدير المصنع)
--------------------------------------------------------------------- */
const HR_NOTE_TYPES = [
  "طلب زيادة مرتب",
  "مشكلة مواصلات / بدل انتقال",
  "مشكلة سيارة / عربية الشغل",
  "مشكلة مالية أخرى",
  "شكوى أو مشكلة مع فني آخر",
  "تقييم أداء / ملاحظة إيجابية",
  "تنبيه أو ملاحظة سلبية",
  "أخرى",
];

/* ---------------------------------------------------------------------
   أنواع الوقائع والمخالفات (تقارير تأديبية عن مشاكل أو مخالفات فني)
--------------------------------------------------------------------- */
const INCIDENT_TYPES = [
  "خناقة / مشكلة مع فني آخر",
  "رفض تنفيذ مهمة مكلَّف بها",
  "عدم الالتزام بتعليمات المشرف",
  "تأخر أو انضباط سيئ في المواعيد",
  "تقصير أو إهمال في العمل",
  "مخالفة لتعليمات السلامة",
  "سلوك أو ألفاظ غير لائقة",
  "أخرى",
];

/* ---------------------------------------------------------------------
   ساعات العمل الرسمية (٨ صباحًا - ٤ وربع مساءً) — أي شغل بعدها = إضافي
--------------------------------------------------------------------- */
const WORK_END_HOUR = 16;
const WORK_END_MIN = 15;

function workEndBoundaryForTs(ts) {
  const d = new Date(ts);
  d.setHours(WORK_END_HOUR, WORK_END_MIN, 0, 0);
  return d.getTime();
}

/* ---------------------------------------------------------------------
   أدوات مساعدة
--------------------------------------------------------------------- */
function fmtDuration(ms) {
  const s = Math.max(0, Math.floor(ms / 1000));
  const h = String(Math.floor(s / 3600)).padStart(2, "0");
  const m = String(Math.floor((s % 3600) / 60)).padStart(2, "0");
  const sec = String(s % 60).padStart(2, "0");
  return `${h}:${m}:${sec}`;
}
function fmtClock(d) {
  return d.toLocaleTimeString("ar-EG", { hour: "2-digit", minute: "2-digit", second: "2-digit" });
}
function fmtDate(d) {
  return d.toLocaleDateString("ar-EG", { year: "numeric", month: "long", day: "numeric" });
}
function fmtTimeOnly(ts) {
  return new Date(ts).toLocaleTimeString("ar-EG", { hour: "2-digit", minute: "2-digit" });
}
function todayISO() {
  return new Date().toISOString().slice(0, 10);
}
function nowHHMM() {
  const d = new Date();
  return String(d.getHours()).padStart(2, "0") + ":" + String(d.getMinutes()).padStart(2, "0");
}
function uid() {
  return Math.random().toString(36).slice(2, 10);
}
function daysBetween(a, b) {
  const d1 = new Date(a), d2 = new Date(b);
  return Math.max(1, Math.round((d2 - d1) / 86400000) + 1);
}
function isToday(ts) {
  return new Date(ts).toISOString().slice(0, 10) === todayISO();
}

// يحسب توقيت بداية/نهاية الإذن (بالمللي ثانية) بالاعتماد على تاريخ الإذن + وقت البداية المدخل + المدة
function permitWindow(p) {
  const durMs = isShortPermit(p.type) ? (Number(p.amount) || 0) * 60000 : (Number(p.amount) || 0) * 3600000;
  let start;
  if (p.startTime && p.date) {
    const [hh, mm] = p.startTime.split(":").map(Number);
    const d = new Date(p.date + "T00:00:00");
    d.setHours(hh || 0, mm || 0, 0, 0);
    start = d.getTime();
  } else {
    start = p.createdAt || Date.now();
  }
  return { start, end: start + durMs };
}

// هل الفني حاليًا داخل نطاق زمني لإذن (طويل، غير قصير) بتاريخ اليوم؟
function activePermitNow(techId, permits, now) {
  const today = todayISO();
  const candidates = permits.filter(
    (p) => p.techId === techId && p.date === today && !isShortPermit(p.type)
  );
  for (const p of candidates) {
    const { start, end } = permitWindow(p);
    if (now >= start && now <= end) return { permit: p, start, end };
  }
  return null;
}

/* ---------------------------------------------------------------------
   Excel Styling Helpers
--------------------------------------------------------------------- */

// Color palette for Excel
const XL = {
  // Brand colors
  primaryBg:   "FF1A2332",  // dark navy header
  primaryFg:   "FFFFFFFF",  // white text on dark
  accentBg:    "FFF2A93B",  // golden accent
  accentFg:    "FF0E1116",  // dark text on gold
  accent2Bg:   "FF4FA3E3",  // blue accent
  accent2Fg:   "FFFFFFFF",
  dangerBg:    "FFE2574C",  // red
  dangerFg:    "FFFFFFFF",
  successBg:   "FF4FAE7C",  // green
  successFg:   "FFFFFFFF",
  overtimeBg:  "FFD1C4E9",  // purple for overtime
  overtimeFg:  "FF4527A0",
  // Table rows
  rowEven:     "FFF0F4FA",  // light blue-grey
  rowOdd:      "FFFFFFFF",  // white
  // Subtotal
  subtotalBg:  "FFFFE0B2",  // light orange
  subtotalFg:  "FF7A3500",
  // Total
  totalBg:     "FF37474F",  // dark slate
  totalFg:     "FFFFFFFF",
  // Borders
  borderColor: "FFBFC9D4",
  // Category colors (to match app)
  nvrBg:       "FFD6EAFA",
  inBg:        "FFFFF3CD",
  outBg:       "FFFCE4E1",
  // Meta info row
  metaBg:      "FFF8F9FA",
  metaFg:      "FF546E7A",
};

function xlFont(opts = {}) {
  return {
    name: "Arial",
    sz: opts.sz || 11,
    bold: opts.bold || false,
    color: { rgb: opts.color || "FF111111" },
    italic: opts.italic || false,
  };
}
function xlFill(rgb) {
  return { patternType: "solid", fgColor: { rgb } };
}
function xlBorder(color = XL.borderColor) {
  const side = { style: "thin", color: { rgb: color } };
  return { top: side, bottom: side, left: side, right: side };
}
function xlThickBorder() {
  const thin = { style: "thin", color: { rgb: XL.borderColor } };
  const thick = { style: "medium", color: { rgb: "FF37474F" } };
  return { top: thick, bottom: thick, left: thick, right: thick };
}
function xlAlign(horiz = "right", wrap = false) {
  return { horizontal: horiz, vertical: "center", wrapText: wrap, readingOrder: 2 }; // RTL
}

// Apply style to a cell
function styleCell(ws, addr, style) {
  if (!ws[addr]) ws[addr] = { t: "s", v: "" };
  ws[addr].s = style;
}

// Style a full row of cells (A..E)
function styleRow(ws, rowIdx, cols, styleFn) {
  cols.forEach((col) => {
    const addr = col + rowIdx;
    if (!ws[addr]) ws[addr] = { t: "s", v: "" };
    ws[addr].s = styleFn(col);
  });
}

// Company category colors
function catBgColor(catId) {
  if (catId === "nvr") return XL.nvrBg;
  if (catId === "in") return XL.inBg;
  if (catId === "out") return XL.outBg;
  return "FFFFFFFF";
}
function catFgColor(catId) {
  if (catId === "nvr") return "FF1A5C9E";
  if (catId === "in") return "FF7A4D00";
  if (catId === "out") return "FF9B1C14";
  return "FF111111";
}

/* ----------------------------------------------------------------
   Build Tech Performance Sheet  (تقرير أداء الفني)
---------------------------------------------------------------- */
function buildTechSheet(tech, data, categories, supervisorName) {
  function categoryOf(id) { return categories.find((c) => c.id === id); }
  function stageName(catId, stageId) {
    const c = categoryOf(catId);
    return c ? c.stages[stageId] : "";
  }

  const entries = Object.entries(data);
  let totalCount = 0, totalMs = 0;
  entries.forEach(([, v]) => { totalCount += v.count; totalMs += v.total; });

  // Build rows array
  const aoa = [];
  // R0: Company name (merged header)
  aoa.push([COMPANY_NAME, "", "", "", ""]);
  // R1: Report title
  aoa.push([`تقرير أداء الفني: ${tech.name}`, "", "", "", ""]);
  // R2: Date + Supervisor
  aoa.push([`تاريخ التصدير: ${todayISO()}    —    المشرف: ${supervisorName || "—"}`, "", "", "", ""]);
  // R3: empty spacer
  aoa.push(["", "", "", "", ""]);
  // R4: column headers
  aoa.push(["الفئة", "المرحلة", "عدد المرات", "إجمالي الوقت", "متوسط الوقت"]);

  const dataStartRow = 6; // 1-indexed Excel row of first data row

  entries.forEach(([key, v]) => {
    const [catId, stageId] = key.split("::");
    aoa.push([
      categoryOf(catId)?.name || catId,
      stageName(catId, Number(stageId)),
      v.count,
      fmtDuration(v.total),
      fmtDuration(v.total / v.count),
    ]);
  });

  if (entries.length === 0) {
    aoa.push(["لا توجد بيانات مسجلة بعد", "", "", "", ""]);
  } else {
    aoa.push(["", "", "", "", ""]);
    aoa.push(["الإجمالي الكلي", "", totalCount, fmtDuration(totalMs), "—"]);
  }

  const ws = XLSX.utils.aoa_to_sheet(aoa);

  // Column widths
  ws["!cols"] = [
    { wch: 18 }, { wch: 26 }, { wch: 14 }, { wch: 16 }, { wch: 16 },
  ];
  // Row heights
  ws["!rows"] = [
    { hpt: 32 }, // company name
    { hpt: 26 }, // report title
    { hpt: 18 }, // date
    { hpt: 8  }, // spacer
    { hpt: 22 }, // header
  ];

  // Merges: rows 0,1,2 span all 5 cols
  ws["!merges"] = [
    { s: { r: 0, c: 0 }, e: { r: 0, c: 4 } },
    { s: { r: 1, c: 0 }, e: { r: 1, c: 4 } },
    { s: { r: 2, c: 0 }, e: { r: 2, c: 4 } },
  ];
  ws["!freeze"] = { xSplit: 0, ySplit: 5 };

  const cols = ["A", "B", "C", "D", "E"];

  // === Row 1: Company name ===
  ws["A1"].s = {
    font: xlFont({ sz: 16, bold: true, color: XL.primaryFg }),
    fill: xlFill(XL.primaryBg),
    alignment: xlAlign("center"),
    border: xlThickBorder(),
  };
  ["B1","C1","D1","E1"].forEach(addr => {
    if (!ws[addr]) ws[addr] = { t: "s", v: "" };
    ws[addr].s = { fill: xlFill(XL.primaryBg), border: xlThickBorder() };
  });

  // === Row 2: Report title ===
  ws["A2"].s = {
    font: xlFont({ sz: 13, bold: true, color: XL.accentFg }),
    fill: xlFill(XL.accentBg),
    alignment: xlAlign("center"),
    border: xlBorder("FFD4890A"),
  };
  ["B2","C2","D2","E2"].forEach(addr => {
    if (!ws[addr]) ws[addr] = { t: "s", v: "" };
    ws[addr].s = { fill: xlFill(XL.accentBg), border: xlBorder("FFD4890A") };
  });

  // === Row 3: Date + Supervisor ===
  ws["A3"].s = {
    font: xlFont({ sz: 10, color: XL.metaFg, italic: true }),
    fill: xlFill(XL.metaBg),
    alignment: xlAlign("center"),
    border: xlBorder(),
  };
  ["B3","C3","D3","E3"].forEach(addr => {
    if (!ws[addr]) ws[addr] = { t: "s", v: "" };
    ws[addr].s = { fill: xlFill(XL.metaBg), border: xlBorder() };
  });

  // === Row 4: spacer ===
  // leave empty

  // === Row 5: Column headers ===
  cols.forEach(col => {
    const addr = col + "5";
    if (!ws[addr]) ws[addr] = { t: "s", v: "" };
    ws[addr].s = {
      font: xlFont({ sz: 11, bold: true, color: XL.primaryFg }),
      fill: xlFill(XL.primaryBg),
      alignment: xlAlign("center"),
      border: xlBorder("FF0E1116"),
    };
  });

  // === Data rows ===
  entries.forEach(([key, v], i) => {
    const [catId] = key.split("::");
    const excelRow = dataStartRow + i; // 1-indexed
    const isEven = i % 2 === 0;
    const rowBg = isEven ? XL.rowEven : XL.rowOdd;
    const bg = catBgColor(catId);
    const fg = catFgColor(catId);

    cols.forEach((col, ci) => {
      const addr = col + excelRow;
      if (!ws[addr]) ws[addr] = { t: "s", v: "" };
      const isCatCol = ci === 0;
      ws[addr].s = {
        font: xlFont({
          sz: 11,
          bold: isCatCol,
          color: isCatCol ? fg : "FF222222",
        }),
        fill: xlFill(isCatCol ? bg : rowBg),
        alignment: xlAlign(ci >= 2 ? "center" : "right"),
        border: xlBorder(),
      };
    });
  });

  // Empty note row if no data
  if (entries.length === 0) {
    const addr = "A" + dataStartRow;
    if (ws[addr]) ws[addr].s = {
      font: xlFont({ sz: 11, italic: true, color: XL.metaFg }),
      fill: xlFill(XL.rowEven),
      alignment: xlAlign("center"),
      border: xlBorder(),
    };
  }

  // === Total row (last row) ===
  if (entries.length > 0) {
    const totalRowExcel = dataStartRow + entries.length + 1; // +1 for spacer
    cols.forEach((col, ci) => {
      const addr = col + totalRowExcel;
      if (!ws[addr]) ws[addr] = { t: "s", v: "" };
      ws[addr].s = {
        font: xlFont({ sz: 11, bold: true, color: XL.totalFg }),
        fill: xlFill(XL.totalBg),
        alignment: xlAlign(ci >= 2 ? "center" : "right"),
        border: xlBorder("FF222222"),
      };
    });
  }

  return ws;
}

/* ----------------------------------------------------------------
   Build Day Timeline — merges work sessions + permits + unauthorized
   absences + overtime into a single chronological sequence
   (من أول نشاط لآخر نشاط في اليوم)

   أي جزء من جلسة عمل يقع بعد نهاية الدوام الرسمي (٤ وربع) يُقسَّم
   ويُعلَّم كـ "إضافي" تلقائيًا. كما تُضاف سجلات الوقت الإضافي اليدوية
   التي يضيفها المشرف (لأسباب غير الشغل المعتاد).
---------------------------------------------------------------- */
function buildDayTimeline(techSessions, techPermits, categories, techAbsences = [], techOvertimes = []) {
  function categoryOf(id) { return categories.find((c) => c.id === id); }
  function stageName(catId, stageId) {
    const c = categoryOf(catId);
    return c ? c.stages[stageId] : "";
  }
  const items = [];
  techSessions.forEach((s) => {
    const boundary = workEndBoundaryForTs(s.start);
    const catName = categoryOf(s.categoryId)?.name || "";
    const label = stageName(s.categoryId, s.stageId);
    if (s.end <= boundary) {
      // كله في وقت الدوام الرسمي
      items.push({ kind: "work", start: s.start, end: s.end, catId: s.categoryId, catName, label, isOvertime: false });
    } else if (s.start >= boundary) {
      // كله بعد نهاية الدوام = إضافي بالكامل
      items.push({ kind: "work", start: s.start, end: s.end, catId: s.categoryId, catName, label, isOvertime: true });
    } else {
      // الجلسة عدّت حاجز نهاية الدوام: نقسّمها لجزء عادي وجزء إضافي
      items.push({ kind: "work", start: s.start, end: boundary, catId: s.categoryId, catName, label, isOvertime: false });
      items.push({ kind: "work", start: boundary, end: s.end, catId: s.categoryId, catName, label, isOvertime: true });
    }
  });
  techPermits.forEach((p) => {
    const { start, end } = permitWindow(p);
    items.push({
      kind: isShortPermit(p.type) ? "break" : "permit",
      start,
      end,
      label: p.type,
      amount: p.amount,
    });
  });
  (techAbsences || []).forEach((a) => {
    items.push({
      kind: "absence",
      start: a.start,
      end: a.end != null ? a.end : Date.now(),
      label: "خروج بدون إذن",
    });
  });
  (techOvertimes || []).forEach((o) => {
    const start = o.createdAt || Date.now();
    const end = start + (Number(o.hours) || 0) * 3600000;
    items.push({
      kind: "overtime-manual",
      start,
      end,
      label: o.reason ? `وقت إضافي — ${o.reason}` : "وقت إضافي (يدوي)",
      amount: o.hours,
    });
  });
  items.sort((a, b) => a.start - b.start);
  return items;
}

/* ----------------------------------------------------------------
   Build Daily Report Sheet  (تقرير يومي)
---------------------------------------------------------------- */
function buildDailySheet(tech, todaySessions, todayPermits, categories, supervisorName, todayLeave, todayAbsences = [], todayOvertimes = []) {
  const timeline = buildDayTimeline(todaySessions, todayPermits, categories, todayAbsences, todayOvertimes);

  const workMs = timeline.filter((i) => i.kind === "work" && !i.isOvertime).reduce((s, x) => s + (x.end - x.start), 0);
  const overtimeMs = timeline
    .filter((i) => (i.kind === "work" && i.isOvertime) || i.kind === "overtime-manual")
    .reduce((s, x) => s + (x.end - x.start), 0);
  const breakPermits = todayPermits.filter((p) => isShortPermit(p.type));
  const breakMin = breakPermits.reduce((s, p) => s + (Number(p.amount) || 0), 0);
  const absenceMs = (todayAbsences || []).reduce((s, a) => s + ((a.end || Date.now()) - a.start), 0);

  const checkIn = timeline.length > 0 ? fmtTimeOnly(timeline[0].start) : "—";
  const checkOut = timeline.length > 0 ? fmtTimeOnly(timeline[timeline.length - 1].end) : "—";

  const aoa = [];
  aoa.push([COMPANY_NAME, "", "", "", ""]);
  aoa.push([`التقرير اليومي للفني: ${tech.name}`, "", "", "", ""]);
  aoa.push([`التاريخ: ${todayISO()}    —    المشرف: ${supervisorName || "—"}`, "", "", "", ""]);
  aoa.push([
    todayLeave
      ? `الحالة: في إجازة اليوم (${todayLeave.type})`
      : `الحضور: ${checkIn}    —    الانصراف: ${checkOut}    —    إجمالي العمل: ${fmtDuration(workMs)}`,
    "",
    "",
    todayLeave ? "" : `استراحات: ${breakMin} دقيقة  —  إضافي: ${fmtDuration(overtimeMs)}  —  خروج بدون إذن: ${fmtDuration(absenceMs)}`,
    "",
  ]);
  aoa.push(["", "", "", "", ""]);
  aoa.push(["النوع", "التفاصيل", "من", "إلى", "المدة"]);

  const dataStart = 7;

  if (todayLeave) {
    aoa.push([
      "إجازة",
      `${todayLeave.type} (من ${todayLeave.from} إلى ${todayLeave.to})`,
      "—",
      "—",
      "—",
    ]);
  }

  timeline.forEach((item) => {
    if (item.kind === "work") {
      aoa.push([
        item.isOvertime ? "عمل إضافي" : "عمل",
        `${item.catName} — ${item.label}`,
        fmtTimeOnly(item.start),
        fmtTimeOnly(item.end),
        fmtDuration(item.end - item.start),
      ]);
    } else if (item.kind === "break") {
      aoa.push(["استراحة", item.label, fmtTimeOnly(item.start), fmtTimeOnly(item.end), `${item.amount} دقيقة`]);
    } else if (item.kind === "absence") {
      aoa.push(["خروج بدون إذن", item.label, fmtTimeOnly(item.start), fmtTimeOnly(item.end), fmtDuration(item.end - item.start)]);
    } else if (item.kind === "overtime-manual") {
      aoa.push(["إضافي (يدوي)", item.label, fmtTimeOnly(item.start), fmtTimeOnly(item.end), `${item.amount} ساعة`]);
    } else {
      aoa.push(["إذن", item.label, fmtTimeOnly(item.start), fmtTimeOnly(item.end), `${item.amount} ساعة`]);
    }
  });

  if (timeline.length === 0 && !todayLeave) {
    aoa.push(["لا يوجد نشاط مسجل اليوم", "", "", "", ""]);
  } else if (!todayLeave) {
    aoa.push(["", "", "", "", ""]);
    aoa.push(["الإجمالي", `الحضور ${checkIn} — الانصراف ${checkOut} — عمل فعلي ${fmtDuration(workMs)} — إضافي ${fmtDuration(overtimeMs)}`, "", `استراحات: ${breakMin} د — خروج بدون إذن: ${fmtDuration(absenceMs)}`, ""]);
  }

  const ws = XLSX.utils.aoa_to_sheet(aoa);
  ws["!cols"] = [{ wch: 14 }, { wch: 32 }, { wch: 12 }, { wch: 12 }, { wch: 20 }];
  ws["!rows"] = [{ hpt: 32 }, { hpt: 26 }, { hpt: 18 }, { hpt: 20 }, { hpt: 8 }, { hpt: 22 }];
  ws["!merges"] = [
    { s: { r: 0, c: 0 }, e: { r: 0, c: 4 } },
    { s: { r: 1, c: 0 }, e: { r: 1, c: 4 } },
    { s: { r: 2, c: 0 }, e: { r: 2, c: 4 } },
    { s: { r: 3, c: 0 }, e: { r: 3, c: 2 } },
    { s: { r: 3, c: 3 }, e: { r: 3, c: 4 } },
  ];
  ws["!freeze"] = { xSplit: 0, ySplit: 6 };

  const cols = ["A", "B", "C", "D", "E"];

  // Row 1: company name
  ws["A1"].s = {
    font: xlFont({ sz: 16, bold: true, color: XL.primaryFg }),
    fill: xlFill(XL.primaryBg),
    alignment: xlAlign("center"),
    border: xlThickBorder(),
  };
  ["B1","C1","D1","E1"].forEach(addr => {
    if (!ws[addr]) ws[addr] = { t: "s", v: "" };
    ws[addr].s = { fill: xlFill(XL.primaryBg), border: xlThickBorder() };
  });

  // Row 2: title
  ws["A2"].s = {
    font: xlFont({ sz: 13, bold: true, color: XL.accentFg }),
    fill: xlFill(XL.accentBg),
    alignment: xlAlign("center"),
    border: xlBorder("FFD4890A"),
  };
  ["B2","C2","D2","E2"].forEach(addr => {
    if (!ws[addr]) ws[addr] = { t: "s", v: "" };
    ws[addr].s = { fill: xlFill(XL.accentBg), border: xlBorder("FFD4890A") };
  });

  // Row 3: date + supervisor
  ws["A3"].s = {
    font: xlFont({ sz: 10, italic: true, color: XL.metaFg }),
    fill: xlFill(XL.metaBg),
    alignment: xlAlign("center"),
    border: xlBorder(),
  };
  ["B3","C3","D3","E3"].forEach(addr => {
    if (!ws[addr]) ws[addr] = { t: "s", v: "" };
    ws[addr].s = { fill: xlFill(XL.metaBg), border: xlBorder() };
  });

  // Row 4: summary stats
  const summaryStyle = {
    font: xlFont({ sz: 11, bold: true, color: todayLeave ? "FF7A3500" : "FF1A237E" }),
    fill: xlFill(todayLeave ? "FFFFE0B2" : "FFE8EAF6"),
    alignment: xlAlign("center"),
    border: xlBorder(todayLeave ? "FFD4890A" : "FF9FA8DA"),
  };
  ["A4","B4","C4","D4","E4"].forEach(addr => {
    if (!ws[addr]) ws[addr] = { t: "s", v: "" };
    ws[addr].s = summaryStyle;
  });

  // Row 6: headers
  cols.forEach(col => {
    const addr = col + "6";
    if (!ws[addr]) ws[addr] = { t: "s", v: "" };
    ws[addr].s = {
      font: xlFont({ sz: 11, bold: true, color: XL.primaryFg }),
      fill: xlFill(XL.primaryBg),
      alignment: xlAlign("center"),
      border: xlBorder(),
    };
  });

  // Data rows
  const allRows = [
    ...(todayLeave ? [{ kind: "leave" }] : []),
    ...timeline.map((item) => ({ kind: item.kind, catId: item.catId, isOvertime: item.isOvertime })),
  ];

  allRows.forEach((row, i) => {
    const excelRow = dataStart + i;
    const isEven = i % 2 === 0;
    const rowBg = isEven ? XL.rowEven : XL.rowOdd;

    let typeBg = rowBg, typeFg = "FF222222";
    if (row.kind === "work" && row.isOvertime) {
      typeBg = XL.overtimeBg;
      typeFg = XL.overtimeFg;
    } else if (row.kind === "work") {
      typeBg = catBgColor(row.catId);
      typeFg = catFgColor(row.catId);
    } else if (row.kind === "break") {
      typeBg = "FFFFE8E8";
      typeFg = "FF9B1C14";
    } else if (row.kind === "leave") {
      typeBg = "FFFFE0B2";
      typeFg = "FF7A3500";
    } else if (row.kind === "absence") {
      typeBg = "FFFFCDD2";
      typeFg = "FFB71C1C";
    } else if (row.kind === "overtime-manual") {
      typeBg = XL.overtimeBg;
      typeFg = XL.overtimeFg;
    } else {
      typeBg = "FFE8F5E9";
      typeFg = "FF1B5E20";
    }

    cols.forEach((col, ci) => {
      const addr = col + excelRow;
      if (!ws[addr]) ws[addr] = { t: "s", v: "" };
      ws[addr].s = {
        font: xlFont({ sz: 11, bold: ci === 0, color: ci === 0 ? typeFg : "FF222222" }),
        fill: xlFill(ci === 0 ? typeBg : rowBg),
        alignment: xlAlign(ci >= 2 ? "center" : "right"),
        border: xlBorder(),
      };
    });
  });

  // Total row
  if (allRows.length > 0 && !todayLeave) {
    const totalRow = dataStart + allRows.length + 1;
    cols.forEach((col, ci) => {
      const addr = col + totalRow;
      if (!ws[addr]) ws[addr] = { t: "s", v: "" };
      ws[addr].s = {
        font: xlFont({ sz: 11, bold: true, color: XL.totalFg }),
        fill: xlFill(XL.totalBg),
        alignment: xlAlign(ci >= 2 ? "center" : "right"),
        border: xlBorder("FF222222"),
      };
    });
  }

  return ws;
}

/* ----------------------------------------------------------------
   Build the combined "all technicians" daily print document
   (تقرير يومي شامل لجميع الفنيين — يُطبع للمشرف ليرسله لمدير المصنع)
---------------------------------------------------------------- */
function buildCombinedDailyDoc(technicians, sessions, permits, leaves, absences, categories, supervisorName, overtimes = []) {
  const today = todayISO();

  const techReports = technicians.map((t) => {
    const todaySessions = sessions
      .filter((s) => s.techId === t.id && isToday(s.start))
      .sort((a, b) => a.start - b.start);
    const todayPermits = permits.filter((p) => p.techId === t.id && p.date === today);
    const todayAbsences = absences.filter((a) => a.techId === t.id && isToday(a.start));
    const todayOvertimes = overtimes.filter((o) => o.techId === t.id && o.date === today);
    const todayLeave = leaves.find((l) => l.techId === t.id && l.from <= today && l.to >= today);

    const timeline = buildDayTimeline(todaySessions, todayPermits, categories, todayAbsences, todayOvertimes);
    const workTotal = timeline.filter((i) => i.kind === "work" && !i.isOvertime).reduce((s, x) => s + (x.end - x.start), 0);
    const overtimeTotal = timeline
      .filter((i) => (i.kind === "work" && i.isOvertime) || i.kind === "overtime-manual")
      .reduce((s, x) => s + (x.end - x.start), 0);
    const absenceTotal = todayAbsences.reduce((s, a) => s + ((a.end || Date.now()) - a.start), 0);
    const checkIn = timeline.length > 0 ? fmtTimeOnly(timeline[0].start) : null;
    const checkOut = timeline.length > 0 ? fmtTimeOnly(timeline[timeline.length - 1].end) : null;

    return {
      techName: t.name,
      leave: todayLeave ? { type: todayLeave.type, from: todayLeave.from, to: todayLeave.to } : null,
      checkIn,
      checkOut,
      workTotal: fmtDuration(workTotal),
      hasAbsence: todayAbsences.length > 0,
      absenceTotal: fmtDuration(absenceTotal),
      hasOvertime: overtimeTotal > 0,
      overtimeTotal: fmtDuration(overtimeTotal),
      hasActivity: timeline.length > 0,
      timeline: timeline.map((item) => ({
        type: item.kind === "work" ? (item.isOvertime ? "عمل إضافي" : "عمل") : item.kind === "break" ? "استراحة" : item.kind === "absence" ? "خروج بدون إذن" : item.kind === "overtime-manual" ? "إضافي (يدوي)" : "إذن",
        detail: item.kind === "work" ? `${item.catName} — ${item.label}` : item.label,
        from: fmtTimeOnly(item.start),
        to: fmtTimeOnly(item.end),
        dur: item.kind === "work"
          ? fmtDuration(item.end - item.start)
          : item.kind === "break"
            ? `${item.amount} دقيقة`
            : item.kind === "absence"
              ? fmtDuration(item.end - item.start)
              : item.kind === "overtime-manual"
                ? `${item.amount} ساعة`
                : `${item.amount} ساعة`,
        isAbsence: item.kind === "absence",
        isOvertime: (item.kind === "work" && item.isOvertime) || item.kind === "overtime-manual",
      })),
    };
  });

  return { kind: "daily-all", date: today, supervisorName, techReports };
}

/* ---------------------------------------------------------------------
   التطبيق
--------------------------------------------------------------------- */
const App = () => {
  const [technicians] = useState(initialTechnicians);
  const [supervisors] = useState(initialSupervisors);
  const [categories] = useState(initialCategories);

  const [activeTimers, setActiveTimers] = useState(() => loadFromStorage(STORAGE_KEYS.activeTimers, []));
  const [sessions, setSessions] = useState(() => loadFromStorage(STORAGE_KEYS.sessions, []));
  const [permits, setPermits] = useState(() => loadFromStorage(STORAGE_KEYS.permits, []));
  const [leaves, setLeaves] = useState(() => loadFromStorage(STORAGE_KEYS.leaves, []));
  const [activeAbsences, setActiveAbsences] = useState(() => loadFromStorage(STORAGE_KEYS.activeAbsences, []));
  const [absences, setAbsences] = useState(() => loadFromStorage(STORAGE_KEYS.absences, []));
  const [overtimes, setOvertimes] = useState(() => loadFromStorage(STORAGE_KEYS.overtimes, []));
  const [hrNotes, setHrNotes] = useState(() => loadFromStorage(STORAGE_KEYS.hrNotes, []));
  const [incidents, setIncidents] = useState(() => loadFromStorage(STORAGE_KEYS.incidents, []));
  const [superviseAll, setSuperviseAll] = useState(() => loadFromStorage(STORAGE_KEYS.superviseAll, false));

  const [tab, setTab] = useState("monitor");
  const [now, setNow] = useState(Date.now());
  const [currentSupervisor, setCurrentSupervisor] = useState(supervisors[0].id);

  const [printDoc, setPrintDoc] = useState(null);
  const printRef = useRef(null);

  useEffect(() => { saveToStorage(STORAGE_KEYS.sessions, sessions); }, [sessions]);
  useEffect(() => { saveToStorage(STORAGE_KEYS.permits, permits); }, [permits]);
  useEffect(() => { saveToStorage(STORAGE_KEYS.leaves, leaves); }, [leaves]);
  useEffect(() => { saveToStorage(STORAGE_KEYS.activeTimers, activeTimers); }, [activeTimers]);
  useEffect(() => { saveToStorage(STORAGE_KEYS.activeAbsences, activeAbsences); }, [activeAbsences]);
  useEffect(() => { saveToStorage(STORAGE_KEYS.absences, absences); }, [absences]);
  useEffect(() => { saveToStorage(STORAGE_KEYS.overtimes, overtimes); }, [overtimes]);
  useEffect(() => { saveToStorage(STORAGE_KEYS.hrNotes, hrNotes); }, [hrNotes]);
  useEffect(() => { saveToStorage(STORAGE_KEYS.incidents, incidents); }, [incidents]);
  useEffect(() => { saveToStorage(STORAGE_KEYS.superviseAll, superviseAll); }, [superviseAll]);

  useEffect(() => {
    if (activeTimers.length === 0 && activeAbsences.length === 0) return;
    const t = setInterval(() => setNow(Date.now()), 1000);
    return () => clearInterval(t);
  }, [activeTimers.length, activeAbsences.length]);

  // نضمن إن الساعة "now" بتتحدّث كل دقيقة حتى لو مفيش تايمرات شغالة
  // (عشان حالة "في إذن الآن" تظهر/تختفي في وقتها في لوحة المتابعة)
  useEffect(() => {
    const t = setInterval(() => setNow(Date.now()), 30000);
    return () => clearInterval(t);
  }, []);

  // Print: instead of window.print(), we do it silently via hidden iframe
  useEffect(() => {
    if (printDoc) {
      const t = setTimeout(() => window.print(), 80);
      return () => clearTimeout(t);
    }
  }, [printDoc]);

  const supervisorName = supervisors.find((s) => s.id === currentSupervisor)?.name || "";
  const currentSupervisorTeam = supervisors.find((s) => s.id === currentSupervisor)?.team;

  // لوحة المتابعة فقط: كل مشرف بيشوف فريقه الافتراضي (رجالة/بنات)،
  // إلا لو فعّل "الإشراف على الكل" (مثلاً المشرف التاني غايب اليوم)
  const monitorTechnicians = superviseAll
    ? technicians
    : technicians.filter((t) => t.team === currentSupervisorTeam);

  /* -------------------- منطق المؤقتات -------------------- */
  function busyTechIds() {
    return new Set(activeTimers.map((a) => a.techId));
  }
  function awayTechIds() {
    return new Set(activeAbsences.map((a) => a.techId));
  }
  function startSession(techId, categoryId, stageId) {
    if (busyTechIds().has(techId) || awayTechIds().has(techId)) return;
    setActiveTimers((p) => [...p, { id: uid(), techId, categoryId, stageId, start: Date.now() }]);
  }
  function stopSession(timerId) {
    const at = activeTimers.find((a) => a.id === timerId);
    if (!at) return;
    setSessions((p) => [...p, { ...at, end: Date.now() }]);
    setActiveTimers((p) => p.filter((a) => a.id !== timerId));
  }
  function cancelSession(timerId) {
    setActiveTimers((p) => p.filter((a) => a.id !== timerId));
  }

  /* -------------------- منطق الخروج بدون إذن -------------------- */
  function startAbsence(techId) {
    // الفني ممكن يخرج بدون إذن أثناء ما هو شغال على مرحلة (تايمر الشغل فاضل شغال زي ما هو)
    if (awayTechIds().has(techId)) return;
    setActiveAbsences((p) => [...p, { id: uid(), techId, start: Date.now() }]);
  }
  function endAbsence(absenceId) {
    const a = activeAbsences.find((x) => x.id === absenceId);
    if (!a) return;
    setAbsences((p) => [...p, { ...a, end: Date.now() }]);
    setActiveAbsences((p) => p.filter((x) => x.id !== absenceId));
  }
  function cancelAbsence(absenceId) {
    setActiveAbsences((p) => p.filter((x) => x.id !== absenceId));
  }

  /* -------------------- بدء يوم عمل جديد (تصفير بيانات اليوم) -------------------- */
  function startNewDay() {
    const sure1 = window.confirm(
      "هل أنت متأكد أنك تريد بدء يوم عمل جديد؟\n\nسيتم مسح كل سجلات اليوم (الحضور والانصراف، المراحل، الأذونات، حالات الخروج بدون إذن، والوقت الإضافي) لكل الفنيين نهائيًا من هذا الجهاز.\n\nالإجازات المسجّلة لن تُحذف.\n\nتأكد أنك قمت بتصدير أو طباعة كل التقارير المطلوبة قبل المتابعة."
    );
    if (!sure1) return;
    const sure2 = window.confirm("تأكيد أخير: هذا الإجراء لا يمكن التراجع عنه. متابعة؟");
    if (!sure2) return;

    setSessions([]);
    setPermits([]);
    setActiveTimers([]);
    setAbsences([]);
    setActiveAbsences([]);
    setOvertimes([]);
    // ملاحظة: الإجازات (leaves) مش بتتمسح لأنها بتمتد لفترات مستقبلية
  }

  /* -------------------- إحصائيات -------------------- */
  const statsByTech = useMemo(() => {
    const map = {};
    technicians.forEach((t) => (map[t.id] = {}));
    sessions.forEach((s) => {
      const key = `${s.categoryId}::${s.stageId}`;
      map[s.techId] = map[s.techId] || {};
      if (!map[s.techId][key]) map[s.techId][key] = { count: 0, total: 0 };
      map[s.techId][key].count += 1;
      map[s.techId][key].total += s.end - s.start;
    });
    return map;
  }, [sessions, technicians]);

  function categoryOf(id) { return categories.find((c) => c.id === id); }
  function stageName(catId, stageId) {
    const c = categoryOf(catId);
    return c ? c.stages[stageId] : "";
  }

  function leaveForTechToday(techId) {
    const today = todayISO();
    return leaves.find((l) => l.techId === techId && l.from <= today && l.to >= today);
  }

  /* -------------------- تصدير Excel -------------------- */
  function exportExcel(techId) {
    const tech = technicians.find((t) => t.id === techId);
    const ws = buildTechSheet(tech, statsByTech[techId] || {}, categories, supervisorName);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "تقرير الأداء");
    XLSX.writeFile(wb, `تقرير-${tech.name}-${todayISO()}.xlsx`);
  }

  function exportExcelAll() {
    const wb = XLSX.utils.book_new();
    technicians.forEach((t) => {
      const ws = buildTechSheet(t, statsByTech[t.id] || {}, categories, supervisorName);
      XLSX.utils.book_append_sheet(wb, ws, t.name.slice(0, 28));
    });
    XLSX.writeFile(wb, `تقرير-شامل-${todayISO()}.xlsx`);
  }

  function exportDailyExcel(techId) {
    const tech = technicians.find((t) => t.id === techId);
    const todaySessions = sessions
      .filter((s) => s.techId === techId && isToday(s.start))
      .sort((a, b) => a.start - b.start);
    const todayPermits = permits.filter((p) => p.techId === techId && p.date === todayISO());
    const todayAbsences = absences.filter((a) => a.techId === techId && isToday(a.start));
    const todayOvertimes = overtimes.filter((o) => o.techId === techId && o.date === todayISO());
    const todayLeave = leaveForTechToday(techId);
    const ws = buildDailySheet(tech, todaySessions, todayPermits, categories, supervisorName, todayLeave, todayAbsences, todayOvertimes);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "تقرير اليوم");
    XLSX.writeFile(wb, `تقرير-يومي-${tech.name}-${todayISO()}.xlsx`);
  }

  function exportDailyExcelAll() {
    const wb = XLSX.utils.book_new();
    technicians.forEach((t) => {
      const todaySessions = sessions
        .filter((s) => s.techId === t.id && isToday(s.start))
        .sort((a, b) => a.start - b.start);
      const todayPermits = permits.filter((p) => p.techId === t.id && p.date === todayISO());
      const todayAbsences = absences.filter((a) => a.techId === t.id && isToday(a.start));
      const todayOvertimes = overtimes.filter((o) => o.techId === t.id && o.date === todayISO());
      const todayLeave = leaveForTechToday(t.id);
      const ws = buildDailySheet(t, todaySessions, todayPermits, categories, supervisorName, todayLeave, todayAbsences, todayOvertimes);
      XLSX.utils.book_append_sheet(wb, ws, t.name.slice(0, 28));
    });
    XLSX.writeFile(wb, `تقرير-يومي-شامل-${todayISO()}.xlsx`);
  }

  /* -------------------- واجهات -------------------- */
  return (
    <div dir="rtl" className="app-root" style={styles.root}>
      <style>{FONT_IMPORT}</style>
      {/* Print CSS: only show print area when printing */}
      <style media="print">{PRINT_CSS}</style>

      <div className="no-print" style={{ display: "flex", minHeight: "100vh" }}>
        {/* الشريط الجانبي */}
        <aside style={styles.sidebar}>
          <div style={styles.brand}>
            <div style={styles.brandMark}>
              <img src={COMPANY_LOGO} alt="شعار المصنع" style={styles.logoImg}
                onError={(e) => { e.target.style.display = "none"; }} />
            </div>
            <div>
              <div style={styles.brandTitle}>{COMPANY_NAME}</div>
              <div style={styles.brandSub}>إدارة فنيي الكاميرات — غرفة المراقبة</div>
            </div>
          </div>

          <nav style={{ marginTop: 28, display: "flex", flexDirection: "column", gap: 6 }}>
            <NavItem icon={<LayoutGrid size={17} />} label="لوحة المتابعة" active={tab === "monitor"} onClick={() => setTab("monitor")} />
            <NavItem icon={<ListChecks size={17} />} label="السجلات والتقارير" active={tab === "records"} onClick={() => setTab("records")} />
            <NavItem icon={<BarChart3 size={17} />} label="تقرير اليوم" active={tab === "daily"} onClick={() => setTab("daily")} />
            <NavItem icon={<FileText size={17} />} label="الأذونات" active={tab === "permits"} onClick={() => setTab("permits")} />
            <NavItem icon={<AlertTriangle size={17} />} label="الخروج بدون إذن" active={tab === "absences"} onClick={() => setTab("absences")} />
            <NavItem icon={<Clock size={17} />} label="الوقت الإضافي" active={tab === "overtime"} onClick={() => setTab("overtime")} />
            <NavItem icon={<CalendarDays size={17} />} label="الإجازات" active={tab === "leaves"} onClick={() => setTab("leaves")} />
            <NavItem icon={<Users size={17} />} label="ملاحظات وتقارير للإدارة" active={tab === "hrnotes"} onClick={() => setTab("hrnotes")} />
            <NavItem icon={<UserCircle2 size={17} />} label="الوقائع والمخالفات" active={tab === "incidents"} onClick={() => setTab("incidents")} />
          </nav>

          <div style={{ marginTop: "auto", paddingTop: 20, borderTop: "1px solid " + C.border, display: "flex", flexDirection: "column", gap: 14 }}>
            <div>
              <div style={styles.smallLabel}>المشرف الحالي</div>
              <div style={{ position: "relative" }}>
                <ShieldCheck size={15} color={C.accent} style={{ position: "absolute", right: 10, top: 11 }} />
                <select value={currentSupervisor} onChange={(e) => setCurrentSupervisor(e.target.value)} style={styles.select2}>
                  {supervisors.map((s) => <option key={s.id} value={s.id}>{s.name}</option>)}
                </select>
              </div>
              <div style={{ fontSize: 10.5, color: C.textDim, marginTop: 5 }}>
                فريقك الافتراضي: {TEAM_LABEL[currentSupervisorTeam] || "—"}
              </div>
              <label style={styles.checkboxRow}>
                <input type="checkbox" checked={superviseAll} onChange={(e) => setSuperviseAll(e.target.checked)} />
                <span>الإشراف على كل الفنيين اليوم (تغطية غياب)</span>
              </label>
            </div>
            <button style={styles.btnNewDay} onClick={startNewDay}>
              <Undo2 size={14} /> بدء يوم عمل جديد (تصفير)
            </button>
          </div>
        </aside>

        {/* المحتوى */}
        <main style={styles.main}>
          <Header activeTimers={activeTimers} activeAbsences={activeAbsences} now={now} technicians={technicians} categoryOf={categoryOf} stageName={stageName} />

          {tab === "monitor" && (
            <MonitorTab
              technicians={monitorTechnicians} categories={categories}
              activeTimers={activeTimers} now={now}
              busyTechIds={busyTechIds()}
              onStart={startSession} onStop={stopSession} onCancel={cancelSession}
              statsByTech={statsByTech} categoryOf={categoryOf} stageName={stageName}
              leaveForTechToday={leaveForTechToday}
              permits={permits}
              activeAbsences={activeAbsences}
              awayTechIds={awayTechIds()}
              onStartAbsence={startAbsence} onEndAbsence={endAbsence} onCancelAbsence={cancelAbsence}
            />
          )}

          {tab === "records" && (
            <RecordsTab
              technicians={technicians} categories={categories} statsByTech={statsByTech}
              onExport={exportExcel} onExportAll={exportExcelAll}
            />
          )}

          {tab === "daily" && (
            <DailyReportTab
              technicians={technicians} categories={categories}
              sessions={sessions} permits={permits} leaves={leaves} absences={absences} overtimes={overtimes}
              categoryOf={categoryOf} stageName={stageName}
              onExport={exportDailyExcel}
              onExportAll={exportDailyExcelAll}
              onPrint={setPrintDoc}
              supervisors={supervisors} currentSupervisor={currentSupervisor}
            />
          )}

          {tab === "permits" && (
            <PermitsTab
              technicians={technicians} supervisors={supervisors} currentSupervisor={currentSupervisor}
              permits={permits} setPermits={setPermits} onPrint={setPrintDoc}
            />
          )}

          {tab === "absences" && (
            <AbsencesTab technicians={technicians} absences={absences} setAbsences={setAbsences} />
          )}

          {tab === "overtime" && (
            <OvertimeTab
              technicians={technicians} supervisors={supervisors} currentSupervisor={currentSupervisor}
              overtimes={overtimes} setOvertimes={setOvertimes}
            />
          )}

          {tab === "leaves" && (
            <LeavesTab
              technicians={technicians} supervisors={supervisors} currentSupervisor={currentSupervisor}
              leaves={leaves} setLeaves={setLeaves} onPrint={setPrintDoc}
            />
          )}

          {tab === "hrnotes" && (
            <HrNotesTab
              technicians={technicians} supervisors={supervisors} currentSupervisor={currentSupervisor}
              hrNotes={hrNotes} setHrNotes={setHrNotes} onPrint={setPrintDoc}
            />
          )}

          {tab === "incidents" && (
            <IncidentsTab
              technicians={technicians} supervisors={supervisors} currentSupervisor={currentSupervisor}
              incidents={incidents} setIncidents={setIncidents} onPrint={setPrintDoc}
            />
          )}
        </main>
      </div>

      {/* منطقة الطباعة — مخفية تمامًا من الشاشة، تظهر فقط عند الطباعة */}
      <div
        id="print-area"
        ref={printRef}
        aria-hidden="true"
        style={{ position: "fixed", top: 0, left: 0, width: 0, height: 0, overflow: "hidden", opacity: 0, pointerEvents: "none" }}
      >
        {printDoc && <PrintDocument doc={printDoc} />}
      </div>
    </div>
  );
};

/* ---------------------------------------------------------------------
   عناصر فرعية
--------------------------------------------------------------------- */
function NavItem({ icon, label, active, onClick }) {
  return (
    <button onClick={onClick} style={{ ...styles.navItem, ...(active ? styles.navItemActive : {}) }}>
      <span style={{ color: active ? C.bg : C.textDim }}>{icon}</span>
      <span>{label}</span>
    </button>
  );
}

function Header({ activeTimers, activeAbsences, now, technicians, categoryOf, stageName }) {
  const [clock, setClock] = useState(new Date());
  useEffect(() => { const t = setInterval(() => setClock(new Date()), 1000); return () => clearInterval(t); }, []);
  return (
    <div style={styles.header}>
      <div>
        <div style={styles.h1}>{COMPANY_NAME} — لوحة إشراف الكاميرات</div>
        <div style={styles.h1Sub}>{fmtDate(clock)} — {fmtClock(clock)}</div>
      </div>
      <div style={styles.recPanel}>
        <div style={styles.recTitle}>
          <CircleDot size={14} color={activeTimers.length ? C.danger : C.textDim} style={activeTimers.length ? { animation: "blink 1.2s infinite" } : {}} />
          مؤقتات نشطة الآن — {activeTimers.length}
        </div>
        <div style={{ display: "flex", gap: 8, flexWrap: "wrap", marginTop: 8 }}>
          {activeTimers.length === 0 && <span style={{ color: C.textDim, fontSize: 13 }}>لا يوجد فنيين يعملون حاليًا</span>}
          {activeTimers.map((a) => {
            const tech = technicians.find((t) => t.id === a.techId);
            const cat = categoryOf(a.categoryId);
            return (
              <div key={a.id} style={{ ...styles.tcChip, borderColor: cat.color }}>
                <span style={{ color: cat.color, fontWeight: 700 }}>{cat.name}</span>
                <span style={{ color: C.text }}>{tech?.name}</span>
                <span style={styles.osd}>{fmtDuration(now - a.start)}</span>
              </div>
            );
          })}
        </div>
        {activeAbsences.length > 0 && (
          <div style={{ display: "flex", gap: 8, flexWrap: "wrap", marginTop: 10, paddingTop: 10, borderTop: `1px dashed ${C.border}` }}>
            <span style={{ fontSize: 11.5, color: C.danger, fontWeight: 700, display: "flex", alignItems: "center", gap: 5 }}>
              <AlertTriangle size={13} /> خارج الصالة بدون إذن الآن:
            </span>
            {activeAbsences.map((a) => {
              const tech = technicians.find((t) => t.id === a.techId);
              return (
                <div key={a.id} style={{ ...styles.tcChip, borderColor: C.danger }}>
                  <span style={{ color: C.danger }}>{tech?.name}</span>
                  <span style={{ ...styles.osd, color: C.danger }}>{fmtDuration(now - a.start)}</span>
                </div>
              );
            })}
          </div>
        )}
      </div>
    </div>
  );
}

function MonitorTab({ technicians, categories, activeTimers, now, busyTechIds, onStart, onStop, onCancel, statsByTech, categoryOf, stageName, leaveForTechToday, permits, activeAbsences, awayTechIds, onStartAbsence, onEndAbsence, onCancelAbsence }) {
  const [sel, setSel] = useState({});

  function update(techId, field, value) {
    setSel((p) => ({ ...p, [techId]: { ...p[techId], [field]: value } }));
  }

  if (technicians.length === 0) {
    return <EmptyNote text="لا يوجد فنيين في فريقك اليوم — فعّل خيار (الإشراف على كل الفنيين) من الشريط الجانبي لو محتاج تغطية غياب" />;
  }

  return (
    <div style={styles.grid}>
      {technicians.map((t) => {
        const busy = busyTechIds.has(t.id);
        const away = awayTechIds.has(t.id);
        const timer = activeTimers.find((a) => a.techId === t.id);
        const absenceTimer = activeAbsences.find((a) => a.techId === t.id);
        const choice = sel[t.id] || { categoryId: categories[0].id, stageId: 0 };
        const cat = categoryOf(choice.categoryId);
        const totalSessions = Object.values(statsByTech[t.id] || {}).reduce((s, v) => s + v.count, 0);
        const todayLeave = leaveForTechToday ? leaveForTechToday(t.id) : null;
        const todayPermit = permits && permits.find((p) => p.techId === t.id && p.date === todayISO() && !isShortPermit(p.type));
        const activePermitInfo = !todayLeave ? activePermitNow(t.id, permits || [], now) : null;

        return (
          <div key={t.id} style={styles.card}>
            <div style={styles.cardTop}>
              <div style={styles.avatar}>{t.name.trim()[0]}</div>
              <div style={{ flex: 1 }}>
                <div style={styles.cardName}>{t.name}</div>
                <div style={styles.cardMeta}>{totalSessions} مرحلة منجزة إجمالًا</div>
              </div>
              {todayLeave
                ? <span style={styles.statusLeave}>في إجازة اليوم</span>
                : activePermitInfo
                  ? <span style={styles.statusPermitActive}>في إذن الآن</span>
                  : (busy && away)
                    ? <span style={styles.statusAway}>يعمل + خارج بدون إذن</span>
                    : away
                      ? <span style={styles.statusAway}>خارج بدون إذن</span>
                      : busy
                        ? <span style={styles.statusBusy}>يعمل الآن</span>
                        : todayPermit
                          ? <span style={styles.statusPermit}>لديه إذن اليوم</span>
                          : <span style={styles.statusFree}>متاح</span>}
            </div>

            {todayLeave ? (
              <div style={{ fontSize: 12.5, color: C.accent, background: "rgba(242,169,59,.1)", border: `1px solid ${C.accent}`, borderRadius: 8, padding: "8px 10px" }}>
                {todayLeave.type} — من {todayLeave.from} إلى {todayLeave.to}
              </div>
            ) : activePermitInfo ? (
              <div style={{ ...styles.timerBox, border: `1px solid ${C.accent2}` }}>
                <div style={{ fontSize: 12, color: C.accent2, display: "flex", alignItems: "center", gap: 5, fontWeight: 700 }}>
                  <FileText size={13} /> {activePermitInfo.permit.type}
                </div>
                <div style={{ fontSize: 13, color: C.text, textAlign: "center" }}>
                  من <b>{fmtTimeOnly(activePermitInfo.start)}</b> إلى <b>{fmtTimeOnly(activePermitInfo.end)}</b>
                </div>
                <div style={{ ...styles.osdBig, color: C.accent2 }}>{fmtDuration(Math.max(0, activePermitInfo.end - now))}</div>
                <div style={{ fontSize: 11, color: C.textDim, textAlign: "center" }}>الوقت المتبقي على انتهاء الإذن</div>
              </div>
            ) : (
              <>
                {busy && (
                  <div style={styles.timerBox}>
                    <div style={{ fontSize: 12, color: C.textDim }}>
                      <span style={{ color: categoryOf(timer.categoryId).color, fontWeight: 700 }}>{categoryOf(timer.categoryId).name}</span>
                      {" — "}{stageName(timer.categoryId, timer.stageId)}
                    </div>
                    <div style={styles.osdBig}>{fmtDuration(now - timer.start)}</div>
                    <div style={{ display: "flex", gap: 8 }}>
                      <button style={styles.btnStop} onClick={() => onStop(timer.id)}><Square size={14} /> إنهاء المرحلة</button>
                      <button style={styles.btnGhostSmall} onClick={() => onCancel(timer.id)}><X size={14} /></button>
                    </div>
                    {!away && (
                      <button style={styles.btnWarnSmall} onClick={() => onStartAbsence(t.id)}>
                        <LogOut size={13} /> خرج بدون إذن أثناء الشغل
                      </button>
                    )}
                  </div>
                )}

                {away && (
                  <div style={{ ...styles.timerBox, border: `1px solid ${C.danger}` }}>
                    <div style={{ fontSize: 12, color: C.danger, display: "flex", alignItems: "center", gap: 5, fontWeight: 700 }}>
                      <AlertTriangle size={13} /> خارج الصالة بدون إذن منذ {fmtTimeOnly(absenceTimer.start)}
                    </div>
                    <div style={{ ...styles.osdBig, color: C.danger }}>{fmtDuration(now - absenceTimer.start)}</div>
                    {busy && (
                      <div style={{ fontSize: 11, color: C.textDim, textAlign: "center" }}>
                        (تايمر المرحلة "{stageName(timer.categoryId, timer.stageId)}" فاضل شغال في الخلفية)
                      </div>
                    )}
                    <div style={{ display: "flex", gap: 8 }}>
                      <button style={{ ...styles.btnStop, background: C.success }} onClick={() => onEndAbsence(absenceTimer.id)}><Undo2 size={14} /> تسجيل العودة</button>
                      <button style={styles.btnGhostSmall} onClick={() => onCancelAbsence(absenceTimer.id)}><X size={14} /></button>
                    </div>
                  </div>
                )}

                {!busy && !away && (
                  <div style={styles.assignBox}>
                    {todayPermit && (
                      <div style={{ fontSize: 11.5, color: C.accent2, marginBottom: 2 }}>
                        ملحوظة: لديه {todayPermit.type} اليوم ({todayPermit.amount} ساعة)
                      </div>
                    )}
                    <select value={choice.categoryId} onChange={(e) => update(t.id, "categoryId", e.target.value)} style={styles.select}>
                      {categories.map((c) => <option key={c.id} value={c.id}>{c.name}</option>)}
                    </select>
                    <select value={choice.stageId} onChange={(e) => update(t.id, "stageId", Number(e.target.value))} style={styles.select}>
                      {cat.stages.map((s, i) => <option key={i} value={i}>{s}</option>)}
                    </select>
                    <button style={styles.btnStart} onClick={() => onStart(t.id, choice.categoryId, choice.stageId ?? 0)}>
                      <Play size={14} /> بدء المرحلة
                    </button>
                    <button style={styles.btnWarnSmall} onClick={() => onStartAbsence(t.id)}>
                      <LogOut size={13} /> تسجيل خروج بدون إذن
                    </button>
                  </div>
                )}
              </>
            )}
          </div>
        );
      })}
    </div>
  );
}

function RecordsTab({ technicians, categories, statsByTech, onExport, onExportAll }) {
  function categoryOf(id) { return categories.find((c) => c.id === id); }
  return (
    <div>
      <div style={styles.sectionHead}>
        <div style={styles.h2}>سجلات الأداء حسب الفني</div>
        <button style={styles.btnPrimary} onClick={onExportAll}><FileSpreadsheet size={15} /> تصدير تقرير شامل Excel</button>
      </div>

      <div style={{ display: "flex", flexDirection: "column", gap: 14 }}>
        {technicians.map((t) => {
          const data = statsByTech[t.id] || {};
          const entries = Object.entries(data);
          const totalCount = entries.reduce((s, [, v]) => s + v.count, 0);
          const totalTime = entries.reduce((s, [, v]) => s + v.total, 0);
          return (
            <div key={t.id} style={styles.recordCard}>
              <div style={styles.recordHead}>
                <div style={styles.avatar}>{t.name.trim()[0]}</div>
                <div style={{ flex: 1 }}>
                  <div style={styles.cardName}>{t.name}</div>
                  <div style={styles.cardMeta}>{totalCount} مرحلة — إجمالي {fmtDuration(totalTime)}</div>
                </div>
                <button style={styles.btnGhost} onClick={() => onExport(t.id)}><Download size={14} /> Excel</button>
              </div>
              {entries.length > 0 && (
                <table style={styles.table}>
                  <thead>
                    <tr>
                      <th style={styles.th}>الفئة</th>
                      <th style={styles.th}>المرحلة</th>
                      <th style={styles.th}>عدد المرات</th>
                      <th style={styles.th}>إجمالي الوقت</th>
                      <th style={styles.th}>متوسط الوقت</th>
                    </tr>
                  </thead>
                  <tbody>
                    {entries.map(([key, v]) => {
                      const [catId, stageId] = key.split("::");
                      const cat = categoryOf(catId);
                      return (
                        <tr key={key}>
                          <td style={{ ...styles.td, color: cat.color, fontWeight: 700 }}>{cat.name}</td>
                          <td style={styles.td}>{cat.stages[Number(stageId)]}</td>
                          <td style={styles.td}>{v.count}</td>
                          <td style={{ ...styles.td, fontFamily: "IBM Plex Mono, monospace" }}>{fmtDuration(v.total)}</td>
                          <td style={{ ...styles.td, fontFamily: "IBM Plex Mono, monospace" }}>{fmtDuration(v.total / v.count)}</td>
                        </tr>
                      );
                    })}
                  </tbody>
                </table>
              )}
            </div>
          );
        })}
      </div>
    </div>
  );
}

function DailyReportTab({ technicians, categories, sessions, permits, leaves, absences, overtimes, categoryOf, stageName, onExport, onExportAll, onPrint, supervisors, currentSupervisor }) {
  return (
    <div>
      <div style={styles.sectionHead}>
        <div style={styles.h2}>تقرير اليوم — {todayISO()}</div>
        <div style={{ display: "flex", gap: 8 }}>
          <button style={styles.btnGhost} onClick={onExportAll}><FileSpreadsheet size={14} /> Excel شامل (كل الفنيين)</button>
          <button
            style={styles.btnPrimary}
            onClick={() => onPrint(buildCombinedDailyDoc(
              technicians, sessions, permits, leaves, absences, categories,
              supervisors.find((s) => s.id === currentSupervisor)?.name,
              overtimes
            ))}
          >
            <Printer size={15} /> طباعة تقرير شامل لجميع الفنيين (PDF)
          </button>
        </div>
      </div>
      <div style={{ display: "flex", flexDirection: "column", gap: 14 }}>
        {technicians.map((t) => {
          const today = todayISO();
          const todaySessions = sessions
            .filter((s) => s.techId === t.id && isToday(s.start))
            .sort((a, b) => a.start - b.start);
          const todayPermits = permits.filter((p) => p.techId === t.id && p.date === today);
          const todayAbsences = absences.filter((a) => a.techId === t.id && isToday(a.start));
          const todayOvertimes = overtimes.filter((o) => o.techId === t.id && o.date === today);
          const todayLeave = leaves.find((l) => l.techId === t.id && l.from <= today && l.to >= today);
          const breakPermits = todayPermits.filter((p) => isShortPermit(p.type));
          const otherPermits = todayPermits.filter((p) => !isShortPermit(p.type));

          const breakTotalMs = breakPermits.reduce((s, p) => s + (Number(p.amount) || 0) * 60000, 0);
          const absenceTotalMs = todayAbsences.reduce((s, a) => s + ((a.end || Date.now()) - a.start), 0);

          const timeline = buildDayTimeline(todaySessions, todayPermits, categories, todayAbsences, todayOvertimes);
          const workTotal = timeline.filter((i) => i.kind === "work" && !i.isOvertime).reduce((s, x) => s + (x.end - x.start), 0);
          const overtimeTotalMs = timeline
            .filter((i) => (i.kind === "work" && i.isOvertime) || i.kind === "overtime-manual")
            .reduce((s, x) => s + (x.end - x.start), 0);
          const checkIn = timeline.length > 0 ? fmtTimeOnly(timeline[0].start) : null;
          const checkOut = timeline.length > 0 ? fmtTimeOnly(timeline[timeline.length - 1].end) : null;

          const hasAnything = timeline.length > 0 || !!todayLeave;

          return (
            <div key={t.id} style={styles.recordCard}>
              <div style={styles.recordHead}>
                <div style={styles.avatar}>{t.name.trim()[0]}</div>
                <div style={{ flex: 1 }}>
                  <div style={styles.cardName}>{t.name}</div>
                  {todayLeave ? (
                    <div style={{ ...styles.cardMeta, color: C.accent, fontWeight: 700 }}>
                      في إجازة اليوم — {todayLeave.type} (من {todayLeave.from} إلى {todayLeave.to})
                    </div>
                  ) : (
                    <div style={styles.cardMeta}>
                      {checkIn && checkOut ? <>الحضور: {checkIn} • الانصراف: {checkOut} • </> : null}
                      إجمالي العمل: {fmtDuration(workTotal)} • استراحات/حمام: {breakPermits.length} مرة ({fmtDuration(breakTotalMs)})
                      {otherPermits.length > 0 && <> • لديه {otherPermits.length} إذن اليوم</>}
                      {overtimeTotalMs > 0 && (
                        <span style={{ color: "#7C4DFF", fontWeight: 700 }}> • إضافي: {fmtDuration(overtimeTotalMs)}</span>
                      )}
                      {todayAbsences.length > 0 && (
                        <span style={{ color: C.danger, fontWeight: 700 }}> • خروج بدون إذن: {todayAbsences.length} مرة ({fmtDuration(absenceTotalMs)})</span>
                      )}
                    </div>
                  )}
                </div>
                <div style={{ display: "flex", gap: 8 }}>
                  <button style={styles.btnGhost} onClick={() => onExport(t.id)}><Download size={14} /> Excel</button>
                  <button
                    style={styles.btnGhost}
                    onClick={() => onPrint({
                      kind: "daily",
                      techName: t.name,
                      date: todayISO(),
                      leave: todayLeave ? { type: todayLeave.type, from: todayLeave.from, to: todayLeave.to } : null,
                      checkIn, checkOut,
                      timeline: timeline.map((item) => ({
                        type: item.kind === "work" ? (item.isOvertime ? "عمل إضافي" : "عمل") : item.kind === "break" ? "استراحة" : item.kind === "absence" ? "خروج بدون إذن" : item.kind === "overtime-manual" ? "إضافي (يدوي)" : "إذن",
                        detail: item.kind === "work" ? `${item.catName} — ${item.label}` : item.label,
                        from: fmtTimeOnly(item.start),
                        to: fmtTimeOnly(item.end),
                        dur: item.kind === "work" ? fmtDuration(item.end - item.start) : (item.kind === "break" ? `${item.amount} دقيقة` : (item.kind === "absence" ? fmtDuration(item.end - item.start) : (item.kind === "overtime-manual" ? `${item.amount} ساعة` : `${item.amount} ساعة`))),
                        isOvertime: (item.kind === "work" && item.isOvertime) || item.kind === "overtime-manual",
                      })),
                      workTotal: fmtDuration(workTotal),
                      breakTotal: fmtDuration(breakTotalMs),
                      absenceTotal: fmtDuration(absenceTotalMs),
                      overtimeTotal: fmtDuration(overtimeTotalMs),
                      supervisorName: supervisors.find((s) => s.id === currentSupervisor)?.name,
                    })}
                  >
                    <Printer size={14} /> طباعة
                  </button>
                </div>
              </div>

              {!hasAnything && <EmptyNote text="لا يوجد أي نشاط مسجل لهذا الفني اليوم" />}

              {todayLeave && (
                <div style={{ fontSize: 13, color: "#7A3500", background: "rgba(242,169,59,.12)", border: `1px solid ${C.accent}`, borderRadius: 8, padding: "10px 12px", marginTop: 6 }}>
                  هذا الفني في <b>{todayLeave.type}</b> اليوم، وغير مطالب بأي نشاط عمل حتى تاريخ {todayLeave.to}.
                </div>
              )}

              {timeline.length > 0 && (
                <table style={styles.table}>
                  <thead>
                    <tr>
                      <th style={styles.th}>النوع</th>
                      <th style={styles.th}>التفاصيل</th>
                      <th style={styles.th}>من</th>
                      <th style={styles.th}>إلى</th>
                      <th style={styles.th}>المدة</th>
                    </tr>
                  </thead>
                  <tbody>
                    {timeline.map((item, i) => {
                      const isWork = item.kind === "work";
                      const isBreak = item.kind === "break";
                      const isAbsence = item.kind === "absence";
                      const isOvertimeManual = item.kind === "overtime-manual";
                      const isOvertime = (isWork && item.isOvertime) || isOvertimeManual;
                      const color = isOvertime ? "#7C4DFF" : isWork ? (categoryOf(item.catId)?.color || C.text) : (isBreak ? C.accent2 : (isAbsence ? C.danger : C.accent));
                      const typeLabel = isWork ? (item.isOvertime ? "عمل إضافي" : "عمل") : (isBreak ? "استراحة" : (isAbsence ? "خروج بدون إذن" : (isOvertimeManual ? "إضافي (يدوي)" : "إذن")));
                      const detail = isWork ? `${item.catName} — ${item.label}` : item.label;
                      const durLabel = isWork
                        ? fmtDuration(item.end - item.start)
                        : (isBreak ? `${item.amount} دقيقة` : (isAbsence ? fmtDuration(item.end - item.start) : (isOvertimeManual ? `${item.amount} ساعة` : `${item.amount} ساعة`)));
                      return (
                        <tr key={i}>
                          <td style={{ ...styles.td, color, fontWeight: 700 }}>{typeLabel}</td>
                          <td style={styles.td}>{detail}</td>
                          <td style={{ ...styles.td, fontFamily: "IBM Plex Mono, monospace" }}>{fmtTimeOnly(item.start)}</td>
                          <td style={{ ...styles.td, fontFamily: "IBM Plex Mono, monospace" }}>{fmtTimeOnly(item.end)}</td>
                          <td style={{ ...styles.td, fontFamily: "IBM Plex Mono, monospace" }}>{durLabel}</td>
                        </tr>
                      );
                    })}
                  </tbody>
                </table>
              )}
            </div>
          );
        })}
      </div>
    </div>
  );
}

function PermitsTab({ technicians, supervisors, currentSupervisor, permits, setPermits, onPrint }) {
  const [form, setForm] = useState({
    techId: technicians[0].id, type: PERMIT_TYPES[0], amount: 2, date: todayISO(), startTime: nowHHMM(), reason: "",
  });

  const short = isShortPermit(form.type);

  function onTypeChange(type) {
    const willBeShort = isShortPermit(type);
    setForm((f) => ({ ...f, type, amount: willBeShort ? 10 : 2 }));
  }

  function add() {
    const rec = { id: uid(), ...form, supervisorId: currentSupervisor, createdAt: Date.now() };
    setPermits((p) => [rec, ...p]);
  }

  return (
    <div>
      <div style={styles.sectionHead}><div style={styles.h2}>إنشاء إذن</div></div>

      <div style={styles.quickBar}>
        <span style={{ fontSize: 12.5, color: C.textDim }}>إذن سريع (داخلي بدون PDF — حدّد المدة تحت ثم احفظ):</span>
        <div style={{ display: "flex", gap: 8, flexWrap: "wrap", alignItems: "flex-end" }}>
          <button style={styles.btnQuick} onClick={() => onTypeChange("إذن دورة مياه")}><Droplet size={14} /> إذن حمام</button>
          <button style={styles.btnQuick} onClick={() => onTypeChange("إذن استراحة (بريك)")}><Coffee size={14} /> إذن بريك قصير</button>
        </div>
        <span style={{ fontSize: 11.5, color: C.textDim }}>
          (البريك الرسمي من ساعة لساعة ونص بيتسجل كـ "إذن خروج مؤقت" بـ PDF، والمشرف هو اللي بيحدد مدته بالساعات)
        </span>
      </div>

      <div style={styles.formCard}>
        <div style={styles.formRow}>
          <Field label="اسم الفني">
            <select style={styles.select} value={form.techId} onChange={(e) => setForm({ ...form, techId: e.target.value })}>
              {technicians.map((t) => <option key={t.id} value={t.id}>{t.name}</option>)}
            </select>
          </Field>
          <Field label="نوع الإذن">
            <select style={styles.select} value={form.type} onChange={(e) => onTypeChange(e.target.value)}>
              {PERMIT_TYPES.map((p) => <option key={p} value={p}>{p}</option>)}
            </select>
          </Field>
          <Field label={short ? "المدة (دقيقة)" : "عدد الساعات"}>
            <input type="number" min={1} max={short ? 120 : 8} style={styles.select} value={form.amount}
              onChange={(e) => setForm({ ...form, amount: Number(e.target.value) })} />
          </Field>
          {!short && (
            <Field label="وقت بداية الإذن">
              <input type="time" style={styles.select} value={form.startTime}
                onChange={(e) => setForm({ ...form, startTime: e.target.value })} />
            </Field>
          )}
          <Field label="التاريخ">
            <input type="date" style={styles.select} value={form.date} onChange={(e) => setForm({ ...form, date: e.target.value })} />
          </Field>
        </div>
        <Field label="سبب الإذن">
          <textarea style={styles.textarea} rows={2} value={form.reason}
            placeholder="اكتب سبب طلب الإذن... (اختياري لإذن الحمام/البريك)"
            onChange={(e) => setForm({ ...form, reason: e.target.value })} />
        </Field>
        <div style={{ display: "flex", gap: 10 }}>
          <button style={styles.btnPrimary} onClick={add}><Plus size={15} /> حفظ الإذن</button>
        </div>
      </div>

      <div style={styles.h2}>سجل الأذونات</div>
      <div style={{ display: "flex", flexDirection: "column", gap: 10, marginTop: 10 }}>
        {permits.length === 0 && <EmptyNote text="لا توجد أذونات مسجلة بعد" />}
        {permits.map((p) => {
          const tech = technicians.find((t) => t.id === p.techId);
          const sup = supervisors.find((s) => s.id === p.supervisorId);
          const win = !isShortPermit(p.type) ? permitWindow(p) : null;
          return (
            <div key={p.id} style={styles.listItem}>
              <div>
                <div style={styles.cardName}>{tech?.name} — {p.type}</div>
                <div style={styles.cardMeta}>
                  {p.date} • {p.amount} {isShortPermit(p.type) ? "دقيقة" : "ساعة"}
                  {win && <> • من {fmtTimeOnly(win.start)} إلى {fmtTimeOnly(win.end)}</>}
                  {" "}• اعتماد: {sup?.name}
                </div>
              </div>
              <div style={{ display: "flex", gap: 8, alignItems: "center" }}>
                {isShortPermit(p.type) ? (
                  <span style={{ fontSize: 11.5, color: C.textDim, fontStyle: "italic" }}>إذن داخلي — بدون PDF</span>
                ) : (
                  <button style={styles.btnGhost} onClick={() => onPrint({ kind: "permit", ...p, techName: tech?.name, supervisorName: sup?.name })}>
                    <Printer size={14} /> PDF
                  </button>
                )}
                <button style={styles.btnDanger} onClick={() => setPermits((arr) => arr.filter((x) => x.id !== p.id))}><Trash2 size={14} /></button>
              </div>
            </div>
          );
        })}
      </div>
    </div>
  );
}

function AbsencesTab({ technicians, absences, setAbsences }) {
  const sorted = [...absences].sort((a, b) => b.start - a.start);
  const totalCount = absences.length;
  const totalMs = absences.reduce((s, a) => s + ((a.end || Date.now()) - a.start), 0);

  return (
    <div>
      <div style={styles.sectionHead}>
        <div style={styles.h2}>سجل الخروج بدون إذن</div>
        <div style={{ fontSize: 12.5, color: C.danger, fontWeight: 700 }}>
          إجمالي الحالات: {totalCount} — إجمالي الوقت: {fmtDuration(totalMs)}
        </div>
      </div>
      <div style={{ fontSize: 12, color: C.textDim, marginBottom: 14 }}>
        هذه الحالات تُسجَّل من لوحة المتابعة عندما يخرج الفني من الصالة بدون إذن رسمي، وتظهر تلقائيًا في التقرير اليومي لكل فني.
      </div>
      <div style={{ display: "flex", flexDirection: "column", gap: 10 }}>
        {sorted.length === 0 && <EmptyNote text="لا يوجد أي حالات خروج بدون إذن مسجلة — ممتاز" />}
        {sorted.map((a) => {
          const tech = technicians.find((t) => t.id === a.techId);
          const ongoing = a.end == null;
          const dur = (a.end || Date.now()) - a.start;
          return (
            <div key={a.id} style={{ ...styles.listItem, border: `1px solid ${C.danger}`, background: "rgba(226,87,76,.06)" }}>
              <div>
                <div style={{ ...styles.cardName, color: C.danger, display: "flex", alignItems: "center", gap: 6 }}>
                  <AlertTriangle size={14} /> {tech?.name} — خروج بدون إذن {ongoing && "(مستمر الآن)"}
                </div>
                <div style={styles.cardMeta}>
                  {new Date(a.start).toLocaleDateString("ar-EG")} • من {fmtTimeOnly(a.start)} إلى {a.end ? fmtTimeOnly(a.end) : "الآن"} • المدة: {fmtDuration(dur)}
                </div>
              </div>
              {!ongoing && (
                <button style={styles.btnDanger} onClick={() => setAbsences((arr) => arr.filter((x) => x.id !== a.id))}><Trash2 size={14} /></button>
              )}
            </div>
          );
        })}
      </div>
    </div>
  );
}

function OvertimeTab({ technicians, supervisors, currentSupervisor, overtimes, setOvertimes }) {
  const [form, setForm] = useState({
    techId: technicians[0].id, hours: 1, date: todayISO(), reason: "",
  });

  function add() {
    const rec = { id: uid(), ...form, supervisorId: currentSupervisor, createdAt: Date.now() };
    setOvertimes((p) => [rec, ...p]);
  }

  const sorted = [...overtimes].sort((a, b) => b.createdAt - a.createdAt);
  const totalHoursToday = overtimes
    .filter((o) => o.date === todayISO())
    .reduce((s, o) => s + (Number(o.hours) || 0), 0);

  return (
    <div>
      <div style={styles.sectionHead}>
        <div style={styles.h2}>الوقت الإضافي</div>
        <div style={{ fontSize: 12.5, color: "#7C4DFF", fontWeight: 700 }}>
          إجمالي إضافي اليوم: {totalHoursToday} ساعة
        </div>
      </div>
      <div style={{ fontSize: 12, color: C.textDim, marginBottom: 14 }}>
        الدوام الرسمي من ٨ صباحًا حتى ٤:١٥ عصرًا. أي شغل بعد هذا الموعد بيتسجل تلقائيًا كـ "عمل إضافي" في التقارير.
        استخدم النموذج ده عشان تضيف وقت إضافي يدوي (مثلاً فني قاعد بعد الشغل لمساعدة حد تاني، مش شغل فعلي على مرحلة).
      </div>

      <div style={styles.formCard}>
        <div style={styles.formRow}>
          <Field label="اسم الفني">
            <select style={styles.select} value={form.techId} onChange={(e) => setForm({ ...form, techId: e.target.value })}>
              {technicians.map((t) => <option key={t.id} value={t.id}>{t.name}</option>)}
            </select>
          </Field>
          <Field label="عدد الساعات">
            <input type="number" min={0.5} step={0.5} max={8} style={styles.select} value={form.hours}
              onChange={(e) => setForm({ ...form, hours: Number(e.target.value) })} />
          </Field>
          <Field label="التاريخ">
            <input type="date" style={styles.select} value={form.date} onChange={(e) => setForm({ ...form, date: e.target.value })} />
          </Field>
        </div>
        <Field label="السبب">
          <textarea style={styles.textarea} rows={2} value={form.reason}
            placeholder="مثال: مساعدة فني تاني، تجهيز شحنة مستعجلة..."
            onChange={(e) => setForm({ ...form, reason: e.target.value })} />
        </Field>
        <div style={{ display: "flex", gap: 10 }}>
          <button style={styles.btnPrimary} onClick={add}><Plus size={15} /> حفظ الوقت الإضافي</button>
        </div>
      </div>

      <div style={styles.h2}>سجل الوقت الإضافي</div>
      <div style={{ display: "flex", flexDirection: "column", gap: 10, marginTop: 10 }}>
        {sorted.length === 0 && <EmptyNote text="لا يوجد وقت إضافي مسجل بعد" />}
        {sorted.map((o) => {
          const tech = technicians.find((t) => t.id === o.techId);
          const sup = supervisors.find((s) => s.id === o.supervisorId);
          return (
            <div key={o.id} style={{ ...styles.listItem, border: "1px solid #7C4DFF44" }}>
              <div>
                <div style={{ ...styles.cardName, color: "#7C4DFF" }}>{tech?.name} — {o.hours} ساعة إضافية</div>
                <div style={styles.cardMeta}>
                  {o.date} {o.reason && <>• {o.reason} </>}• اعتماد: {sup?.name}
                </div>
              </div>
              <button style={styles.btnDanger} onClick={() => setOvertimes((arr) => arr.filter((x) => x.id !== o.id))}><Trash2 size={14} /></button>
            </div>
          );
        })}
      </div>
    </div>
  );
}

function LeavesTab({ technicians, supervisors, currentSupervisor, leaves, setLeaves, onPrint }) {
  const [form, setForm] = useState({
    techId: technicians[0].id, type: LEAVE_TYPES[0], from: todayISO(), to: todayISO(), reason: "",
  });
  function add() {
    const rec = { id: uid(), ...form, supervisorId: currentSupervisor, createdAt: Date.now() };
    setLeaves((p) => [rec, ...p]);
  }
  return (
    <div>
      <div style={styles.sectionHead}><div style={styles.h2}>إنشاء إجازة</div></div>
      <div style={styles.formCard}>
        <div style={styles.formRow}>
          <Field label="اسم الفني">
            <select style={styles.select} value={form.techId} onChange={(e) => setForm({ ...form, techId: e.target.value })}>
              {technicians.map((t) => <option key={t.id} value={t.id}>{t.name}</option>)}
            </select>
          </Field>
          <Field label="نوع الإجازة">
            <select style={styles.select} value={form.type} onChange={(e) => setForm({ ...form, type: e.target.value })}>
              {LEAVE_TYPES.map((p) => <option key={p} value={p}>{p}</option>)}
            </select>
          </Field>
          <Field label="من تاريخ">
            <input type="date" style={styles.select} value={form.from} onChange={(e) => setForm({ ...form, from: e.target.value })} />
          </Field>
          <Field label="إلى تاريخ">
            <input type="date" style={styles.select} value={form.to} onChange={(e) => setForm({ ...form, to: e.target.value })} />
          </Field>
        </div>
        <Field label="سبب الإجازة">
          <textarea style={styles.textarea} rows={2} value={form.reason}
            placeholder="اكتب سبب طلب الإجازة..."
            onChange={(e) => setForm({ ...form, reason: e.target.value })} />
        </Field>
        <div style={{ display: "flex", gap: 10 }}>
          <button style={styles.btnPrimary} onClick={add}><Plus size={15} /> حفظ الإجازة</button>
        </div>
      </div>

      <div style={styles.h2}>سجل الإجازات</div>
      <div style={{ display: "flex", flexDirection: "column", gap: 10, marginTop: 10 }}>
        {leaves.length === 0 && <EmptyNote text="لا توجد إجازات مسجلة بعد" />}
        {leaves.map((l) => {
          const tech = technicians.find((t) => t.id === l.techId);
          const sup = supervisors.find((s) => s.id === l.supervisorId);
          const days = daysBetween(l.from, l.to);
          return (
            <div key={l.id} style={styles.listItem}>
              <div>
                <div style={styles.cardName}>{tech?.name} — {l.type}</div>
                <div style={styles.cardMeta}>{l.from} إلى {l.to} ({days} يوم) • اعتماد: {sup?.name}</div>
              </div>
              <div style={{ display: "flex", gap: 8 }}>
                <button style={styles.btnGhost} onClick={() => onPrint({ kind: "leave", ...l, techName: tech?.name, supervisorName: sup?.name, days })}>
                  <Printer size={14} /> PDF
                </button>
                <button style={styles.btnDanger} onClick={() => setLeaves((arr) => arr.filter((x) => x.id !== l.id))}><Trash2 size={14} /></button>
              </div>
            </div>
          );
        })}
      </div>
    </div>
  );
}

function HrNotesTab({ technicians, supervisors, currentSupervisor, hrNotes, setHrNotes, onPrint }) {
  const [form, setForm] = useState({
    techId: technicians[0].id, subject: HR_NOTE_TYPES[0], details: "", date: todayISO(),
  });

  function add() {
    const rec = { id: uid(), ...form, supervisorId: currentSupervisor, createdAt: Date.now() };
    setHrNotes((p) => [rec, ...p]);
  }

  const sorted = [...hrNotes].sort((a, b) => b.createdAt - a.createdAt);

  return (
    <div>
      <div style={styles.sectionHead}><div style={styles.h2}>ملاحظة أو تقرير عن فني (للـ HR / مدير المصنع)</div></div>
      <div style={{ fontSize: 12, color: C.textDim, marginBottom: 14 }}>
        استخدم النموذج ده لأي موضوع خاص بفني محتاج يوصل لإدارة الموارد البشرية أو مدير المصنع — زي طلب زيادة مرتب، مشكلة مواصلات أو عربية، أو أي ملاحظة تانية. تقدر تطبعها كخطاب رسمي (PDF) لتسليمها.
      </div>

      <div style={styles.formCard}>
        <div style={styles.formRow}>
          <Field label="اسم الفني">
            <select style={styles.select} value={form.techId} onChange={(e) => setForm({ ...form, techId: e.target.value })}>
              {technicians.map((t) => <option key={t.id} value={t.id}>{t.name}</option>)}
            </select>
          </Field>
          <Field label="موضوع الملاحظة">
            <select style={styles.select} value={form.subject} onChange={(e) => setForm({ ...form, subject: e.target.value })}>
              {HR_NOTE_TYPES.map((s) => <option key={s} value={s}>{s}</option>)}
            </select>
          </Field>
          <Field label="التاريخ">
            <input type="date" style={styles.select} value={form.date} onChange={(e) => setForm({ ...form, date: e.target.value })} />
          </Field>
        </div>
        <Field label="التفاصيل">
          <textarea style={styles.textarea} rows={3} value={form.details}
            placeholder="اكتب تفاصيل الموضوع بوضوح عشان يتعرض على الإدارة..."
            onChange={(e) => setForm({ ...form, details: e.target.value })} />
        </Field>
        <div style={{ display: "flex", gap: 10 }}>
          <button style={styles.btnPrimary} onClick={add}><Plus size={15} /> حفظ الملاحظة</button>
        </div>
      </div>

      <div style={styles.h2}>سجل الملاحظات والتقارير</div>
      <div style={{ display: "flex", flexDirection: "column", gap: 10, marginTop: 10 }}>
        {sorted.length === 0 && <EmptyNote text="لا توجد ملاحظات أو تقارير مسجلة بعد" />}
        {sorted.map((n) => {
          const tech = technicians.find((t) => t.id === n.techId);
          const sup = supervisors.find((s) => s.id === n.supervisorId);
          return (
            <div key={n.id} style={styles.listItem}>
              <div>
                <div style={styles.cardName}>{tech?.name} — {n.subject}</div>
                <div style={styles.cardMeta}>
                  {n.date} • {n.details ? n.details.slice(0, 60) + (n.details.length > 60 ? "..." : "") : "بدون تفاصيل إضافية"} • بواسطة: {sup?.name}
                </div>
              </div>
              <div style={{ display: "flex", gap: 8 }}>
                <button style={styles.btnGhost} onClick={() => onPrint({ kind: "hrnote", ...n, techName: tech?.name, supervisorName: sup?.name })}>
                  <Printer size={14} /> PDF
                </button>
                <button style={styles.btnDanger} onClick={() => setHrNotes((arr) => arr.filter((x) => x.id !== n.id))}><Trash2 size={14} /></button>
              </div>
            </div>
          );
        })}
      </div>
    </div>
  );
}

function IncidentsTab({ technicians, supervisors, currentSupervisor, incidents, setIncidents, onPrint }) {
  const [form, setForm] = useState({
    techId: technicians[0].id, type: INCIDENT_TYPES[0], date: todayISO(), time: nowHHMM(),
    details: "", action: "",
  });

  function add() {
    const rec = { id: uid(), ...form, supervisorId: currentSupervisor, createdAt: Date.now() };
    setIncidents((p) => [rec, ...p]);
  }

  const sorted = [...incidents].sort((a, b) => b.createdAt - a.createdAt);

  return (
    <div>
      <div style={styles.sectionHead}><div style={styles.h2}>تسجيل واقعة أو مخالفة</div></div>
      <div style={{ fontSize: 12, color: C.textDim, marginBottom: 14 }}>
        استخدم النموذج ده لما يحصل مشكلة مع فني — زي خناقة، رفض تنفيذ مهمة، أو عدم انضباط — وسجّل التاريخ والساعة والتفاصيل بدقة عشان يتحفظ كتقرير رسمي يتقدّم لإدارة الموارد البشرية أو مدير المصنع.
      </div>

      <div style={styles.formCard}>
        <div style={styles.formRow}>
          <Field label="اسم الفني">
            <select style={styles.select} value={form.techId} onChange={(e) => setForm({ ...form, techId: e.target.value })}>
              {technicians.map((t) => <option key={t.id} value={t.id}>{t.name}</option>)}
            </select>
          </Field>
          <Field label="نوع الواقعة">
            <select style={styles.select} value={form.type} onChange={(e) => setForm({ ...form, type: e.target.value })}>
              {INCIDENT_TYPES.map((s) => <option key={s} value={s}>{s}</option>)}
            </select>
          </Field>
          <Field label="التاريخ">
            <input type="date" style={styles.select} value={form.date} onChange={(e) => setForm({ ...form, date: e.target.value })} />
          </Field>
          <Field label="الساعة">
            <input type="time" style={styles.select} value={form.time} onChange={(e) => setForm({ ...form, time: e.target.value })} />
          </Field>
        </div>
        <Field label="تفاصيل الواقعة">
          <textarea style={styles.textarea} rows={3} value={form.details}
            placeholder="اكتب اللي حصل بالظبط: مين الأطراف، إيه اللي قاله أو عمله الفني، أي شهود..."
            onChange={(e) => setForm({ ...form, details: e.target.value })} />
        </Field>
        <Field label="الإجراء اللي اتخذه المشرف (اختياري)">
          <textarea style={styles.textarea} rows={2} value={form.action}
            placeholder="مثال: تم التنبيه الشفهي، تم إيقافه عن المهمة، تم تحويله للإدارة..."
            onChange={(e) => setForm({ ...form, action: e.target.value })} />
        </Field>
        <div style={{ display: "flex", gap: 10 }}>
          <button style={styles.btnPrimary} onClick={add}><Plus size={15} /> حفظ الواقعة</button>
        </div>
      </div>

      <div style={styles.h2}>سجل الوقائع والمخالفات</div>
      <div style={{ display: "flex", flexDirection: "column", gap: 10, marginTop: 10 }}>
        {sorted.length === 0 && <EmptyNote text="لا توجد وقائع أو مخالفات مسجلة — ممتاز" />}
        {sorted.map((n) => {
          const tech = technicians.find((t) => t.id === n.techId);
          const sup = supervisors.find((s) => s.id === n.supervisorId);
          return (
            <div key={n.id} style={{ ...styles.listItem, border: `1px solid ${C.danger}`, background: "rgba(226,87,76,.06)" }}>
              <div>
                <div style={{ ...styles.cardName, color: C.danger, display: "flex", alignItems: "center", gap: 6 }}>
                  <AlertTriangle size={14} /> {tech?.name} — {n.type}
                </div>
                <div style={styles.cardMeta}>
                  {n.date} الساعة {n.time} • {n.details ? n.details.slice(0, 60) + (n.details.length > 60 ? "..." : "") : "بدون تفاصيل إضافية"} • بواسطة: {sup?.name}
                </div>
              </div>
              <div style={{ display: "flex", gap: 8 }}>
                <button style={styles.btnGhost} onClick={() => onPrint({ kind: "incident", ...n, techName: tech?.name, supervisorName: sup?.name })}>
                  <Printer size={14} /> PDF
                </button>
                <button style={styles.btnDanger} onClick={() => setIncidents((arr) => arr.filter((x) => x.id !== n.id))}><Trash2 size={14} /></button>
              </div>
            </div>
          );
        })}
      </div>
    </div>
  );
}

function Field({ label, children }) {
  return (
    <div style={{ display: "flex", flexDirection: "column", gap: 6, flex: 1, minWidth: 160 }}>
      <span style={styles.smallLabel}>{label}</span>
      {children}
    </div>
  );
}

function EmptyNote({ text }) {
  return <div style={{ color: C.textDim, fontSize: 13, padding: "10px 0" }}>{text}</div>;
}

/* ---------------------------------------------------------------------
   مستند الطباعة
--------------------------------------------------------------------- */
function LetterHead({ serial }) {
  return (
    <div className="letter-head">
      <div className="letter-head-co">
        <img src={COMPANY_LOGO} alt="شعار" className="letter-logo" onError={(e) => { e.target.style.display = "none"; }} />
        <span className="letter-co">{COMPANY_NAME}</span>
      </div>
      <div className="letter-ref">{serial}</div>
    </div>
  );
}

function SignRow({ techName, supervisorName }) {
  return (
    <div className="sign-row">
      <div className="sign-box"><span>توقيع الفني</span><div className="sign-line">{techName}</div></div>
      <div className="sign-box"><span>اعتماد المشرف</span><div className="sign-line">{supervisorName}</div></div>
      <div className="sign-box"><span>اعتماد مدير المصنع</span><div className="sign-line">&nbsp;</div></div>
    </div>
  );
}

function PrintDocument({ doc }) {
  const serial = "REF-" + new Date(doc.createdAt || Date.now()).getFullYear() + "-" + String(doc.createdAt || Date.now()).slice(-5);

  if (doc.kind === "permit") {
    const unitLabel = isShortPermit(doc.type) ? "دقيقة" : "ساعة";
    return (
      <div className="letter">
        <LetterHead serial={serial} />
        <h1>{doc.type}</h1>
        <p className="letter-date">التاريخ: {doc.date}</p>
        <p className="letter-body">
          نفيد بأنه قد تم منح السيد/ة <b>{doc.techName}</b> الموافقة على <b>{doc.type}</b> لمدة <b>{doc.amount} {unitLabel}</b>،
          وذلك بتاريخ <b>{doc.date}</b>.
        </p>
        <p className="letter-body"><b>السبب:</b> {doc.reason || "غير محدد"}</p>
        <SignRow techName={doc.techName} supervisorName={doc.supervisorName} />
      </div>
    );
  }

  if (doc.kind === "leave") {
    return (
      <div className="letter">
        <LetterHead serial={serial} />
        <h1>{doc.type}</h1>
        <p className="letter-date">تاريخ الإصدار: {todayISO()}</p>
        <p className="letter-body">
          نفيد بأنه قد تمت الموافقة على منح السيد/ة <b>{doc.techName}</b> <b>{doc.type}</b>
          {" "}اعتبارًا من <b>{doc.from}</b> وحتى <b>{doc.to}</b>، بإجمالي <b>{doc.days} يوم</b>.
        </p>
        <p className="letter-body"><b>السبب:</b> {doc.reason || "غير محدد"}</p>
        <SignRow techName={doc.techName} supervisorName={doc.supervisorName} />
      </div>
    );
  }

  if (doc.kind === "incident") {
    return (
      <div className="letter">
        <LetterHead serial={serial} />
        <h1>تقرير واقعة / مخالفة</h1>
        <p className="letter-date">تاريخ الواقعة: {doc.date} — الساعة: {doc.time}</p>
        <p className="letter-body">
          بخصوص الفني <b>{doc.techName}</b>، نوع الواقعة: <b style={{ color: "#b71c1c" }}>{doc.type}</b>.
        </p>
        <p className="letter-body"><b>تفاصيل ما حدث:</b> {doc.details || "لا توجد تفاصيل مسجّلة"}</p>
        {doc.action && (
          <p className="letter-body"><b>الإجراء الذي اتُّخذ من المشرف:</b> {doc.action}</p>
        )}
        <p className="letter-body small" style={{ color: "#555" }}>
          حُرِّر هذا التقرير بمعرفة المشرف <b>{doc.supervisorName}</b> لعرضه على إدارة الموارد البشرية / مدير المصنع لاتخاذ الإجراء المناسب.
        </p>
        <SignRow techName={doc.techName} supervisorName={doc.supervisorName} />
      </div>
    );
  }

  if (doc.kind === "hrnote") {
    return (
      <div className="letter">
        <LetterHead serial={serial} />
        <h1>مذكرة إلى إدارة الموارد البشرية</h1>
        <p className="letter-date">التاريخ: {doc.date}</p>
        <p className="letter-body">
          بخصوص السيد/ة <b>{doc.techName}</b>، الموضوع: <b>{doc.subject}</b>.
        </p>
        <p className="letter-body"><b>التفاصيل:</b> {doc.details || "لا توجد تفاصيل إضافية"}</p>
        <p className="letter-body small" style={{ color: "#555" }}>
          مقدَّمة من المشرف <b>{doc.supervisorName}</b> لعرضها على إدارة الموارد البشرية / مدير المصنع لاتخاذ اللازم.
        </p>
        <SignRow techName={doc.techName} supervisorName={doc.supervisorName} />
      </div>
    );
  }

  if (doc.kind === "daily") {
    return (
      <div className="letter">
        <LetterHead serial={serial} />
        <h1>تقرير يومي — {doc.techName}</h1>
        <p className="letter-date">التاريخ: {doc.date}</p>
        {doc.leave ? (
          <p className="letter-body">
            هذا الفني في <b>{doc.leave.type}</b> اعتبارًا من <b>{doc.leave.from}</b> وحتى <b>{doc.leave.to}</b>، وغير مطالب بأي نشاط عمل خلال هذه الفترة.
          </p>
        ) : (
          <p className="letter-body">
            {doc.checkIn && doc.checkOut ? <>وقت الحضور: <b>{doc.checkIn}</b> — وقت الانصراف: <b>{doc.checkOut}</b> — </> : null}
            إجمالي وقت العمل: <b>{doc.workTotal}</b> — إجمالي وقت الاستراحات/الحمام: <b>{doc.breakTotal}</b>
            {doc.overtimeTotal && doc.overtimeTotal !== "00:00:00" && (
              <> — <span style={{ color: "#4527A0" }}>إجمالي الوقت الإضافي: <b>{doc.overtimeTotal}</b></span></>
            )}
            {doc.absenceTotal && doc.absenceTotal !== "00:00:00" && (
              <> — <span style={{ color: "#b71c1c" }}>إجمالي وقت الخروج بدون إذن: <b>{doc.absenceTotal}</b></span></>
            )}
          </p>
        )}
        {doc.timeline && doc.timeline.length > 0 && (
          <table className="rep-table">
            <thead>
              <tr><th>النوع</th><th>التفاصيل</th><th>من</th><th>إلى</th><th>المدة</th></tr>
            </thead>
            <tbody>
              {doc.timeline.map((item, i) => (
                <tr key={i} className={item.type === "خروج بدون إذن" ? "row-absence" : (item.isOvertime ? "row-overtime" : "")}>
                  <td>{item.type}</td><td>{item.detail}</td><td>{item.from}</td><td>{item.to}</td><td>{item.dur}</td>
                </tr>
              ))}
            </tbody>
          </table>
        )}
        <SignRow techName={doc.techName} supervisorName={doc.supervisorName} />
      </div>
    );
  }

  if (doc.kind === "daily-all") {
    return (
      <div className="letter">
        <LetterHead serial={serial} />
        <h1>التقرير اليومي الشامل — جميع الفنيين</h1>
        <p className="letter-date">التاريخ: {doc.date} — المشرف: {doc.supervisorName || "—"}</p>
        {doc.techReports.map((r, i) => (
          <div key={i} className="tech-block">
            <div className="tech-block-title">
              {r.techName}
              {r.leave && <span className="tag-leave"> — في إجازة</span>}
              {!r.leave && r.hasAbsence && <span className="tag-absence"> — يوجد خروج بدون إذن</span>}
              {!r.leave && r.hasOvertime && <span className="tag-overtime"> — يوجد وقت إضافي ({r.overtimeTotal})</span>}
              {!r.leave && !r.hasActivity && <span className="tag-none"> — لا يوجد نشاط</span>}
            </div>
            {r.leave ? (
              <p className="letter-body small">
                {r.leave.type} — من <b>{r.leave.from}</b> إلى <b>{r.leave.to}</b>
              </p>
            ) : (
              <>
                <p className="letter-body small">
                  {r.checkIn && r.checkOut ? <>الحضور: <b>{r.checkIn}</b> — الانصراف: <b>{r.checkOut}</b> — </> : "لا يوجد نشاط مسجل — "}
                  إجمالي العمل: <b>{r.workTotal}</b>
                  {r.hasOvertime && <> — <span style={{ color: "#4527A0" }}>إضافي: <b>{r.overtimeTotal}</b></span></>}
                  {r.hasAbsence && <> — <span style={{ color: "#b71c1c" }}>خروج بدون إذن: <b>{r.absenceTotal}</b></span></>}
                </p>
                {r.timeline.length > 0 && (
                  <table className="rep-table small-table">
                    <thead><tr><th>النوع</th><th>التفاصيل</th><th>من</th><th>إلى</th><th>المدة</th></tr></thead>
                    <tbody>
                      {r.timeline.map((item, j) => (
                        <tr key={j} className={item.isAbsence ? "row-absence" : (item.isOvertime ? "row-overtime" : "")}>
                          <td>{item.type}</td><td>{item.detail}</td><td>{item.from}</td><td>{item.to}</td><td>{item.dur}</td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                )}
              </>
            )}
          </div>
        ))}
        <SignRow techName="—" supervisorName={doc.supervisorName} />
      </div>
    );
  }

  return null;
}

/* ---------------------------------------------------------------------
   الألوان والأنماط
--------------------------------------------------------------------- */
const C = {
  bg: "#0E1116", panel: "#171B22", panel2: "#1F242C", border: "#2A313B",
  accent: "#F2A93B", accent2: "#4FA3E3", text: "#E7E5E0", textDim: "#8B939E",
  danger: "#E2574C", success: "#4FAE7C",
};

const FONT_IMPORT = `
@import url('https://fonts.googleapis.com/css2?family=Tajawal:wght@400;500;700;900&family=IBM+Plex+Sans+Arabic:wght@400;500;600&family=IBM+Plex+Mono:wght@500;700&display=swap');
@keyframes blink { 0%,100%{opacity:1} 50%{opacity:.25} }
* { box-sizing: border-box; }
::-webkit-scrollbar { width: 8px; height: 8px; }
::-webkit-scrollbar-thumb { background: ${C.border}; border-radius: 8px; }
select, input, textarea, button { font-family: 'IBM Plex Sans Arabic', sans-serif; }
`;

const PRINT_CSS = `
  @page {
    margin: 18mm 15mm;
  }
  html, body {
    height: auto !important;
    margin: 0 !important;
    padding: 0 !important;
  }
  .app-root {
    min-height: 0 !important;
    height: auto !important;
    background: #fff !important;
  }
  .no-print {
    display: none !important;
  }
  body * { visibility: hidden !important; }
  #print-area,
  #print-area * { visibility: visible !important; }
  #print-area {
    position: static !important;
    top: auto !important; right: auto !important; left: auto !important;
    width: auto !important; height: auto !important;
    min-height: 0 !important;
    overflow: visible !important;
    opacity: 1 !important;
    padding: 0 !important;
    margin: 0 !important;
    background: #fff;
  }
  .letter { font-family: 'IBM Plex Sans Arabic', sans-serif; direction: rtl; color: #111; }
  .letter-head {
    display:flex; justify-content:space-between; align-items:center;
    border-bottom: 3px solid #111; padding-bottom: 10px; margin-bottom: 24px; font-size: 13px;
    break-after: avoid; page-break-after: avoid;
  }
  .letter-head-co { display:flex; align-items:center; gap: 10px; }
  .letter-logo { height: 42px; width: auto; object-fit: contain; }
  .letter-co { font-weight: 700; font-size: 14px; }
  .letter h1 { font-family: 'Tajawal', sans-serif; font-size: 26px; text-align:center; margin: 10px 0 4px; }
  .letter-date { text-align:left; font-size: 13px; color:#444; margin-bottom: 20px; }
  .letter-body { font-size: 15px; line-height: 2; margin: 14px 0; }
  .letter-body.small { font-size: 13px; line-height: 1.8; margin: 6px 0 10px; }
  .rep-table { width:100%; border-collapse:collapse; margin: 14px 0; font-size: 13px; }
  .rep-table th, .rep-table td { border: 1px solid #ccc; padding: 6px 8px; text-align:right; }
  .rep-table th { background: #f0f0f0; }
  .rep-table tr { break-inside: avoid; page-break-inside: avoid; }
  .rep-table.small-table th, .rep-table.small-table td { padding: 4px 7px; font-size: 12px; }
  .rep-table tr.row-absence td { background: #fdecea; color: #b71c1c; font-weight: 600; }
  .rep-table tr.row-overtime td { background: #ede7f6; color: #4527A0; font-weight: 600; }
  .rep-list { font-size: 14px; line-height: 1.9; margin: 6px 0 14px; padding-right: 18px; }
  .tech-block {
    margin: 0 0 22px 0;
    padding: 12px 0 16px;
    border-bottom: 1px dashed #bbb;
    break-inside: avoid;
    page-break-inside: avoid;
  }
  .tech-block-title { font-size: 16px; font-weight: 700; background: #f2f2f2; padding: 7px 12px; border-right: 4px solid #333; margin: 0 0 10px; }
  .tag-leave { color: #7A3500; font-weight: 700; }
  .tag-absence { color: #b71c1c; font-weight: 700; }
  .tag-overtime { color: #4527A0; font-weight: 700; }
  .tag-none { color: #888; font-weight: 500; font-style: italic; }
  .sign-row { display:flex; justify-content:space-between; margin-top: 70px; break-inside: avoid; page-break-inside: avoid; }
  .sign-box { text-align:center; width: 180px; }
  .sign-box span { font-size: 12px; color:#555; }
  .sign-line { border-top: 1px solid #111; margin-top: 40px; padding-top: 6px; font-weight: 700; min-height: 14px; }
`;

const styles = {
  root: { background: C.bg, color: C.text, fontFamily: "'IBM Plex Sans Arabic', sans-serif", minHeight: "100vh" },
  sidebar: {
    width: 230, background: C.panel, borderLeft: `1px solid ${C.border}`,
    padding: "22px 16px", display: "flex", flexDirection: "column", position: "sticky", top: 0, height: "100vh",
  },
  brand: { display: "flex", alignItems: "center", gap: 10 },
  brandMark: { width: 40, height: 40, borderRadius: 9, background: "#fff", display: "flex", alignItems: "center", justifyContent: "center", flexShrink: 0, overflow: "hidden" },
  logoImg: { width: "100%", height: "100%", objectFit: "contain" },
  brandTitle: { fontFamily: "'Tajawal', sans-serif", fontWeight: 900, fontSize: 13, lineHeight: 1.35 },
  brandSub: { fontSize: 11, color: C.textDim, marginTop: 1 },
  navItem: {
    display: "flex", alignItems: "center", gap: 10, padding: "10px 12px", borderRadius: 9,
    background: "transparent", border: "none", color: C.textDim, fontSize: 13.5, cursor: "pointer", textAlign: "right",
  },
  navItemActive: { background: C.accent, color: C.bg, fontWeight: 700 },
  smallLabel: { fontSize: 11.5, color: C.textDim, marginBottom: 6, display: "block" },
  select2: { width: "100%", background: C.panel2, border: `1px solid ${C.border}`, color: C.text, borderRadius: 8, padding: "9px 30px 9px 10px", fontSize: 13 },
  main: { flex: 1, padding: "26px 30px", maxWidth: 1280 },
  header: { display: "flex", justifyContent: "space-between", alignItems: "flex-start", gap: 20, flexWrap: "wrap", marginBottom: 24 },
  h1: { fontFamily: "'Tajawal', sans-serif", fontWeight: 900, fontSize: 24 },
  h1Sub: { fontSize: 12.5, color: C.textDim, marginTop: 4, fontFamily: "'IBM Plex Mono', monospace" },
  h2: { fontFamily: "'Tajawal', sans-serif", fontWeight: 700, fontSize: 17, marginBottom: 4 },
  recPanel: { background: C.panel, border: `1px solid ${C.border}`, borderRadius: 12, padding: "12px 16px", minWidth: 280, flex: 1, maxWidth: 560 },
  recTitle: { display: "flex", alignItems: "center", gap: 8, fontSize: 12.5, color: C.textDim, fontWeight: 600 },
  tcChip: { display: "flex", gap: 7, alignItems: "center", border: "1px solid", borderRadius: 8, padding: "5px 10px", background: C.panel2, fontSize: 12.5 },
  osd: { fontFamily: "'IBM Plex Mono', monospace", color: C.accent, background: "#000", padding: "1px 6px", borderRadius: 4, fontWeight: 700 },
  sectionHead: { display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 14, flexWrap: "wrap", gap: 10 },
  grid: { display: "grid", gridTemplateColumns: "repeat(auto-fill, minmax(265px, 1fr))", gap: 14 },
  card: { background: C.panel, border: `1px solid ${C.border}`, borderRadius: 14, padding: 16, display: "flex", flexDirection: "column", gap: 12 },
  cardTop: { display: "flex", alignItems: "center", gap: 10 },
  avatar: { width: 38, height: 38, borderRadius: "50%", background: C.accent2, color: "#0E1116", display: "flex", alignItems: "center", justifyContent: "center", fontWeight: 800, flexShrink: 0 },
  cardName: { fontWeight: 700, fontSize: 14.5 },
  cardMeta: { fontSize: 11.5, color: C.textDim, marginTop: 2 },
  statusBusy: { fontSize: 11, background: "rgba(226,87,76,.15)", color: C.danger, padding: "3px 9px", borderRadius: 20, fontWeight: 700, whiteSpace: "nowrap" },
  statusFree: { fontSize: 11, background: "rgba(79,174,124,.15)", color: C.success, padding: "3px 9px", borderRadius: 20, fontWeight: 700, whiteSpace: "nowrap" },
  statusLeave: { fontSize: 11, background: "rgba(242,169,59,.18)", color: C.accent, padding: "3px 9px", borderRadius: 20, fontWeight: 700, whiteSpace: "nowrap" },
  statusPermit: { fontSize: 11, background: "rgba(79,163,227,.18)", color: C.accent2, padding: "3px 9px", borderRadius: 20, fontWeight: 700, whiteSpace: "nowrap" },
  statusPermitActive: { fontSize: 11, background: "rgba(79,163,227,.32)", color: "#fff", padding: "3px 9px", borderRadius: 20, fontWeight: 700, whiteSpace: "nowrap" },
  statusAway: { fontSize: 11, background: "rgba(226,87,76,.28)", color: "#fff", padding: "3px 9px", borderRadius: 20, fontWeight: 700, whiteSpace: "nowrap" },
  assignBox: { display: "flex", flexDirection: "column", gap: 8 },
  timerBox: { display: "flex", flexDirection: "column", gap: 8, alignItems: "stretch", background: "#000", borderRadius: 10, padding: 12, border: `1px solid ${C.border}` },
  osdBig: { fontFamily: "'IBM Plex Mono', monospace", fontSize: 26, color: C.accent, textAlign: "center", letterSpacing: 1 },
  select: { width: "100%", background: C.panel2, border: `1px solid ${C.border}`, color: C.text, borderRadius: 8, padding: "8px 10px", fontSize: 13 },
  textarea: { width: "100%", background: C.panel2, border: `1px solid ${C.border}`, color: C.text, borderRadius: 8, padding: "10px", fontSize: 13.5, resize: "vertical" },
  btnStart: { display: "flex", alignItems: "center", justifyContent: "center", gap: 6, background: C.accent, color: "#0E1116", border: "none", borderRadius: 8, padding: "9px 10px", fontWeight: 700, fontSize: 13, cursor: "pointer" },
  btnStop: { flex: 1, display: "flex", alignItems: "center", justifyContent: "center", gap: 6, background: C.danger, color: "#fff", border: "none", borderRadius: 8, padding: "9px 10px", fontWeight: 700, fontSize: 13, cursor: "pointer" },
  btnGhostSmall: { display: "flex", alignItems: "center", justifyContent: "center", background: "transparent", border: `1px solid ${C.border}`, color: C.textDim, borderRadius: 8, padding: "9px 11px", cursor: "pointer" },
  btnPrimary: { display: "flex", alignItems: "center", gap: 7, background: C.accent, color: "#0E1116", border: "none", borderRadius: 9, padding: "10px 16px", fontWeight: 700, fontSize: 13.5, cursor: "pointer" },
  btnGhost: { display: "flex", alignItems: "center", gap: 6, background: "transparent", border: `1px solid ${C.border}`, color: C.text, borderRadius: 8, padding: "8px 13px", fontSize: 12.5, cursor: "pointer" },
  btnDanger: { display: "flex", alignItems: "center", background: "transparent", border: `1px solid ${C.border}`, color: C.danger, borderRadius: 8, padding: "8px 11px", cursor: "pointer" },
  btnQuick: { display: "flex", alignItems: "center", gap: 6, background: C.panel2, border: `1px solid ${C.border}`, color: C.text, borderRadius: 8, padding: "9px 13px", fontSize: 12.5, cursor: "pointer", fontWeight: 600 },
  btnWarnSmall: { display: "flex", alignItems: "center", justifyContent: "center", gap: 6, background: "transparent", border: `1px dashed ${C.danger}`, color: C.danger, borderRadius: 8, padding: "7px 10px", fontWeight: 600, fontSize: 12, cursor: "pointer" },
  btnNewDay: { display: "flex", alignItems: "center", justifyContent: "center", gap: 6, background: "transparent", border: `1px dashed ${C.textDim}`, color: C.textDim, borderRadius: 8, padding: "9px 10px", fontWeight: 600, fontSize: 11.5, cursor: "pointer" },
  checkboxRow: { display: "flex", alignItems: "flex-start", gap: 7, fontSize: 11, color: C.textDim, marginTop: 8, cursor: "pointer", lineHeight: 1.5 },
  quickBar: { display: "flex", gap: 14, flexWrap: "wrap", alignItems: "flex-end", background: C.panel, border: `1px solid ${C.border}`, borderRadius: 12, padding: 14, marginBottom: 16 },
  recordCard: { background: C.panel, border: `1px solid ${C.border}`, borderRadius: 14, padding: 16 },
  recordHead: { display: "flex", alignItems: "center", gap: 10, marginBottom: 10 },
  table: { width: "100%", borderCollapse: "collapse", marginTop: 8 },
  th: { textAlign: "right", fontSize: 11.5, color: C.textDim, padding: "7px 6px", borderBottom: `1px solid ${C.border}` },
  td: { fontSize: 12.5, padding: "7px 6px", borderBottom: `1px solid ${C.border}` },
  formCard: { background: C.panel, border: `1px solid ${C.border}`, borderRadius: 14, padding: 18, display: "flex", flexDirection: "column", gap: 14, marginBottom: 26 },
  formRow: { display: "flex", gap: 14, flexWrap: "wrap" },
  listItem: { background: C.panel, border: `1px solid ${C.border}`, borderRadius: 12, padding: "12px 16px", display: "flex", justifyContent: "space-between", alignItems: "center" },
};

export default App;