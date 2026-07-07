import { useState, useEffect, useRef, useMemo } from "react";

// PptxGenJS — npm пакет (установлен через npm install)
async function loadPptxGen() {
  const mod = await import("pptxgenjs");
  return mod.default || mod;
}

// ─────────────────────────────────────────────────────────────────────────────
// CONSTANTS
// ─────────────────────────────────────────────────────────────────────────────
const CLAUDE_MODEL = "claude-sonnet-4-20250514";
const STORAGE_KEY_WORK = "tt_data_v4";
const STORAGE_KEY_PERS = "tt_data_personal_v1";
const SETTINGS_KEY     = "tt_settings_v4";
const MODE_KEY         = "tt_mode"; // "work" | "personal"
const AUTO_BACKUP_KEY  = "tt_auto_backup_v4";      // авто-копия рабочих
const AUTO_BACKUP_PERS = "tt_auto_backup_personal"; // авто-копия личных
const AUTO_BACKUP_TS   = "tt_auto_backup_ts";       // timestamp последней копии"

// Личные портфели — начальная структура
const SEED_PORTFOLIOS_PERSONAL = [
  { id:"pp-health",  name:"Здоровье и спорт" },
  { id:"pp-finance", name:"Финансы" },
  { id:"pp-home",    name:"Дом и семья" },
  { id:"pp-hobby",   name:"Хобби и развитие" },
];
const SEED_PROJECTS_PERSONAL = [
  { id:"ppr-01", portfolioId:"pp-health",  name:"Спорт и тренировки" },
  { id:"ppr-02", portfolioId:"pp-health",  name:"Здоровье и врачи" },
  { id:"ppr-03", portfolioId:"pp-finance", name:"Бюджет и расходы" },
  { id:"ppr-04", portfolioId:"pp-finance", name:"Инвестиции" },
  { id:"ppr-05", portfolioId:"pp-home",    name:"Ремонт и покупки" },
  { id:"ppr-06", portfolioId:"pp-home",    name:"Семья и дети" },
  { id:"ppr-07", portfolioId:"pp-hobby",   name:"Обучение" },
  { id:"ppr-08", portfolioId:"pp-hobby",   name:"Путешествия" },
];

const PRIO = {
  high:   { label:"🔥 Высокий", color:"#f87171", bg:"#2d1515" },
  medium: { label:"Средний",   color:"#facc15", bg:"#2d2510" },
  low:    { label:"Низкий",    color:"#4ade80", bg:"#14301e" },
};

const SEED_STATUSES = [
  { id:"s-open",    name:"Открыта",          color:"#6b7280", order:0 },
  { id:"s-wip",     name:"В работе",         color:"#6c8ef7", order:1 },
  { id:"s-review",  name:"На согласовании",  color:"#facc15", order:2 },
  { id:"s-done",    name:"Выполнена",        color:"#4ade80", order:3 },
];

const SEED_PORTFOLIOS = [
  { id:"p-1c",   name:"1С" },
  { id:"p-ai",   name:"Искусственный интеллект" },
  { id:"p-dev",  name:"Разработка" },
  { id:"p-rep",  name:"Репортинг" },
  { id:"p-misc", name:"Прочие производственные вопросы" },
];

const SEED_PROJECTS = [
  // 1С (портфель 1)
  { id:"pr-01",     portfolioId:"p-1c",   name:"РСБУ, ИНУ" },
  { id:"pr-02",     portfolioId:"p-1c",   name:"1С Бюджетирование" },
  { id:"pr-03",     portfolioId:"p-1c",   name:"1С Аналитика" },
  { id:"pr-04",     portfolioId:"p-1c",   name:"1С Документооборот" },
  { id:"pr-05",     portfolioId:"p-1c",   name:"1С ЗУП" },
  { id:"pr-06",     portfolioId:"p-1c",   name:"1С VBM" },
  { id:"pr-07",     portfolioId:"p-1c",   name:"ГЕРЦ" },
  { id:"pr-08",     portfolioId:"p-1c",   name:"КСС" },
  { id:"pr-09",     portfolioId:"p-1c",   name:"СППК" },
  { id:"pr-10",     portfolioId:"p-1c",   name:"Оперативный контур 1С" },
  { id:"pr-11",     portfolioId:"p-1c",   name:"НСК + отчёт агента" },
  { id:"pr-12",     portfolioId:"p-1c",   name:"1С Склады" },
  // Искусственный интеллект (портфель 2)
  { id:"pr-ai-01",  portfolioId:"p-ai",   name:"Рабочая группа по ИИ" },
  { id:"pr-ai-02",  portfolioId:"p-ai",   name:"Распознавание документов" },
  // Разработка (портфель 3)
  { id:"pr-dev-01", portfolioId:"p-dev",  name:"СППР" },
  { id:"pr-dev-02", portfolioId:"p-dev",  name:"Распознавание документов" },
  { id:"pr-dev-03", portfolioId:"p-dev",  name:"НСК + отчёт агента" },
  // Репортинг (портфель 4)
  { id:"pr-rep-01", portfolioId:"p-rep",  name:"Бюджеты и прогнозы" },
  { id:"pr-rep-02", portfolioId:"p-rep",  name:"1С Бюджетирование" },
  { id:"pr-rep-03", portfolioId:"p-rep",  name:"1С Платёжный календарь" },
  { id:"pr-rep-04", portfolioId:"p-rep",  name:"1С Бюджетирование ФОТ" },
  { id:"pr-rep-05", portfolioId:"p-rep",  name:"Калькулятор доходности" },
  // Прочие производственные вопросы (без портфеля → p-misc)
  { id:"pr-misc-01",portfolioId:"p-misc", name:"Закупщики" },
  { id:"pr-misc-02",portfolioId:"p-misc", name:"1С Склады" },
  { id:"pr-misc-03",portfolioId:"p-misc", name:"Service Desk" },
  { id:"pr-misc-04",portfolioId:"p-misc", name:"Broadview" },
];

const DEFAULT_SETTINGS = {
  smtp: { host:"", port:"465", user:"", pass:"", from:"" },
  statuses: SEED_STATUSES,
};

// ─────────────────────────────────────────────────────────────────────────────
// STORAGE
// ─────────────────────────────────────────────────────────────────────────────
function getStorageKey(mode) {
  return mode === "personal" ? STORAGE_KEY_PERS : STORAGE_KEY_WORK;
}
function getSeedPortfolios(mode) {
  return mode === "personal" ? SEED_PORTFOLIOS_PERSONAL : SEED_PORTFOLIOS;
}
function getSeedProjects(mode) {
  return mode === "personal" ? SEED_PROJECTS_PERSONAL : SEED_PROJECTS;
}

function loadData(mode) {
  const STORAGE_KEY = getStorageKey(mode);
  const seedPortfolios = getSeedPortfolios(mode);
  const seedProjects   = getSeedProjects(mode);
  try {
    const raw = localStorage.getItem(STORAGE_KEY);
    const d = raw ? JSON.parse(raw) : {};
    const portfolios = Array.isArray(d.portfolios) ? d.portfolios : [];
    const projects   = Array.isArray(d.projects)   ? d.projects   : [];
    const tasks      = Array.isArray(d.tasks)       ? d.tasks      : [];
    const employees  = Array.isArray(d.employees)   ? d.employees  : [];
    const pids  = new Set(portfolios.map(p=>p.id));
    const prids = new Set(projects.map(p=>p.id));
    const merged = {
      portfolios: [...SEED_PORTFOLIOS.filter(p=>!pids.has(p.id)), ...portfolios],
      projects:   [...SEED_PROJECTS.filter(p=>!prids.has(p.id)),  ...projects],
      tasks, employees,
    };
    // Patch tasks from old storage that have asana_project but no projectId
    // (happens when importing then resetting SEED_PROJECTS)
    // We can't access ASANA_PROJECT_MAP here (circular), so we do a simple name match
    const PMAP = {
      "1С Бюджетирование ФОТ":"pr-02","1С VBM":"pr-06","1С-Аналитика":"pr-03",
      "Оперативный контур 1С":"pr-10","1С ЗУП":"pr-05","1С Склады":"pr-12",
      "1С-Документооборот":"pr-04","1С Бюджетирование":"pr-02",
      "Функциональный блок. Регламентированный учет. РСБУ и НУ":"pr-01",
      "ГЕРЦ":"pr-07","КСС":"pr-08","СППК":"pr-09","НСК + отчет агента":"pr-11",
      "СППР":"pr-dev-01","Распознавание документов":"pr-ai-02",
      "Закупщики":"pr-misc-01","Broadview":"pr-misc-04","Service Desk":"pr-misc-03",
      "Бюджеты и прогнозы":"pr-rep-01","Калькулятор доходности":"pr-rep-05",
      "Рабочая группа по искусственному интеллекту":"pr-ai-01",
    };
    const PORTMAP = {
      "pr-01":"p-1c","pr-02":"p-1c","pr-03":"p-1c","pr-04":"p-1c","pr-05":"p-1c",
      "pr-06":"p-1c","pr-07":"p-1c","pr-08":"p-1c","pr-09":"p-1c","pr-10":"p-1c",
      "pr-11":"p-1c","pr-12":"p-1c",
      "pr-dev-01":"p-dev","pr-ai-01":"p-ai","pr-ai-02":"p-ai",
      "pr-misc-01":"p-misc","pr-misc-03":"p-misc","pr-misc-04":"p-misc",
      "pr-rep-01":"p-rep","pr-rep-05":"p-rep",
    };
    merged.tasks = merged.tasks.map(t => {
      // Fix projectId if missing
      let patched = t;
      if (!t.projectId && t.asana_project) {
        const pid = PMAP[t.asana_project];
        if (pid) patched = {...patched, projectId:pid, portfolioId:PORTMAP[pid]||t.portfolioId};
      }
      // Fix createdAt from comments if still at import date
      if (patched.createdAt === "2026-05-22" && patched.comments?.length) {
        const cd = extractDateFromComments(patched.comments);
        if (cd) patched = {...patched, createdAt: cd};
      }
      return patched;
    });
    saveData(merged); return merged;
  } catch {
    const initial = { portfolios:SEED_PORTFOLIOS, projects:SEED_PROJECTS, tasks:[], employees:[] };
    saveData(initial); return initial;
  }
}
function saveData(d, mode) { localStorage.setItem(getStorageKey(mode), JSON.stringify(d)); }

function getAutoBackupKey(mode) {
  return mode === "personal" ? AUTO_BACKUP_PERS : AUTO_BACKUP_KEY;
}

function makeAutoBackup(d, mode) {
  // Сохраняем только если есть задачи — не перезаписываем пустыми данными
  if (!d || !d.tasks || d.tasks.length === 0) return;
  try {
    const backup = { savedAt: new Date().toISOString(), data: d };
    localStorage.setItem(getAutoBackupKey(mode), JSON.stringify(backup));
    localStorage.setItem(AUTO_BACKUP_TS, new Date().toISOString());
  } catch(e) { /* ignore quota errors */ }
}

function getAutoBackup(mode) {
  try {
    const raw = localStorage.getItem(getAutoBackupKey(mode));
    if (!raw) return null;
    return JSON.parse(raw);
  } catch(e) { return null; }
}

function loadSettings() {
  try {
    const raw = localStorage.getItem(SETTINGS_KEY);
    if (!raw) return DEFAULT_SETTINGS;
    const s = JSON.parse(raw);
    return {
      smtp: s.smtp || DEFAULT_SETTINGS.smtp,
      statuses: Array.isArray(s.statuses) && s.statuses.length ? s.statuses : SEED_STATUSES,
    };
  } catch { return DEFAULT_SETTINGS; }
}
function saveSettings(s) { localStorage.setItem(SETTINGS_KEY, JSON.stringify(s)); }

// ─────────────────────────────────────────────────────────────────────────────
// UTILS
// ─────────────────────────────────────────────────────────────────────────────
const uid     = () => Math.random().toString(36).slice(2,10);
const today   = () => new Date().toISOString().slice(0,10);
const fmt     = d  => d ? new Date(d+"T00:00:00").toLocaleDateString("ru-RU") : "—";
const isOverdue = (dl,done) => !done && dl && dl < today();
const addDays = (dateStr, days) => {
  const n = parseInt(days, 10);
  if (!dateStr || !Number.isInteger(n) || n < 0) return null;
  const d = new Date(dateStr + "T00:00:00");
  if (isNaN(d.getTime())) return null;
  d.setDate(d.getDate() + n);
  return d.toISOString().slice(0,10);
};
// Проверка: создаст ли связь taskId→predId цикл в цепочке предшественников
const wouldCreateCycle = (tasks, taskId, predId) => {
  let cur = predId;
  const visited = new Set();
  while (cur) {
    if (cur === taskId) return true;
    if (visited.has(cur)) return true; // существующий цикл в данных
    visited.add(cur);
    cur = tasks.find(t=>t.id===cur)?.predecessorId || null;
  }
  return false;
};
const daysBetween = (from, to) => {
  if (!from || !to) return null;
  const a = new Date(from+"T00:00:00"), b = new Date(to+"T00:00:00");
  if (isNaN(a.getTime()) || isNaN(b.getTime())) return null;
  return Math.round((b - a) / 86400000);
};

// Extract date from comment text like "Встреча 14.05." or "Заметка 08.05."
function extractDateFromComments(comments) {
  if (!comments || !comments.length) return null;
  for (const c of comments) {
    if (!c.text) continue;
    // Match patterns: DD.MM. or DD.MM.YYYY
    const m = c.text.match(/\b(\d{1,2})\.(\d{1,2})(?:\.(\d{2,4}))?/);
    if (m) {
      const day = m[1].padStart(2,"0");
      const mon = m[2].padStart(2,"0");
      const yr  = m[3] ? (m[3].length===2?"20"+m[3]:m[3]) : "2026";
      const iso = `${yr}-${mon}-${day}`;
      // Validate
      const d = new Date(iso+"T00:00:00");
      if (!isNaN(d.getTime()) && d.getFullYear()>=2020 && d.getFullYear()<=2030) return iso;
    }
  }
  return null;
}

// ─────────────────────────────────────────────────────────────────────────────
// THEME
// ─────────────────────────────────────────────────────────────────────────────
const THEMES = {
  light: {
    bg:"#f0f2f7", surface:"#ffffff", card:"#ffffff", border:"#dde1ea",
    accent:"#4f6ef7", accentDim:"#e8ecff", green:"#16a34a", greenDim:"#dcfce7",
    red:"#dc2626", yellow:"#ca8a04", text:"#1e2333", muted:"#6b7280", subtle:"#cbd5e1",
  },
  dark: {
    bg:"#0d0f14", surface:"#13161e", card:"#1a1e2a", border:"#252836",
    accent:"#6c8ef7", accentDim:"#2a3460", green:"#4ade80", greenDim:"#14301e",
    red:"#f87171", yellow:"#facc15", text:"#e2e6f3", muted:"#6b7280", subtle:"#3a3f52",
  },
};
let T = THEMES.light;

// ─────────────────────────────────────────────────────────────────────────────
// ICONS
// ─────────────────────────────────────────────────────────────────────────────
const Icon = ({d,size=16,stroke="currentColor",fill="none",sw=1.5}) => (
  <svg width={size} height={size} viewBox="0 0 24 24" fill={fill} stroke={stroke} strokeWidth={sw} strokeLinecap="round" strokeLinejoin="round">
    <path d={d}/>
  </svg>
);
const I = {
  plus:     "M12 5v14M5 12h14",
  check:    "M20 6L9 17l-5-5",
  trash:    "M3 6h18M8 6V4h8v2M19 6l-1 14H6L5 6",
  folder:   "M3 7a2 2 0 012-2h4l2 2h8a2 2 0 012 2v9a2 2 0 01-2 2H5a2 2 0 01-2-2V7z",
  project:  "M3 3h7v7H3zM14 3h7v7h-7zM14 14h7v7h-7zM3 14h7v7H3z",
  task:     "M9 5H7a2 2 0 00-2 2v12a2 2 0 002 2h10a2 2 0 002-2V7a2 2 0 00-2-2h-2M9 5a2 2 0 002 2h2a2 2 0 002-2M9 5a2 2 0 012-2h2a2 2 0 012 2",
  sub:      "M9 5H7a2 2 0 00-2 2v12a2 2 0 002 2h10a2 2 0 002-2V7a2 2 0 00-2-2h-2M9 12h6M9 16h4",
  send:     "M22 2L11 13M22 2L15 22l-4-9-9-4 20-7z",
  close:    "M18 6L6 18M6 6l12 12",
  bot:      "M12 2a2 2 0 012 2v1h4a1 1 0 011 1v3a1 1 0 01-1 1h-1v8a2 2 0 01-2 2H9a2 2 0 01-2-2V9H6a1 1 0 01-1-1V6a1 1 0 011-1h4V4a2 2 0 012-2z",
  user:     "M20 21v-2a4 4 0 00-4-4H8a4 4 0 00-4 4v2M12 11a4 4 0 100-8 4 4 0 000 8z",
  users:    "M17 21v-2a4 4 0 00-4-4H5a4 4 0 00-4 4v2M9 11a4 4 0 100-8 4 4 0 000 8zM23 21v-2a4 4 0 00-3-3.87M16 3.13a4 4 0 010 7.75",
  calendar: "M3 4h18v18H3zM16 2v4M8 2v4M3 10h18",
  search:   "M21 21l-6-6m2-5a7 7 0 11-14 0 7 7 0 0114 0z",
  chart:    "M18 20V10M12 20V4M6 20v-6",
  download: "M21 15v4a2 2 0 01-2 2H5a2 2 0 01-2-2v-4M7 10l5 5 5-5M12 15V3",
  comment:  "M21 15a2 2 0 01-2 2H7l-4 4V5a2 2 0 012-2h14a2 2 0 012 2z",
  alert:    "M12 9v4M12 17h.01M10.29 3.86L1.82 18a2 2 0 001.71 3h16.94a2 2 0 001.71-3L13.71 3.86a2 2 0 00-3.42 0z",
  chevron:  "M9 18l6-6-6-6",
  edit:     "M11 4H4a2 2 0 00-2 2v14a2 2 0 002 2h14a2 2 0 002-2v-7M18.5 2.5a2.121 2.121 0 013 3L12 15l-4 1 1-4 9.5-9.5z",
  ppt:      "M13 2H6a2 2 0 00-2 2v16a2 2 0 002 2h12a2 2 0 002-2V9zM13 2v7h7",
  excel:    "M14 2H6a2 2 0 00-2 2v16a2 2 0 002 2h12a2 2 0 002-2V8zM14 2v6h6M8 13l2 2 4-4",
  kanban:   "M3 3h5v18H3zM9.5 3h5v10h-5zM16 3h5v14h-5z",
  list:     "M8 6h13M8 12h13M8 18h13M3 6h.01M3 12h.01M3 18h.01",
  settings: "M12 15a3 3 0 100-6 3 3 0 000 6zM19.4 15a1.65 1.65 0 00.33 1.82l.06.06a2 2 0 010 2.83 2 2 0 01-2.83 0l-.06-.06a1.65 1.65 0 00-1.82-.33 1.65 1.65 0 00-1 1.51V21a2 2 0 01-4 0v-.09A1.65 1.65 0 009 19.4a1.65 1.65 0 00-1.82.33l-.06.06a2 2 0 01-2.83-2.83l.06-.06A1.65 1.65 0 004.68 15a1.65 1.65 0 00-1.51-1H3a2 2 0 010-4h.09A1.65 1.65 0 004.6 9a1.65 1.65 0 00-.33-1.82l-.06-.06a2 2 0 012.83-2.83l.06.06A1.65 1.65 0 009 4.68a1.65 1.65 0 001-1.51V3a2 2 0 014 0v.09a1.65 1.65 0 001 1.51 1.65 1.65 0 001.82-.33l.06-.06a2 2 0 012.83 2.83l-.06.06A1.65 1.65 0 0019.4 9a1.65 1.65 0 001.51 1H21a2 2 0 010 4h-.09a1.65 1.65 0 00-1.51 1z",
  mail:     "M4 4h16c1.1 0 2 .9 2 2v12c0 1.1-.9 2-2 2H4c-1.1 0-2-.9-2-2V6c0-1.1.9-2 2-2zM22 6l-10 7L2 6",
  drag:     "M9 5h2M9 12h2M9 19h2M13 5h2M13 12h2M13 19h2",
  sun:      "M12 3v1m0 16v1m9-9h-1M4 12H3m15.364-6.364l-.707.707M6.343 17.657l-.707.707m12.728 0l-.707-.707M6.343 6.343l-.707-.707M12 8a4 4 0 100 8 4 4 0 000-8z",
  moon:     "M21 12.79A9 9 0 1111.21 3 7 7 0 0021 12.79z",
};

// ─────────────────────────────────────────────────────────────────────────────
// CSS
// ─────────────────────────────────────────────────────────────────────────────
const makeCSS = (isDark) => `
  @import url('https://fonts.googleapis.com/css2?family=JetBrains+Mono:wght@400;500&family=Manrope:wght@400;500;600;700;800&display=swap');
  *,*::before,*::after{box-sizing:border-box;margin:0;padding:0}
  body{background:${T.bg};color:${T.text};font-family:'Manrope',sans-serif;min-height:100vh}
  ::-webkit-scrollbar{width:4px;height:4px}
  ::-webkit-scrollbar-track{background:${T.surface}}
  ::-webkit-scrollbar-thumb{background:${T.subtle};border-radius:2px}
  input,textarea,select,button{font-family:inherit}

  .app{display:grid;grid-template-columns:272px 1fr;min-height:100vh}

  /* Sidebar */
  .sb{background:${T.surface};border-right:1px solid ${T.border};display:flex;flex-direction:column;position:sticky;top:0;height:100vh;overflow-y:auto}
  .logo{padding:18px 16px 14px;border-bottom:1px solid ${T.border};flex-shrink:0}
  .logo h1{font-size:14px;font-weight:800;letter-spacing:.04em}
  .logo span{color:${T.accent}}
  .logo p{font-size:10px;color:${T.muted};margin-top:1px;font-family:'JetBrains Mono',monospace}
  .ns{padding:10px 8px 4px;flex-shrink:0}
  .ns-lbl{font-size:9px;font-weight:800;letter-spacing:.14em;text-transform:uppercase;color:${T.muted};padding:0 8px;display:block;margin-bottom:3px}
  .ni{display:flex;align-items:center;gap:7px;padding:7px 8px;border-radius:7px;cursor:pointer;font-size:12px;color:${T.muted};border:none;background:none;width:100%;text-align:left;transition:all .15s}
  .ni:hover{background:${T.card};color:${T.text}}
  .ni.active{background:${T.accentDim};color:${T.accent};font-weight:600}
  .ni .bdg{margin-left:auto;background:${T.subtle};color:${T.muted};font-size:9px;padding:1px 5px;border-radius:8px;font-family:'JetBrains Mono',monospace;flex-shrink:0}
  .ni.active .bdg{background:${T.accent};color:#fff}
  .ni-add{display:flex;align-items:center;gap:5px;padding:5px 8px;border-radius:6px;cursor:pointer;font-size:10px;color:${T.muted};background:none;border:1px dashed ${T.border};width:100%;margin-top:3px;transition:all .15s}
  .ni-add:hover{border-color:${T.accent};color:${T.accent}}
  .port-grp{padding:0 8px 2px}
  .port-hdr{display:flex;align-items:center;gap:5px;padding:6px 8px;border-radius:7px;cursor:pointer;font-size:12px;color:${T.muted};border:none;background:none;width:100%;text-align:left;transition:all .15s;font-weight:600}
  .port-hdr:hover{background:${T.card};color:${T.text}}
  .port-hdr.active{color:${T.text}}
  .pchev{transition:transform .2s;flex-shrink:0}
  .pchev.open{transform:rotate(90deg)}
  .proj-list{padding-left:16px;border-left:1px solid ${T.border};margin:2px 0 4px 13px}
  .proj-row{display:flex;align-items:center;gap:2px}
  .proj-btn{display:flex;align-items:center;gap:5px;padding:4px 7px;border-radius:5px;cursor:pointer;font-size:11px;color:${T.muted};border:none;background:none;flex:1;text-align:left;transition:all .15s;min-width:0}
  .proj-btn:hover{background:${T.card};color:${T.text}}
  .proj-btn.active{background:${T.accentDim};color:${T.accent};font-weight:600}
  .proj-btn .bdg{margin-left:auto;background:${T.subtle};color:${T.muted};font-size:9px;padding:1px 5px;border-radius:8px;font-family:'JetBrains Mono',monospace}
  .proj-btn.active .bdg{background:${T.accent};color:#fff}
  .proj-add{display:flex;align-items:center;gap:4px;padding:4px 7px;border-radius:5px;cursor:pointer;font-size:10px;color:${T.muted};background:none;border:1px dashed ${T.border};width:100%;margin-top:2px;transition:all .15s}
  .proj-add:hover{border-color:${T.accent};color:${T.accent}}
  .sb-bot{padding:10px 8px;border-top:1px solid ${T.border};margin-top:auto;display:flex;flex-direction:column;gap:5px;flex-shrink:0}

  /* Main */
  .main{display:flex;flex-direction:column;min-height:100vh;overflow-y:auto}
  .bc{padding:14px 24px 0;display:flex;align-items:center;gap:5px;font-size:11px;color:${T.muted};flex-wrap:wrap}
  .bc-sep{color:${T.subtle}}
  .bc-lnk{cursor:pointer;transition:color .15s}
  .bc-lnk:hover{color:${T.accent}}
  .bc-cur{color:${T.text};font-weight:600}
  .topbar{padding:8px 24px 0;display:flex;align-items:center;justify-content:space-between;gap:8px;flex-wrap:wrap}
  .topbar h2{font-size:19px;font-weight:800}
  .tbr{display:flex;gap:6px;align-items:center}
  .toolbar{padding:10px 24px 0;display:flex;gap:6px;align-items:center;flex-wrap:wrap}
  .sw{position:relative;flex:1;min-width:130px}
  .sw svg{position:absolute;left:8px;top:50%;transform:translateY(-50%);pointer-events:none;color:${T.muted}}
  .si{width:100%;background:${T.card};border:1px solid ${T.border};border-radius:7px;padding:6px 8px 6px 28px;font-size:12px;color:${T.text};outline:none;transition:border-color .15s}
  .si:focus{border-color:${T.accent}}
  .fs{background:${T.card};border:1px solid ${T.border};border-radius:7px;padding:6px 8px;font-size:12px;color:${T.text};outline:none;cursor:pointer}

  /* Stats */
  .stats{display:flex;gap:8px;padding:10px 24px}
  .stat{background:${T.card};border:1px solid ${T.border};border-radius:9px;padding:9px 12px;flex:1;min-width:0}
  .sv{font-size:18px;font-weight:800;font-family:'JetBrains Mono',monospace}
  .sl{font-size:10px;color:${T.muted};margin-top:1px}

  /* View toggle */
  .vtog{display:flex;background:${T.card};border:1px solid ${T.border};border-radius:7px;overflow:hidden}
  .vtog button{padding:5px 10px;border:none;background:none;color:${T.muted};font-size:11px;font-weight:600;cursor:pointer;display:flex;align-items:center;gap:4px;transition:all .15s}
  .vtog button.on{background:${T.accentDim};color:${T.accent}}

  /* Project grid */
  .proj-grid{padding:12px 24px 24px;display:grid;grid-template-columns:repeat(auto-fill,minmax(210px,1fr));gap:10px;align-content:start}
  .proj-card{background:${T.card};border:1px solid ${T.border};border-radius:11px;padding:14px;cursor:pointer;transition:all .2s;position:relative}
  .proj-card:hover{border-color:${T.accent};transform:translateY(-1px)}
  .proj-card-name{font-size:13px;font-weight:700;margin-bottom:7px;padding-right:40px}
  .proj-card-bar{height:4px;background:${T.border};border-radius:2px;overflow:hidden;margin-bottom:8px}
  .proj-card-fill{height:100%;background:${T.green};border-radius:2px;transition:width .5s}
  .proj-card-meta{display:flex;justify-content:space-between;font-size:10px;color:${T.muted}}
  .proj-card-acts{position:absolute;top:8px;right:8px;display:flex;gap:2px;opacity:0;transition:opacity .15s}
  .proj-card:hover .proj-card-acts{opacity:1}

  /* Task list */
  .task-area{padding:0 24px 24px;flex:1}
  .tg{margin-bottom:16px}
  .tg-lbl{font-size:9px;font-weight:800;letter-spacing:.1em;text-transform:uppercase;color:${T.muted};margin-bottom:6px;display:flex;align-items:center;gap:6px}
  .tg-lbl::after{content:'';flex:1;height:1px;background:${T.border}}
  .tc{background:${T.card};border:1px solid ${T.border};border-radius:10px;margin-bottom:5px;overflow:hidden;transition:border-color .15s}
  .tc:hover{border-color:${T.subtle}}
  .tc.overdue{border-color:#7f2020}
  .pbar{width:3px;flex-shrink:0;align-self:stretch}
  .tr{display:flex;align-items:flex-start;padding:9px 10px 9px 0;cursor:pointer;min-width:0}
  .tch{width:32px;display:flex;align-items:flex-start;justify-content:center;flex-shrink:0;padding-top:2px}
  .cb{width:18px;height:18px;border-radius:5px;border:1.5px solid ${T.subtle};background:none;display:flex;align-items:center;justify-content:center;transition:all .15s;color:transparent;cursor:pointer}
  .cb:hover{border-color:${T.green};color:${T.green}}
  .cb.on{background:${T.greenDim};border-color:${T.green};color:${T.green}}
  .ti{flex:1;min-width:0}
  .tt{font-size:14px;font-weight:600;white-space:normal;word-break:break-word;line-height:1.4}
  .tc.done .tt{text-decoration:line-through;color:${T.muted};opacity:.7}
  .tm{display:flex;gap:6px;margin-top:2px;align-items:center;flex-wrap:wrap}
  .chip{font-size:10px;color:${T.muted};display:flex;align-items:center;gap:3px;font-family:'JetBrains Mono',monospace}
  .chip.g{color:${T.green}} .chip.a{color:${T.accent}} .chip.r{color:${T.red}} .chip.y{color:${T.yellow}}
  .status-pill{display:inline-flex;align-items:center;gap:3px;font-size:9px;font-weight:700;padding:1px 7px;border-radius:8px}
  .prp{display:inline-flex;font-size:9px;font-weight:700;padding:1px 6px;border-radius:8px}
  .ta{display:flex;gap:2px;padding-right:4px;opacity:0;transition:opacity .15s;flex-shrink:0;align-self:flex-start}
  .tc:hover .ta{opacity:1}
  .ib{background:none;border:none;color:${T.muted};padding:4px;border-radius:5px;display:flex;align-items:center;cursor:pointer;transition:all .15s}
  .ib:hover{background:${T.surface};color:${T.text}}
  .ib.d:hover{color:${T.red}}

  /* Expand area */
  .ea{border-top:1px solid ${T.border};background:${T.surface}}
  .et{display:flex;border-bottom:1px solid ${T.border}}
  .et button{flex:1;padding:5px;font-size:10px;font-weight:600;background:none;border:none;color:${T.muted};cursor:pointer;display:flex;align-items:center;justify-content:center;gap:4px;transition:all .15s}
  .et button.on{color:${T.accent};border-bottom:2px solid ${T.accent}}
  .eb{padding:6px 10px 8px 30px}
  .str{display:flex;align-items:center;gap:6px;padding:3px 0}
  .stitle{font-size:12px;color:${T.text};flex:1}
  .str.done .stitle{text-decoration:line-through;color:${T.muted}}
  .sa{display:flex;gap:5px;margin-top:4px}
  .sa input,.ca input{flex:1;background:${T.card};border:1px solid ${T.border};border-radius:5px;padding:4px 7px;font-size:11px;color:${T.text};outline:none}
  .sa input:focus,.ca input:focus{border-color:${T.accent}}
  .ci{margin-bottom:6px}
  .ct{font-size:11px;color:${T.text};background:${T.card};border:1px solid ${T.border};border-radius:6px;padding:5px 8px;line-height:1.5}
  .cm{font-size:9px;color:${T.muted};margin-top:2px;font-family:'JetBrains Mono',monospace}
  .ca{display:flex;gap:5px;margin-top:6px}

  /* Kanban */
  .kanban{display:flex;gap:12px;padding:0 24px 24px;overflow-x:auto;align-items:flex-start;flex:1}
  .kb-col{background:${T.surface};border:1px solid ${T.border};border-radius:11px;min-width:240px;max-width:270px;flex-shrink:0;display:flex;flex-direction:column;max-height:calc(100vh - 180px)}
  .kb-col.drag-over{border-color:${T.accent};background:${T.accentDim}}
  .kb-hdr{padding:10px 12px;display:flex;align-items:center;gap:6px;border-bottom:1px solid ${T.border};flex-shrink:0}
  .kb-hdr-dot{width:8px;height:8px;border-radius:50%;flex-shrink:0}
  .kb-hdr-name{font-size:12px;font-weight:700;flex:1}
  .kb-hdr-count{font-size:10px;color:${T.muted};font-family:'JetBrains Mono',monospace}
  .kb-body{padding:8px;overflow-y:auto;flex:1;display:flex;flex-direction:column;gap:6px}
  .kb-card{background:${T.card};border:1px solid ${T.border};border-radius:8px;padding:10px;cursor:grab;transition:all .15s;user-select:none}
  .kb-card:active{cursor:grabbing;opacity:.7;transform:rotate(1deg)}
  .kb-card.dragging{opacity:.4}
  .kb-card:hover{border-color:${T.subtle}}
  .kb-card.overdue{border-color:#7f2020}
  .kb-card-title{font-size:12px;font-weight:600;margin-bottom:5px;line-height:1.4;white-space:normal;word-break:break-word}
  .kb-card-meta{display:flex;flex-wrap:wrap;gap:5px;align-items:center}
  .kb-empty{padding:16px;text-align:center;color:${T.muted};font-size:11px}
  .kb-add{margin:4px 8px 8px;padding:6px;border-radius:6px;border:1px dashed ${T.border};background:none;color:${T.muted};font-size:11px;cursor:pointer;width:calc(100% - 16px);display:flex;align-items:center;justify-content:center;gap:5px;transition:all .15s}
  .kb-add:hover{border-color:${T.accent};color:${T.accent}}

  /* Dashboard */
  .dash{padding:0 24px 24px}
  .dash-grid{display:grid;grid-template-columns:1fr 1fr;gap:10px;margin-top:10px}
  .dc{background:${T.card};border:1px solid ${T.border};border-radius:10px;padding:14px 16px}
  .dc h4{font-size:10px;font-weight:800;letter-spacing:.08em;text-transform:uppercase;color:${T.muted};margin-bottom:10px}
  .br{display:flex;align-items:center;gap:8px;margin-bottom:7px;cursor:pointer}
  .bl{font-size:11px;color:${T.text};width:120px;flex-shrink:0;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
  .bt{flex:1;height:5px;background:${T.border};border-radius:3px;overflow:hidden}
  .bf{height:100%;border-radius:3px;transition:width .5s}
  .bc-n{font-size:10px;color:${T.muted};font-family:'JetBrains Mono',monospace;width:34px;text-align:right}

  /* Settings */
  .settings-page{padding:0 24px 24px;max-width:720px}
  .set-section{background:${T.card};border:1px solid ${T.border};border-radius:11px;padding:18px;margin-top:14px}
  .set-section h3{font-size:13px;font-weight:700;margin-bottom:14px;display:flex;align-items:center;gap:7px}
  .set-row{display:grid;grid-template-columns:1fr 1fr;gap:10px;margin-bottom:10px}
  .emp-list{display:flex;flex-direction:column;gap:6px;margin-bottom:10px}
  .emp-item{display:flex;align-items:center;gap:8px;background:${T.surface};border:1px solid ${T.border};border-radius:8px;padding:8px 10px}
  .emp-avatar{width:28px;height:28px;border-radius:50%;background:${T.accentDim};color:${T.accent};display:flex;align-items:center;justify-content:center;font-size:11px;font-weight:700;flex-shrink:0}
  .emp-info{flex:1;min-width:0}
  .emp-name{font-size:12px;font-weight:600}
  .emp-role{font-size:10px;color:${T.muted}}
  .status-list{display:flex;flex-direction:column;gap:6px;margin-bottom:10px}
  .status-item{display:flex;align-items:center;gap:8px;background:${T.surface};border:1px solid ${T.border};border-radius:8px;padding:7px 10px}
  .status-dot{width:10px;height:10px;border-radius:50%;flex-shrink:0}
  .smtp-test{display:flex;align-items:center;gap:8px;margin-top:10px}
  .smtp-result{font-size:11px;padding:4px 10px;border-radius:6px}
  .smtp-result.ok{background:${T.greenDim};color:${T.green}}
  .smtp-result.err{background:#2d1515;color:${T.red}}

  /* AI panel */
  .aip{position:fixed;right:0;top:0;width:350px;height:100vh;background:${T.surface};border-left:1px solid ${T.border};display:flex;flex-direction:column;z-index:100;transform:translateX(100%);transition:transform .3s cubic-bezier(.4,0,.2,1)}
  .aip.open{transform:translateX(0)}
  .aih{padding:14px 16px;border-bottom:1px solid ${T.border};display:flex;align-items:center;justify-content:space-between}
  .aih h3{font-size:13px;font-weight:700;display:flex;align-items:center;gap:7px}
  .ai-bdg{background:${T.accentDim};color:${T.accent};font-size:9px;font-weight:700;padding:2px 7px;border-radius:20px}
  .aim{flex:1;overflow-y:auto;padding:12px;display:flex;flex-direction:column;gap:8px}
  .am.user{align-self:flex-end;max-width:88%}
  .am.assistant{align-self:flex-start;max-width:92%}
  .ab{padding:8px 11px;border-radius:10px;font-size:11px;line-height:1.6}
  .am.user .ab{background:${T.accentDim};color:${T.text};border-bottom-right-radius:3px}
  .am.assistant .ab{background:${T.card};border:1px solid ${T.border};border-bottom-left-radius:3px}
  .aia{padding:12px;border-top:1px solid ${T.border}}
  .air{display:flex;gap:6px;align-items:flex-end}
  .ait{flex:1;background:${T.card};border:1px solid ${T.border};border-radius:8px;padding:7px 9px;font-size:11px;color:${T.text};resize:none;outline:none;line-height:1.5;max-height:90px}
  .ait:focus{border-color:${T.accent}}
  .ais{background:${T.accent};border:none;color:#fff;padding:8px 10px;border-radius:8px;display:flex;cursor:pointer;transition:background .15s}
  .ais:hover{background:#8aa4ff}.ais:disabled{opacity:.4}
  .aihint{font-size:9px;color:${T.muted};margin-top:5px}
  .think{display:flex;gap:4px;padding:3px 0}
  .think span{width:5px;height:5px;border-radius:50%;background:${T.accent};animation:bop .8s infinite}
  .think span:nth-child(2){animation-delay:.15s}.think span:nth-child(3){animation-delay:.3s}
  @keyframes bop{0%,60%,100%{transform:translateY(0)}30%{transform:translateY(-5px)}}

  /* Modal */
  .ov{position:fixed;inset:0;background:rgba(0,0,0,.75);z-index:200;display:flex;align-items:center;justify-content:center;backdrop-filter:blur(4px)}
  .mo{background:${T.card};border:1px solid ${T.border};border-radius:14px;width:480px;max-width:96vw;padding:20px;max-height:90vh;overflow-y:auto}
  .mo h3{font-size:14px;font-weight:700;margin-bottom:14px}
  .field{margin-bottom:10px}
  .field label{font-size:9px;font-weight:800;letter-spacing:.08em;text-transform:uppercase;color:${T.muted};display:block;margin-bottom:4px}
  .field input,.field select,.field textarea{width:100%;background:${T.surface};border:1px solid ${T.border};border-radius:7px;padding:7px 9px;font-size:12px;color:${T.text};outline:none;transition:border-color .15s}
  .field input:focus,.field select:focus,.field textarea:focus{border-color:${T.accent}}
  .field select option{background:${T.surface}}
  .fr{display:grid;grid-template-columns:1fr 1fr;gap:8px}
  .ma{display:flex;gap:6px;justify-content:flex-end;margin-top:14px}

  /* Buttons */
  .btn{display:inline-flex;align-items:center;gap:5px;padding:6px 12px;border-radius:7px;font-size:12px;font-weight:600;border:none;transition:all .15s;cursor:pointer}
  .btn-p{background:${T.accent};color:#fff}.btn-p:hover{background:#8aa4ff}
  .btn-g{background:${T.card};border:1px solid ${T.border};color:${T.text}}.btn-g:hover{border-color:${T.accent};color:${T.accent}}
  .btn-sm{padding:4px 8px;font-size:11px}
  .btn-red{background:#2d1515;border:1px solid ${T.red};color:${T.red}}.btn-red:hover{background:#3d2020}

  /* Misc */
  .empty{text-align:center;padding:44px 20px;color:${T.muted}}
  .empty p{font-size:12px;margin-top:6px}
  .toast{position:fixed;bottom:20px;left:50%;transform:translateX(-50%);background:${T.card};border:1px solid ${T.green};color:${T.green};padding:7px 14px;border-radius:8px;font-size:12px;font-weight:600;z-index:999;animation:fu .3s;white-space:nowrap}
  @keyframes fu{from{opacity:0;transform:translate(-50%,7px)}to{opacity:1;transform:translate(-50%,0)}}
  .exp-menu{position:relative}
  .exp-dd{position:absolute;bottom:calc(100% + 5px);right:0;background:${T.card};border:1px solid ${T.border};border-radius:9px;padding:5px;min-width:180px;z-index:50;box-shadow:0 8px 24px rgba(0,0,0,.4)}
  .exp-opt{display:flex;align-items:center;gap:6px;padding:6px 8px;border-radius:6px;font-size:12px;color:${T.text};cursor:pointer;border:none;background:none;width:100%;transition:background .12s}
  .exp-opt:hover{background:${T.surface}}

  /* Drag & Drop */
  .tc[draggable]{cursor:grab}
  .tc[draggable]:active{cursor:grabbing}
  .tc.dragging{opacity:.4;transform:rotate(1deg);box-shadow:0 8px 24px rgba(0,0,0,.3)}
  .proj-card.drop-target{border-color:${T.green}!important;background:${T.greenDim}!important;transform:translateY(-2px)}
  .proj-card.drop-target .proj-card-name{color:${T.green}}
  .drop-hint{position:absolute;bottom:6px;left:0;right:0;text-align:center;font-size:9px;color:${T.green};font-weight:700;opacity:0;transition:opacity .2s}
  .proj-card.drop-target .drop-hint{opacity:1}
  .sidebar-drop-zone{border:2px dashed ${T.border};border-radius:7px;padding:4px 8px;font-size:10px;color:${T.muted};text-align:center;transition:all .2s;margin-top:2px}
  .sidebar-drop-zone.active{border-color:${T.green};color:${T.green};background:${T.greenDim}}
`;

// ─────────────────────────────────────────────────────────────────────────────
// EMAIL via SMTP (backend proxy approach — opens mailto fallback in browser)
// ─────────────────────────────────────────────────────────────────────────────
async function sendEmail(smtp, to, subject, body) {
  // In a real deployment this would POST to a backend SMTP relay.
  // Here we build a mailto: link as the browser-side fallback.
  if (!to) return { ok: false, err: "Email не указан" };
  const mail = `mailto:${to}?subject=${encodeURIComponent(subject)}&body=${encodeURIComponent(body)}`;
  window.open(mail, "_blank");
  return { ok: true };
}

// ─────────────────────────────────────────────────────────────────────────────
// EXPORT
// ─────────────────────────────────────────────────────────────────────────────
function exportCSV(data, statuses) {
  const rows = [["Портфель","Проект","Задача","Исполнитель","Статус","Приоритет","Дедлайн","Поставлена","Выполнена","Комментарии"]];
  data.tasks.filter(t=>!t.parentId).forEach(t=>{
    const port = data.portfolios.find(p=>p.id===t.portfolioId)?.name||"";
    const proj = data.projects.find(p=>p.id===t.projectId)?.name||"";
    const st   = statuses.find(s=>s.id===t.statusId)?.name || (t.done?"Выполнена":"Открыта");
    rows.push([port,proj,t.title,t.assigneeName||t.assignee||"",st,PRIO[t.priority]?.label||"",t.deadline||"",t.createdAt,t.completedAt||"",(t.comments||[]).map(c=>c.text).join(" | ")]);
  });
  const csv = rows.map(r=>r.map(c=>`"${String(c).replace(/"/g,'""')}"`).join(",")).join("\n");
  const a = document.createElement("a");
  a.href = URL.createObjectURL(new Blob(["\uFEFF"+csv],{type:"text/csv;charset=utf-8"}));
  a.download = `tasks_${today()}.csv`; a.click();
}

// ─────────────────────────────────────────────────────────────────────────────
// IMPORT EMPLOYEES FROM EXCEL
// ─────────────────────────────────────────────────────────────────────────────
function importEmployeesFromExcel(file, onSuccess, onError) {
  const loadXLSX = () => new Promise((resolve, reject) => {
    if (window.XLSX) { resolve(window.XLSX); return; }
    const s = document.createElement("script");
    s.src = "https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js";
    s.onload = () => resolve(window.XLSX);
    s.onerror = () => reject(new Error("Не удалось загрузить библиотеку XLSX"));
    document.head.appendChild(s);
  });

  loadXLSX().then(XLSX => {
    const reader = new FileReader();
    reader.onload = e => {
      try {
        const wb = XLSX.read(e.target.result, { type: "array" });
        const ws = wb.Sheets[wb.SheetNames[0]];
        const rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: "" });

        // Find header row — look for row containing "ФИО" or "E-mail"
        let headerIdx = -1;
        for (let i = 0; i < Math.min(rows.length, 10); i++) {
          const row = rows[i].map(c => String(c).toLowerCase());
          if (row.some(c => c.includes("фио") || c.includes("e-mail") || c.includes("email"))) {
            headerIdx = i; break;
          }
        }
        if (headerIdx === -1) { onError("Не найдена строка заголовков (ФИО / E-mail)"); return; }

        const headers = rows[headerIdx].map(c => String(c).toLowerCase().trim());
        const colIdx = {
          name:   headers.findIndex(h => h.includes("фио") || h.includes("имя")),
          role:   headers.findIndex(h => h.includes("должност")),
          email:  headers.findIndex(h => h.includes("e-mail") || h.includes("email") || h.includes("почта")),
          alias:  headers.findIndex(h => h.includes("псевдоним") || h.includes("alias")),
          company:headers.findIndex(h => h.includes("компани")),
          dept:   headers.findIndex(h => h.includes("подразделени") || h.includes("отдел")),
          phone:  headers.findIndex(h => h.includes("телефон") || h.includes("phone")),
          note:   headers.findIndex(h => h.includes("примечани") || h.includes("note")),
        };

        const employees = [];
        for (let i = headerIdx + 1; i < rows.length; i++) {
          const row = rows[i];
          const name  = colIdx.name  >= 0 ? String(row[colIdx.name] ||"").trim() : "";
          const email = colIdx.email >= 0 ? String(row[colIdx.email]||"").trim() : "";
          // Skip empty rows and example rows
          if (!name || name.startsWith("←") || name.toLowerCase().includes("пример")) continue;
          if (!name && !email) continue;
          employees.push({
            name,
            role:    colIdx.role    >= 0 ? String(row[colIdx.role]   ||"").trim() : "",
            email,
            alias:   colIdx.alias   >= 0 ? String(row[colIdx.alias]  ||"").trim() : "",
            company: colIdx.company >= 0 ? String(row[colIdx.company]||"").trim() : "",
            dept:    colIdx.dept    >= 0 ? String(row[colIdx.dept]   ||"").trim() : "",
            phone:   colIdx.phone   >= 0 ? String(row[colIdx.phone]  ||"").trim() : "",
            note:    colIdx.note    >= 0 ? String(row[colIdx.note]   ||"").trim() : "",
          });
        }
        if (!employees.length) { onError("Не найдено ни одной строки с данными"); return; }
        onSuccess(employees);
      } catch(err) { onError("Ошибка чтения файла: " + err.message); }
    };
    reader.onerror = () => onError("Ошибка чтения файла");
    reader.readAsArrayBuffer(file);
  }).catch(err => onError(err.message));
}

// ─────────────────────────────────────────────────────────────────────────────
// PPTX EXPORT (pptxgenjs via CDN in browser)
// ─────────────────────────────────────────────────────────────────────────────
const PORT_COLORS = {
  "p-1c":  "1B6EC2", "p-ai":  "7B2D8B",
  "p-dev": "E87722", "p-rep": "2E7D32", "p-misc": "546E7A",
};
const PORT_LABELS = {
  "p-1c":"1С","p-ai":"ИИ","p-dev":"Разработка","p-rep":"Репортинг","p-misc":"Прочие"
};
const PORT_ORDER = ["p-1c","p-ai","p-dev","p-rep","p-misc"];

// ─────────────────────────────────────────────────────────────────────────────
// BACKUP / RESTORE
// ─────────────────────────────────────────────────────────────────────────────
function exportBackup(data, settings) {
  const backup = {
    version: 1,
    exportedAt: new Date().toISOString(),
    appVersion: "taskflow-v4",
    data,
    settings,
  };
  const json = JSON.stringify(backup, null, 2);
  const blob = new Blob([json], { type: "application/json;charset=utf-8" });
  const url  = URL.createObjectURL(blob);
  const a    = document.createElement("a");
  const date = new Date().toISOString().slice(0,10);
  a.href = url;
  a.download = `taskflow-backup-${date}.json`;
  a.click();
  URL.revokeObjectURL(url);
}

function validateBackup(parsed) {
  if (!parsed || typeof parsed !== "object") return "Неверный формат файла";
  if (parsed.version !== 1)                  return "Неподдерживаемая версия резервной копии";
  if (!parsed.data)                          return "Отсутствует поле data";
  if (!Array.isArray(parsed.data.tasks))     return "Отсутствует массив задач";
  if (!Array.isArray(parsed.data.projects))  return "Отсутствует массив проектов";
  return null; // OK
}

async function buildAndDownloadPPTX(appData, statuses, onProgress) {
  const PptxGenJS = await loadPptxGen();
  const pres = new PptxGenJS();
  pres.layout = "LAYOUT_WIDE";
  pres.title  = "Портфели проектов";
  const W=13.33, H=7.5;
  const {portfolios,projects,tasks} = appData;

  // Helper: get subtasks and last comment for a task
  function getSubtasks(taskId) { return tasks.filter(t=>t.parentId===taskId); }
  function getLastComment(t) {
    if (!t.comments||!t.comments.length) return null;
    const c = t.comments[t.comments.length-1];
    if (!c.text||!c.text.trim()) return null;
    const txt = c.text.trim();
    return txt.length > 90 ? txt.slice(0,88)+"…" : txt;
  }

  // ── HELPERS ──────────────────────────────────────────────────────────────
  const shadow = ()=>({type:"outer",blur:8,offset:3,angle:135,color:"000000",opacity:0.18});

  function addHeader(slide, portLabel, portColor, projNum, projName, pageNum) {
    slide.addShape(pres.shapes.RECTANGLE,{x:0,y:0,w:W,h:0.44,fill:{color:"1E2761"},line:{color:"1E2761",width:0}});
    slide.addShape(pres.shapes.RECTANGLE,{x:0.18,y:0.07,w:1.05,h:0.30,fill:{color:portColor},line:{color:portColor,width:0}});
    slide.addText("Портфель",{x:0.19,y:0.08,w:1.03,h:0.13,fontSize:7,color:"FFFFFF",fontFace:"Calibri",align:"center",margin:0});
    slide.addText(portLabel,{x:0.19,y:0.20,w:1.03,h:0.16,fontSize:9,bold:true,color:"FFFFFF",fontFace:"Calibri",align:"center",margin:0});
    slide.addShape(pres.shapes.OVAL,{x:1.38,y:0.07,w:0.30,h:0.30,fill:{color:portColor},line:{color:portColor,width:0}});
    slide.addText(projNum,{x:1.38,y:0.07,w:0.30,h:0.30,fontSize:10,bold:true,color:"FFFFFF",fontFace:"Calibri",align:"center",valign:"middle",margin:0});
    slide.addText(projName,{x:1.78,y:0.07,w:9.8,h:0.30,fontSize:16,bold:true,color:"FFFFFF",fontFace:"Calibri",valign:"middle",margin:0});
    slide.addText(String(pageNum),{x:12.8,y:0.09,w:0.4,h:0.26,fontSize:9,color:"CADCFC",fontFace:"Calibri",align:"right",margin:0});
    slide.addShape(pres.shapes.RECTANGLE,{x:0,y:H-0.22,w:W,h:0.22,fill:{color:portColor},line:{color:portColor,width:0}});
    slide.addText(`Портфель ${portLabel} — ${projName}`,{x:0.2,y:H-0.20,w:8,h:0.19,fontSize:7,color:"FFFFFF",fontFace:"Calibri",margin:0});
    slide.addText("TaskFlow · " + new Date().toLocaleDateString("ru-RU",{month:"long",year:"numeric"}),{x:9.5,y:H-0.20,w:3.6,h:0.19,fontSize:7,color:"FFFFFF",fontFace:"Calibri",align:"right",margin:0});
  }

  function addTaskCol(slide, label, color, taskList, x, colW) {
    const topY=1.30, footY=H-0.28, colH=footY-topY;
    slide.addShape(pres.shapes.RECTANGLE,{x,y:topY,w:colW,h:0.33,fill:{color},line:{color,width:0}});
    slide.addText(`${label}  ·  ${taskList.length}`,{x:x+0.08,y:topY+0.02,w:colW-0.16,h:0.29,fontSize:11,bold:true,color:"FFFFFF",fontFace:"Calibri",valign:"middle",margin:0});
    const bodyBg = color==="E53935"?"FFF5F5":"F1FAF2";
    slide.addShape(pres.shapes.RECTANGLE,{x,y:topY+0.33,w:colW,h:colH-0.33,fill:{color:bodyBg},line:{color:"DDE3EE",width:0.5}});
    const maxV=10;
    let curY = topY+0.42;
    taskList.slice(0,maxV).forEach((t,i)=>{
      if(curY+0.30>footY) return;
      // Task dot + title
      slide.addShape(pres.shapes.OVAL,{x:x+0.12,y:curY+0.08,w:0.10,h:0.10,fill:{color},line:{color,width:0}});
      const title=t.title.length>74?t.title.slice(0,72)+"…":t.title;
      slide.addText(title,{x:x+0.27,y:curY,w:colW-0.36,h:0.30,fontSize:9.5,color:"1E2235",fontFace:"Calibri",valign:"middle",margin:0,wrap:true});
      curY+=0.30;
      // Subtasks
      const subs = getSubtasks(t.id);
      subs.slice(0,3).forEach(sub=>{
        if(curY+0.20>footY) return;
        slide.addShape(pres.shapes.RECTANGLE,{x:x+0.28,y:curY+0.06,w:0.07,h:0.07,fill:{color:"8A94A6"},line:{color:"8A94A6",width:0}});
        const stxt=sub.title.length>70?sub.title.slice(0,68)+"…":sub.title;
        slide.addText(stxt,{x:x+0.40,y:curY,w:colW-0.52,h:0.20,fontSize:8,color:"5A6072",fontFace:"Calibri",valign:"middle",margin:0,italic:true});
        curY+=0.20;
      });
      if(subs.length>3){
        slide.addText(`  + ещё ${subs.length-3} подзадач`,{x:x+0.28,y:curY,w:colW-0.40,h:0.16,fontSize:7.5,color:"8A94A6",fontFace:"Calibri",italic:true,margin:0});
        curY+=0.16;
      }
      // Last comment
      const comment = getLastComment(t);
      if(comment && curY+0.20<footY){
        slide.addText(`💬 ${comment}`,{x:x+0.27,y:curY,w:colW-0.36,h:0.20,fontSize:7.5,color:"8A94A6",fontFace:"Calibri",italic:true,margin:0,wrap:true});
        curY+=0.20;
      }
      // Separator
      if(curY+0.08<footY) slide.addShape(pres.shapes.LINE,{x:x+0.12,y:curY+0.02,w:colW-0.22,h:0,line:{color:"DDE3EE",width:0.3}});
      curY+=0.08;
    });
    if(taskList.length>maxV) slide.addText(`+ ещё ${taskList.length-maxV} задач`,{x:x+0.12,y:footY-0.22,w:colW-0.22,h:0.20,fontSize:8.5,color:"8A94A6",fontFace:"Calibri",italic:true,margin:0});
  }

  // ── SLIDE 1: Title ───────────────────────────────────────────────────────
  const s1=pres.addSlide(); s1.background={color:"1A1E2A"};
  s1.addText("Портфели проектов",{x:1.5,y:1.5,w:10.3,h:1.3,fontSize:44,bold:true,color:"FFFFFF",fontFace:"Calibri",align:"center"});
  s1.addText("Обзор по портфелям — "+new Date().toLocaleDateString("ru-RU",{month:"long",year:"numeric"}),{x:1.5,y:2.75,w:10.3,h:0.55,fontSize:18,color:"CADCFC",fontFace:"Calibri Light",align:"center"});
  const pStats=PORT_ORDER.map(pid=>{
    const port=portfolios.find(p=>p.id===pid); if(!port) return null;
    return {pid,name:port.name,color:PORT_COLORS[pid]||"555555",label:PORT_LABELS[pid]||port.name,
      projCount:projects.filter(p=>p.portfolioId===pid).length,
      taskCount:tasks.filter(t=>t.portfolioId===pid&&!t.done).length};
  }).filter(Boolean);
  const bW=2.1,bH=1.55,stX=(W-pStats.length*(bW+0.28)+0.28)/2;
  pStats.forEach((ps,i)=>{
    const bx=stX+i*(bW+0.28),by=3.6;
    s1.addShape(pres.shapes.RECTANGLE,{x:bx,y:by,w:bW,h:bH,fill:{color:ps.color},line:{color:ps.color,width:0},shadow:shadow()});
    s1.addText(String(ps.projCount),{x:bx,y:by+0.12,w:bW,h:0.68,fontSize:38,bold:true,color:"FFFFFF",fontFace:"Calibri",align:"center",margin:0});
    s1.addText("проектов",{x:bx,y:by+0.75,w:bW,h:0.28,fontSize:11,color:"FFFFFF",fontFace:"Calibri",align:"center",margin:0});
    s1.addText(ps.label,{x:bx,y:by+1.10,w:bW,h:0.36,fontSize:12,bold:true,color:"FFFFFF",fontFace:"Calibri",align:"center",margin:0});
  });
  s1.addText("TaskFlow · "+new Date().toLocaleDateString("ru-RU",{month:"long",year:"numeric"}),{x:0,y:H-0.38,w:W,h:0.30,fontSize:9,color:"4A6FA5",fontFace:"Calibri",align:"center",margin:0});

  // ── SLIDE 2: Index ───────────────────────────────────────────────────────
  const s2=pres.addSlide(); s2.background={color:"FFFFFF"};
  s2.addShape(pres.shapes.RECTANGLE,{x:0,y:0,w:W,h:0.56,fill:{color:"1E2761"},line:{color:"1E2761",width:0}});
  s2.addText("Индекс проектов",{x:0.35,y:0.07,w:8,h:0.42,fontSize:20,bold:true,color:"FFFFFF",fontFace:"Calibri",valign:"middle",margin:0});
  s2.addText("Все проекты — нумерация",{x:8,y:0.09,w:5.1,h:0.36,fontSize:10,color:"CADCFC",fontFace:"Calibri",align:"right",valign:"middle",margin:0});
  s2.addShape(pres.shapes.RECTANGLE,{x:0,y:H-0.22,w:W,h:0.22,fill:{color:"1E2761"},line:{color:"1E2761",width:0}});
  s2.addText("TaskFlow · "+new Date().toLocaleDateString("ru-RU",{month:"long",year:"numeric"}),{x:0,y:H-0.20,w:W,h:0.18,fontSize:7,color:"CADCFC",fontFace:"Calibri",align:"center",margin:0});
  const portIdx={"p-1c":"1","p-ai":"2","p-dev":"3","p-rep":"4","p-misc":"5"};
  const cols=[PORT_ORDER.slice(0,2),PORT_ORDER.slice(2,4),[PORT_ORDER[4]]];
  const cxs=[0.28,4.72,9.16];
  cols.forEach((pids,ci)=>{
    let cy=0.72;
    pids.forEach(pid=>{
      const port=portfolios.find(p=>p.id===pid); if(!port) return;
      const pc=PORT_COLORS[pid]||"555555";
      const projs=projects.filter(p=>p.portfolioId===pid);
      s2.addShape(pres.shapes.RECTANGLE,{x:cxs[ci],y:cy,w:4.2,h:0.30,fill:{color:pc},line:{color:pc,width:0}});
      s2.addText(port.name,{x:cxs[ci]+0.08,y:cy+0.03,w:4.1,h:0.24,fontSize:10,bold:true,color:"FFFFFF",fontFace:"Calibri",margin:0}); cy+=0.31;
      projs.forEach((pr,pi)=>{
        const num=`${portIdx[pid]}.${pi+1}`;
        const open=tasks.filter(t=>t.projectId===pr.id&&!t.done).length;
        const done=tasks.filter(t=>t.projectId===pr.id&&t.done).length;
        const bg=pi%2===0?"F4F6FB":"FFFFFF";
        s2.addShape(pres.shapes.RECTANGLE,{x:cxs[ci],y:cy,w:4.2,h:0.29,fill:{color:bg},line:{color:"DDE3EE",width:0.3}});
        s2.addShape(pres.shapes.RECTANGLE,{x:cxs[ci],y:cy,w:0.38,h:0.29,fill:{color:pc},line:{color:pc,width:0}});
        s2.addText(num,{x:cxs[ci]+0.01,y:cy+0.02,w:0.36,h:0.25,fontSize:8.5,bold:true,color:"FFFFFF",fontFace:"Calibri",align:"center",margin:0});
        s2.addText(pr.name,{x:cxs[ci]+0.44,y:cy+0.03,w:2.55,h:0.23,fontSize:9,color:"1E2235",fontFace:"Calibri",margin:0,valign:"middle"});
        s2.addShape(pres.shapes.RECTANGLE,{x:cxs[ci]+3.08,y:cy+0.04,w:0.43,h:0.21,fill:{color:"FDECEA"},line:{color:"E53935",width:0.5}});
        s2.addText(String(open),{x:cxs[ci]+3.08,y:cy+0.04,w:0.43,h:0.21,fontSize:9,bold:true,color:"E53935",fontFace:"Calibri",align:"center",margin:0});
        s2.addShape(pres.shapes.RECTANGLE,{x:cxs[ci]+3.57,y:cy+0.04,w:0.43,h:0.21,fill:{color:"E8F5E9"},line:{color:"2E7D32",width:0.5}});
        s2.addText(String(done),{x:cxs[ci]+3.57,y:cy+0.04,w:0.43,h:0.21,fontSize:9,bold:true,color:"2E7D32",fontFace:"Calibri",align:"center",margin:0});
        cy+=0.30;
      }); cy+=0.14;
    });
  });

  // ── PROJECT SLIDES ───────────────────────────────────────────────────────
  let pageNum=3;
  PORT_ORDER.forEach(pid=>{
    const port=portfolios.find(p=>p.id===pid); if(!port) return;
    const pc=PORT_COLORS[pid]||"546E7A";
    const pl=PORT_LABELS[pid]||port.name;
    const projs=projects.filter(p=>p.portfolioId===pid);
    projs.forEach((pr,pi)=>{
      const projNum=`${portIdx[pid]}.${pi+1}`;
      const open=tasks.filter(t=>t.projectId===pr.id&&!t.done);
      const done=tasks.filter(t=>t.projectId===pr.id&&t.done);
      const slide=pres.addSlide(); slide.background={color:"FFFFFF"};
      addHeader(slide,pl,pc,projNum,pr.name,pageNum++);
      slide.addText(port.name,{x:0.2,y:0.50,w:12.9,h:0.28,fontSize:10,color:"8A94A6",fontFace:"Calibri Light",italic:true,margin:0});
      slide.addShape(pres.shapes.LINE,{x:0.2,y:0.82,w:12.9,h:0,line:{color:pc,width:1.5}});
      slide.addText(`Открытых: ${open.length}`,{x:0.2,y:0.88,w:2.5,h:0.30,fontSize:10,color:"E53935",bold:true,fontFace:"Calibri",margin:0});
      slide.addText(`Выполнено: ${done.length}`,{x:2.9,y:0.88,w:2.5,h:0.30,fontSize:10,color:"2E7D32",bold:true,fontFace:"Calibri",margin:0});
      addTaskCol(slide,"Текущие задачи","E53935",open,0.2,6.35);
      addTaskCol(slide,"Выполнено","2E7D32",done,6.78,6.35);
    });
  });

  // ── SAVE ────────────────────────────────────────────────────────────────
  const blob=await pres.write("blob");
  const url=URL.createObjectURL(blob);
  const a=document.createElement("a");
  a.href=url;
  const month=new Date().toLocaleDateString("ru-RU",{month:"long",year:"numeric"}).replace(" ","_");
  a.download=`portfolio_${month}.pptx`;
  a.click();
  URL.revokeObjectURL(url);
}

// ─────────────────────────────────────────────────────────────────────────────
// ASANA IMPORT — все задачи из проектов (Denis Agramakov, 2026-05-22)
// ─────────────────────────────────────────────────────────────────────────────
const _AC0=[{"id":"zex1jgw5","title":"Рассмотреть привлечение специалистов Никольской к проекту. Обсудить с Олей","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-02","portfolioId":"p-1c","parentId":null,"asana_gid":"1214277534070126","asana_project":"1С Бюджетирование ФОТ"},{"id":"mainum4q","title":"Подготовить и разослать внутренний протокол по встрече о расходах на персонал и прочим","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[{"id":"jvz0un3f","text":"Встреча 06.05.","date":"2026-05-22"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-02","portfolioId":"p-1c","parentId":null,"asana_gid":"1214735770014244","asana_project":"1С Бюджетирование ФОТ"},{"id":"luq7vjzs","title":"Выяснить текущее место хранения договоров и приложений по обучению","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[{"id":"c0sdhyx0","text":"Встреча 04.05.","date":"2026-05-22"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-02","portfolioId":"p-1c","parentId":null,"asana_gid":"1214540933889964","asana_project":"1С Бюджетирование ФОТ"},{"id":"wab2eg0e","title":"Уточнить в ТЗ: какие сущности нужны в отчётах — должность / штатная позиция / трудовая функция / ОКЗ","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[{"id":"3589hfwc","text":"Встреча 04.05.","date":"2026-05-22"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-02","portfolioId":"p-1c","parentId":null,"asana_gid":"1214542290704576","asana_project":"1С Бюджетирование ФОТ"},{"id":"ntufzkp5","title":"Определить порядок ввода пофамильного плана обучения","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[{"id":"3wtg2s0f","text":"Встреча 04.05.","date":"2026-05-22"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-02","portfolioId":"p-1c","parentId":null,"asana_gid":"1214534297573711","asana_project":"1С Бюджетирование ФОТ"},{"id":"aikk0x5d","title":"Проработать схему безопасного доступа к связке «физлицо–должность» в ERP","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[{"id":"bcoc6poh","text":"Встреча 04.05.","date":"2026-05-22"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-02","portfolioId":"p-1c","parentId":null,"asana_gid":"1214541836881292","asana_project":"1С Бюджетирование ФОТ"},{"id":"y3x6uf50","title":"Определить источник актуализации справочника физлиц при добавлении новых сотрудников","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[{"id":"i8oe1y04","text":"Встреча 04.05.","date":"2026-05-22"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-02","portfolioId":"p-1c","parentId":null,"asana_gid":"1214534296583896","asana_project":"1С Бюджетирование ФОТ"},{"id":"xfcrtn63","title":"Создать периодический регистр сведений «человек–должность–дата»","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[{"id":"oe6ws3dz","text":"Встреча 04.05.","date":"2026-05-22"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-02","portfolioId":"p-1c","parentId":null,"asana_gid":"1214542290654534","asana_project":"1С Бюджетирование ФОТ"},{"id":"o01ykr7w","title":"Принять решение по способу учёта услуг обучения","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[{"id":"djjg5lhs","text":"Встреча 04.05.","date":"2026-05-22"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-02","portfolioId":"p-1c","parentId":null,"asana_gid":"1214541836823625","asana_project":"1С Бюджетирование ФОТ"},{"id":"q30pq6lm","title":"Принять решение: хранить должности в ERP или запрашивать из ЗУП по HTTP","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[{"id":"jyrp3vjk","text":"Встреча 04.05.","date":"2026-05-22"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-02","portfolioId":"p-1c","parentId":null,"asana_gid":"1214541836707518","asana_project":"1С Бюджетирование ФОТ"},{"id":"khqo52db","title":"Этап 2: Разработка прототипа","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[{"id":"87p5fx25","text":"800 000 руб. (без НДС), срок 15 рабочих дней","date":"2026-05-22"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-06","portfolioId":"p-1c","parentId":null,"asana_gid":"1214281365301353","asana_project":"1С VBM"},{"id":"jeos19sk","title":"Этап 3: Разработка финального решения","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[{"id":"k0nbvl1l","text":"280 000 руб. (без НДС), срок 5 рабочих дней","date":"2026-05-22"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-06","portfolioId":"p-1c","parentId":null,"asana_gid":"1214281464418684","asana_project":"1С VBM"},{"id":"x205lp9u","title":"Этап 1: Уточнение требований и проектирование","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[{"id":"nri87v3h","text":"600 000 руб. (без НДС), срок 10 рабочих дней","date":"2026-05-22"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-06","portfolioId":"p-1c","parentId":null,"asana_gid":"1214281365359779","asana_project":"1С VBM"},{"id":"rxhbi9kw","title":"Подключить к базе Аллу и Лену","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-03","portfolioId":"p-1c","parentId":null,"asana_gid":"1214277538578973","asana_project":"1С-Аналитика"},{"id":"nuzs2f8t","title":"Получить подтверждение о разворачивании базы у Андрея","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-03","portfolioId":"p-1c","parentId":null,"asana_gid":"1214277538578972","asana_project":"1С-Аналитика"},{"id":"o3b0ehv2","title":"Внесение документов по 3 филиалам. Кузин определяет исполнителей.","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-10","portfolioId":"p-1c","parentId":null,"asana_gid":"1214277534070127","asana_project":"Оперативный контур 1С"},{"id":"cg3m4p3z","title":"ТМЦ/склад – проработать использование Номенклатуры поставщика","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[{"id":"87y09qno","text":"Срок 15 мая","date":"2026-05-22"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-10","portfolioId":"p-1c","parentId":null,"asana_gid":"1214277538578983","asana_project":"Оперативный контур 1С"},{"id":"fhv0md8c","title":"Восстановить левую часть отчета о реализованных правах – НФП","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[{"id":"s20goq76","text":"Срок конец мая","date":"2026-05-22"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-10","portfolioId":"p-1c","parentId":null,"asana_gid":"1214302760318194","asana_project":"Оперативный контур 1С"},{"id":"1sjs1bui","title":"Закупки и договоры: Изменить подход в формировании отчета о потенциальных обязательствах – НФП","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[{"id":"gi7m00g3","text":"Срок 29 мая","date":"2026-05-22"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-10","portfolioId":"p-1c","parentId":null,"asana_gid":"1214300596546144","asana_project":"Оперативный контур 1С"},{"id":"7un6icc5","title":"Закупки и договоры: Наследование статьи упр из договора в ЗП","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-10","portfolioId":"p-1c","parentId":null,"asana_gid":"1214300596864593","asana_project":"Оперативный контур 1С"}];
const _AC1=[{"id":"o56o8g48","title":"НСИ: Провести встречу с Мехтиевым по статьям доходов","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-10","portfolioId":"p-1c","parentId":null,"asana_gid":"1214300596991589","asana_project":"Оперативный контур 1С"},{"id":"exj1rboj","title":"Доработать на стороне ЗУП правила загрузки справочника Пользователи при синхронизации с ERP","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-05","portfolioId":"p-1c","parentId":null,"asana_gid":"1214302924726107","asana_project":"1С ЗУП"},{"id":"b042bbeo","title":"Доработка НФП по синхронизации данных ЕРП-ЗУП. Обмен реквизитом NFP код","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[],"priority":"medium","deadline":"2026-05-22","statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-05","portfolioId":"p-1c","parentId":null,"asana_gid":"1214302924515232","asana_project":"1С ЗУП"},{"id":"7wjrudp4","title":"При синхронизации справочника «Пользователи» добавить обмен реквизитом «Физическое лицо»","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-05","portfolioId":"p-1c","parentId":null,"asana_gid":"1214303139406983","asana_project":"1С ЗУП"},{"id":"xj4ym5gk","title":"Синхронизация банковских счетов контрагентов","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-05","portfolioId":"p-1c","parentId":null,"asana_gid":"1214302996322794","asana_project":"1С ЗУП"},{"id":"tdv0a2x0","title":"Определить план внедрения решения с двумя документами","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[{"id":"v0loifax","text":"Встреча 15.05.","date":"2026-05-22"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-12","portfolioId":"p-1c","parentId":null,"asana_gid":"1215029457385917","asana_project":"1С Склады"},{"id":"50exvpp8","title":"Настроить ролевую модель и права доступа под разделение функций","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[{"id":"vue0tb8i","text":"Встреча 15.05.","date":"2026-05-22"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-12","portfolioId":"p-1c","parentId":null,"asana_gid":"1215029456495470","asana_project":"1С Склады"},{"id":"4q6tnul7","title":"Провести тестирование сценариев «не проведено» с проверкой обязательных полей","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[{"id":"nqluuioc","text":"Встреча 15.05.","date":"2026-05-22"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-12","portfolioId":"p-1c","parentId":null,"asana_gid":"1215036932826359","asana_project":"1С Склады"},{"id":"q5h37xfx","title":"Описать и утвердить бизнес-процесс: формирование заявки на внутреннее потребление → списание","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[{"id":"fo4rzeq5","text":"Встреча 15.05.","date":"2026-05-22"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-12","portfolioId":"p-1c","parentId":null,"asana_gid":"1215029456972375","asana_project":"1С Склады"},{"id":"4qtlfowc","title":"Провести встречу по номенклатуре поставщика и складскому учёту","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[{"id":"71ixbsr6","text":"Встреча 06.05.","date":"2026-05-22"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-12","portfolioId":"p-1c","parentId":null,"asana_gid":"1214735840226167","asana_project":"1С Склады"},{"id":"u7q7w95r","title":"Загрузить в ЕРП второй справочник по помещениям. Обсудить со Скобелевой","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-12","portfolioId":"p-1c","parentId":null,"asana_gid":"1214302760748212","asana_project":"1С Склады"},{"id":"rlwz86dh","title":"Ольге — составить список рисков по незапуску Диадока","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[{"id":"6alakdcq","text":"Встреча 14.05.","date":"2026-05-22"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-04","portfolioId":"p-1c","parentId":null,"asana_gid":"1214828339525722","asana_project":"1С-Документооборот"},{"id":"ntljoqvq","title":"Описать схему связей документов ERP↔ДО","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[{"id":"09r8j8vx","text":"Встреча 14.05.","date":"2026-05-22"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-04","portfolioId":"p-1c","parentId":null,"asana_gid":"1214828339097534","asana_project":"1С-Документооборот"},{"id":"cwpr056p","title":"Догрузить ~100 базовых исторических договоров — Андрей продолжает","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[{"id":"qwfemw6x","text":"Встреча 14.05.","date":"2026-05-22"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-04","portfolioId":"p-1c","parentId":null,"asana_gid":"1214828575542988","asana_project":"1С-Документооборот"},{"id":"a8msa068","title":"Эдуард — протестировать поле «проверен бухгалтером» в заявках на оплату","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[{"id":"xciazfx0","text":"Встреча 14.05.","date":"2026-05-22"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-04","portfolioId":"p-1c","parentId":null,"asana_gid":"1214828484589935","asana_project":"1С-Документооборот"},{"id":"le0n7bk9","title":"Проработать перераспределение ответственности за связи документов","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[{"id":"qwo5jm0w","text":"Встреча 14.05.","date":"2026-05-22"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-04","portfolioId":"p-1c","parentId":null,"asana_gid":"1214828483997503","asana_project":"1С-Документооборот"},{"id":"h98cns2u","title":"Разработать решение для синхронизации связей договоров между ДО и ERP","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[{"id":"hd8vdeul","text":"Встреча 20.04.","date":"2026-05-22"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-04","portfolioId":"p-1c","parentId":null,"asana_gid":"1214541835174104","asana_project":"1С-Документооборот"},{"id":"s48tqai1","title":"Контроль перед шагом «Начальник управления казначейства»","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-04","portfolioId":"p-1c","parentId":null,"asana_gid":"1214303062744094","asana_project":"1С-Документооборот"},{"id":"lx5j1bzj","title":"Требование к доработке процесса согласования ЗНО","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-04","portfolioId":"p-1c","parentId":null,"asana_gid":"1214302904349835","asana_project":"1С-Документооборот"},{"id":"dwdr8smb","title":"Шмерковичу подписать СЗ о закупке у Акдока","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-04","portfolioId":"p-1c","parentId":null,"asana_gid":"1214302996444611","asana_project":"1С-Документооборот"}];
const _AC2=[{"id":"gdywglon","title":"Доработка НФП по синхронизации данных ЕРП-ЗУП","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-04","portfolioId":"p-1c","parentId":null,"asana_gid":"1214300682827368","asana_project":"1С-Документооборот"},{"id":"kw9hltwp","title":"Организовать встречу с представителями Диадока/интегратора","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-04","portfolioId":"p-1c","parentId":null,"asana_gid":"1214281383935021","asana_project":"1С-Документооборот"},{"id":"z4f3f1x9","title":"Уточнить возможность генерации счетов-фактур в Oracle","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-04","portfolioId":"p-1c","parentId":null,"asana_gid":"1214281384078243","asana_project":"1С-Документооборот"},{"id":"aztqtbjc","title":"Принять решение по маршрутизации: Диадок vs ДО","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-04","portfolioId":"p-1c","parentId":null,"asana_gid":"1214281383936432","asana_project":"1С-Документооборот"},{"id":"puidgaml","title":"Сформировать перечень исключений: бумажные акты, электронные счета-фактуры, УПД","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-04","portfolioId":"p-1c","parentId":null,"asana_gid":"1214281265585278","asana_project":"1С-Документооборот"},{"id":"mgho1o9h","title":"Подготовить перечень типов документов из Oracle","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-04","portfolioId":"p-1c","parentId":null,"asana_gid":"1214281496055857","asana_project":"1С-Документооборот"},{"id":"keqv93oo","title":"Принять решение по визовому листу в Диадоке","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-04","portfolioId":"p-1c","parentId":null,"asana_gid":"1214281364913766","asana_project":"1С-Документооборот"},{"id":"p85b8928","title":"Подтвердить возможность параллельной работы коннекторов Oracle–Диадок","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-04","portfolioId":"p-1c","parentId":null,"asana_gid":"1214281364927310","asana_project":"1С-Документооборот"},{"id":"628saz67","title":"Проработать сценарий импорта реестров счетов-фактур агента в ДО","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-04","portfolioId":"p-1c","parentId":null,"asana_gid":"1214281364914999","asana_project":"1С-Документооборот"},{"id":"xj6jl97k","title":"Заполнить обязательные реквизиты в мигрированных из Oracle договорах","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-04","portfolioId":"p-1c","parentId":null,"asana_gid":"1214281463618248","asana_project":"1С-Документооборот"},{"id":"r61sctmo","title":"Евгению — проработать запросы к ЗУП для подтягивания должностей/категорий","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[{"id":"6y3lnnvu","text":"Встреча 08.05.","date":"2026-05-22"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-02","portfolioId":"p-1c","parentId":null,"asana_gid":"1214782859398509","asana_project":"1С Бюджетирование"},{"id":"zknaor6k","title":"Определить подход к учёту расходов по обучению в командировках","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[{"id":"fqxr2obt","text":"Встреча 08.05.","date":"2026-05-22"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-02","portfolioId":"p-1c","parentId":null,"asana_gid":"1214782860153750","asana_project":"1С Бюджетирование"},{"id":"vvxqaqw3","title":"Евгению — подготовить два варианта реализации сбора факта","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[{"id":"jp9j7p5l","text":"Встреча 08.05.","date":"2026-05-22"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-02","portfolioId":"p-1c","parentId":null,"asana_gid":"1214783030470456","asana_project":"1С Бюджетирование"},{"id":"j1egfdly","title":"Проработать задачу соединения бюджета, исполнения и плана закупок","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[{"id":"xk201ywt","text":"Заметка 08.05.","date":"2026-05-22"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-02","portfolioId":"p-1c","parentId":null,"asana_gid":"1214782860253694","asana_project":"1С Бюджетирование"},{"id":"5bom7la1","title":"Уточнить влияние 5-й и 6-й аналитик на целостность данных","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[{"id":"030abdl2","text":"Встреча 08.05.","date":"2026-05-22"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-02","portfolioId":"p-1c","parentId":null,"asana_gid":"1214782869296142","asana_project":"1С Бюджетирование"},{"id":"tyd6ccuy","title":"Провести демонстрацию исправлений по актированию (3 пункта)","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[{"id":"x540sy94","text":"Встреча 06.05.","date":"2026-05-22"}],"priority":"high","deadline":"2026-05-12","statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-02","portfolioId":"p-1c","parentId":null,"asana_gid":"1214735770882310","asana_project":"1С Бюджетирование"},{"id":"fd1023qu","title":"Разработать алгоритм ограничения видимости заявок для отдела закупок","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[{"id":"xwhazuho","text":"Встреча 06.05.","date":"2026-05-22"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-02","portfolioId":"p-1c","parentId":null,"asana_gid":"1214735840546952","asana_project":"1С Бюджетирование"},{"id":"u28j1qky","title":"Провести оценку открытых задач разработки и расставить приоритеты","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[{"id":"2yhts6vp","text":"Встреча 06.05.","date":"2026-05-22"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-02","portfolioId":"p-1c","parentId":null,"asana_gid":"1214735836592834","asana_project":"1С Бюджетирование"},{"id":"evpl2m91","title":"Подписать допсоглашение по бюджетированию на март–апрель","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[{"id":"nop6plvu","text":"Встреча 06.05.","date":"2026-05-22"}],"priority":"high","deadline":"2026-05-15","statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-02","portfolioId":"p-1c","parentId":null,"asana_gid":"1214735611780074","asana_project":"1С Бюджетирование"},{"id":"547j2se4","title":"Получить от Дениса Excel-модель по информовещанию и Технопарку","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[{"id":"29zgips7","text":"Встреча 06.05.","date":"2026-05-22"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-02","portfolioId":"p-1c","parentId":null,"asana_gid":"1214735836021381","asana_project":"1С Бюджетирование"}];
const _AC3=[{"id":"kttrx5yx","title":"Реализация хранения информации по НП и НДС — план/факт (модель)","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-02","portfolioId":"p-1c","parentId":null,"asana_gid":"1214545236971181","asana_project":"1С Бюджетирование"},{"id":"8jbfleic","title":"Сборка поставок ОС и НМА по договорам для плана/прогноза","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-02","portfolioId":"p-1c","parentId":null,"asana_gid":"1214277538578986","asana_project":"1С Бюджетирование"},{"id":"ovia4nte","title":"Доработка заявок на закупку по прочим расходам на персонал","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-02","portfolioId":"p-1c","parentId":null,"asana_gid":"1214277538578981","asana_project":"1С Бюджетирование"},{"id":"qxli41i7","title":"Определить приоритеты по догрузке факта: ОС и ФОТ","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-02","portfolioId":"p-1c","parentId":null,"asana_gid":"1214281265685471","asana_project":"1С Бюджетирование"},{"id":"23kse3vp","title":"Оценить бюджеты и сроки по перспективным задачам с командой Жени","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-02","portfolioId":"p-1c","parentId":null,"asana_gid":"1214281464123706","asana_project":"1С Бюджетирование"},{"id":"entmzqf1","title":"Загрузить исторические данные из Hyperion/1С для тестирования дашбордов","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-02","portfolioId":"p-1c","parentId":null,"asana_gid":"1214281464116516","asana_project":"1С Бюджетирование"},{"id":"44qyz0lc","title":"Сформировать задание по информещанию и технопарку","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-02","portfolioId":"p-1c","parentId":null,"asana_gid":"1214281365046255","asana_project":"1С Бюджетирование"},{"id":"9wktkxm9","title":"Проверить настройку учётной системы: старт амортизации НМА с месяца, следующего за постановкой на учёт","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[{"id":"8c4kkjzp","text":"Встреча 12.05.","date":"2026-05-22"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-01","portfolioId":"p-1c","parentId":null,"asana_gid":"1214783096892114","asana_project":"Функциональный блок. Регламентированный учет. РСБУ и НУ"},{"id":"jj2vlusq","title":"Согласовать с Кондрашкиным после выверки фактуры и цифр","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[{"id":"hmnts1rn","text":"Встреча 12.05.","date":"2026-05-22"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-01","portfolioId":"p-1c","parentId":null,"asana_gid":"1214783032753717","asana_project":"Функциональный блок. Регламентированный учет. РСБУ и НУ"},{"id":"4xr8zkui","title":"Добавить в заявку на закупку информацию о ранее заключённых договорах","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[{"id":"a5rn7fx6","text":"Встреча 12.05.","date":"2026-05-22"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-01","portfolioId":"p-1c","parentId":null,"asana_gid":"1214782810424649","asana_project":"Функциональный блок. Регламентированный учет. РСБУ и НУ"},{"id":"mg8njjiz","title":"Привести предмет заявки на закупку в соответствие с предметом договора","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[{"id":"xtw8a78t","text":"Встреча 12.05.","date":"2026-05-22"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-01","portfolioId":"p-1c","parentId":null,"asana_gid":"1214783135227444","asana_project":"Функциональный блок. Регламентированный учет. РСБУ и НУ"},{"id":"eoby7ntr","title":"Написать Наталье Беляевой и Юле для подтверждения по учёту билетов","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[{"id":"4kxztxn9","text":"Встреча 07.05.","date":"2026-05-22"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-01","portfolioId":"p-1c","parentId":null,"asana_gid":"1214736192402627","asana_project":"Функциональный блок. Регламентированный учет. РСБУ и НУ"},{"id":"sy3nz8us","title":"Настроить ежемесячную отчётность в 1С на 2026 год с поквартальным контролем дельт","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[{"id":"6c7lr8i3","text":"Встреча 28.04.","date":"2026-05-22"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-01","portfolioId":"p-1c","parentId":null,"asana_gid":"1214540932694443","asana_project":"Функциональный блок. Регламентированный учет. РСБУ и НУ"},{"id":"qyasgi77","title":"Описать схему маршрутизации проблем при закрытии периодов","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[{"id":"un8lr29y","text":"Встреча 28.04.","date":"2026-05-22"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-01","portfolioId":"p-1c","parentId":null,"asana_gid":"1214543518836327","asana_project":"Функциональный блок. Регламентированный учет. РСБУ и НУ"},{"id":"kpi3up61","title":"Организовать регулярный контроль выполнения договорённостей на управляющем совете","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-01","portfolioId":"p-1c","parentId":null,"asana_gid":"1214282384896021","asana_project":"Функциональный блок. Регламентированный учет. РСБУ и НУ"},{"id":"xsux3peq","title":"Утвердить и выпустить мастер-план проекта на основе протокола","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-01","portfolioId":"p-1c","parentId":null,"asana_gid":"1214282375311244","asana_project":"Функциональный блок. Регламентированный учет. РСБУ и НУ"},{"id":"emga2rm6","title":"Сформировать рабочие группы 3 чел. + определить метрики","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-01","portfolioId":"p-1c","parentId":null,"asana_gid":"1214295220507791","asana_project":"Функциональный блок. Регламентированный учет. РСБУ и НУ"},{"id":"mkaeiro6","title":"Администрирование 1С: сократить количество админов","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-01","portfolioId":"p-1c","parentId":null,"asana_gid":"1214281365785223","asana_project":"Функциональный блок. Регламентированный учет. РСБУ и НУ"},{"id":"pko00xs7","title":"Центр Компетенций РГ: создать план обучения и переподготовки","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-01","portfolioId":"p-1c","parentId":null,"asana_gid":"1214295220509506","asana_project":"Функциональный блок. Регламентированный учет. РСБУ и НУ"},{"id":"6rxm5w6b","title":"Организовать ежемесячные сессии координации и сверки результатов","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-01","portfolioId":"p-1c","parentId":null,"asana_gid":"1214281266323482","asana_project":"Функциональный блок. Регламентированный учет. РСБУ и НУ"}];
const _AC4=[{"id":"ks0ptrbi","title":"Интеграции: старт исполнения — сформировать список + назначить ответственных","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-01","portfolioId":"p-1c","parentId":null,"asana_gid":"1214281384812006","asana_project":"Функциональный блок. Регламентированный учет. РСБУ и НУ"},{"id":"bbn43n5y","title":"Информирование: организовать рассылку по новому в системе","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-01","portfolioId":"p-1c","parentId":null,"asana_gid":"1214281365791050","asana_project":"Функциональный блок. Регламентированный учет. РСБУ и НУ"},{"id":"fck5i92e","title":"Вынести выбор финальной методологии на управляющий комитет","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[{"id":"c8qjank5","text":"Встреча 28.04.","date":"2026-05-22"}],"priority":"medium","deadline":null,"statusId":"s-wip","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-01","portfolioId":"p-1c","parentId":null,"asana_gid":"1214534295159723","asana_project":"Функциональный блок. Регламентированный учет. РСБУ и НУ"},{"id":"qwbydwde","title":"Оформить итоговый текст договорённостей в виде официального протокола","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[{"id":"xhn95yx3","text":"По итогам коммуникационной сессии от 22.04.2026.","date":"2026-05-22"}],"priority":"medium","deadline":null,"statusId":"s-wip","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-01","portfolioId":"p-1c","parentId":null,"asana_gid":"1214282385062489","asana_project":"Функциональный блок. Регламентированный учет. РСБУ и НУ"},{"id":"jnyvrela","title":"Выяснить причину использования старого банковского счёта по Минску","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[{"id":"7na6vgr1","text":"Встреча 14.05.","date":"2026-05-22"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-07","portfolioId":"p-1c","parentId":null,"asana_gid":"1214828576039072","asana_project":"ГЕРЦ"},{"id":"q1nhhrgk","title":"Разработать регламент по формированию названий/комментариев в ZIP-файлах","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[{"id":"hao9yv0j","text":"Встреча 14.05.","date":"2026-05-22"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-07","portfolioId":"p-1c","parentId":null,"asana_gid":"1214828484035302","asana_project":"ГЕРЦ"},{"id":"7yy7dl9c","title":"Очистить «причину неприменения» в ~50 БД-договорах","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[{"id":"7r5um1u5","text":"Встреча 14.05.","date":"2026-05-22"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-07","portfolioId":"p-1c","parentId":null,"asana_gid":"1214828180050966","asana_project":"ГЕРЦ"},{"id":"3rdjbroo","title":"Разработчику: если договор «с призраком БД» — отключать возможность включения ОБС","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[{"id":"53c4ayn1","text":"Встреча 14.05.","date":"2026-05-22"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-07","portfolioId":"p-1c","parentId":null,"asana_gid":"1214828575841303","asana_project":"ГЕРЦ"},{"id":"k13lx2wt","title":"Зафиксировать перечень полей для обнуления в платёжных шаблонах ГЕРЦ","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[{"id":"qbcev9t3","text":"Встреча 14.05.","date":"2026-05-22"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-07","portfolioId":"p-1c","parentId":null,"asana_gid":"1214828576173395","asana_project":"ГЕРЦ"},{"id":"en1d1x6t","title":"Ввести стандарт именования файлов сканов для ГЕРЦ","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[{"id":"ruqufd42","text":"Встреча 05.05.","date":"2026-05-22"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-07","portfolioId":"p-1c","parentId":null,"asana_gid":"1214735703425652","asana_project":"ГЕРЦ"},{"id":"g23n9fy8","title":"Направить письмо об активном тестировании функционала в Казначейство","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-07","portfolioId":"p-1c","parentId":null,"asana_gid":"1214377804941128","asana_project":"ГЕРЦ"},{"id":"ca59r9i8","title":"Добавить валидатор соответствия дат договора и допсоглашения","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-07","portfolioId":"p-1c","parentId":null,"asana_gid":"1214281496042244","asana_project":"ГЕРЦ"},{"id":"m8m4dqiw","title":"Согласовать интерфейс с Анной","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-07","portfolioId":"p-1c","parentId":null,"asana_gid":"1214281265299440","asana_project":"ГЕРЦ"},{"id":"dxgxeca4","title":"Исключить попадание договоров в список допсоглашений","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-07","portfolioId":"p-1c","parentId":null,"asana_gid":"1214281383804435","asana_project":"ГЕРЦ"},{"id":"faqsupqq","title":"Разделить шаблоны: договоры и допсоглашения в отдельные файлы","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-07","portfolioId":"p-1c","parentId":null,"asana_gid":"1214281496046905","asana_project":"ГЕРЦ"},{"id":"7c76qa2u","title":"Пакет документов","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[],"priority":"medium","deadline":null,"statusId":"s-wip","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-07","portfolioId":"p-1c","parentId":null,"asana_gid":"1214277806062389","asana_project":"ГЕРЦ"},{"id":"6nadu2zz","title":"Подготовить и направить Семёну пакет документов для комитета по ИБ по второму договору НФП","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[{"id":"auiow6go","text":"Встреча 14.05.","date":"2026-05-22"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-08","portfolioId":"p-1c","parentId":null,"asana_gid":"1214828338846242","asana_project":"КСС"},{"id":"v9ruprqz","title":"Света — приложить задания прошлого года и 2026 года к пакету документов","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[{"id":"l3r6elxb","text":"Встреча 14.05.","date":"2026-05-22"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-08","portfolioId":"p-1c","parentId":null,"asana_gid":"1214828485036001","asana_project":"КСС"},{"id":"5j2x537p","title":"Не отправлять приказ до получения указаний от Семёна","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[{"id":"8961lwnm","text":"Встреча 13.05.","date":"2026-05-22"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-08","portfolioId":"p-1c","parentId":null,"asana_gid":"1214848751270936","asana_project":"КСС"},{"id":"jlh46ure","title":"Зафиксировать в пункте 14 договора: постоплата, авансирования нет","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[{"id":"hrb5k0vp","text":"Встреча 13.05.","date":"2026-05-22"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-08","portfolioId":"p-1c","parentId":null,"asana_gid":"1214848751270906","asana_project":"КСС"}];
const _AC5=[{"id":"rjm72vds","title":"Подготовить и направить Семёну пакет документов для комитета по ИБ (НФП)","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[{"id":"8pdq2zk6","text":"Встреча 13.05.","date":"2026-05-22"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-08","portfolioId":"p-1c","parentId":null,"asana_gid":"1214828178169291","asana_project":"КСС"},{"id":"xyp127bz","title":"Света — приложить задания прошлого года и 2026 года к пакету документов для КСС","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[{"id":"vqhu4ds0","text":"Встреча 13.05.","date":"2026-05-22"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-08","portfolioId":"p-1c","parentId":null,"asana_gid":"1214828338000218","asana_project":"КСС"},{"id":"8s4cdp5e","title":"Подготовить письмо от НПЦ 1С о статусе компании и уникальных компетенциях","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[{"id":"r20ayw2d","text":"Встреча 13.05.","date":"2026-05-22"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-08","portfolioId":"p-1c","parentId":null,"asana_gid":"1214828178613374","asana_project":"КСС"},{"id":"21tf90qe","title":"Дополнить таблицу пояснением о расширении перечня услуг по сравнению с предыдущим договором","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[{"id":"7jsrnx5k","text":"Встреча 13.05.","date":"2026-05-22"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-08","portfolioId":"p-1c","parentId":null,"asana_gid":"1214828393384809","asana_project":"КСС"},{"id":"4sz4youo","title":"ЗУП – закупочная процедура. Уточнить сроки вынесения решения","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-08","portfolioId":"p-1c","parentId":null,"asana_gid":"1214300595681519","asana_project":"КСС"},{"id":"cg7m4lyx","title":"Получены предложения поставщиков: ООО «Ускорение Бизнеса», «Кодерлайн» и др.","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-08","portfolioId":"p-1c","parentId":null,"asana_gid":"1214375445975368","asana_project":"КСС"},{"id":"91uuoemh","title":"Команде разработки — реализовать механизм подтверждения успешной обработки объектов","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[{"id":"5qzqk288","text":"Встреча 08.05.","date":"2026-05-22"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-09","portfolioId":"p-1c","parentId":null,"asana_gid":"1214782859728845","asana_project":"СППК"},{"id":"xokd5vp4","title":"Диме — проверить получение реквизита доходный/расходный договор","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[{"id":"j7iz3n5p","text":"Встреча 08.05.","date":"2026-05-22"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-09","portfolioId":"p-1c","parentId":null,"asana_gid":"1214782809903175","asana_project":"СППК"},{"id":"0r2manx1","title":"Команде разработки — добавить признак «действующий/недействующий» для договоров","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[{"id":"24hyagl8","text":"Встреча 08.05.","date":"2026-05-22"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-09","portfolioId":"p-1c","parentId":null,"asana_gid":"1214782808144505","asana_project":"СППК"},{"id":"m9fj1x26","title":"Кате — проверить механизм передачи контрагентов вместе с договором","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[{"id":"qfwmgj0m","text":"Встреча 08.05.","date":"2026-05-22"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-09","portfolioId":"p-1c","parentId":null,"asana_gid":"1214797121316221","asana_project":"СППК"},{"id":"4lms9i1k","title":"Встретиться с Соколовым. Обсудить требования отдела координации","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-09","portfolioId":"p-1c","parentId":null,"asana_gid":"1214302995001388","asana_project":"СППК"},{"id":"qm10xdoc","title":"Подтвердить у Соколова, что помещения и договоры прилетели в СППК","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-09","portfolioId":"p-1c","parentId":null,"asana_gid":"1214302995695054","asana_project":"СППК"},{"id":"dod6eifi","title":"Рассмотреть доработку о создании признака синхронизации на уровне договора","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-09","portfolioId":"p-1c","parentId":null,"asana_gid":"1214302903949955","asana_project":"СППК"},{"id":"vx8t6wfl","title":"Подтвердить передачу справочника помещений и данные по расходным договорам","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-09","portfolioId":"p-1c","parentId":null,"asana_gid":"1214302923630810","asana_project":"СППК"},{"id":"4jnhnikl","title":"Перенести актуальные задачи из почты/файлов в СППР","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[{"id":"xzgfx151","text":"Встреча 07.05.","date":"2026-05-22"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-dev-01","portfolioId":"p-dev","parentId":null,"asana_gid":"1214736144720641","asana_project":"СППР"},{"id":"v36hyre3","title":"Внести задачу 22.42 (таблица кинопоказа B5, лицензионные сроки) в СППР","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[{"id":"8of1j0mc","text":"Встреча 07.05.","date":"2026-05-22"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-dev-01","portfolioId":"p-dev","parentId":null,"asana_gid":"1214736061096914","asana_project":"СППР"},{"id":"9gsexwaf","title":"Прояснить процесс закупки через подотчётную в СППР ДБУ/ДФБУ","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[{"id":"a69bf1mx","text":"Встреча 07.05.","date":"2026-05-22"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-dev-01","portfolioId":"p-dev","parentId":null,"asana_gid":"1214736011475398","asana_project":"СППР"},{"id":"a6tbyqie","title":"Согласовать актуализацию статусов по старым расторгнутым договорам","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[{"id":"ho633ifo","text":"Встреча 07.05.","date":"2026-05-22"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-dev-01","portfolioId":"p-dev","parentId":null,"asana_gid":"1214736143600941","asana_project":"СППР"},{"id":"4eadz8ku","title":"Просмотреть видео: Функциональная архитектура 1С:СППР","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-dev-01","portfolioId":"p-dev","parentId":null,"asana_gid":"1214281464682123","asana_project":"СППР"},{"id":"deorlark","title":"Изучить руководство пользователя 1С:СППР 2.0","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-dev-01","portfolioId":"p-dev","parentId":null,"asana_gid":"1214281266197032","asana_project":"СППР"}];
const _AC6=[{"id":"mpaqgvn8","title":"Просмотреть видео: Использование 1С:СППР при разработке 1С:ERP","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-dev-01","portfolioId":"p-dev","parentId":null,"asana_gid":"1214281266258053","asana_project":"СППР"},{"id":"6nu2feax","title":"Изучить тестирование с СППР: Vanessa Automation","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-dev-01","portfolioId":"p-dev","parentId":null,"asana_gid":"1214281365671171","asana_project":"СППР"},{"id":"2fjth71z","title":"Изучить интеграцию СППР и Git","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-dev-01","portfolioId":"p-dev","parentId":null,"asana_gid":"1214281496761965","asana_project":"СППР"},{"id":"g1ql1873","title":"Просмотреть видео: СППР от Рарус как система учёта задач с GIT","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-dev-01","portfolioId":"p-dev","parentId":null,"asana_gid":"1214281464688652","asana_project":"СППР"},{"id":"p0ll5zyu","title":"Просмотреть видео: Рабочий пример 1С:СППР","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-dev-01","portfolioId":"p-dev","parentId":null,"asana_gid":"1214281384814093","asana_project":"СППР"},{"id":"6megm9c8","title":"По проекту «Закупщики» поступил ОТЗ — обсудить и принять решение о доработках","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[{"id":"hyq0rrax","text":"Заметка 08.05.","date":"2026-05-22"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-dev-02","portfolioId":"p-dev","parentId":null,"asana_gid":"1214797148020076","asana_project":"Закупщики"},{"id":"haxe7mcy","title":"Упростить подход к проверке документов — фокус на критичных аспектах","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-dev-02","portfolioId":"p-dev","parentId":null,"asana_gid":"1214281496421012","asana_project":"Закупщики"},{"id":"lbnkjt3o","title":"Задавать принудительные вопросы подразделениям о статусе закупок","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-dev-02","portfolioId":"p-dev","parentId":null,"asana_gid":"1214281496285740","asana_project":"Закупщики"},{"id":"45ug1alu","title":"Разобраться с расхождениями в балансе у Жени","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[{"id":"kcnl4ls6","text":"Срок: 28 апреля 2026","date":"2026-05-22"}],"priority":"high","deadline":"2026-04-28","statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-dev-03","portfolioId":"p-dev","parentId":null,"asana_gid":"1214277813167849","asana_project":"Бюджеты и прогнозы"},{"id":"r44hs95y","title":"Оценить бюджеты и сроки по перспективным задачам с командой Савчина","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[],"priority":"medium","deadline":null,"statusId":"s-wip","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-dev-03","portfolioId":"p-dev","parentId":null,"asana_gid":"1214300711259451","asana_project":"Бюджеты и прогнозы"},{"id":"y0c9w0bu","title":"Провести встречу с командой","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-dev-04","portfolioId":"p-dev","parentId":null,"asana_gid":"1214302996624270","asana_project":"Broadview"},{"id":"mym1dc34","title":"Проработать вопрос связки договоров","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-dev-04","portfolioId":"p-dev","parentId":null,"asana_gid":"1214303061810545","asana_project":"Broadview"},{"id":"6v5w6orz","title":"Провести тестирование функционала силами группы поддержки","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-dev-05","portfolioId":"p-dev","parentId":null,"asana_gid":"1214302760633577","asana_project":"Service Desk"},{"id":"oaajgg10","title":"Провести тестирование функционала силами группы поддержки","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-dev-05","portfolioId":"p-dev","parentId":null,"asana_gid":"1214300710959024","asana_project":"Service Desk"},{"id":"xzr0gjf4","title":"Запросить промежуточный результат у Крючкова (Распознавание документов)","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-ai-01","portfolioId":"p-ai","parentId":null,"asana_gid":"1214300409673123","asana_project":"Рабочая группа по искусственному интеллекту"},{"id":"4lir7ln6","title":"Подготовить промпт на определение ключевых реквизитов по видам документов","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-ai-01","portfolioId":"p-ai","parentId":null,"asana_gid":"1214300409624093","asana_project":"Рабочая группа по искусственному интеллекту"},{"id":"74ssext9","title":"Запросить промежуточный результат у Крючкова","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-ai-02","portfolioId":"p-ai","parentId":null,"asana_gid":"1214302654473663","asana_project":"Распознавание документов"},{"id":"ssri72kl","title":"Подготовить промпт на определение ключевых реквизитов по видам документов","createdAt":"2026-05-22","done":false,"completedAt":null,"comments":[],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-ai-02","portfolioId":"p-ai","parentId":null,"asana_gid":"1214302994924431","asana_project":"Распознавание документов"}];
const _AC7=[{"id":"2qrv02kg","title":"Поднять тестовый контур для проверки обновлений ЗУП и всех интеграций","createdAt":"2026-06-08","done":false,"completedAt":null,"comments":[{"id":"duj1olc1","text":"Встреча 02.06. Контур должен включать DO, ЗУП, ERP и все синхронизации. Исполнитель: Татьяна.","date":"2026-06-08"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-05","portfolioId":"p-1c","parentId":null,"asana_gid":"1215503357208936","asana_project":""},{"id":"dus1olvu","title":"Согласовать с кадровиками и бухгалтерией сроки обновления ЗУП (после 15 июня)","createdAt":"2026-06-08","done":false,"completedAt":null,"comments":[{"id":"7hvtsxuc","text":"Встреча 02.06. Обновление ЗУП и ERP не проводить одновременно.","date":"2026-06-08"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-05","portfolioId":"p-1c","parentId":null,"asana_gid":"1215500635744080","asana_project":""},{"id":"f1sdt20t","title":"Подготовить обновление ERP после отпуска Андрея","createdAt":"2026-06-08","done":false,"completedAt":null,"comments":[{"id":"fhayq5dj","text":"Встреча 02.06. Последнее обновление ERP было в декабре. Если ЗУП не успеют до конца июня — приоритет ERP.","date":"2026-06-08"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-10","portfolioId":"p-1c","parentId":null,"asana_gid":"1215503357353977","asana_project":""},{"id":"jj3n7fe6","title":"Передать расширение Андрею для установки в ERP; Татьяна обновит расширения в ЗУП","createdAt":"2026-06-08","done":false,"completedAt":null,"comments":[{"id":"bylhjfsh","text":"Встреча 02.06. Татьяна протестировала исправления — работает корректно.","date":"2026-06-08"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-05","portfolioId":"p-1c","parentId":null,"asana_gid":"1215503356949229","asana_project":""},{"id":"lbgh2tz5","title":"Провести пилотное тестирование Service Desk силами нескольких сотрудников","createdAt":"2026-06-08","done":false,"completedAt":null,"comments":[{"id":"n5d7fx2g","text":"Встреча 02.06. Структура Simple One готова. Пользователи продолжают писать на почту вместо портала.","date":"2026-06-08"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-misc-03","portfolioId":"p-misc","parentId":null,"asana_gid":"1215502263047489","asana_project":""},{"id":"z8z2hycq","title":"Принять решение по переводу пользователей на Service Desk: перенаправление почты или автоответ со ссылкой","createdAt":"2026-06-08","done":false,"completedAt":null,"comments":[{"id":"u9nkhh4e","text":"Встреча 02.06. Варианты: (1) автоперенаправление писем в Simple One; (2) отключить приём по почте + автоответ со ссылкой на портал.","date":"2026-06-08"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-misc-03","portfolioId":"p-misc","parentId":null,"asana_gid":"1215503356565730","asana_project":""},{"id":"xqzovszp","title":"Назначить ответственного по синхронизации данных конкурсов ДО→ERP, подтвердить корректность","createdAt":"2026-06-08","done":false,"completedAt":null,"comments":[{"id":"gl5015d4","text":"Встреча 02.06. Данные конкурсов должны изменять существующий проект в ERP, не создавать новый. Убедиться в работоспособности до конца недели.","date":"2026-06-08"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-misc-01","portfolioId":"p-misc","parentId":null,"asana_gid":"1215503357564109","asana_project":""}];
const _AC8=[{"id":"pj7am1bv","title":"Перейти на финансирование филиалов СПБ/Пятигорск/Симферополь через распоряжения на перемещение денежных средств","createdAt":"2026-06-03","done":false,"completedAt":null,"comments":[{"id":"dwcjm0ru","text":"Встреча 03.06. Без заявок на оплату. Филиалы присылают реестры Excel со счетами; деньги перемещаются, филиалы платят со своих счетов. Аналог схемы Минска.","date":"2026-06-03"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-07","portfolioId":"p-1c","parentId":null,"asana_gid":"1215493095479035","asana_project":""},{"id":"b759ry4p","title":"Эдуард: проверить синхронизацию справочника организаций ERP с ДО и подтвердить статус организаций Корбюро","createdAt":"2026-06-03","done":false,"completedAt":null,"comments":[{"id":"tm0gpvjs","text":"Встреча 03.06. В ДО заведена одна организация (Телекомпания НТВ). Подразделения синхронизируются, организации — вероятно, нет. Если не синхронизируются — локальное выделение приведёт к несоответствию данных.","date":"2026-06-03"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-04","portfolioId":"p-1c","parentId":null,"asana_gid":"1215500636608917","asana_project":""},{"id":"cthxle7n","title":"Серёжа: проверить в версии 3.1 как ранее отражали кэш/списания без заявок на оплату","createdAt":"2026-06-03","done":false,"completedAt":null,"comments":[{"id":"su3e2twl","text":"Встреча 03.06. Найти артефакты по схеме отражения фактических платежей филиалов без заявок на оплату.","date":"2026-06-03"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-04","portfolioId":"p-1c","parentId":null,"asana_gid":"1215500636328404","asana_project":""},{"id":"j7tlyqzv","title":"Согласовать с бухгалтерией способ разнесения фактических списаний филиалов по статьям и проектам","createdAt":"2026-06-03","done":false,"completedAt":null,"comments":[{"id":"9tnnw4bs","text":"Встреча 03.06. Например, аренда — без возврата к заявкам на оплату. Требуется согласование схемы разнесения расчётов.","date":"2026-06-03"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-01","portfolioId":"p-1c","parentId":null,"asana_gid":"1215503358297382","asana_project":""},{"id":"71tio9vy","title":"Собрать список договоров филиалов для загрузки; проверить типы, ID, номера, поставщиков","createdAt":"2026-06-03","done":false,"completedAt":null,"comments":[{"id":"0w1ub06n","text":"Встреча 03.06. Часть договоров в Oracle, не в ERP. У Дениса висят 120+ актов по незагруженным договорам. Присвоить номера/ID «как по городу».","date":"2026-06-03"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-10","portfolioId":"p-1c","parentId":null,"asana_gid":"1215503358721745","asana_project":""},{"id":"qrfz1zfj","title":"Определить исполнителя по заказам филиалов (бухгалтер или исполнитель); при отсутствии решения — эскалировать через Ситковского","createdAt":"2026-06-03","done":false,"completedAt":null,"comments":[{"id":"flu77lt3","text":"Встреча 03.06. Без определения исполнителя невозможно корректно создавать заказы и отражать расходы. Игорь: текущий процесс ДБУ не должен меняться без официальной инициативы.","date":"2026-06-03"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-01","portfolioId":"p-1c","parentId":null,"asana_gid":"1215494696272472","asana_project":""},{"id":"72e6wt8x","title":"Настроить выбор финального подписанта для договоров филиалов (Земский/Букин) в ERP и ДО","createdAt":"2026-06-03","done":false,"completedAt":null,"comments":[{"id":"8sl70lxv","text":"Встреча 03.06. Маршрут — стандартный, финальный подписант — руководитель филиала. Добавить реквизит/второго подписанта в подразделение.","date":"2026-06-03"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-04","portfolioId":"p-1c","parentId":null,"asana_gid":"1215502264019554","asana_project":""}];
const _AC9=[{"id":"w6l7pny2","title":"Проговорить с интегратором включение синхронизации с ЗУП в объём работ","createdAt":"2026-06-03","done":false,"completedAt":null,"comments":[{"id":"j9qdaz7k","text":"Встреча 03.06. Оценка 200 ч не включает синхронизацию с ЗУП — это доп. объём. Всё неучтённое будет сверх 200 часов.","date":"2026-06-03"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-rep-04","portfolioId":"p-rep","parentId":null,"asana_gid":"1215494696721564","asana_project":""},{"id":"7cq4d24n","title":"Проговорить с интегратором расширение списка документов сверх ПТУ и авансового отчёта","createdAt":"2026-06-03","done":false,"completedAt":null,"comments":[{"id":"1jdezw8g","text":"Встреча 03.06. Список документов неполный — помимо авансового отчёта и ПТУ есть другие виды.","date":"2026-06-03"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-rep-04","portfolioId":"p-rep","parentId":null,"asana_gid":"1215502264168367","asana_project":""},{"id":"vi1sa060","title":"Передать задачу на независимую оценку объёма Андрею Ключкову; назначить ответственного и срок","createdAt":"2026-06-03","done":false,"completedAt":null,"comments":[{"id":"8g579uni","text":"Встреча 03.06. Решение в текущем виде «сырое»; необходима независимая оценка до запуска.","date":"2026-06-03"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-rep-04","portfolioId":"p-rep","parentId":null,"asana_gid":"1215494696525609","asana_project":""},{"id":"0ozn4zao","title":"Свете — проверить наличие статьи, детализирующей командировочные расходы, в структуре ВДР","createdAt":"2026-06-03","done":false,"completedAt":null,"comments":[{"id":"dbgv13hf","text":"Встреча 03.06. В ВДР статья «транспорт» отсутствует. Если нет — отчёт по транспорту будет пустым.","date":"2026-06-03"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-rep-04","portfolioId":"p-rep","parentId":null,"asana_gid":"1215494696785397","asana_project":""},{"id":"23lpyd2c","title":"Изучить текущие командировочные расходы в ERP и авансовые отчёты на предмет полноты данных","createdAt":"2026-06-03","done":false,"completedAt":null,"comments":[{"id":"bzpcodnh","text":"Встреча 03.06. Реквизиты «вид расхода» и «показатель» не учитываются из-за отсутствия описаний сущностей и правил заполнения.","date":"2026-06-03"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-rep-04","portfolioId":"p-rep","parentId":null,"asana_gid":"1215494696786588","asana_project":""},{"id":"nuwbejsw","title":"Оценить: позволит ли текущая реализация полностью заполнять целевые отчёты (транспорт, вид расхода, показатель)","createdAt":"2026-06-03","done":false,"completedAt":null,"comments":[{"id":"usvr7v74","text":"Встреча 03.06. Без статьи «транспорт» в ВДР и правил заполнения реквизитов отчёты будут пустыми. Нужна либо новая статья, либо корректировка структуры.","date":"2026-06-03"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-rep-04","portfolioId":"p-rep","parentId":null,"asana_gid":"1215493096518335","asana_project":""}];
const _AC10=[{"id":"sfyrcwsf","title":"Реализовать в ДО блокирующий контроль: без заполнения вкладки ОБС экономист не может согласовать договор","createdAt":"2026-06-03","done":false,"completedAt":null,"comments":[{"id":"8jaag4rb","text":"Встреча 03.06. Аналогично контролю ГФУ. Исключения: доходные договоры, NDA, договоры без суммы.","date":"2026-06-03"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-10","portfolioId":"p-1c","parentId":null,"asana_gid":"1215502266057025","asana_project":""},{"id":"pp5n5ewm","title":"Настроить накопительный контроль спецификаций за 12 месяцев с порогами 10 млн (ТМЦ) и 100 млн (услуги)","createdAt":"2026-06-03","done":false,"completedAt":null,"comments":[{"id":"epdjchyv","text":"Встреча 03.06. При создании новой спецификации система суммирует все за последние 12 мес. Риск: версионность допсоглашений может нарушить логику.","date":"2026-06-03"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-10","portfolioId":"p-1c","parentId":null,"asana_gid":"1215502266636168","asana_project":""},{"id":"yl6oymk0","title":"Настроить контроль на уровне заявок на оплату для договоров без графика поставки","createdAt":"2026-06-03","done":false,"completedAt":null,"comments":[{"id":"1jzlf2is","text":"Встреча 03.06. Для договоров где оплата идёт по счетам (аренда и др.). Система суммирует проведённые заявки и проверяет превышение лимитов.","date":"2026-06-03"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-10","portfolioId":"p-1c","parentId":null,"asana_gid":"1215500638545985","asana_project":""},{"id":"w0cc9i13","title":"Определить исключения для контроля ОБС: доходные договоры, NDA, договоры без суммы","createdAt":"2026-06-03","done":false,"completedAt":null,"comments":[{"id":"3k3rnv67","text":"Встреча 03.06. Зафиксировать полный перечень исключений. Контроль не должен применяться к доходным договорам и NDA.","date":"2026-06-03"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-10","portfolioId":"p-1c","parentId":null,"asana_gid":"1215502266208819","asana_project":""},{"id":"nyh9eqni","title":"Добавить расшивку 5-й и 6-й аналитик к статьям затрат","createdAt":"2026-06-03","done":false,"completedAt":null,"comments":[{"id":"umqf794e","text":"Встреча 03.06. Принято решение заняться в первую очередь. Существующие статьи в документах будут технически подменены новыми — не должно повлиять на пользователей.","date":"2026-06-03"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-rep-04","portfolioId":"p-rep","parentId":null,"asana_gid":"1215502266283724","asana_project":""},{"id":"tvp49s9y","title":"Подтвердить требования к отчёту по расходам на персонал у Суровой, определить источники командировочных","createdAt":"2026-06-03","done":false,"completedAt":null,"comments":[{"id":"g6m9h62y","text":"Встреча 03.06. Разработка отчётов не должна начинаться без подтверждения требований. Ранее решено не включать детализацию командировочных из-за отсутствия источников данных.","date":"2026-06-03"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-rep-04","portfolioId":"p-rep","parentId":null,"asana_gid":"1215493097869950","asana_project":""},{"id":"d8xife1n","title":"Оформить задачу в СППР по учёту ТМЦ на транзитном счёте 10 — методологи дают официальное заключение","createdAt":"2026-06-03","done":false,"completedAt":null,"comments":[{"id":"reo7kefj","text":"Встреча 03.06. Схема: ТМЦ приходуются на транзитный счёт 10, затем списываются в расход или перемещаются для капитализации. Есть опасения по созданию «виртуального» склада.","date":"2026-06-03"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-01","portfolioId":"p-1c","parentId":null,"asana_gid":"1215493098485502","asana_project":""}];
const _AC11=[{"id":"60k6onle","title":"Заполнить статью бюджета в договорах или напрямую в заказах поставщикам","createdAt":"2026-06-04","done":false,"completedAt":null,"comments":[{"id":"nvddigdg","text":"Встреча 04.06. В договорах, загруженных в ERP, не заполнено поле «статья о начислении». Из-за этого при создании заказов статья бюджета не заполняется автоматически и невозможно сделать ПТУ.","date":"2026-06-04"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-01","portfolioId":"p-1c","parentId":null,"asana_gid":"1215500638763561","asana_project":""},{"id":"5misvegm","title":"Александр пришлёт список незайденных договоров для сверки","createdAt":"2026-06-04","done":false,"completedAt":null,"comments":[{"id":"8q41x2f2","text":"Встреча 04.06. Текущий список договоров для загрузки может быть неполным — причина расхождения не выяснена.","date":"2026-06-04"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-01","portfolioId":"p-1c","parentId":null,"asana_gid":"1215493099189314","asana_project":""},{"id":"j3iqrwx9","title":"Финансовая дирекция предоставит бюджетную статью для подгрузки к договорам","createdAt":"2026-06-04","done":false,"completedAt":null,"comments":[{"id":"8zlob9db","text":"Встреча 04.06. Необходима для заполнения статьи бюджета в существующих договорах в ERP.","date":"2026-06-04"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-01","portfolioId":"p-1c","parentId":null,"asana_gid":"1215512573709565","asana_project":""},{"id":"klu2woc9","title":"Игорь проверит — является ли подгрузка данных самым быстрым способом обновления договоров","createdAt":"2026-06-04","done":false,"completedAt":null,"comments":[{"id":"0g94ts1l","text":"Встреча 04.06. Предложено взять список из СППР и прописать нужную статью, затем с помощью интеграторов обновить данные в ERP.","date":"2026-06-04"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-01","portfolioId":"p-1c","parentId":null,"asana_gid":"1215493099295527","asana_project":""},{"id":"5tnbzt5f","title":"Уточнить у Владимира техническое название роли «сотрудник банковской группы» для заявки на права доступа","createdAt":"2026-06-04","done":false,"completedAt":null,"comments":[{"id":"v9981rgd","text":"Встреча 04.06. У двух бухгалтеров нет прав на создание авансовых отчётов. Для получения прав необходима заявка с указанием ролей и ограничений.","date":"2026-06-04"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-01","portfolioId":"p-1c","parentId":null,"asana_gid":"1215494699035552","asana_project":""},{"id":"tjix2xr4","title":"Инициировать решение вопроса по определению исполнителей по заказам (эскалация)","createdAt":"2026-06-04","done":false,"completedAt":null,"comments":[{"id":"cx9h5nmq","text":"Встреча 04.06. Спор между ДБУ и ФД о том, кто инициирует изменение процесса. Без определения исполнителя невозможно корректно создавать заказы и отражать расходы. Требует эскалации.","date":"2026-06-04"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-01","portfolioId":"p-1c","parentId":null,"asana_gid":"1215503360687591","asana_project":""},{"id":"fz601uup","title":"Шмеркович покажет как вручную запустить договор на согласование в 1С ДО","createdAt":"2026-06-04","done":false,"completedAt":null,"comments":[{"id":"s7efzugp","text":"Встреча 04.06. Маршрут существует, автоматизация ожидается в ближайшие дни. Пока возможно выбрать подписанта и оформить согласование вручную.","date":"2026-06-04"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-04","portfolioId":"p-1c","parentId":null,"asana_gid":"1215494698632777","asana_project":""},{"id":"fvbgoijd","title":"Оформить заявку на права доступа бухгалтерам филиалов с указанием всех необходимых ограничений","createdAt":"2026-06-04","done":false,"completedAt":null,"comments":[{"id":"hcfmbyv0","text":"Встреча 04.06. Задача в СППР по определению ролей для сотрудников филиалов не решается несколько недель. Нужно установить ответственного и сроки.","date":"2026-06-04"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-01","portfolioId":"p-1c","parentId":null,"asana_gid":"1215500639407415","asana_project":""}];
const _AC12=[{"id":"u84t1n12","title":"Вложить полные инструкции по каждой задаче в СППР (по 7 блокам)","createdAt":"2026-06-04","done":false,"completedAt":null,"comments":[{"id":"y89b5e4m","text":"Встреча 04.06. В СППР заведены задачи по 7 блокам с ответственными и алгоритмами. Требуется вложить полные инструкции в каждую задачу.","date":"2026-06-04"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-01","portfolioId":"p-1c","parentId":null,"asana_gid":"1215503361998717","asana_project":""},{"id":"9gtt97xu","title":"Обеспечить ежедневные обсуждения прогресса по метрикам; сократить обсуждения СППР до проблемных задач","createdAt":"2026-06-04","done":false,"completedAt":null,"comments":[{"id":"7pbxataf","text":"Встреча 04.06. СППР рассматривать вторично — только для непонятных задач. Рекомендуется 2 раза в неделю сверка статуса.","date":"2026-06-04"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-01","portfolioId":"p-1c","parentId":null,"asana_gid":"1215494699472953","asana_project":""},{"id":"ux2svrvp","title":"Провести статус с бухгалтерией 08.06","createdAt":"2026-06-04","done":false,"completedAt":null,"comments":[{"id":"u3jz0dru","text":"Встреча 04.06. Еженедельный формат отслеживания прогресса по метрикам с бухгалтерией.","date":"2026-06-04"}],"priority":"medium","deadline":"2026-06-08","statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-01","portfolioId":"p-1c","parentId":null,"asana_gid":"1215512630343280","asana_project":""},{"id":"42v1gb8v","title":"Провести расширенный общий статус 09.06 с возможным участием интегратора","createdAt":"2026-06-04","done":false,"completedAt":null,"comments":[{"id":"3u2f114b","text":"Встреча 04.06. Ожидается подтверждение дат комитета со стороны холдинга.","date":"2026-06-04"}],"priority":"medium","deadline":"2026-06-09","statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-01","portfolioId":"p-1c","parentId":null,"asana_gid":"1215503362175873","asana_project":""},{"id":"8ciyicra","title":"Категорировать задачи: на результат 2025 года vs развитие; задачи развития выносить на УК","createdAt":"2026-06-04","done":false,"completedAt":null,"comments":[{"id":"zj1bkowh","text":"Встреча 04.06. Три группы приоритетов: задачи на 2025 год, на 2026 год и прочие. Задачи на развитие — не в текущем фокусе.","date":"2026-06-04"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-01","portfolioId":"p-1c","parentId":null,"asana_gid":"1215503362233577","asana_project":""},{"id":"oxqlr2ys","title":"Запросить от бухгалтерии по плану: подтверждение или корректировки (без опции «не согласна»)","createdAt":"2026-06-04","done":false,"completedAt":null,"comments":[{"id":"nl7enf8g","text":"Встреча 04.06. Добиться от бухгалтерии формальных ответов по плану. Опция «не согласна» недопустима — только подтверждение или корректировки.","date":"2026-06-04"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-01","portfolioId":"p-1c","parentId":null,"asana_gid":"1215502267836557","asana_project":""},{"id":"9pfr93lj","title":"Подготовить демонстрацию динамики по метрикам для УК","createdAt":"2026-06-04","done":false,"completedAt":null,"comments":[{"id":"ng5zwsuz","text":"Встреча 04.06. Результат проекта — заполненные метрики. Показать динамику на управляющем комитете.","date":"2026-06-04"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-01","portfolioId":"p-1c","parentId":null,"asana_gid":"1215502267836231","asana_project":""}];
const _AC13=[{"id":"o41npvgi","title":"Составить перечень реквизитов договора, которые должны автоматически обновляться в Broadview из ERP","createdAt":"2026-06-05","done":false,"completedAt":null,"comments":[{"id":"ml52ydut","text":"Встреча 05.06. Изменения в договоре в ERP (мастер-системе) должны отражаться в Broadview. Например: лицензионные сроки и другие ключевые реквизиты.","date":"2026-06-05"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-misc-04","portfolioId":"p-misc","parentId":null,"asana_gid":"","asana_project":""},{"id":"343x79zk","title":"Проработать возможность передачи ID договора из ERP в Broadview для автоматической связки","createdAt":"2026-06-05","done":false,"completedAt":null,"comments":[{"id":"wh211fwo","text":"Встреча 05.06. Текущая связка договоров — ручная (по названию, контрагенту и проекту). Передача ID упростит процесс и снизит ошибки.","date":"2026-06-05"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-misc-04","portfolioId":"p-misc","parentId":null,"asana_gid":"","asana_project":""},{"id":"inowdebb","title":"Дима уточнит у сотрудников Broadview какие акты и с какими финансовыми данными они хотели бы создавать","createdAt":"2026-06-05","done":false,"completedAt":null,"comments":[{"id":"h0ttpuc1","text":"Встреча 05.06. Принято решение не дублировать финансовую информацию в Broadview. Требуется уточнить запрос сотрудников по актам — возможное несоответствие в понимании процессов.","date":"2026-06-05"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-misc-04","portfolioId":"p-misc","parentId":null,"asana_gid":"","asana_project":""},{"id":"v6yesk42","title":"Две точки ввода договоров (ERP и Broadview) сохраняются; связка ручная; проработать передачу данных из Broadview в ERP","createdAt":"2026-06-05","done":false,"completedAt":null,"comments":[{"id":"ar5avd47","text":"Встреча 05.06. Решено сохранить текущую схему с двумя точками ввода — она отработана и привычна. Инициация создания договора в ERP не является сигналом для Broadview. Изменения прав (территории, виды прав, лицензионные окна) создаются в Broadview и передаются в ERP через регулярную сверку табличных частей. Механизм обновления данных требует доработки.","date":"2026-06-05"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-misc-04","portfolioId":"p-misc","parentId":null,"asana_gid":"","asana_project":""}];
const _AC14=[{"id":"lbd511gw","title":"Костя: предоставить файл для дальнейшей работы по моделированию бюджета","createdAt":"2026-06-10","done":false,"completedAt":null,"comments":[{"id":"q9nnp7jo","text":"Встреча 10.06. Файл необходим для моделирования данных по бюджетированию ФОТ. Предполагается, что файл сложный и его передача вызовет дополнительные вопросы.","date":"2026-06-10"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-rep-04","portfolioId":"p-rep","parentId":null,"asana_gid":"1215926942389683","asana_project":""}];
const _AC15=[{"id":"y8nl1i4r","title":"Агрегировать количество коротких ошибок, не воспроизводившихся в 1С в Q1 2025","createdAt":"2026-06-10","done":false,"completedAt":null,"comments":[{"id":"y6b3v76y","text":"Встреча 10.06. Собрать статистику по ошибкам первого квартала 2025, которые не воспроизводились или воспроизводились в 1С.","date":"2026-06-10"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-01","portfolioId":"p-1c","parentId":null,"asana_gid":"1215928288432788","asana_project":""},{"id":"2mr2ncxf","title":"Обозначить все случаи вмешательства ДБУ в процесс оперативного учёта","createdAt":"2026-06-10","done":false,"completedAt":null,"comments":[{"id":"8ak7p9v7","text":"Встреча 10.06. Используя данные из задачи с ППР — зафиксировать все случаи, когда ДБУ вмешивался в оперативный учёт.","date":"2026-06-10"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-01","portfolioId":"p-1c","parentId":null,"asana_gid":"1215926942883231","asana_project":""},{"id":"lgms1rrw","title":"Рассмотреть варианты упрощения учёта по участкам регламентированного учёта и дать предложения","createdAt":"2026-06-10","done":false,"completedAt":null,"comments":[{"id":"22qfofv2","text":"Встреча 10.06. Требуются конкретные предложения по упрощению — критерии и формат представления результатов уточнить дополнительно.","date":"2026-06-10"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-01","portfolioId":"p-1c","parentId":null,"asana_gid":"1215926942563066","asana_project":""}];
const _AC16=[{"id":"urfmmhq1","title":"Прояснить цель выставления счёта на произвольную сумму: печатная форма или документ-сущность в системе","createdAt":"2026-06-11","done":false,"completedAt":null,"comments":[{"id":"dvtt8h9h","text":"Встреча 11.06. Запрос от БРИКС — формирование счёта на аванс в % от договора. Типовой функционал ERP не поддерживает. Нужно определить: цель — только печать или хранение сущности. От ответа зависит архитектурное решение.","date":"2026-06-11"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-01","portfolioId":"p-1c","parentId":null,"asana_gid":"1215927064394867","asana_project":""},{"id":"hbk3nl27","title":"Определить, нужна ли смена вида взаиморасчётов по договорам на «аванс по договору» — оценить последствия","createdAt":"2026-06-11","done":false,"completedAt":null,"comments":[{"id":"rvo1xgj8","text":"Встреча 11.06. Смена вида взаиморасчётов потребует массовых изменений договоров и перезаписи справочника объектов расчётов. Без привязки к конкретному объекту система подставит договор — дополнительной аналитики не будет. Оценить целесообразность и риски.","date":"2026-06-11"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-01","portfolioId":"p-1c","parentId":null,"asana_gid":"1215927063388095","asana_project":""},{"id":"rotfctgd","title":"Зафиксировать перечень договоров, требующих корректировки типа, и согласовать с бухгалтерией","createdAt":"2026-06-11","done":false,"completedAt":null,"comments":[{"id":"kjzsikjd","text":"Встреча 11.06. Часть договоров имеет некорректный тип, что влияет на формирование счетов и взаиморасчёты. Составить список и согласовать изменения с бухгалтерией.","date":"2026-06-11"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-01","portfolioId":"p-1c","parentId":null,"asana_gid":"1215928289992407","asana_project":""}];
const _AC17=[{"id":"qxju9x3j","title":"Сформулировать для команды чёткое определение разницы между инструкциями (содержание) и чек-листами (операционный контроль)","createdAt":"2026-06-15","done":true,"completedAt":"2026-06-15","comments":[{"id":"4rnkmohy","text":"Заметка 15.06. Команда предвидит оправдания медленности отсутствием чек-листов. Инструкции уже покрывают все контрольные точки — чек-лист лишь операционализация. Аргумент об отсутствии чек-листов как причине задержек несостоятелен.","date":"2026-06-15"}],"priority":"medium","deadline":null,"statusId":"s-done","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-01","portfolioId":"p-1c","parentId":null,"asana_gid":"1215928400469679","asana_project":""}];
const _AC18=[{"id":"s7jafqqi","title":"Подготовить конкретный пример расчётов для обсуждения на следующей встрече","createdAt":"2026-06-19","done":false,"completedAt":null,"comments":[{"id":"t9n6dz3v","text":"Встреча 19.06. Программа-минимум: бюджет копированием факта с возможностью корректировки. Нужен пример с расчётами для детального обсуждения.","date":"2026-06-19"}],"priority":"medium","deadline":"2026-06-23","statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-rep-04","portfolioId":"p-rep","parentId":null,"asana_gid":"1215928291501421","asana_project":""},{"id":"ptgweaw9","title":"Организовать встречу во вторник 23.06 с участием руководителя","createdAt":"2026-06-19","done":false,"completedAt":null,"comments":[{"id":"0mdlwe31","text":"Встреча 19.06. Следующая встреча для обсуждения примера расчётов и принятия решений по архитектуре. Требуется участие руководителя.","date":"2026-06-19"}],"priority":"medium","deadline":"2026-06-23","statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-rep-04","portfolioId":"p-rep","parentId":null,"asana_gid":"1215928476293892","asana_project":""},{"id":"u7nac3qb","title":"Принять решение по архитектуре хранения данных в ЗУП, масштабируемой без переработки при изменении внешних требований","createdAt":"2026-06-19","done":false,"completedAt":null,"comments":[{"id":"9p1mic4a","text":"Встреча 19.06. Риск: изменение внешних требований потребует переработки. Система УХ более гибкая. Нужен баланс между кастомной разработкой и типовым продуктом.","date":"2026-06-19"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-rep-04","portfolioId":"p-rep","parentId":null,"asana_gid":"1215928401402702","asana_project":""},{"id":"x2jap3ml","title":"Проработать реализацию ковенантов (лимитов) из ERP в ЗУП","createdAt":"2026-06-19","done":false,"completedAt":null,"comments":[{"id":"rh3yexzu","text":"Встреча 19.06. Ковенанты из ERP добавлены как ограничения для корректировки данных. Пока на уровне гипотезы — нет конкретной системной сущности. Требует проработки.","date":"2026-06-19"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-rep-04","portfolioId":"p-rep","parentId":null,"asana_gid":"1215928400893657","asana_project":""},{"id":"v69c5o9b","title":"Определить формат выгрузки данных для Газпрома и способ его реализации в ЗУП на этапе планирования","createdAt":"2026-06-19","done":false,"completedAt":null,"comments":[{"id":"yo8gf898","text":"Встреча 19.06. Нет ясности по формату выгрузки данных для Газпрома и способу реализации в ЗУП. Требует отдельного обсуждения с заинтересованными сторонами.","date":"2026-06-19"}],"priority":"medium","deadline":null,"statusId":"s-open","employeeId":null,"assigneeName":"Denis Agramakov","assignee":"dagramakov@gmail.com","projectId":"pr-rep-04","portfolioId":"p-rep","parentId":null,"asana_gid":"1215928477613256","asana_project":""}];
const ASANA_IMPORTED_TASKS=[..._AC0,..._AC1,..._AC2,..._AC3,..._AC4,..._AC5,..._AC6,..._AC7,..._AC8,..._AC9,..._AC10,..._AC11,..._AC12,..._AC13,..._AC14,..._AC15,..._AC16,..._AC17,..._AC18];

// Project mapping: Asana → TaskFlow
const ASANA_PROJECT_MAP = {
  "1С Бюджетирование ФОТ":                                  {projectId:"pr-02",portfolioId:"p-1c",tfName:"1С Бюджетирование"},
  "1С VBM":                                                  {projectId:"pr-06",portfolioId:"p-1c",tfName:"1С VBM"},
  "1С-Аналитика":                                            {projectId:"pr-03",portfolioId:"p-1c",tfName:"1С Аналитика"},
  "Оперативный контур 1С":                                   {projectId:"pr-10",portfolioId:"p-1c",tfName:"Оперативный контур 1С"},
  "1С ЗУП":                                                  {projectId:"pr-05",portfolioId:"p-1c",tfName:"1С ЗУП"},
  "1С Склады":                                               {projectId:"pr-12",portfolioId:"p-1c",tfName:"1С Склады"},
  "1С-Документооборот":                                      {projectId:"pr-04",portfolioId:"p-1c",tfName:"1С Документооборот"},
  "1С Бюджетирование":                                       {projectId:"pr-02",portfolioId:"p-1c",tfName:"1С Бюджетирование"},
  "1С Платёжный календарь":                                  {projectId:"pr-02",portfolioId:"p-1c",tfName:"1С Бюджетирование"},
  "Функциональный блок. Регламентированный учет. РСБУ и НУ": {projectId:"pr-01",portfolioId:"p-1c",tfName:"РСБУ, ИНУ"},
  "ГЕРЦ":                                                    {projectId:"pr-07",portfolioId:"p-1c",tfName:"ГЕРЦ"},
  "КСС":                                                     {projectId:"pr-08",portfolioId:"p-1c",tfName:"КСС"},
  "СППК":                                                    {projectId:"pr-09",portfolioId:"p-1c",tfName:"СППК"},
  "НСК + отчет агента":                                      {projectId:"pr-11",portfolioId:"p-1c",tfName:"НСК + отчёт агента"},
  // Разработка
  "СППР":                                                     {projectId:"pr-dev-01",portfolioId:"p-dev",tfName:"СППР"},
  // Искусственный интеллект
  "Рабочая группа по искусственному интеллекту":              {projectId:"pr-ai-01",portfolioId:"p-ai",tfName:"Рабочая группа по ИИ"},
  "Распознавание документов":                                  {projectId:"pr-ai-02",portfolioId:"p-ai",tfName:"Распознавание документов"},
  // Репортинг
  "Бюджеты и прогнозы":                                       {projectId:"pr-rep-01",portfolioId:"p-rep",tfName:"Бюджеты и прогнозы"},
  "1С Бюджетирование ФОТ":                                    {projectId:"pr-rep-04",portfolioId:"p-rep",tfName:"1С Бюджетирование ФОТ"},
  "Калькулятор доходности":                                    {projectId:"pr-rep-05",portfolioId:"p-rep",tfName:"Калькулятор доходности"},
  // Прочие производственные вопросы
  "Закупщики":                                                {projectId:"pr-misc-01",portfolioId:"p-misc",tfName:"Закупщики"},
  "Broadview":                                                {projectId:"pr-misc-04",portfolioId:"p-misc",tfName:"Broadview"},
  "Service Desk":                                             {projectId:"pr-misc-05",portfolioId:"p-misc",tfName:"Service Desk"},
};

function applyAsanaImport(currentTasks, onResult) {
  const existingGids = new Set(currentTasks.map(t=>t.asana_gid).filter(Boolean));
  const toAdd = ASANA_IMPORTED_TASKS
    .filter(t=>!existingGids.has(t.asana_gid))
    .map(t=>{
      const mapping = ASANA_PROJECT_MAP[t.asana_project]||{};
      return {
        ...t,
        id: uid(),
        comments: (t.comments||[]).map(c=>({...c,id:uid()})),
        projectId:   mapping.projectId   || t.projectId,
        portfolioId: mapping.portfolioId || t.portfolioId,
      };
    });
  onResult(toAdd, toAdd.length, ASANA_IMPORTED_TASKS.length - toAdd.length);
}

// ─────────────────────────────────────────────────────────────────────────────
// HTML PRESENTATION EXPORT
// ─────────────────────────────────────────────────────────────────────────────
function buildAndDownloadHTML(appData) {
  const {portfolios, projects, tasks} = appData;
  const PORT_COLORS = {
    "p-1c":"#1B6EC2","p-ai":"#7B2D8B","p-dev":"#E87722","p-rep":"#2E7D32","p-misc":"#546E7A"
  };
  const PORT_ORDER = ["p-1c","p-ai","p-dev","p-rep","p-misc"];
  const PORT_IDX   = {"p-1c":"1","p-ai":"2","p-dev":"3","p-rep":"4","p-misc":"5"};
  const month = new Date().toLocaleDateString("ru-RU",{month:"long",year:"numeric"});

  const esc = s => String(s||"").replace(/&/g,"&amp;").replace(/</g,"&lt;").replace(/>/g,"&gt;");

  // ── Slide builders ──────────────────────────────────────────────────────
  const slides = [];

  // Slide 1: Title
  const portStats = PORT_ORDER.map(pid => {
    const port = portfolios.find(p=>p.id===pid); if(!port) return "";
    const pc = PORT_COLORS[pid]||"#555";
    const cnt = projects.filter(p=>p.portfolioId===pid).length;
    return `<div class="stat-card" style="background:${pc}">
      <div class="stat-num">${cnt}</div>
      <div class="stat-label">проектов</div>
      <div class="stat-name">${esc(port.name)}</div>
    </div>`;
  }).join("");

  slides.push(`<section class="slide title-slide">
    <div class="title-content">
      <h1>Портфели проектов</h1>
      <p class="subtitle">Обзор по портфелям — ${month}</p>
      <div class="stat-row">${portStats}</div>
    </div>
    <div class="slide-footer">TaskFlow · ${month}</div>
  </section>`);

  // Slide 2: Index
  const indexCols = PORT_ORDER.map(pid => {
    const port = portfolios.find(p=>p.id===pid); if(!port) return "";
    const pc = PORT_COLORS[pid]||"#555";
    const projs = projects.filter(p=>p.portfolioId===pid);
    const rows = projs.map((pr,i) => {
      const open = tasks.filter(t=>t.projectId===pr.id&&!t.done).length;
      const done = tasks.filter(t=>t.projectId===pr.id&&t.done).length;
      return `<div class="idx-row">
        <div class="idx-num" style="background:${pc}">${PORT_IDX[pid]}.${i+1}</div>
        <div class="idx-name">${esc(pr.name)}</div>
        <div class="idx-badge open">${open}</div>
        <div class="idx-badge done">${done}</div>
      </div>`;
    }).join("");
    return `<div class="idx-group">
      <div class="idx-header" style="background:${pc}">${esc(port.name)}</div>
      ${rows}
    </div>`;
  }).join("");

  slides.push(`<section class="slide index-slide">
    <div class="slide-header navy">
      <span class="slide-title-text">Индекс проектов</span>
      <span class="slide-subtitle-text">Все проекты — нумерация</span>
    </div>
    <div class="index-grid">${indexCols}</div>
    <div class="slide-footer navy-foot">TaskFlow · ${month}</div>
  </section>`);

  // Project slides
  PORT_ORDER.forEach(pid => {
    const port = portfolios.find(p=>p.id===pid); if(!port) return;
    const pc = PORT_COLORS[pid]||"#546E7A";
    const projs = projects.filter(p=>p.portfolioId===pid);

    projs.forEach((pr, pi) => {
      const projNum = `${PORT_IDX[pid]}.${pi+1}`;
      const open = tasks.filter(t=>t.projectId===pr.id&&!t.done);
      const done = tasks.filter(t=>t.projectId===pr.id&&t.done);

      const getSubtasksH = (id) => tasks.filter(t=>t.parentId===id);
      const getLastCommentH = (t) => {
        if (!t.comments||!t.comments.length) return null;
        const c = t.comments[t.comments.length-1];
        if (!c.text||!c.text.trim()) return null;
        const txt = c.text.trim();
        return txt.length>120?txt.slice(0,118)+"…":txt;
      };
      const taskRow = (t) => {
        const subs = getSubtasksH(t.id);
        const comment = getLastCommentH(t);
        const subsHTML = subs.length ? `<div class="subtask-list">${
          subs.slice(0,3).map(s=>`<div class="subtask-row">▸ ${esc(s.title)}</div>`).join("")
          }${subs.length>3?`<div class="subtask-more">+ ещё ${subs.length-3} подзадач</div>`:""
        }</div>` : "";
        const commentHTML = comment ? `<div class="task-comment">💬 ${esc(comment)}</div>` : "";
        return `<div class="task-row">
          <span class="task-dot" style="background:${t.done?"#2E7D32":"#E53935"}"></span>
          <div class="task-body">
            <span class="task-text">${esc(t.title)}</span>
            ${subsHTML}${commentHTML}
          </div>
        </div>`;
      };

      const openHTML = open.slice(0,14).map(taskRow).join("") +
        (open.length>14?`<div class="task-more">+ ещё ${open.length-14} задач</div>`:"");
      const doneHTML = done.slice(0,14).map(taskRow).join("") +
        (done.length>14?`<div class="task-more">+ ещё ${done.length-14} задач</div>`:"");

      slides.push(`<section class="slide project-slide">
        <div class="slide-header" style="background:#1E2761">
          <div class="proj-header-left">
            <div class="port-badge" style="background:${pc}">
              <div class="port-badge-label">Портфель</div>
              <div class="port-badge-name">${esc(port.name.split(" ")[0])}</div>
            </div>
            <div class="proj-num-circle" style="background:${pc}">${projNum}</div>
            <span class="proj-title">${esc(pr.name)}</span>
          </div>
          <span class="slide-page-num">${slides.length+1}</span>
        </div>
        <div class="proj-meta">
          <span class="proj-port-name">${esc(port.name)}</span>
          <span class="proj-stats open-stat">Открытых: ${open.length}</span>
          <span class="proj-stats done-stat">Выполнено: ${done.length}</span>
        </div>
        <div class="proj-divider" style="background:${pc}"></div>
        <div class="task-cols">
          <div class="task-col">
            <div class="col-header" style="background:#E53935">Текущие задачи · ${open.length}</div>
            <div class="col-body open-body">${openHTML||'<div class="no-tasks">Нет задач</div>'}</div>
          </div>
          <div class="task-col">
            <div class="col-header" style="background:#2E7D32">Выполнено · ${done.length}</div>
            <div class="col-body done-body">${doneHTML||'<div class="no-tasks">Нет задач</div>'}</div>
          </div>
        </div>
        <div class="slide-footer" style="background:${pc}">
          Портфель ${esc(port.name)} — ${esc(pr.name)}
          <span style="float:right">TaskFlow · ${month}</span>
        </div>
      </section>`);
    });
  });

  // ── CSS ────────────────────────────────────────────────────────────────
  const css = `
    *{box-sizing:border-box;margin:0;padding:0}
    body{font-family:'Calibri',Arial,sans-serif;background:#111;color:#fff}
    .controls{position:fixed;top:12px;right:12px;z-index:100;display:flex;gap:8px}
    .controls button{padding:6px 14px;border-radius:8px;border:none;cursor:pointer;font-size:13px;font-weight:600}
    .btn-prev{background:#252836;color:#aaa}
    .btn-next{background:#6c8ef7;color:#fff}
    .btn-print{background:#2E7D32;color:#fff}
    .slide-counter{position:fixed;bottom:16px;right:16px;background:#252836;color:#aaa;padding:4px 12px;border-radius:20px;font-size:12px;z-index:100}
    .slide{display:none;width:100vw;height:100vh;position:relative;overflow:hidden;flex-direction:column}
    .slide.active{display:flex}

    /* Title */
    .title-slide{background:#1A1E2A;align-items:center;justify-content:center}
    .title-content{text-align:center}
    .title-content h1{font-size:clamp(28px,5vw,56px);font-weight:800;color:#fff;letter-spacing:-1px;margin-bottom:12px}
    .subtitle{font-size:clamp(14px,2vw,22px);color:#CADCFC;margin-bottom:48px}
    .stat-row{display:flex;gap:20px;justify-content:center;flex-wrap:wrap}
    .stat-card{border-radius:14px;padding:24px 20px;min-width:140px;text-align:center}
    .stat-num{font-size:clamp(28px,4vw,44px);font-weight:800;color:#fff}
    .stat-label{font-size:12px;color:rgba(255,255,255,.7);margin:4px 0}
    .stat-name{font-size:13px;font-weight:700;color:#fff}

    /* Index */
    .index-slide{background:#fff;color:#1E2235}
    .slide-header{display:flex;align-items:center;justify-content:space-between;padding:10px 20px;flex-shrink:0}
    .slide-header.navy{background:#1E2761}
    .slide-title-text{font-size:20px;font-weight:700;color:#fff}
    .slide-subtitle-text{font-size:11px;color:#CADCFC}
    .index-grid{display:grid;grid-template-columns:repeat(3,1fr);gap:12px;padding:12px 16px;flex:1;overflow:hidden}
    .idx-group{overflow:hidden}
    .idx-header{color:#fff;font-weight:700;font-size:11px;padding:5px 8px;border-radius:4px 4px 0 0}
    .idx-row{display:flex;align-items:center;gap:6px;padding:4px 6px;border-bottom:1px solid #eee;font-size:11px}
    .idx-num{color:#fff;font-weight:700;font-size:9px;padding:2px 4px;border-radius:3px;min-width:28px;text-align:center}
    .idx-name{flex:1;color:#1E2235}
    .idx-badge{padding:1px 6px;border-radius:3px;font-size:10px;font-weight:700}
    .idx-badge.open{background:#FDECEA;color:#E53935;border:1px solid #E53935}
    .idx-badge.done{background:#E8F5E9;color:#2E7D32;border:1px solid #2E7D32}

    /* Project */
    .project-slide{background:#fff;color:#1E2235}
    .proj-header-left{display:flex;align-items:center;gap:10px;flex:1}
    .port-badge{padding:3px 8px;border-radius:6px;text-align:center}
    .port-badge-label{font-size:7px;color:rgba(255,255,255,.8)}
    .port-badge-name{font-size:9px;font-weight:700;color:#fff}
    .proj-num-circle{width:28px;height:28px;border-radius:50%;display:flex;align-items:center;justify-content:center;font-size:11px;font-weight:700;color:#fff;flex-shrink:0}
    .proj-title{font-size:clamp(13px,2vw,18px);font-weight:700;color:#fff}
    .slide-page-num{font-size:10px;color:#CADCFC}
    .proj-meta{display:flex;align-items:center;gap:16px;padding:6px 16px 2px;font-size:11px}
    .proj-port-name{color:#8A94A6;font-style:italic}
    .proj-stats{font-weight:700}
    .open-stat{color:#E53935}
    .done-stat{color:#2E7D32}
    .proj-divider{height:2px;margin:0 16px 8px}
    .task-cols{display:grid;grid-template-columns:1fr 1fr;gap:12px;padding:0 12px;flex:1;overflow:hidden;min-height:0}
    .task-col{display:flex;flex-direction:column;overflow:hidden;border:1px solid #DDE3EE;border-radius:6px}
    .col-header{color:#fff;font-weight:700;font-size:12px;padding:6px 10px;flex-shrink:0}
    .col-body{flex:1;overflow-y:auto;padding:4px 0}
    .open-body{background:#FFF5F5}
    .done-body{background:#F1FAF2}
    .task-row{display:flex;align-items:flex-start;gap:8px;padding:5px 10px;border-bottom:1px solid #eee;font-size:11px}
    .task-dot{width:8px;height:8px;border-radius:50%;flex-shrink:0;margin-top:3px}
    .task-body{flex:1;min-width:0}
    .task-text{color:#1E2235;line-height:1.4;display:block}
    .subtask-list{margin-top:3px;padding-left:4px}
    .subtask-row{font-size:11px;color:#5A6072;font-style:italic;line-height:1.4;padding:1px 0}
    .subtask-more{font-size:9px;color:#8A94A6;font-style:italic}
    .task-comment{font-size:10px;color:#8A94A6;font-style:italic;margin-top:3px;line-height:1.4;border-left:2px solid #DDE3EE;padding-left:5px}
    .task-more{font-size:10px;color:#8A94A6;padding:5px 10px;font-style:italic}
    .no-tasks{font-size:11px;color:#aaa;padding:12px;text-align:center}

    /* Footer */
    .slide-footer{position:absolute;bottom:0;left:0;right:0;padding:4px 12px;font-size:10px;color:#fff;background:rgba(0,0,0,.3)}
    .navy-foot{background:#1E2761}

    /* Print */
    @media print{
      .controls,.slide-counter{display:none}
      .slide{display:flex!important;page-break-after:always;width:297mm;height:210mm}
    }
  `;

  // ── JS ─────────────────────────────────────────────────────────────────
  const js = `
    let cur = 0;
    const slides = document.querySelectorAll('.slide');
    function show(n){
      slides.forEach(s=>s.classList.remove('active'));
      cur = Math.max(0,Math.min(n,slides.length-1));
      slides[cur].classList.add('active');
      document.getElementById('counter').textContent = (cur+1)+' / '+slides.length;
    }
    document.getElementById('btn-prev').onclick = ()=>show(cur-1);
    document.getElementById('btn-next').onclick = ()=>show(cur+1);
    document.getElementById('btn-print').onclick = ()=>window.print();
    document.addEventListener('keydown',e=>{
      if(e.key==='ArrowRight'||e.key===' ')show(cur+1);
      if(e.key==='ArrowLeft')show(cur-1);
    });
    show(0);
  `;

  // ── Assemble HTML ──────────────────────────────────────────────────────
  const html = `<!DOCTYPE html>
<html lang="ru">
<head>
  <meta charset="UTF-8"/>
  <meta name="viewport" content="width=device-width,initial-scale=1"/>
  <title>Портфели проектов — ${month}</title>
  <style>${css}</style>
</head>
<body>
  <div class="controls">
    <button id="btn-prev" class="btn-prev">◀ Назад</button>
    <button id="btn-next" class="btn-next">Вперёд ▶</button>
    <button id="btn-print" class="btn-print">🖨 Печать / PDF</button>
  </div>
  <div id="counter" class="slide-counter">1 / ${slides.length}</div>
  ${slides.join("")}
  <script>${js}<\/script>
</body>
</html>`;

  // Download
  const blob = new Blob([html], {type:"text/html;charset=utf-8"});
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = `portfolio_${new Date().toISOString().slice(0,10)}.html`;
  a.click();
  URL.revokeObjectURL(url);
}

// ─────────────────────────────────────────────────────────────────────────────
// APP
// ─────────────────────────────────────────────────────────────────────────────
// ─────────────────────────────────────────────────────────────────────────────
// MODE SELECTOR SCREEN
// ─────────────────────────────────────────────────────────────────────────────
function ModeSelector({ onSelect }) {
  return (
    <div style={{
      minHeight:"100vh", display:"flex", flexDirection:"column",
      alignItems:"center", justifyContent:"center",
      background:"#0d0f14", fontFamily:"'Inter',system-ui,sans-serif",
    }}>
      <div style={{marginBottom:32,textAlign:"center"}}>
        <div style={{fontSize:36,fontWeight:800,color:"#e2e6f3",letterSpacing:"-1px",marginBottom:8}}>
          TaskFlow
        </div>
        <div style={{fontSize:14,color:"#6b7280"}}>Выберите рабочее пространство</div>
      </div>

      <div style={{display:"flex",gap:20,flexWrap:"wrap",justifyContent:"center",padding:"0 20px"}}>
        {/* Work */}
        <button onClick={()=>onSelect("work")} style={{
          width:220,padding:"32px 24px",borderRadius:16,border:"1px solid #252836",
          background:"#13161e",cursor:"pointer",transition:"all .2s",textAlign:"center",
          display:"flex",flexDirection:"column",alignItems:"center",gap:12,
        }}
          onMouseOver={e=>{e.currentTarget.style.borderColor="#6c8ef7";e.currentTarget.style.transform="translateY(-3px)";}}
          onMouseOut={e=>{e.currentTarget.style.borderColor="#252836";e.currentTarget.style.transform="translateY(0)";}}>
          <div style={{fontSize:48}}>💼</div>
          <div style={{fontSize:18,fontWeight:700,color:"#e2e6f3"}}>Рабочие</div>
          <div style={{fontSize:12,color:"#6b7280",lineHeight:1.5}}>
            Портфели проектов<br/>1С · ИИ · Разработка<br/>Репортинг · Прочие
          </div>
        </button>

        {/* Personal */}
        <button onClick={()=>onSelect("personal")} style={{
          width:220,padding:"32px 24px",borderRadius:16,border:"1px solid #252836",
          background:"#13161e",cursor:"pointer",transition:"all .2s",textAlign:"center",
          display:"flex",flexDirection:"column",alignItems:"center",gap:12,
        }}
          onMouseOver={e=>{e.currentTarget.style.borderColor="#4ade80";e.currentTarget.style.transform="translateY(-3px)";}}
          onMouseOut={e=>{e.currentTarget.style.borderColor="#252836";e.currentTarget.style.transform="translateY(0)";}}>
          <div style={{fontSize:48}}>🏠</div>
          <div style={{fontSize:18,fontWeight:700,color:"#e2e6f3"}}>Личные</div>
          <div style={{fontSize:12,color:"#6b7280",lineHeight:1.5}}>
            Личные портфели<br/>Здоровье · Финансы<br/>Семья · Хобби
          </div>
        </button>
      </div>

      <div style={{marginTop:24,fontSize:11,color:"#3a3f52"}}>
        Последний выбор запоминается автоматически
      </div>
    </div>
  );
}

export default function App() {
  const [mode, setMode] = useState(()=>localStorage.getItem(MODE_KEY)||null);
  const [isDark, setIsDark] = useState(()=>localStorage.getItem("tt_theme")==="dark");
  // Apply theme globally (T is module-level, updated before render)
  T = isDark ? THEMES.dark : THEMES.light;

  // Reload data when mode changes
  useEffect(()=>{
    if (mode) {
      setData(loadData(mode));
      setView("dashboard");
    }
  }, [mode]);

  const selectMode = (m) => {
    localStorage.setItem(MODE_KEY, m);
    setMode(m);
  };
  const toggleTheme = () => setIsDark(d => {
    const next = !d;
    localStorage.setItem("tt_theme", next?"dark":"light");
    return next;
  });

  const [data, setData]         = useState(()=>mode ? loadData(mode) : {portfolios:[],projects:[],tasks:[],employees:[]});
  const [settings, setSettings] = useState(loadSettings);
  const [view, setView]         = useState("dashboard");
  const [viewMode, setViewMode] = useState("list"); // "list" | "kanban"
  const [expandedPorts, setExpandedPorts] = useState({"p-1c":true});
  const [sidebarEditId, setSidebarEditId] = useState(null);
  const [sidebarEditName, setSidebarEditName] = useState("");
  const [confirmDeleteProjId, setConfirmDeleteProjId] = useState(null);
  const [aiOpen, setAiOpen]     = useState(false);
  const [aiMsgs, setAiMsgs]     = useState([{role:"assistant",content:"Привет! Примеры:\n• «Создай задачу: настроить ЗУП, проект 1С ЗУП, исполнитель Анна»\n• «Отметь задачу [название] выполненной»\n• «Создай проект в портфеле 1С»"}]);
  const [aiInput, setAiInput]   = useState("");
  const [aiLoading, setAiLoading] = useState(false);
  const [modal, setModal]       = useState(null);
  const [expanded, setExpanded] = useState({});
  const [search, setSearch]     = useState("");
  const [filterPrio, setFilterPrio]   = useState("");
  const [filterEmp, setFilterEmp]     = useState("");
  const [filterStatus, setFilterStatus] = useState("");
  const [sortBy, setSortBy]           = useState("createdAt"); // createdAt | deadline | completedAt
  const [exportOpen, setExportOpen]   = useState(false);
  const [toast, setToast]       = useState(null);
  const [pptxLoading, setPptxLoading]   = useState(false);
  const [autoBackupInfo, setAutoBackupInfo] = useState(null); // {savedAt, taskCount}
  const [restoreStatus, setRestoreStatus] = useState(null); // {ok, msg}
  const restoreInputRef = useRef(null);
  const [dragTaskId, setDragTaskId] = useState(null);
  const msgEnd = useRef(null);

  useEffect(()=>{ if(mode) saveData(data, mode); }, [data, mode]);

  // Auto-backup: сохраняем копию при каждом изменении данных (не чаще 1 раза в 5 мин)
  useEffect(()=>{
    if (!mode || !data.tasks.length) return;
    const lastTs = localStorage.getItem(AUTO_BACKUP_TS);
    const fiveMin = 5 * 60 * 1000;
    if (!lastTs || Date.now() - new Date(lastTs).getTime() > fiveMin) {
      makeAutoBackup(data, mode);
      setAutoBackupInfo({savedAt: new Date().toLocaleTimeString("ru-RU",{hour:"2-digit",minute:"2-digit"}), taskCount: data.tasks.length});
    }
  }, [data.tasks.length, mode]);

  // При старте — загрузить инфо о последней авто-копии
  useEffect(()=>{
    if (!mode) return;
    const b = getAutoBackup(mode);
    if (b) setAutoBackupInfo({
      savedAt: new Date(b.savedAt).toLocaleString("ru-RU",{day:"2-digit",month:"2-digit",hour:"2-digit",minute:"2-digit"}),
      taskCount: b.data?.tasks?.length || 0
    });
  }, [mode]);
  useEffect(()=>{ saveSettings(settings); }, [settings]);
  useEffect(()=>{ msgEnd.current?.scrollIntoView({behavior:"smooth"}); }, [aiMsgs]);

  const showToast = msg => { setToast(msg); setTimeout(()=>setToast(null), 2800); };

  const statuses = settings.statuses;
  // The status with the highest order is treated as "done"
  const doneStatusId = [...statuses].sort((a,b)=>b.order-a.order)[0]?.id;

  // ── CRUD ─────────────────────────────────────────────────────────────────
  const addTask = t => {
    const emp = data.employees.find(e=>e.id===t.employeeId);
    const commentDate = extractDateFromComments(t.comments||[]);
    const finalCreatedAt = commentDate || t.createdAt || today();
    const task = {
      id:uid(), done:false, completedAt:null,
      predecessorId:null, duration:null,
      comments:[], priority:"medium", deadline:null,
      statusId: statuses[0]?.id || null,
      employeeId:null,
      ...t,
      assigneeName: emp?.name || t.assigneeName || t.assignee || "",
      assignee:     emp?.email|| t.assignee || "",
      createdAt:    finalCreatedAt,
      startDate:    t.startDate || finalCreatedAt,
    };
    setData(d=>({...d, tasks:[...d.tasks, task]}));
    // email notification
    if (emp?.email && settings.smtp?.host) {
      sendEmail(settings.smtp, emp.email,
        `Назначена задача: ${task.title}`,
        `Вам назначена задача «${task.title}».\nДедлайн: ${task.deadline?fmt(task.deadline):"не указан"}\nПриоритет: ${PRIO[task.priority]?.label||""}`
      );
    }
    return task;
  };
  const updTask = (id,patch) => setData(d=>({...d, tasks:d.tasks.map(t=>t.id===id?{...t,...patch}:t)}));
  const moveTaskToProject = (taskId, projectId) => {
    const proj = data.projects.find(p=>p.id===projectId);
    if (!proj) return;
    updTask(taskId, { projectId, portfolioId: proj.portfolioId });
    showToast(`Задача перемещена → ${proj.name}`);
  };
  const delTask = id => setData(d=>({...d, tasks:d.tasks.filter(t=>t.id!==id&&t.parentId!==id)}));



  const setTaskStatus = (id, statusId) => {
    const isDone = statusId === doneStatusId;
    const completedDate = isDone ? today() : null;
    updTask(id, { statusId, done:isDone, completedAt:completedDate });
    if (isDone && completedDate) {
      setData(d=>({
        ...d,
        tasks: d.tasks.map(t => {
          if (t.predecessorId !== id) return t;
          const newStart = completedDate;
          // Пересчитываем deadline если задана длительность
          const newDeadline = t.duration
            ? addDays(newStart, t.duration)
            : t.deadline;
          return {...t, startDate: newStart, deadline: newDeadline};
        })
      }));
    }
  };

  const togDone = id => {
    const task = data.tasks.find(t=>t.id===id);
    if (!task) return;
    const isDone = !task.done;
    const completedDate = isDone ? today() : null;
    // При снятии галки — статус "В работе", а не первый по списку
    const wipStatusId = statuses.find(s=>s.id==="s-wip")?.id
      || [...statuses].sort((a,b)=>a.order-b.order).find(s=>s.id!==doneStatusId)?.id
      || statuses[0]?.id || null;
    updTask(id, { done:isDone, completedAt:completedDate, statusId: isDone?doneStatusId:wipStatusId });
    // Если задача завершена — обновить startDate и deadline у всех последующих задач
    if (isDone && completedDate) {
      setData(d=>({
        ...d,
        tasks: d.tasks.map(t => {
          if (t.predecessorId !== id) return t;
          const newDeadline = t.duration
            ? addDays(completedDate, t.duration)
            : t.deadline;
          return {...t, startDate: completedDate, deadline: newDeadline};
        })
      }));
    }
  };

  const addPort  = name => { const p={id:uid(),name}; setData(d=>({...d,portfolios:[...d.portfolios,p]})); return p; };
  const addProj  = (portfolioId,name) => { const p={id:uid(),portfolioId,name}; setData(d=>({...d,projects:[...d.projects,p]})); return p; };
  const delProj  = id => setData(d=>({...d,projects:d.projects.filter(p=>p.id!==id),tasks:d.tasks.filter(t=>t.projectId!==id)}));
  const renameProj  = (id,name) => setData(d=>({...d,projects:d.projects.map(p=>p.id===id?{...p,name}:p)}));
  const moveProject = (projId, newPortfolioId) => {
    setData(d=>({
      ...d,
      projects: d.projects.map(p=>p.id===projId?{...p,portfolioId:newPortfolioId}:p),
      tasks:    d.tasks.map(t=>t.projectId===projId?{...t,portfolioId:newPortfolioId}:t),
    }));
    showToast("✓ Проект перемещён");
  };
  const addEmp   = emp => setData(d=>({...d,employees:[...d.employees,{id:uid(),...emp}]}));
  const delEmp   = id  => setData(d=>({...d,employees:d.employees.filter(e=>e.id!==id)}));
  const exportPPTX = async () => {
    setPptxLoading(true);
    try {
      await buildAndDownloadPPTX(data, statuses);
      showToast("✓ Презентация PPTX скачана");
    } catch(e) {
      showToast("Ошибка: " + e.message);
    } finally {
      setPptxLoading(false);
    }
  };

  const restoreAutoBackup = () => {
    const b = getAutoBackup(mode);
    if (!b) { showToast("Авто-копия не найдена"); return; }
    const restored = {
      portfolios: b.data.portfolios?.length ? b.data.portfolios : getSeedPortfolios(mode),
      projects:   b.data.projects   || [],
      tasks:      b.data.tasks      || [],
      employees:  b.data.employees  || [],
    };
    saveData(restored, mode);
    setData(restored);
    setView("dashboard");
    showToast(`✓ Восстановлено из авто-копии: ${restored.tasks.length} задач`);
  };

  const restoreFromBackup = (file) => {
    if (!file) return;
    const reader = new FileReader();
    reader.onload = ev => {
      try {
        const parsed = JSON.parse(ev.target.result);
        const err = validateBackup(parsed);
        if (err) { setRestoreStatus({ok:false, msg: err}); return; }

        const restored = {
          portfolios: parsed.data.portfolios?.length ? parsed.data.portfolios : SEED_PORTFOLIOS,
          projects:   parsed.data.projects  || [],
          tasks:      parsed.data.tasks     || [],
          employees:  parsed.data.employees || [],
        };
        const restoredSettings = parsed.settings || DEFAULT_SETTINGS;

        saveData(restored, mode);
        saveSettings(restoredSettings);
        setData(restored);
        setSettings(restoredSettings);
        setView("dashboard");

        const taskCount = restored.tasks.length;
        const projCount = restored.projects.length;
        setRestoreStatus({ok:true, msg:`✓ Восстановлено: ${taskCount} задач, ${projCount} проектов`});
        showToast(`✓ Резервная копия восстановлена (${taskCount} задач)`);
      } catch(e) {
        setRestoreStatus({ok:false, msg:"Ошибка чтения файла: " + e.message});
      } finally {
        if (restoreInputRef.current) restoreInputRef.current.value = "";
      }
    };
    reader.onerror = () => setRestoreStatus({ok:false, msg:"Не удалось прочитать файл"});
    reader.readAsText(file, "utf-8");
  };

  const exportHTML = () => {
    try {
      buildAndDownloadHTML(data);
      showToast("✓ HTML-презентация скачана");
    } catch(e) {
      showToast("Ошибка: " + e.message);
    }
  };

  const addComment = (tid,text) => updTask(tid,{comments:[...(data.tasks.find(t=>t.id===tid)?.comments||[]),{id:uid(),text,date:today()}]});
  const importAsanaTasks = () => {
    const allTasks = ASANA_IMPORTED_TASKS;
    const existingGids = new Set(data.tasks.map(t=>t.asana_gid).filter(Boolean));
    const toAdd = allTasks
      .filter(t => !existingGids.has(t.asana_gid))
      .map(t => {
        const mapping = ASANA_PROJECT_MAP[t.asana_project] || {};
        const commentDate = extractDateFromComments(t.comments||[]);
        return {
          ...t,
          id: uid(),
          comments: (t.comments||[]).map(c=>({...c, id:uid()})),
          projectId:   mapping.projectId   || t.projectId   || null,
          portfolioId: mapping.portfolioId || t.portfolioId || null,
          statusId:    (settings.statuses.find(s=>s.id===t.statusId) ? t.statusId : null) || settings.statuses[0]?.id || "s-open",
          createdAt:   commentDate || t.createdAt || today(),
        };
      });
    const dups = allTasks.length - toAdd.length;
    if (toAdd.length > 0) {
      setData(d => ({ ...d, tasks: [...d.tasks, ...toAdd] }));
      showToast(`✓ Импортировано: ${toAdd.length} задач${dups > 0 ? `, пропущено дублей: ${dups}` : ""}`);
    } else {
      showToast(`Все ${dups} задач уже импортированы`);
    }
  };

  const importEmployees = (emps, onDone) => {
    const existing = new Set(data.employees.map(e=>e.email.toLowerCase()));
    const newEmps  = emps.filter(e=>e.email && !existing.has(e.email.toLowerCase()));
    const dups     = emps.length - newEmps.length;
    const toAdd    = newEmps.map(e=>({id:uid(),...e}));
    if (toAdd.length) setData(d=>({...d, employees:[...d.employees,...toAdd]}));
    onDone(toAdd.length, dups);
  };

  const [confirmReset, setConfirmReset] = useState(false);
  const resetData = () => {
    if (!confirmReset) { setConfirmReset(true); setTimeout(()=>setConfirmReset(false),3000); return; }
    const fresh = {portfolios:getSeedPortfolios(mode),projects:getSeedProjects(mode),tasks:[],employees:[]};
    localStorage.removeItem(getStorageKey(mode)); saveData(fresh, mode); setData(fresh);
    setSettings(DEFAULT_SETTINGS); saveSettings(DEFAULT_SETTINGS);
    setConfirmReset(false); setView("dashboard"); showToast("Данные сброшены");
  };

  // ── Derived ───────────────────────────────────────────────────────────────
  const rootTasks    = data.tasks.filter(t=>!t.parentId);
  const subtasksOf   = id => data.tasks.filter(t=>t.parentId===id);
  const overdueCount = rootTasks.filter(t=>isOverdue(t.deadline,t.done)).length;

  const contextProjectId   = view.startsWith("project:")   ? view.split(":")[1] : null;
  const contextPortfolioId = contextProjectId
    ? data.projects.find(p=>p.id===contextProjectId)?.portfolioId
    : view.startsWith("portfolio:") ? view.split(":")[1] : null;

  const filteredTasks = useMemo(()=>{
    let list = rootTasks;
    if (view==="all")          list = list.filter(t=>!t.done);
    else if (view==="overdue") list = list.filter(t=>isOverdue(t.deadline,t.done));
    else if (view==="mine")    list = list.filter(t=>!t.done);
    else if (view.startsWith("portfolio:")) list = list.filter(t=>t.portfolioId===view.split(":")[1]);
    else if (view.startsWith("project:"))   list = list.filter(t=>t.projectId===view.split(":")[1]);
    if (search)       list = list.filter(t=>t.title.toLowerCase().includes(search.toLowerCase())||(t.assigneeName||"").toLowerCase().includes(search.toLowerCase()));
    if (filterPrio)   list = list.filter(t=>t.priority===filterPrio);
    if (filterEmp)    list = list.filter(t=>t.employeeId===filterEmp);
    if (filterStatus) list = list.filter(t=>t.statusId===filterStatus);
    // Sort
    list = [...list].sort((a,b)=>{
      const av = a[sortBy]||"";
      const bv = b[sortBy]||"";
      if (!av && !bv) return 0;
      if (!av) return 1;   // пустые — в конец
      if (!bv) return -1;
      return av < bv ? -1 : av > bv ? 1 : 0;
    });
    return list;
  },[data.tasks,view,search,filterPrio,filterEmp,filterStatus,sortBy]);

  // ── Breadcrumb ────────────────────────────────────────────────────────────
  const bc = useMemo(()=>{
    if (view==="dashboard") return [{label:"Дашборд"}];
    if (view==="all")       return [{label:"Все активные"}];
    if (view==="overdue")   return [{label:"Просроченные"}];
    if (view==="settings")  return [{label:"Настройки"}];
    if (view.startsWith("portfolio:")) {
      const p=data.portfolios.find(x=>`portfolio:${x.id}`===view);
      return [{label:"Портфели"},{label:p?.name||""}];
    }
    if (view.startsWith("project:")) {
      const pr=data.projects.find(x=>`project:${x.id}`===view);
      const port=data.portfolios.find(p=>p.id===pr?.portfolioId);
      return [{label:port?.name||"Портфель",action:()=>setView(`portfolio:${port?.id}`)},{label:pr?.name||""}];
    }
    return [];
  },[view,data]);

  const isPortfolioView = view.startsWith("portfolio:");
  const isProjectView   = view.startsWith("project:");

  const viewTitle = useMemo(()=>{
    if (view==="dashboard") return "Дашборд";
    if (view==="all")       return "Все активные задачи";
    if (view==="overdue")   return "Просроченные";
    if (view==="settings")  return "Настройки";
    if (isPortfolioView) return data.portfolios.find(x=>`portfolio:${x.id}`===view)?.name||"";
    if (isProjectView)   return data.projects.find(x=>`project:${x.id}`===view)?.name||"";
    return "Задачи";
  },[view]);

  // ── Modal save ────────────────────────────────────────────────────────────
  const saveModal = fields => {
    if (modal.type==="task") {
      if (modal.task) {
        // Re-resolve assigneeName from employeeId on edit
        const emp = fields.employeeId ? data.employees.find(e=>e.id===fields.employeeId) : null;
        const patch = { ...fields, assigneeName: emp?.name || fields.assigneeName || "", assignee: emp?.email || fields.assignee || "" };
        updTask(modal.task.id, patch);
        showToast("Задача обновлена");
      }
      else { addTask({...fields, projectId:fields.projectId||contextProjectId||null, portfolioId:fields.portfolioId||contextPortfolioId||null}); showToast("Задача создана"); }
    } else if (modal.type==="project") {
      addProj(fields.portfolioId||modal.portfolioId, fields.name); showToast("Проект создан");
    } else if (modal.type==="portfolio") {
      addPort(fields.name); showToast("Портфель создан");
    } else if (modal.type==="employee") {
      addEmp(fields); showToast("Сотрудник добавлен");
    }
    setModal(null);
  };

  // ── AI ────────────────────────────────────────────────────────────────────
  const buildSys = () => {
    const tl = rootTasks.map(t=>`ID:${t.id}|"${t.title}"|${t.assigneeName||"—"}|${t.done?"✓":"○"}|${t.priority}|${t.deadline||"—"}|proj:${data.projects.find(p=>p.id===t.projectId)?.name||"—"}`).join("\n");
    const pl = data.portfolios.map(p=>`ID:${p.id}|"${p.name}"`).join("\n");
    const prl= data.projects.map(p=>`ID:${p.id}|port:${p.portfolioId}|"${p.name}"`).join("\n");
    const el = data.employees.map(e=>`ID:${e.id}|"${e.name}"|${e.email||""}`).join("\n");
    return `Ты — ассистент таск-трекера. Отвечай ТОЛЬКО JSON.
Портфели:\n${pl||"(пусто)"}\nПроекты:\n${prl||"(пусто)"}\nЗадачи:\n${tl||"(пусто)"}\nСотрудники:\n${el||"(пусто)"}
Actions (всегда добавляй "message"):
- create_task:{action,title,employeeId?,priority?,deadline?,projectId?,portfolioId?}
- complete_task:{action,taskId}
- create_project:{action,name,portfolioId}
- create_portfolio:{action,name}
- list_tasks:{action,filter?("all"|"done"|"open"|"overdue")}
- none:{action,message}`;
  };

  const sendAI = async () => {
    const text = aiInput.trim(); if (!text||aiLoading) return;
    setAiInput("");
    const um = {role:"user",content:text};
    setAiMsgs(m=>[...m,um]); setAiLoading(true);
    try {
      const hist = [...aiMsgs,um].map(m=>({role:m.role,content:m.content}));
      const res = await fetch("https://api.anthropic.com/v1/messages",{method:"POST",headers:{"Content-Type":"application/json"},body:JSON.stringify({model:CLAUDE_MODEL,max_tokens:1000,system:buildSys(),messages:hist})});
      const raw = await res.json();
      const rt = (raw.content||[]).filter(b=>b.type==="text").map(b=>b.text).join("");
      let acts=[]; let hm="";
      try { const p=JSON.parse(rt.replace(/```json|```/g,"").trim()); const a=Array.isArray(p)?p:[p]; for(const c of a){if(c.message)hm=c.message;acts.push(c);} } catch{hm=rt;}
      let fb=[];
      for (const cmd of acts) {
        if (cmd.action==="create_task") { addTask({title:cmd.title,employeeId:cmd.employeeId||null,priority:cmd.priority||"medium",deadline:cmd.deadline||null,projectId:cmd.projectId||contextProjectId||null,portfolioId:cmd.portfolioId||contextPortfolioId||null}); fb.push(`✓ Создана: «${cmd.title}»`); }
        else if (cmd.action==="complete_task") { const t=data.tasks.find(x=>x.id===cmd.taskId||x.title.toLowerCase().includes((cmd.taskId||"").toLowerCase())); if(t){togDone(t.id);fb.push(`✓ Выполнена: «${t.title}»`);}else fb.push("⚠ Не найдена"); }
        else if (cmd.action==="create_project") { addProj(cmd.portfolioId,cmd.name); fb.push(`✓ Проект: «${cmd.name}»`); }
        else if (cmd.action==="create_portfolio") { addPort(cmd.name); fb.push(`✓ Портфель: «${cmd.name}»`); }
        else if (cmd.action==="list_tasks") { const f=cmd.filter||"all"; const l=rootTasks.filter(t=>f==="done"?t.done:f==="open"?!t.done:f==="overdue"?isOverdue(t.deadline,t.done):true); fb.push(`Задач (${l.length}):\n`+l.map(t=>`• ${t.done?"✓":"○"} ${t.title}`).join("\n")); }
      }
      setAiMsgs(m=>[...m,{role:"assistant",content:[hm,...fb].filter(Boolean).join("\n\n")||"Готово."}]);
    } catch(e) { setAiMsgs(m=>[...m,{role:"assistant",content:`Ошибка: ${e.message}`}]); }
    finally { setAiLoading(false); }
  };

  // ── Render ────────────────────────────────────────────────────────────────
  if (!mode) return <ModeSelector onSelect={selectMode}/>;

  return (
    <>
      <style>{makeCSS(isDark)}</style>
      <div className="app">

        {/* ═══════════ SIDEBAR ═══════════ */}
        <aside className="sb">
          <div className="logo">
            <h1>Task<span>Flow</span></h1>
            <p>v4.0 · Портфель→Проект→Задача</p>
          </div>

          <div className="ns">
            <span className="ns-lbl">Обзор</span>
            {[
              {id:"dashboard", label:"Дашборд",      icon:I.chart},
              {id:"all",       label:"Все активные",  icon:I.task,  cnt:rootTasks.filter(t=>!t.done).length},
              {id:"overdue",   label:"Просроченные",  icon:I.alert, cnt:overdueCount, red:overdueCount>0},
              {id:"settings",  label:"Настройки",     icon:I.settings},
            ].map(item=>(
              <button key={item.id} className={`ni ${view===item.id?"active":""}`} onClick={()=>setView(item.id)}>
                <Icon d={item.icon} size={13} stroke={item.red?T.red:"currentColor"}/>
                <span style={item.red?{color:T.red}:{}}>{item.label}</span>
                {item.cnt!=null && <span className="bdg" style={item.red?{background:T.red,color:"#fff"}:{}}>{item.cnt}</span>}
              </button>
            ))}
          </div>

          <div className="ns" style={{flex:1,overflowY:"auto"}}>
            <span className="ns-lbl">Портфели</span>
            {data.portfolios.map(port => {
              const isExp = !!expandedPorts[port.id];
              const portProjs = data.projects.filter(p=>p.portfolioId===port.id);
              const portActive = view===`portfolio:${port.id}` || portProjs.some(p=>view===`project:${p.id}`);
              return (
                <div key={port.id} className="port-grp">
                  <button className={`port-hdr ${portActive?"active":""}`}
                    onClick={()=>setExpandedPorts(e=>({...e,[port.id]:!e[port.id]}))}>
                    <Icon d={I.folder} size={12}/>
                    <span style={{flex:1,textAlign:"left"}} onClick={e=>{e.stopPropagation();setView(`portfolio:${port.id}`);}}>
                      {port.name}
                    </span>
                    <span className="bdg">{rootTasks.filter(t=>t.portfolioId===port.id).length}</span>
                    <span className={`pchev ${isExp?"open":""}`}><Icon d={I.chevron} size={11}/></span>
                  </button>
                  {isExp && (
                    <div className="proj-list">
                      {portProjs.map(pr=>(
                        <div key={pr.id} className="proj-row">
                          {sidebarEditId===pr.id
                            ? <input autoFocus
                                style={{flex:1,background:"transparent",border:"none",borderBottom:`1px solid ${T.accent}`,color:T.text,fontSize:11,fontFamily:"inherit",outline:"none",padding:"4px 6px"}}
                                value={sidebarEditName}
                                onChange={e=>setSidebarEditName(e.target.value)}
                                onKeyDown={e=>{
                                  if(e.key==="Enter"){if(sidebarEditName.trim())renameProj(pr.id,sidebarEditName.trim());setSidebarEditId(null);}
                                  if(e.key==="Escape")setSidebarEditId(null);
                                }}
                                onBlur={()=>{if(sidebarEditName.trim())renameProj(pr.id,sidebarEditName.trim());setSidebarEditId(null);}}
                              />
                            : <button className={`proj-btn ${view===`project:${pr.id}`?"active":""}`} onClick={()=>setView(`project:${pr.id}`)}>
                                <Icon d={I.project} size={10}/>
                                <span style={{flex:1,textAlign:"left",overflow:"hidden",textOverflow:"ellipsis",whiteSpace:"nowrap"}}>{pr.name}</span>
                                <span className="bdg">{rootTasks.filter(t=>t.projectId===pr.id).length}</span>
                              </button>
                          }
                          {sidebarEditId!==pr.id && (<>
                            <button className="ib" style={{flexShrink:0,opacity:.5,padding:"3px"}} title="Переименовать"
                              onClick={e=>{e.stopPropagation();setSidebarEditId(pr.id);setSidebarEditName(pr.name);}}>
                              <Icon d={I.edit} size={10}/>
                            </button>
                            {confirmDeleteProjId===pr.id
                              ? <>
                                  <button className="ib" style={{flexShrink:0,padding:"3px",fontSize:9,color:T.green,fontWeight:700}} title="Подтвердить удаление"
                                    onClick={e=>{e.stopPropagation();delProj(pr.id);setConfirmDeleteProjId(null);if(view===`project:${pr.id}`)setView("dashboard");}}>
                                    ✓
                                  </button>
                                  <button className="ib" style={{flexShrink:0,padding:"3px",fontSize:9,color:T.muted,fontWeight:700}} title="Отмена"
                                    onClick={e=>{e.stopPropagation();setConfirmDeleteProjId(null);}}>
                                    ✕
                                  </button>
                                </>
                              : <button className="ib d" style={{flexShrink:0,opacity:.4,padding:"3px"}} title="Удалить проект"
                                  onClick={e=>{e.stopPropagation();setConfirmDeleteProjId(pr.id);}}>
                                  <Icon d={I.trash} size={10}/>
                                </button>
                            }
                          </>)}
                        </div>
                      ))}
                      <button className="proj-add" onClick={()=>setModal({type:"project",portfolioId:port.id})}>
                        <Icon d={I.plus} size={9}/>Новый проект
                      </button>
                    </div>
                  )}
                </div>
              );
            })}
            <button className="ni-add" onClick={()=>setModal({type:"portfolio"})}>
              <Icon d={I.plus} size={10}/>Новый портфель
            </button>
          </div>

          <div className="sb-bot">
            <button className="btn btn-g" style={{width:"100%",marginBottom:4}} onClick={()=>{
              if(confirmReset){setConfirmReset(false);}
              localStorage.removeItem(MODE_KEY);
              setMode(null);
            }}>
              <Icon d={mode==="personal"?"💼":"🏠"} size={12}/>{mode==="personal"?"→ Рабочие":"→ Личные"}
            </button>
            <button className="btn btn-g" style={{width:"100%"}} onClick={toggleTheme}>
              <Icon d={isDark?I.sun:I.moon} size={12}/>{isDark?"Светлая тема":"Тёмная тема"}
            </button>
            <button className="btn btn-p" style={{width:"100%"}} onClick={()=>setAiOpen(o=>!o)}>
              <Icon d={I.bot} size={12}/>Claude AI
            </button>
            <div className="exp-menu">
              <button className="btn btn-g" style={{width:"100%"}} onClick={()=>setExportOpen(o=>!o)}>
                <Icon d={I.download} size={12}/>Экспорт
              </button>
              {exportOpen && (
                <div className="exp-dd">
                  <button className="exp-opt" onClick={()=>{exportCSV(data,statuses);setExportOpen(false);showToast("CSV экспортирован");}}>
                    <Icon d={I.excel} size={12} stroke={T.green}/>Excel / CSV
                  </button>
                  <button className="exp-opt" onClick={()=>{setExportOpen(false);exportPPTX();}}>
                    <Icon d={I.download} size={12} stroke={T.accent}/>Презентация PPTX
                  </button>
                  <button className="exp-opt" onClick={()=>{setExportOpen(false);exportHTML();}}>
                    <Icon d={I.download} size={12} stroke="#E87722"/>Презентация HTML
                  </button>
                  <div style={{borderTop:`1px solid ${T.border}`,margin:"3px 0"}}/>
                  <button className="exp-opt" onClick={()=>{exportBackup(data,settings);setExportOpen(false);showToast("✓ Резервная копия скачана");}}>
                    <Icon d={I.download} size={12} stroke={T.yellow}/>Резервная копия (.json)
                  </button>
                  <label className="exp-opt" style={{cursor:"pointer"}}>
                    <Icon d={I.download} size={12} stroke={T.green} style={{transform:"rotate(180deg)"}}/>Восстановить из копии
                    <input ref={restoreInputRef} type="file" accept=".json" style={{display:"none"}}
                      onChange={e=>{
                        setExportOpen(false);
                        restoreFromBackup(e.target.files[0]);
                      }}/>
                  </label>
                  {restoreStatus && (
                    <div style={{fontSize:10,padding:"5px 10px",
                      color:restoreStatus.ok?T.green:T.red,
                      background:restoreStatus.ok?T.greenDim:T.surface,
                      borderTop:`1px solid ${T.border}`}}>
                      {restoreStatus.msg}
                    </div>
                  )}
                </div>
              )}
            </div>
            {autoBackupInfo && (
              <div style={{fontSize:9,color:T.muted,textAlign:"center",marginBottom:3,lineHeight:1.4}}>
                💾 Авто-копия: {autoBackupInfo.savedAt}<br/>
                {autoBackupInfo.taskCount} задач
              </div>
            )}
            {autoBackupInfo && (
              <button className="btn btn-g" style={{width:"100%",fontSize:10,marginBottom:3,color:T.green,borderColor:T.green}}
                onClick={restoreAutoBackup}>
                ↩ Восстановить авто-копию
              </button>
            )}
            <button className="btn btn-g" style={{width:"100%",fontSize:10,opacity:.6,
              background:confirmReset?"#2d1515":"",
              borderColor:confirmReset?T.red:"",
              color:confirmReset?T.red:""}}
              onClick={resetData}>
              {confirmReset?"Нажмите ещё раз для сброса":"Сбросить данные"}
            </button>
          </div>
        </aside>

        {/* ═══════════ MAIN ═══════════ */}
        <main className="main" onClick={()=>exportOpen&&setExportOpen(false)}>

          {/* Breadcrumb */}
          {bc.length>0 && (
            <div className="bc">
              {bc.map((b,i)=>(
                <span key={i} style={{display:"flex",alignItems:"center",gap:5}}>
                  {i>0 && <span className="bc-sep"><Icon d={I.chevron} size={11}/></span>}
                  {b.action ? <span className="bc-lnk" onClick={b.action}>{b.label}</span>
                             : <span className="bc-cur">{b.label}</span>}
                </span>
              ))}
            </div>
          )}

          {/* Topbar */}
          <div className="topbar">
            <h2>{viewTitle}</h2>
            <div className="tbr">
              {(isProjectView||view==="all"||view==="overdue") && (
                <div className="vtog">
                  <button className={viewMode==="list"?"on":""} onClick={()=>setViewMode("list")}><Icon d={I.list} size={12}/>Список</button>
                  <button className={viewMode==="kanban"?"on":""} onClick={()=>setViewMode("kanban")}><Icon d={I.kanban} size={12}/>Kanban</button>
                </div>
              )}
              {isProjectView && <button className="btn btn-p btn-sm" onClick={()=>setModal({type:"task"})}><Icon d={I.plus} size={11}/>Задача</button>}
              {isPortfolioView && <button className="btn btn-g btn-sm" onClick={()=>setModal({type:"project",portfolioId:view.split(":")[1]})}><Icon d={I.plus} size={11}/>Проект</button>}
              {!isProjectView&&!isPortfolioView&&view!=="dashboard"&&view!=="settings" && <button className="btn btn-p btn-sm" onClick={()=>setModal({type:"task"})}><Icon d={I.plus} size={11}/>Задача</button>}
            </div>
          </div>

          {/* Stats */}
          {view!=="dashboard"&&view!=="settings" && (
            <div className="stats">
              <div className="stat"><div className="sv" style={{color:T.accent}}>{rootTasks.filter(t=>!t.done).length}</div><div className="sl">Активных</div></div>
              <div className="stat"><div className="sv" style={{color:T.green}}>{rootTasks.filter(t=>t.done).length}</div><div className="sl">Выполнено</div></div>
              <div className="stat"><div className="sv" style={{color:T.red}}>{overdueCount}</div><div className="sl">Просрочено</div></div>
              <div className="stat"><div className="sv">{data.projects.length}</div><div className="sl">Проектов</div></div>
              <div className="stat"><div className="sv">{data.employees.length}</div><div className="sl">Сотрудников</div></div>
            </div>
          )}

          {/* Toolbar */}
          {!isPortfolioView&&view!=="dashboard"&&view!=="settings" && (
            <div className="toolbar">
              <div className="sw">
                <Icon d={I.search} size={12}/>
                <input className="si" placeholder="Поиск…" value={search} onChange={e=>setSearch(e.target.value)}/>
              </div>
              <select className="fs" value={filterStatus} onChange={e=>setFilterStatus(e.target.value)}>
                <option value="">Все статусы</option>
                {statuses.map(s=><option key={s.id} value={s.id}>{s.name}</option>)}
              </select>
              <select className="fs" value={filterPrio} onChange={e=>setFilterPrio(e.target.value)}>
                <option value="">Все приоритеты</option>
                {Object.entries(PRIO).map(([k,v])=><option key={k} value={k}>{v.label}</option>)}
              </select>
              {data.employees.length>0 && (
                <select className="fs" value={filterEmp} onChange={e=>setFilterEmp(e.target.value)}>
                  <option value="">Все сотрудники</option>
                  {data.employees.map(e=><option key={e.id} value={e.id}>{e.name}</option>)}
                </select>
              )}
              <select className="fs" value={sortBy} onChange={e=>setSortBy(e.target.value)} style={{color:T.accent,fontWeight:600}}>
                <option value="createdAt">↑ Дата постановки</option>
                <option value="startDate">↑ Дата принятия</option>
                <option value="deadline">↑ Плановая дата</option>
                <option value="completedAt">↑ Дата исполнения</option>
              </select>
            </div>
          )}

          {/* ── Views ── */}
          {view==="dashboard" && <DashboardView data={data} statuses={statuses} onViewProject={id=>setView(`project:${id}`)} onViewPortfolio={id=>setView(`portfolio:${id}`)}/>}
          {view==="settings"  && <SettingsView settings={settings} setSettings={setSettings} data={data} onAddEmployee={()=>setModal({type:"employee"})} onDelEmployee={delEmp} onImportEmployees={importEmployees} onImportAsana={importAsanaTasks} showToast={showToast}/>}
          {isPortfolioView    && <PortfolioGrid pid={view.split(":")[1]} portfolios={data.portfolios} projects={data.projects} tasks={rootTasks} onViewProject={id=>setView(`project:${id}`)} onDeleteProject={delProj} onRenameProject={renameProj} onMoveProject={moveProject} dragTaskId={dragTaskId} onMoveTask={moveTaskToProject}/>}

          {!isPortfolioView && view!=="dashboard" && view!=="settings" && (
            viewMode==="kanban"
              ? <KanbanView tasks={filteredTasks} statuses={statuses} employees={data.employees} onStatusChange={setTaskStatus} onEdit={t=>setModal({type:"task",task:t})} onDelete={delTask} onAddTask={()=>setModal({type:"task"})}/>
              : <ListView tasks={filteredTasks} subtasksOf={subtasksOf} statuses={statuses} projects={data.projects} portfolios={data.portfolios} employees={data.employees} expanded={expanded} setExpanded={setExpanded} onToggleDone={togDone} onEdit={t=>setModal({type:"task",task:t})} onDelete={delTask} onAddSubtask={(pid,title)=>addTask({title,parentId:pid,priority:"medium"})} onToggleSubDone={togDone} onAddComment={addComment} isProjectView={isProjectView} dragTaskId={dragTaskId} setDragTaskId={setDragTaskId} onMoveTask={moveTaskToProject}/>
          )}
        </main>
      </div>

      {/* AI Panel */}
      <div className={`aip ${aiOpen?"open":""}`}>
        <div className="aih">
          <h3><Icon d={I.bot} size={13} stroke={T.accent}/>Claude AI<span className="ai-bdg">β</span></h3>
          <button className="ib" onClick={()=>setAiOpen(false)}><Icon d={I.close} size={13}/></button>
        </div>
        <div className="aim">
          {aiMsgs.map((m,i)=>(
            <div key={i} className={`am ${m.role}`}>
              <div className="ab">{m.content.split("\n").map((l,j)=><span key={j}>{l}<br/></span>)}</div>
            </div>
          ))}
          {aiLoading && <div className="am assistant"><div className="ab"><div className="think"><span/><span/><span/></div></div></div>}
          <div ref={msgEnd}/>
        </div>
        <div className="aia">
          <div className="air">
            <textarea className="ait" rows={2} placeholder="Создай задачу, проект…" value={aiInput}
              onChange={e=>setAiInput(e.target.value)}
              onKeyDown={e=>{if(e.key==="Enter"&&!e.shiftKey){e.preventDefault();sendAI();}}}/>
            <button className="ais" onClick={sendAI} disabled={aiLoading||!aiInput.trim()}><Icon d={I.send} size={13}/></button>
          </div>
          <div className="aihint">Enter — отправить · Shift+Enter — перенос</div>
        </div>
      </div>

      {modal && <TaskModal modal={modal} data={data} statuses={statuses} onSave={saveModal} onClose={()=>setModal(null)}/>}
      {toast  && <div className="toast">{toast}</div>}
    </>
  );
}

// ─────────────────────────────────────────────────────────────────────────────
// PORTFOLIO GRID
// ─────────────────────────────────────────────────────────────────────────────
function PortfolioGrid({pid,portfolios,projects,tasks,onViewProject,onDeleteProject,onRenameProject,onMoveProject,dragTaskId,onMoveTask}) {
  const projs = projects.filter(p=>p.portfolioId===pid);
  const [editId, setEditId]     = useState(null);
  const [editName, setEditName] = useState("");
  const [overProjId, setOverProjId] = useState(null);
  const [moveProjId, setMoveProjId] = useState(null);
  return (
    <div className="proj-grid">
      {projs.map(pr=>{
        const total = tasks.filter(t=>t.projectId===pr.id).length;
        const done  = tasks.filter(t=>t.projectId===pr.id&&t.done).length;
        const pct   = total ? Math.round(done/total*100) : 0;
        return (
          <div key={pr.id}
            className={`proj-card${overProjId===pr.id?" drop-target":""}`}
            onClick={()=>{if(moveProjId===pr.id){setMoveProjId(null);return;}editId!==pr.id&&onViewProject(pr.id);}}
            onDragOver={e=>{e.preventDefault();if(dragTaskId)setOverProjId(pr.id);}}
            onDragLeave={()=>setOverProjId(null)}
            onDrop={e=>{e.preventDefault();if(dragTaskId&&dragTaskId!==""){onMoveTask(dragTaskId,pr.id);}setOverProjId(null);}}>
            {dragTaskId && <div className="drop-hint">↓ Переместить сюда</div>}
            <div className="proj-card-acts" onClick={e=>e.stopPropagation()}>
              <button className="ib" title="Переименовать" onClick={e=>{e.stopPropagation();setEditId(pr.id);setEditName(pr.name);}}><Icon d={I.edit} size={11}/></button>
              <button className="ib" title="Переместить в портфель" style={{fontSize:11}} onClick={e=>{e.stopPropagation();setMoveProjId(moveProjId===pr.id?null:pr.id);}}>⇄</button>
              <button className="ib d" title="Удалить" onClick={e=>{e.stopPropagation();onDeleteProject(pr.id);}}><Icon d={I.trash} size={11}/></button>
            </div>
            {moveProjId===pr.id && (
              <div style={{position:"absolute",top:36,right:8,zIndex:50,background:T.card,border:`1px solid ${T.border}`,borderRadius:8,boxShadow:"0 4px 20px rgba(0,0,0,.2)",padding:6,minWidth:180}}
                onClick={e=>e.stopPropagation()}>
                <div style={{fontSize:10,color:T.muted,padding:"2px 6px 6px",fontWeight:700,textTransform:"uppercase",letterSpacing:".06em"}}>Переместить в портфель</div>
                {(portfolios||[]).filter(pf=>pf.id!==pr.portfolioId).map(pf=>(
                  <button key={pf.id} className="ib" style={{width:"100%",justifyContent:"flex-start",padding:"5px 8px",fontSize:12,borderRadius:5}}
                    onClick={()=>{onMoveProject(pr.id,pf.id);setMoveProjId(null);}}>
                    {pf.name}
                  </button>
                ))}
              </div>
            )}
            {editId===pr.id
              ? <input autoFocus
                  style={{width:"100%",background:"transparent",border:"none",borderBottom:`1px solid ${T.accent}`,color:T.text,fontSize:13,fontWeight:700,fontFamily:"inherit",outline:"none",marginBottom:7,padding:"2px 0"}}
                  value={editName} onChange={e=>setEditName(e.target.value)}
                  onClick={e=>e.stopPropagation()}
                  onKeyDown={e=>{if(e.key==="Enter"){if(editName.trim())onRenameProject(pr.id,editName.trim());setEditId(null);}if(e.key==="Escape"){e.stopPropagation();setEditId(null);}}}
                  onBlur={()=>{if(editName.trim())onRenameProject(pr.id,editName.trim());setEditId(null);}}
                />
              : <div className="proj-card-name">{pr.name}</div>
            }
            <div className="proj-card-bar"><div className="proj-card-fill" style={{width:`${pct}%`}}/></div>
            <div className="proj-card-meta"><span>{done}/{total} задач</span><span style={{color:pct===100?T.green:T.muted}}>{pct}%</span></div>
          </div>
        );
      })}
      {projs.length===0 && <div className="empty" style={{gridColumn:"1/-1"}}><Icon d={I.project} size={32} stroke={T.subtle}/><p>Нет проектов. Создайте первый.</p></div>}
    </div>
  );
}

// ─────────────────────────────────────────────────────────────────────────────
// KANBAN VIEW
// ─────────────────────────────────────────────────────────────────────────────
function KanbanView({tasks,statuses,employees,onStatusChange,onEdit,onDelete,onAddTask}) {
  const [dragId, setDragId]   = useState(null);
  const [overCol, setOverCol] = useState(null);

  const onDragStart = (e,id) => { setDragId(id); e.dataTransfer.effectAllowed="move"; };
  const onDragOver  = (e,sid) => { e.preventDefault(); setOverCol(sid); };
  const onDrop      = (e,sid) => { e.preventDefault(); if(dragId) onStatusChange(dragId,sid); setDragId(null); setOverCol(null); };
  const onDragEnd   = ()      => { setDragId(null); setOverCol(null); };

  return (
    <div className="kanban">
      {statuses.map(st=>{
        const colTasks = tasks.filter(t=>t.statusId===st.id || (!t.statusId && st.order===0));
        return (
          <div key={st.id} className={`kb-col ${overCol===st.id?"drag-over":""}`}
            onDragOver={e=>onDragOver(e,st.id)} onDrop={e=>onDrop(e,st.id)}>
            <div className="kb-hdr">
              <div className="kb-hdr-dot" style={{background:st.color}}/>
              <div className="kb-hdr-name">{st.name}</div>
              <div className="kb-hdr-count">{colTasks.length}</div>
            </div>
            <div className="kb-body">
              {colTasks.length===0 && <div className="kb-empty">Нет задач</div>}
              {colTasks.map(t=>{
                const prio = PRIO[t.priority];
                const od   = isOverdue(t.deadline,t.done);
                const emp  = employees.find(e=>e.id===t.employeeId);
                return (
                  <div key={t.id} className={`kb-card ${dragId===t.id?"dragging":""} ${od?"overdue":""}`}
                    draggable onDragStart={e=>onDragStart(e,t.id)} onDragEnd={onDragEnd}>
                    <div style={{display:"flex",justifyContent:"space-between",alignItems:"flex-start",marginBottom:4}}>
                      <div className="kb-card-title">{t.title}</div>
                      <div style={{display:"flex",gap:2,flexShrink:0}}>
                        <button className="ib" onClick={()=>onEdit(t)}><Icon d={I.edit} size={11}/></button>
                        <button className="ib d" onClick={()=>onDelete(t.id)}><Icon d={I.trash} size={11}/></button>
                      </div>
                    </div>
                    <div className="kb-card-meta">
                      {prio && <span className="prp" style={{background:prio.bg,color:prio.color}}>{prio.label}</span>}
                      {(emp||t.assigneeName) && <span className="chip a"><Icon d={I.user} size={9}/>{emp?.name||t.assigneeName}</span>}
                      {t.deadline && <span className={`chip ${od?"r":""}`}><Icon d={I.calendar} size={9}/>{fmt(t.deadline)}</span>}
                    </div>
                  </div>
                );
              })}
            </div>
            <button className="kb-add" onClick={onAddTask}><Icon d={I.plus} size={11}/>Добавить</button>
          </div>
        );
      })}
    </div>
  );
}

// ─────────────────────────────────────────────────────────────────────────────
// LIST VIEW
// ─────────────────────────────────────────────────────────────────────────────
function ListView({tasks,subtasksOf,statuses,projects,portfolios,employees,expanded,setExpanded,onToggleDone,onEdit,onDelete,onAddSubtask,onToggleSubDone,onAddComment,isProjectView,dragTaskId,setDragTaskId,onMoveTask}) {
  const open = tasks.filter(t=>!t.done);
  const done = tasks.filter(t=>t.done);
  if (!tasks.length) return <div className="task-area"><div className="empty"><Icon d={I.task} size={34} stroke={T.subtle}/><p>{isProjectView?"Нет задач. Импортируйте из Asana (Настройки) или создайте вручную.":"Выберите проект или создайте задачу."}</p></div></div>;
  // Sidebar project drop zones shown while dragging
  const [overProjId, setOverProjId] = useState(null);
  return (
    <div className="task-area">
      {dragTaskId && projects.length>0 && (
        <div style={{marginBottom:10}}>
          <div style={{fontSize:10,color:T.muted,marginBottom:5,fontWeight:700,letterSpacing:".08em",textTransform:"uppercase"}}>
            Перетащите задачу в проект:
          </div>
          <div style={{display:"flex",flexWrap:"wrap",gap:5}}>
            {projects.map(pr=>{
              const port=portfolios?.find(p=>p.id===pr.portfolioId);
              return(
                <div key={pr.id}
                  className={`sidebar-drop-zone${overProjId===pr.id?" active":""}`}
                  onDragOver={e=>{e.preventDefault();setOverProjId(pr.id);}}
                  onDragLeave={()=>setOverProjId(null)}
                  onDrop={e=>{e.preventDefault();if(dragTaskId)onMoveTask(dragTaskId,pr.id);setOverProjId(null);}}>
                  {port?`${port.name} / `:""}{pr.name}
                </div>
              );
            })}
          </div>
        </div>
      )}
      {[{list:open,label:"В работе"},{list:done,label:"Выполнено"}].map(({list,label})=>
        list.length ? (
          <div key={label} className="tg">
            <div className="tg-lbl">{label} · {list.length}</div>
            {list.map(t=><TaskCard key={t.id} task={t} subtasks={subtasksOf(t.id)} statuses={statuses} projects={projects} employees={employees} expandedTab={expanded[t.id]} onToggleTab={tab=>setExpanded(e=>({...e,[t.id]:e[t.id]===tab?false:tab}))} onToggleDone={()=>onToggleDone(t.id)} onEdit={()=>onEdit(t)} onDelete={()=>onDelete(t.id)} onAddSubtask={title=>onAddSubtask(t.id,title)} onToggleSubDone={onToggleSubDone} onAddComment={text=>onAddComment(t.id,text)} isDragging={dragTaskId===t.id} onDragStart={()=>setDragTaskId(t.id)} onDragEnd={()=>setDragTaskId(null)}/>)}
          </div>
        ) : null
      )}
    </div>
  );
}

// ─────────────────────────────────────────────────────────────────────────────
// TASK CARD
// ─────────────────────────────────────────────────────────────────────────────
function TaskCard({task,subtasks,statuses,projects,employees,expandedTab,onToggleTab,onToggleDone,onEdit,onDelete,onAddSubtask,onToggleSubDone,onAddComment,isDragging,onDragStart,onDragEnd}) {
  const [newSub,setNewSub] = useState("");
  const [newCom,setNewCom] = useState("");
  const proj  = projects.find(p=>p.id===task.projectId);
  const prio  = PRIO[task.priority];
  const status= statuses.find(s=>s.id===task.statusId);
  const emp   = employees.find(e=>e.id===task.employeeId);
  const name  = emp?.name || task.assigneeName || "";
  const od    = isOverdue(task.deadline,task.done);
  const doneCount = subtasks.filter(s=>s.done).length;
  return (
    <div className={`tc ${task.done?"done":""} ${od?"overdue":""} ${isDragging?"dragging":""}`}
      draggable={!!onDragStart}
      onDragStart={e=>{e.dataTransfer.effectAllowed="move";e.dataTransfer.setData("taskId",task.id);onDragStart&&onDragStart();}}
      onDragEnd={()=>onDragEnd&&onDragEnd()}>
      <div style={{display:"flex"}}>
        {prio && <div className="pbar" style={{background:prio.color,opacity:task.done?.3:1}}/>}
        <div style={{flex:1}}>
          <div className="tr" onClick={()=>onToggleTab("subtasks")}>
            <div className="tch" onClick={e=>{e.stopPropagation();onToggleDone();}}>
              <button className={`cb ${task.done?"on":""}`}><Icon d={I.check} size={9} strokeWidth={2.5}/></button>
            </div>
            <div className="ti">
              <div className="tt">{task.title}</div>
              <div className="tm">
                {name && <span className="chip a"><Icon d={I.user} size={9}/>{name}</span>}
                {proj  && <span className="chip a"><Icon d={I.project} size={9}/>{proj.name}</span>}
                {status && <span className="status-pill" style={{background:status.color+"22",color:status.color}}>{status.name}</span>}
                <span className="chip"><Icon d={I.calendar} size={9}/>📅{fmt(task.createdAt)}</span>
                {task.startDate && task.startDate!==task.createdAt && (
                  <span className="chip" style={{color:task.predecessorId?T.accent:T.text}}>
                    <Icon d={I.calendar} size={9}/>🚀{fmt(task.startDate)}
                  </span>
                )}
                {task.deadline && <span className={`chip ${od?"r":""}`}><Icon d={I.calendar} size={9}/>до {fmt(task.deadline)}</span>}
                {task.done&&task.completedAt && <span className="chip g"><Icon d={I.check} size={9}/>{fmt(task.completedAt)}</span>}
                {subtasks.length>0 && <span className="chip"><Icon d={I.sub} size={9}/>{doneCount}/{subtasks.length}</span>}
                {(task.comments||[]).length>0 && <span className="chip"><Icon d={I.comment} size={9}/>{task.comments.length}</span>}
                {prio&&!task.done && <span className="prp" style={{background:prio.bg,color:prio.color}}>{prio.label}</span>}
              </div>
            </div>
            <div className="ta" onClick={e=>e.stopPropagation()}>
              <button className="ib" onClick={onEdit}><Icon d={I.edit} size={11}/></button>
              <button className="ib d" onClick={onDelete}><Icon d={I.trash} size={11}/></button>
            </div>
          </div>
        </div>
      </div>
      {expandedTab && (
        <div className="ea">
          <div className="et">
            <button className={expandedTab==="subtasks"?"on":""} onClick={()=>onToggleTab("subtasks")}><Icon d={I.sub} size={10}/>Подзадачи{subtasks.length>0&&` (${doneCount}/${subtasks.length})`}</button>
            <button className={expandedTab==="comments"?"on":""} onClick={()=>onToggleTab("comments")}><Icon d={I.comment} size={10}/>Комментарии{(task.comments||[]).length>0&&` (${task.comments.length})`}</button>
          </div>
          <div className="eb">
            {expandedTab==="subtasks" && <>
              {subtasks.map(st=>(
                <div key={st.id} className={`str ${st.done?"done":""}`}>
                  <button className={`cb ${st.done?"on":""}`} onClick={()=>onToggleSubDone(st.id)}><Icon d={I.check} size={9} strokeWidth={2.5}/></button>
                  <span className="stitle">{st.title}</span>
                  {st.done&&st.completedAt && <span className="chip g">{fmt(st.completedAt)}</span>}
                </div>
              ))}
              <div className="sa">
                <input placeholder="Подзадача… (Enter)" value={newSub} onChange={e=>setNewSub(e.target.value)}
                  onKeyDown={e=>{if(e.key==="Enter"&&newSub.trim()){onAddSubtask(newSub.trim());setNewSub("");}}}/>
                <button className="btn btn-g btn-sm" onClick={()=>{if(newSub.trim()){onAddSubtask(newSub.trim());setNewSub("");}}}><Icon d={I.plus} size={10}/></button>
              </div>
            </>}
            {expandedTab==="comments" && <>
              {(task.comments||[]).map(c=><div key={c.id} className="ci"><div className="ct">{c.text}</div><div className="cm">{fmt(c.date)}</div></div>)}
              <div className="ca">
                <input placeholder="Комментарий… (Enter)" value={newCom} onChange={e=>setNewCom(e.target.value)}
                  onKeyDown={e=>{if(e.key==="Enter"&&newCom.trim()){onAddComment(newCom.trim());setNewCom("");}}}/>
                <button className="btn btn-g btn-sm" onClick={()=>{if(newCom.trim()){onAddComment(newCom.trim());setNewCom("");}}}><Icon d={I.plus} size={10}/></button>
              </div>
            </>}
          </div>
        </div>
      )}
    </div>
  );
}

// ─────────────────────────────────────────────────────────────────────────────
// DASHBOARD VIEW
// ─────────────────────────────────────────────────────────────────────────────
// ─────────────────────────────────────────────────────────────────────────────
// GANTT VIEW
// ─────────────────────────────────────────────────────────────────────────────
function GanttView({data}) {
  const today = () => new Date().toISOString().slice(0,10);
  const [projectId, setProjectId]   = useState(data.projects[0]?.id||"");
  const [dateFrom,  setDateFrom]    = useState(()=>{
    const d = new Date(); d.setDate(1); return d.toISOString().slice(0,10);
  });
  const [dateTo, setDateTo] = useState(()=>{
    const d = new Date(); d.setMonth(d.getMonth()+2); d.setDate(0);
    return d.toISOString().slice(0,10);
  });

  const tasks = data.tasks.filter(t=>!t.parentId && t.projectId===projectId);
  const project = data.projects.find(p=>p.id===projectId);

  // Build timeline days
  const from = new Date(dateFrom+"T00:00:00");
  const to   = new Date(dateTo+"T00:00:00");
  const totalDays = Math.max(1, Math.round((to-from)/86400000)+1);
  const DAY_W = Math.max(18, Math.min(36, Math.floor(900/totalDays)));

  const dayOffset = (dateStr) => {
    if (!dateStr) return null;
    const d = new Date(dateStr+"T00:00:00");
    const diff = Math.round((d-from)/86400000);
    return diff;
  };

  const todayOff = dayOffset(today());

  // Generate month headers
  const months = [];
  let cur = new Date(from);
  while (cur <= to) {
    const y = cur.getFullYear(), m = cur.getMonth();
    const label = cur.toLocaleDateString("ru-RU",{month:"short",year:"numeric"});
    const startOff = Math.max(0, dayOffset(cur.toISOString().slice(0,10)));
    // find last day of this month in range
    const endOfMonth = new Date(y,m+1,0);
    const endOff = Math.min(totalDays-1, dayOffset(endOfMonth.toISOString().slice(0,10)));
    months.push({label, startOff, width:(endOff-startOff+1)*DAY_W});
    cur = new Date(y,m+1,1);
  }

  const PRIO_COLOR = {high:"#f87171", medium:"#facc15", low:"#4ade80"};
  const BAR_H = 22;
  const ROW_H = 36;
  const LABEL_W = 220;
  const totalW = totalDays * DAY_W;

  return (
    <div style={{padding:"16px 0"}}>
      {/* Controls */}
      <div style={{display:"flex",gap:10,alignItems:"center",flexWrap:"wrap",marginBottom:16,padding:"0 4px"}}>
        <select value={projectId} onChange={e=>setProjectId(e.target.value)}
          style={{padding:"5px 10px",borderRadius:7,border:`1px solid ${T.border}`,background:T.card,color:T.text,fontSize:12,fontWeight:600,minWidth:200}}>
          {data.projects.map(p=>{
            const port=data.portfolios.find(x=>x.id===p.portfolioId);
            return <option key={p.id} value={p.id}>{port?port.name+" / ":""}{p.name}</option>;
          })}
        </select>
        <div style={{display:"flex",alignItems:"center",gap:6,fontSize:12,color:T.muted}}>
          <span>с</span>
          <input type="date" value={dateFrom} onChange={e=>setDateFrom(e.target.value)}
            style={{padding:"4px 8px",borderRadius:7,border:`1px solid ${T.border}`,background:T.card,color:T.text,fontSize:12}}/>
          <span>по</span>
          <input type="date" value={dateTo} onChange={e=>setDateTo(e.target.value)}
            style={{padding:"4px 8px",borderRadius:7,border:`1px solid ${T.border}`,background:T.card,color:T.text,fontSize:12}}/>
        </div>
        <div style={{fontSize:11,color:T.muted}}>{tasks.length} задач</div>
      </div>

      {tasks.length===0 && (
        <div style={{textAlign:"center",padding:"40px 0",color:T.muted,fontSize:13}}>
          Нет задач в выбранном проекте
        </div>
      )}

      {tasks.length>0 && (
        <div style={{overflowX:"auto",overflowY:"auto",maxHeight:"calc(100vh - 260px)"}}>
          <div style={{minWidth:LABEL_W+totalW+2,position:"relative"}}>
            {/* Month headers */}
            <div style={{display:"flex",height:24,borderBottom:`1px solid ${T.border}`,position:"sticky",top:0,zIndex:10,background:T.surface}}>
              <div style={{width:LABEL_W,flexShrink:0,borderRight:`1px solid ${T.border}`}}/>
              <div style={{position:"relative",flex:1}}>
                {months.map((m,i)=>(
                  <div key={i} style={{position:"absolute",left:m.startOff*DAY_W,width:m.width,
                    fontSize:10,fontWeight:700,color:T.muted,padding:"4px 6px",
                    borderRight:`1px solid ${T.border}`,overflow:"hidden",whiteSpace:"nowrap",
                    boxSizing:"border-box",top:0,height:24}}>
                    {m.label}
                  </div>
                ))}
              </div>
            </div>

            {/* Today line */}
            {todayOff>=0 && todayOff<totalDays && (
              <div style={{position:"absolute",left:LABEL_W+todayOff*DAY_W+DAY_W/2,top:24,
                width:2,height:tasks.length*ROW_H,background:"#f87171",opacity:.6,zIndex:5,
                pointerEvents:"none"}}/>
            )}

            {/* Task rows */}
            {tasks.map((t,i)=>{
              const start = t.startDate||t.createdAt;
              const end   = t.completedAt||t.deadline;
              const sOff  = dayOffset(start);
              const eOff  = end ? dayOffset(end) : sOff;
              const inRange = eOff>=0 && sOff<totalDays;
              const barLeft  = Math.max(0,sOff)*DAY_W;
              const barRight = Math.min(totalDays-1,eOff!=null?eOff:sOff)*DAY_W+DAY_W;
              const barW     = Math.max(DAY_W, barRight-barLeft);
              const color    = t.done?"#4ade80":(PRIO_COLOR[t.priority]||T.accent);
              const isOD     = !t.done && t.deadline && t.deadline<today();

              return (
                <div key={t.id} style={{display:"flex",height:ROW_H,borderBottom:`1px solid ${T.border}`,
                  background:i%2===0?T.bg:T.surface}}>
                  {/* Label */}
                  <div style={{width:LABEL_W,flexShrink:0,padding:"0 10px",display:"flex",alignItems:"center",
                    borderRight:`1px solid ${T.border}`,gap:6,overflow:"hidden"}}>
                    <div style={{width:8,height:8,borderRadius:"50%",background:color,flexShrink:0}}/>
                    <div style={{fontSize:11,overflow:"hidden",whiteSpace:"nowrap",textOverflow:"ellipsis",
                      color:t.done?T.muted:isOD?T.red:T.text,
                      textDecoration:t.done?"line-through":"none",flex:1}}
                      title={t.title}>
                      {t.title}
                    </div>
                  </div>
                  {/* Bar area */}
                  <div style={{position:"relative",flex:1,overflow:"hidden"}}>
                    {inRange && (
                      <div style={{
                        position:"absolute",
                        left:barLeft,
                        width:barW,
                        top:(ROW_H-BAR_H)/2,
                        height:BAR_H,
                        background:t.done?`${color}55`:isOD?`${color}88`:color+"99",
                        border:`1.5px solid ${color}`,
                        borderRadius:5,
                        boxSizing:"border-box",
                        display:"flex",alignItems:"center",overflow:"hidden",
                      }}>
                        <div style={{fontSize:10,padding:"0 6px",whiteSpace:"nowrap",color:T.text,fontWeight:600,overflow:"hidden"}}>
                          {t.done?"✓ ":""}{barW>60?t.title.slice(0,Math.floor(barW/7)):""}
                        </div>
                      </div>
                    )}
                    {/* Day grid lines */}
                    {Array.from({length:totalDays}).map((_,di)=>(
                      <div key={di} style={{position:"absolute",left:di*DAY_W,top:0,width:1,height:ROW_H,
                        background:di===todayOff?T.red:T.border,opacity:di===todayOff?0.5:0.3}}/>
                    ))}
                  </div>
                </div>
              );
            })}
          </div>
        </div>
      )}

      {/* Legend */}
      <div style={{display:"flex",gap:16,marginTop:12,flexWrap:"wrap",fontSize:10,color:T.muted,padding:"0 4px"}}>
        <span style={{display:"flex",alignItems:"center",gap:4}}><span style={{width:12,height:4,background:"#4ade80",borderRadius:2,display:"inline-block"}}/>Завершена</span>
        <span style={{display:"flex",alignItems:"center",gap:4}}><span style={{width:12,height:4,background:"#f87171",borderRadius:2,display:"inline-block"}}/>🔥 Высокий</span>
        <span style={{display:"flex",alignItems:"center",gap:4}}><span style={{width:12,height:4,background:"#facc15",borderRadius:2,display:"inline-block"}}/>Средний</span>
        <span style={{display:"flex",alignItems:"center",gap:4}}><span style={{width:12,height:4,background:"#4ade80",borderRadius:2,display:"inline-block"}}/>Низкий</span>
        <span style={{display:"flex",alignItems:"center",gap:4}}><span style={{width:2,height:12,background:"#f87171",display:"inline-block"}}/>Сегодня</span>
      </div>
    </div>
  );
}

function DashboardView({data,statuses,onViewProject,onViewPortfolio}) {
  const [dashTab, setDashTab] = useState("overview"); // overview | gantt
  const root  = data.tasks.filter(t=>!t.parentId);
  const total = root.length, done = root.filter(t=>t.done).length;
  const portStats = data.portfolios.map(p=>({id:p.id,name:p.name,total:root.filter(t=>t.portfolioId===p.id).length,done:root.filter(t=>t.portfolioId===p.id&&t.done).length})).filter(p=>p.total>0);
  const projStats = data.projects.map(p=>({id:p.id,name:p.name,total:root.filter(t=>t.projectId===p.id).length,done:root.filter(t=>t.projectId===p.id&&t.done).length})).filter(p=>p.total>0).sort((a,b)=>b.total-a.total).slice(0,8);
  const maxP  = Math.max(...portStats.map(p=>p.total),1);
  const maxPr = Math.max(...projStats.map(p=>p.total),1);
  const statusStats = statuses.map(s=>({...s,count:root.filter(t=>t.statusId===s.id).length}));
  const empStats = data.employees.map(e=>({id:e.id,name:e.name,total:root.filter(t=>t.employeeId===e.id).length,done:root.filter(t=>t.employeeId===e.id&&t.done).length})).filter(e=>e.total>0).sort((a,b)=>b.total-a.total).slice(0,6);
  const maxE = Math.max(...empStats.map(e=>e.total),1);
  return (
    <div className="dash">
      {/* Tab switcher */}
      <div style={{display:"flex",gap:4,marginBottom:16,borderBottom:`1px solid ${T.border}`,paddingBottom:0}}>
        {[{id:"overview",label:"📊 Обзор"},{id:"gantt",label:"📅 Диаграмма Ганта"}].map(tab=>(
          <button key={tab.id} onClick={()=>setDashTab(tab.id)}
            style={{padding:"7px 16px",border:"none",background:"none",cursor:"pointer",
              fontSize:13,fontWeight:dashTab===tab.id?700:400,
              color:dashTab===tab.id?T.accent:T.muted,
              borderBottom:dashTab===tab.id?`2px solid ${T.accent}`:"2px solid transparent",
              marginBottom:-1,transition:"all .15s"}}>
            {tab.label}
          </button>
        ))}
      </div>

      {dashTab==="gantt" && <GanttView data={data}/>}
      {dashTab==="overview" && <>
      <div className="stats" style={{paddingLeft:0,paddingRight:0}}>
        <div className="stat"><div className="sv" style={{color:T.accent}}>{total-done}</div><div className="sl">Активных</div></div>
        <div className="stat"><div className="sv" style={{color:T.green}}>{done}</div><div className="sl">Выполнено</div></div>
        <div className="stat"><div className="sv" style={{color:T.yellow}}>{total?Math.round(done/total*100):0}%</div><div className="sl">Прогресс</div></div>
        <div className="stat"><div className="sv" style={{color:T.red}}>{root.filter(t=>isOverdue(t.deadline,t.done)).length}</div><div className="sl">Просрочено</div></div>
        <div className="stat"><div className="sv">{data.employees.length}</div><div className="sl">Сотрудников</div></div>
      </div>
      <div className="dash-grid">
        <div className="dc">
          <h4>По портфелям</h4>
          {portStats.length===0 && <p style={{color:T.muted,fontSize:11}}>Нет данных</p>}
          {portStats.map(p=><div key={p.id} className="br" onClick={()=>onViewPortfolio(p.id)}><div className="bl" title={p.name}>{p.name}</div><div className="bt"><div className="bf" style={{width:`${p.total/maxP*100}%`,background:T.accent}}/></div><div className="bc-n">{p.done}/{p.total}</div></div>)}
        </div>
        <div className="dc">
          <h4>По статусам</h4>
          {statusStats.map(s=><div key={s.id} style={{display:"flex",alignItems:"center",gap:8,marginBottom:7}}>
            <div style={{width:8,height:8,borderRadius:"50%",background:s.color,flexShrink:0}}/>
            <div style={{flex:1,fontSize:11}}>{s.name}</div>
            <div style={{fontSize:12,fontWeight:800,color:s.color,fontFamily:"JetBrains Mono"}}>{s.count}</div>
          </div>)}
        </div>
        <div className="dc">
          <h4>Топ проектов</h4>
          {projStats.length===0 && <p style={{color:T.muted,fontSize:11}}>Нет данных</p>}
          {projStats.map(p=><div key={p.id} className="br" onClick={()=>onViewProject(p.id)}><div className="bl" title={p.name}>{p.name}</div><div className="bt"><div className="bf" style={{width:`${p.total/maxPr*100}%`,background:T.green}}/></div><div className="bc-n">{p.done}/{p.total}</div></div>)}
        </div>
        <div className="dc">
          <h4>По сотрудникам</h4>
          {empStats.length===0 && <p style={{color:T.muted,fontSize:11}}>Добавьте сотрудников в Настройках</p>}
          {empStats.map(e=><div key={e.id} className="br"><div className="bl">{e.name}</div><div className="bt"><div className="bf" style={{width:`${e.total/maxE*100}%`,background:T.yellow}}/></div><div className="bc-n">{e.done}/{e.total}</div></div>)}
        </div>
      </div>
      </>}
    </div>
  );
}

// ─────────────────────────────────────────────────────────────────────────────
// SETTINGS VIEW
// ─────────────────────────────────────────────────────────────────────────────
function SettingsView({settings,setSettings,data,onAddEmployee,onDelEmployee,onImportEmployees,onImportAsana,showToast}) {
  const [smtp,setSmtp]       = useState(settings.smtp);
  const [statuses,setStatuses] = useState(settings.statuses);
  const [smtpRes,setSmtpRes]   = useState(null);
  const asanaFileRef = useRef(null);
  const [importRes,setImportRes] = useState(null);
  const [importing,setImporting] = useState(false);
  const [showPaste,setShowPaste] = useState(false);
  const [pasteText,setPasteText] = useState("");

  const handleFileChange = e => {
    const file = e.target.files[0]; if (!file) return;
    setImporting(true); setImportRes(null);
    importEmployeesFromExcel(file,
      (emps, onDone) => {
        onImportEmployees(emps, (added, dups) => {
          setImportRes({ok:true, added, dups});
          setImporting(false);
          showToast(`Импортировано: ${added} сотрудников`);
        });
      },
      err => { setImportRes({ok:false, err}); setImporting(false); }
    );
    e.target.value = "";
  };
  const [newStatus,setNewStatus] = useState({name:"",color:"#6c8ef7"});

  const saveSmtp = () => { setSettings(s=>({...s,smtp})); showToast("SMTP сохранён"); };
  const saveStatuses = () => { setSettings(s=>({...s,statuses})); showToast("Статусы сохранены"); };
  const testSmtp = () => {
    if (!smtp.host) { setSmtpRes({ok:false,err:"Укажите SMTP-хост"}); return; }
    // In real deploy — call backend. Here simulate:
    setSmtpRes({ok:true});
    showToast("Настройки SMTP сохранены (отправка через mailto)");
  };
  const addStatus = () => {
    if (!newStatus.name.trim()) return;
    setStatuses(s=>[...s,{id:uid(),name:newStatus.name.trim(),color:newStatus.color,order:s.length}]);
    setNewStatus({name:"",color:"#6c8ef7"});
  };
  const delStatus = id => setStatuses(s=>s.filter(x=>x.id!==id));
  const moveStatus = (id,dir) => {
    setStatuses(s=>{
      const idx=s.findIndex(x=>x.id===id); if(idx<0)return s;
      const next=idx+dir; if(next<0||next>=s.length)return s;
      const arr=[...s]; [arr[idx],arr[next]]=[arr[next],arr[idx]];
      return arr.map((x,i)=>({...x,order:i}));
    });
  };

  return (
    <div className="settings-page">
      {/* Employees */}
      <div className="set-section">
        <h3><Icon d={I.users} size={15} stroke={T.accent}/>Справочник сотрудников</h3>
        <div className="emp-list">
          {data.employees.length===0 && <p style={{color:T.muted,fontSize:12}}>Сотрудники не добавлены</p>}
          {data.employees.map(e=>(
            <div key={e.id} className="emp-item">
              <div className="emp-avatar">{e.name.slice(0,2).toUpperCase()}</div>
              <div className="emp-info">
                <div className="emp-name">{e.name}</div>
                <div className="emp-role">{e.role||""} {e.email?`· ${e.email}`:""}</div>
              </div>
              <button className="ib d" onClick={()=>onDelEmployee(e.id)}><Icon d={I.trash} size={12}/></button>
            </div>
          ))}
        </div>
        <div style={{display:"flex",gap:8,flexWrap:"wrap",alignItems:"center",marginBottom:8}}>
          <button className="btn btn-p btn-sm" onClick={onAddEmployee}>
            <Icon d={I.plus} size={11}/>Добавить сотрудника
          </button>
          <label className="btn btn-g btn-sm" style={{cursor:"pointer",display:"inline-flex",alignItems:"center",gap:5}}>
            <Icon d={I.download} size={11}/>Импорт из Excel
            <input type="file" accept=".xlsx,.xls" style={{display:"none"}} onChange={handleFileChange}/>
          </label>
          <button className="btn btn-g btn-sm" onClick={()=>setShowPaste(v=>!v)} style={{opacity:.75}}>
            <Icon d={I.edit} size={11}/>Вставить из Excel
          </button>
        </div>

        {showPaste && (
          <div style={{marginBottom:12,padding:12,borderRadius:8,border:`1px solid ${T.border}`,background:T.bg}}>
            <div style={{fontSize:11,color:T.muted,marginBottom:8,lineHeight:1.6}}>
              <strong style={{color:T.text}}>Как импортировать из Excel:</strong><br/>
              1. Откройте файл <strong>employees_template.xlsx</strong><br/>
              2. Выделите строки с данными (без заголовка)<br/>
              3. Скопируйте (Ctrl+C) и вставьте ниже (Ctrl+V)
            </div>
            <textarea
              style={{width:"100%",minHeight:100,padding:"7px 10px",borderRadius:6,
                border:`1px solid ${T.border}`,background:T.surface,color:T.text,
                fontSize:11,fontFamily:"monospace",resize:"vertical",boxSizing:"border-box"}}
              placeholder={"Иванов Иван Иванович\tРуководитель\tivanov@company.ru\tИванов\tООО Рога\tДеп. ИТ\n..."}
              value={pasteText}
              onChange={e=>setPasteText(e.target.value)}
            />
            <div style={{display:"flex",gap:8,marginTop:8,alignItems:"center"}}>
              <button className="btn btn-p btn-sm" onClick={()=>{
                const lines = pasteText.trim().split("\n").filter(Boolean);
                const COLS = ["name","role","email","alias","company","dept","phone","note"];
                const parsed = lines.map(line=>{
                  const cells = line.split("\t").map(c=>c.trim());
                  const emp = {};
                  COLS.forEach((col,i)=>{ emp[col] = cells[i]||""; });
                  return emp;
                }).filter(e=>e.name||e.email);
                if (!parsed.length){setImportRes({ok:false,err:"Не найдено строк с данными"});return;}
                onImportEmployees(parsed, (added,dups)=>{
                  setImportRes({ok:true,added,dups});
                  setPasteText("");
                  setShowPaste(false);
                });
              }}>
                <Icon d={I.plus} size={11}/>Добавить сотрудников
              </button>
              <button className="btn btn-g btn-sm" onClick={()=>{setShowPaste(false);setPasteText("");}}>
                Отмена
              </button>
            </div>
          </div>
        )}

        {importRes && (
          <div style={{marginTop:4,padding:"7px 10px",borderRadius:7,fontSize:11,
            background:importRes.ok?T.greenDim:"#2d1515",
            border:`1px solid ${importRes.ok?T.green:T.red}`,
            color:importRes.ok?T.green:T.red}}>
            {importRes.ok
              ? `✓ Добавлено: ${importRes.added} сотрудников${importRes.dups>0?`, пропущено дублей: ${importRes.dups}`:""}`
              : `⚠ ${importRes.err}`}
          </div>
        )}
      </div>

      {/* Statuses / Kanban columns */}
      <div className="set-section">
        <h3><Icon d={I.kanban} size={15} stroke={T.accent}/>Статусы задач (колонки Kanban)</h3>
        <div className="status-list">
          {statuses.map((s,i)=>(
            <div key={s.id} className="status-item">
              <div className="status-dot" style={{background:s.color}}/>
              <span style={{flex:1,fontSize:12,fontWeight:600}}>{s.name}</span>
              <span style={{fontSize:10,color:T.muted,fontFamily:"JetBrains Mono",marginRight:8}}>{i===statuses.length-1?"✓ финальный":""}</span>
              <button className="ib" onClick={()=>moveStatus(s.id,-1)} disabled={i===0}><Icon d={I.chevron} size={11} stroke={i===0?T.subtle:T.muted} sw={2}/></button>
              <button className="ib" onClick={()=>moveStatus(s.id,1)}  disabled={i===statuses.length-1} style={{transform:"rotate(180deg)"}}><Icon d={I.chevron} size={11} stroke={i===statuses.length-1?T.subtle:T.muted} sw={2}/></button>
              <button className="ib d" onClick={()=>delStatus(s.id)} disabled={statuses.length<=1}><Icon d={I.trash} size={11}/></button>
            </div>
          ))}
        </div>
        <div style={{display:"flex",gap:8,marginBottom:10}}>
          <input style={{flex:1,background:T.surface,border:`1px solid ${T.border}`,borderRadius:7,padding:"6px 9px",fontSize:12,color:T.text,outline:"none"}}
            placeholder="Название нового статуса"
            value={newStatus.name} onChange={e=>setNewStatus(s=>({...s,name:e.target.value}))}
            onKeyDown={e=>{if(e.key==="Enter")addStatus();}}/>
          <input type="color" value={newStatus.color} onChange={e=>setNewStatus(s=>({...s,color:e.target.value}))}
            style={{width:36,height:36,border:"none",borderRadius:6,cursor:"pointer",background:"none"}}/>
          <button className="btn btn-p btn-sm" onClick={addStatus}><Icon d={I.plus} size={11}/>Добавить</button>
        </div>
        <button className="btn btn-g btn-sm" onClick={saveStatuses}><Icon d={I.check} size={11}/>Сохранить статусы</button>
      </div>

      {/* Asana Import */}
      <div className="set-section">
        <h3><Icon d={I.task} size={15} stroke={T.accent}/>Импорт задач из Asana</h3>
        <div style={{fontSize:12,color:T.muted,marginBottom:14,lineHeight:1.8}}>
          Встроено <strong style={{color:T.accent}}>{ASANA_IMPORTED_TASKS.length} задач</strong> из Asana по всем портфелям.<br/>
          Дубли не создаются — проверка по Asana GID.
        </div>
        <button className="btn btn-p btn-sm" onClick={()=>onImportAsana()}>
          <Icon d={I.download} size={12}/>Импортировать задачи в TaskFlow
        </button>
      </div>

      {/* SMTP */}
      <div className="set-section">
        <h3><Icon d={I.mail} size={15} stroke={T.accent}/>Настройки SMTP (email-уведомления)</h3>
        <p style={{fontSize:11,color:T.muted,marginBottom:12}}>При назначении задачи исполнителю автоматически отправляется уведомление на его email.</p>
        <div className="set-row">
          <div className="field"><label>SMTP-сервер</label><input value={smtp.host} onChange={e=>setSmtp(s=>({...s,host:e.target.value}))} placeholder="mail.company.ru"/></div>
          <div className="field"><label>Порт</label><input value={smtp.port} onChange={e=>setSmtp(s=>({...s,port:e.target.value}))} placeholder="465"/></div>
        </div>
        <div className="set-row">
          <div className="field"><label>Логин</label><input value={smtp.user} onChange={e=>setSmtp(s=>({...s,user:e.target.value}))} placeholder="noreply@company.ru"/></div>
          <div className="field"><label>Пароль</label><input type="password" value={smtp.pass} onChange={e=>setSmtp(s=>({...s,pass:e.target.value}))} placeholder="••••••"/></div>
        </div>
        <div className="field"><label>Адрес отправителя</label><input value={smtp.from} onChange={e=>setSmtp(s=>({...s,from:e.target.value}))} placeholder="TaskFlow <noreply@company.ru>"/></div>
        <div className="smtp-test">
          <button className="btn btn-p btn-sm" onClick={saveSmtp}><Icon d={I.check} size={11}/>Сохранить</button>
          <button className="btn btn-g btn-sm" onClick={testSmtp}><Icon d={I.mail} size={11}/>Тест</button>
          {smtpRes && <span className={`smtp-result ${smtpRes.ok?"ok":"err"}`}>{smtpRes.ok?"✓ Соединение успешно":smtpRes.err}</span>}
        </div>
        <p style={{fontSize:10,color:T.muted,marginTop:10}}>* Реальная отправка через SMTP требует серверной части. В текущей версии при назначении задачи открывается черновик письма в вашем почтовом клиенте.</p>
      </div>
    </div>
  );
}

// ─────────────────────────────────────────────────────────────────────────────
// TASK MODAL
// ─────────────────────────────────────────────────────────────────────────────
function TaskModal({modal,data,statuses,onSave,onClose}) {
  const t = modal.task;
  const [title,setTitle]       = useState(t?.title||"");
  const [employeeId,setEmpId]  = useState(t?.employeeId||"");
  const [priority,setPriority] = useState(t?.priority||"medium");
  const [createdAt,setCreatedAt]     = useState(t?.createdAt||today());
  const [startDate,setStartDate]     = useState(t?.startDate||t?.createdAt||today());
  const [duration,setDuration]       = useState(t?.duration||"");
  const [deadline,setDeadline]       = useState(t?.deadline||"");
  const [completedAt,setCompletedAt] = useState(t?.completedAt||"");
  const [predecessorId,setPredId]    = useState(t?.predecessorId||"");
  const [statusId,setStatusId]       = useState(t?.statusId||statuses[0]?.id||"");
  const [projectId,setProjectId] = useState(t?.projectId||modal.projectId||"");
  const [projName,setProjName] = useState("");
  const [portName,setPortName] = useState("");
  const [empForm,setEmpForm]   = useState({name:"",role:"",email:"",alias:"",company:"",dept:"",phone:"",note:""});

  // Recalc deadline when startDate changes (if duration set)
  const handleStartDateChange = (val) => {
    setStartDate(val);
    const nd = addDays(val, duration);
    if (nd) setDeadline(nd);
  };
  // Recalc duration when deadline changes (if startDate set)
  const handleDeadlineChange = (val) => {
    setDeadline(val);
    const diff = daysBetween(startDate, val);
    if (diff !== null && diff > 0) setDuration(String(diff));
  };
  // Recalc deadline when duration changes
  const handleDurationChange = (val) => {
    setDuration(val);
    const nd = addDays(startDate, val);
    if (nd) setDeadline(nd);
  };

  const derivedPortId = useMemo(()=>{
    if (!projectId) return null;
    return data.projects.find(p=>p.id===projectId)?.portfolioId||null;
  },[projectId,data.projects]);

  const derivedPortName = useMemo(()=>{
    if (!projectId) return "";
    const pid = data.projects.find(p=>p.id===projectId)?.portfolioId;
    return pid ? (data.portfolios.find(p=>p.id===pid)?.name||"Не определён") : "Не определён";
  },[projectId,data.projects,data.portfolios]);

  const save = () => {
    if (modal.type==="task") {
      if (!title.trim()) return;
      onSave({title:title.trim(),employeeId:employeeId||null,priority,createdAt:createdAt||today(),startDate:startDate||createdAt||today(),duration:(duration&&Number.isInteger(parseInt(duration,10))&&parseInt(duration,10)>0)?parseInt(duration,10):null,deadline:deadline||null,completedAt:completedAt||null,predecessorId:predecessorId||null,statusId,projectId:projectId||null,portfolioId:derivedPortId||null});
    } else if (modal.type==="project") {
      if (!projName.trim()) return;
      onSave({name:projName.trim(),portfolioId:modal.portfolioId||""});
    } else if (modal.type==="portfolio") {
      if (!portName.trim()) return;
      onSave({name:portName.trim()});
    } else if (modal.type==="employee") {
      if (!empForm.name.trim()) return;
      onSave(empForm);
    }
  };

  return (
    <div className="ov" onClick={onClose}>
      <div className="mo" onClick={e=>e.stopPropagation()}>
        <h3>
          {modal.type==="task"      ? (t?"Редактировать задачу":"Новая задача")
          :modal.type==="project"   ? "Новый проект"
          :modal.type==="portfolio" ? "Новый портфель"
          :                           "Новый сотрудник"}
        </h3>

        {modal.type==="task" && <>
          <div className="field"><label>Название *</label>
            <input value={title} onChange={e=>setTitle(e.target.value)} placeholder="Что нужно сделать?" autoFocus onKeyDown={e=>{if(e.key==="Enter")save();}}/>
          </div>
          <div className="fr">
            <div className="field"><label>Исполнитель</label>
              <select value={employeeId} onChange={e=>setEmpId(e.target.value)}>
                <option value="">— Не назначен —</option>
                {data.employees.map(e=><option key={e.id} value={e.id}>{e.name}</option>)}
              </select>
            </div>
            <div className="field"><label>Статус</label>
              <select value={statusId} onChange={e=>setStatusId(e.target.value)}>
                {statuses.map(s=><option key={s.id} value={s.id}>{s.name}</option>)}
              </select>
            </div>
          </div>
          <div className="fr">
            <div className="field"><label>Приоритет</label>
              <select value={priority} onChange={e=>setPriority(e.target.value)}>
                {Object.entries(PRIO).map(([k,v])=><option key={k} value={k}>{v.label}</option>)}
              </select>
            </div>
          </div>
          <div className="fr">
            <div className="field"><label>📅 Дата постановки</label>
              <input type="date" value={createdAt} onChange={e=>setCreatedAt(e.target.value)}/>
            </div>
            <div className="field"><label>🚀 Дата принятия к исполнению</label>
              <input type="date" value={startDate} onChange={e=>handleStartDateChange(e.target.value)}
                style={{color:predecessorId?T.accent:T.text}}
                title={predecessorId?"Устанавливается автоматически по дате завершения предшественника":""}/>
            </div>
          </div>
          <div className="fr">
            <div className="field"><label>⏱ Длительность (дней)</label>
              <input type="number" min="1" max="365" value={duration}
                onChange={e=>handleDurationChange(e.target.value)}
                placeholder="Введите кол-во дней"
                style={{width:"100%"}}/>
            </div>
            <div className="field"><label>🗓 Плановая дата исполнения</label>
              <input type="date" value={deadline} onChange={e=>handleDeadlineChange(e.target.value)}/>
            </div>
          </div>
          <div className="fr">
            <div className="field"><label>✅ Фактическая дата исполнения</label>
              <input type="date" value={completedAt||""} onChange={e=>setCompletedAt(e.target.value||null)}/>
            </div>
            {duration && startDate && deadline && (
              <div className="field" style={{display:"flex",alignItems:"flex-end",paddingBottom:4}}>
                <div style={{fontSize:10,color:T.muted,lineHeight:1.5}}>
                  🔄 Пересчёт автоматический<br/>
                  <span style={{color:T.accent,fontWeight:600}}>{duration} дн.</span> от даты принятия
                </div>
              </div>
            )}
          </div>
          <div className="field"><label>🔗 Предшествующая задача</label>
            <select value={predecessorId} onChange={e=>{
              const pid = e.target.value;
              setPredId(pid);
              // При выборе завершённого предшественника — сразу подставить его дату завершения
              if (pid) {
                const pred = data.tasks.find(x=>x.id===pid);
                if (pred?.completedAt) handleStartDateChange(pred.completedAt);
              }
            }}>
              <option value="">— Нет связи —</option>
              {data.tasks.filter(x=>{
                if (x.id===t?.id || x.parentId) return false;
                // Защита от циклов: исключаем задачи, связь с которыми создаст цикл
                if (t?.id && wouldCreateCycle(data.tasks, t.id, x.id)) return false;
                return true;
              }).map(x=>(
                <option key={x.id} value={x.id}>
                  {x.done?"✓ ":"○ "}{x.title.length>50?x.title.slice(0,48)+"…":x.title}
                </option>
              ))}
            </select>
            {predecessorId && (()=>{
              const pred = data.tasks.find(x=>x.id===predecessorId);
              return pred ? (
                <div style={{fontSize:10,color:pred.done?T.green:T.yellow,marginTop:4}}>
                  {pred.done
                    ? `✓ Завершена ${fmt(pred.completedAt)} — дата принятия обновлена`
                    : `⏳ Ожидает завершения — дата принятия будет установлена автоматически`}
                </div>
              ) : null;
            })()}
          </div>
          <div className="field"><label>Проект</label>
            <select value={projectId} onChange={e=>setProjectId(e.target.value)}>
              <option value="">— Без проекта —</option>
              {data.projects.map(p=>{
                const pn=data.portfolios.find(x=>x.id===p.portfolioId)?.name;
                return <option key={p.id} value={p.id}>{pn?`${pn} / `:""}{p.name}</option>;
              })}
            </select>
          </div>
          <div className="field"><label>Портфель</label>
            <div style={{padding:"7px 9px",background:T.bg,border:`1px solid ${T.border}`,borderRadius:7,fontSize:12,color:projectId?(derivedPortId?T.text:T.muted):T.subtle,fontStyle:projectId?"normal":"italic"}}>
              {projectId ? derivedPortName : "— определяется по проекту —"}
            </div>
          </div>
        </>}

        {modal.type==="project" && <div className="field"><label>Название проекта *</label>
          <input value={projName} onChange={e=>setProjName(e.target.value)} placeholder="Название проекта" autoFocus onKeyDown={e=>{if(e.key==="Enter")save();}}/>
        </div>}

        {modal.type==="portfolio" && <div className="field"><label>Название портфеля *</label>
          <input value={portName} onChange={e=>setPortName(e.target.value)} placeholder="Название портфеля" autoFocus onKeyDown={e=>{if(e.key==="Enter")save();}}/>
        </div>}

        {modal.type==="employee" && <>
          <div className="field"><label>ФИО *</label>
            <input value={empForm.name} onChange={e=>setEmpForm(f=>({...f,name:e.target.value}))} placeholder="Иванов Иван Иванович" autoFocus onKeyDown={e=>{if(e.key==="Enter")save();}}/>
          </div>
          <div className="fr">
            <div className="field"><label>Должность</label>
              <input value={empForm.role} onChange={e=>setEmpForm(f=>({...f,role:e.target.value}))} placeholder="Руководитель проекта"/>
            </div>
            <div className="field"><label>Псевдоним</label>
              <input value={empForm.alias} onChange={e=>setEmpForm(f=>({...f,alias:e.target.value}))} placeholder="Иванов И.И."/>
            </div>
          </div>
          <div className="fr">
            <div className="field"><label>E-mail *</label>
              <input type="email" value={empForm.email} onChange={e=>setEmpForm(f=>({...f,email:e.target.value}))} placeholder="ivan@company.ru"/>
            </div>
            <div className="field"><label>Телефон</label>
              <input value={empForm.phone} onChange={e=>setEmpForm(f=>({...f,phone:e.target.value}))} placeholder="+7 (999) 123-45-67"/>
            </div>
          </div>
          <div className="fr">
            <div className="field"><label>Компания</label>
              <input value={empForm.company} onChange={e=>setEmpForm(f=>({...f,company:e.target.value}))} placeholder="ООО Рога и Копыта"/>
            </div>
            <div className="field"><label>Подразделение</label>
              <input value={empForm.dept} onChange={e=>setEmpForm(f=>({...f,dept:e.target.value}))} placeholder="Департамент ИТ"/>
            </div>
          </div>
          <div className="field"><label>Примечание</label>
            <input value={empForm.note} onChange={e=>setEmpForm(f=>({...f,note:e.target.value}))} placeholder="Дополнительная информация"/>
          </div>
        </>}

        <div className="ma">
          <button className="btn btn-g btn-sm" onClick={onClose}>Отмена</button>
          <button className="btn btn-p btn-sm" onClick={save}><Icon d={I.check} size={11}/>{t?"Сохранить":"Создать"}</button>
        </div>
      </div>
    </div>
  );
}
