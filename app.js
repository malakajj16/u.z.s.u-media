/* =====================================================================
   نظام إدارة الإعلام والتواصل — الاتحاد العام لطلبة جامعة الزاوية
   app.js — الإصدار 1.0.0
   هذا الملف يحتوي منطق النظام كاملاً. عند التحديث يُستبدل هذا الملف فقط
   (ملف config.js الخاص بإعدادات Firebase لا يُستبدل أبداً).
   ===================================================================== */
import { initializeApp, deleteApp } from "https://www.gstatic.com/firebasejs/12.19.0/firebase-app.js";
import {
  getAuth, initializeAuth, inMemoryPersistence, signInWithEmailAndPassword, createUserWithEmailAndPassword,
  signOut, onAuthStateChanged, updatePassword, reauthenticateWithCredential, EmailAuthProvider, sendPasswordResetEmail
} from "https://www.gstatic.com/firebasejs/12.19.0/firebase-auth.js";
import {
  getFirestore, collection, doc, getDoc, getDocs, setDoc, addDoc, updateDoc, deleteDoc,
  query, where, orderBy, limit, onSnapshot, writeBatch, serverTimestamp, increment
} from "https://www.gstatic.com/firebasejs/12.19.0/firebase-firestore.js";

import { firebaseConfig } from './config.js';   // إعدادات Firebase (ملف منفصل لا يتغير مع التحديثات)
import { LOGOS } from './logos.js';             // الشعارات

const APP_VERSION = '1.0.0';

const CONFIG_READY = !/YOUR_/.test(JSON.stringify(firebaseConfig));
const XLSX_URL = "https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js";

/* ============================ أدوات عامة ============================ */
const $ = (s, r = document) => r.querySelector(s);
const $$ = (s, r = document) => [...r.querySelectorAll(s)];
const esc = v => String(v ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const DAY = 86400000;
const now = () => Date.now();
const LOC = 'ar-LY-u-nu-latn';
const pad = n => String(n).padStart(2, '0');
const toMs = v => {
  if (v == null || v === '') return null;
  if (typeof v === 'number') return v;
  if (typeof v.toMillis === 'function') return v.toMillis();
  if (v instanceof Date) return v.getTime();
  if (typeof v === 'string') { const t = Date.parse(v); return isNaN(t) ? null : t; }
  if (typeof v.seconds === 'number') return v.seconds * 1000;
  return null;
};
const tms = v => toMs(v) ?? now();
const fmtDate = v => { const ms = toMs(v); return ms ? new Intl.DateTimeFormat(LOC, { year: 'numeric', month: 'short', day: 'numeric' }).format(ms) : '—'; };
const fmtDateTime = v => { const ms = toMs(v); return ms ? new Intl.DateTimeFormat(LOC, { year: 'numeric', month: 'short', day: 'numeric', hour: 'numeric', minute: '2-digit' }).format(ms) : '—'; };
const fmtWeekday = v => { const ms = toMs(v); return ms ? new Intl.DateTimeFormat(LOC, { weekday: 'long' }).format(ms) : ''; };
const arN = (n, [one, two, few, many]) => n === 1 ? one : n === 2 ? two : (n >= 3 && n <= 10) ? `${n} ${few}` : `${n} ${many}`;
const DAYS_W = ['يوم', 'يومين', 'أيام', 'يوماً'];
const fmtRel = v => {
  const ms = toMs(v); if (!ms) return '—';
  const d = Math.round((now() - ms) / 1000);
  if (d < 60) return 'الآن';
  if (d < 3600) return 'منذ ' + arN(Math.floor(d / 60), ['دقيقة', 'دقيقتين', 'دقائق', 'دقيقة']);
  if (d < 86400) return 'منذ ' + arN(Math.floor(d / 3600), ['ساعة', 'ساعتين', 'ساعات', 'ساعة']);
  if (d < 7 * 86400) return 'منذ ' + arN(Math.floor(d / 86400), DAYS_W);
  return fmtDate(ms);
};
const toDateInput = v => { const ms = toMs(v); if (!ms) return ''; const d = new Date(ms); return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`; };
const toDTInput = v => { const ms = toMs(v); if (!ms) return ''; const d = new Date(ms); return `${toDateInput(ms)}T${pad(d.getHours())}:${pad(d.getMinutes())}`; };
const fromDateInput = s => { if (!s) return null; const [y, m, d] = s.split('-').map(Number); return new Date(y, m - 1, d).getTime(); };
const fromDTInput = s => { if (!s) return null; const t = new Date(s).getTime(); return isNaN(t) ? null : t; };
const startOfDay = ms => { const d = new Date(ms); d.setHours(0, 0, 0, 0); return d.getTime(); };
const endOfDay = ms => { const d = new Date(ms); d.setHours(23, 59, 59, 999); return d.getTime(); };
const inRange = (ms, from, to) => ms != null && ms >= from && ms <= to;
const safeUrl = u => /^https?:\/\//i.test(String(u || '').trim()) ? String(u).trim() : '';
const num = (v, d = 0) => { const n = Number(v); return Number.isFinite(n) ? n : d; };
const LRI = '\u2066', PDI = '\u2069';
const bidi = s => LRI + s + PDI;               // يمنع انقلاب الإشارة (+/−) داخل النص العربي
const signed = n => bidi((n > 0 ? '+' : '') + n);
const pn = v => { const n = num(v); return n < 0 ? bidi(String(n)) : String(n); };
const meetN = n => arN(n, ['اجتماع واحد', 'اجتماعين متتاليين', 'اجتماعات متتالية', 'اجتماعاً متتالياً']);
const uniq = a => [...new Set(a)];
const debounce = (fn, ms) => { let t; return (...a) => { clearTimeout(t); t = setTimeout(() => fn(...a), ms); }; };

/* ============================ الثوابت ============================ */
const ROLE = { superadmin: 'المديرة', admin: 'مشرف', member: 'عضو' };
const STATUS = {
  active: ['نشط', 'b-green'], watch: ['تحت المراقبة', 'b-orange'], low: ['منخفض النشاط', 'b-gold'],
  inactive: ['خامل', 'b-gray'], suspended: ['موقوف مؤقتاً', 'b-violet'], excluded: ['مستبعد', 'b-red'], withdrawn: ['منسحب', 'b-gray']
};
const TSTATUS = {
  new: ['جديدة', 'b-blue'], progress: ['قيد التنفيذ', 'b-royal'], review: ['بانتظار المراجعة', 'b-gold'],
  done: ['مكتملة', 'b-green'], returned: ['معادة للتعديل', 'b-orange'], late: ['متأخرة', 'b-red'], cancelled: ['ملغاة', 'b-gray']
};
const PRIORITY = { low: ['منخفضة', 'b-gray'], normal: ['عادية', 'b-blue'], high: ['عالية', 'b-orange'], urgent: ['عاجلة', 'b-red'] };
const ATT = {
  present: ['حاضر', 'b-green'], late: ['متأخر', 'b-orange'], absent: ['غائب', 'b-red'],
  excused: ['معتذر (عذر مقبول)', 'b-blue'], pending: ['لم يُسجَّل بعد', 'b-gray']
};
const LEVEL = {
  active: ['نشط', 'b-green'], medium: ['متوسط النشاط', 'b-royal'], low: ['منخفض النشاط', 'b-gold'],
  inactive: ['خامل', 'b-red'], new: ['عضو جديد', 'b-violet'], na: ['—', 'b-gray']
};
const LEVEL_ORDER = { active: 4, medium: 3, new: 2.5, low: 2, inactive: 1, na: 0 };
const PERMS = {
  tasks: 'إدارة المهام (إنشاء وتعديل)', review: 'اعتماد المهام المكتملة', attendance: 'إدارة الاجتماعات وتسجيل الحضور',
  points: 'تسجيل النقاط', evaluate: 'تقييم الأعضاء', notes: 'إضافة الملاحظات والتقارير', reports: 'الاطلاع على التقارير'
};
const DECISION = {
  warning: ['إنذار', 'b-orange'], final_warning: ['إنذار نهائي', 'b-red'], watch: ['وضع تحت المراقبة', 'b-orange'],
  extra_chance: ['منح فرصة إضافية', 'b-blue'], excuse_accepted: ['قبول العذر', 'b-blue'], suspend: ['إيقاف مؤقت (تجميد)', 'b-violet'],
  exclude: ['إقصاء واستبدال', 'b-red'], reinstate: ['إعادة تفعيل العضوية', 'b-green'], withdraw: ['تسجيل انسحاب', 'b-gray']
};
const ALERT_TYPE = { absence: ['غياب متتالٍ', 'b-red'], review_candidate: ['خمول مستمر — مراجعة إدارية', 'b-orange'] };
const ACTIONS = {
  setup: 'إعداد النظام', member_add: 'إضافة عضو', member_edit: 'تعديل بيانات عضو', member_delete: 'حذف عضو',
  account_disable: 'إيقاف حساب', account_enable: 'تفعيل حساب', role_change: 'تغيير الدور والصلاحيات',
  points_add: 'إضافة نقاط', points_deduct: 'خصم نقاط', attendance: 'تسجيل الحضور والغياب',
  meeting_create: 'إنشاء اجتماع', meeting_edit: 'تعديل اجتماع', meeting_delete: 'حذف اجتماع', meeting_notes: 'محضر اجتماع',
  task_create: 'إنشاء مهمة', task_edit: 'تعديل مهمة', task_delete: 'حذف مهمة', task_approve: 'اعتماد مهمة',
  task_return: 'إعادة مهمة للتعديل', task_submit: 'إرسال مهمة للمراجعة', task_start: 'بدء تنفيذ مهمة', task_cancel: 'إلغاء مهمة',
  evaluation: 'تقييم أداء', note: 'ملاحظة / تقرير', decision: 'قرار إداري', alert_absence: 'تنبيه غياب متتالٍ',
  status_auto: 'تحديث تلقائي للحالات', settings: 'تعديل إعدادات النظام', password: 'تغيير كلمة المرور',
  password_reset: 'إرسال رابط إعادة تعيين كلمة المرور', backup: 'تنزيل نسخة احتياطية', profile: 'تحديث الملف الشخصي', replacement: 'تعيين بديل'
};
const EVAL_CRITERIA = [
  ['commitment', 'الالتزام والانضباط'], ['quality', 'جودة العمل والإنجاز'], ['initiative', 'المبادرة والتفاعل'],
  ['teamwork', 'التعاون مع الفريق'], ['punctuality', 'الالتزام بالمواعيد']
];
const NOTE_KIND = { note: ['ملاحظة', 'b-blue'], report: ['تقرير', 'b-royal'], praise: ['إشادة', 'b-green'], caution: ['تنبيه', 'b-orange'] };

const DEFAULTS = {
  departments: ['التصميم والمواد البصرية', 'التصوير والتوثيق', 'كتابة المحتوى', 'التغطيات الإعلامية', 'إدارة منصات التواصل', 'تنظيم الفعاليات'],
  activities: [
    { key: 'meeting', label: 'حضور الاجتماعات', points: 5 },
    { key: 'punctual', label: 'الالتزام بالمواعيد', points: 3 },
    { key: 'task', label: 'إنجاز المهام المطلوبة', points: 10 },
    { key: 'coverage', label: 'المشاركة في التغطيات الإعلامية', points: 8 },
    { key: 'design', label: 'تصميم المنشورات والمواد البصرية', points: 8 },
    { key: 'writing', label: 'كتابة المحتوى والتقارير', points: 6 },
    { key: 'photo', label: 'التصوير والتوثيق', points: 6 },
    { key: 'events', label: 'المشاركة في تنظيم الفعاليات', points: 8 },
    { key: 'initiative', label: 'تقديم المبادرات والأفكار', points: 5 },
    { key: 'teamwork', label: 'التعاون مع بقية أعضاء الإدارة', points: 4 },
    { key: 'positive', label: 'التفاعل الإيجابي والمساهمة في تطوير العمل', points: 4 },
    { key: 'penalty', label: 'خصم إداري (مخالفة)', points: -5 }
  ],
  attendancePoints: { present: 5, late: 2, absent: -5, excused: 0 },
  taskLatePenalty: 3,
  dueSoonDays: 2,
  levels: { active: 80, medium: 50, low: 30 },
  periodDays: 30,
  graceDays: 14,
  autoStatus: true,
  consecutiveAbsences: 2,
  inactiveReviewDays: 30,
  evaluationEveryDays: 30
};
const DEFAULT_BRAND = { orgName: 'الاتحاد العام لطلبة جامعة الزاوية', unit: 'إدارة الإعلام والتواصل', logo: '' };
const DEFAULT_LOGO = LOGOS.emblemWhite;

/* ============================ الحالة ============================ */
const S = {
  authUser: null, me: null, superUid: null, settings: mergeSettings({}), branding: { ...DEFAULT_BRAND },
  users: [], tasks: [], meetings: [], attendance: [], points: [], evaluations: [], notes: [], decisions: [], alerts: [], notifs: [],
  logs: [], loginLogs: [], unsub: [], route: { name: '', params: [] }, ui: {}, settingUp: false
};
function mergeSettings(s) {
  s = s || {};
  const d = JSON.parse(JSON.stringify(DEFAULTS));
  const out = { ...d, ...s };
  out.attendancePoints = { ...d.attendancePoints, ...(s.attendancePoints || {}) };
  out.levels = { ...d.levels, ...(s.levels || {}) };
  if (!Array.isArray(out.departments)) out.departments = d.departments;
  if (!Array.isArray(out.activities) || !out.activities.length) out.activities = d.activities;
  return out;
}

/* ============================ الأيقونات ============================ */
const IC = {
  home: '<rect x="3" y="3" width="7" height="9" rx="1"/><rect x="14" y="3" width="7" height="5" rx="1"/><rect x="14" y="12" width="7" height="9" rx="1"/><rect x="3" y="16" width="7" height="5" rx="1"/>',
  users: '<path d="M16 21v-2a4 4 0 0 0-4-4H6a4 4 0 0 0-4 4v2"/><circle cx="9" cy="7" r="4"/><path d="M22 21v-2a4 4 0 0 0-3-3.87"/><path d="M16 3.13a4 4 0 0 1 0 7.75"/>',
  user: '<path d="M19 21v-2a4 4 0 0 0-4-4H9a4 4 0 0 0-4 4v2"/><circle cx="12" cy="7" r="4"/>',
  tasks: '<rect x="8" y="2" width="8" height="4" rx="1"/><path d="M16 4h2a2 2 0 0 1 2 2v14a2 2 0 0 1-2 2H6a2 2 0 0 1-2-2V6a2 2 0 0 1 2-2h2"/><path d="m9 14 2 2 4-4"/>',
  calendar: '<rect x="3" y="4" width="18" height="18" rx="2"/><path d="M16 2v4M8 2v4M3 10h18"/>',
  star: '<polygon points="12 2 15.09 8.26 22 9.27 17 14.14 18.18 21.02 12 17.77 5.82 21.02 7 14.14 2 9.27 8.91 8.26 12 2"/>',
  award: '<circle cx="12" cy="8" r="6"/><path d="M15.477 12.89 17 22l-5-3-5 3 1.523-9.11"/>',
  bell: '<path d="M6 8a6 6 0 0 1 12 0c0 7 3 9 3 9H3s3-2 3-9"/><path d="M10.3 21a1.94 1.94 0 0 0 3.4 0"/>',
  chart: '<path d="M3 3v18h18"/><path d="M18 17V9M13 17V5M8 17v-3"/>',
  log: '<path d="M3 12a9 9 0 1 0 9-9 9.75 9.75 0 0 0-6.74 2.74L3 8"/><path d="M3 3v5h5"/><path d="M12 7v5l4 2"/>',
  settings: '<path d="M12.22 2h-.44a2 2 0 0 0-2 2v.18a2 2 0 0 1-1 1.73l-.43.25a2 2 0 0 1-2 0l-.15-.08a2 2 0 0 0-2.73.73l-.22.38a2 2 0 0 0 .73 2.73l.15.1a2 2 0 0 1 1 1.72v.51a2 2 0 0 1-1 1.74l-.15.09a2 2 0 0 0-.73 2.73l.22.38a2 2 0 0 0 2.73.73l.15-.08a2 2 0 0 1 2 0l.43.25a2 2 0 0 1 1 1.73V20a2 2 0 0 0 2 2h.44a2 2 0 0 0 2-2v-.18a2 2 0 0 1 1-1.73l.43-.25a2 2 0 0 1 2 0l.15.08a2 2 0 0 0 2.73-.73l.22-.39a2 2 0 0 0-.73-2.73l-.15-.08a2 2 0 0 1-1-1.74v-.5a2 2 0 0 1 1-1.74l.15-.09a2 2 0 0 0 .73-2.73l-.22-.38a2 2 0 0 0-2.73-.73l-.15.08a2 2 0 0 1-2 0l-.43-.25a2 2 0 0 1-1-1.73V4a2 2 0 0 0-2-2z"/><circle cx="12" cy="12" r="3"/>',
  shield: '<path d="M12 22s8-4 8-10V5l-8-3-8 3v7c0 6 8 10 8 10"/><path d="M12 8v4M12 16h.01"/>',
  logout: '<path d="M9 21H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h4"/><path d="m16 17 5-5-5-5"/><path d="M21 12H9"/>',
  plus: '<path d="M12 5v14M5 12h14"/>', minus: '<path d="M5 12h14"/>',
  search: '<circle cx="11" cy="11" r="8"/><path d="m21 21-4.3-4.3"/>',
  menu: '<path d="M4 6h16M4 12h16M4 18h16"/>', x: '<path d="M18 6 6 18M6 6l12 12"/>',
  edit: '<path d="M17 3a2.85 2.83 0 1 1 4 4L7.5 20.5 2 22l1.5-5.5Z"/>',
  trash: '<path d="M3 6h18M19 6v14a2 2 0 0 1-2 2H7a2 2 0 0 1-2-2V6M8 6V4a2 2 0 0 1 2-2h4a2 2 0 0 1 2 2v2"/>',
  check: '<path d="M20 6 9 17l-5-5"/>', clock: '<circle cx="12" cy="12" r="10"/><path d="M12 6v6l4 2"/>',
  alert: '<path d="m21.73 18-8-14a2 2 0 0 0-3.48 0l-8 14A2 2 0 0 0 4 21h16a2 2 0 0 0 1.73-3"/><path d="M12 9v4M12 17h.01"/>',
  info: '<circle cx="12" cy="12" r="10"/><path d="M12 16v-4M12 8h.01"/>',
  eye: '<path d="M2 12s3-7 10-7 10 7 10 7-3 7-10 7-10-7-10-7Z"/><circle cx="12" cy="12" r="3"/>',
  eyeoff: '<path d="M9.88 9.88a3 3 0 1 0 4.24 4.24"/><path d="M10.73 5.08A10.43 10.43 0 0 1 12 5c7 0 10 7 10 7a13.16 13.16 0 0 1-1.67 2.68"/><path d="M6.61 6.61A13.526 13.526 0 0 0 2 12s3 7 10 7a9.74 9.74 0 0 0 5.39-1.61"/><path d="M2 2l20 20"/>',
  send: '<path d="m22 2-7 20-4-9-9-4Z"/><path d="M22 2 11 13"/>',
  link: '<path d="M10 13a5 5 0 0 0 7.54.54l3-3a5 5 0 0 0-7.07-7.07l-1.72 1.71"/><path d="M14 11a5 5 0 0 0-7.54-.54l-3 3a5 5 0 0 0 7.07 7.07l1.71-1.71"/>',
  download: '<path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"/><path d="m7 10 5 5 5-5"/><path d="M12 15V3"/>',
  file: '<path d="M14.5 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V7.5L14.5 2z"/><path d="M14 2v6h6"/><path d="M16 13H8M16 17H8M10 9H8"/>',
  trend: '<path d="m22 7-8.5 8.5-5-5L2 17"/><path d="M16 7h6v6"/>',
  trendDown: '<path d="m22 17-8.5-8.5-5 5L2 7"/><path d="M16 17h6v-6"/>',
  gavel: '<path d="m14 13-7.5 7.5a2.12 2.12 0 0 1-3-3L11 10"/><path d="m16 16 6-6M8 8l6-6M9 7l8 8M21 11l-8-8"/>',
  key: '<circle cx="7.5" cy="15.5" r="5.5"/><path d="m21 2-9.6 9.6M15.5 7.5l3 3L22 7l-3-3"/>',
  refresh: '<path d="M3 12a9 9 0 0 1 9-9 9.75 9.75 0 0 1 6.74 2.74L21 8"/><path d="M21 3v5h-5"/><path d="M21 12a9 9 0 0 1-9 9 9.75 9.75 0 0 1-6.74-2.74L3 16"/><path d="M8 16H3v5"/>',
  lock: '<rect x="3" y="11" width="18" height="11" rx="2"/><path d="M7 11V7a5 5 0 0 1 10 0v4"/>',
  ban: '<circle cx="12" cy="12" r="10"/><path d="m4.9 4.9 14.2 14.2"/>',
  userPlus: '<path d="M16 21v-2a4 4 0 0 0-4-4H6a4 4 0 0 0-4 4v2"/><circle cx="9" cy="7" r="4"/><path d="M19 8v6M22 11h-6"/>',
  userX: '<path d="M16 21v-2a4 4 0 0 0-4-4H6a4 4 0 0 0-4 4v2"/><circle cx="9" cy="7" r="4"/><path d="m17 8 5 5M22 8l-5 5"/>',
  message: '<path d="M21 15a2 2 0 0 1-2 2H7l-4 4V5a2 2 0 0 1 2-2h14a2 2 0 0 1 2 2z"/>',
  image: '<rect x="3" y="3" width="18" height="18" rx="2"/><circle cx="9" cy="9" r="2"/><path d="m21 15-3.09-3.09a2 2 0 0 0-2.82 0L6 21"/>',
  flag: '<path d="M4 15s1-1 4-1 5 2 8 2 4-1 4-1V3s-1 1-4 1-5-2-8-2-4 1-4 1z"/><path d="M4 22v-7"/>',
  zap: '<polygon points="13 2 3 14 12 14 11 22 21 10 12 10 13 2"/>',
  printer: '<path d="M6 9V2h12v7"/><path d="M6 18H4a2 2 0 0 1-2-2v-5a2 2 0 0 1 2-2h16a2 2 0 0 1 2 2v5a2 2 0 0 1-2 2h-2"/><rect x="6" y="14" width="12" height="8"/>',
  sheet: '<rect x="3" y="3" width="18" height="18" rx="2"/><path d="M3 9h18M3 15h18M9 3v18"/>',
  target: '<circle cx="12" cy="12" r="10"/><circle cx="12" cy="12" r="6"/><circle cx="12" cy="12" r="2"/>',
  percent: '<path d="M19 5 5 19"/><circle cx="6.5" cy="6.5" r="2.5"/><circle cx="17.5" cy="17.5" r="2.5"/>',
  undo: '<path d="M3 7v6h6"/><path d="M21 17a9 9 0 0 0-9-9 9 9 0 0 0-6 2.3L3 13"/>',
  play: '<polygon points="6 3 20 12 6 21 6 3"/>',
  save: '<path d="M19 21H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h11l5 5v11a2 2 0 0 1-2 2z"/><path d="M17 21v-8H7v8M7 3v5h8"/>',
  database: '<ellipse cx="12" cy="5" rx="9" ry="3"/><path d="M3 5v14a9 3 0 0 0 18 0V5"/><path d="M3 12a9 3 0 0 0 18 0"/>',
  swap: '<path d="m17 2 4 4-4 4"/><path d="M3 11v-1a4 4 0 0 1 4-4h14"/><path d="m7 22-4-4 4-4"/><path d="M21 13v1a4 4 0 0 1-4 4H3"/>',
  mail: '<rect x="2" y="4" width="20" height="16" rx="2"/><path d="m22 7-10 5L2 7"/>',
  briefcase: '<rect x="2" y="7" width="20" height="14" rx="2"/><path d="M16 21V5a2 2 0 0 0-2-2h-4a2 2 0 0 0-2 2v16"/>',
  building: '<rect x="4" y="2" width="16" height="20" rx="2"/><path d="M9 22v-4h6v4M8 6h.01M16 6h.01M12 6h.01M12 10h.01M12 14h.01M16 10h.01M16 14h.01M8 10h.01M8 14h.01"/>'
};
const icon = (n, cls = '') => `<svg class="${cls}" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">${IC[n] || ''}</svg>`;

/* ============================ عناصر الواجهة ============================ */
const badge = (map, key, extra = '') => { const [t, c] = map[key] || [key || '—', 'b-gray']; return `<span class="badge ${c} ${extra}">${esc(t)}</span>`; };
const initials = n => String(n || '?').trim().split(/\s+/).slice(0, 2).map(w => w[0]).join('');
const avatar = (u, size = '') => `<span class="avatar ${size}">${u?.photoURL ? `<img src="${esc(u.photoURL)}" alt="">` : esc(initials(u?.name))}</span>`;
const person = (u, sub) => `<div class="person">${avatar(u)}<div style="min-width:0"><b>${esc(u?.name || 'عضو محذوف')}</b><small>${esc(sub ?? (u?.title || ROLE[u?.role] || ''))}</small></div></div>`;
const pctBar = (v, cls = '') => v == null ? '<span class="muted">—</span>' : `<div class="pct"><div class="progress ${cls}"><i style="width:${Math.max(0, Math.min(100, v))}%"></i></div><span class="num">${v}%</span></div>`;
const emptyBox = (ic, t, d = '') => `<div class="empty">${icon(ic)}<b>${t}</b>${d ? `<div class="small">${d}</div>` : ''}</div>`;
const opts = (pairs, sel) => pairs.map(([v, l]) => `<option value="${esc(v)}" ${String(v) === String(sel ?? '') ? 'selected' : ''}>${esc(l)}</option>`).join('');
const td = (l, h, c = '') => `<td data-l="${esc(l)}" class="${c}">${h}</td>`;
const tableWrap = (heads, body, emptyHtml = '') => body ? `<div class="table-wrap"><table class="tbl stackable"><thead><tr>${heads.map(h => `<th>${h}</th>`).join('')}</tr></thead><tbody>${body}</tbody></table></div>` : emptyHtml;
const ptsHtml = n => `<span class="num ${n > 0 ? 'pos' : n < 0 ? 'neg' : ''}" style="font-weight:800">${signed(n)}</span>`;
const stars = v => v ? `<span class="star-static" title="${v}/5">${'★'.repeat(Math.round(v))}${'☆'.repeat(5 - Math.round(v))}</span> <span class="small muted num">${(+v).toFixed(1)}</span>` : '<span class="muted">—</span>';
const stat = (label, val, ic, color, hint = '', href = '') => `<${href ? `a href="${href}"` : 'div'} class="stat" style="--c:${color}"><div class="lbl">${icon(ic)}${label}</div><div class="val num">${val}</div>${hint ? `<div class="hint">${hint}</div>` : ''}</${href ? 'a' : 'div'}>`;
const field = (label, input, { req = false, help = '', full = false } = {}) => `<div class="field ${full ? 'full' : ''}"><label>${label}${req ? ' <span class="req">*</span>' : ''}</label>${input}${help ? `<div class="help">${help}</div>` : ''}</div>`;
const alertBox = (type, html) => `<div class="alert-box ${type}">${icon(type === 'err' ? 'alert' : type === 'warn' ? 'alert' : type === 'ok' ? 'check' : 'info')}<div>${html}</div></div>`;

function toast(msg, type = '') {
  const box = $('#toasts'); while (box.children.length >= 4) box.firstElementChild.remove();
  const el = document.createElement('div');
  el.className = `toast ${type}`; el.textContent = msg;
  $('#toasts').appendChild(el);
  setTimeout(() => { el.style.transition = '.3s'; el.style.opacity = '0'; setTimeout(() => el.remove(), 300); }, type === 'err' ? 6000 : 3800);
}

function openModal({ title, body, foot = '', size = '', onClose } = {}) {
  const ov = document.createElement('div');
  ov.className = 'overlay';
  ov.innerHTML = `<div class="modal ${size}" role="dialog" aria-modal="true"><div class="modal-head"><h3>${title}</h3><button class="icon-btn" type="button" data-close aria-label="إغلاق">${icon('x')}</button></div><div class="modal-body">${body}</div>${foot ? `<div class="modal-foot">${foot}</div>` : ''}</div>`;
  let down = false;
  ov.addEventListener('mousedown', e => { down = e.target === ov; });
  ov.addEventListener('click', e => { if (e.target.closest('[data-close]') || (e.target === ov && down)) close(); });
  function close() { if (!ov.isConnected) return; ov.remove(); onClose?.(); }
  ov.close = close;
  $('#modals').appendChild(ov);
  setTimeout(() => ov.querySelector('[autofocus]')?.focus(), 60);
  return ov;
}
document.addEventListener('keydown', e => { if (e.key === 'Escape') { const top = $('#modals')?.lastElementChild; if (top) top.close(); else closePanel(); } });

function confirmDialog(text, { title = 'تأكيد', ok = 'تأكيد', danger = false } = {}) {
  return new Promise(res => {
    let done = false;
    const m = openModal({
      title, size: 'sm', body: `<div style="margin:0">${text}</div>`,
      foot: `<button class="btn ${danger ? 'danger' : 'gold'}" data-ok>${ok}</button><button class="btn ghost" data-close>إلغاء</button>`,
      onClose: () => { if (!done) res(false); }
    });
    m.querySelector('[data-ok]').onclick = () => { done = true; m.close(); res(true); };
  });
}

function formObj(form) {
  const o = {};
  for (const el of form.elements) {
    if (!el.name || el.disabled) continue;
    if (el.type === 'checkbox') { if (el.name.endsWith('[]')) { (o[el.name.slice(0, -2)] ||= []); if (el.checked) o[el.name.slice(0, -2)].push(el.value); } else o[el.name] = el.checked; }
    else if (el.type === 'radio') { if (el.checked) o[el.name] = el.value; }
    else if (el.type !== 'file') o[el.name] = el.value;
  }
  return o;
}
async function busy(btn, fn) {
  if (!btn) return fn();
  btn.classList.add('busy'); btn.disabled = true;
  try { return await fn(); } finally { btn.classList.remove('busy'); btn.disabled = false; }
}
function errMsg(e) {
  const c = e?.code || '';
  const M = {
    'auth/invalid-credential': 'اسم المستخدم أو كلمة المرور غير صحيحة', 'auth/wrong-password': 'كلمة المرور غير صحيحة',
    'auth/user-not-found': 'المستخدم غير موجود', 'auth/invalid-email': 'البريد الإلكتروني غير صالح',
    'auth/email-already-in-use': 'هذا البريد مستخدم لحساب آخر', 'auth/weak-password': 'كلمة المرور ضعيفة (6 أحرف على الأقل)',
    'auth/too-many-requests': 'محاولات كثيرة متتالية، حاول بعد قليل', 'auth/network-request-failed': 'تعذّر الاتصال بالإنترنت',
    'auth/requires-recent-login': 'لأسباب أمنية سجّل الخروج ثم الدخول من جديد وأعد المحاولة', 'auth/user-disabled': 'هذا الحساب موقوف',
    'auth/operation-not-allowed': 'فعّل تسجيل الدخول بالبريد وكلمة المرور من Firebase ← Authentication ← Sign-in method',
    'auth/missing-password': 'أدخل كلمة المرور', 'auth/invalid-api-key': 'إعدادات Firebase غير صحيحة (apiKey)',
    'permission-denied': 'ليست لديك صلاحية لهذه العملية (أو أن قواعد الأمان لم تُنشر بعد)',
    'unavailable': 'الخدمة غير متاحة حالياً، تحقق من الاتصال', 'failed-precondition': 'العملية غير متاحة حالياً'
  };
  return M[c] || M[String(c).replace('firestore/', '')] || e?.message || 'حدث خطأ غير متوقع';
}
const fail = msg => { const e = new Error(msg); e.userFacing = true; throw e; };

function readImage(file, max = 320, type = 'image/jpeg', quality = .82) {
  return new Promise((res, rej) => {
    if (!file || !/^image\//.test(file.type)) return rej(new Error('الملف المختار ليس صورة'));
    const fr = new FileReader();
    fr.onload = () => {
      const img = new Image();
      img.onload = () => {
        const s = Math.min(1, max / Math.max(img.width || max, img.height || max));
        const c = document.createElement('canvas');
        c.width = Math.max(1, Math.round((img.width || max) * s)); c.height = Math.max(1, Math.round((img.height || max) * s));
        const ctx = c.getContext('2d');
        if (type === 'image/jpeg') { ctx.fillStyle = '#fff'; ctx.fillRect(0, 0, c.width, c.height); }
        ctx.drawImage(img, 0, 0, c.width, c.height);
        res(c.toDataURL(type, quality));
      };
      img.onerror = () => rej(new Error('تعذّر قراءة الصورة'));
      img.src = fr.result;
    };
    fr.onerror = () => rej(new Error('تعذّر قراءة الملف'));
    fr.readAsDataURL(file);
  });
}
function download(name, content, mime) {
  const blob = content instanceof Blob ? content : new Blob([content], { type: mime });
  const a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = name;
  document.body.appendChild(a); a.click(); setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 1000);
}

/* ============================ Firebase ============================ */
let fbApp, auth, db;
const C = name => collection(db, name);
const D = (name, id) => doc(db, name, id);
const snapList = snap => snap.docs.map(d => ({ id: d.id, ...d.data({ serverTimestamps: 'estimate' }) }));
async function getCol(name, ...cons) { return snapList(await getDocs(cons.length ? query(C(name), ...cons) : C(name))); }
async function getOne(name, id) { const s = await getDoc(D(name, id)); return s.exists() ? { id: s.id, ...s.data() } : null; }

// دفعة كتابة: تُرسَل العمليات على دفعات صغيرة (15 عملية) حتى لا تتجاوز قواعد الأمان حد الـ 20 قراءة لكل دفعة.
// العمليات المترابطة (سجل النقاط + رصيد العضو) تبقى دائماً في نفس الدفعة.
function newBatch(chunk = 15) {
  const groups = []; let cur = null;
  const push = f => { if (cur) cur.push(f); else groups.push([f]); };
  return {
    set(ref, data, o) { push(b => o ? b.set(ref, data, o) : b.set(ref, data)); return ref; },
    update(ref, data) { push(b => b.update(ref, data)); return ref; },
    delete(ref) { push(b => b.delete(ref)); return ref; },
    together(fn) { cur = []; try { fn(); } finally { if (cur.length) groups.push(cur); cur = null; } },
    get size() { return groups.reduce((n, g) => n + g.length, 0); },
    async commit() {
      let b = null, n = 0;
      for (const g of groups) {
        if (b && n + g.length > chunk) { await b.commit(); b = null; n = 0; }
        b ||= writeBatch(db); g.forEach(f => f(b)); n += g.length;
      }
      if (b) await b.commit();
    }
  };
}
function addLog(b, action, details = '', target = null) {
  b.set(doc(C('logs')), {
    action, details: String(details).slice(0, 900), targetId: target?.id || null, targetName: target?.name || null,
    byId: S.me.id, byName: S.me.name, byRole: S.me.role, createdAt: serverTimestamp()
  });
}
function notify(b, userId, type, title, body = '', link = '') {
  if (!userId) return;
  b.set(doc(C('notifications')), { userId, type, title, body: String(body).slice(0, 1200), link, read: false, byName: S.me?.name || 'النظام', createdAt: serverTimestamp() });
}
// إضافة/خصم نقاط مع سجل كامل (السبب، التاريخ، المسؤول، الرصيد بعد العملية)
function addPoints(b, user, amount, category, reason, ref = {}) {
  amount = Math.round(num(amount));
  if (!amount || !user) return null;
  const cur = num(user.points);
  const entry = {
    userId: user.id, userName: user.name, amount, category, reason: String(reason).slice(0, 500),
    refType: ref.type || null, refId: ref.id || null, byId: S.me.id, byName: S.me.name, balanceAfter: cur + amount, createdAt: serverTimestamp()
  };
  b.together(() => { b.set(doc(C('pointsLog')), entry); b.update(D('users', user.id), { points: increment(amount) }); });
  user.points = cur + amount;
  return entry;
}

/* ============================ الصلاحيات ============================ */
const isSuper = () => S.me?.role === 'superadmin';
const isStaff = () => S.me?.role === 'superadmin' || S.me?.role === 'admin';
const can = p => isSuper() || (S.me?.role === 'admin' && S.me?.perms?.[p] === true);
const deptOk = d => isSuper() || !S.me?.perms?.taskDept || S.me.perms.taskDept === d;
const notSelf = uid => isSuper() || uid !== S.me?.id;
const canEditTask = t => can('tasks') && deptOk(t.department || '');
const canReview = t => can('review') && deptOk(t.department || '') && notSelf(t.assigneeId);

/* ============================ الحسابات ============================ */
const members = () => S.users.filter(u => u.role !== 'superadmin');
const currentMembers = () => members().filter(u => !['excluded', 'withdrawn'].includes(u.status));
const workingMembers = () => members().filter(u => !['excluded', 'withdrawn', 'suspended'].includes(u.status) && !u.disabled);
const userById = id => S.users.find(u => u.id === id);
const nameOf = id => userById(id)?.name || '—';
const deptList = () => S.settings.departments || [];

function periodScore(uid, days = S.settings.periodDays, to = now()) {
  const from = to - num(days, 30) * DAY;
  let s = 0;
  for (const p of S.points) if (p.userId === uid) { const t = tms(p.createdAt); if (t >= from && t <= to) s += num(p.amount); }
  return s;
}
const inGrace = u => now() - tms(u.createdAt) < num(S.settings.graceDays) * DAY;
function levelFromScore(s) {
  const L = S.settings.levels;
  if (s > num(L.active)) return 'active';
  if (s >= num(L.medium)) return 'medium';
  if (s >= num(L.low)) return 'low';
  return 'inactive';
}
function levelOf(u) {
  if (!u || u.role === 'superadmin') return 'na';
  if (inGrace(u)) return 'new';
  return levelFromScore(periodScore(u.id));
}
function attOf(uid, from = 0, to = Infinity) {
  const c = { present: 0, late: 0, absent: 0, excused: 0, total: 0, invited: 0 };
  for (const a of S.attendance) {
    if (a.userId !== uid || !inRange(num(a.meetingDate), from, to)) continue;
    c.invited++;
    if (!a.status || a.status === 'pending') continue;
    c.total++; c[a.status] = (c[a.status] || 0) + 1;
  }
  const denom = c.total - c.excused;
  c.rate = denom > 0 ? Math.round((c.present + c.late) * 100 / denom) : null;
  return c;
}
const isOverdue = t => !!t.dueDate && ['new', 'progress', 'returned'].includes(t.status) && now() > endOfDay(t.dueDate);
const submittedLate = t => !!t.dueDate && !!t.submittedAt && tms(t.submittedAt) > endOfDay(t.dueDate);
const tStatus = t => isOverdue(t) ? 'late' : t.status;
function tasksOf(uid, from = 0, to = Infinity) {
  const all = S.tasks.filter(t => t.assigneeId === uid);
  const done = all.filter(t => t.status === 'done' && inRange(tms(t.approvedAt), from, to));
  const onTime = done.filter(t => !submittedLate(t)).length;
  return {
    all, done: done.length, doneList: done,
    current: all.filter(t => ['new', 'progress', 'returned', 'review'].includes(t.status) && !isOverdue(t)).length,
    overdue: all.filter(isOverdue).length, lateDone: done.length - onTime,
    onTimeRate: done.length ? Math.round(onTime * 100 / done.length) : null
  };
}
const evalsOf = uid => S.evaluations.filter(e => e.userId === uid).sort((a, b) => tms(b.createdAt) - tms(a.createdAt));
function avgEval(uid, from = 0, to = Infinity) {
  const l = S.evaluations.filter(e => e.userId === uid && inRange(tms(e.createdAt), from, to));
  return l.length ? l.reduce((a, e) => a + num(e.overall), 0) / l.length : null;
}
const needsEval = u => { const last = evalsOf(u.id)[0]; return now() - (last ? tms(last.createdAt) : tms(u.createdAt)) > num(S.settings.evaluationEveryDays, 30) * DAY; };
const warningsOf = uid => S.decisions.filter(d => d.userId === uid && ['warning', 'final_warning'].includes(d.type)).length;
function commitmentOf(uid) {
  const a = attOf(uid).rate, t = tasksOf(uid).onTimeRate;
  const v = [a, t].filter(x => x != null);
  return v.length ? Math.round(v.reduce((x, y) => x + y, 0) / v.length) : null;
}
function levelTarget(u) {
  const s = periodScore(u.id), L = S.settings.levels;
  if (s < num(L.low)) return { s, need: num(L.low) - s, to: 'منخفض النشاط' };
  if (s < num(L.medium)) return { s, need: num(L.medium) - s, to: 'متوسط النشاط' };
  if (s <= num(L.active)) return { s, need: num(L.active) + 1 - s, to: 'نشط' };
  return { s, need: 0, to: 'نشط' };
}


/* ============================ الهوية البصرية ============================ */
function setBranding(b) {
  S.branding = { ...DEFAULT_BRAND, ...(b || {}) };
  try { localStorage.setItem('zu_brand', JSON.stringify(S.branding)); } catch { }
  document.title = `${S.branding.unit} — ${S.branding.orgName}`;
  $$('[data-logo]').forEach(img => img.src = logoSrc());
  $$('[data-hero]').forEach(img => img.src = heroLogo());
}
const logoSrc = () => S.branding.logo || DEFAULT_LOGO;          // الشعار الأبيض للواجهة الداكنة
const heroLogo = () => S.branding.logo || LOGOS.fullWhite;        // الشعار الكامل لصفحة الدخول
const printLogo = () => S.branding.logo || LOGOS.fullColor;       // الشعار الملوّن للتقارير المطبوعة
function loadBrandCache() { try { const b = JSON.parse(localStorage.getItem('zu_brand') || 'null'); if (b) S.branding = { ...DEFAULT_BRAND, ...b }; } catch { } }

/* ============================ الإقلاع ============================ */
const appEl = () => $('#app');
function splash(msg = 'جارِ التحميل…') {
  appEl().innerHTML = `<div class="splash"><div><img data-logo src="${logoSrc()}" style="width:86px;height:86px;object-fit:contain;margin-bottom:14px" alt=""><div class="spinner"></div><p class="muted">${esc(msg)}</p></div></div>`;
}
function boot() {
  window.__zuReady = true;
  loadBrandCache();
  if (!CONFIG_READY) return renderConfigScreen();
  splash();
  try {
    fbApp = initializeApp(firebaseConfig);
    auth = getAuth(fbApp);
    db = getFirestore(fbApp);
  } catch (e) { console.error(e); return renderConfigScreen(errMsg(e)); }
  getDoc(D('public', 'branding')).then(s => { if (s.exists()) setBranding(s.data()); }).catch(() => { });
  onAuthStateChanged(auth, async user => {
    if (S.settingUp) return;
    teardown();
    S.authUser = user;
    if (!user) return showLoggedOut();
    try { await startSession(user); }
    catch (e) { console.error(e); S.ui.loginMsg = errMsg(e); await signOut(auth).catch(() => { }); }
  });
}
function teardown() {
  S.unsub.forEach(u => { try { u(); } catch { } });
  Object.assign(S, { unsub: [], me: null, users: [], tasks: [], meetings: [], attendance: [], points: [], evaluations: [], notes: [], decisions: [], alerts: [], notifs: [], logs: [], loginLogs: [] });
  S.ui = { loginMsg: S.ui.loginMsg };
  $('#modals').innerHTML = ''; closePanel();
}
async function showLoggedOut() {
  splash();
  try {
    const b = await getDoc(D('meta', 'bootstrap'));
    if (!b.exists()) return renderSetup();
    S.superUid = b.data().superadminUid;
  } catch (e) { console.warn(e); }
  renderLogin();
}

function listenCol(key, colName, ...cons) {
  return new Promise(resolve => {
    let first = true;
    const q = cons.length ? query(C(colName), ...cons) : C(colName);
    S.unsub.push(onSnapshot(q, snap => {
      S[key] = snapList(snap);
      if (first) { first = false; resolve(); } else scheduleRender();
    }, err => {
      console.error(colName, err);
      if (first) { first = false; S[key] = []; resolve(); }
      toast(`تعذّر تحميل (${colName}): ${errMsg(err)}`, 'err');
    }));
  });
}
function listenDoc(colName, id, onData) {
  return new Promise(resolve => {
    let first = true;
    S.unsub.push(onSnapshot(D(colName, id), s => {
      onData(s.exists() ? s.data({ serverTimestamps: 'estimate' }) : null, first);
      if (first) { first = false; resolve(); } else scheduleRender();
    }, err => { console.error(colName, err); if (first) { first = false; onData(null, true); resolve(); } }));
  });
}

async function startSession(user) {
  splash('جارِ تحميل بياناتك…');
  const prof = await getOne('users', user.uid);
  if (!prof) { S.ui.loginMsg = 'هذا الحساب غير مسجّل في النظام. تواصل مع مديرة الإدارة.'; return signOut(auth); }
  if (prof.disabled) { S.ui.loginMsg = 'تم إيقاف حسابك. تواصل مع مديرة الإدارة.'; return signOut(auth); }
  S.me = prof; S.ui.loginMsg = '';
  const uid = user.uid;
  const boot = await getOne('meta', 'bootstrap').catch(() => null);
  S.superUid = boot?.superadminUid || null;
  const role0 = prof.role;
  const ps = [
    listenDoc('settings', 'main', d => { S.settings = mergeSettings(d); }),
    listenDoc('public', 'branding', d => { if (d) setBranding(d); }),
    listenDoc('users', uid, (d, first) => {
      if (!d) return forceLogout('تم حذف حسابك من النظام.');
      if (d.disabled) return forceLogout('تم إيقاف حسابك. تواصل مع مديرة الإدارة.');
      S.me = { id: uid, ...d };
      if (!first && d.role !== role0) { toast('تم تغيير صلاحياتك، جارِ إعادة التحميل…', 'warn'); setTimeout(() => location.reload(), 1200); }
      if (!isStaff()) S.users = [S.me];
    }),
    listenCol('notifs', 'notifications', where('userId', '==', uid))
  ];
  if (prof.role === 'superadmin' || prof.role === 'admin') {
    ps.push(
      listenCol('users', 'users'), listenCol('tasks', 'tasks'), listenCol('meetings', 'meetings'),
      listenCol('attendance', 'attendance'), listenCol('points', 'pointsLog'), listenCol('evaluations', 'evaluations'),
      listenCol('notes', 'notes'), listenCol('decisions', 'decisions'), listenCol('alerts', 'alerts')
    );
  } else {
    ps.push(
      listenCol('tasks', 'tasks', where('assigneeId', '==', uid)),
      listenCol('attendance', 'attendance', where('userId', '==', uid)),
      listenCol('points', 'pointsLog', where('userId', '==', uid)),
      listenCol('evaluations', 'evaluations', where('userId', '==', uid)),
      listenCol('notes', 'notes', where('userId', '==', uid), where('visibleToMember', '==', true)),
      listenCol('decisions', 'decisions', where('userId', '==', uid))
    );
  }
  await Promise.all(ps);
  if (!S.me) return;
  if (!isStaff()) S.users = [S.me];
  updateDoc(D('users', uid), { lastSeen: now() }).catch(() => { });
  renderShell();
  route();
  if (isSuper()) setTimeout(() => runAutomation(false).catch(e => console.warn('automation', e)), 1500);
}
function forceLogout(msg) { S.ui.loginMsg = msg; signOut(auth).catch(() => { }); }

/* ============================ شاشة الإعداد / الدخول ============================ */
function renderConfigScreen(err = '') {
  appEl().innerHTML = `<div class="config-screen"><div class="card">
    <div class="row" style="margin-bottom:12px"><img src="${logoSrc()}" style="width:64px;height:64px" alt=""><div><h2 style="margin:0">مرحباً بك 👋</h2><div class="muted">بقيت خطوة واحدة: ربط الموقع بمشروع Firebase الخاص بالإدارة</div></div></div>
    ${err ? alertBox('err', esc(err)) : ''}
    <ol>
      <li>افتح <a href="https://console.firebase.google.com" target="_blank" rel="noopener">Firebase Console</a> وأنشئ مشروعاً جديداً.</li>
      <li>من <b>Authentication ← Sign-in method</b> فعّل <b>Email/Password</b>.</li>
      <li>من <b>Firestore Database</b> أنشئ قاعدة بيانات، ثم من تبويب <b>Rules</b> الصق محتوى ملف <code>firestore.rules</code> واضغط <b>Publish</b>.</li>
      <li>من <b>Project settings ← Your apps</b> أضف تطبيق ويب وانسخ كائن <code>firebaseConfig</code>.</li>
      <li>افتح ملف <code>index.html</code> وابحث عن <code>firebaseConfig</code> والصق القيم مكان <code>YOUR_...</code>.</li>
    </ol>
    <pre>const firebaseConfig = {
  apiKey: "AIza....",
  authDomain: "your-project.firebaseapp.com",
  projectId: "your-project",
  ...
};</pre>
    <p class="muted small">بعد الحفظ أعد تحميل الصفحة، وستظهر لك شاشة إنشاء حساب المديرة.</p>
  </div></div>`;
}
const authArt = () => `<div class="auth-art">
  <img class="hero-logo" data-hero src="${heroLogo()}" alt="${esc(S.branding.orgName)}">
  <h1>نظام <span>${esc(S.branding.unit)}</span></h1>
  <p>منصة داخلية لتنظيم العمل الإداري، توزيع المهام، متابعة الحضور، واحتساب نقاط الأداء والتفاعل لكل عضو.</p>
  <div class="auth-feats"><span>إدارة الأعضاء والأدوار</span><span>المهام والإنجازات</span><span>الحضور والغياب</span><span>نقاط الأداء</span><span>التقارير</span></div>
  <img class="uni-mark" src="${LOGOS.uniWhite}" alt="جامعة الزاوية">
</div>`;
const authMobileLogo = () => `<div class="auth-mobile-logo"><img class="hero-logo" data-hero src="${heroLogo()}" alt="${esc(S.branding.orgName)}"><b>${esc(S.branding.unit)}</b>${S.branding.logo ? `<span class="muted small">${esc(S.branding.orgName)}</span>` : ''}</div>`;
const pwInput = (name, ph = '', ac = 'current-password', extra = '') => `<div class="pw-wrap"><input class="input ltr" type="password" name="${name}" placeholder="${ph}" autocomplete="${ac}" ${extra}><button type="button" data-act="togglePw" tabindex="-1" aria-label="إظهار">${icon('eye')}</button></div>`;

function renderLogin() {
  const msg = S.ui.loginMsg;
  appEl().innerHTML = `<div class="auth">${authArt()}<div class="auth-form"><div class="auth-card">
    ${authMobileLogo()}
    <h2>تسجيل الدخول</h2>
    <p class="sub">أدخل اسم المستخدم أو البريد الإلكتروني وكلمة المرور</p>
    ${msg ? alertBox('warn', esc(msg)) + '<div style="height:14px"></div>' : ''}
    <form class="form" data-form="login" id="login-form" autocomplete="on">
      ${field('اسم المستخدم أو البريد الإلكتروني', `<input class="input ltr" name="identifier" required autocomplete="username" autofocus placeholder="username / name@email.com">`)}
      ${field('كلمة المرور', pwInput('password', '••••••••'))}
      <div id="login-err"></div>
      <button class="btn gold block" type="submit">${icon('lock')} دخول</button>
      <button class="btn ghost block" type="button" data-act="forgot">نسيت كلمة المرور؟</button>
    </form>
    <div class="ver" style="margin-top:22px">الإصدار ${APP_VERSION}</div>
  </div></div></div>`;
  S.ui.loginMsg = '';
}

function renderSetup() {
  appEl().innerHTML = `<div class="auth">${authArt()}<div class="auth-form"><div class="auth-card">
    ${authMobileLogo()}
    <h2>الإعداد الأول للنظام</h2>
    <p class="sub">أنشئ حساب <b class="gold">مديرة الإدارة</b> (صاحبة الصلاحيات الكاملة). هذه الخطوة تتم مرة واحدة فقط.</p>
    <form class="form" data-form="setup">
      ${field('الاسم الكامل', `<input class="input" name="name" required autofocus>`, { req: true })}
      ${field('اسم المستخدم', `<input class="input ltr" name="username" required pattern="[a-zA-Z0-9._\\-]{3,30}" placeholder="manager">`, { req: true, help: 'حروف لاتينية وأرقام فقط (3–30)' })}
      ${field('البريد الإلكتروني', `<input class="input ltr" type="email" name="email" required>`, { req: true })}
      ${field('كلمة المرور', pwInput('password', '', 'new-password', 'required minlength="6"'), { req: true })}
      ${field('تأكيد كلمة المرور', pwInput('password2', '', 'new-password', 'required minlength="6"'), { req: true })}
      <button class="btn gold block" type="submit">${icon('shield')} إنشاء حساب المديرة وبدء الاستخدام</button>
    </form>
  </div></div></div>`;
}

const FORMS = {}; const ACT = {}; const CHG = {}; const INP = {};

FORMS.login = async (f, d) => {
  const id = String(d.identifier || '').trim(); const pw = d.password || '';
  if (!id || !pw) fail('أدخل اسم المستخدم وكلمة المرور');
  const errBox = $('#login-err');
  if (errBox) errBox.innerHTML = '';
  try {
    let email = id;
    if (!id.includes('@')) {
      const m = await getOne('usernames', id.toLowerCase());
      if (!m) throw { code: 'auth/invalid-credential' };
      email = m.email;
    }
    const cred = await signInWithEmailAndPassword(auth, email, pw);
    logLogin(id, true, cred.user.uid);
  } catch (e) {
    logLogin(id, false);
    if (errBox) errBox.innerHTML = alertBox('err', esc(errMsg(e)));
  }
};
function logLogin(identifier, success, uid = null) {
  addDoc(C('loginLogs'), { identifier: String(identifier).slice(0, 120), success, uid, ua: navigator.userAgent.slice(0, 300), createdAt: serverTimestamp() }).catch(() => { });
}
ACT.forgot = () => {
  const m = openModal({
    title: 'استعادة كلمة المرور', size: 'sm',
    body: `<form class="form" data-form="forgot" id="forgot-form"><p class="muted" style="margin:0">أدخل اسم المستخدم أو البريد الإلكتروني، وسنرسل رابط إعادة تعيين كلمة المرور إلى البريد المسجّل.</p>${field('اسم المستخدم أو البريد', `<input class="input ltr" name="identifier" required autofocus>`)}</form>`,
    foot: `<button class="btn gold" type="submit" form="forgot-form">${icon('send')} إرسال الرابط</button><button class="btn ghost" data-close>إلغاء</button>`
  });
  return m;
};
FORMS.forgot = async (f, d) => {
  let email = String(d.identifier || '').trim();
  if (!email.includes('@')) { const m = await getOne('usernames', email.toLowerCase()); if (!m) fail('اسم المستخدم غير موجود'); email = m.email; }
  await sendPasswordResetEmail(auth, email);
  toast('تم إرسال رابط إعادة التعيين إلى بريدك (تحقق من البريد المزعج أيضاً)', 'ok');
  return true;
};
ACT.togglePw = el => { const i = el.parentElement.querySelector('input'); const show = i.type === 'password'; i.type = show ? 'text' : 'password'; el.innerHTML = icon(show ? 'eyeoff' : 'eye'); };

FORMS.setup = async (f, d) => {
  const name = d.name.trim(), username = d.username.trim().toLowerCase(), email = d.email.trim();
  if (!/^[a-z0-9._-]{3,30}$/.test(username)) fail('اسم المستخدم: 3–30 حرفاً لاتينياً أو أرقاماً');
  if (d.password !== d.password2) fail('كلمتا المرور غير متطابقتين');
  if (d.password.length < 6) fail('كلمة المرور 6 أحرف على الأقل');
  S.settingUp = true;
  try {
    let cred;
    try { cred = await createUserWithEmailAndPassword(auth, email, d.password); }
    catch (e) { if (e.code === 'auth/email-already-in-use') cred = await signInWithEmailAndPassword(auth, email, d.password); else throw e; }
    const uid = cred.user.uid;
    const b = writeBatch(db);
    b.set(D('meta', 'bootstrap'), { superadminUid: uid, createdAt: serverTimestamp() });
    b.set(D('users', uid), {
      name, username, email, role: 'superadmin', status: 'active', disabled: false, points: 0, perms: {},
      title: 'مديرة إدارة الإعلام والتواصل', responsibilities: 'الإشراف العام على الإدارة وأعضائها', department: '',
      adminId: 'MC-000', contact: '', specialty: '', photoURL: '', joinDate: startOfDay(now()), createdAt: serverTimestamp()
    });
    b.set(D('usernames', username), { uid, email });
    await b.commit();
    await setDoc(D('settings', 'main'), JSON.parse(JSON.stringify(DEFAULTS)));
    await setDoc(D('public', 'branding'), { ...S.branding });
    await addDoc(C('logs'), { action: 'setup', details: `إنشاء حساب المديرة: ${name}`, targetId: uid, targetName: name, byId: uid, byName: name, byRole: 'superadmin', createdAt: serverTimestamp() });
    S.settingUp = false;
    toast('تم إعداد النظام بنجاح. مرحباً بكِ!', 'ok');
    await startSession(cred.user);
  } catch (e) {
    S.settingUp = false;
    if (e.code === 'permission-denied') fail('رفضت قاعدة البيانات العملية: تأكد من نشر ملف firestore.rules في Firebase، أو أن النظام مُعدّ مسبقاً.');
    throw e;
  }
};

/* ============================ الهيكل والتنقل ============================ */
function renderShell() {
  appEl().innerHTML = `<div class="shell">
    <aside class="sidebar" id="sidebar">
      <div class="brand"><div class="logo"><img data-logo src="${logoSrc()}" alt=""></div><div style="min-width:0"><b>${esc(S.branding.unit)}</b><small>${esc(S.branding.orgName)}</small></div></div>
      <nav class="nav" id="nav"></nav>
      <div class="side-user" id="side-user"></div>
    </aside>
    <div class="backdrop" id="backdrop" data-act="menu"></div>
    <main class="main">
      <header class="topbar">
        <button class="icon-btn menu-btn" data-act="menu" aria-label="القائمة">${icon('menu')}</button>
        <h1 id="page-title"></h1>
        <div class="spacer"></div>
        <button class="icon-btn" id="bell" data-act="bell" aria-label="الإشعارات">${icon('bell')}<span class="dot hidden" id="bell-count"></span></button>
      </header>
      <div id="page"></div>
    </main>
  </div>`;
}
function navItems() {
  const unread = S.notifs.filter(n => !n.read).length;
  if (!isStaff()) {
    const open = S.tasks.filter(t => ['new', 'progress', 'returned'].includes(t.status)).length;
    return [['home', 'الرئيسية', 'home'], ['tasks', 'مهامي', 'tasks', open, 'gold'], ['meetings', 'اجتماعاتي', 'calendar'],
    ['points', 'نقاطي', 'award'], ['evaluations', 'تقييماتي وملاحظاتي', 'star'], ['notifications', 'الإشعارات', 'bell', unread], ['account', 'حسابي', 'key']];
  }
  const review = S.tasks.filter(t => t.status === 'review' && canReview(t)).length;
  const openAlerts = S.alerts.filter(a => a.status === 'open').length;
  const it = [['dashboard', 'لوحة التحكم', 'home'], ['members', 'الأعضاء', 'users'], ['tasks', 'المهام والإنجازات', 'tasks', review, 'gold'],
  ['meetings', 'الاجتماعات والحضور', 'calendar'], ['points', 'النقاط', 'award']];
  if (isSuper() || can('evaluate') || can('notes')) it.push(['evaluations', 'التقييمات والملاحظات', 'star']);
  if (isSuper()) it.push(['cases', 'الحالات والقرارات', 'gavel', openAlerts]);
  if (isSuper() || can('reports')) it.push(['reports', 'التقارير', 'chart']);
  if (isSuper()) it.push(['log', 'سجل العمليات', 'log'], ['settings', 'الإعدادات', 'settings']);
  if (!isSuper()) it.push([`member/${S.me.id}`, 'ملفي الشخصي', 'user']);
  it.push(['notifications', 'الإشعارات', 'bell', unread], ['account', 'حسابي', 'key']);
  return it;
}
function renderNav() {
  const nav = $('#nav'); if (!nav) return;
  const cur = [S.route.name, ...S.route.params].join('/');
  const items = navItems();
  const sep = isStaff() ? { members: 'الإدارة', evaluations: '', reports: 'المتابعة والتحكم', notifications: 'الحساب' } : {};
  nav.innerHTML = items.map(([path, label, ic, count, cls]) => {
    const active = cur === path || (path === S.route.name && !S.route.params.length) || (path === 'meetings' && S.route.name === 'meeting');
    const lbl = sep[path] ? `<div class="nav-label">${sep[path]}</div>` : '';
    return `${lbl}<a href="#/${path}" class="${active ? 'active' : ''}">${icon(ic)}<span>${label}</span>${count ? `<span class="count ${cls || ''}">${count}</span>` : ''}</a>`;
  }).join('');
  $('#side-user').innerHTML = `${avatar(S.me)}<div class="meta"><b>${esc(S.me.name)}</b><small>${esc(ROLE[S.me.role])}${S.me.title && S.me.role !== 'superadmin' ? ' · ' + esc(S.me.title) : ''}</small></div><button class="icon-btn" data-act="logout" title="تسجيل الخروج" aria-label="تسجيل الخروج">${icon('logout')}</button>`;
  if (!$('#app-ver')) $('#sidebar').insertAdjacentHTML('beforeend', `<div id="app-ver" class="ver">الإصدار ${APP_VERSION}</div>`);
}
function updateBadges() {
  const n = S.notifs.filter(x => !x.read).length;
  const el = $('#bell-count');
  if (el) { el.textContent = n > 99 ? '99+' : n; el.classList.toggle('hidden', !n); }
  renderNav();
  if ($('#notif-panel')) renderPanel();
}

const ROUTES = {};
function route() {
  if (!S.me || !$('#page')) return;
  const h = decodeURIComponent(location.hash.replace(/^#\/?/, ''));
  const [name, ...params] = h.split('/').filter(Boolean);
  let r = name || (isStaff() ? 'dashboard' : 'home');
  const def = ROUTES[r];
  if (!def || (def.guard && !def.guard(...params))) { r = isStaff() ? 'dashboard' : 'home'; if (name) history.replaceState(null, '', '#/' + r); }
  const changed = S.route.name !== r || S.route.params.join('/') !== params.join('/');
  S.route = { name: r, params: ROUTES[r] === def ? params : [] };
  renderPage();
  closeSidebar();
  if (changed) window.scrollTo(0, 0);
}
window.addEventListener('hashchange', route);
const go = path => { location.hash = '#/' + path; };
function renderPage() {
  const def = ROUTES[S.route.name]; const page = $('#page');
  if (!def || !page || !S.me) return;
  try {
    page.innerHTML = def.render(...S.route.params);
    const t = typeof def.title === 'function' ? def.title(...S.route.params) : def.title;
    $('#page-title').textContent = t; document.title = `${t} — ${S.branding.unit}`;
    def.after?.(...S.route.params);
  } catch (e) {
    console.error(e);
    page.innerHTML = `<div class="page">${alertBox('err', 'حدث خطأ أثناء عرض الصفحة: ' + esc(e.message))}</div>`;
  }
  updateBadges();
}
const scheduleRender = debounce(() => {
  if (!S.me || !$('#page')) return;
  if (ROUTES[S.route.name]?.live !== false) renderPage(); else updateBadges();
}, 120);
const pageHead = (title, sub = '', actions = '') => `<div class="page-head"><div><h2>${title}</h2>${sub ? `<p>${sub}</p>` : ''}</div>${actions ? `<div class="actions">${actions}</div>` : ''}</div>`;

ACT.menu = () => { $('#sidebar')?.classList.toggle('open'); $('#backdrop')?.classList.toggle('show'); };
function closeSidebar() { $('#sidebar')?.classList.remove('open'); $('#backdrop')?.classList.remove('show'); }
ACT.logout = async () => { if (await confirmDialog('هل تريد تسجيل الخروج؟', { ok: 'تسجيل الخروج' })) { location.hash = ''; await signOut(auth); } };
ACT.go = el => go(el.dataset.to);

/* ============================ الإشعارات ============================ */
const NOTIF_IC = {
  task_new: ['tasks', 'var(--royal-400)'], task_due: ['clock', 'var(--warning)'], task_overdue: ['alert', 'var(--danger)'],
  task_approved: ['check', 'var(--success)'], task_returned: ['undo', 'var(--warning)'], task_submitted: ['send', 'var(--gold)'],
  points: ['award', 'var(--gold)'], absence: ['calendar', 'var(--danger)'], absence_alert: ['alert', 'var(--danger)'], absence_alert_admin: ['alert', 'var(--danger)'],
  evaluation: ['star', 'var(--gold)'], note: ['message', 'var(--info)'], inactivity: ['trendDown', 'var(--danger)'], low_activity: ['trendDown', 'var(--warning)'],
  activity_up: ['trend', 'var(--success)'], role: ['shield', 'var(--violet)'], decision: ['gavel', 'var(--danger)'], meeting: ['calendar', 'var(--royal-400)'], welcome: ['zap', 'var(--gold)']
};
const sortedNotifs = () => [...S.notifs].sort((a, b) => tms(b.createdAt) - tms(a.createdAt));
const notifItem = n => { const [ic, col] = NOTIF_IC[n.type] || ['bell', 'var(--muted)']; return `<div class="notif ${n.read ? '' : 'unread'}" data-act="openNotif" data-id="${n.id}"><span class="ic" style="color:${col}">${icon(ic)}</span><div style="min-width:0;flex:1"><div class="t">${esc(n.title)}</div><p>${esc(n.body)}</p><time>${fmtRel(n.createdAt)}</time></div></div>`; };
function renderPanel() {
  const p = $('#notif-panel'); if (!p) return;
  const list = sortedNotifs().slice(0, 30);
  p.innerHTML = `<div class="head"><b>الإشعارات</b><div class="row" style="gap:6px"><button class="btn xs ghost" data-act="readAll">تعليم الكل كمقروء</button><button class="btn xs ghost" data-act="go" data-to="notifications">عرض الكل</button></div></div>
    <div class="list">${list.length ? list.map(notifItem).join('') : emptyBox('bell', 'لا توجد إشعارات')}</div>`;
}
ACT.bell = () => {
  if ($('#notif-panel')) return closePanel();
  const p = document.createElement('div'); p.className = 'notif-panel'; p.id = 'notif-panel';
  document.body.appendChild(p); renderPanel();
  setTimeout(() => document.addEventListener('click', outsidePanel), 0);
};
function outsidePanel(e) { if (!e.target.closest('#notif-panel') && !e.target.closest('#bell') && !e.target.closest('.overlay')) closePanel(); }
function closePanel() { $('#notif-panel')?.remove(); document.removeEventListener('click', outsidePanel); }
ACT.openNotif = async el => {
  const n = S.notifs.find(x => x.id === el.dataset.id); if (!n) return;
  if (!n.read) updateDoc(D('notifications', n.id), { read: true }).catch(() => { });
  closePanel();
  openModal({
    title: esc(n.title), size: 'sm',
    body: `<p style="margin-top:0;white-space:pre-wrap">${esc(n.body)}</p><div class="muted small">${fmtDateTime(n.createdAt)} · من: ${esc(n.byName || 'النظام')}</div>`,
    foot: `${n.link ? `<button class="btn gold" data-act="go" data-to="${esc(n.link)}" data-close>فتح</button>` : ''}<button class="btn ghost" data-close>إغلاق</button>`
  });
};
ACT.readAll = async () => {
  const un = S.notifs.filter(n => !n.read); if (!un.length) return;
  const b = newBatch(); un.forEach(n => b.update(D('notifications', n.id), { read: true })); await b.commit();
  toast('تم تعليم كل الإشعارات كمقروءة', 'ok');
};
ACT.delReadNotifs = async () => {
  const rd = S.notifs.filter(n => n.read); if (!rd.length) return toast('لا توجد إشعارات مقروءة');
  if (!await confirmDialog(`حذف ${rd.length} إشعاراً مقروءاً؟`, { danger: true, ok: 'حذف' })) return;
  const b = newBatch(); rd.forEach(n => b.delete(D('notifications', n.id))); await b.commit();
};
ROUTES.notifications = {
  title: 'الإشعارات',
  render() {
    const f = S.ui.nf ||= 'all';
    const list = sortedNotifs().filter(n => f === 'all' || !n.read);
    return `<div class="page">${pageHead('مركز الإشعارات', `${S.notifs.filter(n => !n.read).length} غير مقروء`, `<button class="btn ghost sm" data-act="readAll">${icon('check')} تعليم الكل كمقروء</button><button class="btn ghost sm" data-act="delReadNotifs">${icon('trash')} حذف المقروء</button>`)}
      <div class="toolbar"><div class="seg">${[['all', 'الكل'], ['unread', 'غير المقروء']].map(([k, l]) => `<button class="${f === k ? 'on' : ''}" data-act="nf" data-v="${k}">${l}</button>`).join('')}</div></div>
      <div class="card" style="padding:0;overflow:hidden">${list.length ? list.map(notifItem).join('') : emptyBox('bell', 'لا توجد إشعارات')}</div></div>`;
  }
};
ACT.nf = el => { S.ui.nf = el.dataset.v; renderPage(); };

/* ============================ تفويض الأحداث ============================ */
document.addEventListener('click', e => {
  const el = e.target.closest('[data-act]'); if (!el) return;
  const fn = ACT[el.dataset.act]; if (!fn) return;
  e.preventDefault();
  if (el.hasAttribute('data-close')) el.closest('.overlay')?.close();
  Promise.resolve().then(() => fn(el, e)).catch(err => { console.error(err); toast(errMsg(err), 'err'); });
});
document.addEventListener('submit', e => {
  const f = e.target.closest('form[data-form]'); if (!f) return;
  e.preventDefault();
  const fn = FORMS[f.dataset.form]; if (!fn) return;
  const btn = e.submitter || $(`[type=submit][form="${f.id}"]`) || f.querySelector('[type=submit]');
  busy(btn, async () => {
    try { const r = await fn(f, formObj(f)); if (r === true) f.closest('.overlay')?.close(); }
    catch (err) { if (!err?.userFacing) console.error(err); toast(errMsg(err), 'err'); }
  });
});
document.addEventListener('change', e => { const el = e.target.closest('[data-change]'); if (el) Promise.resolve(CHG[el.dataset.change]?.(el, e)).catch(err => toast(errMsg(err), 'err')); });
document.addEventListener('input', e => { const el = e.target.closest('[data-input]'); if (el) INP[el.dataset.input]?.(el, e); });


/* ============================ مساعدات عرض ============================ */
const firstName = n => String(n || '').trim().split(/\s+/)[0] || '';
const abtn = (label, act, id = '', cls = 'ghost sm', ic = '') => `<button type="button" class="btn ${cls}" data-act="${act}" data-id="${esc(id)}">${ic ? icon(ic) : ''}${label}</button>`;
const gobtn = (label, to, cls = 'ghost sm') => `<button type="button" class="btn ${cls}" data-act="go" data-to="${esc(to)}">${label}</button>`;
const liRow = (main, right = '') => `<div class="li"><div class="body">${main}</div>${right ? `<div class="row" style="gap:6px;flex-wrap:nowrap">${right}</div>` : ''}</div>`;
const daysBetween = (a, b) => Math.max(0, Math.floor((b - a) / DAY));
const ghostUser = (id, name) => userById(id) || { id, name: name || 'عضو محذوف' };

/* ============================ لوحة التحكم ============================ */
ROUTES.dashboard = { title: 'لوحة التحكم', guard: () => isStaff(), render: pgDashboard };
function pgDashboard() {
  const ms = currentMembers();
  const st = s => ms.filter(u => u.status === s).length;
  const recs = S.attendance.filter(a => a.status && a.status !== 'pending');
  const denom = recs.filter(a => a.status !== 'excused').length;
  const attRate = denom ? Math.round(recs.filter(a => a.status === 'present' || a.status === 'late').length * 100 / denom) : null;
  const overdue = S.tasks.filter(isOverdue).length;
  const prog = S.tasks.filter(t => ['new', 'progress', 'returned', 'review'].includes(t.status) && !isOverdue(t)).length;
  const acts = [
    isSuper() && `<button class="btn gold sm" data-act="addMember">${icon('userPlus')} عضو جديد</button>`,
    can('tasks') && `<button class="btn sm" data-act="newTask">${icon('plus')} مهمة</button>`,
    can('attendance') && `<button class="btn sm" data-act="newMeeting">${icon('calendar')} اجتماع</button>`,
    can('points') && `<button class="btn ghost sm" data-act="pointsModal">${icon('award')} نقاط</button>`,
    isSuper() && `<button class="btn ghost sm" data-act="runAuto" title="إعادة احتساب مستويات النشاط والتنبيهات">${icon('refresh')} تحديث المؤشرات</button>`
  ].filter(Boolean).join('');
  return `<div class="page">
    ${pageHead(`مرحباً، ${esc(firstName(S.me.name))}`, `${fmtWeekday(now())} ${fmtDate(now())} — نظرة شاملة على ${esc(S.branding.unit)}`, acts)}
    <div class="stats">
      ${stat('إجمالي الأعضاء', ms.length, 'users', 'var(--royal-400)', `${members().length - ms.length} مستبعد/منسحب`, '#/members')}
      ${stat('الأعضاء النشطون', st('active'), 'trend', 'var(--success)', '', '#/members/status/active')}
      ${stat('الأعضاء الخاملون', st('inactive'), 'trendDown', '#8e9ab3', st('low') ? `و ${st('low')} منخفض النشاط` : '', '#/members/status/inactive')}
      ${stat('تحت المراقبة', st('watch'), 'shield', 'var(--warning)', '', '#/members/status/watch')}
      ${stat('الاجتماعات المنعقدة', S.meetings.filter(m => m.finalized).length, 'calendar', 'var(--info)', `${S.meetings.filter(m => !m.finalized).length} لم يُسجَّل حضورها`, '#/meetings')}
      ${stat('نسبة الحضور العامة', attRate == null ? '—' : attRate + '%', 'percent', 'var(--gold)')}
      ${stat('المهام المكتملة', S.tasks.filter(t => t.status === 'done').length, 'check', 'var(--success)', '', '#/tasks/done')}
      ${stat('المهام قيد التنفيذ', prog, 'clock', 'var(--royal-400)', `${S.tasks.filter(t => t.status === 'review').length} بانتظار المراجعة`, '#/tasks/open')}
      ${stat('المهام المتأخرة', overdue, 'alert', 'var(--danger)', '', '#/tasks/late')}
    </div>
    <div class="grid g3">
      <div class="card span2">
        <div class="card-head"><h3>${icon('alert')} التنبيهات</h3><span class="muted small">تُحدَّث تلقائياً</span></div>
        ${dashAlerts()}
      </div>
      <div class="stack">
        <div class="card"><div class="card-head"><h3>${icon('target')} توزيع مستوى النشاط</h3><span class="muted small">آخر ${S.settings.periodDays} يوماً</span></div>${levelsDonut()}</div>
        <div class="card"><div class="card-head"><h3>${icon('trend')} الأعلى نشاطاً</h3></div>${topBars()}</div>
      </div>
    </div>
    <div class="card" style="margin-top:16px">
      <div class="card-head"><h3>${icon('chart')} متابعة الأداء</h3>
        <select class="select sm" style="width:auto" data-change="dsort">${opts([['period', 'ترتيب: نقاط الفترة'], ['points', 'ترتيب: إجمالي النقاط'], ['attendance', 'ترتيب: نسبة الحضور'], ['tasks', 'ترتيب: المهام المنجزة'], ['name', 'ترتيب: الاسم']], S.ui.dsort || 'period')}</select>
      </div>
      ${perfTable(ms)}
    </div>
  </div>`;
}
CHG.dsort = el => { S.ui.dsort = el.value; renderPage(); };
function dashAlerts() {
  const P = S.settings;
  const groups = [];
  const abs = S.alerts.filter(a => a.type === 'absence' && a.status === 'open');
  groups.push(['calendar', 'var(--danger)', `أعضاء تغيبوا عن ${meetN(num(P.consecutiveAbsences, 2))}`, abs.map(a => liRow(person(ghostUser(a.userId, a.userName), `غياب عن ${meetN(a.streak)} دون عذر · ${fmtRel(a.createdAt)}`), isSuper() ? abtn('مراجعة الحالة', 'openCase', a.id, 'gold sm') : badge(STATUS, 'watch')))]);
  const low = workingMembers().filter(u => levelOf(u) === 'inactive');
  groups.push(['trendDown', 'var(--warning)', 'أعضاء انخفضت نقاطهم عن الحد الأدنى', low.map(u => liRow(person(u, `${periodScore(u.id)} نقطة خلال آخر ${P.periodDays} يوماً — الحد الأدنى ${P.levels.low}`), gobtn('الملف', `member/${u.id}`)))]);
  const od = S.tasks.filter(isOverdue).sort((a, b) => a.dueDate - b.dueDate);
  groups.push(['clock', 'var(--danger)', 'أعضاء لم ينجزوا مهامهم في الموعد', od.map(t => liRow(person(ghostUser(t.assigneeId, t.assigneeName), `«${t.title}» — متأخرة ${arN(daysBetween(endOfDay(t.dueDate), now()) || 1, DAYS_W)}`), abtn('عرض', 'openTask', t.id)))]);
  const ne = workingMembers().filter(u => !inGrace(u) && needsEval(u));
  groups.push(['star', 'var(--gold)', 'أعضاء يحتاجون إلى تقييم', ne.map(u => { const l = evalsOf(u.id)[0]; return liRow(person(u, l ? `آخر تقييم ${fmtRel(l.createdAt)}` : 'لم يُقيَّم بعد'), can('evaluate') && notSelf(u.id) ? abtn('تقييم', 'evalMember', u.id) : ''); })]);
  const rv = S.tasks.filter(t => t.status === 'review').sort((a, b) => tms(a.submittedAt) - tms(b.submittedAt));
  groups.push(['send', 'var(--royal-400)', 'مهام تنتظر الاعتماد', rv.map(t => liRow(person(ghostUser(t.assigneeId, t.assigneeName), `«${t.title}» · أُرسلت ${fmtRel(t.submittedAt)}${submittedLate(t) ? ' · بعد الموعد' : ''}`), canReview(t) ? abtn('مراجعة', 'openTask', t.id, 'gold sm') : abtn('عرض', 'openTask', t.id)))]);
  const rc = S.alerts.filter(a => a.type === 'review_candidate' && a.status === 'open');
  groups.push(['gavel', 'var(--violet)', 'مرشحون للمراجعة الإدارية (خمول مستمر)', rc.map(a => liRow(person(ghostUser(a.userId, a.userName), a.message), isSuper() ? abtn('اتخاذ قرار', 'openCase', a.id, 'gold sm') : ''))]);
  const total = groups.reduce((s, g) => s + g[3].length, 0);
  if (!total) return emptyBox('check', 'لا توجد تنبيهات حالياً', 'كل الأعضاء ملتزمون والمهام في مواعيدها');
  let opened = 0;
  return groups.map(([ic, col, title, items]) => {
    const open = items.length && opened++ < 2;
    return `<details class="alert-group" ${open ? 'open' : ''}><summary><span class="ic" style="background:color-mix(in srgb, ${col} 16%, transparent);color:${col}">${icon(ic)}</span>${title}<span class="n badge ${items.length ? 'b-red' : 'b-gray'} plain num">${items.length}</span></summary>
      ${items.length ? `<div class="inner list">${items.slice(0, 12).join('')}${items.length > 12 ? `<div class="li muted small">و ${items.length - 12} آخرون…</div>` : ''}</div>` : ''}</details>`;
  }).join('');
}
function levelsDonut() {
  const ms = workingMembers();
  if (!ms.length) return emptyBox('users', 'لا يوجد أعضاء بعد');
  const cnt = { active: 0, medium: 0, low: 0, inactive: 0, new: 0 };
  ms.forEach(u => cnt[levelOf(u)]++);
  const col = { active: '#2fbf71', medium: '#5a7ff0', low: '#d4af37', inactive: '#e5484d', new: '#9b7bf2' };
  let acc = 0; const segs = [];
  for (const k of Object.keys(cnt)) { if (!cnt[k]) continue; const a = acc / ms.length * 100, b = (acc + cnt[k]) / ms.length * 100; segs.push(`${col[k]} ${a}% ${b}%`); acc += cnt[k]; }
  return `<div class="donut-wrap"><div class="donut" style="background:conic-gradient(${segs.join(',')})"><div><span><b class="num">${ms.length}</b><br><small class="muted">عضو</small></span></div></div>
    <div class="legend">${Object.keys(cnt).map(k => `<span><i style="background:${col[k]}"></i>${LEVEL[k][0]} <b class="num" style="margin-inline-start:auto">${cnt[k]}</b></span>`).join('')}</div></div>`;
}
function topBars() {
  const list = workingMembers().map(u => [u, periodScore(u.id)]).filter(x => x[1] > 0).sort((a, b) => b[1] - a[1]).slice(0, 7);
  if (!list.length) return emptyBox('award', 'لا توجد نقاط مسجّلة في هذه الفترة');
  const max = list[0][1];
  return `<div class="bars">${list.map(([u, s]) => `<div class="bar"><span class="name">${esc(u.name)}</span><span class="track"><i style="width:${Math.round(s * 100 / max)}%"></i></span><span class="v num">${s}</span></div>`).join('')}</div>`;
}
function perfRows(list, sortKey) {
  const rows = list.map(u => ({ u, ps: periodScore(u.id), att: attOf(u.id), tk: tasksOf(u.id), lv: levelOf(u) }));
  const S2 = {
    period: (a, b) => b.ps - a.ps, points: (a, b) => num(b.u.points) - num(a.u.points), attendance: (a, b) => (b.att.rate ?? -1) - (a.att.rate ?? -1),
    tasks: (a, b) => b.tk.done - a.tk.done, name: (a, b) => a.u.name.localeCompare(b.u.name, 'ar'),
    activity: (a, b) => (LEVEL_ORDER[b.lv] - LEVEL_ORDER[a.lv]) || (b.ps - a.ps)
  };
  return rows.sort(S2[sortKey] || S2.period);
}
function perfTable(list) {
  const rows = perfRows(list, S.ui.dsort || 'period');
  const body = rows.map(({ u, ps, att, tk, lv }) => `<tr class="click" data-act="go" data-to="member/${u.id}">
    ${td('العضو', person(u), 'cell-main')}${td('القسم', esc(u.department || '—'))}
    ${td('إجمالي النقاط', `<span class="pts num">${pn(u.points)}</span>`)}${td(`نقاط آخر ${S.settings.periodDays} يوماً`, ptsHtml(ps))}
    ${td('نسبة الحضور', pctBar(att.rate))}${td('المهام المنجزة', `<span class="num">${tk.done}</span>${tk.overdue ? ` <span class="badge b-red plain">${tk.overdue} متأخرة</span>` : ''}`)}
    ${td('مستوى النشاط', badge(LEVEL, lv))}${td('الحالة', badge(STATUS, u.status))}</tr>`).join('');
  return tableWrap(['العضو', 'القسم', 'إجمالي النقاط', `نقاط الفترة`, 'الحضور', 'المهام المنجزة', 'مستوى النشاط', 'الحالة'], body, emptyBox('users', 'لا يوجد أعضاء بعد', isSuper() ? 'ابدئي بإضافة أعضاء الإدارة من زر «عضو جديد»' : ''));
}

/* ============================ إدارة الأعضاء ============================ */
ROUTES.members = { title: 'إدارة الأعضاء', guard: () => isStaff(), render: pgMembers };
function pgMembers(kind, val) {
  const f = S.ui.mf ||= { q: '', status: '', dept: '', role: '', level: '', sort: 'points' };
  if (kind === 'status' && S.ui.mfKey !== val) { f.status = val; S.ui.mfKey = val; }
  return `<div class="page">
    ${pageHead('أعضاء الإدارة', `${currentMembers().length} عضو حالي · ${members().length} إجمالاً`, `${isSuper() ? `<button class="btn gold" data-act="addMember">${icon('userPlus')} إضافة عضو</button>` : ''}<button class="btn ghost" data-act="exportMembers">${icon('sheet')} Excel</button>`)}
    <div class="toolbar">
      <div class="search">${icon('search')}<input class="input" placeholder="بحث بالاسم أو المعرف أو اسم المستخدم أو التخصص…" value="${esc(f.q)}" data-input="mf" data-k="q"></div>
      <select class="select" data-change="mf" data-k="status">${opts([['', 'كل الحالات'], ...Object.entries(STATUS).map(([k, v]) => [k, v[0]])], f.status)}</select>
      <select class="select" data-change="mf" data-k="level">${opts([['', 'كل المستويات'], ...['active', 'medium', 'low', 'inactive', 'new'].map(k => [k, LEVEL[k][0]])], f.level)}</select>
      <select class="select" data-change="mf" data-k="dept">${opts([['', 'كل الأقسام'], ...deptList().map(d => [d, d])], f.dept)}</select>
      <select class="select" data-change="mf" data-k="role">${opts([['', 'كل الأدوار'], ['admin', 'المشرفون'], ['member', 'الأعضاء']], f.role)}</select>
      <select class="select" data-change="mf" data-k="sort">${opts([['points', 'الترتيب: النقاط'], ['attendance', 'الترتيب: الحضور'], ['activity', 'الترتيب: مستوى النشاط'], ['period', 'الترتيب: نقاط الفترة'], ['name', 'الترتيب: الاسم']], f.sort)}</select>
    </div>
    <div id="members-list">${membersTable()}</div></div>`;
}
function filteredMembers() {
  const f = S.ui.mf; const q = f.q.trim().toLowerCase();
  let list = members();
  if (q) list = list.filter(u => [u.name, u.adminId, u.username, u.email, u.title, u.specialty, u.contact].some(v => String(v || '').toLowerCase().includes(q)));
  if (f.status) list = list.filter(u => u.status === f.status);
  if (f.dept) list = list.filter(u => u.department === f.dept);
  if (f.role) list = list.filter(u => u.role === f.role);
  if (f.level) list = list.filter(u => levelOf(u) === f.level);
  return perfRows(list, f.sort);
}
function membersTable() {
  const rows = filteredMembers();
  const body = rows.map(({ u, ps, att, tk, lv }) => `<tr class="click" data-act="go" data-to="member/${u.id}">
    ${td('العضو', person(u, `${u.title || ROLE[u.role]}${u.role === 'admin' ? ' · مشرف' : ''}`), 'cell-main')}
    ${td('المعرف', `<span class="ltr num">${esc(u.adminId || '—')}</span>`)}${td('القسم', esc(u.department || '—'))}
    ${td('النقاط', `<span class="pts num">${pn(u.points)}</span> <span class="small muted">(${signed(ps)})</span>`)}
    ${td('الحضور', pctBar(att.rate))}${td('المهام', `<span class="num">${tk.done}</span>`)}
    ${td('النشاط', badge(LEVEL, lv))}${td('الحالة', badge(STATUS, u.status) + (u.disabled ? ' <span class="badge b-red plain">الحساب موقوف</span>' : ''))}</tr>`).join('');
  return tableWrap(['العضو', 'المعرف', 'القسم', 'النقاط', 'الحضور', 'المهام', 'النشاط', 'الحالة'], body, emptyBox('search', members().length ? 'لا توجد نتائج مطابقة' : 'لا يوجد أعضاء بعد'));
}
INP.mf = debounce(el => { S.ui.mf[el.dataset.k] = el.value; $('#members-list').innerHTML = membersTable(); }, 150);
CHG.mf = el => { S.ui.mf[el.dataset.k] = el.value; if (el.dataset.k === 'status') S.ui.mfKey = '__'; $('#members-list').innerHTML = membersTable(); };
ACT.exportMembers = async () => {
  const head = ['الاسم', 'المعرف الإداري', 'اسم المستخدم', 'البريد', 'وسيلة التواصل', 'تاريخ الانضمام', 'التخصص', 'القسم', 'الدور الإداري', 'الصلاحية', 'المسؤوليات', 'الحالة', 'إجمالي النقاط', `نقاط آخر ${S.settings.periodDays} يوماً`, 'نسبة الحضور %', 'المهام المنجزة', 'مستوى النشاط'];
  const rows = members().map(u => [u.name, u.adminId, u.username, u.email, u.contact, fmtDate(u.joinDate), u.specialty, u.department, u.title, ROLE[u.role], u.responsibilities, STATUS[u.status]?.[0], num(u.points), periodScore(u.id), attOf(u.id).rate ?? '', tasksOf(u.id).done, LEVEL[levelOf(u)][0]]);
  await exportXLSX(`الأعضاء-${toDateInput(now())}.xlsx`, [{ name: 'الأعضاء', rows: [head, ...rows] }]);
};

/* ---------- نموذج إضافة/تعديل عضو ---------- */
ACT.addMember = () => openMemberForm();
ACT.editMember = el => openMemberForm(el.dataset.id);
function nextAdminId() {
  const nums = S.users.map(u => parseInt(String(u.adminId || '').replace(/\D/g, ''), 10)).filter(Number.isFinite);
  return 'MC-' + String((nums.length ? Math.max(...nums) : 0) + 1).padStart(3, '0');
}
function openMemberForm(id, preset = {}) {
  const u = id ? userById(id) : null;
  const v = { role: 'member', status: 'active', joinDate: now(), adminId: nextAdminId(), ...preset, ...(u || {}) };
  const p = v.perms || {};
  const depts = deptList();
  openModal({
    title: u ? `تعديل بيانات: ${esc(u.name)}` : 'إضافة عضو جديد', size: 'lg',
    body: `<form class="form" data-form="member" id="member-form" data-id="${u?.id || ''}">
      <div class="row" style="gap:16px"><span id="mf-avatar">${avatar(v, 'lg')}</span>
        <div class="row"><label class="btn ghost sm">${icon('image')} اختيار صورة شخصية<input type="file" accept="image/*" hidden data-change="pickPhoto"></label>
        <button type="button" class="btn ghost sm" data-act="clearPhoto">إزالة الصورة</button><input type="hidden" name="photoURL" value="${esc(v.photoURL || '')}"></div></div>
      <div class="section-title">البيانات الأساسية</div>
      <div class="form-grid">
        ${field('الاسم الكامل', `<input class="input" name="name" required value="${esc(v.name || '')}" autofocus>`, { req: true })}
        ${field('الرقم / المعرف الإداري', `<input class="input ltr" name="adminId" value="${esc(v.adminId || '')}">`)}
        ${field('اسم المستخدم', `<input class="input ltr" name="username" required value="${esc(v.username || '')}" placeholder="ahmed.ali">`, { req: true, help: 'يُستخدم لتسجيل الدخول — حروف لاتينية صغيرة وأرقام و . _ -' })}
        ${field('البريد الإلكتروني', `<input class="input ltr" type="email" name="email" ${u ? 'disabled' : 'required'} value="${esc(v.email || '')}">`, { req: !u, help: u ? 'لا يمكن تغيير البريد بعد إنشاء الحساب' : 'يُستخدم للدخول ولاستعادة كلمة المرور' })}
        ${u ? '' : field('كلمة المرور المؤقتة', pwInput('password', '6 أحرف على الأقل', 'new-password', 'required minlength="6"'), { req: true, help: 'سلّمها للعضو، ويستطيع تغييرها من صفحة «حسابي»' })}
        ${field('وسيلة التواصل', `<input class="input" name="contact" value="${esc(v.contact || '')}" placeholder="رقم الهاتف / واتساب">`)}
        ${field('تاريخ الانضمام', `<input class="input" type="date" name="joinDate" value="${toDateInput(v.joinDate)}">`)}
        ${field('التخصص أو مجال العمل', `<input class="input" name="specialty" value="${esc(v.specialty || '')}" placeholder="مثال: تصميم جرافيك">`)}
      </div>
      <div class="section-title">الدور والمسؤوليات</div>
      <div class="form-grid">
        ${field('القسم', `<select class="select" name="department">${opts([['', '— بدون قسم —'], ...depts.map(d => [d, d])], v.department)}</select>`)}
        ${field('الدور الإداري', `<input class="input" name="title" value="${esc(v.title || '')}" placeholder="مثال: مصمم، مصور، كاتب محتوى، منسق">`)}
        ${field('المسؤوليات الموكلة', `<textarea class="textarea" name="responsibilities" rows="3">${esc(v.responsibilities || '')}</textarea>`, { full: true })}
        ${field('نوع الحساب', `<select class="select" name="role" data-change="roleToggle">${opts([['member', 'عضو'], ['admin', 'مشرف (أدمن) بصلاحيات محددة']], v.role)}</select>`)}
        ${u ? '' : field('حالة العضوية', `<select class="select" name="status">${opts(Object.entries(STATUS).map(([k, x]) => [k, x[0]]), v.status)}</select>`)}
      </div>
      <div id="perms-box" class="${v.role === 'admin' ? '' : 'hidden'}">
        <div class="section-title">صلاحيات المشرف</div>
        <div class="checks">${Object.entries(PERMS).map(([k, l]) => `<label class="check"><input type="checkbox" name="perm_${k}" ${p[k] ? 'checked' : ''}> ${l}</label>`).join('')}</div>
        <div style="margin-top:12px">${field('نطاق القسم (للمهام)', `<select class="select" name="taskDept">${opts([['', 'كل الأقسام'], ...depts.map(d => [d, d])], p.taskDept || '')}</select>`, { help: 'يقتصر إنشاء المهام واعتمادها على هذا القسم فقط' })}</div>
        <div class="help" style="margin-top:8px">المشرف لا يستطيع تعديل حساب المديرة أو إعدادات النظام أو اتخاذ قرارات الإقصاء، ولا يستطيع منح نفسه نقاطاً.</div>
      </div>
    </form>`,
    foot: `<button class="btn gold" type="submit" form="member-form">${icon('save')} ${u ? 'حفظ التعديلات' : 'إنشاء الحساب'}</button><button class="btn ghost" data-close>إلغاء</button>`
  });
}
CHG.roleToggle = el => $('#perms-box')?.classList.toggle('hidden', el.value !== 'admin');
CHG.pickPhoto = async el => {
  const file = el.files[0]; if (!file) return;
  const url = await readImage(file, 256, 'image/jpeg', .82);
  const form = el.closest('form'); form.photoURL.value = url;
  $('#mf-avatar', form).innerHTML = avatar({ name: form.name?.value || '?', photoURL: url }, 'lg');
};
ACT.clearPhoto = el => { const form = el.closest('form'); form.photoURL.value = ''; $('#mf-avatar', form).innerHTML = avatar({ name: form.name?.value || '?' }, 'lg'); };

async function createAuthAccount(email, password) {
  const sec = initializeApp(firebaseConfig, 'secondary-' + now());
  try {
    const a = initializeAuth(sec, { persistence: inMemoryPersistence });
    const cred = await createUserWithEmailAndPassword(a, email, password);
    const uid = cred.user.uid;
    await signOut(a).catch(() => { });
    return uid;
  } finally { deleteApp(sec).catch(() => { }); }
}
FORMS.member = async (f, d) => {
  if (!isSuper()) fail('هذه العملية للمديرة فقط');
  const id = f.dataset.id; const old = id ? userById(id) : null;
  const name = d.name.trim(); if (!name) fail('أدخل الاسم الكامل');
  const username = d.username.trim().toLowerCase();
  if (!/^[a-z0-9._-]{3,30}$/.test(username)) fail('اسم المستخدم: 3–30 حرفاً لاتينياً صغيراً أو أرقاماً أو (. _ -)');
  const role = d.role === 'admin' ? 'admin' : 'member';
  const perms = role === 'admin' ? { ...Object.fromEntries(Object.keys(PERMS).map(k => [k, !!d['perm_' + k]])), taskDept: d.taskDept || '' } : {};
  const data = {
    name, username, adminId: d.adminId.trim(), contact: d.contact.trim(), joinDate: fromDateInput(d.joinDate), specialty: d.specialty.trim(),
    department: d.department, title: d.title.trim(), responsibilities: d.responsibilities.trim(), role, perms, photoURL: d.photoURL || ''
  };
  if (S.users.some(u => u.id !== id && u.adminId && data.adminId && u.adminId.toLowerCase() === data.adminId.toLowerCase())) fail('المعرف الإداري مستخدم لعضو آخر');
  const b = newBatch();
  if (!old) {
    const email = d.email.trim();
    if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) fail('البريد الإلكتروني غير صالح');
    if ((d.password || '').length < 6) fail('كلمة المرور 6 أحرف على الأقل');
    if (await getOne('usernames', username)) fail('اسم المستخدم محجوز لعضو آخر');
    const uid = await createAuthAccount(email, d.password);
    b.set(D('users', uid), { ...data, email, status: d.status || 'active', points: 0, disabled: false, createdAt: serverTimestamp(), createdBy: S.me.id });
    b.set(D('usernames', username), { uid, email });
    notify(b, uid, 'welcome', `مرحباً بك في ${S.branding.unit}`, `تم إنشاء حسابك في النظام بدور: ${data.title || ROLE[role]}. تابع مهامك ونقاطك وحضورك من لوحتك الشخصية.`, 'home');
    addLog(b, 'member_add', `${name} (@${username}) — ${ROLE[role]}${data.department ? ' — ' + data.department : ''}`, { id: uid, name });
    await b.commit();
    toast(`تم إنشاء حساب ${name} بنجاح`, 'ok');
    return true;
  }
  if (username !== old.username) {
    if (await getOne('usernames', username)) fail('اسم المستخدم محجوز لعضو آخر');
    if (old.username) b.delete(D('usernames', old.username));
    b.set(D('usernames', username), { uid: old.id, email: old.email });
  }
  b.update(D('users', old.id), data);
  const roleChanged = old.role !== role || JSON.stringify(old.perms || {}) !== JSON.stringify(perms);
  const titleChanged = (old.title || '') !== data.title || (old.responsibilities || '') !== data.responsibilities || (old.department || '') !== data.department;
  if (roleChanged) addLog(b, 'role_change', `${name}: ${ROLE[old.role]} ← ${ROLE[role]}${role === 'admin' ? ' — ' + Object.keys(PERMS).filter(k => perms[k]).map(k => PERMS[k]).join('، ') : ''}`, old);
  if (roleChanged || titleChanged) notify(b, old.id, 'role', 'تغيير في دورك الإداري', `دورك الحالي: ${data.title || ROLE[role]}${data.department ? ' — قسم ' + data.department : ''}${role === 'admin' ? ' (مشرف)' : ''}. المسؤوليات: ${data.responsibilities || '—'}`, isStaff() ? '' : 'home');
  addLog(b, 'member_edit', `تحديث بيانات ${name}`, old);
  await b.commit();
  toast('تم حفظ التعديلات', 'ok');
  return true;
};

/* ============================ ملف العضو ============================ */
ROUTES.member = { title: 'ملف العضو', guard: () => isStaff(), render: pgProfile };
function pgProfile(id) {
  const u = userById(id);
  if (!u) return `<div class="page">${emptyBox('userX', 'العضو غير موجود', 'ربما تم حذفه')}</div>`;
  const self = u.id === S.me.id;
  const lv = levelOf(u), ps = periodScore(u.id), att = attOf(u.id), tk = tasksOf(u.id), ev = avgEval(u.id), warns = warningsOf(u.id);
  const sup = u.role === 'superadmin';
  const acts = [
    isSuper() && !sup && abtn('تعديل', 'editMember', u.id, 'ghost sm', 'edit'),
    can('points') && notSelf(u.id) && !sup && abtn('نقاط', 'pointsModal', u.id, 'ghost sm', 'award'),
    can('evaluate') && notSelf(u.id) && !sup && abtn('تقييم', 'evalMember', u.id, 'ghost sm', 'star'),
    can('notes') && notSelf(u.id) && !sup && abtn('ملاحظة', 'noteMember', u.id, 'ghost sm', 'message'),
    isSuper() && !sup && abtn('قرار إداري / إنذار', 'decisionFor', u.id, 'gold sm', 'gavel'),
  ].filter(Boolean).join('');
  const more = isSuper() && !sup ? `<div class="row" style="margin-top:10px">${abtn(u.disabled ? 'تفعيل حساب الدخول' : 'إيقاف حساب الدخول', 'toggleDisable', u.id, u.disabled ? 'success sm' : 'danger sm', u.disabled ? 'check' : 'ban')}${abtn('إرسال رابط إعادة تعيين كلمة المرور', 'resetPw', u.id, 'ghost sm', 'key')}${abtn('حذف العضو', 'deleteMember', u.id, 'danger sm', 'trash')}</div>` : '';
  const tab = S.ui.ptab || 'tasks';
  const tabs = [['tasks', 'المهام', tk.all.length], ['points', 'سجل النقاط', S.points.filter(p => p.userId === u.id).length], ['attendance', 'الحضور', att.invited], ['evals', 'التقييمات', evalsOf(u.id).length], ['notes', 'الملاحظات', S.notes.filter(n => n.userId === u.id).length], ['decisions', 'القرارات والإنذارات', S.decisions.filter(x => x.userId === u.id).length]];
  const kv = [['المعرف الإداري', u.adminId], ['اسم المستخدم', u.username ? '@' + u.username : ''], ['البريد الإلكتروني', u.email], ['وسيلة التواصل', u.contact], ['تاريخ الانضمام', fmtDate(u.joinDate)], ['التخصص', u.specialty], ['القسم', u.department], ['الدور الإداري', u.title], ['آخر دخول', u.lastSeen ? fmtRel(u.lastSeen) : 'لم يدخل بعد']];
  if (u.role === 'admin') kv.push(['صلاحيات المشرف', Object.keys(PERMS).filter(k => u.perms?.[k]).map(k => PERMS[k]).join('، ') + (u.perms?.taskDept ? ` (قسم: ${u.perms.taskDept})` : '') || '—']);
  if (u.replacedBy) kv.push(['تم استبداله بـ', nameOf(u.replacedBy)]);
  if (u.replaces) kv.push(['بديل عن', nameOf(u.replaces)]);
  return `<div class="page">
    <div class="row" style="margin-bottom:12px"><button class="btn ghost sm" data-act="back">${icon('undo')} رجوع</button></div>
    <div class="profile-hero">${avatar(u, 'lg')}<div class="info">
      <h2>${esc(u.name)} ${self ? '<span class="badge b-gold plain">أنت</span>' : ''}</h2>
      <div class="muted">${esc(u.title || ROLE[u.role])}${u.department ? ' · ' + esc(u.department) : ''}</div>
      <div class="row">${badge(STATUS, u.status)} ${sup ? '' : badge(LEVEL, lv)} <span class="badge b-royal plain">${ROLE[u.role]}</span> ${u.disabled ? '<span class="badge b-red">الحساب موقوف</span>' : ''} ${warns ? `<span class="badge b-orange plain">${warns} إنذار</span>` : ''}</div>
      ${u.responsibilities ? `<div class="small" style="margin-top:8px;color:var(--text-2)"><b class="gold">المسؤوليات:</b> ${esc(u.responsibilities)}</div>` : ''}
    </div><div style="display:flex;flex-direction:column;align-items:flex-end;gap:6px"><div class="row" style="justify-content:flex-end">${acts}</div>${more}</div></div>
    ${sup ? '' : `<div class="stats">
      ${stat('إجمالي النقاط', pn(u.points), 'award', 'var(--gold)')}
      ${stat(`نقاط آخر ${S.settings.periodDays} يوماً`, signed(ps), 'trend', 'var(--royal-400)', lv === 'new' ? 'ضمن فترة السماح للأعضاء الجدد' : levelTarget(u).need ? `يحتاج ${levelTarget(u).need} نقطة لمستوى «${levelTarget(u).to}»` : 'في أعلى مستوى')}
      ${stat('نسبة الحضور', att.rate == null ? '—' : att.rate + '%', 'percent', 'var(--success)', `${att.present} حضور · ${att.late} تأخر · ${att.absent} غياب · ${att.excused} اعتذار`)}
      ${stat('المهام المنجزة', tk.done, 'check', 'var(--info)', `${tk.current} حالية · ${tk.overdue} متأخرة`)}
      ${stat('الالتزام بالمواعيد', tk.onTimeRate == null ? '—' : tk.onTimeRate + '%', 'clock', 'var(--warning)')}
      ${stat('متوسط التقييم', ev == null ? '—' : bidi(ev.toFixed(1) + ' / 5'), 'star', 'var(--gold)')}
    </div>`}
    <div class="card" style="margin-bottom:16px"><div class="kv">${kv.map(([k, v]) => `<div><small>${k}</small><b><bdi>${esc(v || '—')}</bdi></b></div>`).join('')}</div></div>
    ${sup ? '' : `<div class="card"><div class="tabs">${tabs.map(([k, l, n]) => `<button class="${tab === k ? 'on' : ''}" data-act="ptab" data-v="${k}">${l} <span class="muted num">(${n})</span></button>`).join('')}</div>${profileTab(u, tab)}</div>`}
  </div>`;
}
ACT.back = () => history.length > 1 ? history.back() : go('members');
ACT.ptab = el => { S.ui.ptab = el.dataset.v; renderPage(); };
function profileTab(u, tab) {
  if (tab === 'tasks') return tasksTable(S.tasks.filter(t => t.assigneeId === u.id), false);
  if (tab === 'points') return pointsTable(S.points.filter(p => p.userId === u.id), false);
  if (tab === 'attendance') return attendanceList(S.attendance.filter(a => a.userId === u.id));
  if (tab === 'evals') return evalCards(evalsOf(u.id));
  if (tab === 'notes') return notesList(S.notes.filter(n => n.userId === u.id), true);
  if (tab === 'decisions') return decisionsList(S.decisions.filter(x => x.userId === u.id), S.alerts.filter(a => a.userId === u.id));
  return '';
}
function attendanceList(recs) {
  recs = [...recs].sort((a, b) => num(b.meetingDate) - num(a.meetingDate));
  const body = recs.map(a => `<tr>${td('الاجتماع', `<b>${esc(a.meetingTitle)}</b>`, 'cell-main')}${td('التاريخ', fmtDateTime(a.meetingDate))}${td('الحالة', badge(ATT, a.status || 'pending'))}${td('النقاط', a.pointsAwarded ? ptsHtml(a.pointsAwarded) : '—')}${td('ملاحظة', esc(a.note || '—'))}</tr>`).join('');
  return tableWrap(['الاجتماع', 'التاريخ', 'الحالة', 'النقاط', 'ملاحظة'], body, emptyBox('calendar', 'لا توجد اجتماعات مسجلة'));
}
function decisionsList(decs, alerts = []) {
  const items = [
    ...decs.map(x => ({ at: tms(x.createdAt), html: liRow(`<b>${badge(DECISION, x.type)}</b><div style="margin-top:4px">${esc(x.reason)}</div><small>${fmtDateTime(x.createdAt)} · بواسطة ${esc(x.byName)}${x.replacementId ? ' · البديل: ' + esc(nameOf(x.replacementId)) : ''}</small>`) })),
    ...alerts.map(a => ({ at: tms(a.createdAt), html: liRow(`<b>${badge(ALERT_TYPE, a.type)}</b> ${a.status === 'open' ? '<span class="badge b-red plain">مفتوحة</span>' : '<span class="badge b-gray plain">تمت معالجتها</span>'}<div style="margin-top:4px">${esc(a.message || '')}</div><small>${fmtDateTime(a.createdAt)}${a.resolvedBy ? ` · القرار: ${esc(DECISION[a.resolution]?.[0] || a.resolution)} (${esc(a.resolvedBy)})` : ''}</small>`, a.status === 'open' && isSuper() ? abtn('مراجعة', 'openCase', a.id, 'gold sm') : '') }))
  ].sort((a, b) => b.at - a.at);
  return items.length ? `<div class="list">${items.map(i => i.html).join('')}</div>` : emptyBox('gavel', 'لا توجد قرارات أو إنذارات');
}

ACT.toggleDisable = async el => {
  const u = userById(el.dataset.id); if (!u || !isSuper()) return;
  const dis = !u.disabled;
  if (!await confirmDialog(dis ? `إيقاف حساب <b>${esc(u.name)}</b>؟ لن يتمكن من تسجيل الدخول حتى تعيدي تفعيله.` : `إعادة تفعيل حساب <b>${esc(u.name)}</b>؟`, { danger: dis, ok: dis ? 'إيقاف الحساب' : 'تفعيل' })) return;
  const b = newBatch();
  b.update(D('users', u.id), { disabled: dis });
  addLog(b, dis ? 'account_disable' : 'account_enable', u.name, u);
  if (!dis) notify(b, u.id, 'decision', 'تمت إعادة تفعيل حسابك', 'يمكنك الآن استخدام النظام بشكل طبيعي.');
  await b.commit(); toast(dis ? 'تم إيقاف الحساب' : 'تم تفعيل الحساب', 'ok');
};
ACT.resetPw = async el => {
  const u = userById(el.dataset.id); if (!u?.email) return;
  if (!await confirmDialog(`سيتم إرسال رابط إعادة تعيين كلمة المرور إلى <b class="ltr">${esc(u.email)}</b>`, { ok: 'إرسال' })) return;
  await sendPasswordResetEmail(auth, u.email);
  const b = newBatch(); addLog(b, 'password_reset', u.email, u); await b.commit();
  toast('تم إرسال الرابط', 'ok');
};
ACT.deleteMember = async el => {
  const u = userById(el.dataset.id); if (!u || !isSuper() || u.role === 'superadmin') return;
  if (!await confirmDialog(`<p>حذف <b>${esc(u.name)}</b> نهائياً من النظام؟</p><p class="small muted">سيُمنع من الدخول فوراً، وتبقى سجلاته السابقة (المهام، النقاط، الحضور) محفوظة في السجلات والتقارير. يُفضَّل استخدام «قرار إداري ← إقصاء» بدلاً من الحذف للحفاظ على ملفه.</p>`, { danger: true, ok: 'حذف نهائي' })) return;
  const b = newBatch();
  b.delete(D('users', u.id));
  if (u.username) b.delete(D('usernames', u.username));
  addLog(b, 'member_delete', `${u.name} (@${u.username || ''})`, u);
  await b.commit();
  toast('تم حذف العضو. لحذف حساب الدخول نهائياً احذفه أيضاً من Firebase ← Authentication', 'ok');
  go('members');
};

/* ============================ القرارات الإدارية ============================ */
ACT.decisionFor = el => openDecision(el.dataset.id);
ACT.openCase = el => { const a = S.alerts.find(x => x.id === el.dataset.id); if (a) openDecision(a.userId, a.id); };
function openDecision(uid, alertId) {
  const u = userById(uid);
  if (!u) return toast('العضو غير موجود (ربما حُذف)', 'err');
  const a = alertId ? S.alerts.find(x => x.id === alertId) : null;
  const types = [];
  if (a?.type === 'absence') types.push('excuse_accepted');
  if (['watch', 'low', 'inactive'].includes(u.status) || a) types.push('extra_chance');
  types.push('warning', 'final_warning');
  if (!['watch', 'suspended', 'excluded', 'withdrawn'].includes(u.status)) types.push('watch');
  if (!['suspended', 'excluded', 'withdrawn'].includes(u.status)) types.push('suspend');
  if (u.status !== 'excluded') types.push('exclude');
  if (['suspended', 'excluded', 'withdrawn'].includes(u.status)) types.push('reinstate');
  if (u.status !== 'withdrawn') types.push('withdraw');
  const att = attOf(u.id);
  const absentMeetings = a?.meetingIds?.map(mid => S.attendance.find(x => x.meetingId === mid && x.userId === u.id)).filter(Boolean) || [];
  const repl = workingMembers().filter(x => x.id !== u.id);
  openModal({
    title: a ? `مراجعة حالة: ${esc(u.name)}` : `قرار إداري: ${esc(u.name)}`, size: 'lg',
    body: `<form class="form" data-form="decision" id="decision-form" data-uid="${u.id}" data-alert="${a?.id || ''}">
      ${a ? alertBox(a.type === 'absence' ? 'err' : 'warn', `<b>${badge(ALERT_TYPE, a.type)}</b><div style="margin-top:6px">${esc(a.message)}</div>${absentMeetings.length ? `<div class="small" style="margin-top:6px">الاجتماعات: ${absentMeetings.map(x => `${esc(x.meetingTitle)} (${fmtDate(x.meetingDate)})`).join(' · ')}</div>` : ''}`) : ''}
      <div class="kv">
        <div><small>الحالة الحالية</small><b>${STATUS[u.status]?.[0] || '—'}</b></div>
        <div><small>نسبة الحضور</small><b class="num">${att.rate == null ? '—' : att.rate + '%'} (${att.absent} غياب)</b></div>
        <div><small>نقاط آخر ${S.settings.periodDays} يوماً</small><b class="num">${signed(periodScore(u.id))} — ${LEVEL[levelOf(u)][0]}</b></div>
        <div><small>الإنذارات السابقة</small><b class="num">${warningsOf(u.id)}</b></div>
      </div>
      <div class="section-title">القرار</div>
      <div class="checks" style="max-height:none">${types.map((t, i) => `<label class="check"><input type="radio" name="type" value="${t}" ${i === 0 ? 'checked' : ''} data-change="decType"> ${badge(DECISION, t)}</label>`).join('')}</div>
      <div id="exclude-box" class="hidden">
        <div class="form-grid">
          ${field('العضو البديل (اختياري)', `<select class="select" name="replacementId">${opts([['', '— يُحدَّد لاحقاً —'], ...repl.map(x => [x.id, x.name])], '')}</select>`, { help: 'يمكنك إضافة العضو البديل أولاً من صفحة الأعضاء ثم اختياره هنا' })}
          <div class="field"><label>&nbsp;</label><label class="check"><input type="checkbox" name="disable"> إيقاف حساب الدخول أيضاً</label></div>
        </div>
      </div>
      ${field('السبب / الملاحظات', `<textarea class="textarea" name="reason" required placeholder="يظهر هذا النص للعضو في إشعار القرار"></textarea>`, { req: true })}
    </form>`,
    foot: `<button class="btn gold" type="submit" form="decision-form">${icon('gavel')} اعتماد القرار</button><button class="btn ghost" data-close>إلغاء</button>`
  });
  CHG.decType({ value: types[0] });
}
CHG.decType = el => $('#exclude-box')?.classList.toggle('hidden', !['exclude', 'withdraw'].includes(el.value));
FORMS.decision = async (f, d) => {
  const u = userById(f.dataset.uid); if (!u) fail('العضو غير موجود');
  const a = f.dataset.alert ? S.alerts.find(x => x.id === f.dataset.alert) : null;
  if (!d.type) fail('اختر القرار');
  if (!d.reason?.trim()) fail('اكتب سبب القرار');
  if (d.type === 'exclude' || d.type === 'withdraw') {
    if (!await confirmDialog(`تأكيد <b>${DECISION[d.type][0]}</b> للعضو <b>${esc(u.name)}</b>؟`, { danger: true, ok: 'تأكيد القرار' })) return;
  }
  await executeDecision(u, d.type, d.reason.trim(), { alert: a, replacementId: d.replacementId || '', disable: !!d.disable });
  toast(`تم اعتماد القرار: ${DECISION[d.type][0]}`, 'ok');
  return true;
};
async function executeDecision(u, type, reason, opt = {}) {
  const b = newBatch();
  const upd = {};
  const restore = ['active', 'low', 'inactive'].includes(u.prevStatus) ? u.prevStatus : 'active';
  if (type === 'watch') { upd.status = 'watch'; upd.prevStatus = u.status; }
  if (type === 'extra_chance' || type === 'excuse_accepted') { if (u.status === 'watch' || ['low', 'inactive'].includes(u.status)) upd.status = u.status === 'watch' ? restore : 'active'; upd.reviewFlagged = false; upd.inactiveSince = null; }
  if (type === 'suspend') { upd.status = 'suspended'; upd.prevStatus = u.status; }
  if (type === 'exclude' || type === 'withdraw') {
    upd.status = type === 'exclude' ? 'excluded' : 'withdrawn'; upd.prevStatus = u.status;
    if (opt.disable) upd.disabled = true;
    if (opt.replacementId) { upd.replacedBy = opt.replacementId; b.update(D('users', opt.replacementId), { replaces: u.id }); }
  }
  if (type === 'reinstate') { upd.status = 'active'; upd.disabled = false; upd.inactiveSince = null; upd.reviewFlagged = false; }
  if (Object.keys(upd).length) { upd.statusChangedAt = now(); b.update(D('users', u.id), upd); }
  // قبول العذر: تحويل الغيابات المرتبطة بالحالة إلى "معتذر" مع تصحيح النقاط
  if (type === 'excuse_accepted' && opt.alert?.meetingIds?.length) {
    const ap = S.settings.attendancePoints;
    for (const mid of opt.alert.meetingIds) {
      const rec = S.attendance.find(x => x.meetingId === mid && x.userId === u.id);
      if (!rec || rec.status !== 'absent') continue;
      const newPts = num(ap.excused); const delta = newPts - num(rec.pointsAwarded);
      b.update(D('attendance', rec.id), { status: 'excused', pointsAwarded: newPts, note: ((rec.note ? rec.note + ' — ' : '') + 'عذر مقبول: ' + reason).slice(0, 300), updatedAt: now(), recordedBy: S.me.name });
      if (delta) addPoints(b, u, delta, 'attendance', `قبول عذر الغياب — اجتماع: ${rec.meetingTitle}`, { type: 'meeting', id: mid });
    }
  }
  b.set(doc(C('decisions')), { userId: u.id, userName: u.name, type, reason, byId: S.me.id, byName: S.me.name, alertId: opt.alert?.id || null, replacementId: opt.replacementId || null, createdAt: serverTimestamp() });
  if (opt.alert) {
    const sameOpen = S.alerts.filter(x => x.userId === u.id && x.status === 'open' && x.type === opt.alert.type);
    for (const x of uniq([opt.alert, ...sameOpen])) b.update(D('alerts', x.id), { status: 'resolved', resolution: type, resolutionNote: reason, resolvedBy: S.me.name, resolvedAt: now() });
  }
  const statusTxt = upd.status ? ` — حالة العضوية: ${STATUS[upd.status][0]}` : '';
  notify(b, u.id, 'decision', `قرار إداري: ${DECISION[type][0]}`, `${reason}${statusTxt}`, 'home');
  addLog(b, 'decision', `${DECISION[type][0]} — ${u.name}: ${reason}${opt.replacementId ? ' — البديل: ' + nameOf(opt.replacementId) : ''}`, u);
  await b.commit();
}


/* ============================ المهام ============================ */
ROUTES.tasks = { title: () => isStaff() ? 'المهام والإنجازات' : 'مهامي', render: pgTasks };
const TASK_SEG = [['open', 'الحالية'], ['late', 'المتأخرة'], ['review', 'بانتظار المراجعة'], ['done', 'المكتملة'], ['cancelled', 'الملغاة'], ['all', 'الكل']];
const taskMatch = (t, s) => s === 'all' ? true : s === 'open' ? ['new', 'progress', 'returned', 'review'].includes(t.status) && !isOverdue(t) : s === 'late' ? isOverdue(t) : t.status === s;
function pgTasks(preset) {
  const staff = isStaff();
  const f = S.ui.tf ||= { q: '', seg: 'open', dept: '', assignee: '', priority: '' };
  if (preset && S.ui.tfKey !== preset) { f.seg = preset; S.ui.tfKey = preset; }
  const base = S.tasks;
  const cnt = Object.fromEntries(TASK_SEG.map(([k]) => [k, base.filter(t => taskMatch(t, k)).length]));
  return `<div class="page">
    ${pageHead(staff ? 'المهام والإنجازات' : 'مهامي', staff ? 'توزيع المهام ومتابعة إنجازها واعتمادها' : 'تابع مهامك وأرسلها للمراجعة عند الإنجاز — تُحتسب النقاط بعد اعتماد الإدارة', can('tasks') ? `<button class="btn gold" data-act="newTask">${icon('plus')} مهمة جديدة</button>` : '')}
    <div class="toolbar"><div class="seg">${TASK_SEG.map(([k, l]) => `<button class="${f.seg === k ? 'on' : ''}" data-act="tseg" data-v="${k}">${l} <span class="num">${cnt[k]}</span></button>`).join('')}</div></div>
    ${staff ? `<div class="toolbar">
      <div class="search">${icon('search')}<input class="input" placeholder="بحث في عناوين المهام…" value="${esc(f.q)}" data-input="tf" data-k="q"></div>
      <select class="select" data-change="tf" data-k="assignee">${opts([['', 'كل الأعضاء'], ...members().map(u => [u.id, u.name])], f.assignee)}</select>
      <select class="select" data-change="tf" data-k="dept">${opts([['', 'كل الأقسام'], ...deptList().map(d => [d, d])], f.dept)}</select>
      <select class="select" data-change="tf" data-k="priority">${opts([['', 'كل الأولويات'], ...Object.entries(PRIORITY).map(([k, v]) => [k, v[0]])], f.priority)}</select>
    </div>` : ''}
    <div id="tasks-list">${tasksGrid()}</div></div>`;
}
function filteredTasks() {
  const f = S.ui.tf; const q = (f.q || '').trim().toLowerCase();
  let l = S.tasks.filter(t => taskMatch(t, f.seg));
  if (isStaff()) {
    if (q) l = l.filter(t => [t.title, t.description, t.assigneeName].some(v => String(v || '').toLowerCase().includes(q)));
    if (f.assignee) l = l.filter(t => t.assigneeId === f.assignee);
    if (f.dept) l = l.filter(t => (t.department || '') === f.dept);
    if (f.priority) l = l.filter(t => t.priority === f.priority);
  }
  const pr = { urgent: 0, high: 1, normal: 2, low: 3 };
  return l.sort((a, b) => {
    if (f.seg === 'done') return tms(b.approvedAt) - tms(a.approvedAt);
    return (isOverdue(b) - isOverdue(a)) || ((a.status === 'review') - (b.status === 'review')) || (num(a.dueDate, 9e15) - num(b.dueDate, 9e15)) || ((pr[a.priority] ?? 2) - (pr[b.priority] ?? 2));
  });
}
function tasksGrid() {
  const l = filteredTasks();
  if (!l.length) return emptyBox('tasks', 'لا توجد مهام هنا', S.ui.tf.seg === 'open' && !isStaff() ? 'أحسنت! لا توجد مهام حالية' : '');
  return `<div class="grid g3">${l.map(taskCard).join('')}</div>`;
}
INP.tf = debounce(el => { S.ui.tf[el.dataset.k] = el.value; $('#tasks-list').innerHTML = tasksGrid(); }, 150);
CHG.tf = el => { S.ui.tf[el.dataset.k] = el.value; $('#tasks-list').innerHTML = tasksGrid(); };
ACT.tseg = el => { S.ui.tf.seg = el.dataset.v; S.ui.tfKey = '__'; renderPage(); };
function dueText(t) {
  if (!t.dueDate) return 'بدون موعد';
  if (['done', 'cancelled'].includes(t.status)) return fmtDate(t.dueDate);
  const d = Math.ceil((endOfDay(t.dueDate) - now()) / DAY);
  if (isOverdue(t)) return `<span class="neg">متأخرة ${arN(Math.max(1, -d + 1), DAYS_W)}</span>`;
  if (d <= 1) return `<span style="color:var(--warning)">الموعد اليوم/غداً</span>`;
  return `${fmtDate(t.dueDate)} (بعد ${arN(d - 1 || 1, DAYS_W)})`;
}
function taskActions(t, inModal = false) {
  const mine = t.assigneeId === S.me.id;
  const a = [];
  if (mine && t.status === 'new') a.push(abtn('بدء التنفيذ', 'startTask', t.id, 'sm', 'play'));
  if (mine && ['progress', 'returned'].includes(t.status)) a.push(abtn('إرسال للمراجعة', 'submitTask', t.id, 'gold sm', 'send'));
  if (!inModal && t.status === 'review' && canReview(t)) a.push(abtn('مراجعة واعتماد', 'openTask', t.id, 'gold sm', 'check'));
  return a.join('');
}
function taskCard(t) {
  const u = ghostUser(t.assigneeId, t.assigneeName);
  const ds = tStatus(t);
  return `<div class="task-card ${ds === 'late' ? 'overdue' : ''}">
    <div class="row between" style="flex-wrap:nowrap;align-items:flex-start"><h4 data-act="openTask" data-id="${t.id}">${esc(t.title)}</h4>${badge(TSTATUS, ds)}</div>
    ${t.description ? `<div class="desc">${esc(t.description)}</div>` : ''}
    <div class="meta">
      ${isStaff() ? `<span>${icon('user')}${esc(u.name)}</span>` : ''}
      <span>${icon('calendar')}${dueText(t)}</span>
      ${t.department ? `<span>${icon('briefcase')}${esc(t.department)}</span>` : ''}
      ${(t.attachments || []).length ? `<span>${icon('link')}${t.attachments.length} مرفق</span>` : ''}
    </div>
    <div class="foot"><div class="row" style="gap:8px">${badge(PRIORITY, t.priority || 'normal')}<span class="pts">${icon('award')}${t.status === 'done' ? num(t.awardedPoints) : num(t.points)}</span></div>
      <div class="row" style="gap:6px">${taskActions(t)}${abtn('التفاصيل', 'openTask', t.id, 'ghost xs')}</div></div>
  </div>`;
}
function tasksTable(list, showMember = true) {
  list = [...list].sort((a, b) => tms(b.createdAt) - tms(a.createdAt));
  const body = list.map(t => `<tr class="click" data-act="openTask" data-id="${t.id}">${td('المهمة', `<b>${esc(t.title)}</b>`, 'cell-main')}${showMember ? td('العضو', esc(t.assigneeName || nameOf(t.assigneeId))) : ''}${td('الحالة', badge(TSTATUS, tStatus(t)))}${td('الموعد', fmtDate(t.dueDate))}${td('النقاط', t.status === 'done' ? ptsHtml(num(t.awardedPoints)) : `<span class="muted num">${num(t.points)}</span>`)}${td('الاعتماد', t.approvedAt ? fmtDate(t.approvedAt) : '—')}</tr>`).join('');
  return tableWrap(['المهمة', ...(showMember ? ['العضو'] : []), 'الحالة', 'الموعد', 'النقاط', 'الاعتماد'], body, emptyBox('tasks', 'لا توجد مهام'));
}
const attachHtml = list => (list || []).length ? `<div class="attach-list">${list.map((a, i) => a.type === 'image'
  ? `<span class="attach"><img src="${esc(a.data)}" alt="" data-act="viewImg" data-src="${i}" style="cursor:zoom-in">${esc(a.name || 'صورة')}</span>`
  : safeUrl(a.url) ? `<a class="attach" href="${esc(safeUrl(a.url))}" target="_blank" rel="noopener">${icon('link')}${esc(a.name || a.url)}</a>` : '').join('')}</div>` : '<span class="muted">لا توجد مرفقات</span>';
ACT.viewImg = el => { openModal({ title: 'معاينة الصورة', body: `<img src="${esc(el.getAttribute('src'))}" style="width:100%;border-radius:10px" alt="">` }); };

ACT.openTask = el => openTask(el.dataset.id);
function openTask(id) {
  const t = S.tasks.find(x => x.id === id);
  if (!t) return toast('المهمة غير موجودة', 'err');
  const ds = tStatus(t);
  const canRv = canReview(t) && ['review', 'new', 'progress', 'returned'].includes(t.status);
  const late = submittedLate(t) || (t.status !== 'review' && isOverdue(t));
  const suggested = Math.max(0, num(t.points) - (late ? num(S.settings.taskLatePenalty) : 0));
  const hist = (t.history || []).slice().reverse();
  const m = openModal({
    title: esc(t.title), size: 'lg',
    body: `<div class="row" style="margin-bottom:12px">${badge(TSTATUS, ds)} ${badge(PRIORITY, t.priority || 'normal')} <span class="pts">${icon('award')}${num(t.points)} نقطة</span> ${late && t.status !== 'done' ? '<span class="badge b-red plain">بعد الموعد</span>' : ''}</div>
      ${t.description ? `<p style="white-space:pre-wrap;margin-top:0">${esc(t.description)}</p>` : ''}
      <div class="kv">
        <div><small>العضو المسؤول</small><b>${esc(t.assigneeName || nameOf(t.assigneeId))}</b></div>
        <div><small>موعد التسليم</small><b>${fmtDate(t.dueDate)}</b></div>
        <div><small>القسم</small><b>${esc(t.department || '—')}</b></div>
        <div><small>أُنشئت بواسطة</small><b>${esc(t.createdByName || '—')} · ${fmtDate(t.createdAt)}</b></div>
      </div>
      <div class="section-title">المرفقات</div>${attachHtml(t.attachments)}
      ${t.submittedAt || t.submissionNote ? `<div class="section-title">ما أرسله العضو</div>
        <div class="card" style="background:var(--surface-2)">${t.submissionNote ? `<p style="margin:0 0 8px;white-space:pre-wrap">${esc(t.submissionNote)}</p>` : ''}${(t.submissionLinks || []).filter(safeUrl).map(u => `<a class="attach" href="${esc(safeUrl(u))}" target="_blank" rel="noopener">${icon('link')}${esc(u)}</a>`).join(' ')}<div class="small muted" style="margin-top:6px">أُرسلت ${fmtDateTime(t.submittedAt)}${submittedLate(t) ? ' — <span class="neg">بعد موعد التسليم</span>' : ''}</div></div>` : ''}
      ${t.reviewNote || t.approvedAt ? `<div class="section-title">المراجعة</div><div class="card" style="background:var(--surface-2)">${t.reviewNote ? `<p style="margin:0 0 6px;white-space:pre-wrap">${esc(t.reviewNote)}</p>` : ''}${t.approvedAt ? `<div class="small muted">اعتُمدت ${fmtDateTime(t.approvedAt)} بواسطة ${esc(t.approvedByName)} — النقاط الممنوحة: <b class="gold">${num(t.awardedPoints)}</b></div>` : ''}</div>` : ''}
      ${canRv ? `<div class="section-title">${t.status === 'review' ? 'مراجعة الإنجاز واعتماده' : 'اعتماد مباشر (دون انتظار الإرسال)'}</div>
        <div class="form" id="review-box">
          <div class="form-grid">${field('النقاط المستحقة', `<input class="input num" type="number" id="rv-points" value="${suggested}" step="1">`, { help: late ? `تم خصم ${num(S.settings.taskLatePenalty)} نقاط لتجاوز الموعد (قابلة للتعديل)` : 'النقاط المحددة للمهمة' })}
          ${field('ملاحظة المراجعة', `<input class="input" id="rv-note" placeholder="تظهر للعضو">`)}</div>
          <div class="row">${abtn('اعتماد ومنح النقاط', 'approveTask', t.id, 'success', 'check')}${t.status === 'review' ? abtn('إعادة للتعديل', 'returnTask', t.id, 'danger', 'undo') : ''}</div>
        </div>` : ''}
      ${hist.length ? `<div class="section-title">سجل المهمة</div><div class="timeline">${hist.map(h => `<div>${esc(h.text)}<small>${fmtDateTime(h.at)} · ${esc(h.by)}</small></div>`).join('')}</div>` : ''}`,
    foot: `${taskActions(t, true)}
      ${canEditTask(t) && t.status !== 'done' ? abtn('تعديل', 'editTask', t.id, 'ghost', 'edit') : ''}
      ${canEditTask(t) && !['done', 'cancelled'].includes(t.status) ? abtn('إلغاء المهمة', 'cancelTask', t.id, 'ghost', 'ban') : ''}
      ${canEditTask(t) ? abtn('حذف', 'deleteTask', t.id, 'danger', 'trash') : ''}
      <button class="btn ghost" data-close>إغلاق</button>`
  });
  m.querySelectorAll('[data-act="viewImg"]').forEach(img => img.dataset.src = img.src);
  return m;
}
const histPush = (t, text) => [...(t.history || []), { at: now(), by: S.me.name, text }].slice(-40);
ACT.approveTask = async el => {
  const t = S.tasks.find(x => x.id === el.dataset.id); if (!t || !canReview(t)) return;
  const pts = Math.round(num($('#rv-points')?.value, num(t.points)));
  const note = ($('#rv-note')?.value || '').trim();
  await busy(el, async () => {
    const u = userById(t.assigneeId);
    const b = newBatch();
    b.update(D('tasks', t.id), { status: 'done', reviewNote: note, approvedBy: S.me.id, approvedByName: S.me.name, approvedAt: now(), awardedPoints: pts, updatedAt: now(), history: histPush(t, `اعتماد المهمة ومنح ${pts} نقطة${note ? ' — ' + note : ''}`) });
    if (u && pts) addPoints(b, u, pts, 'task', `إنجاز مهمة: ${t.title}`, { type: 'task', id: t.id });
    notify(b, t.assigneeId, 'task_approved', 'تم اعتماد مهمتك ✔', `«${t.title}» — ${signed(pts)} نقطة${note ? '\n' + note : ''}`, 'tasks/done');
    addLog(b, 'task_approve', `«${t.title}» — ${u?.name || t.assigneeName} — ${signed(pts)} نقطة`, { id: t.assigneeId, name: u?.name || t.assigneeName });
    await b.commit();
  });
  el.closest('.overlay')?.close(); toast('تم اعتماد المهمة وتسجيل النقاط', 'ok');
};
ACT.returnTask = async el => {
  const t = S.tasks.find(x => x.id === el.dataset.id); if (!t || !canReview(t)) return;
  const note = ($('#rv-note')?.value || '').trim();
  if (!note) { $('#rv-note')?.focus(); return toast('اكتب ملاحظة توضح المطلوب تعديله', 'warn'); }
  await busy(el, async () => {
    const b = newBatch();
    b.update(D('tasks', t.id), { status: 'returned', reviewNote: note, updatedAt: now(), history: histPush(t, `إعادة للتعديل: ${note}`) });
    notify(b, t.assigneeId, 'task_returned', 'مهمة معادة للتعديل', `«${t.title}»: ${note}`, 'tasks');
    addLog(b, 'task_return', `«${t.title}» — ${t.assigneeName}: ${note}`, { id: t.assigneeId, name: t.assigneeName });
    await b.commit();
  });
  el.closest('.overlay')?.close(); toast('أُعيدت المهمة للعضو', 'ok');
};
ACT.startTask = async el => {
  const t = S.tasks.find(x => x.id === el.dataset.id); if (!t) return;
  const b = newBatch();
  b.update(D('tasks', t.id), { status: 'progress', startedAt: now(), updatedAt: now(), history: histPush(t, 'بدء التنفيذ') });
  addLog(b, 'task_start', `«${t.title}»`, { id: S.me.id, name: S.me.name });
  await b.commit(); el.closest('.overlay')?.close(); toast('بالتوفيق! المهمة الآن قيد التنفيذ', 'ok');
};
ACT.submitTask = el => {
  const t = S.tasks.find(x => x.id === el.dataset.id); if (!t) return;
  el.closest('.overlay')?.close();
  openModal({
    title: `إرسال «${esc(t.title)}» للمراجعة`,
    body: `<form class="form" data-form="submitTask" id="submit-form" data-id="${t.id}">
      ${t.reviewNote && t.status === 'returned' ? alertBox('warn', `<b>ملاحظة الإدارة:</b> ${esc(t.reviewNote)}`) : ''}
      ${field('وصف ما تم إنجازه', `<textarea class="textarea" name="note" required placeholder="اكتب ملخصاً لما أنجزته…">${esc(t.submissionNote || '')}</textarea>`, { req: true })}
      ${field('روابط العمل (رابط في كل سطر)', `<textarea class="textarea ltr" name="links" rows="3" placeholder="https://drive.google.com/...">${esc((t.submissionLinks || []).join('\n'))}</textarea>`, { help: 'مثال: رابط التصميم على Drive أو المنشور على فيسبوك' })}
      ${t.dueDate && now() > endOfDay(t.dueDate) ? alertBox('warn', 'تجاوزت هذه المهمة موعد التسليم، وقد يُخصم جزء من نقاطها.') : ''}
    </form>`,
    foot: `<button class="btn gold" type="submit" form="submit-form">${icon('send')} إرسال للمراجعة</button><button class="btn ghost" data-close>إلغاء</button>`
  });
};
FORMS.submitTask = async (f, d) => {
  const t = S.tasks.find(x => x.id === f.dataset.id); if (!t) fail('المهمة غير موجودة');
  const links = String(d.links || '').split(/\s+/).map(s => s.trim()).filter(Boolean);
  const bad = links.filter(l => !safeUrl(l)); if (bad.length) fail('روابط غير صالحة (يجب أن تبدأ بـ https://): ' + bad.join(' '));
  const b = newBatch();
  b.update(D('tasks', t.id), { status: 'review', submissionNote: d.note.trim(), submissionLinks: links.slice(0, 10), submittedAt: serverTimestamp(), updatedAt: now(), history: histPush(t, 'إرسال المهمة للمراجعة') });
  addLog(b, 'task_submit', `«${t.title}»`, { id: S.me.id, name: S.me.name });
  await b.commit();
  for (const to of uniq([t.createdBy, S.superUid]).filter(x => x && x !== S.me.id)) {
    addDoc(C('notifications'), { userId: to, type: 'task_submitted', title: 'مهمة بانتظار المراجعة', body: `${S.me.name} أرسل «${t.title}» للمراجعة`, link: 'tasks/review', read: false, byName: S.me.name, createdAt: serverTimestamp() }).catch(() => { });
  }
  toast('تم إرسال المهمة للمراجعة. ستُحتسب النقاط بعد الاعتماد', 'ok');
  return true;
};
ACT.cancelTask = async el => {
  const t = S.tasks.find(x => x.id === el.dataset.id); if (!t) return;
  if (!await confirmDialog(`إلغاء المهمة «${esc(t.title)}»؟`, { danger: true, ok: 'إلغاء المهمة' })) return;
  const b = newBatch();
  b.update(D('tasks', t.id), { status: 'cancelled', updatedAt: now(), history: histPush(t, 'إلغاء المهمة') });
  notify(b, t.assigneeId, 'task_returned', 'تم إلغاء مهمة', `«${t.title}»`, 'tasks');
  addLog(b, 'task_cancel', `«${t.title}» — ${t.assigneeName}`, { id: t.assigneeId, name: t.assigneeName });
  await b.commit(); $$('.overlay').forEach(o => o.close()); toast('تم إلغاء المهمة', 'ok');
};
ACT.deleteTask = async el => {
  const t = S.tasks.find(x => x.id === el.dataset.id); if (!t) return;
  if (!await confirmDialog(`حذف المهمة «${esc(t.title)}» نهائياً؟${t.status === 'done' ? '<br><small class="muted">النقاط الممنوحة سابقاً تبقى في سجل النقاط.</small>' : ''}`, { danger: true, ok: 'حذف' })) return;
  const b = newBatch(); b.delete(D('tasks', t.id)); addLog(b, 'task_delete', `«${t.title}» — ${t.assigneeName}`, { id: t.assigneeId, name: t.assigneeName });
  await b.commit(); $$('.overlay').forEach(o => o.close()); toast('تم حذف المهمة', 'ok');
};

/* ---------- نموذج المهمة ---------- */
ACT.newTask = el => openTaskForm(null, el?.dataset?.id);
ACT.editTask = el => { el.closest('.overlay')?.close(); openTaskForm(el.dataset.id); };
function openTaskForm(id, preUid) {
  const t = id ? S.tasks.find(x => x.id === id) : null;
  const fixedDept = !isSuper() && S.me.perms?.taskDept ? S.me.perms.taskDept : '';
  const taskPts = S.settings.activities.find(a => a.key === 'task')?.points ?? 10;
  const v = { priority: 'normal', points: taskPts, department: fixedDept, assigneeId: preUid || '', dueDate: now() + 7 * DAY, ...(t || {}) };
  S.ui.attach = JSON.parse(JSON.stringify(v.attachments || []));
  const people = workingMembers().concat(t && !workingMembers().some(u => u.id === t.assigneeId) ? [ghostUser(t.assigneeId, t.assigneeName)] : []);
  openModal({
    title: t ? 'تعديل المهمة' : 'مهمة جديدة', size: 'lg',
    body: `<form class="form" data-form="task" id="task-form" data-id="${t?.id || ''}">
      <div class="form-grid">
        ${field('اسم المهمة', `<input class="input" name="title" required value="${esc(v.title || '')}" autofocus>`, { req: true, full: true })}
        ${field('الوصف والتفاصيل', `<textarea class="textarea" name="description">${esc(v.description || '')}</textarea>`, { full: true })}
        ${field('العضو المسؤول', `<select class="select" name="assigneeId" required>${opts([['', '— اختر العضو —'], ...people.map(u => [u.id, `${u.name}${u.department ? ' — ' + u.department : ''}`])], v.assigneeId)}</select>`, { req: true })}
        ${field('القسم المرتبط', fixedDept ? `<input type="hidden" name="department" value="${esc(fixedDept)}"><input class="input" value="${esc(fixedDept)}" disabled>` : `<select class="select" name="department">${opts([['', '— عام —'], ...deptList().map(d => [d, d])], v.department)}</select>`)}
        ${field('تاريخ التسليم', `<input class="input" type="date" name="dueDate" required value="${toDateInput(v.dueDate)}">`, { req: true })}
        ${field('الأولوية', `<select class="select" name="priority">${opts(Object.entries(PRIORITY).map(([k, x]) => [k, x[0]]), v.priority)}</select>`)}
        ${field('النقاط المستحقة عند الإنجاز', `<input class="input num" type="number" name="points" value="${num(v.points)}" step="1">`, { help: 'تُمنح بعد اعتماد المديرة أو المشرف المخوّل' })}
        ${t && t.status !== 'done' ? field('حالة المهمة', `<select class="select" name="status">${opts(['new', 'progress', 'review', 'returned', 'cancelled'].map(k => [k, TSTATUS[k][0]]), t.status)}</select>`, { help: 'لاعتماد المهمة كمكتملة استخدمي زر «اعتماد» في تفاصيلها' }) : ''}
      </div>
      <div class="section-title">المرفقات (روابط أو صور)</div>
      <div id="att-list">${attachEditor()}</div>
      <div class="row">
        <input class="input" id="att-name" placeholder="اسم المرفق" style="flex:1;min-width:140px">
        <input class="input ltr" id="att-url" placeholder="https://..." style="flex:2;min-width:180px">
        <button type="button" class="btn ghost sm" data-act="addLink">${icon('link')} إضافة رابط</button>
        <label class="btn ghost sm">${icon('image')} إرفاق صور<input type="file" accept="image/*" multiple hidden data-change="addImages"></label>
      </div>
      <div class="help">الصور تُضغط تلقائياً وتُحفظ داخل قاعدة البيانات. للملفات الكبيرة (فيديو، PDF) ضع رابط Google Drive.</div>
    </form>`,
    foot: `<button class="btn gold" type="submit" form="task-form">${icon('save')} ${t ? 'حفظ التعديلات' : 'إنشاء المهمة وإشعار العضو'}</button><button class="btn ghost" data-close>إلغاء</button>`
  });
}
const attachEditor = () => S.ui.attach.length ? `<div class="attach-list">${S.ui.attach.map((a, i) => `<span class="attach">${a.type === 'image' ? `<img src="${esc(a.data)}" alt="">` : icon('link')}${esc(a.name || a.url || 'صورة')}<button type="button" data-act="rmAttach" data-i="${i}" aria-label="حذف">✕</button></span>`).join('')}</div>` : '<div class="muted small">لا توجد مرفقات</div>';
ACT.addLink = () => {
  const url = $('#att-url').value.trim(), name = $('#att-name').value.trim();
  if (!safeUrl(url)) return toast('أدخل رابطاً صحيحاً يبدأ بـ https://', 'warn');
  S.ui.attach.push({ type: 'link', name: name || url, url }); $('#att-url').value = ''; $('#att-name').value = '';
  $('#att-list').innerHTML = attachEditor();
};
ACT.rmAttach = el => { S.ui.attach.splice(+el.dataset.i, 1); $('#att-list').innerHTML = attachEditor(); };
CHG.addImages = async el => {
  for (const file of [...el.files].slice(0, 4)) {
    const data = await readImage(file, 1280, 'image/jpeg', .72);
    if (data.length > 350000) { toast(`الصورة ${file.name} كبيرة جداً حتى بعد الضغط`, 'warn'); continue; }
    S.ui.attach.push({ type: 'image', name: file.name, data });
  }
  el.value = ''; $('#att-list').innerHTML = attachEditor();
};
FORMS.task = async (f, d) => {
  const id = f.dataset.id; const old = id ? S.tasks.find(x => x.id === id) : null;
  if (!can('tasks')) fail('ليست لديك صلاحية إدارة المهام');
  const u = userById(d.assigneeId); if (!u) fail('اختر العضو المسؤول');
  if (!d.title.trim()) fail('أدخل اسم المهمة');
  const due = fromDateInput(d.dueDate); if (!due) fail('حدد تاريخ التسليم');
  if (!deptOk(d.department || '')) fail('لا يمكنك إنشاء مهام خارج قسمك');
  const attachments = S.ui.attach.slice(0, 8);
  if (JSON.stringify(attachments).length > 800000) fail('حجم المرفقات كبير جداً، احذف بعض الصور أو استخدم روابط');
  const data = { title: d.title.trim(), description: d.description.trim(), assigneeId: u.id, assigneeName: u.name, department: d.department || '', dueDate: due, priority: d.priority, points: Math.round(num(d.points)), attachments, updatedAt: now() };
  const b = newBatch();
  if (!old) {
    const ref = doc(C('tasks'));
    b.set(ref, { ...data, status: 'new', createdBy: S.me.id, createdByName: S.me.name, createdAt: serverTimestamp(), history: [{ at: now(), by: S.me.name, text: 'إنشاء المهمة' }] });
    notify(b, u.id, 'task_new', 'مهمة جديدة مسندة إليك', `«${data.title}» — التسليم: ${fmtDate(due)} — ${data.points} نقطة`, 'tasks');
    addLog(b, 'task_create', `«${data.title}» ← ${u.name} (${data.points} نقطة، التسليم ${fmtDate(due)})`, u);
    await b.commit(); toast('تم إنشاء المهمة وإشعار العضو', 'ok'); return true;
  }
  if (d.status && d.status !== old.status) data.status = d.status;
  if (old.dueDate !== due) { data.dueNotified = false; data.lateNotified = false; }
  data.history = histPush(old, `تعديل المهمة${data.status ? ' — الحالة: ' + TSTATUS[data.status][0] : ''}`);
  b.update(D('tasks', old.id), data);
  if (old.assigneeId !== u.id) notify(b, u.id, 'task_new', 'مهمة جديدة مسندة إليك', `«${data.title}» — التسليم: ${fmtDate(due)}`, 'tasks');
  else notify(b, u.id, 'task_new', 'تم تحديث مهمة', `«${data.title}» — التسليم: ${fmtDate(due)}`, 'tasks');
  addLog(b, 'task_edit', `«${data.title}» — ${u.name}`, u);
  await b.commit(); toast('تم حفظ المهمة', 'ok'); return true;
};

/* ============================ الاجتماعات والحضور ============================ */
ROUTES.meetings = { title: () => isStaff() ? 'الاجتماعات والحضور' : 'اجتماعاتي', render: pgMeetings };
function meetingSummary(m) {
  const recs = S.attendance.filter(a => a.meetingId === m.id);
  const c = { present: 0, late: 0, absent: 0, excused: 0, pending: 0 };
  recs.forEach(a => c[a.status || 'pending']++);
  const denom = c.present + c.late + c.absent;
  c.rate = denom ? Math.round((c.present + c.late) * 100 / denom) : null;
  c.invited = (m.invitees || []).length;
  return c;
}
function pgMeetings() {
  if (!isStaff()) return pgMyMeetings();
  const f = S.ui.mtf ||= 'upcoming';
  const t0 = startOfDay(now());
  const segs = [['upcoming', 'القادمة'], ['pending', 'بانتظار تسجيل الحضور'], ['done', 'المنعقدة'], ['all', 'الكل']];
  const match = (m, k) => k === 'all' ? true : k === 'done' ? m.finalized : k === 'upcoming' ? !m.finalized && num(m.date) >= t0 : !m.finalized && num(m.date) < t0;
  const list = S.meetings.filter(m => match(m, f)).sort((a, b) => f === 'upcoming' ? a.date - b.date : b.date - a.date);
  const body = list.map(m => { const c = meetingSummary(m); return `<tr class="click" data-act="go" data-to="meeting/${m.id}">
    ${td('الاجتماع', `<b>${esc(m.title)}</b>${m.location ? `<div class="small muted">${esc(m.location)}</div>` : ''}`, 'cell-main')}
    ${td('الموعد', `${fmtWeekday(m.date)}<div class="small muted">${fmtDateTime(m.date)}</div>`)}
    ${td('المدعوون', `<span class="num">${c.invited}</span>`)}
    ${td('الحضور', m.finalized ? `<span class="small"><span class="pos">${c.present}</span> · <span style="color:var(--warning)">${c.late}</span> · <span class="neg">${c.absent}</span> · <span style="color:var(--info)">${c.excused}</span></span>` : '—')}
    ${td('النسبة', m.finalized ? pctBar(c.rate) : '—')}
    ${td('الحالة', m.finalized ? '<span class="badge b-green">تم اعتماد الحضور</span>' : num(m.date) < now() ? '<span class="badge b-orange">بانتظار التسجيل</span>' : '<span class="badge b-blue">قادم</span>')}</tr>`; }).join('');
  const cnt = Object.fromEntries(segs.map(([k]) => [k, S.meetings.filter(m => match(m, k)).length]));
  return `<div class="page">${pageHead('الاجتماعات والحضور', 'سجل حضور مستقل لكل اجتماع · الألوان: حاضر · متأخر · غائب · معتذر', can('attendance') ? `<button class="btn gold" data-act="newMeeting">${icon('plus')} اجتماع جديد</button>` : '')}
    <div class="toolbar"><div class="seg">${segs.map(([k, l]) => `<button class="${f === k ? 'on' : ''}" data-act="mtf" data-v="${k}">${l} <span class="num">${cnt[k]}</span></button>`).join('')}</div></div>
    ${tableWrap(['الاجتماع', 'الموعد', 'المدعوون', 'حاضر · متأخر · غائب · معتذر', 'نسبة الحضور', 'الحالة'], body, emptyBox('calendar', 'لا توجد اجتماعات هنا'))}</div>`;
}
ACT.mtf = el => { S.ui.mtf = el.dataset.v; renderPage(); };
function pgMyMeetings() {
  const recs = [...S.attendance].sort((a, b) => num(b.meetingDate) - num(a.meetingDate));
  const up = recs.filter(a => (a.status || 'pending') === 'pending' && num(a.meetingDate) >= startOfDay(now())).reverse();
  const past = recs.filter(a => !up.includes(a));
  const c = attOf(S.me.id);
  return `<div class="page">${pageHead('اجتماعاتي', 'سجل حضورك وغيابك في اجتماعات الإدارة')}
    <div class="stats">${stat('نسبة الحضور', c.rate == null ? '—' : c.rate + '%', 'percent', 'var(--gold)')}${stat('حضور', c.present, 'check', 'var(--success)')}${stat('تأخر', c.late, 'clock', 'var(--warning)')}${stat('غياب', c.absent, 'x', 'var(--danger)')}${stat('اعتذار مقبول', c.excused, 'info', 'var(--info)')}</div>
    ${up.length ? `<div class="card" style="margin-bottom:16px"><div class="card-head"><h3>${icon('calendar')} الاجتماعات القادمة</h3></div><div class="list">${up.map(a => liRow(`<b>${esc(a.meetingTitle)}</b><small>${fmtWeekday(a.meetingDate)} ${fmtDateTime(a.meetingDate)}${a.location ? ' · ' + esc(a.location) : ''}</small>${a.agenda ? `<div class="small" style="margin-top:4px;white-space:pre-wrap;color:var(--text-2)">${esc(a.agenda)}</div>` : ''}`)).join('')}</div></div>` : ''}
    <div class="card"><div class="card-head"><h3>${icon('log')} سجل الاجتماعات</h3></div>${attendanceList(past)}</div></div>`;
}

ROUTES.meeting = { title: 'تفاصيل الاجتماع', guard: () => isStaff(), render: pgMeeting, live: false };
function pgMeeting(id) {
  const m = S.meetings.find(x => x.id === id);
  if (!m) return `<div class="page">${emptyBox('calendar', 'الاجتماع غير موجود')}</div>`;
  const recs = Object.fromEntries(S.attendance.filter(a => a.meetingId === m.id).map(a => [a.userId, a]));
  const editable = can('attendance');
  const inv = (m.invitees || []).map(uid => ghostUser(uid, recs[uid]?.userName)).sort((a, b) => a.name.localeCompare(b.name, 'ar'));
  const c = meetingSummary(m);
  const rows = inv.map(u => {
    const r = recs[u.id]; const st = r?.status && r.status !== 'pending' ? r.status : '';
    const locked = !editable || (!isSuper() && u.id === S.me.id);
    return `<div class="att-row"><div>${person(u, u.department || u.title || '')}</div>
      <div class="att-opts">${['present', 'late', 'absent', 'excused'].map(s => `<label><input type="radio" name="st_${u.id}" value="${s}" ${st === s ? 'checked' : ''} ${locked ? 'disabled' : ''}><span class="${s}">${s === 'excused' ? 'معتذر' : ATT[s][0]}</span></label>`).join('')}</div>
      <input class="input sm" name="note_${u.id}" value="${esc(r?.note || '')}" placeholder="${locked && !isSuper() && u.id === S.me.id ? 'يسجّل حضورك مشرف آخر أو المديرة' : 'ملاحظة (اختياري)'}" ${locked ? 'disabled' : ''}></div>`;
  }).join('');
  const ap = S.settings.attendancePoints;
  return `<div class="page">
    <div class="row" style="margin-bottom:12px"><button class="btn ghost sm" data-act="go" data-to="meetings">${icon('undo')} كل الاجتماعات</button></div>
    <div class="grid g3">
      <div class="card"><div class="card-head"><h3>${icon('calendar')} ${esc(m.title)}</h3></div>
        <div class="stack" style="gap:10px">
          <div>${m.finalized ? '<span class="badge b-green">تم اعتماد الحضور</span>' : '<span class="badge b-orange">لم يُعتمد الحضور بعد</span>'}</div>
          <div><small class="muted">الموعد</small><div><b>${fmtWeekday(m.date)}</b> ${fmtDateTime(m.date)}</div></div>
          ${m.location ? `<div><small class="muted">المكان</small><div>${esc(m.location)}</div></div>` : ''}
          <div><small class="muted">جدول الأعمال</small><div style="white-space:pre-wrap">${esc(m.agenda || '—')}</div></div>
          <div class="small muted">أنشأه ${esc(m.createdByName || '—')}${m.finalizedBy ? ` · اعتمد الحضور: ${esc(m.finalizedBy)}` : ''}</div>
          ${m.finalized ? `<div class="kv mini"><div><small>حاضر</small><b class="pos num">${c.present}</b></div><div><small>متأخر</small><b class="num" style="color:var(--warning)">${c.late}</b></div><div><small>غائب</small><b class="neg num">${c.absent}</b></div><div><small>معتذر</small><b class="num" style="color:var(--info)">${c.excused}</b></div></div>` : ''}
          ${editable ? `<div class="row">${abtn('تعديل', 'editMeeting', m.id, 'ghost sm', 'edit')}${abtn('حذف', 'deleteMeeting', m.id, 'danger sm', 'trash')}</div>` : ''}
        </div>
        <div class="section-title">محضر / ملاحظات الاجتماع</div>
        <form class="form" data-form="meetingNotes" data-id="${m.id}"><textarea class="textarea" name="notes" ${editable ? '' : 'disabled'} placeholder="القرارات والتوصيات…">${esc(m.notes || '')}</textarea>${editable ? `<button class="btn ghost sm" type="submit">${icon('save')} حفظ المحضر</button>` : ''}</form>
      </div>
      <div class="card span2"><div class="card-head"><h3>${icon('check')} تسجيل الحضور والغياب</h3>${editable ? `<button type="button" class="btn ghost sm" data-act="allPresent">تحديد الجميع «حاضر»</button>` : ''}</div>
        <div class="help" style="margin-bottom:6px">النقاط: حاضر ${signed(num(ap.present))} · متأخر ${signed(num(ap.late))} · غائب ${signed(num(ap.absent))} · معتذر ${signed(num(ap.excused))} — الغياب عن ${meetN(num(S.settings.consecutiveAbsences, 2))} دون عذر يضع العضو «تحت المراقبة» تلقائياً.</div>
        <form data-form="attendance" id="att-form" data-id="${m.id}">${rows || emptyBox('users', 'لا يوجد مدعوون')}
        ${editable && rows ? `<div class="row" style="margin-top:14px"><button class="btn gold" type="submit">${icon('save')} ${m.finalized ? 'حفظ التعديلات على الحضور' : 'حفظ واعتماد الحضور'}</button></div>` : ''}</form>
      </div>
    </div></div>`;
}
ACT.allPresent = () => $$('#att-form .att-opts').forEach(g => { const i = g.querySelector('input[value="present"]:not(:disabled)'); if (i && !g.querySelector('input:checked')) i.checked = true; });
FORMS.meetingNotes = async (f, d) => {
  const m = S.meetings.find(x => x.id === f.dataset.id); if (!m) return;
  const b = newBatch(); b.update(D('meetings', m.id), { notes: d.notes.trim() }); addLog(b, 'meeting_notes', m.title); await b.commit();
  toast('تم حفظ المحضر', 'ok');
};
FORMS.attendance = async (f) => {
  const m = S.meetings.find(x => x.id === f.dataset.id); if (!m) fail('الاجتماع غير موجود');
  if (!can('attendance')) fail('ليست لديك صلاحية تسجيل الحضور');
  const recs = Object.fromEntries(S.attendance.filter(a => a.meetingId === m.id).map(a => [a.userId, a]));
  const ap = S.settings.attendancePoints;
  const b = newBatch(); const changed = []; const missing = []; const cnt = { present: 0, late: 0, absent: 0, excused: 0 };
  for (const uid of m.invitees || []) {
    const input = f.querySelector(`input[name="st_${uid}"]:checked`);
    const locked = f.querySelector(`input[name="st_${uid}"]`)?.disabled;
    const sel = input?.value;
    if (!sel) { if (!locked) missing.push(nameOf(uid)); continue; }
    cnt[sel]++;
    if (locked) continue;
    const note = (f.querySelector(`[name="note_${uid}"]`)?.value || '').trim().slice(0, 300);
    const old = recs[uid]; const oldSt = old?.status || 'pending';
    if (sel === oldSt && note === (old?.note || '')) continue;
    const u = userById(uid);
    const newPts = num(ap[sel]); const delta = newPts - num(old?.pointsAwarded);
    b.set(D('attendance', `${m.id}_${uid}`), { meetingId: m.id, userId: uid, userName: u?.name || old?.userName || '', meetingTitle: m.title, meetingDate: m.date, location: m.location || '', agenda: (m.agenda || '').slice(0, 500), status: sel, note, pointsAwarded: newPts, updatedAt: now(), recordedBy: S.me.name }, { merge: true });
    if (u && delta) addPoints(b, u, delta, 'attendance', oldSt === 'pending' ? `${ATT[sel][0]} — اجتماع: ${m.title}` : `تعديل الحضور (${ATT[oldSt][0]} ← ${ATT[sel][0]}) — اجتماع: ${m.title}`, { type: 'meeting', id: m.id });
    if (sel === 'absent' && oldSt !== 'absent') notify(b, uid, 'absence', 'تسجيل غياب', `تم تسجيل غيابك عن اجتماع «${m.title}» بتاريخ ${fmtDate(m.date)}${num(ap.absent) ? ` (${signed(num(ap.absent))} نقطة)` : ''}. إذا كان لديك عذر تواصل مع مديرة الإدارة.`, 'meetings');
    changed.push(uid);
  }
  if (missing.length && !m.finalized) fail(`حدد حالة الحضور لكل المدعوين. المتبقون: ${missing.join('، ')}`);
  if (!changed.length && m.finalized) return toast('لا توجد تغييرات');
  b.update(D('meetings', m.id), { finalized: true, finalizedAt: now(), finalizedBy: S.me.name });
  addLog(b, 'attendance', `${m.title} (${fmtDate(m.date)}): حاضر ${cnt.present}، متأخر ${cnt.late}، غائب ${cnt.absent}، معتذر ${cnt.excused}${m.finalized ? ' — تعديل' : ''}`);
  await b.commit();
  toast('تم حفظ الحضور واحتساب النقاط', 'ok');
  await checkConsecutiveAbsences(changed);
  renderPage();
};
// آلية اكتشاف الغياب المتتالي دون عذر مقبول
async function checkConsecutiveAbsences(uids) {
  const N = Math.max(1, Math.round(num(S.settings.consecutiveAbsences, 2)));
  const b = newBatch(); const hits = [];
  for (const uid of uniq(uids)) {
    const u = userById(uid);
    if (!u || u.role === 'superadmin' || !notSelf(uid)) continue;
    const recs = S.attendance.filter(a => a.userId === uid && a.status && a.status !== 'pending').sort((a, b) => num(b.meetingDate) - num(a.meetingDate));
    const ids = [];
    for (const r of recs) { if (r.status === 'absent') ids.push(r.meetingId); else break; }
    if (ids.length < N) continue;
    const alertId = `abs_${uid}_${ids[0]}`;
    if (S.alerts.some(a => a.id === alertId)) continue;
    const msg = `غاب ${u.name} عن ${meetN(ids.length)} دون عذر مقبول`;
    b.set(D('alerts', alertId), { type: 'absence', userId: uid, userName: u.name, streak: ids.length, meetingIds: ids, status: 'open', message: msg, createdBy: S.me.name, createdAt: serverTimestamp() });
    if (!['watch', 'suspended', 'excluded', 'withdrawn'].includes(u.status)) b.update(D('users', uid), { status: 'watch', prevStatus: u.status, statusChangedAt: now() });
    notify(b, uid, 'absence_alert', '⚠️ تنبيه: غياب متتالٍ عن الاجتماعات',
      `تم تسجيل غيابك عن ${meetN(ids.length)} دون عذر مقبول، وتم وضع عضويتك «تحت المراقبة».\nيرجى مراجعة وضعك الإداري مع مديرة الإدارة في أقرب وقت.\nتنبيه: تكرار عدم الالتزام قد يؤدي إلى إقصائك من الإدارة واستبدالك.`, 'home');
    if (S.superUid && S.superUid !== S.me.id) notify(b, S.superUid, 'absence_alert_admin', 'حالة غياب متتالٍ تحتاج قرارك', msg, 'cases');
    addLog(b, 'alert_absence', msg, u);
    hits.push(u.name);
  }
  if (b.size) { await b.commit(); toast(`⚠️ غياب متتالٍ: ${hits.join('، ')} — وُضع تحت المراقبة وأُرسل تنبيه`, 'warn'); }
}

ACT.newMeeting = () => openMeetingForm();
ACT.editMeeting = el => openMeetingForm(el.dataset.id);
function openMeetingForm(id) {
  const m = id ? S.meetings.find(x => x.id === id) : null;
  const recs = m ? Object.fromEntries(S.attendance.filter(a => a.meetingId === m.id).map(a => [a.userId, a])) : {};
  const next = new Date(); next.setDate(next.getDate() + 1); next.setHours(18, 0, 0, 0);
  const v = { date: next.getTime(), invitees: workingMembers().map(u => u.id), ...(m || {}) };
  const people = uniq([...workingMembers().map(u => u.id), ...(m?.invitees || [])]).map(uid => ghostUser(uid, recs[uid]?.userName));
  openModal({
    title: m ? 'تعديل الاجتماع' : 'اجتماع جديد', size: 'lg',
    body: `<form class="form" data-form="meeting" id="meeting-form" data-id="${m?.id || ''}">
      <div class="form-grid">
        ${field('عنوان الاجتماع', `<input class="input" name="title" required value="${esc(v.title || '')}" autofocus>`, { req: true })}
        ${field('التاريخ والوقت', `<input class="input" type="datetime-local" name="date" required value="${toDTInput(v.date)}">`, { req: true })}
        ${field('المكان', `<input class="input" name="location" value="${esc(v.location || '')}" placeholder="مقر الاتحاد / أونلاين">`, { full: true })}
        ${field('جدول الأعمال', `<textarea class="textarea" name="agenda" placeholder="1- …&#10;2- …">${esc(v.agenda || '')}</textarea>`, { full: true })}
      </div>
      <div class="section-title">الأعضاء المطلوب حضورهم</div>
      <div class="row" style="margin-bottom:8px"><button type="button" class="btn ghost xs" data-act="invAll" data-v="1">تحديد الكل</button><button type="button" class="btn ghost xs" data-act="invAll" data-v="0">إلغاء التحديد</button>${deptList().map(d => `<button type="button" class="btn ghost xs" data-act="invDept" data-d="${esc(d)}">${esc(d)}</button>`).join('')}</div>
      <div class="checks">${people.map(u => { const locked = m && recs[u.id] && recs[u.id].status && recs[u.id].status !== 'pending'; return `<label class="check"><input type="checkbox" name="invitees[]" value="${u.id}" data-dept="${esc(u.department || '')}" ${v.invitees.includes(u.id) ? 'checked' : ''} ${locked ? 'disabled' : ''}> ${esc(u.name)}${locked ? ' <small class="muted">(مسجّل)</small>' : ''}</label>`; }).join('') || '<span class="muted">أضيفي أعضاء أولاً</span>'}</div>
      <div class="help">سيصل لكل مدعو إشعار بموعد الاجتماع وجدول أعماله.</div>
    </form>`,
    foot: `<button class="btn gold" type="submit" form="meeting-form">${icon('save')} ${m ? 'حفظ التعديلات' : 'إنشاء الاجتماع وإرسال الدعوات'}</button><button class="btn ghost" data-close>إلغاء</button>`
  });
}
ACT.invAll = el => $$('#meeting-form input[name="invitees[]"]:not(:disabled)').forEach(i => i.checked = el.dataset.v === '1');
ACT.invDept = el => $$('#meeting-form input[name="invitees[]"]:not(:disabled)').forEach(i => { if (i.dataset.dept === el.dataset.d) i.checked = true; });
FORMS.meeting = async (f, d) => {
  if (!can('attendance')) fail('ليست لديك صلاحية إدارة الاجتماعات');
  const id = f.dataset.id; const m = id ? S.meetings.find(x => x.id === id) : null;
  const date = fromDTInput(d.date); if (!date) fail('حدد موعد الاجتماع');
  const recs = m ? Object.fromEntries(S.attendance.filter(a => a.meetingId === m.id).map(a => [a.userId, a])) : {};
  const locked = m ? (m.invitees || []).filter(uid => recs[uid]?.status && recs[uid].status !== 'pending') : [];
  const invitees = uniq([...(d.invitees || []), ...locked]);
  if (!invitees.length) fail('اختر الأعضاء المطلوب حضورهم');
  const data = { title: d.title.trim(), date, location: d.location.trim(), agenda: d.agenda.trim(), invitees };
  const b = newBatch();
  const ref = m ? D('meetings', m.id) : doc(C('meetings'));
  const mid = ref.id;
  const attBase = uid => ({ meetingId: mid, userId: uid, userName: nameOf(uid), meetingTitle: data.title, meetingDate: date, location: data.location, agenda: data.agenda.slice(0, 500), updatedAt: now() });
  if (!m) {
    b.set(ref, { ...data, finalized: false, notes: '', createdBy: S.me.id, createdByName: S.me.name, createdAt: serverTimestamp() });
    for (const uid of invitees) {
      b.set(D('attendance', `${mid}_${uid}`), { ...attBase(uid), status: 'pending', note: '', pointsAwarded: 0 });
      notify(b, uid, 'meeting', `دعوة لاجتماع: ${data.title}`, `${fmtWeekday(date)} ${fmtDateTime(date)}${data.location ? ' — ' + data.location : ''}${data.agenda ? '\nجدول الأعمال:\n' + data.agenda : ''}`, 'meetings');
    }
    addLog(b, 'meeting_create', `${data.title} — ${fmtDateTime(date)} — ${invitees.length} مدعو`);
    await b.commit(); toast('تم إنشاء الاجتماع وإرسال الدعوات', 'ok'); f.closest('.overlay')?.close(); go(`meeting/${mid}`); return;
  }
  b.update(ref, data);
  const before = new Set(m.invitees || []);
  for (const uid of invitees) {
    if (!before.has(uid)) { b.set(D('attendance', `${mid}_${uid}`), { ...attBase(uid), status: 'pending', note: '', pointsAwarded: 0 }); notify(b, uid, 'meeting', `دعوة لاجتماع: ${data.title}`, `${fmtWeekday(date)} ${fmtDateTime(date)}`, 'meetings'); }
    else if (recs[uid]) b.update(D('attendance', recs[uid].id), { meetingTitle: data.title, meetingDate: date, location: data.location, agenda: data.agenda.slice(0, 500) });
  }
  for (const uid of before) if (!invitees.includes(uid) && recs[uid]) b.delete(D('attendance', recs[uid].id));
  addLog(b, 'meeting_edit', `${data.title} — ${fmtDateTime(date)}`);
  await b.commit(); toast('تم حفظ الاجتماع', 'ok'); f.closest('.overlay')?.close(); renderPage();
};
ACT.deleteMeeting = async el => {
  const m = S.meetings.find(x => x.id === el.dataset.id); if (!m) return;
  const recs = S.attendance.filter(a => a.meetingId === m.id);
  const withPts = recs.filter(r => num(r.pointsAwarded));
  if (!isSuper() && recs.some(r => r.userId === S.me.id && r.status !== 'pending')) return toast('هذا الاجتماع يتضمن حضورك المسجّل، لذلك تحذفه المديرة فقط', 'warn');
  if (!await confirmDialog(`حذف اجتماع «${esc(m.title)}» وسجل حضوره؟${withPts.length ? `<br><small class="muted">سيتم عكس نقاط الحضور لـ ${withPts.length} عضو تلقائياً.</small>` : ''}`, { danger: true, ok: 'حذف' })) return;
  const b = newBatch();
  for (const r of recs) {
    const u = userById(r.userId);
    if (u && num(r.pointsAwarded) && notSelf(u.id)) addPoints(b, u, -num(r.pointsAwarded), 'attendance', `إلغاء اجتماع محذوف: ${m.title}`, { type: 'meeting', id: m.id });
    b.delete(D('attendance', r.id));
  }
  b.delete(D('meetings', m.id));
  addLog(b, 'meeting_delete', `${m.title} — ${fmtDateTime(m.date)}`);
  await b.commit(); toast('تم حذف الاجتماع', 'ok'); go('meetings');
};

/* ============================ النقاط ============================ */
ROUTES.points = { title: () => isStaff() ? 'نظام النقاط' : 'نقاطي', render: pgPoints };
const catLabel = k => k === 'attendance' ? 'الحضور والغياب' : k === 'task' ? 'إنجاز المهام' : (S.settings.activities.find(a => a.key === k)?.label || (k === 'other' ? 'أخرى' : k || '—'));
function pointsTable(list, showMember = true, max = 400) {
  list = [...list].sort((a, b) => tms(b.createdAt) - tms(a.createdAt));
  const body = list.slice(0, max).map(p => `<tr>${td('التاريخ', `<span class="small">${fmtDateTime(p.createdAt)}</span>`)}${showMember ? td('العضو', `<b>${esc(p.userName || nameOf(p.userId))}</b>`, 'cell-main') : ''}${td('النقاط', ptsHtml(num(p.amount)))}${td('السبب', esc(p.reason))}${td('التصنيف', `<span class="small muted">${esc(catLabel(p.category))}</span>`)}${td('المسؤول', esc(p.byName))}${td('الرصيد بعدها', `<span class="num">${pn(p.balanceAfter)}</span>`)}</tr>`).join('');
  return tableWrap(['التاريخ', ...(showMember ? ['العضو'] : []), 'النقاط', 'السبب', 'التصنيف', 'المسؤول', 'الرصيد'], body, emptyBox('award', 'لا توجد عمليات نقاط')) + (list.length > max ? `<div class="muted small" style="margin-top:8px">يُعرض أحدث ${max} عملية من ${list.length}. استخدمي التقارير أو Excel للسجل الكامل.</div>` : '');
}
function pgPoints() {
  if (!isStaff()) {
    const u = S.me; const lt = levelTarget(u); const lv = levelOf(u);
    return `<div class="page">${pageHead('نقاطي', 'كل عملية إضافة أو خصم مع سببها وتاريخها والمسؤول عنها')}
      <div class="stats">${stat('رصيدي الحالي', pn(u.points), 'award', 'var(--gold)')}${stat(`نقاط آخر ${S.settings.periodDays} يوماً`, signed(periodScore(u.id)), 'trend', 'var(--royal-400)', lv === 'new' ? 'ضمن فترة السماح للأعضاء الجدد' : lt.need ? `تحتاج ${lt.need} نقطة لمستوى «${lt.to}»` : 'أعلى مستوى 🎉')}${stat('مستوى النشاط', LEVEL[lv][0], 'target', 'var(--success)')}</div>
      <div class="card">${pointsTable(S.points, false)}</div></div>`;
  }
  const f = S.ui.pf ||= { member: '', type: '', cat: '', from: '', to: '' };
  let list = S.points;
  if (f.member) list = list.filter(p => p.userId === f.member);
  if (f.type) list = list.filter(p => f.type === 'add' ? num(p.amount) > 0 : num(p.amount) < 0);
  if (f.cat) list = list.filter(p => p.category === f.cat);
  if (f.from) list = list.filter(p => tms(p.createdAt) >= fromDateInput(f.from));
  if (f.to) list = list.filter(p => tms(p.createdAt) <= endOfDay(fromDateInput(f.to)));
  const lb = currentMembers().map(u => [u, num(u.points), periodScore(u.id)]).sort((a, b) => b[1] - a[1]);
  const cats = uniq(['attendance', 'task', ...S.settings.activities.map(a => a.key), 'other']);
  return `<div class="page">${pageHead('نظام النقاط', 'رصيد مركزي لكل عضو يتغير حسب نشاطه ومساهماته', `${can('points') ? `<button class="btn gold" data-act="pointsModal">${icon('plus')} إضافة / خصم نقاط</button>` : ''}<button class="btn ghost" data-act="exportPoints">${icon('sheet')} Excel</button>`)}
    <div class="grid g3">
      <div class="card"><div class="card-head"><h3>${icon('award')} ترتيب الأعضاء</h3><span class="small muted">الإجمالي (الفترة)</span></div>
        ${lb.length ? `<div class="list">${lb.slice(0, 15).map(([u, p, ps], i) => liRow(`<div class="row" style="gap:10px;flex-wrap:nowrap"><b class="num" style="width:22px;color:${i < 3 ? 'var(--gold)' : 'var(--muted)'}">${i + 1}</b>${person(u)}</div>`, `<span class="pts num">${pn(p)}</span><span class="small muted num">(${signed(ps)})</span>`)).join('')}</div>` : emptyBox('users', 'لا يوجد أعضاء')}</div>
      <div class="span2"><div class="toolbar">
        <select class="select" data-change="pf" data-k="member">${opts([['', 'كل الأعضاء'], ...members().map(u => [u.id, u.name])], f.member)}</select>
        <select class="select" data-change="pf" data-k="type">${opts([['', 'إضافة وخصم'], ['add', 'الإضافات فقط'], ['deduct', 'الخصومات فقط']], f.type)}</select>
        <select class="select" data-change="pf" data-k="cat">${opts([['', 'كل التصنيفات'], ...cats.map(k => [k, catLabel(k)])], f.cat)}</select>
        <input class="input" type="date" style="width:auto" data-change="pf" data-k="from" value="${esc(f.from)}" title="من">
        <input class="input" type="date" style="width:auto" data-change="pf" data-k="to" value="${esc(f.to)}" title="إلى">
      </div>${pointsTable(list)}</div>
    </div></div>`;
}
CHG.pf = el => { S.ui.pf[el.dataset.k] = el.value; renderPage(); };
ACT.exportPoints = async () => {
  const rows = [...S.points].sort((a, b) => tms(b.createdAt) - tms(a.createdAt)).map(p => [fmtDateTime(p.createdAt), p.userName, num(p.amount), p.reason, catLabel(p.category), p.byName, num(p.balanceAfter)]);
  await exportXLSX(`سجل-النقاط-${toDateInput(now())}.xlsx`, [{ name: 'سجل النقاط', rows: [['التاريخ', 'العضو', 'النقاط', 'السبب', 'التصنيف', 'المسؤول', 'الرصيد بعدها'], ...rows] }, { name: 'الأرصدة', rows: [['العضو', 'الرصيد', `نقاط آخر ${S.settings.periodDays} يوماً`, 'مستوى النشاط'], ...members().map(u => [u.name, num(u.points), periodScore(u.id), LEVEL[levelOf(u)][0]])] }]);
};
ACT.pointsModal = el => {
  if (!can('points')) return toast('ليست لديك صلاحية تسجيل النقاط', 'err');
  el?.closest?.('.overlay')?.close();
  const pre = el?.dataset?.id || '';
  const list = workingMembers().filter(u => notSelf(u.id));
  const acts = S.settings.activities;
  openModal({
    title: 'إضافة / خصم نقاط', size: 'lg',
    body: `<form class="form" data-form="points" id="points-form">
      <div class="form-grid">
        ${field('النشاط', `<select class="select" name="cat" data-change="ptsAct">${opts([...acts.map(a => [a.key, `${a.label} (${signed(num(a.points))})`]), ['other', 'أخرى (سبب مخصص)']], acts[0]?.key)}</select>`)}
        ${field('نوع العملية', `<div class="seg" style="width:100%"><label class="check" style="padding:6px 10px"><input type="radio" name="mode" value="add" ${num(acts[0]?.points) >= 0 ? 'checked' : ''}> إضافة</label><label class="check" style="padding:6px 10px"><input type="radio" name="mode" value="deduct" ${num(acts[0]?.points) < 0 ? 'checked' : ''}> خصم</label></div>`)}
        ${field('عدد النقاط', `<input class="input num" type="number" min="1" step="1" name="amount" required value="${Math.abs(num(acts[0]?.points, 5)) || 5}">`, { req: true })}
        ${field('السبب', `<input class="input" name="reason" required value="${esc(acts[0]?.label || '')}">`, { req: true, help: 'يظهر للعضو في سجل نقاطه' })}
      </div>
      <div class="section-title">الأعضاء</div>
      <div class="row" style="margin-bottom:8px"><input class="input sm" placeholder="بحث…" data-input="ptsFilter" style="max-width:240px"><button type="button" class="btn ghost xs" data-act="ptsAll" data-v="1">تحديد الكل</button><button type="button" class="btn ghost xs" data-act="ptsAll" data-v="0">إلغاء</button></div>
      <div class="checks" id="pts-members">${list.map(u => `<label class="check" data-name="${esc(u.name)}"><input type="checkbox" name="members[]" value="${u.id}" ${u.id === pre ? 'checked' : ''}> ${esc(u.name)} <small class="muted num">(${num(u.points)})</small></label>`).join('') || '<span class="muted">لا يوجد أعضاء</span>'}</div>
    </form>`,
    foot: `<button class="btn gold" type="submit" form="points-form">${icon('check')} تسجيل النقاط</button><button class="btn ghost" data-close>إلغاء</button>`
  });
};
CHG.ptsAct = el => {
  const f = el.closest('form'); const a = S.settings.activities.find(x => x.key === el.value);
  if (!a) { f.reason.value = ''; f.reason.focus(); return; }
  f.amount.value = Math.abs(num(a.points)) || 1; f.reason.value = a.label;
  f.querySelector(`input[name=mode][value=${num(a.points) < 0 ? 'deduct' : 'add'}]`).checked = true;
};
INP.ptsFilter = el => { const q = el.value.trim(); $$('#pts-members label').forEach(l => l.classList.toggle('hidden', q && !l.dataset.name.includes(q))); };
ACT.ptsAll = el => $$('#pts-members label:not(.hidden) input').forEach(i => i.checked = el.dataset.v === '1');
FORMS.points = async (f, d) => {
  const ids = d.members || []; if (!ids.length) fail('اختر عضواً واحداً على الأقل');
  const amt = Math.abs(Math.round(num(d.amount))); if (!amt) fail('أدخل عدد النقاط');
  const reason = d.reason.trim(); if (!reason) fail('اكتب سبب العملية');
  const val = d.mode === 'deduct' ? -amt : amt;
  const b = newBatch(); const names = [];
  for (const id of ids) {
    const u = userById(id); if (!u || !notSelf(id)) continue;
    addPoints(b, u, val, d.cat || 'other', reason);
    notify(b, id, 'points', val > 0 ? `حصلت على ${val} نقطة 🎉` : `تم خصم ${-val} نقطة`, `${reason} — رصيدك الآن ${pn(u.points)} نقطة`, 'points');
    addLog(b, val > 0 ? 'points_add' : 'points_deduct', `${u.name}: ${signed(val)} — ${reason}`, u);
    names.push(u.name);
  }
  await b.commit();
  toast(`تم تسجيل ${signed(val)} نقطة لـ ${names.length} عضو`, 'ok');
  return true;
};

/* ============================ التقييمات والملاحظات ============================ */
ROUTES.evaluations = { title: () => isStaff() ? 'التقييمات والملاحظات' : 'تقييماتي وملاحظات الإدارة', render: pgEvaluations };
function evalCards(list, showMember = false) {
  if (!list.length) return emptyBox('star', 'لا توجد تقييمات بعد');
  return `<div class="grid g2">${list.map(e => `<div class="card" style="background:var(--surface-2)">
    <div class="row between">${showMember ? `<b>${esc(e.userName)}</b>` : `<b>تقييم ${fmtDate(e.createdAt)}</b>`}${stars(e.overall)}</div>
    <div class="stack" style="gap:6px;margin-top:10px">${EVAL_CRITERIA.map(([k, l]) => `<div class="bar" style="grid-template-columns:150px 1fr 28px"><span class="name small">${l}</span><span class="track"><i style="width:${num(e.scores?.[k]) * 20}%"></i></span><span class="v num small">${num(e.scores?.[k])}</span></div>`).join('')}</div>
    ${e.note ? `<p style="margin:10px 0 0;white-space:pre-wrap;color:var(--text-2)">${esc(e.note)}</p>` : ''}
    <div class="small muted" style="margin-top:8px">${esc(e.byName)} · ${fmtDateTime(e.createdAt)}</div></div>`).join('')}</div>`;
}
function notesList(list, showMember = false) {
  list = [...list].sort((a, b) => tms(b.createdAt) - tms(a.createdAt));
  if (!list.length) return emptyBox('message', 'لا توجد ملاحظات');
  return `<div class="list">${list.map(n => liRow(`<div class="row" style="gap:8px">${badge(NOTE_KIND, n.kind || 'note')}${showMember ? `<b>${esc(n.userName)}</b>` : ''}${isStaff() && !n.visibleToMember ? '<span class="badge b-gray plain">داخلية</span>' : ''}</div><div style="margin-top:6px;white-space:pre-wrap">${esc(n.text)}</div><small>${esc(n.byName)} · ${fmtDateTime(n.createdAt)}</small>`, isStaff() && (isSuper() || n.byId === S.me.id) ? abtn('', 'delNote', n.id, 'ghost xs', 'trash') : '')).join('')}</div>`;
}
function pgEvaluations() {
  if (!isStaff()) return `<div class="page">${pageHead('تقييماتي وملاحظات الإدارة', 'تقييمات الأداء والملاحظات التي تصلك من الإدارة')}
    <div class="stats">${stat('متوسط تقييمي', avgEval(S.me.id) == null ? '—' : bidi(avgEval(S.me.id).toFixed(1) + ' / 5'), 'star', 'var(--gold)')}${stat('عدد التقييمات', S.evaluations.length, 'file', 'var(--royal-400)')}${stat('الإنذارات', warningsOf(S.me.id), 'alert', 'var(--danger)')}</div>
    <div class="card" style="margin-bottom:16px"><div class="card-head"><h3>${icon('star')} التقييمات</h3></div>${evalCards(evalsOf(S.me.id))}</div>
    <div class="card" style="margin-bottom:16px"><div class="card-head"><h3>${icon('message')} ملاحظات الإدارة</h3></div>${notesList(S.notes)}</div>
    <div class="card"><div class="card-head"><h3>${icon('gavel')} القرارات الإدارية</h3></div>${decisionsList(S.decisions)}</div></div>`;
  const tab = S.ui.etab || 'need';
  const need = workingMembers().filter(u => !inGrace(u) && needsEval(u) && notSelf(u.id));
  const tabs = [['need', 'يحتاجون تقييماً', need.length], ['evals', 'كل التقييمات', S.evaluations.length], ['notes', 'الملاحظات والتقارير', S.notes.length]];
  let content = '';
  if (tab === 'need') content = need.length ? `<div class="list">${need.map(u => { const l = evalsOf(u.id)[0]; return liRow(person(u, l ? `آخر تقييم ${fmtRel(l.createdAt)} (${num(l.overall).toFixed(1)}/5)` : 'لم يُقيَّم بعد'), can('evaluate') ? abtn('تقييم', 'evalMember', u.id, 'gold sm', 'star') : ''); }).join('')}</div>` : emptyBox('check', 'كل الأعضاء مُقيَّمون', `يُطلب تقييم كل عضو كل ${S.settings.evaluationEveryDays} يوماً`);
  if (tab === 'evals') content = evalCards([...S.evaluations].sort((a, b) => tms(b.createdAt) - tms(a.createdAt)), true);
  if (tab === 'notes') content = notesList(S.notes, true);
  return `<div class="page">${pageHead('التقييمات والملاحظات', 'تقييم أداء الأعضاء وتفاعلهم وإضافة الملاحظات والتقارير', `${can('evaluate') ? `<button class="btn gold" data-act="evalMember">${icon('star')} تقييم جديد</button>` : ''}${can('notes') ? `<button class="btn ghost" data-act="noteMember">${icon('message')} ملاحظة / تقرير</button>` : ''}`)}
    <div class="card"><div class="tabs">${tabs.map(([k, l, n]) => `<button class="${tab === k ? 'on' : ''}" data-act="etab" data-v="${k}">${l} <span class="muted num">(${n})</span></button>`).join('')}</div>${content}</div></div>`;
}
ACT.etab = el => { S.ui.etab = el.dataset.v; renderPage(); };
const memberSelect = (pre, name = 'userId') => `<select class="select" name="${name}" required>${opts([['', '— اختر العضو —'], ...workingMembers().filter(u => notSelf(u.id)).map(u => [u.id, u.name])], pre)}</select>`;
ACT.evalMember = el => {
  if (!can('evaluate')) return toast('ليست لديك صلاحية التقييم', 'err');
  const pre = el?.dataset?.id || '';
  openModal({
    title: 'تقييم أداء عضو',
    body: `<form class="form" data-form="evaluation" id="eval-form">
      ${field('العضو', memberSelect(pre), { req: true })}
      <div class="stack" style="gap:10px">${EVAL_CRITERIA.map(([k, l]) => `<div class="row between"><span>${l}</span><span class="stars" data-k="${k}">${[1, 2, 3, 4, 5].map(i => `<button type="button" data-act="star" data-v="${i}" aria-label="${i}">★</button>`).join('')}</span><input type="hidden" name="s_${k}" value=""></div>`).join('')}</div>
      ${field('ملاحظات التقييم', `<textarea class="textarea" name="note" placeholder="نقاط القوة، ما يحتاج تحسيناً…"></textarea>`, { help: 'يظهر التقييم والملاحظة للعضو في لوحته' })}
    </form>`,
    foot: `<button class="btn gold" type="submit" form="eval-form">${icon('check')} حفظ التقييم</button><button class="btn ghost" data-close>إلغاء</button>`
  });
};
ACT.star = el => {
  const box = el.closest('.stars'); const v = +el.dataset.v;
  $$('button', box).forEach(b => b.classList.toggle('on', +b.dataset.v <= v));
  box.parentElement.querySelector(`input[name="s_${box.dataset.k}"]`).value = v;
};
FORMS.evaluation = async (f, d) => {
  const u = userById(d.userId); if (!u) fail('اختر العضو');
  const scores = {};
  for (const [k, l] of EVAL_CRITERIA) { const v = num(d['s_' + k]); if (v < 1 || v > 5) fail(`حدد تقييم «${l}»`); scores[k] = v; }
  const overall = Math.round(Object.values(scores).reduce((a, b) => a + b, 0) / EVAL_CRITERIA.length * 10) / 10;
  const b = newBatch();
  b.set(doc(C('evaluations')), { userId: u.id, userName: u.name, scores, overall, note: d.note.trim(), byId: S.me.id, byName: S.me.name, createdAt: serverTimestamp() });
  notify(b, u.id, 'evaluation', 'صدر تقييم جديد لأدائك', `التقييم العام: ${overall} / 5${d.note.trim() ? '\n' + d.note.trim() : ''}`, 'evaluations');
  addLog(b, 'evaluation', `${u.name}: ${overall}/5`, u);
  await b.commit(); toast('تم حفظ التقييم وإشعار العضو', 'ok'); return true;
};
ACT.noteMember = el => {
  if (!can('notes')) return toast('ليست لديك صلاحية إضافة الملاحظات', 'err');
  const pre = el?.dataset?.id || '';
  openModal({
    title: 'ملاحظة / تقرير عن عضو',
    body: `<form class="form" data-form="note" id="note-form">
      <div class="form-grid">${field('العضو', memberSelect(pre), { req: true })}${field('النوع', `<select class="select" name="kind">${opts(Object.entries(NOTE_KIND).map(([k, v]) => [k, v[0]]), 'note')}</select>`)}</div>
      ${field('النص', `<textarea class="textarea" name="text" required></textarea>`, { req: true })}
      <label class="check"><input type="checkbox" name="visible" checked> إظهارها للعضو (إن لم تُحدَّد تبقى ملاحظة داخلية للإدارة)</label>
    </form>`,
    foot: `<button class="btn gold" type="submit" form="note-form">${icon('save')} حفظ</button><button class="btn ghost" data-close>إلغاء</button>`
  });
};
FORMS.note = async (f, d) => {
  const u = userById(d.userId); if (!u) fail('اختر العضو');
  if (!d.text.trim()) fail('اكتب نص الملاحظة');
  const b = newBatch();
  b.set(doc(C('notes')), { userId: u.id, userName: u.name, kind: d.kind, text: d.text.trim(), visibleToMember: !!d.visible, byId: S.me.id, byName: S.me.name, createdAt: serverTimestamp() });
  if (d.visible) notify(b, u.id, 'note', `${NOTE_KIND[d.kind][0]} من الإدارة`, d.text.trim(), 'evaluations');
  addLog(b, 'note', `${NOTE_KIND[d.kind][0]} — ${u.name}${d.visible ? '' : ' (داخلية)'}`, u);
  await b.commit(); toast('تم الحفظ', 'ok'); return true;
};
ACT.delNote = async el => { if (!await confirmDialog('حذف هذه الملاحظة؟', { danger: true, ok: 'حذف' })) return; await deleteDoc(D('notes', el.dataset.id)); toast('تم الحذف', 'ok'); };

/* ============================ الحالات والقرارات ============================ */
ROUTES.cases = { title: 'الحالات والقرارات الإدارية', guard: () => isSuper(), render: pgCases };
function pgCases() {
  const open = S.alerts.filter(a => a.status === 'open').sort((a, b) => tms(b.createdAt) - tms(a.createdAt));
  const resolved = S.alerts.filter(a => a.status !== 'open').sort((a, b) => tms(b.resolvedAt) - tms(a.resolvedAt)).slice(0, 30);
  const decs = [...S.decisions].sort((a, b) => tms(b.createdAt) - tms(a.createdAt));
  const out = members().filter(u => ['excluded', 'withdrawn'].includes(u.status));
  const decBody = decs.slice(0, 200).map(x => `<tr>${td('التاريخ', `<span class="small">${fmtDateTime(x.createdAt)}</span>`)}${td('العضو', `<b>${esc(x.userName)}</b>`, 'cell-main')}${td('القرار', badge(DECISION, x.type))}${td('السبب', esc(x.reason))}${td('بواسطة', esc(x.byName))}</tr>`).join('');
  return `<div class="page">${pageHead('الحالات والقرارات الإدارية', 'التنبيهات والإنذارات وقرارات التجميد والإقصاء والاستبدال — لا يُقصى أي عضو آلياً دون اعتمادك', `<button class="btn gold" data-act="newDecision">${icon('gavel')} قرار إداري جديد</button>`)}
    <div class="grid g2">
      <div class="card"><div class="card-head"><h3>${icon('alert')} حالات مفتوحة تنتظر قرارك</h3><span class="badge ${open.length ? 'b-red' : 'b-gray'} plain num">${open.length}</span></div>
        ${open.length ? `<div class="list">${open.map(a => liRow(`<div class="row" style="gap:8px">${badge(ALERT_TYPE, a.type)}<b>${esc(a.userName)}</b></div><div class="small" style="margin-top:4px">${esc(a.message)}</div><small>${fmtRel(a.createdAt)}</small>`, abtn('مراجعة واتخاذ قرار', 'openCase', a.id, 'gold sm'))).join('')}</div>` : emptyBox('check', 'لا توجد حالات مفتوحة')}</div>
      <div class="card"><div class="card-head"><h3>${icon('swap')} الإقصاء والاستبدال</h3></div>
        ${out.length ? `<div class="list">${out.map(u => liRow(person(u, `${STATUS[u.status][0]} · ${fmtDate(u.statusChangedAt)}`), u.replacedBy ? `<span class="badge b-green plain">البديل: ${esc(nameOf(u.replacedBy))}</span>` : abtn('تعيين بديل', 'assignReplacement', u.id, 'ghost sm', 'swap'))).join('')}</div>` : emptyBox('users', 'لا يوجد أعضاء مستبعدون')}</div>
    </div>
    <div class="card" style="margin-top:16px"><div class="card-head"><h3>${icon('gavel')} سجل القرارات والإنذارات</h3></div>${tableWrap(['التاريخ', 'العضو', 'القرار', 'السبب', 'بواسطة'], decBody, emptyBox('gavel', 'لا توجد قرارات بعد'))}</div>
    ${resolved.length ? `<details class="alert-group" style="margin-top:16px"><summary>${icon('check')} حالات تمت معالجتها (${resolved.length})</summary><div class="inner list">${resolved.map(a => liRow(`<b>${esc(a.userName)}</b> — ${esc(a.message)}<small>القرار: ${esc(DECISION[a.resolution]?.[0] || '—')} · ${esc(a.resolvedBy || '')} · ${fmtDate(a.resolvedAt)}</small>`)).join('')}</div></details>` : ''}
  </div>`;
}
ACT.newDecision = () => openModal({
  title: 'قرار إداري جديد', size: 'sm',
  body: `<form class="form" data-form="pickDecision" id="pick-form">${field('العضو', `<select class="select" name="uid" required>${opts([['', '— اختر —'], ...members().map(u => [u.id, `${u.name} (${STATUS[u.status]?.[0]})`])], '')}</select>`)}</form>`,
  foot: `<button class="btn gold" type="submit" form="pick-form">متابعة</button><button class="btn ghost" data-close>إلغاء</button>`
});
FORMS.pickDecision = async (f, d) => { if (!d.uid) fail('اختر العضو'); f.closest('.overlay')?.close(); openDecision(d.uid); };
ACT.assignReplacement = el => {
  const u = userById(el.dataset.id); if (!u) return;
  openModal({
    title: `تعيين بديل عن ${esc(u.name)}`, size: 'sm',
    body: `<form class="form" data-form="replacement" id="repl-form" data-id="${u.id}">${field('العضو البديل', `<select class="select" name="rid" required>${opts([['', '— اختر —'], ...workingMembers().filter(x => !x.replaces).map(x => [x.id, x.name])], '')}</select>`, { help: 'إذا كان البديل جديداً أضيفيه أولاً من صفحة الأعضاء' })}</form>`,
    foot: `<button class="btn gold" type="submit" form="repl-form">حفظ</button><button class="btn ghost" data-close>إلغاء</button>`
  });
};
FORMS.replacement = async (f, d) => {
  const u = userById(f.dataset.id), r = userById(d.rid); if (!u || !r) fail('اختر العضو البديل');
  const b = newBatch();
  b.update(D('users', u.id), { replacedBy: r.id }); b.update(D('users', r.id), { replaces: u.id });
  notify(b, r.id, 'role', 'تم تعيينك بديلاً', `تم تعيينك بديلاً عن ${u.name}${u.title ? ' في دور: ' + u.title : ''}`);
  addLog(b, 'replacement', `${r.name} بديلاً عن ${u.name}`, r);
  await b.commit(); toast('تم تعيين البديل', 'ok'); return true;
};


/* ============================ واجهة العضو ============================ */
ROUTES.home = { title: 'الرئيسية', guard: () => !isStaff(), render: pgMemberHome };
function pgMemberHome() {
  const u = S.me; const lv = levelOf(u); const ps = periodScore(u.id); const att = attOf(u.id); const tk = tasksOf(u.id);
  const L = S.settings.levels; const lt = levelTarget(u);
  const pctLevel = Math.max(0, Math.min(100, Math.round(ps * 100 / Math.max(1, num(L.active) + 1))));
  const current = S.tasks.filter(t => ['new', 'progress', 'returned', 'review'].includes(t.status) && !isOverdue(t)).sort((a, b) => num(a.dueDate, 9e15) - num(b.dueDate, 9e15));
  const late = S.tasks.filter(isOverdue);
  const done = S.tasks.filter(t => t.status === 'done').sort((a, b) => tms(b.approvedAt) - tms(a.approvedAt)).slice(0, 5);
  const lastEval = evalsOf(u.id)[0];
  const notes = [...S.notes].sort((a, b) => tms(b.createdAt) - tms(a.createdAt)).slice(0, 3);
  const meets = [...S.attendance].sort((a, b) => num(b.meetingDate) - num(a.meetingDate)).slice(0, 5);
  const adminAlerts = sortedNotifs().filter(n => ['absence_alert', 'decision', 'inactivity', 'low_activity', 'role', 'task_overdue'].includes(n.type)).slice(0, 5);
  const banner = {
    watch: ['err', '<b>عضويتك تحت المراقبة.</b> يرجى مراجعة وضعك الإداري مع مديرة الإدارة، والالتزام بحضور الاجتماعات وإنجاز المهام. تكرار عدم الالتزام قد يؤدي إلى الإقصاء والاستبدال.'],
    inactive: ['warn', `<b>تم تصنيفك «خامل».</b> رصيدك خلال آخر ${S.settings.periodDays} يوماً أقل من الحد الأدنى (${L.low} نقطة). شارك في المهام والتغطيات لرفع مستواك.`],
    low: ['warn', `<b>مستوى نشاطك منخفض.</b> تحتاج ${lt.need} نقطة للوصول إلى «${lt.to}».`],
    suspended: ['err', '<b>عضويتك موقوفة مؤقتاً.</b> تواصل مع مديرة الإدارة.'],
    excluded: ['err', '<b>تم استبعادك من الإدارة.</b>'], withdrawn: ['info', 'تم تسجيل انسحابك من الإدارة.']
  }[u.status];
  return `<div class="page">
    <div class="welcome"><h2>مرحباً، ${esc(firstName(u.name))} 👋</h2>
      <p>${esc(u.title || 'عضو')}${u.department ? ' — قسم ' + esc(u.department) : ''} · ${esc(S.branding.unit)}</p>
      <div class="row">${badge(STATUS, u.status)} ${badge(LEVEL, lv)} ${u.adminId ? `<span class="badge b-gray plain ltr">${esc(u.adminId)}</span>` : ''}</div>
      ${u.responsibilities ? `<div class="small" style="margin-top:10px;color:#dbe4ff"><b style="color:var(--gold-300)">مسؤولياتك:</b> ${esc(u.responsibilities)}</div>` : ''}
      <div class="level-meter"><div class="row between small"><span>نقاطك خلال آخر ${S.settings.periodDays} يوماً: <b class="num">${signed(ps)}</b></span><span>${lv === 'new' ? 'ضمن فترة السماح للأعضاء الجدد' : lt.need ? `تحتاج <b class="num">${lt.need}</b> نقطة لمستوى «${lt.to}»` : 'أعلى مستوى 🎉'}</span></div><div class="progress gold" style="margin-top:8px"><i style="width:${pctLevel}%"></i></div></div>
    </div>
    ${banner ? alertBox(banner[0], banner[1]) + '<div style="height:16px"></div>' : ''}
    <div class="stats">
      ${stat('إجمالي نقاطي', pn(u.points), 'award', 'var(--gold)', '', '#/points')}
      ${stat('نسبة الحضور', att.rate == null ? '—' : att.rate + '%', 'percent', 'var(--success)', `${att.absent} غياب · ${att.late} تأخر`, '#/meetings')}
      ${stat('المهام المنجزة', tk.done, 'check', 'var(--info)', '', '#/tasks/done')}
      ${stat('نسبة الالتزام', commitmentOf(u.id) == null ? '—' : commitmentOf(u.id) + '%', 'target', 'var(--royal-400)', 'الحضور + التسليم في الموعد')}
      ${stat('المهام المتأخرة', late.length, 'alert', 'var(--danger)', '', '#/tasks/late')}
    </div>
    <div class="grid g2">
      <div class="card"><div class="card-head"><h3>${icon('tasks')} مهامي الحالية</h3>${gobtn('كل المهام', 'tasks', 'ghost xs')}</div>
        ${current.length ? `<div class="list">${current.slice(0, 6).map(t => liRow(`<b data-act="openTask" data-id="${t.id}" style="cursor:pointer">${esc(t.title)}</b><small>${badge(TSTATUS, tStatus(t))} · ${dueText(t)} · <span class="gold">${num(t.points)} نقطة</span></small>`, taskActions(t))).join('')}</div>` : emptyBox('check', 'لا توجد مهام حالية')}
        ${late.length ? `<div class="section-title" style="color:var(--danger)">مهام متأخرة</div><div class="list">${late.map(t => liRow(`<b>${esc(t.title)}</b><small>${dueText(t)}</small>`, taskActions(t))).join('')}</div>` : ''}
      </div>
      <div class="card"><div class="card-head"><h3>${icon('shield')} التنبيهات الإدارية</h3>${gobtn('كل الإشعارات', 'notifications', 'ghost xs')}</div>
        ${adminAlerts.length ? `<div class="list">${adminAlerts.map(n => liRow(`<b>${esc(n.title)}</b><small style="white-space:pre-wrap">${esc(n.body)}</small><small>${fmtRel(n.createdAt)}</small>`)).join('')}</div>` : emptyBox('check', 'لا توجد تنبيهات إدارية', 'وضعك الإداري سليم')}</div>
      <div class="card"><div class="card-head"><h3>${icon('star')} آخر التقييمات والملاحظات</h3>${gobtn('عرض الكل', 'evaluations', 'ghost xs')}</div>
        ${lastEval ? `<div class="row between"><span>آخر تقييم (${fmtDate(lastEval.createdAt)})</span>${stars(lastEval.overall)}</div>${lastEval.note ? `<p class="small" style="color:var(--text-2);white-space:pre-wrap">${esc(lastEval.note)}</p>` : ''}` : '<p class="muted small">لم تُقيَّم بعد</p>'}
        ${notes.length ? `<div class="list">${notes.map(n => liRow(`${badge(NOTE_KIND, n.kind || 'note')}<div style="margin-top:4px;white-space:pre-wrap">${esc(n.text)}</div><small>${esc(n.byName)} · ${fmtRel(n.createdAt)}</small>`)).join('')}</div>` : ''}</div>
      <div class="card"><div class="card-head"><h3>${icon('calendar')} سجل الاجتماعات</h3>${gobtn('عرض الكل', 'meetings', 'ghost xs')}</div>
        ${meets.length ? `<div class="list">${meets.map(a => liRow(`<b>${esc(a.meetingTitle)}</b><small>${fmtDateTime(a.meetingDate)}</small>`, badge(ATT, a.status || 'pending'))).join('')}</div>` : emptyBox('calendar', 'لا توجد اجتماعات بعد')}</div>
      <div class="card span2"><div class="card-head"><h3>${icon('award')} سجل إنجازاتي</h3></div>
        ${done.length ? `<div class="list">${done.map(t => liRow(`<b>${esc(t.title)}</b><small>اعتُمدت ${fmtDate(t.approvedAt)}${t.reviewNote ? ' — ' + esc(t.reviewNote) : ''}</small>`, `<span class="pts">${signed(num(t.awardedPoints))}</span>`)).join('')}</div>` : emptyBox('award', 'لا توجد إنجازات معتمدة بعد')}</div>
    </div></div>`;
}

/* ============================ الأتمتة: النشاط والخمول والمواعيد ============================ */
ACT.runAuto = el => busy(el, () => runAutomation(true));
async function runAutomation(manual) {
  if (!isSuper() || S.ui.autoRunning) return;
  S.ui.autoRunning = true;
  try {
    const st = S.settings; const b = newBatch(); const changes = [];
    for (const u of members()) {
      if (['suspended', 'excluded', 'withdrawn'].includes(u.status) || u.disabled) continue;
      const lv = levelOf(u); if (lv === 'new') continue;
      const upd = {}; const ps = periodScore(u.id);
      if (st.autoStatus && u.status !== 'watch') {
        const target = (lv === 'active' || lv === 'medium') ? 'active' : lv;
        if (u.status !== target) {
          upd.status = target; upd.statusChangedAt = now();
          changes.push(`${u.name}: ${STATUS[u.status]?.[0] || u.status} ← ${STATUS[target][0]}`);
          if (target === 'inactive') notify(b, u.id, 'inactivity', '⚠️ تنبيه: انخفاض مستوى النشاط', `انخفض رصيد نقاطك خلال آخر ${st.periodDays} يوماً إلى ${ps} نقطة، وهو أقل من الحد الأدنى (${st.levels.low} نقطة)، فتم تصنيف عضويتك «خامل». شارك في المهام والاجتماعات لرفع مستواك؛ استمرار الخمول يحيل عضويتك للمراجعة الإدارية.`, 'home');
          else if (target === 'low') notify(b, u.id, 'low_activity', 'تنبيه: نشاطك منخفض', `رصيدك خلال آخر ${st.periodDays} يوماً ${ps} نقطة (منخفض النشاط). تحتاج ${num(st.levels.medium) - ps} نقطة للعودة إلى المستوى المتوسط.`, 'home');
          else if (['low', 'inactive'].includes(u.status)) notify(b, u.id, 'activity_up', 'أحسنت! عاد مستوى نشاطك 🎉', `رصيدك خلال آخر ${st.periodDays} يوماً ${ps} نقطة.`, 'home');
        }
      }
      if (lv === 'inactive') {
        if (!u.inactiveSince) upd.inactiveSince = now();
        else if (!u.reviewFlagged && now() - num(u.inactiveSince) >= num(st.inactiveReviewDays) * DAY) {
          upd.reviewFlagged = true;
          const days = Math.floor((now() - num(u.inactiveSince)) / DAY);
          b.set(D('alerts', `rev_${u.id}_${toDateInput(now())}`), { type: 'review_candidate', userId: u.id, userName: u.name, status: 'open', createdBy: 'النظام', createdAt: serverTimestamp(), message: `${u.name} خامل منذ ${days} يوماً (${ps} نقطة في آخر ${st.periodDays} يوماً) — مرشح للمراجعة الإدارية: الإبقاء أو الإقصاء والاستبدال` });
          changes.push(`${u.name}: إحالة للمراجعة الإدارية`);
        }
      } else if (u.inactiveSince || u.reviewFlagged) { upd.inactiveSince = null; upd.reviewFlagged = false; }
      if (Object.keys(upd).length) b.update(D('users', u.id), upd);
    }
    for (const t of S.tasks) {
      if (!['new', 'progress', 'returned'].includes(t.status) || !t.dueDate) continue;
      const left = endOfDay(t.dueDate) - now();
      if (left < 0 && !t.lateNotified) {
        b.update(D('tasks', t.id), { lateNotified: true, dueNotified: true });
        notify(b, t.assigneeId, 'task_overdue', 'مهمة متأخرة', `تجاوزت المهمة «${t.title}» موعد التسليم (${fmtDate(t.dueDate)}). أنجزها وأرسلها للمراجعة في أقرب وقت.`, 'tasks/late');
      } else if (left >= 0 && left <= num(st.dueSoonDays) * DAY && !t.dueNotified) {
        b.update(D('tasks', t.id), { dueNotified: true });
        notify(b, t.assigneeId, 'task_due', 'اقتراب موعد التسليم', `موعد تسليم «${t.title}» هو ${fmtDate(t.dueDate)}.`, 'tasks');
      }
    }
    if (changes.length) addLog(b, 'status_auto', changes.join(' | '));
    if (b.size) await b.commit();
    if (manual) toast(changes.length ? `تم تحديث ${changes.length} حالة` : 'المؤشرات محدّثة — لا توجد تغييرات', 'ok');
  } finally { S.ui.autoRunning = false; }
}

/* ============================ التقارير ============================ */
ROUTES.reports = { title: 'التقارير والإحصائيات', guard: () => isSuper() || can('reports'), render: pgReports, live: false };
const REPORTS = {
  performance: 'أداء الأعضاء (شامل)', attendance: 'الحضور والغياب', points: 'النقاط', tasks: 'المهام والإنجازات',
  top: 'الأعضاء الأعلى نشاطاً', low: 'الأعضاء منخفضو النشاط', punctuality: 'الالتزام بالمواعيد', summary: 'ملخص أداء الإدارة'
};
function presetRange(k) {
  const d = new Date(); const t = now();
  if (k === 'month') return [new Date(d.getFullYear(), d.getMonth(), 1).getTime(), t];
  if (k === 'lastmonth') return [new Date(d.getFullYear(), d.getMonth() - 1, 1).getTime(), new Date(d.getFullYear(), d.getMonth(), 0, 23, 59, 59).getTime()];
  if (k === '30') return [startOfDay(t - 29 * DAY), t];
  if (k === '90') return [startOfDay(t - 89 * DAY), t];
  if (k === 'year') return [new Date(d.getFullYear(), 0, 1).getTime(), t];
  return null;
}
function pgReports() {
  const r = S.ui.rep ||= (() => { const [a, b] = presetRange('month'); return { type: 'performance', from: toDateInput(a), to: toDateInput(b) }; })();
  return `<div class="page">${pageHead('التقارير والإحصائيات', 'تقارير دورية قابلة للتصدير بصيغة Excel و PDF')}
    <div class="card" style="margin-bottom:16px"><form class="form" data-form="report" id="report-form">
      <div class="form-grid" style="grid-template-columns:repeat(auto-fill,minmax(190px,1fr))">
        ${field('نوع التقرير', `<select class="select" name="type">${opts(Object.entries(REPORTS), r.type)}</select>`)}
        ${field('من تاريخ', `<input class="input" type="date" name="from" value="${r.from}" required>`)}
        ${field('إلى تاريخ', `<input class="input" type="date" name="to" value="${r.to}" required>`)}
        ${field('فترة جاهزة', `<select class="select" data-change="repPreset">${opts([['', '— اختر —'], ['month', 'هذا الشهر'], ['lastmonth', 'الشهر الماضي'], ['30', 'آخر 30 يوماً'], ['90', 'آخر 90 يوماً'], ['year', 'هذا العام']], '')}</select>`)}
      </div>
      <div class="row"><button class="btn gold" type="submit">${icon('chart')} إنشاء التقرير</button>
      ${S.ui.report ? `<button type="button" class="btn ghost" data-act="repXlsx">${icon('sheet')} تصدير Excel</button><button type="button" class="btn ghost" data-act="repPdf">${icon('printer')} تصدير PDF / طباعة</button>` : ''}</div>
    </form></div>
    <div id="report-out">${S.ui.report ? reportHtml(S.ui.report) : emptyBox('chart', 'اختر نوع التقرير والفترة ثم اضغط «إنشاء التقرير»')}</div></div>`;
}
CHG.repPreset = el => { const r = presetRange(el.value); if (!r) return; const f = el.closest('form'); f.from.value = toDateInput(r[0]); f.to.value = toDateInput(r[1]); };
FORMS.report = async (f, d) => {
  const from = fromDateInput(d.from), to = endOfDay(fromDateInput(d.to));
  if (!from || !to || from > to) fail('تحقق من تاريخي البداية والنهاية');
  S.ui.rep = { type: d.type, from: d.from, to: d.to };
  S.ui.report = buildReport(d.type, from, to);
  renderPage();
};
function buildReport(type, from, to) {
  const ms = members().filter(u => tms(u.createdAt) <= to);
  const rep = { type, title: REPORTS[type], from, to, kpis: [], sections: [], generatedBy: S.me.name, generatedAt: now() };
  const pts = S.points.filter(p => inRange(tms(p.createdAt), from, to));
  const sumBy = (uid, sign) => pts.filter(p => p.userId === uid && (sign > 0 ? num(p.amount) > 0 : num(p.amount) < 0)).reduce((a, p) => a + num(p.amount), 0);
  const row = u => { const a = attOf(u.id, from, to), t = tasksOf(u.id, from, to), plus = sumBy(u.id, 1), minus = sumBy(u.id, -1), ev = avgEval(u.id, from, to); return { u, a, t, plus, minus, net: plus + minus, ev }; };
  const rows = ms.map(row);
  const meets = S.meetings.filter(m => m.finalized && inRange(num(m.date), from, to)).sort((a, b) => a.date - b.date);
  const tasksIn = S.tasks.filter(t => inRange(tms(t.createdAt), from, to) || inRange(num(t.dueDate), from, to) || inRange(tms(t.approvedAt), from, to));
  const pct = v => v == null ? '—' : v + '%';
  if (type === 'performance') {
    rep.sections.push({ title: 'أداء الأعضاء', columns: ['العضو', 'المعرف', 'القسم', 'الدور', 'نقاط مكتسبة', 'نقاط مخصومة', 'صافي الفترة', 'الرصيد الكلي', 'حضور', 'تأخر', 'غياب', 'اعتذار', 'نسبة الحضور', 'مهام منجزة', 'متأخرة حالياً', 'الالتزام بالمواعيد', 'متوسط التقييم', 'مستوى النشاط', 'الحالة'],
      rows: rows.sort((a, b) => b.net - a.net).map(x => [x.u.name, x.u.adminId || '', x.u.department || '', x.u.title || ROLE[x.u.role], x.plus, x.minus, x.net, num(x.u.points), x.a.present, x.a.late, x.a.absent, x.a.excused, pct(x.a.rate), x.t.done, x.t.overdue, pct(x.t.onTimeRate), x.ev == null ? '—' : x.ev.toFixed(1), LEVEL[levelOf(x.u)][0], STATUS[x.u.status]?.[0] || ''])
    });
  }
  if (type === 'attendance') {
    rep.sections.push({ title: 'الحضور حسب الاجتماع', columns: ['الاجتماع', 'التاريخ', 'المدعوون', 'حاضر', 'متأخر', 'غائب', 'معتذر', 'نسبة الحضور'], rows: meets.map(m => { const c = meetingSummary(m); return [m.title, fmtDateTime(m.date), c.invited, c.present, c.late, c.absent, c.excused, pct(c.rate)]; }) });
    rep.sections.push({ title: 'الحضور حسب العضو', columns: ['العضو', 'المدعو إليها', 'حاضر', 'متأخر', 'غائب', 'معتذر', 'نسبة الحضور'], rows: rows.filter(x => x.a.invited).sort((a, b) => (b.a.rate ?? -1) - (a.a.rate ?? -1)).map(x => [x.u.name, x.a.invited, x.a.present, x.a.late, x.a.absent, x.a.excused, pct(x.a.rate)]) });
  }
  if (type === 'points') {
    rep.sections.push({ title: 'مجموع النقاط لكل عضو', columns: ['العضو', 'المكتسبة', 'المخصومة', 'الصافي', 'الرصيد الحالي'], rows: rows.sort((a, b) => b.net - a.net).map(x => [x.u.name, x.plus, x.minus, x.net, num(x.u.points)]) });
    rep.sections.push({ title: 'تفاصيل عمليات النقاط', columns: ['التاريخ', 'العضو', 'النقاط', 'السبب', 'التصنيف', 'المسؤول', 'الرصيد بعدها'], rows: [...pts].sort((a, b) => tms(a.createdAt) - tms(b.createdAt)).map(p => [fmtDateTime(p.createdAt), p.userName, num(p.amount), p.reason, catLabel(p.category), p.byName, num(p.balanceAfter)]) });
  }
  if (type === 'tasks') {
    const byS = k => tasksIn.filter(t => tStatus(t) === k).length;
    rep.kpis.push(['مهام الفترة', tasksIn.length], ['مكتملة', byS('done')], ['قيد التنفيذ', byS('new') + byS('progress') + byS('returned')], ['بانتظار المراجعة', byS('review')], ['متأخرة', byS('late')], ['ملغاة', byS('cancelled')]);
    rep.sections.push({ title: 'المهام', columns: ['المهمة', 'العضو', 'القسم', 'الأولوية', 'تاريخ الإنشاء', 'موعد التسليم', 'الحالة', 'تاريخ الإرسال', 'تاريخ الاعتماد', 'في الموعد؟', 'النقاط الممنوحة'],
      rows: tasksIn.sort((a, b) => num(a.dueDate) - num(b.dueDate)).map(t => [t.title, t.assigneeName, t.department || '', PRIORITY[t.priority]?.[0] || '', fmtDate(t.createdAt), fmtDate(t.dueDate), TSTATUS[tStatus(t)][0], t.submittedAt ? fmtDate(t.submittedAt) : '—', t.approvedAt ? fmtDate(t.approvedAt) : '—', t.status === 'done' ? (submittedLate(t) ? 'لا' : 'نعم') : isOverdue(t) ? 'لا' : '—', t.status === 'done' ? num(t.awardedPoints) : ''])
    });
  }
  if (type === 'top') rep.sections.push({ title: 'الأعضاء الأعلى نشاطاً', columns: ['الترتيب', 'العضو', 'القسم', 'صافي النقاط', 'نسبة الحضور', 'مهام منجزة', 'متوسط التقييم'], rows: rows.filter(x => x.net > 0).sort((a, b) => b.net - a.net).slice(0, 15).map((x, i) => [i + 1, x.u.name, x.u.department || '', x.net, pct(x.a.rate), x.t.done, x.ev == null ? '—' : x.ev.toFixed(1)]) });
  if (type === 'low') {
    const days = Math.max(1, Math.round((to - from) / DAY)); const scaled = Math.round(num(S.settings.levels.medium) * days / num(S.settings.periodDays, 30));
    rep.kpis.push(['الحد المرجعي للفترة', `${scaled} نقطة`]);
    rep.sections.push({ title: 'الأعضاء منخفضو النشاط', columns: ['العضو', 'القسم', 'صافي النقاط', 'نسبة الحضور', 'غياب', 'مهام منجزة', 'متأخرة حالياً', 'الحالة', 'مستوى النشاط الحالي'], rows: rows.filter(x => !['excluded', 'withdrawn'].includes(x.u.status) && x.net < scaled).sort((a, b) => a.net - b.net).map(x => [x.u.name, x.u.department || '', x.net, pct(x.a.rate), x.a.absent, x.t.done, x.t.overdue, STATUS[x.u.status]?.[0] || '', LEVEL[levelOf(x.u)][0]]) });
  }
  if (type === 'punctuality') rep.sections.push({ title: 'الالتزام بالمواعيد', columns: ['العضو', 'حضور في الوقت', 'مرات التأخر', 'غياب', 'مهام سُلّمت في الموعد', 'مهام سُلّمت متأخرة', 'متأخرة حالياً', 'نسبة الالتزام بالتسليم'], rows: rows.sort((a, b) => (b.t.onTimeRate ?? -1) - (a.t.onTimeRate ?? -1)).map(x => [x.u.name, x.a.present, x.a.late, x.a.absent, x.t.done - x.t.lateDone, x.t.lateDone, x.t.overdue, pct(x.t.onTimeRate)]) });
  if (type === 'summary' || type === 'performance') {
    const recs = S.attendance.filter(a => a.status && a.status !== 'pending' && inRange(num(a.meetingDate), from, to));
    const den = recs.filter(a => a.status !== 'excused').length;
    const rate = den ? Math.round(recs.filter(a => ['present', 'late'].includes(a.status)).length * 100 / den) : null;
    const plus = pts.filter(p => num(p.amount) > 0).reduce((a, p) => a + num(p.amount), 0), minus = pts.filter(p => num(p.amount) < 0).reduce((a, p) => a + num(p.amount), 0);
    const best = [...rows].sort((a, b) => b.net - a.net)[0];
    const evs = S.evaluations.filter(e => inRange(tms(e.createdAt), from, to));
    rep.kpis.unshift(
      ['الأعضاء الحاليون', currentMembers().length], ['النشطون', currentMembers().filter(u => u.status === 'active').length], ['تحت المراقبة', currentMembers().filter(u => u.status === 'watch').length], ['الخاملون', currentMembers().filter(u => u.status === 'inactive').length],
      ['اجتماعات منعقدة', meets.length], ['نسبة الحضور العامة', pct(rate)], ['مهام منجزة', S.tasks.filter(t => t.status === 'done' && inRange(tms(t.approvedAt), from, to)).length], ['مهام متأخرة حالياً', S.tasks.filter(isOverdue).length],
      ['نقاط ممنوحة', plus], ['نقاط مخصومة', minus], ['قرارات وإنذارات', S.decisions.filter(x => inRange(tms(x.createdAt), from, to)).length], ['متوسط التقييمات', evs.length ? (evs.reduce((a, e) => a + num(e.overall), 0) / evs.length).toFixed(1) + ' / 5' : '—']
    );
    if (type === 'summary') {
      rep.kpis.push(['العضو الأعلى نشاطاً', best && best.net > 0 ? `${best.u.name} (${best.net})` : '—']);
      const depts = uniq(ms.map(u => u.department || 'بدون قسم'));
      rep.sections.push({ title: 'الأداء حسب القسم', columns: ['القسم', 'عدد الأعضاء', 'صافي النقاط', 'متوسط نقاط العضو', 'مهام منجزة', 'متوسط الحضور'], rows: depts.map(dp => { const rs = rows.filter(x => (x.u.department || 'بدون قسم') === dp); const rates = rs.map(x => x.a.rate).filter(v => v != null); const net = rs.reduce((a, x) => a + x.net, 0); return [dp, rs.length, net, rs.length ? Math.round(net / rs.length) : 0, rs.reduce((a, x) => a + x.t.done, 0), rates.length ? Math.round(rates.reduce((a, b) => a + b, 0) / rates.length) + '%' : '—']; }) });
    }
  }
  return rep;
}
function reportHtml(rep) {
  return `<div class="card"><div class="card-head"><h3>${icon('file')} ${esc(rep.title)}</h3><span class="muted small">${fmtDate(rep.from)} — ${fmtDate(rep.to)}</span></div>
    ${rep.kpis.length ? `<div class="stats">${rep.kpis.map(([k, v]) => `<div class="stat"><div class="lbl">${esc(k)}</div><div class="val num" style="font-size:21px"><bdi>${esc(v)}</bdi></div></div>`).join('')}</div>` : ''}
    ${rep.sections.map(s => `<h4 style="margin:18px 0 10px;color:var(--gold)">${esc(s.title)} <span class="muted small">(${s.rows.length})</span></h4>${s.rows.length ? `<div class="table-wrap"><table class="tbl"><thead><tr>${s.columns.map(c => `<th>${esc(c)}</th>`).join('')}</tr></thead><tbody>${s.rows.map(r => `<tr>${r.map(c => `<td><bdi>${esc(c)}</bdi></td>`).join('')}</tr>`).join('')}</tbody></table></div>` : emptyBox('file', 'لا توجد بيانات في هذه الفترة')}`).join('')}
  </div>`;
}
ACT.repXlsx = async () => {
  const r = S.ui.report; if (!r) return;
  const sheets = [];
  sheets.push({ name: 'معلومات التقرير', rows: [['التقرير', r.title], ['الجهة', `${S.branding.unit} — ${S.branding.orgName}`], ['من', fmtDate(r.from)], ['إلى', fmtDate(r.to)], ['أُعدّ بواسطة', r.generatedBy], ['تاريخ الإعداد', fmtDateTime(r.generatedAt)], [], ...r.kpis] });
  r.sections.forEach(s => sheets.push({ name: s.title, rows: [s.columns, ...s.rows] }));
  await exportXLSX(`تقرير-${r.title}-${toDateInput(r.from)}_${toDateInput(r.to)}.xlsx`.replace(/[\\/:*?"<>|()]/g, ' '), sheets);
  toast('تم تنزيل ملف Excel', 'ok');
};
ACT.repPdf = () => { const r = S.ui.report; if (r) printReport(r); };
function printReport(rep) {
  const w = window.open('', '_blank');
  if (!w) return toast('اسمح بالنوافذ المنبثقة لتصدير PDF', 'warn');
  const html = `<!DOCTYPE html><html lang="ar" dir="rtl"><head><meta charset="utf-8"><title>${esc(rep.title)}</title>
  <link rel="preconnect" href="https://fonts.googleapis.com"><link href="https://fonts.googleapis.com/css2?family=Cairo:wght@400;600;700;800&display=swap" rel="stylesheet">
  <style>@page{size:A4 landscape;margin:11mm}*{box-sizing:border-box}body{font-family:Cairo,Tahoma,Arial,sans-serif;color:#0b1a3d;margin:0;font-size:12px;-webkit-print-color-adjust:exact;print-color-adjust:exact}
  header{display:flex;align-items:center;gap:16px;border-bottom:3px solid #d4af37;padding-bottom:10px;margin-bottom:12px}header img{height:92px;width:auto;object-fit:contain}header .uni{height:66px;margin-inline-start:auto;opacity:.9}
  h1{font-size:19px;margin:0}.sub{color:#5a6478;font-size:11.5px}.kpis{display:grid;grid-template-columns:repeat(6,1fr);gap:7px;margin:10px 0 14px}
  .kpi{border:1px solid #dfe4ef;border-radius:8px;padding:7px 9px;background:#f7f9fd}.kpi small{display:block;color:#5a6478;font-size:10px}.kpi b{font-size:14px}
  h2{font-size:14px;margin:16px 0 7px;color:#13296a;border-right:4px solid #d4af37;padding-right:8px}table{width:100%;border-collapse:collapse;font-size:10.5px}
  th{background:#0c1f4a;color:#fff;padding:6px 5px;text-align:right;font-weight:700}td{border-bottom:1px solid #e3e7f0;padding:5px}tr:nth-child(even) td{background:#f6f8fc}tr{page-break-inside:avoid}
  @media screen{body{padding:18px}}footer{margin-top:16px;font-size:9.5px;color:#7a8396;text-align:center;border-top:1px solid #e3e7f0;padding-top:6px}.bar{display:flex;gap:8px;justify-content:center;margin:12px}.bar button{font-family:inherit;padding:8px 18px;border-radius:8px;border:0;background:#0c1f4a;color:#fff;cursor:pointer}@media print{.bar{display:none}}</style></head><body>
  <div class="bar"><button onclick="window.print()">طباعة / حفظ PDF</button></div>
  <header><img src="${esc(printLogo())}" alt=""><div><h1>${esc(rep.title)}</h1><div class="sub">${esc(S.branding.unit)} — ${esc(S.branding.orgName)}</div><div class="sub">الفترة: ${fmtDate(rep.from)} — ${fmtDate(rep.to)} · أُعدّ بواسطة: ${esc(rep.generatedBy)} · ${fmtDateTime(rep.generatedAt)}</div></div><img class="uni" src="${LOGOS.uniNavy}" alt="جامعة الزاوية"></header>
  ${rep.kpis.length ? `<div class="kpis">${rep.kpis.map(([k, v]) => `<div class="kpi"><small>${esc(k)}</small><b><bdi>${esc(v)}</bdi></b></div>`).join('')}</div>` : ''}
  ${rep.sections.map(s => `<h2>${esc(s.title)} (${s.rows.length})</h2>${s.rows.length ? `<table><thead><tr>${s.columns.map(c => `<th>${esc(c)}</th>`).join('')}</tr></thead><tbody>${s.rows.map(r => `<tr>${r.map(c => `<td><bdi>${esc(c)}</bdi></td>`).join('')}</tr>`).join('')}</tbody></table>` : '<p>لا توجد بيانات في هذه الفترة</p>'}`).join('')}
  <footer>نظام ${esc(S.branding.unit)} — ${esc(S.branding.orgName)}</footer>
  <script>window.addEventListener('load',function(){setTimeout(function(){window.print()},600)});<\/script></body></html>`;
  w.document.open(); w.document.write(html); w.document.close();
}
let xlsxP;
function loadXLSX() {
  return xlsxP ||= new Promise((res, rej) => {
    if (window.XLSX) return res(window.XLSX);
    const s = document.createElement('script'); s.src = XLSX_URL;
    s.onload = () => window.XLSX ? res(window.XLSX) : rej(new Error('تعذّر تحميل مكتبة Excel'));
    s.onerror = () => { xlsxP = null; rej(new Error('تعذّر تحميل مكتبة Excel، تحقق من الاتصال بالإنترنت')); };
    document.head.appendChild(s);
  });
}
async function exportXLSX(filename, sheets) {
  const X = await loadXLSX();
  const wb = X.utils.book_new(); const used = new Set();
  for (const sh of sheets) {
    const ws = X.utils.aoa_to_sheet(sh.rows);
    const cols = Math.max(...sh.rows.map(r => r.length), 1);
    ws['!cols'] = Array.from({ length: cols }, (_, i) => ({ wch: Math.min(45, Math.max(10, ...sh.rows.map(r => String(r[i] ?? '').length + 2))) }));
    let name = String(sh.name).replace(/[\\/?*[\]:]/g, ' ').slice(0, 28) || 'Sheet'; let n = name, k = 2;
    while (used.has(n)) n = `${name} ${k++}`; used.add(n);
    X.utils.book_append_sheet(wb, ws, n);
  }
  wb.Workbook = { Views: [{ RTL: true }] };
  X.writeFile(wb, filename);
}

/* ============================ سجل العمليات ============================ */
ROUTES.log = { title: 'سجل العمليات', guard: () => isSuper(), render: pgLog, after: () => loadLogs(false), live: false };
function pgLog() {
  const tab = S.ui.ltab || 'ops';
  const f = S.ui.lf ||= { q: '', action: '' };
  return `<div class="page">${pageHead('سجل العمليات الإدارية', 'كل عملية تتم داخل النظام مع اسم المنفذ وتاريخها — لا يمكن تعديله أو حذفه', `<button class="btn ghost" data-act="exportLogs">${icon('sheet')} Excel</button><button class="btn ghost" data-act="reloadLogs">${icon('refresh')} تحديث</button>`)}
    <div class="card"><div class="tabs">${[['ops', 'العمليات'], ['logins', 'محاولات الدخول']].map(([k, l]) => `<button class="${tab === k ? 'on' : ''}" data-act="ltab" data-v="${k}">${l}</button>`).join('')}</div>
    ${tab === 'ops' ? `<div class="toolbar"><div class="search">${icon('search')}<input class="input" placeholder="بحث في التفاصيل أو اسم المنفذ أو العضو…" value="${esc(f.q)}" data-input="lf" data-k="q"></div>
      <select class="select" data-change="lf" data-k="action">${opts([['', 'كل العمليات'], ...Object.entries(ACTIONS)], f.action)}</select></div>` : ''}
    <div id="log-out"><div class="empty"><div class="spinner"></div></div></div></div></div>`;
}
async function loadLogs(force) {
  const out = $('#log-out'); if (!out) return;
  try {
    if (force || !S.ui.logsLoaded) {
      const lim = S.ui.logLimit || 300;
      [S.logs, S.loginLogs] = await Promise.all([getCol('logs', orderBy('createdAt', 'desc'), limit(lim)), getCol('loginLogs', orderBy('createdAt', 'desc'), limit(lim))]);
      S.ui.logsLoaded = true;
    }
    renderLogTable();
  } catch (e) { out.innerHTML = alertBox('err', esc(errMsg(e))); }
}
function filteredLogs() {
  const f = S.ui.lf; const q = (f.q || '').trim().toLowerCase();
  return S.logs.filter(l => (!f.action || l.action === f.action) && (!q || [l.details, l.byName, l.targetName].some(v => String(v || '').toLowerCase().includes(q))));
}
function renderLogTable() {
  const out = $('#log-out'); if (!out) return;
  const lim = S.ui.logLimit || 300;
  if ((S.ui.ltab || 'ops') === 'logins') {
    const body = S.loginLogs.map(l => `<tr>${td('الوقت', `<span class="small">${fmtDateTime(l.createdAt)}</span>`)}${td('المعرّف المستخدم', `<span class="ltr">${esc(l.identifier)}</span>`, 'cell-main')}${td('النتيجة', l.success ? '<span class="badge b-green">ناجحة</span>' : '<span class="badge b-red">فاشلة</span>')}${td('العضو', esc(l.uid ? nameOf(l.uid) : '—'))}${td('الجهاز', `<span class="small muted">${esc(shortUA(l.ua))}</span>`)}</tr>`).join('');
    out.innerHTML = tableWrap(['الوقت', 'اسم المستخدم / البريد', 'النتيجة', 'العضو', 'الجهاز'], body, emptyBox('lock', 'لا توجد محاولات دخول مسجلة'));
    return;
  }
  const l = filteredLogs();
  const body = l.map(x => `<tr>${td('الوقت', `<span class="small nowrap">${fmtDateTime(x.createdAt)}</span>`)}${td('العملية', `<span class="badge b-royal plain">${esc(ACTIONS[x.action] || x.action)}</span>`)}${td('التفاصيل', esc(x.details), 'cell-main')}${td('المنفذ', `${esc(x.byName)} <small class="muted">(${esc(ROLE[x.byRole] || '')})</small>`)}${td('العضو المعني', esc(x.targetName || '—'))}</tr>`).join('');
  out.innerHTML = tableWrap(['الوقت', 'العملية', 'التفاصيل', 'المنفذ', 'العضو المعني'], body, emptyBox('log', 'لا توجد عمليات')) + (S.logs.length >= lim ? `<div class="row" style="margin-top:12px;justify-content:center"><button class="btn ghost sm" data-act="moreLogs">تحميل المزيد</button></div>` : '');
}
const shortUA = ua => { ua = String(ua || ''); const os = /Android/.test(ua) ? 'Android' : /iPhone|iPad/.test(ua) ? 'iOS' : /Windows/.test(ua) ? 'Windows' : /Mac/.test(ua) ? 'macOS' : /Linux/.test(ua) ? 'Linux' : ''; const br = /Edg\//.test(ua) ? 'Edge' : /Chrome\//.test(ua) ? 'Chrome' : /Firefox\//.test(ua) ? 'Firefox' : /Safari\//.test(ua) ? 'Safari' : ''; return [br, os].filter(Boolean).join(' · ') || ua.slice(0, 40); };
ACT.ltab = el => { S.ui.ltab = el.dataset.v; renderPage(); };
INP.lf = debounce(el => { S.ui.lf[el.dataset.k] = el.value; renderLogTable(); }, 150);
CHG.lf = el => { S.ui.lf[el.dataset.k] = el.value; renderLogTable(); };
ACT.reloadLogs = () => loadLogs(true);
ACT.moreLogs = () => { S.ui.logLimit = (S.ui.logLimit || 300) + 500; return loadLogs(true); };
ACT.exportLogs = async () => {
  await exportXLSX(`سجل-العمليات-${toDateInput(now())}.xlsx`, [
    { name: 'العمليات', rows: [['الوقت', 'العملية', 'التفاصيل', 'المنفذ', 'الدور', 'العضو المعني'], ...S.logs.map(x => [fmtDateTime(x.createdAt), ACTIONS[x.action] || x.action, x.details, x.byName, ROLE[x.byRole] || '', x.targetName || ''])] },
    { name: 'محاولات الدخول', rows: [['الوقت', 'المعرّف', 'النتيجة', 'العضو', 'الجهاز'], ...S.loginLogs.map(l => [fmtDateTime(l.createdAt), l.identifier, l.success ? 'ناجحة' : 'فاشلة', l.uid ? nameOf(l.uid) : '', shortUA(l.ua)])] }
  ]);
};

/* ============================ الإعدادات ============================ */
ROUTES.settings = { title: 'إعدادات النظام', guard: () => isSuper(), render: pgSettings, live: false };
function pgSettings() {
  const s = S.settings; const br = S.branding;
  S.ui.depts = [...s.departments];
  const numIn = (name, val, extra = '') => `<input class="input num" type="number" name="${name}" value="${esc(val)}" ${extra}>`;
  return `<div class="page">${pageHead('إعدادات النظام', 'كل الحدود والأرقام والشروط قابلة للتعديل من هنا دون الحاجة لتعديل الكود')}
  <form class="stack" data-form="settings" id="settings-form">
    <div class="grid g2">
      <div class="card"><div class="card-head"><h3>${icon('building')} الهوية</h3></div>
        <div class="row" style="gap:16px;margin-bottom:14px"><img id="logo-prev" src="${esc(logoSrc())}" style="width:84px;height:84px;object-fit:contain;border-radius:16px;border:1px solid var(--gold-line);padding:6px;background:rgba(255,255,255,.03)" alt="">
          <div class="row"><label class="btn ghost sm">${icon('image')} رفع شعار الاتحاد<input type="file" accept="image/*" hidden data-change="pickLogo"></label><button type="button" class="btn ghost sm" data-act="clearLogo">شعار الاتحاد الافتراضي</button><input type="hidden" name="logo" value="${esc(br.logo || '')}"></div></div>
        <div class="form">${field('اسم الجهة', `<input class="input" name="orgName" value="${esc(br.orgName)}">`)}${field('اسم الإدارة', `<input class="input" name="unit" value="${esc(br.unit)}">`)}</div>
      </div>
      <div class="card"><div class="card-head"><h3>${icon('briefcase')} أقسام الإدارة</h3></div>
        <div class="tag-input" id="dept-tags">${deptTags()}<input placeholder="اكتب اسم القسم ثم Enter" data-input="noop" id="dept-in"></div>
        <div class="help">تُستخدم في بيانات الأعضاء وتصنيف المهام ونطاق صلاحيات المشرفين.</div>
      </div>
    </div>
    <div class="card"><div class="card-head"><h3>${icon('award')} قيمة النقاط لكل نشاط</h3><button type="button" class="btn ghost sm" data-act="addActivity">${icon('plus')} نشاط جديد</button></div>
      <div id="acts-box">${s.activities.map(actRow).join('')}</div>
      <div class="help">القيمة السالبة تعني خصماً. يظهر النشاط في نافذة «إضافة / خصم نقاط»، ونشاط «إنجاز المهام» هو القيمة الافتراضية لكل مهمة جديدة.</div>
    </div>
    <div class="grid g2">
      <div class="card"><div class="card-head"><h3>${icon('calendar')} نقاط الحضور والغياب</h3></div>
        <div class="form-grid">${field('حاضر', numIn('ap_present', s.attendancePoints.present))}${field('متأخر', numIn('ap_late', s.attendancePoints.late))}${field('غائب دون عذر', numIn('ap_absent', s.attendancePoints.absent))}${field('معتذر (عذر مقبول)', numIn('ap_excused', s.attendancePoints.excused))}</div></div>
      <div class="card"><div class="card-head"><h3>${icon('tasks')} المهام</h3></div>
        <div class="form-grid">${field('خصم التسليم المتأخر (نقاط)', numIn('taskLatePenalty', s.taskLatePenalty, 'min="0"'), { help: 'يُقترح خصمه عند اعتماد مهمة سُلّمت بعد موعدها' })}${field('تنبيه اقتراب الموعد قبل (أيام)', numIn('dueSoonDays', s.dueSoonDays, 'min="0"'))}</div></div>
    </div>
    <div class="card"><div class="card-head"><h3>${icon('target')} مؤشر النشاط والخمول</h3></div>
      <div class="form-grid" style="grid-template-columns:repeat(auto-fill,minmax(200px,1fr))">
        ${field('فترة احتساب النشاط (يوم)', numIn('periodDays', s.periodDays, 'min="1"'), { help: 'يُحسب المستوى من نقاط هذه الفترة فقط وليس من الرصيد التاريخي' })}
        ${field('نشط: أعلى من', numIn('lv_active', s.levels.active))}
        ${field('متوسط النشاط: من', numIn('lv_medium', s.levels.medium), { help: 'إلى حد «نشط»' })}
        ${field('منخفض النشاط: من', numIn('lv_low', s.levels.low), { help: 'أقل من هذا الحد = خامل' })}
        ${field('فترة سماح للعضو الجديد (يوم)', numIn('graceDays', s.graceDays, 'min="0"'), { help: 'لا يُصنّف العضو الجديد خاملاً خلالها' })}
        ${field('إحالة الخامل للمراجعة بعد (يوم)', numIn('inactiveReviewDays', s.inactiveReviewDays, 'min="1"'))}
      </div>
      <label class="check" style="margin-top:10px"><input type="checkbox" name="autoStatus" ${s.autoStatus ? 'checked' : ''}> تحديث حالة العضوية تلقائياً (نشط / منخفض النشاط / خامل) حسب المؤشر</label>
    </div>
    <div class="grid g2">
      <div class="card"><div class="card-head"><h3>${icon('alert')} الغياب المتتالي</h3></div>
        ${field('عدد الاجتماعات المتتالية دون عذر', numIn('consecutiveAbsences', s.consecutiveAbsences, 'min="1"'), { help: 'عند بلوغه: تنبيه للمديرة + وضع العضو تحت المراقبة + إشعار له. الإقصاء لا يتم إلا بقرارك.' })}</div>
      <div class="card"><div class="card-head"><h3>${icon('star')} التقييم الدوري</h3></div>
        ${field('تقييم كل عضو كل (يوم)', numIn('evaluationEveryDays', s.evaluationEveryDays, 'min="1"'), { help: 'يظهر العضو في «يحتاجون تقييماً» بعد هذه المدة' })}</div>
    </div>
    <div class="row"><button class="btn gold" type="submit">${icon('save')} حفظ الإعدادات</button><span class="muted small">تُطبّق فوراً على كل المستخدمين</span></div>
  </form>
  <div class="card" style="margin-top:16px"><div class="card-head"><h3>${icon('database')} النسخ الاحتياطي</h3></div>
    <p class="muted" style="margin-top:0">نزّلي نسخة كاملة من بيانات النظام (JSON) واحتفظي بها في مكان آمن بشكل دوري، أو صدّري الأعضاء والنقاط إلى Excel.</p>
    <div class="row"><button class="btn ghost" data-act="backup">${icon('download')} تنزيل نسخة احتياطية كاملة</button><button class="btn ghost" data-act="exportMembers">${icon('sheet')} الأعضاء Excel</button><button class="btn ghost" data-act="exportPoints">${icon('sheet')} النقاط Excel</button></div>
  </div></div>`;
}
const actRow = a => `<div class="row act-row" style="margin-bottom:8px;flex-wrap:nowrap"><input type="hidden" name="ak" value="${esc(a.key)}"><input class="input" name="al" value="${esc(a.label)}" placeholder="اسم النشاط" style="flex:1"><input class="input num" type="number" name="ap" value="${num(a.points)}" style="width:110px"><button type="button" class="icon-btn" data-act="rmActivity" aria-label="حذف">${icon('trash')}</button></div>`;
const deptTags = () => S.ui.depts.map((d, i) => `<span>${esc(d)}<button type="button" data-act="rmDept" data-i="${i}">×</button></span>`).join('');
ACT.addActivity = () => { $('#acts-box').insertAdjacentHTML('beforeend', actRow({ key: 'act_' + now().toString(36), label: '', points: 5 })); $('#acts-box .act-row:last-child input[name=al]').focus(); };
ACT.rmActivity = el => { const r = el.closest('.act-row'); if (['task'].includes(r.querySelector('[name=ak]').value)) return toast('نشاط «إنجاز المهام» أساسي ولا يمكن حذفه (يمكن تعديل قيمته)', 'warn'); r.remove(); };
ACT.rmDept = el => { S.ui.depts.splice(+el.dataset.i, 1); refreshDeptTags(); };
function refreshDeptTags() { const box = $('#dept-tags'); const inp = $('#dept-in'); box.innerHTML = deptTags(); box.appendChild(inp); inp.focus(); }
document.addEventListener('keydown', e => {
  if (e.target.id !== 'dept-in' || (e.key !== 'Enter' && e.key !== ',')) return;
  e.preventDefault(); const v = e.target.value.trim().replace(/,$/, '');
  if (v && !S.ui.depts.includes(v)) S.ui.depts.push(v);
  e.target.value = ''; refreshDeptTags();
});
CHG.pickLogo = async el => { const f = el.files[0]; if (!f) return; const url = await readImage(f, 360, 'image/png'); const form = $('#settings-form'); form.logo.value = url; $('#logo-prev').src = url; };
ACT.clearLogo = () => { const form = $('#settings-form'); form.logo.value = ''; $('#logo-prev').src = DEFAULT_LOGO; };
FORMS.settings = async (f) => {
  const g = n => f.elements[n]?.value; const n = (k, d = 0) => Math.round(num(g(k), d));
  const pending = $('#dept-in')?.value.trim(); if (pending && !S.ui.depts.includes(pending)) S.ui.depts.push(pending);
  const keys = $$('[name=ak]', f).map(i => i.value), labels = $$('[name=al]', f).map(i => i.value.trim()), vals = $$('[name=ap]', f).map(i => Math.round(num(i.value)));
  const activities = keys.map((k, i) => ({ key: k, label: labels[i], points: vals[i] })).filter(a => a.label);
  if (!activities.some(a => a.key === 'task')) activities.unshift({ key: 'task', label: 'إنجاز المهام المطلوبة', points: 10 });
  const lv = { active: n('lv_active'), medium: n('lv_medium'), low: n('lv_low') };
  if (!(lv.active >= lv.medium && lv.medium > lv.low)) fail('حدود مستوى النشاط يجب أن تكون: نشط ≥ متوسط > منخفض');
  const s = {
    departments: S.ui.depts.filter(Boolean), activities,
    attendancePoints: { present: n('ap_present'), late: n('ap_late'), absent: n('ap_absent'), excused: n('ap_excused') },
    taskLatePenalty: Math.max(0, n('taskLatePenalty')), dueSoonDays: Math.max(0, n('dueSoonDays')),
    levels: lv, periodDays: Math.max(1, n('periodDays', 30)), graceDays: Math.max(0, n('graceDays')), autoStatus: !!f.elements.autoStatus.checked,
    consecutiveAbsences: Math.max(1, n('consecutiveAbsences', 2)), inactiveReviewDays: Math.max(1, n('inactiveReviewDays', 30)), evaluationEveryDays: Math.max(1, n('evaluationEveryDays', 30))
  };
  const brand = { orgName: g('orgName').trim() || DEFAULT_BRAND.orgName, unit: g('unit').trim() || DEFAULT_BRAND.unit, logo: g('logo') || '' };
  const diff = Object.keys(s).filter(k => JSON.stringify(s[k]) !== JSON.stringify(S.settings[k]));
  const b = newBatch();
  b.set(D('settings', 'main'), s);
  b.set(D('public', 'branding'), brand);
  addLog(b, 'settings', diff.length ? 'تعديل: ' + diff.map(k => ({ departments: 'الأقسام', activities: 'نقاط الأنشطة', attendancePoints: 'نقاط الحضور', taskLatePenalty: 'خصم التأخير', dueSoonDays: 'تنبيه الموعد', levels: 'حدود النشاط', periodDays: 'فترة النشاط', graceDays: 'فترة السماح', autoStatus: 'التحديث التلقائي', consecutiveAbsences: 'الغياب المتتالي', inactiveReviewDays: 'إحالة الخامل', evaluationEveryDays: 'دورية التقييم' }[k] || k)).join('، ') : 'تحديث الهوية');
  await b.commit();
  S.settings = mergeSettings(s); setBranding(brand);
  renderShell(); route();
  toast('تم حفظ الإعدادات', 'ok');
};
ACT.backup = el => busy(el, async () => {
  const cols = ['users', 'tasks', 'meetings', 'attendance', 'pointsLog', 'evaluations', 'notes', 'decisions', 'alerts', 'settings', 'public', 'logs', 'loginLogs'];
  const out = { system: 'ZU Media & Communication', exportedAt: new Date().toISOString(), exportedBy: S.me.name };
  const ser = v => v && typeof v === 'object' ? (typeof v.toMillis === 'function' ? new Date(v.toMillis()).toISOString() : Array.isArray(v) ? v.map(ser) : Object.fromEntries(Object.entries(v).map(([k, x]) => [k, ser(x)]))) : v;
  for (const c of cols) out[c] = (await getCol(c)).map(ser);
  download(`نسخة-احتياطية-${toDateInput(now())}.json`, JSON.stringify(out, null, 1), 'application/json');
  const b = newBatch(); addLog(b, 'backup', cols.map(c => `${c}: ${out[c].length}`).join('، ')); await b.commit();
  toast('تم تنزيل النسخة الاحتياطية', 'ok');
});

/* ============================ حسابي ============================ */
ROUTES.account = { title: 'حسابي', render: pgAccount, live: false };
function pgAccount() {
  const u = S.me;
  return `<div class="page">${pageHead('حسابي', 'بياناتك الشخصية وإعدادات الدخول')}
    <div class="grid g2">
      <div class="card"><div class="card-head"><h3>${icon('user')} الملف الشخصي</h3></div>
        <form class="form" data-form="profile" id="profile-form">
          <div class="row" style="gap:16px"><span id="mf-avatar">${avatar(u, 'lg')}</span><div class="row"><label class="btn ghost sm">${icon('image')} تغيير الصورة<input type="file" accept="image/*" hidden data-change="pickPhoto"></label><button type="button" class="btn ghost sm" data-act="clearPhoto">إزالة</button><input type="hidden" name="photoURL" value="${esc(u.photoURL || '')}"><input type="hidden" name="name" value="${esc(u.name)}"></div></div>
          <div class="kv"><div><small>الاسم</small><b>${esc(u.name)}</b></div><div><small>اسم المستخدم</small><b class="ltr">@${esc(u.username || '')}</b></div><div><small>البريد</small><b class="ltr">${esc(u.email || '')}</b></div><div><small>الدور</small><b>${esc(u.title || ROLE[u.role])}</b></div></div>
          ${field('وسيلة التواصل', `<input class="input" name="contact" value="${esc(u.contact || '')}">`)}
          <div><button class="btn gold" type="submit">${icon('save')} حفظ</button></div>
          <p class="help" style="margin:0">لتعديل الاسم أو الدور أو البيانات الإدارية تواصل مع مديرة الإدارة.</p>
        </form></div>
      <div class="card"><div class="card-head"><h3>${icon('key')} تغيير كلمة المرور</h3></div>
        <form class="form" data-form="password" id="pw-form">
          ${field('كلمة المرور الحالية', pwInput('current', '', 'current-password', 'required'))}
          ${field('كلمة المرور الجديدة', pwInput('next', '', 'new-password', 'required minlength="6"'), { help: '6 أحرف على الأقل' })}
          ${field('تأكيد كلمة المرور الجديدة', pwInput('next2', '', 'new-password', 'required minlength="6"'))}
          <div><button class="btn gold" type="submit">${icon('lock')} تغيير كلمة المرور</button></div>
        </form>
        <div class="section-title">الجلسة</div><button class="btn danger" data-act="logout">${icon('logout')} تسجيل الخروج</button></div>
    </div></div>`;
}
FORMS.profile = async (f, d) => {
  const b = newBatch();
  b.update(D('users', S.me.id), { photoURL: d.photoURL || '', contact: d.contact.trim() });
  if (isActiveForLog()) addLog(b, 'profile', 'تحديث الصورة / وسيلة التواصل', S.me);
  await b.commit(); toast('تم حفظ بياناتك', 'ok'); renderShell(); route();
};
const isActiveForLog = () => !!S.me;
FORMS.password = async (f, d) => {
  if (d.next !== d.next2) fail('كلمتا المرور الجديدتان غير متطابقتين');
  if (d.next.length < 6) fail('كلمة المرور 6 أحرف على الأقل');
  const user = auth.currentUser;
  try { await reauthenticateWithCredential(user, EmailAuthProvider.credential(user.email, d.current)); }
  catch (e) { fail(e.code === 'auth/too-many-requests' ? errMsg(e) : 'كلمة المرور الحالية غير صحيحة'); }
  await updatePassword(user, d.next);
  const b = newBatch(); addLog(b, 'password', 'تغيير كلمة المرور', S.me); await b.commit();
  f.reset(); toast('تم تغيير كلمة المرور بنجاح', 'ok');
};

/* ============================ تشغيل ============================ */
boot();
