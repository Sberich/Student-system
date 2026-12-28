/**
 * Smart Grade (สมาร์ทเกรด — ตรวจง่าย ตัดไว พร้อมส่ง)
 * รองรับการจัดการห้องเรียนและรายวิชาแบบไดนามิกอิสระ, ระบบตัดเกรด SGS, และ PWA Mobile-First
 */

const DEFAULT_GAS_URL = '';
const SPREADSHEET_URL = '';

const STORAGE_KEY = 'educator_app_state_v2';

const DEFAULT_CLASSROOMS = [
  'ม.1/1', 'ม.1/2'
];

const DEFAULT_SUBJECTS = [
  { code: 'ว101', name: 'รายวิชาตัวอย่าง', ratio: '70/30', finalDivisor: 2, classrooms: ['ม.1/1', 'ม.1/2'] }
];

/**
 * ป้องกัน XSS และ Escape ตัวอักษรพิเศษก่อนแสดงผลลงใน HTML
 */
function esc(str) {
  if (str === null || str === undefined) return '';
  return String(str)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#039;');
}

/**
 * ป้องกัน JS String Injection สำหรับค่าที่ส่งเข้า inline event handler เช่น onclick="fn('${escJsStr(val)}')"
 */
function escJsStr(val) {
  if (val === null || val === undefined) return '';
  return String(val)
    .replace(/\\/g, '\\\\')
    .replace(/'/g, "\\'")
    .replace(/"/g, '\\u0022')
    .replace(/&/g, '\\u0026')
    .replace(/\n/g, '\\n')
    .replace(/\r/g, '\\r')
    .replace(/</g, '\\u003C')
    .replace(/>/g, '\\u003E');
}

/**
 * ป้องกัน CSV Formula Injection (Excel/Sheets) โดยเติม ' นำหน้าเซลล์ที่ขึ้นต้นด้วย = + - @ \t \r
 */
function sanitizeCsvCell(val) {
  if (val === null || val === undefined) return '';
  let str = String(val);
  if (/^[=+\-@\t\r]/.test(str)) {
    str = "'" + str;
  }
  return str;
}

/**
 * ตรวจสอบความถูกต้องของ Google Apps Script Web App URL อย่างเข้มงวด
 * อนุญาตเฉพาะ https://script.google.com/macros/s/... หรือ https://script.googleusercontent.com/...
 */
function isValidGasUrl(url) {
  if (!url || typeof url !== 'string') return false;
  try {
    const parsed = new URL(url.trim());
    if (parsed.protocol !== 'https:') return false;
    if (parsed.hostname === 'script.google.com') {
      return /^\/macros\/s\/[^/]+/.test(parsed.pathname);
    }
    if (parsed.hostname === 'script.googleusercontent.com') {
      return true;
    }
    return false;
  } catch (e) {
    return false;
  }
}

/**
 * ตรวจสอบความถูกต้องของ Google Spreadsheet URL อย่างเข้มงวด
 * อนุญาตเฉพาะ https://docs.google.com/spreadsheets/...
 */
function isValidSpreadsheetUrl(url) {
  if (!url || typeof url !== 'string') return false;
  try {
    const parsed = new URL(url.trim());
    return parsed.protocol === 'https:' &&
      parsed.hostname === 'docs.google.com' &&
      parsed.pathname.startsWith('/spreadsheets/');
  } catch (e) {
    return false;
  }
}

let _html2canvasLoadPromise = null;
function loadHtml2Canvas() {
  if (typeof window.html2canvas === 'function') {
    return Promise.resolve(window.html2canvas);
  }
  if (_html2canvasLoadPromise) return _html2canvasLoadPromise;
  _html2canvasLoadPromise = new Promise((resolve, reject) => {
    const script = document.createElement('script');
    script.src = 'html2canvas.min.js';
    script.async = true;
    script.onload = () => {
      if (typeof window.html2canvas === 'function') {
        resolve(window.html2canvas);
      } else {
        _html2canvasLoadPromise = null;
        reject(new Error('ไม่พบไลบรารี html2canvas หลังโหลดสคริปต์'));
      }
    };
    script.onerror = () => {
      _html2canvasLoadPromise = null;
      reject(new Error('ไม่สามารถโหลดไลบรารี html2canvas.min.js ได้'));
    };
    document.head.appendChild(script);
  });
  return _html2canvasLoadPromise;
}

/**
 * ดึงรายการห้องเรียนที่ผูกกับวิชาที่ระบุ (หรือวิชาปัจจุบัน)
 * หากวิชานั้นยังไม่ได้ระบุห้อง หรือรายชื่อห้องว่าง ให้ใช้รายการห้องเรียนทั้งหมดเป็นค่าเริ่มต้น (Fallback)
 */
function getClassroomsForSubject(subjectCode = null) {
  const code = subjectCode || (appState && appState.activeSubject) || (appState && appState.settings && appState.settings.subjects && appState.settings.subjects[0]?.code) || '';
  const subjects = (appState && appState.settings && Array.isArray(appState.settings.subjects)) 
    ? appState.settings.subjects 
    : DEFAULT_SUBJECTS;
  const sub = subjects.find(s => s.code === code);
  if (sub && Array.isArray(sub.classrooms) && sub.classrooms.length > 0) {
    return sortClassroomNames(sub.classrooms);
  }
  const masterClassrooms = (appState && appState.settings && Array.isArray(appState.settings.classrooms) && appState.settings.classrooms.length > 0)
    ? appState.settings.classrooms 
    : DEFAULT_CLASSROOMS;
  return sortClassroomNames(masterClassrooms);
}
window.getClassroomsForSubject = getClassroomsForSubject;

let appState = {
  currentTab: 'overview',
  activeClassroom: 'ม.1/1',
  activeSubject: 'ว101',
  selectedAssignmentId: '',
  selectedStudentId: '',
  filterStatus: 'all', // 'all', 'submitted', 'pending'
  gradingMode: 'detailed', // 'detailed' or 'rapid'
  reportPage: 0, // 0 = หน้า 1 (งาน 1-10), 1 = หน้า 2, 'all' = แสดงทุกหน้า
  autoAdvance: true,
  isSyncing: false,
  isDirty: false, // ติดธงเมื่อมีข้อมูลในเครื่องที่ยังไม่ได้บันทึกลง Google Sheets
  settings: {
    gasUrl: DEFAULT_GAS_URL,
    spreadsheetUrl: SPREADSHEET_URL,
    schoolName: '',
    academicYear: '2568',
    term: '1',
    teacherName: '',
    apiToken: '',
    subjects: DEFAULT_SUBJECTS,
    classrooms: DEFAULT_CLASSROOMS
  },
  students: [],
  assignments: [],
  submissions: {}, // key: `${assignmentId}_${studentId}`
  gradebookRatio: '70/30', // '70/30' or '80/20'
  finalDivisor: 2, // ตัวหารข้อเขียนปลายภาค (ค่าเริ่มต้นคือ 2)
  gradebook: {}, // key: `${subject}_${classroom}_${studentId}`
  orphanGradebookRecords: {},
  gradingSearchQuery: '',
  gradebookSearchQuery: '',
  gradebookQuickFilter: 'all'
};

// Undo stack สำหรับการตรวจงานล่าสุด
let lastGradingAction = null;

// State สำหรับหน้าต่าง Import
let importPreviewData = [];

let hasSavedLocalState = false;
let hasEverPulledFromBackend = false;

// ----------------- Theme Switcher System -----------------
const APP_THEMES = [
  {
    id: 'blue',
    icon: '🔷',
    shortName: 'ฟ้าคราม',
    label: '🔷 ธีมฟ้าคราม (Classic)',
    swatches: ['#2563EB', '#EFF6FF', '#93C5FD', '#1D4ED8'],
    logo: { start: '#2563EB', end: '#1D4ED8', dot: '#93C5FD' }
  },
  {
    id: 'emerald',
    icon: '🕰️',
    shortName: 'วินเทจ',
    label: '🕰️ ธีมวินเทจ (Vintage)',
    swatches: ['#123F36', '#2A6B5C', '#C49A45', '#E8DCC4'],
    logo: { start: '#2A6B5C', end: '#123F36', dot: '#C49A45' }
  },
  {
    id: 'purple',
    icon: '🌸',
    shortName: 'พิงก์วอร์เทกซ์',
    label: '🌸 ธีมพิงก์วอร์เทกซ์ (Pink Vortex)',
    swatches: ['#FF748A', '#FFF2E5', '#B7DED7', '#4D5784'],
    logo: { start: '#FF748A', end: '#4D5784', dot: '#B7DED7' }
  },
  {
    id: 'autumn',
    icon: '🍁',
    shortName: 'ออทัมน์',
    label: '🍁 ธีมออทัมน์ (Autumn)',
    swatches: ['#8B2626', '#EF6905', '#F1E5A1', '#486C2F'],
    logo: { start: '#8B2626', end: '#EF6905', dot: '#F1E5A1' }
  },
  {
    id: 'sage',
    icon: '🌿',
    shortName: 'เซจมอส',
    label: '🌿 ธีมเซจมอส (Sage Moss)',
    swatches: ['#ECE3CE', '#739072', '#4F6F52', '#3A4D39'],
    logo: { start: '#4F6F52', end: '#3A4D39', dot: '#ECE3CE' }
  },
  {
    id: 'summer',
    icon: '☀️',
    shortName: 'ซัมเมอร์',
    label: '☀️ ธีมซัมเมอร์ (Summer)',
    swatches: ['#FA6781', '#FFC94D', '#FAE7CB', '#59B292'],
    logo: { start: '#FA6781', end: '#59B292', dot: '#FFC94D' }
  },
  {
    id: 'matcha',
    icon: '🍵',
    shortName: 'มัทฉะเบอร์รี',
    label: '🍵 ธีมมัทฉะเบอร์รี (Matcha Berry)',
    swatches: ['#4A6B41', '#EAF1E4', '#F7F8F3', '#C44569'],
    logo: { start: '#4A6B41', end: '#2D4527', dot: '#C44569' }
  },
  {
    id: 'dark',
    icon: '🌙',
    shortName: 'โหมดมืด',
    label: '🌙 โหมดมืด (Dark Mode)',
    swatches: ['#121A28', '#1E293B', '#38BDF8', '#94A3B8'],
    logo: { start: '#475569', end: '#0F172A', dot: '#38BDF8' }
  }
];

function getThemeMeta(themeId) {
  return APP_THEMES.find(t => t.id === themeId) || APP_THEMES[0];
}

function initTheme() {
  const savedTheme = localStorage.getItem('smartgrade_theme') || 'matcha';
  setAppTheme(savedTheme, false);
}

function setAppTheme(themeName, showToastMsg = true) {
  const themeMeta = getThemeMeta(themeName);
  document.documentElement.setAttribute('data-theme', themeMeta.id);
  localStorage.setItem('smartgrade_theme', themeMeta.id);

  const toggleBtn = document.getElementById('theme-toggle-btn');
  if (toggleBtn) {
    const label = `เปลี่ยนธีมสี (กำลังใช้: ${themeMeta.shortName})`;
    toggleBtn.setAttribute('title', label);
    toggleBtn.setAttribute('aria-label', label);
  }

  const lightMeta = document.querySelector('meta[name="theme-color"][media*="light"]');
  if (lightMeta) {
    const isDarkTheme = (themeMeta.id === 'dark' || themeMeta.id === 'emerald' || themeMeta.id === 'autumn');
    lightMeta.setAttribute('content', isDarkTheme ? '#0F172A' : (themeMeta.id === 'matcha' ? '#F7F8F3' : '#FFFFFF'));
  }

  updateLogoGradient(themeMeta.id);

  if (showToastMsg) {
    showToast(`เปลี่ยนธีม: ${themeMeta.label}`);
  }

  if (appState.currentTab === 'settings') {
    renderApp();
  }
}

function cycleTheme() {
  const current = localStorage.getItem('smartgrade_theme') || 'matcha';
  const curIdx = APP_THEMES.findIndex(t => t.id === current);
  const nextIdx = ((curIdx >= 0 ? curIdx : 0) + 1) % APP_THEMES.length;
  setAppTheme(APP_THEMES[nextIdx].id, true);
}

function updateLogoGradient(theme) {
  const grad = document.getElementById('brandGrad');
  if (!grad) return;
  const c = getThemeMeta(theme).logo;
  const stops = grad.querySelectorAll('stop');
  if (stops.length >= 2) {
    stops[0].setAttribute('stop-color', c.start);
    stops[1].setAttribute('stop-color', c.end);
  }
  const dot = document.getElementById('logoAccentDot');
  if (dot) dot.setAttribute('fill', c.dot);
  const tassel = document.getElementById('logoTassel');
  if (tassel) tassel.setAttribute('stroke', c.dot);
}

// ----------------- Initialization -----------------
document.addEventListener('DOMContentLoaded', () => {
  initTheme();
  loadLocalState();
  if (!hasSavedLocalState) {
    appState.settings.subjects = DEFAULT_SUBJECTS;
    appState.settings.classrooms = DEFAULT_CLASSROOMS;
    appState.activeClassroom = (DEFAULT_CLASSROOMS && DEFAULT_CLASSROOMS[0]) || '';
    appState.activeSubject = (DEFAULT_SUBJECTS[0] && DEFAULT_SUBJECTS[0].code) || '';
    appState.students = [];
    appState.assignments = [];
    appState.submissions = {};
    appState.gradebook = {};
  }
  setupEventListeners();
  renderHeaderControls();
  renderApp();

  if (navigator.onLine && appState.settings.gasUrl) {
    trySilentFetch();
  }

  // แสดงหน้าต่างแนะนำการเริ่มต้นใช้งาน หากเปิดแอปครั้งแรกในเครื่องใหม่
  checkFirstRunWizard();
});

/**
 * สร้าง Snapshot สำรองข้อมูลในเครื่องอัตโนมัติก่อนการเปลี่ยนแปลงโครงสร้าง (Auto State Snapshot)
 */
function createStateSnapshot(reason = 'manual') {
  try {
    const snapshot = {
      timestamp: new Date().toISOString(),
      reason: reason,
      studentsCount: (appState.students || []).length,
      assignmentsCount: (appState.assignments || []).length,
      gradebookCount: Object.keys(appState.gradebook || {}).length,
      state: {
        settings: JSON.parse(JSON.stringify(appState.settings || {})),
        students: JSON.parse(JSON.stringify(appState.students || [])),
        assignments: JSON.parse(JSON.stringify(appState.assignments || [])),
        submissions: JSON.parse(JSON.stringify(appState.submissions || {})),
        gradebook: JSON.parse(JSON.stringify(appState.gradebook || {}))
      }
    };
    let list = [];
    try {
      list = JSON.parse(localStorage.getItem('educator_state_snapshots') || '[]');
    } catch (e) { list = []; }
    list.unshift(snapshot);
    if (list.length > 3) list = list.slice(0, 3);
    localStorage.setItem('educator_state_snapshots', JSON.stringify(list));
  } catch (e) {
    console.warn('Could not save state snapshot:', e);
  }
}

/**
 * ตรวจสอบและแยกข้อมูลคะแนนที่ไม่มีในรายชื่อปัจจุบันเข้าถังพักข้อมูลกำพร้า (Non-destructive Orphan Registry)
 * ป้องกันการลบข้อมูลคะแนนเงียบๆ (Never delete silently)
 */
function purgeInvalidGradebookRecords() {
  if (!appState.gradebook || typeof appState.gradebook !== 'object') {
    appState.gradebook = {};
    return 0;
  }

  const subjects = (appState.settings && Array.isArray(appState.settings.subjects))
    ? appState.settings.subjects
    : DEFAULT_SUBJECTS;

  const validKeys = new Set();
  subjects.forEach(sub => {
    const code = sub.code;
    const rooms = getClassroomsForSubject(code);
    rooms.forEach(room => {
      const roomStudents = (appState.students || []).filter(s => s.classroom === room);
      roomStudents.forEach(st => {
        validKeys.add(code + '_' + room + '_' + String(st.studentId || ''));
      });
    });
  });

  const isStudentListLoaded = appState.students && appState.students.length > 0;
  if (!appState.orphanGradebookRecords) appState.orphanGradebookRecords = {};
  let orphanCount = 0;

  const keysToMove = [];
  Object.keys(appState.gradebook).forEach(key => {
    const parts = key.split('_');
    if (parts.length < 3) return;
    const subj = parts[0];
    const room = parts[1];
    const validRooms = getClassroomsForSubject(subj);

    const isInvalidRoom = !validRooms.includes(room);
    const isMissingStudent = isStudentListLoaded && !validKeys.has(key);

    if (isInvalidRoom || isMissingStudent) {
      keysToMove.push(key);
    }
  });

  if (keysToMove.length > 0) {
    createStateSnapshot('before_isolate_orphans_' + keysToMove.length);
    keysToMove.forEach(key => {
      appState.orphanGradebookRecords[key] = appState.gradebook[key];
      delete appState.gradebook[key];
      orphanCount++;
    });
  }

  return orphanCount;
}

/**
 * แสดงหน้าต่างตรวจสอบและกู้คืนคะแนนตกค้าง (Orphan Records Registry)
 */
function showOrphanRecordsModal() {
  const orphans = appState.orphanGradebookRecords || {};
  const keys = Object.keys(orphans);
  if (keys.length === 0) {
    showToast('ไม่มีข้อมูลคะแนนตกค้างในระบบ');
    return;
  }

  const modalId = 'orphan-records-modal';
  closeModal(modalId);

  const rowsHtml = keys.map(k => {
    const rec = orphans[k] || {};
    return `
      <tr style="border-bottom: 1px solid var(--border-light);">
        <td style="padding: 0.5rem; font-size: 0.8rem; font-family: monospace;">${esc(k)}</td>
        <td style="padding: 0.5rem; font-size: 0.82rem;">${esc(rec.fullName || '-')}</td>
        <td style="padding: 0.5rem; font-size: 0.82rem; text-align: center;">${rec.totalScore !== undefined ? rec.totalScore : '-'}</td>
        <td style="padding: 0.5rem; font-size: 0.82rem; text-align: center;">${esc(rec.grade || '-')}</td>
        <td style="padding: 0.5rem; text-align: right;">
          <button class="btn btn-sm btn-outline-primary" style="padding: 0.2rem 0.55rem; font-size: 0.75rem;" onclick="restoreOrphanRecord('${escJsStr(k)}')">กู้คืน</button>
        </td>
      </tr>
    `;
  }).join('');

  const html = `
    <div class="modal-overlay" id="${modalId}" style="z-index: 10600; display: flex; align-items: center; justify-content: center; padding: 1rem;">
      <div class="modal-content prompt-modal-card" style="max-width: 640px; width: 100%; border-radius: var(--radius-lg); padding: 1.35rem 1.45rem; text-align: left; box-shadow: var(--shadow-lg);">
        <div style="display: flex; align-items: flex-start; justify-content: space-between; gap: 0.5rem; margin-bottom: 0.85rem;">
          <div style="display: flex; align-items: center; gap: 0.75rem;">
            <div style="width: 42px; height: 42px; border-radius: 50%; background: rgba(245, 158, 11, 0.12); display: flex; align-items: center; justify-content: center; font-size: 1.3rem; flex-shrink: 0; border: 1px solid rgba(245, 158, 11, 0.25);">
              ⚠️
            </div>
            <div>
              <h3 style="font-size: 1.05rem; font-weight: 700; margin: 0; color: var(--text-main);">ข้อมูลคะแนนตกค้าง (${keys.length} รายการ)</h3>
              <p style="font-size: 0.8rem; color: var(--text-secondary); margin: 2px 0 0 0;">คะแนนที่เคยบันทึกไว้แต่ห้องเรียนหรือรหัสถูกปรับเปลี่ยน ระบบแยกเก็บไว้ไม่ให้สูญหาย</p>
            </div>
          </div>
          <button type="button" style="border: none; background: transparent; font-size: 1.25rem; cursor: pointer; color: var(--text-muted); padding: 0.2rem;" onclick="closeModal('${modalId}')">✕</button>
        </div>

        <div style="max-height: 280px; overflow-y: auto; border: 1px solid var(--border-light); border-radius: var(--radius-md); margin-bottom: 1rem;">
          <table style="width: 100%; border-collapse: collapse;">
            <thead>
              <tr style="background: var(--bg-subtle, #f8fafc); border-bottom: 1px solid var(--border-light); font-size: 0.78rem; color: var(--text-secondary);">
                <th style="padding: 0.45rem 0.5rem; text-align: left;">คีย์อ้างอิง (วิชา_ห้อง_รหัส)</th>
                <th style="padding: 0.45rem 0.5rem; text-align: left;">ชื่อ-นามสกุล</th>
                <th style="padding: 0.45rem 0.5rem; text-align: center;">รวม</th>
                <th style="padding: 0.45rem 0.5rem; text-align: center;">เกรด</th>
                <th style="padding: 0.45rem 0.5rem; text-align: right;">จัดการ</th>
              </tr>
            </thead>
            <tbody>
              ${rowsHtml}
            </tbody>
          </table>
        </div>

        <div style="display: flex; justify-content: space-between; align-items: center; gap: 0.5rem; flex-wrap: wrap;">
          <button type="button" class="btn btn-sm btn-outline-danger" onclick="clearAllOrphanRecords()">🗑️ ล้างทั้งหมด</button>
          <div style="display: flex; gap: 0.5rem;">
            <button type="button" class="btn btn-secondary btn-sm" onclick="closeModal('${modalId}')">ปิด</button>
            <button type="button" class="btn btn-primary btn-sm" onclick="restoreAllOrphanRecords()">📥 กู้คืนทั้งหมดเข้าตาราง</button>
          </div>
        </div>
      </div>
    </div>
  `;
  document.body.insertAdjacentHTML('beforeend', html);
}

function restoreOrphanRecord(key) {
  if (!appState.orphanGradebookRecords || !appState.orphanGradebookRecords[key]) return;
  if (!appState.gradebook) appState.gradebook = {};
  appState.gradebook[key] = appState.orphanGradebookRecords[key];
  delete appState.orphanGradebookRecords[key];
  saveLocalState();
  showToast('✓ กู้คืนรายการ ' + key + ' เรียบร้อยแล้ว');
  closeModal('orphan-records-modal');
  renderApp();
}

function restoreAllOrphanRecords() {
  if (!appState.orphanGradebookRecords) return;
  if (!appState.gradebook) appState.gradebook = {};
  let c = 0;
  Object.keys(appState.orphanGradebookRecords).forEach(k => {
    appState.gradebook[k] = appState.orphanGradebookRecords[k];
    c++;
  });
  appState.orphanGradebookRecords = {};
  saveLocalState();
  showToast(`✓ กู้คืนคะแนนทั้งหมด ${c} รายการเรียบร้อยแล้ว`);
  closeModal('orphan-records-modal');
  renderApp();
}

function clearAllOrphanRecords() {
  showModernConfirm({
    title: 'ยืนยันล้างข้อมูลคะแนนตกค้าง?',
    subtitle: 'คุณแน่ใจหรือไม่ว่าต้องการล้างรายการคะแนนตกค้างทั้งหมดทิ้งอย่างถาวร? (ระบบได้ทำ Snapshot สำรองข้อมูลไว้ก่อนหน้าแล้ว)',
    icon: '🗑️',
    confirmText: 'ล้างข้อมูล',
    confirmClass: 'btn-danger',
    onConfirm: () => {
      createStateSnapshot('before_clear_orphans');
      appState.orphanGradebookRecords = {};
      saveLocalState();
      closeModal('orphan-records-modal');
      renderApp();
      showToast('ล้างรายการคะแนนตกค้างเรียบร้อยแล้ว');
    }
  });
}

function loadLocalState() {
  try {
    const saved = localStorage.getItem(STORAGE_KEY);
    if (saved) {
      const parsed = JSON.parse(saved);
      appState = { ...appState, ...parsed };
      if (!appState.gradebook) appState.gradebook = {};
      if (!appState.orphanGradebookRecords || typeof appState.orphanGradebookRecords !== 'object') {
        appState.orphanGradebookRecords = {};
      }
      if (!appState.gradebookRatio) appState.gradebookRatio = '70/30';
      if (!appState.finalDivisor) appState.finalDivisor = 2;
      // ซ่อมแซมและปรับสมการความถูกต้องของ Gradebook 100%
      if (appState.gradebook && Object.keys(appState.gradebook).length > 0) {
        Object.keys(appState.gradebook).forEach(k => {
          let rec = appState.gradebook[k];

          if (!rec.finalDiv) rec.finalDiv = appState.finalDivisor || 2;
          if (rec.midDiv !== 1) rec.midDiv = 1;
          appState.gradebook[k] = calculateGradeRecord(rec);
        });
      }

      // ตรวจสอบและเติมห้องเรียนเริ่มต้นให้แก่รายวิชาที่ยังไม่มีการผูกห้องเรียน (Backward Compatibility)
      if (appState.settings && Array.isArray(appState.settings.subjects)) {
        appState.settings.subjects.forEach(sub => {
          if (!sub.classrooms || !Array.isArray(sub.classrooms) || sub.classrooms.length === 0) {
            const defMatch = DEFAULT_SUBJECTS.find(d => d.code === sub.code);
            if (defMatch && defMatch.classrooms) {
              sub.classrooms = [...defMatch.classrooms];
            } else {
              sub.classrooms = [...(appState.settings.classrooms || DEFAULT_CLASSROOMS)];
            }
          }
        });
      }

      // ตรวจสอบว่าห้องเรียนที่เลือก สอดคล้องกับวิชาที่เลือกอยู่หรือไม่
      const validRooms = getClassroomsForSubject(appState.activeSubject);
      if (!validRooms.includes(appState.activeClassroom)) {
        appState.activeClassroom = validRooms[0] || (appState.settings.classrooms && appState.settings.classrooms[0]) || '';
      }

      // ล้างข้อมูลผีและข้อมูลห้องที่ถูกลบออกจากเครื่องทันที
      purgeInvalidGradebookRecords();

      // ล้างข้อมูลตัวอย่างเดิมที่อาจตกค้างในแคชของเบราว์เซอร์
      if (appState.settings) {
        if (appState.settings.schoolName === 'โรงเรียนสาธิตพัฒนาปัญญา' || appState.settings.schoolName === 'โรงเรียนตัวอย่าง') {
          appState.settings.schoolName = '';
        }
        if (appState.settings.teacherName === 'คุณครูผู้สอน') {
          appState.settings.teacherName = '';
        }
      }

      hasSavedLocalState = true;
    }
  } catch (e) {
    console.error('Error loading local state:', e);
  }

  // ป้องกัน URL เก่าที่อาจค้างใน Browser Cache
  if (appState.settings.gasUrl && 
      (appState.settings.gasUrl.includes('AKfycbxkrB2zP2g') || 
       appState.settings.gasUrl.includes('AKfycbyGhv4Xzj1OFV0h7ckHx10UE4CdApjMcMInIkc-ZQJOvXqoWVqvFIYj1nytiRap8nsx'))) {
    appState.settings.gasUrl = '';
  }

  // ตรวจสอบความถูกต้องของ activeSubject ป้องกันหน้าว่างหากรหัสวิชาไม่ตรงกับรายการวิชาที่มี
  const allSubs = (appState.settings && Array.isArray(appState.settings.subjects) && appState.settings.subjects.length > 0)
    ? appState.settings.subjects
    : DEFAULT_SUBJECTS;
  if (!allSubs.some(s => s.code === appState.activeSubject)) {
    appState.activeSubject = (allSubs[0] && allSubs[0].code) || '';
  }
}

let _saveLocalTimer = null;
let _saveLocalPending = false;

function _writeLocalStateNow() {
  _saveLocalPending = false;
  if (_saveLocalTimer) {
    clearTimeout(_saveLocalTimer);
    _saveLocalTimer = null;
  }
  try {
    localStorage.setItem(STORAGE_KEY, JSON.stringify({
      activeClassroom: appState.activeClassroom,
      activeSubject: appState.activeSubject,
      selectedAssignmentId: appState.selectedAssignmentId,
      filterStatus: appState.filterStatus,
      gradingMode: appState.gradingMode,
      reportPage: appState.reportPage,
      autoAdvance: appState.autoAdvance,
      isDirty: appState.isDirty,
      settings: appState.settings,
      students: appState.students,
      assignments: appState.assignments,
      submissions: appState.submissions,
      gradebookRatio: appState.gradebookRatio,
      finalDivisor: appState.finalDivisor || 2,
      gradebook: appState.gradebook,
      orphanGradebookRecords: appState.orphanGradebookRecords || {}
    }));
  } catch (e) {
    console.error('Error saving local state:', e);
  }
}

function flushLocalState() {
  if (_saveLocalPending || _saveLocalTimer) {
    _writeLocalStateNow();
  }
}

function saveLocalState(immediate = false) {
  if (immediate) {
    _writeLocalStateNow();
    return;
  }
  _saveLocalPending = true;
  if (_saveLocalTimer) clearTimeout(_saveLocalTimer);
  _saveLocalTimer = setTimeout(() => {
    _writeLocalStateNow();
  }, 350);
}

// ----------------- Default Sample Data -----------------
function seedDefaultState() {
  const sampleSubjects = [
    { code: 'ว101', name: 'รายวิชาตัวอย่าง', ratio: '70/30', finalDivisor: 2, classrooms: ['ม.1/1', 'ม.1/2'] }
  ];
  const sampleClassrooms = ['ม.1/1', 'ม.1/2'];
  appState.settings.subjects = sampleSubjects;
  appState.settings.classrooms = sampleClassrooms;
  appState.activeClassroom = 'ม.1/1';
  appState.activeSubject = 'ว101';

  // ตัวอย่าง ม.1/1 (5 คน) และ ม.1/2 (5 คน) สำหรับทดลองใช้งาน
  appState.students = [];
  const firstNames = ['กิตติภพ', 'กัญจน์', 'ขจรศักดิ์', 'ชนนิกานต์', 'ญาณิศา'];
  const lastNames = ['กัลยาณมิตร', 'ปรีชาชาญ', 'สุขประเสริฐ', 'รัตนากร', 'วิจิตรศิลป์'];

  for (let i = 0; i < 5; i++) {
    const prefix = i % 2 === 0 ? 'ด.ช. ' : 'ด.ญ. ';
    appState.students.push({
      no: i + 1,
      studentId: String(11001 + i),
      fullName: prefix + firstNames[i] + ' ' + lastNames[i],
      classroom: 'ม.1/1',
      status: 'ปกติ'
    });
  }

  for (let i = 0; i < 5; i++) {
    const prefix = i % 2 === 0 ? 'ด.ช. ' : 'ด.ญ. ';
    appState.students.push({
      no: i + 1,
      studentId: String(12001 + i),
      fullName: prefix + firstNames[4 - i] + ' ' + lastNames[i],
      classroom: 'ม.1/2',
      status: 'ปกติ'
    });
  }

  const demoSubj = 'ว101';
  appState.activeSubject = demoSubj;

  // ตัวอย่างงานสำหรับ ม.1/1
  appState.assignments = [
    { id: 'A01', title: '01 สมุดบันทึกสรุปบทเรียน', fullScore: 10, dueDate: '2026-11-10', subject: demoSubj, classroom: 'ม.1/1' },
    { id: 'A02', title: '02 ใบงานวิเคราะห์กรณีศึกษา', fullScore: 10, dueDate: '2026-11-17', subject: demoSubj, classroom: 'ม.1/1' }
  ];

  appState.selectedAssignmentId = 'A01';
  appState.selectedStudentId = '11001';

  // จำลองข้อมูลส่งงาน
  appState.submissions = {};
  appState.assignments.forEach((assign, aIdx) => {
    appState.students.filter(s => s.classroom === assign.classroom).forEach((st, sIdx) => {
      const key = `${assign.id}_${st.studentId}`;
      const isSub = (sIdx + aIdx) % 4 !== 0;
      if (isSub) {
        appState.submissions[key] = { status: 'ส่งแล้ว', score: 8 + (sIdx % 3) };
      } else {
        appState.submissions[key] = { status: 'ค้างส่ง', score: null };
      }
    });
  });

  saveLocalState();
}

/**
 * แนะนำการเริ่มต้นใช้งานเมื่อเปิดแอปครั้งแรกในเครื่องใหม่
 */
function checkFirstRunWizard() {
  const isFresh = !localStorage.getItem(STORAGE_KEY) || (!appState.settings.gasUrl && (!appState.students || appState.students.length === 0));
  if (!isFresh) return;

  showModernConfirm({
    title: '👋 ยินดีต้อนรับสู่ Smart Grade',
    subtitle: 'ระบบบันทึกคะแนนและตัดเกรดอัจฉริยะแบบ Offline-First\n\nสามารถเลือกเริ่มต้นใช้งานได้ 2 รูปแบบ:',
    icon: '🎓',
    iconBg: 'rgba(37, 99, 235, 0.12)',
    iconBorder: 'rgba(37, 99, 235, 0.25)',
    confirmText: '🚀 ทดลองใช้ด้วยข้อมูลตัวอย่าง',
    confirmClass: 'btn-primary',
    cancelText: '⚙️ ตั้งค่าเชื่อมต่อชีท',
    onConfirm: () => {
      seedDefaultState();
      saveLocalState();
      renderApp();
      showToast('🎉 โหลดข้อมูลตัวอย่างสำหรับทดลองใช้เรียบร้อยแล้ว');
    },
    onCancel: () => {
      switchTab('settings');
      showToast('กรุณากรอกข้อมูลและ Web App URL ในหน้าตั้งค่า');
    }
  });
}

// ----------------- Header & Context Control -----------------
function renderHeaderControls() {
  const container = document.getElementById('context-selector-container');
  if (!container) return;

  const subjectObj = getActiveSubjectObj();
  const subjectRooms = getClassroomsForSubject(appState.activeSubject);

  const subjectItemsHtml = appState.settings.subjects.map(s => {
    const isActive = s.code === appState.activeSubject;
    const sRooms = getClassroomsForSubject(s.code);
    return `
      <div class="popover-menu-item ${isActive ? 'active' : ''}" onclick="selectSubjectFromPopover('${escJsStr(s.code)}')">
        <div class="popover-item-main">
          <span class="popover-item-num">📖</span>
          <span class="popover-item-title">${esc(s.code)} ${esc(s.name)}</span>
        </div>
        <div class="popover-item-side">
          <span class="popover-item-tag">${sRooms.length} ห้อง</span>
          ${isActive ? '<span class="popover-item-check">✓</span>' : ''}
        </div>
      </div>
    `;
  }).join('');

  const classItemsHtml = subjectRooms.map(c => {
    const isActive = c === appState.activeClassroom;
    const count = appState.students.filter(st => st.classroom === c).length;
    return `
      <div class="popover-menu-item ${isActive ? 'active' : ''}" onclick="selectClassroomFromPopover('${escJsStr(c)}')">
        <div class="popover-item-main">
          <span class="popover-item-num">🏫</span>
          <span class="popover-item-title">ห้อง ${esc(c)}</span>
        </div>
        <div class="popover-item-side">
          <span class="popover-item-tag">${count} คน</span>
          ${isActive ? '<span class="popover-item-check">✓</span>' : ''}
        </div>
      </div>
    `;
  }).join('');

  container.innerHTML = `
    <div class="context-unified-bar">
      <div class="popover-dropdown-wrapper">
        <button type="button" class="context-popover-btn" onclick="toggleCustomDropdown('header-subject-popover', this, event)">
          <span class="context-bar-icon">📖</span>
          <span class="context-picker-text">${esc(subjectObj.code)}</span>
          <span class="popover-arrow">▾</span>
        </button>
        <div class="popover-dropdown-menu" id="header-subject-popover" style="display: none;">
          ${subjectItemsHtml}
        </div>
      </div>
      <span class="context-sep">•</span>
      <div class="popover-dropdown-wrapper">
        <button type="button" class="context-popover-btn" onclick="toggleCustomDropdown('header-classroom-popover', this, event)">
          <span class="context-bar-icon">🏫</span>
          <span class="context-picker-text">${esc(appState.activeClassroom)}</span>
          <span class="popover-arrow">▾</span>
        </button>
        <div class="popover-dropdown-menu" id="header-classroom-popover" style="display: none;">
          ${classItemsHtml}
        </div>
      </div>
    </div>
  `;
  const sidebarSubjectsEl = document.getElementById('sidebar-subjects-container');
  if (sidebarSubjectsEl) {
    const subs = (appState.settings && Array.isArray(appState.settings.subjects)) ? appState.settings.subjects : [];
    sidebarSubjectsEl.innerHTML = subs.map(s => {
      const isActive = s.code === appState.activeSubject;
      const sRooms = getClassroomsForSubject(s.code);
      return `
        <button type="button" class="sidebar-subject-btn ${isActive ? 'is-active' : ''}" onclick="selectSubjectFromSidebar('${escJsStr(s.code)}')" title="${esc(s.code)} ${esc(s.name)}">
          <span class="sidebar-subject-main">
            <svg class="sidebar-subject-icon" width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
              <path d="M4 19.5v-15A2.5 2.5 0 0 1 6.5 2H19a1 1 0 0 1 1 1v18a1 1 0 0 1-1 1H6.5a1 1 0 0 1 0-5H20"/>
            </svg>
            <span class="sidebar-subject-code">${esc(s.code)}</span>
          </span>
          <span class="sidebar-subject-count">${sRooms.length}</span>
        </button>
      `;
    }).join('');
  }
}

function selectSubjectFromSidebar(subCode) {
  closeMobileSidebar();
  changeActiveSubject(subCode);
}

function selectSubjectFromPopover(subCode) {
  closeAllCustomDropdowns();
  changeActiveSubject(subCode);
}

function selectClassroomFromPopover(classroom) {
  closeAllCustomDropdowns();
  changeActiveClassroom(classroom);
}

function selectAssignmentFromPopover(assignId) {
  closeAllCustomDropdowns();
  changeAssignment(assignId);
}

function applyContextChange({ subjectCode, classroom } = {}) {
  if (subjectCode) {
    appState.activeSubject = subjectCode;
    // ซิงค์เกณฑ์คะแนน (ratio / finalDivisor) ให้ตรงกับวิชาที่เลือก
    const subCfg = getSubjectConfig(subjectCode);
    appState.gradebookRatio = subCfg.ratio || '70/30';
    appState.finalDivisor = subCfg.finalDivisor || 2;
  }

  if (classroom) {
    appState.activeClassroom = classroom;
  } else if (subjectCode) {
    // ตรวจสอบว่าห้องเรียนปัจจุบันอยู่ในวิชาใหม่หรือไม่ หากไม่อยู่ ให้สลับไปยังห้องแรกของวิชานี้อัตโนมัติ
    const validRooms = getClassroomsForSubject(subjectCode);
    if (!validRooms.includes(appState.activeClassroom)) {
      appState.activeClassroom = validRooms[0] || (appState.settings.classrooms && appState.settings.classrooms[0]) || (DEFAULT_CLASSROOMS && DEFAULT_CLASSROOMS[0]) || '';
    }
  }

  // ปรับงานและนักเรียนที่เลือกให้ตรงกับวิชา/ห้องใหม่
  const classAssignments = getFilteredAssignments();
  if (classAssignments.length > 0) {
    appState.selectedAssignmentId = classAssignments[0].id;
  } else {
    appState.selectedAssignmentId = '';
  }
  const classStudents = getFilteredStudents();
  if (classStudents.length > 0) {
    appState.selectedStudentId = classStudents[0].studentId;
  } else {
    appState.selectedStudentId = '';
  }

  saveLocalState();
  renderHeaderControls();
  renderApp();
}

function changeActiveSubject(subCode) {
  applyContextChange({ subjectCode: subCode });
}

function changeActiveClassroom(className) {
  applyContextChange({ classroom: className });
}

function setOverviewScope(scope) {
  appState.overviewScope = scope;
  renderApp();
}

function selectClassroomAndFocus(classroom) {
  applyContextChange({ classroom });
  if (typeof showToast === 'function') {
    showToast('สลับไปดูห้อง ' + classroom + ' เรียบร้อยแล้ว');
  }
}

function selectSubjectAndClassroom(subjectCode, classroom) {
  applyContextChange({ subjectCode, classroom });
  if (typeof showToast === 'function') {
    showToast(`สลับไปวิชา ${subjectCode} ห้อง ${classroom} เรียบร้อยแล้ว`);
  }
}

window.setOverviewScope = setOverviewScope;
window.selectClassroomAndFocus = selectClassroomAndFocus;
window.selectSubjectAndClassroom = selectSubjectAndClassroom;

// ----------------- Anchored Popover Dropdown Engine (Image 1 Style) -----------------
function toggleCustomDropdown(popoverId, triggerBtn, event) {
  if (event && typeof event.stopPropagation === 'function') {
    event.stopPropagation();
  }
  const popover = document.getElementById(popoverId);
  if (!popover) return;
  const isCurrentlyOpen = popover.style.display === 'block';

  closeAllCustomDropdowns();

  if (!isCurrentlyOpen) {
    popover.style.display = 'block';
    if (triggerBtn) triggerBtn.classList.add('popover-open');
  }
}

function closeAllCustomDropdowns() {
  document.querySelectorAll('.popover-dropdown-menu').forEach(el => {
    el.style.display = 'none';
  });
  document.querySelectorAll('.popover-trigger-btn, .context-popover-btn').forEach(btn => {
    btn.classList.remove('popover-open');
  });
}

// Expose to window to guarantee zero shadowing from element prototypes
window.toggleCustomDropdown = toggleCustomDropdown;
window.closeAllCustomDropdowns = closeAllCustomDropdowns;
window.closeAllPopovers = closeAllCustomDropdowns;

// Global click outside listener for popover dropdowns
document.addEventListener('click', (e) => {
  if (!e.target.closest('.popover-dropdown-wrapper')) {
    closeAllCustomDropdowns();
  }
});

function setupEventListeners() {
  document.querySelectorAll('.nav-tab-btn, .bottom-nav-btn').forEach(btn => {
    btn.addEventListener('click', () => {
      switchTab(btn.getAttribute('data-tab'));
    });
  });

  const syncBtn = document.getElementById('manual-sync-btn');
  if (syncBtn) {
    syncBtn.addEventListener('click', triggerManualSync);
  }
  const mobileSyncBtn = document.getElementById('mobile-sync-btn');
  if (mobileSyncBtn) {
    mobileSyncBtn.addEventListener('click', triggerManualSync);
  }

  // Sidebar controls (Desktop collapse + Mobile drawer)
  const collapseBtn = document.getElementById('sidebar-collapse-btn');
  if (collapseBtn) {
    collapseBtn.addEventListener('click', toggleSidebarCollapse);
  }
  const mobileMenuBtn = document.getElementById('mobile-menu-btn');
  if (mobileMenuBtn) {
    mobileMenuBtn.addEventListener('click', openMobileSidebar);
  }
  const sidebarCloseBtn = document.getElementById('sidebar-close-btn');
  if (sidebarCloseBtn) {
    sidebarCloseBtn.addEventListener('click', () => closeMobileSidebar(false));
  }
  const sidebarBackdrop = document.getElementById('sidebar-backdrop');
  if (sidebarBackdrop) {
    sidebarBackdrop.addEventListener('click', () => closeMobileSidebar(false));
  }
  initSidebarState();

  // Escape & browser Back button close drawer/popovers/command palette cleanly
  window.addEventListener('keydown', (e) => {
    if ((e.ctrlKey || e.metaKey) && String(e.key || '').toLowerCase() === 'k') {
      e.preventDefault();
      if (document.getElementById('cmd-palette-modal')) closeCommandPalette();
      else openCommandPalette();
      return;
    }
    if (e.key === '/' && !e.ctrlKey && !e.metaKey && !e.altKey && !e.isComposing) {
      const t = e.target;
      const inField = t && (t.tagName === 'INPUT' || t.tagName === 'TEXTAREA' || t.tagName === 'SELECT' || t.isContentEditable);
      const modalOpen = Boolean(document.querySelector('.modal-overlay'));
      const gbfOpen = Boolean(typeof gbfActiveInput !== 'undefined' && gbfActiveInput);
      if (!inField && !modalOpen && !gbfOpen) {
        e.preventDefault();
        openCommandPalette();
        return;
      }
    }
    if (e.key === 'Escape') {
      if (document.getElementById('cmd-palette-modal')) {
        closeCommandPalette();
        return;
      }
      const sidebar = document.getElementById('app-sidebar');
      if (sidebar && sidebar.classList.contains('is-open')) {
        closeMobileSidebar(false);
      }
      closeAllCustomDropdowns();
    }
  });
  window.addEventListener('popstate', () => {
    if (document.getElementById('cmd-palette-modal')) {
      closeCommandPalette(true);
      return;
    }
    const sidebar = document.getElementById('app-sidebar');
    if (sidebar && sidebar.classList.contains('is-open')) {
      closeMobileSidebar(true);
    }
  });

  // PWA Install Prompt listener
  window.addEventListener('beforeinstallprompt', (e) => {
    e.preventDefault();
    _deferredPwaPrompt = e;
    updatePwaInstallButtonVisibility();
  });
  window.addEventListener('appinstalled', () => {
    _deferredPwaPrompt = null;
    updatePwaInstallButtonVisibility();
    showToast('✅ ติดตั้งแอป Smart Grade เรียบร้อยแล้ว');
  });
  updatePwaInstallButtonVisibility();

  // แป้นพิมพ์ลัดสำหรับคอมพิวเตอร์และ iPad ที่ต่อคีย์บอร์ด
  window.addEventListener('keydown', handleGlobalKeydown);

  // ตรวจจับเมื่ออุปกรณ์กลับมาต่อเน็ต ให้ Push ข้อมูลที่ค้างอยู่ขึ้นชีท
  window.addEventListener('online', () => {
    if (appState.isDirty && appState.settings.gasUrl) {
      showToast('📶 ตรวจพบสัญญาณอินเทอร์เน็ต กำลังซิงค์ข้อมูลค้างขึ้น Google Sheets...');
      pushFullStateToBackend().then(() => {
        showToast('✓ ซิงค์ข้อมูลค้างขึ้น Google Sheets เรียบร้อย');
      }).catch(() => {});
    }
  });

  // เมื่อสลับกลับมาที่หน้าเว็บนี้ และมีข้อมูลค้างอยู่ ให้ส่งขึ้น Google Sheets ทันที
  document.addEventListener('visibilitychange', () => {
    if (document.visibilityState === 'hidden') {
      flushLocalState();
    } else if (document.visibilityState === 'visible' && appState.isDirty && appState.settings.gasUrl) {
      pushFullStateToBackend().catch(() => {});
    }
  });

  // บันทึกสถานะลง localStorage ทันทีเมื่อซ่อน/ปิดหน้าเว็บ (รองรับ iOS Safari)
  window.addEventListener('pagehide', () => {
    flushLocalState();
  });

  // เตือนก่อนปิดหรือรีเฟรชหน้าเว็บหากยังมีข้อมูลที่ยังไม่ได้ซิงค์ขึ้น Google Sheets
  window.addEventListener('beforeunload', (e) => {
    flushLocalState();
    if (appState.isDirty || appState.isSyncing) {
      e.preventDefault();
      e.returnValue = '';
    }
  });
}

function handleGlobalKeydown(e) {
  if (appState.currentTab !== 'grading') return;
  // ป้องกันคีย์ลัดทำงานขณะมี Modal หรือ Popup เปิดอยู่
  if (document.querySelector('.modal-overlay')) return;
  // หากกำลังพิมพ์ในช่องค้นหาหรือช่องกรอกตัวเลข ไม่ดักจับปุ่มลัด
  if (e.target && (e.target.tagName === 'INPUT' || e.target.tagName === 'TEXTAREA' || e.target.tagName === 'SELECT')) {
    return;
  }

  if (e.key === 'ArrowUp') {
    e.preventDefault();
    navigateStudent(-1);
  } else if (e.key === 'ArrowDown') {
    e.preventDefault();
    navigateStudent(1);
  } else if (e.key === ' ' || e.code === 'Space') {
    e.preventDefault();
    if (appState.selectedStudentId) {
      toggleStudentStatusById(appState.selectedStudentId);
    }
  } else if (e.key >= '0' && e.key <= '9') {
    const currentAssignments = getFilteredAssignments();
    const currentAssignment = currentAssignments.find(a => a.id === appState.selectedAssignmentId) || currentAssignments[0];
    const score = Number(e.key);
    if (currentAssignment && score <= (currentAssignment.fullScore || 5)) {
      e.preventDefault();
      applyScore(score);
    }
  } else if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'z') {
    e.preventDefault();
    undoLastGrading();
  }
}

const PAGE_TAB_TITLES = {
  overview: 'ภาพรวม',
  grading: 'เช็กส่งงาน',
  gradebook: 'ทะเบียนคะแนน / ตัดเกรด',
  report: 'รายงาน / พิมพ์',
  students: 'รายชื่อนักเรียน',
  assignments: 'ภาระงาน',
  settings: 'ตั้งค่าระบบ'
};

function initSidebarState() {
  const shell = document.getElementById('app-shell');
  if (!shell) return;
  const saved = localStorage.getItem('sg_sidebar_collapsed');
  if (saved === '1') {
    shell.classList.add('is-collapsed');
  } else if (saved === '0') {
    shell.classList.remove('is-collapsed');
  } else if (window.innerWidth >= 1024 && window.innerWidth < 1360) {
    shell.classList.add('is-collapsed');
  }
}

function toggleSidebarCollapse() {
  const shell = document.getElementById('app-shell');
  if (!shell) return;
  const collapsed = shell.classList.toggle('is-collapsed');
  localStorage.setItem('sg_sidebar_collapsed', collapsed ? '1' : '0');
}

function openMobileSidebar() {
  const sidebar = document.getElementById('app-sidebar');
  const backdrop = document.getElementById('sidebar-backdrop');
  if (!sidebar || !backdrop) return;
  sidebar.classList.add('is-open');
  backdrop.classList.add('is-open');
  document.body.classList.add('sidebar-drawer-open');
  try {
    if (!window.history.state || !window.history.state.sgDrawer) {
      window.history.pushState({ sgDrawer: true }, '');
    }
  } catch (e) {}
}

function closeMobileSidebar(fromPopState = false) {
  const isPopState = (fromPopState === true);
  const sidebar = document.getElementById('app-sidebar');
  const backdrop = document.getElementById('sidebar-backdrop');
  const wasOpen = Boolean(sidebar && sidebar.classList.contains('is-open'));
  if (sidebar) sidebar.classList.remove('is-open');
  if (backdrop) backdrop.classList.remove('is-open');
  document.body.classList.remove('sidebar-drawer-open');
  if (wasOpen && !isPopState) {
    try {
      if (window.history.state && window.history.state.sgDrawer) {
        window.history.back();
      }
    } catch (e) {}
  }
}

function switchTab(tabName) {
  appState.currentTab = tabName;
  if (tabName !== 'gradebook' && typeof closeGradebookFloatingKeypad === 'function') {
    closeGradebookFloatingKeypad();
  }
  closeMobileSidebar();
  document.querySelectorAll('.nav-tab-btn, .bottom-nav-btn').forEach(btn => {
    const isActive = btn.getAttribute('data-tab') === tabName;
    btn.classList.toggle('active', isActive);
    if (isActive) btn.setAttribute('aria-current', 'page');
    else btn.removeAttribute('aria-current');
  });
  const titleEl = document.getElementById('topbar-page-title');
  if (titleEl && PAGE_TAB_TITLES[tabName]) {
    titleEl.textContent = PAGE_TAB_TITLES[tabName];
  }
  renderApp();
  window.scrollTo({ top: 0, behavior: 'smooth' });
}

// ----------------- Filter Utilities -----------------
function getFilteredStudents() {
  return appState.students.filter(s => s.classroom === appState.activeClassroom);
}

function getFilteredAssignments() {
  return appState.assignments.filter(a => 
    (a.classroom === appState.activeClassroom || !a.classroom) &&
    (a.subject === appState.activeSubject || !a.subject)
  );
}

/**
 * ระบุช่วงคะแนนของภาระงาน ('pre' = ก่อนกลางภาค, 'post' = หลังกลางภาค)
 * งานเดิมที่ไม่ระบุค่าจะถือเป็น 'pre' อัตโนมัติเพื่อไม่กระทบคะแนนเดิม
 */
function getAssignmentPeriod(assign) {
  if (!assign) return 'pre';
  if (assign.period === 'post' || assign.period === 'หลังกลางภาค') return 'post';
  const map = appState.settings && appState.settings.assignmentPeriods;
  if (map && typeof map === 'object' && map[assign.id] === 'post') return 'post';
  return 'pre';
}

function syncAssignmentPeriodSettings() {
  if (!appState.settings) appState.settings = {};
  const map = {};
  (appState.assignments || []).forEach(a => {
    if (a && a.id && getAssignmentPeriod(a) === 'post') {
      map[a.id] = 'post';
    }
  });
  appState.settings.assignmentPeriods = map;
}

// ----------------- คะแนนพิเศษ (Bonus Points — เก็บแยกใน Settings ไม่ปนภาระงานหลัก) -----------------
const BONUS_REASON_PRESETS = ['ส่งก่อนเวลา', 'ร่วมกิจกรรม', 'ตอบคำถาม', 'ช่วยงานห้อง', 'นำเสนอดี'];

function getBonusKey(subj, room, studentId) {
  return `${subj || appState.activeSubject || ''}_${room || appState.activeClassroom || ''}_${String(studentId || '')}`;
}

function getStudentBonusEntries(subj, room, studentId) {
  const map = appState.settings && appState.settings.bonusPoints;
  if (!map || typeof map !== 'object') return [];
  const key = getBonusKey(subj, room, studentId);
  const arr = map[key];
  return Array.isArray(arr) ? arr : [];
}

function getStudentBonusTotal(subj, room, studentId) {
  const entries = getStudentBonusEntries(subj, room, studentId);
  if (entries.length === 0) return 0;
  let sum = 0;
  for (let i = 0; i < entries.length; i++) {
    sum += (Number(entries[i] && entries[i].s) || 0);
  }
  return Math.max(0, Math.round((sum + Number.EPSILON) * 10) / 10);
}

function formatBonusDateShort() {
  const now = new Date();
  return `${now.getDate()}/${now.getMonth() + 1}`;
}

function refreshViewsAfterBonusChange() {
  const container = document.getElementById('app-view-container');
  if (!container) return;
  if (appState.currentTab === 'grading') renderGrading(container);
  else if (appState.currentTab === 'gradebook') renderGradebook(container);
  else if (appState.currentTab === 'report') renderReport(container);
}

function closeBonusModal() {
  const el = document.getElementById('bonus-points-modal');
  if (el) el.remove();
}

function setBonusQuickScore(val) {
  const input = document.getElementById('bonus-score-input');
  if (input) input.value = val;
  document.querySelectorAll('#bonus-points-modal .bonus-quick-btn').forEach(btn => {
    btn.classList.toggle('active', Number(btn.getAttribute('data-val')) === Number(val));
  });
  updateBulkBonusSubmitLabel();
}

function setBonusQuickNote(text) {
  const input = document.getElementById('bonus-note-input');
  if (input) input.value = text;
}

function switchBonusModalTab(tab) {
  const isBulk = tab === 'bulk';
  const singlePane = document.getElementById('bonus-pane-single');
  const bulkPane = document.getElementById('bonus-pane-bulk');
  const subtitle = document.getElementById('bonus-modal-subtitle');
  const dialog = document.querySelector('#bonus-points-modal .modal-content');
  if (singlePane) singlePane.style.display = isBulk ? 'none' : '';
  if (bulkPane) bulkPane.style.display = isBulk ? '' : 'none';
  if (dialog) dialog.style.maxWidth = isBulk ? '560px' : '440px';
  if (subtitle) {
    subtitle.textContent = isBulk
      ? subtitle.getAttribute('data-bulk-text')
      : subtitle.getAttribute('data-single-text');
  }
  document.querySelectorAll('#bonus-points-modal .bonus-tab-btn').forEach(btn => {
    btn.classList.toggle('active', btn.getAttribute('data-btab') === tab);
  });
  if (isBulk) updateBulkBonusSubmitLabel();
}

function filterBulkBonusStudents(query) {
  const q = String(query || '').trim().toLowerCase();
  document.querySelectorAll('#bonus-bulk-grid .bonus-bulk-item').forEach(item => {
    const hay = item.getAttribute('data-search') || '';
    item.style.display = (!q || hay.includes(q)) ? '' : 'none';
  });
}

function toggleAllBulkBonusStudents(checked) {
  document.querySelectorAll('#bonus-bulk-grid .bonus-bulk-item').forEach(item => {
    if (checked && item.style.display === 'none') return;
    const cb = item.querySelector('input[type="checkbox"]');
    if (cb) {
      cb.checked = checked;
      item.classList.toggle('selected', checked);
    }
  });
  updateBulkBonusSubmitLabel();
}

function toggleBulkBonusItem(cb) {
  const item = cb && cb.closest('.bonus-bulk-item');
  if (item) item.classList.toggle('selected', cb.checked);
  updateBulkBonusSubmitLabel();
}

function updateBulkBonusSubmitLabel() {
  const selected = document.querySelectorAll('#bonus-bulk-grid input[type="checkbox"]:checked').length;
  const countBadge = document.getElementById('bonus-bulk-count');
  const submitBtn = document.getElementById('bonus-bulk-submit-btn');
  const scoreEl = document.getElementById('bonus-score-input');
  const score = Math.round(((Number(scoreEl && scoreEl.value) || 0) + Number.EPSILON) * 10) / 10;
  document.querySelectorAll('#bonus-points-modal .bonus-quick-btn').forEach(btn => {
    btn.classList.toggle('active', Number(btn.getAttribute('data-val')) === score);
  });
  if (countBadge) countBadge.textContent = `${selected} คน`;
  if (submitBtn) {
    submitBtn.disabled = selected === 0;
    submitBtn.textContent = selected > 0
      ? `⭐ เพิ่ม +${score > 0 ? score : 0} ให้ ${selected} คนที่เลือก`
      : '⭐ กรุณาเลือกนักเรียนอย่างน้อย 1 คน';
  }
}

function openBonusModal(studentId, event, initialTab = 'single') {
  if (event && event.stopPropagation) event.stopPropagation();
  const sid = String(studentId || appState.selectedStudentId || '');
  const st = (appState.students || []).find(s => String(s.studentId) === sid && (s.classroom === appState.activeClassroom || !s.classroom));
  if (!st) {
    showToast('⚠️ ไม่พบข้อมูลนักเรียน');
    return;
  }

  closeBonusModal();

  const subj = appState.activeSubject;
  const room = appState.activeClassroom;
  const entries = getStudentBonusEntries(subj, room, sid);
  const total = getStudentBonusTotal(subj, room, sid);
  const subCfg = getSubjectConfig(subj);
  const maxPost = subCfg.ratio === '80/20' ? 30 : 20;
  const rec = getOrCreateGradeRecord(st);
  const projectedPost = Math.min(maxPost, Math.round(((Number(rec.attPost) || 0) + (Number(rec.workPost) || 0) + total) * 10) / 10);
  const roomStudents = getFilteredStudents();

  const historyHtml = entries.length > 0
    ? entries.map((e, idx) => `
        <div class="bonus-entry-row">
          <div class="bonus-entry-main">
            <span class="bonus-entry-score">+${Number(e.s) || 0}</span>
            <span class="bonus-entry-note">${esc(e.n || 'คะแนนพิเศษ')}</span>
            <span class="bonus-entry-date">${esc(e.d || '')}</span>
          </div>
          <button type="button" class="bonus-del-btn" onclick="deleteBonusEntry('${escJsStr(sid)}', ${idx})" title="ลบรายการนี้">✕</button>
        </div>
      `).join('')
    : '<div class="bonus-empty">ยังไม่มีประวัติคะแนนพิเศษ (ไม่นับเป็นงานค้าง)</div>';

  const bulkGridHtml = roomStudents.length > 0
    ? roomStudents.map(rs => {
        const rSid = String(rs.studentId || '');
        const rTotal = getStudentBonusTotal(subj, room, rSid);
        const searchHay = `${rs.no} ${rSid} ${rs.fullName}`.toLowerCase();
        return `
          <label class="bonus-bulk-item" data-search="${esc(searchHay)}">
            <input type="checkbox" value="${esc(rSid)}" onchange="toggleBulkBonusItem(this)">
            <span class="bonus-bulk-no">${rs.no}</span>
            <span class="bonus-bulk-name">${esc(rs.fullName)}</span>
            ${rTotal > 0 ? `<span class="bonus-bulk-existing">⭐+${rTotal}</span>` : ''}
          </label>
        `;
      }).join('')
    : '<div class="bonus-empty">ยังไม่มีรายชื่อนักเรียนในห้องนี้</div>';

  const singleSubText = `เลขที่ ${st.no} • ${st.fullName}`;
  const bulkSubText = `ห้อง ${room} • ${roomStudents.length} คน`;

  const modal = document.createElement('div');
  modal.id = 'bonus-points-modal';
  modal.className = 'modal-overlay';
  modal.onclick = (e) => { if (e.target === modal) closeBonusModal(); };
  modal.innerHTML = `
    <div class="modal-content" style="max-width: ${initialTab === 'bulk' ? '560px' : '440px'};" role="dialog" aria-modal="true" aria-label="คะแนนพิเศษ">
      <div class="modal-header">
        <div style="min-width: 0;">
          <h3 style="margin: 0; font-size: 1rem;">⭐ คะแนนพิเศษ</h3>
          <div id="bonus-modal-subtitle"
               data-single-text="${esc(singleSubText)}"
               data-bulk-text="${esc(bulkSubText)}"
               style="font-size: 0.78rem; color: var(--text-secondary); margin-top: 2px; overflow: hidden; text-overflow: ellipsis; white-space: nowrap;">
            ${esc(initialTab === 'bulk' ? bulkSubText : singleSubText)}
          </div>
        </div>
        <button type="button" class="btn btn-secondary btn-sm" onclick="closeBonusModal()">✕</button>
      </div>
      <div class="modal-body bonus-modal-body">
        <div class="bonus-tab-switch" role="tablist">
          <button type="button" class="bonus-tab-btn ${initialTab !== 'bulk' ? 'active' : ''}" data-btab="single" onclick="switchBonusModalTab('single')">
            👤 คนนี้
          </button>
          <button type="button" class="bonus-tab-btn ${initialTab === 'bulk' ? 'active' : ''}" data-btab="bulk" onclick="switchBonusModalTab('bulk')">
            👥 หลายคน (${roomStudents.length})
          </button>
        </div>

        <div>
          <div class="bonus-field-label">เลือกคะแนนที่ต้องการเพิ่ม</div>
          <div class="bonus-quick-grid">
            ${[1, 2, 3, 5].map(v => `
              <button type="button" class="bonus-quick-btn ${v === 1 ? 'active' : ''}" data-val="${v}" onclick="setBonusQuickScore(${v})">+${v}</button>
            `).join('')}
            <input type="number" id="bonus-score-input" class="form-input bonus-custom-input" value="1" min="0.5" max="20" step="0.5" inputmode="decimal" oninput="updateBulkBonusSubmitLabel()" aria-label="คะแนนพิเศษ">
          </div>
        </div>

        <div>
          <div class="bonus-field-label">เหตุผล (ไม่บังคับ)</div>
          <div class="bonus-reason-chips">
            ${BONUS_REASON_PRESETS.map(r => `
              <button type="button" class="bonus-reason-chip" onclick="setBonusQuickNote('${escJsStr(r)}')">${esc(r)}</button>
            `).join('')}
          </div>
          <input type="text" id="bonus-note-input" class="form-input bonus-note-field" placeholder="เหตุผล เช่น ส่งก่อนเวลา, ตอบคำถาม..." maxlength="40">
        </div>

        <!-- แท็บ 1: เฉพาะคนนี้ -->
        <div id="bonus-pane-single" style="${initialTab === 'bulk' ? 'display: none;' : ''} display: flex; flex-direction: column; gap: 0.65rem;">
          <div class="bonus-summary-bar">
            <div>รวมคะแนนพิเศษ: <strong style="color: #B45309; font-size: 1.02rem;">+${total}</strong></div>
            <div style="font-size: 0.75rem; color: var(--text-secondary);">รวมหลังกลางภาค: <strong>${projectedPost}/${maxPost}</strong></div>
          </div>

          <button type="button" class="btn btn-primary" style="width: 100%;" onclick="submitBonusEntry('${escJsStr(sid)}')">
            ⭐ เพิ่มคะแนนพิเศษให้คนนี้
          </button>

          <div>
            <div style="font-size: 0.76rem; font-weight: 600; color: var(--text-secondary); margin-bottom: 0.3rem;">ประวัติการให้ (${entries.length} ครั้ง)</div>
            <div class="bonus-history-list">${historyHtml}</div>
          </div>
        </div>

        <!-- แท็บ 2: ให้หลายคนพร้อมกัน -->
        <div id="bonus-pane-bulk" style="${initialTab === 'bulk' ? '' : 'display: none;'}">
          <div class="bonus-bulk-toolbar">
            <input type="search" class="form-input bonus-bulk-search" placeholder="🔍 ค้นหาเลขที่ / ชื่อ..." oninput="filterBulkBonusStudents(this.value)" aria-label="ค้นหานักเรียน">
            <div class="bonus-bulk-actions">
              <button type="button" class="bonus-mini-btn" onclick="toggleAllBulkBonusStudents(true)">ทั้งหมด</button>
              <button type="button" class="bonus-mini-btn" onclick="toggleAllBulkBonusStudents(false)">ล้าง</button>
              <span class="bonus-bulk-count" id="bonus-bulk-count">0 คน</span>
            </div>
          </div>
          <div class="bonus-bulk-grid" id="bonus-bulk-grid">${bulkGridHtml}</div>
          <button type="button" id="bonus-bulk-submit-btn" class="btn btn-primary" style="width: 100%; margin-top: 0.6rem;" disabled onclick="submitBulkBonus()">
            ⭐ กรุณาเลือกนักเรียนอย่างน้อย 1 คน
          </button>
        </div>
      </div>
    </div>
  `;
  document.body.appendChild(modal);
  if (initialTab === 'bulk') updateBulkBonusSubmitLabel();
}

function submitBulkBonus() {
  const scoreEl = document.getElementById('bonus-score-input');
  const noteEl = document.getElementById('bonus-note-input');
  const score = Math.round(((Number(scoreEl && scoreEl.value) || 0) + Number.EPSILON) * 10) / 10;
  if (score <= 0 || score > 20) {
    showToast('⚠️ กรุณาระบุคะแนนพิเศษระหว่าง 0.5 - 20');
    return;
  }
  const checked = Array.from(document.querySelectorAll('#bonus-bulk-grid input[type="checkbox"]:checked'));
  if (checked.length === 0) {
    showToast('⚠️ กรุณาเลือกนักเรียนอย่างน้อย 1 คน');
    return;
  }
  const note = ((noteEl && noteEl.value) || '').trim().slice(0, 40) || 'คะแนนพิเศษ';
  const dateStr = formatBonusDateShort();

  if (!appState.settings) appState.settings = {};
  if (!appState.settings.bonusPoints || typeof appState.settings.bonusPoints !== 'object') {
    appState.settings.bonusPoints = {};
  }
  const subj = appState.activeSubject;
  const room = appState.activeClassroom;
  const subCfg = getSubjectConfig(subj);

  checked.forEach(cb => {
    const sid = String(cb.value || '');
    if (!sid) return;
    const key = getBonusKey(subj, room, sid);
    if (!Array.isArray(appState.settings.bonusPoints[key])) {
      appState.settings.bonusPoints[key] = [];
    }
    appState.settings.bonusPoints[key].push({ s: score, n: note, d: dateStr });

    const st = (appState.students || []).find(s => String(s.studentId) === sid && (s.classroom === room || !s.classroom));
    if (st) {
      const rec = getOrCreateGradeRecord(st);
      appState.gradebook[key] = calculateGradeRecord(rec, subCfg.ratio);
    }
  });

  appState.isDirty = true;
  updateSyncIndicator('dirty');
  saveLocalState();
  scheduleAutoSync('full');
  refreshViewsAfterBonusChange();
  closeBonusModal();
  showToast(`⭐ เพิ่มคะแนนพิเศษ +${score} ให้ ${checked.length} คนเรียบร้อยแล้ว`);
}

function submitBonusEntry(studentId) {
  const sid = String(studentId || '');
  const scoreEl = document.getElementById('bonus-score-input');
  const noteEl = document.getElementById('bonus-note-input');
  const score = Math.round(((Number(scoreEl && scoreEl.value) || 0) + Number.EPSILON) * 10) / 10;
  if (score <= 0 || score > 20) {
    showToast('⚠️ กรุณาระบุคะแนนพิเศษระหว่าง 0.5 - 20');
    return;
  }
  const note = ((noteEl && noteEl.value) || '').trim().slice(0, 40) || 'คะแนนพิเศษ';

  if (!appState.settings) appState.settings = {};
  if (!appState.settings.bonusPoints || typeof appState.settings.bonusPoints !== 'object') {
    appState.settings.bonusPoints = {};
  }
  const subj = appState.activeSubject;
  const room = appState.activeClassroom;
  const key = getBonusKey(subj, room, sid);
  if (!Array.isArray(appState.settings.bonusPoints[key])) {
    appState.settings.bonusPoints[key] = [];
  }
  appState.settings.bonusPoints[key].push({ s: score, n: note, d: formatBonusDateShort() });

  // อัปเดตบันทึกคะแนนในหน้าตัดเกรดทันที
  const st = (appState.students || []).find(s => String(s.studentId) === sid && (s.classroom === room || !s.classroom));
  if (st) {
    const rec = getOrCreateGradeRecord(st);
    const subCfg = getSubjectConfig(subj);
    appState.gradebook[key] = calculateGradeRecord(rec, subCfg.ratio);
  }

  appState.isDirty = true;
  updateSyncIndicator('dirty');
  saveLocalState();
  scheduleAutoSync('full');
  refreshViewsAfterBonusChange();
  openBonusModal(sid);
  showToast(`⭐ เพิ่มคะแนนพิเศษ +${score}${st ? ` ให้ ${st.fullName}` : ''} เรียบร้อยแล้ว`);
}

function deleteBonusEntry(studentId, idx) {
  const sid = String(studentId || '');
  const subj = appState.activeSubject;
  const room = appState.activeClassroom;
  const key = getBonusKey(subj, room, sid);
  const map = appState.settings && appState.settings.bonusPoints;
  if (!map || !Array.isArray(map[key])) return;
  if (idx < 0 || idx >= map[key].length) return;

  map[key].splice(idx, 1);
  if (map[key].length === 0) {
    delete map[key];
  }

  const st = (appState.students || []).find(s => String(s.studentId) === sid && (s.classroom === room || !s.classroom));
  if (st) {
    const rec = getOrCreateGradeRecord(st);
    const subCfg = getSubjectConfig(subj);
    appState.gradebook[key] = calculateGradeRecord(rec, subCfg.ratio);
  }

  appState.isDirty = true;
  updateSyncIndicator('dirty');
  saveLocalState();
  scheduleAutoSync('full');
  refreshViewsAfterBonusChange();
  openBonusModal(sid);
  showToast('🗑️ ลบรายการคะแนนพิเศษแล้ว');
}

function toggleBonusInReport() {
  appState.showBonusInReport = !appState.showBonusInReport;
  const container = document.getElementById('app-view-container');
  if (container) renderReport(container);
}

/**
 * คำนวณผลรวมคะแนนงานของนักเรียน 1 คน แยกเป็น ก่อนกลางภาค (pre) และ หลังกลางภาค (post)
 */
function computeStudentAssignmentWorkScores(subj, room, studentId) {
  const sid = String(studentId || '');
  const assignments = (appState.assignments || []).filter(a => a.subject === subj && a.classroom === room);
  let workPre = 0;
  let workPost = 0;
  let preCount = 0;
  let postCount = 0;

  assignments.forEach(a => {
    const period = getAssignmentPeriod(a);
    if (period === 'post') postCount++;
    else preCount++;

    const sub = appState.submissions && appState.submissions[a.id + '_' + sid];
    if (sub && sub.status === 'ส่งแล้ว' && sub.score !== null && sub.score !== undefined && sub.score !== '') {
      const sc = Number(sub.score) || 0;
      if (period === 'post') workPost += sc;
      else workPre += sc;
    }
  });

  workPre = Math.round((workPre + Number.EPSILON) * 10) / 10;
  workPost = Math.round((workPost + Number.EPSILON) * 10) / 10;

  return { workPre, workPost, preCount, postCount };
}

function getActiveSubjectObj() {
  return appState.settings.subjects.find(s => s.code === appState.activeSubject) || { code: appState.activeSubject, name: '' };
}

// ----------------- Views Router (พร้อม Error Boundary) -----------------
function renderApp() {
  const container = document.getElementById('app-view-container');
  if (!container) return;

  try {
    switch (appState.currentTab) {
      case 'overview': renderOverview(container); break;
      case 'grading': renderGrading(container); break;
      case 'gradebook': renderGradebook(container); break;
      case 'report': renderReport(container); break;
      case 'students': renderStudents(container); break;
      case 'assignments': renderAssignments(container); break;
      case 'settings': renderSettings(container); break;
      default: renderOverview(container);
    }
  } catch (err) {
    console.error('Fatal rendering error:', err);
    container.innerHTML = `
      <div class="card" style="text-align: center; padding: 2.5rem; max-width: 600px; margin: 2rem auto;">
        <div style="font-size: 3rem; margin-bottom: 1rem;">⚠️</div>
        <h3 style="color: var(--danger); margin-bottom: 0.5rem;">เกิดข้อผิดพลาดในการแสดงผล</h3>
        <p style="color: var(--text-secondary); font-size: 0.9rem; margin-bottom: 1.5rem;">
          ${esc(err.message || 'ไม่สามารถโหลดหน้าจอนี้ได้ ข้อมูลของคุณยังปลอดภัยอยู่ในเครื่อง')}
        </p>
        <div style="display: flex; gap: 0.75rem; justify-content: center;">
          <button class="btn btn-primary" onclick="window.location.reload()">🔄 โหลดหน้าเว็บใหม่</button>
          <button class="btn btn-secondary" onclick="pullFromGoogleSheets(true)">☁️ ดึงข้อมูลจากชีท</button>
        </div>
      </div>
    `;
  }
}

// ----------------- View: Overview / Dashboard -----------------
function renderOverview(container) {
  const currentStudents = getFilteredStudents();
  const currentAssignments = getFilteredAssignments();
  const subjectObj = getActiveSubjectObj();

  // จัดเรียงรายวิชา: ให้วิชาที่กำลังเลือก/สอนอยู่ (activeSubject) ขึ้นมาแสดงเป็นอันดับ 1 บนสุดเสมอ
  const allSubjects = (appState.settings && Array.isArray(appState.settings.subjects) && appState.settings.subjects.length > 0)
    ? appState.settings.subjects
    : DEFAULT_SUBJECTS;

  const sortedSubjects = [...allSubjects].sort((a, b) => {
    if (a.code === appState.activeSubject) return -1;
    if (b.code === appState.activeSubject) return 1;
    return 0;
  });

  let grandExpected = 0;
  let grandSubmitted = 0;
  let totalTaughtRoomsCount = 0;

  const subjectsComparison = sortedSubjects.map(sub => {
    const subRooms = getClassroomsForSubject(sub.code);
    totalTaughtRoomsCount += subRooms.length;

    const subAssignments = appState.assignments.filter(a =>
      (a.subject === sub.code || !a.subject)
    );

    const roomsData = subRooms.map(room => {
      const rStudents = appState.students.filter(s => s.classroom === room);
      const rAssignments = appState.assignments.filter(a =>
        (a.classroom === room || !a.classroom) &&
        (a.subject === sub.code || !a.subject)
      );
      const rExpected = rStudents.length * rAssignments.length;
      let rSub = 0;
      rAssignments.forEach(assign => {
        rStudents.forEach(st => {
          const key = `${assign.id}_${st.studentId}`;
          const subRec = appState.submissions[key];
          if (subRec && subRec.status === 'ส่งแล้ว') rSub++;
        });
      });
      grandExpected += rExpected;
      grandSubmitted += rSub;
      const rPct = rExpected > 0 ? Math.round((rSub / rExpected) * 100) : 0;
      const isCurrent = (sub.code === appState.activeSubject && room === appState.activeClassroom);
      return {
        classroom: room,
        studentsCount: rStudents.length,
        assignmentsCount: rAssignments.length,
        submitted: rSub,
        pending: rExpected - rSub,
        pct: rPct,
        isCurrent: isCurrent
      };
    });

    return {
      subject: sub,
      assignmentsCount: subAssignments.length,
      rooms: roomsData
    };
  });

  const grandPending = grandExpected - grandSubmitted;
  const grandPct = grandExpected > 0 ? Math.round((grandSubmitted / grandExpected) * 100) : 0;

  // คำนวณรายชื่อนักเรียนที่ค้างส่งสะสมสูงสุดในห้องนี้ (Top 5)
  const studentPendingCounts = currentStudents.map(st => {
    let pending = 0;
    currentAssignments.forEach(assign => {
      const key = `${assign.id}_${st.studentId}`;
      const sub = appState.submissions[key];
      if (!sub || sub.status !== 'ส่งแล้ว') pending++;
    });
    return { ...st, pendingCount: pending };
  }).filter(s => s.pendingCount > 0)
    .sort((a, b) => b.pendingCount - a.pendingCount)
    .slice(0, 5);

  let riskCardHtml = '';
  if (currentAssignments.length > 0 && studentPendingCounts.length > 0) {
    const itemsHtml = studentPendingCounts.map(st => `
      <div class="risk-student-card">
        <div class="risk-row-top">
          <div class="risk-name-group">
            <span class="risk-student-no">#${st.no}</span>
            <span class="risk-student-fullname">${esc(st.fullName)}</span>
          </div>
          <button class="btn btn-secondary btn-sm risk-action-btn" onclick="quickJumpToGrade('${escJsStr(st.studentId)}')">
            ✏️ ตรวจงาน
          </button>
        </div>
        <div class="risk-row-bottom">
          <span class="risk-student-meta">รหัส ${esc(st.studentId)} • ${esc(st.classroom)}</span>
          <span class="risk-badge">⚠️ ค้าง ${st.pendingCount} งาน</span>
        </div>
      </div>
    `).join('');

    riskCardHtml = `
      <div class="card" style="margin-top: 1.25rem;">
        <div style="display: flex; justify-content: space-between; align-items: flex-start; margin-bottom: 0.875rem; flex-wrap: wrap; gap: 0.5rem;">
          <div>
            <h3 class="risk-heading-responsive">
              <span class="risk-heading-main">⚠️ นักเรียนที่ค้างส่งสะสมสูงสุด</span>
              <span class="risk-heading-room">(ห้อง ${esc(appState.activeClassroom)})</span>
            </h3>
          </div>
          <span style="font-size: 0.78rem; color: var(--text-muted); align-self: flex-end;">ลำดับความสำคัญในการติดตามงานก่อนตัดเกรด</span>
        </div>
        <div>
          ${itemsHtml}
        </div>
      </div>
    `;
  }

  // แถบห้องเรียนด่วนเฉพาะวิชานี้
  const allClassrooms = getClassroomsForSubject(appState.activeSubject);
  const classPillsHtml = allClassrooms.map(c => {
    const count = appState.students.filter(s => s.classroom === c).length;
    const isActive = c === appState.activeClassroom;
    return `
      <button class="class-pill ${isActive ? 'active' : ''}" onclick="changeActiveClassroom('${escJsStr(c)}')">
        ${esc(c)} <span class="badge">${count} คน</span>
      </button>
    `;
  }).join('');

  container.innerHTML = `
    <!-- แถบเลือกห้องเรียนด่วน (${allClassrooms.length} ห้อง) -->
    <div class="classroom-pill-strip">
      <span style="font-size: 0.8rem; font-weight: 600; color: var(--text-secondary); white-space: nowrap;">เลือกระดับชั้น:</span>
      ${classPillsHtml}
    </div>

    <div class="overview-single-col">
      <div class="card donut-container">
        <div class="overview-context-banner">
          <h2 class="overview-context-title">${esc(subjectObj.code)} ${esc(subjectObj.name)} • ${esc(appState.activeClassroom)}</h2>
          <p class="overview-context-sub">ภาคเรียนที่ ${esc(appState.settings.term)}/${esc(appState.settings.academicYear)} | ${esc(appState.settings.schoolName)}</p>
        </div>

        <div class="overview-donut-head">
          <h3 class="overview-donut-title">
            <span>📊 สัดส่วนส่งงานทุกวิชาและทุกห้องเรียน</span>
          </h3>
          <span class="overview-donut-badge">
            ${allSubjects.length} วิชา • ${totalTaughtRoomsCount} ห้อง
          </span>
        </div>

          <!-- สรุปตัวเลขภาพรวมทุกวิชา -->
          <div class="all-rooms-summary-bar">
            <span class="all-rooms-sum-chip">📊 ส่งครบเฉลี่ยรวม: <strong>${grandPct}%</strong></span>
            <span class="all-rooms-sum-chip text-green">✓ ส่งแล้ว: <strong>${grandSubmitted}</strong> ครั้ง</span>
            <span class="all-rooms-sum-chip text-red">⏳ ค้างส่ง: <strong>${grandPending}</strong> ครั้ง</span>
            <span class="all-rooms-sum-chip">📚 สอน ${allSubjects.length} วิชา (${totalTaughtRoomsCount} ห้อง)</span>
          </div>

          <!-- แสดงแยกตามรายวิชา มีเส้นกั้นและแบนเนอร์วิชาชัดเจน (วิชาที่กำลังสอนอยู่จะแสดงอันดับ 1 บนสุดเสมอ) -->
          ${subjectsComparison.map((item, sIdx) => {
            const isSubjActive = (item.subject.code === appState.activeSubject);
            return `
            <div class="overview-subj-block ${isSubjActive ? 'is-active-subject-block' : ''}" style="${sIdx > 0 ? 'margin-top: 1.15rem; border-top: 1px solid var(--border-light); padding-top: 0.95rem;' : 'margin-top: 0.65rem;'}">
              <div class="overview-subj-header" style="display: flex; align-items: center; justify-content: space-between; margin-bottom: 0.55rem; flex-wrap: wrap; gap: 0.4rem;">
                <div style="display: flex; align-items: center; gap: 0.45rem;">
                  <span style="font-size: 1.05rem;">📚</span>
                  <span style="font-weight: 700; font-size: 0.92rem; color: var(--text-main);">${esc(item.subject.code)} ${esc(item.subject.name)}</span>
                  ${isSubjActive ? '<span class="badge" style="background: var(--primary); color: #FFFFFF; font-size: 0.7rem; padding: 0.15rem 0.5rem; border-radius: var(--radius-pill); font-weight: 700; box-shadow: var(--shadow-xs);">⭐ วิชาที่กำลังสอน</span>' : ''}
                </div>
                <span style="font-size: 0.76rem; color: var(--text-secondary); background: var(--bg-subtle); padding: 0.15rem 0.5rem; border-radius: var(--radius-pill); border: 1px solid var(--border-light);">
                  ${item.rooms.length} ห้องเรียน • ${item.assignmentsCount} ภาระงาน
                </span>
              </div>

              <div class="all-rooms-donut-gallery">
                ${item.rooms.length === 0 ? `
                  <div style="grid-column: 1 / -1; padding: 0.75rem; text-align: center; font-size: 0.8rem; color: var(--text-muted); font-style: italic;">
                    ยังไม่มีห้องเรียนที่สอนในวิชานี้
                  </div>
                ` : item.rooms.map(r => {
                  const cDashoffset = 226.2 - (226.2 * r.pct) / 100;
                  const isGood = r.pct >= 80;
                  const isWarn = r.pct >= 50 && r.pct < 80;
                  const color = r.assignmentsCount === 0 ? '#94A3B8' : (isGood ? '#10B981' : (isWarn ? '#F59E0B' : '#EF4444'));
                  return `
                    <div class="mini-donut-card ${r.isCurrent ? 'is-active-room' : ''}" 
                         onclick="selectSubjectAndClassroom('${escJsStr(item.subject.code)}', '${escJsStr(r.classroom)}')" 
                        >
                      <div class="mini-donut-header">
                        <span class="mini-donut-room">🏫 ${esc(r.classroom)}</span>
                        <span class="mini-donut-count">${r.studentsCount} คน</span>
                      </div>
                      <div class="mini-donut-content">
                        <div class="mini-donut-chart">
                          <svg viewBox="0 0 90 90" class="mini-donut-svg">
                            <circle class="mini-donut-track" cx="45" cy="45" r="36" fill="none" stroke-width="8" />
                            <circle cx="45" cy="45" r="36" fill="none" stroke="${color}" stroke-width="8"
                              stroke-dasharray="226.2" stroke-dashoffset="${r.assignmentsCount === 0 ? 226.2 : cDashoffset}" stroke-linecap="round"
                              transform="rotate(-90 45 45)" />
                            <text x="45" y="45" text-anchor="middle" dominant-baseline="central" alignment-baseline="central" fill="${color}"
                              font-family="Prompt, system-ui, -apple-system, sans-serif" font-size="${r.assignmentsCount === 0 ? '22' : (r.pct === 100 ? '18' : '20')}" font-weight="800">
                              ${r.assignmentsCount === 0 ? '-' : r.pct + '%'}
                            </text>
                          </svg>
                        </div>
                        <div class="mini-donut-stats">
                          <div class="mini-stat-item">
                            <span class="mini-stat-dot" style="background: #10B981;"></span>
                            <span class="mini-stat-text">ส่ง ${r.submitted}</span>
                          </div>
                          <div class="mini-stat-item">
                            <span class="mini-stat-dot" style="background: #EF4444;"></span>
                            <span class="mini-stat-text">ค้าง ${r.pending}</span>
                          </div>
                          <div class="mini-stat-item mini-stat-assign">
                            <span class="mini-stat-text">${r.assignmentsCount} งาน</span>
                          </div>
                        </div>
                      </div>
                      ${r.isCurrent ? `
                        <div class="active-room-tag">
                          <span>📍 ห้องปัจจุบัน</span>
                        </div>
                      ` : ''}
                    </div>
                  `;
                }).join('')}
              </div>
            </div>
          `;
          }).join('')}
          <div style="margin-top: 1rem; width: 100%; border-top: 1px solid var(--border-light); padding-top: 0.75rem; text-align: center; display: flex; flex-direction: column; gap: 0.5rem;">
            <button class="btn btn-secondary btn-sm" onclick="pullFromGoogleSheets(true)" style="width: 100%;">
              ☁️ ดึงข้อมูลล่าสุดจาก Google Sheets
            </button>
            <a href="javascript:void(0)" onclick="openSpreadsheetInGoogleDrive()" style="font-size: 0.85rem; color: var(--primary); text-decoration: none; font-weight: 500; display: inline-flex; align-items: center; justify-content: center; gap: 0.35rem; cursor: pointer;">
              <span>📊 เปิดดูชีทจริงใน Google Drive</span> ↗
            </a>
          </div>
        </div>
    </div>

    ${riskCardHtml}
  `;
}

function quickJumpToGrade(studentId) {
  appState.selectedStudentId = studentId;
  switchTab('grading');
}

// ----------------- View: Grading (Touch & Numpad) -----------------
function renderGrading(container) {
  const currentStudents = getFilteredStudents();
  const currentAssignments = getFilteredAssignments();

  if (currentAssignments.length === 0) {
    container.innerHTML = `
      <div class="card" style="text-align: center; padding: 2rem;">
        <h3>ยังไม่มีรายการงานสำหรับวิชา ${esc(appState.activeSubject)} ในห้อง ${esc(appState.activeClassroom)}</h3>
        <p style="color: var(--text-secondary); margin: 0.75rem 0;">คุณสามารถเพิ่มงานใหม่สำหรับห้องนี้ได้ทันที</p>
        <button class="btn btn-primary" onclick="switchTab('assignments')">+ เพิ่มงานใหม่</button>
      </div>
    `;
    return;
  }

  // จำตำแหน่ง Scroll เดิมของรายชื่อนักเรียน เพื่อไม่ให้เด้งไปบนสุดเวลาแตะให้คะแนน
  const studentListEl = container.querySelector('.student-list');
  const savedScrollTop = studentListEl ? studentListEl.scrollTop : 0;

  let currentAssignment = currentAssignments.find(a => a.id === appState.selectedAssignmentId) || currentAssignments[0];
  appState.selectedAssignmentId = currentAssignment.id;

  let submittedCount = 0;
  let pendingCount = 0;
  currentStudents.forEach(st => {
    const key = `${currentAssignment.id}_${st.studentId}`;
    const sub = appState.submissions[key];
    if (sub && sub.status === 'ส่งแล้ว') submittedCount++;
    else pendingCount++;
  });

  const filteredStudents = currentStudents.filter(st => {
    const key = `${currentAssignment.id}_${st.studentId}`;
    const sub = appState.submissions[key] || { status: 'ค้างส่ง' };
    if (appState.filterStatus === 'submitted') return sub.status === 'ส่งแล้ว';
    if (appState.filterStatus === 'pending') return sub.status === 'ค้างส่ง';
    return true;
  });

  let activeStudent = currentStudents.find(s => s.studentId === appState.selectedStudentId) || currentStudents[0];
  if (activeStudent) appState.selectedStudentId = activeStudent.studentId;

  const activeSubmissionKey = activeStudent ? `${currentAssignment.id}_${activeStudent.studentId}` : '';
  const activeSubmission = activeStudent ? (appState.submissions[activeSubmissionKey] || { status: 'ค้างส่ง', score: null }) : null;

  // สร้างปุ่ม Numpad แบบไดนามิกตามคะแนนเต็มจริง (fullScore)
  const maxScore = currentAssignment.fullScore || 5;
  let numpadButtonsHtml = '';
  if (maxScore <= 10) {
    const btns = [];
    for (let s = maxScore; s >= 0; s--) {
      btns.push(`<button class="numpad-btn ${s === maxScore ? 'full-score' : ''}" onclick="applyScore(${s})">${s === maxScore ? '🌟 ' : ''}${s}</button>`);
    }
    numpadButtonsHtml = btns.join('');
  } else {
    const steps = [maxScore, Math.round(maxScore * 0.9), Math.round(maxScore * 0.8), Math.round(maxScore * 0.7), Math.round(maxScore * 0.6), Math.round(maxScore * 0.5), Math.round(maxScore * 0.4), 0];
    const uniqueSteps = [...new Set(steps)].sort((a,b) => b - a);
    numpadButtonsHtml = uniqueSteps.map(s => `
      <button class="numpad-btn ${s === maxScore ? 'full-score' : ''}" onclick="applyScore(${s})">
        ${s === maxScore ? '🌟 ' : ''}${s}
      </button>
    `).join('');
  }

  container.innerHTML = `
    <div class="assignment-bar">
      <div class="assign-bar-row-1">
        <div class="popover-dropdown-wrapper assign-popover-wrapper">
          <button type="button" class="popover-trigger-btn" onclick="toggleCustomDropdown('assign-popover-menu', this, event)" id="assignment-picker-btn">
            <span class="popover-trigger-text">📚 ${esc(currentAssignment.title)} (เต็ม ${currentAssignment.fullScore})</span>
            <span class="assign-period-pill ${getAssignmentPeriod(currentAssignment) === 'post' ? 'period-post' : 'period-pre'}" style="font-size: 0.68rem; padding: 1px 6px;">${getAssignmentPeriod(currentAssignment) === 'post' ? 'หลังกลาง' : 'ก่อนกลาง'}</span>
            <span class="popover-trigger-arrow">▾</span>
          </button>
          <div class="popover-dropdown-menu" id="assign-popover-menu" style="display: none;">
            ${currentAssignments.map((a, idx) => {
              const isActive = a.id === currentAssignment.id;
              const isPost = getAssignmentPeriod(a) === 'post';
              return `
                <div class="popover-menu-item ${isActive ? 'active' : ''}" onclick="selectAssignmentFromPopover('${escJsStr(a.id)}')">
                  <div class="popover-item-main">
                    <span class="popover-item-num">${idx + 1}.</span>
                    <span class="popover-item-title">${esc(a.title)}</span>
                  </div>
                  <div class="popover-item-side">
                    <span class="assign-period-pill ${isPost ? 'period-post' : 'period-pre'}" style="font-size: 0.66rem; padding: 1px 6px;">${isPost ? 'หลังกลาง' : 'ก่อนกลาง'}</span>
                    <span class="popover-item-tag">เต็ม ${a.fullScore}</span>
                    ${isActive ? '<span class="popover-item-check">✓</span>' : ''}
                  </div>
                </div>
              `;
            }).join('')}
          </div>
        </div>
        <div class="btn-group">
          <button class="btn btn-secondary btn-sm" onclick="navigateAssignment(-1)" data-tooltip="งานก่อนหน้า">◀</button>
          <button class="btn btn-secondary btn-sm" onclick="navigateAssignment(1)" data-tooltip="งานถัดไป">▶</button>
          <button class="btn btn-secondary btn-sm" onclick="switchTab('assignments')" data-tooltip="จัดการภาระงาน">📚</button>
        </div>
      </div>

      <div class="assign-bar-row-2">
        <button class="btn btn-secondary btn-sm btn-open-report" onclick="switchTab('report')" data-tooltip="ไปหน้ารายงานเพื่อพิมพ์ A4">
          📄 รายงาน A4
        </button>
        <div class="mode-toggle-group">
          <button class="mode-btn ${appState.gradingMode === 'rapid' ? 'active' : ''}" onclick="setGradingMode('rapid')" data-tooltip="แตะ = ส่งด่วนได้เต็ม">
            ⚡ ตรวจด่วน
          </button>
          <button class="mode-btn ${appState.gradingMode === 'detailed' ? 'active' : ''}" onclick="setGradingMode('detailed')" data-tooltip="แตะเลือก แล้วระบุคะแนน">
            📝 ตรวจละเอียด
          </button>
        </div>
        <div class="btn-group">
          <button class="btn btn-success btn-sm btn-mark-all" onclick="markAllRemainingAsSubmitted()" data-tooltip="ส่งครบทุกคน (ได้เต็ม)">
            ⚡ ส่งแล้วทุกคน
          </button>
          <button class="btn btn-secondary btn-sm btn-clear-sub" onclick="clearAssignmentSubmissions()" data-tooltip="รีเซ็ตเป็นค้างส่งทุกคน">
            🔄 ล้างส่ง
          </button>
        </div>
      </div>
    </div>

    <div class="grading-layout">
      <!-- รายชื่อนักเรียน -->
      <div class="student-table-container">
        <div class="table-action-bar">
          <div class="filter-pills">
            <button class="pill-btn ${appState.filterStatus === 'all' ? 'active' : ''}" data-filter="all" onclick="setFilter('all')">
              ทั้งหมด (${currentStudents.length})
            </button>
            <button class="pill-btn ${appState.filterStatus === 'submitted' ? 'active' : ''}" data-filter="submitted" onclick="setFilter('submitted')">
              ส่งแล้ว (${submittedCount})
            </button>
            <button class="pill-btn ${appState.filterStatus === 'pending' ? 'active' : ''}" data-filter="pending" onclick="setFilter('pending')">
              ค้างส่ง (${pendingCount})
            </button>
          </div>
          <div class="quick-search-box">
            <span class="quick-search-icon" aria-hidden="true">🔍</span>
            <input type="search" id="grading-student-search" class="quick-search-input"
              placeholder="ค้นหาเลขที่ / รหัส / ชื่อ..."
              value="${esc(appState.gradingSearchQuery || '')}"
              oninput="handleGradingSearch(this.value)"
              onkeydown="if (event.key === 'Enter') { event.preventDefault(); jumpToFirstGradingMatch(); }"
              aria-label="ค้นหานักเรียน">
            <span class="quick-search-count" id="grading-search-count"></span>
          </div>
        </div>

        <div class="student-list">
          ${filteredStudents.length > 0 ? filteredStudents.map(st => {
            const key = `${currentAssignment.id}_${st.studentId}`;
            const sub = appState.submissions[key] || { status: 'ค้างส่ง', score: null };
            const isSelected = activeStudent && st.studentId === activeStudent.studentId;
            const isSubmitted = sub.status === 'ส่งแล้ว';
            const rowClickAction = appState.gradingMode === 'rapid'
              ? `quickGradeStudent('${escJsStr(st.studentId)}')`
              : `selectStudent('${escJsStr(st.studentId)}')`;
            const searchHaystack = `${st.no} ${st.studentId} ${st.fullName}`.toLowerCase();
            const q = (appState.gradingSearchQuery || '').trim().toLowerCase();
            const isHiddenBySearch = q && !searchHaystack.includes(q);
            const bonusTotal = getStudentBonusTotal(appState.activeSubject, appState.activeClassroom, st.studentId);

            return `
              <div class="student-row ${isSelected ? 'selected' : ''}" data-sid="${esc(st.studentId)}" data-search="${esc(searchHaystack)}" style="${isHiddenBySearch ? 'display: none;' : ''}" onclick="${rowClickAction}">
                <span class="student-no">${st.no}</span>
                <span class="student-code col-code">${esc(st.studentId)}</span>
                <span class="student-name">${esc(st.fullName)}${bonusTotal > 0 ? ` <span class="student-bonus-chip" onclick="openBonusModal('${escJsStr(st.studentId)}', event)" title="ดู/แก้ไขคะแนนพิเศษ">⭐+${bonusTotal}</span>` : ''}</span>
                <div>
                  <span class="status-badge ${isSubmitted ? 'submitted' : 'pending'}" onclick="toggleStudentStatus(event, '${escJsStr(st.studentId)}')">
                    ${isSubmitted ? '✓ ส่งแล้ว' : '✕ ค้างส่ง'}
                  </span>
                </div>
                <div class="score-display-group">
                  <div class="score-display ${sub.score !== null && sub.score !== '' ? '' : 'empty'}">
                    ${sub.score !== null && sub.score !== '' ? sub.score : '-'}
                  </div>
                  <button type="button" class="btn-score-dec" onclick="adjustStudentScore(event, '${escJsStr(st.studentId)}', -1)" data-tooltip="หักคะแนนส่งช้า (-1)">−</button>
                </div>
              </div>
            `;
          }).join('') : `
            <div style="padding: 2rem; text-align: center; color: var(--text-secondary);">
              ไม่พบนักเรียนในห้อง ${esc(appState.activeClassroom)}
              <br><button class="btn btn-primary btn-sm" style="margin-top: 0.75rem;" onclick="openImportModal('${escJsStr(appState.activeClassroom)}')">📥 นำเข้ารายชื่อห้องนี้</button>
            </div>
          `}
        </div>
      </div>

      <!-- แป้นตัวเลขบนหน้าจอ (Touch Numpad สำหรับ iPad และมือถือ) -->
      <div>
        <div class="keypad-panel">
          ${activeStudent ? `
            <div class="active-student-card">
              <div class="active-student-top-row">
                <div class="active-student-no">เลขที่ ${activeStudent.no} • รหัส ${esc(activeStudent.studentId)} • ห้อง ${esc(activeStudent.classroom)}</div>
                ${(() => {
                  const ab = getStudentBonusTotal(appState.activeSubject, appState.activeClassroom, activeStudent.studentId);
                  return `<button type="button" class="bonus-trigger-btn ${ab > 0 ? 'has-bonus' : ''}" onclick="openBonusModal(appState.selectedStudentId, event)">⭐ พิเศษ${ab > 0 ? ` +${ab}` : ''}</button>`;
                })()}
              </div>
              <div class="active-student-title">${esc(activeStudent.fullName)}</div>
              <div class="active-student-status-line" style="font-size: 0.85rem; color: var(--text-secondary); margin-top: 4px;">
                สถานะ: <strong>${activeSubmission.status}</strong> 
                ${activeSubmission.score !== null && activeSubmission.score !== '' ? `| คะแนน: <strong style="color: var(--primary); font-size: 1.15rem;">${activeSubmission.score}</strong>` : ''}
              </div>
            </div>

            <div class="status-toggle-row">
              <button class="toggle-opt-btn ${activeSubmission.status === 'ส่งแล้ว' ? 'active-submitted' : ''}" data-status="ส่งแล้ว"
                onclick="setStudentStatus(appState.selectedStudentId, 'ส่งแล้ว')">
                ✓ ส่งแล้ว
              </button>
              <button class="toggle-opt-btn ${activeSubmission.status === 'ค้างส่ง' ? 'active-pending' : ''}" data-status="ค้างส่ง"
                onclick="setStudentStatus(appState.selectedStudentId, 'ค้างส่ง')">
                ✕ ค้างส่ง
              </button>
            </div>

            <div class="quick-score-grid">
              ${numpadButtonsHtml}
            </div>

            <div style="display: flex; gap: 0.35rem; margin-top: 0.5rem; align-items: center;">
              <input type="number" id="custom-score-input" class="form-input" style="padding: 0.35rem 0.5rem; font-size: 0.85rem;" placeholder="ระบุคะแนนเอง (เช่น 7.5)" step="0.5" min="0" max="${maxScore}" onkeydown="if(event.key==='Enter') applyCustomScore(${maxScore})" />
              <button class="btn btn-secondary btn-sm" onclick="applyCustomScore(${maxScore})" style="white-space: nowrap;">✓ ให้คะแนน</button>
            </div>

            <div style="display: flex; gap: 0.5rem; margin-top: 0.5rem;">
              <button class="btn btn-secondary btn-sm" style="flex: 1;" onclick="navigateStudent(-1)">
                ▲ คนก่อนหน้า
              </button>
              <button class="btn btn-primary btn-sm" style="flex: 1;" onclick="navigateStudent(1)">
                ▼ คนถัดไป
              </button>
            </div>

            <div class="advance-toggle-container">
              <span>ข้ามไปคนถัดไปอัตโนมัติ</span>
              <input type="checkbox" ${appState.autoAdvance ? 'checked' : ''} onchange="toggleAutoAdvance(this.checked)">
            </div>
          ` : `
            <p style="color: var(--text-muted); text-align: center;">แตะเลือกนักเรียนในตารางเพื่อบันทึกคะแนน</p>
          `}
        </div>
      </div>
    </div>
  `;

  // คืนตำแหน่ง Scroll ให้คงที่ ไม่เด้งกลับไปบนสุด
  const newStudentListEl = container.querySelector('.student-list');
  if (newStudentListEl && savedScrollTop > 0) {
    newStudentListEl.scrollTop = savedScrollTop;
  }
}

function applyCustomScore(max) {
  const input = document.getElementById('custom-score-input');
  if (!input || input.value === '') return;
  let val = parseFloat(input.value);
  if (isNaN(val)) return;
  if (val < 0) val = 0;
  if (max !== undefined && val > max) val = max;
  applyScore(val);
}

// ----------------- Grading Actions -----------------
function changeAssignment(assignId) {
  appState.selectedAssignmentId = assignId;
  saveLocalState();
  renderGrading(document.getElementById('app-view-container'));
}

function navigateAssignment(step) {
  const currentAssignments = getFilteredAssignments();
  const currentIdx = currentAssignments.findIndex(a => a.id === appState.selectedAssignmentId);
  const nextIdx = currentIdx + step;
  if (nextIdx >= 0 && nextIdx < currentAssignments.length) {
    changeAssignment(currentAssignments[nextIdx].id);
  }
}

/**
 * อัปเดต DOM หน้าตรวจงานเฉพาะจุด (แถวนักเรียน + จำนวนใน Filter pills + แผงแป้นคะแนน)
 * เพื่อลดการสร้าง innerHTML ทั้งหน้าใหม่ทุกครั้งที่แตะ; จะ fallback ไป renderGrading() เฉพาะเมื่อจำเป็น
 */
function patchGradingDOM(changedStudentIds = []) {
  const container = document.getElementById('app-view-container');
  if (!container) return false;
  const listEl = container.querySelector('.student-list');
  const keypadEl = container.querySelector('.keypad-panel');
  if (!listEl || !keypadEl) {
    renderGrading(container);
    return false;
  }

  const currentAssignments = getFilteredAssignments();
  const currentAssignment = currentAssignments.find(a => a.id === appState.selectedAssignmentId) || currentAssignments[0];
  if (!currentAssignment) {
    renderGrading(container);
    return false;
  }

  const currentStudents = getFilteredStudents();
  const rowMap = new Map();
  listEl.querySelectorAll('.student-row[data-sid]').forEach(row => {
    rowMap.set(row.getAttribute('data-sid'), row);
  });

  // ตรวจสอบว่านักเรียนที่มีการเปลี่ยนแปลงยังคงอยู่ใน Filter ปัจจุบันหรือไม่
  const idsToCheck = Array.isArray(changedStudentIds) ? changedStudentIds : [changedStudentIds];
  for (const rawSid of idsToCheck) {
    if (!rawSid) continue;
    const sid = String(rawSid);
    const key = `${currentAssignment.id}_${sid}`;
    const sub = appState.submissions[key] || { status: 'ค้างส่ง', score: null };
    const shouldBeVisible =
      appState.filterStatus === 'all' ||
      (appState.filterStatus === 'submitted' && sub.status === 'ส่งแล้ว') ||
      (appState.filterStatus === 'pending' && sub.status === 'ค้างส่ง');
    const existingRow = rowMap.get(sid);
    if (shouldBeVisible !== !!existingRow) {
      renderGrading(container);
      return false;
    }
  }

  const activeStudent = currentStudents.find(s => String(s.studentId) === String(appState.selectedStudentId)) || currentStudents[0];
  if (activeStudent) {
    appState.selectedStudentId = activeStudent.studentId;
    if (!keypadEl.querySelector('.active-student-card')) {
      renderGrading(container);
      return false;
    }
  }

  // 1. อัปเดตแถวนักเรียนที่เปลี่ยนสถานะ/คะแนน
  for (const rawSid of idsToCheck) {
    if (!rawSid) continue;
    const sid = String(rawSid);
    const row = rowMap.get(sid);
    if (!row) continue;
    const key = `${currentAssignment.id}_${sid}`;
    const sub = appState.submissions[key] || { status: 'ค้างส่ง', score: null };
    const isSubmitted = sub.status === 'ส่งแล้ว';
    const hasScore = sub.score !== null && sub.score !== '' && sub.score !== undefined;

    const badge = row.querySelector('.status-badge');
    if (badge) {
      badge.className = `status-badge ${isSubmitted ? 'submitted' : 'pending'}`;
      badge.textContent = isSubmitted ? '✓ ส่งแล้ว' : '✕ ค้างส่ง';
    }
    const scoreEl = row.querySelector('.score-display');
    if (scoreEl) {
      scoreEl.className = `score-display ${hasScore ? '' : 'empty'}`;
      scoreEl.textContent = hasScore ? sub.score : '-';
    }
  }

  // 2. อัปเดตไฮไลต์แถวที่เลือกอยู่
  listEl.querySelectorAll('.student-row.selected').forEach(r => r.classList.remove('selected'));
  if (activeStudent) {
    const selectedRow = rowMap.get(String(activeStudent.studentId));
    if (selectedRow) selectedRow.classList.add('selected');
  }

  // 3. อัปเดตตัวเลขสรุปใน Filter pills
  let submittedCount = 0;
  let pendingCount = 0;
  currentStudents.forEach(st => {
    const sub = appState.submissions[`${currentAssignment.id}_${st.studentId}`];
    if (sub && sub.status === 'ส่งแล้ว') submittedCount++;
    else pendingCount++;
  });
  const pillAll = container.querySelector('.pill-btn[data-filter="all"]');
  const pillSub = container.querySelector('.pill-btn[data-filter="submitted"]');
  const pillPen = container.querySelector('.pill-btn[data-filter="pending"]');
  if (pillAll) pillAll.textContent = `ทั้งหมด (${currentStudents.length})`;
  if (pillSub) pillSub.textContent = `ส่งแล้ว (${submittedCount})`;
  if (pillPen) pillPen.textContent = `ค้างส่ง (${pendingCount})`;

  // 4. อัปเดตแผงแป้นคะแนน (Keypad Panel)
  if (activeStudent) {
    const activeSub = appState.submissions[`${currentAssignment.id}_${activeStudent.studentId}`] || { status: 'ค้างส่ง', score: null };
    const noEl = keypadEl.querySelector('.active-student-no');
    const titleEl = keypadEl.querySelector('.active-student-title');
    const statusLineEl = keypadEl.querySelector('.active-student-status-line');
    if (noEl) noEl.textContent = `เลขที่ ${activeStudent.no} • รหัส ${activeStudent.studentId} • ห้อง ${activeStudent.classroom}`;
    if (titleEl) titleEl.textContent = activeStudent.fullName;
    if (statusLineEl) {
      const hasScore = activeSub.score !== null && activeSub.score !== '' && activeSub.score !== undefined;
      statusLineEl.innerHTML = `สถานะ: <strong>${esc(activeSub.status)}</strong> ${hasScore ? `| คะแนน: <strong style="color: var(--primary); font-size: 1.15rem;">${esc(String(activeSub.score))}</strong>` : ''}`;
    }
    const subBtn = keypadEl.querySelector('.toggle-opt-btn[data-status="ส่งแล้ว"]');
    const penBtn = keypadEl.querySelector('.toggle-opt-btn[data-status="ค้างส่ง"]');
    if (subBtn) subBtn.classList.toggle('active-submitted', activeSub.status === 'ส่งแล้ว');
    if (penBtn) penBtn.classList.toggle('active-pending', activeSub.status === 'ค้างส่ง');

    const bonusBtn = keypadEl.querySelector('.bonus-trigger-btn');
    if (bonusBtn) {
      const ab = getStudentBonusTotal(appState.activeSubject, appState.activeClassroom, activeStudent.studentId);
      bonusBtn.classList.toggle('has-bonus', ab > 0);
      bonusBtn.textContent = `⭐ พิเศษ${ab > 0 ? ` +${ab}` : ''}`;
    }

    const customInput = document.getElementById('custom-score-input');
    if (customInput) customInput.value = '';
  }

  return true;
}

function selectStudent(studentId) {
  appState.selectedStudentId = studentId;
  patchGradingDOM([]);
}

function navigateStudent(step) {
  const currentStudents = getFilteredStudents();
  const currentAssignments = getFilteredAssignments();
  const currentAssignment = currentAssignments.find(a => a.id === appState.selectedAssignmentId) || currentAssignments[0];

  // เลื่อนตาม Filter ที่กำลังเปิดดูอยู่จริง (ทั้งหมด, ส่งแล้ว, ค้างส่ง)
  const visibleStudents = currentStudents.filter(st => {
    if (!currentAssignment) return true;
    const key = `${currentAssignment.id}_${st.studentId}`;
    const sub = appState.submissions[key] || { status: 'ค้างส่ง' };
    if (appState.filterStatus === 'submitted') return sub.status === 'ส่งแล้ว';
    if (appState.filterStatus === 'pending') return sub.status === 'ค้างส่ง';
    return true;
  });

  if (visibleStudents.length === 0) {
    renderGrading(document.getElementById('app-view-container'));
    return;
  }

  const currentIdx = visibleStudents.findIndex(s => s.studentId === appState.selectedStudentId);
  const nextIdx = currentIdx + step;

  if (nextIdx >= 0 && nextIdx < visibleStudents.length) {
    selectStudent(visibleStudents[nextIdx].studentId);
  } else {
    // หากถึงคนสุดท้ายของห้อง ให้อัปเดตตารางแสดงผลทันที เพื่อแสดงคะแนนที่เพิ่งให้ไป
    renderGrading(document.getElementById('app-view-container'));
  }
}

function setFilter(filter) {
  appState.filterStatus = filter;
  renderGrading(document.getElementById('app-view-container'));
}

function toggleAutoAdvance(checked) {
  appState.autoAdvance = checked;
  saveLocalState();
}

function setGradingMode(mode) {
  appState.gradingMode = mode;
  saveLocalState();
  renderGrading(document.getElementById('app-view-container'));
  if (mode === 'rapid') {
    showToast('⚡ เปิดโหมดตรวจด่วน: แตะชื่อนักเรียนเพื่อเช็คส่งเต็มคะแนนทันที');
  } else {
    showToast('📝 เปิดโหมดตรวจละเอียด: เลือกนักเรียนแล้วกดให้คะแนนบนแป้นตัวเลข');
  }
}

function quickGradeStudent(studentId) {
  const currentAssignments = getFilteredAssignments();
  const currentAssignment = currentAssignments.find(a => a.id === appState.selectedAssignmentId) || currentAssignments[0];
  if (!currentAssignment) return;

  const currentStudents = getFilteredStudents();
  const student = currentStudents.find(s => s.studentId === studentId);
  const studentName = student ? student.fullName : `รหัส ${studentId}`;

  const key = `${currentAssignment.id}_${studentId}`;
  const prevSub = appState.submissions[key] ? { ...appState.submissions[key] } : { status: 'ค้างส่ง', score: null };

  // บันทึกข้อมูลสำหรับเลิกทำ (Undo)
  lastGradingAction = {
    studentId: studentId,
    studentName: studentName,
    assignmentId: currentAssignment.id,
    previousState: prevSub
  };

  const nextStatus = prevSub.status === 'ส่งแล้ว' ? 'ค้างส่ง' : 'ส่งแล้ว';
  const fullScore = currentAssignment.fullScore || 5;
  const nextScore = nextStatus === 'ส่งแล้ว' ? fullScore : null;

  // หาตัวนักเรียนคนถัดไปตาม Filter ปัจจุบันล่วงหน้า (ก่อนเปลี่ยนสถานะ)
  let nextStudentIdToSelect = null;
  if (appState.autoAdvance && nextStatus === 'ส่งแล้ว') {
    const visibleStudents = currentStudents.filter(st => {
      const k = `${currentAssignment.id}_${st.studentId}`;
      const s = appState.submissions[k] || { status: 'ค้างส่ง' };
      if (appState.filterStatus === 'submitted') return s.status === 'ส่งแล้ว';
      if (appState.filterStatus === 'pending') return s.status === 'ค้างส่ง';
      return true;
    });
    const curIdx = visibleStudents.findIndex(s => s.studentId === studentId);
    if (curIdx !== -1 && curIdx + 1 < visibleStudents.length) {
      nextStudentIdToSelect = visibleStudents[curIdx + 1].studentId;
    }
  }

  appState.submissions[key] = {
    ...prevSub,
    status: nextStatus,
    score: nextScore,
    updatedAt: new Date().toISOString()
  };

  appState.selectedStudentId = nextStudentIdToSelect || studentId;
  appState.isDirty = true;
  saveLocalState();
  scheduleAutoSync();

  if (nextStatus === 'ส่งแล้ว') {
    showToastWithAction(`✓ ${studentName} ได้ ${nextScore}/${fullScore} คะแนน`, '↩️ เลิกทำ', undoLastGrading);
  } else {
    showToastWithAction(`✕ ${studentName} ปรับเป็นค้างส่ง`, '↩️ เลิกทำ', undoLastGrading);
  }

  patchGradingDOM([studentId]);
}

/**
 * ปรับคะแนนขึ้น/ลงทีละ 1 คะแนนบนมือถือ (สำหรับกรณีส่งช้า หรือตัดแต้มด่วน)
 */
function adjustStudentScore(event, studentId, delta) {
  if (event) event.stopPropagation();
  const currentAssignments = getFilteredAssignments();
  const assign = currentAssignments.find(a => a.id === appState.selectedAssignmentId) || currentAssignments[0];
  if (!assign) return;

  const maxScore = assign.fullScore || 5;
  const key = `${assign.id}_${studentId}`;
  const sub = appState.submissions[key];

  let currentScore;
  if (!sub || sub.status !== 'ส่งแล้ว' || sub.score === null || sub.score === '') {
    currentScore = delta < 0 ? maxScore : 0;
  } else {
    currentScore = Number(sub.score);
  }

  let newScore = Math.max(0, Math.min(maxScore, Math.round((currentScore + delta) * 10) / 10));

  appState.submissions[key] = {
    ...sub,
    assignmentId: assign.id,
    studentId: studentId,
    status: 'ส่งแล้ว',
    score: newScore,
    updatedAt: new Date().toISOString()
  };

  appState.selectedStudentId = studentId;
  appState.isDirty = true;
  saveLocalState();
  scheduleAutoSync();
  patchGradingDOM([studentId]);

  const currentStudents = getFilteredStudents();
  const st = currentStudents.find(s => s.studentId === studentId);
  const name = st ? st.fullName : '';
  showToast(`✏️ ${name}: ${newScore}/${maxScore} คะแนน`);
}

function undoLastGrading() {
  if (!lastGradingAction) return;
  const { studentId, studentName, assignmentId, previousState } = lastGradingAction;
  const key = `${assignmentId}_${studentId}`;

  appState.submissions[key] = { ...previousState };
  appState.selectedStudentId = studentId;
  appState.selectedAssignmentId = assignmentId;
  lastGradingAction = null;
  appState.isDirty = true;

  saveLocalState();
  scheduleAutoSync();
  renderGrading(document.getElementById('app-view-container'));
  showToast(`↩️ คืนสถานะเดิมของ ${studentName} เรียบร้อยแล้ว`);
}

function toggleStudentStatusById(studentId) {
  const currentAssignments = getFilteredAssignments();
  const currentAssignment = currentAssignments.find(a => a.id === appState.selectedAssignmentId) || currentAssignments[0];
  if (!currentAssignment) return;

  const currentStudents = getFilteredStudents();
  const student = currentStudents.find(s => s.studentId === studentId);
  const studentName = student ? student.fullName : `รหัส ${studentId}`;

  const key = `${currentAssignment.id}_${studentId}`;
  const current = appState.submissions[key] || { status: 'ค้างส่ง', score: null };
  const nextStatus = current.status === 'ส่งแล้ว' ? 'ค้างส่ง' : 'ส่งแล้ว';

  lastGradingAction = {
    studentId: studentId,
    studentName: studentName,
    assignmentId: currentAssignment.id,
    previousState: { ...current }
  };

  appState.submissions[key] = {
    ...current,
    status: nextStatus,
    score: nextStatus === 'ส่งแล้ว' ? (current.score != null ? current.score : currentAssignment.fullScore) : null,
    updatedAt: new Date().toISOString()
  };

  appState.isDirty = true;
  saveLocalState();
  scheduleAutoSync();
  showToastWithAction(`${nextStatus === 'ส่งแล้ว' ? '✓' : '✕'} ${studentName} (${nextStatus})`, '↩️ เลิกทำ', undoLastGrading);
  patchGradingDOM([studentId]);
}

function toggleStudentStatus(event, studentId) {
  event.stopPropagation();
  toggleStudentStatusById(studentId);
}

function setStudentStatus(studentId, status) {
  const currentAssignments = getFilteredAssignments();
  const currentAssignment = currentAssignments.find(a => a.id === appState.selectedAssignmentId) || currentAssignments[0];
  if (!currentAssignment) return;

  const currentStudents = getFilteredStudents();
  const student = currentStudents.find(s => s.studentId === studentId);
  const studentName = student ? student.fullName : `รหัส ${studentId}`;

  const key = `${currentAssignment.id}_${studentId}`;
  const current = appState.submissions[key] || {};

  lastGradingAction = {
    studentId: studentId,
    studentName: studentName,
    assignmentId: currentAssignment.id,
    previousState: { ...current }
  };

  appState.submissions[key] = {
    ...current,
    status: status,
    score: status === 'ส่งแล้ว' ? (current.score != null ? current.score : currentAssignment.fullScore) : null,
    updatedAt: new Date().toISOString()
  };

  appState.isDirty = true;
  saveLocalState();
  scheduleAutoSync();
  showToastWithAction(`${status === 'ส่งแล้ว' ? '✓' : '✕'} ${studentName} (${status})`, '↩️ เลิกทำ', undoLastGrading);
  patchGradingDOM([studentId]);
}

function applyScore(score) {
  const currentAssignments = getFilteredAssignments();
  const currentAssignment = currentAssignments.find(a => a.id === appState.selectedAssignmentId) || currentAssignments[0];
  if (!currentAssignment || !appState.selectedStudentId) return;

  const currentStudents = getFilteredStudents();
  const student = currentStudents.find(s => s.studentId === appState.selectedStudentId);
  const studentName = student ? student.fullName : `รหัส ${appState.selectedStudentId}`;

  // หาตัวนักเรียนคนถัดไปตาม Filter ปัจจุบันล่วงหน้า ก่อนที่สถานะจะเปลี่ยนจาก 'ค้างส่ง' เป็น 'ส่งแล้ว'
  let nextStudentIdToSelect = null;
  if (appState.autoAdvance) {
    const visibleStudents = currentStudents.filter(st => {
      const k = `${currentAssignment.id}_${st.studentId}`;
      const s = appState.submissions[k] || { status: 'ค้างส่ง' };
      if (appState.filterStatus === 'submitted') return s.status === 'ส่งแล้ว';
      if (appState.filterStatus === 'pending') return s.status === 'ค้างส่ง';
      return true;
    });
    const curIdx = visibleStudents.findIndex(s => s.studentId === appState.selectedStudentId);
    if (curIdx !== -1 && curIdx + 1 < visibleStudents.length) {
      nextStudentIdToSelect = visibleStudents[curIdx + 1].studentId;
    }
  }

  const key = `${currentAssignment.id}_${appState.selectedStudentId}`;
  const prevSub = appState.submissions[key] ? { ...appState.submissions[key] } : { status: 'ค้างส่ง', score: null };

  lastGradingAction = {
    studentId: appState.selectedStudentId,
    studentName: studentName,
    assignmentId: currentAssignment.id,
    previousState: prevSub
  };

  const gradedStudentId = appState.selectedStudentId;
  appState.submissions[key] = {
    ...prevSub,
    status: 'ส่งแล้ว',
    score: Number(score),
    updatedAt: new Date().toISOString()
  };

  if (appState.autoAdvance && nextStudentIdToSelect) {
    appState.selectedStudentId = nextStudentIdToSelect;
  }

  appState.isDirty = true;
  saveLocalState();
  scheduleAutoSync();

  showToastWithAction(`✓ ${studentName} ได้ ${score} คะแนน`, '↩️ เลิกทำ', undoLastGrading);
  patchGradingDOM([gradedStudentId]);
}

function markAllRemainingAsSubmitted() {
  const currentAssignments = getFilteredAssignments();
  const currentAssignment = currentAssignments.find(a => a.id === appState.selectedAssignmentId) || currentAssignments[0];
  if (!currentAssignment) return;

  const previousSnapshot = {};
  let count = 0;
  getFilteredStudents().forEach(st => {
    const key = `${currentAssignment.id}_${st.studentId}`;
    const sub = appState.submissions[key];
    if (!sub || sub.status !== 'ส่งแล้ว') {
      previousSnapshot[key] = sub ? { ...sub } : { status: 'ค้างส่ง', score: null };
      appState.submissions[key] = {
        status: 'ส่งแล้ว',
        score: currentAssignment.fullScore,
        updatedAt: new Date().toISOString()
      };
      count++;
    }
  });

  if (count === 0) {
    showToast('นักเรียนทุกคนในห้องนี้ส่งงานนี้ครบแล้ว');
    return;
  }

  appState.isDirty = true;
  saveLocalState();
  scheduleAutoSync();

  showToastWithAction(
    `⚡ ส่งแล้ว (เต็ม ${currentAssignment.fullScore}) ${count} คน`,
    '↩️ เลิกทำ',
    () => {
      Object.keys(previousSnapshot).forEach(k => {
        appState.submissions[k] = previousSnapshot[k];
      });
      appState.isDirty = true;
      saveLocalState();
      scheduleAutoSync();
      showToast('↩️ ยกเลิกการส่งแล้วเรียบร้อย');
      renderGrading(document.getElementById('app-view-container'));
    }
  );

  renderGrading(document.getElementById('app-view-container'));
}

/**
 * ล้างสถานะส่งงานของภาระงานปัจจุบันทุกคนในห้องนี้กลับเป็น "ค้างส่ง"
 */
function clearAssignmentSubmissions() {
  const currentAssignments = getFilteredAssignments();
  const currentAssignment = currentAssignments.find(a => a.id === appState.selectedAssignmentId) || currentAssignments[0];
  if (!currentAssignment) return;

  const room = appState.activeClassroom;
  const filteredStudents = getFilteredStudents();

  // ตรวจสอบจำนวนนักเรียนที่เคยส่งงานนี้
  const submittedStudents = filteredStudents.filter(st => {
    const sub = appState.submissions[`${currentAssignment.id}_${st.studentId}`];
    return sub && sub.status === 'ส่งแล้ว';
  });

  if (submittedStudents.length === 0) {
    showToast('ℹ️ ยังไม่มีนักเรียนที่ส่งงานนี้ในห้องนี้');
    return;
  }

  showModernConfirm({
    title: 'ยืนยันล้างสถานะส่งงาน?',
    subtitle: `คุณแน่ใจว่าต้องการล้างสถานะส่งงานของ "${currentAssignment.title}" ในห้อง ${room} หรือไม่?\n\n(นักเรียนที่ส่งแล้ว ${submittedStudents.length} คน จากทั้งหมด ${filteredStudents.length} คน จะถูกปรับกลับเป็น "ค้างส่ง")`,
    icon: '🔄',
    iconBg: 'rgba(239, 68, 68, 0.12)',
    iconBorder: 'rgba(239, 68, 68, 0.25)',
    confirmText: '🔄 ยืนยันล้างส่ง',
    confirmClass: 'btn-danger',
    cancelText: 'ยกเลิก',
    onConfirm: () => {
      const previousSnapshot = {};
      let count = 0;
      filteredStudents.forEach(st => {
        const key = `${currentAssignment.id}_${st.studentId}`;
        const sub = appState.submissions[key];
        if (sub && sub.status === 'ส่งแล้ว') {
          previousSnapshot[key] = { ...sub };
          appState.submissions[key] = {
            status: 'ค้างส่ง',
            score: null,
            updatedAt: new Date().toISOString()
          };
          count++;
        }
      });

      appState.isDirty = true;
      saveLocalState();
      scheduleAutoSync();

      showToastWithAction(
        `🔄 ล้างส่งงาน "${currentAssignment.title}" (${count} คน) แล้ว`,
        '↩️ เลิกทำ',
        () => {
          Object.keys(previousSnapshot).forEach(k => {
            appState.submissions[k] = previousSnapshot[k];
          });
          appState.isDirty = true;
          saveLocalState();
          scheduleAutoSync();
          showToast('↩️ ยกเลิกการล้างส่งเรียบร้อย');
          renderGrading(document.getElementById('app-view-container'));
        }
      );

      renderGrading(document.getElementById('app-view-container'));
    }
  });
}

// ----------------- View: Report (A4 Landscape Matrix with Pagination) -----------------
function setReportPage(page) {
  appState.reportPage = page;
  saveLocalState();
  const container = document.getElementById('app-view-container');
  if (container) renderReport(container);
}

function handlePrintReport(all = false) {
  if (all) {
    appState.reportPage = 'all';
    saveLocalState();
    const container = document.getElementById('app-view-container');
    if (container) renderReport(container);
    setTimeout(() => {
      window.print();
    }, 150);
  } else {
    window.print();
  }
}

function renderReport(container) {
  const currentAssignments = getFilteredAssignments();
  const currentStudents = getFilteredStudents();
  const subjectObj = getActiveSubjectObj();

  if (currentAssignments.length === 0) {
    container.innerHTML = `
      <div class="card" style="text-align: center; padding: 2.5rem;">
        <h3>ยังไม่มีรายการงานสำหรับห้อง ${esc(appState.activeClassroom)}</h3>
        <p style="color: var(--text-secondary); margin: 0.75rem 0;">กรุณาเพิ่มงานในเมนู "ภาระงาน" ก่อนพิมพ์รายงาน</p>
        <button class="btn btn-primary" onclick="switchTab('assignments')">+ เพิ่มงานใหม่</button>
      </div>
    `;
    return;
  }

  const preAssignments = currentAssignments.filter(a => getAssignmentPeriod(a) !== 'post');
  const postAssignments = currentAssignments.filter(a => getAssignmentPeriod(a) === 'post');
  let taskSeq = 0;
  const reportColumns = [
    ...preAssignments.map(a => ({ type: 'assignment', period: 'pre', taskNum: ++taskSeq, assignment: a })),
    { type: 'midterm', title: 'สอบกลางภาค', fullScore: 20 },
    ...postAssignments.map(a => ({ type: 'assignment', period: 'post', taskNum: ++taskSeq, assignment: a }))
  ];

  const PAGE_SIZE = 10;
  const totalPages = Math.ceil(reportColumns.length / PAGE_SIZE) || 1;

  // ตรวจสอบค่า appState.reportPage
  let activePage = appState.reportPage;
  if (activePage !== 'all') {
    if (typeof activePage !== 'number' || activePage < 0 || activePage >= totalPages) {
      activePage = 0;
      appState.reportPage = 0;
    }
  }

  const getPageRangeLabel = (cols) => {
    const taskCols = cols.filter(c => c.type === 'assignment');
    const hasMid = cols.some(c => c.type === 'midterm');
    if (taskCols.length > 0) {
      const firstNum = taskCols[0].taskNum;
      const lastNum = taskCols[taskCols.length - 1].taskNum;
      const taskRange = firstNum === lastNum ? `งานที่ ${firstNum}` : `งานที่ ${firstNum}-${lastNum}`;
      return hasMid ? `${taskRange} + กลางภาค` : taskRange;
    }
    return hasMid ? 'สอบกลางภาค' : '';
  };

  // สร้าง tabs เลือกหน้า หากมีคอลัมน์มากกว่า 10 รายการ
  let tabsHtml = '';
  if (totalPages > 1) {
    const tabButtons = [];
    for (let p = 0; p < totalPages; p++) {
      const sliceCols = reportColumns.slice(p * PAGE_SIZE, (p + 1) * PAGE_SIZE);
      const rangeLabel = getPageRangeLabel(sliceCols);
      const isActive = activePage === p;
      tabButtons.push(`
        <button class="report-page-btn ${isActive ? 'active' : ''}" onclick="setReportPage(${p})">
          📄 หน้า ${p + 1} (${rangeLabel})
        </button>
      `);
    }
    const isAllActive = activePage === 'all';
    tabButtons.push(`
      <button class="report-page-btn ${isAllActive ? 'active' : ''}" onclick="setReportPage('all')">
        📑 แสดงทุกหน้า A4 (${totalPages} หน้า)
      </button>
    `);

    tabsHtml = `
      <div class="report-page-tabs">
        <span style="font-size: 0.85rem; font-weight: 600; color: var(--text-secondary); align-self: center; margin-right: 0.25rem;">
          📑 เลือกชุดคอลัมน์ (A4 ละ 10 ช่อง):
        </span>
        ${tabButtons.join('')}
      </div>
    `;
  }

  // กำหนดว่าแผ่นงานไหนบ้างที่จะ render
  const pagesToRender = [];
  if (activePage === 'all') {
    for (let p = 0; p < totalPages; p++) pagesToRender.push(p);
  } else {
    pagesToRender.push(activePage);
  }

  const hasAnyBonus = currentStudents.some(st => getStudentBonusTotal(appState.activeSubject, appState.activeClassroom, st.studentId) > 0);
  const showBonusCol = hasAnyBonus && appState.showBonusInReport !== false;

  const sheetsHtml = pagesToRender.map(pIdx => {
    const startIdx = pIdx * PAGE_SIZE;
    const pageCols = reportColumns.slice(startIdx, startIdx + PAGE_SIZE);
    const pageRangeLabel = getPageRangeLabel(pageCols);

    let maxScorePageSum = 0;
    pageCols.forEach(c => {
      if (c.type === 'midterm') {
        maxScorePageSum += (Number(c.fullScore) || 20);
      } else {
        maxScorePageSum += (Number(c.assignment.fullScore) || 0);
      }
    });
    maxScorePageSum = Math.round((maxScorePageSum + Number.EPSILON) * 10) / 10;

    return `
      <div class="printable-sheet" style="margin-bottom: 2rem;">
        <div class="sheet-header-text">
          <h2>${esc(appState.settings.schoolName)}</h2>
          <p>
            รายวิชา ${esc(subjectObj.name)} (${esc(subjectObj.code)}) &nbsp;|&nbsp; 
            ชั้นมัธยมศึกษาปีที่ ${esc(appState.activeClassroom)} &nbsp;|&nbsp; 
            ภาคเรียนที่ ${esc(appState.settings.term)} ปีการศึกษา ${esc(appState.settings.academicYear)}
          </p>
          <p style="margin-top: 2px;">
            ครูผู้สอน: ${esc(appState.settings.teacherName)}
            ${totalPages > 1 ? `&nbsp;|&nbsp; <strong>แผ่นที่ ${pIdx + 1}/${totalPages} (${pageRangeLabel})</strong>` : ''}
          </p>
        </div>

        <table class="matrix-table">
          <thead>
            <tr>
              <th rowspan="2" style="width: 30px; text-align: center;">เลขที่</th>
              <th rowspan="2" style="width: 50px; text-align: center;">รหัส</th>
              <th rowspan="2" style="width: 145px; text-align: left; padding-left: 5px; padding-right: 4px;">ชื่อ-นามสกุล</th>
              ${pageCols.map(c => {
                if (c.type === 'midterm') {
                  return `
                    <th rowspan="2" class="task-header th-midterm-col" data-tooltip="คะแนนสรุปสอบกลางภาค (เต็ม ${c.fullScore})">
                      <div class="task-period-tag is-mid">กลางภาค</div>
                      <div class="task-title-label">สอบกลางภาค</div>
                      <div class="task-full-label">(เต็ม ${c.fullScore})</div>
                    </th>
                  `;
                }
                const a = c.assignment;
                const isPost = c.period === 'post';
                return `
                  <th rowspan="2" class="task-header ${isPost ? 'th-post-col' : 'th-pre-col'}" data-tooltip="${esc(a.title)} (${isPost ? 'หลังกลางภาค' : 'ก่อนกลางภาค'})">
                    <div class="task-period-tag ${isPost ? 'is-post' : 'is-pre'}">${isPost ? 'หลังกลาง' : 'ก่อนกลาง'}</div>
                    <div class="task-title-label">${esc(a.title)}</div>
                    <div class="task-full-label">(เต็ม ${a.fullScore})</div>
                  </th>
                `;
              }).join('')}
              <th colspan="3" style="text-align: center;">สรุป</th>
              ${showBonusCol ? '<th rowspan="2" class="task-header th-bonus-col" style="width: 42px; text-align: center;" data-tooltip="คะแนนพิเศษหลังกลางภาค (ไม่นับเป็นงานค้าง)">พิเศษ</th>' : ''}
            </tr>
            <tr>
              <th style="width: 28px; text-align: center; font-size: 0.75rem;">ส่ง</th>
              <th style="width: 28px; text-align: center; font-size: 0.75rem;">ค้าง</th>
              <th style="width: 44px; text-align: center; font-size: 0.75rem;">รวม</th>
            </tr>
          </thead>
          <tbody>
            ${currentStudents.length === 0 ? `
              <tr>
                <td colspan="${3 + pageCols.length + 3 + (showBonusCol ? 1 : 0)}" style="text-align: center; padding: 1.5rem; color: var(--text-secondary);">
                  ยังไม่มีรายชื่อนักเรียนในห้อง ${esc(appState.activeClassroom)}
                </td>
              </tr>
            ` : currentStudents.map(st => {
              let submittedSum = 0;
              let pendingSum = 0;
              let scoreSum = 0;
              const gradeRec = getOrCreateGradeRecord(st);

              const taskCols = pageCols.map(c => {
                if (c.type === 'midterm') {
                  const midVal = Math.round(((Number(gradeRec && gradeRec.midScore) || 0) + Number.EPSILON) * 10) / 10;
                  scoreSum += midVal;
                  return `<td class="cell-midterm" style="text-align: center;">${midVal}</td>`;
                }
                const a = c.assignment;
                const key = `${a.id}_${st.studentId}`;
                const sub = appState.submissions[key];
                if (sub && sub.status === 'ส่งแล้ว') {
                  submittedSum++;
                  const sc = sub.score !== null && sub.score !== undefined && sub.score !== '' ? (Number(sub.score) || 0) : 0;
                  scoreSum += sc;
                  return `<td class="cell-score" style="text-align: center;">${sc}</td>`;
                } else {
                  pendingSum++;
                  return `<td class="cell-missing" style="text-align: center;">ค้าง</td>`;
                }
              }).join('');

              const roundedScoreSum = Math.round((scoreSum + Number.EPSILON) * 10) / 10;
              const bonusVal = showBonusCol ? getStudentBonusTotal(appState.activeSubject, appState.activeClassroom, st.studentId) : 0;

              return `
                <tr>
                  <td class="cell-no" style="text-align: center;">${st.no}</td>
                  <td class="cell-id" style="text-align: center;">${esc(st.studentId)}</td>
                  <td class="col-name" style="text-align: left;">${esc(st.fullName)}</td>
                  ${taskCols}
                  <td class="cell-sum-done" style="text-align: center;">${submittedSum}</td>
                  <td class="${pendingSum > 0 ? 'cell-sum-pending' : 'cell-sum-zero'}" style="text-align: center;">${pendingSum}</td>
                  <td class="cell-total" style="text-align: center;">${roundedScoreSum}/${maxScorePageSum}</td>
                  ${showBonusCol ? `<td class="cell-bonus ${bonusVal > 0 ? 'has-bonus' : ''}" style="text-align: center;">${bonusVal > 0 ? `+${bonusVal}` : '-'}</td>` : ''}
                </tr>
              `;
            }).join('')}
          </tbody>
        </table>

        <!-- คำอธิบายชื่องานใต้ตาราง (Assignment Legend) -->
        <div class="report-legend">
          ${pageCols.map(c => {
            if (c.type === 'midterm') {
              return `
                <div class="report-legend-item">
                  <span class="report-legend-label">สอบกลางภาค:</span>
                  <span class="report-legend-title">คะแนนสรุปสอบกลางภาคจากหน้าตัดเกรด <span class="report-legend-score">(เต็ม ${c.fullScore} คะแนน)</span></span>
                </div>
              `;
            }
            const a = c.assignment;
            const periodLabel = c.period === 'post' ? 'หลังกลางภาค' : 'ก่อนกลางภาค';
            return `
              <div class="report-legend-item">
                <span class="report-legend-label">งานที่ ${c.taskNum}:</span>
                <span class="report-legend-title">${esc(a.title)} <span class="report-legend-score">(เต็ม ${a.fullScore} คะแนน • ${periodLabel})</span></span>
              </div>
            `;
          }).join('')}
        </div>

        <div class="sheet-signature-box">
          <div>
            <div class="signature-line"></div>
            <div>ลงชื่อ (${esc(appState.settings.teacherName)})</div>
            <div class="signature-role">ครูประจำวิชา</div>
          </div>
        </div>
      </div>
    `;
  }).join('');

  container.innerHTML = `
    <div class="report-view-container">
      <div class="report-controls">
        <div class="report-header-info">
          <h2 class="report-header-title">
            <span>รายงานสรุปการส่งงาน</span>
            <span style="color: var(--primary); white-space: nowrap;">ห้อง ${esc(appState.activeClassroom)}</span>
          </h2>
          <div class="report-header-sub">
            <div>📚 วิชา ${esc(subjectObj.name)} <span style="color: var(--text-muted);">(${esc(subjectObj.code)})</span></div>
            <div style="color: var(--text-muted); font-size: 0.78rem;">📄 จัดรูปแบบ A4 แนวนอน • พร้อมพิมพ์ส่งฝ่ายวิชาการ (${currentAssignments.length} งาน)</div>
          </div>
        </div>

        <!-- เมนู Export & Print: แถวเดียวยืดหยุ่นบน Desktop และ 2 คอลัมน์บนมือถือ -->
        <div class="report-actions-bar">
          ${hasAnyBonus ? `
            <button class="btn btn-secondary report-btn" onclick="toggleBonusInReport()" data-tooltip="แสดง/ซ่อนคอลัมน์คะแนนพิเศษ">
              ${showBonusCol ? '⭐ ซ่อนพิเศษ' : '⭐ แสดงพิเศษ'}
            </button>
          ` : ''}
          <button class="btn btn-primary report-btn" onclick="triggerManualSync()" data-tooltip="สำรองคะแนนขึ้นชีท">
            💾 บันทึก Sheets
          </button>
          <button class="btn btn-secondary report-btn" onclick="exportToCSV()" data-tooltip="ส่งออก Excel (CSV)">
            📥 ส่งออก Excel (CSV)
          </button>
          <button class="btn btn-secondary report-btn" onclick="exportReportToImage()" data-tooltip="บันทึกรูปภาพ PNG">
            🖼️ ส่งออกเป็นรูปภาพ
          </button>
          <button class="btn btn-secondary report-btn" onclick="handlePrintReport(false)" data-tooltip="พิมพ์หน้าปัจจุบัน">
            🖨️ พิมพ์หน้านี้
          </button>
          <button class="btn btn-primary report-btn" onclick="handlePrintReport(true)" data-tooltip="พิมพ์รายงานทั้งหมด (A4)">
            🖨️ พิมพ์ทุกหน้า (${totalPages} แผ่น A4)
          </button>
        </div>
      </div>

      ${tabsHtml}
      ${sheetsHtml}
    </div>
  `;
}

async function exportReportToImage() {
  const activeSheet = document.querySelector('.printable-sheet:not([style*="display: none"])') || document.querySelector('.printable-sheet');
  if (!activeSheet) {
    showToast('⚠️ ไม่พบตารางรายงานสำหรับบันทึกภาพ');
    return;
  }

  showToast('⏳ กำลังแปลงรายงานเป็นรูปภาพ...');

  try {
    const h2c = await loadHtml2Canvas();

    // เรนเดอร์เป็นภาพ Canvas ความละเอียดสูง 2x พื้นหลังขาวเสมอ
    const canvas = await h2c(activeSheet, {
      scale: 2,
      useCORS: true,
      backgroundColor: '#FFFFFF',
      logging: false,
      windowWidth: 1200
    });

    const imgData = canvas.toDataURL('image/png');
    const link = document.createElement('a');
    const cleanRoom = (appState.activeClassroom || 'room').replace(/\s+/g, '_');
    const dateStr = new Date().toISOString().slice(0, 10);
    link.download = `รายงานการส่งงาน_${cleanRoom}_${dateStr}.png`;
    link.href = imgData;
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);

    showToast('✓ ส่งออกรายงานเป็นรูปภาพสำเร็จ');
  } catch (err) {
    console.error('Export image error:', err);
    showToast('⚠️ ส่งออกรูปภาพไม่สำเร็จ: ' + err.message);
  }
}

function exportToCSV() {
  const currentAssignments = getFilteredAssignments();
  const currentStudents = getFilteredStudents();
  const preAssignments = currentAssignments.filter(a => getAssignmentPeriod(a) !== 'post');
  const postAssignments = currentAssignments.filter(a => getAssignmentPeriod(a) === 'post');
  let csvContent = '\uFEFF';

  let headerRow = ['เลขที่', 'รหัสนักเรียน', 'ชื่อ-นามสกุล', 'ห้องเรียน'];
  preAssignments.forEach(a => {
    headerRow.push(`${a.title} [ก่อนกลางภาค] (เต็ม ${a.fullScore})`);
  });
  headerRow.push('สอบกลางภาค (เต็ม 20)');
  postAssignments.forEach(a => {
    headerRow.push(`${a.title} [หลังกลางภาค] (เต็ม ${a.fullScore})`);
  });
  headerRow.push('ส่งแล้วรวม', 'ค้างส่งรวม', 'คะแนนรวม');
  const hasAnyBonusCsv = currentStudents.some(st => getStudentBonusTotal(appState.activeSubject, appState.activeClassroom, st.studentId) > 0);
  if (hasAnyBonusCsv) headerRow.push('คะแนนพิเศษ (หลังกลางภาค)');
  csvContent += headerRow.map(h => `"${sanitizeCsvCell(h).replace(/"/g, '""')}"`).join(',') + '\r\n';

  currentStudents.forEach(st => {
    let row = [st.no, st.studentId, st.fullName, st.classroom];
    let submittedSum = 0;
    let pendingSum = 0;
    let scoreSum = 0;
    const gradeRec = getOrCreateGradeRecord(st);
    const midVal = Math.round(((Number(gradeRec && gradeRec.midScore) || 0) + Number.EPSILON) * 10) / 10;

    const pushAssignmentCell = (a) => {
      const key = `${a.id}_${st.studentId}`;
      const sub = appState.submissions[key];
      if (sub && sub.status === 'ส่งแล้ว') {
        submittedSum++;
        const sc = sub.score !== null && sub.score !== undefined && sub.score !== '' ? (Number(sub.score) || 0) : 0;
        scoreSum += sc;
        row.push(sc);
      } else {
        pendingSum++;
        row.push('ค้าง');
      }
    };

    preAssignments.forEach(pushAssignmentCell);
    scoreSum += midVal;
    row.push(midVal);
    postAssignments.forEach(pushAssignmentCell);

    const roundedScoreSum = Math.round((scoreSum + Number.EPSILON) * 10) / 10;
    row.push(submittedSum, pendingSum, roundedScoreSum);
    if (hasAnyBonusCsv) {
      row.push(getStudentBonusTotal(appState.activeSubject, appState.activeClassroom, st.studentId));
    }
    csvContent += row.map(cell => `"${sanitizeCsvCell(cell).replace(/"/g, '""')}"`).join(',') + '\r\n';
  });

  const blob = new Blob([csvContent], { type: 'text/csv;charset=utf-8;' });
  const url = URL.createObjectURL(blob);
  const link = document.createElement('a');
  const safeClass = appState.activeClassroom.replace(/\//g, '-');
  link.setAttribute('href', url);
  link.setAttribute('download', `สรุปส่งงาน_${safeClass}_${appState.activeSubject}.csv`);
  document.body.appendChild(link);
  link.click();
  document.body.removeChild(link);
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

// ----------------- View: Student Roster (จัดการรายชื่อ) -----------------
function renderStudents(container) {
  const currentStudents = getFilteredStudents();
  const currentRooms = getClassroomsForSubject(appState.activeSubject);
  const totalAllClasses = appState.students.length;
  const subjectStudentsCount = appState.students.filter(s => currentRooms.includes(s.classroom)).length;

  const classPillsHtml = currentRooms.map(c => {
    const count = appState.students.filter(s => s.classroom === c).length;
    return `
      <button class="class-pill ${c === appState.activeClassroom ? 'active' : ''}" onclick="changeActiveClassroom('${escJsStr(c)}')">
        ${esc(c)} <span class="badge">${count} คน</span>
      </button>
    `;
  }).join('');

  container.innerHTML = `
    <!-- แถบสลับห้อง -->
    <div style="display: flex; align-items: center; justify-content: space-between; flex-wrap: wrap; gap: 0.5rem; margin-bottom: 0.75rem;">
      <div class="classroom-pill-strip" style="margin-bottom: 0; width: 100%;">
        <span style="font-size: 0.82rem; font-weight: 600; color: var(--text-secondary); white-space: nowrap; margin-right: 0.25rem;">
          🏫 ห้องเรียนวิชานี้:
        </span>
        ${classPillsHtml}
      </div>
    </div>

    <div class="card">
      <div class="card-header" style="align-items: center; flex-wrap: wrap; gap: 0.75rem; border-bottom: 1px solid var(--border-light); padding-bottom: 0.75rem; margin-bottom: 0.75rem;">
        <div style="width: 100%;">
          <div class="roster-title-bar">
            <h2 class="roster-main-title">
              <span>👥</span>
              <span class="roster-title-text">รายชื่อ ห้อง ${esc(appState.activeClassroom)}</span>
            </h2>
            <span class="roster-count-badge">
              ${currentStudents.length} คน
            </span>
          </div>
          <p style="font-size: 0.78rem; color: var(--text-secondary); margin-top: 0.2rem;">
            วิชานี้: <strong>${currentRooms.length} ห้องเรียน</strong> (${subjectStudentsCount} คน) • ทั้งหมดในระบบ: ${appState.settings.classrooms.length} ห้อง (${totalAllClasses} คน)
          </p>
        </div>
        <div class="student-header-actions">
          <button class="btn btn-primary btn-sm" onclick="openInsertStudentModal('${escJsStr(appState.activeClassroom)}')">
            ➕ แทรกนักเรียน
          </button>
          <button class="btn btn-secondary btn-sm" onclick="openImportModal('${escJsStr(appState.activeClassroom)}')">
            📥 นำเข้า Excel
          </button>
          <button class="btn btn-secondary btn-sm" onclick="reindexClassroomStudents('${escJsStr(appState.activeClassroom)}')" data-tooltip="จัดเรียงเลขที่ใหม่ 1, 2, 3...">
            🔢 เรียงเลขที่ใหม่
          </button>
          <button class="btn btn-secondary btn-sm" onclick="exportClassroomTemplate('${escJsStr(appState.activeClassroom)}')">
            📄 แม่แบบ Excel
          </button>
        </div>
      </div>

      <div style="max-height: 540px; overflow-y: auto; border: 1px solid var(--border-light); border-radius: var(--radius-md);">
        <table class="roster-table" style="width: 100%; border-collapse: collapse; font-size: 0.9rem;">
          <thead>
            <tr style="border-bottom: 2px solid var(--border-light); text-align: left; background: var(--bg-subtle); position: sticky; top: 0; z-index: 10;">
              <th style="padding: 0.65rem 0.5rem; width: 48px; text-align: center;">เลขที่</th>
              <th class="col-roster-id" style="padding: 0.65rem 0.75rem; width: 100px;">รหัสนักเรียน</th>
              <th style="padding: 0.65rem 0.75rem;">ชื่อ - นามสกุล</th>
              <th class="col-roster-actions" style="padding: 0.65rem 0.75rem; text-align: right; width: 180px; white-space: nowrap;">จัดการ</th>
            </tr>
          </thead>
          <tbody>
            ${currentStudents.length > 0 ? currentStudents.map(st => `
              <tr class="roster-row" style="border-bottom: 1px solid var(--border-light);">
                <td style="padding: 0.55rem 0.5rem; text-align: center; font-weight: 600; color: var(--primary);">${st.no}</td>
                <td class="col-roster-id" style="padding: 0.55rem 0.75rem; color: var(--text-secondary); font-family: monospace; font-size: 0.88rem;">${esc(st.studentId)}</td>
                <td style="padding: 0.55rem 0.75rem; font-weight: 500; color: var(--text-main); white-space: nowrap;">
                  <span class="roster-name-text">${esc(st.fullName)}</span>
                  <span class="roster-id-sub mobile-only-inline">${esc(st.studentId)}</span>
                </td>
                <td class="col-roster-actions" style="padding: 0.55rem 0.75rem; text-align: right; white-space: nowrap;">
                  <div class="roster-actions">
                    <button class="btn btn-sm btn-secondary roster-act-btn" onclick="openInsertStudentModal('${escJsStr(st.classroom)}', ${st.no + 1})" data-tooltip="แทรกนักเรียนต่อจากคนนี้">
                      ➕ <span class="desktop-only-inline">แทรกต่อ</span>
                    </button>
                    <button class="btn btn-sm btn-secondary roster-act-btn" onclick="openEditStudentModal('${escJsStr(st.studentId)}')">
                      ✏️ <span class="desktop-only-inline">แก้ไข</span>
                    </button>
                    <button class="btn btn-sm btn-danger-soft roster-act-btn" onclick="deleteStudent('${escJsStr(st.studentId)}')">
                      🗑️
                    </button>
                  </div>
                </td>
              </tr>
            `).join('') : `
              <tr>
                <td colspan="4" style="padding: 3rem 1rem; text-align: center; color: var(--text-secondary);">
                  <div style="font-size: 2rem; margin-bottom: 0.5rem;">📂</div>
                  <div style="font-weight: 600; font-size: 1rem; margin-bottom: 0.25rem;">ยังไม่มีรายชื่อนักเรียนในห้อง ${esc(appState.activeClassroom)}</div>
                  <p style="font-size: 0.85rem; color: var(--text-muted); margin-bottom: 1.25rem;">คุณครูสามารถเพิ่มนักเรียนทีละคน หรือวางข้อมูลจาก Excel ได้ทันที</p>
                  <button class="btn btn-primary btn-sm" onclick="openInsertStudentModal('${escJsStr(appState.activeClassroom)}', 1)">
                    ➕ เพิ่มนักเรียนคนแรก (เลขที่ 1)
                  </button>
                  &nbsp;
                  <button class="btn btn-secondary btn-sm" onclick="openImportModal('${escJsStr(appState.activeClassroom)}')">
                    📥 วางจาก Excel
                  </button>
                </td>
              </tr>
            `}
          </tbody>
        </table>
      </div>
    </div>
  `;
}

function deleteStudent(studentId) {
  const st = appState.students.find(s => s.studentId === studentId);
  if (!st) return;

  showModernConfirm({
    title: 'ยืนยันลบนักเรียน?',
    subtitle: `คุณแน่ใจว่าต้องการลบ "เลขที่ ${st.no} ${st.fullName}" หรือไม่?\n\nข้อมูลการส่งงานของนักเรียนคนนี้จะถูกลบออกด้วย และเลขที่ของนักเรียนคนถัดไปจะถูกจัดเรียงชิดขึ้นมาแทนที่โดยอัตโนมัติ`,
    icon: '🗑️',
    iconBg: 'rgba(239, 68, 68, 0.12)',
    iconBorder: 'rgba(239, 68, 68, 0.25)',
    confirmText: '🗑️ ลบนักเรียน',
    confirmClass: 'btn-danger',
    cancelText: 'ยกเลิก',
    onConfirm: () => {
      const className = st.classroom;
      appState.students = appState.students.filter(s => s.studentId !== studentId);

      // ลบข้อมูล Submissions ของนักเรียนคนนี้เพื่อไม่ให้มีข้อมูลกำพร้า
      Object.keys(appState.submissions).forEach(k => {
        if (k.endsWith(`_${studentId}`)) delete appState.submissions[k];
      });

      // จัดเรียงเลขที่ของนักเรียนคนถัดไปให้ชิดขึ้นมาแทนที่โดยอัตโนมัติ
      const classStudents = appState.students.filter(s => s.classroom === className);
      classStudents.sort((a, b) => a.no - b.no);
      classStudents.forEach((s, idx) => { s.no = idx + 1; });

      appState.isDirty = true;
      saveLocalState();
      scheduleAutoSync('full');
      showToast(`ลบนักเรียน ${st.fullName} เรียบร้อยแล้ว`);
      renderStudents(document.getElementById('app-view-container'));
    }
  });
}

// ----------------- Modal: แทรกนักเรียนในห้อง & แต่ละเลขที่ -----------------
function openInsertStudentModal(defaultClass, defaultNo) {
  const availableRooms = getClassroomsForSubject(appState.activeSubject);
  const targetClass = defaultClass || appState.activeClassroom;
  const classStudents = appState.students.filter(s => s.classroom === targetClass);
  const nextNo = defaultNo !== undefined ? defaultNo : (classStudents.length > 0 ? Math.max(...classStudents.map(s => s.no)) + 1 : 1);
  const suggestedId = String(40000 + (classStudents.length + 1));

  const modalHtml = `
    <div class="modal-overlay" id="insert-student-modal">
      <div class="modal-content" style="max-width: 500px;">
        <div class="modal-header">
          <h3 style="font-size: 1.1rem; font-weight: 600;">➕ แทรกนักเรียนในห้องเรียน</h3>
          <button style="border: none; background: transparent; font-size: 1.25rem; cursor: pointer;" onclick="closeModal('insert-student-modal')">✕</button>
        </div>

        <div class="modal-body">
          <div style="display: grid; grid-template-columns: 1fr 1fr; gap: 0.75rem; margin-bottom: 0.75rem;">
            <div>
              <label class="form-label">ห้องเรียน:</label>
              <select id="insert-st-class" class="form-input">
                ${availableRooms.map(c => `
                  <option value="${esc(c)}" ${c === targetClass ? 'selected' : ''}>${esc(c)}</option>
                `).join('')}
              </select>
            </div>
            <div>
              <label class="form-label">แทรกที่เลขที่:</label>
              <input type="number" id="insert-st-no" class="form-input" value="${nextNo}" min="1" />
            </div>
          </div>

          <div class="form-group">
            <label class="form-label">รหัสประจำตัวนักเรียน:</label>
            <input type="text" id="insert-st-id" class="form-input" value="${esc(suggestedId)}" placeholder="เช่น 41025" />
          </div>

          <div class="form-group">
            <label class="form-label">ชื่อ - นามสกุล (พร้อมคำนำหน้า):</label>
            <input type="text" id="insert-st-name" class="form-input" placeholder="เช่น ด.ช. ศักดิ์สิทธิ์ ยิ่งเจริญ" autofocus />
          </div>

          <div style="background: var(--bg-subtle); padding: 0.75rem; border-radius: var(--radius-sm); border: 1px solid var(--border-light); margin-top: 0.5rem;">
            <label style="display: flex; align-items: flex-start; gap: 0.5rem; cursor: pointer; font-size: 0.85rem; line-height: 1.3;">
              <input type="checkbox" id="insert-st-autoshift" checked style="margin-top: 3px;" />
              <div>
                <strong>เลื่อนเลขที่คนถัดไป +1 อัตโนมัติ (Auto-Shift)</strong>
                <div style="font-size: 0.75rem; color: var(--text-secondary); margin-top: 2px;">
                  หากแทรกคั่นกลาง เช่น แทรกที่เลขที่ ${nextNo} คนเดิมที่เลขที่ ${nextNo} ขึ้นไป จะขยับเลื่อนเป็น ${nextNo + 1}, ${nextNo + 2}... ให้อัตโนมัติ
                </div>
              </div>
            </label>
          </div>
        </div>

        <div class="modal-footer">
          <button class="btn btn-secondary" onclick="closeModal('insert-student-modal')">ยกเลิก</button>
          <button class="btn btn-primary" onclick="executeInsertStudent()">✓ บันทึกการแทรก</button>
        </div>
      </div>
    </div>
  `;

  closeModal('insert-student-modal');
  document.body.insertAdjacentHTML('beforeend', modalHtml);
  setTimeout(() => {
    const input = document.getElementById('insert-st-name');
    if (input) input.focus();
  }, 100);
}

function executeInsertStudent() {
  const targetClass = document.getElementById('insert-st-class').value;
  const insertNo = parseInt(document.getElementById('insert-st-no').value) || 1;
  const studentId = document.getElementById('insert-st-id').value.trim();
  const fullName = document.getElementById('insert-st-name').value.trim();
  const autoShift = document.getElementById('insert-st-autoshift').checked;

  if (!fullName) {
    showToast('⚠️ กรุณากรอกชื่อ-นามสกุลนักเรียน');
    return;
  }

  // เลื่อนเลขที่คนถัดไป +1 ถ้าเลือก Auto-Shift
  if (autoShift) {
    appState.students.forEach(s => {
      if (s.classroom === targetClass && s.no >= insertNo) {
        s.no += 1;
      }
    });
  }

  // เพิ่มนักเรียนใหม่
  appState.students.push({
    no: insertNo,
    studentId: studentId || String(40000 + insertNo),
    fullName: fullName,
    classroom: targetClass,
    status: 'ปกติ'
  });

  // จัดเรียง
  appState.students.sort((a, b) => {
    if (a.classroom !== b.classroom) return a.classroom.localeCompare(b.classroom, 'th');
    return a.no - b.no;
  });

  appState.activeClassroom = targetClass;
  appState.isDirty = true;
  saveLocalState();
  scheduleAutoSync('full');
  closeModal('insert-student-modal');
  showToast(`แทรก "${fullName}" ที่เลขที่ ${insertNo} (ห้อง ${targetClass}) เรียบร้อย`);
  renderApp();
}

// ----------------- Modal: แก้ไขข้อมูลนักเรียน -----------------
function openEditStudentModal(studentId) {
  const st = appState.students.find(s => s.studentId === studentId);
  if (!st) return;

  const availableRooms = [...getClassroomsForSubject(appState.activeSubject)];
  if (st.classroom && !availableRooms.includes(st.classroom)) {
    availableRooms.push(st.classroom);
  }

  const modalHtml = `
    <div class="modal-overlay" id="edit-student-modal">
      <div class="modal-content" style="max-width: 480px;">
        <div class="modal-header">
          <h3 style="font-size: 1.1rem; font-weight: 600;">✏️ แก้ไขข้อมูลนักเรียน</h3>
          <button style="border: none; background: transparent; font-size: 1.25rem; cursor: pointer;" onclick="closeModal('edit-student-modal')">✕</button>
        </div>

        <div class="modal-body">
          <div style="display: grid; grid-template-columns: 1fr 1fr; gap: 0.75rem; margin-bottom: 0.75rem;">
            <div>
              <label class="form-label">เลขที่:</label>
              <input type="number" id="edit-st-no" class="form-input" value="${st.no}" min="1" />
            </div>
            <div>
              <label class="form-label">ห้องเรียน:</label>
              <select id="edit-st-class" class="form-input">
                ${availableRooms.map(c => `
                  <option value="${esc(c)}" ${c === st.classroom ? 'selected' : ''}>${esc(c)}</option>
                `).join('')}
              </select>
            </div>
          </div>

          <div class="form-group">
            <label class="form-label">รหัสประจำตัว:</label>
            <input type="text" id="edit-st-id" class="form-input" value="${esc(st.studentId)}" />
          </div>

          <div class="form-group">
            <label class="form-label">ชื่อ - นามสกุล:</label>
            <input type="text" id="edit-st-name" class="form-input" value="${esc(st.fullName)}" />
          </div>
        </div>

        <div class="modal-footer">
          <button class="btn btn-secondary" onclick="closeModal('edit-student-modal')">ยกเลิก</button>
          <button class="btn btn-primary" onclick="executeEditStudent('${escJsStr(studentId)}')">✓ บันทึกการแก้ไข</button>
        </div>
      </div>
    </div>
  `;

  closeModal('edit-student-modal');
  document.body.insertAdjacentHTML('beforeend', modalHtml);
}

function executeEditStudent(originalStudentId) {
  const st = appState.students.find(s => s.studentId === originalStudentId);
  if (!st) return;

  const oldStudentId = String(st.studentId);
  const oldClassroom = st.classroom;

  st.no = parseInt(document.getElementById('edit-st-no').value) || st.no;
  st.classroom = document.getElementById('edit-st-class').value;
  st.studentId = document.getElementById('edit-st-id').value.trim() || st.studentId;
  st.fullName = document.getElementById('edit-st-name').value.trim() || st.fullName;

  const newStudentId = String(st.studentId);
  const newClassroom = st.classroom;

  // ย้ายคีย์ข้อมูลส่งงาน (submissions) เมื่อรหัสนักเรียนเปลี่ยน
  if (newStudentId !== oldStudentId && appState.submissions) {
    const nextSubmissions = {};
    Object.keys(appState.submissions).forEach(key => {
      const sub = appState.submissions[key];
      const lastIdx = key.lastIndexOf('_');
      const keyAssignId = (sub && sub.assignmentId) || (lastIdx > 0 ? key.slice(0, lastIdx) : '');
      const keyStudentId = (sub && sub.studentId) || (lastIdx > 0 ? key.slice(lastIdx + 1) : '');
      if (String(keyStudentId) === oldStudentId && keyAssignId) {
        nextSubmissions[`${keyAssignId}_${newStudentId}`] = {
          ...sub,
          assignmentId: keyAssignId,
          studentId: newStudentId
        };
      } else {
        nextSubmissions[key] = sub;
      }
    });
    appState.submissions = nextSubmissions;
    if (String(appState.selectedStudentId) === oldStudentId) {
      appState.selectedStudentId = newStudentId;
    }
  }

  // ย้ายคีย์ทะเบียนคะแนน (gradebook) เมื่อรหัสนักเรียนหรือห้องเรียนเปลี่ยน
  if ((newStudentId !== oldStudentId || newClassroom !== oldClassroom) && appState.gradebook) {
    const nextGradebook = {};
    Object.keys(appState.gradebook).forEach(key => {
      const rec = appState.gradebook[key];
      if (rec && String(rec.studentId) === oldStudentId && rec.classroom === oldClassroom) {
        const updatedRec = {
          ...rec,
          studentId: newStudentId,
          classroom: newClassroom,
          no: st.no,
          fullName: st.fullName
        };
        const newKey = `${updatedRec.subject || ''}_${newClassroom}_${newStudentId}`;
        nextGradebook[newKey] = updatedRec;
      } else {
        nextGradebook[key] = rec;
      }
    });
    appState.gradebook = nextGradebook;
  }

  // เรียงลำดับใหม่
  appState.students.sort((a, b) => {
    if (a.classroom !== b.classroom) return a.classroom.localeCompare(b.classroom, 'th');
    return a.no - b.no;
  });

  appState.isDirty = true;
  saveLocalState();
  scheduleAutoSync('full');
  closeModal('edit-student-modal');
  showToast('บันทึกข้อมูลเรียบร้อย');
  renderApp();
}

// ----------------- ฟังก์ชันจัดเรียงเลขที่ใหม่ 1 ถึง N -----------------
function reindexClassroomStudents(className) {
  const classStudents = appState.students.filter(s => s.classroom === className);
  if (classStudents.length === 0) {
    showToast('⚠️ ไม่พบข้อมูลนักเรียนในห้องนี้');
    return;
  }

  showModernConfirm({
    title: 'จัดเรียงเลขที่ใหม่?',
    subtitle: `คุณต้องการจัดเรียงเลขที่นักเรียนห้อง ${className} ใหม่ทั้งหมด (${classStudents.length} คน) ให้เป็นเลขที่ 1 ถึง ${classStudents.length} ตามลำดับหรือไม่?`,
    icon: '🔢',
    iconBg: 'rgba(59, 130, 246, 0.12)',
    iconBorder: 'rgba(59, 130, 246, 0.25)',
    confirmText: '🔢 จัดเรียงเลขที่',
    confirmClass: 'btn-primary',
    cancelText: 'ยกเลิก',
    onConfirm: () => {
      classStudents.sort((a, b) => a.no - b.no);
      classStudents.forEach((s, idx) => {
        s.no = idx + 1;
      });

      appState.isDirty = true;
      saveLocalState();
      scheduleAutoSync('full');
      showToast(`จัดเรียงเลขที่ห้อง ${className} ใหม่ (1-${classStudents.length}) เรียบร้อย`);
      renderStudents(document.getElementById('app-view-container'));
    }
  });
}

// ----------------- Modern Modal Dialog System (ทดแทน prompt() และ alert() พื้นฐาน) -----------------
function showModernPrompt({ title, subtitle = '', defaultValue = '', placeholder = '', confirmText = 'ตกลง', cancelText = 'ยกเลิก', onConfirm }) {
  const modalId = 'modern-prompt-modal';
  closeModal(modalId);
  const html = `
    <div class="modal-overlay" id="${modalId}" style="z-index: 10500; display: flex; align-items: center; justify-content: center; padding: 1rem;">
      <div class="modal-content prompt-modal-card" style="max-width: 420px; width: 100%; border-radius: var(--radius-lg); padding: 1.35rem 1.45rem; text-align: left; box-shadow: var(--shadow-lg);">
        <div style="display: flex; align-items: flex-start; justify-content: space-between; gap: 0.5rem; margin-bottom: 0.85rem;">
          <div style="display: flex; align-items: center; gap: 0.65rem;">
            <div style="width: 40px; height: 40px; border-radius: 50%; background: var(--primary-subtle); display: flex; align-items: center; justify-content: center; font-size: 1.25rem; flex-shrink: 0; border: 1px solid var(--primary-border);">
              ✏️
            </div>
            <div>
              <h3 style="font-size: 1.05rem; font-weight: 700; margin: 0; color: var(--text-main); line-height: 1.3;">${esc(title)}</h3>
              ${subtitle ? `<p style="font-size: 0.82rem; color: var(--text-secondary); margin: 0.15rem 0 0 0;">${esc(subtitle)}</p>` : ''}
            </div>
          </div>
          <button type="button" style="border: none; background: transparent; font-size: 1.2rem; cursor: pointer; color: var(--text-muted); padding: 0.2rem;" onclick="closeModal('${modalId}')">✕</button>
        </div>

        <div style="margin: 1.1rem 0 1.25rem 0;">
          <input type="text" id="modern-prompt-input" class="form-input" value="${esc(defaultValue)}" placeholder="${esc(placeholder)}" style="font-size: 0.95rem; padding: 0.65rem 0.85rem; width: 100%; box-sizing: border-box;" />
        </div>

        <div style="display: flex; justify-content: flex-end; gap: 0.5rem;">
          <button type="button" class="btn btn-secondary" onclick="closeModal('${modalId}')" style="min-width: 80px;">${esc(cancelText)}</button>
          <button type="button" class="btn btn-primary" id="modern-prompt-confirm-btn" style="min-width: 90px;">${esc(confirmText)}</button>
        </div>
      </div>
    </div>
  `;
  document.body.insertAdjacentHTML('beforeend', html);
  const input = document.getElementById('modern-prompt-input');
  if (input) {
    setTimeout(() => {
      input.focus();
      input.select();
    }, 50);
    input.addEventListener('keydown', (e) => {
      if (e.key === 'Enter') {
        e.preventDefault();
        document.getElementById('modern-prompt-confirm-btn')?.click();
      } else if (e.key === 'Escape') {
        closeModal(modalId);
      }
    });
  }
  document.getElementById('modern-prompt-confirm-btn')?.addEventListener('click', () => {
    const val = input ? input.value : '';
    closeModal(modalId);
    if (typeof onConfirm === 'function') onConfirm(val);
  });
}

function showModernConfirm({
  title = 'ยืนยันการดำเนินการ',
  subtitle = '',
  icon = '⚠️',
  iconBg = 'rgba(239, 68, 68, 0.12)',
  iconBorder = 'rgba(239, 68, 68, 0.25)',
  confirmText = 'ยืนยัน',
  confirmClass = 'btn-danger',
  cancelText = 'ยกเลิก',
  onConfirm = null,
  onCancel = null
}) {
  const modalId = 'modern-confirm-modal';
  closeModal(modalId);
  const html = `
    <div class="modal-overlay" id="${modalId}" style="z-index: 10600; display: flex; align-items: center; justify-content: center; padding: 1rem;">
      <div class="modal-content prompt-modal-card" style="max-width: 440px; width: 100%; border-radius: var(--radius-lg); padding: 1.35rem 1.45rem; text-align: left; box-shadow: var(--shadow-lg);">
        <div style="display: flex; align-items: flex-start; justify-content: space-between; gap: 0.5rem; margin-bottom: 0.85rem;">
          <div style="display: flex; align-items: center; gap: 0.75rem;">
            <div style="width: 42px; height: 42px; border-radius: 50%; background: ${iconBg}; display: flex; align-items: center; justify-content: center; font-size: 1.3rem; flex-shrink: 0; border: 1px solid ${iconBorder};">
              ${icon}
            </div>
            <div>
              <h3 style="font-size: 1.05rem; font-weight: 700; margin: 0; color: var(--text-main); line-height: 1.3;">${esc(title)}</h3>
            </div>
          </div>
          <button type="button" style="border: none; background: transparent; font-size: 1.25rem; cursor: pointer; color: var(--text-muted); padding: 0.2rem; line-height: 1;" onclick="closeModal('${modalId}')">✕</button>
        </div>

        ${subtitle ? `
          <div style="margin: 0.85rem 0 1.25rem 0; font-size: 0.88rem; color: var(--text-secondary); line-height: 1.55; background: var(--bg-subtle, #f8fafc); padding: 0.85rem 1rem; border-radius: var(--radius-md); border-left: 3px solid ${confirmClass.includes('danger') ? 'var(--danger, #ef4444)' : 'var(--primary, #3b82f6)'};">
            ${esc(subtitle).replace(/\n/g, '<br>')}
          </div>
        ` : ''}

        <div style="display: flex; justify-content: flex-end; gap: 0.5rem; margin-top: 1rem;">
          <button type="button" class="btn btn-secondary" id="modern-confirm-cancel-btn" style="min-width: 80px;">${esc(cancelText)}</button>
          <button type="button" class="btn ${confirmClass}" id="modern-confirm-ok-btn" style="min-width: 95px; font-weight: 600;">${esc(confirmText)}</button>
        </div>
      </div>
    </div>
  `;
  document.body.insertAdjacentHTML('beforeend', html);

  const okBtn = document.getElementById('modern-confirm-ok-btn');
  const cancelBtn = document.getElementById('modern-confirm-cancel-btn');

  const handleOk = () => {
    window.removeEventListener('keydown', handleKey);
    closeModal(modalId);
    if (typeof onConfirm === 'function') onConfirm();
  };
  const handleCancel = () => {
    window.removeEventListener('keydown', handleKey);
    closeModal(modalId);
    if (typeof onCancel === 'function') onCancel();
  };

  okBtn?.addEventListener('click', handleOk);
  cancelBtn?.addEventListener('click', handleCancel);

  const handleKey = (e) => {
    if (e.key === 'Escape') {
      window.removeEventListener('keydown', handleKey);
      handleCancel();
    }
  };
  window.addEventListener('keydown', handleKey);
  const modalEl = document.getElementById(modalId);
  if (modalEl) modalEl._cleanupKeydown = handleKey;

  setTimeout(() => okBtn?.focus(), 50);
}

function showModernAlert({
  title = 'แจ้งเตือนระบบ',
  subtitle = '',
  message = '',
  icon = '🔔',
  iconBg = 'rgba(59, 130, 246, 0.12)',
  iconBorder = 'rgba(59, 130, 246, 0.25)',
  buttonText = 'เข้าใจแล้ว',
  buttonClass = 'btn-primary',
  onClose = null
}) {
  const modalId = 'modern-alert-modal';
  closeModal(modalId);
  const text = message || subtitle || '';
  const html = `
    <div class="modal-overlay" id="${modalId}" style="z-index: 10700; display: flex; align-items: center; justify-content: center; padding: 1rem;">
      <div class="modal-content prompt-modal-card" style="max-width: 430px; width: 100%; border-radius: var(--radius-lg); padding: 1.35rem 1.45rem; text-align: left; box-shadow: var(--shadow-lg);">
        <div style="display: flex; align-items: flex-start; justify-content: space-between; gap: 0.5rem; margin-bottom: 0.85rem;">
          <div style="display: flex; align-items: center; gap: 0.75rem;">
            <div style="width: 42px; height: 42px; border-radius: 50%; background: ${iconBg}; display: flex; align-items: center; justify-content: center; font-size: 1.3rem; flex-shrink: 0; border: 1px solid ${iconBorder};">
              ${icon}
            </div>
            <div>
              <h3 style="font-size: 1.05rem; font-weight: 700; margin: 0; color: var(--text-main); line-height: 1.3;">${esc(title)}</h3>
            </div>
          </div>
          <button type="button" style="border: none; background: transparent; font-size: 1.25rem; cursor: pointer; color: var(--text-muted); padding: 0.2rem; line-height: 1;" onclick="closeModal('${modalId}')">✕</button>
        </div>

        ${text ? `
          <div style="margin: 0.85rem 0 1.25rem 0; font-size: 0.88rem; color: var(--text-secondary); line-height: 1.55; background: var(--bg-subtle, #f8fafc); padding: 0.85rem 1rem; border-radius: var(--radius-md); border-left: 3px solid ${buttonClass.includes('danger') ? 'var(--danger, #ef4444)' : 'var(--primary, #3b82f6)'};">
            ${esc(text).replace(/\n/g, '<br>')}
          </div>
        ` : ''}

        <div style="display: flex; justify-content: flex-end; gap: 0.5rem; margin-top: 1rem;">
          <button type="button" class="btn ${buttonClass}" id="modern-alert-ok-btn" style="min-width: 95px; font-weight: 600;">${esc(buttonText)}</button>
        </div>
      </div>
    </div>
  `;
  document.body.insertAdjacentHTML('beforeend', html);

  const okBtn = document.getElementById('modern-alert-ok-btn');
  const handleClose = () => {
    window.removeEventListener('keydown', handleKey);
    closeModal(modalId);
    if (typeof onClose === 'function') onClose();
  };
  okBtn?.addEventListener('click', handleClose);

  const handleKey = (e) => {
    if (e.key === 'Escape' || e.key === 'Enter') {
      window.removeEventListener('keydown', handleKey);
      handleClose();
    }
  };
  window.addEventListener('keydown', handleKey);
  const alertEl = document.getElementById(modalId);
  if (alertEl) alertEl._cleanupKeydown = handleKey;

  setTimeout(() => okBtn?.focus(), 50);
}

// Global override: ป้องกันกล่องข้อความดั้งเดิมของเบราว์เซอร์ไม่ให้แสดงผลในทุกกรณี
window.alert = function(msg) {
  showModernAlert({
    title: 'แจ้งเตือนระบบ',
    message: String(msg || ''),
    icon: '🔔'
  });
};

// ----------------- Modal: จัดการห้องเรียน (เพิ่ม / ลบ / เปลี่ยนชื่อ) -----------------
function openAddClassroomModal() {
  showModernPrompt({
    title: 'เพิ่มห้องเรียนใหม่',
    subtitle: 'ระบุชื่อห้องเรียน เช่น ม.4/12 หรือ ม.6/1',
    defaultValue: '',
    placeholder: 'เช่น ม.4/12',
    confirmText: '+ เพิ่มห้องเรียน',
    onConfirm: (name) => {
      if (!name || !name.trim()) return;
      const trimmed = name.trim();
      if (appState.settings.classrooms.includes(trimmed)) {
        showToast('⚠️ มีห้องเรียนนี้อยู่ในระบบแล้ว');
        return;
      }
      appState.settings.classrooms.push(trimmed);
      const curSub = (appState.settings.subjects || []).find(s => s.code === appState.activeSubject);
      if (curSub && Array.isArray(curSub.classrooms)) {
        if (!curSub.classrooms.includes(trimmed)) {
          curSub.classrooms.push(trimmed);
        }
      }
      appState.activeClassroom = trimmed;
      appState.isDirty = true;
      saveLocalState();
      scheduleAutoSync('full');
      renderHeaderControls();
      showToast(`เพิ่มห้อง ${trimmed} เรียบร้อยแล้ว`);
      renderApp();
    }
  });
}

// ----------------- Natural Classroom Sorting (เรียง ม.1 -> ม.6 และห้อง 1 -> 13 เป็นธรรมชาติ) -----------------
function compareClassroomNames(a, b) {
  const rx = /^([^\d]+)(\d+)(?:[\/\-\s](\d+))?$/;
  const pA = String(a).match(rx);
  const pB = String(b).match(rx);
  if (pA && pB) {
    const prefixComp = pA[1].localeCompare(pB[1], 'th');
    if (prefixComp !== 0) return prefixComp;
    const lvlA = parseInt(pA[2], 10);
    const lvlB = parseInt(pB[2], 10);
    if (lvlA !== lvlB) return lvlA - lvlB;
    const roomA = pA[3] ? parseInt(pA[3], 10) : 0;
    const roomB = pB[3] ? parseInt(pB[3], 10) : 0;
    return roomA - roomB;
  }
  return String(a).localeCompare(String(b), 'th', { numeric: true });
}

function sortClassroomNames(arr) {
  return [...arr].sort(compareClassroomNames);
}

function openClassroomManagerModal() {
  const sortedRooms = sortClassroomNames(appState.settings.classrooms || []);
  const emptyRooms = sortedRooms.filter(c => !appState.students.some(s => s.classroom === c));
  
  // รวบรวมระดับชั้นที่มีในระบบ
  const levels = [...new Set(sortedRooms.map(r => {
    const m = String(r).match(/^(?:ม\.|ป\.|)([^\/\-]+)/);
    return m ? m[0] : 'อื่นๆ';
  }))].filter(Boolean);

  const modalHtml = `
    <div class="modal-overlay" id="classroom-manager-modal">
      <div class="modal-content" style="max-width: 580px; width: 100%;">
        <div class="modal-header">
          <div>
            <h3 style="font-size: 1.1rem; font-weight: 700; margin: 0; display: flex; align-items: center; gap: 0.4rem;">
              <span>⚙️</span> จัดการห้องเรียนทั้งหมด (${sortedRooms.length} ห้อง)
            </h3>
            <p style="font-size: 0.8rem; color: var(--text-secondary); margin: 0.2rem 0 0 0;">
              สร้างห้องเรียนได้ทุกระดับชั้น (ม.1 - ม.6) ไม่จำกัดจำนวนห้องตามความเป็นจริงในแต่ละปี
            </p>
          </div>
          <button style="border: none; background: transparent; font-size: 1.25rem; cursor: pointer; color: var(--text-muted);" onclick="closeModal('classroom-manager-modal')">✕</button>
        </div>

        <div class="modal-body" style="padding: 1.15rem 1.25rem;">
          <!-- ⚡ ส่วนที่ 1: สร้างห้องเรียนแบบชุดตามระดับชั้น -->
          <div style="background: var(--bg-subtle, #f8fafc); border: 1px solid var(--border-light); border-radius: var(--radius-md); padding: 0.85rem 1rem; margin-bottom: 0.9rem;">
            <div style="display: flex; justify-content: space-between; align-items: center; margin-bottom: 0.45rem;">
              <span style="font-size: 0.86rem; font-weight: 700; color: var(--primary);">⚡ สร้างห้องเรียนแบบชุดตามระดับชั้น</span>
              <span style="font-size: 0.75rem; color: var(--text-muted);">เลือกสร้าง ม.1 ถึง ม.6 อัตโนมัติ</span>
            </div>
            <div style="display: flex; gap: 0.45rem; flex-wrap: wrap; align-items: center;">
              <select id="batch-level-prefix" class="form-input" style="width: 95px; padding: 0.42rem 0.5rem; font-size: 0.85rem; font-weight: 600;">
                <option value="ม.1">ม.1</option>
                <option value="ม.2">ม.2</option>
                <option value="ม.3">ม.3</option>
                <option value="ม.4" selected>ม.4</option>
                <option value="ม.5">ม.5</option>
                <option value="ม.6">ม.6</option>
                <option value="ป.1">ป.1</option>
                <option value="ป.2">ป.2</option>
                <option value="ป.3">ป.3</option>
                <option value="ป.4">ป.4</option>
                <option value="ป.5">ป.5</option>
                <option value="ป.6">ป.6</option>
              </select>
              <span style="font-size: 0.82rem; color: var(--text-secondary);">จำนวน</span>
              <input type="number" id="batch-level-count" class="form-input" value="12" min="1" max="50" style="width: 75px; padding: 0.42rem 0.5rem; font-size: 0.85rem; text-align: center;" />
              <span style="font-size: 0.82rem; color: var(--text-secondary);">ห้อง</span>
              <button type="button" class="btn btn-primary btn-sm" onclick="handleGenerateBatchRooms()" style="padding: 0.42rem 0.85rem; font-size: 0.82rem; white-space: nowrap;">
                + สร้างห้องชุดทันที
              </button>
            </div>
          </div>

          <!-- ➕ ส่วนที่ 2: เพิ่มห้องเดี่ยว หรือชื่อพิเศษ (เช่น ม.4/EP) -->
          <div style="display: flex; gap: 0.45rem; margin-bottom: 0.9rem;">
            <input type="text" id="new-room-input" class="form-input" placeholder="หรือพิมพ์ชื่อห้องเดี่ยว เช่น ม.2/13, ม.4/EP" style="padding: 0.45rem 0.75rem; font-size: 0.85rem;" />
            <button class="btn btn-secondary btn-sm" onclick="handleAddRoomFromManager()" style="white-space: nowrap; padding: 0.45rem 0.85rem;">+ เพิ่มห้องเดี่ยว</button>
          </div>

          <!-- 📋 ส่วนที่ 3: ตารางรายการห้องเรียน -->
          <div style="display: flex; justify-content: space-between; align-items: center; margin-bottom: 0.5rem; flex-wrap: wrap; gap: 0.4rem;">
            <div style="font-size: 0.82rem; color: var(--text-secondary); font-weight: 600;">
              รายการห้องทั้งหมด (${sortedRooms.length} ห้อง)
            </div>
            ${emptyRooms.length > 0 ? `
              <button type="button" class="btn-text-action" style="color: #DC2626; font-size: 0.78rem;" onclick="handleCleanEmptyRooms()">
                🧹 ล้างห้องว่างที่ไม่มีนักเรียน (${emptyRooms.length} ห้อง)
              </button>
            ` : ''}
          </div>

          <div style="max-height: 340px; overflow-y: auto; border: 1px solid var(--border-light); border-radius: var(--radius-md);">
            <table style="width: 100%; border-collapse: collapse; font-size: 0.88rem;">
              <thead>
                <tr style="background: var(--bg-subtle); border-bottom: 2px solid var(--border-light); text-align: left;">
                  <th style="padding: 0.5rem 0.65rem; font-size: 0.82rem;">ห้องเรียน</th>
                  <th style="padding: 0.5rem 0.35rem; text-align: center; width: 85px; white-space: nowrap; font-size: 0.82rem;">จำนวนนักเรียน</th>
                  <th style="padding: 0.5rem 0.65rem; text-align: right; width: 145px; white-space: nowrap; font-size: 0.82rem;">จัดการ</th>
                </tr>
              </thead>
              <tbody>
                ${sortedRooms.map(c => {
                  const count = appState.students.filter(s => s.classroom === c).length;
                  return `
                    <tr style="border-bottom: 1px solid var(--border-light);">
                      <td style="padding: 0.55rem 0.65rem; font-weight: 600; line-height: 1.35;">
                        <span style="display: inline-block; min-width: 65px;">${esc(c)}</span>
                        ${count === 0 ? '<span style="font-size: 0.72rem; color: var(--text-muted); font-weight: normal; margin-left: 0.4rem;">(ว่าง)</span>' : ''}
                      </td>
                      <td style="padding: 0.55rem 0.35rem; text-align: center; color: ${count > 0 ? 'var(--text-main)' : 'var(--text-muted)'}; white-space: nowrap; font-size: 0.82rem;">
                        ${count > 0 ? `<b>${count}</b> คน` : '-'}
                      </td>
                      <td style="padding: 0.55rem 0.65rem; text-align: right; white-space: nowrap;">
                        <div style="display: inline-flex; gap: 0.35rem; justify-content: flex-end; align-items: center;">
                          <button class="btn btn-sm btn-secondary" onclick="renameClassroom('${escJsStr(c)}')" style="padding: 0.28rem 0.5rem; font-size: 0.76rem; white-space: nowrap;">✏️ เปลี่ยนชื่อ</button>
                          <button class="btn btn-sm btn-secondary" style="color: #DC2626; padding: 0.28rem 0.5rem; font-size: 0.76rem; white-space: nowrap;" onclick="deleteClassroom('${escJsStr(c)}')">🗑️ ลบห้อง</button>
                        </div>
                      </td>
                    </tr>
                  `;
                }).join('')}
              </tbody>
            </table>
          </div>
        </div>

        <div class="modal-footer" style="padding: 0.85rem 1.25rem;">
          <button class="btn btn-primary" onclick="closeModal('classroom-manager-modal')">ปิดหน้าต่าง</button>
        </div>
      </div>
    </div>
  `;

  closeModal('classroom-manager-modal');
  document.body.insertAdjacentHTML('beforeend', modalHtml);
}

function handleGenerateBatchRooms() {
  const prefix = document.getElementById('batch-level-prefix')?.value || 'ม.4';
  const countInput = document.getElementById('batch-level-count');
  const count = parseInt(countInput?.value || '10', 10);

  if (isNaN(count) || count < 1 || count > 50) {
    showToast('⚠️ กรุณาระบุจำนวนห้องระหว่าง 1 ถึง 50 ห้อง');
    return;
  }

  if (!appState.settings.classrooms) appState.settings.classrooms = [];

  const created = [];
  for (let i = 1; i <= count; i++) {
    const roomName = `${prefix}/${i}`;
    if (!appState.settings.classrooms.includes(roomName)) {
      appState.settings.classrooms.push(roomName);
      created.push(roomName);
    }
  }

  // เรียงลำดับห้องเรียนตามระดับชั้นและเลขห้องตามลำดับธรรมชาติ
  appState.settings.classrooms = sortClassroomNames(appState.settings.classrooms);

  appState.isDirty = true;
  saveLocalState();
  renderHeaderControls();
  openClassroomManagerModal(); // refresh
  renderApp();

  if (created.length > 0) {
    showToast(`✓ สร้างห้อง ${prefix}/1 ถึง ${prefix}/${count} (${created.length} ห้องใหม่) เรียบร้อย`);
  } else {
    showToast(`ℹ️ มีห้อง ${prefix}/1 ถึง ${prefix}/${count} ครบทั้งหมดอยู่แล้ว`);
  }

  pushFullStateToBackend().catch(err => {
    console.error('Error syncing batch rooms:', err);
  });
}

function handleCleanEmptyRooms() {
  const emptyRooms = appState.settings.classrooms.filter(c => {
    const hasStudents = appState.students.some(s => s.classroom === c);
    return !hasStudents;
  });

  if (emptyRooms.length === 0) {
    showToast('ℹ️ ทุกห้องมีข้อมูลนักเรียนอยู่แล้ว ไม่มีห้องว่าง');
    return;
  }

  if (appState.settings.classrooms.length - emptyRooms.length < 1) {
    showToast('⚠️ ระบบต้องมีห้องเรียนอย่างน้อย 1 ห้อง');
    return;
  }

  showModernConfirm({
    title: 'ล้างห้องว่างที่ไม่มีนักเรียน?',
    subtitle: `พบห้องเรียนที่ไม่มีนักเรียนอยู่เลยจำนวน ${emptyRooms.length} ห้อง ได้แก่:\n${emptyRooms.slice(0, 10).join(', ')}${emptyRooms.length > 10 ? ' ...' : ''}\n\nคุณต้องการลบห้องว่างเหล่านี้ออกจากการตั้งค่าเพื่อจัดระเบียบใช่หรือไม่?`,
    icon: '🧹',
    iconBg: 'rgba(239, 68, 68, 0.12)',
    iconBorder: 'rgba(239, 68, 68, 0.25)',
    confirmText: '🧹 ล้างห้องว่าง',
    confirmClass: 'btn-danger',
    cancelText: 'ยกเลิก',
    onConfirm: () => {
      appState.settings.classrooms = appState.settings.classrooms.filter(c => !emptyRooms.includes(c));
      (appState.settings.subjects || []).forEach(sub => {
        if (Array.isArray(sub.classrooms)) {
          sub.classrooms = sub.classrooms.filter(c => !emptyRooms.includes(c));
        }
      });
      if (emptyRooms.includes(appState.activeClassroom)) {
        appState.activeClassroom = appState.settings.classrooms[0] || (DEFAULT_CLASSROOMS && DEFAULT_CLASSROOMS[0]) || '';
      }
      appState.isDirty = true;
      saveLocalState();
      renderHeaderControls();
      openClassroomManagerModal();
      renderApp();
      showToast(`ล้างห้องว่าง ${emptyRooms.length} ห้องเรียบร้อยแล้ว`);
      pushFullStateToBackend().catch(() => {});
    }
  });
}

function handleAddRoomFromManager() {
  const input = document.getElementById('new-room-input');
  if (!input || !input.value.trim()) return;

  const name = input.value.trim();
  if (appState.settings.classrooms.includes(name)) {
    showToast('⚠️ มีห้องนี้อยู่ในระบบแล้ว');
    return;
  }

  appState.settings.classrooms.push(name);
  appState.settings.classrooms = sortClassroomNames(appState.settings.classrooms);

  const curSub = (appState.settings.subjects || []).find(s => s.code === appState.activeSubject);
  if (curSub && Array.isArray(curSub.classrooms)) {
    if (!curSub.classrooms.includes(name)) {
      curSub.classrooms.push(name);
    }
  }

  appState.isDirty = true;
  saveLocalState();
  renderHeaderControls();
  openClassroomManagerModal(); // refresh
  showToast(`เพิ่มห้อง ${name} สำเร็จ`);
  renderApp();
  pushFullStateToBackend().catch(err => {
    console.error('Error syncing after classroom addition:', err);
  });
}

function renameClassroom(oldName) {
  showModernPrompt({
    title: 'เปลี่ยนชื่อห้องเรียน',
    subtitle: `เดิมคือห้อง "${oldName}"`,
    defaultValue: oldName,
    placeholder: 'ระบุชื่อห้องใหม่',
    confirmText: 'บันทึกการเปลี่ยนชื่อ',
    onConfirm: (newName) => {
      if (!newName || !newName.trim() || newName.trim() === oldName) return;
      const trimmed = newName.trim();
      const idx = appState.settings.classrooms.indexOf(oldName);
      if (idx !== -1) {
        appState.settings.classrooms[idx] = trimmed;
      }
      // อัปเดตห้องของนักเรียนในห้องนี้ด้วย
      appState.students.forEach(s => {
        if (s.classroom === oldName) s.classroom = trimmed;
      });
      // อัปเดตห้องของงาน
      appState.assignments.forEach(a => {
        if (a.classroom === oldName) a.classroom = trimmed;
      });
      // อัปเดตห้องใน subjects ด้วย
      (appState.settings.subjects || []).forEach(sub => {
        if (Array.isArray(sub.classrooms)) {
          sub.classrooms = sub.classrooms.map(c => c === oldName ? trimmed : c);
        }
      });
      // ย้ายคีย์ทะเบียนคะแนน (gradebook) จากชื่อห้องเดิมไปยังชื่อห้องใหม่
      if (appState.gradebook) {
        const nextGradebook = {};
        Object.keys(appState.gradebook).forEach(key => {
          const rec = appState.gradebook[key];
          if (rec && rec.classroom === oldName) {
            const updatedRec = { ...rec, classroom: trimmed };
            const newKey = `${updatedRec.subject || ''}_${trimmed}_${updatedRec.studentId || ''}`;
            nextGradebook[newKey] = updatedRec;
          } else {
            nextGradebook[key] = rec;
          }
        });
        appState.gradebook = nextGradebook;
      }
      if (appState.activeClassroom === oldName) appState.activeClassroom = trimmed;

      markStateDirty('full');
      saveLocalState();
      renderHeaderControls();
      openClassroomManagerModal();
      showToast(`เปลี่ยนชื่อห้องเป็น ${trimmed} เรียบร้อย`);
      renderApp();
      pushFullStateToBackend().catch(err => {
        console.error('Error syncing after classroom rename:', err);
      });
    }
  });
}

function deleteClassroom(className) {
  const count = appState.students.filter(s => s.classroom === className).length;
  if (appState.settings.classrooms.length <= 1) {
    showToast('⚠️ ระบบต้องมีห้องเรียนอย่างน้อย 1 ห้อง');
    return;
  }

  let subtitleText = `คุณแน่ใจว่าต้องการลบห้อง "${className}" ออกจากระบบหรือไม่?`;
  if (count > 0) {
    subtitleText += `\n\n⚠️ คำเตือน: ห้องนี้มีนักเรียนอยู่ ${count} คน การลบห้องจะทำให้นักเรียนและคะแนนทั้งหมดของห้องนี้ถูกลบออกจากระบบด้วย!`;
  }

  showModernConfirm({
    title: 'ยืนยันลบห้องเรียน?',
    subtitle: subtitleText,
    icon: '🗑️',
    iconBg: 'rgba(239, 68, 68, 0.12)',
    iconBorder: 'rgba(239, 68, 68, 0.25)',
    confirmText: '🗑️ ยืนยันลบห้อง',
    confirmClass: 'btn-danger',
    cancelText: 'ยกเลิก',
    onConfirm: () => {
      appState.settings.classrooms = appState.settings.classrooms.filter(c => c !== className);
      appState.students = appState.students.filter(s => s.classroom !== className);
      appState.assignments = appState.assignments.filter(a => a.classroom !== className);
      (appState.settings.subjects || []).forEach(sub => {
        if (Array.isArray(sub.classrooms)) {
          sub.classrooms = sub.classrooms.filter(c => c !== className);
        }
      });

      if (appState.activeClassroom === className) {
        appState.activeClassroom = appState.settings.classrooms[0] || (DEFAULT_CLASSROOMS && DEFAULT_CLASSROOMS[0]) || '';
      }

      appState.isDirty = true;
      saveLocalState();
      renderHeaderControls();
      openClassroomManagerModal();
      showToast(`ลบห้อง ${className} เรียบร้อยแล้ว`);
      renderApp();
      pushFullStateToBackend().catch(err => {
        console.error('Error syncing after classroom deletion:', err);
      });
    }
  });
}

function closeModal(modalId) {
  const m = document.getElementById(modalId);
  if (m) {
    if (m._cleanupKeydown) {
      window.removeEventListener('keydown', m._cleanupKeydown);
      m._cleanupKeydown = null;
    }
    m.remove();
  }
}


// ----------------- Smart Import Modal (ระบบนำเข้ารายชื่อ) -----------------
function openImportModal(defaultClass) {
  const availableRooms = getClassroomsForSubject(appState.activeSubject);
  const targetClass = defaultClass || appState.activeClassroom;
  importPreviewData = [];

  const modalHtml = `
    <div class="modal-overlay" id="import-modal-overlay">
      <div class="modal-content" style="max-width: 560px;">
        <div class="modal-header">
          <h3 style="font-size: 1.05rem; font-weight: 700; margin: 0; display: flex; align-items: center; gap: 0.45rem;">
            <span>📥</span> นำเข้ารายชื่อนักเรียน (Excel / SGS)
          </h3>
          <button style="border: none; background: transparent; font-size: 1.25rem; cursor: pointer; color: var(--text-muted);" onclick="closeImportModal()">✕</button>
        </div>

        <div class="modal-body">
          <div style="display: grid; grid-template-columns: repeat(auto-fit, minmax(210px, 1fr)); gap: 0.75rem; margin-bottom: 0.875rem;">
            <div>
              <label class="form-label" style="font-weight: 600; font-size: 0.85rem; margin-bottom: 0.3rem;">
                🏫 ห้องเรียนปลายทาง:
              </label>
              <select id="import-target-class" class="form-input" onchange="updateImportPreview()">
                ${availableRooms.map(c => `
                  <option value="${esc(c)}" ${c === targetClass ? 'selected' : ''}>${esc(c)}</option>
                `).join('')}
              </select>
            </div>
            <div>
              <label class="form-label" style="font-weight: 600; font-size: 0.85rem; margin-bottom: 0.3rem;">
                ⚙️ รูปแบบการบันทึก:
              </label>
              <select id="import-mode" class="form-input">
                <option value="replace_classroom">เขียนทับเฉพาะห้องนี้ (แนะนำ)</option>
                <option value="append">เพิ่มต่อท้ายรายชื่อเดิม</option>
                <option value="replace_all">เขียนทับนักเรียนทุกห้อง</option>
              </select>
            </div>
          </div>

          <label class="form-label" style="font-weight: 600; font-size: 0.85rem; margin-bottom: 0.35rem; line-height: 1.35;">
            📋 คัดลอก (Copy) ข้อมูลจาก Excel โรงเรียนแล้วกดวาง (Ctrl+V) ที่นี่:
          </label>
          <textarea id="import-raw-text" class="import-textarea" 
            placeholder="ตัวอย่างการวาง (คัดลอกจาก Excel ได้โดยตรง):
1	41001	ด.ช. กิตติภพ กัลยาณมิตร
2	41002	ด.ช. กัญจน์ ปรีชาชาญ
3	41003	ด.ญ. ชนนิกานต์ รัตนากร

* รองรับทั้งแบบ: เลขที่ [tab] รหัส [tab] ชื่อ-นามสกุล หรือ รหัส [tab] ชื่อ-สกุล"
            oninput="handleRawTextInput(this.value)"></textarea>

          <div id="import-preview-container" style="margin-top: 0.75rem;">
            <!-- แสดงตัวอย่างตารางที่ระบบตัดคำได้ -->
          </div>
        </div>

        <div class="modal-footer">
          <button class="btn btn-secondary" onclick="closeImportModal()">ยกเลิก</button>
          <button class="btn btn-primary" id="confirm-import-btn" onclick="executeImport()" disabled>
            ✓ ยืนยันนำเข้ารายชื่อ
          </button>
        </div>
      </div>
    </div>
  `;

  const existing = document.getElementById('import-modal-overlay');
  if (existing) existing.remove();

  document.body.insertAdjacentHTML('beforeend', modalHtml);
}

function closeImportModal() {
  const modal = document.getElementById('import-modal-overlay');
  if (modal) modal.remove();
}

/**
 * Smart Parser: ตัดคำอัจฉริยะจากข้อมูลที่ Copy มาจาก Excel / SGS / Word
 */
function parseRawStudentText(text, fallbackClass) {
  if (!text || !text.trim()) return [];

  const lines = text.trim().split(/\r?\n/);
  const parsed = [];

  lines.forEach((line, idx) => {
    const trimmed = line.trim();
    if (!trimmed) return;

    // ตัดด้วย Tab (\t) ก่อน หากไม่มีให้ตัดด้วยช่องว่าง 2 เคาะขึ้นไป หรือ comma
    let cols = trimmed.split('\t');
    if (cols.length === 1) {
      cols = trimmed.split(/,\s*|\s{2,}/);
    }
    if (cols.length === 1) {
      cols = trimmed.split(/\s+/);
    }

    cols = cols.map(c => c.trim()).filter(c => c);
    if (cols.length === 0) return;

    let no = idx + 1;
    let studentId = '';
    let fullName = '';
    let classroom = fallbackClass;

    // ตรวจสอบว่ามีคอลัมน์ห้องเรียนหรือไม่ (เช่น ม.4/1, 4/1)
    if (cols[0].includes('ม.') || cols[0].includes('/')) {
      classroom = cols.shift();
    }

    // กรณีมี 3 คอลัมน์ขึ้นไป: [เลขที่, รหัส, ชื่อ-สกุล]
    if (cols.length >= 3 && !isNaN(cols[0])) {
      no = parseInt(cols[0]);
      studentId = cols[1];
      fullName = cols.slice(2).join(' ');
    }
    // กรณีมี 2 คอลัมน์: [รหัส, ชื่อ-สกุล]
    else if (cols.length === 2 && !isNaN(cols[0])) {
      studentId = cols[0];
      fullName = cols[1];
    }
    // กรณีมี 2 คอลัมน์: [เลขที่, ชื่อ-สกุล]
    else if (cols.length === 2) {
      no = parseInt(cols[0]) || (idx + 1);
      fullName = cols[1];
      studentId = String(40000 + no);
    } else {
      fullName = cols.join(' ');
      studentId = String(40000 + no);
    }

    if (fullName) {
      parsed.push({
        no: no,
        studentId: studentId,
        fullName: fullName,
        classroom: classroom,
        status: 'ปกติ'
      });
    }
  });

  return parsed;
}

function handleRawTextInput(text) {
  const targetClass = document.getElementById('import-target-class').value;
  importPreviewData = parseRawStudentText(text, targetClass);
  updateImportPreview();
}

function updateImportPreview() {
  const container = document.getElementById('import-preview-container');
  const confirmBtn = document.getElementById('confirm-import-btn');
  const targetClass = document.getElementById('import-target-class').value;

  if (!container) return;

  if (importPreviewData.length === 0) {
    container.innerHTML = `<p style="font-size: 0.8rem; color: var(--text-muted); text-align: center;">ยังไม่มีข้อมูล</p>`;
    if (confirmBtn) confirmBtn.disabled = true;
    return;
  }

  // อัปเดตห้องถ้าข้อมูลไม่ได้ระบุห้องมา
  importPreviewData.forEach(st => {
    if (!st.classroom) st.classroom = targetClass;
  });

  if (confirmBtn) {
    confirmBtn.disabled = false;
    confirmBtn.innerText = `✓ ยืนยันนำเข้า ${importPreviewData.length} คน (ห้อง ${targetClass})`;
  }

  container.innerHTML = `
    <div style="font-size: 0.85rem; font-weight: 600; color: var(--primary); margin-bottom: 0.35rem;">
      🔍 ตรวจพบข้อมูลนักเรียน: ${importPreviewData.length} คน
    </div>
    <div class="import-preview-box">
      <table style="width: 100%; border-collapse: collapse; font-size: 0.8rem; text-align: left;">
        <thead>
          <tr style="background: var(--bg-subtle); border-bottom: 1px solid var(--border-light);">
            <th style="padding: 4px 8px;">เลขที่</th>
            <th style="padding: 4px 8px;">รหัส</th>
            <th style="padding: 4px 8px;">ชื่อ-นามสกุล</th>
            <th style="padding: 4px 8px;">ห้อง</th>
          </tr>
        </thead>
        <tbody>
          ${importPreviewData.slice(0, 15).map(s => `
            <tr style="border-bottom: 1px solid var(--border-light);">
              <td style="padding: 4px 8px;">${s.no}</td>
              <td style="padding: 4px 8px;">${esc(s.studentId)}</td>
              <td style="padding: 4px 8px;">${esc(s.fullName)}</td>
              <td style="padding: 4px 8px;">${esc(s.classroom)}</td>
            </tr>
          `).join('')}
        </tbody>
      </table>
      ${importPreviewData.length > 15 ? `
        <div style="padding: 4px 8px; font-size: 0.75rem; color: var(--text-secondary); text-align: center; background: var(--bg-subtle);">
          ...และอีก ${importPreviewData.length - 15} คน
        </div>
      ` : ''}
    </div>
  `;
}

function executeImport() {
  if (importPreviewData.length === 0) return;

  const mode = document.getElementById('import-mode').value;
  const targetClass = document.getElementById('import-target-class').value;

  if (mode === 'replace_classroom') {
    // ลบเฉพาะห้องนี้ แล้วแทนที่ด้วยข้อมูลใหม่
    appState.students = appState.students.filter(s => s.classroom !== targetClass).concat(importPreviewData);
  } else if (mode === 'replace_all') {
    appState.students = importPreviewData;
  } else {
    appState.students = appState.students.concat(importPreviewData);
  }

  // เรียงลำดับ
  appState.students.sort((a, b) => {
    if (a.classroom !== b.classroom) return a.classroom.localeCompare(b.classroom, 'th');
    return a.no - b.no;
  });

  appState.activeClassroom = targetClass;
  appState.isDirty = true;
  saveLocalState();
  closeImportModal();
  showToast(`นำเข้ารายชื่อห้อง ${targetClass} สำเร็จ ${importPreviewData.length} คน!`);

  // ส่งขึ้น Google Sheets
  pushImportToBackend(mode, targetClass, importPreviewData);

  renderHeaderControls();
  renderApp();
}

async function pushImportToBackend(mode, targetClass, studentsList) {
  if (!appState.settings.gasUrl) return false;
  updateSyncIndicator('syncing');
  try {
    await gasPostJson(appState.settings.gasUrl, {
      action: 'importStudents',
      token: appState.settings.apiToken || '',
      mode: mode,
      classroom: targetClass,
      students: studentsList
    });
    appState.isDirty = false;
    saveLocalState(true);
    updateSyncIndicator('online');
    return true;
  } catch (e) {
    updateSyncIndicator('offline');
    console.error('Import students error:', e);
    showToast('⚠️ นำเข้าในเครื่องแล้ว แต่ส่งขึ้น Google Sheets ไม่สำเร็จ: ' + (e.message || ''));
    return false;
  }
}

function exportClassroomTemplate(className) {
  let csv = '\uFEFFเลขที่,รหัสนักเรียน,ชื่อ-นามสกุล,ห้องเรียน\r\n';
  const safeRoomCell = sanitizeCsvCell(className).replace(/"/g, '""');
  for (let i = 1; i <= 35; i++) {
    csv += `${i},${40000 + i},ชื่อนักเรียนตัวอย่าง ${i},"${safeRoomCell}"\r\n`;
  }
  const blob = new Blob([csv], { type: 'text/csv;charset=utf-8;' });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = `แม่แบบรายชื่อ_${className}.csv`;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

// ----------------- View: Assignments Management -----------------
function renderAssignments(container) {
  const currentAssignments = getFilteredAssignments();
  const subjectObj = getActiveSubjectObj();
  const preCount = currentAssignments.filter(a => getAssignmentPeriod(a) !== 'post').length;
  const postCount = currentAssignments.filter(a => getAssignmentPeriod(a) === 'post').length;

  container.innerHTML = `
    <div class="card">
      <div class="card-header" style="flex-wrap: wrap; gap: 0.5rem; justify-content: space-between; align-items: center;">
        <div>
          <h2 class="card-title">รายการภาระงาน: วิชา ${esc(subjectObj.name)} (${esc(subjectObj.code)})</h2>
          <p style="font-size: 0.8rem; color: var(--text-secondary);">
            ห้อง ${esc(appState.activeClassroom)} (ทั้งหมด ${currentAssignments.length} งาน • ก่อนกลาง ${preCount} • หลังกลาง ${postCount})
          </p>
        </div>
      </div>

      <!-- กล่องสร้างภาระงานใหม่ Responsive (จัดเป็นระเบียบทั้งมือถือและคอม) -->
      <div class="new-assign-card">
        <h4 class="new-assign-card-title">
          <span class="new-assign-title-main">+ สร้างภาระงานใหม่สำหรับ</span>
          <span class="new-assign-title-room">ห้อง ${esc(appState.activeClassroom)}</span>
        </h4>
        <div class="new-assign-form-grid">
          <div class="form-group-title">
            <label class="form-label">ชื่องาน / รายละเอียด</label>
            <input type="text" id="new-assign-title" class="form-input" placeholder="เช่น 06 แบบฝึกหัดการเมืองการปกครอง" />
          </div>
          <div class="form-group-period">
            <label class="form-label">ช่วงคะแนน (ตัดเกรด)</label>
            <select id="new-assign-period" class="form-input">
              <option value="pre">🌤️ ก่อนกลางภาค</option>
              <option value="post">🌅 หลังกลางภาค</option>
            </select>
          </div>
          <div class="form-group-score">
            <label class="form-label">คะแนนเต็ม</label>
            <input type="number" id="new-assign-score" class="form-input" value="5" min="1" max="100" />
          </div>
          <div class="form-group-date">
            <label class="form-label">กำหนดส่ง</label>
            <input type="date" id="new-assign-date" class="form-input" />
          </div>
          <div class="form-group-btn">
            <button class="btn btn-primary btn-block-mobile" onclick="handleAddAssignment()">
              <span>+ เพิ่มภาระงาน</span>
            </button>
          </div>
        </div>
      </div>

      <!-- Desktop & Tablet Table View -->
      <div class="assign-table-wrapper">
        <table class="assign-table">
          <thead>
            <tr>
              <th style="width: 70px;">รหัส</th>
              <th>ชื่อภาระงาน</th>
              <th style="width: 115px;">ช่วงคะแนน</th>
              <th style="width: 100px;">คะแนนเต็ม</th>
              <th style="width: 120px;">กำหนดส่ง</th>
              <th style="width: 235px; text-align: right;">การกระทำ</th>
            </tr>
          </thead>
          <tbody>
            ${currentAssignments.map(a => {
              const isPost = getAssignmentPeriod(a) === 'post';
              return `
              <tr>
                <td class="assign-id-cell">${esc(a.id)}</td>
                <td class="assign-title-cell">${esc(a.title)}</td>
                <td>
                  <span class="assign-period-pill ${isPost ? 'period-post' : 'period-pre'}">
                    ${isPost ? '🌅 หลังกลาง' : '🌤️ ก่อนกลาง'}
                  </span>
                </td>
                <td class="assign-score-cell">${a.fullScore} คะแนน</td>
                <td class="assign-date-cell">${esc(a.dueDate || '-')}</td>
                <td style="text-align: right; white-space: nowrap;">
                  <button class="btn btn-sm btn-secondary" style="margin-right: 4px;" onclick="openCopyAssignmentModal('${escJsStr(a.id)}')" data-tooltip="คัดลอกภาระงานนี้ไปห้องอื่นในวิชาเดียวกัน">📋 คัดลอกไปห้องอื่น</button>
                  <button class="btn btn-sm btn-secondary" style="margin-right: 4px;" onclick="openEditAssignmentModal('${escJsStr(a.id)}')">✏️ แก้ไข</button>
                  <button class="btn btn-sm btn-danger-soft" onclick="deleteAssignment('${escJsStr(a.id)}')">🗑️ ลบ</button>
                </td>
              </tr>
              `;
            }).join('')}
          </tbody>
        </table>
      </div>

      <!-- Mobile Clean Cards View (มุมมองมือถือ ไม่บีบอัดคอลัมน์) -->
      <div class="assign-mobile-cards">
        ${currentAssignments.length === 0 ? `
          <div style="text-align: center; padding: 2rem; color: var(--text-secondary);">ยังไม่มีภาระงานในห้องนี้</div>
        ` : currentAssignments.map(a => {
          const isPost = getAssignmentPeriod(a) === 'post';
          return `
          <div class="assign-m-card">
            <div class="assign-m-card-top">
              <span class="assign-m-badge">${esc(a.id)}</span>
              <div class="assign-m-title">${esc(a.title)}</div>
              <span class="assign-m-score">${a.fullScore} คะแนน</span>
            </div>
            <div class="assign-m-card-bottom">
              <div style="display: flex; align-items: center; gap: 6px; flex-wrap: wrap;">
                <span class="assign-period-pill ${isPost ? 'period-post' : 'period-pre'}">
                  ${isPost ? '🌅 หลังกลาง' : '🌤️ ก่อนกลาง'}
                </span>
                <span class="assign-m-meta">📅 ${esc(a.dueDate || '-')}</span>
              </div>
              <div style="display: flex; gap: 4px; flex-wrap: wrap;">
                <button class="btn btn-sm btn-secondary" onclick="openCopyAssignmentModal('${escJsStr(a.id)}')">
                  📋 คัดลอกไปห้องอื่น
                </button>
                <button class="btn btn-sm btn-secondary" onclick="openEditAssignmentModal('${escJsStr(a.id)}')">
                  ✏️ แก้ไข
                </button>
                <button class="btn btn-sm btn-danger-soft assign-m-del-btn" onclick="deleteAssignment('${escJsStr(a.id)}')">
                  🗑️ ลบ
                </button>
              </div>
            </div>
          </div>
          `;
        }).join('')}
      </div>
    </div>
  `;
}

function handleAddAssignment() {
  const title = document.getElementById('new-assign-title').value.trim();
  const fullScore = parseInt(document.getElementById('new-assign-score').value) || 5;
  const dueDate = document.getElementById('new-assign-date').value;
  const periodEl = document.getElementById('new-assign-period');
  const period = (periodEl && periodEl.value === 'post') ? 'post' : 'pre';

  if (!title) {
    showToast('⚠️ กรุณากรอกชื่องาน');
    return;
  }

  let maxNum = Number(appState.settings && appState.settings.lastAssignmentSeq) || 0;
  (appState.assignments || []).forEach(a => {
    const match = String(a.id || '').match(/^A(\d+)$/i);
    if (match) {
      const n = parseInt(match[1], 10);
      if (n > maxNum) maxNum = n;
    }
  });

  // ตรวจสอบกับ Submissions ที่เคยมีในระบบด้วยเพื่อป้องกันการชนกับประวัติงานเก่า
  Object.keys(appState.submissions || {}).forEach(k => {
    const match = k.match(/^A(\d+)_/i);
    if (match) {
      const n = parseInt(match[1], 10);
      if (n > maxNum) maxNum = n;
    }
  });

  const nextNum = maxNum + 1;
  if (!appState.settings) appState.settings = {};
  appState.settings.lastAssignmentSeq = nextNum;
  const id = 'A' + (nextNum < 10 ? '0' + nextNum : nextNum);

  appState.assignments.push({
    id: id,
    title: title,
    fullScore: fullScore,
    dueDate: dueDate,
    subject: appState.activeSubject,
    classroom: appState.activeClassroom,
    period: period
  });
  syncAssignmentPeriodSettings();

  appState.isDirty = true;
  saveLocalState();
  scheduleAutoSync('full');
  showToast(`เพิ่มงาน "${title}" (${period === 'post' ? 'หลังกลางภาค' : 'ก่อนกลางภาค'}) สำเร็จ`);
  renderAssignments(document.getElementById('app-view-container'));
}

function deleteAssignment(assignId) {
  const assign = appState.assignments.find(a => a.id === assignId);
  const title = assign ? assign.title : 'งานนี้';

  showModernConfirm({
    title: 'ยืนยันลบภาระงาน?',
    subtitle: `คุณแน่ใจว่าต้องการลบงาน "${title}" หรือไม่?\n\nข้อมูลการส่งงานและคะแนนทั้งหมดของงานนี้จะถูกลบออกด้วย`,
    icon: '🗑️',
    iconBg: 'rgba(239, 68, 68, 0.12)',
    iconBorder: 'rgba(239, 68, 68, 0.25)',
    confirmText: '🗑️ ลบงาน',
    confirmClass: 'btn-danger',
    cancelText: 'ยกเลิก',
    onConfirm: () => {
      createStateSnapshot('before_delete_assignment_' + assignId);
      appState.assignments = appState.assignments.filter(a => a.id !== assignId);

      // ลบข้อมูล Submissions ของงานนี้ออกด้วย
      Object.keys(appState.submissions).forEach(k => {
        if (k.startsWith(`${assignId}_`)) delete appState.submissions[k];
      });
      syncAssignmentPeriodSettings();

      appState.isDirty = true;
      saveLocalState();
      scheduleAutoSync('full');
      showToast(`ลบงาน "${title}" สำเร็จ`);
      renderAssignments(document.getElementById('app-view-container'));
    }
  });
}

function openEditAssignmentModal(assignmentId) {
  const assign = (appState.assignments || []).find(a => a.id === assignmentId);
  if (!assign) return;
  const curPeriod = getAssignmentPeriod(assign);

  const modalId = 'edit-assignment-modal';
  closeModal(modalId);

  const modalHtml = `
    <div class="modal-overlay" id="${modalId}" style="z-index: 10500; display: flex; align-items: center; justify-content: center; padding: 1rem;">
      <div class="modal-content" style="max-width: 460px; width: 100%; border-radius: var(--radius-lg); padding: 1.35rem 1.45rem; text-align: left; box-shadow: var(--shadow-lg);">
        <div style="display: flex; align-items: center; justify-content: space-between; margin-bottom: 0.95rem; border-bottom: 1px solid var(--border-light); padding-bottom: 0.75rem;">
          <div style="display: flex; align-items: center; gap: 0.6rem;">
            <div style="width: 38px; height: 38px; border-radius: 50%; background: var(--primary-subtle); display: flex; align-items: center; justify-content: center; font-size: 1.2rem; flex-shrink: 0; border: 1px solid var(--primary-border);">
              ✏️
            </div>
            <div>
              <h3 style="font-size: 1.08rem; font-weight: 700; margin: 0; color: var(--text-main);">แก้ไขภาระงาน (${esc(assign.id)})</h3>
              <p style="font-size: 0.78rem; color: var(--text-secondary); margin: 2px 0 0 0;">ห้อง ${esc(assign.classroom || appState.activeClassroom)}</p>
            </div>
          </div>
          <button type="button" style="border: none; background: transparent; font-size: 1.3rem; cursor: pointer; color: var(--text-muted);" onclick="closeModal('${modalId}')">✕</button>
        </div>

        <div style="display: flex; flex-direction: column; gap: 0.85rem;">
          <div>
            <label class="form-label" style="font-size: 0.82rem; font-weight: 600; margin-bottom: 4px;">ชื่องาน / รายละเอียด</label>
            <input type="text" id="edit-assign-title" class="form-input" value="${esc(assign.title)}" />
          </div>

          <div>
            <label class="form-label" style="font-size: 0.82rem; font-weight: 600; margin-bottom: 4px;">ช่วงคะแนน (เชื่อมหน้าตัดเกรด)</label>
            <select id="edit-assign-period" class="form-input">
              <option value="pre" ${curPeriod === 'pre' ? 'selected' : ''}>🌤️ คะแนนเก็บก่อนกลางภาค</option>
              <option value="post" ${curPeriod === 'post' ? 'selected' : ''}>🌅 คะแนนเก็บหลังกลางภาค</option>
            </select>
          </div>

          <div style="display: grid; grid-template-columns: 1fr 1fr; gap: 0.6rem;">
            <div>
              <label class="form-label" style="font-size: 0.82rem; font-weight: 600; margin-bottom: 4px;">คะแนนเต็ม</label>
              <input type="number" id="edit-assign-score" class="form-input" value="${assign.fullScore || 5}" min="1" max="100" />
            </div>
            <div>
              <label class="form-label" style="font-size: 0.82rem; font-weight: 600; margin-bottom: 4px;">กำหนดส่ง</label>
              <input type="date" id="edit-assign-date" class="form-input" value="${esc(assign.dueDate || '')}" />
            </div>
          </div>
        </div>

        <div style="display: flex; justify-content: flex-end; gap: 0.5rem; margin-top: 1.25rem; border-top: 1px solid var(--border-light); padding-top: 0.75rem;">
          <button type="button" class="btn btn-secondary" onclick="closeModal('${modalId}')">ยกเลิก</button>
          <button type="button" class="btn btn-primary" onclick="handleSaveEditAssignment('${escJsStr(assign.id)}')">💾 บันทึกการแก้ไข</button>
        </div>
      </div>
    </div>
  `;

  document.body.insertAdjacentHTML('beforeend', modalHtml);
}

function handleSaveEditAssignment(assignmentId) {
  const assign = (appState.assignments || []).find(a => a.id === assignmentId);
  if (!assign) return;

  const newTitle = document.getElementById('edit-assign-title')?.value.trim();
  const newScore = parseInt(document.getElementById('edit-assign-score')?.value, 10) || 5;
  const newDate = document.getElementById('edit-assign-date')?.value || '';
  const newPeriod = (document.getElementById('edit-assign-period')?.value === 'post') ? 'post' : 'pre';

  if (!newTitle) {
    showToast('⚠️ กรุณาระบุชื่องาน');
    return;
  }

  assign.title = newTitle;
  assign.fullScore = newScore;
  assign.dueDate = newDate;
  assign.period = newPeriod;
  syncAssignmentPeriodSettings();

  appState.isDirty = true;
  saveLocalState();
  closeModal('edit-assignment-modal');
  renderAssignments(document.getElementById('app-view-container'));
  showToast(`✓ แก้ไขภาระงาน ${assignmentId} (${newPeriod === 'post' ? 'หลังกลางภาค' : 'ก่อนกลางภาค'}) เรียบร้อยแล้ว`);

  pushFullStateToBackend().catch(err => {
    console.error('Error syncing after assignment edit:', err);
  });
}

window.openEditAssignmentModal = openEditAssignmentModal;
window.handleSaveEditAssignment = handleSaveEditAssignment;

// ----------------- View: Settings -----------------
function renderSettings(container) {
  const currentTheme = localStorage.getItem('smartgrade_theme') || 'matcha';

  container.innerHTML = `
    <div class="card settings-card-container" style="max-width: 720px; margin: 0 auto;">
      <h2 class="card-title" style="margin-bottom: 1.25rem;">การตั้งค่าโรงเรียน & ${(appState.settings.subjects || []).length} รายวิชา</h2>

      <!-- ธีมและสีสันของระบบ (Theme - Compact Swatch Picker) -->
      <div class="cfg-theme-card">
        <div class="cfg-theme-header">
          <span class="cfg-theme-title">🎨 ธีมระบบ</span>
          <span class="cfg-theme-active-badge">กำลังใช้: ${esc(getThemeMeta(currentTheme).icon)} ${esc(getThemeMeta(currentTheme).shortName)}</span>
        </div>
        <div class="cfg-theme-grid">
          ${APP_THEMES.map(t => `
            <button type="button"
                    class="cfg-theme-chip ${currentTheme === t.id ? 'is-active' : ''}"
                    onclick="setAppTheme('${t.id}')"
                    title="${esc(t.label)}">
              <span class="cfg-theme-swatch" aria-hidden="true">${t.swatches.map(c => `<span style="background:${c};"></span>`).join('')}</span>
              <span class="cfg-theme-name">${esc(t.shortName)}</span>
            </button>
          `).join('')}
        </div>
      </div>

      <!-- ข้อมูลโรงเรียนและครูผู้สอน (จัดเรียงบรรทัดเดียวกัน สวยงาม กระทัดรัด) -->
      <div class="cfg-school-header-block">
        <div class="cfg-inline-field">
          <label class="cfg-inline-label" for="cfg-school">ชื่อโรงเรียน</label>
          <input type="text" id="cfg-school" class="form-input cfg-inline-input" value="${esc(appState.settings.schoolName)}" placeholder="ระบุชื่อโรงเรียน" />
        </div>

        <div class="cfg-inline-row">
          <div class="cfg-inline-field cfg-inline-half">
            <label class="cfg-inline-label" for="cfg-term">ภาคเรียนที่</label>
            <input type="text" id="cfg-term" class="form-input cfg-inline-input" style="text-align: center; max-width: 65px;" value="${esc(appState.settings.term)}" placeholder="1 หรือ 2" />
          </div>
          <div class="cfg-inline-field cfg-inline-half">
            <label class="cfg-inline-label" for="cfg-year">ปีการศึกษา</label>
            <input type="text" id="cfg-year" class="form-input cfg-inline-input" style="text-align: center; max-width: 95px;" value="${esc(appState.settings.academicYear)}" placeholder="เช่น 2569" />
          </div>
        </div>

        <div class="cfg-inline-field">
          <label class="cfg-inline-label" for="cfg-teacher">ชื่อครูผู้สอน</label>
          <input type="text" id="cfg-teacher" class="form-input cfg-inline-input" value="${esc(appState.settings.teacherName)}" placeholder="ระบุชื่อคุณครูผู้สอน" />
        </div>
      </div>

      <!-- รายชื่อวิชา และการผูกห้องเรียนที่สอน -->
      <div style="margin-top: 1rem; border-top: 1px solid var(--border-light); padding-top: 1rem;">
        <div style="display: flex; justify-content: space-between; align-items: center; margin-bottom: 0.75rem; flex-wrap: wrap; gap: 0.5rem;">
          <div>
            <h4 style="font-size: 0.95rem; font-weight: 600; margin: 0;">📚 รายวิชา (${(appState.settings.subjects || []).length} วิชา) และห้องเรียนที่สอน</h4>
            <p style="font-size: 0.78rem; color: var(--text-secondary); margin-top: 2px;">
              แตะเลือกเฉพาะห้องที่คุณครูสอนในแต่ละวิชา (ระบบจะกรองห้องให้ตรงกับวิชานั้นๆ อัตโนมัติ)
            </p>
          </div>
          <div>
            <button type="button" class="btn btn-primary btn-sm" onclick="addNewSubjectModal()">
              ➕ เพิ่มวิชาใหม่
            </button>
          </div>
        </div>

        <div id="subject-list-config">
          ${(appState.settings.subjects || []).map((sub, idx) => {
            const assignedRooms = sortClassroomNames((sub.classrooms && Array.isArray(sub.classrooms)) ? sub.classrooms : []);

            return `
              <div class="cfg-subject-card" data-sub-idx="${idx}">
                <div style="display: flex; justify-content: space-between; align-items: center; margin-bottom: 0.45rem;">
                  <span style="font-size: 0.8rem; font-weight: 700; color: var(--primary);">วิชาที่ ${idx + 1}</span>
                  ${appState.settings.subjects.length > 1 ? `
                    <button type="button" class="btn-text-action" style="color: #DC2626; font-size: 0.76rem;" onclick="deleteSubject(${idx})">
                      🗑️ ลบวิชา
                    </button>
                  ` : ''}
                </div>
                <div class="cfg-sub-top-row">
                  <div class="cfg-sub-code-col">
                    <label class="form-label" style="font-size: 0.78rem; margin-bottom: 2px; font-weight: 600;">รหัสวิชา</label>
                    <input type="text" class="form-input cfg-sub-code" value="${esc(sub.code)}" placeholder="เช่น ส31101" />
                  </div>
                  <div class="cfg-sub-name-col">
                    <label class="form-label" style="font-size: 0.78rem; margin-bottom: 2px; font-weight: 600;">ชื่อรายวิชา</label>
                    <input type="text" class="form-input cfg-sub-name" value="${esc(sub.name)}" placeholder="เช่น สังคมศึกษา 1 (ม.4)" />
                  </div>
                </div>

                <div class="cfg-sub-grading-row" style="display: flex; gap: 0.6rem; margin-top: 0.45rem; flex-wrap: wrap;">
                  <div style="flex: 1; min-width: 140px;">
                    <label class="form-label" style="font-size: 0.76rem; margin-bottom: 2px; font-weight: 600;">⚖️ สัดส่วนคะแนน</label>
                    <select class="form-input cfg-sub-ratio" style="padding: 0.35rem 0.5rem; font-size: 0.82rem;">
                      <option value="70/30" ${sub.ratio !== '80/20' ? 'selected' : ''}>70 / 30 (ทั่วไป)</option>
                      <option value="80/20" ${sub.ratio === '80/20' ? 'selected' : ''}>80 / 20 (ประวัติศาสตร์/สังคม)</option>
                    </select>
                  </div>
                  <div style="flex: 1; min-width: 140px;">
                    <label class="form-label" style="font-size: 0.76rem; margin-bottom: 2px; font-weight: 600;">➗ ตัวหารสอบปลายภาค</label>
                    <select class="form-input cfg-sub-div" style="padding: 0.35rem 0.5rem; font-size: 0.82rem;">
                      <option value="2" ${Number(sub.finalDivisor || 2) === 2 ? 'selected' : ''}>หาร 2 (ข้อเขียน ÷ 2)</option>
                      <option value="1" ${Number(sub.finalDivisor || 2) === 1 ? 'selected' : ''}>หาร 1 (ไม่หาร)</option>
                    </select>
                  </div>
                </div>

                <div class="cfg-sub-rooms-section">
                  <div class="cfg-sub-rooms-header" style="flex-wrap: wrap; gap: 0.5rem;">
                    <div class="cfg-sub-rooms-title">
                      <span>🏫 ห้องเรียนที่สอน:</span>
                      <span class="cfg-sub-room-badge ${assignedRooms.length === 0 ? 'badge-empty-warning' : ''}" id="cfg-sub-badge-${idx}">
                        ${assignedRooms.length} ห้อง
                      </span>
                    </div>
                    <div style="display: flex; gap: 0.45rem; align-items: center; flex-wrap: wrap;">
                      <button type="button" class="btn btn-primary btn-sm" onclick="openManageSubjectRoomsModal(${idx})" style="padding: 0.28rem 0.65rem; font-size: 0.78rem;">
                        ✏️ จัดการ/เพิ่มห้องที่สอน
                      </button>
                      ${assignedRooms.length > 0 ? `
                        <button type="button" class="btn-text-action" style="color: #DC2626; font-size: 0.75rem;" onclick="handleClearAllRoomsFromSubject(${idx})">
                          ✕ ล้างทั้งหมด
                        </button>
                      ` : ''}
                    </div>
                  </div>
                  
                  <div class="sub-room-chips-grid" id="cfg-room-chips-${idx}" style="min-height: 38px; align-items: center; margin-top: 0.35rem;">
                    ${assignedRooms.length === 0 ? `
                      <span style="font-size: 0.8rem; color: #DC2626; font-style: italic;">
                        ⚠️ ยังไม่มีห้องเรียนที่สอนในวิชานี้ (กดปุ่ม "✏️ จัดการ/เพิ่มห้องที่สอน" ด้านบน)
                      </span>
                    ` : assignedRooms.map(room => `
                      <span class="sub-taught-chip" data-room="${esc(room)}">
                        <span>✓ ${esc(room)}</span>
                        <span class="chip-del" onclick="removeRoomFromSubject(${idx}, '${escJsStr(room)}')">✕</span>
                      </span>
                    `).join('')}
                  </div>
                </div>
              </div>
            `;
          }).join('')}
        </div>
      </div>

      <div class="form-group" style="margin-top: 1rem; border-top: 1px solid var(--border-light); padding-top: 1rem;">
        <label class="form-label cfg-field-label">
          <span class="cfg-field-title">🌐 Google Apps Script Web App API URL</span>
          <span class="cfg-field-sub" style="color: #2563EB;">(ต้องลงท้ายด้วย /exec และสิทธิ์ "ทุกคน")</span>
        </label>
        <input type="text" id="cfg-gas-url" class="form-input" value="${esc(appState.settings.gasUrl)}" placeholder="https://script.google.com/macros/s/.../exec" />
        <div class="cfg-field-hint">
          💡 นำมาจาก: Apps Script &gt; การทำให้ใช้งานได้ &gt; จัดการการทำให้ใช้งานได้ &gt; คัดลอก "URL ของเว็บแอป"
        </div>
      </div>

      <div class="form-group" style="margin-top: 1rem; border-top: 1px solid var(--border-light); padding-top: 1rem;">
        <label class="form-label cfg-field-label">
          <span class="cfg-field-title">📊 ลิงก์ Google Sheets ของคุณครู</span>
          <span class="cfg-field-sub">(สำหรับกดเปิดชีทโดยตรง)</span>
        </label>
        <input type="text" id="cfg-sheet-url" class="form-input" value="${esc(appState.settings.spreadsheetUrl || '')}" placeholder="https://docs.google.com/spreadsheets/d/.../edit" />
        <div class="cfg-field-hint">
          💡 คัดลอกจากแถบที่อยู่ URL ของหน้า Google Sheets หรือใส่รหัสชีท (Sheet ID)
        </div>
      </div>

      <div class="form-group" style="margin-top: 1rem; border-top: 1px solid var(--border-light); padding-top: 1rem;">
        <label class="form-label cfg-field-label">
          <span class="cfg-field-title">🔒 รหัสความปลอดภัย (Security PIN)</span>
          <span class="cfg-field-sub">(ไม่บังคับ - ป้องกันบุคคลอื่นเข้าถึงชีท)</span>
        </label>
        <div style="display: flex; gap: 0.5rem;">
          <input type="password" id="cfg-token" class="form-input" value="${esc(appState.settings.apiToken || '')}" placeholder="ระบุ PIN หรือรหัสผ่านป้องกัน (เว้นว่างไว้หากไม่ใช้)" />
          <button type="button" class="btn btn-secondary btn-sm" onclick="toggleTokenVisibility()" style="white-space: nowrap;">👁️ แสดง</button>
        </div>
      </div>

      <!-- ส่วนที่ 1: ส่งข้อมูลขึ้นชีท (เว็บ ➔ ชีท) -->
      <div class="cfg-action-card cfg-action-card-upload">
        <div class="cfg-action-header">
          <h4 class="cfg-action-title">
            <span>⬆️</span> ส่งข้อมูลขึ้น Sheets (เว็บ ➔ ชีท)
          </h4>
          <p class="cfg-action-desc">
            ใช้เมื่อแก้ไขข้อมูลบนเว็บ แล้วต้องการนำขึ้นบันทึกลง Sheets
          </p>
        </div>

        <div class="cfg-action-grid">
          <div class="cfg-action-item">
            <button class="btn btn-primary cfg-action-btn" onclick="saveSettings()">
              💾 บันทึกการตั้งค่าหน้านี้
            </button>
            <div class="cfg-action-hint text-success-hint">
              <span class="cfg-safe-badge">✓ ปลอดภัย</span> บันทึกเฉพาะข้อมูลโรงเรียนและวิชา (ไม่แตะต้องคะแนน)
            </div>
          </div>

          <div class="cfg-action-item">
            <button class="btn btn-secondary cfg-action-btn" onclick="triggerManualSync()">
              ⬆️ สำรองคะแนนทั้งหมดขึ้นชีท
            </button>
            <div class="cfg-action-hint">
              บันทึกรายชื่อ งาน และคะแนนที่เพิ่งตรวจบนเว็บขึ้นชีททันที
            </div>
          </div>
        </div>

        <div class="cfg-action-footer">
          <button type="button" class="btn btn-secondary btn-sm cfg-clean-cache-btn" onclick="resetLocalAppCache()">
            🧹 ล้างแคชในเครื่องนี้
          </button>
          <span class="cfg-cache-note">(ล้างข้อมูลค้างในเครื่องนี้ ข้อมูลบนชีทไม่หาย)</span>
        </div>
      </div>

      <!-- ส่วนที่ 2: ดึงข้อมูลจากชีทลงหน้าเว็บ (ชีท ➔ เว็บ) -->
      <div class="cfg-action-card cfg-action-card-download">
        <div class="cfg-action-header">
          <h4 class="cfg-action-title text-emerald">
            <span>📥</span> ดึงข้อมูลจาก Sheets (ชีท ➔ หน้านี้)
          </h4>
          <p class="cfg-action-desc text-emerald-desc">
            ใช้เมื่อคุณครูแก้ไขข้อมูลในชีท หรือเปิดบนอุปกรณ์ใหม่ เพื่อดึงข้อมูลล่าสุดมาแสดงผล
          </p>
          <div class="cfg-safe-guard-note">
            🛡️ มีระบบตรวจจับอัตโนมัติ: หากมีคะแนนค้างในเครื่องจะแจ้งเตือนก่อนเสมอ
          </div>
        </div>

        <div class="cfg-action-grid" style="margin-top: 0.65rem;">
          <button class="btn btn-success cfg-action-btn cfg-pull-btn" onclick="pullFromGoogleSheets(true)">
            📥 ดึงข้อมูลจากชีทลงหน้าเว็บเดี๋ยวนี้
          </button>
        </div>
      </div>

      <!-- ส่วนที่ 3: ส่งออกหลักฐานผลการเรียนทั้งหมด (Excel .xlsx) -->
      <div class="cfg-action-card cfg-action-card-export">
        <div class="cfg-action-header">
          <h4 class="cfg-action-title cfg-export-title">
            <span>📊</span> ส่งออกหลักฐานผลการเรียนทั้งหมด (Excel .xlsx)
          </h4>
          <p class="cfg-action-desc">
            ส่งออกคะแนนและเกรดทุกรายวิชา ทุกห้อง รวมเป็นไฟล์ Excel (.xlsx) ไฟล์เดียว (ชีทสรุปภาพรวม + แยกชีทตามรายวิชา) สำหรับสำรองและเก็บเป็นหลักฐานตอนปิดภาคเรียน
          </p>
        </div>

        <div class="cfg-action-grid" style="margin-top: 0.65rem;">
          <div class="cfg-action-item">
            <button type="button" class="btn btn-primary cfg-action-btn cfg-export-xlsx-btn" onclick="exportAllGradesToExcel()">
              📊 ส่งออก Excel หลักฐานเกรดทั้งหมด (.xlsx)
            </button>
            <div class="cfg-action-hint">
              อ่านข้อมูลอย่างเดียว ไม่กระทบคะแนนเดิม • เปิดได้ทันทีใน Excel และ Google Sheets
            </div>
          </div>
        </div>
      </div>

      <!-- ส่วนที่ 4: สำรอง / กู้คืนไฟล์ JSON ในเครื่อง (ออฟไลน์ 1 คลิก) -->
      <div class="cfg-action-card cfg-action-card-backup">
        <div class="cfg-action-header">
          <h4 class="cfg-action-title cfg-backup-title">
            <span>💾</span> สำรอง / กู้คืนข้อมูลในเครื่อง (JSON)
          </h4>
          <p class="cfg-action-desc">
            ดาวน์โหลดข้อมูลทั้งหมดเก็บเป็นไฟล์สำรองในเครื่อง (ไม่รวม Security PIN เพื่อความปลอดภัย) และกู้คืนกลับได้ทุกเมื่อ รองรับทั้งไฟล์ที่ส่งออกจากปุ่มนี้และไฟล์ backup_latest.json
          </p>
        </div>

        <div class="cfg-action-grid" style="margin-top: 0.65rem;">
          <button type="button" class="btn btn-secondary cfg-action-btn" onclick="exportLocalJsonBackup()">
            💾 สำรองไฟล์ JSON
          </button>
          <button type="button" class="btn btn-secondary cfg-action-btn" onclick="document.getElementById('json-restore-file-input').click()">
            📂 กู้คืนจากไฟล์ JSON
          </button>
          <input type="file" id="json-restore-file-input" accept=".json,application/json" style="display: none;" onchange="handleJsonBackupFileSelect(this)">
        </div>
      </div>

      <div style="margin-top: 1.25rem; border-top: 1px solid var(--border-light); padding-top: 0.85rem; display: flex; justify-content: space-between; align-items: center;">
        <a href="javascript:void(0)" onclick="openSpreadsheetInGoogleDrive()" style="color: var(--primary); text-decoration: none; font-size: 0.85rem; font-weight: 500; cursor: pointer;">
          📊 เปิดดูชีทจริงใน Google Drive ↗
        </a>
      </div>
    </div>
  `;
}

async function openSpreadsheetInGoogleDrive() {
  const existingUrl = (appState.settings && appState.settings.spreadsheetUrl) ? appState.settings.spreadsheetUrl.trim() : '';
  if (existingUrl && isValidSpreadsheetUrl(existingUrl)) {
    window.open(existingUrl, '_blank', 'noopener,noreferrer');
    return;
  }

  if (!appState.settings || !appState.settings.gasUrl) {
    promptForSpreadsheetUrl();
    return;
  }

  showToast('⏳ กำลังดึงลิงก์ Google Sheets ของคุณครู...');
  const success = await pullFromGoogleSheets(true);
  const pulledUrl = (appState.settings && appState.settings.spreadsheetUrl) ? appState.settings.spreadsheetUrl.trim() : '';
  if (success && pulledUrl && isValidSpreadsheetUrl(pulledUrl)) {
    window.open(pulledUrl, '_blank', 'noopener,noreferrer');
  } else {
    promptForSpreadsheetUrl();
  }
}

function promptForSpreadsheetUrl() {
  const modalId = 'prompt-sheet-url-modal';
  closeModal(modalId);

  const modalHtml = `
    <div class="modal-overlay" id="${modalId}" style="z-index: 10500; display: flex; align-items: center; justify-content: center; padding: 1rem;">
      <div class="modal-card" style="max-width: 480px; width: 100%; padding: 1.5rem; background: var(--bg-card); border-radius: 16px; border: 1px solid var(--border-light); box-shadow: var(--shadow-lg);">
        <div style="display: flex; align-items: center; gap: 0.75rem; margin-bottom: 1rem;">
          <span style="font-size: 1.75rem;">📊</span>
          <div>
            <h3 style="font-size: 1.1rem; font-weight: 700; color: var(--text-main); margin: 0;">เปิดดูชีทจริงใน Google Drive</h3>
            <p style="font-size: 0.8rem; color: var(--text-muted); margin: 0.2rem 0 0 0;">วางลิงก์ Google Sheet ของคุณครูเพื่อเปิดดูและบันทึกไว้ในเครื่อง</p>
          </div>
        </div>
        
        <div style="margin-bottom: 1.25rem;">
          <label style="display: block; font-size: 0.85rem; font-weight: 600; color: var(--text-main); margin-bottom: 0.4rem;">
            ลิงก์ Google Sheets (Spreadsheet URL):
          </label>
          <input type="url" id="manual-sheet-url" class="form-control" placeholder="https://docs.google.com/spreadsheets/d/..." value="${esc(appState.settings.spreadsheetUrl || '')}" style="width: 100%; padding: 0.65rem 0.85rem; border-radius: 10px; border: 1px solid var(--border-light); font-size: 0.85rem; box-sizing: border-box;" />
          <p style="font-size: 0.75rem; color: var(--text-muted); margin: 0.4rem 0 0 0;">
            💡 สามารถคัดลอก URL จากแถบเบราว์เซอร์ของ Google Sheet มาวางได้เลยครับ
          </p>
        </div>

        <div style="display: flex; justify-content: flex-end; gap: 0.75rem;">
          <button class="btn btn-secondary" onclick="closeModal('${modalId}')">ยกเลิก</button>
          <button class="btn btn-primary" onclick="saveAndOpenSpreadsheetUrl('${modalId}')">
            🔗 บันทึกและเปิดชีทเดี๋ยวนี้
          </button>
        </div>
      </div>
    </div>
  `;
  document.body.insertAdjacentHTML('beforeend', modalHtml);
  setTimeout(() => {
    const inp = document.getElementById('manual-sheet-url');
    if (inp) inp.focus();
  }, 100);
}

function saveAndOpenSpreadsheetUrl(modalId) {
  const inp = document.getElementById('manual-sheet-url');
  const rawUrl = inp ? inp.value.trim() : '';
  const url = normalizeSpreadsheetUrl(rawUrl);
  if (!url) {
    showToast('⚠️ กรุณาระบุลิงก์ Google Sheet');
    return;
  }
  if (!isValidSpreadsheetUrl(url)) {
    showToast('⚠️ ลิงก์ไม่ถูกต้อง ต้องขึ้นต้นด้วย https://docs.google.com/spreadsheets/ เท่านั้น');
    return;
  }
  appState.settings.spreadsheetUrl = url;
  saveLocalState();
  closeModal(modalId);
  window.open(url, '_blank', 'noopener,noreferrer');
  showToast('✓ บันทึกลิงก์ Google Sheet เรียบร้อยแล้ว');
}

function toggleTokenVisibility() {
  const input = document.getElementById('cfg-token');
  if (!input) return;
  input.type = input.type === 'password' ? 'text' : 'password';
}

function openAddSubjectModal() {
  const modalId = 'add-subject-modal';
  closeModal(modalId);

  const commonLevels = ['ม.1', 'ม.2', 'ม.3', 'ม.4', 'ม.5', 'ม.6'];

  const modalHtml = `
    <div class="modal-overlay" id="${modalId}" style="z-index: 10500; display: flex; align-items: center; justify-content: center; padding: 1rem;">
      <div class="modal-content add-sub-modal-content" style="max-width: 540px; width: 100%; border-radius: var(--radius-lg); padding: 1.4rem; text-align: left; box-shadow: var(--shadow-lg); max-height: 90vh; overflow-y: auto;">
        
        <div style="display: flex; align-items: flex-start; justify-content: space-between; gap: 0.5rem; margin-bottom: 1rem; border-bottom: 1px solid var(--border-light); padding-bottom: 0.75rem;">
          <div style="display: flex; align-items: center; gap: 0.65rem;">
            <div style="width: 42px; height: 42px; border-radius: 50%; background: var(--primary-subtle); display: flex; align-items: center; justify-content: center; font-size: 1.35rem; flex-shrink: 0; border: 1px solid var(--primary-border);">
              📚
            </div>
            <div>
              <h3 style="font-size: 1.12rem; font-weight: 700; margin: 0; color: var(--text-main);">➕ เพิ่มรายวิชาใหม่</h3>
              <p style="font-size: 0.8rem; color: var(--text-secondary); margin: 2px 0 0 0;">กำหนดรหัสวิชา ชื่อวิชา และห้องเรียนที่สอน</p>
            </div>
          </div>
          <button type="button" style="border: none; background: transparent; font-size: 1.35rem; cursor: pointer; color: var(--text-muted); line-height: 1;" onclick="closeModal('${modalId}')">✕</button>
        </div>

        <div style="display: flex; flex-direction: column; gap: 0.85rem;">
          <!-- รหัสวิชาและชื่อวิชา -->
          <div style="display: grid; grid-template-columns: 140px 1fr; gap: 0.6rem;">
            <div>
              <label class="form-label" style="font-size: 0.82rem; font-weight: 600; margin-bottom: 3px;">รหัสวิชา <span style="color:#DC2626;">*</span></label>
              <input type="text" id="new-sub-code" class="form-input" placeholder="เช่น ส22101" style="font-weight: 600;" oninput="updateNewSubSummary()" />
            </div>
            <div>
              <label class="form-label" style="font-size: 0.82rem; font-weight: 600; margin-bottom: 3px;">ชื่อรายวิชา <span style="color:#DC2626;">*</span></label>
              <input type="text" id="new-sub-name" class="form-input" placeholder="เช่น สังคมศึกษา 3" oninput="updateNewSubSummary()" />
            </div>
          </div>

          <!-- เลือกระดับชั้นที่สอน -->
          <div>
            <label class="form-label" style="font-size: 0.82rem; font-weight: 600; margin-bottom: 4px;">
              🎓 ระดับชั้นที่สอน (แตะเพื่อเลือกระดับ):
            </label>
            <div style="display: flex; gap: 0.35rem; flex-wrap: wrap;" id="new-sub-level-pills">
              ${commonLevels.map((lvl) => `
                <button type="button" class="pill-btn ${lvl === 'ม.1' ? 'active' : ''}" style="font-size: 0.8rem; padding: 0.25rem 0.6rem;" onclick="selectNewSubLevel('${escJsStr(lvl)}', this)">
                  ${esc(lvl)}
                </button>
              `).join('')}
            </div>
            <input type="hidden" id="new-sub-selected-level" value="ม.1" />
          </div>

          <!-- รูปแบบการระบุห้องเรียนที่สอน -->
          <div style="background: var(--bg-subtle, #f8fafc); border: 1px solid var(--border-light); border-radius: var(--radius-md); padding: 0.85rem; margin-top: 0.2rem;">
            <div style="margin-bottom: 0.55rem;">
              <div style="font-size: 0.84rem; font-weight: 700; color: var(--text-main);">🏫 ห้องเรียนที่สอนในวิชานี้</div>
              <div style="font-size: 0.74rem; color: var(--primary); margin-top: 2px;">(จะเพิ่มเฉพาะในวิชานี้ ไม่กระทบวิชาอื่น)</div>
            </div>

            <div style="display: flex; flex-direction: column; gap: 0.45rem; margin-bottom: 0.75rem;">
              <label style="display: flex; align-items: center; gap: 0.45rem; cursor: pointer; font-size: 0.84rem; background: var(--bg-surface); padding: 0.45rem 0.65rem; border-radius: var(--radius-sm); border: 1px solid var(--border-light);">
                <input type="radio" name="new-sub-room-mode" value="batch" checked onchange="switchNewSubRoomMode('batch')" />
                <span><b>สร้างเป็นช่วงห้อง</b> <span style="font-size: 0.78rem; color: var(--text-secondary);">(เช่น ห้อง 1 ถึง 10)</span></span>
              </label>
              <label style="display: flex; align-items: center; gap: 0.45rem; cursor: pointer; font-size: 0.84rem; background: var(--bg-surface); padding: 0.45rem 0.65rem; border-radius: var(--radius-sm); border: 1px solid var(--border-light);">
                <input type="radio" name="new-sub-room-mode" value="custom" onchange="switchNewSubRoomMode('custom')" />
                <span><b>ระบุห้องเอง</b> <span style="font-size: 0.78rem; color: var(--text-secondary);">(เช่น ม.1/1 หรือ ม.2/1)</span></span>
              </label>
            </div>

            <!-- กล่องโหมดช่วงห้อง (Batch) -->
            <div id="new-sub-batch-box" style="display: flex; align-items: center; gap: 0.45rem; flex-wrap: wrap;">
              <span style="font-size: 0.85rem; font-weight: 600; color: var(--primary);" id="new-sub-prefix-label">ม.1</span>
              <span style="font-size: 0.82rem; color: var(--text-secondary);">ห้อง 1 ถึง</span>
              <input type="number" id="new-sub-count" class="form-input" value="2" min="1" max="50" style="width: 75px; text-align: center; padding: 0.35rem 0.5rem;" oninput="updateNewSubSummary()" />
              <span style="font-size: 0.82rem; color: var(--text-secondary);">ห้อง</span>
            </div>

            <!-- กล่องโหมดพิมพ์ระบุห้องเอง (Custom) -->
            <div id="new-sub-custom-box" style="display: none;">
              <input type="text" id="new-sub-custom-input" class="form-input" placeholder="พิมพ์ชื่อห้อง เช่น ม.1/1 หรือ ม.2/1, ม.2/3, ม.2/5" style="padding: 0.4rem 0.6rem; font-size: 0.85rem;" oninput="updateNewSubSummary()" />
              <span style="font-size: 0.75rem; color: var(--text-muted); display: block; margin-top: 3px;">(หากมีหลายห้อง ให้คั่นด้วยเครื่องหมายจุลภาค , เช่น ม.1/1, ม.1/2)</span>
            </div>

            <!-- ตัวอย่างห้องที่จะบันทึกให้เห็นทันที -->
            <div style="margin-top: 0.75rem; padding-top: 0.6rem; border-top: 1px dashed var(--border-light);">
              <div style="font-size: 0.78rem; color: var(--text-secondary); margin-bottom: 0.35rem; display: flex; justify-content: space-between;">
                <span>ตัวอย่างห้องที่จะบรรจุลงวิชานี้:</span>
                <b id="new-sub-room-count-badge" style="color: var(--primary);">11 ห้อง</b>
              </div>
              <div id="new-sub-preview-chips" style="display: flex; gap: 0.3rem; flex-wrap: wrap; max-height: 80px; overflow-y: auto;">
                <!-- dynamic chips preview -->
              </div>
            </div>
          </div>
        </div>

        <div style="display: flex; justify-content: flex-end; gap: 0.5rem; margin-top: 1.25rem; border-top: 1px solid var(--border-light); padding-top: 0.85rem;">
          <button type="button" class="btn btn-secondary" onclick="closeModal('${modalId}')">ยกเลิก</button>
          <button type="button" class="btn btn-primary" onclick="handleConfirmAddSubject()">
            ➕ สร้างรายวิชานี้ทันที
          </button>
        </div>

      </div>
    </div>
  `;

  document.body.insertAdjacentHTML('beforeend', modalHtml);
  updateNewSubSummary();
}

function selectNewSubLevel(lvl, btn) {
  const hidden = document.getElementById('new-sub-selected-level');
  if (hidden) hidden.value = lvl;
  const label = document.getElementById('new-sub-prefix-label');
  if (label) label.textContent = lvl;

  if (btn && btn.parentElement) {
    btn.parentElement.querySelectorAll('.pill-btn').forEach(b => b.classList.remove('active'));
    btn.classList.add('active');
  }

  updateNewSubSummary();
}

function switchNewSubRoomMode(mode) {
  const batchBox = document.getElementById('new-sub-batch-box');
  const customBox = document.getElementById('new-sub-custom-box');
  if (batchBox && customBox) {
    if (mode === 'batch') {
      batchBox.style.display = 'flex';
      customBox.style.display = 'none';
    } else {
      batchBox.style.display = 'none';
      customBox.style.display = 'block';
    }
  }
  updateNewSubSummary();
}

function getNewSubRoomsList() {
  const mode = document.querySelector('input[name="new-sub-room-mode"]:checked')?.value || 'batch';
  const lvl = document.getElementById('new-sub-selected-level')?.value || 'ม.4';
  const rooms = [];

  if (mode === 'batch') {
    const count = parseInt(document.getElementById('new-sub-count')?.value || '1', 10);
    if (!isNaN(count) && count > 0) {
      for (let i = 1; i <= Math.min(count, 50); i++) {
        rooms.push(`${lvl}/${i}`);
      }
    }
  } else {
    const raw = document.getElementById('new-sub-custom-input')?.value || '';
    const parts = raw.split(/[,;\n]+/).map(s => s.trim()).filter(Boolean);
    parts.forEach(p => {
      let r = p;
      if (/^\d+$/.test(r)) {
        r = `${lvl}/${r}`;
      } else if (!r.includes('/') && !r.startsWith('ม.') && !r.startsWith('ป.')) {
        r = `${lvl}/${r}`;
      }
      if (!rooms.includes(r)) rooms.push(r);
    });
  }
  return sortClassroomNames(rooms);
}

function updateNewSubSummary() {
  const rooms = getNewSubRoomsList();
  const countBadge = document.getElementById('new-sub-room-count-badge');
  const previewDiv = document.getElementById('new-sub-preview-chips');
  if (countBadge) countBadge.textContent = `${rooms.length} ห้อง`;
  if (previewDiv) {
    if (rooms.length === 0) {
      previewDiv.innerHTML = '<span style="font-size:0.75rem; color:#DC2626; font-style:italic;">⚠️ ยังไม่มีห้องเรียนที่เลือก (กรุณาระบุจำนวนหรือพิมพ์ห้อง)</span>';
    } else {
      previewDiv.innerHTML = rooms.map(r => `
        <span style="display:inline-block; font-size:0.75rem; background:var(--primary-subtle); color:var(--primary); padding:0.15rem 0.45rem; border-radius:12px; font-weight:600; border:1px solid var(--primary-border);">
          ${esc(r)}
        </span>
      `).join('');
    }
  }
}

function handleConfirmAddSubject() {
  const codeInput = document.getElementById('new-sub-code');
  const nameInput = document.getElementById('new-sub-name');
  const code = (codeInput?.value || '').trim();
  const name = (nameInput?.value || '').trim() || code;
  const rooms = getNewSubRoomsList();

  if (!code) {
    showToast('⚠️ กรุณาระบุรหัสวิชา');
    if (codeInput) codeInput.focus();
    return;
  }

  if (!appState.settings.subjects) appState.settings.subjects = [];
  if (appState.settings.subjects.some(s => s.code.toLowerCase() === code.toLowerCase())) {
    showToast(`⚠️ มีรหัสวิชา ${code} ในระบบแล้ว`);
    return;
  }

  if (rooms.length === 0) {
    showToast('⚠️ กรุณาระบุห้องเรียนที่สอนในวิชานี้อย่างน้อย 1 ห้อง');
    return;
  }

  appState.settings.subjects.push({
    code: code,
    name: name,
    ratio: '70/30',
    finalDivisor: 2,
    classrooms: [...rooms]
  });

  if (!appState.settings.classrooms) appState.settings.classrooms = [];
  rooms.forEach(r => {
    if (!appState.settings.classrooms.includes(r)) {
      appState.settings.classrooms.push(r);
    }
  });
  appState.settings.classrooms = sortClassroomNames(appState.settings.classrooms);

  appState.activeSubject = code;
  appState.activeClassroom = rooms[0];

  appState.isDirty = true;
  saveLocalState();
  closeModal('add-subject-modal');
  renderHeaderControls();
  renderSettings(document.getElementById('app-view-container'));
  showToast(`✓ เพิ่มวิชา ${code} (${rooms.length} ห้อง) สำเร็จเรียบร้อย`);
}

function deleteSubject(idx) {
  if (appState.settings.subjects.length <= 1) {
    showToast('⚠️ ระบบต้องมีรายวิชาอย่างน้อย 1 วิชา');
    return;
  }
  const sub = appState.settings.subjects[idx];
  showModernConfirm({
    title: 'ยืนยันลบรายวิชา?',
    subtitle: `คุณแน่ใจว่าต้องการลบวิชา "${sub.code} ${sub.name}" ออกจากการตั้งค่าหรือไม่?\n\n(หากเคยมีคะแนนบันทึกไว้ในชีท Google Sheets ข้อมูลเดิมจะยังคงอยู่ แต่ระบบจะไม่แสดงวิชานี้ในตัวเลือก)`,
    icon: '🗑️',
    iconBg: 'rgba(239, 68, 68, 0.12)',
    iconBorder: 'rgba(239, 68, 68, 0.25)',
    confirmText: '🗑️ ลบวิชา',
    confirmClass: 'btn-danger',
    cancelText: 'ยกเลิก',
    onConfirm: () => {
      createStateSnapshot('before_delete_subject_' + sub.code);
      appState.settings.subjects.splice(idx, 1);
      if (appState.activeSubject === sub.code) {
        appState.activeSubject = appState.settings.subjects[0].code;
      }
      appState.isDirty = true;
      saveLocalState();
      renderHeaderControls();
      renderSettings(document.getElementById('app-view-container'));
      showToast(`ลบวิชา ${sub.code} เรียบร้อยแล้ว (สำรองข้อมูลไว้แล้ว)`);
    }
  });
}

function openManageSubjectRoomsModal(subIdx) {
  const sub = appState.settings.subjects[subIdx];
  if (!sub) return;

  const modalId = 'manage-subject-rooms-modal';
  closeModal(modalId);

  const currentRooms = sortClassroomNames(sub.classrooms || []);
  const allMasterRooms = sortClassroomNames(appState.settings.classrooms || DEFAULT_CLASSROOMS);
  const otherRooms = allMasterRooms.filter(r => !currentRooms.includes(r));

  let defaultLevel = 'ม.4';
  if (currentRooms.length > 0) {
    const m = String(currentRooms[0]).match(/^(?:ม\.|ป\.|)([^\/\-]+)/);
    if (m) defaultLevel = m[0];
  } else if (sub.name || sub.code) {
    const m = String(sub.name + ' ' + sub.code).match(/ม\.\d/);
    if (m) defaultLevel = m[0];
  }

  // แสดงเฉพาะห้องที่มีระดับชั้นตรงกับวิชานี้เท่านั้น (ไม่แสดง ม.4 ในวิชา ม.5)
  const sameLevelOtherRooms = otherRooms.filter(r => r.startsWith(defaultLevel));

  const modalHtml = `
    <div class="modal-overlay" id="${modalId}" style="z-index: 10500; display: flex; align-items: center; justify-content: center; padding: 1rem;">
      <div class="modal-content" style="max-width: 520px; width: 100%; border-radius: var(--radius-lg); padding: 1.35rem 1.45rem; text-align: left; box-shadow: var(--shadow-lg); max-height: 90vh; overflow-y: auto;">
        
        <div style="display: flex; align-items: flex-start; justify-content: space-between; gap: 0.5rem; margin-bottom: 0.85rem; border-bottom: 1px solid var(--border-light); padding-bottom: 0.75rem;">
          <div style="display: flex; align-items: center; gap: 0.65rem;">
            <div style="width: 40px; height: 40px; border-radius: 50%; background: var(--primary-subtle); display: flex; align-items: center; justify-content: center; font-size: 1.25rem; flex-shrink: 0; border: 1px solid var(--primary-border);">
              🏫
            </div>
            <div>
              <h3 style="font-size: 1.08rem; font-weight: 700; margin: 0; color: var(--text-main);">
                จัดการห้องเรียน: ${esc(sub.code)}
              </h3>
              <p style="font-size: 0.78rem; color: var(--text-secondary); margin: 2px 0 0 0;">
                ${esc(sub.name)}
              </p>
            </div>
          </div>
          <button type="button" style="border: none; background: transparent; font-size: 1.35rem; cursor: pointer; color: var(--text-muted); line-height: 1;" onclick="closeModal('${modalId}')">✕</button>
        </div>

        <!-- รายการห้องปัจจุบันของวิชานี้ -->
        <div style="margin-bottom: 1rem;">
          <div style="display: flex; justify-content: space-between; align-items: center; margin-bottom: 0.4rem;">
            <span style="font-size: 0.82rem; font-weight: 600; color: var(--text-main);">
              ห้องเรียนในวิชานี้ปัจจุบัน (<span id="modal-sub-room-count">${currentRooms.length}</span> ห้อง):
            </span>
            ${currentRooms.length > 0 ? `
              <button type="button" class="btn-text-action" style="color: #DC2626; font-size: 0.75rem;" onclick="handleClearAllRoomsFromSubject(${subIdx})">
                ✕ ล้างห้องทั้งหมด
              </button>
            ` : ''}
          </div>
          <div id="modal-sub-current-rooms" class="sub-room-chips-grid" style="min-height: 36px; padding: 0.45rem; background: var(--bg-subtle, #f8fafc); border: 1px solid var(--border-light); border-radius: var(--radius-md);">
            ${currentRooms.length === 0 ? `
              <span style="font-size: 0.78rem; color: #DC2626; font-style: italic;">ยังไม่มีห้องเรียนในวิชานี้</span>
            ` : currentRooms.map(r => `
              <span class="sub-taught-chip" data-room="${esc(r)}">
                <span>✓ ${esc(r)}</span>
                <span class="chip-del" onclick="handleRemoveSingleRoomFromSubjectModal(${subIdx}, '${escJsStr(r)}')">✕</span>
              </span>
            `).join('')}
          </div>
        </div>

        <!-- ส่วนที่ 1: เพิ่มเป็นช่วงห้อง (Batch) -->
        <div style="background: var(--bg-subtle, #f8fafc); border: 1px solid var(--border-light); border-radius: var(--radius-md); padding: 0.75rem 0.85rem; margin-bottom: 0.85rem;">
          <div style="font-size: 0.82rem; font-weight: 700; color: var(--primary); margin-bottom: 0.4rem;">
            ⚡ เพิ่มเป็นช่วงห้องสำหรับวิชานี้
          </div>
          <div style="display: flex; gap: 0.4rem; align-items: center; flex-wrap: wrap;">
            <select id="modal-sub-batch-prefix" class="form-input" style="width: 85px; padding: 0.35rem 0.45rem; font-size: 0.82rem; font-weight: 600;" onchange="handleModalSubBatchPrefixChange(${subIdx}, this.value)">
              ${['ม.1','ม.2','ม.3','ม.4','ม.5','ม.6'].map(lvl => `
                <option value="${lvl}" ${lvl === defaultLevel ? 'selected' : ''}>${lvl}</option>
              `).join('')}
            </select>
            <span style="font-size: 0.8rem; color: var(--text-secondary);">ห้อง 1 ถึง</span>
            <input type="number" id="modal-sub-batch-count" class="form-input" value="2" min="1" max="50" style="width: 70px; text-align: center; padding: 0.35rem 0.45rem; font-size: 0.82rem;" />
            <span style="font-size: 0.8rem; color: var(--text-secondary);">ห้อง</span>
            <button type="button" class="btn btn-primary btn-sm" onclick="handleAddBatchRoomsToSubject(${subIdx})" style="padding: 0.35rem 0.75rem; font-size: 0.8rem; white-space: nowrap;">
              + เพิ่มชุดห้อง
            </button>
          </div>
        </div>

        <!-- ส่วนที่ 2: เพิ่มห้องเดี่ยว หรือพิมพ์ชื่อห้องเฉพาะ -->
        <div style="display: flex; gap: 0.4rem; margin-bottom: 0.85rem;">
          <input type="text" id="modal-sub-single-room" class="form-input" placeholder="หรือพิมพ์ชื่อห้อง เช่น ม.1/1 หรือ ม.1/EP" style="padding: 0.4rem 0.65rem; font-size: 0.82rem;" />
          <button type="button" class="btn btn-secondary btn-sm" onclick="handleAddSingleRoomToSubject(${subIdx})" style="padding: 0.4rem 0.75rem; font-size: 0.8rem; white-space: nowrap;">
            + เพิ่มห้องเดี่ยว
          </button>
        </div>

        <!-- ส่วนที่ 3: เลือกจากห้องเรียนระดับเดียวกันที่ยังไม่ได้เลือก (ถ้ามี) -->
        <div id="modal-sub-same-level-container" style="display: ${sameLevelOtherRooms.length > 0 ? 'block' : 'none'}; margin-top: 0.6rem; border-top: 1px dashed var(--border-light); padding-top: 0.6rem;">
          ${sameLevelOtherRooms.length > 0 ? `
            <div style="font-size: 0.78rem; color: var(--text-secondary); margin-bottom: 0.35rem;">
              หรือแตะเลือกจากห้องเรียนระดับ ${esc(defaultLevel)} ที่ยังไม่ได้เลือก:
            </div>
            <div style="display: flex; gap: 0.3rem; flex-wrap: wrap; max-height: 85px; overflow-y: auto;">
              ${sameLevelOtherRooms.map(r => `
                <button type="button" class="pill-btn" style="font-size: 0.75rem; padding: 0.2rem 0.5rem;" onclick="handleAddExistingRoomToSubject(${subIdx}, '${escJsStr(r)}')">
                  + ${esc(r)}
                </button>
              `).join('')}
            </div>
          ` : ''}
        </div>

        <div style="display: flex; justify-content: flex-end; margin-top: 1.15rem; border-top: 1px solid var(--border-light); padding-top: 0.75rem;">
          <button type="button" class="btn btn-primary" onclick="closeModal('${modalId}'); renderSettings(document.getElementById('app-view-container'));">
            ✓ เรียบร้อย / ปิดหน้าต่าง
          </button>
        </div>

      </div>
    </div>
  `;

  document.body.insertAdjacentHTML('beforeend', modalHtml);
}

function handleAddBatchRoomsToSubject(subIdx) {
  const sub = appState.settings.subjects[subIdx];
  if (!sub) return;
  const prefix = document.getElementById('modal-sub-batch-prefix')?.value || 'ม.4';
  const count = parseInt(document.getElementById('modal-sub-batch-count')?.value || '1', 10);
  if (isNaN(count) || count < 1) return;

  if (!sub.classrooms) sub.classrooms = [];
  if (!appState.settings.classrooms) appState.settings.classrooms = [];

  let addedCount = 0;
  for (let i = 1; i <= Math.min(count, 50); i++) {
    const room = `${prefix}/${i}`;
    if (!sub.classrooms.includes(room)) {
      sub.classrooms.push(room);
      addedCount++;
    }
    if (!appState.settings.classrooms.includes(room)) {
      appState.settings.classrooms.push(room);
    }
  }

  sub.classrooms = sortClassroomNames(sub.classrooms);
  appState.settings.classrooms = sortClassroomNames(appState.settings.classrooms);

  appState.isDirty = true;
  saveLocalState();
  renderHeaderControls();
  openManageSubjectRoomsModal(subIdx);
  showToast(`✓ เพิ่มห้อง ${prefix}/1 ถึง ${prefix}/${count} เข้าวิชา ${sub.code} เรียบร้อย`);
}

function handleAddSingleRoomToSubject(subIdx) {
  const sub = appState.settings.subjects[subIdx];
  if (!sub) return;
  const input = document.getElementById('modal-sub-single-room');
  const room = (input?.value || '').trim();
  if (!room) {
    showToast('⚠️ กรุณาระบุชื่อห้อง');
    return;
  }

  if (!sub.classrooms) sub.classrooms = [];
  if (sub.classrooms.includes(room)) {
    showToast(`⚠️ มีห้อง ${room} ในวิชานี้อยู่แล้ว`);
    return;
  }

  sub.classrooms.push(room);
  sub.classrooms = sortClassroomNames(sub.classrooms);

  if (!appState.settings.classrooms) appState.settings.classrooms = [];
  if (!appState.settings.classrooms.includes(room)) {
    appState.settings.classrooms.push(room);
    appState.settings.classrooms = sortClassroomNames(appState.settings.classrooms);
  }

  appState.isDirty = true;
  saveLocalState();
  renderHeaderControls();
  openManageSubjectRoomsModal(subIdx);
  showToast(`✓ เพิ่มห้อง ${room} เข้าวิชา ${sub.code} เรียบร้อย`);
}

function handleAddExistingRoomToSubject(subIdx, room) {
  const sub = appState.settings.subjects[subIdx];
  if (!sub) return;
  if (!sub.classrooms) sub.classrooms = [];
  if (sub.classrooms.includes(room)) return;

  sub.classrooms.push(room);
  sub.classrooms = sortClassroomNames(sub.classrooms);

  appState.isDirty = true;
  saveLocalState();
  renderHeaderControls();
  openManageSubjectRoomsModal(subIdx);
  showToast(`✓ เพิ่มห้อง ${room} เข้าวิชา ${sub.code} เรียบร้อย`);
}

function handleRemoveSingleRoomFromSubjectModal(subIdx, room) {
  removeRoomFromSubject(subIdx, room);
  openManageSubjectRoomsModal(subIdx);
}

function removeRoomFromSubject(subIdx, room) {
  const sub = appState.settings.subjects[subIdx];
  if (!sub || !sub.classrooms) return;

  sub.classrooms = sub.classrooms.filter(r => r !== room);
  appState.isDirty = true;
  saveLocalState();
  renderHeaderControls();

  const container = document.getElementById(`cfg-room-chips-${subIdx}`);
  if (container) {
    const chip = container.querySelector(`.sub-taught-chip[data-room="${room}"]`);
    if (chip) chip.remove();
    const remaining = container.querySelectorAll('.sub-taught-chip').length;
    const badge = document.getElementById(`cfg-sub-badge-${subIdx}`);
    if (badge) {
      badge.textContent = `${remaining} ห้อง`;
      if (remaining === 0) badge.classList.add('badge-empty-warning');
      else badge.classList.remove('badge-empty-warning');
    }
  }

  showToast(`ลบห้อง ${room} ออกจากวิชา ${sub.code} แล้ว`);
}

function handleClearAllRoomsFromSubject(subIdx) {
  const sub = appState.settings.subjects[subIdx];
  if (!sub) return;

  showModernConfirm({
    title: 'ล้างห้องเรียนทั้งหมด?',
    subtitle: `คุณแน่ใจว่าต้องการล้างห้องเรียนทั้งหมดในวิชา "${sub.code} ${sub.name}" หรือไม่?`,
    icon: '🗑️',
    confirmText: 'ล้างห้องทั้งหมด',
    confirmClass: 'btn-danger',
    onConfirm: () => {
      sub.classrooms = [];
      appState.isDirty = true;
      saveLocalState();
      renderHeaderControls();
      closeModal('manage-subject-rooms-modal');
      renderSettings(document.getElementById('app-view-container'));
      showToast(`ล้างห้องทั้งหมดในวิชา ${sub.code} เรียบร้อย`);
    }
  });
}

function normalizeGasUrl(raw) {
  if (!raw) return '';
  let url = String(raw).trim();

  // กรณีผู้ใช้วางแค่ Deployment ID (เช่น ขึ้นต้นด้วย AKfycb...)
  if (/^AKfycb[A-Za-z0-9_-]+$/.test(url)) {
    return `https://script.google.com/macros/s/${url}/exec`;
  }

  // กรณีใส่ URL ของ script.google.com
  if (url.includes('script.google.com/macros/s/')) {
    const parts = url.split('?');
    let base = parts[0].replace(/\/+$/, '');
    if (base.endsWith('/dev')) {
      base = base.replace(/\/dev$/, '/exec');
    } else if (base.endsWith('/edit')) {
      base = base.replace(/\/edit$/, '/exec');
    } else if (!base.endsWith('/exec')) {
      base = base + '/exec';
    }
    return base;
  }

  return url;
}

function normalizeSpreadsheetUrl(raw) {
  if (!raw) return '';
  let url = String(raw).trim();

  // กรณีใส่มาแค่ Sheet ID (ความยาว 30-65 ตัวอักษร ไม่มี slash หรือ http)
  if (/^[a-zA-Z0-9_-]{30,65}$/.test(url) && !url.startsWith('http')) {
    return `https://docs.google.com/spreadsheets/d/${url}/edit`;
  }

  // กรณีใส่ลิงก์ Google Sheets มาแบบมี path ต่อท้าย
  const match = url.match(/\/spreadsheets\/d\/([a-zA-Z0-9_-]{25,})/);
  if (match && match[1]) {
    return `https://docs.google.com/spreadsheets/d/${match[1]}/edit`;
  }

  return url;
}

function showGasTroubleshootModal(title = 'ไม่สามารถเชื่อมต่อกับ Google Sheets ได้', detailMessage = '') {
  const modalId = 'gas-troubleshoot-modal';
  closeModal(modalId);

  const modalHtml = `
    <div class="modal-overlay" id="${modalId}" style="z-index: 10600; display: flex; align-items: center; justify-content: center; padding: 1rem;">
      <div class="modal-card" style="max-width: 520px; width: 100%; padding: 1.5rem; background: var(--bg-card); border-radius: 16px; border: 1px solid var(--border-light); box-shadow: var(--shadow-lg); max-height: 90vh; overflow-y: auto;">
        <div style="display: flex; align-items: center; gap: 0.75rem; margin-bottom: 1rem;">
          <span style="font-size: 2rem;">⚠️</span>
          <div>
            <h3 style="font-size: 1.1rem; font-weight: 700; color: #DC2626; margin: 0;">${esc(title)}</h3>
            <p style="font-size: 0.8rem; color: var(--text-muted); margin: 0.2rem 0 0 0;">เบราว์เซอร์แจ้งเตือน CORS / Network Blocked จาก Google Apps Script</p>
          </div>
        </div>

        ${detailMessage ? `
          <div style="font-size: 0.82rem; color: #991B1B; background: #FEF2F2; padding: 0.5rem 0.75rem; border-radius: 8px; margin-bottom: 1rem; border: 1px solid #FEE2E2;">
            ${esc(detailMessage)}
          </div>
        ` : ''}

        <div style="background: #EFF6FF; border: 1px solid #BFDBFE; border-radius: 12px; padding: 0.85rem 1rem; margin-bottom: 1rem;">
          <div style="font-size: 0.82rem; font-weight: 700; color: #1D4ED8; margin-bottom: 0.25rem;">
            💡 ข้อมูลส่งลง Google Sheets แล้ว หรือเปิดแท็บใหม่ได้ แต่หน้าเว็บยังแจ้งเตือนบล็อก?
          </div>
          <div style="font-size: 0.78rem; color: #1E40AF; line-height: 1.5;">
            สาเหตุเกิดจาก <strong>Google Multi-Account Collision</strong> (เบราว์เซอร์ล็อกอินบัญชี Google ซ้อนกันหลายบัญชี) ทำให้ Google พยายามขอสิทธิ์ซ้ำซ้อนและถูกนโยบายความปลอดภัย CORS ของเบราว์เซอร์สกัดกั้น หรือการตั้งค่า Deploy ไม่ได้เลือก <strong>"ทุกคน" (Anyone)</strong>
          </div>
        </div>

        <div style="background: #F8FAFC; border: 1px solid #E2E8F0; border-radius: 12px; padding: 1rem; margin-bottom: 1.25rem;">
          <div style="font-size: 0.85rem; font-weight: 700; color: #1E293B; margin-bottom: 0.5rem;">
            🔍 สาเหตุหลักและวิธีแก้ไข:
          </div>
          <ol style="font-size: 0.82rem; color: #334155; line-height: 1.6; padding-left: 1.2rem; margin: 0;">
            <li style="margin-bottom: 0.5rem;">
              <strong>สิทธิ์การเข้าถึง (Who has access) - สำคัญที่สุด ⭐:</strong><br/>
              ในหน้า Apps Script ตอนกด <em>Deploy (การทำให้ใช้งานได้)</em> ต้องเลือก <strong>"ผู้มีสิทธิ์เข้าถึง (Who has access)"</strong> เป็น <span style="color: #2563EB; font-weight: 700;">"ทุกคน" (Anyone)</span> เท่านั้น
            </li>
            <li style="margin-bottom: 0.5rem;">
              <strong>ข้อจำกัดของอีเมลองค์กร/โรงเรียน (@thatphanom.ac.th) 🏫:</strong><br/>
              หากผู้ดูแลระบบ Google Workspace ของสถานศึกษาตั้งค่านโยบายห้ามแชร์ไฟล์หรือเว็บแอปสู่ภายนอก Google จะบล็อกและขึ้นว่า <strong>"ไม่พบเพจ (404)"</strong> โดยอัตโนมัติ<br/>
              <span style="color: #15803D; font-weight: 600;">👉 วิธีแก้ง่ายที่สุด:</span> ทำสำเนาชีทไปไว้ใน <strong>บัญชี Gmail ทั่วไป (@gmail.com)</strong> แล้วเปิดใช้งาน Apps Script จาก Gmail ทั่วไป จะผ่านฉลุย 100% ทันทีครับ
            </li>
            <li style="margin-bottom: 0.5rem;">
              <strong>การให้สิทธิ์ (Authorize access):</strong><br/>
              หาก Deploy ครั้งแรก ต้องกด <em>"ให้สิทธิ์การเข้าถึง"</em> &gt; เลือกอีเมล &gt; <em>ขั้นสูง (Advanced)</em> &gt; <em>ไปยัง ... (ไม่ปลอดภัย)</em> &gt; <em>อนุญาต (Allow)</em> ให้ครบ
            </li>
            <li style="margin-bottom: 0.5rem;">
              <strong>กรณีมีบัญชี Google ล็อกอินหลายบัญชีในเบราว์เซอร์:</strong><br/>
              หากเบราว์เซอร์มีการล็อกอินทั้งเมลส่วนตัวและเมลโรงเรียน ให้ลองเปิดหน้าเว็บใน <strong>โหมดไม่ระบุตัวตน (Incognito / InPrivate)</strong>
            </li>
            <li>
              <strong>รูปแบบลิงก์ Web App:</strong><br/>
              ต้องลงท้ายด้วย <code style="background: #E2E8F0; padding: 2px 4px; border-radius: 4px;">/exec</code> (ไม่ใช่ /edit หรือ /dev)
            </li>
          </ol>
        </div>

        <div style="display: flex; gap: 0.5rem; justify-content: space-between; align-items: center; flex-wrap: wrap;">
          <div style="display: flex; gap: 0.35rem; flex-wrap: wrap;">
            <button type="button" class="btn btn-secondary btn-sm" onclick="testOpenGasInNewTab('ping')">
              🔗 ทดสอบ Ping API
            </button>
            <button type="button" class="btn btn-secondary btn-sm" onclick="testOpenGasInNewTab('getInitialData')">
              📥 ทดสอบดึงข้อมูลจริง
            </button>
          </div>
          <button type="button" class="btn btn-primary" onclick="closeModal('${modalId}')">
            เข้าใจแล้ว ฉันจะไปตรวจสอบ
          </button>
        </div>
      </div>
    </div>
  `;

  document.body.insertAdjacentHTML('beforeend', modalHtml);
}

function testOpenGasInNewTab(action = 'ping') {
  const url = (appState.settings && appState.settings.gasUrl) ? appState.settings.gasUrl.trim() : '';
  if (!url) {
    showToast('ยังไม่ได้ระบุ Web App URL');
    return;
  }
  if (!isValidGasUrl(url)) {
    showToast('⚠️ Web App URL ไม่ถูกต้อง (ต้องเป็น https://script.google.com/macros/s/... เท่านั้น)');
    return;
  }
  const separator = url.includes('?') ? '&' : '?';
  const tokenParam = (action !== 'ping' && appState.settings.apiToken) ? `&token=${encodeURIComponent(appState.settings.apiToken)}` : '';
  const testUrl = `${url}${separator}action=${encodeURIComponent(action)}${tokenParam}`;
  window.open(testUrl, '_blank', 'noopener,noreferrer');
}

window.testOpenGasInNewTab = testOpenGasInNewTab;
window.showGasTroubleshootModal = showGasTroubleshootModal;

async function saveSettings() {
  const currentToken = appState.settings.apiToken || '';
  const inputToken = document.getElementById('cfg-token') ? document.getElementById('cfg-token').value.trim() : currentToken;

  const oldGasUrl = (appState.settings.gasUrl || '').trim();
  let rawGasUrl = document.getElementById('cfg-gas-url') ? document.getElementById('cfg-gas-url').value.trim() : oldGasUrl;
  let rawSheetUrl = document.getElementById('cfg-sheet-url') ? document.getElementById('cfg-sheet-url').value.trim() : (appState.settings.spreadsheetUrl || '');

  // ตรวจจับกรณีวางสลับช่องกัน
  if (rawGasUrl.includes('docs.google.com/spreadsheets') || (rawSheetUrl.includes('script.google.com') && !rawGasUrl.includes('script.google.com'))) {
    const temp = rawGasUrl;
    rawGasUrl = rawSheetUrl;
    rawSheetUrl = temp;
    showToast('🔄 สลับช่อง Web App และ Spreadsheet URL ให้อัตโนมัติ');
  }

  const inputGasUrl = normalizeGasUrl(rawGasUrl);
  const inputSheetUrl = normalizeSpreadsheetUrl(rawSheetUrl);

  if (inputGasUrl && !isValidGasUrl(inputGasUrl)) {
    showToast('⚠️ Web App URL ไม่ถูกต้อง ต้องขึ้นต้นด้วย https://script.google.com/macros/s/ เท่านั้น');
    return;
  }
  if (inputSheetUrl && !isValidSpreadsheetUrl(inputSheetUrl)) {
    showToast('⚠️ Spreadsheet URL ไม่ถูกต้อง ต้องขึ้นต้นด้วย https://docs.google.com/spreadsheets/ เท่านั้น');
    return;
  }

  // อัปเดตกลับไปที่ช่อง Input บนหน้าจอทันที
  if (document.getElementById('cfg-gas-url')) document.getElementById('cfg-gas-url').value = inputGasUrl;
  if (document.getElementById('cfg-sheet-url')) document.getElementById('cfg-sheet-url').value = inputSheetUrl;

  if (inputSheetUrl) {
    appState.settings.spreadsheetUrl = inputSheetUrl;
  }

  const isNewUrl = inputGasUrl && (inputGasUrl !== oldGasUrl);

  // หากมีการเปลี่ยน Web App URL ให้สลับไปเชื่อมต่อชีทใหม่และดึงข้อมูลจากชีทใหม่ทันที (ไม่เขียนทับชีทใหม่ด้วยข้อมูลเก่าในเครื่อง)
  if (isNewUrl) {
    appState.settings.gasUrl = inputGasUrl;
    appState.settings.apiToken = inputToken;
    appState.isDirty = false;
    saveLocalState(true);
    renderHeaderControls();
    showToast('🔗 กำลังเชื่อมต่อไปยังชีทใหม่ และดึงข้อมูลจริงลงเครื่อง...');
    const ok = await pullFromGoogleSheets(true);
    if (ok) {
      showToast('✓ เชื่อมต่อชีทใหม่และดึงข้อมูลสำเร็จ');
    }
    return;
  }

  appState.settings.schoolName = document.getElementById('cfg-school').value;
  appState.settings.term = document.getElementById('cfg-term').value;
  appState.settings.academicYear = document.getElementById('cfg-year').value;
  appState.settings.teacherName = document.getElementById('cfg-teacher').value;
  appState.settings.gasUrl = inputGasUrl || DEFAULT_GAS_URL;
  appState.settings.apiToken = inputToken;

  const subCards = document.querySelectorAll('.cfg-subject-card');
  const newSubs = [];
  const seenCodes = new Set();
  let renamedActiveTo = '';
  let validationError = '';

  subCards.forEach((card, idx) => {
    const code = card.querySelector('.cfg-sub-code').value.trim();
    const name = card.querySelector('.cfg-sub-name').value.trim();
    const chipRooms = Array.from(card.querySelectorAll('.sub-taught-chip')).map(el => el.getAttribute('data-room')).filter(Boolean);
    const oldSub = (appState.settings.subjects && appState.settings.subjects[idx]) || null;
    const existingSubRooms = (oldSub && oldSub.classrooms) || [];
    const rooms = chipRooms.length > 0 ? chipRooms : existingSubRooms;

    const ratioEl = card.querySelector('.cfg-sub-ratio');
    const ratio = ratioEl ? ratioEl.value : ((oldSub && oldSub.ratio) || '70/30');
    const divEl = card.querySelector('.cfg-sub-div');
    const finalDivisor = divEl ? Number(divEl.value) : ((oldSub && oldSub.finalDivisor) || 2);

    if (code) {
      const codeKey = code.toLowerCase();
      if (seenCodes.has(codeKey) && !validationError) {
        validationError = `พบรหัสวิชาซ้ำกัน ("${code}") กรุณาตรวจสอบรหัสวิชาแต่ละรายการ`;
      }
      seenCodes.add(codeKey);

      if (oldSub && oldSub.code && oldSub.code !== code && !validationError) {
        const oldCode = oldSub.code;
        const oldPrefix = oldCode + '_';
        const hasAssignments = (appState.assignments || []).some(a => a && a.subject === oldCode);
        const hasGradebook = Object.keys(appState.gradebook || {}).some(k => k.startsWith(oldPrefix));
        const hasBonus = Object.keys((appState.settings && appState.settings.bonusPoints) || {}).some(k => k.startsWith(oldPrefix));
        if (hasAssignments || hasGradebook || hasBonus) {
          validationError = `ไม่สามารถเปลี่ยนรหัสวิชา "${oldCode}" เป็น "${code}" โดยตรงได้ เพราะมีข้อมูลภาระงานหรือคะแนนผูกอยู่แล้ว (ป้องกันคะแนนหาย) กรุณาคงรหัส "${oldCode}" ไว้ และใช้ช่องแก้รหัสวิชาในหน้าต่าง "🚀 ส่งไป SGS" แทน`;
        } else if (appState.activeSubject === oldCode) {
          renamedActiveTo = code;
        }
      }

      if (rooms.length === 0 && !validationError) {
        validationError = `วิชา "${code} ${name}" ยังไม่ได้ระบุห้องเรียนที่สอน กรุณากดปุ่ม "✏️ จัดการ/เพิ่มห้องที่สอน" อย่างน้อย 1 ห้อง`;
      }
      newSubs.push({
        code: code,
        name: name,
        ratio: ratio,
        finalDivisor: finalDivisor,
        classrooms: sortClassroomNames(rooms)
      });
    }
  });

  if (validationError) {
    showModernAlert({
      title: 'ข้อมูลยังไม่ครบถ้วน',
      message: validationError,
      icon: '⚠️',
      buttonClass: 'btn-danger'
    });
    return;
  }

  if (newSubs.length > 0) appState.settings.subjects = newSubs;
  if (renamedActiveTo) appState.activeSubject = renamedActiveTo;

  // รวบรวมและจัดระเบียบ Master Classrooms ให้เหลือเฉพาะห้องที่สอนจริง + ห้องที่มีนักเรียน
  const activeRoomsSet = new Set();
  newSubs.forEach(s => (s.classrooms || []).forEach(r => activeRoomsSet.add(r)));
  (appState.students || []).forEach(st => { if (st.classroom) activeRoomsSet.add(st.classroom); });
  if (activeRoomsSet.size > 0) {
    appState.settings.classrooms = sortClassroomNames([...activeRoomsSet]);
  }

  // ตรวจสอบว่า activeClassroom ปัจจุบัน สอดคล้องกับวิชาที่กำลังเลือกอยู่หรือไม่
  const currentValid = getClassroomsForSubject(appState.activeSubject);
  if (!currentValid.includes(appState.activeClassroom)) {
    appState.activeClassroom = currentValid[0] || (appState.settings.classrooms && appState.settings.classrooms[0]) || '';
  }

  saveLocalState(true);
  renderHeaderControls();
  if (!appState.settings.gasUrl) {
    showToast('✓ บันทึกการตั้งค่าในเครื่องเรียบร้อยแล้ว (ยังไม่ได้เชื่อมต่อ Google Sheets)');
    return;
  }
  showToast('💾 กำลังบันทึกการตั้งค่าขึ้น Google Sheets...');
  const synced = await pushSettingsToBackend(currentToken, inputToken);
  if (synced) {
    showToast('✓ บันทึกการตั้งค่าลง Google Sheets สำเร็จเรียบร้อย (ไม่แตะต้องคะแนนและรายชื่อนักเรียน)');
  } else {
    showToast('⚠️ บันทึกการตั้งค่าในเครื่องแล้ว แต่ไม่สามารถส่งขึ้น Google Sheets ได้');
  }
}

function handleModalSubBatchPrefixChange(subIdx, prefix) {
  const sub = appState.settings.subjects[subIdx];
  if (!sub) return;
  const currentRooms = sub.classrooms || [];
  const allMasterRooms = sortClassroomNames(appState.settings.classrooms || DEFAULT_CLASSROOMS);
  const otherRooms = allMasterRooms.filter(r => !currentRooms.includes(r));
  const sameLevel = otherRooms.filter(r => r.startsWith(prefix));
  
  const container = document.getElementById('modal-sub-same-level-container');
  if (container) {
    if (sameLevel.length === 0) {
      container.innerHTML = '';
      container.style.display = 'none';
    } else {
      container.style.display = 'block';
      container.innerHTML = `
        <div style="font-size: 0.78rem; color: var(--text-secondary); margin-bottom: 0.35rem;">
          หรือแตะเลือกจากห้องเรียนระดับ ${esc(prefix)} ที่ยังไม่ได้เลือก:
        </div>
        <div style="display: flex; gap: 0.3rem; flex-wrap: wrap; max-height: 85px; overflow-y: auto;">
          ${sameLevel.map(r => `
            <button type="button" class="pill-btn" style="font-size: 0.75rem; padding: 0.2rem 0.5rem;" onclick="handleAddExistingRoomToSubject(${subIdx}, '${escJsStr(r)}')">
              + ${esc(r)}
            </button>
          `).join('')}
        </div>
      `;
    }
  }
}

window.handleModalSubBatchPrefixChange = handleModalSubBatchPrefixChange;
window.addNewSubjectModal = openAddSubjectModal;
window.openAddSubjectModal = openAddSubjectModal;
window.selectNewSubLevel = selectNewSubLevel;
window.switchNewSubRoomMode = switchNewSubRoomMode;
window.updateNewSubSummary = updateNewSubSummary;
window.handleConfirmAddSubject = handleConfirmAddSubject;
window.deleteSubject = deleteSubject;
window.openManageSubjectRoomsModal = openManageSubjectRoomsModal;
window.handleAddBatchRoomsToSubject = handleAddBatchRoomsToSubject;
window.handleAddSingleRoomToSubject = handleAddSingleRoomToSubject;
window.handleAddExistingRoomToSubject = handleAddExistingRoomToSubject;
window.handleRemoveSingleRoomFromSubjectModal = handleRemoveSingleRoomFromSubjectModal;
window.removeRoomFromSubject = removeRoomFromSubject;
window.handleClearAllRoomsFromSubject = handleClearAllRoomsFromSubject;
function resetLocalAppCache() {
  showModernConfirm({
    title: 'ล้างข้อมูลแคชในเครื่องนี้?',
    subtitle: 'ระบบจะล้างข้อมูลที่บันทึกค้างไว้ในเครื่องนี้ออกทั้งหมด และรีเซ็ตกลับเป็นค่าเริ่มต้นบริสุทธิ์ (ข้อมูลบน Google Sheet จะไม่ได้รับผลกระทบ)\n\nใช้เมื่อต้องการเริ่มต้นใหม่ หรือสลับชีทโดยไม่ให้ข้อมูลเก่าในเครื่องตามไปด้วย',
    icon: '🧹',
    confirmText: 'ล้างแคชเดี๋ยวนี้',
    confirmClass: 'btn-danger',
    onConfirm: () => {
      flushLocalState();
      localStorage.removeItem(STORAGE_KEY);
      showToast('✓ ล้างข้อมูลในเครื่องเรียบร้อย กำลังรีโหลด...');
      setTimeout(() => {
        window.location.reload();
      }, 400);
    }
  });
}
window.resetLocalAppCache = resetLocalAppCache;
window.saveSettings = saveSettings;

// ----------------- Cloud Restore: ดึงข้อมูลจริงจาก Google Sheets -----------------
async function pullFromGoogleSheets(isManual = false) {
  if (!appState.settings.gasUrl) {
    if (isManual) {
      showModernAlert({
        title: 'ยังไม่ได้ระบุ Web App URL',
        message: 'กรุณาระบุ Google Apps Script Web App URL ในหน้าตั้งค่าก่อนดึงข้อมูล',
        icon: '⚙️'
      });
    }
    return false;
  }

  // ป้องกันข้อมูลสูญหาย 100%: หากมีคะแนนหรือการแก้ไขในเครื่องที่ยังไม่ได้ส่งขึ้นชีท ให้ถามก่อนเสมอ!
  if (isManual && appState.isDirty) {
    showModernConfirm({
      title: '⚠️ มีคะแนน/ข้อมูลใหม่ที่ยังไม่ได้ส่งขึ้นชีท!',
      subtitle: 'คุณครูมีการแก้ไขคะแนนหรือรายชื่อในเครื่องนี้ที่ยังไม่ได้ส่งขึ้น Google Sheets\n\nหากดึงข้อมูลจากชีทตอนนี้ คะแนนที่เพิ่งพิมพ์ในหน้านี้จะถูกแทนที่ด้วยข้อมูลจากชีท คุณครูต้องการให้ระบบทำอย่างไร?',
      icon: '🛡️',
      confirmText: '⬆️ ส่งคะแนนขึ้นชีทก่อน แล้วค่อยดึง',
      confirmClass: 'btn-primary',
      cancelText: '📥 ดึงจากชีททับเลย (ไม่เอาในเครื่อง)',
      onConfirm: async () => {
        showToast('⏳ กำลังสำรองคะแนนขึ้น Google Sheets...');
        try {
          await pushFullStateToBackend();
          showToast('✓ ส่งคะแนนขึ้นชีทแล้ว กำลังดึงข้อมูลล่าสุด...');
        } catch (e) {
          console.warn('Backup push before pull failed:', e);
          showToast('⚠️ ส่งคะแนนสำรองขึ้นชีทไม่สำเร็จ ยกเลิกการดึงข้อมูลเพื่อป้องกันข้อมูลสูญหาย');
          return;
        }
        await continuePullFromGoogleSheets(true);
      },
      onCancel: async () => {
        await continuePullFromGoogleSheets(true);
      }
    });
    return false;
  }

  return await continuePullFromGoogleSheets(isManual);
}

/**
 * ฟังก์ชันกลางสำหรับเรียก Google Apps Script Web App
 * บังคับใช้ mode: 'cors', credentials: 'omit', redirect: 'follow'
 * เพื่อป้องกันปัญหา Google Multi-Account Cookie Confusion ที่ทำให้เกิด TypeError: Failed to fetch
 */
async function gasFetch(url, options = {}) {
  if (!isValidGasUrl(url)) {
    throw new Error('Web App URL ไม่ถูกต้อง (อนุญาตเฉพาะ https://script.google.com/macros/s/... หรือ https://script.googleusercontent.com/...)');
  }
  const defaults = {
    mode: 'cors',
    credentials: 'omit',
    redirect: 'follow',
    cache: 'no-store'
  };
  return await fetch(url, { ...defaults, ...options });
}

/**
 * ฟังก์ชันกลางสำหรับส่งข้อมูลแบบ POST ไปยัง Google Apps Script พร้อมตรวจสอบ HTTP status, JSON และ json.success
 * รองรับกรณี GAS คืนหน้า HTML error อย่างปลอดภัยเพื่อไม่ให้เกิด Silent Sync Failure
 */
async function gasPostJson(url, payload) {
  let res;
  try {
    res = await gasFetch(url, {
      method: 'POST',
      headers: { 'Content-Type': 'text/plain;charset=utf-8' },
      body: JSON.stringify(payload)
    });
  } catch (netErr) {
    throw new Error(`เบราว์เซอร์ถูกบล็อกการเชื่อมต่อ (${netErr.name || 'CORS Error'}: ${netErr.message || 'Failed to fetch'})`);
  }

  if (!res.ok) {
    throw new Error(`Google Apps Script ส่งรหัสข้อผิดพลาด HTTP ${res.status}: ${res.statusText}`);
  }

  const rawText = await res.text();
  let json;
  try {
    json = JSON.parse(rawText);
  } catch (parseErr) {
    if (rawText.includes('ไม่พบเพจ') || rawText.includes('Page Not Found') || rawText.includes('404')) {
      throw new Error('Google แจ้งเตือน "ไม่พบเพจ (HTTP 404)": URL ไม่ถูกต้อง หรือนโยบายอีเมลโรงเรียน/องค์กรบล็อกการเปิดเผยเว็บแอปภายนอก');
    }
    throw new Error(`Google ส่งผลลัพธ์เป็นหน้า HTML แทนที่จะเป็น JSON: "${rawText.slice(0, 80).replace(/\s+/g, ' ')}..."`);
  }

  if (!json || !json.success) {
    throw new Error((json && (json.error || json.message)) || 'Google Apps Script ปฏิเสธคำขอ');
  }

  return json;
}

/**
 * Fallback แบบ JSONP ผ่านแท็ก <script>
 * ทำงานได้ 100% แม้เบราว์เซอร์จะบล็อก CORS หรือมีบัญชี Google ซ้อนกันหลายบัญชี
 */
function fetchGasJsonp(url, timeoutMs = 15000) {
  if (!isValidGasUrl(url)) {
    return Promise.reject(new Error('Web App URL ไม่ถูกต้อง (อนุญาตเฉพาะ https://script.google.com/macros/s/... หรือ https://script.googleusercontent.com/...)'));
  }
  return new Promise((resolve, reject) => {
    const cbName = 'gas_cb_' + Date.now() + '_' + Math.floor(Math.random() * 100000);
    const script = document.createElement('script');
    let timer = null;

    function cleanup() {
      if (timer) clearTimeout(timer);
      try { delete window[cbName]; } catch (e) { window[cbName] = undefined; }
      if (script.parentNode) script.parentNode.removeChild(script);
    }

    timer = setTimeout(() => {
      cleanup();
      reject(new Error('การเชื่อมต่อแบบ JSONP หมดเวลา (Timeout 15s)'));
    }, timeoutMs);

    window[cbName] = function(data) {
      cleanup();
      resolve(data);
    };

    script.onerror = function() {
      cleanup();
      reject(new Error('ไม่สามารถโหลดสคริปต์ผ่าน JSONP ได้ (Script Load Error)'));
    };

    const separator = url.includes('?') ? '&' : '?';
    script.src = `${url}${separator}callback=${cbName}&_t=${Date.now()}`;
    document.head.appendChild(script);
  });
}

async function continuePullFromGoogleSheets(isManual) {

  if (isManual) {
    showToast('⏳ กำลังดึงข้อมูลล่าสุดจาก Google Sheets...');
  }
  updateSyncIndicator('syncing');

  try {
    const baseGasUrl = (appState.settings.gasUrl || '').trim();
    if (!isValidGasUrl(baseGasUrl)) {
      throw new Error('Web App URL ไม่ถูกต้อง (ต้องเป็น https://script.google.com/macros/s/... เท่านั้น)');
    }
    const tokenParam = appState.settings.apiToken ? `&token=${encodeURIComponent(appState.settings.apiToken)}` : '';
    const separator = baseGasUrl.includes('?') ? '&' : '?';
    const fetchUrl = `${baseGasUrl}${separator}action=getInitialData${tokenParam}`;

    let json = null;

    // 1. ลองดึงข้อมูลด้วย POST ก่อน (ส่ง token ใน JSON body ปลอดภัยกว่า query string)
    try {
      json = await gasPostJson(baseGasUrl, {
        action: 'getInitialData',
        token: appState.settings.apiToken || ''
      });
    } catch (postErr) {
      const postMsg = String((postErr && postErr.message) || '');
      if (/Unauthorized|รหัสความปลอดภัย|รหัสผ่าน|ยังไม่ได้รับอนุญาต|สิทธิ์การใช้งาน|License|หมดอายุ/i.test(postMsg)) {
        throw postErr;
      }
      console.warn('[Sync Info] POST getInitialData unavailable or failed, falling back to GET:', postMsg);
      // 2. Fallback ไปใช้ GET (gasFetch -> JSONP) เพื่อรองรับชีท GAS เวอร์ชันเก่าของครูท่านอื่น 100%
      try {
        const res = await gasFetch(fetchUrl, { method: 'GET' });
        if (!res.ok) {
          throw new Error(`Google Apps Script ส่งรหัสข้อผิดพลาด HTTP ${res.status}: ${res.statusText}`);
        }
        const rawText = await res.text();
        try {
          json = JSON.parse(rawText);
        } catch (parseErr) {
          if (rawText.includes('ไม่พบเพจ') || rawText.includes('Page Not Found') || rawText.includes('404')) {
            throw new Error('Google แจ้งเตือน "ไม่พบเพจ (HTTP 404)": URL ไม่ถูกต้อง หรือนโยบายอีเมลโรงเรียน/องค์กรบล็อกการเปิดเผยเว็บแอปภายนอก');
          }
          throw new Error(`Google ส่งผลลัพธ์เป็นหน้าเว็บ HTML แทนที่จะเป็นข้อมูล JSON: "${rawText.slice(0, 80).replace(/\s+/g, ' ')}..."`);
        }
      } catch (fetchErr) {
        console.warn('[Sync Warning] gasFetch failed, attempting JSONP fallback...', fetchErr);
        // 3. หาก fetch ล้มเหลวจาก CORS / Multi-Account bug ให้ Fallback ไปใช้ JSONP อัตโนมัติทันที!
        try {
          showToast('🔄 กำลังสลับไปใช้ช่องทางสำรอง (JSONP) เพื่อทะลุการบล็อก CORS...');
          json = await fetchGasJsonp(fetchUrl);
          console.log('[Sync Success] JSONP fallback succeeded!');
        } catch (jsonpErr) {
          console.error('[Sync Error] POST, GET gasFetch, and JSONP all failed:', postErr, fetchErr, jsonpErr);
          throw new Error(`เบราว์เซอร์ถูกบล็อกการเชื่อมต่อ (${fetchErr.name || 'CORS Error'}: ${fetchErr.message || 'Failed to fetch'})`);
        }
      }
    }

    if (!json || !json.success) {
      throw new Error((json && (json.error || json.message)) || 'Google Apps Script ปฏิเสธคำขอ');
    }

    if (json.data) {
      const data = json.data;
      
      if (Array.isArray(data.students)) {
        appState.students = data.students;
      }
      if (Array.isArray(data.assignments)) {
        appState.assignments = data.assignments;
      }
      if (data.submissions) {
        appState.submissions = data.submissions;
      }
      if (data.gradebook && Array.isArray(data.gradebook)) {
        appState.gradebook = {}; // เคลียร์ขยะเก่าในเครื่องทิ้งทั้งหมด แทนที่ด้วยข้อมูลบริสุทธิ์จากชีท
        data.gradebook.forEach(record => {
          const key = (record.subject || '') + '_' + (record.classroom || '') + '_' + (record.studentId || '');
          appState.gradebook[key] = record;
        });
      }
      if (data.settings && data.settings.classrooms && Array.isArray(data.settings.classrooms) && data.settings.classrooms.length > 0) {
        appState.settings.classrooms = data.settings.classrooms;
      } else if (data.classes && data.classes.length > 0) {
        appState.settings.classrooms = data.classes;
      }
      if (data.settings && data.settings.subjects && Array.isArray(data.settings.subjects) && data.settings.subjects.length > 0) {
        appState.settings.subjects = data.settings.subjects;
      } else if (data.subjects && data.subjects.length > 0) {
        appState.settings.subjects = data.subjects;
      }
      if (data.settings) {
        if (data.settings.spreadsheetUrl && isValidSpreadsheetUrl(data.settings.spreadsheetUrl)) {
          appState.settings.spreadsheetUrl = data.settings.spreadsheetUrl;
        }
        if (data.settings.schoolName !== undefined) appState.settings.schoolName = data.settings.schoolName;
        if (data.settings.teacherName !== undefined) appState.settings.teacherName = data.settings.teacherName;
        if (data.settings.academicYear !== undefined) appState.settings.academicYear = data.settings.academicYear;
        if (data.settings.term !== undefined) appState.settings.term = data.settings.term;
        if (data.settings.assignmentPeriods !== undefined) {
          let periodsObj = data.settings.assignmentPeriods;
          if (typeof periodsObj === 'string') {
            try { periodsObj = JSON.parse(periodsObj); } catch (e) { periodsObj = {}; }
          }
          if (periodsObj && typeof periodsObj === 'object' && !Array.isArray(periodsObj)) {
            appState.settings.assignmentPeriods = periodsObj;
          }
        }
        if (data.settings.bonusPoints !== undefined) {
          let bonusObj = data.settings.bonusPoints;
          if (typeof bonusObj === 'string') {
            try { bonusObj = JSON.parse(bonusObj); } catch (e) { bonusObj = null; }
          }
          if (bonusObj && typeof bonusObj === 'object' && !Array.isArray(bonusObj)) {
            appState.settings.bonusPoints = bonusObj;
            // อัปเดต bonusPost/sumPost ของ record ที่ดึงมาทันทีให้ตรงกับข้อมูลคะแนนพิเศษล่าสุด
            if (appState.gradebook && typeof appState.gradebook === 'object') {
              Object.keys(appState.gradebook).forEach(k => {
                const rec = appState.gradebook[k];
                if (!rec) return;
                const liveBonus = getStudentBonusTotal(rec.subject, rec.classroom, rec.studentId);
                if ((Number(rec.bonusPost) || 0) !== liveBonus) {
                  appState.gradebook[k] = calculateGradeRecord(rec);
                }
              });
            }
          }
        }
      }
      if (Array.isArray(appState.assignments)) {
        appState.assignments = appState.assignments.map(a => ({
          ...a,
          period: getAssignmentPeriod(a)
        }));
      }

      // รวมห้องเรียนทั้งหมดที่พบจากนักเรียนและงานเข้าสู่ appState.settings.classrooms
      const discoveredRooms = new Set(Array.isArray(appState.settings.classrooms) ? appState.settings.classrooms : DEFAULT_CLASSROOMS);
      if (Array.isArray(appState.students)) {
        appState.students.forEach(s => {
          if (s.classroom && String(s.classroom).trim()) discoveredRooms.add(String(s.classroom).trim());
        });
      }
      if (Array.isArray(appState.assignments)) {
        appState.assignments.forEach(a => {
          if (a.classroom && String(a.classroom).trim()) discoveredRooms.add(String(a.classroom).trim());
        });
      }
      if (discoveredRooms.size > 0) {
        appState.settings.classrooms = sortClassroomNames(Array.from(discoveredRooms));
      }

      // ตรวจสอบความถูกต้องของ activeClassroom กับวิชาที่เลือก
      const validRooms = getClassroomsForSubject(appState.activeSubject);
      if (!validRooms.includes(appState.activeClassroom)) {
        appState.activeClassroom = validRooms[0] || (appState.settings.classrooms && appState.settings.classrooms[0]) || '';
      }

      // หากห้องเรียนปัจจุบันไม่มีนักเรียน แต่ห้องอื่นในระบบมีนักเรียน ให้สลับไปห้องที่มีนักเรียนทันที
      const currentClassStudents = appState.students.filter(s => s.classroom === appState.activeClassroom);
      if (currentClassStudents.length === 0 && appState.students.length > 0) {
        const roomWithStudents = appState.students.find(s => s.classroom && s.classroom.trim())?.classroom;
        if (roomWithStudents) {
          appState.activeClassroom = roomWithStudents;
        }
      }

      // ล้างข้อมูลผีและข้อมูลห้องที่ถูกลบออกจากเครื่องทันที
      purgeInvalidGradebookRecords();

      hasEverPulledFromBackend = true;
      appState.isDirty = false;
      dirtySlices.submissions = false;
      dirtySlices.gradebook = false;
      dirtySlices.full = false;
      pendingSyncType = null;
      saveLocalState(true);
      renderHeaderControls();
      renderApp();
      updateSyncIndicator('online');

      if (isManual) {
        if (appState.students.length === 0) {
          showToast(`✓ ดึงข้อมูลสำเร็จ: แต่ใน Google Sheets ยังไม่มีรายชื่อนักเรียน (0 คน, 0 งาน)`, 6000);
        } else {
          const roomList = [...new Set(appState.students.map(s => s.classroom))].filter(Boolean);
          showToast(`✓ ดึงข้อมูลสำเร็จ: พบนักเรียน ${appState.students.length} คน (${roomList.join(', ')}), ${appState.assignments.length} งาน`);
        }
      }
      return true;
    } else {
      throw new Error(json.error || json.message || 'Data structure invalid');
    }
  } catch (err) {
    console.error('Error pulling from Google Sheets:', err);
    updateSyncIndicator('offline');
    if (isManual) {
      showToast(`⚠️ ${err.message || 'ไม่สามารถดึงข้อมูลได้'}`);
      showGasTroubleshootModal('เชื่อมต่อ Google Sheets ไม่สำเร็จ', err.message || '');
    }
    return false;
  }
}

// ----------------- Google Apps Script Sync Engine -----------------
let syncDebounceTimer = null;
let dirtyVersion = 0;
let pendingSyncType = null;
let activeSyncPromise = null;
const dirtySlices = { submissions: false, gradebook: false, full: false };

function markStateDirty(slice = 'full') {
  dirtyVersion++;
  appState.isDirty = true;
  if (slice === 'submissions' || slice === 'gradebook' || slice === 'full') {
    dirtySlices[slice] = true;
  } else {
    dirtySlices.full = true;
  }
}

function mergePendingSyncType(currentType, nextType) {
  if (!nextType) return currentType;
  if (!currentType) return nextType;
  if (currentType === 'full' || nextType === 'full') return 'full';
  if (currentType !== nextType) return 'full';
  return currentType;
}

function buildSubmissionsSyncPayload() {
  const list = [];
  Object.keys(appState.submissions || {}).forEach(key => {
    const sub = appState.submissions[key];
    if (!sub) return;
    let assignmentId = sub.assignmentId;
    let studentId = sub.studentId;
    if (!assignmentId || !studentId) {
      const lastIdx = key.lastIndexOf('_');
      if (lastIdx > 0 && lastIdx < key.length - 1) {
        assignmentId = assignmentId || key.slice(0, lastIdx);
        studentId = studentId || key.slice(lastIdx + 1);
      }
    }
    if (!assignmentId || !studentId) return;
    list.push({
      assignmentId: String(assignmentId),
      studentId: String(studentId),
      status: sub.status,
      score: sub.score,
      note: sub.note || ''
    });
  });
  return list;
}

function flushPendingAutoSync() {
  if (!pendingSyncType || !appState.settings.gasUrl) return;
  if (appState.isSyncing) return;

  const typeToRun = pendingSyncType;
  pendingSyncType = null;

  if (typeToRun === 'full') {
    pushFullStateToBackend().catch(() => {});
  } else if (typeToRun === 'gradebook') {
    saveGradebookToSheet({ silent: true, allRecords: true }).catch(() => {});
  } else {
    pushSubmissionsToBackend().catch(() => {});
  }
}

function scheduleAutoSync(type = 'submissions') {
  const normalizedType = (type === 'full' || type === 'gradebook' || type === 'submissions') ? type : 'submissions';
  markStateDirty(normalizedType);
  pendingSyncType = mergePendingSyncType(pendingSyncType, normalizedType);

  if (syncDebounceTimer) clearTimeout(syncDebounceTimer);
  if (!appState.isSyncing) {
    updateSyncIndicator('dirty');
  }

  syncDebounceTimer = setTimeout(() => {
    syncDebounceTimer = null;
    flushPendingAutoSync();
  }, 2500);
}

async function pushSettingsToBackend(currentToken = '', newToken = '') {
  if (!appState.settings.gasUrl) return false;
  updateSyncIndicator('syncing');

  try {
    await gasPostJson(appState.settings.gasUrl, {
      action: 'updateSettings',
      token: currentToken || appState.settings.apiToken || '',
      newToken: newToken !== undefined ? newToken : (appState.settings.apiToken || ''),
      settings: {
        schoolName: appState.settings.schoolName,
        academicYear: appState.settings.academicYear,
        term: appState.settings.term,
        teacherName: appState.settings.teacherName,
        activeSubject: appState.activeSubject,
        activeClassroom: appState.activeClassroom,
        subjects: appState.settings.subjects,
        classrooms: appState.settings.classrooms,
        assignmentPeriods: appState.settings.assignmentPeriods || {},
        ...(appState.settings.bonusPoints && typeof appState.settings.bonusPoints === 'object' && !Array.isArray(appState.settings.bonusPoints)
          ? { bonusPoints: appState.settings.bonusPoints }
          : {}),
        spreadsheetUrl: appState.settings.spreadsheetUrl || ''
      }
    });
    updateSyncIndicator('online');
    return true;
  } catch (err) {
    console.error('Error saving settings to GAS:', err);
    updateSyncIndicator('offline');
    showGasTroubleshootModal('ไม่สามารถบันทึกการตั้งค่าลง Google Sheets ได้', err.message || '');
    return false;
  }
}

async function pushFullStateToBackend() {
  if (!appState.settings.gasUrl) return;

  if (appState.isSyncing && activeSyncPromise) {
    try { await activeSyncPromise; } catch (_) {}
  }

  const startVersion = dirtyVersion;
  appState.isSyncing = true;
  updateSyncIndicator('syncing');

  const runSync = async () => {
    try {
      const list = buildSubmissionsSyncPayload();

      // Sync guard: ไม่ส่งคำสั่ง replace_all ไปทับชีท ถ้ายังไม่เคยดึงข้อมูลสำเร็จและในเครื่องยังไม่มีนักเรียน
      if (!hasEverPulledFromBackend && appState.students.length === 0) {
        console.warn('Sync guard: ยังไม่เคยดึงข้อมูลจริงจาก Google Sheets จะไม่ส่งคำสั่ง syncFullState ไปทับ');
        updateSyncIndicator('online');
        return;
      }

      // ล้างข้อมูลคะแนนผีและกรองส่งเฉพาะรายการที่ถูกต้องตามวิชาและห้องเรียนจริงเท่านั้น
      purgeInvalidGradebookRecords();
      const validGradebookRecords = Object.values(appState.gradebook || {}).filter(r => {
        const validRooms = getClassroomsForSubject(r.subject);
        const studentExists = appState.students.some(s => s.studentId === r.studentId && s.classroom === r.classroom);
        return validRooms.includes(r.classroom) && studentExists;
      });

      await gasPostJson(appState.settings.gasUrl, {
        action: 'syncFullState',
        token: appState.settings.apiToken || '',
        settings: {
          schoolName: appState.settings.schoolName,
          academicYear: appState.settings.academicYear,
          term: appState.settings.term,
          teacherName: appState.settings.teacherName,
          activeSubject: appState.activeSubject,
          activeClassroom: appState.activeClassroom,
          subjects: appState.settings.subjects,
          classrooms: appState.settings.classrooms,
          assignmentPeriods: appState.settings.assignmentPeriods || {},
          ...(appState.settings.bonusPoints && typeof appState.settings.bonusPoints === 'object' && !Array.isArray(appState.settings.bonusPoints)
            ? { bonusPoints: appState.settings.bonusPoints }
            : {})
        },
        students: appState.students,
        assignments: appState.assignments,
        submissions: list,
        gradebook: validGradebookRecords
      });

      if (dirtyVersion === startVersion && !pendingSyncType) {
        dirtySlices.submissions = false;
        dirtySlices.gradebook = false;
        dirtySlices.full = false;
        appState.isDirty = false;
        saveLocalState();
        updateSyncIndicator('online');
      } else {
        updateSyncIndicator('dirty');
      }
    } catch (err) {
      console.error('Error in pushFullStateToBackend:', err);
      updateSyncIndicator('offline');
      throw err;
    } finally {
      appState.isSyncing = false;
      activeSyncPromise = null;
      if (pendingSyncType && !syncDebounceTimer) {
        setTimeout(flushPendingAutoSync, 300);
      }
    }
  };

  activeSyncPromise = runSync();
  return activeSyncPromise;
}

async function pushSubmissionsToBackend() {
  if (!appState.settings.gasUrl) return;
  if (appState.isSyncing) {
    pendingSyncType = mergePendingSyncType(pendingSyncType, 'submissions');
    return;
  }

  const startVersion = dirtyVersion;
  appState.isSyncing = true;
  updateSyncIndicator('syncing');

  const runSync = async () => {
    try {
      const list = buildSubmissionsSyncPayload();

      await gasPostJson(appState.settings.gasUrl, {
        action: 'batchSaveSubmissions',
        token: appState.settings.apiToken || '',
        submissions: list
      });

      dirtySlices.submissions = false;
      if (dirtyVersion === startVersion && !dirtySlices.gradebook && !dirtySlices.full && !pendingSyncType) {
        appState.isDirty = false;
        saveLocalState();
        updateSyncIndicator('online');
      } else {
        updateSyncIndicator('dirty');
      }
    } catch (err) {
      console.error('Error in pushSubmissionsToBackend:', err);
      updateSyncIndicator('offline');
    } finally {
      appState.isSyncing = false;
      activeSyncPromise = null;
      if (pendingSyncType && !syncDebounceTimer) {
        setTimeout(flushPendingAutoSync, 300);
      }
    }
  };

  activeSyncPromise = runSync();
  return activeSyncPromise;
}

async function trySilentFetch() {
  // หากมีข้อมูลที่ค้างอยู่ในเครื่องยังไม่ได้ส่งขึ้นชีท อย่าดึงข้อมูลมาทับ
  if (!appState.isDirty) {
    await pullFromGoogleSheets(false);
  } else {
    console.log('Skipping silent fetch because local state has un-synced changes (isDirty=true)');
  }
}

async function triggerManualSync() {
  if (!appState.settings.gasUrl) {
    showModernAlert({
      title: 'ยังไม่ได้ระบุ Web App URL',
      message: 'กรุณาระบุ Google Apps Script Web App API URL ในหน้าตั้งค่าก่อนเชื่อมต่อชีท',
      icon: '⚙️'
    });
    return;
  }

  showToast('⏳ กำลังส่งข้อมูลทั้งหมดขึ้น Google Sheets...');
  updateSyncIndicator('syncing');

  try {
    await pushFullStateToBackend();
    showToast('✓ ส่งข้อมูลทั้งหมดขึ้น Google Sheets สำเร็จเรียบร้อยแล้ว');
    updateSyncIndicator('online');
  } catch (e) {
    showToast('⚠️ ไม่สามารถเชื่อมต่อกับ Google Sheets ได้ในขณะนี้ (บันทึกในเครื่องแล้ว)');
    updateSyncIndicator('offline');
  }
}

function updateSyncIndicator(status) {
  const dot = document.getElementById('sync-indicator-dot');
  const label = document.getElementById('sync-indicator-label');
  const mDot = document.getElementById('mobile-sync-dot');
  const mLabel = document.getElementById('mobile-sync-label');

  let dotClass = 'status-dot';
  let text = 'บันทึกล่าสุดแล้ว';
  let shortText = 'พร้อม';

  if (status === 'syncing') {
    dotClass = 'status-dot syncing';
    text = 'กำลังซิงค์...';
    shortText = 'ซิงค์...';
  } else if (status === 'dirty') {
    dotClass = 'status-dot syncing';
    text = 'รอซิงค์...';
    shortText = 'รอซิงค์';
  } else if (status === 'offline') {
    dotClass = 'status-dot offline';
    text = 'ออฟไลน์ (บันทึกในเครื่อง)';
    shortText = 'ออฟไลน์';
  }

  if (dot) dot.className = dotClass;
  if (label) label.innerText = text;
  if (mDot) mDot.className = dotClass;
  if (mLabel) mLabel.innerText = shortText;
}

function showToast(message) {
  const container = document.getElementById('toast-container');
  if (!container) return;

  const toast = document.createElement('div');
  toast.className = 'toast';
  toast.innerText = message;
  container.appendChild(toast);

  setTimeout(() => {
    toast.style.opacity = '0';
    toast.style.transition = 'opacity 0.3s ease';
    setTimeout(() => toast.remove(), 300);
  }, 2500);
}

function showToastWithAction(message, actionLabel, actionCallback) {
  const container = document.getElementById('toast-container');
  if (!container) return;

  const toast = document.createElement('div');
  toast.className = 'toast toast-with-action';

  const textSpan = document.createElement('span');
  textSpan.innerText = message;
  toast.appendChild(textSpan);

  if (actionLabel && actionCallback) {
    const actionBtn = document.createElement('button');
    actionBtn.className = 'toast-action-btn';
    actionBtn.innerText = actionLabel;
    actionBtn.onclick = (e) => {
      e.stopPropagation();
      actionCallback();
      toast.remove();
    };
    toast.appendChild(actionBtn);
  }

  container.appendChild(toast);

  setTimeout(() => {
    toast.style.opacity = '0';
    toast.style.transition = 'opacity 0.3s ease';
    setTimeout(() => toast.remove(), 300);
  }, 5500);
}


// ==========================================================================
// 🎓 ทะเบียนคะแนน & ตัดเกรด (SGS Gradebook Calculation Engine)
// ==========================================================================

/**
 * ผู้ช่วยดึงการตั้งค่าเกณฑ์คะแนนประจำรายวิชา (Per-Subject Grading Configuration)
 */
function getSubjectConfig(subjectCode) {
  const code = subjectCode || appState.activeSubject;
  const subjects = (appState.settings && Array.isArray(appState.settings.subjects))
    ? appState.settings.subjects
    : DEFAULT_SUBJECTS;
  const found = subjects.find(s => s.code === code);
  return {
    ratio: (found && found.ratio) || appState.gradebookRatio || '70/30',
    finalDivisor: (found && found.finalDivisor !== undefined && found.finalDivisor !== null) ? Number(found.finalDivisor) : 2
  };
}

const SGS_STATUS_OPTIONS = ['ปกติ', 'ร', 'มส', 'ขส', 'ผ', 'มผ'];
const SGS_SPECIAL_STATUSES = ['ร', 'มส', 'ขส', 'ผ', 'มผ'];

/**
 * ตรวจสอบคำเตือนแบบไม่บังคับสำหรับแถวทะเบียนคะแนน
 * เมื่อสถานะเป็น 'ปกติ' แต่คะแนนปลายภาคเป็น 0 (อาจขาดสอบ) หรือยังมีงานค้างส่ง
 */
function getGradebookRowWarning(rec, subj, room, sid, cachedRoomAssignments = null) {
  if (!rec || (rec.sgsStatus && rec.sgsStatus !== 'ปกติ')) {
    return { hasWarning: false, title: '' };
  }
  const reasons = [];
  if ((Number(rec.finalRaw) || 0) === 0) {
    reasons.push('ปลายภาคเป็น 0 (อาจขาดสอบ)');
  }
  const roomAssignments = cachedRoomAssignments || (appState.assignments || []).filter(a => {
    const aSubj = a.subject || appState.activeSubject;
    return aSubj === subj && a.classroom === room;
  });
  let pendingCount = 0;
  for (let i = 0; i < roomAssignments.length; i++) {
    const a = roomAssignments[i];
    const sub = appState.submissions && appState.submissions[`${a.id}_${sid}`];
    if (!sub || sub.status !== 'ส่งแล้ว') pendingCount++;
  }
  if (pendingCount > 0) {
    reasons.push(`ค้างส่งงาน ${pendingCount} ชิ้น`);
  }
  return {
    hasWarning: reasons.length > 0,
    title: reasons.join(' • ')
  };
}

/**
 * ตรวจสอบคะแนนดิบก่อนตัดเพดานเพื่อแสดงคำเตือนสีแดง (แบบ A + C)
 * ไม่แก้ไขสูตรคำนวณหลักหรือค่าคะแนนที่บันทึกจริง
 * คะแนนพิเศษ (bonusPost) นับรวมในเงื่อนไขเตือนสีแดงของหมวดหลังกลางภาคด้วย
 */
function getGradebookOverflowState(rec, rawOverrides = null) {
  const safeRec = rec || {};
  const subCfg = getSubjectConfig(safeRec.subject || appState.activeSubject);
  const is8020 = ((subCfg.ratio || '70/30') === '80/20');
  const maxPre = 30;
  const maxMid = 20;
  const maxPost = is8020 ? 30 : 20;
  const maxFinal = is8020 ? 20 : 30;
  const raw = rawOverrides || {};

  const num = (val) => {
    const n = Number(val);
    return Number.isFinite(n) ? Math.max(0, n) : 0;
  };
  const round1 = (val) => Math.round((val + Number.EPSILON) * 10) / 10;

  const attPreRaw = raw.attPre !== undefined ? num(raw.attPre) : num(safeRec.attPre);
  const workPreRaw = raw.workPre !== undefined ? num(raw.workPre) : num(safeRec.workPre);
  const sumPreRaw = round1(attPreRaw + workPreRaw);
  const attPreOnlyOver = attPreRaw > 10;
  const preOver = sumPreRaw > maxPre;
  const preTitle = preOver
    ? `คะแนนก่อนกลางภาค ${sumPreRaw} เกินเต็ม ${maxPre} (ระบบตัดให้เป็น ${safeRec.sumPre ?? maxPre})`
    : '';
  const attPreTitle = attPreOnlyOver
    ? `คะแนนมาเรียนก่อนกลางภาค ${attPreRaw} เกินเต็ม 10 (ระบบตัดให้เป็น 10)${preOver ? ' • ' + preTitle : ''}`
    : preTitle;

  const midRawVal = raw.midRaw !== undefined ? num(raw.midRaw) : num(safeRec.midRaw);
  const midHelpVal = raw.midHelp !== undefined ? num(raw.midHelp) : num(safeRec.midHelp);
  const midSumRaw = round1(midRawVal + midHelpVal);
  const midOver = midSumRaw > maxMid;
  const midTitle = midOver
    ? `คะแนนสอบกลางภาค ${midSumRaw} เกินเต็ม ${maxMid} (ระบบตัดให้เป็น ${safeRec.midScore ?? maxMid})`
    : '';

  const attPostRaw = raw.attPost !== undefined ? num(raw.attPost) : num(safeRec.attPost);
  const workPostRaw = raw.workPost !== undefined ? num(raw.workPost) : num(safeRec.workPost);
  const bonusPostRaw = safeRec.bonusPost !== undefined
    ? num(safeRec.bonusPost)
    : num(getStudentBonusTotal(safeRec.subject, safeRec.classroom, safeRec.studentId));
  const sumPostRaw = round1(attPostRaw + workPostRaw + bonusPostRaw);
  const attPostOnlyOver = attPostRaw > 10;
  const postOver = sumPostRaw > maxPost;
  const postTitle = postOver
    ? `คะแนนหลังกลางภาค ${sumPostRaw}${bonusPostRaw > 0 ? ` (รวมคะแนนพิเศษ +${bonusPostRaw})` : ''} เกินเต็ม ${maxPost} (ระบบตัดให้เป็น ${safeRec.sumPost ?? maxPost})`
    : '';
  const attPostTitle = attPostOnlyOver
    ? `คะแนนมาเรียนหลังกลางภาค ${attPostRaw} เกินเต็ม 10 (ระบบตัดให้เป็น 10)${postOver ? ' • ' + postTitle : ''}`
    : postTitle;

  const finalRawVal = raw.finalRaw !== undefined ? num(raw.finalRaw) : num(safeRec.finalRaw);
  const finalHelpVal = raw.finalHelp !== undefined ? num(raw.finalHelp) : num(safeRec.finalHelp);
  const globalDiv = subCfg.finalDivisor || 2;
  const finalDiv = (Number(safeRec.finalDiv) > 0) ? Number(safeRec.finalDiv) : globalDiv;
  const finalSumRaw = round1((finalRawVal / finalDiv) + finalHelpVal);
  const finalOver = finalSumRaw > maxFinal;
  const finalTitle = finalOver
    ? `คะแนนสอบปลายภาค ${finalSumRaw} เกินเต็ม ${maxFinal} (ระบบตัดให้เป็น ${safeRec.finalScore ?? maxFinal})`
    : '';

  return {
    pre: { over: preOver, raw: sumPreRaw, max: maxPre, title: preTitle },
    mid: { over: midOver, raw: midSumRaw, max: maxMid, title: midTitle },
    post: { over: postOver, raw: sumPostRaw, max: maxPost, title: postTitle },
    final: { over: finalOver, raw: finalSumRaw, max: maxFinal, title: finalTitle },
    inputs: {
      attPre: { over: attPreOnlyOver || preOver, title: attPreTitle },
      workPre: { over: preOver, title: preTitle },
      midRaw: { over: midOver, title: midTitle },
      midHelp: { over: midOver, title: midTitle },
      attPost: { over: attPostOnlyOver || postOver, title: attPostTitle },
      workPost: { over: postOver, title: postTitle },
      finalRaw: { over: finalOver, title: finalTitle },
      finalHelp: { over: finalOver, title: finalTitle }
    }
  };
}

/**
 * คำนวณคะแนนตามสัดส่วน (70/30 หรือ 80/20) และสูตรข้อเขียน + คะแนนช่วย
 * - กลางภาค: ตัดตัวหารออก ครูหารมาแล้ว บวกคะแนนช่วยทันที
 * - สถานะ SGS: ให้ความสำคัญกับ rec.sgsStatus ที่ระบุชัดก่อน และรองรับข้อมูลหมายเหตุแบบเดิมโดยไม่จับคำปฏิเสธ (เช่น ไม่ติด มส / ไม่ติด ร)
 */
function calculateGradeRecord(rec, ratio) {
  const subCfg = getSubjectConfig(rec && rec.subject);
  const effectiveRatio = ratio || subCfg.ratio || '70/30';
  const is8020 = (effectiveRatio === '80/20');
  
  // 1. ก่อนกลางภาค
  // สัดส่วน 70/30: เต็ม 30 (หรือ 25) | สัดส่วน 80/20: เต็ม 30
  const maxPre = 30;
  const attPre = Math.min(10, Math.max(0, Number(rec.attPre) || 0));
  const workPre = Math.max(0, Number(rec.workPre) || 0);
  const sumPre = Math.min(maxPre, Math.round((attPre + workPre) * 10) / 10);

  // 2. สอบกลางภาค (ครูหารมือมาแล้ว: ข้อเขียน + คะแนนช่วย)
  // สัดส่วน 70/30: เต็ม 20 | สัดส่วน 80/20: เต็ม 20
  const maxMid = 20;
  const midRaw = Math.max(0, Number(rec.midRaw) || 0);
  const midHelp = Math.max(0, Number(rec.midHelp) || 0);
  const midScore = Math.min(maxMid, Math.max(0, Math.round((midRaw + midHelp) * 10) / 10));

  // 3. หลังกลางภาค
  // สัดส่วน 70/30: เต็ม 20 (รวมระหว่างภาค 30+20+20=70)
  // สัดส่วน 80/20: เต็ม 30 (รวมระหว่างภาค 30+20+30=80)
  const maxPost = is8020 ? 30 : 20;
  const attPost = Math.min(10, Math.max(0, Number(rec.attPost) || 0));
  const workPost = Math.max(0, Number(rec.workPost) || 0);
  const bonusPost = getStudentBonusTotal(rec && rec.subject, rec && rec.classroom, rec && rec.studentId);
  const sumPost = Math.min(maxPost, Math.round((attPost + workPost + bonusPost) * 10) / 10);

  // 4. รวมระหว่างภาค
  // สัดส่วน 70/30: เต็ม 70 = ก่อนกลาง (30) + กลางภาค (20) + หลังกลาง (20)
  // สัดส่วน 80/20: เต็ม 80 = ก่อนกลาง (30) + กลางภาค (20) + หลังกลาง (30)
  const maxTerm = is8020 ? 80 : 70;
  const rawTerm = sumPre + midScore + sumPost;
  const termScore = Math.min(maxTerm, Math.round(rawTerm * 10) / 10);

  // 5. สอบปลายภาค: (ข้อเขียน / ตัวหาร [ค่าจากหัวตาราง เช่น 2 หรือ 3]) + คะแนนช่วย
  // สัดส่วน 70/30: เต็ม 30 | สัดส่วน 80/20: เต็ม 20
  const maxFinal = is8020 ? 20 : 30;
  const finalRaw = Math.max(0, Number(rec.finalRaw) || 0);
  const globalDiv = subCfg.finalDivisor || 2;
  const finalDiv = (Number(rec.finalDiv) > 0) ? Number(rec.finalDiv) : globalDiv;
  const finalHelp = Math.max(0, Number(rec.finalHelp) || 0);
  const rawFinalScore = (finalRaw / finalDiv) + finalHelp;
  const finalScore = Math.min(maxFinal, Math.max(0, Math.round(rawFinalScore * 10) / 10));

  // 6. คะแนนรวมทั้งสิ้น (เต็ม 100) = ปัดเศษเป็นจำนวนเต็มแบบ Half-Up ก่อนตัดเกรด 8 ระดับตาม SGS
  const rawTotal = termScore + finalScore;
  const totalScore = Math.min(100, Math.round(rawTotal + Number.EPSILON));

  // 7. ตัดเกรด & ตรวจสอบสถานะ SGS (ให้ความสำคัญกับ sgsStatus ที่กำหนดชัดเจนก่อน)
  const rawSgsStatus = (rec && rec.sgsStatus !== undefined && rec.sgsStatus !== null) ? String(rec.sgsStatus).trim() : '';
  const noteStr = String((rec && rec.note) || '').trim();

  let grade = '0';
  let sgsStatus = 'ปกติ';

  if (SGS_SPECIAL_STATUSES.includes(rawSgsStatus)) {
    sgsStatus = rawSgsStatus;
    grade = rawSgsStatus;
  } else if (!rawSgsStatus && noteStr) {
    // รองรับข้อมูลหมายเหตุแบบเดิม (ยังไม่มีค่า sgsStatus) โดยตัดวลีปฏิเสธ เช่น "ไม่ติด มส", "ไม่ติด ร" ออกก่อน
    const cleanedNote = noteStr.replace(/ไม่\s*(?:ติด\s*)?(?:มส|ร|ขส|มผ)/g, '');
    const isMS = /(?:^|[\s(\-\/])มส(?:$|[\s)\-\.\/])/.test(cleanedNote) || /ติด\s*มส/.test(cleanedNote);
    const isR = !isMS && (/^ร(?:\s|$|[\(\-\.\/])/.test(cleanedNote) || /ติด\s*ร(?:\s|$|[\(\-\.\/])/.test(cleanedNote) || cleanedNote === 'ร');
    const isKS = !isMS && !isR && (/(?:^|[\s(\-\/])ขส(?:$|[\s)\-\.\/])/.test(cleanedNote) || cleanedNote === 'ขส');
    if (isR) {
      grade = 'ร';
      sgsStatus = 'ร';
    } else if (isMS) {
      grade = 'มส';
      sgsStatus = 'มส';
    } else if (isKS) {
      grade = 'ขส';
      sgsStatus = 'ขส';
    }
  }

  if (sgsStatus === 'ปกติ') {
    if (totalScore >= 80) grade = '4';
    else if (totalScore >= 75) grade = '3.5';
    else if (totalScore >= 70) grade = '3';
    else if (totalScore >= 65) grade = '2.5';
    else if (totalScore >= 60) grade = '2';
    else if (totalScore >= 55) grade = '1.5';
    else if (totalScore >= 50) grade = '1';
    else grade = '0';
  }

  return {
    ...rec,
    attPre,
    workPre,
    sumPre,
    midRaw,
    midDiv: 1, // กลางภาคหารมือมาแล้ว ไม่ใช้ตัวหาร
    midHelp,
    midScore,
    attPost,
    workPost,
    bonusPost,
    sumPost,
    termScore,
    finalRaw,
    finalDiv,
    finalHelp,
    finalScore,
    totalScore,
    grade,
    sgsStatus,
    note: rec.note || ''
  };
}

function getOrCreateGradeRecord(student) {
  const defaultSubj = (appState.settings && appState.settings.subjects && appState.settings.subjects[0] && appState.settings.subjects[0].code) || '';
  const subj = appState.activeSubject || defaultSubj;
  const room = student.classroom || appState.activeClassroom || (appState.settings.classrooms && appState.settings.classrooms[0]) || '';
  const sid = String(student.studentId || '');
  const key = subj + '_' + room + '_' + sid;

  if (!appState.gradebook) appState.gradebook = {};

  const { workPre: computedWorkPre, workPost: computedWorkPost, preCount, postCount } = computeStudentAssignmentWorkScores(subj, room, sid);
  const subCfg = getSubjectConfig(subj);

  if (!appState.gradebook[key]) {
    const defaultRec = {
      subject: subj,
      classroom: room,
      studentId: sid,
      no: student.no || 1,
      fullName: student.fullName || '',
      attPre: 0,
      workPre: computedWorkPre,
      sumPre: computedWorkPre,
      midRaw: 0,
      midHelp: 0,
      midScore: 0,
      attPost: 0,
      workPost: computedWorkPost,
      sumPost: computedWorkPost,
      termScore: computedWorkPre + computedWorkPost,
      finalRaw: 0,
      finalDiv: subCfg.finalDivisor || 2,
      finalHelp: 0,
      finalScore: 0,
      totalScore: computedWorkPre + computedWorkPost,
      grade: '0',
      sgsStatus: 'ปกติ',
      note: '',
      isManualWork: false,
      _autoWork: preCount > 0,
      isManualWorkPost: false,
      _autoWorkPost: postCount > 0
    };
    appState.gradebook[key] = calculateGradeRecord(defaultRec, subCfg.ratio);
  } else {
    // ถ้ามี record เดิมอยู่แล้ว และไม่ได้เป็นคะแนนที่กรอกเอง ให้ซิงค์ตามงานจริงเฉพาะเมื่อมีภาระงานในช่วงนั้น
    const rec = appState.gradebook[key];
    let changed = false;

    if (preCount > 0) {
      if (!rec.isManualWork && rec.workPre !== computedWorkPre) {
        rec.workPre = computedWorkPre;
        rec._autoWork = true;
        changed = true;
      }
    } else if (rec._autoWork && !rec.isManualWork && rec.workPre !== 0) {
      rec.workPre = 0;
      rec._autoWork = false;
      changed = true;
    }

    if (postCount > 0) {
      if (!rec.isManualWorkPost && rec.workPost !== computedWorkPost) {
        rec.workPost = computedWorkPost;
        rec._autoWorkPost = true;
        changed = true;
      }
    } else if (rec._autoWorkPost && !rec.isManualWorkPost && rec.workPost !== 0) {
      rec.workPost = 0;
      rec._autoWorkPost = false;
      changed = true;
    }

    if ((Number(rec.bonusPost) || 0) !== getStudentBonusTotal(subj, room, sid)) {
      changed = true;
    }

    if (changed) {
      appState.gradebook[key] = calculateGradeRecord(rec, subCfg.ratio);
    }
  }

  return appState.gradebook[key];
}

/**
 * ดึงคะแนนจากหน้าเช็คงาน (Submissions) มาอัปเดตลงช่องงานก่อนกลางภาค (workPre) และหลังกลางภาค (workPost)
 */
function syncWorkScoresFromCheckWork() {
  const students = getFilteredStudents();
  if (students.length === 0) {
    showToast('⚠️ ไม่พบข้อมูลนักเรียนในห้องนี้');
    return;
  }

  const subj = appState.activeSubject;
  const room = appState.activeClassroom;
  let count = 0;
  let preTotalTasks = 0;
  let postTotalTasks = 0;

  students.forEach(s => {
    const sid = String(s.studentId || '');
    const key = subj + '_' + room + '_' + sid;
    const { workPre, workPost, preCount, postCount } = computeStudentAssignmentWorkScores(subj, room, sid);
    preTotalTasks = preCount;
    postTotalTasks = postCount;

    const rec = getOrCreateGradeRecord(s);
    rec.workPre = workPre;
    rec.isManualWork = false;
    rec._autoWork = true;

    if (postCount > 0) {
      rec.workPost = workPost;
      rec.isManualWorkPost = false;
      rec._autoWorkPost = true;
    } else if (rec._autoWorkPost) {
      rec.workPost = 0;
      rec._autoWorkPost = false;
    }

    appState.gradebook[key] = calculateGradeRecord(rec);
    count++;
  });

  markStateDirty('gradebook');
  saveLocalState();
  scheduleAutoSync('gradebook');
  renderApp();
  if (postTotalTasks > 0) {
    showToast(`✅ ดึงคะแนนเช็คงานเข้าตารางแล้ว ${count} คน (ก่อนกลาง ${preTotalTasks} งาน • หลังกลาง ${postTotalTasks} งาน)`);
  } else {
    showToast(`✅ ดึงคะแนนงานก่อนกลางภาคเข้าตารางแล้ว ${count} คน (${preTotalTasks} งาน)`);
  }
}

/**
 * สลับสัดส่วนคะแนน 70/30 และ 80/20
 */
function setGradebookRatio(ratio) {
  appState.gradebookRatio = ratio;
  const sub = (appState.settings && appState.settings.subjects) ? appState.settings.subjects.find(s => s.code === appState.activeSubject) : null;
  if (sub) {
    sub.ratio = ratio;
  }
  if (appState.gradebook) {
    Object.keys(appState.gradebook).forEach(key => {
      if (key.startsWith(appState.activeSubject + '_')) {
        appState.gradebook[key] = calculateGradeRecord(appState.gradebook[key], ratio);
      }
    });
  }
  markStateDirty('full');
  saveLocalState();
  scheduleAutoSync('full');
  renderApp();
  showToast('สลับสัดส่วนคะแนนเป็น ' + ratio + ' และคำนวณใหม่เรียบร้อยแล้ว');
}

/**
 * กำหนดตัวหารคะแนนข้อเขียนปลายภาคจาก Header ของตาราง (เช่น หาร 2 หรือ หาร 3)
 */
function updateGlobalFinalDivisor(newVal) {
  let div = parseFloat(newVal);
  if (isNaN(div) || div <= 0) div = 2;
  if (div > 20) div = 20;

  appState.finalDivisor = div;
  const sub = (appState.settings && appState.settings.subjects) ? appState.settings.subjects.find(s => s.code === appState.activeSubject) : null;
  if (sub) {
    sub.finalDivisor = div;
  }

  if (appState.gradebook) {
    Object.keys(appState.gradebook).forEach(key => {
      if (key.startsWith(appState.activeSubject + '_')) {
        const rec = appState.gradebook[key];
        if (rec) {
          rec.finalDiv = div;
          appState.gradebook[key] = calculateGradeRecord(rec);
        }
      }
    });
  }

  markStateDirty('full');
  saveLocalState();
  scheduleAutoSync('full');
  renderApp();
  showToast(`✅ ปรับตัวหารปลายภาคเป็น ÷ ${div} และคำนวณคะแนนใหม่เรียบร้อย`);
}

/**
 * ค้นหาช่องกรอกคะแนนถัดไป/ก่อนหน้าในคอลัมน์เดียวกัน โดยข้ามแถวที่ถูกซ่อนจากการค้นหา
 */
function findNextGradebookInput(startRowIdx, colName, step) {
  const inputs = Array.from(document.querySelectorAll(`.gb-score-input[data-col="${colName}"]`))
    .map(el => ({ el, row: parseInt(el.getAttribute('data-row'), 10) }))
    .filter(item => !isNaN(item.row))
    .sort((a, b) => a.row - b.row);

  if (step > 0) {
    return inputs.find(item => {
      if (item.row <= startRowIdx) return false;
      const tr = item.el.closest ? item.el.closest('tr') : null;
      return !tr || tr.style.display !== 'none';
    }) || null;
  }

  for (let i = inputs.length - 1; i >= 0; i--) {
    const item = inputs[i];
    if (item.row >= startRowIdx) continue;
    const tr = item.el.closest ? item.el.closest('tr') : null;
    if (!tr || tr.style.display !== 'none') {
      return item;
    }
  }
  return null;
}

/**
 * แป้นพิมพ์ลัด & ระบบเด้งลงอัตโนมัติ (Auto-Advance) เหมือนเช็กส่งงาน / Excel
 * กด Enter หรือ ลูกศรลง ⬇️: บันทึกและเด้งไปคนถัดไปทันที
 * กด ลูกศรขึ้น ⬆️: ย้อนกลับไปคนก่อนหน้า
 */
function handleGradebookKeyDown(e, currentRowIdx, colName) {
  if (e.isComposing || e.keyCode === 229) return;

  const isNoteCol = (colName === 'note') || Boolean(e.target && e.target.classList && e.target.classList.contains('gb-note-input'));
  if (gbfEnabled && !isNoteCol) {
    if (!gbfActiveInput && e.target) {
      openGradebookFloatingKeypad(e.target, currentRowIdx, colName, e.target.getAttribute('data-sid'));
    }
    return;
  }

  const isShiftTab = (e.key === 'Tab' || e.keyCode === 9) && e.shiftKey;
  const isUp = e.key === 'ArrowUp' || e.keyCode === 38 || isShiftTab;
  const isDown = !isShiftTab && (e.key === 'Enter' || e.key === 'ArrowDown' || e.key === 'Tab' || e.keyCode === 13 || e.keyCode === 40 || e.keyCode === 9);

  if (isUp) {
    e.preventDefault();
    e.stopPropagation();
    if (e.target) {
      e.target.dispatchEvent(new Event('change'));
    }
    const prev = findNextGradebookInput(currentRowIdx, colName, -1);
    if (prev) {
      navigateToGradebookCell(prev.row, colName);
    }
    return;
  }

  if (isDown) {
    e.preventDefault();
    e.stopPropagation();
    // สั่งบันทึกค่าในช่องปัจจุบันทันที
    if (e.target) {
      e.target.dispatchEvent(new Event('change'));
    }
    const next = findNextGradebookInput(currentRowIdx, colName, 1);
    if (next) {
      navigateToGradebookCell(next.row, colName);
    } else if (e.key === 'Enter' || e.keyCode === 13) {
      showToast('กรอกครบนักเรียนคนสุดท้ายในคอลัมน์นี้แล้ว 🎉', 'success');
    }
  }
}

/**
 * เลื่อน Focus ไปยังเซลล์เป้าหมายในคอลัมน์เดียวกัน พร้อม Auto-select
 */
function navigateToGradebookCell(targetRowIdx, colName) {
  const targetInput = document.querySelector(`.gb-score-input[data-row="${targetRowIdx}"][data-col="${colName}"]`);
  if (!targetInput) return;

  targetInput.scrollIntoView({ behavior: 'smooth', block: 'center', inline: 'nearest' });
  const isNoteCol = (colName === 'note') || targetInput.classList.contains('gb-note-input');
  if (gbfEnabled && !isNoteCol) {
    const sid = targetInput.getAttribute('data-sid');
    openGradebookFloatingKeypad(targetInput, targetRowIdx, colName, sid);
  } else {
    if (gbfActiveInput && typeof closeGradebookFloatingKeypad === 'function') {
      closeGradebookFloatingKeypad();
    }
    targetInput.focus();
    if (typeof targetInput.select === 'function') targetInput.select();
  }
}

/**
 * ปรับปรุงคะแนนรายช่องแบบ Real-time
 */
function updateGradebookCell(studentId, field, value) {
  const defaultSubj = (appState.settings && appState.settings.subjects && appState.settings.subjects[0] && appState.settings.subjects[0].code) || '';
  const subj = appState.activeSubject || defaultSubj;
  const room = appState.activeClassroom || (appState.settings.classrooms && appState.settings.classrooms[0]) || '';
  const sid = String(studentId);
  const key = subj + '_' + room + '_' + sid;

  let rec = appState.gradebook[key];
  if (!rec) {
    const student = (appState.students || []).find(s => String(s.studentId) === sid && s.classroom === room);
    if (!student) return;
    rec = getOrCreateGradeRecord(student);
  }

  if (field === 'sgsStatus') {
    const nextStatus = String(value || 'ปกติ').trim();
    rec.sgsStatus = SGS_STATUS_OPTIONS.includes(nextStatus) ? nextStatus : 'ปกติ';
  } else if (field === 'note') {
    const prevNote = String(rec.note || '').trim();
    const nextNote = String(value || '');
    rec.note = nextNote;
    const trimmedNote = nextNote.trim();
    if (SGS_SPECIAL_STATUSES.includes(trimmedNote)) {
      rec.sgsStatus = trimmedNote;
    } else if (trimmedNote === '' && SGS_SPECIAL_STATUSES.includes(prevNote) && rec.sgsStatus === prevNote) {
      rec.sgsStatus = 'ปกติ';
    }
  } else {
    rec[field] = value === '' ? 0 : Number(value);
  }

  // ป้องกันการเขียนทับ: ถ้าคุณครูกรอกหรือแก้ไขคะแนนช่อง workPre / workPost ด้วยตนเอง ให้บันทึกสถานะ manual
  if (field === 'workPre') {
    rec.isManualWork = true;
    rec._autoWork = false;
  } else if (field === 'workPost') {
    rec.isManualWorkPost = true;
    rec._autoWorkPost = false;
  }

  // คำนวณผลใหม่
  const calculated = calculateGradeRecord(rec);
  appState.gradebook[key] = calculated;
  appState.isDirty = true;
  saveLocalState();
  updateSyncIndicator('dirty');
  scheduleAutoSync('gradebook');

  // อัปเดต DOM ในแถวนั้นทันทีเพื่อความเร็วและไม่หลุดโฟกัส และ debounce แถบสถิติ
  updateGradebookRowDOM(sid, calculated);
  scheduleGradebookStatsBarUpdate(150);
}

/**
 * อัปเดตเฉพาะเซลล์คำนวณในแถวของนักเรียน
 */
function updateGradebookRowDOM(sid, rec) {
  const row = document.getElementById('gb-row-' + sid);
  if (!row) return;

  const sumPreEl = row.querySelector('.gb-sum-pre');
  const midScoreEl = row.querySelector('.gb-mid-score');
  const sumPostEl = row.querySelector('.gb-sum-post');
  const termScoreEl = row.querySelector('.gb-term-score');
  const finalScoreEl = row.querySelector('.gb-final-score');
  const totalScoreEl = row.querySelector('.gb-total-score');
  const gradeEl = row.querySelector('.gb-grade-badge') || row.querySelector('.gb-grade-val');
  const warnEl = row.querySelector('.gb-row-warn-dot');

  if (sumPreEl) sumPreEl.textContent = rec.sumPre;
  if (midScoreEl) midScoreEl.textContent = rec.midScore;
  if (sumPostEl) {
    const bp = Number(rec.bonusPost) || 0;
    sumPostEl.innerHTML = bp > 0
      ? `${rec.sumPost}<span class="gb-bonus-badge" title="รวมคะแนนพิเศษ +${bp}">⭐+${bp}</span>`
      : `${rec.sumPost}`;
  }
  if (termScoreEl) termScoreEl.textContent = rec.termScore;
  if (finalScoreEl) finalScoreEl.textContent = rec.finalScore;
  if (totalScoreEl) totalScoreEl.textContent = rec.totalScore;
  if (gradeEl) {
    gradeEl.textContent = rec.grade;
    gradeEl.className = 'gb-grade-badge gb-grade-val ' + getGradeBadgeClass(rec.grade);
  }
  if (warnEl) {
    const subj = rec.subject || appState.activeSubject;
    const room = rec.classroom || appState.activeClassroom;
    const warn = getGradebookRowWarning(rec, subj, room, sid);
    warnEl.style.display = warn.hasWarning ? 'inline-flex' : 'none';
    warnEl.setAttribute('title', warn.title);
    warnEl.setAttribute('aria-label', warn.title);
  }

  // อัปเดตสถานะเตือนสีแดง (แบบ A + C) โดยอ่านค่าดิบจากช่อง input ปัจจุบันในแถว
  const scoreCols = ['attPre', 'workPre', 'midRaw', 'midHelp', 'attPost', 'workPost', 'finalRaw', 'finalHelp'];
  const rawOverrides = {};
  const colInputs = {};
  scoreCols.forEach(col => {
    const inp = row.querySelector(`.gb-score-input[data-col="${col}"]`);
    if (inp) {
      colInputs[col] = inp;
      rawOverrides[col] = inp.value;
    }
  });
  const ov = getGradebookOverflowState(rec, rawOverrides);

  const toggleOverflowEl = (el, className, isOver, title) => {
    if (!el) return;
    el.classList.toggle(className, Boolean(isOver));
    if (isOver && title) {
      el.setAttribute('title', title);
    } else {
      el.removeAttribute('title');
    }
  };

  toggleOverflowEl(sumPreEl, 'gb-sum-overflow', ov.pre.over, ov.pre.title);
  toggleOverflowEl(midScoreEl, 'gb-sum-overflow', ov.mid.over, ov.mid.title);
  toggleOverflowEl(sumPostEl, 'gb-sum-overflow', ov.post.over, ov.post.title);
  toggleOverflowEl(finalScoreEl, 'gb-sum-overflow', ov.final.over, ov.final.title);
  scoreCols.forEach(col => {
    const info = ov.inputs[col];
    toggleOverflowEl(colInputs[col], 'gb-input-overflow', info.over, info.title);
  });

  // อัปเดต attributes สำหรับตัวกรองจุดต้องตรวจในหน้าตัดเกรด
  const rowHasOverflow = Boolean(ov.pre.over || ov.mid.over || ov.post.over || ov.final.over || ov.inputs.attPre.over || ov.inputs.attPost.over);
  const rowIsFinalZero = (Number(rec.finalRaw) || 0) === 0;
  const rowIsSpecial = Boolean(rec.sgsStatus && rec.sgsStatus !== 'ปกติ');
  const rowWarnVisible = Boolean(warnEl && warnEl.style.display !== 'none');
  const rowHasIssue = Boolean(rowHasOverflow || rowWarnVisible || rowIsSpecial);
  row.setAttribute('data-overflow', rowHasOverflow ? '1' : '0');
  row.setAttribute('data-final0', rowIsFinalZero ? '1' : '0');
  row.setAttribute('data-special', rowIsSpecial ? '1' : '0');
  row.setAttribute('data-issue', rowHasIssue ? '1' : '0');
  if (typeof updateGradebookQuickFilterBar === 'function') updateGradebookQuickFilterBar();
  if (typeof applyGradebookRowFilters === 'function') applyGradebookRowFilters();
}

function getGradeBadgeClass(grade) {
  if (grade === '4') return 'grade-badge-4';
  if (grade === '3.5' || grade === '3') return 'grade-badge-3';
  if (grade === '2.5' || grade === '2') return 'grade-badge-2';
  if (grade === '1.5' || grade === '1') return 'grade-badge-1';
  if (grade === '0') return 'grade-badge-0';
  if (grade === 'ผ') return 'grade-badge-pass';
  return 'grade-badge-res';
}

const SGS_POPOVER_META = {
  'ปกติ': 'อัตโนมัติ',
  'ร':    'รอประเมิน',
  'มส':   'หมดสิทธิ์',
  'ขส':   'ขาดสอบ',
  'ผ':    'ผ่าน',
  'มผ':   'ไม่ผ่าน'
};

let _gbSgsActiveTrigger = null;
let _gbSgsScrollWrapper = null;
let _gbSgsListenersBound = false;

function _onGradeSgsWrapperScroll() {
  if (_gbSgsActiveTrigger) closeGradeSgsPopover();
}

function _ensureGradeSgsPopoverListeners() {
  if (_gbSgsListenersBound) return;
  _gbSgsListenersBound = true;
  document.addEventListener('pointerdown', (e) => {
    if (!_gbSgsActiveTrigger) return;
    const pop = document.getElementById('gb-sgs-popover');
    if (pop && pop.contains(e.target)) return;
    if (_gbSgsActiveTrigger.contains(e.target)) return;
    closeGradeSgsPopover();
  }, true);
  document.addEventListener('keydown', (e) => {
    if (e.key === 'Escape' && _gbSgsActiveTrigger) {
      const trig = _gbSgsActiveTrigger;
      closeGradeSgsPopover();
      trig.focus();
    }
  });
  window.addEventListener('resize', () => {
    if (_gbSgsActiveTrigger) closeGradeSgsPopover();
  });
}

function closeGradeSgsPopover() {
  const pop = document.getElementById('gb-sgs-popover');
  if (pop) {
    pop.style.display = 'none';
    pop.classList.remove('gb-sgs-popover-up');
  }
  if (_gbSgsActiveTrigger) {
    _gbSgsActiveTrigger.setAttribute('aria-expanded', 'false');
    _gbSgsActiveTrigger.classList.remove('popover-open');
    _gbSgsActiveTrigger = null;
  }
  if (_gbSgsScrollWrapper) {
    _gbSgsScrollWrapper.removeEventListener('scroll', _onGradeSgsWrapperScroll);
    _gbSgsScrollWrapper = null;
  }
}

function openGradeSgsPopover(triggerEl, sid) {
  if (!triggerEl) return;
  const existingPop = document.getElementById('gb-sgs-popover');
  if (_gbSgsActiveTrigger === triggerEl && existingPop && existingPop.style.display !== 'none') {
    closeGradeSgsPopover();
    return;
  }

  closeGradeSgsPopover();
  _ensureGradeSgsPopoverListeners();

  const defaultSubj = (appState.settings && appState.settings.subjects && appState.settings.subjects[0] && appState.settings.subjects[0].code) || '';
  const subj = appState.activeSubject || defaultSubj;
  const room = appState.activeClassroom || (appState.settings && appState.settings.classrooms && appState.settings.classrooms[0]) || '';
  const sidStr = String(sid);
  const key = subj + '_' + room + '_' + sidStr;
  let rec = appState.gradebook[key];
  if (!rec) {
    const student = (appState.students || []).find(s => String(s.studentId) === sidStr && s.classroom === room);
    rec = student ? getOrCreateGradeRecord(student) : { sgsStatus: 'ปกติ', grade: '0' };
  }

  const curStatus = rec.sgsStatus || 'ปกติ';
  const autoPreview = curStatus === 'ปกติ'
    ? rec.grade
    : calculateGradeRecord({ ...rec, sgsStatus: 'ปกติ', note: '' }).grade;

  let pop = existingPop;
  if (!pop) {
    pop = document.createElement('div');
    pop.id = 'gb-sgs-popover';
    pop.className = 'gb-sgs-popover';
    pop.setAttribute('role', 'listbox');
    pop.setAttribute('aria-label', 'เลือกสถานะ SGS');
    document.body.appendChild(pop);
  }

  const sidJs = escJsStr(sidStr);
  pop.innerHTML = SGS_STATUS_OPTIONS.map(opt => {
    const isActive = curStatus === opt;
    const label = SGS_POPOVER_META[opt] || opt;
    const badgeText = opt === 'ปกติ' ? autoPreview : opt;
    const badgeClass = opt === 'ปกติ' ? getGradeBadgeClass(autoPreview) : getGradeBadgeClass(opt);
    const optJs = escJsStr(opt);
    return `
      <button type="button"
        class="gb-sgs-opt${isActive ? ' active' : ''}"
        role="option"
        aria-selected="${isActive ? 'true' : 'false'}"
        onclick="selectGradeSgsOption('${sidJs}', '${optJs}')">
        <span class="gb-sgs-opt-badge ${badgeClass}">${esc(badgeText)}</span>
        <span class="gb-sgs-opt-title">${esc(label)}</span>
        ${isActive ? '<span class="gb-sgs-opt-check" aria-hidden="true">✓</span>' : ''}
      </button>
    `;
  }).join('');

  pop.style.visibility = 'hidden';
  pop.style.display = 'flex';

  const popRect = pop.getBoundingClientRect();
  const trigRect = triggerEl.getBoundingClientRect();
  const vw = window.innerWidth;
  const vh = window.innerHeight;
  const margin = 10;
  const gap = 6;

  const spaceBelow = vh - trigRect.bottom - margin;
  const spaceAbove = trigRect.top - margin;
  let top;
  if (spaceBelow < popRect.height + gap && spaceAbove > spaceBelow) {
    top = Math.max(margin, trigRect.top - popRect.height - gap);
    pop.classList.add('gb-sgs-popover-up');
  } else {
    top = Math.max(margin, Math.min(vh - popRect.height - margin, trigRect.bottom + gap));
    pop.classList.remove('gb-sgs-popover-up');
  }
  const left = Math.max(margin, Math.min(trigRect.right - popRect.width, vw - popRect.width - margin));

  pop.style.top = Math.round(top) + 'px';
  pop.style.left = Math.round(left) + 'px';
  pop.style.visibility = 'visible';

  _gbSgsActiveTrigger = triggerEl;
  triggerEl.setAttribute('aria-expanded', 'true');
  triggerEl.classList.add('popover-open');

  _gbSgsScrollWrapper = triggerEl.closest('.gradebook-table-wrapper');
  if (_gbSgsScrollWrapper) {
    _gbSgsScrollWrapper.addEventListener('scroll', _onGradeSgsWrapperScroll, { passive: true });
  }
}

function selectGradeSgsOption(sid, status) {
  updateGradebookCell(sid, 'sgsStatus', status);
  closeGradeSgsPopover();
}

let _gbStatsTimer = null;
function scheduleGradebookStatsBarUpdate(delay = 150) {
  if (_gbStatsTimer) clearTimeout(_gbStatsTimer);
  _gbStatsTimer = setTimeout(() => {
    _gbStatsTimer = null;
    updateGradebookStatsBarDOM();
  }, delay);
}

/**
 * คำนวณและอัปเดตสถิติผลการเรียนด้านบน
 */
function updateGradebookStatsBarDOM() {
  if (_gbStatsTimer) {
    clearTimeout(_gbStatsTimer);
    _gbStatsTimer = null;
  }
  const students = getFilteredStudents();
  const subj = appState.activeSubject || (DEFAULT_SUBJECTS[0] && DEFAULT_SUBJECTS[0].code) || 'ว101';
  const room = appState.activeClassroom || (DEFAULT_CLASSROOMS && DEFAULT_CLASSROOMS[0]) || 'ม.1/1';

  let countAll = students.length;
  let dist = { '4': 0, '3.5': 0, '3': 0, '2.5': 0, '2': 0, '1.5': 0, '1': 0, '0': 0, 'ร': 0, 'มส': 0, 'ขส': 0, 'ผ': 0, 'มผ': 0 };
  let g3Plus = 0;

  students.forEach(s => {
    const key = subj + '_' + room + '_' + String(s.studentId);
    const rec = appState.gradebook[key] || getOrCreateGradeRecord(s);
    const g = String(rec.grade);
    if (dist[g] !== undefined) {
      dist[g]++;
    } else if (rec.sgsStatus && dist[rec.sgsStatus] !== undefined) {
      dist[rec.sgsStatus]++;
    } else {
      dist['0']++;
    }
    if (g === '4' || g === '3.5' || g === '3') {
      g3Plus++;
    }
  });

  const bar = document.getElementById('gradebook-stats-bar');
  if (!bar) return;

  const pct = (n) => countAll > 0 ? ((n / countAll) * 100).toFixed(1) + '%' : '0%';
  const specialTotal = dist['ร'] + dist['มส'] + dist['ขส'] + dist['ผ'] + dist['มผ'];
  const specialBreakdown = SGS_SPECIAL_STATUSES
    .filter(st => dist[st] > 0)
    .map(st => `${st} ${dist[st]}`)
    .join(' • ');
  const specialSummaryHtml = specialBreakdown
    ? `สถานะพิเศษ: <strong>${specialTotal}</strong> <small>(${specialBreakdown})</small>`
    : `ร/มส/ขส: <strong>0</strong>`;
  const hasDangerSpecial = (dist['ร'] + dist['มส'] + dist['ขส'] + dist['มผ']) > 0;

  bar.innerHTML = `
    <div class="gb-stats-row-top-unified">
      <span>👥 ทั้งหมด <strong>${countAll}</strong> คน</span>
      <span class="sep-dot">•</span>
      <span class="g3-stat">🌟 เกรด 3+ <strong>${g3Plus}</strong> (${pct(g3Plus)})</span>
      <span class="sep-dot">•</span>
      <span class="${hasDangerSpecial ? 'res-stat danger' : 'res-stat'}">${specialSummaryHtml}</span>
    </div>
    <div class="gb-stats-grid-2rows">
      <div class="gb-grid-subrow">
        <span class="gb-grade-chip"><strong class="grade-badge-4">เกรด 4:</strong> ${dist['4']} <small>(${pct(dist['4'])})</small></span>
        <span class="gb-grade-chip"><strong class="grade-badge-3">3.5:</strong> ${dist['3.5']} <small>(${pct(dist['3.5'])})</small></span>
        <span class="gb-grade-chip"><strong class="grade-badge-3">3:</strong> ${dist['3']} <small>(${pct(dist['3'])})</small></span>
        <span class="gb-grade-chip"><strong class="grade-badge-2">2.5:</strong> ${dist['2.5']} <small>(${pct(dist['2.5'])})</small></span>
      </div>
      <div class="gb-grid-subrow">
        <span class="gb-grade-chip"><strong class="grade-badge-2">เกรด 2:</strong> ${dist['2']} <small>(${pct(dist['2'])})</small></span>
        <span class="gb-grade-chip"><strong class="grade-badge-1">1.5:</strong> ${dist['1.5']} <small>(${pct(dist['1.5'])})</small></span>
        <span class="gb-grade-chip"><strong class="grade-badge-1">1:</strong> ${dist['1']} <small>(${pct(dist['1'])})</small></span>
        <span class="gb-grade-chip"><strong class="grade-badge-0">0:</strong> ${dist['0']} <small>(${pct(dist['0'])})</small></span>
      </div>
    </div>
  `;
}

/**
 * เรนเดอร์หน้าจอ ทะเบียนคะแนน & ตัดเกรด (SGS Gradebook View)
 */
function renderGradebook(container) {
  closeGradeSgsPopover();
  const students = getFilteredStudents();
  const activeSubj = getActiveSubjectObj();
  const subCfg = getSubjectConfig(appState.activeSubject);
  const ratio = subCfg.ratio || '70/30';
  const is8020 = (ratio === '80/20');

  // ห้องเรียนเฉพาะวิชานี้
  const classrooms = getClassroomsForSubject(appState.activeSubject);

  let tableRowsHtml = '';
  if (students.length === 0) {
    tableRowsHtml = `
      <tr>
        <td colspan="19" style="text-align: center; padding: 3rem; color: var(--text-secondary);">
          <div style="font-size: 2.5rem; margin-bottom: 0.5rem;">📂</div>
          <p>ยังไม่มีรายชื่อนักเรียนในห้อง ${esc(appState.activeClassroom)}</p>
          <div style="display: flex; gap: 0.5rem; justify-content: center; margin-top: 1rem;">
            <button class="btn btn-primary btn-sm" onclick="pullFromGoogleSheets(true)">📥 ดึงข้อมูลจาก Google Sheets</button>
            <button class="btn btn-secondary btn-sm" onclick="switchTab('students')">👥 จัดการรายชื่อนักเรียน</button>
          </div>
        </td>
      </tr>
    `;
  } else {
    const inputAttr = gbfEnabled ? 'readonly inputmode="none"' : 'inputmode="decimal"';
    const noteAttr = 'inputmode="text"';
    const roomAssignments = (appState.assignments || []).filter(a => {
      const aSubj = a.subject || appState.activeSubject;
      return aSubj === appState.activeSubject && a.classroom === appState.activeClassroom;
    });

    tableRowsHtml = students.map((s, idx) => {
      const rec = getOrCreateGradeRecord(s);
      const warn = getGradebookRowWarning(rec, appState.activeSubject, appState.activeClassroom, String(s.studentId), roomAssignments);
      const ov = getGradebookOverflowState(rec);
      const inpOvAttr = (col) => ov.inputs[col].over ? `title="${esc(ov.inputs[col].title)}"` : '';
      const inpOvCls = (col) => ov.inputs[col].over ? ' gb-input-overflow' : '';
      const sumOvAttr = (sec) => ov[sec].over ? `title="${esc(ov[sec].title)}"` : '';
      const sumOvCls = (sec) => ov[sec].over ? ' gb-sum-overflow' : '';
      const sidJs = escJsStr(s.studentId);
      const gbSearchHaystack = `${s.no || idx + 1} ${s.studentId} ${s.fullName}`.toLowerCase();
      const hasOverflow = Boolean(ov.pre.over || ov.mid.over || ov.post.over || ov.final.over || ov.inputs.attPre.over || ov.inputs.attPost.over);
      const isFinalZero = (Number(rec.finalRaw) || 0) === 0;
      const isSpecial = Boolean(rec.sgsStatus && rec.sgsStatus !== 'ปกติ');
      const hasIssue = Boolean(hasOverflow || warn.hasWarning || isSpecial);
      return `
        <tr id="gb-row-${esc(s.studentId)}"
            data-search="${esc(gbSearchHaystack)}"
            data-issue="${hasIssue ? '1' : '0'}"
            data-overflow="${hasOverflow ? '1' : '0'}"
            data-final0="${isFinalZero ? '1' : '0'}"
            data-special="${isSpecial ? '1' : '0'}">
          <!-- ข้อมูลนักเรียน (Sticky) -->
          <td class="gb-sticky-no">${esc(s.no || idx + 1)}</td>
          <td class="gb-sticky-id">${esc(s.studentId)}</td>
          <td class="gb-sticky-name">
            <span class="gb-name-wrap">
              <span class="gb-name-text">${esc(s.fullName)}</span>
              <span class="gb-row-warn-dot" style="display: ${warn.hasWarning ? 'inline-flex' : 'none'};" title="${esc(warn.title)}" aria-label="${esc(warn.title)}">⚠️</span>
            </span>
          </td>

          <!-- ก่อนกลางภาค -->
          <td>
            <input type="number" step="0.5" min="0" max="10" class="gb-score-input${inpOvCls('attPre')}" 
              data-row="${idx}" data-col="attPre" data-sid="${esc(s.studentId)}"
              tabindex="${1000 + idx}" ${inputAttr} enterkeyhint="next" ${inpOvAttr('attPre')}
              value="${rec.attPre}" 
              onfocus="this.select()"
              onkeydown="handleGradebookKeyDown(event, ${idx}, 'attPre')"
              onchange="updateGradebookCell('${sidJs}', 'attPre', this.value)" 
              >
          </td>
          <td>
            <input type="number" step="0.5" min="0" max="30" class="gb-score-input${inpOvCls('workPre')}" 
              data-row="${idx}" data-col="workPre" data-sid="${esc(s.studentId)}"
              tabindex="${1100 + idx}" ${inputAttr} enterkeyhint="next" ${inpOvAttr('workPre')}
              value="${rec.workPre}" 
              onfocus="this.select()"
              onkeydown="handleGradebookKeyDown(event, ${idx}, 'workPre')"
              onchange="updateGradebookCell('${sidJs}', 'workPre', this.value)" 
              >
          </td>
          <td class="td-calc gb-sum-pre${sumOvCls('pre')}" ${sumOvAttr('pre')}>${rec.sumPre}</td>

          <!-- กลางภาค (ตัดตัวหารออกแล้ว: ข้อเขียนหารมาแล้ว + คะแนนช่วย) -->
          <td>
            <input type="number" step="0.5" min="0" max="20" class="gb-score-input${inpOvCls('midRaw')}" 
              data-row="${idx}" data-col="midRaw" data-sid="${esc(s.studentId)}"
              tabindex="${1200 + idx}" ${inputAttr} enterkeyhint="next" ${inpOvAttr('midRaw')}
              value="${rec.midRaw}" 
              onfocus="this.select()"
              onkeydown="handleGradebookKeyDown(event, ${idx}, 'midRaw')"
              onchange="updateGradebookCell('${sidJs}', 'midRaw', this.value)" 
              >
          </td>
          <td>
            <input type="number" step="0.5" min="0" max="30" class="gb-score-input mini${inpOvCls('midHelp')}" 
              data-row="${idx}" data-col="midHelp" data-sid="${esc(s.studentId)}"
              tabindex="${1300 + idx}" ${inputAttr} enterkeyhint="next" ${inpOvAttr('midHelp')}
              value="${rec.midHelp || 0}" 
              onfocus="this.select()"
              onkeydown="handleGradebookKeyDown(event, ${idx}, 'midHelp')"
              onchange="updateGradebookCell('${sidJs}', 'midHelp', this.value)" 
              >
          </td>
          <td class="td-calc gb-mid-score${sumOvCls('mid')}" ${sumOvAttr('mid')} style="color: #92400E; font-weight: 700;">${rec.midScore}</td>

          <!-- หลังกลางภาค -->
          <td>
            <input type="number" step="0.5" min="0" max="10" class="gb-score-input${inpOvCls('attPost')}" 
              data-row="${idx}" data-col="attPost" data-sid="${esc(s.studentId)}"
              tabindex="${1400 + idx}" ${inputAttr} enterkeyhint="next" ${inpOvAttr('attPost')}
              value="${rec.attPost}" 
              onfocus="this.select()"
              onkeydown="handleGradebookKeyDown(event, ${idx}, 'attPost')"
              onchange="updateGradebookCell('${sidJs}', 'attPost', this.value)" 
              >
          </td>
          <td>
            <input type="number" step="0.5" min="0" max="30" class="gb-score-input${inpOvCls('workPost')}" 
              data-row="${idx}" data-col="workPost" data-sid="${esc(s.studentId)}"
              tabindex="${1500 + idx}" ${inputAttr} enterkeyhint="next" ${inpOvAttr('workPost')}
              value="${rec.workPost}" 
              onfocus="this.select()"
              onkeydown="handleGradebookKeyDown(event, ${idx}, 'workPost')"
              onchange="updateGradebookCell('${sidJs}', 'workPost', this.value)" 
              >
          </td>
          <td class="td-calc gb-sum-post${sumOvCls('post')}" ${sumOvAttr('post')}>${rec.sumPost}${(Number(rec.bonusPost) || 0) > 0 ? `<span class="gb-bonus-badge" title="รวมคะแนนพิเศษ +${rec.bonusPost}">⭐+${rec.bonusPost}</span>` : ''}</td>

          <!-- รวมระหว่างภาค -->
          <td class="td-term-total gb-term-score">${rec.termScore}</td>

          <!-- ปลายภาค (ตัดช่องตัวหารออก โดยใช้ตัวหารจากหัวข้อตาราง) -->
          <td>
            <input type="number" step="0.5" min="0" max="60" class="gb-score-input${inpOvCls('finalRaw')}" 
              data-row="${idx}" data-col="finalRaw" data-sid="${esc(s.studentId)}"
              tabindex="${1600 + idx}" ${inputAttr} enterkeyhint="next" ${inpOvAttr('finalRaw')}
              value="${rec.finalRaw}" 
              onfocus="this.select()"
              onkeydown="handleGradebookKeyDown(event, ${idx}, 'finalRaw')"
              onchange="updateGradebookCell('${sidJs}', 'finalRaw', this.value)" 
              >
          </td>
          <td>
            <input type="number" step="0.5" min="0" max="30" class="gb-score-input mini${inpOvCls('finalHelp')}" 
              data-row="${idx}" data-col="finalHelp" data-sid="${esc(s.studentId)}"
              tabindex="${1700 + idx}" ${inputAttr} enterkeyhint="next" ${inpOvAttr('finalHelp')}
              value="${rec.finalHelp || 0}" 
              onfocus="this.select()"
              onkeydown="handleGradebookKeyDown(event, ${idx}, 'finalHelp')"
              onchange="updateGradebookCell('${sidJs}', 'finalHelp', this.value)" 
              >
          </td>
          <td class="td-calc gb-final-score${sumOvCls('final')}" ${sumOvAttr('final')} style="color: #6B21A8; font-weight: 700;">${rec.finalScore}</td>

          <!-- รวม 100 คะแนน -->
          <td class="td-grand-total gb-total-score">${rec.totalScore}</td>

          <!-- ผลการเรียน (เกรด + สถานะ SGS Popover) & หมายเหตุ -->
          <td class="td-grade-cell td-grade-val">
            <button type="button" class="gb-grade-trigger"
              data-sid="${esc(s.studentId)}"
              aria-haspopup="listbox"
              aria-expanded="false"
              title="คลิกเพื่อเลือกสถานะ SGS"
              onclick="openGradeSgsPopover(this, '${sidJs}')">
              <span class="gb-grade-badge gb-grade-val ${getGradeBadgeClass(rec.grade)}">${esc(rec.grade)}</span>
            </button>
          </td>
          <td class="td-note-cell">
            <input type="text" class="gb-score-input gb-note-input" 
              data-row="${idx}" data-col="note" data-sid="${esc(s.studentId)}"
              tabindex="${1800 + idx}" ${noteAttr} enterkeyhint="next"
              value="${esc(rec.note || '')}" 
              placeholder="" 
              onfocus="this.select()"
              onkeydown="handleGradebookKeyDown(event, ${idx}, 'note')"
              onchange="updateGradebookCell('${sidJs}', 'note', this.value)"
              >
          </td>
        </tr>
      `;
    }).join('');
  }

  const orphanCount = (appState.orphanGradebookRecords && Object.keys(appState.orphanGradebookRecords).length) || 0;

  container.innerHTML = `
    <div class="gradebook-container">
      ${orphanCount > 0 ? `
        <div style="display: flex; justify-content: space-between; align-items: center; padding: 0.65rem 1rem; margin-bottom: 0.75rem; border-radius: var(--radius-md); background: rgba(245, 158, 11, 0.12); border: 1px solid rgba(245, 158, 11, 0.3); font-size: 0.85rem; color: #b45309; flex-wrap: wrap; gap: 0.5rem;">
          <span>⚠️ มีคะแนนบันทึกตกค้าง <strong>${orphanCount}</strong> รายการ (เนื่องจากห้องหรือรหัสถูกปรับเปลี่ยน ระบบสำรองไว้ปลอดภัย)</span>
          <button type="button" class="btn btn-sm btn-primary" style="padding: 0.25rem 0.65rem; font-size: 0.8rem;" onclick="showOrphanRecordsModal()">
            🔍 ตรวจสอบ / กู้คืน
          </button>
        </div>
      ` : ''}
      <!-- Gradebook Toolbar -->
      <div class="gradebook-toolbar">
        <div class="ratio-toolbar-row">
          <div class="ratio-switcher">
            <button class="ratio-btn ${!is8020 ? 'active' : ''}" onclick="setGradebookRatio('70/30')">70/30</button>
            <button class="ratio-btn ${is8020 ? 'active' : ''}" onclick="setGradebookRatio('80/20')">80/20</button>
          </div>
          <span class="ratio-pill-hint">
            ${is8020 ? 'ระหว่าง 80 + ปลาย 20' : 'ระหว่าง 70 + ปลาย 30'}
          </span>
          <div class="quick-search-box gb-search-box">
            <span class="quick-search-icon" aria-hidden="true">🔍</span>
            <input type="search" id="gradebook-student-search" class="quick-search-input"
              placeholder="ค้นหาเลขที่ / รหัส / ชื่อ..."
              value="${esc(appState.gradebookSearchQuery || '')}"
              oninput="handleGradebookSearch(this.value)"
              onkeydown="if (event.key === 'Enter') { event.preventDefault(); jumpToFirstGradebookMatch(); }"
              aria-label="ค้นหานักเรียนในทะเบียนคะแนน">
            <span class="quick-search-count" id="gradebook-search-count"></span>
          </div>
        </div>

        <div class="gb-action-btn-group">
          <button type="button" class="btn btn-secondary btn-sm ${gbfEnabled ? 'active' : ''}" onclick="toggleGradebookFloatingMode()" id="gb-toggle-keypad-btn" data-tooltip="เปิด/ปิด แป้นพิมพ์ลอย">
            ${gbfEnabled ? '📱 แป้นลอย (ON)' : '⌨️ แป้นระบบ (OFF)'}
          </button>
          <button class="btn btn-secondary btn-sm" onclick="syncWorkScoresFromCheckWork()" data-tooltip="ดึงคะแนนจากภาระงานอัตโนมัติ">
            <span>🔄</span> ดึงคะแนนเช็คงาน
          </button>
          <button class="btn btn-primary btn-sm" onclick="saveGradebookToSheet()" data-tooltip="บันทึกคะแนนห้องนี้ลงชีท">
            <span>💾</span> บันทึก ${esc(appState.activeClassroom)}
          </button>

          <button type="button" class="btn btn-secondary btn-sm sgs-transfer-trigger-btn" onclick="openSgsTransferModal()" data-tooltip="คัดลอกชุดคะแนนห้องนี้ส่งไปวางในเว็บ SGS">
            <span>🚀</span> ส่งไป SGS
          </button>
          <button class="btn btn-secondary btn-sm" onclick="window.print()">
            <span>🖨️</span> พิมพ์ ปพ.5
          </button>
        </div>
      </div>

      <!-- Live Grade Stats Bar -->
      <!-- Quick Issue Filters -->
      <div class="gb-quick-filter-bar" id="gb-quick-filter-bar" role="group" aria-label="ตัวกรองด่วนหน้าตัดเกรด"></div>

      <div class="gradebook-stats-bar" id="gradebook-stats-bar">
        <!-- Rendered by updateGradebookStatsBarDOM() -->
      </div>

      <!-- Panoramic Landscape Grade Table -->
      <div class="gradebook-table-wrapper">
        <table class="gb-table">
          <thead>
            <tr>
              <th colspan="3" class="th-sec-student">ข้อมูลนักเรียน</th>
              <th colspan="3" class="th-sec-pre">คะแนนก่อนกลางภาค</th>
              <th colspan="3" class="th-sec-mid">สอบกลางภาค</th>
              <th colspan="3" class="th-sec-post">คะแนนหลังกลางภาค</th>
              <th colspan="1" class="th-sec-term">ระหว่างภาค</th>
              <th colspan="3" class="th-sec-final">
                <div class="final-header-with-div">
                  <span>สอบปลายภาค</span>
                  <span class="final-div-badge" data-tooltip="ตัวหารคะแนนปลายภาค (เช่น 2 หรือ 3)">
                    <span>(÷</span>
                    <input type="number" step="0.5" min="1" max="20" class="gb-div-header-input"
                      value="${subCfg.finalDivisor || 2}"
                      onchange="updateGlobalFinalDivisor(this.value)"
                      onfocus="this.select()"
                     >
                    <span>)</span>
                  </span>
                </div>
              </th>
              <th colspan="1" class="th-sec-total">รวม 100</th>
              <th colspan="2" class="th-sec-grade">ผลการเรียน</th>
            </tr>
            <tr>
              <!-- ข้อมูลนักเรียน -->
              <th class="gb-sticky-no">เลขที่</th>
              <th class="gb-sticky-id">รหัส</th>
              <th class="gb-sticky-name">ชื่อ - สกุล</th>

              <!-- ก่อนกลางภาค -->
              <th>
                <div class="gb-th-att-wrap">
                  <span>มา (10)</span>
                  <button type="button" class="gb-bulk-att-btn" onclick="openBulkFillAttendanceModal('attPre')" data-tooltip="กรอกคะแนนมาเรียนก่อนกลางภาคทั้งห้อง">ทั้งห้อง</button>
                </div>
              </th>
              <th>งาน</th>
              <th style="font-weight: 700;">รวม</th>

              <!-- สอบกลางภาค (ไม่มีตัวหารแล้ว) -->
              <th>ข้อเขียน</th>
              <th>คะแนน</th>
              <th style="font-weight: 700;">สรุปกลาง</th>

              <!-- หลังกลางภาค -->
              <th>
                <div class="gb-th-att-wrap">
                  <span>มา (10)</span>
                  <button type="button" class="gb-bulk-att-btn" onclick="openBulkFillAttendanceModal('attPost')" data-tooltip="กรอกคะแนนมาเรียนหลังกลางภาคทั้งห้อง">ทั้งห้อง</button>
                </div>
              </th>
              <th>งาน</th>
              <th style="font-weight: 700;">รวม</th>

              <!-- รวมระหว่างภาค -->
              <th class="gb-th-compact" style="font-weight: 800; color: #1E3A8A;"><span class="gb-th-stack"><span class="gb-th-num">(${is8020 ? 80 : 70})</span><span>รวม</span></span></th>

              <!-- สอบปลายภาค (ตัดช่องตัวหารออก โดยนำตัวหารไปไว้ที่หัวข้อตาราง) -->
              <th>ข้อเขียน</th>
              <th>คะแนน</th>
              <th class="gb-th-compact" style="font-weight: 700;"><span class="gb-th-stack"><span class="gb-th-num">(${is8020 ? 20 : 30})</span><span>สรุปปลาย</span></span></th>

              <!-- รวมทั้งสิ้น -->
              <th style="font-weight: 900; color: #166534;">รวม (100)</th>

              <!-- เกรด (คลิกเปลี่ยนสถานะ SGS) & หมายเหตุ -->
              <th>เกรด</th>
              <th class="gb-th-note">หมายเหตุ</th>
            </tr>
          </thead>
          <tbody>
            ${tableRowsHtml}
          </tbody>
        </table>
      </div>
    </div>
  `;

  updateGradebookStatsBarDOM();
  updateGradebookQuickFilterBar();
  applyGradebookRowFilters();
}

function autoDismissNavHint() {
  if (window._navHintTimer) clearTimeout(window._navHintTimer);
  window._navHintTimer = setTimeout(() => {
    closeGradebookNavHint();
  }, 7000);
}

function closeGradebookNavHint() {
  const hint = document.getElementById('gb-nav-hint');
  if (hint) {
    hint.style.opacity = '0';
    hint.style.transform = 'translate(-50%, -15px)';
    setTimeout(() => { if (hint && hint.parentNode) hint.remove(); }, 350);
  }
}

/**
 * สลับห้องเรียนในหน้าทะเบียนคะแนน
 */
function switchGradebookClassroom(classroom) {
  appState.activeClassroom = classroom;
  saveLocalState();
  renderApp();
}

/**
 * บันทึกคะแนนทั้งหมดลง Google Sheets ในชีท Gradebook (รองรับทั้งโหมดกดปุ่มเองและ Auto-Sync เงียบ)
 */
async function saveGradebookToSheet(options = {}) {
  const silent = !!(options && options.silent);
  const allRecords = !!(options && options.allRecords);

  if (!appState.settings.gasUrl) {
    if (!silent) {
      showModernAlert({
        title: 'ยังไม่ได้ระบุ Web App URL',
        message: 'โปรดระบุ Google Apps Script Web App API URL ในหน้าตั้งค่าก่อนบันทึกลงชีท',
        icon: '⚙️'
      });
    }
    return false;
  }

  if (appState.isSyncing) {
    if (silent) {
      pendingSyncType = mergePendingSyncType(pendingSyncType, 'gradebook');
      return false;
    }
    if (activeSyncPromise) {
      try { await activeSyncPromise; } catch (_) {}
    }
  }

  // สร้าง/อัปเดตเรคคอร์ดของห้องปัจจุบันให้ครบก่อนส่ง
  const activeStudents = getFilteredStudents();
  activeStudents.forEach(s => getOrCreateGradeRecord(s));

  const validRecords = Object.values(appState.gradebook || {}).filter(r => {
    if (!r) return false;
    const validRooms = getClassroomsForSubject(r.subject);
    const studentExists = (appState.students || []).some(
      s => String(s.studentId) === String(r.studentId) && s.classroom === r.classroom
    );
    return validRooms.includes(r.classroom) && studentExists;
  });

  const recordsToSave = allRecords || validRecords.length > 0
    ? validRecords
    : activeStudents.map(s => getOrCreateGradeRecord(s));

  if (recordsToSave.length === 0) {
    if (!silent) {
      showToast('⚠️ ไม่พบข้อมูลนักเรียนในห้องนี้');
    }
    return false;
  }

  if (!silent) {
    showToast(`⏳ กำลังบันทึกทะเบียนคะแนนลง Google Sheets (${recordsToSave.length} รายการ)...`);
  }

  const startVersion = dirtyVersion;
  appState.isSyncing = true;
  updateSyncIndicator('syncing');

  const runSync = async () => {
    try {
      await gasPostJson(appState.settings.gasUrl, {
        action: 'saveGradebook',
        token: appState.settings.apiToken || '',
        records: recordsToSave
      });

      dirtySlices.gradebook = false;
      if (dirtyVersion === startVersion && !dirtySlices.submissions && !dirtySlices.full && !pendingSyncType) {
        appState.isDirty = false;
        saveLocalState();
        updateSyncIndicator('saved');
      } else {
        updateSyncIndicator('dirty');
      }
      if (!silent) {
        showToast(`✅ บันทึกทะเบียนคะแนน (${recordsToSave.length} รายการ) ลง Google Sheets สำเร็จ`);
      }
      return true;
    } catch (err) {
      updateSyncIndicator('offline');
      console.error('Save gradebook error:', err);
      if (!silent) {
        showModernAlert({
          title: 'เกิดข้อผิดพลาดในการเชื่อมต่อ',
          message: 'ไม่สามารถเชื่อมต่อกับ Google Sheets ได้: ' + err.message,
          icon: '⚠️',
          buttonClass: 'btn-danger'
        });
      }
      return false;
    } finally {
      appState.isSyncing = false;
      activeSyncPromise = null;
      if (pendingSyncType && !syncDebounceTimer) {
        setTimeout(flushPendingAutoSync, 300);
      }
    }
  };

  activeSyncPromise = runSync();
  return activeSyncPromise;
}

/**
 * ส่งออกทะเบียนคะแนนเป็น CSV ที่เข้ากันได้กับ SGS และ Excel
 */
function exportGradebookSGS() {
  const students = getFilteredStudents();
  if (students.length === 0) {
    showToast('⚠️ ไม่มีข้อมูลนักเรียนสำหรับส่งออก');
    return;
  }

  const subj = getActiveSubjectObj();
  const room = appState.activeClassroom;
  const ratio = getSubjectConfig(appState.activeSubject).ratio || '70/30';

  const headers = [
    'เลขที่', 'รหัสประจำตัว', 'ชื่อ-นามสกุล', 'ห้องเรียน', 'วิชา',
    'มา_ก่อนกลาง', 'งาน_ก่อนกลาง', 'รวมก่อนกลาง',
    'กลางภาค_ข้อเขียน', 'กลางภาค_ช่วย', 'สรุปกลางภาค',
    'มา_หลังกลาง', 'งาน_หลังกลาง', 'รวมหลังกลาง',
    'รวมระหว่างภาค',
    'ปลายภาค_ข้อเขียน', 'ปลายภาค_ตัวหาร', 'ปลายภาค_ช่วย', 'สรุปปลายภาค',
    'คะแนนรวม100', 'เกรด', 'สถานะ_SGS', 'หมายเหตุ'
  ];

  const rows = [headers];

  students.forEach(s => {
    const rec = getOrCreateGradeRecord(s);
    rows.push([
      rec.no || s.no,
      rec.studentId,
      rec.fullName,
      room,
      subj.code,
      rec.attPre,
      rec.workPre,
      rec.sumPre,
      rec.midRaw,
      rec.midHelp,
      rec.midScore,
      rec.attPost,
      rec.workPost,
      rec.sumPost,
      rec.termScore,
      rec.finalRaw,
      rec.finalDiv,
      rec.finalHelp,
      rec.finalScore,
      rec.totalScore,
      rec.grade,
      rec.sgsStatus,
      rec.note || ''
    ]);
  });

  const csvContent = '\uFEFF' + rows.map(r => 
    r.map(cell => {
      let str = sanitizeCsvCell(cell);
      if (str.includes(',') || str.includes('"') || str.includes('\n') || str.includes('\r')) {
        str = '"' + str.replace(/"/g, '""') + '"';
      }
      return str;
    }).join(',')
  ).join('\r\n');

  const blob = new Blob([csvContent], { type: 'text/csv;charset=utf-8;' });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = `ปพ5_SGS_${subj.code}_${room}_สัดส่วน${ratio.replace('/', '-')}_${new Date().toISOString().slice(0, 10)}.csv`;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  setTimeout(() => URL.revokeObjectURL(url), 1000);
  showToast('📥 ส่งออกไฟล์คะแนน SGS เรียบร้อยแล้ว');
}

// ==========================================================================
// ตัวช่วยส่งข้อมูลไปยังระบบ SGS (3 หน้า: ผลการเรียน, คุณลักษณะฯ, อ่านคิดวิเคราะห์)
// อ่านค่าอย่างเดียว ไม่แก้ไขสูตรคำนวณหรือข้อมูลใน Smart Grade
// ==========================================================================

function extractRoomGroupNumber(roomName) {
  const s = String(roomName || '').trim();
  const mSlash = s.match(/\/(\d+)\s*$/);
  if (mSlash) return mSlash[1];
  const mNum = s.match(/(\d+)\s*$/);
  return mNum ? mNum[1] : '';
}

function buildSgsTransferPayload(options = {}) {
  const roundScores = options.roundScores !== false;
  const students = getFilteredStudents();
  const subj = getActiveSubjectObj();
  const room = appState.activeClassroom || '';
  const ratio = getSubjectConfig(appState.activeSubject).ratio || '70/30';

  const fmt = (v) => {
    const n = Math.max(0, Number(v) || 0);
    return roundScores
      ? Math.round(n + Number.EPSILON)
      : Math.round((n + Number.EPSILON) * 10) / 10;
  };

  const mappedStudents = students.map(s => {
    const rec = getOrCreateGradeRecord(s);
    return {
      no: Number(rec.no || s.no) || 0,
      studentId: String(rec.studentId || s.studentId || '').trim(),
      fullName: String(rec.fullName || s.fullName || '').trim(),
      s1: fmt(rec.sumPre),
      midterm: fmt(rec.midScore),
      s10: fmt(rec.sumPost),
      final: fmt(rec.finalScore),
      totalScore: Number(rec.totalScore) || 0,
      grade: String(rec.grade !== undefined && rec.grade !== null ? rec.grade : '0'),
      sgsStatus: String(rec.sgsStatus || 'ปกติ'),
      note: String(rec.note || '').trim().slice(0, 10)
    };
  });

  return {
    format: 'SMARTGRADE_SGS_V1',
    exportedAt: new Date().toISOString(),
    schoolName: String((appState.settings && appState.settings.schoolName) || ''),
    academicYear: String((appState.settings && appState.settings.academicYear) || ''),
    term: String((appState.settings && appState.settings.term) || ''),
    subjectCode: String(options.subjectCodeOverride || (subj && subj.code) || appState.activeSubject || '').trim(),
    subjectName: String((subj && subj.name) || '').trim(),
    classroom: room,
    roomGroup: extractRoomGroupNumber(room),
    ratio,
    roundedToInt: roundScores,
    students: mappedStudents
  };
}

function closeSgsTransferModal() {
  const el = document.getElementById('sgs-transfer-modal');
  if (el) el.remove();
}

function renderSgsTransferPreviewRows(roundScores) {
  const payload = buildSgsTransferPayload({ roundScores });
  return payload.students.map(st => `
    <tr>
      <td class="sgs-col-num">${st.no}</td>
      <td class="sgs-col-id">${esc(st.studentId)}</td>
      <td class="sgs-col-name">${esc(st.fullName)}</td>
      <td class="sgs-col-num">${st.s1}</td>
      <td class="sgs-col-num">${st.midterm}</td>
      <td class="sgs-col-num">${st.s10}</td>
      <td class="sgs-col-num">${st.final}</td>
      <td class="sgs-col-grade">${esc(st.grade)}</td>
    </tr>
  `).join('');
}

function toggleSgsRoundMode(checked) {
  window._sgSgsRoundToInt = Boolean(checked);
  const tbody = document.getElementById('sgs-transfer-preview-body');
  if (tbody) {
    tbody.innerHTML = renderSgsTransferPreviewRows(window._sgSgsRoundToInt);
  }
}

function openSgsTransferModal() {
  const students = getFilteredStudents();
  if (students.length === 0) {
    showToast('⚠️ ไม่มีข้อมูลนักเรียนในห้องนี้สำหรับส่งไป SGS');
    return;
  }

  closeSgsTransferModal();
  if (typeof window._sgSgsRoundToInt !== 'boolean') {
    window._sgSgsRoundToInt = true;
  }
  const roundToInt = window._sgSgsRoundToInt;
  const subj = getActiveSubjectObj();
  const room = appState.activeClassroom || '';
  const ratio = getSubjectConfig(appState.activeSubject).ratio || '70/30';
  const maxPost = ratio === '80/20' ? 30 : 20;
  const maxFinal = ratio === '80/20' ? 20 : 30;

  const modal = document.createElement('div');
  modal.id = 'sgs-transfer-modal';
  modal.className = 'modal-overlay';
  modal.onclick = (e) => { if (e.target === modal) closeSgsTransferModal(); };
  modal.innerHTML = `
    <div class="modal-content sgs-transfer-dialog" role="dialog" aria-modal="true" aria-label="ส่งข้อมูลไปเว็บ SGS">
      <div class="modal-header">
        <div style="min-width: 0;">
          <h3 style="margin: 0; font-size: 1.02rem; font-weight: 700;">🚀 ส่งข้อมูลไปเว็บ SGS</h3>
          <div style="font-size: 0.78rem; color: var(--text-secondary); margin-top: 2px; overflow: hidden; text-overflow: ellipsis; white-space: nowrap;">
            ${esc(subj.code || '')} ${esc(subj.name || '')} • ห้อง ${esc(room)} (${students.length} คน • สัดส่วน ${esc(ratio)})
          </div>
        </div>
        <button type="button" class="btn btn-secondary btn-sm" onclick="closeSgsTransferModal()">✕</button>
      </div>

      <div class="modal-body sgs-transfer-body">
        <div class="sgs-transfer-info">
          คัดลอก 1 ครั้ง ใช้ได้กับ SGS ทั้ง 3 หน้า: <strong>บันทึกผลการเรียน</strong>, <strong>คุณลักษณะอันพึงประสงค์</strong>, และ <strong>อ่าน คิดวิเคราะห์ เขียน</strong> (ไม่กระทบสูตรคะแนนเดิม)
        </div>

        <div style="display: flex; flex-wrap: wrap; align-items: center; justify-content: space-between; gap: 0.5rem 0.85rem;">
          <label class="sgs-transfer-option" style="margin: 0;">
            <input type="checkbox" id="sgs-round-int-chk" ${roundToInt ? 'checked' : ''} onchange="toggleSgsRoundMode(this.checked)">
            <span>ปัดคะแนนเป็นจำนวนเต็มก่อนส่ง (แนะนำสำหรับ SGS)</span>
          </label>
          <label style="display: inline-flex; align-items: center; gap: 0.4rem; font-size: 0.8rem; color: var(--text-secondary);">
            <span>รหัสวิชาที่ใช้ใน SGS:</span>
            <input type="text" id="sgs-subject-code-override" class="form-input" value="${esc(subj.code || appState.activeSubject || '')}"
              placeholder="เช่น ส22162"
              title="แก้เฉพาะตอนคัดลอกส่ง SGS ไม่กระทบข้อมูลในระบบหรือ Google Sheets"
              style="width: 112px; padding: 0.25rem 0.45rem; font-size: 0.82rem; font-weight: 600;">
          </label>
        </div>
        <div style="font-size: 0.72rem; color: var(--text-secondary); margin-top: -0.25rem;">
          * หากตั้งรหัสวิชาผิด สามารถแก้ช่อง "รหัสวิชาที่ใช้ใน SGS" ได้เลย (แก้เฉพาะตอนส่งออก ไม่กระทบข้อมูลในชีท)
        </div>

        <div class="sgs-preview-table-wrap">
          <table class="sgs-preview-table">
            <thead>
              <tr>
                <th class="sgs-col-num">เลขที่</th>
                <th class="sgs-col-id">รหัส</th>
                <th class="sgs-col-name">ชื่อ-สกุล</th>
                <th class="sgs-col-num">ช่อง 1<br><small>(30)</small></th>
                <th class="sgs-col-num">กลางภาค<br><small>(20)</small></th>
                <th class="sgs-col-num">ช่อง 10<br><small>(${maxPost})</small></th>
                <th class="sgs-col-num">ปลายภาค<br><small>(${maxFinal})</small></th>
                <th class="sgs-col-grade">เกรด</th>
              </tr>
            </thead>
            <tbody id="sgs-transfer-preview-body">
              ${renderSgsTransferPreviewRows(roundToInt)}
            </tbody>
          </table>
        </div>
      </div>

      <div class="modal-footer">
        <button type="button" class="btn btn-secondary" onclick="closeSgsTransferModal()">ปิด</button>
        <button type="button" class="btn btn-primary" onclick="copySgsTransferPayload()">
          📋 คัดลอกชุดข้อมูลส่ง SGS
        </button>
      </div>
    </div>
  `;

  document.body.appendChild(modal);
}

function copySgsTransferPayload() {
  const overrideEl = document.getElementById('sgs-subject-code-override');
  const subjectCodeOverride = overrideEl ? String(overrideEl.value || '').trim() : '';
  const payload = buildSgsTransferPayload({
    roundScores: window._sgSgsRoundToInt !== false,
    subjectCodeOverride
  });
  const jsonStr = JSON.stringify(payload);
  const doneMsg = `✅ คัดลอกชุดข้อมูลส่ง SGS (${payload.subjectCode} • ${payload.students.length} คน) แล้ว — เปิดหน้า SGS แล้วกดวางในตัวช่วยได้เลย`;

  const fallbackCopy = () => {
    try {
      const ta = document.createElement('textarea');
      ta.value = jsonStr;
      ta.setAttribute('readonly', '');
      ta.style.position = 'fixed';
      ta.style.top = '-9999px';
      ta.style.opacity = '0';
      document.body.appendChild(ta);
      ta.select();
      const ok = document.execCommand('copy');
      document.body.removeChild(ta);
      if (ok) showToast(doneMsg);
      else showToast('⚠️ ไม่สามารถคัดลอกอัตโนมัติได้ กรุณาลองอีกครั้ง');
    } catch (err) {
      showToast('⚠️ คัดลอกไม่สำเร็จ: ' + (err && err.message ? err.message : 'ไม่ทราบสาเหตุ'));
    }
  };

  if (navigator.clipboard && typeof navigator.clipboard.writeText === 'function') {
    navigator.clipboard.writeText(jsonStr).then(() => {
      showToast(doneMsg);
    }).catch(() => {
      fallbackCopy();
    });
  } else {
    fallbackCopy();
  }
}

// ==========================================================================
// ส่งออกหลักฐานผลการเรียนทั้งหมดทุกรายวิชา ทุกห้อง เป็นไฟล์ Excel (.xlsx) เดียว
// แยกชีทตามรายวิชา + ชีทสรุปภาพรวม (อ่านข้อมูลอย่างเดียว ไม่กระทบสูตรเดิม)
// ==========================================================================

let _xlsxLoaderPromise = null;
function loadXlsxExporter() {
  if (window.SmartGradeXlsx && typeof window.SmartGradeXlsx.buildWorkbookBlob === 'function') {
    return Promise.resolve(window.SmartGradeXlsx);
  }
  if (_xlsxLoaderPromise) return _xlsxLoaderPromise;
  _xlsxLoaderPromise = new Promise((resolve, reject) => {
    const script = document.createElement('script');
    script.src = 'xlsx-export.js?v=97';
    script.async = true;
    script.onload = () => {
      if (window.SmartGradeXlsx && typeof window.SmartGradeXlsx.buildWorkbookBlob === 'function') {
        resolve(window.SmartGradeXlsx);
      } else {
        _xlsxLoaderPromise = null;
        reject(new Error('ไม่พบโมดูลส่งออก Excel (xlsx-export.js)'));
      }
    };
    script.onerror = () => {
      _xlsxLoaderPromise = null;
      reject(new Error('โหลดไฟล์ xlsx-export.js ไม่สำเร็จ'));
    };
    document.head.appendChild(script);
  });
  return _xlsxLoaderPromise;
}

function computeReadOnlyGradeRecordForExport(subjCode, room, student) {
  const sid = String((student && student.studentId) || '');
  const key = subjCode + '_' + room + '_' + sid;
  const subCfg = getSubjectConfig(subjCode);
  const work = computeStudentAssignmentWorkScores(subjCode, room, sid);
  const existing = (appState.gradebook && appState.gradebook[key]) || null;

  const rec = existing
    ? { ...existing, subject: subjCode, classroom: room, studentId: sid, no: student.no || existing.no || 1, fullName: student.fullName || existing.fullName || '' }
    : {
        subject: subjCode,
        classroom: room,
        studentId: sid,
        no: student.no || 1,
        fullName: student.fullName || '',
        attPre: 0,
        workPre: work.workPre,
        midRaw: 0,
        midHelp: 0,
        attPost: 0,
        workPost: work.workPost,
        finalRaw: 0,
        finalDiv: subCfg.finalDivisor || 2,
        finalHelp: 0,
        sgsStatus: 'ปกติ',
        note: '',
        isManualWork: false,
        _autoWork: work.preCount > 0,
        isManualWorkPost: false,
        _autoWorkPost: work.postCount > 0
      };

  if (existing) {
    if (work.preCount > 0 && !rec.isManualWork) rec.workPre = work.workPre;
    else if (work.preCount === 0 && rec._autoWork && !rec.isManualWork) rec.workPre = 0;

    if (work.postCount > 0 && !rec.isManualWorkPost) rec.workPost = work.workPost;
    else if (work.postCount === 0 && rec._autoWorkPost && !rec.isManualWorkPost) rec.workPost = 0;
  }

  return calculateGradeRecord(rec, subCfg.ratio);
}

async function exportAllGradesToExcel() {
  try {
    showToast('⏳ กำลังสร้างไฟล์ Excel หลักฐานเกรดทั้งหมด...');
    const exporter = await loadXlsxExporter();

    const subjects = (appState.settings && Array.isArray(appState.settings.subjects) && appState.settings.subjects.length > 0)
      ? appState.settings.subjects
      : DEFAULT_SUBJECTS;

    const summaryHeaders = [
      'รหัสวิชา', 'ชื่อวิชา', 'สัดส่วน', 'ห้องเรียน', 'นักเรียน (คน)', 'คะแนนเฉลี่ย',
      'เกรด 4', '3.5', '3', '2.5', '2', '1.5', '1', '0', 'ร', 'มส', 'ขส', 'ผ', 'มผ',
      'เกรด 3+ (คน)', 'ร้อยละ 3+ (%)'
    ];
    const summaryRows = [summaryHeaders];
    const summaryColWidths = [12, 24, 9, 10, 12, 12, 8, 7, 7, 7, 7, 7, 7, 7, 6, 6, 6, 6, 6, 12, 12];

    const gradeHeaders = [
      'ห้องเรียน', 'เลขที่', 'รหัสประจำตัว', 'ชื่อ-นามสกุล',
      'มา_ก่อนกลาง', 'งาน_ก่อนกลาง', 'รวมก่อนกลาง',
      'กลางภาค_ข้อเขียน', 'กลางภาค_คะแนน', 'สรุปกลางภาค',
      'มา_หลังกลาง', 'งาน_หลังกลาง', 'คะแนนพิเศษ', 'รวมหลังกลาง',
      'รวมระหว่างภาค',
      'ปลายภาค_ข้อเขียน', 'ปลายภาค_ตัวหาร', 'ปลายภาค_คะแนน', 'สรุปปลายภาค',
      'คะแนนรวม100', 'เกรด', 'สถานะ_SGS', 'หมายเหตุ'
    ];
    const gradeColWidths = [10, 7, 13, 24, 11, 11, 11, 13, 12, 11, 11, 11, 10, 11, 12, 13, 11, 12, 11, 12, 8, 10, 18];

    const subjectSheets = [];
    const grandDist = { '4': 0, '3.5': 0, '3': 0, '2.5': 0, '2': 0, '1.5': 0, '1': 0, '0': 0, 'ร': 0, 'มส': 0, 'ขส': 0, 'ผ': 0, 'มผ': 0 };
    let grandTotalStudents = 0;
    let grandScoreSum = 0;
    let totalRoomRows = 0;

    subjects.forEach((sub) => {
      if (!sub || !sub.code) return;
      const subjCode = String(sub.code).trim();
      const subjName = String(sub.name || '').trim();
      const subCfg = getSubjectConfig(subjCode);
      const ratio = subCfg.ratio || '70/30';
      const rooms = sortClassroomNames(getClassroomsForSubject(subjCode));

      const rows = [gradeHeaders];
      let subjectStudentCount = 0;

      rooms.forEach((room) => {
        const roomStudents = (appState.students || [])
          .filter(s => s.classroom === room)
          .slice()
          .sort((a, b) => (Number(a.no) || 0) - (Number(b.no) || 0));

        if (roomStudents.length === 0) return;

        const dist = { '4': 0, '3.5': 0, '3': 0, '2.5': 0, '2': 0, '1.5': 0, '1': 0, '0': 0, 'ร': 0, 'มส': 0, 'ขส': 0, 'ผ': 0, 'มผ': 0 };
        let scoreSum = 0;

        roomStudents.forEach((st) => {
          const rec = computeReadOnlyGradeRecordForExport(subjCode, room, st);
          const gKey = String(rec.grade || '0');
          if (dist[gKey] !== undefined) dist[gKey]++;
          if (grandDist[gKey] !== undefined) grandDist[gKey]++;
          scoreSum += Number(rec.totalScore) || 0;
          grandScoreSum += Number(rec.totalScore) || 0;
          subjectStudentCount++;
          grandTotalStudents++;

          rows.push([
            room,
            Number(rec.no || st.no) || '',
            { v: String(rec.studentId || ''), t: 's', s: 2 },
            { v: String(rec.fullName || ''), t: 's', s: 3 },
            Number(rec.attPre) || 0,
            Number(rec.workPre) || 0,
            Number(rec.sumPre) || 0,
            Number(rec.midRaw) || 0,
            Number(rec.midHelp) || 0,
            Number(rec.midScore) || 0,
            Number(rec.attPost) || 0,
            Number(rec.workPost) || 0,
            Number(rec.bonusPost) || 0,
            Number(rec.sumPost) || 0,
            Number(rec.termScore) || 0,
            Number(rec.finalRaw) || 0,
            Number(rec.finalDiv) || 2,
            Number(rec.finalHelp) || 0,
            Number(rec.finalScore) || 0,
            Number(rec.totalScore) || 0,
            { v: gKey, t: 's', s: 2 },
            { v: String(rec.sgsStatus || 'ปกติ'), t: 's', s: 2 },
            { v: String(rec.note || ''), t: 's', s: 3 }
          ]);
        });

        const n = roomStudents.length;
        const avg = n > 0 ? Math.round(((scoreSum / n) + Number.EPSILON) * 100) / 100 : 0;
        const g3Plus = dist['4'] + dist['3.5'] + dist['3'];
        const g3PlusPct = n > 0 ? Math.round(((g3Plus / n) * 100 + Number.EPSILON) * 10) / 10 : 0;
        totalRoomRows++;

        summaryRows.push([
          subjCode,
          { v: subjName, t: 's', s: 3 },
          ratio,
          room,
          n,
          avg,
          dist['4'], dist['3.5'], dist['3'], dist['2.5'], dist['2'], dist['1.5'], dist['1'], dist['0'],
          dist['ร'], dist['มส'], dist['ขส'], dist['ผ'], dist['มผ'],
          g3Plus,
          g3PlusPct
        ]);
      });

      if (subjectStudentCount > 0) {
        subjectSheets.push({
          name: subjName ? `${subjCode} ${subjName}` : subjCode,
          rows,
          colWidths: gradeColWidths
        });
      }
    });

    if (grandTotalStudents === 0 || subjectSheets.length === 0) {
      showToast('⚠️ ยังไม่มีข้อมูลนักเรียนและคะแนนสำหรับส่งออก');
      return;
    }

    const grandAvg = Math.round(((grandScoreSum / grandTotalStudents) + Number.EPSILON) * 100) / 100;
    const grandG3Plus = grandDist['4'] + grandDist['3.5'] + grandDist['3'];
    const grandG3PlusPct = Math.round(((grandG3Plus / grandTotalStudents) * 100 + Number.EPSILON) * 10) / 10;

    summaryRows.push([
      { v: 'รวมทั้งหมด', s: 4 },
      { v: `${subjectSheets.length} วิชา`, s: 4 },
      { v: '-', s: 4 },
      { v: `${totalRoomRows} ห้อง`, s: 4 },
      { v: grandTotalStudents, t: 'n', s: 4 },
      { v: grandAvg, t: 'n', s: 4 },
      { v: grandDist['4'], t: 'n', s: 4 },
      { v: grandDist['3.5'], t: 'n', s: 4 },
      { v: grandDist['3'], t: 'n', s: 4 },
      { v: grandDist['2.5'], t: 'n', s: 4 },
      { v: grandDist['2'], t: 'n', s: 4 },
      { v: grandDist['1.5'], t: 'n', s: 4 },
      { v: grandDist['1'], t: 'n', s: 4 },
      { v: grandDist['0'], t: 'n', s: 4 },
      { v: grandDist['ร'], t: 'n', s: 4 },
      { v: grandDist['มส'], t: 'n', s: 4 },
      { v: grandDist['ขส'], t: 'n', s: 4 },
      { v: grandDist['ผ'], t: 'n', s: 4 },
      { v: grandDist['มผ'], t: 'n', s: 4 },
      { v: grandG3Plus, t: 'n', s: 4 },
      { v: grandG3PlusPct, t: 'n', s: 4 }
    ]);

    const summarySheet = {
      name: 'สรุปภาพรวม',
      rows: summaryRows,
      colWidths: summaryColWidths
    };

    const blob = exporter.buildWorkbookBlob([summarySheet, ...subjectSheets]);
    const url = URL.createObjectURL(blob);
    const term = String((appState.settings && appState.settings.term) || '1').replace(/[^\wก-ฮ]/g, '');
    const year = String((appState.settings && appState.settings.academicYear) || '').replace(/[^\w]/g, '');
    const dateStr = new Date().toISOString().slice(0, 10);
    const a = document.createElement('a');
    a.href = url;
    a.download = `หลักฐานเกรดทั้งหมด_เทอม${term}_${year}_${dateStr}.xlsx`;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    setTimeout(() => URL.revokeObjectURL(url), 1500);

    showToast(`✅ ส่งออก Excel สำเร็จ (${subjectSheets.length} วิชา • ${totalRoomRows} ห้อง • ${grandTotalStudents} รายการ)`);
  } catch (err) {
    console.error('Export all grades xlsx error:', err);
    showToast('⚠️ ส่งออก Excel ไม่สำเร็จ: ' + (err && err.message ? err.message : 'ไม่ทราบสาเหตุ'));
  }
}




// ==========================================================================
// Floating Scoring Keypad Bar สำหรับ iPad, Tablet และมือถือ (ตัดเกรด)
// ==========================================================================

const GBF_COL_NAMES = {
  attPre: 'จิตพิสัย (ก่อนกลาง)',
  workPre: 'คะแนนเก็บ (ก่อนกลาง)',
  midRaw: 'สอบกลางภาค (ข้อเขียน)',
  midHelp: 'กลางภาค (คะแนน)',
  attPost: 'จิตพิสัย (หลังกลาง)',
  workPost: 'คะแนนเก็บ (หลังกลาง)',
  finalRaw: 'สอบปลายภาค (ข้อเขียน)',
  finalHelp: 'ปลายภาค (คะแนน)',
  note: 'หมายเหตุ (ร / มส)'
};

let gbfActiveInput = null;
let gbfRow = 0;
let gbfCol = '';
let gbfSid = '';
let gbfJustFocused = false;
let gbfEnabled = (localStorage.getItem('sg_keypad_mode') !== 'system');

function toggleGradebookFloatingMode() {
  gbfEnabled = !gbfEnabled;
  localStorage.setItem('sg_keypad_mode', gbfEnabled ? 'floating' : 'system');
  const btn = document.getElementById('gb-toggle-keypad-btn');
  if (btn) {
    btn.classList.toggle('active', gbfEnabled);
    btn.innerHTML = gbfEnabled ? '📱 แป้นลอย (ON)' : '⌨️ แป้นระบบ (OFF)';
  }
  
  // อัปเดต attribute ของทุกช่องในตารางตัดเกรดทันที (ยกเว้น .gb-note-input ที่พิมพ์ข้อความอิสระได้ตลอด)
  document.querySelectorAll('.gb-score-input').forEach(inp => {
    if (inp.classList.contains('gb-note-input')) {
      inp.removeAttribute('readonly');
      inp.setAttribute('inputmode', 'text');
      return;
    }
    if (gbfEnabled) {
      inp.setAttribute('readonly', 'readonly');
      inp.setAttribute('inputmode', 'none');
    } else {
      inp.removeAttribute('readonly');
      inp.setAttribute('inputmode', 'decimal');
    }
  });

  if (!gbfEnabled) {
    closeGradebookFloatingKeypad();
    showToast('สลับใช้แป้นพิมพ์พื้นฐานของระบบแล้ว (แตะช่องเพื่อพิมพ์ด้วยแป้นพิมพ์ปกติ)', 'info');
  } else {
    showToast('เปิดใช้แป้นกดคะแนนลอยแล้ว (ปิดแป้นพิมพ์ระบบไม่ให้เด้งบังจอ)', 'success');
  }
}

function openGradebookFloatingKeypad(input, rowIdx, colName, studentId) {
  if (!gbfEnabled) return;
  if (appState.currentTab !== 'gradebook') return;

  const keypad = document.getElementById('gb-floating-keypad');
  if (!keypad) return;

  if (gbfActiveInput && gbfActiveInput !== input) {
    gbfActiveInput.classList.remove('gbf-cell-active');
  }
  if (document.activeElement && document.activeElement !== input &&
      document.activeElement.classList && document.activeElement.classList.contains('gb-score-input') &&
      typeof document.activeElement.blur === 'function') {
    document.activeElement.blur();
  }

  gbfActiveInput = input;
  gbfRow = rowIdx;
  gbfCol = colName;
  gbfSid = studentId;
  gbfJustFocused = true;

  input.classList.add('gbf-cell-active');

  const s = appState.students.find(st => String(st.studentId) === String(studentId)) || { no: rowIdx + 1, fullName: 'นักเรียน' };

  const noElem = document.getElementById('gbf-no');
  const nameElem = document.getElementById('gbf-name');
  const colElem = document.getElementById('gbf-col');
  const valElem = document.getElementById('gbf-val-display');

  if (noElem) noElem.textContent = 'เลขที่ ' + (s.no || (rowIdx + 1));
  if (nameElem) nameElem.textContent = s.fullName || '';
  if (colElem) colElem.textContent = GBF_COL_NAMES[colName] || colName;
  if (valElem) valElem.textContent = (input.value === '' ? '-' : input.value);

  renderFloatingKeypadButtons(colName);
  keypad.style.display = 'block';
}

let _gbfRenderedCol = null;

function renderFloatingKeypadButtons(colName) {
  const actionsContainer = document.getElementById('gbf-actions');
  if (!actionsContainer) return;

  if (_gbfRenderedCol === colName && actionsContainer.childElementCount > 0) {
    return;
  }
  _gbfRenderedCol = colName;

  if (colName === 'note') {
    actionsContainer.innerHTML = `
      <div class="gbf-row-note">
        <button type="button" class="gbf-btn gbf-btn-r" onclick="gbfSetNote('ร')">ติด ร</button>
        <button type="button" class="gbf-btn gbf-btn-ms" onclick="gbfSetNote('มส')">ติด มส</button>
        <button type="button" class="gbf-btn gbf-btn-clear" onclick="gbfSetNote('')">ล้าง (ปกติ)</button>
        <button type="button" class="gbf-btn gbf-btn-prev" onclick="gbfNavigate(-1)">⬆️ ก่อน</button>
        <button type="button" class="gbf-btn gbf-btn-ok" onclick="gbfConfirmAndNext()">ตกลง ⬇️</button>
      </div>
    `;
    return;
  }

  let presets = [0, 5, 10, 15, 20, 25, 30];
  if (colName === 'attPre' || colName === 'attPost') {
    presets = [0, 5, 8, 9, 10];
  } else if (colName === 'midHelp' || colName === 'finalHelp') {
    presets = [0, 1, 2, 3, 5, 10];
  } else if (colName === 'midRaw') {
    presets = [0, 5, 10, 12, 15, 18, 20];
  } else if (colName === 'finalRaw') {
    presets = [0, 10, 15, 20, 25, 30, 40, 50, 60];
  }

  actionsContainer.innerHTML = `
    <div class="gbf-row-presets">
      <span class="gbf-row-label">ด่วน:</span>
      <div class="gbf-presets-list">
        ${presets.map(p => `
          <button type="button" class="gbf-btn gbf-preset-btn" onclick="gbfSetScore(${p})">${p}</button>
        `).join('')}
      </div>
      <button type="button" class="gbf-btn gbf-btn-del" onclick="gbfBackspace()">⌫</button>
      <button type="button" class="gbf-btn gbf-btn-clear" onclick="gbfClear()">ล้าง</button>
    </div>
    <div class="gbf-row-digits">
      <div class="gbf-digits-strip">
        ${['1','2','3','4','5','6','7','8','9','0','.'].map(d => `
          <button type="button" class="gbf-btn gbf-digit-btn" onclick="gbfAppendDigit('${d}')">${d}</button>
        `).join('')}
      </div>
      <div class="gbf-nav-strip">
        <button type="button" class="gbf-btn gbf-btn-prev" onclick="gbfNavigate(-1)">⬆️ ก่อน</button>
        <button type="button" class="gbf-btn gbf-btn-ok" onclick="gbfConfirmAndNext()">ตกลง ⬇️</button>
      </div>
    </div>
  `;
}

function gbfAppendDigit(digit) {
  if (!gbfActiveInput) return;
  let cur = String(gbfActiveInput.value || '');
  if (gbfJustFocused) {
    cur = digit === '.' ? '0.' : digit;
    gbfJustFocused = false;
  } else {
    if (digit === '.' && cur.includes('.')) return;
    cur += digit;
  }
  gbfActiveInput.value = cur;
  const valElem = document.getElementById('gbf-val-display');
  if (valElem) valElem.textContent = cur;
  updateGradebookCell(gbfSid, gbfCol, cur);
}

function gbfBackspace() {
  if (!gbfActiveInput) return;
  let cur = String(gbfActiveInput.value || '');
  cur = cur.slice(0, -1);
  gbfActiveInput.value = cur;
  const valElem = document.getElementById('gbf-val-display');
  if (valElem) valElem.textContent = cur === '' ? '-' : cur;
  updateGradebookCell(gbfSid, gbfCol, cur);
  gbfJustFocused = false;
}

function gbfClear() {
  if (!gbfActiveInput) return;
  gbfActiveInput.value = '';
  const valElem = document.getElementById('gbf-val-display');
  if (valElem) valElem.textContent = '-';
  updateGradebookCell(gbfSid, gbfCol, '');
  gbfJustFocused = false;
}

function gbfSetScore(score) {
  if (!gbfActiveInput) return;
  gbfActiveInput.value = score;
  const valElem = document.getElementById('gbf-val-display');
  if (valElem) valElem.textContent = score;
  updateGradebookCell(gbfSid, gbfCol, score);
  gbfJustFocused = false;
}

function gbfSetNote(val) {
  if (!gbfActiveInput) return;
  gbfActiveInput.value = val;
  const valElem = document.getElementById('gbf-val-display');
  if (valElem) valElem.textContent = val === '' ? '(ปกติ)' : val;
  updateGradebookCell(gbfSid, 'note', val);
  gbfJustFocused = false;
}

function gbfConfirmAndNext() {
  if (!gbfActiveInput || !gbfActiveInput.isConnected) {
    closeGradebookFloatingKeypad();
    return;
  }
  if (!gbfJustFocused) {
    gbfActiveInput.dispatchEvent(new Event('change'));
  }
  const next = findNextGradebookInput(gbfRow, gbfCol, 1);
  if (next) {
    navigateToGradebookCell(next.row, gbfCol);
  } else {
    showToast('กรอกครบนักเรียนคนสุดท้ายในคอลัมน์นี้แล้ว 🎉', 'success');
  }
}

function gbfNavigate(dir) {
  if (!gbfActiveInput || !gbfActiveInput.isConnected) {
    closeGradebookFloatingKeypad();
    return;
  }
  if (!gbfJustFocused) {
    gbfActiveInput.dispatchEvent(new Event('change'));
  }
  const target = findNextGradebookInput(gbfRow, gbfCol, dir);
  if (target) {
    navigateToGradebookCell(target.row, gbfCol);
  }
}

function closeGradebookFloatingKeypad() {
  const keypad = document.getElementById('gb-floating-keypad');
  if (keypad) keypad.style.display = 'none';
  if (gbfActiveInput) {
    gbfActiveInput.classList.remove('gbf-cell-active');
    if (document.activeElement === gbfActiveInput && typeof gbfActiveInput.blur === 'function') {
      gbfActiveInput.blur();
    }
    gbfActiveInput = null;
  }
}

// Global listener สำหรับตรวจจับการแตะช่องในตารางตัดเกรด เพื่อเปิด Floating Keypad Bar
// ป้องกันการยิงซ้ำเมื่อ focusin + click เกิดขึ้นพร้อมกันในการแตะครั้งเดียว
let _lastGbfInteractInput = null;
let _lastGbfInteractTime = 0;

function handleGradebookCellInteraction(e) {
  if (appState.currentTab !== 'gradebook' || !gbfEnabled) return;
  const input = e.target && e.target.closest ? e.target.closest('.gb-score-input') : e.target;
  if (input && input.classList && input.classList.contains('gb-score-input')) {
    if (input.classList.contains('gb-note-input') || (input.dataset && input.dataset.col === 'note') || input.getAttribute('data-col') === 'note') {
      closeGradebookFloatingKeypad();
      return;
    }
    const now = Date.now();
    if (_lastGbfInteractInput === input && (now - _lastGbfInteractTime) < 250) {
      return;
    }
    _lastGbfInteractInput = input;
    _lastGbfInteractTime = now;

    const row = parseInt(input.getAttribute('data-row'));
    const col = input.getAttribute('data-col');
    const sid = input.getAttribute('data-sid');
    if (!isNaN(row) && col && sid) {
      openGradebookFloatingKeypad(input, row, col, sid);
    }
  }
}

document.addEventListener('focusin', handleGradebookCellInteraction);
document.addEventListener('click', handleGradebookCellInteraction);

// Listener สำหรับคีย์บอร์ดจริง (เช่น Magic Keyboard, Laptop) ให้พิมพ์ตัวเลขและกด Enter ได้ลื่นไหล
document.addEventListener('keydown', (e) => {
  if (!gbfEnabled || !gbfActiveInput || appState.currentTab !== 'gradebook') return;
  if (!gbfActiveInput.isConnected) {
    closeGradebookFloatingKeypad();
    return;
  }
  if (document.querySelector('.modal-overlay')) return;
  if (e.ctrlKey || e.metaKey || e.altKey || e.isComposing || e.keyCode === 229) return;

  if (document.activeElement && document.activeElement !== gbfActiveInput && 
      (document.activeElement.tagName === 'INPUT' || document.activeElement.tagName === 'TEXTAREA' || document.activeElement.tagName === 'SELECT') &&
      !document.activeElement.classList.contains('gb-score-input')) {
    return;
  }

  if (e.key === 'Escape') {
    closeGradebookFloatingKeypad();
    e.preventDefault();
    return;
  }

  if (gbfCol === 'note') {
    if (e.key === 'r' || e.key === 'R' || e.key === 'พ' || e.key === 'ร') {
      gbfSetNote('ร');
      e.preventDefault();
    } else if (e.key === 'm' || e.key === 'M' || e.key === 'ม') {
      gbfSetNote('มส');
      e.preventDefault();
    } else if (e.key === 'Backspace' || e.key === 'Delete') {
      gbfSetNote('');
      e.preventDefault();
    } else if (e.key === 'Enter') {
      gbfConfirmAndNext();
      e.preventDefault();
    }
    return;
  }

  if (e.key >= '0' && e.key <= '9') {
    gbfAppendDigit(e.key);
    e.preventDefault();
  } else if (e.key === '.') {
    gbfAppendDigit('.');
    e.preventDefault();
  } else if (e.key === 'Backspace') {
    gbfBackspace();
    e.preventDefault();
  } else if (e.key === 'Delete') {
    gbfClear();
    e.preventDefault();
  } else if (e.key === 'Tab') {
    if (e.shiftKey) {
      gbfNavigate(-1);
    } else {
      gbfConfirmAndNext();
    }
    e.preventDefault();
  } else if (e.key === 'Enter' || e.key === 'ArrowDown') {
    gbfConfirmAndNext();
    e.preventDefault();
  } else if (e.key === 'ArrowUp') {
    gbfNavigate(-1);
    e.preventDefault();
  }
});

// ==========================================================================
// 🚀 Teacher Workflow Upgrades (P2):
//    1) Quick Student Search (Grading & Gradebook)
//    2) Copy Assignment to Other Rooms
//    3) Bulk-Fill Attendance Column (attPre / attPost)
// ==========================================================================

function handleGradingSearch(query) {
  appState.gradingSearchQuery = query || '';
  const q = appState.gradingSearchQuery.trim().toLowerCase();
  const rows = document.querySelectorAll('.student-list .student-row[data-search]');
  let visibleCount = 0;
  rows.forEach(row => {
    const hay = row.getAttribute('data-search') || '';
    const match = !q || hay.includes(q);
    row.style.display = match ? '' : 'none';
    if (match) visibleCount++;
  });
  const countEl = document.getElementById('grading-search-count');
  if (countEl) {
    countEl.textContent = q ? `${visibleCount}/${rows.length}` : '';
  }
}

function jumpToFirstGradingMatch() {
  const firstVisible = Array.from(document.querySelectorAll('.student-list .student-row[data-search]'))
    .find(r => r.style.display !== 'none');
  if (!firstVisible) {
    showToast('ไม่พบนักเรียนที่ตรงกับคำค้นหา');
    return;
  }
  const sid = firstVisible.getAttribute('data-sid');
  firstVisible.scrollIntoView({ behavior: 'smooth', block: 'center' });
  if (sid && typeof selectStudent === 'function') {
    selectStudent(sid);
  }
}

function handleGradebookSearch(query) {
  appState.gradebookSearchQuery = query || '';
  applyGradebookRowFilters();
}

function jumpToFirstGradebookMatch() {
  const firstVisible = Array.from(document.querySelectorAll('.gb-table tbody tr[data-search]'))
    .find(r => r.style.display !== 'none');
  if (!firstVisible) {
    showToast('ไม่พบนักเรียนที่ตรงกับคำค้นหา');
    return;
  }
  firstVisible.scrollIntoView({ behavior: 'smooth', block: 'center' });
  const firstInput = firstVisible.querySelector('.gb-score-input');
  if (firstInput && !gbfEnabled) {
    firstInput.focus();
  }
}

function openCopyAssignmentModal(assignId) {
  const assign = (appState.assignments || []).find(a => a.id === assignId);
  if (!assign) return;

  const subjCode = assign.subject || appState.activeSubject;
  const allRooms = getClassroomsForSubject(subjCode);
  const otherRooms = allRooms.filter(r => r !== assign.classroom);

  if (otherRooms.length === 0) {
    showToast('⚠️ วิชานี้มีเพียงห้องเดียว กรุณาเพิ่มห้องเรียนในแท็บตั้งค่าก่อน');
    return;
  }

  const period = getAssignmentPeriod(assign);
  const periodLabel = period === 'post' ? '🌅 หลังกลางภาค' : '🌤️ ก่อนกลางภาค';
  const modalId = 'copy-assignment-modal';
  closeModal(modalId);

  const roomItemsHtml = otherRooms.map((room, i) => {
    const alreadyExists = (appState.assignments || []).some(a =>
      (a.subject || appState.activeSubject) === subjCode &&
      a.classroom === room &&
      String(a.title || '').trim() === String(assign.title || '').trim()
    );
    return `
      <label class="copy-room-option ${alreadyExists ? 'is-dup' : ''}">
        <input type="checkbox" class="copy-assign-room-cb" value="${esc(room)}" ${alreadyExists ? '' : 'checked'}>
        <span class="copy-room-name">${esc(room)}</span>
        ${alreadyExists ? '<span class="copy-room-dup-badge">มีชื่องานนี้แล้ว</span>' : ''}
      </label>
    `;
  }).join('');

  const modalHtml = `
    <div class="modal-overlay" id="${modalId}" style="z-index: 10500; display: flex; align-items: center; justify-content: center; padding: 1rem;">
      <div class="modal-card" style="max-width: 460px; width: 100%; border-radius: var(--radius-lg); padding: 1.35rem 1.45rem; background: var(--bg-surface); border: 1px solid var(--border-light); box-shadow: var(--shadow-lg); text-align: left;">
        <div style="display: flex; align-items: center; justify-content: space-between; margin-bottom: 0.9rem; border-bottom: 1px solid var(--border-light); padding-bottom: 0.7rem;">
          <div style="display: flex; align-items: center; gap: 0.55rem;">
            <span style="font-size: 1.35rem;">📋</span>
            <div>
              <h3 style="margin: 0; font-size: 1.02rem; font-weight: 700; color: var(--text-main);">คัดลอกภาระงานไปห้องอื่น</h3>
              <div style="font-size: 0.78rem; color: var(--text-secondary);">วิชา ${esc(subjCode)} • จากห้อง ${esc(assign.classroom)}</div>
            </div>
          </div>
          <button type="button" style="border: none; background: transparent; font-size: 1.25rem; cursor: pointer; color: var(--text-muted);" onclick="closeModal('${modalId}')">✕</button>
        </div>

        <div style="background: var(--bg-subtle); border: 1px solid var(--border-light); border-radius: var(--radius-md); padding: 0.75rem 0.9rem; margin-bottom: 0.95rem; font-size: 0.85rem;">
          <div style="font-weight: 700; color: var(--text-main); margin-bottom: 0.25rem;">${esc(assign.title)}</div>
          <div style="color: var(--text-secondary); font-size: 0.78rem; display: flex; gap: 0.65rem; flex-wrap: wrap;">
            <span>🎯 เต็ม ${assign.fullScore} คะแนน</span>
            <span>${periodLabel}</span>
            <span>📅 ${esc(assign.dueDate || 'ไม่ระบุกำหนดส่ง')}</span>
          </div>
        </div>

        <div style="display: flex; align-items: center; justify-content: space-between; margin-bottom: 0.5rem;">
          <span style="font-size: 0.82rem; font-weight: 600; color: var(--text-main);">เลือกห้องเรียนปลายทาง:</span>
          <label style="font-size: 0.78rem; color: var(--primary); cursor: pointer; display: inline-flex; align-items: center; gap: 0.3rem;">
            <input type="checkbox" onchange="toggleAllCopyAssignRooms(this.checked)"> เลือกทั้งหมด
          </label>
        </div>

        <div class="copy-room-grid">
          ${roomItemsHtml}
        </div>

        <div style="display: flex; justify-content: flex-end; gap: 0.6rem; margin-top: 1.1rem; padding-top: 0.75rem; border-top: 1px solid var(--border-light);">
          <button type="button" class="btn btn-secondary" onclick="closeModal('${modalId}')">ยกเลิก</button>
          <button type="button" class="btn btn-primary" onclick="executeCopyAssignmentToRooms('${escJsStr(assign.id)}', '${modalId}')">📋 คัดลอกไปยังห้องที่เลือก</button>
        </div>
      </div>
    </div>
  `;

  document.body.insertAdjacentHTML('beforeend', modalHtml);
}

function toggleAllCopyAssignRooms(checked) {
  document.querySelectorAll('.copy-assign-room-cb').forEach(cb => {
    cb.checked = !!checked;
  });
}

function executeCopyAssignmentToRooms(assignId, modalId) {
  const assign = (appState.assignments || []).find(a => a.id === assignId);
  if (!assign) {
    closeModal(modalId);
    return;
  }

  const selectedRooms = Array.from(document.querySelectorAll('.copy-assign-room-cb:checked'))
    .map(cb => cb.value)
    .filter(Boolean);

  if (selectedRooms.length === 0) {
    showToast('⚠️ กรุณาเลือกอย่างน้อย 1 ห้องเรียน');
    return;
  }

  let maxNum = Number(appState.settings && appState.settings.lastAssignmentSeq) || 0;
  (appState.assignments || []).forEach(a => {
    const m = String(a.id || '').match(/^A(\d+)$/i);
    if (m) {
      const n = parseInt(m[1], 10);
      if (n > maxNum) maxNum = n;
    }
  });
  Object.keys(appState.submissions || {}).forEach(k => {
    const m = k.match(/^A(\d+)_/i);
    if (m) {
      const n = parseInt(m[1], 10);
      if (n > maxNum) maxNum = n;
    }
  });

  if (!appState.settings) appState.settings = {};
  const subjCode = assign.subject || appState.activeSubject;
  const period = getAssignmentPeriod(assign);

  selectedRooms.forEach(targetRoom => {
    maxNum += 1;
    const newId = 'A' + (maxNum < 10 ? '0' + maxNum : maxNum);
    appState.assignments.push({
      id: newId,
      title: assign.title,
      fullScore: assign.fullScore,
      dueDate: assign.dueDate || '',
      subject: subjCode,
      classroom: targetRoom,
      period: period
    });
  });

  appState.settings.lastAssignmentSeq = maxNum;
  syncAssignmentPeriodSettings();
  appState.isDirty = true;
  saveLocalState();
  scheduleAutoSync('full');
  closeModal(modalId);
  showToast(`✓ คัดลอกงาน "${assign.title}" ไปยัง ${selectedRooms.length} ห้องเรียบร้อยแล้ว`);
}

function openBulkFillAttendanceModal(field) {
  if (field !== 'attPre' && field !== 'attPost') return;
  const students = getFilteredStudents();
  if (students.length === 0) {
    showToast('⚠️ ไม่มีรายชื่อนักเรียนในห้องนี้');
    return;
  }

  const label = field === 'attPre' ? 'มาเรียน (ก่อนกลางภาค)' : 'มาเรียน (หลังกลางภาค)';
  const modalId = 'bulk-fill-att-modal';
  closeModal(modalId);

  const modalHtml = `
    <div class="modal-overlay" id="${modalId}" style="z-index: 10500; display: flex; align-items: center; justify-content: center; padding: 1rem;">
      <div class="modal-card" style="max-width: 400px; width: 100%; border-radius: var(--radius-lg); padding: 1.35rem 1.45rem; background: var(--bg-surface); border: 1px solid var(--border-light); box-shadow: var(--shadow-lg); text-align: left;">
        <div style="display: flex; align-items: center; justify-content: space-between; margin-bottom: 0.9rem; border-bottom: 1px solid var(--border-light); padding-bottom: 0.65rem;">
          <div>
            <h3 style="margin: 0; font-size: 1rem; font-weight: 700; color: var(--text-main);">⚡ กรอกคะแนน${label}ทั้งห้อง</h3>
            <div style="font-size: 0.78rem; color: var(--text-secondary);">ห้อง ${esc(appState.activeClassroom)} (${students.length} คน)</div>
          </div>
          <button type="button" style="border: none; background: transparent; font-size: 1.25rem; cursor: pointer; color: var(--text-muted);" onclick="closeModal('${modalId}')">✕</button>
        </div>

        <div style="margin-bottom: 0.85rem;">
          <label for="bulk-att-score-input" style="display: block; font-size: 0.84rem; font-weight: 600; color: var(--text-main); margin-bottom: 0.4rem;">
            คะแนนที่ต้องการกรอก (0 – 10):
          </label>
          <input type="number" id="bulk-att-score-input" class="form-input" value="10" min="0" max="10" step="0.5" style="width: 100%; font-size: 1.05rem; font-weight: 700; text-align: center;">
          <div style="display: flex; gap: 0.4rem; margin-top: 0.5rem; flex-wrap: wrap;">
            <button type="button" class="pill-btn" onclick="setBulkAttPreset(10)">🌟 เต็ม 10</button>
            <button type="button" class="pill-btn" onclick="setBulkAttPreset(9)">9</button>
            <button type="button" class="pill-btn" onclick="setBulkAttPreset(8)">8</button>
            <button type="button" class="pill-btn" onclick="setBulkAttPreset(0)">0 (ล้าง)</button>
          </div>
        </div>

        <label style="display: flex; align-items: center; gap: 0.45rem; font-size: 0.82rem; color: var(--text-secondary); cursor: pointer; margin-bottom: 1rem;">
          <input type="checkbox" id="bulk-att-only-empty">
          <span>กรอกเฉพาะช่องที่ยังเป็น 0 หรือว่าง (ไม่ทับคะแนนที่กรอกแล้ว)</span>
        </label>

        <div style="display: flex; justify-content: flex-end; gap: 0.6rem; padding-top: 0.7rem; border-top: 1px solid var(--border-light);">
          <button type="button" class="btn btn-secondary" onclick="closeModal('${modalId}')">ยกเลิก</button>
          <button type="button" class="btn btn-primary" onclick="executeBulkFillAttendance('${field}', '${modalId}')">✓ กรอกทั้งห้อง</button>
        </div>
      </div>
    </div>
  `;

  document.body.insertAdjacentHTML('beforeend', modalHtml);
  setTimeout(() => {
    const inp = document.getElementById('bulk-att-score-input');
    if (inp) { inp.focus(); inp.select(); }
  }, 50);
}

function setBulkAttPreset(val) {
  const inp = document.getElementById('bulk-att-score-input');
  if (inp) inp.value = val;
}

function executeBulkFillAttendance(field, modalId) {
  if (field !== 'attPre' && field !== 'attPost') return;
  const inp = document.getElementById('bulk-att-score-input');
  const onlyEmptyEl = document.getElementById('bulk-att-only-empty');
  const rawVal = inp ? Number(inp.value) : 10;
  if (isNaN(rawVal) || rawVal < 0 || rawVal > 10) {
    showToast('⚠️ กรุณาระบุคะแนนระหว่าง 0 ถึง 10');
    return;
  }

  const onlyEmpty = !!(onlyEmptyEl && onlyEmptyEl.checked);
  const students = getFilteredStudents();
  createStateSnapshot(`bulk_fill_${field}_${appState.activeClassroom}`);

  let updatedCount = 0;
  students.forEach(s => {
    const rec = getOrCreateGradeRecord(s);
    const curVal = Number(rec[field] || 0);
    if (onlyEmpty && curVal > 0) return;
    rec[field] = rawVal;
    const key = `${appState.activeSubject}_${appState.activeClassroom}_${String(s.studentId)}`;
    appState.gradebook[key] = calculateGradeRecord(rec);
    updatedCount++;
  });

  appState.isDirty = true;
  saveLocalState();
  updateSyncIndicator('dirty');
  scheduleAutoSync('gradebook');
  closeModal(modalId);
  renderGradebook(document.getElementById('app-view-container'));

  const label = field === 'attPre' ? 'มา (ก่อนกลาง)' : 'มา (หลังกลาง)';
  showToast(`✓ กรอกคะแนน ${label} = ${rawVal} ให้ ${updatedCount} คนเรียบร้อยแล้ว`);
}

window.handleGradingSearch = handleGradingSearch;
window.jumpToFirstGradingMatch = jumpToFirstGradingMatch;
window.handleGradebookSearch = handleGradebookSearch;
window.jumpToFirstGradebookMatch = jumpToFirstGradebookMatch;
window.openCopyAssignmentModal = openCopyAssignmentModal;
window.toggleAllCopyAssignRooms = toggleAllCopyAssignRooms;
window.executeCopyAssignmentToRooms = executeCopyAssignmentToRooms;
window.openBulkFillAttendanceModal = openBulkFillAttendanceModal;
window.setBulkAttPreset = setBulkAttPreset;
window.executeBulkFillAttendance = executeBulkFillAttendance;

// ==========================================================================
// v97 Enhancements:
//   1) Gradebook Quick Issue Filters
//   2) PWA Full-Screen Install Prompt
//   3) 1-Click Local JSON Backup & Restore (PIN-free export)
//   4) Ctrl+K Quick Command Palette (multi-token Thai/EN search)
// ==========================================================================

// ---------- 1) Gradebook Quick Issue Filters ----------
function setGradebookQuickFilter(filter) {
  const allowed = ['all', 'issues', 'overflow', 'final0', 'special'];
  appState.gradebookQuickFilter = allowed.includes(filter) ? filter : 'all';
  updateGradebookQuickFilterBar();
  applyGradebookRowFilters();
}

function updateGradebookQuickFilterBar() {
  const bar = document.getElementById('gb-quick-filter-bar');
  if (!bar) return;
  const rows = Array.from(document.querySelectorAll('.gb-table tbody tr[data-search]'));
  const total = rows.length;
  let issues = 0, overflow = 0, final0 = 0, special = 0;
  rows.forEach(r => {
    if (r.getAttribute('data-issue') === '1') issues++;
    if (r.getAttribute('data-overflow') === '1') overflow++;
    if (r.getAttribute('data-final0') === '1') final0++;
    if (r.getAttribute('data-special') === '1') special++;
  });
  const active = appState.gradebookQuickFilter || 'all';
  const defs = [
    { key: 'all', label: 'ทั้งหมด', count: total, danger: false },
    { key: 'issues', label: '⚠️ ต้องตรวจ', count: issues, danger: issues > 0 },
    { key: 'overflow', label: '🔴 คะแนนเกิน', count: overflow, danger: overflow > 0 },
    { key: 'final0', label: '📝 ปลายภาค 0', count: final0, danger: false },
    { key: 'special', label: '🚩 ร/มส/ขส', count: special, danger: special > 0 }
  ];
  bar.innerHTML = defs.map(d => `
    <button type="button"
      class="gb-qf-btn ${active === d.key ? 'is-active' : ''} ${d.danger ? 'is-danger' : ''}"
      onclick="setGradebookQuickFilter('${d.key}')"
      aria-pressed="${active === d.key ? 'true' : 'false'}">
      <span>${d.label}</span>
      <span class="gb-qf-count">${d.count}</span>
    </button>
  `).join('');
}

function applyGradebookRowFilters() {
  const q = String(appState.gradebookSearchQuery || '').normalize('NFC').trim().toLowerCase();
  const qf = appState.gradebookQuickFilter || 'all';
  const rows = document.querySelectorAll('.gb-table tbody tr[data-search]');
  let visibleCount = 0;
  rows.forEach(row => {
    const hay = String(row.getAttribute('data-search') || '').normalize('NFC').toLowerCase();
    const matchText = !q || hay.includes(q);
    let matchQuick = true;
    if (qf === 'issues') matchQuick = row.getAttribute('data-issue') === '1';
    else if (qf === 'overflow') matchQuick = row.getAttribute('data-overflow') === '1';
    else if (qf === 'final0') matchQuick = row.getAttribute('data-final0') === '1';
    else if (qf === 'special') matchQuick = row.getAttribute('data-special') === '1';
    const show = matchText && matchQuick;
    row.style.display = show ? '' : 'none';
    if (show) visibleCount++;
  });
  const countEl = document.getElementById('gradebook-search-count');
  if (countEl) {
    countEl.textContent = (q || qf !== 'all') ? `${visibleCount}/${rows.length}` : '';
  }
}

// ---------- 2) PWA Full-Screen Install Prompt ----------
let _deferredPwaPrompt = null;

function isRunningStandalonePwa() {
  try {
    return (window.matchMedia && window.matchMedia('(display-mode: standalone)').matches) || Boolean(window.navigator.standalone);
  } catch (e) {
    return false;
  }
}

function updatePwaInstallButtonVisibility() {
  const btn = document.getElementById('pwa-install-btn');
  if (!btn) return;
  const shouldShow = Boolean(_deferredPwaPrompt) && !isRunningStandalonePwa();
  btn.style.display = shouldShow ? 'inline-flex' : 'none';
}

async function triggerPwaInstall() {
  if (!_deferredPwaPrompt) {
    showToast('💡 บน iPad/iPhone กดปุ่มแชร์ใน Safari แล้วเลือก "เพิ่มไปยังหน้าจอโฮม"');
    return;
  }
  const promptEvt = _deferredPwaPrompt;
  _deferredPwaPrompt = null;
  updatePwaInstallButtonVisibility();
  try {
    promptEvt.prompt();
    const choice = await promptEvt.userChoice;
    if (choice && choice.outcome === 'accepted') {
      showToast('✅ กำลังติดตั้งแอป Smart Grade...');
    }
  } catch (e) {}
}

// ---------- 3) 1-Click Local JSON Backup & Restore ----------
function buildLocalJsonBackupPayload(state = appState) {
  const rawSettings = (state && state.settings && typeof state.settings === 'object') ? state.settings : {};
  const safeSettings = JSON.parse(JSON.stringify(rawSettings));
  // Never export Security PIN into downloaded backup files
  delete safeSettings.apiToken;
  return {
    format: 'SMARTGRADE_BACKUP_V1',
    appVersion: 'v97',
    exportedAt: new Date().toISOString(),
    settings: safeSettings,
    students: JSON.parse(JSON.stringify(Array.isArray(state && state.students) ? state.students : [])),
    assignments: JSON.parse(JSON.stringify(Array.isArray(state && state.assignments) ? state.assignments : [])),
    submissions: JSON.parse(JSON.stringify((state && state.submissions && typeof state.submissions === 'object' && !Array.isArray(state.submissions)) ? state.submissions : {})),
    gradebook: JSON.parse(JSON.stringify((state && state.gradebook && typeof state.gradebook === 'object' && !Array.isArray(state.gradebook)) ? state.gradebook : {}))
  };
}

function exportLocalJsonBackup() {
  try {
    const payload = buildLocalJsonBackupPayload(appState);
    const jsonStr = JSON.stringify(payload, null, 2);
    const blob = new Blob([jsonStr], { type: 'application/json;charset=utf-8' });
    const url = URL.createObjectURL(blob);
    const d = new Date();
    const stamp = `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
    const a = document.createElement('a');
    a.href = url;
    a.download = `SmartGrade_Backup_${stamp}.json`;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    setTimeout(() => URL.revokeObjectURL(url), 1000);
    showToast(`💾 สำรองไฟล์ JSON เรียบร้อยแล้ว (นักเรียน ${payload.students.length} คน • ไม่รวม PIN)`);
  } catch (err) {
    showToast('⚠️ สำรองไฟล์ไม่สำเร็จ: ' + (err && err.message ? err.message : 'ไม่ทราบสาเหตุ'));
  }
}

function parseAndValidateJsonBackup(rawText) {
  let parsed;
  try {
    parsed = JSON.parse(String(rawText || ''));
  } catch (e) {
    return { ok: false, error: 'ไฟล์ไม่ใช่ JSON ที่ถูกต้อง' };
  }
  const src = (parsed && parsed.data && typeof parsed.data === 'object' && !Array.isArray(parsed.data))
    ? parsed.data
    : parsed;
  if (!src || typeof src !== 'object' || Array.isArray(src)) {
    return { ok: false, error: 'โครงสร้างไฟล์สำรองไม่ถูกต้อง' };
  }
  if (!src.settings || typeof src.settings !== 'object' || Array.isArray(src.settings)) {
    return { ok: false, error: 'ไม่พบข้อมูล settings ในไฟล์สำรอง' };
  }
  if (!Array.isArray(src.students)) {
    return { ok: false, error: 'ไม่พบรายชื่อนักเรียน (students) ในไฟล์สำรอง' };
  }
  if (!Array.isArray(src.assignments)) {
    return { ok: false, error: 'ไม่พบรายการภาระงาน (assignments) ในไฟล์สำรอง' };
  }
  const isPlainObj = (v) => Boolean(v && typeof v === 'object' && !Array.isArray(v));
  const submissions = isPlainObj(src.submissions) ? src.submissions : {};
  const gradebook = isPlainObj(src.gradebook) ? src.gradebook : {};
  const normalizedBonus = typeof src.settings.bonusPoints === 'string'
    ? (() => { try { const o = JSON.parse(src.settings.bonusPoints); return isPlainObj(o) ? o : {}; } catch (e) { return {}; } })()
    : (isPlainObj(src.settings.bonusPoints) ? src.settings.bonusPoints : {});
  const payload = {
    settings: { ...src.settings, bonusPoints: normalizedBonus },
    students: src.students,
    assignments: src.assignments,
    submissions,
    gradebook
  };
  return {
    ok: true,
    payload,
    counts: {
      students: payload.students.length,
      assignments: payload.assignments.length,
      gradebook: Object.keys(payload.gradebook).length,
      submissions: Object.keys(payload.submissions).length
    }
  };
}

function handleJsonBackupFileSelect(inputEl) {
  const file = inputEl && inputEl.files && inputEl.files[0];
  if (inputEl) inputEl.value = '';
  if (!file) return;

  const reader = new FileReader();
  reader.onload = () => {
    const res = parseAndValidateJsonBackup(reader.result);
    if (!res.ok) {
      showModernAlert({
        title: 'ไม่สามารถกู้คืนไฟล์นี้ได้',
        message: res.error,
        icon: '⚠️',
        buttonClass: 'btn-danger'
      });
      return;
    }
    const c = res.counts;
    showModernConfirm({
      title: 'ยืนยันการกู้คืนข้อมูลจากไฟล์ JSON',
      subtitle: `พบข้อมูลในไฟล์ "${file.name}":\n• นักเรียน: ${c.students} คน\n• ภาระงาน: ${c.assignments} ชิ้น\n• ตัดเกรด: ${c.gradebook} รายการ\n• สถานะส่งงาน: ${c.submissions} รายการ\n\nระบบจะสำรองข้อมูลเดิมในเครื่องเก็บไว้ก่อน (Snapshot) และคง URL/PIN ปัจจุบันไว้หากไฟล์สำรองไม่ได้ระบุ`,
      icon: '📂',
      iconBg: 'rgba(74, 107, 65, 0.14)',
      iconBorder: 'rgba(74, 107, 65, 0.35)',
      confirmText: 'ยืนยันกู้คืนข้อมูล',
      confirmClass: 'btn-primary',
      onConfirm: () => {
        createStateSnapshot('before-json-restore');
        const prevGasUrl = appState.settings && appState.settings.gasUrl;
        const prevSheetUrl = appState.settings && appState.settings.spreadsheetUrl;
        const prevToken = appState.settings && appState.settings.apiToken;
        appState.settings = {
          ...res.payload.settings,
          gasUrl: res.payload.settings.gasUrl || prevGasUrl || DEFAULT_GAS_URL,
          spreadsheetUrl: res.payload.settings.spreadsheetUrl || prevSheetUrl || '',
          apiToken: res.payload.settings.apiToken || prevToken || ''
        };
        appState.students = res.payload.students;
        appState.assignments = res.payload.assignments;
        appState.submissions = res.payload.submissions;
        appState.gradebook = res.payload.gradebook;

        const firstSub = (appState.settings.subjects && appState.settings.subjects[0] && appState.settings.subjects[0].code) || '';
        if (!appState.settings.subjects || !appState.settings.subjects.some(s => s.code === appState.activeSubject)) {
          appState.activeSubject = firstSub;
        }
        const validRooms = getClassroomsForSubject(appState.activeSubject);
        if (!validRooms.includes(appState.activeClassroom)) {
          appState.activeClassroom = validRooms[0] || (appState.settings.classrooms && appState.settings.classrooms[0]) || '';
        }

        appState.isDirty = true;
        saveLocalState();
        updateSyncIndicator('dirty');
        renderHeaderControls();
        renderApp();
        showToast(`✅ กู้คืนข้อมูลสำเร็จ (นักเรียน ${c.students} คน) — กดซิงค์เพื่อบันทึกลง Google Sheets`);
      }
    });
  };
  reader.onerror = () => {
    showToast('⚠️ อ่านไฟล์สำรองไม่สำเร็จ');
  };
  reader.readAsText(file, 'utf-8');
}

// ---------- 4) Ctrl+K Quick Command Palette ----------
let _cmdPaletteActiveIdx = 0;
let _cmdPaletteCurrentItems = [];

function buildCommandPaletteItems(query, state = appState) {
  const norm = (s) => String(s || '').normalize('NFC').toLowerCase();
  const tokens = norm(query).trim().split(/\s+/).filter(Boolean);
  const matchesAll = (hay) => {
    if (tokens.length === 0) return true;
    const h = norm(hay);
    return tokens.every(t => h.includes(t));
  };

  const items = [];

  // 1) Students across all classrooms
  const students = Array.isArray(state && state.students) ? state.students : [];
  const matchedStudents = [];
  for (let i = 0; i < students.length; i++) {
    const st = students[i];
    if (!st) continue;
    const hay = `${st.no || ''} ${st.studentId || ''} ${st.fullName || ''} ${st.classroom || ''}`;
    if (tokens.length === 0) {
      if (st.classroom === state.activeClassroom && matchedStudents.length < 5) {
        matchedStudents.push(st);
      }
    } else if (matchesAll(hay)) {
      matchedStudents.push(st);
      if (matchedStudents.length >= 20) break;
    }
  }
  matchedStudents.forEach(st => {
    items.push({
      group: 'นักเรียน',
      icon: '👤',
      title: `${st.fullName || ''}`,
      sub: `เลขที่ ${st.no || '-'} • รหัส ${st.studentId || '-'} • ห้อง ${st.classroom || '-'}`,
      tag: 'เช็กส่งงาน',
      actionType: 'student',
      studentId: String(st.studentId || ''),
      classroom: String(st.classroom || '')
    });
  });

  // 2) Subjects & Classrooms
  const subjects = (state && state.settings && Array.isArray(state.settings.subjects)) ? state.settings.subjects : [];
  subjects.forEach(sub => {
    if (!sub || !sub.code) return;
    if (matchesAll(`${sub.code} ${sub.name || ''} วิชา subject`)) {
      items.push({
        group: 'รายวิชา & ห้องเรียน',
        icon: '📚',
        title: `${sub.code} ${sub.name || ''}`,
        sub: `สลับรายวิชา (${Array.isArray(sub.classrooms) ? sub.classrooms.length : 0} ห้อง)`,
        tag: 'วิชา',
        actionType: 'subject',
        subjectCode: String(sub.code)
      });
    }
  });
  const rooms = (state && state.settings && Array.isArray(state.settings.classrooms)) ? state.settings.classrooms : [];
  rooms.forEach(room => {
    if (tokens.length === 0) return;
    if (matchesAll(`${room} ห้อง room`)) {
      items.push({
        group: 'รายวิชา & ห้องเรียน',
        icon: '🏫',
        title: `ห้อง ${room}`,
        sub: 'สลับไปห้องเรียนนี้',
        tag: 'ห้อง',
        actionType: 'classroom',
        classroom: String(room)
      });
    }
  });

  // 3) Quick Commands & Navigation
  const commands = [
    { key: 'tab-overview', icon: '📊', title: 'ไปหน้า ภาพรวม', sub: 'ดูสรุปทุกวิชาและโดนัทส่งงาน', tag: 'หน้า', kw: 'ภาพรวม overview dashboard หน้าแรก' },
    { key: 'tab-grading', icon: '✏️', title: 'ไปหน้า เช็กส่งงาน', sub: 'ตรวจงานและให้คะแนนพิเศษ', tag: 'หน้า', kw: 'เช็กส่งงาน ตรวจงาน grading' },
    { key: 'tab-gradebook', icon: '🎓', title: 'ไปหน้า ทะเบียนคะแนน / ตัดเกรด', sub: 'ตาราง 18 คอลัมน์และเตือนคะแนนเกิน', tag: 'หน้า', kw: 'ตัดเกรด ทะเบียนคะแนน gradebook' },
    { key: 'tab-report', icon: '📄', title: 'ไปหน้า รายงาน / พิมพ์', sub: 'พิมพ์รายงานส่งงาน A4', tag: 'หน้า', kw: 'รายงาน พิมพ์ report print a4' },
    { key: 'tab-students', icon: '👥', title: 'ไปหน้า รายชื่อนักเรียน', sub: 'จัดการและนำเข้ารายชื่อ', tag: 'หน้า', kw: 'รายชื่อ students' },
    { key: 'tab-assignments', icon: '📚', title: 'ไปหน้า ภาระงาน', sub: 'เพิ่ม/แก้ไขชิ้นงาน', tag: 'หน้า', kw: 'ภาระงาน ชิ้นงาน assignments' },
    { key: 'tab-settings', icon: '⚙️', title: 'ไปหน้า ตั้งค่าระบบ', sub: 'โรงเรียน รายวิชา ธีม และส่งออกข้อมูล', tag: 'หน้า', kw: 'ตั้งค่า settings' },
    { key: 'export-xlsx', icon: '📊', title: 'ส่งออก Excel หลักฐานเกรดทั้งหมด (.xlsx)', sub: 'รวมทุกวิชา ทุกห้อง ในไฟล์เดียว', tag: 'คำสั่ง', kw: 'excel xlsx export ส่งออก สำรอง' },
    { key: 'open-sgs', icon: '🚀', title: 'ส่งคะแนนไปเว็บ SGS', sub: 'คัดลอกชุดข้อมูล SMARTGRADE_SGS_V1', tag: 'คำสั่ง', kw: 'sgs ส่งคะแนน transfer' },
    { key: 'export-json', icon: '💾', title: 'สำรองไฟล์ JSON ในเครื่อง', sub: 'ดาวน์โหลดข้อมูลทั้งหมด (ไม่รวม PIN)', tag: 'คำสั่ง', kw: 'json backup สำรอง' },
    { key: 'sync-now', icon: '☁️', title: 'ซิงค์ขึ้น Google Sheets ทันที', sub: 'ส่งข้อมูลล่าสุดขึ้นชีท', tag: 'คำสั่ง', kw: 'sync ซิงค์ บันทึก sheets' },
    { key: 'cycle-theme', icon: '🎨', title: 'สลับธีมสี', sub: 'เปลี่ยนธีม Matcha Berry / Dark / อื่นๆ', tag: 'คำสั่ง', kw: 'theme ธีม สี dark matcha' }
  ];
  commands.forEach(cmd => {
    if (matchesAll(`${cmd.title} ${cmd.sub} ${cmd.kw}`)) {
      items.push({
        group: 'คำสั่งด่วน',
        icon: cmd.icon,
        title: cmd.title,
        sub: cmd.sub,
        tag: cmd.tag,
        actionType: 'command',
        commandKey: cmd.key
      });
    }
  });

  return items;
}

function openCommandPalette() {
  closeCommandPalette(true);
  closeAllCustomDropdowns();
  _cmdPaletteActiveIdx = 0;

  const modal = document.createElement('div');
  modal.id = 'cmd-palette-modal';
  modal.className = 'modal-overlay cmd-palette-overlay';
  modal.onclick = (e) => { if (e.target === modal) closeCommandPalette(false); };
  modal.innerHTML = `
    <div class="cmd-palette-dialog" role="dialog" aria-modal="true" aria-label="ค้นหาด่วนและคำสั่ง">
      <div class="cmd-palette-input-row">
        <svg width="17" height="17" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
          <circle cx="11" cy="11" r="8"/><path d="m21 21-4.3-4.3"/>
        </svg>
        <input type="text" id="cmd-palette-input" class="cmd-palette-input"
          placeholder="ค้นหานักเรียน (ข้ามทุกห้อง), รหัสวิชา, หรือคำสั่ง..."
          oninput="renderCommandPaletteResults(this.value)"
          onkeydown="handleCommandPaletteKeyDown(event)"
          autocomplete="off" spellcheck="false">
        <button type="button" class="cmd-palette-esc" onclick="closeCommandPalette(false)">Esc</button>
      </div>
      <div id="cmd-palette-results" class="cmd-palette-results"></div>
    </div>
  `;
  document.body.appendChild(modal);
  try {
    if (!window.history.state || !window.history.state.sgCmd) {
      window.history.pushState({ sgCmd: true }, '');
    }
  } catch (e) {}
  renderCommandPaletteResults('');
  const inp = document.getElementById('cmd-palette-input');
  if (inp) inp.focus();
}

function closeCommandPalette(fromPopState = false) {
  const isPopState = (fromPopState === true);
  const el = document.getElementById('cmd-palette-modal');
  if (!el) return;
  el.remove();
  if (!isPopState) {
    try {
      if (window.history.state && window.history.state.sgCmd) {
        window.history.back();
      }
    } catch (e) {}
  }
}

function renderCommandPaletteResults(query) {
  const listEl = document.getElementById('cmd-palette-results');
  if (!listEl) return;
  _cmdPaletteCurrentItems = buildCommandPaletteItems(query, appState);
  if (_cmdPaletteCurrentItems.length === 0) {
    _cmdPaletteActiveIdx = 0;
    listEl.innerHTML = '<div class="cmd-palette-empty">ไม่พบนักเรียน รายวิชา หรือคำสั่งที่ตรงกับคำค้นหา</div>';
    return;
  }
  if (_cmdPaletteActiveIdx >= _cmdPaletteCurrentItems.length) {
    _cmdPaletteActiveIdx = _cmdPaletteCurrentItems.length - 1;
  }
  if (_cmdPaletteActiveIdx < 0) _cmdPaletteActiveIdx = 0;

  let lastGroup = '';
  const html = _cmdPaletteCurrentItems.map((item, idx) => {
    const groupHtml = item.group !== lastGroup
      ? `<div class="cmd-palette-group-label">${esc(item.group)}</div>`
      : '';
    lastGroup = item.group;
    return `
      ${groupHtml}
      <button type="button" class="cmd-palette-item ${idx === _cmdPaletteActiveIdx ? 'is-active' : ''}"
        data-cmd-idx="${idx}"
        onmouseenter="setCommandPaletteActiveIdx(${idx})"
        onclick="executeCommandPaletteItem(${idx})">
        <span class="cmd-palette-item-main">
          <span class="cmd-palette-item-icon">${item.icon}</span>
          <span class="cmd-palette-item-text">
            <span class="cmd-palette-item-title">${esc(item.title)}</span>
            <span class="cmd-palette-item-sub">${esc(item.sub)}</span>
          </span>
        </span>
        <span class="cmd-palette-item-tag">${esc(item.tag)}</span>
      </button>
    `;
  }).join('');
  listEl.innerHTML = html;
}

function setCommandPaletteActiveIdx(idx) {
  _cmdPaletteActiveIdx = idx;
  document.querySelectorAll('#cmd-palette-results .cmd-palette-item').forEach((el, i) => {
    el.classList.toggle('is-active', i === idx);
  });
}

function handleCommandPaletteKeyDown(e) {
  if (e.key === 'Escape') {
    e.preventDefault();
    closeCommandPalette(false);
    return;
  }
  if (_cmdPaletteCurrentItems.length === 0) return;
  if (e.key === 'ArrowDown') {
    e.preventDefault();
    const next = (_cmdPaletteActiveIdx + 1) % _cmdPaletteCurrentItems.length;
    setCommandPaletteActiveIdx(next);
    const activeEl = document.querySelector(`#cmd-palette-results .cmd-palette-item[data-cmd-idx="${next}"]`);
    if (activeEl && activeEl.scrollIntoView) activeEl.scrollIntoView({ block: 'nearest' });
  } else if (e.key === 'ArrowUp') {
    e.preventDefault();
    const prev = (_cmdPaletteActiveIdx - 1 + _cmdPaletteCurrentItems.length) % _cmdPaletteCurrentItems.length;
    setCommandPaletteActiveIdx(prev);
    const activeEl = document.querySelector(`#cmd-palette-results .cmd-palette-item[data-cmd-idx="${prev}"]`);
    if (activeEl && activeEl.scrollIntoView) activeEl.scrollIntoView({ block: 'nearest' });
  } else if (e.key === 'Enter') {
    e.preventDefault();
    executeCommandPaletteItem(_cmdPaletteActiveIdx);
  }
}

function executeCommandPaletteItem(idx) {
  const item = _cmdPaletteCurrentItems[idx];
  if (!item) return;
  closeCommandPalette(true);
  try {
    if (window.history.state && window.history.state.sgCmd) {
      window.history.back();
    }
  } catch (e) {}

  if (item.actionType === 'student') {
    if (item.classroom && item.classroom !== appState.activeClassroom) {
      applyContextChange({ classroom: item.classroom });
    }
    appState.selectedStudentId = item.studentId;
    switchTab('grading');
  } else if (item.actionType === 'subject') {
    changeActiveSubject(item.subjectCode);
  } else if (item.actionType === 'classroom') {
    changeActiveClassroom(item.classroom);
  } else if (item.actionType === 'command') {
    const k = item.commandKey;
    if (k.startsWith('tab-')) switchTab(k.slice(4));
    else if (k === 'export-xlsx' && typeof exportAllGradesToExcel === 'function') exportAllGradesToExcel();
    else if (k === 'open-sgs' && typeof openSgsTransferModal === 'function') openSgsTransferModal();
    else if (k === 'export-json') exportLocalJsonBackup();
    else if (k === 'sync-now') triggerManualSync();
    else if (k === 'cycle-theme') cycleTheme();
  }
}

window.setGradebookQuickFilter = setGradebookQuickFilter;
window.triggerPwaInstall = triggerPwaInstall;
window.exportLocalJsonBackup = exportLocalJsonBackup;
window.handleJsonBackupFileSelect = handleJsonBackupFileSelect;
window.openCommandPalette = openCommandPalette;
window.closeCommandPalette = closeCommandPalette;
window.renderCommandPaletteResults = renderCommandPaletteResults;
window.setCommandPaletteActiveIdx = setCommandPaletteActiveIdx;
window.handleCommandPaletteKeyDown = handleCommandPaletteKeyDown;
window.executeCommandPaletteItem = executeCommandPaletteItem;
