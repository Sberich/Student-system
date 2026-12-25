(() => {
  'use strict';

  const ORIGIN_RE = /^https?:\/\/([a-z0-9-]+\.)?bopp-obec\.info$/i;
  const PAGE_ORIGIN = window.location.origin;
  const MAIN_COL_DEFS = [
    { key: 'S1', payloadKey: 's1', label: 'ช่อง 1 (ก่อนกลาง)', checkboxId: 'ctl00_PageContent_Check1', defaultChecked: true },
    { key: 'Midterm', payloadKey: 'midterm', label: 'กลางภาค', checkboxId: 'ctl00_PageContent_CheckM', defaultChecked: true },
    { key: 'S10', payloadKey: 's10', label: 'ช่อง 10 (หลังกลาง)', checkboxId: 'ctl00_PageContent_Check10', defaultChecked: true },
    { key: 'Final', payloadKey: 'final', label: 'ปลายภาค', checkboxId: 'ctl00_PageContent_CheckF', defaultChecked: true },
    { key: 'Remark', payloadKey: 'note', label: 'Remark (หมายเหตุ)', checkboxId: 'ctl00_PageContent_CheckR', defaultChecked: false }
  ];

  const MODE_LABELS = {
    MAIN: 'บันทึกผลการเรียน ตลอดภาคเรียน',
    Q: 'คุณลักษณะอันพึงประสงค์',
    L: 'การอ่าน คิดวิเคราะห์ และเขียน'
  };

  const state = {
    open: false,
    tab: 'import',
    mode: detectPageMode(),
    payload: null,
    selectedCols: new Set(),
    skipFilled: false,
    allowMismatch: false,
    isRunning: false,
    stopRequested: false,
    failedJobs: [],
    rowStatuses: {},
    evalRules: {
      high: '3',
      mid: '2',
      low: '1',
      zeroSpecial: '1'
    },
    statusMessage: '',
    statusType: 'info'
  };

  let bridgeSeq = 0;
  const bridgePending = new Map();

  window.addEventListener('message', (event) => {
    if (event.source !== window || !ORIGIN_RE.test(event.origin) || event.origin !== PAGE_ORIGIN) return;
    const msg = event.data;
    if (!msg || msg.__sgSgsBridge !== true || msg.dir !== 'to-ext') return;
    const resolver = bridgePending.get(msg.reqId);
    if (resolver) {
      bridgePending.delete(msg.reqId);
      resolver(msg);
    }
  });

  function callBridge(action, data = {}, timeoutMs = 18000) {
    return new Promise((resolve) => {
      const reqId = ++bridgeSeq;
      const timer = setTimeout(() => {
        bridgePending.delete(reqId);
        resolve({ ok: false, error: 'ตัวเชื่อมหน้าเว็บไม่ตอบสนอง (ลองรีเฟรชหน้า SGS)' });
      }, timeoutMs);
      bridgePending.set(reqId, (res) => {
        clearTimeout(timer);
        resolve(res);
      });
      window.postMessage(
        Object.assign({ __sgSgsBridge: true, dir: 'to-page', reqId, action }, data),
        PAGE_ORIGIN
      );
    });
  }

  function escapeHtml(str) {
    if (str === null || str === undefined) return '';
    return String(str)
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&#39;');
  }

  function sleep(ms) {
    return new Promise((r) => setTimeout(r, ms));
  }

  function normalizeText(s) {
    return String(s || '').replace(/\s+/g, '').toLowerCase();
  }

  function detectPageMode() {
    const p = String(window.location.pathname || '');
    if (/\/TblTranscriptsQ\//i.test(p) || document.querySelector('input[id*="TblTranscriptsQTableControlRepeater"]')) return 'Q';
    if (/\/TblTranscriptsL\//i.test(p) || document.querySelector('input[id*="TblTranscriptsLTableControlRepeater"]')) return 'L';
    if (/\/TblTranscripts\//i.test(p) || document.querySelector('input[id*="TblTranscriptsTableControlRepeater"]')) return 'MAIN';
    return null;
  }

  function findOuterRow(el, minCols) {
    let tr = el && el.closest ? el.closest('tr') : null;
    while (tr && tr.children.length < minCols) {
      const parent = tr.parentElement;
      tr = parent && parent.closest ? parent.closest('tr') : null;
    }
    return tr;
  }

  function readSgsContext() {
    const subjSel = document.getElementById('ctl00_PageContent_ClassSubjectIDFilter');
    const groupSel = document.getElementById('ctl00_PageContent_ClassSectionNoFilter');
    const totalPagesEl = document.querySelector('span[id$="_TotalPages"]');
    const currentPageEl = document.querySelector('input[id$="_CurrentPage"]');

    let subjectText = '';
    let subjectCode = '';
    if (subjSel && subjSel.selectedIndex >= 0) {
      const opt = subjSel.options[subjSel.selectedIndex];
      const rawVal = opt ? String(opt.value || '') : '';
      const rawText = opt ? String(opt.textContent || '').replace(/\s+/g, ' ').trim() : '';
      if (rawVal && rawVal !== '--ANY--') {
        subjectText = rawText;
        subjectCode = (rawText.split(/\s+/)[0] || '').trim();
      }
    }

    let roomGroup = '';
    if (groupSel) {
      const val = String(groupSel.value || '').trim();
      if (val && val !== '--ANY--') roomGroup = val;
    }

    const totalPages = totalPagesEl ? (parseInt(totalPagesEl.textContent, 10) || 1) : 1;
    const currentPage = currentPageEl ? (parseInt(currentPageEl.value, 10) || 1) : 1;

    return {
      mode: state.mode,
      subjectText,
      subjectCode,
      roomGroup,
      currentPage,
      totalPages
    };
  }

  function parseCheckValueMeta(inputEl) {
    if (!inputEl) return null;
    const oc = inputEl.getAttribute('onchange') || '';
    const m = oc.match(/CheckValue\(\s*[^,]+,\s*'([^']+)'\s*,\s*'([^']*)'\s*,\s*'([^']+)'\s*,\s*'([^']+)'\s*,\s*'([^']+)'\s*\)/);
    if (!m) return null;
    return {
      inputId: inputEl.id,
      sid: m[1],
      max: m[2] === '' ? null : Number(m[2]),
      trid: m[3],
      ttId: m[4],
      grId: m[5],
      currentVal: String(inputEl.value || '').trim(),
      disabled: Boolean(inputEl.disabled)
    };
  }

  function readMainRows() {
    const s1Inputs = document.querySelectorAll('input[id^="ctl00_PageContent_TblTranscriptsTableControlRepeater_"][id$="_S1"]');
    const rows = [];
    const colMaxMap = {};

    s1Inputs.forEach((s1Input) => {
      const tr = findOuterRow(s1Input, 10);
      if (!tr) return;
      const room = String(tr.children[1] ? tr.children[1].textContent : '').trim();
      const no = String(tr.children[2] ? tr.children[2].textContent : '').trim();
      const studentId = String(tr.children[3] ? tr.children[3].textContent : '').trim();
      const fullName = String(tr.children[4] ? tr.children[4].textContent : '').replace(/\s+/g, ' ').trim();
      if (!studentId) return;

      const prefix = s1Input.id.slice(0, -3);
      const fields = {};
      MAIN_COL_DEFS.forEach((def) => {
        const el = document.getElementById(prefix + '_' + def.key);
        const meta = parseCheckValueMeta(el);
        if (meta) {
          fields[def.key] = meta;
          if (colMaxMap[def.key] === undefined) {
            colMaxMap[def.key] = meta.max;
          }
        }
      });

      rows.push({ room, no, studentId, fullName, prefix, fields, tr });
    });

    const columns = MAIN_COL_DEFS.map((def) => {
      const cb = document.getElementById(def.checkboxId);
      const max = colMaxMap[def.key] !== undefined ? colMaxMap[def.key] : null;
      const locked = !cb || Boolean(cb.disabled);
      const zeroMax = def.key !== 'Remark' && max === 0;
      return Object.assign({}, def, {
        max,
        locked,
        zeroMax,
        checkedInSgs: Boolean(cb && cb.checked),
        available: !locked && !zeroMax
      });
    });

    return { rows, columns };
  }

  function readActiveTopics(mode) {
    const topics = [];
    if (mode === 'Q') {
      for (let i = 1; i <= 10; i++) {
        const cb = document.getElementById('ctl00_PageContent_CheckBox' + i);
        if (cb && cb.checked) topics.push(i);
      }
      return topics.length > 0 ? topics : [1, 2, 3, 4, 5, 6, 7, 8];
    }
    if (mode === 'L') {
      for (let i = 1; i <= 5; i++) {
        const cb = document.getElementById('ctl00_PageContent_Check' + i);
        if (cb && cb.checked) topics.push(i);
      }
      return topics.length > 0 ? topics : [1, 2, 3, 4, 5];
    }
    return [];
  }

  function readEvalRows(mode) {
    const isQ = mode === 'Q';
    const repPrefix = isQ
      ? 'ctl00_PageContent_TblTranscriptsQTableControlRepeater_'
      : 'ctl00_PageContent_TblTranscriptsLTableControlRepeater_';
    const fieldPrefix = isQ ? 'Q' : 'L';
    const minCols = isQ ? 15 : 12;

    const firstInputs = document.querySelectorAll(`input[id^="${repPrefix}"][id$="_${fieldPrefix}1"]`);
    const rows = [];

    firstInputs.forEach((el1) => {
      const tr = findOuterRow(el1, minCols);
      if (!tr) return;
      const no = String(tr.children[5] ? tr.children[5].textContent : '').trim();
      const studentId = String(tr.children[6] ? tr.children[6].textContent : '').trim();
      const fullName = String(tr.children[7] ? tr.children[7].textContent : '').replace(/\s+/g, ' ').trim();
      if (!studentId) return;
      const prefix = el1.id.slice(0, -3);
      rows.push({ no, studentId, fullName, prefix, fieldPrefix, tr });
    });

    return {
      rows,
      topics: readActiveTopics(mode)
    };
  }

  function readCurrentRoster() {
    if (state.mode === 'MAIN') {
      return readMainRows().rows.map((r) => ({ no: r.no, studentId: r.studentId, fullName: r.fullName }));
    }
    if (state.mode === 'Q' || state.mode === 'L') {
      return readEvalRows(state.mode).rows.map((r) => ({ no: r.no, studentId: r.studentId, fullName: r.fullName }));
    }
    return [];
  }

  function mapGradeToEvalLevel(grade, sgsStatus, rules) {
    const r = rules || { high: '3', mid: '2', low: '1', zeroSpecial: '1' };
    const statusStr = String(sgsStatus || '').trim();
    const gradeStr = String(grade !== undefined && grade !== null ? grade : '').trim();
    const specialSet = new Set(['ร', 'มส', 'ขส', 'มผ']);

    if (statusStr === 'ผ' || gradeStr === 'ผ') {
      return r.high;
    }

    if (specialSet.has(statusStr) || specialSet.has(gradeStr) || gradeStr === '0') {
      return r.zeroSpecial;
    }

    const num = parseFloat(gradeStr);
    if (Number.isNaN(num)) return r.zeroSpecial;
    if (num >= 3) return r.high;
    if (num >= 2) return r.mid;
    if (num >= 1) return r.low;
    return r.zeroSpecial;
  }

  function checkContextMismatch(payload, ctx) {
    if (!payload || !ctx) return { hasMismatch: false, reasons: [] };
    const reasons = [];
    const pSubj = normalizeText(payload.subjectCode);
    const cSubj = normalizeText(ctx.subjectCode);
    if (pSubj && cSubj && pSubj !== cSubj) {
      reasons.push(`รหัสวิชาไม่ตรงกัน (Smart Grade: "${payload.subjectCode}" ≠ SGS: "${ctx.subjectCode}")`);
    }
    const pGroup = normalizeText(payload.roomGroup);
    const cGroup = normalizeText(ctx.roomGroup);
    if (pGroup && cGroup && pGroup !== cGroup) {
      reasons.push(`ห้อง/กลุ่มไม่ตรงกัน (Smart Grade: "${payload.classroom || payload.roomGroup}" ≠ SGS กลุ่ม "${ctx.roomGroup}")`);
    }
    return { hasMismatch: reasons.length > 0, reasons };
  }

  function parsePayloadText(rawText) {
    const text = String(rawText || '').trim();
    if (!text) return { ok: false, error: 'กรุณาวางข้อมูลจาก Smart Grade ก่อน' };
    let obj;
    try {
      obj = JSON.parse(text);
    } catch (e) {
      return { ok: false, error: 'รูปแบบข้อมูลไม่ถูกต้อง (กรุณากดปุ่ม "🚀 ส่งไป SGS" ในเว็บ Smart Grade)' };
    }
    if (!obj || obj.format !== 'SMARTGRADE_SGS_V1' || !Array.isArray(obj.students)) {
      return { ok: false, error: 'ไม่พบหัวข้อมูล SMARTGRADE_SGS_V1 กรุณาคัดลอกใหม่จาก Smart Grade' };
    }
    return { ok: true, payload: obj };
  }

  function initDefaultSelectedCols() {
    state.selectedCols.clear();
    if (state.mode === 'MAIN') {
      const { columns } = readMainRows();
      columns.forEach((c) => {
        if (c.available && c.defaultChecked) {
          state.selectedCols.add(c.key);
        }
      });
    }
  }

  function setStatus(msg, type = 'info') {
    state.statusMessage = msg;
    state.statusType = type;
  }

  function buildStudentMap(payload) {
    const map = new Map();
    if (payload && Array.isArray(payload.students)) {
      payload.students.forEach((s) => {
        const sid = String(s.studentId || '').trim();
        if (sid) map.set(sid, s);
      });
    }
    return map;
  }

  function formatEvalOptionHtml(selectedVal) {
    const opts = [
      { v: '3', t: '3' },
      { v: '2', t: '2' },
      { v: '1', t: '1' },
      { v: '0', t: '0' },
      { v: '', t: 'เว้นว่าง' }
    ];
    return opts
      .map((o) => `<option value="${o.v}" ${String(selectedVal) === o.v ? 'selected' : ''}>${o.t}</option>`)
      .join('');
  }

  async function runMainJobs(jobsToRun, isRetry = false) {
    if (state.isRunning) return;
    if (!jobsToRun || jobsToRun.length === 0) {
      setStatus('ไม่มีช่องที่ต้องกรอก (อาจกรอกครบแล้วหรือถูกข้ามตามตัวเลือก)', 'warn');
      render();
      return;
    }

    const ping = await callBridge('ping', {}, 5000);
    if (!ping.ok || !ping.hasPageMethods) {
      setStatus('⚠️ ไม่สามารถเชื่อมระบบบันทึกอัตโนมัติของ SGS ได้ (ลองรีเฟรชหน้า SGS แล้วลองใหม่)', 'error');
      render();
      return;
    }

    state.isRunning = true;
    state.stopRequested = false;
    if (!isRetry) {
      state.failedJobs = [];
    }
    const newFailed = [];

    // ปลดล็อกเฉพาะคอลัมน์ที่เปิดรอบอยู่และถูกเลือก
    const { columns } = readMainRows();
    const colMap = new Map(columns.map((c) => [c.key, c]));
    const unlockedSet = new Set();
    for (const job of jobsToRun) {
      if (unlockedSet.has(job.colKey)) continue;
      const col = colMap.get(job.colKey);
      if (!col || col.locked) continue;
      const unRes = await callBridge('unlockColumn', { colName: col.key, checkboxId: col.checkboxId });
      if (!unRes.ok) {
        setStatus(`⚠️ เปิดคอลัมน์ ${col.label} ไม่สำเร็จ: ${unRes.error}`, 'error');
        state.isRunning = false;
        render();
        return;
      }
      unlockedSet.add(job.colKey);
    }

    let okCount = 0;
    const total = jobsToRun.length;
    setStatus(`⏳ กำลังกรอกทีละช่อง... (0/${total})`, 'info');
    render();

    // จัดกลุ่ม job สุดท้ายของแต่ละคน เพื่อเรียก GetGr ครั้งเดียวหลังคนนั้นกรอกครบทุกช่องที่เลือก
    const lastJobIdxByRow = new Map();
    jobsToRun.forEach((j, idx) => {
      lastJobIdxByRow.set(j.studentId, idx);
    });

    for (let i = 0; i < jobsToRun.length; i++) {
      if (state.stopRequested) {
        setStatus(`⏹ หยุดกลางคันแล้ว (สำเร็จ ${okCount}/${total} ช่อง)`, 'warn');
        break;
      }

      const job = jobsToRun[i];
      const fetchGr = lastJobIdxByRow.get(job.studentId) === i && job.colKey !== 'Remark';
      const progBar = document.getElementById('sg-sgs-prog-fill');
      const progText = document.getElementById('sg-sgs-prog-text');
      if (progText) progText.textContent = `กำลังกรอก ${i + 1}/${total}: ${job.fullName} (${job.colLabel})`;
      if (progBar) progBar.style.width = `${Math.round(((i + 1) / total) * 100)}%`;

      const res = await callBridge('saveCell', {
        inputId: job.inputId,
        sid: job.sid,
        val: job.val,
        trid: job.trid,
        ttId: job.ttId,
        grId: job.grId,
        fetchGr
      });

      const el = document.getElementById(job.inputId);
      if (res.ok) {
        okCount++;
        state.rowStatuses[job.studentId] = res.gradeWarn ? 'warn' : 'ok';
        if (el) {
          el.style.backgroundColor = '#DCFCE7';
          el.style.borderColor = '#16A34A';
        }
      } else {
        newFailed.push(Object.assign({}, job, { error: res.error || 'ไม่ทราบสาเหตุ' }));
        state.rowStatuses[job.studentId] = 'err';
        if (el) {
          el.style.backgroundColor = '#FEE2E2';
          el.style.borderColor = '#DC2626';
          el.title = res.error || 'บันทึกไม่สำเร็จ';
        }
      }

      await sleep(80);
    }

    state.failedJobs = newFailed;
    state.isRunning = false;

    if (!state.stopRequested) {
      if (newFailed.length > 0) {
        setStatus(`⚠️ กรอกเสร็จแบบมีข้อผิดพลาด: สำเร็จ ${okCount}/${total} ช่อง, พลาด ${newFailed.length} ช่อง (กดปุ่มลองส่งซ้ำได้)`, 'warn');
      } else {
        setStatus(`✅ กรอกครบแล้ว ${okCount}/${total} ช่อง! กรุณาตรวจทานตาราง แล้วกดปุ่ม 💾 บันทึก ของ SGS ด้านบนซ้ำอีกรอบเพื่อความชัวร์`, 'ok');
      }
    }
    render();
  }

  function buildMainJobs() {
    const { rows, columns } = readMainRows();
    const studentMap = buildStudentMap(state.payload);
    const colMap = new Map(columns.map((c) => [c.key, c]));
    const jobs = [];
    let skippedFilled = 0;
    let skippedOverMax = 0;

    rows.forEach((row) => {
      const st = studentMap.get(row.studentId);
      if (!st) return;

      MAIN_COL_DEFS.forEach((def) => {
        if (!state.selectedCols.has(def.key)) return;
        const col = colMap.get(def.key);
        if (!col || !col.available) return;
        const field = row.fields[def.key];
        if (!field) return;

        if (state.skipFilled && field.currentVal !== '') {
          skippedFilled++;
          return;
        }

        let val = st[def.payloadKey];
        if (def.key === 'Remark') {
          val = String(val || '').trim().slice(0, 10);
          if (!val) return;
        } else {
          const num = Number(val);
          if (Number.isNaN(num) || num < 0) return;
          if (col.max !== null && num > col.max) {
            skippedOverMax++;
            return;
          }
          val = String(num);
        }

        jobs.push({
          studentId: row.studentId,
          fullName: row.fullName,
          colKey: def.key,
          colLabel: def.label,
          inputId: field.inputId,
          sid: field.sid,
          trid: field.trid,
          ttId: field.ttId,
          grId: field.grId,
          val
        });
      });
    });

    return { jobs, skippedFilled, skippedOverMax };
  }

  function runEvalFill() {
    if (!state.payload) return;
    const { rows, topics } = readEvalRows(state.mode);
    const studentMap = buildStudentMap(state.payload);
    let filledStudents = 0;
    let skippedStudents = 0;
    let filledCells = 0;

    rows.forEach((row) => {
      const st = studentMap.get(row.studentId);
      if (!st) return;
      const level = mapGradeToEvalLevel(st.grade, st.sgsStatus, state.evalRules);
      if (level === '') {
        skippedStudents++;
        return;
      }

      const topicInputs = topics
        .map((t) => document.getElementById(`${row.prefix}_${row.fieldPrefix}${t}`))
        .filter((el) => el && !el.disabled);

      if (state.skipFilled && topicInputs.length > 0 && topicInputs.every((el) => String(el.value || '').trim() !== '')) {
        skippedStudents++;
        return;
      }

      topicInputs.forEach((el) => {
        if (state.skipFilled && String(el.value || '').trim() !== '') return;
        el.value = String(level);
        el.style.backgroundColor = '#DCFCE7';
        el.style.borderColor = '#16A34A';
        el.dispatchEvent(new Event('change', { bubbles: true }));
        filledCells++;
      });

      state.rowStatuses[row.studentId] = 'ok';
      filledStudents++;
    });

    setStatus(
      `✅ กรอกลงช่องครบแล้ว (${filledStudents} คน / ${filledCells} ช่อง${skippedStudents > 0 ? ` • ข้าม ${skippedStudents} คน` : ''})! กรุณาตรวจทาน แล้วกดปุ่ม 💾 บันทึก (ด้านบนซ้าย) ของ SGS เอง`,
      'ok'
    );
    render();
  }

  async function copyRosterToClipboard() {
    const roster = readCurrentRoster();
    if (roster.length === 0) {
      setStatus('⚠️ ไม่พบรายชื่อนักเรียนในหน้านี้', 'warn');
      render();
      return;
    }
    const text = roster.map((r) => `${r.no}\t${r.studentId}\t${r.fullName}`).join('\n');
    try {
      await navigator.clipboard.writeText(text);
      setStatus(`✅ คัดลอกรายชื่อ ${roster.length} คนแล้ว — นำไปวางในแท็บ "รายชื่อ → นำเข้า" ของ Smart Grade ได้เลย`, 'ok');
    } catch (e) {
      const ta = document.createElement('textarea');
      ta.value = text;
      ta.style.position = 'fixed';
      ta.style.top = '-9999px';
      document.body.appendChild(ta);
      ta.select();
      const ok = document.execCommand('copy');
      document.body.removeChild(ta);
      setStatus(
        ok
          ? `✅ คัดลอกรายชื่อ ${roster.length} คนแล้ว — นำไปวางในแท็บ "รายชื่อ → นำเข้า" ของ Smart Grade ได้เลย`
          : '⚠️ คัดลอกอัตโนมัติไม่สำเร็จ กรุณาลองอีกครั้ง',
        ok ? 'ok' : 'error'
      );
    }
    render();
  }

  function renderMainSection(ctx, mismatch) {
    const { rows, columns } = readMainRows();
    const studentMap = buildStudentMap(state.payload);
    const matchedRows = rows.filter((r) => studentMap.has(r.studentId));
    const unmatchedSgs = rows.filter((r) => !studentMap.has(r.studentId));
    const sgsIdSet = new Set(rows.map((r) => r.studentId));
    const missingInSgs = state.payload
      ? state.payload.students.filter((s) => !sgsIdSet.has(String(s.studentId || '').trim()))
      : [];

    const colItemsHtml = columns.map((c) => {
      const checked = state.selectedCols.has(c.key) && c.available;
      let badge = '';
      if (c.locked) badge = '<span class="sg-sgs-tag sg-tag-lock">🔒 ปิดรอบอยู่</span>';
      else if (c.zeroMax) badge = '<span class="sg-sgs-tag sg-tag-muted">เต็ม 0 (ข้าม)</span>';
      else if (c.max !== null) badge = `<span class="sg-sgs-tag sg-tag-open">เต็ม ${c.max}</span>`;
      else badge = '<span class="sg-sgs-tag sg-tag-open">เปิดอยู่</span>';

      return `
        <label class="sg-sgs-col-item ${c.available ? '' : 'is-disabled'}">
          <input type="checkbox" data-col-key="${c.key}" ${checked ? 'checked' : ''} ${(!c.available || state.isRunning) ? 'disabled' : ''}>
          <span class="sg-sgs-col-label">${escapeHtml(c.label)}</span>
          ${badge}
        </label>
      `;
    }).join('');

    const { jobs, skippedOverMax } = buildMainJobs();
    const selectedColsList = columns.filter((c) => state.selectedCols.has(c.key) && c.available);
    const canStart = !state.isRunning && matchedRows.length > 0 && selectedColsList.length > 0 && jobs.length > 0 && (!mismatch.hasMismatch || state.allowMismatch);
    const startBlockReasons = [];
    if (!state.isRunning && !canStart) {
      if (mismatch.hasMismatch && !state.allowMismatch) {
        startBlockReasons.push('กรุณาติ๊กยืนยัน "อนุญาตวางแม้รหัสวิชา/ห้องไม่ตรงกัน" ด้านบน');
      }
      if (matchedRows.length === 0) {
        startBlockReasons.push('จับคู่รหัสนักเรียนไม่ได้เลย (ตรวจเลขประจำตัวหรือห้องเรียนในหน้า SGS)');
      } else if (selectedColsList.length === 0) {
        startBlockReasons.push('ยังไม่ได้ติ๊กเลือกคอลัมน์คะแนนที่เปิดรอบอยู่');
      } else if (jobs.length === 0) {
        startBlockReasons.push('ไม่มีช่องที่ต้องกรอก (อาจมีคะแนนอยู่แล้ว หรือคะแนนเกินค่าเต็มของ SGS)');
      }
    }

    const previewHtml = matchedRows.map((row) => {
      const st = studentMap.get(row.studentId);
      const rStat = state.rowStatuses[row.studentId];
      const icon = rStat === 'ok' ? '✅' : rStat === 'err' ? '❌' : rStat === 'warn' ? '⚠️' : '•';
      const cells = selectedColsList.map((c) => {
        const f = row.fields[c.key];
        const oldVal = f && f.currentVal !== '' ? f.currentVal : '-';
        const newVal = st[c.payloadKey] !== undefined && st[c.payloadKey] !== '' ? String(st[c.payloadKey]) : '-';
        return `<span class="sg-sgs-diff">${escapeHtml(c.key === 'Midterm' ? 'กลาง' : c.key === 'Final' ? 'ปลาย' : c.key)}: <b>${escapeHtml(oldVal)}</b>→<b class="sg-new-val">${escapeHtml(newVal)}</b></span>`;
      }).join(' ');
      return `
        <tr class="${rStat ? 'sg-row-' + rStat : ''}">
          <td class="sg-td-center">${icon}</td>
          <td class="sg-td-id">${escapeHtml(row.studentId)}</td>
          <td class="sg-td-name">${escapeHtml(row.fullName)}</td>
          <td class="sg-td-diff">${cells || '-'}</td>
        </tr>
      `;
    }).join('');

    return `
      <div class="sg-sgs-note-box">
        ℹ️ หน้านี้ส่งเฉพาะ <strong>ตัวเลขคะแนนจริง</strong> (ให้ SGS ตัดเกรดตามเกณฑ์ สพฐ. เอง) ระบบจะกรอกทีละช่องตามคิว และ <strong>ไม่กดปุ่ม Save แทน</strong>
      </div>

      <div class="sg-sgs-section-title">เลือกคอลัมน์ที่จะส่ง (ตรวจรอบเปิด/ปิดอัตโนมัติ)</div>
      <div class="sg-sgs-col-grid">${colItemsHtml}</div>

      <label class="sg-sgs-check-line">
        <input type="checkbox" id="sg-sgs-skip-filled" ${state.skipFilled ? 'checked' : ''} ${state.isRunning ? 'disabled' : ''}>
        <span>ข้ามช่องที่มีคะแนนอยู่แล้ว</span>
      </label>

      ${skippedOverMax > 0 ? `<div class="sg-sgs-alert sg-alert-warn">⚠️ พบ ${skippedOverMax} ช่องที่คะแนนเกินค่าเต็มของ SGS (ระบบจะข้ามช่องนั้นอัตโนมัติ)</div>` : ''}

      <div class="sg-sgs-summary-line">
        จับคู่ด้วยรหัสได้ <strong>${matchedRows.length}/${rows.length}</strong> คน • พร้อมส่ง <strong>${jobs.length}</strong> ช่อง
        ${unmatchedSgs.length > 0 ? `• ไม่พบใน Smart Grade: ${unmatchedSgs.length} คน` : ''}
        ${missingInSgs.length > 0 ? `• ไม่มีในหน้า SGS: ${missingInSgs.length} คน` : ''}
      </div>

      ${missingInSgs.length > 0 ? `
        <div class="sg-sgs-missing-note">
          รหัสที่ไม่พบในหน้า SGS: ${escapeHtml(missingInSgs.slice(0, 8).map((s) => s.studentId).join(', '))}${missingInSgs.length > 8 ? ` (+${missingInSgs.length - 8} คน)` : ''}
        </div>
      ` : ''}

      <div class="sg-sgs-table-wrap">
        <table class="sg-sgs-table">
          <thead>
            <tr>
              <th style="width: 26px;"></th>
              <th style="width: 54px;">รหัส</th>
              <th>ชื่อ-สกุล</th>
              <th>ค่าเดิม → ใหม่</th>
            </tr>
          </thead>
          <tbody>${previewHtml || '<tr><td colspan="4" class="sg-td-empty">ไม่พบข้อมูลที่จับคู่ได้</td></tr>'}</tbody>
        </table>
      </div>

      ${state.isRunning ? `
        <div class="sg-sgs-progress-box">
          <div id="sg-sgs-prog-text" class="sg-sgs-prog-text">กำลังเตรียมส่ง...</div>
          <div class="sg-sgs-prog-track"><div id="sg-sgs-prog-fill" class="sg-sgs-prog-fill"></div></div>
        </div>
      ` : ''}

      ${!state.isRunning && startBlockReasons.length > 0 ? `
        <div class="sg-sgs-alert sg-alert-warn" style="margin-top: 6px;">
          ⚠️ ยังเริ่มกรอกไม่ได้: ${startBlockReasons.map((r) => escapeHtml(r)).join(' • ')}
        </div>
      ` : ''}

      <div class="sg-sgs-actions">
        ${state.isRunning
          ? `<button type="button" id="sg-sgs-stop-btn" class="sg-sgs-btn sg-btn-danger">⏹ หยุดทันที</button>`
          : `<button type="button" id="sg-sgs-start-btn" class="sg-sgs-btn sg-btn-primary" ${canStart ? '' : 'disabled'}>▶ เริ่มกรอกทีละช่อง (${jobs.length})</button>`
        }
        ${!state.isRunning && state.failedJobs.length > 0
          ? `<button type="button" id="sg-sgs-retry-btn" class="sg-sgs-btn sg-btn-warn">🔄 ลองส่งซ้ำ (${state.failedJobs.length})</button>`
          : ''
        }
      </div>
    `;
  }

  function renderEvalSection(mismatch) {
    const { rows, topics } = readEvalRows(state.mode);
    const studentMap = buildStudentMap(state.payload);
    const matchedRows = rows.filter((r) => studentMap.has(r.studentId));
    const counts = { '3': 0, '2': 0, '1': 0, '0': 0, '': 0 };
    let willFillCount = 0;

    const previewHtml = matchedRows.map((row) => {
      const st = studentMap.get(row.studentId);
      const lvl = mapGradeToEvalLevel(st.grade, st.sgsStatus, state.evalRules);
      counts[lvl] = (counts[lvl] || 0) + 1;
      if (lvl !== '') {
        const topicInputs = topics
          .map((t) => document.getElementById(`${row.prefix}_${row.fieldPrefix}${t}`))
          .filter((el) => el && !el.disabled);
        const alreadyFull = state.skipFilled && topicInputs.length > 0 && topicInputs.every((el) => String(el.value || '').trim() !== '');
        if (topicInputs.length > 0 && !alreadyFull) {
          willFillCount++;
        }
      }
      const rStat = state.rowStatuses[row.studentId];
      const icon = rStat === 'ok' ? '✅' : '•';
      return `
        <tr class="${rStat ? 'sg-row-' + rStat : ''}">
          <td class="sg-td-center">${icon}</td>
          <td class="sg-td-id">${escapeHtml(row.studentId)}</td>
          <td class="sg-td-name">${escapeHtml(row.fullName)}</td>
          <td class="sg-td-center">${escapeHtml(st.grade)}</td>
          <td class="sg-td-center"><strong>${lvl === '' ? 'ข้าม' : escapeHtml(lvl)}</strong></td>
        </tr>
      `;
    }).join('');

    const canFill = willFillCount > 0 && (!mismatch.hasMismatch || state.allowMismatch);
    const evalBlockReasons = [];
    if (!canFill) {
      if (mismatch.hasMismatch && !state.allowMismatch) {
        evalBlockReasons.push('กรุณาติ๊กยืนยัน "อนุญาตวางแม้รหัสวิชา/ห้องไม่ตรงกัน" ด้านบน');
      }
      if (matchedRows.length === 0) {
        evalBlockReasons.push('จับคู่รหัสนักเรียนไม่ได้เลย (ตรวจเลขประจำตัวหรือห้องเรียนในหน้า SGS)');
      } else if (willFillCount === 0) {
        evalBlockReasons.push('ไม่มีรายชื่อที่ต้องกรอก (อาจกรอกไว้แล้ว หรือตั้งเกณฑ์เป็นเว้นว่าง)');
      }
    }

    return `
      <div class="sg-sgs-note-box">
        ℹ️ เกณฑ์แปลงเกรดด้านล่างใช้<strong>เฉพาะหน้า${escapeHtml(MODE_LABELS[state.mode])}</strong> เท่านั้น (กรอกเฉพาะหัวข้อที่ติ๊กไว้: <strong>ข้อ ${topics.join(', ')}</strong>) และ <strong>ไม่กด Save แทน</strong>
      </div>

      <div class="sg-sgs-rules-grid">
        <label class="sg-sgs-rule">
          <span>เกรด 3 – 4</span>
          <select id="sg-rule-high">${formatEvalOptionHtml(state.evalRules.high)}</select>
        </label>
        <label class="sg-sgs-rule">
          <span>เกรด 2 – 2.5</span>
          <select id="sg-rule-mid">${formatEvalOptionHtml(state.evalRules.mid)}</select>
        </label>
        <label class="sg-sgs-rule">
          <span>เกรด 1 – 1.5</span>
          <select id="sg-rule-low">${formatEvalOptionHtml(state.evalRules.low)}</select>
        </label>
        <label class="sg-sgs-rule">
          <span>เกรด 0 / ร / มส / ขส</span>
          <select id="sg-rule-zero">${formatEvalOptionHtml(state.evalRules.zeroSpecial)}</select>
        </label>
      </div>

      <label class="sg-sgs-check-line">
        <input type="checkbox" id="sg-sgs-skip-filled" ${state.skipFilled ? 'checked' : ''}>
        <span>ข้ามคนที่กรอกคะแนนไว้แล้ว</span>
      </label>

      <div class="sg-sgs-summary-line">
        จับคู่ได้ <strong>${matchedRows.length}/${rows.length}</strong> คน •
        ได้ 3: <b>${counts['3']}</b> | ได้ 2: <b>${counts['2']}</b> | ได้ 1: <b>${counts['1']}</b>${counts['0'] > 0 ? ` | ได้ 0: <b>${counts['0']}</b>` : ''}${counts[''] > 0 ? ` | ข้าม: <b>${counts['']}</b>` : ''}
      </div>

      <div class="sg-sgs-table-wrap">
        <table class="sg-sgs-table">
          <thead>
            <tr>
              <th style="width: 26px;"></th>
              <th style="width: 54px;">รหัส</th>
              <th>ชื่อ-สกุล</th>
              <th style="width: 44px;">เกรด</th>
              <th style="width: 48px;">ระดับ</th>
            </tr>
          </thead>
          <tbody>${previewHtml || '<tr><td colspan="5" class="sg-td-empty">ไม่พบข้อมูลที่จับคู่ได้</td></tr>'}</tbody>
        </table>
      </div>

      ${evalBlockReasons.length > 0 ? `
        <div class="sg-sgs-alert sg-alert-warn" style="margin-top: 6px;">
          ⚠️ ยังกรอกไม่ได้: ${evalBlockReasons.map((r) => escapeHtml(r)).join(' • ')}
        </div>
      ` : ''}

      <div class="sg-sgs-actions">
        <button type="button" id="sg-sgs-fill-eval-btn" class="sg-sgs-btn sg-btn-primary" ${canFill ? '' : 'disabled'}>
          ⚡ กรอกลงตารางทันที (${willFillCount} คน)
        </button>
      </div>
    `;
  }

  function renderImportTab(ctx) {
    const mismatch = checkContextMismatch(state.payload, ctx);
    let bodyHtml = '';

    if (state.payload) {
      bodyHtml += `
        <div class="sg-sgs-payload-card">
          <div>
            <strong>ข้อมูลจาก Smart Grade:</strong> ${escapeHtml(state.payload.subjectCode)} ${escapeHtml(state.payload.subjectName)}
            • ห้อง <strong>${escapeHtml(state.payload.classroom)}</strong> (${state.payload.students.length} คน)
          </div>
          <button type="button" id="sg-sgs-clear-btn" class="sg-sgs-mini-btn">ล้าง</button>
        </div>
      `;

      if (mismatch.hasMismatch) {
        bodyHtml += `
          <div class="sg-sgs-alert sg-alert-err">
            <div><strong>⛔ แจ้งเตือน: เปิดผิดวิชาหรือผิดห้อง!</strong></div>
            ${mismatch.reasons.map((r) => `<div>• ${escapeHtml(r)}</div>`).join('')}
            <label class="sg-sgs-confirm-mismatch">
              <input type="checkbox" id="sg-sgs-allow-mismatch" ${state.allowMismatch ? 'checked' : ''}>
              <span>ยืนยันกรอกแม้รหัสวิชา/ห้องไม่ตรงกัน</span>
            </label>
          </div>
        `;
      }

      if (state.mode === 'MAIN') {
        bodyHtml += renderMainSection(ctx, mismatch);
      } else {
        bodyHtml += renderEvalSection(mismatch);
      }
    }

    return `
      <div class="sg-sgs-paste-box">
        <div class="sg-sgs-paste-head">
          <span>วางชุดข้อมูลจาก Smart Grade</span>
          <button type="button" id="sg-sgs-paste-btn" class="sg-sgs-mini-btn sg-mini-primary" ${state.isRunning ? 'disabled' : ''}>📋 วางจากคลิปบอร์ด</button>
        </div>
        <textarea id="sg-sgs-textarea" class="sg-sgs-textarea" placeholder='กดปุ่ม "🚀 ส่งไป SGS" ใน Smart Grade แล้วกดวางที่นี่ (Ctrl+V)' ${state.isRunning ? 'disabled' : ''}></textarea>
      </div>
      ${bodyHtml}
    `;
  }

  function renderRosterTab() {
    const roster = readCurrentRoster();
    const previewRows = roster.slice(0, 60).map((r) => `
      <tr>
        <td class="sg-td-center">${escapeHtml(r.no)}</td>
        <td class="sg-td-id">${escapeHtml(r.studentId)}</td>
        <td class="sg-td-name">${escapeHtml(r.fullName)}</td>
      </tr>
    `).join('');

    return `
      <div class="sg-sgs-note-box">
        ดึงรายชื่อนักเรียนจากหน้า SGS ห้องนี้ไปวางในหน้า <strong>"รายชื่อ → นำเข้ารายชื่อ"</strong> ของ Smart Grade เพื่อให้รหัสตรงกัน 100%
      </div>
      <div class="sg-sgs-summary-line">พบนักเรียนในหน้านี้ทั้งหมด <strong>${roster.length}</strong> คน</div>
      <div class="sg-sgs-table-wrap">
        <table class="sg-sgs-table">
          <thead>
            <tr>
              <th style="width: 44px;">เลขที่</th>
              <th style="width: 64px;">รหัส</th>
              <th>ชื่อ-สกุล</th>
            </tr>
          </thead>
          <tbody>${previewRows || '<tr><td colspan="3" class="sg-td-empty">ไม่พบรายชื่อในหน้านี้</td></tr>'}</tbody>
        </table>
      </div>
      <div class="sg-sgs-actions">
        <button type="button" id="sg-sgs-copy-roster-btn" class="sg-sgs-btn sg-btn-primary" ${roster.length > 0 ? '' : 'disabled'}>
          📋 คัดลอกรายชื่อห้องนี้ (${roster.length} คน)
        </button>
      </div>
    `;
  }

  function bindEvents(root) {
    const fab = root.querySelector('#sg-sgs-fab');
    if (fab) {
      fab.addEventListener('click', () => {
        state.open = !state.open;
        if (state.open && state.mode === 'MAIN' && state.selectedCols.size === 0) {
          initDefaultSelectedCols();
        }
        render();
      });
    }

    const closeBtn = root.querySelector('#sg-sgs-close');
    if (closeBtn) {
      closeBtn.addEventListener('click', () => {
        state.open = false;
        render();
      });
    }

    root.querySelectorAll('.sg-sgs-tab').forEach((btn) => {
      btn.addEventListener('click', () => {
        if (state.isRunning) return;
        state.tab = btn.getAttribute('data-tab');
        render();
      });
    });

    const pasteBtn = root.querySelector('#sg-sgs-paste-btn');
    if (pasteBtn) {
      pasteBtn.addEventListener('click', async () => {
        try {
          const text = await navigator.clipboard.readText();
          applyPastedText(text);
        } catch (e) {
          setStatus('⚠️ เบราว์เซอร์ไม่อนุญาตให้อ่านคลิปบอร์ดอัตโนมัติ กรุณากด Ctrl+V ในช่องข้อความ', 'warn');
          render();
          const taAfter = document.getElementById('sg-sgs-textarea');
          if (taAfter) taAfter.focus();
        }
      });
    }

    const refreshCtxBtn = root.querySelector('#sg-sgs-refresh-ctx');
    if (refreshCtxBtn) {
      refreshCtxBtn.addEventListener('click', () => {
        if (state.isRunning) return;
        const detected = detectPageMode();
        if (detected) state.mode = detected;
        syncContextState(true);
        render();
      });
    }

    const ta = root.querySelector('#sg-sgs-textarea');
    if (ta) {
      ta.addEventListener('input', () => {
        if (ta.value.trim().startsWith('{')) {
          applyPastedText(ta.value);
        }
      });
    }

    const clearBtn = root.querySelector('#sg-sgs-clear-btn');
    if (clearBtn) {
      clearBtn.addEventListener('click', () => {
        state.payload = null;
        state.allowMismatch = false;
        state.failedJobs = [];
        state.rowStatuses = {};
        setStatus('', 'info');
        render();
      });
    }

    const mismatchChk = root.querySelector('#sg-sgs-allow-mismatch');
    if (mismatchChk) {
      mismatchChk.addEventListener('change', () => {
        state.allowMismatch = mismatchChk.checked;
        render();
      });
    }

    const skipChk = root.querySelector('#sg-sgs-skip-filled');
    if (skipChk) {
      skipChk.addEventListener('change', () => {
        state.skipFilled = skipChk.checked;
        render();
      });
    }

    root.querySelectorAll('input[data-col-key]').forEach((cb) => {
      cb.addEventListener('change', () => {
        const key = cb.getAttribute('data-col-key');
        if (cb.checked) state.selectedCols.add(key);
        else state.selectedCols.delete(key);
        render();
      });
    });

    const startBtn = root.querySelector('#sg-sgs-start-btn');
    if (startBtn) {
      startBtn.addEventListener('click', () => {
        const { jobs } = buildMainJobs();
        runMainJobs(jobs, false);
      });
    }

    const stopBtn = root.querySelector('#sg-sgs-stop-btn');
    if (stopBtn) {
      stopBtn.addEventListener('click', () => {
        state.stopRequested = true;
      });
    }

    const retryBtn = root.querySelector('#sg-sgs-retry-btn');
    if (retryBtn) {
      retryBtn.addEventListener('click', () => {
        const retryList = state.failedJobs.slice();
        runMainJobs(retryList, true);
      });
    }

    const rHigh = root.querySelector('#sg-rule-high');
    const rMid = root.querySelector('#sg-rule-mid');
    const rLow = root.querySelector('#sg-rule-low');
    const rZero = root.querySelector('#sg-rule-zero');
    if (rHigh) rHigh.addEventListener('change', () => { state.evalRules.high = rHigh.value; render(); });
    if (rMid) rMid.addEventListener('change', () => { state.evalRules.mid = rMid.value; render(); });
    if (rLow) rLow.addEventListener('change', () => { state.evalRules.low = rLow.value; render(); });
    if (rZero) rZero.addEventListener('change', () => { state.evalRules.zeroSpecial = rZero.value; render(); });

    const fillEvalBtn = root.querySelector('#sg-sgs-fill-eval-btn');
    if (fillEvalBtn) {
      fillEvalBtn.addEventListener('click', runEvalFill);
    }

    const copyRosterBtn = root.querySelector('#sg-sgs-copy-roster-btn');
    if (copyRosterBtn) {
      copyRosterBtn.addEventListener('click', copyRosterToClipboard);
    }
  }

  function applyPastedText(text) {
    const res = parsePayloadText(text);
    if (!res.ok) {
      setStatus('⚠️ ' + res.error, 'error');
      render();
      return;
    }
    state.payload = res.payload;
    state.allowMismatch = false;
    state.failedJobs = [];
    state.rowStatuses = {};
    if (state.mode === 'MAIN') {
      initDefaultSelectedCols();
    }
    setStatus(`📥 โหลดข้อมูลแล้ว: ${res.payload.subjectCode} ห้อง ${res.payload.classroom} (${res.payload.students.length} คน)`, 'info');
    render();
  }

  function render() {
    let root = document.getElementById('sg-sgs-root');
    if (!root) {
      root = document.createElement('div');
      root.id = 'sg-sgs-root';
      document.body.appendChild(root);
    }

    if (!state.open) {
      root.innerHTML = `<button type="button" id="sg-sgs-fab" class="sg-sgs-fab">🎓 Smart Grade → SGS</button>`;
      bindEvents(root);
      return;
    }

    const ctx = readSgsContext();
    const statusHtml = state.statusMessage
      ? `<div class="sg-sgs-status sg-status-${escapeHtml(state.statusType)}">${escapeHtml(state.statusMessage)}</div>`
      : '';

    root.innerHTML = `
      <div class="sg-sgs-panel" role="dialog" aria-label="Smart Grade SGS Helper">
        <div class="sg-sgs-header">
          <div class="sg-sgs-title-box">
            <div class="sg-sgs-title">🎓 Smart Grade → SGS</div>
            <div class="sg-sgs-subtitle">${escapeHtml(MODE_LABELS[state.mode] || '')}</div>
          </div>
          <button type="button" id="sg-sgs-close" class="sg-sgs-close" title="ย่อหน้าต่าง">✕</button>
        </div>

        <div class="sg-sgs-ctx-bar">
          <span><strong>วิชา:</strong> ${escapeHtml(ctx.subjectCode || 'ยังไม่เลือก')}</span>
          <span><strong>กลุ่ม:</strong> ${escapeHtml(ctx.roomGroup || '-')}</span>
          <span style="display: inline-flex; align-items: center; gap: 4px;">
            <strong>หน้า:</strong> ${ctx.currentPage}/${ctx.totalPages}
            <button type="button" id="sg-sgs-refresh-ctx" class="sg-sgs-mini-btn" style="padding: 1px 5px; font-size: 10px;" title="อ่านข้อมูลหน้า SGS ใหม่" ${state.isRunning ? 'disabled' : ''}>🔄</button>
          </span>
        </div>

        ${ctx.totalPages > 1 ? `<div class="sg-sgs-alert sg-alert-warn">⚠️ หน้านี้มีมากกว่า 1 หน้า (${ctx.totalPages} หน้า) แนะนำตั้งเป็น <strong>100/หน้า</strong> เพื่อจับคู่ครบทั้งห้อง</div>` : ''}

        <div class="sg-sgs-tabs">
          <button type="button" class="sg-sgs-tab ${state.tab === 'import' ? 'active' : ''}" data-tab="import">🚀 นำเข้าลง SGS</button>
          <button type="button" class="sg-sgs-tab ${state.tab === 'roster' ? 'active' : ''}" data-tab="roster">📥 ดึงรายชื่อ</button>
        </div>

        <div class="sg-sgs-body">
          ${statusHtml}
          ${state.tab === 'import' ? renderImportTab(ctx) : renderRosterTab()}
        </div>
      </div>
    `;

    bindEvents(root);
  }

  let lastContextSig = '';
  let updateObserverTimer = null;
  let topicListenerAttached = false;

  function syncContextState(forceResetCols = false) {
    const ctx = readSgsContext();
    const sig = `${ctx.subjectCode}|${ctx.roomGroup}|${ctx.currentPage}|${ctx.totalPages}`;
    const changed = lastContextSig !== '' && sig !== lastContextSig;
    lastContextSig = sig;
    if (changed) {
      state.rowStatuses = {};
      state.failedJobs = [];
      state.allowMismatch = false;
    }
    if ((changed || forceResetCols) && state.mode === 'MAIN') {
      initDefaultSelectedCols();
    }
    return changed;
  }

  function attachPageWatchers() {
    const rootEl = document.getElementById('sg-sgs-root');
    const target =
      document.getElementById('ctl00_PageContent_UpdatePanel1') ||
      document.getElementById('aspnetForm') ||
      document.body;

    if (target && typeof MutationObserver === 'function') {
      const observer = new MutationObserver((mutations) => {
        if (!state.open || state.isRunning) return;
        const onlySelf = mutations.every((m) => {
          const r = document.getElementById('sg-sgs-root');
          return r && (m.target === r || r.contains(m.target));
        });
        if (onlySelf) return;
        clearTimeout(updateObserverTimer);
        updateObserverTimer = setTimeout(() => {
          if (!state.open || state.isRunning) return;
          const detected = detectPageMode();
          const modeChanged = detected && detected !== state.mode;
          if (detected) state.mode = detected;
          const ctxChanged = syncContextState(false);
          if (modeChanged || ctxChanged) {
            render();
          }
        }, 250);
      });
      observer.observe(target, { childList: true, subtree: true });
    }

    if (!topicListenerAttached) {
      topicListenerAttached = true;
      document.addEventListener('change', (ev) => {
        if (!state.open || state.isRunning) return;
        const el = ev.target;
        if (!el || !el.id) return;
        if (
          /^ctl00_PageContent_CheckBox([1-9]|10)$/.test(el.id) ||
          /^ctl00_PageContent_Check[1-5]$/.test(el.id)
        ) {
          render();
        }
      });
    }
    void rootEl;
  }

  function initWidget() {
    if (!document.body) return;
    const detected = detectPageMode();
    if (detected) {
      state.mode = detected;
      syncContextState(false);
      render();
      attachPageWatchers();
    }
  }

  if (document.body) {
    initWidget();
  } else {
    document.addEventListener('DOMContentLoaded', initWidget, { once: true });
  }

  // เผื่อหน้า ASP.NET UpdatePanel โหลดตารางช้ากว่าเล็กน้อย
  if (!state.mode) {
    setTimeout(() => {
      if (!state.mode) initWidget();
    }, 1000);
  }
})();
