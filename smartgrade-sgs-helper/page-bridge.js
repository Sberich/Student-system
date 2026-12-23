(() => {
  'use strict';

  const ORIGIN_RE = /^https?:\/\/([a-z0-9-]+\.)?bopp-obec\.info$/i;
  const PAGE_ORIGIN = window.location.origin;
  const SAVE_TIMEOUT_MS = 15000;

  function reply(reqId, payload) {
    window.postMessage(
      Object.assign({ __sgSgsBridge: true, dir: 'to-ext', reqId }, payload),
      PAGE_ORIGIN
    );
  }

  function handleSaveCell(reqId, data) {
    const el = document.getElementById(data.inputId);
    if (!el) {
      reply(reqId, { ok: false, error: 'ไม่พบช่องกรอกคะแนนในหน้า SGS' });
      return;
    }
    if (el.disabled) {
      reply(reqId, { ok: false, error: 'ช่องนี้ถูกล็อกอยู่ (disabled)' });
      return;
    }
    if (!window.PageMethods || typeof window.PageMethods.SaveMe !== 'function') {
      reply(reqId, { ok: false, error: 'ไม่พบฟังก์ชันบันทึกอัตโนมัติ (PageMethods.SaveMe)' });
      return;
    }

    const valStr = String(data.val);
    const sidStr = String(data.sid);
    const tridStr = String(data.trid);
    const prevVal = el.value;

    let settled = false;
    const done = (payload) => {
      if (settled) return;
      settled = true;
      clearTimeout(timer);
      if (!payload.ok) {
        el.value = prevVal;
      }
      reply(reqId, payload);
    };

    const timer = setTimeout(() => {
      done({ ok: false, error: 'หมดเวลาเชื่อมต่อ SGS (เน็ตอาจหลุดหรือเซิร์ฟเวอร์ช้า)' });
    }, SAVE_TIMEOUT_MS);

    el.value = valStr;

    try {
      window.PageMethods.SaveMe(
        sidStr,
        valStr,
        tridStr,
        (result) => {
          if (String(result) !== 'True') {
            done({ ok: false, error: String(result || 'SGS ปฏิเสธค่าที่ส่งไป') });
            return;
          }

          if (data.fetchGr && typeof window.PageMethods.GetGr === 'function') {
            try {
              window.PageMethods.GetGr(
                tridStr,
                (grRes) => {
                  const ttEl = data.ttId ? document.getElementById(data.ttId) : null;
                  const grEl = data.grId ? document.getElementById(data.grId) : null;
                  const totalPercent = Array.isArray(grRes) && grRes[0] !== undefined ? String(grRes[0]) : '';
                  const grade = Array.isArray(grRes) && grRes[1] !== undefined ? String(grRes[1]) : '';
                  if (ttEl) ttEl.value = totalPercent;
                  if (grEl) grEl.value = grade;
                  done({ ok: true, totalPercent, grade });
                },
                (grErr) => {
                  const msg = (grErr && (grErr._message || grErr.message)) || 'อัปเดต %/เกรดไม่สำเร็จ';
                  done({ ok: true, gradeWarn: String(msg) });
                }
              );
            } catch (grCatch) {
              done({ ok: true, gradeWarn: String(grCatch && grCatch.message ? grCatch.message : 'เรียก GetGr ไม่สำเร็จ') });
            }
          } else {
            done({ ok: true });
          }
        },
        (err) => {
          const msg = (err && (err._message || err.message)) || 'เชื่อมต่อ SGS ไม่สำเร็จ (เน็ตอาจหลุด)';
          done({ ok: false, error: String(msg) });
        }
      );
    } catch (err) {
      done({ ok: false, error: String(err && err.message ? err.message : 'เกิดข้อผิดพลาดขณะเรียก SaveMe') });
    }
  }

  window.addEventListener('message', (event) => {
    if (event.source !== window) return;
    if (!ORIGIN_RE.test(event.origin) || event.origin !== PAGE_ORIGIN) return;
    const msg = event.data;
    if (!msg || msg.__sgSgsBridge !== true || msg.dir !== 'to-page') return;

    const reqId = msg.reqId;
    const action = msg.action;

    if (action === 'ping') {
      reply(reqId, {
        ok: true,
        hasPageMethods: Boolean(window.PageMethods && typeof window.PageMethods.SaveMe === 'function'),
        hasGetGr: Boolean(window.PageMethods && typeof window.PageMethods.GetGr === 'function'),
        hasCheck: typeof window.check === 'function'
      });
      return;
    }

    if (action === 'unlockColumn') {
      const cb = document.getElementById(msg.checkboxId);
      if (!cb || cb.disabled) {
        reply(reqId, { ok: false, error: 'ช่องนี้ถูกปิดรอบโดยฝ่ายวัดผล' });
        return;
      }
      if (!cb.checked) {
        cb.checked = true;
        if (typeof window.check === 'function') {
          try {
            window.check(true, String(msg.colName || ''));
          } catch (e) {
            reply(reqId, { ok: false, error: String(e && e.message ? e.message : 'ปลดล็อกคอลัมน์ไม่สำเร็จ') });
            return;
          }
        } else {
          cb.dispatchEvent(new Event('click', { bubbles: true }));
        }
      }
      reply(reqId, { ok: true });
      return;
    }

    if (action === 'saveCell') {
      handleSaveCell(reqId, msg);
      return;
    }

    reply(reqId, { ok: false, error: 'Unknown bridge action: ' + String(action) });
  });
})();
