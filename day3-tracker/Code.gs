/**
 * Day 3 Build Tracker backend (Google Apps Script, bound to a Google Sheet).
 * 1. Change TRAINER_PASSWORD below IN THE APPS SCRIPT EDITOR ONLY (never in GitHub).
 * 2. Deploy > New deployment > Web app > Execute as: Me > Who has access: Anyone.
 */
const TRAINER_PASSWORD = 'CHANGE_ME';

const HEAD = ['Key','Last updated','Name(s)','Working','Team','Team members','Department','Use case','Build type','Stage','RAG','Blocker','Help now','Level 1','Level 1 done when','Level 2','Level 3','Hours saved/month','Checkpoints sent','Trainer note','Note time','Data (do not edit)'];
const STAGES = ["Not started","Scenarios listed","Use case chosen","As-is mapped","Approach agreed","Levels defined","Building Level 1","Level 1 working","Building Level 2","Level 2 working","Level 3 working"];

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName('Learners');
  if (!sh) {
    sh = ss.insertSheet('Learners');
    sh.getRange(1, 1, 1, HEAD.length).setValues([HEAD]).setFontWeight('bold').setBackground('#14213D').setFontColor('#ffffff');
    sh.setFrozenRows(1);
  }
  return sh;
}
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function findRow_(sh, key) {
  const n = sh.getLastRow(); if (n < 2) return -1;
  const keys = sh.getRange(2, 1, n - 1, 1).getValues();
  for (let i = 0; i < keys.length; i++) if (keys[i][0] === key) return i + 2;
  return -1;
}
function okKey_(k) { return typeof k === 'string' && /^[A-Za-z0-9]{10,40}$/.test(k); }
function s_(v) { v = v == null ? '' : String(v); return /^[=+\-@]/.test(v) ? "'" + v : v.slice(0, 2000); }
function rowOf_(key, d, note, noteAt) {
  const g = (o, k) => (o && o[k]) || '';
  const lv = d.lv || [], cur = d.cur || {}, st = Math.max(+d.stageN || 0, cur.stage != null ? +cur.stage : 0);
  return [key, new Date(), s_(d.names), s_(d.mode), s_(d.team), s_(d.members), s_(d.dept), s_(g(d.uc,'title')), s_(g(d.rec,'type')),
    STAGES[st] || '', ({R:'Red',A:'Amber',G:'Green'})[cur.rag] || '', s_(cur.blk), d.help ? 'YES' : '',
    s_(g(lv[0],'what')), s_(g(lv[0],'done')), s_(g(lv[1],'what')), s_(g(lv[2],'what')), s_(g(d.uc,'save')),
    (d.hist || []).map(h => h.cp).join(' '), note || '', noteAt || '', JSON.stringify(d).slice(0, 45000)];
}

function doGet() { return out_({ ok: true, service: 'day3-tracker' }); }

function doPost(e) {
  let q; try { q = JSON.parse(e.postData.contents); } catch (_) { return out_({ ok: false, err: 'bad request' }); }
  const sh = sheet_();
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    if (q.a === 'load') {
      if (!okKey_(q.key)) return out_({ ok: false, err: 'bad key' });
      const r = findRow_(sh, q.key); if (r < 0) return out_({ ok: true, data: null });
      const v = sh.getRange(r, 1, 1, HEAD.length).getValues()[0];
      let d = null; try { d = JSON.parse(v[21]); } catch (_) {}
      return out_({ ok: true, data: d, note: v[19] || '' });
    }
    if (q.a === 'save') {
      if (!okKey_(q.key) || typeof q.data !== 'object') return out_({ ok: false, err: 'bad data' });
      const r = findRow_(sh, q.key);
      let note = '', noteAt = '';
      if (r > 0) { const v = sh.getRange(r, 20, 1, 2).getValues()[0]; note = v[0]; noteAt = v[1]; }
      const row = rowOf_(q.key, q.data, note, noteAt);
      if (r > 0) sh.getRange(r, 1, 1, HEAD.length).setValues([row]); else sh.appendRow(row);
      return out_({ ok: true, note: note });
    }
    // trainer actions
    if (TRAINER_PASSWORD === 'CHANGE_ME') return out_({ ok: false, err: 'password not set' });
    if (String(q.pw || '').trim() !== TRAINER_PASSWORD.trim()) return out_({ ok: false, err: 'wrong password' });
    if (q.a === 'board') {
      const n = sh.getLastRow(); if (n < 2) return out_({ ok: true, rows: [] });
      const vals = sh.getRange(2, 1, n - 1, HEAD.length).getValues();
      return out_({ ok: true, rows: vals.map(v => { let d = {}; try { d = JSON.parse(v[21]); } catch (_) {} return { key: v[0], note: v[19] || '', data: d }; }) });
    }
    if (q.a === 'note' || q.a === 'helped') {
      const r = findRow_(sh, q.key); if (r < 0) return out_({ ok: false, err: 'not found' });
      if (q.a === 'note') sh.getRange(r, 20, 1, 2).setValues([[s_(q.text), new Date()]]);
      else {
        const v = sh.getRange(r, 22).getValue(); let d = {}; try { d = JSON.parse(v); } catch (_) {}
        d.help = false; sh.getRange(r, 13).setValue(''); sh.getRange(r, 22).setValue(JSON.stringify(d));
      }
      return out_({ ok: true });
    }
    return out_({ ok: false, err: 'unknown action' });
  } finally { lock.releaseLock(); }
}
