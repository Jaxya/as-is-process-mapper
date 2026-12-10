/**
 * Builder Tracker backend (Google Apps Script, bound to a Google Sheet).
 * One deployment serves every training you run. Each training gets its own tab (T_<code>),
 * and its settings live on the "Trainings" tab. Create and edit trainings from the Trainer tab of the page.
 *
 * Setup (once):
 * 1. Change TRAINER_PASSWORD below IN THE APPS SCRIPT EDITOR ONLY (never in GitHub). Save.
 * 2. Deploy > New deployment > Web app > Execute as: Me > Who has access: Anyone > Deploy.
 * 3. Put the Web app URL (ends in /exec) into the API line of index.html.
 * After any change to this script: Deploy > Manage deployments > Edit (pencil) > Version: New version > Deploy.
 */
const TRAINER_PASSWORD = 'CHANGE_ME';

const HEAD = ['Key','Last updated','Name(s)','Working','Team','Team members','Group','Short code','Use case','Build type','Stage','RAG','Blocker','Help now','Level 1','Level 1 done when','Level 2','Level 3','Hours saved/month','Checkpoints sent','Trainer note','Note time','Data (do not edit)'];
const C_HELP = HEAD.indexOf('Help now') + 1, C_NOTE = HEAD.indexOf('Trainer note') + 1, C_DATA = HEAD.indexOf('Data (do not edit)') + 1;
const STAGES = ["Not started","Scenarios listed","Use case chosen","As-is mapped","Approach agreed","Levels defined","Building Level 1","Level 1 working","Building Level 2","Level 2 working","Level 3 working"];
const T_HEAD = ['Code','Title','Settings (edit in the app)','Created','Updated'];

function ss_() { return SpreadsheetApp.getActiveSpreadsheet(); }
function styleHead_(sh, head) {
  sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold').setBackground('#14213D').setFontColor('#ffffff');
  sh.setFrozenRows(1);
}
function trainings_() {
  let sh = ss_().getSheetByName('Trainings');
  if (!sh) { sh = ss_().insertSheet('Trainings', 0); styleHead_(sh, T_HEAD); }
  return sh;
}
function okCode_(c) { return typeof c === 'string' && /^[a-z0-9][a-z0-9-]{1,29}$/.test(c); }
function okKey_(k) { return typeof k === 'string' && /^[A-Za-z0-9]{10,40}$/.test(k); }
function tab_(code) {
  const name = 'T_' + code;
  let sh = ss_().getSheetByName(name);
  if (!sh) { sh = ss_().insertSheet(name); styleHead_(sh, HEAD); }
  return sh;
}
function findTraining_(code) {
  const sh = trainings_(), n = sh.getLastRow();
  if (n < 2) return { sh: sh, row: -1 };
  const v = sh.getRange(2, 1, n - 1, 3).getValues();
  for (let i = 0; i < v.length; i++) if (v[i][0] === code) {
    let cfg = null; try { cfg = JSON.parse(v[i][2]); } catch (_) {}
    return { sh: sh, row: i + 2, cfg: cfg };
  }
  return { sh: sh, row: -1 };
}
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function findRow_(sh, key) {
  const n = sh.getLastRow(); if (n < 2) return -1;
  const keys = sh.getRange(2, 1, n - 1, 1).getValues();
  for (let i = 0; i < keys.length; i++) if (keys[i][0] === key) return i + 2;
  return -1;
}
function s_(v) { v = v == null ? '' : String(v); v = v.slice(0, 2000); return /^[=+\-@]/.test(v) ? "'" + v : v; }
function rowOf_(key, d, note, noteAt) {
  const g = (o, k) => (o && o[k]) || '';
  const lv = d.lv || [], cur = d.cur || {}, st = Math.max(+d.stageN || 0, cur.stage != null ? +cur.stage : 0);
  return [key, new Date(), s_(d.names), s_(d.mode), s_(d.team), s_(d.members), s_(d.dept), s_(d.code), s_(g(d.uc,'title')), s_(g(d.rec,'type')),
    STAGES[st] || '', ({R:'Red',A:'Amber',G:'Green'})[cur.rag] || '', s_(cur.blk), d.help ? 'YES' : '',
    s_(g(lv[0],'what')), s_(g(lv[0],'done')), s_(g(lv[1],'what')), s_(g(lv[2],'what')), s_(g(d.uc,'save')),
    s_((d.hist || []).map(h => h.cp).join(', ')), note || '', noteAt || '', JSON.stringify(d).slice(0, 45000)];
}

function doGet() { return out_({ ok: true, service: 'builder-tracker' }); }

function doPost(e) {
  let q; try { q = JSON.parse(e.postData.contents); } catch (_) { return out_({ ok: false, err: 'bad request' }); }
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    // ---------- learner actions ----------
    if (q.a === 'config' || q.a === 'load' || q.a === 'save') {
      if (!okCode_(q.c)) return out_({ ok: false, err: 'no training' });
      const t = findTraining_(q.c); if (t.row < 0 || !t.cfg) return out_({ ok: false, err: 'no training' });
      if (q.a === 'config') return out_({ ok: true, cfg: t.cfg });
      const sh = tab_(q.c);
      if (q.a === 'load') {
        if (!okKey_(q.key)) return out_({ ok: false, err: 'bad key' });
        const r = findRow_(sh, q.key); if (r < 0) return out_({ ok: true, data: null });
        const v = sh.getRange(r, 1, 1, HEAD.length).getValues()[0];
        let d = null; try { d = JSON.parse(v[C_DATA - 1]); } catch (_) {}
        return out_({ ok: true, data: d, note: v[C_NOTE - 1] || '' });
      }
      if (!okKey_(q.key) || !q.data || typeof q.data !== 'object') return out_({ ok: false, err: 'bad data' });
      const r = findRow_(sh, q.key);
      let note = '', noteAt = '';
      if (r > 0) { const v = sh.getRange(r, C_NOTE, 1, 2).getValues()[0]; note = v[0]; noteAt = v[1]; }
      const row = rowOf_(q.key, q.data, note, noteAt);
      if (r > 0) sh.getRange(r, 1, 1, HEAD.length).setValues([row]); else sh.appendRow(row);
      return out_({ ok: true, note: note });
    }

    // ---------- trainer actions ----------
    if (TRAINER_PASSWORD === 'CHANGE_ME') return out_({ ok: false, err: 'password not set' });
    if (String(q.pw || '').trim() !== TRAINER_PASSWORD.trim()) return out_({ ok: false, err: 'wrong password' });

    if (q.a === 'list') {
      const sh = trainings_(), n = sh.getLastRow();
      if (n < 2) return out_({ ok: true, list: [] });
      const v = sh.getRange(2, 1, n - 1, T_HEAD.length).getValues();
      return out_({ ok: true, list: v.filter(x => x[0]).map(x => {
        const tsh = ss_().getSheetByName('T_' + x[0]);
        return { code: x[0], title: x[1], count: tsh ? Math.max(tsh.getLastRow() - 1, 0) : 0, updated: x[4] ? new Date(x[4]).getTime() : 0 };
      }) });
    }
    if (q.a === 'setcfg') {
      if (!okCode_(q.c)) return out_({ ok: false, err: 'bad code' });
      if (!q.cfg || typeof q.cfg !== 'object') return out_({ ok: false, err: 'bad settings' });
      const json = JSON.stringify(q.cfg);
      if (json.length > 40000) return out_({ ok: false, err: 'settings too long' });
      const t = findTraining_(q.c);
      if (q.create && t.row > 0) return out_({ ok: false, err: 'code taken' });
      const title = s_(q.cfg.title || q.c);
      if (t.row > 0) t.sh.getRange(t.row, 2, 1, 4).setValues([[title, json, t.sh.getRange(t.row, 4).getValue() || new Date(), new Date()]]);
      else { t.sh.appendRow([q.c, title, json, new Date(), new Date()]); tab_(q.c); }
      return out_({ ok: true });
    }
    if (!okCode_(q.c) || findTraining_(q.c).row < 0) return out_({ ok: false, err: 'no training' });
    const sh = tab_(q.c);
    if (q.a === 'board') {
      const n = sh.getLastRow(); if (n < 2) return out_({ ok: true, rows: [] });
      const vals = sh.getRange(2, 1, n - 1, HEAD.length).getValues();
      return out_({ ok: true, rows: vals.filter(v => v[0]).map(v => { let d = {}; try { d = JSON.parse(v[C_DATA - 1]); } catch (_) {} return { key: v[0], note: v[C_NOTE - 1] || '', data: d }; }) });
    }
    if (q.a === 'note' || q.a === 'helped') {
      const r = findRow_(sh, q.key); if (r < 0) return out_({ ok: false, err: 'not found' });
      if (q.a === 'note') sh.getRange(r, C_NOTE, 1, 2).setValues([[s_(q.text), new Date()]]);
      else {
        const v = sh.getRange(r, C_DATA).getValue(); let d = {}; try { d = JSON.parse(v); } catch (_) {}
        d.help = false; sh.getRange(r, C_HELP).setValue(''); sh.getRange(r, C_DATA).setValue(JSON.stringify(d));
      }
      return out_({ ok: true });
    }
    return out_({ ok: false, err: 'unknown action' });
  } finally { lock.releaseLock(); }
}
