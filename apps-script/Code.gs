/**
 * สุ่มเวร RTI ช่วงเทศกาลปีใหม่ 2570 — ฐานข้อมูล Google Sheets + Apps Script
 *
 * วางสคริปต์นี้ในไฟล์ Google Sheets ที่มีชีต "ชื่อ PI", "ชื่อ Sup", "ชื่อ JIT"
 * (และถ้ามีชีต "เวร PI", "เวร Sup", "เวร JIT" ผลจะถูกเขียนลงคอลัมน์ B ให้อัตโนมัติ)
 * จากนั้นรันฟังก์ชัน setup() หนึ่งครั้ง แล้ว Deploy เป็น Web app
 *
 * อย่าแก้ไข/สลับลำดับรายชื่อหลังเริ่มสุ่มแล้ว เพราะผลอ้างอิงตามลำดับแถว
 */

const GROUPS = {
  pi:  { title: 'PI',  names: 'ชื่อ PI',  out: 'เวร PI',  slots: 2 },
  sup: { title: 'Sup', names: 'ชื่อ Sup', out: 'เวร Sup', slots: 2 },
  jit: { title: 'JIT', names: 'ชื่อ JIT', out: 'เวร JIT', slots: 16 }
};
const LOG = 'ผลสุ่ม';
const HEAD = ['กลุ่ม', 'ลำดับ', 'ชื่อ', 'ได้เวร', 'ช่อง', 'เวร', 'อัตโนมัติ', 'จากกลุ่ม', 'ช่องของกลุ่มนั้น', 'token', 'เวลา'];

/** รันครั้งเดียวหลังวางสคริปต์: สร้างชีต "ผลสุ่ม" และรหัสผู้ดูแล (ดูได้ใน Execution log) */
function setup() {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName(LOG) || ss.insertSheet(LOG);
  sh.getRange(1, 1, 1, HEAD.length).setValues([HEAD]).setFontWeight('bold');
  sh.setFrozenRows(1);
  readNames_(); // ตรวจว่ามีชีตรายชื่อครบ
  const p = PropertiesService.getScriptProperties();
  if (!p.getProperty('ADMIN_KEY')) p.setProperty('ADMIN_KEY', Utilities.getUuid().slice(0, 8));
  Logger.log('ตั้งค่าเรียบร้อย รหัสผู้ดูแล (ADMIN_KEY) = ' + p.getProperty('ADMIN_KEY'));
}

/* ---------- Web app ---------- */

function doGet(e) {
  try {
    return json_(state_());
  } catch (err) {
    return json_({ ok: false, code: 'error', message: String(err && err.message || err) });
  }
}

function doPost(e) {
  try {
    const body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (body.action === 'draw') return json_(draw_(String(body.g), Number(body.i), String(body.token || '')));
    if (body.action === 'reset') return json_(reset_(String(body.g), String(body.key || '')));
    return json_({ ok: false, code: 'bad', message: 'unknown action' });
  } catch (err) {
    return json_({ ok: false, code: 'error', message: String(err && err.message || err) });
  }
}

/* ---------- ข้อมูล ---------- */

function state_() {
  const names = readNames_();
  const groups = {};
  Object.keys(GROUPS).forEach(g => groups[g] = { title: GROUPS[g].title, slots: GROUPS[g].slots, names: names[g] });
  const draws = readDraws_().map(r => ({ g: r.g, i: r.i, duty: r.duty, slot: r.slot, auto: r.auto, src: r.src, srcSlot: r.srcSlot }));
  return { ok: true, groups: groups, draws: draws };
}

const clean_ = s => String(s == null ? '' : s).replace(/\s+/g, ' ').trim();

function readNames_() {
  const ss = SpreadsheetApp.getActive();
  const out = {};
  Object.keys(GROUPS).forEach(g => {
    const sh = ss.getSheetByName(GROUPS[g].names);
    if (!sh) throw new Error('ไม่พบชีต "' + GROUPS[g].names + '"');
    out[g] = sh.getDataRange().getValues().filter(r => clean_(r[0])).map(r => clean_(r[0] + ' ' + (r[1] || '')));
  });
  return out;
}

function logSheet_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(LOG);
  if (!sh) {
    sh = ss.insertSheet(LOG);
    sh.getRange(1, 1, 1, HEAD.length).setValues([HEAD]);
    sh.setFrozenRows(1);
  }
  return sh;
}

function readDraws_() {
  const sh = logSheet_();
  const n = sh.getLastRow() - 1;
  if (n < 1) return [];
  return sh.getRange(2, 1, n, HEAD.length).getValues().map((r, k) => ({
    row: k + 2, g: String(r[0]), i: Number(r[1]), name: String(r[2]), duty: r[3] === true,
    slot: Number(r[4]), auto: r[6] === true, src: String(r[7] || ''), srcSlot: r[8] === '' ? -1 : Number(r[8]),
    token: String(r[9] || '')
  })).filter(r => GROUPS[r.g] && Number.isInteger(r.i) && r.i >= 0);
}

function label_(g, k) {
  if (g === 'jit') return 'Day ' + (Math.floor(k / 2) + 1);
  return k === 0 ? 'Day 1 – Day 4' : 'Day 5 – Day 8';
}

const other_ = g => g === 'pi' ? 'sup' : g === 'sup' ? 'pi' : null;

function twin_(names, g, i) {
  const o = other_(g);
  if (!o) return -1;
  return names[o].indexOf(names[g][i]);
}

/* ---------- สุ่ม ---------- */

function draw_(g, idx, token) {
  if (!GROUPS[g]) return { ok: false, code: 'bad', message: 'unknown group' };
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return { ok: false, code: 'busy' };
  try {
    const names = readNames_();
    if (!Number.isInteger(idx) || idx < 0 || idx >= names[g].length) return { ok: false, code: 'bad', message: 'unknown name' };
    const rs = readDraws_().filter(r => r.i < names[r.g].length);
    const has = (g2, i2) => rs.some(r => r.g === g2 && r.i === i2);
    const pub = r => ({ g: r.g, i: r.i, duty: r.duty, slot: r.slot, auto: r.auto, src: r.src, srcSlot: r.srcSlot });

    const mine = rs.find(r => r.g === g && r.i === idx);
    if (mine) return { ok: true, doc: pub(mine), already: true };
    if (token) {
      const o = rs.find(r => r.g === g && r.token === token && !r.auto);
      if (o) return { ok: false, code: 'once', name: names[g][o.i] };
    }

    const freeOf = g2 => {
      const taken = new Set(rs.filter(r => r.g === g2 && r.duty).map(r => r.slot));
      const f = [];
      for (let k = 0; k < GROUPS[g2].slots; k++) if (!taken.has(k)) f.push(k);
      return f;
    };
    const free = freeOf(g);
    const o = other_(g);
    const t = twin_(names, g, idx);
    let duty, contested = false;

    if (!o) {
      const left = names[g].length - new Set(rs.filter(r => r.g === g).map(r => r.i)).size;
      duty = free.length > 0 && Math.random() * left < free.length;
    } else {
      // a = ยังไม่สุ่มและไม่มีชื่อซ้อน, c = ชื่อซ้อนที่ยังไม่สุ่มทั้งสองกลุ่ม (ได้เวรได้กลุ่มเดียว)
      const a = { pi: 0, sup: 0 };
      let c = 0;
      ['pi', 'sup'].forEach(g2 => names[g2].forEach((_, i2) => {
        if (has(g2, i2)) return;
        const t2 = twin_(names, g2, i2);
        if (t2 >= 0 && !has(other_(g2), t2)) { if (g2 === 'pi') c++; } else a[g2]++;
      }));
      const F = { pi: freeOf('pi').length, sup: freeOf('sup').length };
      const feas = s => s.F.pi <= s.a.pi + s.c && s.F.sup <= s.a.sup + s.c && s.F.pi + s.F.sup <= s.a.pi + s.a.sup + s.c;
      contested = t >= 0 && !has(o, t);
      const sD = { F: Object.assign({}, F), a: Object.assign({}, a), c: c };
      const sN = { F: Object.assign({}, F), a: Object.assign({}, a), c: c };
      sD.F[g]--; if (contested) sD.c--; else sD.a[g]--;
      if (contested) { sN.c--; sN.a[o]++; } else sN.a[g]--;
      const okD = free.length > 0 && feas(sD), okN = feas(sN), E = a[g] + c;
      duty = okD && !okN ? true : !okD ? false : Math.random() * E < free.length;
    }

    const slot = duty ? free[Math.floor(Math.random() * free.length)] : -1;
    const now = new Date();
    const sh = logSheet_();
    const doc = { g: g, i: idx, duty: duty, slot: slot, auto: false, src: '', srcSlot: -1 };
    sh.appendRow([g, idx, names[g][idx], duty, slot, duty ? label_(g, slot) : 'ไม่ได้อยู่เวร', false, '', '', token, now]);
    let auto = null;
    if (duty && contested) {
      auto = { g: o, i: t, duty: false, slot: -1, auto: true, src: g, srcSlot: slot };
      sh.appendRow([o, t, names[o][t], false, -1, 'ไม่ต้องอยู่เวร (ได้เวร ' + GROUPS[g].title + ' แล้ว)', true, g, slot, token, now]);
    }
    SpreadsheetApp.flush();
    writeRoster_(names);
    return { ok: true, doc: doc, auto: auto };
  } finally {
    lock.releaseLock();
  }
}

/** เขียนชื่อผู้ได้เวรลงคอลัมน์ B ของชีต "เวร PI", "เวร Sup", "เวร JIT" (ถ้ามีชีตนั้น) */
function writeRoster_(names) {
  const ss = SpreadsheetApp.getActive();
  const rs = readDraws_();
  Object.keys(GROUPS).forEach(g => {
    const sh = ss.getSheetByName(GROUPS[g].out);
    if (!sh) return;
    const n = g === 'jit' ? 16 : 8;
    const vals = new Array(n).fill('');
    rs.filter(r => r.g === g && r.duty && r.i < names[g].length).forEach(r => {
      if (g === 'jit') vals[r.slot] = names[g][r.i];
      else for (let d = 0; d < 4; d++) vals[r.slot * 4 + d] = names[g][r.i];
    });
    sh.getRange(1, 2, n, 1).setValues(vals.map(v => [v]));
  });
}

/* ---------- ผู้ดูแล ---------- */

function reset_(g, key) {
  if (!GROUPS[g]) return { ok: false, code: 'bad', message: 'unknown group' };
  const real = PropertiesService.getScriptProperties().getProperty('ADMIN_KEY');
  if (!real || key !== real) return { ok: false, code: 'key' };
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return { ok: false, code: 'busy' };
  try {
    const o = other_(g);
    // ลบผลของกลุ่มนี้ (ยกเว้นรายการที่ถูกตัดสิทธิ์เพราะได้เวรอีกกลุ่ม) และรายการ "ไม่ต้องอยู่เวร" ในอีกกลุ่มที่เกิดจากกลุ่มนี้
    const del = readDraws_().filter(r => (r.g === g && !r.auto) || (o && r.g === o && r.auto && r.src === g)).map(r => r.row);
    const sh = logSheet_();
    del.sort((x, y) => y - x).forEach(row => sh.deleteRow(row));
    SpreadsheetApp.flush();
    writeRoster_(readNames_());
    return { ok: true, removed: del.length };
  } finally {
    lock.releaseLock();
  }
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
