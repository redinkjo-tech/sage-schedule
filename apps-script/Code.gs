/* 세이지 일정표 - 구글 시트 연동 + 급여명세서 (Apps Script)
 *
 * 이 파일의 SALT·INIT_HASH 값은 자리표시자입니다. 실제 값은 배포한 Apps Script 안에만 넣고,
 * GitHub(공개 저장소)에는 올리지 마세요. 비밀번호 원문은 어디에도 저장하지 않고, 해시만 보관합니다.
 */
const SS_ID = '1A2O-9vpckVJxRSgnCHWtL8skKqhIDxI3W-l7USux_zc';
const SHEET = '일정';
const COLS = ['id', 'date', 'time', 'client', 'counselor', 'type', 'status', 'memo'];
const PAY = '급여';                       // 급여명세서 데이터 (name | ym | json | updated)
const SALT = '__SALT__';
const INIT_HASH = __HASHES__;             // { GATE, ADMIN, 이름... } 초기 비밀번호 해시

function ss_() { return SpreadsheetApp.openById(SS_ID); }
function sh_() {
  const ss = ss_();
  let sh = ss.getSheetByName(SHEET);
  if (!sh) {
    sh = ss.insertSheet(SHEET);
    sh.getRange(1, 1, 1, COLS.length).setValues([COLS]).setFontWeight('bold');
    sh.getRange(2, 1, sh.getMaxRows() - 1, COLS.length).setNumberFormat('@');
    sh.setFrozenRows(1);
  }
  return sh;
}
function paySh_() {
  const ss = ss_();
  let sh = ss.getSheetByName(PAY);
  if (!sh) {
    sh = ss.insertSheet(PAY);
    sh.getRange(1, 1, 1, 4).setValues([['name', 'ym', 'json', 'updated']]).setFontWeight('bold');
    sh.getRange(2, 1, sh.getMaxRows() - 1, 4).setNumberFormat('@');
    sh.setFrozenRows(1);
  }
  return sh;
}
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

/* ---------- 비밀번호 확인 (서버에서만) ---------- */
function hash_(k, p) {
  const raw = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, SALT + ':' + k + ':' + p, Utilities.Charset.UTF_8);
  return raw.map(b => ('0' + (b < 0 ? b + 256 : b).toString(16)).slice(-2)).join('');
}
function stored_(k) { return PropertiesService.getScriptProperties().getProperty('h_' + k) || INIT_HASH[k] || null; }
// 'ok' | 'bad' | 'locked'  (틀리면 횟수를 세고, 한도를 넘으면 잠시 잠금)
function check_(k, p, limit, secs) {
  const h = stored_(k);
  if (!h) return 'bad';
  const c = CacheService.getScriptCache(), fk = 'f' + hash_('F', k).slice(0, 20);
  const n = Number(c.get(fk) || 0);
  if (n >= limit) return 'locked';
  if (hash_(k, String(p)) === h) { c.remove(fk); return 'ok'; }
  c.put(fk, String(n + 1), secs);
  return 'bad';
}
const gate_ = k => check_('GATE', k, 40, 600) === 'ok';
const RESERVED = ['GATE', 'ADMIN'];
function people_() {
  const set = {};
  Object.keys(INIT_HASH).forEach(k => set[k] = 1);
  const pr = PropertiesService.getScriptProperties().getKeys();
  pr.forEach(k => { if (k.indexOf('h_') === 0) set[k.slice(2)] = 1; });
  return Object.keys(set).filter(k => RESERVED.indexOf(k) < 0).sort();
}
function slips_() {
  const sh = paySh_(), n = sh.getLastRow();
  if (n < 2) return [];
  return sh.getRange(2, 1, n - 1, 3).getDisplayValues().filter(r => r[0] && r[1]).map(r => {
    let rec = null; try { rec = JSON.parse(r[2]); } catch (e) {}
    return rec ? { name: r[0], ym: r[1], rec } : null;
  }).filter(Boolean);
}
function authFail_(res) { return out_({ ok: false, error: res === 'locked' ? 'locked' : 'bad' }); }

/* ---------- 매월 자동 작업 ----------
 * 매월 1일 이후 앱에 처음 접속하는 순간 한 번 실행됩니다.
 *  1) 전달 급여명세서 생성 (일정표의 상담 횟수 기준, 이미 있는 명세서는 건드리지 않음)
 *  2) 이번 달 일정표를 다음 달로 복사 (같은 주차·같은 요일, 보강·숫자 메모 제외, 중복 제외)
 */
const TZ = 'Asia/Seoul';
function ymNow_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM'); }
function addMonth_(y, k) { const p = y.split('-').map(Number), d = new Date(p[0], p[1] - 1 + k, 1); return d.getFullYear() + '-' + ('0' + (d.getMonth() + 1)).slice(-2); }
function entries_() {
  const sh = sh_(), n = sh.getLastRow();
  if (n < 2) return [];
  return sh.getRange(2, 1, n - 1, COLS.length).getDisplayValues().filter(r => r[0]).map(r => { const o = {}; COLS.forEach((c, i) => o[c] = r[i]); return o; });
}
function genSlips_(ym) {
  const all = slips_(), cards = {}, have = {};
  all.forEach(s => { if (s.ym === 'card') cards[s.name] = s.rec; else have[s.name + '|' + s.ym] = 1; });
  const ents = entries_().filter(e => e.date.indexOf(ym) === 0 && e.status !== '취소' && e.status !== '결석');
  const pay = addMonth_(ym, 1).replace('-', '.') + '.10', rows = [], made = [];
  Object.keys(cards).forEach(name => {
    if (have[name + '|' + ym]) return;
    const card = cards[name], items = card.items.map(i => Object.assign({}, i, { c: i.fx || 0 }));
    ents.filter(e => e.counselor === name).forEach(e => {
      const memo = e.memo || '';
      let it = items.find(i => (i.kw || []).some(k => memo.indexOf(k) >= 0));
      if (!it) it = items.find(i => i.df);
      if (it) it.c++;
    });
    const total = items.reduce((s, i) => s + i.u * i.p / 100 * i.c, 0);
    if (!(total > 0)) return;
    const rec = { name, ym, payDate: pay, birth: card.birth || '', since: card.since || '', items };
    rows.push([name, ym, JSON.stringify(rec), new Date().toISOString()]);
    made.push(name);
  });
  if (rows.length) { const sh = paySh_(); sh.getRange(sh.getLastRow() + 1, 1, rows.length, 4).setNumberFormat('@').setValues(rows); }
  return made;
}
function copyMonth_(from) {
  const to = addMonth_(from, 1), ents = entries_(), key = e => [e.date, e.time, e.counselor, e.client].join('|');
  const have = {}; ents.filter(e => e.date.indexOf(to) === 0).forEach(e => have[key(e)] = 1);
  const p = to.split('-').map(Number), last = new Date(p[0], p[1], 0).getDate(), first = new Date(p[0], p[1] - 1, 1).getDay();
  const rows = []; let seq = 0;
  ents.filter(e => e.date.indexOf(from) === 0 && e.status !== '보강' && !/보강/.test(e.memo || '')).forEach(e => {
    const q = e.date.split('-').map(Number), wd = new Date(q[0], q[1] - 1, q[2]).getDay();
    const day = 1 + ((wd - first + 7) % 7) + Math.floor((q[2] - 1) / 7) * 7;
    if (day > last) return;
    const ne = { id: 'e' + Date.now().toString(36) + (seq++).toString(36) + Math.random().toString(36).slice(2, 5), date: to + '-' + ('0' + day).slice(-2), time: e.time, client: e.client, counselor: e.counselor, type: e.type, status: '', memo: /^\d+$/.test(e.memo || '') ? '' : (e.memo || '') };
    if (have[key(ne)]) return;
    have[key(ne)] = 1;
    rows.push(COLS.map(c => String(ne[c] == null ? '' : ne[c])));
  });
  if (rows.length) { const sh = sh_(); sh.getRange(sh.getLastRow() + 1, 1, rows.length, COLS.length).setNumberFormat('@').setValues(rows); }
  return rows.length;
}
function monthly_() {
  const props = PropertiesService.getScriptProperties(), cur = ymNow_();
  if (props.getProperty('lastRun') === cur) return { skipped: true };
  const r = { month: cur, slips: genSlips_(addMonth_(cur, -1)), copied: copyMonth_(cur) };
  props.setProperty('lastRun', cur);
  return r;
}

/* ---------- 일정 ---------- */
function doGet(e) {
  if (!gate_(e && e.parameter && e.parameter.k)) return out_({ ok: false, error: 'auth' });
  const sh = sh_(), n = sh.getLastRow();
  if (n < 2) return out_({ ok: true, entries: [] });
  const rows = sh.getRange(2, 1, n - 1, COLS.length).getDisplayValues();
  const entries = rows.filter(r => r[0]).map(r => { const o = {}; COLS.forEach((c, i) => o[c] = r[i]); return o; });
  return out_({ ok: true, entries });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const b = JSON.parse(e.postData.contents);
    if (!gate_(b.k)) return out_({ ok: false, error: 'auth' });
    const op = b.op;
    if (op === 'gate') return out_({ ok: true });
    if (op === 'monthly') return out_({ ok: true, r: monthly_() });

    /* --- 급여명세서 --- */
    if (op === 'ps_me') {
      const name = String(b.name || '').trim();
      if (!name || RESERVED.indexOf(name) >= 0) return out_({ ok: false, error: 'bad' });
      const r = check_(name, b.pin, 5, 900);
      if (r !== 'ok') return authFail_(r);
      const mine = slips_().filter(s => s.name === name && s.ym !== 'card').sort((a, c) => c.ym.localeCompare(a.ym)).map(s => s.rec);
      return out_({ ok: true, name, slips: mine });
    }
    if (op.indexOf('ps_') === 0) {
      const r = check_('ADMIN', b.pin, 5, 1800);
      if (r !== 'ok') return authFail_(r);
      const sh = paySh_();
      const find = (name, ym) => {
        const n = sh.getLastRow();
        if (n < 2) return -1;
        const v = sh.getRange(2, 1, n - 1, 2).getDisplayValues();
        for (let i = 0; i < v.length; i++) if (v[i][0] === name && v[i][1] === ym) return i + 2;
        return -1;
      };
      if (op === 'ps_adm') {
        const all = slips_();
        const cards = {}; all.filter(s => s.ym === 'card').forEach(s => cards[s.name] = s.rec);
        return out_({ ok: true, people: people_(), cards, slips: all.filter(s => s.ym !== 'card').map(s => s.rec) });
      }
      if (op === 'ps_save') {
        const recs = b.recs || [];
        recs.forEach(rec => {
          const name = String(rec.name || ''), ym = String(rec.ym || '');
          if (!name || !ym || people_().indexOf(name) < 0) throw new Error('대상자 오류: ' + name);
          const row = find(name, ym) > 0 ? find(name, ym) : sh.getLastRow() + 1;
          sh.getRange(row, 1, 1, 4).setNumberFormat('@').setValues([[name, ym, JSON.stringify(rec), new Date().toISOString()]]);
        });
        return out_({ ok: true });
      }
      if (op === 'ps_del') {
        const row = find(String(b.name), String(b.ym));
        if (row > 0) sh.deleteRow(row);
        return out_({ ok: true });
      }
      if (op === 'ps_setpin') {
        const name = String(b.name || '').trim();
        if (!name || name.length > 20 || !/^\d{4}$/.test(String(b.newpin))) return out_({ ok: false, error: '형식 오류' });
        PropertiesService.getScriptProperties().setProperty('h_' + name, hash_(name, String(b.newpin)));
        CacheService.getScriptCache().remove('f' + hash_('F', name).slice(0, 20));
        return out_({ ok: true, people: people_() });
      }
      return out_({ ok: false, error: 'unknown op' });
    }

    /* --- 일정 쓰기 --- */
    const sh = sh_();
    const ids = () => sh.getLastRow() < 2 ? [] : sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues().map(r => String(r[0]));
    if (op === 'add') {
      const r = sh.getLastRow() + 1;
      sh.getRange(r, 1, 1, COLS.length).setNumberFormat('@').setValues([COLS.map(c => String(b.e[c] == null ? '' : b.e[c]))]);
    } else if (op === 'upd') {
      const i = ids().indexOf(String(b.id));
      if (i >= 0) COLS.forEach((c, k) => { if (k > 0 && c in b.p) sh.getRange(i + 2, k + 1).setNumberFormat('@').setValue(String(b.p[c])); });
    } else if (op === 'del') {
      const i = ids().indexOf(String(b.id));
      if (i >= 0) sh.deleteRow(i + 2);
    }
    return out_({ ok: true });
  } catch (err) {
    return out_({ ok: false, error: String(err) });
  } finally { lock.releaseLock(); }
}
