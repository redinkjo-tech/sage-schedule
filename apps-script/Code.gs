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
const CLS = '내담자';   // counselor | client | type | updated  (내담자별 급여 분류)
function tab_(name, head) {
  const ss = ss_();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold');
    sh.getRange(2, 1, sh.getMaxRows() - 1, head.length).setNumberFormat('@');
    sh.setFrozenRows(1);
  }
  return sh;
}
const clSh_ = () => tab_(CLS, ['counselor', 'client', 'type', 'updated']);
function rows_(sh, n) { const r = sh.getLastRow(); return r < 2 ? [] : sh.getRange(2, 1, r - 1, n).getDisplayValues(); }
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
/* ---------- 내담자 유형 (급여 분류) : 유형 이름 = 급여 항목 이름에서 '기본 - '/'추가 - ' 를 뺀 것 ---------- */
function label_(n) { return String(n).replace(/^(기본|추가)\s*-\s*/, '').trim(); }
const lab_ = i => String(i.ty || label_(i.n)).trim();   // 항목의 유형 이름 (ty 가 있으면 우선)
function clients_() { return rows_(clSh_(), 3).filter(r => r[0] && r[1]).map(r => ({ counselor: r[0], client: r[1], type: r[2] })); }
/* 상담 유형별 단가·지급비율 (모든 상담사 공통): [대분류, 유형, 단가, 비율%] */
const RATES = [
  ['일반', '아동일반', 60000, 55], ['일반', '성인일반', 80000, 55],
  ['바우처', '발달재활', 60000, 55], ['바우처', '아청심', 60000, 55], ['바우처', '교육청', 60000, 55], ['바우처', '방과후', 60000, 55], ['바우처', '성인심리', 80000, 55],
  ['정신건강', '정신건강1급', 80000, 65], ['정신건강', '정신건강2급', 70000, 65],
  ['언어', '언어일반', 55000, 55], ['언어', '언어발달재활', 55000, 55], ['언어', '언어아청심', 55000, 55], ['언어', '언어영유아', 55000, 55], ['언어', '언어검사', 55000, 55],
  ['검사', '종검', 400000, 52.5], ['검사', '지능', 200000, 50], ['검사', '굿네이버스종검', 300000, 70],
  ['기타', '2인그룹', 120000, 55], ['기타', '3인그룹', 180000, 55], ['기타', '4인그룹', 240000, 55], ['기타', '부부상담', 160000, 55], ['기타', '가족상담', 240000, 55]
];
function types_() {
  const cats = [], all = [];
  RATES.forEach(r => { let c = cats.find(x => x.cat === r[0]); if (!c) { c = { cat: r[0], types: [] }; cats.push(c); } c.types.push(r[1]); all.push(r[1]); });
  return { cats, all };
}
/* 내담자 유형을 바꾸면, 자동 생성된 명세서(auto)의 회기도 같이 옮긴다 (직접 고친 값은 그대로 두고 그 내담자 횟수만 이동) */
function applyTypeChange_(co, cl, oldTy, newTy) {
  const sh = paySh_(), n = sh.getLastRow();
  if (n < 2 || oldTy === newTy) return 0;
  const v = sh.getRange(2, 1, n - 1, 3).getDisplayValues();
  const ents = entries_().filter(e => e.counselor === co && e.client === cl && e.status !== '취소' && e.status !== '결석' && (e.type || '').slice(-1) !== '!');
  let changed = 0;
  v.forEach((r, i) => {
    if (r[0] !== co || r[1] === 'card') return;
    let rec; try { rec = JSON.parse(r[2]); } catch (e) { return; }
    if (!rec.auto || rec.conf) return;
    const items = rec.items || [];
    const cnt = ents.filter(e => e.date.indexOf(r[1]) === 0 && !items.some(it => (it.kw || []).some(k => (e.memo || '').indexOf(k) >= 0))).length;
    if (!cnt) return;
    const pick = ty => ty ? items.find(it => lab_(it) === ty) : items.find(it => it.df);
    const a = pick(oldTy), b = pick(newTy);
    if (!a || !b || a === b) return;
    a.c = Math.max(0, (+a.c || 0) - cnt); b.c = (+b.c || 0) + cnt;
    sh.getRange(i + 2, 3, 1, 2).setNumberFormat('@').setValues([[JSON.stringify(rec), new Date().toISOString()]]);
    changed++;
  });
  return changed;
}
/* 일정표 기준으로 자동 생성된 명세서의 회기를 다시 센다 (유형 분류가 있는 항목만, 직접 넣은 항목은 그대로) */
function recount_(rec) {
  const co = rec.name, cm = {};
  clients_().forEach(c => { if (c.counselor === co) cm[c.client] = c.type; });
  const items = rec.items || [], cnt = items.map(i => i.fx || 0), typed = {};
  Object.keys(cm).forEach(k => typed[cm[k]] = 1);
  entries_().filter(e => e.counselor === co && e.date.indexOf(rec.ym) === 0 && e.status !== '취소' && e.status !== '결석').forEach(e => {
    const memo = e.memo || '';
    let k = items.findIndex(i => (i.kw || []).some(w => memo.indexOf(w) >= 0));
    const ov = (e.type || '').slice(-1) === '!' ? e.type.slice(0, -1) : '', ct = ov || cm[e.client];
    if (ov) typed[ov] = 1;
    if (k < 0 && ct) k = items.findIndex(i => lab_(i) === ct);
    if (k < 0) k = items.findIndex(i => i.df);
    if (k >= 0) cnt[k]++;
  });
  let changed = false;
  items.forEach((i, k) => {
    if (i.fx || !(i.df || (i.kw && i.kw.length) || typed[lab_(i)])) return;
    if ((+i.c || 0) !== cnt[k]) { i.c = cnt[k]; changed = true; }
  });
  return changed;
}
const dayOfMonth_ = () => Number(Utilities.formatDate(new Date(), TZ, 'd'));
/* 본인 명세서 + 확인 기간(전달 명세서, 매월 1~4일). 확인 전이면 일정표 기준으로 다시 계산해서 보여준다 */
function mine_(name) {
  const prev = addMonth_(ymNow_(), -1), open = dayOfMonth_() <= 4, sh = paySh_(), n = sh.getLastRow(), out = [];
  if (n >= 2) sh.getRange(2, 1, n - 1, 3).getDisplayValues().forEach((r, i) => {
    if (r[0] !== name || r[1] === 'card') return;
    let rec; try { rec = JSON.parse(r[2]); } catch (e) { return; }
    if (open && r[1] === prev && rec.auto && !rec.conf && recount_(rec)) sh.getRange(i + 2, 3, 1, 2).setNumberFormat('@').setValues([[JSON.stringify(rec), new Date().toISOString()]]);
    out.push(rec);
  });
  out.sort((a, c) => c.ym.localeCompare(a.ym));
  return { slips: out, win: { ym: prev, open } };
}
function authFail_(res) { return out_({ ok: false, error: res === 'locked' ? 'locked' : 'bad' }); }

/* ---------- 매월 자동 작업 (앱에 처음 접속하는 순간 실행) ----------
 *  - 매월 1일 이후 첫 접속: 전달 급여명세서 생성 (상담 횟수 기준, 이미 있는 명세서는 건드리지 않음)
 *    분류 순서: 회차 메모 키워드 → 내담자 유형 → 기본 항목
 *  - 매월 25일 이후 첫 접속: 이번 달 일정표를 다음 달로 복사 (같은 주차·같은 요일,
 *    보강·숫자 메모 제외, 다음 달에 이미 등록된 일정은 그대로 두고 새 것만 추가)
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
  const all = slips_(), cards = {}, have = {}, cm = {};
  clients_().forEach(c => cm[c.counselor + '|' + c.client] = c.type);
  all.forEach(s => { if (s.ym === 'card') cards[s.name] = s.rec; else have[s.name + '|' + s.ym] = 1; });
  const ents = entries_().filter(e => e.date.indexOf(ym) === 0 && e.status !== '취소' && e.status !== '결석');
  const pay = addMonth_(ym, 1).replace('-', '.') + '.10', rows = [], made = [];
  Object.keys(cards).forEach(name => {
    if (have[name + '|' + ym]) return;
    const card = cards[name], items = card.items.map(i => Object.assign({}, i, { c: i.fx || 0 }));
    ents.filter(e => e.counselor === name).forEach(e => {
      const memo = e.memo || '';
      let it = items.find(i => (i.kw || []).some(k => memo.indexOf(k) >= 0));
      if (!it && cm[name + '|' + e.client]) it = items.find(i => lab_(i) === cm[name + '|' + e.client]);
      if (!it) it = items.find(i => i.df);
      if (it) it.c++;
    });
    const total = items.reduce((s, i) => s + i.u * i.p / 100 * i.c, 0);
    if (!(total > 0)) return;
    const rec = { name, ym, auto: 1, payDate: pay, birth: card.birth || '', since: card.since || '', items };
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
    const ne = { id: 'e' + Date.now().toString(36) + (seq++).toString(36) + Math.random().toString(36).slice(2, 5), date: to + '-' + ('0' + day).slice(-2), time: e.time, client: e.client, counselor: e.counselor, type: (e.type || '').replace(/!$/, ''), status: '', memo: /^\d+$/.test(e.memo || '') ? '' : (e.memo || '') };
    if (have[key(ne)]) return;
    have[key(ne)] = 1;
    rows.push(COLS.map(c => String(ne[c] == null ? '' : ne[c])));
  });
  if (rows.length) { const sh = sh_(); sh.getRange(sh.getLastRow() + 1, 1, rows.length, COLS.length).setNumberFormat('@').setValues(rows); }
  return rows.length;
}
/* 매월 5일 이후 첫 접속: 전달 자동 명세서를 일정표 기준으로 일괄 다시 계산 (확인 여부와 상관없이, 4일까지 수정한 일정이 모두 반영됨) */
function finalize_(ym) {
  genSlips_(ym);   // 4일 사이에 새로 생긴 상담이 있어 아직 명세서가 없는 사람도 만든다
  const sh = paySh_(), n = sh.getLastRow(), done = [], chg = [];
  if (n < 2) return { done, chg };
  sh.getRange(2, 1, n - 1, 3).getDisplayValues().forEach((r, i) => {
    if (r[1] !== ym || r[1] === 'card') return;
    let rec; try { rec = JSON.parse(r[2]); } catch (e) { return; }
    if (!rec.auto) return;
    const changed = recount_(rec);
    rec.fin = new Date().toISOString(); if (changed) rec.chg = 1;
    sh.getRange(i + 2, 3, 1, 2).setNumberFormat('@').setValues([[JSON.stringify(rec), new Date().toISOString()]]);
    done.push(r[0]); if (changed) chg.push(r[0]);
  });
  return { done, chg };
}
function monthly_() {
  const props = PropertiesService.getScriptProperties(), cur = ymNow_();
  const r = { month: cur };
  if (props.getProperty('lastRun') !== cur) { r.slips = genSlips_(addMonth_(cur, -1)); props.setProperty('lastRun', cur); }
  const day = Number(Utilities.formatDate(new Date(), TZ, 'd'));
  if (day >= 5 && props.getProperty('lastFinal') !== cur) { r.final = finalize_(addMonth_(cur, -1)); props.setProperty('lastFinal', cur); }
  const lc = props.getProperty('lastCopy') || '2026-11';
  if (day >= 25 && lc !== cur) { r.copied = copyMonth_(cur); props.setProperty('lastCopy', cur); }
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

    /* --- 내담자 유형 (접속 비밀번호만 있으면 사용) --- */
    if (op === 'cl_list') { const t = types_(); return out_({ ok: true, clients: clients_(), cats: t.cats, all: t.all }); }
    if (op === 'cl_set') {
      const t = types_(), sh = clSh_(), v = rows_(sh, 3), list = b.items || [b], adj = [];
      for (const it of list) {
        const co = String(it.counselor || '').trim(), cl = String(it.client || '').trim(), ty = String(it.type || '').trim();
        if (!co || !cl || cl.length > 40 || (ty && t.all.indexOf(ty) < 0)) return out_({ ok: false, error: '형식 오류' });
        let row = -1;
        for (let i = 0; i < v.length; i++) if (v[i][0] === co && v[i][1] === cl) { row = i + 2; break; }
        const old = row > 0 ? v[row - 2][2] : '';
        if (old === ty) continue;
        adj.push([co, cl, old, ty]);
        if (!ty) { if (row > 0) { sh.deleteRow(row); v.splice(row - 2, 1); } continue; }
        if (row < 0) { row = sh.getLastRow() + 1; v.push([co, cl, ty]); } else v[row - 2][2] = ty;
        sh.getRange(row, 1, 1, 4).setNumberFormat('@').setValues([[co, cl, ty, new Date().toISOString()]]);
      }
      let n = 0; adj.forEach(a => { n += applyTypeChange_(a[0], a[1], a[2], a[3]); });
      return out_({ ok: true, adj: n });
    }

    /* --- 급여명세서 --- */
    if (op === 'me_conf') {
      const name = String(b.name || '').trim();
      if (!name || RESERVED.indexOf(name) >= 0) return out_({ ok: false, error: 'bad' });
      const r = check_(name, b.pin, 5, 900);
      if (r !== 'ok') return authFail_(r);
      if (dayOfMonth_() > 4) return out_({ ok: false, error: '확인 기간(매월 1~4일)이 지났어요' });
      const prev = addMonth_(ymNow_(), -1), sh = paySh_(), v = rows_(sh, 2);
      for (let i = 0; i < v.length; i++) if (v[i][0] === name && v[i][1] === prev) {
        const rec = JSON.parse(sh.getRange(i + 2, 3).getDisplayValue());
        rec.conf = new Date().toISOString();
        sh.getRange(i + 2, 3, 1, 2).setNumberFormat('@').setValues([[JSON.stringify(rec), new Date().toISOString()]]);
        break;
      }
      return out_(Object.assign({ ok: true, name }, mine_(name)));
    }
    if (op === 'ps_me') {
      const name = String(b.name || '').trim();
      if (!name || RESERVED.indexOf(name) >= 0) return out_({ ok: false, error: 'bad' });
      const r = check_(name, b.pin, 5, 900);
      if (r !== 'ok') return authFail_(r);
      return out_(Object.assign({ ok: true, name }, mine_(name)));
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
