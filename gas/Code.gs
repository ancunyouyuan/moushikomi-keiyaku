/**
 * 申込・契約管理アプリ（Google Apps Script 版）
 * 「契約状況表（リーシングG）」の「申込・契約管理」タブと「完了」タブを直接読み書きする。
 *
 * 公開設定：ウェブアプリ / 次のユーザーとして実行＝ウェブアプリにアクセスしているユーザー /
 *           アクセスできるユーザー＝（会社ドメイン）内の全員
 * → 各メンバー自身の権限でシートを編集するので、変更履歴に本人の名前が残る。
 */

const SS_ID = '1x_xQLboz4qNpeLxX-euVX9UhwKsDz6BDPk9K2JOtQ0Y';
const MAIN_GID = 0;            // 申込・契約管理
const DONE_GID = 2143839489;   // 完了
const FIRST_ROW = 3;           // 1行目＝「今日の5日後は」、2行目＝見出し
const NCOL = 19;               // A〜S

// 列番号（1始まり）。「完了」タブは D/E/F の並びだけが違う。
const MAIN = { property: 1, room: 2, applicant: 3, spread: 4, desired: 5, moveOut: 6, antibac: 7, docType: 8, stage0: 9, moveIn: 17, deadline: 18, note: 19 };
const DONE = Object.assign({}, MAIN, { desired: 4, moveOut: 5, spread: 6 });

const STAGES = ['broker_info', 'guarantor', 'movein_tbd', 'calc', 'broker_check', 'contract_draft', 'ceo_check', 'broker_contract'];
const HAND_METHODS = ['受け取り', '郵送', 'お届け'];

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('申込・契約管理')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover');
}

/* ---------------- 公開API（画面から google.script.run で呼ぶ） ---------------- */

function apiList() {
  const ctx = ctx_();
  return list_(ctx);
}

function apiUpdate(id, patch) {
  return withLock_(ctx => {
    const loc = locate_(ctx, id);
    if (patch && patch.archived === true && !loc.archived) {
      move_(ctx, loc, true);
    } else if (patch && patch.archived === false && loc.archived) {
      move_(ctx, loc, false);
    } else {
      applyPatch_(ctx, loc.sheet, loc.map, loc.row, patch || {});
    }
  });
}

function apiCreate(data) {
  return withLock_(ctx => {
    const sh = ctx.main;
    const row = blankRow_(sh);
    const patch = Object.assign({ stage: STAGES[0], docType: '書面' }, data || {});
    applyPatch_(ctx, sh, MAIN, row, patch, true);
  });
}

function apiDelete(id) {
  return withLock_(ctx => {
    const loc = locate_(ctx, id);
    loc.sheet.deleteRow(loc.row);
  });
}

/* ---------------- 内部処理 ---------------- */

function ctx_() {
  const ss = SpreadsheetApp.openById(SS_ID);
  const byGid = gid => ss.getSheets().filter(s => s.getSheetId() === gid)[0];
  const main = byGid(MAIN_GID), done = byGid(DONE_GID);
  if (!main || !done) throw new Error('「申込・契約管理」または「完了」タブが見つかりません');
  return { ss: ss, main: main, done: done, tz: ss.getSpreadsheetTimeZone() };
}

function withLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ctx = ctx_();
    fn(ctx);
    SpreadsheetApp.flush();
    return list_(ctx);
  } finally {
    lock.releaseLock();
  }
}

function list_(ctx) {
  const cases = readSheet_(ctx, ctx.main, MAIN, false).concat(readSheet_(ctx, ctx.done, DONE, true));
  return { cases: cases, at: new Date().toISOString() };
}

function str_(v) {
  if (v === null || v === undefined) return '';
  if (v instanceof Date) return v.toISOString();
  return String(v).trim();
}

// 行の目印：物件名・部屋・申込者が同じ行が複数あれば、上から何番目かで区別する
function rowIds_(values, archived) {
  const seen = {};
  return values.map(r => {
    const a = str_(r[0]), b = str_(r[1]), c = str_(r[2]);
    if (!a && !c) return null;
    const fp = [a, b, c].join('|');
    seen[fp] = (seen[fp] || 0) + 1;
    return (archived ? 'd' : 'm') + seen[fp] + '|' + fp;
  });
}

function readValues_(sh) {
  const last = sh.getLastRow();
  if (last < FIRST_ROW) return [];
  return sh.getRange(FIRST_ROW, 1, last - FIRST_ROW + 1, NCOL).getValues();
}

function readSheet_(ctx, sh, map, archived) {
  const values = readValues_(sh);
  const ids = rowIds_(values, archived);
  const out = [];
  values.forEach((r, i) => {
    if (!ids[i]) return;
    const c = toCase_(r, map, ctx.tz);
    c.id = ids[i];
    c.archived = archived;
    c.order = FIRST_ROW + i;
    out.push(c);
  });
  return out;
}

function locate_(ctx, id) {
  const archived = String(id).charAt(0) === 'd';
  const sh = archived ? ctx.done : ctx.main;
  const ids = rowIds_(readValues_(sh), archived);
  const i = ids.indexOf(id);
  if (i < 0) throw new Error('STALE: この案件はシート上で変更・移動されています');
  return { sheet: sh, map: archived ? DONE : MAIN, row: FIRST_ROW + i, archived: archived };
}

function fmtDate_(v, tz) {
  if (v instanceof Date) return Utilities.formatDate(v, tz, 'yyyy-MM-dd');
  return str_(v);
}

function toDateCell_(s, tz) {
  s = String(s || '').trim();
  if (!s) return '';
  if (/^\d{4}-\d{2}-\d{2}$/.test(s)) return Utilities.parseDate(s, tz, 'yyyy-MM-dd');
  return s; // 「10/末」のような文字はそのまま
}

function toCase_(r, map, tz) {
  const g = k => r[map[k] - 1];
  const lines = str_(g('applicant')).split('\n').map(x => x.replace(/^[\s　]+|[\s　]+$/g, '')).filter(Boolean);
  let contact = lines.slice(1).join(' ');
  if (contact === '様') contact = '';
  let stage = STAGES[0];
  for (let j = 0; j < STAGES.length; j++) if (r[map.stage0 - 1 + j] === true) { stage = STAGES[j]; break; }
  const hand = parseNote_(str_(g('note')));
  return {
    property: str_(g('property')),
    room: str_(g('room')),
    agency: lines[0] || '',
    contact: contact,
    spreadOk: str_(g('spread')).toUpperCase() === 'OK',
    desiredDate: fmtDate_(g('desired'), tz),
    moveOutDate: fmtDate_(g('moveOut'), tz),
    antibac: str_(g('antibac')),
    docType: str_(g('docType')) === '電子' ? '電子' : '書面',
    stage: stage,
    moveInDate: fmtDate_(g('moveIn'), tz),
    deadline: fmtDate_(g('deadline'), tz),
    contractMethod: hand.contract.method, contractDone: hand.contract.done, contractExtra: hand.contract.extra,
    keyMethod: hand.key.method, keyDone: hand.key.done, keyExtra: hand.key.extra,
    note: hand.rest,
  };
}

// 備考欄の「契約書＝郵送　済み」「カギ＝受け取り　済み」を読み取る
function parseNote_(note) {
  const res = { contract: { method: '', done: false, extra: '' }, key: { method: '', done: false, extra: '' }, rest: '' };
  const rest = [];
  note.split('\n').forEach(line => {
    const t = line.trim();
    const kind = /^契約書[＝=]/.test(t) ? 'contract' : /^カギ[＝=]/.test(t) ? 'key' : null;
    if (!kind) { rest.push(line); return; }
    const h = res[kind];
    HAND_METHODS.forEach(m => { if (t.indexOf(m) >= 0) h.method = m; });
    h.done = /済/.test(t);
    h.extra = t.replace(/^(契約書|カギ)[＝=]/, '').replace(/受け取り|郵送|お届け|済み|済/g, '').replace(/^[\s　]+|[\s　]+$/g, '').replace(/[\s　]+/g, ' ');
  });
  res.rest = rest.join('\n').replace(/^\s+|\s+$/g, '');
  return res;
}

function buildNote_(c) {
  const line = (name, m, extra, done) => {
    if (!m && !done && !extra) return null;
    return name + '＝' + (m || '') + (extra ? extra : '') + (done ? '　済み' : '');
  };
  return [
    line('契約書', c.contractMethod, c.contractExtra, c.contractDone),
    line('カギ', c.keyMethod, c.keyExtra, c.keyDone),
    c.note || null,
  ].filter(Boolean).join('\n');
}

function applyPatch_(ctx, sh, map, row, patch, isNew) {
  const has = k => Object.prototype.hasOwnProperty.call(patch, k);
  const cur = toCase_(sh.getRange(row, 1, 1, NCOL).getValues()[0], map, ctx.tz);
  const cell = k => sh.getRange(row, map[k]);

  if (has('property')) cell('property').setValue(patch.property || '');
  if (has('room')) cell('room').setValue(patch.room || '');
  if (has('agency') || has('contact')) {
    const a = has('agency') ? patch.agency : cur.agency;
    const c = has('contact') ? patch.contact : cur.contact;
    cell('applicant').setValue([a, c].filter(Boolean).join('\n'));
  }
  if (has('spreadOk')) cell('spread').setValue(patch.spreadOk ? 'OK' : '');
  [['desiredDate', 'desired'], ['moveOutDate', 'moveOut'], ['moveInDate', 'moveIn'], ['deadline', 'deadline']].forEach(p => {
    if (!has(p[0])) return;
    const v = toDateCell_(patch[p[0]], ctx.tz);
    const r = cell(p[1]);
    r.setValue(v);
    if (v instanceof Date) r.setNumberFormat('M/d');
  });
  if (has('antibac')) cell('antibac').setValue(patch.antibac || '');
  if (has('docType')) cell('docType').setValue(patch.docType === '電子' ? '電子' : '書面');
  if (has('stage')) {
    const idx = Math.max(0, STAGES.indexOf(patch.stage));
    sh.getRange(row, map.stage0, 1, STAGES.length).setValues([STAGES.map((s, j) => j === idx)]);
  }
  const noteKeys = ['note', 'contractMethod', 'contractDone', 'keyMethod', 'keyDone'];
  if (noteKeys.some(has)) {
    const merged = Object.assign({}, cur);
    noteKeys.forEach(k => { if (has(k)) merged[k] = patch[k]; });
    cell('note').setValue(buildNote_(merged));
  }
}

// 「申込・契約管理」の空き行（物件名・部屋・申込者が空）を探す。なければ最後の案件の下に1行足す。
function blankRow_(sh) {
  const values = readValues_(sh);
  for (let i = 0; i < values.length; i++) {
    if (!str_(values[i][0]) && !str_(values[i][1]) && !str_(values[i][2])) return FIRST_ROW + i;
  }
  return insertAfterLast_(sh);
}

function lastContentRow_(sh) {
  const values = readValues_(sh);
  for (let i = values.length - 1; i >= 0; i--) {
    if (str_(values[i][0]) || str_(values[i][2])) return FIRST_ROW + i;
  }
  return FIRST_ROW - 1;
}

function insertAfterLast_(sh) {
  const last = Math.max(lastContentRow_(sh), FIRST_ROW);
  sh.insertRowAfter(last);
  const row = last + 1;
  sh.getRange(last, 1, 1, NCOL).copyTo(sh.getRange(row, 1, 1, NCOL), SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
  sh.getRange(last, 1, 1, NCOL).copyTo(sh.getRange(row, 1, 1, NCOL), SpreadsheetApp.CopyPasteType.PASTE_DATA_VALIDATION, false);
  sh.getRange(row, 1, 1, NCOL).clearContent();
  sh.getRange(row, MAIN.stage0, 1, STAGES.length).setValues([STAGES.map(() => false)]);
  return row;
}

// 「完了」へ移す（toDone=true）／「申込・契約管理」へ戻す（false）。書式・チェックボックスごと行を写し、D/E/F を並べ替える。
function move_(ctx, loc, toDone) {
  const from = loc.sheet, fromMap = loc.map;
  const to = toDone ? ctx.done : ctx.main, toMap = toDone ? DONE : MAIN;
  const src = from.getRange(loc.row, 1, 1, NCOL);
  const vals = src.getValues()[0];
  const last = Math.max(lastContentRow_(to), FIRST_ROW - 1);
  to.insertRowAfter(Math.max(last, FIRST_ROW - 1));
  const row = last + 1;
  const dst = to.getRange(row, 1, 1, NCOL);
  src.copyTo(dst);
  ['spread', 'desired', 'moveOut'].forEach(k => {
    const v = vals[fromMap[k] - 1];
    const r = to.getRange(row, toMap[k]);
    r.setValue(v);
    if (v instanceof Date) r.setNumberFormat('M/d');
  });
  from.deleteRow(loc.row);
}
