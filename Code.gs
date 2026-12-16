/**
 * 地図ピン記録 → Googleスプレッドシート連携・ログイン（Google Apps Script）
 *
 * 設定手順
 *  1. 記録先のスプレッドシートを開き、「拡張機能 → Apps Script」を開く。
 *  2. このファイルの内容を貼り付けて保存する。
 *  3. スプレッドシートを再読み込みし、メニュー「地図ピン記録 → アカウントシートを作成」を実行する。
 *  4. 「アカウント」シートに、ログインID・氏名・パスワード（初期値）を入力し、「有効」にチェックを入れる。
 *  5. メニュー「地図ピン記録 → パスワードを暗号化」を実行する（パスワードが読めない形に置き換わる）。
 *  6. 「デプロイ → 新しいデプロイ」で種類「ウェブアプリ」を選び、次のとおり設定してデプロイする。
 *       次のユーザーとして実行：自分
 *       アクセスできるユーザー：全員
 *  7. 表示された「ウェブアプリのURL」を、アプリの index.html の CONFIG.apiUrl に貼り付けて公開する。
 *
 * 地図とピンは全端末で共有します。地図画像はこのスクリプトの所有者のGoogleドライブ（フォルダ「地図ピン記録_地図画像」）に、
 * 地図とピンのデータは非表示シート「_maps」「_pins」に保存します。これらは編集しないでください。
 * 閲覧用に、地図ごとにシートを作成し、ピン1件を1行として書き込みます（同じピンは上書き）。
 * A列（ピンID）は行の照合に使うため非表示にしています。削除・変更しないでください。
 */
const SESSION_DAYS = 30;   // ログインの有効日数（この期間はオフラインでも利用可）
const ALLOW_MULTI_LOGIN = true; // true：同じIDで複数端末から同時にログイン可／false：新しくログインすると、ほかの端末は次の通信時にログアウト
const MAX_FAIL = 5;        // この回数続けて失敗すると一時ロック
const LOCK_MIN = 15;       // ロック時間（分）
const ACC = 'アカウント';

function onOpen() {
  SpreadsheetApp.getUi().createMenu('地図ピン記録')
    .addItem('アカウントシートを作成', 'setupAccounts')
    .addItem('パスワードを暗号化', 'hashAll')
    .addItem('全員を強制ログアウト', 'clearSessions')
    .addToUi();
}

function setupAccounts() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(ACC);
  if (!sh) {
    sh = ss.insertSheet(ACC, 0);
    sh.getRange(1, 1, 1, 5).setValues([['ログインID', '氏名', 'パスワード', '有効', '最終ログイン']]).setFontWeight('bold').setBackground('#f1f3f4');
    sh.setFrozenRows(1);
    sh.getRange(2, 4, 200, 1).insertCheckboxes();
    sh.getRange(2, 1, 200, 3).setNumberFormat('@');
    sh.setColumnWidths(1, 5, 160);
  }
  ss.setActiveSheet(sh);
  SpreadsheetApp.getUi().alert('「アカウント」シートに、ログインID・氏名・パスワードを入力し、「有効」にチェックを入れてください。入力後に「パスワードを暗号化」を実行してください。');
}

function hashAll() {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(ACC);
  if (!sh || sh.getLastRow() < 2) return;
  const r = sh.getRange(2, 3, sh.getLastRow() - 1, 1), v = r.getValues();
  let n = 0;
  v.forEach(x => { const p = String(x[0]); if (p && !isHash_(p)) { x[0] = makeHash_(p); n++; } });
  r.setValues(v);
  SpreadsheetApp.getUi().alert(n + '件のパスワードを暗号化しました。');
}

function clearSessions() {
  const p = PropertiesService.getScriptProperties();
  Object.keys(p.getProperties()).filter(k => k.indexOf('S_') === 0).forEach(k => p.deleteProperty(k));
  SpreadsheetApp.getUi().alert('全員をログアウトしました。');
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) return out_({ ok: false, error: 'スプレッドシートが混み合っています。時間をおいて再度送信してください。' });
  try {
    const d = JSON.parse(e.postData.contents);
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    if (d.action === 'login') return out_(login_(ss, d));
    const u = auth_(ss, d.session);
    if (!u) return out_({ ok: false, error: 'session' });
    if (d.action === 'me') return out_({ ok: true, id: u.id, name: u.name, sheet: ss.getName() });
    if (d.action === 'logout') { PropertiesService.getScriptProperties().deleteProperty('S_' + d.session); return out_({ ok: true }); }
    if (d.action === 'changePw') return out_(changePw_(ss, u, d));
    if (d.action === 'pull') return out_(pull_(ss, d));
    if (d.action === 'putMap') return out_(putMap_(ss, d));
    if (d.action === 'delMap') return out_(delMap_(ss, d));
    if (d.action === 'getMapImage') return out_(getMapImage_(ss, d));
    if (d.action !== 'upsert') return out_({ ok: false, error: '不明な操作です。' });
    d.device = u.name;
    const pinRes = savePins_(ss, d); // 共有データ（_pins）への保存・No の重複解消

    const props = PropertiesService.getDocumentProperties();
    const sh = sheetFor_(ss, props, d.mapId, d.mapName);
    const keys = ['_id'].concat(d.keys, ['_at', '_by']);
    const head = ['ピンID'].concat(d.header, ['最終送信日時', '最終送信者']);
    const W = keys.length;
    const kKey = 'keys_' + sh.getSheetId();

    // 列構成が変わったとき（項目の追加・削除・並べ替え）は、既存の行を列キーで並べ直す
    const old = JSON.parse(props.getProperty(kKey) || 'null');
    if (old && old.join('\n') !== keys.join('\n') && sh.getLastRow() > 1) {
      const n = sh.getLastRow() - 1;
      const data = sh.getRange(2, 1, n, old.length).getValues();
      const idx = keys.map(k => old.indexOf(k));
      sh.getRange(2, 1, n, Math.max(old.length, sh.getLastColumn())).clearContent();
      sh.getRange(2, 1, n, W).setValues(data.map(r => idx.map(i => (i < 0 ? '' : r[i]))));
    }
    props.setProperty(kKey, JSON.stringify(keys));

    // 見出し
    sh.getRange(1, 1, 1, Math.max(W, sh.getLastColumn())).clearContent();
    sh.getRange(1, 1, 1, W).setValues([head]).setFontWeight('bold').setBackground('#f1f3f4');
    sh.setFrozenRows(1);
    // 文字の項目は書式を「書式なしテキスト」にする（先頭の0などが消えないように）
    const rowsMax = Math.max(sh.getMaxRows() - 1, 1);
    sh.getRange(2, 1, rowsMax, 1).setNumberFormat('@');
    (d.textCols || []).forEach(c => sh.getRange(2, c + 2, rowsMax, 1).setNumberFormat('@'));

    // 追加・上書き
    const now = new Date();
    const toRow = r => {
      const a = [String(r.id)].concat(r.values, [now, d.device || '']);
      while (a.length < W) a.push('');
      return a.slice(0, W);
    };
    const last = sh.getLastRow();
    const pos = {};
    if (last > 1) sh.getRange(2, 1, last - 1, 1).getValues().forEach((v, i) => { pos[String(v[0])] = i + 2; });
    const add = [];
    (d.rows || []).forEach(r => {
      const row = toRow(r);
      if (pos[r.id]) sh.getRange(pos[r.id], 1, 1, W).setValues([row]);
      else add.push(row);
    });
    if (add.length) sh.getRange(sh.getLastRow() + 1, 1, add.length, W).setValues(add);

    // 削除（下の行から）
    const del = (d.deletes || []).map(id => pos[id]).filter(Boolean).sort((a, b) => b - a);
    del.forEach(r => sh.deleteRow(r));

    if (!sh.isColumnHiddenByUser(1)) sh.hideColumns(1);
    return out_({ ok: true, sheet: sh.getName(), written: (d.rows || []).length, deleted: del.length, renum: pinRes.renum, skipped: pinRes.skipped, current: pinRes.current });
  } catch (err) {
    return out_({ ok: false, error: String((err && err.message) || err) });
  } finally {
    lock.releaseLock();
  }
}

/* ---------- アカウント ---------- */
function accounts_(ss) {
  const sh = ss.getSheetByName(ACC);
  if (!sh || sh.getLastRow() < 2) return { sh: sh, list: [] };
  const v = sh.getRange(2, 1, sh.getLastRow() - 1, 4).getValues();
  return { sh: sh, list: v.map((r, i) => ({ row: i + 2, id: String(r[0]).trim(), name: String(r[1]).trim(), pw: String(r[2]), on: r[3] === true })).filter(a => a.id) };
}
function login_(ss, d) {
  const id = String(d.id || '').trim(), cache = CacheService.getScriptCache(), fk = 'F_' + id.toLowerCase();
  const fails = Number(cache.get(fk) || 0);
  if (fails >= MAX_FAIL) return { ok: false, error: 'ログインに続けて失敗したため、一時的にロックしています。' + LOCK_MIN + '分後に再度ログインしてください。' };
  const a = accounts_(ss).list.filter(x => x.id.toLowerCase() === id.toLowerCase())[0];
  const okPw = a && a.pw && (isHash_(a.pw) ? checkHash_(String(d.pw || ''), a.pw) : a.pw === String(d.pw || ''));
  if (!a || !okPw) {
    cache.put(fk, String(fails + 1), LOCK_MIN * 60);
    return { ok: false, error: 'ログインIDまたはパスワードが正しくありません。' };
  }
  if (!a.on) return { ok: false, error: 'このアカウントは無効に設定されています。管理者に確認してください。' };
  cache.remove(fk);
  const sh = ss.getSheetByName(ACC);
  if (!isHash_(a.pw)) sh.getRange(a.row, 3).setValue(makeHash_(String(d.pw))); // 平文のままなら暗号化
  sh.getRange(a.row, 5).setValue(new Date());
  const props = PropertiesService.getScriptProperties(), now = Date.now();
  Object.entries(props.getProperties()).forEach(([k, v]) => { if (k.indexOf('S_') === 0) { try { if (JSON.parse(v).exp < now) props.deleteProperty(k); } catch (e) { props.deleteProperty(k); } } });
  if (!ALLOW_MULTI_LOGIN) Object.entries(props.getProperties()).forEach(([k, v]) => { if (k.indexOf('S_') === 0) { try { if (JSON.parse(v).id === a.id) props.deleteProperty(k); } catch (e) {} } });
  const token = Utilities.getUuid() + Utilities.getUuid().replace(/-/g, '');
  const exp = now + SESSION_DAYS * 864e5;
  props.setProperty('S_' + token, JSON.stringify({ id: a.id, exp: exp }));
  return { ok: true, session: token, id: a.id, name: a.name || a.id, exp: exp };
}
function auth_(ss, token) {
  if (!token) return null;
  const props = PropertiesService.getScriptProperties();
  const raw = props.getProperty('S_' + token);
  if (!raw) return null;
  const s = JSON.parse(raw);
  if (s.exp < Date.now()) { props.deleteProperty('S_' + token); return null; }
  const a = accounts_(ss).list.filter(x => x.id === s.id)[0];
  if (!a || !a.on) { props.deleteProperty('S_' + token); return null; } // 無効化・削除されたアカウントは即時に利用不可
  return { id: a.id, name: a.name || a.id, row: a.row, pw: a.pw };
}
function changePw_(ss, u, d) {
  const okOld = isHash_(u.pw) ? checkHash_(String(d.old || ''), u.pw) : u.pw === String(d.old || '');
  if (!okOld) return { ok: false, error: '現在のパスワードが正しくありません。' };
  if (String(d.pw || '').length < 8) return { ok: false, error: '新しいパスワードは8文字以上で入力してください。' };
  ss.getSheetByName(ACC).getRange(u.row, 3).setValue(makeHash_(String(d.pw)));
  return { ok: true };
}
function isHash_(s) { return /^h1\$[0-9a-f]{32}\$[0-9a-f]{64}$/.test(s); }
function digest_(salt, pw) {
  let h = salt + ':' + pw;
  for (let i = 0; i < 200; i++) h = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, h + salt, Utilities.Charset.UTF_8).map(b => ('0' + (b & 255).toString(16)).slice(-2)).join('');
  return h;
}
function makeHash_(pw) { const salt = Utilities.getUuid().replace(/-/g, ''); return 'h1$' + salt + '$' + digest_(salt, pw); }
function checkHash_(pw, stored) { const p = stored.split('$'); return digest_(p[1], pw) === p[2]; }

/* ---------- 共有データ ---------- */
const MAPS = '_maps', PINS = '_pins';
const MAP_HEAD = ['id', 'imgRev', 'mt', 'deleted', 'fileId', 'ts', 'meta'];
const PIN_HEAD = ['id', 'mapId', 'no', 'mt', 'deleted', 'ts', 'data'];
function dataSheet_(ss, name, head) {
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, sh.getMaxRows(), head.length).setNumberFormat('@');
    sh.getRange(1, 1, 1, head.length).setValues([head]);
    sh.setFrozenRows(1);
    sh.hideSheet();
  }
  return sh;
}
function rows_(sh, w) { const n = sh.getLastRow() - 1; return n > 0 ? sh.getRange(2, 1, n, w).getValues().map(r => r.map(String)) : []; }
function nextTs_() {
  const p = PropertiesService.getScriptProperties();
  let t = Date.now(); const last = Number(p.getProperty('lastTs') || 0);
  if (t <= last) t = last + 1;
  p.setProperty('lastTs', String(t));
  return t;
}
function folder_() {
  const p = PropertiesService.getScriptProperties(), id = p.getProperty('folderId');
  if (id) { try { const f = DriveApp.getFolderById(id); if (!f.isTrashed()) return f; } catch (e) {} }
  const f = DriveApp.createFolder('地図ピン記録_地図画像');
  p.setProperty('folderId', f.getId());
  return f;
}
function pull_(ss, d) {
  const since = Number(d.since || 0);
  const maps = rows_(dataSheet_(ss, MAPS, MAP_HEAD), 7).filter(r => Number(r[5]) > since)
    .map(r => ({ id: r[0], imgRev: Number(r[1]), deleted: r[3] === '1', meta: r[3] === '1' ? null : JSON.parse(r[6]) }));
  const pins = rows_(dataSheet_(ss, PINS, PIN_HEAD), 7).filter(r => Number(r[5]) > since)
    .map(r => ({ id: r[0], mapId: r[1], deleted: r[4] === '1', data: r[4] === '1' ? null : JSON.parse(r[6]) }));
  return { ok: true, ts: Number(PropertiesService.getScriptProperties().getProperty('lastTs') || 0), maps: maps, pins: pins };
}
function putMap_(ss, d) {
  const sh = dataSheet_(ss, MAPS, MAP_HEAD), rows = rows_(sh, 7);
  const i = rows.findIndex(r => r[0] === d.meta.id);
  if (i >= 0 && rows[i][3] === '1') return { ok: true, stale: true };          // ほかの端末で削除済み
  if (i >= 0 && Number(rows[i][2]) > Number(d.mt)) return { ok: true, stale: true }; // サーバー側が新しい
  let fileId = i >= 0 ? rows[i][4] : '', imgRev = i >= 0 ? Number(rows[i][1]) : 0;
  if (d.image) {
    const ext = /png/.test(d.image.mime) ? '.png' : '.jpg';
    const f = folder_().createFile(Utilities.newBlob(Utilities.base64Decode(d.image.data), d.image.mime, d.meta.name + '_' + d.meta.id + '_r' + d.meta.rev + ext));
    if (fileId) { try { DriveApp.getFileById(fileId).setTrashed(true); } catch (e) {} }
    fileId = f.getId(); imgRev = Number(d.meta.rev);
  }
  if (!fileId) return { ok: false, error: '地図画像がサーバーにありません。' };
  const row = [d.meta.id, String(imgRev), String(d.mt), '0', fileId, String(nextTs_()), JSON.stringify(d.meta)];
  if (i >= 0) sh.getRange(i + 2, 1, 1, 7).setValues([row]); else sh.getRange(sh.getLastRow() + 1, 1, 1, 7).setValues([row]);
  return { ok: true, imgRev: imgRev };
}
function delMap_(ss, d) {
  const ms = dataSheet_(ss, MAPS, MAP_HEAD), mr = rows_(ms, 7), ts = String(nextTs_());
  const i = mr.findIndex(r => r[0] === d.id);
  if (i >= 0) {
    ms.getRange(i + 2, 3, 1, 4).setValues([[String(Date.now()), '1', mr[i][4], ts]]);
    if (mr[i][4]) { try { DriveApp.getFileById(mr[i][4]).setTrashed(true); } catch (e) {} }
  }
  const ps = dataSheet_(ss, PINS, PIN_HEAD), pr = rows_(ps, 7);
  pr.forEach((r, j) => { if (r[1] === d.id && r[4] !== '1') ps.getRange(j + 2, 4, 1, 3).setValues([[String(Date.now()), '1', ts]]); });
  return { ok: true };
}
function getMapImage_(ss, d) {
  const r = rows_(dataSheet_(ss, MAPS, MAP_HEAD), 7).filter(x => x[0] === d.id && x[3] !== '1')[0];
  if (!r || !r[4]) return { ok: false, error: '地図画像が見つかりません。' };
  const b = DriveApp.getFileById(r[4]).getBlob();
  return { ok: true, mime: b.getContentType(), data: Utilities.base64Encode(b.getBytes()), imgRev: Number(r[1]) };
}
function savePins_(ss, d) {
  const ps = dataSheet_(ss, PINS, PIN_HEAD), rows = rows_(ps, 7);
  const idx = {}; rows.forEach((r, i) => { idx[r[0]] = i; });
  const used = {}; let max = 0;
  rows.forEach(r => { if (r[1] === d.mapId && r[4] !== '1') { used[r[2]] = r[0]; max = Math.max(max, Number(r[2]) || 0); } });
  const renum = {}, skipped = [], add = [];
  const recs = d.recs || [], dels = d.deletes || [];
  if (recs.length || dels.length) {
    const ts = String(nextTs_());
    recs.forEach(rc => {
      const i = idx[rc.id];
      if (i != null && (rows[i][4] === '1' || Number(rows[i][3]) > Number(rc.mt))) { skipped.push(rc.id); return; } // 削除済み・サーバー側が新しい
      let no = String(rc.data.no);
      if (used[no] && used[no] !== rc.id) { no = String(++max); renum[rc.id] = Number(no); rc.data.no = Number(no); } // No の重複
      used[no] = rc.id; max = Math.max(max, Number(no));
      const row = [rc.id, d.mapId, no, String(rc.mt), '0', ts, JSON.stringify(rc.data)];
      if (i != null) { rows[i] = row; ps.getRange(i + 2, 1, 1, 7).setValues([row]); } else { add.push(row); idx[rc.id] = -1; }
    });
    dels.forEach(id => {
      const i = idx[id];
      if (i != null && i >= 0) { rows[i][4] = '1'; ps.getRange(i + 2, 4, 1, 3).setValues([[String(Date.now()), '1', ts]]); }
      else if (i == null) add.push([id, d.mapId, '', String(Date.now()), '1', ts, '{}']);
    });
    if (add.length) ps.getRange(ps.getLastRow() + 1, 1, add.length, 7).setValues(add);
  }
  // 閲覧用シート：削除済み・古い内容の行は書き込まない、No の変更を反映する
  const dead = {}; rows.forEach(r => { if (r[4] === '1') dead[r[0]] = 1; }); skipped.forEach(id => { dead[id] = 1; });
  d.rows = (d.rows || []).filter(r => !dead[r.id]);
  d.rows.forEach(r => { if (renum[r.id]) r.values[0] = renum[r.id]; });
  const current = skipped.map(id => { const r = rows[idx[id]]; return { id: id, mapId: r[1], deleted: r[4] === '1', data: r[4] === '1' ? null : JSON.parse(r[6]) }; });
  return { renum: renum, skipped: skipped, current: current };
}

function doGet() {
  return out_({ ok: true, message: '地図ピン記録の送信先です。アプリから送信してください。' });
}

function sheetFor_(ss, props, mapId, mapName) {
  const key = 'map_' + mapId;
  const sid = props.getProperty(key);
  let sh = sid ? ss.getSheets().filter(s => String(s.getSheetId()) === sid)[0] : null;
  const name = String(mapName || '地図').replace(/[\[\]*?\/\\:]/g, '_').slice(0, 90) || '地図';
  if (!sh) {
    let n = name, i = 2;
    while (ss.getSheetByName(n)) n = name + '_' + i++;
    sh = ss.insertSheet(n);
    props.setProperty(key, String(sh.getSheetId()));
  } else if (sh.getName() !== name && !ss.getSheetByName(name)) {
    sh.setName(name);
  }
  return sh;
}

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
