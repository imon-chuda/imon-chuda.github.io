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
 * 地図ごとにシートを作成し、ピン1件を1行として書き込みます（同じピンは上書き）。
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
    if (d.action !== 'upsert') return out_({ ok: false, error: '不明な操作です。' });
    d.device = u.name;

    const props = PropertiesService.getDocumentProperties();
    const sh = sheetFor_(ss, props, d.mapId, d.mapName);
    const keys = ['_id'].concat(d.keys, ['_at', '_by']);
    const head = ['ピンID'].concat(d.header, ['送信日時', '送信者']);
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
    return out_({ ok: true, sheet: sh.getName(), written: (d.rows || []).length, deleted: del.length });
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
