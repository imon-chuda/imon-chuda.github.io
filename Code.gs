/**
 * 地図ピン記録 → Googleスプレッドシート連携（Google Apps Script）
 *
 * 設定手順
 *  1. 記録先のスプレッドシートを開き、「拡張機能 → Apps Script」を開く。
 *  2. このファイルの内容を貼り付け、下の TOKEN を任意の合言葉に変更して保存する。
 *  3. 「デプロイ → 新しいデプロイ」で種類「ウェブアプリ」を選び、次のとおり設定してデプロイする。
 *       次のユーザーとして実行：自分
 *       アクセスできるユーザー：全員
 *  4. 表示された「ウェブアプリのURL」と合言葉を、アプリの「メニュー → Googleスプレッドシート連携の設定」に入力する。
 *
 * 地図ごとにシートを作成し、ピン1件を1行として書き込みます（同じピンは上書き）。
 * A列（ピンID）は行の照合に使うため、非表示にしています。削除・変更しないでください。
 */
const TOKEN = 'ここを任意の合言葉に変更';

function doPost(e) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) return out_({ ok: false, error: 'スプレッドシートが混み合っています。時間をおいて再度送信してください。' });
  try {
    const d = JSON.parse(e.postData.contents);
    if (TOKEN === 'ここを任意の合言葉に変更') return out_({ ok: false, error: 'Apps Script の TOKEN が初期値のままです。' });
    if (d.token !== TOKEN) return out_({ ok: false, error: 'token' });
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    if (d.action === 'ping') return out_({ ok: true, name: ss.getName() });
    if (d.action !== 'upsert') return out_({ ok: false, error: '不明な操作です。' });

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
