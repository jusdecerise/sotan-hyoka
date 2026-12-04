/**
 * 総探の評価を見直す：提出受付（Google Apps Script）
 * スプレッドシートの「拡張機能 → Apps Script」に貼り付けて使う。
 * 手順は README.md を参照。
 */

// ===== 設定 =====
const DEADLINE = '2026-12-16T23:59:59+09:00'; // 締切（日本時間）。ここを書き換える
const SHEET_ALL = '提出ログ';       // すべての提出を1行ずつ追記
const SHEET_LATEST = '最新（締切内）'; // 学生ごとに、締切内の最後の提出だけを残す
const SHEET_LATE = '締切後の提出';     // 締切後も受け付ける。学生ごとに、締切後の最後の提出を残す
const SHEET_ID = '1aIwL-C9WXIORivflCG5-Wmp472VphZqtDut-BAFfLvQ'; // 記録先のスプレッドシート
const SID_RE = /^[0-9]{2}[A-Za-z][0-9]{7}[A-Za-z]$/;
// ================

const HEADERS = [
  '受付時刻', '受付番号', '締切後', '学籍番号', '学部', '氏名', '提出回数', '端末の送信時刻', '取り組み開始', 'ページ版',
  '見立て：場面', '見立て：記述',
  '確認問題（最終の正誤）', '確認問題（最初の答え）',
  '1-1 仕分け', '1-2 使うキーワード', '1-2 説明',
  '2-1 選んだ声', '2-2 声ごとの応答', '2-3 全体の改善案', '2-3 キーワード',
  'まとめ', '各パートの編集時刻', 'JSON', '学籍番号の確認'
];

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const receivedAt = new Date(); // 締切判定はこの時刻（サーバー受付時刻）で行う
    const d = JSON.parse(e.postData.contents);
    const s = d.student || {};
    const sid = String(s.id || '').trim();
    const sidCheck = SID_RE.test(sid) ? '' : '形式要確認'; // 形式が違っても受け付け、あとで確認する

    const late = receivedAt > new Date(DEADLINE);
    const id = 'R' + Utilities.formatDate(receivedAt, 'Asia/Tokyo', 'yyMMddHHmmss') + '-' + (sid.slice(-4) || 'XXXX');
    const row = toRow(d, receivedAt, id, late).concat([sidCheck]);

    const ss = SpreadsheetApp.openById(SHEET_ID);
    sheet(ss, SHEET_ALL).appendRow(row);
    upsert(sheet(ss, late ? SHEET_LATE : SHEET_LATEST), sid ? 4 : 6, sid || String(s.name || '').trim(), row);

    return out({ ok: true, receivedAt: receivedAt.toISOString(), id: id, late: late });
  } catch (err) {
    return out({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

// 動作確認用：ブラウザでウェブアプリURLを開くと表示される
function doGet() {
  return out({ ok: true, message: '受付中', deadline: DEADLINE });
}

function toRow(d, at, id, late) {
  const s = d.student || {}, f = d.first || {}, q = d.quiz || [], s1 = d.step1 || {}, s2 = d.step2 || {}, tl = d.timeline || {};
  const j = x => (x || []).join('、');
  return [
    at, id, late ? '締切後' : '', s.id, s.faculty, s.name, d.attempt || '', d.sentAt || '', tl.startedAt || '', d.version || '',
    f.item || '', f.text || '',
    q.map(x => x.card + ':' + (x.final == null ? '-' : x.correct ? '○' : '×')).join(' '),
    q.map(x => x.card + ':' + (x.first == null || x.first === '' ? '-' : Number(x.first) + 1)).join(' '),
    (s1.sort || []).map(x => `${x.item}［${x.direct || '-'}／${x.function || '-'}／${x.quality || '-'}］`).join('\n'),
    j(s1.cards), s1.explanation || '',
    (s2.voices || []).map(v => v.voice).join('、'),
    (s2.voices || []).map(v => `【${v.voice}】${v.response}（${j(v.keywords)}）`).join('\n'),
    s2.overall || '', j(s2.keywords),
    d.summary || '', JSON.stringify(tl.sections || {}), JSON.stringify(d)
  ];
}

function sheet(ss, name) {
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.appendRow(HEADERS);
    sh.setFrozenRows(1);
  } else if (sh.getLastColumn() < HEADERS.length) {
    sh.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]);
  }
  return sh;
}

// col 列（4=学籍番号、学籍番号が空なら 6=氏名）が key と同じ行を上書きする
function upsert(sh, col, key, row) {
  const n = sh.getLastRow();
  if (key && n > 1) {
    const ids = sh.getRange(2, col, n - 1, 1).getValues();
    for (let i = 0; i < ids.length; i++) {
      if (String(ids[i][0]).trim() === key) { sh.getRange(i + 2, 1, 1, row.length).setValues([row]); return; }
    }
  }
  sh.appendRow(row);
}

function out(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
