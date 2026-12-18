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

// action なし：動作確認用。action=answers：みんなの回答（匿名）。action=mine：本人の回答（学籍番号＋氏名が一致したときだけ）
function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.action === 'answers') return out({ ok: true, answers: anonymousAnswers() });
  if (p.action === 'mine') return out(myAnswer(p.sid, p.name));
  return out({ ok: true, message: '受付中', deadline: DEADLINE });
}

const TEST_RE = /テスト|ﾃｽﾄ|test|ｔｅｓｔ|試し|ダミー/i;
const norm = x => String(x || '').replace(/[\s　]/g, '').normalize('NFKC').toUpperCase();

// 学生ごとに最新の1件（締切内を優先、なければ締切後）を、Step2の構造で返す
function latestRecords() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  const map = {};
  [SHEET_LATE, SHEET_LATEST].forEach(name => { // 締切内で上書きして優先する
    const sh = ss.getSheetByName(name);
    if (!sh || sh.getLastRow() < 2) return;
    sh.getRange(2, 1, sh.getLastRow() - 1, HEADERS.length).getValues().forEach(r => {
      const sid = String(r[3] || '').trim(), nm = String(r[5] || '').trim();
      if (TEST_RE.test(sid) || TEST_RE.test(nm)) return;
      let d = {};
      try { d = JSON.parse(r[23] || '{}'); } catch (err) { return; }
      map[norm(sid) || norm(nm)] = { sid: sid, name: nm, d: d };
    });
  });
  return Object.keys(map).map(k => map[k]);
}

function step2(d) {
  const s2 = d.step2 || {};
  return {
    voices: (s2.voices || []).filter(v => v && v.voice).map(v => ({ voice: v.voice, response: String(v.response || ''), keywords: v.keywords || [] })),
    overall: String(s2.overall || ''),
    keywords: s2.keywords || []
  };
}

// 氏名・学籍番号・学部・時刻は返さない。順番もシャッフルする
function anonymousAnswers() {
  const list = latestRecords().map(x => step2(x.d)).filter(a => a.voices.length || a.overall.trim());
  for (let i = list.length - 1; i > 0; i--) { const j = Math.floor(Math.random() * (i + 1)); const t = list[i]; list[i] = list[j]; list[j] = t; }
  return list.map((a, i) => Object.assign({ no: i + 1 }, a));
}

function myAnswer(sid, name) {
  const s = norm(sid), n = norm(name);
  if (!s || !n) return { ok: false, error: '学籍番号と氏名を入れてください。' };
  const hit = latestRecords().filter(x => norm(x.sid) === s && norm(x.name) === n)[0];
  if (!hit) return { ok: false, error: '見つかりませんでした。提出したときと同じ学籍番号・氏名か確かめてください。' };
  return { ok: true, answer: step2(hit.d) };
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
