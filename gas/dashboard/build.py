import json,sys
src=open(sys.argv[1],encoding='utf-8').read()
gs='''/**
 * 総探の評価を見直そう：先生用 提出ダッシュボード（Google Apps Script）
 * 提出受付のスクリプトとは別のプロジェクトにして、
 * 「ウェブアプリ／次のユーザーとして実行：自分／アクセスできるユーザー：自分のみ」でデプロイする。
 * 学生の回答はスプレッドシートから読むだけで、書き換えない。
 * 下の HTML は dashboard.html から自動生成（直すときは dashboard.html を直して build する）。
 */
const SHEET_ID = '1aIwL-C9WXIORivflCG5-Wmp472VphZqtDut-BAFfLvQ';
const SHEET_LOG = '提出ログ';
const DEADLINE = '2026-12-16T23:59:59+09:00';

function doGet() {
  return HtmlService.createHtmlOutput(HTML)
    .setTitle('総探の評価｜提出ダッシュボード')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

// 提出ログを全部返す（ブラウザ側で学生ごとにまとめる）
function getData() {
  const sh = SpreadsheetApp.openById(SHEET_ID).getSheetByName(SHEET_LOG);
  const v = sh ? sh.getDataRange().getValues() : [[]];
  const h = v.shift().map(String);
  const c = n => h.indexOf(n);
  const iso = x => x instanceof Date ? x.toISOString() : String(x || '');
  const rows = v.filter(r => r.join('') !== '').map(r => ({
    at: iso(r[c('受付時刻')]), late: String(r[c('締切後')]) !== '',
    sid: String(r[c('学籍番号')]), fac: String(r[c('学部')]), name: String(r[c('氏名')]),
    json: String(r[c('JSON')] || '')
  }));
  return JSON.stringify({ now: new Date().toISOString(), deadline: DEADLINE, rows: rows });
}

const HTML = '''+json.dumps(src,ensure_ascii=False)+''';
'''
open(sys.argv[2],'w',encoding='utf-8').write(gs)
