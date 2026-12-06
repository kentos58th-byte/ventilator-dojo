/**
 * 呼吸器道場 — 記録とアンケートの受け取り口（Google Apps Script）
 *
 * 使い方
 * 1. Googleスプレッドシートを新しく作る（例：「呼吸器道場_記録」）
 * 2. メニュー「拡張機能」→「Apps Script」を開き、このファイルの中身をすべて貼り付けて保存
 * 3. 下の DASH_KEY を、自分だけが知っているパスワードに変える
 * 4. 右上「デプロイ」→「新しいデプロイ」→ 種類「ウェブアプリ」
 *      次のユーザーとして実行：自分
 *      アクセスできるユーザー：全員
 *    → 表示された「ウェブアプリのURL」をコピー
 * 5. index.html の CONFIG.LOG_URL にそのURLを貼り付けて、GitHubに保存
 *
 * 記録されるのは、匿名の端末ID・回答した日付・問題ID・正誤・選んだ選択肢・アンケートの回答だけです。
 * 名前や患者情報は送られません。
 */

const DASH_KEY = 'ここを自分のパスワードに変更';

const HEAD = {
  answers: ['日付', '端末ID', '場所', '問題ID', '巻', '正誤', '初回', '選んだ答え', '問題文'],
  alarms:  ['日付', '端末ID', '実戦ID', '実戦名', 'ステップ', '正誤', '選んだ行動'],
  survey:  ['日付', '端末ID', '立場', '興味(A)', '役立つ(R)', '自信(C)', '満足(S)', '伝えたい', '役立った機能', '自由記述'],
  notes:   ['日付', '端末ID', '見直した問題ID', '振り返りコメント'],
};

function sheet_(name) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) { sh = ss.insertSheet(name); sh.appendRow(HEAD[name]); sh.setFrozenRows(1); }
  return sh;
}

// 文字列を安全にする（長さ制限と、数式として解釈されないようにする）
function c_(v) {
  let s = String(v == null ? '' : v).slice(0, 1000);
  if (/^[=+\-@]/.test(s)) s = "'" + s;
  return s;
}
function n_(v) { const x = Number(v); return isFinite(x) ? x : ''; }

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const body = JSON.parse(e.postData.contents);
    const evs = (Array.isArray(body) ? body : [body]).slice(0, 200);
    const rows = { answers: [], alarms: [], survey: [], notes: [] };
    evs.forEach(function (v) {
      // 日付だけを記録する（時刻は残さない）
      const ts = "'" + (/^\d{4}-\d{2}-\d{2}$/.test(String(v.d)) ? String(v.d) : Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd'));
      if (v.type === 'answer') rows.answers.push([ts, c_(v.sid), c_(v.area), c_(v.qid), c_(v.scroll), n_(v.ok), n_(v.first), c_(v.pick), c_(v.q)]);
      else if (v.type === 'alarm') rows.alarms.push([ts, c_(v.sid), c_(v.scen), c_(v.title), n_(v.step), n_(v.ok), c_(v.pick)]);
      else if (v.type === 'survey') rows.survey.push([ts, c_(v.sid), c_(v.role), n_(v.a), n_(v.r), n_(v.c), n_(v.s), n_(v.spread), c_(v.feat), c_(v.free)]);
      else if (v.type === 'note') rows.notes.push([ts, c_(v.sid), c_(v.qids), c_(v.text)]);
    });
    Object.keys(rows).forEach(function (k) {
      if (!rows[k].length) return;
      const sh = sheet_(k);
      sh.getRange(sh.getLastRow() + 1, 1, rows[k].length, HEAD[k].length).setValues(rows[k]);
    });
  } catch (err) {
    // 形式の違うデータは無視する
  } finally {
    lock.releaseLock();
  }
  return ContentService.createTextOutput('ok');
}

// 管理者ページ用：パスワードが合えば記録を返す
function doGet(e) {
  if ((e.parameter.key || '') !== DASH_KEY) return json_({ error: 'key' });
  const out = {};
  Object.keys(HEAD).forEach(function (k) {
    const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(k);
    out[k] = sh && sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, HEAD[k].length).getValues() : [];
  });
  return json_(out);
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
