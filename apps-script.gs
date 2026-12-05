// チャレンジ10 β版：結果をスプレッドシートに記録するスクリプト
// スプレッドシートの「拡張機能」→「Apps Script」に、この内容をすべて貼り付けて使います。

const SHEET_NAME = "結果";
const CATS = ["勉強", "お手伝い", "友達", "運動", "好きなこと", "生活"];
const HEADER = ["受信日時", "端末ID", "学年", "記録回数", "開始日", "終了日"]
  .concat(CATS, ["話なし", "よさに気づいた"])
  .concat(Array.from({ length: 10 }, (_, i) => (i + 1) + "日目"), ["周目", "会話は増えたか", "また参加したいか", "感想", "一番がんばったこと"]);
const ROUND_COL = HEADER.indexOf("周目") + 1; // 「周目」の列

function doPost(e) {
  const d = JSON.parse(e.postData.contents);
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);
  if (sh.getLastRow() === 0) {
    sh.appendRow(HEADER);
    sh.setFrozenRows(1);
  } else if (sh.getRange(1, HEADER.length).getValue() !== HEADER[HEADER.length - 1]) {
    sh.getRange(1, 1, 1, HEADER.length).setValues([HEADER]); // 古い見出しを新しい項目に合わせる
  }
  const round = Number(d.round) || 1;

  const row = [new Date(), d.uid, d.grade, d.count, d.start, d.end]
    .concat(CATS.map(c => d.cats[c] || 0), [d.none, d.survey || ""])
    .concat(Array.from({ length: 10 }, (_, i) => d.days[i] || ""), [round, d.q2 || "", d.q3 || "", d.comment || "", d.final || ""]);

  // 同じ端末・同じ周目から2回送られた場合は、新しい内容で上書きする
  // （おかわりで次の周に進んだら、別の行として追加する）
  const n = sh.getLastRow() - 1;
  const keys = n > 0 ? sh.getRange(2, 1, n, ROUND_COL).getValues().map(r => r[1] + "#" + (Number(r[ROUND_COL - 1]) || 1)) : [];
  const idx = keys.indexOf(d.uid + "#" + round);
  if (idx >= 0) {
    sh.getRange(idx + 2, 1, 1, row.length).setValues([row]);
  } else {
    sh.appendRow(row);
  }
  CacheService.getScriptCache().remove("total");
  return ContentService.createTextOutput("ok");
}

// アプリの「学園のよさの木」に出す数を返す
// total：記録回数の合計／cats：分野ごとの合計／gyaku：逆質問の日の合計
// （家庭ごとの数は返さない。1分間はキャッシュして負荷を減らす）
function doGet() {
  const cache = CacheService.getScriptCache();
  let json = cache.get("total");
  if (json === null) {
    const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
    const n = sh && sh.getLastRow() > 1 ? sh.getLastRow() - 1 : 0;
    const out = { total: 0, cats: {}, gyaku: 0 };
    CATS.forEach(c => out.cats[c] = 0);
    if (n) {
      const rows = sh.getRange(2, 1, n, HEADER.length).getValues();
      const c0 = HEADER.indexOf(CATS[0]), d0 = HEADER.indexOf("1日目");
      rows.forEach(r => {
        out.total += Number(r[3]) || 0;
        CATS.forEach((c, i) => out.cats[c] += Number(r[c0 + i]) || 0);
        for (let i = 0; i < 10; i++) if (String(r[d0 + i]).indexOf("逆質問") === 0) out.gyaku++;
      });
    }
    json = JSON.stringify(out);
    cache.put("total", json, 60);
  }
  return ContentService.createTextOutput(json).setMimeType(ContentService.MimeType.JSON);
}
