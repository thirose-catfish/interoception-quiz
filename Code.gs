/** @OnlyCurrentDoc */
// 内受容感覚クイズの結果を、このスプレッドシートの「結果」シートに1行ずつ記録する。
function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const d = JSON.parse(e.postData.contents);
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sh = ss.getSheetByName("結果");
    if (!sh) {
      sh = ss.insertSheet("結果");
      const head = ["日時", "匿名の名前", "正解数", "問数", "回目"];
      for (let i = 1; i <= d.total; i++) head.push("問" + i);
      sh.appendRow(head);
      sh.setFrozenRows(1);
    }
    const nick = String(d.nick || "").slice(0, 20).replace(/^[=+\-@]/, "'$&");
    const row = [new Date(), nick, Number(d.score), Number(d.total), Number(d.attempt)];
    (d.answers || []).forEach((a, i) => row.push(a + (a === d.correct[i] ? " ○" : " ×")));
    sh.appendRow(row);
    return ContentService.createTextOutput("ok");
  } finally {
    lock.releaseLock();
  }
}
