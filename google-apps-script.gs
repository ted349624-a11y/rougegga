/**
 * ROUGE WL — saves entries into a Google Sheet.
 * 1. Create a Google Sheet → Extensions → Apps Script → paste this file.
 * 2. Deploy → New deployment → Web app → Execute as: Me, Who has access: Anyone.
 * 3. Copy the web-app URL into CONFIG.ENDPOINT in index.html.
 */
function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
    if (sh.getLastRow() === 0) sh.appendRow(['time', 'x_username', 'wallet', 'tweet_id']);
    const d = JSON.parse(e.postData.contents);
    const wallet = String(d.wallet || '').trim();
    const user = String(d.x || '').trim();
    if (!/^0x[a-fA-F0-9]{40}$/.test(wallet) || !/^[A-Za-z0-9_]{1,15}$/.test(user)) return out({ ok: false });
    const wallets = sh.getLastRow() > 1 ? sh.getRange(2, 3, sh.getLastRow() - 1, 1).getValues().flat().map(String) : [];
    if (wallets.some(w => w.toLowerCase() === wallet.toLowerCase())) return out({ ok: true, dup: true });
    sh.appendRow([new Date(), user, wallet, d.tweet || '']);
    return out({ ok: true });
  } finally {
    lock.releaseLock();
  }
}
function out(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
