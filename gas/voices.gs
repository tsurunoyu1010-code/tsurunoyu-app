/**
 * 鶴の湯 お客様の声 — 表の読み書き（tsurunoyu-app の voices.html から呼ぶ）
 * 新しい Apps Script プロジェクトに貼り、「ウェブアプリ」としてデプロイする
 *   次のユーザーとして実行：自分 ／ アクセスできるユーザー：全員
 * PIN は、チェック表アプリ（業務記録）の管理 PIN をそのまま使う
 */
const SHEET_ID = "1xGDbByDd8rAxMMos62PPOQTZ3l35htkFWXOyo7FAen8";
const TAB = "アンケート管理";
const FIRST_ROW = 4;                 // 3行目が見出し、4行目からデータ
const CHECK_API = "https://script.google.com/macros/s/AKfycbws0RsBbITD2Q6XXUiWxgpfoCdMVl8W0wxr4VgR3grVOHaBWOEpiTAmH5mwmDTD2Pe7/exec";
const WRITABLE = ["I", "J", "K", "M", "N", "Q", "R", "T"]; // 回答・副店長確認・対応状況・相良さんFB・回答確定・スタッフ共有・ロビー掲示日・備考
const APP_URL = "https://tsurunoyu1010-code.github.io/tsurunoyu-app/voices.html";

function doPost(e) {
  let out;
  try {
    const req = JSON.parse(e.postData.contents);
    const fn = { list: list_, write: write_, ping: ping_, notify: notify_, trello: trello_ }[req.fn];
    if (!fn) throw new Error("unknown fn");
    out = { ok: true, result: fn.apply(null, req.args || []) };
  } catch (err) {
    out = { ok: false, error: String(err && err.message || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function ping_(pin) { checkPin_(pin); return true; }

/* チェック表アプリに管理 PIN を問い合わせる（10分覚える） */
function checkPin_(pin) {
  pin = String(pin || "");
  if (!pin) throw new Error("PIN");
  const cache = CacheService.getScriptCache();
  const key = "pin_" + Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, pin));
  if (cache.get(key) === "1") return;
  const res = UrlFetchApp.fetch(CHECK_API, {
    method: "post", contentType: "text/plain;charset=utf-8", muteHttpExceptions: true, followRedirects: true,
    payload: JSON.stringify({ fn: "checkPin", args: [pin] })
  });
  const j = JSON.parse(res.getContentText());
  if (!(j.ok && j.result && j.result.ok)) throw new Error("PIN");
  cache.put(key, "1", 600);
}

function sheet_() { return SpreadsheetApp.openById(SHEET_ID).getSheetByName(TAB); }

function list_(pin) {
  checkPin_(pin);
  const sh = sheet_();
  const last = sh.getLastRow();
  if (last < FIRST_ROW) return [];
  const vals = sh.getRange(FIRST_ROW, 1, last - FIRST_ROW + 1, 20).getDisplayValues();
  return vals.map((v, i) => ({ row: FIRST_ROW + i, v: v })).filter(x => x.v[0]);
}

/* updates = { I: "…", J: "確認済み", … }。行の管理IDが id と同じときだけ書く */
function write_(pin, row, id, updates) {
  checkPin_(pin);
  row = Number(row);
  if (!(row >= FIRST_ROW)) throw new Error("row");
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = sheet_();
    if (sh.getRange(row, 1).getDisplayValue() !== String(id)) throw new Error("moved");
    Object.keys(updates || {}).forEach(col => {
      if (WRITABLE.indexOf(col) < 0) throw new Error("col " + col);
      const val = String(updates[col] == null ? "" : updates[col]).slice(0, 2000);
      sh.getRange(col + row).setValue(val);
    });
    SpreadsheetApp.flush();
    return sh.getRange(row, 1, 1, 20).getDisplayValues()[0];
  } finally {
    lock.releaseLock();
  }
}

/* 「今すぐ対応」を社員にメールで知らせる。送り先はチェック表アプリの設定（塩素管理の通知先）と同じ */
function notify_(pin, id, voice, memo, who) {
  checkPin_(pin);
  const res = UrlFetchApp.fetch(CHECK_API, {
    method: "post", contentType: "text/plain;charset=utf-8", muteHttpExceptions: true, followRedirects: true,
    payload: JSON.stringify({ fn: "getDocs", args: [["config/settings"]] })
  });
  const j = JSON.parse(res.getContentText());
  const st = (j.ok && j.result && j.result["config/settings"]) || {};
  const to = (st.emails || []).filter(String);
  if (!to.length) throw new Error("no emails");
  MailApp.sendEmail({
    to: to.join(","),
    subject: "【鶴の湯】今すぐ対応が必要なお客様の声（" + id + "）",
    body: "スタッフのみなさんへ\n\n" + (who || "") + " さんが「今すぐ対応が必要」にしました。\n\n" +
      "【管理ID】" + id + "\n【お客様の声】\n" + voice + "\n\n【メモ】\n" + (memo || "（なし）") + "\n\n" +
      "対応したら、アプリでこの声をひらいて「対応した」を押し、やったことを書いてください。\n" + APP_URL + "\n"
  });
  return to.length;
}

/* ===== Trello：今すぐ対応 → 「優先度：高」の下、会議で話す → 「優先度：低」の下にカードを足す =====
 * スクリプト プロパティ（プロジェクトの設定 → スクリプト プロパティ）に入れる：
 *   TRELLO_KEY   … https://trello.com/power-ups/admin で作ったAPIキー
 *   TRELLO_TOKEN … そのキーで発行したトークン
 *   TRELLO_BOARD … ボードURL https://trello.com/b/XXXXXXXX/... の XXXXXXXX
 * 名前に「お客様」が入った列に入れる。区切りカード「優先度：高」「優先度：低」がなければ自動でつくる。
 */
function trello_(pin, id, voice, memo, who, kind) {
  checkPin_(pin);
  const P = PropertiesService.getScriptProperties();
  const key = P.getProperty("TRELLO_KEY"), token = P.getProperty("TRELLO_TOKEN"), board = P.getProperty("TRELLO_BOARD");
  if (!key || !token || !board) throw new Error("no trello");
  const auth = "key=" + encodeURIComponent(key) + "&token=" + encodeURIComponent(token);
  const get = u => JSON.parse(UrlFetchApp.fetch("https://api.trello.com/1" + u + (u.indexOf("?") < 0 ? "?" : "&") + auth).getContentText());
  const list = get("/boards/" + board + "/lists?filter=open&fields=name").find(l => /お客様/.test(l.name));
  if (!list) throw new Error("no trello list");
  const cards = get("/lists/" + list.id + "/cards?fields=name,pos");
  const post = (u, body) => JSON.parse(UrlFetchApp.fetch("https://api.trello.com/1" + u + "?" + auth, {
    method: "post", contentType: "application/json", payload: JSON.stringify(body) }).getContentText());
  // 区切りカード「優先度：高」「優先度：低」がなければ自動でつくる（高を一番上、低をその下）
  const find = re => cards.find(c => re.test(c.name));
  let hi = find(/優先度.?高/), lo = find(/優先度.?低/);
  if (!hi) { hi = post("/cards", { idList: list.id, name: "優先度：高", pos: "top" }); cards.push(hi); }
  if (!lo) { lo = post("/cards", { idList: list.id, name: "優先度：低", pos: "bottom" }); cards.push(lo); }
  const sep = kind === "今すぐ対応" ? hi : lo;
  const inList = cards.sort((a, b) => a.pos - b.pos);
  const next = inList[inList.findIndex(c => c.id === sep.id) + 1];
  const pos = next ? (sep.pos + next.pos) / 2 : sep.pos + 65536;
  const title = (kind === "今すぐ対応" ? "【今すぐ対応】" : "【会議で話す】") + id + " " + String(voice).replace(/\s+/g, " ").slice(0, 40);
  const desc = "お客様の声：\n" + voice + "\n\nメモ：" + (memo || "（なし）") + "\n入れた人：" + (who || "") + "\n\n" + APP_URL;
  post("/cards", { idList: list.id, name: title, desc: desc, pos: pos });
  return true;
}
