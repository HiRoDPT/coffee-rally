/**
 * クレープ屋スタンプカード 集計用 Apps Script
 * 使い方
 *  1. 新しいスプレッドシートを作り、拡張機能 → Apps Script にこのファイルを丸ごと貼る
 *  2. 関数 setup を1回だけ実行（タブ作成と、10分ごとの集計の自動実行）
 *  3. デプロイ → 新しいデプロイ → 種類「ウェブアプリ」、実行ユーザー「自分」、アクセス「全員」
 *  4. 出てきた URL を config.js の trackUrl に貼る
 *  5. （Googleでカードを守る機能を使うとき）下の GOOGLE_CLIENT_ID に、Google Cloud で作ったクライアントIDを貼り、
 *     デプロイを管理 → 新しいバージョン で更新。手順は GOOGLE設定手順.md
 * カード控え タブ：Googleログインした人のカードの控え。控え番号はGoogleのIDを合言葉で別の記号に変えたもので、
 *   名前・メールアドレスは受け取ってもその場で捨て、どこにも保存しません。
 * 記録 タブは届いたままの記録（追記のみ）。来店一覧・集計 は記録から10分ごとに作り直します。
 * 設定 タブ：特典・何個で特典・メニュー・決め手・スタッフ番号など、スマホから変えられる設定。
 *   スタッフ画面の「特典・メニューの設定」から、この表の「設定を変える番号」を入れて保存します。
 *   スプレッドシートのアプリでこの表を直接書き換えてもOK（メニューと決め手は「、」区切り）。
 *   空の項目は config.js の値のままになります。
 */
const TZ = "Asia/Tokyo";
const GOOGLE_CLIENT_ID = "";   // 例: 1234567890-xxxx.apps.googleusercontent.com
const CARDS = "カード控え", CARDS_HEAD = ["控え番号", "匿名ID", "スタンプ数", "特典を使った数", "更新日時", "カード"];
const LOG = "記録", VISITS = "来店一覧", SUM = "集計", CFG = "設定";
const LOG_HEAD = ["受信日時","日時","匿名ID","種類","何回目","場所","出店場所","注文","決め手","誰と","シーン","年代","性別","都道府県","市区町村","経路","端末","特典何回目","好き度","感想","いつもの","照合番号","注文の入力"];

// お客さん・スタッフのページが開いたときに、いまの設定を読みにくる（?cfg=1）
function doGet(e) {
  if (e && e.parameter && e.parameter.cfg) return json_({ ok: true, cfg: readCfg_() });
  if (e && e.parameter && e.parameter.restore) return json_(restore_(e.parameter.restore));
  return ContentService.createTextOutput("ok");
}
function doPost(e) {
  try {
    const body = JSON.parse(e.postData.contents || "{}");
    if (body.action === "config") return json_(saveCfg_(body));
    if (body.action) return json_(handleCard_(body));
    const evs = (body.events || []).slice(0, 300);
    const sh = logSheet_();
    const now = new Date();
    const rows = evs.map(ev => [now, new Date(Number(ev.at || ev.t) || now), s_(ev.id), s_(ev.type), ev.v || "", s_(ev.loc), s_(ev.spot),
      s_(ev.items), s_(ev.reasons), s_(ev.with), s_(ev.scene), s_(ev.age), s_(ev.gender), s_(ev.pref), s_(ev.city), s_(ev.route), s_(ev.device), ev.n || "", ev.rating || "", s_(ev.memo), s_(ev.same), s_(ev.code), s_(ev.src)]);
    if (rows.length) sh.getRange(sh.getLastRow() + 1, 1, rows.length, LOG_HEAD.length).setValues(rows);
  } catch (err) { console.error(err); }
  return ContentService.createTextOutput("ok");
}
function s_(v) { return String(v == null ? "" : v).slice(0, 300).replace(/^[=+\-@]/, "'$&"); }
function logSheet_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(LOG);
  if (!sh) { sh = ss.insertSheet(LOG); sh.appendRow(LOG_HEAD); sh.setFrozenRows(1); }
  return sh;
}

function setup() {
  logSheet_(); cardSheet_(); cardSecret_(); cfgSheet_();
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === "refreshAll").forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger("refreshAll").timeBased().everyMinutes(10).create();
  refreshAll();
}
function onOpen() { SpreadsheetApp.getUi().createMenu("スタンプカード").addItem("今すぐ集計", "refreshAll").addToUi(); }

/* ---------- 記録 → 来店一覧・集計 ---------- */
function refreshAll() {
  const ss = SpreadsheetApp.getActive();
  const data = logSheet_().getDataRange().getValues().slice(1);
  const H = {}; LOG_HEAD.forEach((h, i) => H[h] = i);
  const deleted = new Set(data.filter(r => r[H["種類"]] === "delete").map(r => r[H["匿名ID"]]));
  const rows = data.filter(r => r[H["匿名ID"]] && !deleted.has(r[H["匿名ID"]]));

  // 人ごとの最新プロフィール（どの記録にも載ってくるので、いちばん新しい受信のものを使う）
  const prof = {};
  rows.forEach(r => { const id = r[H["匿名ID"]], p = [r[H["年代"]], r[H["性別"]], r[H["都道府県"]], r[H["市区町村"]]];
    if (p.some(Boolean) || !prof[id]) prof[id] = p; });
  // 来店ごと（匿名ID＋何回目）。注文は直されたら新しいものが勝つ
  const visits = {};
  rows.forEach(r => { const ty = r[H["種類"]]; if (ty !== "stamp" && ty !== "order") return;
    const k = r[H["匿名ID"]] + "#" + r[H["何回目"]];
    const v = visits[k] || (visits[k] = { id: r[H["匿名ID"]], n: Number(r[H["何回目"]]) || 0, at: r[H["日時"]], loc: "", spot: "", items: "", reasons: "", with: "", scene: "", rating: "", memo: "", same: "", code: "", src: "" });
    if (r[H["場所"]]) v.loc = r[H["場所"]]; if (r[H["出店場所"]]) v.spot = r[H["出店場所"]]; if (r[H["照合番号"]]) v.code = r[H["照合番号"]];
    if (ty === "stamp") v.at = r[H["日時"]];
    if (ty === "order") { v.items = r[H["注文"]]; v.reasons = r[H["決め手"]]; v.with = r[H["誰と"]]; v.scene = r[H["シーン"]]; v.rating = r[H["好き度"]] || ""; v.memo = r[H["感想"]] || ""; v.same = r[H["いつもの"]] || ""; v.src = r[H["注文の入力"]] || ""; } });
  const list = Object.values(visits).sort((a, b) => a.at - b.at);
  const redeems = rows.filter(r => r[H["種類"]] === "redeem").length;
  const opens = new Set(rows.filter(r => r[H["種類"]] === "open").map(r => r[H["匿名ID"]])).size;

  // 来店一覧
  const W = ["日", "月", "火", "水", "木", "金", "土"];
  const vRows = list.map(v => { const d = new Date(v.at), p = prof[v.id] || ["", "", "", ""];
    return [Utilities.formatDate(d, TZ, "yyyy/MM/dd HH:mm"), W[Number(Utilities.formatDate(d, TZ, "u")) % 7], Utilities.formatDate(d, TZ, "H") + "時台", v.code,
      String(v.id).slice(-6).toUpperCase(), v.n, v.loc, v.spot, v.items, v.reasons, v.with, v.scene, v.rating, v.memo, v.same, v.src, p[0], p[1], p[2], p[3]]; });
  writeTable_(ss, VISITS, ["日時", "曜日", "時間帯", "照合番号", "お客さん番号", "何回目", "場所", "出店場所", "注文", "決め手", "誰と", "シーン", "好き度", "感想", "いつもの", "注文の入力", "年代", "性別", "都道府県", "市区町村"], vRows);

  // 集計
  const people = {}; list.forEach(v => (people[v.id] = people[v.id] || []).push(v));
  const ids = Object.keys(people), repeat = ids.filter(id => people[id].length >= 2).length;
  const out = [];
  const block = (title, head, body) => { out.push([title]); out.push(head); body.forEach(r => out.push(r)); out.push([""]); };
  block("全体（" + Utilities.formatDate(new Date(), TZ, "M/d HH:mm") + " 時点）", ["項目", "数"], [
    ["カードを開いた人", opens], ["来店した人（スタンプ1個以上）", ids.length], ["来店回数の合計", list.length],
    ["2回以上来た人（リピーター）", repeat], ["リピート率", ids.length ? Math.round(repeat / ids.length * 100) + "%" : "-"],
    ["注文を教えてくれた来店", list.filter(v => v.items).length], ["特典を使った回数", redeems]]);
  const tally = (arr) => { const m = {}; arr.forEach(x => { if (x) m[x] = (m[x] || 0) + 1; }); return Object.entries(m).sort((a, b) => b[1] - a[1]); };
  const split = s => String(s || "").split("／").filter(Boolean).map(x => x.replace(/×\d+$/, ""));  // 個数（×2など）は外して「何回頼まれたか」で数える
  const withPct = (t, total) => t.map(([k, n]) => [k, n, total ? Math.round(n / total * 100) + "%" : ""]);
  const ordered = list.filter(v => v.items);
  block("人気メニュー（注文を教えてくれた来店のうち）", ["メニュー", "回数", "割合"], withPct(tally(ordered.flatMap(v => split(v.items))), ordered.length));
  const withReason = list.filter(v => v.reasons);
  block("選んだ決め手（＝感じているベネフィット）", ["決め手", "回数", "割合"], withPct(tally(withReason.flatMap(v => split(v.reasons))), withReason.length));
  const pOf = id => prof[id] || ["", "", "", ""];
  block("どんな方が来ているか（人数）", ["年代・性別", "人数"], tally(ids.map(id => [pOf(id)[0] || "年代未回答", pOf(id)[1] || "性別未回答"].join("・"))));
  const cross = (label, keyFn, valFn) => { const g = {}; list.forEach(v => { const k = keyFn(v); if (!k) return; (g[k] = g[k] || []).push(...valFn(v)); });
    return Object.keys(g).sort().map(k => [k, tally(g[k]).slice(0, 3).map(([x, n]) => x + "（" + n + "）").join("、")]); };
  block("層ごとの人気メニュー TOP3", ["層", "メニュー"], cross("", v => pOf(v.id)[0] && pOf(v.id)[1] ? pOf(v.id)[0] + "・" + pOf(v.id)[1] : "", v => split(v.items)));
  block("層ごとの決め手 TOP3", ["層", "決め手"], cross("", v => pOf(v.id)[0] && pOf(v.id)[1] ? pOf(v.id)[0] + "・" + pOf(v.id)[1] : "", v => split(v.reasons)));
  block("誰と来たかごとの人気メニュー TOP3", ["誰と", "メニュー"], cross("", v => v.with, v => split(v.items)));
  block("場所ごと", ["場所", "来店回数", "人数"], tally(list.map(v => v.loc + (v.spot ? "（" + v.spot + "）" : ""))).map(([k, n]) =>
    [k, n, new Set(list.filter(v => v.loc + (v.spot ? "（" + v.spot + "）" : "") === k).map(v => v.id)).size]));
  const avg = a => a.length ? (a.reduce((x, y) => x + y, 0) / a.length).toFixed(1) : "-";
  // 好き度は「メニュー:★」を／でつないだもの（古い記録は数字1つ＝その来店のメニュー全部に）
  const rates = v => { const t = String(v.rating || ""); if (!t) return []; if (t.indexOf(":") < 0) return split(v.items).map(x => [x, Number(t)]);
    return t.split("／").map(p => { const i = p.lastIndexOf(":"); return [p.slice(0, i), Number(p.slice(i + 1))]; }).filter(p => p[1] > 0); };
  const byItem = {}; list.forEach(v => rates(v).forEach(([x, n]) => (byItem[x] = byItem[x] || []).push(n)));
  block("メニューごとの好き度（★）", ["メニュー", "平均", "件数"], Object.entries(byItem).sort((a, b) => b[1].length - a[1].length).map(([k, a]) => [k, avg(a), a.length]));
  const shopLater = list.filter(v => v.loc.indexOf("キッチンカー") < 0 && v.n > 1 && v.items);
  block("店舗のリピーター：いつもの率", ["項目", "数"], [["注文を教えてくれた2回目以降の来店", shopLater.length], ["「いつもの」", shopLater.filter(v => v.same).length],
    ["いつもの率", shopLater.length ? Math.round(shopLater.filter(v => v.same).length / shopLater.length * 100) + "%" : "-"]]);
  block("感想（新しい順・最大50件）", ["日時・場所", "感想", "好き度"], list.filter(v => v.memo).slice(-50).reverse().map(v =>
    [Utilities.formatDate(new Date(v.at), TZ, "M/d") + " " + v.loc + (v.spot ? "（" + v.spot + "）" : ""), v.memo, rates(v).map(p => p[0] + "★" + p[1]).join("　")]));
  block("時間帯", ["時間帯", "来店回数"], tally(vRows.map(r => r[2])).sort((a, b) => parseInt(a[0]) - parseInt(b[0])));
  block("曜日", ["曜日", "来店回数"], W.map(w => [w, vRows.filter(r => r[1] === w).length]));
  block("誰と", ["誰と", "回数"], tally(list.map(v => v.with)));
  block("どんなときに", ["シーン", "回数"], tally(list.map(v => v.scene)));
  const band = n => n >= 10 ? "10回以上" : n >= 5 ? "5〜9回" : n >= 3 ? "3〜4回" : n + "回";
  block("来店回数ごとの人数", ["来店回数", "人数"], ["1回", "2回", "3〜4回", "5〜9回", "10回以上"].map(b => [b, ids.filter(id => band(people[id].length) === b).length]));
  block("お住まい TOP15", ["お住まい", "人数"], tally(ids.map(id => (pOf(id)[2] || "") + (pOf(id)[3] || ""))).slice(0, 15));
  const width = 3;
  writeTable_(ss, SUM, null, out.map(r => r.concat(Array(width).fill("")).slice(0, width)));
}
function writeTable_(ss, name, head, rows) {
  let sh = ss.getSheetByName(name); if (!sh) sh = ss.insertSheet(name);
  sh.clearContents();
  const all = head ? [head].concat(rows) : rows;
  if (all.length) sh.getRange(1, 1, all.length, all[0].length).setValues(all);
  if (head) sh.setFrozenRows(1);
}

/* ---------- カード控え（Googleでログインした人だけ） ---------- */
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function cardSheet_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(CARDS);
  if (!sh) { sh = ss.insertSheet(CARDS); sh.appendRow(CARDS_HEAD); sh.setFrozenRows(1); }
  return sh;
}
// 控え番号をつくる合言葉。最初に一度だけ自動で作り、スクリプトの中にしまっておく
function cardSecret_() {
  const pr = PropertiesService.getScriptProperties();
  let k = pr.getProperty("CARD_SECRET");
  if (!k) { k = Utilities.getUuid() + Utilities.getUuid(); pr.setProperty("CARD_SECRET", k); }
  return k;
}
function backupKey_(sub) {
  return Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(String(sub), cardSecret_())).replace(/=+$/, "").slice(0, 32);
}
// Googleのログイン証明を確かめ、その人のIDだけを取り出す（名前・メールは使わずに捨てる）
function googleSub_(credential) {
  if (!GOOGLE_CLIENT_ID) throw new Error("GOOGLE_CLIENT_ID が未設定です");
  const r = UrlFetchApp.fetch("https://oauth2.googleapis.com/tokeninfo?id_token=" + encodeURIComponent(credential), { muteHttpExceptions: true });
  if (r.getResponseCode() !== 200) throw new Error("ログインを確認できませんでした");
  const t = JSON.parse(r.getContentText());
  if (t.aud !== GOOGLE_CLIENT_ID) throw new Error("ログイン先がちがいます");
  if (t.iss !== "accounts.google.com" && t.iss !== "https://accounts.google.com") throw new Error("ログイン元がちがいます");
  if (Number(t.exp) * 1000 < Date.now()) throw new Error("ログインの期限が切れています");
  return t.sub;
}
function handleCard_(b) {
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    let bk;
    if (b.action === "link") bk = backupKey_(googleSub_(b.credential));
    else bk = String(b.bk || "");
    if (!bk) return { ok: false, error: "no key" };
    const sh = cardSheet_();
    const hit = sh.getRange(1, 1, Math.max(sh.getLastRow(), 1), 1).createTextFinder(bk).matchEntireCell(true).findNext();
    if (b.action === "unlink") { if (hit) sh.deleteRow(hit.getRow()); return { ok: true }; }
    // sync は一度 link した控え番号だけ受け付ける
    if (b.action === "sync" && !hit) return { ok: false, error: "unknown" };
    const old = hit ? JSON.parse(sh.getRange(hit.getRow(), 6).getValue() || "{}") : {};
    const aid = hit ? String(sh.getRange(hit.getRow(), 2).getValue() || "") : String(b.aid || "").slice(0, 40);
    const card = b.replace ? mergeCard_({}, b.card || {}) : mergeCard_(old, b.card || {});
    const row = [bk, aid || String(b.aid || ""), card.stamps.length, card.redeemed.length, new Date(), JSON.stringify(card)];
    if (hit) sh.getRange(hit.getRow(), 1, 1, row.length).setValues([row]); else sh.appendRow(row);
    return { ok: true, bk: bk, aid: row[1], card: card };
  } catch (err) {
    return { ok: false, error: String(err && err.message || err) };
  } finally { lock.releaseLock(); }
}
// 2台のスマホのカードを合わせる：同じ時刻のスタンプは1つにまとめ、注文が書いてあるほうを残す
function mergeCard_(a, b) {
  const st = {};
  [].concat(a.stamps || [], b.stamps || []).forEach(x => { if (!x || !x.t) return; const k = Math.round(Number(x.t) / 1000);
    if (!st[k] || (x.order && !st[k].order) || (x.order && st[k].order && b.stamps && b.stamps.indexOf(x) >= 0)) st[k] = x; });
  const rd = {};
  [].concat(a.redeemed || [], b.redeemed || []).forEach(x => { if (x && x.t) rd[Math.round(Number(x.t) / 1000)] = x; });
  const stamps = Object.keys(st).sort((x, y) => x - y).map(k => st[k]).slice(-500);
  const redeemed = Object.keys(rd).sort((x, y) => x - y).map(k => rd[k]).slice(0, Math.floor(stamps.length / 10) + 5);
  return { stamps: stamps, redeemed: redeemed, profile: b.profile || a.profile || null };
}

/* ---------- 設定（スマホから変える特典・メニューなど） ---------- */
const CFG_ROWS = [["reward", "特典の中身", "例：クレープ1個無料"], ["goal", "何個で特典", "2〜30"], ["staffPin", "スタッフ番号（4桁）", "特典を使用済みにするときの番号"],
  ["minGapHours", "同じスマホの間隔（時間）", "前のスタンプからこの時間がたてばまた押せる"], ["reasons", "決め手", "「、」区切り"]];
const CFG_PIN = "設定を変える番号", MENU_P = "メニュー：", PHOTO_P = "写真：", PHOTO_DIR = "スタンプカード 商品の写真";
function cfgSheet_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(CFG);
  if (!sh) {
    sh = ss.insertSheet(CFG);
    const rows = [["項目", "値", "説明"]].concat(CFG_ROWS.map(r => [r[1], "", r[2]]));
    rows.push([CFG_PIN, String(Math.floor(100000 + Math.random() * 900000)), "スタッフ画面で設定を保存するときに入れる6桁。お客さんには見えません"]);
    sh.getRange(1, 1, rows.length, 3).setValues(rows); sh.setFrozenRows(1);
    sh.getRange("B:B").setNumberFormat("@");
  }
  return sh;
}
function splitList_(v) { return String(v || "").split(/[、,，\n]/).map(x => x.trim()).filter(String); }
function readCfg_(withPin) {
  const cache = CacheService.getScriptCache(), hit = !withPin && cache.get("cfg");
  if (hit) return JSON.parse(hit);
  const vals = cfgSheet_().getDataRange().getValues(), cfg = {}, menu = [];
  let pin = "";
  vals.slice(1).forEach(r => {
    const k = String(r[0] || "").trim(), v = r[1];
    if (k === CFG_PIN) { pin = String(v || "").trim(); return; }
    if (k.indexOf(PHOTO_P) === 0) { const u = String(v || "").trim(); if (/^https:\/\//.test(u)) (cfg.photos = cfg.photos || {})[k.slice(PHOTO_P.length)] = u; return; }
    if (k.indexOf(MENU_P) === 0) { const items = splitList_(v); if (items.length) menu.push({ group: k.slice(MENU_P.length) || "メニュー", items: items }); return; }
    const def = CFG_ROWS.filter(x => x[1] === k)[0];
    if (!def || v === "" || v == null) return;
    if (def[0] === "reasons") { const l = splitList_(v); if (l.length) cfg.reasons = l; }
    else if (def[0] === "goal" || def[0] === "minGapHours") cfg[def[0]] = Number(v);
    else cfg[def[0]] = String(v).trim();
  });
  if (menu.length) cfg.menu = menu;
  if (withPin) return { cfg: cfg, pin: pin };
  cache.put("cfg", JSON.stringify(cfg), 60);
  return cfg;
}
function saveCfg_(b) {
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const cache = CacheService.getScriptCache(), fails = Number(cache.get("cfgfail") || 0);
    if (fails >= 5) return { ok: false, error: "番号のまちがいが続いたので、10分ほど待ってからもう一度どうぞ" };
    const cur = readCfg_(true);
    if (!cur.pin || String(b.pin || "") !== cur.pin) { cache.put("cfgfail", String(fails + 1), 600); return { ok: false, error: "設定を変える番号がちがいます" }; }
    cache.remove("cfgfail");
    const c = b.cfg || {}, rows = [["項目", "値", "説明"]];
    const txt = v => String(v == null ? "" : v).slice(0, 2000).replace(/^[=+\-@]/, "'$&");
    CFG_ROWS.forEach(r => {
      let v = c[r[0]];
      if (r[0] === "reasons") v = (Array.isArray(v) ? v : []).map(x => String(x).trim()).filter(String).slice(0, 20).join("、");
      else if (r[0] === "goal") v = (Number(v) >= 2 && Number(v) <= 30) ? Math.round(Number(v)) : "";
      else if (r[0] === "minGapHours") v = (v !== "" && v != null && Number(v) >= 0 && Number(v) <= 24) ? Number(v) : "";
      else if (r[0] === "staffPin") v = /^\d{4}$/.test(String(v || "")) ? String(v) : "";
      rows.push([r[1], typeof v === "number" ? v : txt(v), r[2]]);
    });
    (Array.isArray(c.menu) ? c.menu : []).slice(0, 10).forEach(g => {
      const items = (g && Array.isArray(g.items) ? g.items : []).map(x => String(x).trim()).filter(String).slice(0, 40);
      if (items.length) rows.push([MENU_P + txt(String(g.group || "メニュー").trim().slice(0, 20)), txt(items.join("、")), ""]);
    });
    // 商品の写真：スマホから届いた画像はお店のGoogleドライブ「スタンプカード 商品の写真」に置き、リンクを知っている人が見られるようにする
    const names = [].concat.apply([], rows.filter(r => String(r[0]).indexOf(MENU_P) === 0).map(r => String(r[1]).split("、")));
    const ph = c.photos && typeof c.photos === "object" ? c.photos : {};
    names.forEach(n => {
      let u = String(ph[n] || "");
      const m = u.match(/^data:image\/(jpeg|png|webp);base64,([A-Za-z0-9+\/=]+)$/);
      if (m) u = photoFile_(n, m[1], m[2]);
      if (/^https:\/\/[^\s"'<>]+$/.test(u)) rows.push([PHOTO_P + n, u, ""]);
    });
    rows.push([CFG_PIN, cur.pin, "スタッフ画面で設定を保存するときに入れる6桁。お客さんには見えません"]);
    const sh = cfgSheet_();
    sh.clearContents();
    sh.getRange(1, 1, rows.length, 3).setValues(rows);
    sh.getRange(sh.getLastRow() + 2, 1, 1, 2).setValues([["最後に変えた日時", Utilities.formatDate(new Date(), TZ, "yyyy/MM/dd HH:mm")]]);
    cache.remove("cfg");
    return { ok: true, cfg: readCfg_() };
  } catch (err) {
    return { ok: false, error: String(err && err.message || err) };
  } finally { lock.releaseLock(); }
}
function photoFolder_() {
  const it = DriveApp.getFoldersByName(PHOTO_DIR);
  if (it.hasNext()) return it.next();
  const f = DriveApp.createFolder(PHOTO_DIR);
  // シートの持ち主にも編集の権限をつける（デプロイしたのが共有された別のアカウントでも、持ち主が写真を見て消せるように）
  try { const o = SpreadsheetApp.getActive().getOwner(); if (o && o.getEmail() !== Session.getEffectiveUser().getEmail()) f.addEditor(o.getEmail()); } catch (e) { console.error(e); }
  return f;
}
function photoFile_(name, type, b64) {
  const bytes = Utilities.base64Decode(b64);
  if (bytes.length > 600000) throw new Error("写真が大きすぎます");
  const f = photoFolder_().createFile(Utilities.newBlob(bytes, "image/" + type, name + "." + (type === "jpeg" ? "jpg" : type)));
  f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return "https://drive.google.com/thumbnail?id=" + f.getId() + "&sz=w800";
}

/* ---------- カードの引き継ぎ（引き継ぎ番号 = 匿名IDの最後の6文字） ----------
   スマホをなくした・データが消えたお客さんのカードを、記録タブから作り直す。
   スタッフ画面で番号を探し、お店が出したQRをお客さんの新しいスマホで読むと戻る。 */
function restore_(code) {
  // 見まちがえやすい文字（O と 0、I・L と 1）は同じものとして探す
  const norm = x => String(x || "").toUpperCase().replace(/[^0-9A-Z]/g, "").replace(/O/g, "0").replace(/[IL]/g, "1");
  code = norm(code);
  if (code.length !== 6) return { ok: false, error: "引き継ぎ番号は6文字です" };
  const data = logSheet_().getDataRange().getValues().slice(1);
  const H = {}; LOG_HEAD.forEach((h, i) => H[h] = i);
  const rows = data.filter(r => norm(String(r[H["匿名ID"]]).slice(-6)) === code);
  if (!rows.length) return { ok: false, error: "この番号の記録は見つかりませんでした" };
  // 同じ6文字の人がまれに2人いたら、最後に来た人
  const ids = {}; rows.forEach(r => { const id = String(r[H["匿名ID"]]); ids[id] = Math.max(ids[id] || 0, +new Date(r[H["日時"]])); });
  const id = Object.keys(ids).sort((a, b) => ids[b] - ids[a])[0];
  const mine = rows.filter(r => String(r[H["匿名ID"]]) === id).sort((a, b) => new Date(a[H["日時"]]) - new Date(b[H["日時"]]));
  if (mine.some(r => r[H["種類"]] === "delete")) return { ok: false, error: "このカードは「カードを消す」で消されています" };
  const stamps = [], redeemed = [], orders = {}, prof = {};
  const list = v => String(v || "").split("／").map(x => x.trim()).filter(String);
  mine.forEach(r => {
    const type = r[H["種類"]], t = +new Date(r[H["日時"]]);
    ["年代", "性別", "都道府県", "市区町村"].forEach((k, i) => { if (r[H[k]]) prof[["age", "gender", "pref", "city"][i]] = String(r[H[k]]); });
    if (type === "stamp") stamps.push({ t: t, loc: String(r[H["場所"]]), spot: String(r[H["出店場所"]] || ""), code: String(r[H["照合番号"]] || "") });
    else if (type === "fix") { const n = Number(r[H["何回目"]] || r[H["特典何回目"]] || 0); if (n > 0) for (let i = 0; i < n; i++) stamps.push({ t: t - (n - i) * 1000, loc: "", manual: true }); else if (n < 0) stamps.splice(stamps.length + n, -n); }
    else if (type === "redeem") redeemed.push({ t: t });
    else if (type === "order") {
      const items = [], qty = {};
      list(r[H["注文"]]).forEach(x => { const m = x.match(/^(.*)×(\d+)$/); if (m) { items.push(m[1]); qty[m[1]] = +m[2]; } else items.push(x); });
      const ratings = {}; list(r[H["好き度"]]).forEach(x => { const m = x.match(/^(.*)[:：](\d)$/); if (m) ratings[m[1]] = +m[2]; });
      orders[t] = { items: items, qty: qty, reasons: list(r[H["決め手"]]), with: String(r[H["誰と"]] || ""), scene: String(r[H["シーン"]] || ""), memo: String(r[H["感想"]] || ""), ratings: ratings, staff: r[H["注文の入力"]] === "お店", same: !!r[H["いつもの"]] };
    }
  });
  // 注文はスタンプと同じ時刻（何回目の来店か）でつなぐ
  stamps.forEach(s => { const k = Object.keys(orders).filter(x => Math.abs(x - s.t) < 2000)[0]; if (k) s.order = orders[k]; });
  return { ok: true, id: id, code: code, stamps: stamps, redeemed: redeemed, profile: Object.keys(prof).length ? prof : null,
    last: stamps.length ? Utilities.formatDate(new Date(stamps[stamps.length - 1].t), TZ, "yyyy/MM/dd HH:mm") : "" };
}
