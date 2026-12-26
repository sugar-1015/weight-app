/**
 * 体重記録アプリ サーバー（Google Apps Script）
 * データはこのスクリプトが入っているスプレッドシートに保存します。
 *
 * 設定は、スプレッドシートのメニュー「体重記録アプリ → 設定をはじめる・変更する」から行います。
 * 設定値はスクリプト プロパティに保存します（シートには書きません）。
 *   SALON_NAME       … サロン名
 *   ADMIN_PASSWORD   … 管理画面のパスワード（8文字以上）
 *   PAY_NOTE         … 利用停止中の会員に見せる支払い案内（振込先など。任意）
 *   PAY_URL          … 利用停止中の会員に案内する支払いページURL（任意）
 *   API_ID           … このスクリプトを公開したウェブアプリのID
 *   LINE_CHANNEL_ID  … LINEログインチャネルのチャネルID
 *   OLD_CHANNEL_IDS  … チャネルを変えたときの、前のチャネルID（前の会員用URLも使えるように）
 *   LIFF_ID          … 自動で登録した LIFF アプリのID
 *   LIFF_API_ID      … LIFF に登録済みのウェブアプリID（API_ID と違うときは登録し直しが必要）
 *   SESSION_SECRET / INSTALL_ID / SHEET_ID … 自動で作ります
 * チャネルシークレットは LIFF の登録に使うだけで、保存しません。
 */
const API_VERSION = 2;
const WEB_URL = "https://sugar-1015.github.io/weight-app/"; // 画面を公開している場所（全サロン共通）

const SHEET_MEMBERS = "会員";
const SHEET_RECORDS = "記録";
const M_COLS = ["LINEユーザーID", "名前", "アイコンURL", "開始体重", "目標体重", "ペース(%/月)", "開始日", "状態", "登録日時"];
const R_COLS = ["LINEユーザーID", "日付", "朝体重", "夜体重", "体脂肪率", "寝た時刻", "起きた時刻", "生理日", "便秘", "外食朝", "外食昼", "外食夜", "水分(L)", "夕食終わり", "更新日時"];
const MEMBER_TTL = 30 * 86400, ADMIN_TTL = 12 * 3600;

// ===== スプレッドシートのメニュー =====
function onOpen() {
  SpreadsheetApp.getUi().createMenu("体重記録アプリ")
    .addItem("設定をはじめる・変更する", "openSetup")
    .addToUi();
  // コピーした直後のシートに、次にすることを書いておく
  const ss = SpreadsheetApp.getActiveSpreadsheet(), first = ss.getSheets()[0];
  if (!ss.getSheetByName(SHEET_MEMBERS) && !first.getRange("A1").getValue()) {
    first.getRange("A1").setValue("上のメニュー「体重記録アプリ」→「設定をはじめる・変更する」を押してください（メニューが出るまで10秒ほどかかります）").setFontWeight("bold").setFontSize(14);
  }
}
function openSetup() {
  setup();
  const html = SETUP_HTML.replace("/*PASSWORD_STRENGTH*/", () => passwordStrength.toString());
  SpreadsheetApp.getUi().showModalDialog(HtmlService.createHtmlOutput(html).setWidth(660).setHeight(640), "体重記録アプリの設定");
}

// ===== 設定画面から呼ぶ処理 =====
const LIFF_API = "https://api.line.me/liff/v1/apps";
// 前の方法（?s=main）で始めたサロンのウェブアプリID。このサロンだけが ?s=main の LIFF を引き継ぐ
const OLD_STYLE_API_ID = "AKfycbx9GqriEDtxNjj7Rcp5iXITLj3z_nkvuK46S4EwnCrpvPUWQuOZjdCIIQAn_IICXJWq";
function setupState() {
  const p = PropertiesService.getScriptProperties().getProperties(), apiId = p.API_ID || "";
  return {
    salonName: p.SALON_NAME || "", hasPassword: !!p.ADMIN_PASSWORD, payNote: p.PAY_NOTE || "", payUrl: p.PAY_URL || "",
    editorUrl: "https://script.google.com/home/projects/" + ScriptApp.getScriptId() + "/edit",
    apiUrl: apiId ? execUrl(apiId) : "", channelId: p.LINE_CHANNEL_ID || "", hasMembers: rows(SHEET_MEMBERS).length > 0,
    salonDone: !!(p.SALON_NAME && p.ADMIN_PASSWORD), apiDone: !!apiId, lineDone: !!(p.LIFF_ID && apiId && p.LIFF_API_ID === apiId),
    memberUrl: p.LIFF_ID ? "https://liff.line.me/" + p.LIFF_ID : "", adminUrl: apiId ? WEB_URL + "admin/?a=" + apiId : "",
    consoleUrl: "https://developers.line.biz/console/" + (p.LINE_CHANNEL_ID ? "channel/" + p.LINE_CHANNEL_ID + "/basics" : ""),
  };
}
function saveSalon(f) {
  const props = PropertiesService.getScriptProperties();
  const name = String(f.salonName || "").trim(), pw = String(f.password || "").trim(), url = String(f.payUrl || "").trim();
  if (!name) throw new Error("サロン名を入力してください");
  if (!pw && !props.getProperty("ADMIN_PASSWORD")) throw new Error("管理画面のパスワードを決めてください");
  if (pw && pw.length < 8) throw new Error("パスワードは8文字以上にしてください");
  if (url && !/^https:\/\/\S+$/.test(url)) throw new Error("支払いページのURLは https:// から入力してください");
  props.setProperties({ SALON_NAME: name.slice(0, 60), PAY_NOTE: String(f.payNote || "").trim().slice(0, 1000), PAY_URL: url });
  if (pw) props.setProperty("ADMIN_PASSWORD", pw);
  return setupState();
}
const execUrl = id => "https://script.google.com/macros/s/" + id + "/exec";
// 貼り付けられたURLが、このシートのウェブアプリで、誰でも開ける状態かを確かめる
function saveApiUrl(input) {
  const url = String(input || "").trim(), m = url.match(/^https:\/\/script\.google\.com\/(?:a\/)?[^?#]*\/s\/([\w-]{20,200})\/(exec|dev)/);
  if (!m) throw new Error("URLの形が違います。「ウェブアプリ」の下に出る、https://script.google.com/ で始まり /exec で終わるURLを貼り付けてください");
  if (m[2] === "dev") throw new Error("これはテスト用のURLです。/exec で終わるURLを貼り付けてください");
  let j = null;
  try { j = JSON.parse(UrlFetchApp.fetch(execUrl(m[1]), { muteHttpExceptions: true }).getContentText()); } catch (_) {}
  if (!j || j.app !== "weight-app") throw new Error("公開したアプリを開けませんでした。「アクセスできるユーザー」が「全員」になっているか確認してください。直すときは「デプロイ」→「デプロイを管理」→ 鉛筆のマークから変えられます");
  if (!j.id) throw new Error("古いプログラムのまま公開されています。「デプロイ」→「デプロイを管理」→ 鉛筆のマーク →「新バージョン」で公開し直してください");
  if (j.id !== prop("INSTALL_ID")) throw new Error("別のスプレッドシートのURLのようです。このシートから開いた画面で公開したURLを貼り付けてください");
  PropertiesService.getScriptProperties().setProperty("API_ID", m[1]);
  return setupState();
}
// LINEログインチャネルに LIFF アプリを登録する（登録済みなら更新する）
function connectLine(channelId, secret) {
  const id = String(channelId || "").trim(), sec = String(secret || "").trim(), apiId = prop("API_ID");
  if (!apiId) throw new Error("先に「2 アプリを公開」を済ませてください");
  if (!/^\d{6,}$/.test(id)) throw new Error("チャネルIDは数字だけで入力してください");
  if (!/^[0-9a-f]{32}$/i.test(sec)) throw new Error("チャネルシークレットは32文字の英数字です。コピーし直してください");
  const tk = lineFetch("https://api.line.me/oauth2/v3/token", { method: "post", payload: { grant_type: "client_credentials", client_id: id, client_secret: sec } });
  if (tk.code >= 500) throw new Error("LINEが混み合っています。少し待ってからもう一度押してください");
  if (tk.code !== 200) throw new Error("チャネルIDかチャネルシークレットが違うようです。同じチャネルの画面からコピーし直してください");
  const call = (method, url, body) => lineFetch(url, Object.assign({ method, headers: { Authorization: "Bearer " + tk.body.access_token } }, body ? { contentType: "application/json", payload: JSON.stringify(body) } : {}));

  // 前に登録した LIFF があれば、それを使い続ける（リッチメニューのURLが変わらないように）
  const list = call("get", LIFF_API);
  if (list.code !== 200 && list.code !== 404) throw new Error("LINEに登録できませんでした。「LINEログイン」のチャネルか確認してください（番号 " + list.code + "）");
  const apps = (list.code === 200 && list.body.apps) || [], saved = prop("LIFF_ID");
  // 同じチャネルに他のサロンの LIFF があっても、このサロンのもの以外には触らない
  const isMine = u => u.split(/[?&]/).indexOf("a=" + apiId) > 0 || (apiId === OLD_STYLE_API_ID && u === WEB_URL + "?s=main");
  const old = apps.filter(a => a.liffId === saved)[0] || apps.filter(a => isMine(String(a.view && a.view.url)))[0];
  const app = l => ({ view: { type: "full", url: WEB_URL + "?a=" + apiId + (l ? "&l=" + l : "") }, description: "体重記録", scope: ["openid", "profile"], botPrompt: "normal" });
  let liffId = old && old.liffId;
  if (!liffId) {
    const r = call("post", LIFF_API, app(""));
    if (r.code === 400 && apps.length >= 30) throw new Error("このチャネルには、登録できる上限の30件がすでに入っています。新しいチャネルを作ってください");
    if (r.code !== 200 || !r.body.liffId) throw new Error("LINEに登録できませんでした。「LINEログイン」のチャネルか確認してください（番号 " + r.code + "）");
    liffId = r.body.liffId;
  }
  const up = call("put", LIFF_API + "/" + liffId, app(liffId));
  if (up.code !== 200) throw new Error("LINEへの登録が途中で止まりました。もう一度押してください（番号 " + up.code + "）");
  const before = prop("LINE_CHANNEL_ID"), olds = oldChannels().filter(c => c !== id);
  if (before && before !== id && olds.indexOf(before) < 0) olds.push(before);
  PropertiesService.getScriptProperties().setProperties({ LINE_CHANNEL_ID: id, OLD_CHANNEL_IDS: olds.join(","), LIFF_ID: liffId, LIFF_API_ID: apiId });
  return setupState();
}
const oldChannels = () => (prop("OLD_CHANNEL_IDS") || "").split(",").filter(Boolean);
function lineFetch(url, opt) {
  const res = UrlFetchApp.fetch(url, Object.assign({ muteHttpExceptions: true }, opt));
  let body = {}; try { body = JSON.parse(res.getContentText()); } catch (_) {}
  return { code: res.getResponseCode(), body };
}
// パスワードの強さを判定（目安）
function passwordStrength(v) {
  const lower = v.toLowerCase(), tips = [];
  const kinds = [/[a-z]/, /[A-Z]/, /\d/, /[^A-Za-z0-9]/].filter(r => r.test(v)).length;
  let score = 0;
  if (v.length >= 8) score++;
  if (v.length >= 12) score++;
  if (v.length >= 16) score++;
  score += Math.max(0, kinds - 1);
  const common = ["password", "passw0rd", "qwerty", "admin", "salon", "abc123", "123456", "111111", "letmein", "iloveyou"];
  if (common.some(w => lower.indexOf(w) >= 0)) { score -= 2; tips.push("よく使われる言葉（password、123456 など）が入っています"); }
  if (/(.)\1{2,}/.test(v)) { score--; tips.push("同じ文字が3回以上続いています"); }
  if (/(0123|1234|2345|3456|4567|5678|6789|abcd|bcde|cdef)/i.test(v)) { score--; tips.push("1234 や abcd のような並びがあります"); }
  if (/^\d+$/.test(v)) { score--; tips.push("数字だけです"); }
  if (v.length < 12) tips.push("12文字以上にするとさらに安全です");
  if (kinds < 3) tips.push("英大文字・小文字・数字・記号のうち3種類以上を混ぜると安全です");
  const label = score >= 5 ? "強い ◎" : score >= 3 ? "ふつう ○" : "弱い △";
  const detail = (score >= 5 ? "十分に安全なパスワードです。" : score >= 3 ? "使えますが、もう少し強くできます。" : "推測されやすいパスワードです。別のものをおすすめします。")
    + (tips.length ? "\n・" + tips.join("\n・") : "");
  return { score, label, detail };
}

// ===== 初期設定（シートの準備） =====
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet(), props = PropertiesService.getScriptProperties();
  // シートをコピーして作った場合に、コピー元の設定を引き継がない
  const from = props.getProperty("SHEET_ID");
  if (from && from !== ss.getId()) props.deleteAllProperties();
  props.setProperty("SHEET_ID", ss.getId());
  ss.setSpreadsheetTimeZone("Asia/Tokyo");
  [[SHEET_MEMBERS, M_COLS, ["A:C", "G:I"]], [SHEET_RECORDS, R_COLS, ["A:B", "F:G", "N:O"]]].forEach(([name, cols, textCols]) => {
    const sh = ss.getSheetByName(name) || ss.insertSheet(name);
    textCols.forEach(a1 => sh.getRange(a1).setNumberFormat("@")); // 日付・時刻・IDを文字列のまま保存
    sh.getRange(1, 1, 1, cols.length).setValues([cols]).setFontWeight("bold");
    sh.setFrozenRows(1);
  });
  const blank = ss.getSheetByName("シート1") || ss.getSheetByName("Sheet1");
  if (blank && ss.getSheets().length > 2) ss.deleteSheet(blank);
  ["SESSION_SECRET", "INSTALL_ID"].forEach(k => { if (!props.getProperty(k)) props.setProperty(k, Utilities.getUuid() + Utilities.getUuid()); });
}

// ===== 入口 =====
function doGet() {
  return out({ ok: true, app: "weight-app", version: API_VERSION, id: prop("INSTALL_ID") || "" });
}
function doPost(e) {
  let req;
  try { req = JSON.parse(e.postData.contents); } catch (_) { return out({ error: "リクエストが正しくありません", status: 400 }); }
  try {
    const fn = ACTIONS[req.action];
    if (!fn) return out({ error: "不明な操作です", status: 404 });
    return out(fn(req));
  } catch (err) {
    if (err && err.userMessage) return out({ error: err.userMessage, status: err.status || 400 });
    console.error(err);
    return out({ error: "サーバーでエラーが発生しました", status: 500 });
  }
}
function out(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
function fail(message, status) { const e = new Error(message); e.userMessage = message; e.status = status || 400; throw e; }

// ===== 署名付きトークン =====
const prop = k => PropertiesService.getScriptProperties().getProperty(k);
function b64(s) { return Utilities.base64EncodeWebSafe(s, Utilities.Charset.UTF_8).replace(/=+$/, ""); }
function unb64(s) { return Utilities.newBlob(Utilities.base64DecodeWebSafe(s + "===".slice((s.length + 3) % 4))).getDataAsString("UTF-8"); }
function hmac(s) {
  const secret = prop("SESSION_SECRET");
  if (!secret) fail("サロンの設定がまだ終わっていません", 500);
  return Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(s, secret)).replace(/=+$/, "");
}
function signToken(payload, ttl) {
  const body = b64(JSON.stringify(Object.assign({}, payload, { exp: Math.floor(Date.now() / 1000) + ttl })));
  return body + "." + hmac(body);
}
function readToken(token, role) {
  if (!token || typeof token !== "string") return null;
  const parts = token.split(".");
  if (parts.length !== 2 || !safeEqual(hmac(parts[0]), parts[1])) return null;
  let p; try { p = JSON.parse(unb64(parts[0])); } catch (_) { return null; }
  return p.role === role && p.exp > Date.now() / 1000 ? p : null;
}
function safeEqual(a, b) {
  const x = hmac("cmp:" + a), y = hmac("cmp:" + b);
  let d = x.length ^ y.length;
  for (let i = 0; i < Math.min(x.length, y.length); i++) d |= x.charCodeAt(i) ^ y.charCodeAt(i);
  return d === 0;
}

// ===== 入力チェック =====
const today = () => Utilities.formatDate(new Date(), "Asia/Tokyo", "yyyy-MM-dd");
const now = () => Utilities.formatDate(new Date(), "Asia/Tokyo", "yyyy-MM-dd HH:mm:ss");
const DATE_RE = /^\d{4}-\d{2}-\d{2}$/, TIME_RE = /^([01]\d|2[0-3]):[0-5]\d$/;
function num(v, lo, hi) {
  if (v === undefined || v === null || v === "") return "";
  const n = Number(v);
  if (!isFinite(n) || n < lo || n > hi) fail("数値の範囲が正しくありません");
  return Math.round(n * 10) / 10;
}
function time(v) {
  if (v === undefined || v === null || v === "") return "";
  if (!TIME_RE.test(v)) fail("時刻の形式が正しくありません");
  return v;
}
function goalInput(b) {
  const start = num(b.start, 20, 250), goal = num(b.goal, 20, 250), pace = Number(b.pace);
  if (start === "" || goal === "") fail("開始体重と目標体重を入力してください");
  if (goal >= start) fail("目標体重は開始体重より小さい値にしてください");
  if ([1, 2, 3, 4, 5].indexOf(pace) < 0) fail("ペースは1〜5%から選んでください");
  return { start, goal, pace };
}
const clean = s => String(s == null ? "" : s).slice(0, 200);

// ===== シート操作 =====
const book = () => SpreadsheetApp.getActiveSpreadsheet() || SpreadsheetApp.openById(prop("SHEET_ID"));
const sheet = name => book().getSheetByName(name) || fail("サロンの設定がまだ終わっていません", 500);
function rows(name) {
  const sh = sheet(name), n = sh.getLastRow();
  return n < 2 ? [] : sh.getRange(2, 1, n - 1, name === SHEET_MEMBERS ? M_COLS.length : R_COLS.length).getValues();
}
const str = v => (v === "" || v == null ? null : String(v));
const numOrNull = v => (v === "" || v == null ? null : Number(v));
function memberFrom(r) {
  return { id: String(r[0]), name: String(r[1]), picture: str(r[2]), start: Number(r[3]), goal: Number(r[4]), pace: Number(r[5]), startDate: String(r[6]), status: String(r[7]) || "active", createdAt: String(r[8]) };
}
function recordFrom(r) {
  const out = { date: String(r[1]), am: numOrNull(r[2]), pm: numOrNull(r[3]), fat: numOrNull(r[4]), sleep: str(r[5]), wake: str(r[6]),
    period: !!r[7], constipation: !!r[8], out: (r[9] || r[10] || r[11]) ? { b: !!r[9], l: !!r[10], d: !!r[11] } : null, water: numOrNull(r[12]), dinnerEnd: str(r[13]) };
  return out;
}
function findMember(id) {
  const all = rows(SHEET_MEMBERS);
  for (let i = 0; i < all.length; i++) if (String(all[i][0]) === id) return { row: i + 2, m: memberFrom(all[i]) };
  return null;
}
function recordsOf(id) {
  return rows(SHEET_RECORDS).filter(r => String(r[0]) === id).map(recordFrom).sort((a, b) => (a.date < b.date ? -1 : 1));
}
function withLock(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return fn(); } finally { lock.releaseLock(); }
}

// ===== LINE の本人確認 =====
function verifyLine(idToken) {
  for (const id of [prop("LINE_CHANNEL_ID") || ""].concat(oldChannels())) {
    const res = UrlFetchApp.fetch("https://api.line.me/oauth2/v2.1/verify", { method: "post", muteHttpExceptions: true, payload: { id_token: idToken, client_id: id } });
    if (res.getResponseCode() === 200) return JSON.parse(res.getContentText()); // { sub, name, picture, ... }
  }
  return null;
}
function memberSession(req) {
  const s = readToken(req.token, "member");
  if (!s) fail("ログインが必要です", 401);
  return s;
}
function activeMember(req) {
  const s = memberSession(req), f = findMember(s.sub);
  if (!f) fail("会員登録がまだです", 404);
  if (f.m.status !== "active") fail("利用が停止されています", 403);
  return f;
}
function adminSession(req) {
  if (!readToken(req.token, "admin")) fail("管理者ログインが必要です", 401);
}

// ===== 操作一覧 =====
const ACTIONS = {
  // 公開情報（サロン名など）
  config() { return { salonName: prop("SALON_NAME") || "", liffId: prop("LIFF_ID") || "", version: API_VERSION }; },

  // 会員：LINEのIDトークンを確認して、アプリ用のトークンを発行（30日）
  session(req) {
    if (!req.idToken) fail("idToken がありません");
    const line = verifyLine(String(req.idToken));
    if (!line || !line.sub) fail("LINEログインを確認できませんでした", 401);
    const f = findMember(line.sub);
    if (f) withLock(() => sheet(SHEET_MEMBERS).getRange(f.row, 2, 1, 2).setValues([[clean(line.name || ""), clean(line.picture || "")]]));
    return { token: signToken({ role: "member", sub: line.sub, name: line.name || "", picture: line.picture || null }, MEMBER_TTL) };
  },

  me(req) {
    const s = memberSession(req), f = findMember(s.sub);
    const base = { salonName: prop("SALON_NAME") || "", today: today() };
    if (!f) return Object.assign(base, { registered: false, profile: { name: s.name, picture: s.picture } });
    if (f.m.status !== "active") return Object.assign(base, { registered: true, stopped: true, payUrl: prop("PAY_URL") || "", payNote: prop("PAY_NOTE") || "", member: { name: f.m.name } });
    return Object.assign(base, { registered: true, stopped: false, member: f.m, records: recordsOf(s.sub) });
  },

  register(req) {
    const s = memberSession(req), g = goalInput(req), d = today();
    return withLock(() => {
      if (findMember(s.sub)) fail("すでに登録されています", 409);
      sheet(SHEET_MEMBERS).appendRow([s.sub, clean(s.name), clean(s.picture || ""), g.start, g.goal, g.pace, d, "active", now()]);
      sheet(SHEET_RECORDS).appendRow([s.sub, d, g.start, "", "", "", "", "", "", "", "", "", "", "", now()]);
      return { ok: true };
    });
  },

  goal(req) {
    const f = activeMember(req), g = goalInput(req);
    withLock(() => sheet(SHEET_MEMBERS).getRange(f.row, 4, 1, 3).setValues([[g.start, g.goal, g.pace]]));
    return { ok: true };
  },

  saveRecord(req) {
    const f = activeMember(req), date = String(req.date || "");
    if (!DATE_RE.test(date) || date > today()) fail("日付が正しくありません");
    const o = req.out || {};
    const row = [f.m.id, date, num(req.am, 20, 250), num(req.pm, 20, 250), num(req.fat, 3, 70), time(req.sleep), time(req.wake),
      req.period ? 1 : "", req.constipation ? 1 : "", o.b ? 1 : "", o.l ? 1 : "", o.d ? 1 : "", num(req.water, 0, 10), time(req.dinnerEnd), now()];
    if (row.slice(2, 14).every(v => v === "")) fail("どれか1つ以上入力してください");
    return withLock(() => {
      const sh = sheet(SHEET_RECORDS), all = rows(SHEET_RECORDS);
      for (let i = 0; i < all.length; i++) if (String(all[i][0]) === f.m.id && String(all[i][1]) === date) {
        sh.getRange(i + 2, 1, 1, row.length).setValues([row]); return { ok: true };
      }
      sh.appendRow(row); return { ok: true };
    });
  },

  deleteRecord(req) {
    const f = activeMember(req), date = String(req.date || "");
    return withLock(() => {
      const sh = sheet(SHEET_RECORDS), all = rows(SHEET_RECORDS);
      for (let i = all.length - 1; i >= 0; i--) if (String(all[i][0]) === f.m.id && String(all[i][1]) === date) sh.deleteRow(i + 2);
      return { ok: true };
    });
  },

  // 管理者：パスワード確認（10回失敗で15分ロック）
  adminLogin(req) {
    const cache = CacheService.getScriptCache(), fails = Number(cache.get("admin_fail") || 0);
    if (fails >= 10) fail("ログインの失敗が続いたため、15分間ロックしています", 429);
    const pw = prop("ADMIN_PASSWORD");
    if (!pw) fail("サロンの設定がまだ終わっていません", 500);
    if (!req.password || !safeEqual(String(req.password), pw)) {
      cache.put("admin_fail", String(fails + 1), 900);
      Utilities.sleep(800);
      fail("パスワードが違います", 401);
    }
    cache.remove("admin_fail");
    return { token: signToken({ role: "admin" }, ADMIN_TTL) };
  },

  adminMembers(req) {
    adminSession(req);
    const last = {}, latest = {};
    rows(SHEET_RECORDS).forEach(r => {
      const id = String(r[0]), d = String(r[1]);
      if (!last[id] || d > last[id]) last[id] = d;
      if (r[2] !== "" && (!latest[id] || d > latest[id].date)) latest[id] = { date: d, w: Number(r[2]) };
    });
    const members = rows(SHEET_MEMBERS).map(memberFrom).map(m => Object.assign(m, { lastInput: last[m.id] || null, latest: latest[m.id] || null }));
    return { today: today(), salonName: prop("SALON_NAME") || "", members };
  },

  adminMember(req) {
    adminSession(req);
    const f = findMember(String(req.id || ""));
    if (!f) fail("会員が見つかりません", 404);
    return { today: today(), member: f.m, records: recordsOf(f.m.id) };
  },

  adminStatus(req) {
    adminSession(req);
    if (["active", "stopped"].indexOf(req.status) < 0) fail("状態が正しくありません");
    return withLock(() => {
      const f = findMember(String(req.id || ""));
      if (!f) fail("会員が見つかりません", 404);
      sheet(SHEET_MEMBERS).getRange(f.row, 8).setValue(req.status);
      return { ok: true };
    });
  },

  adminCsv(req) {
    adminSession(req);
    const id = req.id ? String(req.id) : null;
    const ms = {}; rows(SHEET_MEMBERS).map(memberFrom).forEach(m => (ms[m.id] = m));
    const head = ["会員名", "LINEユーザーID", "状態", "開始日", "開始体重", "目標体重", "ペース(%/月)", "日付", "朝体重", "夜体重", "体脂肪率", "寝た時刻", "起きた時刻", "生理日", "便秘", "外食朝", "外食昼", "外食夜", "水分(L)", "夕食終わり"];
    const q = v => { const s = v == null ? "" : String(v); return /[",\r\n]/.test(s) ? '"' + s.replace(/"/g, '""') + '"' : s; };
    const lines = rows(SHEET_RECORDS).filter(r => ms[String(r[0])] && (!id || String(r[0]) === id))
      .map(r => { const m = ms[String(r[0])]; return [m.name, m.id, m.status === "active" ? "利用中" : "利用停止", m.startDate, m.start, m.goal, m.pace].concat(r.slice(1, 14)); })
      .sort((a, b) => (a[0] + a[7] < b[0] + b[7] ? -1 : 1));
    return { filename: "weight_" + (id ? "member" : "all") + "_" + today() + ".csv", csv: "﻿" + [head].concat(lines).map(l => l.map(q).join(",")).join("\r\n") };
  },
};


// ===== 設定画面（スプレッドシートの上に開く） =====
const SETUP_HTML = String.raw`<!DOCTYPE html>
<html lang="ja"><head><meta charset="UTF-8"><base target="_blank">
<style>
*{box-sizing:border-box}
body{margin:0;padding:4px 6px 24px;font:15px/1.7 "Hiragino Sans","Noto Sans JP",Meiryo,sans-serif;color:#1e2a22}
.tabs{display:flex;gap:6px;margin:0 0 18px;padding:0;list-style:none}
.tabs button{width:100%;min-height:44px;border:1px solid #dfe8e2;background:#f4f8f5;border-radius:10px;font:inherit;font-size:13px;line-height:1.3;font-weight:700;color:#1e2a22;cursor:pointer}
.tabs li{flex:1}
.tabs button[aria-current=step]{background:#1e2a22;color:#fff;border-color:#1e2a22}
.tabs button:disabled{color:#66756b;cursor:default}
.tabs .ok::before{content:"✓ ";color:#04994a}.tabs button[aria-current=step].ok::before{color:#3fdc84}
h2{font-size:19px;margin:0 0 4px}
p{margin:6px 0}.muted{color:#66756b;font-size:13px}
label{display:block;font-weight:700;margin:14px 0 4px}label small{font-weight:400;color:#66756b}
input,textarea{width:100%;font:inherit;padding:9px 11px;border:1px solid #c5d2c9;border-radius:8px}
textarea{min-height:76px;resize:vertical}
.main{margin-top:18px;min-height:46px;padding:0 22px;border:0;border-radius:10px;background:#04803e;color:#fff;font:inherit;font-weight:700;cursor:pointer}
.main:disabled{opacity:.55;cursor:default}
.open{display:inline-block;padding:6px 14px;border:1px solid #04803e;border-radius:8px;color:#04803e;font-weight:700;text-decoration:none}
button:focus-visible,a:focus-visible,input:focus-visible,textarea:focus-visible{outline:3px solid #ff8a3d;outline-offset:2px}
ol{padding-left:1.5em;margin:10px 0}li{margin:5px 0}.tabs li{margin:0}
.err{color:#b52a2a;font-weight:700;min-height:1.7em;margin:10px 0 0}
.copy{display:flex;gap:6px}.copy button{white-space:nowrap;border:1px solid #c5d2c9;border-radius:8px;background:#fff;font:inherit;font-size:13px;font-weight:700;padding:0 14px;cursor:pointer}
[hidden]{display:none!important}
</style></head><body>
<ol class="tabs" id="tabs">
<li><button type="button" data-s="1">1 サロン情報</button></li><li><button type="button" data-s="2">2 アプリを公開</button></li>
<li><button type="button" data-s="3">3 LINEとつなぐ</button></li><li><button type="button" data-s="4">4 仕上げ</button></li></ol>
<p id="loading">読み込み中…</p>

<form id="s1" hidden>
<h2>サロン情報</h2>
<label for="name">サロン名</label><input id="name" maxlength="60" autocomplete="off">
<label for="pw">管理画面のパスワード <small id="pwHint">8文字以上</small></label><input id="pw" type="password" autocomplete="new-password">
<p class="muted" id="strength" style="white-space:pre-line"></p>
<label for="note">お支払いの案内 <small>任意。利用停止にした会員に見せます</small></label><textarea id="note" maxlength="1000" placeholder="例：〇〇銀行 〇〇支店 普通 1234567 へお振込みください"></textarea>
<label for="pay">支払いページのURL <small>任意。カード決済のページなどがある場合</small></label><input id="pay" type="url" placeholder="https://" autocomplete="off">
<button class="main" type="submit">保存して次へ</button>
</form>

<form id="s2" hidden>
<h2>アプリを公開</h2>
<p>会員のスマホから記録を保存できるようにします。</p>
<p><a class="open" id="editor">公開の画面を開く</a></p>
<ol>
<li>右上の青い「<b>デプロイ</b>」→「<b>新しいデプロイ</b>」</li>
<li>左上の歯車のマーク →「<b>ウェブアプリ</b>」</li>
<li>「次のユーザーとして実行」は<b>自分</b>、「アクセスできるユーザー」は<b>全員</b>を選び、「<b>デプロイ</b>」</li>
<li>「ウェブアプリ」の下に出るURLの「<b>コピー</b>」を押し、ここに貼り付ける</li>
</ol>
<p class="muted">「全員」にしても、記録を見られるのはLINEでログインした本人と、管理画面のパスワードを知っている人だけです。</p>
<label for="api">ウェブアプリのURL</label><input id="api" autocomplete="off" placeholder="https://script.google.com/macros/s/…/exec">
<button class="main" type="submit">確認して次へ</button>
</form>

<form id="s3" hidden>
<h2>LINEとつなぐ</h2>
<p><a class="open" id="console">LINE Developersを開く</a></p>
<ol>
<li>サロンの公式アカウントを管理しているLINEアカウントでログインする</li>
<li>公式アカウントと同じ<b>プロバイダー</b>を選ぶ（なければ「作成」）</li>
<li>「<b>新規チャネル作成</b>」→「<b>LINEログイン</b>」。チャネル名は「体重記録」など（「LINE」の文字は使えません）、アプリタイプは「<b>ウェブアプリ</b>」</li>
<li>できたチャネルの「<b>チャネル基本設定</b>」から、次の2つをコピーして貼り付ける</li>
</ol>
<p class="muted">複数のサロンで1つのチャネルを使うときは、同じチャネルIDとチャネルシークレットを入れます。サロンごとに別の会員用URLができます。</p>
<label for="cid">チャネルID</label><input id="cid" inputmode="numeric" autocomplete="off">
<label for="sec">チャネルシークレット <small>登録に使うだけで、保存しません</small></label><input id="sec" type="password" autocomplete="off">
<button class="main" type="submit">LINEにアプリを登録する</button>
</form>

<div id="s4" hidden>
<h2>あと2つで使えます</h2>
<ol>
<li><a id="channel">LINEのチャネルの画面</a>を開き、上の「<b>開発中</b>」を押して「<b>公開</b>」にする<br><span class="muted">公開にしないと、会員がログインできません。同じ画面の「リンクされたLINE公式アカウント」でサロンの公式アカウントを選ぶと、友だち追加も案内できます。複数のサロンで1つのチャネルを使うときは、他のサロンの会員にも案内が出るので、リンクしないでください。</span></li>
<li><a href="https://manager.line.biz/">LINE公式アカウントの管理画面</a>の「<b>リッチメニュー</b>」で、ボタンの「リンク」に会員用のURLを入れる</li>
</ol>
<label for="mu">会員用のURL</label><div class="copy"><input id="mu" readonly><button type="button" data-copy="mu">コピー</button></div>
<label for="au">管理画面のURL <small>サロンの方だけが使います</small></label><div class="copy"><input id="au" readonly><button type="button" data-copy="au">コピー</button></div>
<p><a class="open" id="adminOpen">管理画面を開く</a></p>
<p class="muted">確認のしかた：会員用のURLを自分のLINEのトークに送って開き、体重を登録します。管理画面の一覧に自分の名前が出れば完了です。</p>
</div>
<p class="err" id="err" role="alert"></p>

<script>
/*PASSWORD_STRENGTH*/
var $ = function (id) { return document.getElementById(id); }, S = null, step = 1, okWeak = "", okChannel = "";
function run(fn, args, done, btn) {
  $("err").textContent = "";
  var label = btn && btn.textContent; if (btn) { btn.disabled = true; btn.textContent = "確認中…"; }
  var back = function () { if (btn) { btn.disabled = false; btn.textContent = label; } };
  var r = google.script.run.withSuccessHandler(function (x) { back(); done(x); }).withFailureHandler(function (e) { back(); $("err").textContent = String(e.message || e).replace(/^(Error|Exception): /, ""); });
  r[fn].apply(r, args);
}
function canOpen(n) { return n === 1 || (n === 2 && S.salonDone) || (n === 3 && S.salonDone && S.apiDone) || (n === 4 && S.salonDone && S.lineDone); }
function show(n) {
  step = n; $("err").textContent = "";
  [1, 2, 3, 4].forEach(function (i) { $("s" + i).hidden = i !== n; });
  var done = { 1: S.salonDone, 2: S.apiDone, 3: S.lineDone };
  document.querySelectorAll("#tabs button").forEach(function (b) {
    var i = Number(b.dataset.s); b.disabled = !canOpen(i); b.className = done[i] ? "ok" : "";
    if (i === n) b.setAttribute("aria-current", "step"); else b.removeAttribute("aria-current");
  });
}
function fill(s) {
  S = s; okWeak = "";
  $("name").value = s.salonName; $("note").value = s.payNote; $("pay").value = s.payUrl; $("pw").value = ""; $("strength").textContent = "";
  $("pwHint").textContent = s.hasPassword ? "設定済み。変えるときだけ入力" : "8文字以上";
  $("editor").href = s.editorUrl; $("api").value = s.apiUrl;
  $("console").href = $("channel").href = s.consoleUrl; $("cid").value = s.channelId; $("sec").value = "";
  $("mu").value = s.memberUrl; $("au").value = s.adminUrl; $("adminOpen").href = s.adminUrl;
}
document.querySelectorAll("#tabs button").forEach(function (b) { b.onclick = function () { show(Number(b.dataset.s)); }; });
$("pw").oninput = function () {
  okWeak = ""; $("err").textContent = ""; $("s1").querySelector(".main").textContent = "保存して次へ";
  var v = $("pw").value.trim(); if (!v) { $("strength").textContent = ""; return; }
  var r = passwordStrength(v); $("strength").textContent = "強さ：" + r.label + "\n" + r.detail;
};
$("s1").onsubmit = function (e) {
  e.preventDefault(); var v = $("pw").value.trim(), btn = $("s1").querySelector(".main");
  if (v.length >= 8 && okWeak !== v && passwordStrength(v).score < 5) {
    okWeak = v; btn.textContent = "このパスワードで保存する";
    $("err").textContent = "もっと強いパスワードにできます。このままでよければ、もう一度ボタンを押してください。"; return;
  }
  run("saveSalon", [{ salonName: $("name").value, password: v, payNote: $("note").value, payUrl: $("pay").value }], function (s) { btn.textContent = "保存して次へ"; fill(s); show(s.apiDone ? (s.lineDone ? 4 : 3) : 2); }, btn);
};
$("s2").onsubmit = function (e) { e.preventDefault(); run("saveApiUrl", [$("api").value], function (s) { fill(s); show(s.lineDone ? 4 : 3); }, $("s2").querySelector(".main")); };
$("s3").onsubmit = function (e) {
  e.preventDefault(); var c = $("cid").value.trim();
  if (S.hasMembers && S.channelId && c !== S.channelId && okChannel !== c) {
    okChannel = c; $("err").textContent = "チャネルを変えると、会員用のURLが新しくなります。新しいチャネルは、必ず前と同じプロバイダーの中に作ってください。違うと、会員が別の人として扱われ、これまでの記録が出なくなります。確認できたら、もう一度ボタンを押してください。"; return;
  }
  run("connectLine", [$("cid").value, $("sec").value], function (s) { fill(s); show(4); }, $("s3").querySelector(".main"));
};
document.querySelectorAll("[data-copy]").forEach(function (b) { b.onclick = function () { $(b.dataset.copy).select(); document.execCommand("copy"); b.textContent = "コピーしました"; setTimeout(function () { b.textContent = "コピー"; }, 1500); }; });
run("setupState", [], function (s) { $("loading").hidden = true; fill(s); show(!s.salonDone ? 1 : !s.apiDone ? 2 : !s.lineDone ? 3 : 4); });
</script></body></html>
`;
