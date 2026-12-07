/**
 * 体重記録アプリ サーバー（Google Apps Script）
 * データはこのスクリプトが入っているスプレッドシートに保存します。
 *
 * サロンの方は、スプレッドシートのメニュー「体重記録アプリ → 初期設定」から設定してください。
 * 設定値はスクリプト プロパティに保存します（シートには書きません）。
 *   SALON_NAME       … サロン名
 *   ADMIN_PASSWORD   … 管理画面のパスワード（8文字以上）
 *   LINE_CHANNEL_ID  … LINEログインチャネルのチャネルID
 *   PAY_URL          … 利用停止中の会員に案内する支払いページURL
 *   SESSION_SECRET   … 自動で作ります（変更すると全員が再ログインになります）
 */
const API_VERSION = 1;

const SHEET_MEMBERS = "会員";
const SHEET_RECORDS = "記録";
const M_COLS = ["LINEユーザーID", "名前", "アイコンURL", "開始体重", "目標体重", "ペース(%/月)", "開始日", "状態", "登録日時"];
const R_COLS = ["LINEユーザーID", "日付", "朝体重", "夜体重", "体脂肪率", "寝た時刻", "起きた時刻", "生理日", "便秘", "外食朝", "外食昼", "外食夜", "水分(L)", "夕食終わり", "更新日時"];
const MEMBER_TTL = 30 * 86400, ADMIN_TTL = 12 * 3600;

// ===== スプレッドシートのメニュー =====
function onOpen() {
  SpreadsheetApp.getUi().createMenu("体重記録アプリ")
    .addItem("初期設定（サロン名・パスワードなど）", "setupWizard")
    .addItem("設定の確認", "showSettings")
    .addToUi();
}
function setupWizard() {
  const ui = SpreadsheetApp.getUi(), props = PropertiesService.getScriptProperties();
  const ask = (title, msg, key, check) => {
    while (true) {
      const cur = props.getProperty(key);
      const r = ui.prompt(title, msg + (cur && key !== "ADMIN_PASSWORD" ? "\n（現在：" + cur + "。空欄のままOKで変更しません）" : cur ? "\n（設定済み。空欄のままOKで変更しません）" : ""), ui.ButtonSet.OK_CANCEL);
      if (r.getSelectedButton() !== ui.Button.OK) return false;
      const v = r.getResponseText().trim();
      if (!v && cur) return true;
      const e = check(v);
      if (!e) { props.setProperty(key, v); return true; }
      ui.alert(e);
    }
  };
  setup();
  const steps = [
    ["1/4 サロン名", "会員画面と管理画面に表示するサロン名", "SALON_NAME", v => (v ? "" : "サロン名を入力してください")],
    ["2/4 管理画面のパスワード", "8文字以上。英字・数字・記号を混ぜると強くなります", "ADMIN_PASSWORD", v => {
      if (v.length < 8) return "8文字以上で入力してください";
      const st = passwordStrength(v);
      const r = ui.alert("パスワードの強さ：" + st.label, st.detail + "\n\nこのパスワードで設定しますか？", ui.ButtonSet.YES_NO);
      return r === ui.Button.YES ? "" : "別のパスワードを入力してください";
    }],
    ["3/4 LINEのチャネルID", "LINE Developers の「チャネル基本設定」にある数字", "LINE_CHANNEL_ID", v => (/^\d{6,}$/.test(v) ? "" : "数字だけで入力してください")],
    ["4/4 支払いページのURL", "利用停止中の会員に案内するページ（https:// から）", "PAY_URL", v => (/^https:\/\//.test(v) ? "" : "https:// から始まるURLを入力してください")],
  ];
  for (const s of steps) if (!ask(s[0], s[1], s[2], s[3])) { ui.alert("設定を中断しました。もう一度メニューから実行できます。"); return; }
  ui.alert("設定が完了しました。\n次は「デプロイ → 新しいデプロイ」でウェブアプリとして公開してください（手順書を参照）。");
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
function showSettings() {
  const p = PropertiesService.getScriptProperties();
  const line = k => k + "：" + (p.getProperty(k) ? (k === "ADMIN_PASSWORD" ? "設定済み" : p.getProperty(k)) : "未設定");
  SpreadsheetApp.getUi().alert(["SALON_NAME", "ADMIN_PASSWORD", "LINE_CHANNEL_ID", "PAY_URL"].map(line).join("\n") + "\nAPIバージョン：" + API_VERSION);
}

// ===== 初期設定（シートの準備） =====
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  ss.setSpreadsheetTimeZone("Asia/Tokyo");
  [[SHEET_MEMBERS, M_COLS, ["A:C", "G:I"]], [SHEET_RECORDS, R_COLS, ["A:B", "F:G", "N:O"]]].forEach(([name, cols, textCols]) => {
    const sh = ss.getSheetByName(name) || ss.insertSheet(name);
    textCols.forEach(a1 => sh.getRange(a1).setNumberFormat("@")); // 日付・時刻・IDを文字列のまま保存
    sh.getRange(1, 1, 1, cols.length).setValues([cols]).setFontWeight("bold");
    sh.setFrozenRows(1);
  });
  const blank = ss.getSheetByName("シート1") || ss.getSheetByName("Sheet1");
  if (blank && ss.getSheets().length > 2) ss.deleteSheet(blank);
  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty("SESSION_SECRET")) props.setProperty("SESSION_SECRET", Utilities.getUuid() + Utilities.getUuid());
  const missing = ["SALON_NAME", "ADMIN_PASSWORD", "LINE_CHANNEL_ID"].filter(k => !props.getProperty(k));
  Logger.log(missing.length ? "まだ設定されていない項目: " + missing.join(", ") : "設定は完了しています");
}

// ===== 入口 =====
function doGet() {
  return out({ ok: true, app: "weight-app", version: API_VERSION });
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
  if (!secret) fail("setup が未実行です", 500);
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
const sheet = name => SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name) || fail("setup が未実行です", 500);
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
  const res = UrlFetchApp.fetch("https://api.line.me/oauth2/v2.1/verify", {
    method: "post", muteHttpExceptions: true,
    payload: { id_token: idToken, client_id: prop("LINE_CHANNEL_ID") || "" },
  });
  if (res.getResponseCode() !== 200) return null;
  return JSON.parse(res.getContentText()); // { sub, name, picture, ... }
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
  config() { return { salonName: prop("SALON_NAME") || "", version: API_VERSION }; },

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
    if (f.m.status !== "active") return Object.assign(base, { registered: true, stopped: true, payUrl: prop("PAY_URL") || "", member: { name: f.m.name } });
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
    if (!pw) fail("ADMIN_PASSWORD が未設定です", 500);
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
