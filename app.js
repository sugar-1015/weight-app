// 会員画面（LIFF）
{
const app = $("app");
const TOKEN_KEY = "wa_token_" + (window.APP_CONFIG?.KEY || "");
let token = null, cfg = null;
// リッチメニューの「AI相談」ボタンから開いたとき（会員用URLの後ろに ?page=ai）
let openAi = (q => q.get("page") === "ai" || new URLSearchParams((q.get("liff.state") || "").split("?")[1] || "").get("page") === "ai")(new URLSearchParams(location.search));

const fail = msg => { app.innerHTML = `<div class="loading"><p class="up">${esc(msg)}</p><button class="btn sub small" id="retry">もう一度読み込む</button></div>`; $("retry").onclick = () => location.reload(); };

// LINEログイン → サーバーでIDトークンを検証 → アプリ用トークンを受け取る
async function login(){
  cfg = window.APP_CONFIG;
  if (!cfg) throw new Error("サロンが指定されていません。サロンから届いたリンクを開いてください");
  const devName = new URLSearchParams(location.search).get("dev");
  if (cfg.DEV && devName) { // 手元の動作確認専用（本番の config.js には DEV を書かない）
    token = (await api("session", { idToken: "dev:" + devName })).token;
    return;
  }
  if (!cfg.LIFF_ID) cfg.LIFF_ID = (await api("config")).liffId;
  await liff.init({ liffId: cfg.LIFF_ID });
  if (!liff.isLoggedIn()) { liff.login({ redirectUri: location.href }); return new Promise(() => {}); }
  const saved = localStorage.getItem(TOKEN_KEY);
  // 端末に保存したトークンが、今ログインしているLINEユーザーのものか確認
  const sub = liff.getDecodedIDToken()?.sub;
  let savedSub = null; try { savedSub = JSON.parse(atob(saved.split(".")[0].replace(/-/g, "+").replace(/_/g, "/"))).sub; } catch {}
  if (saved && sub && savedSub === sub) { token = saved; return; }
  localStorage.removeItem(TOKEN_KEY);
  try {
    token = (await api("session", { idToken: liff.getIDToken() })).token;
    localStorage.setItem(TOKEN_KEY, token);
  } catch (e) {
    // IDトークンの期限切れなど：一度だけ再ログイン
    if (!sessionStorage.getItem("wa_relogin")) { sessionStorage.setItem("wa_relogin", "1"); liff.logout(); liff.login({ redirectUri: location.href }); return new Promise(() => {}); }
    throw e;
  }
  sessionStorage.removeItem("wa_relogin");
}

async function call(action, data){
  try { return await api(action, data, token); }
  catch (e) {
    if (e.status === 401 && localStorage.getItem(TOKEN_KEY)) { localStorage.removeItem(TOKEN_KEY); location.reload(); return new Promise(() => {}); }
    if (e.status === 403) { await load(); return new Promise(() => {}); }
    throw e;
  }
}

async function load(){
  const me = await call("me");
  setToday(me.today);
  if (me.salonName) { window.APP_CONFIG.SALON_NAME = me.salonName; document.title = me.salonName + " 体重記録"; }
  if (!me.registered) return renderRegister(me.profile);
  if (me.stopped) return renderStopped(me);
  const m = { ...toMember(me.member), records: toMap(me.records), ai: me.ai === true, aiPhoto: me.aiPhoto === true };
  if (openAi) { openAi = false; if (m.ai) return renderChat(m); toast("相談は、いま使えません"); }
  renderHome(m);
}

function renderRegister(p){
  let pace = 3;
  app.innerHTML = `<div>
    <p style="font-size:20px;font-weight:800;margin:0">はじめまして、${esc(p.name)}さん</p>
    <p class="muted" style="margin:2px 0 6px">最初に目標を登録しましょう</p>
    <div class="row"><div><label for="st">開始体重（kg）</label><input id="st" type="number" inputmode="decimal" step="0.1" min="20" max="250" placeholder="例 60.0"></div>
    <div><label for="gl">目標体重（kg）</label><input id="gl" type="number" inputmode="decimal" step="0.1" min="20" max="250" placeholder="例 54.0"></div></div>
    <label>1ヶ月に減らすペース</label>${paceButtons(pace)}
    <p class="muted" id="prev" style="min-height:2.8em;margin:8px 0 0"></p>
    <p class="up" id="err" style="font-size:14px;min-height:1.4em;margin:0"></p>
    <button class="btn" id="reg">登録してはじめる</button></div>`;
  const preview = () => {
    const s = parseFloat($("st").value), g = parseFloat($("gl").value);
    if (!(s > 0 && g > 0 && g < s)) { $("prev").textContent = "開始体重と目標体重を入れると、達成の目安が表示されます。"; return; }
    const m = { start: s, goal: g, pace, startDate: TODAY }, d = parse(reachDate(m));
    $("prev").textContent = `${pace}%ペースなら1ヶ月後 ${kg(targetAt(m, ymd(addDays(parse(TODAY), 30))))}kg、目標達成は ${d.getFullYear()}年${d.getMonth()+1}月${d.getDate()}日ごろの予定です。`;
  };
  bindPace(app, v => { pace = v; preview(); });
  $("st").oninput = $("gl").oninput = preview; preview();
  $("reg").onclick = async () => {
    $("reg").disabled = true;
    try { await call("register", { start: $("st").value, goal: $("gl").value, pace }); toast("登録しました"); await load(); }
    catch (e) { $("err").textContent = e.message; $("reg").disabled = false; }
  };
}

function renderStopped(me){
  const url = /^https:\/\//.test(me.payUrl || "") ? me.payUrl : "";
  app.innerHTML = `<div class="stopbox">
    <div class="ic">!</div>
    <p style="font-size:20px;font-weight:800;margin:0">システムの利用が<br>停止されています</p>
    <p class="muted" style="font-size:14px;margin:10px 0 18px">お支払いの確認ができ次第、サロンにて利用を再開いたします。${url ? "下のボタンからお支払いページへお進みください。" : ""}</p>
    ${me.payNote ? `<div class="box" style="text-align:left;white-space:pre-line;overflow-wrap:anywhere;margin-bottom:18px">${esc(me.payNote)}</div>` : ""}
    ${url ? `<a class="btn" href="${esc(url)}" target="_blank" rel="noopener">お支払いページへ</a>` : ""}
    <p class="muted" style="margin-top:14px">ご不明な点はサロンまでお問い合わせください。</p></div>`;
}

const chip = (id, t, on) => `<label class="chip" for="${id}"><input type="checkbox" id="${id}"${on ? " checked" : ""}><span>${t}</span></label>`;
let range = 30, editDate = null;
function renderHome(m, focusForm){
  const ed = editDate || TODAY, isToday = ed === TODAY;
  const last = latest(m), diff = last ? last.w - m.start : 0;
  const tr = m.records[ed] || {}, has = !!m.records[ed];
  const r = reachDate(m);
  app.innerHTML = `
    <div><p style="font-size:13px;margin:0" class="muted">${esc(window.APP_CONFIG.SALON_NAME || "")}　${esc(m.name)}さん</p>
      <p style="margin:0;font-weight:800;font-size:18px">目標 ${kg(m.goal)}kg・月${m.pace}%ペース</p></div>
    ${m.ai ? `<button type="button" class="btn sub" id="aiOpen">相談する</button>` : ""}
    <div class="box stats">
      <div><small>開始体重</small><b>${kg(m.start)}</b><small>${md(m.startDate)}</small></div>
      <div><small>最新の朝体重</small><b class="big">${kg(last?.w)}</b><small>${last ? md(last.date) : ""}</small></div>
      <div><small>開始からの変化</small><b class="${diff<=0?"down":"up"}">${diff>0?"+":""}${diff.toFixed(1)}</b><small>${(diff/m.start*100).toFixed(1)}%</small></div>
    </div>
    <form class="box" id="form" novalidate>
      <div class="ghd"><h3 style="margin:0">${isToday ? "今日の記録" : "過去の記録を" + (has ? "修正" : "入力")}</h3>
        ${isToday ? "" : `<button type="button" class="btn sub small" id="backToday">今日に戻る</button>`}</div>
      <label for="f-date">日付</label><input id="f-date" type="date" value="${ed}" max="${TODAY}">
      <p class="muted" style="margin:6px 0 0">${ed >= m.startDate ? `目標ラインでは ${md(ed)} の朝 <b>${kg(targetAt(m, ed))}kg</b>` : "開始日より前の日付です"}</p>
      <div class="row"><div><label for="f-am">朝の体重（kg）</label><input id="f-am" type="number" inputmode="decimal" step="0.1" min="20" max="250" placeholder="${kg(last?.w ?? m.start)}" value="${tr.am ?? ""}"></div>
      <div><label for="f-pm">夜の体重（kg）</label><input id="f-pm" type="number" inputmode="decimal" step="0.1" min="20" max="250" value="${tr.pm ?? ""}"></div></div>
      <div class="row"><div><label for="f-fat">体脂肪率（%）</label><input id="f-fat" type="number" inputmode="decimal" step="0.1" min="3" max="70" value="${tr.fat ?? ""}"></div>
      <div><label for="f-water">水分（L）</label><input id="f-water" type="number" inputmode="decimal" step="0.1" min="0" max="10" value="${tr.water ?? ""}"></div></div>
      <div class="row"><div><label for="f-sleep">寝た時刻</label><input id="f-sleep" type="time" value="${tr.sleep ?? ""}"></div>
      <div><label for="f-wake">起きた時刻</label><input id="f-wake" type="time" value="${tr.wake ?? ""}"></div></div>
      <p class="muted" id="sl" style="margin:4px 0 0;min-height:1.4em"></p>
      <label for="f-dinner">夕食の食べ終わり時刻</label><input id="f-dinner" type="time" value="${tr.dinnerEnd ?? ""}">
      <label>体調</label><div class="chips">${chip("f-period","生理日",tr.period)}${chip("f-const","便秘",tr.constipation)}</div>
      <label>外食</label><div class="chips">${chip("f-ob","朝",tr.out?.b)}${chip("f-ol","昼",tr.out?.l)}${chip("f-od","夜",tr.out?.d)}</div>
      <button class="btn" id="save" type="submit" style="margin-top:14px">${has ? "この日の記録を更新" : "記録を保存"}</button>
      ${has ? `<button class="btn del" id="del" type="button" style="margin-top:8px">この日の記録を削除</button>` : ""}
    </form>
    <div class="box">
      <div class="ghd"><h3 style="margin:0">体重グラフ</h3><div style="width:180px" id="mSeg">${rangeSeg(range)}</div></div>
      <div class="fig" id="mFig"><svg role="img" aria-label="朝・夜の体重と目標ラインのグラフ"></svg></div>
      ${legend(m)}
      ${r ? `<p class="muted" style="margin:4px 0 0">目標達成の予定日：${parse(r).getFullYear()}年${md(r)}</p>` : ""}
    </div>
    <div class="box"><h3>直近5日の記録</h3>${recTable(m, allDays(m).slice(-5).reverse(), { edit: true, sel: has ? ed : null })}</div>
    <div class="box">
      <h3>目標の設定</h3>
      <div class="row"><div><label for="g-st">開始体重（kg）</label><input id="g-st" type="number" inputmode="decimal" step="0.1" value="${m.start}"></div>
      <div><label for="g-gl">目標体重（kg）</label><input id="g-gl" type="number" inputmode="decimal" step="0.1" value="${m.goal}"></div></div>
      <label>1ヶ月に減らすペース</label>${paceButtons(m.pace)}
      <button class="btn sub" id="gSave" type="button" style="margin-top:12px">目標を保存</button>
    </div>`;

  $("aiOpen") && ($("aiOpen").onclick = () => renderChat(m));
  const showSleep = () => { const l = sleepLen({ sleep: $("f-sleep").value, wake: $("f-wake").value }); $("sl").textContent = l != null ? `睡眠時間 ${sleepTxt(l)}` : ""; };
  $("f-sleep").oninput = $("f-wake").oninput = showSleep; showSleep();
  $("f-date").onchange = e => { const v = e.target.value; if (!v || v > TODAY) { toast("今日より先の日付は選べません"); e.target.value = ed; return; } editDate = v; renderHome(m, true); };
  $("backToday") && ($("backToday").onclick = () => { editDate = null; renderHome(m, true); });
  $("form").onsubmit = async e => {
    e.preventDefault();
    const body = { am: $("f-am").value, pm: $("f-pm").value, fat: $("f-fat").value, water: $("f-water").value,
      sleep: $("f-sleep").value, wake: $("f-wake").value, dinnerEnd: $("f-dinner").value,
      period: $("f-period").checked, constipation: $("f-const").checked, out: { b: $("f-ob").checked, l: $("f-ol").checked, d: $("f-od").checked } };
    $("save").disabled = true;
    try { await call("saveRecord", { date: ed, ...body }); toast(`${md(ed)} の記録を保存しました`); await load(); }
    catch (err) { toast(err.message); $("save").disabled = false; }
  };
  $("del") && twoStep($("del"), "この日の記録を削除", "もう一度押すと削除します", async () => {
    try { await call("deleteRecord", { date: ed }); toast(`${md(ed)} の記録を削除しました`); await load(); } catch (err) { toast(err.message); }
  });
  app.querySelectorAll("[data-edit]").forEach(b => b.onclick = () => { editDate = b.dataset.edit; renderHome(m, true); });
  $("mSeg").querySelectorAll("button").forEach(b => b.onclick = () => { range = Number(b.dataset.r); renderHome(m); });
  let newPace = m.pace; bindPace(app, v => newPace = v);
  $("gSave").onclick = async () => {
    try { await call("goal", { start: $("g-st").value, goal: $("g-gl").value, pace: newPace }); toast("目標を保存しました"); await load(); }
    catch (err) { toast(err.message); }
  };
  drawChart(m, $("mFig"), range);
  if (focusForm) $("form").scrollIntoView({ block: "start" });
}

// ===== AI相談 =====
// 見出しやボタンは「相談」とだけ書く。ただし、AIが答えることの表示は消さない
// （Anthropicの利用規定で、会員向けのAIは、相手がAIだと画面で知らせることが必要）
const AI_OK_KEY = "wa_ai_ok3_" + (window.APP_CONFIG?.KEY || "");
async function renderChat(m){
  let agreed = false; try { agreed = !!localStorage.getItem(AI_OK_KEY); } catch {}
  const head = `<div class="ghd"><h2>相談</h2><button type="button" class="btn sub small" id="aiBack">記録に戻る</button></div>`;
  const back = () => { $("aiBack").onclick = () => renderHome(m); };
  scrollTo({ top: 0 });
  if (!agreed) {
    app.innerHTML = head + `<div class="box">
      <p style="margin:0 0 14px">AIアシスタントがお答えします。体調が心配なときは、医療機関にご相談ください。</p>
      <button class="btn" id="aiOk">同意してはじめる</button>
      <p class="muted" style="margin:12px 0 0">お返事を作るために、海外のサービスを使います。お名前や体重の記録は送りません。</p>
      <details class="data"><summary>データの取り扱いについて</summary><ul class="notes">
        <li><b>送るもの</b>：書いた質問${m.aiPhoto ? "、選んだ写真" : ""}と、同じ日の前のやりとり。お名前、LINEのID、体重などの記録は送りません。</li>
        <li><b>送り先</b>：アメリカのAnthropic（アンソロピック）社のAIサービス。お返事を作るために使い、AIの学習には使われません。原則30日以内に削除されますが、不正利用の確認や法律上の必要があるときは、それより長く保管されることがあります。</li>
        <li><b>アメリカの制度</b>：日本の個人情報保護法のような、国全体の包括的な法律はありません。分野や州ごとの法律があります。くわしくは<a href="https://www.ppc.go.jp/enforcement/infoprovision/laws/offshore_report_america/" target="_blank" rel="noopener">個人情報保護委員会の資料</a>をご覧ください。</li>
        <li><b>送り先の安全対策</b>：データの暗号化や、見られる人の制限などをしています。くわしくは<a href="https://www.anthropic.com/legal/data-processing-addendum" target="_blank" rel="noopener">Anthropic社の契約書（英語）</a>をご覧ください。</li>
        <li><b>サロンでの記録</b>：質問とお返事はサロンに記録され、スタッフが見ます。${m.aiPhoto ? "写真は保存しません。" : ""}</li>
        <li><b>お願い</b>：名前や電話番号、${m.aiPhoto ? "人の顔や書類が写った写真" : "住所"}など、個人がわかるものは送らないでください。お返事は間違うことがあります。</li></ul></details></div>`;
    back();
    $("aiOk").onclick = () => { try { localStorage.setItem(AI_OK_KEY, "1"); } catch {} chatView(m, head, back); };
    return;
  }
  chatView(m, head, back);
}
// 写真を長い辺1024pxのJPEGに縮める（位置情報などの付属データも消える）
async function shrink(file){
  const url = URL.createObjectURL(file);
  try {
    const img = new Image(); img.src = url; await img.decode();
    const k = Math.min(1, 1024 / Math.max(img.naturalWidth, img.naturalHeight)), c = document.createElement("canvas");
    c.width = Math.max(1, Math.round(img.naturalWidth * k)); c.height = Math.max(1, Math.round(img.naturalHeight * k));
    const g = c.getContext("2d"); g.fillStyle = "#fff"; g.fillRect(0, 0, c.width, c.height); g.drawImage(img, 0, 0, c.width, c.height);
    return c.toDataURL("image/jpeg", 0.8);
  } finally { URL.revokeObjectURL(url); }
}
async function chatView(m, head, back){
  app.innerHTML = head + `<div class="chat" id="chat" role="log" aria-live="polite"></div>
    ${m.aiPhoto ? `<div class="pick"><label class="btn sub small" for="photo">食事の写真を選ぶ</label><input id="photo" type="file" accept="image/*"><span class="prev" id="prev" hidden><img id="prevImg" alt="選んだ写真"><button type="button" class="linkbtn" id="unpick">取り消す</button></span></div>` : ""}
    <form class="ask" id="ask"><textarea id="q" rows="2" maxlength="500" aria-label="質問" placeholder="例 体重が減らなくなりました"></textarea><button class="btn small" id="send">送る</button></form>`;
  back();
  const add = (cls, text) => { const p = document.createElement("p"); p.className = "msg " + cls; p.textContent = text; $("chat").append(p); return p; };
  const down = () => $("ask")?.scrollIntoView({ block: "end" });
  const chat = $("chat");
  let photo = "";
  const setPhoto = v => { photo = v; $("prev").hidden = !v; if (v) $("prevImg").src = v; else $("prevImg").removeAttribute("src"); };
  if (m.aiPhoto) {
    $("photo").onchange = async e => {
      const f = e.target.files[0]; e.target.value = ""; if (!f) return;
      try { const v = await shrink(f); if (chat.isConnected) { setPhoto(v); down(); } } catch { toast("この写真は読み込めませんでした。別の写真を選んでください"); }
    };
    $("unpick").onclick = () => setPhoto("");
  }
  $("send").disabled = true;
  try { const r = await call("aiHistory"); if (!chat.isConnected) return; (r.items || []).forEach(i => { add("me", String(i.q)); add("ai", String(i.a)); }); }
  catch (e) { if (!chat.isConnected) return; toast(e.message); }
  // 前のやりとりの後ろに出し、開くたびに「AIアシスタント」の表示が見えるようにする
  add("who", "AIアシスタント").className = "muted who";
  add("ai", "こんにちは。食事や体重のこと、サロンのことなど、気になることをお気軽にどうぞ。" + (m.aiPhoto ? "食事の写真を送っていただければ、バランスを見てお返事します。" : ""));
  $("send").disabled = false; down();
  $("ask").onsubmit = async e => {
    e.preventDefault();
    const q = $("q").value.trim(); if ((!q && !photo) || $("send").disabled) return;
    const sent = photo;
    $("send").disabled = true; $("q").value = "";
    const mine = add("me", q);
    if (sent) { const i = new Image(); i.src = sent; i.alt = "送った食事の写真"; mine.prepend(i); setPhoto(""); }
    const wait = add("ai wait", "お待ちください…"); down();
    try { const r = await call("aiAsk", { question: q, ...(sent ? { photo: sent.split(",")[1] } : {}) }); wait.className = "msg ai"; wait.textContent = String(r.answer); }
    catch (err) { mine.remove(); wait.className = "msg err"; wait.textContent = err.message; if (chat.isConnected) { if (!$("q").value) $("q").value = q; if (sent && !photo) setPhoto(sent); } }
    if (chat.isConnected) { $("send").disabled = false; down(); }
  };
}

login().then(load).catch(e => fail(e.message));
}
