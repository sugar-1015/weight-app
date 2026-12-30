// サロン管理画面
{
let members = [], filter = "all", aRange = 0;
const TOKEN_KEY = "wa_admin_" + (window.APP_CONFIG?.KEY || "");
const KNOWN_KEY = "wa_admin_known_" + (window.APP_CONFIG?.KEY || "");
const known = () => { try { return !!localStorage.getItem(KNOWN_KEY); } catch { return false; } };
const setTitle = n => { if (n) { $("title").textContent = n + " 体重記録 管理画面"; document.title = $("title").textContent; } };
const show = (id, on) => $(id).classList.toggle("hide", !on);

async function call(action, data){
  const t = sessionStorage.getItem(TOKEN_KEY);
  if (!t) { showLogin(); return new Promise(() => {}); }
  try { return await api(action, data, t); }
  catch (e) { if (e.status === 401) { sessionStorage.removeItem(TOKEN_KEY); showLogin(); return new Promise(() => {}); } throw e; }
}
async function csv(id){
  try { const r = await call("adminCsv", id ? { id } : {}); downloadText(r.filename, r.csv); toast("CSVを書き出しました"); }
  catch (e) { toast(e.message); }
}
function showLogin(){
  if (!showLogin.named) { showLogin.named = true; api("config").then(r => setTitle(r.salonName)).catch(() => {}); } $("user").value = window.APP_CONFIG.KEY; show("firstTime", !!window.APP_CONFIG.SHARED && !known()); show("loginView", true); show("aList", false); show("aDetail", false); show("aAi", false); show("logout", false); $("pw").focus(); }

$("loginView").onsubmit = async e => {
  e.preventDefault(); $("lerr").textContent = "";
  try { const r = await api("adminLogin", { password: $("pw").value }); sessionStorage.setItem(TOKEN_KEY, r.token); try { localStorage.setItem(KNOWN_KEY, "1"); } catch {} $("pw").value = ""; route(); }
  catch (err) { $("lerr").textContent = err.message; }
};
$("logout").onclick = () => { sessionStorage.removeItem(TOKEN_KEY); showLogin(); };
$("csvAll").onclick = () => csv();

const statusBadge = m => `<span class="badge ${m.status==="active"?"on":"off"}">${m.status==="active"?"利用中":"利用停止"}</span>`;
const inputBadge = d => { const n = d ? daysBetween(d, TODAY) : 99; return `${d ? md(d) : "―"} <span class="badge ${n>=3?"warn":"on"}" style="font-size:12px">${ago(d)}</span>`; };
async function setStatus(m, status){
  try { await call("adminStatus", { id: m.id, status }); toast(`${m.name}さんを${status==="active"?"利用中に戻しました":"利用停止にしました"}`); route(); }
  catch (e) { toast(e.message); }
}

async function loadList(){
  const r = await call("adminMembers"); setToday(r.today); setTitle(r.salonName); members = r.members.map(toMember); renderList();
  show("aiLink", r.ai === true); $("aiLink").textContent = "AI相談の記録" + (Number(r.aiOpen) > 0 ? `（要対応 ${Number(r.aiOpen)}件）` : "");
}
function renderList(){
  show("loginView", false); show("aDetail", false); show("aAi", false); show("aList", true); show("logout", true);
  const on = members.filter(m => m.status === "active");
  const stale = on.filter(m => !m.lastInput || daysBetween(m.lastInput, TODAY) >= 3).length;
  $("kpis").innerHTML = [["会員数", members.length, ""], ["利用中", on.length, ""], ["利用停止", members.length - on.length, "up"], ["3日以上未入力（利用中）", stale, "up"]]
    .map(([t, v, c]) => `<div class="kpi"><small>${t}</small><b class="${v?c:""}">${v}<span style="font-size:15px"> 人</span></b></div>`).join("");
  $("filter").innerHTML = [["all","すべて"],["active","利用中"],["stopped","利用停止"]].map(([k,t]) => `<button data-f="${k}" aria-pressed="${k===filter}">${t}</button>`).join("");
  $("filter").querySelectorAll("button").forEach(b => b.onclick = () => { filter = b.dataset.f; renderList(); });
  const q = $("q").value.trim(), so = $("sort").value, li = m => m.lastInput || "0000";
  const rows = members.filter(m => (filter === "all" || m.status === filter) && (!q || m.name.includes(q)))
    .sort((a, b) => so === "recent" ? (li(b) > li(a) ? 1 : -1) : so === "stale" ? (li(a) > li(b) ? 1 : -1) : so === "name" ? a.name.localeCompare(b.name, "ja") : (b.startDate > a.startDate ? 1 : -1));
  if (!rows.length) { $("tableWrap").innerHTML = `<div class="empty">${members.length ? "該当する会員はいません" : "まだ会員が登録されていません"}</div>`; return; }
  $("tableWrap").innerHTML = `<div class="scroll"><table class="list stack"><thead><tr><th>会員名</th><th>状態</th><th>最終入力</th><th class="n">開始体重</th><th class="n">最新の朝体重</th><th class="n">変化</th><th class="n">目標</th><th>操作</th></tr></thead><tbody>${
    rows.map(m => { const d = m.latest ? m.latest.w - m.start : null, on = m.status === "active";
      return `<tr><td data-l="会員名"><a class="linkbtn name" href="#m=${encodeURIComponent(m.id)}">${esc(m.name)}</a></td>
        <td data-l="状態">${statusBadge(m)}</td>
        <td data-l="最終入力">${inputBadge(m.lastInput)}</td>
        <td class="n" data-l="開始体重">${kg(m.start)} kg</td>
        <td class="n" data-l="最新の朝体重">${kg(m.latest?.w)} kg</td>
        <td class="n ${d!=null&&d<=0?"down":"up"}" data-l="変化">${d==null?"―":(d>0?"+":"")+d.toFixed(1)+" kg"}</td>
        <td class="n" data-l="目標">${kg(m.goal)} kg（月${m.pace}%）</td>
        <td data-l="操作"><button class="btn small ${on?"stop":""}" data-id="${esc(m.id)}">${on?"利用停止にする":"利用を再開する"}</button></td></tr>`; }).join("")
  }</tbody></table></div>`;
  $("tableWrap").querySelectorAll("button[data-id]").forEach(b => { const m = members.find(x => x.id === b.dataset.id);
    twoStep(b, b.textContent, "もう一度押して確定", () => setStatus(m, m.status === "active" ? "stopped" : "active")); });
}
$("q").oninput = renderList; $("sort").onchange = renderList;

async function loadDetail(id){
  const r = await call("adminMember", { id }); setToday(r.today);
  renderDetail({ ...toMember(r.member), records: toMap(r.records) });
}
function renderDetail(m){
  show("loginView", false); show("aList", false); show("aAi", false); show("aDetail", true); show("logout", true);
  const l = latest(m), d = l ? l.w - m.start : null, rd = reachDate(m), on = m.status === "active";
  const fats = series(m, "fat"), pms = series(m, "pm"), last = allDays(m).at(-1);
  $("aDetail").innerHTML = `
    <a class="btn sub small" href="#">← 会員一覧に戻る</a>
    <div class="dhead" style="margin-top:16px"><h2>${esc(m.name)} さん</h2>${statusBadge(m)}<span class="muted">最終入力 ${inputBadge(last)}</span>
      <span style="margin-left:auto;display:flex;gap:8px;flex-wrap:wrap"><button class="btn small ${on?"stop":""}" id="tgl">${on?"利用停止にする":"利用を再開する"}</button>
      <button class="btn sub small" id="csvOne">この方の記録をCSVで書き出す</button>
      <button class="btn sub small" id="print">印刷・PDF</button></span></div>
    <div class="dstats">
      <div><small>開始体重（${md(m.startDate)}）</small><b>${kg(m.start)}</b> kg</div>
      <div><small>最新の朝体重${l ? `（${md(l.date)}）` : ""}</small><b>${kg(l?.w)}</b> kg</div>
      <div><small>開始からの変化</small><b class="${d!=null&&d<=0?"down":"up"}">${d==null?"―":(d>0?"+":"")+d.toFixed(1)}</b> kg <span class="muted">${d==null?"":(d/m.start*100).toFixed(1)+"%"}</span></div>
      <div><small>目標・ペース</small><b>${kg(m.goal)}</b> kg <span class="muted">月${m.pace}%・達成予定 ${rd ? md(rd) : "―"}</span></div>
    </div>
    <div class="det">
      <div class="card">
        <div class="ghd"><h3 style="margin:0">体重グラフ</h3><div style="width:200px" id="aSeg">${rangeSeg(aRange)}</div></div>
        <div class="fig lg" id="aFig"><svg role="img" aria-label="${esc(m.name)}さんの体重グラフ"></svg></div>
        ${legend(m)}
        <p class="muted" style="margin:10px 0 0">最新の夜体重 ${kg(pms.at(-1)?.[1])}kg・最新の体脂肪率 ${fats.length ? fats.at(-1)[1] + "%" : "―"}・記録日数 ${allDays(m).length}日</p>
      </div>
      <div class="card"><h3 style="margin:0 0 8px">すべての記録（新しい順）</h3><div class="rtwrap">${recTable(m, allDays(m).reverse())}</div></div>
    </div>`;
  twoStep($("tgl"), $("tgl").textContent, "もう一度押して確定", () => setStatus(m, on ? "stopped" : "active"));
  $("print").onclick = () => window.print();
  $("csvOne").onclick = () => csv(m.id);
  $("aSeg").querySelectorAll("button").forEach(b => b.onclick = () => { aRange = Number(b.dataset.r); renderDetail(m); });
  drawChart(m, $("aFig"), aRange);
}

let aiOnly = false;
async function loadAi(){
  const r = await call("adminAi"); setToday(r.today);
  const items = (r.items || []).map(i => Object.fromEntries(["id", "at", "user", "name", "q", "a", "status"].map(k => [k, String(i[k] ?? "")])));
  const draw = () => {
    const list = items.filter(i => !aiOnly || i.status === "要対応");
    $("aAi").innerHTML = `<a class="btn sub small" href="#">← 会員一覧に戻る</a>
      <div class="dhead" style="margin-top:16px"><h2>AI相談の記録</h2><span class="muted">新しい順に500件まで</span></div>
      ${r.lastError ? `<p class="up">最後に起きたエラー：${esc(String(r.lastError))}</p>` : ""}
      <div class="tools"><div class="seg" style="min-width:220px"><button type="button" data-o="0" aria-pressed="${!aiOnly}">すべて</button><button type="button" data-o="1" aria-pressed="${aiOnly}">要対応</button></div></div>
      <div class="panel">${list.map(i => `<div class="qa"><div class="ghd"><span><a class="linkbtn name" href="#m=${encodeURIComponent(i.user)}">${esc(i.name)}</a> <span class="muted">${esc(i.at.slice(0, 16))}</span></span>
        <span><span class="badge ${i.status === "要対応" ? "warn" : i.status === "エラー" ? "off" : "on"}">${esc(i.status)}</span>${i.status === "要対応" ? ` <button class="btn sub small" data-close="${esc(i.id)}">対応済みにする</button>` : ""}</span></div>
        <p><b>質問</b>　${esc(i.q)}</p>${i.a ? `<p><b>AIの回答</b>　${esc(i.a)}</p>` : ""}</div>`).join("") || `<div class="empty">${aiOnly ? "要対応の相談はありません" : "まだ相談はありません"}</div>`}</div>`;
    $("aAi").querySelectorAll("[data-o]").forEach(b => b.onclick = () => { aiOnly = b.dataset.o === "1"; draw(); });
    $("aAi").querySelectorAll("[data-close]").forEach(b => b.onclick = async () => {
      b.disabled = true;
      try { await call("adminAiClose", { id: b.dataset.close }); items.find(i => i.id === b.dataset.close).status = "対応済み"; toast("対応済みにしました"); draw(); }
      catch (e) { toast(e.message); b.disabled = false; }
    });
  };
  show("loginView", false); show("aList", false); show("aDetail", false); show("aAi", true); show("logout", true); draw();
}

function route(){
  const id = location.hash.startsWith("#m=") ? decodeURIComponent(location.hash.slice(3)) : null;
  (id ? loadDetail(id) : location.hash === "#ai" ? loadAi() : loadList()).catch(e => toast(e.message));
  window.scrollTo({ top: 0 });
}
addEventListener("hashchange", route);
if (!window.APP_CONFIG) { $("lerr").textContent = "サロンが指定されていません。スプレッドシートの「体重記録アプリ」→「設定をはじめる・変更する」から開いてください"; show("loginView", true); }
else route();
}
