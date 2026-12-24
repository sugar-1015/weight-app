// 会員画面・管理画面で共通の部品（日付、グラフ、記録表）
const $ = id => document.getElementById(id);
const esc = (s = "") => String(s).replace(/[&<>"']/g, c => ({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c]));
const pad = n => String(n).padStart(2, "0");
const ymd = d => `${d.getFullYear()}-${pad(d.getMonth()+1)}-${pad(d.getDate())}`;
const parse = s => { const [y,m,d] = s.split("-").map(Number); return new Date(y, m-1, d); };
const addDays = (d, n) => { const x = new Date(d); x.setDate(x.getDate()+n); return x; };
const daysBetween = (a, b) => Math.round((parse(b) - parse(a)) / 864e5);
const WD = "日月火水木金土";
const md = s => { const d = parse(s); return `${d.getMonth()+1}/${d.getDate()}`; };
const mdw = s => `${md(s)}（${WD[parse(s).getDay()]}）`;
const kg = v => v == null ? "―" : Number(v).toFixed(1);
const isDate = s => /^\d{4}-\d{2}-\d{2}$/.test(s || "");
let TODAY = ymd(new Date());
const setToday = t => { if (isDate(t)) TODAY = t; };

function toast(m){ const el = $("toast"); el.textContent = m; el.classList.add("show"); clearTimeout(toast.h); toast.h = setTimeout(() => el.classList.remove("show"), 2200); }

// API呼び出し（Apps Script のウェブアプリへ POST。text/plain にしてブラウザの事前確認を避ける）
async function api(action, data = {}, token){
  let res;
  try {
    res = await fetch(window.APP_CONFIG.API_URL, { method: "POST", headers: { "content-type": "text/plain;charset=utf-8" }, body: JSON.stringify({ ...data, action, token }) });
  } catch { throw new Error("通信できませんでした。電波の良い場所でもう一度お試しください"); }
  let j; try { j = await res.json(); } catch { throw new Error("サーバーの応答を読み取れませんでした"); }
  if (j.error) { const e = new Error(j.error); e.status = j.status; throw e; }
  return j;
}
function downloadText(filename, text, type = "text/csv"){
  const a = document.createElement("a"); a.href = URL.createObjectURL(new Blob([text], { type })); a.download = filename;
  document.body.appendChild(a); a.click(); a.remove(); setTimeout(() => URL.revokeObjectURL(a.href), 3000);
}

// サーバーの応答を決まった型にそろえる（全サロンが同じ画面を使うので、想定外の値を画面に出さない）
const toNum = v => v == null || v === "" || !isFinite(v) ? null : Number(v);
const toTime = v => /^\d{2}:\d{2}$/.test(v || "") ? v : null;
const toMember = m => ({ id: String(m.id), name: String(m.name ?? ""), status: m.status === "active" ? "active" : "stopped",
  start: toNum(m.start) ?? 0, goal: toNum(m.goal) ?? 0, pace: toNum(m.pace) ?? 3, startDate: isDate(m.startDate) ? m.startDate : TODAY,
  lastInput: isDate(m.lastInput) ? m.lastInput : null, latest: m.latest && isDate(m.latest.date) ? { date: m.latest.date, w: toNum(m.latest.w) } : null });
const toRecord = r => ({ date: r.date, am: toNum(r.am), pm: toNum(r.pm), fat: toNum(r.fat), water: toNum(r.water), sleep: toTime(r.sleep), wake: toTime(r.wake), dinnerEnd: toTime(r.dinnerEnd),
  period: !!r.period, constipation: !!r.constipation, out: r.out ? { b: !!r.out.b, l: !!r.out.l, d: !!r.out.d } : null });
// 記録配列 → 日付をキーにした形へ
const toMap = arr => Object.fromEntries((arr || []).filter(r => isDate(r.date)).map(r => [r.date, toRecord(r)]));
const allDays = m => Object.keys(m.records).sort();
const series = (m, k) => allDays(m).map(d => [d, m.records[d][k]]).filter(([, w]) => w != null);
const latest = m => { const r = series(m, "am"); return r.length ? { date: r.at(-1)[0], w: r.at(-1)[1] } : null; };
const sleepLen = r => { if (!r?.sleep || !r?.wake) return null; const [a,b] = r.sleep.split(":").map(Number), [c,e] = r.wake.split(":").map(Number); let mins = (c*60+e) - (a*60+b); if (mins <= 0) mins += 1440; return mins; };
const sleepTxt = l => l == null ? "" : `${Math.floor(l/60)}時間${l%60 ? l%60 + "分" : ""}`;
const targetAt = (m, date) => Math.max(m.goal, m.start * Math.pow(1 - m.pace/100, daysBetween(m.startDate, date) / 30));
function reachDate(m){
  if (m.goal >= m.start) return null;
  const months = Math.log(m.goal / m.start) / Math.log(1 - m.pace/100);
  return ymd(addDays(parse(m.startDate), Math.ceil(months * 30)));
}
const ago = d => { if (!d) return "記録なし"; const n = daysBetween(d, TODAY); return n <= 0 ? "今日" : n === 1 ? "昨日" : `${n}日前`; };

// グラフ（朝・夜・目標ライン・目標体重）
function drawChart(m, fig, range){
  const s = fig.querySelector("svg");
  const draw = () => {
    const W = fig.clientWidth, H = fig.clientHeight; if (!W) return;
    const end = TODAY;
    // 表示の始まり：開始日と最初の記録の早い方。期間指定があればそこから
    const first = allDays(m)[0], origin = first && first < m.startDate ? first : m.startDate;
    let from = range ? ymd(addDays(parse(TODAY), -range + 1)) : origin;
    if (from < origin) from = origin;
    const span = Math.max(1, daysBetween(from, end));
    const am = series(m, "am").filter(([d]) => d >= from && d <= end);
    const pm = series(m, "pm").filter(([d]) => d >= from && d <= end);
    const tg = []; for (let i = 0; i <= span; i++) { const d = ymd(addDays(parse(from), i)); if (d >= m.startDate) tg.push([d, targetAt(m, d)]); }
    const vals = am.concat(pm, tg).map(p => p[1]).concat([m.goal]);
    const lo = Math.floor(Math.min(...vals) - 0.5), hi = Math.ceil(Math.max(...vals) + 0.5);
    const P = { l: 36, r: 10, t: 10, b: 22 };
    const x = d => P.l + daysBetween(from, d) / span * (W - P.l - P.r);
    const y = v => P.t + (hi - v) / (hi - lo) * (H - P.t - P.b);
    const step = Math.max(1, Math.ceil((hi - lo) / 4));
    let g = "";
    for (let v = lo; v <= hi; v += step) g += `<line x1="${P.l}" x2="${W-P.r}" y1="${y(v)}" y2="${y(v)}" stroke="var(--line)"/><text x="${P.l-6}" y="${y(v)+4}" text-anchor="end" font-size="11" fill="var(--muted)">${v}</text>`;
    g += `<text x="${P.l}" y="${H-6}" font-size="11" fill="var(--muted)">${md(from)}</text><text x="${W-P.r}" y="${H-6}" text-anchor="end" font-size="11" fill="var(--muted)">${md(end)}</text>`;
    g += `<line x1="${P.l}" x2="${W-P.r}" y1="${y(m.goal)}" y2="${y(m.goal)}" stroke="var(--acc)" stroke-width="1.5" stroke-dasharray="5 4"/>`;
    if (tg.length) g += `<polyline fill="none" stroke="var(--muted)" stroke-width="1.5" stroke-dasharray="3 4" points="${tg.map(([d,v]) => `${x(d)},${y(v)}`).join(" ")}"/>`;
    const line = (pts, col, last) => {
      if (!pts.length) return "";
      const r = pts.length > 25 ? 2 : 3;
      return `<polyline fill="none" stroke="${col}" stroke-width="2.2" stroke-linejoin="round" points="${pts.map(([d,v]) => `${x(d)},${y(v)}`).join(" ")}"/>` +
        pts.map(([d,v], i) => `<circle cx="${x(d)}" cy="${y(v)}" r="${last && i===pts.length-1?5:r}" fill="${last && i===pts.length-1?col:"var(--card)"}" stroke="${col}" stroke-width="2"/>`).join("");
    };
    g += line(pm, "var(--pm)", false) + line(am, "var(--g)", true);
    s.innerHTML = g;
  };
  fig._ro?.disconnect(); fig._ro = new ResizeObserver(draw); fig._ro.observe(fig); draw();
}
const legend = m => `<div class="legend"><span><i></i>朝体重</span><span><i class="pm"></i>夜体重</span><span><i class="t"></i>目標ライン（月${m.pace}%）</span><span><i class="go"></i>目標 ${kg(m.goal)}kg</span></div>`;
const rangeSeg = cur => `<div class="seg">${[[14,"2週"],[30,"1ヶ月"],[0,"全期間"]].map(([v,t]) => `<button type="button" data-r="${v}" aria-pressed="${v===cur}">${t}</button>`).join("")}</div>`;

// 記録表（朝・夜・体脂肪・前日比 ＋ 詳細行）
function recTable(m, days, opts = {}){
  if (!days.length) return `<p class="muted">まだ記録がありません</p>`;
  const amS = series(m, "am");
  return `<table class="rt"><thead><tr><th>日付</th><th>朝</th><th>夜</th><th>体脂肪</th><th>前日比</th></tr></thead><tbody>${days.map(d => {
    const x = m.records[d], prev = amS.filter(([pd]) => pd < d).at(-1);
    const dd = x.am != null && prev ? x.am - prev[1] : null, sl = sleepLen(x);
    const tags = [x.period && "生理日", x.constipation && "便秘", (x.out?.b||x.out?.l||x.out?.d) && "外食(" + [x.out.b&&"朝",x.out.l&&"昼",x.out.d&&"夜"].filter(Boolean).join("・") + ")"].filter(Boolean);
    const info = [sl!=null && `睡眠 ${sleepTxt(sl)}（${x.sleep}〜${x.wake}）`, x.water!=null && `水分 ${x.water}L`, x.dinnerEnd && `夕食 ${x.dinnerEnd}まで`].filter(Boolean);
    const dateCell = opts.edit ? `<button type="button" class="linkbtn" data-edit="${d}">${mdw(d)}<span class="ed">編集</span></button>` : mdw(d);
    return `<tr class="${opts.sel===d?"sel":""}"><td>${dateCell}</td><td>${kg(x.am)}</td><td>${kg(x.pm)}</td><td>${x.fat!=null?x.fat+"%":"―"}</td><td class="${dd==null?"":dd<=0?"down":"up"}">${dd==null?"―":(dd>0?"+":"")+dd.toFixed(1)}</td></tr>
      <tr class="dt ${opts.sel===d?"sel":""}"><td colspan="5">${esc(info.join("　")) || "―"} ${tags.map(t => `<span class="tg">${esc(t)}</span>`).join(" ")}</td></tr>`;
  }).join("")}</tbody></table>`;
}

function paceButtons(sel){
  return `<div class="pace" role="group" aria-label="1ヶ月の減量ペース">${[1,2,3,4,5].map(p =>
    `<button type="button" data-p="${p}" aria-pressed="${p===sel}">${p}%${p===3?"<small>推奨</small>":""}</button>`).join("")}</div>`;
}
function bindPace(root, cb){
  root.querySelectorAll(".pace button").forEach(b => b.onclick = () => {
    root.querySelectorAll(".pace button").forEach(x => x.setAttribute("aria-pressed", x === b));
    cb(Number(b.dataset.p));
  });
}
function twoStep(btn, label, armedLabel, action){
  let armed = false;
  btn.onclick = () => {
    if (!armed) { armed = true; btn.classList.add("armed"); btn.textContent = armedLabel; setTimeout(() => { armed = false; btn.classList.remove("armed"); btn.textContent = label; }, 3000); return; }
    action();
  };
}
