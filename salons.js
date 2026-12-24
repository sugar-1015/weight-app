// ===== どのサロンの画面かを、URLから決める =====
// 新しいサロンは、スプレッドシートの設定画面が次の形のURLを自動で作ります。このファイルの編集は不要です。
//   ?a=ウェブアプリのID&l=LIFF ID
// 下の一覧は、設定画面ができる前に始めたサロン用です（?s=キー）。
window.SALONS = {
  "main": { api: "https://script.google.com/macros/s/AKfycbx9GqriEDtxNjj7Rcp5iXITLj3z_nkvuK46S4EwnCrpvPUWQuOZjdCIIQAn_IICXJWq/exec", liff: "2013030664-w1TwGInA" },
};

(function () {
  const read = q => {
    const a = q.get("a"), l = q.get("l"), s = q.get("s");
    if (a && /^[\w-]{20,200}$/.test(a)) return { KEY: a, API_URL: "https://script.google.com/macros/s/" + a + "/exec", LIFF_ID: /^\d+-\w+$/.test(l || "") ? l : "", SALON_NAME: "", SHARED: true };
    if (s && Object.prototype.hasOwnProperty.call(window.SALONS, s)) return { KEY: s, API_URL: window.SALONS[s].api, LIFF_ID: window.SALONS[s].liff, SALON_NAME: "" };
    return null;
  };
  const q = new URLSearchParams(location.search);
  let conf = read(q);
  // LINEログインから戻ったとき用に、liff.state の中も見る
  if (!conf && q.get("liff.state")) conf = read(new URLSearchParams(q.get("liff.state").split("?")[1] || ""));
  try {
    if (conf) sessionStorage.setItem("wa_conf", JSON.stringify(conf));
    else conf = JSON.parse(sessionStorage.getItem("wa_conf") || "null");
  } catch (e) {}
  window.APP_CONFIG = conf;
})();
