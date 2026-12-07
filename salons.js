// ===== 導入サロンの一覧（運営者が管理） =====
// サロンを追加するときは、1行足して GitHub に保存するだけです。
//   キー（英小文字・数字・ハイフン）… URL の ?s= に使う名前
//   api  … サロンの Apps Script をウェブアプリとしてデプロイした URL（…/exec）
//   liff … サロンの LINE Developers で発行した LIFF ID
window.SALONS = {
  "main": { api: "https://script.google.com/macros/s/AKfycbx9GqriEDtxNjj7Rcp5iXITLj3z_nkvuK46S4EwnCrpvPUWQuOZjdCIIQAn_IICXJWq/exec", liff: "2013030664-w1TwGInA" },
};

// ===== URL の ?s= から、どのサロンかを決める =====
(function () {
  const q = new URLSearchParams(location.search);
  let key = q.get("s");
  // LINEログインから戻ったとき用に、liff.state の中も見る
  if (!key && q.get("liff.state")) { try { key = new URLSearchParams(q.get("liff.state").split("?")[1] || "").get("s"); } catch (e) {} }
  if (!key) { try { key = sessionStorage.getItem("wa_salon"); } catch (e) {} }
  const s = key && Object.prototype.hasOwnProperty.call(window.SALONS, key) ? window.SALONS[key] : null;
  if (s) { try { sessionStorage.setItem("wa_salon", key); } catch (e) {} }
  window.APP_CONFIG = s ? { KEY: key, API_URL: s.api, LIFF_ID: s.liff, SALON_NAME: "" } : null;
})();
