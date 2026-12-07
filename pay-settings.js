// ===== 支払いページの設定 =====
// 決まったところから書き換えて GitHub に保存してください（空欄の項目は表示されません）
window.PAY = {
  demo: true,                    // 見本表示（本番にするときは false に）
  salonName: "〇〇サロン",         // サロン名
  planName: "体重記録サポート",    // プラン名
  price: 5500,                   // 料金（円・税込）。0 のときは「お問い合わせください」と表示
  cycle: "月",                   // 「月」「回」など
  note: "毎月1日に翌月分をお支払いください。",  // 補足
  cardPaymentUrl: "",            // カード決済ページのURL（Stripe の Payment Link など https:// から）
  bank: {                        // 銀行振込を使わない場合は bankName を "" に
    bankName: "〇〇銀行", branch: "〇〇支店", type: "普通", number: "1234567", holder: "マルマルサロン",
  },
  contact: "LINE公式アカウントのトークからお気軽にご連絡ください。",
};
