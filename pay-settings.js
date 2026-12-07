// ===== 支払いページの設定 =====
// 決まったところから書き換えて GitHub に保存してください（空欄の項目は表示されません）
window.PAY = {
  salonName: "",                 // サロン名
  planName: "体重記録サポート",    // プラン名
  price: 0,                      // 料金（円・税込）。0 のときは「お問い合わせください」と表示
  cycle: "月",                   // 「月」「回」など
  note: "",                      // 補足（例：毎月1日に自動で請求されます）
  cardPaymentUrl: "",            // カード決済ページのURL（Stripe の Payment Link など https:// から）
  bank: {                        // 銀行振込を使わない場合は bankName を "" のままに
    bankName: "", branch: "", type: "普通", number: "", holder: "",
  },
  contact: "",                   // 問い合わせ先（LINE公式アカウントでのメッセージ、電話番号など）
};
