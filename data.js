// 手入力分の案件データ（スプレッドシートに無い「その他書類」など）。
// 建物管理・賃貸管理はスプレッドシート(GAS)から自動取得。ここはジャービスが更新する。
// sample:true の案件は、スプレッドシート連携(config.js の apiUrl)が有効になると表示されない。
// 画面(index.html)には編集機能なし。ジャービスに依頼 → このファイルを更新 → 反映。
//
// categories : 追跡番号の種類（今後ここに追加するだけで画面に反映される）
// settlement : 決済月 "YYYY-MM"
// entries    : { category, from, to, date: "YYYY-MM-DD", number: "12桁", kind: "return" }
//              ※返送用は kind:"return" を付け、from=相手先 / to="弊社" にする
//
// ※以下はサンプル（ダミー番号）。実データに差し替える。
window.DATA = {
  categories: ["建物管理", "賃貸管理"],
  cases: [
    {
      id: "sample-1", sample: true,
      name: "【サンプル】港区○○ 1棟マンション",
      settlement: "2026-07",
      entries: [
        { category: "建物管理", from: "弊社", to: "○○管理組合", date: "2026-07-06", number: "000000000001" },
        { category: "賃貸管理", from: "弊社", to: "△△不動産", date: "2026-07-06", number: "000000000002" }
      ]
    },
    {
      id: "sample-2", sample: true,
      name: "【サンプル】渋谷区□□ 区分マンション",
      settlement: "2026-08",
      entries: [
        { category: "建物管理", from: "弊社", to: "□□管理", date: "2026-08-12", number: "000000000003" },
        { category: "賃貸管理", from: "弊社", to: "◇◇プロパティ", date: "2026-08-12", number: "000000000004" }
      ]
    }
  ]
};
