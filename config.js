/* ═══════════════ 設定 ═══════════════
   書き換えるのは gas の1行だけです。
   Apps Script の「デプロイ」で出てきたウェブアプリの URL（…/exec で終わるもの）を、
   "" の間に貼ってください。
   合言葉はここには書きません（Apps Script の「スクリプト プロパティ」に入れます）。 */
window.RS_CONFIG = {
  gas: "https://script.google.com/macros/s/AKfycbzsvFdXEspz_qD4XZB-ovy7ZxA1mOk_2d7gABO42MfUdYCZFOvaROxsxAB2WKanFnoY/exec",
  pollSec: 3          /* 各端末が「いまのステップ」を読みに行く間隔（秒） */
};
