/* チーム共有の窓口（Google Apps Script の「ウェブアプリ」URL）。
 * 空のときは、これまでどおり端末だけで記録します（無回帰）。
 * デプロイ後の「…/exec」で終わるURLをここに入れると、チーム共有が有効になります。
 * 地図を使う人は最初の一度だけ「名前」と「合言葉」を入れます。
 * URLが知られても、合言葉がなければ記録の読み書きはできません。手順は tools/google-sheets-setup.md。 */
window.TAMA_SHEET_URL = "https://script.google.com/macros/s/AKfycbzNqfKADrc7gERXklH9mzFcldckyTvMpXAnYgWHfBVOxaU8JRjcLLo5ZmnxUHg1anms/exec";
