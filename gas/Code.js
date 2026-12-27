// ひつじ郵便局の宛名管理。A〜Cを入力すると、送るURLとIDが自動で入ります。
const SITE = "https://nawamayumi.github.io/hitsuji-post/";
const SHEET = "宛名一覧";
const HEAD = ["お名前", "敬称", "その人へのメッセージ（空欄なら共通の挨拶）", "送るURL（自動）", "送信済", "ID（自動・変えない）"];

// 最初に1回だけ実行する（表を作る）
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(SHEET) || ss.getSheets()[0].setName(SHEET);
  sh.getRange(1, 1, 1, HEAD.length).setValues([HEAD]).setFontWeight("bold").setBackground("#f4f2f3");
  sh.setFrozenRows(1);
  [160, 80, 420, 420, 60, 130].forEach((w, i) => sh.setColumnWidth(i + 1, w));
  sh.getRange("C:C").setWrap(true);
  const rule = SpreadsheetApp.newDataValidation().requireValueInList(["様", "さん", "ちゃん", "くん", "先生", "なし"], true).build();
  sh.getRange("B2:B1000").setDataValidation(rule);
  fill();
}

// 名前がある行に、ID・URL・敬称・チェック欄を入れる
function fill() {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET);
  if (!sh || sh.getLastRow() < 2) return;
  const rows = sh.getRange(2, 1, sh.getLastRow() - 1, HEAD.length).getValues();
  const seen = {};
  rows.forEach((r, i) => {
    if (!String(r[0]).trim()) return;
    let id = String(r[5]);
    if (!id || seen[id]) id = "h" + Utilities.getUuid().replace(/-/g, "").slice(0, 10);  // 行を複製したときは別のIDにする
    seen[id] = true;
    const row = i + 2, url = SITE + "#" + id;
    if (id !== r[5]) sh.getRange(row, 6).setValue(id);
    if (r[3] !== url) sh.getRange(row, 4).setValue(url);
    if (!r[1]) sh.getRange(row, 2).setValue("様");
    if (r[4] === "") sh.getRange(row, 5).insertCheckboxes();
  });
}

function onEdit(e) {
  if (e && e.range.getSheet().getName() === SHEET) fill();
}

function onOpen() {
  SpreadsheetApp.getUi().createMenu("ひつじ郵便局").addItem("URLをまとめて作り直す", "fill").addToUi();
}

// ページからの問い合わせ。IDが合う1行の、名前・敬称・メッセージだけを返す
function doGet(e) {
  const id = String((e && e.parameter && e.parameter.id) || "");
  let out = {};
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET);
  if (/^h[0-9a-f]{10}$/.test(id) && sh && sh.getLastRow() > 1) {
    const r = sh.getRange(2, 1, sh.getLastRow() - 1, HEAD.length).getValues().find(x => x[5] === id);
    if (r) out = { n: String(r[0]).trim(), h: r[1] === "なし" ? "" : String(r[1]), m: String(r[2]).trim() };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}
