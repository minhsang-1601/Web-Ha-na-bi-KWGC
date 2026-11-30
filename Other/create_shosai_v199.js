"use strict";
// ─────────────────────────────────────────────────────────────────────────────
//  詳細設計書_WebVer199.pptx 生成スクリプト
//  WebHanabi 川口花火大会 協賛管理システム（Web版 v1.99）
//  ※ MainProgam/gs の実装に基づき最新化
//     - 手作業列の担当者追加（受付完了=J / 請求書日時=K / 入金=L / お礼状日時=M）
//     - 請求書/お礼状は ui.alert(YES/NO) 確認 → _doSendInvoice / _doSendNyukin
//     - 操作ログ（監査）スライドを追加
// ─────────────────────────────────────────────────────────────────────────────
const pptxgen = require("pptxgenjs");

const VERSION = "1.99";
const DATESTR = "2026年06月27日";

const C = {
  navy:"1a3a5c", blue:"2e6da4", lblue:"dce9f5", llblue:"f0f5fb",
  green:"27ae60", lgreen:"d5f0e0", orange:"e67e22", lorange:"fde9d4",
  red:"c0392b", lred:"fce4e4", white:"FFFFFF", gray:"7f8c8d",
  lgray:"ecf0f1", black:"222222", lyellow:"fef9e7", purple:"7e57c2", lpurple:"ede7f6"
};
const FONT = "Meiryo";
const makeShadow = () => ({ type:"outer", blur:5, offset:2, color:"000000", opacity:0.12 });

const pres = new pptxgen();
pres.layout = "LAYOUT_16x9";
pres.title = "詳細設計書 — WebHanabi v1.99";

function addContentSlide(title) {
  const sl = pres.addSlide();
  sl.background = { color: C.white };
  sl.addShape(pres.shapes.RECTANGLE, { x:0, y:0, w:10, h:0.95, fill:{color:C.navy} });
  sl.addShape(pres.shapes.RECTANGLE, { x:0, y:0.95, w:10, h:0.06, fill:{color:C.blue} });
  if (title) sl.addText(title, { x:0.35, y:0.08, w:9.3, h:0.79, fontFace:FONT, fontSize:20, bold:true, color:C.white, valign:"middle" });
  return sl;
}
function arrowRight(sl, x, y, len) {
  sl.addShape(pres.shapes.LINE, { x, y, w:len*0.8, h:0, line:{color:C.gray, width:1.5} });
  sl.addText("▶", { x:x+len*0.78, y:y-0.1, w:0.2, h:0.2, fontFace:FONT, fontSize:9, color:C.gray, align:"center" });
}
function arrowDown(sl, x, y, h) {
  sl.addShape(pres.shapes.LINE, { x, y, w:0, h:h*0.8, line:{color:C.gray, width:1.5} });
  sl.addText("▼", { x:x-0.1, y:y+h*0.78, w:0.2, h:0.2, fontFace:FONT, fontSize:9, color:C.gray, align:"center" });
}
function stepRow(sl, steps, opt) {
  const {bw, bh, gap, startX, y} = opt;
  steps.forEach((s,i)=>{
    const x=startX+i*(bw+gap);
    sl.addShape(pres.shapes.ROUNDED_RECTANGLE, {x, y, w:bw, h:bh, fill:{color:s.fill}, line:{color:s.stroke,width:1.5}, rectRadius:0.06, shadow:makeShadow()});
    sl.addShape(pres.shapes.OVAL, {x:x+bw/2-0.2, y:y+0.05, w:0.4, h:0.4, fill:{color:s.stroke}});
    sl.addText(s.n, {x:x+bw/2-0.2, y:y+0.05, w:0.4, h:0.4, fontFace:FONT, fontSize:12, bold:true, color:C.white, align:"center", valign:"middle"});
    sl.addText(s.label, {x:x+0.05, y:y+0.52, w:bw-0.1, h:0.5, fontFace:FONT, fontSize:9.5, bold:true, color:C.black, align:"center", wrap:true});
    sl.addText(s.sub, {x:x+0.05, y:y+1.04, w:bw-0.1, h:0.5, fontFace:"Courier New", fontSize:7.5, color:s.stroke, align:"center", wrap:true});
    if(i<steps.length-1) arrowRight(sl, x+bw+0.01, y+bh/2, gap+0.01);
  });
}

// Slide 1: Cover
{
  const sl = pres.addSlide();
  sl.background = { color: C.navy };
  for (const [x,y,r,t] of [[8.5,0.7,2.2,20],[1.0,4.9,1.4,15],[8.8,4.6,1.0,25]]) {
    sl.addShape(pres.shapes.OVAL, { x:x-r/2, y:y-r/2, w:r, h:r, fill:{color:C.blue, transparency:t} });
  }
  sl.addShape(pres.shapes.RECTANGLE, { x:0, y:0, w:0.22, h:5.625, fill:{color:C.blue} });
  sl.addText("詳細設計書", { x:0.5, y:1.2, w:9, h:1.6, fontFace:FONT, fontSize:52, bold:true, color:C.white, valign:"middle" });
  sl.addText("WebHanabi  —  川口花火大会 協賛管理システム", { x:0.5, y:3.0, w:9, h:0.65, fontFace:FONT, fontSize:17, color:"a8c4e0" });
  sl.addShape(pres.shapes.RECTANGLE, { x:0.5, y:3.8, w:5, h:0.03, fill:{color:C.blue} });
  sl.addText(`発行日：${DATESTR}　　バージョン：Web Ver ${VERSION}`, { x:0.5, y:3.95, w:9, h:0.45, fontFace:FONT, fontSize:12, color:"8ab4cc" });
  const codeLines = ["function doGet(e) {", "  if (e.parameter.qr==='1') ...", "  return HtmlService...", "}"];
  codeLines.forEach((l,i) => {
    sl.addText(l, { x:6.8, y:2.0+i*0.35, w:3.0, h:0.32, fontFace:"Courier New", fontSize:9, color:"334466" });
  });
}

// Slide 2: 目次
{
  const sl = addContentSlide("目　次");
  const items = [
    ["1","WebApp.gs — doGet / submitForm"],
    ["2","Config.gs — 設定取得の優先順位"],
    ["3","Sheet.gs — 登録と XLOOKUP 連携"],
    ["4","Mail.gs — メール送信・PDF生成"],
    ["5","Trigger.gs — 請求書/お礼状フロー"],
    ["6","Trigger.gs — 操作ログ（監査）"],
    ["7","ProjectInit.gs — 初期化フロー"],
    ["8","index.html — Webフォーム / エラー方針"],
  ];
  items.forEach((item,i)=>{
    const col=i<4?0:1, row=i<4?i:i-4;
    const x=0.4+col*4.85, y=1.18+row*1.05;
    sl.addShape(pres.shapes.RECTANGLE, { x, y, w:4.55, h:0.88, fill:{color:i%2===0?C.llblue:C.white}, line:{color:C.lblue,width:0.8}, shadow:makeShadow() });
    sl.addShape(pres.shapes.RECTANGLE, { x, y, w:0.52, h:0.88, fill:{color:C.blue} });
    sl.addText(item[0], { x, y, w:0.52, h:0.88, fontFace:FONT, fontSize:22, bold:true, color:C.white, align:"center", valign:"middle" });
    sl.addText(item[1], { x:x+0.6, y:y+0.18, w:3.85, h:0.52, fontFace:FONT, fontSize:12, color:C.navy, valign:"middle" });
  });
}

// Slide 3: WebApp.gs doGet
{
  const sl = addContentSlide("1.  WebApp.gs — doGet() 処理フロー");
  sl.addText("HTTP GET を受け、QR分岐・Info存在/必須キー確認・背景画像読込を経てフォームHTMLを返す。", {
    x:0.4, y:1.08, w:9.2, h:0.4, fontFace:FONT, fontSize:11, color:C.black
  });
  const steps = [
    {n:"1",label:"QR分岐",sub:"?qr=1 →\nQR.html 返却",fill:C.lpurple,stroke:C.purple},
    {n:"2",label:"Info存在\n確認",sub:"無→警告メール\n＋エラーHTML",fill:C.lorange,stroke:C.orange},
    {n:"3",label:"必須キー\n検証",sub:"_checkRequired\nInfoKeys()",fill:C.lgreen,stroke:C.green},
    {n:"4",label:"背景画像\n読込",sub:"BG_IMAGE_ID\nBase64変換",fill:C.lblue,stroke:C.blue},
    {n:"5",label:"テンプレート\n生成",sub:"createTemplate\nFromFile('Index')",fill:C.lgreen,stroke:C.green},
    {n:"6",label:"HTML返却",sub:"evaluate()\nviewport付与",fill:C.lorange,stroke:C.orange},
  ];
  stepRow(sl, steps, {bw:1.35, bh:1.55, gap:0.18, startX:0.3, y:1.6});
  sl.addText("必須キー: EVENT_NAME / OFFICE_EMAIL / PAYMENT_DUE / ORG_NAME / ORG_REP / BANK_NAME / BANK_NO / BANK_HOLDER / BG_IMAGE_ID（未入力→エラーHTML＋オーナー通知）", {
    x:0.4, y:3.35, w:9.2, h:0.6, fontFace:FONT, fontSize:10, color:C.orange,
  });
}

// Slide 4: submitForm
{
  const sl = addContentSlide("1.  WebApp.gs — submitForm() 処理フロー");
  sl.addText("google.script.run（submitFormJson）から呼ばれる。残数チェックを最優先し、記録前に拒否できるようにする。", {
    x:0.4, y:1.08, w:9.2, h:0.38, fontFace:FONT, fontSize:11, color:C.black
  });
  const steps = [
    {n:"1",label:"残数\nチェック",sub:"閾値未満→\n通知して中断",fill:C.lorange,stroke:C.orange},
    {n:"2",label:"Info存在\n確認",sub:"無→警告メール\n＋例外",fill:C.lred,stroke:C.red},
    {n:"3",label:"サーバー\n検証",sub:"郵便7桁\n電話9-11桁",fill:C.lgreen,stroke:C.green},
    {n:"4",label:"一覧へ\n登録",sub:"appendRow()\n受付番号取得",fill:C.lblue,stroke:C.blue},
    {n:"5",label:"手作業\n登録",sub:"appendTo\nTesagyouSheet",fill:C.lblue,stroke:C.blue},
    {n:"6",label:"メール\n判定",sub:"B〜E→請求書\nS・A→受付のみ",fill:C.lgreen,stroke:C.green},
    {n:"7",label:"受付番号\n返却",sub:"{result,\nreceipt_no}",fill:"e8f4fd",stroke:C.blue},
  ];
  stepRow(sl, steps, {bw:1.2, bh:1.55, gap:0.12, startX:0.27, y:1.6});
  sl.addText("※ AUTO_SEND_KUBUN = [B,C,D,E]。B〜E は generateInvoicePdf＋sendConfirmationEmail を即時実行。S・A は sendReceiptOnlyEmail のみ（請求書は後日 手作業シートから送信）。", {
    x:0.4, y:3.35, w:9.2, h:0.5, fontFace:FONT, fontSize:10, color:C.orange
  });
}

// Slide 5: Config.gs
{
  const sl = addContentSlide("2.  Config.gs — getConfigVal() の優先順位");
  sl.addText("値は3層フォールバックで取得。Info シートキャッシュ → Script Properties → 既定値。スプレッドシートアクセスを最小化。", {
    x:0.4, y:1.08, w:9.2, h:0.4, fontFace:FONT, fontSize:11, color:C.black
  });
  const layers = [
    {n:"1",label:"Info シートキャッシュ",sub:"getInfoConfig()（_infoCache）",note:"getInfoConfig()[key]\n初回のみシート読込",fill:C.lgreen,stroke:C.green},
    {n:"2",label:"Script Properties",sub:"INFO_<KEY>（トリガー文脈用）",note:"PropertiesService\n.getScriptProperties()",fill:C.lorange,stroke:C.orange},
    {n:"3",label:"デフォルト値",sub:"引数 fallback",note:"呼び出し元が指定した\nフォールバック値",fill:C.lred,stroke:C.red},
  ];
  layers.forEach((l,i)=>{
    const y=1.65+i*1.22;
    const w=3.9-i*0.3, x=(10-w)/2;
    sl.addShape(pres.shapes.ROUNDED_RECTANGLE, {x, y, w, h:1.0, fill:{color:l.fill}, line:{color:l.stroke,width:2}, rectRadius:0.07, shadow:makeShadow()});
    sl.addShape(pres.shapes.OVAL, {x:x+0.1, y:y+0.28, w:0.44, h:0.44, fill:{color:l.stroke}});
    sl.addText(l.n, {x:x+0.1, y:y+0.28, w:0.44, h:0.44, fontFace:FONT, fontSize:14, bold:true, color:C.white, align:"center", valign:"middle"});
    sl.addText(l.label, {x:x+0.65, y:y+0.08, w:w-0.75, h:0.38, fontFace:FONT, fontSize:14, bold:true, color:C.black});
    sl.addText(l.sub, {x:x+0.65, y:y+0.46, w:w-0.75, h:0.28, fontFace:FONT, fontSize:10, color:l.stroke});
    sl.addText(l.note, {x:5.9, y:y+0.1, w:3.7, h:0.8, fontFace:"Courier New", fontSize:8.5, color:C.gray, wrap:true});
    if(i<layers.length-1) sl.addText("値が空の場合 ↓", {x:3.8, y:y+1.06, w:2.8, h:0.18, fontFace:FONT, fontSize:9, color:C.gray, align:"center"});
  });
}

// Slide 6: Sheet.gs appendRow + tesagyou
{
  const sl = addContentSlide("3.  Sheet.gs — 登録と XLOOKUP 連携");
  sl.addText("appendRow() は LockService で排他制御し、受付番号採番・@書式で先頭ゼロ保持。手作業シートは XLOOKUP で自動参照。", {
    x:0.4, y:1.05, w:9.2, h:0.4, fontFace:FONT, fontSize:11, color:C.black
  });
  // 手作業 13 columns
  const cols = [
    {col:"A",label:"受付番号",type:"直接入力",fill:C.lorange,stroke:C.orange},
    {col:"B",label:"区分",type:"←O",fill:C.lblue,stroke:C.blue},
    {col:"C",label:"電話",type:"←M",fill:C.lblue,stroke:C.blue},
    {col:"D",label:"会社名",type:"←C",fill:C.lblue,stroke:C.blue},
    {col:"E",label:"住所",type:"←L",fill:C.lblue,stroke:C.blue},
    {col:"F",label:"代表者",type:"←G",fill:C.lblue,stroke:C.blue},
    {col:"G",label:"担当者★",type:"←I",fill:C.lyellow,stroke:C.orange},
    {col:"H",label:"メール",type:"←N",fill:C.lblue,stroke:C.blue},
    {col:"I",label:"URL",type:"←P",fill:C.lblue,stroke:C.blue},
    {col:"J",label:"受付完了",type:"checkbox",fill:C.lgreen,stroke:C.green},
    {col:"K",label:"請求書\n送信日時",type:"auto",fill:C.lyellow,stroke:C.orange},
    {col:"L",label:"入金完了",type:"checkbox",fill:C.lgreen,stroke:C.green},
    {col:"M",label:"お礼状\n送信日時",type:"auto",fill:C.lyellow,stroke:C.orange},
  ];
  const cw = 0.715, y0 = 1.55;
  cols.forEach((c,i)=>{
    const x = 0.32+i*cw;
    sl.addShape(pres.shapes.RECTANGLE, {x, y:y0, w:cw-0.04, h:0.36, fill:{color:c.stroke}});
    sl.addText(c.col, {x, y:y0, w:cw-0.04, h:0.36, fontFace:FONT, fontSize:11, bold:true, color:C.white, align:"center", valign:"middle"});
    sl.addShape(pres.shapes.RECTANGLE, {x, y:y0+0.36, w:cw-0.04, h:0.95, fill:{color:c.fill}, line:{color:c.stroke,width:0.5}});
    sl.addText(c.label, {x, y:y0+0.4, w:cw-0.04, h:0.55, fontFace:FONT, fontSize:7.5, bold:true, color:C.black, align:"center", wrap:true});
    sl.addText(c.type, {x, y:y0+0.95, w:cw-0.04, h:0.32, fontFace:FONT, fontSize:7, color:c.stroke, align:"center"});
  });
  sl.addText("XLOOKUP 数式例（B列＝区分）：", {x:0.32, y:2.95, w:3.5, h:0.3, fontFace:FONT, fontSize:10, bold:true, color:C.blue});
  sl.addShape(pres.shapes.RECTANGLE, {x:0.32, y:3.28, w:9.36, h:0.5, fill:{color:C.llblue}, line:{color:C.lblue,width:0.5}});
  sl.addText('=IFERROR(XLOOKUP($A{row}, 協賛申込み一覧!$A:$A, 協賛申込み一覧!$O:$O), "見つかりません")', {x:0.42, y:3.3, w:9.2, h:0.46, fontFace:"Courier New", fontSize:10.5, color:C.blue, valign:"middle"});
  sl.addText("※ B〜E区分は申込み時に K列（請求書送信日時）へ現在日時を即時セットし、J列（受付完了）も自動 ON にする。", {x:0.32, y:3.85, w:9.36, h:0.35, fontFace:FONT, fontSize:10, color:C.orange});
}

// Slide 7: Mail.gs flow + vars
{
  const sl = addContentSlide("4.  Mail.gs — PDF生成・送信フロー");
  sl.addText("HTMLテンプレートに印影をBase64埋込み→一時HTMLファイル→getAs(MimeType.PDF)で変換→送信後に一時ファイルを削除。", {
    x:0.4, y:1.08, w:9.2, h:0.4, fontFace:FONT, fontSize:11, color:C.black
  });
  const steps = [
    {n:"1",label:"テンプレ\n読込",sub:"invoice/oreijou\n-template.html",fill:C.lblue,stroke:C.blue},
    {n:"2",label:"変数\n置換",sub:"_buildVars()\n_replaceVars()",fill:C.lgreen,stroke:C.green},
    {n:"3",label:"印影\n埋込",sub:"HANKO_FILE_ID\nBase64化",fill:C.lpurple,stroke:C.purple},
    {n:"4",label:"PDF\n変換",sub:"tmpFile.getAs\n(MimeType.PDF)",fill:C.lorange,stroke:C.orange},
    {n:"5",label:"メール\n送信",sub:"MailApp\n.sendEmail",fill:C.lgreen,stroke:C.green},
    {n:"6",label:"一時ファイル\n削除",sub:"setTrashed\n(true)",fill:C.lblue,stroke:C.blue},
  ];
  stepRow(sl, steps, {bw:1.35, bh:1.55, gap:0.18, startX:0.3, y:1.6});
  // mail functions list
  sl.addText("主要メール関数：", {x:0.4, y:3.35, w:9.2, h:0.3, fontFace:FONT, fontSize:10.5, bold:true, color:C.blue});
  const fns = [
    ["sendConfirmationEmail()","B〜E：受付確認＋申込受理書兼請求書PDF"],
    ["sendReceiptOnlyEmail()","S・A：受付確認のみ（添付なし）"],
    ["sendSaInvoiceEmail()","S・A：請求書送付（手動・PDF添付）"],
    ["sendOreijouEmail()","全区分：お礼状（入金完了後・PDF添付）"],
  ];
  fns.forEach((f,i)=>{
    const col=i%2, row=Math.floor(i/2);
    const x=0.4+col*4.75, y=3.68+row*0.72;
    sl.addShape(pres.shapes.RECTANGLE, {x, y, w:4.55, h:0.62, fill:{color:i%2===0?C.llblue:C.white}, line:{color:C.lblue,width:0.5}});
    sl.addText(f[0], {x:x+0.08, y:y+0.04, w:2.15, h:0.54, fontFace:"Courier New", fontSize:8, bold:true, color:C.blue, valign:"middle", wrap:true});
    sl.addText(f[1], {x:x+2.3, y:y+0.04, w:2.15, h:0.54, fontFace:FONT, fontSize:8.5, color:C.black, valign:"middle", wrap:true});
  });
}

// Slide 8: Trigger.gs — 請求書/お礼状 confirm flow
{
  const sl = addContentSlide("5.  Trigger.gs — 請求書/お礼状 送信ロジック");
  sl.addText("手作業シートの onEditInstallable がチェックボックス操作を検知。ui.alert(YES/NO) で確認後に送信を実行する。", {
    x:0.4, y:1.05, w:9.2, h:0.35, fontFace:FONT, fontSize:11, color:C.black
  });
  sl.addShape(pres.shapes.OVAL, {x:4.3, y:1.5, w:1.4, h:0.42, fill:{color:C.navy}});
  sl.addText("編集検知", {x:4.3, y:1.5, w:1.4, h:0.42, fontFace:FONT, fontSize:10, bold:true, color:C.white, align:"center", valign:"middle"});
  arrowDown(sl, 5.0, 1.92, 0.32);
  sl.addShape(pres.shapes.ROUNDED_RECTANGLE, {x:3.5, y:2.26, w:3.0, h:0.42, fill:{color:C.lorange}, line:{color:C.orange,width:1.5}, rectRadius:0.06});
  sl.addText('シートが「手作業」か？', {x:3.5, y:2.26, w:3.0, h:0.42, fontFace:FONT, fontSize:10, bold:true, color:C.black, align:"center", valign:"middle"});
  sl.addText("NO → return", {x:6.65, y:2.36, w:1.6, h:0.24, fontFace:FONT, fontSize:9, color:C.red});
  arrowDown(sl, 5.0, 2.68, 0.28);
  sl.addShape(pres.shapes.ROUNDED_RECTANGLE, {x:3.4, y:2.96, w:3.2, h:0.42, fill:{color:C.lblue}, line:{color:C.blue,width:1.5}, rectRadius:0.06});
  sl.addText("J列(受付完了) / L列(入金完了)？", {x:3.4, y:2.96, w:3.2, h:0.42, fontFace:FONT, fontSize:9.5, bold:true, color:C.black, align:"center", valign:"middle"});
  // J branch left
  sl.addText("J列 ←", {x:1.9, y:3.08, w:1.4, h:0.2, fontFace:FONT, fontSize:9, color:C.blue, align:"right"});
  sl.addShape(pres.shapes.RECTANGLE, {x:0.35, y:3.5, w:2.95, h:0.95, fill:{color:C.lblue}, line:{color:C.blue,width:1}});
  sl.addText("handleUketsuke()\n✓ON → 送信済/残数/メール確認\n→ ui.alert確認 → _doSendInvoice\n→ K列に送信日時を記録", {x:0.45, y:3.54, w:2.75, h:0.88, fontFace:FONT, fontSize:8, color:C.black, wrap:true});
  sl.addShape(pres.shapes.RECTANGLE, {x:0.35, y:4.52, w:2.95, h:0.62, fill:{color:C.lred}, line:{color:C.red,width:1}});
  sl.addText("✓OFF → K列クリア確認\n（連動で L・M もクリア）", {x:0.45, y:4.56, w:2.75, h:0.56, fontFace:FONT, fontSize:8, color:C.black, wrap:true});
  // L branch right
  sl.addText("→ L列", {x:6.7, y:3.08, w:1.0, h:0.2, fontFace:FONT, fontSize:9, color:C.green});
  sl.addShape(pres.shapes.RECTANGLE, {x:6.7, y:3.5, w:2.95, h:0.95, fill:{color:C.lgreen}, line:{color:C.green,width:1}});
  sl.addText("handleNyukin()\n前提:請求書送信済(K)\n✓ON → ui.alert確認 → _doSendNyukin\n→ M列にお礼状送信日時を記録", {x:6.8, y:3.54, w:2.75, h:0.88, fontFace:FONT, fontSize:8, color:C.black, wrap:true});
  sl.addShape(pres.shapes.RECTANGLE, {x:6.7, y:4.52, w:2.95, h:0.62, fill:{color:C.lred}, line:{color:C.red,width:1}});
  sl.addText("✓OFF → M列クリア確認", {x:6.8, y:4.56, w:2.75, h:0.56, fontFace:FONT, fontSize:8, color:C.black, wrap:true});
  sl.addText("送信前ガード _blockSendIfLowQuota()：残数が MIN_MAIL_QUOTA 未満ならチェックを戻して中断。", {x:0.35, y:5.22, w:9.3, h:0.3, fontFace:FONT, fontSize:9, color:C.orange});
}

// Slide 9: Trigger.gs — 操作ログ（監査）
{
  const sl = addContentSlide("6.  Trigger.gs — 操作ログ（監査ログ）");
  sl.addText("編集・構造変更・送信を「操作ログ」シートへ自動記録。インストール型 onEdit / onChange と送信処理から呼ばれる。", {
    x:0.4, y:1.05, w:9.2, h:0.35, fontFace:FONT, fontSize:11, color:C.black
  });
  const cbs = [
    {fn:"_logAudit(e)",caller:"onEditInstallable",action:"セル編集を記録（入力/変更/削除/一括変更）。手作業 I・K列の送信操作は除外。",fill:C.lblue,stroke:C.blue},
    {fn:"onChangeInstallable(e)",caller:"onChange トリガー",action:"行・列・シートの挿入/削除を記録。オーナー実行のみ（重複防止）。",fill:C.lgreen,stroke:C.green},
    {fn:"_logAction(...)",caller:"請求書/お礼状 送信",action:"請求書送信・お礼状送信・受付完了解除などを「操作成功/操作失敗」付きで記録。",fill:C.lorange,stroke:C.orange},
    {fn:"_auditUser(e)",caller:"各記録関数",action:"操作者メールを取得。別ドメイン/取得不可は「外部ユーザー/別ドメイン」を返す。",fill:C.lpurple,stroke:C.purple},
  ];
  cbs.forEach((c,i)=>{
    const y=1.5+i*0.86;
    sl.addShape(pres.shapes.RECTANGLE, {x:0.35, y, w:9.3, h:0.74, fill:{color:c.fill}, line:{color:c.stroke,width:1.5}, shadow:makeShadow()});
    sl.addShape(pres.shapes.RECTANGLE, {x:0.35, y, w:3.0, h:0.74, fill:{color:c.stroke}});
    sl.addText(c.fn, {x:0.45, y:y+0.08, w:2.8, h:0.32, fontFace:"Courier New", fontSize:10, bold:true, color:C.white, wrap:true});
    sl.addText("呼出: "+c.caller, {x:0.45, y:y+0.42, w:2.8, h:0.26, fontFace:FONT, fontSize:8, color:"e8eef5"});
    sl.addText(c.action, {x:3.5, y:y+0.1, w:6.0, h:0.56, fontFace:FONT, fontSize:9.5, color:C.black, valign:"middle", wrap:true});
  });
  sl.addText("記録列：日時 / 実行者 / シート / セル / 操作 / ステータス", {x:0.35, y:5.18, w:9.3, h:0.3, fontFace:FONT, fontSize:9.5, color:C.gray});
}

// Slide 10: ProjectInit.gs
{
  const sl = addContentSlide("7.  ProjectInit.gs — 初期化フロー");
  sl.addText("ROOT_FOLDER_ID 配下に年度プロジェクトを複製生成。シート・トリガー・テンプレートを一括構築する。", {
    x:0.4, y:1.05, w:9.2, h:0.35, fontFace:FONT, fontSize:11, color:C.black
  });
  const steps3 = [
    {n:"1",label:"フォルダ作成",detail:"yyyy_イベント名\nフォルダを作成"},
    {n:"2",label:"SS作成",detail:"協賛データ_…\nを作成・移動"},
    {n:"3",label:"申込み一覧",detail:"HEADERS設定\n幅/フィルター"},
    {n:"4",label:"手作業シート",detail:"ヘッダー＋サブ\nヘッダー設定"},
    {n:"5",label:"操作ログ",detail:"_getAuditSheet\nで作成"},
    {n:"6",label:"テンプレ保存",detail:"請求書/受付/\nお礼状テンプレ"},
    {n:"7",label:"ID保存",detail:"DATA_SPREAD\nSHEET_ID 書込"},
    {n:"8",label:"トリガー登録",detail:"onEdit/onOpen\n/onChange"},
  ];
  const bw=1.08, bh=1.4, gap=0.11, startX=0.28, y=1.5;
  const fills=[C.lblue,C.lgreen,C.lorange,C.lblue,C.lgreen,C.lorange,C.lblue,C.lgreen];
  const strokes=[C.blue,C.green,C.orange,C.blue,C.green,C.orange,C.blue,C.green];
  steps3.forEach((s,i)=>{
    const x=startX+i*(bw+gap);
    sl.addShape(pres.shapes.ROUNDED_RECTANGLE, {x, y, w:bw, h:bh, fill:{color:fills[i]}, line:{color:strokes[i],width:1.5}, rectRadius:0.06, shadow:makeShadow()});
    sl.addShape(pres.shapes.OVAL, {x:x+bw/2-0.2, y:y+0.05, w:0.4, h:0.4, fill:{color:strokes[i]}});
    sl.addText(s.n, {x:x+bw/2-0.2, y:y+0.05, w:0.4, h:0.4, fontFace:FONT, fontSize:12, bold:true, color:C.white, align:"center", valign:"middle"});
    sl.addText(s.label, {x:x+0.04, y:y+0.5, w:bw-0.08, h:0.46, fontFace:FONT, fontSize:8.5, bold:true, color:C.black, align:"center", wrap:true});
    sl.addText(s.detail,{x:x+0.04, y:y+0.96, w:bw-0.08, h:0.42, fontFace:FONT, fontSize:7, color:strokes[i], align:"center", wrap:true});
    if(i<steps3.length-1) arrowRight(sl, x+bw+0.01, y+bh/2, gap+0.02);
  });
  sl.addText("初期化時に SENDER_EMAIL（＝デプロイ者）を保存。請求書/お礼状はトリガー＝デプロイ者権限で送信され FROM が固定される。", {
    x:0.35, y:3.1, w:9.3, h:0.45, fontFace:FONT, fontSize:10, color:C.gray
  });
}

// Slide 11: index.html + error handling
{
  const sl = addContentSlide("8.  index.html — フォーム / エラーハンドリング");
  sl.addText("画面遷移", {x:0.35, y:1.05, w:4.2, h:0.32, fontFace:FONT, fontSize:13, bold:true, color:C.blue});
  const screens = [
    {name:"入力フォーム",cond:"初期表示・区分は受付期間で出し分け",fill:C.lblue,stroke:C.blue},
    {name:"確認画面",cond:"バリデーション通過後",fill:C.lgreen,stroke:C.green},
    {name:"完了画面",cond:"送信成功・受付番号表示",fill:C.lgreen,stroke:C.green},
    {name:"エラー画面",cond:"設定不備・残数不足",fill:C.lred,stroke:C.red},
  ];
  screens.forEach((sc,i)=>{
    const y=1.42+i*0.92;
    sl.addShape(pres.shapes.ROUNDED_RECTANGLE, {x:0.35, y, w:4.3, h:0.76, fill:{color:sc.fill}, line:{color:sc.stroke,width:1.5}, rectRadius:0.06, shadow:makeShadow()});
    sl.addText(sc.name, {x:0.45, y:y+0.05, w:4.1, h:0.3, fontFace:FONT, fontSize:12, bold:true, color:C.black});
    sl.addText(sc.cond, {x:0.45, y:y+0.37, w:4.1, h:0.34, fontFace:FONT, fontSize:9, color:sc.stroke, wrap:true});
    if(i<screens.length-2) arrowDown(sl, 2.5, y+0.76, 0.16);
  });
  sl.addText("エラーハンドリング方針", {x:4.85, y:1.05, w:4.8, h:0.32, fontFace:FONT, fontSize:13, bold:true, color:C.blue});
  const errs = [
    ["Info不在/必須空","doGet：エラーHTML＋オーナー通知"],
    ["残数不足","submit/送信：中断＋通知メール"],
    ["入力検証失敗","submitForm：例外でクライアントへ"],
    ["二重送信","K/M列の日時で送信済みを判定し抑止"],
    ["メール/PDF失敗","try/catch＋console.error で継続"],
    ["別ドメイン操作者","操作ログに「外部ユーザー/別ドメイン」"],
  ];
  errs.forEach((v,i)=>{
    const y=1.42+i*0.62;
    sl.addShape(pres.shapes.RECTANGLE, {x:4.85, y, w:4.8, h:0.54, fill:{color:i%2===0?C.lred:C.white}, line:{color:"e8c0c0",width:0.5}});
    sl.addText(v[0], {x:4.93, y:y+0.04, w:1.75, h:0.46, fontFace:FONT, fontSize:9, bold:true, color:C.red, valign:"middle", wrap:true});
    sl.addText(v[1], {x:6.72, y:y+0.04, w:2.85, h:0.46, fontFace:FONT, fontSize:8.5, color:C.black, valign:"middle", wrap:true});
  });
}

pres.writeFile({ fileName:"/Users/minhsang1601/GitClone/WebHanabi/Document/詳細設計書_WebVer199.pptx" })
  .then(()=>console.log("Done: 詳細設計書_WebVer199.pptx"))
  .catch(e=>{ console.error(e); process.exit(1); });
