"use strict";
// ─────────────────────────────────────────────────────────────────────────────
//  操作マニュアル_WebVer199.pptx 生成スクリプト
//  WebHanabi 川口花火大会 協賛管理システム（Web版 v1.99）
//  ※ MainProgam の実装に基づき最新化
//     - 手作業シートは申込み時に自動生成（受付番号の手入力は不要）
//     - 担当者列を追加：受付完了=J / 請求書日時=K / 入金完了=L / お礼状日時=M
//     - 送信確認は ui.alert（はい / いいえ）
//     - 操作ログ（監査）スライドを追加
// ─────────────────────────────────────────────────────────────────────────────
const pptxgen = require("pptxgenjs");

const VERSION = "Web Ver 1.99";
const DATESTR = "2026.06.27";

const C = {
  navy:"1a3a5c", blue:"2e6da4", lblue:"dce9f5", llblue:"f0f5fb",
  green:"27ae60", lgreen:"d5f0e0", orange:"e67e22", lorange:"fde9d4",
  red:"c0392b", lred:"fce4e4", white:"FFFFFF", gray:"7f8c8d",
  lgray:"ecf0f1", black:"222222", lyellow:"fef9e7", yellow:"f1c40f", purple:"7e57c2", lpurple:"ede7f6"
};
const FONT = "Meiryo";
const makeShadow = () => ({ type:"outer", blur:5, offset:2, color:"000000", opacity:0.12 });

const pres = new pptxgen();
pres.layout = "LAYOUT_16x9";
pres.title  = "操作マニュアル — WebHanabi v1.99";
pres.author = "WebHanabi";

function divider(num, title, sub) {
  const sl = pres.addSlide();
  sl.background = { color: C.navy };
  sl.addShape(pres.shapes.RECTANGLE, {x:0,y:0,w:0.18,h:5.625,fill:{color:C.blue}});
  sl.addShape(pres.shapes.OVAL, {x:7.6,y:-0.8,w:3,h:3,fill:{color:C.blue,transparency:55}});
  sl.addText(num, {x:0.45,y:1.2,w:2,h:1.4,fontFace:FONT,fontSize:80,bold:true,color:C.blue});
  sl.addText(title, {x:0.5,y:2.7,w:9,h:1.0,fontFace:FONT,fontSize:34,bold:true,color:C.white});
  if(sub) sl.addText(sub, {x:0.5,y:3.75,w:9,h:0.6,fontFace:FONT,fontSize:15,color:"a8c4e0"});
  return sl;
}
function content(title, sub) {
  const sl = pres.addSlide();
  sl.background = { color: C.white };
  sl.addShape(pres.shapes.RECTANGLE, {x:0,y:0,w:10,h:0.95,fill:{color:C.navy}});
  sl.addShape(pres.shapes.RECTANGLE, {x:0,y:0.95,w:10,h:0.06,fill:{color:C.blue}});
  sl.addText(title, {x:0.35,y:0.09,w:9.3,h:0.77,fontFace:FONT,fontSize:19,bold:true,color:C.white,valign:"middle"});
  if(sub) sl.addText(sub, {x:0.4,y:1.08,w:9.2,h:0.4,fontFace:FONT,fontSize:11,color:C.black});
  sl.addText(`操作マニュアル ${VERSION}`, {x:8.0,y:5.32,w:1.7,h:0.25,fontFace:FONT,fontSize:8,color:"bbbbbb",align:"right"});
  return sl;
}
function steps(sl, arr, y0) {
  // numbered vertical step list
  arr.forEach((st,i)=>{
    const y=y0+i*((4.9-y0)/arr.length);
    const h=(4.9-y0)/arr.length-0.12;
    sl.addShape(pres.shapes.RECTANGLE, {x:0.4, y, w:9.2, h, fill:{color:i%2===0?C.llblue:C.white}, line:{color:C.lblue,width:0.6}});
    sl.addShape(pres.shapes.OVAL, {x:0.52, y:y+h/2-0.23, w:0.46, h:0.46, fill:{color:C.blue}});
    sl.addText(String(i+1), {x:0.52, y:y+h/2-0.23, w:0.46, h:0.46, fontFace:FONT, fontSize:14, bold:true, color:C.white, align:"center", valign:"middle"});
    sl.addText(st, {x:1.2, y:y+0.02, w:8.3, h:h-0.04, fontFace:FONT, fontSize:11, color:C.navy, valign:"middle", wrap:true});
  });
}

// ─── 1. Cover ───────────────────────────────────────────────────────────────
{
  const sl = pres.addSlide();
  sl.background = { color: C.navy };
  for (const [x,y,r,t] of [[8.4,0.8,2.4,30],[1.1,4.8,1.5,20],[8.9,4.7,1.1,35]]) {
    sl.addShape(pres.shapes.OVAL, { x:x-r/2, y:y-r/2, w:r, h:r, fill:{color:C.blue, transparency:t} });
  }
  sl.addShape(pres.shapes.RECTANGLE, { x:0.6, y:1.45, w:0.12, h:2.6, fill:{color:C.lblue} });
  sl.addText("操作マニュアル", { x:0.88, y:1.45, w:8.5, h:1.3, fontFace:FONT, fontSize:50, bold:true, color:C.white });
  sl.addText("WebHanabi — 川口花火大会 協賛管理システム", { x:0.9, y:2.95, w:8.5, h:0.6, fontFace:FONT, fontSize:16, color:C.lblue });
  sl.addText("事務局向け 操作ガイド（Google Apps Script + Google Workspace）", { x:0.9, y:3.55, w:8.5, h:0.4, fontFace:FONT, fontSize:12, color:"8ab4cc" });
  sl.addText(`${VERSION}　／　${DATESTR}`, { x:0.9, y:4.65, w:8, h:0.4, fontFace:FONT, fontSize:12, color:"aaaaaa" });
}

// ─── 2. 本書の対象読者 ──────────────────────────────────────────────────────
{
  const sl = content("本書の対象読者");
  const cards = [
    {t:"事務局（商工会議所職員）", d:"申込みデータの確認、請求書・お礼状の送信、入金確認を行う方。", c:C.blue},
    {t:"管理者（デプロイ者）", d:"初期セットアップ・Info 設定・トリガー登録・再デプロイを行う方。", c:C.orange},
    {t:"協賛者（参考）", d:"申込みフォームの利用方法（第2章）が該当します。", c:C.green},
  ];
  cards.forEach((c,i)=>{
    const y=1.5+i*1.25;
    sl.addShape(pres.shapes.RECTANGLE, {x:0.5, y, w:9.0, h:1.05, fill:{color:C.white}, line:{color:c.c,width:1.5}, shadow:makeShadow()});
    sl.addShape(pres.shapes.RECTANGLE, {x:0.5, y, w:0.12, h:1.05, fill:{color:c.c}});
    sl.addText(c.t, {x:0.75, y:y+0.12, w:8.5, h:0.4, fontFace:FONT, fontSize:15, bold:true, color:C.navy});
    sl.addText(c.d, {x:0.75, y:y+0.55, w:8.5, h:0.45, fontFace:FONT, fontSize:11.5, color:"444444", wrap:true});
  });
}

// ─── 3. 目次 ────────────────────────────────────────────────────────────────
{
  const sl = content("目次");
  const items = [
    "1. 初期セットアップ", "2. 申込みフォームの使い方", "3. 申込みデータの管理（手作業シート）",
    "4. 請求書・お礼状メールの送信", "5. 操作ログの確認", "6. メール残数の管理", "7. よくある質問（FAQ）"
  ];
  items.forEach((it,i)=>{
    const y=1.35+i*0.55;
    sl.addShape(pres.shapes.RECTANGLE, {x:0.7, y, w:8.6, h:0.46, fill:{color:i%2===0?C.llblue:C.white}, line:{color:C.lblue,width:0.6}});
    sl.addShape(pres.shapes.RECTANGLE, {x:0.7, y, w:0.1, h:0.46, fill:{color:C.blue}});
    sl.addText(it, {x:1.0, y, w:8.2, h:0.46, fontFace:FONT, fontSize:13, bold:true, color:C.navy, valign:"middle"});
  });
}

// ─── 4. 章1 divider ─────────────────────────────────────────────────────────
divider("1", "初期セットアップ", "管理者が最初に1回だけ行う設定作業");

// ─── 5. 初期セットアップの流れ ──────────────────────────────────────────────
{
  const sl = content("初期セットアップの流れ");
  const flow = [
    ["1","Info シートに\n設定値を入力"],["2","メニューから\nプロジェクト初期化"],["3","フォルダ・シート\n自動生成"],
    ["4","トリガー\n自動登録"],["5","Webアプリ\nとしてデプロイ"],["6","公開URLを\n協賛者に共有"],
  ];
  const bw=1.42, bh=1.4, gap=0.13, x0=0.35, y=1.7;
  flow.forEach((f,i)=>{
    const x=x0+i*(bw+gap);
    sl.addShape(pres.shapes.ROUNDED_RECTANGLE, {x, y, w:bw, h:bh, fill:{color:C.lblue}, line:{color:C.blue,width:1.5}, rectRadius:0.07, shadow:makeShadow()});
    sl.addShape(pres.shapes.OVAL, {x:x+bw/2-0.22, y:y+0.08, w:0.44, h:0.44, fill:{color:C.blue}});
    sl.addText(f[0], {x:x+bw/2-0.22, y:y+0.08, w:0.44, h:0.44, fontFace:FONT, fontSize:14, bold:true, color:C.white, align:"center", valign:"middle"});
    sl.addText(f[1], {x:x+0.06, y:y+0.6, w:bw-0.12, h:0.72, fontFace:FONT, fontSize:10, bold:true, color:C.navy, align:"center", valign:"middle", wrap:true});
    if(i<flow.length-1) sl.addText("▶", {x:x+bw-0.02, y:y+bh/2-0.1, w:0.16, h:0.2, fontFace:FONT, fontSize:10, color:C.gray, align:"center"});
  });
  sl.addText("メニュー位置：スプレッドシート上部「📋 協賛管理 → ⚙️ 初期設定 → プロジェクト初期化」", {x:0.4, y:3.4, w:9.2, h:0.4, fontFace:FONT, fontSize:11, bold:true, color:C.blue});
  sl.addShape(pres.shapes.RECTANGLE, {x:0.4, y:3.95, w:9.2, h:0.85, fill:{color:C.lyellow}, line:{color:C.yellow,width:1}});
  sl.addText("※ 一度完了すれば次回以降は不要。設定値を変更した場合は「Info設定をキャッシュ更新」を実行（必要に応じて再デプロイ）。\n※ メールテンプレートは「📋 協賛管理 → メールテンプレ保存」で保存できます。", {x:0.55, y:4.0, w:8.9, h:0.75, fontFace:FONT, fontSize:10.5, color:"7d6608", valign:"middle", wrap:true});
}

// ─── 6. Info シート 主要設定項目 ────────────────────────────────────────────
{
  const sl = content("Info シート — 主要設定項目");
  const keys = [
    ["EVENT_NAME","第6回 川口花火大会","イベント名（フォーム・帳票に表示）"],
    ["OFFICE_EMAIL","office@example.com","事務局メール（通知先）"],
    ["PAYMENT_DUE","9月18日（金）","入金期限"],
    ["ORG_NAME / ORG_REP","実行委員会 / 委員長 氏名","発行者組織名・代表者名"],
    ["BANK_NAME/NO/HOLDER/REP","○○銀行 / 口座番号 / 名義","振込先銀行情報"],
    ["PRICE_S 〜 PRICE_E","2000000 〜 100000","各区分の協賛金額（円）"],
    ["INVOICE_REG_NO","T9700150122003","インボイス登録番号（T+13桁）"],
    ["HANKO_FILE_ID / BG_IMAGE_ID","Drive ファイルID","印影PNG / フォーム背景画像"],
    ["ROOT_FOLDER_ID","Drive フォルダID","プロジェクト保存先フォルダ"],
    ["KUBUN_SA / KUBUN_BCDE _START/END","日時","区分ごとの受付期間"],
    ["MIN_MAIL_QUOTA","5（既定）","メール残数の停止閾値"],
  ];
  const hdr = ["設定キー","入力例","説明"].map(t=>({text:t,options:{fill:{color:C.navy},color:C.white,bold:true}}));
  const rows = [hdr, ...keys.map((r,i)=>[
    {text:r[0],options:{fill:{color:i%2===0?"eef4fb":C.white},color:C.blue,bold:true}},
    {text:r[1],options:{fill:{color:i%2===0?"eef4fb":C.white},color:"555555"}},
    {text:r[2],options:{fill:{color:i%2===0?"eef4fb":C.white},color:C.navy}},
  ])];
  sl.addTable(rows, {x:0.35, y:1.25, w:9.3, colW:[3.0,2.6,3.7], border:{pt:0.5,color:"cccccc"}, fontFace:FONT, fontSize:9.5, rowH:0.34});
}

// ─── 7. 章2 divider ─────────────────────────────────────────────────────────
divider("2", "申込みフォームの使い方", "協賛者が公開URLから入力・送信する");

// ─── 8. 入力項目の説明 ──────────────────────────────────────────────────────
{
  const sl = content("フォーム入力項目", "必須項目は全て入力。フリガナは全角カタカナ、郵便番号7桁・電話9〜11桁。");
  const fields = [
    ["会社名・団体名","必須","代表者役職","任意"],
    ["会社名（フリガナ）","必須","代表者役職（フリガナ）","任意"],
    ["代表者名 / フリガナ","必須","担当者名 / フリガナ","必須"],
    ["郵便番号(7桁) / 住所","必須","電話番号(9〜11桁)","必須"],
    ["メールアドレス","必須","協賛区分","必須・期間内のみ"],
    ["会社HP URL","任意","掲載名（任意）","任意"],
    ["利用規約同意","必須・最下部スクロール後にチェック","",""],
  ];
  const hdr = ["項目","区分","項目","区分"].map(t=>({text:t,options:{fill:{color:C.navy},color:C.white,bold:true}}));
  const rows = [hdr, ...fields.map((r,i)=>r.map((v,j)=>({
    text:v, options:{fill:{color:i%2===0?"eef4fb":C.white}, color:(j%2===0)?C.navy:"666666", bold:(j%2===0)}
  })))];
  sl.addTable(rows, {x:0.4, y:1.55, w:9.2, colW:[2.9,1.7,2.9,1.7], border:{pt:0.5,color:"cccccc"}, fontFace:FONT, fontSize:10.5, rowH:0.44});
}

// ─── 9. 申込み後の流れ ──────────────────────────────────────────────────────
{
  const sl = content("申込み後の自動処理の流れ");
  steps(sl, [
    "協賛者がフォームを送信すると、サーバー側で郵便番号・電話番号を検証します。",
    "「協賛申込み一覧」シートに1行追記され、受付番号が自動採番されます（例：KWGC0627102030123）。",
    "「手作業」シートにも自動で1行が生成され、B〜I列は XLOOKUP で自動表示されます（手入力は不要）。",
    "区分が B〜E の場合：申込み直後に「申込受理書兼請求書」PDFを添付したメールを自動送信します。",
    "区分が S・A の場合：受付確認メール（添付なし）のみ送信し、請求書は後日 事務局が送信します。",
  ], 1.35);
}

// ─── 10. 章3 divider ────────────────────────────────────────────────────────
divider("3", "申込みデータの管理", "手作業シートでステータスを管理する");

// ─── 11. 手作業シートの見方 ─────────────────────────────────────────────────
{
  const sl = content("手作業シートの見方（13列）", "申込み時に自動生成。担当者が操作するのは J列・L列のチェックボックスのみ。");
  const cols = [
    {c:"A",l:"受付番号",t:"自動連携",f:C.lorange,s:C.orange},
    {c:"B",l:"区分",t:"自動",f:C.lblue,s:C.blue},
    {c:"C",l:"電話",t:"自動",f:C.lblue,s:C.blue},
    {c:"D",l:"会社名",t:"自動",f:C.lblue,s:C.blue},
    {c:"E",l:"住所",t:"自動",f:C.lblue,s:C.blue},
    {c:"F",l:"代表者",t:"自動",f:C.lblue,s:C.blue},
    {c:"G",l:"担当者★",t:"自動",f:C.lyellow,s:C.orange},
    {c:"H",l:"メール",t:"自動",f:C.lblue,s:C.blue},
    {c:"I",l:"URL",t:"自動",f:C.lblue,s:C.blue},
    {c:"J",l:"受付完了",t:"☑手動",f:C.lgreen,s:C.green},
    {c:"K",l:"請求書\n送信日時",t:"自動",f:C.lyellow,s:C.orange},
    {c:"L",l:"入金完了",t:"☑手動",f:C.lgreen,s:C.green},
    {c:"M",l:"お礼状\n送信日時",t:"自動",f:C.lyellow,s:C.orange},
  ];
  const cw=0.715, y0=1.65;
  cols.forEach((c,i)=>{
    const x=0.32+i*cw;
    sl.addShape(pres.shapes.RECTANGLE, {x, y:y0, w:cw-0.04, h:0.36, fill:{color:c.s}});
    sl.addText(c.c, {x, y:y0, w:cw-0.04, h:0.36, fontFace:FONT, fontSize:11, bold:true, color:C.white, align:"center", valign:"middle"});
    sl.addShape(pres.shapes.RECTANGLE, {x, y:y0+0.36, w:cw-0.04, h:0.95, fill:{color:c.f}, line:{color:c.s,width:0.5}});
    sl.addText(c.l, {x, y:y0+0.4, w:cw-0.04, h:0.55, fontFace:FONT, fontSize:7.5, bold:true, color:C.black, align:"center", wrap:true});
    sl.addText(c.t, {x, y:y0+0.95, w:cw-0.04, h:0.32, fontFace:FONT, fontSize:7, color:c.s, align:"center"});
  });
  // legend
  const legend = [["自動連携 / XLOOKUP（B〜I）",C.lblue],["★ 担当者（v1.99 で追加）",C.lyellow],["☑ チェックボックス（手動）",C.lgreen]];
  legend.forEach((g,i)=>{
    const x=0.4+i*3.15;
    sl.addShape(pres.shapes.RECTANGLE, {x, y:3.2, w:0.3, h:0.3, fill:{color:g[1]}, line:{color:C.gray,width:0.5}});
    sl.addText(g[0], {x:x+0.4, y:3.2, w:2.7, h:0.3, fontFace:FONT, fontSize:9.5, color:C.navy, valign:"middle"});
  });
  sl.addShape(pres.shapes.RECTANGLE, {x:0.4, y:3.7, w:9.2, h:1.1, fill:{color:C.llblue}, line:{color:C.lblue,width:0.8}});
  sl.addText([
    {text:"操作のポイント",options:{bold:true,breakLine:true,color:C.blue,fontSize:12}},
    {text:"・J列（受付完了）にチェック → 請求書を送信（K列に送信日時が自動記録）",options:{breakLine:true,fontSize:10.5}},
    {text:"・L列（入金完了）にチェック → お礼状を送信（M列に送信日時が自動記録）",options:{breakLine:true,fontSize:10.5}},
    {text:"・チェックを外すと、対応する日時のクリア確認が表示されます",options:{fontSize:10.5}},
  ], {x:0.6, y:3.78, w:8.9, h:0.95, fontFace:FONT, color:C.navy, valign:"middle"});
}

// ─── 12. 章4 divider ────────────────────────────────────────────────────────
divider("4", "請求書・お礼状の送信", "チェックボックス操作で確認後に送信");

// ─── 13. メール送信タイミング一覧 ─────────────────────────────────────────
{
  const sl = content("メール送信タイミング一覧（4種）");
  const cards = [
    {t:"受付確認＋請求書",who:"B〜E 区分",when:"申込み直後（自動）",att:"申込受理書兼請求書PDF",c:C.blue},
    {t:"受付確認のみ",who:"S・A 区分",when:"申込み直後（自動）",att:"添付なし",c:C.green},
    {t:"請求書 送付",who:"S・A 区分",when:"J列(受付完了)チェック時",att:"申込受理書兼請求書PDF",c:C.purple},
    {t:"お礼状",who:"全区分",when:"L列(入金完了)チェック時",att:"お礼状PDF",c:C.orange},
  ];
  cards.forEach((m,i)=>{
    const col=i%2, row=Math.floor(i/2);
    const x=0.4+col*4.7, y=1.3+row*1.95;
    sl.addShape(pres.shapes.RECTANGLE, {x, y, w:4.45, h:1.75, fill:{color:C.white}, line:{color:m.c,width:1.5}, shadow:makeShadow()});
    sl.addShape(pres.shapes.RECTANGLE, {x, y, w:4.45, h:0.5, fill:{color:m.c}});
    sl.addText(m.t, {x:x+0.15, y, w:4.15, h:0.5, fontFace:FONT, fontSize:14, bold:true, color:C.white, valign:"middle"});
    sl.addText([
      {text:"対象：",options:{bold:true}},{text:m.who,options:{breakLine:true}},
      {text:"タイミング：",options:{bold:true}},{text:m.when,options:{breakLine:true}},
      {text:"添付：",options:{bold:true}},{text:m.att},
    ], {x:x+0.18, y:y+0.6, w:4.1, h:1.05, fontFace:FONT, fontSize:11, color:C.navy, valign:"middle"});
  });
}

// ─── 14. 請求書送信の手順（S・A） ──────────────────────────────────────────
{
  const sl = content("請求書メール送信の手順（S・A 区分）");
  steps(sl, [
    "「手作業」シートで、B列が S または A の対象行を確認します。",
    "J列（受付完了）のチェックボックスをクリックして ON にします。",
    "確認メッセージ「申込受理書兼請求書を送信します。よろしいですか？」が表示されます。",
    "「はい」をクリックすると送信します（「いいえ」で中止し、チェックは自動で戻ります）。",
    "送信後、K列（請求書送信日時）に日時が自動記録されます。",
  ], 1.3);
  sl.addShape(pres.shapes.RECTANGLE, {x:0.4, y:4.55, w:9.2, h:0.55, fill:{color:C.lyellow}, line:{color:C.yellow,width:1}});
  sl.addText("二重送信防止：K列に日時が入っている行を再チェックすると「送信済み」の警告が出て送信されません。", {x:0.55, y:4.55, w:8.9, h:0.55, fontFace:FONT, fontSize:10, color:"7d6608", valign:"middle"});
}

// ─── 15. 入金確認とお礼状送信 ───────────────────────────────────────────────
{
  const sl = content("入金確認とお礼状送信の手順");
  steps(sl, [
    "銀行の入金を確認し、振込人名と受付番号（または会社名）を照合します。",
    "「手作業」シートで対象行を開き、K列（請求書送信日時）に値があることを確認します。",
    "L列（入金完了）のチェックボックスをクリックして ON にします。",
    "確認メッセージ「お礼状を送信します。よろしいですか？」で「はい」を選びます。",
    "送信後、M列（お礼状送信日時）に日時が自動記録されます。",
  ], 1.3);
  sl.addShape(pres.shapes.RECTANGLE, {x:0.4, y:4.55, w:9.2, h:0.55, fill:{color:C.lred}, line:{color:C.red,width:1}});
  sl.addText("⚠ 前提条件：K列（請求書送信日時）が空の行は、L列（入金完了）をチェックしてもお礼状は送信できません（請求書未送信のため）。", {x:0.55, y:4.55, w:8.9, h:0.55, fontFace:FONT, fontSize:10, color:C.red, valign:"middle"});
}

// ─── 16. 章5 操作ログ ───────────────────────────────────────────────────────
{
  const sl = content("操作ログ（監査ログ）の確認");
  sl.addText("「操作ログ」シートに、誰が・いつ・どのセルに・何をしたかが自動で記録されます。トラブル時の確認に利用します。", {x:0.4, y:1.1, w:9.2, h:0.4, fontFace:FONT, fontSize:11, color:C.black});
  const cols = [
    ["日時","操作した日時（JST）"],
    ["実行者","操作者のメールアドレス"],
    ["シート","操作対象シート名"],
    ["セル","対象セルの位置（例：J6）"],
    ["操作","請求書送信／お礼状送信／入力／変更／削除 など"],
    ["ステータス","操作成功 / 操作失敗"],
  ];
  const hdr = ["列","内容"].map(t=>({text:t,options:{fill:{color:C.navy},color:C.white,bold:true}}));
  const rows = [hdr, ...cols.map((r,i)=>[
    {text:r[0],options:{fill:{color:i%2===0?"eef4fb":C.white},color:C.blue,bold:true}},
    {text:r[1],options:{fill:{color:i%2===0?"eef4fb":C.white},color:C.navy}},
  ])];
  sl.addTable(rows, {x:0.4, y:1.6, w:9.2, colW:[1.8,7.4], border:{pt:0.5,color:"cccccc"}, fontFace:FONT, fontSize:11, rowH:0.42});
  sl.addShape(pres.shapes.RECTANGLE, {x:0.4, y:4.45, w:9.2, h:0.65, fill:{color:C.lyellow}, line:{color:C.yellow,width:1}});
  sl.addText("「実行者」が「外部ユーザー/別ドメイン」と表示される場合：操作者が 1110hanabi.com 以外のアカウントでログインしているためです（Google の仕様でメールを取得できません）。同ドメインのアカウントで操作すると氏名が記録されます。", {x:0.55, y:4.45, w:8.9, h:0.65, fontFace:FONT, fontSize:9.5, color:"7d6608", valign:"middle", wrap:true});
}

// ─── 17. 章6 メール残数 ─────────────────────────────────────────────────────
{
  const sl = content("メール残数（クォータ）の管理");
  sl.addText("Gmail の1日あたり送信上限を自動監視します。残数が Info の MIN_MAIL_QUOTA を下回ると通知・停止します。", {x:0.4, y:1.1, w:9.2, h:0.4, fontFace:FONT, fontSize:11, color:C.black});
  const states = [
    {t:"通常", cond:"残数 > 閾値", act:"通常通り動作・対応不要", c:C.green, f:C.lgreen},
    {t:"警告", cond:"残数 ≤ 閾値", act:"オーナーへ警告メール。フォームは停止し受付不可。", c:C.orange, f:C.lorange},
    {t:"停止", cond:"残数 不足のまま", act:"翌日（太平洋時間の深夜）の自動リセットを待つ。Workspace で上限増。", c:C.red, f:C.lred},
  ];
  states.forEach((s,i)=>{
    const y=1.6+i*1.1;
    sl.addShape(pres.shapes.RECTANGLE, {x:0.4, y, w:9.2, h:0.95, fill:{color:s.f}, line:{color:s.c,width:1.2}});
    sl.addShape(pres.shapes.RECTANGLE, {x:0.4, y, w:1.5, h:0.95, fill:{color:s.c}});
    sl.addText(s.t, {x:0.4, y, w:1.5, h:0.95, fontFace:FONT, fontSize:16, bold:true, color:C.white, align:"center", valign:"middle"});
    sl.addText([{text:"条件： ",options:{bold:true}},{text:s.cond,options:{breakLine:true}},{text:"動作： ",options:{bold:true}},{text:s.act}],
      {x:2.05, y:y+0.08, w:7.4, h:0.8, fontFace:FONT, fontSize:11, color:C.navy, valign:"middle", wrap:true});
  });
}

// ─── 18. FAQ ────────────────────────────────────────────────────────────────
{
  const sl = content("よくある質問（FAQ）");
  const qa = [
    ["申込み後にメールが届かない","①迷惑メールフォルダを確認。②事務局のGmail残数が上限の可能性（翌日以降に届く / 手動連絡）。"],
    ["フォームで区分が選択できない","受付期間外の区分は非表示。Info の KUBUN_SA / KUBUN_BCDE の日時設定を確認。"],
    ["手作業シートにデータが出ない","受付番号のA列が正しいか確認。XLOOKUP は「協賛申込み一覧」から自動取得します。"],
    ["L列（入金完了）にチェックできない","K列（請求書送信日時）が空でないか確認。空の場合は先に請求書を送信。"],
    ["実行者が『外部ユーザー/別ドメイン』","操作者が別ドメインのアカウント。同ドメイン（1110hanabi.com）でログインして操作してください。"],
  ];
  qa.forEach((r,i)=>{
    const y=1.25+i*0.78;
    sl.addShape(pres.shapes.RECTANGLE, {x:0.4, y, w:9.2, h:0.7, fill:{color:i%2===0?C.llblue:C.white}, line:{color:C.lblue,width:0.6}});
    sl.addShape(pres.shapes.OVAL, {x:0.5, y:y+0.18, w:0.34, h:0.34, fill:{color:C.blue}});
    sl.addText("Q", {x:0.5, y:y+0.18, w:0.34, h:0.34, fontFace:FONT, fontSize:12, bold:true, color:C.white, align:"center", valign:"middle"});
    sl.addText(r[0], {x:0.95, y:y+0.04, w:8.5, h:0.3, fontFace:FONT, fontSize:11, bold:true, color:C.navy, valign:"middle"});
    sl.addText("A："+r[1], {x:0.95, y:y+0.34, w:8.55, h:0.34, fontFace:FONT, fontSize:9.5, color:"444444", valign:"middle", wrap:true});
  });
}

// ─── 19. お問い合わせ（クロージング） ───────────────────────────────────────
{
  const sl = pres.addSlide();
  sl.background = { color: C.navy };
  sl.addShape(pres.shapes.OVAL, {x:-0.6,y:3.4,w:3,h:3,fill:{color:C.blue,transparency:65}});
  sl.addShape(pres.shapes.OVAL, {x:8.2,y:-0.6,w:2.6,h:2.6,fill:{color:C.lblue,transparency:70}});
  sl.addText("ご不明な点は", {x:0.6, y:1.5, w:9, h:0.7, fontFace:FONT, fontSize:30, bold:true, color:C.white});
  sl.addText("お気軽に事務局へご連絡ください", {x:0.6, y:2.25, w:9, h:0.7, fontFace:FONT, fontSize:24, bold:true, color:C.lblue});
  sl.addText("設定値・連絡先は Info シート（OFFICE_EMAIL / ORG_TEL / OFFICE_HOURS）に登録されています。", {x:0.6, y:3.3, w:9, h:0.5, fontFace:FONT, fontSize:12, color:"d6e4f0"});
  sl.addText(`WebHanabi — 川口花火大会 協賛管理システム ｜ 操作マニュアル ${VERSION} ｜ ${DATESTR}`, {x:0.6, y:5.0, w:9, h:0.4, fontFace:FONT, fontSize:10.5, color:"aaaaaa"});
}

pres.writeFile({ fileName: "/Users/minhsang1601/GitClone/WebHanabi/Document/操作マニュアル_WebVer199.pptx" })
  .then(() => console.log("Done: 操作マニュアル_WebVer199.pptx"))
  .catch(e => { console.error(e); process.exit(1); });
