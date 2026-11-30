"use strict";
// ─────────────────────────────────────────────────────────────────────────────
//  要件定義書_WebVer199.pptx 生成スクリプト
//  WebHanabi 川口花火大会 協賛管理システム（Web版 v1.99）
//  ※ 既存「協賛管理システム_要件定義書.pptx」を踏襲しつつ、
//     実装済み Web 版（GAS）の要件に最新化（座席自動割当等の未実装機能は拡張案へ）
// ─────────────────────────────────────────────────────────────────────────────
const pptxgen = require("pptxgenjs");

const VERSION = "Web Ver 1.99";
const DATESTR = "2026.06.27";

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
pres.title  = "要件定義書 — WebHanabi v1.99";
pres.author = "川口YEG / WebHanabi";

function content(title, sub) {
  const sl = pres.addSlide();
  sl.background = { color: C.white };
  sl.addShape(pres.shapes.RECTANGLE, { x:0, y:0, w:10, h:0.95, fill:{color:C.navy} });
  sl.addShape(pres.shapes.RECTANGLE, { x:0, y:0.95, w:10, h:0.06, fill:{color:C.blue} });
  sl.addText(title, { x:0.35, y:0.08, w:9.3, h:0.79, fontFace:FONT, fontSize:22, bold:true, color:C.white, valign:"middle" });
  if (sub) sl.addText(sub, { x:0.4, y:1.08, w:9.2, h:0.4, fontFace:FONT, fontSize:11, color:C.black });
  sl.addText(`川口YEG 協賛管理システム 要件定義書 ${VERSION}`, { x:0.4, y:5.3, w:9.2, h:0.28, fontFace:FONT, fontSize:8.5, color:"aaaaaa" });
  return sl;
}

// ─── SLIDE 1 — Cover ─────────────────────────────────────────────────────────
{
  const sl = pres.addSlide();
  sl.background = { color: C.navy };
  for (const [x,y,r,t] of [[8.5,0.8,2.4,30],[1.0,4.8,1.5,20],[8.9,4.7,1.1,35]]) {
    sl.addShape(pres.shapes.OVAL, { x:x-r/2, y:y-r/2, w:r, h:r, fill:{color:C.blue, transparency:t} });
  }
  sl.addShape(pres.shapes.RECTANGLE, { x:0.6, y:1.45, w:0.12, h:2.6, fill:{color:C.lblue} });
  sl.addText("KAWAGUCHI YEG", { x:0.9, y:1.0, w:8, h:0.4, fontFace:FONT, fontSize:13, color:"8ab4cc", charSpacing:2 });
  sl.addText("要件定義書", { x:0.88, y:1.45, w:8.5, h:1.3, fontFace:FONT, fontSize:52, bold:true, color:C.white });
  sl.addText("協賛管理システム（Web版） — Requirements Specification", { x:0.9, y:2.95, w:8.5, h:0.6, fontFace:FONT, fontSize:16, color:C.lblue });
  sl.addText("Google Apps Script + Google Workspace", { x:0.9, y:3.55, w:8.5, h:0.4, fontFace:FONT, fontSize:12, color:"8ab4cc" });
  sl.addText(`${VERSION}　／　${DATESTR}　／　川口YEG`, { x:0.9, y:4.65, w:8, h:0.4, fontFace:FONT, fontSize:12, color:"aaaaaa" });
}

// ─── SLIDE 2 — 目次 ──────────────────────────────────────────────────────────
{
  const sl = content("目次");
  const items = [
    "システム概要", "導入の目的", "現状の課題", "解決方針",
    "業務フロー（To-Be）", "機能要件 一覧", "協賛区分と申込み方式", "申込みフォーム入力項目",
    "データ・シート構成", "画面・帳票要件", "権限・セキュリティ要件", "非機能要件",
    "想定リスクと対策", "今後の拡張案", "まとめ"
  ];
  const perCol = Math.ceil(items.length / 2);
  const colX = [0.6, 5.3], startY = 1.25, rowH = 0.4;
  items.forEach((item, i) => {
    const col = Math.floor(i / perCol), row = i % perCol;
    const x = colX[col], y = startY + row * rowH;
    sl.addShape(pres.shapes.OVAL, { x, y, w: 0.34, h: 0.34, fill: { color: C.blue }, line:{width:0} });
    sl.addText(String(i + 1), { x, y, w: 0.34, h: 0.34, fontSize: 11, bold: true, color: C.white, fontFace: FONT, align: "center", valign: "middle" });
    sl.addText(item, { x: x + 0.45, y, w: 4.2, h: 0.34, fontSize: 13, color: C.navy, fontFace: FONT, valign: "middle" });
  });
}

// ─── SLIDE 3 — システム概要 ──────────────────────────────────────────────────
{
  const sl = content("01　システム概要",
    "花火大会の協賛管理を GAS + Google Workspace で一気通貫に自動化する Web システム。");
  // attributes table
  const attrs = [
    ["システム名", "川口YEG 協賛管理システム（Web版 v1.99）"],
    ["発注主体", "川口商工会議所青年部（川口YEG）"],
    ["請求書発行元", "川口花火大会実行委員会（インボイス登録番号あり）"],
    ["基盤", "GAS Web アプリ ＋ スプレッドシート UI"],
    ["利用形態", "毎年プロジェクトを複製して即運用"],
  ];
  const hdr = ["項目","内容"].map(t=>({text:t,options:{fill:{color:C.navy},color:C.white,bold:true}}));
  const rows = [hdr, ...attrs.map((r,i)=>[
    {text:r[0],options:{fill:{color:i%2===0?"eef4fb":C.white},color:C.blue,bold:true}},
    {text:r[1],options:{fill:{color:i%2===0?"eef4fb":C.white},color:C.navy}},
  ])];
  sl.addTable(rows, {x:0.4, y:1.6, w:5.6, colW:[1.7,3.9], border:{pt:0.5,color:"cccccc"}, fontFace:FONT, fontSize:10.5, rowH:0.45});
  // roles
  sl.addText("利用者と役割", {x:6.3, y:1.55, w:3.3, h:0.35, fontFace:FONT, fontSize:13, bold:true, color:C.blue});
  const roles = [
    {t:"事務局（商工会議所職員）", d:"データ管理・請求書/お礼状送信・入金確認", c:C.blue},
    {t:"協賛者（企業・団体）", d:"フォーム入力のみ（Googleアカウント不要）", c:C.green},
    {t:"管理者（デプロイ者）", d:"初期化・トリガー・設定・コード保守", c:C.orange},
  ];
  roles.forEach((r,i)=>{
    const y=2.0+i*1.0;
    sl.addShape(pres.shapes.RECTANGLE, {x:6.3, y, w:3.35, h:0.85, fill:{color:C.white}, line:{color:r.c,width:1.5}, shadow:makeShadow()});
    sl.addShape(pres.shapes.RECTANGLE, {x:6.3, y, w:0.1, h:0.85, fill:{color:r.c}});
    sl.addText([{text:r.t,options:{bold:true,breakLine:true,fontSize:11}},{text:r.d,options:{fontSize:9.5}}],
      {x:6.5, y:y+0.06, w:3.05, h:0.74, fontFace:FONT, color:C.navy, valign:"middle"});
  });
}

// ─── SLIDE 4 — 導入の目的 ────────────────────────────────────────────────────
{
  const sl = content("02　システム導入の目的", "業務効率化・運用負荷軽減を実現する5つの目的を定義する。");
  const goals = [
    ["01", "転記業務の撤廃", "協賛者の直接入力で一次データの精度を担保し、手転記をなくす。"],
    ["02", "帳票のPDF・メール化", "申込受理書兼請求書・お礼状をPDFでメール送付し、印刷・郵送をゼロに。"],
    ["03", "ステータス一元管理", "受付完了・請求書送信・入金完了・お礼状送信を1シートで管理。"],
    ["04", "送信ミスの防止", "残数監視・二重送信抑止・操作ログで誤送信と対応漏れを防止。"],
    ["05", "毎年の即運用", "プロジェクト初期化で年度一式を自動構築し、立ち上げ工数を撤廃。"],
  ];
  goals.forEach((g,i)=>{
    const y=1.5+i*0.74;
    sl.addShape(pres.shapes.RECTANGLE, {x:0.4, y, w:9.2, h:0.66, fill:{color:i%2===0?C.llblue:C.white}, line:{color:C.lblue,width:0.6}});
    sl.addShape(pres.shapes.OVAL, {x:0.5, y:y+0.1, w:0.46, h:0.46, fill:{color:C.blue}});
    sl.addText(g[0], {x:0.5, y:y+0.1, w:0.46, h:0.46, fontFace:FONT, fontSize:13, bold:true, color:C.white, align:"center", valign:"middle"});
    sl.addText(g[1], {x:1.1, y:y+0.04, w:2.7, h:0.58, fontFace:FONT, fontSize:12, bold:true, color:C.navy, valign:"middle"});
    sl.addText(g[2], {x:3.9, y:y+0.04, w:5.6, h:0.58, fontFace:FONT, fontSize:10, color:"444444", valign:"middle", wrap:true});
  });
}

// ─── SLIDE 5 — 現状の課題 ────────────────────────────────────────────────────
{
  const sl = content("03　現状の課題", "手作業中心の運用により、工数・転記ミス・対応漏れの構造的課題が発生している。");
  const cs = [
    ["C-1","協賛情報をメールで受信し、職員がExcelへ手作業で転記","工数大・転記ミス"],
    ["C-2","請求書・お礼状を1件ずつ作成しメール/印刷郵送","工数大・送付漏れ"],
    ["C-3","入金状況の管理が個別ファイル・記憶依存","進捗不透明・督促漏れ"],
    ["C-4","送付状況（請求書/お礼状）の追跡が困難","二重送付・未送付"],
    ["C-5","誰がいつ操作したかの記録が残らない","責任追跡が困難"],
    ["C-6","毎年同じ仕組みを再構築している","立ち上げ工数の固定発生"],
  ];
  const hdr = ["No.","課題内容","影響"].map(t=>({text:t,options:{fill:{color:C.navy},color:C.white,bold:true}}));
  const rows = [hdr, ...cs.map((r,i)=>[
    {text:r[0],options:{fill:{color:i%2===0?C.lred:C.white},color:C.red,bold:true}},
    {text:r[1],options:{fill:{color:i%2===0?C.lred:C.white},color:C.navy}},
    {text:r[2],options:{fill:{color:i%2===0?C.lred:C.white},color:"444444"}},
  ])];
  sl.addTable(rows, {x:0.4, y:1.6, w:9.2, colW:[0.8,5.8,2.6], border:{pt:0.5,color:"e0c0c0"}, fontFace:FONT, fontSize:11, rowH:0.5});
}

// ─── SLIDE 6 — 解決方針 ──────────────────────────────────────────────────────
{
  const sl = content("04　解決方針", "5つのコンポーネントで現状課題を構造的に解消する（Web版で実装済み）。");
  const comps = [
    {n:"01 FRONT", t:"入力フロント", d:"GAS Webアプリ（HtmlService）。\n公開URLで協賛者が直接入力。", c:C.blue},
    {n:"02 STORE", t:"データストア", d:"スプレッドシートを正DBとして運用。\n手作業シートが XLOOKUP で連携。", c:C.green},
    {n:"03 DOCUMENT", t:"帳票自動生成", d:"HTML→PDF生成→印影差込→\nGmail送付（請求書・お礼状）。", c:C.orange},
    {n:"04 STATUS", t:"ステータス管理", d:"受付完了・請求書・入金・お礼状を\nチェックボックス＋日時で管理。", c:C.purple},
    {n:"05 AUDIT", t:"監査・複製", d:"操作ログで証跡を記録。\nプロジェクト初期化で毎年複製。", c:C.navy},
  ];
  comps.forEach((c,i)=>{
    const col=i%3, row=Math.floor(i/3);
    const x=0.4+col*3.12, y=1.55+row*1.7;
    sl.addShape(pres.shapes.RECTANGLE, {x, y, w:2.95, h:1.55, fill:{color:C.white}, line:{color:c.c,width:1.5}, shadow:makeShadow()});
    sl.addShape(pres.shapes.RECTANGLE, {x, y, w:2.95, h:0.42, fill:{color:c.c}});
    sl.addText(c.n, {x:x+0.1, y, w:2.75, h:0.42, fontFace:FONT, fontSize:10, bold:true, color:C.white, valign:"middle"});
    sl.addText(c.t, {x:x+0.12, y:y+0.5, w:2.7, h:0.32, fontFace:FONT, fontSize:13, bold:true, color:C.navy});
    sl.addText(c.d, {x:x+0.12, y:y+0.85, w:2.72, h:0.62, fontFace:FONT, fontSize:9, color:"444444", wrap:true});
  });
}

// ─── SLIDE 7 — 業務フロー（To-Be） ──────────────────────────────────────────
{
  const sl = content("05　業務フロー（To-Be）", "人手作業は「内容確認」と「入金確認」のみ。それ以外はシステムが自動実行。");
  const phases = [
    {t:"PHASE 1　受付", c:C.blue, steps:["協賛者がフォーム入力・送信","協賛申込み一覧＋手作業へ自動登録","受付確認メールを自動送信"]},
    {t:"PHASE 2　請求", c:C.orange, steps:["B〜E：申込み時に請求書PDFを自動送付","S・A：事務局が受付完了→請求書送付","入金を確認しK列(入金完了)をチェック"]},
    {t:"PHASE 3　お礼", c:C.green, steps:["入金完了チェックでお礼状PDFを自動送付","送信日時を自動記録","操作ログに証跡を記録"]},
  ];
  phases.forEach((p,i)=>{
    const x=0.4+i*3.12;
    sl.addShape(pres.shapes.RECTANGLE, {x, y:1.55, w:2.95, h:0.5, fill:{color:p.c}});
    sl.addText(p.t, {x, y:1.55, w:2.95, h:0.5, fontFace:FONT, fontSize:13, bold:true, color:C.white, align:"center", valign:"middle"});
    p.steps.forEach((st,j)=>{
      const y=2.2+j*0.95;
      sl.addShape(pres.shapes.RECTANGLE, {x, y, w:2.95, h:0.8, fill:{color:i%2===0?C.llblue:C.white}, line:{color:p.c,width:1}});
      sl.addText(`${j+1}. ${st}`, {x:x+0.1, y:y+0.05, w:2.75, h:0.7, fontFace:FONT, fontSize:9.5, color:C.navy, valign:"middle", wrap:true});
    });
  });
  sl.addShape(pres.shapes.RECTANGLE, {x:0.4, y:5.05, w:9.2, h:0.0});
}

// ─── SLIDE 8 — 機能要件 一覧 ─────────────────────────────────────────────────
{
  const sl = content("06　機能要件 一覧（実装済み）");
  const cats = [
    {t:"F-1 協賛者向け入力", c:C.blue, items:["協賛入力フォーム","受付期間による区分の出し分け","入力バリデーション","完了画面（受付番号表示）"]},
    {t:"F-2 データ・連携", c:C.green, items:["協賛申込み一覧へ登録","手作業シート XLOOKUP 連携","受付番号 自動採番","Lock による排他制御"]},
    {t:"F-3 帳票・通知", c:C.orange, items:["受付確認メール","請求書PDF（自動/手動）","お礼状PDF（入金後）","印影差込・PDF保存"]},
    {t:"F-4 運用・管理", c:C.purple, items:["操作ログ（監査）","メール残数監視・停止","プロジェクト初期化","Info 設定の一元管理"]},
  ];
  cats.forEach((cat,i)=>{
    const col=i%2, row=Math.floor(i/2);
    const x=0.4+col*4.7, y=1.25+row*2.0;
    sl.addShape(pres.shapes.RECTANGLE, {x, y, w:4.45, h:0.44, fill:{color:cat.c}});
    sl.addText(cat.t, {x:x+0.12, y, w:4.2, h:0.44, fontFace:FONT, fontSize:12, bold:true, color:C.white, valign:"middle"});
    cat.items.forEach((it,j)=>{
      const iy=y+0.52+j*0.36;
      sl.addText("・"+it, {x:x+0.15, y:iy, w:4.2, h:0.34, fontFace:FONT, fontSize:10.5, color:C.navy, valign:"middle"});
    });
  });
}

// ─── SLIDE 9 — 協賛区分と申込み方式 ─────────────────────────────────────────
{
  const sl = content("07　協賛区分と申込み方式");
  const tiers = [
    ["S","2,000,000円","S・A 区分 受付期間","受付のみ → 事務局が手動で請求書送付"],
    ["A","1,000,000円","S・A 区分 受付期間","受付のみ → 事務局が手動で請求書送付"],
    ["B","500,000円","B〜E 区分 受付期間","申込み時に請求書PDFを自動送付"],
    ["C","300,000円","B〜E 区分 受付期間","申込み時に請求書PDFを自動送付"],
    ["D","200,000円","B〜E 区分 受付期間","申込み時に請求書PDFを自動送付"],
    ["E","100,000円","B〜E 区分 受付期間","申込み時に請求書PDFを自動送付"],
  ];
  const hdr = ["区分","協賛金額","受付期間","請求書の送付タイミング"].map(t=>({text:t,options:{fill:{color:C.navy},color:C.white,bold:true}}));
  const rows = [hdr, ...tiers.map((r,i)=>r.map((v,j)=>({
    text:v, options:{fill:{color:i%2===0?"eef4fb":C.white}, color:j===0?C.blue:C.navy, bold:j===0}
  })))];
  sl.addTable(rows, {x:0.4, y:1.55, w:9.2, colW:[1.0,1.9,2.6,3.7], border:{pt:0.5,color:"cccccc"}, fontFace:FONT, fontSize:10.5, rowH:0.5});
  sl.addShape(pres.shapes.RECTANGLE, {x:0.4, y:5.0, w:9.2, h:0.3, fill:{color:"fff3cd"}, line:{color:"ffc107",width:1}});
  sl.addText("金額は Info の PRICE_S〜PRICE_E、受付期間は KUBUN_SA / KUBUN_BCDE で設定。期間外の区分はフォーム非表示。", {x:0.5, y:5.0, w:9.0, h:0.3, fontFace:FONT, fontSize:9.5, color:"7d6608", valign:"middle"});
}

// ─── SLIDE 10 — 申込みフォーム入力項目 ──────────────────────────────────────
{
  const sl = content("08　申込みフォーム 入力項目");
  const fields = [
    ["会社名・団体名","必須","代表者役職","任意"],
    ["会社名（フリガナ）","必須・全角カナ","代表者役職（フリガナ）","任意・全角カナ"],
    ["代表者名","必須","代表者名（フリガナ）","必須・全角カナ"],
    ["担当者名","必須","担当者名（フリガナ）","必須・全角カナ"],
    ["郵便番号","必須・7桁","住所","必須"],
    ["電話番号","必須・9〜11桁","メールアドレス","必須・email形式"],
    ["協賛区分","必須・期間内のみ","会社HP URL","任意"],
    ["掲載名（任意）","任意","利用規約同意","必須・スクロール後"],
  ];
  const hdr = ["項目","区分","項目","区分"].map(t=>({text:t,options:{fill:{color:C.navy},color:C.white,bold:true}}));
  const rows = [hdr, ...fields.map((r,i)=>[
    {text:r[0],options:{fill:{color:i%2===0?"eef4fb":C.white},color:C.navy,bold:true}},
    {text:r[1],options:{fill:{color:i%2===0?"eef4fb":C.white},color:"666666"}},
    {text:r[2],options:{fill:{color:i%2===0?"eef4fb":C.white},color:C.navy,bold:true}},
    {text:r[3],options:{fill:{color:i%2===0?"eef4fb":C.white},color:"666666"}},
  ])];
  sl.addTable(rows, {x:0.4, y:1.55, w:9.2, colW:[2.6,2.0,2.6,2.0], border:{pt:0.5,color:"cccccc"}, fontFace:FONT, fontSize:10.5, rowH:0.42});
}

// ─── SLIDE 11 — データ・シート構成 ─────────────────────────────────────────
{
  const sl = content("09　データ・シート構成");
  const sheets = [
    ["協賛申込み一覧","受付番号","会社名/担当者名/区分/メール/住所 等 17列（A〜Q）"],
    ["手作業","受付番号","区分〜担当者をXLOOKUP参照＋受付完了/請求書/入金/お礼状（13列 A〜M）"],
    ["操作ログ","—","日時/実行者/シート/セル/操作/ステータス（監査ログ）"],
    ["Info","キー","EVENT_NAME・PRICE・銀行情報・受付期間 等の設定値"],
    ["CreateLog","—","プロジェクト初期化の記録"],
  ];
  const hdr = ["シート名","主キー","主な項目"].map(t=>({text:t,options:{fill:{color:C.navy},color:C.white,bold:true}}));
  const rows = [hdr, ...sheets.map((r,i)=>[
    {text:r[0],options:{fill:{color:i%2===0?"eef4fb":C.white},color:C.blue,bold:true}},
    {text:r[1],options:{fill:{color:i%2===0?"eef4fb":C.white},color:C.navy}},
    {text:r[2],options:{fill:{color:i%2===0?"eef4fb":C.white},color:"444444"}},
  ])];
  sl.addTable(rows, {x:0.4, y:1.55, w:9.2, colW:[2.0,1.4,5.8], border:{pt:0.5,color:"cccccc"}, fontFace:FONT, fontSize:10.5, rowH:0.6});
  sl.addText("外部連携：Gmail（送信）／ Google Drive（PDF・印影・背景画像）／ HtmlService（フォーム）。", {x:0.4, y:4.85, w:9.2, h:0.35, fontFace:FONT, fontSize:10, color:C.gray});
}

// ─── SLIDE 12 — 権限・セキュリティ要件 ────────────────────────────────────
{
  const sl = content("10　権限・セキュリティ要件");
  const items = [
    ["協賛者の認証","フォームは公開URL（Googleアカウント不要）。事務局はGoogleアカウントで認証。"],
    ["送信元の固定","初期化時に SENDER_EMAIL を保存し、帳票はデプロイ者権限で送信（FROM固定）。"],
    ["操作ログ","誰が・いつ・どのセルに・何をしたかを「操作ログ」シートへ自動記録。"],
    ["別ドメイン操作者","Google仕様で別ドメインのメールは取得不可→「外部ユーザー/別ドメイン」と記録。"],
    ["機密情報管理","印影/設定はDrive・Info・Script Propertiesで管理（コード直書き禁止）。"],
    ["誤送信防止","二重送信抑止（送信日時チェック）／残数不足時はフォーム自動停止。"],
  ];
  items.forEach((it,i)=>{
    const y=1.5+i*0.62;
    sl.addShape(pres.shapes.RECTANGLE, {x:0.4, y, w:9.2, h:0.54, fill:{color:i%2===0?C.llblue:C.white}, line:{color:C.lblue,width:0.6}});
    sl.addShape(pres.shapes.RECTANGLE, {x:0.4, y, w:0.1, h:0.54, fill:{color:C.blue}});
    sl.addText(it[0], {x:0.6, y:y+0.03, w:2.4, h:0.48, fontFace:FONT, fontSize:10.5, bold:true, color:C.navy, valign:"middle"});
    sl.addText(it[1], {x:3.1, y:y+0.03, w:6.4, h:0.48, fontFace:FONT, fontSize:9.5, color:"444444", valign:"middle", wrap:true});
  });
}

// ─── SLIDE 13 — 非機能要件 ───────────────────────────────────────────────────
{
  const sl = content("11　非機能要件");
  const nfr = [
    ["性能","フォーム送信は数秒以内。GAS 6分制限内で処理。"],
    ["可用性","Google Workspace のインフラに準拠。"],
    ["メール上限","残数が MIN_MAIL_QUOTA 未満でフォーム停止＋オーナー通知。"],
    ["排他制御","LockService で二重登録・競合を防止。"],
    ["拡張性","区分・金額・期間は Info シートで変更可（コード改修不要）。"],
    ["保守性","ファイル分割・命名規約・定数集中管理（Config.gs）。"],
    ["タイムゾーン","Asia/Tokyo（JST）で固定。"],
    ["バックアップ","Google Sheets の版履歴で自動保全。"],
  ];
  const hdr = ["項目","要件"].map(t=>({text:t,options:{fill:{color:C.navy},color:C.white,bold:true}}));
  const rows = [hdr, ...nfr.map((r,i)=>[
    {text:r[0],options:{fill:{color:i%2===0?"eef4fb":C.white},color:C.blue,bold:true}},
    {text:r[1],options:{fill:{color:i%2===0?"eef4fb":C.white},color:C.navy}},
  ])];
  sl.addTable(rows, {x:0.4, y:1.55, w:9.2, colW:[2.2,7.0], border:{pt:0.5,color:"cccccc"}, fontFace:FONT, fontSize:11, rowH:0.45});
}

// ─── SLIDE 14 — 想定リスクと対策 ───────────────────────────────────────────
{
  const sl = content("12　想定リスクと対策");
  const rs = [
    ["R-1","Gmail送信上限の超過","残数監視でフォーム停止＋通知。Workspace利用を推奨。"],
    ["R-2","同時編集の競合","LockService で排他制御。"],
    ["R-3","帳票の二重送信","送信日時（K/M列）で送信済みを判定し抑止。"],
    ["R-4","テンプレート差込崩れ","テスト受付番号で送信前に確認。"],
    ["R-5","別ドメイン操作で実行者不明","操作ログに「外部ユーザー/別ドメイン」と明示。"],
    ["R-6","GAS仕様変更（Google側）","定期的な動作確認。"],
  ];
  const hdr = ["No.","リスク","対策"].map(t=>({text:t,options:{fill:{color:C.navy},color:C.white,bold:true}}));
  const rows = [hdr, ...rs.map((r,i)=>[
    {text:r[0],options:{fill:{color:i%2===0?C.lorange:C.white},color:C.orange,bold:true}},
    {text:r[1],options:{fill:{color:i%2===0?C.lorange:C.white},color:C.navy,bold:true}},
    {text:r[2],options:{fill:{color:i%2===0?C.lorange:C.white},color:"444444"}},
  ])];
  sl.addTable(rows, {x:0.4, y:1.55, w:9.2, colW:[0.8,3.4,5.0], border:{pt:0.5,color:"e8c79a"}, fontFace:FONT, fontSize:10.5, rowH:0.5});
}

// ─── SLIDE 15 — 今後の拡張案 + まとめ ───────────────────────────────────────
{
  const sl = pres.addSlide();
  sl.background = { color: C.navy };
  sl.addShape(pres.shapes.OVAL, { x:-0.5, y:3.6, w:3, h:3, fill:{color:C.blue, transparency:70} });
  sl.addShape(pres.shapes.OVAL, { x:8.2, y:-0.5, w:2.5, h:2.5, fill:{color:C.lblue, transparency:70} });
  sl.addText("まとめ ＆ 今後の拡張案", {x:0.5, y:0.3, w:9, h:0.8, fontFace:FONT, fontSize:32, bold:true, color:C.white});
  sl.addShape(pres.shapes.RECTANGLE, {x:0.5, y:1.05, w:9, h:0.03, fill:{color:C.lblue}});
  sl.addText("本要件定義書（Web版 v1.99）は、受付→請求→入金→お礼状の自動化と操作ログによる証跡管理までを実装済みの確定版です。", {
    x:0.5, y:1.25, w:9, h:0.6, fontFace:FONT, fontSize:12, color:"d6e4f0", wrap:true});
  const exts = [
    "座席自動割当（コース別卓数・隣接配置）",
    "入金消込の半自動化（銀行明細CSV）",
    "督促メールの自動送信",
    "集計レポート・ダッシュボード化（Looker Studio）",
    "協賛者ポータル（ステータス自己照会）",
    "御芳名一覧の自動生成",
  ];
  exts.forEach((e,i)=>{
    const col=i%2, row=Math.floor(i/2);
    const x=0.6+col*4.6, y=2.2+row*0.78;
    sl.addShape(pres.shapes.RECTANGLE, {x, y, w:4.3, h:0.64, fill:{color:C.blue, transparency:25}, line:{color:C.lblue,width:0.8}});
    sl.addText("＋ "+e, {x:x+0.15, y:y, w:4.0, h:0.64, fontFace:FONT, fontSize:11, color:C.white, valign:"middle", wrap:true});
  });
  sl.addText(`川口YEG 協賛管理システム 要件定義書 ｜ ${VERSION} ｜ ${DATESTR}`, {x:0.5, y:5.2, w:9, h:0.35, fontFace:FONT, fontSize:10.5, color:"aaaaaa", align:"center"});
}

pres.writeFile({ fileName: "/Users/minhsang1601/GitClone/WebHanabi/Document/要件定義書_WebVer199.pptx" })
  .then(() => console.log("Done: 要件定義書_WebVer199.pptx"))
  .catch(e => { console.error(e); process.exit(1); });
