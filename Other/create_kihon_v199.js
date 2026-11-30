"use strict";
// ─────────────────────────────────────────────────────────────────────────────
//  基本設計書_WebVer199.pptx 生成スクリプト
//  WebHanabi 川口花火大会 協賛管理システム（Web版 v1.99）
//  ※ MainProgam/gs の実装に基づき最新化（担当者列・操作ログ・ui.alert 確認など）
// ─────────────────────────────────────────────────────────────────────────────
const pptxgen = require("pptxgenjs");

const pres = new pptxgen();
pres.layout = "LAYOUT_16x9";
pres.title  = "基本設計書 WebHanabi v1.99";
pres.author = "WebHanabi";

const VERSION = "Web Ver 1.99";
const DATESTR = "2026-06-27";

const NAVY = "1a3a5c";
const BLUE = "2e6da4";
const LBLUE = "dce9f5";
const WHITE = "FFFFFF";
const ACCENT = "4a90c4";
const GREEN = "27ae60";

const makeShadow = () => ({ type: "outer", blur: 6, offset: 3, angle: 135, color: "000000", opacity: 0.15 });

function header(s, title, fs) {
  s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 10, h: 0.85, fill: { color: NAVY }, line: { color: NAVY, width: 0 } });
  s.addText(title, { x: 0.4, y: 0.1, w: 9.2, h: 0.6, fontSize: fs || 28, bold: true, color: WHITE, fontFace: "Meiryo", margin: 0, valign: "middle" });
}
function footer(s, dark) {
  s.addText(`WebHanabi — 川口花火大会 協賛管理システム ｜ 基本設計書 ${VERSION}`, {
    x: 0.4, y: 5.28, w: 9.2, h: 0.3, fontSize: 9, color: dark ? "aaaaaa" : "999999", fontFace: "Meiryo", margin: 0
  });
}

// ─── SLIDE 1 — Cover ─────────────────────────────────────────────────────────
{
  const s = pres.addSlide();
  s.background = { color: NAVY };
  s.addShape(pres.shapes.OVAL, { x: -0.8, y: -0.8, w: 3, h: 3, fill: { color: BLUE, transparency: 60 }, line: { width: 0 } });
  s.addShape(pres.shapes.OVAL, { x: 8.5, y: 3.5, w: 2.5, h: 2.5, fill: { color: LBLUE, transparency: 70 }, line: { width: 0 } });
  s.addShape(pres.shapes.OVAL, { x: 7.5, y: -0.5, w: 1.8, h: 1.8, fill: { color: ACCENT, transparency: 60 }, line: { width: 0 } });
  s.addShape(pres.shapes.RECTANGLE, { x: 0.6, y: 1.5, w: 0.12, h: 2.6, fill: { color: LBLUE }, line: { width: 0 } });
  s.addText("基本設計書", { x: 0.9, y: 1.4, w: 8.5, h: 1.3, fontSize: 52, bold: true, color: WHITE, fontFace: "Meiryo", margin: 0 });
  s.addText("WebHanabi — 川口花火大会 協賛管理システム", { x: 0.9, y: 2.8, w: 8.5, h: 0.7, fontSize: 20, color: LBLUE, fontFace: "Meiryo", margin: 0 });
  s.addText(`${VERSION}　／　${DATESTR}　／　Google Apps Script + Google Workspace`, { x: 0.9, y: 4.7, w: 8, h: 0.4, fontSize: 13, color: "aaaaaa", fontFace: "Meiryo", margin: 0 });
}

// ─── SLIDE 2 — 目次 ──────────────────────────────────────────────────────────
{
  const s = pres.addSlide(); s.background = { color: WHITE };
  header(s, "目次");
  const items = [
    "システム概要", "アーキテクチャ概要", "コンポーネント構成", "ファイル構成",
    "機能一覧", "協賛区分と申込み方式", "データモデル①：協賛申込み一覧", "データモデル②：手作業シート",
    "データモデル③：操作ログ", "Info シート設定キー", "外部・メールインターフェース", "非機能要件", "まとめ"
  ];
  const perCol = Math.ceil(items.length / 2);
  const colX = [0.5, 5.2]; const startY = 1.05; const rowH = 0.36;
  items.forEach((item, i) => {
    const col = Math.floor(i / perCol); const row = i % perCol;
    const x = colX[col]; const y = startY + row * rowH;
    s.addShape(pres.shapes.OVAL, { x, y: y - 0.01, w: 0.3, h: 0.3, fill: { color: BLUE }, line: { width: 0 } });
    s.addText(String(i + 1), { x, y: y - 0.01, w: 0.3, h: 0.3, fontSize: 11, bold: true, color: WHITE, fontFace: "Meiryo", align: "center", valign: "middle", margin: 0 });
    s.addText(item, { x: x + 0.38, y, w: 4.3, h: 0.3, fontSize: 13.5, color: NAVY, fontFace: "Meiryo", margin: 0, valign: "middle" });
  });
  s.addShape(pres.shapes.RECTANGLE, { x: 9.3, y: 0.85, w: 0.7, h: 4.775, fill: { color: LBLUE }, line: { width: 0 } });
}

// ─── SLIDE 3 — システム概要 ──────────────────────────────────────────────────
{
  const s = pres.addSlide(); s.background = { color: WHITE };
  header(s, "システム概要");
  s.addText([
    { text: "WebHanabi は、川口花火大会の協賛申込みを", options: { breakLine: true } },
    { text: "受付から請求・お礼状送付まで一元管理する", options: { breakLine: true } },
    { text: "GAS + Google Workspace の Web システムです。", options: { breakLine: true } },
    { text: " ", options: { breakLine: true } },
    { text: "主な機能:", options: { bold: true, breakLine: true } },
    { text: "Web フォームによる協賛申込み受付", options: { bullet: true, breakLine: true } },
    { text: "スプレッドシートによるデータ一元管理", options: { bullet: true, breakLine: true } },
    { text: "申込受理書兼請求書・お礼状の PDF 自動生成", options: { bullet: true, breakLine: true } },
    { text: "Gmail による自動メール送信", options: { bullet: true, breakLine: true } },
    { text: "事務局向け 手作業シート（XLOOKUP 連携）", options: { bullet: true, breakLine: true } },
    { text: "操作ログ（監査ログ）の自動記録", options: { bullet: true } },
  ], { x: 0.4, y: 1.0, w: 4.6, h: 4.2, fontSize: 13.5, color: NAVY, fontFace: "Meiryo" });

  const flowItems = ["協賛者", "Web フォーム", "協賛申込み一覧", "手作業シート", "Gmail / Drive(PDF)"];
  const flowColors = [ACCENT, BLUE, "1e7e34", "d04a02", NAVY];
  const fx = 5.4, fw = 4.0, fh = 0.55, gap = 0.18;
  const startY = 1.15;
  flowItems.forEach((label, i) => {
    const fy = startY + i * (fh + gap + 0.18);
    s.addShape(pres.shapes.RECTANGLE, { x: fx, y: fy, w: fw, h: fh, fill: { color: flowColors[i] }, line: { width: 0 }, shadow: makeShadow() });
    s.addText(label, { x: fx, y: fy, w: fw, h: fh, fontSize: 14, bold: true, color: WHITE, fontFace: "Meiryo", align: "center", valign: "middle", margin: 0 });
    if (i < flowItems.length - 1) s.addText("▼", { x: fx + fw / 2 - 0.2, y: fy + fh + 0.0, w: 0.4, h: 0.2, fontSize: 11, color: "999999", fontFace: "Meiryo", align: "center", margin: 0 });
  });
  footer(s);
}

// ─── SLIDE 4 — アーキテクチャ概要 ────────────────────────────────────────────
{
  const s = pres.addSlide(); s.background = { color: LBLUE };
  header(s, "アーキテクチャ概要");
  s.addText([
    { text: "サーバーレス GAS アーキテクチャ", options: { bold: true, breakLine: true } },
    { text: " ", options: { breakLine: true } },
    { text: "Google Apps Script をバックエンドに用い、インフラ管理不要のサーバーレス構成で運用する。", options: { breakLine: true } },
    { text: " ", options: { breakLine: true } },
    { text: "特徴:", options: { bold: true, breakLine: true } },
    { text: "ランニングコストがほぼゼロ", options: { bullet: true, breakLine: true } },
    { text: "Sheets / Drive / Gmail と完全統合", options: { bullet: true, breakLine: true } },
    { text: "スケーリング不要（GAS が自動管理）", options: { bullet: true, breakLine: true } },
    { text: "毎年プロジェクトを複製して即運用", options: { bullet: true } },
  ], { x: 0.4, y: 1.0, w: 4.5, h: 4.0, fontSize: 13, color: NAVY, fontFace: "Meiryo" });
  const stack = [
    { label: "HtmlService（フォーム / ダイアログ）", color: ACCENT },
    { label: "Google Apps Script（.gs）", color: BLUE },
    { label: "Google Sheets（正データベース）", color: "0f9d58" },
    { label: "Google Drive（PDF・印影・背景画像）", color: "fbbc05" },
    { label: "Gmail（自動メール送信）", color: "ea4335" },
  ];
  const sx = 5.3, sw = 4.3, sh = 0.62, sgap = 0.08, startY2 = 1.15;
  stack.forEach((item, i) => {
    const sy = startY2 + i * (sh + sgap);
    s.addShape(pres.shapes.RECTANGLE, { x: sx, y: sy, w: sw, h: sh, fill: { color: item.color }, line: { width: 0 }, shadow: makeShadow() });
    s.addText(item.label, { x: sx, y: sy, w: sw, h: sh, fontSize: 12.5, bold: true, color: WHITE, fontFace: "Meiryo", align: "center", valign: "middle", margin: 0 });
  });
  footer(s);
}

// ─── SLIDE 5 — コンポーネント構成 ────────────────────────────────────────────
{
  const s = pres.addSlide(); s.background = { color: WHITE };
  header(s, "コンポーネント構成");
  const components = [
    { name: "Web フォーム", tech: "HtmlService（index.html）", role: "協賛者向け入力 UI・確認/完了画面" },
    { name: "バックエンド", tech: "Google Apps Script", role: "doGet / submitForm・業務ロジック" },
    { name: "データストア", tech: "Google Sheets", role: "協賛申込み一覧／手作業／操作ログ" },
    { name: "ファイル保存", tech: "Google Drive", role: "請求書・お礼状 PDF・印影・背景画像" },
    { name: "メール配信", tech: "Gmail（MailApp）", role: "受付・請求・お礼状の自動送信" },
    { name: "設定管理", tech: "Info シート", role: "設定値の一元管理＋ Script Properties" },
  ];
  const cardW = 2.9, cardH = 1.4, startX = 0.35, startY = 1.05, colGap = 0.25, rowGap = 0.3;
  components.forEach((c, i) => {
    const col = i % 3, row = Math.floor(i / 3);
    const cx = startX + col * (cardW + colGap), cy = startY + row * (cardH + rowGap);
    s.addShape(pres.shapes.RECTANGLE, { x: cx, y: cy, w: cardW, h: cardH, fill: { color: LBLUE }, line: { color: BLUE, width: 1 }, shadow: makeShadow() });
    s.addShape(pres.shapes.RECTANGLE, { x: cx, y: cy, w: cardW, h: 0.36, fill: { color: BLUE }, line: { width: 0 } });
    s.addText(c.name, { x: cx, y: cy, w: cardW, h: 0.36, fontSize: 13, bold: true, color: WHITE, fontFace: "Meiryo", align: "center", valign: "middle", margin: 0 });
    s.addText([{ text: c.tech, options: { bold: true, breakLine: true } }, { text: c.role }],
      { x: cx + 0.1, y: cy + 0.42, w: cardW - 0.2, h: cardH - 0.52, fontSize: 11, color: NAVY, fontFace: "Meiryo" });
  });
  footer(s);
}

// ─── SLIDE 6 — ファイル構成 ──────────────────────────────────────────────────
{
  const s = pres.addSlide(); s.background = { color: WHITE };
  header(s, "ファイル構成（MainProgam/）");
  const gsFiles = [
    { name: "WebApp.gs", desc: "doGet / submitForm・設定取得・残数監視" },
    { name: "Sheet.gs", desc: "シート書込・受付番号生成・XLOOKUP 設定" },
    { name: "Mail.gs", desc: "メール送信・PDF生成・クォータ確認" },
    { name: "Trigger.gs", desc: "onEdit/onChange・請求書/お礼状・操作ログ" },
    { name: "Config.gs", desc: "定数・ヘッダー・Info 設定取得" },
    { name: "ProjectInit.gs", desc: "プロジェクト初期化（フォルダ・SS・トリガー）" },
    { name: "Setup.gs", desc: "Info シート作成・メールテンプレ保存" },
    { name: "check.gs", desc: "実行ユーザー確認用ユーティリティ" },
  ];
  const htmlFiles = [
    { name: "index.html", desc: "フォーム UI（入力・確認・完了画面）" },
    { name: "Stylesheet.html", desc: "CSS スタイル定義" },
    { name: "invoice-template.html", desc: "申込受理書兼請求書 PDF テンプレ" },
    { name: "oreijou-template.html", desc: "お礼状 PDF テンプレ" },
    { name: "ConfirmInvoiceDialog.html", desc: "（旧）請求書送信確認ダイアログ" },
    { name: "ConfirmNyukinDialog.html", desc: "（旧）入金確認ダイアログ" },
    { name: "ConfirmOreijouDialog.html", desc: "（旧）お礼状送信確認ダイアログ" },
    { name: "QR.html", desc: "フォーム URL の QR コード表示（?qr=1）" },
  ];
  s.addShape(pres.shapes.RECTANGLE, { x: 0.3, y: 0.9, w: 4.2, h: 0.36, fill: { color: BLUE }, line: { width: 0 } });
  s.addText("gs/ ファイル (GAS)", { x: 0.3, y: 0.9, w: 4.2, h: 0.36, fontSize: 12.5, bold: true, color: WHITE, fontFace: "Meiryo", align: "center", valign: "middle", margin: 0 });
  s.addShape(pres.shapes.RECTANGLE, { x: 5.3, y: 0.9, w: 4.2, h: 0.36, fill: { color: ACCENT }, line: { width: 0 } });
  s.addText("HTML / CSS ファイル", { x: 5.3, y: 0.9, w: 4.2, h: 0.36, fontSize: 12.5, bold: true, color: WHITE, fontFace: "Meiryo", align: "center", valign: "middle", margin: 0 });
  const rowH = 0.52;
  const render = (arr, bx, accent) => arr.forEach((f, i) => {
    const fy = 1.34 + i * rowH;
    s.addShape(pres.shapes.RECTANGLE, { x: bx, y: fy, w: 4.2, h: rowH - 0.05, fill: { color: i % 2 === 0 ? "f0f4f8" : WHITE }, line: { color: "dddddd", width: 0.5 } });
    s.addShape(pres.shapes.RECTANGLE, { x: bx, y: fy, w: 0.07, h: rowH - 0.05, fill: { color: accent }, line: { width: 0 } });
    s.addText([{ text: f.name, options: { bold: true, breakLine: true } }, { text: f.desc }],
      { x: bx + 0.18, y: fy + 0.0, w: 4.0, h: rowH - 0.07, fontSize: 10, color: NAVY, fontFace: "Meiryo", valign: "middle" });
  });
  render(gsFiles, 0.3, BLUE);
  render(htmlFiles, 5.3, ACCENT);
  footer(s);
}

// ─── SLIDE 7 — 機能一覧 ──────────────────────────────────────────────────────
{
  const s = pres.addSlide(); s.background = { color: WHITE };
  header(s, "機能一覧");
  const funcs = [
    ["F-01", "申込みフォーム表示", "区分の受付期間を判定しフォームを Web 提供", "高"],
    ["F-02", "申込みデータ保存", "入力を協賛申込み一覧へ追記（Lock 排他）", "高"],
    ["F-03", "手作業シート連携", "受付番号キーで XLOOKUP 行を自動生成", "高"],
    ["F-04", "受付確認メール", "全区分へ受付確認メールを自動送信", "高"],
    ["F-05", "請求書 自動送付", "B〜E 区分は申込み時に請求書PDFを添付送信", "高"],
    ["F-06", "請求書 手動送付", "S・A 区分は受付完了チェックで請求書送信", "高"],
    ["F-07", "お礼状 自動送付", "入金完了チェックでお礼状PDFを送信", "高"],
    ["F-08", "PDF 自動生成", "請求書・お礼状を HTML→PDF で生成", "高"],
    ["F-09", "残数監視・停止", "メール残数が閾値未満ならフォーム停止＋通知", "中"],
    ["F-10", "操作ログ記録", "編集・送信を操作ログシートへ自動記録", "中"],
    ["F-11", "プロジェクト初期化", "フォルダ・SS・トリガーを自動構築", "中"],
  ];
  const hdr = ["機能ID", "機能名", "概要", "優先度"].map(t => ({ text: t, options: { fill: { color: NAVY }, color: WHITE, bold: true } }));
  const rows = [hdr, ...funcs.map((f, i) => [
    { text: f[0], options: { fill: { color: i % 2 === 0 ? "eef4fb" : WHITE }, color: BLUE, bold: true } },
    { text: f[1], options: { fill: { color: i % 2 === 0 ? "eef4fb" : WHITE }, color: NAVY, bold: true } },
    { text: f[2], options: { fill: { color: i % 2 === 0 ? "eef4fb" : WHITE }, color: "444444" } },
    { text: f[3], options: { fill: { color: i % 2 === 0 ? "eef4fb" : WHITE }, color: f[3] === "高" ? "c0392b" : "2980b9", bold: true } },
  ])];
  s.addTable(rows, { x: 0.3, y: 0.95, w: 9.4, colW: [0.85, 2.05, 5.6, 0.9], border: { pt: 0.5, color: "cccccc" }, fontFace: "Meiryo", fontSize: 10.5 });
}

// ─── SLIDE 8 — 協賛区分と申込み方式 ──────────────────────────────────────────
{
  const s = pres.addSlide(); s.background = { color: WHITE };
  header(s, "協賛区分と申込み方式");
  const tiers = [
    { tier: "S", price: "2,000,000円", period: "KUBUN_SA 期間", send: "受付のみ→手動請求", color: NAVY },
    { tier: "A", price: "1,000,000円", period: "KUBUN_SA 期間", send: "受付のみ→手動請求", color: BLUE },
    { tier: "B", price: "500,000円", period: "KUBUN_BCDE 期間", send: "申込み時に請求書自動送信", color: ACCENT },
    { tier: "C", price: "300,000円", period: "KUBUN_BCDE 期間", send: "申込み時に請求書自動送信", color: ACCENT },
    { tier: "D", price: "200,000円", period: "KUBUN_BCDE 期間", send: "申込み時に請求書自動送信", color: "5ba3c9" },
    { tier: "E", price: "100,000円", period: "KUBUN_BCDE 期間", send: "申込み時に請求書自動送信", color: "5ba3c9" },
  ];
  const cardW = 2.9, cardH = 1.5, startX = 0.35, startY = 1.0;
  tiers.forEach((t, i) => {
    const col = i % 3, row = Math.floor(i / 3);
    const cx = startX + col * (cardW + 0.2), cy = startY + row * (cardH + 0.25);
    s.addShape(pres.shapes.RECTANGLE, { x: cx, y: cy, w: cardW, h: cardH, fill: { color: WHITE }, line: { color: t.color, width: 2 }, shadow: makeShadow() });
    s.addShape(pres.shapes.RECTANGLE, { x: cx, y: cy, w: cardW, h: 0.46, fill: { color: t.color }, line: { width: 0 } });
    s.addText(`区分 ${t.tier}　${t.price}`, { x: cx, y: cy, w: cardW, h: 0.46, fontSize: 14, bold: true, color: WHITE, fontFace: "Meiryo", align: "center", valign: "middle", margin: 0 });
    s.addText([
      { text: "受付期間: ", options: { bold: true } }, { text: t.period, options: { breakLine: true } },
      { text: "送付: ", options: { bold: true } }, { text: t.send }
    ], { x: cx + 0.15, y: cy + 0.54, w: cardW - 0.3, h: cardH - 0.6, fontSize: 10.5, color: NAVY, fontFace: "Meiryo" });
  });
  s.addShape(pres.shapes.RECTANGLE, { x: 0.35, y: 4.78, w: 9.3, h: 0.5, fill: { color: "fff3cd" }, line: { color: "ffc107", width: 1 } });
  s.addText("受付可否は申込み時の現在日時を Info の KUBUN_SA_START/END・KUBUN_BCDE_START/END と比較して判定。期間外の区分はフォームに表示しない。", { x: 0.45, y: 4.78, w: 9.1, h: 0.5, fontSize: 10, color: "7d6608", fontFace: "Meiryo", valign: "middle", margin: 0 });
}

// ─── SLIDE 9 — データモデル①：協賛申込み一覧 ────────────────────────────────
{
  const s = pres.addSlide(); s.background = { color: WHITE };
  header(s, "データモデル①：協賛申込み一覧シート", 22);
  const cols = [
    ["A", "受付番号", "String", "主キー（KWGC+日時）"],
    ["B", "受付日時", "Datetime", "申込み日時（自動）"],
    ["C", "会社名・団体名", "String", "申込み企業名"],
    ["D", "会社名（フリガナ）", "String", "全角カタカナ"],
    ["E", "代表者役職", "String", "代表者の役職"],
    ["F", "代表者役職（フリガナ）", "String", "全角カタカナ"],
    ["G", "代表者名", "String", "代表者氏名"],
    ["H", "代表者名（フリガナ）", "String", "全角カタカナ"],
    ["I", "担当者名", "String", "申込み担当者"],
    ["J", "担当者名（フリガナ）", "String", "全角カタカナ"],
    ["K", "郵便番号", "String", "7桁（@書式）"],
    ["L", "住所", "String", "所在地"],
    ["M", "電話番号", "String", "9〜11桁（@書式）"],
    ["N", "メールアドレス", "String", "連絡先メール"],
    ["O", "区分", "String", "S/A/B/C/D/E"],
    ["P", "会社HP URL", "String", "任意"],
    ["Q", "掲載名（任意）", "String", "掲載用の別名"],
  ];
  const hdr = ["列", "カラム名", "型", "説明"].map(t => ({ text: t, options: { fill: { color: NAVY }, color: WHITE, bold: true } }));
  const rows = [hdr, ...cols.map((c, i) => c.map((v, j) => ({
    text: v, options: { fill: { color: i % 2 === 0 ? "eef4fb" : WHITE }, color: j === 0 ? BLUE : (j === 2 ? "555555" : NAVY), bold: j <= 1, italic: j === 2 }
  })))];
  s.addTable(rows, { x: 0.3, y: 0.92, w: 9.4, colW: [0.45, 3.0, 1.5, 4.45], border: { pt: 0.5, color: "cccccc" }, fontFace: "Meiryo", fontSize: 9.5, rowH: 0.24 });
}

// ─── SLIDE 10 — データモデル②：手作業シート ────────────────────────────────
{
  const s = pres.addSlide(); s.background = { color: WHITE };
  header(s, "データモデル②：手作業シート", 24);
  const cols = [
    ["A", "受付番号", "直接入力", "協賛申込み一覧と連携するキー"],
    ["B", "区分", "XLOOKUP←O", "協賛区分"],
    ["C", "電話番号", "XLOOKUP←M", "連絡先電話"],
    ["D", "会社名・団体名", "XLOOKUP←C", "企業名"],
    ["E", "住所", "XLOOKUP←L", "所在地"],
    ["F", "代表者名", "XLOOKUP←G", "代表者氏名"],
    ["G", "担当者", "XLOOKUP←I", "★ 新規追加（担当者名）"],
    ["H", "メールアドレス", "XLOOKUP←N", "連絡先メール"],
    ["I", "会社HP URL", "XLOOKUP←P", "任意"],
    ["J", "受付完了", "checkbox 手動", "ON で請求書送信"],
    ["K", "請求書送信日時", "タイムスタンプ 自動", "送信時に自動記録"],
    ["L", "入金完了", "checkbox 手動", "ON でお礼状送信"],
    ["M", "お礼状送信日時", "タイムスタンプ 自動", "送信時に自動記録"],
  ];
  const hdr = ["列", "カラム名", "区分", "説明"].map(t => ({ text: t, options: { fill: { color: NAVY }, color: WHITE, bold: true } }));
  const rows = [hdr, ...cols.map((c) => {
    const isCheck = c[0] === "J" || c[0] === "L";
    const isNew = c[0] === "G";
    const bg = isNew ? "fff3cd" : (isCheck ? "e8f8f0" : WHITE);
    return c.map((v, j) => ({ text: v, options: { fill: { color: bg }, color: j === 0 ? (isCheck ? GREEN : BLUE) : (isNew && j >= 2 ? "9a6a00" : NAVY), bold: j <= 1 || isNew } }));
  })];
  s.addTable(rows, { x: 0.3, y: 0.92, w: 9.4, colW: [0.45, 2.6, 2.3, 4.05], border: { pt: 0.5, color: "cccccc" }, fontFace: "Meiryo", fontSize: 10.5, rowH: 0.28 });
  s.addShape(pres.shapes.RECTANGLE, { x: 0.3, y: 5.18, w: 9.4, h: 0.32, fill: { color: "fff3cd" }, line: { color: "ffc107", width: 1 } });
  s.addText("注: B〜I 列は XLOOKUP で協賛申込み一覧から自動参照。G列「担当者」を新設（v1.99）。J・L列はチェックボックス、K・M列は送信時に日時を自動記録。", { x: 0.35, y: 5.18, w: 9.3, h: 0.32, fontSize: 9.5, color: "7d6608", fontFace: "Meiryo", valign: "middle", margin: 0 });
}

// ─── SLIDE 11 — データモデル③：操作ログ ─────────────────────────────────────
{
  const s = pres.addSlide(); s.background = { color: WHITE };
  header(s, "データモデル③：操作ログ（監査ログ）", 24);
  s.addText("セル編集・構造変更・送信操作を自動で記録する監査ログ。誰が・いつ・どのセルに・何をしたかを残す。", { x: 0.4, y: 0.95, w: 9.2, h: 0.35, fontSize: 11.5, color: NAVY, fontFace: "Meiryo" });
  const cols = [
    ["日時", "yyyy/MM/dd HH:mm:ss（JST）"],
    ["実行者", "操作者メール。別ドメインは「外部ユーザー/別ドメイン」"],
    ["シート", "操作対象のシート名"],
    ["セル", "対象セルの A1 表記（または範囲）"],
    ["操作", "入力/変更/削除/請求書送信/お礼状送信/受付完了 解除 など"],
    ["ステータス", "操作成功 / 操作失敗"],
  ];
  const hdr = ["列", "内容"].map(t => ({ text: t, options: { fill: { color: NAVY }, color: WHITE, bold: true } }));
  const rows = [hdr, ...cols.map((c, i) => [
    { text: c[0], options: { fill: { color: i % 2 === 0 ? "eef4fb" : WHITE }, color: BLUE, bold: true } },
    { text: c[1], options: { fill: { color: i % 2 === 0 ? "eef4fb" : WHITE }, color: NAVY } },
  ])];
  s.addTable(rows, { x: 0.4, y: 1.4, w: 9.2, colW: [1.8, 7.4], border: { pt: 0.5, color: "cccccc" }, fontFace: "Meiryo", fontSize: 12, rowH: 0.5 });
  s.addText("記録元: _logAudit（onEdit）／ onChangeInstallable（行列の挿入削除）／ _logAction（請求書・お礼状などの送信操作）", { x: 0.4, y: 4.95, w: 9.2, h: 0.35, fontSize: 10, color: "777777", fontFace: "Meiryo" });
  footer(s);
}

// ─── SLIDE 12 — Info シート設定キー ──────────────────────────────────────────
{
  const s = pres.addSlide(); s.background = { color: LBLUE };
  header(s, "Info シート設定キー");
  const keys = [
    ["EVENT_NAME", "イベント名"],
    ["PAYMENT_DUE", "入金期限"],
    ["OFFICE_EMAIL", "事務局メールアドレス"],
    ["HANKO_FILE_ID", "印影PNGのDriveファイルID"],
    ["BG_IMAGE_ID", "フォーム背景画像のファイルID"],
    ["ROOT_FOLDER_ID", "プロジェクト作成先フォルダID"],
    ["PRICE_S 〜 PRICE_E", "各区分の協賛金額（円）"],
    ["DATA_SPREADSHEET_ID", "データSS ID（自動設定）"],
    ["ORG_NAME / ORG_REP", "発行者組織名・代表者名"],
    ["INVOICE_REG_NO", "インボイス登録番号"],
    ["BANK_NAME/NO/HOLDER/REP", "振込先銀行情報"],
    ["ORG_TEL / ORG_FAX", "事務局 電話・FAX"],
    ["OFFICE_HOURS", "受付時間（メール文末）"],
    ["RECEIPT_NO_PREFIX", "受付番号プレフィックス"],
    ["MIN_MAIL_QUOTA", "メール残数の最低ライン（既定5）"],
    ["KUBUN_SA_START/END", "S・A 区分の受付期間"],
    ["KUBUN_BCDE_START/END", "B〜E 区分の受付期間"],
    ["SHOW_PERIOD", "申込み期間ボックス表示 ON/OFF"],
  ];
  const colW = 4.45, rowH = 0.42, startY = 0.95, perCol = 9;
  keys.forEach((kv, i) => {
    const col = Math.floor(i / perCol), row = i % perCol;
    const kx = 0.3 + col * (colW + 0.5), ky = startY + row * rowH;
    s.addShape(pres.shapes.RECTANGLE, { x: kx, y: ky, w: colW, h: rowH - 0.06, fill: { color: i % 2 === 0 ? WHITE : "e8f0fa" }, line: { color: "bbccdd", width: 0.5 } });
    s.addText([{ text: kv[0], options: { bold: true } }, { text: "  — " + kv[1] }],
      { x: kx + 0.1, y: ky, w: colW - 0.2, h: rowH - 0.06, fontSize: 10, color: NAVY, fontFace: "Meiryo", margin: 0, valign: "middle" });
  });
}

// ─── SLIDE 13 — 外部・メールインターフェース ───────────────────────────────
{
  const s = pres.addSlide(); s.background = { color: WHITE };
  header(s, "外部・メールインターフェース", 24);
  // Web form interface (compact)
  s.addText("Web フォーム", { x: 0.35, y: 0.95, w: 4.4, h: 0.32, fontSize: 13, bold: true, color: BLUE, fontFace: "Meiryo" });
  const wf = [
    ["URL", "GAS Web アプリ /exec（公開）"],
    ["認証", "Google アカウント不要"],
    ["方式", "GET 表示 / google.script.run 送信"],
    ["QR", "?qr=1 でフォームURLのQR表示"],
  ];
  wf.forEach((r, i) => {
    const y = 1.32 + i * 0.5;
    s.addShape(pres.shapes.RECTANGLE, { x: 0.35, y, w: 1.3, h: 0.45, fill: { color: BLUE }, line: { width: 0 } });
    s.addText(r[0], { x: 0.35, y, w: 1.3, h: 0.45, fontSize: 10.5, bold: true, color: WHITE, fontFace: "Meiryo", align: "center", valign: "middle", margin: 0 });
    s.addShape(pres.shapes.RECTANGLE, { x: 1.65, y, w: 3.1, h: 0.45, fill: { color: i % 2 === 0 ? "f0f4f8" : WHITE }, line: { color: "dddddd", width: 0.5 } });
    s.addText(r[1], { x: 1.72, y, w: 3.0, h: 0.45, fontSize: 9.5, color: NAVY, fontFace: "Meiryo", valign: "middle", margin: 0 });
  });
  // Mail cards (right)
  s.addText("メール（4種）", { x: 5.0, y: 0.95, w: 4.6, h: 0.32, fontSize: 13, bold: true, color: BLUE, fontFace: "Meiryo" });
  const mails = [
    { t: "受付確認＋請求書（B〜E）", c: ACCENT, d: "申込み直後・自動／PDF添付" },
    { t: "受付確認のみ（S・A）", c: BLUE, d: "申込み直後・自動／添付なし" },
    { t: "請求書送付（S・A 手動）", c: "8e44ad", d: "受付完了チェック時／PDF添付" },
    { t: "お礼状（全区分）", c: NAVY, d: "入金完了チェック時／PDF添付" },
  ];
  mails.forEach((m, i) => {
    const y = 1.32 + i * 0.92;
    s.addShape(pres.shapes.RECTANGLE, { x: 5.0, y, w: 4.65, h: 0.82, fill: { color: WHITE }, line: { color: m.c, width: 1.5 }, shadow: makeShadow() });
    s.addShape(pres.shapes.RECTANGLE, { x: 5.0, y, w: 0.12, h: 0.82, fill: { color: m.c }, line: { width: 0 } });
    s.addText([{ text: m.t, options: { bold: true, breakLine: true } }, { text: m.d, options: { fontSize: 10 } }],
      { x: 5.25, y: y + 0.06, w: 4.3, h: 0.72, fontSize: 11.5, color: NAVY, fontFace: "Meiryo", valign: "middle" });
  });
  footer(s);
}

// ─── SLIDE 14 — 非機能要件 ───────────────────────────────────────────────────
{
  const s = pres.addSlide(); s.background = { color: WHITE };
  header(s, "非機能要件");
  const nfr = [
    ["可用性", "Google インフラに準拠（高稼働率）"],
    ["性能", "フォーム送信は数秒以内・GAS 6分制限内で処理"],
    ["セキュリティ", "HTTPS・OAuth・操作ログ・印影/設定は Drive/Properties 管理"],
    ["メール送信上限", "残数が MIN_MAIL_QUOTA 未満でフォーム自動停止＋通知"],
    ["排他制御", "LockService で二重登録・競合を防止"],
    ["タイムゾーン", "Asia/Tokyo（JST）で固定"],
    ["保守性", "ファイル分割・命名規約統一・定数集中管理（Config.gs）"],
    ["バックアップ", "Google Sheets の版履歴による自動バックアップ"],
  ];
  const hdr = ["項目", "要件"].map(t => ({ text: t, options: { fill: { color: NAVY }, color: WHITE, bold: true } }));
  const rows = [hdr, ...nfr.map((r, i) => [
    { text: r[0], options: { fill: { color: i % 2 === 0 ? "eef4fb" : WHITE }, color: BLUE, bold: true } },
    { text: r[1], options: { fill: { color: i % 2 === 0 ? "eef4fb" : WHITE }, color: NAVY } },
  ])];
  s.addTable(rows, { x: 0.3, y: 1.0, w: 9.4, colW: [2.4, 7.0], border: { pt: 0.5, color: "cccccc" }, fontFace: "Meiryo", fontSize: 12.5, rowH: 0.5 });
}

// ─── SLIDE 15 — まとめ ───────────────────────────────────────────────────────
{
  const s = pres.addSlide(); s.background = { color: NAVY };
  s.addShape(pres.shapes.OVAL, { x: -0.5, y: 3.5, w: 3, h: 3, fill: { color: BLUE, transparency: 70 }, line: { width: 0 } });
  s.addShape(pres.shapes.OVAL, { x: 8.0, y: -0.5, w: 2.5, h: 2.5, fill: { color: LBLUE, transparency: 70 }, line: { width: 0 } });
  s.addText("まとめ", { x: 0.5, y: 0.25, w: 9, h: 0.8, fontSize: 38, bold: true, color: WHITE, fontFace: "Meiryo", margin: 0 });
  s.addShape(pres.shapes.RECTANGLE, { x: 0.5, y: 0.98, w: 9, h: 0.03, fill: { color: LBLUE }, line: { width: 0 } });
  const strengths = [
    { icon: "コスト", text: "GAS + Workspace によるゼロ運用コスト・サーバーレス" },
    { icon: "自動化", text: "受付→請求→お礼状の PDF生成・送信を自動化" },
    { icon: "連携", text: "手作業シートが XLOOKUP で申込みデータと連動" },
    { icon: "監査", text: "操作ログで誰が・いつ・何をしたかを記録" },
  ];
  const cardW = 4.3, cardH = 1.5;
  strengths.forEach((item, i) => {
    const col = i % 2, row = Math.floor(i / 2);
    const cx = 0.5 + col * (cardW + 0.55), cy = 1.2 + row * (cardH + 0.25);
    s.addShape(pres.shapes.RECTANGLE, { x: cx, y: cy, w: cardW, h: cardH, fill: { color: BLUE, transparency: 20 }, line: { color: LBLUE, width: 1 } });
    s.addShape(pres.shapes.OVAL, { x: cx + 0.15, y: cy + 0.15, w: 0.7, h: 0.7, fill: { color: LBLUE }, line: { width: 0 } });
    s.addText(item.icon, { x: cx + 0.15, y: cy + 0.15, w: 0.7, h: 0.7, fontSize: 10, bold: true, color: NAVY, fontFace: "Meiryo", align: "center", valign: "middle", margin: 0 });
    s.addText(item.text, { x: cx + 1.0, y: cy + 0.2, w: cardW - 1.15, h: cardH - 0.4, fontSize: 12.5, color: WHITE, fontFace: "Meiryo" });
  });
  s.addText(`WebHanabi — 川口花火大会 協賛管理システム ｜ ${VERSION} ｜ ${DATESTR}`, { x: 0.5, y: 5.2, w: 9, h: 0.35, fontSize: 11, color: "aaaaaa", fontFace: "Meiryo", align: "center", margin: 0 });
}

pres.writeFile({ fileName: "/Users/minhsang1601/GitClone/WebHanabi/Document/基本設計書_WebVer199.pptx" })
  .then(() => console.log("Done: 基本設計書_WebVer199.pptx"))
  .catch(e => { console.error(e); process.exit(1); });
