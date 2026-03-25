import pptxgen from "pptxgenjs";
import React from "react";
import ReactDOMServer from "react-dom/server";
import sharp from "sharp";
import fs from "fs";
import path from "path";
import { fileURLToPath } from "url";

// react-icons
import {
  FaCheckSquare, FaBolt, FaBookOpen, FaGraduationCap,
  FaComments, FaPhone, FaEnvelope, FaGlobe, FaMapMarkerAlt,
  FaRocket, FaHandshake, FaChartLine, FaSearch, FaShareAlt,
  FaSyncAlt, FaTags, FaBook, FaDatabase, FaQuoteLeft,
  FaStar, FaUsers, FaClock, FaLightbulb, FaCheckCircle,
  FaNewspaper, FaDesktop, FaChalkboardTeacher, FaCheck,
  FaCalendarAlt, FaClipboardList, FaCommentDots, FaTrophy,
  FaBuilding, FaArrowRight, FaCrown
} from "react-icons/fa";

const __dirname = path.dirname(fileURLToPath(import.meta.url));

// ============================================================
// テーマ定義（モノトーン＋ブルー）
// ============================================================
const theme = {
  primary: "1A1A1A",
  secondary: "E5E5E5",
  accent1: "0066FF",
  accent2: "C8963E",
  bg: "FFFFFF",
  textDark: "1A1A1A",
  textLight: "808080",
  fontHeader: "Noto Sans JP",
  fontBody: "Noto Sans JP",
};

// ============================================================
// レイアウト定数
// ============================================================
const SLIDE_W = 10;
const SLIDE_H = 5.625;
const HEADER_H = 0.7;
const MARGIN_X = 0.6;
const MARGIN_Y = 0.5;
const CONTENT_W = SLIDE_W - MARGIN_X * 2; // 8.8
const CONTENT_AREA_H = SLIDE_H - HEADER_H; // 4.925

function centerY(contentH) {
  return HEADER_H + (CONTENT_AREA_H - contentH) / 2;
}

function distributeX(n, itemW, totalW = CONTENT_W, startX = MARGIN_X) {
  const gap = (totalW - itemW * n) / (n + 1);
  return Array.from({ length: n }, (_, i) => startX + gap + i * (itemW + gap));
}

// ============================================================
// アイコンユーティリティ
// ============================================================
async function iconToBase64Png(IconComponent, color, size = 256) {
  const svgString = ReactDOMServer.renderToStaticMarkup(
    React.createElement(IconComponent, { color, size })
  );
  const svgBuffer = Buffer.from(
    `<svg xmlns="http://www.w3.org/2000/svg" width="${size}" height="${size}">${svgString}</svg>`
  );
  const pngBuffer = await sharp(svgBuffer).resize(size, size).png().toBuffer();
  return `data:image/png;base64,${pngBuffer.toString("base64")}`;
}

// ============================================================
// 共通パーツ
// ============================================================
function addHeaderBar(slide, title) {
  slide.addShape("rect", {
    x: 0, y: 0, w: SLIDE_W, h: HEADER_H,
    fill: { color: theme.primary },
  });
  slide.addText(title, {
    x: MARGIN_X, y: 0, w: CONTENT_W, h: HEADER_H,
    color: "FFFFFF",
    fontSize: 20,
    fontFace: theme.fontHeader,
    bold: true,
    valign: "middle",
  });
}

function addCardShadow(slide, x, y, w, h) {
  slide.addShape("rect", {
    x, y, w, h,
    fill: { color: "FFFFFF" },
    rectRadius: 0.1,
    shadow: { type: "outer", blur: 6, offset: 2, color: "000000", opacity: 0.15 },
  });
}

// ============================================================
// Slide 1: T01 表紙（ダーク）
// ============================================================
function addSlide01_Cover(pres) {
  const slide = pres.addSlide();
  slide.background = { fill: theme.primary };

  // 薄い装飾ライン（ゴールド）
  slide.addShape("rect", {
    x: 1.5, y: 1.8, w: 7, h: 0.02,
    fill: { color: theme.accent2 },
  });

  // タイトル
  slide.addText("AI ProSide", {
    x: 0.5, y: 1.9, w: 9, h: 1.0,
    color: "FFFFFF",
    fontSize: 48,
    fontFace: theme.fontHeader,
    bold: true,
    align: "center",
    valign: "middle",
  });

  // キャッチフレーズ
  slide.addText("月額5万円で、あなたのそばにAIのプロを。", {
    x: 0.5, y: 2.9, w: 9, h: 0.6,
    color: "CCCCCC",
    fontSize: 20,
    fontFace: theme.fontBody,
    align: "center",
    valign: "middle",
  });

  // 装飾ライン下（ゴールド）
  slide.addShape("rect", {
    x: 1.5, y: 3.7, w: 7, h: 0.02,
    fill: { color: theme.accent2 },
  });

  // 会社名・日付
  slide.addText("株式会社ノヴァリス", {
    x: 0.5, y: 4.5, w: 9, h: 0.4,
    color: "999999",
    fontSize: 14,
    fontFace: theme.fontBody,
    align: "center",
  });
  slide.addText("2026年3月", {
    x: 0.5, y: 4.9, w: 9, h: 0.3,
    color: "777777",
    fontSize: 12,
    fontFace: theme.fontBody,
    align: "center",
  });
}

// ============================================================
// Slide 2: T10 共感チェックリスト
// ============================================================
async function addSlide02_Empathy(pres) {
  const slide = pres.addSlide();
  slide.background = { fill: theme.bg };
  addHeaderBar(slide, "こんなお悩み、ありませんか？");

  // 左アクセントバー
  slide.addShape("rect", {
    x: 0, y: HEADER_H, w: 0.08, h: SLIDE_H - HEADER_H,
    fill: { color: theme.accent1 },
  });

  const items = [
    "AIの進化が速すぎて、最新情報を追いきれない",
    "ChatGPT、Claude、Gemini... 結局どれを使えばいいかわからない",
    "便利そうなのはわかるけど、自社でどう活かせばいいか見えない",
    "困ったときに気軽に聞ける相手がいない",
    "自分で勉強する時間も余裕もない",
    "でも、このままAIを導入しないとまずいと感じている",
  ];

  const checkIcon = await iconToBase64Png(FaCheckSquare, `#${theme.accent1}`, 128);

  const listH = items.length * 0.55;
  const startY = centerY(listH + 0.8);

  for (let i = 0; i < items.length; i++) {
    const y = startY + i * 0.55;
    slide.addImage({ data: checkIcon, x: 1.0, y: y + 0.05, w: 0.3, h: 0.3 });
    slide.addText(items[i], {
      x: 1.5, y, w: 7.5, h: 0.45,
      color: theme.textDark,
      fontSize: 16,
      fontFace: theme.fontBody,
      valign: "middle",
    });
  }

  // 下部メッセージ
  slide.addText("1つでも当てはまるなら、このサービスはあなたのためのものです。", {
    x: MARGIN_X, y: startY + listH + 0.2, w: CONTENT_W, h: 0.5,
    color: theme.accent1,
    fontSize: 15,
    fontFace: theme.fontBody,
    bold: true,
    align: "center",
  });
}

// ============================================================
// Slide 3: T22 数字コールアウト
// ============================================================
function addSlide03_Numbers(pres) {
  const slide = pres.addSlide();
  slide.background = { fill: theme.bg };
  addHeaderBar(slide, "AI人材確保の現実");

  const numbers = [
    { value: "30-50", unit: "万円/月", label: "AI人材の採用コスト", note: "人件費として毎月発生" },
    { value: "10-20", unit: "万円/回", label: "AIコンサルの相談料", note: "スポットで終わり継続性なし" },
    { value: "∞", unit: "", label: "自力での情報収集コスト", note: "終わりのない時間投資" },
  ];

  const itemW = 2.6;
  const xs = distributeX(3, itemW);
  const contentH = 2.8;
  const startY = centerY(contentH);

  numbers.forEach((num, i) => {
    addCardShadow(slide, xs[i], startY, itemW, contentH);

    slide.addText(num.value, {
      x: xs[i], y: startY + 0.2, w: itemW, h: 1.0,
      color: theme.accent1,
      fontSize: 60,
      fontFace: theme.fontHeader,
      bold: true,
      align: "center",
      valign: "middle",
    });
    if (num.unit) {
      slide.addText(num.unit, {
        x: xs[i], y: startY + 1.15, w: itemW, h: 0.3,
        color: theme.textLight,
        fontSize: 14,
        fontFace: theme.fontBody,
        align: "center",
      });
    }
    slide.addText(num.label, {
      x: xs[i], y: startY + 1.5, w: itemW, h: 0.5,
      color: theme.textDark,
      fontSize: 16,
      fontFace: theme.fontHeader,
      bold: true,
      align: "center",
    });
    slide.addText(num.note, {
      x: xs[i] + 0.15, y: startY + 2.0, w: itemW - 0.3, h: 0.4,
      color: theme.textLight,
      fontSize: 12,
      fontFace: theme.fontBody,
      align: "center",
    });
  });
}

// ============================================================
// Slide 4: T26 比較表
// ============================================================
function addSlide04_ComparisonTable(pres) {
  const slide = pres.addSlide();
  slide.background = { fill: theme.bg };
  addHeaderBar(slide, "今ある選択肢と、その限界");

  const headerRow = ["選択肢", "コスト", "課題"];
  const dataRows = [
    ["AI人材を1人雇う", "月30-50万円", "採用が難しい、教育コストもかかる"],
    ["新人社員を雇う", "月20万円〜", "AIの知識がない、育成に時間がかかる"],
    ["AIコンサルに相談", "1回10-20万円", "スポットで終わる、継続性がない"],
    ["一般的なAI顧問", "月10-20万円", "聞かれるまで動かない、情報提供なし"],
    ["自分で情報収集", "無料（時間コスト大）", "情報過多、全工程を自力でこなす必要あり"],
    ["AI ProSide", "月5万円〜", "情報提供から質問対応まで全部やる"],
  ];

  const rows = [];
  // ヘッダー行
  rows.push(headerRow.map((h) => ({
    text: h,
    options: {
      bold: true,
      color: "FFFFFF",
      fill: { color: theme.primary },
      fontSize: 13,
      fontFace: theme.fontHeader,
      align: "center",
      valign: "middle",
    },
  })));

  // データ行
  dataRows.forEach((row, rowIdx) => {
    const isLast = rowIdx === dataRows.length - 1;
    rows.push(row.map((cell, colIdx) => ({
      text: cell,
      options: {
        bold: isLast,
        color: isLast ? "FFFFFF" : theme.textDark,
        fill: { color: isLast ? theme.accent1 : (rowIdx % 2 === 0 ? "F5F5F5" : "FFFFFF") },
        fontSize: 12,
        fontFace: theme.fontBody,
        align: colIdx === 0 ? "left" : "center",
        valign: "middle",
      },
    })));
  });

  const tableW = 8.8;
  const tableH = 3.5;
  const tableY = centerY(tableH);

  slide.addTable(rows, {
    x: MARGIN_X, y: tableY, w: tableW,
    colW: [3.0, 2.4, 3.4],
    rowH: 0.5,
    border: { type: "solid", pt: 0.5, color: "DDDDDD" },
  });
}

// ============================================================
// Slide 5: T12 テキスト＋画像右
// ============================================================
function addSlide05_Concept(pres) {
  const slide = pres.addSlide();
  slide.background = { fill: theme.bg };
  addHeaderBar(slide, "AIのプロが、あなたのそばに");

  const textX = MARGIN_X;
  const textW = 5.0;
  const contentH = 3.5;
  const startY = centerY(contentH);

  // テキスト側
  slide.addText("「距離感」がサービスの核心です", {
    x: textX, y: startY, w: textW, h: 0.6,
    color: theme.textDark,
    fontSize: 20,
    fontFace: theme.fontHeader,
    bold: true,
  });

  const bullets = [
    { text: "ナレッジベース（週次更新）で\nいつでも最新情報にアクセス", opts: { fontSize: 14, fontFace: theme.fontBody, color: theme.textDark, bullet: true, paraSpaceAfter: 8 } },
    { text: "チャット質問し放題で\nテキストですぐ聞ける", opts: { fontSize: 14, fontFace: theme.fontBody, color: theme.textDark, bullet: true, paraSpaceAfter: 8 } },
    { text: "電話・ハドル即対応で\n声で、画面で、その場で解決", opts: { fontSize: 14, fontFace: theme.fontBody, color: theme.textDark, bullet: true, paraSpaceAfter: 8 } },
  ];

  slide.addText(bullets, {
    x: textX, y: startY + 0.8, w: textW, h: 2.5,
    valign: "top",
  });

  slide.addText("プランが上がるごとに「距離」が縮まる設計", {
    x: textX, y: startY + 2.8, w: textW, h: 0.5,
    color: theme.accent1,
    fontSize: 13,
    fontFace: theme.fontBody,
    bold: true,
  });

  // 画像側
  const imgPath = path.join(__dirname, "assets", "concept-proside.png");
  if (fs.existsSync(imgPath)) {
    slide.addImage({
      path: imgPath,
      x: 5.3, y: HEADER_H + 0.2, w: 4.3, h: CONTENT_AREA_H - 0.4,
      rounding: true,
    });
  } else {
    // 画像がない場合のフォールバック: ブルーのプレースホルダー
    slide.addShape("rect", {
      x: 5.3, y: HEADER_H + 0.2, w: 4.3, h: CONTENT_AREA_H - 0.4,
      fill: { color: "EBF2FF" },
      rectRadius: 0.15,
    });
    slide.addText("AI ProSide", {
      x: 5.3, y: HEADER_H + 0.2, w: 4.3, h: CONTENT_AREA_H - 0.4,
      color: theme.accent1,
      fontSize: 28,
      fontFace: theme.fontHeader,
      bold: true,
      align: "center",
      valign: "middle",
    });
  }
}

// ============================================================
// Slide 6: T14 3カラム差別化
// ============================================================
async function addSlide06_ThreeFeatures(pres) {
  const slide = pres.addSlide();
  slide.background = { fill: theme.bg };
  addHeaderBar(slide, "3つの差別化ポイント");

  const features = [
    {
      icon: FaBookOpen,
      title: "コンテンツの質と蓄積",
      desc: "週次で更新される実践的なAI導入マニュアル。SNSの断片情報ではなく、導入手順まで含めた体系的な資料を提供します",
    },
    {
      icon: FaBolt,
      title: "即時応答性",
      desc: "チャットだけでなく、ハドル・電話で当日対応。競合の「最短1営業日以内」とは一線を画す即時対応力です",
    },
    {
      icon: FaGraduationCap,
      title: "自走化へのコミット",
      desc: "「丸投げ」ではなく「自走」がゴール。計画立案・課題出し・フィードバックで、御社自身がAIを使いこなせるよう導きます",
    },
  ];

  const colW = 2.6;
  const xs = distributeX(3, colW);
  const cardH = 3.4;
  const startY = centerY(cardH);
  const circleSize = 0.9;

  for (let i = 0; i < features.length; i++) {
    const f = features[i];
    const cx = xs[i];

    // カード背景
    addCardShadow(slide, cx, startY, colW, cardH);

    // アイコン背景丸
    const circleX = cx + (colW - circleSize) / 2;
    const circleY = startY + 0.25;
    slide.addShape("ellipse", {
      x: circleX, y: circleY, w: circleSize, h: circleSize,
      fill: { color: theme.accent1 },
    });

    // アイコン（白）
    const iconData = await iconToBase64Png(f.icon, "#FFFFFF", 256);
    const iconSize = 0.5;
    slide.addImage({
      data: iconData,
      x: circleX + (circleSize - iconSize) / 2,
      y: circleY + (circleSize - iconSize) / 2,
      w: iconSize, h: iconSize,
    });

    // タイトル
    slide.addText(f.title, {
      x: cx + 0.15, y: startY + 1.3, w: colW - 0.3, h: 0.5,
      color: theme.textDark,
      fontSize: 15,
      fontFace: theme.fontHeader,
      bold: true,
      align: "center",
    });

    // 説明
    slide.addText(f.desc, {
      x: cx + 0.2, y: startY + 1.8, w: colW - 0.4, h: 1.4,
      color: theme.textLight,
      fontSize: 12,
      fontFace: theme.fontBody,
      align: "left",
      valign: "top",
      lineSpacingMultiple: 1.3,
    });
  }
}

// ============================================================
// Slide 7: T26 競合比較表
// ============================================================
function addSlide07_CompetitorComparison(pres) {
  const slide = pres.addSlide();
  slide.background = { fill: theme.bg };
  addHeaderBar(slide, "他社サービスとの比較");

  // 比較データ（リサーチに基づく）
  const headers = ["", "A社\nAI顧問", "B社\nAI支援", "C社\nAI伴走顧問", "AI ProSide"];
  const dataRows = [
    ["チャット相談",       "無制限",       "無制限",       "○",           "無制限"],
    ["定例ミーティング",   "月1回",        "月2回",        "月2回",        "キックオフ\n+必要時に随時"],
    ["最新情報の定期配信", "×",            "×",            "×",           "週次更新"],
    ["即時対応\n（電話・ハドル）", "×",     "×",            "×",           "当日対応"],
    ["社内共有可能な\nナレッジベース", "×",  "×",            "×",           "URL共有で\n全社員アクセス可"],
    ["画面共有での\n実務指導", "×",         "定例内のみ",   "定例内のみ",   "いつでも対応"],
    ["対応速度",           "1-2営業日",    "最短1営業日",  "最短1営業日",  "当日"],
    ["月額料金",           "5万円〜",      "10万円",       "11万円〜",     "5万円〜"],
  ];

  const numCols = headers.length;
  // 列幅: 項目名列を広めに、AI ProSide列をやや広く
  const colWidths = [1.8, 1.5, 1.5, 1.5, 2.2];
  const tableW = colWidths.reduce((a, b) => a + b, 0);
  const tableX = (SLIDE_W - tableW) / 2;

  const rows = [];

  // ヘッダー行
  rows.push(headers.map((h, colIdx) => ({
    text: h,
    options: {
      bold: true,
      color: colIdx === numCols - 1 ? "FFFFFF" : "FFFFFF",
      fill: { color: colIdx === numCols - 1 ? theme.accent2 : theme.primary },
      fontSize: 12,
      fontFace: theme.fontHeader,
      align: "center",
      valign: "middle",
    },
  })));

  // データ行
  dataRows.forEach((row, rowIdx) => {
    rows.push(row.map((cell, colIdx) => {
      const isProSide = colIdx === numCols - 1;
      const isFeatureCol = colIdx === 0;
      const isX = cell === "×";

      let cellColor = theme.textDark;
      if (isX) cellColor = "CC0000";
      if (isProSide && !isX) cellColor = theme.accent1;

      return {
        text: cell,
        options: {
          bold: isFeatureCol || isProSide,
          color: cellColor,
          fill: {
            color: isProSide
              ? "FDF8EF"
              : (rowIdx % 2 === 0 ? "F5F5F5" : "FFFFFF"),
          },
          fontSize: 12,
          fontFace: isFeatureCol ? theme.fontHeader : theme.fontBody,
          align: isFeatureCol ? "left" : "center",
          valign: "middle",
        },
      };
    }));
  });

  const rowH = 0.45;
  const tableH = (dataRows.length + 1) * rowH;
  const tableY = centerY(tableH);

  slide.addTable(rows, {
    x: tableX, y: tableY, w: tableW,
    colW: colWidths,
    rowH: rowH,
    border: { type: "solid", pt: 0.5, color: "DDDDDD" },
  });
}

// ============================================================
// Slide 8: T40 料金表
// ============================================================
async function addSlide08_Pricing(pres) {
  const slide = pres.addSlide();
  slide.background = { fill: theme.bg };
  addHeaderBar(slide, "料金プラン");

  const plans = [
    {
      name: "ライトプラン",
      price: "5万円",
      period: "/月",
      badge: null,
      features: [
        "AI導入マニュアル（週次配信）",
        "チャット質問し放題",
        "キックオフMTG",
      ],
    },
    {
      name: "スタンダードプラン",
      price: "10万円",
      period: "/月",
      badge: "おすすめ",
      features: [
        "ライトプランの全内容",
        "電話・ハドル即時対応",
        "画面共有での実務指導",
        "対応時間 9:00〜19:00",
      ],
    },
    {
      name: "エンタープライズ",
      price: "要問合せ",
      period: "",
      badge: null,
      features: [
        "自社専用システム開発",
        "業務効率化の仕組み構築",
        "事業を伸ばすサービス開発",
      ],
    },
  ];

  const cardW = 2.6;
  const cardH = 3.6;
  const xs = distributeX(3, cardW);
  const startY = centerY(cardH + 0.3);

  const checkIcon = await iconToBase64Png(FaCheck, `#${theme.accent1}`, 128);

  for (let i = 0; i < plans.length; i++) {
    const p = plans[i];
    const x = xs[i];
    const isRecommended = p.badge !== null;

    // カード
    addCardShadow(slide, x, startY, cardW, cardH);

    // 推奨バッジ（ゴールド）
    if (isRecommended) {
      slide.addShape("rect", {
        x, y: startY, w: cardW, h: 0.35,
        fill: { color: theme.accent2 },
        rectRadius: 0.1,
      });
      slide.addText(p.badge, {
        x, y: startY, w: cardW, h: 0.35,
        color: "FFFFFF",
        fontSize: 12,
        fontFace: theme.fontHeader,
        bold: true,
        align: "center",
        valign: "middle",
      });
    }

    const topOffset = isRecommended ? 0.4 : 0.2;

    // プラン名
    slide.addText(p.name, {
      x: x + 0.15, y: startY + topOffset, w: cardW - 0.3, h: 0.4,
      color: theme.textDark,
      fontSize: 15,
      fontFace: theme.fontHeader,
      bold: true,
      align: "center",
    });

    // 価格
    slide.addText(p.price, {
      x: x + 0.15, y: startY + topOffset + 0.4, w: cardW - 0.3, h: 0.6,
      color: theme.accent1,
      fontSize: 32,
      fontFace: theme.fontHeader,
      bold: true,
      align: "center",
      valign: "middle",
    });
    if (p.period) {
      slide.addText(p.period, {
        x: x + 0.15, y: startY + topOffset + 0.85, w: cardW - 0.3, h: 0.25,
        color: theme.textLight,
        fontSize: 12,
        fontFace: theme.fontBody,
        align: "center",
      });
    }

    // 区切り線
    const lineY = startY + topOffset + 1.15;
    slide.addShape("rect", {
      x: x + 0.3, y: lineY, w: cardW - 0.6, h: 0.015,
      fill: { color: theme.secondary },
    });

    // 特徴リスト
    for (let j = 0; j < p.features.length; j++) {
      const fy = lineY + 0.15 + j * 0.45;
      slide.addImage({ data: checkIcon, x: x + 0.2, y: fy + 0.05, w: 0.2, h: 0.2 });
      slide.addText(p.features[j], {
        x: x + 0.5, y: fy, w: cardW - 0.7, h: 0.35,
        color: theme.textDark,
        fontSize: 12,
        fontFace: theme.fontBody,
        valign: "middle",
      });
    }
  }

  // コーチングオプション注記
  slide.addText("全プランに +5万円/月 でコーチングオプション（戦略MTG・課題出し・フィードバック）を追加可能", {
    x: MARGIN_X, y: SLIDE_H - 0.55, w: CONTENT_W, h: 0.4,
    color: theme.textLight,
    fontSize: 12,
    fontFace: theme.fontBody,
    align: "center",
  });
}

// ============================================================
// Slide 9: T10 コーチングオプション詳細
// ============================================================
async function addSlide09_Coaching(pres) {
  const slide = pres.addSlide();
  slide.background = { fill: theme.bg };
  addHeaderBar(slide, "コーチングオプション（+5万円/月）");

  // 左アクセントバー
  slide.addShape("rect", {
    x: 0, y: HEADER_H, w: 0.08, h: SLIDE_H - HEADER_H,
    fill: { color: theme.accent1 },
  });

  const items = [
    {
      icon: FaCalendarAlt,
      title: "戦略MTG",
      desc: "何をするかの計画立案。AIをどう活用するか、御社の状況に合わせたロードマップを一緒に策定します",
    },
    {
      icon: FaClipboardList,
      title: "課題出し",
      desc: "実践すべきことを具体的に指示。「次のMTGまでにこれをやってください」と明確なアクションを提示します",
    },
    {
      icon: FaCommentDots,
      title: "フィードバック",
      desc: "やった結果を見て改善指導。うまくいった点・改善点を丁寧にフィードバックし、次の一歩を示します",
    },
  ];

  const itemH = 1.1;
  const gap = 0.25;
  const totalH = items.length * itemH + (items.length - 1) * gap;
  const startY = centerY(totalH);

  for (let i = 0; i < items.length; i++) {
    const item = items[i];
    const y = startY + i * (itemH + gap);

    // カード背景
    addCardShadow(slide, 1.0, y, 8.0, itemH);

    // アイコン背景丸
    const circleSize = 0.7;
    slide.addShape("ellipse", {
      x: 1.25, y: y + (itemH - circleSize) / 2,
      w: circleSize, h: circleSize,
      fill: { color: theme.accent1 },
    });
    const iconData = await iconToBase64Png(item.icon, "#FFFFFF", 128);
    slide.addImage({
      data: iconData,
      x: 1.25 + 0.15, y: y + (itemH - 0.4) / 2, w: 0.4, h: 0.4,
    });

    // タイトル
    slide.addText(item.title, {
      x: 2.2, y: y + 0.1, w: 6.5, h: 0.35,
      color: theme.textDark,
      fontSize: 16,
      fontFace: theme.fontHeader,
      bold: true,
    });

    // 説明
    slide.addText(item.desc, {
      x: 2.2, y: y + 0.45, w: 6.5, h: 0.55,
      color: theme.textLight,
      fontSize: 12,
      fontFace: theme.fontBody,
      valign: "top",
      lineSpacingMultiple: 1.3,
    });
  }
}

// ============================================================
// Slide 10: T44 顧客の声
// ============================================================
async function addSlide10_Testimonials(pres) {
  const slide = pres.addSlide();
  slide.background = { fill: theme.bg };
  addHeaderBar(slide, "お客様の声");

  const quotes = [
    {
      text: "「ちょっと聞きたいんだけど...」がすぐ聞けるのが本当にありがたい。社内にAIに詳しい人がいないので助かっています",
      name: "製造業 経営者",
    },
    {
      text: "「これってAIでできる？」と思ったらすぐ聞ける。毎回コンサルに依頼していたら費用がいくらあっても足りません",
      name: "サービス業 代表",
    },
    {
      text: "田中さんに聞けば早いと思って、何かあるとすぐ連絡しています。情報の質が他とは全然違います",
      name: "建設業 役員",
    },
  ];

  const quoteIcon = await iconToBase64Png(FaQuoteLeft, `#${theme.accent1}`, 128);

  const colW = 2.6;
  const cardH = 3.2;
  const xs = distributeX(3, colW);
  const startY = centerY(cardH);

  for (let i = 0; i < quotes.length; i++) {
    const q = quotes[i];
    const x = xs[i];

    addCardShadow(slide, x, startY, colW, cardH);

    // 引用アイコン
    slide.addImage({ data: quoteIcon, x: x + 0.2, y: startY + 0.2, w: 0.35, h: 0.35 });

    // 引用文
    slide.addText(q.text, {
      x: x + 0.2, y: startY + 0.65, w: colW - 0.4, h: 1.8,
      color: theme.textDark,
      fontSize: 12,
      fontFace: theme.fontBody,
      italic: true,
      valign: "top",
      lineSpacingMultiple: 1.4,
    });

    // 区切り線
    slide.addShape("rect", {
      x: x + 0.3, y: startY + 2.55, w: colW - 0.6, h: 0.015,
      fill: { color: theme.secondary },
    });

    // 名前
    slide.addText(q.name, {
      x: x + 0.2, y: startY + 2.65, w: colW - 0.4, h: 0.4,
      color: theme.textLight,
      fontSize: 12,
      fontFace: theme.fontBody,
      bold: true,
      align: "right",
    });
  }
}

// ============================================================
// Slide 11: T21 アイコングリッド — ナレッジベース
// ============================================================
async function addSlide11_KnowledgeBase(pres) {
  const slide = pres.addSlide();
  slide.background = { fill: theme.bg };
  addHeaderBar(slide, "ナレッジベース — 常に最新化されるAI活用の教科書");

  const items = [
    { icon: FaSearch, title: "目的から逆引き", desc: "やりたいことから最適なAIツールを検索" },
    { icon: FaShareAlt, title: "社内共有が簡単", desc: "URLを渡すだけで社内の誰でもアクセス" },
    { icon: FaSyncAlt, title: "週次で更新", desc: "最新のAI情報を毎週反映・追加" },
    { icon: FaTags, title: "カテゴリ別整理", desc: "Claude、ChatGPT、動画AI等で分類" },
    { icon: FaBook, title: "導入手順つき", desc: "使い方だけでなく導入方法まで完備" },
    { icon: FaDatabase, title: "蓄積型で資産化", desc: "過去の情報も埋もれず体系的に蓄積" },
  ];

  const cols = 3;
  const rows = 2;
  const cellW = 2.6;
  const cellH = 1.4;
  const gapX = 0.3;
  const gapY = 0.3;
  const gridW = cols * cellW + (cols - 1) * gapX;
  const gridH = rows * cellH + (rows - 1) * gapY;
  const gridStartX = (SLIDE_W - gridW) / 2;
  const gridStartY = centerY(gridH);

  for (let i = 0; i < items.length; i++) {
    const item = items[i];
    const col = i % cols;
    const row = Math.floor(i / cols);
    const x = gridStartX + col * (cellW + gapX);
    const y = gridStartY + row * (cellH + gapY);

    addCardShadow(slide, x, y, cellW, cellH);

    // アイコン背景丸
    const circleSize = 0.55;
    const circleX = x + 0.2;
    const circleY_pos = y + 0.15;
    slide.addShape("ellipse", {
      x: circleX, y: circleY_pos, w: circleSize, h: circleSize,
      fill: { color: theme.accent1 },
    });
    const iconData = await iconToBase64Png(item.icon, "#FFFFFF", 128);
    const iconSize = 0.3;
    slide.addImage({
      data: iconData,
      x: circleX + (circleSize - iconSize) / 2,
      y: circleY_pos + (circleSize - iconSize) / 2,
      w: iconSize, h: iconSize,
    });

    // タイトル
    slide.addText(item.title, {
      x: x + 0.9, y: y + 0.15, w: cellW - 1.1, h: 0.35,
      color: theme.textDark,
      fontSize: 14,
      fontFace: theme.fontHeader,
      bold: true,
      valign: "middle",
    });

    // 説明
    slide.addText(item.desc, {
      x: x + 0.9, y: y + 0.5, w: cellW - 1.1, h: 0.7,
      color: theme.textLight,
      fontSize: 12,
      fontFace: theme.fontBody,
      valign: "top",
      lineSpacingMultiple: 1.3,
    });
  }
}

// ============================================================
// Slide 12: T29 プロセスフロー — 導入の流れ
// ============================================================
async function addSlide12_Process(pres) {
  const slide = pres.addSlide();
  slide.background = { fill: theme.bg };
  addHeaderBar(slide, "導入の流れ");

  const steps = [
    { icon: FaEnvelope, title: "お問い合わせ", desc: "フォームまたはメールで\nご連絡ください" },
    { icon: FaHandshake, title: "キックオフMTG", desc: "現状把握と\nロードマップ策定" },
    { icon: FaRocket, title: "運用開始", desc: "マニュアル配信・\nチャット開始" },
    { icon: FaChartLine, title: "定着・成長", desc: "自走化に向けて\n継続サポート" },
  ];

  const n = steps.length;
  const stepW = 1.7;
  const arrowW = 0.6;
  const totalW = n * stepW + (n - 1) * arrowW;
  const startX = (SLIDE_W - totalW) / 2;
  const contentH = 2.8;
  const startY = centerY(contentH);

  for (let i = 0; i < n; i++) {
    const s = steps[i];
    const x = startX + i * (stepW + arrowW);

    // ステップ番号バッジ
    slide.addShape("ellipse", {
      x: x + (stepW - 0.4) / 2, y: startY - 0.1, w: 0.4, h: 0.4,
      fill: { color: theme.accent1 },
    });
    slide.addText(`${i + 1}`, {
      x: x + (stepW - 0.4) / 2, y: startY - 0.1, w: 0.4, h: 0.4,
      color: "FFFFFF",
      fontSize: 14,
      fontFace: theme.fontHeader,
      bold: true,
      align: "center",
      valign: "middle",
    });

    // アイコン
    const iconData = await iconToBase64Png(s.icon, `#${theme.accent1}`, 128);
    slide.addImage({
      data: iconData,
      x: x + (stepW - 0.5) / 2, y: startY + 0.5, w: 0.5, h: 0.5,
    });

    // タイトル
    slide.addText(s.title, {
      x, y: startY + 1.15, w: stepW, h: 0.4,
      color: theme.textDark,
      fontSize: 14,
      fontFace: theme.fontHeader,
      bold: true,
      align: "center",
    });

    // 説明
    slide.addText(s.desc, {
      x, y: startY + 1.55, w: stepW, h: 0.8,
      color: theme.textLight,
      fontSize: 12,
      fontFace: theme.fontBody,
      align: "center",
      valign: "top",
      lineSpacingMultiple: 1.3,
    });

    // 矢印（最後以外）
    if (i < n - 1) {
      const arrowX = x + stepW + 0.1;
      const arrowY = startY + 0.6;
      slide.addText("→", {
        x: arrowX, y: arrowY, w: arrowW - 0.2, h: 0.4,
        color: theme.accent1,
        fontSize: 24,
        fontFace: theme.fontBody,
        align: "center",
        valign: "middle",
      });
    }
  }
}

// ============================================================
// Slide 13: T07 まとめ
// ============================================================
async function addSlide13_Summary(pres) {
  const slide = pres.addSlide();
  slide.background = { fill: theme.bg };

  // アイコン
  const iconData = await iconToBase64Png(FaTrophy, `#${theme.accent1}`, 256);
  slide.addImage({
    data: iconData,
    x: (SLIDE_W - 0.8) / 2, y: 1.2, w: 0.8, h: 0.8,
  });

  // メインメッセージ
  slide.addText("コーチ型 × 情報配信 × 即時対応", {
    x: 0.5, y: 2.2, w: 9, h: 0.7,
    color: theme.textDark,
    fontSize: 28,
    fontFace: theme.fontHeader,
    bold: true,
    align: "center",
    valign: "middle",
  });

  // サブメッセージ
  slide.addText("この3つを同時に満たすサービスは、日本市場に他にありません。", {
    x: 0.5, y: 3.0, w: 9, h: 0.5,
    color: theme.textLight,
    fontSize: 16,
    fontFace: theme.fontBody,
    align: "center",
  });

  // 下線アクセント（ゴールド）
  slide.addShape("rect", {
    x: 3.5, y: 3.7, w: 3, h: 0.04,
    fill: { color: theme.accent2 },
  });

  // 補足
  slide.addText("月額5万円から、あなたのそばにAIのプロを。", {
    x: 0.5, y: 3.9, w: 9, h: 0.5,
    color: theme.accent1,
    fontSize: 18,
    fontFace: theme.fontBody,
    bold: true,
    align: "center",
  });
}

// ============================================================
// Slide 14: T08 CTA
// ============================================================
async function addSlide14_CTA(pres) {
  const slide = pres.addSlide();
  slide.background = { fill: theme.primary };

  // CTA メッセージ
  slide.addText("まずは無料相談から", {
    x: 0.5, y: 1.2, w: 9, h: 0.8,
    color: "FFFFFF",
    fontSize: 32,
    fontFace: theme.fontHeader,
    bold: true,
    align: "center",
    valign: "middle",
  });

  slide.addText("AIの活用について、お気軽にご相談ください。", {
    x: 0.5, y: 2.1, w: 9, h: 0.5,
    color: "CCCCCC",
    fontSize: 16,
    fontFace: theme.fontBody,
    align: "center",
  });

  // 区切り線（ゴールド）
  slide.addShape("rect", {
    x: 3, y: 2.9, w: 4, h: 0.02,
    fill: { color: theme.accent2 },
  });

  // 連絡先情報
  const contacts = [
    { icon: FaEnvelope, text: "info@novalis.co.jp" },
    { icon: FaGlobe, text: "novalis.co.jp" },
    { icon: FaMapMarkerAlt, text: "東京都目黒区鷹番2-20-20" },
  ];

  const contactY = 3.3;
  const contactW = 2.8;
  const xs = distributeX(3, contactW);

  for (let i = 0; i < contacts.length; i++) {
    const c = contacts[i];
    const iconData = await iconToBase64Png(c.icon, `#${theme.accent1}`, 128);
    slide.addImage({
      data: iconData,
      x: xs[i] + (contactW - 0.3) / 2, y: contactY, w: 0.3, h: 0.3,
    });
    slide.addText(c.text, {
      x: xs[i], y: contactY + 0.4, w: contactW, h: 0.3,
      color: "BBBBBB",
      fontSize: 12,
      fontFace: theme.fontBody,
      align: "center",
    });
  }

  // 会社名
  slide.addText("株式会社ノヴァリス", {
    x: 0.5, y: 4.5, w: 9, h: 0.4,
    color: "999999",
    fontSize: 12,
    fontFace: theme.fontBody,
    align: "center",
  });
}

// ============================================================
// メイン実行
// ============================================================
async function main() {
  console.log("スライド生成を開始します...");

  const pres = new pptxgen();
  pres.layout = "LAYOUT_16x9";
  pres.author = "株式会社ノヴァリス";
  pres.title = "AI ProSide サービス紹介";
  pres.subject = "AI顧問サービス提案書";

  // 順番に生成（async関数があるため）
  console.log("  1/14 表紙");
  addSlide01_Cover(pres);

  console.log("  2/14 共感チェックリスト");
  await addSlide02_Empathy(pres);

  console.log("  3/14 数字コールアウト");
  addSlide03_Numbers(pres);

  console.log("  4/14 比較表");
  addSlide04_ComparisonTable(pres);

  console.log("  5/14 サービスコンセプト");
  addSlide05_Concept(pres);

  console.log("  6/14 3つの差別化ポイント");
  await addSlide06_ThreeFeatures(pres);

  console.log("  7/14 競合比較表");
  addSlide07_CompetitorComparison(pres);

  console.log("  8/14 料金表");
  await addSlide08_Pricing(pres);

  console.log("  9/14 コーチングオプション");
  await addSlide09_Coaching(pres);

  console.log("  10/14 お客様の声");
  await addSlide10_Testimonials(pres);

  console.log("  11/14 ナレッジベース");
  await addSlide11_KnowledgeBase(pres);

  console.log("  12/14 導入の流れ");
  await addSlide12_Process(pres);

  console.log("  13/14 まとめ");
  await addSlide13_Summary(pres);

  console.log("  14/14 CTA");
  await addSlide14_CTA(pres);

  const outputPath = path.join(__dirname, "presentation.pptx");
  await pres.writeFile({ fileName: outputPath });
  console.log(`\n生成完了: ${outputPath}`);
}

main().catch((err) => {
  console.error("エラー:", err);
  process.exit(1);
});
