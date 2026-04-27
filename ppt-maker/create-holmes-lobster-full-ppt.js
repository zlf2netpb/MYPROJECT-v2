const pptxgen = require("pptxgenjs");

let pres = new pptxgen();
pres.layout = "LAYOUT_16x9";
pres.title = "Holmes雲龍蝦 - 全線產品智能代理人";
pres.author = "Holmes AI";

// ============================================================
// Color Palette - Tech Blue Theme
// ============================================================
const COLORS = {
  deepBlue: "0A1628",      // 深藍背景
  primaryBlue: "0D47A1",    // 主色藍
  lightBlue: "42A5F5",      // 淺藍
  accentBlue: "64B5F6",     // 強調藍
  iceBlue: "E3F2FD",        // 冰藍色
  white: "FFFFFF",
  lightGray: "F5F7FA",
  textDark: "1E3A5F",
  textMuted: "64748B",
  coral: "FF6B35",          // 強調橙
  gold: "FFB800",
  green: "10B981",
  red: "EF4444",
};

// ============================================================
// Helper: Create shadow config (fresh object each time)
// ============================================================
const makeShadow = () => ({
  type: "outer", color: "000000", blur: 8, offset: 3, angle: 135, opacity: 0.12
});

// ============================================================
// SLIDE 1: 封面
// ============================================================
let slide1 = pres.addSlide();
slide1.background = { color: COLORS.deepBlue };

// 頂部裝飾線
slide1.addShape(pres.shapes.RECTANGLE, {
  x: 0, y: 0, w: 10, h: 0.08,
  fill: { color: COLORS.lightBlue }
});

// 底部漸變區塊
slide1.addShape(pres.shapes.RECTANGLE, {
  x: 0, y: 4.5, w: 10, h: 1.125,
  fill: { color: COLORS.primaryBlue, transparency: 60 }
});

// 左側裝飾圓
slide1.addShape(pres.shapes.OVAL, {
  x: -1.5, y: 1, w: 4, h: 4,
  fill: { color: COLORS.lightBlue, transparency: 85 }
});

// 右側裝飾圓
slide1.addShape(pres.shapes.OVAL, {
  x: 7.5, y: 2.5, w: 4, h: 4,
  fill: { color: COLORS.accentBlue, transparency: 90 }
});

// 主標題
slide1.addText("Holmes 雲龍蝦", {
  x: 0.5, y: 1.5, w: 9, h: 1.2,
  fontSize: 56, fontFace: "Arial Black", color: COLORS.white,
  bold: true, align: "center"
});

// 副標題
slide1.addText("全線產品智能代理人", {
  x: 0.5, y: 2.7, w: 9, h: 0.6,
  fontSize: 28, fontFace: "Arial", color: COLORS.lightBlue,
  align: "center", charSpacing: 6
});

// 分隔線
slide1.addShape(pres.shapes.RECTANGLE, {
  x: 3.5, y: 3.5, w: 3, h: 0.04,
  fill: { color: COLORS.gold }
});

// 口號
slide1.addText("「一只龍蝦，掌控全廠」", {
  x: 0.5, y: 3.7, w: 9, h: 0.5,
  fontSize: 18, fontFace: "Arial", color: COLORS.white,
  align: "center", italic: true
});

// 底部資訊
slide1.addText("AI大數據部門  |  智能製造規劃", {
  x: 0.5, y: 5.1, w: 9, h: 0.3,
  fontSize: 12, fontFace: "Arial", color: COLORS.accentBlue,
  align: "center"
});

// ============================================================
// SLIDE 2: 品牌宣言 - 什麼是雲龍蝦？
// ============================================================
let slide2 = pres.addSlide();
slide2.background = { color: COLORS.white };

// 頂部標題列
slide2.addShape(pres.shapes.RECTANGLE, {
  x: 0, y: 0, w: 10, h: 0.9,
  fill: { color: COLORS.deepBlue }
});

slide2.addText("什麼是 Holmes 雲龍蝦？", {
  x: 0.5, y: 0.2, w: 9, h: 0.6,
  fontSize: 28, fontFace: "Arial Black", color: COLORS.white, margin: 0
});

// 核心定義卡片
slide2.addShape(pres.shapes.RECTANGLE, {
  x: 0.5, y: 1.2, w: 9, h: 1.4,
  fill: { color: COLORS.iceBlue },
  shadow: makeShadow()
});

slide2.addShape(pres.shapes.RECTANGLE, {
  x: 0.5, y: 1.2, w: 0.08, h: 1.4,
  fill: { color: COLORS.primaryBlue }
});

slide2.addText("Holmes 雲龍蝦是 Holmes 全系列產品背後的統一智能代理。\n它不只是一個工具，而是懂得思考、主動出擊的數位代理人。", {
  x: 0.8, y: 1.35, w: 8.5, h: 1.1,
  fontSize: 18, fontFace: "Arial", color: COLORS.textDark,
  valign: "middle"
});

// 四大使命標題
slide2.addText("雲龍蝦的四大使命", {
  x: 0.5, y: 2.8, w: 9, h: 0.5,
  fontSize: 20, fontFace: "Arial", color: COLORS.primaryBlue, bold: true
});

// 四個使命卡片
const missions = [
  { icon: "🧠", title: "深度理解", desc: "理解 Holmes 全產品線\n的資料模型與邏輯" },
  { icon: "🔗", title: "串連關係", desc: "建立產品間的\n因果推理鏈" },
  { icon: "⚡", title: "主動出擊", desc: "預測問題、主動建議\n而非被動回應" },
  { icon: "🎯", title: "全權代理", desc: "單一入口調度\n所有 Holmes 產品" }
];

missions.forEach((m, i) => {
  const x = 0.5 + i * 2.35;

  slide2.addShape(pres.shapes.RECTANGLE, {
    x: x, y: 3.4, w: 2.2, h: 1.9,
    fill: { color: COLORS.white },
    line: { color: COLORS.accentBlue, width: 1 },
    shadow: makeShadow()
  });

  slide2.addText(m.icon, {
    x: x, y: 3.5, w: 2.2, h: 0.5,
    fontSize: 28, align: "center"
  });

  slide2.addText(m.title, {
    x: x, y: 4.0, w: 2.2, h: 0.4,
    fontSize: 16, fontFace: "Arial", color: COLORS.primaryBlue,
    bold: true, align: "center", margin: 0
  });

  slide2.addText(m.desc, {
    x: x + 0.1, y: 4.4, w: 2.0, h: 0.8,
    fontSize: 11, fontFace: "Arial", color: COLORS.textMuted,
    align: "center"
  });
});

// ============================================================
// SLIDE 3: Holmes 家族全景圖
// ============================================================
let slide3 = pres.addSlide();
slide3.background = { color: COLORS.lightGray };

// 頂部標題列
slide3.addShape(pres.shapes.RECTANGLE, {
  x: 0, y: 0, w: 10, h: 0.9,
  fill: { color: COLORS.deepBlue }
});

slide3.addText("Holmes 家族全景圖", {
  x: 0.5, y: 0.2, w: 9, h: 0.6,
  fontSize: 28, fontFace: "Arial Black", color: COLORS.white, margin: 0
});

// 中心：雲龍蝦
slide3.addShape(pres.shapes.OVAL, {
  x: 4.0, y: 2.4, w: 2.0, h: 2.0,
  fill: { color: COLORS.primaryBlue },
  shadow: makeShadow()
});

slide3.addText("🦞\n雲龍蝦\n代理人", {
  x: 4.0, y: 2.7, w: 2.0, h: 1.5,
  fontSize: 14, fontFace: "Arial", color: COLORS.white,
  bold: true, align: "center"
});

// 左上：Holmes(P)
slide3.addShape(pres.shapes.RECTANGLE, {
  x: 0.5, y: 1.2, w: 2.8, h: 1.6,
  fill: { color: COLORS.white },
  shadow: makeShadow()
});
slide3.addShape(pres.shapes.RECTANGLE, {
  x: 0.5, y: 1.2, w: 2.8, h: 0.06,
  fill: { color: COLORS.coral }
});
slide3.addText("Holmes(P) 產能優化", {
  x: 0.5, y: 1.35, w: 2.8, h: 0.4,
  fontSize: 13, fontFace: "Arial", color: COLORS.textDark, bold: true, align: "center", margin: 0
});
slide3.addText("OEE追蹤 | 瓶頸分析\n換線分析 | 資源優化", {
  x: 0.6, y: 1.8, w: 2.6, h: 0.8,
  fontSize: 10, fontFace: "Arial", color: COLORS.textMuted, align: "center"
});

// 右上：Holmes(Q)
slide3.addShape(pres.shapes.RECTANGLE, {
  x: 6.7, y: 1.2, w: 2.8, h: 1.6,
  fill: { color: COLORS.white },
  shadow: makeShadow()
});
slide3.addShape(pres.shapes.RECTANGLE, {
  x: 6.7, y: 1.2, w: 2.8, h: 0.06,
  fill: { color: COLORS.green }
});
slide3.addText("Holmes(Q) 品質管理", {
  x: 6.7, y: 1.35, w: 2.8, h: 0.4,
  fontSize: 13, fontFace: "Arial", color: COLORS.textDark, bold: true, align: "center", margin: 0
});
slide3.addText("CTQ分析 | CP/CPK\n不良品歸類 | SoH分析", {
  x: 6.8, y: 1.8, w: 2.6, h: 0.8,
  fontSize: 10, fontFace: "Arial", color: COLORS.textMuted, align: "center"
});

// 左下：AI會議室
slide3.addShape(pres.shapes.RECTANGLE, {
  x: 0.5, y: 3.8, w: 2.8, h: 1.6,
  fill: { color: COLORS.white },
  shadow: makeShadow()
});
slide3.addShape(pres.shapes.RECTANGLE, {
  x: 0.5, y: 3.8, w: 2.8, h: 0.06,
  fill: { color: COLORS.gold }
});
slide3.addText("AI 會議室", {
  x: 0.5, y: 3.95, w: 2.8, h: 0.4,
  fontSize: 13, fontFace: "Arial", color: COLORS.textDark, bold: true, align: "center", margin: 0
});
slide3.addText("戰情室 | 日常檢討\n專家問診 | 報告生成", {
  x: 0.6, y: 4.4, w: 2.6, h: 0.8,
  fontSize: 10, fontFace: "Arial", color: COLORS.textMuted, align: "center"
});

// 右下：周邊產品
slide3.addShape(pres.shapes.RECTANGLE, {
  x: 6.7, y: 3.8, w: 2.8, h: 1.6,
  fill: { color: COLORS.white },
  shadow: makeShadow()
});
slide3.addShape(pres.shapes.RECTANGLE, {
  x: 6.7, y: 3.8, w: 2.8, h: 0.06,
  fill: { color: COLORS.lightBlue }
});
slide3.addText("周邊整合", {
  x: 6.7, y: 3.95, w: 2.8, h: 0.4,
  fontSize: 13, fontFace: "Arial", color: COLORS.textDark, bold: true, align: "center", margin: 0
});
slide3.addText("LINE Bot | Email\nAPI中台 | 邊端龍蝦", {
  x: 6.8, y: 4.4, w: 2.6, h: 0.8,
  fontSize: 10, fontFace: "Arial", color: COLORS.textMuted, align: "center"
});

// 連接線 - 從中心到四個角落
// 上左
slide3.addShape(pres.shapes.LINE, { x: 3.5, y: 2.0, w: 1.5, h: 0.8, line: { color: COLORS.accentBlue, width: 2, dashType: "dash" } });
// 上右
slide3.addShape(pres.shapes.LINE, { x: 5.0, y: 2.0, w: 2.2, h: 0.8, line: { color: COLORS.accentBlue, width: 2, dashType: "dash" } });
// 下左
slide3.addShape(pres.shapes.LINE, { x: 3.5, y: 4.4, w: 1.5, h: -0.3, line: { color: COLORS.accentBlue, width: 2, dashType: "dash" } });
// 下右
slide3.addShape(pres.shapes.LINE, { x: 5.0, y: 4.4, w: 2.2, h: -0.3, line: { color: COLORS.accentBlue, width: 2, dashType: "dash" } });

// ============================================================
// SLIDE 4: 雲龍蝦四大核心能力
// ============================================================
let slide4 = pres.addSlide();
slide4.background = { color: COLORS.white };

// 頂部標題列
slide4.addShape(pres.shapes.RECTANGLE, {
  x: 0, y: 0, w: 10, h: 0.9,
  fill: { color: COLORS.deepBlue }
});

slide4.addText("雲龍蝦四大核心能力", {
  x: 0.5, y: 0.2, w: 9, h: 0.6,
  fontSize: 28, fontFace: "Arial Black", color: COLORS.white, margin: 0
});

const abilities = [
  {
    title: "理解力",
    subtitle: "Deep Understanding",
    icon: "🧠",
    color: COLORS.coral,
    points: [
      "理解 Holmes P/Q/AI會議室的資料模型",
      "正確解讀 OEE、良率、CPK 等指標意義",
      "掌握各產品間的數據關聯性",
      "區分正常波动與異常趨勢"
    ]
  },
  {
    title: "推理力",
    subtitle: "Chain Reasoning",
    icon: "🔗",
    color: COLORS.primaryBlue,
    points: [
      "建立跨產品的因果推理鏈",
      "OEE下降 → 查Holmes(Q) → 發現良率問題",
      "識別隱性關聯與根因分析",
      "提供多路徑解決方案建議"
    ]
  },
  {
    title: "記憶力",
    subtitle: "Persistent Memory",
    icon: "💾",
    color: COLORS.gold,
    points: [
      "記住工廠歷史事件與處理記錄",
      "積累問題專家經驗庫",
      "追蹤建議採納率與效果",
      "學習工廠獨特運行模式"
    ]
  },
  {
    title: "行動力",
    subtitle: "Proactive Action",
    icon: "⚡",
    color: COLORS.green,
    points: [
      "主動生成每日工廠健康報告",
      "異常時自動召集戰情室",
      "主動建議訂單分流方案",
      "一鍵觸發跨系統任務串接"
    ]
  }
];

abilities.forEach((ab, i) => {
  const x = 0.4 + (i % 2) * 4.8;
  const y = 1.1 + Math.floor(i / 2) * 2.2;

  // 卡片背景
  slide4.addShape(pres.shapes.RECTANGLE, {
    x: x, y: y, w: 4.6, h: 2.0,
    fill: { color: COLORS.lightGray },
    shadow: makeShadow()
  });

  // 左側顏色條
  slide4.addShape(pres.shapes.RECTANGLE, {
    x: x, y: y, w: 0.08, h: 2.0,
    fill: { color: ab.color }
  });

  // Icon
  slide4.addText(ab.icon, {
    x: x + 0.2, y: y + 0.15, w: 0.6, h: 0.6,
    fontSize: 28, align: "center"
  });

  // 標題
  slide4.addText(ab.title, {
    x: x + 0.85, y: y + 0.15, w: 2.0, h: 0.4,
    fontSize: 18, fontFace: "Arial", color: ab.color, bold: true, margin: 0
  });

  slide4.addText(ab.subtitle, {
    x: x + 0.85, y: y + 0.5, w: 2.0, h: 0.3,
    fontSize: 10, fontFace: "Arial", color: COLORS.textMuted, margin: 0
  });

  // 內容點
  slide4.addText(
    ab.points.map((p, idx) => ({
      text: "• " + p,
      options: { breakLine: idx < ab.points.length - 1 }
    })),
    {
      x: x + 0.25, y: y + 0.85, w: 4.2, h: 1.1,
      fontSize: 10, fontFace: "Arial", color: COLORS.textDark,
      valign: "top"
    }
  );
});

// ============================================================
// SLIDE 5: 理解力詳解
// ============================================================
let slide5 = pres.addSlide();
slide5.background = { color: COLORS.white };

// 頂部標題列
slide5.addShape(pres.shapes.RECTANGLE, {
  x: 0, y: 0, w: 10, h: 0.9,
  fill: { color: COLORS.deepBlue }
});

slide5.addText("理解力 │ 深度理解 Holmes 資料模型", {
  x: 0.5, y: 0.2, w: 9, h: 0.6,
  fontSize: 24, fontFace: "Arial Black", color: COLORS.white, margin: 0
});

// 左側：理解的層次架構圖
slide5.addText("理解的三層次架構", {
  x: 0.5, y: 1.1, w: 4.5, h: 0.4,
  fontSize: 16, fontFace: "Arial", color: COLORS.primaryBlue, bold: true
});

const layers = [
  { level: "L1", name: "語意理解", desc: "理解「OEE 85%」代表什麼意義", color: COLORS.accentBlue },
  { level: "L2", name: "關聯理解", desc: "知道 OEE 與 Holmes(Q) 良率的關聯", color: COLORS.primaryBlue },
  { level: "L3", name: "情境理解", desc: "理解特定工廠的歷史運行模式", color: COLORS.deepBlue }
];

layers.forEach((layer, i) => {
  const y = 1.6 + i * 1.2;

  slide5.addShape(pres.shapes.RECTANGLE, {
    x: 0.5, y: y, w: 4.5, h: 1.0,
    fill: { color: COLORS.iceBlue },
    shadow: makeShadow()
  });

  slide5.addShape(pres.shapes.OVAL, {
    x: 0.7, y: y + 0.2, w: 0.6, h: 0.6,
    fill: { color: layer.color }
  });

  slide5.addText(layer.level, {
    x: 0.7, y: y + 0.28, w: 0.6, h: 0.45,
    fontSize: 12, fontFace: "Arial", color: COLORS.white, bold: true, align: "center"
  });

  slide5.addText(layer.name, {
    x: 1.5, y: y + 0.15, w: 3.3, h: 0.4,
    fontSize: 14, fontFace: "Arial", color: COLORS.textDark, bold: true, margin: 0
  });

  slide5.addText(layer.desc, {
    x: 1.5, y: y + 0.55, w: 3.3, h: 0.35,
    fontSize: 11, fontFace: "Arial", color: COLORS.textMuted, margin: 0
  });
});

// 右側：具體理解範例
slide5.addText("理解力實際應用範例", {
  x: 5.2, y: 1.1, w: 4.5, h: 0.4,
  fontSize: 16, fontFace: "Arial", color: COLORS.primaryBlue, bold: true
});

slide5.addShape(pres.shapes.RECTANGLE, {
  x: 5.2, y: 1.6, w: 4.5, h: 3.7,
  fill: { color: COLORS.lightGray },
  shadow: makeShadow()
});

const examples = [
  { q: "OEE 85% 的意義？", a: "→ 低於目標 90%，需分析時間軸與換線損失" },
  { q: "CPK 1.2 代表？", a: "→ 製程能力尚可，但接近管制下限" },
  { q: "SoH 75% 嚴重嗎？", a: "→ 需結合不良率，若 >2% 建議更換供應商" },
  { q: "為何凌晨良率低？", a: "→ 可能是值班人力不足或設備疲勞" }
];

examples.forEach((ex, i) => {
  const y = 1.75 + i * 0.9;

  slide5.addText(ex.q, {
    x: 5.4, y: y, w: 4.1, h: 0.35,
    fontSize: 12, fontFace: "Arial", color: COLORS.coral, bold: true, margin: 0
  });

  slide5.addText(ex.a, {
    x: 5.4, y: y + 0.35, w: 4.1, h: 0.45,
    fontSize: 11, fontFace: "Arial", color: COLORS.textDark, margin: 0
  });
});

// ============================================================
// SLIDE 6: 推理力詳解 - 跨產品因果鏈
// ============================================================
let slide6 = pres.addSlide();
slide6.background = { color: COLORS.white };

// 頂部標題列
slide6.addShape(pres.shapes.RECTANGLE, {
  x: 0, y: 0, w: 10, h: 0.9,
  fill: { color: COLORS.deepBlue }
});

slide6.addText("推理力 │ 跨產品因果推理鏈", {
  x: 0.5, y: 0.2, w: 9, h: 0.6,
  fontSize: 24, fontFace: "Arial Black", color: COLORS.white, margin: 0
});

// 推理鏈流程圖
slide6.addText("情境：工廠B良率突然下降 2%，持續3天", {
  x: 0.5, y: 1.1, w: 9, h: 0.4,
  fontSize: 14, fontFace: "Arial", color: COLORS.textDark, italic: true
});

// 推理步驟
const reasoning = [
  { step: "1", product: "Holmes(Q)", action: "查詢良率變異記錄", result: "確認下降 2%，主要集中在凌晨班", color: COLORS.green },
  { step: "2", product: "Holmes(P)", action: "調用換線分析", result: "發現凌晨換線頻率異常增加", color: COLORS.coral },
  { step: "3", product: "邊端龍蝦", action: "調取設備日誌", result: "加工中心軸承振動在凌晨偏高", color: COLORS.primaryBlue },
  { step: "4", product: "AI會議室", action: "召集戰情室", result: "生成診斷報告，建議更換軸承", color: COLORS.gold }
];

reasoning.forEach((r, i) => {
  const y = 1.6 + i * 0.95;

  // 步驟圓圈
  slide6.addShape(pres.shapes.OVAL, {
    x: 0.6, y: y + 0.15, w: 0.5, h: 0.5,
    fill: { color: r.color }
  });

  slide6.addText(r.step, {
    x: 0.6, y: y + 0.22, w: 0.5, h: 0.4,
    fontSize: 14, fontFace: "Arial", color: COLORS.white, bold: true, align: "center"
  });

  // 產品標籤
  slide6.addShape(pres.shapes.RECTANGLE, {
    x: 1.3, y: y + 0.1, w: 1.5, h: 0.55,
    fill: { color: r.color, transparency: 20 }
  });

  slide6.addText(r.product, {
    x: 1.3, y: y + 0.18, w: 1.5, h: 0.4,
    fontSize: 11, fontFace: "Arial", color: r.color, bold: true, align: "center", margin: 0
  });

  // 動作與結果
  slide6.addText(r.action, {
    x: 3.0, y: y + 0.05, w: 3.5, h: 0.4,
    fontSize: 12, fontFace: "Arial", color: COLORS.textDark, bold: true, margin: 0
  });

  slide6.addText(r.result, {
    x: 3.0, y: y + 0.45, w: 6.5, h: 0.4,
    fontSize: 11, fontFace: "Arial", color: COLORS.textMuted, margin: 0
  });

  // 連接線
  if (i < reasoning.length - 1) {
    slide6.addShape(pres.shapes.LINE, {
      x: 0.85, y: y + 0.7, w: 0, h: 0.25,
      line: { color: COLORS.accentBlue, width: 2 }
    });
  }
});

// 右側：推理引擎示意圖
slide6.addShape(pres.shapes.RECTANGLE, {
  x: 6.8, y: 1.6, w: 2.9, h: 3.6,
  fill: { color: COLORS.iceBlue },
  shadow: makeShadow()
});

slide6.addText("推理引擎架構", {
  x: 6.8, y: 1.7, w: 2.9, h: 0.4,
  fontSize: 12, fontFace: "Arial", color: COLORS.primaryBlue, bold: true, align: "center"
});

slide6.addText([
  { text: "📥 事件輸入", options: { breakLine: true, color: COLORS.coral } },
  { text: "     ↓", options: { breakLine: true } },
  { text: "🔍 規則匹配", options: { breakLine: true, color: COLORS.primaryBlue } },
  { text: "     ↓", options: { breakLine: true } },
  { text: "📊 資料查詢", options: { breakLine: true, color: COLORS.gold } },
  { text: "     ↓", options: { breakLine: true } },
  { text: "🤔 原因推理", options: { breakLine: true, color: COLORS.green } },
  { text: "     ↓", options: { breakLine: true } },
  { text: "💡 建議輸出", options: { color: COLORS.coral } }
], {
  x: 6.9, y: 2.15, w: 2.7, h: 2.8,
  fontSize: 11, fontFace: "Arial", color: COLORS.textDark,
  align: "center"
});

// ============================================================
// SLIDE 7: 記憶力詳解
// ============================================================
let slide7 = pres.addSlide();
slide7.background = { color: COLORS.white };

// 頂部標題列
slide7.addShape(pres.shapes.RECTANGLE, {
  x: 0, y: 0, w: 10, h: 0.9,
  fill: { color: COLORS.deepBlue }
});

slide7.addText("記憶力 │ 工廠歷史事件庫", {
  x: 0.5, y: 0.2, w: 9, h: 0.6,
  fontSize: 24, fontFace: "Arial Black", color: COLORS.white, margin: 0
});

// 左側：記憶類型
slide7.addText("記憶的四大類型", {
  x: 0.5, y: 1.1, w: 4.5, h: 0.4,
  fontSize: 16, fontFace: "Arial", color: COLORS.primaryBlue, bold: true
});

const memTypes = [
  { icon: "📋", name: "事件記錄", desc: "每次異常的時間、原因、處理方式" },
  { icon: "✅", name: "處方經驗", desc: "過去有效的改善方案與效果追蹤" },
  { icon: "👤", name: "工廠特徵", desc: "各工廠的運行模式、習慣、偏好" },
  { icon: "📈", name: "趨勢分析", desc: "長期數據累積與季節性模式識別" }
];

memTypes.forEach((m, i) => {
  const y = 1.6 + i * 0.95;

  slide7.addShape(pres.shapes.RECTANGLE, {
    x: 0.5, y: y, w: 4.5, h: 0.8,
    fill: { color: COLORS.lightGray },
    shadow: makeShadow()
  });

  slide7.addText(m.icon, {
    x: 0.6, y: y + 0.15, w: 0.5, h: 0.5,
    fontSize: 22, align: "center"
  });

  slide7.addText(m.name, {
    x: 1.2, y: y + 0.1, w: 3.6, h: 0.35,
    fontSize: 13, fontFace: "Arial", color: COLORS.textDark, bold: true, margin: 0
  });

  slide7.addText(m.desc, {
    x: 1.2, y: y + 0.45, w: 3.6, h: 0.3,
    fontSize: 10, fontFace: "Arial", color: COLORS.textMuted, margin: 0
  });
});

// 右側：記憶應用範例
slide7.addText("記憶力實際應用", {
  x: 5.2, y: 1.1, w: 4.5, h: 0.4,
  fontSize: 16, fontFace: "Arial", color: COLORS.primaryBlue, bold: true
});

slide7.addShape(pres.shapes.RECTANGLE, {
  x: 5.2, y: 1.6, w: 4.5, h: 3.7,
  fill: { color: COLORS.iceBlue },
  shadow: makeShadow()
});

// 對話框風格
slide7.addText("👤 管理者：工廠A最近良率有點低", {
  x: 5.4, y: 1.75, w: 4.1, h: 0.4,
  fontSize: 11, fontFace: "Arial", color: COLORS.textDark
});

slide7.addText("🦞 龍蝦：根據記錄，工廠A在去年Q3\n     也曾因同一供應商材料出現\n     類似問題。更換供應商後\n     良率恢復穩定。是否需要\n     我調取該供應商的最新數據？", {
  x: 5.4, y: 2.25, w: 4.1, h: 1.5,
  fontSize: 11, fontFace: "Arial", color: COLORS.primaryBlue
});

slide7.addText("👤 管理者：好，幫我查一下", {
  x: 5.4, y: 3.85, w: 4.1, h: 0.3,
  fontSize: 11, fontFace: "Arial", color: COLORS.textDark
});

slide7.addText("🦞 龍蝤：已調取。該供應商近30天\n     材料不良率上升 0.8%，\n     建議列為重點監控對象。", {
  x: 5.4, y: 4.2, w: 4.1, h: 1.0,
  fontSize: 11, fontFace: "Arial", color: COLORS.green
});

// ============================================================
// SLIDE 8: 行動力詳解
// ============================================================
let slide8 = pres.addSlide();
slide8.background = { color: COLORS.white };

// 頂部標題列
slide8.addShape(pres.shapes.RECTANGLE, {
  x: 0, y: 0, w: 10, h: 0.9,
  fill: { color: COLORS.deepBlue }
});

slide8.addText("行動力 │ 主動出擊的智能代理", {
  x: 0.5, y: 0.2, w: 9, h: 0.6,
  fontSize: 24, fontFace: "Arial Black", color: COLORS.white, margin: 0
});

// 行動類型
const actionTypes = [
  {
    title: "每日健康報告",
    time: "08:00 自動執行",
    icon: "📊",
    color: COLORS.coral,
    detail: "調用 Holmes(P) + (Q) → 跨廠區比對 → 識別異常工廠 → LINE/Email 推播"
  },
  {
    title: "異常預警處理",
    time: "T+0 實時觸發",
    icon: "🚨",
    color: COLORS.red,
    detail: "邊端龍蝦偵測 → 雲端龍蝦分析 → 查跨廠產能 → 生成應變方案"
  },
  {
    title: "戰情室召集",
    time: "按需自動觸發",
    icon: "🏢",
    color: COLORS.gold,
    detail: "識別需要開會 → 調閱相關數據 → 生成議程 → 通知與會人員"
  },
  {
    title: "訂單分流建議",
    time: "預測性觸發",
    icon: "📦",
    color: COLORS.green,
    detail: "預測設備故障 → 查閒置產能 → 計算分流方案 → 建議管理層核准"
  }
];

actionTypes.forEach((a, i) => {
  const x = 0.4 + (i % 2) * 4.8;
  const y = 1.1 + Math.floor(i / 2) * 2.2;

  slide8.addShape(pres.shapes.RECTANGLE, {
    x: x, y: y, w: 4.6, h: 2.0,
    fill: { color: COLORS.lightGray },
    shadow: makeShadow()
  });

  // 頂部顏色條
  slide8.addShape(pres.shapes.RECTANGLE, {
    x: x, y: y, w: 4.6, h: 0.06,
    fill: { color: a.color }
  });

  slide8.addText(a.icon + " " + a.title, {
    x: x + 0.2, y: y + 0.15, w: 4.2, h: 0.4,
    fontSize: 16, fontFace: "Arial", color: a.color, bold: true, margin: 0
  });

  slide8.addText(a.time, {
    x: x + 0.2, y: y + 0.55, w: 4.2, h: 0.3,
    fontSize: 11, fontFace: "Arial", color: COLORS.textMuted, italic: true, margin: 0
  });

  slide8.addText(a.detail, {
    x: x + 0.2, y: y + 0.95, w: 4.2, h: 0.9,
    fontSize: 11, fontFace: "Arial", color: COLORS.textDark, margin: 0
  });
});

// ============================================================
// SLIDE 9: 情境一 - 每日工廠健康報告
// ============================================================
let slide9 = pres.addSlide();
slide9.background = { color: COLORS.white };

// 頂部標題列
slide9.addShape(pres.shapes.RECTANGLE, {
  x: 0, y: 0, w: 10, h: 0.9,
  fill: { color: COLORS.deepBlue }
});

slide9.addText("情境一 │ 每日工廠健康報告", {
  x: 0.5, y: 0.2, w: 9, h: 0.6,
  fontSize: 24, fontFace: "Arial Black", color: COLORS.white, margin: 0
});

// 左側：流程
slide9.addText("龍蝦主動行為流程", {
  x: 0.5, y: 1.05, w: 4.5, h: 0.4,
  fontSize: 14, fontFace: "Arial", color: COLORS.primaryBlue, bold: true
});

const dailyFlow = [
  "調用 Holmes(P) 取得昨日各線體 OEE",
  "調用 Holmes(Q) 取得良率數據",
  "跨廠區横比，識別異常工廠",
  "檢查是否有設備異常預警",
  "查詢 AI會議室 是否有待追蹤問題",
  "整合生成圖文報告"
];

dailyFlow.forEach((step, i) => {
  const y = 1.5 + i * 0.6;

  slide9.addShape(pres.shapes.OVAL, {
    x: 0.55, y: y + 0.05, w: 0.35, h: 0.35,
    fill: { color: COLORS.primaryBlue }
  });

  slide9.addText(String(i + 1), {
    x: 0.55, y: y + 0.08, w: 0.35, h: 0.3,
    fontSize: 11, fontFace: "Arial", color: COLORS.white, bold: true, align: "center"
  });

  slide9.addText(step, {
    x: 1.05, y: y, w: 4.0, h: 0.5,
    fontSize: 11, fontFace: "Arial", color: COLORS.textDark, margin: 0
  });
});

// 右側：報告示意圖
slide9.addShape(pres.shapes.RECTANGLE, {
  x: 5.2, y: 1.05, w: 4.5, h: 4.3,
  fill: { color: COLORS.lightGray },
  shadow: makeShadow()
});

slide9.addText("📊 報告預覽", {
  x: 5.2, y: 1.15, w: 4.5, h: 0.4,
  fontSize: 14, fontFace: "Arial", color: COLORS.primaryBlue, bold: true, align: "center"
});

// 報告內容卡片
slide9.addShape(pres.shapes.RECTANGLE, {
  x: 5.4, y: 1.6, w: 4.1, h: 3.55,
  fill: { color: COLORS.white }
});

// 三個工廠
const factories = [
  { name: "工廠A", oee: "98.2%", yield: "99.1%", status: "正常" },
  { name: "工廠B", oee: "85.6%", yield: "97.2%", status: "⚠️ 異常" },
  { name: "工廠C", oee: "92.1%", yield: "98.5%", status: "正常" }
];

factories.forEach((f, i) => {
  const y = 1.75 + i * 0.85;

  slide9.addShape(pres.shapes.RECTANGLE, {
    x: 5.55, y: y, w: 3.8, h: 0.7,
    fill: { color: f.status.includes("⚠️") ? "FFF3E0" : COLORS.iceBlue }
  });

  slide9.addText(f.name, {
    x: 5.7, y: y + 0.1, w: 1.0, h: 0.5,
    fontSize: 12, fontFace: "Arial", color: COLORS.textDark, bold: true, margin: 0
  });

  slide9.addText("OEE: " + f.oee, {
    x: 6.7, y: y + 0.1, w: 1.2, h: 0.5,
    fontSize: 11, fontFace: "Arial", color: COLORS.textMuted, margin: 0
  });

  slide9.addText("良率: " + f.yield, {
    x: 7.9, y: y + 0.1, w: 1.2, h: 0.5,
    fontSize: 11, fontFace: "Arial", color: COLORS.textMuted, margin: 0
  });

  slide9.addText(f.status, {
    x: 8.5, y: y + 0.1, w: 0.7, h: 0.5,
    fontSize: 11, fontFace: "Arial", color: f.status.includes("⚠️") ? COLORS.coral : COLORS.green, margin: 0
  });
});

// 建議框
slide9.addShape(pres.shapes.RECTANGLE, {
  x: 5.55, y: 4.4, w: 3.8, h: 0.65,
  fill: { color: COLORS.coral, transparency: 15 }
});

slide9.addText("建議：今日召開戰情室檢討工廠B", {
  x: 5.7, y: 4.5, w: 3.5, h: 0.45,
  fontSize: 11, fontFace: "Arial", color: COLORS.coral, bold: true, margin: 0
});

// ============================================================
// SLIDE 10: 情境二 - 設備故障預測與訂單調度
// ============================================================
let slide10 = pres.addSlide();
slide10.background = { color: COLORS.white };

// 頂部標題列
slide10.addShape(pres.shapes.RECTANGLE, {
  x: 0, y: 0, w: 10, h: 0.9,
  fill: { color: COLORS.deepBlue }
});

slide10.addText("情境二 │ 設備故障預測與訂單調度", {
  x: 0.5, y: 0.2, w: 9, h: 0.6,
  fontSize: 24, fontFace: "Arial Black", color: COLORS.white, margin: 0
});

// 時間軸
const timeline = [
  { time: "T+0", event: "邊端龍蝦偵測振動異常", detail: "工廠A 加工中心軸承高頻振動上升 15%", color: COLORS.coral },
  { time: "T+5min", event: "雲端龍蝦接收事件", detail: "分析：軸承使用72天，預測 7-10 天後達閾值", color: COLORS.primaryBlue },
  { time: "T+10min", event: "查詢跨廠產能", detail: "工廠B 閒置產能 60%，可接收訂單", color: COLORS.gold },
  { time: "T+15min", event: "生成應變方案", detail: "方案：訂單分流 + 預約維修窗口", color: COLORS.green },
  { time: "T+20min", event: "管理層核准", detail: "確認：同意執行，維修安排於下週三", color: COLORS.accentBlue }
];

// 繪製時間軸主線
slide10.addShape(pres.shapes.LINE, {
  x: 1.5, y: 1.5, w: 0, h: 3.6,
  line: { color: COLORS.primaryBlue, width: 3 }
});

timeline.forEach((t, i) => {
  const y = 1.3 + i * 0.75;

  // 時間點圓圈
  slide10.addShape(pres.shapes.OVAL, {
    x: 1.3, y: y + 0.1, w: 0.4, h: 0.4,
    fill: { color: t.color }
  });

  // 時間標籤
  slide10.addText(t.time, {
    x: 0.2, y: y + 0.1, w: 1.0, h: 0.4,
    fontSize: 12, fontFace: "Arial", color: t.color, bold: true, align: "right", margin: 0
  });

  // 事件卡
  slide10.addShape(pres.shapes.RECTANGLE, {
    x: 1.9, y: y, w: 4.0, h: 0.6,
    fill: { color: COLORS.lightGray },
    shadow: makeShadow()
  });

  slide10.addText(t.event, {
    x: 2.0, y: y + 0.05, w: 3.8, h: 0.3,
    fontSize: 11, fontFace: "Arial", color: COLORS.textDark, bold: true, margin: 0
  });

  slide10.addText(t.detail, {
    x: 2.0, y: y + 0.32, w: 3.8, h: 0.25,
    fontSize: 9, fontFace: "Arial", color: COLORS.textMuted, margin: 0
  });
});

// 右側：成果對比
slide10.addText("最終成果", {
  x: 6.2, y: 1.1, w: 3.5, h: 0.4,
  fontSize: 14, fontFace: "Arial", color: COLORS.primaryBlue, bold: true
});

// 原本可能的損失
slide10.addShape(pres.shapes.RECTANGLE, {
  x: 6.2, y: 1.6, w: 3.5, h: 1.5,
  fill: { color: "FFEBEE" },
  shadow: makeShadow()
});

slide10.addText("原本可能", {
  x: 6.2, y: 1.7, w: 3.5, h: 0.35,
  fontSize: 12, fontFace: "Arial", color: COLORS.red, bold: true, align: "center"
});

slide10.addText("2-3 天非計劃停機\n\n→ 訂單延遲\n→ 緊急維修成本", {
  x: 6.4, y: 2.05, w: 3.1, h: 0.95,
  fontSize: 11, fontFace: "Arial", color: COLORS.textDark, align: "center"
});

// 實際結果
slide10.addShape(pres.shapes.RECTANGLE, {
  x: 6.2, y: 3.3, w: 3.5, h: 1.5,
  fill: { color: "E8F5E9" },
  shadow: makeShadow()
});

slide10.addText("實際結果", {
  x: 6.2, y: 3.4, w: 3.5, h: 0.35,
  fontSize: 12, fontFace: "Arial", color: COLORS.green, bold: true, align: "center"
});

slide10.addText("4 小時計劃性維護\n\n→ 訂單順利分流\n→ 延遲 < 0.5 天", {
  x: 6.4, y: 3.75, w: 3.1, h: 0.95,
  fontSize: 11, fontFace: "Arial", color: COLORS.textDark, align: "center"
});

// ============================================================
// SLIDE 11: 情境三 - 跨產品品質異常根因分析
// ============================================================
let slide11 = pres.addSlide();
slide11.background = { color: COLORS.white };

// 頂部標題列
slide11.addShape(pres.shapes.RECTANGLE, {
  x: 0, y: 0, w: 10, h: 0.9,
  fill: { color: COLORS.deepBlue }
});

slide11.addText("情境三 │ 跨產品品質異常根因分析", {
  x: 0.5, y: 0.2, w: 9, h: 0.6,
  fontSize: 24, fontFace: "Arial Black", color: COLORS.white, margin: 0
});

// 問題描述
slide11.addShape(pres.shapes.RECTANGLE, {
  x: 0.5, y: 1.1, w: 9, h: 0.6,
  fill: { color: COLORS.coral, transparency: 15 }
});

slide11.addText("問題：工廠B良率突然下降 2%，持續3天", {
  x: 0.7, y: 1.2, w: 8.6, h: 0.4,
  fontSize: 14, fontFace: "Arial", color: COLORS.coral, bold: true, margin: 0
});

// 分析流程 - 垂直堆疊
const analysisFlow = [
  { step: "Step 1", tool: "Holmes(Q) 良品變異", action: "調取 CTQ 站數據", finding: "發現焊接站不良率上升 1.8%", icon: "🔍" },
  { step: "Step 2", tool: "Holmes(Q) 不良品歸類", action: "分析不良類型", finding: "70% 為焊點虛焊", icon: "📊" },
  { step: "Step 3", tool: "邊端龍蝦 設備日誌", action: "調取焊接機參數", finding: "錫膏溫度比標準高 15°C", icon: "🌡️" },
  { step: "Step 4", tool: "AI會議室 專家問診", action: "關聯材料供應商", finding: "追溯至新批次錫膏，供应商更換", icon: "📦" }
];

analysisFlow.forEach((a, i) => {
  const y = 1.9 + i * 0.85;

  // 步驟卡片
  slide11.addShape(pres.shapes.RECTANGLE, {
    x: 0.5, y: y, w: 9, h: 0.7,
    fill: { color: COLORS.lightGray },
    shadow: makeShadow()
  });

  // 左側步驟標
  slide11.addShape(pres.shapes.RECTANGLE, {
    x: 0.5, y: y, w: 0.9, h: 0.7,
    fill: { color: COLORS.primaryBlue }
  });

  slide11.addText(a.step, {
    x: 0.5, y: y + 0.2, w: 0.9, h: 0.3,
    fontSize: 10, fontFace: "Arial", color: COLORS.white, bold: true, align: "center", margin: 0
  });

  // 工具名稱
  slide11.addText(a.icon + " " + a.tool, {
    x: 1.55, y: y + 0.1, w: 2.5, h: 0.5,
    fontSize: 11, fontFace: "Arial", color: COLORS.primaryBlue, bold: true, margin: 0
  });

  // 動作
  slide11.addText(a.action, {
    x: 4.1, y: y + 0.1, w: 2.2, h: 0.5,
    fontSize: 11, fontFace: "Arial", color: COLORS.textDark, margin: 0
  });

  // 發現
  slide11.addText("→ " + a.finding, {
    x: 6.3, y: y + 0.1, w: 3.0, h: 0.5,
    fontSize: 11, fontFace: "Arial", color: COLORS.green, bold: true, margin: 0
  });
});

// 結論框
slide11.addShape(pres.shapes.RECTANGLE, {
  x: 0.5, y: 5.0, w: 9, h: 0.5,
  fill: { color: COLORS.green, transparency: 15 }
});

slide11.addText("🎯 根因找到了！是新供應商材料問題 → 建議召回並更換錫膏批次", {
  x: 0.7, y: 5.1, w: 8.6, h: 0.3,
  fontSize: 12, fontFace: "Arial", color: COLORS.green, bold: true, margin: 0
});

// ============================================================
// SLIDE 12: 系統架構圖
// ============================================================
let slide12 = pres.addSlide();
slide12.background = { color: COLORS.white };

// 頂部標題列
slide12.addShape(pres.shapes.RECTANGLE, {
  x: 0, y: 0, w: 10, h: 0.9,
  fill: { color: COLORS.deepBlue }
});

slide12.addText("系統架構 │ 雲龍蝦智能代理架構", {
  x: 0.5, y: 0.2, w: 9, h: 0.6,
  fontSize: 24, fontFace: "Arial Black", color: COLORS.white, margin: 0
});

// 架構層次
const layers2 = [
  {
    name: "應用層 Application",
    color: COLORS.lightBlue,
    components: ["LINE Bot", "Email 通知", "戰情室 Dashboard", "管理後台"]
  },
  {
    name: "代理層 Agent Layer",
    color: COLORS.primaryBlue,
    components: ["🦞 雲龍蝦代理人", "推理引擎", "記憶引擎", "行動調度"]
  },
  {
    name: "服務層 Service Layer",
    color: COLORS.deepBlue,
    components: ["Holmes(P) API", "Holmes(Q) API", "AI會議室 API", "邊端龍蝦 API"]
  },
  {
    name: "數據層 Data Layer",
    color: "1E3A5F",
    components: [" MES 數據", "品質數據", "設備日誌", "歷史事件庫"]
  }
];

layers2.forEach((layer, i) => {
  const y = 1.1 + i * 1.1;
  const layerWidth = 9.0;
  const compWidth = 2.1;

  // 層級背景
  slide12.addShape(pres.shapes.RECTANGLE, {
    x: 0.5, y: y, w: layerWidth, h: 0.95,
    fill: { color: layer.color },
    shadow: makeShadow()
  });

  // 層級名稱
  slide12.addShape(pres.shapes.RECTANGLE, {
    x: 0.5, y: y, w: 1.8, h: 0.95,
    fill: { color: COLORS.white, transparency: 20 }
  });

  slide12.addText(layer.name, {
    x: 0.55, y: y + 0.25, w: 1.7, h: 0.5,
    fontSize: 10, fontFace: "Arial", color: COLORS.white, bold: true, align: "center"
  });

  // 組件
  layer.components.forEach((comp, j) => {
    const x = 2.5 + j * compWidth;

    slide12.addShape(pres.shapes.RECTANGLE, {
      x: x, y: y + 0.2, w: compWidth - 0.1, h: 0.55,
      fill: { color: COLORS.white, transparency: 30 }
    });

    slide12.addText(comp, {
      x: x, y: y + 0.28, w: compWidth - 0.1, h: 0.4,
      fontSize: 9, fontFace: "Arial", color: COLORS.white, align: "center"
    });
  });

  // 連接箭頭
  if (i < layers2.length - 1) {
    slide12.addText("↓", {
      x: 4.7, y: y + 0.85, w: 0.5, h: 0.3,
      fontSize: 14, fontFace: "Arial", color: COLORS.textMuted, align: "center"
    });
  }
});

// ============================================================
// SLIDE 13: 數據流程圖
// ============================================================
let slide13 = pres.addSlide();
slide13.background = { color: COLORS.white };

// 頂部標題列
slide13.addShape(pres.shapes.RECTANGLE, {
  x: 0, y: 0, w: 10, h: 0.9,
  fill: { color: COLORS.deepBlue }
});

slide13.addText("數據流程 │ 跨產品串連機制", {
  x: 0.5, y: 0.2, w: 9, h: 0.6,
  fontSize: 24, fontFace: "Arial Black", color: COLORS.white, margin: 0
});

// 中心：雲龍蝦
slide13.addShape(pres.shapes.OVAL, {
  x: 4.0, y: 2.3, w: 2.0, h: 2.0,
  fill: { color: COLORS.primaryBlue },
  shadow: makeShadow()
});

slide13.addText("🦞\n雲龍蝦", {
  x: 4.0, y: 2.65, w: 2.0, h: 1.0,
  fontSize: 16, fontFace: "Arial", color: COLORS.white, bold: true, align: "center"
});

// 四周數據源和目標
const dataNodes = [
  { name: "MES\n即時數據", x: 1.0, y: 1.5, color: COLORS.coral },
  { name: "Holmes(P)\n產能數據", x: 7.0, y: 1.5, color: COLORS.coral },
  { name: "Holmes(Q)\n品質數據", x: 1.0, y: 3.8, color: COLORS.green },
  { name: "設備\n日誌", x: 7.0, y: 3.8, color: COLORS.gold },
  { name: "LINE\nBot", x: 4.0, y: 0.9, color: COLORS.lightBlue },
  { name: "Email\n系統", x: 4.0, y: 4.8, color: COLORS.accentBlue }
];

dataNodes.forEach((node) => {
  slide13.addShape(pres.shapes.ROUNDED_RECTANGLE, {
    x: node.x, y: node.y, w: 1.8, h: 1.0,
    fill: { color: node.color },
    rectRadius: 0.1,
    shadow: makeShadow()
  });

  slide13.addText(node.name, {
    x: node.x, y: node.y + 0.25, w: 1.8, h: 0.6,
    fontSize: 11, fontFace: "Arial", color: COLORS.white, bold: true, align: "center"
  });
});

// 連接線 (用箭頭表示)
const connections = [
  { from: [1.9, 2.0], to: [3.9, 3.0], label: "調用" },
  { from: [6.3, 2.0], to: [6.1, 3.0], label: "調用" },
  { from: [1.9, 4.3], to: [3.9, 3.3], label: "調用" },
  { from: [6.3, 4.3], to: [6.1, 3.3], label: "調用" },
  { from: [4.9, 1.9], to: [4.9, 2.3], label: "推播" },
  { from: [4.9, 3.3], to: [4.9, 4.3], label: "發送" }
];

connections.forEach((c) => {
  slide13.addShape(pres.shapes.LINE, {
    x: c.from[0], y: c.from[1], w: c.to[0] - c.from[0], h: c.to[1] - c.from[1],
    line: { color: COLORS.textMuted, width: 1, dashType: "dash" }
  });
});

// ============================================================
// SLIDE 14: 競品差異化
// ============================================================
let slide14 = pres.addSlide();
slide14.background = { color: COLORS.white };

// 頂部標題列
slide14.addShape(pres.shapes.RECTANGLE, {
  x: 0, y: 0, w: 10, h: 0.9,
  fill: { color: COLORS.deepBlue }
});

slide14.addText("差異化優勢 │ 為什麼需要雲龍蝦？", {
  x: 0.5, y: 0.2, w: 9, h: 0.6,
  fontSize: 24, fontFace: "Arial Black", color: COLORS.white, margin: 0
});

// 對比表格
slide14.addShape(pres.shapes.RECTANGLE, {
  x: 0.5, y: 1.2, w: 9, h: 0.6,
  fill: { color: COLORS.lightGray }
});

slide14.addText("功能", { x: 0.5, y: 1.35, w: 3.0, h: 0.3, fontSize: 13, fontFace: "Arial", color: COLORS.textDark, bold: true, align: "center" });
slide14.addText("傳統方式", { x: 3.5, y: 1.35, w: 3.0, h: 0.3, fontSize: 13, fontFace: "Arial", color: COLORS.textMuted, align: "center" });
slide14.addText("雲龍蝦代理", { x: 6.5, y: 1.35, w: 3.0, h: 0.3, fontSize: 13, fontFace: "Arial", color: COLORS.primaryBlue, bold: true, align: "center" });

const comparisons = [
  { feature: "數據查詢", traditional: "需登入多個系統", lobster: "一句話搞定" },
  { feature: "異常分析", traditional: "手動比對數據", lobster: "自動推理根因" },
  { feature: "跨廠調度", traditional: "Excel來回溝通", lobster: "一鍵分流建議" },
  { feature: "報告生成", traditional: "人工整理數據", lobster: "自動生成推播" },
  { feature: "歷史追蹤", traditional: "遺失或碎片化", lobster: "完整事件庫" },
  { feature: "主動預警", traditional: "被動等你發現", lobster: "主動出擊" }
];

comparisons.forEach((c, i) => {
  const y = 1.9 + i * 0.55;

  slide14.addShape(pres.shapes.RECTANGLE, {
    x: 0.5, y: y, w: 9, h: 0.5,
    fill: { color: i % 2 === 0 ? COLORS.lightGray : COLORS.white }
  });

  slide14.addText(c.feature, { x: 0.5, y: y + 0.1, w: 3.0, h: 0.3, fontSize: 11, fontFace: "Arial", color: COLORS.textDark, bold: true, align: "center" });
  slide14.addText(c.traditional, { x: 3.5, y: y + 0.1, w: 3.0, h: 0.3, fontSize: 11, fontFace: "Arial", color: COLORS.textMuted, align: "center" });
  slide14.addText(c.lobster, { x: 6.5, y: y + 0.1, w: 3.0, h: 0.3, fontSize: 11, fontFace: "Arial", color: COLORS.green, bold: true, align: "center" });
});

// 總結口號
slide14.addShape(pres.shapes.RECTANGLE, {
  x: 0.5, y: 5.2, w: 9, h: 0.35,
  fill: { color: COLORS.primaryBlue }
});

slide14.addText("「別人是幫你做一件事，雲龍蝦是幫你管整個工廠。」", {
  x: 0.5, y: 5.22, w: 9, h: 0.3,
  fontSize: 14, fontFace: "Arial", color: COLORS.white, bold: true, align: "center"
});

// ============================================================
// SLIDE 15: 結尾 - 召喚雲龍蝦
// ============================================================
let slide15 = pres.addSlide();
slide15.background = { color: COLORS.deepBlue };

// 裝飾元素
slide15.addShape(pres.shapes.OVAL, {
  x: -2, y: -1, w: 5, h: 5,
  fill: { color: COLORS.primaryBlue, transparency: 70 }
});

slide15.addShape(pres.shapes.OVAL, {
  x: 7, y: 3, w: 4, h: 4,
  fill: { color: COLORS.lightBlue, transparency: 80 }
});

// 主標題
slide15.addText("召喚您的專屬雲龍蝦", {
  x: 0.5, y: 1.3, w: 9, h: 0.8,
  fontSize: 36, fontFace: "Arial Black", color: COLORS.white,
  bold: true, align: "center"
});

// 副標題
slide15.addText("一只龍蝦，掌控全廠", {
  x: 0.5, y: 2.2, w: 9, h: 0.5,
  fontSize: 20, fontFace: "Arial", color: COLORS.gold,
  align: "center", charSpacing: 4
});

// 三個步驟
const steps = [
  { num: "01", title: "聯繫我們", desc: "了解您的工廠需求與痛點" },
  { num: "02", title: "專屬配置", desc: "根據您的產品線定制龍蝦" },
  { num: "03", title: "上線服務", desc: "快速部署，立即體驗智能代理" }
];

steps.forEach((s, i) => {
  const x = 1.0 + i * 2.8;

  slide15.addShape(pres.shapes.RECTANGLE, {
    x: x, y: 3.0, w: 2.5, h: 1.4,
    fill: { color: COLORS.white, transparency: 90 },
    line: { color: COLORS.lightBlue, width: 1 }
  });

  slide15.addText(s.num, {
    x: x, y: 3.1, w: 2.5, h: 0.4,
    fontSize: 18, fontFace: "Arial", color: COLORS.gold, bold: true, align: "center"
  });

  slide15.addText(s.title, {
    x: x, y: 3.5, w: 2.5, h: 0.4,
    fontSize: 14, fontFace: "Arial", color: COLORS.white, bold: true, align: "center"
  });

  slide15.addText(s.desc, {
    x: x + 0.1, y: 3.9, w: 2.3, h: 0.4,
    fontSize: 10, fontFace: "Arial", color: COLORS.accentBlue, align: "center"
  });
});

// 聯絡資訊
slide15.addShape(pres.shapes.RECTANGLE, {
  x: 3.5, y: 4.7, w: 3, h: 0.04,
  fill: { color: COLORS.gold }
});

slide15.addText("AI大數據部門  |  智能製造規劃", {
  x: 0.5, y: 4.9, w: 9, h: 0.3,
  fontSize: 12, fontFace: "Arial", color: COLORS.accentBlue,
  align: "center"
});

// 龍蝦 emoji
slide15.addText("🦞", {
  x: 4.5, y: 5.1, w: 1, h: 0.5,
  fontSize: 24, align: "center"
});

// ============================================================
// Save
// ============================================================
pres.writeFile({ fileName: "/Users/sam/Documents/MyProject/ppt-maker/Holmes雲龍蝦_全線產品智能代理人.pptx" })
  .then(() => console.log("PPT created successfully!"))
  .catch(err => console.error(err));
