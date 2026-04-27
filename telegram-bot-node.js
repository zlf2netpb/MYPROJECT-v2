const TelegramBot = require('node-telegram-bot-api');
const pptxgen = require('pptxgenjs');
const { spawn } = require('child_process');
const path = require('path');
const fs = require('fs');
const os = require('os');

const TELEGRAM_BOT_TOKEN = '8720190166:AAEN_hvGO5Vpse-HRvCUgb7EzwNYJ9Gp80A';
const GEMINI_API_KEY = 'AIzaSyB1ftu6jv5NT_Bj7krDyRayfCpfNjFPtLs';
const GEMINI_API = 'https://generativelanguage.googleapis.com/v1beta/models/gemini-2.5-flash-image:generateContent';

const bot = new TelegramBot(TELEGRAM_BOT_TOKEN, { polling: true });
const BASE_PATH = '/Users/sam/Documents/MyProject/';
const PYTHON = '/Users/sam/miniforge3/envs/mac_DL/bin/python3';

const conversationHistory = new Map();
const userTempDirs = new Map();

const colors = {
  primary: '1E3A5F',
  secondary: '3B82F6',
  accent: '10B981',
  accent2: 'F59E0B',
  dark: '0F172A',
  card: '1E293B',
  light: 'F1F5F9',
  muted: '94A3B8',
  white: 'FFFFFF'
};

function ensureTempDir(userId) {
  if (!userTempDirs.has(userId)) {
    userTempDirs.set(userId, fs.mkdtempSync(path.join(os.tmpdir(), `telegram-${userId}-`)));
  }
  return userTempDirs.get(userId);
}

async function sendMessage(chatId, text) {
  try {
    await bot.sendMessage(chatId, text, { parse_mode: 'Markdown' });
  } catch (e) {
    console.error('Send message error:', e.message);
  }
}

async function sendFile(chatId, filePath, caption = '') {
  try {
    await bot.sendDocument(chatId, filePath, { caption });
  } catch (e) {
    console.error('Send file error:', e.message);
  }
}

async function sendPhoto(chatId, filePath, caption = '') {
  try {
    await bot.sendPhoto(chatId, filePath, { caption });
  } catch (e) {
    console.error('Send photo error:', e.message);
  }
}

async function sendAction(chatId, action) {
  try {
    await bot.sendChatAction(chatId, action);
  } catch (e) {}
}

function callPython(script, args) {
  return new Promise((resolve, reject) => {
    const proc = spawn(PYTHON, [script, ...args], { cwd: BASE_PATH });
    let stdout = '';
    let stderr = '';
    proc.stdout.on('data', d => stdout += d);
    proc.stderr.on('data', d => stderr += d);
    proc.on('close', code => {
      if (code === 0) resolve(stdout.trim());
      else reject(new Error(stderr || `Exit code ${code}`));
    });
    proc.on('error', reject);
  });
}

async function callClaude(userId, userMessage, systemPrompt = '') {
  try {
    const args = systemPrompt
      ? ['chat', String(userId), userMessage, '--system', systemPrompt]
      : ['chat', String(userId), userMessage];

    const result = await callPython(`${BASE_PATH}claude_api.py`, args);
    if (result.startsWith('ERROR:')) return null;

    // Update history
    if (!conversationHistory.has(userId)) conversationHistory.set(userId, []);
    const history = conversationHistory.get(userId);
    history.push({ role: 'user', content: userMessage });
    history.push({ role: 'assistant', content: result });

    return result;
  } catch (e) {
    console.error('Claude error:', e.message);
    return null;
  }
}

async function generateImageWithGemini(prompt) {
  try {
    const response = await fetch(`${GEMINI_API}?key=${GEMINI_API_KEY}`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({
        contents: [{ parts: [{ text: prompt }] }],
        generationConfig: { responseModalities: ['IMAGE', 'TEXT'] },
      }),
    });

    if (!response.ok) return null;

    const data = await response.json();
    if (data.candidates && data.candidates[0]?.content?.parts) {
      for (const part of data.candidates[0].content.parts) {
        if (part.inlineData) {
          return `data:${part.inlineData.mimeType};base64,${part.inlineData.data}`;
        }
      }
    }
    return null;
  } catch (e) {
    return null;
  }
}

function makeShadow() {
  return { type: 'outer', color: '000000', blur: 8, offset: 3, angle: 135, opacity: 0.2 };
}

function createPresentation(spec) {
  let pres = new pptxgen();
  pres.layout = 'LAYOUT_16x9';
  pres.title = spec.title || 'AI Generated Report';
  pres.author = spec.author || 'Claude AI';

  const theme = { ...colors, ...spec.colors };

  spec.slides.forEach((slideSpec) => {
    let slide = pres.addSlide();

    const bg = slideSpec.background;
    if (bg) {
      if (bg.startsWith('http')) slide.background = { url: bg };
      else if (bg.startsWith('/')) slide.background = { path: bg };
      else slide.background = { color: bg || theme.dark };
    } else {
      slide.background = { color: theme.dark };
    }

    if (slideSpec.header) {
      slide.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 10, h: 0.9, fill: { color: theme.primary } });
      slide.addText(slideSpec.header, { x: 0.5, y: 0.2, w: 9, h: 0.5, fontSize: 28, fontFace: 'Arial Black', color: 'FFFFFF', bold: true, margin: 0 });
    }

    if (bg && !bg.startsWith('#')) {
      slide.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 10, h: 5.625, fill: { color: theme.dark, transparency: 65 } });
      if (slideSpec.header) {
        slide.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 10, h: 0.9, fill: { color: theme.primary } });
      }
    }

    if (slideSpec.elements) {
      slideSpec.elements.forEach(elem => {
        if (elem.type === 'title') {
          slide.addText(elem.text, { x: elem.x || 0.5, y: elem.y || 0.5, w: elem.w || 9, h: elem.h || 1, fontSize: elem.fontSize || 36, fontFace: elem.fontFace || 'Arial Black', color: elem.color || 'FFFFFF', bold: elem.bold !== false, align: elem.align || 'left' });
        }
        else if (elem.type === 'text') {
          slide.addText(elem.text, { x: elem.x || 0.5, y: elem.y || 1.5, w: elem.w || 9, h: elem.h || 1, fontSize: elem.fontSize || 14, fontFace: elem.fontFace || 'Arial', color: elem.color || theme.light, align: elem.align || 'left' });
        }
        else if (elem.type === 'bullets') {
          const items = elem.items.map((item, i) => ({ text: item, options: { bullet: true, breakLine: i < elem.items.length - 1 } }));
          slide.addText(items, { x: elem.x || 0.5, y: elem.y || 2, w: elem.w || 9, h: elem.h || 3, fontSize: elem.fontSize || 13, color: elem.color || theme.light, paraSpaceAfter: elem.spaceAfter || 8 });
        }
        else if (elem.type === 'stat') {
          slide.addShape(pres.shapes.RECTANGLE, { x: elem.x || 0.5, y: elem.y || 1.2, w: elem.w || 2.2, h: elem.h || 1.4, fill: { color: theme.card }, shadow: makeShadow() });
          slide.addShape(pres.shapes.RECTANGLE, { x: elem.x || 0.5, y: elem.y || 1.2, w: elem.w || 2.2, h: 0.08, fill: { color: elem.valueColor || theme.secondary } });
          slide.addText(elem.value || '', { x: elem.x || 0.5, y: (elem.y || 1.2) + 0.2, w: elem.w || 2.2, h: 0.7, fontSize: 32, fontFace: 'Arial Black', color: elem.valueColor || theme.secondary, bold: true, align: 'center' });
          slide.addText(elem.label || '', { x: elem.x || 0.5, y: (elem.y || 1.2) + 0.9, w: elem.w || 2.2, h: 0.4, fontSize: 12, fontFace: 'Arial', color: theme.muted, align: 'center' });
        }
        else if (elem.type === 'card') {
          slide.addShape(pres.shapes.RECTANGLE, { x: elem.x || 0.5, y: elem.y || 1.2, w: elem.w || 4, h: elem.h || 2, fill: { color: elem.fill || theme.card }, shadow: elem.shadow !== false ? makeShadow() : null });
          if (elem.accentColor) slide.addShape(pres.shapes.RECTANGLE, { x: elem.x || 0.5, y: elem.y || 1.2, w: elem.w || 4, h: 0.06, fill: { color: elem.accentColor } });
          if (elem.title) slide.addText(elem.title, { x: (elem.x || 0.5) + 0.15, y: (elem.y || 1.2) + 0.15, w: (elem.w || 4) - 0.3, h: 0.4, fontSize: elem.titleSize || 14, fontFace: 'Arial', color: 'FFFFFF', bold: true, margin: 0 });
          if (elem.content) {
            const contentItems = elem.content.map((c, i) => ({ text: c, options: { bullet: true, breakLine: i < elem.content.length - 1 } }));
            slide.addText(contentItems, { x: (elem.x || 0.5) + 0.15, y: (elem.y || 1.2) + 0.6, w: (elem.w || 4) - 0.3, h: elem.h - 0.8, fontSize: elem.contentSize || 11, color: theme.light, paraSpaceAfter: 6 });
          }
        }
        else if (elem.type === 'table') {
          const colWidth = (elem.w || 9) / elem.headers.length;
          elem.headers.forEach((h, i) => {
            slide.addShape(pres.shapes.RECTANGLE, { x: (elem.x || 0.5) + i * colWidth, y: elem.y || 1.2, w: colWidth, h: 0.5, fill: { color: theme.card } });
            slide.addText(h, { x: (elem.x || 0.5) + i * colWidth, y: elem.y || 1.2, w: colWidth, h: 0.5, fontSize: 11, fontFace: 'Arial', color: theme.secondary, bold: true, align: 'center', valign: 'middle' });
          });
          elem.rows.forEach((row, ri) => {
            const y = (elem.y || 1.2) + 0.5 + ri * 0.6;
            const fillColor = ri % 2 === 0 ? theme.card : '293548';
            row.forEach((cell, ci) => {
              slide.addShape(pres.shapes.RECTANGLE, { x: (elem.x || 0.5) + ci * colWidth, y: y, w: colWidth, h: 0.6, fill: { color: fillColor } });
              slide.addText(cell, { x: (elem.x || 0.5) + ci * colWidth, y: y, w: colWidth, h: 0.6, fontSize: 10, fontFace: 'Arial', color: theme.light, align: 'center', valign: 'middle' });
            });
          });
        }
      });
    }

    if (slideSpec.footer) {
      slide.addShape(pres.shapes.RECTANGLE, { x: 0, y: 5.35, w: 10, h: 0.275, fill: { color: theme.secondary } });
      slide.addText(slideSpec.footer, { x: 0.5, y: 5.0, w: 9, h: 0.3, fontSize: 12, fontFace: 'Arial', color: theme.muted, align: 'center' });
    }
  });

  return pres;
}

async function createPptWithAI(topic, chatId) {
  const systemPrompt = `你是專業簡報設計師，擅长创建视觉效果出色的商业PPT。

請根據用户的主題，生成一份詳細的PPT規格 JSON。

PPT規格格式：
{
  "title": "簡報標題",
  "author": "作者名稱",
  "colors": {"primary": "1E3A5F", "secondary": "3B82F6", "accent": "10B981", "dark": "0F172A", "card": "1E293B", "light": "F1F5F9"},
  "slides": [
    {
      "header": "投影片標題",
      "background": "#0F172A",
      "footer": "2026年4月",
      "elements": [
        {"type": "title", "text": "主標題", "x": 0.5, "y": 0.5, "fontSize": 36},
        {"type": "bullets", "items": ["項目1", "項目2"], "x": 0.5, "y": 2, "fontSize": 13},
        {"type": "stat", "value": "85%", "label": "異常偵測率", "x": 0.5, "y": 1.2, "valueColor": "3B82F6"},
        {"type": "card", "title": "標題", "content": ["內容1", "內容2"], "x": 0.5, "y": 1.2, "w": 4, "h": 2, "accentColor": "3B82F6"},
        {"type": "table", "headers": ["欄位1", "欄位2"], "rows": [["資料1", "資料2"]], "x": 0.5, "y": 2}
      ]
    }
  ]
}

設計要求：
- 至少8-12頁投影片
- 包含：封面、執行摘要、問題陳述、解決方案、系統架構、功能介紹、數據圖表、結論
- 使用統計卡片(stat)、卡片(card)、表格(table)等元素

只回傳JSON格式，不要其他文字。`;

  await sendAction(chatId, 'typing');
  await sendMessage(chatId, '📑 正在設計簡報結構...');

  try {
    const result = await callPython(`${BASE_PATH}claude_api.py`, ['ppt', topic]);

    if (result.startsWith('ERROR:')) {
      await sendMessage(chatId, '❌ PPT 規格生成失敗，請稍後再試');
      return null;
    }

    let spec;
    try {
      const jsonStart = result.indexOf('{');
      const jsonEnd = result.lastIndexOf('}') + 1;
      spec = JSON.parse(result.substring(jsonStart, jsonEnd));
    } catch (e) {
      console.error('JSON parse error:', e.message);
      await sendMessage(chatId, '❌ PPT 規格解析失敗');
      return null;
    }

    await sendMessage(chatId, '🎨 正在生成 PPT...');

    const pres = createPresentation(spec);
    const tempDir = ensureTempDir(chatId);
    const outputPath = path.join(tempDir, `presentation_${Date.now()}.pptx`);

    await pres.writeFile({ fileName: outputPath });
    return outputPath;
  } catch (e) {
    console.error('PPT creation error:', e.message);
    await sendMessage(chatId, '❌ PPT 生成失敗');
    return null;
  }
}

function parseCommand(text) {
  const lower = text.toLowerCase().trim();

  const skills = {
    'ppt': ['生成ppt', '做ppt', '建立ppt', '製作ppt', '生成報告', '做報告', '建立簡報', '創建簡報'],
    'image': ['生成圖片', '畫圖', '生成圖', '給我圖'],
  };

  for (const [skillType, keywords] of Object.entries(skills)) {
    for (const kw of keywords) {
      if (lower.startsWith(kw)) {
        return { type: skillType, content: text.slice(kw.length).trim() };
      }
      for (const sep of ['：', ':']) {
        if (lower.includes(`${kw}${sep}`)) {
          return { type: skillType, content: text.slice(text.indexOf(sep) + 1).trim() };
        }
      }
    }
  }

  return { type: 'chat', content: text };
}

// Event handlers
bot.on('message', async (msg) => {
  if (!msg.text) return;

  const chatId = msg.chat.id;
  const text = msg.text.trim();

  if (text.startsWith('/')) {
    if (text === '/start') {
      await sendMessage(chatId, `👋 *歡迎使用專業版 Claude Bot！*

📑 *PPT報告* - 說「生成ppt：主題」
📊 *Excel分析* - 上傳檔案
🖼️ *圖片生成* - 說「生成圖片：描述」
💬 *AI 聊天* - 直接詢問

可用指令：
/start - 顯示此訊息
/reset - 清除對話歷史
/help - 使用範例`);
    }
    else if (text === '/reset') {
      conversationHistory.delete(chatId);
      await sendMessage(chatId, '✅ 已清除對話歷史');
    }
    else if (text === '/help') {
      await sendMessage(chatId, `📌 *使用範例：*

🎨 *專業簡報*
• 生成ppt：智慧工廠建置方案

🖼️ *圖片生成*
• 生成圖片：未來城市構想圖

💬 直接聊天問任何問題！`);
    }
    return;
  }

  const { type, content } = parseCommand(text);

  if (type === 'ppt') {
    if (!content) {
      await sendMessage(chatId, '📑 請告訴我您要製作什麼主題的簡報？\n\n例如：「生成ppt：2024年Q1營運報告」');
      return;
    }
    const pptPath = await createPptWithAI(content, chatId);
    if (pptPath) {
      await sendFile(chatId, pptPath, `📑 ${content.substring(0, 50)}...`);
    }
  }
  else if (type === 'image') {
    if (!content) {
      await sendMessage(chatId, '🖼️ 請描述您要生成的圖片。\n\n例如：「生成圖片：一座現代化工廠」');
      return;
    }
    await sendMessage(chatId, '🎨 正在生成圖片...');
    const imageData = await generateImageWithGemini(content);
    if (imageData) {
      const base64 = imageData.split(',')[1];
      const buffer = Buffer.from(base64, 'base64');
      const tempDir = ensureTempDir(chatId);
      const imgPath = path.join(tempDir, `image_${Date.now()}.png`);
      fs.writeFileSync(imgPath, buffer);
      await sendPhoto(chatId, imgPath, `🖼️ ${content.substring(0, 100)}`);
    } else {
      await sendMessage(chatId, '❌ 圖片生成失敗');
    }
  }
  else {
    await sendAction(chatId, 'typing');
    const reply = await callClaude(chatId, text);
    if (reply) {
      await sendMessage(chatId, reply);
    } else {
      await sendMessage(chatId, '❌ AI 服務目前無法回應，請稍後再試');
    }
  }
});

bot.on('polling_error', (error) => {
  console.error('Polling error:', error.message);
});

console.log('Enhanced Claude Telegram Bot (Node.js + Python) is running!');