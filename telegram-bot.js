const TelegramBot = require('node-telegram-bot-api');

const TELEGRAM_BOT_TOKEN = '8720190166:AAEN_hvGO5Vpse-HRvCUgb7EzwNYJ9Gp80A';
const CLAUDE_API_KEY = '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';
const GEMINI_API_KEY = 'AIzaSyB1ftu6jv5NT_Bj7krDyRayfCpfNjFPtLs';

const CLAUDE_API = 'https://api.anthropic.com/v1/messages';
const GEMINI_API = 'https://generativelanguage.googleapis.com/v1beta/models/gemini-2.5-flash-image:generateContent';

const bot = new TelegramBot(TELEGRAM_BOT_TOKEN, { polling: true });

const conversationHistory = new Map();

async function callClaude(userId, userMessage) {
  if (!conversationHistory.has(userId)) {
    conversationHistory.set(userId, []);
  }
  const history = conversationHistory.get(userId);

  history.push({ role: 'user', content: userMessage });
  const trimmedHistory = history.slice(-20);

  try {
    const response = await fetch(CLAUDE_API, {
      method: 'POST',
      headers: {
        'Content-Type': 'application/json',
        'x-api-key': CLAUDE_API_KEY,
        'anthropic-version': '2023-06-01',
      },
      body: JSON.stringify({
        model: 'claude-sonnet-4-20250514',
        max_tokens: 1024,
        messages: trimmedHistory,
      }),
    });

    if (!response.ok) {
      const error = await response.text();
      console.error('Claude API error:', error);
      return '抱歉，AI 服務目前無法回應，請稍後再試。';
    }

    const data = await response.json();
    const assistantMessage = data.content[0].text;
    history.push({ role: 'assistant', content: assistantMessage });

    return assistantMessage;
  } catch (error) {
    console.error('Error calling Claude:', error);
    return '抱歉，網路連線發生問題，請稍後再試。';
  }
}

async function generateImageWithGemini(prompt) {
  try {
    const response = await fetch(`${GEMINI_API}?key=${GEMINI_API_KEY}`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({
        contents: [{ parts: [{ text: prompt }] }],
        generationConfig: {
          responseModalities: ['IMAGE', 'TEXT']
        },
      }),
    });

    if (!response.ok) {
      const errText = await response.text();
      console.error('Gemini API error:', errText);
      return null;
    }

    const data = await response.json();

    if (data.candidates && data.candidates[0]?.content?.parts) {
      for (const part of data.candidates[0].content.parts) {
        if (part.inlineData) {
          return `data:${part.inlineData.mimeType};base64,${part.inlineData.data}`;
        }
      }
    }
    return null;
  } catch (error) {
    console.error('Error generating image:', error);
    return null;
  }
}

function extractImagePrompt(text) {
  const keywords = ['生成圖片', '畫圖', '生成圖', '給我圖', '產生圖片', '畫'];
  for (const keyword of keywords) {
    if (text.includes(keyword)) {
      const parts = text.split(keyword);
      return parts[1]?.trim() || parts[0]?.replace(/[？?]/g, '').trim() || null;
    }
  }
  return null;
}

bot.on('message', async (msg) => {
  const chatId = msg.chat.id;
  const text = msg.text?.trim() || '';

  if (text.startsWith('/')) {
    if (text === '/start') {
      bot.sendMessage(chatId, '👋 嗨！我是 Claude AI 助理。\n\n我可以：\n💬 回答問題\n🖼️ 生成圖片（說「生成圖片：xxx」）\n\n可用指令：\n/start - 顯示此訊息\n/reset - 清除對話歷史');
    } else if (text === '/reset') {
      conversationHistory.delete(chatId);
      bot.sendMessage(chatId, '✅ 對話歷史已清除！');
    }
    return;
  }

  const imagePrompt = extractImagePrompt(text);

  if (imagePrompt) {
    bot.sendAction(chatId, 'upload_photo');
    bot.sendMessage(chatId, '🎨 正在生成圖片，請稍候...');

    const imageData = await generateImageWithGemini(imagePrompt);
    if (imageData) {
      const base64Data = imageData.split(',')[1];
      bot.sendPhoto(chatId, Buffer.from(base64Data, 'base64'), { caption: `🖼️ ${imagePrompt}` });
    } else {
      bot.sendMessage(chatId, '❌ 圖片生成失敗，請稍後再試。');
    }
    return;
  }

  bot.sendChatAction(chatId, 'typing');
  const reply = await callClaude(chatId, text);
  bot.sendMessage(chatId, reply, { parse_mode: 'Markdown' });
});

bot.on('polling_error', (error) => {
  console.error('Polling error:', error);
});

console.log('Claude Telegram Bot is running!');