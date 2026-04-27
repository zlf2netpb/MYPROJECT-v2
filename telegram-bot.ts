/// <reference no-default-lib="true" />
/// <reference lib="dom" />
/// <reference lib="dom.iterable" />
/// <reference lib="dom.asynciterable" />
/// <reference lib="deno.ns" />

import { serve } from "https://deno.land/std@0.168.0/http/server.ts";

const TELEGRAM_BOT_TOKEN = "8720190166:AAEN_hvGO5Vpse-HRvCUgb7EzwNYJ9Gp80A";
const CLAUDE_API_KEY = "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";
const GEMINI_API_KEY = "AIzaSyB1ftu6jv5NT_Bj7krDyRayfCpfNjFPtLs";

const TELEGRAM_API = `https://api.telegram.org/bot${TELEGRAM_BOT_TOKEN}`;
const CLAUDE_API = "https://api.anthropic.com/v1/messages";
const GEMINI_API = "https://generativelanguage.googleapis.com/v1beta/models/gemini-2.5-flash-image:generateContent";

interface TelegramUpdate {
  update_id: number;
  message?: {
    chat: { id: number };
    text?: string;
    photo?: Array<{ file_id: string }>;
  };
}

interface ClaudeMessage {
  role: "user" | "assistant";
  content: string;
}

const conversationHistory = new Map<number, ClaudeMessage[]>();

async function sendTelegramMessage(chatId: number, text: string) {
  await fetch(`${TELEGRAM_API}/sendMessage`, {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({
      chat_id: chatId,
      text,
      parse_mode: "Markdown",
    }),
  });
}

async function generateImageWithGemini(prompt: string): Promise<string | null> {
  try {
    const response = await fetch(`${GEMINI_API}?key=${GEMINI_API_KEY}`, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({
        contents: [{ parts: [{ text: prompt }] }],
        generationConfig: {
          responseModalities: ["IMAGE", "TEXT"]
        },
      }),
    });

    if (!response.ok) {
      const errText = await response.text();
      console.error("Gemini API error:", errText);
      return null;
    }

    const data = await response.json();
    console.log("Gemini response:", JSON.stringify(data).slice(0, 500));

    // Look for image data in response
    if (data.candidates && data.candidates[0]?.content?.parts) {
      for (const part of data.candidates[0].content.parts) {
        if (part.inlineData) {
          const imageData = part.inlineData.data;
          const mimeType = part.inlineData.mimeType || "image/png";
          return `data:${mimeType};base64,${imageData}`;
        }
      }
    }
    return null;
  } catch (error) {
    console.error("Error generating image:", error);
    return null;
  }
}

async function callClaude(userId: number, userMessage: string): Promise<string> {
  if (!conversationHistory.has(userId)) {
    conversationHistory.set(userId, []);
  }
  const history = conversationHistory.get(userId)!;

  history.push({ role: "user", content: userMessage });
  const trimmedHistory = history.slice(-20);

  try {
    const response = await fetch(CLAUDE_API, {
      method: "POST",
      headers: {
        "Content-Type": "application/json",
        "x-api-key": CLAUDE_API_KEY,
        "anthropic-version": "2023-06-01",
      },
      body: JSON.stringify({
        model: "claude-sonnet-4-20250514",
        max_tokens: 1024,
        messages: trimmedHistory.map((msg) => ({
          role: msg.role,
          content: msg.content,
        })),
      }),
    });

    if (!response.ok) {
      const error = await response.text();
      console.error("Claude API error:", error);
      return "抱歉，AI 服務目前無法回應，請稍後再試。";
    }

    const data = await response.json();
    const assistantMessage = data.content[0].text;
    history.push({ role: "assistant", content: assistantMessage });

    return assistantMessage;
  } catch (error) {
    console.error("Error calling Claude:", error);
    return "抱歉，網路連線發生問題，請稍後再試。";
  }
}

// Check if message is asking for image generation
function extractImagePrompt(text: string): string | null {
  const imageKeywords = ["生成圖片", "畫圖", "生成圖", "給我圖", "產生圖片", "畫"];
  for (const keyword of imageKeywords) {
    if (text.includes(keyword)) {
      // Extract the prompt after the keyword
      const parts = text.split(keyword);
      const prompt = parts[1]?.trim() || parts[0]?.replace(/[？?]|[?]/g, "").trim();
      return prompt || null;
    }
  }
  return null;
}

async function handleUpdate(update: TelegramUpdate) {
  if (!update.message?.text && !update.message?.chat.id) return;

  const chatId = update.message.chat.id;
  const text = update.message.text?.trim() || "";

  // Handle commands
  if (text.startsWith("/")) {
    if (text === "/start") {
      await sendTelegramMessage(
        chatId,
        "👋 嗨！我是 Claude AI 助理。\n\n我可以：\n💬 回答問題\n🖼️ 生成圖片（說「生成圖片：xxx」）\n\n可用指令：\n/start - 顯示此訊息\n/reset - 清除對話歷史"
      );
    } else if (text === "/reset") {
      conversationHistory.delete(chatId);
      await sendTelegramMessage(chatId, "✅ 對話歷史已清除！");
    }
    return;
  }

  // Check if user wants image generation FIRST
  const imagePrompt = extractImagePrompt(text);

  if (imagePrompt) {
    // Image generation mode
    await fetch(`${TELEGRAM_API}/sendChatAction`, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ chat_id: chatId, action: "upload_photo" }),
    });

    await sendTelegramMessage(chatId, "🎨 正在生成圖片，請稍候...");

    const imageData = await generateImageWithGemini(imagePrompt);
    if (imageData) {
      // Send image
      const base64Data = imageData.split(",")[1];
      const mimeType = imageData.split(";")[0].replace("data:", "");

      const formData = new FormData();
      formData.append("chat_id", String(chatId));
      formData.append("photo", `data:${mimeType};base64,${base64Data}`);
      formData.append("caption", `🖼️ ${imagePrompt}`);

      await fetch(`${TELEGRAM_API}/sendPhoto`, {
        method: "POST",
        body: formData,
      });
    } else {
      await sendTelegramMessage(chatId, "❌ 圖片生成失敗，請稍後再試。");
    }
    return;
  }

  // Normal chat mode - send "typing" indicator
  await fetch(`${TELEGRAM_API}/sendChatAction`, {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ chat_id: chatId, action: "typing" }),
  });

  // Get AI response
  const reply = await callClaude(chatId, text);

  // Send reply
  await sendTelegramMessage(chatId, reply);
}

serve(async (req) => {
  try {
    if (req.method === "OPTIONS") {
      return new Response(null, {
        headers: {
          "Access-Control-Allow-Origin": "*",
          "Access-Control-Allow-Methods": "POST, GET",
          "Access-Control-Allow-Headers": "Content-Type",
        },
      });
    }

    if (req.method === "POST") {
      const update: TelegramUpdate = await req.json();
      await handleUpdate(update);
      return new Response("OK", { status: 200 });
    }

    return new Response("Claude Telegram Bot is running!", { status: 200 });
  } catch (error) {
    console.error("Error handling request:", error);
    return new Response("Error", { status: 500 });
  }
});
