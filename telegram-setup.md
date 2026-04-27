# Claude Telegram Bot 部署指南

## 檔案結構

```
telegram-bot.ts   # 主要機器人程式碼
```

## 部署方式

### 方式一：Deno Deploy（推薦）

1. **安裝 Deno**
   ```bash
   curl -fsSL https://deno.land/install.sh | sh
   ```

2. **登入 Deno Deploy**
   ```bash
   deno deploy login
   ```

3. **部署專案**
   ```bash
   cd /Users/sam/Documents/MyProject
   deno deploy deploy --project=claude-telegram-bot telegram-bot.ts
   ```

4. **設定環境變數（可選）**
   - 在 Deno Deploy Dashboard 設定 `TELEGRAM_BOT_TOKEN` 和 `CLAUDE_API_KEY`
   - 或直接修改 `telegram-bot.ts` 中的值

5. **設定 Telegram Webhook**
   部署後取得您的 Deno Deploy URL（如 `https://your-project.deno.dev`），然後執行：
   ```bash
   curl -X POST "https://api.telegram.org/bot8720190166:AAEN_hvGO5Vpse-HRvCUgb7EzwNYJ9Gp80A/setWebhook" \
     -d "url=https://your-project.deno.dev/"
   ```

### 方式二：本地測試

```bash
cd /Users/sam/Documents/MyProject
deno run --allow-net --allow-env telegram-bot.ts
```

## 測試

1. 在 Telegram 搜尋您的 Bot（使用 @BotFather 給的名稱）
2. 傳送 `/start` 確認機器人回應
3. 傳送任何訊息測試 AI 回覆

## 功能

- ✅ AI 對話回覆
- ✅ 多輪對話上下文記憶
- ✅ `/start` - 顯示歡迎訊息
- ✅ `/reset` - 清除對話歷史

## 常見問題

**Q: 部署後沒有回應？**
A: 確認 Telegram Webhook 已正確設定，執行：
```bash
curl https://api.telegram.org/bot8720190166:AAEN_hvGO5Vpse-HRvCUgb7EzwNYJ9Gp80A/getWebhookInfo
```

**Q: 如何刪除 Webhook？**
```bash
curl -X POST "https://api.telegram.org/bot8720190166:AAEN_hvGO5Vpse-HRvCUgb7EzwNYJ9Gp80A/deleteWebhook"
```
