#!/usr/bin/env python3
"""Simple Telegram Bot with PPT, PDF, Image generation - Fixed Version"""
import sys
import os

print("=" * 50)
print("Starting bot at:", os.path.abspath(__file__))
print("Python:", sys.executable)
print("Python version:", sys.version)
print("=" * 50)

# ALL imports at top level to catch any issues immediately
print("Loading all modules...")
import json
import time
import tempfile
import base64
import requests

# pptx - for PPT generation
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
print("✓ pptx loaded")

# fpdf - for PDF generation
from fpdf import FPDF
print("✓ fpdf loaded")

# gtts - for audio generation
from gtts import gTTS
print("✓ gtts loaded")

# pandas - for Excel analysis
import pandas as pd
print("✓ pandas loaded")

print("All modules loaded successfully!")
print("=" * 50)

# Constants
TELEGRAM_BOT_TOKEN = 'YOUR_TELEGRAM_BOT_TOKEN'
CLAUDE_API_KEY = 'YOUR_CLAUDE_API_KEY'
GEMINI_API_KEY = 'YOUR_GEMINI_API_KEY'

# GitHub Config
GITHUB_TOKEN = 'YOUR_GITHUB_TOKEN'
GITHUB_USERNAME = 'zlf2netpb'
GITHUB_REPO = 'claudecode_Sam'
GITHUB_API = 'https://api.github.com'

CLAUDE_API = 'https://api.anthropic.com/v1/messages'
GEMINI_API = 'https://generativelanguage.googleapis.com/v1beta/models/gemini-2.5-flash-image:generateContent'
TELEGRAM_API = f'https://api.telegram.org/bot{TELEGRAM_BOT_TOKEN}'

conversation_history = {}
user_temp_dir = {}

def ensure_temp_dir(user_id):
    if user_id not in user_temp_dir:
        user_temp_dir[user_id] = tempfile.mkdtemp()
    return user_temp_dir[user_id]

def send_message(chat_id, text):
    try:
        url = f'{TELEGRAM_API}/sendMessage'
        payload = {'chat_id': chat_id, 'text': text, 'parse_mode': 'Markdown'}
        requests.post(url, json=payload, timeout=30)
    except Exception as e:
        print(f'Send message error: {e}')

def send_file(chat_id, file_path, caption=''):
    try:
        url = f'{TELEGRAM_API}/sendDocument'
        with open(file_path, 'rb') as f:
            files = {'document': f}
            data = {'chat_id': chat_id, 'caption': caption}
            requests.post(url, files=files, data=data, timeout=120)
    except Exception as e:
        print(f'Send file error: {e}')

def send_photo(chat_id, file_path, caption=''):
    try:
        url = f'{TELEGRAM_API}/sendPhoto'
        with open(file_path, 'rb') as f:
            files = {'photo': f}
            data = {'chat_id': chat_id, 'caption': caption}
            requests.post(url, files=files, data=data, timeout=120)
    except Exception as e:
        print(f'Send photo error: {e}')

def send_action(chat_id, action):
    try:
        url = f'{TELEGRAM_API}/sendChatAction'
        payload = {'chat_id': chat_id, 'action': action}
        requests.post(url, json=payload, timeout=10)
    except:
        pass

def github_request(method, endpoint, data=None):
    """GitHub API request helper"""
    try:
        url = f'{GITHUB_API}{endpoint}'
        headers = {
            'Authorization': f'token {GITHUB_TOKEN}',
            'Accept': 'application/vnd.github.v3+json'
        }
        if method == 'GET':
            resp = requests.get(url, headers=headers, timeout=30)
        elif method == 'POST':
            resp = requests.post(url, headers=headers, json=data, timeout=30)
        elif method == 'PATCH':
            resp = requests.patch(url, headers=headers, json=data, timeout=30)
        else:
            return None
        return resp.json() if resp.ok else None
    except Exception as e:
        print(f'GitHub API error: {e}')
        return None

def get_repo_info():
    """Get repository info"""
    return github_request('GET', f'/repos/{GITHUB_USERNAME}/{GITHUB_REPO}')

def get_issues(state='open'):
    """Get issues"""
    return github_request('GET', f'/repos/{GITHUB_USERNAME}/{GITHUB_REPO}/issues?state={state}')

def create_issue(title, body=''):
    """Create an issue"""
    return github_request('POST', f'/repos/{GITHUB_USERNAME}/{GITHUB_REPO}/issues', {'title': title, 'body': body})

def get_commits():
    """Get recent commits"""
    return github_request('GET', f'/repos/{GITHUB_USERNAME}/{GITHUB_REPO}/commits')

def create_gist(content, filename='message.txt', description=''):
    """Create a gist"""
    return github_request('POST', '/gists', {
        'description': description,
        'public': False,
        'files': {filename: {'content': content}}
    })

def call_claude(user_id, user_message, system_prompt=''):
    if user_id not in conversation_history:
        conversation_history[user_id] = []

    history = conversation_history[user_id]
    history.append({'role': 'user', 'content': user_message})
    trimmed_history = history[-20:]

    try:
        payload = {
            'model': 'claude-sonnet-4-20250514',
            'max_tokens': 4096,
            'messages': trimmed_history,
        }
        if system_prompt:
            payload['system'] = system_prompt

        response = requests.post(
            CLAUDE_API,
            headers={
                'Content-Type': 'application/json',
                'x-api-key': CLAUDE_API_KEY,
                'anthropic-version': '2023-06-01',
            },
            json=payload,
            timeout=120
        )

        if not response.ok:
            print(f'Claude API error: {response.text}')
            return None

        data = response.json()
        assistant_message = data['content'][0]['text']
        history.append({'role': 'assistant', 'content': assistant_message})

        return assistant_message
    except Exception as e:
        print(f'Error calling Claude: {e}')
        return None

def generate_image_gemini(prompt):
    try:
        response = requests.post(
            f'{GEMINI_API}?key={GEMINI_API_KEY}',
            headers={'Content-Type': 'application/json'},
            json={
                'contents': [{'parts': [{'text': prompt}]}],
                'generationConfig': {'responseModalities': ['IMAGE', 'TEXT']},
            },
            timeout=120
        )

        if not response.ok:
            return None

        data = response.json()
        if data.get('candidates'):
            for part in data['candidates'][0].get('content', {}).get('parts', []):
                if 'inlineData' in part:
                    return f"data:{part['inlineData']['mimeType']};base64,{part['inlineData']['data']}"
        return None
    except Exception as e:
        print(f'Image error: {e}')
        return None

def create_ppt_with_ai(topic, chat_id):
    """Generate PPT using AI"""
    print(f"[PPT] Creating for topic: {topic}")

    system_prompt = '''你是專業簡報設計師。請根據用戶的主題，生成PPT規格JSON。

格式：
{
  "title": "標題",
  "slides": [
    {"header": "投影片標題", "background": "#0F172A", "elements": [
      {"type": "title", "text": "主標題", "x": 0.5, "y": 1.5, "fontSize": 42},
      {"type": "bullets", "items": ["項目1", "項目2"], "x": 0.5, "y": 2.5}
    ]}
  ]
}

要求：8-12頁，包含：封面、執行摘要、問題陳述、解決方案、系統架構、功能介紹、結論

只回傳JSON，不要其他文字。'''

    send_action(chat_id, 'typing')
    send_message(chat_id, '📑 正在設計簡報結構...')

    result = call_claude(chat_id, f'為以下主題創建專業PPT：{topic}', system_prompt)

    if not result:
        send_message(chat_id, '❌ AI 回應失敗，請稍後再試')
        return None

    # Parse JSON
    try:
        json_start = result.find('{')
        json_end = result.rfind('}') + 1
        if json_start >= 0 and json_end > json_start:
            spec = json.loads(result[json_start:json_end])
        else:
            spec = json.loads(result)
    except json.JSONDecodeError as e:
        print(f"[PPT] JSON parse error: {e}")
        send_message(chat_id, '❌ PPT 規格解析失敗')
        return None

    if 'slides' not in spec:
        print(f"[PPT] No slides in spec")
        send_message(chat_id, '❌ PPT 規格無效')
        return None

    send_message(chat_id, '🎨 正在生成 PPT...')

    try:
        # Create PPT using pptx
        prs = Presentation()
        prs.layout = 'LAYOUT_16x9'
        prs.title = spec.get('title', 'AI Report')
        prs.author = spec.get('author', 'Claude AI')

        theme = spec.get('colors', {})
        dark = theme.get('dark', '0F172A')
        card = theme.get('card', '1E293B')

        for slide_spec in spec.get('slides', []):
            slide = prs.slides.add_slide(prs.slide_layouts[6])

            # Background
            bg = slide_spec.get('background', dark)
            if bg.startswith('#') and len(bg) == 7:
                slide.background.fill.solid()
                r = int(bg[1:3], 16)
                g = int(bg[3:5], 16)
                b = int(bg[5:7], 16)
                slide.background.fill.fore_color.rgb = RGBColor(r, g, b)
            else:
                slide.background.fill.solid()
                slide.background.fill.fore_color.rgb = RGBColor(15, 23, 42)

            # Header bar
            if 'header' in slide_spec:
                shape = slide.shapes.add_shape(1, Inches(0), Inches(0), Inches(10), Inches(0.9))
                shape.fill.solid()
                shape.fill.fore_color.rgb = RGBColor(30, 58, 95)
                shape.line.fill.background()
                tf = shape.text_frame
                p = tf.paragraphs[0]
                p.text = slide_spec['header']
                p.font.size = Pt(28)
                p.font.bold = True
                p.font.color.rgb = RGBColor(255, 255, 255)

            # Elements
            for elem in slide_spec.get('elements', []):
                elem_type = elem.get('type')

                if elem_type == 'title':
                    title_box = slide.shapes.add_textbox(
                        Inches(elem.get('x', 0.5)),
                        Inches(elem.get('y', 1.5)),
                        Inches(elem.get('w', 9)),
                        Inches(elem.get('h', 1))
                    )
                    tf = title_box.text_frame
                    p = tf.paragraphs[0]
                    p.text = elem.get('text', '')
                    p.font.size = Pt(elem.get('fontSize', 42))
                    p.font.bold = True

                elif elem_type == 'text':
                    text_box = slide.shapes.add_textbox(
                        Inches(elem.get('x', 0.5)),
                        Inches(elem.get('y', 2)),
                        Inches(elem.get('w', 9)),
                        Inches(elem.get('h', 2))
                    )
                    tf = text_box.text_frame
                    tf.word_wrap = True
                    p = tf.paragraphs[0]
                    p.text = elem.get('text', '')
                    p.font.size = Pt(elem.get('fontSize', 14))

                elif elem_type == 'bullets':
                    content_box = slide.shapes.add_textbox(
                        Inches(elem.get('x', 0.5)),
                        Inches(elem.get('y', 2.5)),
                        Inches(elem.get('w', 9)),
                        Inches(elem.get('h', 3))
                    )
                    tf = content_box.text_frame
                    tf.word_wrap = True
                    for i, item in enumerate(elem.get('items', [])):
                        if i == 0:
                            p = tf.paragraphs[0]
                        else:
                            p = tf.add_paragraph()
                        p.text = f'• {item}'
                        p.font.size = Pt(elem.get('fontSize', 14))

            # Footer
            footer_shape = slide.shapes.add_shape(1, Inches(0), Inches(5.35), Inches(10), Inches(0.275))
            footer_shape.fill.solid()
            footer_shape.fill.fore_color.rgb = RGBColor(59, 130, 246)
            footer_shape.line.fill.background()

        temp_dir = ensure_temp_dir(chat_id)
        output_path = os.path.join(temp_dir, f'presentation_{int(time.time())}.pptx')
        prs.save(output_path)
        print(f"[PPT] Saved to: {output_path}")
        return output_path

    except Exception as e:
        print(f"[PPT] Creation error: {e}")
        import traceback
        traceback.print_exc()
        return None

def create_pdf(content, title='報告'):
    """Create PDF from text content"""
    try:
        pdf = FPDF()
        pdf.add_page()
        pdf.set_auto_page_break(auto=True, margin=15)
        pdf.set_font('Helvetica', 'B', 24)
        pdf.cell(0, 15, title, ln=True, align='C')

        pdf.ln(10)
        pdf.set_font('Helvetica', '', 12)

        lines = content.split('\n')
        for line in lines[:200]:
            pdf.multi_cell(0, 7, line[:120])

        temp_dir = ensure_temp_dir(0)
        output_path = os.path.join(temp_dir, f'{title[:20]}_{int(time.time())}.pdf')
        pdf.output(output_path)
        print(f"[PDF] Saved to: {output_path}")
        return output_path
    except Exception as e:
        print(f"[PDF] Creation error: {e}")
        return None

def parse_command(text):
    text_lower = text.lower().strip()

    skills = {
        'ppt': ['生成ppt', '做ppt', '建立ppt', '製作ppt', '生成報告', '做報告', '建立簡報', '創建簡報'],
        'pdf': ['生成pdf', '做pdf', '建立pdf', '製作pdf'],
        'image': ['生成圖片', '畫圖', '生成圖', '給我圖'],
        'github': ['github ', 'gh ', 'git '],
    }

    for skill_type, keywords in skills.items():
        for kw in keywords:
            if text_lower.startswith(kw):
                return skill_type, text[len(kw):].strip()
            for sep in ['：', ':']:
                if f'{kw}{sep}' in text_lower:
                    return skill_type, text[text.lower().find(sep) + 1:].strip()

    return 'chat', text

def main():
    print('Enhanced Claude Telegram Bot is running!')
    print('Skills: PPT, PDF, Image generation, AI Chat')
    offset = 0

    while True:
        try:
            updates = requests.get(
                f'{TELEGRAM_API}/getUpdates',
                params={'offset': offset, 'timeout': 10},
                timeout=30
            ).json()

            for update in updates.get('result', []):
                offset = update['update_id'] + 1

                if 'message' not in update:
                    continue

                msg = update['message']
                chat_id = msg['chat']['id']
                text = msg.get('text', '').strip()

                if not text:
                    continue

                print(f"Received: {text[:50]}...")

                if text.startswith('/'):
                    if text == '/start':
                        send_message(chat_id, '''👋 *歡迎使用專業版 Claude Bot！*

📑 *PPT報告* - 說「生成ppt：主題」
📄 *PDF報告* - 說「生成pdf：主題」
🖼️ *圖片生成* - 說「生成圖片：描述」
💻 *GitHub* - 說「github：指令」
💬 *AI 聊天* - 直接詢問

可用指令：
/start - 顯示此訊息
/reset - 清除對話歷史

🔧 *GitHub 指令：*
查repo - 查看倉庫資訊
查issues - 查看 Issues
新建issue：標題 - 建立 Issue
查commits - 查看 Commit
新建gist：內容 - 建立 Gist''')
                    elif text == '/reset':
                        conversation_history.pop(chat_id, None)
                        send_message(chat_id, '✅ 已清除對話歷史')
                    continue

                skill_type, content = parse_command(text)

                if skill_type == 'ppt':
                    if not content:
                        send_message(chat_id, '📑 請告訴我您要製作什麼主題的簡報？')
                        continue
                    ppt_path = create_ppt_with_ai(content, chat_id)
                    if ppt_path and os.path.exists(ppt_path):
                        send_file(chat_id, ppt_path, f'📑 {content[:50]}...')
                    else:
                        send_message(chat_id, '❌ PPT 生成失敗')

                elif skill_type == 'pdf':
                    if not content:
                        send_message(chat_id, '📄 請告訴我您要製作什麼主題的PDF？')
                        continue
                    send_message(chat_id, '📄 正在生成 PDF...')
                    result = call_claude(chat_id, f'請為以下主題生成PDF內容大綱：{content}')
                    if result:
                        pdf_path = create_pdf(result, content[:30])
                        if pdf_path:
                            send_file(chat_id, pdf_path, f'📄 {content[:50]}...')
                        else:
                            send_message(chat_id, '❌ PDF 生成失敗')
                    else:
                        send_message(chat_id, '❌ AI 回應失敗')

                elif skill_type == 'image':
                    if not content:
                        send_message(chat_id, '🖼️ 請描述您要生成的圖片。')
                        continue
                    send_message(chat_id, '🎨 正在生成圖片...')
                    image_data = generate_image_gemini(content)
                    if image_data:
                        img_data = base64.b64decode(image_data.split(',')[1])
                        temp_dir = ensure_temp_dir(chat_id)
                        img_path = os.path.join(temp_dir, f'image_{int(time.time())}.png')
                        with open(img_path, 'wb') as f:
                            f.write(img_data)
                        send_photo(chat_id, img_path, f'🖼️ {content[:100]}')
                    else:
                        send_message(chat_id, '❌ 圖片生成失敗')

                elif skill_type == 'github':
                    send_action(chat_id, 'typing')
                    content_lower = content.lower()
                    if '查repo' in content_lower or 'repo info' in content_lower or '倉庫資訊' in content_lower:
                        info = get_repo_info()
                        if info:
                            msg = f'''📦 *Repo: {info.get('full_name', GITHUB_REPO)}*
🌟 Stars: {info.get('stargazers_count', 0)}
🍴 Forks: {info.get('forks_count', 0)}
📝 Issues: {info.get('open_issues_count', 0)}
📖 Language: {info.get('language', 'N/A')}
🔗 {info.get('html_url', '')}'''
                            send_message(chat_id, msg)
                        else:
                            send_message(chat_id, '❌ 無法取得 Repo 資訊')
                    elif '查issues' in content_lower or 'issues' in content_lower:
                        issues = get_issues()
                        if issues:
                            msg = '📋 *Issues:*\n'
                            for issue in issues[:5]:
                                msg += f'• #{issue.get("number")} {issue.get("title")} ({issue.get("state")})\n'
                            send_message(chat_id, msg)
                        else:
                            send_message(chat_id, '❌ 無法取得 Issues')
                    elif '新建issue' in content_lower or 'create issue' in content_lower:
                        parts = content.split(':', 1)
                        if len(parts) > 1:
                            title = parts[1].strip()
                            result = create_issue(title)
                            if result:
                                send_message(chat_id, f'✅ Issue 已建立: {result.get("html_url")}')
                            else:
                                send_message(chat_id, '❌ 建立 Issue 失敗')
                        else:
                            send_message(chat_id, '請輸入標題：新建issue：標題內容')
                    elif '查commits' in content_lower or 'commits' in content_lower:
                        commits = get_commits()
                        if commits:
                            msg = '📝 *最近 Commits:*\n'
                            for commit in commits[:5]:
                                msg += f'• {commit.get("sha", "")[:7]} - {commit.get("commit", {}).get("message", "").split(chr(10))[0]}\n'
                            send_message(chat_id, msg)
                        else:
                            send_message(chat_id, '❌ 無法取得 Commits')
                    elif '新建gist' in content_lower or 'create gist' in content_lower:
                        parts = content.split(':', 1)
                        if len(parts) > 1:
                            result = create_gist(parts[1].strip())
                            if result:
                                send_message(chat_id, f'✅ Gist 已建立: {result.get("html_url")}')
                            else:
                                send_message(chat_id, '❌ 建立 Gist 失敗')
                        else:
                            send_message(chat_id, '請輸入內容：新建gist：內容')
                    else:
                        send_message(chat_id, '''🔧 *GitHub 功能：*
查repo - 查看倉庫資訊
查issues - 查看所有 Issues
新建issue：標題 - 建立新 Issue
查commits - 查看最近 Commit
新建gist：內容 - 建立 Gist''')

                else:
                    send_action(chat_id, 'typing')
                    reply = call_claude(chat_id, text)
                    if reply:
                        send_message(chat_id, reply)
                    else:
                        send_message(chat_id, '❌ AI 服務目前無法回應，請稍後再試')

        except Exception as e:
            print(f'Main loop error: {e}')
            import traceback
            traceback.print_exc()
            time.sleep(5)

if __name__ == '__main__':
    main()