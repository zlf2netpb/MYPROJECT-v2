#!/usr/bin/env python3
"""
Claude Telegram Bot v2.0
File: telegram-bot-v2.py
"""
import sys
import os

print("=" * 60)
print("BOT v2.0 STARTING")
print("File:", os.path.abspath(__file__))
print("Python:", sys.executable)
print("=" * 60)

# ALL imports at top level
import json
import time
import tempfile
import base64
import requests
import io
import threading
from datetime import datetime
import re

# pptx
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor

# fpdf
from fpdf import FPDF

# gtts
from gtts import gTTS

# pandas
import pandas as pd

print("All imports OK!")

TELEGRAM_BOT_TOKEN = '8720190166:AAEN_hvGO5Vpse-HRvCUgb7EzwNYJ9Gp80A'
CLAUDE_API_KEY = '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'
GEMINI_API_KEY = 'AIzaSyB1ftu6jv5NT_Bj7krDyRayfCpfNjFPtLs'
PERPLEXITY_API_KEY = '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'

CLAUDE_API = 'https://api.anthropic.com/v1/messages'
GEMINI_API = 'https://generativelanguage.googleapis.com/v1beta/models/gemini-2.5-flash-image:generateContent'
TELEGRAM_API = f'https://api.telegram.org/bot{TELEGRAM_BOT_TOKEN}'

conversation_history = {}
user_temp_dir = {}

def ensure_temp_dir(user_id):
    if user_id not in user_temp_dir:
        user_temp_dir[user_id] = tempfile.mkdtemp()
    return user_temp_dir[user_id]

def estimate_time(skill_type, content='', file_type=''):
    """Estimate processing time based on task type"""
    if skill_type == 'ppt':
        return "約 30-60 秒（需要生成多頁簡報）"
    elif skill_type == 'pdf':
        return "約 20-40 秒"
    elif skill_type == 'image':
        return "約 15-30 秒"
    elif skill_type == 'search':
        return "約 10-20 秒"
    elif skill_type == 'file':
        if 'pdf' in file_type:
            return "約 30-60 秒（PDF 頁數較多）"
        elif 'excel' in file_type or 'spreadsheet' in file_type:
            return "約 20-45 秒（資料分析）"
        elif 'presentation' in file_type or 'pptx' in file_type:
            return "約 25-50 秒（簡報頁數）"
        elif 'image' in file_type:
            return "約 15-25 秒"
        elif 'audio' in file_type or 'voice' in file_type:
            return "約 20-40 秒（語音轉文字）"
        return "約 30 秒"
    return "約 15-30 秒"

def send_message(chat_id, text):
    try:
        url = f'{TELEGRAM_API}/sendMessage'
        payload = {'chat_id': chat_id, 'text': text, 'parse_mode': 'Markdown'}
        requests.post(url, json=payload, timeout=30)
    except Exception as e:
        print(f"[ERROR] send_message failed: {e}")

def send_file(chat_id, file_path, caption=''):
    try:
        url = f'{TELEGRAM_API}/sendDocument'
        with open(file_path, 'rb') as f:
            files = {'document': f}
            data = {'chat_id': chat_id, 'caption': caption}
            requests.post(url, files=files, data=data, timeout=120)
    except Exception as e:
        print(f"[ERROR] send_file failed: {e}")

def send_photo(chat_id, file_path, caption=''):
    try:
        url = f'{TELEGRAM_API}/sendPhoto'
        with open(file_path, 'rb') as f:
            files = {'photo': f}
            data = {'chat_id': chat_id, 'caption': caption}
            requests.post(url, files=files, data=data, timeout=120)
    except Exception as e:
        print(f"[ERROR] send_photo failed: {e}")

def send_action(chat_id, action):
    try:
        url = f'{TELEGRAM_API}/sendChatAction'
        payload = {'chat_id': chat_id, 'action': action}
        requests.post(url, json=payload, timeout=10)
    except:
        pass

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
            print(f"[ERROR] Claude API error: {response.text}")
            return None

        data = response.json()
        assistant_message = data['content'][0]['text']
        history.append({'role': 'assistant', 'content': assistant_message})

        return assistant_message
    except Exception as e:
        print(f"[ERROR] call_claude failed: {e}")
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
        print(f"[ERROR] generate_image_gemini failed: {e}")
        return None

def search_perplexity(query):
    """Search using Perplexity API for real-time data"""
    try:
        url = "https://api.perplexity.ai/chat/completions"
        payload = {
            "model": "sonar",
            "messages": [
                {"role": "system", "content": "你是一個即時數據查詢助手，請用繁體中文回答用戶的查詢。"},
                {"role": "user", "content": query}
            ]
        }
        response = requests.post(
            url,
            headers={
                "Authorization": f"Bearer {PERPLEXITY_API_KEY}",
                "Content-Type": "application/json"
            },
            json=payload,
            timeout=60
        )

        if not response.ok:
            print(f"[ERROR] Perplexity API error: {response.text}")
            return None

        data = response.json()
        return data.get('choices', [{}])[0].get('message', {}).get('content', '')
    except Exception as e:
        print(f"[ERROR] search_perplexity failed: {e}")
        return None

def download_file(file_id, file_path_local):
    """Download file from Telegram and save locally"""
    try:
        file_info = requests.get(f'{TELEGRAM_API}/getFile', params={'file_id': file_id}, timeout=30).json()
        if 'result' not in file_info:
            return None
        file_obj = file_info['result']
        file_token = file_obj.get('file_path', '')
        if not file_token:
            return None

        download_url = f'https://api.telegram.org/file/bot{TELEGRAM_BOT_TOKEN}/{file_token}'
        response = requests.get(download_url, timeout=120)
        if response.ok:
            with open(file_path_local, 'wb') as f:
                f.write(response.content)
            return file_path_local
        return None
    except Exception as e:
        print(f"[ERROR] download_file failed: {e}")
        return None

def analyze_excel(file_path, user_question=''):
    """Deep analysis of Excel file"""
    try:
        df = pd.read_excel(file_path, sheet_name=None)
        analysis_prompt = '''你是一個專業的Excel數據分析師。請深入分析用戶上傳的Excel文件。

分析要求：
1. 識別所有工作表的名稱和用途
2. 分析每個工作表的數據結構（列名、數據類型、數值範圍）
3. 發現數據中的模式、異常、趨勢
4. 提供統計摘要（總和、平均、標準差、最大最小值）
5. 找出數據之間的關聯性
6. 根據數據提出見解和建議

請用繁體中文输出深入的數據分析報告，包含具體數字和見解。'''

        for sheet_name, sheet_df in df.items():
            analysis_prompt += f'\n\n工作表：{sheet_name}\n'
            analysis_prompt += f'欄位：{list(sheet_df.columns)}\n'
            analysis_prompt += f'資料筆數：{len(sheet_df)}\n'
            analysis_prompt += f'前10筆資料：\n{sheet_df.head(10).to_string()}\n'
            analysis_prompt += f'數值欄位統計：\n{sheet_df.describe().to_string()}\n'

        if user_question:
            analysis_prompt += f'\n用戶問題：{user_question}'

        result = call_claude(None, analysis_prompt, '你是專業的Excel數據分析師，請深入分析數據並提供見解。')
        return result if result else '分析失敗'
    except Exception as e:
        print(f"[ERROR] analyze_excel failed: {e}")
        return f'Excel分析失敗：{str(e)}'

def analyze_pdf(file_path, user_question=''):
    """Deep analysis of PDF file"""
    try:
        import PyPDF2
        with open(file_path, 'rb') as f:
            reader = PyPDF2.PdfReader(f)
            text = ''
            for page in reader.pages[:50]:  # 限制前50頁
                text += page.extract_text() + '\n\n'

        analysis_prompt = f'''你是一個專業的PDF文檔分析師。請深入分析以下PDF內容。

分析要求：
1. 識別文檔主題和目的
2. 擷取關鍵資訊和重點
3. 分析文檔結構和章節
4. 總結核心論點和結論
5. 發現重要的數據、圖表、圖片
6. 根據內容提供見解和建議

文檔內容：
{text[:15000]}'''

        if user_question:
            analysis_prompt += f'\n用戶問題：{user_question}'

        result = call_claude(None, analysis_prompt, '你是專業的PDF分析師，請深入分析文檔並提供見解。')
        return result if result else '分析失敗'
    except Exception as e:
        print(f"[ERROR] analyze_pdf failed: {e}")
        return f'PDF分析失敗：{str(e)}'

def analyze_pptx(file_path, user_question=''):
    """Deep analysis of PPTX file"""
    try:
        prs = Presentation(file_path)
        slides_content = []

        for i, slide in enumerate(prs.slides):
            slide_text = f'=== 投影片 {i+1} ===\n'
            for shape in slide.shapes:
                if hasattr(shape, 'text') and shape.text.strip():
                    slide_text += shape.text.strip() + '\n'
            slides_content.append(slide_text)

        analysis_prompt = '''你是一個專業的簡報分析師。請深入分析以下簡報內容。

分析要求：
1. 識別簡報主題和目的
2. 分析投影片的結構和邏輯
3. 擷取每頁的關鍵資訊
4. 分析設計元素（圖表、圖片、配色）
5. 評估簡報的完整性和專業度
6. 提供改進建議

簡報內容：
''' + '\n\n'.join(slides_content[:30])  # 限制前30頁

        if user_question:
            analysis_prompt += f'\n用戶問題：{user_question}'

        result = call_claude(None, analysis_prompt, '你是專業的簡報分析師，請深入分析並提供見解。')
        return result if result else '分析失敗'
    except Exception as e:
        print(f"[ERROR] analyze_pptx failed: {e}")
        return f'PPT分析失敗：{str(e)}'

def transcribe_audio(file_path):
    """Transcribe audio file to text using Whisper (local, no network needed)"""
    print(f"[VOICE] Starting transcription for {file_path}")
    import os
    print(f"[VOICE] File exists: {os.path.exists(file_path)}, size: {os.path.getsize(file_path) if os.path.exists(file_path) else 'N/A'}")
    try:
        import whisper
        print("[VOICE] Loading whisper model...")
        model = whisper.load_model('base')
        print("[VOICE] Model loaded, starting transcription...")
        result = model.transcribe(file_path, language='zh')
        print(f"[VOICE] Transcription complete")
        text = result['text'].strip()
        if not text:
            return '❌ 語音內容為空，無法辨識'
        return text
    except Exception as e:
        print(f"[ERROR] transcribe_audio failed: {e}")
        import traceback
        traceback.print_exc()
        return f'❌ 語音轉文字失敗：{str(e)}'

def analyze_image(file_path, user_question=''):
    """Analyze image using Gemini vision"""
    try:
        with open(file_path, 'rb') as f:
            img_data = base64.b64encode(f.read()).decode()

        # Determine media type from file extension
        if file_path.lower().endswith('.png'):
            media_type = 'image/png'
        elif file_path.lower().endswith(('.jpg', '.jpeg')):
            media_type = 'image/jpeg'
        elif file_path.lower().endswith('.gif'):
            media_type = 'image/gif'
        else:
            media_type = 'image/png'

        prompt = user_question or '請詳細描述這張圖片的內容，包括文字、圖表、數據等所有資訊，並提供深入的分析和見解。'

        response = requests.post(
            f'{GEMINI_API}?key={GEMINI_API_KEY}',
            headers={'Content-Type': 'application/json'},
            json={
                'contents': [{
                    'parts': [
                        {'text': prompt},
                        {'inlineData': {'mimeType': media_type, 'data': img_data}}
                    ]
                }],
                'generationConfig': {'responseModalities': ['TEXT']}
            },
            timeout=120
        )

        print(f"[IMAGE] Gemini response status: {response.status_code}")
        if response.ok:
            data = response.json()
            if data.get('candidates'):
                for part in data['candidates'][0].get('content', {}).get('parts', []):
                    if 'text' in part:
                        return part['text']
            return '無法分析圖片'
        else:
            print(f"[IMAGE] Gemini API Error: {response.text}")
            return f'圖片分析失敗：{response.status_code}'
    except Exception as e:
        print(f"[ERROR] analyze_image failed: {e}")
        return f'圖片分析失敗：{str(e)}'

def analyze_file(chat_id, file_id, file_name, mime_type):
    """Process uploaded file based on type"""
    temp_dir = ensure_temp_dir(chat_id)
    local_path = os.path.join(temp_dir, f'upload_{int(time.time())}_{file_name}')

    print(f"[FILE] Downloading {file_name} (mime: {mime_type})")
    if not download_file(file_id, local_path):
        print(f"[FILE] Download failed for {file_id}")
        return '❌ 文件下載失敗'

    if not os.path.exists(local_path):
        print(f"[FILE] File not found at {local_path}")
        return '❌ 文件下載失敗'

    file_size = os.path.getsize(local_path)
    print(f"[FILE] Downloaded to {local_path}, size: {file_size}")

    user_question = '請深入分析這個檔案，提供詳細的見解和建議'

    if 'pdf' in mime_type or file_name.endswith('.pdf'):
        send_message(chat_id, '📄 正在深度分析PDF檔案...')
        result = analyze_pdf(local_path, user_question)
    elif 'excel' in mime_type or 'spreadsheet' in mime_type or file_name.endswith(('.xlsx', '.xls')):
        send_message(chat_id, '📊 正在深度分析Excel檔案...')
        result = analyze_excel(local_path, user_question)
    elif 'presentation' in mime_type or 'pptx' in mime_type or file_name.endswith('.pptx'):
        send_message(chat_id, '📑 正在深度分析PPT檔案...')
        result = analyze_pptx(local_path, user_question)
    elif 'image' in mime_type or file_name.endswith(('.png', '.jpg', '.jpeg', '.gif')):
        send_message(chat_id, '🖼️ 正在分析圖片...')
        result = analyze_image(local_path, user_question)
    elif 'audio' in mime_type or 'voice' in mime_type or file_name.endswith(('.mp3', '.m4a', '.wav', '.ogg')):
        send_message(chat_id, '🎤 正在轉換語音為文字...')
        print(f"[VOICE] About to call transcribe_audio for {local_path}")
        text = transcribe_audio(local_path)
        print(f"[VOICE] transcribe_audio returned: {text[:100] if text else 'EMPTY'}")
        if '失敗' in text:
            result = text
        else:
            send_message(chat_id, f'📝 語音內容：\n{text[:500]}')
            print(f"[VOICE] About to call Claude for analysis")
            result = call_claude(chat_id, f'請分析以下語音內容：\n{text}', '你是專業的語音分析師，請深入分析並提供見解。')
            print(f"[VOICE] Claude returned")
    else:
        print(f"[FILE] Unsupported type: {mime_type}, file: {file_name}")
        result = f'❌ 不支援的檔案格式：{mime_type}'

    # 清理
    try:
        os.remove(local_path)
    except:
        pass

    return result

def create_ppt(topic, chat_id):
    """Create PPT from topic"""
    print(f"[PPT] Creating for: {topic}")
    send_action(chat_id, 'typing')
    send_message(chat_id, '📊 收到簡報生成請求，開始製作...')

    system_prompt = '''你是專業簡報設計師，擅長生成圖文並茂的專業簡報。請根據用戶的主題，生成詳細的PPT規格JSON。

格式：
{
  "title": "標題",
  "theme": {"primary": "#1E3A5F", "secondary": "#3B82F6", "accent": "#10B981", "dark": "#0F172A", "card": "#1E293B"},
  "slides": [
    {
      "header": "投影片標題",
      "background": "#0F172A",
      "shapes": [
        {"type": "rect", "x": 0.5, "y": 1.5, "w": 3, "h": 1.2, "fill": "#3B82F6", "text": "文字內容", "textColor": "#FFFFFF", "fontSize": 14, "bold": true},
        {"type": "rect", "x": 4, "y": 1.5, "w": 5.5, "h": 1.2, "fill": "#1E293B", "text": "說明文字", "textColor": "#94A3B8", "fontSize": 12}
      ],
      "charts": [
        {"type": "bar", "x": 0.5, "y": 3, "w": 4.3, "h": 2, "data": [12.5, 12.8, 11.9, 12.3, 13.1, 12.6, 12.4, 12.9, 13.2, 12.7], "color": "#3B82F6", "label": "X-bar 管制圖"}
      ],
      "stats": [
        {"value": "98.5%", "label": "良率", "color": "#3B82F6", "x": 0.5, "y": 4.2, "w": 2.8, "h": 1.2}
      ]
    }
  ]
}

重要要求：
1. 投影片數量：8-12頁
2. 每頁必須包含：標題Header、視覺化元素(shapes/charts/stats)、不能只有純文字
3. 架構圖頁面：使用多層矩形色塊+連接線條展示系統架構
4. 統計圖表頁面：使用barChart元素模擬折線圖/柱狀圖走勢
5. 數據卡片頁面：使用stats陣列展示關鍵數據
6. 流程圖頁面：使用多個rect排列+箭頭線條
7. 至少3頁包含charts或視覺化元素
8. 只回傳JSON，不要任何其他文字'''

    send_message(chat_id, '🔄 正在分析需求並設計專業簡報結構...')

    result = call_claude(chat_id, f'為以下主題創建專業PPT：{topic}', system_prompt)

    if not result:
        send_message(chat_id, '❌ 無法取得AI回應，請稍後再試')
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
        print(f"[PPT] JSON error: {e}")
        send_message(chat_id, '❌ 簡報規格解析失敗')
        return None

    if 'slides' not in spec:
        send_message(chat_id, '❌ 簡報規格無效')
        return None

    send_message(chat_id, '🎨 正在生成簡報，請稍候...')

    try:
        prs = Presentation()
        prs.layout = 'LAYOUT_16x9'
        prs.title = spec.get('title', 'AI Report')

        theme = spec.get('theme', {})
        dark = theme.get('dark', '0F172A')

        for slide_spec in spec.get('slides', []):
            slide = prs.slides.add_slide(prs.slide_layouts[6])

            # Background
            bg = slide_spec.get('background', dark)
            slide.background.fill.solid()
            if bg.startswith('#') and len(bg) == 7:
                r = int(bg[1:3], 16)
                g = int(bg[3:5], 16)
                b = int(bg[5:7], 16)
                slide.background.fill.fore_color.rgb = RGBColor(r, g, b)
            else:
                slide.background.fill.fore_color.rgb = RGBColor(15, 23, 42)

            # Header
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

            # Process shapes
            for shape_spec in slide_spec.get('shapes', []):
                shape_type = shape_spec.get('type', 'rect')
                x = Inches(shape_spec.get('x', 0.5))
                y = Inches(shape_spec.get('y', 1.5))
                w = Inches(shape_spec.get('w', 3))
                h = Inches(shape_spec.get('h', 1))

                fill_color = shape_spec.get('fill', '#1E293B')
                if fill_color.startswith('#') and len(fill_color) == 7:
                    r = int(fill_color[1:3], 16)
                    g = int(fill_color[3:5], 16)
                    b = int(fill_color[5:7], 16)
                    fill_rgb = RGBColor(r, g, b)

                if shape_type == 'rect':
                    shape = slide.shapes.add_shape(1, x, y, w, h)
                    shape.fill.solid()
                    shape.fill.fore_color.rgb = fill_rgb
                    shape.line.fill.background()

                    # Add text if specified
                    if 'text' in shape_spec:
                        tf = shape.text_frame
                        tf.word_wrap = True
                        p = tf.paragraphs[0]
                        p.text = shape_spec.get('text', '')
                        p.font.size = Pt(shape_spec.get('fontSize', 12))
                        p.font.bold = shape_spec.get('bold', False)
                        text_color = shape_spec.get('textColor', '#FFFFFF')
                        if text_color.startswith('#') and len(text_color) == 7:
                            tr = int(text_color[1:3], 16)
                            tg = int(text_color[3:5], 16)
                            tb = int(text_color[5:7], 16)
                            p.font.color.rgb = RGBColor(tr, tg, tb)

            # Process charts (simulated with shapes)
            for chart_spec in slide_spec.get('charts', []):
                chart_type = chart_spec.get('type', 'bar')
                x = Inches(chart_spec.get('x', 0.5))
                y = Inches(chart_spec.get('y', 3))
                w = Inches(chart_spec.get('w', 4))
                h = Inches(chart_spec.get('h', 2))

                # Chart background
                bg_shape = slide.shapes.add_shape(1, x, y, w, h)
                bg_shape.fill.solid()
                bg_shape.fill.fore_color.rgb = RGBColor(30, 41, 59)
                bg_shape.line.color.rgb = RGBColor(51, 65, 85)

                # Chart label
                label = chart_spec.get('label', '')
                if label:
                    lbl_box = slide.shapes.add_textbox(x, y, w, Inches(0.3))
                    tf = lbl_box.text_frame
                    p = tf.paragraphs[0]
                    p.text = label
                    p.font.size = Pt(10)
                    p.font.color.rgb = RGBColor(59, 130, 246)

                # Simulate bar chart with data values
                data = chart_spec.get('data', [])
                color = chart_spec.get('color', '#3B82F6')
                if data and len(data) > 0:
                    if color.startswith('#') and len(color) == 7:
                        cr = int(color[1:3], 16)
                        cg = int(color[3:5], 16)
                        cb = int(color[5:7], 16)
                        chart_color = RGBColor(cr, cg, cb)

                    chart_h = h - Inches(0.5)
                    max_val = max(data) if max(data) > 0 else 1
                    min_val = min(data) if min(data) > 0 else 0
                    range_val = max_val - min_val if max_val != min_val else 1
                    bar_w = w / len(data) * 0.7
                    gap = w / len(data) * 0.3

                    for i, val in enumerate(data):
                        bar_h = Inches(((val - min_val) / range_val) * float(chart_h.inches))
                        bar_x = x + Inches(i * (bar_w.inches + gap.inches) + gap.inches / 2)
                        bar_y = y + chart_h - bar_h

                        bar = slide.shapes.add_shape(1, bar_x, bar_y, Inches(bar_w), bar_h)
                        bar.fill.solid()
                        bar.fill.fore_color.rgb = chart_color
                        bar.line.fill.background()

            # Process stats (data cards)
            for stat_spec in slide_spec.get('stats', []):
                x = Inches(stat_spec.get('x', 0.5))
                y = Inches(stat_spec.get('y', 4))
                w = Inches(stat_spec.get('w', 2.5))
                h = Inches(stat_spec.get('h', 1))

                # Card background
                card = slide.shapes.add_shape(1, x, y, w, h)
                card.fill.solid()
                card.fill.fore_color.rgb = RGBColor(30, 41, 59)
                card.line.fill.background()

                # Color accent bar
                stat_color = stat_spec.get('color', '#3B82F6')
                if stat_color.startswith('#') and len(stat_color) == 7:
                    sr = int(stat_color[1:3], 16)
                    sg = int(stat_color[3:5], 16)
                    sb = int(stat_color[5:7], 16)
                    accent = slide.shapes.add_shape(1, x, y, w, Inches(0.05))
                    accent.fill.solid()
                    accent.fill.fore_color.rgb = RGBColor(sr, sg, sb)
                    accent.line.fill.background()

                # Value text
                val_box = slide.shapes.add_textbox(x, y + Inches(0.15), w, Inches(0.5))
                tf = val_box.text_frame
                p = tf.paragraphs[0]
                p.text = stat_spec.get('value', '')
                p.font.size = Pt(24)
                p.font.bold = True
                p.font.color.rgb = RGBColor(sr, sg, sb) if stat_color.startswith('#') else RGBColor(59, 130, 246)
                p.font.name = 'Arial'

                # Label text
                lbl_box = slide.shapes.add_textbox(x, y + Inches(0.7), w, Inches(0.3))
                tf = lbl_box.text_frame
                p = tf.paragraphs[0]
                p.text = stat_spec.get('label', '')
                p.font.size = Pt(11)
                p.font.color.rgb = RGBColor(148, 163, 184)
                p.font.name = 'Arial'
                p.alignment = 1  # center

            # Legacy elements support (bullets only)
            for elem in slide_spec.get('elements', []):
                if elem.get('type') == 'title':
                    title_box = slide.shapes.add_textbox(
                        Inches(elem.get('x', 0.5)),
                        Inches(elem.get('y', 1.5)),
                        Inches(9), Inches(1))
                    tf = title_box.text_frame
                    p = tf.paragraphs[0]
                    p.text = elem.get('text', '')
                    p.font.size = Pt(elem.get('fontSize', 42))
                    p.font.bold = True
                elif elem.get('type') == 'bullets':
                    content_box = slide.shapes.add_textbox(
                        Inches(elem.get('x', 0.5)),
                        Inches(elem.get('y', 2.5)),
                        Inches(9), Inches(3))
                    tf = content_box.text_frame
                    tf.word_wrap = True
                    for i, item in enumerate(elem.get('items', [])):
                        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
                        p.text = f'• {item}'
                        p.font.size = Pt(14)

            # Footer
            footer = slide.shapes.add_shape(1, Inches(0), Inches(5.35), Inches(10), Inches(0.275))
            footer.fill.solid()
            footer.fill.fore_color.rgb = RGBColor(59, 130, 246)
            footer.line.fill.background()

        temp_dir = ensure_temp_dir(chat_id)
        output_path = os.path.join(temp_dir, f'ppt_{int(time.time())}.pptx')
        prs.save(output_path)
        print(f"[PPT] Saved: {output_path}")
        return output_path

    except Exception as e:
        print(f"[PPT] Creation failed: {e}")
        import traceback
        traceback.print_exc()
        return None

def create_pdf(content, title, chat_id):
    """Create PDF"""
    print(f"[PDF] Creating for: {title}")
    try:
        pdf = FPDF()
        pdf.add_page()
        pdf.set_auto_page_break(auto=True, margin=15)

        # Use Unicode font for Chinese
        unicode_font = '/Library/Fonts/Arial Unicode.ttf'
        font_name = 'ArialUnicode'
        if os.path.exists(unicode_font):
            pdf.add_font('ArialUnicode', '', unicode_font)
        else:
            font_name = 'Helvetica'

        pdf.set_font(font_name, size=24)
        pdf.cell(0, 15, title, new_x='LMARGIN', new_y='NEXT', align='C')
        pdf.ln(10)

        pdf.set_font(font_name, size=12)
        pdf.set_auto_page_break(True, margin=15)
        for line in content.split('\n')[:200]:
            pdf.write(7, line + '\n')

        temp_dir = ensure_temp_dir(chat_id)
        output_path = os.path.join(temp_dir, f'pdf_{int(time.time())}.pdf')
        pdf.output(output_path)
        print(f"[PDF] Saved: {output_path}")
        return output_path
    except Exception as e:
        print(f"[PDF] Creation failed: {e}")
        import traceback
        traceback.print_exc()
        return None

def parse_command(text):
    text = text.lower().strip()
    text_orig = text
    skills = {
        'ppt': ['生成ppt', '做ppt', '建立ppt', '製作ppt', '生成報告', '做報告', '建立簡報', '創建簡報'],
        'pdf': ['生成pdf', '做pdf', '建立pdf', '製作pdf'],
        'image': ['生成圖片', '畫圖', '生成圖', '給我圖'],
        'search': ['查詢', '搜尋', 'search', '查股價', '查股票', '問'],
    }
    for skill_type, keywords in skills.items():
        for kw in keywords:
            if text.startswith(kw):
                return skill_type, text[len(kw):].strip()
            for sep in ['：', ':', ' ']:
                if f'{kw}{sep}' in text:
                    return skill_type, text[text.find(sep) + 1:].strip()

    # Smart detection: check if it's a query for specific info
    query_patterns = [
        # Stock related
        r'.*股[價錢]', r'.*股[票市].*[報價查]', r'\d{4}',  # 4-digit stock code
        # Weather
        r'天氣', r'氣溫', r'下雨',
        # Price/cost
        r'多少錢', r'價格', r'報價', r'售價',
        # News/search
        r'最新', r'最近', r'新聞', r'趨勢', r'行情',
        # Questions
        r'為什麼', r'如何', r'怎麼', r'什麼是', r'誰是',
        # Stock names (common)
        r'台積電', r'台達電', r'聯發科', r'鴻海', r'google', r'apple', r'nvidia', r'輝達', r'美光',
    ]

    for pattern in query_patterns:
        import re
        if re.search(pattern, text_orig, re.IGNORECASE):
            return 'search', text_orig

    return 'chat', text

def main():
    print("BOT v2.0 is running!")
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

                # Handle file uploads
                if 'photo' in msg:
                    photo = msg['photo'][-1]  # Get highest resolution
                    send_action(chat_id, 'typing')
                    send_message(chat_id, f'🖼️ 收到圖片，正在深度分析...\n⏱️ 預計時間：{estimate_time("file", file_type="image")}')
                    start = time.time()
                    result = analyze_file(chat_id, photo['file_id'], 'photo.png', 'image/png')
                    elapsed = time.time() - start
                    if result and not result.startswith('❌'):
                        send_message(chat_id, f'📊 *圖片深度分析結果：*\n\n{result}\n\n⏱️ 耗時：{elapsed:.1f} 秒')
                    else:
                        send_message(chat_id, result or '❌ 分析失敗')
                    continue

                if 'document' in msg:
                    doc = msg['document']
                    file_name = doc.get('file_name', 'file')
                    mime_type = doc.get('mime_type', '')
                    send_action(chat_id, 'typing')
                    send_message(chat_id, f'📎 收到檔案：{file_name}，正在深度分析...\n⏱️ 預計時間：{estimate_time("file", file_type=mime_type)}')
                    start = time.time()
                    result = analyze_file(chat_id, doc['file_id'], file_name, mime_type)
                    elapsed = time.time() - start
                    if result and not result.startswith('❌'):
                        # Split long messages
                        if len(result) > 4000:
                            for i in range(0, len(result), 4000):
                                send_message(chat_id, result[i:i+4000])
                        else:
                            send_message(chat_id, f'📊 *深度分析結果：*\n\n{result}\n\n⏱️ 耗時：{elapsed:.1f} 秒')
                    else:
                        send_message(chat_id, result or '❌ 分析失敗')
                    continue

                if 'voice' in msg:
                    voice = msg['voice']
                    send_action(chat_id, 'typing')
                    send_message(chat_id, f'🎤 收到語音檔，正在轉換並分析...\n⏱️ 預計時間：{estimate_time("file", file_type="audio")}')
                    # Run transcription in background thread to avoid blocking
                    def process_voice():
                        start = time.time()
                        result = analyze_file(chat_id, voice['file_id'], 'voice.ogg', 'audio/ogg')
                        elapsed = time.time() - start
                        if result and not result.startswith('❌'):
                            if len(result) > 4000:
                                for i in range(0, len(result), 4000):
                                    send_message(chat_id, result[i:i+4000])
                            else:
                                send_message(chat_id, f'🎤 *語音分析結果：*\n\n{result}\n\n⏱️ 耗時：{elapsed:.1f} 秒')
                        else:
                            send_message(chat_id, result or '❌ 分析失敗')
                    threading.Thread(target=process_voice, daemon=True).start()
                    continue

                if not text:
                    continue

                print(f"[RECV] {text[:50]}...")

                if text.startswith('/'):
                    if text == '/start':
                        send_message(chat_id, '''🤖 *BOT v2.0 啟動！*

📑 PPT報告 - 「生成ppt：主題」
📄 PDF報告 - 「生成pdf：主題」
🖼️ 圖片生成 - 「生成圖片：描述」
💬 AI聊天 - 直接詢問

指令：/start /reset''')
                    elif text == '/reset':
                        conversation_history.pop(chat_id, None)
                        send_message(chat_id, '✅ 已清除')
                    continue

                skill_type, content = parse_command(text)

                if skill_type == 'ppt':
                    if not content:
                        send_message(chat_id, '📑 請說「生成ppt：主題」')
                        continue
                    send_message(chat_id, f'📑 收到簡報生成請求...\n⏱️ 預計時間：{estimate_time("ppt")}')
                    start = time.time()
                    path = create_ppt(content, chat_id)
                    elapsed = time.time() - start
                    if path:
                        send_file(chat_id, path, f'📑 {content[:50]}')
                        send_message(chat_id, f'✅ 簡報已完成！\n⏱️ 耗時：{elapsed:.1f} 秒')
                    else:
                        send_message(chat_id, '❌ PPT製作失敗')

                elif skill_type == 'pdf':
                    if not content:
                        send_message(chat_id, '📄 請說「生成pdf：主題」')
                        continue
                    send_message(chat_id, f'📄 正在生成PDF...\n⏱️ 預計時間：{estimate_time("pdf")}')
                    start = time.time()
                    result = call_claude(chat_id, f'為「{content}」生成內容大綱')
                    if result:
                        path = create_pdf(result, content, chat_id)
                        elapsed = time.time() - start
                        if path:
                            send_file(chat_id, path, f'📄 {content[:50]}')
                            send_message(chat_id, f'✅ PDF已完成！\n⏱️ 耗時：{elapsed:.1f} 秒')
                        else:
                            send_message(chat_id, '❌ PDF製作失敗')
                    else:
                        send_message(chat_id, '❌ AI回應失敗')

                elif skill_type == 'image':
                    if not content:
                        send_message(chat_id, '🖼️ 請說「生成圖片：描述」')
                        continue
                    send_message(chat_id, f'🖼️ 正在生成圖片...\n⏱️ 預計時間：{estimate_time("image")}')
                    start = time.time()
                    image_data = generate_image_gemini(content)
                    if image_data:
                        img_data = base64.b64decode(image_data.split(',')[1])
                        img_path = os.path.join(ensure_temp_dir(chat_id), f'img_{int(time.time())}.png')
                        with open(img_path, 'wb') as f:
                            f.write(img_data)
                        elapsed = time.time() - start
                        send_photo(chat_id, img_path, f'🖼️ {content[:100]}')
                        send_message(chat_id, f'✅ 圖片已生成！\n⏱️ 耗時：{elapsed:.1f} 秒')
                    else:
                        send_message(chat_id, '❌ 圖片生成失敗')

                elif skill_type == 'search':
                    if not content:
                        send_message(chat_id, '🔍 請說「查詢：問題」')
                        continue
                    send_action(chat_id, 'typing')
                    send_message(chat_id, f'🔍 正在查詢：{content[:50]}...\n⏱️ 預計時間：{estimate_time("search")}')
                    start = time.time()
                    result = search_perplexity(content)
                    elapsed = time.time() - start
                    if result:
                        send_message(chat_id, f'{result}\n\n⏱️ 查詢耗時：{elapsed:.1f} 秒')
                    else:
                        send_message(chat_id, '❌ 查詢失敗，請稍後再試')

                else:
                    send_action(chat_id, 'typing')
                    send_message(chat_id, f'💬 收到訊息，正在處理...\n⏱️ 預計時間：{estimate_time("chat")}')
                    start = time.time()
                    reply = call_claude(chat_id, text)
                    elapsed = time.time() - start
                    if reply:
                        send_message(chat_id, f'{reply}\n\n⏱️ 處理耗時：{elapsed:.1f} 秒')
                    else:
                        send_message(chat_id, '❌ AI 服務目前無法回應，請稍後再試')

        except Exception as e:
            print(f"[ERROR] Main loop: {e}")
            time.sleep(5)

if __name__ == '__main__':
    main()