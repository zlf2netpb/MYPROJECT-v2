#!/usr/bin/env python3
import requests
import sys

TELEGRAM_BOT_TOKEN = 'YOUR_TELEGRAM_BOT_TOKEN'
CLAUDE_API_KEY = 'YOUR_CLAUDE_API_KEY'

CLAUDE_API = 'https://api.anthropic.com/v1/messages'

conversation_history = {}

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
            return None

        data = response.json()
        return data['content'][0]['text']
    except:
        return None

def chat(user_id, message, system_prompt=''):
    result = call_claude(user_id, message, system_prompt)
    return result if result else 'ERROR:AI_FAILED'

if __name__ == '__main__':
    if len(sys.argv) < 2:
        print('Usage: python claude_api.py <command> [args]')
        sys.exit(1)

    cmd = sys.argv[1]

    if cmd == 'chat':
        user_id = int(sys.argv[2])
        message = sys.argv[3] if len(sys.argv) > 3 else ''
        system = ''
        # Handle --system flag
        args_start = 4
        if len(sys.argv) > 4 and sys.argv[4] == '--system':
            system = sys.argv[5] if len(sys.argv) > 5 else ''
            args_start = 6

        result = chat(user_id, message, system)
        print(result)

    else:
        print('ERROR:UNKNOWN_COMMAND')