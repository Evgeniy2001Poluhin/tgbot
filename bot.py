import os
import json
import telebot
import pandas as pd
from datetime import datetime
import traceback

# --- КОНФИГУРАЦИЯ ---
TOKEN = "8547938812:AAFYiuWJQKvaBpMBUWCei1qilTJluasTtMU"
bot = telebot.TeleBot(TOKEN, threaded=False) # Отключаем потоки для стабильности на Mac
LIMIT_TEXT_OUTPUT = 50

def parse_chat_history(file_path):
    with open(file_path, 'r', encoding='utf-8') as f:
        data = json.load(f)
    
    messages = data.get('messages', [])
    if not messages and 'chats' in data:
        messages = data['chats']['list'][0].get('messages', [])

    participants = {}
    mentions_list = []
    
    for msg in messages:
        if msg.get('type') == 'message':
            u_id = msg.get('from_id')
            u_name = msg.get('from')
            # Условие: отсутствие дублей и игнор удаленных аккаунтов
            if u_id and u_name and u_name != "Deleted Account":
                clean_id = str(u_id).replace('user', '')
                if clean_id not in participants:
                    participants[clean_id] = {
                        'id': clean_id,
                        'username': msg.get('from', ''),
                        'full_name': msg.get('from', ''),
                        'bio': ''
                    }
        
        # Условие: упоминания извлекаются отдельно
        if 'text_entities' in msg:
            for entity in msg['text_entities']:
                if entity.get('type') == 'mention':
                    mentions_list.append({'mention': entity.get('text', ''), 'date': msg.get('date', '')})
    
    df_p = pd.DataFrame(participants.values())
    df_m = pd.DataFrame(mentions_list).drop_duplicates(subset=['mention']) if mentions_list else pd.DataFrame()
    return df_p, df_m

@bot.message_handler(commands=['start'])
def send_welcome(message):
    bot.reply_to(message, "✅ Бот на связи! Отправь мне файл result.json из экспорта чата.")

@bot.message_handler(content_types=['document', 'text'])
def handle_all(message):
    if message.content_type == 'text':
        bot.reply_to(message, f"Я вижу твой текст: {message.text}. Но для работы мне нужен ФАЙЛ .json")
        return

    temp_filename = f"temp_{message.chat.id}.json"
    try:
        bot.reply_to(message, "⏳ Файл получен, обрабатываю...")
        file_info = bot.get_file(message.document.file_id)
        downloaded_file = bot.download_file(file_info.file_path)
        
        with open(temp_filename, 'wb') as f:
            f.write(downloaded_file)

        df_users, df_mentions = parse_chat_history(temp_filename)
        count = len(df_users)

        if count < LIMIT_TEXT_OUTPUT:
            # Выдача списком, если < 50
            names = "\n".join(df_users['full_name'].astype(str).tolist())
            bot.send_message(message.chat.id, f"👤 Найдено участников: {count}\n\n{names}")
        else:
            # Выдача Excel, если > 50
            excel_name = f"export_{message.chat.id}.xlsx"
            with pd.ExcelWriter(excel_name, engine='openpyxl') as writer:
                df_users.to_excel(writer, sheet_name='Participants', index=False)
                df_mentions.to_excel(writer, sheet_name='Mentions', index=False)
            
            with open(excel_name, 'rb') as f:
                bot.send_document(message.chat.id, f, caption=f"📊 Готово! Найдено: {count}")
            os.remove(excel_name)
            
    except Exception as e:
        bot.reply_to(message, f"❌ Ошибка: {str(e)}")
    finally:
        # Условие: файлы не хранятся на сервере
        if os.path.exists(temp_filename):
            os.remove(temp_filename)

if __name__ == '__main__':
    print(">>> БОТ ЗАПУЩЕН <<<")
    bot.polling(none_stop=True, interval=0, timeout=20)
