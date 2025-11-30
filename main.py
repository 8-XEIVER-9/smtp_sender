import pandas as pd
import smtplib
import os
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.base import MIMEBase
from email import encoders
from dotenv import load_dotenv

# Загружаем переменные из .env файла
load_dotenv()

# Настройки
SMTP_SERVER = "smtp.yandex.ru"
SMTP_PORT = 587
EMAIL = os.getenv('SMTP_EMAIL')
PASSWORD = os.getenv('SMTP_PASSWORD')
EXCEL_PATH = "emails.xlsx"
ATTACHMENT_PATH = "NO_FLAG.png"  # Ваш файл для прикрепления

# Заготовленное сообщение
MESSAGE_TEMPLATE = """
Уважаемые коллеги!

Это тестовое письмо для школ.

С уважением,
[Ваше имя]
"""

def attach_file(msg, file_path):
    """Прикрепляет файл к сообщению"""
    try:
        with open(file_path, "rb") as file:
            part = MIMEBase('application', 'octet-stream')
            part.set_payload(file.read())
        
        encoders.encode_base64(part)
        filename = os.path.basename(file_path)
        part.add_header(
            'Content-Disposition',
            f'attachment; filename="{filename}"'
        )
        msg.attach(part)
        print(f"✅ Файл {filename} прикреплен к письму")
        return True
    except Exception as e:
        print(f"❌ Ошибка прикрепления файла {file_path}: {e}")
        return False

def send_emails():
    # Диагностика
    print(f"Email: {EMAIL}")
    print(f"Password: {'*' * len(PASSWORD) if PASSWORD else 'None'}")
    
    # Проверяем наличие учетных данных
    if not EMAIL or not PASSWORD:
        print("❌ Ошибка: Не заданы SMTP_EMAIL или SMTP_PASSWORD")
        return

    # Проверяем наличие Excel файла
    if not os.path.exists(EXCEL_PATH):
        print(f"❌ Файл {EXCEL_PATH} не найден!")
        return

    # Проверяем наличие файла для прикрепления
    attachment_exists = os.path.exists(ATTACHMENT_PATH)
    if not attachment_exists:
        print(f"⚠️ Файл для прикрепления {ATTACHMENT_PATH} не найден")
        print("📝 Письма будут отправлены без вложения")
    else:
        print(f"✅ Файл для прикрепления {ATTACHMENT_PATH} найден")

    # Чтение Excel-файла
    try:
        df = pd.read_excel(EXCEL_PATH)
        emails = df['email'].dropna().tolist()
        print(f"✅ Найдено {len(emails)} email адресов")
    except Exception as e:
        print(f"❌ Ошибка чтения Excel файла: {e}")
        return

    # Создание SMTP-сессии
    try:
        server = smtplib.SMTP(SMTP_SERVER, SMTP_PORT)
        server.starttls()
        server.login(EMAIL, PASSWORD)
        print("✅ Успешное подключение к SMTP серверу")
    except Exception as e:
        print(f"❌ Ошибка подключения к SMTP: {e}")
        return

    # Отправка писем
    success_count = 0
    error_count = 0
    
    for to_email in emails:
        try:
            # Создание сообщения
            msg = MIMEMultipart()
            msg['From'] = EMAIL
            msg['To'] = to_email
            msg['Subject'] = "Информация для школы"

            # Добавление текста сообщения
            msg.attach(MIMEText(MESSAGE_TEMPLATE, 'plain', 'utf-8'))

            # Прикрепление файла если он существует
            if attachment_exists:
                attach_file(msg, ATTACHMENT_PATH)

            # Отправка письма
            server.send_message(msg)
            success_count += 1
            print(f"✅ Письмо с вложением отправлено на {to_email}")

        except Exception as e:
            error_count += 1
            print(f"❌ Ошибка отправки на {to_email}: {str(e)}")

    server.quit()
    print(f"\n📊 Отчет:")
    print(f"✅ Успешно отправлено: {success_count}")
    print(f"❌ Ошибок: {error_count}")

if __name__ == "__main__":
    print("🚀 Запуск SMTP рассылки для школ")
    send_emails()