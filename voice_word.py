import json
import re
import queue
import numpy as np
import os
import sys
from pathlib import Path
import requests
import sounddevice as sd
import win32com.client
from vosk import Model, KaldiRecognizer
import urllib.request
import zipfile
from pathlib import Path

def get_app_dir():
    """Папка рядом с exe (для данных пользователя)."""
    if hasattr(sys, '_MEIPASS'):
        return Path(sys.executable).parent
    return Path(__file__).parent

def get_resource_path(relative_path):
    """Только для встроенных ресурсов (если нужны)."""
    if hasattr(sys, '_MEIPASS'):
        return Path(sys._MEIPASS) / relative_path
    return Path(__file__).parent / relative_path

def load_config():
    config_path = get_app_dir() / "config.json"
    if config_path.exists():
        with open(config_path, 'r', encoding='utf-8') as f:
            return json.load(f)
    return {"model": "", "wake_words": ["джарвис", "запиши"], "stop_words": ["стоп", "хватит", "конец"]}

def save_config(config):
    config_path = get_app_dir() / "config.json"
    with open(config_path, 'w', encoding='utf-8') as f:
        json.dump(config, f, ensure_ascii=False, indent=2)

# === МОДЕЛИ НА GOOGLE DRIVE ===
MODELS = {
    "vosk-model-small-ru-0.22": {
        "name": "Легкая (~50 МБ)",
        "file_id": "14TgdA_GSlGYruOba0vakWj5xGsjccdSR",  # ← Замени на свой ID
        "size_mb": 50
    },
    "vosk-model-ru-0.42": {
        "name": "Большая (~1.8 ГБ)",
        "file_id": "1AyOHg0kW6XyVRyDYVWsriAhV38JE4rfF",  # ← Замени на свой ID
        "size_mb": 1800
    }
}

def download_from_gdrive(file_id, output_path):
    """Скачивает файл с Google Drive, обходя confirm-страницу."""
    session = requests.Session()
    
    # Первый запрос — получаем confirm-токен
    url = f"https://drive.google.com/uc?export=download&id={file_id}"
    response = session.get(url, stream=True)
    
    # Парсим confirm-токен из HTML
    token = None
    for key, value in response.cookies.items():
        if key.startswith("download_warning"):
            token = value
            break
    
    if token:
        url = f"{url}&confirm={token}"
        response = session.get(url, stream=True)
    
    # Скачиваем с прогрессом
    total_size = int(response.headers.get('content-length', 0))
    downloaded = 0
    
    print(f"Скачиваю...")
    with open(output_path, 'wb') as f:
        for chunk in response.iter_content(chunk_size=8192):
            if chunk:
                f.write(chunk)
                downloaded += len(chunk)
                if total_size > 0:
                    percent = int(100 * downloaded / total_size)
                    print(f"\r  {percent}% ({downloaded // 1024 // 1024} МБ / {total_size // 1024 // 1024} МБ)", end='')
    
    print(f"\n✅ Скачано: {output_path}")


def download_model(model_name):
    """Скачивает и распаковывает модель."""
    model_info = MODELS[model_name]
    # ВАЖНО: get_app_dir(), а не get_resource_path()!
    models_dir = get_app_dir() / "models"
    models_dir.mkdir(exist_ok=True)
    
    zip_path = models_dir / f"{model_name}.zip"
    extract_path = models_dir / model_name
    
    if extract_path.exists():
        print(f"Модель {model_name} уже загружена.")
        return
    
    print(f"\nМодель: {model_info['name']}")
    print(f"Размер: ~{model_info['size_mb']} МБ")
    print("Это может занять несколько минут...\n")
    
    download_from_gdrive(model_info['file_id'], zip_path)
    
    # Проверка: если файл меньше 1 МБ — это не zip, а HTML-ошибка
    if zip_path.stat().st_size < 1_000_000:
        print(f"❌ Ошибка скачивания. Файл слишком мал ({zip_path.stat().st_size} байт).")
        print("Проверь, что файлы на Google Drive доступны по ссылке 'Все, у кого есть ссылка'.")
        zip_path.unlink()
        input("Нажмите Enter для выхода...")
        sys.exit(1)
    
    print("Распаковываю...")
    with zipfile.ZipFile(zip_path, 'r') as zip_ref:
        zip_ref.extractall(models_dir)
    
    zip_path.unlink()
    print(f"✅ Модель {model_name} готова!\n")

def select_model():
    """Интерактивный выбор модели"""
    print("\nДоступные модели:")
    model_names = list(MODELS.keys())
    for i, (name, info) in enumerate(MODELS.items(), 1):
        print(f"  {i}. {name} — {info['name']}")
    
    while True:
        try:
            choice = int(input(f"\nВыбери модель (1-{len(model_names)}): "))
            if 1 <= choice <= len(model_names):
                return model_names[choice - 1]
        except (ValueError, KeyboardInterrupt):
            pass
        print("Некорректный выбор.")

# === ЗАГРУЗКА КОНФИГА ===
CONFIG = load_config()
MODEL_NAME = CONFIG.get("model")

if not MODEL_NAME:
    MODEL_NAME = select_model()
    CONFIG["model"] = MODEL_NAME
    save_config(CONFIG)

MODEL_PATH = get_app_dir() / "models" / MODEL_NAME

# Скачиваем модель, если её нет
if not MODEL_PATH.exists():
    download_model(MODEL_NAME)

SAMPLE_RATE = 16000
WAKE_WORDS = CONFIG.get("wake_words", ["джарвис", "запиши"])
STOP_WORDS = CONFIG.get("stop_words", ["стоп", "хватит", "конец"])

COMMANDS = [
    (r"нов(?:ый|ое|ая|ые|ого|ому)\s+абзац",                     "new_paragraph"),
    (r"нов(?:ый|ое|ая|ые|ого|ому)\s+строк(?:а|у|и)",           "new_line"),
    (r"нов(?:ый|ое|ая|ые|ого|ому)\s+страниц(?:а|у|ы)",         "new_page"),
]


class WordController:
    def __init__(self):
        self.word = win32com.client.gencache.EnsureDispatch("Word.Application")
        self.word.Visible = True
        try:
            self.doc = self.word.ActiveDocument
        except Exception:
            self.doc = self.word.Documents.Add()
        self.selection = self.word.Selection

    def execute(self, action: str):
        if action == "new_line":
            self.selection.TypeText("\n")
        elif action == "new_paragraph":
            self.selection.TypeParagraph()
        elif action == "new_page":
            self.selection.InsertBreak(7)  # wdPageBreak = 7


def parse_command(text: str) -> tuple[str | None, str]:
    """Ищет команду в тексте. Возвращает (действие, остаток текста)."""
    for pattern, action in COMMANDS:
        match = re.search(pattern, text, re.IGNORECASE)
        if match:
            cleaned = (text[:match.start()] + " " + text[match.end():]).strip()
            return action, cleaned
    return None, text


def process_and_type(text: str, word: WordController):
    """Разбивает текст на куски: команда → текст → команда → текст..."""
    if not text:
        return

    action, remainder = parse_command(text)

    if action:
        word.execute(action)
        print(f"  → Команда: {action}")
        if remainder:
            process_and_type(remainder, word)
    else:
        word.selection.TypeText(text + " ")
        print(f"  → Текст: {text}")


def main():
    print("Загружаю модель Vosk (большая, может занять 10-20 сек)...")
    model = Model(MODEL_PATH)
    rec = KaldiRecognizer(model, SAMPLE_RATE)
    print("Модель загружена.\n")

    word = WordController()

    # Очередь: callback кладёт сюда текст, главный поток обрабатывает
    text_queue = queue.Queue()

    def audio_callback(indata, frames, time_info, status):
        if rec.AcceptWaveform(indata.tobytes()):
            result = json.loads(rec.Result())
            text = result.get("text", "").strip()
            if text:
                text_queue.put(text)

    stream = sd.InputStream(
        samplerate=SAMPLE_RATE,
        channels=1,
        dtype="int16",
        callback=audio_callback
    )
    stream.start()

    print("=" * 50)
    print(f"Слова активации: {', '.join(WAKE_WORDS)}")
    print(f"Для остановки:   {', '.join(STOP_WORDS)}")
    print("Ctrl+C для выхода.")
    print("=" * 50)

    state = "IDLE"

    try:
        while True:
            text = text_queue.get()
            text_lower = text.lower()

            if state == "IDLE":
                for wake in WAKE_WORDS:
                    if wake in text_lower:
                        print(f"\n[АКТИВАЦИЯ] '{text}'")
                        state = "RECORDING"
                        remainder = text_lower.replace(wake, "", 1).strip()
                        if remainder:
                            process_and_type(remainder, word)
                        break
                else:
                    print(f"[Игнор] {text}")

            elif state == "RECORDING":
                for stop in STOP_WORDS:
                    if stop in text_lower:
                        print(f"\n[ОСТАНОВКА] '{text}'")
                        remainder = text_lower.replace(stop, "", 1).strip()
                        if remainder:
                            process_and_type(remainder, word)
                        state = "IDLE"
                        print("\n[ОЖИДАНИЕ] Скажи слово активации...")
                        break
                else:
                    print(f"[Запись] {text}")
                    # Команды выполняются СРАЗУ, не ждут "стоп"
                    process_and_type(text, word)

    except KeyboardInterrupt:
        print("\nВыход.")
    finally:
        stream.stop()
        stream.close()


if __name__ == "__main__":
    main()