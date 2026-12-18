import PyInstaller.__main__
import shutil
from pathlib import Path

# Копируем модели в папку для сборки
models_src = Path("models")
models_dst = Path("dist/voice_word/models")

print("Копирую модели...")
if models_dst.exists():
    shutil.rmtree(models_dst)
shutil.copytree(models_src, models_dst)

print("Собираю приложение...")
PyInstaller.__main__.run([
    'voice_word.py',
    '--onefile',              # Один .exe файл
    '--windowed',             # Без консоли (убери для отладки)
    '--name=VoiceWord',       # Имя exe
    '--add-data=models;models',  # Включить модели
    '--add-data=config.json;.',  # Включить конфиг
    '--hidden-import=vosk',
    '--hidden-import=sounddevice',
    '--hidden-import=win32com.client',
    '--collect-all=vosk',
])

print("\n✅ Готово! Файл: dist/VoiceWord.exe")