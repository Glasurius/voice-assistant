import os
import time
import json
import queue
import threading
import random
import subprocess
import sounddevice as sd
from vosk import Model, KaldiRecognizer
import customtkinter as ctk
from tkinter import scrolledtext
import sys
import pyttsx3
import requests

# Иконка в трее
try:
    import pystray
    from PIL import Image
    from pystray import MenuItem as item
    TRAY_AVAILABLE = True
except:
    TRAY_AVAILABLE = False

# Для чтения ярлыков
try:
    import win32com.client
    WIN32_AVAILABLE = True
except:
    WIN32_AVAILABLE = False

ctk.set_appearance_mode("dark")
ctk.set_default_color_theme("blue")

# === ПУТИ К ФАЙЛАМ ===
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
CONFIG_FILE = os.path.join(BASE_DIR, "config.json")
MODEL_PATH = os.path.join(BASE_DIR, "vosk-model")
NIRCMD = os.path.join(BASE_DIR, "nircmd.exe")

# Загружаем конфиг
def load_config():
    default_config = {
        "yandex_browser": "",
        "notes_file": "заметки.txt",
        "games_db_file": "games_db.json",
        "weather_api_key": "",
        "voice_rate": 180,
        "voice_volume": 1.0,
        "startup_minimized": False
    }
    
    if os.path.exists(CONFIG_FILE):
        try:
            with open(CONFIG_FILE, 'r', encoding='utf-8') as f:
                config = json.load(f)
                # Добавляем недостающие поля
                for key, value in default_config.items():
                    if key not in config:
                        config[key] = value
                return config
        except:
            pass
    
    # Создаём конфиг по умолчанию
    with open(CONFIG_FILE, 'w', encoding='utf-8') as f:
        json.dump(default_config, f, ensure_ascii=False, indent=4)
    
    return default_config

CONFIG = load_config()

YANDEX_BROWSER = CONFIG.get("yandex_browser", "")
NOTES_FILE = os.path.join(BASE_DIR, CONFIG.get("notes_file", "заметки.txt"))
GAMES_DB_FILE = os.path.join(BASE_DIR, CONFIG.get("games_db_file", "games_db.json"))
WEATHER_API_KEY = CONFIG.get("weather_api_key", "")

class VoiceAssistantGUI:
    def __init__(self):
        self.root = ctk.CTk()
        self.root.title("Голосовой ассистент")
        self.root.geometry("650x700")
        self.root.resizable(False, False)

        self.init_voice()
        self.games_db = {}
        self.load_or_scan_games()

        self.running = True
        self.cancel_flag = False
        self.countdown_active = False
        self.recognizer = None
        self.audio_queue = None
        self.listening = True
        self.voice_enabled = True
        self.dnd_mode = False
        self.tray_icon = None

        self.jokes = [
            "Почему программисты путают Хэллоуин и Рождество? Потому что 31 Oct = 25 Dec!",
            "Сколько программистов нужно, чтобы заменить лампочку? Ни одного, это аппаратная проблема.",
            "Чем отличается хакер от обычного пользователя? Хакер знает пароль root.",
            "Почему программисты не любят природу? Слишком много багов.",
            "Что говорит программист, когда видит проблему в коде? Это не баг, а фича!"
        ]

        self.setup_ui()
        self.root.after(100, self.init_assistant)
        self.root.protocol("WM_DELETE_WINDOW", self.on_closing)

    def init_voice(self):
        try:
            self.engine = pyttsx3.init()
            self.engine.setProperty('rate', CONFIG.get('voice_rate', 180))
            self.engine.setProperty('volume', CONFIG.get('voice_volume', 1.0))
            voices = self.engine.getProperty('voices')
            for voice in voices:
                if 'russian' in voice.name.lower() or 'irina' in voice.name.lower():
                    self.engine.setProperty('voice', voice.id)
                    break
        except:
            self.engine = None

    def get_shortcut_target(self, lnk_path):
        if not WIN32_AVAILABLE:
            return None
        try:
            shell = win32com.client.Dispatch("WScript.Shell")
            shortcut = shell.CreateShortCut(lnk_path)
            return shortcut.targetpath
        except:
            return None

    def load_or_scan_games(self):
        if os.path.exists(GAMES_DB_FILE):
            try:
                with open(GAMES_DB_FILE, 'r', encoding='utf-8') as f:
                    self.games_db = json.load(f)
                print(f"✅ Загружено {len(self.games_db)} игр из базы")
            except:
                self.scan_for_games()
        else:
            self.scan_for_games()

    def scan_for_games(self):
        print("🔍 Сканирование игр...")
        self.games_db = {}
        
        desktop = os.path.expanduser(r"~\Desktop")
        steam_games_count = 0
        desktop_games_count = 0
        
        # === STEAM ===
        print("\n📁 Сканирование Steam...")
        
        steam_paths = []
        
        default_steam = r"C:\Program Files (x86)\Steam\steamapps\common"
        if os.path.exists(default_steam):
            steam_paths.append(default_steam)
        
        library_file = r"C:\Program Files (x86)\Steam\steamapps\libraryfolders.vdf"
        if os.path.exists(library_file):
            try:
                with open(library_file, 'r', encoding='utf-8') as f:
                    content = f.read()
                    import re
                    paths = re.findall(r'"path"\s*"([^"]+)"', content)
                    for path in paths:
                        steam_common = os.path.join(path, "steamapps", "common")
                        if os.path.exists(steam_common) and steam_common not in steam_paths:
                            steam_paths.append(steam_common)
                            print(f"  📁 Steam библиотека: {steam_common}")
            except Exception as e:
                print(f"  ⚠️ Ошибка libraryfolders.vdf: {e}")
        
        for steam_path in steam_paths:
            try:
                for game_folder in os.listdir(steam_path):
                    game_path = os.path.join(steam_path, game_folder)
                    if os.path.isdir(game_path):
                        try:
                            for file in os.listdir(game_path):
                                if file.lower().endswith('.exe'):
                                    if any(x in file.lower() for x in ['setup', 'install', 'redist', 'uninstall']):
                                        continue
                                    exe_path = os.path.join(game_path, file)
                                    self.games_db[game_folder.lower()] = exe_path
                                    steam_games_count += 1
                                    print(f"  ✅ Steam: {game_folder}")
                                    break
                        except:
                            pass
            except Exception as e:
                print(f"  ⚠️ Ошибка {steam_path}: {e}")
        
        print(f"  🎮 Steam игр: {steam_games_count}")
        
        # === DESKTOP ===
        print("\n📁 Сканирование рабочего стола...")
        
        if os.path.exists(desktop):
            try:
                for item in os.listdir(desktop):
                    item_path = os.path.join(desktop, item)
                    
                    if item.lower().endswith('.lnk'):
                        target = self.get_shortcut_target(item_path)
                        if target and os.path.exists(target):
                            game_name = os.path.splitext(item)[0]
                            if any(x in game_name.lower() for x in ['chrome', 'yandex', 'steam', 'discord', 'telegram']):
                                continue
                            if game_name.lower() not in self.games_db:
                                self.games_db[game_name.lower()] = target
                                desktop_games_count += 1
                                print(f"  ✅ Desktop: {game_name}")
                    
                    elif item.lower().endswith('.exe'):
                        game_name = os.path.splitext(item)[0]
                        if any(x in game_name.lower() for x in ['uninstall', 'setup']):
                            continue
                        if game_name.lower() not in self.games_db:
                            self.games_db[game_name.lower()] = item_path
                            desktop_games_count += 1
                            print(f"  ✅ Desktop: {game_name}")
                    
                    elif os.path.isdir(item_path):
                        try:
                            for subitem in os.listdir(item_path):
                                subpath = os.path.join(item_path, subitem)
                                
                                if subitem.lower().endswith('.lnk'):
                                    target = self.get_shortcut_target(subpath)
                                    if target and os.path.exists(target):
                                        game_name = os.path.splitext(subitem)[0]
                                        if any(x in game_name.lower() for x in ['chrome', 'yandex', 'steam', 'discord']):
                                            continue
                                        if game_name.lower() not in self.games_db:
                                            self.games_db[game_name.lower()] = target
                                            desktop_games_count += 1
                                            print(f"  ✅ Папка/{game_name}")
                                
                                elif subitem.lower().endswith('.exe'):
                                    game_name = os.path.splitext(subitem)[0]
                                    if any(x in game_name.lower() for x in ['uninstall', 'setup']):
                                        continue
                                    if game_name.lower() not in self.games_db:
                                        self.games_db[game_name.lower()] = subpath
                                        desktop_games_count += 1
                                        print(f"  ✅ Папка/{game_name}")
                        except Exception as e:
                            print(f"  ⚠️ Ошибка папки {item}: {e}")
            except Exception as e:
                print(f"  ⚠️ Ошибка Desktop: {e}")
            
            print(f"  🎮 Игр на Desktop: {desktop_games_count}")
        
        total = len(self.games_db)
        print(f"\n✅ ВСЕГО найдено: {total} игр")
        print(f"   • Steam: {steam_games_count}")
        print(f"   • Desktop: {desktop_games_count}")
        
        try:
            with open(GAMES_DB_FILE, 'w', encoding='utf-8') as f:
                json.dump(self.games_db, f, ensure_ascii=False, indent=2)
            print(f"💾 База сохранена")
        except Exception as e:
            print(f"⚠️ Ошибка сохранения: {e}")

    def set_volume_nircmd(self, percent):
        try:
            percent = max(0, min(100, percent))
            subprocess.run([NIRCMD, "setsysvolume", str(percent * 655)], 
                          shell=True, capture_output=True)
            return True
        except:
            return False

    def mute_volume_nircmd(self, action):
        try:
            subprocess.run([NIRCMD, "mutesysvolume", action], 
                          shell=True, capture_output=True)
            return True
        except:
            return False

    def get_weather(self, city="Москва"):
        if not WEATHER_API_KEY:
            return "API ключ не установлен. Добавьте его в config.json"
        try:
            url = f"http://api.openweathermap.org/data/2.5/weather?q={city}&appid={WEATHER_API_KEY}&units=metric&lang=ru"
            response = requests.get(url, timeout=5)
            data = response.json()
            if data.get('cod') == 200:
                temp = data['main']['temp']
                desc = data['weather'][0]['description']
                return f"В {city} {temp}°, {desc}"
            else:
                return "Не удалось получить погоду"
        except:
            return "Ошибка подключения"

    def ask_ai(self, question):
        answers = {
            "как дела": "У меня всё отлично! Спасибо что спросил!",
            "кто ты": "Я голосовой ассистент на Python с открытым кодом!",
            "что ты умеешь": "Я умею управлять компьютером, показывать погоду, запускать игры и многое другое!",
            "сколько будет 2 плюс 2": "Четыре!",
        }
        question_lower = question.lower()
        for key, value in answers.items():
            if key in question_lower:
                return value
        return "Пока не знаю ответа на этот вопрос, но я учусь!"

    def speak(self, text):
        if not self.voice_enabled or not self.engine or self.dnd_mode:
            return
        def _speak():
            try:
                self.engine.say(text)
                self.engine.runAndWait()
            except:
                pass
        threading.Thread(target=_speak, daemon=False).start()

    def create_tray_icon(self):
        if not TRAY_AVAILABLE:
            return
        try:
            from PIL import Image
            img = Image.new('RGB', (64, 64), color='blue')
            
            menu = pystray.Menu(
                item('Показать', lambda: self.root.after(0, self.show_window)),
                item('Остановить', lambda: self.root.after(0, self.stop_assistant)),
                item('Выход', lambda: self.root.after(0, self.on_closing)),
            )
            
            self.tray_icon = pystray.Icon("voice_assistant", img, "Голосовой ассистент", menu)
            
            def run_tray():
                self.tray_icon.run()
            
            threading.Thread(target=run_tray, daemon=True).start()
        except Exception as e:
            print(f"Ошибка трей-иконки: {e}")

    def show_window(self):
        self.root.deiconify()
        self.root.lift()
        self.root.focus_force()

    def hide_to_tray(self):
        self.root.withdraw()
        if self.tray_icon:
            self.tray_icon.visible = True

    def setup_ui(self):
        title = ctk.CTkLabel(self.root, text="🎤 Голосовой ассистент", font=("Arial", 24, "bold"))
        title.pack(pady=10)

        self.status_label = ctk.CTkLabel(self.root, text="⚙️ Загрузка...", font=("Arial", 14))
        self.status_label.pack(pady=5)

        self.log_text = scrolledtext.ScrolledText(self.root, width=75, height=10, bg="#1e1e1e", fg="white")
        self.log_text.pack(pady=10, padx=10)

        commands_frame = ctk.CTkFrame(self.root)
        commands_frame.pack(pady=10, padx=10, fill="x")
        ctk.CTkLabel(commands_frame, text="📋 Команды:", font=("Arial", 14, "bold")).pack(pady=5)
        
        commands_text = """🔴 выкл пк / рестарт пк / блок / спячка / спать
🕐 время / дата / дней до нового года
😂 шутка / погода <город> / вопрос <текст>
🌐 браузер / ютуб / папка
🎮 игры <название> / список игр / обновить игры
🔊 тише / громче / максимум / выкл звук / вкл звук
📝 запиши <текст> / режим не беспокоить / что ты умеешь
📎 свернуть в трей"""
        
        ctk.CTkLabel(commands_frame, text=commands_text, font=("Arial", 10), justify="left").pack(anchor="w", padx=20, pady=5)

        buttons_frame = ctk.CTkFrame(self.root)
        buttons_frame.pack(pady=10)

        self.stop_btn = ctk.CTkButton(buttons_frame, text="⏹️ Остановить", command=self.stop_assistant, fg_color="red")
        self.stop_btn.pack(side="left", padx=5)

        self.start_btn = ctk.CTkButton(buttons_frame, text="▶️ Запустить", command=self.start_assistant, fg_color="green", state="disabled")
        self.start_btn.pack(side="left", padx=5)

        self.voice_btn = ctk.CTkButton(buttons_frame, text="🔊 Голос вкл", command=self.toggle_voice, fg_color="purple")
        self.voice_btn.pack(side="left", padx=5)

        self.tray_btn = ctk.CTkButton(buttons_frame, text="📎 В трей", command=lambda: self.hide_to_tray(), fg_color="gray")
        self.tray_btn.pack(side="left", padx=5)

        exit_btn = ctk.CTkButton(buttons_frame, text="❌ Выход", command=self.on_closing, fg_color="gray")
        exit_btn.pack(side="left", padx=5)

    def toggle_voice(self):
        self.voice_enabled = not self.voice_enabled
        if self.voice_enabled:
            self.voice_btn.configure(text="🔊 Голос вкл", fg_color="purple")
            self.speak("Голос включён")
        else:
            self.voice_btn.configure(text="🔇 Голос выкл", fg_color="gray")

    def log(self, message):
        timestamp = time.strftime("%H:%M:%S")
        self.log_text.insert("end", f"[{timestamp}] {message}\n")
        self.log_text.see("end")

    def init_assistant(self):
        try:
            self.log("Загрузка модели...")
            model = Model(MODEL_PATH)
            self.recognizer = KaldiRecognizer(model, 16000)
            self.audio_queue = queue.Queue()

            status = f"✅ Запущен ({len(self.games_db)} игр)"
            if not WEATHER_API_KEY:
                status += " (нет погоды)"
            
            self.status_label.configure(text=status, text_color="green")
            self.log(f"🎮 Игр в базе: {len(self.games_db)}")
            if not WIN32_AVAILABLE:
                self.log("⚠️ pywin32 не установлен")
            self.speak("Ассистент запущен")

            self.create_tray_icon()

            self.listening = True
            self.listen_thread = threading.Thread(target=self.listen_loop, daemon=True)
            self.listen_thread.start()
        except Exception as e:
            self.log(f"❌ Ошибка: {e}")
            self.status_label.configure(text="❌ Ошибка", text_color="red")

    def listen_loop(self):
        def callback(indata, frames, time, status):
            if self.audio_queue:
                self.audio_queue.put(bytes(indata))

        try:
            with sd.RawInputStream(samplerate=16000, blocksize=8000, device=None,
                                   dtype='int16', channels=1, callback=callback):
                while self.listening:
                    data = self.audio_queue.get()
                    if self.recognizer.AcceptWaveform(data):
                        result = json.loads(self.recognizer.Result())
                        text = result.get("text", "").lower().strip()
                        if text:
                            self.log(f"🎤 '{text}'")
                            self.process_command(text)
        except Exception as e:
            if self.listening:
                self.log(f"❌ Ошибка микрофона: {e}")

    def process_command(self, text):
        if "отмена" in text or "нет" in text or "стоп" in text:
            if self.countdown_active:
                self.log("🔊 ОТМЕНА!")
                self.speak("Команда отменена")
                self.cancel_flag = True
                self.countdown_active = False
            return

        text = text.replace("пока", "пк").replace("во", "пк").replace("в ", "пк ")
        
        triggers = ["комп", "пк", "компьютер", "ассистент"]
        has_trigger = any(trigger in text for trigger in triggers)
        
        if not has_trigger:
            if text in ["время", "дата", "шутка", "браузер", "ютуб", "папка"]:
                has_trigger = True
            elif any(x in text for x in ["тише", "громче", "максимум", "выключи звук", "включи звук", "мут"]):
                has_trigger = True
            elif any(x in text for x in ["выкл пк", "выключи пк", "рестарт пк", "перезагрузка пк"]):
                has_trigger = True
            elif any(x in text for x in ["блок", "спячка", "спать", "сон"]):
                has_trigger = True
            elif any(x in text for x in ["список игр", "обновить игры", "игры"]):
                has_trigger = True
            elif any(x in text for x in ["погода", "вопрос"]):
                has_trigger = True
        
        if not has_trigger:
            return

        if "режим не беспокоить" in text:
            self.dnd_mode = not self.dnd_mode
            if self.dnd_mode:
                self.log("🔇 Не беспокоить ВКЛ")
                self.speak("Режим не беспокоить включён")
            else:
                self.log("🔊 Не беспокоить ВЫКЛ")
                self.speak("Режим не беспокоить выключён")
            return

        if self.dnd_mode:
            return

        # 🔊 ЗВУК
        if "выключи звук" in text or "выкл звук" in text or "мут" in text:
            if self.mute_volume_nircmd("1"):
                self.log("🔇 Звук выкл")
                self.speak("Звук выключен")
            return
        
        elif "включи звук" in text or "вкл звук" in text:
            if self.mute_volume_nircmd("0"):
                self.log("🔊 Звук вкл")
                self.speak("Звук включен")
            return
        
        elif "тише" in text:
            if self.set_volume_nircmd(30):
                self.log("🔉 Тише (30%)")
                self.speak("Тише")
            return
        
        elif "громче" in text:
            if self.set_volume_nircmd(70):
                self.log("🔊 Громче (70%)")
                self.speak("Громче")
            return
        
        elif "максимум" in text or "макс" in text:
            if self.set_volume_nircmd(100):
                self.log("🔊 Максимум!")
                self.speak("Максимальная громкость")
            return

        # 🎮 ИГРЫ
        elif "список игр" in text or "какие игры" in text:
            games_list = list(self.games_db.keys())[:20]
            self.log(f"🎮 Игры ({len(self.games_db)}): {', '.join(games_list)}...")
            self.speak(f"Найдено {len(self.games_db)} игр")
            return
        
        elif "обновить игры" in text or "обновить базу игр" in text:
            self.log("🔄 Обновление базы игр...")
            self.speak("Сканирую игры")
            threading.Thread(target=lambda: self.scan_for_games(), daemon=True).start()
            return
        
        elif "игры" in text or "запусти игру" in text or "игру" in text:
            game_name = text.replace("комп", "").replace("пк", "").replace("запусти", "").replace("игру", "").replace("игры", "").strip()
            
            if game_name:
                found = False
                for name, path in self.games_db.items():
                    if game_name.lower() in name or name in game_name.lower():
                        self.log(f"🎮 Запуск: {name}")
                        self.speak(f"Запускаю {name}")
                        try:
                            subprocess.Popen([path])
                        except Exception as e:
                            self.log(f"❌ Ошибка запуска: {e}")
                        found = True
                        break
                
                if not found:
                    self.log(f"❌ Игра '{game_name}' не найдена")
                    self.speak("Игра не найдена. Скажи 'обновить игры'")
            else:
                self.speak("Какую игру запустить?")
            return

        # 🌤️ ПОГОДА
        elif "погода" in text:
            city = "Москва"
            if "в " in text:
                try:
                    city = text.split("в ")[1].strip()
                except:
                    pass
            
            weather = self.get_weather(city)
            self.log(f"🌤️ {weather}")
            self.speak(weather)
            return

        # 🤖 ВОПРОСЫ (ИИ)
        elif "вопрос" in text or "спросить" in text:
            question = text.replace("вопрос", "").replace("спросить", "").strip()
            if question:
                answer = self.ask_ai(question)
                self.log(f"🤖 {answer}")
                self.speak(answer)
            return

        # 🔴 ВЫКЛЮЧЕНИЕ ПК
        if "выкл пк" in text or "выключи пк" in text:
            self.start_countdown("Выключение", "shutdown /s /t 0")
        
        elif "рестарт пк" in text or "перезагрузка пк" in text:
            self.start_countdown("Перезагрузка", "shutdown /r /t 0")
        
        elif "блок" in text:
            self.log("🔒 Блокировка")
            self.speak("Блокирую")
            os.system("rundll32.exe user32.dll,LockWorkStation")
        
        elif "спячка" in text:
            self.start_countdown("Гибернация", "shutdown /h")
        
        elif "спать" in text or "сон" in text:
            self.start_countdown("Сон", "rundll32.exe powrprof.dll,SetSuspendState 0,1,0")
        
        elif "время" in text:
            t = time.strftime("%H часов %M минут")
            self.log(f"🕐 {t}")
            self.speak(t)
        
        elif "дата" in text:
            d = time.strftime("%d %B %Y")
            months = {"January":"января","February":"февраля","March":"марта","April":"апреля","May":"мая","June":"июня","July":"июля","August":"августа","September":"сентября","October":"октября","November":"ноября","December":"декабря"}
            for en, ru in months.items():
                if en in d: d = d.replace(en, ru)
            self.log(f"📅 {d}")
            self.speak(d)
        
        elif "дней до нового года" in text:
            today = time.localtime()
            ny = time.struct_time((today.tm_year+1,1,1,0,0,0,0,0,0))
            days = int((time.mktime(ny)-time.mktime(today))/86400)
            self.log(f"🎄 {days} дней")
            self.speak(f"До нового года {days} дней")
        
        elif "шутка" in text:
            joke = random.choice(self.jokes)
            self.log(f"😂 {joke}")
            self.speak(joke)
        
        elif "браузер" in text or "интернет" in text:
            self.log("🌐 Открываю браузер")
            self.speak("Открываю браузер")
            if YANDEX_BROWSER and os.path.exists(YANDEX_BROWSER):
                try:
                    subprocess.Popen([YANDEX_BROWSER])
                except:
                    os.system(f'start "" "{YANDEX_BROWSER}"')
            else:
                self.log("⚠️ Путь к браузеру не настроен в config.json")
                self.speak("Настройте путь к браузеру в конфиге")
        
        elif "ютуб" in text or "youtube" in text:
            self.log("📺 YouTube")
            self.speak("Открываю Ютуб")
            if YANDEX_BROWSER and os.path.exists(YANDEX_BROWSER):
                try:
                    subprocess.Popen([YANDEX_BROWSER, "https://youtube.com"])
                except:
                    os.system(f'start "" "{YANDEX_BROWSER}" "https://youtube.com"')
            else:
                os.system("start https://youtube.com")
        
        elif "папка" in text:
            self.log("📂 Папка")
            self.speak("Открываю папку")
            os.system(f'explorer "{os.path.expanduser("~")}"')
        
        elif "запиши" in text:
            note = text.replace("комп","").replace("пк","").replace("запиши","").strip()
            if note:
                with open(NOTES_FILE, 'a', encoding='utf-8') as f:
                    f.write(f"{time.strftime('%Y-%m-%d %H:%M:%S')}: {note}\n")
                self.log(f"📝 {note}")
                self.speak("Записано")
            else:
                self.speak("Что записать?")
        
        elif "что ты умеешь" in text:
            self.log("❓ Команды:")
            self.speak("Я умею выключать ПК, показывать время и погоду, запускать игры, шутить и записывать заметки")

    def start_countdown(self, action_name, command):
        if self.countdown_active:
            self.log("⚠️ Уже выполняется")
            return
        self.cancel_flag = False
        self.countdown_active = True
        self.log(f"⏰ {action_name} через 10 сек")
        self.speak(f"{action_name} через 10 секунд")
        
        def countdown():
            for i in range(10, 0, -1):
                if self.cancel_flag:
                    self.log(f"❌ Отменено")
                    self.countdown_active = False
                    return
                self.log(f"⏰ {i}")
                time.sleep(1)
            if not self.cancel_flag:
                self.log(f"✅ {action_name}")
                self.speak(action_name)
                os.system(command)
            self.countdown_active = False
        
        threading.Thread(target=countdown, daemon=True).start()

    def stop_assistant(self):
        self.listening = False
        self.status_label.configure(text="⏸️ Остановлен", text_color="orange")
        self.log("Остановлен")
        self.speak("Остановлен")
        self.stop_btn.configure(state="disabled")
        self.start_btn.configure(state="normal")
        if self.tray_icon:
            self.tray_icon.visible = False

    def start_assistant(self):
        self.listening = True
        self.status_label.configure(text="✅ Запущен", text_color="green")
        self.log("Запущен")
        self.speak("Запущен")
        self.stop_btn.configure(state="normal")
        self.start_btn.configure(state="disabled")
        self.listen_thread = threading.Thread(target=self.listen_loop, daemon=True)
        self.listen_thread.start()

    def on_closing(self):
        self.listening = False
        self.running = False
        if self.tray_icon:
            self.tray_icon.stop()
        self.root.destroy()
        sys.exit(0)

    def run(self):
        self.root.mainloop()

if __name__ == "__main__":
    app = VoiceAssistantGUI()
    app.run()