# -*- coding: utf-8 -*-

import globalPluginHandler
import api
import ui
from scriptHandler import script
import os
import sys
import time
import threading
import inputCore
import tones
import json
import re
import random
from comtypes.client import CreateObject as COMCreate
import ctypes

try:
    import addonHandler
    addonHandler.initTranslation()
except:
    pass

try:
    import languageHandler
except:
    languageHandler = None

MESSAGES = {
    "fa": {
        "Media is OFF": "مدیا خاموش است",
        "Media ON - Select file in Explorer": "مدیا روشن - فایلی را در فایل اکسپلورر انتخاب کنید",
        "Media ON": "مدیا روشن",
        "Media OFF": "مدیا خاموش",
        "Playing": "در حال پخش",
        "No file selected": "فایلی انتخاب نشده است",
        "Resume": "ادامه پخش",
        "Pause": "مکث",
        "Stopped": "متوقف شد",
        "Nothing playing": "چیزی در حال پخش نیست",
        "elapsed": "سپری شده",
        "remaining": "باقیمانده",
        "total": "کل زمان",
        "Volume": "صدا",
        "Speed": "سرعت",
        "Speed 1.0x (Normal)": "سرعت ۱.۰ برابر (عادی)",
        "No media files found": "هیچ فایل مدیایی پیدا نشد",
        "Playlist ended": "لیست پخش به پایان رسید",
        "Last track": "آخرین ترک",
        "First track": "اولین ترک",
        "Random": "پخش تصادفی",
        "Play a single track": "پخش یک ترک",
        "Play all": "پخش همه",
        "Play randomly": "پخش تصادفی",
        "Play repeatedly": "تکرار همین ترک",
        "Select folder to load media files": "پوشه مورد نظر را برای بارگذاری فایلهای مدیا انتخاب کنید",
        "Select media file to play": "فایل مدیا را برای پخش انتخاب کنید",
        "Auto play": "پخش خودکار (پیش‌نمایش)",
        "Folder": "پوشه",
        "Parent Folder": "پوشه قبلی",
        "No media files found in selected folder": "هیچ فایل مدیایی در پوشه انتخاب‌شده پیدا نشد",
        "Loaded {count} files. Playing: {name}": "{count} فایل بارگذاری شد. در حال پخش: {name}",
        "Enter time to jump (e.g. 20, 2:34, 1:05:30):\nCurrent: {cur} / Total: {dur}": "زمان پرش را وارد کنید (مثلاً 20، 2:34، 1:05:30):\nموقعیت کنونی: {cur} / کل زمان: {dur}",
        "Jump to Time": "پرش به زمان",
        "Invalid time format": "فرمت زمان نامعتبر است",
        "Audio Output Device": "دستگاه خروجی صدا",
        "Select Output Line:": "انتخاب خط خروجی صدا:",
        "Play on both selected device and System Default": "پخش همزمان از دستگاه انتخاب‌شده و پیش‌فرض سیستم",
        "Audio device updated": "دستگاه خروجی صدا به‌روز شد",
        "[Default Device]": "[دستگاه پیش‌فرض]",
        "(Selected)": "(انتخاب‌شده)",
        "MediaPlayer": "پخش‌کننده مدیا (MediaPlayer)",
        "Auto player": "پخش خودکار ترک بعدی (Auto player)"
    },
    "tr": {
        "Media is OFF": "Medya KAPALI",
        "Media ON - Select file in Explorer": "Medya AÇIK - Dosya Gezgini'nde dosya seçin",
        "Media ON": "Medya AÇIK",
        "Media OFF": "Medya KAPALI",
        "Playing": "Yürütülüyor",
        "No file selected": "Seçili dosya yok",
        "Resume": "Devam ettirildi",
        "Pause": "Duraklatıldı",
        "Stopped": "Durduruldu",
        "Nothing playing": "Hiçbir şey yürütülmüyor",
        "elapsed": "geçen süre",
        "remaining": "kalan süre",
        "total": "toplam süre",
        "Volume": "Ses düzeyi",
        "Speed": "Hız",
        "Speed 1.0x (Normal)": "Hız 1.0x (Normal)",
        "No media files found": "Medya dosyası bulunamadı",
        "Playlist ended": "Oynatma listesi sona erdi",
        "Last track": "Son parça",
        "First track": "İlk parça",
        "Random": "Rastgele",
        "Play a single track": "Tek parça yürüt",
        "Play all": "Tümünü yürüt",
        "Play randomly": "Rastgele yürüt",
        "Play repeatedly": "Tekrarlı yürüt",
        "Select folder to load media files": "Medya dosyalarını yüklemek için klasör seçin",
        "Select media file to play": "Oynatılacak medya dosyasını seçin",
        "Auto play": "Otomatik oynat (Önizleme)",
        "Folder": "Klasör",
        "Parent Folder": "Üst Klasör",
        "No media files found in selected folder": "Seçilen klasörde medya dosyası bulunamadı",
        "Loaded {count} files. Playing: {name}": "{count} dosya yüklendi. Yürütülüyor: {name}",
        "Enter time to jump (e.g. 20, 2:34, 1:05:30):\nCurrent: {cur} / Total: {dur}": "Atlanacak zamanı girin (örn. 20, 2:34, 1:05:30):\nGeçerli: {cur} / Toplam: {dur}",
        "Jump to Time": "Zamana Git",
        "Invalid time format": "Geçersiz zaman biçimi",
        "Audio Output Device": "Ses Çıkış Cihazı",
        "Select Output Line:": "Çıkış Hattını Seçin:",
        "Play on both selected device and System Default": "Hem seçilen cihazdan hem de Sistem Varsayılanından yürüt",
        "Audio device updated": "Ses cihazı güncellendi",
        "[Default Device]": "[Varsayılan Cihaz]",
        "(Selected)": "(Seçili)",
        "MediaPlayer": "Medya Oynatıcı (MediaPlayer)",
        "Auto player": "Otomatik sonraki parça (Auto player)"
    }
}

def _tr(text):
    if languageHandler:
        try:
            lang = languageHandler.getLanguage()
            if lang:
                if lang.startswith("fa"):
                    return MESSAGES["fa"].get(text, text)
                elif lang.startswith("tr"):
                    return MESSAGES["tr"].get(text, text)
        except:
            pass
    return text


# ============================================
# تنظیم مسیرها
# ============================================

plugin_dir = os.path.dirname(os.path.abspath(__file__))
vlc_path = os.path.join(plugin_dir, "vlc")

if vlc_path not in os.environ["PATH"]:
    os.environ["PATH"] = vlc_path + os.pathsep + os.environ.get("PATH", "")

try:
    ctypes.windll.kernel32.SetDllDirectoryW(vlc_path)
except:
    pass

os.environ["VLC_PLUGIN_PATH"] = os.path.join(vlc_path, "plugins")

# ============================================
# Import VLC
# ============================================

VLC_AVAILABLE = False
try:
    import vlc
    VLC_AVAILABLE = True
except ImportError:
    try:
        sys.path.insert(0, os.path.join(plugin_dir, "libs"))
        import vlc
        VLC_AVAILABLE = True
    except ImportError as e:
        ui.message(f"VLC error: {str(e)}")

# ============================================
# کلاس پلیر
# ============================================

class MediaPlayer:
    def __init__(self):
        self.instance = None
        self.player = None
        self.player2 = None
        self.output_device = None
        self.dual_output = False
        self.current_file = None
        self.is_playing = False
        self.is_paused = False
        self.position = 0
        self.duration = 0
        self.volume = 80
        self.saved_position = 0
        self.speed = 1.0
        self.play_mode = "single"
        self.auto_player = False
        self.last_file = None
        self.on_end_reached = None
        
        self.settings_file = os.path.join(os.path.dirname(__file__), "settings.json")
        self._load_settings()

    PLAY_MODES = [
        ("single", "Play a single track"),
        ("all", "Play all"),
        ("random", "Play randomly"),
        ("repeat", "Play repeatedly")
    ]

    def cycle_play_mode(self):
        keys = [m[0] for m in self.PLAY_MODES]
        try:
            idx = keys.index(self.play_mode)
            next_idx = (idx + 1) % len(keys)
        except ValueError:
            next_idx = 0
            
        self.play_mode = keys[next_idx]
        self._save_settings()
        return _tr(self.PLAY_MODES[next_idx][1])

    def get_play_mode_name(self):
        for key, name in self.PLAY_MODES:
            if key == self.play_mode:
                return _tr(name)
        return _tr("Play a single track")

    def _load_settings(self):
        if os.path.exists(self.settings_file):
            try:
                with open(self.settings_file, "r", encoding="utf-8") as f:
                    data = json.load(f)
                    if data.get('output_device'):
                        self.output_device = data['output_device'].encode('utf-8')
                    if 'dual_output' in data:
                        self.dual_output = data['dual_output']
                    if 'play_mode' in data and data['play_mode'] in ("single", "all", "random", "repeat"):
                        self.play_mode = data['play_mode']
                    if 'auto_player' in data:
                        self.auto_player = bool(data['auto_player'])
                    if 'last_file' in data and data['last_file'] and os.path.exists(data['last_file']):
                        self.last_file = data['last_file']
                    if 'last_position' in data:
                        self.saved_position = float(data['last_position'])
            except:
                pass

    def _save_settings(self):
        try:
            data = {
                'output_device': self.output_device.decode('utf-8') if self.output_device else None,
                'dual_output': self.dual_output,
                'play_mode': self.play_mode,
                'auto_player': self.auto_player,
                'last_file': self.last_file,
                'last_position': self.saved_position
            }
            with open(self.settings_file, "w", encoding="utf-8") as f:
                json.dump(data, f)
        except:
            pass

    def _attach_player_events(self):
        if self.player:
            try:
                em = self.player.event_manager()
                em.event_attach(vlc.EventType.MediaPlayerEndReached, self._on_vlc_end_reached)
            except Exception:
                pass

    def _on_vlc_end_reached(self, event):
        import wx
        wx.CallAfter(self._handle_end_reached)

    def _handle_end_reached(self):
        if callable(self.on_end_reached):
            self.on_end_reached()

    def _init_vlc(self):
        if not self.instance and VLC_AVAILABLE:
            try:
                opts = [
                    "--no-video",
                    "--intf", "dummy",
                    "--no-qt-privacy-ask",
                    "--no-qt-updates-notif",
                    "--quiet",
                    "--aout=mmdevice",
                    "--no-metadata-network-access",
                    "--no-lua",
                    "--no-sub-autodetect-file",
                    "--no-stats",
                    "--no-osd",
                    "--file-caching=100",
                    "--disc-caching=100",
                    "--network-caching=200",
                    "--live-caching=100"
                ]
                self.instance = vlc.Instance(*opts)
                self.player = self.instance.media_player_new()
                self._attach_player_events()
                self.player.audio_set_volume(self.volume)
                if self.output_device:
                    try:
                        self.player.audio_output_device_set(b'mmdevice', self.output_device)
                    except:
                        pass
                self.player2 = self.instance.media_player_new()
                self.player2.audio_set_volume(self.volume)
            except Exception as e:
                import ui
                ui.message(f"VLC init error: {str(e)}")

    def set_output_device(self, device_id, dual_output):
        self._init_vlc()
        self.output_device = device_id
        self.dual_output = dual_output
        self._save_settings()
        
        pos = 0
        was_playing = self.is_playing
        current_file = self.current_file
        
        if was_playing:
            pos = self.get_position()
            self.stop()
            
        if self.player:
            self.player.release()
        if hasattr(self, 'player2') and self.player2:
            self.player2.release()
            
        self.player = self.instance.media_player_new()
        self._attach_player_events()
        self.player.audio_set_volume(self.volume)
        # Try setting device on the new player explicitly before play
        self.player.audio_output_device_set(b'mmdevice', device_id)
        
        self.player2 = self.instance.media_player_new()
        self.player2.audio_set_volume(self.volume)
        
        if was_playing and current_file:
            self.play(current_file, pos)

    def play(self, file_path, start_pos=0):
        self._init_vlc()
        if not VLC_AVAILABLE or not self.instance:
            return False
        
        if not os.path.isfile(file_path):
            return False
        
        try:
            self.stop()
            media1 = self.instance.media_new(file_path)
            media1.add_option(":no-sub-autodetect-file")
            media1.add_option(":file-caching=100")
            
            if getattr(self, 'output_device', None):
                dev_str = self.output_device.decode('utf-8') if isinstance(self.output_device, bytes) else self.output_device
                media1.add_option(f":mmdevice-audio-device={dev_str}")
                
            self.player.set_media(media1)
            
            if getattr(self, 'output_device', None):
                self.player.audio_output_device_set(b'mmdevice', self.output_device)
                
            self.player.play()
            
            if getattr(self, 'output_device', None):
                self.player.audio_output_device_set(b'mmdevice', self.output_device)
            
            if self.dual_output and hasattr(self, 'player2') and self.player2:
                media2 = self.instance.media_new(file_path)
                media2.add_option(":no-sub-autodetect-file")
                media2.add_option(":file-caching=100")
                self.player2.set_media(media2)
                self.player2.play()
            
            if start_pos > 0:
                import wx
                def _set_pos():
                    duration = self.get_duration()
                    if duration > 0:
                        percent = start_pos / duration
                        self.player.set_position(percent)
                        if self.dual_output and self.player2:
                            self.player2.set_position(percent)
                wx.CallLater(150, _set_pos)
            
            self.current_file = file_path
            self.is_playing = True
            self.is_paused = False
            self.position = start_pos
            
            return True
        except:
            return False

    def pause(self):
        if self.is_playing and not self.is_paused and self.player:
            self.player.pause()
            if self.dual_output and hasattr(self, 'player2') and self.player2:
                self.player2.pause()
            self.is_paused = True
            return True
        return False

    def resume(self):
        if self.is_playing and self.is_paused and self.player:
            if getattr(self, 'output_device', None):
                try:
                    self.player.audio_output_device_set(b'mmdevice', self.output_device)
                except Exception:
                    pass
            self.player.play()
            if self.dual_output and hasattr(self, 'player2') and self.player2:
                self.player2.play()
            # Nudge position slightly to wake up mmdevice audio buffer on custom output lines
            try:
                cur_t = self.player.get_time()
                if cur_t >= 0:
                    self.player.set_time(cur_t)
            except Exception:
                pass
            self.is_paused = False
            return True
        return False

    def stop(self):
        if self.player:
            self.player.stop()
        if hasattr(self, 'player2') and self.player2:
            self.player2.stop()
        self.is_playing = False
        self.is_paused = False
        self.current_file = None
        self.position = 0
        self.duration = 0

    def seek(self, seconds):
        if self.is_playing and self.player:
            current_pos = self.get_position()
            duration = self.get_duration()
            if duration > 0:
                new_pos = max(0, min(duration, current_pos + seconds))
                percent = new_pos / duration
                self.player.set_position(percent)
                if self.dual_output and hasattr(self, 'player2') and self.player2:
                    self.player2.set_position(percent)
                self.position = new_pos
                return True
        return False

    def set_time_position(self, target_seconds):
        if self.is_playing and self.player:
            duration = self.get_duration()
            if duration > 0:
                target_seconds = max(0.0, min(float(duration), float(target_seconds)))
                percent = target_seconds / duration
                self.player.set_position(percent)
                if self.dual_output and hasattr(self, 'player2') and self.player2:
                    self.player2.set_position(percent)
                self.position = target_seconds
                return True, target_seconds
            else:
                try:
                    self.player.set_time(int(target_seconds * 1000))
                    if self.dual_output and hasattr(self, 'player2') and self.player2:
                        self.player2.set_time(int(target_seconds * 1000))
                    self.position = target_seconds
                    return True, target_seconds
                except:
                    pass
        return False, 0

    def get_position(self):
        if self.is_playing and self.player:
            t = self.player.get_time()
            if t >= 0:
                return t / 1000.0
            pos = self.player.get_position()
            if pos >= 0:
                duration = self.get_duration()
                if duration > 0:
                    return pos * duration
        return self.saved_position

    def get_duration(self):
        if self.is_playing and self.player:
            if self.duration > 0:
                return self.duration
            length = self.player.get_length()
            if length > 0:
                self.duration = length / 1000.0
                return self.duration
        return 0

    def set_volume(self, volume):
        self.volume = max(0, min(200, volume))
        if self.player:
            self.player.audio_set_volume(self.volume)
        if hasattr(self, 'player2') and self.player2:
            self.player2.audio_set_volume(self.volume)
        return self.volume

    def get_volume(self):
        return self.volume

    def set_speed(self, speed):
        self.speed = max(0.5, min(3.0, round(speed, 2)))
        if self.player:
            self.player.set_rate(self.speed)
        if hasattr(self, 'player2') and self.player2:
            self.player2.set_rate(self.speed)
        return self.speed

    def get_speed(self):
        if self.player:
            try:
                rate = self.player.get_rate()
                if rate > 0:
                    self.speed = round(rate, 2)
            except:
                pass
        return getattr(self, 'speed', 1.0)

    def save_position(self):
        if self.is_playing and self.player:
            pos = self.get_position()
            if pos >= 0:
                self.saved_position = pos
                return self.saved_position
        return self.saved_position

    def get_saved_position(self):
        return self.saved_position

    def reset_saved_position(self):
        self.saved_position = 0

# ============================================
# ============================================
# توابع کمکی
# ============================================

SUPPORTED_EXTENSIONS = (
    '.mp3', '.wav', '.flac', '.ogg', '.oga', '.opus', '.m4a', '.m4b', '.aac',
    '.wma', '.amr', '.aiff', '.aif', '.ac3', '.dts', '.spx', '.mid', '.midi',
    '.mpc', '.ape', '.wv', '.alac', '.ra',
    '.mp4', '.m4v', '.mkv', '.avi', '.mov', '.flv', '.wmv', '.webm', '.3gp',
    '.3g2', '.ts', '.mts', '.m2ts', '.mpg', '.mpeg', '.vob', '.ogv', '.divx',
    '.asf', '.rm', '.rmvb'
)

def format_time(seconds):
    if seconds < 0:
        seconds = 0
    hours = int(seconds // 3600)
    minutes = int((seconds % 3600) // 60)
    secs = int(seconds % 60)
    
    if hours > 0:
        return f"{hours:02d}:{minutes:02d}:{secs:02d}"
    else:
        return f"{minutes:02d}:{secs:02d}"

def parse_time_input(input_str, duration=0, current_pos=0):
    if not input_str or not input_str.strip():
        return None
    trans_table = str.maketrans('۰۱۲۳۴۵۶۷۸۹٠١٢٣٤٥٦٧٨٩', '01234567890123456789')
    s = input_str.strip().translate(trans_table).lower()
    
    is_relative = False
    sign = 1
    if s.startswith('+'):
        is_relative = True
        sign = 1
        s = s[1:].strip()
    elif s.startswith('-'):
        is_relative = True
        sign = -1
        s = s[1:].strip()
        
    if s.endswith('%'):
        try:
            pct = float(s[:-1].strip())
            target = (pct / 100.0) * duration
            if is_relative:
                return max(0.0, min(float(duration), current_pos + sign * target))
            return max(0.0, min(float(duration), target))
        except:
            return None
            
    matches = re.findall(r'(\d+(?:\.\d+)?)\s*([hms])', s)
    if matches:
        total_sec = 0.0
        for val, unit in matches:
            val_f = float(val)
            if unit == 'h':
                total_sec += val_f * 3600
            elif unit == 'm':
                total_sec += val_f * 60
            elif unit == 's':
                total_sec += val_f
        if is_relative:
            target = current_pos + sign * total_sec
        else:
            target = total_sec
        if duration > 0:
            return max(0.0, min(float(duration), target))
        return max(0.0, target)

    # Clean separators: replace colons, dots, commas, slashes, semicolons with space
    cleaned = re.sub(r'[:;,/\\_.]+', ' ', s).strip()
    parts = cleaned.split()
    if not parts:
        return None
    try:
        nums = [float(p) for p in parts]
    except ValueError:
        return None

    if len(nums) == 1:
        target = nums[0]
    elif len(nums) == 2:
        target = nums[0] * 60 + nums[1]
    elif len(nums) == 3:
        target = nums[0] * 3600 + nums[1] * 60 + nums[2]
    else:
        target = nums[-3] * 3600 + nums[-2] * 60 + nums[-1]

    if is_relative:
        target = current_pos + sign * target

    if duration > 0:
        return max(0.0, min(float(duration), target))
    return max(0.0, target)

def get_selected_file_path():
    try:
        fg = api.getForegroundObject()
        if not fg or not fg.appModule or fg.appModule.appName != "explorer":
            return None
        
        ext_list = SUPPORTED_EXTENSIONS
        
        shell = COMCreate("shell.application")
        windows = list(shell.Windows())
        if not windows:
            return None
        
        fg_hwnd = getattr(fg, 'windowHandle', 0)
        root_hwnd = 0
        if fg_hwnd:
            try:
                root_hwnd = ctypes.windll.user32.GetAncestor(fg_hwnd, 2)
            except:
                pass
        
        candidate_file = None
        for window in windows:
            try:
                w_hwnd = getattr(window, 'hwnd', None)
                is_match = (w_hwnd and (w_hwnd == fg_hwnd or w_hwnd == root_hwnd)) or len(windows) == 1
                if is_match or candidate_file is None:
                    focused_item = window.Document.FocusedItem
                    if focused_item and focused_item.path:
                        target_file = focused_item.path
                        if target_file and os.path.exists(target_file):
                            if any(target_file.lower().endswith(ext) for ext in ext_list):
                                if is_match:
                                    return target_file
                                elif candidate_file is None:
                                    candidate_file = target_file
            except:
                pass
        return candidate_file
    except:
        return None

# ============================================
# تنظیمات NVDA (Settings Panel)
# ============================================

try:
    import gui
    from gui.settingsDialogs import SettingsPanel, NVDASettingsDialog
    import wx

    class MediaPlayerSettingsPanel(SettingsPanel):
        title = _tr("MediaPlayer")

        def makeSettings(self, settingsSizer):
            sHelper = gui.guiHelper.BoxSizerHelper(self, sizer=settingsSizer)
            self.cbAutoPlayer = sHelper.addItem(
                wx.CheckBox(self, label=_tr("Auto play"))
            )
            # Load current value from settings.json
            auto_val = False
            settings_path = os.path.join(os.path.dirname(__file__), "settings.json")
            if os.path.exists(settings_path):
                try:
                    with open(settings_path, "r", encoding="utf-8") as f:
                        data = json.load(f)
                        auto_val = bool(data.get("auto_player", False))
                except Exception:
                    pass
            self.cbAutoPlayer.SetValue(auto_val)

        def onSave(self):
            val = self.cbAutoPlayer.GetValue()
            settings_path = os.path.join(os.path.dirname(__file__), "settings.json")
            data = {}
            if os.path.exists(settings_path):
                try:
                    with open(settings_path, "r", encoding="utf-8") as f:
                        data = json.load(f)
                except Exception:
                    data = {}
            data["auto_player"] = bool(val)
            try:
                with open(settings_path, "w", encoding="utf-8") as f:
                    json.dump(data, f)
            except Exception:
                pass
            # Update active MediaPlayer instance if present
            for plugin in globalPluginHandler.runningPlugins:
                if isinstance(plugin, GlobalPlugin) and getattr(plugin, "_player", None):
                    plugin._player.auto_player = bool(val)
                    break
except Exception:
    MediaPlayerSettingsPanel = None

# ============================================
# کلاس اصلی افزونه
# ============================================

class GlobalPlugin(globalPluginHandler.GlobalPlugin):
    scriptCategory = "MediaPlayer"

    def __init__(self):
        super(GlobalPlugin, self).__init__()
        self.isEnabled = False
        self._player = MediaPlayer()
        self._current_file = self._player.last_file
        self._last_known_file = self._player.last_file
        self._pending_new_file = None
        self._saved_position = self._player.saved_position
        self._was_playing = False
        self._last_media_btn_time = 0
        self._player.on_end_reached = self._handle_end_reached
        
        self.bindGestures(self.__gestures)

        if MediaPlayerSettingsPanel is not None:
            try:
                if MediaPlayerSettingsPanel not in NVDASettingsDialog.categoryClasses:
                    NVDASettingsDialog.categoryClasses.append(MediaPlayerSettingsPanel)
            except Exception:
                pass
        
        # Warm up VLC asynchronously in the background so playback starts instantly
        try:
            threading.Thread(target=self._player._init_vlc, daemon=True).start()
        except:
            pass

    def terminate(self):
        if self._player:
            if self._player.is_playing:
                self._saved_position = self._player.save_position()
            self._player.last_file = self._current_file or self._last_known_file
            self._player.saved_position = self._saved_position
            self._player._save_settings()
        if MediaPlayerSettingsPanel is not None:
            try:
                if MediaPlayerSettingsPanel in NVDASettingsDialog.categoryClasses:
                    NVDASettingsDialog.categoryClasses.remove(MediaPlayerSettingsPanel)
            except Exception:
                pass
        self.disable()
        if self._player:
            self._player.stop()
        super().terminate()

    def enable(self):
        if self.isEnabled:
            return
        self.isEnabled = True
        inputCore.decide_handleRawKey.register(self._keyDown)
        inputCore.decide_handleRawKey.register(self._keyUp)
        tones.beep(880, 50)
        tones.beep(1100, 50)
        
        file_path = get_selected_file_path()
        
        if file_path:
            self._last_known_file = file_path
            self._pending_new_file = file_path
            ui.message(f"{_tr('Media ON')} - {os.path.basename(file_path)}")
        elif self._last_known_file and os.path.exists(self._last_known_file):
            self._pending_new_file = None
            ui.message(f"{_tr('Media ON')} - {os.path.basename(self._last_known_file)}")
        else:
            self._current_file = None
            self._pending_new_file = None
            ui.message(_tr("Media ON - Select file in Explorer"))

    def disable(self):
        if not self.isEnabled:
            return
        self.isEnabled = False
        inputCore.decide_handleRawKey.unregister(self._keyDown)
        inputCore.decide_handleRawKey.unregister(self._keyUp)
        tones.beep(1100, 50)
        tones.beep(880, 50)
        
        if self._player and self._player.is_playing:
            self._saved_position = self._player.save_position()
            self._was_playing = True
        else:
            self._was_playing = False
        
        self._pending_new_file = None
        ui.message(_tr("Media OFF"))

    def _keyDown(self, vkCode=None, pressed=None):
        if not pressed:
            return True
        if not self.isEnabled:
            return True
        if getattr(self, '_dialog_open', False):
            return True
        
        if not hasattr(self, "_media_keys_map"):
            self._media_keys_map = {
                32: self._doPlayPause,
                83: self._doStop,
                37: self._doRewind,
                39: self._doForward,
                69: self._doElapsed,
                82: self._doRemaining,
                84: self._doTotal,
                38: self._doVolumeUp,
                40: self._doVolumeDown,
                86: self._doToggleSpeed,
                76: self._doSelectDevice,
                88: self._doSpeedDown,
                67: self._doSpeedUp,
                90: self._doSpeedReset,
                33: self._doPrevTrack,
                34: self._doNextTrack,
                80: self._doTogglePlayMode,
                113: self._doSelectFolder,
                114: self._doSelectFile,
                74: self._doJumpToTime,
                179: self._doPlayPause,
                178: self._doStop,
                176: self._doNextTrack,
                177: self._doPrevTrack
            }
        
        if vkCode == 179:
            now = time.time()
            if now - getattr(self, '_last_media_btn_time', 0) <= 0.6:
                self._last_media_btn_time = 0
                self._doPlayPause()
            else:
                self._last_media_btn_time = now
            return False

        if vkCode in self._media_keys_map:
            self._media_keys_map[vkCode]()
            return False
        
        return True

    def _keyUp(self, vkCode=None, pressed=None):
        if pressed:
            return True
        if not self.isEnabled:
            return True
        if getattr(self, '_dialog_open', False):
            return True
        
        if not hasattr(self, "_media_keys_list"):
            self._media_keys_list = [32, 83, 37, 39, 69, 82, 84, 38, 40, 86, 76, 88, 67, 90, 33, 34, 80, 113, 114, 74, 179, 178, 176, 177]
            
        if vkCode in self._media_keys_list:
            return False
        return True

    def _doPlayPause(self):
        if not self.isEnabled:
            ui.message(_tr("Media is OFF"))
            return
        
        # Check if focus currently has a selected file in Explorer
        current_focus_file = get_selected_file_path()
        last_exp = getattr(self, '_last_explorer_focus', None)
        if current_focus_file and current_focus_file != self._current_file and current_focus_file != last_exp:
            self._last_explorer_focus = current_focus_file
            self._current_file = current_focus_file
            self._custom_playlist = None
            self._last_known_file = current_focus_file
            self._saved_position = 0
            self._was_playing = False
            self._player.reset_saved_position()
            self._player.stop()
            self._player.play(self._current_file, 0)
            self._pending_new_file = None
            ui.message(f"{_tr('Playing')} {os.path.basename(self._current_file)}")
            return

        # اگه فایل جدیدی توی ENABLE گرفته شده
        if self._pending_new_file and self._pending_new_file != self._current_file:
            self._current_file = self._pending_new_file
            self._last_known_file = self._pending_new_file
            self._saved_position = 0
            self._was_playing = False
            self._player.reset_saved_position()
            self._player.stop()
            self._player.play(self._current_file, 0)
            self._pending_new_file = None
            ui.message(f"{_tr('Playing')} {os.path.basename(self._current_file)}")
            return
        
        self._pending_new_file = None
        
        # اگه فایل موجود نیست
        if not self._current_file or not os.path.exists(self._current_file):
            ui.message(_tr("No file selected"))
            return
        
        # چک کردن اینکه آیا فایل به انتها رسیده
        is_ended = False
        if self._player and self._player.current_file:
            pos = self._player.get_position()
            duration = self._player.get_duration()
            if duration > 0 and pos >= duration - 0.5:
                is_ended = True
        
        # اگه فایل به انتها رسیده یا در حال پخش نیست → از موقعیت ذخیره‌شده یا اول پخش کن
        if is_ended or not self._player.is_playing:
            start_pos = 0 if is_ended else self._saved_position
            self._was_playing = False
            self._player.play(self._current_file, start_pos)
            ui.message(f"{_tr('Playing')} {os.path.basename(self._current_file)}")
            return
        
        # اگه فایل در حال پخش هست → پاز/ریزوم
        if self._player and self._player.is_playing:
            if self._player.is_paused:
                self._player.resume()
                ui.message(_tr("Resume"))
            else:
                self._player.pause()
                ui.message(_tr("Pause"))
            return

    def _doStop(self):
        if self._player:
            self._player.stop()
            self._saved_position = 0
            self._was_playing = False
            self._pending_new_file = None
            ui.message(_tr("Stopped"))
        else:
            ui.message(_tr("Nothing playing"))

    def _doRewind(self):
        if self._player and self._player.is_playing:
            if self._player.seek(-5):
                pos = self._player.get_position()
                ui.message(f"{format_time(pos)}")
        else:
            ui.message(_tr("Nothing playing"))

    def _doForward(self):
        if self._player and self._player.is_playing:
            if self._player.seek(5):
                pos = self._player.get_position()
                ui.message(f"{format_time(pos)}")
        else:
            ui.message(_tr("Nothing playing"))

    def _doElapsed(self):
        if self._player and self._player.is_playing:
            pos = self._player.get_position()
            ui.message(f"{format_time(pos)} {_tr('elapsed')}")
        else:
            ui.message(_tr("Nothing playing"))

    def _doRemaining(self):
        if self._player and self._player.is_playing:
            duration = self._player.get_duration()
            pos = self._player.get_position()
            remaining = max(0, duration - pos)
            ui.message(f"{format_time(remaining)} {_tr('remaining')}")
        else:
            ui.message(_tr("Nothing playing"))

    def _doTotal(self):
        if self._player and self._player.is_playing:
            duration = self._player.get_duration()
            ui.message(f"{format_time(duration)} {_tr('total')}")
        else:
            ui.message(_tr("Nothing playing"))

    def _doVolumeUp(self):
        if self._player:
            vol = self._player.set_volume(self._player.get_volume() + 5)
            ui.message(f"{_tr('Volume')} {vol}%")

    def _doVolumeDown(self):
        if self._player:
            vol = self._player.set_volume(self._player.get_volume() - 5)
            ui.message(f"{_tr('Volume')} {vol}%")

    def _doSpeedUp(self):
        if not self._player or not self._player.is_playing:
            ui.message(_tr("Nothing playing"))
            return
        
        current = self._player.get_speed()
        new_speed = min(3.0, round(current + 0.1, 1))
        self._player.set_speed(new_speed)
        ui.message(f"{_tr('Speed')} {new_speed:.1f}x")

    def _doSpeedDown(self):
        if not self._player or not self._player.is_playing:
            ui.message(_tr("Nothing playing"))
            return
        
        current = self._player.get_speed()
        new_speed = max(0.5, round(current - 0.1, 1))
        self._player.set_speed(new_speed)
        ui.message(f"{_tr('Speed')} {new_speed:.1f}x")

    def _doSpeedReset(self):
        if not self._player or not self._player.is_playing:
            ui.message(_tr("Nothing playing"))
            return
        
        self._player.set_speed(1.0)
        ui.message(_tr("Speed 1.0x (Normal)"))

    def _doToggleSpeed(self):
        if not self._player or not self._player.is_playing:
            ui.message(_tr("Nothing playing"))
            return
        
        speeds = [0.5, 0.75, 1.0, 1.25, 1.5, 1.75, 2.0, 2.25, 2.5, 3.0]
        current_speed = self._player.get_speed()
        try:
            closest_idx = min(range(len(speeds)), key=lambda i: abs(speeds[i] - current_speed))
            next_idx = (closest_idx + 1) % len(speeds)
        except:
            next_idx = 2
        
        new_speed = speeds[next_idx]
        self._player.set_speed(new_speed)
        ui.message(f"{_tr('Speed')} {new_speed}x")

    def _get_playlist_files(self):
        cur_file = self._current_file or self._last_known_file
        if not cur_file:
            cur_file = get_selected_file_path()
        if not cur_file or not os.path.exists(cur_file):
            return None, -1
        
        norm_cur = os.path.normcase(os.path.abspath(cur_file))
        
        # Check if user loaded a folder via F2, and cur_file belongs to it
        if hasattr(self, '_custom_playlist') and self._custom_playlist:
            for i, f in enumerate(self._custom_playlist):
                if os.path.normcase(os.path.abspath(f)) == norm_cur:
                    return self._custom_playlist, i
        
        folder = os.path.dirname(os.path.abspath(cur_file))
        if not os.path.isdir(folder):
            return None, -1
        
        ext_list = SUPPORTED_EXTENSIONS
        try:
            files = [
                os.path.join(folder, f) for f in os.listdir(folder)
                if any(f.lower().endswith(ext) for ext in ext_list)
            ]
        except Exception:
            return None, -1
            
        def _nat_key(s):
            return [int(text) if text.isdigit() else text.lower() for text in re.split(r'(\d+)', os.path.basename(s))]
        files.sort(key=_nat_key)
        
        norm_cur = os.path.normcase(os.path.abspath(cur_file))
        cur_idx = -1
        for i, f in enumerate(files):
            if os.path.normcase(os.path.abspath(f)) == norm_cur:
                cur_idx = i
                break
                
        return files, cur_idx

    def _doNextTrack(self, auto=False):
        if not self.isEnabled:
            if not auto:
                ui.message(_tr("Media is OFF"))
            return
            
        files, idx = self._get_playlist_files()
        if not files:
            if not auto:
                ui.message(_tr("No media files found"))
            return
            
        if idx == -1:
            next_idx = 0
        elif idx + 1 < len(files):
            next_idx = idx + 1
        else:
            if auto:
                self._player.stop()
                ui.message(_tr("Playlist ended"))
            else:
                ui.message(_tr("Last track"))
            return
            
        target = files[next_idx]
        self._current_file = target
        self._last_known_file = target
        self._saved_position = 0
        self._was_playing = False
        self._player.reset_saved_position()
        self._player.stop()
        self._player.play(target, 0)
        self._pending_new_file = None
        ui.message(os.path.basename(target))

    def _doPrevTrack(self, auto=False):
        if not self.isEnabled:
            if not auto:
                ui.message(_tr("Media is OFF"))
            return
            
        files, idx = self._get_playlist_files()
        if not files:
            if not auto:
                ui.message(_tr("No media files found"))
            return
            
        if idx == -1:
            prev_idx = 0
        elif idx > 0:
            prev_idx = idx - 1
        else:
            ui.message(_tr("First track"))
            return
            
        target = files[prev_idx]
        self._current_file = target
        self._last_known_file = target
        self._saved_position = 0
        self._was_playing = False
        self._player.reset_saved_position()
        self._player.stop()
        self._player.play(target, 0)
        self._pending_new_file = None
        ui.message(os.path.basename(target))

    def _doRandomTrack(self, auto=False):
        if not self.isEnabled:
            if not auto:
                ui.message(_tr("Media is OFF"))
            return
            
        files, idx = self._get_playlist_files()
        if not files:
            if not auto:
                ui.message(_tr("No media files found"))
            return
            
        if len(files) == 1:
            next_idx = 0
        else:
            candidates = [i for i in range(len(files)) if i != idx]
            next_idx = random.choice(candidates)
            
        target = files[next_idx]
        self._current_file = target
        self._last_known_file = target
        self._saved_position = 0
        self._was_playing = False
        self._player.reset_saved_position()
        self._player.stop()
        self._player.play(target, 0)
        self._pending_new_file = None
        prefix = _tr("Playing") if auto else _tr("Random")
        ui.message(f"{prefix}: {os.path.basename(target)}")

    def _doTogglePlayMode(self):
        if not self.isEnabled:
            ui.message(_tr("Media is OFF"))
            return
            
        mode_name = self._player.cycle_play_mode()
        ui.message(mode_name)

    def _handle_end_reached(self):
        if not self.isEnabled:
            return
            
        mode = self._player.play_mode
        if mode == "repeat":
            if self._current_file and os.path.exists(self._current_file):
                self._player.stop()
                self._player.play(self._current_file, 0)
        elif mode == "all":
            self._doNextTrack(auto=True)
        elif mode == "random":
            self._doRandomTrack(auto=True)
        elif mode == "single":
            if self._player.auto_player:
                self._doNextTrack(auto=True)
            else:
                self._player.stop()

    # ============================================
    # کلیدهای NVDA
    # ============================================

    __gestures = {
        "kb:nvda+shift+control+m": "toggle"
    }

    @script(
        description="Enable/Disable MediaPlayer",
        category="MediaPlayer",
        gesture="kb:nvda+shift+control+m"
    )
    def script_toggle(self, gesture):
        if self.isEnabled:
            self.disable()
        else:
            self.enable()

    def _doSelectFolder(self):
        if not self.isEnabled:
            return
            
        import wx
        import gui
        import ui
        
        def run_dir_dlg():
            self._dialog_open = True
            try:
                gui.mainFrame.prePopup()
                dlg = wx.DirDialog(
                    gui.mainFrame,
                    message=_tr("Select folder to load media files"),
                    style=wx.DD_DEFAULT_STYLE | wx.DD_DIR_MUST_EXIST
                )
                dlg.Raise()
                if dlg.ShowModal() == wx.ID_OK:
                    folder_path = dlg.GetPath()
                    if folder_path and os.path.isdir(folder_path):
                        ext_list = SUPPORTED_EXTENSIONS
                        found_files = []
                        for root, dirs, files in os.walk(folder_path):
                            for f in files:
                                if any(f.lower().endswith(ext) for ext in ext_list):
                                    found_files.append(os.path.join(root, f))
                                    
                        if not found_files:
                            ui.message(_tr("No media files found in selected folder"))
                        else:
                            def _nat_key(s):
                                rel = os.path.relpath(s, folder_path)
                                return [int(text) if text.isdigit() else text.lower() for text in re.split(r'(\d+)', rel)]
                            found_files.sort(key=_nat_key)
                            
                            self._custom_playlist = found_files
                            self._last_explorer_focus = get_selected_file_path()
                            if self._player.play_mode == "random":
                                target = random.choice(found_files)
                            else:
                                target = found_files[0]
                            self._current_file = target
                            self._last_known_file = target
                            self._saved_position = 0
                            self._was_playing = False
                            self._player.reset_saved_position()
                            self._player.stop()
                            self._player.play(target, 0)
                            self._pending_new_file = None
                            ui.message(_tr("Loaded {count} files. Playing: {name}").format(count=len(found_files), name=os.path.basename(target)))
                dlg.Destroy()
                gui.mainFrame.postPopup()
            finally:
                self._dialog_open = False
                
        wx.CallAfter(run_dir_dlg)

    def _doSelectFile(self):
        if not self.isEnabled:
            return

        import wx
        import gui
        import ui

        plugin_self = self

        def run_file_dlg():
            self._dialog_open = True
            state = {"last_file": None, "previewed": False}
            try:
                gui.mainFrame.prePopup()
                exts_pattern = ";".join(f"*{ext}" for ext in SUPPORTED_EXTENSIONS)
                wildcard = f"Media files ({exts_pattern})|{exts_pattern}|All files (*.*)|*.*"
                dlg = wx.FileDialog(
                    gui.mainFrame,
                    message=_tr("Select media file to play"),
                    wildcard=wildcard,
                    style=wx.FD_OPEN | wx.FD_FILE_MUST_EXIST
                )

                class AutoPlayHook(wx.FileDialogCustomizeHook):
                    def __init__(self):
                        super().__init__()
                        self.cb = None
                        self.auto_play = False

                    def AddCustomControls(self, customizer):
                        self.cb = customizer.AddCheckBox(_tr("Auto play"))
                        self.cb.SetValue(False)
                        self.cb.Bind(wx.EVT_CHECKBOX, self.on_cb)

                    def on_cb(self, evt):
                        self.auto_play = self.cb.GetValue()
                        if not self.auto_play and state["previewed"]:
                            plugin_self._player.stop()
                            state["previewed"] = False
                            state["last_file"] = None
                        elif self.auto_play:
                            self.UpdateCustomControls()

                    def UpdateCustomControls(self):
                        if not self.cb:
                            return
                        self.auto_play = self.cb.GetValue()
                        if not self.auto_play:
                            return
                        try:
                            cur_path = dlg.GetCurrentlySelectedFilename()
                            if cur_path and os.path.isfile(cur_path) and cur_path != state["last_file"]:
                                state["last_file"] = cur_path
                                state["previewed"] = True
                                plugin_self._player.play(cur_path, 0)
                        except Exception:
                            pass

                    def TransferDataFromCustomControls(self):
                        if self.cb:
                            self.auto_play = self.cb.GetValue()

                hook = AutoPlayHook()
                dlg.SetCustomizeHook(hook)

                dlg.Raise()
                res = dlg.ShowModal()

                if res == wx.ID_OK:
                    file_path = dlg.GetPath()
                    if file_path and os.path.isfile(file_path):
                        self._custom_playlist = None
                        self._current_file = file_path
                        self._last_known_file = file_path
                        self._saved_position = 0
                        self._was_playing = False
                        self._player.reset_saved_position()
                        self._player.stop()
                        self._player.play(file_path, 0)
                        self._pending_new_file = None
                        ui.message(f"{_tr('Playing')} {os.path.basename(file_path)}")
                elif state["previewed"]:
                    self._player.stop()

                dlg.Destroy()
                gui.mainFrame.postPopup()
            finally:
                self._dialog_open = False

        wx.CallAfter(run_file_dlg)

    def _doSelectDevice(self):
        if not self.isEnabled:
            return
            
        self._player._init_vlc()
        if not self._player.player:
            import ui
            ui.message("VLC not initialized")
            return
            
        devices = []
        dev_ids = []
        
        dev_list = self._player.player.audio_output_device_enum()
        while dev_list:
            d = dev_list.contents
            dev_ids.append(d.device)
            desc_str = d.description.decode('utf-8')
            if self._player.output_device and d.device == self._player.output_device:
                desc_str += f" {_tr('(Selected)')}"
            elif not self._player.output_device and d.device == b'':
                desc_str += f" {_tr('(Selected)')}"
            
            if d.device == b'':
                desc_str += f" {_tr('[Default Device]')}"
            
            devices.append(desc_str)
            dev_list = d.next
            
        import wx
        import gui
        import ui
        
        class DeviceDialog(wx.Dialog):
            def __init__(self, parent, current_dev, dual_out):
                super().__init__(parent, title=_tr("Audio Output Device"))
                mainSizer = wx.BoxSizer(wx.VERTICAL)
                
                lbl = wx.StaticText(self, label=_tr("Select Output Line:"))
                mainSizer.Add(lbl, 0, wx.ALL, 5)
                
                self.devList = wx.ListBox(self, choices=devices)
                try:
                    if current_dev in dev_ids:
                        self.devList.SetSelection(dev_ids.index(current_dev))
                    else:
                        self.devList.SetSelection(0)
                except:
                    pass
                mainSizer.Add(self.devList, 1, wx.EXPAND | wx.ALL, 5)
                
                self.cbDual = wx.CheckBox(self, label=_tr("Play on both selected device and System Default"))
                self.cbDual.SetValue(dual_out)
                mainSizer.Add(self.cbDual, 0, wx.ALL, 5)
                
                btnSizer = self.CreateButtonSizer(wx.OK | wx.CANCEL)
                mainSizer.Add(btnSizer, 0, wx.EXPAND | wx.ALL, 5)
                
                self.SetSizer(mainSizer)
                self.Fit()
                self.CenterOnScreen()
                wx.CallAfter(self.devList.SetFocus)
                
        def run_dlg():
            self._dialog_open = True
            try:
                dlg = DeviceDialog(gui.mainFrame, self._player.output_device, self._player.dual_output)
                gui.mainFrame.prePopup()
                dlg.Raise()
                if dlg.ShowModal() == wx.ID_OK:
                    idx = dlg.devList.GetSelection()
                    if idx >= 0:
                        selected_id = dev_ids[idx]
                        dual = dlg.cbDual.GetValue()
                        self._player.set_output_device(selected_id, dual)
                        ui.message(_tr("Audio device updated"))
                gui.mainFrame.postPopup()
                dlg.Destroy()
            finally:
                self._dialog_open = False
            
        wx.CallAfter(run_dlg)

    def _doJumpToTime(self):
        if not self.isEnabled:
            ui.message(_tr("Media is OFF"))
            return
        if not self._player or not self._player.is_playing:
            ui.message(_tr("Nothing playing"))
            return
            
        import wx
        import gui
        import ui
        
        def run_jump_dlg():
            self._dialog_open = True
            try:
                cur_pos = self._player.get_position()
                duration = self._player.get_duration()
                cur_str = format_time(cur_pos)
                dur_str = format_time(duration)
                
                prompt_msg = _tr("Enter time to jump (e.g. 20, 2:34, 1:05:30):\nCurrent: {cur} / Total: {dur}").format(cur=cur_str, dur=dur_str)
                
                gui.mainFrame.prePopup()
                dlg = wx.TextEntryDialog(
                    gui.mainFrame,
                    message=prompt_msg,
                    caption=_tr("Jump to Time")
                )
                dlg.Raise()
                if dlg.ShowModal() == wx.ID_OK:
                    val = dlg.GetValue()
                    if val and val.strip():
                        target_sec = parse_time_input(val, duration=duration, current_pos=cur_pos)
                        if target_sec is not None:
                            ok, new_pos = self._player.set_time_position(target_sec)
                            if ok:
                                ui.message(format_time(new_pos))
                            else:
                                ui.message(format_time(target_sec))
                        else:
                            ui.message(_tr("Invalid time format"))
                dlg.Destroy()
                gui.mainFrame.postPopup()
            finally:
                self._dialog_open = False
                
        wx.CallAfter(run_jump_dlg)

