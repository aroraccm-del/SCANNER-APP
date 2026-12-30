import glob
import json
import math
import os
import re
import struct
import threading
import time
import urllib.parse
import wave
import webbrowser
from collections import Counter

from kivy.app import App
from kivy.clock import Clock
from kivy.core.window import Window
from kivy.graphics import Color, Line, RoundedRectangle
from kivy.uix.boxlayout import BoxLayout
from kivy.uix.button import Button
from kivy.uix.checkbox import CheckBox
from kivy.uix.filechooser import FileChooserIconView
from kivy.uix.gridlayout import GridLayout
from kivy.uix.label import Label
from kivy.uix.popup import Popup
from kivy.uix.screenmanager import Screen, ScreenManager, SlideTransition
from kivy.uix.scrollview import ScrollView
from kivy.uix.spinner import Spinner
from kivy.uix.textinput import TextInput
from kivy.utils import platform

try:
    from kivy.core.audio import SoundLoader
except Exception:
    SoundLoader = None

if platform == "android":
    try:
        from plyer import vibrator
    except ImportError:
        vibrator = None
else:
    vibrator = None
    import tkinter as tk
    from tkinter import filedialog

from openpyxl import Workbook, load_workbook

try:
    import requests
except ImportError:
    import json as _json
    import urllib.error as _urlerr
    import urllib.parse as _urlparse
    import urllib.request as _urlreq
    import uuid as _uuid

    class _MiniResponse:
        def __init__(self, status, body):
            self.status_code = status
            self.text = body.decode("utf-8", "replace")

        def json(self):
            return _json.loads(self.text)

    class _MiniRequests:
        @staticmethod
        def _send(req, timeout):
            try:
                with _urlreq.urlopen(req, timeout=timeout) as r:
                    return _MiniResponse(r.status, r.read())
            except _urlerr.HTTPError as e:
                return _MiniResponse(e.code, e.read() or b"")

        def get(self, url, params=None, timeout=5, **kw):
            if params:
                url += ("&" if "?" in url else "?") + _urlparse.urlencode(params)
            return self._send(_urlreq.Request(url, method="GET"), timeout)

        def post(self, url, json=None, data=None, files=None, timeout=5, **kw):
            headers = {}
            if files:
                boundary = _uuid.uuid4().hex
                body = b""
                for k, v in (data or {}).items():
                    body += f'--{boundary}\r\nContent-Disposition: form-data; name="{k}"\r\n\r\n{v}\r\n'.encode()
                for k, (fname, fobj) in files.items():
                    body += (
                        f'--{boundary}\r\nContent-Disposition: form-data; name="{k}"; filename="{fname}"\r\n'
                        f'Content-Type: application/octet-stream\r\n\r\n'
                    ).encode() + fobj.read() + b"\r\n"
                body += f"--{boundary}--\r\n".encode()
                headers["Content-Type"] = f"multipart/form-data; boundary={boundary}"
            elif json is not None:
                body = _json.dumps(json).encode("utf-8")
                headers["Content-Type"] = "application/json"
            elif data:
                body = _urlparse.urlencode(data).encode("utf-8")
                headers["Content-Type"] = "application/x-www-form-urlencoded"
            else:
                body = b""
            return self._send(_urlreq.Request(url, data=body, headers=headers, method="POST"), timeout)

    requests = _MiniRequests()


APP_VERSION = "1.3-reviewed"

BASE_FIELDS = [
    ("heat", "Heat No", 1),
    ("grade", "Grade", 2),
    ("section", "Section", 3),
    ("length", "Length", 4),
    ("bloom", "Billet ID / Bloom", 5),
    ("status", "Status", 6),
    ("location", "Current Location", 7),
    ("entry_type", "Entry Type Tag", 8),
    ("separation", "Separation Status", 9),
    ("supervisor", "Shift Supervisor", 10),
    ("timestamp", "Timestamp", 11),
]

LOCKED_FIELD_KEYS = {"heat", "bloom", "status", "timestamp"}

THEMES = {
    "dark": {
        "bg": (0.055, 0.090, 0.149, 1),
        "bg2": (0.078, 0.129, 0.220, 1),
        "card": (0.102, 0.165, 0.271, 1),
        "field": (0.043, 0.075, 0.133, 1),
        "line": (0.165, 0.239, 0.376, 1),
        "text": (0.918, 0.941, 0.984, 1),
        "muted": (0.561, 0.639, 0.769, 1),
        "accent": (1.0, 0.478, 0.102, 1),
        "accent_ink": (0.106, 0.051, 0.0, 1),
        "produced": (0.220, 0.820, 0.690, 1),
        "dispatched": (0.416, 0.663, 1.0, 1),
        "separated": (0.718, 0.608, 1.0, 1),
        "ok": (0.290, 0.871, 0.502, 1),
        "bad": (1.0, 0.353, 0.373, 1),
        "warn": (1.0, 0.761, 0.278, 1),
    },
    "light": {
        "bg": (0.933, 0.949, 0.973, 1),
        "bg2": (0.890, 0.914, 0.953, 1),
        "card": (1.0, 1.0, 1.0, 1),
        "field": (0.957, 0.969, 0.988, 1),
        "line": (0.788, 0.827, 0.894, 1),
        "text": (0.078, 0.129, 0.227, 1),
        "muted": (0.337, 0.420, 0.561, 1),
        "accent": (0.910, 0.384, 0.039, 1),
        "accent_ink": (1.0, 1.0, 1.0, 1),
        "produced": (0.059, 0.616, 0.502, 1),
        "dispatched": (0.184, 0.435, 0.878, 1),
        "separated": (0.478, 0.322, 0.878, 1),
        "ok": (0.090, 0.580, 0.290, 1),
        "bad": (0.839, 0.176, 0.208, 1),
        "warn": (0.725, 0.478, 0.0, 1),
    },
}


class CardBox(BoxLayout):
    def __init__(self, fill_key="card", border_key="line", radius=12, **kwargs):
        super().__init__(**kwargs)
        self._fill_key = fill_key
        self._border_key = border_key
        self._radius = radius
        with self.canvas.before:
            self._fill_color = Color(0.1, 0.16, 0.27, 1)
            self._rect = RoundedRectangle(pos=self.pos, size=self.size, radius=[radius])
            self._line_color = Color(0.16, 0.24, 0.38, 1)
            self._line = Line(rounded_rectangle=(self.x, self.y, self.width, self.height, radius), width=1.1)
        self.bind(pos=self._sync, size=self._sync)

    def _sync(self, *args):
        self._rect.pos = self.pos
        self._rect.size = self.size
        self._line.rounded_rectangle = (self.x, self.y, self.width, self.height, self._radius)

    def apply_theme(self, pal):
        self._fill_color.rgba = pal[self._fill_key]
        self._line_color.rgba = pal[self._border_key]


class ScannerApp(App):
    def build_config(self, config):
        config.setdefaults(
            "AppConfigs",
            {
                "selected_ip": "192.168.1.50",
                "selected_port": "5000",
                "active_mode": "Production",
                "dispatch_location": "Rolling Mill-1",
                "default_folder": self.get_system_default_download_folder(),
                "device_id": "SCANNER_01",
                "device_location": "Cooling Bed S1",
                "is_registered": "false",
                "theme_name": "dark",
                "show_scan_box": "false",
                "sep_rules": "",
                "dispatch_source": "Local Database",
                "field_schema": "",
                "slip_company_name": "Arora Iron & Steel R/M",
                "slip_custom_fields": "[]",
            },
        )

    def get_system_default_download_folder(self):
        if platform == "android":
            from android.storage import primary_external_storage_path

            return os.path.join(primary_external_storage_path(), "Download")
        return os.path.join(os.path.expanduser("~"), "OneDrive", "Desktop", "Download")

    def has_all_files_access(self):
        if platform != "android":
            return True
        try:
            from jnius import autoclass

            if autoclass("android.os.Build$VERSION").SDK_INT < 30:
                return True
            return bool(autoclass("android.os.Environment").isExternalStorageManager())
        except Exception:
            return True

    def ensure_storage_permission(self):
        if platform != "android":
            return
        try:
            from android.permissions import Permission, request_permissions

            request_permissions([Permission.READ_EXTERNAL_STORAGE, Permission.WRITE_EXTERNAL_STORAGE])
        except Exception:
            pass
        try:
            if self.has_all_files_access():
                return
            from jnius import autoclass

            Intent = autoclass("android.content.Intent")
            Settings = autoclass("android.provider.Settings")
            Uri = autoclass("android.net.Uri")
            activity = autoclass("org.kivy.android.PythonActivity").mActivity
            self.set_toast("Allow management of all files ON karo, phir app wapas kholo")
            try:
                intent = Intent(Settings.ACTION_MANAGE_APP_ALL_FILES_ACCESS_PERMISSION)
                intent.setData(Uri.parse("package:" + activity.getPackageName()))
                activity.startActivity(intent)
            except Exception:
                activity.startActivity(Intent(Settings.ACTION_MANAGE_ALL_FILES_ACCESS_PERMISSION))
        except Exception:
            pass

    def on_start(self):
        Clock.schedule_once(lambda dt: self.ensure_storage_permission(), 1.5)
        Window.bind(on_key_down=self._on_window_key_down)

    def _on_window_key_down(self, window, keycode, scancode, codepoint, modifiers):
        if self.is_popup_open or self.sm.current != "home":
            return False
        if self.show_scan_box and self.barcode.focus:
            return False
        now = time.time()
        if codepoint and codepoint.isprintable():
            # purani adhoori keystroke (4+ sec nahi, 0.6 sec se zyada gap) ka kachra hatao
            if now - getattr(self, "_hidden_last_key", 0) > 0.6:
                self._hidden_scan_buf = ""
            self._hidden_last_key = now
            self._hidden_scan_buf += codepoint
            if self._hidden_scan_buf.count("/") >= 4:
                # scanner ke baaki akshar (billet no, extra fields) aane do: 0.15s shaanti ke baad process
                ev = getattr(self, "_hidden_flush_ev", None)
                if ev:
                    ev.cancel()
                self._hidden_flush_ev = Clock.schedule_once(self._flush_hidden_scan, 0.15)
            return True
        if keycode in (13, 271) and "/" in self._hidden_scan_buf:
            self._flush_hidden_scan(0)
            return True
        return False

    def _flush_hidden_scan(self, dt):
        ev = getattr(self, "_hidden_flush_ev", None)
        if ev:
            ev.cancel()
        self._hidden_flush_ev = None
        payload = self._hidden_scan_buf.strip()
        self._hidden_scan_buf = ""
        if payload.count("/") >= 4:
            self.process_scan_data(payload, type_tag="Scanned")

    def get_palette(self):
        return THEMES.get(self.theme_name, THEMES["dark"])

    def load_field_schema(self):
        default_schema = [
            {"key": k, "header": h, "col": c, "source": k, "default": "", "blank_mode": "blank", "custom": False, "enabled": True}
            for k, h, c in BASE_FIELDS
        ]
        try:
            raw = self.config.get("AppConfigs", "field_schema").strip()
            if not raw:
                return default_schema
            loaded = json.loads(raw)
            if not isinstance(loaded, list) or not loaded:
                return default_schema
            by_key = {item.get("key"): item for item in loaded if isinstance(item, dict) and item.get("key")}
            merged = []
            for base in default_schema:
                item = by_key.pop(base["key"], None)
                if item:
                    merged.append(
                        {
                            "key": base["key"],
                            "header": str(item.get("header") or base["header"]).strip(),
                            "col": max(1, int(item.get("col") or base["col"])),
                            "source": base["key"],
                            "default": str(item.get("default", "")),
                            "blank_mode": "na" if item.get("blank_mode") == "na" else "blank",
                            "custom": False,
                            "enabled": True if base["key"] in LOCKED_FIELD_KEYS else bool(item.get("enabled", True)),
                        }
                    )
                else:
                    merged.append(dict(base))
            next_col = max([m["col"] for m in merged] + [11]) + 1
            for item in loaded:
                if not isinstance(item, dict):
                    continue
                k = str(item.get("key", "")).strip()
                if not k or k in {m["key"] for m in merged}:
                    continue
                merged.append(
                    {
                        "key": k,
                        "header": str(item.get("header") or k).strip(),
                        "col": max(1, int(item.get("col") or next_col)),
                        "source": str(item.get("source") or "blank"),
                        "default": str(item.get("default", "")),
                        "blank_mode": "na" if item.get("blank_mode") == "na" else "blank",
                        "custom": True,
                        "enabled": bool(item.get("enabled", True)),
                    }
                )
                next_col += 1
            merged.sort(key=lambda x: (x["col"], 0 if not x["custom"] else 1))
            return merged
        except Exception:
            return default_schema

    def save_field_schema(self, schema):
        self.field_schema = schema
        self.config.set("AppConfigs", "field_schema", json.dumps(schema))
        self.config.write()

    def load_slip_custom_fields(self):
        try:
            raw = self.config.get("AppConfigs", "slip_custom_fields").strip()
            data = json.loads(raw) if raw else []
            return [x for x in data if isinstance(x, dict) and x.get("label")]
        except Exception:
            return []

    def save_slip_custom_fields(self, fields):
        self.slip_custom_fields = fields
        self.config.set("AppConfigs", "slip_custom_fields", json.dumps(fields))
        self.config.write()

    def build_row_dict(self, base_row, custom_values=None):
        custom_values = dict(custom_values or {})
        row11 = list(base_row[:11]) + ["None"] * max(0, 11 - len(base_row))
        vals = {
            "heat": str(row11[0]),
            "grade": str(row11[1]),
            "section": str(row11[2]),
            "length": str(row11[3]),
            "bloom": str(row11[4]),
            "status": str(row11[5]),
            "location": str(row11[6]),
            "entry_type": str(row11[7]),
            "separation": str(row11[8]),
            "supervisor": str(row11[9]),
            "timestamp": str(row11[10]),
            "device_id": str(self.device_id),
            "blank": "",
        }
        custom_map = {}
        for f in self.field_schema:
            if f["custom"]:
                k = f["key"]
                if k in custom_values and str(custom_values[k]).strip():
                    v = str(custom_values[k]).strip()
                else:
                    src = f.get("source", "blank")
                    v = vals.get(src, "") if src != "blank" else ""
                    if not str(v).strip():
                        d = str(f.get("default", "")).strip()
                        v = d if d else ("N/A" if f.get("blank_mode") == "na" else "")
                custom_map[k] = v
        return row11 + [custom_map]

    def get_row_custom(self, row):
        if len(row) > 11 and isinstance(row[11], dict):
            return row[11]
        return {}

    def build(self):
        if platform != "android":
            Window.size = (410, 820)

        self.scan_data = []
        self.duplicates = set()
        self.session_scans_count = 0
        self._hidden_scan_buf = ""

        cfg = self.config
        self.selected_file_type = ".xlsx"
        self.selected_ip = cfg.get("AppConfigs", "selected_ip")
        self.selected_port = cfg.get("AppConfigs", "selected_port")
        self.active_mode = cfg.get("AppConfigs", "active_mode")
        self.dispatch_location = cfg.get("AppConfigs", "dispatch_location")
        self.default_folder = cfg.get("AppConfigs", "default_folder")
        self.device_id = cfg.get("AppConfigs", "device_id")
        self.device_location = cfg.get("AppConfigs", "device_location")
        self.is_registered = cfg.get("AppConfigs", "is_registered") == "true"
        self.theme_name = cfg.get("AppConfigs", "theme_name") or "dark"
        self.show_scan_box = cfg.get("AppConfigs", "show_scan_box") == "true"
        self.sep_rules = self.load_sep_rules()
        self.field_schema = self.load_field_schema()
        self.slip_company_name = cfg.get("AppConfigs", "slip_company_name") or "Arora Iron & Steel R/M"
        self.slip_custom_fields = self.load_slip_custom_fields()

        self.dispatch_source = cfg.get("AppConfigs", "dispatch_source") or "Local Database"
        self.dash_imported = set()
        self._dash_fail_ts = 0
        self.pending_lock = threading.Lock()
        self.pending_flush_lock = threading.Lock()
        self.pending_file = os.path.join(self.user_data_dir, "pending_dispatch.json")
        self.pending_dispatch = []
        self.load_pending_dispatch()

        self.dash_online = None
        self._offline_since = None
        self.db_access = False
        self.allow_local_close = False
        self._autosave_ev = None
        self._link_text = ""
        self._siren = None
        self._prev_volume = None
        self.siren_path = os.path.join(self.user_data_dir, "siren.wav")
        self.generate_siren_file()

        self._alarm_shown_id = ""
        self._alarm_popup = None
        self._alarm_flash_ev = None
        self._alarm_prev_popup = False

        self.enable_ip_push = True
        self.active_supervisor = "None"
        self.last_input_time = 0
        self.is_manual_entry = False
        self.last_captured_grade = "20MnCr5"
        self.last_captured_section = "160X160"
        self.last_captured_length = "6.0"
        self.rep_cust_name = "Highway Indust."
        self.rep_front_discard = "750"
        self.rep_end_discard = "850"
        self.rep_cooling_type = "Fast Fan Cooling"
        self.rep_source_mode = "1. Use Current Live Scan"
        self.is_popup_open = False
        self._themed_cards = []

        if not os.path.exists(self.default_folder):
            os.makedirs(self.default_folder)

        self.load_dispatch_locations_from_storage()
        self.load_supervisors_from_storage()

        self.sm = ScreenManager(transition=SlideTransition(duration=0.18))
        self.home_screen = Screen(name="home")
        self.settings_screen = Screen(name="settings")
        self.rules_screen = Screen(name="rules")

        self._build_home_ui()
        self.sm.add_widget(self.home_screen)
        self.sm.add_widget(self.settings_screen)
        self.sm.add_widget(self.rules_screen)
        self.apply_theme(self.theme_name)

        if not self.is_registered:
            Clock.schedule_once(self.open_device_registration_popup, 0.3)

        threading.Thread(target=self.start_background_polling_worker, daemon=True).start()
        Clock.schedule_once(self.lock_focus_on_input, 0.6)
        return self.sm

    def register_card(self, card):
        self._themed_cards.append(card)
        return card

    def apply_theme(self, theme_name):
        self.theme_name = "light" if theme_name == "light" else "dark"
        pal = self.get_palette()
        Window.clearcolor = pal["bg"]
        for c in self._themed_cards:
            c.apply_theme(pal)
        if hasattr(self, "lbl_title"):
            self.lbl_title.color = pal["text"]
            self.lbl_sub.color = pal["muted"]
            self.lbl_heat_lab.color = pal["muted"]
            self.filename.color = pal["text"]
            self.filename.background_color = (0, 0, 0, 0)
            self.count_label.color = pal["accent"]
            self.cnt_sub.color = pal["muted"]
            self.last_label.color = pal["text"]
            self.scan_lab.color = pal["muted"]
            self.barcode.color = pal["text"]
            self.barcode.background_color = pal["field"]
            self.toast_lbl.color = pal["text"]
            self.paste_btn.background_color = pal["accent"] if self.show_scan_box else pal["card"]
            self.paste_btn.color = pal["accent_ink"] if self.show_scan_box else pal["text"]
            self.settings_btn.background_color = pal["card"]
            self.settings_btn.color = pal["text"]
            self.clear_heat_btn.background_color = pal["card"]
            self.clear_heat_btn.color = pal["bad"]
            self.undo_btn.background_color = pal["card"]
            self.undo_btn.color = pal["warn"]
            self.report_btn.background_color = pal["card"]
            self.report_btn.color = pal["dispatched"]
            self.save_btn.background_color = pal["accent"]
            self.save_btn.color = pal["accent_ink"]
            for b in self.tile_btns:
                b.background_color = pal["card"]
                b.color = pal["text"]
            self._refresh_chips_and_rows()

    def _build_home_ui(self):
        root = BoxLayout(orientation="vertical", padding=10, spacing=8)

        bar = BoxLayout(orientation="horizontal", size_hint_y=None, height=54, spacing=8)
        title_box = BoxLayout(orientation="vertical")
        self.lbl_title = Label(text="Billet Scanner", font_size="19sp", bold=True, halign="left", valign="middle")
        self.lbl_sub = Label(text=f"{self.device_id}, {self.device_location}", font_size="12sp", halign="left", valign="middle")
        self.lbl_title.bind(size=lambda i, s: setattr(i, "text_size", s))
        self.lbl_sub.bind(size=lambda i, s: setattr(i, "text_size", s))
        title_box.add_widget(self.lbl_title)
        title_box.add_widget(self.lbl_sub)
        bar.add_widget(title_box)

        self.paste_btn = Button(text="Paste", size_hint_x=None, width=78, font_size="13sp", bold=True)
        self.paste_btn.bind(on_release=self.toggle_scan_box)
        self.settings_btn = Button(text="Settings", size_hint_x=None, width=92, font_size="13sp", bold=True)
        self.settings_btn.bind(on_release=self.open_settings_screen)
        bar.add_widget(self.paste_btn)
        bar.add_widget(self.settings_btn)
        root.add_widget(bar)

        chips = BoxLayout(orientation="horizontal", size_hint_y=None, height=30, spacing=6)
        self.chip_link = self.register_card(CardBox("card", "ok", 14, size_hint_x=0.45, padding=[8, 2]))
        self.chip_link_lbl = Label(text=f"Live: {self.device_id}", font_size="11sp", bold=True)
        self.chip_link.add_widget(self.chip_link_lbl)

        self.chip_mode = self.register_card(CardBox("card", "produced", 14, size_hint_x=0.27, padding=[8, 2]))
        self.chip_mode_lbl = Label(text=self.active_mode, font_size="11sp", bold=True)
        self.chip_mode.add_widget(self.chip_mode_lbl)

        self.chip_src = self.register_card(CardBox("card", "line", 14, size_hint_x=0.28, padding=[8, 2]))
        self.chip_src_lbl = Label(text="Local data", font_size="11sp", bold=True)
        self.chip_src.add_widget(self.chip_src_lbl)
        chips.add_widget(self.chip_link)
        chips.add_widget(self.chip_mode)
        chips.add_widget(self.chip_src)
        root.add_widget(chips)

        self.plate_card = self.register_card(CardBox("bg2", "line", 16, size_hint_y=None, height=86, padding=[14, 10]))
        plate_left = BoxLayout(orientation="vertical")
        self.lbl_heat_lab = Label(text="Active heat (locked)", font_size="12sp", halign="left", size_hint_y=None, height=20)
        self.lbl_heat_lab.bind(size=lambda i, s: setattr(i, "text_size", s))
        self.filename = TextInput(
            hint_text="Waiting for scan...",
            multiline=False,
            readonly=True,
            font_size="26sp",
            size_hint_y=None,
            height=42,
            padding=[0, 4, 0, 0],
            background_color=(0, 0, 0, 0),
            border=(0, 0, 0, 0),
        )
        plate_left.add_widget(self.lbl_heat_lab)
        plate_left.add_widget(self.filename)
        self.clear_heat_btn = Button(text="Clear", size_hint=(None, None), size=(76, 38), font_size="13sp", bold=True)
        self.clear_heat_btn.bind(on_release=self.confirm_clear_active_heat)
        self.plate_card.add_widget(plate_left)
        self.plate_card.add_widget(self.clear_heat_btn)
        root.add_widget(self.plate_card)

        cnt_row = BoxLayout(orientation="horizontal", size_hint_y=None, height=58, spacing=12)
        self.count_label = Label(text="0", font_size="38sp", bold=True, size_hint_x=None, width=78)
        cnt_info = BoxLayout(orientation="vertical")
        self.cnt_sub = Label(text="billets in this heat", font_size="12sp", halign="left")
        self.last_label = Label(text="Last: None", font_size="13sp", bold=True, halign="left")
        self.cnt_sub.bind(size=lambda i, s: setattr(i, "text_size", s))
        self.last_label.bind(size=lambda i, s: setattr(i, "text_size", s))
        cnt_info.add_widget(self.cnt_sub)
        cnt_info.add_widget(self.last_label)
        cnt_row.add_widget(self.count_label)
        cnt_row.add_widget(cnt_info)
        root.add_widget(cnt_row)

        self.scan_box_card = self.register_card(CardBox("field", "line", 12, orientation="vertical", padding=8, spacing=4))
        self.scan_lab = Label(text="Scan ya paste (Heat/Grade/Section/Length/Billet)", font_size="11sp", halign="left", size_hint_y=None, height=18)
        self.scan_lab.bind(size=lambda i, s: setattr(i, "text_size", s))
        self.barcode = TextInput(hint_text="Paste data here...", multiline=False, font_size="15sp", size_hint_y=None, height=38, padding=[8, 8, 8, 6])
        self.barcode.bind(text=self.on_text_change)
        self.scan_box_card.add_widget(self.scan_lab)
        self.scan_box_card.add_widget(self.barcode)
        root.add_widget(self.scan_box_card)

        self.list_card = self.register_card(CardBox("card", "line", 14, orientation="vertical", padding=6, size_hint_y=1))
        scroll = ScrollView(do_scroll_x=False)
        self.list_container = BoxLayout(orientation="vertical", size_hint_y=None, spacing=4)
        self.list_container.bind(minimum_height=self.list_container.setter("height"))
        scroll.add_widget(self.list_container)
        self.list_card.add_widget(scroll)
        root.add_widget(self.list_card)

        self._set_scan_box_visible(self.show_scan_box)

        tiles = GridLayout(cols=4, spacing=6, size_hint_y=None, height=46)
        self.open_btn = Button(text="Open file", font_size="12sp", bold=True)
        self.open_btn.bind(on_release=self.open_existing_file)
        self.dash_file_btn = Button(text="Dash file", font_size="12sp", bold=True)
        self.dash_file_btn.bind(on_release=self.open_dash_file_popup)
        self.manual_btn = Button(text="Manual", font_size="12sp", bold=True)
        self.manual_btn.bind(on_release=self.open_manual_entry_popup)
        self.bulk_sync_btn = Button(text="Smart sync", font_size="12sp", bold=True)
        self.bulk_sync_btn.bind(on_release=self.trigger_manual_bulk_sync)
        self.tile_btns = [self.open_btn, self.dash_file_btn, self.manual_btn, self.bulk_sync_btn]
        for b in self.tile_btns:
            tiles.add_widget(b)
        root.add_widget(tiles)

        cta = BoxLayout(orientation="horizontal", spacing=6, size_hint_y=None, height=48)
        self.undo_btn = Button(text="Undo", size_hint_x=0.25, font_size="14sp", bold=True)
        self.undo_btn.bind(on_release=self.undo_last_scan_row)
        self.report_btn = Button(text="Report", size_hint_x=0.28, font_size="14sp", bold=True)
        self.report_btn.bind(on_release=self.open_production_report_popup)
        self.save_btn = Button(text="Save Excel", size_hint_x=0.47, font_size="15sp", bold=True)
        self.save_btn.bind(on_release=self.save_file)
        cta.add_widget(self.undo_btn)
        cta.add_widget(self.report_btn)
        cta.add_widget(self.save_btn)
        root.add_widget(cta)

        self.toast_card = self.register_card(CardBox("card", "line", 10, size_hint_y=None, height=34, padding=[10, 4]))
        self.toast_lbl = Label(text=f"Mode: {self.active_mode} | Device: {self.device_id}", font_size="12sp", halign="left")
        self.toast_lbl.bind(size=lambda i, s: setattr(i, "text_size", s))
        self.toast_card.add_widget(self.toast_lbl)
        root.add_widget(self.toast_card)

        self.home_screen.add_widget(root)

    def _set_scan_box_visible(self, visible):
        self.show_scan_box = bool(visible)
        self._hidden_scan_buf = ""
        if self.show_scan_box:
            self.scan_box_card.opacity = 1
            self.scan_box_card.disabled = False
            self.scan_box_card.size_hint_y = None
            self.scan_box_card.height = 78
        else:
            self.scan_box_card.opacity = 0
            self.scan_box_card.disabled = True
            self.scan_box_card.size_hint_y = None
            self.scan_box_card.height = 0
        if hasattr(self, "paste_btn"):
            pal = self.get_palette()
            self.paste_btn.background_color = pal["accent"] if self.show_scan_box else pal["card"]
            self.paste_btn.color = pal["accent_ink"] if self.show_scan_box else pal["text"]

    def toggle_scan_box(self, instance=None):
        self._set_scan_box_visible(not self.show_scan_box)
        self.config.set("AppConfigs", "show_scan_box", "true" if self.show_scan_box else "false")
        self.config.write()

    def set_toast(self, text):
        self.message_text = text
        if hasattr(self, "toast_lbl"):
            self.toast_lbl.text = text

    @property
    def message(self):
        class _Msg:
            def __init__(self, app):
                self._app = app

            @property
            def text(self):
                return getattr(self._app, "message_text", "")

            @text.setter
            def text(self, val):
                self._app.set_toast(val)

        return _Msg(self)

    def _refresh_chips_and_rows(self):
        pal = self.get_palette()
        self.lbl_sub.text = f"{self.device_id}, {self.device_location}"
        self.chip_mode_lbl.text = self.active_mode
        self.chip_mode_lbl.color = pal["produced"] if self.active_mode == "Production" else pal["dispatched"]
        pending = len(self.pending_dispatch)
        src_txt = "Dash DB" if self.use_dash_db() else "Local data"
        if pending:
            src_txt += f" (P:{pending})"
        self.chip_src_lbl.text = src_txt
        self.chip_src_lbl.color = pal["warn"] if pending else pal["text"]
        self.lbl_heat_lab.text = "Active heat (locked)" if self.active_mode == "Production" else "Dispatching heat"
        self.cnt_sub.text = "billets produced in this heat" if self.active_mode == "Production" else "billets dispatched"
        self.refresh_history_ui()

    def refresh_history_ui(self):
        if not hasattr(self, "list_container"):
            return
        pal = self.get_palette()
        self.list_container.clear_widgets()
        for idx, row in enumerate(reversed(self.scan_data)):
            rbox = BoxLayout(orientation="horizontal", size_hint_y=None, height=34, padding=[6, 0], spacing=6)
            st = str(row[5])
            sep = f" [{row[8]}]" if len(row) > 8 and "OK" not in str(row[8]) else ""
            l_id = Label(text=f"{row[4]}  {row[6]}{sep}", font_size="12sp", bold=True, color=pal["text"], halign="left")
            l_id.bind(size=lambda i, s: setattr(i, "text_size", s))
            l_st = Label(text=st, font_size="11sp", bold=True, halign="right", size_hint_x=0.28)
            l_st.bind(size=lambda i, s: setattr(i, "text_size", s))
            if st.lower() == "dispatched":
                l_st.color = pal["dispatched"]
            elif st.lower() == "deleted":
                l_st.color = pal["bad"]
            elif "sep" in st.lower() or (len(row) > 8 and "sep" in str(row[8]).lower()):
                l_st.color = pal["separated"]
            else:
                l_st.color = pal["produced"]
            del_btn = Button(text="Delete", size_hint_x=None, width=62, font_size="11sp", background_color=pal["bad"], color=(1, 1, 1, 1))
            real_idx = len(self.scan_data) - 1 - idx
            del_btn.bind(on_release=lambda b, i=real_idx: self.ask_delete_billet(i))
            rbox.add_widget(l_id)
            rbox.add_widget(l_st)
            rbox.add_widget(del_btn)
            self.list_container.add_widget(rbox)

    def ask_delete_billet(self, idx):
        if idx < 0 or idx >= len(self.scan_data):
            return
        row = self.scan_data[idx]
        bloom = str(row[4])
        self.is_popup_open = True
        box = BoxLayout(orientation="vertical", padding=12, spacing=10)
        box.add_widget(Label(text=f"Billet {bloom} ko delete karna hai?", font_size="15sp", halign="center"))
        btns = BoxLayout(spacing=8, size_hint_y=None, height=46)
        b_del = Button(text="Delete", background_color=(0.82, 0.2, 0.22, 1), bold=True)
        b_can = Button(text="Cancel")
        btns.add_widget(b_del)
        btns.add_widget(b_can)
        box.add_widget(btns)
        pop = Popup(title="Confirm Delete", content=box, size_hint=(0.86, 0.34), auto_dismiss=False)

        def do_delete(btn):
            r = self.scan_data[idx]
            r[5] = "DELETED"
            r[6] = "Correction Box"
            r[7] = "Manual Delete"
            r[10] = time.strftime("%Y-%m-%d %H:%M:%S")
            self.trigger_network_push(r[0], r[4], "DELETED", "Correction Box", r[1], r[3])
            self.count_label.text = str(len(self.scan_data))
            self.refresh_history_ui()
            self.set_toast(f"Billet {bloom} deleted")
            self.is_popup_open = False
            pop.dismiss()

        b_del.bind(on_release=do_delete)
        b_can.bind(on_release=lambda b: (setattr(self, "is_popup_open", False), pop.dismiss()))
        pop.open()

    # Settings Screen
    def open_settings_screen(self, instance=None):
        self.is_popup_open = True
        pal = self.get_palette()
        self.settings_screen.clear_widgets()
        root = BoxLayout(orientation="vertical", padding=10, spacing=8)

        hdr = BoxLayout(orientation="horizontal", size_hint_y=None, height=48, spacing=8)
        h_lbl = Label(text="Settings", font_size="18sp", bold=True, color=pal["text"], halign="left")
        h_lbl.bind(size=lambda i, s: setattr(i, "text_size", s))
        hdr.add_widget(h_lbl)
        root.add_widget(hdr)

        scroll = ScrollView(do_scroll_x=False)
        body = BoxLayout(orientation="vertical", size_hint_y=None, spacing=8, padding=[2, 4])
        body.bind(minimum_height=body.setter("height"))

        def add_section(title):
            lbl = Label(text=title, font_size="13sp", bold=True, color=pal["accent"], size_hint_y=None, height=24, halign="left")
            lbl.bind(size=lambda i, s: setattr(i, "text_size", s))
            body.add_widget(lbl)

        def add_row(label_txt, widget, h=42):
            row = BoxLayout(orientation="horizontal", size_hint_y=None, height=h, spacing=8)
            lbl = Label(text=label_txt, font_size="13sp", color=pal["text"], size_hint_x=0.45, halign="left")
            lbl.bind(size=lambda i, s: setattr(i, "text_size", s))
            row.add_widget(lbl)
            row.add_widget(widget)
            body.add_widget(row)

        add_section("Device & Display")
        dev_id_in = TextInput(text=self.device_id, multiline=False, font_size="13sp", padding=[8, 9, 8, 6])
        dev_loc_in = TextInput(text=self.device_location, multiline=False, font_size="13sp", padding=[8, 9, 8, 6])
        theme_sp = Spinner(text=self.theme_name, values=("dark", "light"), font_size="13sp")
        scan_chk = CheckBox(active=self.show_scan_box, size_hint_x=None, width=48)
        rules_btn = Button(text=f"Configure ({len(self.sep_rules)} rules)", font_size="13sp", bold=True)
        rules_btn.bind(on_release=self.open_rules_screen)
        add_row("Device ID", dev_id_in)
        add_row("Location", dev_loc_in)
        add_row("Theme", theme_sp)
        add_row("Show Scan Box", scan_chk)
        add_row("Separation Rules", rules_btn)

        add_section("Mode, Storage & Steel Dash")
        mode_sp = Spinner(text=self.active_mode, values=("Production", "Dispatch"), font_size="13sp")
        src_sp = Spinner(text=self.dispatch_source, values=("Local Database", "Steel Dash Database"), font_size="13sp")
        yard_sp = Spinner(text=self.dispatch_location, values=tuple(self.locations_list), font_size="13sp")
        new_yard_in = TextInput(hint_text="New yard name (optional)", multiline=False, font_size="13sp", padding=[8, 9, 8, 6])
        ip_in = TextInput(text=self.selected_ip, multiline=False, font_size="13sp", padding=[8, 9, 8, 6])
        port_in = TextInput(text=self.selected_port, multiline=False, font_size="13sp", padding=[8, 9, 8, 6])
        folder_lbl = Label(text=self.default_folder, font_size="11sp", color=pal["muted"], halign="left")
        folder_lbl.bind(size=lambda i, s: setattr(i, "text_size", s))
        browse_btn = Button(text="Browse", size_hint_x=None, width=82, font_size="13sp")
        folder_row = BoxLayout(orientation="horizontal", spacing=6)
        folder_row.add_widget(folder_lbl)
        folder_row.add_widget(browse_btn)
        add_row("App Mode", mode_sp)
        add_row("Data Source", src_sp)
        add_row("Dispatch Yard", yard_sp)
        add_row("Add Yard", new_yard_in)
        add_row("Server IP", ip_in)
        add_row("Server Port", port_in)
        add_row("Excel Folder", folder_row, h=48)

        add_section("Excel & Fields")
        active_cnt = sum(1 for x in self.field_schema if x.get("enabled", True))
        self.excel_cols_btn = Button(text=f"Configure ({active_cnt}/{len(self.field_schema)} active)", font_size="13sp", bold=True)
        self.excel_cols_btn.bind(on_release=self.open_excel_columns_popup)
        add_row("Excel Columns", self.excel_cols_btn)

        def on_browse(btn):
            if platform != "android":
                r = tk.Tk()
                r.withdraw()
                chosen = filedialog.askdirectory(initialdir=self.default_folder)
                r.destroy()
                if chosen:
                    self.default_folder = chosen
                    folder_lbl.text = chosen
            else:
                box = BoxLayout(orientation="vertical", padding=8, spacing=8)
                fc = FileChooserIconView(dirselect=True, path=self.default_folder)
                sel = Button(text="Select Folder", size_hint_y=None, height=48)
                box.add_widget(fc)
                box.add_widget(sel)
                pop = Popup(title="Choose Folder", content=box, size_hint=(0.96, 0.92))
                sel.bind(
                    on_release=lambda x: (
                        setattr(self, "default_folder", fc.selection[0] if fc.selection else fc.path),
                        setattr(folder_lbl, "text", self.default_folder),
                        pop.dismiss(),
                    )
                )
                pop.open()

        browse_btn.bind(on_release=on_browse)
        scroll.add_widget(body)
        root.add_widget(scroll)

        foot = BoxLayout(orientation="horizontal", size_hint_y=None, height=50, spacing=8)
        save_btn = Button(text="Save Settings", background_color=pal["accent"], color=pal["accent_ink"], font_size="14sp", bold=True)
        cancel_btn = Button(text="Cancel", font_size="14sp")
        foot.add_widget(save_btn)
        foot.add_widget(cancel_btn)
        root.add_widget(foot)

        def save_all(btn):
            self.device_id = dev_id_in.text.strip().upper() or "SCANNER_01"
            self.device_location = dev_loc_in.text.strip() or "Cooling Bed S1"
            self.active_mode = mode_sp.text
            self.dispatch_source = src_sp.text
            new_yard = new_yard_in.text.strip()
            if new_yard:
                if new_yard not in self.locations_list:
                    self.locations_list.append(new_yard)
                    try:
                        with open(self.locations_file_path, "w") as f:
                            json.dump(self.locations_list, f)
                    except Exception:
                        pass
                self.dispatch_location = new_yard
            else:
                self.dispatch_location = yard_sp.text
            self.selected_ip = ip_in.text.strip()
            self.selected_port = port_in.text.strip()
            self.show_scan_box = scan_chk.active

            cfg = self.config
            cfg.set("AppConfigs", "device_id", self.device_id)
            cfg.set("AppConfigs", "device_location", self.device_location)
            cfg.set("AppConfigs", "selected_ip", self.selected_ip)
            cfg.set("AppConfigs", "selected_port", self.selected_port)
            cfg.set("AppConfigs", "active_mode", self.active_mode)
            cfg.set("AppConfigs", "dispatch_source", self.dispatch_source)
            cfg.set("AppConfigs", "dispatch_location", self.dispatch_location)
            cfg.set("AppConfigs", "default_folder", self.default_folder)
            cfg.set("AppConfigs", "theme_name", theme_sp.text)
            cfg.set("AppConfigs", "show_scan_box", "true" if self.show_scan_box else "false")
            cfg.write()

            self._set_scan_box_visible(self.show_scan_box)
            self.apply_theme(theme_sp.text)
            self.set_toast("Settings saved")
            self.is_popup_open = False
            self.sm.current = "home"

        cancel_btn.bind(on_release=lambda b: (setattr(self, "is_popup_open", False), setattr(self.sm, "current", "home")))
        save_btn.bind(on_release=save_all)
        self.settings_screen.add_widget(root)
        self.sm.current = "settings"

    def open_excel_columns_popup(self, instance=None):
        pal = self.get_palette()
        working_schema = [dict(x) for x in self.field_schema]
        schema_rows = []

        root = BoxLayout(orientation="vertical", padding=10, spacing=8)
        scroll = ScrollView(do_scroll_x=False)
        schema_box = BoxLayout(orientation="vertical", size_hint_y=None, spacing=6)
        schema_box.bind(minimum_height=schema_box.setter("height"))
        scroll.add_widget(schema_box)
        root.add_widget(scroll)

        def rebuild_schema_ui():
            schema_box.clear_widgets()
            schema_rows.clear()
            for idx, item in enumerate(working_schema):
                card = self.register_card(CardBox("card", "line", 8, orientation="horizontal", size_hint_y=None, height=38, padding=[6, 3], spacing=6))
                locked = item["key"] in LOCKED_FIELD_KEYS
                chk = CheckBox(active=True if locked else bool(item.get("enabled", True)), disabled=locked, size_hint_x=None, width=34)
                hdr_in = TextInput(text=item["header"], multiline=False, font_size="12sp", size_hint_x=0.48, padding=[6, 8, 6, 6])
                col_in = TextInput(text=str(item["col"]), multiline=False, font_size="12sp", size_hint_x=0.16, input_filter="int", padding=[4, 8, 4, 6])
                tag_lbl = Label(text=(("Custom:" + str(item.get("source", "blank"))) if item["custom"] else item["key"]), font_size="11sp", color=pal["accent"] if item["custom"] else pal["muted"], size_hint_x=0.18)
                card.add_widget(chk)
                card.add_widget(hdr_in)
                card.add_widget(col_in)
                card.add_widget(tag_lbl)
                if item["custom"]:
                    rem_btn = Button(text="X", size_hint_x=None, width=30, font_size="12sp")
                    rem_btn.bind(on_release=lambda btn, i=idx: (working_schema.pop(i), rebuild_schema_ui()))
                    card.add_widget(rem_btn)
                schema_box.add_widget(card)
                schema_rows.append((item, chk, hdr_in, col_in))

        rebuild_schema_ui()

        add_btn = Button(text="+ Add Field", size_hint_y=None, height=40, font_size="13sp", bold=True)
        btns = BoxLayout(orientation="horizontal", size_hint_y=None, height=44, spacing=8)
        save_btn = Button(text="Save Columns", background_color=pal["accent"], color=pal["accent_ink"], font_size="13sp", bold=True)
        cancel_btn = Button(text="Cancel", font_size="13sp")
        btns.add_widget(save_btn)
        btns.add_widget(cancel_btn)
        root.add_widget(add_btn)
        root.add_widget(btns)

        pop = Popup(title="Excel Columns", content=root, size_hint=(0.94, 0.86), auto_dismiss=False)

        def open_simple_add_field_popup(btn):
            pbox = BoxLayout(orientation="vertical", padding=10, spacing=8)
            h_in = TextInput(hint_text="1. Header name (e.g. Shift Code)", multiline=False, size_hint_y=None, height=40, padding=[8, 9, 8, 6])
            c_in = TextInput(text=str(max([x["col"] for x in working_schema] + [11]) + 1), hint_text="2. Column no", multiline=False, input_filter="int", size_hint_y=None, height=40, padding=[8, 9, 8, 6])
            v_in = TextInput(hint_text="3. Value / text (optional)", multiline=False, size_hint_y=None, height=40, padding=[8, 9, 8, 6])
            blank_sp = Spinner(text="Blank", values=("Blank", "N/A"), size_hint_y=None, height=40)
            SRC_MAP = {"Fixed text / blank": "blank", "Barcode part 6": "bc6", "Barcode part 7": "bc7", "Barcode part 8": "bc8",
                       "Barcode part 9": "bc9", "Barcode part 10": "bc10", "Device ID": "device_id"}
            src_sp = Spinner(text="Fixed text / blank", values=tuple(SRC_MAP.keys()), size_hint_y=None, height=40)
            pbox.add_widget(Label(text="Value kahan se aaye:", size_hint_y=None, height=22, font_size="12sp"))
            pbox.add_widget(src_sp)
            pbox.add_widget(h_in)
            pbox.add_widget(c_in)
            pbox.add_widget(v_in)
            pbox.add_widget(Label(text="Value blank hone par:", size_hint_y=None, height=22, font_size="12sp"))
            pbox.add_widget(blank_sp)
            prow = BoxLayout(spacing=8, size_hint_y=None, height=44)
            s_btn = Button(text="Save Field", background_color=pal["accent"], color=pal["accent_ink"], bold=True)
            c_btn = Button(text="Cancel")
            prow.add_widget(s_btn)
            prow.add_widget(c_btn)
            pbox.add_widget(prow)
            add_pop = Popup(title="New Field", content=pbox, size_hint=(0.92, 0.80), auto_dismiss=False)

            def save_field(x):
                hdr = h_in.text.strip()
                if not hdr:
                    return
                col_no = max(1, int(c_in.text.strip() or (len(working_schema) + 1)))
                val_txt = v_in.text.strip()
                blank_mode = "na" if blank_sp.text == "N/A" else "blank"
                slug = re.sub(r"[^a-z0-9]+", "_", hdr.lower()).strip("_") or f"custom_{len(working_schema)+1}"
                existing = {k["key"] for k in working_schema}
                key, n = slug, 2
                while key in existing:
                    key = f"{slug}_{n}"
                    n += 1
                working_schema.append(
                    {
                        "key": key,
                        "header": hdr,
                        "col": col_no,
                        "source": SRC_MAP.get(src_sp.text, "blank"),
                        "default": val_txt,
                        "blank_mode": blank_mode,
                        "custom": True,
                        "enabled": True,
                    }
                )
                rebuild_schema_ui()
                add_pop.dismiss()

            s_btn.bind(on_release=save_field)
            c_btn.bind(on_release=lambda x: add_pop.dismiss())
            add_pop.open()

        def on_save(btn):
            updated = []
            for item, chk, hdr_in, col_in in schema_rows:
                item["enabled"] = True if item["key"] in LOCKED_FIELD_KEYS else bool(chk.active)
                item["header"] = hdr_in.text.strip() or item["key"]
                try:
                    item["col"] = max(1, int(col_in.text.strip() or item["col"]))
                except Exception:
                    pass
                updated.append(item)
            on_items = [x for x in updated if x.get("enabled", True)]
            if len({x["col"] for x in on_items}) != len(on_items):
                self.set_toast("Do fields ka column number same hai - alag-alag karo")
                return
            if len({x["header"].strip().lower() for x in on_items}) != len(on_items):
                self.set_toast("Header ke naam alag-alag rakho")
                return
            updated.sort(key=lambda x: (x["col"], 0 if not x["custom"] else 1))
            self.save_field_schema(updated)
            active_cnt = sum(1 for x in updated if x.get("enabled", True))
            if hasattr(self, "excel_cols_btn"):
                self.excel_cols_btn.text = f"Configure ({active_cnt}/{len(updated)} active)"
            self.set_toast(f"Excel columns saved ({active_cnt} active)")
            pop.dismiss()

        add_btn.bind(on_release=open_simple_add_field_popup)
        save_btn.bind(on_release=on_save)
        cancel_btn.bind(on_release=lambda b: pop.dismiss())
        pop.open()

    def open_rules_screen(self, instance=None):
        pal = self.get_palette()
        self.rules_screen.clear_widgets()
        root = BoxLayout(orientation="vertical", padding=10, spacing=8)

        hdr = BoxLayout(orientation="horizontal", size_hint_y=None, height=48, spacing=8)
        h_lbl = Label(text="Separation Rules", font_size="18sp", bold=True, color=pal["text"], halign="left")
        h_lbl.bind(size=lambda i, s: setattr(i, "text_size", s))
        hdr.add_widget(h_lbl)
        root.add_widget(hdr)

        scroll = ScrollView(do_scroll_x=False)
        box = BoxLayout(orientation="vertical", size_hint_y=None, spacing=10)
        box.bind(minimum_height=box.setter("height"))
        scroll.add_widget(box)
        root.add_widget(scroll)

        entries = []

        def add_card(rule=None):
            rule = rule or {"enabled": True, "pos": "prefix", "tag": "", "status": "Separated"}
            card = self.register_card(CardBox("card", "line", 12, orientation="vertical", size_hint_y=None, height=108, padding=8, spacing=6))
            top = BoxLayout(orientation="horizontal", spacing=6, size_hint_y=None, height=38)
            chk = CheckBox(active=bool(rule.get("enabled", True)), size_hint_x=None, width=44)
            pos_sp = Spinner(text="Suffix" if rule.get("pos") == "suffix" else "Prefix", values=("Prefix", "Suffix"), size_hint_x=0.35)
            tag_in = TextInput(text=rule.get("tag", ""), hint_text="Tag e.g. B / BX", multiline=False, padding=[6, 8, 6, 6])
            del_btn = Button(text="Del", size_hint_x=None, width=54)
            top.add_widget(chk); top.add_widget(pos_sp); top.add_widget(tag_in); top.add_widget(del_btn)
            st_in = TextInput(text=rule.get("status", "Separated"), hint_text="Status", multiline=False, size_hint_y=None, height=38, padding=[6, 8, 6, 6])
            card.add_widget(top); card.add_widget(st_in)
            entry = {"card": card, "chk": chk, "pos": pos_sp, "tag": tag_in, "status": st_in}
            entries.append(entry)
            box.add_widget(card)
            del_btn.bind(on_release=lambda b: (box.remove_widget(card), entries.remove(entry) if entry in entries else None))

        for r in self.sep_rules:
            add_card(r)
        if not entries:
            add_card()

        add_btn = Button(text="+ Add Rule", size_hint_y=None, height=44)
        add_btn.bind(on_release=lambda b: add_card())
        root.add_widget(add_btn)

        foot = BoxLayout(orientation="horizontal", size_hint_y=None, height=50, spacing=8)
        save_btn = Button(text="Save Rules", background_color=pal["accent"], color=pal["accent_ink"], bold=True)
        cancel_btn = Button(text="Cancel")
        foot.add_widget(save_btn); foot.add_widget(cancel_btn)

        def save_rules(b):
            rules = []
            for e in entries:
                tag = e["tag"].text.strip().upper()
                if tag:
                    rules.append({"enabled": e["chk"].active, "pos": "suffix" if e["pos"].text == "Suffix" else "prefix", "tag": tag, "status": e["status"].text.strip() or "Separated"})
            self.sep_rules = rules
            self.config.set("AppConfigs", "sep_rules", json.dumps(rules))
            self.config.write()
            self.set_toast(f"Saved {len(rules)} separation rules")
            self.sm.current = "settings"

        save_btn.bind(on_release=save_rules)
        cancel_btn.bind(on_release=lambda b: setattr(self.sm, "current", "settings"))
        root.add_widget(foot)
        self.rules_screen.add_widget(root)
        self.sm.current = "rules"

    def open_production_report_popup(self, instance):
        self.is_popup_open = True
        form = BoxLayout(orientation="vertical", padding=10, spacing=8)
        scroll = ScrollView(do_scroll_x=False)
        body = BoxLayout(orientation="vertical", size_hint_y=None, spacing=6)
        body.bind(minimum_height=body.setter("height"))

        def add_field(lbl_txt, widget):
            row = BoxLayout(size_hint_y=None, height=40, spacing=6)
            lbl = Label(text=lbl_txt, font_size="12sp", size_hint_x=0.42, halign="left")
            lbl.bind(size=lambda i, s: setattr(i, "text_size", s))
            row.add_widget(lbl); row.add_widget(widget)
            body.add_widget(row)

        comp_in = TextInput(text=self.slip_company_name, multiline=False, padding=[6, 8, 6, 6])
        src_sp = Spinner(text=self.rep_source_mode, values=("1. Use Current Live Scan", "2. Extract From Saved Folder File"))
        heat_in = TextInput(text=self.filename.text, multiline=False, padding=[6, 8, 6, 6])
        cust_in = TextInput(text=self.rep_cust_name, multiline=False, padding=[6, 8, 6, 6])
        front_in = TextInput(text=self.rep_front_discard, multiline=False, padding=[6, 8, 6, 6])
        end_in = TextInput(text=self.rep_end_discard, multiline=False, padding=[6, 8, 6, 6])
        cool_in = TextInput(text=self.rep_cooling_type, multiline=False, padding=[6, 8, 6, 6])

        add_field("Company Name", comp_in)
        add_field("Report Source", src_sp)
        add_field("Heat Number", heat_in)
        add_field("Customer Name", cust_in)
        add_field("Front Discard (mm)", front_in)
        add_field("End Discard (mm)", end_in)
        add_field("Cooling Type", cool_in)

        extra_rows = []
        extra_box = BoxLayout(orientation="vertical", size_hint_y=None, spacing=5)
        extra_box.bind(minimum_height=extra_box.setter("height"))
        body.add_widget(extra_box)

        def rebuild_extra(items):
            extra_box.clear_widgets()
            extra_rows.clear()
            for idx, it in enumerate(items):
                r = BoxLayout(size_hint_y=None, height=36, spacing=5)
                l_in = TextInput(text=it.get("label", ""), hint_text="Field name", multiline=False, size_hint_x=0.45, padding=[6, 7, 6, 5])
                v_in = TextInput(text=it.get("value", ""), hint_text="Value", multiline=False, size_hint_x=0.45, padding=[6, 7, 6, 5])
                rm_b = Button(text="X", size_hint_x=None, width=32)
                rm_b.bind(on_release=lambda b, i=idx: (items.pop(i), rebuild_extra(items)))
                r.add_widget(l_in); r.add_widget(v_in); r.add_widget(rm_b)
                extra_box.add_widget(r)
                extra_rows.append((l_in, v_in))

        working_extra = [dict(x) for x in self.slip_custom_fields]
        rebuild_extra(working_extra)

        add_slip_field_btn = Button(text="+ Add Slip Field", size_hint_y=None, height=38, font_size="12sp", bold=True)
        add_slip_field_btn.bind(on_release=lambda b: (working_extra.append({"label": "", "value": ""}), rebuild_extra(working_extra)))
        body.add_widget(add_slip_field_btn)
        scroll.add_widget(body)
        form.add_widget(scroll)

        btns = BoxLayout(size_hint_y=None, height=46, spacing=8)
        gen_b = Button(text="Generate & Send WhatsApp", background_color=(0.1, 0.6, 0.25, 1), bold=True)
        can_b = Button(text="Cancel", background_color=(0.7, 0.2, 0.2, 1))
        btns.add_widget(gen_b); btns.add_widget(can_b)
        form.add_widget(btns)

        pop = Popup(title="Billet Production Slip Configurator", content=form, size_hint=(0.96, 0.92), auto_dismiss=False)

        def generate(btn):
            self.slip_company_name = comp_in.text.strip() or "Arora Iron & Steel R/M"
            self.rep_source_mode = src_sp.text
            self.rep_cust_name = cust_in.text.strip()
            self.rep_front_discard = front_in.text.strip()
            self.rep_end_discard = end_in.text.strip()
            self.rep_cooling_type = cool_in.text.strip()
            saved_extra = [{"label": l.text.strip(), "value": v.text.strip()} for l, v in extra_rows if l.text.strip()]
            self.save_slip_custom_fields(saved_extra)
            self.config.set("AppConfigs", "slip_company_name", self.slip_company_name)
            self.config.write()

            raw_h = heat_in.text.strip().upper()
            if not raw_h:
                return
            core = raw_h[1:6] if raw_h[0].isalpha() else raw_h[:5]
            target_heat = "A" + core

            source_rows = self.scan_data if "Live Scan" in self.rep_source_mode else []
            if not source_rows:
                full_path = os.path.join(self.default_folder, target_heat + self.selected_file_type)
                if os.path.exists(full_path):
                    wb = load_workbook(full_path, data_only=True)
                    ws = wb.active
                    for r in range(2, ws.max_row + 1):
                        vals = [ws.cell(row=r, column=c).value for c in range(1, 12)]
                        if vals[0] or vals[4]:
                            source_rows.append(vals)

            total_billets = 0
            total_wt_kg = 0.0
            s1_lens, s2_lens = [], []
            wt_map = {"130x130": 121.0, "160x160": 200.0, "200x200": 314.0, "250x250": 498.0, "320x250": 628.0}
            for row in source_rows:
                if len(row) > 5 and str(row[5]).strip().upper() == "DELETED":
                    continue
                total_billets += 1
                sec_key = str(row[2]).strip().lower().replace(" ", "")
                try:
                    ln = float(re.sub(r"[^0-9.]", "", str(row[3])) or 6.0)
                except Exception:
                    ln = 6.0
                total_wt_kg += wt_map.get(sec_key, 200.0) * ln
                (s1_lens if total_billets % 2 == 1 else s2_lens).append(ln)

            s1_txt = "\n".join(f"- {k} Mtr: {v} Pcs" for k, v in Counter(s1_lens).items()) or "- None"
            s2_txt = "\n".join(f"- {k} Mtr: {v} Pcs" for k, v in Counter(s2_lens).items()) or "- None"
            extra_txt = "\n".join(f"* {x['label']}: {x['value']}" for x in saved_extra)
            extra_block = f"\n---------------------------------------------\n{extra_txt}" if extra_txt else ""

            slip = (
                f"------------- {self.slip_company_name} -------------\n"
                f"Billet Production Slip\n"
                f"---------------------------------------------\n"
                f"* Heat No: {target_heat}\n"
                f"* Customer Name: {self.rep_cust_name}\n"
                f"* Grade: {self.last_captured_grade}\n"
                f"* Section: {self.last_captured_section}\n"
                f"* Total WT: {round(total_wt_kg / 1000.0, 2):0.2f} MT\n"
                f"---------------------------------------------\n"
                f"* No Of Billet S1:\n{s1_txt}\n"
                f"* No Of Billet S2:\n{s2_txt}\n"
                f"---------------------------------------------\n"
                f"* Front End Discard: {self.rep_front_discard} MM\n"
                f"* End Cutting Discard: {self.rep_end_discard} MM\n"
                f"* Total Billet: {total_billets}\n"
                f"* Cooling Type: {self.rep_cooling_type}"
                f"{extra_block}\n"
                f"Generated on: {time.strftime('%Y-%m-%d %H:%M:%S')}\n"
            )
            try:
                with open(os.path.join(self.default_folder, f"Slip_{target_heat}.txt"), "w", encoding="utf-8") as f:
                    f.write(slip)
            except Exception:
                pass
            webbrowser.open(f"https://wa.me/?text={urllib.parse.quote(slip)}")
            self.is_popup_open = False
            pop.dismiss()

        gen_b.bind(on_release=generate)
        can_b.bind(on_release=lambda b: (setattr(self, "is_popup_open", False), pop.dismiss()))
        pop.open()

    def save_file(self, instance):
        filename = self.filename.text.strip()
        if not filename or not self.scan_data:
            return
        full_path = os.path.join(self.default_folder, filename + self.selected_file_type)
        schema = sorted([f for f in self.field_schema if f.get("enabled", True)], key=lambda x: x["col"])
        bloom_col = next((f["col"] for f in schema if f["key"] == "bloom"), 5)
        status_col = next((f["col"] for f in schema if f["key"] == "status"), 6)

        try:
            if os.path.exists(full_path):
                wb = load_workbook(full_path)
                ws = wb.active
                excel_rows = {}
                for r in range(2, ws.max_row + 1):
                    b_val = ws.cell(row=r, column=bloom_col).value
                    if b_val:
                        excel_rows[str(b_val).strip().upper()] = r
                for f in schema:
                    ws.cell(row=1, column=f["col"]).value = f["header"]
                appended = updated = 0
                for row in self.scan_data:
                    vals = self._row_to_field_map(row)
                    b_key = vals["bloom"].strip().upper()
                    st_key = vals["status"].strip().upper()
                    if b_key in excel_rows:
                        r_idx = excel_rows[b_key]
                        cur_st = str(ws.cell(row=r_idx, column=status_col).value or "").strip().upper()
                        if st_key == "DELETED" or (cur_st == "DELETED" and st_key != "DELETED") or (st_key == "DISPATCHED" and cur_st == "PRODUCED"):
                            for f in schema:
                                ws.cell(row=r_idx, column=f["col"]).value = vals.get(f["key"], f.get("default", ""))
                            updated += 1
                    else:
                        if st_key != "DISPATCHED" or b_key in self.dash_imported:
                            r_idx = ws.max_row + 1
                            for f in schema:
                                ws.cell(row=r_idx, column=f["col"]).value = vals.get(f["key"], f.get("default", ""))
                            excel_rows[b_key] = r_idx
                            appended += 1
                self.set_toast(f"Excel synced: +{appended} new, ~{updated} updated")
            else:
                wb = Workbook()
                ws = wb.active
                for f in schema:
                    ws.cell(row=1, column=f["col"]).value = f["header"]
                latest = {}
                for row in self.scan_data:
                    vals = self._row_to_field_map(row)
                    latest[vals["bloom"].strip().upper()] = vals      # same billet dobara aaye to aakhri status jeete
                r_idx = 2
                for vals in latest.values():
                    for f in schema:
                        ws.cell(row=r_idx, column=f["col"]).value = vals.get(f["key"], f.get("default", ""))
                    r_idx += 1
                self.set_toast(f"New Excel saved: {filename}.xlsx")

            ws.protection.sheet = True
            ws.protection.password = "PPC_CCM_Secure_2026"
            ws.protection.enable()
            wb.save(full_path)
            self.session_scans_count = 0
        except Exception as e:
            if isinstance(e, PermissionError) or "permission" in str(e).lower():
                self.set_toast("Save failed: All files access permission ON karo")
                self.ensure_storage_permission()
            else:
                self.set_toast(f"Save error: {e}")

    def _row_to_field_map(self, row):
        custom = self.get_row_custom(row)
        m = {
            "heat": str(row[0]) if len(row) > 0 else "",
            "grade": str(row[1]) if len(row) > 1 else "",
            "section": str(row[2]) if len(row) > 2 else "",
            "length": str(row[3]) if len(row) > 3 else "",
            "bloom": str(row[4]) if len(row) > 4 else "",
            "status": str(row[5]) if len(row) > 5 else "",
            "location": str(row[6]) if len(row) > 6 else "",
            "entry_type": str(row[7]) if len(row) > 7 else "",
            "separation": str(row[8]) if len(row) > 8 else "OK",
            "supervisor": str(row[9]) if len(row) > 9 else "None",
            "timestamp": str(row[10]) if len(row) > 10 else time.strftime("%Y-%m-%d %H:%M:%S"),
            "device_id": self.device_id,
        }
        for f in self.field_schema:
            if f["custom"]:
                val = custom.get(f["key"], "")
                if not str(val).strip():
                    src = f.get("source", "blank")
                    val = m.get(src, "") if src != "blank" else ""
                if not str(val).strip():
                    d = str(f.get("default", "")).strip()
                    val = d if d else ("N/A" if f.get("blank_mode") == "na" else "")
                m[f["key"]] = val
        return m

    def open_existing_file(self, instance):
        raw = self.filename.text.strip().upper()
        if not raw:
            return
        core = raw[1:6] if raw[0].isalpha() else raw[:5]
        full_path = os.path.join(self.default_folder, f"A{core}{self.selected_file_type}")
        if not os.path.exists(full_path):
            return
        schema = sorted([f for f in self.field_schema if f.get("enabled", True)], key=lambda x: x["col"])
        try:
            wb = load_workbook(full_path, data_only=True)
            ws = wb.active
            self.scan_data.clear()
            self.duplicates.clear()
            for r in range(2, ws.max_row + 1):
                vals = {f["key"]: ws.cell(row=r, column=f["col"]).value for f in schema}
                if not vals.get("heat") and not vals.get("bloom"):
                    continue
                base = [
                    vals.get("heat") or f"A{core}",
                    vals.get("grade") or "None",
                    vals.get("section") or "None",
                    vals.get("length") or "None",
                    vals.get("bloom") or "",
                    vals.get("status") or "Produced",
                    vals.get("location") or "CCM Cooling Bed",
                    vals.get("entry_type") or "Excel",
                    vals.get("separation") or "OK",
                    vals.get("supervisor") or "None",
                    vals.get("timestamp") or "",
                ]
                custom = {f["key"]: (vals.get(f["key"]) if vals.get(f["key"]) is not None else f.get("default", "")) for f in schema if f["custom"]}
                self.scan_data.append(self.build_row_dict(base, custom))
                self.duplicates.add(f"{base[0]}_{base[4]}")
            self.session_scans_count = 0
            if self.scan_data:
                self.filename.text = str(self.scan_data[-1][0])
                self.last_label.text = f"Loaded: {self.scan_data[-1][0]}/{self.scan_data[-1][4]}"
            self.count_label.text = str(len(self.scan_data))
            self.refresh_history_ui()
        except Exception as e:
            self.set_toast(f"Open error: {e}")

    def load_sep_rules(self):
        try:
            raw = self.config.get("AppConfigs", "sep_rules").strip()
            rules = json.loads(raw) if raw else []
        except Exception:
            rules = []
        clean = []
        for r in rules:
            tag = str(r.get("tag", "")).strip().upper()
            if tag:
                clean.append({"enabled": bool(r.get("enabled", True)), "pos": "suffix" if r.get("pos") == "suffix" else "prefix", "tag": tag, "status": str(r.get("status") or "Separated").strip()})
        return clean

    def load_dispatch_locations_from_storage(self):
        self.locations_file_path = os.path.join(self.user_data_dir, "dispatch_locations_data.json")
        try:
            with open(self.locations_file_path, "r") as f:
                self.locations_list = json.load(f)
        except Exception:
            self.locations_list = ["Rolling Mill-1", "Billet Yard B", "Cooling Bed Yard"]
        if self.dispatch_location not in self.locations_list:
            self.locations_list.append(self.dispatch_location)

    def load_supervisors_from_storage(self):
        self.supervisors_file_path = os.path.join(self.user_data_dir, "supervisors_list_data.json")
        try:
            with open(self.supervisors_file_path, "r") as f:
                self.supervisors_list = json.load(f)
        except Exception:
            self.supervisors_list = ["Shift Eng. Shailendra", "PPC Supervisor", "CCM Incharge"]

    def lock_focus_on_input(self, dt):
        if not self.is_popup_open and self.sm.current == "home" and self.show_scan_box and not self.barcode.focus:
            self.barcode.focus = True
        Clock.schedule_once(self.lock_focus_on_input, 1.5)

    def on_text_change(self, instance, value):
        raw = value.strip()
        now = time.time()
        self.is_manual_entry = len(raw) > 1 and (now - self.last_input_time) > 0.08
        self.last_input_time = now
        if raw and raw.count("/") >= 4:
            ev = getattr(self, "_vis_flush_ev", None)
            if ev:
                ev.cancel()
            self._vis_flush_ev = Clock.schedule_once(self._flush_visible_scan, 0.15)

    def _flush_visible_scan(self, dt):
        self._vis_flush_ev = None
        data = self.barcode.text.strip()
        if not data:
            return
        self.barcode.unbind(text=self.on_text_change)
        self.triple_check_and_process(data)

    def triple_check_and_process(self, final_data):
        self.process_scan_data(final_data, type_tag="Scanned")
        self.barcode.text = ""
        self.barcode.bind(text=self.on_text_change)
        Clock.schedule_once(lambda dt: setattr(self.barcode, "focus", True), 0.01)

    def clean_bloom_id(self, raw_bloom):
        raw_bloom = raw_bloom.strip().upper()
        m = re.match(r"^([A-Z]{1,2})(\d+)", raw_bloom)
        if m:
            alpha, digits = m.group(1), m.group(2)
            digits = digits[:2] if len(digits) > 2 else digits.zfill(2)
            return f"{alpha}{digits}"
        return raw_bloom[:4]

    def process_scan_data(self, raw_text, type_tag="Scanned", custom_sup="None"):
        parts = raw_text.split("/")
        if len(parts) < 5:
            return
        scanned_heat_raw, grade, section, length, bloom_raw = [p.strip().upper() if i in (0, 4) else p.strip() for i, p in enumerate(parts[:5])]
        self.last_captured_grade, self.last_captured_section, self.last_captured_length = grade, section, length
        bloom = self.clean_bloom_id(bloom_raw)
        if not scanned_heat_raw or not bloom:
            self.set_toast("Error: incomplete barcode (heat ya billet no nahi mila)")
            return
        # 6th, 7th... hisse (barcode me naye fields) -> custom columns jinka source "Barcode part N" hai
        extra_vals = {f"bc{i + 1}": p.strip() for i, p in enumerate(parts) if i >= 5}
        custom_in = {f["key"]: extra_vals[f.get("source")] for f in self.field_schema
                     if f["custom"] and f.get("enabled", True) and extra_vals.get(f.get("source"))}

        billet_status, clean_heat_tag = "OK", scanned_heat_raw
        for rule in sorted(self.sep_rules, key=lambda r: -len(r["tag"])):
            tag = rule["tag"]
            if not rule.get("enabled", True) or len(clean_heat_tag) <= len(tag):
                continue
            if rule["pos"] == "prefix" and clean_heat_tag.startswith(tag):
                billet_status, clean_heat_tag = rule["status"], clean_heat_tag[len(tag) :]
                break
            if rule["pos"] == "suffix" and clean_heat_tag.endswith(tag):
                billet_status, clean_heat_tag = rule["status"], clean_heat_tag[: -len(tag)]
                break

        core_scanned = clean_heat_tag[1:6] if clean_heat_tag[0].isalpha() else clean_heat_tag[:5]
        if not self.filename.text.strip():
            self.filename.text = "A" + core_scanned
        active_raw = self.filename.text.strip().upper()
        core_active = active_raw[1:6] if active_raw[0].isalpha() else active_raw[:5]
        if core_scanned != core_active:
            self.set_toast("Error: Heat Number Mismatch")
            return
        scanned_heat = "A" + core_scanned
        use_dash = self.use_dash_db()
        dash_denied = (self.dispatch_source == "Steel Dash Database") and not self.db_access
        dash_offline = False

        if self.active_mode == "Production":
            if use_dash:
                dash_offline = not self.merge_dashboard_billet(scanned_heat, bloom)
            for row in self.scan_data:
                if str(row[4]).strip().upper() == bloom:
                    if str(row[5]).strip().upper() == "DELETED":
                        updated = self.build_row_dict([scanned_heat, grade, section, length, bloom, "Produced", "CCM Cooling Bed", type_tag, billet_status, custom_sup, time.strftime("%Y-%m-%d %H:%M:%S")], {**self.get_row_custom(row), **custom_in})
                        row[:] = updated
                        self.session_scans_count += 1
                        self.trigger_network_push(scanned_heat, bloom, "Produced", "CCM Cooling Bed", grade, length, section)
                        if use_dash:
                            self.queue_produce_push(row)
                            self.schedule_autosave()
                        break
                    if use_dash and bloom in self.dash_imported:
                        self.set_toast(f"Billet {bloom} already in Steel Dash")
                    return
            else:
                self.duplicates.add(f"{scanned_heat}_{bloom}")
                row = self.build_row_dict([scanned_heat, grade, section, length, bloom, "Produced", "CCM Cooling Bed", type_tag, billet_status, custom_sup, time.strftime("%Y-%m-%d %H:%M:%S")], custom_in)
                self.scan_data.append(row)
                self.session_scans_count += 1
                self.trigger_network_push(scanned_heat, bloom, "Produced", "CCM Cooling Bed", grade, length, section)
                if use_dash:
                    self.queue_produce_push(row)
                    self.schedule_autosave()
        else:
            if use_dash:
                dash_offline = not self.merge_dashboard_billet(scanned_heat, bloom)
            found = False
            for row in self.scan_data:
                if str(row[4]).strip().upper() == bloom:
                    st = str(row[5]).strip().upper()
                    if st == "PRODUCED":
                        ts = time.strftime("%Y-%m-%d %H:%M:%S")
                        updated = self.build_row_dict([row[0], row[1], row[2], row[3], bloom, "Dispatched", self.dispatch_location, type_tag, billet_status, custom_sup, ts], self.get_row_custom(row))
                        row[:] = updated
                        found = True
                        self.session_scans_count += 1
                        self.trigger_network_push(scanned_heat, bloom, "Dispatched", self.dispatch_location, grade, length, section)
                        if use_dash:
                            self.queue_dispatch_push(scanned_heat, bloom, self.dispatch_location, ts)
                            self.schedule_autosave()
                        break
                    if st == "DELETED":
                        self.set_toast(f"Error: Billet {bloom} is DELETED")
                        return
                    self.set_toast(f"Warning: Billet {bloom} already Dispatched")
                    return
            if not found:
                self.set_toast("Steel Dash offline & local me nahi" if dash_offline else ("Steel Dash DB permission nahi" if dash_denied else f"Reject: {bloom} not produced"))
                return

        self.count_label.text = str(len(self.scan_data))
        self.last_label.text = f"Last: {scanned_heat_raw} / {bloom}"
        self.refresh_history_ui()

    def confirm_clear_active_heat(self, instance):
        if not self.scan_data:
            self.clear_active_heat_data()
            return
        box = BoxLayout(orientation="vertical", padding=12, spacing=10)
        box.add_widget(Label(text="Unsaved scan data exists. Save first?", halign="center"))
        btns = BoxLayout(spacing=8, size_hint_y=0.45)
        b_save, b_clr, b_can = Button(text="Save First"), Button(text="Clear"), Button(text="Cancel")
        btns.add_widget(b_save); btns.add_widget(b_clr); btns.add_widget(b_can)
        box.add_widget(btns)
        pop = Popup(title="Clear Heat", content=box, size_hint=(0.9, 0.38), auto_dismiss=False)
        b_save.bind(on_release=lambda x: (self.save_file(None), self.clear_active_heat_data(), pop.dismiss()))
        b_clr.bind(on_release=lambda x: (self.clear_active_heat_data(), pop.dismiss()))
        b_can.bind(on_release=lambda x: pop.dismiss())
        pop.open()

    def clear_active_heat_data(self, instance=None):
        self.scan_data.clear()
        self.duplicates.clear()
        self.dash_imported.clear()
        self.filename.text = ""
        self.barcode.text = ""
        self._hidden_scan_buf = ""
        self.session_scans_count = 0
        self.count_label.text = "0"
        self.last_label.text = "Last: None"
        self.refresh_history_ui()
        self.set_toast("Cleared for next heat")

    def undo_last_scan_row(self, instance):
        if not self.scan_data or self.session_scans_count <= 0:
            self.set_toast("Cannot undo saved historical data")
            return
        removed = self.scan_data.pop()
        self.session_scans_count -= 1
        self.duplicates.discard(f"{removed[0]}_{removed[4]}")
        self.trigger_network_push(removed[0], removed[4], "Deleted", removed[6], removed[1], removed[3])
        self.count_label.text = str(len(self.scan_data))
        self.last_label.text = f"Last: {self.scan_data[-1][0]}/{self.scan_data[-1][4]}" if self.scan_data else "Last: None"
        self.refresh_history_ui()

    def open_manual_entry_popup(self, instance):
        self.is_popup_open = True
        layout = BoxLayout(orientation="vertical", padding=10, spacing=8)
        grid = GridLayout(cols=2, spacing=8)
        action_sp = Spinner(text="Production Entry", values=("Production Entry", "Mistaken Entry Delete"))
        h_in = TextInput(text=self.filename.text, multiline=False)
        g_in = TextInput(text=self.last_captured_grade, multiline=False)
        s_in = TextInput(text=self.last_captured_section, multiline=False)
        l_in = TextInput(text=self.last_captured_length, multiline=False)
        b_in = TextInput(hint_text="e.g. B05", multiline=False)
        sup_sp = Spinner(text=self.active_supervisor, values=tuple(self.supervisors_list))
        for lab, w in [("Action", action_sp), ("Heat No", h_in), ("Grade", g_in), ("Section", s_in), ("Length", l_in), ("Billet No", b_in), ("Supervisor", sup_sp)]:
            grid.add_widget(Label(text=lab)); grid.add_widget(w)
        layout.add_widget(grid)
        btns = BoxLayout(size_hint_y=None, height=46, spacing=8)
        ok_b, can_b = Button(text="Submit"), Button(text="Cancel")
        btns.add_widget(ok_b); btns.add_widget(can_b)
        layout.add_widget(btns)
        pop = Popup(title="Manual Entry", content=layout, size_hint=(0.94, 0.85), auto_dismiss=False)

        def submit(x):
            bloom = self.clean_bloom_id(b_in.text)
            raw_h = h_in.text.strip().upper()
            core = raw_h[1:6] if raw_h and raw_h[0].isalpha() else raw_h[:5]
            heat = "A" + core
            sup = sup_sp.text
            if action_sp.text == "Mistaken Entry Delete":
                ts_now = time.strftime("%Y-%m-%d %H:%M:%S")
                existing = next((r for r in self.scan_data if str(r[4]).strip().upper() == bloom.upper()), None)
                if existing is not None:
                    existing[5], existing[6], existing[7] = "DELETED", "Correction Box", "Manual Correct"
                    existing[8] = "Separated" if bloom.startswith("B") else "OK"
                    existing[9], existing[10] = sup, ts_now
                else:
                    self.scan_data.append(self.build_row_dict([heat, g_in.text.strip(), s_in.text.strip(), l_in.text.strip(), bloom, "DELETED", "Correction Box", "Manual Correct", "Separated" if bloom.startswith("B") else "OK", sup, ts_now]))
                self.trigger_network_push(heat, bloom, "DELETED", "Correction Box", g_in.text.strip(), l_in.text.strip())
            else:
                self.process_scan_data(f"{raw_h}/{g_in.text.strip()}/{s_in.text.strip()}/{l_in.text.strip()}/{bloom}", type_tag="Manual", custom_sup=sup)
            self.count_label.text = str(len(self.scan_data))
            self.refresh_history_ui()
            self.is_popup_open = False
            pop.dismiss()

        ok_b.bind(on_release=submit)
        can_b.bind(on_release=lambda x: (setattr(self, "is_popup_open", False), pop.dismiss()))
        pop.open()

    def trigger_manual_bulk_sync(self, instance):
        if not requests:
            self.set_toast("Sync error: requests missing")
            return
        self.bulk_sync_btn.text = "Syncing..."
        self.bulk_sync_btn.disabled = True

        def worker():
            self.flush_pending_dispatch()
            search_path = os.path.join(self.default_folder, "*.xlsx")
            files = sorted(glob.glob(search_path))
            active_heat = self.filename.text.strip().upper()
            idx = next((i for i, p in enumerate(files) if os.path.basename(p).upper() == f"{active_heat}.XLSX"), -1)
            if idx != -1:
                targets = files[max(0, idx - 5):idx + 1]
            else:
                files.sort(key=os.path.getmtime, reverse=True)
                targets = files[:5]

            records = []
            sync_cols = {f["key"]: f["col"] for f in self.field_schema if f.get("enabled", True)}

            def cv(ws_, r_, key):
                c_ = sync_cols.get(key)
                return ws_.cell(row=r_, column=c_).value if c_ else None

            for fp in targets:
                try:
                    wb = load_workbook(fp, data_only=True)
                    ws = wb.active
                    for r in range(2, ws.max_row + 1):
                        row = [cv(ws, r, "heat"), cv(ws, r, "grade"), cv(ws, r, "section"), cv(ws, r, "length"), cv(ws, r, "bloom"),
                               cv(ws, r, "status"), cv(ws, r, "location"), None, cv(ws, r, "separation"), None, cv(ws, r, "timestamp")]
                        if not row[0] or not row[4]:
                            continue
                        records.append({
                            "heat": str(row[0]),
                            "grade": str(row[1] or "None"),
                            "section": str(row[2] or "None"),
                            "length": str(row[3] or "None"),
                            "bloom": str(row[4]),
                            "status": str(row[5] or "Produced"),
                            "location": str(row[6] or "CCM Cooling Bed"),
                            "separation": str(row[8] or "OK"),
                            "timestamp": str(row[10] or time.strftime("%Y-%m-%d %H:%M:%S")),
                        })
                except Exception:
                    continue

            if not records:
                msg = "No saved .xlsx files found" if self.has_all_files_access() else "Storage permission missing"
            else:
                try:
                    url = f"http://{self.selected_ip}:{self.selected_port}/api/bulk_sync"
                    res = requests.post(url, json={"scanner_id": self.device_id, "records": records}, timeout=10)
                    msg = f"Synced {len(records)} rows" if res.status_code == 200 else f"Server {res.status_code}"
                except Exception:
                    msg = "Bulk sync failed: server offline"

            def done(dt):
                self.set_toast(msg)
                self.bulk_sync_btn.text = "Smart sync"
                self.bulk_sync_btn.disabled = False
                self._refresh_chips_and_rows()

            Clock.schedule_once(done, 0)

        threading.Thread(target=worker, daemon=True).start()

    def trigger_network_push(self, heat, bloom, status, location, grade="None", length="None", section=""):
        if not self.enable_ip_push or not requests:
            return
        def worker():
            try:
                requests.post(f"http://{self.selected_ip}:{self.selected_port}/api/scan", json={"heat": heat, "bloom": bloom, "status": status, "location": location, "grade": grade, "length": length, "section": section, "scanner_id": self.device_id, "mode": self.active_mode}, timeout=2)
            except Exception:
                pass
        threading.Thread(target=worker, daemon=True).start()

    def start_background_polling_worker(self):
        while True:
            try:
                if requests and self.selected_ip:
                    res = requests.post(f"http://{self.selected_ip}:{self.selected_port}/api/scanner_ping", json={"scanner_id": self.device_id, "location": self.device_location, "active_heat": self.filename.text.strip().upper(), "scans_count": len(self.scan_data), "mode": self.active_mode, "data_source": "Steel Dash Database" if self.use_dash_db() else "Local Database", "app_version": APP_VERSION}, timeout=2)
                    self.set_link_state(res.status_code == 200)
                    if res.status_code == 200:
                        data = res.json()
                        _old_access = self.db_access
                        self.db_access = bool(data.get("db_access", False))
                        if _old_access != self.db_access:
                            Clock.schedule_once(lambda dt: self._refresh_chips_and_rows(), 0)
                        self.allow_local_close = bool(data.get("allow_local_close", False))
                        if data.get("alarm_active"):
                            aid = data.get("alarm_id") or data.get("alarm_msg", "ALARM")
                            if aid != self._alarm_shown_id:
                                self._alarm_shown_id = aid
                                Clock.schedule_once(lambda dt, t=data.get("alarm_title", "ALARM"), m=data.get("alarm_msg", ""): self.show_alarm_overlay(t, m), 0)
                        elif self._alarm_shown_id:
                            self._alarm_shown_id = ""
                            Clock.schedule_once(lambda dt: self.close_alarm_overlay(), 0)
                    if self.pending_dispatch:
                        self.flush_pending_dispatch()
                else:
                    self.set_link_state(None)
            except Exception:
                self.set_link_state(False)
            time.sleep(2)

    def set_link_state(self, online):
        self.dash_online = online
        if online is None:
            txt, key = "Dash: no IP", "muted"
        elif online:
            txt, key = f"Live: {self.device_id}", "ok"
        else:
            txt, key = "Dash offline", "bad"
        if txt != self._link_text:
            self._link_text = txt
            def paint(dt):
                pal = self.get_palette()
                self.chip_link_lbl.text = txt
                self.chip_link_lbl.color = pal[key]
                self.chip_link._border_key = key
                self.chip_link.apply_theme(pal)
            Clock.schedule_once(paint, 0)

    def use_dash_db(self):
        return self.dispatch_source == "Steel Dash Database" and bool(self.db_access)

    def schedule_autosave(self):
        if self._autosave_ev:
            self._autosave_ev.cancel()
        self._autosave_ev = Clock.schedule_once(lambda dt: self.save_file(None), 1.5)

    def load_pending_dispatch(self):
        try:
            if os.path.exists(self.pending_file):
                with open(self.pending_file, "r") as f:
                    self.pending_dispatch = json.load(f)
        except Exception:
            self.pending_dispatch = []

    def save_pending_dispatch(self):
        try:
            with open(self.pending_file, "w") as f:
                json.dump(self.pending_dispatch, f)
        except Exception:
            pass

    def _queue_item(self, item):
        with self.pending_lock:
            self.pending_dispatch.append(item)
            if len(self.pending_dispatch) > 2000:
                del self.pending_dispatch[:len(self.pending_dispatch) - 2000]
            self.save_pending_dispatch()
        threading.Thread(target=self.flush_pending_dispatch, daemon=True).start()

    def queue_dispatch_push(self, heat, bloom, location, timestamp):
        self._queue_item({"kind": "dispatch", "heat": heat, "bloom": bloom, "location": location, "timestamp": str(timestamp)})

    def queue_produce_push(self, row):
        self._queue_item({"kind": "produce", "record": {"heat": row[0], "grade": row[1], "section": row[2], "length": row[3], "bloom": row[4], "status": "Produced", "location": row[6], "separation": row[8], "supervisor": row[9], "timestamp": row[10]}})

    def flush_pending_dispatch(self):
        if not requests or not self.pending_dispatch or not self.pending_flush_lock.acquire(False):
            return
        try:
            base = f"http://{self.selected_ip}:{self.selected_port}/api/scanner"
            with self.pending_lock:
                batch = list(self.pending_dispatch)
            for it in batch:
                try:
                    if it.get("kind") == "produce":
                        r = requests.post(base + "/produce", json={"scanner_id": self.device_id, "records": [it["record"]]}, timeout=4)
                    else:
                        r = requests.post(base + "/dispatch", json={"heat": it["heat"], "blooms": [it["bloom"]], "location": it["location"], "timestamp": it["timestamp"], "scanner_id": self.device_id}, timeout=4)
                    if r.status_code == 403:
                        self.db_access = False      # Admin ne permission hata di - ab bar-bar server ko mat maaro
                        break
                    if r.status_code == 200:
                        with self.pending_lock:
                            if it in self.pending_dispatch:
                                self.pending_dispatch.remove(it)
                            self.save_pending_dispatch()
                except Exception:
                    break
        finally:
            self.pending_flush_lock.release()

    def merge_dashboard_billet(self, heat, bloom):
        if not requests or (time.time() - self._dash_fail_ts < 20):
            return False
        try:
            r = requests.get(f"http://{self.selected_ip}:{self.selected_port}/api/scanner/heat_data", params={"heat": heat, "bloom": bloom, "scanner_id": self.device_id}, timeout=3)
            if r.status_code == 403:
                self.db_access = False
                return True
            data = r.json()
        except Exception:
            self._dash_fail_ts = time.time()
            return False
        for rec in data.get("records", []):
            b = str(rec.get("bloom", "")).strip().upper()
            if not any(str(x[4]).strip().upper() == b for x in self.scan_data):
                self.scan_data.append(self.build_row_dict([rec.get("heat") or heat, rec.get("grade") or "None", rec.get("section") or "None", rec.get("length") or "None", b, rec.get("status") or "Produced", rec.get("location") or "None", "Dashboard", rec.get("separation_status") or "OK", rec.get("shift_supervisor") or "None", rec.get("timestamp") or time.strftime("%Y-%m-%d %H:%M:%S")]))
                self.dash_imported.add(b)
            else:
                st_d = str(rec.get("status", "")).strip().lower()
                for x in self.scan_data:
                    if str(x[4]).strip().upper() == b:
                        cur = str(x[5]).strip().upper()
                        if st_d == "dispatched" and cur == "PRODUCED":
                            x[5] = "Dispatched"
                            x[6] = rec.get("location") or x[6]
                            x[10] = rec.get("timestamp") or x[10]
                        elif st_d == "deleted" and cur == "PRODUCED":
                            x[5] = "DELETED"
                        break
        return True

    def open_dash_file_popup(self, instance):
        if not self.use_dash_db():
            self.set_toast("Steel Dash DB permission required (Admin se allow karwao)")
            return
        self.is_popup_open = True
        box = BoxLayout(orientation="vertical", spacing=8, padding=10)
        h_in = TextInput(text=self.filename.text.strip().upper(), multiline=False)
        load_b = Button(text="Load heat and save locally", size_hint_y=None, height=44)
        cancel_b = Button(text="Cancel", size_hint_y=None, height=40)
        box.add_widget(Label(text="Heat No from Steel Dash (e.g. A44790):"))
        box.add_widget(h_in)
        box.add_widget(load_b)
        box.add_widget(cancel_b)
        pop = Popup(title="Dash File", content=box, size_hint=(0.9, 0.5), auto_dismiss=False)

        def close(*a):
            self.is_popup_open = False
            pop.dismiss()

        def do_load(x):
            key = re.sub(r"[^0-9]", "", h_in.text)
            if len(key) < 4:
                self.set_toast("Valid heat no daalo")
                return
            heat = "A" + (key[-5:] if len(key) > 5 else key)
            cur = self.filename.text.strip().upper()
            if self.scan_data and cur and cur != heat:
                self.set_toast(f"Pehle current heat ({cur}) Save/Clear karo")
                return
            close()
            self.set_toast("Steel Dash se data aa raha hai...")

            def worker():
                ok = self.merge_dashboard_billet(heat, "")
                Clock.schedule_once(lambda dt: self._after_dash_load(heat, ok), 0)
            threading.Thread(target=worker, daemon=True).start()

        load_b.bind(on_release=do_load)
        cancel_b.bind(on_release=close)
        pop.open()

    def _after_dash_load(self, heat, ok):
        if not ok:
            self.set_toast("Steel Dash se connection nahi hua (ya permission nahi)")
            return
        if not self.scan_data:
            self.set_toast(f"Steel Dash DB me {heat} ka koi billet nahi mila")
            return
        self.filename.text = heat
        self.count_label.text = str(len(self.scan_data))
        self.refresh_history_ui()
        self.save_file(None)
        self.set_toast(f"{heat}: {len(self.scan_data)} billet Steel Dash se aaye, local file save ho gayi")

    def generate_siren_file(self):
        try:
            if os.path.exists(self.siren_path):
                return
            rate, dur = 22050, 1.5
            frames = bytearray()
            phase = 0.0
            for i in range(int(rate * dur)):
                t = i / rate
                f = 900 + 300 * math.sin(2 * math.pi * t - math.pi / 2)
                phase += 2 * math.pi * f / rate
                v = max(-1.0, min(1.0, math.sin(phase) * 1.6))
                frames += struct.pack("<h", int(v * 30000))
            with wave.open(self.siren_path, "wb") as w:
                w.setnchannels(1); w.setsampwidth(2); w.setframerate(rate); w.writeframes(bytes(frames))
        except Exception:
            pass

    def start_siren(self):
        try:
            if SoundLoader and os.path.exists(self.siren_path):
                self._siren = SoundLoader.load(self.siren_path)
                if self._siren:
                    self._siren.loop = True; self._siren.volume = 1.0; self._siren.play()
        except Exception:
            pass

    def stop_siren(self):
        try:
            if self._siren:
                self._siren.stop(); self._siren.unload()
        except Exception:
            pass
        self._siren = None

    def show_alarm_overlay(self, title, msg):
        self.close_alarm_overlay(restore=False)
        self._alarm_prev_popup = self.is_popup_open
        self.is_popup_open = True
        box = BoxLayout(orientation="vertical", padding=16, spacing=12)
        box.add_widget(Label(text=title, font_size="22sp", bold=True))
        box.add_widget(Label(text=str(msg), font_size="17sp"))
        if self.allow_local_close:
            row = BoxLayout(spacing=10, size_hint_y=None, height=54)
            m_b, c_b = Button(text="Mute"), Button(text="Seen, close")
            m_b.bind(on_release=lambda x: self.stop_siren())
            c_b.bind(on_release=lambda x: self.close_alarm_overlay())
            row.add_widget(m_b); row.add_widget(c_b)
            box.add_widget(row)
        else:
            box.add_widget(Label(text="Sirf Steel Dash par acknowledge hone par band hoga."))
        pop = Popup(title="ALARM", content=box, size_hint=(1, 1), auto_dismiss=False, background="", background_color=(0.75, 0.08, 0.1, 1))
        self._alarm_popup = pop
        state = {"on": False}
        def flash(dt):
            state["on"] = not state["on"]
            pop.background_color = (0.85, 0.1, 0.12, 1) if state["on"] else (0.42, 0.04, 0.05, 1)
        self._alarm_flash_ev = Clock.schedule_interval(flash, 0.5)
        pop.open()
        self.start_siren()

    def close_alarm_overlay(self, restore=True):
        self.stop_siren()
        if self._alarm_flash_ev:
            self._alarm_flash_ev.cancel(); self._alarm_flash_ev = None
        if self._alarm_popup:
            self._alarm_popup.dismiss(); self._alarm_popup = None
            if restore:
                self.is_popup_open = self._alarm_prev_popup

    def open_device_registration_popup(self, dt=None):
        self.is_popup_open = True
        box = BoxLayout(orientation="vertical", padding=12, spacing=10)
        id_in = TextInput(text=self.device_id, multiline=False)
        loc_in = TextInput(text=self.device_location, multiline=False)
        save_b = Button(text="Save & Register", size_hint_y=None, height=46)
        box.add_widget(Label(text="Device ID")); box.add_widget(id_in)
        box.add_widget(Label(text="Location")); box.add_widget(loc_in)
        box.add_widget(save_b)
        pop = Popup(title="Register Scanner", content=box, size_hint=(0.9, 0.48), auto_dismiss=False)
        def done(x):
            self.device_id = id_in.text.strip().upper() or "SCANNER_01"
            self.device_location = loc_in.text.strip() or "Cooling Bed S1"
            self.is_registered = True
            self.config.set("AppConfigs", "device_id", self.device_id)
            self.config.set("AppConfigs", "device_location", self.device_location)
            self.config.set("AppConfigs", "is_registered", "true")
            self.config.write()
            self._refresh_chips_and_rows()
            self.is_popup_open = False
            pop.dismiss()
        save_b.bind(on_release=done)
        pop.open()


if __name__ == "__main__":
    ScannerApp().run()
