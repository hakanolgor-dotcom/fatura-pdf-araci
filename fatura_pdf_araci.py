import subprocess
import urllib.request

APP_VERSION = "1.0.7"
GITHUB_REPO = "hakanolgor-dotcom/fatura-pdf-araci"
ASSET_NAME = "FaturaPDFAraci.exe"


def _parse_version(tag):
    clean = str(tag or "").strip().lstrip("vV")
    parts = []
    for p in clean.split("."):
        try:
            parts.append(int(p))
        except ValueError:
            parts.append(0)
    return tuple(parts)


def _get_update_dir(exe_path):
    exe_dir = os.path.dirname(exe_path)
    upper = exe_dir.upper()
    if "ONEDRIVE" in upper or not os.access(exe_dir, os.W_OK):
        local_app_data = os.environ.get("LOCALAPPDATA") or os.path.expanduser("~\\AppData\\Local")
        fallback_dir = os.path.join(local_app_data, "FaturaPDFAraci", "bin")
        os.makedirs(fallback_dir, exist_ok=True)
        return fallback_dir
    return exe_dir


def _get_releases_root():
    local_app_data = os.environ.get("LOCALAPPDATA") or os.path.expanduser("~\\AppData\\Local")
    root_dir = os.path.join(local_app_data, "FaturaPDFAraci", "releases")
    os.makedirs(root_dir, exist_ok=True)
    return root_dir


def _launch_exe_detached(exe_path):
    exe_dir = os.path.dirname(exe_path)
    subprocess.Popen(
        [exe_path],
        cwd=exe_dir,
        close_fds=True,
        creationflags=subprocess.CREATE_NO_WINDOW | subprocess.DETACHED_PROCESS,
    )

import time

def check_and_self_update(root, status_cb=None, progress_cb=None):
    if not getattr(sys, "frozen", False):
        return

    api_url = f"https://api.github.com/repos/{GITHUB_REPO}/releases/latest"
    req = urllib.request.Request(api_url, headers={"User-Agent": "FaturaPDFAraci-Updater"})

    try:
        with urllib.request.urlopen(req, timeout=8) as resp:
            data = json.loads(resp.read().decode("utf-8"))
    except Exception:
        return

    tag = str(data.get("tag_name", "")).strip()
    if _parse_version(tag) <= _parse_version(APP_VERSION):
        return

    download_url = None
    for asset in data.get("assets", []):
        if asset.get("name") == ASSET_NAME:
            download_url = asset.get("browser_download_url")
            break
    if not download_url:
        return

    clean_tag = tag.lstrip("vV")
    release_dir = os.path.join(_get_releases_root(), f"v{clean_tag}")
    os.makedirs(release_dir, exist_ok=True)

    target_exe = os.path.join(release_dir, ASSET_NAME)
    part_exe = target_exe + ".part"

    current_exe = os.path.abspath(sys.executable)
    if os.path.normcase(current_exe) == os.path.normcase(target_exe):
        return

    if status_cb:
        root.after(0, status_cb, f"Yeni sürüm ({tag}) indiriliyor...")

    try:
        if not os.path.exists(target_exe):
            start_t = time.monotonic()
            last_ui_t = 0.0
            downloaded = 0

            with urllib.request.urlopen(download_url, timeout=90) as r, open(part_exe, "wb") as f:
                total_header = r.headers.get("Content-Length")
                total_bytes = int(total_header) if total_header and total_header.isdigit() else 0

                while True:
                    chunk = r.read(65536)
                    if not chunk:
                        break
                    f.write(chunk)
                    downloaded += len(chunk)

                    now = time.monotonic()
                    if now - last_ui_t >= 0.15:
                        last_ui_t = now
                        elapsed = max(now - start_t, 0.001)
                        mb_done = downloaded / (1024 * 1024)
                        mb_speed = mb_done / elapsed

                        if total_bytes > 0:
                            pct = min(99.0, (downloaded / total_bytes) * 100.0)
                            mb_total = total_bytes / (1024 * 1024)
                            msg = f"Yeni sürüm ({tag}) indiriliyor: {mb_done:.1f} / {mb_total:.1f} MB ({mb_speed:.1f} MB/s)"
                        else:
                            pct = 0.0
                            msg = f"Yeni sürüm ({tag}) indiriliyor: {mb_done:.1f} MB ({mb_speed:.1f} MB/s)"

                        if progress_cb:
                            root.after(0, progress_cb, 100.0, f"Yeni sürüm ({tag}) indirildi, başlatılıyor...")
                        elif status_cb:
                            root.after(0, status_cb, msg)
            if os.path.getsize(part_exe) < 1024 * 1024:
                os.remove(part_exe)
                return
            os.replace(part_exe, target_exe)

        if status_cb:
            root.after(0, status_cb, f"Sürüm {tag} başlatılıyor...")

        _launch_exe_detached(target_exe)
        root.after(150, root.destroy)
    except Exception:
        if os.path.exists(part_exe):
            try:
                os.remove(part_exe)
            except OSError:
                pass
        return

    if not getattr(sys, "frozen", False):
        return

    api_url = f"https://api.github.com/repos/{GITHUB_REPO}/releases/latest"
    req = urllib.request.Request(api_url, headers={"User-Agent": "FaturaPDFAraci-Updater"})

    try:
        with urllib.request.urlopen(req, timeout=8) as resp:
            data = json.loads(resp.read().decode("utf-8"))
    except Exception:
        return

    tag = data.get("tag_name", "")
    if _parse_version(tag) <= _parse_version(APP_VERSION):
        return

    download_url = None
    for asset in data.get("assets", []):
        if asset.get("name") == ASSET_NAME:
            download_url = asset.get("browser_download_url")
            break
    if not download_url:
        return

    exe_path = os.path.abspath(sys.executable)
    target_dir = _get_update_dir(exe_path)
    clean_tag = str(tag).strip().lstrip("vV")
    versioned_exe = os.path.join(target_dir, f"FaturaPDFAraci-{clean_tag}.exe")
    part_exe = versioned_exe + ".part"
    launcher_exe = os.path.join(target_dir, ASSET_NAME)
    bat_path = os.path.join(target_dir, "_apply_update.cmd")

    if status_cb:
        root.after(0, status_cb, f"Yeni sürüm ({tag}) indiriliyor...")

    try:
        with urllib.request.urlopen(download_url, timeout=60) as r, open(part_exe, "wb") as f:
            while True:
                chunk = r.read(65536)
                if not chunk:
                    break
                f.write(chunk)
        if os.path.getsize(part_exe) < 1024 * 1024:
            os.remove(part_exe)
            return
        os.replace(part_exe, versioned_exe)
    except Exception:
        if os.path.exists(part_exe):
            try:
                os.remove(part_exe)
            except OSError:
                pass
        return

    bat_content = f"""@echo off
setlocal
set "VER_EXE={versioned_exe}"
set "LIVE_EXE={launcher_exe}"
set "ORIG_EXE={exe_path}"

set /a n=0
:retry
copy /y "%VER_EXE%" "%LIVE_EXE%" > nul 2>&1
if exist "%LIVE_EXE%" goto run_live
set /a n+=1
if %n% GEQ 25 goto run_ver
ping 127.0.0.1 -n 2 > nul
goto retry

:run_live
start "" "%LIVE_EXE%"
goto done

:run_ver
start "" "%VER_EXE%"

:done
timeout /t 2 /nobreak > nul 2>&1
del "%~f0" > nul 2>&1
"""
    with open(bat_path, "w", encoding="utf-8") as f:
        f.write(bat_content)

    subprocess.Popen(
        ["cmd.exe", "/d", "/c", bat_path],
        cwd=target_dir,
        creationflags=subprocess.CREATE_NO_WINDOW | subprocess.DETACHED_PROCESS,
    )
    root.after(0, root.destroy)



import json
import os
import sys
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import fitz
from openpyxl import Workbook, load_workbook
from datetime import datetime

def create_run_output_dir(base_out_dir):
    stamp = datetime.now().strftime("%Y-%m-%d-%H-%M-%S")
    run_dir = os.path.join(base_out_dir, f"Gider Pusulasi ({stamp})")
    os.makedirs(run_dir, exist_ok=True)
    return run_dir



def get_app_dir():
    if getattr(sys, "frozen", False):
        return os.path.dirname(os.path.abspath(sys.executable))
    return os.path.dirname(os.path.abspath(__file__))


def get_bundle_dir():
    if getattr(sys, "frozen", False) and hasattr(sys, "_MEIPASS"):
        return sys._MEIPASS
    return get_app_dir()


SETTINGS_PATH = os.path.join(get_app_dir(), "ayarlar.json")

STUB_COORDS = [
    {
        "musteri_adi": (652.01, 392.03),
        "fiyat1": (742.62, 301.90),
        "fiyat2": (796.56, 301.90),
        "kdv": (792.60, 215.89),
        "tarih": (737.90, 75.14),
        "fatura_no": (737.90, 65.72),
        "toplam_tutar": (737.90, 56.30),
    },
    {
        "musteri_adi": (370.02, 392.03),
        "fiyat1": (462.62, 301.90),
        "fiyat2": (516.56, 301.90),
        "kdv": (520.61, 215.89),
        "tarih": (461.90, 75.14),
        "fatura_no": (461.90, 65.72),
        "toplam_tutar": (461.90, 56.30),
    },
    {
        "musteri_adi": (85.07, 392.03),
        "fiyat1": (183.66, 301.90),
        "fiyat2": (237.61, 301.90),
        "kdv": (237.61, 215.89),
        "tarih": (173.94, 75.14),
        "fatura_no": (173.94, 65.72),
        "toplam_tutar": (173.94, 56.30),
    },
]


def load_settings():
    if os.path.exists(SETTINGS_PATH):
        try:
            with open(SETTINGS_PATH, "r", encoding="utf-8") as f:
                data = json.load(f)
                if isinstance(data, dict):
                    return data
        except Exception:
            pass
    return {}


def save_settings(data):
    with open(SETTINGS_PATH, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)


def norm(val):
    return "" if val is None else str(val).strip().removesuffix(".0")


def tr_lower(val):
    return str(val or "").strip().replace("İ", "i").replace("I", "ı").lower()


def find_resource_path(filenames, fallback_system_paths=None):
    app_dir = get_app_dir()
    bundle_dir = get_bundle_dir()
    candidates = []
    for folder in (app_dir, bundle_dir):
        for name in filenames:
            candidates.append(os.path.join(folder, name))
    if fallback_system_paths:
        candidates.extend(fallback_system_paths)

    for path in candidates:
        if os.path.exists(path):
            return path
    return None


def find_font_path():
    return find_resource_path(
        ["MyriadPro-Regular.ttf", "MYRIADPRO-REGULAR.OTF", "MyriadPro-Regular.otf"],
        fallback_system_paths=[r"C:\Windows\Fonts\arial.ttf", r"C:\Windows\Fonts\calibri.ttf"],
    )


def find_template_pdf_path():
    path = find_resource_path(["taslak.pdf"])
    if not path:
        raise FileNotFoundError("Gömülü veya yerel taslak.pdf bulunamadı.")
    return path


def draw_text_baseline(page, x, y, text, fontname, font_path, fontsize=9):
    if not text:
        return
    y_top = page.rect.height - y
    point = fitz.Point(x, y_top)
    if font_path:
        rc = page.insert_text(
            point,
            str(text),
            fontname=fontname,
            fontfile=font_path,
            fontsize=fontsize,
            color=(0, 0, 0),
        )
        if rc >= 0:
            return
    page.insert_text(point, str(text), fontsize=fontsize, color=(0, 0, 0))


def run_process(fatura_path, siparis_path, out_dir, progress_cb=None):
    def report(pct, msg):
        if progress_cb:
            progress_cb(max(0, min(100, pct)), msg)

    report(5, "Sipariş kayıtları okunuyor...")
    wb_fatura = load_workbook(fatura_path, data_only=True)
    wb_siparis = load_workbook(siparis_path, data_only=True)

    ws_sip_src = wb_siparis[wb_siparis.sheetnames[0]]
    siparis_map = {}
    for row in ws_sip_src.iter_rows(min_row=2, values_only=True):
        key = norm(row[1]) if len(row) > 1 else ""
        val = str(row[3]).strip() if len(row) > 3 and row[3] is not None else ""
        if key and key not in siparis_map:
            siparis_map[key] = val

    report(20, "Fatura listesi filtreleniyor...")
    target_name = "Fatura Bazında Liste"
    fatura_sheet_name = next(
        (name for name in wb_fatura.sheetnames if name.strip().lower() == target_name.lower()),
        None,
    )
    if not fatura_sheet_name:
        raise ValueError(f"'{target_name}' sekmesi bulunamadı. Mevcut sekmeler: {wb_fatura.sheetnames}")

    ws = wb_fatura[fatura_sheet_name]
    headers = [ws.cell(1, c).value for c in range(1, ws.max_column + 1)]
    excel_path = os.path.join(out_dir, "gider_pusulasi.xlsx")
    col_map = {str(h).strip(): idx for idx, h in enumerate(headers) if h is not None}

    def get_val(vals, name):
        idx = col_map.get(name)
        if idx is None or idx >= len(vals) or vals[idx] is None:
            return ""
        return str(vals[idx]).strip()

    filtered_rows = []
    total_rows = max(1, ws.max_row - 1)
    for r in range(2, ws.max_row + 1):
        vals = [ws.cell(r, c).value for c in range(1, ws.max_column + 1)]
        c_val = norm(vals[2] if len(vals) > 2 else None)
        gercek_statu = siparis_map.get(c_val, "yok").strip()
        ulke = get_val(vals, "Ülke")
        senaryo = get_val(vals, "Senaryo")
        fatura_statu = get_val(vals, "Fatura Statüsü")

        if (
            tr_lower(gercek_statu) == "iade edildi"
            and tr_lower(fatura_statu) == "oluşturuldu"
            and tr_lower(ulke) == "türkiye"
            and tr_lower(senaryo) == "e-arşiv"
        ):
            filtered_rows.append(vals)

        if r % 50 == 0 or r == ws.max_row:
            pct = 20 + int(((r - 1) / total_rows) * 25)
            report(pct, f"Satırlar taranıyor ({r - 1}/{total_rows})...")

    if not filtered_rows:
        raise ValueError("Filtre kriterlerine uyan fatura satırı bulunamadı; PDF oluşturulmadı.")

    report(48, "PDF şablonu ve yazı tipi hazırlanıyor...")
    template_pdf_path = find_template_pdf_path()
    os.makedirs(out_dir, exist_ok=True)
    pdf_path = os.path.join(out_dir, "iade_faturalar_3nusha.pdf")
    font_path = find_font_path()
    fontname = "MyriadProTR" if font_path else "helv"

    out_doc = fitz.open()
    total_filtered = len(filtered_rows)

    for i, vals in enumerate(filtered_rows, start=1):
        ad = get_val(vals, "Müşteri Ad")
        soyad = get_val(vals, "Müşteri Soyad")
        row_data = {
            "musteri_adi": f"{ad} {soyad}".strip(),
            "fatura_no": get_val(vals, "Fatura No"),
            "tarih": get_val(vals, "Fatura Tarihi"),
            "tutar": get_val(vals, "Toplam Tutar"),
            "kdv": get_val(vals, "KDV Tutarı"),
        }

        tpl = fitz.open(template_pdf_path)
        out_doc.insert_pdf(tpl, from_page=0, to_page=0)
        tpl.close()
        page = out_doc[-1]

        for coords in STUB_COORDS:
            draw_text_baseline(page, *coords["musteri_adi"], row_data["musteri_adi"], fontname, font_path, 9)
            draw_text_baseline(page, *coords["fiyat1"], row_data["tutar"], fontname, font_path, 9)
            draw_text_baseline(page, *coords["fiyat2"], row_data["tutar"], fontname, font_path, 9)
            draw_text_baseline(page, *coords["kdv"], row_data["kdv"], fontname, font_path, 9)
            draw_text_baseline(page, *coords["tarih"], row_data["tarih"], fontname, font_path, 9)
            draw_text_baseline(page, *coords["fatura_no"], row_data["fatura_no"], fontname, font_path, 9)
            draw_text_baseline(page, *coords["toplam_tutar"], row_data["tutar"], fontname, font_path, 9)

        pct = 50 + int((i / total_filtered) * 45)
        report(pct, f"PDF sayfaları oluşturuluyor ({i}/{total_filtered})...")

    report(98, "PDF dosyası kaydediliyor...")
    wb_out = Workbook()
    ws_out = wb_out.active
    ws_out.title = "Filtrelenen Faturalar"
    ws_out.append([str(h).strip() if h is not None else "" for h in headers])
    for vals in filtered_rows:
        ws_out.append(vals)
    wb_out.save(excel_path)
    out_doc.save(pdf_path)
    out_doc.close()
    report(100, "Tamamlandı.")

    return pdf_path, excel_path, total_filtered



class App:
    def __init__(self, root):
        self.root = root
        self.root.title(f"Fatura PDF Aracı — v{APP_VERSION}")
        self.root.geometry("760x480")
        self.root.minsize(700, 460)
        self.running = False

        self._setup_styles()

        app_dir = get_app_dir()
        settings = load_settings()

        fatura_init = settings.get("fatura", "")
        siparis_init = settings.get("siparis", "")
        out_init = settings.get("out", app_dir)

        self.fatura_var = tk.StringVar(value=fatura_init if os.path.exists(fatura_init) else "")
        self.siparis_var = tk.StringVar(value=siparis_init if os.path.exists(siparis_init) else "")
        self.out_var = tk.StringVar(value=out_init if os.path.isdir(out_init) else app_dir)
        self.status_var = tk.StringVar(value="Hazır")
        self.pct_var = tk.StringVar(value="%0")

        container = ttk.Frame(root, padding=18, style="Bg.TFrame")
        container.pack(fill="both", expand=True)

        header = ttk.Frame(container, style="Bg.TFrame")
        header.pack(fill="x", pady=(0, 12))
        ttk.Label(header, text="Fatura PDF Aracı", style="Title.TLabel").pack(anchor="w")
        ttk.Label(
            header,
            text="İade e-arşiv faturalarını eşleştirip 3 nüshalı PDF çıktısı üretir.",
            style="Subtitle.TLabel",
        ).pack(anchor="w", pady=(2, 0))


        card = ttk.Frame(container, padding=14, style="Card.TFrame")
        card.pack(fill="x")
        card.columnconfigure(1, weight=1)

        self._add_row(card, 0, "E-Dönüşüm Fatura Excel", self.fatura_var, self.pick_fatura)
        self._add_row(card, 1, "Sipariş Kayıtları Excel", self.siparis_var, self.pick_siparis)
        self._add_row(card, 2, "Çıktı Klasörü", self.out_var, self.pick_out)

        progress_card = ttk.Frame(container, padding=(14, 12), style="Card.TFrame")
        progress_card.pack(fill="x", pady=(12, 0))
        progress_card.columnconfigure(0, weight=1)

        status_row = ttk.Frame(progress_card, style="Card.TFrame")
        status_row.grid(row=0, column=0, sticky="ew", pady=(0, 6))
        status_row.columnconfigure(0, weight=1)
        ttk.Label(status_row, textvariable=self.status_var, style="Status.TLabel").grid(row=0, column=0, sticky="w")
        ttk.Label(status_row, textvariable=self.pct_var, style="Pct.TLabel").grid(row=0, column=1, sticky="e")

        self.progress = ttk.Progressbar(
            progress_card,
            orient="horizontal",
            mode="determinate",
            maximum=100,
            style="Accent.Horizontal.TProgressbar",
        )
        self.progress.grid(row=1, column=0, sticky="ew")

        actions = ttk.Frame(container, style="Bg.TFrame")
        actions.pack(fill="x", pady=(14, 0))

        self.run_btn = tk.Button(
            actions,
            text="PDF Oluştur",
            command=self.run,
            bg="#2563EB",
            fg="#FFFFFF",
            activebackground="#1D4ED8",
            activeforeground="#FFFFFF",
            disabledforeground="#E2E8F0",
            relief="flat",
            bd=0,
            padx=22,
            pady=9,
            font=("Segoe UI", 10, "bold"),
            cursor="hand2",
        )

        self.run_btn.pack(side="right")

        threading.Thread(
            target=check_and_self_update,
            args=(self.root, lambda m: self.root.after(0, self.status_var.set, m)),
            kwargs={"progress_cb": lambda p, m: self.root.after(0, self._set_progress, p, m)},
            daemon=True,
        ).start()



    def _setup_styles(self):
        bg = "#F4F6F9"
        card_bg = "#FFFFFF"
        text = "#0F172A"
        muted = "#475569"
        accent = "#2563EB"
        accent_hover = "#1D4ED8"

        self.root.configure(bg=bg)
        style = ttk.Style(self.root)
        try:
            style.theme_use("clam")
        except tk.TclError:
            pass

        style.configure("Bg.TFrame", background=bg)
        style.configure("Card.TFrame", background=card_bg, relief="solid", borderwidth=1)
        style.configure("Title.TLabel", background=bg, foreground=text, font=("Segoe UI", 15, "bold"))
        style.configure("Subtitle.TLabel", background=bg, foreground=muted, font=("Segoe UI", 9))
        style.configure("Label.TLabel", background=card_bg, foreground=text, font=("Segoe UI", 9, "bold"))
        style.configure("Status.TLabel", background=card_bg, foreground=muted, font=("Segoe UI", 9))
        style.configure("Pct.TLabel", background=card_bg, foreground=accent, font=("Segoe UI", 9, "bold"))

        style.configure(
            "Modern.TEntry",
            fieldbackground="#F8FAFC",
            foreground=text,
            bordercolor="#CBD5E1",
            padding=6,
        )
        style.configure(
            "Browse.TButton",
            background="#E2E8F0",
            foreground=text,
            borderwidth=0,
            padding=(12, 6),
            font=("Segoe UI", 9),
        )
        style.map("Browse.TButton", background=[("active", "#CBD5E1")])

        style.configure(
            "Accent.TButton",
            background=accent,
            foreground="#FFFFFF",
            borderwidth=0,
            padding=(20, 9),
            font=("Segoe UI", 10, "bold"),
        )
        style.map(
            "Accent.TButton",
            foreground=[("active", "#FFFFFF"), ("disabled", "#E2E8F0")],
            background=[("active", accent_hover), ("disabled", "#94A3B8")],
        )


        style.configure(
            "Accent.Horizontal.TProgressbar",
            troughcolor="#E2E8F0",
            background=accent,
            bordercolor="#E2E8F0",
            lightcolor=accent,
            darkcolor=accent,
            thickness=10,
        )

    def _add_row(self, parent, row, label_text, var, command):
        pad_y = (0, 10) if row < 2 else (0, 0)
        ttk.Label(parent, text=label_text, style="Label.TLabel").grid(
            row=row, column=0, sticky="w", padx=(0, 12), pady=pad_y
        )
        ttk.Entry(parent, textvariable=var, style="Modern.TEntry").grid(
            row=row, column=1, sticky="ew", padx=(0, 8), pady=pad_y
        )
        ttk.Button(parent, text="Seç", command=command, style="Browse.TButton").grid(
            row=row, column=2, pady=pad_y
        )

    def _persist(self):
        save_settings({
            "fatura": self.fatura_var.get(),
            "siparis": self.siparis_var.get(),
            "out": self.out_var.get(),
        })

    def pick_fatura(self):
        p = filedialog.askopenfilename(filetypes=[("Excel", "*.xlsx *.xlsm")])
        if p:
            self.fatura_var.set(p)
            self._persist()

    def pick_siparis(self):
        p = filedialog.askopenfilename(filetypes=[("Excel", "*.xlsx *.xlsm")])
        if p:
            self.siparis_var.set(p)
            self._persist()

    def pick_out(self):
        p = filedialog.askdirectory()
        if p:
            self.out_var.set(p)
            self._persist()

    def _set_progress(self, pct, msg):
        self.progress["value"] = pct
        self.pct_var.set(f"%{pct}")
        self.status_var.set(msg)

    def run(self):
        if self.running:
            return
        if not self.fatura_var.get() or not self.siparis_var.get():
            messagebox.showwarning("Eksik Seçim", "Fatura Excel ve Sipariş Excel seçmelisin.")
            return

        self._persist()
        self.running = True
        self.run_btn.config(state="disabled")
        self._set_progress(0, "Başlatılıyor...")

        fatura_path = self.fatura_var.get()
        siparis_path = self.siparis_var.get()
        out_dir = self.out_var.get()

        def worker():
            try:
                run_dir = create_run_output_dir(out_dir)
                pdf, excel_path, count = run_process(
                    fatura_path,
                    siparis_path,
                    run_dir,
                    progress_cb=lambda p, m: self.root.after(0, self._set_progress, p, m),
                )
                self.root.after(0, self._on_success, pdf, excel_path, count)
            except Exception as e:
                self.root.after(0, self._on_error, str(e))

        threading.Thread(target=worker, daemon=True).start()

    def _on_success(self, pdf, excel_path, count):
        self.running = False
        self.run_btn.config(state="normal")
        messagebox.showinfo(
            "Tamamlandı",
            f"Bitti!\nEşleşen Satır: {count}\nPDF: {pdf}\nExcel: {excel_path}",
        )


    def _on_error(self, message):
        self.running = False
        self.run_btn.config(state="normal")
        self.status_var.set("Hata oluştu.")
        messagebox.showerror("Hata", message)


if __name__ == "__main__":
    root = tk.Tk()
    App(root)
    root.mainloop()
