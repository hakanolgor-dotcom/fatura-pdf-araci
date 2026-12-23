from updater import APP_VERSION, check_and_self_update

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


def get_config_dir():
    local_app_data = os.environ.get("LOCALAPPDATA") or os.path.expanduser("~\\AppData\\Local")
    cfg_dir = os.path.join(local_app_data, "FaturaPDFAraci")
    os.makedirs(cfg_dir, exist_ok=True)
    return cfg_dir


def get_default_out_dir():
    user_profile = os.environ.get("USERPROFILE") or os.path.expanduser("~")
    for candidate in (
        os.path.join(user_profile, "OneDrive", "Desktop"),
        os.path.join(user_profile, "Desktop"),
        os.path.join(user_profile, "Documents"),
    ):
        if os.path.isdir(candidate):
            return candidate
    return get_config_dir()


SETTINGS_PATH = os.path.join(get_config_dir(), "ayarlar.json")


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
        self.root.geometry("760x560")
        self.root.minsize(700, 540)
        self.running = False

        self._setup_styles()

        app_dir = get_app_dir()
        settings = load_settings()

        fatura_init = settings.get("fatura", "")
        siparis_init = settings.get("siparis", "")
        default_out = get_default_out_dir()
        out_init = settings.get("out", default_out)
        if "FaturaPDFAraci\\releases\\" in out_init:
            out_init = default_out

        self.fatura_var = tk.StringVar(value=fatura_init if os.path.exists(fatura_init) else "")
        self.siparis_var = tk.StringVar(value=siparis_init if os.path.exists(siparis_init) else "")
        self.out_var = tk.StringVar(value=out_init if os.path.isdir(out_init) else default_out)
        self.status_var = tk.StringVar(value="Hazır")
        self.pct_var = tk.StringVar(value="%0")

        self.last_output_dir = None

        header = tk.Frame(root, bg="#1F2A44", padx=22, pady=16)
        header.pack(fill="x")
        tk.Label(header, text="Fatura PDF Aracı", bg="#1F2A44", fg="#FFFFFF",
                 font=("Segoe UI Semibold", 18)).grid(row=0, column=0, sticky="w")
        tk.Label(header, text="İade e-arşiv faturalarından 3 nüshalı gider pusulası hazırlar.",
                 bg="#1F2A44", fg="#C7D0E4", font=("Segoe UI", 10)).grid(row=1, column=0, sticky="w")
        tk.Label(header, text=f"v{APP_VERSION}", bg="#33436B", fg="#FFFFFF", padx=10, pady=3,
                 font=("Segoe UI", 9, "bold")).grid(row=0, column=1, sticky="e")
        header.columnconfigure(0, weight=1)

        container = ttk.Frame(root, padding=18, style="Bg.TFrame")
        container.pack(fill="both", expand=True)

        card = ttk.Frame(container, padding=16, style="Card.TFrame")
        card.pack(fill="x")
        card.columnconfigure(1, weight=1)

        self.marks = []
        self._add_row(card, 0, "Fatura Excel'i (e-dönüşüm)", self.fatura_var, self.pick_fatura)
        self._add_row(card, 1, "Sipariş kayıtları Excel'i", self.siparis_var, self.pick_siparis)
        self._add_row(card, 2, "Çıktı klasörü", self.out_var, self.pick_out)

        self.run_btn = tk.Button(
            container, text="PDF Oluştur", command=self.run,
            bg="#2F6FED", fg="#FFFFFF", activebackground="#2459C7",
            activeforeground="#FFFFFF", disabledforeground="#FFFFFF",
            relief="flat", bd=0, pady=11, font=("Segoe UI", 12, "bold"),
        )
        self.run_btn.pack(fill="x", pady=(14, 0))

        status_row = ttk.Frame(container, style="Bg.TFrame")
        status_row.pack(fill="x", pady=(14, 6))
        status_row.columnconfigure(0, weight=1)
        ttk.Label(status_row, textvariable=self.status_var, style="Status.TLabel").grid(row=0, column=0, sticky="w")
        ttk.Label(status_row, textvariable=self.pct_var, style="Pct.TLabel").grid(row=0, column=1, sticky="e")

        self.progress = ttk.Progressbar(
            container, orient="horizontal", mode="determinate", maximum=100,
            style="Accent.Horizontal.TProgressbar",
        )
        self.progress.pack(fill="x")

        self.open_btn = ttk.Button(container, text="Çıktı klasörünü aç",
                                   command=self.open_output, style="Browse.TButton")

        for var in (self.fatura_var, self.siparis_var, self.out_var):
            var.trace_add("write", lambda *_: self._refresh())
        self._refresh()

        threading.Thread(
            target=check_and_self_update,
            args=(self.root, lambda m: self.root.after(0, self.status_var.set, m)),
            kwargs={"progress_cb": lambda p, m: self.root.after(0, self._set_progress, p, m), "is_busy": lambda: self.running},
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
        style.configure("Status.TLabel", background=bg, foreground=muted, font=("Segoe UI", 9))
        style.configure("Pct.TLabel", background=bg, foreground=accent, font=("Segoe UI", 9, "bold"))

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
        pad_y = (0, 14) if row < 2 else (0, 0)
        ttk.Label(parent, text=f"{row + 1}. {label_text}", style="Label.TLabel").grid(
            row=row, column=0, sticky="w", padx=(0, 14), pady=pad_y
        )
        ttk.Entry(parent, textvariable=var, style="Modern.TEntry").grid(
            row=row, column=1, sticky="ew", padx=(0, 8), pady=pad_y
        )
        ttk.Button(parent, text="Seç", command=command, style="Browse.TButton").grid(
            row=row, column=2, pady=pad_y
        )
        mark = tk.Label(parent, width=2, bg="#FFFFFF", fg="#15803D", font=("Segoe UI", 13, "bold"))
        mark.grid(row=row, column=3, padx=(6, 0), pady=pad_y)
        self.marks.append((mark, var))

    def _refresh(self):
        """Seçilenlere ✓ koyar, eksik varsa butonu pasif yapar."""
        ok = []
        for i, (mark, var) in enumerate(self.marks):
            path = var.get()
            valid = os.path.isdir(path) if i == 2 else os.path.isfile(path)
            mark.config(text="✓" if valid else "")
            ok.append(valid)
        ready = all(ok) and not self.running
        self.run_btn.config(
            state="normal" if ready else "disabled",
            bg="#2F6FED" if ready else "#A7B4CC",
            cursor="hand2" if ready else "arrow",
        )

    def open_output(self):
        if self.last_output_dir and os.path.isdir(self.last_output_dir):
            os.startfile(self.last_output_dir)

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
        self.pct_var.set(f"%{pct:.0f}")
        self.status_var.set(msg)

    def run(self):
        if self.running:
            return
        if not self.fatura_var.get() or not self.siparis_var.get():
            messagebox.showwarning("Eksik Seçim", "Fatura Excel ve Sipariş Excel seçmelisin.")
            return

        self._persist()
        self.running = True
        self._refresh()
        self.open_btn.pack_forget()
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
        self._refresh()
        self.last_output_dir = os.path.dirname(pdf)
        self.open_btn.pack(pady=(14, 0))
        messagebox.showinfo(
            "Tamamlandı",
            f"Bitti!\nEşleşen Satır: {count}\nPDF: {pdf}\nExcel: {excel_path}",
        )


    def _on_error(self, message):
        self.running = False
        self._refresh()
        self.status_var.set("Hata oluştu.")
        messagebox.showerror("Hata", message)


if __name__ == "__main__":
    root = tk.Tk()
    App(root)
    root.mainloop()
