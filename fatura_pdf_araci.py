import json
import os
import sys
import tkinter as tk
from tkinter import filedialog, messagebox
import fitz
from openpyxl import load_workbook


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
        ["MYRIADPRO-REGULAR.OTF", "MyriadPro-Regular.otf", "MyriadPro-Regular.ttf"],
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


def run_process(fatura_path, siparis_path, out_dir):
    wb_fatura = load_workbook(fatura_path)
    wb_siparis = load_workbook(siparis_path, data_only=True)

    ws_sip_src = wb_siparis[wb_siparis.sheetnames[0]]
    siparis_map = {}
    for row in ws_sip_src.iter_rows(min_row=2, values_only=True):
        key = norm(row[1]) if len(row) > 1 else ""
        val = str(row[3]).strip() if len(row) > 3 and row[3] is not None else ""
        if key and key not in siparis_map:
            siparis_map[key] = val

    if "Siparisler" in wb_fatura.sheetnames:
        del wb_fatura["Siparisler"]
    ws_sip = wb_fatura.create_sheet(title="Siparisler")
    for row in ws_sip_src.iter_rows(values_only=True):
        ws_sip.append(list(row))

    target_name = "Fatura Bazında Liste"
    fatura_sheet_name = next(
        (name for name in wb_fatura.sheetnames if name.strip().lower() == target_name.lower()),
        None,
    )
    if not fatura_sheet_name:
        raise ValueError(f"'{target_name}' sekmesi bulunamadı. Mevcut sekmeler: {wb_fatura.sheetnames}")

    ws = wb_fatura[fatura_sheet_name]

    if tr_lower(ws["F1"].value) != "gerçek statü":
        ws.insert_cols(6)
        ws["F1"].value = "gerçek statü"

    max_row = ws.max_row
    max_col = ws.max_column
    for r in range(2, max_row + 1):
        ws[f"F{r}"].value = f'=_xlfn.XLOOKUP(C{r},Siparisler!B:B,Siparisler!D:D,"yok",0,1)'

    ws.auto_filter.ref = f"A1:{ws.cell(max_row, max_col).coordinate}"

    filtered_rows = []
    for r in range(2, max_row + 1):
        c_val = norm(ws.cell(r, 3).value)
        gercek_statu = siparis_map.get(c_val, "yok").strip()
        ulke = str(ws.cell(r, 7).value or "").strip()
        senaryo = str(ws.cell(r, 9).value or "").strip()
        fatura_statu = str(ws.cell(r, 13).value or "").strip()

        if (
            tr_lower(gercek_statu) == "iade edildi"
            and tr_lower(fatura_statu) == "oluşturuldu"
            and tr_lower(ulke) == "türkiye"
            and tr_lower(senaryo) == "e-arşiv"
        ):
            row_vals = [ws.cell(r, c).value for c in range(1, max_col + 1)]
            row_vals[5] = gercek_statu
            filtered_rows.append(row_vals)

    out_sheet_name = "Filtrelenenler"
    if out_sheet_name in wb_fatura.sheetnames:
        del wb_fatura[out_sheet_name]
    ws_filt = wb_fatura.create_sheet(title=out_sheet_name)

    headers = [ws.cell(1, c).value for c in range(1, max_col + 1)]
    ws_filt.append(headers)
    for row_vals in filtered_rows:
        ws_filt.append(row_vals)

    merged_path = os.path.join(out_dir, "birlesik_faturalar.xlsx")
    wb_fatura.save(merged_path)

    col_map = {str(h).strip(): idx for idx, h in enumerate(headers) if h is not None}

    def get_val(vals, name):
        idx = col_map.get(name)
        if idx is None or idx >= len(vals) or vals[idx] is None:
            return ""
        return str(vals[idx]).strip()

    template_pdf_path = find_template_pdf_path()
    pdf_path = os.path.join(out_dir, "iade_faturalar_3nusha.pdf")
    font_path = find_font_path()
    fontname = "MyriadProTR" if font_path else "helv"

    out_doc = fitz.open()
    for vals in filtered_rows:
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

    out_doc.save(pdf_path)
    out_doc.close()

    return merged_path, pdf_path, len(filtered_rows)


class App:
    def __init__(self, root):
        self.root = root
        self.root.title("Fatura Birleştirici & PDF Aracı")
        self.root.geometry("580x205")

        app_dir = get_app_dir()
        settings = load_settings()

        fatura_init = settings.get("fatura", "")
        siparis_init = settings.get("siparis", "")
        out_init = settings.get("out", app_dir)

        self.fatura_var = tk.StringVar(value=fatura_init if os.path.exists(fatura_init) else "")
        self.siparis_var = tk.StringVar(value=siparis_init if os.path.exists(siparis_init) else "")
        self.out_var = tk.StringVar(value=out_init if os.path.isdir(out_init) else app_dir)

        tk.Label(root, text="E-Dönüşüm Fatura Excel:").grid(row=0, column=0, sticky="w", padx=10, pady=10)
        tk.Entry(root, textvariable=self.fatura_var, width=48).grid(row=0, column=1)
        tk.Button(root, text="Seç", command=self.pick_fatura).grid(row=0, column=2, padx=5)

        tk.Label(root, text="Sipariş Kayıtları Excel:").grid(row=1, column=0, sticky="w", padx=10, pady=10)
        tk.Entry(root, textvariable=self.siparis_var, width=48).grid(row=1, column=1)
        tk.Button(root, text="Seç", command=self.pick_siparis).grid(row=1, column=2, padx=5)

        tk.Label(root, text="Çıktı Klasörü:").grid(row=2, column=0, sticky="w", padx=10, pady=10)
        tk.Entry(root, textvariable=self.out_var, width=48).grid(row=2, column=1)
        tk.Button(root, text="Seç", command=self.pick_out).grid(row=2, column=2, padx=5)

        tk.Button(root, text="Çalıştır", command=self.run, width=22, height=2).grid(row=3, column=1, pady=18)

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

    def run(self):
        if not self.fatura_var.get() or not self.siparis_var.get():
            messagebox.showwarning("Eksik Seçim", "Fatura Excel ve Sipariş Excel seçmelisin.")
            return
        self._persist()
        try:
            merged, pdf, count = run_process(
                self.fatura_var.get(),
                self.siparis_var.get(),
                self.out_var.get(),
            )
            messagebox.showinfo("Tamamlandı", f"Bitti!\nEşleşen Satır: {count}\nExcel: {merged}\nPDF: {pdf}")
        except Exception as e:
            messagebox.showerror("Hata", str(e))


if __name__ == "__main__":
    root = tk.Tk()
    App(root)
    root.mainloop()
