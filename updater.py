import json
import os
import shutil
import subprocess
import sys
import time
import urllib.request

# Her yeni yayında SADECE bu numarayı artır (GitHub'daki etiketle aynı olmalı: v1.0.10)
APP_VERSION = "1.0.10"
GITHUB_REPO = "hakanolgor-dotcom/fatura-pdf-araci"
ASSET_NAME = "FaturaPDFAraci.exe"


def _parse_version(tag):
    parts = []
    for p in str(tag or "").strip().lstrip("vV").split("."):
        try:
            parts.append(int(p))
        except ValueError:
            parts.append(0)
    return tuple(parts)


def _data_dir():
    base = os.environ.get("LOCALAPPDATA") or os.path.expanduser("~\\AppData\\Local")
    path = os.path.join(base, "FaturaPDFAraci")
    os.makedirs(path, exist_ok=True)
    return path


def _log(message):
    try:
        with open(os.path.join(_data_dir(), "guncelleme.log"), "a", encoding="utf-8") as f:
            f.write(f"{time.strftime('%Y-%m-%d %H:%M:%S')} v{APP_VERSION}: {message}\n")
    except OSError:
        pass


def _cleanup(current_exe):
    """Eski sürümden kalan dosyaları siler."""
    old_exe = current_exe + ".old"
    for _ in range(20):
        if not os.path.exists(old_exe):
            break
        try:
            os.remove(old_exe)
        except OSError:
            time.sleep(0.5)  # eski program henüz kapanmamış olabilir

    running = os.path.normcase(current_exe)
    for name in ("releases", "current", "bin"):
        folder = os.path.join(_data_dir(), name)
        if not running.startswith(os.path.normcase(folder) + os.sep):
            shutil.rmtree(folder, ignore_errors=True)


def check_and_self_update(root, status_cb=None, progress_cb=None, is_busy=None):
    if not getattr(sys, "frozen", False):
        return

    current_exe = os.path.abspath(sys.executable)
    new_exe = current_exe + ".new"
    old_exe = current_exe + ".old"

    def status(msg):
        if status_cb:
            root.after(0, status_cb, msg)

    try:
        _cleanup(current_exe)

        api_url = f"https://api.github.com/repos/{GITHUB_REPO}/releases/latest"
        req = urllib.request.Request(api_url, headers={"User-Agent": "FaturaPDFAraci-Updater"})
        with urllib.request.urlopen(req, timeout=8) as resp:
            data = json.loads(resp.read().decode("utf-8"))

        tag = str(data.get("tag_name", "")).strip()
        if _parse_version(tag) <= _parse_version(APP_VERSION):
            return

        asset = next((a for a in data.get("assets", []) if a.get("name") == ASSET_NAME), None)
        if not asset:
            _log(f"{tag} yayınında {ASSET_NAME} yok")
            return

        status(f"Yeni sürüm ({tag}) indiriliyor...")
        total = int(asset.get("size") or 0)
        done = 0
        last_ui = 0.0
        with urllib.request.urlopen(asset["browser_download_url"], timeout=90) as r, open(new_exe, "wb") as f:
            while True:
                chunk = r.read(65536)
                if not chunk:
                    break
                f.write(chunk)
                done += len(chunk)
                if progress_cb and total and time.monotonic() - last_ui >= 0.15:
                    last_ui = time.monotonic()
                    pct = min(99.0, done * 100.0 / total)
                    root.after(0, progress_cb, pct, f"Yeni sürüm ({tag}) indiriliyor...")

        if not total or done != total:
            raise OSError(f"Eksik indirme: {done}/{total}")

        # Kullanıcının işlemi sürüyorsa bitmesini bekle
        while is_busy and is_busy():
            time.sleep(1)

        # Windows çalışan exe'yi sildirmez ama adını değiştirmeye izin verir
        os.replace(current_exe, old_exe)
        try:
            os.replace(new_exe, current_exe)
            env = dict(os.environ, PYINSTALLER_RESET_ENVIRONMENT="1")
            subprocess.Popen([current_exe], cwd=os.path.dirname(current_exe), env=env, close_fds=True)
        except OSError:
            os.replace(old_exe, current_exe)  # sorun olursa eskisini geri koy
            raise

        root.after(0, root.destroy)
    except Exception as e:
        _log(repr(e))
        status("Güncelleme yapılamadı; mevcut sürümle devam ediliyor.")
        try:
            os.remove(new_exe)
        except OSError:
            pass
