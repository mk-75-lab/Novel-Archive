import base64
import io
import json
import os
import re
import subprocess
import threading
import time
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

import pythoncom
import requests
import win32api
import win32com.client
import win32con
import win32gui
import win32ui
from PIL import Image
from watchdog.events import FileSystemEventHandler
from watchdog.observers import Observer

HOST = "127.0.0.1"
PORT = 8765
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DROP_DIR = os.path.join(BASE_DIR, "drop_shortcuts")

pending_queue = []
queue_lock = threading.Lock()


def clean_title(raw_name: str) -> str:
    """ショートカット名から余計な記号やバージョン表記を軽く削って検索しやすくする"""
    name = os.path.splitext(raw_name)[0]
    name = re.sub(r"\s*-\s*ショートカット$", "", name)
    name = re.sub(r"\s*\(ショートカット\)$", "", name)
    name = re.sub(r"【.*?】|\[.*?\]|\(.*?\)", "", name)
    name = re.sub(r"\s*(ver|v)\s*\d+(\.\d+)*.*$", "", name, flags=re.IGNORECASE)
    return name.strip() or os.path.splitext(raw_name)[0]


def fetch_vndb_info(title: str):
    """第1段階：VNDB APIで検索してカバー画像URLと開発ブランド名を取得"""
    url = "https://api.vndb.org/kana/vn"
    payload = {
        "filters": ["search", "=", title],
        "fields": "title, alttitle, image.url, developers.name",
        "results": 1,
    }
    try:
        res = requests.post(url, json=payload, timeout=8)
        if res.status_code == 200:
            data = res.json()
            results = data.get("results", [])
            if results:
                vn = results[0]
                img_obj = vn.get("image") or {}
                image_url = img_obj.get("url", "")
                devs = vn.get("developers") or []
                maker = devs[0].get("name", "") if devs else ""
                return image_url, maker
    except Exception as e:
        print(f"[VNDB検索エラー] {title}: {e}")
    return None, None


def extract_exe_icon_base64(exe_path: str) -> str:
    """第2段階：.exeからアイコンを抽出してPNGのBase64データURIに変換"""
    if not exe_path or not os.path.exists(exe_path):
        return ""

    large_icons = []
    small_icons = []
    try:
        large_icons, small_icons = win32gui.ExtractIconEx(exe_path, 0)
        hicon = large_icons[0] if large_icons else (small_icons[0] if small_icons else None)
        if not hicon:
            return ""

        ico_x = win32api.GetSystemMetrics(win32con.SM_CXICON)
        ico_y = win32api.GetSystemMetrics(win32con.SM_CYICON)

        hdc = win32ui.CreateDCFromHandle(win32gui.GetDC(0))
        hbmp = win32ui.CreateBitmap()
        hbmp.CreateCompatibleBitmap(hdc, ico_x, ico_y)
        hdc_mem = hdc.CreateCompatibleDC()
        hdc_mem.SelectObject(hbmp)

        win32gui.DrawIconEx(
            hdc_mem.GetHandleOutput(),
            0,
            0,
            hicon,
            ico_x,
            ico_y,
            0,
            None,
            win32con.DI_NORMAL,
        )

        bmpinfo = hbmp.GetInfo()
        bmpstr = hbmp.GetBitmapBits(True)
        img = Image.frombuffer(
            "RGBA",
            (bmpinfo["bmWidth"], bmpinfo["bmHeight"]),
            bmpstr,
            "raw",
            "BGRA",
            0,
            1,
        )

        # 扱いやすいサイズにリサイズ（お好みで変更可）
        img = img.resize((128, 128), Image.Resampling.LANCZOS)

        buf = io.BytesIO()
        img.save(buf, format="PNG")
        b64_str = base64.b64encode(buf.getvalue()).decode("utf-8")

        # GDIリソース解放
        win32gui.DeleteObject(hbmp.GetHandle())
        hdc_mem.DeleteDC()
        hdc.DeleteDC()

        return f"data:image/png;base64,{b64_str}"
    except Exception as e:
        print(f"[アイコン抽出エラー] {exe_path}: {e}")
        return ""
    finally:
        for icon in large_icons:
            try:
                win32gui.DestroyIcon(icon)
            except Exception:
                pass
        for icon in small_icons:
            try:
                win32gui.DestroyIcon(icon)
            except Exception:
                pass


def parse_shortcut(lnk_path: str):
    """WScript.Shellを使って.lnkの中身を解析"""
    pythoncom.CoInitialize()
    try:
        shell = win32com.client.Dispatch("WScript.Shell")
        shortcut = shell.CreateShortCut(lnk_path)
        target_path = shortcut.Targetpath or ""
        arguments = shortcut.Arguments or ""
        working_dir = shortcut.WorkingDirectory or (
            os.path.dirname(target_path) if target_path else ""
        )
        raw_name = os.path.basename(lnk_path)
        title = clean_title(raw_name)
        return {
            "title": title,
            "exePath": target_path,
            "args": arguments,
            "workDir": working_dir,
        }
    finally:
        pythoncom.CoUninitialize()


def process_lnk_file(lnk_path: str):
    """ショートカットの解析→情報取得→キュー追加→元ファイル削除の一連の流れ"""
    # コピー直後のファイルロックを回避するため少し待機
    for _ in range(10):
        try:
            with open(lnk_path, "rb"):
                break
        except OSError:
            time.sleep(0.2)

    if not os.path.exists(lnk_path):
        return

    print(f"[検知] ショートカット解析開始: {os.path.basename(lnk_path)}")
    try:
        info = parse_shortcut(lnk_path)
        if not info["exePath"]:
            print(f"[スキップ] リンク先が見つかりません: {lnk_path}")
            return

        # 第1段階：VNDB検索（商業判定）
        image_data, maker_name = fetch_vndb_info(info["title"])
        if image_data is not None:
            category = "商業"
            maker = maker_name or ""
            image = image_data
            print(f"  -> VNDBヒット！区分: 商業 / ブランド: {maker}")
        else:
            # 第2段階：EXEアイコン抽出（同人判定）
            category = "同人"
            maker = ""
            image = extract_exe_icon_base64(info["exePath"])
            print("  -> VNDB未ヒット。区分: 同人 / アイコン抽出完了")

        game_entry = {
            "title": info["title"],
            "exePath": info["exePath"],
            "args": info["args"],
            "workDir": info["workDir"],
            "image": image,
            "maker": maker,
            "category": category,
        }

        with queue_lock:
            pending_queue.append(game_entry)

        # 処理が終わったら元の.lnkを削除してフォルダを空にする
        os.remove(lnk_path)
        print(f"[完了] キュー追加＆元ファイル削除済み: {info['title']}")

    except Exception as e:
        print(f"[処理エラー] {lnk_path}: {e}")


class ShortcutDropHandler(FileSystemEventHandler):
    def on_created(self, event):
        if not event.is_directory and event.src_path.lower().endswith(".lnk"):
            threading.Thread(
                target=process_lnk_file, args=(event.src_path,), daemon=True
            ).start()

    def on_moved(self, event):
        if not event.is_directory and event.dest_path.lower().endswith(".lnk"):
            threading.Thread(
                target=process_lnk_file, args=(event.dest_path,), daemon=True
            ).start()


class LauncherBridgeHandler(BaseHTTPRequestHandler):
    def _set_cors_headers(self):
        self.send_header("Access-Control-Allow-Origin", "*")
        self.send_header("Access-Control-Allow-Methods", "GET, POST, OPTIONS")
        self.send_header("Access-Control-Allow-Headers", "Content-Type")

    def _send_json(self, status_code: int, payload):
        body = json.dumps(payload, ensure_ascii=False).encode("utf-8")
        self.send_response(status_code)
        self._set_cors_headers()
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def do_OPTIONS(self):
        self.send_response(204)
        self._set_cors_headers()
        self.end_headers()

    def do_GET(self):
        if self.path == "/status":
            self._send_json(200, {"status": "ok", "dropDir": DROP_DIR})

        elif self.path == "/pending":
            with queue_lock:
                items = list(pending_queue)
                pending_queue.clear()
            self._send_json(200, items)

        elif self.path == "/games":
            self._send_json(200, [])

        else:
            self._send_json(404, {"error": "Not Found"})

    def do_POST(self):
        if self.path == "/launch":
            content_length = int(self.headers.get("Content-Length", 0))
            raw_body = self.rfile.read(content_length).decode("utf-8")
            try:
                data = json.loads(raw_body) if raw_body else {}
            except json.JSONDecodeError:
                self._send_json(400, {"error": "Invalid JSON"})
                return

            exe_path = data.get("exePath") or data.get("path") or ""
            args = data.get("args", "")
            work_dir = data.get("workDir") or (
                os.path.dirname(exe_path) if exe_path else None
            )

            if not exe_path or not os.path.exists(exe_path):
                self._send_json(
                    400, {"error": f"実行ファイルが見つかりません: {exe_path}"}
                )
                return

            try:
                cmd = f'"{exe_path}" {args}'.strip() if args else [exe_path]
                subprocess.Popen(
                    cmd,
                    cwd=work_dir if work_dir and os.path.isdir(work_dir) else None,
                    creationflags=subprocess.DETACHED_PROCESS
                    | subprocess.CREATE_NEW_PROCESS_GROUP,
                )
                print(f"[起動] {exe_path} (args: {args})")
                self._send_json(200, {"status": "launched", "exePath": exe_path})
            except Exception as e:
                print(f"[起動エラー] {e}")
                self._send_json(500, {"error": str(e)})
        else:
            self._send_json(404, {"error": "Not Found"})

    def log_message(self, format, *args):
        # /status と /games の定期ポーリングでコンソールが埋め尽くされるのを防ぐ
        msg = args[0] if args else ""
        if "/status" not in msg and "/games" not in msg:
            super().log_message(format, *args)


def main():
    os.makedirs(DROP_DIR, exist_ok=True)

    # 起動時にすでにフォルダ内に残っている.lnkがあれば先に処理
    for fname in os.listdir(DROP_DIR):
        if fname.lower().endswith(".lnk"):
            threading.Thread(
                target=process_lnk_file,
                args=(os.path.join(DROP_DIR, fname),),
                daemon=True,
            ).start()

    observer = Observer()
    observer.schedule(ShortcutDropHandler(), DROP_DIR, recursive=False)
    observer.start()

    server = ThreadingHTTPServer((HOST, PORT), LauncherBridgeHandler)
    print(f"=== ローカル仲介サーバー稼働中: http://{HOST}:{PORT} ===")
    print(f"=== ドロップ監視フォルダ: {DROP_DIR} ===")

    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("\nサーバーを停止します...")
    finally:
        observer.stop()
        observer.join()
        server.server_close()


if __name__ == "__main__":
    main()