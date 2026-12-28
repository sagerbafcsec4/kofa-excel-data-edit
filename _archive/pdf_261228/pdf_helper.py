#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
PDF係: 「Excelデータ加工」のページから受け取った .xlsx を、このPCの Excel で
「ブック全体」の PDF にして返す。待つのはこのPCの中(127.0.0.1)だけで、外へは何も送らない。

    python pdf_helper.py              その場で動かす(黒い画面に様子が出る)
    python pdf_helper.py --install    サインイン時の自動起動を登録し、すぐ起こす
    python pdf_helper.py --start      裏で起こす
    python pdf_helper.py --stop       止める
    python pdf_helper.py --uninstall  止めて、自動起動の登録も外す
    --allow-origin URL                試験用。受け付けるページを足す
"""
import json
import os
import shutil
import subprocess
import sys
import tempfile
import threading
import time
import urllib.request
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

VERSION = 2
PORT = 47821
HEADER = "X-Kofa-Pdf"
ORIGINS = {"https://kofa-excel-data-edit.pages.dev"}
HOSTS = {"127.0.0.1:%d" % PORT, "localhost:%d" % PORT}
MAX_BYTES = 60 * 1024 * 1024
TIME_LIMIT = 180          # 1冊にかけてよい秒数。超えたら自分が起こした Excel だけを終わらせる
LOG_DIR = os.path.join(os.environ.get("LOCALAPPDATA") or tempfile.gettempdir(), "kofa-pdf-helper")
LINK_NAME = "kofa-pdf-helper.lnk"

_busy = threading.Lock()  # Excel は1冊ずつ


def log(msg):
    line = time.strftime("%Y-%m-%d %H:%M:%S ") + msg
    if sys.stdout:
        try:
            print(line, flush=True)
        except Exception:
            pass
    try:
        os.makedirs(LOG_DIR, exist_ok=True)
        p = os.path.join(LOG_DIR, "log.txt")
        if os.path.exists(p) and os.path.getsize(p) > 512 * 1024:
            os.replace(p, p + ".old")
        with open(p, "a", encoding="utf-8") as f:
            f.write(line + "\n")
    except OSError:
        pass


def _kill(pid, flag):
    flag["timeout"] = True
    subprocess.run(["taskkill", "/F", "/PID", str(pid)], capture_output=True,
                   creationflags=subprocess.CREATE_NO_WINDOW)


def use_pdf_printer(app):
    """Excel は PDF を作るときも「いつも使うプリンター」を見る。つながらないと待ち画面で止まり、
    機種によっては用紙の寸法も狂うので、この Excel の中だけ Windows 標準のものに替える
    (PCの設定は変わらない)。冊子が無いと替えられないので、空の冊子を開いて返す。"""
    import winreg
    blank = app.Workbooks.Add()
    try:
        name = "Microsoft Print to PDF"
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER,
                            r"Software\Microsoft\Windows NT\CurrentVersion\Devices") as k:
            port = winreg.QueryValueEx(k, name)[0].split(",")[1]
        app.ActivePrinter = "%s on %s" % (name, port)
    except Exception as e:
        log("PDF用のプリンターに替えられず、いつものプリンターで続けます: %s" % e)
    return blank


def convert(xlsx):
    """xlsx のバイト列 → 「ブック全体」の PDF のバイト列"""
    import pythoncom
    import win32com.client
    import win32process

    work = tempfile.mkdtemp(prefix="kofa_pdf_")
    src, dst = os.path.join(work, "book.xlsx"), os.path.join(work, "book.pdf")
    flag = {"timeout": False}
    app = wb = blank = timer = None
    pythoncom.CoInitialize()
    try:
        with open(src, "wb") as f:
            f.write(xlsx)
        # DispatchEx = 専用の Excel を新しく起こす。持ち主が開いている Excel には触らない
        app = win32com.client.DispatchEx("Excel.Application")
        pid = win32process.GetWindowThreadProcessId(app.Hwnd)[1]
        timer = threading.Timer(TIME_LIMIT, _kill, (pid, flag))
        timer.daemon = True
        timer.start()
        app.Visible = False
        app.DisplayAlerts = False
        app.AutomationSecurity = 3       # マクロは動かさない
        blank = use_pdf_printer(app)
        wb = app.Workbooks.Open(src, 0, True)   # リンク更新なし・読み取り専用
        # ブックに対して呼ぶ = 発行対象「ブック全体」。
        # PDF / 標準の品質 / プロパティを含める / 印刷範囲は無視しない
        wb.ExportAsFixedFormat(0, dst, 0, True, False)
        with open(dst, "rb") as f:
            pdf = f.read()
        if not pdf.startswith(b"%PDF"):
            raise RuntimeError("できたファイルがPDFではありませんでした")
        return pdf
    except Exception as e:
        if flag["timeout"]:
            raise RuntimeError("%d秒たっても終わらないため中止しました" % TIME_LIMIT)
        info = getattr(e, "excepinfo", None)      # Excel からのエラーは説明文だけ取り出す
        if info and info[2]:
            raise RuntimeError(info[2]) from e
        raise
    finally:
        if timer:
            timer.cancel()
        for b in (wb, blank):
            try:
                if b is not None:
                    b.Close(False)
            except Exception:
                pass
        try:
            if app is not None:
                if app.Workbooks.Count:
                    # 変換中に持ち主がダブルクリックした冊子がこの Excel に入ってきた → 閉じずに渡す
                    app.DisplayAlerts = True
                    app.AutomationSecurity = 1
                    app.Visible = True
                    app.UserControl = True
                else:
                    app.Quit()
        except Exception:
            pass
        b = wb = blank = app = None
        pythoncom.CoUninitialize()
        shutil.rmtree(work, ignore_errors=True)


class Handler(BaseHTTPRequestHandler):
    server_version = "kofa-pdf-helper"
    sys_version = ""
    timeout = 60

    def log_message(self, *a):
        pass

    def _reply(self, code, body=b"", ctype="application/json; charset=utf-8"):
        if isinstance(body, dict):
            body = json.dumps(body, ensure_ascii=False).encode("utf-8")
        self.send_response(code)
        origin = self.headers.get("Origin")
        if origin in ORIGINS:
            self.send_header("Access-Control-Allow-Origin", origin)
            self.send_header("Vary", "Origin")
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        self.send_header("X-Content-Type-Options", "nosniff")
        self.end_headers()
        self.wfile.write(body)

    def _refuse(self, code, msg):
        self.close_connection = True
        self._reply(code, {"error": msg})

    def _from_page(self):
        return (self.headers.get("Host") in HOSTS and self.headers.get("Origin") in ORIGINS
                and self.headers.get(HEADER) == "1")

    def do_OPTIONS(self):
        origin = self.headers.get("Origin")
        if self.headers.get("Host") not in HOSTS or origin not in ORIGINS:
            return self._refuse(403, "このページからは使えません")
        self.send_response(204)
        self.send_header("Access-Control-Allow-Origin", origin)
        self.send_header("Vary", "Origin")
        self.send_header("Access-Control-Allow-Methods", "GET, POST")
        self.send_header("Access-Control-Allow-Headers", "Content-Type, " + HEADER)
        self.send_header("Access-Control-Allow-Private-Network", "true")
        self.send_header("Access-Control-Max-Age", "600")
        self.end_headers()

    def do_GET(self):
        if self.path != "/health":
            return self._refuse(404, "ありません")
        if not self._from_page():
            return self._refuse(403, "このページからは使えません")
        self._reply(200, {"ok": True, "version": VERSION})

    def do_POST(self):
        if self.path == "/quit":
            # 止める合図は手元の --stop からだけ(ブラウザの依頼には必ず Origin が付くので断れる)
            if (self.headers.get("Host") not in HOSTS or self.headers.get("Origin")
                    or self.headers.get(HEADER) != "quit"):
                return self._refuse(403, "使えません")
            self._reply(200, {"ok": True})
            threading.Thread(target=self._shutdown).start()
            return
        if self.path != "/convert":
            return self._refuse(404, "ありません")
        if not self._from_page():
            return self._refuse(403, "このページからは使えません")
        try:
            n = int(self.headers.get("Content-Length", ""))
        except ValueError:
            return self._refuse(411, "大きさが分かりません")
        if not 0 < n <= MAX_BYTES:
            return self._refuse(413, "ファイルが大きすぎるか空です")
        data = self.rfile.read(n)
        if len(data) != n or not data.startswith(b"PK"):
            return self._refuse(400, "xlsx ではありません")
        t = time.time()
        try:
            with _busy:
                pdf = convert(data)
        except Exception as e:
            log("失敗: %s" % e)
            return self._reply(500, {"error": "PDFにできませんでした: %s" % e})
        log("変換 %d KB -> %d KB / %.1f秒" % (n // 1024, len(pdf) // 1024, time.time() - t))
        self._reply(200, pdf, "application/pdf")

    def _shutdown(self):
        with _busy:               # 変換中なら終わるまで待つ
            self.server.shutdown()


class Server(ThreadingHTTPServer):
    daemon_threads = True
    allow_reuse_address = False   # 二重に起動したら後から来たほうが終わる


# ---- 起こす・止める・自動起動 ----
def pythonw():
    p = os.path.join(os.path.dirname(sys.executable), "pythonw.exe")
    return p if os.path.exists(p) else sys.executable


def startup_link():
    import win32com.client
    sh = win32com.client.Dispatch("WScript.Shell")
    return sh, os.path.join(sh.SpecialFolders("Startup"), LINK_NAME)


def is_running():
    req = urllib.request.Request("http://127.0.0.1:%d/health" % PORT,
                                 headers={HEADER: "1", "Origin": next(iter(ORIGINS))})
    try:
        return json.load(urllib.request.urlopen(req, timeout=2)).get("ok") is True
    except Exception:
        return False


def start():
    if is_running():
        print("PDF係はもう動いています")
        return 0
    subprocess.Popen([pythonw(), os.path.abspath(__file__)], close_fds=True,
                     creationflags=subprocess.DETACHED_PROCESS)
    for _ in range(20):
        time.sleep(0.5)
        if is_running():
            print("PDF係を起こしました")
            return 0
    print("PDF係を起こせませんでした。記録: " + os.path.join(LOG_DIR, "log.txt"))
    return 1


def stop():
    if not is_running():
        print("PDF係は動いていません")
        return 0
    req = urllib.request.Request("http://127.0.0.1:%d/quit" % PORT, data=b"", method="POST",
                                 headers={HEADER: "quit"})
    urllib.request.urlopen(req, timeout=5).read()
    for _ in range(TIME_LIMIT * 2):
        if not is_running():
            print("PDF係を止めました")
            return 0
        time.sleep(0.5)
    print("PDF係が止まりませんでした")
    return 1


def install():
    sh, path = startup_link()
    s = sh.CreateShortcut(path)
    s.TargetPath = pythonw()
    s.Arguments = '"%s"' % os.path.abspath(__file__)
    s.WorkingDirectory = os.path.dirname(os.path.abspath(__file__))
    s.Description = "Excelデータ加工 PDF係"
    s.Save()
    print("自動起動を登録しました: " + path)
    return start()


def uninstall():
    code = stop()
    _, path = startup_link()
    if os.path.exists(path):
        os.remove(path)
        print("自動起動の登録を外しました")
    return code


def serve():
    try:
        srv = Server(("127.0.0.1", PORT), Handler)
    except OSError as e:
        log("起動できません(すでに動いている可能性): %s" % e)
        return 1
    log("待機を始めました 127.0.0.1:%d" % PORT)
    try:
        srv.serve_forever()
    except KeyboardInterrupt:
        pass
    srv.server_close()
    log("終わりました")
    return 0


def main(args):
    while "--allow-origin" in args:
        i = args.index("--allow-origin")
        ORIGINS.add(args[i + 1])
        del args[i:i + 2]
    jobs = {"--install": install, "--uninstall": uninstall, "--start": start, "--stop": stop}
    if not args:
        return serve()
    if len(args) == 1 and args[0] in jobs:
        return jobs[args[0]]()
    print(__doc__)
    return 2


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
