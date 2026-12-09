"""Local HTTP helpers and desktop Word rendering."""
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
import json
from pathlib import Path
from secrets import token_urlsafe
import subprocess
import sys
import threading


ROOT=Path(__file__).resolve().parent
MAX_INPUT=40*1024*1024
TOKEN=token_urlsafe(24)
LOCK=threading.Lock()
DOCX_MIME="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
XLSX_MIME="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


def word_pdf(doc,pdf):
    cmd=[sys.executable,str(ROOT/"render_word.py"),str(doc.resolve()),str(pdf.resolve())]
    for _ in range(2):
        pdf.unlink(missing_ok=True)
        try:
            result=subprocess.run(cmd,capture_output=True,timeout=100,creationflags=subprocess.CREATE_NO_WINDOW)
        except subprocess.TimeoutExpired as e:
            raise ValueError("本机 Word 渲染超时，请关闭 Word 的阻塞提示后重试。") from e
        if not result.returncode and pdf.is_file() and pdf.stat().st_size>=100:
            return
        if b"No module named" in result.stderr:
            raise ValueError("本机 Word 精排 PDF 需要 Python 安装 pywin32。")
    raise ValueError("本机 Word 未生成 PDF。请确认 Word 可正常打开该模板后重试。")


class Handler(BaseHTTPRequestHandler):
    def log_message(self, format, *args):
        pass

    def send_bytes(self, data, mime, status=200, headers=None):
        self.send_response(status)
        self.send_header("Content-Type",mime)
        self.send_header("Content-Length",str(len(data)))
        self.send_header("Cache-Control","no-store")
        self.send_header("X-Content-Type-Options","nosniff")
        self.send_header("X-Frame-Options","SAMEORIGIN")
        for k,v in (headers or {}).items():
            self.send_header(k,v)
        self.end_headers()
        self.wfile.write(data)

    def send_json(self, data, status=200):
        self.send_bytes(json.dumps(data,ensure_ascii=False).encode(),"application/json; charset=utf-8",status)

    def send_file(self, path, mime, name=None, headers=None):
        extras=dict(headers or {})
        if name:
            extras["Content-Disposition"]=f'attachment; filename="{name}"'
        self.send_bytes(path.read_bytes(),mime,headers=extras)

    def request_allowed(self, mutate=False):
        if self.headers.get("Host","") not in {f"127.0.0.1:{self.server.server_port}", f"localhost:{self.server.server_port}"}:
            self.send_json({"error":"请在本机访问工具。"},403)
            return False
        if mutate and self.headers.get("X-AFS-Token")!=TOKEN:
            self.send_json({"error":"请重新打开本地工具。"},403)
            return False
        return True

    def read_data(self):
        length=int(self.headers.get("Content-Length","0"))
        if length<=0 or length>MAX_INPUT:
            raise ValueError("文件为空或超过 40 MB。")
        return self.rfile.read(length)
