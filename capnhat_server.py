import subprocess, threading
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path

# SỬA cho đúng địa chỉ web của bạn (không có dấu / ở cuối)
WEB = "http://localhost:8000"
BAT = Path(r"C:\web-camau\CAPNHAT.bat")
dang_chay = threading.Lock()

class Handler(BaseHTTPRequestHandler):
    def tra_loi(self, ma, noi_dung=""):
        data = noi_dung.encode("utf-8")
        self.send_response(ma)
        self.send_header("Access-Control-Allow-Origin", WEB)
        self.send_header("Access-Control-Allow-Headers", "X-Capnhat")
        self.send_header("Access-Control-Allow-Private-Network", "true")
        self.send_header("Content-Type", "text/plain; charset=utf-8")
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    def do_OPTIONS(self):
        self.tra_loi(200)

    def do_POST(self):
        # Chỉ nhận lệnh từ đúng trang web của mình
        if (self.path != "/capnhat" or self.headers.get("Origin") != WEB
                or self.headers.get("X-Capnhat") != "1"):
            return self.tra_loi(403, "Không được phép")
        if not BAT.is_file():
            return self.tra_loi(404, f"Không tìm thấy {BAT}")
        if not dang_chay.acquire(blocking=False):
            return self.tra_loi(409, "Đang cập nhật, vui lòng chờ")
        try:
            kq = subprocess.run(["cmd", "/c", str(BAT)], cwd=BAT.parent,
                                stdin=subprocess.DEVNULL, timeout=600)
            if kq.returncode == 0:
                self.tra_loi(200, "Cập nhật xong")
            else:
                self.tra_loi(500, f"CAPNHAT báo lỗi (mã {kq.returncode})")
        except subprocess.TimeoutExpired:
            self.tra_loi(500, "CAPNHAT chạy quá 10 phút")
        finally:
            dang_chay.release()

ThreadingHTTPServer(("127.0.0.1", 8765), Handler).serve_forever()
