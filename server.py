import os
import sys
import json
import time
import datetime
import threading
import urllib.request
import urllib.error
import ssl
import socket
import subprocess
import csv
import io
import webbrowser
from http.server import ThreadingHTTPServer, SimpleHTTPRequestHandler
from urllib.parse import parse_qs, urlparse

# Force UTF-8 stdout/stderr on Windows
if sys.platform == "win32":
    try:
        sys.stdout.reconfigure(encoding="utf-8")
        sys.stderr.reconfigure(encoding="utf-8")
    except Exception:
        pass

PORT = 8007  # ถ้าพอร์ตนี้ถูกใช้อยู่ จะลอง 8008, 8009, ... ให้อัตโนมัติ
PORT_TRY_COUNT = 20
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
ASSETS_DIR = os.path.join(BASE_DIR, "assets")
DATA_JSON_PATH = os.path.join(ASSETS_DIR, "data.json")

# Google Sheets Configuration
GOOGLE_SHEET_ID = "18bZNi3IlQNiUHtVhUvsZV65zA2EpqJRyl1ARgDRKsN0"
GOOGLE_SHEET_NAME = "DWR_007"
# NOTE: ใช้ export?format=xlsx แทน gviz CSV เพราะ gviz จะตัดค่าข้อความทิ้ง (กลายเป็นว่าง)
# เมื่อคอลัมน์มีข้อมูลปนกัน (เช่น คอลัมน์ Q: 2571 ปนกับ "2567 (งบกลาง 1)")
GOOGLE_SHEET_XLSX_URL = f"https://docs.google.com/spreadsheets/d/{GOOGLE_SHEET_ID}/export?format=xlsx"
# ลิงก์ "เผยแพร่ไปยังเว็บ" (CSV) ของแท็บ DWR_007 ใช้สำรองเมื่อดึงแบบ export xlsx ไม่ได้
# (กรณีชีตเผยแพร่แล้วแต่ไม่ได้แชร์แบบ "ทุกคนที่มีลิงก์ดูได้" export จะถูกปฏิเสธ แต่ลิงก์นี้ยังใช้ได้)
GOOGLE_PUB_CSV_URL = "https://docs.google.com/spreadsheets/d/e/2PACX-1vS8RjWrZUwbIHD8_9ZhwmXAdlO0-SnCBsIZLBOBu-EQ2q7GyzY3r9hGa4RPONbOGT3ql-n5AybkDJ8J/pub?output=csv"
START_ROW = 6  # ข้อมูลเริ่มที่แถวที่ 6
LOCAL_EXCEL_NAMES = ["DWR007.xlsx", "แบบฟอร์ม_DWR007_260820.xlsm"]
SOURCE_GOOGLE = "Google Sheets (Live Sync)"
SOURCE_EXCEL = "Excel สำรอง (ฉุกเฉิน)"
ENABLE_GOOGLE_SHEETS = True

# Column Map: Excel Column (1-indexed) -> Field Key
COL_MAP = {
    2: "B",   # รหัส (แสดงบรรทัดแรกในป๊อปอัปแผนที่)
    4: "D",   # หน่วยงาน
    5: "E",   # ชื่อโครงการ
    6: "F",   # หมู่บ้าน
    7: "G",   # หมู่ที่
    8: "H",   # ตำบล
    9: "I",   # อำเภอ
    10: "J",  # จังหวัด
    11: "K",  # ภาค
    12: "L",  # ลุ่มน้ำหลัก
    13: "M",  # ลุ่มน้ำสาขา
    14: "lat",# ละติจูด
    15: "lon",# ลองจิจูด
    16: "P",  # งบประมาณ
    17: "Q",  # ประเภทงบประมาณ
    18: "R",  # แผน/ผล
    19: "S",  # สนับสนุน
    23: "W",  # กลยุทธ์ฯ สทนช.
    24: "X",  # แผนแม่บทน้ำฯ สทนช.
    25: "Y",  # ภารกิจกรมทรัพยากรน้ำ
    26: "Z",  # แผนงานกรมทรัพยากรน้ำ
    27: "AA", # อื่นๆ
    28: "AB", # กิจกรรม-ลักษณะงาน
    29: "AC", # ประเภทโครงการ
    30: "AD", # ประเภทแผนงาน(กิจกรรม)
    31: "AE", # ประเภทแผนงาน(ลักษณะงาน)
    33: "AG", # ปริมาณน้ำเพิ่มขึ้น
    34: "AH", # ครัวเรือนได้รับประโยชน์
    35: "AI", # พื้นที่การเกษตรได้รับประโยชน์
    36: "AJ", # ปริมาณน้ำที่กระจายได้
    37: "AK", # ระยะทาง
    38: "AL", # ประโยชน์ที่ได้รับ - จำนวน (ตัวเลข)
    39: "AM", # ประโยชน์ที่ได้รับ - หน่วย/ข้อความ (เช่น แผน, เรื่อง, สถานี)
    46: "AT"  # ผลผลิต/โครงการ/กิจกรรม
}

NUMERIC_FIELDS = {"P", "AG", "AH", "AI", "AJ", "AK", "AL", "lat", "lon"}

cached_data = []
last_mtime = 0
last_filename = ""
data_source = ""
last_fetch_time = 0
CACHE_TTL_SECONDS = 30  # Re-fetch Google Sheets at most every 30 seconds

def clean_num(val):
    if val is None or val == "":
        return 0
    if isinstance(val, (int, float)):
        return float(val)
    s = str(val).replace(",", "").strip()
    try:
        return float(s)
    except ValueError:
        return 0

def to_text(val):
    """แปลงค่าเซลล์เป็นข้อความ (2571.0 -> '2571', ข้อความคงเดิม)"""
    if val is None:
        return ""
    if isinstance(val, float) and val.is_integer():
        val = int(val)
    s = str(val).replace("\n", " ").strip()
    while "  " in s:
        s = s.replace("  ", " ")
    return s

def row_to_item(row):
    item = {}
    for col_1idx, key in COL_MAP.items():
        val_idx = col_1idx - 1
        val = row[val_idx] if val_idx < len(row) else None
        item[key] = clean_num(val) if key in NUMERIC_FIELDS else to_text(val)
    return item

def parse_workbook(source):
    """อ่านไฟล์ xlsx (path หรือ BytesIO) -> list ของโครงการ"""
    global last_parsed_sheet
    import openpyxl
    wb = openpyxl.load_workbook(source, data_only=True, read_only=True)
    rows_data = []
    try:
        sheet_name = GOOGLE_SHEET_NAME if GOOGLE_SHEET_NAME in wb.sheetnames else wb.sheetnames[0]
        last_parsed_sheet = sheet_name
        ws = wb[sheet_name]
        for idx, row in enumerate(ws.iter_rows(values_only=True), 1):
            if idx < START_ROW or not row or len(row) < 5:
                continue
            if not to_text(row[4]):  # ไม่มีชื่อโครงการ -> ข้าม
                continue
            rows_data.append(row_to_item(row))
    finally:
        wb.close()
    return rows_data

last_parsed_sheet = ""
google_error = ""          # เหตุผลล่าสุดที่ดึง Google ไม่ได้ ("" = ปกติ) ส่งให้หน้าเว็บแสดง
_openpyxl_checked = None

def explain_error(e):
    """แปลง exception เป็นข้อความที่คนอ่านแล้วรู้ว่าต้องแก้อะไร"""
    if isinstance(e, urllib.error.HTTPError):
        if e.code in (401, 403):
            return f"HTTP {e.code} ชีตไม่ได้แชร์เป็น 'ทุกคนที่มีลิงก์ดูได้' (หรือยังไม่ได้เผยแพร่ไปยังเว็บ)"
        if e.code == 404:
            return "HTTP 404 ไม่พบชีต (ตรวจ Sheet ID หรือลิงก์เผยแพร่)"
        return f"HTTP {e.code}"
    if isinstance(e, urllib.error.URLError):
        if isinstance(e.reason, ssl.SSLCertVerificationError):
            return "ตรวจใบรับรอง SSL ไม่ผ่าน (แก้โดยรัน: pip install certifi)"
        return f"เชื่อมต่ออินเทอร์เน็ตไม่ได้ ({e.reason})"
    if isinstance(e, (socket.timeout, TimeoutError)):
        return "หมดเวลา (Google ตอบช้า)"
    return str(e) or e.__class__.__name__

def open_url(url, timeout=45):
    req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
    try:
        return urllib.request.urlopen(req, timeout=timeout)
    except urllib.error.URLError as e:
        # Python บางเครื่อง (โดยเฉพาะ Windows) ไม่มี CA -> ลองใช้ certifi ถ้ามี (ไม่ปิดการตรวจใบรับรอง)
        if isinstance(e.reason, ssl.SSLCertVerificationError):
            try:
                import certifi
            except ImportError:
                raise
            ctx = ssl.create_default_context(cafile=certifi.where())
            return urllib.request.urlopen(req, timeout=timeout, context=ctx)
        raise

def ensure_openpyxl():
    """ตรวจ/ติดตั้ง openpyxl อัตโนมัติ (พยายามครั้งเดียวต่อการรัน)"""
    global _openpyxl_checked
    if _openpyxl_checked is not None:
        return _openpyxl_checked
    try:
        import openpyxl  # noqa: F401
        _openpyxl_checked = True
        return True
    except ImportError:
        pass
    print("[INFO] ไม่พบ openpyxl กำลังติดตั้งอัตโนมัติ (pip install openpyxl) ...")
    try:
        subprocess.run([sys.executable, "-m", "pip", "install", "openpyxl"], check=True, timeout=180)
        import importlib
        importlib.invalidate_caches()
        import openpyxl  # noqa: F401
        _openpyxl_checked = True
    except Exception as e:
        print(f"[WARNING] ติดตั้ง openpyxl ไม่สำเร็จ: {e}")
        _openpyxl_checked = False
    return _openpyxl_checked

def parse_csv_text(text):
    rows_data = []
    for idx, row in enumerate(csv.reader(io.StringIO(text)), 1):
        if idx < START_ROW or not row or len(row) < 5:
            continue
        if not to_text(row[4]):
            continue
        rows_data.append(row_to_item(row))
    return rows_data

def fetch_google_sheet():
    """ดึงจาก Google 2 ทาง: (1) export xlsx  (2) ลิงก์เผยแพร่ CSV  คืน None ถ้าไม่ได้ทั้งคู่ และเก็บเหตุผลไว้ใน google_error"""
    global google_error
    google_error = ""
    reasons = []
    start_time = time.time()
    print(f"[INFO] Fetching live data from Google Sheets ({GOOGLE_SHEET_NAME}) ...")

    # ทางที่ 1: export xlsx (ค่าข้อความปนตัวเลขครบ)
    if ensure_openpyxl():
        try:
            with open_url(GOOGLE_SHEET_XLSX_URL, timeout=60) as res:
                raw_bytes = res.read()
            if not raw_bytes.startswith(b"PK"):
                raise ValueError("Google ไม่ได้ส่งไฟล์ xlsx (ชีตอาจไม่ได้แชร์เป็น 'ทุกคนที่มีลิงก์ดูได้')")
            rows_data = parse_workbook(io.BytesIO(raw_bytes))
            if rows_data:
                print(f"[INFO] Parsed {len(rows_data)} rows from Google xlsx in {time.time()-start_time:.2f}s")
                return rows_data
            reasons.append(f"xlsx: อ่านแท็บ '{last_parsed_sheet}' ได้ 0 แถว (ตรวจชื่อแท็บ {GOOGLE_SHEET_NAME} / แถวเริ่มต้น {START_ROW})")
        except Exception as e:
            reasons.append("xlsx: " + explain_error(e))
            print(f"[WARNING] Google xlsx failed: {reasons[-1]}")
    else:
        reasons.append("xlsx: ไม่มี openpyxl (ติดตั้งอัตโนมัติไม่สำเร็จ: pip install openpyxl)")

    # ทางที่ 2: ลิงก์เผยแพร่ CSV (ไม่ต้องใช้ openpyxl)
    if GOOGLE_PUB_CSV_URL:
        try:
            with open_url(GOOGLE_PUB_CSV_URL, timeout=45) as res:
                text = res.read().decode("utf-8-sig", errors="replace")
            if text.lstrip()[:15].lower().startswith(("<!doctype", "<html")):
                raise ValueError("Google ตอบกลับเป็นหน้าเว็บ (ลิงก์เผยแพร่ไม่ถูกต้อง)")
            rows_data = parse_csv_text(text)
            if rows_data:
                print(f"[INFO] Parsed {len(rows_data)} rows from Google published CSV in {time.time()-start_time:.2f}s")
                return rows_data
            reasons.append("csv: อ่านได้ 0 แถว (ลิงก์เผยแพร่อาจชี้ผิดแท็บ ต้องเป็นแท็บ " + GOOGLE_SHEET_NAME + ")")
        except Exception as e:
            reasons.append("csv: " + explain_error(e))
            print(f"[WARNING] Google published CSV failed: {reasons[-1]}")

    google_error = " | ".join(reasons)
    print(f"[WARNING] Failed to fetch Google Sheet: {google_error}")
    return None

def find_excel_file():
    """หาไฟล์ Excel สำรอง: ข้างๆ server.py ก่อน แล้วค่อยดูในโฟลเดอร์ assets/"""
    for folder in (BASE_DIR, ASSETS_DIR):
        if not os.path.isdir(folder):
            continue
        for filename in LOCAL_EXCEL_NAMES:
            filepath = os.path.join(folder, filename)
            if os.path.exists(filepath):
                return filepath
    for folder in (BASE_DIR, ASSETS_DIR):
        if not os.path.isdir(folder):
            continue
        for filename in sorted(os.listdir(folder)):
            if filename.lower().endswith((".xlsx", ".xlsm")) and not filename.startswith("~$"):
                return os.path.join(folder, filename)
    return None

def parse_excel():
    global cached_data, last_mtime, last_filename, data_source
    excel_path = find_excel_file()
    if not excel_path:
        print("[WARNING] ไม่พบไฟล์ Excel สำรอง (วาง DWR007.xlsx ไว้ข้าง server.py)")
        return []

    mtime = os.path.getmtime(excel_path)
    filename = os.path.basename(excel_path)
    print(f"[INFO] Reading local Excel file: {filename} ...")
    start_time = time.time()
    try:
        rows_data = parse_workbook(excel_path)
    except Exception as e:
        print(f"[ERROR] Failed reading Excel (ต้องติดตั้ง openpyxl: pip install openpyxl): {e}")
        return []

    print(f"[INFO] Parsed {len(rows_data)} rows from Excel in {time.time()-start_time:.2f}s")
    last_mtime = mtime
    last_filename = filename
    data_source = SOURCE_EXCEL
    save_data_json(rows_data, filename, data_source, mtime)
    return rows_data

def save_data_json(rows_data, source_name, source_type, mtime=None):
    try:
        os.makedirs(ASSETS_DIR, exist_ok=True)
        mtime_str = datetime.datetime.fromtimestamp(mtime).strftime("%Y-%m-%d %H:%M:%S") if mtime else datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        payload = {
            "status": "success",
            "source": source_type,
            "file": source_name,
            "updated_at": mtime_str,
            "total": len(rows_data),
            "data": rows_data
        }
        with open(DATA_JSON_PATH, "w", encoding="utf-8") as f:
            json.dump(payload, f, ensure_ascii=False, indent=2)
    except Exception as e:
        print(f"[WARNING] Could not save data.json: {e}")

last_error = ""
current_mode = "auto"   # auto = Google -> Excel สำรอง | google = Google อย่างเดียว | excel = Excel สำรองอย่างเดียว

def _get_data(force_refresh=False, mode="auto"):
    global cached_data, last_mtime, last_filename, data_source, last_fetch_time, last_error, current_mode
    if mode not in ("auto", "google", "excel"):
        mode = "auto"
    now = time.time()

    # เปลี่ยนแหล่งข้อมูล -> ต้องดึงใหม่เสมอ (ไม่ใช้ cache ของแหล่งเดิม)
    if mode != current_mode:
        force_refresh = True

    if not force_refresh and cached_data and (now - last_fetch_time < CACHE_TTL_SECONDS):
        return cached_data

    last_error = ""

    # Google Sheets (auto / google)
    if mode in ("auto", "google") and ENABLE_GOOGLE_SHEETS:
        gs_data = fetch_google_sheet()
        if gs_data is not None and len(gs_data) > 0:
            cached_data = gs_data
            data_source = SOURCE_GOOGLE
            last_filename = f"Google Sheet ({GOOGLE_SHEET_NAME})"
            last_mtime = now
            last_fetch_time = now
            current_mode = mode
            save_data_json(gs_data, last_filename, data_source)
            return cached_data
    if mode == "google":
        last_error = "ดึงข้อมูลจาก Google Sheets ไม่สำเร็จ: " + (google_error or "ปิดการใช้งาน Google Sheets ไว้ (ENABLE_GOOGLE_SHEETS)")
        return []

    # Excel สำรอง (auto / excel)
    excel_data = parse_excel()
    if excel_data:
        cached_data = excel_data
        last_fetch_time = now
        current_mode = mode
        return cached_data
    if mode == "excel":
        last_error = "ไม่พบหรืออ่านไฟล์ Excel สำรองไม่ได้ (วางไฟล์ DWR007.xlsx ไว้ข้าง server.py หรือในโฟลเดอร์ assets/)"
        return []

    return cached_data

data_lock = threading.Lock()   # กันหลายคำขอดึง Google พร้อมกัน

def get_data(force_refresh=False, mode="auto"):
    with data_lock:
        return _get_data(force_refresh, mode)

class SafeHTTPServer(ThreadingHTTPServer):
    # บน Windows ถ้าเปิด SO_REUSEADDR จะ bind พอร์ตซ้ำกับโปรแกรมอื่นได้โดยไม่ error (ทำให้ชนกัน)
    allow_reuse_address = (sys.platform != "win32")

def create_server():
    global PORT
    base = PORT
    for p in range(base, base + PORT_TRY_COUNT):
        try:
            srv = SafeHTTPServer(("0.0.0.0", p), DashboardRequestHandler)
        except OSError:
            print(f"[WARNING] Port {p} is in use, trying next port...")
            continue
        PORT = p
        return srv
    raise OSError(f"No free port found in range {base}-{base + PORT_TRY_COUNT - 1}")

class DashboardRequestHandler(SimpleHTTPRequestHandler):
    def __init__(self, *args, **kwargs):
        super().__init__(*args, directory=BASE_DIR, **kwargs)

    def end_headers(self):
        self.send_header("Access-Control-Allow-Origin", "*")
        self.send_header("Access-Control-Allow-Methods", "GET, OPTIONS")
        self.send_header("Access-Control-Allow-Headers", "Content-Type")
        self.send_header("Cache-Control", "no-cache, no-store, must-revalidate")
        super().end_headers()

    def do_OPTIONS(self):
        self.send_response(200)
        self.end_headers()

    def do_GET(self):
        parsed = urlparse(self.path)
        if parsed.path == "/api/data":
            query = parse_qs(parsed.query)
            force = "force" in query or "refresh" in query
            source = query.get("source", ["auto"])[0]
            data = get_data(force_refresh=force, mode=source)
            if last_error and source in ("google", "excel"):
                err_body = json.dumps({"status": "error", "source": source, "message": last_error}, ensure_ascii=False).encode("utf-8")
                self.send_response(200)
                self.send_header("Content-Type", "application/json; charset=utf-8")
                self.send_header("Content-Length", str(len(err_body)))
                self.end_headers()
                self.wfile.write(err_body)
                return
            mtime_str = datetime.datetime.fromtimestamp(last_mtime).strftime("%Y-%m-%d %H:%M:%S") if last_mtime else ""
            payload = {
                "status": "success",
                "source": data_source,
                "file": last_filename,
                "updated_at": mtime_str,
                "total": len(data),
                "google_error": google_error,
                "data": data
            }
            body = json.dumps(payload, ensure_ascii=False).encode("utf-8")
            self.send_response(200)
            self.send_header("Content-Type", "application/json; charset=utf-8")
            self.send_header("Content-Length", str(len(body)))
            self.end_headers()
            self.wfile.write(body)
            return

        if parsed.path == "/api/status":
            mtime_str = datetime.datetime.fromtimestamp(last_mtime).strftime("%Y-%m-%d %H:%M:%S") if last_mtime else ""
            payload = {
                "status": "ok",
                "source": data_source,
                "file": last_filename,
                "last_modified": mtime_str,
                "total": len(cached_data),
                "google_error": google_error
            }
            body = json.dumps(payload, ensure_ascii=False).encode("utf-8")
            self.send_response(200)
            self.send_header("Content-Type", "application/json; charset=utf-8")
            self.send_header("Content-Length", str(len(body)))
            self.end_headers()
            self.wfile.write(body)
            return

        super().do_GET()

def open_browser():
    time.sleep(1.2)
    print(f"[INFO] Opening browser at http://localhost:{PORT}")
    webbrowser.open(f"http://localhost:{PORT}")

def main():
    if "--test" in sys.argv:
        print("[TEST] Running Data parser test...")
        data = get_data(force_refresh=True)
        print(f"[TEST] Source: {data_source}")
        if google_error:
            print(f"[TEST] Google error: {google_error}")
        print(f"[TEST] Total rows parsed: {len(data)}")
        if data:
            print("[TEST] Row 1 Sample:", json.dumps(data[0], ensure_ascii=False, indent=2))
        return

    print("=" * 60)
    print(" DWR007 Project Dashboard Server")
    print(" Google Sheets Sync & Local Excel Fallback")
    print("=" * 60)
    
    # Pre-parse data on startup
    get_data(force_refresh=True)

    server = create_server()
    print(f"[SUCCESS] Server running at http://localhost:{PORT}")
    print("[INFO] Press Ctrl+C to stop server")

    # Auto open browser in thread
    threading.Thread(target=open_browser, daemon=True).start()

    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("\n[INFO] Server stopped.")

if __name__ == "__main__":
    main()
