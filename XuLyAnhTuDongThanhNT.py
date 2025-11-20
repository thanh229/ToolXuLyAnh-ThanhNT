import webbrowser
import sys
import shutil
import traceback

def show_startup_error(e):
    print("===== STARTUP ERROR =====")
    print(str(e))
    traceback.print_exc()
    input("Nhấn Enter để xem lỗi...")

def show_startup_error(e):
    print("===== STARTUP ERROR =====")
    print(str(e))
    traceback.print_exc()
    input("Nhấn Enter để xem lỗi...")

import hashlib, json, base64, uuid, os
from datetime import datetime

# ============================================
#    CẤU HÌNH KEY BẢO VỆ CHƯƠNG TRÌNH
# ============================================
SECRET_KEY = "THANHNT-VXFGXFHB-NBBVGX-BGGSSX"
LICENSE_FILE = "license.dat"


# ----------------------
#   Lấy Machine ID
# ----------------------
def get_machine_id():
    mac = uuid.getnode()
    return hashlib.sha256(str(mac).encode()).hexdigest()[:16]  # 16 ký tự đầu


# ----------------------
#   Giải mã & kiểm tra key
# ----------------------
def verify_license():
    if not os.path.exists(LICENSE_FILE):
        return False, "Chưa kích hoạt"

    try:
        raw = open(LICENSE_FILE, "r", encoding="utf-8").read().strip()
        payload = json.loads(base64.b64decode(raw))

        data = payload["data"]
        sign = payload["sign"]

        machine = data["machine"]
        expire = data["expire"]

        # ----- Bước 1: Check Machine ID -----
        current_mid = get_machine_id()
        if current_mid != machine:
            return False, "Sai máy – không có quyền dùng"

        # ----- Bước 2: Check chữ ký SHA256 -----
        raw_json = json.dumps(data, sort_keys=True)
        sign_full = hashlib.sha256((raw_json + SECRET_KEY).encode()).hexdigest()

        expected = machine[:16] + sign_full[16:]
        if sign != expected:
            return False, "Key bị sai – đã bị can thiệp"

        # ----- Bước 3: Check expiration -----
        if expire != "none":
            exp = datetime.strptime(expire, "%d-%m-%Y")
            if datetime.today() > exp:
                return False, "Key đã hết hạn"

        return True, "Hợp lệ"

    except Exception as e:
        return False, f"Lỗi xác minh: {e}"


# ----------------------
#   Lưu key vào file
# ----------------------
def save_license(key):
    try:
        open(LICENSE_FILE, "w", encoding="utf-8").write(key)
        return True
    except:
        return False


# ======================================================
#                 IMPORT MODULE CHÍNH
# ======================================================
import time
import threading
import queue
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from pathlib import Path
from tkinter.scrolledtext import ScrolledText

# File watcher
from watchdog.observers import Observer
from watchdog.events import FileSystemEventHandler, FileCreatedEvent

# RAW File support
try:
    import rawpy
    import numpy as np
    HAS_RAWPY = True
except ImportError:
    HAS_RAWPY = False

IMAGE_EXTENSIONS = {".png", ".jpeg", ".jpg", ".bmp", ".gif", ".tif", ".tiff", ".webp"}
RAW_EXTENSIONS = {
    ".cr2", ".cr3", ".nef", ".arw", ".raf", ".dng",
    ".rw2", ".orf", ".srw", ".pef"
}

# Photoshop COM
import pythoncom
import win32com.client


# ======================================================
#      FIX GOOGLE API LỖI packages_distributions
# ======================================================
try:
    import importlib.metadata as _ilm
except ImportError:
    import importlib_metadata as _ilm

# Google API cũ yêu cầu thuộc tính này → tự thêm
if not hasattr(_ilm, "packages_distributions"):
    try:
        import importlib_metadata
        _ilm.packages_distributions = importlib_metadata.packages_distributions
    except Exception:
        pass
# ======================================================


# ======================================================
#             GOOGLE DRIVE API (SAFE IMPORT)
# ======================================================
import warnings
warnings.filterwarnings("ignore", category=FutureWarning)

import mimetypes
from google.oauth2.credentials import Credentials
from googleapiclient.discovery import build
from googleapiclient.http import MediaFileUpload
from google_auth_oauthlib.flow import InstalledAppFlow
from google.auth.transport.requests import Request


# -------------- QR CODE --------------
import qrcode
from PIL import Image, ImageTk

SCOPES = ['https://www.googleapis.com/auth/drive.file']
_drive_service_cache = None


def get_drive_service(credentials_path="credentials.json"):
    """
    Lấy đối tượng service để gọi Google Drive API.
    Lần đầu sẽ yêu cầu đăng nhập Google và tạo token.json.
    Dùng cache để không tạo lại nhiều lần.
    """
    global _drive_service_cache
    if _drive_service_cache is not None:
        return _drive_service_cache

    creds = None
    if os.path.exists('token_psautodrive_token.json'):
        creds = Credentials.from_authorized_user_file('token_psautodrive_token.json', SCOPES)

    if not creds or not creds.valid:
        if creds and creds.expired and creds.refresh_token:
            creds.refresh(Request())
        else:
            if not os.path.exists(credentials_path):
                raise FileNotFoundError(
                    f"Không tìm thấy file {credentials_path}."
                )
            flow = InstalledAppFlow.from_client_secrets_file(
                credentials_path, SCOPES
            )
            creds = flow.run_local_server(port=0)
        with open('token_psautodrive_token.json', 'w') as token:
            token.write(creds.to_json())

    service = build('drive', 'v3', credentials=creds)
    _drive_service_cache = service
    return service


def upload_file_to_drive(local_path, drive_folder_id, log_func=print, credentials_path="credentials.json"):
    """
    Upload 1 file lên Google Drive vào thư mục drive_folder_id.
    (Không liên quan gì tới chức năng tạo mã QR thủ công)
    """
    service = get_drive_service(credentials_path)

    file_name = os.path.basename(local_path)
    mime_type, _ = mimetypes.guess_type(local_path)

    file_metadata = {
        'name': file_name,
        'parents': [drive_folder_id]
    }
    media = MediaFileUpload(local_path, mimetype=mime_type, resumable=True)

    log_func(f"Đang upload lên Drive: {file_name} ...")
    file = service.files().create(
        body=file_metadata,
        media_body=media,
        fields='id, name, parents'
    ).execute()

    log_func(f"✅ Đã upload: {file.get('name')} (id={file.get('id')})")


# -------------- CẤU HÌNH PHOTOSHOP --------------
WATCH_EXTS = {".jpg", ".jpeg", ".png", ".tif", ".tiff", ".psd"}

OUTPUT_FORMAT = "jpeg"  # hoặc "keep"
JPEG_QUALITY = 12

STABILIZE_TRIES = 10
STABILIZE_INTERVAL = 0.5  # giây


def human_time():
    return time.strftime("%Y-%m-%d %H:%M:%S")


def wait_file_stable(path):
    """Đợi cho đến khi file ngừng thay đổi kích thước (tránh mở khi đang copy)."""
    last_size = -1
    for _ in range(STABILIZE_TRIES):
        try:
            size = os.path.getsize(path)
        except OSError:
            time.sleep(STABILIZE_INTERVAL)
            continue
        if size == last_size and size > 0:
            return True
        last_size = size
        time.sleep(STABILIZE_INTERVAL)
    return False


class ImageConverterApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Chuyển Đổi Ảnh Sang JPG")
        self.root.geometry("700x450")

        # Biến lưu đường dẫn thư mục
        self.folder_path_var = tk.StringVar()

        # Biến checkbox quét đệ quy (cả thư mục con)
        self.recursive_var = tk.BooleanVar(value=False)

        self.create_widgets()

    def get_license_status(self):
        ok, msg = verify_license()
        if not ok:
            return "Không có bản quyền"

        raw = open(LICENSE_FILE, "r", encoding="utf-8").read().strip()
        payload = json.loads(base64.b64decode(raw))
        expire = payload["data"]["expire"]

        if expire == "none":
            return "Bản quyền vĩnh viễn"

        try:
            exp = datetime.strptime(expire, "%d-%m-%Y").date()
            today = datetime.today().date()
            days = (exp - today).days

            if days < 0:
                return "Đã hết hạn"
            return f"Hạn sử dụng đến: {expire}  (Còn {days} ngày)"
        except:
            return f"Hạn sử dụng: {expire}"


    def create_widgets(self):
        PADX = 10
        PADY = 8

        # ========== KHUNG CHỌN THƯ MỤC ==========
        frm_folder = ttk.LabelFrame(self.root, text="Chọn thư mục")
        frm_folder.pack(fill="x", padx=PADX, pady=PADY)

        ttk.Label(frm_folder, text="Thư mục chứa ảnh:").grid(row=0, column=0, sticky="w", padx=4, pady=4)
        entry_folder = ttk.Entry(frm_folder, textvariable=self.folder_path_var)
        entry_folder.grid(row=0, column=1, sticky="we", padx=4, pady=4)
        ttk.Button(frm_folder, text="Chọn…", command=self.browse_folder).grid(row=0, column=2, padx=4, pady=4)

        frm_folder.columnconfigure(1, weight=1)

        # ========== TÙY CHỌN ==========
        frm_options = ttk.LabelFrame(self.root, text="Tùy chọn xử lý")
        frm_options.pack(fill="x", padx=PADX, pady=PADY)

        ttk.Checkbutton(
            frm_options,
            text="Quét cả thư mục con",
            variable=self.recursive_var
        ).pack(anchor="w", padx=4, pady=4)

        note_text = "* Ảnh sau khi chuyển sẽ được lưu vào thư mục 'AnhJPG' bên trong thư mục nguồn."
        if not HAS_RAWPY:
            note_text += "\n* Chưa cài rawpy → không xử lý được file RAW."

        ttk.Label(frm_options, text=note_text, foreground="gray").pack(anchor="w", padx=4, pady=4)

        # ========== NÚT BẮT ĐẦU ==========
        frm_run = ttk.Frame(self.root)
        frm_run.pack(fill="x", padx=PADX, pady=(0, PADY))

        self.btn_convert = ttk.Button(frm_run, text="Bắt đầu chuyển đổi", command=self.start_convert)
        self.btn_convert.pack(side="left")

        self.status_var = tk.StringVar(value="Sẵn sàng.")
        ttk.Label(frm_run, textvariable=self.status_var, foreground="blue").pack(side="left", padx=10)

        # ========== LOG ==========
        frm_log = ttk.LabelFrame(self.root, text="Nhật ký")
        frm_log.pack(fill="both", expand=True, padx=PADX, pady=PADY)

        self.text_log = ScrolledText(frm_log, height=15)
        self.text_log.pack(fill="both", expand=True, padx=6, pady=6)

    
    def browse_folder(self):
        folder_selected = filedialog.askdirectory()
        if folder_selected:
            self.folder_path_var.set(folder_selected)

    def log(self, message):
        self.text_log.insert("end", message + "\n")
        self.text_log.see("end")
        self.text_log.update_idletasks()

    def start_convert(self):
        folder_path = self.folder_path_var.get().strip()
        if not folder_path:
            messagebox.showwarning("Thiếu thông tin", "Vui lòng chọn thư mục chứa ảnh.")
            return

        folder = Path(folder_path)
        if not folder.exists() or not folder.is_dir():
            messagebox.showerror("Lỗi", "Thư mục không tồn tại hoặc không hợp lệ.")
            return

        self.btn_convert.config(state="disabled")
        self.status_var.set("Đang xử lý...")
        self.text_log.delete("1.0", "end")

        try:
            self.convert_folder_to_jpg(folder)
        except Exception as e:
            messagebox.showerror("Lỗi", f"Có lỗi xảy ra:\n{e}")
        finally:
            self.btn_convert.config(state="normal")
            self.status_var.set("Hoàn thành.")

    def convert_folder_to_jpg(self, folder: Path):
        output_dir = folder / "AnhJPG"
        output_dir.mkdir(exist_ok=True)

        total = 0
        success = 0
        skipped = 0

        # Chọn cách quét
        if self.recursive_var.get():
            iterator = folder.rglob("*")
        else:
            iterator = folder.iterdir()

        self.log(f"Thư mục nguồn: {folder}")
        self.log(f"Thư mục output: {output_dir}")
        self.log(f"Quét đệ quy thư mục con: {'Có' if self.recursive_var.get() else 'Không'}")
        self.log(f"Hỗ trợ RAW: {'Có' if HAS_RAWPY else 'Không (chưa cài rawpy)'}")
        self.log("Bắt đầu...\n")

        for item in iterator:
            # Bỏ qua thư mục
            if item.is_dir():
                # bỏ qua chính thư mục output
                if item == output_dir:
                    continue
                # rglob trả cả thư mục nhưng ta chỉ xử lý file
                continue

            if not item.is_file():
                continue

            ext = item.suffix.lower()

            is_normal_image = ext in IMAGE_EXTENSIONS
            is_raw_image = ext in RAW_EXTENSIONS

            if not is_normal_image and not is_raw_image:
                continue

            # RAW mà chưa có rawpy thì bỏ qua
            if is_raw_image and not HAS_RAWPY:
                self.log(f"[BỎ QUA] {item.name} (RAW - cần cài rawpy để xử lý)")
                skipped += 1
                continue

            total += 1
            output_file = output_dir / (item.stem + ".jpg")

            if output_file.exists():
                self.log(f"[BỎ QUA] Đã tồn tại: {output_file.name}")
                skipped += 1
                continue

            try:
                if is_raw_image:
                    # Xử lý file RAW bằng rawpy
                    self.log(f"[RAW] Đang xử lý: {item.name}")
                    with rawpy.imread(str(item)) as raw:
                        rgb = raw.postprocess()
                    img = Image.fromarray(rgb)
                    img = img.convert("RGB")
                else:
                    # Ảnh thường bằng Pillow
                    with Image.open(item) as img_pil:
                        if img_pil.mode in ("RGBA", "LA", "P"):
                            img_pil = img_pil.convert("RGB")
                        else:
                            img_pil = img_pil.convert("RGB")
                        img = img_pil

                img.save(output_file, "JPEG", quality=100)

                self.log(f"[OK] {item}  ->  {output_file.name}")
                success += 1

            except Exception as e:
                self.log(f"[LỖI] Không convert được {item.name}: {e}")

            # Cập nhật UI cho đỡ "đơ"
            self.root.update_idletasks()

        self.log("\n=== TỔNG KẾT ===")
        self.log(f"Tổng số file ảnh quét được : {total}")
        self.log(f"Số file convert thành công  : {success}")
        self.log(f"Số file bỏ qua              : {skipped}")

        messagebox.showinfo(
            "Hoàn thành",
            f"Đã xử lý xong.\n\n"
            f"Tổng: {total}\n"
            f"Thành công: {success}\n"
            f"Bỏ qua: {skipped}\n\n"
            f"Thư mục output:\n{output_dir}"
        )


class PSWorker(threading.Thread):
    """
    Luồng xử lý: mở ảnh trong Photoshop, chạy Action, lưu ra thư mục đích,
    sau đó (nếu cấu hình) upload file xuất lên Google Drive.
    (Không liên quan gì tới chức năng tạo mã QR thủ công)
    """
    def __init__(self, task_queue, log_fn,
                 action_name, action_set,
                 out_dir, watch_exts,
                 drive_folder_id=None, credentials_path="credentials.json"):
        super().__init__(daemon=True)
        self.q = task_queue
        self.log = log_fn
        self.action_name = action_name
        self.action_set = action_set
        self.out_dir = out_dir
        self.watch_exts = set(watch_exts or [])
        self._stop = threading.Event()

        # Cấu hình Drive
        self.drive_folder_id = drive_folder_id.strip() if drive_folder_id else ""
        self.credentials_path = credentials_path

    def stop(self):
        self._stop.set()

    def run(self):
        # Khởi tạo COM trong thread này
        pythoncom.CoInitialize()
        try:
            ps_app = win32com.client.Dispatch("Photoshop.Application")
            ps_app.Preferences.RulerUnits = 1  # psPixels
            self.log(f"Đã kết nối Photoshop. Version: {ps_app.Version}")
        except Exception as e:
            self.log(f"[LỖI] Không thể kết nối Photoshop: {e}")
            return

        while not self._stop.is_set():
            try:
                path = self.q.get(timeout=0.25)
            except queue.Empty:
                continue

            try:
                self.process_one(ps_app, path)
            except Exception as e:
                self.log(f"[LỖI] Xử lý file thất bại: {path}\n  → {e}")
            finally:
                self.q.task_done()

        pythoncom.CoUninitialize()

    def process_one(self, ps_app, in_path):
        if not os.path.isfile(in_path):
            self.log(f"Bỏ qua (không phải file): {in_path}")
            return

        ext = os.path.splitext(in_path)[1].lower()
        allowed_exts = self.watch_exts or WATCH_EXTS
        if allowed_exts and ext not in allowed_exts:
            self.log(f"Bỏ qua (định dạng không theo dõi): {in_path}")
            return

        self.log(f"Phát hiện file mới: {in_path}")

        # ----- DELAY 5 GIÂY ĐỂ FILE ỔN ĐỊNH -----
        self.log("→ Chờ 5 giây để file ổn định…")
        time.sleep(5)

        if not wait_file_stable(in_path):
            self.log(f"[CẢNH BÁO] File có vẻ chưa ổn định, vẫn thử mở: {in_path}")

        # Open
        self.log("→ Mở trong Photoshop…")
        doc = None
        try:
            doc = ps_app.Open(in_path)
        except Exception as e:
            self.log(f"[LỖI] Không mở được trong Photoshop: {e}")
            return

        # Run Action
        try:
            self.log(f"→ Chạy Action: '{self.action_name}' (Set: '{self.action_set}')")
            ps_app.DoAction(self.action_name, self.action_set)
        except Exception as e:
            self.log(f"[LỖI] Chạy Action thất bại: {e}")
            try:
                doc.Close(2)  # psDoNotSaveChanges
            except Exception:
                pass
            return

        # Save As
        base = os.path.splitext(os.path.basename(in_path))[0]

        def save_as_jpeg(path_out):
            jpeg_opts = win32com.client.Dispatch("Photoshop.JPEGSaveOptions")
            jpeg_opts.Quality = JPEG_QUALITY
            jpeg_opts.EmbedColorProfile = True
            jpeg_opts.Matte = 1  # psNoMatte
            doc.SaveAs(path_out, jpeg_opts, True)

        if OUTPUT_FORMAT == "jpeg":
            out_path = os.path.join(self.out_dir, base + ".jpg")
            try:
                self.log(f"→ Lưu JPEG: {out_path}")
                save_as_jpeg(out_path)
            except Exception as e:
                self.log(f"[LỖI] Lưu JPEG thất bại: {e}")
                try:
                    doc.Close(2)
                except Exception:
                    pass
                return
        else:
            # Giữ nguyên logic gốc nếu bạn muốn, ở đây cho gọn
            out_path = os.path.join(self.out_dir, base + ".jpg")
            try:
                self.log(f"→ Lưu JPEG (fallback): {out_path}")
                save_as_jpeg(out_path)
            except Exception as e:
                self.log(f"[LỖI] Lưu JPEG thất bại: {e}")
                try:
                    doc.Close(2)
                except Exception:
                    pass
                return

        # Close without saving gốc
        try:
            doc.Close(2)
        except Exception:
            pass

        self.log(f"✔ Xong Photoshop: {os.path.basename(in_path)} → {out_path}")

        # --------- Upload lên Google Drive (nếu có cấu hình) ----------
        if self.drive_folder_id:
            try:
                upload_file_to_drive(
                    out_path,
                    self.drive_folder_id,
                    log_func=self.log,
                    credentials_path=self.credentials_path
                )
            except Exception as e:
                self.log(f"❌ Lỗi upload lên Drive: {e}")
        else:
            # Không log gì thêm để nhật ký tập trung vào xử lý file
            pass


class NewFileHandler(FileSystemEventHandler):
    """
    Bắt sự kiện file mới tạo trong thư mục nguồn.
    Đưa đường dẫn file vào hàng đợi để Worker xử lý.
    """
    def __init__(self, task_queue, log_fn, watch_exts):
        super().__init__()
        self.q = task_queue
        self.log = log_fn
        self.watch_exts = set(watch_exts or [])

    def on_created(self, event):
        if isinstance(event, FileCreatedEvent) and not event.is_directory:
            path = event.src_path
            if any(path.lower().endswith(suf) for suf in (".tmp", ".crdownload", ".partial")):
                return
            if self.watch_exts:
                ext = os.path.splitext(path)[1].lower()
                if ext not in self.watch_exts:
                    return
            self.q.put(path)
            self.log(f"[{human_time()}] Thêm vào hàng đợi: {path}")


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Xử Lý Ảnh Tự Động - Thanh NT")
        self.geometry("820x650")

        self.src_dir = tk.StringVar()
        self.out_dir = tk.StringVar()
        self.action_name = tk.StringVar()
        self.action_set = tk.StringVar()
        self.src_exts = tk.StringVar()

        # --- NHÓM ACTION MỚI (CỐ ĐỊNH) ---
        # chế độ chọn action: "manual" hoặc "preset"
        self.action_mode = tk.StringVar(value="manual")
        # giá trị cho nhóm cố định
        self.preset_action_name = tk.StringVar(value="01")
        self.preset_action_set = tk.StringVar(value="XuLyAnhTuDong")
        # ----------------------------------

        # Cấu hình Drive
        self.drive_folder_id = tk.StringVar()
        self.credentials_path = tk.StringVar(value="credentials.json")

        self.observer = None
        self.worker = None
        self.task_queue = queue.Queue()

        # Biến lưu ảnh QR (tách biệt với Photoshop/Drive)
        self.qr_last_image = None      # PIL.Image
        self.qr_image_tk = None        # ImageTk.PhotoImage để hiển thị

        self._build_ui()

    def open_jpg_converter(self):
        """
        Mở cửa sổ chuyển đổi ảnh sang JPG (dùng lại ImageConverterApp).
        """
        win = tk.Toplevel(self)
        ImageConverterApp(win)

    def get_license_status(self):
        ok, msg = verify_license()
        if not ok:
            return "Không có bản quyền"

        raw = open(LICENSE_FILE, "r", encoding="utf-8").read().strip()
        payload = json.loads(base64.b64decode(raw))
        expire = payload["data"]["expire"]

        if expire == "none":
            return "Bản quyền vĩnh viễn"

        try:
            exp = datetime.strptime(expire, "%d-%m-%Y").date()
            today = datetime.today().date()
            days = (exp - today).days

            if days < 0:
                return "Đã hết hạn"

            return f"Hạn sử dụng đến: {expire}  (Còn {days} ngày)"
        except:
            return f"Hạn sử dụng: {expire}"

    def _build_ui(self):
        pad = {"padx": 8, "pady": 4}

        frm = ttk.Frame(self)
        frm.pack(fill="x", **pad)
        
        # ===== HIỂN THỊ THỜI GIAN BẢN QUYỀN =====
        license_text = self.get_license_status()
        self.license_label = ttk.Label(self, text=f" {license_text}", foreground="red", font=("Helvetica", 10))
        self.license_label.pack(fill="x", padx=10, pady=(2, 6))
        # =========================================

        
        

        # Source dir
        ttk.Label(frm, text="Thư mục nguồn:").grid(row=0, column=0, sticky="w")
        ttk.Entry(frm, textvariable=self.src_dir, width=70).grid(row=0, column=1, sticky="we", padx=6)
        ttk.Button(frm, text="Chọn…", command=self.choose_src).grid(row=0, column=2)
        frm.grid_columnconfigure(1, weight=1)

        # Output dir
        ttk.Label(frm, text="Thư mục xuất (sau Photoshop):").grid(row=1, column=0, sticky="w")
        ttk.Entry(frm, textvariable=self.out_dir, width=70).grid(row=1, column=1, sticky="we", padx=6)
        ttk.Button(frm, text="Chọn…", command=self.choose_out).grid(row=1, column=2)

        # --------- CHỌN CHẾ ĐỘ ACTION ---------
        ttk.Label(frm, text="Chế độ chọn Action:").grid(row=2, column=0, sticky="w")

        mode_frame = ttk.Frame(frm)
        mode_frame.grid(row=2, column=1, sticky="w", padx=6)

        r1 = ttk.Radiobutton(
            mode_frame,
            text="Nhập thủ công",
            value="manual",
            variable=self.action_mode
        )
        r1.pack(side="left")

        r2 = ttk.Radiobutton(
            mode_frame,
            text="Dùng bộ cố định 'XuLyAnhTuDong'",
            value="preset",
            variable=self.action_mode
        )
        r2.pack(side="left", padx=(8, 0))

        # --------- KHUNG ACTION TRÁI - PHẢI ---------
        frm_actions = ttk.Frame(frm)
        frm_actions.grid(row=3, column=0, columnspan=3, sticky="we", pady=(4, 0))
        frm_actions.columnconfigure(0, weight=1)
        frm_actions.columnconfigure(1, weight=1)

        # BÊN TRÁI: NHẬP THỦ CÔNG
        manual_frame = ttk.LabelFrame(frm_actions, text="Nhập Action thủ công")
        manual_frame.grid(row=0, column=0, sticky="nsew", padx=(0, 4))

        ttk.Label(manual_frame, text="Action name:").grid(row=0, column=0, sticky="w")
        self.entry_action_name = ttk.Entry(manual_frame, textvariable=self.action_name, width=25)
        self.entry_action_name.grid(row=0, column=1, sticky="w", padx=4)

        ttk.Label(manual_frame, text="Action Set name:").grid(row=1, column=0, sticky="w")
        self.entry_action_set = ttk.Entry(manual_frame, textvariable=self.action_set, width=25)
        self.entry_action_set.grid(row=1, column=1, sticky="w", padx=4)

        # BÊN PHẢI: ACTION CỐ ĐỊNH
        preset_frame = ttk.LabelFrame(frm_actions, text="Action cố định 'XuLyAnhTuDong'")
        preset_frame.grid(row=0, column=1, sticky="nsew", padx=(4, 0))

        ttk.Label(preset_frame, text="Action Set:").grid(row=0, column=0, sticky="w")
        self.combo_preset_set = ttk.Combobox(
            preset_frame,
            textvariable=self.preset_action_set,
            values=["XuLyAnhTuDong"],
            width=25,
            state="readonly"
        )
        self.combo_preset_set.grid(row=0, column=1, sticky="w", padx=4)

        ttk.Label(preset_frame, text="Action name:").grid(row=1, column=0, sticky="w")
        # Cho phép sửa để người dùng đặt tên dễ nhớ, ví dụ "01: làm da"
        self.combo_preset_name = ttk.Combobox(
            preset_frame,
            textvariable=self.preset_action_name,
            values=["01", "02", "03", "04", "05", "06"],
            width=25,
            state="normal"   # cho phép chỉnh "01" -> "01: làm da"
        )
        self.combo_preset_name.grid(row=1, column=1, sticky="w", padx=4)

        # Source extensions input
        ttk.Label(frm, text="Định dạng nguồn (vd: jpg, arw):").grid(row=4, column=0, sticky="w")
        ttk.Entry(frm, textvariable=self.src_exts, width=40).grid(row=4, column=1, sticky="w", padx=6)
        
        # tạo 3 biến thời gian (bắt buộc phải có)
        self.delay_open = tk.StringVar(value="5")
        self.stable_interval = tk.StringVar(value="0.5")
        self.stable_tries = tk.StringVar(value="10")
        
        
        # --------- Cấu hình Google Drive ----------
        ttk.Label(frm, text="Drive Folder ID:").grid(row=5, column=0, sticky="w")
        ttk.Entry(frm, textvariable=self.drive_folder_id, width=70).grid(row=5, column=1, sticky="we", padx=6)

        ttk.Label(frm, text="Thiết lập API Google:").grid(row=6, column=0, sticky="w")
        ttk.Entry(frm, textvariable=self.credentials_path, width=70).grid(row=6, column=1, sticky="we", padx=6)
        ttk.Button(frm, text="Chọn…", command=self.choose_credentials).grid(row=6, column=2)

        # --------- Cấu hình thời gian xử lý ----------
        lf_time = ttk.LabelFrame(frm, text="Thiết lập thời gian xử lý")
        lf_time.grid(row=7, column=0, columnspan=3, sticky="we", padx=6, pady=6)

        # Thu nhỏ padding cho gọn
        padx = 3
        pady = 2

        # Delay mở file
        ttk.Label(lf_time, text="Delay mở file (s):").grid(row=0, column=0, sticky="w", padx=padx, pady=pady)
        ttk.Entry(lf_time, textvariable=self.delay_open, width=7).grid(row=0, column=1, sticky="w", padx=padx, pady=pady)

        # Khoảng kiểm tra ổn định
        ttk.Label(lf_time, text="Khoảng kiểm tra (s):").grid(row=0, column=2, sticky="w", padx=padx, pady=pady)
        ttk.Entry(lf_time, textvariable=self.stable_interval, width=7).grid(row=0, column=3, sticky="w", padx=padx, pady=pady)

        # Số lần kiểm tra ổn định
        ttk.Label(lf_time, text="Số lần kiểm tra:").grid(row=0, column=4, sticky="w", padx=padx, pady=pady)
        ttk.Entry(lf_time, textvariable=self.stable_tries, width=7).grid(row=0, column=5, sticky="w", padx=padx, pady=pady)

        # Nút (?) giải thích
        ttk.Button(lf_time, text="?", width=3, command=lambda: messagebox.showinfo(
            "Giải thích",
            "- Delay mở file: thời gian chờ trước khi mở file.\n"
            "- Khoảng kiểm tra: thời gian giữa các lần kiểm tra dung lượng.\n"
            "- Số lần kiểm tra: số vòng kiểm tra để xác định file ổn định."
        )).grid(row=0, column=6, sticky="w", padx=padx, pady=pady)


        # Sau khi tạo xong các widget, gắn hàm cập nhật trạng thái
        self.action_mode.trace_add("write", lambda *args: self.update_action_mode())
        self.update_action_mode()


        #
        # Buttons
        btn_frame = ttk.Frame(self)
        btn_frame.pack(fill="x", **pad)

        # Cấu hình 6 cột có độ rộng bằng nhau
        for i in range(6):
            btn_frame.columnconfigure(i, weight=1, uniform="buttons")

        # Nút Bắt đầu theo dõi
        self.btn_start = ttk.Button(btn_frame, text="Bắt đầu theo dõi", command=self.start_watch)
        self.btn_start.grid(row=0, column=0, padx=4, pady=4, sticky="ew")

        # Nút Dừng
        self.btn_stop = ttk.Button(btn_frame, text="Dừng", command=self.stop_watch, state="disabled")
        self.btn_stop.grid(row=0, column=1, padx=4, pady=4, sticky="ew")

        # Nút Tạo mã QR
        self.btn_qr = ttk.Button(btn_frame, text="Tạo mã QR", command=self.open_qr_window)
        self.btn_qr.grid(row=0, column=2, padx=4, pady=4, sticky="ew")

        # Nút Chuyển ảnh sang JPG
        self.btn_jpg = ttk.Button(btn_frame, text="Chuyển ảnh sang JPG", command=self.open_jpg_converter)
        self.btn_jpg.grid(row=0, column=3, padx=4, pady=4, sticky="ew")

        # Nút Lọc ảnh
        self.btn_filter = ttk.Button(btn_frame, text="Lọc ảnh", command=self.open_filter_window)
        self.btn_filter.grid(row=0, column=4, padx=4, pady=4, sticky="ew")

        # Nút Liên hệ hỗ trợ
        self.btn_support = ttk.Button(btn_frame, text="Liên hệ hỗ trợ", command=self.open_support)
        self.btn_support.grid(row=0, column=5, padx=4, pady=4, sticky="ew")


        

        # ----- Khu vực phía dưới: chia làm 2 cột (trái: nhật ký, phải: QR) -----
        bottom_frame = ttk.Frame(self)
        bottom_frame.pack(fill="both", expand=True, **pad)

        # uniform="cols" ép 2 cột có cùng chiều ngang, không cho cột Nhật ký lấn sang
        bottom_frame.columnconfigure(0, weight=1, uniform="cols")  # cột trái (Nhật ký)
        bottom_frame.columnconfigure(1, weight=1, uniform="cols")  # cột phải (QR)
        bottom_frame.rowconfigure(0, weight=1)

        # --- Khung nhật ký bên trái (chỉ log xử lý file) ---
        log_frame = ttk.LabelFrame(bottom_frame, text="Nhật ký xử lý file")
        log_frame.grid(row=0, column=0, sticky="nsew", padx=(0, 4), pady=0)

        self.txt_log = tk.Text(log_frame)
        self.txt_log.pack(fill="both", expand=True, padx=6, pady=6)
        self.txt_log.configure(state="disabled")

        # --- Khung QR bên phải ---
        qr_frame = ttk.LabelFrame(bottom_frame, text="Mã QR ")
        qr_frame.grid(row=0, column=1, sticky="nsew", padx=(4, 0), pady=0)

        self.qr_label = ttk.Label(qr_frame, text="Chưa có mã QR")
        self.qr_label.pack(padx=6, pady=6, expand=True)

        # --- Khung chứa nhãn Lưu ý ---
        note_frame = ttk.Frame(self)
        note_frame.pack(fill="x", padx=10, pady=4)

        note_frame.columnconfigure(0, weight=1)

        ttk.Label(
            note_frame,
            text="Lưu ý: Đảm bảo Action & Action Set đã tồn tại trong Photoshop. "
                 "Nhập Drive Folder ID nếu muốn tự upload sau khi xử lý.\n"
                 "Chức năng 'Tạo mã QR' là độc lập, chỉ tạo mã từ link bạn nhập.",
            wraplength=780,   # tự xuống dòng nếu cửa sổ nhỏ
            justify="left"
        ).grid(row=0, column=0, sticky="w")

    # ---------- LOG XỬ LÝ FILE ----------
    def log(self, msg):
        """
        Hàm log này CHỈ dùng cho xử lý file (Photoshop, theo dõi thư mục, upload Drive).
        Các chức năng khác (QR, cấu hình...) không dùng hàm này để tránh làm bẩn nhật ký.
        """
        self.txt_log.configure(state="normal")
        self.txt_log.insert("end", f"{msg}\n")
        self.txt_log.see("end")
        self.txt_log.configure(state="disabled")
        self.update_idletasks()

    # ---------- CẬP NHẬT TRẠNG THÁI NHÓM ACTION ----------
    def update_action_mode(self):
        """
        Bật/tắt ô nhập thủ công hoặc combobox preset
        tùy theo self.action_mode (manual / preset).
        """
        mode = self.action_mode.get()

        if mode == "manual":
            manual_state = "normal"
            preset_state_set = "disabled"
            preset_state_name = "disabled"
        else:
            manual_state = "disabled"
            preset_state_set = "readonly"
            preset_state_name = "normal"   # cho phép sửa label, vẫn chỉ lấy mã phía trước khi chạy

        # Nhóm thủ công
        self.entry_action_name.configure(state=manual_state)
        self.entry_action_set.configure(state=manual_state)

        # Nhóm cố định
        self.combo_preset_set.configure(state=preset_state_set)
        self.combo_preset_name.configure(state=preset_state_name)

    # ---------- QR UI HỖ TRỢ (TÁCH BIỆT) ----------
    def show_qr_on_main(self, pil_image):
        """
        Nhận một PIL.Image (mã QR) và hiển thị lên giao diện chính.
        Không ghi log vào Nhật ký.
        """
        if pil_image is None:
            return

        img_disp = pil_image.copy()
        img_disp.thumbnail((220, 220))  # kích thước hiển thị

        self.qr_image_tk = ImageTk.PhotoImage(img_disp)
        self.qr_label.configure(image=self.qr_image_tk, text="")
        self.qr_label.image = self.qr_image_tk  # giữ reference tránh bị GC

    def open_qr_window(self):
        """
        Mở cửa sổ nhỏ để nhập link web, tạo mã QR và lưu ra file.
        Hoàn toàn độc lập với Photoshop/Drive và không ghi vào ô Nhật ký.
        """
        qr_win = tk.Toplevel(self)
        qr_win.title("Tạo mã QR")
        qr_win.geometry("420x220")
        qr_win.resizable(False, False)

        pad = {"padx": 8, "pady": 4}

        ttk.Label(qr_win, text="Nhập link web muốn tạo mã QR:").pack(anchor="w", **pad)
        entry_link = ttk.Entry(qr_win, width=50)
        entry_link.pack(fill="x", **pad)
        entry_link.focus_set()

        status_label = ttk.Label(qr_win, text="", foreground="green")
        status_label.pack(anchor="w", **pad)

        btn_frame = ttk.Frame(qr_win)
        btn_frame.pack(fill="x", pady=10)

        def on_start():
            url = entry_link.get().strip()
            if not url:
                messagebox.showerror("Lỗi", "Vui lòng nhập link web.")
                return

            try:
                # Tạo mã QR
                img = qrcode.make(url)
                self.qr_last_image = img

                # Hiển thị lên giao diện chính
                self.show_qr_on_main(img)

                status_label.configure(text="✅ Đã tạo mã QR. Bạn có thể bấm 'Lưu lại' để lưu file.")
                # Không log vào self.log để tránh lẫn với nhật ký xử lý file
                print(f"Tạo mã QR cho link: {url}")
            except Exception as e:
                messagebox.showerror("Lỗi", f"Tạo mã QR thất bại:\n{e}")

        def on_save():
            if self.qr_last_image is None:
                messagebox.showwarning("Chưa có mã", "Bạn chưa tạo mã QR để lưu.")
                return

            file_path = filedialog.asksaveasfilename(
                title="Lưu mã QR",
                defaultextension=".jpg",
                filetypes=[
                    ("JPEG", "*.jpg;*.jpeg"),
                    ("PNG", "*.png"),
                    ("Tất cả", "*.*"),
                ]
            )
            if not file_path:
                return

            try:
                ext = os.path.splitext(file_path)[1].lower()
                if ext == ".png":
                    self.qr_last_image.save(file_path, "PNG")
                else:
                    self.qr_last_image.save(file_path, "JPEG")

                messagebox.showinfo("Thành công", f"Đã lưu mã QR tại:\n{file_path}")
                # Không log vào nhật ký xử lý file
                print(f"Đã lưu mã QR: {file_path}")
            except Exception as e:
                messagebox.showerror("Lỗi", f"Lưu file thất bại:\n{e}")

        def on_close():
            qr_win.destroy()

        btn_start = ttk.Button(btn_frame, text="Bắt đầu", command=on_start)
        btn_start.pack(side="left", padx=5)

        btn_save = ttk.Button(btn_frame, text="Lưu lại", command=on_save)
        btn_save.pack(side="left", padx=5)

        btn_exit = ttk.Button(btn_frame, text="Thoát", command=on_close)
        btn_exit.pack(side="left", padx=5)



    def open_filter_window(self):
        win = tk.Toplevel(self)
        win.title("Lọc ảnh")
        win.geometry("640x360")
        win.resizable(False, False)

        PADX = 12
        PADY = 6

        # =======================
        # Thư mục nguồn
        # =======================
        ttk.Label(win, text="Thư mục nguồn:").pack(anchor="w", padx=PADX, pady=(PADY, 2))

        frame_src = ttk.Frame(win)
        frame_src.pack(fill="x", padx=PADX, pady=2)

        src_var = tk.StringVar()
        ttk.Entry(frame_src, textvariable=src_var, width=70).pack(side="left", fill="x", expand=True)
        ttk.Button(frame_src, text="Chọn thư mục...", width=18,
                   command=lambda: src_var.set(filedialog.askdirectory())).pack(side="left", padx=(6, 0))

        # =======================
        # Thư mục xuất
        # =======================
        ttk.Label(win, text="Thư mục xuất:").pack(anchor="w", padx=PADX, pady=(PADY, 2))

        frame_out = ttk.Frame(win)
        frame_out.pack(fill="x", padx=PADX, pady=2)

        out_var = tk.StringVar()
        ttk.Entry(frame_out, textvariable=out_var, width=70).pack(side="left", fill="x", expand=True)
        ttk.Button(frame_out, text="Chọn thư mục...", width=18,
                   command=lambda: out_var.set(filedialog.askdirectory())).pack(side="left", padx=(6, 0))

        # =======================
        # Khung nhập mã 4 ký tự
        # =======================
        ttk.Label(win, text="Nhập 4 ký tự cuối (cách nhau bằng dấu phẩy):").pack(anchor="w", padx=PADX, pady=(PADY, 2))

        text_frame = ttk.Frame(win)
        text_frame.pack(fill="both", expand=True, padx=PADX)

        pats_text = tk.Text(text_frame, height=4, wrap="word")
        pats_text.pack(fill="both", expand=True)

        # =======================
        # Thanh tiến trình
        # =======================
        progress_bar = ttk.Progressbar(win, length=560)
        progress_bar.pack(padx=PADX, pady=(10, 2))

        progress_label = ttk.Label(win, text="")
        progress_label.pack(anchor="w", padx=PADX)

        # =======================
        # Nút chức năng
        # =======================
        btn_frame = ttk.Frame(win)
        btn_frame.pack(pady=10)

        # -----------------------
        # Hàm xử lý lọc
        # -----------------------
        def start_filter():
            src = src_var.get().strip()
            out = out_var.get().strip()
            pats_raw = pats_text.get("1.0", "end").strip()

            if not src or not os.path.isdir(src):
                messagebox.showerror("Lỗi", "Thư mục nguồn không hợp lệ.")
                return
            if not out or not os.path.isdir(out):
                messagebox.showerror("Lỗi", "Thư mục xuất không hợp lệ.")
                return
            if not pats_raw:
                messagebox.showerror("Lỗi", "Vui lòng nhập mã 4 ký tự.")
                return

            pats = [p.strip() for p in pats_raw.split(",") if p.strip()]

            try:
                all_files = os.listdir(src)
            except Exception as e:
                messagebox.showerror("Lỗi", f"Không thể đọc thư mục nguồn:\n{e}")
                return

            matched = []
            for fn in all_files:
                name, ext = os.path.splitext(fn)
                if ext.lower() not in IMAGE_EXTENSIONS and ext.lower() not in RAW_EXTENSIONS:
                    continue
                if len(name) >= 4 and name[-4:] in pats:
                    matched.append(fn)

            total = len(matched)
            if total == 0:
                messagebox.showinfo("Kết quả", "Không tìm thấy file phù hợp.")
                return

            progress_bar["value"] = 0
            progress_bar["maximum"] = total

            start_time = time.time()
            copied = 0

            for i, fn in enumerate(matched, 1):
                try:
                    shutil.copy2(os.path.join(src, fn), os.path.join(out, fn))
                    copied += 1
                except:
                    pass

                progress_label.config(text=f"Đang lọc file: {i}/{total}")
                progress_bar["value"] = i
                win.update_idletasks()

            elapsed = int(time.time() - start_time)
            minutes = elapsed // 60
            seconds = elapsed % 60

            messagebox.showinfo("Hoàn thành",
                                f"Đã lọc {copied} file trong {minutes} phút {seconds} giây.")

        # Nút Bắt đầu và Đóng
        ttk.Button(btn_frame, text="Bắt đầu lọc", width=20,
                   command=start_filter).pack(side="left", padx=12)

        ttk.Button(btn_frame, text="Đóng", width=20,
                   command=win.destroy).pack(side="left", padx=12)

    def open_support(self):
        webbrowser.open("https://www.facebook.com/nhatthanhnt229/")

    
    
    # ---------- CÁC HÀM CŨ CHO PHOTOSHOP / DRIVE ----------

    def choose_src(self):
        d = filedialog.askdirectory(title="Chọn thư mục nguồn")
        if d:
            self.src_dir.set(d)

    def choose_out(self):
        d = filedialog.askdirectory(title="Chọn thư mục xuất")
        if d:
            self.out_dir.set(d)

    def choose_credentials(self):
        f = filedialog.askopenfilename(
            title="Chọn file credentials.json",
            filetypes=[("JSON file", "*.json"), ("All files", "*.*")]
        )
        if f:
            self.credentials_path.set(f)

    def start_watch(self):
        src = self.src_dir.get().strip()
        out = self.out_dir.get().strip()
        drive_id = self.drive_folder_id.get().strip()
        cred_path = self.credentials_path.get().strip() or "credentials.json"

        # Lấy Action name / Action Set tùy chế độ
        if self.action_mode.get() == "manual":
            an = self.action_name.get().strip()
            aset = self.action_set.get().strip()
        else:
            # Ví dụ người dùng gõ "01: làm da" -> chỉ lấy "01"
            raw = self.preset_action_name.get().strip()
            an = raw.split(":", 1)[0].strip()
            aset = self.preset_action_set.get().strip()

        # Parse extensions
        raw_ext = self.src_exts.get().strip()
        watch_exts = set()
        if raw_ext:
            for tok in raw_ext.split(","):
                tok = tok.strip().lower()
                if not tok:
                    continue
                if not tok.startswith("."):
                    tok = "." + tok
                watch_exts.add(tok)

        if not src or not os.path.isdir(src):
            messagebox.showerror("Lỗi", "Thư mục nguồn không hợp lệ.")
            return
        if not out or not os.path.isdir(out):
            messagebox.showerror("Lỗi", "Thư mục xuất không hợp lệ.")
            return
        if not an or not aset:
            messagebox.showerror(
                "Lỗi",
                "Vui lòng nhập/chọn Action name và Action Set name."
            )
            return

        # Thông tin cấu hình Drive chỉ báo qua print, không ghi vào nhật ký
        if drive_id:
            print(f"Sẽ upload lên Drive Folder ID: {drive_id}")
        else:
            print("Không nhập Drive Folder ID → chỉ xử lý Photoshop, không upload Drive.")

        # Khởi động worker (log_fn = self.log để log xử lý file vào ô Nhật ký)
        self.worker = PSWorker(
            self.task_queue,
            self.log,
            an, aset,
            out,
            watch_exts,
            drive_folder_id=drive_id,
            credentials_path=cred_path
        )
        self.worker.start()

        # Thông tin định dạng theo dõi — in ra console, không ghi nhật ký
        if watch_exts:
            print(f"Đã chọn định dạng: {', '.join(sorted(watch_exts))}")
        else:
            print("Không giới hạn bổ sung định dạng (dùng mặc định).")

        # Khởi động observer (log của NewFileHandler sẽ vào ô Nhật ký)
        handler = NewFileHandler(self.task_queue, self.log, watch_exts)
        self.observer = Observer()
        self.observer.schedule(handler, src, recursive=False)
        self.observer.start()

        self.btn_start.configure(state="disabled")
        self.btn_stop.configure(state="normal")
        # Trạng thái theo dõi cũng liên quan xử lý file nên log vào nhật ký
        self.log(f"[{human_time()}] Bắt đầu theo dõi: {src}")

    def stop_watch(self):
        if self.observer:
            try:
                self.observer.stop()
                self.observer.join(timeout=3.0)
            except Exception:
                pass
            self.observer = None

        if self.worker:
            try:
                self.worker.stop()
                self.worker.join(timeout=3.0)
            except Exception:
                pass
            self.worker = None

        self.btn_start.configure(state="normal")
        self.btn_stop.configure(state="disabled")
        self.log(f"[{human_time()}] Đã dừng theo dõi.")

    def on_close(self):
        self.stop_watch()
        self.destroy()


def request_license_ui():
    win = tk.Toplevel()
    win.title("Kích hoạt phần mềm")
    win.geometry("520x360")
    win.resizable(False, False)

    # --- GET MACHINE ID ---
    machine_id = get_machine_id()

    # ---------- MACHINE ID ----------
    tk.Label(win, text="Machine ID của máy này:", font=("Helvetica", 12, "bold")).pack(pady=10)

    mid_var = tk.StringVar(value=machine_id)
    mid_entry = tk.Entry(win, textvariable=mid_var, width=50, justify="center", state="readonly")
    mid_entry.pack(pady=5)

    def copy_mid():
        win.clipboard_clear()
        win.clipboard_append(machine_id)
        messagebox.showinfo("Đã copy", "Machine ID đã được copy!")

    tk.Button(win, text="Copy Machine ID", command=copy_mid).pack(pady=5)

    # ---------- LICENSE INPUT ----------
    tk.Label(win, text="Nhập License Key:", font=("Helvetica", 12)).pack(pady=10)

    key_box = tk.Text(win, height=5, width=60)
    key_box.pack()

    status = tk.Label(win, text="", fg="red", font=("Helvetica", 10))
    status.pack(pady=5)

    # ---------- NÚT KÍCH HOẠT ----------
    def activate():
        key = key_box.get("1.0", tk.END).strip()

        if not key:
            status.config(text="Chưa nhập License Key")
            return

        if save_license(key):
            ok, msg = verify_license()
            if ok:
                messagebox.showinfo("Thành công", "Kích hoạt thành công!")
                win.destroy()
            else:
                status.config(text=msg)
        else:
            status.config(text="Không thể lưu LICENSE FILE")

    tk.Button(win, text="Kích hoạt", command=activate, width=20).pack(pady=10)

    win.grab_set()


def main():
    # --- Kiểm tra key trước khi mở chương trình ---
    ok, msg = verify_license()
    if not ok:
        root = tk.Tk()
        root.withdraw()

        # Không hiện messagebox — mở thẳng UI kích hoạt
        request_license_ui()

        # Sau khi user đóng cửa sổ nhập key → kiểm tra lại
        ok, msg = verify_license()
        if not ok:
            messagebox.showerror("Kích hoạt thất bại", msg)
            return

    # === Key hợp lệ → mở chương trình chính ===
    app = App()
    app.mainloop()



# ================================
#      CHẠY CHƯƠNG TRÌNH
# ================================
if __name__ == "__main__":
    try:
        main()
    except Exception as e:
        show_startup_error(e)

