# scripts/tool/nhat_ky.py
# -*- coding: utf-8 -*-
"""Nhật ký MỖI lần chạy (Colab) để DEV kéo về check bug khi khách báo lỗi.

Mỗi lần chạy Bước 1/2 -> 1 file zip RIÊNG `<yyyymmdd>_<hhmmss>_<B1|B2>_<OK|LOI>.zip`
(giờ VN; phần ngày_giờ của B1 trùng tên file upload_STM_<ngày>_<giờ>.xlsx khách nhận):
    manifest.json  run_id, bước, trạng thái, traceback, commit tool, hash input, số dòng/đơn...
    run.log        toàn bộ console + traceback
    input/ output/ file của ĐÚNG lần chạy đó (không lẫn lần khác)
Gửi lên Apps Script (chỉ ghi, không đọc/xoá) -> folder `log` trên Drive. FAIL-SOFT: lỗi gì
cũng không được chặn khách tải file; log chưa gửi được thì lưu tạm, gửi bù lần sau.
Chỉ dùng thư viện chuẩn (+ openpyxl có sẵn) — không thêm dependency."""
import base64
import datetime
import hashlib
import io
import json
import platform
import re
import subprocess
import sys
import time
import traceback
import urllib.request
import zipfile
from pathlib import Path

_GIO_VN = datetime.timezone(datetime.timedelta(hours=7))
_RE_TEN_UPLOAD = re.compile(r"upload_STM_(\d{8}_\d{6})")


def _dau_thoi_gian_vn():
    return datetime.datetime.now(_GIO_VN).strftime("%Y%m%d_%H%M%S")


class _Tee:
    """Ghi song song ra console thật + buffer, KHÔNG nuốt output."""

    def __init__(self, that, buf):
        self._that, self._buf = that, buf

    def write(self, s):
        self._buf.write(s)
        return self._that.write(s)

    def flush(self):
        self._that.flush()

    def __getattr__(self, ten):
        return getattr(self._that, ten)


def _sha256(p):
    h = hashlib.sha256()
    with open(p, "rb") as f:
        for khuc in iter(lambda: f.read(1 << 20), b""):
            h.update(khuc)
    return h.hexdigest()


def _commit_tool(thu_muc_bundle):
    if not thu_muc_bundle:
        return None
    try:
        r = subprocess.run(["git", "-C", str(thu_muc_bundle), "rev-parse", "HEAD"],
                           capture_output=True, text=True, timeout=10)
        return r.stdout.strip() or None
    except Exception:
        return None


def _thong_ke_output(p):
    """-> {so_dong, so_don} hoặc {} nếu không đọc được (fail-soft)."""
    try:
        import openpyxl
        wb = openpyxl.load_workbook(p, read_only=True)
        ws = wb["Upload"] if "Upload" in wb.sheetnames else wb.worksheets[0]
        ma_odo, so_dong = set(), 0
        for i, row in enumerate(ws.iter_rows(values_only=True)):
            if i == 0 or not row or row[0] in (None, ""):
                continue
            so_dong += 1
            ma_odo.add(row[0])
        wb.close()
        return {"so_dong": so_dong, "so_don": len(ma_odo)}
    except Exception:
        return {}


class NhatKyChay:
    """Dùng:  nk = NhatKyChay("B1", INPUT_DIR, thu_muc_bundle=BUNDLE_DIR)
              try:
                  with nk: ...; nk.dat_output(file_ra)
              finally: gui_log(nk, URL, SECRET)
    Bắt MỌI exception để ghi traceback rồi raise lại nguyên vẹn."""

    def __init__(self, buoc, thu_muc_vao=None, file_vao=(), thu_muc_bundle=None):
        self.buoc = buoc
        self.thu_muc_bundle = thu_muc_bundle
        self._file_vao = [Path(f) for f in file_vao]
        if thu_muc_vao:
            self._file_vao += sorted(p for p in Path(thu_muc_vao).iterdir() if p.is_file())
        self._output = None
        self.trang_thai = None
        self.traceback = ""
        self.ten_file = None
        self.zip_bytes = None
        self.run_id = None

    def dat_output(self, duong_dan):
        self._output = Path(duong_dan)

    def __enter__(self):
        self._bat_dau = datetime.datetime.now(_GIO_VN)
        self._moc = _dau_thoi_gian_vn()
        self._buf = io.StringIO()
        self._stdout_cu = sys.stdout
        sys.stdout = _Tee(self._stdout_cu, self._buf)
        return self

    def __exit__(self, exc_type, exc, tb):
        sys.stdout = self._stdout_cu
        if exc_type is None:
            self.trang_thai = "ok"
        else:
            self.trang_thai = ("loi_nguoi_dung" if exc_type.__name__ == "LoiNguoiDung"
                               else "loi_khong_mong_doi")
            self.traceback = "".join(traceback.format_exception(exc_type, exc, tb))
            self._buf.write("\n" + self.traceback)
        try:
            self._dong_goi()
        except Exception as e:                       # tuyệt đối không phá luồng chính
            print(f"  [!] Không đóng gói được nhật ký (bỏ qua): {e}")
        return False                                 # không nuốt exception

    # ---------------------------------------------------------------- đóng gói
    def _dong_goi(self):
        run_id = self._moc
        if self.buoc == "B1" and self._output:
            m = _RE_TEN_UPLOAD.search(self._output.name)
            if m:
                run_id = m.group(1)                  # trùng tên file khách nhận
        self.run_id = run_id
        hau = "OK" if self.trang_thai == "ok" else "LOI"
        self.ten_file = f"{run_id}_{self.buoc}_{hau}.zip"

        run_goc = None
        for f in self._file_vao:
            m = _RE_TEN_UPLOAD.search(f.name)
            if self.buoc == "B2" and m:
                run_goc = m.group(1)
        ket_thuc = datetime.datetime.now(_GIO_VN)
        manifest = {
            "run_id": run_id, "buoc": self.buoc, "trang_thai": self.trang_thai,
            "run_goc": run_goc,
            "bat_dau": self._bat_dau.isoformat(timespec="seconds"),
            "ket_thuc": ket_thuc.isoformat(timespec="seconds"),
            "thoi_gian_chay_s": round((ket_thuc - self._bat_dau).total_seconds(), 1),
            "traceback": self.traceback,
            "commit_tool": _commit_tool(self.thu_muc_bundle),
            "python": platform.python_version(),
            "input": [{"ten": f.name, "kich_thuoc": f.stat().st_size, "sha256": _sha256(f)}
                      for f in self._file_vao if f.exists()],
            "output": ({"ten": self._output.name, **_thong_ke_output(self._output)}
                       if self._output and self._output.exists() else None),
        }
        try:
            import openpyxl
            manifest["openpyxl"] = openpyxl.__version__
        except Exception:
            pass
        if self.thu_muc_bundle:
            cfg = Path(self.thu_muc_bundle) / "config.ini"
            if cfg.exists():
                manifest["config_ini"] = cfg.read_text(encoding="utf-8", errors="replace")

        buf = io.BytesIO()
        with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
            z.writestr("manifest.json", json.dumps(manifest, ensure_ascii=False, indent=2))
            z.writestr("run.log", self._buf.getvalue())
            for f in self._file_vao:
                if f.exists():
                    z.write(f, f"input/{f.name}")
            if self._output and self._output.exists():
                z.write(self._output, f"output/{self._output.name}")
        self.zip_bytes = buf.getvalue()


# -------------------------------------------------------------------- gửi log
def _post(url, secret, ten, zip_bytes):
    body = json.dumps({"secret": secret, "ten": ten,
                       "zip_b64": base64.b64encode(zip_bytes).decode("ascii")}).encode("utf-8")
    req = urllib.request.Request(url, data=body, method="POST",
                                 headers={"Content-Type": "application/json"})
    with urllib.request.urlopen(req, timeout=30) as r:
        kq = json.loads(r.read().decode("utf-8"))
    if not kq.get("ok"):
        raise RuntimeError(kq.get("loi", "server từ chối"))


def _post_co_retry(url, secret, ten, zip_bytes, so_lan=3):
    loi = None
    for i in range(so_lan):
        try:
            _post(url, secret, ten, zip_bytes)
            return None
        except Exception as e:
            loi = e
            if i < so_lan - 1:
                time.sleep(2 * (i + 1))
    return loi


def gui_log(nk, url, secret, thu_muc_cho_gui="/content/work/log_cho_gui"):
    """Gửi log lần chạy này (+ gửi bù log tồn lần trước). Không bao giờ ném exception.
    -> True nếu gửi xong lần chạy này."""
    try:
        if not url or nk.zip_bytes is None:
            return False
        cho = Path(thu_muc_cho_gui)
        ton = sorted(cho.glob("*.zip")) if cho.is_dir() else []
        ok = True
        loi = _post_co_retry(url, secret, nk.ten_file, nk.zip_bytes)
        if loi is not None:
            ok = False
            cho.mkdir(parents=True, exist_ok=True)
            (cho / nk.ten_file).write_bytes(nk.zip_bytes)
            print(f"  (Không gửi được nhật ký lên server — đã lưu tạm, gửi bù lần sau. "
                  f"Không ảnh hưởng kết quả: {loi})")
            return False
        for p in ton:                                # mạng đã thông -> gửi bù
            if _post_co_retry(url, secret, p.name, p.read_bytes(), so_lan=1) is None:
                p.unlink()
        print(f"  (đã lưu nhật ký lần chạy: {nk.ten_file})")
        return ok
    except Exception as e:
        print(f"  (Không gửi được nhật ký, bỏ qua: {e})")
        return False


# ------------------------------------------------------------- phía DEV: giải nén
def giai_nen_an_toan(duong_dan_zip, thu_muc_dich):
    """Giải nén zip log (dữ liệu KHÔNG tin cậy): chặn zip-slip. -> manifest (dict)."""
    dich = Path(thu_muc_dich).resolve()
    dich.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(duong_dan_zip) as z:
        for ten in z.namelist():
            if (dich / ten).resolve().parent != dich and dich not in (dich / ten).resolve().parents:
                raise ValueError(f"Tên file nguy hiểm trong zip: {ten}")
        z.extractall(dich)
    return json.loads((dich / "manifest.json").read_text(encoding="utf-8"))
