# scripts/tool/don_da_upload.py
# -*- coding: utf-8 -*-
"""Lưu danh sách mã đơn 311 đã upload lên STM, bền vững trên Drive qua Apps Script.

Dùng chung web app + secret với nhat_ky.py (biến LOG_ENDPOINT_URL / LOG_SECRET trong
notebook). Action 'get_uploaded' trả mảng mã; 'add_uploaded' union mảng mới vào file
don_da_upload.json rồi trả tổng.
"""
import json
import urllib.request


def _post(url, payload):
    body = json.dumps(payload).encode("utf-8")
    req = urllib.request.Request(url, data=body, method="POST",
                                 headers={"Content-Type": "application/json"})
    with urllib.request.urlopen(req, timeout=30) as r:
        return json.loads(r.read().decode("utf-8"))


def tai_danh_sach(url, secret):
    """Tập mã 311 đã upload. Fail-soft: URL rỗng hoặc lỗi mạng -> set rỗng, không raise."""
    if not url:
        return set()
    try:
        kq = _post(url, {"secret": secret, "action": "get_uploaded"})
    except Exception:
        return set()
    if not kq.get("ok"):
        return set()
    return set(kq.get("ma") or [])


def ghi_them(url, secret, ma):
    """Union danh sách mã mới vào Drive. Trả tổng số mã sau union.
    Raise RuntimeError nếu server từ chối (khách cần biết lưu hụt)."""
    ds = sorted({str(m).strip() for m in ma if str(m).strip()})
    kq = _post(url, {"secret": secret, "action": "add_uploaded", "ma": ds})
    if not kq.get("ok"):
        raise RuntimeError(kq.get("loi", "server từ chối"))
    return kq.get("tong", 0)
