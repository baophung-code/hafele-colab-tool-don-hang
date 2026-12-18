# scripts/tool/nhan_dien_file.py
# -*- coding: utf-8 -*-
"""Nhận diện file SAP bằng CHỮ KÝ CỘT, không dựa vào tên file.

Khách hay đổi tên file ('DO thang 8.xlsx'), nên không thể khớp theo tên.
Mỗi chữ ký là tập cột phải có ĐỦ. 'Delivery' có ở cả DO lẫn Item nên chữ ký
phải kèm cột đặc trưng riêng để hai file không lẫn nhau.
"""
from pathlib import Path

from .doc_excel import doc_bang
from .plan_ctp import nhan_dien_plan

CHU_KY = {
    "DO": {"Delivery", "Handling Unit", "Sold-to pt", "Ac.GI date"},
    # 'Reference Document' thay 'Base Unit of Measure': cột đơn vị có biến thể tên
    # ('Sales Unit' vs 'Base Unit of Measure', bug 16/12) và tool không đọc nó;
    # 'Reference Document' ổn định ở mọi biến thể Item và đủ tách khỏi DO.
    "Item": {"Delivery", "Material", "Delivery quantity", "Reference Document"},
    "SO": {"ERP Document", "Planned Pick Date", "Actual Time of Goods Issue"},
    "UOM": {"Shipment number", "Ship-To"},
}


def loai_file(ten_cot):
    """-> 'DO' | 'Item' | 'SO' | 'UOM' | None"""
    co = set(ten_cot)
    for loai, can in CHU_KY.items():
        if can <= co:
            return loai
    return None


def nhan_dien_thu_muc(thu_muc):
    """Quét thư mục -> (tim_thay: dict[loai, Path], bo_qua: list[Path], plan: Path|None).

    Hai file cùng loại -> lấy file sửa gần nhất. File PLAN (có cột S/H) nhận riêng,
    không nằm trong tim_thay cũng không vào bo_qua."""
    tim_thay, bo_qua, plan = {}, [], None
    for p in sorted(Path(thu_muc).iterdir()):
        if not p.is_file() or p.suffix.lower() not in (".xlsx", ".xlsm"):
            continue
        if p.name.startswith("~$"):        # file tạm Excel mở ra khi đang edit
            continue
        try:
            ten_cot, _ = doc_bang(p)
        except Exception:
            bo_qua.append(p)
            continue
        loai = loai_file(ten_cot)
        if loai is not None:
            if loai not in tim_thay or p.stat().st_mtime > tim_thay[loai].stat().st_mtime:
                tim_thay[loai] = p
        # Nhận diện PLAN qua header SHEET ĐẦU (doc_bang đọc sheet đầu). File PLAN mẫu đều
        # có header S/H ngay sheet đầu; nếu sheet đầu không có header thì file rơi vào bo_qua.
        elif nhan_dien_plan(ten_cot):
            if plan is None or p.stat().st_mtime > plan.stat().st_mtime:
                plan = p
        else:
            bo_qua.append(p)
    return tim_thay, bo_qua, plan
