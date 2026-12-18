# scripts/tool/plan_ctp.py
# -*- coding: utf-8 -*-
"""Đọc file PLAN CTP (file thứ 5 tuỳ chọn) — rút tập mã đơn STM 311 từ cột 'S/H'.

File PLAN do khách tự dựng, có nhiều sheet (mỗi ngày 1 sheet) và 2 layout:
  - có cột 'BILL' (cột A) + 'S/H' (cột B);
  - chỉ 'S/H' (cột A).
Vị trí cột S/H khác nhau -> luôn định vị theo TÊN header 'S/H', không hardcode index.
Chỉ lấy giá trị bắt đầu '311' (bỏ BBGH-.../BB2026-.../#N/A/trống)."""
from pathlib import Path

import openpyxl

from .dung_bang import TIEN_TO_MA_DON_STM

_CHU_KY_PLAN = {"S/H", "Sold-to party"}


def nhan_dien_plan(ten_cot):
    """True nếu tập tên cột (đã strip) là header của file PLAN."""
    return _CHU_KY_PLAN <= {str(c).strip() for c in ten_cot}


def doc_ma_sh(duong_dan):
    """Duyệt mọi sheet, rút set mã đơn STM 311 từ cột 'S/H'.

    Mỗi sheet tự tìm dòng header chứa ô bằng 'S/H' (sau strip), lấy đúng cột đó,
    thu các giá trị bắt đầu '311'. Sheet không có header S/H -> bỏ qua."""
    duong_dan = Path(duong_dan)
    wb = openpyxl.load_workbook(duong_dan, read_only=True, data_only=True)
    ma = set()
    try:
        for ws in wb.worksheets:
            ws.reset_dimensions()       # <dimension> sai trong file khách -> iter_rows thiếu dòng/cột
            cot_sh = None
            for hang in ws.iter_rows(values_only=True):
                if cot_sh is None:                      # chưa thấy header -> tìm
                    for i, v in enumerate(hang):
                        if v is not None and str(v).strip() == "S/H":
                            cot_sh = i
                            break
                    continue                            # dòng header không chứa data
                if cot_sh >= len(hang):
                    continue
                v = hang[cot_sh]
                if v is None:
                    continue
                if isinstance(v, float) and v.is_integer():
                    v = int(v)                          # 3111930910.0 -> 3111930910
                s = str(v).strip()
                if s.startswith(TIEN_TO_MA_DON_STM):
                    ma.add(s)
    finally:
        wb.close()
    return ma
