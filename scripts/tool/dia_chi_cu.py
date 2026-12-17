# scripts/tool/dia_chi_cu.py
# -*- coding: utf-8 -*-
"""Suy Tỉnh/Quận/Phường CŨ thuần từ chữ trong địa chỉ SAP. Thuần logic.

KHÔNG import openpyxl. KHÔNG gọi mạng. KHÔNG dùng toạ độ/geocode.
Nhờ vậy test được toàn bộ bằng dữ liệu bịa, không chạm internet.
Ranh giới này có test canh: xem test_dia_chi_cu_khong_import_openpyxl_va_khong_goi_mang.
"""
import csv
import difflib
import re
import unicodedata

# Nguong tuong dong toi thieu de chap nhan khop mo (fuzzy) ten Quan/Huyen khach tu go
# tay bi du/thieu/lap vai ky tu (vd 'Dong Xoaii' go du 1 chu 'i' so voi 'Dong Xoai') -
# xem DuLieu.chuan_cap_stm(). 0.85 du chat de khong khop nham 2 ten quan khac nhau
# nhung gan giong (da do thu tren danh_muc_stm.csv that).
_NGUONG_MO_TEN_QUAN = 0.85

# Tiền tố cấp hành chính, khớp ở ĐẦU chuỗi và phải có khoảng trắng theo sau.
# Không dùng \b giữa chuỗi: 'Thành' trong 'Kho Thành Đạt' sẽ bị cắt oan.
# Thứ tự trong nhóm là first-match-wins: cụm 2 từ phải đứng TRƯỚC từ đơn cùng gốc
# ('thi xa' trước 'xa', 'thanh pho' trước 'p'), nếu không 'Thị xã Dĩ An' sẽ hỏng.
_TIEN_TO = re.compile(
    r"^(thanh pho|thi xa|thi tran|quan|huyen|tinh|phuong|xa|tp|tx|tt|p|q|x)\s+",
    re.IGNORECASE)

# 'Tịnh' (dấu nặng, tên riêng vd huyện Tịnh Biên - An Giang) mất dấu thanh
# sau NFD-strip giống hệt tiền tố 'Tỉnh ' (dấu hỏi) -> phải chặn TRƯỚC khi bỏ
# dấu, lúc còn phân biệt được 2 dấu thanh.
_NGOAI_LE_TINH = re.compile(r"^tịnh\s+", re.IGNORECASE)

# Cùng họ bug với 'Tịnh Biên': huyện Quản Bạ (Hà Giang), Quan Hóa/Quan Sơn (Thanh
# Hóa) là TÊN RIÊNG thật, nhưng 'Quản'/'Quan' mất dấu thanh sau NFD-strip giống
# hệt tiền tố 'Quận ' (dấu nặng) -> _TIEN_TO cắt oan thành 'Bạ'/'Hóa'/'Sơn'. Phát
# hiện 20/10/2026 qua scripts/kiem_tra_ten_quan_stm.py. CHỈ liệt kê đích danh 2 tên
# riêng chắc chắn này (không chặn mọi 'Quan X' nói chung) để không phá khả năng
# nhận 'Quan 1' = 'Quận 1' viết tắt không dấu — tiền tố 'quận' (dấu nặng) thật vẫn
# bị cắt bình thường ở nhánh khác.
_TU_DAU_QUAN = re.compile(r"^(qu[aậảâ]n)\s+", re.IGNORECASE)

# Hậu tố cấp hành chính kiểu TIẾNG ANH, khớp ở CUỐI chuỗi (ngược hướng _TIEN_TO) — SAP đôi
# khi xuất địa chỉ của kho/chi nhánh nội bộ bằng tiếng Anh, cấp hành chính nằm sau tên thay vì
# trước như tiếng Việt (vd "Bien Hoa City" thay vì "Thành phố Biên Hòa"). Phát hiện 20/10/2026
# qua ca thật "10 Phan Dang Luu St, Quarter 7, Long Binh Ward, Bien Hoa City, Dong Nai
# province" — đo trên data SAP thật chỉ ~1% Delivery dùng kiểu này (toàn bộ là kho nội bộ
# Hafele), nhưng vẫn hỏng hoàn toàn vì _TIEN_TO/_QUAN_PRE/_PHUONG_PRE/_TINH_PRE chỉ nhận tiền tố.
# 'city' CỐ Ý không gán cấp cố định: đo thật cùng 1 field SAP vừa dùng "Bien Hoa City" (cấp
# Quận/Huyện, TP thuộc tỉnh) vừa dùng "Ho Chi Minh City" (cấp Tỉnh) — không nhất quán, để
# "khong_ro" cho thử khớp cả 2 vai trò, giống nhánh "thanh pho"/"tp" tiếng Việt.
_HAU_TO_ANH = re.compile(
    r"\s+(ward|commune|town|district|province|city)$", re.IGNORECASE)
_HAU_TO_ANH_CAP = {
    "ward": "phuong", "commune": "phuong", "town": "phuong",
    "district": "quan", "province": "tinh", "city": "khong_ro",
}
# Phân biệt RIÊNG Phường/Xã/Thị trấn cho hậu tố tiếng Anh, tương ứng _loai_rieng_phuong():
# "Town" dịch "Thị trấn" (cấp xã/phường, KHÔNG phải cấp quận dù nghe giống "thị xã"/"thành
# phố" tiếng Việt), "Commune" dịch "Xã", "Ward" dịch "Phường".
_HAU_TO_ANH_LOAI_RIENG = {"ward": "phuong", "commune": "xa", "town": "thi_tran"}


def _cat_hau_to_anh(s):
    """Bỏ hậu tố hành chính tiếng Anh ở CUỐI chuỗi (nếu có) -> (phần còn lại, cấp|None).
    Không có hậu tố -> (chuỗi gốc, None)."""
    s = str(s)
    m = _HAU_TO_ANH.search(s.strip())
    if not m:
        return s, None
    return s.strip()[:m.start()].strip(), m.group(1).lower()


def _la_ten_rieng_quan(s):
    m = _TU_DAU_QUAN.match(s.strip())
    if not m or m.group(1).lower() in ("quận",):
        return False
    phan_sau = s.strip()[m.end():]
    phan_sau = unicodedata.normalize("NFD", phan_sau)
    phan_sau = "".join(c for c in phan_sau if unicodedata.category(c) != "Mn").lower()
    tu_dau = m.group(1).lower()
    if tu_dau == "quản":
        return phan_sau.startswith("ba")
    return phan_sau.startswith("hoa") or phan_sau.startswith("son")


def chuan_ten(s):
    """'Quận Ba Đình' -> 'ba dinh'. Quy y->i để bắt 'Quy Nhơn' == 'Qui Nhơn'."""
    s = str(s)
    la_ten_rieng = bool(_NGOAI_LE_TINH.match(s.strip())) or _la_ten_rieng_quan(s)
    s, _ = _cat_hau_to_anh(s)
    s = unicodedata.normalize("NFD", s)
    s = "".join(c for c in s if unicodedata.category(c) != "Mn")
    s = s.replace("đ", "d").replace("Đ", "D").lower()
    s = re.sub(r"[^a-z0-9]+", " ", s).strip()
    if not la_ten_rieng:
        s = _TIEN_TO.sub("", s).strip()
    return s.replace("y", "i")


def _gon(ct):
    """Dạng rút gọn của 1 tên đã qua chuan_ten(), chỉ dùng để tra DỰ PHÒNG khi tra chính xác
    không ra: đuôi k ≈ c ở cuối mỗi từ + bỏ khoảng trắng. 'krong pak' / 'krongpak' / 'krong
    pac' -> 'krongpac' (bug thật 02/12/2026: khách gõ 'Xã KrôngPắk', crosswalk ghi 'Xã Krông Pắc')."""
    return re.sub(r"\s+", "", re.sub(r"k\b", "c", ct))


def _chuan_landmark(s):
    """Chuẩn hoá để DÒ landmark theo chuỗi con: bỏ dấu, hạ thường, gộp khoảng trắng, và
    gộp 'khu cong nghiep' -> 'kcn' để 'KCN X' và 'Khu Công Nghiệp X' về cùng một dạng."""
    t = unicodedata.normalize("NFD", str(s))
    t = "".join(c for c in t if unicodedata.category(c) != "Mn")
    t = t.replace("đ", "d").replace("Đ", "D").lower()
    t = re.sub(r"[^a-z0-9]+", " ", t).strip()
    t = re.sub(r"\bkhu cong nghiep\b", "kcn", t)
    return re.sub(r"\s+", " ", t).strip()


def _giu_dau(s):
    """Chuẩn hoá NHẸ: hạ chữ thường, gộp khoảng trắng — GIỮ NGUYÊN mọi dấu (kể cả dấu
    thanh) và tiền tố. Dùng làm TRỌNG TÀI phân xử cuối khi mơ hồ do chuan_ten() cố ý
    bỏ dấu thanh (để chịu lỗi gõ sai dấu) làm 2 tên khác nhau trông giống hệt nhau (vd
    'Thạnh' và 'Thành' đều về 'thanh') — KHÔNG thay chuan_ten() chính, chỉ dùng để so
    khớp phụ khi đã mơ hồ, không làm giảm khả năng chịu lỗi gõ sai dấu ở nơi khác."""
    s = unicodedata.normalize("NFC", str(s)).lower()
    s = re.sub(r"[^\w\s]", " ", s, flags=re.UNICODE)
    return re.sub(r"\s+", " ", s).strip()


class DuLieu:
    """Ba nguồn tham chiếu đã nạp sẵn vào bộ nhớ.

    Nhận file-like object (không phải đường dẫn) để test truyền StringIO vào được.
    """

    def __init__(self, f_crosswalk, f_danh_muc, f_alias, f_phuong_pre2020_hcm=None,
                 f_landmark=None):
        self.ten_quan = {}            # chuan_ten(quan_cu) -> [(tinh_cu, quan_cu), ...]
        self.phuong_moi = {}          # chuan_ten(phuong_moi) -> [(tinh_cu, quan_cu), ...]
        # (loai_rieng, chuan_ten(phuong_moi)) -> [...] — phân biệt Phường/Xã/Thị trấn,
        # xem _loai_rieng_phuong(). Ưu tiên tra ở đây trước khi rơi về phuong_moi gộp chung.
        self.phuong_moi_co_cap = {}
        self.phuong_cu_theo_quan = {}  # (tinh_cu, quan_cu) -> {chuan_ten(phuong_cu): phuong_cu}
        # chuan_ten(phuong_cu) -> [(tinh_cu, quan_cu), ...] — tra theo tên phường CŨ ngay
        # cả khi CHƯA biết quận (bổ sung cho phuong_moi vốn chỉ tra theo tên phường MỚI sau
        # sáp nhập — tên cũ/mới thường khác hẳn, vd 'Bình Hưng Hòa A' (cũ) -> 'Bình Hưng
        # Hòa' (mới, bỏ hậu tố A), nếu SAP chỉ ghi tên cũ thì tra theo tên mới không ra).
        self.phuong_cu_flat = {}
        # (tinh_cu, quan_cu) -> {_giu_dau(tên phường cũ/mới của quận đó), ...} — trọng
        # tài phân xử mơ hồ do dấu thanh bị gộp mất trong chuan_ten() (xem _giu_dau()).
        self._phuong_dau = {}
        self.phuong_moi_gon = {}       # _gon(chuan_ten(phuong_moi)) -> [(tinh_cu, quan_cu), ...]
        self.phuong_cu_gon = {}        # _gon(chuan_ten(phuong_cu)) -> [...]
        self._tinh_moi = {}            # chuan_ten(tinh_cu) -> tên tỉnh MỚI 2025

        for d in csv.DictReader(f_crosswalk):
            k = (d["tinh_cu"].strip(), d["quan_cu"].strip())
            self._tinh_moi.setdefault(chuan_ten(k[0]), d.get("tinh_moi", "").strip())
            ds = self.ten_quan.setdefault(chuan_ten(k[1]), [])
            if k not in ds:
                ds.append(k)
            pm_goc = d.get("phuong_moi", "").strip()
            pm = chuan_ten(pm_goc)
            if pm:
                self.phuong_moi.setdefault(pm, []).append(k)
                self.phuong_moi_gon.setdefault(_gon(pm), []).append(k)
                loai_pm = _loai_rieng_phuong(pm_goc)
                if loai_pm:
                    self.phuong_moi_co_cap.setdefault((loai_pm, pm), []).append(k)
                self._phuong_dau.setdefault(k, set()).add(_giu_dau(pm_goc))
            phuong_cu = d.get("phuong_cu", "").strip()
            if phuong_cu:
                self.phuong_cu_theo_quan.setdefault(k, {})[chuan_ten(phuong_cu)] = phuong_cu
                self._phuong_dau.setdefault(k, set()).add(_giu_dau(phuong_cu))
                ds_flat = self.phuong_cu_flat.setdefault(chuan_ten(phuong_cu), [])
                if k not in ds_flat:
                    ds_flat.append(k)
                ds_gon = self.phuong_cu_gon.setdefault(_gon(chuan_ten(phuong_cu)), [])
                if k not in ds_gon:
                    ds_gon.append(k)

        # Tất cả tên tỉnh (cũ + mới 2025) ở dạng chuan_ten — dùng để biết text SAP có
        # nêu bất kỳ 1 Tỉnh thật nào không (nhận cả ứng viên khong_ro không tiền tố).
        # Nếu có, engine không được map ứng viên Quận về Tỉnh KHÁC Tỉnh text — chặn
        # case fuzzy "Tân Thành, BRVT" → "Tân Thạnh, Long An" (bug 39013, 09/11/2026).
        self._tat_ca_tinh_chuan = set(self._tinh_moi.keys()) | {
            chuan_ten(v) for v in self._tinh_moi.values() if v
        }

        self._alias = {}
        for d in csv.DictReader(f_alias):
            self._alias[(d["loai"], chuan_ten(d["ten_crosswalk"]))] = chuan_ten(d["ten_stm"])

        self._stm_tinh = {}       # chuan_ten -> tên hiển thị
        self._stm_quan = {}       # (chuan_ten tỉnh, chuan_ten quận) -> (tên tỉnh, tên quận)
        for d in csv.DictReader(f_danh_muc):
            ten = d["ten"].strip()
            if not ten or ten == "INVALID":
                continue
            if d["loai"] == "tinh":
                self._stm_tinh[chuan_ten(ten)] = ten
            else:
                tinh = d["tinh"].strip()
                if tinh:
                    self._stm_quan[(chuan_ten(tinh), chuan_ten(ten))] = (tinh, ten)

        # Phường pre-2020 ở HCM — map về Quận 2 / Quận 9 / Quận Thủ Đức (các quận bị
        # sáp nhập năm 2020 thành TP Thủ Đức, nhưng STM vẫn giữ cả 3 quận cũ). Nếu
        # không nạp (test cũ) thì rỗng, logic refine bên dưới bỏ qua.
        self._phuong_pre2020_hcm = {}
        if f_phuong_pre2020_hcm is not None:
            for d in csv.DictReader(f_phuong_pre2020_hcm):
                p = d.get("phuong", "").strip()
                q = d.get("quan_pre2020", "").strip()
                if p and q:
                    self._phuong_pre2020_hcm[chuan_ten(p)] = q

        # Quận 2/9/Thủ Đức ở HCM bị sáp nhập năm 2020 thành TP Thủ Đức → KHÔNG có
        # trong crosswalk_2025.csv (vốn là bảng ĐVHC trước-2025 vs sau-2025), nên
        # ten_quan không tra ra khi SAP ghi thẳng. Nhưng STM vẫn giữ cả 3 quận này
        # (xem danh_muc_stm.csv) → inject thẳng vào ten_quan để text SAP khớp ra
        # ứng viên. Riêng Thủ Đức: crosswalk có sẵn "Thành phố Thủ Đức" (ĐVHC sau
        # 2020) cùng chuan_ten="thu duc" → bơm thêm "Quận Thủ Đức" sẽ ra 2 ứng
        # viên. Code stm_nhat_quan() đã nâng cấp 09/11/2026 lọc ưu tiên ứng viên
        # có trong STM: "TP Thủ Đức" (ngoài STM) bị loại, "Quận Thủ Đức" (trong
        # STM) được chốt. Phát hiện 09/11/2026 — case khách thật "vinhomes quận 9".
        for q_pre in ("Quận 2", "Quận 9", "Quận Thủ Đức"):
            k = ("Hồ Chí Minh", q_pre)
            if (chuan_ten("Hồ Chí Minh"), chuan_ten(q_pre)) in self._stm_quan:
                ds = self.ten_quan.setdefault(chuan_ten(q_pre), [])
                if k not in ds:
                    ds.append(k)

        # Landmark cố định (KCN, khu công nghiệp...) -> ĐVHC CŨ chuẩn. Dùng khi tên khu nằm
        # trên ranh/va chạm tên phường sáp nhập khiến suy chữ ra mơ hồ. Dò theo CHUỖI CON đã
        # chuẩn hoá (_chuan_landmark); key dài khớp trước (longest-match-wins) để 'KCN Tân
        # Bình Mở Rộng' (Bình Tân) không bị 'KCN Tân Bình' (Tân Phú) nuốt nếu sau này thêm.
        self._landmark = []
        if f_landmark is not None:
            for d in csv.DictReader(f_landmark):
                key = _chuan_landmark(d.get("landmark", ""))
                if key:
                    self._landmark.append(
                        (key, (d.get("tinh_cu", "").strip(),
                               d.get("quan_cu", "").strip(),
                               d.get("phuong_cu", "").strip())))
            self._landmark.sort(key=lambda kv: len(kv[0]), reverse=True)

    def landmark_dvhc(self, dia_chi):
        """Địa chỉ có chứa 1 landmark đã khai báo -> (tinh_cu, quan_cu, phuong_cu). Không có
        -> None. Khớp theo chuỗi con đã chuẩn hoá; landmark dài khớp trước."""
        t = _chuan_landmark(dia_chi)
        for key, gia_tri in self._landmark:
            if key in t:
                return gia_tri
        return None

    def quan_pre2020_hcm(self, phuong):
        """Phường ở TP Thủ Đức (HCM) -> tên quận pre-2020 (Quận 2/Quận 9/Quận Thủ
        Đức) đúng chính tả danh mục STM. Không tra ra -> None."""
        if not phuong:
            return None
        return self._phuong_pre2020_hcm.get(chuan_ten(phuong))

    def tinh_moi_cua(self, tinh_cu):
        """Tỉnh CŨ -> tên tỉnh MỚI 2025 đã nuốt nó. Không biết -> ''."""
        return self._tinh_moi.get(chuan_ten(tinh_cu), "")

    def chuan_cap_stm(self, tinh, quan):
        """(tỉnh, quận) bất kỳ -> đúng chính tả danh mục STM. Không có -> None.

        Không chỉ kiểm hợp lệ mà còn ĐỔI CHÍNH TẢ: nhánh dự phòng cho ra
        'Huyện Long Điền' trong khi danh mục STM ghi 'Long Điền' — giữ dạng thô
        là STM từ chối. Đo trên data thật: 2/295 đơn.

        Khớp đúng thất bại -> thử khớp MỜ (fuzzy) theo tên quận, CHỈ trong phạm vi
        ĐÚNG tỉnh đã biết (ít ứng viên, ít rủi ro khớp nhầm) và CHỈ nhận khi duy
        nhất 1 ứng viên vượt ngưỡng — bắt được lỗi gõ dư/thiếu vài ký tự của khách
        tự điền tay (vd 'Đồng Xoàii' -> 'Đồng Xoài'), không đoán bừa khi còn mơ hồ.
        """
        tc, qc = chuan_ten(tinh), chuan_ten(quan)
        ten = self._stm_quan.get((tc, qc))
        if ten is not None:
            return ten
        ung_vien = [qc_stm for (t, qc_stm) in self._stm_quan if t == tc]
        if not ung_vien:
            return None
        khop = difflib.get_close_matches(qc, ung_vien, n=2, cutoff=_NGUONG_MO_TEN_QUAN)
        if len(khop) == 1:
            return self._stm_quan.get((tc, khop[0]))
        return None

    def ten_stm(self, tinh_cu, quan_cu):
        """Tên crosswalk -> tên đúng như danh mục STM. Không có -> None.

        Không bịa: ngoài danh mục thì trả None để tầng trên để trống + cảnh báo,
        chứ không ghi 'INVALID' (đó là giá trị lỗi của chính STM).
        """
        tc = self._alias.get(("tinh", chuan_ten(tinh_cu)), chuan_ten(tinh_cu))
        qc = self._alias.get(("quan", chuan_ten(quan_cu)), chuan_ten(quan_cu))
        return self._stm_quan.get((tc, qc))

    def ten_stm_tinh(self, tinh_cu):
        """Chỉ riêng cấp TỈNH -> tên đúng như danh mục STM. Không có -> None.

        Dùng khi quận không hợp lệ/không xác định nhưng tỉnh vẫn nên hiển thị
        đúng chính tả STM (vd 'Thành phố Hồ Chí Minh' -> 'Hồ Chí Minh').
        """
        tc = self._alias.get(("tinh", chuan_ten(tinh_cu)), chuan_ten(tinh_cu))
        return self._stm_tinh.get(tc)


# Mảnh là cấp QUẬN/HUYỆN khi bắt đầu bằng 1 trong các từ này (không gồm phường/xã).
# LƯU Ý: "thành phố"/"tp" KHÔNG ở đây — nó mơ hồ 2 cấp (TP thuộc tỉnh vs TP trực thuộc TW,
# vd "Thành phố Dĩ An" là quận-cấp nhưng "Thành phố Hồ Chí Minh" là tỉnh-cấp), rơi vào
# "khong_ro" để suy_dvhc_tu_text() tự thử khớp cả 2 vai trò.
_QUAN_PRE = re.compile(
    r"^(thi\s*x[aã]|qu[aậ]n|huy[eệ]n|tx\.?|q\.?)\s+", re.IGNORECASE)
# Mảnh là cấp PHƯỜNG/XÃ khi bắt đầu bằng 1 trong các từ này.
_PHUONG_PRE = re.compile(
    r"^(ph[uư][ơo]ng|x[aã]|th[iị]\s*tr[aấ]n|p\.?|tt\.?|x\.)\s+", re.IGNORECASE)
# Mảnh là cấp TỈNH khi bắt đầu bằng 1 trong các từ này.
# "thành phố"/"tp" KHÔNG ở đây cùng lý do trên (xem _QUAN_PRE).
_TINH_PRE = re.compile(r"^(t[iỉ]nh)\s+", re.IGNORECASE)

# Tiền tố cấp hành chính NHÚNG GIỮA một mảnh (không ở đầu) — SAP có khi dính cụm phụ
# (Khu phố/Tổ/Ấp...) liền với tên Phường/Quận/Tỉnh trong CÙNG MỘT field, không có dấu
# phẩy ngăn cách (khác bug đã sửa 16/10, vốn chỉ xảy ra giữa các CỘT khác nhau lúc
# ghép). Ca thật đã vấp 21/10/2026: 'Khu phố 7 Phường Long Bình' bị coi là 1 mảnh
# "khong_ro" duy nhất vì không BẮT ĐẦU bằng "Phường". CHỈ áp dụng khi mảnh không khớp
# được tiền tố ở ĐẦU (xem _phan_loai_manh/_loai_rieng_phuong) — không đổi hành vi case
# cũ. Không gồm viết tắt (tx./p./tt./q.) như _QUAN_PRE/_PHUONG_PRE — mid-string quá dễ
# khớp nhầm 1 chữ cái lẻ.
_NHUNG_GIUA = re.compile(
    r"(?<=\s)(thi\s*x[aã]|th[iị]\s*tr[aấ]n|qu[aậ]n|huy[eệ]n|t[iỉ]nh|ph[uư][ơo]ng|x[aã])\s+",
    re.IGNORECASE)


def _cap_tu_nhung(tu_khop):
    """Chữ vừa khớp bởi _NHUNG_GIUA (có thể dính liền không khoảng trắng kiểu 'thixa')
    -> "quan" | "phuong" | "tinh". So sánh sau khi bỏ hết khoảng trắng để không phụ
    thuộc việc gõ 1 hay 2 khoảng trắng giữa 'thi' và 'xã'."""
    tu = re.sub(r"\s+", "", tu_khop.lower())
    if tu in ("thixa", "quan", "huyen"):
        return "quan"
    if tu == "tinh":
        return "tinh"
    return "phuong"  # phuong|xa|thitran


_NHUNG_GIUA_LOAI_RIENG = {"phuong": "phuong", "xa": "xa", "thitran": "thi_tran"}


# Phân biệt RIÊNG Phường/Xã/Thị trấn trong nhóm "phuong" ở _PHUONG_PRE — dùng để
# KHÔNG lẫn 'Phường Thanh Thủy' (mới, đô thị) với 'Xã Thanh Thủy' (mới, nông thôn,
# ở TỈNH KHÁC) dù chuan_ten() cắt tiền tố làm chúng trùng chữ. Bug thật đã vấp
# 20/10/2026: SAP 'Phường Thanh Thủy' bị báo mơ hồ với cả 'Xã Thanh Thủy' (Phú
# Thọ) và 'Xã Thanh Thủy' (Hà Giang) — trong khi 2 nơi đó không hề có Phường nào
# tên này, chỉ trùng chữ sau khi cắt tiền tố.
def _chuan_ten_truoc_gach_ngang(manh_goc):
    """Phần TRƯỚC dấu '-' đệm khoảng trắng hai bên (vd 'Dương Đông - Phú Quốc' ->
    'Dương Đông'). CHỈ dùng làm phương án dự phòng khi tra nguyên mảnh thất bại — SAP hay
    nối thêm tên huyện/quận vào cùng mảnh với tên phường qua dấu gạch ngang thay vì tách
    bằng dấu phẩy. Không đụng tới cấp Tỉnh ở nơi khác (tên tỉnh có thể tự chứa gạch ngang
    như 'Bà Rịa - Vũng Tàu', nơi đó vẫn phải khớp nguyên văn)."""
    truoc = re.split(r"\s+-\s+", str(manh_goc), maxsplit=1)[0]
    return chuan_ten(truoc)


_PHUONG_RIENG = re.compile(r"^(ph[uư][ơo]ng|p\.?)\s+", re.IGNORECASE)
_XA_RIENG = re.compile(r"^(x[aã]|x\.)\s+", re.IGNORECASE)
_THITRAN_RIENG = re.compile(r"^(th[iị]\s*tr[aấ]n|tt\.?)\s+", re.IGNORECASE)


def _loai_rieng_phuong(manh_goc):
    """-> "phuong" | "xa" | "thi_tran" | None. Chạy TRƯỚC chuan_ten() như _phan_loai_manh."""
    t_tho = unicodedata.normalize("NFD", str(manh_goc).strip())
    t_tho = "".join(c for c in t_tho if unicodedata.category(c) != "Mn")
    t_tho = t_tho.replace("đ", "d").replace("Đ", "D").lower()
    t = re.sub(r"\s+", " ", t_tho).strip()
    if _PHUONG_RIENG.match(t):
        return "phuong"
    if _XA_RIENG.match(t):
        return "xa"
    if _THITRAN_RIENG.match(t):
        return "thi_tran"
    _, hau_to = _cat_hau_to_anh(t)
    if hau_to:
        return _HAU_TO_ANH_LOAI_RIENG.get(hau_to)
    m = _NHUNG_GIUA.search(t_tho)
    if m:
        return _NHUNG_GIUA_LOAI_RIENG.get(re.sub(r"\s+", "", m.group(1).lower()))
    return None


def _phan_loai_manh(manh_goc):
    """-> (cap, chuan_ten(manh_goc)). cap in {"quan","phuong","tinh","khong_ro"}.

    PHẢI phân loại theo tiền tố TRƯỚC khi gọi chuan_ten() (vốn cắt bỏ tiền tố để so khớp) —
    nếu không 'Phường 11' và 'Quận 11' sẽ trở thành cùng 1 chuỗi '11' sau khi cắt, gây nhận
    nhầm cấp hành chính. Bug thật đã vấp lúc đo thử trên data SAP thật 14/10/2026."""
    manh_strip = str(manh_goc).strip()
    t_tho = unicodedata.normalize("NFD", manh_strip)
    t_tho = "".join(c for c in t_tho if unicodedata.category(c) != "Mn")
    t_tho = t_tho.replace("đ", "d").replace("Đ", "D").lower()
    t = re.sub(r"\s+", " ", t_tho).strip()
    if _PHUONG_PRE.match(t):
        cap = "phuong"
    elif _QUAN_PRE.match(t):
        cap = "quan"
    elif _TINH_PRE.match(t):
        cap = "tinh"
    else:
        _, hau_to = _cat_hau_to_anh(t)
        cap = _HAU_TO_ANH_CAP.get(hau_to, "khong_ro")
        if cap == "khong_ro":
            m = _NHUNG_GIUA.search(t_tho)
            if m:
                return _cap_tu_nhung(m.group(1)), chuan_ten(manh_strip[m.start(1):])
    return cap, chuan_ten(manh_goc)


def _loc_dau_thanh(cands, manh_goc_list, du_lieu):
    """Mơ hồ nhiều quận (không lọc được bằng tỉnh/STM) nhưng chỉ vì chuan_ten() bỏ dấu
    thanh làm 2 tên phường khác nhau trông giống hệt nhau (vd 'Thạnh'/'Thành', xem
    _giu_dau()) -> so lại bằng bản GIỮ dấu thanh, ứng viên nào có tên phường (cũ hoặc
    mới) khớp đúng 1 trong các mảnh gốc thì chọn. Đúng 1 ứng viên khớp -> hết mơ hồ;
    0 hoặc ≥2 ứng viên khớp -> vẫn mơ hồ như cũ (không ép ra kết quả khi còn lưỡng lự)."""
    dau_goc = {_giu_dau(m) for m in manh_goc_list}
    khop = [c for c in cands if du_lieu._phuong_dau.get(c, set()) & dau_goc]
    return khop[0] if len(khop) == 1 else None


_CAP_NGOAC = {"(": ")", "[": "]", "{": "}"}


def _bo_ngoac_bao_quanh(s):
    """Bỏ 1 cặp ngoặc bao TRỌN cả mảnh (vd '(Quận 10)' -> 'Quận 10') — SAP có khi bọc cả
    mảnh trong ngoặc, khiến tiền tố hành chính không còn nằm ở ĐẦU chuỗi (các regex tiền
    tố chỉ nhận ^ hoặc sau khoảng trắng) -> mảnh bị phân loại nhầm thành "khong_ro". Chỉ
    bỏ khi mở/đóng bao hết chuỗi và không có cặp ngoặc lồng/lệch bên trong, không đụng
    ngoặc nằm GIỮA một mảnh bình thường (vd 'Số 5 (gần chợ)'). Ca thật đã vấp 21/10/2026:
    '(Quận 10)'."""
    t = str(s).strip()
    if len(t) >= 2 and t[0] in _CAP_NGOAC and t[-1] == _CAP_NGOAC[t[0]]:
        inner = t[1:-1]
        if t[0] not in inner and _CAP_NGOAC[t[0]] not in inner:
            return inner.strip()
    return t


_NGOAC_GIUA = re.compile(r"[(\[{]([^()\[\]{}]*)[)\]}]")


def _tach_ngoac_giua_manh(m):
    """Mảnh còn ngoặc chú thích DÍNH GIỮA/ĐUÔI (không bọc trọn mảnh) như 'Dĩ An (Tân Đông
    Hiệp Cũ)' hay 'Long Nguyên(Bàu Cát)' → tách phần trong ngoặc ra MẢNH RIÊNG, để tên hành
    chính đứng TRƯỚC ngoặc không bị dính thành blob → phân loại nhầm 'khong_ro' → báo
    'khong_co_quan' oan. Ngoặc BỌC TRỌN cả mảnh ('(Quận 10)') đã do _bo_ngoac_bao_quanh lo
    trước nên tới đây không còn → trả về chính nó. Ca thật khách báo 14/12/2026:
    'Hẻm 29, Đường DT743, Dĩ An (Tân Đông Hiệp Cũ)', '…Long Nguyên(Bàu Cát)'."""
    t = str(m).strip()
    if not _NGOAC_GIUA.search(t):
        return [t]
    trong = _NGOAC_GIUA.findall(t)
    ngoai = _NGOAC_GIUA.sub(" ", t)
    return [p.strip() for p in ([ngoai] + trong) if p.strip()]


_NAY_LA = re.compile(r"(?i)\bnay\s+l[aà]\b")


def _bo_old_truoc_nay_la(dia_chi):
    """Khách ghi 'OLD..., nay là NEW...' (dấu hiệu mô tả rõ sáp nhập 2025) → bỏ các mảnh
    ADMIN UNIT đứng TRƯỚC cụm 'nay là', chỉ giữ NEW. Mảnh không phải admin (số nhà, đường,
    thôn/landmark) giữ nguyên vì không đổi theo sáp nhập. Trong mảnh chứa 'nay là X',
    cắt bỏ cụm 'nay là', giữ X.

    Case thật 05/11/2026: 'Thôn Tiền, Thị trấn Lai Cách, nay la Thôn Tiền, Phường Việt Hòa'
    — không bỏ thì Lai Cách (Huyện Cẩm Giàng cũ) va với Việt Hòa (TP Hải Dương cũ) →
    mơ hồ dù cùng Tỉnh Hải Dương. Khách đã ghi rõ 'nay là' thì tin khách, chỉ nhìn phần NEW.
    """
    def _kd(s):
        t = unicodedata.normalize("NFD", str(s))
        return "".join(c for c in t if unicodedata.category(c) != "Mn").lower()
    manh = [m.strip() for m in str(dia_chi).split(",")]
    idx = next((i for i, m in enumerate(manh) if _NAY_LA.search(_kd(m))), None)
    if idx is None:
        return dia_chi
    truoc = [m for m in manh[:idx] if m and not _la_manh_hanh_chinh(m)]
    cat = _NAY_LA.sub("", manh[idx]).strip(" ,")
    sau = ([cat] if cat else []) + [m for m in manh[idx+1:] if m]
    return ", ".join(m for m in (truoc + sau) if m)


def _quet_duoi_quan(manh_ct_list, du_lieu):
    """Dò tên Quận/Huyện/TP DÍNH ĐUÔI một mảnh mà SAP không tách bằng dấu phẩy và không có
    tiền tố cấp ('Phường/Quận/TP...') — vd 'Số 01 Lê Phụng Hiểu Rạch Giá' (cả cụm thành 1
    blob khong_ro, không khớp bảng quận). Thử các cụm 2..4 TỪ ở CUỐI mỗi mảnh (bản chuan_ten),
    dài-trước-ngắn-sau, dừng ở cụm DÀI NHẤT khớp ten_quan của mảnh đó. Chỉ nhận cụm >=2 từ để
    không biến số nhà/từ đơn ('1', 'gia') thành quận. -> list[(tinh_cu, quan_cu)] dedup.

    CHỈ gọi như phương án CUỐI khi mọi cách khớp chuẩn (nguyên mảnh + theo phường) đều trượt —
    không đổi hành vi ca đang ra đúng. Ca thật khách báo 14/12/2026: 'Số 01 Lê Phụng Hiểu Rạch
    Giá, m' (Rg=Kiên Giang→An Giang) ra khong_co_quan vì 'Rạch Giá' dính liền tên đường."""
    uv = []
    for ct in manh_ct_list:
        tu = ct.split()
        if len(tu) < 2:
            continue
        for n in range(min(4, len(tu)), 1, -1):
            ds = du_lieu.ten_quan.get(" ".join(tu[-n:]))
            if ds:
                for k in ds:
                    if k not in uv:
                        uv.append(k)
                break
    return uv


def suy_dvhc_tu_text(dia_chi_goc, ten_tinh_rg, du_lieu):
    """Suy Tỉnh/Quận/Phường CŨ thuần từ chữ trong địa chỉ SAP — KHÔNG toạ độ, KHÔNG mạng.

    -> dict(tinh_cu, quan_cu, phuong_cu, do_tin, ly_do). `ly_do` rỗng nếu suy được quận;
    "mo_ho" nếu khớp nhiều ứng viên không lọc nổi còn 1; "khong_co_quan" nếu không mảnh nào
    khớp. `tinh_cu` CHỈ lấy từ CHỮ (text) — `ten_tinh_rg` chỉ dùng làm trọng tài phân xử khi
    text có nhiều Quận/Phường trùng tên qua các tỉnh (xem `khop_tinh`), KHÔNG dùng làm
    fallback khi text không ghi tỉnh. Chốt 30/10/2026: text thiếu tỉnh/quận → coi như không
    xác định, để trống + tool báo cảnh báo, không bịa từ Rg (xem CLAUDE.md mục 8).
    """
    _kd = lambda s: "".join(c for c in unicodedata.normalize("NFD", str(s))
                             if unicodedata.category(c) != "Mn").lower()
    # Landmark cố định (KCN...) chốt thẳng ĐVHC cũ, bỏ qua suy chữ — tên khu nằm trên
    # ranh/va chạm tên phường sáp nhập hay làm suy chữ ra mơ hồ (xem DuLieu.landmark_dvhc).
    lm = du_lieu.landmark_dvhc(dia_chi_goc)
    if lm:
        return {"tinh_cu": lm[0], "quan_cu": lm[1], "phuong_cu": lm[2],
                "do_tin": "CAO", "ly_do": ""}
    co_nay_la = bool(_NAY_LA.search(_kd(dia_chi_goc)))
    dia_chi_goc = _bo_old_truoc_nay_la(dia_chi_goc)
    manh = [mm for m in str(dia_chi_goc).split(",") if m.strip()
            for mm in _tach_ngoac_giua_manh(_bo_ngoac_bao_quanh(m))]
    phan = [_phan_loai_manh(m) for m in manh]
    manh_quan = [ct for cap, ct in phan if cap == "quan"]
    manh_phuong = [ct for cap, ct in phan if cap == "phuong"]
    # (ct, loai_rieng, manh_goc) song song với manh_phuong — loai_rieng để tra
    # phuong_moi_co_cap (xem _loai_rieng_phuong()), manh_goc để thử fallback cắt trước
    # dấu gạch ngang khi tra bằng ct thất bại (xem _chuan_ten_truoc_gach_ngang()).
    manh_phuong_loai = [(ct, _loai_rieng_phuong(m), m)
                         for m, (cap, ct) in zip(manh, phan) if cap == "phuong"]
    manh_tinh = [ct for cap, ct in phan if cap == "tinh"]
    manh_khong_ro = [ct for cap, ct in phan if cap == "khong_ro"]
    manh_khong_ro_goc = [(ct, m) for m, (cap, ct) in zip(manh, phan) if cap == "khong_ro"]

    tinh_rg_chuan = chuan_ten(ten_tinh_rg) if ten_tinh_rg else None

    # Text (CHỈ text, không Rg) có ghi rõ ≥1 Tỉnh nào không? Bật thì engine không được
    # chấp nhận ứng viên ở Tỉnh KHÁC Tỉnh text (chặn bug 39013 "Tân Thành, BRVT" →
    # "Tân Thạnh, Long An"). Rg bị cố ý loại khỏi check này: Rg là trọng tài phân xử
    # khi text nhiều Quận trùng tên, không mang semantics "text đã nêu Tỉnh" — trộn
    # vào sẽ block cả case text không nêu tỉnh + Rg không khớp ứng viên nào (test
    # mo_ho_khong_dung_rg_lam_tinh_khi_ung_vien_khac_tinh_sau_loc, 30/10/2026).
    co_tinh_text = bool(manh_tinh) or any(
        ct in du_lieu._tat_ca_tinh_chuan for ct in manh_khong_ro
    )

    def khop_tinh(tinh_cu):
        tc = chuan_ten(tinh_cu)
        if tc in manh_tinh or tc in manh_khong_ro:
            return True
        tm = du_lieu.tinh_moi_cua(tinh_cu)
        tm_chuan = chuan_ten(tm) if tm else None
        if tm_chuan and (tm_chuan in manh_tinh or tm_chuan in manh_khong_ro):
            return True
        if tinh_rg_chuan and (tinh_rg_chuan == tc or tinh_rg_chuan == tm_chuan):
            return True
        return False

    def stm_nhat_quan(cands):
        """Nhiều ứng viên ở cấp CŨ nhưng -> OUTPUT cuối cùng vẫn giống nhau:
        1) Cùng map về 1 tên trên danh mục STM (vd 'Thành phố Cao Lãnh' /
           'Huyện Cao Lãnh' đều còn 1 dòng 'Cao Lãnh' trong danh_muc_stm.csv).
        2) Chỉ đúng 1 ứng viên nằm trong STM, các ứng viên khác đều ngoài STM
           -> chốt ứng viên hợp lệ đó (vd 'Thủ Đức': crosswalk ra 'TP Thủ Đức'
           (ngoài STM) + bơm thêm 'Quận Thủ Đức' (trong STM) -> chốt Quận Thủ
           Đức, vì ứng viên ngoài STM đằng nào cũng bị bước 2 từ chối). Phát
           hiện 09/11/2026 khi mở rộng inject pre-2020 HCM.
        Khác tên STM hoặc nhiều hơn 1 ứng viên hợp lệ -> None, mơ hồ thật."""
        cands = list(cands)
        if len(cands) < 2:
            return None
        ten = [du_lieu.ten_stm(tc, qc) for tc, qc in cands]
        if all(t is not None for t in ten) and len(set(ten)) == 1:
            return cands[0]
        hop_le = [c for c, t in zip(cands, ten) if t is not None]
        if len(hop_le) == 1:
            return hop_le[0]
        return None

    # nguon_cua: (tinh_cu, quan_cu) -> list[str] mảnh text GỐC đã sinh ra ứng viên này.
    # Giữ nguyên thứ tự xuất hiện trong địa chỉ + dedup; dùng để log mơ hồ dễ hiểu
    # ("Thị trấn Lai Cách" → Huyện Cẩm Giàng; "Phường Việt Hòa" → TP Hải Dương).
    nguon_cua = {}
    def _ghi_nguon(k, m):
        ds = nguon_cua.setdefault(k, [])
        if m and m not in ds:
            ds.append(m)

    manh_quan_src = [(ct, m) for m, (cap, ct) in zip(manh, phan) if cap == "quan"]
    manh_khong_ro_src = [(ct, m) for m, (cap, ct) in zip(manh, phan) if cap == "khong_ro"]
    chon = None
    uv = []
    for ct, m in manh_quan_src + manh_khong_ro_src:
        for k in du_lieu.ten_quan.get(ct, []):
            if k not in uv:
                uv.append(k)
            _ghi_nguon(k, m)
    def tinh_mo_ho(uv_tho, loc):
        """Quận mơ hồ (không lọc còn 1) nhưng vẫn có thể BIẾT TỈNH khi:
        1) ứng viên đã lọc theo Rg/text (`loc`) cùng 1 tỉnh -> chắc nhất, có xác nhận;
        2) KHÔNG lọc được ứng viên nào (`loc` rỗng) nhưng toàn bộ ứng viên thô (`uv_tho`,
           trước khi lọc) vốn dĩ đã cùng 1 tỉnh -> tỉnh không hề mơ hồ, chỉ quận mới mơ hồ,
           không cần Rg/text xác nhận gì thêm.
        Hết hai nhánh trên -> trả rỗng (đổi hướng 30/10/2026: bỏ fallback về Rg, text không
        chỉ ra tỉnh thì để trống, không bịa). Vẫn giữ không xoá sạch tỉnh đã biết chỉ vì quận
        mơ hồ (bug 16/10/2026, 45/295 đơn)."""
        tinhs = {k[0] for k in loc}
        if len(tinhs) == 1:
            return next(iter(tinhs))
        tinhs_tho = {k[0] for k in uv_tho}
        if len(tinhs_tho) == 1:
            return next(iter(tinhs_tho))
        return ""

    # Text đã nêu Tỉnh -> loại ứng viên ở Tỉnh khác hẳn trước khi chốt (len==1 cũ
    # không filter dẫn tới bug 39013; đưa filter lên đây áp dụng cho MỌI nhánh).
    if co_tinh_text:
        uv = [k for k in uv if khop_tinh(k[0])]
    if len(uv) == 1:
        chon = uv[0]
    elif len(uv) > 1:
        loc = [k for k in uv if khop_tinh(k[0])]
        if len(loc) == 1:
            chon = loc[0]
        else:
            chon = stm_nhat_quan(loc or uv)
            if chon is None:
                uv_ra = loc or uv
                return {"tinh_cu": tinh_mo_ho(uv, loc), "quan_cu": "", "phuong_cu": "",
                        "do_tin": "THAP", "ly_do": "mo_ho", "ung_vien": uv_ra,
                        "ung_vien_nguon": [(k, nguon_cua.get(k, [])) for k in uv_ra]}

    def _tim_ung_vien_phuong(ct, manh_goc, _chi_moi=co_nay_la):
        """ct -> ứng viên, GỘP cả tên MỚI (phuong_moi) + tên CŨ (phuong_cu_flat), dedup
        giữ thứ tự. Trước đây dùng OR (ưu tiên phuong_moi, chỉ rơi về phuong_cu_flat khi
        rỗng) — gây bug 28/10/2026 với "phường Hòa Phú, Bình Dương" / "Phường Trường Thạnh,
        HCM": phuong_moi có ứng viên ở TỈNH KHÁC (Hà Nội/Đắk Lắk cho Hòa Phú, Cần Thơ/Sóc
        Trăng cho Trường Thạnh), lọc theo tỉnh thật ra rỗng → báo "mơ hồ" mặc dù
        phuong_cu_flat có đúng ứng viên trong tỉnh (Thủ Dầu Một / Thủ Đức). Gộp lại rồi
        để bước lọc tỉnh phía dưới sort out — tỉnh đã biết → bỏ ứng viên tỉnh sai; tỉnh
        chưa biết → đã dựa vào stm_nhat_quan/dau_thanh/mo_ho như cũ. Nếu vẫn rỗng và
        manh_goc có dấu gạch ngang, thử lại với phần TRƯỚC dấu (_chuan_ten_truoc_gach_ngang)."""
        # Có 'nay là' -> khách ghi rõ tên MỚI 2025, KHÔNG được tra phuong_cu_flat
        # (nếu không, tên MỚI ngẫu nhiên trùng tên CŨ ở tỉnh khác → mơ hồ oan). Case
        # thật 05/11/2026: 'Phường Việt Hòa' MỚI (gộp Lai Cách → Cẩm Giàng) trùng tên
        # Phường Việt Hòa CŨ (TP Hải Dương) → mơ hồ dù khách đã ghi 'nay là'.
        if _chi_moi:
            tim = list(du_lieu.phuong_moi.get(ct, []))
        else:
            tim = list(dict.fromkeys(
                du_lieu.phuong_moi.get(ct, []) + du_lieu.phuong_cu_flat.get(ct, [])))
        if not tim:
            alt = _chuan_ten_truoc_gach_ngang(manh_goc)
            if alt and alt != ct:
                if _chi_moi:
                    tim = list(du_lieu.phuong_moi.get(alt, []))
                else:
                    tim = list(dict.fromkeys(
                        du_lieu.phuong_moi.get(alt, []) + du_lieu.phuong_cu_flat.get(alt, [])))
        if not tim:
            # Dự phòng cuối: tra theo dạng rút gọn (đuôi k≈c, bỏ khoảng trắng) — chỉ chạy khi
            # mọi cách tra chính xác đều rỗng nên không làm đổi kết quả các ca đã ra.
            g = _gon(ct)
            tim = list(du_lieu.phuong_moi_gon.get(g, []))
            if not _chi_moi:
                tim = list(dict.fromkeys(tim + du_lieu.phuong_cu_gon.get(g, [])))
        return tim

    if chon is None:
        cand = []
        for ct, loai, m in manh_phuong_loai:
            # Ưu tiên tra ĐÚNG cấp (Phường/Xã/Thị trấn) trước — chỉ rơi về tra gộp
            # chung (level-agnostic, gồm cả tên cũ + fallback gạch ngang) khi không có
            # ứng viên nào cùng cấp, để không mất recall với trường hợp dữ liệu
            # crosswalk thiếu/không rõ cấp.
            cung_cap = du_lieu.phuong_moi_co_cap.get((loai, ct), []) if loai else []
            them = cung_cap if cung_cap else _tim_ung_vien_phuong(ct, m)
            cand += them
            for c in them:
                _ghi_nguon((c[0], c[1]), m)
        for ct, m in manh_khong_ro_goc:
            them = _tim_ung_vien_phuong(ct, m)
            cand += them
            for c in them:
                _ghi_nguon((c[0], c[1]), m)
        bo = {(c[0], c[1]) for c in cand}
        if co_tinh_text:
            bo = {b for b in bo if khop_tinh(b[0])}
        if len(bo) == 1:
            chon = next(iter(bo))
        elif len(bo) > 1:
            loc = {b for b in bo if khop_tinh(b[0])}
            if len(loc) == 1:
                chon = next(iter(loc))
            else:
                chon = stm_nhat_quan(loc or bo)
                if chon is None:
                    manh_phuong_raw = ([m for _, _, m in manh_phuong_loai]
                                        + [m for _, m in manh_khong_ro_goc])
                    chon = _loc_dau_thanh(loc or bo, manh_phuong_raw, du_lieu)
                if chon is None:
                    uv_ra = list(loc or bo)
                    return {"tinh_cu": tinh_mo_ho(bo, loc), "quan_cu": "", "phuong_cu": "",
                            "do_tin": "THAP", "ly_do": "mo_ho", "ung_vien": uv_ra,
                            "ung_vien_nguon": [(k, nguon_cua.get(k, [])) for k in uv_ra]}

    if chon is None and manh_khong_ro:
        # Phương án cuối: tên quận/TP dính đuôi blob địa chỉ, không dấu phẩy/tiền tố tách.
        # Điền luôn Tỉnh theo ứng viên đuôi (tự mang tỉnh CŨ đúng chuẩn STM). Không cần Rg,
        # nhưng nếu đuôi trùng tên ở nhiều tỉnh thì dùng Rg/text làm trọng tài; không phân
        # xử được -> vẫn để trống, không đoán bừa.
        duoi = list(dict.fromkeys(_quet_duoi_quan(manh_khong_ro, du_lieu)))
        if co_tinh_text:
            # Text đã nêu Tỉnh -> không nhận đuôi ở Tỉnh khác (cùng guard bug 39013).
            duoi = [k for k in duoi if khop_tinh(k[0])]
        if len(duoi) > 1:
            loc = [k for k in duoi if khop_tinh(k[0])]
            if len(loc) == 1:
                duoi = loc
        if len(duoi) == 1:
            chon = duoi[0]

    if chon is None:
        return {"tinh_cu": "", "quan_cu": "", "phuong_cu": "",
                "do_tin": "THAP", "ly_do": "khong_co_quan"}

    tinh_cu, quan_cu = chon
    phuong_cu = ""
    ds_phuong = du_lieu.phuong_cu_theo_quan.get(chon, {})
    for ct in manh_phuong:
        if ct in ds_phuong:
            phuong_cu = ds_phuong[ct]
            break

    return {"tinh_cu": tinh_cu, "quan_cu": quan_cu, "phuong_cu": phuong_cu,
            "do_tin": "CAO", "ly_do": ""}


# Mảnh là cấp hành chính khi BẮT ĐẦU bằng một trong các từ này.
# 'Khu Phố' không dính vì 'Phố' != 'Phường'. 'Tỉnh Lộ' bị loại riêng bên dưới.
_CAP = re.compile(
    r"^(phuong|xa|thi tran|quan|huyen|thi xa|thanh pho|tinh|tp|tt|tx|p|q)\s",
    re.IGNORECASE)
# Tên đường bắt đầu bằng từ trông giống cấp hành chính -> KHÔNG cắt.
_KHONG_CAT = re.compile(r"^(tinh lo|quan lo|huyen lo)\s", re.IGNORECASE)


def _la_manh_hanh_chinh(manh):
    t = unicodedata.normalize("NFD", str(manh).strip())
    t = "".join(c for c in t if unicodedata.category(c) != "Mn")
    t = t.replace("đ", "d").replace("Đ", "D").lower()
    t = re.sub(r"\s+", " ", t).strip()
    if _KHONG_CAT.match(t):
        return False
    return bool(_CAP.match(t))


def cat_duoi_hanh_chinh(dia_chi):
    """Bỏ các mảnh cấp hành chính ở CUỐI chuỗi, giữ nguyên phần số nhà + đường."""
    manh = [m.strip() for m in str(dia_chi).split(",")]
    while len(manh) > 1 and _la_manh_hanh_chinh(manh[-1]):
        manh.pop()
    return ", ".join(m for m in manh if m)


def ghep_dia_chi_cu(dia_chi_goc, phuong_cu, quan_cu, tinh_cu):
    """'<số nhà + đường>, <Quận cũ>, <Tỉnh cũ>'. Cấp rỗng thì bỏ qua.

    KHÔNG chèn Phường vào output cuối (chốt 30/10/2026: STM/geocode chỉ cần Quận+Tỉnh
    chuẩn, Phường chèn vào dễ sai do tool suy luận ra tên Phường cũ nhưng SAP có khi
    ghi tên mới hoặc không khớp). Vẫn GIỮ phuong_cu trong tập cắt xen giữa để loại
    mảnh "Phường X" bị dính giữa chuỗi (nếu SAP ghi) — không chèn lại cuối.

    Sau khi cắt từ cuối (cat_duoi_hanh_chinh) còn quét thêm MỘT lần cắt các mảnh có
    prefix hành chính XEN GIỮA — CHỈ cắt khi mảnh (sau chuan_ten) khớp đúng 1 trong
    (phuong_cu, quan_cu, tinh_cu) đã suy ra (double-check trước khi xoá). Phòng case
    SAP ghi "Phường X, Quận Y, Tỉnh Z, ghi chú nội bộ" — ghi chú ở cuối chặn
    cat_duoi_hanh_chinh dừng sớm, nếu không chặn thêm sẽ bị lặp cấp hành chính 2 lần
    trong output. Phát hiện 29/10/2026."""
    sach = cat_duoi_hanh_chinh(dia_chi_goc)
    chon = {chuan_ten(x) for x in (phuong_cu, quan_cu, tinh_cu) if x and x.strip()}
    if chon:
        giu = []
        for m in [x.strip() for x in sach.split(",")]:
            if not m:
                continue
            # CHỈ cắt khi chuan_ten khớp đúng 1 trong (phuong_cu, quan_cu, tinh_cu)
            # đã suy ra — double-check trước khi xoá để không gây false positive.
            # Không check _la_manh_hanh_chinh: mảnh "Hồ Chí Minh" trần không prefix
            # vẫn trùng tên tỉnh cũ và cần cắt. Case có prefix nhưng tên KHÁC cấp cũ
            # đã suy (vd "TP Thủ Đức" xen giữa khi suy ra "Quận 2") thì giữ nguyên,
            # chấp nhận lặp 1 cấp để không rủi ro cắt oan tên công ty/khu.
            if chuan_ten(m) in chon:
                continue
            giu.append(m)
        sach = ", ".join(giu)
    phan = [sach]
    phan += [x.strip() for x in (quan_cu, tinh_cu) if x and x.strip()]
    return ", ".join(p for p in phan if p)


def _chon_ung_vien_bang_geocode(dia_chi_goc, ung_vien, lay_dvhc_cu_tu_geocode):
    """Mơ hồ (nhiều quận trùng tên) không lọc được bằng chữ -> hỏi geocode CHỈ để PHÂN XỬ
    giữa các ứng viên đã suy ra sẵn, không tự ý tin thẳng cấp hành chính geocode trả về
    (đã cấm từ nấc A2 cũ dùng Goong, 7,3% sai hết dù gắn CAO — xem CLAUDE.md). Geocode chỉ
    được chấp nhận khi khớp ĐÚNG 1 trong các ứng viên; khớp ứng viên lạ hoặc không khớp cái
    nào -> bỏ qua, giữ nguyên mơ hồ. `lay_dvhc_cu_tu_geocode` không hàm nào được ném
    exception (tiêm được cho test / None để tắt tính năng)."""
    if not ung_vien or lay_dvhc_cu_tu_geocode is None:
        return None
    kq = lay_dvhc_cu_tu_geocode(dia_chi_goc)
    if not kq:
        return None
    tc, qc = chuan_ten(kq[0]), chuan_ten(kq[1])
    khop = [u for u in ung_vien if chuan_ten(u[0]) == tc and chuan_ten(u[1]) == qc]
    return khop[0] if len(khop) == 1 else None


def tra_dia_chi(dia_chi_goc, ten_tinh_rg, du_lieu, lay_dvhc_cu_tu_geocode=None):
    """Cửa duy nhất cho dung_bang.py. -> dict(N, O, P, do_tin, ly_do).

    `ly_do`: "" (suy được quận) | "mo_ho" | "khong_co_quan" | "khong_hop_le_stm".
    `lay_dvhc_cu_tu_geocode`: hàm injectable `dia_chi -> (tinh_cu, quan_cu) | None` (xem
    trackasia_api.dvhc_cu) — CHỈ gọi khi suy chữ ra "mo_ho" và có ứng viên, dùng để phân xử
    (không dùng để tự suy từ đầu). None (mặc định) = tắt hẳn, hành vi y như trước.
    """
    if not str(dia_chi_goc).strip():
        return {"N": "", "O": "", "P": "", "do_tin": "THAP", "ly_do": "khong_co_quan"}

    s = suy_dvhc_tu_text(dia_chi_goc, ten_tinh_rg, du_lieu)
    if s["ly_do"] == "mo_ho":
        chon = _chon_ung_vien_bang_geocode(
            dia_chi_goc, s.get("ung_vien"), lay_dvhc_cu_tu_geocode)
        if chon is not None:
            s = {"tinh_cu": chon[0], "quan_cu": chon[1], "phuong_cu": "",
                 "do_tin": "CAO", "ly_do": ""}
    tinh_hien_thi = du_lieu.ten_stm_tinh(s["tinh_cu"]) or s["tinh_cu"]
    if s["ly_do"]:
        kq = {"N": "", "O": tinh_hien_thi, "P": "", "do_tin": s["do_tin"], "ly_do": s["ly_do"]}
        if s["ly_do"] == "mo_ho" and s.get("ung_vien"):
            kq["ung_vien"] = s["ung_vien"]
            if s.get("ung_vien_nguon"):
                kq["ung_vien_nguon"] = s["ung_vien_nguon"]
        return kq

    ten = du_lieu.ten_stm(s["tinh_cu"], s["quan_cu"])
    if ten is None:
        return {"N": "", "O": tinh_hien_thi, "P": "", "do_tin": "THAP",
                "ly_do": "khong_hop_le_stm",
                "tinh_tho": s["tinh_cu"], "quan_tho": s["quan_cu"]}
    tinh_stm, quan_stm = ten
    # TP Thủ Đức (HCM, hợp 2020 từ Q2+Q9+Thủ Đức) — STM vẫn giữ cả 3 quận cũ. Nếu
    # phường thuộc Q2/Q9 pre-2020, ghi đè quận về đúng Q2/Q9 để STM không báo lệch
    # tọa độ.
    if tinh_stm == "Hồ Chí Minh" and quan_stm == "Quận Thủ Đức":
        q = _refine_hcm_thuduc(s.get("phuong_cu", ""), dia_chi_goc, du_lieu)
        if q:
            quan_stm = q
    N = ghep_dia_chi_cu(dia_chi_goc, s["phuong_cu"], quan_stm, tinh_stm)
    return {"N": N, "O": tinh_stm, "P": quan_stm, "do_tin": "CAO", "ly_do": ""}


def _refine_hcm_thuduc(phuong_cu, dia_chi_goc, du_lieu):
    """Phường thuộc Q2/Q9/Thủ Đức pre-2020 -> trả quận pre-2020 đúng chính tả danh
    mục STM. Thử theo phuong_cu đã suy; nếu rỗng/không tra được thì parse mảnh của
    địa chỉ gốc tìm phường. Không ra -> None (giữ Quận Thủ Đức mặc định)."""
    q = du_lieu.quan_pre2020_hcm(phuong_cu)
    if q:
        return q
    for m_goc in [_bo_ngoac_bao_quanh(x) for x in str(dia_chi_goc).split(",") if x.strip()]:
        cap, ct = _phan_loai_manh(m_goc)
        if cap == "phuong":
            q = du_lieu.quan_pre2020_hcm(ct)
            if q:
                return q
    return None
