# scripts/tool/dung_bang.py
# -*- coding: utf-8 -*-
"""Logic nghiệp vụ: 4 bảng SAP -> danh sách dòng của file upload.

Module này KHÔNG đọc file và KHÔNG ghi file — chỉ nhận list[dict] và trả
list[dict]. Nhờ vậy test được toàn bộ nghiệp vụ bằng dữ liệu bịa nhỏ gọn.

Sơ đồ dựng:
    DO (dedupe theo Delivery)     <- quyết định ĐƠN NÀO được upload
      └─ join Item theo Delivery  <- quyết định MỖI ĐƠN RA MẤY DÒNG
           └─ join UOM theo Mã đơn hàng  <- lấy Mã Ship to
"""
import datetime
import re

from .chuan_hoa import ghep_dia_chi, ten_ship_to, thong_tin_nguoi_nhan
from .dia_chi_cu import chuan_ten

COT_TRONG = ["F", "H", "R"]
NGUOI_THANH_TOAN_VAN_CHUYEN_MAC_DINH = "Người giao hàng"
MA_HINH_THUC_THANH_TOAN_MAC_DINH = "Congno"


def _mo_ta_mo_ho(dc):
    """Format log mơ hồ theo kiểu "mảnh text gốc → Quận cũ", nhóm theo tỉnh.

    Có `ung_vien_nguon` -> dùng để chỉ rõ chữ nào trong địa chỉ ra Quận nào:
        'Thị trấn Lai Cách' → Huyện Cẩm Giàng; 'Phường Việt Hòa' → Thành phố Hải Dương (cùng Tỉnh Hải Dương)
    Không có nguồn (fallback cũ) -> chỉ liệt kê ứng viên như trước nhưng không lặp tỉnh:
        Huyện Cẩm Giàng hoặc Thành phố Hải Dương (cùng Tỉnh Hải Dương)
    """
    nguon = dc.get("ung_vien_nguon") or []
    uv = dc.get("ung_vien") or [(k, []) for k, _ in nguon] or []
    if not uv:
        return "không rõ"
    # Nhóm theo tỉnh để nếu cùng tỉnh thì nói "cùng Tỉnh X" 1 lần ở cuối.
    tinh_set = {k[0] for k in (uv if not nguon else [k for k, _ in nguon])}
    cung_tinh = len(tinh_set) == 1
    hau_to_tinh = f" (cùng {next(iter(tinh_set))})" if cung_tinh else ""

    if nguon:
        # Tất cả ứng viên cùng ra TỪ 1 MẢNH text duy nhất (vd Phường MỚI 2025 gộp từ
        # nhiều Quận CŨ) -> format gọn hơn, không lặp tên mảnh: "'Phường Việt Hòa'
        # ứng với nhiều Quận cũ: TP Hải Dương, Huyện Cẩm Giàng (cùng Tỉnh Hải Dương)".
        manh_moi = [next((m for m in ds_m if m), None) for _, ds_m in nguon]
        if manh_moi and all(m == manh_moi[0] for m in manh_moi) and manh_moi[0]:
            dsq = [q if cung_tinh else f"{q} ({t})" for (t, q), _ in nguon]
            return (f"'{manh_moi[0]}' ứng với nhiều Quận cũ: "
                    + ", ".join(dsq) + hau_to_tinh)
        phan = []
        for (t, q), ds_m in nguon:
            manh = next((m for m in ds_m if m), None)
            quan_hien = q if cung_tinh else f"{q} ({t})"
            phan.append(f"'{manh}' → {quan_hien}" if manh else quan_hien)
        return "; ".join(phan) + hau_to_tinh

    phan = [k[1] if cung_tinh else f"{k[1]} ({k[0]})" for k in uv]
    return " hoặc ".join(phan) + hau_to_tinh

# Cặp (Mã điểm lấy hàng, Mã Ship to) coi là chuyển kho nội bộ, không phải giao khách.
KHO_NOI_BO = {"VN10", "VN20"}

# Từ kho VN10 giao tới các tỉnh miền Bắc này -> Loại vận chuyển "Kethopchuyenkho" (02/12/2026),
# còn lại "Ghepxe". So sánh qua chuan_ten nên không phân biệt hoa/thường, dấu cũ/mới, tiền tố.
LOAI_VC_MAC_DINH = "Ghepxe"
LOAI_VC_KET_HOP_CHUYEN_KHO = "Kethopchuyenkho"
KHO_KET_HOP_CHUYEN_KHO = "VN10"
TINH_KET_HOP_CHUYEN_KHO = {chuan_ten(t) for t in (
    "Bắc Giang", "Bắc Kạn", "Bắc Ninh", "Cao Bằng", "Điện Biên", "Hà Giang", "Hà Nam", "Hà Nội",
    "Hà Tĩnh", "Hải Dương", "Hải Phòng", "Hòa Bình", "Hưng Yên", "Lai Châu", "Lạng Sơn", "Lào Cai",
    "Nam Định", "Nghệ An", "Ninh Bình", "Phú Thọ", "Quảng Bình", "Quảng Ninh", "Sơn La",
    "Thái Bình", "Thái Nguyên", "Thanh Hóa", "Tuyên Quang", "Vĩnh Phúc", "Yên Bái")}

# Chỉ upload đơn có Mã đơn hàng STM bắt đầu bằng 311 (yêu cầu 03/12/2026). Đơn khác —
# nhóm DECO (mã 8 số), mã trống... — bị bỏ qua, không cảnh báo.
TIEN_TO_MA_DON_STM = "311"

# Lý do bỏ qua khi đơn không nằm trong cột S/H của file PLAN (file thứ 5 tuỳ chọn).
LY_DO_NGOAI_SH = "Không có trong cột S/H của PLAN"

# Địa chỉ nước ngoài: SAP có cột Ctr (mã quốc gia) khác VN, hoặc địa chỉ viết bằng chữ không
# phải Latin (Hán/Nhật/Hàn/Thái/Nga/Ả Rập...). Địa chỉ tiếng Anh không dấu của VN (vd
# "Dong Nai province", Language=EN nhưng Ctr=VN) vẫn là địa chỉ VN -> không bị loại.
MA_QUOC_GIA_VN = "VN"
_CHU_NGOAI_LATIN = re.compile(
    r"[\u0370-\u052F\u0590-\u06FF\u0E00-\u0E7F\u1100-\u11FF"
    r"\u3040-\u30FF\u3400-\u4DBF\u4E00-\u9FFF\uAC00-\uD7AF]")
# Tên nước ngoài viết bằng tiếng Anh trong địa chỉ. Cố ý KHÔNG có "Lao"/"Thai" đứng riêng vì
# trùng "Lao Cai", "Thai Binh", "Thai Nguyen" (địa chỉ VN không dấu); cũng bỏ tên viết tắt
# UK/USA/UAE/America vì hay là tên công ty VN ("Vp công ty UK" ở Cát Lái, 03/12/2026).
_TEN_NUOC_NGOAI = re.compile(
    r"\b(china|hong\s*kong|macau|taiwan|japan|korea|thailand|singapore|malaysia|indonesia|"
    r"philippines|cambodia|laos|lao\s+pdr|myanmar|india|pakistan|bangladesh|dubai|"
    r"united\s+arab\s+emirates|saudi\s+arabia|united\s+states|canada|"
    r"mexico|brazil|united\s+kingdom|england|germany|france|italy|spain|netherlands|"
    r"belgium|switzerland|sweden|poland|russia|turkey|australia|new\s+zealand)\b",
    re.IGNORECASE)
# Địa chỉ nhắc "Việt Nam" (vd "KCN Việt Nam - Singapore", "VSIP") là địa chỉ VN dù có tên nước
# ngoài -> không xét tên nước ngoài (bug thật gặp trên data SAP 03/12/2026).
_NHAC_VIET_NAM = re.compile(r"vi[eệ]t\s*nam|vsip", re.IGNORECASE)


def la_dia_chi_nuoc_ngoai(d, dia_chi):
    """d: dòng DO. True nếu Ctr có và khác VN, địa chỉ chứa chữ ngoài Latin, hoặc có tên nước ngoài tiếng Anh."""
    ctr = str(d.get("Ctr", "")).strip().upper()
    if ctr and ctr != MA_QUOC_GIA_VN:
        return True
    if _CHU_NGOAI_LATIN.search(dia_chi):
        return True
    return bool(_TEN_NUOC_NGOAI.search(dia_chi) and not _NHAC_VIET_NAM.search(dia_chi))


# Mã hàng là phí (vận chuyển/lắp đặt/phạt hợp đồng...), không phải hàng hóa thật
# -> loại bỏ khỏi file upload, không cảnh báo. Khách chốt danh sách 20/10/2026.
MA_HANG_PHI = {
    "999.11.001", "999.11.009", "999.11.064", "999.11.310", "999.11.311", "999.11.313",
    "999.11.314", "999.11.315", "999.11.316", "999.11.317", "999.11.319", "999.11.321",
    "999.11.322", "999.11.323", "999.11.324", "999.11.327", "999.11.328", "999.11.329",
    "999.11.330", "999.11.332", "999.11.333", "999.11.335", "999.11.338", "999.11.345",
    "999.11.346", "999.11.348", "999.11.349", "999.11.369", "999.11.370", "999.11.371",
    "999.11.372", "999.11.373", "999.11.374", "999.11.376", "999.11.377", "999.11.378",
    "999.11.379", "999.11.380", "999.11.382", "999.11.386", "999.11.400", "999.11.410",
    "999.11.411", "999.11.417", "999.11.418", "999.11.419", "999.11.420", "999.11.421",
    "999.11.422", "999.11.423", "999.11.424", "999.11.425", "999.11.426", "999.11.428",
    "999.11.429", "999.11.430", "999.11.431", "999.11.432",
}


def dung_bang(do_ten_cot, do_dong, item_dong, so_dong, uom_dong, cfg, bang_tinh, tra_dc,
              bo_qua=None, da_upload=None, giu_lai=None):
    """-> (dong, canh_bao)

    bo_qua: list tuỳ chọn, hàm append {"odo", "ma_don", "ly_do"} cho mỗi ODO bị bỏ qua (mã đơn không
            bắt đầu 311 / địa chỉ nước ngoài) để nơi gọi in log.

    giu_lai: set tuỳ chọn các mã đơn 311 được phép giữ (lấy từ cột S/H của file PLAN).
             None = không lọc. ma_don ngoài set -> bỏ qua với lý do LY_DO_NGOAI_SH.

    tra_dc: hàm (dia_chi_goc, ten_tinh_rg) -> dict(N, O, P, do_tin, ly_do) — xem
            scripts/tool/dia_chi_cu.py:tra_dia_chi(), cửa duy nhất để suy Tỉnh/Quận/Phường
            CŨ từ chữ. Bắt buộc truyền (không còn nhánh "cách cũ" dùng tach_quan()).
    """
    canh_bao = []

    # Cột A của DO.XLSX có tên dài bất thường ('ExterLieferung nAngel.IstWA Dat  VB')
    # và SAP có thể đổi -> đọc theo INDEX 0 cho chắc.
    ten_cot_ma_don = do_ten_cot[0]

    do_theo_odo = {}
    for d in do_dong:                       # DO.XLSX có 353 dòng trùng lặp hoàn toàn
        odo = str(d.get("Delivery", "")).strip()
        if odo and odo not in do_theo_odo:
            do_theo_odo[odo] = d

    ship_to = {}
    for u in uom_dong:
        ma = str(u.get("Shipment number", "")).strip()
        if ma:
            ship_to.setdefault(ma, str(u.get("Ship-To", "")).strip())

    # Ngày gửi y/c (cột D) luôn = ngày chạy tool; không còn lấy SO."Planned Pick Date"
    # (user chốt 18/12/2026). Tính 1 lần, dùng cho mọi dòng.
    hom_nay = datetime.datetime.combine(datetime.date.today(), datetime.time())

    gio_xuat = {}
    for s in so_dong:
        odo = str(s.get("ERP Document", "")).strip()
        if not odo:
            continue
        g = s.get("Actual Time of Goods Issue")
        if odo not in gio_xuat and isinstance(g, datetime.time):
            gio_xuat[odo] = g

    dong, da_bao, da_bo_qua = [], set(), set()

    def bo_qua_odo(odo, ma_don, ly_do):
        if bo_qua is not None and odo not in da_bo_qua:
            bo_qua.append({"odo": odo, "ma_don": ma_don, "ly_do": ly_do})
        da_bo_qua.add(odo)

    def bao(odo, loai, chi_tiet=""):
        if (odo, loai) in da_bao:
            return
        da_bao.add((odo, loai))
        canh_bao.append({"ma_odo": odo, "loai": loai, "chi_tiet": chi_tiet})

    for it in item_dong:
        odo = str(it.get("Delivery", "")).strip()
        d = do_theo_odo.get(odo)
        if d is None:
            continue                        # ngoài phạm vi driver — bỏ, không cảnh báo

        if str(it.get("Material", "")).strip() in MA_HANG_PHI:
            continue                        # mã phí, không phải hàng hóa — bỏ, không cảnh báo

        ma_don = str(d.get(ten_cot_ma_don, "")).strip()
        if not ma_don.startswith(TIEN_TO_MA_DON_STM):
            bo_qua_odo(odo, ma_don,
                       f"Mã đơn hàng '{ma_don}' không bắt đầu bằng {TIEN_TO_MA_DON_STM}")
            continue

        if giu_lai is not None and ma_don not in giu_lai:
            bo_qua_odo(odo, ma_don, LY_DO_NGOAI_SH)
            continue

        if da_upload and ma_don in da_upload:
            bo_qua_odo(odo, ma_don, "Đã upload ở lần trước")
            continue

        dia_chi = ghep_dia_chi(d, cfg.cot_dia_chi, cfg.cum_tu)
        if la_dia_chi_nuoc_ngoai(d, dia_chi):
            bo_qua_odo(odo, ma_don, "Địa chỉ nước ngoài / tiếng nước ngoài")
            continue

        # Số lượng <= 0: loại hẳn line khỏi file upload, không cảnh báo (user chốt 14/12/2026,
        # đổi hướng so với cách cũ tô vàng cột G + báo "Số lượng ≤ 0"). Loại ở mức LINE
        # (ODO × Material), đơn vẫn còn các line khác > 0.
        sl = it.get("Delivery quantity", "")
        if isinstance(sl, (int, float)) and sl <= 0:
            continue

        thieu, ly_do_dong, chi_tiet_dong = [], [], {}

        def danh_dau(loai, cot_moi, chi_tiet=""):
            bao(odo, loai, chi_tiet)
            for c in cot_moi:
                if c not in thieu:
                    thieu.append(c)
            if loai not in ly_do_dong:
                ly_do_dong.append(loai)
                if chi_tiet:
                    chi_tiet_dong[loai] = chi_tiet

        # Thiếu Mã đặt hàng (Reference Document) không cảnh báo - khách xác nhận
        # 21/10/2026 không cần báo, khác với Mã đơn hàng vẫn giữ cảnh báo.
        ma_dat = str(it.get("Reference Document", "")).strip()

        # Thiếu Mã Sold to / Ship to: cảnh báo để khách biết dòng nào SAP không có sẵn mã.
        # STM (TMS-15494) tự khớp địa chỉ gần đúng + đề xuất tạo điểm mới trong popup "Danh
        # sách điểm giao" lúc upload — nhưng khách vẫn muốn thấy cờ vàng để soát chủ động,
        # và tự điền tay được nếu biết mã; Bước 2 sẽ tự xoá cảnh báo khi ô đã được điền.
        ma_sold = str(d.get("Sold-to pt", "")).strip()
        if not ma_sold:
            danh_dau("Thiếu Mã Sold to", ["K"],
                      "SAP không có Sold-to pt cho delivery này")
        l = ship_to.get(ma_don, "")
        if not l:
            danh_dau("Thiếu Mã Ship to", ["L"],
                      "SAP không có Ship-To cho mã đơn này (thường gặp nhóm DECO)")

        # Ngày gửi y/c (D) luôn = ngày chạy tool; ETD (T) = ngày đó + etd_cong_gio (user chốt
        # 18/12/2026, đổi hướng so với lấy SO."Planned Pick Date"). D/T luôn có nên BỎ cảnh báo
        # "Thiếu ngày gửi / ETD".
        cot_d = hom_nay
        cot_t = hom_nay + datetime.timedelta(hours=cfg.etd_cong_gio)
        cot_u = ""   # ETA khong con dung - chot 14/10/2026

        rg = str(d.get("Rg", "")).strip()
        ten_tinh_rg, tin_cay_rg = bang_tinh.get(rg, ("", ""))

        dia_chi_goc = dia_chi

        dc = tra_dc(dia_chi, ten_tinh_rg)
        ten_tinh, quan = dc["O"], dc["P"]
        # Địa chỉ không suy ra được Tỉnh mà SAP có mã vùng Rg -> điền Tỉnh từ Rg, không tô
        # vàng (user chốt 03/12/2026, đổi hướng so với 30/10: trước đây để trống + cảnh báo).
        # Rg theo ĐVHC 2025 nên có thể lệch tỉnh cũ ~20% — user chấp nhận rủi ro này.
        if not ten_tinh and ten_tinh_rg:
            ten_tinh = ten_tinh_rg
        if dc["N"]:
            dia_chi = dc["N"]

        if not quan:
            if dc["ly_do"] == "mo_ho":
                mo_ta = _mo_ta_mo_ho(dc)
                danh_dau("Có nhiều Quận/Huyện cũ ứng với địa chỉ này", ["N", "P"],
                          f"{mo_ta} — chọn 1 tên, gõ vào cột Quận rồi bấm Bước 2")
            elif dc["ly_do"] == "khong_hop_le_stm":
                danh_dau("Quận không có trong danh sách STM chấp nhận", ["N", "P"],
                          f"Suy ra '{dc.get('quan_tho', '')}' ({dc.get('tinh_tho', '')}) "
                          f"nhưng STM không có tên này, cần tự tra đúng tên")
            else:
                danh_dau("Không xác định được Quận/Huyện", ["N", "P"],
                          f"Địa chỉ SAP không có chữ khớp được quận/phường nào, cần điền tay")

        if not ten_tinh:
            danh_dau("Không xác định được Tỉnh", ["O"],
                      "Địa chỉ SAP không ghi tên tỉnh, cần điền tay")
        elif tin_cay_rg == "thap" and dc["do_tin"] != "CAO":
            danh_dau("Tỉnh độ tin cậy thấp", ["O"], f"Tool đoán {ten_tinh}, cần soát lại")
        # Mã vùng Rg không khớp Tỉnh suy từ địa chỉ: KHÔNG cảnh báo nữa (bỏ 03/12/2026).
        # Output vẫn lấy Tỉnh theo địa chỉ; Rg chỉ còn làm trọng tài trong tra_dc.

        ngay_ban = d.get("Ac.GI date")
        if isinstance(ngay_ban, datetime.datetime):
            g = gio_xuat.get(odo)
            cot_w = ngay_ban.replace(hour=g.hour, minute=g.minute, second=g.second) if g else ngay_ban
        else:
            cot_w = ""

        j = str(it.get("Plant", "")).strip()
        loai_vc = (LOAI_VC_KET_HOP_CHUYEN_KHO
                   if j == KHO_KET_HOP_CHUYEN_KHO
                   and chuan_ten(ten_tinh) in TINH_KET_HOP_CHUYEN_KHO
                   else LOAI_VC_MAC_DINH)
        loai_dich_vu = "Chuyển kho" if {j, l} == KHO_NOI_BO else "Giao hàng"

        r = {
            "A": odo, "B": ma_don, "C": ma_dat,
            "D": cot_d, "E": str(it.get("Material", "")).strip(), "G": sl,
            "I": str(it.get("Storage Location", "")).strip(), "J": j,
            "K": ma_sold, "L": l,
            "M": ten_ship_to(d.get("Name", ""), d.get("Name 2", "")),
            "N": dia_chi, "O": ten_tinh, "P": quan,
            "Q": MA_HINH_THUC_THANH_TOAN_MAC_DINH,
            "S": NGUOI_THANH_TOAN_VAN_CHUYEN_MAC_DINH,
            "T": cot_t, "U": cot_u, "V": str(d.get("Handling Unit", "")).strip(), "W": cot_w,
            "X": loai_vc, "Y": loai_dich_vu,
            "AA": thong_tin_nguoi_nhan(d, cfg.cot_dia_chi, cfg.cum_tu),
            "_thieu": thieu, "_ly_do": ly_do_dong, "_chi_tiet": chi_tiet_dong,
            "_dia_chi_goc": dia_chi_goc,
        }
        for c in COT_TRONG:
            r[c] = ""
        dong.append(r)

    return dong, canh_bao
