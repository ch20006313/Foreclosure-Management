import gc
import io
import re
import threading
import time
import unicodedata
import uuid
import fitz  # PyMuPDF
import xlwt
from flask import Flask, jsonify, render_template_string, request, send_file

# 嘗試載入 openpyxl（若已安裝則同時支援匯出 .xlsx，便於前端 ExcelJS/SheetJS 匯入）
try:
    import openpyxl
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    OPENPYXL_AVAILABLE = True
except ImportError:
    OPENPYXL_AVAILABLE = False

# 嘗試載入影像前處理套件（解決手機 JPG 旋轉、PNG 透明底與低解析度模糊）
try:
    from PIL import Image, ImageEnhance, ImageOps
    PIL_AVAILABLE = True
except ImportError:
    PIL_AVAILABLE = False

# 嘗試載入本機離線 OCR 引擎（全程不連網）
OCR_ERROR_MSG = ""
try:
    from rapidocr_onnxruntime import RapidOCR
    OCR_ENGINE = RapidOCR()
    OCR_AVAILABLE = True
except Exception as exc:
    OCR_ENGINE = None
    OCR_AVAILABLE = False
    OCR_ERROR_MSG = str(exc)

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 200 * 1024 * 1024  # 上限 200MB

# 純記憶體儲存區（絕不寫入硬碟）
MEMORY_STORE = {}
OCR_DEBUG_STORE = {}
TASKS_STORE = {}
STATE_LOCK = threading.Lock()

ALLOWED_PDF_EXTS = (".pdf",)
ALLOWED_IMG_EXTS = (".jpg", ".jpeg", ".png")

# 嚴格對應「法拍管理系統」新增案件表單之 25 個匯出欄位
TARGET_FIELDS = [
    ("year", "年度"),
    ("month", "月份"),
    ("receipt_no", "收文號"),
    ("division", "股別"),
    ("case_no", "來文函號"),
    ("full_case_no", "完整法院來文函號"),
    ("region", "地區"),
    ("court_jurisdiction", "法院轄區"),
    ("appraisal_unit", "估價單位"),
    ("issue_date", "發文日期"),
    ("payment_date", "繳費日期"),
    ("due_date", "應出案日"),
    ("inspection_date", "會勘日期"),
    ("inspection_time", "會勘時間"),
    ("creditor", "債權人"),
    ("creditor_phone", "電話"),
    ("creditor_agent", "代理人"),
    ("debtor", "債務人"),
    ("land_section", "地段"),
    ("land_no", "地號"),
    ("land_share", "土地持分"),
    ("doorplate", "門牌"),
    ("building_no", "建號"),
    ("building_share", "建物持分"),
    ("other_note", "其他"),
]

# 臺灣 22 縣市（供附表語意校正）
TAIWAN_COUNTIES = (
    "臺北市", "台北市", "新北市", "桃園市", "臺中市", "台中市", "臺南市", "台南市",
    "高雄市", "基隆市", "新竹市", "嘉義市", "新竹縣", "苗栗縣", "彰化縣", "南投縣",
    "雲林縣", "嘉義縣", "屏東縣", "宜蘭縣", "花蓮縣", "臺東縣", "台東縣", "澎湖縣",
    "金門縣", "連江縣"
)

COLON_FLEX = r"[\s：:;；\.．]*"


def _natural_sort_key(filename: str):
    parts = re.split(r"(\d+)", (filename or "").lower())
    return [int(p) if p.isdigit() else p for p in parts]


def _normalize_line(text: str) -> str:
    if not text:
        return ""
    text = text.replace("\u3000", "  ").replace("\t", "  ")
    return text.strip()


def _has_garbled_char(text: str) -> bool:
    if not text:
        return False
    return bool(re.search(r"[\ue000-\uf8ff\ufffd□■]", text))


def _preprocess_image_for_ocr(img_bytes: bytes) -> tuple:
    """純記憶體影像前處理：EXIF 轉正、PNG 透明補白底、適度放大與對比強化"""
    if not PIL_AVAILABLE:
        return img_bytes, 0
    try:
        with Image.open(io.BytesIO(img_bytes)) as img:
            img = ImageOps.exif_transpose(img)
            if img.mode in ("RGBA", "LA") or (img.mode == "P" and "transparency" in img.info):
                rgba = img.convert("RGBA")
                white_bg = Image.new("RGBA", rgba.size, (255, 255, 255, 255))
                img = Image.alpha_composite(white_bg, rgba).convert("RGB")
            elif img.mode != "RGB":
                img = img.convert("RGB")

            w, h = img.size
            short_side = min(w, h)
            long_side = max(w, h)
            if short_side < 1300 and long_side * 2 <= 3200:
                resample_filter = getattr(Image, "Resampling", Image).LANCZOS
                img = img.resize((w * 2, h * 2), resample_filter)
                w, h = img.size

            img = ImageEnhance.Contrast(img).enhance(1.3)
            img = ImageEnhance.Sharpness(img).enhance(1.2)

            out_buf = io.BytesIO()
            img.save(out_buf, format="PNG")
            return out_buf.getvalue(), w
    except Exception:
        return img_bytes, 0


def _items_to_lines(items: list) -> list:
    """將附帶座標的文字區塊依 Y 軸群組為橫列，並依 X 軸間距還原文字行"""
    if not items:
        return []
    sorted_items = sorted(items, key=lambda d: (d["y_mid"], d["x_min"]))
    grouped_rows = []
    for item in sorted_items:
        if not grouped_rows:
            grouped_rows.append([item])
            continue
        last_row = grouped_rows[-1]
        avg_y = sum(x["y_mid"] for x in last_row) / len(last_row)
        tol = max(12.0, item["height"] * 0.72)
        if abs(item["y_mid"] - avg_y) <= tol:
            last_row.append(item)
        else:
            grouped_rows.append([item])

    lines = []
    for row in grouped_rows:
        row.sort(key=lambda d: d["x_min"])
        parts = []
        for idx, item in enumerate(row):
            if idx > 0:
                gap = item["x_min"] - row[idx - 1]["x_max"]
                parts.append("    " if gap > item["height"] * 1.15 else " ")
            parts.append(item["text"])
        norm = _normalize_line("".join(parts))
        if norm:
            lines.append(norm)
    return lines


def _ocr_image_bytes_to_items(img_bytes: bytes) -> list:
    """本機離線 OCR，回傳附帶座標之文字區塊清單"""
    if not OCR_AVAILABLE or OCR_ENGINE is None:
        return []
    processed_bytes, _w = _preprocess_image_for_ocr(img_bytes)
    try:
        result, _ = OCR_ENGINE(processed_bytes)
    finally:
        if processed_bytes is not img_bytes:
            del processed_bytes

    if not result:
        return []

    items = []
    for box, text, _score in result:
        txt = (text or "").strip()
        if not txt:
            continue
        xs = [pt[0] for pt in box]
        ys = [pt[1] for pt in box]
        items.append({
            "x_min": min(xs),
            "x_max": max(xs),
            "x_mid": (min(xs) + max(xs)) / 2.0,
            "y_min": min(ys),
            "y_max": max(ys),
            "y_mid": (min(ys) + max(ys)) / 2.0,
            "height": max(10.0, max(ys) - min(ys)),
            "text": txt,
        })
    return items


def _page_words_to_items(page) -> list:
    """將文字型 PDF 頁面轉為與 OCR 相同格式的座標區塊清單"""
    words = page.get_text("words")
    items = []
    for w in words:
        x0, y0, x1, y1, txt = w[0], w[1], w[2], w[3], (w[4] or "").strip()
        if not txt:
            continue
        items.append({
            "x_min": x0,
            "x_max": x1,
            "x_mid": (x0 + x1) / 2.0,
            "y_min": y0,
            "y_max": y1,
            "y_mid": (y0 + y1) / 2.0,
            "height": max(8.0, y1 - y0),
            "text": txt,
        })
    return items


def _ocr_page_to_items(page, dpi: int = 220) -> list:
    if not OCR_AVAILABLE or OCR_ENGINE is None:
        return []
    pix = page.get_pixmap(dpi=dpi)
    img_bytes = pix.tobytes("png")
    del pix
    try:
        return _ocr_image_bytes_to_items(img_bytes)
    finally:
        del img_bytes


def _format_roc_date(roc_year: str, month: str, day: str, western_date: bool = True) -> str:
    """民國年月日轉西元 YYYY-MM-DD（供法拍系統 <input type='date'> 直接匯入）或民國 YYY/MM/DD"""
    try:
        y = int(unicodedata.normalize("NFKC", roc_year))
        m = int(unicodedata.normalize("NFKC", month))
        d = int(unicodedata.normalize("NFKC", day))
        if not (1 <= m <= 12 and 1 <= d <= 31):
            return ""
        if western_date:
            w_year = y + 1911 if y < 1911 else y
            return f"{w_year:04d}-{m:02d}-{d:02d}"
        r_year = y - 1911 if y >= 1911 else y
        return f"{r_year}/{m:02d}/{d:02d}"
    except Exception:
        return ""


def _format_share(raw_val: str) -> str:
    """
    格式化土地／建物持分（純文字重組，絕不自動相除或約分）：
    - 144分之1 -> 1/144
    - ******3600分之90****** -> 90/3600
    - 全部 / 1分之1 -> 全
    """
    if not raw_val:
        return ""
    s = unicodedata.normalize("NFKC", raw_val)
    s = s.replace("*", "").replace("＊", "").replace(",", "").strip()

    m = re.search(r"([0-9Oo]+)\s*分\s*之\s*([0-9Oo]+)", s)
    if m:
        denom = m.group(1).replace("O", "0").replace("o", "0").lstrip("0") or "0"
        numer = m.group(2).replace("O", "0").replace("o", "0").lstrip("0") or "0"
        if denom == "1" and numer == "1":
            return "全"
        return f"{numer}/{denom}"

    m2 = re.search(r"(\d+)\s*/\s*(\d+)", s)
    if m2:
        n, d = m2.group(1), m2.group(2)
        if n == "1" and d == "1":
            return "全"
        return f"{n}/{d}"

    compact = re.sub(r"\s+", "", s)
    if "全部" in compact or compact == "全":
        return "全"
    return compact


def _map_appraisal_unit(raw_recipient: str) -> str:
    """對應法拍管理系統「估價單位」選項：立固（鄭估）/立固（林估）/立固（黃估）/詠耀/兆豐/其他"""
    if not raw_recipient:
        return ""
    s = re.sub(r"\s+", "", raw_recipient)
    if any(k in s for k in ("詠曜", "詠耀", "綠景", "蔡明宗")):
        return "詠耀"
    if "立固" in s:
        if "鄭" in s:
            return "立固（鄭估）"
        if "林" in s:
            return "立固（林估）"
        if "黃" in s:
            return "立固（黃估）"
        return "立固（鄭估）"
    if "兆豐" in s:
        return "兆豐"
    return "其他"


def _map_region_and_jurisdiction(court_text: str, fallback_county: str = "") -> tuple:
    """依法院名稱或標的縣市對應系統之「地區」、「法院轄區」與「預設院字簡稱」"""
    src = re.sub(r"\s+", "", (court_text or "") + " " + (fallback_county or ""))
    if "橋頭" in src:
        return "高雄", "橋頭", "橋院"
    if "高雄" in src:
        return "高雄", "高雄", "雄院"
    if "屏東" in src:
        return "屏東", "屏東", "屏院"
    m = re.search(r"[臺台]灣([\u4e00-\u9fff]{2})地方法院", src)
    if m:
        name = m.group(1)
        return name, name, f"{name[0]}院"
    return "", "", ""


def _parse_foreclosure_header_and_body(all_lines: list, western_date: bool = True) -> dict:
    """
    兩遍式法拍函文主體解析引擎：
    - 第一遍（Pass 1）：以完整關鍵字（司執、債權人、債務人、財產所有人）精準搜尋
    - 第二遍（Pass 2）：若欄位仍為空白，改由部分關鍵字（字第、權人、務人、所有人、提出）容錯補搜
    """
    full_text = "\n".join(all_lines)
    compact_full = re.sub(r"\s+", "", full_text)

    # 第一遍常用形近字容錯集
    ZHI = r"[執熟報熱]"
    ZHAI = r"[債價償責借備積偵]"
    QUAN = r"[權構灌]"
    WU = r"[務物移]"

    # 過濾非債權人名稱開頭之公文動詞（防止第二遍搜「權人」誤抓說明三/五/七條文）
    CREDITOR_VERB_PREFIXES = (
        "應", "如", "得", "請", "未", "繳", "分", "自", "之", "等",
        "於", "對", "與", "依", "經", "已", "向", "就", "為", "或"
    )
    # 過濾非債務人區塊之說明九／法院干擾列（防止誤抓估價師或法院電話）
    NON_CREDITOR_PHONE_LINE_KWS = (
        "估價師", "事務所", "E-MAIL", "EMAIL", "信箱", "行動電話",
        "承辦股", "傳真", "聯絡方式", "地政", "本院", "九、", "八、", "七、"
    )

    def _clean_creditor_candidate(raw_name: str) -> str:
        s = re.sub(r"\s+", "", unicodedata.normalize("NFKC", raw_name or ""))
        s = re.sub(r"^[：:;；、,，\.]+", "", s)
        # 若尾端黏到「與債／興積／對債」等連接字，從機構結尾詞後截斷
        m_org = re.match(
            r"^(.+?(?:股份有限公司|有限公司|商業銀行|信用合作社|銀行|農會|漁會|合作社|事務所|管理處|資產管理|分公司|市政府|縣政府|公所))",
            s,
        )
        if m_org:
            s = m_org.group(1)
        else:
            s = re.sub(r"[與興典奥對跟及和][\u4e00-\u9fff]?$", "", s)
        if not s or len(s) < 2 or s[0] in CREDITOR_VERB_PREFIXES:
            return ""
        if any(bad in s for bad in ("估價師", "事務所", "地方法院", "地政", "書記官", "戶籍謄本", "登記謄本")):
            return ""
        return s

    def _clean_debtor_candidate(raw_name: str) -> str:
        s = re.sub(r"\s+", "", unicodedata.normalize("NFKC", raw_name or ""))
        s = re.sub(r"^[：:;；、,，\.]+", "", s)
        s = re.sub(r"(?:[間問開閣門]|等[人之]?|之)$", "", s)
        if not s or len(s) < 2:
            return ""
        if any(bad in s for bad in ("戶籍", "謄本", "強制", "清償", "指界", "鑑價", "附表", "全部共有人")):
            return ""
        return s

    info = {
        "year": "",
        "month": "",
        "receipt_no": "",
        "division": "",
        "case_no": "",
        "full_case_no": "",
        "region": "",
        "court_jurisdiction": "",
        "appraisal_unit": "",
        "issue_date": "",
        "payment_date": "",
        "due_date": "",
        "inspection_date": "",
        "inspection_time": "",
        "creditor": "",
        "creditor_phone": "",
        "creditor_agent": "",
        "debtor": "",
        "_raw_issue_no": "",
        "_court_prefix": "",
        "_clerk_phone": "",
    }

    # 1. 法院名稱 -> 地區與法院轄區
    m_court = re.search(rf"([臺台]灣[\u4e00-\u9fff]{{2,4}}地方法院(?:民事{ZHI}行處)?)", compact_full)
    court_name = m_court.group(1) if m_court else ""
    region, jurisdiction, default_prefix = _map_region_and_jurisdiction(court_name)
    info["region"] = region
    info["court_jurisdiction"] = jurisdiction

    # 2. 發文日期 -> 發文日期、月份、備援年度
    m_idate = re.search(
        r"發文日期" + COLON_FLEX + r"(?:中華民國)?(\d{2,3})年(\d{1,2})月(\d{1,2})日",
        compact_full,
    )
    if m_idate:
        iy, im, iday = m_idate.group(1), m_idate.group(2), m_idate.group(3)
        info["issue_date"] = _format_roc_date(iy, im, iday, western_date=western_date)
        info["month"] = str(int(im))
        info["year"] = str(int(iy))

    # 3. 發文字號與來文函號（Pass 1：搜「司執」；Pass 2：改搜部分關鍵字「字第」）
    m_raw_no = re.search(r"發\s*文\s*字\s*號" + COLON_FLEX + r"([^\n]+)", full_text)
    if m_raw_no:
        raw_issue_no = re.sub(r"\s+", "", unicodedata.normalize("NFKC", m_raw_no.group(1)))
        m_cut = re.search(r"^(.+?字第\d+號)", raw_issue_no) or re.search(r"^(.+?號)", raw_issue_no)
        if m_cut:
            raw_issue_no = m_cut.group(1)
        raw_issue_no = re.sub(rf"民{ZHI}", "民執", raw_issue_no)
        raw_issue_no = re.sub(rf"司{ZHI}", "司執", raw_issue_no)
        info["_raw_issue_no"] = raw_issue_no

        m_pref = re.match(r"([\u4e00-\u9fff]院[\u4e00-\u9fff]?)(?=民執|民|\d)", raw_issue_no)
        if m_pref:
            info["_court_prefix"] = m_pref.group(1)

        # Pass 1：發文字號內搜「司執」
        m_fcase = re.search(r"(\d{2,3})司執[全助更]?0*(\d{1,7})字", raw_issue_no)
        if m_fcase:
            info["year"] = str(int(m_fcase.group(1)))
            info["case_no"] = m_fcase.group(2)

    # Pass 1（內文/附表）：搜「司執」
    if not info["case_no"]:
        m_case = re.search(rf"(\d{{2,3}})年?度?司{ZHI}[全助更]?字第?0*(\d{{1,7}})號", compact_full)
        if m_case:
            info["year"] = str(int(m_case.group(1)))
            info["case_no"] = m_case.group(2)

    # Pass 2（部分關鍵字補搜）：不限「司執」，改由「字第」反推案號
    if not info["case_no"] and info["_raw_issue_no"]:
        # 例：屏院昭民XX丁115XX79097字第1154106540號 -> 擷取「字第」前方的年度與案號
        m_p2_raw = re.search(r"(\d{2,3})[\u4e00-\u9fff]{1,4}?0*(\d{1,7})字第", info["_raw_issue_no"])
        if m_p2_raw:
            info["year"] = str(int(m_p2_raw.group(1)))
            info["case_no"] = m_p2_raw.group(2)

    if not info["case_no"]:
        # 排除發文字號本身（避免抓到 10 碼公文流水號），在內文/附表改搜「○○年度○○字第○○號」
        body_without_issue = compact_full.replace(info["_raw_issue_no"], "") if info["_raw_issue_no"] else compact_full
        m_p2_body = re.search(r"(\d{2,3})年?度?[\u4e00-\u9fff]{1,4}?字第?0*(\d{1,7})號", body_without_issue)
        if m_p2_body:
            info["year"] = str(int(m_p2_body.group(1)))
            info["case_no"] = m_p2_body.group(2)

    # 組合「完整法院來文函號」（例：屏院昭115司執字第79097號）
    prefix = info["_court_prefix"] or default_prefix
    if info["year"] and info["case_no"]:
        info["full_case_no"] = f"{prefix}{info['year']}司執字第{info['case_no']}號"
    elif info["_raw_issue_no"]:
        info["full_case_no"] = info["_raw_issue_no"]

    # 4. 股別（Pass 1：民執／承辦人／股書記官；Pass 2：發文字號院字後＋年度前之字元／獨立「○股」）
    m_div = (
        re.search(r"民執([\u4e00-\u9fff]{1,2})\d{2,3}司執", info["_raw_issue_no"])
        or re.search(rf"民{ZHI}([\u4e00-\u9fff]{{1,2}})\d{{2,3}}司{ZHI}", compact_full)
        or re.search(r"承[辦辨]人" + COLON_FLEX + r"([\u4e00-\u9fff]{1,2})股", compact_full)
        or re.search(r"([\u4e00-\u9fff]{1,2})股書記官", compact_full)
        or re.search(r"股行動電話" + COLON_FLEX + r"[（(]([\u4e00-\u9fff]{1,2})股[）)]", compact_full)
    )
    if m_div:
        info["division"] = m_div.group(1)
    else:
        # Pass 2：從發文字號中「院○民○（股別）115」或頁尾「○股」補搜
        m_div_p2 = re.search(r"院[\u4e00-\u9fff]?[\u4e00-\u9fff]{2}([\u4e00-\u9fff]{1,2})\d{2,3}", info["_raw_issue_no"])
        if m_div_p2:
            info["division"] = m_div_p2.group(1)
        else:
            for ln in reversed(all_lines):
                m_tail_div = re.match(r"^([\u4e00-\u9fff]{1,2})股$", re.sub(r"\s+", "", ln))
                if m_tail_div:
                    info["division"] = m_tail_div.group(1)
                    break

    # 5. 受文者 -> 估價單位
    m_rec = re.search(r"受\s*文\s*者" + COLON_FLEX + r"([^\n]+)", full_text)
    if m_rec:
        info["appraisal_unit"] = _map_appraisal_unit(m_rec.group(1))
    else:
        m_est = re.search(r"([\u4e00-\u9fff0-9（）()]+不動產估價師事務所[\u4e00-\u9fff（）()]*)", compact_full)
        if m_est:
            info["appraisal_unit"] = _map_appraisal_unit(m_est.group(1))

    # 6. 主旨 -> 會勘日期與時間
    m_subj = re.search(r"主旨" + COLON_FLEX + r"(.+?)(?=說明|一、|$)", compact_full)
    subj_text = m_subj.group(1) if m_subj else compact_full[:600]
    m_insp = re.search(
        r"(?:民國)?(\d{2,3})年(\d{1,2})月(\d{1,2})日(?:(上午|下午|中午))?(\d{1,2})[時點](?:(\d{1,2})分|整)?",
        subj_text,
    )
    if m_insp:
        y_i, m_i, d_i = m_insp.group(1), m_insp.group(2), m_insp.group(3)
        ampm = m_insp.group(4) or ""
        hr = int(m_insp.group(5))
        mn = int(m_insp.group(6) or 0)
        if ampm == "下午" and hr < 12:
            hr += 12
        info["inspection_date"] = _format_roc_date(y_i, m_i, d_i, western_date=western_date)
        info["inspection_time"] = f"{hr:02d}:{mn:02d}"

    # 7. 承辦股聯絡手機（供「其他」選填補充用）
    m_cphone = re.search(r"股行動電話" + COLON_FLEX + r"(?:[（(][^）)]+[）)])?(09\d{8})", compact_full)
    if m_cphone:
        info["_clerk_phone"] = m_cphone.group(1)

    # ================= 8. 鎖定「說明十（當事人）」段落（嚴格排除說明九估價師電話） =================
    party_start_idx = -1
    # Pass 1：精準搜尋「債權人」
    for idx, ln in enumerate(all_lines):
        c_ln = re.sub(r"\s+", "", ln)
        if any(bad in c_ln for bad in NON_CREDITOR_PHONE_LINE_KWS):
            continue
        if re.search(rf"(?:^[七八九十十一十二]+[、\.])?{ZHAI}{QUAN}人", c_ln) and "務人" not in c_ln:
            m_after = re.search(rf"{ZHAI}{QUAN}人(.+)", c_ln)
            if m_after and m_after.group(1)[0] not in CREDITOR_VERB_PREFIXES:
                party_start_idx = idx

    # Pass 2：若第一遍未找到，改由部分關鍵字「權人」搜尋（排除所有權人與動詞句）
    if party_start_idx < 0:
        for idx, ln in enumerate(all_lines):
            c_ln = re.sub(r"\s+", "", ln)
            if any(bad in c_ln for bad in NON_CREDITOR_PHONE_LINE_KWS):
                continue
            if "務人" in c_ln:
                continue
            m_p2_line = re.search(r"(?<!所有)(?<!抵押)(?<!買)權人" + COLON_FLEX + r"([\u4e00-\u9fffA-Za-z0-9（）()]+)", c_ln)
            if m_p2_line and m_p2_line.group(1)[0] not in CREDITOR_VERB_PREFIXES:
                party_start_idx = idx

    party_lines = []
    if party_start_idx >= 0:
        for ln in all_lines[party_start_idx:]:
            c_ln = re.sub(r"\s+", "", ln)
            if re.search(r"^(?:附表|編號|土地|財[產产]所有人|所有人[：:]|\*?鑑定公司應配合)", c_ln):
                break
            if re.search(r"\d{2,3}年?度?[\u4e00-\u9fff]{1,3}字第?\d+號", c_ln):
                break
            party_lines.append(ln)
    else:
        # 備援：以「法定代理人／送達代收人」為錨點，最多往上取 2 列且遇說明九關鍵字即刻停止
        for idx, ln in enumerate(all_lines):
            if re.search(r"法\s*定\s*代\s*理\s*人|送\s*達\s*代\s*收\s*人|訴\s*訟\s*代\s*理\s*人", ln):
                start_i = idx
                for back in range(1, 4):
                    if idx - back < 0:
                        break
                    prev_c = re.sub(r"\s+", "", all_lines[idx - back])
                    if any(bad in prev_c for bad in NON_CREDITOR_PHONE_LINE_KWS):
                        break
                    start_i = idx - back
                for j in range(start_i, min(len(all_lines), idx + 8)):
                    c_ln = re.sub(r"\s+", "", all_lines[j])
                    if re.search(r"^(?:附表|編號|土地|財[產产]所有人|所有人[：:]|\*?鑑定公司應配合)", c_ln):
                        break
                    if re.search(r"\d{2,3}年?度?[\u4e00-\u9fff]{1,3}字第?\d+號", c_ln):
                        break
                    party_lines.append(all_lines[j])
                break

    # ================= 9. 債權人 & 債務人（第一遍精準 ➔ 第二遍部分關鍵字「權人／務人／所有人」） =================
    # --- [Pass 1] 說明一完整比對 ---
    m_parties = re.search(
        rf"{ZHAI}{QUAN}人([\u4e00-\u9fffA-Za-z0-9（）()之、·・]+?)[與興典奥對]{ZHAI}{WU}人([\u4e00-\u9fffA-Za-z0-9（）()之、·・]+?)(?:[間問開閣門]|清[償債]|拍賣|強制|{ZHI}行)",
        compact_full,
    )
    if m_parties:
        info["creditor"] = _clean_creditor_candidate(m_parties.group(1))
        info["debtor"] = _clean_debtor_candidate(m_parties.group(2))

    # --- [Pass 1] 附表「財產所有人」＆ 說明四「請提出...(身分證統一編號」 ---
    if not info["debtor"]:
        for ln in all_lines:
            c_ln = re.sub(r"\s+", "", ln)
            m_owner = re.search(r"財[產产]所有人" + COLON_FLEX + r"([\u4e00-\u9fff·・]+)", c_ln)
            if m_owner:
                info["debtor"] = _clean_debtor_candidate(m_owner.group(1))
                if info["debtor"]:
                    break

    if not info["debtor"]:
        m_d4 = re.search(r"請提出([\u4e00-\u9fff·・]{2,15}?)[（(]身分[證証]統一編號", compact_full)
        if m_d4:
            info["debtor"] = _clean_debtor_candidate(m_d4.group(1))

    # --- [Pass 2 債權人] 第一遍未找到 -> 改由部分關鍵字「權人」補搜 ---
    if not info["creditor"]:
        # Pass 2-A：說明一「權人 ... 務人」區間補搜
        for m_p2_c in re.finditer(
            r"(?<!所有)(?<!抵押)(?<!買)權人([\u4e00-\u9fffA-Za-z0-9（）()之、·・]{2,38}?)務人",
            compact_full,
        ):
            cand = _clean_creditor_candidate(m_p2_c.group(1))
            if cand:
                info["creditor"] = cand
                break

    if not info["creditor"] and party_lines:
        party_text = "\n".join(party_lines)
        # Pass 2-B：說明十段落以部分關鍵字「權人」補搜
        m_p2_c10 = re.search(
            r"(?<!所有)(?<!抵押)權\s*人" + COLON_FLEX + r"([\u4e00-\u9fffA-Za-z0-9（）()]+?)(?=\s{2,}|\s*[設住]|\s*法定|\s*送達|\n|$)",
            party_text,
        )
        if m_p2_c10:
            info["creditor"] = _clean_creditor_candidate(m_p2_c10.group(1))

    if not info["creditor"] and party_lines:
        # Pass 2-C：說明十「十、...」首列機構名稱補搜（就算「債權人」3 字皆模糊也能命中銀行/公司）
        for ln in party_lines[:3]:
            c_ln = re.sub(r"\s+", "", ln)
            if re.search(r"法定代理人|送達代收人|訴訟代理人", c_ln):
                break
            m_org_ln = re.search(
                r"(?:^[七八九十十一十二]+[、\.]|人)?([\u4e00-\u9fffA-Za-z0-9（）()]{2,28}?(?:股份有限公司|有限公司|商業銀行|信用合作社|銀行|農會|漁會|合作社|資產管理))",
                c_ln,
            )
            if m_org_ln:
                cand = _clean_creditor_candidate(m_org_ln.group(1))
                if cand:
                    info["creditor"] = cand
                    break

    # --- [Pass 2 債務人] 第一遍未找到 -> 改由部分關鍵字「務人」、「所有人」、「提出...(身分」補搜 ---
    if not info["debtor"]:
        # Pass 2-A：全文改搜部分關鍵字「務人」
        for m_p2_d in re.finditer(
            r"務人([\u4e00-\u9fff·・、（）()]{2,18}?)(?=[間問開閣門]|清[償債]|拍賣|強制|.{0,2}行事件|等[人之]|[,，。；])",
            compact_full,
        ):
            cand = _clean_debtor_candidate(m_p2_d.group(1))
            if cand:
                info["debtor"] = cand
                break

    if not info["debtor"]:
        # Pass 2-B：附表改搜部分關鍵字「所有人」（排除「共有人」與「所有權人」）
        for ln in all_lines:
            c_ln = re.sub(r"\s+", "", ln)
            m_p2_ow = re.search(r"(?<!共)所有人" + COLON_FLEX + r"([\u4e00-\u9fff·・]{2,15})", c_ln)
            if m_p2_ow:
                cand = _clean_debtor_candidate(m_p2_ow.group(1))
                if cand:
                    info["debtor"] = cand
                    break

    if not info["debtor"]:
        # Pass 2-C：說明四改搜部分關鍵字「提出」+「(身分 / (統一編」
        m_p2_d4 = re.search(r"提出([\u4e00-\u9fff·・]{2,15}?)[（(](?:身分|統一|統編)", compact_full)
        if m_p2_d4:
            info["debtor"] = _clean_debtor_candidate(m_p2_d4.group(1))

    # ================= 10. 說明十 -> 代理人與聯絡電話（嚴格排除說明九估價師電話） =================
    if party_lines:
        party_text = "\n".join(party_lines)

        # 代理人：優先抓送達代收人／訴訟代理人，無則抓法定代理人
        m_agent = re.search(
            r"(?:送\s*達\s*代\s*收\s*人|訴\s*訟\s*代\s*理\s*人|非\s*訟\s*代\s*理\s*人|代\s*收\s*人)\s*[：:]?\s*([\u4e00-\u9fff]{2,5}?)(?=\s|[設住電0-9,，。、\(\（]|$)",
            party_text,
        )
        if not m_agent:
            m_agent = re.search(
                r"法\s*定\s*代\s*理\s*人\s*[：:]?\s*([\u4e00-\u9fff]{2,5}?)(?=\s|[設住電0-9,，。、\(\（]|$)",
                party_text,
            )
        if m_agent:
            info["creditor_agent"] = re.sub(r"\s+", "", m_agent.group(1))

        # 電話：過濾掉任何含估價師／事務所／法院關鍵字的列，優先取送達代收人或段落最後一組電話
        valid_phone_lines = [
            ln for ln in party_lines
            if not any(bad in re.sub(r"\s+", "", ln) for bad in NON_CREDITOR_PHONE_LINE_KWS)
        ]
        phone_pattern = r"(\(?\d{2,3}\)?[-\s]?\d{6,8}(?:\s*(?:[*#轉]|分機)\s*\d{1,6})?|09\d{2}[-\s]?\d{3}[-\s]?\d{3})"
        found_phones = []
        for ln in valid_phone_lines:
            ln_norm = unicodedata.normalize("NFKC", ln)
            for mp in re.finditer(phone_pattern, ln_norm):
                found_phones.append(re.sub(r"\s+", "", mp.group(1)))
        if found_phones:
            info["creditor_phone"] = found_phones[-1]

    return info


def _parse_schedule_targets_from_items(page_items_list: list) -> list:
    """
    座標＋語意雙重解析「附表」標的資料：
    - 嚴格避開第 1 頁主旨的「如附表所示」，必須見到真正附表標題與表格表頭列後才擷取標的
    """
    global_items = []
    y_offset = 0.0
    for items in page_items_list:
        if not items:
            continue
        max_y = max(it["y_max"] for it in items)
        for it in items:
            copied = dict(it)
            copied["y_mid"] = it["y_mid"] + y_offset
            copied["y_min"] = it["y_min"] + y_offset
            copied["y_max"] = it["y_max"] + y_offset
            global_items.append(copied)
        y_offset += max_y + 100.0

    if not global_items:
        return []

    global_items.sort(key=lambda d: (d["y_mid"], d["x_min"]))
    rows = []
    for item in global_items:
        if not rows:
            rows.append([item])
            continue
        last_row = rows[-1]
        avg_y = sum(x["y_mid"] for x in last_row) / len(last_row)
        tol = max(14.0, item["height"] * 0.85)
        if abs(item["y_mid"] - avg_y) <= tol:
            last_row.append(item)
        else:
            rows.append([item])

    for r in rows:
        r.sort(key=lambda d: d["x_min"])

    in_schedule = False
    table_header_seen = False
    table_mode = "LAND"
    col_anchors = {}
    land_targets = []
    building_targets = []

    for r in rows:
        row_text = " ".join(it["text"] for it in r)
        compact = re.sub(r"\s+", "", row_text)

        # 僅於真正附表起點進入（排除第 1 頁主旨「實施如附表所示不動產」）
        if (
            re.match(r"^附表[：:;；]?$", compact)
            or ("財產所有人" in compact)
            or ("財産所有人" in compact)
            or re.search(r"^\d{2,3}年司[執熟報熱]字\d+號", compact)
        ):
            in_schedule = True
            continue

        # 若未看到獨立「附表：」，見到完整表格表頭列亦可直接啟動
        is_table_header_row = (
            any(k in compact for k in ("縣市", "鄉鎮市區", "地號", "建號", "建物門牌", "權利範圍"))
            and any(k in compact for k in ("面積", "權利", "坐落", "門牌", "縣市", "平方公尺"))
            and not any(k in compact for k in ("戶籍謄本", "登記謄本", "主旨", "說明"))
        )
        if is_table_header_row:
            in_schedule = True
            table_header_seen = True
            if "建號" in compact or "建物門牌" in compact or "建築物" in compact:
                table_mode = "BUILDING"
            elif "縣市" in compact or "地號" in compact or "土地" in compact:
                table_mode = "LAND"

            for it in r:
                t = re.sub(r"\s+", "", it["text"])
                if "編" in t or t == "號":
                    col_anchors.setdefault("seq", it["x_mid"])
                if "縣市" in t:
                    col_anchors["county"] = it["x_mid"]
                if "鄉鎮" in t or "市區" in t:
                    col_anchors["town"] = it["x_mid"]
                if "小段" in t:
                    col_anchors["subsec"] = it["x_mid"]
                elif "段" in t and "小段" not in t:
                    col_anchors["sec"] = it["x_mid"]
                if "地號" in t:
                    col_anchors["land_no"] = it["x_mid"]
                if "建號" in t:
                    col_anchors["bldg_no"] = it["x_mid"]
                if "門牌" in t:
                    col_anchors["doorplate"] = it["x_mid"]
                if "面積" in t or "平方公尺" in t:
                    col_anchors["area"] = it["x_mid"]
                if "權利" in t or "範圍" in t:
                    col_anchors["share"] = it["x_mid"]
            continue

        # 偵測離開附表
        if in_schedule and re.search(r"鑑定公司應配合|應配合事項|^正本[：:]|^副本[：:]", compact):
            in_schedule = False
            table_header_seen = False
            continue

        # 必須同時處於附表區段且已讀過表格表頭，才解析資料列
        if not (in_schedule and table_header_seen):
            continue

        if re.search(r"^備考$|最低拍賣|新臺幣|平方公尺|第[一二三四五六七八九十]+頁", compact):
            continue

        if table_mode == "LAND":
            parsed_land = _extract_land_row(r, col_anchors)
            if parsed_land:
                land_targets.append(parsed_land)
        else:
            parsed_bldg = _extract_building_row(r, col_anchors)
            if parsed_bldg:
                building_targets.append(parsed_bldg)

    targets = []
    max_len = max(len(land_targets), len(building_targets))
    for i in range(max_len):
        l_item = land_targets[i] if i < len(land_targets) else {}
        b_item = building_targets[i] if i < len(building_targets) else {}
        targets.append({
            "county": l_item.get("county", ""),
            "land_section": l_item.get("land_section", ""),
            "land_no": l_item.get("land_no", ""),
            "land_share": l_item.get("land_share", ""),
            "doorplate": b_item.get("doorplate", ""),
            "building_no": b_item.get("building_no", ""),
            "building_share": b_item.get("building_share", ""),
            "area": l_item.get("area", "") or b_item.get("area", ""),
        })

    return targets


def _extract_land_row(row_items: list, col_anchors: dict):
    """從附表單一橫列解析：縣市、地段（鄉鎮市區＋段＋小段）、地號、面積、土地持分"""
    tokens = []
    for it in row_items:
        raw_t = unicodedata.normalize("NFKC", it["text"]).strip()
        if not raw_t:
            continue
        tokens.append((it["x_mid"], raw_t))

    joined = " ".join(t for _, t in tokens)
    compact_joined = re.sub(r"\s+", "", joined)

    # 嚴格排除公文內文或當事人資料列，防止誤判為土地列
    non_land_keywords = (
        "法定代理人", "送達代收人", "債權人", "債務人", "戶籍謄本",
        "登記謄本", "主旨", "說明", "地政事務所", "估價師", "預繳"
    )
    if any(kw in compact_joined for kw in non_land_keywords):
        return None

    has_county = any(c in joined for c in TAIWAN_COUNTIES)
    has_share = bool(re.search(r"\d+\s*分\s*之\s*\d+|全部", joined))
    if not (has_county or has_share):
        return None

    county = ""
    town = ""
    sec = ""
    subsec = ""
    land_no = ""
    area = ""
    land_share = ""

    remaining = []
    for x_mid, tok in tokens:
        sub_parts = tok.split()
        for part in sub_parts:
            p = part.strip()
            if not p:
                continue
            if not land_share and re.search(r"([0-9Oo]+分之[0-9Oo]+|^\d+/\d+$|全部)", p):
                land_share = _format_share(p)
                continue
            if not county:
                matched_c = next((c for c in TAIWAN_COUNTIES if p.startswith(c)), None)
                if matched_c:
                    county = matched_c
                    rest = p[len(matched_c):].strip()
                    if rest:
                        remaining.append((x_mid, rest))
                    continue
            if not town and re.match(r"^[\u4e00-\u9fff]{1,4}(?:區|鄉|鎮|市)$", p) and p not in TAIWAN_COUNTIES:
                town = p
                continue
            if not subsec and re.match(r"^[\u4e00-\u9fff0-9]{1,4}小段$", p):
                subsec = p
                continue
            remaining.append((x_mid, p))

    numeric_candidates = []
    for x_mid, p in remaining:
        if re.match(r"^[\u4e00-\u9fff]{1,8}段?$", p) and p not in ("備考", "全部", "土", "地", "坐", "落", "編", "號"):
            if not sec:
                sec = p
            continue
        if re.match(r"^[0-9Oo,\.\-－—–]+$", p):
            clean_num = p.replace("O", "0").replace("o", "0").replace(",", "")
            clean_num = re.sub(r"[-－—–]", "-", clean_num)
            numeric_candidates.append((x_mid, clean_num))

    land_no_x = col_anchors.get("land_no")
    area_x = col_anchors.get("area")

    if numeric_candidates:
        unassigned = []
        for x_mid, num in numeric_candidates:
            if "-" in num and not land_no:
                land_no = num
            elif "." in num and not area:
                area = num
            else:
                unassigned.append((x_mid, num))

        county_x = col_anchors.get("county")
        if unassigned and len(unassigned) >= 2:
            if county_x and unassigned[0][0] < county_x:
                unassigned = unassigned[1:]
            elif not county_x and re.match(r"^\d{1,2}$", unassigned[0][1]) and len(unassigned) >= 3:
                unassigned = unassigned[1:]

        for x_mid, num in unassigned:
            if not land_no and not area:
                if land_no_x and area_x:
                    if abs(x_mid - land_no_x) <= abs(x_mid - area_x):
                        land_no = num
                    else:
                        area = num
                else:
                    land_no = num
            elif not land_no:
                land_no = num
            elif not area:
                area = num

    if sec and not sec.endswith("段"):
        sec = sec + "段"
    land_section = f"{town}{sec}{subsec}"

    # 強制要求必須有「地號」或「縣市＋地段」，絕不接受只有「全部」的空列
    if not (land_no or (county and land_section)):
        return None

    return {
        "county": county,
        "land_section": land_section,
        "land_no": land_no,
        "land_share": land_share,
        "area": area,
    }


def _extract_building_row(row_items: list, col_anchors: dict):
    """從建物附表單一橫列解析：門牌、建號、建物持分"""
    tokens = [(it["x_mid"], unicodedata.normalize("NFKC", it["text"]).strip()) for it in row_items if it["text"].strip()]
    joined = " ".join(t for _, t in tokens)
    if not (re.search(r"號|樓|路|街|巷|弄", joined) or re.search(r"\d+\s*分\s*之\s*\d+|全部", joined)):
        return None

    doorplate = ""
    building_no = ""
    building_share = ""

    bldg_x = col_anchors.get("bldg_no")
    for x_mid, tok in tokens:
        if not building_share and re.search(r"([0-9Oo]+分之[0-9Oo]+|^\d+/\d+$|全部)", tok):
            building_share = _format_share(tok)
            continue
        if re.search(r"(?:路|街|巷|弄|鄰|里|村).*\d+號", tok):
            doorplate = (doorplate + tok).strip()
            continue
        if not building_no and re.match(r"^\d{1,5}(?:-\d{1,3})?$", tok):
            if not bldg_x or abs(x_mid - bldg_x) < 220:
                building_no = tok

    if not (doorplate or building_no or building_share):
        return None

    return {
        "doorplate": doorplate,
        "building_no": building_no,
        "building_share": building_share,
        "area": "",
    }


def _assemble_case_rows(header_info: dict, targets: list, include_extra_in_other: bool = False) -> list:
    """將案件主資訊與附表多筆標的組裝為可直接匯入法拍管理系統的平面列清單"""
    # 若函文上方未抓到地區，改由附表土地縣市補判
    if not header_info["region"] and targets:
        r, j, _p = _map_region_and_jurisdiction("", targets[0].get("county", ""))
        header_info["region"] = r
        header_info["court_jurisdiction"] = j

    if not targets:
        targets = [{}]

    rows = []
    for t in targets:
        other_parts = []
        if include_extra_in_other:
            if t.get("area"):
                other_parts.append(f"面積:{t['area']}㎡")
            if header_info.get("_clerk_phone"):
                other_parts.append(f"股手機:{header_info['_clerk_phone']}")
            if header_info.get("_raw_issue_no"):
                other_parts.append(f"發文字號:{header_info['_raw_issue_no']}")

        row = {
            "year": header_info.get("year", ""),
            "month": header_info.get("month", ""),
            "receipt_no": header_info.get("receipt_no", ""),
            "division": header_info.get("division", ""),
            "case_no": header_info.get("case_no", ""),
            "full_case_no": header_info.get("full_case_no", ""),
            "region": header_info.get("region", ""),
            "court_jurisdiction": header_info.get("court_jurisdiction", ""),
            "appraisal_unit": header_info.get("appraisal_unit", ""),
            "issue_date": header_info.get("issue_date", ""),
            "payment_date": "",
            "due_date": "",
            "inspection_date": header_info.get("inspection_date", ""),
            "inspection_time": header_info.get("inspection_time", ""),
            "creditor": header_info.get("creditor", ""),
            "creditor_phone": header_info.get("creditor_phone", ""),
            "creditor_agent": header_info.get("creditor_agent", ""),
            "debtor": header_info.get("debtor", ""),
            "land_section": t.get("land_section", ""),
            "land_no": t.get("land_no", ""),
            "land_share": t.get("land_share", ""),
            "doorplate": t.get("doorplate", ""),
            "building_no": t.get("building_no", ""),
            "building_share": t.get("building_share", ""),
            "other_note": "；".join(other_parts),
        }
        rows.append(row)
    return rows


def _update_task(task_id: str, **kwargs):
    with STATE_LOCK:
        if task_id in TASKS_STORE:
            TASKS_STORE[task_id].update(kwargs)


def _is_task_cancelled(task_id: str) -> bool:
    with STATE_LOCK:
        return bool(TASKS_STORE.get(task_id, {}).get("cancel", False))


def parse_foreclosure_pdf(
    pdf_bytes: bytes,
    filename: str,
    task_id: str,
    western_date: bool = True,
    include_extra_in_other: bool = False,
):
    """兩階段混合解析法拍函文 PDF：文字層優先，掃描頁或關鍵欄位空白自動轉圖補跑離線 OCR"""
    warnings = []
    ocr_logs = []
    ocr_page_count = 0
    page_items_list = []
    all_lines = []

    doc = fitz.open(stream=pdf_bytes, filetype="pdf")
    try:
        if doc.is_encrypted:
            warnings.append("檔案設有開啟密碼鎖，依設定已自動略過。")
            return [], warnings, ocr_logs, 0

        total_pages = len(doc)
        start_ts = time.time()

        # Pass 1：快速讀取各頁文字層；純掃描頁直接走離線 OCR
        page_was_ocr = [False] * total_pages
        for p_idx in range(total_pages):
            if _is_task_cancelled(task_id):
                warnings.append(f"使用者已中止解析（完成前 {p_idx}/{total_pages} 頁）。")
                break

            page = doc[p_idx]
            elapsed = round(time.time() - start_ts, 1)
            _update_task(
                task_id,
                current=p_idx + 1,
                total=total_pages,
                stage="第一階段：讀取 PDF 文字層／掃描頁離線 OCR",
                detail=f"正在處理【{filename}】第 {p_idx + 1} / {total_pages} 頁（已耗時 {elapsed} 秒）",
                elapsed=elapsed,
            )

            raw_text = page.get_text("text", sort=True)
            compact_len = len(re.sub(r"\s+", "", raw_text))
            if compact_len >= 30 and not _has_garbled_char(raw_text):
                p_items = _page_words_to_items(page)
                p_lines = [_normalize_line(ln) for ln in raw_text.splitlines() if _normalize_line(ln)]
            else:
                if OCR_AVAILABLE:
                    page_was_ocr[p_idx] = True
                    ocr_page_count += 1
                    _update_task(
                        task_id,
                        stage="掃描頁離線 OCR 解析中",
                        detail=f"【{filename}】第 {p_idx + 1} / {total_pages} 頁為掃描影像，離線 OCR 辨識中（已耗時 {elapsed} 秒）",
                        elapsed=elapsed,
                    )
                    p_items = _ocr_page_to_items(page, dpi=220)
                    p_lines = _items_to_lines(p_items)
                    ocr_logs.append(
                        f"--- {filename} 第 {p_idx + 1} 頁 (離線 OCR) ---\n"
                        + ("\n".join(p_lines) if p_lines else "(未辨識出文字)")
                    )
                else:
                    warnings.append(f"第 {p_idx + 1} 頁為掃描圖片檔且離線 OCR 未啟用，已略過。")
                    p_items = []
                    p_lines = []

            page_items_list.append(p_items)
            all_lines.extend(p_lines)

        header_info = _parse_foreclosure_header_and_body(all_lines, western_date=western_date)
        targets = _parse_schedule_targets_from_items(page_items_list)

        # Pass 2：若關鍵欄位（案號、債權人、債務人、或附表地號）仍有空白且尚未全頁 OCR，針對未 OCR 頁面補跑一次
        missing_core = (
            not header_info.get("case_no")
            or not header_info.get("creditor")
            or not header_info.get("debtor")
            or not targets
        )
        if missing_core and OCR_AVAILABLE and not _is_task_cancelled(task_id):
            need_pages = [i for i, done in enumerate(page_was_ocr) if not done]
            if need_pages:
                for idx_o, p_idx in enumerate(need_pages, start=1):
                    if _is_task_cancelled(task_id):
                        break
                    elapsed = round(time.time() - start_ts, 1)
                    _update_task(
                        task_id,
                        current=idx_o,
                        total=len(need_pages),
                        stage="第二階段：關鍵欄位空白自動轉圖重掃 OCR",
                        detail=f"【{filename}】第 {p_idx + 1} 頁補掃 OCR（{idx_o}/{len(need_pages)}，已耗時 {elapsed} 秒）",
                        elapsed=elapsed,
                    )
                    ocr_items = _ocr_page_to_items(doc[p_idx], dpi=220)
                    ocr_lines = _items_to_lines(ocr_items)
                    ocr_page_count += 1
                    page_items_list[p_idx] = ocr_items
                    ocr_logs.append(
                        f"--- {filename} 第 {p_idx + 1} 頁 (空白欄位補掃 OCR) ---\n"
                        + ("\n".join(ocr_lines) if ocr_lines else "(未辨識出文字)")
                    )

                merged_lines = []
                for p_it in page_items_list:
                    merged_lines.extend(_items_to_lines(p_it))

                header_ocr = _parse_foreclosure_header_and_body(merged_lines, western_date=western_date)
                for k, v in header_ocr.items():
                    if not header_info.get(k) and v:
                        header_info[k] = v
                if not targets:
                    targets = _parse_schedule_targets_from_items(page_items_list)
    finally:
        doc.close()

    rows = _assemble_case_rows(header_info, targets, include_extra_in_other=include_extra_in_other)
    return rows, warnings, ocr_logs, ocr_page_count


def _background_parse_worker(
    task_id: str,
    pdf_items: list,
    image_items: list,
    merge_images: bool,
    western_date: bool,
    include_extra_in_other: bool,
):
    start_ts = time.time()
    all_rows = []
    all_warnings = []
    all_ocr_logs = []
    total_ocr_pages = 0

    try:
        # 1. 處理 PDF 檔案
        for idx, (fname, pdf_bytes) in enumerate(pdf_items):
            if _is_task_cancelled(task_id):
                break
            try:
                rows, warns, logs, ocr_cnt = parse_foreclosure_pdf(
                    pdf_bytes=pdf_bytes,
                    filename=fname,
                    task_id=task_id,
                    western_date=western_date,
                    include_extra_in_other=include_extra_in_other,
                )
                all_rows.extend(rows)
                total_ocr_pages += ocr_cnt
                for w in warns:
                    all_warnings.append(f"【{fname}】{w}")
                all_ocr_logs.extend(logs)
            except Exception as exc:
                all_warnings.append(f"【{fname}】解析異常：{exc}")
            finally:
                pdf_items[idx] = (fname, None)
                del pdf_bytes
                gc.collect()

        # 2. 處理 JPG / PNG 掃描圖
        if image_items and not _is_task_cancelled(task_id):
            if not OCR_AVAILABLE:
                all_warnings.append(
                    f"已略過 {len(image_items)} 個圖片檔：離線 OCR 未啟用（{OCR_ERROR_MSG or '請先安裝 rapidocr-onnxruntime'}）。"
                )
            else:
                image_items.sort(key=lambda item: _natural_sort_key(item[0]))
                total_imgs = len(image_items)

                if merge_images:
                    merged_page_items = []
                    merged_lines = []
                    for idx, (fname, img_bytes) in enumerate(image_items):
                        if _is_task_cancelled(task_id):
                            break
                        elapsed = round(time.time() - start_ts, 1)
                        _update_task(
                            task_id,
                            current=idx + 1,
                            total=total_imgs,
                            stage="離線 OCR 辨識法拍公文圖片中",
                            detail=f"正在辨識【{fname}】（第 {idx + 1}/{total_imgs} 張，已耗時 {elapsed} 秒）",
                            elapsed=elapsed,
                        )
                        try:
                            p_items = _ocr_image_bytes_to_items(img_bytes)
                            p_lines = _items_to_lines(p_items)
                            total_ocr_pages += 1
                            merged_page_items.append(p_items)
                            merged_lines.extend(p_lines)
                            all_ocr_logs.append(
                                f"--- 圖片：{fname} ---\n" + ("\n".join(p_lines) if p_lines else "(未辨識出文字)")
                            )
                        except Exception as exc:
                            all_warnings.append(f"【{fname}】圖片 OCR 異常：{exc}")
                        finally:
                            image_items[idx] = (fname, None)
                            del img_bytes

                    if merged_lines:
                        header_info = _parse_foreclosure_header_and_body(merged_lines, western_date=western_date)
                        targets = _parse_schedule_targets_from_items(merged_page_items)
                        all_rows.extend(_assemble_case_rows(header_info, targets, include_extra_in_other))
                else:
                    for idx, (fname, img_bytes) in enumerate(image_items):
                        if _is_task_cancelled(task_id):
                            break
                        elapsed = round(time.time() - start_ts, 1)
                        _update_task(
                            task_id,
                            current=idx + 1,
                            total=total_imgs,
                            stage="離線 OCR 辨識獨立圖片中",
                            detail=f"正在辨識【{fname}】（第 {idx + 1}/{total_imgs} 張，已耗時 {elapsed} 秒）",
                            elapsed=elapsed,
                        )
                        try:
                            p_items = _ocr_image_bytes_to_items(img_bytes)
                            p_lines = _items_to_lines(p_items)
                            total_ocr_pages += 1
                            all_ocr_logs.append(
                                f"--- 圖片：{fname} ---\n" + ("\n".join(p_lines) if p_lines else "(未辨識出文字)")
                            )
                            if p_lines:
                                header_info = _parse_foreclosure_header_and_body(p_lines, western_date=western_date)
                                targets = _parse_schedule_targets_from_items([p_items])
                                all_rows.extend(_assemble_case_rows(header_info, targets, include_extra_in_other))
                        except Exception as exc:
                            all_warnings.append(f"【{fname}】圖片 OCR 異常：{exc}")
                        finally:
                            image_items[idx] = (fname, None)
                            del img_bytes

        total_elapsed = round(time.time() - start_ts, 1)
        was_cancelled = _is_task_cancelled(task_id)

        with STATE_LOCK:
            MEMORY_STORE.clear()
            OCR_DEBUG_STORE.clear()
            session_id = str(uuid.uuid4())
            MEMORY_STORE[session_id] = all_rows
            OCR_DEBUG_STORE[session_id] = all_ocr_logs

        gc.collect()
        print(f"✅ 法拍函文解析結束（耗時 {total_elapsed} 秒，共 {len(all_rows)} 筆，OCR {total_ocr_pages} 頁）")

        _update_task(
            task_id,
            status="cancelled" if was_cancelled else "completed",
            session_id=session_id,
            rows=all_rows,
            warnings=all_warnings,
            ocr_logs=all_ocr_logs,
            ocr_page_count=total_ocr_pages,
            elapsed=total_elapsed,
        )
    except Exception as exc:
        _update_task(
            task_id,
            status="error",
            error=str(exc),
            elapsed=round(time.time() - start_ts, 1),
        )


def build_xls_bytes(rows: list) -> io.BytesIO:
    """純記憶體建立 .xls（全欄強制文字格式 '@'，確保 1/144 不相除且電話保留前導 0）"""
    wb = xlwt.Workbook(encoding="utf-8")
    ws = wb.add_sheet("法拍案件匯入清冊")

    header_style = xlwt.XFStyle()
    h_font = xlwt.Font()
    h_font.name = "微軟正黑體"
    h_font.bold = True
    h_font.height = 220
    h_font.colour_index = xlwt.Style.colour_map["white"]
    header_style.font = h_font

    h_pattern = xlwt.Pattern()
    h_pattern.pattern = xlwt.Pattern.SOLID_PATTERN
    h_pattern.pattern_fore_colour = xlwt.Style.colour_map["dark_blue"]
    header_style.pattern = h_pattern

    h_align = xlwt.Alignment()
    h_align.horz = xlwt.Alignment.HORZ_CENTER
    h_align.vert = xlwt.Alignment.VERT_CENTER
    header_style.alignment = h_align

    borders = xlwt.Borders()
    borders.left = xlwt.Borders.THIN
    borders.right = xlwt.Borders.THIN
    borders.top = xlwt.Borders.THIN
    borders.bottom = xlwt.Borders.THIN
    header_style.borders = borders

    cell_style = xlwt.XFStyle()
    c_font = xlwt.Font()
    c_font.name = "微軟正黑體"
    c_font.height = 220
    cell_style.font = c_font
    cell_style.borders = borders
    cell_style.num_format_str = "@"
    c_align = xlwt.Alignment()
    c_align.vert = xlwt.Alignment.VERT_CENTER
    c_align.wrap = True
    cell_style.alignment = c_align

    col_widths = [
        8, 8, 12, 8, 12, 26, 8, 10, 14,
        14, 14, 14, 14, 10,
        28, 20, 12, 20,
        18, 12, 12, 26, 12, 12, 28,
    ]
    ws.row(0).height_mismatch = True
    ws.row(0).height = 420
    for col_idx, (_key, label) in enumerate(TARGET_FIELDS):
        ws.write(0, col_idx, label, header_style)
        ws.col(col_idx).width = 256 * col_widths[col_idx]

    for row_idx, item in enumerate(rows, start=1):
        ws.row(row_idx).height_mismatch = True
        ws.row(row_idx).height = 360
        for col_idx, (key, _label) in enumerate(TARGET_FIELDS):
            ws.write(row_idx, col_idx, str(item.get(key, "")), cell_style)

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    return output


def build_xlsx_bytes(rows: list) -> io.BytesIO:
    """純記憶體建立 .xlsx（供現代網頁 ExcelJS/SheetJS 無縫匯入，全欄文字格式 '@'）"""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "法拍案件匯入清冊"

    thin = Side(border_style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    header_fill = PatternFill(start_color="1E3A8A", end_color="1E3A8A", fill_type="solid")
    header_font = Font(name="微軟正黑體", size=11, bold=True, color="FFFFFF")
    cell_font = Font(name="微軟正黑體", size=11)

    col_widths = [
        8, 8, 12, 8, 12, 26, 8, 10, 14,
        14, 14, 14, 14, 10,
        28, 20, 12, 20,
        18, 12, 12, 26, 12, 12, 28,
    ]

    ws.row_dimensions[1].height = 26
    for col_idx, (_key, label) in enumerate(TARGET_FIELDS, start=1):
        cell = ws.cell(row=1, column=col_idx, value=label)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border
        col_letter = openpyxl.utils.get_column_letter(col_idx)
        ws.column_dimensions[col_letter].width = col_widths[col_idx - 1]

    for row_idx, item in enumerate(rows, start=2):
        ws.row_dimensions[row_idx].height = 22
        for col_idx, (key, _label) in enumerate(TARGET_FIELDS, start=1):
            val = str(item.get(key, ""))
            cell = ws.cell(row=row_idx, column=col_idx, value=val)
            cell.font = cell_font
            cell.number_format = "@"
            cell.alignment = Alignment(vertical="center", wrap_text=True)
            cell.border = border

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    return output


HTML_TEMPLATE = r"""<!DOCTYPE html>
<html lang="zh-TW">
<head>
<meta charset="UTF-8">
<title>封閉式法拍函文 PDF 擷取系統（對接法拍管理系統）</title>
<style>
  * { box-sizing: border-box; }
  body {
    font-family: "Microsoft JhengHei", "微軟正黑體", sans-serif;
    background: #f1f5f9;
    color: #1e293b;
    margin: 0;
    padding: 20px;
  }
  .container {
    max-width: 1520px;
    margin: 0 auto;
    background: #ffffff;
    border-radius: 12px;
    padding: 24px 28px;
    box-shadow: 0 4px 18px rgba(15, 23, 42, 0.08);
  }
  .top-bar {
    display: flex;
    justify-content: space-between;
    align-items: center;
    flex-wrap: wrap;
    gap: 12px;
    border-bottom: 2px solid #e2e8f0;
    padding-bottom: 14px;
    margin-bottom: 18px;
  }
  h1 { margin: 0; font-size: 21px; color: #0f172a; }
  .badge {
    display: inline-block;
    padding: 5px 12px;
    border-radius: 999px;
    font-size: 13px;
    font-weight: bold;
    background: #dcfce7;
    color: #166534;
    border: 1px solid #86efac;
  }
  .badge-ocr-on { background: #dbeafe; color: #1e40af; border: 1px solid #93c5fd; margin-left: 6px; }
  .badge-ocr-off { background: #fef3c7; color: #92400e; border: 1px solid #fcd34d; margin-left: 6px; }
  .upload-area {
    border: 2px dashed #64748b;
    border-radius: 10px;
    padding: 20px;
    text-align: center;
    background: #f8fafc;
    margin-bottom: 16px;
  }
  .upload-area.dragover { background: #eff6ff; border-color: #2563eb; }
  .file-preview {
    margin: 10px auto 0 auto;
    max-width: 860px;
    font-size: 13px;
    color: #334155;
    background: #ffffff;
    border: 1px solid #cbd5e1;
    border-radius: 8px;
    padding: 8px 14px;
    display: none;
    text-align: left;
  }
  .options-row {
    display: flex;
    justify-content: center;
    align-items: center;
    gap: 18px;
    flex-wrap: wrap;
    margin-top: 12px;
  }
  .controls {
    display: flex;
    justify-content: center;
    align-items: center;
    gap: 12px;
    flex-wrap: wrap;
    margin-top: 14px;
  }
  button {
    padding: 9px 18px;
    border: none;
    border-radius: 8px;
    font-size: 14px;
    font-weight: bold;
    cursor: pointer;
    font-family: inherit;
  }
  .btn-primary { background: #1d4ed8; color: #fff; }
  .btn-primary:hover { background: #1e40af; }
  .btn-stop { background: #ea580c; color: #fff; display: none; }
  .btn-export { background: #15803d; color: #fff; }
  .btn-export:hover { background: #166534; }
  .btn-export-xlsx { background: #0f766e; color: #fff; }
  .btn-export-xlsx:hover { background: #115e59; }
  .btn-clear { background: #dc2626; color: #fff; }
  .btn-clear:hover { background: #b91c1c; }
  button:disabled { opacity: 0.45; cursor: not-allowed; }
  .progress-panel {
    display: none;
    margin: 12px 0;
    padding: 12px 16px;
    border-radius: 8px;
    background: #eff6ff;
    border: 1px solid #93c5fd;
    color: #1e3a8a;
  }
  .progress-bar-bg {
    width: 100%;
    height: 11px;
    background: #dbeafe;
    border-radius: 999px;
    overflow: hidden;
    margin: 7px 0;
  }
  .progress-bar-fill { height: 100%; width: 0%; background: #2563eb; transition: width 0.3s ease; }
  .status-msg {
    margin: 10px 0;
    padding: 11px 15px;
    border-radius: 8px;
    font-size: 14px;
    white-space: pre-line;
    display: none;
  }
  .status-info { background: #eff6ff; color: #1e40af; border-left: 4px solid #2563eb; }
  .status-warn { background: #fffbeb; color: #92400e; border-left: 4px solid #f59e0b; }
  .status-err { background: #fef2f2; color: #991b1b; border-left: 4px solid #dc2626; }
  .ocr-debug-box {
    margin: 10px 0;
    border: 1px solid #cbd5e1;
    border-radius: 8px;
    background: #f8fafc;
    padding: 8px 12px;
    display: none;
  }
  .ocr-debug-box pre {
    margin: 8px 0 0 0;
    background: #0f172a;
    color: #e2e8f0;
    padding: 12px;
    border-radius: 6px;
    max-height: 240px;
    overflow: auto;
    font-size: 12px;
    white-space: pre-wrap;
  }
  .toolbar {
    display: flex;
    justify-content: space-between;
    align-items: center;
    flex-wrap: wrap;
    gap: 10px;
    margin-top: 12px;
  }
  .table-wrap {
    overflow-x: auto;
    margin-top: 12px;
    border: 1px solid #cbd5e1;
    border-radius: 8px;
  }
  table {
    width: 100%;
    border-collapse: collapse;
    font-size: 13px;
  }
  th, td {
    padding: 8px 10px;
    border-bottom: 1px solid #e2e8f0;
    border-right: 1px solid #e2e8f0;
    text-align: left;
    white-space: nowrap;
  }
  th {
    background: #1e3a8a;
    color: #fff;
    position: sticky;
    top: 0;
    z-index: 2;
  }
  tr:nth-child(even) td { background: #f8fafc; }
  td[contenteditable="true"]:focus {
    outline: 2px solid #2563eb;
    background: #eff6ff !important;
  }
  .hint { font-size: 13px; color: #475569; margin-top: 8px; }
</style>
</head>
<body>
<div class="container">
  <div class="top-bar">
    <h1>⚖️ 封閉式法拍函文 PDF 擷取系統（對接法拍管理系統）</h1>
    <div>
      <span class="badge">純本機離線（127.0.0.1・不連網・不落地存檔）</span>
      {% if ocr_available %}
        <span class="badge badge-ocr-on">離線 OCR：已啟用（PDF / JPG / PNG）</span>
      {% else %}
        <span class="badge badge-ocr-off">離線 OCR：未啟用（{{ ocr_error or '未安裝 rapidocr-onnxruntime' }}）</span>
      {% endif %}
    </div>
  </div>

  <div class="upload-area" id="dropZone">
    <div style="font-size: 16px; font-weight: bold; margin-bottom: 8px;">
      選擇或拖曳法院法拍公文檔案（支援 .pdf、.jpg、.jpeg、.png，可一次多選）
    </div>
    <input type="file" id="uploadFiles" accept=".pdf,.jpg,.jpeg,.png" multiple onchange="updateFilePreview()">
    <div id="filePreview" class="file-preview"></div>

    <div class="options-row">
      <label style="font-size: 14px; cursor: pointer;">
        <input type="checkbox" id="westernDate" checked> 日期轉為西元格式 YYYY-MM-DD（供法拍系統直接匯入）
      </label>
      <label style="font-size: 14px; cursor: pointer;">
        <input type="checkbox" id="includeExtraInOther"> 「其他」欄自動附記面積、承辦股手機與完整發文字號
      </label>
      <label style="font-size: 14px; cursor: pointer;">
        <input type="checkbox" id="mergeImages" checked> 多張圖片依檔名自然排序合併解析
      </label>
    </div>

    <div class="controls">
      <button class="btn-primary" id="btnParse" onclick="uploadAndParse()">開始離線掃描擷取</button>
      <button class="btn-stop" id="btnStop" onclick="cancelParsing()">⏹️ 立即中止解析</button>
    </div>
    <div class="hint">
      提示：解析完成後，下方表格所有欄位皆可<strong>直接點選微調或補填「收文號」</strong>，修改後直接匯出 Excel 即可。
    </div>
  </div>

  <div id="progressPanel" class="progress-panel">
    <div style="display:flex; justify-content:space-between; font-weight:bold; font-size:14px;">
      <span id="progressStage">準備中...</span>
      <span id="progressPercent">0%</span>
    </div>
    <div class="progress-bar-bg"><div id="progressBarFill" class="progress-bar-fill"></div></div>
    <div id="progressDetail" style="font-size:13px; color:#1e40af;">正在初始化背景解析引擎...</div>
  </div>

  <div id="statusBox" class="status-msg"></div>

  <details id="ocrDebugBox" class="ocr-debug-box">
    <summary style="cursor: pointer; font-weight: bold; font-size: 13px; color: #334155;">
      🔍 檢視本次離線 OCR 辨識原文（僅存於記憶體）
    </summary>
    <pre id="ocrDebugText"></pre>
  </details>

  <div class="toolbar">
    <div id="summaryText" style="font-weight: bold; color: #334155;">尚未載入資料</div>
    <div style="display: flex; gap: 10px; flex-wrap: wrap;">
      <button class="btn-export" id="btnExportXls" onclick="exportExcel('xls')" disabled>📥 匯出 EXCEL (.xls)</button>
      {% if openpyxl_available %}
        <button class="btn-export-xlsx" id="btnExportXlsx" onclick="exportExcel('xlsx')" disabled>📥 匯出 EXCEL (.xlsx)</button>
      {% endif %}
      <button class="btn-clear" id="btnClear" onclick="clearMemory()" disabled>🗑️ 清除記憶體資料</button>
    </div>
  </div>

  <div class="table-wrap">
    <table>
      <thead>
        <tr>
          <th>序</th>
          {% for key, label in fields %}
            <th>{{ label }}</th>
          {% endfor %}
        </tr>
      </thead>
      <tbody id="resultBody">
        <tr><td colspan="{{ fields|length + 1 }}" style="text-align:center; color:#94a3b8; padding:28px;">尚無擷取資料</td></tr>
      </tbody>
    </table>
  </div>
</div>

<script>
  const FIELD_KEYS = {{ field_keys | tojson }};
  let currentRows = [];
  let activeTaskId = null;
  let pollTimer = null;

  const dropZone = document.getElementById("dropZone");
  const fileInput = document.getElementById("uploadFiles");

  dropZone.addEventListener("dragover", (e) => { e.preventDefault(); dropZone.classList.add("dragover"); });
  dropZone.addEventListener("dragleave", () => dropZone.classList.remove("dragover"));
  dropZone.addEventListener("drop", (e) => {
    e.preventDefault();
    dropZone.classList.remove("dragover");
    if (e.dataTransfer.files.length > 0) {
      fileInput.files = e.dataTransfer.files;
      updateFilePreview();
    }
  });

  function naturalCompare(a, b) {
    return a.localeCompare(b, undefined, { numeric: true, sensitivity: "base" });
  }

  function escapeHtml(str) {
    return String(str || "")
      .replace(/&/g, "&amp;").replace(/</g, "&lt;")
      .replace(/>/g, "&gt;").replace(/"/g, "&quot;");
  }

  function updateFilePreview() {
    const preview = document.getElementById("filePreview");
    const files = Array.from(fileInput.files || []);
    if (files.length === 0) {
      preview.style.display = "none";
      preview.innerHTML = "";
      return;
    }
    const pdfs = files.filter(f => f.name.toLowerCase().endsWith(".pdf"));
    const imgs = files.filter(f => /\.(jpg|jpeg|png)$/i.test(f.name)).sort((a, b) => naturalCompare(a.name, b.name));
    let html = `<strong>已選取 ${files.length} 個檔案：</strong>`;
    if (pdfs.length > 0) html += `<div style="margin-top:4px;">📄 PDF (${pdfs.length} 份)：${pdfs.map(f => escapeHtml(f.name)).join("、")}</div>`;
    if (imgs.length > 0) html += `<div style="margin-top:4px;">🖼️ 圖片 (${imgs.length} 張)：${imgs.map((f, i) => `(${i + 1}) ${escapeHtml(f.name)}`).join(" → ")}</div>`;
    preview.innerHTML = html;
    preview.style.display = "block";
  }

  function showStatus(msg, type) {
    const box = document.getElementById("statusBox");
    box.className = "status-msg status-" + type;
    box.innerText = msg;
    box.style.display = "block";
  }

  async function uploadAndParse() {
    const files = fileInput.files;
    if (!files || files.length === 0) {
      showStatus("請先選擇至少一份法拍公文 PDF 或 JPG / PNG 檔案。", "warn");
      return;
    }

    const formData = new FormData();
    for (let i = 0; i < files.length; i++) formData.append("upload_files", files[i]);
    formData.append("merge_images", document.getElementById("mergeImages").checked ? "1" : "0");
    formData.append("western_date", document.getElementById("westernDate").checked ? "1" : "0");
    formData.append("include_extra_in_other", document.getElementById("includeExtraInOther").checked ? "1" : "0");

    document.getElementById("btnParse").disabled = true;
    document.getElementById("btnStop").style.display = "inline-block";
    document.getElementById("btnStop").disabled = false;
    document.getElementById("statusBox").style.display = "none";
    document.getElementById("progressPanel").style.display = "block";
    document.getElementById("progressStage").innerText = "正在傳送檔案至本機記憶體...";
    document.getElementById("progressPercent").innerText = "0%";
    document.getElementById("progressBarFill").style.width = "0%";

    try {
      const resp = await fetch("/parse", { method: "POST", body: formData });
      const data = await resp.json();
      if (!resp.ok || data.error) {
        finishParsingUI();
        showStatus("啟動解析失敗：" + (data.error || "未知錯誤"), "err");
        return;
      }
      activeTaskId = data.task_id;
      pollTaskStatus();
    } catch (err) {
      finishParsingUI();
      showStatus("無法連線至本機伺服器，請確認黑色終端機視窗仍開啟中。", "err");
    }
  }

  function finishParsingUI() {
    if (pollTimer) { clearTimeout(pollTimer); pollTimer = null; }
    activeTaskId = null;
    document.getElementById("btnParse").disabled = false;
    document.getElementById("btnStop").style.display = "none";
    document.getElementById("progressPanel").style.display = "none";
  }

  async function pollTaskStatus() {
    if (!activeTaskId) return;
    try {
      const resp = await fetch("/status/" + encodeURIComponent(activeTaskId));
      const data = await resp.json();

      if (data.status === "running") {
        const pct = Math.min(99, Math.round(((data.current || 0) / (data.total || 1)) * 100));
        document.getElementById("progressStage").innerText = data.stage || "解析中...";
        document.getElementById("progressPercent").innerText = pct + "%";
        document.getElementById("progressBarFill").style.width = pct + "%";
        document.getElementById("progressDetail").innerText = data.detail || "";
        pollTimer = setTimeout(pollTaskStatus, 1000);
        return;
      }

      finishParsingUI();
      if (data.status === "error") {
        showStatus("解析發生錯誤：" + (data.error || "未知錯誤"), "err");
        return;
      }

      currentRows = data.rows || [];
      renderTable(currentRows);

      const debugBox = document.getElementById("ocrDebugBox");
      const debugText = document.getElementById("ocrDebugText");
      if (data.ocr_logs && data.ocr_logs.length > 0) {
        debugText.innerText = data.ocr_logs.join("\n\n");
        debugBox.style.display = "block";
      } else {
        debugBox.style.display = "none";
        debugText.innerText = "";
      }

      const elapsedStr = data.elapsed ? `（總耗時 ${data.elapsed} 秒）` : "";
      const ocrInfo = data.ocr_page_count ? `，其中 ${data.ocr_page_count} 頁透過離線 OCR 辨識` : "";
      if (data.warnings && data.warnings.length > 0) {
        showStatus(`解析完成${elapsedStr}，共擷取 ${currentRows.length} 筆${ocrInfo}，提醒：\n` + data.warnings.join("\n"), "warn");
      } else {
        showStatus(`✅ 離線解析完成${elapsedStr}！共擷取 ${currentRows.length} 筆標的${ocrInfo}（可直接點選儲存格編修後匯出）。`, "info");
      }
    } catch (err) {
      pollTimer = setTimeout(pollTaskStatus, 1500);
    }
  }

  async function cancelParsing() {
    if (!activeTaskId) return;
    document.getElementById("btnStop").disabled = true;
    document.getElementById("progressStage").innerText = "正在安全中止並釋放記憶體...";
    try { await fetch("/cancel/" + encodeURIComponent(activeTaskId), { method: "POST" }); } catch (e) {}
  }

  function onCellEdit(rowIdx, key, el) {
    if (currentRows[rowIdx]) {
      currentRows[rowIdx][key] = el.innerText.trim();
    }
  }

  function renderTable(rows) {
    const tbody = document.getElementById("resultBody");
    const summary = document.getElementById("summaryText");
    const btnXls = document.getElementById("btnExportXls");
    const btnXlsx = document.getElementById("btnExportXlsx");
    const btnClear = document.getElementById("btnClear");

    if (!rows || rows.length === 0) {
      tbody.innerHTML = `<tr><td colspan="${FIELD_KEYS.length + 1}" style="text-align:center; color:#94a3b8; padding:28px;">尚無擷取資料</td></tr>`;
      summary.innerText = "共 0 筆資料";
      btnXls.disabled = true;
      if (btnXlsx) btnXlsx.disabled = true;
      btnClear.disabled = true;
      return;
    }

    tbody.innerHTML = rows.map((r, rIdx) => {
      const cells = FIELD_KEYS.map(k =>
        `<td contenteditable="true" onblur="onCellEdit(${rIdx}, '${k}', this)">${escapeHtml(r[k] || "")}</td>`
      ).join("");
      return `<tr><td>${rIdx + 1}</td>${cells}</tr>`;
    }).join("");

    summary.innerText = `共擷取 ${rows.length} 筆標的（可直接點擊任一儲存格微調內容，再按匯出 Excel）`;
    btnXls.disabled = false;
    if (btnXlsx) btnXlsx.disabled = false;
    btnClear.disabled = false;
  }

  async function exportExcel(fmt) {
    if (!currentRows || currentRows.length === 0) return;
    try {
      const resp = await fetch("/export/" + fmt, {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ rows: currentRows }),
      });
      if (!resp.ok) {
        showStatus("匯出失敗：" + await resp.text(), "err");
        return;
      }
      const blob = await resp.blob();
      const cd = resp.headers.get("Content-Disposition") || "";
      let filename = "法拍案件匯入_" + new Date().toISOString().slice(0, 10) + "." + fmt;
      const m = cd.match(/filename\*=UTF-8''([^;]+)/i);
      if (m) filename = decodeURIComponent(m[1]);

      const url = URL.createObjectURL(blob);
      const a = document.createElement("a");
      a.href = url;
      a.download = filename;
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      URL.revokeObjectURL(url);
    } catch (err) {
      showStatus("匯出過程發生錯誤，請確認本機伺服器運作中。", "err");
    }
  }

  async function clearMemory() {
    if (!confirm("確定要立即清除目前所有擷取資料並釋放記憶體嗎？")) return;
    await fetch("/clear", { method: "POST" });
    currentRows = [];
    fileInput.value = "";
    updateFilePreview();
    renderTable([]);
    document.getElementById("ocrDebugBox").style.display = "none";
    document.getElementById("ocrDebugText").innerText = "";
    showStatus("已徹底清除記憶體中所有資料。", "info");
  }
</script>
</body>
</html>
"""


@app.route("/", methods=["GET"])
def index():
    return render_template_string(
        HTML_TEMPLATE,
        ocr_available=OCR_AVAILABLE,
        ocr_error=OCR_ERROR_MSG,
        openpyxl_available=OPENPYXL_AVAILABLE,
        fields=TARGET_FIELDS,
        field_keys=[k for k, _lbl in TARGET_FIELDS],
    )


@app.route("/parse", methods=["POST"])
def start_parse_uploads():
    files = request.files.getlist("upload_files")
    if not files:
        return jsonify({"error": "未收到任何檔案"}), 400

    merge_images = request.form.get("merge_images") == "1"
    western_date = request.form.get("western_date") == "1"
    include_extra_in_other = request.form.get("include_extra_in_other") == "1"

    pdf_items = []
    image_items = []
    for f in files:
        fname = f.filename or ""
        lower_name = fname.lower()
        if lower_name.endswith(ALLOWED_PDF_EXTS):
            pdf_items.append((fname, f.read()))
        elif lower_name.endswith(ALLOWED_IMG_EXTS):
            image_items.append((fname, f.read()))

    if not pdf_items and not image_items:
        return jsonify({"error": "未收到支援的檔案格式（僅支援 PDF / JPG / PNG）"}), 400

    task_id = str(uuid.uuid4())
    with STATE_LOCK:
        TASKS_STORE.clear()
        TASKS_STORE[task_id] = {
            "status": "running",
            "current": 0,
            "total": max(1, len(pdf_items) + len(image_items)),
            "stage": "啟動中...",
            "detail": "正在準備解析法拍函文...",
            "elapsed": 0.0,
            "cancel": False,
            "session_id": None,
            "rows": [],
            "warnings": [],
            "ocr_logs": [],
            "ocr_page_count": 0,
            "error": None,
        }

    worker = threading.Thread(
        target=_background_parse_worker,
        args=(
            task_id,
            pdf_items,
            image_items,
            merge_images,
            western_date,
            include_extra_in_other,
        ),
        daemon=True,
    )
    worker.start()
    return jsonify({"task_id": task_id})


@app.route("/status/<task_id>", methods=["GET"])
def get_task_status(task_id):
    with STATE_LOCK:
        task = TASKS_STORE.get(task_id)
        if not task:
            return jsonify({"status": "error", "error": "找不到該解析任務"}), 404
        return jsonify(dict(task))


@app.route("/cancel/<task_id>", methods=["POST"])
def cancel_task(task_id):
    with STATE_LOCK:
        if task_id in TASKS_STORE:
            TASKS_STORE[task_id]["cancel"] = True
            return jsonify({"status": "cancelling"})
    return jsonify({"status": "not_found"}), 404


@app.route("/export/<fmt>", methods=["POST"])
def export_excel(fmt):
    payload = request.get_json(silent=True) or {}
    rows = payload.get("rows")
    if not rows:
        return "找不到可匯出的資料，請重新上傳解析。", 400

    # 嚴格依白名單欄位過濾，防止夾帶非目標欄位
    clean_rows = [{k: str(r.get(k, "")) for k, _lbl in TARGET_FIELDS} for r in rows]
    timestamp = time.strftime("%Y%m%d_%H%M%S")

    if fmt == "xlsx":
        if not OPENPYXL_AVAILABLE:
            return "本機尚未安裝 openpyxl，請改用 .xls 匯出或執行 pip install openpyxl。", 400
        stream = build_xlsx_bytes(clean_rows)
        filename = f"法拍案件匯入_{timestamp}.xlsx"
        return send_file(
            stream,
            as_attachment=True,
            download_name=filename,
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )

    stream = build_xls_bytes(clean_rows)
    filename = f"法拍案件匯入_{timestamp}.xls"
    return send_file(
        stream,
        as_attachment=True,
        download_name=filename,
        mimetype="application/vnd.ms-excel",
    )


@app.route("/clear", methods=["POST"])
def clear_memory():
    with STATE_LOCK:
        MEMORY_STORE.clear()
        OCR_DEBUG_STORE.clear()
        TASKS_STORE.clear()
    gc.collect()
    return jsonify({"status": "cleared"})


if __name__ == "__main__":
    print("=" * 68)
    print("⚖️ 封閉式法拍函文 PDF 擷取系統已啟動（對接法拍管理系統）")
    print("👉 請用瀏覽器開啟：http://127.0.0.1:5000")
    print(f"🔎 本機離線 OCR 狀態：{'已啟用' if OCR_AVAILABLE else '未啟用 - ' + OCR_ERROR_MSG}")
    print(f"📊 Excel 匯出支援：.xls" + (" / .xlsx" if OPENPYXL_AVAILABLE else ""))
    print("🛑 結束使用時請按 Ctrl + C 關閉，記憶體資料將自動清空")
    print("=" * 68)
    app.run(host="127.0.0.1", port=5000, debug=False)