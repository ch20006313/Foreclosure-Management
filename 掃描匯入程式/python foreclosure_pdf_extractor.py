import gc
import io
import os
import re
import threading
import time
import unicodedata
import uuid
import fitz  # PyMuPDF
import xlwt
from flask import Flask, jsonify, render_template_string, request, send_file

# 嘗試載入 openpyxl（支援匯出 .xlsx 以及讀取／自動建立 scan_rules.xlsx 規則表）
try:
    import openpyxl
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    OPENPYXL_AVAILABLE = True
except ImportError:
    OPENPYXL_AVAILABLE = False

# 嘗試載入影像前處理套件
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

# 外部規則表路徑（與程式同資料夾，僅存關鍵字規則、不含任何個資）
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
RULES_XLSX_PATH = os.path.join(BASE_DIR, "scan_rules.xlsx")

# 純記憶體儲存區（上傳文件絕不寫入硬碟）
MEMORY_STORE = {}
OCR_DEBUG_STORE = {}
TASKS_STORE = {}
STATE_LOCK = threading.Lock()
RULES_CACHE = {"mtime": -1, "data": None}

ALLOWED_PDF_EXTS = (".pdf",)
ALLOWED_IMG_EXTS = (".jpg", ".jpeg", ".png")

# 嚴格對應「法拍管理系統」新增案件表單之 26 個匯出欄位（新增「繳費期限」）
TARGET_FIELDS = [
    ("year", "年度"),
    ("month", "月份"),
    ("receipt_no", "收文號"),
    ("division", "股別"),
    ("case_no", "來文函號"),
    ("full_case_no", "完整法院來文函號"),
    ("payment_deadline", "繳費期限"),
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

TAIWAN_COUNTIES = (
    "臺北市", "台北市", "新北市", "桃園市", "臺中市", "台中市", "臺南市", "台南市",
    "高雄市", "基隆市", "新竹市", "嘉義市", "新竹縣", "苗栗縣", "彰化縣", "南投縣",
    "雲林縣", "嘉義縣", "屏東縣", "宜蘭縣", "花蓮縣", "臺東縣", "台東縣", "澎湖縣",
    "金門縣", "連江縣"
)

COLON_FLEX = r"[\s：:;；\.．]*"

# ==================== 預設規則表定義（自動生成 scan_rules.xlsx 用） ====================
DEFAULT_TEXT_RULES = [
    # (規則類型, 比對關鍵字(支援*代表任意單字), 替換結果, 備註)
    ("債權人別名", "倩耀人", "債權人", "OCR 常見誤判 -> 視為債權人"),
    ("債權人別名", "倩*人", "債權人", "萬用字元 * 代表任意 1 字"),
    ("債權人別名", "*耀人", "債權人", "萬用字元 * 代表任意 1 字（自動排除所有權人）"),
    ("債權人別名", "倩槿人", "債權人", "OCR 常見誤判 -> 視為債權人"),
    ("債權人別名", "*槿人", "債權人", "萬用字元 * 代表任意 1 字（自動排除所有權人）"),
    ("排除字眼", "寄送地址:", "", "自動排除半形／全形冒號「寄送地址:」「寄送地址：」"),
    ("一般替換", "司熟", "司執", "修正 OCR 將「司執」誤認成「司熟」"),
    ("一般替換", "民熟", "民執", "修正 OCR 將「民執」誤認成「民熟」"),
]

DEFAULT_UNIT_RULES = [
    # (優先順序, 位置條件, 錨點關鍵字, 比對關鍵字, 對應估價單位, 備註)
    (1, "錨點前方", "估價師,事務所", "兆豐", "兆豐", "估價師／事務所前方出現兆豐"),
    (2, "錨點前方", "估價師,事務所", "詠曜,詠耀,綠景", "詠耀", "估價師／事務所前方出現詠曜或綠景"),
    (3, "錨點後方", "立固", "黃,珮,榛", "立固（黃估）", "立固後方出現黃／珮／榛"),
    (4, "錨點後方", "立固", "鄭,清,中", "立固（鄭估）", "立固後方出現鄭／清／中"),
    (5, "錨點後方", "立固", "林,志", "立固（林估）", "立固後方出現林／志"),
    (6, "錨點後方", "估價師,事務所", "黃,珮,榛", "立固（黃估）", "估價師／事務所後方出現黃／珮／榛"),
    (7, "錨點後方", "估價師,事務所", "鄭,中", "立固（鄭估）", "估價師／事務所後方出現鄭／中（避開蘇文清之清字）"),
    (8, "錨點後方", "估價師,事務所", "林,志", "立固（林估）", "估價師／事務所後方出現林／志"),
    (9, "錨點後方", "估價師,事務所", "蘇,文", "兆豐", "估價師／事務所後方出現蘇／文"),
    (10, "錨點後方", "估價師,事務所", "蔡,忠,宗", "詠耀", "估價師／事務所後方出現蔡／忠／宗"),
    (11, "錨點後方", "估價師,事務所", "清", "立固（鄭估）", "僅剩「清」字時之備援（可依需求改為兆豐）"),
    (12, "全文包含", "", "立固", "立固（鄭估）", "僅出現立固未見估價師姓名時之預設"),
]

DEFAULT_PARAM_RULES = [
    # (設定項目, 關鍵字清單(逗號分隔), 說明)
    ("繳費期限觸發詞", "文到,繳納費用,繳納鑑定費,預繳費用", "內文出現這些詞時，自動擷取對應之「N日內」填入繳費期限"),
    ("受文者轉查內文詞", "行文單位,如正副本,如列", "受文者出現這些詞時，改掃描全文含估價師／事務所之段落判定單位"),
]


def _split_keywords(val: str) -> list:
    if not val:
        return []
    parts = re.split(r"[,，、;；\n]+", str(val))
    return [p.strip() for p in parts if p.strip()]


def _wildcard_to_regex(pattern_str: str) -> str:
    """將規則表內的關鍵字（支援 * 單字萬用字元、全半形冒號）轉為正則表達式"""
    s = unicodedata.normalize("NFKC", str(pattern_str or "")).strip()
    if not s:
        return ""
    tokens = []
    for ch in s:
        if ch in ("*", "＊"):
            tokens.append(r"[\u4e00-\u9fffA-Za-z0-9]")
        elif ch in (":", "："):
            tokens.append(r"[：:]")
        else:
            tokens.append(re.escape(ch))
    return r"\s*".join(tokens)


def _build_default_rules_dict() -> dict:
    return {
        "text_rules": [
            {"rule_type": r[0], "pattern": r[1], "replacement": r[2], "note": r[3]}
            for r in DEFAULT_TEXT_RULES
        ],
        "unit_rules": [
            {
                "priority": int(r[0]),
                "position": r[1],
                "anchors": _split_keywords(r[2]),
                "keywords": _split_keywords(r[3]),
                "unit": r[4],
                "note": r[5],
            }
            for r in DEFAULT_UNIT_RULES
        ],
        "deadline_triggers": _split_keywords(DEFAULT_PARAM_RULES[0][1]),
        "recipient_fallback_triggers": _split_keywords(DEFAULT_PARAM_RULES[1][1]),
        "source": "內建預設規則",
    }


def _create_rules_xlsx_workbook() -> "openpyxl.Workbook":
    wb = openpyxl.Workbook()
    thin = Side(border_style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    header_fill = PatternFill(start_color="1E3A8A", end_color="1E3A8A", fill_type="solid")
    header_font = Font(name="微軟正黑體", size=11, bold=True, color="FFFFFF")
    cell_font = Font(name="微軟正黑體", size=11)

    def _fill_sheet(ws, headers, rows, widths):
        ws.row_dimensions[1].height = 26
        for c_idx, h in enumerate(headers, start=1):
            cell = ws.cell(row=1, column=c_idx, value=h)
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = border
            ws.column_dimensions[openpyxl.utils.get_column_letter(c_idx)].width = widths[c_idx - 1]
        for r_idx, row_vals in enumerate(rows, start=2):
            ws.row_dimensions[r_idx].height = 22
            for c_idx, val in enumerate(row_vals, start=1):
                cell = ws.cell(row=r_idx, column=c_idx, value=val)
                cell.font = cell_font
                cell.alignment = Alignment(vertical="center", wrap_text=True)
                cell.border = border

    ws1 = wb.active
    ws1.title = "1_字詞替換與排除"
    _fill_sheet(
        ws1,
        ["規則類型", "比對關鍵字(支援*萬用字元)", "替換結果(排除請留空)", "備註"],
        DEFAULT_TEXT_RULES,
        [16, 28, 22, 46],
    )

    ws2 = wb.create_sheet("2_估價單位規則")
    _fill_sheet(
        ws2,
        ["優先順序", "位置條件", "錨點關鍵字(逗號分隔)", "比對關鍵字(逗號分隔)", "對應估價單位", "備註"],
        DEFAULT_UNIT_RULES,
        [12, 14, 24, 24, 18, 44],
    )

    ws3 = wb.create_sheet("3_繳費期限與參數")
    _fill_sheet(
        ws3,
        ["設定項目", "關鍵字清單(逗號分隔)", "說明"],
        DEFAULT_PARAM_RULES,
        [22, 42, 54],
    )
    return wb


def ensure_rules_xlsx_exists():
    """若程式同資料夾尚無 scan_rules.xlsx，自動建立一份預填完整規則之 Excel 表單"""
    if not OPENPYXL_AVAILABLE:
        return False
    if not os.path.exists(RULES_XLSX_PATH):
        wb = _create_rules_xlsx_workbook()
        wb.save(RULES_XLSX_PATH)
        wb.close()
        print(f"📋 已自動建立外部規則表：{RULES_XLSX_PATH}")
    return True


def _parse_rules_from_workbook(wb) -> dict:
    """從 openpyxl Workbook 解析三張規則工作表"""
    rules = _build_default_rules_dict()

    # Sheet 1：字詞替換與排除
    s1_name = next((n for n in wb.sheetnames if "替換" in n or "排除" in n or n.startswith("1")), None)
    if s1_name:
        ws1 = wb[s1_name]
        parsed_text = []
        for row in ws1.iter_rows(min_row=2, values_only=True):
            if not row or not any(row):
                continue
            r_type = str(row[0] or "").strip()
            pat = str(row[1] or "").strip()
            rep = str(row[2] or "").strip() if len(row) > 2 else ""
            note = str(row[3] or "").strip() if len(row) > 3 else ""
            if r_type and pat:
                parsed_text.append({
                    "rule_type": r_type,
                    "pattern": pat,
                    "replacement": rep,
                    "note": note,
                })
        if parsed_text:
            rules["text_rules"] = parsed_text

    # Sheet 2：估價單位判定規則
    s2_name = next((n for n in wb.sheetnames if "單位" in n or n.startswith("2")), None)
    if s2_name:
        ws2 = wb[s2_name]
        parsed_units = []
        for idx, row in enumerate(ws2.iter_rows(min_row=2, values_only=True), start=1):
            if not row or not any(row):
                continue
            try:
                prio = int(row[0]) if row[0] not in (None, "") else idx * 10
            except Exception:
                prio = idx * 10
            pos = str(row[1] or "錨點後方").strip()
            anchors = _split_keywords(row[2] if len(row) > 2 else "")
            kws = _split_keywords(row[3] if len(row) > 3 else "")
            unit = str(row[4] or "").strip() if len(row) > 4 else ""
            note = str(row[5] or "").strip() if len(row) > 5 else ""
            if unit and kws:
                parsed_units.append({
                    "priority": prio,
                    "position": pos,
                    "anchors": anchors,
                    "keywords": kws,
                    "unit": unit,
                    "note": note,
                })
        if parsed_units:
            parsed_units.sort(key=lambda x: x["priority"])
            rules["unit_rules"] = parsed_units

    # Sheet 3：繳費期限與參數
    s3_name = next((n for n in wb.sheetnames if "繳費" in n or "參數" in n or n.startswith("3")), None)
    if s3_name:
        ws3 = wb[s3_name]
        for row in ws3.iter_rows(min_row=2, values_only=True):
            if not row or not any(row):
                continue
            key = str(row[0] or "").strip()
            vals = _split_keywords(row[1] if len(row) > 1 else "")
            if "繳費期限" in key and vals:
                rules["deadline_triggers"] = vals
            elif "行文單位" in key or "受文者" in key:
                if vals:
                    rules["recipient_fallback_triggers"] = vals

    rules["source"] = "scan_rules.xlsx"
    return rules


def load_scan_rules(force: bool = False) -> dict:
    """載入最新 scan_rules.xlsx（偵測檔案修改時間自動熱重載，免重啟程式）"""
    if not OPENPYXL_AVAILABLE:
        return _build_default_rules_dict()

    ensure_rules_xlsx_exists()
    try:
        mtime = os.path.getmtime(RULES_XLSX_PATH)
        if not force and RULES_CACHE["data"] is not None and RULES_CACHE["mtime"] == mtime:
            return RULES_CACHE["data"]

        wb = openpyxl.load_workbook(RULES_XLSX_PATH, data_only=True)
        try:
            rules = _parse_rules_from_workbook(wb)
        finally:
            wb.close()

        RULES_CACHE["mtime"] = mtime
        RULES_CACHE["data"] = rules
        return rules
    except Exception as exc:
        print(f"⚠️ 讀取 scan_rules.xlsx 失敗，改用內建預設規則：{exc}")
        return _build_default_rules_dict()


def get_rules_summary(rules: dict) -> dict:
    return {
        "source": rules.get("source", "內建預設規則"),
        "text_rule_count": len(rules.get("text_rules", [])),
        "unit_rule_count": len(rules.get("unit_rules", [])),
        "deadline_trigger_count": len(rules.get("deadline_triggers", [])),
    }


def _apply_text_rules_to_lines(all_lines: list, rules: dict) -> list:
    """依規則表執行：1. 排除整列  2. 排除字眼  3. 債權人／債務人別名正規化  4. 一般字詞替換"""
    text_rules = rules.get("text_rules", [])
    if not text_rules:
        return list(all_lines)

    exclude_line_pats = []
    exclude_phrase_pats = []
    creditor_alias_pats = []
    debtor_alias_pats = []
    general_replace_pats = []

    for r in text_rules:
        r_type = r.get("rule_type", "")
        pat_rx = _wildcard_to_regex(r.get("pattern", ""))
        if not pat_rx:
            continue
        rep = r.get("replacement", "")

        if r_type == "排除整列":
            exclude_line_pats.append(pat_rx)
        elif r_type == "排除字眼":
            exclude_phrase_pats.append(pat_rx)
        elif r_type == "債權人別名":
            # 防止 *耀人 / *槿人 誤將「所有權人／抵押權人」改寫
            safe_rx = r"(?<!所)(?<!抵)" + pat_rx
            creditor_alias_pats.append((safe_rx, rep or "債權人"))
        elif r_type == "債務人別名":
            debtor_alias_pats.append((pat_rx, rep or "債務人"))
        elif r_type in ("一般替換", "替換為標準詞"):
            general_replace_pats.append((pat_rx, rep))

    cleaned_lines = []
    for line in all_lines:
        ln = line
        if any(re.search(rx, ln) for rx in exclude_line_pats):
            continue
        for rx in exclude_phrase_pats:
            ln = re.sub(rx, "", ln)
        for rx, rep in creditor_alias_pats:
            ln = re.sub(rx, rep, ln)
        for rx, rep in debtor_alias_pats:
            ln = re.sub(rx, rep, ln)
        for rx, rep in general_replace_pats:
            ln = re.sub(rx, rep, ln)
        ln = ln.strip()
        if ln:
            cleaned_lines.append(ln)

    return cleaned_lines


def _apply_exclusion_to_value(val: str, rules: dict) -> str:
    """再次確保單一欄位值不包含規則表指定的「排除字眼」"""
    if not val:
        return ""
    out = val
    for r in rules.get("text_rules", []):
        if r.get("rule_type") == "排除字眼":
            rx = _wildcard_to_regex(r.get("pattern", ""))
            if rx:
                out = re.sub(rx, "", out)
    return out.strip()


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


def _cn_to_arabic_num(token: str) -> str:
    """將中文數字（一～三十）或全形數字轉為半形阿拉伯數字"""
    s = unicodedata.normalize("NFKC", str(token or "")).strip()
    if s.isdigit():
        return str(int(s))
    cn_map = {"零": 0, "〇": 0, "一": 1, "二": 2, "兩": 2, "三": 3, "四": 4, "五": 5, "六": 6, "七": 7, "八": 8, "九": 9}
    if s == "十":
        return "10"
    if "十" in s:
        parts = s.split("十", 1)
        tens = cn_map.get(parts[0], 1) if parts[0] else 1
        ones = cn_map.get(parts[1], 0) if parts[1] else 0
        return str(tens * 10 + ones)
    if s in cn_map:
        return str(cn_map[s])
    return s


def _preprocess_image_for_ocr(img_bytes: bytes) -> tuple:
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
    """純文字重組持分，絕不相除或約分"""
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


def _match_appraisal_unit_from_text(raw_text: str, rules: dict) -> str:
    """
    依 scan_rules.xlsx「2_估價單位規則」由高到低優先順序比對：
    - 自動排除「地政事務所／戶政事務所」避免誤觸「事務所」錨點
    - 錨點後方視窗遇到「設／住／地址／電話／E-MAIL／主旨／說明」即截斷，避免誤抓路名中的「中、林、文、清」
    """
    if not raw_text:
        return ""
    compact = re.sub(r"\s+", "", unicodedata.normalize("NFKC", raw_text))
    # 剔除非估價類事務所，避免「屏東縣枋寮地政事務所」誤判
    safe_compact = re.sub(r"(?:地政|戶政|律師|會計師|建築師|代書)事務所", "", compact)

    stop_after_re = re.compile(r"(?:設|住|地址|寄送|電話|TEL|E-MAIL|EMAIL|信箱|傳真|發文|主旨|說明|正本|副本|。|；)")
    stop_before_re = re.compile(r"(?:[：:。；\n]|受文者|正本|副本|主旨|說明)")

    for rule in rules.get("unit_rules", []):
        pos = rule.get("position", "錨點後方")
        anchors = rule.get("anchors", [])
        keywords = rule.get("keywords", [])
        target_unit = rule.get("unit", "")
        if not target_unit or not keywords:
            continue

        if pos == "全文包含" or not anchors:
            if any(kw in safe_compact for kw in keywords):
                return target_unit
            continue

        for anc in anchors:
            if not anc:
                continue
            for m in re.finditer(re.escape(anc), safe_compact):
                start, end = m.start(), m.end()

                if pos in ("錨點後方", "錨點前後"):
                    after_seg = safe_compact[end : end + 26]
                    m_stop = stop_after_re.search(after_seg)
                    if m_stop:
                        after_seg = after_seg[: m_stop.start()]
                    if any(kw in after_seg for kw in keywords):
                        return target_unit

                if pos in ("錨點前方", "錨點前後"):
                    before_seg = safe_compact[max(0, start - 22) : start]
                    # 僅保留最近一個標點／欄位名之後的區段
                    stop_matches = list(stop_before_re.finditer(before_seg))
                    if stop_matches:
                        before_seg = before_seg[stop_matches[-1].end() :]
                    if any(kw in before_seg for kw in keywords):
                        return target_unit

    return ""


def _resolve_appraisal_unit(all_lines: list, full_text: str, rules: dict) -> str:
    """
    判定估價單位：
    1. 先檢查「受文者」列；若受文者未含「行文單位」等跳過詞且成功命中規則表，直接回傳。
    2. 若受文者出現「行文單位」（或未命中），改掃描全文含「估價師／事務所／立固／兆豐／詠曜／綠景」的段落判定。
    """
    fallback_triggers = rules.get("recipient_fallback_triggers", ["行文單位"])

    m_rec = re.search(r"受\s*文\s*者" + COLON_FLEX + r"([^\n]+)", full_text)
    rec_val = m_rec.group(1).strip() if m_rec else ""
    rec_compact = re.sub(r"\s+", "", rec_val)

    is_generic_recipient = (not rec_compact) or any(t in rec_compact for t in fallback_triggers)

    if not is_generic_recipient:
        matched = _match_appraisal_unit_from_text(rec_val, rules)
        if matched:
            return matched

    # 改由全文含「估價師」、「事務所」（排除地政事務所）或主要單位詞的相關段落判定
    candidate_blocks = []
    total = len(all_lines)
    for idx, ln in enumerate(all_lines):
        c_ln = re.sub(r"\s+", "", ln)
        c_no_land = re.sub(r"(?:地政|戶政)事務所", "", c_ln)
        if any(k in c_no_land for k in ("估價師", "事務所", "立固", "兆豐", "詠曜", "詠耀", "綠景")):
            # 納入本列與下一列（防跨行折斷如「事務所\n(蔡明宗估價師)」）
            snippet = ln + (" " + all_lines[idx + 1] if idx + 1 < total else "")
            candidate_blocks.append(snippet)

    if candidate_blocks:
        matched = _match_appraisal_unit_from_text("\n".join(candidate_blocks), rules)
        if matched:
            return matched

    return "其他" if rec_compact else ""


def _extract_payment_deadline(all_lines: list, rules: dict) -> str:
    """
    擷取「繳費期限」：
    - 當掃描出「文到*日內」、「文到」或「繳納費用」等觸發詞時，擷取對應之「N日內」（例如：5日內）
    - 自動排除「繳費後10日內前往勘估」及「勘估後10日內惠復」
    """
    compact_full = re.sub(r"\s+", "", unicodedata.normalize("NFKC", "\n".join(all_lines)))
    num_pat = r"([0-9]{1,2}|[一二兩三四五六七八九十]{1,3})"
    day_in_pat = rf"{num_pat}[日曰][內内]"

    # 優先 1：直接命中「文到(之日起/後) N日內」
    m_direct = re.search(rf"文到(?:之?[日曰]?起?|後)?{day_in_pat}", compact_full)
    if m_direct:
        return f"{_cn_to_arabic_num(m_direct.group(1))}日內"

    # 優先 2：依「。／；／項目編號」切分句子，尋找含規則表觸發詞之句子中的「N日內」
    triggers = rules.get("deadline_triggers", ["文到", "繳納費用", "繳納鑑定費", "預繳費用"])
    sentences = re.split(r"[。；\n]|(?=[一二三四五六七八九十]+、)|(?=[（(][一二三四五六七八九十]+[）)])", compact_full)

    for sent in sentences:
        if not sent:
            continue
        if not any(tr in sent for tr in triggers):
            continue
        # 剔除與繳費期限無關之「繳費後N日內勘估」「勘估後N日內惠復」子句
        clean_sent = re.sub(r"(?:繳費後|勘估後)[0-9一二兩三四五六七八九十]{1,3}[日曰][內内]", "", sent)
        m_day = re.search(day_in_pat, clean_sent)
        if m_day:
            return f"{_cn_to_arabic_num(m_day.group(1))}日內"

    return ""


def _map_region_and_jurisdiction(court_text: str, fallback_county: str = "") -> tuple:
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


def _parse_foreclosure_header_and_body(all_lines: list, rules: dict, western_date: bool = True) -> dict:
    """
    兩遍式＋規則表驅動之法拍函文主體解析引擎
    """
    # 先套用外部規則表（排除整列、排除字眼如「寄送地址:」、債權人別名如「倩耀人/倩*人/*耀人/倩槿人/*槿人」）
    processed_lines = _apply_text_rules_to_lines(all_lines, rules)
    full_text = "\n".join(processed_lines)
    compact_full = re.sub(r"\s+", "", full_text)

    ZHI = r"[執熟報熱]"
    ZHAI = r"[債價償責借備積偵倩]"
    QUAN = r"[權構灌耀槿]"
    WU = r"[務物移]"

    CREDITOR_VERB_PREFIXES = (
        "應", "如", "得", "請", "未", "繳", "分", "自", "之", "等",
        "於", "對", "與", "依", "經", "已", "向", "就", "為", "或"
    )
    NON_CREDITOR_PHONE_LINE_KWS = (
        "估價師", "事務所", "E-MAIL", "EMAIL", "信箱", "行動電話",
        "承辦股", "傳真", "聯絡方式", "地政", "本院", "九、", "八、", "七、"
    )

    def _clean_creditor_candidate(raw_name: str) -> str:
        s = _apply_exclusion_to_value(raw_name or "", rules)
        s = re.sub(r"\s+", "", unicodedata.normalize("NFKC", s))
        s = re.sub(r"^[：:;；、,，\.]+", "", s)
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
        s = _apply_exclusion_to_value(raw_name or "", rules)
        s = re.sub(r"\s+", "", unicodedata.normalize("NFKC", s))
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
        "payment_deadline": "",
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

        m_fcase = re.search(r"(\d{2,3})司執[全助更]?0*(\d{1,7})字", raw_issue_no)
        if m_fcase:
            info["year"] = str(int(m_fcase.group(1)))
            info["case_no"] = m_fcase.group(2)

    if not info["case_no"]:
        m_case = re.search(rf"(\d{{2,3}})年?度?司{ZHI}[全助更]?字第?0*(\d{{1,7}})號", compact_full)
        if m_case:
            info["year"] = str(int(m_case.group(1)))
            info["case_no"] = m_case.group(2)

    if not info["case_no"] and info["_raw_issue_no"]:
        m_p2_raw = re.search(r"(\d{2,3})[\u4e00-\u9fff]{1,4}?0*(\d{1,7})字第", info["_raw_issue_no"])
        if m_p2_raw:
            info["year"] = str(int(m_p2_raw.group(1)))
            info["case_no"] = m_p2_raw.group(2)

    if not info["case_no"]:
        body_without_issue = compact_full.replace(info["_raw_issue_no"], "") if info["_raw_issue_no"] else compact_full
        m_p2_body = re.search(r"(\d{2,3})年?度?[\u4e00-\u9fff]{1,4}?字第?0*(\d{1,7})號", body_without_issue)
        if m_p2_body:
            info["year"] = str(int(m_p2_body.group(1)))
            info["case_no"] = m_p2_body.group(2)

    prefix = info["_court_prefix"] or default_prefix
    if info["year"] and info["case_no"]:
        info["full_case_no"] = f"{prefix}{info['year']}司執字第{info['case_no']}號"
    elif info["_raw_issue_no"]:
        info["full_case_no"] = info["_raw_issue_no"]

    # 4. 股別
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
        m_div_p2 = re.search(r"院[\u4e00-\u9fff]?[\u4e00-\u9fff]{2}([\u4e00-\u9fff]{1,2})\d{2,3}", info["_raw_issue_no"])
        if m_div_p2:
            info["division"] = m_div_p2.group(1)
        else:
            for ln in reversed(processed_lines):
                m_tail_div = re.match(r"^([\u4e00-\u9fff]{1,2})股$", re.sub(r"\s+", "", ln))
                if m_tail_div:
                    info["division"] = m_tail_div.group(1)
                    break

    # 5. 估價單位（支援「行文單位」自動改查全文估價師／事務所＋外部規則表）
    info["appraisal_unit"] = _resolve_appraisal_unit(processed_lines, full_text, rules)

    # 6. 繳費期限（文到N日內／繳納費用）
    info["payment_deadline"] = _extract_payment_deadline(processed_lines, rules)

    # 7. 主旨 -> 會勘日期與時間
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

    # 8. 承辦股聯絡手機
    m_cphone = re.search(r"股行動電話" + COLON_FLEX + r"(?:[（(][^）)]+[）)])?(09\d{8})", compact_full)
    if m_cphone:
        info["_clerk_phone"] = m_cphone.group(1)

    # 9. 鎖定「說明十（當事人）」段落（嚴格排除說明九估價師電話）
    party_start_idx = -1
    for idx, ln in enumerate(processed_lines):
        c_ln = re.sub(r"\s+", "", ln)
        if any(bad in c_ln for bad in NON_CREDITOR_PHONE_LINE_KWS):
            continue
        if re.search(rf"(?:^[七八九十十一十二]+[、\.])?{ZHAI}{QUAN}人", c_ln) and "務人" not in c_ln:
            m_after = re.search(rf"{ZHAI}{QUAN}人(.+)", c_ln)
            if m_after and m_after.group(1)[0] not in CREDITOR_VERB_PREFIXES:
                party_start_idx = idx

    if party_start_idx < 0:
        for idx, ln in enumerate(processed_lines):
            c_ln = re.sub(r"\s+", "", ln)
            if any(bad in c_ln for bad in NON_CREDITOR_PHONE_LINE_KWS) or "務人" in c_ln:
                continue
            m_p2_line = re.search(r"(?<!所有)(?<!抵押)(?<!買)[權耀槿]人" + COLON_FLEX + r"([\u4e00-\u9fffA-Za-z0-9（）()]+)", c_ln)
            if m_p2_line and m_p2_line.group(1)[0] not in CREDITOR_VERB_PREFIXES:
                party_start_idx = idx

    party_lines = []
    if party_start_idx >= 0:
        for ln in processed_lines[party_start_idx:]:
            c_ln = re.sub(r"\s+", "", ln)
            if re.search(r"^(?:附表|編號|土地|財[產产]所有人|所有人[：:]|\*?鑑定公司應配合)", c_ln):
                break
            if re.search(r"\d{2,3}年?度?[\u4e00-\u9fff]{1,3}字第?\d+號", c_ln):
                break
            party_lines.append(ln)
    else:
        for idx, ln in enumerate(processed_lines):
            if re.search(r"法\s*定\s*代\s*理\s*人|送\s*達\s*代\s*收\s*人|訴\s*訟\s*代\s*理\s*人", ln):
                start_i = idx
                for back in range(1, 4):
                    if idx - back < 0:
                        break
                    prev_c = re.sub(r"\s+", "", processed_lines[idx - back])
                    if any(bad in prev_c for bad in NON_CREDITOR_PHONE_LINE_KWS):
                        break
                    start_i = idx - back
                for j in range(start_i, min(len(processed_lines), idx + 8)):
                    c_ln = re.sub(r"\s+", "", processed_lines[j])
                    if re.search(r"^(?:附表|編號|土地|財[產产]所有人|所有人[：:]|\*?鑑定公司應配合)", c_ln):
                        break
                    if re.search(r"\d{2,3}年?度?[\u4e00-\u9fff]{1,3}字第?\d+號", c_ln):
                        break
                    party_lines.append(processed_lines[j])
                break

    # 10. 債權人 & 債務人（Pass 1 精準 ➔ Pass 2 部分關鍵字「權人／耀人／槿人／務人／所有人」）
    m_parties = re.search(
        rf"{ZHAI}{QUAN}人([\u4e00-\u9fffA-Za-z0-9（）()之、·・]+?)[與興典奥對]{ZHAI}{WU}人([\u4e00-\u9fffA-Za-z0-9（）()之、·・]+?)(?:[間問開閣門]|清[償債]|拍賣|強制|{ZHI}行)",
        compact_full,
    )
    if m_parties:
        info["creditor"] = _clean_creditor_candidate(m_parties.group(1))
        info["debtor"] = _clean_debtor_candidate(m_parties.group(2))

    if not info["debtor"]:
        for ln in processed_lines:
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

    # Pass 2 債權人補搜
    if not info["creditor"]:
        for m_p2_c in re.finditer(
            r"(?<!所有)(?<!抵押)(?<!買)[權耀槿]人([\u4e00-\u9fffA-Za-z0-9（）()之、·・]{2,38}?)務人",
            compact_full,
        ):
            cand = _clean_creditor_candidate(m_p2_c.group(1))
            if cand:
                info["creditor"] = cand
                break

    if not info["creditor"] and party_lines:
        party_text = "\n".join(party_lines)
        m_p2_c10 = re.search(
            r"(?<!所有)(?<!抵押)[權耀槿]\s*人" + COLON_FLEX + r"([\u4e00-\u9fffA-Za-z0-9（）()]+?)(?=\s{2,}|\s*[設住]|\s*法定|\s*送達|\n|$)",
            party_text,
        )
        if m_p2_c10:
            info["creditor"] = _clean_creditor_candidate(m_p2_c10.group(1))

    if not info["creditor"] and party_lines:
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

    # Pass 2 債務人補搜
    if not info["debtor"]:
        for m_p2_d in re.finditer(
            r"務人([\u4e00-\u9fff·・、（）()]{2,18}?)(?=[間問開閣門]|清[償債]|拍賣|強制|.{0,2}行事件|等[人之]|[,，。；])",
            compact_full,
        ):
            cand = _clean_debtor_candidate(m_p2_d.group(1))
            if cand:
                info["debtor"] = cand
                break

    if not info["debtor"]:
        for ln in processed_lines:
            c_ln = re.sub(r"\s+", "", ln)
            m_p2_ow = re.search(r"(?<!共)所有人" + COLON_FLEX + r"([\u4e00-\u9fff·・]{2,15})", c_ln)
            if m_p2_ow:
                cand = _clean_debtor_candidate(m_p2_ow.group(1))
                if cand:
                    info["debtor"] = cand
                    break

    if not info["debtor"]:
        m_p2_d4 = re.search(r"提出([\u4e00-\u9fff·・]{2,15}?)[（(](?:身分|統一|統編)", compact_full)
        if m_p2_d4:
            info["debtor"] = _clean_debtor_candidate(m_p2_d4.group(1))

    # 11. 代理人與聯絡電話（嚴格排除估價師電話）
    if party_lines:
        party_text = "\n".join(party_lines)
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
            info["creditor_agent"] = _apply_exclusion_to_value(re.sub(r"\s+", "", m_agent.group(1)), rules)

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


def _parse_schedule_targets_from_items(page_items_list: list, rules: dict) -> list:
    """座標＋語意雙重解析「附表」標的資料（嚴格避開主旨與當事人段落）"""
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

        if (
            re.match(r"^附表[：:;；]?$", compact)
            or ("財產所有人" in compact)
            or ("財産所有人" in compact)
            or re.search(r"^\d{2,3}年司[執熟報熱]字\d+號", compact)
        ):
            in_schedule = True
            continue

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

        if in_schedule and re.search(r"鑑定公司應配合|應配合事項|^正本[：:]|^副本[：:]", compact):
            in_schedule = False
            table_header_seen = False
            continue

        if not (in_schedule and table_header_seen):
            continue

        if re.search(r"^備考$|最低拍賣|新臺幣|平方公尺|第[一二三四五六七八九十]+頁", compact):
            continue

        if table_mode == "LAND":
            parsed_land = _extract_land_row(r, col_anchors, rules)
            if parsed_land:
                land_targets.append(parsed_land)
        else:
            parsed_bldg = _extract_building_row(r, col_anchors, rules)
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


def _extract_land_row(row_items: list, col_anchors: dict, rules: dict):
    tokens = []
    for it in row_items:
        raw_t = _apply_exclusion_to_value(unicodedata.normalize("NFKC", it["text"]).strip(), rules)
        if not raw_t:
            continue
        tokens.append((it["x_mid"], raw_t))

    joined = " ".join(t for _, t in tokens)
    compact_joined = re.sub(r"\s+", "", joined)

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
        for part in tok.split():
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

    if not (land_no or (county and land_section)):
        return None

    return {
        "county": county,
        "land_section": land_section,
        "land_no": land_no,
        "land_share": land_share,
        "area": area,
    }


def _extract_building_row(row_items: list, col_anchors: dict, rules: dict):
    tokens = []
    for it in row_items:
        t = _apply_exclusion_to_value(unicodedata.normalize("NFKC", it["text"]).strip(), rules)
        if t:
            tokens.append((it["x_mid"], t))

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
        "doorplate": _apply_exclusion_to_value(doorplate, rules),
        "building_no": building_no,
        "building_share": building_share,
        "area": "",
    }


def _assemble_case_rows(header_info: dict, targets: list, include_extra_in_other: bool = False) -> list:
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

        rows.append({
            "year": header_info.get("year", ""),
            "month": header_info.get("month", ""),
            "receipt_no": header_info.get("receipt_no", ""),
            "division": header_info.get("division", ""),
            "case_no": header_info.get("case_no", ""),
            "full_case_no": header_info.get("full_case_no", ""),
            "payment_deadline": header_info.get("payment_deadline", ""),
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
        })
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
    rules: dict,
    western_date: bool = True,
    include_extra_in_other: bool = False,
):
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

        header_info = _parse_foreclosure_header_and_body(all_lines, rules=rules, western_date=western_date)
        targets = _parse_schedule_targets_from_items(page_items_list, rules=rules)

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

                header_ocr = _parse_foreclosure_header_and_body(merged_lines, rules=rules, western_date=western_date)
                for k, v in header_ocr.items():
                    if not header_info.get(k) and v:
                        header_info[k] = v
                if not targets:
                    targets = _parse_schedule_targets_from_items(page_items_list, rules=rules)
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
        # 每次掃描自動讀取最新 scan_rules.xlsx
        rules = load_scan_rules()

        for idx, (fname, pdf_bytes) in enumerate(pdf_items):
            if _is_task_cancelled(task_id):
                break
            try:
                rows, warns, logs, ocr_cnt = parse_foreclosure_pdf(
                    pdf_bytes=pdf_bytes,
                    filename=fname,
                    task_id=task_id,
                    rules=rules,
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
                        header_info = _parse_foreclosure_header_and_body(merged_lines, rules=rules, western_date=western_date)
                        targets = _parse_schedule_targets_from_items(merged_page_items, rules=rules)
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
                                header_info = _parse_foreclosure_header_and_body(p_lines, rules=rules, western_date=western_date)
                                targets = _parse_schedule_targets_from_items([p_items], rules=rules)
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
            rules_summary=get_rules_summary(rules),
        )
    except Exception as exc:
        _update_task(
            task_id,
            status="error",
            error=str(exc),
            elapsed=round(time.time() - start_ts, 1),
        )


def build_xls_bytes(rows: list) -> io.BytesIO:
    """純記憶體建立 .xls（全欄強制文字格式 '@'，確保分數不相除且電話保留前導 0）"""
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
        8, 8, 12, 8, 12, 26, 12, 8, 10, 14,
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
    """純記憶體建立 .xlsx（全欄強制純文字 '@'）"""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "法拍案件匯入清冊"

    thin = Side(border_style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    header_fill = PatternFill(start_color="1E3A8A", end_color="1E3A8A", fill_type="solid")
    header_font = Font(name="微軟正黑體", size=11, bold=True, color="FFFFFF")
    cell_font = Font(name="微軟正黑體", size=11)

    col_widths = [
        8, 8, 12, 8, 12, 26, 12, 8, 10, 14,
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
<title>封閉式法拍函文 PDF 擷取系統（外部規則表驅動版）</title>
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
    max-width: 1560px;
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
    margin-bottom: 14px;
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
  .rules-bar {
    display: flex;
    justify-content: space-between;
    align-items: center;
    flex-wrap: wrap;
    gap: 10px;
    background: #f8fafc;
    border: 1px solid #cbd5e1;
    border-radius: 10px;
    padding: 10px 14px;
    margin-bottom: 16px;
    font-size: 13px;
  }
  .rules-actions { display: flex; gap: 8px; flex-wrap: wrap; align-items: center; }
  .btn-rule {
    padding: 6px 12px;
    border-radius: 7px;
    border: 1px solid #94a3b8;
    background: #ffffff;
    color: #1e293b;
    font-size: 13px;
    font-weight: bold;
    cursor: pointer;
    font-family: inherit;
  }
  .btn-rule:hover { background: #eff6ff; border-color: #2563eb; color: #1d4ed8; }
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
    <h1>⚖️ 封閉式法拍函文 PDF 擷取系統（外部規則表驅動版）</h1>
    <div>
      <span class="badge">純本機離線（127.0.0.1・不連網・上傳檔不落地）</span>
      {% if ocr_available %}
        <span class="badge badge-ocr-on">離線 OCR：已啟用（PDF / JPG / PNG）</span>
      {% else %}
        <span class="badge badge-ocr-off">離線 OCR：未啟用（{{ ocr_error or '未安裝 rapidocr-onnxruntime' }}）</span>
      {% endif %}
    </div>
  </div>

  <!-- 外部規則表管理列 -->
  <div class="rules-bar">
    <div id="rulesInfoText">
      📋 <strong>掃描條件規則表（{{ rules_summary.source }}）</strong>：
      字詞替換／排除 <strong>{{ rules_summary.text_rule_count }}</strong> 條、
      估價單位規則 <strong>{{ rules_summary.unit_rule_count }}</strong> 條、
      繳費期限觸發詞 <strong>{{ rules_summary.deadline_trigger_count }}</strong> 組
      <span style="color:#64748b;">（直接編輯同資料夾 scan_rules.xlsx 存檔即自動生效）</span>
    </div>
    {% if openpyxl_available %}
    <div class="rules-actions">
      <input type="file" id="rulesFileInput" accept=".xlsx" style="display:none" onchange="uploadRulesFile()">
      <button type="button" class="btn-rule" onclick="window.location.href='/rules/download'">📥 下載規則表 (.xlsx)</button>
      <button type="button" class="btn-rule" onclick="document.getElementById('rulesFileInput').click()">📤 上傳更新規則表</button>
      <button type="button" class="btn-rule" onclick="reloadRules()">🔄 重新載入規則</button>
    </div>
    {% endif %}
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
      🔍 檢視本次離線 OCR 辨識原文（僅存於記憶體；發現新錯字可直接加入 scan_rules.xlsx）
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

  function updateRulesSummaryUI(s) {
    if (!s) return;
    document.getElementById("rulesInfoText").innerHTML =
      `📋 <strong>掃描條件規則表（${escapeHtml(s.source)}）</strong>：` +
      `字詞替換／排除 <strong>${s.text_rule_count}</strong> 條、` +
      `估價單位規則 <strong>${s.unit_rule_count}</strong> 條、` +
      `繳費期限觸發詞 <strong>${s.deadline_trigger_count}</strong> 組` +
      ` <span style="color:#64748b;">（直接編輯同資料夾 scan_rules.xlsx 存檔即自動生效）</span>`;
  }

  async function reloadRules() {
    try {
      const resp = await fetch("/rules/reload", { method: "POST" });
      const data = await resp.json();
      if (!resp.ok || data.error) {
        showStatus("重新載入規則失敗：" + (data.error || "未知錯誤"), "err");
        return;
      }
      updateRulesSummaryUI(data.rules_summary);
      showStatus("✅ 已重新載入最新 scan_rules.xlsx 規則表！", "info");
    } catch (e) {
      showStatus("無法連線至本機伺服器。", "err");
    }
  }

  async function uploadRulesFile() {
    const inp = document.getElementById("rulesFileInput");
    if (!inp.files || inp.files.length === 0) return;
    const fd = new FormData();
    fd.append("rules_file", inp.files[0]);
    try {
      const resp = await fetch("/rules/upload", { method: "POST", body: fd });
      const data = await resp.json();
      if (!resp.ok || data.error) {
        showStatus("更新規則表失敗：" + (data.error || "未知錯誤"), "err");
        return;
      }
      updateRulesSummaryUI(data.rules_summary);
      showStatus("✅ 已成功覆蓋並套用新版 scan_rules.xlsx 規則表！下次掃描立即生效。", "info");
    } catch (e) {
      showStatus("上傳規則表失敗，請確認本機伺服器運作中。", "err");
    } finally {
      inp.value = "";
    }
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

      if (data.rules_summary) updateRulesSummaryUI(data.rules_summary);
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
    rules = load_scan_rules()
    return render_template_string(
        HTML_TEMPLATE,
        ocr_available=OCR_AVAILABLE,
        ocr_error=OCR_ERROR_MSG,
        openpyxl_available=OPENPYXL_AVAILABLE,
        fields=TARGET_FIELDS,
        field_keys=[k for k, _lbl in TARGET_FIELDS],
        rules_summary=get_rules_summary(rules),
    )


@app.route("/rules/download", methods=["GET"])
def download_rules_xlsx():
    if not OPENPYXL_AVAILABLE:
        return "本機尚未安裝 openpyxl，無法匯出規則表。", 400
    ensure_rules_xlsx_exists()
    return send_file(
        RULES_XLSX_PATH,
        as_attachment=True,
        download_name="scan_rules.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


@app.route("/rules/reload", methods=["POST"])
def reload_rules_endpoint():
    rules = load_scan_rules(force=True)
    return jsonify({"status": "ok", "rules_summary": get_rules_summary(rules)})


@app.route("/rules/upload", methods=["POST"])
def upload_rules_endpoint():
    if not OPENPYXL_AVAILABLE:
        return jsonify({"error": "本機尚未安裝 openpyxl"}), 400
    f = request.files.get("rules_file")
    if not f or not (f.filename or "").lower().endswith(".xlsx"):
        return jsonify({"error": "請上傳 .xlsx 格式的規則表檔案"}), 400

    raw = f.read()
    try:
        # 先驗證可正確解析為規則表，再覆蓋存檔
        wb = openpyxl.load_workbook(io.BytesIO(raw), data_only=True)
        parsed = _parse_rules_from_workbook(wb)
        wb.close()

        with open(RULES_XLSX_PATH, "wb") as out_f:
            out_f.write(raw)
        RULES_CACHE["mtime"] = os.path.getmtime(RULES_XLSX_PATH)
        RULES_CACHE["data"] = parsed
        return jsonify({"status": "updated", "rules_summary": get_rules_summary(parsed)})
    except Exception as exc:
        return jsonify({"error": f"規則表格式錯誤：{exc}"}), 400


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
            "detail": "正在讀取最新規則表並解析法拍函文...",
            "elapsed": 0.0,
            "cancel": False,
            "session_id": None,
            "rows": [],
            "warnings": [],
            "ocr_logs": [],
            "ocr_page_count": 0,
            "rules_summary": None,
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
    ensure_rules_xlsx_exists()
    init_rules = load_scan_rules(force=True)
    summary = get_rules_summary(init_rules)
    print("=" * 68)
    print("⚖️ 封閉式法拍函文 PDF 擷取系統已啟動（外部規則表驅動版）")
    print("👉 請用瀏覽器開啟：http://127.0.0.1:5000")
    print(f"📋 規則表狀態：{summary['source']}（字詞/排除 {summary['text_rule_count']} 條、估價單位 {summary['unit_rule_count']} 條）")
    print(f"🔎 本機離線 OCR 狀態：{'已啟用' if OCR_AVAILABLE else '未啟用 - ' + OCR_ERROR_MSG}")
    print("🛑 結束使用時請按 Ctrl + C 關閉，記憶體資料將自動清空")
    print("=" * 68)
    app.run(host="127.0.0.1", port=5000, debug=False)