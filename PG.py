import os
import re
import zipfile
import xml.etree.ElementTree as ET
from datetime import datetime
from pathlib import Path
import docx
import pymupdf
import pandas as pd

# ================= 設定區 =================
TEMPLATE_DOCX = "S20100-1151109.docx"        # 標準答案 Word 檔
TEMPLATE_PDF = "S20100-1151109.pdf"          # 標準答案 PDF 檔
SUBMISSIONS_DIR = "submissions"              # 學生作業資料夾（放 .docx 與 .pdf）
OUTPUT_EXCEL_PREFIX = "成績總表_自動批改結果"  # 匯出 Excel 檔名前綴（後方將自動加上時間戳記）

MAX_SCORE = 100
DEDUCT_PER_ERROR = 5           # 一般格式/排版/內文文字修改錯誤每項扣 5 分
DEDUCT_MISSING_FILE = 10       # 缺交 .docx 檔或缺交 .pdf 檔每項扣 10 分
DEDUCT_MISSING_TOC_ITEM = 10   # 目錄缺少一項標準章節每項扣 10 分
DEDUCT_NO_TOC_LINK = 40        # 目錄缺乏頁內跳轉超連結(非自動目錄轉檔)扣 40 分
MIN_OUTSIDE_OBJECTS = 3        # 邊界外至少要有 3 個獨立物件或照片（已排除頁碼文字方塊及正下方單一頁碼底圖）

# 禁止使用「新細明體 / 細明體」（不分大小寫），文鼎細仿體等其他字型皆算對
FORBIDDEN_FONTS = {"新細明體", "細明體", "pmingliu", "pmingliu-extb", "mingliu", "mingliu-extb"}

# 允許彈性修改括號內科系的標題前綴與規定字級
FLEXIBLE_HEADING_PREFIX = "課程地圖"
COURSE_MAP_TITLE_PT = 18.0     # 「課程地圖」四個字須與其他次標題（求學歷程、比賽經歷等）相同為 18pt
COURSE_MAP_REQUIRED_PT = 14.0  # 「課程地圖」後方的括號與科系文字須為 14pt

# 規定「與前段距離 2 行」的階層二標題清單（共 5 個：家庭背景、求學歷程、比賽經歷、未來展望、課程地圖(...)）
H2_SPACE_BEFORE_2LINES_TITLES = {"家庭背景", "求學歷程", "比賽經歷", "未來展望"}

# 固定位於每頁第一行的階層二標題（未設 2 行時列出提示但不扣分）
DEFAULT_FIRST_LINE_H2_TITLES = {"比賽經歷", FLEXIBLE_HEADING_PREFIX}

# 規定目錄 10 個項目的標準階層順序（前3個階層1、接著4個階層2、2個階層3、最後1個階層2）
EXPECTED_TOC_LEVELS = [1, 1, 1, 2, 2, 2, 2, 3, 3, 2]

# 規定「比賽經歷」表格內段落固定行高 (pt)
TABLE_REQUIRED_LINE_HEIGHT_PT = 22.0

# 常見全形標點符號（用來驗證標點與文字是否佔相同寬度）
FULLWIDTH_PUNCTUATIONS = set("，。、；：？！「」『』（）《》〈〉—…．")

NS = {
    "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "wp": "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "v": "urn:schemas-microsoft-com:vml",
}
W_NS = f"{{{NS['w']}}}"
WP_NS = f"{{{NS['wp']}}}"
# ==========================================


def safe_int(val, default=0):
    """安全轉換 XML 數值字串為整數（支援 '192' 與 '192.0000000000003' 等浮點字串）"""
    if val is None:
        return default
    try:
        return int(round(float(val)))
    except (ValueError, TypeError):
        return default


def contains_cjk(text):
    """判斷字串中是否包含中日韓全形文字（東亞字元）"""
    return bool(re.search(r"[\u4e00-\u9fff\u3000-\u303f\uff00-\uffef]", text))


def is_page_number_token(text):
    """判斷字串是否為頁碼（包含阿拉伯數字 00~99 或羅馬數字 i, ii, iii, iv, v, vi...）"""
    t = text.strip()
    if not t or len(t) > 5:
        return False
    if t.isdigit():
        return True
    if re.fullmatch(r"[ivxlcdmIVXLCDM]+", t):
        return True
    return False


def has_valid_course_map_parens(text):
    """檢查「課程地圖」標題或目錄項目是否包含成對括號（半形 () 或全形 （））且括號內有科系名稱"""
    t = text.strip()
    return bool(re.fullmatch(r"課程地圖\s*[\(（][^\(\)（）\s]+.*[\)）]", t))


def normalize_body_text(text):
    """標準化內文段落（移除空白與換行），並將「我的名字是XXX。」的姓名統一替換為佔位符"""
    cleaned = re.sub(r"\s+", "", text)
    cleaned = re.sub(r"(我是一個努力踏實的綜合高中學生，我的名字是)[^。，\s]{1,10}(。)", r"\1{NAME}\2", cleaned)
    return cleaned


def extract_style_name_map(z_file):
    """從 styles.xml 建立 styleId -> 樣式標準名稱（小寫，例如 'toc 1', 'toc 2', 'toc 3', 'heading 1'）對照表"""
    style_name_map = {}
    style_outline_map = {}
    if "word/styles.xml" not in z_file.namelist():
        return style_name_map, style_outline_map

    styles_root = ET.fromstring(z_file.read("word/styles.xml"))
    for st in styles_root.findall(".//w:style", NS):
        st_id = st.attrib.get(f"{W_NS}styleId", "")
        if not st_id:
            continue
        name_el = st.find("w:name", NS)
        if name_el is not None and f"{W_NS}val" in name_el.attrib:
            style_name_map[st_id] = name_el.attrib[f"{W_NS}val"].strip().lower()
        out_el = st.find(".//w:pPr/w:outlineLvl", NS)
        if out_el is not None and f"{W_NS}val" in out_el.attrib:
            val = safe_int(out_el.attrib[f"{W_NS}val"], -1)
            if 0 <= val <= 8:
                style_outline_map[st_id] = val + 1
    return style_name_map, style_outline_map


def parse_toc_level_from_style(style_id, style_name_map=None):
    """從段落樣式 ID 或 styles.xml 樣式名稱判斷目錄階層（1, 2, 3...）"""
    candidates = [style_id.strip()]
    if style_name_map and style_id in style_name_map:
        candidates.append(style_name_map[style_id])

    for cand in candidates:
        m = re.match(r"^toc\s*(\d+)$", cand, re.IGNORECASE)
        if m:
            return int(m.group(1))
    return None


def parse_heading_level_from_p_elem(p_elem, style_name_map=None, style_outline_map=None):
    """從段落 XML 直接讀取大綱階層（<w:outlineLvl> 或 Heading 1/2/3 樣式）"""
    ppr = p_elem.find("w:pPr", NS)
    style_id = ""
    if ppr is not None:
        out_el = ppr.find("w:outlineLvl", NS)
        if out_el is not None and f"{W_NS}val" in out_el.attrib:
            val = safe_int(out_el.attrib[f"{W_NS}val"], -1)
            if 0 <= val <= 8:
                return val + 1
        pstyle = ppr.find("w:pStyle", NS)
        if pstyle is not None:
            style_id = pstyle.attrib.get(f"{W_NS}val", "")

    if style_outline_map and style_id in style_outline_map:
        return style_outline_map[style_id]

    candidates = [style_id]
    if style_name_map and style_id in style_name_map:
        candidates.append(style_name_map[style_id])

    for cand in candidates:
        m = re.search(r"(?:heading|標題)\s*(\d+)", cand.strip(), re.IGNORECASE)
        if m:
            return int(m.group(1))
    return None


def extract_toc_items_from_xml(doc_xml, style_name_map=None):
    """
    直接從底層 XML 萃取自動目錄項目（支援包在 <w:sdt> 內容控制項內的目錄），
    回傳 [(標題文字, 頁碼, 目錄階層toc_level), ...]，
    只讀取樣式為 TOC 或帶有 PAGEREF 功能變數的目錄段落，徹底避免內文電話/地址誤判。
    """
    toc_items = []
    for p_elem in doc_xml.findall(".//w:p", NS):
        ppr = p_elem.find("w:pPr", NS)
        style_id = ""
        if ppr is not None:
            pstyle = ppr.find("w:pStyle", NS)
            if pstyle is not None:
                style_id = pstyle.attrib.get(f"{W_NS}val", "")

        p_text = "".join(t.text for t in p_elem.findall(".//w:t", NS) if t.text).strip()
        if not p_text or p_text == "目錄":
            continue

        resolved_name = style_name_map.get(style_id, "") if style_name_map else ""
        is_toc_style = style_id.lower().startswith("toc") or resolved_name.startswith("toc")
        has_pageref = any(
            instr.text and "PAGEREF" in instr.text.upper()
            for instr in p_elem.findall(".//w:instrText", NS)
        )

        if is_toc_style or has_pageref:
            trailing_digits = re.search(r"(\d+)$", p_text)
            if not trailing_digits or len(trailing_digits.group(1)) > 2:
                continue

            m = re.match(r"^(.+?)(\d{1,2})$", p_text)
            if m:
                title_part = m.group(1).strip()
                page_num = int(m.group(2))
                toc_level = parse_toc_level_from_style(style_id, style_name_map)
                if title_part and contains_cjk(title_part) and 1 <= page_num <= 20:
                    toc_items.append((title_part, page_num, toc_level))
    return toc_items


def extract_styles_font_size_map(z_file):
    """從 styles.xml 讀取預設字級與各樣式字級（回傳 pt 數）"""
    default_sz_pt = 12.0
    style_sz_map = {}
    if "word/styles.xml" not in z_file.namelist():
        return style_sz_map, default_sz_pt

    styles_root = ET.fromstring(z_file.read("word/styles.xml"))
    def_sz = styles_root.find(".//w:docDefaults/w:rPrDefault/w:rPr/w:sz", NS)
    if def_sz is not None and f"{W_NS}val" in def_sz.attrib:
        default_sz_pt = safe_int(def_sz.attrib[f"{W_NS}val"], 24) / 2.0

    for st in styles_root.findall(".//w:style", NS):
        st_id = st.attrib.get(f"{W_NS}styleId", "")
        sz = st.find(".//w:rPr/w:sz", NS)
        if st_id and sz is not None and f"{W_NS}val" in sz.attrib:
            style_sz_map[st_id] = safe_int(sz.attrib[f"{W_NS}val"], 24) / 2.0

    return style_sz_map, default_sz_pt


def extract_styles_spacing_map(z_file):
    """從 styles.xml 讀取各樣式與預設段落的「與前段距離 (beforeLines / before)」與「行距 (lineRule / line)」設定"""
    default_sp = {"before_lines": 0, "before_pt": 0.0, "line_rule": "auto", "line_pt": 0.0}
    style_sp_map = {}
    if "word/styles.xml" not in z_file.namelist():
        return style_sp_map, default_sp

    styles_root = ET.fromstring(z_file.read("word/styles.xml"))
    def_sp = styles_root.find(".//w:docDefaults/w:pPrDefault/w:pPr/w:spacing", NS)
    if def_sp is not None:
        if f"{W_NS}beforeLines" in def_sp.attrib:
            default_sp["before_lines"] = safe_int(def_sp.attrib[f"{W_NS}beforeLines"])
        if f"{W_NS}before" in def_sp.attrib:
            default_sp["before_pt"] = round(safe_int(def_sp.attrib[f"{W_NS}before"]) / 20.0, 1)
        if f"{W_NS}lineRule" in def_sp.attrib:
            default_sp["line_rule"] = def_sp.attrib[f"{W_NS}lineRule"]
        if f"{W_NS}line" in def_sp.attrib:
            default_sp["line_pt"] = round(safe_int(def_sp.attrib[f"{W_NS}line"]) / 20.0, 1)

    for st in styles_root.findall(".//w:style", NS):
        st_id = st.attrib.get(f"{W_NS}styleId", "")
        sp = st.find(".//w:pPr/w:spacing", NS)
        if st_id and sp is not None:
            st_dict = {}
            if f"{W_NS}beforeLines" in sp.attrib:
                st_dict["before_lines"] = safe_int(sp.attrib[f"{W_NS}beforeLines"])
                st_dict["before_pt"] = 0.0
            elif f"{W_NS}before" in sp.attrib:
                st_dict["before_pt"] = round(safe_int(sp.attrib[f"{W_NS}before"]) / 20.0, 1)
                st_dict["before_lines"] = 0
            if f"{W_NS}lineRule" in sp.attrib:
                st_dict["line_rule"] = sp.attrib[f"{W_NS}lineRule"]
            if f"{W_NS}line" in sp.attrib:
                st_dict["line_pt"] = round(safe_int(sp.attrib[f"{W_NS}line"]) / 20.0, 1)
            if st_dict:
                style_sp_map[st_id] = st_dict

    return style_sp_map, default_sp


def parse_xml_spacing(p_elem, style_sp_map, default_sp):
    """解析段落實際生效的「與前段距離」與「段落行距（固定行高/單行間距等）」設定"""
    ppr = p_elem.find("w:pPr", NS)
    style_id = "Normal"
    if ppr is not None:
        pstyle = ppr.find("w:pStyle", NS)
        if pstyle is not None:
            style_id = pstyle.attrib.get(f"{W_NS}val", "Normal")

    sp_state = dict(default_sp)
    if style_id in style_sp_map:
        sp_state.update(style_sp_map[style_id])

    if ppr is not None:
        sp = ppr.find("w:spacing", NS)
        if sp is not None:
            if f"{W_NS}beforeLines" in sp.attrib:
                sp_state["before_lines"] = safe_int(sp.attrib[f"{W_NS}beforeLines"])
                sp_state["before_pt"] = 0.0
            elif f"{W_NS}before" in sp.attrib:
                sp_state["before_pt"] = round(safe_int(sp.attrib[f"{W_NS}before"]) / 20.0, 1)
                sp_state["before_lines"] = 0
            if f"{W_NS}lineRule" in sp.attrib:
                sp_state["line_rule"] = sp.attrib[f"{W_NS}lineRule"]
            if f"{W_NS}line" in sp.attrib:
                sp_state["line_pt"] = round(safe_int(sp.attrib[f"{W_NS}line"]) / 20.0, 1)

    return sp_state


def check_tables_paragraph_fixed_height(body_elem, style_sp_map, default_sp, required_height_pt=22.0):
    """
    全份文件僅「比賽經歷」應為表格（個人基本資料必須使用段落定位點+Tab鍵對齊，不可使用表格）：
    1. 若偵測到「個人基本資料」使用表格製作，直接扣 5 分。
    2. 針對「比賽經歷」表格，檢查儲存格內每個段落的「段落 → 行距」是否設定為「固定行高 22pt」(w:lineRule='exact' 且 line=22pt)。
    """
    if body_elem is None:
        return []

    errors = []
    tables = body_elem.findall(".//w:tbl", NS)

    for tbl in tables:
        tbl_text = "".join(t.text for t in tbl.findall(".//w:t", NS) if t.text)

        # 若學生在「個人基本資料」區段偷用表格（規定應用定位點+Tab），直接扣分
        if "姓名" in tbl_text or "出生日期" in tbl_text or "聯絡電話" in tbl_text:
            errors.append((
                "「個人基本資料」應使用段落定位點加Tab鍵對齊，不可使用表格排版",
                DEDUCT_PER_ERROR
            ))
            continue

        # 針對「比賽經歷」表格檢查儲存格內的「段落行距：固定行高 22pt」
        if "項目" in tbl_text and "成績" in tbl_text:
            rows = tbl.findall("./w:tr", NS)
            bad_row_msgs = []
            for r_idx, tr in enumerate(rows, start=1):
                row_paras = tr.findall(".//w:tc/w:p", NS)
                if not row_paras:
                    bad_row_msgs.append(f"第{r_idx}列無段落")
                    continue

                row_err = None
                for p_elem in row_paras:
                    sp = parse_xml_spacing(p_elem, style_sp_map, default_sp)
                    l_rule = sp.get("line_rule", "auto")
                    l_pt = sp.get("line_pt", 0.0)
                    if l_rule != "exact":
                        rule_map = {"auto": "單行/倍數行距", "atLeast": f"最小行高{l_pt:g}pt"}
                        row_err = f"第{r_idx}列設為{rule_map.get(l_rule, l_rule)}(非固定行高)"
                        break
                    elif abs(l_pt - required_height_pt) > 0.5:
                        row_err = f"第{r_idx}列段落固定行高為{l_pt:g}pt(應為{required_height_pt:g}pt)"
                        break

                if row_err:
                    bad_row_msgs.append(row_err)

            if bad_row_msgs:
                detail_preview = "、".join(bad_row_msgs[:3]) + ("..." if len(bad_row_msgs) > 3 else "")
                errors.append((
                    f"「比賽經歷」表格段落未設定固定行高{required_height_pt:g}pt({detail_preview})",
                    DEDUCT_PER_ERROR
                ))

    return errors


def check_space_before_two_lines(sp_state):
    """
    檢查階層二標題「與前段距離」是否為 2 行（beforeLines == 200，容許 ±2；或以 pt 設定約 24pt~38pt 之間）。
    回傳 (是否合格, 人類可讀描述字串)
    """
    bl = sp_state.get("before_lines", 0)
    bp = sp_state.get("before_pt", 0.0)

    if bl > 0:
        lines_val = bl / 100.0
        desc = f"{lines_val:g}行"
        is_ok = abs(bl - 200) <= 2
        return is_ok, desc
    elif bp > 0.5:
        desc = f"{bp:g}pt"
        is_ok = (23.5 <= bp <= 38.5)
        return is_ok, desc
    else:
        return False, "0行"


def check_space_before_body_line(sp_state):
    """
    檢查字體大小 14pt 的本文段落「與前段距離」是否為 0.8 行（beforeLines == 80，容許 ±2；或以 pt 設定約 10.5pt~15pt 之間）。
    回傳 (是否合格, 人類可讀描述字串)
    """
    bl = sp_state.get("before_lines", 0)
    bp = sp_state.get("before_pt", 0.0)

    if bl > 0:
        lines_val = bl / 100.0
        desc = f"{lines_val:g}行"
        is_ok = abs(bl - 80) <= 2
        return is_ok, desc
    elif bp > 0.5:
        desc = f"{bp:g}pt"
        is_ok = (10.5 <= bp <= 15.0)
        return is_ok, desc
    else:
        return False, "0行"


def get_paragraph_runs_font_sizes(p_elem, style_sz_map, default_sz_pt):
    """取得段落中每個非空白字元組 (text, font_size_pt)"""
    ppr = p_elem.find("w:pPr", NS)
    style_id = "Normal"
    p_style_sz = default_sz_pt
    if ppr is not None:
        pstyle = ppr.find("w:pStyle", NS)
        if pstyle is not None:
            style_id = pstyle.attrib.get(f"{W_NS}val", "Normal")
            if style_id in style_sz_map:
                p_style_sz = style_sz_map[style_id]
        p_rpr_sz = ppr.find("w:rPr/w:sz", NS)
        if p_rpr_sz is not None and f"{W_NS}val" in p_rpr_sz.attrib:
            p_style_sz = safe_int(p_rpr_sz.attrib[f"{W_NS}val"], 24) / 2.0

    result = []
    for run in p_elem.findall(".//w:r", NS):
        r_texts = [t.text for t in run.findall(".//w:t", NS) if t.text]
        if not r_texts:
            continue
        run_str = "".join(r_texts)
        if not run_str.strip():
            continue

        run_sz = p_style_sz
        rpr = run.find("w:rPr", NS)
        if rpr is not None:
            r_sz = rpr.find("w:sz", NS)
            r_sz_cs = rpr.find("w:szCs", NS)
            if r_sz is not None and f"{W_NS}val" in r_sz.attrib:
                run_sz = safe_int(r_sz.attrib[f"{W_NS}val"], 24) / 2.0
            elif r_sz_cs is not None and f"{W_NS}val" in r_sz_cs.attrib:
                run_sz = safe_int(r_sz_cs.attrib[f"{W_NS}val"], 24) / 2.0
        result.append((run_str, run_sz))
    return result


def check_course_map_font_sizes(runs_with_sz, is_toc=False, title_pt=18.0, suffix_pt=14.0):
    """
    檢查「課程地圖」標題段落字體大小：
    1. 若為內文次標題（非目錄），「課程地圖」四個字須與其他次標題（求學歷程、比賽經歷等）相同為 18pt。
    2. 「課程地圖」之後的括號及科系文字（排除末尾頁碼數字）字體大小須為 14pt。
    回傳 (前綴字級是否合格, 前綴錯誤字級列表, 後綴括號字級是否合格, 後綴錯誤字級列表)
    """
    char_sz_list = []
    for txt, sz in runs_with_sz:
        for ch in txt:
            char_sz_list.append((ch, sz))

    full_str = "".join(ch for ch, _ in char_sz_list)
    m_prefix = re.match(r"^\s*課程地圖\s*", full_str)
    start_idx = m_prefix.end() if m_prefix else 0

    m_suffix = re.search(r"\s*\d{1,2}\s*$", full_str)
    end_idx = m_suffix.start() if m_suffix else len(char_sz_list)

    wrong_prefix_sizes = set()
    if not is_toc:
        for ch, sz in char_sz_list[:start_idx]:
            if ch.strip():
                if abs(sz - title_pt) > 0.4:
                    wrong_prefix_sizes.add(f"{sz:g}pt")

    wrong_suffix_sizes = set()
    for ch, sz in char_sz_list[start_idx:end_idx]:
        if ch.strip():
            if abs(sz - suffix_pt) > 0.4:
                wrong_suffix_sizes.add(f"{sz:g}pt")

    return (
        (len(wrong_prefix_sizes) == 0),
        sorted(wrong_prefix_sizes),
        (len(wrong_suffix_sizes) == 0),
        sorted(wrong_suffix_sizes),
    )


def count_docx_outside_anchors(z_file, margins):
    """
    直接從 .docx 的 document.xml 與頁首/頁尾 XML 統計放置在邊界外的獨立浮動物件 (<wp:anchor>)，
    同時檢查頁首/頁尾是否已設定 PAGE 頁碼功能變數。
    """
    emu_per_pt = 12700.0
    m_left = margins["left"]
    m_right = margins["page_w"] - margins["right"]
    m_top = margins["top"]
    m_bottom = margins["page_h"] - margins["bottom"]
    content_w = m_right - m_left
    content_h = m_bottom - m_top
    tol = 3.0

    xml_targets = [name for name in z_file.namelist() if name == "word/document.xml" or name.startswith("word/header") or name.startswith("word/footer")]
    total_outside = 0
    has_footer_page_field = False

    for xml_name in xml_targets:
        root = ET.fromstring(z_file.read(xml_name))
        is_hf = xml_name != "word/document.xml"

        if xml_name.startswith("word/footer"):
            for fld in root.findall(".//w:fldSimple", NS):
                if "PAGE" in fld.attrib.get(f"{W_NS}instr", "").upper():
                    has_footer_page_field = True
            for ins in root.findall(".//w:instrText", NS):
                if ins.text and "PAGE" in ins.text.upper():
                    has_footer_page_field = True

        anchors = root.findall(".//wp:anchor", NS)
        anchor_boxes = []
        for anc in anchors:
            pos_h = anc.find("wp:positionH", NS)
            pos_v = anc.find("wp:positionV", NS)
            extent = anc.find("wp:extent", NS)
            if extent is None:
                continue
            w_pt = safe_int(extent.attrib.get("cx", "0")) / emu_per_pt
            h_pt = safe_int(extent.attrib.get("cy", "0")) / emu_per_pt
            if max(w_pt, h_pt) < 10:
                continue
            if w_pt > content_w * 0.80 and h_pt > content_h * 0.65:
                continue

            x_pt = None
            y_pt = None
            if pos_h is not None:
                rel_h = pos_h.attrib.get("relativeFrom", "")
                off_h = pos_h.find("wp:posOffset", NS)
                if off_h is not None and off_h.text:
                    val = safe_int(off_h.text) / emu_per_pt
                    if rel_h == "page":
                        x_pt = val
                    elif rel_h in ("margin", "column"):
                        x_pt = m_left + val
            if pos_v is not None:
                rel_v = pos_v.attrib.get("relativeFrom", "")
                off_v = pos_v.find("wp:posOffset", NS)
                if off_v is not None and off_v.text:
                    val = safe_int(off_v.text) / emu_per_pt
                    if rel_v == "page":
                        y_pt = val
                    elif rel_v in ("margin", "paragraph", "line"):
                        y_pt = m_top + val

            texts = "".join(t.text for t in anc.findall(".//w:t", NS) if t.text).strip()
            has_pic = anc.find(".//a:blip", NS) is not None
            is_pure_page_num_box = (not has_pic) and (is_page_number_token(texts) or anc.find(".//w:fldSimple", NS) is not None or any(
                ins.text and "PAGE" in ins.text.upper() for ins in anc.findall(".//w:instrText", NS)
            ))

            if is_pure_page_num_box:
                continue

            is_outside = is_hf
            if x_pt is not None and (x_pt < m_left - tol or x_pt + w_pt > m_right + tol):
                is_outside = True
            if y_pt is not None and (y_pt < m_top - tol or y_pt + h_pt > m_bottom + tol):
                is_outside = True

            if is_outside:
                anchor_boxes.append((x_pt or 0.0, y_pt or 0.0, w_pt, h_pt, has_pic))

        if is_hf and anchor_boxes:
            pic_indices = [i for i, b in enumerate(anchor_boxes) if b[4]]
            if pic_indices:
                total_outside += max(0, len(anchor_boxes) - 1)
            else:
                total_outside += len(anchor_boxes)
        else:
            total_outside += len(anchor_boxes)

    return total_outside, has_footer_page_field


def parse_xml_indent(p_elem, style_ind_map, default_ind):
    """從底層 XML 解析段落的完整縮排（支援「字元 Chars」與「點數/公分」）"""
    ppr = p_elem.find("w:pPr", NS)
    style_id = "Normal"
    if ppr is not None:
        pstyle = ppr.find("w:pStyle", NS)
        if pstyle is not None:
            style_id = pstyle.attrib.get(f"{W_NS}val", "Normal")

    ind_state = dict(default_ind)
    if style_id in style_ind_map:
        for k, v in style_ind_map[style_id].items():
            if v is not None:
                ind_state[k] = v

    if ppr is not None:
        ind = ppr.find("w:ind", NS)
        if ind is not None:
            if f"{W_NS}firstLineChars" in ind.attrib:
                ind_state["first_chars"] = safe_int(ind.attrib[f"{W_NS}firstLineChars"])
                ind_state["first_pt"] = 0.0
            elif f"{W_NS}hangingChars" in ind.attrib:
                ind_state["first_chars"] = -safe_int(ind.attrib[f"{W_NS}hangingChars"])
                ind_state["first_pt"] = 0.0
            elif f"{W_NS}firstLine" in ind.attrib:
                ind_state["first_pt"] = round(safe_int(ind.attrib[f"{W_NS}firstLine"]) / 20.0, 1)
                ind_state["first_chars"] = 0
            elif f"{W_NS}hanging" in ind.attrib:
                ind_state["first_pt"] = -round(safe_int(ind.attrib[f"{W_NS}hanging"]) / 20.0, 1)
                ind_state["first_chars"] = 0

            if f"{W_NS}leftChars" in ind.attrib:
                ind_state["left_chars"] = safe_int(ind.attrib[f"{W_NS}leftChars"])
                ind_state["left_pt"] = 0.0
            elif f"{W_NS}left" in ind.attrib:
                ind_state["left_pt"] = round(safe_int(ind.attrib[f"{W_NS}left"]) / 20.0, 1)
                ind_state["left_chars"] = 0

            if f"{W_NS}rightChars" in ind.attrib:
                ind_state["right_chars"] = safe_int(ind.attrib[f"{W_NS}rightChars"])
                ind_state["right_pt"] = 0.0
            elif f"{W_NS}right" in ind.attrib:
                ind_state["right_pt"] = round(safe_int(ind.attrib[f"{W_NS}right"]) / 20.0, 1)
                ind_state["right_chars"] = 0

    return ind_state


def extract_styles_indent_map(z_file):
    """從 styles.xml 讀取各樣式與預設段落的縮排設定"""
    default_ind = {
        "first_chars": 0, "left_chars": 0, "right_chars": 0,
        "first_pt": 0.0, "left_pt": 0.0, "right_pt": 0.0
    }
    style_ind_map = {}
    if "word/styles.xml" not in z_file.namelist():
        return style_ind_map, default_ind

    styles_root = ET.fromstring(z_file.read("word/styles.xml"))
    doc_defaults = styles_root.find(".//w:docDefaults/w:pPrDefault/w:pPr/w:ind", NS)
    if doc_defaults is not None:
        if f"{W_NS}firstLineChars" in doc_defaults.attrib:
            default_ind["first_chars"] = safe_int(doc_defaults.attrib[f"{W_NS}firstLineChars"])
        if f"{W_NS}firstLine" in doc_defaults.attrib:
            default_ind["first_pt"] = round(safe_int(doc_defaults.attrib[f"{W_NS}firstLine"]) / 20.0, 1)

    for st in styles_root.findall(".//w:style", NS):
        st_id = st.attrib.get(f"{W_NS}styleId", "")
        ind = st.find(".//w:pPr/w:ind", NS)
        if st_id and ind is not None:
            st_dict = {}
            if f"{W_NS}firstLineChars" in ind.attrib:
                st_dict["first_chars"] = safe_int(ind.attrib[f"{W_NS}firstLineChars"])
            elif f"{W_NS}hangingChars" in ind.attrib:
                st_dict["first_chars"] = -safe_int(ind.attrib[f"{W_NS}hangingChars"])
            if f"{W_NS}firstLine" in ind.attrib:
                st_dict["first_pt"] = round(safe_int(ind.attrib[f"{W_NS}firstLine"]) / 20.0, 1)
            elif f"{W_NS}hanging" in ind.attrib:
                st_dict["first_pt"] = -round(safe_int(ind.attrib[f"{W_NS}hanging"]) / 20.0, 1)
            if f"{W_NS}leftChars" in ind.attrib:
                st_dict["left_chars"] = safe_int(ind.attrib[f"{W_NS}leftChars"])
            if f"{W_NS}left" in ind.attrib:
                st_dict["left_pt"] = round(safe_int(ind.attrib[f"{W_NS}left"]) / 20.0, 1)
            if f"{W_NS}rightChars" in ind.attrib:
                st_dict["right_chars"] = safe_int(ind.attrib[f"{W_NS}rightChars"])
            if f"{W_NS}right" in ind.attrib:
                st_dict["right_pt"] = round(safe_int(ind.attrib[f"{W_NS}right"]) / 20.0, 1)
            style_ind_map[st_id] = st_dict

    return style_ind_map, default_ind


def format_indent_desc(ind, ignore_first=False):
    """將縮排數值轉為人類可讀描述"""
    parts = []
    if not ignore_first:
        if ind["first_chars"] != 0:
            parts.append(f"首行{ind['first_chars']/100:.2g}字元")
        elif abs(ind["first_pt"]) > 0.5:
            parts.append(f"首行{ind['first_pt']}pt")
    if ind["left_chars"] != 0:
        parts.append(f"左縮排{ind['left_chars']/100:.2g}字元")
    elif abs(ind["left_pt"]) > 0.5:
        parts.append(f"左縮排{ind['left_pt']}pt")
    if ind["right_chars"] != 0:
        parts.append(f"右縮排{ind['right_chars']/100:.2g}字元")
    elif abs(ind["right_pt"]) > 0.5:
        parts.append(f"右縮排{ind['right_pt']}pt")
    return "、".join(parts) if parts else "無縮排(0)"


def is_same_indent(ind1, ind2, ignore_first=False, allow_left_align=False):
    """比對兩組縮排設定是否一致"""
    first_ok = True if ignore_first else (
        abs(ind1["first_chars"] - ind2["first_chars"]) <= 2 and
        abs(ind1["first_pt"] - ind2["first_pt"]) <= 1.0
    )
    left_ok = True if allow_left_align else (
        abs(ind1["left_chars"] - ind2["left_chars"]) <= 2 and
        abs(ind1["left_pt"] - ind2["left_pt"]) <= 1.0
    )
    return (
        first_ok and
        left_ok and
        abs(ind1["right_chars"] - ind2["right_chars"]) <= 2 and
        abs(ind1["right_pt"] - ind2["right_pt"]) <= 1.0
    )


def is_toc_or_heading_xml(p_elem, p_text, heading_titles, style_name_map=None):
    """判斷 XML 段落是否為目錄或章節標題"""
    if p_text == "目錄":
        return True
    ppr = p_elem.find("w:pPr", NS)
    style_id = ""
    if ppr is not None:
        pstyle = ppr.find("w:pStyle", NS)
        if pstyle is not None:
            style_id = pstyle.attrib.get(f"{W_NS}val", "")
    resolved_name = style_name_map.get(style_id, "") if style_name_map else ""
    has_pageref = any(
        instr.text and "PAGEREF" in instr.text.upper()
        for instr in p_elem.findall(".//w:instrText", NS)
    )
    if style_id.lower().startswith("toc") or resolved_name.startswith("toc") or has_pageref:
        return True
    if (p_text in heading_titles) or p_text.startswith(FLEXIBLE_HEADING_PREFIX) or style_id.lower().startswith("heading") or resolved_name.startswith("heading"):
        return True
    return False


def extract_fixed_body_paragraphs(body_elem, heading_titles, style_name_map=None):
    """
    萃取 Word 第 3～7 頁（從「個人自傳」標題之後、直到「課程地圖」標題之前）的所有內文段落，
    回傳 [(原始段落文字, 標準化後文字), ...]
    """
    if body_elem is None:
        return []
    fixed_paras = []
    in_fixed_zone = False
    for p_elem in body_elem.findall(".//w:p", NS):
        p_text = "".join(t.text for t in p_elem.findall(".//w:t", NS) if t.text).strip()
        if not p_text:
            continue

        if p_text == "個人自傳":
            in_fixed_zone = True
            continue
        if p_text.startswith(FLEXIBLE_HEADING_PREFIX):
            break

        if in_fixed_zone:
            if is_toc_or_heading_xml(p_elem, p_text, heading_titles, style_name_map):
                continue
            fixed_paras.append((p_text, normalize_body_text(p_text)))
    return fixed_paras


def get_template_margins_and_rules(template_docx):
    """從標準答案萃取版面邊界、標題清單（含階層）、目錄項目（含階層）、段落縮排對照表與第3-7頁固定內文段落"""
    doc = docx.Document(template_docx)
    sec = doc.sections[0]
    margins = {
        "top": round(sec.top_margin.pt, 1),
        "bottom": round(sec.bottom_margin.pt, 1),
        "left": round(sec.left_margin.pt, 1),
        "right": round(sec.right_margin.pt, 1),
        "header_dist": round(sec.header_distance.pt, 1) if sec.header_distance else 36.0,
        "footer_dist": round(sec.footer_distance.pt, 1) if sec.footer_distance else 36.0,
        "page_w": round(sec.page_width.pt, 1),
        "page_h": round(sec.page_height.pt, 1),
    }

    headings = []
    for p in doc.paragraphs:
        text = p.text.strip()
        if not text:
            continue
        style_name = p.style.name if p.style else ""
        if style_name.startswith("Heading") or "標題" in style_name:
            headings.append({
                "text": text,
                "style": style_name,
                "alignment": p.paragraph_format.alignment,
            })

    heading_titles = {h["text"] for h in headings if not h["text"].startswith(FLEXIBLE_HEADING_PREFIX)}

    template_para_indents = {}
    long_para_default_ind = {
        "first_chars": 200, "left_chars": 0, "right_chars": 0,
        "first_pt": 0.0, "left_pt": 0.0, "right_pt": 0.0
    }
    short_para_default_ind = {
        "first_chars": 0, "left_chars": 0, "right_chars": 0,
        "first_pt": 0.0, "left_pt": 0.0, "right_pt": 0.0
    }

    with zipfile.ZipFile(template_docx, "r") as z:
        style_name_map, _ = extract_style_name_map(z)
        style_ind_map, default_ind = extract_styles_indent_map(z)
        doc_xml = ET.fromstring(z.read("word/document.xml"))
        template_toc_items = extract_toc_items_from_xml(doc_xml, style_name_map)

        body_elem = doc_xml.find("w:body", NS)
        if body_elem is None:
            body_elem = doc_xml
        template_fixed_paras = extract_fixed_body_paragraphs(body_elem, heading_titles, style_name_map)

        for p_elem in body_elem.findall(".//w:p", NS):
            p_text = "".join(t.text for t in p_elem.findall(".//w:t", NS) if t.text).strip()
            if not p_text or is_toc_or_heading_xml(p_elem, p_text, heading_titles, style_name_map):
                continue
            ind_info = parse_xml_indent(p_elem, style_ind_map, default_ind)
            template_para_indents[p_text[:8]] = ind_info
            if p_text.startswith("我是一個努力踏實"):
                long_para_default_ind = ind_info

    return margins, headings, template_toc_items, template_para_indents, long_para_default_ind, short_para_default_ind, template_fixed_paras


def check_docx_structure(
    docx_path, template_headings, template_toc_items, margins,
    template_para_indents, long_para_default_ind, short_para_default_ind, template_fixed_paras
):
    """
    檢查 .docx 結構、目錄（含階層1/2/3順序）、字型、縮排、階層二標題(5個)與前段距離2行、
    14pt本文段落與前段距離0.8行、「比賽經歷」表格段落固定行高22pt、第3-7頁內文文字以及課程地圖18pt與14pt字級。
    若階層二標題位於每頁第一行且未設 2 行，會在最終成績表列出但不扣分。
    """
    errors = []
    has_toc_field = False
    docx_has_pmingliu = False
    docx_outside_objects = 0

    heading_titles = {h["text"] for h in template_headings if not h["text"].startswith(FLEXIBLE_HEADING_PREFIX)}

    try:
        z_ctx = zipfile.ZipFile(docx_path, "r")
    except Exception:
        errors.append(("無法開啟 .docx 檔案(檔案損毀或非標準Word檔)", DEDUCT_MISSING_FILE))
        return errors, False, 0, False

    with z_ctx as z:
        if "word/document.xml" not in z.namelist():
            errors.append((".docx 內部結構損毀(缺少 document.xml)", DEDUCT_MISSING_FILE))
            return errors, False, 0, False

        style_name_map, style_outline_map = extract_style_name_map(z)
        style_ind_map, default_ind = extract_styles_indent_map(z)
        style_sz_map, default_sz_pt = extract_styles_font_size_map(z)
        style_sp_map, default_sp = extract_styles_spacing_map(z)
        doc_xml = ET.fromstring(z.read("word/document.xml"))
        toc_entries = extract_toc_items_from_xml(doc_xml, style_name_map)
        docx_outside_objects, has_footer_page_field = count_docx_outside_anchors(z, margins)

        default_east_asia = "新細明體"
        if "word/styles.xml" in z.namelist():
            s_root = ET.fromstring(z.read("word/styles.xml"))
            def_rfonts = s_root.find(".//w:docDefaults/w:rPrDefault/w:rPr/w:rFonts", NS)
            if def_rfonts is not None:
                ea = def_rfonts.attrib.get(f"{W_NS}eastAsia", "").strip()
                if ea:
                    default_east_asia = ea

        for instr in doc_xml.findall(".//w:instrText", NS):
            if instr.text and "TOC" in instr.text.upper():
                has_toc_field = True
        for fld in doc_xml.findall(".//w:fldSimple", NS):
            if "TOC" in fld.attrib.get(f"{W_NS}instr", "").upper():
                has_toc_field = True

        checked_toc_course_map_sz = False
        checked_heading_course_map_sz = False
        checked_h2_spacing_titles = set()
        body_heading_levels = []

        for p_elem in doc_xml.findall(".//w:p", NS):
            ppr = p_elem.find("w:pPr", NS)
            style_id = ""
            if ppr is not None:
                pstyle = ppr.find("w:pStyle", NS)
                if pstyle is not None:
                    style_id = pstyle.attrib.get(f"{W_NS}val", "")
            resolved_name = style_name_map.get(style_id, "")
            is_toc_line = style_id.lower().startswith("toc") or resolved_name.startswith("toc") or any(
                ins.text and "PAGEREF" in ins.text.upper() for ins in p_elem.findall(".//w:instrText", NS)
            )

            p_texts = []
            p_forbidden_fonts = set()

            for run in p_elem.findall(".//w:r", NS):
                r_texts = [t.text for t in run.findall(".//w:t", NS) if t.text and t.text.strip()]
                if not r_texts:
                    continue
                run_str = "".join(r_texts)
                p_texts.append(run_str)

                rpr = run.find("w:rPr", NS)
                east_asia_font = ""
                ascii_font = ""
                if rpr is not None:
                    rfonts = rpr.find("w:rFonts", NS)
                    if rfonts is not None:
                        east_asia_font = rfonts.attrib.get(f"{W_NS}eastAsia", "").strip()
                        ascii_font = rfonts.attrib.get(f"{W_NS}ascii", "").strip()

                if contains_cjk(run_str):
                    eff_font = east_asia_font if is_toc_line else (east_asia_font if east_asia_font else default_east_asia)
                    if eff_font and eff_font.lower() in FORBIDDEN_FONTS:
                        p_forbidden_fonts.add(eff_font)
                else:
                    if ascii_font.lower() in FORBIDDEN_FONTS:
                        p_forbidden_fonts.add(ascii_font)

            full_p_text = "".join(p_texts).strip()
            if p_texts and p_forbidden_fonts:
                docx_has_pmingliu = True
                sample = full_p_text[:12]
                errors.append((f"段落含細明體/新細明體(「{sample}...」使用{','.join(sorted(p_forbidden_fonts))})", DEDUCT_PER_ERROR))

            # 收集內文標題與其大綱階層（支援 Heading 1/2/3 與「段落 → 大綱階層」）
            if (not is_toc_line) and full_p_text and (
                full_p_text in heading_titles or full_p_text.startswith(FLEXIBLE_HEADING_PREFIX)
            ):
                h_lvl = parse_heading_level_from_p_elem(p_elem, style_name_map, style_outline_map)
                body_heading_levels.append((full_p_text, h_lvl))

            # 檢查全部 5 個階層二標題（家庭背景、求學歷程、比賽經歷、未來展望、課程地圖(...)）是否設定「與前段距離 2 行」
            is_h2_target = (
                (full_p_text in H2_SPACE_BEFORE_2LINES_TITLES)
                or (full_p_text.startswith(FLEXIBLE_HEADING_PREFIX) and len(full_p_text) > len(FLEXIBLE_HEADING_PREFIX))
            )
            h2_key = FLEXIBLE_HEADING_PREFIX if full_p_text.startswith(FLEXIBLE_HEADING_PREFIX) else full_p_text
            if (not is_toc_line) and is_h2_target and (h2_key not in checked_h2_spacing_titles):
                checked_h2_spacing_titles.add(h2_key)
                sp_state = parse_xml_spacing(p_elem, style_sp_map, default_sp)
                sp_ok, sp_desc = check_space_before_two_lines(sp_state)
                if not sp_ok:
                    errors.append((f"__H2_SPACING__|{full_p_text}|{sp_desc}", DEDUCT_PER_ERROR))

            if full_p_text.startswith(FLEXIBLE_HEADING_PREFIX) and len(full_p_text) > len(FLEXIBLE_HEADING_PREFIX):
                runs_sz = get_paragraph_runs_font_sizes(p_elem, style_sz_map, default_sz_pt)
                pre_ok, wrong_pre, suf_ok, wrong_suf = check_course_map_font_sizes(
                    runs_sz, is_toc=is_toc_line, title_pt=COURSE_MAP_TITLE_PT, suffix_pt=COURSE_MAP_REQUIRED_PT
                )
                if is_toc_line and not checked_toc_course_map_sz:
                    checked_toc_course_map_sz = True
                    if not suf_ok:
                        errors.append((f"目錄「課程地圖」括號及科系字體大小應為14pt(目前為{','.join(wrong_suf)})", DEDUCT_PER_ERROR))
                elif not is_toc_line and not checked_heading_course_map_sz:
                    checked_heading_course_map_sz = True
                    if not pre_ok:
                        errors.append((f"次標題「課程地圖」四字字體大小應與其他次標題相同為18pt(目前為{','.join(wrong_pre)})", DEDUCT_PER_ERROR))
                    if not suf_ok:
                        errors.append((f"標題「課程地圖」括號及科系字體大小應為14pt(目前為{','.join(wrong_suf)})", DEDUCT_PER_ERROR))

        body_elem = doc_xml.find("w:body", NS)
        if body_elem is None:
            body_elem = doc_xml

        # --- 檢查「比賽經歷」表格段落是否設定「固定行高 22pt」，並檢查「個人基本資料」是否誤用表格 ---
        table_errs = check_tables_paragraph_fixed_height(
            body_elem, style_sp_map, default_sp, required_height_pt=TABLE_REQUIRED_LINE_HEIGHT_PT
        )
        errors.extend(table_errs)

        # 收集表格內的段落元素（避免重複當作本文檢查 0.8 行）
        table_para_elems = set()
        for tbl in body_elem.findall(".//w:tbl", NS):
            for tp in tbl.findall(".//w:p", NS):
                table_para_elems.add(tp)

        in_profile_section = False
        in_body_14pt_zone = False

        for p_elem in body_elem.findall(".//w:p", NS):
            p_text = "".join(t.text for t in p_elem.findall(".//w:t", NS) if t.text).strip()
            if not p_text:
                continue

            if p_text == "個人基本資料":
                in_profile_section = True
            elif p_text == "個人自傳":
                in_profile_section = False
                in_body_14pt_zone = True
                continue
            elif p_text.startswith(FLEXIBLE_HEADING_PREFIX):
                in_body_14pt_zone = False
                continue

            if is_toc_or_heading_xml(p_elem, p_text, heading_titles, style_name_map):
                continue

            # 檢查字體大小 14pt 的本文段落（排除所有階層標題與表格段落）是否設定「與前段距離 0.8 行」
            if in_body_14pt_zone and (p_elem not in table_para_elems):
                runs_sz = get_paragraph_runs_font_sizes(p_elem, style_sz_map, default_sz_pt)
                is_14pt_body = any(abs(sz - 14.0) <= 0.4 for _, sz in runs_sz) if runs_sz else True
                if is_14pt_body:
                    sp_state = parse_xml_spacing(p_elem, style_sp_map, default_sp)
                    sp_ok, sp_desc = check_space_before_body_line(sp_state)
                    if not sp_ok:
                        errors.append((
                            f"本文14pt段落「{p_text[:10]}...」需設定與前段距離0.8行(目前為{sp_desc})",
                            DEDUCT_PER_ERROR
                        ))

            student_ind = parse_xml_indent(p_elem, style_ind_map, default_ind)
            key = p_text[:8]

            if key in template_para_indents:
                expected_ind = template_para_indents[key]
            else:
                expected_ind = long_para_default_ind if (len(p_text) >= 25 and not in_profile_section) else short_para_default_ind

            has_tab = p_elem.find(".//w:tab", NS) is not None

            if not is_same_indent(student_ind, expected_ind, ignore_first=has_tab, allow_left_align=in_profile_section):
                errors.append((
                    f"段落縮排設定與標準答案不符(「{p_text[:10]}...」設為{format_indent_desc(student_ind, has_tab)}，標準答案為{format_indent_desc(expected_ind, has_tab)})",
                    DEDUCT_PER_ERROR
                ))

        # --- 逐段比對 Word 第 3～7 頁內文文字是否遭修改（僅允許「曾怡璇」改名） ---
        student_fixed_paras = extract_fixed_body_paragraphs(body_elem, heading_titles, style_name_map)
        student_norm_set = {norm_txt for _, norm_txt in student_fixed_paras}

        for idx, (orig_txt, expected_norm) in enumerate(template_fixed_paras, start=1):
            if expected_norm not in student_norm_set:
                preview = orig_txt[:14]
                errors.append((f"內文第{idx}段文字被修改或遺漏(「{preview}...」)", DEDUCT_PER_ERROR))

    if not has_toc_field:
        errors.append(("未使用Word自動目錄功能(疑似手動輸入目錄)", DEDUCT_PER_ERROR))

    try:
        doc = docx.Document(docx_path)
    except Exception:
        errors.append(("無法解析 .docx 檔案(疑似非標準Word檔或改副檔名偽裝)", DEDUCT_MISSING_FILE))
        return errors, docx_has_pmingliu, docx_outside_objects, has_footer_page_field

    for s_idx, sec in enumerate(doc.sections, start=1):
        s_top = round(sec.top_margin.pt, 1)
        s_bottom = round(sec.bottom_margin.pt, 1)
        s_left = round(sec.left_margin.pt, 1)
        s_right = round(sec.right_margin.pt, 1)
        if (
            abs(s_top - margins["top"]) > 2.0 or
            abs(s_bottom - margins["bottom"]) > 2.0 or
            abs(s_left - margins["left"]) > 2.0 or
            abs(s_right - margins["right"]) > 2.0
        ):
            errors.append((f"第{s_idx}節版面邊界設定與標準答案不符", DEDUCT_PER_ERROR))

    used_indices = set()
    matched_heading_levels = {}
    for h_idx, h_rule in enumerate(template_headings):
        target_title = h_rule["text"]
        matched = None
        if target_title.startswith(FLEXIBLE_HEADING_PREFIX):
            for idx, (sh_text, sh_lvl) in enumerate(body_heading_levels):
                if idx not in used_indices and sh_text.startswith(FLEXIBLE_HEADING_PREFIX) and len(sh_text) > len(FLEXIBLE_HEADING_PREFIX):
                    matched = (sh_text, sh_lvl)
                    used_indices.add(idx)
                    break
        else:
            for idx, (sh_text, sh_lvl) in enumerate(body_heading_levels):
                if idx not in used_indices and sh_text == target_title:
                    matched = (sh_text, sh_lvl)
                    used_indices.add(idx)
                    break

        display_name = "課程地圖(自訂科系)" if target_title.startswith(FLEXIBLE_HEADING_PREFIX) else target_title
        if matched is None or matched[1] is None:
            errors.append((f"標題「{display_name}」未正確套用標題樣式或大綱階層", DEDUCT_PER_ERROR))
        else:
            matched_heading_levels[h_idx] = matched[1]
            if target_title.startswith(FLEXIBLE_HEADING_PREFIX) and not has_valid_course_map_parens(matched[0]):
                errors.append((f"標題「{matched[0]}」未依標準答案格式加上括號(應為「課程地圖(科系)」)", DEDUCT_PER_ERROR))

    if not toc_entries:
        errors.append(("目錄未偵測到任何章節項目", DEDUCT_PER_ERROR))
    else:
        used_toc_idx = set()
        for item_order, (exp_title, exp_page, tpl_toc_level) in enumerate(template_toc_items, start=1):
            exp_toc_level = EXPECTED_TOC_LEVELS[item_order - 1] if (item_order - 1) < len(EXPECTED_TOC_LEVELS) else tpl_toc_level
            found_idx = None
            wrong_page_val = None
            matched_st_title = ""
            matched_st_level = None

            for idx, (st_title, st_page, st_level) in enumerate(toc_entries):
                if idx in used_toc_idx:
                    continue
                is_title_match = (
                    (st_title.startswith(FLEXIBLE_HEADING_PREFIX) and len(st_title) > len(FLEXIBLE_HEADING_PREFIX))
                    if exp_title.startswith(FLEXIBLE_HEADING_PREFIX)
                    else (st_title == exp_title)
                )
                if is_title_match:
                    matched_st_title = st_title
                    matched_st_level = st_level
                    if st_page == exp_page:
                        found_idx = idx
                        break
                    else:
                        found_idx = idx
                        wrong_page_val = st_page
                        break

            display_toc_name = "課程地圖(自訂科系)" if exp_title.startswith(FLEXIBLE_HEADING_PREFIX) else exp_title
            if found_idx is None:
                errors.append((f"目錄缺少「{display_toc_name}」(第{exp_page}頁)項目(-{DEDUCT_MISSING_TOC_ITEM}分)", DEDUCT_MISSING_TOC_ITEM))
            else:
                used_toc_idx.add(found_idx)
                actual_level = matched_st_level if matched_st_level is not None else matched_heading_levels.get(item_order - 1)
                if exp_toc_level is not None and actual_level is not None and actual_level != exp_toc_level:
                    errors.append((
                        f"目錄第{item_order}項「{matched_st_title}」階層錯誤(目前為階層{actual_level}，應為階層{exp_toc_level})",
                        DEDUCT_PER_ERROR
                    ))
                if exp_title.startswith(FLEXIBLE_HEADING_PREFIX) and not has_valid_course_map_parens(matched_st_title):
                    errors.append((f"目錄「{matched_st_title}」未依標準答案格式加上括號(應為「課程地圖(科系)」)", DEDUCT_PER_ERROR))
                if wrong_page_val is not None:
                    errors.append((f"目錄「{display_toc_name}」頁碼錯誤(顯示第{wrong_page_val}頁，應為第{exp_page}頁)", DEDUCT_PER_ERROR))

        for idx, (st_title, st_page, _) in enumerate(toc_entries):
            if idx not in used_toc_idx:
                errors.append((f"目錄多出非標準項目「{st_title}」(第{st_page}頁)", DEDUCT_PER_ERROR))

    return errors, docx_has_pmingliu, docx_outside_objects, has_footer_page_field


def resolve_h2_first_line_exemptions(error_items, page_first_line_texts=None):
    """
    將暫存的 __H2_SPACING__|標題|目前描述 轉為最終扣分明細：
    - 「課程地圖(...)」與「比賽經歷」固定位於每頁首行，一律列出提示但不扣分（0 分）。
    - 其餘階層二標題若在 PDF 中也偵測到位於該頁第一行，同樣列出提示但不扣分（0 分）；否則扣 5 分。
    """
    resolved = []
    for msg, pts in error_items:
        if msg.startswith("__H2_SPACING__|"):
            parts = msg.split("|", 2)
            title_txt = parts[1]
            cur_desc = parts[2]

            is_first_line = (
                title_txt.startswith(FLEXIBLE_HEADING_PREFIX)
                or (title_txt in DEFAULT_FIRST_LINE_H2_TITLES)
            )

            if not is_first_line and page_first_line_texts is not None:
                for fl_txt in page_first_line_texts:
                    if title_txt in fl_txt:
                        is_first_line = True
                        break

            if is_first_line:
                resolved.append((
                    f"階層二標題「{title_txt}」需設定與前段距離2行(目前為{cur_desc}，位於每頁首行不扣分)",
                    0
                ))
            else:
                resolved.append((
                    f"階層二標題「{title_txt}」需設定與前段距離2行(目前為{cur_desc})",
                    pts
                ))
        else:
            resolved.append((msg, pts))
    return resolved


def check_pdf_typography_and_layout(
    pdf_path, margins, docx_has_pmingliu, template_headings,
    docx_outside_objects=0, has_footer_page_field=False
):
    """
    透過實際輸出的 PDF 驗證，回傳 ([(錯誤說明, 扣分), ...], 邊界外物件數量, 各內文頁第一行文字列表)
    """
    errors = []
    page_first_line_texts = []
    try:
        doc = pymupdf.open(pdf_path)
    except Exception:
        errors.append(("無法開啟 .pdf 檔案(疑似非標準PDF檔或改副檔名偽裝)", DEDUCT_MISSING_FILE))
        return errors, docx_outside_objects, page_first_line_texts

    if len(doc) < 2:
        errors.append(("PDF總頁數不足2頁，目錄無法從第2頁開始", DEDUCT_PER_ERROR))
        doc.close()
        return errors, docx_outside_objects, page_first_line_texts

    heading_titles = {h["text"] for h in template_headings if not h["text"].startswith(FLEXIBLE_HEADING_PREFIX)}

    # --- 1. 檢查第 1 頁是否保持全空白（不可有文字或邊界外物件）與目錄頁位置/超連結 ---
    page1_text = doc[0].get_text("text").strip()
    page2_text = doc[1].get_text("text")

    if "目錄" in page1_text and "個人基本資料" in page1_text:
        errors.append(("目錄誤放在第1頁(規定從第2頁開始)", DEDUCT_PER_ERROR))
    else:
        p1_has_outside_obj = False
        m_left_chk = margins["left"]
        m_right_chk = margins["page_w"] - margins["right"]
        m_top_chk = margins["top"]
        m_bottom_chk = margins["page_h"] - margins["bottom"]
        for b in doc[0].get_text("dict").get("blocks", []):
            if b.get("type") == 1:
                r = pymupdf.Rect(b["bbox"])
                if r.x0 < m_left_chk - 3 or r.x1 > m_right_chk + 3 or r.y0 < m_top_chk - 3 or r.y1 > m_bottom_chk + 3:
                    p1_has_outside_obj = True
                    break
        if not p1_has_outside_obj:
            for d in doc[0].get_drawings():
                r = d["rect"]
                if max(r.width, r.height) > 10 and (r.x0 < m_left_chk - 3 or r.x1 > m_right_chk + 3 or r.y0 < m_top_chk - 3 or r.y1 > m_bottom_chk + 3):
                    p1_has_outside_obj = True
                    break
        if page1_text or p1_has_outside_obj:
            errors.append(("PDF第1頁未保持空白(含文字或邊界外物件)", DEDUCT_PER_ERROR))

    page2_links = doc[1].get_links()
    clean_p2_text = re.sub(r"\s+", "", page2_text)
    has_page2_toc_title = (
        ("目錄" in clean_p2_text)
        or ("錄" in clean_p2_text and (len(page2_links) > 0 or "個人基本資料" in clean_p2_text))
        or (len(page2_links) > 0 and ("個人基本資料" in clean_p2_text or "個人自傳" in clean_p2_text))
        or (len(page2_links) >= 5)
    )
    if not has_page2_toc_title:
        errors.append(("第2頁未偵測到「目錄」標題(目錄未從第2頁開始)", DEDUCT_PER_ERROR))
    if len(page2_links) == 0:
        errors.append((f"PDF第2頁目錄缺乏頁內跳轉超連結(非自動目錄轉檔)(-{DEDUCT_NO_TOC_LINK}分)", DEDUCT_NO_TOC_LINK))

    # --- 2. 統一的邊界座標定義 ---
    pdf_outside_objects_count = 0
    m_left = margins["left"]
    m_right = margins["page_w"] - margins["right"]
    m_top = margins["top"]
    m_bottom = margins["page_h"] - margins["bottom"]
    content_w = m_right - m_left
    content_h = m_bottom - m_top
    tol = 3.0
    cm_tol = 15.0  # 課程地圖主圖邊界容許誤差 (15pt)

    all_extracted_lines = []

    for page_idx, page in enumerate(doc):
        if not docx_has_pmingliu:
            page_pmingliu = set()
            for font_info in page.get_fonts():
                clean_name = font_info[3].split("+")[-1].strip().lower()
                if clean_name in FORBIDDEN_FONTS:
                    page_pmingliu.add(font_info[3])
            if page_pmingliu:
                errors.append((f"PDF第{page_idx+1}頁內嵌字型包含細明體/新細明體({','.join(sorted(page_pmingliu))})", DEDUCT_PER_ERROR))

        page_dict = page.get_text("dict")
        image_rects = []
        span_items = []
        vector_rects = []
        line_items = []

        for b in page_dict.get("blocks", []):
            bbox = pymupdf.Rect(b["bbox"])
            if b.get("type") == 1:
                image_rects.append(bbox)
            elif b.get("type") == 0:
                for line in b.get("lines", []):
                    l_rect = pymupdf.Rect(line["bbox"])
                    l_text = "".join(s.get("text", "") for s in line.get("spans", [])).strip()
                    if not l_text:
                        continue
                    all_extracted_lines.append((page_idx, l_text, line))
                    line_items.append((l_rect, l_text))
                    for s in line.get("spans", []):
                        s_txt = s.get("text", "").strip()
                        if s_txt:
                            span_items.append((pymupdf.Rect(s["bbox"]), s_txt))

        # 記錄內文頁（第 3 頁起）最上方第一行非頁碼文字，供判定階層二標題是否位於每頁首行
        if page_idx >= 2 and line_items:
            non_page_lines = [
                (r, txt) for r, txt in line_items
                if not is_page_number_token(txt) and r.y0 < margins["page_h"] * 0.85
            ]
            if non_page_lines:
                top_line = min(non_page_lines, key=lambda x: x[0].y0)
                page_first_line_texts.append(top_line[1])

        for d in page.get_drawings():
            r = d["rect"]
            if max(r.width, r.height) > 10 and min(r.width, r.height) > 0.5:
                vector_rects.append(r)

        # --- 第一步（僅針對內文頁 PDF 第 3 頁起）： ---
        badge_text_rects = []
        badge_base_img_indices = set()

        if page_idx >= 2:
            expected_page_num = str(page_idx - 1)
            header_zone_bottom = m_top + 15.0
            footer_zone_top = margins["page_h"] * 0.65

            header_page_num_tokens = []
            for s_bbox, s_txt in span_items:
                if is_page_number_token(s_txt) and s_bbox.y1 <= header_zone_bottom:
                    header_page_num_tokens.append(s_txt)
            if header_page_num_tokens:
                errors.append((
                    f"內文第{expected_page_num}頁(PDF第{page_idx+1}頁)頁首多出頁碼({','.join(header_page_num_tokens)})",
                    DEDUCT_PER_ERROR
                ))

            candidate_badge_imgs = []
            for idx, img_r in enumerate(image_rects):
                img_cx = (img_r.x0 + img_r.x1) / 2
                if (m_left <= img_cx <= m_right) and (img_r.width * img_r.height > content_w * content_h * 0.45):
                    continue
                if img_r.y0 >= footer_zone_top:
                    img_is_outside = (
                        (img_r.x0 < m_left - tol) or (img_r.x1 > m_right + tol) or
                        (img_r.y0 < m_top - tol) or (img_r.y1 > m_bottom + tol)
                    )
                    if img_is_outside:
                        candidate_badge_imgs.append((idx, img_r))

            bottom_short_spans = [
                (s_bbox, s_txt) for s_bbox, s_txt in span_items
                if s_bbox.y0 >= footer_zone_top and len(s_txt.strip()) <= 3
            ]

            has_valid_page_badge = False

            for s_bbox, s_txt in bottom_short_spans:
                if expected_page_num in s_txt:
                    center_pt = pymupdf.Point((s_bbox.x0 + s_bbox.x1) / 2, (s_bbox.y0 + s_bbox.y1) / 2)
                    best_idx = None
                    best_area = float("inf")
                    for idx, img_r in candidate_badge_imgs:
                        if img_r.contains(center_pt) or img_r.intersects(s_bbox):
                            area = img_r.width * img_r.height
                            if area < best_area:
                                best_area = area
                                best_idx = idx
                    if best_idx is not None:
                        has_valid_page_badge = True
                        badge_text_rects.append(s_bbox)
                        badge_base_img_indices.add(best_idx)

            if not has_valid_page_badge and candidate_badge_imgs and has_footer_page_field:
                for idx, img_r in candidate_badge_imgs:
                    inner_rect = pymupdf.Rect(img_r.x0 + 2, img_r.y0 + 2, img_r.x1 - 2, img_r.y1 - 2)
                    for s_bbox, s_txt in bottom_short_spans:
                        center_pt = pymupdf.Point((s_bbox.x0 + s_bbox.x1) / 2, (s_bbox.y0 + s_bbox.y1) / 2)
                        if inner_rect.contains(center_pt):
                            has_valid_page_badge = True
                            badge_text_rects.append(s_bbox)
                            badge_base_img_indices.add(idx)
                            break
                    if has_valid_page_badge:
                        break

            if not has_valid_page_badge and not candidate_badge_imgs:
                for s_bbox, s_txt in bottom_short_spans:
                    if expected_page_num in s_txt:
                        if (s_bbox.x0 < m_left - tol) or (s_bbox.x1 > m_right + tol) or (s_bbox.y1 > m_bottom + tol):
                            has_valid_page_badge = True
                            badge_text_rects.append(s_bbox)

            if not has_valid_page_badge:
                if candidate_badge_imgs:
                    errors.append((
                        f"內文第{expected_page_num}頁(PDF第{page_idx+1}頁)右下角圖案內缺少頁碼「{expected_page_num}」",
                        DEDUCT_PER_ERROR
                    ))
                else:
                    errors.append((
                        f"內文第{expected_page_num}頁(PDF第{page_idx+1}頁)右下角缺少「底圖+頁碼文字方塊」",
                        DEDUCT_PER_ERROR
                    ))

        # --- 第二步：統計「邊界外物件或照片」與識別「課程地圖主圖」 ---
        course_map_images = []
        has_course_map_heading_on_page = any(
            l_text.startswith(FLEXIBLE_HEADING_PREFIX) for _, l_text in line_items
        )

        for idx, img_r in enumerate(image_rects):
            if idx in badge_base_img_indices:
                continue  # 頁碼底圖已排除

            img_cx = (img_r.x0 + img_r.x1) / 2
            is_centered_in_body = (m_left <= img_cx <= m_right)
            img_area = img_r.width * img_r.height

            is_course_map_img = (page_idx >= 2) and is_centered_in_body and (
                (has_course_map_heading_on_page and img_area > content_w * content_h * 0.30)
                or (img_area > content_w * content_h * 0.55)
            )
            if is_course_map_img:
                course_map_images.append(img_r)
            else:
                is_outside = (
                    (img_r.x0 < m_left - tol) or (img_r.x1 > m_right + tol) or
                    (img_r.y0 < m_top - tol) or (img_r.y1 > m_bottom + tol)
                )
                if is_outside:
                    pdf_outside_objects_count += 1

        for r in vector_rects:
            if max(r.width, r.height) <= content_w * 0.65:
                is_outside = (
                    (r.x0 < m_left - tol) or (r.x1 > m_right + tol) or
                    (r.y0 < m_top - tol) or (r.y1 > m_bottom + tol)
                )
                if not is_outside:
                    continue
                is_same_as_badge = any(
                    r.intersects(image_rects[b_idx]) and abs(r.width - image_rects[b_idx].width) < 10 and abs(r.height - image_rects[b_idx].height) < 10
                    for b_idx in badge_base_img_indices
                )
                if not is_same_as_badge:
                    pdf_outside_objects_count += 1

        # --- 第三步（僅針對內文頁 PDF 第 3 頁起）：檢查「內文大圖或標題突出邊界」與「內文與頁首/頁尾干涉」 ---
        if page_idx >= 2:
            header_footer_rects = []
            body_text_rects = []
            heading_rects = []

            for l_rect, l_text in line_items:
                if is_page_number_token(l_text):
                    if l_rect.y0 < margins["page_h"] * 0.2 or l_rect.y1 > margins["page_h"] * 0.8:
                        header_footer_rects.append((l_rect, l_text))
                    continue

                if any(l_rect.intersects(b_rect) for b_rect in badge_text_rects):
                    continue

                is_heading = (l_text in heading_titles) or l_text.startswith(FLEXIBLE_HEADING_PREFIX)
                if is_heading:
                    heading_rects.append((l_rect, l_text))
                    body_text_rects.append((l_rect, l_text))
                elif (l_rect.y1 <= margins["header_dist"] + 22) or (l_rect.y0 >= margins["page_h"] - margins["footer_dist"] - 22):
                    if len(l_text) > 12:
                        body_text_rects.append((l_rect, l_text))
                    else:
                        header_footer_rects.append((l_rect, l_text))
                else:
                    body_text_rects.append((l_rect, l_text))

            page_body_out_of_bounds = False
            out_reasons = []

            for cm_r in course_map_images:
                if (cm_r.x0 < m_left - cm_tol) or (cm_r.x1 > m_right + cm_tol) or (cm_r.y0 < m_top - cm_tol) or (cm_r.y1 > m_bottom + cm_tol):
                    page_body_out_of_bounds = True
                    out_reasons.append("內文大圖(課程地圖)超出邊界")
                    break

            for h_rect, h_str in heading_rects:
                if (h_rect.x0 < m_left - tol) or (h_rect.x1 > m_right + tol) or (h_rect.y0 < m_top - tol) or (h_rect.y1 > m_bottom + tol):
                    page_body_out_of_bounds = True
                    out_reasons.append(f"標題「{h_str[:12]}」超出邊界")
                    break

            if page_body_out_of_bounds:
                errors.append((f"PDF第{page_idx+1}頁內文突出至邊界外({'、'.join(out_reasons)})", DEDUCT_PER_ERROR))

            page_hf_conflict = False
            conflict_reasons = []

            for hf_rect, hf_str in header_footer_rects:
                for t_rect, t_str in body_text_rects:
                    if t_rect.intersects(hf_rect):
                        page_hf_conflict = True
                        conflict_reasons.append(f"內文「{t_str[:8]}」與頁首/頁尾「{hf_str[:8]}」重疊")
                        break
                if not page_hf_conflict:
                    for cm_r in course_map_images:
                        if cm_r.intersects(hf_rect):
                            page_hf_conflict = True
                            conflict_reasons.append(f"課程地圖大圖與頁首/頁尾「{hf_str[:8]}」重疊")
                            break
                if page_hf_conflict:
                    break

            if not page_hf_conflict:
                extreme_top_y = 12.0
                extreme_bottom_y = margins["page_h"] - 12.0
                for t_rect, t_str in body_text_rects:
                    if t_rect.y0 < extreme_top_y or t_rect.y1 > extreme_bottom_y:
                        page_hf_conflict = True
                        conflict_reasons.append(f"內文「{t_str[:10]}」侵入頁首/頁尾區域")
                        break
                if not page_hf_conflict:
                    for cm_r in course_map_images:
                        if cm_r.y0 < extreme_top_y or cm_r.y1 > extreme_bottom_y:
                            page_hf_conflict = True
                            conflict_reasons.append("課程地圖大圖侵入頁首/頁尾區域")
                            break

            if page_hf_conflict:
                errors.append((f"PDF第{page_idx+1}頁內文與頁首/頁尾互相干涉({'、'.join(conflict_reasons)})", DEDUCT_PER_ERROR))

    outside_objects_count = max(docx_outside_objects, pdf_outside_objects_count)
    if outside_objects_count < MIN_OUTSIDE_OBJECTS:
        errors.append((f"邊界外物件/照片不足3個(排除頁碼圖示後僅偵測到 {outside_objects_count} 個)", DEDUCT_PER_ERROR))

    # --- 3. 逐處檢查三個避頭尾解除錨點是否皆出現在行首（每少 1 處扣 5 分） ---
    anchor1_ok = any(l_text.startswith("、寫作、閱讀、程式設計") for _, l_text, _ in all_extracted_lines)
    anchor2_ok = any(l_text.startswith("。") for _, l_text, _ in all_extracted_lines)
    anchor3_ok = any(l_text.startswith("」就是一所最大的學校") for _, l_text, _ in all_extracted_lines)

    if not anchor1_ok:
        errors.append(("避頭尾設定錯誤：內文第3頁「、寫作、閱讀、程式設計」的「、」未在行首", DEDUCT_PER_ERROR))
    if not anchor2_ok:
        errors.append(("避頭尾設定錯誤：內文第3頁「人生觀念。」的「。」未在行首", DEDUCT_PER_ERROR))
    if not anchor3_ok:
        errors.append(("避頭尾設定錯誤：內文第5頁「因為「社會」」的「」」未在行首", DEDUCT_PER_ERROR))

    # --- 4. 逐行檢查標點符號是否與文字佔相同寬度（僅針對內文頁第3頁起，排除第2頁目錄折行） ---
    for page_idx, line_text, line_obj in all_extracted_lines:
        if page_idx < 2 or len(line_text) < 18:
            continue
        spans = line_obj.get("spans", [])
        line_width = pymupdf.Rect(line_obj["bbox"]).width
        avg_font_size = sum(s.get("size", 12) for s in spans) / max(1, len(spans))
        has_punct = any(ch in FULLWIDTH_PUNCTUATIONS for ch in line_text)

        if has_punct and avg_font_size > 0:
            expected_equal_width = len(line_text) * avg_font_size
            if (line_width / expected_equal_width) < 0.88:
                errors.append((f"PDF第{page_idx+1}頁標點未與文字佔相同寬度(「{line_text[:10]}...」)", DEDUCT_PER_ERROR))

    doc.close()
    return errors, outside_objects_count, page_first_line_texts


def grade_all():
    if not os.path.exists(TEMPLATE_DOCX):
        print(f"找不到標準答案 Word 檔：{TEMPLATE_DOCX}")
        return
    if not os.path.exists(TEMPLATE_PDF):
        print(f"找不到標準答案 PDF 檔：{TEMPLATE_PDF}")
        return

    os.makedirs(SUBMISSIONS_DIR, exist_ok=True)
    margins, template_headings, template_toc_items, template_para_indents, long_para_default_ind, short_para_default_ind, template_fixed_paras = get_template_margins_and_rules(TEMPLATE_DOCX)

    # 依「檔名前六個字元（不分大小寫）」將 .docx 與 .pdf 檔案歸戶配對
    submission_groups = {}
    for f in sorted(os.listdir(SUBMISSIONS_DIR)):
        if f.startswith("~$"):
            continue
        ext = Path(f).suffix.lower()
        if ext not in (".docx", ".pdf"):
            continue
        stem = Path(f).stem
        prefix_key = stem[:6].upper()
        if prefix_key not in submission_groups:
            submission_groups[prefix_key] = {"docx": None, "pdf": None}
        if ext == ".docx" and submission_groups[prefix_key]["docx"] is None:
            submission_groups[prefix_key]["docx"] = os.path.join(SUBMISSIONS_DIR, f)
        elif ext == ".pdf" and submission_groups[prefix_key]["pdf"] is None:
            submission_groups[prefix_key]["pdf"] = os.path.join(SUBMISSIONS_DIR, f)

    if not submission_groups:
        print(f"請將學生的 .docx 與 .pdf 檔案放入「{SUBMISSIONS_DIR}」資料夾後再執行！")
        return

    results = []
    for sid in sorted(submission_groups.keys()):
        docx_path = submission_groups[sid]["docx"]
        pdf_path = submission_groups[sid]["pdf"]
        all_error_items = []
        outside_cnt = 0
        docx_has_pmingliu = False
        docx_outside_objects = 0
        has_footer_page_field = False
        page_first_line_texts = None

        if docx_path is None:
            all_error_items.append((f"缺交 .docx 原始檔(-{DEDUCT_MISSING_FILE}分)", DEDUCT_MISSING_FILE))
        if pdf_path is None:
            all_error_items.append((f"缺交 .pdf 檔案(-{DEDUCT_MISSING_FILE}分)", DEDUCT_MISSING_FILE))

        if docx_path is not None:
            docx_errs, docx_has_pmingliu, docx_outside_objects, has_footer_page_field = check_docx_structure(
                docx_path, template_headings, template_toc_items, margins,
                template_para_indents, long_para_default_ind, short_para_default_ind, template_fixed_paras
            )
            all_error_items.extend(docx_errs)

        if pdf_path is not None:
            pdf_errs, outside_cnt, page_first_line_texts = check_pdf_typography_and_layout(
                pdf_path, margins, docx_has_pmingliu, template_headings,
                docx_outside_objects, has_footer_page_field
            )
            all_error_items.extend(pdf_errs)
        else:
            outside_cnt = docx_outside_objects

        # 結算位於每頁首行的階層二標題（列出提示但設為 0 分不扣分）
        all_error_items = resolve_h2_first_line_exemptions(all_error_items, page_first_line_texts)

        total_deduction = sum(pts for _, pts in all_error_items)
        error_msgs = [msg for msg, _ in all_error_items]
        error_count = sum(1 for _, pts in all_error_items if pts > 0)
        final_score = max(0, MAX_SCORE - total_deduction)

        results.append({
            "學號/檔名(前六碼)": sid,
            "比對檔案": f"{os.path.basename(docx_path) if docx_path else '無'} / {os.path.basename(pdf_path) if pdf_path else '無'}",
            "最終成績": final_score,
            "扣分項目數": error_count,
            "邊界外物件組數": outside_cnt,
            "扣分明細(無超連結-40/缺檔-10/缺目錄項-10/其餘-5)": "；".join(error_msgs) if error_msgs else "全對（無扣分）"
        })

    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    output_excel_path = f"{OUTPUT_EXCEL_PREFIX}_{timestamp}.xlsx"

    df = pd.DataFrame(results)
    df.to_excel(output_excel_path, index=False)
    print(f"批改完成！共批改 {len(results)} 份作業，結果已匯出至：{output_excel_path}")
    print(df.to_string(index=False))


if __name__ == "__main__":
    grade_all()
