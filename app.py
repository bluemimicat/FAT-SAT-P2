{\rtf1\ansi\ansicpg950\cocoartf2867
\cocoatextscaling0\cocoaplatform0{\fonttbl\f0\fswiss\fcharset0 Helvetica;}
{\colortbl;\red255\green255\blue255;}
{\*\expandedcolortbl;;}
\paperw11900\paperh16840\margl1440\margr1440\vieww11520\viewh8400\viewkind0
\pard\tx720\tx1440\tx2160\tx2880\tx3600\tx4320\tx5040\tx5760\tx6480\tx7200\tx7920\tx8640\pardirnatural\partightenfactor0

\f0\fs24 \cf0 import streamlit as st\
import os\
import re\
import io\
import sys\
from datetime import datetime\
import colorsys\
import openpyxl\
from pptx import Presentation\
from pptx.dml.color import RGBColor\
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR\
from pptx.util import Pt\
\
# ========== \uc0\u20840 \u22495 \u35373 \u23450  (\u20445 \u30041 \u24744 \u30340 \u35373 \u23450 ) ==========\
\
FONT_NAME = "Montserrat"  # \uc0\u20840 \u27284 \u32113 \u19968 \u23383 \u22411 \
FONT_SIZE_PT = 6          # \uc0\u25976 \u23383 \u29992 \u23383 \u32026 \
TEXT_FONT_SIZE_PT = 5     # \uc0\u32020 \u25991 \u23383 \u29992 \u23383 \u32026 \
SHEET_NAME = "For overall page"  # Excel \uc0\u24037 \u20316 \u34920 \u21517 \u31281 \
NA_TOKENS = \{"", "-", "N/A", "NA", "na", "n/a"\}\
DASH_TOKENS = \{"-", "\'96"\}  # \uc0\u23560 \u38272 \u32113 \u19968  dash \u28784 \u33394 \u29992 \
\
\
# ========== \uc0\u20849 \u29992 \u24037 \u20855 \u65306 Excel \u26085 \u26399 \u20597 \u28204  (\u37007 \u36655 \u19981 \u35722 ) ==========\
\
def extract_latest_date(ws):\
    """\
    \uc0\u24478 \u25972 \u20491  Sheet \u33258 \u21205 \u25214 \u20986 \u26368 \u26032 \u26085 \u26399 \u65292 \u22238 \u20659 \u23383 \u20018 \u26684 \u24335  MM/DD/YYYY\u12290 \
    """\
    date_candidates = []\
\
    for row in ws.iter_rows(values_only=True):\
        for v in row:\
            if isinstance(v, datetime):\
                date_candidates.append(v.date())\
            elif isinstance(v, str):\
                s = v.strip()\
                # YYYY/MM/DD or YYYY-MM-DD\
                m = re.search(r"(\\d\{4\})[-/](\\d\{1,2\})[-/](\\d\{1,2\})", s)\
                if m:\
                    try:\
                        yyyy, mm, dd = map(int, m.groups())\
                        date_candidates.append(datetime(yyyy, mm, dd).date())\
                    except Exception:\
                        pass\
\
                # MM/DD/YYYY or MM-DD-YYYY\
                m2 = re.search(r"(\\d\{1,2\})[-/](\\d\{1,2\})[-/](\\d\{4\})", s)\
                if m2:\
                    try:\
                        mm, dd, yyyy = map(int, m2.groups())\
                        date_candidates.append(datetime(yyyy, mm, dd).date())\
                    except Exception:\
                        pass\
\
    if not date_candidates:\
        return None\
\
    latest = max(date_candidates)\
    return latest.strftime("%m/%d/%Y")\
\
\
# ========== \uc0\u25976 \u20540 \u24037 \u20855  (\u37007 \u36655 \u19981 \u35722 ) ==========\
\
def parse_percentage(value):\
    if value is None:\
        return None\
\
    if isinstance(value, str):\
        v = value.strip()\
        if v.endswith('%'):\
            v = v[:-1].strip()\
\
        m = re.search(r"[-+]?\\d*\\.?\\d+", v)\
        if not m:\
            return None\
\
        try:\
            num = float(m.group())\
        except Exception:\
            return None\
    else:\
        try:\
            num = float(value)\
        except Exception:\
            return None\
\
    if 0 <= num <= 1:\
        return num * 100.0\
\
    return num\
\
\
# ========== HSL \uc0\u26580 \u21644 \u28472 \u23652 \u38991 \u33394  (\u37007 \u36655 \u19981 \u35722 ) ==========\
\
def blend_with_white(rgb, factor=0.15):\
    r, g, b = rgb\
    r = int(r + (255 - r) * factor)\
    g = int(g + (255 - g) * factor)\
    b = int(b + (255 - b) * factor)\
    return r, g, b\
\
\
def percentage_to_color(pct):\
    if pct is None:\
        return None\
\
    pct = max(0.0, min(100.0, pct))\
\
    if pct <= 0.5:\
        base_rgb = (229, 150, 57)\
        r, g, b = blend_with_white(base_rgb, factor=0.15)\
        return RGBColor(r, g, b)\
\
    if pct >= 99.5:\
        h_green, s_green, l_green = 110.0 / 360.0, 0.55, 0.82\
        r_f, g_f, b_f = colorsys.hls_to_rgb(h_green, l_green, s_green)\
        base_rgb = (\
            int(round(r_f * 255)),\
            int(round(g_f * 255)),\
            int(round(b_f * 255)),\
        )\
        r, g, b = blend_with_white(base_rgb, factor=0.15)\
        return RGBColor(r, g, b)\
\
    h_orange, l_orange, s_orange = colorsys.rgb_to_hls(229/255.0, 150/255.0, 57/255.0)\
    h_yellow, l_yellow, s_yellow = colorsys.rgb_to_hls(255/255.0, 230/255.0, 153/255.0)\
\
    t = min(pct, 90.0) / 90.0\
\
    h = h_orange + (h_yellow - h_orange) * t\
    l = l_orange + (l_yellow - l_orange) * t\
    s = s_orange + (s_yellow - s_orange) * t\
\
    r_f, g_f, b_f = colorsys.hls_to_rgb(h, l, s)\
    base_rgb = (\
        int(round(r_f * 255)),\
        int(round(g_f * 255)),\
        int(round(b_f * 255)),\
    )\
\
    if pct >= 90.0:\
        r, g, b = blend_with_white(base_rgb, factor=0.30)\
    else:\
        r, g, b = blend_with_white(base_rgb, factor=0.18)\
\
    return RGBColor(r, g, b)\
\
\
# ========== \uc0\u35712 \u21462  Excel (\u24494 \u35519 \u65306 \u25903 \u25588  File Object) ==========\
\
def load_excel_data(excel_file, sheet_name):\
    # Streamlit \uc0\u19978 \u20659 \u30340 \u26159  BytesIO\u65292 openpyxl \u25903 \u25588 \u30452 \u25509 \u35712 \u21462 \
    wb = openpyxl.load_workbook(excel_file, data_only=True)\
    if sheet_name not in wb.sheetnames:\
        st.error(f"Excel \uc0\u20013 \u25214 \u19981 \u21040 \u24037 \u20316 \u34920 \u65306 \{sheet_name\}")\
        st.stop()\
        \
    ws = wb[sheet_name]\
    auto_date_str = extract_latest_date(ws)\
\
    data = \{\}\
    start_row = 4\
    end_row = 24\
\
    for r in range(start_row, end_row + 1):\
        row_data = \{\
            "rf": ws.cell(row=r, column=7).value,\
            "rs": ws.cell(row=r, column=8).value,\
            "lf": ws.cell(row=r, column=11).value,\
            "ls": ws.cell(row=r, column=12).value,\
            "rf_fat_checks": [ws.cell(row=r, column=c).value for c in range(19, 24)],\
            "rs_sat_checks": [ws.cell(row=r, column=c).value for c in range(24, 28)],\
            "lf_fat_checks": [ws.cell(row=r, column=c).value for c in range(29, 34)],\
            "ls_sat_checks": [ws.cell(row=r, column=c).value for c in range(34, 38)],\
        \}\
        data[r] = row_data\
\
    return data, auto_date_str\
\
\
# ========== \uc0\u26684 \u23376 \u27171 \u24335  (\u37007 \u36655 \u19981 \u35722 ) ==========\
\
def style_cell(cell, value, old_text=None):\
    is_na = False\
    is_text = False\
    pct = None\
\
    if value is None:\
        is_na = True\
    elif isinstance(value, str):\
        v_strip = value.strip()\
        if v_strip in NA_TOKENS:\
            is_na = True\
        else:\
            pct = parse_percentage(value)\
            if pct is None:\
                is_text = True\
    else:\
        pct = parse_percentage(value)\
\
    if is_na:\
        if isinstance(value, str) and value.strip() == "-":\
            new_text = "-"\
        else:\
            new_text = "\'96"\
    elif is_text:\
        new_text = str(value).strip()\
    else:\
        new_text = f"\{pct:.0f\}%"\
\
    old_norm = (old_text or "").strip()\
    new_norm = new_text.strip()\
    changed = (not is_na and not is_text and old_norm != "" and old_norm != new_norm)\
\
    cell.text = new_text\
\
    fill = cell.fill\
    fill.solid()\
    if is_na or is_text:\
        fill.fore_color.rgb = RGBColor(200, 200, 200)\
    else:\
        color = percentage_to_color(pct)\
        if color:\
            fill.fore_color.rgb = color\
\
    if is_na or is_text:\
        font_rgb = RGBColor(80, 80, 80)\
    else:\
        font_rgb = RGBColor(0, 0, 255) if changed else RGBColor(0, 0, 0)\
\
    tf = cell.text_frame\
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE\
\
    for para in tf.paragraphs:\
        para.alignment = PP_ALIGN.CENTER\
        for run in para.runs:\
            run.font.name = FONT_NAME\
            run.font.size = Pt(TEXT_FONT_SIZE_PT if is_text else FONT_SIZE_PT)\
            run.font.color.rgb = font_rgb\
\
\
# ========== PPT \uc0\u34389 \u29702 \u24037 \u20855  (\u37007 \u36655 \u19981 \u35722 ) ==========\
\
def force_uniform_grey(cell):\
    text = (cell.text or "").strip()\
    if text not in DASH_TOKENS:\
        return\
\
    cell.text = text\
    fill = cell.fill\
    fill.solid()\
    fill.fore_color.rgb = RGBColor(200, 200, 200)\
\
    tf = cell.text_frame\
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE\
    for para in tf.paragraphs:\
        para.alignment = PP_ALIGN.CENTER\
        for run in para.runs:\
            run.font.name = FONT_NAME\
            run.font.size = Pt(FONT_SIZE_PT)\
            run.font.color.rgb = RGBColor(80, 80, 80)\
\
def normalize_all_dash_cells(prs):\
    for slide in prs.slides:\
        for shape in slide.shapes:\
            if not getattr(shape, "has_table", False):\
                continue\
            table = shape.table\
            for row in table.rows:\
                for cell in row.cells:\
                    force_uniform_grey(cell)\
\
def normalize_all_fonts(prs):\
    for slide in prs.slides:\
        for shape in slide.shapes:\
            if getattr(shape, "has_text_frame", False):\
                tf = shape.text_frame\
                for para in tf.paragraphs:\
                    for run in para.runs:\
                        run.font.name = FONT_NAME\
\
def find_table_by_size(slide, rows, cols):\
    for shape in slide.shapes:\
        if getattr(shape, "has_table", False):\
            t = shape.table\
            if len(t.rows) == rows and len(t.columns) == cols:\
                return t\
    return None\
\
def find_status_col(table, keyword):\
    for c in range(len(table.columns)):\
        if keyword in table.cell(0, c).text:\
            return c\
    return None\
\
\
# ========== PPT \uc0\u26356 \u26032 \u37007 \u36655  (\u37007 \u36655 \u19981 \u35722 ) ==========\
\
def update_overall_slide0(prs, excel_data):\
    slide = prs.slides[0]\
    tables = [s.table for s in slide.shapes if getattr(s, "has_table", False)]\
    if len(tables) < 2:\
        st.warning("Slide 0 \uc0\u25214 \u19981 \u21040 \u38928 \u26399 \u30340  2 \u20491 \u20197 \u19978  table\u65292 \u21487 \u33021  PPT \u27169 \u26495 \u26377 \u35722 \u12290 ")\
        return\
\
    table = tables[1]\
    for excel_row, d in excel_data.items():\
        rf, rs, lf, ls = d["rf"], d["rs"], d["lf"], d["ls"]\
        ppt_row_idx = excel_row - 2\
        if ppt_row_idx >= len(table.rows):\
            continue\
\
        row = table.rows[ppt_row_idx]\
        mapping = [\
            (5, rf), (6, rs), (9, lf), (10, ls),\
        ]\
        for col_idx, val in mapping:\
            cell = row.cells[col_idx]\
            old_text = cell.text\
            style_cell(cell, val, old_text)\
\
def update_fat_sat_slides(prs, excel_data):\
    # Slide 2: Right-eye FAT\
    slide = prs.slides[1]\
    table = find_table_by_size(slide, 23, 12)\
    if table:\
        col_status = find_status_col(table, "FAT Status")\
        if col_status is not None:\
            for ppt_row_idx in range(2, len(table.rows)):\
                excel_row = ppt_row_idx + 2\
                if excel_row not in excel_data: continue\
                d = excel_data[excel_row]\
                rf = d["rf"]\
                rf_fat_checks = d["rf_fat_checks"]\
                row = table.rows[ppt_row_idx]\
                style_cell(row.cells[col_status], rf, row.cells[col_status].text)\
                for i, col_idx in enumerate(range(4, 9)):\
                    if i >= len(rf_fat_checks): break\
                    style_cell(row.cells[col_idx], rf_fat_checks[i], row.cells[col_idx].text)\
\
    # Slide 3: Left-eye FAT\
    slide = prs.slides[2]\
    table = find_table_by_size(slide, 20, 12)\
    if table:\
        col_status = find_status_col(table, "FAT Status")\
        if col_status is not None:\
            for ppt_row_idx in range(2, len(table.rows)):\
                excel_row = ppt_row_idx + 2\
                if excel_row not in excel_data: continue\
                d = excel_data[excel_row]\
                lf = d["lf"]\
                lf_fat_checks = d["lf_fat_checks"]\
                row = table.rows[ppt_row_idx]\
                style_cell(row.cells[col_status], lf, row.cells[col_status].text)\
                for i, col_idx in enumerate(range(4, 9)):\
                    if i >= len(lf_fat_checks): break\
                    style_cell(row.cells[col_idx], lf_fat_checks[i], row.cells[col_idx].text)\
\
    # Slide 4: Right-eye SAT\
    slide = prs.slides[3]\
    table = find_table_by_size(slide, 23, 18)\
    if table:\
        col_status = find_status_col(table, "SAT Status")\
        if col_status is not None:\
            for ppt_row_idx in range(2, len(table.rows)):\
                excel_row = ppt_row_idx + 2\
                if excel_row not in excel_data: continue\
                d = excel_data[excel_row]\
                rs = d["rs"]\
                rs_sat_checks = d["rs_sat_checks"]\
                row = table.rows[ppt_row_idx]\
                style_cell(row.cells[col_status], rs, row.cells[col_status].text)\
                for i, col_idx in enumerate(range(4, 8)):\
                    if i >= len(rs_sat_checks): break\
                    style_cell(row.cells[col_idx], rs_sat_checks[i], row.cells[col_idx].text)\
\
    # Slide 5: Left-eye SAT\
    slide = prs.slides[4]\
    table = find_table_by_size(slide, 20, 18)\
    if table:\
        col_status = find_status_col(table, "SAT Status")\
        if col_status is not None:\
            for ppt_row_idx in range(2, len(table.rows)):\
                excel_row = ppt_row_idx + 2\
                if excel_row not in excel_data: continue\
                d = excel_data[excel_row]\
                ls = d["ls"]\
                ls_sat_checks = d["ls_sat_checks"]\
                row = table.rows[ppt_row_idx]\
                style_cell(row.cells[col_status], ls, row.cells[col_status].text)\
                for i, col_idx in enumerate(range(4, 8)):\
                    if i >= len(ls_sat_checks): break\
                    style_cell(row.cells[col_idx], ls_sat_checks[i], row.cells[col_idx].text)\
\
def update_detail_blocks_for_page3_and_page5(prs, excel_file, sheet_name):\
    # \uc0\u37325 \u38283 \u19968 \u27425  Excel \u20197 \u30906 \u20445 \u25351 \u37341 \u37325 \u32622  (Streamlit BytesIO \u29305 \u24615 )\
    excel_file.seek(0)\
    wb = openpyxl.load_workbook(excel_file, data_only=True)\
    ws = wb[sheet_name]\
\
    # Slide 3 (index 2)\
    slide3 = prs.slides[2]\
    table3 = find_table_by_size(slide3, 20, 12)\
    if table3:\
        for i in range(11):\
            excel_row = 14 + i\
            ppt_row = 9 + i\
            val = ws.cell(row=excel_row, column=11).value\
            style_cell(table3.cell(ppt_row, 3), val, table3.cell(ppt_row, 3).text)\
            for j, col_excel in enumerate(range(29, 34)):\
                val = ws.cell(row=excel_row, column=col_excel).value\
                style_cell(table3.cell(ppt_row, 4+j), val, table3.cell(ppt_row, 4+j).text)\
\
    # Slide 5 (index 4)\
    slide5 = prs.slides[4]\
    table5 = find_table_by_size(slide5, 20, 18)\
    if table5:\
        for i in range(11):\
            excel_row = 14 + i\
            ppt_row = 9 + i\
            val = ws.cell(row=excel_row, column=12).value\
            style_cell(table5.cell(ppt_row, 3), val, table5.cell(ppt_row, 3).text)\
            for j, col_excel in enumerate(range(34, 38)):\
                val = ws.cell(row=excel_row, column=col_excel).value\
                style_cell(table5.cell(ppt_row, 4+j), val, table5.cell(ppt_row, 4+j).text)\
\
def update_cutoff_dates(prs, cutoff_str):\
    token = "Last cut-off date"\
    for slide in prs.slides:\
        for shape in slide.shapes:\
            if getattr(shape, "has_text_frame", False):\
                if token in shape.text:\
                    shape.text = f"\{token\} \{cutoff_str\}"\
\
\
# ========== Streamlit \uc0\u20027 \u31243 \u24335  ==========\
\
def main_app():\
    st.set_page_config(page_title="\uc0\u33258 \u21205 \u21270 \u22577 \u34920 \u29983 \u25104 \u22120 ", layout="wide")\
    \
    st.title("\uc0\u55357 \u56522  \u33258 \u21205 \u21270  FAT/SAT \u31777 \u22577 \u29983 \u25104 \u22120 ")\
    st.markdown("""\
    \uc0\u27492 \u24037 \u20855 \u23559 \u35712 \u21462  **Excel** \u30340 \u26368 \u26032 \u29376 \u24907 \u65292 \u33258 \u21205 \u26356 \u26032 \u21040  **PowerPoint** \u31777 \u22577 \u20013 \u12290 \
    1. \uc0\u19978 \u20659 \u36039 \u26009 \u20358 \u28304  Excel (`.xlsx`)\
    2. \uc0\u19978 \u20659 \u31777 \u22577 \u27169 \u26495  PPT (`.pptx`)\
    3. \uc0\u40670 \u25802 \u22519 \u34892 \u20006 \u19979 \u36617 \u32080 \u26524 \
    """)\
\
    col1, col2 = st.columns(2)\
    \
    with col1:\
        uploaded_excel = st.file_uploader("\uc0\u55357 \u56514  \u19978 \u20659  Excel \u27284 \u26696 ", type=["xlsx"])\
    with col2:\
        uploaded_ppt = st.file_uploader("\uc0\u55357 \u56514  \u19978 \u20659  PowerPoint \u27169 \u26495 ", type=["pptx"])\
\
    # Cut-off Date \uc0\u36984 \u38917 \
    cutoff_option = st.radio("\uc0\u35373 \u23450  Cut-off Date", ("\u33258 \u21205 \u20597 \u28204  (\u24478  Excel)", "\u25163 \u21205 \u36664 \u20837 "))\
    manual_cutoff = ""\
    if cutoff_option == "\uc0\u25163 \u21205 \u36664 \u20837 ":\
        manual_cutoff = st.text_input("\uc0\u35531 \u36664 \u20837 \u26085 \u26399  (\u20363 \u22914  2025/11/24)")\
\
    if st.button("\uc0\u55357 \u56960  \u38283 \u22987 \u22519 \u34892 \u34389 \u29702 ", type="primary"):\
        if not uploaded_excel or not uploaded_ppt:\
            st.error("\uc0\u35531 \u21516 \u26178 \u19978 \u20659  Excel \u21644  PPT \u27284 \u26696 \u65281 ")\
            return\
\
        status_area = st.empty()\
        progress_bar = st.progress(0)\
        logs = []\
\
        def log(msg):\
            logs.append(f"[\{datetime.now().strftime('%H:%M:%S')\}] \{msg\}")\
            # \uc0\u21482 \u39023 \u31034 \u26368 \u24460  5 \u34892  log\
            status_area.code("\\n".join(logs[-5:]))\
\
        try:\
            log("\uc0\u35712 \u21462  Excel \u36039 \u26009 \u20013 ...")\
            progress_bar.progress(10)\
            excel_data, auto_date = load_excel_data(uploaded_excel, SHEET_NAME)\
\
            # \uc0\u27770 \u23450  cut-off date\
            if cutoff_option == "\uc0\u33258 \u21205 \u20597 \u28204  (\u24478  Excel)":\
                cutoff_str = auto_date\
                log(f"\uc0\u33258 \u21205 \u20597 \u28204 \u26085 \u26399 : \{cutoff_str\}")\
            else:\
                cutoff_str = manual_cutoff\
                log(f"\uc0\u20351 \u29992 \u25163 \u21205 \u26085 \u26399 : \{cutoff_str\}")\
\
            if not cutoff_str:\
                st.error("Excel \uc0\u20013 \u25214 \u19981 \u21040 \u26085 \u26399 \u65292 \u35531 \u20999 \u25563 \u28858 \u25163 \u21205 \u36664 \u20837 \u12290 ")\
                st.stop()\
\
            progress_bar.progress(30)\
            log("\uc0\u35712 \u21462  PPT \u27169 \u26495 ...")\
            prs = Presentation(uploaded_ppt)\
\
            log("\uc0\u26356 \u26032  Slide 1 (Overall table)...")\
            update_overall_slide0(prs, excel_data)\
            progress_bar.progress(50)\
\
            log("\uc0\u26356 \u26032  FAT/SAT Status \u33287  Checklists...")\
            update_fat_sat_slides(prs, excel_data)\
            progress_bar.progress(70)\
\
            log("\uc0\u34389 \u29702  Page 3 & 5 \u35443 \u32048  Mapping...")\
            update_detail_blocks_for_page3_and_page5(prs, uploaded_excel, SHEET_NAME)\
            \
            log("\uc0\u26356 \u26032  Cut-off dates \u33287  \u26684 \u24335 \u32113 \u19968 \u21270 ...")\
            update_cutoff_dates(prs, cutoff_str)\
            normalize_all_dash_cells(prs)\
            normalize_all_fonts(prs)\
            progress_bar.progress(90)\
\
            # \uc0\u23384 \u27284 \u21040 \u35352 \u25014 \u39636 \
            output_buffer = io.BytesIO()\
            prs.save(output_buffer)\
            output_buffer.seek(0)  # \uc0\u25351 \u37341 \u22238 \u21040 \u38283 \u38957 \
            \
            progress_bar.progress(100)\
            log("\uc0\u34389 \u29702 \u23436 \u25104 \u65281 \u28310 \u20633 \u19979 \u36617 \u12290 ")\
            st.success("\uc0\u55356 \u57225  \u27284 \u26696 \u34389 \u29702 \u23436 \u25104 \u65281 ")\
\
            # \uc0\u29986 \u29983 \u19979 \u36617 \u25353 \u37397 \
            today_str = datetime.now().strftime("%Y%m%d")\
            out_name = f"Result_\{today_str\}.pptx"\
            \
            st.download_button(\
                label="\uc0\u55357 \u56549  \u19979 \u36617 \u34389 \u29702 \u24460 \u30340  PPT",\
                data=output_buffer,\
                file_name=out_name,\
                mime="application/vnd.openxmlformats-officedocument.presentationml.presentation"\
            )\
\
        except Exception as e:\
            st.error(f"\uc0\u30332 \u29983 \u37679 \u35492 : \{str(e)\}")\
            # \uc0\u22312 \u38283 \u30332 \u38542 \u27573 \u21487 \u20197 \u25226 \u23436 \u25972  traceback \u21360 \u20986 \u20358 \
            import traceback\
            st.text(traceback.format_exc())\
\
if __name__ == "__main__":\
    main_app()}