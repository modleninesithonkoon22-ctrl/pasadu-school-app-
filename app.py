import html
import io
import json
import mimetypes
import os
import copy
import posixpath
import re
import secrets
import shutil
import sys
import tempfile
import traceback
import urllib.parse
import zipfile
from datetime import date, datetime
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from threading import Lock
from xml.etree import ElementTree as ET

from openpyxl import Workbook, load_workbook


APP_DIR = Path(__file__).resolve().parent
TEMPLATE_DIR = APP_DIR / "templates"
STATIC_DIR = APP_DIR / "static"
NUMBER_DIR = APP_DIR / "number_files"
NUMBER_ACTIVE_DB = APP_DIR / "number_active.json"
SAVED_PROCUREMENT_DIR = APP_DIR / "saved_procurements"
SAVED_PROCUREMENT_DB = SAVED_PROCUREMENT_DIR / "records.json"
if not (STATIC_DIR / "index.html").is_file() and (APP_DIR / "index.html").is_file():
    STATIC_DIR = APP_DIR
if not any(TEMPLATE_DIR.glob("*.docx")) and any(APP_DIR.glob("*.docx")):
    TEMPLATE_DIR = APP_DIR
if not any(NUMBER_DIR.glob("*.xlsx")) and any(APP_DIR.glob("*.xlsx")):
    NUMBER_DIR = APP_DIR
if not SAVED_PROCUREMENT_DB.is_file() and (APP_DIR / "records.json").is_file():
    SAVED_PROCUREMENT_DIR = APP_DIR
    SAVED_PROCUREMENT_DB = APP_DIR / "records.json"
AUDIT_LOG_DB = APP_DIR / "audit_log.json"
ADMIN_USER = "ADMIN"
ADMIN_PASSWORD = os.environ.get("PASADU_ADMIN_PASSWORD", "034753733")
ADMIN_SESSIONS = set()
NUMBER_ACTIVE_LOCK = Lock()
SAVED_PROCUREMENT_LOCK = Lock()
AUDIT_LOG_LOCK = Lock()
NUMBER_VISIBLE_SHEETS = {"ซื้อ", "จ้าง"}
NUMBER_HIDDEN_COLUMNS = {
    "เลขที่ใบสั่งซื้อ",
    "เลขที่ใบสั่งจ้าง",
    "ตรวจรับ",
    "เบิกจ่าย",
    "ลง สขร",
    "ลงทะเทียนคุมวัสดุ",
}


def load_env_file():
    env_path = APP_DIR / ".env"
    if not env_path.exists():
        return
    for line in env_path.read_text(encoding="utf-8").splitlines():
        stripped = line.strip()
        if not stripped or stripped.startswith("#") or "=" not in stripped:
            continue
        key, value = stripped.lstrip("\ufeff").split("=", 1)
        os.environ.setdefault(key.strip(), value.strip().strip('"').strip("'"))


load_env_file()

NS = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
W = "{%s}" % NS["w"]
RED_VALUES = {"EE0000", "FF0000", "C00000", "E60000"}
ALLOW_OVERFLOW_KEYS = {"ร้าน ฮ เจริญดำเนิน"}
ALLOW_OVERFLOW_NAME_KEYS = {
    "นายชัชชัย โพธิ์สุวรรณ",
    "นายฐานทัพ ศิธรกุล",
    "นางธัญญธร  เลิศวณิชย์สกุล",
    "นางสาวอรวรรณ  ตันเจริญ",
    "นางธนภร  ธรรม์รพี",
    "นางสาวศิริลักษณ์ โตสัมฤทธิ์",
}

ET.register_namespace("w", NS["w"])


THAI_MONTHS = [
    "",
    "มกราคม",
    "กุมภาพันธ์",
    "มีนาคม",
    "เมษายน",
    "พฤษภาคม",
    "มิถุนายน",
    "กรกฎาคม",
    "สิงหาคม",
    "กันยายน",
    "ตุลาคม",
    "พฤศจิกายน",
    "ธันวาคม",
]


def is_red_run(run):
    color = run.find("./w:rPr/w:color", NS)
    if color is None:
        return False
    return (color.get(W + "val") or "").upper() in RED_VALUES


def run_text(run):
    return "".join(t.text or "" for t in run.findall(".//w:t", NS))


def run_display_text(run):
    parts = []
    for child in run:
        if child.tag == W + "t":
            parts.append(child.text or "")
        elif child.tag == W + "tab":
            parts.append("\t")
        elif child.tag == W + "br":
            parts.append("\n")
    return "".join(parts)


def run_size_half_points(run):
    sz = run.find("./w:rPr/w:sz", NS)
    if sz is None:
        return None
    val = sz.get(W + "val")
    if not val:
        return None
    try:
        return int(val)
    except ValueError:
        return None


def set_run_text(run, value):
    texts = run.findall(".//w:t", NS)
    if not texts:
        text_node = ET.SubElement(run, W + "t")
        texts = [text_node]
    parts = str(value).split("\n")
    texts[0].text = parts[0]
    if parts[0][:1].isspace() or parts[0][-1:].isspace():
        texts[0].set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    insert_at = list(run).index(texts[0]) + 1
    for part in parts[1:]:
        br = ET.Element(W + "br")
        text_node = ET.Element(W + "t")
        text_node.text = part
        if part[:1].isspace() or part[-1:].isspace():
            text_node.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        run.insert(insert_at, br)
        run.insert(insert_at + 1, text_node)
        insert_at += 2
    for text_node in texts[1:]:
        text_node.text = ""


def red_segments_in_paragraph(paragraph):
    runs = list(paragraph.findall("./w:r", NS))
    segments = []
    active = []
    buffer = ""
    for run in runs:
        text = run_text(run)
        if is_red_run(run):
            active.append(run)
            buffer += text
        else:
            if active and buffer.strip():
                segments.append(
                    {
                        "raw": buffer,
                        "runs": list(active),
                        "size": run_size_half_points(active[0]) if active else None,
                    }
                )
            active = []
            buffer = ""
    if active and buffer.strip():
        segments.append(
            {
                "raw": buffer,
                "runs": list(active),
                "size": run_size_half_points(active[0]) if active else None,
            }
        )
    return segments


def template_files():
    main_template = TEMPLATE_DIR / "ฟอร์มพัสดุ.docx"
    files = sorted(TEMPLATE_DIR.glob("*.docx"), key=lambda p: p.name)
    if main_template.exists():
        return [main_template] + [path for path in files if path != main_template]
    return files


def number_files():
    NUMBER_DIR.mkdir(parents=True, exist_ok=True)
    return sorted(NUMBER_DIR.glob("*.xlsx"), key=lambda p: p.name)


def safe_number_filename(name):
    decoded = urllib.parse.unquote(name or "")
    clean = Path(decoded).name
    if not clean.lower().endswith(".xlsx") or clean.startswith("."):
        return None
    return clean


def safe_number_path(name):
    clean = safe_number_filename(name)
    if not clean:
        return None
    path = NUMBER_DIR / clean
    try:
        resolved = path.resolve()
        if NUMBER_DIR.resolve() not in resolved.parents:
            return None
    except OSError:
            return None
    return path


def available_number_file_names():
    if google_sheets_enabled():
        return [source["name"] for source in google_sheets_sources()]
    return [file_path.name for file_path in number_files()]


def resolve_number_file_name(file_name, names):
    requested = str(file_name or "").strip()
    if not requested:
        return ""
    if requested in names:
        return requested
    if not requested.lower().endswith(".xlsx") and f"{requested}.xlsx" in names:
        return f"{requested}.xlsx"
    requested_stem = Path(requested).stem
    return next((name for name in names if Path(name).stem == requested_stem), "")


def load_active_number_state():
    if not NUMBER_ACTIVE_DB.exists():
        return {}
    try:
        data = json.loads(NUMBER_ACTIVE_DB.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError):
        return {}
    return data if isinstance(data, dict) else {}


def save_active_number_state(file_name="", sheet_name=""):
    state = {
        "file": str(file_name or ""),
        "sheet": str(sheet_name or ""),
        "updatedAt": datetime.now().isoformat(timespec="seconds"),
    }
    with NUMBER_ACTIVE_LOCK:
        temp_path = NUMBER_ACTIVE_DB.with_suffix(".tmp")
        temp_path.write_text(json.dumps(state, ensure_ascii=False, indent=2), encoding="utf-8")
        temp_path.replace(NUMBER_ACTIVE_DB)
    return state


def active_number_state():
    state = load_active_number_state()
    names = available_number_file_names()
    active_file = resolve_number_file_name(state.get("file", ""), names)
    if not active_file:
        active_file = names[0] if names else ""
    return {
        "file": active_file,
        "sheet": state.get("sheet", "") if active_file else "",
        "updatedAt": state.get("updatedAt", ""),
    }


def set_active_number_state(file_name="", sheet_name=""):
    names = available_number_file_names()
    file_name = resolve_number_file_name(file_name, names)
    if not file_name:
        return None
    return save_active_number_state(file_name, sheet_name)


def excel_value(value):
    if value is None:
        return ""
    if isinstance(value, (datetime, date)):
        month = THAI_MONTHS[value.month] if 1 <= value.month <= 12 else ""
        return f"{value.day} {month} {value.year}"
    if isinstance(value, float) and value.is_integer():
        return int(value)
    return value


def visible_number_sheets(sheets):
    visible = [sheet for sheet in sheets if str(sheet).strip() in NUMBER_VISIBLE_SHEETS]
    return visible or list(sheets)


def public_number_headers_and_rows(headers, rows):
    visible_indexes = [
        index for index, header in enumerate(headers)
        if str(header).strip() not in NUMBER_HIDDEN_COLUMNS
    ]
    visible_headers = [headers[index] for index in visible_indexes]
    excelColumns = [index + 1 for index in visible_indexes]
    visible_rows = []
    for row in rows:
        values = row.get("values", []) if isinstance(row, dict) else row
        visible_values = [
            values[index] if index < len(values) else ""
            for index in visible_indexes
        ]
        if isinstance(row, dict):
            visible_rows.append({**row, "values": visible_values})
        else:
            visible_rows.append(visible_values)
    return visible_headers, visible_rows, excelColumns


def read_number_workbook(path, sheet_name=None):
    workbook = load_workbook(path, data_only=True, read_only=True)
    sheets = visible_number_sheets(workbook.sheetnames)
    active_sheet = sheet_name if sheet_name in sheets else sheets[0]
    sheet = workbook[active_sheet]
    rows = []
    for row in sheet.iter_rows(values_only=True):
        values = [excel_value(value) for value in row]
        if any(value not in ("", None) for value in values):
            rows.append(values)
    headers = [str(value) if value not in ("", None) else "" for value in (rows[0] if rows else [])]
    data_rows = rows[1:] if rows else []
    max_cols = max([len(headers)] + [len(row) for row in data_rows] + [1])
    headers += [""] * (max_cols - len(headers))
    normalized = []
    for offset, row in enumerate(data_rows, start=2):
        row_values = list(row) + [""] * (max_cols - len(row))
        normalized.append({"excelRow": offset, "values": row_values[:max_cols]})
    headers, normalized, excel_columns = public_number_headers_and_rows(headers, normalized)
    workbook.close()
    return {
        "file": path.name,
        "sheets": sheets,
        "sheet": active_sheet,
        "headers": headers,
        "excelColumns": excel_columns,
        "rows": normalized[:800],
        "rowCount": len(normalized),
    }


def clear_number_workbook_data(path):
    workbook = load_workbook(path)
    for sheet in workbook.worksheets:
        if sheet.max_row > 1:
            sheet.delete_rows(2, sheet.max_row - 1)
    workbook.save(path)
    workbook.close()


def google_sheets_sources():
    raw_map = os.environ.get("GOOGLE_SHEETS_MAP", "").strip()
    if raw_map:
        try:
            parsed = json.loads(raw_map)
            if isinstance(parsed, dict):
                return [
                    {"name": str(name), "id": str(sheet_id)}
                    for name, sheet_id in parsed.items()
                    if name and sheet_id
                ]
            if isinstance(parsed, list):
                sources = []
                for item in parsed:
                    if isinstance(item, dict) and item.get("name") and item.get("id"):
                        sources.append({"name": str(item["name"]), "id": str(item["id"])})
                return sources
        except json.JSONDecodeError:
            return []
    sheet_id = os.environ.get("GOOGLE_SHEET_ID", "").strip()
    if sheet_id:
        return [{"name": os.environ.get("GOOGLE_SHEET_NAME", "Google Sheets"), "id": sheet_id}]
    return []


def google_sheets_enabled():
    if not google_sheets_sources():
        return False
    try:
        import gspread  # noqa: F401
    except ImportError:
        return False
    return True


def google_sheets_client():
    try:
        import gspread
    except ImportError as exc:
        raise RuntimeError("ยังไม่ได้ติดตั้ง gspread สำหรับ Google Sheets") from exc

    raw_json = os.environ.get("GOOGLE_SERVICE_ACCOUNT_JSON", "").strip()
    if raw_json:
        return gspread.service_account_from_dict(json.loads(raw_json))

    credential_file = os.environ.get("GOOGLE_SERVICE_ACCOUNT_FILE", "google-service-account.json")
    credential_path = Path(credential_file)
    if not credential_path.is_absolute():
        credential_path = APP_DIR / credential_path
    if not credential_path.exists():
        raise RuntimeError("ไม่พบไฟล์ service account สำหรับ Google Sheets")
    return gspread.service_account(filename=str(credential_path))


def google_open_spreadsheet(file_name=""):
    sources = google_sheets_sources()
    if not sources:
        return None, None
    selected = next((source for source in sources if source["name"] == file_name), sources[0])
    spreadsheet = google_sheets_client().open_by_key(selected["id"])
    return selected["name"], spreadsheet


def google_source_map():
    return {source["name"]: source["id"] for source in google_sheets_sources()}


def save_google_source_map(source_map):
    ordered = {name: source_map[name] for name in sorted(source_map)}
    os.environ["GOOGLE_SHEETS_MAP"] = json.dumps(ordered, ensure_ascii=False)
    env_lines = [
        "GOOGLE_SHEETS_MAP=" + json.dumps(ordered, ensure_ascii=False),
        "GOOGLE_SERVICE_ACCOUNT_FILE=" + os.environ.get("GOOGLE_SERVICE_ACCOUNT_FILE", "google-service-account.json"),
    ]
    env_path = APP_DIR / ".env"
    env_path.write_text("\n".join(env_lines) + "\n", encoding="utf-8")


def google_number_files():
    files = []
    client = google_sheets_client()
    for source in google_sheets_sources():
        spreadsheet = client.open_by_key(source["id"])
        files.append({"name": source["name"], "sheets": visible_number_sheets([sheet.title for sheet in spreadsheet.worksheets()]), "source": "google"})
    return files


def google_read_number_workbook(file_name="", sheet_name=None):
    name, spreadsheet = google_open_spreadsheet(file_name)
    worksheets = spreadsheet.worksheets()
    sheet_titles = visible_number_sheets([sheet.title for sheet in worksheets])
    worksheet = spreadsheet.worksheet(sheet_name) if sheet_name in sheet_titles else spreadsheet.worksheet(sheet_titles[0])
    rows = worksheet.get_all_values()
    headers = rows[0] if rows else []
    data_rows = rows[1:] if rows else []
    max_cols = max([len(headers)] + [len(row) for row in data_rows] + [1])
    headers += [""] * (max_cols - len(headers))
    normalized = []
    for offset, row in enumerate(data_rows, start=2):
        if not any(str(value).strip() for value in row):
            continue
        row_values = list(row) + [""] * (max_cols - len(row))
        normalized.append({"excelRow": offset, "values": row_values[:max_cols]})
    headers, normalized, excel_columns = public_number_headers_and_rows(headers, normalized)
    return {
        "file": name,
        "sheets": sheet_titles,
        "sheet": worksheet.title,
        "headers": headers,
        "excelColumns": excel_columns,
        "rows": normalized[:800],
        "rowCount": len(normalized),
        "source": "google",
    }


def google_append_number_row(file_name, sheet_name, values):
    _, spreadsheet = google_open_spreadsheet(file_name)
    worksheet = spreadsheet.worksheet(sheet_name)
    headers = worksheet.row_values(1)
    max_col = max(len(headers), len(values), 1)
    normalized = [values[index] if index < len(values) else "" for index in range(max_col)]
    worksheet.append_row(normalized, value_input_option="USER_ENTERED")


def google_delete_number_row(file_name, sheet_name, row_index):
    _, spreadsheet = google_open_spreadsheet(file_name)
    worksheet = spreadsheet.worksheet(sheet_name)
    worksheet.delete_rows(row_index)


def google_update_number_cell(file_name, sheet_name, row_index, col_index, value):
    _, spreadsheet = google_open_spreadsheet(file_name)
    worksheet = spreadsheet.worksheet(sheet_name)
    worksheet.update_cell(row_index, col_index, value or "")


def google_clear_workbook_data(spreadsheet):
    for worksheet in spreadsheet.worksheets():
        row_count = max(worksheet.row_count, 2)
        col_count = max(worksheet.col_count, 1)
        last_col = ""
        col = col_count
        while col:
            col, rem = divmod(col - 1, 26)
            last_col = chr(65 + rem) + last_col
        worksheet.batch_clear([f"A2:{last_col}{row_count}"])


def google_create_budget_workbook(source_name, new_name, clear_data=True):
    sources = google_source_map()
    if not sources:
        raise RuntimeError("ยังไม่ได้ตั้งค่า Google Sheets")
    if new_name in sources:
        raise RuntimeError("มีปีงบนี้อยู่แล้ว")
    selected_name = source_name if source_name in sources else next(iter(sources))
    client = google_sheets_client()
    copied = client.copy(sources[selected_name], title=new_name, copy_permissions=True)
    spreadsheet = client.open_by_key(copied["id"])
    if clear_data:
        google_clear_workbook_data(spreadsheet)
    sources[new_name] = copied["id"]
    save_google_source_map(sources)
    return {"name": new_name, "id": copied["id"]}


def google_export_number_workbook(file_name=""):
    name, spreadsheet = google_open_spreadsheet(file_name)
    workbook = Workbook()
    default_sheet = workbook.active
    workbook.remove(default_sheet)
    for source_sheet in spreadsheet.worksheets():
        target_sheet = workbook.create_sheet(title=source_sheet.title[:31])
        values = source_sheet.get_all_values()
        if values:
            for row in values:
                target_sheet.append(row)
        else:
            target_sheet.append([])
    output = io.BytesIO()
    workbook.save(output)
    workbook.close()
    output.seek(0)
    filename = name if name.lower().endswith(".xlsx") else f"{name}.xlsx"
    return filename, output.getvalue()


def extract_fields(template_path):
    fields = {}
    with zipfile.ZipFile(template_path) as docx:
        xml_names = [
            name
            for name in docx.namelist()
            if name.startswith("word/")
            and name.endswith(".xml")
            and (
                name == "word/document.xml"
                or "/header" in name
                or "/footer" in name
            )
        ]
        for xml_name in xml_names:
            root = ET.fromstring(docx.read(xml_name))
            for paragraph in root.findall(".//w:p", NS):
                for segment in red_segments_in_paragraph(paragraph):
                    raw = segment["raw"]
                    key = raw.strip()
                    if not key:
                        continue
                    fields.setdefault(
                        key,
                        {
                            "key": key,
                            "default": key,
                            "count": 0,
                            "maxLength": len(key),
                        },
                    )
                    fields[key]["count"] += 1
    return list(fields.values())


def style_attr(styles):
    if not styles:
        return ""
    return ' style="{}"'.format(html.escape("; ".join(styles), quote=True))


def local_name(tag):
    return tag.rsplit("}", 1)[-1] if "}" in tag else tag


def paragraph_styles(paragraph):
    ppr = paragraph.find("./w:pPr", NS)
    if ppr is None:
        return []
    styles = []
    jc = ppr.find("./w:jc", NS)
    if jc is not None:
        val = jc.get(W + "val")
        align_map = {
            "center": "center",
            "right": "right",
            "both": "justify",
            "distribute": "justify",
        }
        if val in align_map:
            styles.append("text-align: {}".format(align_map[val]))
    ind = ppr.find("./w:ind", NS)
    if ind is not None:
        left = ind.get(W + "left") or ind.get(W + "start")
        first = ind.get(W + "firstLine")
        hanging = ind.get(W + "hanging")
        if left and left.isdigit():
            styles.append("margin-left: {:.1f}px".format(int(left) / 15))
        if first and first.isdigit():
            styles.append("text-indent: {:.1f}px".format(int(first) / 15))
        if hanging and hanging.isdigit():
            styles.append("text-indent: -{:.1f}px".format(int(hanging) / 15))
    return styles


def run_styles(run):
    rpr = run.find("./w:rPr", NS)
    if rpr is None:
        return []
    styles = []
    if rpr.find("./w:b", NS) is not None or rpr.find("./w:bCs", NS) is not None:
        styles.append("font-weight: 700")
    if rpr.find("./w:i", NS) is not None or rpr.find("./w:iCs", NS) is not None:
        styles.append("font-style: italic")
    if rpr.find("./w:u", NS) is not None:
        styles.append("text-decoration: underline")
    sz = rpr.find("./w:sz", NS) or rpr.find("./w:szCs", NS)
    if sz is not None:
        val = sz.get(W + "val")
        if val and val.isdigit():
            styles.append("font-size: {:.1f}pt".format(int(val) / 2))
    return styles


def textbox_position_styles(shape):
    raw_style = shape.get("style") or ""
    pairs = {}
    for part in raw_style.split(";"):
        if ":" not in part:
            continue
        key, value = part.split(":", 1)
        pairs[key.strip()] = value.strip()
    styles = [
        "position: absolute",
        "z-index: 2",
        "display: block",
        "line-height: 1.12",
        "white-space: normal",
    ]
    if pairs.get("margin-left"):
        styles.append("left: {}".format(pairs["margin-left"]))
    if pairs.get("margin-top"):
        styles.append("top: {}".format(pairs["margin-top"]))
    if pairs.get("width"):
        styles.append("width: {}".format(pairs["width"]))
    if pairs.get("height"):
        styles.append("min-height: {}".format(pairs["height"]))
    return styles


def textbox_preview_html(run):
    blocks = []
    for shape in run.iter():
        if local_name(shape.tag) != "shape":
            continue
        textboxes = [node for node in shape.iter() if local_name(node.tag) == "txbxContent"]
        for textbox in textboxes:
            nested = []
            for child in list(textbox):
                if child.tag == W + "p":
                    nested.append(paragraph_preview_html(child, include_textboxes=False))
                elif child.tag == W + "tbl":
                    nested.append(table_preview_html(child))
            if nested:
                blocks.append(
                    '<span class="word-textbox"{}>{}</span>'.format(
                        style_attr(textbox_position_styles(shape)),
                        "".join(nested),
                    )
                )
    return "".join(blocks)


def run_preview_html(run):
    textbox_html = textbox_preview_html(run)
    text = run_display_text(run)
    text = html.escape(text).replace("\t", '<span class="word-tab"></span>')
    text = text.replace("\n", "<br>")
    if not text:
        return textbox_html
    return "{}<span{}>{}</span>".format(textbox_html, style_attr(run_styles(run)), text)


def paragraph_preview_html(paragraph, include_textboxes=True):
    parts = []
    active = []
    buffer = ""

    def flush_red():
        nonlocal active, buffer
        if active:
            raw = buffer
            key = raw.strip()
            if key:
                parts.append(
                    '<span class="red-fill" data-red-key="{}">{}</span>'.format(
                        html.escape(key, quote=True),
                        html.escape(raw),
                    )
                )
            else:
                parts.append(html.escape(raw))
        active = []
        buffer = ""

    for child in paragraph:
        if child.tag != W + "r":
            continue
        text = run_display_text(child)
        if is_red_run(child):
            active.append(child)
            buffer += text
        else:
            flush_red()
            parts.append(run_preview_html(child))
    flush_red()
    return '<p class="word-p"{}>{}</p>'.format(
        style_attr(paragraph_styles(paragraph)),
        "".join(parts) or "&nbsp;",
    )


def cell_preview_html(cell):
    paragraphs = cell.findall("./w:p", NS)
    if not paragraphs:
        return "&nbsp;"
    return "".join(paragraph_preview_html(p) for p in paragraphs)


def grid_span(cell):
    span = cell.find("./w:tcPr/w:gridSpan", NS)
    if span is None:
        return 1
    val = span.get(W + "val")
    return int(val) if val and val.isdigit() else 1


def cell_styles(cell):
    styles = []
    width = cell.find("./w:tcPr/w:tcW", NS)
    if width is not None:
        val = width.get(W + "w")
        if val and val.isdigit():
            styles.append("width: {:.1f}px".format(int(val) / 15))
    valign = cell.find("./w:tcPr/w:vAlign", NS)
    if valign is not None:
        val = valign.get(W + "val")
        if val == "center":
            styles.append("vertical-align: middle")
        elif val == "bottom":
            styles.append("vertical-align: bottom")
    return styles


def table_colgroup_html(table):
    cols = table.findall("./w:tblGrid/w:gridCol", NS)
    widths = []
    for col in cols:
        val = col.get(W + "w")
        if val and val.isdigit():
            widths.append(int(val))
    if not widths:
        return ""
    total = sum(widths)
    if total <= 0:
        return ""
    col_html = []
    for width in widths:
        col_html.append('<col style="width: {:.4f}%">'.format(width * 100 / total))
    return "<colgroup>{}</colgroup>".format("".join(col_html))


def table_preview_html(table):
    rows = []
    for tr in table.findall("./w:tr", NS):
        cells = []
        for tc in tr.findall("./w:tc", NS):
            span = grid_span(tc)
            attrs = []
            if span > 1:
                attrs.append('colspan="{}"'.format(span))
            styles = cell_styles(tc)
            if styles:
                attrs.append(style_attr(styles).strip())
            cells.append("<td {}>{}</td>".format(" ".join(attrs), cell_preview_html(tc)))
        rows.append("<tr>{}</tr>".format("".join(cells)))
    return '<table class="word-table">{}<tbody>{}</tbody></table>'.format(
        table_colgroup_html(table),
        "".join(rows),
    )


def replacement_items(replacements):
    raw_items = replacements.get("__items")
    if not raw_items:
        return []
    try:
        items = json.loads(raw_items)
    except (TypeError, json.JSONDecodeError):
        return []
    if not isinstance(items, list):
        return []
    clean = []
    for item in items:
        if isinstance(item, dict):
            clean.append(
                {
                    "name": str(item.get("name") or ""),
                    "detail": str(item.get("detail") or ""),
                    "qty": str(item.get("qty") or ""),
                    "unit": str(item.get("unit") or ""),
                    "price": str(item.get("price") or ""),
                    "amount": str(item.get("amount") or ""),
                    "note": str(item.get("note") or ""),
                }
            )
    return clean


def money_number(value):
    text = str(value or "").replace(",", "").strip()
    try:
        return float(text)
    except ValueError:
        return 0.0


def money_parts(value):
    fixed = f"{money_number(value):,.2f}"
    baht, satang = fixed.split(".", 1)
    return baht, satang


def item_amount_parts(item):
    amount = item.get("amount", "")
    if str(amount).strip():
        return money_parts(amount)
    qty = money_number(item.get("qty", ""))
    price = money_number(item.get("price", ""))
    return money_parts(qty * price)


def item_value_for_key(key, item, index):
    trimmed = key.strip()
    if trimmed == "1":
        return str(index + 1)
    if "GASOHOL" in key or "ผลิตภัณฑ์" in key:
        return item.get("name", "")
    if "6.670" in key:
        qty = item.get("qty", "").strip()
        unit = item.get("unit", "").strip()
        return "{} {}".format(qty, unit).strip()
    if trimmed == "ลิตร":
        return item.get("unit", "")
    if trimmed == "44":
        return money_parts(item.get("price", ""))[0]
    if trimmed == "95":
        return money_parts(item.get("price", ""))[1]
    if trimmed == "300":
        return item_amount_parts(item)[0]
    if trimmed == "00":
        return item_amount_parts(item)[1]
    return None


def set_segment_text(segment, value):
    runs = segment["runs"]
    raw = segment["raw"]
    leading = raw[: len(raw) - len(raw.lstrip())]
    trailing = raw[len(raw.rstrip()) :]
    set_run_text(runs[0], f"{leading}{value}{trailing}")
    for run in runs[1:]:
        set_run_text(run, "")


def apply_item_to_row(row, item, index):
    for paragraph in row.findall(".//w:p", NS):
        for segment in red_segments_in_paragraph(paragraph):
            value = item_value_for_key(segment["raw"], item, index)
            if value is not None:
                set_segment_text(segment, value)


def expand_item_rows(root, replacements):
    items = replacement_items(replacements)
    if not items:
        return False
    changed = False
    for table in root.findall(".//w:tbl", NS):
        rows = list(table.findall("./w:tr", NS))
        for row in rows:
            has_item_name = False
            for paragraph in row.findall(".//w:p", NS):
                for segment in red_segments_in_paragraph(paragraph):
                    raw = segment["raw"]
                    if "GASOHOL" in raw or "ผลิตภัณฑ์" in raw:
                        has_item_name = True
                        break
                if has_item_name:
                    break
            if not has_item_name:
                continue

            template_row = copy.deepcopy(row)
            apply_item_to_row(row, items[0], 0)
            insert_at = list(table).index(row) + 1
            for index, item in enumerate(items[1:], start=1):
                clone = copy.deepcopy(template_row)
                apply_item_to_row(clone, item, index)
                table.insert(insert_at, clone)
                insert_at += 1
            changed = changed or len(items) > 1
    return changed


def set_cell_text(cell, value):
    paragraphs = cell.findall("./w:p", NS)
    if paragraphs:
        paragraph = paragraphs[0]
    else:
        paragraph = ET.SubElement(cell, W + "p")
    runs = paragraph.findall("./w:r", NS)
    if runs:
        set_run_text(runs[0], value)
        for run in runs[1:]:
            set_run_text(run, "")
    else:
        run = ET.SubElement(paragraph, W + "r")
        text = ET.SubElement(run, W + "t")
        text.text = value
    for paragraph in paragraphs[1:]:
        for run in paragraph.findall("./w:r", NS):
            set_run_text(run, "")


def fill_approval_attachment_table(root, replacements):
    items = replacement_items(replacements)
    if not items:
        return False
    changed = False
    for table in root.findall(".//w:tbl", NS):
        rows = table.findall("./w:tr", NS)
        if len(rows) < 31:
            continue
        first_data_cells = rows[1].findall("./w:tc", NS)
        last_data_cells = rows[30].findall("./w:tc", NS)
        if len(first_data_cells) != 7 or len(last_data_cells) != 7:
            continue
        first_no = "".join(t.text or "" for t in first_data_cells[0].findall(".//w:t", NS)).strip()
        last_no = "".join(t.text or "" for t in last_data_cells[0].findall(".//w:t", NS)).strip()
        if first_no != "1" or last_no != "30":
            continue
        for index, item in enumerate(items[:30], start=1):
            cells = rows[index].findall("./w:tc", NS)
            qty_unit = " ".join(part for part in [item.get("qty", ""), item.get("unit", "")] if part)
            values = [
                str(index),
                item.get("name", ""),
                item.get("detail", ""),
                qty_unit,
                item.get("price", ""),
                item.get("amount", ""),
                item.get("note", ""),
            ]
            for cell, value in zip(cells, values):
                set_cell_text(cell, value)
        changed = True
        break
    return changed


def form_preview_html(template_path):
    blocks = []
    seen_sections = set()
    with zipfile.ZipFile(template_path) as docx:
        root = ET.fromstring(docx.read("word/document.xml"))
    body = root.find("./w:body", NS)
    if body is None:
        return ""
    for child in body:
        if child.tag == W + "p":
            plain_text = "".join(run_display_text(run) for run in child.findall("./w:r", NS))
            section = section_label_for_text(plain_text)
            if section and section not in seen_sections:
                blocks.append(section_divider_html(section))
                seen_sections.add(section)
            blocks.append(paragraph_preview_html(child))
        elif child.tag == W + "tbl":
            blocks.append(table_preview_html(child))
    return "\n".join(blocks)


def patch_xml(xml_bytes, replacements):
    root = ET.fromstring(xml_bytes)
    changed = expand_item_rows(root, replacements)
    if fill_approval_attachment_table(root, replacements):
        changed = True

    def apply_segment(segment, value, allow_overflow=False):
        runs = segment["runs"]
        raw = segment["raw"]
        key = raw.strip()
        value = str(value if value is not None else "").strip()
        if value == key:
            return False
        if key in ALLOW_OVERFLOW_KEYS:
            allow_overflow = True
        if key in ALLOW_OVERFLOW_NAME_KEYS and "(" in plain_text and ")" in plain_text:
            allow_overflow = True
        leading = raw[: len(raw) - len(raw.lstrip())]
        trailing = raw[len(raw.rstrip()) :]
        visible_raw = raw.strip()
        visible_value = value.strip()
        money_like = bool(re.fullmatch(r"[\d.,]+", visible_raw)) or "บาท" in visible_raw
        if (
            not allow_overflow
            and not money_like
            and "\n" not in visible_value
            and visible_raw
            and len(visible_value) > len(visible_raw)
        ):
            value = visible_value[: len(visible_raw)]
        patched = f"{leading}{value}{trailing}"
        set_run_text(runs[0], patched)
        for run in runs[1:]:
            set_run_text(run, "")
        return True

    def set_paragraph_text(paragraph, value):
        runs = paragraph.findall("./w:r", NS)
        if not runs:
            return False
        set_run_text(runs[0], value)
        for run in runs[1:]:
            set_run_text(run, "")
        return True

    approval_shared_name_occurrence = 0
    approval_shared_name = "นายฐานทัพ ศิธรกุล"
    approval_split_names = [
        replacements.get(approval_shared_name),
        replacements.get("__approval_project_owner"),
        replacements.get("__approval_requester"),
    ]
    use_approval_split_names = any(value is not None for value in approval_split_names[1:])

    for paragraph in root.findall(".//w:p", NS):
        plain_text = "".join(run_text(run) for run in paragraph.findall("./w:r", NS))
        segments = red_segments_in_paragraph(paragraph)
        handled_segments = set()

        compact_text = "".join(plain_text.split())
        procurement_mode = replacements.get("__procurement_mode")
        if procurement_mode in {"purchase", "hire"} and compact_text in {
            "เรื่องรายงานขอซื้อพัสดุ",
            "เรื่องรายงานขอจ้าง",
        }:
            subject = (
                "เรื่อง  รายงานขอจ้าง"
                if procurement_mode == "hire"
                else "เรื่อง  รายงานขอซื้อพัสดุ"
            )
            if plain_text != subject and set_paragraph_text(paragraph, subject):
                changed = True
            continue

        if (
            "__receipt_from" in replacements
            and compact_text.startswith("ได้รับเงินจาก")
            and compact_text.endswith("ดังรายการต่อไปนี้")
        ):
            receipt_from = str(replacements.get("__receipt_from") or "").strip()
            if receipt_from:
                if set_paragraph_text(paragraph, f"ได้รับเงินจาก{receipt_from} ดังรายการต่อไปนี้"):
                    changed = True
                continue

        if (
            "__delivery_no" in replacements
            and "__book_no" in replacements
            and "เลขที่" in plain_text
            and "เล่มที่" in plain_text
        ):
            number_segments = [s for s in segments if s["raw"].strip() == "1"]
            if len(number_segments) >= 2:
                if apply_segment(number_segments[0], replacements.get("__delivery_no"), True):
                    handled_segments.add(id(number_segments[0]))
                    changed = True
                if apply_segment(number_segments[1], replacements.get("__book_no"), True):
                    handled_segments.add(id(number_segments[1]))
                    changed = True

        if "__item_count" in replacements and "จำนวน" in plain_text and "รายการ" in plain_text:
            count_segment = next((s for s in segments if s["raw"].strip() == "1"), None)
            if count_segment is not None:
                if apply_segment(count_segment, replacements.get("__item_count"), True):
                    handled_segments.add(id(count_segment))
                    changed = True

        if "__withholding_tax" in replacements and "หักภาษี" in plain_text:
            tax_segment_index = -1
            for segment in segments:
                if segment["raw"].strip() == "-":
                    if apply_segment(segment, replacements.get("__withholding_tax"), True):
                        handled_segments.add(id(segment))
                        changed = True
                    tax_segment_index = segments.index(segment)
                    break
            if "__withholding_actual_baht" in replacements:
                for segment in segments[tax_segment_index + 1 :]:
                    if segment["raw"].strip() == "300":
                        if apply_segment(segment, replacements.get("__withholding_actual_baht"), True):
                            handled_segments.add(id(segment))
                            changed = True
                        break
            if "__withholding_actual_text" in replacements:
                for segment in segments[tax_segment_index + 1 :]:
                    if "สามร้อยบาทถ้วน" in segment["raw"]:
                        if apply_segment(segment, replacements.get("__withholding_actual_text"), True):
                            handled_segments.add(id(segment))
                            changed = True
                        break

        for segment in segments:
            if id(segment) in handled_segments:
                continue
            raw = segment["raw"]
            key = raw.strip()
            if key == approval_shared_name and use_approval_split_names:
                value_index = min(approval_shared_name_occurrence, len(approval_split_names) - 1)
                approval_shared_name_occurrence += 1
                value = approval_split_names[value_index] or replacements.get(approval_shared_name) or ""
                if apply_segment(segment, value, False):
                    changed = True
                continue
            if key not in replacements:
                continue
            if apply_segment(segment, replacements.get(key), False):
                changed = True
    if not changed:
        return xml_bytes
    return ET.tostring(root, encoding="utf-8", xml_declaration=True)


def make_docx(template_path, replacements):
    out = io.BytesIO()
    with zipfile.ZipFile(template_path, "r") as source, zipfile.ZipFile(
        out, "w", zipfile.ZIP_DEFLATED
    ) as target:
        for item in source.infolist():
            data = source.read(item.filename)
            if (
                item.filename.startswith("word/")
                and item.filename.endswith(".xml")
                and (
                    item.filename == "word/document.xml"
                    or "/header" in item.filename
                    or "/footer" in item.filename
                )
            ):
                data = patch_xml(data, replacements)
            target.writestr(item, data)
    out.seek(0)
    return out.read()


def safe_template_name(name):
    decoded = urllib.parse.unquote(name or "")
    for path in template_files():
        if path.name == decoded:
            return path
    return None


def clean_saved_text(value, limit=300):
    text = str(value or "").strip()
    text = re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", "", text)
    return text[:limit]


def fiscal_year_from_values(doc_date="", doc_no=""):
    slash_year_match = re.search(r"/\s*((?:25|26)\d{2}|\d{2})\b", str(doc_no or ""))
    if slash_year_match:
        year_text = slash_year_match.group(1)
        return str(2500 + int(year_text)) if len(year_text) == 2 else year_text
    source = f"{doc_date or ''} {doc_no or ''}"
    year_match = re.search(r"(25\d{2}|26\d{2})", source)
    if not year_match:
        return str(datetime.now().year + 543)
    year = int(year_match.group(1))
    month_index = 0
    for index, month in enumerate(THAI_MONTHS):
        if month and month in source:
            month_index = index
            break
    if month_index >= 10:
        year += 1
    return str(year)


def saved_procurement_records():
    if not SAVED_PROCUREMENT_DB.exists():
        return []
    try:
        data = json.loads(SAVED_PROCUREMENT_DB.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError):
        return []
    return data if isinstance(data, list) else []


def write_saved_procurement_records(records):
    SAVED_PROCUREMENT_DIR.mkdir(parents=True, exist_ok=True)
    temp_path = SAVED_PROCUREMENT_DB.with_suffix(".tmp")
    temp_path.write_text(json.dumps(records, ensure_ascii=False, indent=2), encoding="utf-8")
    temp_path.replace(SAVED_PROCUREMENT_DB)


def saved_procurement_summary(record):
    return {
        "id": record.get("id", ""),
        "fiscalYear": record.get("fiscalYear", ""),
        "title": record.get("title", ""),
        "docNo": record.get("docNo", ""),
        "docDate": record.get("docDate", ""),
        "vendor": record.get("vendor", ""),
        "filename": record.get("filename", ""),
        "template": record.get("template", ""),
        "createdAt": record.get("createdAt", ""),
    }


def find_saved_procurement(record_id):
    for record in saved_procurement_records():
        if record.get("id") == record_id:
            return record
    return None


def request_user_label(handler):
    if is_admin_request(handler):
        return ADMIN_USER
    user = str(handler.headers.get("X-Pasadu-User", "") or "").strip()
    return clean_saved_text(user or "ผู้กรอกข้อมูล", 80)


def audit_records():
    if not AUDIT_LOG_DB.exists():
        return []
    try:
        data = json.loads(AUDIT_LOG_DB.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError):
        return []
    return data if isinstance(data, list) else []


def write_audit_records(records):
    temp_path = AUDIT_LOG_DB.with_suffix(".tmp")
    temp_path.write_text(json.dumps(records[:500], ensure_ascii=False, indent=2), encoding="utf-8")
    temp_path.replace(AUDIT_LOG_DB)


def append_audit(action, detail=None, user="ระบบ"):
    record = {
        "id": "{}-{}".format(datetime.now().strftime("%Y%m%d%H%M%S"), secrets.token_hex(3)),
        "time": datetime.now().isoformat(timespec="seconds"),
        "user": clean_saved_text(user, 80),
        "action": clean_saved_text(action, 120),
        "detail": detail if isinstance(detail, dict) else {},
    }
    with AUDIT_LOG_LOCK:
        records = audit_records()
        records.insert(0, record)
        write_audit_records(records)
    return record


def number_log_source_name():
    return "google" if google_sheets_enabled() else "excel"


def google_connection_status():
    sources = google_sheets_sources()
    status = {
        "enabled": google_sheets_enabled(),
        "configured": bool(sources),
        "source": number_log_source_name(),
        "sources": [{"name": source.get("name", ""), "id": source.get("id", "")} for source in sources],
    }
    if not sources:
        status["message"] = "ยังไม่ได้ตั้งค่า Google Sheets"
        return status
    if not google_sheets_enabled():
        status["message"] = "ยังไม่ได้ติดตั้ง/เปิดใช้ตัวเชื่อม Google Sheets ในเครื่องนี้"
        return status
    try:
        files = google_number_files()
        status["ok"] = True
        status["files"] = files
        status["message"] = "เชื่อมต่อ Google Sheets ได้"
    except Exception as exc:
        status["ok"] = False
        status["message"] = str(exc) or "เชื่อมต่อ Google Sheets ไม่สำเร็จ"
    return status


def update_google_config(sheet_id, sheet_name):
    sheet_id = clean_saved_text(sheet_id, 180)
    sheet_name = clean_saved_text(sheet_name, 80) or "เลข69"
    if not re.fullmatch(r"[-\w]{20,}", sheet_id):
        raise ValueError("ลิงก์หรือรหัส Google Sheet ไม่ถูกต้อง")
    os.environ["GOOGLE_SHEET_ID"] = sheet_id
    os.environ["GOOGLE_SHEET_NAME"] = sheet_name
    os.environ.pop("GOOGLE_SHEETS_MAP", None)
    credential_file = os.environ.get("GOOGLE_SERVICE_ACCOUNT_FILE", "google-service-account.json")
    lines = [
        "GOOGLE_SHEET_ID=" + sheet_id,
        "GOOGLE_SHEET_NAME=" + sheet_name,
        "GOOGLE_SERVICE_ACCOUNT_FILE=" + credential_file,
    ]
    (APP_DIR / ".env").write_text("\n".join(lines) + "\n", encoding="utf-8")
    return {"sheetId": sheet_id, "sheetName": sheet_name}


def normalize_number_key(value):
    return re.sub(r"\s+", "", str(value or "").strip())


def number_key_header_index(headers):
    for index, header in enumerate(headers):
        compact = normalize_number_key(header)
        if compact in {"เลขที่บันทึกข้อความ", "เลขที่"} or "เลขที่บันทึก" in compact:
            return index
    return 0 if headers else -1


def read_number_log_data(file_name="", sheet_name=""):
    if google_sheets_enabled():
        return google_read_number_workbook(file_name, sheet_name)
    number_path = safe_number_path(file_name) if file_name else None
    if number_path is None or not number_path.exists():
        files = number_files()
        number_path = files[0] if files else None
    if number_path is None:
        return {"file": "", "sheets": [], "sheet": "", "headers": [], "excelColumns": [], "rows": [], "rowCount": 0}
    return read_number_workbook(number_path, sheet_name)


def duplicate_number_report(file_name="", sheet_name=""):
    data = read_number_log_data(file_name, sheet_name)
    headers = data.get("headers") or []
    rows = data.get("rows") or []
    key_index = number_key_header_index(headers)
    seen = {}
    duplicates = []
    if key_index < 0:
        return {**data, "keyHeader": "", "duplicates": []}
    for row in rows:
        values = row.get("values", []) if isinstance(row, dict) else row
        key = normalize_number_key(values[key_index] if key_index < len(values) else "")
        if not key:
            continue
        item = {
            "value": values[key_index] if key_index < len(values) else "",
            "excelRow": row.get("excelRow", "") if isinstance(row, dict) else "",
        }
        if key in seen:
            if not seen[key].get("reported"):
                duplicates.append(seen[key]["item"])
                seen[key]["reported"] = True
            duplicates.append(item)
        else:
            seen[key] = {"item": item, "reported": False}
    return {
        "file": data.get("file", ""),
        "sheet": data.get("sheet", ""),
        "keyHeader": headers[key_index] if key_index < len(headers) else "",
        "duplicates": duplicates,
        "count": len(duplicates),
    }


def ensure_number_not_duplicate(file_name, sheet_name, values, excel_row=None, excel_col=None):
    data = read_number_log_data(file_name, sheet_name)
    headers = data.get("headers") or []
    rows = data.get("rows") or []
    excel_columns = data.get("excelColumns") or [index + 1 for index in range(len(headers))]
    key_index = number_key_header_index(headers)
    if key_index < 0:
        return
    if excel_col is not None and int(excel_col or 0) != int(excel_columns[key_index] if key_index < len(excel_columns) else key_index + 1):
        return
    new_value = values[0] if excel_col is not None else (values[key_index] if key_index < len(values) else "")
    new_key = normalize_number_key(new_value)
    if not new_key:
        return
    for row in rows:
        row_number = row.get("excelRow", "") if isinstance(row, dict) else ""
        if excel_row is not None and str(row_number) == str(excel_row):
            continue
        row_values = row.get("values", []) if isinstance(row, dict) else row
        existing_key = normalize_number_key(row_values[key_index] if key_index < len(row_values) else "")
        if existing_key == new_key:
            raise ValueError("เลขที่นี้มีอยู่แล้วในชีตนี้")


def json_response(handler, payload, status=200):
    data = json.dumps(payload, ensure_ascii=False).encode("utf-8")
    handler.send_response(status)
    handler.send_header("Content-Type", "application/json; charset=utf-8")
    handler.send_header("Cache-Control", "no-store, max-age=0")
    handler.send_header("Content-Length", str(len(data)))
    handler.end_headers()
    handler.wfile.write(data)


def read_json_body(handler):
    length = int(handler.headers.get("Content-Length", "0") or "0")
    if length <= 0:
        return {}
    return json.loads(handler.rfile.read(length).decode("utf-8"))


def is_admin_request(handler):
    token = handler.headers.get("X-Pasadu-Admin-Token", "")
    return bool(token and token in ADMIN_SESSIONS)


def require_admin(handler):
    if is_admin_request(handler):
        return True
    json_response(handler, {"error": "ต้องเป็นแอดมินพัสดุเท่านั้น"}, 403)
    return False


def section_divider_html(label):
    escaped = html.escape(label)
    return (
        '<div class="section-divider" style="display:flex;align-items:center;gap:12px;'
        'margin:28px 0 18px;color:#000;font-family:Sarabun, Tahoma, sans-serif;'
        'font-size:15px;font-weight:900;">'
        '<span style="height:5px;background:#000;flex:1;display:block;"></span>'
        '<strong style="border:3px solid #000;background:#fff;padding:4px 16px;'
        'white-space:nowrap;">{}</strong>'
        '<span style="height:5px;background:#000;flex:1;display:block;"></span>'
        "</div>"
    ).format(escaped)


def page_divider_html():
    return '<div class="page-divider"><span>หน้าถัดไป</span></div>'


def section_label_for_text(text):
    compact = "".join(text.split())
    if "บันทึกข้อความ" in compact:
        return "1. บันทึกข้อความ"
    if "ใบตรวจรับพัสดุ" in compact:
        return "2. ใบตรวจรับพัสดุ"
    if "ใบสำคัญรับเงิน" in compact:
        return "3. ใบสำคัญรับเงิน"
    if "ใบเบิกพัสดุ" in compact:
        return "4. ใบเบิกพัสดุ"
    if "ใบสำรองเงิน" in compact or "ข้าพเจ้าขอรับรองว่าเงินตามใบสำคัญฉบับนี้" in compact:
        return "5. ใบสำรองเงิน"
    return None


class AppHandler(BaseHTTPRequestHandler):
    server_version = "PasaduApp/1.0"

    def do_GET(self):
        parsed = urllib.parse.urlparse(self.path)
        path = parsed.path
        query = urllib.parse.parse_qs(parsed.query)

        if path == "/":
            self.serve_index()
            return
        if path == "/api/templates":
            try:
                payload = []
                for template in template_files():
                    payload.append(
                        {
                            "name": template.name,
                            "fields": extract_fields(template),
                        }
                    )
                json_response(self, {"templates": payload})
            except Exception:
                (APP_DIR / "server-error.log").write_text(traceback.format_exc(), encoding="utf-8")
                json_response(self, {"error": "server error"}, 500)
            return
        if path == "/api/admin-status":
            if not require_admin(self):
                return
            try:
                records = saved_procurement_records()
                json_response(
                    self,
                    {
                        "ok": True,
                        "source": number_log_source_name(),
                        "google": google_connection_status(),
                        "active": active_number_state(),
                        "numberFiles": available_number_file_names(),
                        "savedCount": len(records),
                        "savedYears": sorted(
                            {record.get("fiscalYear", "") for record in records if record.get("fiscalYear")},
                            reverse=True,
                        ),
                        "audit": audit_records()[:20],
                    },
                )
            except Exception:
                (APP_DIR / "server-error.log").write_text(traceback.format_exc(), encoding="utf-8")
                json_response(self, {"error": "อ่านข้อมูลผู้ดูแลไม่สำเร็จ"}, 500)
            return
        if path == "/api/admin-audit-log":
            if not require_admin(self):
                return
            json_response(self, {"records": audit_records()[:200]})
            return
        if path == "/api/number-duplicates":
            if not require_admin(self):
                return
            requested_file = (query.get("file") or [""])[0] or active_number_state().get("file", "")
            requested_sheet = (query.get("sheet") or [""])[0]
            try:
                json_response(self, duplicate_number_report(requested_file, requested_sheet))
            except Exception:
                (APP_DIR / "server-error.log").write_text(traceback.format_exc(), encoding="utf-8")
                json_response(self, {"error": "ตรวจเลขซ้ำไม่สำเร็จ"}, 500)
            return
        if path == "/api/number-files":
            try:
                active = active_number_state()
                if google_sheets_enabled():
                    try:
                        files = google_number_files()
                    except Exception:
                        files = [
                            {"name": source["name"], "sheets": [], "source": "google"}
                            for source in google_sheets_sources()
                        ]
                    json_response(self, {"files": files, "source": "google", "active": active})
                    return
                files = []
                for file_path in number_files():
                    try:
                        workbook = load_workbook(file_path, read_only=True, data_only=True)
                        sheets = visible_number_sheets(workbook.sheetnames)
                        workbook.close()
                    except Exception:
                        sheets = []
                    files.append({"name": file_path.name, "sheets": sheets})
                json_response(self, {"files": files, "active": active})
            except Exception:
                (APP_DIR / "server-error.log").write_text(traceback.format_exc(), encoding="utf-8")
                json_response(self, {"error": "server error"}, 500)
            return
        if path == "/api/number-active":
            try:
                json_response(self, {"active": active_number_state()})
            except Exception:
                (APP_DIR / "server-error.log").write_text(traceback.format_exc(), encoding="utf-8")
                json_response(self, {"error": "อ่านไฟล์เลขกลางไม่สำเร็จ"}, 500)
            return
        if path == "/api/number-log":
            requested_file = (query.get("file") or [""])[0] or active_number_state().get("file", "")
            requested_sheet = (query.get("sheet") or [""])[0]
            if google_sheets_enabled():
                try:
                    json_response(self, google_read_number_workbook(requested_file, requested_sheet))
                except Exception:
                    (APP_DIR / "server-error.log").write_text(traceback.format_exc(), encoding="utf-8")
                    json_response(self, {"error": "อ่าน Google Sheets ไม่สำเร็จ"}, 500)
                return
            number_path = safe_number_path(requested_file) if requested_file else None
            if number_path is None or not number_path.exists():
                files = number_files()
                number_path = files[0] if files else None
            if number_path is None:
                json_response(self, {"file": "", "sheets": [], "sheet": "", "headers": [], "rows": [], "rowCount": 0})
            else:
                try:
                    json_response(self, read_number_workbook(number_path, requested_sheet))
                except Exception:
                    (APP_DIR / "server-error.log").write_text(traceback.format_exc(), encoding="utf-8")
                    json_response(self, {"error": "อ่านไฟล์เลขไม่สำเร็จ"}, 500)
            return
        if path == "/api/number-download":
            requested_file = (query.get("file") or [""])[0]
            try:
                if google_sheets_enabled():
                    output_name, data = google_export_number_workbook(requested_file)
                else:
                    number_path = safe_number_path(requested_file) if requested_file else None
                    if number_path is None or not number_path.exists():
                        json_response(self, {"error": "ไม่พบไฟล์ปีงบ"}, 404)
                        return
                    output_name = number_path.name
                    data = number_path.read_bytes()
                quoted = urllib.parse.quote(output_name)
                self.send_response(200)
                self.send_header("Content-Type", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
                self.send_header("Content-Disposition", f"attachment; filename*=UTF-8''{quoted}")
                self.send_header("Content-Length", str(len(data)))
                self.end_headers()
                self.wfile.write(data)
            except Exception:
                (APP_DIR / "server-error.log").write_text(traceback.format_exc(), encoding="utf-8")
                json_response(self, {"error": "ดาวน์โหลด Excel ไม่สำเร็จ"}, 500)
            return
        if path == "/api/number-backup":
            requested_file = (query.get("file") or [""])[0]
            try:
                if google_sheets_enabled():
                    output_name, data = google_export_number_workbook(requested_file)
                else:
                    number_path = safe_number_path(requested_file) if requested_file else None
                    if number_path is None or not number_path.exists():
                        json_response(self, {"error": "ไม่พบไฟล์ปีงบ"}, 404)
                        return
                    output_name = number_path.name
                    data = number_path.read_bytes()
                backup_name = "backup-{}-{}".format(datetime.now().strftime("%Y%m%d-%H%M%S"), Path(output_name).name)
                quoted = urllib.parse.quote(backup_name)
                self.send_response(200)
                self.send_header("Content-Type", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
                self.send_header("Content-Disposition", f"attachment; filename*=UTF-8''{quoted}")
                self.send_header("Content-Length", str(len(data)))
                self.end_headers()
                self.wfile.write(data)
            except Exception:
                (APP_DIR / "server-error.log").write_text(traceback.format_exc(), encoding="utf-8")
                json_response(self, {"error": "สำรองข้อมูลไม่สำเร็จ"}, 500)
            return
        if path == "/api/procurement-records":
            requested_year = (query.get("year") or [""])[0].strip()
            try:
                records = [saved_procurement_summary(record) for record in saved_procurement_records()]
                years = sorted(
                    {record.get("fiscalYear", "") for record in records if record.get("fiscalYear")},
                    reverse=True,
                )
                if requested_year:
                    records = [record for record in records if record.get("fiscalYear") == requested_year]
                json_response(self, {"records": records, "years": years})
            except Exception:
                (APP_DIR / "server-error.log").write_text(traceback.format_exc(), encoding="utf-8")
                json_response(self, {"error": "อ่านคลังไฟล์จัดซื้อจัดจ้างไม่สำเร็จ"}, 500)
            return
        if path == "/api/procurement-record-download":
            record_id = (query.get("id") or [""])[0].strip()
            record = find_saved_procurement(record_id)
            if not record:
                json_response(self, {"error": "ไม่พบไฟล์ที่บันทึกไว้"}, 404)
                return
            template_path = safe_template_name(record.get("template"))
            if template_path is None:
                json_response(self, {"error": "ไม่พบไฟล์ต้นแบบ"}, 404)
                return
            try:
                data = make_docx(template_path, record.get("replacements") or {})
                output_name = record.get("filename") or template_path.name
                if not output_name.lower().endswith(".docx"):
                    output_name += ".docx"
                quoted = urllib.parse.quote(output_name)
                self.send_response(200)
                self.send_header(
                    "Content-Type",
                    "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                )
                self.send_header("Content-Disposition", f"attachment; filename*=UTF-8''{quoted}")
                self.send_header("Content-Length", str(len(data)))
                self.end_headers()
                self.wfile.write(data)
            except Exception:
                (APP_DIR / "server-error.log").write_text(traceback.format_exc(), encoding="utf-8")
                json_response(self, {"error": "ดาวน์โหลด Word ที่บันทึกไว้ไม่สำเร็จ"}, 500)
            return
        if path == "/api/form-preview":
            requested_template = (query.get("template") or [""])[0]
            template_path = safe_template_name(requested_template) if requested_template else None
            if template_path is None:
                template_path = template_files()[0] if template_files() else None
            if template_path is None:
                json_response(self, {"html": ""})
            else:
                json_response(self, {"html": form_preview_html(template_path)})
            return
        if path.startswith("/static/"):
            rel = posixpath.normpath(urllib.parse.unquote(path[len("/static/") :]))
            file_path = STATIC_DIR / rel
            if file_path.is_file() and STATIC_DIR in file_path.resolve().parents:
                self.serve_file(file_path)
                return
        self.send_error(404)

    def do_POST(self):
        parsed = urllib.parse.urlparse(self.path)
        if parsed.path == "/api/login":
            try:
                payload = read_json_body(self)
            except json.JSONDecodeError:
                json_response(self, {"error": "ข้อมูลไม่ถูกต้อง"}, 400)
                return
            role = str(payload.get("role") or "user")
            user = str(payload.get("user") or "").strip()
            password = str(payload.get("password") or "")
            if role == "admin":
                if user.upper() != ADMIN_USER or password != ADMIN_PASSWORD:
                    json_response(self, {"error": "ชื่อผู้ใช้หรือรหัสแอดมินไม่ถูกต้อง"}, 403)
                    return
                token = secrets.token_urlsafe(32)
                ADMIN_SESSIONS.add(token)
                json_response(self, {"ok": True, "session": {"role": "admin", "user": ADMIN_USER, "adminToken": token}})
                return
            json_response(self, {"ok": True, "session": {"role": "user", "user": user or "ผู้กรอกข้อมูล", "adminToken": ""}})
            return
        if parsed.path == "/api/logout":
            token = self.headers.get("X-Pasadu-Admin-Token", "")
            if token:
                ADMIN_SESSIONS.discard(token)
            json_response(self, {"ok": True})
            return
        if parsed.path == "/api/admin-google-config":
            if not require_admin(self):
                return
            try:
                payload = read_json_body(self)
                sheet_id = str(payload.get("sheetId") or payload.get("id") or "").strip()
                sheet_name = str(payload.get("sheetName") or payload.get("name") or "เลข69").strip()
                config = update_google_config(sheet_id, sheet_name)
                append_audit("ตั้งค่า Google Sheets", config, request_user_label(self))
                json_response(self, {"ok": True, "config": config, "google": google_connection_status()})
            except ValueError as exc:
                json_response(self, {"error": str(exc)}, 400)
            except json.JSONDecodeError:
                json_response(self, {"error": "ข้อมูลไม่ถูกต้อง"}, 400)
            except Exception:
                (APP_DIR / "server-error.log").write_text(traceback.format_exc(), encoding="utf-8")
                json_response(self, {"error": "บันทึกค่า Google Sheets ไม่สำเร็จ"}, 500)
            return
        if parsed.path == "/api/admin-google-test":
            if not require_admin(self):
                return
            try:
                status = google_connection_status()
                append_audit("ทดสอบ Google Sheets", {"ok": bool(status.get("ok")), "message": status.get("message", "")}, request_user_label(self))
                json_response(self, status, 200 if status.get("ok") else 400)
            except Exception:
                (APP_DIR / "server-error.log").write_text(traceback.format_exc(), encoding="utf-8")
                json_response(self, {"error": "ทดสอบ Google Sheets ไม่สำเร็จ"}, 500)
            return
        if parsed.path == "/api/number-active":
            if not require_admin(self):
                return
            try:
                payload = read_json_body(self)
            except json.JSONDecodeError:
                json_response(self, {"error": "ข้อมูลไม่ถูกต้อง"}, 400)
                return
            active = set_active_number_state(str(payload.get("file") or ""), str(payload.get("sheet") or ""))
            if not active:
                json_response(self, {"error": "ไม่พบไฟล์ปีงบนี้"}, 404)
                return
            append_audit("ตั้งไฟล์เลขกลาง", active, request_user_label(self))
            json_response(self, {"ok": True, "active": active})
            return
        if parsed.path == "/api/number-upload":
            if not require_admin(self):
                return
            if google_sheets_enabled():
                json_response(self, {"error": "ตอนนี้ใช้ Google Sheets เป็นฐานข้อมูลแล้ว ไม่ต้องอัปโหลด Excel"}, 400)
                return
            filename = safe_number_filename(self.headers.get("X-Filename", ""))
            if not filename:
                json_response(self, {"error": "ชื่อไฟล์ไม่ถูกต้อง"}, 400)
                return
            length = int(self.headers.get("Content-Length", "0") or "0")
            data = self.rfile.read(length)
            if not data:
                json_response(self, {"error": "ไฟล์ว่าง"}, 400)
                return
            NUMBER_DIR.mkdir(parents=True, exist_ok=True)
            target = NUMBER_DIR / filename
            target.write_bytes(data)
            save_active_number_state(filename)
            append_audit("อัปโหลดไฟล์เลข Excel", {"file": filename}, request_user_label(self))
            json_response(self, {"ok": True, "name": filename})
            return
        if parsed.path == "/api/number-create":
            if not require_admin(self):
                return
            length = int(self.headers.get("Content-Length", "0") or "0")
            try:
                payload = json.loads(self.rfile.read(length).decode("utf-8"))
            except json.JSONDecodeError:
                json_response(self, {"error": "ข้อมูลไม่ถูกต้อง"}, 400)
                return
            if google_sheets_enabled():
                filename = safe_number_filename(payload.get("filename"))
                if not filename:
                    json_response(self, {"error": "ชื่อปีงบไม่ถูกต้อง"}, 400)
                    return
                new_name = Path(filename).stem
                try:
                    created = google_create_budget_workbook(str(payload.get("source") or ""), new_name, bool(payload.get("clearData")))
                    save_active_number_state(created["name"])
                    append_audit("สร้างไฟล์ปีงบใหม่ Google Sheets", created, request_user_label(self))
                    json_response(self, {"ok": True, "name": created["name"], "source": "google"})
                except Exception as exc:
                    (APP_DIR / "server-error.log").write_text(traceback.format_exc(), encoding="utf-8")
                    message = str(exc) or "สร้างปีงบใหม่ใน Google Sheets ไม่สำเร็จ"
                    if "storage quota" in message.lower() or "quota has been exceeded" in message.lower():
                        message = "Google Drive ของบัญชี service account คัดลอกไฟล์ไม่ได้ ให้ทำสำเนา Google Sheet เองใน Drive แล้วส่งลิงก์ไฟล์ปีใหม่มาให้เพิ่มเข้าระบบ"
                    json_response(self, {"error": message}, 500)
                return
            source_path = safe_number_path(payload.get("source"))
            filename = safe_number_filename(payload.get("filename"))
            if source_path is None or not source_path.exists() or not filename:
                json_response(self, {"error": "ข้อมูลไฟล์ไม่ถูกต้อง"}, 400)
                return
            NUMBER_DIR.mkdir(parents=True, exist_ok=True)
            target = NUMBER_DIR / filename
            shutil.copyfile(source_path, target)
            if payload.get("clearData"):
                clear_number_workbook_data(target)
            save_active_number_state(filename)
            append_audit("สร้างไฟล์ปีงบใหม่ Excel", {"source": source_path.name, "file": filename}, request_user_label(self))
            json_response(self, {"ok": True, "name": filename})
            return
        if parsed.path == "/api/number-delete-file":
            if not require_admin(self):
                return
            if google_sheets_enabled():
                json_response(self, {"error": "ลบไฟล์ Google Sheets ให้ลบจาก Google Drive โดยตรง"}, 400)
                return
            length = int(self.headers.get("Content-Length", "0") or "0")
            try:
                payload = json.loads(self.rfile.read(length).decode("utf-8"))
            except json.JSONDecodeError:
                json_response(self, {"error": "ข้อมูลไม่ถูกต้อง"}, 400)
                return
            number_path = safe_number_path(payload.get("file"))
            if number_path is None or not number_path.exists():
                json_response(self, {"error": "ไม่พบไฟล์ปีงบ"}, 404)
                return
            deleted_name = number_path.name
            was_active = load_active_number_state().get("file") == deleted_name
            number_path.unlink()
            if was_active:
                names = available_number_file_names()
                next_name = names[0] if names else ""
                save_active_number_state(next_name)
            append_audit("ลบไฟล์ปีงบ", {"file": deleted_name}, request_user_label(self))
            json_response(self, {"ok": True, "name": deleted_name})
            return
        if parsed.path == "/api/number-add-row":
            length = int(self.headers.get("Content-Length", "0") or "0")
            try:
                payload = json.loads(self.rfile.read(length).decode("utf-8"))
            except json.JSONDecodeError:
                json_response(self, {"error": "ข้อมูลไม่ถูกต้อง"}, 400)
                return
            number_path = safe_number_path(payload.get("file"))
            sheet_name = str(payload.get("sheet") or "")
            values = payload.get("values") or []
            if google_sheets_enabled():
                if not sheet_name:
                    json_response(self, {"error": "ข้อมูลชีตไม่ถูกต้อง"}, 400)
                    return
                try:
                    ensure_number_not_duplicate(str(payload.get("file") or ""), sheet_name, values)
                    google_append_number_row(str(payload.get("file") or ""), sheet_name, values)
                    append_audit("เพิ่มรายการเลข", {"file": str(payload.get("file") or ""), "sheet": sheet_name, "values": values}, request_user_label(self))
                    json_response(self, {"ok": True, "source": "google"})
                except ValueError as exc:
                    json_response(self, {"error": str(exc)}, 409)
                except Exception:
                    (APP_DIR / "server-error.log").write_text(traceback.format_exc(), encoding="utf-8")
                    json_response(self, {"error": "เพิ่มรายการใน Google Sheets ไม่สำเร็จ"}, 500)
                return
            if number_path is None or not number_path.exists() or not sheet_name:
                json_response(self, {"error": "ข้อมูลไฟล์ไม่ถูกต้อง"}, 400)
                return
            try:
                ensure_number_not_duplicate(number_path.name, sheet_name, values)
                workbook = load_workbook(number_path)
                if sheet_name not in workbook.sheetnames:
                    workbook.close()
                    json_response(self, {"error": "ไม่พบชีต"}, 404)
                    return
                sheet = workbook[sheet_name]
                max_col = max(sheet.max_column, len(values), 1)
                normalized = [values[index] if index < len(values) else "" for index in range(max_col)]
                sheet.append(normalized)
                workbook.save(number_path)
                workbook.close()
                append_audit("เพิ่มรายการเลข", {"file": number_path.name, "sheet": sheet_name, "values": values}, request_user_label(self))
                json_response(self, {"ok": True})
            except ValueError as exc:
                json_response(self, {"error": str(exc)}, 409)
            except Exception:
                (APP_DIR / "server-error.log").write_text(traceback.format_exc(), encoding="utf-8")
                json_response(self, {"error": "เพิ่มรายการไม่สำเร็จ"}, 500)
            return
        if parsed.path == "/api/number-delete-row":
            if not require_admin(self):
                return
            length = int(self.headers.get("Content-Length", "0") or "0")
            try:
                payload = json.loads(self.rfile.read(length).decode("utf-8"))
            except json.JSONDecodeError:
                json_response(self, {"error": "ข้อมูลไม่ถูกต้อง"}, 400)
                return
            number_path = safe_number_path(payload.get("file"))
            sheet_name = str(payload.get("sheet") or "")
            try:
                excel_row = int(payload.get("excelRow"))
            except (TypeError, ValueError):
                excel_row = 0
            if google_sheets_enabled():
                if not sheet_name or excel_row <= 1:
                    json_response(self, {"error": "ข้อมูลแถวไม่ถูกต้อง"}, 400)
                    return
                try:
                    google_delete_number_row(str(payload.get("file") or ""), sheet_name, excel_row)
                    append_audit("ลบรายการเลข", {"file": str(payload.get("file") or ""), "sheet": sheet_name, "row": excel_row}, request_user_label(self))
                    json_response(self, {"ok": True, "source": "google"})
                except Exception:
                    (APP_DIR / "server-error.log").write_text(traceback.format_exc(), encoding="utf-8")
                    json_response(self, {"error": "ลบรายการใน Google Sheets ไม่สำเร็จ"}, 500)
                return
            if number_path is None or not number_path.exists() or not sheet_name or excel_row <= 1:
                json_response(self, {"error": "ข้อมูลแถวไม่ถูกต้อง"}, 400)
                return
            try:
                workbook = load_workbook(number_path)
                if sheet_name not in workbook.sheetnames:
                    workbook.close()
                    json_response(self, {"error": "ไม่พบชีต"}, 404)
                    return
                sheet = workbook[sheet_name]
                if excel_row > sheet.max_row:
                    workbook.close()
                    json_response(self, {"error": "ไม่พบแถว"}, 404)
                    return
                sheet.delete_rows(excel_row, 1)
                workbook.save(number_path)
                workbook.close()
                append_audit("ลบรายการเลข", {"file": number_path.name, "sheet": sheet_name, "row": excel_row}, request_user_label(self))
                json_response(self, {"ok": True})
            except Exception:
                (APP_DIR / "server-error.log").write_text(traceback.format_exc(), encoding="utf-8")
                json_response(self, {"error": "ลบรายการไม่สำเร็จ"}, 500)
            return
        if parsed.path == "/api/number-update-cell":
            length = int(self.headers.get("Content-Length", "0") or "0")
            try:
                payload = json.loads(self.rfile.read(length).decode("utf-8"))
            except json.JSONDecodeError:
                json_response(self, {"error": "ข้อมูลไม่ถูกต้อง"}, 400)
                return
            number_path = safe_number_path(payload.get("file"))
            sheet_name = str(payload.get("sheet") or "")
            try:
                excel_row = int(payload.get("excelRow"))
                excel_col = int(payload.get("excelCol"))
            except (TypeError, ValueError):
                excel_row = 0
                excel_col = 0
            if google_sheets_enabled():
                if not sheet_name or excel_row <= 1 or excel_col < 1:
                    json_response(self, {"error": "ข้อมูลเซลล์ไม่ถูกต้อง"}, 400)
                    return
                try:
                    ensure_number_not_duplicate(
                        str(payload.get("file") or ""),
                        sheet_name,
                        [payload.get("value") or ""],
                        excel_row=excel_row,
                        excel_col=excel_col,
                    )
                    google_update_number_cell(str(payload.get("file") or ""), sheet_name, excel_row, excel_col, payload.get("value") or "")
                    append_audit("แก้ไขรายการเลข", {"file": str(payload.get("file") or ""), "sheet": sheet_name, "row": excel_row, "col": excel_col}, request_user_label(self))
                    json_response(self, {"ok": True, "source": "google"})
                except ValueError as exc:
                    json_response(self, {"error": str(exc)}, 409)
                except Exception:
                    (APP_DIR / "server-error.log").write_text(traceback.format_exc(), encoding="utf-8")
                    json_response(self, {"error": "แก้ไขรายการใน Google Sheets ไม่สำเร็จ"}, 500)
                return
            if number_path is None or not number_path.exists() or not sheet_name or excel_row <= 1 or excel_col < 1:
                json_response(self, {"error": "ข้อมูลเซลล์ไม่ถูกต้อง"}, 400)
                return
            try:
                ensure_number_not_duplicate(
                    number_path.name,
                    sheet_name,
                    [payload.get("value") or ""],
                    excel_row=excel_row,
                    excel_col=excel_col,
                )
            except ValueError as exc:
                json_response(self, {"error": str(exc)}, 409)
                return
            try:
                workbook = load_workbook(number_path)
                if sheet_name not in workbook.sheetnames:
                    workbook.close()
                    json_response(self, {"error": "ไม่พบชีต"}, 404)
                    return
                sheet = workbook[sheet_name]
                if excel_row > sheet.max_row or excel_col > max(sheet.max_column, 1):
                    workbook.close()
                    json_response(self, {"error": "ไม่พบเซลล์"}, 404)
                    return
                sheet.cell(row=excel_row, column=excel_col).value = payload.get("value") or ""
                workbook.save(number_path)
                workbook.close()
                append_audit("แก้ไขรายการเลข", {"file": number_path.name, "sheet": sheet_name, "row": excel_row, "col": excel_col}, request_user_label(self))
                json_response(self, {"ok": True})
            except Exception:
                (APP_DIR / "server-error.log").write_text(traceback.format_exc(), encoding="utf-8")
                json_response(self, {"error": "แก้ไขรายการไม่สำเร็จ"}, 500)
            return
        if parsed.path == "/api/procurement-record-save":
            try:
                payload = read_json_body(self)
            except json.JSONDecodeError:
                json_response(self, {"error": "ข้อมูลไม่ถูกต้อง"}, 400)
                return
            template_path = safe_template_name(payload.get("template"))
            replacements = payload.get("replacements") or {}
            if template_path is None or not isinstance(replacements, dict):
                json_response(self, {"error": "ข้อมูลไฟล์ไม่ถูกต้อง"}, 400)
                return
            doc_no = clean_saved_text(payload.get("docNo"), 80)
            doc_date = clean_saved_text(payload.get("docDate"), 80)
            vendor_name = clean_saved_text(payload.get("vendor"), 160)
            fiscal_year = clean_saved_text(payload.get("fiscalYear") or fiscal_year_from_values(doc_date, doc_no), 8)
            filename = clean_saved_text(payload.get("filename") or template_path.name, 180)
            if not filename.lower().endswith(".docx"):
                filename += ".docx"
            title = clean_saved_text(
                payload.get("title") or " ".join(part for part in [doc_no, vendor_name, doc_date] if part),
                220,
            )
            now = datetime.now().isoformat(timespec="seconds")
            record = {
                "id": "{}-{}".format(datetime.now().strftime("%Y%m%d%H%M%S"), secrets.token_hex(4)),
                "fiscalYear": fiscal_year,
                "title": title,
                "docNo": doc_no,
                "docDate": doc_date,
                "vendor": vendor_name,
                "filename": filename,
                "template": template_path.name,
                "replacements": replacements,
                "createdAt": now,
            }
            try:
                with SAVED_PROCUREMENT_LOCK:
                    records = saved_procurement_records()
                    records.insert(0, record)
                    write_saved_procurement_records(records)
                append_audit("บันทึกไฟล์จัดซื้อจัดจ้าง", saved_procurement_summary(record), request_user_label(self))
                json_response(self, {"ok": True, "record": saved_procurement_summary(record)})
            except Exception:
                (APP_DIR / "server-error.log").write_text(traceback.format_exc(), encoding="utf-8")
                json_response(self, {"error": "บันทึกเข้าคลังไม่สำเร็จ"}, 500)
            return
        if parsed.path == "/api/procurement-record-delete":
            if not require_admin(self):
                return
            try:
                payload = read_json_body(self)
            except json.JSONDecodeError:
                json_response(self, {"error": "ข้อมูลไม่ถูกต้อง"}, 400)
                return
            record_id = clean_saved_text(payload.get("id"), 120)
            if not record_id:
                json_response(self, {"error": "ไม่พบรหัสไฟล์ที่ต้องลบ"}, 400)
                return
            try:
                with SAVED_PROCUREMENT_LOCK:
                    records = saved_procurement_records()
                    remaining = [record for record in records if record.get("id") != record_id]
                    if len(remaining) == len(records):
                        json_response(self, {"error": "ไม่พบไฟล์ที่บันทึกไว้"}, 404)
                        return
                    write_saved_procurement_records(remaining)
                append_audit("ลบไฟล์จัดซื้อจัดจ้างที่บันทึกแล้ว", {"id": record_id}, request_user_label(self))
                json_response(self, {"ok": True, "id": record_id})
            except Exception:
                (APP_DIR / "server-error.log").write_text(traceback.format_exc(), encoding="utf-8")
                json_response(self, {"error": "ลบไฟล์ที่บันทึกไว้ไม่สำเร็จ"}, 500)
            return
        if parsed.path != "/api/generate":
            self.send_error(404)
            return

        length = int(self.headers.get("Content-Length", "0") or "0")
        try:
            payload = json.loads(self.rfile.read(length).decode("utf-8"))
        except json.JSONDecodeError:
            json_response(self, {"error": "ข้อมูลไม่ถูกต้อง"}, 400)
            return

        template_path = safe_template_name(payload.get("template"))
        if template_path is None:
            json_response(self, {"error": "ไม่พบไฟล์ต้นแบบ"}, 404)
            return

        replacements = payload.get("replacements") or {}
        docx_bytes = make_docx(template_path, replacements)
        output_name = payload.get("filename") or template_path.name
        if not output_name.lower().endswith(".docx"):
            output_name += ".docx"
        quoted = urllib.parse.quote(output_name)

        self.send_response(200)
        self.send_header(
            "Content-Type",
            "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        )
        self.send_header(
            "Content-Disposition",
            f"attachment; filename*=UTF-8''{quoted}",
        )
        self.send_header("Content-Length", str(len(docx_bytes)))
        self.end_headers()
        self.wfile.write(docx_bytes)

    def serve_index(self):
        index_path = STATIC_DIR / "index.html"
        data = index_path.read_bytes() if index_path.exists() else INDEX_HTML.encode("utf-8")
        self.send_response(200)
        self.send_header("Content-Type", "text/html; charset=utf-8")
        self.send_header("Cache-Control", "no-store, max-age=0")
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    def serve_file(self, file_path):
        content_type = mimetypes.guess_type(file_path.name)[0] or "application/octet-stream"
        data = file_path.read_bytes()
        self.send_response(200)
        self.send_header("Content-Type", content_type)
        self.send_header("Cache-Control", "no-store, max-age=0")
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    def log_message(self, format, *args):
        return


INDEX_HTML = r"""<!doctype html>
<html lang="th">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>พัสดุ โรงเรียนเทพสุวรรณชาญวิทยา</title>
  <style>
    :root {
      color-scheme: light;
      --ink: #202124;
      --muted: #5f6368;
      --line: #d7dce2;
      --panel: #ffffff;
      --soft: #f4f7fb;
      --brand: #1d6f5f;
      --brand-dark: #124b41;
      --accent: #b3261e;
      --gold: #c79520;
    }
    * { box-sizing: border-box; }
    body {
      margin: 0;
      font-family: "TH Sarabun New", "Sarabun", Tahoma, Arial, sans-serif;
      background: var(--soft);
      color: var(--ink);
      font-size: 18px;
    }
    header {
      display: flex;
      align-items: center;
      gap: 16px;
      padding: 18px 28px;
      background: #fff;
      border-bottom: 1px solid var(--line);
      position: sticky;
      top: 0;
      z-index: 10;
    }
    header img {
      width: 58px;
      height: 58px;
      object-fit: contain;
      flex: 0 0 auto;
    }
    h1 {
      margin: 0;
      font-size: 26px;
      line-height: 1.15;
      font-weight: 700;
      color: var(--brand-dark);
    }
    .subtitle {
      color: var(--muted);
      font-size: 16px;
      margin-top: 2px;
    }
    main {
      display: grid;
      grid-template-columns: 320px minmax(0, 1fr);
      gap: 20px;
      padding: 20px 28px 32px;
      max-width: 1280px;
      margin: 0 auto;
    }
    aside, section {
      background: var(--panel);
      border: 1px solid var(--line);
      border-radius: 8px;
    }
    aside {
      padding: 18px;
      align-self: start;
      position: sticky;
      top: 96px;
    }
    section {
      min-width: 0;
      overflow: hidden;
    }
    .section-head {
      display: flex;
      justify-content: space-between;
      gap: 16px;
      align-items: center;
      padding: 18px 20px;
      border-bottom: 1px solid var(--line);
    }
    h2 {
      margin: 0;
      font-size: 22px;
      line-height: 1.2;
    }
    label {
      display: block;
      font-weight: 700;
      margin-bottom: 6px;
      color: #2f3337;
    }
    select, input {
      width: 100%;
      border: 1px solid #b9c2cc;
      border-radius: 6px;
      padding: 9px 10px;
      font: inherit;
      background: #fff;
      color: var(--ink);
      min-height: 42px;
    }
    .control { margin-bottom: 16px; }
    .hint {
      margin: 8px 0 0;
      color: var(--muted);
      font-size: 15px;
      line-height: 1.45;
    }
    .fields {
      display: grid;
      grid-template-columns: repeat(2, minmax(0, 1fr));
      gap: 14px;
      padding: 18px 20px 22px;
    }
    .field {
      border: 1px solid #e1e5ea;
      border-radius: 8px;
      padding: 12px;
      background: #fff;
      min-width: 0;
    }
    .field label {
      display: flex;
      justify-content: space-between;
      gap: 10px;
      align-items: baseline;
      font-size: 16px;
      color: #3c4043;
    }
    .old-value {
      color: var(--accent);
      overflow-wrap: anywhere;
    }
    .count {
      color: var(--muted);
      font-weight: 400;
      white-space: nowrap;
      font-size: 14px;
    }
    .download {
      display: inline-flex;
      align-items: center;
      justify-content: center;
      gap: 8px;
      border: 0;
      background: var(--brand);
      color: white;
      border-radius: 6px;
      font: inherit;
      font-weight: 700;
      padding: 10px 14px;
      cursor: pointer;
      min-height: 42px;
    }
    .download:disabled {
      opacity: .55;
      cursor: wait;
    }
    .empty {
      padding: 34px 20px;
      color: var(--muted);
      text-align: center;
    }
    @media (max-width: 860px) {
      main { grid-template-columns: 1fr; padding: 14px; }
      aside { position: static; }
      .fields { grid-template-columns: 1fr; }
      header { padding: 14px; }
    }
  </style>
</head>
<body>
  <header>
    <img src="/static/logo.png" alt="โลโก้โรงเรียน">
    <div>
      <h1>แอพพัสดุ จัดซื้อจัดจ้างโรงเรียนเทพสุวรรณชาญวิทยา</h1>
      <div class="subtitle">แก้ไขเฉพาะข้อความสีแดงในไฟล์ Word ต้นฉบับ แล้วดาวน์โหลดเป็น .docx</div>
    </div>
  </header>
  <main>
    <aside>
      <div class="control">
        <label for="templateSelect">ไฟล์แบบฟอร์ม</label>
        <select id="templateSelect"></select>
        <p class="hint">ระบบใช้ไฟล์แนบเป็น template เดิม เพื่อคงตาราง ฟอนต์ และตำแหน่งเดิมไว้</p>
      </div>
      <div class="control">
        <label for="filename">ชื่อไฟล์ตอนดาวน์โหลด</label>
        <input id="filename" value="เอกสารพัสดุ.docx">
      </div>
      <button class="download" id="downloadBtn" type="button">ดาวน์โหลด Word</button>
      <p class="hint">ช่องด้านขวาคือข้อความสีแดงที่พบในเอกสาร หากไม่แก้ ช่องนั้นจะใช้ค่าเดิม</p>
    </aside>
    <section>
      <div class="section-head">
        <h2 id="formTitle">รายการข้อความสีแดง</h2>
      </div>
      <div id="fields" class="fields"></div>
    </section>
  </main>
  <script>
    const templateSelect = document.getElementById('templateSelect');
    const fieldsEl = document.getElementById('fields');
    const formTitle = document.getElementById('formTitle');
    const filenameEl = document.getElementById('filename');
    const downloadBtn = document.getElementById('downloadBtn');
    let templates = [];

    function inputId(index) {
      return `field-${index}`;
    }

    function renderFields() {
      const selected = templates.find(t => t.name === templateSelect.value);
      fieldsEl.innerHTML = '';
      if (!selected) {
        fieldsEl.innerHTML = '<div class="empty">ไม่พบไฟล์ต้นแบบ</div>';
        return;
      }
      formTitle.textContent = `รายการข้อความสีแดง (${selected.fields.length} รายการ)`;
      filenameEl.value = selected.name.replace(/\.docx$/i, '-แก้ไขแล้ว.docx');
      selected.fields.forEach((field, index) => {
        const wrap = document.createElement('div');
        wrap.className = 'field';
        wrap.innerHTML = `
          <label for="${inputId(index)}">
            <span class="old-value"></span>
            <span class="count">${field.count} จุด</span>
          </label>
          <input id="${inputId(index)}" data-key="" value="">
        `;
        wrap.querySelector('.old-value').textContent = field.default;
        const input = wrap.querySelector('input');
        input.dataset.key = field.key;
        input.value = field.default;
        fieldsEl.appendChild(wrap);
      });
    }

    async function loadTemplates() {
      const res = await fetch('/api/templates');
      const data = await res.json();
      templates = data.templates || [];
      templateSelect.innerHTML = '';
      templates.forEach(template => {
        const option = document.createElement('option');
        option.value = template.name;
        option.textContent = template.name;
        templateSelect.appendChild(option);
      });
      renderFields();
    }

    async function downloadDocx() {
      const replacements = {};
      fieldsEl.querySelectorAll('input[data-key]').forEach(input => {
        replacements[input.dataset.key] = input.value;
      });
      downloadBtn.disabled = true;
      try {
        const res = await fetch('/api/generate', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({
            template: templateSelect.value,
            filename: filenameEl.value,
            replacements
          })
        });
        if (!res.ok) throw new Error('generate failed');
        const blob = await res.blob();
        const url = URL.createObjectURL(blob);
        const a = document.createElement('a');
        a.href = url;
        a.download = filenameEl.value || 'เอกสารพัสดุ.docx';
        document.body.appendChild(a);
        a.click();
        a.remove();
        URL.revokeObjectURL(url);
      } finally {
        downloadBtn.disabled = false;
      }
    }

    templateSelect.addEventListener('change', renderFields);
    downloadBtn.addEventListener('click', downloadDocx);
    loadTemplates();
  </script>
</body>
</html>
"""


def main():
    port = int(os.environ.get("PORT") or (sys.argv[1] if len(sys.argv) > 1 else os.environ.get("PASADU_PORT", "8765")))
    host = os.environ.get("HOST", "0.0.0.0")
    server = ThreadingHTTPServer((host, port), AppHandler)
    print(f"Pasadu app running on http://{host}:{port}", flush=True)
    server.serve_forever()


if __name__ == "__main__":
    main()
