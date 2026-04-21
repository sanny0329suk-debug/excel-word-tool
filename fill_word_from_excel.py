import argparse
from datetime import datetime
import hashlib
import importlib.util
import re
import subprocess
import sys
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path
from typing import Callable, Optional


def get_script_md5(script_path: Path) -> str:
    return hashlib.md5(script_path.read_bytes()).hexdigest()


def ensure_dependencies():
    required = {
        "pandas": "pandas",
        "openpyxl": "openpyxl",
        "docx": "python-docx",
    }
    missing = [pkg_name for module_name, pkg_name in required.items() if importlib.util.find_spec(module_name) is None]
    if not missing:
        return
    print(f"偵測到缺少套件，開始安裝：{', '.join(missing)}")
    subprocess.check_call([sys.executable, "-m", "pip", "install", *missing])


def _lazy_imports():
    import pandas as pd  # type: ignore
    from docx import Document  # type: ignore
    from openpyxl import load_workbook  # type: ignore

    return pd, Document, load_workbook


def normalize_text(value, pd_module) -> str:
    if value is None:
        return ""
    if isinstance(value, float) and pd_module.isna(value):
        return ""
    return str(value).strip()


def replace_in_paragraph(paragraph, replacer, make_blue: bool = False):
    text = paragraph.text
    new_text = replacer(text)
    if new_text != text:
        paragraph.text = new_text
        if make_blue:
            # 讓程式填入的內容顯示為藍色
            try:
                from docx.shared import RGBColor  # type: ignore
            except Exception:
                return
            if paragraph.runs:
                for run in paragraph.runs:
                    run.font.color.rgb = RGBColor(0, 0, 255)


def iter_all_paragraphs(document):
    for p in document.paragraphs:
        yield p
    for table in document.tables:
        for row in table.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    yield p
    seen_story_ids = set()
    for section in document.sections:
        for story in (section.header, section.footer):
            story_id = id(story)
            if story_id in seen_story_ids:
                continue
            seen_story_ids.add(story_id)
            for p in story.paragraphs:
                yield p
            for table in story.tables:
                for row in table.rows:
                    for cell in row.cells:
                        for p in cell.paragraphs:
                            yield p


def load_excel_rows(excel_path: Path, pd_module):
    df = pd_module.read_excel(excel_path, dtype=object)
    if df.empty:
        raise ValueError("Excel 沒有資料列。")

    headers = [normalize_text(h, pd_module) for h in df.columns]
    if not headers or headers[0] == "":
        raise ValueError("Excel 第一欄（A 欄）標題不可為空。")

    rows = {}
    for _, row in df.iterrows():
        qid = normalize_text(row.iloc[0], pd_module)
        if not qid:
            continue
        row_map = {}
        for col_name, value in zip(headers[1:], row.iloc[1:]):
            key = normalize_text(col_name, pd_module)
            if key:
                row_map[key] = normalize_text(value, pd_module)
        rows[qid] = row_map
    return rows, headers


def build_direct_replacer(rows_map):
    direct_map = {}
    for qid, fields in rows_map.items():
        for field_name, value in fields.items():
            direct_map[f"[{qid}] [{field_name}]"] = value
            direct_map[f"[{qid}][{field_name}]"] = value

    if not direct_map:
        return lambda text: text

    pattern = re.compile("|".join(re.escape(k) for k in sorted(direct_map, key=len, reverse=True)))

    def replacer(text: str) -> str:
        return pattern.sub(lambda m: direct_map[m.group(0)], text)

    return replacer


def fill_by_section(
    paragraphs,
    rows_map,
    progress_callback: Optional[Callable[[int, int, str], None]] = None,
):
    qid_pattern = re.compile(r"\[([^\[\]]+)\]")
    code_pattern = re.compile(r"^[A-Za-z]+-\d+(?:-\d+)?$")
    rows_keys = list(rows_map.keys())

    def sort_code_key(code: str):
        parts = code.replace("－", "-").split("-")
        normalized = []
        for part in parts:
            if part.isdigit():
                normalized.append((0, int(part)))
            else:
                normalized.append((1, part.upper()))
        return tuple(normalized)

    def resolve_qid(candidate: str):
        token = candidate.strip().replace("－", "-")
        if token in rows_map:
            return token

        token_upper = token.upper()
        direct_case_matches = [k for k in rows_keys if k.upper() == token_upper]
        if direct_case_matches:
            return sorted(direct_case_matches, key=sort_code_key)[0]

        grouped_matches = [
            k for k in rows_keys if k.replace("－", "-").upper().startswith(f"{token_upper}-")
        ]
        if grouped_matches:
            # 題組代碼（例如 R-1）可對應到子題（例如 R-1-1）
            return sorted(grouped_matches, key=sort_code_key)[0]
        return None

    current_qid = None

    total_questions = len(rows_map) or 1
    seen_qids = set()
    current_done = 0
    for p in paragraphs:
        text = p.text
        if not text:
            continue

        all_ids = qid_pattern.findall(text)
        unknown_codes = []
        for raw_candidate in all_ids:
            candidate = raw_candidate.strip()
            normalized = candidate.replace("－", "-")
            if code_pattern.fullmatch(normalized) and not resolve_qid(candidate):
                unknown_codes.append(candidate)
        if unknown_codes:
            unique_codes = ", ".join(sorted(set(unknown_codes)))
            raise ValueError(f"Word 範本包含 Excel 不存在的題號：{unique_codes}")

        matched_id = None
        for candidate in all_ids:
            resolved = resolve_qid(candidate)
            if resolved:
                matched_id = resolved
                break
        if matched_id:
            current_qid = matched_id
            if current_qid not in seen_qids:
                seen_qids.add(current_qid)
                current_done = len(seen_qids)
                if progress_callback:
                    progress_callback(current_done, total_questions, f"試題：{current_qid}")

        if not current_qid:
            continue

        fields = rows_map[current_qid]
        if not fields:
            continue

        def replace_field_token(t: str) -> str:
            for field_name, value in fields.items():
                t = t.replace(f"[{field_name}]", value)
            return t

        replace_in_paragraph(p, replace_field_token, make_blue=True)


def fill_word_from_excel(
    excel_path: Path,
    word_template_path: Path,
    output_path: Path,
    pd_module,
    document_cls,
    progress_callback: Optional[Callable[[int, int, str], None]] = None,
):
    rows_map, _ = load_excel_rows(excel_path, pd_module)
    doc = document_cls(str(word_template_path))

    paragraphs = list(iter_all_paragraphs(doc))

    total_questions = len(rows_map) or 1
    if progress_callback:
        progress_callback(0, total_questions, "掃描範本並替換完整標記")

    # 先處理完整標記，例如 [P-1] [題型]
    direct_replacer = build_direct_replacer(rows_map)
    for p in paragraphs:
        replace_in_paragraph(p, direct_replacer, make_blue=True)

    # 再處理分頁/分段定位：先找到 [P-1] 之類試題編號，再把 [題型] 填成該題值
    fill_by_section(
        paragraphs,
        rows_map,
        progress_callback=progress_callback,
    )

    if progress_callback:
        progress_callback(total_questions, total_questions, "儲存 Word 檔案")

    doc.save(str(output_path))


def build_output_path(excel_path: Path, template_path: Path) -> Path:
    return template_path.with_name(f"{template_path.stem}-{excel_path.stem}{template_path.suffix}")


def build_output_excel_path(excel_path: Path, word_path: Path) -> Path:
    return excel_path.with_name(f"{excel_path.stem}-{word_path.stem}{excel_path.suffix}")


def _clean_code_token(text: str) -> Optional[str]:
    normalized = str(text).replace("－", "-")
    match = re.search(r"\b([A-Za-z]+-\d+(?:-\d+)?)\b", normalized)
    if not match:
        return None
    return match.group(1).upper()


def _find_value_near_label(text: str, label: str) -> Optional[str]:
    if label not in text:
        return None
    _, right = text.split(label, 1)
    right = right.lstrip("：: \t")
    if right:
        return right.strip()
    return None


def _pick_table_neighbor_value(table_cells, row_idx: int, col_idx: int) -> str:
    # 優先找右邊欄位，其次找下一列同欄，最後找本列其他有值欄位
    row = table_cells[row_idx]
    if col_idx + 1 < len(row):
        right_val = row[col_idx + 1].strip()
        if right_val:
            return right_val
    if row_idx + 1 < len(table_cells) and col_idx < len(table_cells[row_idx + 1]):
        below_val = table_cells[row_idx + 1][col_idx].strip()
        if below_val:
            return below_val
    for j, cell_text in enumerate(row):
        if j == col_idx:
            continue
        candidate = cell_text.strip()
        if candidate:
            return candidate
    return ""


def _clean_option_line(line: str) -> str:
    line = line.replace("\u0007", "").replace("\r", "").strip()
    line = line.rstrip("↩").strip()
    return line


def parse_review_value(raw_text: str) -> str:
    # 依需求：不辨識勾選狀態，直接回填整欄內容
    lines = [_clean_option_line(x) for x in str(raw_text).splitlines()]
    lines = [x for x in lines if x]
    if not lines:
        return ""
    return "\n".join(lines)


def _extract_lines_from_docx_xml(word_path: Path):
    ns = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
    xml_names = {"word/document.xml"}
    with zipfile.ZipFile(word_path, "r") as zf:
        for name in zf.namelist():
            if name.startswith("word/header") and name.endswith(".xml"):
                xml_names.add(name)
            if name.startswith("word/footer") and name.endswith(".xml"):
                xml_names.add(name)

        lines = []
        for xml_name in sorted(xml_names):
            try:
                data = zf.read(xml_name)
            except KeyError:
                continue
            root = ET.fromstring(data)
            for para in root.findall(".//w:p", ns):
                texts = [t.text for t in para.findall(".//w:t", ns) if t.text]
                if texts:
                    line = "".join(texts).strip()
                    if line:
                        lines.append(line)
        return lines


def _extract_reviews_from_lines(lines):
    code_to_reviews = {}
    current_code = None
    i = 0

    while i < len(lines):
        line = lines[i].strip()
        if not line:
            i += 1
            continue

        detected = _clean_code_token(line)
        if detected:
            current_code = detected
            code_to_reviews.setdefault(current_code, {})

        if current_code and ("初審建議" in line or "複審建議" in line):
            label = "初審建議" if "初審建議" in line else "複審建議"
            buffer_lines = []
            inline = _find_value_near_label(line, label) or ""
            if inline:
                buffer_lines.append(inline)

            j = i + 1
            while j < len(lines):
                peek = lines[j].strip()
                if not peek:
                    j += 1
                    continue
                if _clean_code_token(peek):
                    break
                if ("初審建議" in peek) or ("複審建議" in peek):
                    break
                buffer_lines.append(peek)
                if len(buffer_lines) >= 6:
                    break
                j += 1

            value = parse_review_value("\n".join(buffer_lines))
            if value:
                code_to_reviews[current_code][label] = value

        i += 1

    return code_to_reviews


def _merge_reviews(primary, secondary):
    merged = {}
    for src in (secondary, primary):
        for code, fields in src.items():
            if code not in merged:
                merged[code] = {}
            for key, value in fields.items():
                if value:
                    merged[code][key] = value
    return merged


def extract_reviews_from_word(word_path: Path, document_cls):
    doc = document_cls(str(word_path))
    code_to_reviews = {}
    current_code = None

    # 先掃全部段落（含 header/footer）：抓題號與可能寫成同一行的建議
    for p in iter_all_paragraphs(doc):
        text = p.text.strip()
        if not text:
            continue
        detected = _clean_code_token(text)
        if detected:
            current_code = detected
            code_to_reviews.setdefault(current_code, {})
        if not current_code:
            continue

        first_review = _find_value_near_label(text, "初審建議")
        if first_review:
            code_to_reviews[current_code]["初審建議"] = first_review
        second_review = _find_value_near_label(text, "複審建議")
        if second_review:
            code_to_reviews[current_code]["複審建議"] = second_review

    def scan_tables(tables, current_code_value):
        current = current_code_value
        for table in tables:
            grid = [[c.text.strip() for c in row.cells] for row in table.rows]
            for r_idx, cells in enumerate(grid):
                if not cells:
                    continue

                for cell_text in cells:
                    detected = _clean_code_token(cell_text)
                    if detected:
                        current = detected
                        code_to_reviews.setdefault(current, {})
                        break

                if not current:
                    continue

                for c_idx, cell_text in enumerate(cells):
                    if "初審建議" in cell_text:
                        value = _pick_table_neighbor_value(grid, r_idx, c_idx)
                        if not value:
                            value = _find_value_near_label(cell_text, "初審建議") or ""
                        value = parse_review_value(value)
                        if value:
                            code_to_reviews[current]["初審建議"] = value

                    if "複審建議" in cell_text:
                        value = _pick_table_neighbor_value(grid, r_idx, c_idx)
                        if not value:
                            value = _find_value_near_label(cell_text, "複審建議") or ""
                        value = parse_review_value(value)
                        if value:
                            code_to_reviews[current]["複審建議"] = value
        return current

    # 再掃本文/頁首頁尾全部表格
    current_code = scan_tables(doc.tables, current_code)
    seen_story_ids = set()
    for section in doc.sections:
        for story in (section.header, section.footer):
            story_id = id(story)
            if story_id in seen_story_ids:
                continue
            seen_story_ids.add(story_id)
            current_code = scan_tables(story.tables, current_code)

    # 補強：直接讀取 docx XML，抓取文字方塊/特殊結構內的題號與建議
    xml_lines = _extract_lines_from_docx_xml(word_path)
    xml_reviews = _extract_reviews_from_lines(xml_lines)

    return _merge_reviews(code_to_reviews, xml_reviews)


def _resolve_code_for_excel_row(row_code: str, word_reviews):
    code = row_code.upper().strip()
    if code in word_reviews:
        return code

    # 例如 Excel: R-1-1 / R-1-2，Word 只寫 R-1
    parts = code.split("-")
    while len(parts) > 2:
        parts = parts[:-1]
        candidate = "-".join(parts)
        if candidate in word_reviews:
            return candidate
    return None


def fill_excel_from_word(
    word_path: Path,
    excel_path: Path,
    output_excel_path: Path,
    pd_module,
    document_cls,
    workbook_loader,
    progress_callback: Optional[Callable[[int, int, str], None]] = None,
):
    word_reviews = extract_reviews_from_word(word_path, document_cls)
    if not word_reviews:
        raise ValueError("Word 中沒有擷取到可回填的資料（題號/初審建議/複審建議）。")

    workbook = workbook_loader(excel_path)
    sheet = workbook.worksheets[0]
    if sheet.max_row < 2:
        raise ValueError("Excel 沒有資料列。")

    review_columns = ["初審建議", "複審建議"]
    header_map = {}
    for col_idx in range(1, sheet.max_column + 1):
        header_text = normalize_text(sheet.cell(row=1, column=col_idx).value, pd_module)
        if header_text:
            header_map[header_text] = col_idx

    missing_columns = [col for col in review_columns if col not in header_map]
    if missing_columns:
        raise ValueError(f"Excel 缺少必要欄位：{', '.join(missing_columns)}")

    row_codes = []
    for row_idx in range(2, sheet.max_row + 1):
        row_code = normalize_text(sheet.cell(row=row_idx, column=1).value, pd_module)
        if row_code:
            row_codes.append((row_idx, row_code))

    total_rows = len(row_codes) or 1
    updated_count = 0
    unmatched_codes = []

    for done, (row_idx, row_code) in enumerate(row_codes, start=1):
        if progress_callback:
            progress_callback(done - 1, total_rows, f"回寫試題：{row_code}")
        matched_code = _resolve_code_for_excel_row(row_code, word_reviews)
        if not matched_code:
            unmatched_codes.append(row_code)
            if progress_callback:
                progress_callback(done, total_rows, f"略過（Word 無對應）：{row_code}")
            continue

        reviews = word_reviews.get(matched_code, {})
        changed = False
        for col_name in review_columns:
            value = reviews.get(col_name, "")
            if value:
                col_idx = header_map[col_name]
                sheet.cell(row=row_idx, column=col_idx, value=value)
                changed = True
        if changed:
            updated_count += 1
        if progress_callback:
            progress_callback(done, total_rows, f"已完成試題：{row_code}")

    workbook.save(output_excel_path)
    diagnostics = {
        "extracted_codes": sorted(word_reviews.keys()),
        "unmatched_excel_codes": sorted(set(unmatched_codes)),
        "extracted_reviews": word_reviews,
    }
    return updated_count, diagnostics


def run_merge(
    excel_path: Path,
    template_path: Path,
    output_path: Optional[Path] = None,
    progress_callback: Optional[Callable[[int, int, str], None]] = None,
):
    ensure_dependencies()
    pd_module, document_cls, _ = _lazy_imports()
    final_output = output_path or build_output_path(excel_path, template_path)

    if not excel_path.exists():
        raise FileNotFoundError(f"找不到 Excel：{excel_path}")
    if not template_path.exists():
        raise FileNotFoundError(f"找不到 Word 範本：{template_path}")

    fill_word_from_excel(
        excel_path,
        template_path,
        final_output,
        pd_module,
        document_cls,
        progress_callback=progress_callback,
    )
    return final_output


def run_word_to_excel(
    word_path: Path,
    excel_path: Path,
    output_path: Optional[Path] = None,
    generate_log: bool = False,
    progress_callback: Optional[Callable[[int, int, str], None]] = None,
):
    ensure_dependencies()
    pd_module, document_cls, workbook_loader = _lazy_imports()
    final_output = output_path or excel_path

    if not word_path.exists():
        raise FileNotFoundError(f"找不到 Word：{word_path}")
    if not excel_path.exists():
        raise FileNotFoundError(f"找不到 Excel：{excel_path}")

    updated, diagnostics = fill_excel_from_word(
        word_path,
        excel_path,
        final_output,
        pd_module,
        document_cls,
        workbook_loader,
        progress_callback=progress_callback,
    )

    log_path = None
    if generate_log:
        log_path = final_output.with_name(f"{final_output.stem}-轉檔紀錄.txt")
        log_lines = [
            "=== 轉檔摘要 ===",
            f"模式：Word -> Excel",
            f"來源 Word：{word_path}",
            f"目標 Excel：{excel_path}",
            f"輸出 Excel：{final_output}",
            f"更新列數：{updated}",
            f"產生時間：{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}",
            "",
            "=== Word 擷取到的題號 ===",
            *diagnostics["extracted_codes"],
            "",
            "=== Word 擷取到的初審/複審內容 ===",
        ]
        for code in diagnostics["extracted_codes"]:
            fields = diagnostics["extracted_reviews"].get(code, {})
            first = fields.get("初審建議", "")
            second = fields.get("複審建議", "")
            log_lines.append(f"{code} | 初審建議={first} | 複審建議={second}")
        log_lines.extend(
            [
                "",
                "=== Excel 中未對應到 Word 題號 ===",
                *diagnostics["unmatched_excel_codes"],
            ]
        )
        log_path.write_text("\n".join(log_lines), encoding="utf-8")

    return final_output, updated, log_path


def launch_gui(default_template: Optional[str] = None):
    import tkinter as tk
    from tkinter import filedialog, messagebox, ttk

    root = tk.Tk()
    root.title("文件轉換工具")
    root.geometry("760x410")
    root.resizable(False, False)

    source_var = tk.StringVar()
    target_var = tk.StringVar(value=default_template or "")
    mode_var = tk.StringVar(value="excel_to_word")
    log_var = tk.BooleanVar(value=False)

    mode_frame = tk.Frame(root)
    mode_frame.place(x=20, y=20, width=720, height=70)
    tk.Label(mode_frame, text="請先選擇功能", font=("Microsoft JhengHei UI", 11, "bold")).place(x=0, y=0)
    try:
        md5_text = get_script_md5(Path(__file__))
    except Exception:
        md5_text = "無法計算"
    tk.Label(
        mode_frame,
        text=f"MD5: {md5_text}",
        font=("Consolas", 8),
        fg="#666666",
        anchor="e",
        justify="right",
    ).place(x=720, y=0, anchor="ne")
    tk.Radiobutton(mode_frame, text="Excel -> Word", variable=mode_var, value="excel_to_word").place(x=20, y=30)
    tk.Radiobutton(mode_frame, text="Word -> Excel", variable=mode_var, value="word_to_excel").place(x=180, y=30)
    tk.Checkbutton(mode_frame, text="生成轉檔紀錄", variable=log_var).place(x=360, y=30)

    ew_frame = tk.Frame(root, relief="groove", bd=1)
    ew_frame.place(x=20, y=100, width=720, height=155)
    src_label = tk.Label(ew_frame, text="Excel 來源檔")
    src_label.place(x=10, y=20)
    src_entry = tk.Entry(ew_frame, textvariable=source_var, width=64)
    src_entry.place(x=110, y=20)
    tgt_label = tk.Label(ew_frame, text="Word 範本檔")
    tgt_label.place(x=10, y=60)
    tgt_entry = tk.Entry(ew_frame, textvariable=target_var, width=64)
    tgt_entry.place(x=110, y=60)

    def choose_source():
        mode = mode_var.get()
        if mode == "excel_to_word":
            title = "選擇 Excel 來源檔（可多選）"
            filetypes = [("Excel", "*.xlsx *.xls"), ("All files", "*.*")]
            paths = filedialog.askopenfilenames(
                title=title,
                filetypes=filetypes,
            )
            if paths:
                source_var.set("; ".join(paths))
                reset_progress_log()
            return
        elif mode == "word_to_excel":
            title = "選擇 Word 來源檔"
            filetypes = [("Word", "*.docx"), ("All files", "*.*")]
        else:
            messagebox.showerror("錯誤", "請先選擇功能模式。")
            return
        path = filedialog.askopenfilename(
            title=title,
            filetypes=filetypes,
        )
        if path:
            source_var.set(path)
            reset_progress_log()

    def choose_target():
        mode = mode_var.get()
        if mode == "excel_to_word":
            title = "選擇 Word 範本檔"
            filetypes = [("Word", "*.docx"), ("All files", "*.*")]
        elif mode == "word_to_excel":
            title = "選擇 Excel 目標檔"
            filetypes = [("Excel", "*.xlsx *.xls"), ("All files", "*.*")]
        else:
            messagebox.showerror("錯誤", "請先選擇功能模式。")
            return
        path = filedialog.askopenfilename(
            title=title,
            filetypes=filetypes,
        )
        if path:
            target_var.set(path)
            reset_progress_log()

    def update_mode_ui(*_):
        mode = mode_var.get()
        if mode == "excel_to_word":
            src_label.config(text="Excel 來源檔（可多選）")
            tgt_label.config(text="Word 範本檔")
        elif mode == "word_to_excel":
            src_label.config(text="Word 來源檔")
            tgt_label.config(text="Excel 目標檔")


    mode_var.trace_add("write", update_mode_ui)

    progress_text_var = tk.StringVar(value="轉檔進度：0/0 (0%)")
    progress_var = tk.DoubleVar(value=0.0)

    progress_label = tk.Label(root, textvariable=progress_text_var, font=("Microsoft JhengHei UI", 9))
    progress_label.place(x=20, y=264)
    progress_bar = ttk.Progressbar(root, maximum=100, variable=progress_var)
    progress_bar.place(x=20, y=286, width=720, height=14)
    progress_frame = tk.Frame(root, bd=1, relief="solid")
    progress_frame.place(x=20, y=304, width=720, height=82)
    progress_scrollbar = tk.Scrollbar(progress_frame, orient="vertical")
    progress_scrollbar.pack(side="right", fill="y")
    progress_textbox = tk.Text(
        progress_frame,
        wrap="word",
        font=("Microsoft JhengHei UI", 8),
        fg="#444444",
        bd=0,
        padx=4,
        pady=2,
        yscrollcommand=progress_scrollbar.set,
    )
    progress_textbox.pack(side="left", fill="both", expand=True)
    progress_scrollbar.config(command=progress_textbox.yview)
    progress_textbox.insert("end", "目前狀態：待命\n")
    progress_textbox.config(state="disabled")

    def reset_progress_log():
        progress_var.set(0.0)
        progress_text_var.set("轉檔進度：0/0 (0%)")
        progress_textbox.config(state="normal")
        progress_textbox.delete("1.0", "end")
        progress_textbox.insert("end", "目前狀態：待命\n")
        progress_textbox.config(state="disabled")

    def append_status_line(detail: str):
        progress_textbox.config(state="normal")
        progress_textbox.insert("end", f"{detail}\n")
        progress_textbox.see("end")
        progress_textbox.config(state="disabled")

    def set_progress(current: float, total: float, detail: str):
        if total <= 0:
            progress_var.set(0.0)
            progress_text_var.set("轉檔進度：0/0 (0%)")
        else:
            pct = round(current * 100 / total, 2)
            progress_var.set(pct)
            progress_text_var.set(f"轉檔進度：{current:.2f}/{total:.2f} ({pct:.0f}%)")
        append_status_line(f"目前處理：{detail}")
        root.update_idletasks()

    def format_question_detail(filename: str, done: int, sub_total: int, detail: str) -> str:
        m = re.search(r"[：:]\s*(.+)$", detail)
        if m:
            qid = m.group(1).strip()
            return qid
        return f"{filename} | {detail}"

    def do_merge():
        if mode_var.get() == "":
            messagebox.showerror("錯誤", "請先選擇功能模式。")
            return

        source_text = source_var.get().strip()
        target_text = target_var.get().strip()
        if not source_text:
            messagebox.showerror("錯誤", "請先選擇來源檔案。")
            return
        if not target_text:
            messagebox.showerror("錯誤", "請先選擇目標檔案。")
            return

        try:
            if mode_var.get() == "excel_to_word":
                excel_sources = [x.strip() for x in source_text.split(";") if x.strip()]
                if not excel_sources:
                    messagebox.showerror("錯誤", "請至少選擇 1 個 Excel 來源檔案。")
                    return
                template_path = Path(target_text)
                outputs = []
                total = len(excel_sources)
                for idx, excel_src in enumerate(excel_sources, start=1):
                    excel_name = Path(excel_src).name
                    set_progress(idx - 1, total, f"試題轉檔中：{excel_name}")
                    file_base = idx - 1

                    def file_progress(done: int, sub_total: int, detail: str):
                        ratio = (done / sub_total) if sub_total else 0.0
                        detail_text = format_question_detail(excel_name, done, sub_total, detail)
                        set_progress(file_base + ratio, total, detail_text)

                    output = run_merge(
                        Path(excel_src),
                        template_path,
                        progress_callback=file_progress,
                    )
                    outputs.append(output)
                    set_progress(idx, total, f"已完成：{excel_name}")

                log_file = None
                if log_var.get():
                    log_file = template_path.with_name(
                        f"{template_path.stem}-批次轉檔紀錄-{datetime.now().strftime('%Y%m%d-%H%M%S')}.txt"
                    )
                    log_lines = [
                        "=== 轉檔摘要 ===",
                        "模式：Excel -> Word（批次）",
                        f"Word 範本：{template_path}",
                        f"處理檔數：{len(outputs)}",
                        f"產生時間：{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}",
                        "",
                        "=== 輸出結果 ===",
                    ]
                    log_lines.extend(str(path) for path in outputs)
                    log_file.write_text("\n".join(log_lines), encoding="utf-8")

                if len(outputs) == 1:
                    message = f"合併完成：\n{outputs[0]}"
                    if log_file:
                        message += f"\n轉檔紀錄：{log_file}"
                    messagebox.showinfo("完成", message)
                else:
                    preview = "\n".join(str(path) for path in outputs[:10])
                    if len(outputs) > 10:
                        preview += f"\n...（其餘 {len(outputs) - 10} 個檔案略）"
                    message = f"批次合併完成，共 {len(outputs)} 個檔案：\n{preview}"
                    if log_file:
                        message += f"\n轉檔紀錄：{log_file}"
                    messagebox.showinfo(
                        "完成",
                        message,
                    )
                set_progress(total, total, "全部完成")
            else:
                if ";" in source_text:
                    messagebox.showerror("錯誤", "Word -> Excel 模式僅支援單一 Word 來源檔。")
                    return
                word_path = Path(source_text)
                excel_path = Path(target_text)
                set_progress(0, 1, f"試題回寫中：{word_path.name}")

                def writeback_progress(done: int, sub_total: int, detail: str):
                    ratio = (done / sub_total) if sub_total else 0.0
                    detail_text = format_question_detail(word_path.name, done, sub_total, detail)
                    set_progress(ratio, 1, detail_text)

                output, updated, log_file = run_word_to_excel(
                    word_path,
                    excel_path,
                    generate_log=log_var.get(),
                    progress_callback=writeback_progress,
                )
                set_progress(1, 1, f"已完成：{word_path.name}")
                if log_file:
                    message = f"回填完成：\n{output}\n更新列數：{updated}\n轉檔紀錄：{log_file}"
                else:
                    message = f"回填完成：\n{output}\n更新列數：{updated}"
                messagebox.showinfo("完成", message)
        except Exception as exc:
            append_status_line(f"目前狀態：失敗（{exc}）")
            messagebox.showerror("失敗", str(exc))

    tk.Button(ew_frame, text="選擇", width=8, command=choose_source).place(x=650, y=16)
    tk.Button(ew_frame, text="選擇", width=8, command=choose_target).place(x=650, y=56)

    tk.Button(ew_frame, text="開始執行", width=20, command=do_merge).place(x=275, y=100)
    tk.Label(
        root,
        text="程式設計：Liu966",
        font=("Microsoft JhengHei UI", 8),
        fg="#666666",
        anchor="se",
    ).place(x=758, y=408, anchor="se")
    root.mainloop()


def main():
    parser = argparse.ArgumentParser(
        description="依 Excel 欄位內容填入 Word 範本（依試題編號定位）。"
    )
    parser.add_argument("--excel", help="Excel 檔案路徑，例如 認證命題.xlsx")
    parser.add_argument(
        "--template",
        help="Word 範本路徑，例如 認證計畫各類題型命題-合併.docx",
    )
    parser.add_argument(
        "--output",
        help="輸出 Word 檔名（預設為：範本檔名-Excel檔名.docx）",
    )
    parser.add_argument(
        "--gui",
        action="store_true",
        help="開啟輕量 GUI 介面選檔",
    )
    parser.add_argument(
        "--mode",
        choices=["excel_to_word", "word_to_excel"],
        help="指定模式：excel_to_word 或 word_to_excel",
    )
    args = parser.parse_args()

    if args.gui or not (args.excel and args.template):
        launch_gui(default_template=args.template)
        return

    mode = args.mode or "excel_to_word"
    output_path = Path(args.output) if args.output else None
    if mode == "excel_to_word":
        excel_path = Path(args.excel)
        template_path = Path(args.template)
        output = run_merge(excel_path, template_path, output_path)
        print(f"完成：{output}")
    else:
        word_path = Path(args.excel)
        excel_path = Path(args.template)
        output, updated, log_file = run_word_to_excel(word_path, excel_path, output_path)
        print(f"完成：{output}（更新列數：{updated}）")
        if log_file:
            print(f"轉檔紀錄：{log_file}")


if __name__ == "__main__":
    main()
