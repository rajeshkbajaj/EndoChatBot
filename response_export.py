from datetime import datetime
from io import BytesIO
import os
import re

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font
from openpyxl.utils import get_column_letter
from pptx import Presentation


def build_export_filename(prefix="gpt_response", extension=".docx"):
    safe_prefix = re.sub(r"[^A-Za-z0-9._-]+", "_", (prefix or "gpt_response").strip()).strip("._")
    if not safe_prefix:
        safe_prefix = "gpt_response"
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    return f"{safe_prefix}_{timestamp}{extension}"


def _sanitize_xml(value):
    """Strip characters that are illegal in XML 1.0 (NULL bytes and non-printable control chars)."""
    if not value:
        return value
    # XML 1.0 allows: #x9 | #xA | #xD | [#x20-#xD7FF] | [#xE000-#xFFFD] | [#x10000-#x10FFFF]
    return re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]", "", value)


def _normalize_text(value):
    return _sanitize_xml((value or "").replace("\r\n", "\n").strip())


def _response_sections(question, response_text, model_name):
    normalized_question = _normalize_text(question)
    normalized_response = _normalize_text(response_text)
    generated_at = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    return normalized_question, normalized_response, model_name or "", generated_at


def _normalize_heading(value):
    heading = re.sub(r"^#+\s*", "", (value or "").strip())
    heading = re.sub(r"^[0-9]+[.)]?\s*", "", heading)
    heading = re.sub(r"\s+", " ", heading)
    return heading.upper()


def _extract_markdown_section(text, heading_keywords):
    lines = (text or "").splitlines()
    start_index = None
    end_index = len(lines)
    normalized_keywords = [_normalize_heading(keyword) for keyword in heading_keywords]

    for index, line in enumerate(lines):
        stripped = line.strip()
        if not stripped.startswith("#"):
            continue
        normalized = _normalize_heading(stripped)
        if start_index is None:
            if any(keyword in normalized for keyword in normalized_keywords):
                start_index = index + 1
        elif normalized:
            end_index = index
            break

    if start_index is None:
        return ""
    return "\n".join(lines[start_index:end_index]).strip()


def _extract_structured_section(text, heading_keywords):
    lines = (text or "").splitlines()
    start_index = None
    end_index = len(lines)
    normalized_keywords = [_normalize_heading(keyword) for keyword in heading_keywords]

    def is_heading_line(raw_line):
        stripped = raw_line.strip()
        if not stripped:
            return False
        # markdown heading: ## TITLE or ## 1. TITLE
        if stripped.startswith("#"):
            return True
        # numbered heading: "1. TITLE" or "1) TITLE" followed by non-whitespace
        if re.match(r"^[0-9]+[.)]\s+\S", stripped):
            return True
        return False

    for index, line in enumerate(lines):
        stripped = line.strip()
        normalized = _normalize_heading(stripped)
        if start_index is None:
            if is_heading_line(line) and any(keyword in normalized for keyword in normalized_keywords):
                start_index = index + 1
        elif is_heading_line(line):
            end_index = index
            break

    if start_index is None:
        return ""
    return "\n".join(lines[start_index:end_index]).strip()


def is_drawing_diff_response(response_text):
    normalized = _normalize_text(response_text).upper()
    return (
        "DRAWING COVERAGE" in normalized
        and "KEY DRAWING DIFFERENCES" in normalized
        and "DETAILED CHANGE LOG" in normalized
    )


def _extract_markdown_table(section_text):
    table_lines = []
    collecting = False
    for line in (section_text or "").splitlines():
        stripped = line.strip()
        if stripped.startswith("|") and stripped.endswith("|"):
            table_lines.append(stripped)
            collecting = True
            continue
        if collecting:
            break
    return table_lines


def _split_markdown_row(line):
    cells = [cell.strip() for cell in line.strip().strip("|").split("|")]
    return cells


def _is_separator_row(cells):
    if not cells:
        return False
    for cell in cells:
        compact = cell.replace(" ", "")
        if not compact or not re.fullmatch(r":?-{3,}:?", compact):
            return False
    return True


def _parse_markdown_table(table_lines):
    if len(table_lines) < 2:
        return [], []
    header = _split_markdown_row(table_lines[0])
    separator = _split_markdown_row(table_lines[1])
    if not _is_separator_row(separator):
        return [], []

    rows = []
    column_count = len(header)
    for line in table_lines[2:]:
        row = _split_markdown_row(line)
        if len(row) < column_count:
            row.extend([""] * (column_count - len(row)))
        elif len(row) > column_count:
            row = row[:column_count]
        if any(cell for cell in row):
            rows.append(row)
    return header, rows


def _iter_markdown_blocks(text):
    lines = (text or "").splitlines()
    paragraph_lines = []
    index = 0

    while index < len(lines):
        stripped = lines[index].strip()
        if stripped.startswith("|") and stripped.endswith("|"):
            table_lines = []
            next_index = index
            while next_index < len(lines):
                candidate = lines[next_index].strip()
                if candidate.startswith("|") and candidate.endswith("|"):
                    table_lines.append(candidate)
                    next_index += 1
                    continue
                break

            headers, rows = _parse_markdown_table(table_lines)
            if headers:
                if paragraph_lines:
                    yield "paragraphs", paragraph_lines
                    paragraph_lines = []
                yield "table", (headers, rows)
                index = next_index
                continue

        paragraph_lines.append(lines[index])
        index += 1

    if paragraph_lines:
        yield "paragraphs", paragraph_lines


def _set_table_borders(table):
    table_properties = table._tbl.tblPr
    borders = table_properties.first_child_found_in("w:tblBorders")
    if borders is None:
        borders = OxmlElement("w:tblBorders")
        table_properties.append(borders)

    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        element = borders.find(qn(f"w:{edge}"))
        if element is None:
            element = OxmlElement(f"w:{edge}")
            borders.append(element)
        element.set(qn("w:val"), "single")
        element.set(qn("w:sz"), "8")
        element.set(qn("w:space"), "0")
        element.set(qn("w:color"), "000000")


def _estimate_column_widths(headers, rows, total_width_inches=6.5, min_width_inches=0.9, max_width_inches=3.0):
    column_count = len(headers)
    if column_count == 0:
        return []

    max_lengths = []
    for column_index in range(column_count):
        values = [headers[column_index]]
        values.extend(
            row[column_index] if column_index < len(row) else ""
            for row in rows
        )
        longest = max((len((str(value).splitlines() or [""])[0]) for value in values), default=0)
        max_lengths.append(max(6, min(longest, 40)))

    total_length = sum(max_lengths) or column_count
    widths = []
    for length in max_lengths:
        width = total_width_inches * (length / total_length)
        width = max(min_width_inches, min(max_width_inches, width))
        widths.append(width)

    current_total = sum(widths)
    if current_total > 0 and abs(current_total - total_width_inches) > 0.15:
        scale = total_width_inches / current_total
        widths = [max(min_width_inches, min(max_width_inches, width * scale)) for width in widths]

    return widths


def _set_section_landscape(doc):
    """Switch ALL sections in the document to landscape A4/Letter layout."""
    from docx.shared import Cm
    for section in doc.sections:
        # Swap width and height to landscape
        new_width  = max(section.page_width,  section.page_height)
        new_height = min(section.page_width,  section.page_height)
        section.page_width  = new_width
        section.page_height = new_height
        section.left_margin  = Cm(1.5)
        section.right_margin = Cm(1.5)


def _add_word_table(doc, headers, rows):
    # Wide tables (>7 cols): switch document to landscape and use full landscape width
    col_count = len(headers)
    if col_count > 7:
        _set_section_landscape(doc)
        # Landscape Letter/A4 usable width with 1.5 cm margins ≈ 9.6 inches
        total_w     = 9.6
        min_w       = 0.8
        max_w       = 2.5
        font_pt     = 8
    else:
        total_w = 6.5
        min_w   = 0.9
        max_w   = 3.0
        font_pt = 10

    table = doc.add_table(rows=1, cols=col_count)
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.LEFT
    table.autofit = False
    _set_table_borders(table)
    column_widths = _estimate_column_widths(headers, rows, total_width_inches=total_w,
                                            min_width_inches=min_w, max_width_inches=max_w)

    header_cells = table.rows[0].cells
    for index, header in enumerate(headers):
        header_cells[index].text = header
        if index < len(column_widths):
            header_cells[index].width = Inches(column_widths[index])
        for paragraph in header_cells[index].paragraphs:
            for run in paragraph.runs:
                run.bold = True
                run.font.size = Inches(font_pt / 72)

    for row in rows:
        cells = table.add_row().cells
        for index, value in enumerate(row):
            cells[index].text = value
            if index < len(column_widths):
                cells[index].width = Inches(column_widths[index])
            for paragraph in cells[index].paragraphs:
                for run in paragraph.runs:
                    run.font.size = Inches(font_pt / 72)



def _append_markdown_line(doc, line):
    stripped = line.strip()
    if not stripped:
        doc.add_paragraph("")
        return

    change_markers = {
        "[REV C ONLY]": RGBColor(0x00, 0x80, 0x00),
        "[REV B ONLY]": RGBColor(0xC0, 0x00, 0x00),
        "[CHANGED]": RGBColor(0xC6, 0x59, 0x11),
        "[INCONCLUSIVE]": RGBColor(0x7F, 0x7F, 0x7F),
    }

    def add_colored_paragraph(text_value, style=None):
        text_value = text_value.replace("**", "")
        marker = None
        color = None
        for candidate, candidate_color in change_markers.items():
            if text_value.startswith(candidate):
                marker = candidate
                color = candidate_color
                break

        paragraph = doc.add_paragraph(style=style)
        if marker is None:
            paragraph.add_run(text_value)
            return

        marker_run = paragraph.add_run(marker)
        marker_run.bold = True
        marker_run.font.color.rgb = color

        remainder = text_value[len(marker):]
        if remainder:
            body_run = paragraph.add_run(remainder)
            body_run.font.color.rgb = color
        return

    heading_match = re.match(r"^(#{1,4})\s+(.+)$", stripped)
    if heading_match:
        level = min(len(heading_match.group(1)), 4)
        doc.add_heading(heading_match.group(2).strip(), level=level)
        return

    bullet_match = re.match(r"^[-*]\s+(.+)$", stripped)
    if bullet_match:
        add_colored_paragraph(bullet_match.group(1).strip(), style="List Bullet")
        return

    numbered_match = re.match(r"^[0-9]+[.)]\s+(.+)$", stripped)
    if numbered_match:
        add_colored_paragraph(numbered_match.group(1).strip(), style="List Number")
        return

    if re.fullmatch(r"-{3,}", stripped):
        doc.add_paragraph("")
        return

    add_colored_paragraph(line)


def _append_markdown_content(doc, text):
    added_content = False
    for block_type, value in _iter_markdown_blocks(text):
        if block_type == "table":
            headers, rows = value
            _add_word_table(doc, headers, rows)
            added_content = True
            continue

        for line in value:
            _append_markdown_line(doc, line)
            added_content = True

    if not added_content:
        doc.add_paragraph("")


def _extract_gap_rows(section_text):
    rows = []
    for line in (section_text or "").splitlines():
        stripped = line.strip()
        if not stripped or stripped.startswith("|"):
            continue
        if re.match(r"^[-*]\s+", stripped):
            rows.append(re.sub(r"^[-*]\s+", "", stripped))
            continue
        if re.match(r"^[0-9]+\.\s+", stripped):
            rows.append(re.sub(r"^[0-9]+\.\s+", "", stripped))
    return rows


def _write_table_sheet(workbook, title, headers, rows):
    sheet = workbook.create_sheet(title)
    for column_index, header in enumerate(headers, start=1):
        sheet.cell(row=1, column=column_index, value=_sanitize_xml(header)).font = Font(bold=True)
    for row_index, row in enumerate(rows, start=2):
        for column_index, value in enumerate(row, start=1):
            sheet.cell(row=row_index, column=column_index, value=_sanitize_xml(value))
            sheet.cell(row=row_index, column=column_index).alignment = Alignment(wrap_text=True, vertical="top")
    sheet.freeze_panes = "A2"
    for column_index in range(1, max(1, len(headers)) + 1):
        sheet.column_dimensions[get_column_letter(column_index)].width = 28 if column_index == 1 else 42
    return sheet


def export_vv_traceability_to_xlsx_bytes(
    response_text,
    question=None,
    model_name=None,
    export_type="V&V Traceability Workbook",
):
    question_text, response_body, model_value, generated_at = _response_sections(question, response_text, model_name)
    requirements_section = _extract_markdown_section(response_body, ["REQUIREMENTS COVERAGE MATRIX"])
    design_section = _extract_markdown_section(response_body, ["DESIGN COVERAGE MATRIX"])
    gap_section = _extract_markdown_section(response_body, ["GAP ANALYSIS"])
    conclusion_section = _extract_markdown_section(response_body, ["COVERAGE CONCLUSION", "SUMMARY"])

    requirement_headers, requirement_rows = _parse_markdown_table(_extract_markdown_table(requirements_section))
    design_headers, design_rows = _parse_markdown_table(_extract_markdown_table(design_section))
    gap_rows = _extract_gap_rows(gap_section)

    if not requirement_rows and not design_rows:
        raise ValueError("No requirement or design coverage tables were found in the response.")

    workbook = Workbook()
    summary_sheet = workbook.active
    summary_sheet.title = "Summary"
    summary_sheet["A1"] = "Field"
    summary_sheet["B1"] = "Value"
    summary_sheet["A1"].font = Font(bold=True)
    summary_sheet["B1"].font = Font(bold=True)

    summary_rows = [
        ("Export Type", export_type),
        ("Generated", generated_at),
        ("Model", model_value),
        ("Question", question_text),
        ("Requirement Rows", len(requirement_rows)),
        ("Design Rows", len(design_rows)),
        ("Gap Items", len(gap_rows)),
    ]
    for row_index, (label, value) in enumerate(summary_rows, start=2):
        summary_sheet.cell(row=row_index, column=1, value=label)
        summary_sheet.cell(row=row_index, column=2, value=value)
        summary_sheet.cell(row=row_index, column=2).alignment = Alignment(wrap_text=True, vertical="top")
    summary_sheet.column_dimensions["A"].width = 22
    summary_sheet.column_dimensions["B"].width = 110

    if requirement_rows:
        _write_table_sheet(workbook, "Requirements Matrix", requirement_headers, requirement_rows)
    if design_rows:
        _write_table_sheet(workbook, "Design Matrix", design_headers, design_rows)

    gaps_sheet = workbook.create_sheet("Gap Analysis")
    gaps_sheet["A1"] = "Gap Item"
    gaps_sheet["A1"].font = Font(bold=True)
    for row_index, gap in enumerate(gap_rows or ["No explicit bullet gaps parsed from the response."], start=2):
        gaps_sheet.cell(row=row_index, column=1, value=gap)
        gaps_sheet.cell(row=row_index, column=1).alignment = Alignment(wrap_text=True, vertical="top")
    gaps_sheet.column_dimensions["A"].width = 120

    if conclusion_section:
        conclusion_sheet = workbook.create_sheet("Conclusion")
        conclusion_sheet["A1"] = "Coverage Conclusion"
        conclusion_sheet["A1"].font = Font(bold=True)
        for row_index, line in enumerate([line for line in conclusion_section.splitlines() if line.strip()], start=2):
            conclusion_sheet.cell(row=row_index, column=1, value=line.strip())
            conclusion_sheet.cell(row=row_index, column=1).alignment = Alignment(wrap_text=True, vertical="top")
        conclusion_sheet.column_dimensions["A"].width = 120

    raw_sheet = workbook.create_sheet("Raw Response")
    raw_sheet["A1"] = "Raw GPT Response"
    raw_sheet["A1"].font = Font(bold=True)
    raw_sheet["A2"] = response_body
    raw_sheet["A2"].alignment = Alignment(wrap_text=True, vertical="top")
    raw_sheet.column_dimensions["A"].width = 140

    buffer = BytesIO()
    workbook.save(buffer)
    return buffer.getvalue()


def save_vv_traceability_to_file(output_path, response_text, question=None, model_name=None):
    extension = os.path.splitext(output_path)[1].lower()
    if extension != ".xlsx":
        raise ValueError("V&V traceability export currently supports only XLSX output.")
    payload = export_vv_traceability_to_xlsx_bytes(response_text, question=question, model_name=model_name)
    with open(output_path, "wb") as file_handle:
        file_handle.write(payload)


def _conversation_sections(history, model_name):
    lines = []
    turns = []
    for index, message in enumerate(history or [], start=1):
        role = (message or {}).get("role", "assistant")
        content = _normalize_text((message or {}).get("content", ""))
        if not content:
            continue
        speaker = "You" if role == "user" else "GPT"
        lines.append(f"{speaker}:\n{content}")
        turns.append({
            "index": index,
            "speaker": speaker,
            "role": role,
            "content": content,
        })

    generated_at = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    transcript = "\n\n".join(lines).strip()
    return turns, transcript, model_name or "", generated_at


def _is_excel_stats_text(text):
    """Return True if the text contains an Excel stats/grouped summary report."""
    return bool(re.search(r'EXCEL (GROUPED SUMMARY|STATISTICS) REPORT', text or ''))


def _parse_fixed_width_stats_table(text):
    """Parse the fixed-width grouped/stats table embedded in an Excel stats report.

    Returns (headers, data_rows, total_row). headers/total_row may be None.
    The format uses 2+ spaces as column delimiters and ─ lines as separators.
    """
    lines = text.splitlines()
    header_row = None
    data_rows = []
    total_row = None
    found_total = False

    for line in lines:
        stripped = line.strip()
        if not stripped:
            continue
        # Skip pure separator lines (─ ═ = with optional spaces)
        if re.search(r'[\u2500\u2550=]', stripped) and re.match(r'^[\u2500\u2550=\s]+$', stripped):
            continue
        parts = [p.strip() for p in re.split(r'  +', line) if p.strip()]
        if not parts:
            continue
        if found_total:
            continue
        if header_row is None:
            # Detect grouped stats header ("Group Value") or column stats header ("Column")
            if 'Group Value' in line or (parts[0] == 'Column' and len(parts) >= 4):
                header_row = parts
            continue
        if parts[0].upper().startswith('TOTAL'):
            total_row = parts
            found_total = True
            continue
        data_rows.append(parts)

    return header_row, data_rows, total_row


def _add_styled_stats_table(doc, headers, data_rows, total_row=None):
    """Add a styled Word table for Excel stats/grouped data.

    Header row : teal background (#00695c), white bold text.
    Data rows  : alternating white / light teal (#e8f5f1).
    Total row  : grey background (#e0e0e0), bold text.
    """
    num_cols = len(headers)
    if num_cols == 0:
        return

    all_rows = list(data_rows or [])
    if total_row:
        all_rows.append(total_row)

    table = doc.add_table(rows=1 + len(all_rows), cols=num_cols)
    table.style = 'Table Grid'
    table.alignment = WD_TABLE_ALIGNMENT.LEFT
    table.autofit = True
    _set_table_borders(table)

    HEADER_BG  = '00695c'
    ALT_ROW_BG = 'e8f5f1'
    TOTAL_BG   = 'e0e0e0'

    def _shade_cell(cell, hex_color):
        tcPr = cell._tc.get_or_add_tcPr()
        shd = OxmlElement('w:shd')
        shd.set(qn('w:val'), 'clear')
        shd.set(qn('w:color'), 'auto')
        shd.set(qn('w:fill'), hex_color)
        tcPr.append(shd)

    # Header row
    hdr_cells = table.rows[0].cells
    for i, hdr in enumerate(headers):
        hdr_cells[i].text = hdr
        _shade_cell(hdr_cells[i], HEADER_BG)
        for para in hdr_cells[i].paragraphs:
            for run in para.runs:
                run.bold = True
                run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
                run.font.size = Pt(9)

    # Data + total rows
    for r_idx, row_data in enumerate(all_rows):
        row_cells = table.rows[1 + r_idx].cells
        is_total = bool(row_data and row_data[0].upper().startswith('TOTAL'))
        bg = TOTAL_BG if is_total else (ALT_ROW_BG if r_idx % 2 == 1 else None)
        for c_idx in range(num_cols):
            val = row_data[c_idx] if c_idx < len(row_data) else ''
            row_cells[c_idx].text = val
            if bg:
                _shade_cell(row_cells[c_idx], bg)
            for para in row_cells[c_idx].paragraphs:
                for run in para.runs:
                    run.font.size = Pt(9)
                    if is_total:
                        run.bold = True


def _render_excel_stats_to_doc(doc, text):
    """Render an Excel stats/grouped report text into a Word document with a proper table."""
    GPT_MARKER = '[GPT Interpretation]'
    gpt_idx = text.find(GPT_MARKER)
    stats_part = text[:gpt_idx].strip() if gpt_idx >= 0 else text
    gpt_part   = text[gpt_idx + len(GPT_MARKER):].strip() if gpt_idx >= 0 else None

    # Write brief preamble lines (report title, file name, etc.) up to first separator
    for line in stats_part.splitlines():
        ps = line.strip()
        if not ps:
            continue
        # Stop at first separator / divider line
        if re.search(r'[\u2500\u2550=]', ps) and re.match(r'^[\u2500\u2550=\s]+$', ps):
            break
        # Skip [tag] lines such as "[Grouped stats — filename]"
        if re.match(r'^\[.*\]$', ps):
            continue
        doc.add_paragraph(ps)

    # Parse and render the fixed-width table as a styled Word table
    headers, data_rows, total_row = _parse_fixed_width_stats_table(stats_part)
    if headers:
        _add_styled_stats_table(doc, headers, data_rows, total_row)
    else:
        # Fallback: render as plain text
        _append_markdown_content(doc, stats_part)

    # If GPT answered a follow-up question, append it as markdown
    if gpt_part:
        doc.add_heading('GPT Interpretation', level=2)
        _append_markdown_content(doc, gpt_part)


def export_response_to_docx_bytes(response_text, question=None, model_name=None):
    question_text, response_body, model_value, generated_at = _response_sections(question, response_text, model_name)

    doc = Document()
    doc.add_heading("GPT Response Export", level=0)
    meta = doc.add_paragraph()
    meta.add_run("Generated: ").bold = True
    meta.add_run(generated_at)
    if model_value:
        meta.add_run("\nModel: ").bold = True
        meta.add_run(model_value)

    if question_text:
        doc.add_heading("Question", level=1)
        doc.add_paragraph(question_text)

    doc.add_heading("Response", level=1)
    if _is_excel_stats_text(response_body):
        _render_excel_stats_to_doc(doc, response_body)
    else:
        _append_markdown_content(doc, response_body)

    buffer = BytesIO()
    doc.save(buffer)
    return buffer.getvalue()


def export_drawing_diff_report_to_docx_bytes(response_text, question=None, model_name=None):
    question_text, response_body, model_value, generated_at = _response_sections(question, response_text, model_name)
    if not is_drawing_diff_response(response_body):
        raise ValueError("No drawing difference report structure was found in the response.")

    summary_section = _extract_structured_section(response_body, ["VERIFICATION SUMMARY"])
    coverage_section = _extract_structured_section(response_body, ["DRAWING COVERAGE"])
    differences_section = _extract_structured_section(response_body, ["KEY DRAWING DIFFERENCES"])
    change_log_section = _extract_structured_section(response_body, ["DETAILED CHANGE LOG"])
    follow_up_section = _extract_structured_section(response_body, ["FOLLOW-UP ACTIONS"])

    coverage_headers, coverage_rows = _parse_markdown_table(_extract_markdown_table(coverage_section))
    difference_headers, difference_rows = _parse_markdown_table(_extract_markdown_table(differences_section))

    doc = Document()
    doc.add_heading("Drawing Difference Report", level=0)
    meta = doc.add_paragraph()
    meta.add_run("Generated: ").bold = True
    meta.add_run(generated_at)
    if model_value:
        meta.add_run("\nModel: ").bold = True
        meta.add_run(model_value)
    if question_text:
        meta.add_run("\nRequest: ").bold = True
        meta.add_run(question_text)

    doc.add_heading("Verification Summary", level=1)
    _append_markdown_content(doc, summary_section or "No verification summary was parsed.")

    doc.add_heading("Drawing Coverage", level=1)
    if coverage_rows:
        _add_word_table(doc, coverage_headers, coverage_rows)
    else:
        _append_markdown_content(doc, coverage_section or "No drawing coverage table was parsed.")

    doc.add_heading("Key Drawing Differences", level=1)
    if difference_rows:
        _add_word_table(doc, difference_headers, difference_rows)
    else:
        _append_markdown_content(doc, differences_section or "No key differences table was parsed.")

    doc.add_heading("Detailed Change Log", level=1)
    _append_markdown_content(doc, change_log_section or "No detailed change log was parsed.")

    doc.add_heading("Follow-Up Actions", level=1)
    _append_markdown_content(doc, follow_up_section or "No follow-up actions were parsed.")

    buffer = BytesIO()
    doc.save(buffer)
    return buffer.getvalue()


def export_response_to_xlsx_bytes(response_text, question=None, model_name=None):
    question_text, response_body, model_value, generated_at = _response_sections(question, response_text, model_name)

    workbook = Workbook()
    summary_sheet = workbook.active
    summary_sheet.title = "Summary"
    summary_sheet["A1"] = "Field"
    summary_sheet["B1"] = "Value"
    summary_sheet["A1"].font = Font(bold=True)
    summary_sheet["B1"].font = Font(bold=True)

    rows = [
        ("Generated", generated_at),
        ("Model", model_value),
        ("Question", question_text),
    ]
    for row_index, (label, value) in enumerate(rows, start=2):
        summary_sheet.cell(row=row_index, column=1, value=label)
        summary_sheet.cell(row=row_index, column=2, value=value)
        summary_sheet.cell(row=row_index, column=2).alignment = Alignment(wrap_text=True, vertical="top")

    summary_sheet.column_dimensions["A"].width = 18
    summary_sheet.column_dimensions["B"].width = 120

    response_sheet = workbook.create_sheet("Response")
    response_sheet["A1"] = "Paragraph"
    response_sheet["B1"] = "Content"
    response_sheet["A1"].font = Font(bold=True)
    response_sheet["B1"].font = Font(bold=True)

    paragraphs = response_body.split("\n") if response_body else [""]
    for index, paragraph in enumerate(paragraphs, start=2):
        response_sheet.cell(row=index, column=1, value=index - 1)
        response_sheet.cell(row=index, column=2, value=paragraph)
        response_sheet.cell(row=index, column=2).alignment = Alignment(wrap_text=True, vertical="top")

    response_sheet.freeze_panes = "A2"
    response_sheet.column_dimensions["A"].width = 12
    response_sheet.column_dimensions["B"].width = 120

    for sheet in workbook.worksheets:
        for column_index in range(1, sheet.max_column + 1):
            letter = get_column_letter(column_index)
            if not sheet.column_dimensions[letter].width:
                sheet.column_dimensions[letter].width = 20

    buffer = BytesIO()
    workbook.save(buffer)
    return buffer.getvalue()


def export_response_to_pptx_bytes(response_text, question=None, model_name=None):
    question_text, response_body, model_value, generated_at = _response_sections(question, response_text, model_name)

    presentation = Presentation()

    title_slide = presentation.slides.add_slide(presentation.slide_layouts[1])
    title_slide.shapes.title.text = "GPT Response Export"
    title_placeholder = title_slide.placeholders[1]
    subtitle_lines = [f"Generated: {generated_at}"]
    if model_value:
        subtitle_lines.append(f"Model: {model_value}")
    if question_text:
        subtitle_lines.append(f"Question: {question_text[:180]}")
    title_placeholder.text = "\n".join(subtitle_lines)

    paragraphs = response_body.split("\n") if response_body else [""]
    chunk = []
    chunk_chars = 0
    max_chars = 1400
    max_lines = 12

    def add_content_slide(lines):
        slide = presentation.slides.add_slide(presentation.slide_layouts[1])
        slide.shapes.title.text = "GPT Response"
        slide.placeholders[1].text = "\n".join(lines) if lines else ""

    for paragraph in paragraphs:
        value = paragraph if paragraph else " "
        projected_chars = chunk_chars + len(value)
        if chunk and (len(chunk) >= max_lines or projected_chars > max_chars):
            add_content_slide(chunk)
            chunk = []
            chunk_chars = 0
        chunk.append(value)
        chunk_chars += len(value)

    if chunk or len(presentation.slides) == 1:
        add_content_slide(chunk)

    buffer = BytesIO()
    presentation.save(buffer)
    return buffer.getvalue()


def save_response_to_file(output_path, response_text, question=None, model_name=None):
    extension = os.path.splitext(output_path)[1].lower()
    if extension == ".docx":
        payload = export_response_to_docx_bytes(response_text, question=question, model_name=model_name)
        with open(output_path, "wb") as file_handle:
            file_handle.write(payload)
        return

    if extension == ".xlsx":
        payload = export_response_to_xlsx_bytes(response_text, question=question, model_name=model_name)
        with open(output_path, "wb") as file_handle:
            file_handle.write(payload)
        return

    if extension == ".pptx":
        payload = export_response_to_pptx_bytes(response_text, question=question, model_name=model_name)
        with open(output_path, "wb") as file_handle:
            file_handle.write(payload)
        return

    if extension == ".txt":
        _, response_body, model_value, generated_at = _response_sections(question, response_text, model_name)
        with open(output_path, "w", encoding="utf-8") as file_handle:
            file_handle.write("GPT Response Export\n")
            file_handle.write(f"Generated: {generated_at}\n")
            if model_value:
                file_handle.write(f"Model: {model_value}\n")
            if question:
                file_handle.write(f"\nQuestion:\n{question.strip()}\n")
            file_handle.write(f"\nResponse:\n{response_body}\n")
        return

    raise ValueError(f"Unsupported export format: {extension}")


def save_drawing_diff_report_to_file(output_path, response_text, question=None, model_name=None):
    extension = os.path.splitext(output_path)[1].lower()
    if extension != ".docx":
        raise ValueError("Drawing diff report export currently supports only DOCX output.")
    payload = export_drawing_diff_report_to_docx_bytes(response_text, question=question, model_name=model_name)
    with open(output_path, "wb") as file_handle:
        file_handle.write(payload)


def export_conversation_to_docx_bytes(history, model_name=None):
    turns, transcript, model_value, generated_at = _conversation_sections(history, model_name)

    doc = Document()
    doc.add_heading("GPT Conversation Export", level=0)
    meta = doc.add_paragraph()
    meta.add_run("Generated: ").bold = True
    meta.add_run(generated_at)
    if model_value:
        meta.add_run("\nModel: ").bold = True
        meta.add_run(model_value)
    meta.add_run("\nRemembered turns: ").bold = True
    meta.add_run(str(sum(1 for turn in turns if turn["role"] == "user")))

    doc.add_heading("Conversation", level=1)
    if not turns:
        doc.add_paragraph("No remembered conversation to export.")
    else:
        for turn in turns:
            paragraph = doc.add_paragraph()
            paragraph.add_run(f"{turn['speaker']}:").bold = True
            _append_markdown_content(doc, turn["content"])
            doc.add_paragraph("")

    buffer = BytesIO()
    doc.save(buffer)
    return buffer.getvalue()


def export_conversation_to_xlsx_bytes(history, model_name=None):
    turns, transcript, model_value, generated_at = _conversation_sections(history, model_name)

    workbook = Workbook()
    summary_sheet = workbook.active
    summary_sheet.title = "Summary"
    summary_sheet["A1"] = "Field"
    summary_sheet["B1"] = "Value"
    summary_sheet["A1"].font = Font(bold=True)
    summary_sheet["B1"].font = Font(bold=True)

    rows = [
        ("Generated", generated_at),
        ("Model", model_value),
        ("Remembered Turns", sum(1 for turn in turns if turn["role"] == "user")),
        ("Remembered Messages", len(turns)),
    ]
    for row_index, (label, value) in enumerate(rows, start=2):
        summary_sheet.cell(row=row_index, column=1, value=label)
        summary_sheet.cell(row=row_index, column=2, value=value)
        summary_sheet.cell(row=row_index, column=2).alignment = Alignment(wrap_text=True, vertical="top")

    summary_sheet.column_dimensions["A"].width = 22
    summary_sheet.column_dimensions["B"].width = 80

    conversation_sheet = workbook.create_sheet("Conversation")
    headers = ["Message", "Speaker", "Role", "Content"]
    for column_index, header in enumerate(headers, start=1):
        conversation_sheet.cell(row=1, column=column_index, value=header).font = Font(bold=True)

    if turns:
        for row_index, turn in enumerate(turns, start=2):
            conversation_sheet.cell(row=row_index, column=1, value=turn["index"])
            conversation_sheet.cell(row=row_index, column=2, value=turn["speaker"])
            conversation_sheet.cell(row=row_index, column=3, value=turn["role"])
            conversation_sheet.cell(row=row_index, column=4, value=turn["content"])
            conversation_sheet.cell(row=row_index, column=4).alignment = Alignment(wrap_text=True, vertical="top")
    else:
        conversation_sheet.cell(row=2, column=4, value="No remembered conversation to export.")

    conversation_sheet.freeze_panes = "A2"
    conversation_sheet.column_dimensions["A"].width = 12
    conversation_sheet.column_dimensions["B"].width = 16
    conversation_sheet.column_dimensions["C"].width = 14
    conversation_sheet.column_dimensions["D"].width = 120

    buffer = BytesIO()
    workbook.save(buffer)
    return buffer.getvalue()


def export_conversation_to_pptx_bytes(history, model_name=None):
    turns, transcript, model_value, generated_at = _conversation_sections(history, model_name)

    presentation = Presentation()

    title_slide = presentation.slides.add_slide(presentation.slide_layouts[1])
    title_slide.shapes.title.text = "GPT Conversation Export"
    subtitle_lines = [f"Generated: {generated_at}"]
    if model_value:
        subtitle_lines.append(f"Model: {model_value}")
    subtitle_lines.append(f"Remembered turns: {sum(1 for turn in turns if turn['role'] == 'user')}")
    title_slide.placeholders[1].text = "\n".join(subtitle_lines)

    lines = transcript.split("\n") if transcript else ["No remembered conversation to export."]
    chunk = []
    chunk_chars = 0
    max_chars = 1400
    max_lines = 12

    def add_content_slide(slide_lines):
        slide = presentation.slides.add_slide(presentation.slide_layouts[1])
        slide.shapes.title.text = "Conversation"
        slide.placeholders[1].text = "\n".join(slide_lines) if slide_lines else ""

    for line in lines:
        value = line if line else " "
        projected_chars = chunk_chars + len(value)
        if chunk and (len(chunk) >= max_lines or projected_chars > max_chars):
            add_content_slide(chunk)
            chunk = []
            chunk_chars = 0
        chunk.append(value)
        chunk_chars += len(value)

    if chunk or len(presentation.slides) == 1:
        add_content_slide(chunk)

    buffer = BytesIO()
    presentation.save(buffer)
    return buffer.getvalue()


def save_conversation_to_file(output_path, history, model_name=None):
    extension = os.path.splitext(output_path)[1].lower()
    if extension == ".docx":
        payload = export_conversation_to_docx_bytes(history, model_name=model_name)
        with open(output_path, "wb") as file_handle:
            file_handle.write(payload)
        return

    if extension == ".xlsx":
        payload = export_conversation_to_xlsx_bytes(history, model_name=model_name)
        with open(output_path, "wb") as file_handle:
            file_handle.write(payload)
        return

    if extension == ".pptx":
        payload = export_conversation_to_pptx_bytes(history, model_name=model_name)
        with open(output_path, "wb") as file_handle:
            file_handle.write(payload)
        return

    if extension == ".txt":
        turns, transcript, model_value, generated_at = _conversation_sections(history, model_name)
        with open(output_path, "w", encoding="utf-8") as file_handle:
            file_handle.write("GPT Conversation Export\n")
            file_handle.write(f"Generated: {generated_at}\n")
            if model_value:
                file_handle.write(f"Model: {model_value}\n")
            file_handle.write(f"Remembered Turns: {sum(1 for turn in turns if turn['role'] == 'user')}\n")
            file_handle.write("\nConversation:\n")
            file_handle.write(f"{transcript or 'No remembered conversation to export.'}\n")
        return

    raise ValueError(f"Unsupported export format: {extension}")
