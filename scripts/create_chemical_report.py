#!/usr/bin/env python3
"""Generate bilingual chemical composition analysis report as a Word document (no seal)."""

from pathlib import Path

from docx import Document
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt


def set_run_font(run, name="Times New Roman", size=10.5, bold=False, east_asia="宋体"):
    run.font.name = name
    run.font.size = Pt(size)
    run.bold = bold
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.get_or_add_rFonts()
    rFonts.set(qn("w:ascii"), name)
    rFonts.set(qn("w:hAnsi"), name)
    rFonts.set(qn("w:eastAsia"), east_asia)


def set_table_borders(table, sz="8", color="000000"):
    tbl = table._tbl
    tblPr = tbl.tblPr
    if tblPr is None:
        tblPr = OxmlElement("w:tblPr")
        tbl.insert(0, tblPr)
    borders = tblPr.find(qn("w:tblBorders"))
    if borders is None:
        borders = OxmlElement("w:tblBorders")
        tblPr.append(borders)
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        element = borders.find(qn(f"w:{edge}"))
        if element is None:
            element = OxmlElement(f"w:{edge}")
            borders.append(element)
        element.set(qn("w:val"), "single")
        element.set(qn("w:sz"), sz)
        element.set(qn("w:space"), "0")
        element.set(qn("w:color"), color)


def set_fixed_layout(table):
    tbl = table._tbl
    tblPr = tbl.tblPr
    layout = tblPr.find(qn("w:tblLayout"))
    if layout is None:
        layout = OxmlElement("w:tblLayout")
        tblPr.append(layout)
    layout.set(qn("w:type"), "fixed")


def clear_paragraph(paragraph):
    p = paragraph._p
    for child in list(p):
        if child.tag != qn("w:pPr"):
            p.remove(child)


def para_style(p, align=WD_ALIGN_PARAGRAPH.LEFT, before=0, after=0):
    p.alignment = align
    p.paragraph_format.space_before = Pt(before)
    p.paragraph_format.space_after = Pt(after)
    p.paragraph_format.line_spacing = 1.0
    p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE


def set_cell_parts(cell, parts, *, align=WD_ALIGN_PARAGRAPH.LEFT, size=9, before=1, after=1):
    """parts: list of (text, bold) or (text, bold, size_override)."""
    clear_paragraph(cell.paragraphs[0])
    p = cell.paragraphs[0]
    para_style(p, align=align, before=before, after=after)
    for part in parts:
        if len(part) == 3:
            text, bold, sz = part
        else:
            text, bold = part
            sz = size
        run = p.add_run(text)
        set_run_font(run, size=sz, bold=bold)
    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER


def set_cell_text(cell, text, *, size=10, bold=False, align=WD_ALIGN_PARAGRAPH.CENTER):
    set_cell_parts(cell, [(text, bold, size)], align=align, size=size)


def set_row_height(row, cm, rule="atLeast"):
    tr = row._tr
    trPr = tr.get_or_add_trPr()
    existing = trPr.find(qn("w:trHeight"))
    if existing is not None:
        trPr.remove(existing)
    trHeight = OxmlElement("w:trHeight")
    trHeight.set(qn("w:val"), str(int(cm * 567)))
    trHeight.set(qn("w:hRule"), rule)
    trPr.append(trHeight)


def merge_row_cells(row, start, end):
    cell = row.cells[start]
    for i in range(start + 1, end + 1):
        cell.merge(row.cells[i])
    return cell


def set_col_widths(table, widths_cm):
    """Set preferred widths on first row cells (fixed layout)."""
    for i, w in enumerate(widths_cm):
        for row in table.rows:
            row.cells[i].width = Cm(w)


def create_report(output_path: Path):
    doc = Document()

    section = doc.sections[0]
    section.page_width = Cm(21.0)
    section.page_height = Cm(29.7)
    section.left_margin = Cm(1.4)
    section.right_margin = Cm(1.4)
    section.top_margin = Cm(1.6)
    section.bottom_margin = Cm(1.4)

    # Report No. top-right
    p_no = doc.add_paragraph()
    para_style(p_no, align=WD_ALIGN_PARAGRAPH.RIGHT, after=4)
    run = p_no.add_run("JS2022062402A02")
    set_run_font(run, size=11)

    # English title
    p_en = doc.add_paragraph()
    para_style(p_en, align=WD_ALIGN_PARAGRAPH.CENTER, after=0)
    run = p_en.add_run("Analysis report of chemical composition")
    set_run_font(run, size=16, bold=True)

    # Chinese title
    p_zh = doc.add_paragraph()
    para_style(p_zh, align=WD_ALIGN_PARAGRAPH.CENTER, after=8)
    run = p_zh.add_run("化学成分分析报告")
    set_run_font(run, size=16, bold=True)

    # ============================================================
    # Unified main table: 10 columns (metadata uses merged groups of ~3.3)
    # Layout matches the scanned form: metadata 3 cols, results 10 cols,
    # conclusion/remarks full width, signatures 3 cols — one continuous border.
    # ============================================================
    # Total usable width ≈ 18.2 cm
    # Metadata: cols 0-2 | 3-5 | 6-9  (approx thirds)
    # Results: 10 equal columns

    n_cols = 10
    table = doc.add_table(rows=14, cols=n_cols)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(table, sz="8")
    set_fixed_layout(table)

    col_w = [1.82] * 10
    set_col_widths(table, col_w)

    # --- Row 0: metadata line 1 ---
    r = table.rows[0]
    set_row_height(r, 1.0)
    c0 = merge_row_cells(r, 0, 2)
    c1 = merge_row_cells(r, 3, 5)
    c2 = merge_row_cells(r, 6, 9)
    set_cell_parts(
        c0,
        [("委托单位(Client commission)：", False), ("东营工美机械", False)],
        size=9,
    )
    set_cell_parts(c1, [("炉号(Heat No.)：", False), ("021118", False)], size=9)
    set_cell_parts(
        c2,
        [("样品编号(Sample No.)：", False), ("2022J12061A01", False)],
        size=9,
    )

    # --- Row 1: metadata line 2 ---
    r = table.rows[1]
    set_row_height(r, 1.0)
    c0 = merge_row_cells(r, 0, 2)
    c1 = merge_row_cells(r, 3, 5)
    c2 = merge_row_cells(r, 6, 9)
    set_cell_parts(
        c0,
        [("送样名称(Sample name)：", False), ("45#圆钢", False)],
        size=9,
    )
    set_cell_parts(c1, [("牌号(Grade)：", False), ("—", False)], size=9)
    set_cell_parts(
        c2,
        [("仪器设备名称(Instrument name)：", False), ("ARL 直读仪", False)],
        size=9,
    )

    # --- Row 2: metadata line 3 ---
    r = table.rows[2]
    set_row_height(r, 1.0)
    c0 = merge_row_cells(r, 0, 2)
    c1 = merge_row_cells(r, 3, 5)
    c2 = merge_row_cells(r, 6, 9)
    set_cell_parts(
        c0,
        [("实验日期(Date requested)：", False), ("2022年06月24日", False)],
        size=9,
    )
    set_cell_parts(
        c1,
        [("环境温度(Ambient temperature)：", False), ("25℃", False)],
        size=9,
    )
    set_cell_parts(
        c2,
        [("环境湿度(Environment Humidity)：", False), ("45%", False)],
        size=9,
    )

    # --- Row 3: analysis header ---
    r = table.rows[3]
    set_row_height(r, 0.85)
    hdr = merge_row_cells(r, 0, 9)
    set_cell_text(
        hdr,
        "分析结果%(Analysis results)",
        size=11,
        bold=True,
        align=WD_ALIGN_PARAGRAPH.CENTER,
    )

    # --- Row 4-5: first element block ---
    symbols1 = ["C", "Si", "Mn", "P", "S", "Cr", "Mo", "Ni", "Ti", "Al"]
    values1 = ["0.45", "0.25", "0.53", "0.012", "0.008", "0.18", "0.030", "0.05", "0.006", "0.01"]
    r = table.rows[4]
    set_row_height(r, 0.65)
    for i, s in enumerate(symbols1):
        set_cell_text(r.cells[i], s, size=10, bold=True)

    r = table.rows[5]
    set_row_height(r, 0.65)
    for i, v in enumerate(values1):
        set_cell_text(r.cells[i], v, size=10)

    # --- Row 6-7: second element block ---
    symbols2 = ["Cu", "V", "Sn", "W", "Nb", "B", "Pb", "Zn", "Sb", ""]
    values2 = ["0.11", "0.001", "0.022", "0.001", "0.003", "0.001", "0.001", "0.002", "0.002", ""]
    r = table.rows[6]
    set_row_height(r, 0.65)
    for i, s in enumerate(symbols2):
        set_cell_text(r.cells[i], s, size=10, bold=True)

    r = table.rows[7]
    set_row_height(r, 0.65)
    for i, v in enumerate(values2):
        set_cell_text(r.cells[i], v, size=10)

    # --- Row 8-10: gas content H / O / N ---
    # Typical form: symbol row, unit row, value row
    symbols3 = ["H", "O", "N", "", "", "", "", "", "", ""]
    units3 = ["(ppm)", "(ppm)", "(ppm)", "", "", "", "", "", "", ""]
    values3 = ["7", "17", "0.008", "", "", "", "", "", "", ""]

    r = table.rows[8]
    set_row_height(r, 0.55)
    for i, s in enumerate(symbols3):
        set_cell_text(r.cells[i], s, size=10, bold=True)

    r = table.rows[9]
    set_row_height(r, 0.45)
    for i, u in enumerate(units3):
        set_cell_text(r.cells[i], u, size=8)

    r = table.rows[10]
    set_row_height(r, 0.65)
    for i, v in enumerate(values3):
        set_cell_text(r.cells[i], v, size=10)

    # --- Row 11: Conclusion ---
    r = table.rows[11]
    set_row_height(r, 0.95)
    cell = merge_row_cells(r, 0, 9)
    set_cell_parts(
        cell,
        [("结论(Conclusion)：", False), ("合格", True)],
        size=10,
        before=4,
        after=4,
    )

    # --- Row 12: Remarks ---
    r = table.rows[12]
    set_row_height(r, 1.25)
    cell = merge_row_cells(r, 0, 9)
    # Two paragraphs for remarks (Chinese + English note as on form)
    clear_paragraph(cell.paragraphs[0])
    p1 = cell.paragraphs[0]
    para_style(p1, before=2, after=0)
    for text, bold in [
        ("备注(Remarks)：", False),
        ("仅对送样负责。", False),
    ]:
        run = p1.add_run(text)
        set_run_font(run, size=9, bold=bold)
    p2 = cell.add_paragraph()
    para_style(p2, before=0, after=2)
    run = p2.add_run("(Responsible only for the sample)")
    set_run_font(run, size=8, bold=False)
    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER

    # --- Row 13: Signatures (NO red seal) ---
    r = table.rows[13]
    set_row_height(r, 1.7)
    s0 = merge_row_cells(r, 0, 2)
    s1 = merge_row_cells(r, 3, 5)
    s2 = merge_row_cells(r, 6, 9)
    # Leave tester / reviewer blank for handwritten signatures as on original
    set_cell_parts(s0, [("检测人(Tested by)：", False)], size=10, before=6, after=6)
    set_cell_parts(s1, [("校对(Reviewed by)：", False)], size=10, before=6, after=6)
    set_cell_parts(
        s2,
        [("审核人(Approved by)：", False), ("李林", False)],
        size=10,
        before=6,
        after=6,
    )

    output_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(output_path))
    print(f"Saved: {output_path}")
    return output_path


if __name__ == "__main__":
    out = Path("/workspace/documents/JS2022062402A02_化学成分分析报告.docx")
    create_report(out)
    create_report(Path("/opt/cursor/artifacts/JS2022062402A02_化学成分分析报告.docx"))
