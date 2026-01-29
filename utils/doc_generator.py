from docx import Document
import os
from datetime import datetime
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from matplotlib.pyplot import table
from docx.enum.section import WD_SECTION
from docx.enum.section import WD_ORIENTATION
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT

def replace_placeholder(doc, mapping):
    for p in doc.paragraphs:
        for key, val in mapping.items():
            if key in p.text:
                for run in p.runs:
                    run.text = run.text.replace(key, val)


def generate_docx(template_path, output_path, data):
    doc = Document(template_path)
    replace_placeholder(doc, data)
    doc.save(output_path)

def format_tanggal_id(date_str):
    bulan = {
        1: 'Januari', 2: 'Februari', 3: 'Maret',
        4: 'April', 5: 'Mei', 6: 'Juni',
        7: 'Juli', 8: 'Agustus', 9: 'September',
        10: 'Oktober', 11: 'November', 12: 'Desember'
    }

    dt = datetime.strptime(date_str, '%Y-%m-%d')
    return f"{dt.day} {bulan[dt.month]} {dt.year}"

COLOR_HEADER = "F4B183"
COLOR_TOTAL  = "F7C89D"
COLOR_ROWALT = "FAF7F2"
COLOR_WHITE  = "FFFFFF"

BORDER_SZ = "6"
BORDER_COLOR = "000000"

def _set_cell_shading(cell, fill_hex: str):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = tcPr.find(qn("w:shd"))
    if shd is None:
        shd = OxmlElement("w:shd")
        tcPr.append(shd)
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), fill_hex)

def _set_cell_borders(cell, top=True, left=True, bottom=True, right=True,
                      sz=BORDER_SZ, color=BORDER_COLOR):
    tcPr = cell._tc.get_or_add_tcPr()
    tcBorders = tcPr.find(qn("w:tcBorders"))
    if tcBorders is None:
        tcBorders = OxmlElement("w:tcBorders")
        tcPr.append(tcBorders)

    def _edge(tag, enabled):
        el = tcBorders.find(qn(f"w:{tag}"))
        if el is None:
            el = OxmlElement(f"w:{tag}")
            tcBorders.append(el)
        if enabled:
            el.set(qn("w:val"), "single")
            el.set(qn("w:sz"), str(sz))
            el.set(qn("w:color"), color)
            el.set(qn("w:space"), "0")
        else:
            el.set(qn("w:val"), "nil")

    _edge("top", top)
    _edge("left", left)
    _edge("bottom", bottom)
    _edge("right", right)

def _set_cell_text(cell, text, bold=False, center=True, font_size=10):
    cell.text = ""
    p = cell.paragraphs[0]
    run = p.add_run(text if text is not None else "")
    run.bold = bold
    run.font.size = Pt(font_size)
    if center:
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    else:
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER

def _set_cell_width(cell, inches: float):
    tcPr = cell._tc.get_or_add_tcPr()
    tcW = tcPr.find(qn("w:tcW"))
    if tcW is None:
        tcW = OxmlElement("w:tcW")
        tcPr.append(tcW)
    tcW.set(qn("w:type"), "dxa")
    tcW.set(qn("w:w"), str(int(inches * 1440)))

def _set_vertical_text(cell):
    """
    Mirip CSS: writing-mode: vertical-lr;
    Di Word XML, pakai w:textDirection. Yang paling mendekati: tbRl
    """
    tcPr = cell._tc.get_or_add_tcPr()
    textDirection = tcPr.find(qn("w:textDirection"))
    if textDirection is None:
        textDirection = OxmlElement("w:textDirection")
        tcPr.append(textDirection)
    textDirection.set(qn("w:val"), "tbRl")


def insert_all_tenor_table(doc, rows, max_tenor=12):
    groups = [(1, 3), (4, 6), (7, 9), (10, 12)]

    for start, end in groups:
        if max_tenor < start:
            continue

        end_eff = min(end, max_tenor)
        n_tenor = (end_eff - start + 1)

        cols = 1 + (n_tenor * 2) + 1
        table = doc.add_table(rows=2, cols=cols)
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        table.autofit = False

        _set_cell_width(table.cell(0, 0), 2.0)
        _set_cell_width(table.cell(0, cols - 1), 2.2)
        mid_w = 6.8 / (n_tenor * 2)
        for c in range(1, cols - 1):
            _set_cell_width(table.cell(0, c), mid_w)

        hdr1 = table.rows[0].cells
        hdr2 = table.rows[1].cells

        _set_cell_text(hdr1[0], "Nomor Kontrak", bold=True, center=True, font_size=10)
        _set_cell_shading(hdr1[0], COLOR_HEADER)
        hdr1[0].merge(hdr2[0])

        col = 1
        for i in range(start, end_eff + 1):
            _set_cell_text(hdr1[col], f"Cicilan ke {i}", bold=True, center=True, font_size=10)
            _set_cell_shading(hdr1[col], COLOR_HEADER)
            hdr1[col].merge(hdr1[col + 1])
            col += 2

        _set_cell_text(hdr1[col], "Total nominal\npengembalian", bold=True, center=True, font_size=10)
        _set_cell_shading(hdr1[col], COLOR_HEADER)
        hdr1[col].merge(hdr2[col])

        col = 1
        for _ in range(start, end_eff + 1):
            _set_cell_text(hdr2[col], "Tanggal Jatuh Tempo", bold=True, center=True, font_size=9)
            _set_cell_shading(hdr2[col], COLOR_HEADER)
            _set_cell_text(hdr2[col + 1], "Nominal", bold=True, center=True, font_size=9)
            _set_cell_shading(hdr2[col + 1], COLOR_HEADER)
            col += 2

        for r in range(2):
            for c in range(cols):
                _set_cell_borders(table.cell(r, c))

        for ridx, r in enumerate(rows):
            data_cells = table.add_row().cells

            row_fill = COLOR_WHITE if (ridx % 2 == 0) else COLOR_ROWALT

            _set_cell_text(data_cells[0], r.get("nomor_kontrak", ""), center=False, font_size=9)
            _set_cell_shading(data_cells[0], row_fill)

            col = 1
            c_list = r.get("c", [])
            for idx in range(start - 1, end_eff):
                if idx < len(c_list):
                    tgl = c_list[idx].get("tgl", "-")
                    nom = c_list[idx].get("nom", "-")
                else:
                    tgl = "-"
                    nom = "-"
                _set_cell_text(data_cells[col], tgl, center=True, font_size=9)
                _set_cell_shading(data_cells[col], row_fill)
                _set_cell_text(data_cells[col + 1], nom, center=True, font_size=9)
                _set_cell_shading(data_cells[col + 1], row_fill)
                col += 2

            total = r.get("total_nominal_akhir") or "-"
            _set_cell_text(data_cells[-1], total, bold=True, center=True, font_size=9)
            _set_cell_shading(data_cells[-1], COLOR_TOTAL)

            for c in range(cols):
                _set_cell_borders(data_cells[c])

        doc.add_paragraph()

COLOR_BROWN_HEAD = "DEB887"

def insert_single_tenor_vertical(doc, row):
    cicilan = row.get("c", [])
    n = len(cicilan)
    if n == 0:
        table = doc.add_table(rows=1, cols=3)
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        table.autofit = False
        _set_cell_text(table.cell(0, 0), f"Nomor Kontrak\n\n{row.get('nomor_kontrak','')}", bold=True, center=True)
        _set_cell_shading(table.cell(0, 0), COLOR_BROWN_HEAD)
        _set_vertical_text(table.cell(0, 0))

        _set_cell_text(table.cell(0, 1), "Tidak ada tenor", center=True)
        _set_cell_text(table.cell(0, 2), f"Total nominal\n\n{row.get('total_nominal_akhir','-')}", bold=True)
        _set_cell_shading(table.cell(0, 2), COLOR_BROWN_HEAD)
        _set_vertical_text(table.cell(0, 2))

        for c in range(3):
            _set_cell_borders(table.cell(0, c))
        doc.add_page_break()
        return

    groups = (n + 2) // 3
    total_rows = groups * 3 

    table = doc.add_table(rows=total_rows, cols=8)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False

    _set_cell_width(table.cell(0, 0), 1.0)
    _set_cell_width(table.cell(0, 7), 1.2)
    for c in range(1, 7):
        _set_cell_width(table.cell(0, c), 1.1)

    left = table.cell(0, 0)
    right = table.cell(0, 7)

    _set_cell_text(left, f"Nomor Kontrak\n\n{row.get('nomor_kontrak','')}", bold=True, center=True, font_size=9)
    _set_cell_shading(left, COLOR_BROWN_HEAD)
    _set_vertical_text(left)

    _set_cell_text(right, f"Total nominal pengembalian\n\n{row.get('total_nominal_akhir','-')}",
                   bold=True, center=True, font_size=9)
    _set_cell_shading(right, COLOR_BROWN_HEAD)
    _set_vertical_text(right)

    left.merge(table.cell(total_rows - 1, 0))
    right.merge(table.cell(total_rows - 1, 7))

    idx = 0
    r_idx = 0
    for g in range(groups):
        for i in range(3):
            c1 = table.cell(r_idx, 1 + i * 2)
            c2 = table.cell(r_idx, 2 + i * 2)
            _set_cell_text(c1, f"Cicilan ke {idx + 1}", bold=True, center=True, font_size=9)
            _set_cell_shading(c1, COLOR_BROWN_HEAD)
            c1.merge(c2)
            idx += 1
        r_idx += 1

        for i in range(3):
            c_tgl = table.cell(r_idx, 1 + i * 2)
            c_nom = table.cell(r_idx, 2 + i * 2)
            _set_cell_text(c_tgl, "Tanggal Jatuh Tempo", bold=True, center=True, font_size=8)
            _set_cell_shading(c_tgl, COLOR_BROWN_HEAD)
            _set_cell_text(c_nom, "Nominal", bold=True, center=True, font_size=8)
            _set_cell_shading(c_nom, COLOR_BROWN_HEAD)
        r_idx += 1

        for i in range(3):
            c_tgl = table.cell(r_idx, 1 + i * 2)
            c_nom = table.cell(r_idx, 2 + i * 2)
            pos = g * 3 + i
            if pos < n:
                item = cicilan[pos]
                _set_cell_text(c_tgl, item.get("tgl", "-"), center=True, font_size=9)
                _set_cell_text(c_nom, item.get("nom", "-"), center=True, font_size=9)
            else:
                _set_cell_text(c_tgl, "-", center=True, font_size=9)
                _set_cell_text(c_nom, "-", center=True, font_size=9)
        r_idx += 1

    for r in range(total_rows):
        for c in range(8):
            _set_cell_borders(table.cell(r, c), sz="12", color="8B4513")
    doc.add_page_break()


def insert_tenor_table(doc, rows):
    table = doc.add_table(rows=1, cols=8)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER

    hdr = table.rows[0].cells
    headers = [
        "Nomor Kontrak",
        "Cicilan 1\nTanggal",
        "Nominal",
        "Cicilan 2\nTanggal",
        "Nominal",
        "Cicilan 3\nTanggal",
        "Nominal",
        "Total Pengembalian"
    ]

    for i, h in enumerate(headers):
        p = hdr[i].paragraphs[0]
        p.text = h
        p.runs[0].bold = True
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER

    for r in rows:
        row = table.add_row().cells
        row[0].text = r["nomor_kontrak"]

        cicilan = r["c"][:3]
        col = 1
        for c in cicilan:
            row[col].text = c["tgl"]
            row[col + 1].text = c["nom"]
            col += 2

        while col < 7:
            row[col].text = "-"
            row[col + 1].text = "-"
            col += 2

        row[7].text = r["total_nominal_akhir"]


def insert_image_at_placeholder(doc, placeholder: str, image_path: str):
    """
    Insert gambar tepat di paragraf placeholder (TANPA add_section),
    jadi posisinya pasti pas.
    """
    for p in doc.paragraphs:
        if placeholder in p.text:
            p.text = "" 

            section = doc.sections[-1]
            max_width = section.page_width - section.left_margin - section.right_margin

            run = p.add_run()
            run.add_picture(image_path, width=max_width)

            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            return True

    return False

from copy import deepcopy

def force_same_header_all_pages(doc):
    """
    Paksa header halaman pertama & genap = header default.
    Plus putus link header antar section biar perubahan benar-benar nempel.
    """
    for section in doc.sections:
        section.different_first_page_header_footer = False
        try:
            section.odd_and_even_pages_header_footer = False
        except Exception:
            pass

        try:
            section.header.is_linked_to_previous = False
            section.first_page_header.is_linked_to_previous = False
            section.even_page_header.is_linked_to_previous = False
        except Exception:
            pass

        src = section.header

        def _copy(src_hdr, dst_hdr):
            dst_el = dst_hdr._element
            src_el = src_hdr._element

            for child in list(dst_el):
                dst_el.remove(child)
            for child in list(src_el):
                dst_el.append(deepcopy(child))

        _copy(src, section.first_page_header)
        _copy(src, section.even_page_header)

def disable_special_headers(doc):
    """
    Hindari header page 1 kosong saat export PDF:
    cukup matikan 'Different first page' dan 'Odd/Even'.
    JANGAN copy XML header (bisa bikin gambar rusak/corrupt).
    """
    for section in doc.sections:
        section.different_first_page_header_footer = False
        try:
            section.odd_and_even_pages_header_footer = False
        except Exception:
            pass

        try:
            section.header.is_linked_to_previous = False
            section.first_page_header.is_linked_to_previous = False
            section.even_page_header.is_linked_to_previous = False
        except Exception:
            pass
