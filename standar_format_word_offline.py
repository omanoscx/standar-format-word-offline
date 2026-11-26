# -*- coding: utf-8 -*-
"""
Standar Format Word - Offline Automation Tool
Merapikan tata letak dokumen Word (.docx) secara offline sesuai SOP `standar-format-word`:
- Kertas A4 & Margin Standar (Top 2cm, Bottom 2cm, Left 2.5cm, Right 2cm -> 6.50 in Portrait)
- Font seragam Times New Roman hitam (#000000) tanpa merusak Bold/Italic bawaan
- Hapus spasi/enter kosong berlebih (<br> ganda & paragraf kosong ekstra di sel & antar-tabel)
- Sejajarkan baris kedua (hanging indent + tab) pada poin bullet/simbol/angka (•, ✓, -, 1., a., dll.)
- Rapikan blok tanda tangan sebaris (Mengetahui / Kepala ... & Guru Kelas) dengan jarak 5 enter
- Tabel presisi Fixed Layout (anti meluber, kolom 'No' anti terpisah, header #D9E1F2, total #FFF2CC,
  garis tunggal tajam tanpa double cell-spacing, aman untuk sel merge & tabel KOP/borderless)
- Auto-backup file asli ke folder Backup_Word/ & bersihkan seluruh Comments hingga 0 via Word COM.
"""

import os
import sys
import re
import shutil
import zipfile
import datetime
import traceback

from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls


# ==============================================================================
# OXML & FORMATTING HELPERS
# ==============================================================================

def set_run_font(r_elem, size_pt, bold=None, color_hex="000000"):
    rPr = r_elem.find(qn("w:rPr"))
    if rPr is None:
        rPr = OxmlElement("w:rPr")
        r_elem.insert(0, rPr)
    for tag in ("w:rFonts", "w:sz", "w:szCs", "w:color"):
        for old in rPr.findall(qn(tag)):
            rPr.remove(old)
    rPr.insert(0, parse_xml(
        f'<w:rFonts {nsdecls("w")} w:ascii="Times New Roman" w:hAnsi="Times New Roman" '
        f'w:cs="Times New Roman" w:eastAsia="Times New Roman"/>'
    ))
    half_pt = str(int(round(size_pt * 2)))
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), half_pt)
    rPr.append(sz)
    szCs = OxmlElement("w:szCs")
    szCs.set(qn("w:val"), half_pt)
    rPr.append(szCs)
    col = OxmlElement("w:color")
    col.set(qn("w:val"), color_hex)
    rPr.append(col)
    if bold is True:
        if not rPr.findall(qn("w:b")):
            rPr.append(OxmlElement("w:b"))
        if not rPr.findall(qn("w:bCs")):
            rPr.append(OxmlElement("w:bCs"))
    elif bold is False:
        for tag in ("w:b", "w:bCs"):
            for old in rPr.findall(qn(tag)):
                rPr.remove(old)


def set_p_rpr_font(p_elem, size_pt):
    pPr = p_elem.find(qn("w:pPr"))
    if pPr is None:
        pPr = OxmlElement("w:pPr")
        p_elem.insert(0, pPr)
    rPr = pPr.find(qn("w:rPr"))
    if rPr is None:
        rPr = OxmlElement("w:rPr")
        pPr.append(rPr)
    for tag in ("w:rFonts", "w:sz", "w:szCs", "w:color"):
        for old in rPr.findall(qn(tag)):
            rPr.remove(old)
    rPr.insert(0, parse_xml(
        f'<w:rFonts {nsdecls("w")} w:ascii="Times New Roman" w:hAnsi="Times New Roman" '
        f'w:cs="Times New Roman" w:eastAsia="Times New Roman"/>'
    ))
    half_pt = str(int(round(size_pt * 2)))
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), half_pt)
    rPr.append(sz)
    szCs = OxmlElement("w:szCs")
    szCs.set(qn("w:val"), half_pt)
    rPr.append(szCs)


def set_p_spacing_and_align(p_elem, before_pt=0, after_pt=0, line_mult=1.05, align=None, keep_next=False):
    pPr = p_elem.find(qn("w:pPr"))
    if pPr is None:
        pPr = OxmlElement("w:pPr")
        p_elem.insert(0, pPr)
    for old in pPr.findall(qn("w:spacing")):
        pPr.remove(old)
    sp = OxmlElement("w:spacing")
    sp.set(qn("w:before"), str(int(round(before_pt * 20))))
    sp.set(qn("w:after"), str(int(round(after_pt * 20))))
    sp.set(qn("w:line"), str(int(round(line_mult * 240))))
    sp.set(qn("w:lineRule"), "auto")
    pPr.append(sp)

    if align is not None:
        for old in pPr.findall(qn("w:jc")):
            pPr.remove(old)
        jc = OxmlElement("w:jc")
        jc.set(qn("w:val"), align)
        pPr.append(jc)

    for old in pPr.findall(qn("w:keepNext")):
        pPr.remove(old)
    if keep_next:
        pPr.append(OxmlElement("w:keepNext"))


def set_hanging_indent_and_tab(p_elem, dxa_pos):
    pPr = p_elem.find(qn("w:pPr"))
    if pPr is None:
        pPr = OxmlElement("w:pPr")
        p_elem.insert(0, pPr)
    for old in pPr.findall(qn("w:ind")):
        pPr.remove(old)
    ind = OxmlElement("w:ind")
    ind.set(qn("w:left"), str(dxa_pos))
    ind.set(qn("w:hanging"), str(dxa_pos))
    pPr.append(ind)

    for old in pPr.findall(qn("w:tabs")):
        pPr.remove(old)
    tabs = OxmlElement("w:tabs")
    tb = OxmlElement("w:tab")
    tb.set(qn("w:val"), "left")
    tb.set(qn("w:pos"), str(dxa_pos))
    tabs.append(tb)
    pPr.append(tabs)


def get_p_text(p_elem):
    return "".join(t.text for t in p_elem.findall(".//" + qn("w:t")) if t.text)


def get_p_text_with_tabs(p_elem):
    parts = []
    for el in p_elem.iter():
        if el.tag == qn("w:t") and el.text:
            parts.append(el.text)
        elif el.tag == qn("w:tab"):
            parts.append("\t")
    return "".join(parts)


def convert_prefix_to_tab_hanging(p_elem):
    """
    Idempotent hanging-indent converter for bulleted/numbered text paragraphs:
    Supports '• ', '✓ ', '✔ ', '❖ ', '➢ ', '- ', '1. ', '2) ', 'a. ', etc.
    If already converted ('•\\t...'), simply ensures exact hanging indent without adding extra tabs.
    """
    txt_with_tabs = get_p_text_with_tabs(p_elem)
    # Check if already has marker + tab!
    m_already_sym = re.match(r"^([•✓✔❖➢▪◦–—\-])\t+", txt_with_tabs)
    m_already_num = re.match(r"^(\d+[\.\)]|[a-zA-Z][\.\)])\t+", txt_with_tabs)
    if m_already_sym:
        set_hanging_indent_and_tab(p_elem, 220)
        return True
    if m_already_num:
        set_hanging_indent_and_tab(p_elem, 250)
        return True

    full_txt = get_p_text(p_elem)
    # Exclude standalone '-'
    if full_txt.strip() in ("-", "–", "—"):
        return False

    m_sym = re.match(r"^([•✓✔❖➢▪◦]|-(?=\s+\S))\s+", full_txt)
    m_num = re.match(r"^(\d+[\.\)]|[a-zA-Z]\.)\s+", full_txt)

    if not m_sym and not m_num:
        return False

    if m_sym:
        marker = m_sym.group(1)
        prefix_len = len(m_sym.group(0))
        indent_dxa = 220
    else:
        marker = m_num.group(1)
        prefix_len = len(m_num.group(0))
        indent_dxa = 250

    t_nodes = p_elem.findall(".//" + qn("w:t"))
    remaining = prefix_len
    first_handled = False

    for t_node in t_nodes:
        txt = t_node.text or ""
        if not txt:
            continue
        if remaining <= 0:
            break
        if len(txt) <= remaining:
            remaining -= len(txt)
            if not first_handled:
                t_node.text = marker
                t_node.attrib.pop("{http://www.w3.org/XML/1998/namespace}space", None)
                t_node.addnext(OxmlElement("w:tab"))
                first_handled = True
            else:
                t_node.text = ""
        else:
            rest_text = txt[remaining:]
            remaining = 0
            if not first_handled:
                t_node.text = marker
                t_node.attrib.pop("{http://www.w3.org/XML/1998/namespace}space", None)
                tab_el = OxmlElement("w:tab")
                new_t = OxmlElement("w:t")
                if rest_text.startswith(" ") or rest_text.endswith(" "):
                    new_t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
                new_t.text = rest_text
                t_node.addnext(tab_el)
                tab_el.addnext(new_t)
                first_handled = True
            else:
                t_node.text = rest_text
                if rest_text.startswith(" ") or rest_text.endswith(" "):
                    t_node.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")

    set_hanging_indent_and_tab(p_elem, indent_dxa)
    return True


def strip_comment_markers_in_tree(root_elem):
    for tag in ("w:commentRangeStart", "w:commentRangeEnd"):
        for el in list(root_elem.findall(".//" + qn(tag))):
            par = el.getparent()
            if par is not None:
                par.remove(el)
    for cref in list(root_elem.findall(".//" + qn("w:commentReference"))):
        r_par = cref.getparent()
        if r_par is not None and r_par.tag == qn("w:r"):
            p_par = r_par.getparent()
            if not r_par.findall(qn("w:t")) and p_par is not None:
                p_par.remove(r_par)
            else:
                r_par.remove(cref)


# ==============================================================================
# TABLE CLASSIFICATION & PRECISION STYLING
# ==============================================================================

def classify_table(tbl_elem):
    """
    Returns:
      'kop'        -> 1-2 row KOP header table (with image or double bottom border) -> preserve layout/borders!
      'borderless' -> Metadata (Label : Isi), SK Diktum, or 1x2 Signature borderless table -> keep borderless!
      'data'       -> Standard bordered table -> apply #D9E1F2 header, single crisp borders, fixed widths!
    """
    rows = tbl_elem.findall(qn("w:tr"))
    if not rows:
        return "borderless"

    # Check KOP table: <= 2 rows and has drawing/pict + double bottom border
    if len(rows) <= 2:
        has_img = bool(tbl_elem.findall(".//" + qn("w:drawing")) or tbl_elem.findall(".//" + qn("w:pict")))
        xml_str = tbl_elem.xml
        if has_img and ('w:val="double"' in xml_str or 'w:val="thickThin' in xml_str or 'w:val="thinThick' in xml_str):
            return "kop"

    # Check explicit borderless table (tblBorders = none/nil)
    has_any_visible_border = False
    tblPr = tbl_elem.find(qn("w:tblPr"))
    if tblPr is not None:
        tb = tblPr.find(qn("w:tblBorders"))
        if tb is not None:
            vals = set()
            for side in ("w:top", "w:bottom", "w:left", "w:right", "w:insideH", "w:insideV"):
                s_el = tb.find(qn(side))
                if s_el is not None:
                    v = s_el.get(qn("w:val"), "")
                    vals.add(v)
                    if v not in ("none", "nil", ""):
                        has_any_visible_border = True
            if vals and vals.issubset({"none", "nil", ""}):
                return "borderless"
        tblStyle = tblPr.find(qn("w:tblStyle"))
        if tblStyle is not None and "grid" in tblStyle.get(qn("w:val"), "").lower():
            has_any_visible_border = True

    # Check if any cell in first 2 rows has visible tcBorders
    if not has_any_visible_border:
        for r in rows[:2]:
            for tc in r.findall(qn("w:tc")):
                tcPr = tc.find(qn("w:tcPr"))
                if tcPr is not None and tcPr.find(qn("w:tcBorders")) is not None:
                    for child_b in tcPr.find(qn("w:tcBorders")):
                        if child_b.get(qn("w:val"), "") not in ("none", "nil", ""):
                            has_any_visible_border = True
                            break

    # Signature table detection (1-3 rows containing Mengetahui / Kepala / NIP / (……))
    if len(rows) <= 3:
        all_tbl_txt = "".join(get_p_text(p) for p in tbl_elem.findall(".//" + qn("w:p")))
        if ("Mengetahui" in all_tbl_txt or "NIP." in all_tbl_txt) and ("……" in all_tbl_txt or "...." in all_tbl_txt or not has_any_visible_border):
            return "borderless"

    # If Word stripped tblBorders="none" on save (leaving zero tblBorders, zero tcBorders, and non-Grid style)
    if not has_any_visible_border:
        return "borderless"

    # Also check if 2nd col is ':' in all rows (classic Label : Isi metadata table)
    if len(rows) >= 2:
        colon_rows = 0
        checked = 0
        for r in rows[:5]:
            tcs = r.findall(qn("w:tc"))
            if len(tcs) in (3, 4):
                checked += 1
                c1_txt = "".join(get_p_text(p).strip() for p in tcs[1].findall(qn("w:p")))
                if c1_txt == ":":
                    colon_rows += 1
        if checked >= 2 and colon_rows == checked:
            return "borderless"

    return "data"


def get_logical_col_count(rows):
    max_cols = 0
    for r in rows:
        cnt = 0
        for tc in r.findall(qn("w:tc")):
            tcPr = tc.find(qn("w:tcPr"))
            span = 1
            if tcPr is not None:
                gs = tcPr.find(qn("w:gridSpan"))
                if gs is not None:
                    try:
                        span = int(gs.get(qn("w:val"), "1"))
                    except ValueError:
                        span = 1
            cnt += span
        max_cols = max(max_cols, cnt)
    return max_cols


def compute_smart_col_widths(tbl_elem, rows, ncols, usable_in=6.50):
    """Determine optimal fixed column widths summing to usable_in, preventing 'No' or short headers from splitting."""
    r0_tcs = rows[0].findall(qn("w:tc"))
    r0_headers = ["".join(get_p_text(p).strip() for p in tc.findall(qn("w:p"))).lower() for tc in r0_tcs]

    # Exact presets for common RPPH / Kurikulum / PKKM tables (when Portrait 6.50 in)
    scale = usable_in / 6.50
    if ncols == 2 and len(r0_headers) == 2 and r0_headers[0] in ("komponen", "identifikasi", "aspek"):
        return [round(1.75 * scale, 4), round(4.75 * scale, 4)]
    if ncols == 6 and len(r0_headers) == 6 and r0_headers[0].startswith("no") and "bb" in r0_headers:
        return [round(w * scale, 4) for w in [0.42, 1.48, 1.15, 1.15, 1.15, 1.15]]
    if ncols == 7 and len(r0_headers) == 7 and r0_headers[0].startswith("no") and "bb" in r0_headers:
        return [round(w * scale, 4) for w in [0.42, 2.68, 0.48, 0.48, 0.48, 0.48, 1.48]]
    if ncols == 4 and len(r0_headers) == 4 and r0_headers[0] == "tanggal" and "nama anak" in r0_headers[1]:
        return [round(w * scale, 4) for w in [0.90, 1.15, 1.85, 2.60]]

    # General proportional calculation from existing tblGrid or text lengths
    raw_weights = []
    tblGrid = tbl_elem.find(qn("w:tblGrid"))
    if tblGrid is not None:
        gcs = tblGrid.findall(qn("w:gridCol"))
        if len(gcs) == ncols:
            for gc in gcs:
                try:
                    raw_weights.append(max(200.0, float(gc.get(qn("w:w"), "1000"))))
                except ValueError:
                    raw_weights.append(1000.0)

    if len(raw_weights) != ncols:
        # Estimate weights by max text length in each column
        raw_weights = [1.0] * ncols
        for r in rows[:15]:
            tcs = r.findall(qn("w:tc"))
            if len(tcs) == ncols:
                for ci, tc in enumerate(tcs):
                    ln = max((len(get_p_text(p).strip()) for p in tc.findall(qn("w:p"))), default=4)
                    raw_weights[ci] = max(raw_weights[ci], min(float(ln), 60.0))

    total_w = sum(raw_weights) or 1.0
    widths = [usable_in * (w / total_w) for w in raw_weights]

    # Enforce minimum widths so 'No' and short headers never split into 2 lines
    mins = [0.35] * ncols
    if len(r0_headers) == ncols:
        for ci, h in enumerate(r0_headers):
            if h in ("no", "no."):
                mins[ci] = 0.42
            elif h in ("bb", "mb", "bsh", "bsb", "ket", "ket.", "jk", "l/p", "skor", "nilai"):
                mins[ci] = 0.48

    if sum(mins) < usable_in * 0.85:
        deficit = 0.0
        locked = set()
        for ci in range(ncols):
            if widths[ci] < mins[ci]:
                deficit += (mins[ci] - widths[ci])
                widths[ci] = mins[ci]
                locked.add(ci)
        if deficit > 0:
            flex_sum = sum(widths[ci] - mins[ci] for ci in range(ncols) if ci not in locked)
            if flex_sum > deficit:
                for ci in range(ncols):
                    if ci not in locked:
                        avail = widths[ci] - mins[ci]
                        widths[ci] -= deficit * (avail / flex_sum)

    # Normalize exact sum
    s = sum(widths)
    widths = [w * (usable_in / s) for w in widths]
    return widths


def set_cell_shading(tc_elem, color_hex):
    tcPr = tc_elem.find(qn("w:tcPr"))
    if tcPr is None:
        tcPr = OxmlElement("w:tcPr")
        tc_elem.insert(0, tcPr)
    for old in tcPr.findall(qn("w:shd")):
        tcPr.remove(old)
    tcPr.append(parse_xml(f'<w:shd {nsdecls("w")} w:val="clear" w:color="auto" w:fill="{color_hex}"/>'))


def clean_and_style_tc(tc_elem, dxa_w, pad_t, pad_b, pad_l, pad_r, v_align="center", strip_cell_borders=True):
    tcPr = tc_elem.find(qn("w:tcPr"))
    if tcPr is None:
        tcPr = OxmlElement("w:tcPr")
        tc_elem.insert(0, tcPr)
    tags_to_remove = ["w:tcW", "w:tcMar", "w:vAlign"]
    if strip_cell_borders:
        tags_to_remove.append("w:tcBorders")
    for tag in tags_to_remove:
        for old in tcPr.findall(qn(tag)):
            tcPr.remove(old)
    tcW = OxmlElement("w:tcW")
    tcW.set(qn("w:w"), str(dxa_w))
    tcW.set(qn("w:type"), "dxa")
    tcPr.insert(0, tcW)

    tcMar = OxmlElement("w:tcMar")
    for m_name, val in [("top", pad_t), ("bottom", pad_b), ("left", pad_l), ("right", pad_r)]:
        node = OxmlElement(f"w:{m_name}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)

    va = OxmlElement("w:vAlign")
    va.set(qn("w:val"), v_align)
    tcPr.append(va)


def apply_table_borders_and_fixed_grid(tbl_elem, col_widths_in, border_val="single"):
    tblPr = tbl_elem.find(qn("w:tblPr"))
    if tblPr is None:
        tblPr = OxmlElement("w:tblPr")
        tbl_elem.insert(0, tblPr)

    for tag in ("w:tblW", "w:tblLayout", "w:tblCellSpacing", "w:tblBorders", "w:tblCellMar", "w:jc"):
        for old in tblPr.findall(qn(tag)):
            tblPr.remove(old)

    col_dxas = [int(round(w * 1440)) for w in col_widths_in]
    target_total = int(round(sum(col_widths_in) * 1440))
    diff = target_total - sum(col_dxas)
    if diff != 0 and col_dxas:
        widest_idx = max(range(len(col_dxas)), key=lambda idx: col_dxas[idx])
        col_dxas[widest_idx] += diff
    total_dxa = sum(col_dxas)

    tblW = OxmlElement("w:tblW")
    tblW.set(qn("w:w"), str(total_dxa))
    tblW.set(qn("w:type"), "dxa")
    tblPr.insert(0, tblW)

    jc = OxmlElement("w:jc")
    jc.set(qn("w:val"), "center")
    tblPr.append(jc)

    tblLayout = OxmlElement("w:tblLayout")
    tblLayout.set(qn("w:type"), "fixed")
    tblPr.append(tblLayout)

    # Explicitly force 0 cell spacing so borders are razor-sharp single lines
    cs_tbl = OxmlElement("w:tblCellSpacing")
    cs_tbl.set(qn("w:w"), "0")
    cs_tbl.set(qn("w:type"), "dxa")
    tblPr.append(cs_tbl)

    if border_val == "none":
        b_xml = (
            f'<w:tblBorders {nsdecls("w")}>'
            f'<w:top w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
            f'<w:bottom w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
            f'<w:left w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
            f'<w:right w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
            f'<w:insideH w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
            f'<w:insideV w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
            f"</w:tblBorders>"
        )
    else:
        b_xml = (
            f'<w:tblBorders {nsdecls("w")}>'
            f'<w:top w:val="single" w:sz="6" w:space="0" w:color="222222"/>'
            f'<w:bottom w:val="single" w:sz="6" w:space="0" w:color="222222"/>'
            f'<w:left w:val="single" w:sz="6" w:space="0" w:color="222222"/>'
            f'<w:right w:val="single" w:sz="6" w:space="0" w:color="222222"/>'
            f'<w:insideH w:val="single" w:sz="4" w:space="0" w:color="444444"/>'
            f'<w:insideV w:val="single" w:sz="4" w:space="0" w:color="444444"/>'
            f"</w:tblBorders>"
        )
    tblPr.append(parse_xml(b_xml))

    for old_grid in tbl_elem.findall(qn("w:tblGrid")):
        tbl_elem.remove(old_grid)
    tblGrid = OxmlElement("w:tblGrid")
    for dxa in col_dxas:
        gc = OxmlElement("w:gridCol")
        gc.set(qn("w:w"), str(dxa))
        tblGrid.append(gc)
    tblPr.addnext(tblGrid)
    return col_dxas


def build_signature_table_oxml(left_top, left_role, right_role, left_sign, right_sign, usable_in=6.50):
    """Build 1x2 borderless signature table with 5-enter vertical gap."""
    tbl = OxmlElement("w:tbl")
    tbl.append(OxmlElement("w:tblPr"))
    half_in = round(usable_in / 2.0, 4)
    col_dxas = apply_table_borders_and_fixed_grid(tbl, [half_in, usable_in - half_in], border_val="none")

    tr = OxmlElement("w:tr")
    trPr = OxmlElement("w:trPr")
    trPr.append(OxmlElement("w:cantSplit"))
    tr.append(trPr)

    def make_sig_p(text="", bold=False):
        p = OxmlElement("w:p")
        set_p_spacing_and_align(p, before_pt=0, after_pt=0, line_mult=1.08, align="center", keep_next=False)
        set_p_rpr_font(p, 10.0)
        if text:
            r = OxmlElement("w:r")
            t = OxmlElement("w:t")
            t.text = text
            r.append(t)
            set_run_font(r, 10.0, bold=bold)
            p.append(r)
        return p

    tc_left = OxmlElement("w:tc")
    clean_and_style_tc(tc_left, col_dxas[0], 40, 40, 60, 60, v_align="top")
    tc_left.append(make_sig_p(left_top, bold=False))
    tc_left.append(make_sig_p(left_role, bold=True))
    for _ in range(5):
        tc_left.append(make_sig_p("", bold=False))
    tc_left.append(make_sig_p(left_sign, bold=False))

    tc_right = OxmlElement("w:tc")
    clean_and_style_tc(tc_right, col_dxas[1], 40, 40, 60, 60, v_align="top")
    tc_right.append(make_sig_p("", bold=False))
    tc_right.append(make_sig_p(right_role, bold=True))
    for _ in range(5):
        tc_right.append(make_sig_p("", bold=False))
    tc_right.append(make_sig_p(right_sign, bold=False))

    tr.append(tc_left)
    tr.append(tc_right)
    tbl.append(tr)
    return tbl


def make_spacer_p(after_pt=4.0, font_pt=6.0):
    p = OxmlElement("w:p")
    set_p_spacing_and_align(p, before_pt=0, after_pt=after_pt, line_mult=1.0, align="left", keep_next=False)
    set_p_rpr_font(p, font_pt)
    return p


# ==============================================================================
# MAIN DOCUMENT PROCESSOR
# ==============================================================================

def format_docx_file(docx_path, backup_root=None):
    docx_path = os.path.abspath(docx_path)
    if not os.path.isfile(docx_path):
        raise FileNotFoundError(f"File tidak ditemukan: {docx_path}")

    # Check if file is locked in Word
    try:
        with open(docx_path, "a+b"):
            pass
    except PermissionError:
        raise PermissionError(
            f"File sedang terbuka/terkunci di Microsoft Word:\n{docx_path}\n\n"
            f"Silakan tutup file tersebut di Word terlebih dahulu lalu coba lagi."
        )

    # 1. Create timestamped backup
    if backup_root is None:
        backup_root = os.path.join(os.path.dirname(os.path.abspath(__file__)), "Backup_Word")
    os.makedirs(backup_root, exist_ok=True)
    ts = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
    base_name = os.path.splitext(os.path.basename(docx_path))[0]
    backup_file = os.path.join(backup_root, f"{base_name}_backup_{ts}.docx")
    shutil.copy2(docx_path, backup_file)

    doc = Document(docx_path)

    # 2. Configure Page Setup (A4 Portrait 6.50 in or Landscape 9.92 in) & Normal Style
    usable_in = 6.50
    for idx, sec in enumerate(doc.sections):
        is_landscape = (sec.page_width and sec.page_height and sec.page_width > sec.page_height)
        if is_landscape:
            sec.page_width = Inches(11.69)
            sec.page_height = Inches(8.27)
            sec.top_margin = Inches(0.79)
            sec.bottom_margin = Inches(0.79)
            sec.left_margin = Inches(0.98)
            sec.right_margin = Inches(0.79)
            if idx == 0:
                usable_in = 9.92
        else:
            sec.page_width = Inches(8.27)
            sec.page_height = Inches(11.69)
            sec.top_margin = Inches(0.79)
            sec.bottom_margin = Inches(0.79)
            sec.left_margin = Inches(0.98)
            sec.right_margin = Inches(0.79)
            if idx == 0:
                usable_in = 6.50

    normal_style = doc.styles["Normal"]
    normal_style.font.name = "Times New Roman"
    normal_style.font.size = Pt(10.5)
    normal_style.font.color.rgb = RGBColor(0, 0, 0)
    rPr_norm = normal_style._element.get_or_add_rPr()
    for old_rf in rPr_norm.findall(qn("w:rFonts")):
        rPr_norm.remove(old_rf)
    rPr_norm.append(parse_xml(
        f'<w:rFonts {nsdecls("w")} w:ascii="Times New Roman" w:hAnsi="Times New Roman" '
        f'w:cs="Times New Roman" w:eastAsia="Times New Roman"/>'
    ))

    # Strip tblCellSpacing from styles if any
    for st in doc.styles:
        for cs in list(st._element.findall(".//" + qn("w:tblCellSpacing"))):
            par = cs.getparent()
            if par is not None:
                par.remove(cs)

    body = doc.element.body
    strip_comment_markers_in_tree(body)

    stats = {
        "data_tables": 0,
        "borderless_tables": 0,
        "removed_empty_cell_paras": 0,
        "aligned_lists": 0,
        "fixed_signatures": 0,
    }

    # 3. Process All Tables Intelligently
    for tbl in doc.tables:
        tbl_el = tbl._tbl
        kind = classify_table(tbl_el)
        if kind == "kop":
            stats["borderless_tables"] += 1
            continue

        rows = tbl_el.findall(qn("w:tr"))
        if not rows:
            continue

        # Remove row-level tblCellSpacing on all tables
        for tr in rows:
            trPr = tr.find(qn("w:trPr"))
            if trPr is not None:
                for old_cs in list(trPr.findall(qn("w:tblCellSpacing"))):
                    trPr.remove(old_cs)

        if kind == "borderless":
            # Keep borderless, normalize font to Times New Roman
            tblPr = tbl_el.find(qn("w:tblPr"))
            if tblPr is not None:
                for old_cs in list(tblPr.findall(qn("w:tblCellSpacing"))):
                    tblPr.remove(old_cs)
            for tr in rows:
                for tc in tr.findall(qn("w:tc")):
                    for p in tc.findall(qn("w:p")):
                        for r_el in p.findall(qn("w:r")):
                            rPr = r_el.find(qn("w:rPr"))
                            sz_el = rPr.find(qn("w:sz")) if rPr is not None else None
                            cur_pt = float(sz_el.get(qn("w:val"))) / 2.0 if sz_el is not None else 10.0
                            set_run_font(r_el, cur_pt, bold=None)
            stats["borderless_tables"] += 1
            continue

        # Data Table Processing (`standar-format-word`)
        ncols = get_logical_col_count(rows)
        if ncols <= 0:
            continue
        col_widths = compute_smart_col_widths(tbl_el, rows, ncols, usable_in=usable_in)
        col_dxas = apply_table_borders_and_fixed_grid(tbl_el, col_widths, border_val="single")

        # Determine padding & font size by column count / density
        if ncols <= 3:
            pad = (50, 50, 85, 85)
            body_pt = 9.5
            hdr_pt = 10.0
        elif ncols <= 5:
            pad = (45, 45, 75, 75)
            body_pt = 9.0
            hdr_pt = 9.5
        else:
            pad = (45, 45, 65, 65)
            body_pt = 9.0
            hdr_pt = 9.5

        # Detect centered columns (e.g., 'No', 'BB', 'MB', 'BSH', 'BSB')
        r0_tcs = rows[0].findall(qn("w:tc"))
        center_cols = set()
        if len(r0_tcs) == ncols:
            for ci, tc in enumerate(r0_tcs):
                htxt = "".join(get_p_text(p).strip() for p in tc.findall(qn("w:p"))).lower()
                if htxt in ("no", "no.", "bb", "mb", "bsh", "bsb", "jk", "l/p"):
                    center_cols.add(ci)

        # Detect multi-row header (if Row 0 has vMerge="restart")
        header_row_indices = {0}
        if len(rows) > 1:
            has_vmerge_restart = any(
                tc.find(qn("w:tcPr")) is not None
                and tc.find(qn("w:tcPr")).find(qn("w:vMerge")) is not None
                and tc.find(qn("w:tcPr")).find(qn("w:vMerge")).get(qn("w:val"), "continue") == "restart"
                for tc in r0_tcs
            )
            if has_vmerge_restart:
                header_row_indices.add(1)

        for r_idx, tr in enumerate(rows):
            tcs = tr.findall(qn("w:tc"))
            is_hdr = r_idx in header_row_indices

            # Clean bogus empty / <w:br/> spacer paragraphs inside cells
            row_max_paras = 0
            for tc in tcs:
                ps = tc.findall(qn("w:p"))
                non_empty_ps = [p for p in ps if get_p_text(p).strip() != ""]
                if non_empty_ps:
                    for p in ps:
                        if p not in non_empty_ps:
                            tc.remove(p)
                            stats["removed_empty_cell_paras"] += 1
                    row_max_paras = max(row_max_paras, len(non_empty_ps))
                else:
                    for extra_p in ps[1:]:
                        tc.remove(extra_p)
                        stats["removed_empty_cell_paras"] += 1
                    if ps:
                        for br in list(ps[0].findall(".//" + qn("w:br"))):
                            par = br.getparent()
                            if par is not None:
                                par.remove(br)
                    row_max_paras = max(row_max_paras, 1)

            # Detect Total / Summary row (#FFF2CC) & Anti-"TOT / AL" split in narrow No column
            is_total_row = False
            if not is_hdr and len(tcs) >= 2:
                c0_str = "".join(get_p_text(p).strip() for p in tcs[0].findall(qn("w:p")))
                c1_str = "".join(get_p_text(p).strip() for p in tcs[1].findall(qn("w:p")))
                combined_upper = f"{c0_str} {c1_str}".upper()
                if any(kw in combined_upper for kw in ("TOTAL", "JUMLAH", "RATA-RATA", "REKAPITULASI")) and r_idx >= len(rows) - 3:
                    is_total_row = True
                    # Anti Kata Patah: if TOTAL/JUMLAH is in narrow col 0 (<0.55 in) and col 1 is empty, move to col 1
                    if col_widths[0] < 0.55 and c0_str.upper().startswith(("TOTAL", "JUMLAH")) and c1_str == "":
                        p0 = tcs[0].findall(qn("w:p"))[0]
                        p1 = tcs[1].findall(qn("w:p"))[0]
                        for r_old in list(p0.findall(qn("w:r"))):
                            p0.remove(r_old)
                        r_dash = OxmlElement("w:r")
                        t_dash = OxmlElement("w:t")
                        t_dash.text = "-"
                        r_dash.append(t_dash)
                        p0.append(r_dash)

                        r_moved = OxmlElement("w:r")
                        t_moved = OxmlElement("w:t")
                        t_moved.text = c0_str
                        r_moved.append(t_moved)
                        p1.append(r_moved)

            # Detect 2-col section banner row (e.g. IDENTIFIKASI | '')
            is_section_banner_row = False
            if ncols == 2 and not is_hdr and len(tcs) == 2:
                c0_txt = "".join(get_p_text(p).strip() for p in tcs[0].findall(qn("w:p")))
                c1_txt = "".join(get_p_text(p).strip() for p in tcs[1].findall(qn("w:p")))
                if c0_txt and c1_txt == "":
                    is_section_banner_row = True

            # Row properties (tblHeader + cantSplit for short/medium rows)
            trPr = tr.find(qn("w:trPr"))
            if trPr is None:
                trPr = OxmlElement("w:trPr")
                tr.insert(0, trPr)
            for tag in ("w:tblHeader", "w:cantSplit", "w:trHeight"):
                for old in trPr.findall(qn(tag)):
                    trPr.remove(old)
            if is_hdr:
                trPr.append(OxmlElement("w:tblHeader"))
                trPr.append(OxmlElement("w:cantSplit"))
            elif row_max_paras <= 10:
                trPr.append(OxmlElement("w:cantSplit"))

            # Cell widths (respecting gridSpan!) + styling
            col_cursor = 0
            for tc in tcs:
                tcPr = tc.find(qn("w:tcPr"))
                span = 1
                if tcPr is not None:
                    gs = tcPr.find(qn("w:gridSpan"))
                    if gs is not None:
                        try:
                            span = int(gs.get(qn("w:val"), "1"))
                        except ValueError:
                            span = 1
                cell_dxa = sum(col_dxas[col_cursor : min(len(col_dxas), col_cursor + span)])
                if cell_dxa <= 0:
                    cell_dxa = col_dxas[-1]

                if is_hdr or is_total_row or (col_cursor in center_cols and span == 1):
                    v_al = "center"
                elif ncols == 2 and (is_section_banner_row or row_max_paras == 1):
                    v_al = "center"
                else:
                    v_al = "top"

                clean_and_style_tc(tc, cell_dxa, pad[0], pad[1], pad[2], pad[3], v_align=v_al, strip_cell_borders=True)

                if is_hdr:
                    set_cell_shading(tc, "D9E1F2")
                elif is_total_row:
                    set_cell_shading(tc, "FFF2CC")

                ps = tc.findall(qn("w:p"))
                for p_idx, p in enumerate(ps):
                    p_txt = get_p_text(p).strip()
                    is_last_p = (p_idx == len(ps) - 1)

                    if not is_hdr and p_txt:
                        if convert_prefix_to_tab_hanging(p):
                            stats["aligned_lists"] += 1

                    is_subhead = bool(re.match(r"^(Hari\s+\d+|Kalimat\s+Pemantik)", p_txt))
                    before_pt = 3.5 if (is_subhead and p_idx > 0) else 0.0
                    after_pt = 0.0 if is_last_p else (1.5 if len(ps) > 1 else 0.0)

                    if is_hdr or (col_cursor in center_cols and span == 1) or p_txt == "-":
                        p_align = "center"
                    else:
                        p_align = "left"

                    keep_nxt = is_section_banner_row or (is_subhead and not is_last_p)
                    set_p_spacing_and_align(
                        p,
                        before_pt=before_pt,
                        after_pt=after_pt,
                        line_mult=1.05,
                        align=p_align,
                        keep_next=keep_nxt,
                    )
                    pt_sz = hdr_pt if is_hdr else body_pt
                    set_p_rpr_font(p, pt_sz)

                    for r_el in p.findall(qn("w:r")):
                        if is_hdr or is_total_row:
                            set_run_font(r_el, pt_sz, bold=True)
                        else:
                            set_run_font(r_el, pt_sz, bold=None)

                col_cursor += span

        stats["data_tables"] += 1

    # 4. Process Top-Level Body Paragraphs & Signature Blocks
    # Remove leading empty paragraphs at the very top of body (if no drawings/page breaks)
    while True:
        first_ch = body[0] if len(body) > 0 else None
        if (
            first_ch is not None
            and first_ch.tag == qn("w:p")
            and get_p_text(first_ch).strip() == ""
            and not first_ch.findall(".//" + qn("w:drawing"))
            and not first_ch.findall(".//" + qn("w:pict"))
        ):
            body.remove(first_ch)
        else:
            break

    children = list(body)
    for idx_ch, ch in enumerate(children):
        if ch.tag != qn("w:p"):
            continue
        if ch.getparent() is None:
            continue
        txt = get_p_text(ch).strip()
        if not txt:
            continue

        # Detect inline jammed signature line: e.g. 'Mengetahui,Kepala ... Guru Kelas'
        m_sig = re.match(r"^(Mengetahui,?)\s*(Kepala\s+.+?)\s+(Guru\s+Kelas|Wali\s+Kelas)\s*$", txt, flags=re.IGNORECASE)
        if m_sig:
            left_top = m_sig.group(1).strip()
            if not left_top.endswith(","):
                left_top += ","
            left_role = m_sig.group(2).strip()
            right_role = m_sig.group(3).strip()
            left_sign = "(…………………………)"
            right_sign = "(…………………………)"

            # Inspect next 1-3 paragraphs for existing signature parentheses/names
            scan = ch.getnext()
            to_remove = []
            steps_checked = 0
            while scan is not None and scan.tag == qn("w:p") and steps_checked < 4:
                s_txt = get_p_text(scan).strip()
                steps_checked += 1
                if s_txt == "":
                    to_remove.append(scan)
                    scan = scan.getnext()
                elif "……" in s_txt or "...." in s_txt:
                    parts = re.findall(r"\([^)]+\)", s_txt)
                    if len(parts) >= 2:
                        left_sign, right_sign = parts[0], parts[1]
                    to_remove.append(scan)
                    break
                else:
                    break

            spacer_before = make_spacer_p(after_pt=4.0, font_pt=6.0)
            sig_tbl = build_signature_table_oxml(left_top, left_role, right_role, left_sign, right_sign, usable_in=usable_in)
            ch.addprevious(spacer_before)
            ch.addprevious(sig_tbl)
            body.remove(ch)
            for rem_p in to_remove:
                if rem_p.getparent() is not None:
                    body.remove(rem_p)
            stats["fixed_signatures"] += 1
            continue

        # Document main title (first non-empty paragraph if uppercase)
        if idx_ch <= 2 and txt == txt.upper() and len(txt) >= 12:
            nxt = ch.getnext()
            if nxt is not None and nxt.tag == qn("w:p") and get_p_text(nxt).strip() == "" and not nxt.findall(".//" + qn("w:drawing")):
                body.remove(nxt)
            set_p_spacing_and_align(ch, before_pt=0, after_pt=6.0, line_mult=1.12, align="center", keep_next=True)
            set_p_rpr_font(ch, 12.0)
            for r_el in ch.findall(qn("w:r")):
                set_run_font(r_el, 12.0, bold=True)
            continue

        # Body paragraph with native numbering or text bullet
        pPr = ch.find(qn("w:pPr"))
        has_numPr = pPr is not None and pPr.find(qn("w:numPr")) is not None
        if has_numPr:
            nxt = ch.getnext()
            nxt_has_num = (
                nxt is not None
                and nxt.tag == qn("w:p")
                and nxt.find(qn("w:pPr")) is not None
                and nxt.find(qn("w:pPr")).find(qn("w:numPr")) is not None
            )
            set_p_spacing_and_align(ch, before_pt=0, after_pt=(1.5 if nxt_has_num else 6.0), line_mult=1.08, align="left", keep_next=True)
            for old_ind in pPr.findall(qn("w:ind")):
                pPr.remove(old_ind)
            ind = OxmlElement("w:ind")
            ind.set(qn("w:left"), "280")
            ind.set(qn("w:hanging"), "280")
            pPr.append(ind)
            set_p_rpr_font(ch, 10.5)
            for r_el in ch.findall(qn("w:r")):
                set_run_font(r_el, 10.5, bold=None)
        else:
            if convert_prefix_to_tab_hanging(ch):
                stats["aligned_lists"] += 1
            # Preserve existing center/right alignment if set
            existing_jc = None
            if pPr is not None and pPr.find(qn("w:jc")) is not None:
                existing_jc = pPr.find(qn("w:jc")).get(qn("w:val"))
            set_p_spacing_and_align(ch, before_pt=0, after_pt=3.5, line_mult=1.12, align=existing_jc, keep_next=False)
            set_p_rpr_font(ch, 10.5)
            for r_el in ch.findall(qn("w:r")):
                set_run_font(r_el, 10.5, bold=None)

    # Collapse consecutive empty top-level paragraphs (ignoring paragraphs with page breaks or images)
    def is_plain_empty_p(el):
        if el.tag != qn("w:p"):
            return False
        if get_p_text(el).strip() != "":
            return False
        if el.findall(".//" + qn("w:drawing")) or el.findall(".//" + qn("w:pict")):
            return False
        for br in el.findall(".//" + qn("w:br")):
            if br.get(qn("w:type")) == "page":
                return False
        return True

    cur_els = [c for c in list(body) if c.tag != qn("w:sectPr")]
    k = 0
    while k < len(cur_els):
        el = cur_els[k]
        if is_plain_empty_p(el):
            for br in list(el.findall(".//" + qn("w:br"))):
                par = br.getparent()
                if par is not None:
                    par.remove(br)
            m = k + 1
            while m < len(cur_els) and is_plain_empty_p(cur_els[m]):
                body.remove(cur_els[m])
                m += 1
            is_last = (m == len(cur_els))
            if is_last:
                set_p_spacing_and_align(el, before_pt=0, after_pt=0, line_mult=1.0, align="left", keep_next=False)
                set_p_rpr_font(el, 2.0)
            else:
                set_p_spacing_and_align(el, before_pt=0, after_pt=4.0, line_mult=1.0, align="left", keep_next=False)
                set_p_rpr_font(el, 6.0)
            k = m
        else:
            k += 1

    tmp_stage = docx_path + ".stage_offline.docx"
    doc.save(tmp_stage)

    # 5. Clean Comments to 0 via Word COM & Save Final File
    import win32com.client as win32

    word = win32.Dispatch("Word.Application")
    word.Visible = False
    word.DisplayAlerts = 0
    try:
        word.AutomationSecurity = 3
        word.Options.SaveNormalPrompt = False
    except Exception:
        pass

    wdoc = None
    try:
        wdoc = word.Documents.Open(
            os.path.abspath(tmp_stage),
            ConfirmConversions=False,
            ReadOnly=False,
            AddToRecentFiles=False,
            NoEncodingDialog=True,
        )
        if wdoc.Comments.Count > 0:
            wdoc.DeleteAllComments()
        wdoc.SaveAs2(os.path.abspath(docx_path), FileFormat=12)
    finally:
        if wdoc is not None:
            wdoc.Close(False)
        if word.Documents.Count == 0:
            word.Quit(0)
        if os.path.exists(tmp_stage):
            try:
                os.remove(tmp_stage)
            except OSError:
                pass

    with zipfile.ZipFile(docx_path, "r") as z:
        rem_comments = [n for n in z.namelist() if "comment" in n.lower()]
    stats["remaining_comment_files"] = len(rem_comments)
    stats["backup_file"] = backup_file
    return stats


# ==============================================================================
# CLI & WINDOWS FILE PICKER ENTRY POINT
# ==============================================================================

def pick_files_gui():
    import tkinter as tk
    from tkinter import filedialog

    root = tk.Tk()
    root.withdraw()
    root.attributes("-topmost", True)
    paths = filedialog.askopenfilenames(
        title="Pilih File Word (.docx) yang Ingin Dirapikan (Standar Format Word)",
        filetypes=[("Dokumen Microsoft Word", "*.docx")],
    )
    root.destroy()
    return list(paths)


def show_msg_gui(title, message, is_error=False):
    try:
        import tkinter as tk
        from tkinter import messagebox

        root = tk.Tk()
        root.withdraw()
        root.attributes("-topmost", True)
        if is_error:
            messagebox.showerror(title, message)
        else:
            messagebox.showinfo(title, message)
        root.destroy()
    except Exception:
        pass


def main():
    print("==============================================================")
    print("   STANDAR FORMAT WORD - OFFLINE AUTO FORMATTER (.DOCX)       ")
    print("==============================================================")

    args = [a for a in sys.argv[1:] if not a.startswith("--")]
    no_gui = "--no-gui" in sys.argv[1:]

    if not args:
        if no_gui:
            print("Gunakan: python standar_format_word_offline.py <path_file.docx>")
            sys.exit(1)
        print("Membuka jendela pilih file Word (.docx)...")
        files = pick_files_gui()
        if not files:
            print("Batal: Tidak ada file yang dipilih.")
            sys.exit(0)
    else:
        files = args

    success_summary = []
    errors = []

    for idx, fp in enumerate(files, 1):
        print(f"\n[{idx}/{len(files)}] Memproses: {fp}")
        try:
            st = format_docx_file(fp)
            print(f"  -> SUKSES!")
            print(f"     - Tabel dirapikan   : {st['data_tables']} tabel data ({st['borderless_tables']} tabel KOP/borderless dipertahankan)")
            print(f"     - Spasi ekstra hapus: {st['removed_empty_cell_paras']} paragraf kosong")
            print(f"     - Poin rata huruf 1 : {st['aligned_lists']} poin")
            print(f"     - Sisa file comment : {st['remaining_comment_files']} (0 comments)")
            print(f"     - Backup aman       : {st['backup_file']}")
            success_summary.append(os.path.basename(fp))
        except Exception as e:
            err_txt = f"{os.path.basename(fp)}: {e}"
            print(f"  -> GAGAL: {e}")
            traceback.print_exc()
            errors.append(err_txt)

    print("\n==============================================================")
    if errors:
        msg = (
            f"Berhasil: {len(success_summary)} file\n"
            f"Gagal: {len(errors)} file\n\n"
            + "\n\n".join(errors)
        )
        print(msg)
        if not no_gui:
            show_msg_gui("Standar Format Word - Selesai dengan Catatan", msg, is_error=True)
        sys.exit(1)
    else:
        msg = (
            f"Selesai! {len(success_summary)} file berhasil dirapikan & dibersihkan (0 comments):\n\n"
            + "\n".join(f"• {fn}" for fn in success_summary)
            + "\n\nBackup file asli tersimpan aman di folder Backup_Word."
        )
        print(msg)
        if not no_gui:
            show_msg_gui("Standar Format Word - Sukses!", msg, is_error=False)


if __name__ == "__main__":
    main()
