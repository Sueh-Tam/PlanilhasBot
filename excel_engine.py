import csv
from decimal import Decimal, InvalidOperation
import math
import os
import posixpath
import re
import subprocess
import tempfile
import zipfile
import xml.etree.ElementTree as ET
from xml.sax.saxutils import escape


_INVALID_XML_CHARS_RE = re.compile(r'[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]')
_INVALID_SHEET_CHARS_RE = re.compile(r'[\[\]:*?/\\]')


def _sanitize_xml_text(text: str) -> str:
    if text is None:
        return ""
    return _INVALID_XML_CHARS_RE.sub("", str(text))


def _sanitize_sheet_name(name: str, used_names: set) -> str:
    cleaned = _INVALID_SHEET_CHARS_RE.sub("_", str(name)).strip()
    if not cleaned:
        cleaned = "Planilha"
    cleaned = cleaned[:31]
    base = cleaned
    counter = 1
    while cleaned.lower() in used_names:
        suffix = f"_{counter}"
        cleaned = f"{base[:31 - len(suffix)]}{suffix}"
        counter += 1
    used_names.add(cleaned.lower())
    return cleaned


def _local_tag(tag: str) -> str:
    if "}" in tag:
        return tag.split("}", 1)[1]
    return tag


def _col_idx_to_letters(col_idx_1based: int) -> str:
    res = []
    idx = col_idx_1based
    while idx > 0:
        idx, rem = divmod(idx - 1, 26)
        res.append(chr(65 + rem))
    return "".join(reversed(res))


def _parse_cell_ref(cell_ref: str):
    m = re.match(r"^([A-Za-z]+)([0-9]+)$", cell_ref.strip())
    if not m:
        return None, None
    letters, row_str = m.groups()
    col_idx = 0
    for ch in letters.upper():
        col_idx = col_idx * 26 + (ord(ch) - ord("A") + 1)
    return int(row_str), col_idx - 1


def _extract_si_text(elem) -> str:
    """Extrai texto de elementos <si> ou <is>, ignorando guias fonéticas <rPh>."""
    texts = []
    for child in elem:
        tag = _local_tag(child.tag)
        if tag == "t":
            texts.append(child.text or "")
        elif tag == "r":
            for sub in child:
                if _local_tag(sub.tag) == "t":
                    texts.append(sub.text or "")
    return "".join(texts)


def _clean_numeric_text(val_text: str) -> str:
    if val_text is None:
        return ""
    s = val_text.strip()
    if not s:
        return ""
    # Remove sufixo .0 / .00 ou zeros longos de float, preservando separador de milhar como "1.000"
    m_dec = re.match(r"^(-?\d+)\.(0+)$", s)
    if m_dec:
        int_part, zeros = m_dec.groups()
        if not (len(zeros) == 3 and 1 <= len(int_part.lstrip("-")) <= 3):
            return int_part
    # Notação científica ou ruído de ponto flutuante IEEE-754 (ex: "1.063511E+6", "1063511.0000000001")
    if re.match(r"^-?\d+(\.\d+)?[eE][+-]?\d+$", s):
        try:
            d = Decimal(s)
            rounded = d.to_integral_value()
            if abs(d - rounded) < Decimal("1e-7"):
                return str(int(rounded))
        except (InvalidOperation, ValueError):
            pass
    elif re.match(r"^-?\d+\.\d{7,}$", s):
        try:
            d = Decimal(s)
            rounded = d.to_integral_value()
            if abs(d - rounded) < Decimal("1e-7"):
                return str(int(rounded))
        except (InvalidOperation, ValueError):
            pass
    return s


class MiniXLSX:
    """Leitor e gravador .xlsx sem dependências externas (usa apenas biblioteca padrão Python)."""

    STYLE_NORMAL = 0
    STYLE_HEADER = 1
    STYLE_STATUS_BOTH = 2
    STYLE_STATUS_P1 = 3
    STYLE_STATUS_P2 = 4
    STYLE_STATUS_EMPTY = 5
    STYLE_BOLD = 6
    STYLE_NOT_FOUND_RED = 7
    STYLE_DATAFLEX_YELLOW = 8

    @staticmethod
    def _find_zip_entry(namelist_lower: dict, path: str) -> str | None:
        norm = posixpath.normpath(path.replace("\\", "/")).lstrip("/")
        return namelist_lower.get(norm.lower())

    @staticmethod
    def list_sheets(file_path: str) -> list:
        with zipfile.ZipFile(file_path, "r") as zf:
            namelist_lower = {n.lower(): n for n in zf.namelist()}
            wb_entry = MiniXLSX._find_zip_entry(namelist_lower, "xl/workbook.xml")
            if not wb_entry:
                raise ValueError("Arquivo .xlsx inválido: xl/workbook.xml não encontrado.")
            wb_tree = ET.fromstring(zf.read(wb_entry))
            names = []
            for elem in wb_tree.iter():
                if _local_tag(elem.tag) == "sheet":
                    name = elem.attrib.get("name")
                    if name:
                        names.append(name)
            return names

    @staticmethod
    def read_sheet(file_path: str, sheet_name: str = None, return_styles: bool = False) -> tuple:
        """
        Lê uma aba específica (ou a primeira aba) de um arquivo .xlsx.
        Retorna (sheet_name_lida, lista_de_linhas) ou
        (sheet_name_lida, lista_de_linhas, lista_de_estilos) se return_styles=True.
        """
        with zipfile.ZipFile(file_path, "r") as zf:
            namelist = set(zf.namelist())
            namelist_lower = {n.lower(): n for n in namelist}

            # 1. Shared Strings
            shared_strings = []
            ss_entry = MiniXLSX._find_zip_entry(namelist_lower, "xl/sharedStrings.xml")
            if ss_entry:
                ss_tree = ET.fromstring(zf.read(ss_entry))
                for elem in ss_tree.iter():
                    if _local_tag(elem.tag) == "si":
                        shared_strings.append(_extract_si_text(elem))

            # 2. Workbook sheets
            wb_entry = MiniXLSX._find_zip_entry(namelist_lower, "xl/workbook.xml")
            if not wb_entry:
                raise ValueError("Arquivo .xlsx inválido: xl/workbook.xml não encontrado.")
            wb_tree = ET.fromstring(zf.read(wb_entry))
            sheets_info = []
            for elem in wb_tree.iter():
                if _local_tag(elem.tag) == "sheet":
                    s_name = elem.attrib.get("name", "Planilha")
                    r_id = None
                    for attr_k, attr_v in elem.attrib.items():
                        if _local_tag(attr_k) == "id":
                            r_id = attr_v
                            break
                    sheets_info.append((s_name, r_id))

            if not sheets_info:
                raise ValueError("Nenhuma aba encontrada no arquivo .xlsx.")

            # 3. Relationships
            rel_map = {}
            rels_entry = MiniXLSX._find_zip_entry(namelist_lower, "xl/_rels/workbook.xml.rels")
            if rels_entry:
                rels_tree = ET.fromstring(zf.read(rels_entry))
                for rel in rels_tree:
                    rid = rel.attrib.get("Id")
                    target = rel.attrib.get("Target", "")
                    if rid and target:
                        target_clean = target.replace("\\", "/").lstrip("/")
                        if not target_clean.lower().startswith("xl/"):
                            target_clean = "xl/" + target_clean
                        target_clean = posixpath.normpath(target_clean)
                        resolved = MiniXLSX._find_zip_entry(namelist_lower, target_clean)
                        rel_map[rid] = resolved or target_clean

            # Choose target sheet
            chosen_name, chosen_rid = sheets_info[0]
            if sheet_name is not None:
                for s_name, r_id in sheets_info:
                    if s_name == sheet_name:
                        chosen_name, chosen_rid = s_name, r_id
                        break

            target_path = rel_map.get(chosen_rid)
            if not target_path or target_path not in namelist:
                # Fallback to first worksheet file
                ws_candidates = sorted(n for n in namelist if n.lower().startswith("xl/worksheets/sheet") and n.lower().endswith(".xml"))
                if not ws_candidates:
                    raise ValueError(f"Conteúdo da aba '{chosen_name}' não encontrado.")
                target_path = ws_candidates[0]

            # 4. Parse Worksheet XML
            ws_tree = ET.fromstring(zf.read(target_path))
            parsed_rows = []
            parsed_styles = []
            global_max_col = 0

            for elem in ws_tree.iter():
                if _local_tag(elem.tag) != "row":
                    continue

                row_cells = {}
                row_styles = {}
                max_col_in_row = -1
                seq_col = 0

                for c in elem:
                    if _local_tag(c.tag) != "c":
                        continue

                    ref = c.attrib.get("r", "")
                    if ref:
                        _, c_idx = _parse_cell_ref(ref)
                        if c_idx is None:
                            c_idx = seq_col
                    else:
                        c_idx = seq_col
                    seq_col = c_idx + 1

                    if c_idx > max_col_in_row:
                        max_col_in_row = c_idx

                    s_attr = c.attrib.get("s", "0")
                    row_styles[c_idx] = int(s_attr) if s_attr.isdigit() else 0

                    cell_type = c.attrib.get("t", "")
                    val = ""

                    if cell_type == "s":
                        v_el = next((ch for ch in c if _local_tag(ch.tag) == "v"), None)
                        if v_el is not None and v_el.text:
                            try:
                                idx = int(v_el.text.strip())
                                if 0 <= idx < len(shared_strings):
                                    val = shared_strings[idx]
                            except ValueError:
                                val = v_el.text
                    elif cell_type == "inlineStr":
                        is_el = next((ch for ch in c if _local_tag(ch.tag) == "is"), None)
                        if is_el is not None:
                            val = _extract_si_text(is_el)
                        else:
                            texts = [ch.text or "" for ch in c.iter() if _local_tag(ch.tag) == "t"]
                            val = "".join(texts)
                    elif cell_type == "str":
                        v_el = next((ch for ch in c if _local_tag(ch.tag) == "v"), None)
                        if v_el is not None and v_el.text is not None:
                            val = v_el.text
                    elif cell_type == "b":
                        v_el = next((ch for ch in c if _local_tag(ch.tag) == "v"), None)
                        if v_el is not None and v_el.text is not None:
                            val = "VERDADEIRO" if v_el.text.strip() == "1" else "FALSO"
                    elif cell_type == "e":
                        v_el = next((ch for ch in c if _local_tag(ch.tag) == "v"), None)
                        if v_el is not None and v_el.text is not None:
                            val = v_el.text
                    else:
                        v_el = next((ch for ch in c if _local_tag(ch.tag) == "v"), None)
                        if v_el is not None and v_el.text is not None:
                            val = _clean_numeric_text(v_el.text)

                    row_cells[c_idx] = val

                if max_col_in_row >= 0:
                    if max_col_in_row + 1 > global_max_col:
                        global_max_col = max_col_in_row + 1
                    row_list = [row_cells.get(i, "") for i in range(max_col_in_row + 1)]
                    st_list = [row_styles.get(i, 0) for i in range(max_col_in_row + 1)]
                    # Skip completely empty rows
                    if any(str(x).strip() != "" for x in row_list):
                        parsed_rows.append(row_list)
                        parsed_styles.append(st_list)

            # Pad all rows to global_max_col
            for r in parsed_rows:
                if len(r) < global_max_col:
                    r.extend([""] * (global_max_col - len(r)))
            for s_row in parsed_styles:
                if len(s_row) < global_max_col:
                    s_row.extend([0] * (global_max_col - len(s_row)))

            if return_styles:
                return chosen_name, parsed_rows, parsed_styles
            return chosen_name, parsed_rows

    @staticmethod
    def write_workbook(file_path: str, sheets_spec: list):
        """
        Escreve um arquivo .xlsx formatado com estilos, cabeçalho congelado, filtro automático e largura de coluna ajustada.
        sheets_spec: lista de dicts ou tuplas:
          {
            "name": "Nome da Aba",
            "rows": [[col1, col2, ...], ...],
            "style_fn": optional callable(row_idx_0based, col_idx_0based, value) -> style_id,
            "freeze_header": bool (default True),
            "autofilter": bool (default True),
          }
        """
        used_names = set()
        normalized_specs = []
        for spec in sheets_spec:
            safe_name = _sanitize_sheet_name(spec["name"], used_names)
            normalized_specs.append({
                "name": safe_name,
                "rows": spec["rows"],
                "style_fn": spec.get("style_fn"),
                "freeze_header": spec.get("freeze_header", True),
                "autofilter": spec.get("autofilter", True),
            })

        with zipfile.ZipFile(file_path, "w", zipfile.ZIP_DEFLATED) as zf:
            # 1. _rels/.rels
            zf.writestr(
                "_rels/.rels",
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">\n'
                '  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>\n'
                "</Relationships>",
            )

            # 2. Content Types, Workbook, Workbook Rels
            ct_parts = [
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
                '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">',
                '  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>',
                '  <Default Extension="xml" ContentType="application/xml"/>',
                '  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>',
                '  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>',
            ]
            wb_rels_parts = [
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">',
            ]
            wb_sheets_parts = [
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
                '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
                'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">',
                "  <sheets>",
            ]

            for idx, spec in enumerate(normalized_specs, 1):
                part_name = f"/xl/worksheets/sheet{idx}.xml"
                rel_id = f"rId{idx}"
                ct_parts.append(
                    f'  <Override PartName="{part_name}" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
                )
                wb_rels_parts.append(
                    f'  <Relationship Id="{rel_id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet{idx}.xml"/>'
                )
                wb_sheets_parts.append(
                    f'    <sheet name="{escape(spec["name"])}" sheetId="{idx}" r:id="{rel_id}"/>'
                )

            styles_rel_id = f"rId{len(normalized_specs) + 1}"
            wb_rels_parts.append(
                f'  <Relationship Id="{styles_rel_id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
            )

            ct_parts.append("</Types>")
            wb_rels_parts.append("</Relationships>")
            wb_sheets_parts.append("  </sheets>")
            wb_sheets_parts.append("</workbook>")

            zf.writestr("[Content_Types].xml", "\n".join(ct_parts))
            zf.writestr("xl/_rels/workbook.xml.rels", "\n".join(wb_rels_parts))
            zf.writestr("xl/workbook.xml", "\n".join(wb_sheets_parts))

            # 3. xl/styles.xml
            styles_xml = (
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
                '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">\n'
                '  <fonts count="9">\n'
                '    <font><name val="Calibri"/><sz val="11"/><color rgb="FF1F2937"/></font>\n'
                '    <font><b/><name val="Calibri"/><sz val="11"/><color rgb="FFFFFFFF"/></font>\n'
                '    <font><b/><name val="Calibri"/><sz val="11"/><color rgb="FF155724"/></font>\n'
                '    <font><b/><name val="Calibri"/><sz val="11"/><color rgb="FF0C5460"/></font>\n'
                '    <font><b/><name val="Calibri"/><sz val="11"/><color rgb="FF856404"/></font>\n'
                '    <font><b/><name val="Calibri"/><sz val="11"/><color rgb="FF383D41"/></font>\n'
                '    <font><b/><name val="Calibri"/><sz val="11"/><color rgb="FF111827"/></font>\n'
                '    <font><b/><name val="Calibri"/><sz val="11"/><color rgb="FF9C0006"/></font>\n'
                '    <font><b/><name val="Calibri"/><sz val="11"/><color rgb="FF9C6500"/></font>\n'
                '  </fonts>\n'
                '  <fills count="9">\n'
                '    <fill><patternFill patternType="none"/></fill>\n'
                '    <fill><patternFill patternType="gray125"/></fill>\n'
                '    <fill><patternFill patternType="solid"><fgColor rgb="FF1E3A5F"/></patternFill></fill>\n'
                '    <fill><patternFill patternType="solid"><fgColor rgb="FFD4EDDA"/></patternFill></fill>\n'
                '    <fill><patternFill patternType="solid"><fgColor rgb="FFD1ECF1"/></patternFill></fill>\n'
                '    <fill><patternFill patternType="solid"><fgColor rgb="FFFFF3CD"/></patternFill></fill>\n'
                '    <fill><patternFill patternType="solid"><fgColor rgb="FFE2E3E5"/></patternFill></fill>\n'
                '    <fill><patternFill patternType="solid"><fgColor rgb="FFFFC7CE"/></patternFill></fill>\n'
                '    <fill><patternFill patternType="solid"><fgColor rgb="FFFFEB9C"/></patternFill></fill>\n'
                '  </fills>\n'
                '  <borders count="2">\n'
                '    <border><left/><right/><top/><bottom/><diagonal/></border>\n'
                '    <border>\n'
                '      <left style="thin"><color rgb="FFD1D5DB"/></left>\n'
                '      <right style="thin"><color rgb="FFD1D5DB"/></right>\n'
                '      <top style="thin"><color rgb="FFD1D5DB"/></top>\n'
                '      <bottom style="thin"><color rgb="FFD1D5DB"/></bottom>\n'
                '      <diagonal/>\n'
                '    </border>\n'
                '  </borders>\n'
                '  <cellStyleXfs count="1">\n'
                '    <xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>\n'
                '  </cellStyleXfs>\n'
                '  <cellXfs count="9">\n'
                '    <xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1"><alignment vertical="center"/></xf>\n'
                '    <xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>\n'
                '    <xf numFmtId="0" fontId="2" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center"/></xf>\n'
                '    <xf numFmtId="0" fontId="3" fillId="4" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center"/></xf>\n'
                '    <xf numFmtId="0" fontId="4" fillId="5" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center"/></xf>\n'
                '    <xf numFmtId="0" fontId="5" fillId="6" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center"/></xf>\n'
                '    <xf numFmtId="0" fontId="6" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1"><alignment vertical="center"/></xf>\n'
                '    <xf numFmtId="0" fontId="7" fillId="7" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center"/></xf>\n'
                '    <xf numFmtId="0" fontId="8" fillId="8" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center"/></xf>\n'
                '  </cellXfs>\n'
                '  <cellStyles count="1">\n'
                '    <cellStyle name="Normal" xfId="0" builtinId="0"/>\n'
                '  </cellStyles>\n'
                '</styleSheet>'
            )
            zf.writestr("xl/styles.xml", styles_xml)

            # 4. Write each worksheet
            for idx, spec in enumerate(normalized_specs, 1):
                rows = spec["rows"]
                style_fn = spec["style_fn"]
                freeze_header = spec["freeze_header"]
                autofilter = spec["autofilter"]

                max_cols = max((len(r) for r in rows), default=1)
                col_widths = [12] * max_cols
                for r_idx, row in enumerate(rows):
                    for c_idx, val in enumerate(row):
                        txt = str(val) if val is not None else ""
                        # Estimate width
                        w = min(55, max(10, len(txt) + (5 if r_idx == 0 else 3)))
                        if w > col_widths[c_idx]:
                            col_widths[c_idx] = w

                lines = [
                    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
                    '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">',
                ]

                if freeze_header and len(rows) > 0:
                    lines.extend([
                        "  <sheetViews>",
                        '    <sheetView workbookViewId="0">',
                        '      <pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>',
                        "    </sheetView>",
                        "  </sheetViews>",
                    ])

                lines.append("  <cols>")
                for c_idx, width in enumerate(col_widths, 1):
                    lines.append(f'    <col min="{c_idx}" max="{c_idx}" width="{width}" customWidth="1"/>')
                lines.append("  </cols>")

                lines.append("  <sheetData>")
                for r_idx_0, row in enumerate(rows):
                    r_num = r_idx_0 + 1
                    row_cells = []
                    for c_idx_0, val in enumerate(row):
                        cell_ref = f"{_col_idx_to_letters(c_idx_0 + 1)}{r_num}"
                        if style_fn is not None:
                            s_id = style_fn(r_idx_0, c_idx_0, val)
                        else:
                            s_id = 1 if r_idx_0 == 0 else 0

                        s_attr = f' s="{s_id}"' if s_id else ' s="0"'

                        if val is None or val == "":
                            row_cells.append(f'<c r="{cell_ref}"{s_attr}/>')
                        elif isinstance(val, (int, float)) and not isinstance(val, bool) and math.isfinite(val):
                            row_cells.append(f'<c r="{cell_ref}"{s_attr}><v>{val}</v></c>')
                        else:
                            safe_text = escape(_sanitize_xml_text(str(val)))
                            row_cells.append(
                                f'<c r="{cell_ref}" t="inlineStr"{s_attr}><is><t xml:space="preserve">{safe_text}</t></is></c>'
                            )
                    ht = ' ht="22" customHeight="1"' if r_idx_0 == 0 else ""
                    lines.append(f'    <row r="{r_num}"{ht}>' + "".join(row_cells) + "</row>")

                lines.append("  </sheetData>")

                if autofilter and len(rows) > 0 and max_cols > 0:
                    last_col = _col_idx_to_letters(max_cols)
                    last_row = len(rows)
                    lines.append(f'  <autoFilter ref="A1:{last_col}{last_row}"/>')

                lines.append("</worksheet>")
                zf.writestr(f"xl/worksheets/sheet{idx}.xml", "\n".join(lines))


class SpreadsheetIO:
    """Interface unificada de leitura e escrita para .xlsx, .csv e fallback de .xls via Excel COM."""

    _xls_cache = {}

    @staticmethod
    def _convert_xls_via_excel_com(xls_path: str) -> str:
        """Tenta converter .xls legado para .xlsx temporário usando Excel COM no Windows."""
        abs_path = os.path.abspath(xls_path)
        mtime = os.path.getmtime(abs_path) if os.path.exists(abs_path) else 0
        cached = SpreadsheetIO._xls_cache.get(abs_path)
        if cached and cached[0] == mtime and os.path.exists(cached[1]):
            return cached[1]

        tmp_dir = tempfile.mkdtemp(prefix="planilhasbot_")
        out_xlsx = os.path.join(tmp_dir, "converted.xlsx")
        abs_in = abs_path.replace("'", "''")
        abs_out = os.path.abspath(out_xlsx).replace("'", "''")

        ps_script = (
            "$excel = $null; $wb = $null; "
            "try { "
            "$excel = New-Object -ComObject Excel.Application; "
            "$excel.Visible = $false; "
            "$excel.DisplayAlerts = $false; "
            f"$wb = $excel.Workbooks.Open('{abs_in}', 0, $true); "
            f"$wb.SaveAs('{abs_out}', 51); "
            "} finally { "
            "if ($wb) { $wb.Close($false) }; "
            "if ($excel) { $excel.Quit() }; "
            "}"
        )
        res = subprocess.run(
            ["powershell", "-NoProfile", "-Command", ps_script],
            capture_output=True,
            text=True,
            timeout=30,
        )
        if res.returncode != 0 or not os.path.exists(out_xlsx):
            raise RuntimeError(
                "Não foi possível ler o arquivo .xls legado automaticamente. "
                "Por favor, salve-o no Excel como .xlsx ou .csv (UTF-8 / Separado por ponto e vírgula)."
            )
        SpreadsheetIO._xls_cache[abs_path] = (mtime, out_xlsx)
        return out_xlsx

    @staticmethod
    def get_sheets(file_path: str) -> list:
        ext = os.path.splitext(file_path)[1].lower()
        if ext == ".xlsx":
            return MiniXLSX.list_sheets(file_path)
        elif ext in (".csv", ".txt"):
            return ["CSV"]
        elif ext == ".xls":
            tmp_xlsx = SpreadsheetIO._convert_xls_via_excel_com(file_path)
            return MiniXLSX.list_sheets(tmp_xlsx)
        else:
            raise ValueError(f"Formato de arquivo não suportado: {ext}. Use .xlsx ou .csv.")

    @staticmethod
    def read_table(file_path: str, sheet_name: str = None) -> tuple:
        """
        Lê o arquivo e retorna (headers_unique, data_rows_as_lists, active_sheet_name).
        """
        ext = os.path.splitext(file_path)[1].lower()
        raw_rows = []
        active_sheet = sheet_name or ""

        if ext == ".xlsx":
            active_sheet, raw_rows = MiniXLSX.read_sheet(file_path, sheet_name)
        elif ext == ".xls":
            tmp_xlsx = SpreadsheetIO._convert_xls_via_excel_com(file_path)
            active_sheet, raw_rows = MiniXLSX.read_sheet(tmp_xlsx, sheet_name)
        elif ext in (".csv", ".txt"):
            active_sheet = "CSV"
            raw_rows = SpreadsheetIO._read_csv(file_path)
        else:
            raise ValueError(f"Formato de arquivo não suportado: {ext}. Use .xlsx ou .csv.")

        if not raw_rows:
            raise ValueError("A planilha selecionada está vazia.")

        raw_headers = raw_rows[0]
        headers = SpreadsheetIO._deduplicate_headers(raw_headers)
        num_cols = len(headers)

        data_rows = []
        for row in raw_rows[1:]:
            padded = list(row[:num_cols])
            if len(padded) < num_cols:
                padded.extend([""] * (num_cols - len(padded)))
            if any(str(cell).strip() != "" for cell in padded):
                data_rows.append(padded)

        return headers, data_rows, active_sheet

    @staticmethod
    def _deduplicate_headers(raw_headers: list) -> list:
        seen = {}
        result = []
        for idx, h in enumerate(raw_headers):
            name = str(h).strip() if h is not None else ""
            if not name:
                name = f"Coluna_{idx + 1}"
            key = name
            if key in seen:
                seen[key] += 1
                result.append(f"{name} ({seen[key]})")
            else:
                seen[key] = 1
                result.append(name)
        return result

    @staticmethod
    def _read_csv(file_path: str) -> list:
        content = None
        for enc in ("utf-8-sig", "utf-8", "cp1252", "latin-1"):
            try:
                with open(file_path, "r", encoding=enc, newline="") as f:
                    content = f.read()
                break
            except UnicodeDecodeError:
                continue

        if content is None:
            raise ValueError("Não foi possível decodificar o arquivo CSV.")

        lines = [ln for ln in content.splitlines() if ln.strip() != ""]
        if not lines:
            return []

        sample = "\n".join(lines[:20])
        # Sniff delimiter
        delimiter = ";"
        try:
            dialect = csv.Sniffer().sniff(sample, delimiters=";,\t|")
            delimiter = dialect.delimiter
        except csv.Error:
            # Heuristic fallback: count ; vs ,
            first = lines[0]
            if first.count(";") >= first.count(","):
                delimiter = ";"
            else:
                delimiter = ","

        rows = []
        reader = csv.reader(lines, delimiter=delimiter)
        for row in reader:
            if any(c.strip() != "" for c in row):
                rows.append(row)
        return rows

    @staticmethod
    def write_csv(file_path: str, rows: list, delimiter: str = ";"):
        with open(file_path, "w", encoding="utf-8-sig", newline="") as f:
            writer = csv.writer(f, delimiter=delimiter)
            writer.writerows(rows)

    @staticmethod
    def write_xlsx(file_path: str, sheets_spec: list):
        MiniXLSX.write_workbook(file_path, sheets_spec)

    @staticmethod
    def read_result_file(file_path: str, active_sheet_name: str = None) -> dict:
        """
        Lê um arquivo de resultado (.xlsx ou .csv) gerado pelo bot ou compatível,
        extraindo abas, cabeçalhos, linhas de dados, estilos de destaque e KPIs do Resumo.
        """
        ext = os.path.splitext(file_path)[1].lower()
        if not os.path.exists(file_path):
            raise FileNotFoundError(f"Arquivo não encontrado: {file_path}")

        sheets = SpreadsheetIO.get_sheets(file_path)
        if not sheets:
            raise ValueError("O arquivo não possui abas para exibição.")

        # Verifica se existe aba 'Resumo' no arquivo para extrair estatísticas executivas
        resumo_sheet_name = None
        for s in sheets:
            if s.strip().lower() == "resumo":
                resumo_sheet_name = s
                break

        kpis = {
            "total_p1": "-",
            "total_p2": "-",
            "both": "-",
            "only1": "-",
            "only2": "-",
            "loc_sim": None,
            "loc_nao": None,
            "empty1": None,
            "empty2": None,
            "timestamp": "",
            "file1_name": "",
            "file2_name": "",
            "filter1_summary": "",
            "filter2_summary": "",
            "summary_table": [],
        }

        if resumo_sheet_name:
            try:
                if ext == ".xlsx":
                    _, raw_resumo = MiniXLSX.read_sheet(file_path, sheet_name=resumo_sheet_name)
                elif ext == ".xls":
                    tmp_xlsx = SpreadsheetIO._convert_xls_via_excel_com(file_path)
                    _, raw_resumo = MiniXLSX.read_sheet(tmp_xlsx, sheet_name=resumo_sheet_name)
                else:
                    raw_resumo = []
                kpis["summary_table"] = raw_resumo
                for r in raw_resumo[1:]:
                    if not r or len(r) < 2:
                        continue
                    desc = str(r[0]).strip().lower()
                    val = str(r[1]).strip()
                    if "total de linhas na planilha 1" in desc:
                        kpis["total_p1"] = val
                    elif "total de linhas na planilha 2" in desc:
                        kpis["total_p2"] = val
                    elif "duplicados entre as duas tabelas" in desc:
                        kpis["both"] = val
                    elif "exclusivos da planilha 1" in desc:
                        kpis["only1"] = val
                    elif "exclusivos da planilha 2" in desc:
                        kpis["only2"] = val
                    elif "localizado = sim" in desc:
                        kpis["loc_sim"] = val
                    elif "localizado = não" in desc or "localizado = nao" in desc:
                        kpis["loc_nao"] = val
                    elif "linhas sem plaqueta na planilha 1" in desc:
                        kpis["empty1"] = val
                    elif "linhas sem plaqueta na planilha 2" in desc:
                        kpis["empty2"] = val
                    elif "data / hora" in desc:
                        kpis["timestamp"] = val
                    elif "planilha 1 (arquivo)" in desc:
                        kpis["file1_name"] = val
                    elif "planilha 2 (arquivo)" in desc:
                        kpis["file2_name"] = val
                    elif "filtro da planilha 1" in desc:
                        kpis["filter1_summary"] = val
                    elif "filtro da planilha 2" in desc:
                        kpis["filter2_summary"] = val
            except Exception:
                pass

        # Determina a aba a ser exibida inicialmente
        chosen_sheet = None
        if active_sheet_name and active_sheet_name in sheets:
            chosen_sheet = active_sheet_name
        else:
            for s in ("Terceira Tabela (Geral)", "Terceira Tabela"):
                if s in sheets:
                    chosen_sheet = s
                    break
            if not chosen_sheet:
                non_resumo = [s for s in sheets if s.strip().lower() != "resumo"]
                chosen_sheet = non_resumo[0] if non_resumo else sheets[0]

        # Lê conteúdo da aba escolhida
        raw_styles = []
        if ext == ".xlsx":
            _, raw_rows, raw_styles = MiniXLSX.read_sheet(file_path, sheet_name=chosen_sheet, return_styles=True)
        elif ext == ".xls":
            tmp_xlsx = SpreadsheetIO._convert_xls_via_excel_com(file_path)
            _, raw_rows, raw_styles = MiniXLSX.read_sheet(tmp_xlsx, sheet_name=chosen_sheet, return_styles=True)
        else:
            raw_rows = SpreadsheetIO._read_csv(file_path)

        if not raw_rows:
            headers, data_rows = [], []
        else:
            headers = SpreadsheetIO._deduplicate_headers(raw_rows[0])
            num_cols = len(headers)
            data_rows = []
            for row in raw_rows[1:]:
                padded = list(row[:num_cols])
                if len(padded) < num_cols:
                    padded.extend([""] * (num_cols - len(padded)))
                data_rows.append(padded)

        # Mapeia colunas para detecção de destaques e contagens
        headers_lower = [h.strip().lower() for h in headers]
        loc_idx = None
        for cand in ("localizado",):
            if cand in headers_lower:
                loc_idx = headers_lower.index(cand)
                break

        orig_idx = None
        for cand in ("origem", "[p1] origem"):
            if cand in headers_lower:
                orig_idx = headers_lower.index(cand)
                break

        sit_idx = None
        for cand in ("situação", "situacao"):
            if cand in headers_lower:
                sit_idx = headers_lower.index(cand)
                break

        origin_col_idx = None
        for cand in ("tabela de origem", "origem da tabela"):
            if cand in headers_lower:
                origin_col_idx = headers_lower.index(cand)
                break

        red_rows = set()
        yellow_rows = set()

        for r_i, row in enumerate(data_rows, start=1):
            st_row = raw_styles[r_i] if r_i < len(raw_styles) else []
            is_red = (MiniXLSX.STYLE_NOT_FOUND_RED in st_row)
            is_yellow = (MiniXLSX.STYLE_DATAFLEX_YELLOW in st_row)

            if not is_red and loc_idx is not None and loc_idx < len(row):
                val_loc = str(row[loc_idx] or "").strip().lower()
                if val_loc in ("não", "nao"):
                    is_red = True

            if not is_yellow and orig_idx is not None and orig_idx < len(row):
                val_orig = str(row[orig_idx] or "").strip().lower()
                if val_orig == "dataflex":
                    is_yellow = True

            if is_red:
                red_rows.add(r_i)
            if is_yellow:
                yellow_rows.add(r_i)

        # Se não havia aba 'Resumo' (ex: arquivo CSV ou separado), calcula KPIs pelas linhas
        if not resumo_sheet_name and data_rows:
            if sit_idx is not None or origin_col_idx is not None:
                dups_cnt = 0
                o1_cnt = 0
                o2_cnt = 0
                for r in data_rows:
                    sit_text = str(r[sit_idx] if sit_idx is not None and sit_idx < len(r) else "").lower()
                    orig_text = str(r[origin_col_idx] if origin_col_idx is not None and origin_col_idx < len(r) else "").lower()
                    if "duplicado" in sit_text or "ambas" in orig_text:
                        dups_cnt += 1
                    elif "apenas p1" in sit_text or "planilha 1" in orig_text:
                        o1_cnt += 1
                    elif "apenas p2" in sit_text or "planilha 2" in orig_text:
                        o2_cnt += 1
                kpis["both"] = str(dups_cnt)
                kpis["only1"] = str(o1_cnt)
                kpis["only2"] = str(o2_cnt)
                kpis["total_p1"] = str(dups_cnt + o1_cnt)
                kpis["total_p2"] = str(dups_cnt + o2_cnt)

            if loc_idx is not None:
                sim_cnt = sum(1 for r in data_rows if loc_idx < len(r) and str(r[loc_idx] or "").strip().lower() == "sim")
                kpis["loc_sim"] = str(sim_cnt)
                kpis["loc_nao"] = str(len(red_rows))

        return {
            "file_path": file_path,
            "file_name": os.path.basename(file_path),
            "sheets": sheets,
            "active_sheet": chosen_sheet,
            "headers": headers,
            "rows": data_rows,
            "red_rows": red_rows,
            "yellow_rows": yellow_rows,
            "kpis": kpis,
            "has_resumo": bool(resumo_sheet_name),
        }
