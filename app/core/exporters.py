import base64
import math
import os
import struct
import zipfile
from datetime import datetime
from xml.sax.saxutils import escape

os.environ["OPENPYXL_LXML"] = "False"

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from PySide6.QtCore import QMarginsF, QSizeF
from PySide6.QtGui import QPageLayout, QPageSize, QPdfWriter, QTextDocument

try:
    from openpyxl.drawing.image import Image as XLImage
except ImportError:
    XLImage = None


RISK_COLORS = {
    "Bajo": "D1FAE5",
    "Moderado": "FEF3C7",
    "Importante": "FFEDD5",
    "Intolerable": "FEE2E2",
}


# ==============================================================================
# UTILIDADES DE DIMENSIONES Y PIE DE FIRMA DEL PREVENCIONISTA
# ==============================================================================
def _formatear_bloque_prevencionista(data: dict) -> str:
    """Construye el texto de firma con los datos guardados del profesional."""
    prev = data.get("prevencionista") or {}
    nombre = prev.get("prev_nombre", "").strip()
    if not nombre:
        return "\n\nNombre:\nRUT:\nReg. SEREMI/SNS:\nFirma:"

    lineas = [f"Nombre: {nombre}"]
    if prev.get("prev_titulo", "").strip():
        lineas.append(f"Cargo/Título: {prev['prev_titulo'].strip()}")
    if prev.get("prev_rut", "").strip():
        lineas.append(f"RUT: {prev['prev_rut'].strip()}")
    if prev.get("prev_registro", "").strip():
        lineas.append(f"Reg. SEREMI/SNS: {prev['prev_registro'].strip()}")
    lineas.append("\nFirma: ________________________")
    return "\n".join(lineas)


def _calcular_altura_fila(
    valores: list,
    col_widths: list[int],
    min_height: float = 42.0,
    line_height: float = 15.5,
) -> float:
    max_lines = 1
    for val, width in zip(valores, col_widths):
        texto = str(val or "")
        if not texto:
            continue
        ancho_util = max(6, width - 3)
        total_lines = 0
        for parrafo in texto.split("\n"):
            total_lines += max(1, math.ceil(len(parrafo) / ancho_util))
        if total_lines > max_lines:
            max_lines = total_lines

    return max(min_height, (max_lines * line_height) + 12.0)


def _leer_dimensiones_imagen(img_path: str) -> tuple[int, int] | None:
    try:
        with open(img_path, "rb") as f:
            header = f.read(32)
            if header.startswith(b"\x89PNG\r\n\x1a\n") and len(header) >= 24:
                w, h = struct.unpack(">II", header[16:24])
                return int(w), int(h)
            if header.startswith(b"\xff\xd8"):
                f.seek(2)
                while True:
                    byte = f.read(1)
                    if not byte:
                        break
                    while byte == b"\xff":
                        byte = f.read(1)
                    if not byte:
                        break
                    marker = byte[0]
                    if marker in (0xC0, 0xC1, 0xC2, 0xC3):
                        seg = f.read(7)
                        if len(seg) >= 7:
                            h, w = struct.unpack(">HH", seg[3:7])
                            return int(w), int(h)
                        break
                    elif marker in (0xD8, 0xD9):
                        continue
                    else:
                        length_bytes = f.read(2)
                        if len(length_bytes) < 2:
                            break
                        seg_len = struct.unpack(">H", length_bytes)[0]
                        f.seek(seg_len - 2, 1)
    except Exception:
        return None
    return None


def _calcular_tamano_proporcional(
    img_path: str, max_w: int = 135, max_h: int = 68
) -> tuple[int, int]:
    dims = _leer_dimensiones_imagen(img_path)
    if not dims or dims[0] <= 0 or dims[1] <= 0:
        return max_w, max_h
    orig_w, orig_h = dims
    ratio = min(max_w / orig_w, max_h / orig_h)
    return max(20, int(orig_w * ratio)), max(20, int(orig_h * ratio))


# ==============================================================================
# 1. EXPORTADOR EXCEL (.XLSX) PARA MATRIZ MIPER DS 44
# ==============================================================================
def exportar_miper_excel(
    data: dict, filepath: str, logo_path: str | None = None
) -> str:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Matriz MIPER DS 44"

    logo_real = logo_path or data.get("logo_path") or ""
    tiene_logo = bool(logo_real and os.path.isfile(logo_real) and XLImage is not None)

    font_title = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
    fill_header_dark = PatternFill("solid", fgColor="1E293B")
    fill_table_header = PatternFill("solid", fgColor="2563EB")
    font_table_header = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    font_meta_bold = Font(name="Calibri", size=10, bold=True, color="0F172A")
    font_meta_val = Font(name="Calibri", size=10, color="0F172A")
    font_cell = Font(name="Calibri", size=10, color="0F172A")

    thin_side = Side(style="thin", color="CBD5E1")
    border_cell = Border(
        left=thin_side, right=thin_side, top=thin_side, bottom=thin_side
    )

    titulo_txt = data.get(
        "titulo_matriz",
        "MATRIZ DE IDENTIFICACIÓN DE PELIGROS Y EVALUACIÓN DE RIESGOS (DS 44)",
    )
    normativa_txt = ", ".join(
        data.get("normativa_aplicable", ["DS N° 44", "DS N° 594", "Ley 16.744"])
    )

    if tiene_logo:
        ws.merge_cells("A1:B3")
        for r in (1, 2, 3):
            ws[f"A{r}"].border = border_cell
            ws[f"B{r}"].border = border_cell

        ws.merge_cells("C1:N1")
        ws["C1"] = titulo_txt
        ws["C1"].font = font_title
        ws["C1"].fill = fill_header_dark
        ws["C1"].alignment = Alignment(horizontal="center", vertical="center")

        ws["C2"] = "Empresa:"
        ws["C2"].font = font_meta_bold
        ws.merge_cells("D2:E2")
        ws["D2"] = data.get("empresa", "")
        ws["D2"].font = font_meta_val

        ws["F2"] = "Rubro:"
        ws["F2"].font = font_meta_bold
        ws.merge_cells("G2:H2")
        ws["G2"] = data.get("rubro", "")
        ws["G2"].font = font_meta_val

        ws.merge_cells("I2:J2")
        ws["I2"] = "Cargo Evaluado:"
        ws["I2"].font = font_meta_bold
        ws["I2"].alignment = Alignment(horizontal="right", vertical="center")
        ws.merge_cells("K2:L2")
        ws["K2"] = data.get("cargo_evaluado", "")
        ws["K2"].font = font_meta_val

        ws["M2"] = "Fecha:"
        ws["M2"].font = font_meta_bold
        ws["M2"].alignment = Alignment(horizontal="right", vertical="center")
        ws["N2"] = datetime.now().strftime("%d-%m-%Y")
        ws["N2"].font = font_meta_val

        ws.merge_cells("C3:D3")
        ws["C3"] = "Normativa Aplicable:"
        ws["C3"].font = font_meta_bold
        ws.merge_cells("E3:N3")
        ws["E3"] = normativa_txt
        ws["E3"].font = font_meta_val
        ws["E3"].alignment = Alignment(wrap_text=True, vertical="center")

        try:
            xl_img = XLImage(logo_real)
            w_px, h_px = _calcular_tamano_proporcional(logo_real, max_w=210, max_h=74)
            xl_img.width = w_px
            xl_img.height = h_px
            ws.add_image(xl_img, "A1")
        except Exception:
            pass
    else:
        ws.merge_cells("A1:N1")
        ws["A1"] = titulo_txt
        ws["A1"].font = font_title
        ws["A1"].fill = fill_header_dark
        ws["A1"].alignment = Alignment(horizontal="center", vertical="center")

        ws["A2"] = "Empresa:"
        ws["A2"].font = font_meta_bold
        ws.merge_cells("B2:C2")
        ws["B2"] = data.get("empresa", "")
        ws["B2"].font = font_meta_val

        ws["D2"] = "Rubro:"
        ws["D2"].font = font_meta_bold
        ws.merge_cells("E2:F2")
        ws["E2"] = data.get("rubro", "")
        ws["E2"].font = font_meta_val

        ws.merge_cells("G2:H2")
        ws["G2"] = "Cargo Evaluado:"
        ws["G2"].font = font_meta_bold
        ws["G2"].alignment = Alignment(horizontal="right", vertical="center")
        ws.merge_cells("I2:K2")
        ws["I2"] = data.get("cargo_evaluado", "")
        ws["I2"].font = font_meta_val

        ws["L2"] = "Fecha:"
        ws["L2"].font = font_meta_bold
        ws["L2"].alignment = Alignment(horizontal="right", vertical="center")
        ws["M2:N2"]
        ws["M2"] = datetime.now().strftime("%d-%m-%Y")
        ws["M2"].font = font_meta_val

        ws.merge_cells("A3:B3")
        ws["A3"] = "Normativa Aplicable:"
        ws["A3"].font = font_meta_bold
        ws.merge_cells("C3:N3")
        ws["C3"] = normativa_txt
        ws["C3"].font = font_meta_val
        ws["C3"].alignment = Alignment(wrap_text=True, vertical="center")

    ws.row_dimensions[1].height = 34
    ws.row_dimensions[2].height = 24
    ws.row_dimensions[3].height = 30

    headers = [
        "Proceso / Etapa",
        "Actividad / Tarea",
        "Peligro Identificado",
        "Riesgo Asociado",
        "Consecuencia Posible",
        "Enfoque Género / Psicosocial (Art. 7 DS 44)",
        "Prob.",
        "Sev.",
        "Nivel Riesgo",
        "1-2. Eliminación / Sustitución",
        "3. Control de Ingeniería",
        "4. Control Administrativo",
        "5. EPP Requeridos",
        "Responsable",
    ]

    col_widths = [18, 24, 24, 22, 22, 32, 8, 8, 14, 28, 28, 30, 26, 20]
    for i, width in enumerate(col_widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = width

    header_row = 5
    ws.row_dimensions[header_row].height = 30
    for col_idx, text in enumerate(headers, start=1):
        cell = ws.cell(row=header_row, column=col_idx, value=text)
        cell.font = font_table_header
        cell.fill = fill_table_header
        cell.alignment = Alignment(
            horizontal="center", vertical="center", wrap_text=True
        )
        cell.border = border_cell

    filas = data.get("filas", [])
    last_row = header_row
    for idx, fila in enumerate(filas, start=header_row + 1):
        last_row = idx
        epp_raw = fila.get("epp_requeridos", [])
        if isinstance(epp_raw, list):
            epp_texto = "\n".join(f"• {e}" for e in epp_raw)
        else:
            epp_texto = str(epp_raw)

        nivel = fila.get("nivel_riesgo_inicial", "Moderado")

        valores = [
            fila.get("proceso_o_etapa", ""),
            fila.get("actividad_o_tarea", ""),
            fila.get("peligro_identificado", ""),
            fila.get("riesgo_asociado", ""),
            fila.get("consecuencia_posible", ""),
            fila.get("consideracion_genero_ds44", ""),
            fila.get("probabilidad", ""),
            fila.get("severidad", ""),
            nivel,
            fila.get("medida_eliminacion_sustitucion", ""),
            fila.get("medida_control_ingenieria", ""),
            fila.get("medida_control_administrativo", ""),
            epp_texto,
            fila.get("responsable_implementacion", ""),
        ]

        ws.row_dimensions[idx].height = _calcular_altura_fila(valores, col_widths)

        for col_idx, val in enumerate(valores, start=1):
            cell = ws.cell(row=idx, column=col_idx, value=val)
            cell.font = font_cell
            cell.border = border_cell
            if col_idx in (7, 8, 9):
                cell.alignment = Alignment(
                    horizontal="center", vertical="center", wrap_text=True
                )
            else:
                cell.alignment = Alignment(
                    horizontal="left", vertical="top", wrap_text=True
                )

            if col_idx == 9 and nivel in RISK_COLORS:
                cell.fill = PatternFill("solid", fgColor=RISK_COLORS[nivel])
                cell.font = Font(name="Calibri", size=10, bold=True)

    sig_hdr_row = last_row + 2
    sig_body_row = sig_hdr_row + 1
    ws.row_dimensions[sig_hdr_row].height = 24
    ws.row_dimensions[sig_body_row].height = 76

    bloques_firma = [
        ("A", "D", "ELABORÓ (Prevención de Riesgos)", _formatear_bloque_prevencionista(data)),
        ("E", "I", "REVISÓ (Jefatura / Supervisión)", "\nNombre:\nCargo:\nFirma: ________________________"),
        ("J", "N", "APROBÓ (Gerencia / Representante Legal)", "\nNombre:\nCargo:\nFirma: ________________________"),
    ]
    for col_start, col_end, titulo_sig, texto_sig in bloques_firma:
        ws.merge_cells(f"{col_start}{sig_hdr_row}:{col_end}{sig_hdr_row}")
        ws.merge_cells(f"{col_start}{sig_body_row}:{col_end}{sig_body_row}")

        c_hdr = ws[f"{col_start}{sig_hdr_row}"]
        c_hdr.value = titulo_sig
        c_hdr.font = font_table_header
        c_hdr.fill = fill_header_dark
        c_hdr.alignment = Alignment(horizontal="center", vertical="center")

        c_body = ws[f"{col_start}{sig_body_row}"]
        c_body.value = texto_sig
        c_body.font = font_cell
        c_body.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)

        start_idx = openpyxl.utils.column_index_from_string(col_start)
        end_idx = openpyxl.utils.column_index_from_string(col_end)
        for c_i in range(start_idx, end_idx + 1):
            ws.cell(row=sig_hdr_row, column=c_i).border = border_cell
            ws.cell(row=sig_body_row, column=c_i).border = border_cell

    wb.save(filepath)
    return filepath


# ==============================================================================
# 1B. EXPORTADOR EXCEL (.XLSX) PARA MATRIZ LEY KARIN (LEY 21.643 / DS 21)
# ==============================================================================
def exportar_matriz_karin_excel(
    data: dict, filepath: str, logo_path: str | None = None
) -> str:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Matriz Riesgos Ley Karin"

    logo_real = logo_path or data.get("logo_path") or ""
    tiene_logo = bool(logo_real and os.path.isfile(logo_real) and XLImage is not None)

    font_title = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
    fill_header_dark = PatternFill("solid", fgColor="1E293B")
    fill_table_header = PatternFill("solid", fgColor="6D28D9")
    font_table_header = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    font_meta_bold = Font(name="Calibri", size=10, bold=True, color="0F172A")
    font_meta_val = Font(name="Calibri", size=10, color="0F172A")
    font_cell = Font(name="Calibri", size=10, color="0F172A")

    thin_side = Side(style="thin", color="CBD5E1")
    border_cell = Border(
        left=thin_side, right=thin_side, top=thin_side, bottom=thin_side
    )

    titulo_txt = data.get(
        "titulo_matriz",
        "MATRIZ DE RIESGOS PSICOSOCIALES, ACOSO Y VIOLENCIA EN EL TRABAJO (LEY 21.643 / DS 21)",
    )
    normativa_txt = ", ".join(
        data.get(
            "normativa_aplicable",
            ["Ley N° 21.643", "D.S. N° 21 Mintrab", "Circular SUSESO N° 3813"],
        )
    )

    if tiene_logo:
        ws.merge_cells("A1:B3")
        for r in (1, 2, 3):
            ws[f"A{r}"].border = border_cell
            ws[f"B{r}"].border = border_cell

        ws.merge_cells("C1:L1")
        ws["C1"] = titulo_txt
        ws["C1"].font = font_title
        ws["C1"].fill = fill_header_dark
        ws["C1"].alignment = Alignment(horizontal="center", vertical="center")

        ws["C2"] = "Empresa:"
        ws["C2"].font = font_meta_bold
        ws.merge_cells("D2:E2")
        ws["D2"] = data.get("empresa", "")
        ws["D2"].font = font_meta_val

        ws["F2"] = "Rubro:"
        ws["F2"].font = font_meta_bold
        ws["G2"] = data.get("rubro", "")
        ws["G2"].font = font_meta_val

        ws["H2"] = "Área / Cargo:"
        ws["H2"].font = font_meta_bold
        ws.merge_cells("I2:J2")
        ws["I2"] = data.get("area_o_cargo_evaluado", "")
        ws["I2"].font = font_meta_val

        ws["K2"] = "Fecha:"
        ws["K2"].font = font_meta_bold
        ws["L2"] = datetime.now().strftime("%d-%m-%Y")
        ws["L2"].font = font_meta_val

        ws.merge_cells("C3:D3")
        ws["C3"] = "Marco Legal:"
        ws["C3"].font = font_meta_bold
        ws.merge_cells("E3:L3")
        ws["E3"] = normativa_txt
        ws["E3"].font = font_meta_val
        ws["E3"].alignment = Alignment(wrap_text=True, vertical="center")

        try:
            xl_img = XLImage(logo_real)
            w_px, h_px = _calcular_tamano_proporcional(logo_real, max_w=210, max_h=74)
            xl_img.width = w_px
            xl_img.height = h_px
            ws.add_image(xl_img, "A1")
        except Exception:
            pass
    else:
        ws.merge_cells("A1:L1")
        ws["A1"] = titulo_txt
        ws["A1"].font = font_title
        ws["A1"].fill = fill_header_dark
        ws["A1"].alignment = Alignment(horizontal="center", vertical="center")

        ws["A2"] = "Empresa:"
        ws["A2"].font = font_meta_bold
        ws.merge_cells("B2:C2")
        ws["B2"] = data.get("empresa", "")
        ws["B2"].font = font_meta_val

        ws["D2"] = "Rubro:"
        ws["D2"].font = font_meta_bold
        ws.merge_cells("E2:F2")
        ws["E2"] = data.get("rubro", "")
        ws["E2"].font = font_meta_val

        ws["G2"] = "Área / Cargo:"
        ws["G2"].font = font_meta_bold
        ws.merge_cells("H2:J2")
        ws["H2"] = data.get("area_o_cargo_evaluado", "")
        ws["H2"].font = font_meta_val

        ws["K2"] = "Fecha:"
        ws["K2"].font = font_meta_bold
        ws["L2"] = datetime.now().strftime("%d-%m-%Y")
        ws["L2"].font = font_meta_val

        ws.merge_cells("A3:B3")
        ws["A3"] = "Marco Legal:"
        ws["A3"].font = font_meta_bold
        ws.merge_cells("C3:L3")
        ws["C3"] = normativa_txt
        ws["C3"].font = font_meta_val
        ws["C3"].alignment = Alignment(wrap_text=True, vertical="center")

    ws.row_dimensions[1].height = 34
    ws.row_dimensions[2].height = 24
    ws.row_dimensions[3].height = 30

    headers = [
        "Área / Puesto Evaluado",
        "Factor de Riesgo Psicosocial / Violencia",
        "Tipo de Conducta (Ley 21.643)",
        "Situación o Exposición Detectada",
        "Perspectiva de Género y Vulnerabilidad (DS 21)",
        "Prob.",
        "Sev.",
        "Nivel Riesgo",
        "Medidas Preventivas Organizacionales / Ambientales",
        "Medida de Resguardo Inmediata",
        "Responsable",
        "Periodicidad",
    ]

    col_widths = [20, 26, 22, 28, 30, 8, 8, 14, 34, 30, 20, 16]
    for i, width in enumerate(col_widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = width

    header_row = 5
    ws.row_dimensions[header_row].height = 30
    for col_idx, text in enumerate(headers, start=1):
        cell = ws.cell(row=header_row, column=col_idx, value=text)
        cell.font = font_table_header
        cell.fill = fill_table_header
        cell.alignment = Alignment(
            horizontal="center", vertical="center", wrap_text=True
        )
        cell.border = border_cell

    filas = data.get("filas_karin", [])
    last_row = header_row
    for idx, fila in enumerate(filas, start=header_row + 1):
        last_row = idx
        nivel = fila.get("nivel_riesgo_inicial", "Moderado")

        valores = [
            fila.get("area_o_puesto", ""),
            fila.get("factor_riesgo_psicosocial_violencia", ""),
            fila.get("tipo_conducta_o_manifestacion", ""),
            fila.get("situacion_riesgo_detectada", ""),
            fila.get("perspectiva_genero_y_vulnerabilidad", ""),
            fila.get("probabilidad", ""),
            fila.get("severidad", ""),
            nivel,
            fila.get("medidas_preventivas_organizacionales", ""),
            fila.get("medida_resguardo_inmediata", ""),
            fila.get("responsable_implementacion", ""),
            fila.get("periodicidad_control", ""),
        ]

        ws.row_dimensions[idx].height = _calcular_altura_fila(valores, col_widths)

        for col_idx, val in enumerate(valores, start=1):
            cell = ws.cell(row=idx, column=col_idx, value=val)
            cell.font = font_cell
            cell.border = border_cell
            if col_idx in (6, 7, 8):
                cell.alignment = Alignment(
                    horizontal="center", vertical="center", wrap_text=True
                )
            else:
                cell.alignment = Alignment(
                    horizontal="left", vertical="top", wrap_text=True
                )

            if col_idx == 8 and nivel in RISK_COLORS:
                cell.fill = PatternFill("solid", fgColor=RISK_COLORS[nivel])
                cell.font = Font(name="Calibri", size=10, bold=True)

    sig_hdr_row = last_row + 2
    sig_body_row = sig_hdr_row + 1
    ws.row_dimensions[sig_hdr_row].height = 24
    ws.row_dimensions[sig_body_row].height = 76

    bloques_firma = [
        ("A", "D", "ELABORÓ (Prevención de Riesgos)", _formatear_bloque_prevencionista(data)),
        ("E", "H", "REVISÓ (Comité Paritario / RR.HH.)", "\nNombre:\nCargo:\nFirma: ________________________"),
        ("I", "L", "APROBÓ (Gerencia / Representante Legal)", "\nNombre:\nCargo:\nFirma: ________________________"),
    ]
    for col_start, col_end, titulo_sig, texto_sig in bloques_firma:
        ws.merge_cells(f"{col_start}{sig_hdr_row}:{col_end}{sig_hdr_row}")
        ws.merge_cells(f"{col_start}{sig_body_row}:{col_end}{sig_body_row}")

        c_hdr = ws[f"{col_start}{sig_hdr_row}"]
        c_hdr.value = titulo_sig
        c_hdr.font = font_table_header
        c_hdr.fill = fill_header_dark
        c_hdr.alignment = Alignment(horizontal="center", vertical="center")

        c_body = ws[f"{col_start}{sig_body_row}"]
        c_body.value = texto_sig
        c_body.font = font_cell
        c_body.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)

        start_idx = openpyxl.utils.column_index_from_string(col_start)
        end_idx = openpyxl.utils.column_index_from_string(col_end)
        for c_i in range(start_idx, end_idx + 1):
            ws.cell(row=sig_hdr_row, column=c_i).border = border_cell
            ws.cell(row=sig_body_row, column=c_i).border = border_cell

    wb.save(filepath)
    return filepath


# ==============================================================================
# 2. CONSTRUCCIÓN WORD (.DOCX) NATIVA CON LOGO Y PIE DE FIRMA
# ==============================================================================
def _xml_runs(
    text: str, bold: bool = False, size_pt: float = 10.5, color: str = "0F172A"
) -> str:
    sz = int(size_pt * 2)
    b_tag = "<w:b/>" if bold else ""
    lines = str(text or "").split("\n")
    parts = []
    for i, line in enumerate(lines):
        if i > 0:
            parts.append("<w:br/>")
        parts.append(
            f'<w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/>'
            f'{b_tag}<w:color w:val="{color}"/><w:sz w:val="{sz}"/></w:rPr>'
            f'<w:t xml:space="preserve">{escape(line)}</w:t></w:r>'
        )
    return "".join(parts)


def _xml_paragraph(
    text: str,
    bold: bool = False,
    size_pt: float = 10.5,
    color: str = "0F172A",
    align: str = "left",
    space_before: int = 0,
    space_after: int = 100,
) -> str:
    runs = _xml_runs(text, bold=bold, size_pt=size_pt, color=color)
    return (
        f"<w:p><w:pPr>"
        f'<w:jc w:val="{align}"/>'
        f'<w:spacing w:before="{space_before}" w:after="{space_after}"/>'
        f"</w:pPr>{runs}</w:p>"
    )


def _xml_mixed_paragraph(
    segments: list[tuple[str, bool]], size_pt: float = 10.5, space_after: int = 100
) -> str:
    runs = "".join(
        _xml_runs(txt, bold=is_b, size_pt=size_pt) for txt, is_b in segments
    )
    return f'<w:p><w:pPr><w:spacing w:after="{space_after}"/></w:pPr>{runs}</w:p>'


def _xml_heading(text: str) -> str:
    return _xml_paragraph(
        text,
        bold=True,
        size_pt=11.5,
        color="1E293B",
        space_before=180,
        space_after=60,
    )


def _xml_bullet(text: str) -> str:
    return _xml_paragraph(f"•  {text}", size_pt=10.5, space_after=50)


def _xml_logo_paragraph(cx_emu: int, cy_emu: int) -> str:
    return (
        '<w:p><w:pPr><w:jc w:val="left"/><w:spacing w:after="80"/></w:pPr>'
        "<w:r><w:drawing>"
        '<wp:inline distT="0" distB="0" distL="0" distR="0">'
        f'<wp:extent cx="{cx_emu}" cy="{cy_emu}"/>'
        '<wp:docPr id="1" name="LogoEmpresa"/>'
        '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">'
        "<pic:pic>"
        '<pic:nvPicPr><pic:cNvPr id="0" name="logo"/><pic:cNvPicPr/></pic:nvPicPr>'
        '<pic:blipFill><a:blip r:embed="rId2"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>'
        f'<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{cx_emu}" cy="{cy_emu}"/></a:xfrm>'
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>'
        "</pic:pic></a:graphicData></a:graphic>"
        "</wp:inline></w:drawing></w:r></w:p>"
    )


def _xml_table(headers: list[str], rows: list[list[str]]) -> str:
    borders = (
        "<w:tblBorders>"
        '<w:top w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>'
        '<w:bottom w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>'
        '<w:left w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>'
        '<w:right w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>'
        '<w:insideH w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>'
        '<w:insideV w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>'
        "</w:tblBorders>"
    )
    cell_margins = (
        "<w:tblCellMar>"
        '<w:top w:w="90" w:type="dxa"/><w:bottom w:w="90" w:type="dxa"/>'
        '<w:left w:w="110" w:type="dxa"/><w:right w:w="110" w:type="dxa"/>'
        "</w:tblCellMar>"
    )

    xml_rows = []
    hdr_cells = []
    for h in headers:
        p = _xml_paragraph(
            h, bold=True, size_pt=9.5, color="FFFFFF", align="center", space_after=0
        )
        hdr_cells.append(
            f'<w:tc><w:tcPr><w:shd w:val="clear" w:color="auto" w:fill="1E293B"/></w:tcPr>{p}</w:tc>'
        )
    xml_rows.append(f"<w:tr>{''.join(hdr_cells)}</w:tr>")

    for row in rows:
        cells = []
        for val in row:
            p = _xml_paragraph(
                str(val), bold=False, size_pt=9.5, color="0F172A", space_after=0
            )
            cells.append(f"<w:tc>{p}</w:tc>")
        xml_rows.append(f"<w:tr>{''.join(cells)}</w:tr>")

    return (
        f'<w:tbl><w:tblPr><w:tblW w:w="9972" w:type="dxa"/>{borders}{cell_margins}</w:tblPr>'
        f"{''.join(xml_rows)}</w:tbl>"
    )


def _save_docx_xml(
    body_xml: str, filepath: str, logo_path: str | None = None
) -> str:
    tiene_logo = bool(logo_path and os.path.isfile(logo_path))
    logo_ext = ""
    logo_bytes = b""
    logo_block = ""

    if tiene_logo:
        ext = os.path.splitext(logo_path)[1].lower().lstrip(".")
        if ext in ("png", "jpg", "jpeg"):
            logo_ext = "jpeg" if ext == "jpg" else ext
            with open(logo_path, "rb") as f:
                logo_bytes = f.read()
            w_px, h_px = _calcular_tamano_proporcional(logo_path, max_w=150, max_h=65)
            logo_block = _xml_logo_paragraph(w_px * 9525, h_px * 9525)
        else:
            tiene_logo = False

    img_content_type = (
        f'<Default Extension="{logo_ext}" ContentType="image/{logo_ext}"/>'
        if tiene_logo
        else ""
    )

    content_types = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        f"{img_content_type}"
        '<Override PartName="/word/document.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
        "</Types>"
    )

    root_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" '
        'Target="word/document.xml"/>'
        "</Relationships>"
    )

    doc_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        + (
            f'<Relationship Id="rId2" '
            f'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" '
            f'Target="media/logo.{logo_ext}"/>'
            if tiene_logo
            else ""
        )
        + "</Relationships>"
    )

    document = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:document '
        'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
        'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" '
        'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
        'xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">'
        f"<w:body>{logo_block}{body_xml}"
        '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/>'
        '<w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1134"/></w:sectPr>'
        "</w:body></w:document>"
    )

    with zipfile.ZipFile(filepath, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", content_types)
        zf.writestr("_rels/.rels", root_rels)
        zf.writestr("word/document.xml", document)
        if tiene_logo:
            zf.writestr("word/_rels/document.xml.rels", doc_rels)
            zf.writestr(f"word/media/logo.{logo_ext}", logo_bytes)

    return filepath


def exportar_pts_word(
    data: dict, filepath: str, logo_path: str | None = None
) -> str:
    logo_real = logo_path or data.get("logo_path")
    parts = [
        _xml_paragraph(
            data.get("titulo_procedimiento", "PROCEDIMIENTO DE TRABAJO SEGURO"),
            bold=True,
            size_pt=15,
            color="1E293B",
            align="center",
            space_after=140,
        ),
        _xml_mixed_paragraph(
            [
                ("Empresa: ", True),
                (f"{data.get('empresa', '')}   |   ", False),
                ("Código: ", True),
                (f"{data.get('codigo_sugerido', 'PTS-001')}   |   ", False),
                ("Fecha: ", True),
                (datetime.now().strftime("%d-%m-%Y"), False),
            ]
        ),
        _xml_heading("1. OBJETIVO"),
        _xml_paragraph(data.get("objetivo", "")),
        _xml_heading("2. ALCANCE"),
        _xml_paragraph(data.get("alcance", "")),
        _xml_heading("3. RESPONSABILIDADES"),
    ]

    for resp in data.get("responsabilidades", []):
        parts.append(_xml_bullet(resp))

    parts.append(_xml_heading("4. ELEMENTOS DE PROTECCIÓN PERSONAL (EPP)"))
    for epp in data.get("epp_requeridos", []):
        parts.append(_xml_bullet(epp))

    parts.append(_xml_heading("5. EQUIPOS, HERRAMIENTAS Y MATERIALES"))
    for eq in data.get("equipos_herramientas_materiales", []):
        parts.append(_xml_bullet(eq))

    parts.append(_xml_heading("6. SECUENCIA DE TRABAJO SEGURO (PRELACIÓN DS 44)"))
    pasos_rows = [
        [
            str(p.get("numero_paso", "")),
            p.get("etapa_del_trabajo", ""),
            p.get("descripcion_operativa", ""),
            p.get("riesgos_asociados", ""),
            p.get("medidas_control_ds44", ""),
        ]
        for p in data.get("secuencia_trabajo_seguro", [])
    ]
    parts.append(
        _xml_table(
            [
                "N°",
                "Etapa",
                "Descripción Operativa",
                "Riesgos Asociados",
                "Medidas de Control (DS 44)",
            ],
            pasos_rows,
        )
    )

    parts.append(_xml_heading("7. PROHIBICIONES DE SEGURIDAD"))
    for proh in data.get("prohibiciones_seguridad", []):
        parts.append(_xml_bullet(proh))

    parts.append(_xml_heading("8. ACTUACIÓN ANTE EMERGENCIAS"))
    parts.append(_xml_paragraph(data.get("actuacion_ante_emergencias", "")))

    parts.append(_xml_heading("9. CONTROL DE FIRMAS"))
    parts.append(
        _xml_table(
            [
                "ELABORÓ (Prevención de Riesgos)",
                "REVISÓ (Jefatura / Supervisión)",
                "APROBÓ (Gerencia / Administración)",
            ],
            [
                [
                    _formatear_bloque_prevencionista(data),
                    "\n\nNombre:\nCargo:\nFirma:",
                    "\n\nNombre:\nCargo:\nFirma:",
                ]
            ],
        )
    )

    return _save_docx_xml("".join(parts), filepath, logo_path=logo_real)


def exportar_irl_word(
    data: dict, filepath: str, logo_path: str | None = None
) -> str:
    logo_real = logo_path or data.get("logo_path")
    parts = [
        _xml_paragraph(
            data.get("titulo_documento", "INFORMACIÓN DE RIESGOS LABORALES (IRL - DS 44)"),
            bold=True,
            size_pt=15,
            color="1E293B",
            align="center",
            space_after=140,
        ),
        _xml_mixed_paragraph(
            [
                ("Empresa: ", True),
                (f"{data.get('empresa', '')}\n", False),
                ("Cargo del Trabajador: ", True),
                (f"{data.get('cargo_trabajador', '')}\n", False),
                ("Marco Legal: ", True),
                (
                    data.get(
                        "marco_legal_ds44",
                        "Art. 15 Decreto Supremo N° 44, Ministerio del Trabajo y Previsión Social.",
                    ),
                    False,
                ),
            ]
        ),
        _xml_heading("1. DESCRIPCIÓN DE FUNCIONES Y TAREAS"),
        _xml_paragraph(data.get("descripcion_funciones_y_tareas", "")),
        _xml_heading("2. RIESGOS LABORALES INHERENTES Y MÉTODOS DE TRABAJO CORRECTO"),
    ]

    riesgos_rows = [
        [
            r.get("peligro", ""),
            r.get("riesgo_y_consecuencia", ""),
            r.get("medidas_preventivas_y_control", ""),
            r.get("metodo_trabajo_correcto", ""),
        ]
        for r in data.get("riesgos_laborales_informados", [])
    ]
    parts.append(
        _xml_table(
            [
                "Peligro",
                "Riesgo y Consecuencia",
                "Medidas Preventivas (Prelación DS 44)",
                "Método de Trabajo Correcto",
            ],
            riesgos_rows,
        )
    )

    parts.append(_xml_heading("3. ELEMENTOS DE PROTECCIÓN PERSONAL OBLIGATORIOS"))
    for epp in data.get("epp_obligatorios", []):
        parts.append(_xml_bullet(epp))

    parts.append(_xml_heading("4. SUSTANCIAS PELIGROSAS O AGENTES PRESENTES"))
    parts.append(_xml_paragraph(data.get("sustancias_peligrosas_o_agentes", "")))

    parts.append(_xml_heading("5. PROHIBICIONES ESPECÍFICAS"))
    for proh in data.get("prohibiciones_especificas", []):
        parts.append(_xml_bullet(proh))

    parts.append(_xml_heading("6. PROCEDIMIENTO DE EMERGENCIA Y PRIMEROS AUXILIOS"))
    parts.append(_xml_paragraph(data.get("procedimiento_emergencia_y_primeros_auxilios", "")))

    parts.append(_xml_heading("7. CONSTANCIA DE RECEPCIÓN Y TOMA DE CONOCIMIENTO (ART. 15 DS 44)"))
    parts.append(
        _xml_paragraph(
            "Declaro haber sido informado oportuna y convenientemente acerca de los riesgos que entrañan "
            "mis labores, de las medidas preventivas y de los métodos de trabajo correcto establecidos por la empresa."
        )
    )
    parts.append(
        _xml_table(
            ["TRABAJADOR INFORMADO", "RELATOR / PREVENCIÓN DE RIESGOS"],
            [
                [
                    "\nNombre Completo:\nRUT:\nFecha:\n\nFirma y Huella:",
                    _formatear_bloque_prevencionista(data),
                ]
            ],
        )
    )

    return _save_docx_xml("".join(parts), filepath, logo_path=logo_real)


def exportar_protocolo_karin_word(
    data: dict, filepath: str, logo_path: str | None = None
) -> str:
    logo_real = logo_path or data.get("logo_path")
    marco_txt = ", ".join(
        data.get(
            "marco_legal",
            ["Ley N° 21.643", "D.S. N° 21 Mintrab", "Código del Trabajo Art. 2° y 211-A"],
        )
    )
    parts = [
        _xml_paragraph(
            data.get(
                "titulo_protocolo",
                "PROTOCOLO DE PREVENCIÓN DEL ACOSO SEXUAL, LABORAL Y VIOLENCIA EN EL TRABAJO (LEY 21.643)",
            ),
            bold=True,
            size_pt=14.5,
            color="1E293B",
            align="center",
            space_after=140,
        ),
        _xml_mixed_paragraph(
            [
                ("Empresa: ", True),
                (f"{data.get('empresa', '')}   |   ", False),
                ("Rubro: ", True),
                (f"{data.get('rubro', '')}\n", False),
                ("Código: ", True),
                (f"{data.get('codigo_sugerido', 'PROT-LK-001')}   |   ", False),
                ("Fecha Emisión: ", True),
                (f"{datetime.now().strftime('%d-%m-%Y')}\n", False),
                ("Marco Normativo: ", True),
                (marco_txt, False),
            ]
        ),
        _xml_heading("1. OBJETIVO Y ALCANCE"),
        _xml_paragraph(data.get("objetivo_y_alcance", "")),
        _xml_heading("2. DEFINICIONES LEGALES Y CONDUCTAS PROHIBIDAS (ART. 2° CÓDIGO DEL TRABAJO)"),
    ]

    def_rows = [
        [d.get("concepto", ""), d.get("definicion_legal_y_ejemplos", "")]
        for d in data.get("definiciones_legales", [])
    ]
    parts.append(_xml_table(["Concepto / Figura Legal", "Definición y Ejemplos en el Rubro"], def_rows))

    parts.append(_xml_heading("3. DIAGNÓSTICO DE RIESGOS PSICOSOCIALES Y DE VIOLENCIA DEL RUBRO"))
    parts.append(_xml_paragraph(data.get("diagnostico_riesgos_rubro", "")))

    parts.append(_xml_heading("4. MEDIDAS PREVENTIVAS ORGANIZACIONALES Y AMBIENTALES (D.S. N° 21)"))
    for med in data.get("medidas_preventivas_organizacionales", []):
        parts.append(_xml_bullet(med))

    parts.append(_xml_heading("5. CANALES DE DENUNCIA, CONFIDENCIALIDAD Y PERSPECTIVA DE GÉNERO"))
    for canal in data.get("canales_denuncia_y_confidencialidad", []):
        parts.append(_xml_bullet(canal))

    parts.append(_xml_heading("6. MEDIDAS DE RESGUARDO INMEDIATAS Y ATENCIÓN TEMPRANA"))
    for resg in data.get("medidas_resguardo_inmediatas", []):
        parts.append(_xml_bullet(resg))

    parts.append(_xml_heading("7. PROCEDIMIENTO DE INVESTIGACIÓN Y PLAZOS LEGALES"))
    etapas_rows = [
        [
            e.get("etapa", ""),
            e.get("plazo_legal", ""),
            e.get("acciones_obligatorias", ""),
        ]
        for e in data.get("procedimiento_investigacion_y_plazos", [])
    ]
    parts.append(
        _xml_table(["Etapa del Procedimiento", "Plazo Legal", "Acciones Obligatorias"], etapas_rows)
    )

    parts.append(_xml_heading("8. DIFUSIÓN, CAPACITACIÓN Y SEGUIMIENTO"))
    parts.append(_xml_paragraph(data.get("difusion_y_seguimiento", "")))

    parts.append(_xml_heading("9. CONTROL DE FIRMAS Y APROBACIÓN"))
    parts.append(
        _xml_table(
            [
                "ELABORÓ (Prevención de Riesgos)",
                "REVISÓ (Comité Paritario / RR.HH.)",
                "APROBÓ (Gerencia / Representante Legal)",
            ],
            [
                [
                    _formatear_bloque_prevencionista(data),
                    "\n\nNombre:\nCargo:\nFirma:",
                    "\n\nNombre:\nCargo:\nFirma:",
                ]
            ],
        )
    )

    return _save_docx_xml("".join(parts), filepath, logo_path=logo_real)



def exportar_denuncia_karin_word(
    data: dict, filepath: str, logo_path: str | None = None
) -> str:
    logo_real = logo_path or data.get("logo_path")
    marco_txt = ", ".join(
        data.get(
            "marco_legal",
            ["Ley N° 21.643", "D.S. N° 21 Mintrab", "Circular SUSESO N° 3813"],
        )
    )
    parts = [
        _xml_paragraph(
            data.get(
                "titulo_documento",
                "ACTA DE RECEPCIÓN DE DENUNCIA Y MEDIDAS DE RESGUARDO (LEY 21.643)",
            ),
            bold=True,
            size_pt=14.5,
            color="1E293B",
            align="center",
            space_after=140,
        ),
        _xml_mixed_paragraph(
            [
                ("Empresa: ", True),
                (f"{data.get('empresa', '')}   |   ", False),
                ("Rubro: ", True),
                (f"{data.get('rubro', '')}\n", False),
                ("Registro Confidencial: ", True),
                (f"{data.get('codigo_registro', 'DEN-LK-001')}   |   ", False),
                ("Fecha Recepción: ", True),
                (f"{datetime.now().strftime('%d-%m-%Y')}\n", False),
                ("Marco Normativo: ", True),
                (marco_txt, False),
            ]
        ),
        _xml_heading("1. ANTECEDENTES DE LA DENUNCIA Y CONTEXTO DE LOS HECHOS (RESERVADO)"),
        _xml_paragraph(data.get("antecedentes_denuncia_y_contexto", "")),
        _xml_heading("2. DERECHOS Y GARANTÍAS DE LAS PARTES (D.S. N° 21)"),
    ]

    for der in data.get("derechos_y_garantias_partes", []):
        parts.append(_xml_bullet(der))

    parts.append(_xml_heading("3. MEDIDAS DE RESGUARDO INMEDIATAS ADOPTADAS"))
    resg_rows = [
        [
            m.get("medida", ""),
            m.get("responsable_ejecucion", ""),
            m.get("plazo_implementacion", ""),
        ]
        for m in data.get("medidas_resguardo_inmediatas", [])
    ]
    parts.append(
        _xml_table(
            ["Medida de Resguardo", "Responsable Ejecución", "Plazo"],
            resg_rows,
        )
    )

    parts.append(_xml_heading("4. DERIVACIÓN A ATENCIÓN PSICOLÓGICA TEMPRANA (ORGANISMO ADMINISTRADOR)"))
    parts.append(_xml_paragraph(data.get("derivacion_atencion_psicologica", "")))

    parts.append(_xml_heading("5. CONTINUIDAD DEL PROCEDIMIENTO Y PLAZOS LEGALES (3 / 30 DÍAS)"))
    parts.append(_xml_paragraph(data.get("proximos_pasos_y_plazos", "")))

    parts.append(_xml_heading("6. CONSTANCIA DE RECEPCIÓN CONFIDENCIAL Y FIRMAS"))
    parts.append(
        _xml_table(
            ["PERSONA DENUNCIANTE", "RECEPTOR / PREVENCIÓN O RR.HH."],
            [
                [
                    "\nNombre Completo:\nRUT:\nCargo / Área:\nHora Recepción:\n\nFirma:",
                    _formatear_bloque_prevencionista(data),
                ]
            ],
        )
    )

    return _save_docx_xml("".join(parts), filepath, logo_path=logo_real)


def exportar_investigacion_karin_word(
    data: dict, filepath: str, logo_path: str | None = None
) -> str:
    logo_real = logo_path or data.get("logo_path")
    marco_txt = ", ".join(
        data.get(
            "marco_legal",
            ["Ley N° 21.643", "D.S. N° 21 Mintrab", "Código del Trabajo Art. 211-B"],
        )
    )
    parts = [
        _xml_paragraph(
            data.get(
                "titulo_documento",
                "PAUTA E INFORME DE INVESTIGACIÓN INTERNA LEY KARIN (D.S. N° 21)",
            ),
            bold=True,
            size_pt=14.5,
            color="1E293B",
            align="center",
            space_after=140,
        ),
        _xml_mixed_paragraph(
            [
                ("Empresa: ", True),
                (f"{data.get('empresa', '')}   |   ", False),
                ("Rubro: ", True),
                (f"{data.get('rubro', '')}\n", False),
                ("Expediente Reservado: ", True),
                (f"{data.get('codigo_expediente', 'INV-LK-001')}   |   ", False),
                ("Fecha Emisión: ", True),
                (f"{datetime.now().strftime('%d-%m-%Y')}\n", False),
                ("Marco Normativo: ", True),
                (marco_txt, False),
            ]
        ),
        _xml_heading("1. OBJETIVO Y PRINCIPIOS RECTORES DE LA INVESTIGACIÓN"),
        _xml_paragraph(data.get("objetivo_y_principios_investigacion", "")),
        _xml_heading("2. CRONOGRAMA DE DILIGENCIAS INVESTIGATIVAS (PLAZO MÁXIMO 30 DÍAS)"),
    ]

    dil_rows = [
        [
            str(d.get("numero_diligencia", "")),
            d.get("etapa_o_actuacion", ""),
            d.get("plazo_referencial", ""),
            d.get("descripcion_metodologica", ""),
        ]
        for d in data.get("cronograma_diligencias", [])
    ]
    parts.append(
        _xml_table(
            ["N°", "Etapa / Actuación", "Plazo Referencial", "Metodología y Resguardo"],
            dil_rows,
        )
    )

    parts.append(_xml_heading("3. PAUTA DE ENTREVISTAS Y VALORACIÓN OBJETIVA DE PRUEBAS"))
    for pauta in data.get("pauta_entrevistas_y_valoracion_prueba", []):
        parts.append(_xml_bullet(pauta))

    parts.append(_xml_heading("4. ESTRUCTURA DE CONCLUSIONES, MEDIDAS CORRECTIVAS Y SANCIONES"))
    parts.append(_xml_paragraph(data.get("estructura_conclusiones_y_medidas", "")))

    parts.append(_xml_heading("5. REMISIÓN A LA DIRECCIÓN DEL TRABAJO"))
    parts.append(_xml_paragraph(data.get("remision_inspeccion_trabajo", "")))

    parts.append(_xml_heading("6. FIRMA DE PERSONA INVESTIGADORA Y CONTROL DE REMISIÓN"))
    parts.append(
        _xml_table(
            ["PERSONA INVESTIGADORA DESIGNADA", "REPRESENTANTE LEGAL / REMISIÓN DT"],
            [
                [
                    _formatear_bloque_prevencionista(data),
                    "\nNombre:\nCargo:\nFecha Remisión DT:\n\nFirma:",
                ]
            ],
        )
    )

    return _save_docx_xml("".join(parts), filepath, logo_path=logo_real)



def _append_secciones_riohs_word(parts: list[str], secciones: list[dict]) -> None:
    for sec in secciones:
        parts.append(
            _xml_paragraph(
                sec.get("titulo_capitulo", ""),
                bold=True,
                size_pt=10.8,
                color="0F172A",
                space_before=120,
                space_after=40,
            )
        )
        parts.append(_xml_paragraph(sec.get("contenido_articulado", "")))
        for pt in sec.get("puntos_clave", []):
            parts.append(_xml_bullet(pt))


def exportar_riohs_completo_word(
    data: dict, filepath: str, logo_path: str | None = None
) -> str:
    logo_real = logo_path or data.get("logo_path")
    marco_txt = ", ".join(
        data.get(
            "marco_legal",
            ["Código del Trabajo Arts. 153-157", "D.S. N° 44 Mintrab", "Ley N° 21.643", "Ley N° 21.561"],
        )
    )
    parts = [
        _xml_paragraph(
            data.get(
                "titulo_documento",
                "REGLAMENTO INTERNO DE ORDEN, HIGIENE Y SEGURIDAD (RIOHS)",
            ),
            bold=True,
            size_pt=15,
            color="1E293B",
            align="center",
            space_after=140,
        ),
        _xml_mixed_paragraph(
            [
                ("Empresa: ", True),
                (f"{data.get('empresa', '')}   |   ", False),
                ("Rubro: ", True),
                (f"{data.get('rubro', '')}\n", False),
                ("Código Documento: ", True),
                (f"{data.get('codigo_documento', 'RIOHS-001')}   |   ", False),
                ("Fecha Emisión: ", True),
                (f"{datetime.now().strftime('%d-%m-%Y')}\n", False),
                ("Marco Normativo: ", True),
                (marco_txt, False),
            ]
        ),
        _xml_heading("PREÁMBULO Y ALCANCE REGLAMENTARIO"),
        _xml_paragraph(data.get("preambulo_y_alcance", "")),
        _xml_heading("LIBRO I: NORMAS DE ORDEN (CÓDIGO DEL TRABAJO)"),
    ]
    _append_secciones_riohs_word(parts, data.get("libro_1_orden", []))

    parts.append(_xml_heading("LIBRO II: NORMAS DE HIGIENE Y SEGURIDAD (D.S. N° 44 Y LEY 16.744)"))
    _append_secciones_riohs_word(parts, data.get("libro_2_higiene_seguridad_ds44", []))

    parts.append(_xml_heading("LIBRO III: PROTOCOLO DE PREVENCIÓN E INVESTIGACIÓN LEY KARIN (LEY 21.643)"))
    _append_secciones_riohs_word(parts, data.get("libro_3_ley_karin", []))

    parts.append(_xml_heading("DISPOSICIONES FINALES: VIGENCIA, DISTRIBUCIÓN Y REGISTRO LEGAL"))
    parts.append(_xml_paragraph(data.get("vigencia_distribucion_y_registro", "")))

    parts.append(_xml_heading("CONTROL DE FIRMAS Y APROBACIÓN"))
    parts.append(
        _xml_table(
            [
                "ELABORÓ (Prevención de Riesgos)",
                "REVISÓ (Comité Paritario / Sindicato)",
                "APROBÓ (Representante Legal)",
            ],
            [
                [
                    _formatear_bloque_prevencionista(data),
                    "\n\nNombre:\nCargo:\nFirma:",
                    "\n\nNombre:\nCargo:\nFirma:",
                ]
            ],
        )
    )
    return _save_docx_xml("".join(parts), filepath, logo_path=logo_real)


def exportar_anexo_riohs_word(
    data: dict, filepath: str, logo_path: str | None = None
) -> str:
    logo_real = logo_path or data.get("logo_path")
    marco_txt = ", ".join(
        data.get("marco_legal", ["D.S. N° 44 Mintrab", "Ley N° 21.643", "Ley N° 21.561"])
    )
    parts = [
        _xml_paragraph(
            data.get(
                "titulo_documento",
                "ANEXO DE ACTUALIZACIÓN REGLAMENTO INTERNO (D.S. N° 44, LEY KARIN Y 40 HORAS)",
            ),
            bold=True,
            size_pt=14.5,
            color="1E293B",
            align="center",
            space_after=140,
        ),
        _xml_mixed_paragraph(
            [
                ("Empresa: ", True),
                (f"{data.get('empresa', '')}   |   ", False),
                ("Rubro: ", True),
                (f"{data.get('rubro', '')}\n", False),
                ("Código Anexo: ", True),
                (f"{data.get('codigo_anexo', 'ANX-RIOHS-001')}   |   ", False),
                ("Fecha: ", True),
                (f"{datetime.now().strftime('%d-%m-%Y')}\n", False),
                ("Marco Normativo: ", True),
                (marco_txt, False),
            ]
        ),
        _xml_heading("1. ANTECEDENTES Y FUNDAMENTO LEGAL DE LA ACTUALIZACIÓN"),
        _xml_paragraph(data.get("antecedentes_actualizacion", "")),
        _xml_heading("2. CLÁUSULAS MODIFICATORIAS E INCORPORACIONES NORMATIVAS"),
    ]
    _append_secciones_riohs_word(parts, data.get("clausulas_actualizadas", []))

    parts.append(_xml_heading("3. VIGENCIA, PUBLICIDAD Y DEPÓSITO ANTE AUTORIDADES"))
    parts.append(_xml_paragraph(data.get("vigencia_y_deposito_legal", "")))

    parts.append(_xml_heading("4. FIRMAS DE APROBACIÓN Y TOMA DE CONOCIMIENTO"))
    parts.append(
        _xml_table(
            [
                "ELABORÓ (Prevención de Riesgos)",
                "REVISÓ (Comité Paritario / RR.HH.)",
                "APROBÓ (Representante Legal)",
            ],
            [
                [
                    _formatear_bloque_prevencionista(data),
                    "\n\nNombre:\nCargo:\nFirma:",
                    "\n\nNombre:\nCargo:\nFirma:",
                ]
            ],
        )
    )
    return _save_docx_xml("".join(parts), filepath, logo_path=logo_real)


def exportar_acta_riohs_word(
    data: dict, filepath: str, logo_path: str | None = None
) -> str:
    logo_real = logo_path or data.get("logo_path")
    marco_txt = ", ".join(
        data.get("marco_legal", ["Art. 156 Código del Trabajo", "D.S. N° 44 Mintrab", "Ley N° 21.643"])
    )
    parts = [
        _xml_paragraph(
            data.get(
                "titulo_documento",
                "COMPROBANTE DE ENTREGA Y TOMA DE CONOCIMIENTO DE REGLAMENTO INTERNO (RIOHS)",
            ),
            bold=True,
            size_pt=14.5,
            color="1E293B",
            align="center",
            space_after=140,
        ),
        _xml_mixed_paragraph(
            [
                ("Empresa: ", True),
                (f"{data.get('empresa', '')}   |   ", False),
                ("Rubro: ", True),
                (f"{data.get('rubro', '')}\n", False),
                ("Registro: ", True),
                (f"{data.get('codigo_registro', 'ACT-RIOHS-001')}   |   ", False),
                ("Fecha Entrega: ", True),
                (f"{datetime.now().strftime('%d-%m-%Y')}\n", False),
                ("Marco Normativo: ", True),
                (marco_txt, False),
            ]
        ),
        _xml_heading("1. CONSTANCIA DE RECEPCIÓN GRATUITA (ART. 156 CÓDIGO DEL TRABAJO)"),
        _xml_paragraph(data.get("texto_declaracion_recepcion", "")),
        _xml_heading("2. MATERIAS REGLAMENTARIAS Y PREVENTIVAS INFORMADAS"),
    ]
    for mat in data.get("materias_principales_informadas", []):
        parts.append(_xml_bullet(mat))

    parts.append(_xml_heading("3. COMPROMISOS DE CUMPLIMIENTO Y CONVIVENCIA LABORAL"))
    for comp in data.get("compromisos_cumplimiento", []):
        parts.append(_xml_bullet(comp))

    parts.append(_xml_heading("4. REGISTRO Y ARCHIVO DOCUMENTAL"))
    parts.append(_xml_paragraph(data.get("instrucciones_archivo_carpeta", "")))

    parts.append(_xml_heading("5. INDIVIDUALIZACIÓN Y FIRMA DEL TRABAJADOR"))
    parts.append(
        _xml_table(
            ["TRABAJADOR RECEPCIONISTA", "ENTREGA / PREVENCIÓN DE RIESGOS O RR.HH."],
            [
                [
                    "\nNombre Completo:\nRUT:\nCargo / Área:\nFecha Recepción:\n\nFirma y Huella:",
                    _formatear_bloque_prevencionista(data),
                ]
            ],
        )
    )
    return _save_docx_xml("".join(parts), filepath, logo_path=logo_real)



def exportar_plan_emergencia_word(data: dict, filepath: str, logo_path: str | None = None) -> str:
    logo_real = logo_path or data.get("logo_path")
    marco_txt = ", ".join(data.get("marco_legal", ["D.S. N° 44 Mintrab (Art. 14)", "D.S. N° 594 Minsal (Arts. 37-52)", "Ley N° 16.744", "Art. 184 bis CT"]))
    parts = [
        _xml_paragraph(data.get("titulo_documento", "PLAN INTEGRAL DE EMERGENCIA Y EVACUACIÓN"), bold=True, size_pt=15, color="1E293B", align="center", space_after=140),
        _xml_mixed_paragraph([
            ("Empresa: ", True), (f"{data.get('empresa', '')}   |   ", False),
            ("Rubro: ", True), (f"{data.get('rubro', '')}\n", False),
            ("Centro de Trabajo: ", True), (f"{data.get('centro_trabajo', 'Instalación Principal')}   |   ", False),
            ("Código: ", True), (f"{data.get('codigo_documento', 'PE-SST-001')}\n", False),
            ("Fecha Emisión: ", True), (f"{datetime.now().strftime('%d-%m-%Y')}   |   ", False),
            ("Marco Legal: ", True), (marco_txt, False),
        ]),
        _xml_heading("1. OBJETIVO, ALCANCE Y CRITERIO DE EVACUACIÓN (ART. 184 BIS CT)"),
        _xml_paragraph(data.get("objetivo_y_alcance", "")),
        _xml_heading("2. ANÁLISIS DE AMENAZAS Y VULNERABILIDAD DEL CENTRO DE TRABAJO"),
    ]
    filas_amenazas = [[a.get("tipo_amenaza", ""), a.get("nivel_riesgo", ""), a.get("zonas_afectadas", ""), a.get("medidas_mitigacion", "")] for a in data.get("analisis_amenazas", [])]
    if filas_amenazas:
        parts.append(_xml_table(["Amenaza / Escenario", "Nivel Riesgo", "Zonas Críticas", "Medidas Preventivas y Mitigación"], filas_amenazas))

    parts.append(_xml_heading("3. ORGANIZACIÓN Y FUNCIONES DE LA BRIGADA DE EMERGENCIA"))
    filas_brigada = [[r.get("rol", ""), r.get("funciones_antes", ""), r.get("funciones_durante", ""), r.get("funciones_despues", "")] for r in data.get("estructura_organizacional_brigada", [])]
    if filas_brigada:
        parts.append(_xml_table(["Rol / Cargo Brigada", "ANTES (Prevención)", "DURANTE (Respuesta)", "DESPUÉS (Control)"], filas_brigada))

    parts.append(_xml_heading("4. PROCEDIMIENTOS OPERATIVOS POR ESCENARIO DE EMERGENCIA"))
    for proc in data.get("procedimientos_actuacion", []):
        parts.append(_xml_paragraph(proc.get("escenario", ""), bold=True, size_pt=10.8, color="0F172A", space_before=110, space_after=40))
        for paso in proc.get("pasos_actuacion", []):
            parts.append(_xml_bullet(paso))

    parts.append(_xml_heading("5. VÍAS DE EVACUACIÓN, SEÑALÉTICA Y ZONAS DE SEGURIDAD"))
    parts.append(_xml_paragraph(data.get("rutas_evacuacion_y_zonas_seguridad", "")))

    parts.append(_xml_heading("6. DIRECTORIO DE EMERGENCIA Y RED ASISTENCIAL EXTERNA"))
    filas_tel = [[c.get("entidad", ""), c.get("telefono_contacto", ""), c.get("observacion", "")] for c in data.get("telefonos_emergencia", [])]
    if filas_tel:
        parts.append(_xml_table(["Entidad / Servicio", "Teléfono", "Instrucción / Ubicación"], filas_tel))

    parts.append(_xml_heading("7. CONTROL DE FIRMAS Y DIFUSIÓN"))
    parts.append(_xml_table(["ELABORÓ (Prevención de Riesgos)", "REVISÓ (Coordinador Brigada / CPHS)", "APROBÓ (Representante Legal)"], [[_formatear_bloque_prevencionista(data), "\n\nNombre:\nCargo:\nFirma:", "\n\nNombre:\nCargo:\nFirma:"]]))
    return _save_docx_xml("".join(parts), filepath, logo_path=logo_real)


def exportar_informe_simulacro_word(data: dict, filepath: str, logo_path: str | None = None) -> str:
    logo_real = logo_path or data.get("logo_path")
    marco_txt = ", ".join(data.get("marco_legal", ["D.S. N° 44 Mintrab", "D.S. N° 594 Minsal"]))
    parts = [
        _xml_paragraph(data.get("titulo_documento", "INFORME DE EJECUCIÓN Y EVALUACIÓN DE SIMULACRO"), bold=True, size_pt=14.5, color="1E293B", align="center", space_after=140),
        _xml_mixed_paragraph([
            ("Empresa: ", True), (f"{data.get('empresa', '')}   |   ", False),
            ("Rubro: ", True), (f"{data.get('rubro', '')}\n", False),
            ("Código Registro: ", True), (f"{data.get('codigo_registro', 'SIM-SST-001')}   |   ", False),
            ("Fecha: ", True), (f"{datetime.now().strftime('%d-%m-%Y')}\n", False),
            ("Marco Legal: ", True), (marco_txt, False),
        ]),
        _xml_heading("1. ANTECEDENTES E HIPÓTESIS DEL EJERCICIO"),
        _xml_paragraph(data.get("antecedentes_simulacro", "")),
        _xml_heading("2. CRONOGRAMA Y TIEMPOS DE EVACUACIÓN"),
    ]
    filas_tiempos = [[h.get("evento_o_sector", ""), h.get("tiempo_objetivo", ""), h.get("tiempo_registrado", ""), h.get("observacion", "")] for h in data.get("cronograma_y_tiempos_evacuacion", [])]
    if filas_tiempos:
        parts.append(_xml_table(["Hito / Sector Evaluado", "Tiempo Objetivo", "Tiempo Registrado", "Observaciones"], filas_tiempos))

    parts.append(_xml_heading("3. EVALUACIÓN DE DESEMPEÑO Y EVACUACIÓN ASISTIDA"))
    for ev in data.get("evaluacion_desempeno", []):
        parts.append(_xml_bullet(ev))

    parts.append(_xml_heading("4. BRECHAS Y HALLAZGOS DETECTADOS"))
    for br in data.get("brechas_detectadas", []):
        parts.append(_xml_bullet(br))

    parts.append(_xml_heading("5. PLAN DE MEJORA Y ACCIONES CORRECTIVAS"))
    filas_mejora = [[m.get("hallazgo", ""), m.get("accion_correctiva", ""), m.get("responsable", ""), m.get("plazo_implementacion", "")] for m in data.get("plan_mejora_simulacro", [])]
    if filas_mejora:
        parts.append(_xml_table(["Hallazgo Detectado", "Acción Correctiva", "Responsable", "Plazo"], filas_mejora))

    parts.append(_xml_heading("6. CONCLUSIÓN TÉCNICA"))
    parts.append(_xml_paragraph(data.get("conclusion_general", "")))
    parts.append(_xml_heading("7. FIRMAS DE EVALUACIÓN"))
    parts.append(_xml_table(["EVALUADOR (Prevención de Riesgos)", "COORDINADOR BRIGADA / CPHS", "GERENCIA / ADMINISTRACIÓN"], [[_formatear_bloque_prevencionista(data), "\n\nNombre:\nCargo:\nFirma:", "\n\nNombre:\nCargo:\nFirma:"]]))
    return _save_docx_xml("".join(parts), filepath, logo_path=logo_real)


def exportar_inventario_emergencia_excel(data: dict, filepath: str, logo_path: str | None = None) -> str:
    import openpyxl
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Inventario Emergencia DS594"
    thin = Side(border_style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    hdr_fill = PatternFill(start_color="0F766E", end_color="0F766E", fill_type="solid")
    sub_fill = PatternFill(start_color="F1F5F9", end_color="F1F5F9", fill_type="solid")

    ws.merge_cells("A1:H1")
    ws["A1"] = data.get("titulo_documento", "CATASTRO DE EQUIPAMIENTO DE EMERGENCIA Y EXTINTORES (D.S. N° 594)")
    ws["A1"].font = Font(name="Calibri", size=14, bold=True, color="0F172A")
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 28

    ws.merge_cells("A2:H2")
    ws["A2"] = f"Empresa: {data.get('empresa', '')}  |  Rubro: {data.get('rubro', '')}  |  Código: {data.get('codigo_inventario', 'INV-EMERG-001')}  |  Fecha: {datetime.now().strftime('%d-%m-%Y')}"
    ws["A2"].font = Font(name="Calibri", size=10, bold=True, color="1E293B")
    ws["A2"].fill = sub_fill
    ws.row_dimensions[2].height = 22

    headers = ["Código", "Tipo de Recurso / Equipo", "Ubicación Exacta", "Capacidad / Potencial Extinción", "Señalética NCh 2111 y Acceso", "Última Mantención / Vigencia", "Estado Operativo", "Acción Requerida"]
    ws.append(headers)
    ws.row_dimensions[3].height = 26
    for col_idx in range(1, 9):
        cell = ws.cell(row=3, column=col_idx)
        cell.font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
        cell.fill = hdr_fill
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border

    for row_idx, fila in enumerate(data.get("filas_inventario", []), start=4):
        ws.append([fila.get("codigo_equipo", ""), fila.get("tipo_recurso", ""), fila.get("ubicacion_exacta", ""), fila.get("capacidad_o_especificacion", ""), fila.get("senaletica_y_acceso", ""), fila.get("fecha_ultima_mantencion", ""), fila.get("estado_operativo", ""), fila.get("accion_requerida", "")])
        ws.row_dimensions[row_idx].height = 34
        for col_idx in range(1, 9):
            c = ws.cell(row=row_idx, column=col_idx)
            c.font = Font(name="Calibri", size=9.5, color="0F172A")
            c.alignment = Alignment(vertical="center", wrap_text=True)
            c.border = border

    for i, w in enumerate([12, 26, 28, 24, 24, 20, 18, 32], start=1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w
    wb.save(filepath)
    return filepath


def exportar_documento(
    data: dict, filepath: str, logo_path: str | None = None
) -> str:
    if "filas_karin" in data:
        return exportar_matriz_karin_excel(data, filepath, logo_path=logo_path)
    if "procedimiento_investigacion_y_plazos" in data:
        return exportar_protocolo_karin_word(data, filepath, logo_path=logo_path)
    if "antecedentes_denuncia_y_contexto" in data:
        return exportar_denuncia_karin_word(data, filepath, logo_path=logo_path)
    if "cronograma_diligencias" in data:
        return exportar_investigacion_karin_word(data, filepath, logo_path=logo_path)
    if "libro_1_orden" in data:
        return exportar_riohs_completo_word(data, filepath, logo_path=logo_path)
    if "clausulas_actualizadas" in data:
        return exportar_anexo_riohs_word(data, filepath, logo_path=logo_path)
    if "texto_declaracion_recepcion" in data:
        return exportar_acta_riohs_word(data, filepath, logo_path=logo_path)
    if "estructura_organizacional_brigada" in data:
        return exportar_plan_emergencia_word(data, filepath, logo_path=logo_path)
    if "cronograma_y_tiempos_evacuacion" in data:
        return exportar_informe_simulacro_word(data, filepath, logo_path=logo_path)
    if "filas_inventario" in data:
        return exportar_inventario_emergencia_excel(data, filepath, logo_path=logo_path)
    if "filas" in data:
        return exportar_miper_excel(data, filepath, logo_path=logo_path)
    if "secuencia_trabajo_seguro" in data:
        return exportar_pts_word(data, filepath, logo_path=logo_path)
    if "riesgos_laborales_informados" in data:
        return exportar_irl_word(data, filepath, logo_path=logo_path)
    raise ValueError("El formato del documento JSON no corresponde a un tipo soportado.")


# ==============================================================================
# 3. EXPORTADOR PDF NATIVO CON PYSIDE6 (QPDFWRITER + QTEXTDOCUMENT)
# ==============================================================================
def _html_escape(text: str) -> str:
    return escape(str(text or "")).replace("\n", "<br/>")


def _build_logo_html(logo_path: str | None, max_w: int = 140, max_h: int = 60) -> str:
    if not logo_path or not os.path.isfile(logo_path):
        return ""
    ext = os.path.splitext(logo_path)[1].lower().lstrip(".")
    if ext not in ("png", "jpg", "jpeg"):
        return ""
    mime = "jpeg" if ext == "jpg" else ext
    try:
        with open(logo_path, "rb") as f:
            b64 = base64.b64encode(f.read()).decode("ascii")
        w_px, h_px = _calcular_tamano_proporcional(logo_path, max_w=max_w, max_h=max_h)
        return f'<img src="data:image/{mime};base64,{b64}" width="{w_px}" height="{h_px}" />'
    except Exception:
        return ""


def _render_miper_html(data: dict, logo_path: str | None = None) -> str:
    logo_html = _build_logo_html(logo_path, max_w=135, max_h=55)
    titulo = _html_escape(
        data.get(
            "titulo_matriz",
            "MATRIZ DE IDENTIFICACIÓN DE PELIGROS Y EVALUACIÓN DE RIESGOS (DS 44)",
        )
    )
    empresa = _html_escape(data.get("empresa", ""))
    rubro = _html_escape(data.get("rubro", ""))
    cargo = _html_escape(data.get("cargo_evaluado", ""))
    fecha = datetime.now().strftime("%d-%m-%Y")
    normativa = _html_escape(
        ", ".join(data.get("normativa_aplicable", ["DS N° 44", "DS N° 594", "Ley 16.744"]))
    )
    firma_prev_html = _html_escape(_formatear_bloque_prevencionista(data))

    logo_cell = (
        f'<td rowspan="3" width="150" align="center" valign="middle" '
        f'style="border:1px solid #cbd5e1; padding:6px;">{logo_html}</td>'
        if logo_html
        else ""
    )

    rows_html = []
    for fila in data.get("filas", []):
        nivel = fila.get("nivel_riesgo_inicial", "Moderado")
        bg_hex = f"#{RISK_COLORS.get(nivel, 'FFFFFF')}"
        epp_raw = fila.get("epp_requeridos", [])
        epp_html = (
            "<br/>".join(f"• {_html_escape(e)}" for e in epp_raw)
            if isinstance(epp_raw, list)
            else _html_escape(epp_raw)
        )

        rows_html.append(
            "<tr>"
            f"<td>{_html_escape(fila.get('proceso_o_etapa', ''))}</td>"
            f"<td>{_html_escape(fila.get('actividad_o_tarea', ''))}</td>"
            f"<td>{_html_escape(fila.get('peligro_identificado', ''))}</td>"
            f"<td>{_html_escape(fila.get('riesgo_asociado', ''))}</td>"
            f"<td>{_html_escape(fila.get('consecuencia_posible', ''))}</td>"
            f"<td>{_html_escape(fila.get('consideracion_genero_ds44', ''))}</td>"
            f'<td align="center">{_html_escape(fila.get("probabilidad", ""))}</td>'
            f'<td align="center">{_html_escape(fila.get("severidad", ""))}</td>'
            f'<td align="center" style="background-color:{bg_hex}; font-weight:bold;">{_html_escape(nivel)}</td>'
            f"<td>{_html_escape(fila.get('medida_eliminacion_sustitucion', ''))}</td>"
            f"<td>{_html_escape(fila.get('medida_control_ingenieria', ''))}</td>"
            f"<td>{_html_escape(fila.get('medida_control_administrativo', ''))}</td>"
            f"<td>{epp_html}</td>"
            f"<td>{_html_escape(fila.get('responsable_implementacion', ''))}</td>"
            "</tr>"
        )

    return f"""
    <html>
    <head>
    <style>
        body {{ font-family: Calibri, Arial, sans-serif; color: #0f172a; font-size: 7.5pt; }}
        table.meta {{ width: 100%; border-collapse: collapse; margin-bottom: 8px; }}
        table.meta td {{ border: 1px solid #cbd5e1; padding: 4px 6px; font-size: 8pt; }}
        .banner {{ background-color: #1e293b; color: #ffffff; font-size: 11pt; font-weight: bold; text-align: center; padding: 7px; }}
        table.grid {{ width: 100%; border-collapse: collapse; }}
        table.grid th {{ background-color: #2563eb; color: #ffffff; border: 1px solid #1e40af; padding: 4px; font-size: 7pt; text-align: center; }}
        table.grid td {{ border: 1px solid #cbd5e1; padding: 4px; vertical-align: top; font-size: 7pt; }}
        table.sigs {{ width: 100%; border-collapse: collapse; margin-top: 10px; }}
        table.sigs th {{ background-color: #1e293b; color: #ffffff; border: 1px solid #cbd5e1; padding: 4px; font-size: 7.5pt; }}
        table.sigs td {{ border: 1px solid #cbd5e1; padding: 5px; vertical-align: top; font-size: 7.5pt; width: 33.3%; }}
    </style>
    </head>
    <body>
        <table class="meta">
            <tr>
                {logo_cell}
                <td colspan="6" class="banner">{titulo}</td>
            </tr>
            <tr>
                <td><b>Empresa:</b></td><td>{empresa}</td>
                <td><b>Rubro:</b></td><td>{rubro}</td>
                <td><b>Cargo Evaluado:</b></td><td>{cargo} ({fecha})</td>
            </tr>
            <tr>
                <td><b>Normativa:</b></td>
                <td colspan="5">{normativa}</td>
            </tr>
        </table>

        <table class="grid">
            <thead>
                <tr>
                    <th>Proceso / Etapa</th>
                    <th>Actividad / Tarea</th>
                    <th>Peligro</th>
                    <th>Riesgo</th>
                    <th>Consecuencia</th>
                    <th>Enfoque Género (Art. 7 DS 44)</th>
                    <th>Prob.</th>
                    <th>Sev.</th>
                    <th>Nivel Riesgo</th>
                    <th>1-2. Eliminación / Sustitución</th>
                    <th>3. Control Ingeniería</th>
                    <th>4. Control Administrativo</th>
                    <th>5. EPP Requeridos</th>
                    <th>Responsable</th>
                </tr>
            </thead>
            <tbody>
                {''.join(rows_html)}
            </tbody>
        </table>

        <table class="sigs">
            <thead>
                <tr>
                    <th>ELABORÓ (Prevención de Riesgos)</th>
                    <th>REVISÓ (Jefatura / Supervisión)</th>
                    <th>APROBÓ (Gerencia / Administración)</th>
                </tr>
            </thead>
            <tbody>
                <tr>
                    <td>{firma_prev_html}</td>
                    <td><br/>Nombre:<br/>Cargo:<br/>Firma: ________________________</td>
                    <td><br/>Nombre:<br/>Cargo:<br/>Firma: ________________________</td>
                </tr>
            </tbody>
        </table>
    </body>
    </html>
    """


def _render_matriz_karin_html(data: dict, logo_path: str | None = None) -> str:
    logo_html = _build_logo_html(logo_path, max_w=135, max_h=55)
    titulo = _html_escape(
        data.get(
            "titulo_matriz",
            "MATRIZ DE RIESGOS PSICOSOCIALES, ACOSO Y VIOLENCIA EN EL TRABAJO (LEY 21.643 / DS 21)",
        )
    )
    empresa = _html_escape(data.get("empresa", ""))
    rubro = _html_escape(data.get("rubro", ""))
    area = _html_escape(data.get("area_o_cargo_evaluado", ""))
    fecha = datetime.now().strftime("%d-%m-%Y")
    normativa = _html_escape(
        ", ".join(
            data.get(
                "normativa_aplicable",
                ["Ley N° 21.643", "D.S. N° 21 Mintrab", "Circular SUSESO N° 3813"],
            )
        )
    )
    firma_prev_html = _html_escape(_formatear_bloque_prevencionista(data))

    logo_cell = (
        f'<td rowspan="3" width="150" align="center" valign="middle" '
        f'style="border:1px solid #cbd5e1; padding:6px;">{logo_html}</td>'
        if logo_html
        else ""
    )

    rows_html = []
    for fila in data.get("filas_karin", []):
        nivel = fila.get("nivel_riesgo_inicial", "Moderado")
        bg_hex = f"#{RISK_COLORS.get(nivel, 'FFFFFF')}"
        rows_html.append(
            "<tr>"
            f"<td>{_html_escape(fila.get('area_o_puesto', ''))}</td>"
            f"<td>{_html_escape(fila.get('factor_riesgo_psicosocial_violencia', ''))}</td>"
            f"<td>{_html_escape(fila.get('tipo_conducta_o_manifestacion', ''))}</td>"
            f"<td>{_html_escape(fila.get('situacion_riesgo_detectada', ''))}</td>"
            f"<td>{_html_escape(fila.get('perspectiva_genero_y_vulnerabilidad', ''))}</td>"
            f'<td align="center">{_html_escape(fila.get("probabilidad", ""))}</td>'
            f'<td align="center">{_html_escape(fila.get("severidad", ""))}</td>'
            f'<td align="center" style="background-color:{bg_hex}; font-weight:bold;">{_html_escape(nivel)}</td>'
            f"<td>{_html_escape(fila.get('medidas_preventivas_organizacionales', ''))}</td>"
            f"<td>{_html_escape(fila.get('medida_resguardo_inmediata', ''))}</td>"
            f"<td>{_html_escape(fila.get('responsable_implementacion', ''))}</td>"
            f"<td>{_html_escape(fila.get('periodicidad_control', ''))}</td>"
            "</tr>"
        )

    return f"""
    <html>
    <head>
    <style>
        body {{ font-family: Calibri, Arial, sans-serif; color: #0f172a; font-size: 7.5pt; }}
        table.meta {{ width: 100%; border-collapse: collapse; margin-bottom: 8px; }}
        table.meta td {{ border: 1px solid #cbd5e1; padding: 4px 6px; font-size: 8pt; }}
        .banner {{ background-color: #1e293b; color: #ffffff; font-size: 11pt; font-weight: bold; text-align: center; padding: 7px; }}
        table.grid {{ width: 100%; border-collapse: collapse; }}
        table.grid th {{ background-color: #6d28d9; color: #ffffff; border: 1px solid #5b21b6; padding: 4px; font-size: 7pt; text-align: center; }}
        table.grid td {{ border: 1px solid #cbd5e1; padding: 4px; vertical-align: top; font-size: 7pt; }}
        table.sigs {{ width: 100%; border-collapse: collapse; margin-top: 10px; }}
        table.sigs th {{ background-color: #1e293b; color: #ffffff; border: 1px solid #cbd5e1; padding: 4px; font-size: 7.5pt; }}
        table.sigs td {{ border: 1px solid #cbd5e1; padding: 5px; vertical-align: top; font-size: 7.5pt; width: 33.3%; }}
    </style>
    </head>
    <body>
        <table class="meta">
            <tr>
                {logo_cell}
                <td colspan="6" class="banner">{titulo}</td>
            </tr>
            <tr>
                <td><b>Empresa:</b></td><td>{empresa}</td>
                <td><b>Rubro:</b></td><td>{rubro}</td>
                <td><b>Área / Cargo:</b></td><td>{area} ({fecha})</td>
            </tr>
            <tr>
                <td><b>Marco Legal:</b></td>
                <td colspan="5">{normativa}</td>
            </tr>
        </table>

        <table class="grid">
            <thead>
                <tr>
                    <th>Área / Puesto</th>
                    <th>Factor Riesgo Psicosocial / Violencia</th>
                    <th>Tipo Conducta (Ley 21.643)</th>
                    <th>Situación Detectada</th>
                    <th>Perspectiva Género (DS 21)</th>
                    <th>Prob.</th>
                    <th>Sev.</th>
                    <th>Nivel Riesgo</th>
                    <th>Medidas Preventivas Organizacionales</th>
                    <th>Resguardo Inmediato</th>
                    <th>Responsable</th>
                    <th>Periodicidad</th>
                </tr>
            </thead>
            <tbody>
                {''.join(rows_html)}
            </tbody>
        </table>

        <table class="sigs">
            <thead>
                <tr>
                    <th>ELABORÓ (Prevención de Riesgos)</th>
                    <th>REVISÓ (Comité Paritario / RR.HH.)</th>
                    <th>APROBÓ (Gerencia / Representante Legal)</th>
                </tr>
            </thead>
            <tbody>
                <tr>
                    <td>{firma_prev_html}</td>
                    <td><br/>Nombre:<br/>Cargo:<br/>Firma: ________________________</td>
                    <td><br/>Nombre:<br/>Cargo:<br/>Firma: ________________________</td>
                </tr>
            </tbody>
        </table>
    </body>
    </html>
    """


def _render_pts_html(data: dict, logo_path: str | None = None) -> str:
    logo_html = _build_logo_html(logo_path)
    logo_block = f'<div style="margin-bottom:8px;">{logo_html}</div>' if logo_html else ""
    firma_prev_html = _html_escape(_formatear_bloque_prevencionista(data))

    resp_li = "".join(f"<li>{_html_escape(r)}</li>" for r in data.get("responsabilidades", []))
    epp_li = "".join(f"<li>{_html_escape(e)}</li>" for e in data.get("epp_requeridos", []))
    eq_li = "".join(f"<li>{_html_escape(q)}</li>" for q in data.get("equipos_herramientas_materiales", []))
    proh_li = "".join(f"<li>{_html_escape(p)}</li>" for p in data.get("prohibiciones_seguridad", []))

    pasos_rows = "".join(
        "<tr>"
        f'<td align="center">{_html_escape(p.get("numero_paso", ""))}</td>'
        f"<td>{_html_escape(p.get('etapa_del_trabajo', ''))}</td>"
        f"<td>{_html_escape(p.get('descripcion_operativa', ''))}</td>"
        f"<td>{_html_escape(p.get('riesgos_asociados', ''))}</td>"
        f"<td>{_html_escape(p.get('medidas_control_ds44', ''))}</td>"
        "</tr>"
        for p in data.get("secuencia_trabajo_seguro", [])
    )

    return f"""
    <html>
    <head>
    <style>
        body {{ font-family: Calibri, Arial, sans-serif; color: #0f172a; font-size: 9.5pt; line-height: 1.35; }}
        h1 {{ text-align: center; color: #1e293b; font-size: 14pt; margin-bottom: 6px; }}
        h2 {{ color: #1e293b; font-size: 10.5pt; border-bottom: 1px solid #cbd5e1; padding-bottom: 2px; margin-top: 12px; margin-bottom: 5px; }}
        .meta {{ background-color: #f8fafc; border: 1px solid #cbd5e1; padding: 6px 10px; margin-bottom: 10px; }}
        ul {{ margin-top: 3px; margin-bottom: 6px; padding-left: 18px; }}
        table.grid {{ width: 100%; border-collapse: collapse; margin-top: 6px; }}
        table.grid th {{ background-color: #1e293b; color: #ffffff; border: 1px solid #cbd5e1; padding: 5px; font-size: 8.5pt; }}
        table.grid td {{ border: 1px solid #cbd5e1; padding: 5px; vertical-align: top; font-size: 8.5pt; }}
    </style>
    </head>
    <body>
        {logo_block}
        <h1>{_html_escape(data.get("titulo_procedimiento", "PROCEDIMIENTO DE TRABAJO SEGURO"))}</h1>
        <div class="meta">
            <b>Empresa:</b> {_html_escape(data.get("empresa", ""))} &nbsp;|&nbsp;
            <b>Código:</b> {_html_escape(data.get("codigo_sugerido", "PTS-001"))} &nbsp;|&nbsp;
            <b>Fecha:</b> {datetime.now().strftime("%d-%m-%Y")}
        </div>

        <h2>1. OBJETIVO</h2>
        <p>{_html_escape(data.get("objetivo", ""))}</p>

        <h2>2. ALCANCE</h2>
        <p>{_html_escape(data.get("alcance", ""))}</p>

        <h2>3. RESPONSABILIDADES</h2>
        <ul>{resp_li}</ul>

        <h2>4. ELEMENTOS DE PROTECCIÓN PERSONAL (EPP)</h2>
        <ul>{epp_li}</ul>

        <h2>5. EQUIPOS, HERRAMIENTAS Y MATERIALES</h2>
        <ul>{eq_li}</ul>

        <h2>6. SECUENCIA DE TRABAJO SEGURO (PRELACIÓN DS 44)</h2>
        <table class="grid">
            <thead>
                <tr>
                    <th width="35">N°</th>
                    <th width="110">Etapa</th>
                    <th>Descripción Operativa</th>
                    <th>Riesgos Asociados</th>
                    <th>Medidas de Control (DS 44)</th>
                </tr>
            </thead>
            <tbody>{pasos_rows}</tbody>
        </table>

        <h2>7. PROHIBICIONES DE SEGURIDAD</h2>
        <ul>{proh_li}</ul>

        <h2>8. ACTUACIÓN ANTE EMERGENCIAS</h2>
        <p>{_html_escape(data.get("actuacion_ante_emergencias", ""))}</p>

        <h2>9. CONTROL DE FIRMAS</h2>
        <table class="grid">
            <thead>
                <tr>
                    <th>ELABORÓ (Prevención de Riesgos)</th>
                    <th>REVISÓ (Jefatura / Supervisión)</th>
                    <th>APROBÓ (Gerencia / Administración)</th>
                </tr>
            </thead>
            <tbody>
                <tr>
                    <td>{firma_prev_html}</td>
                    <td><br/><br/>Nombre:<br/>Cargo:<br/>Firma:</td>
                    <td><br/><br/>Nombre:<br/>Cargo:<br/>Firma:</td>
                </tr>
            </tbody>
        </table>
    </body>
    </html>
    """


def _render_irl_html(data: dict, logo_path: str | None = None) -> str:
    logo_html = _build_logo_html(logo_path)
    logo_block = f'<div style="margin-bottom:8px;">{logo_html}</div>' if logo_html else ""
    firma_prev_html = _html_escape(_formatear_bloque_prevencionista(data))

    epp_li = "".join(f"<li>{_html_escape(e)}</li>" for e in data.get("epp_obligatorios", []))
    proh_li = "".join(f"<li>{_html_escape(p)}</li>" for p in data.get("prohibiciones_especificas", []))

    riesgos_rows = "".join(
        "<tr>"
        f"<td>{_html_escape(r.get('peligro', ''))}</td>"
        f"<td>{_html_escape(r.get('riesgo_y_consecuencia', ''))}</td>"
        f"<td>{_html_escape(r.get('medidas_preventivas_y_control', ''))}</td>"
        f"<td>{_html_escape(r.get('metodo_trabajo_correcto', ''))}</td>"
        "</tr>"
        for r in data.get("riesgos_laborales_informados", [])
    )

    return f"""
    <html>
    <head>
    <style>
        body {{ font-family: Calibri, Arial, sans-serif; color: #0f172a; font-size: 9.5pt; line-height: 1.35; }}
        h1 {{ text-align: center; color: #1e293b; font-size: 14pt; margin-bottom: 6px; }}
        h2 {{ color: #1e293b; font-size: 10.5pt; border-bottom: 1px solid #cbd5e1; padding-bottom: 2px; margin-top: 12px; margin-bottom: 5px; }}
        .meta {{ background-color: #f8fafc; border: 1px solid #cbd5e1; padding: 6px 10px; margin-bottom: 10px; }}
        ul {{ margin-top: 3px; margin-bottom: 6px; padding-left: 18px; }}
        table.grid {{ width: 100%; border-collapse: collapse; margin-top: 6px; }}
        table.grid th {{ background-color: #1e293b; color: #ffffff; border: 1px solid #cbd5e1; padding: 5px; font-size: 8.5pt; }}
        table.grid td {{ border: 1px solid #cbd5e1; padding: 5px; vertical-align: top; font-size: 8.5pt; }}
    </style>
    </head>
    <body>
        {logo_block}
        <h1>{_html_escape(data.get("titulo_documento", "INFORMACIÓN DE RIESGOS LABORALES (IRL - DS 44)"))}</h1>
        <div class="meta">
            <b>Empresa:</b> {_html_escape(data.get("empresa", ""))}<br/>
            <b>Cargo del Trabajador:</b> {_html_escape(data.get("cargo_trabajador", ""))}<br/>
            <b>Marco Legal:</b> {_html_escape(data.get("marco_legal_ds44", "Art. 15 Decreto Supremo N° 44, Ministerio del Trabajo."))}
        </div>

        <h2>1. DESCRIPCIÓN DE FUNCIONES Y TAREAS</h2>
        <p>{_html_escape(data.get("descripcion_funciones_y_tareas", ""))}</p>

        <h2>2. RIESGOS LABORALES INHERENTES Y MÉTODOS DE TRABAJO CORRECTO</h2>
        <table class="grid">
            <thead>
                <tr>
                    <th>Peligro</th>
                    <th>Riesgo y Consecuencia</th>
                    <th>Medidas Preventivas (Prelación DS 44)</th>
                    <th>Método de Trabajo Correcto</th>
                </tr>
            </thead>
            <tbody>{riesgos_rows}</tbody>
        </table>

        <h2>3. ELEMENTOS DE PROTECCIÓN PERSONAL OBLIGATORIOS</h2>
        <ul>{epp_li}</ul>

        <h2>4. SUSTANCIAS PELIGROSAS O AGENTES PRESENTES</h2>
        <p>{_html_escape(data.get("sustancias_peligrosas_o_agentes", ""))}</p>

        <h2>5. PROHIBICIONES ESPECÍFICAS</h2>
        <ul>{proh_li}</ul>

        <h2>6. PROCEDIMIENTO DE EMERGENCIA Y PRIMEROS AUXILIOS</h2>
        <p>{_html_escape(data.get("procedimiento_emergencia_y_primeros_auxilios", ""))}</p>

        <h2>7. CONSTANCIA DE RECEPCIÓN Y TOMA DE CONOCIMIENTO (ART. 15 DS 44)</h2>
        <p>
            Declaro haber sido informado oportuna y convenientemente acerca de los riesgos que entrañan
            mis labores, de las medidas preventivas y de los métodos de trabajo correcto establecidos por la empresa.
        </p>
        <table class="grid">
            <thead>
                <tr>
                    <th>TRABAJADOR INFORMADO</th>
                    <th>RELATOR / PREVENCIÓN DE RIESGOS</th>
                </tr>
            </thead>
            <tbody>
                <tr>
                    <td><br/>Nombre Completo:<br/>RUT:<br/>Fecha:<br/><br/>Firma y Huella:</td>
                    <td>{firma_prev_html}</td>
                </tr>
            </tbody>
        </table>
    </body>
    </html>
    """


def _render_protocolo_karin_html(data: dict, logo_path: str | None = None) -> str:
    logo_html = _build_logo_html(logo_path)
    logo_block = f'<div style="margin-bottom:8px;">{logo_html}</div>' if logo_html else ""
    firma_prev_html = _html_escape(_formatear_bloque_prevencionista(data))
    marco_txt = _html_escape(
        ", ".join(
            data.get(
                "marco_legal",
                ["Ley N° 21.643", "D.S. N° 21 Mintrab", "Código del Trabajo Art. 2° y 211-A"],
            )
        )
    )

    def_rows = "".join(
        "<tr>"
        f"<td><b>{_html_escape(d.get('concepto', ''))}</b></td>"
        f"<td>{_html_escape(d.get('definicion_legal_y_ejemplos', ''))}</td>"
        "</tr>"
        for d in data.get("definiciones_legales", [])
    )

    med_li = "".join(
        f"<li>{_html_escape(m)}</li>" for m in data.get("medidas_preventivas_organizacionales", [])
    )
    canales_li = "".join(
        f"<li>{_html_escape(c)}</li>" for c in data.get("canales_denuncia_y_confidencialidad", [])
    )
    resg_li = "".join(
        f"<li>{_html_escape(r)}</li>" for r in data.get("medidas_resguardo_inmediatas", [])
    )

    etapas_rows = "".join(
        "<tr>"
        f"<td><b>{_html_escape(e.get('etapa', ''))}</b></td>"
        f'<td align="center"><b>{_html_escape(e.get("plazo_legal", ""))}</b></td>'
        f"<td>{_html_escape(e.get('acciones_obligatorias', ''))}</td>"
        "</tr>"
        for e in data.get("procedimiento_investigacion_y_plazos", [])
    )

    return f"""
    <html>
    <head>
    <style>
        body {{ font-family: Calibri, Arial, sans-serif; color: #0f172a; font-size: 9.5pt; line-height: 1.35; }}
        h1 {{ text-align: center; color: #1e293b; font-size: 13.5pt; margin-bottom: 6px; }}
        h2 {{ color: #1e293b; font-size: 10.5pt; border-bottom: 1px solid #cbd5e1; padding-bottom: 2px; margin-top: 12px; margin-bottom: 5px; }}
        .meta {{ background-color: #f8fafc; border: 1px solid #cbd5e1; padding: 6px 10px; margin-bottom: 10px; }}
        ul {{ margin-top: 3px; margin-bottom: 6px; padding-left: 18px; }}
        table.grid {{ width: 100%; border-collapse: collapse; margin-top: 6px; }}
        table.grid th {{ background-color: #6d28d9; color: #ffffff; border: 1px solid #cbd5e1; padding: 5px; font-size: 8.5pt; }}
        table.grid td {{ border: 1px solid #cbd5e1; padding: 5px; vertical-align: top; font-size: 8.5pt; }}
    </style>
    </head>
    <body>
        {logo_block}
        <h1>{_html_escape(data.get("titulo_protocolo", "PROTOCOLO DE PREVENCIÓN LEY KARIN (LEY 21.643)"))}</h1>
        <div class="meta">
            <b>Empresa:</b> {_html_escape(data.get("empresa", ""))} &nbsp;|&nbsp;
            <b>Rubro:</b> {_html_escape(data.get("rubro", ""))}<br/>
            <b>Código:</b> {_html_escape(data.get("codigo_sugerido", "PROT-LK-001"))} &nbsp;|&nbsp;
            <b>Fecha:</b> {datetime.now().strftime("%d-%m-%Y")}<br/>
            <b>Marco Legal:</b> {marco_txt}
        </div>

        <h2>1. OBJETIVO Y ALCANCE</h2>
        <p>{_html_escape(data.get("objetivo_y_alcance", ""))}</p>

        <h2>2. DEFINICIONES LEGALES Y CONDUCTAS PROHIBIDAS</h2>
        <table class="grid">
            <thead>
                <tr>
                    <th width="170">Concepto / Figura Legal</th>
                    <th>Definición Legal y Ejemplos en el Rubro</th>
                </tr>
            </thead>
            <tbody>{def_rows}</tbody>
        </table>

        <h2>3. DIAGNÓSTICO DE RIESGOS PSICOSOCIALES Y DE VIOLENCIA DEL RUBRO</h2>
        <p>{_html_escape(data.get("diagnostico_riesgos_rubro", ""))}</p>

        <h2>4. MEDIDAS PREVENTIVAS ORGANIZACIONALES Y AMBIENTALES (D.S. N° 21)</h2>
        <ul>{med_li}</ul>

        <h2>5. CANALES DE DENUNCIA, CONFIDENCIALIDAD Y PERSPECTIVA DE GÉNERO</h2>
        <ul>{canales_li}</ul>

        <h2>6. MEDIDAS DE RESGUARDO INMEDIATAS Y ATENCIÓN TEMPRANA</h2>
        <ul>{resg_li}</ul>

        <h2>7. PROCEDIMIENTO DE INVESTIGACIÓN Y PLAZOS LEGALES</h2>
        <table class="grid">
            <thead>
                <tr>
                    <th width="160">Etapa</th>
                    <th width="110">Plazo Legal</th>
                    <th>Acciones Obligatorias</th>
                </tr>
            </thead>
            <tbody>{etapas_rows}</tbody>
        </table>

        <h2>8. DIFUSIÓN, CAPACITACIÓN Y SEGUIMIENTO</h2>
        <p>{_html_escape(data.get("difusion_y_seguimiento", ""))}</p>

        <h2>9. CONTROL DE FIRMAS Y APROBACIÓN</h2>
        <table class="grid">
            <thead>
                <tr>
                    <th>ELABORÓ (Prevención de Riesgos)</th>
                    <th>REVISÓ (Comité Paritario / RR.HH.)</th>
                    <th>APROBÓ (Gerencia / Representante Legal)</th>
                </tr>
            </thead>
            <tbody>
                <tr>
                    <td>{firma_prev_html}</td>
                    <td><br/><br/>Nombre:<br/>Cargo:<br/>Firma:</td>
                    <td><br/><br/>Nombre:<br/>Cargo:<br/>Firma:</td>
                </tr>
            </tbody>
        </table>
    </body>
    </html>
    """



def _render_denuncia_karin_html(data: dict, logo_path: str | None = None) -> str:
    logo_html = _build_logo_html(logo_path)
    logo_block = f'<div style="margin-bottom:8px;">{logo_html}</div>' if logo_html else ""
    firma_prev_html = _html_escape(_formatear_bloque_prevencionista(data))
    marco_txt = _html_escape(
        ", ".join(data.get("marco_legal", ["Ley N° 21.643", "D.S. N° 21 Mintrab", "Circular SUSESO N° 3813"]))
    )
    der_li = "".join(f"<li>{_html_escape(d)}</li>" for d in data.get("derechos_y_garantias_partes", []))
    resg_rows = "".join(
        "<tr>"
        f"<td>{_html_escape(m.get('medida', ''))}</td>"
        f"<td>{_html_escape(m.get('responsable_ejecucion', ''))}</td>"
        f'<td align="center"><b>{_html_escape(m.get("plazo_implementacion", ""))}</b></td>'
        "</tr>"
        for m in data.get("medidas_resguardo_inmediatas", [])
    )

    return f"""
    <html>
    <head>
    <style>
        body {{ font-family: Calibri, Arial, sans-serif; color: #0f172a; font-size: 9.5pt; line-height: 1.35; }}
        h1 {{ text-align: center; color: #1e293b; font-size: 13.5pt; margin-bottom: 6px; }}
        h2 {{ color: #1e293b; font-size: 10.5pt; border-bottom: 1px solid #cbd5e1; padding-bottom: 2px; margin-top: 12px; margin-bottom: 5px; }}
        .meta {{ background-color: #f8fafc; border: 1px solid #cbd5e1; padding: 6px 10px; margin-bottom: 10px; }}
        ul {{ margin-top: 3px; margin-bottom: 6px; padding-left: 18px; }}
        table.grid {{ width: 100%; border-collapse: collapse; margin-top: 6px; }}
        table.grid th {{ background-color: #6d28d9; color: #ffffff; border: 1px solid #cbd5e1; padding: 5px; font-size: 8.5pt; }}
        table.grid td {{ border: 1px solid #cbd5e1; padding: 5px; vertical-align: top; font-size: 8.5pt; }}
    </style>
    </head>
    <body>
        {logo_block}
        <h1>{_html_escape(data.get("titulo_documento", "ACTA DE RECEPCIÓN DE DENUNCIA Y MEDIDAS DE RESGUARDO"))}</h1>
        <div class="meta">
            <b>Empresa:</b> {_html_escape(data.get("empresa", ""))} &nbsp;|&nbsp;
            <b>Rubro:</b> {_html_escape(data.get("rubro", ""))}<br/>
            <b>Registro Confidencial:</b> {_html_escape(data.get("codigo_registro", "DEN-LK-001"))} &nbsp;|&nbsp;
            <b>Fecha:</b> {datetime.now().strftime("%d-%m-%Y")}<br/>
            <b>Marco Legal:</b> {marco_txt}
        </div>

        <h2>1. ANTECEDENTES DE LA DENUNCIA Y CONTEXTO DE LOS HECHOS (RESERVADO)</h2>
        <p>{_html_escape(data.get("antecedentes_denuncia_y_contexto", ""))}</p>

        <h2>2. DERECHOS Y GARANTÍAS DE LAS PARTES (D.S. N° 21)</h2>
        <ul>{der_li}</ul>

        <h2>3. MEDIDAS DE RESGUARDO INMEDIATAS ADOPTADAS</h2>
        <table class="grid">
            <thead>
                <tr>
                    <th>Medida de Resguardo</th>
                    <th width="160">Responsable Ejecución</th>
                    <th width="110">Plazo</th>
                </tr>
            </thead>
            <tbody>{resg_rows}</tbody>
        </table>

        <h2>4. DERIVACIÓN A ATENCIÓN PSICOLÓGICA TEMPRANA (ORGANISMO ADMINISTRADOR)</h2>
        <p>{_html_escape(data.get("derivacion_atencion_psicologica", ""))}</p>

        <h2>5. CONTINUIDAD DEL PROCEDIMIENTO Y PLAZOS LEGALES (3 / 30 DÍAS)</h2>
        <p>{_html_escape(data.get("proximos_pasos_y_plazos", ""))}</p>

        <h2>6. CONSTANCIA DE RECEPCIÓN CONFIDENCIAL Y FIRMAS</h2>
        <table class="grid">
            <thead>
                <tr>
                    <th>PERSONA DENUNCIANTE</th>
                    <th>RECEPTOR / PREVENCIÓN O RR.HH.</th>
                </tr>
            </thead>
            <tbody>
                <tr>
                    <td><br/>Nombre Completo:<br/>RUT:<br/>Cargo / Área:<br/>Hora Recepción:<br/><br/>Firma:</td>
                    <td>{firma_prev_html}</td>
                </tr>
            </tbody>
        </table>
    </body>
    </html>
    """


def _render_investigacion_karin_html(data: dict, logo_path: str | None = None) -> str:
    logo_html = _build_logo_html(logo_path)
    logo_block = f'<div style="margin-bottom:8px;">{logo_html}</div>' if logo_html else ""
    firma_prev_html = _html_escape(_formatear_bloque_prevencionista(data))
    marco_txt = _html_escape(
        ", ".join(data.get("marco_legal", ["Ley N° 21.643", "D.S. N° 21 Mintrab", "Código del Trabajo Art. 211-B"]))
    )
    pautas_li = "".join(f"<li>{_html_escape(x)}</li>" for x in data.get("pauta_entrevistas_y_valoracion_prueba", []))
    dil_rows = "".join(
        "<tr>"
        f'<td align="center">{_html_escape(d.get("numero_diligencia", ""))}</td>'
        f"<td><b>{_html_escape(d.get('etapa_o_actuacion', ''))}</b></td>"
        f'<td align="center"><b>{_html_escape(d.get("plazo_referencial", ""))}</b></td>'
        f"<td>{_html_escape(d.get('descripcion_metodologica', ''))}</td>"
        "</tr>"
        for d in data.get("cronograma_diligencias", [])
    )

    return f"""
    <html>
    <head>
    <style>
        body {{ font-family: Calibri, Arial, sans-serif; color: #0f172a; font-size: 9.5pt; line-height: 1.35; }}
        h1 {{ text-align: center; color: #1e293b; font-size: 13.5pt; margin-bottom: 6px; }}
        h2 {{ color: #1e293b; font-size: 10.5pt; border-bottom: 1px solid #cbd5e1; padding-bottom: 2px; margin-top: 12px; margin-bottom: 5px; }}
        .meta {{ background-color: #f8fafc; border: 1px solid #cbd5e1; padding: 6px 10px; margin-bottom: 10px; }}
        ul {{ margin-top: 3px; margin-bottom: 6px; padding-left: 18px; }}
        table.grid {{ width: 100%; border-collapse: collapse; margin-top: 6px; }}
        table.grid th {{ background-color: #6d28d9; color: #ffffff; border: 1px solid #cbd5e1; padding: 5px; font-size: 8.5pt; }}
        table.grid td {{ border: 1px solid #cbd5e1; padding: 5px; vertical-align: top; font-size: 8.5pt; }}
    </style>
    </head>
    <body>
        {logo_block}
        <h1>{_html_escape(data.get("titulo_documento", "PAUTA E INFORME DE INVESTIGACIÓN INTERNA LEY KARIN"))}</h1>
        <div class="meta">
            <b>Empresa:</b> {_html_escape(data.get("empresa", ""))} &nbsp;|&nbsp;
            <b>Rubro:</b> {_html_escape(data.get("rubro", ""))}<br/>
            <b>Expediente Reservado:</b> {_html_escape(data.get("codigo_expediente", "INV-LK-001"))} &nbsp;|&nbsp;
            <b>Fecha:</b> {datetime.now().strftime("%d-%m-%Y")}<br/>
            <b>Marco Legal:</b> {marco_txt}
        </div>

        <h2>1. OBJETIVO Y PRINCIPIOS RECTORES DE LA INVESTIGACIÓN</h2>
        <p>{_html_escape(data.get("objetivo_y_principios_investigacion", ""))}</p>

        <h2>2. CRONOGRAMA DE DILIGENCIAS INVESTIGATIVAS (PLAZO MÁXIMO 30 DÍAS)</h2>
        <table class="grid">
            <thead>
                <tr>
                    <th width="35">N°</th>
                    <th width="145">Etapa / Actuación</th>
                    <th width="105">Plazo</th>
                    <th>Metodología y Resguardo</th>
                </tr>
            </thead>
            <tbody>{dil_rows}</tbody>
        </table>

        <h2>3. PAUTA DE ENTREVISTAS Y VALORACIÓN OBJETIVA DE PRUEBAS</h2>
        <ul>{pautas_li}</ul>

        <h2>4. ESTRUCTURA DE CONCLUSIONES, MEDIDAS CORRECTIVAS Y SANCIONES</h2>
        <p>{_html_escape(data.get("estructura_conclusiones_y_medidas", ""))}</p>

        <h2>5. REMISIÓN A LA DIRECCIÓN DEL TRABAJO</h2>
        <p>{_html_escape(data.get("remision_inspeccion_trabajo", ""))}</p>

        <h2>6. FIRMA DE PERSONA INVESTIGADORA Y CONTROL DE REMISIÓN</h2>
        <table class="grid">
            <thead>
                <tr>
                    <th>PERSONA INVESTIGADORA DESIGNADA</th>
                    <th>REPRESENTANTE LEGAL / REMISIÓN DT</th>
                </tr>
            </thead>
            <tbody>
                <tr>
                    <td>{firma_prev_html}</td>
                    <td><br/>Nombre:<br/>Cargo:<br/>Fecha Remisión DT:<br/><br/>Firma:</td>
                </tr>
            </tbody>
        </table>
    </body>
    </html>
    """



def _render_secciones_riohs_html(secciones: list[dict]) -> str:
    bloques = []
    for sec in secciones:
        pts_li = "".join(f"<li>{_html_escape(p)}</li>" for p in sec.get("puntos_clave", []))
        ul_block = f"<ul>{pts_li}</ul>" if pts_li else ""
        bloques.append(
            f"<h3>{_html_escape(sec.get('titulo_capitulo', ''))}</h3>"
            f"<p>{_html_escape(sec.get('contenido_articulado', ''))}</p>"
            f"{ul_block}"
        )
    return "".join(bloques)


def _render_riohs_completo_html(data: dict, logo_path: str | None = None) -> str:
    logo_html = _build_logo_html(logo_path)
    logo_block = f'<div style="margin-bottom:8px;">{logo_html}</div>' if logo_html else ""
    firma_prev_html = _html_escape(_formatear_bloque_prevencionista(data))
    marco_txt = _html_escape(
        ", ".join(data.get("marco_legal", ["Código del Trabajo Arts. 153-157", "D.S. N° 44", "Ley N° 21.643"]))
    )
    return f"""
    <html>
    <head>
    <style>
        body {{ font-family: Calibri, Arial, sans-serif; color: #0f172a; font-size: 9.5pt; line-height: 1.35; }}
        h1 {{ text-align: center; color: #1e293b; font-size: 14pt; margin-bottom: 6px; }}
        h2 {{ background-color: #0f766e; color: #ffffff; font-size: 10.5pt; padding: 4px 8px; margin-top: 14px; margin-bottom: 6px; }}
        h3 {{ color: #1e293b; font-size: 10pt; border-bottom: 1px solid #cbd5e1; padding-bottom: 2px; margin-top: 10px; margin-bottom: 4px; }}
        .meta {{ background-color: #f8fafc; border: 1px solid #cbd5e1; padding: 6px 10px; margin-bottom: 10px; }}
        ul {{ margin-top: 3px; margin-bottom: 6px; padding-left: 18px; }}
        table.grid {{ width: 100%; border-collapse: collapse; margin-top: 8px; }}
        table.grid th {{ background-color: #1e293b; color: #ffffff; border: 1px solid #cbd5e1; padding: 5px; font-size: 8.5pt; }}
        table.grid td {{ border: 1px solid #cbd5e1; padding: 5px; vertical-align: top; font-size: 8.5pt; }}
    </style>
    </head>
    <body>
        {logo_block}
        <h1>{_html_escape(data.get("titulo_documento", "REGLAMENTO INTERNO DE ORDEN, HIGIENE Y SEGURIDAD"))}</h1>
        <div class="meta">
            <b>Empresa:</b> {_html_escape(data.get("empresa", ""))} &nbsp;|&nbsp;
            <b>Rubro:</b> {_html_escape(data.get("rubro", ""))}<br/>
            <b>Código:</b> {_html_escape(data.get("codigo_documento", "RIOHS-001"))} &nbsp;|&nbsp;
            <b>Fecha:</b> {datetime.now().strftime("%d-%m-%Y")}<br/>
            <b>Marco Legal:</b> {marco_txt}
        </div>
        <h2>PREÁMBULO Y ALCANCE REGLAMENTARIO</h2>
        <p>{_html_escape(data.get("preambulo_y_alcance", ""))}</p>
        <h2>LIBRO I: NORMAS DE ORDEN (CÓDIGO DEL TRABAJO)</h2>
        {_render_secciones_riohs_html(data.get("libro_1_orden", []))}
        <h2>LIBRO II: NORMAS DE HIGIENE Y SEGURIDAD (D.S. N° 44 Y LEY 16.744)</h2>
        {_render_secciones_riohs_html(data.get("libro_2_higiene_seguridad_ds44", []))}
        <h2>LIBRO III: PROTOCOLO DE PREVENCIÓN E INVESTIGACIÓN LEY KARIN (LEY 21.643)</h2>
        {_render_secciones_riohs_html(data.get("libro_3_ley_karin", []))}
        <h2>DISPOSICIONES FINALES: VIGENCIA, DISTRIBUCIÓN Y REGISTRO LEGAL</h2>
        <p>{_html_escape(data.get("vigencia_distribucion_y_registro", ""))}</p>
        <table class="grid">
            <thead>
                <tr>
                    <th>ELABORÓ (Prevención de Riesgos)</th>
                    <th>REVISÓ (Comité Paritario / Sindicato)</th>
                    <th>APROBÓ (Representante Legal)</th>
                </tr>
            </thead>
            <tbody>
                <tr>
                    <td>{firma_prev_html}</td>
                    <td><br/><br/>Nombre:<br/>Cargo:<br/>Firma:</td>
                    <td><br/><br/>Nombre:<br/>Cargo:<br/>Firma:</td>
                </tr>
            </tbody>
        </table>
    </body>
    </html>
    """


def _render_anexo_riohs_html(data: dict, logo_path: str | None = None) -> str:
    logo_html = _build_logo_html(logo_path)
    logo_block = f'<div style="margin-bottom:8px;">{logo_html}</div>' if logo_html else ""
    firma_prev_html = _html_escape(_formatear_bloque_prevencionista(data))
    marco_txt = _html_escape(
        ", ".join(data.get("marco_legal", ["D.S. N° 44 Mintrab", "Ley N° 21.643", "Ley N° 21.561"]))
    )
    return f"""
    <html>
    <head>
    <style>
        body {{ font-family: Calibri, Arial, sans-serif; color: #0f172a; font-size: 9.5pt; line-height: 1.35; }}
        h1 {{ text-align: center; color: #1e293b; font-size: 13.5pt; margin-bottom: 6px; }}
        h2 {{ background-color: #0f766e; color: #ffffff; font-size: 10.5pt; padding: 4px 8px; margin-top: 12px; margin-bottom: 5px; }}
        h3 {{ color: #1e293b; font-size: 10pt; border-bottom: 1px solid #cbd5e1; padding-bottom: 2px; margin-top: 9px; margin-bottom: 4px; }}
        .meta {{ background-color: #f8fafc; border: 1px solid #cbd5e1; padding: 6px 10px; margin-bottom: 10px; }}
        ul {{ margin-top: 3px; margin-bottom: 6px; padding-left: 18px; }}
        table.grid {{ width: 100%; border-collapse: collapse; margin-top: 8px; }}
        table.grid th {{ background-color: #1e293b; color: #ffffff; border: 1px solid #cbd5e1; padding: 5px; font-size: 8.5pt; }}
        table.grid td {{ border: 1px solid #cbd5e1; padding: 5px; vertical-align: top; font-size: 8.5pt; }}
    </style>
    </head>
    <body>
        {logo_block}
        <h1>{_html_escape(data.get("titulo_documento", "ANEXO DE ACTUALIZACIÓN REGLAMENTO INTERNO"))}</h1>
        <div class="meta">
            <b>Empresa:</b> {_html_escape(data.get("empresa", ""))} &nbsp;|&nbsp;
            <b>Rubro:</b> {_html_escape(data.get("rubro", ""))}<br/>
            <b>Código Anexo:</b> {_html_escape(data.get("codigo_anexo", "ANX-RIOHS-001"))} &nbsp;|&nbsp;
            <b>Fecha:</b> {datetime.now().strftime("%d-%m-%Y")}<br/>
            <b>Marco Legal:</b> {marco_txt}
        </div>
        <h2>1. ANTECEDENTES Y FUNDAMENTO LEGAL DE LA ACTUALIZACIÓN</h2>
        <p>{_html_escape(data.get("antecedentes_actualizacion", ""))}</p>
        <h2>2. CLÁUSULAS MODIFICATORIAS E INCORPORACIONES NORMATIVAS</h2>
        {_render_secciones_riohs_html(data.get("clausulas_actualizadas", []))}
        <h2>3. VIGENCIA, PUBLICIDAD Y DEPÓSITO ANTE AUTORIDADES</h2>
        <p>{_html_escape(data.get("vigencia_y_deposito_legal", ""))}</p>
        <table class="grid">
            <thead>
                <tr>
                    <th>ELABORÓ (Prevención de Riesgos)</th>
                    <th>REVISÓ (Comité Paritario / RR.HH.)</th>
                    <th>APROBÓ (Representante Legal)</th>
                </tr>
            </thead>
            <tbody>
                <tr>
                    <td>{firma_prev_html}</td>
                    <td><br/><br/>Nombre:<br/>Cargo:<br/>Firma:</td>
                    <td><br/><br/>Nombre:<br/>Cargo:<br/>Firma:</td>
                </tr>
            </tbody>
        </table>
    </body>
    </html>
    """


def _render_acta_riohs_html(data: dict, logo_path: str | None = None) -> str:
    logo_html = _build_logo_html(logo_path)
    logo_block = f'<div style="margin-bottom:8px;">{logo_html}</div>' if logo_html else ""
    firma_prev_html = _html_escape(_formatear_bloque_prevencionista(data))
    marco_txt = _html_escape(
        ", ".join(data.get("marco_legal", ["Art. 156 Código del Trabajo", "D.S. N° 44 Mintrab", "Ley N° 21.643"]))
    )
    mat_li = "".join(f"<li>{_html_escape(m)}</li>" for m in data.get("materias_principales_informadas", []))
    comp_li = "".join(f"<li>{_html_escape(c)}</li>" for c in data.get("compromisos_cumplimiento", []))
    return f"""
    <html>
    <head>
    <style>
        body {{ font-family: Calibri, Arial, sans-serif; color: #0f172a; font-size: 9.5pt; line-height: 1.35; }}
        h1 {{ text-align: center; color: #1e293b; font-size: 13.5pt; margin-bottom: 6px; }}
        h2 {{ color: #1e293b; font-size: 10.5pt; border-bottom: 1px solid #cbd5e1; padding-bottom: 2px; margin-top: 12px; margin-bottom: 5px; }}
        .meta {{ background-color: #f8fafc; border: 1px solid #cbd5e1; padding: 6px 10px; margin-bottom: 10px; }}
        ul {{ margin-top: 3px; margin-bottom: 6px; padding-left: 18px; }}
        table.grid {{ width: 100%; border-collapse: collapse; margin-top: 8px; }}
        table.grid th {{ background-color: #0f766e; color: #ffffff; border: 1px solid #cbd5e1; padding: 5px; font-size: 8.5pt; }}
        table.grid td {{ border: 1px solid #cbd5e1; padding: 5px; vertical-align: top; font-size: 8.5pt; }}
    </style>
    </head>
    <body>
        {logo_block}
        <h1>{_html_escape(data.get("titulo_documento", "COMPROBANTE DE ENTREGA DE REGLAMENTO INTERNO (RIOHS)"))}</h1>
        <div class="meta">
            <b>Empresa:</b> {_html_escape(data.get("empresa", ""))} &nbsp;|&nbsp;
            <b>Rubro:</b> {_html_escape(data.get("rubro", ""))}<br/>
            <b>Registro:</b> {_html_escape(data.get("codigo_registro", "ACT-RIOHS-001"))} &nbsp;|&nbsp;
            <b>Fecha:</b> {datetime.now().strftime("%d-%m-%Y")}<br/>
            <b>Marco Legal:</b> {marco_txt}
        </div>
        <h2>1. CONSTANCIA DE RECEPCIÓN GRATUITA (ART. 156 CÓDIGO DEL TRABAJO)</h2>
        <p>{_html_escape(data.get("texto_declaracion_recepcion", ""))}</p>
        <h2>2. MATERIAS REGLAMENTARIAS Y PREVENTIVAS INFORMADAS</h2>
        <ul>{mat_li}</ul>
        <h2>3. COMPROMISOS DE CUMPLIMIENTO Y CONVIVENCIA LABORAL</h2>
        <ul>{comp_li}</ul>
        <h2>4. REGISTRO Y ARCHIVO DOCUMENTAL</h2>
        <p>{_html_escape(data.get("instrucciones_archivo_carpeta", ""))}</p>
        <h2>5. INDIVIDUALIZACIÓN Y FIRMA DEL TRABAJADOR</h2>
        <table class="grid">
            <thead>
                <tr>
                    <th>TRABAJADOR RECEPCIONISTA</th>
                    <th>ENTREGA / PREVENCIÓN DE RIESGOS O RR.HH.</th>
                </tr>
            </thead>
            <tbody>
                <tr>
                    <td><br/>Nombre Completo:<br/>RUT:<br/>Cargo / Área:<br/>Fecha Recepción:<br/><br/>Firma y Huella:</td>
                    <td>{firma_prev_html}</td>
                </tr>
            </tbody>
        </table>
    </body>
    </html>
    """



def _render_plan_emergencia_html(data: dict, logo_path: str | None = None) -> str:
    logo_html = _build_logo_html(logo_path)
    logo_block = f'<div style="margin-bottom:8px;">{logo_html}</div>' if logo_html else ""
    firma_prev_html = _html_escape(_formatear_bloque_prevencionista(data))
    marco_txt = _html_escape(", ".join(data.get("marco_legal", ["D.S. N° 44 Mintrab", "D.S. N° 594 Minsal", "Ley N° 16.744"])))
    amenazas_rows = "".join(f"<tr><td><b>{_html_escape(a.get('tipo_amenaza',''))}</b></td><td>{_html_escape(a.get('nivel_riesgo',''))}</td><td>{_html_escape(a.get('zonas_afectadas',''))}</td><td>{_html_escape(a.get('medidas_mitigacion',''))}</td></tr>" for a in data.get("analisis_amenazas", []))
    brigada_rows = "".join(f"<tr><td><b>{_html_escape(r.get('rol',''))}</b></td><td>{_html_escape(r.get('funciones_antes',''))}</td><td>{_html_escape(r.get('funciones_durante',''))}</td><td>{_html_escape(r.get('funciones_despues',''))}</td></tr>" for r in data.get("estructura_organizacional_brigada", []))
    procs_html = "".join(f"<h3>{_html_escape(p.get('escenario',''))}</h3><ul>" + "".join(f"<li>{_html_escape(st)}</li>" for st in p.get("pasos_actuacion", [])) + "</ul>" for p in data.get("procedimientos_actuacion", []))
    tel_rows = "".join(f"<tr><td><b>{_html_escape(c.get('entidad',''))}</b></td><td><b>{_html_escape(c.get('telefono_contacto',''))}</b></td><td>{_html_escape(c.get('observacion',''))}</td></tr>" for c in data.get("telefonos_emergencia", []))
    return f"""<html><head><style>body{{font-family:Calibri,Arial,sans-serif;color:#0f172a;font-size:9.5pt;line-height:1.35}}h1{{text-align:center;color:#1e293b;font-size:14pt;margin-bottom:6px}}h2{{background-color:#b91c1c;color:#fff;font-size:10.5pt;padding:4px 8px;margin-top:12px;margin-bottom:5px}}h3{{color:#1e293b;font-size:10pt;border-bottom:1px solid #cbd5e1;padding-bottom:2px;margin-top:8px;margin-bottom:4px}}.meta{{background-color:#f8fafc;border:1px solid #cbd5e1;padding:6px 10px;margin-bottom:10px}}table.grid{{width:100%;border-collapse:collapse;margin-top:6px}}table.grid th{{background-color:#1e293b;color:#fff;border:1px solid #cbd5e1;padding:5px;font-size:8.5pt}}table.grid td{{border:1px solid #cbd5e1;padding:5px;vertical-align:top;font-size:8.5pt}}</style></head><body>{logo_block}<h1>{_html_escape(data.get("titulo_documento", "PLAN INTEGRAL DE EMERGENCIA Y EVACUACIÓN"))}</h1><div class="meta"><b>Empresa:</b> {_html_escape(data.get("empresa", ""))} | <b>Rubro:</b> {_html_escape(data.get("rubro", ""))}<br/><b>Centro:</b> {_html_escape(data.get("centro_trabajo", ""))} | <b>Código:</b> {_html_escape(data.get("codigo_documento", "PE-SST-001"))} | <b>Fecha:</b> {datetime.now().strftime("%d-%m-%Y")}<br/><b>Marco Legal:</b> {marco_txt}</div><h2>1. OBJETIVO Y ALCANCE (ART. 184 BIS CT)</h2><p>{_html_escape(data.get("objetivo_y_alcance", ""))}</p><h2>2. ANÁLISIS DE AMENAZAS</h2><table class="grid"><thead><tr><th>Amenaza</th><th>Nivel Riesgo</th><th>Zonas Críticas</th><th>Medidas Mitigación</th></tr></thead><tbody>{amenazas_rows}</tbody></table><h2>3. BRIGADA DE EMERGENCIA</h2><table class="grid"><thead><tr><th>Rol</th><th>ANTES</th><th>DURANTE</th><th>DESPUÉS</th></tr></thead><tbody>{brigada_rows}</tbody></table><h2>4. PROCEDIMIENTOS OPERATIVOS</h2>{procs_html}<h2>5. VÍAS DE EVACUACIÓN Y ZONAS DE SEGURIDAD</h2><p>{_html_escape(data.get("rutas_evacuacion_y_zonas_seguridad", ""))}</p><h2>6. DIRECTORIO DE EMERGENCIA</h2><table class="grid"><thead><tr><th>Entidad</th><th>Teléfono</th><th>Observación</th></tr></thead><tbody>{tel_rows}</tbody></table><table class="grid" style="margin-top:12px;"><thead><tr><th>ELABORÓ (Prevención)</th><th>REVISÓ (Brigada / CPHS)</th><th>APROBÓ (Representante Legal)</th></tr></thead><tbody><tr><td>{firma_prev_html}</td><td><br/><br/>Nombre:<br/>Cargo:<br/>Firma:</td><td><br/><br/>Nombre:<br/>Cargo:<br/>Firma:</td></tr></tbody></table></body></html>"""


def _render_informe_simulacro_html(data: dict, logo_path: str | None = None) -> str:
    logo_html = _build_logo_html(logo_path)
    logo_block = f'<div style="margin-bottom:8px;">{logo_html}</div>' if logo_html else ""
    firma_prev_html = _html_escape(_formatear_bloque_prevencionista(data))
    marco_txt = _html_escape(", ".join(data.get("marco_legal", ["D.S. N° 44 Mintrab", "D.S. N° 594 Minsal"])))
    tiempos_rows = "".join(f"<tr><td>{_html_escape(h.get('evento_o_sector',''))}</td><td>{_html_escape(h.get('tiempo_objetivo',''))}</td><td>{_html_escape(h.get('tiempo_registrado',''))}</td><td>{_html_escape(h.get('observacion',''))}</td></tr>" for h in data.get("cronograma_y_tiempos_evacuacion", []))
    ev_li = "".join(f"<li>{_html_escape(e)}</li>" for e in data.get("evaluacion_desempeno", []))
    br_li = "".join(f"<li>{_html_escape(b)}</li>" for b in data.get("brechas_detectadas", []))
    mej_rows = "".join(f"<tr><td>{_html_escape(m.get('hallazgo',''))}</td><td>{_html_escape(m.get('accion_correctiva',''))}</td><td>{_html_escape(m.get('responsable',''))}</td><td>{_html_escape(m.get('plazo_implementacion',''))}</td></tr>" for m in data.get("plan_mejora_simulacro", []))
    return f"""<html><head><style>body{{font-family:Calibri,Arial,sans-serif;color:#0f172a;font-size:9.5pt;line-height:1.35}}h1{{text-align:center;color:#1e293b;font-size:13.5pt;margin-bottom:6px}}h2{{background-color:#0f766e;color:#fff;font-size:10.5pt;padding:4px 8px;margin-top:12px;margin-bottom:5px}}.meta{{background-color:#f8fafc;border:1px solid #cbd5e1;padding:6px 10px;margin-bottom:10px}}table.grid{{width:100%;border-collapse:collapse;margin-top:6px}}table.grid th{{background-color:#1e293b;color:#fff;border:1px solid #cbd5e1;padding:5px;font-size:8.5pt}}table.grid td{{border:1px solid #cbd5e1;padding:5px;vertical-align:top;font-size:8.5pt}}</style></head><body>{logo_block}<h1>{_html_escape(data.get("titulo_documento", "INFORME DE EVALUACIÓN DE SIMULACRO"))}</h1><div class="meta"><b>Empresa:</b> {_html_escape(data.get("empresa", ""))} | <b>Rubro:</b> {_html_escape(data.get("rubro", ""))}<br/><b>Código:</b> {_html_escape(data.get("codigo_registro", "SIM-SST-001"))} | <b>Fecha:</b> {datetime.now().strftime("%d-%m-%Y")} | <b>Marco Legal:</b> {marco_txt}</div><h2>1. ANTECEDENTES</h2><p>{_html_escape(data.get("antecedentes_simulacro", ""))}</p><h2>2. TIEMPOS DE EVACUACIÓN</h2><table class="grid"><thead><tr><th>Hito / Sector</th><th>Objetivo</th><th>Registrado</th><th>Observaciones</th></tr></thead><tbody>{tiempos_rows}</tbody></table><h2>3. EVALUACIÓN DE DESEMPEÑO</h2><ul>{ev_li}</ul><h2>4. BRECHAS DETECTADAS</h2><ul>{br_li}</ul><h2>5. PLAN DE MEJORA</h2><table class="grid"><thead><tr><th>Hallazgo</th><th>Acción Correctiva</th><th>Responsable</th><th>Plazo</th></tr></thead><tbody>{mej_rows}</tbody></table><h2>6. CONCLUSIÓN</h2><p>{_html_escape(data.get("conclusion_general", ""))}</p><table class="grid" style="margin-top:10px;"><thead><tr><th>EVALUADOR (Prevención)</th><th>BRIGADA / CPHS</th><th>GERENCIA</th></tr></thead><tbody><tr><td>{firma_prev_html}</td><td><br/><br/>Nombre:<br/>Cargo:<br/>Firma:</td><td><br/><br/>Nombre:<br/>Cargo:<br/>Firma:</td></tr></tbody></table></body></html>"""


def _render_inventario_emergencia_html(data: dict, logo_path: str | None = None) -> str:
    logo_html = _build_logo_html(logo_path)
    logo_block = f'<div style="margin-bottom:8px;">{logo_html}</div>' if logo_html else ""
    firma_prev_html = _html_escape(_formatear_bloque_prevencionista(data))
    marco_txt = _html_escape(", ".join(data.get("marco_legal", ["D.S. N° 594 Minsal Arts. 44-52", "NCh 2111"])))
    inv_rows = "".join(f"<tr><td><b>{_html_escape(f.get('codigo_equipo',''))}</b></td><td>{_html_escape(f.get('tipo_recurso',''))}</td><td>{_html_escape(f.get('ubicacion_exacta',''))}</td><td>{_html_escape(f.get('capacidad_o_especificacion',''))}</td><td>{_html_escape(f.get('senaletica_y_acceso',''))}</td><td>{_html_escape(f.get('fecha_ultima_mantencion',''))}</td><td><b>{_html_escape(f.get('estado_operativo',''))}</b></td><td>{_html_escape(f.get('accion_requerida',''))}</td></tr>" for f in data.get("filas_inventario", []))
    obs_li = "".join(f"<li>{_html_escape(o)}</li>" for o in data.get("observaciones_generales", []))
    return f"""<html><head><style>body{{font-family:Calibri,Arial,sans-serif;color:#0f172a;font-size:9pt;line-height:1.3}}h1{{text-align:center;color:#1e293b;font-size:13pt;margin-bottom:5px}}h2{{background-color:#0f766e;color:#fff;font-size:10pt;padding:3px 8px;margin-top:10px;margin-bottom:4px}}.meta{{background-color:#f8fafc;border:1px solid #cbd5e1;padding:5px 8px;margin-bottom:8px}}table.grid{{width:100%;border-collapse:collapse;margin-top:5px}}table.grid th{{background-color:#1e293b;color:#fff;border:1px solid #cbd5e1;padding:4px;font-size:8pt}}table.grid td{{border:1px solid #cbd5e1;padding:4px;vertical-align:top;font-size:8pt}}</style></head><body>{logo_block}<h1>{_html_escape(data.get("titulo_documento", "CATASTRO DE EQUIPAMIENTO DE EMERGENCIA (D.S. N° 594)"))}</h1><div class="meta"><b>Empresa:</b> {_html_escape(data.get("empresa", ""))} | <b>Rubro:</b> {_html_escape(data.get("rubro", ""))} | <b>Código:</b> {_html_escape(data.get("codigo_inventario", "INV-EMERG-001"))} | <b>Fecha:</b> {datetime.now().strftime("%d-%m-%Y")}<br/><b>Marco Legal:</b> {marco_txt}</div><p><b>Resumen D.S. N° 594:</b> {_html_escape(data.get("resumen_cumplimiento_ds594", ""))}</p><table class="grid"><thead><tr><th>Código</th><th>Recurso</th><th>Ubicación</th><th>Capacidad / Potencial</th><th>Señalética y Acceso</th><th>Mantención</th><th>Estado</th><th>Acción Requerida</th></tr></thead><tbody>{inv_rows}</tbody></table><h2>OBSERVACIONES</h2><ul>{obs_li}</ul><table class="grid" style="margin-top:8px;"><thead><tr><th>ELABORÓ (Prevención)</th><th>MANTENCIÓN / CPHS</th><th>REPRESENTANTE LEGAL</th></tr></thead><tbody><tr><td>{firma_prev_html}</td><td><br/>Nombre:<br/>Cargo:<br/>Firma:</td><td><br/>Nombre:<br/>Cargo:<br/>Firma:</td></tr></tbody></table></body></html>"""


def exportar_documento_pdf(
    data: dict, filepath: str, logo_path: str | None = None
) -> str:
    logo_real = logo_path or data.get("logo_path")

    if "filas_karin" in data:
        html = _render_matriz_karin_html(data, logo_path=logo_real)
        orientation = QPageLayout.Orientation.Landscape
    elif "procedimiento_investigacion_y_plazos" in data:
        html = _render_protocolo_karin_html(data, logo_path=logo_real)
        orientation = QPageLayout.Orientation.Portrait
    elif "antecedentes_denuncia_y_contexto" in data:
        html = _render_denuncia_karin_html(data, logo_path=logo_real)
        orientation = QPageLayout.Orientation.Portrait
    elif "cronograma_diligencias" in data:
        html = _render_investigacion_karin_html(data, logo_path=logo_real)
        orientation = QPageLayout.Orientation.Portrait
    elif "libro_1_orden" in data:
        html = _render_riohs_completo_html(data, logo_path=logo_real)
        orientation = QPageLayout.Orientation.Portrait
    elif "clausulas_actualizadas" in data:
        html = _render_anexo_riohs_html(data, logo_path=logo_real)
        orientation = QPageLayout.Orientation.Portrait
    elif "texto_declaracion_recepcion" in data:
        html = _render_acta_riohs_html(data, logo_path=logo_real)
        orientation = QPageLayout.Orientation.Portrait
    elif "estructura_organizacional_brigada" in data:
        html = _render_plan_emergencia_html(data, logo_path=logo_real)
        orientation = QPageLayout.Orientation.Portrait
    elif "cronograma_y_tiempos_evacuacion" in data:
        html = _render_informe_simulacro_html(data, logo_path=logo_real)
        orientation = QPageLayout.Orientation.Portrait
    elif "filas_inventario" in data:
        html = _render_inventario_emergencia_html(data, logo_path=logo_real)
        orientation = QPageLayout.Orientation.Landscape
    elif "filas" in data:
        html = _render_miper_html(data, logo_path=logo_real)
        orientation = QPageLayout.Orientation.Landscape
    elif "secuencia_trabajo_seguro" in data:
        html = _render_pts_html(data, logo_path=logo_real)
        orientation = QPageLayout.Orientation.Portrait
    elif "riesgos_laborales_informados" in data:
        html = _render_irl_html(data, logo_path=logo_real)
        orientation = QPageLayout.Orientation.Portrait
    else:
        raise ValueError("El formato del documento JSON no corresponde a un tipo soportado.")

    writer = QPdfWriter(filepath)
    writer.setResolution(96)
    layout = QPageLayout(
        QPageSize(QPageSize.PageSizeId.Letter),
        orientation,
        QMarginsF(10, 10, 10, 10),
        QPageLayout.Unit.Millimeter,
    )
    writer.setPageLayout(layout)

    doc = QTextDocument()
    doc.setHtml(html)
    page_rect = layout.paintRectPixels(writer.resolution())
    doc.setPageSize(QSizeF(page_rect.width(), page_rect.height()))

    print_fn = getattr(doc, "print_", None) or getattr(doc, "print")
    print_fn(writer)

    return filepath
