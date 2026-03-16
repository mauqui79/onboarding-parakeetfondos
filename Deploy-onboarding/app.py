"""
Parakeet Fondos — Onboarding KYC
Versión 5.0: envío por mail con Resend (adjuntos incluidos).
"""

import base64
import io
import os
import re
import tempfile
from datetime import datetime

from flask import Flask, jsonify, render_template, request
from openpyxl import Workbook
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from PIL import Image as PILImage

# ReportLab para el PDF imprimible
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import mm
from reportlab.platypus import (
    HRFlowable,
    Image as RLImage,
    Paragraph,
    SimpleDocTemplate,
    Spacer,
    Table,
    TableStyle,
)

import resend

app = Flask(__name__)

# ─── CONFIGURACIÓN GENERAL ────────────────────────────────────
APP_NAME      = "Parakeet Fondos"
PRIMARY_HEX   = "#6CA799"
PRIMARY_COLOR = colors.HexColor("#6CA799")
DARK_COLOR    = colors.HexColor("#3A6B61")
LIGHT_COLOR   = colors.HexColor("#EBF5F2")
INK_COLOR     = colors.HexColor("#1A2B28")
LOGO_URL      = "https://i.ibb.co/vCP9JrTW/PARAKEET-FONDOS-LOGO-alta-fondo-transp.png"

BACKOFFICE_EMAIL = os.getenv("BACKOFFICE_EMAIL", "mrigal@parakeetfondos.com")

# ─── RESEND CONFIG ────────────────────────────────────────────
RESEND_API_KEY   = os.getenv("RESEND_API_KEY", "")
MAIL_FROM        = os.getenv("MAIL_FROM", "onboarding@parakeetfondos.com")

# Tamaño máximo de adjunto (10 MB por archivo)
MAX_FILE_BYTES = 10 * 1024 * 1024

# ─── HELPERS GENERALES ────────────────────────────────────────
def clean_filename(value: str) -> str:
    value = value.strip().lower()
    value = re.sub(r"[^a-z0-9]+", "_", value)
    return value.strip("_") or "cliente"


def decode_signature_data_url(data_url: str) -> bytes:
    if not data_url or "," not in data_url:
        return b""
    _, encoded = data_url.split(",", 1)
    return base64.b64decode(encoded)


def normalize_form_data(raw: dict) -> dict:
    ordered_keys = [
        "tipo_cliente", "nombre_o_razon", "apellido",
        "tipo_documento", "numero_documento", "cuit",
        "fecha_nacimiento", "lugar_nacimiento", "nacionalidad", "otras_nacionalidades",
        "sexo", "estado_civil",
        "nombre_2", "apellido_2", "tipo_doc_2", "numero_doc_2", "cuit_2",
        "residente_eeuu", "green_card", "inversor_calificado",
        "profesion", "actividad_principal", "cargo_laboral", "empresa", "rubro", "antiguedad",
        "direccion_laboral", "ciudad_laboral", "provincia_laboral", "cp_laboral", "tel_laboral",
        "razon_social", "tipo_societario", "fecha_constitucion", "fecha_cierre_ejercicio",
        "actividad_principal_pj", "representante_legal", "cargo_representante", "facultad_firma",
        "tipo_doc_rep", "numero_doc_rep", "cuit_rep",
        "accionista_1_nombre", "accionista_1_cuit", "accionista_1_pct",
        "accionista_2_nombre", "accionista_2_cuit", "accionista_2_pct",
        "bf_1_nombre", "bf_1_cuit", "bf_1_nac", "bf_1_pct",
        "bf_2_nombre", "bf_2_cuit", "bf_2_nac", "bf_2_pct",
        "condicion_iva", "ingresos_aprox", "origen_fondos",
        "pep", "sujeto_obligado", "beneficiario_final",
        "perfil_inversor", "puntaje_perfil",
        "quiz_0", "quiz_1", "quiz_2", "quiz_3", "quiz_4",
        "quiz_5", "quiz_6", "quiz_7", "quiz_8", "quiz_9",
        "pais_residencia", "direccion", "ciudad", "provincia",
        "codigo_postal", "telefono", "email", "observaciones",
    ]
    normalized = {k: (raw.get(k) or "").strip() for k in ordered_keys}

    if normalized["tipo_cliente"] == "persona_juridica":
        normalized["nombre_o_razon"] = normalized["razon_social"] or normalized["nombre_o_razon"]
    return normalized


# ─── EXCEL ────────────────────────────────────────────────────
def build_excel_bytes(form_data: dict, signature_png: bytes) -> bytes:
    wb = Workbook()
    header_fill  = PatternFill("solid", fgColor="6CA799")
    sub_fill     = PatternFill("solid", fgColor="D5EBE5")
    white_font   = Font(color="FFFFFF", bold=True, name="Calibri")
    bold_font    = Font(bold=True, name="Calibri")
    normal_font  = Font(name="Calibri")
    thin         = Side(style="thin", color="C5D5D0")
    border       = Border(left=thin, right=thin, top=thin, bottom=thin)

    # Hoja Resumen
    ws = wb.active
    ws.title = "Resumen"
    ws["A1"] = f"{APP_NAME} — Onboarding KYC"
    ws["A1"].font = Font(bold=True, size=13, color="FFFFFF", name="Calibri")
    ws["A1"].fill = header_fill
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws.merge_cells("A1:C1")
    ws.row_dimensions[1].height = 26

    ws["A2"] = f"Generado: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}"
    ws["A2"].font = Font(italic=True, size=10, color="6B807C", name="Calibri")
    ws.merge_cells("A2:C2")
    ws.row_dimensions[2].height = 18

    LABELS = {
        "tipo_cliente":        "Tipo de cliente",
        "nombre_o_razon":      "Nombre / Razón social",
        "apellido":            "Apellido",
        "cuit":                "CUIT / CUIL",
        "email":               "Email",
        "telefono":            "Teléfono",
        "pais_residencia":     "País de residencia",
        "direccion":           "Dirección",
        "ciudad":              "Ciudad",
        "provincia":           "Provincia",
        "condicion_iva":       "Condición IVA",
        "ingresos_aprox":      "Ingresos aprox.",
        "origen_fondos":       "Origen de fondos",
        "pep":                 "PEP",
        "sujeto_obligado":     "Sujeto obligado",
    }

    row = 4
    for key, label in LABELS.items():
        c_label = ws.cell(row=row, column=1, value=label)
        c_label.font = bold_font
        c_label.fill = sub_fill
        c_label.border = border
        c_val = ws.cell(row=row, column=2, value=form_data.get(key, ""))
        c_val.font = normal_font
        c_val.border = border
        ws.merge_cells(f"B{row}:C{row}")
        row += 1

    ws.column_dimensions["A"].width = 26
    ws.column_dimensions["B"].width = 45
    ws.column_dimensions["C"].width = 20

    # Hoja Detalle
    wd = wb.create_sheet("Detalle completo")
    wd["A1"] = "Campo"
    wd["B1"] = "Valor"
    for cell in [wd["A1"], wd["B1"]]:
        cell.fill = header_fill
        cell.font = white_font
        cell.border = border
        cell.alignment = Alignment(horizontal="center")

    KEY_LABELS = {
        "tipo_cliente": "Tipo de cliente",
        "nombre_o_razon": "Nombre / Razón social",
        "apellido": "Apellido",
        "tipo_documento": "Tipo de documento",
        "numero_documento": "Número de documento",
        "cuit": "CUIT / CUIL",
        "fecha_nacimiento": "Fecha de nacimiento",
        "nacionalidad": "Nacionalidad",
        "sexo": "Sexo",
        "estado_civil": "Estado civil",
        "profesion": "Profesión",
        "actividad_principal": "Actividad principal",
        "razon_social": "Razón social",
        "tipo_societario": "Tipo societario",
        "fecha_constitucion": "Fecha de constitución",
        "representante_legal": "Representante legal",
        "cargo_representante": "Cargo del representante",
        "condicion_iva": "Condición impositiva",
        "ingresos_aprox": "Ingresos aproximados",
        "origen_fondos": "Origen de fondos",
        "pep": "Es PEP",
        "sujeto_obligado": "Sujeto obligado UIF",
        "beneficiario_final": "Beneficiario final",
        "pais_residencia": "País de residencia",
        "direccion": "Dirección",
        "ciudad": "Ciudad",
        "provincia": "Provincia",
        "codigo_postal": "Código postal",
        "telefono": "Teléfono",
        "email": "Email",
        "observaciones": "Observaciones",
    }

    alt_fill = PatternFill("solid", fgColor="F4FAF8")
    for idx, (key, label) in enumerate(KEY_LABELS.items(), start=2):
        row_fill = alt_fill if idx % 2 == 0 else None
        c_k = wd.cell(row=idx, column=1, value=label)
        c_k.font = bold_font
        c_k.border = border
        if row_fill:
            c_k.fill = row_fill

        c_v = wd.cell(row=idx, column=2, value=form_data.get(key, ""))
        c_v.font = normal_font
        c_v.border = border
        if row_fill:
            c_v.fill = row_fill

    wd.column_dimensions["A"].width = 32
    wd.column_dimensions["B"].width = 65

    # Hoja Firma
    wsf = wb.create_sheet("Firma")
    wsf["A1"] = "Firma digital del solicitante"
    wsf["A1"].font = white_font
    wsf["A1"].fill = header_fill
    wsf["A1"].border = border
    wsf.column_dimensions["A"].width = 40
    wsf.row_dimensions[1].height = 24

    if signature_png:
        with tempfile.NamedTemporaryFile(delete=False, suffix=".png") as tmp:
            tmp.write(signature_png)
            tmp_path = tmp.name
        try:
            pil_img = PILImage.open(tmp_path)
            w, h = pil_img.size
            target_w = min(w, 480)
            scale = target_w / float(w) if w else 1
            target_h = int(h * scale) if h else 120
            xl_img = XLImage(tmp_path)
            xl_img.width = target_w
            xl_img.height = target_h
            wsf.add_image(xl_img, "A3")
            wsf["A2"] = "Firma capturada digitalmente"
        finally:
            try:
                os.remove(tmp_path)
            except OSError:
                pass
    else:
        wsf["A2"] = "No se registró firma"

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    return output.read()


# ─── PDF IMPRIMIBLE ───────────────────────────────────────────
def build_pdf_bytes(form_data: dict, signature_png: bytes) -> bytes:
    """PDF con logo, datos completos, y todas las declaraciones legales."""
    import urllib.request
    buffer = io.BytesIO()
    PAGE_W, PAGE_H = A4
    MARGIN = 18 * mm

    doc = SimpleDocTemplate(buffer, pagesize=A4,
        leftMargin=MARGIN, rightMargin=MARGIN,
        topMargin=15*mm, bottomMargin=15*mm,
        title=f"KYC — {form_data.get('nombre_o_razon', 'Cliente')}",
        author=APP_NAME)

    TEAL   = colors.HexColor("#2BBFB3")
    DARK   = colors.HexColor("#1E9E93")
    INK    = colors.HexColor("#111111")
    GRAY   = colors.HexColor("#555555")
    LGRAY  = colors.HexColor("#F5F5F5")
    WHITE  = colors.white

    s_h1 = ParagraphStyle("H1", fontName="Helvetica-Bold", fontSize=16,
        textColor=INK, spaceAfter=2*mm, leading=20)
    s_eyebrow = ParagraphStyle("Eyebrow", fontName="Helvetica", fontSize=8,
        textColor=DARK, spaceAfter=1*mm, letterSpacing=1.2)
    s_section = ParagraphStyle("Sec", fontName="Helvetica-Bold", fontSize=8.5,
        textColor=WHITE, spaceBefore=4*mm, spaceAfter=2*mm, leading=13)
    s_label = ParagraphStyle("Lbl", fontName="Helvetica-Bold", fontSize=7.5,
        textColor=GRAY, leading=10, spaceAfter=0.5*mm)
    s_value = ParagraphStyle("Val", fontName="Helvetica", fontSize=9.5,
        textColor=INK, leading=12)
    s_empty = ParagraphStyle("Emp", fontName="Helvetica", fontSize=9.5,
        textColor=colors.HexColor("#BBBBBB"), leading=12)
    s_body  = ParagraphStyle("Body", fontName="Helvetica", fontSize=8,
        textColor=GRAY, leading=11, spaceAfter=2*mm)
    s_footer= ParagraphStyle("Foot", fontName="Helvetica", fontSize=6.5,
        textColor=colors.HexColor("#AAAAAA"), leading=9)

    def sec_header(title):
        tbl = Table([[Paragraph(title.upper(), s_section)]],
            colWidths=[PAGE_W - 2*MARGIN])
        tbl.setStyle(TableStyle([
            ("BACKGROUND",(0,0),(-1,-1),DARK),
            ("LEFTPADDING",(0,0),(-1,-1),6),
            ("TOPPADDING",(0,0),(-1,-1),4),
            ("BOTTOMPADDING",(0,0),(-1,-1),4),
        ]))
        return tbl

    def fields_table(fields, cols=2):
        col_w = (PAGE_W - 2*MARGIN) / cols
        while len(fields) % cols != 0:
            fields.append(("",""))
        rows = []
        for i in range(0, len(fields), cols):
            row = []
            for j in range(cols):
                lbl, val = fields[i+j]
                v = val.strip() if val else ""
                vp = Paragraph(v, s_value) if v else Paragraph("—", s_empty)
                row.append([Paragraph(lbl, s_label), vp] if lbl else [Paragraph("", s_label), vp])
            rows.append(row)
        tbl = Table(rows, colWidths=[col_w]*cols)
        tbl.setStyle(TableStyle([
            ("VALIGN",(0,0),(-1,-1),"TOP"),
            ("LEFTPADDING",(0,0),(-1,-1),5),
            ("RIGHTPADDING",(0,0),(-1,-1),5),
            ("TOPPADDING",(0,0),(-1,-1),5),
            ("BOTTOMPADDING",(0,0),(-1,-1),5),
            ("ROWBACKGROUNDS",(0,0),(-1,-1),[WHITE, colors.HexColor("#F8FFFE")]),
            ("LINEBELOW",(0,0),(-1,-2),0.3,colors.HexColor("#D5EBE5")),
            ("LINEAFTER",(0,0),(-2,-1),0.3,colors.HexColor("#D5EBE5")),
        ]))
        return tbl

    story = []
    is_pj = form_data.get("tipo_cliente") == "persona_juridica"
    nombre = form_data.get("nombre_o_razon","")
    if not is_pj and form_data.get("apellido"):
        nombre = f"{nombre} {form_data.get('apellido','')}".strip()

    # ── Logo ──
    logo_img = None
    try:
        with urllib.request.urlopen(LOGO_URL, timeout=5) as resp:
            logo_data = resp.read()
        with tempfile.NamedTemporaryFile(delete=False, suffix=".png") as tmp:
            tmp.write(logo_data)
            logo_tmp = tmp.name
        logo_img = RLImage(logo_tmp, width=55*mm, height=18*mm)
        logo_img.hAlign = "LEFT"
    except Exception:
        logo_img = None

    # Header row: logo + title
    header_title = Paragraph(
        f'<font size="7" color="#1E9E93">FORMULARIO DE APERTURA DE CUENTA</font><br/>'
        f'<font size="14"><b>{nombre or "Nuevo cliente"}</b></font><br/>'
        f'<font size="7" color="#888888">{"Persona jurídica" if is_pj else "Persona física"} · '
        f'{form_data.get("cuit","")} · Generado: {__import__("datetime").datetime.now().strftime("%d/%m/%Y %H:%M")}</font>',
        ParagraphStyle("HT", fontName="Helvetica", fontSize=8, leading=14)
    )
    if logo_img:
        hdr = Table([[logo_img, header_title]], colWidths=[60*mm, PAGE_W - 2*MARGIN - 60*mm])
        hdr.setStyle(TableStyle([("VALIGN",(0,0),(-1,-1),"MIDDLE"),("LEFTPADDING",(0,0),(-1,-1),0)]))
        story.append(hdr)
    else:
        story.append(header_title)

    story.append(HRFlowable(width="100%", thickness=2, color=TEAL, spaceAfter=3*mm, spaceBefore=3*mm))

    # ── Sec 1: Identificación ──
    story.append(sec_header("1. Datos de identificación"))
    story.append(Spacer(1, 1*mm))
    if is_pj:
        id_fields = [
            ("Razón social", form_data.get("razon_social","")),
            ("Tipo societario", form_data.get("tipo_societario","")),
            ("CUIT", form_data.get("cuit","")),
            ("Fecha constitución", form_data.get("fecha_constitucion","")),
            ("Cierre ejercicio", form_data.get("fecha_cierre_ejercicio","")),
            ("Actividad principal", form_data.get("actividad_principal_pj","")),
            ("Representante legal", form_data.get("representante_legal","")),
            ("Cargo", form_data.get("cargo_representante","")),
            ("Facultad de firma", form_data.get("facultad_firma","")),
            ("Tipo doc. rep.", form_data.get("tipo_doc_rep","")),
            ("N° doc. rep.", form_data.get("numero_doc_rep","")),
            ("CUIT rep.", form_data.get("cuit_rep","")),
        ]
    else:
        id_fields = [
            ("Nombre", form_data.get("nombre_o_razon","")),
            ("Apellido", form_data.get("apellido","")),
            ("Tipo doc.", form_data.get("tipo_documento","")),
            ("N° documento", form_data.get("numero_documento","")),
            ("CUIT / CUIL", form_data.get("cuit","")),
            ("Fecha nacimiento", form_data.get("fecha_nacimiento","")),
            ("Lugar nacimiento", form_data.get("lugar_nacimiento","")),
            ("Nacionalidad", form_data.get("nacionalidad","")),
            ("Otras nac.", form_data.get("otras_nacionalidades","")),
            ("Sexo", form_data.get("sexo","")),
            ("Estado civil", form_data.get("estado_civil","")),
            ("Inversor calificado", form_data.get("inversor_calificado","No")),
            ("Residente EEUU", form_data.get("residente_eeuu","No")),
            ("Posee Green Card", form_data.get("green_card","No")),
        ]
    story.append(fields_table(id_fields, 2))

    # Segundo titular (PF)
    if not is_pj and form_data.get("nombre_2"):
        story.append(Spacer(1,2*mm))
        story.append(sec_header("1b. Segundo titular"))
        story.append(Spacer(1,1*mm))
        t2 = [
            ("Nombre", form_data.get("nombre_2","")),
            ("Apellido", form_data.get("apellido_2","")),
            ("Tipo doc.", form_data.get("tipo_doc_2","")),
            ("N° documento", form_data.get("numero_doc_2","")),
            ("CUIT / CUIL", form_data.get("cuit_2","")),
        ]
        story.append(fields_table(t2, 2))

    # Composición accionaria (PJ)
    if is_pj:
        story.append(Spacer(1,2*mm))
        story.append(sec_header("1b. Composición accionaria"))
        story.append(Spacer(1,1*mm))
        acc_fields = []
        for n in [1,2]:
            nb = form_data.get(f"accionista_{n}_nombre","")
            if nb:
                acc_fields += [(f"Accionista {n}", nb),(f"CUIT/Tax ID", form_data.get(f"accionista_{n}_cuit","")),(f"% participación", form_data.get(f"accionista_{n}_pct",""))]
        if acc_fields:
            story.append(fields_table(acc_fields, 3))
        story.append(Spacer(1,2*mm))
        story.append(sec_header("1c. Beneficiarios finales"))
        story.append(Spacer(1,1*mm))
        bf_fields = []
        for n in [1,2]:
            nb = form_data.get(f"bf_{n}_nombre","")
            if nb:
                bf_fields += [(f"BF {n} — Nombre", nb),(f"CUIT/Tax ID", form_data.get(f"bf_{n}_cuit","")),(f"Nac.", form_data.get(f"bf_{n}_nac","")),("% part.", form_data.get(f"bf_{n}_pct",""))]
        if bf_fields:
            story.append(fields_table(bf_fields, 2))

    # ── Sec 2: Laboral ──
    story.append(Spacer(1,2*mm))
    story.append(sec_header("2. Datos laborales"))
    story.append(Spacer(1,1*mm))
    lab_fields = [
        ("Profesión", form_data.get("profesion","")),
        ("Actividad principal", form_data.get("actividad_principal","")),
        ("Cargo", form_data.get("cargo_laboral","")),
        ("Empresa", form_data.get("empresa","")),
        ("Rubro", form_data.get("rubro","")),
        ("Antigüedad", form_data.get("antiguedad","")),
        ("Dirección laboral", form_data.get("direccion_laboral","")),
        ("Ciudad laboral", form_data.get("ciudad_laboral","")),
    ]
    story.append(fields_table(lab_fields, 2))

    # ── Sec 3: Domicilio ──
    story.append(Spacer(1,2*mm))
    story.append(sec_header("3. Domicilio y contacto"))
    story.append(Spacer(1,1*mm))
    dom_fields = [
        ("Dirección", form_data.get("direccion","")),
        ("Ciudad", form_data.get("ciudad","")),
        ("Provincia", form_data.get("provincia","")),
        ("Código postal", form_data.get("codigo_postal","")),
        ("País de residencia", form_data.get("pais_residencia","")),
        ("",  ""),
        ("Teléfono", form_data.get("telefono","")),
        ("Email", form_data.get("email","")),
    ]
    story.append(fields_table(dom_fields, 2))

    # ── Sec 4: Financiero ──
    story.append(Spacer(1,2*mm))
    story.append(sec_header("4. Perfil financiero y declaraciones UIF"))
    story.append(Spacer(1,1*mm))
    fin_fields = [
        ("Condición impositiva", form_data.get("condicion_iva","")),
        ("Ingresos aproximados", form_data.get("ingresos_aprox","")),
        ("Origen de fondos", form_data.get("origen_fondos","")),
        ("Es PEP", form_data.get("pep","")),
        ("Sujeto obligado UIF", form_data.get("sujeto_obligado","")),
        ("Beneficiario final", form_data.get("beneficiario_final","")),
    ]
    story.append(fields_table(fin_fields, 2))

    if form_data.get("observaciones"):
        story.append(Spacer(1,2*mm))
        obs_tbl = Table([[field_cells("Observaciones", form_data.get("observaciones",""))]],
            colWidths=[PAGE_W - 2*MARGIN])
        obs_tbl.setStyle(TableStyle([
            ("LEFTPADDING",(0,0),(-1,-1),6),("TOPPADDING",(0,0),(-1,-1),6),
            ("BOTTOMPADDING",(0,0),(-1,-1),6),("BACKGROUND",(0,0),(-1,-1),WHITE),
            ("BOX",(0,0),(-1,-1),0.4,colors.HexColor("#D5EBE5")),
        ]))
        story.append(obs_tbl)

    # ── Sec 4b: Test de perfil inversor ──
    story.append(Spacer(1,2*mm))
    story.append(sec_header("4b. Test de perfil de inversor"))
    story.append(Spacer(1,2*mm))

    PREGUNTAS_PDF = [
        ("1. Edad / antigüedad", [("Más de 55 años",0),("De 36 a 55 años",1),("De 25 a 35 años",2),("Menor de 25 años",3)], "quiz_0"),
        ("2. Conocimiento del Mercado de Capitales", [("Nada",0),("Un poco",2),("Bastante",4),("Mucho",6)], "quiz_1"),
        ("3. ¿Realizó inversiones en el Mercado de Capitales?", [("No",0),("Sí",5)], "quiz_2"),
        ("4. ¿Cuenta con reservas para imprevistos?", [("No, o es muy pequeña",0),("Sí, ~5 meses de ingresos",3),("Sí, cantidad significativa",6)], "quiz_3"),
        ("5. Canasta de inversiones que más lo identifica", [("100% activos líquidos / Renta fija corto plazo",0),("60% Renta fija + 40% Renta variable mediano plazo",2),("40% Renta fija + 60% Renta variable largo plazo",4)], "quiz_4"),
        ("6. Plazo máximo para mantener inversiones", [("Menos de 1 año",0),("Entre 1 y 3 años",2),("Más de 3 años",3)], "quiz_5"),
        ("7. Actitud hacia las inversiones", [("No arriesgaría mi capital",0),("Acepto mínimo riesgo por mayor rentabilidad",2),("Acepto pérdida del 10% a mediano/largo plazo",4),("Acepto alto riesgo por importante rentabilidad",8)], "quiz_6"),
        ("8. Ante una baja importante en su portafolio", [("Rescataría el total",0),("Rescataría una parte",2),("Mantendría todo esperando recuperación",5),("Agregaría capital para comprar barato",8)], "quiz_7"),
        ("9. Preferencia al invertir", [("Preservar capital con rentabilidad mínima",0),("Ganancia levemente superior al plazo fijo",3),("Ganancia significativa asumiendo riesgo de pérdida",8)], "quiz_8"),
        ("10. Caída máxima aceptable en el valor de activos", [("Hasta 15%",2),("Entre 15% y 30%",4),("Más de 30%",8)], "quiz_9"),
    ]

    s_q    = ParagraphStyle("Qp",      fontName="Helvetica-Bold", fontSize=7.5, textColor=INK,  leading=10)
    s_osel = ParagraphStyle("OptSel",  fontName="Helvetica-Bold", fontSize=7.5, textColor=DARK, leading=9)
    s_onor = ParagraphStyle("OptNor",  fontName="Helvetica",      fontSize=7.5, textColor=GRAY, leading=9)

    col_w  = PAGE_W - 2*MARGIN
    # Two answer columns per question row
    for idx, (pregunta, opciones, key) in enumerate(PREGUNTAS_PDF):
        selected_val = form_data.get(key, "")
        # Build option paragraphs — split into two columns
        opt_paras = []
        for opt_text, opt_val in opciones:
            is_sel = str(opt_val) == str(selected_val)
            marker = u"\u25A0 " if is_sel else u"  \u25A1 "
            style  = s_osel if is_sel else s_onor
            opt_paras.append(Paragraph(f"{marker}{opt_text}  ({opt_val} pts)", style))

        # Pad to even count for 2-col layout
        if len(opt_paras) % 2 != 0:
            opt_paras.append(Paragraph("", s_onor))

        half = len(opt_paras) // 2
        left_opts  = opt_paras[:half]
        right_opts = opt_paras[half:]

        # Build left and right cells
        left_cell  = [Paragraph(pregunta, s_q)] + left_opts
        right_cell = right_opts

        bg = colors.HexColor("#F8FFFE") if idx % 2 == 0 else WHITE
        q_tbl = Table([[left_cell, right_cell]],
            colWidths=[col_w * 0.52, col_w * 0.48])
        q_tbl.setStyle(TableStyle([
            ("VALIGN",       (0,0),(-1,-1),"TOP"),
            ("LEFTPADDING",  (0,0),(-1,-1), 7),
            ("RIGHTPADDING", (0,0),(-1,-1), 7),
            ("TOPPADDING",   (0,0),(-1,-1), 5),
            ("BOTTOMPADDING",(0,0),(-1,-1), 5),
            ("BACKGROUND",   (0,0),(-1,-1), bg),
            ("LINEBELOW",    (0,0),(-1,-1), 0.3, colors.HexColor("#D5EBE5")),
        ]))
        story.append(q_tbl)

    # Result summary
    perfil_stored  = form_data.get("perfil_inversor","")
    puntaje_stored = form_data.get("puntaje_perfil","")
    # Recalculate score from stored quiz answers as fallback
    total_score = 0
    OPTS_VALS = [[0,1,2,3],[0,2,4,6],[0,5],[0,3,6],[0,2,4],[0,2,3],[0,2,4,8],[0,2,5,8],[0,3,8],[2,4,8]]
    for i in range(10):
        raw_v = form_data.get(f"quiz_{i}", "")
        if raw_v != "":
            try: total_score += int(raw_v)
            except: pass
    perfil_display = perfil_stored or ("Conservador" if total_score <= 20 else "Moderado" if total_score <= 40 else "Agresivo")
    puntaje_display = puntaje_stored or str(total_score)

    perfil_colors = {"Conservador": colors.HexColor("#1565C0"), "Moderado": DARK, "Agresivo": colors.HexColor("#C05621")}
    pc = perfil_colors.get(perfil_display, DARK)

    s_result = ParagraphStyle("Res", fontName="Helvetica-Bold", fontSize=11,
        textColor=pc, leading=15)
    s_result_sub = ParagraphStyle("ResSub", fontName="Helvetica", fontSize=8.5,
        textColor=GRAY, leading=12)

    descs = {
        "Conservador": "Priorizás la preservación del capital. Portafolio recomendado: Renta Fija Corto/Largo Plazo y FCI de Letras.",
        "Moderado": "Buscás equilibrio entre seguridad y crecimiento. Portafolio recomendado: Renta Fija + Renta Variable + FCI.",
        "Agresivo": "Aceptás mayor riesgo por rentabilidad potencial. Portafolio recomendado: Renta Variable, Derivados y operaciones en el exterior.",
    }

    result_tbl = Table([
        [Paragraph(f"Resultado: {perfil_display}  ({puntaje_display} puntos)", s_result)],
        [Paragraph(descs.get(perfil_display,""), s_result_sub)],
    ], colWidths=[PAGE_W - 2*MARGIN])
    result_tbl.setStyle(TableStyle([
        ("BACKGROUND",(0,0),(-1,-1),colors.HexColor("#EBF5F2")),
        ("LEFTPADDING",(0,0),(-1,-1),12),
        ("RIGHTPADDING",(0,0),(-1,-1),12),
        ("TOPPADDING",(0,0),(-1,-1),10),
        ("BOTTOMPADDING",(0,0),(-1,-1),10),
        ("BOX",(0,0),(-1,-1),1.5,TEAL),
    ]))
    story.append(result_tbl)
    story.append(Spacer(1,3*mm))
    story.append(sec_header("5. Firma del solicitante"))
    story.append(Spacer(1,2*mm))
    sig_w = PAGE_W - 2*MARGIN
    if signature_png:
        with tempfile.NamedTemporaryFile(delete=False, suffix=".png") as tmp:
            tmp.write(signature_png)
            sig_tmp = tmp.name
        try:
            pil = PILImage.open(sig_tmp)
            w, h = pil.size
            max_w = sig_w * 0.65
            scale = max_w / float(w) if w else 1
            rl = RLImage(sig_tmp, width=max_w, height=min(float(h)*scale, 30*mm))
            sig_tbl = Table([[rl]], colWidths=[sig_w])
            sig_tbl.setStyle(TableStyle([
                ("ALIGN",(0,0),(-1,-1),"LEFT"),("LEFTPADDING",(0,0),(-1,-1),6),
                ("TOPPADDING",(0,0),(-1,-1),4),("BOTTOMPADDING",(0,0),(-1,-1),4),
                ("BACKGROUND",(0,0),(-1,-1),WHITE),("BOX",(0,0),(-1,-1),0.4,colors.HexColor("#D5EBE5")),
            ]))
            story.append(sig_tbl)
        finally:
            try: __import__("os").remove(sig_tmp)
            except: pass
    else:
        story.append(Paragraph("Sin firma registrada", s_empty))

    # ────────────────────────────────────────────────
    # ── DECLARACIONES LEGALES ──
    # ────────────────────────────────────────────────
    story.append(Spacer(1,4*mm))
    story.append(HRFlowable(width="100%", thickness=1.5, color=TEAL, spaceAfter=3*mm))

    # Declaración Jurada Origen de Fondos
    story.append(sec_header("Declaración Jurada — Origen y Licitud de Fondos"))
    story.append(Spacer(1,2*mm))
    nombre_display = nombre or form_data.get("razon_social","")
    dj_texto = f"""En cumplimiento de la normativa de Prevención del Lavado de Activos y Financiación del Terrorismo (Ley 25.246 y modificatorias, y Resoluciones de la UIF), declaro / declaramos bajo juramento que:
<br/><br/>
1. Los fondos y/o activos aportados para operar la cuenta en PARAKEET Capital S.A. / PARAKEET Fondos son propios y no de terceras personas, provienen de actividades lícitas y se originan en: <b>{form_data.get("origen_fondos","(no especificado)")}</b>
<br/><br/>
2. La totalidad de los datos contenidos en el presente Formulario de Apertura de Cuenta son exactos y verdaderos, y declaro conocer la Ley 25.246 y modificatorias de Prevención del Lavado de Activos, y el Régimen Penal Cambiario vigente.
<br/><br/>
De ser necesario, me comprometo a aportar documentación que respalde la presente declaración y su actualización."""
    story.append(Paragraph(dj_texto, s_body))

    # FATCA
    story.append(Spacer(1,3*mm))
    story.append(sec_header("Declaración Jurada FATCA — US Person"))
    story.append(Spacer(1,2*mm))
    fatca_texto = f"""El/la suscripto/a, actuando en su propio nombre o a través de sus representantes o apoderados, declara bajo juramento que los datos consignados son correctos y verídicos, y autoriza expresamente a PARAKEET Capital S.A. / PARAKEET Fondos a suministrar la información necesaria para el cumplimiento del Foreign Account Tax Compliance Act (FATCA) a las autoridades correspondientes, incluyendo el Internal Revenue Service (IRS) de los Estados Unidos de América, así como a auditores internos, externos, AFIP, CNV u otro órgano que éstos asignen.
<br/><br/>
Residente de EEUU: <b>{form_data.get("residente_eeuu","No")}</b> | Posee Green Card: <b>{form_data.get("green_card","No")}</b>"""
    story.append(Paragraph(fatca_texto, s_body))

    # PEP
    story.append(Spacer(1,3*mm))
    story.append(sec_header("Declaración Jurada — Persona Expuesta Políticamente (PEP)"))
    story.append(Spacer(1,2*mm))
    pep_val = form_data.get("pep","No")
    pep_texto = f"""El/la suscripto/a declara bajo juramento que los datos consignados son correctos, completos y fiel expresión de la verdad, y que <b>{"SÍ" if pep_val == "Sí" else "NO"}</b> se encuentra incluido/a dentro de la Nómina de Funciones de Personas Expuestas Políticamente aprobada por la Unidad de Información Financiera (Resolución UIF 192/2024), y asume el compromiso de informar cualquier modificación dentro de los 30 días de ocurrida."""
    story.append(Paragraph(pep_texto, s_body))

    # Condiciones generales (resumen)
    story.append(Spacer(1,3*mm))
    story.append(sec_header("Condiciones Generales — Parakeet Fondos"))
    story.append(Spacer(1,2*mm))
    cond_texto = """El/la suscripto/a declara haber leído, analizado, comprendido y aceptado los términos y condiciones del servicio de PARAKEET SOCIEDAD GERENTE DE FONDOS COMUNES DE INVERSIÓN como Agente de Administración de Productos de Inversión Colectiva N° 66, incluyendo: (a) los riesgos explícitos e implícitos de la operatoria con fondos comunes de inversión; (b) que PARAKEET FONDOS no garantiza rendimientos de ninguna naturaleza; (c) que las cuotapartes no constituyen depósitos; (d) que los fondos provienen de operaciones lícitas vinculadas a la actividad declarada, sin vinculación alguna con el financiamiento del terrorismo; (e) el conocimiento del código de conducta publicado en www.grupoparakeet.com; (f) la jurisdicción de los tribunales ordinarios de la Ciudad Autónoma de Buenos Aires para cualquier disputa.<br/><br/>
Avda. del Libertador 602 – Piso 15 – (1001) CABA | Agente de liquidación y compensación N° 230 | Agente de colocación y distribución de FCI N° 176 | CUIT: 30-70824418-6"""
    story.append(Paragraph(cond_texto, s_body))

    # ── Footer ──
    story.append(Spacer(1,4*mm))
    story.append(HRFlowable(width="100%", thickness=0.5, color=colors.HexColor("#D5EBE5"), spaceAfter=2*mm))
    story.append(Paragraph(
        f"Documento generado automáticamente por {APP_NAME} · "
        f"{__import__('datetime').datetime.now().strftime('%d/%m/%Y %H:%M:%S')} · "
        "Este formulario tiene carácter declarativo. www.grupoparakeet.com",
        s_footer))

    doc.build(story)
    buffer.seek(0)
    return buffer.read()


def field_cells(label, value):
    s_label = ParagraphStyle("Lbl2", fontName="Helvetica-Bold", fontSize=7.5,
        textColor=colors.HexColor("#555555"), leading=10)
    s_value = ParagraphStyle("Val2", fontName="Helvetica", fontSize=9.5,
        textColor=colors.HexColor("#111111"), leading=12)
    s_empty = ParagraphStyle("Emp2", fontName="Helvetica", fontSize=9.5,
        textColor=colors.HexColor("#BBBBBB"), leading=12)
    v = value.strip() if value else ""
    return [Paragraph(label, s_label), Paragraph(v, s_value) if v else Paragraph("—", s_empty)]


# ─── RESEND MAIL ──────────────────────────────────────────────
def send_resend(
    to: str,
    subject: str,
    body: str,
    attachments: list[tuple[str, bytes]] | None = None,
) -> None:
    """
    Envía un mail con adjuntos usando Resend.
    attachments: [(filename, bytes_data), ...]
    """
    resend.api_key = RESEND_API_KEY

    params: resend.Emails.SendParams = {
        "from":    f"Parakeet Fondos <{MAIL_FROM}>",
        "to":      [to],
        "subject": subject,
        "text":    body,
    }

    if attachments:
        params["attachments"] = [
            {"filename": name, "content": list(data)}
            for name, data in attachments
        ]

    resend.Emails.send(params)


# ─── RUTAS ────────────────────────────────────────────────────
@app.get("/")
def index():
    return render_template(
        "index.html",
        app_name=APP_NAME,
        primary_color=PRIMARY_HEX,
        logo_url=LOGO_URL,
    )


@app.post("/submit")
def submit():
    try:
        raw       = request.form.to_dict()
        form_data = normalize_form_data(raw)

        signature_png = decode_signature_data_url(raw.get("firma", ""))

        # ── Documentos adjuntos (frente + dorso DNI, o balance PJ) ──
        is_pj     = form_data.get("tipo_cliente") == "persona_juridica"
        safe_base = clean_filename(form_data.get("nombre_o_razon") or form_data.get("apellido", "doc"))
        MIME_MAP  = {".pdf":"application/pdf",".jpg":"image/jpeg",".jpeg":"image/jpeg",
                     ".png":"image/png",".heic":"image/heic",".webp":"image/webp"}

        def read_upload(field, prefix):
            f = request.files.get(field)
            if not f or not f.filename: return None, None
            data = f.read(MAX_FILE_BYTES + 1)
            if len(data) > MAX_FILE_BYTES: return None, None
            ext = os.path.splitext(f.filename)[1].lower()
            return data, f"{prefix}_{safe_base}{ext}"

        doc_bytes,  doc_filename  = read_upload("documento_frente", "balance" if is_pj else "dni_frente")
        doc2_bytes, doc2_filename = (None, None) if is_pj else read_upload("documento_dorso", "dni_dorso")

        # ── Generar archivos ──
        safe_name  = clean_filename(
            form_data.get("nombre_o_razon") or
            f"{form_data.get('apellido', '')}_{form_data.get('numero_documento', '')}"
        )
        ts         = datetime.now().strftime("%Y%m%d_%H%M%S")
        excel_name = f"kyc_{safe_name}_{ts}.xlsx"
        pdf_name   = f"kyc_{safe_name}_{ts}.pdf"

        excel_bytes = build_excel_bytes(form_data, signature_png)
        pdf_bytes   = build_pdf_bytes(form_data, signature_png)

        # ── Mail al backoffice ──
        nombre  = f"{form_data.get('nombre_o_razon','')} {form_data.get('apellido','')}".strip()
        docs_str = " · ".join(filter(None, [doc_filename, doc2_filename])) or "(sin documentos)"

        bo_body = f"""\
Nuevo onboarding recibido en Parakeet Fondos.

RESUMEN
──────────────────────────────
Tipo          : {'Persona jurídica' if is_pj else 'Persona física'}
Nombre/Razón  : {nombre}
CUIT/CUIL     : {form_data.get('cuit','')}
Email         : {form_data.get('email','')}
Teléfono      : {form_data.get('telefono','')}
PEP           : {form_data.get('pep','')}
Suj. obligado : {form_data.get('sujeto_obligado','')}
──────────────────────────────
Adjuntos: Excel KYC · PDF imprimible · {docs_str}
"""
        bo_attachments = [
            (excel_name, excel_bytes),
            (pdf_name,   pdf_bytes),
        ]
        if doc_bytes  and doc_filename:  bo_attachments.append((doc_filename,  doc_bytes))
        if doc2_bytes and doc2_filename: bo_attachments.append((doc2_filename, doc2_bytes))

        send_resend(
            to          = BACKOFFICE_EMAIL,
            subject     = f"Nuevo onboarding — {nombre} ({'PJ' if is_pj else 'PF'})",
            body        = bo_body,
            attachments = bo_attachments,
        )

        # ── Mail al cliente ──
        # En modo prueba (dominio no verificado) solo se puede mandar al
        # BACKOFFICE_EMAIL. Cuando el dominio esté verificado, esta sección
        # manda automáticamente al cliente también.
        client_email = form_data.get("email", "").strip()
        domain_verified = os.getenv("DOMAIN_VERIFIED", "false").lower() == "true"
        if client_email and domain_verified:
            send_resend(
                to      = client_email,
                subject = "Tu solicitud en Parakeet Fondos fue recibida",
                body    = f"""\
Hola {form_data.get('nombre_o_razon', '')},

Recibimos tu solicitud de apertura de cuenta en Parakeet Fondos.

En breve nuestro equipo se comunicará con vos para los próximos pasos.
Adjuntamos una copia en PDF de tu formulario para tus registros.

Saludos,
Equipo Parakeet Fondos
""",
                attachments = [(pdf_name, pdf_bytes)],
            )

        print(f"[OK] Onboarding enviado por mail — {nombre}")

        return jsonify({
            "ok": True,
            "message": "¡Solicitud recibida correctamente! Te enviamos un mail de confirmación.",
        })

    except Exception as exc:
        import traceback
        traceback.print_exc()
        return jsonify({
            "ok": False,
            "message": f"Error al procesar el formulario: {exc}",
        }), 500


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=5000, debug=True)
