"""
exportar.py  -  Kumara
Genera la cotización en Word (.docx) y PDF a partir del resultado de
modelos.armar_cotizacion(). Reemplaza las macros del Excel.
"""
import io
import os
from datetime import date, datetime

from modelos import cant, cop, num

AZUL = "193657"
TURQUESA = "087E8B"
VERDE = "DDF5E5"
CLARO = "F4F7FA"

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
PLANTILLA = os.path.join(BASE_DIR, "FO-GC-20_Plantilla_Kumara_FINAL.docx")
LOGO = os.path.join(BASE_DIR, "images", "logo_kumara.png")  # opcional


def plantilla_disponible():
    return os.path.isfile(PLANTILLA)


def _anio_carta(evento):
    fc = str(evento.get("fecha_carta") or "").strip()
    if len(fc) >= 4 and fc[:4].isdigit():
        return fc[:4]
    return str(datetime.now().year)


def _fecha_carta_larga(evento):
    meses = {
        1: "enero", 2: "febrero", 3: "marzo", 4: "abril",
        5: "mayo", 6: "junio", 7: "julio", 8: "agosto",
        9: "septiembre", 10: "octubre", 11: "noviembre", 12: "diciembre",
    }
    fc = str(evento.get("fecha_carta") or "").strip()
    d = None
    if fc:
        try:
            d = date.fromisoformat(fc[:10])
        except ValueError:
            d = None
    if d is None:
        d = date.today()
    return f"San Juan de Pasto, {d.day} de {meses[d.month]} de {d.year}"


def consecutivo_txt(evento):
    consec = (str(evento.get("consecutivo") or "")).strip() or "___"
    return f"OE-GC-{consec}-{_anio_carta(evento)}"


# -----------------------------------------------------------------------------
#  Datos comunes a ambos formatos
# -----------------------------------------------------------------------------
def encabezado(evento, cot):
    horas = (
        f"{num(evento.get('h_inicio')):g}:00 a {num(evento.get('h_fin')):g}:00 "
        f"({cot['duracion']:g} horas)"
    )
    return [
        ("Empresa", evento.get("empresa") or "-"),
        ("Contacto", evento.get("contacto") or "-"),
        ("Ciudad", evento.get("ciudad") or "-"),
        ("Fecha", evento.get("fecha") or "-"),
        ("Lugar", evento.get("lugar") or "-"),
        ("Dirección", evento.get("direccion") or "-"),
        ("Asistentes", cant(evento.get("asistentes"))),
        ("Horario", horas),
        ("Nivel de brigada", evento.get("nivel") or "-"),
    ]


def filas_pista(pista):
    """Solo lo que realmente se cotiza (cantidad > 0 y valor > 0), como la macro original."""
    filas = []
    for l in pista["lineas"]:
        if l["incluir"] and l["a_cotizar"] > 0 and l["valor"] > 0:
            nombre = l["nombre"] + (f"  ({l['obs']})" if l["obs"] else "")
            filas.append([nombre, cant(l["a_cotizar"]), cop(l["valor"]), cop(l["subtotal"])])
    return filas


def filas_alimentacion(cot):
    filas = []
    for f in cot["alimentacion"]["filas"]:
        if f["incluir"] and f["total"] > 0:
            filas.append([
                f["servicio"], f["menu"], cant(f["unidades"]),
                cop(f["valor"]), cop(f["domicilio"]), cop(f["total"]),
            ])
    return filas


def filas_transporte(cot):
    return [
        [f["vehiculo"], cant(f["a_cotizar"]), cop(f["valor"]), cop(f["subtotal"])]
        for f in cot["transporte"]["filas"] if f["a_cotizar"] > 0 and f["valor"] > 0
    ]


def filas_resumen(cot):
    r = cot["resumen"]
    filas = [
        ["Capacitadores / profesionales", cop(r["profesionales"])],
        ["Otros recursos de las pistas", cop(r["otros_recursos"])],
        ["Alimentación", cop(r["alimentacion"])],
        ["Transporte", cop(r["transporte"])],
        ["SUBTOTAL", cop(r["subtotal"])],
    ]
    if r["iva_incluido"]:
        filas.append([f"IVA ({r['iva_pct']:g}%)", cop(r["iva"])])
    filas.append(["TOTAL GENERAL", cop(r["total"])])
    return filas


def nombre_archivo(evento, extension):
    base = (evento.get("empresa") or "evento").strip().replace(" ", "_")
    base = "".join(c for c in base if c.isalnum() or c in "_-") or "evento"
    fecha = (evento.get("fecha") or datetime.now().strftime("%Y-%m-%d")).replace("/", "-")
    return f"Kumara_Cotizacion_{base}_{fecha}.{extension}"


# -----------------------------------------------------------------------------
#  WORD (con plantilla oficial FO-GC-20 y respaldo sencillo)
# -----------------------------------------------------------------------------
def _set_cell_text(cell, text):
    if not cell.paragraphs:
        cell.text = str(text)
        return
    p0 = cell.paragraphs[0]
    if p0.runs:
        p0.runs[0].text = str(text)
        for r in p0.runs[1:]:
            r.text = ""
    else:
        p0.text = str(text)
    for extra_p in cell.paragraphs[1:]:
        for r in extra_p.runs:
            r.text = ""


def _reemplazar_en_parrafo(p, reemplazos):
    full = "".join(r.text for r in p.runs) if p.runs else p.text
    nuevo = full
    for old, new in reemplazos.items():
        if old in nuevo:
            nuevo = nuevo.replace(old, new)
    if nuevo != full:
        if p.runs:
            p.runs[0].text = nuevo
            for r in p.runs[1:]:
                r.text = ""
        else:
            p.text = nuevo


def _generar_word_plantilla(evento, cot):
    from docx import Document
    from docx.oxml import OxmlElement

    doc = Document(PLANTILLA)
    empresa = (evento.get("empresa") or "").strip()
    ciudad = (evento.get("ciudad") or "").strip()
    activas = [p["nombre"] for p in cot["pistas"] if p["activa"]]
    ref_pistas = ", ".join(activas) if activas else "emergencias"

    reemplazos_p = {
        "San Juan de Pasto, 8 de noviembre de 2026": _fecha_carta_larga(evento),
        "OE-GC-      -2026": consecutivo_txt(evento),
        "Referencia. Cotización de pistas de emergencias – .": (
            f"Referencia. Cotización de pistas de emergencias – {ref_pistas}."
        ),
    }

    for i, p in enumerate(doc.paragraphs):
        _reemplazar_en_parrafo(p, reemplazos_p)
        txt_strip = p.text.strip()
        if txt_strip == "Señores:" and i + 1 < len(doc.paragraphs):
            _reemplazar_en_parrafo(doc.paragraphs[i + 1], {doc.paragraphs[i + 1].text: empresa})
        elif txt_strip == "La Ciudad" and ciudad:
            _reemplazar_en_parrafo(p, {"La Ciudad": ciudad})

    info_map = {
        "Empresa": evento.get("empresa") or "-",
        "Contacto": evento.get("contacto") or "-",
        "Ciudad": evento.get("ciudad") or "-",
        "Fecha del evento": evento.get("fecha") or "-",
        "Número de asistentes": cant(evento.get("asistentes")),
        "Lugar": evento.get("lugar") or "-",
        "Dirección": evento.get("direccion") or "-",
        "Hora de inicio": f"{num(evento.get('h_inicio')):g}:00",
        "Hora de finalización": f"{num(evento.get('h_fin')):g}:00",
        "Duración (horas)": f"{cot['duracion']:g}",
        "Nivel de brigada": evento.get("nivel") or "-",
    }

    for tbl in doc.tables:
        if not tbl.rows:
            continue
        first_cell = tbl.rows[0].cells[0].text.strip()

        # Tabla de información general del evento
        if first_cell == "Dato":
            for row in tbl.rows[1:]:
                etiqueta = row.cells[0].text.strip()
                if etiqueta in info_map and len(row.cells) > 1:
                    _set_cell_text(row.cells[1], info_map[etiqueta])

        # Tabla de alimentación
        elif first_cell == "Servicio":
            f_alim = filas_alimentacion(cot)
            # Limpiar filas de datos existentes manteniendo cabecera y subtotal
            while len(tbl.rows) > 2:
                tbl._tbl.remove(tbl.rows[1]._tr)
            for f in f_alim:
                tr = OxmlElement("w:tr")
                tbl._tbl.insert(len(tbl._tbl) - 1, tr)
                new_row = tbl.rows[-2]
                for idx_c, val in enumerate(f):
                    if idx_c < len(new_row.cells):
                        _set_cell_text(new_row.cells[idx_c], val)
            sub_row = tbl.rows[-1]
            if len(sub_row.cells) >= 6:
                _set_cell_text(sub_row.cells[-1], cop(cot["alimentacion"]["total"]))

        # Tabla de transporte
        elif first_cell == "Vehículo":
            veh_rows = {f["vehiculo"]: f for f in cot["transporte"]["filas"]}
            for row in tbl.rows[1:]:
                v_nom = row.cells[0].text.strip()
                if v_nom in veh_rows and len(row.cells) >= 7:
                    f = veh_rows[v_nom]
                    _set_cell_text(row.cells[1], cant(f["capacidad"]))
                    _set_cell_text(row.cells[2], cant(f["calculada"]))
                    _set_cell_text(row.cells[3], cant(f["aporta"]))
                    _set_cell_text(row.cells[4], cant(f["a_cotizar"]))
                    _set_cell_text(row.cells[5], cop(f["valor"]))
                    _set_cell_text(row.cells[6], cop(f["subtotal"] if cot["transporte"]["incluir"] else 0))
                elif v_nom.upper().startswith("SUBTOTAL") and len(row.cells) >= 7:
                    _set_cell_text(row.cells[-1], cop(cot["transporte"]["total"]))

        # Tabla de resumen económico
        elif first_cell == "Concepto":
            res_map = {k_r: v_r for k_r, v_r in filas_resumen(cot)}
            for row in tbl.rows[1:]:
                c_nom = row.cells[0].text.strip()
                if c_nom in res_map and len(row.cells) >= 2:
                    _set_cell_text(row.cells[-1], res_map[c_nom])

    # Insertar detalle de pistas activas justo después del párrafo "PISTAS DE EMERGENCIAS"
    for idx_p, p in enumerate(doc.paragraphs):
        if p.text.strip() == "PISTAS DE EMERGENCIAS":
            pistas_activas = [pk for pk in cot["pistas"] if pk["activa"]]
            if pistas_activas and idx_p + 1 < len(doc.paragraphs):
                sig_p = doc.paragraphs[idx_p + 1]
                if "No hay pistas activadas" in sig_p.text:
                    _reemplazar_en_parrafo(sig_p, {sig_p.text: ""})
                for pk in pistas_activas:
                    sub_p = sig_p.insert_paragraph_before(pk["nombre"])
                    sub_p.runs[0].bold = True
                    f_pk = filas_pista(pk)
                    if f_pk:
                        t_pk = doc.add_table(rows=1 + len(f_pk) + 1, cols=4)
                        t_pk.style = "Table Grid"
                        headers_pk = ["Recurso", "Cantidad", "Valor unitario", "Valor total"]
                        for c_i, h_t in enumerate(headers_pk):
                            _set_cell_text(t_pk.rows[0].cells[c_i], h_t)
                        for r_i, r_vals in enumerate(f_pk, start=1):
                            for c_i, val in enumerate(r_vals):
                                _set_cell_text(t_pk.rows[r_i].cells[c_i], val)
                        last_r = t_pk.rows[-1]
                        _set_cell_text(last_r.cells[0], "Subtotal pista")
                        _set_cell_text(last_r.cells[3], cop(pk["subtotal"]))
                        sig_p._p.addprevious(t_pk._tbl)
                    else:
                        sig_p.insert_paragraph_before("Sin recursos con valor para cotizar.")
            break

    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()


def generar_word(evento, cot):
    if plantilla_disponible():
        return _generar_word_plantilla(evento, cot)

    from docx import Document
    from docx.enum.table import WD_TABLE_ALIGNMENT
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Cm, Pt, RGBColor

    doc = Document()
    sec = doc.sections[0]
    sec.left_margin = sec.right_margin = Cm(2)
    sec.top_margin = sec.bottom_margin = Cm(1.8)
    doc.styles["Normal"].font.name = "Calibri"
    doc.styles["Normal"].font.size = Pt(10)

    def sombrear(celda, color):
        tcPr = celda._tc.get_or_add_tcPr()
        shd = OxmlElement("w:shd")
        shd.set(qn("w:val"), "clear")
        shd.set(qn("w:color"), "auto")
        shd.set(qn("w:fill"), color)
        tcPr.append(shd)

    def titulo(texto, tam=13, color=AZUL, espacio=10):
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(espacio)
        p.paragraph_format.space_after = Pt(3)
        r = p.add_run(texto)
        r.bold = True
        r.font.size = Pt(tam)
        r.font.color.rgb = RGBColor.from_string(color)
        return p

    def tabla(encabezados, filas, anchos=None, derecha=(), negrita_ultima=False):
        t = doc.add_table(rows=1, cols=len(encabezados))
        t.style = "Table Grid"
        t.autofit = False
        t.alignment = WD_TABLE_ALIGNMENT.CENTER
        for i, h in enumerate(encabezados):
            c = t.rows[0].cells[i]
            c.text = ""
            run = c.paragraphs[0].add_run(h)
            run.bold = True
            run.font.size = Pt(9)
            run.font.color.rgb = RGBColor(255, 255, 255)
            sombrear(c, TURQUESA)
        for n, fila in enumerate(filas):
            celdas = t.add_row().cells
            for i, v in enumerate(fila):
                celdas[i].text = ""
                run = celdas[i].paragraphs[0].add_run(str(v))
                run.font.size = Pt(9)
                if negrita_ultima and n == len(filas) - 1:
                    run.bold = True
                    sombrear(celdas[i], VERDE)
                if i in derecha:
                    celdas[i].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT
        if anchos:
            for fila in t.rows:
                for i, a in enumerate(anchos):
                    fila.cells[i].width = Cm(a)
        for i in derecha:
            t.rows[0].cells[i].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT
        return t

    if os.path.exists(LOGO):
        doc.add_picture(LOGO, height=Cm(1.6))
    titulo("KUMARA", tam=22, espacio=0)
    p = doc.add_paragraph("Cotización de evento de emergencias")
    p.runs[0].font.size = Pt(12)
    p.runs[0].font.color.rgb = RGBColor.from_string(TURQUESA)

    t = doc.add_table(rows=0, cols=2)
    t.style = "Table Grid"
    t.autofit = False
    for k_lbl, v_lbl in encabezado(evento, cot):
        celdas = t.add_row().cells
        celdas[0].text = ""
        r = celdas[0].paragraphs[0].add_run(k_lbl)
        r.bold = True
        r.font.size = Pt(9)
        sombrear(celdas[0], CLARO)
        celdas[1].text = ""
        celdas[1].paragraphs[0].add_run(str(v_lbl)).font.size = Pt(9)
        celdas[0].width, celdas[1].width = Cm(4), Cm(13)

    titulo("1. Pistas de emergencia")
    activas = [pk for pk in cot["pistas"] if pk["activa"]]
    if not activas:
        doc.add_paragraph("No se seleccionaron pistas.")
    for pista in activas:
        filas = filas_pista(pista)
        titulo(pista["nombre"], tam=11, color=TURQUESA, espacio=6)
        if filas:
            filas.append(["Subtotal pista", "", "", cop(pista["subtotal"])])
            tabla(["Recurso", "Cantidad", "Valor unitario", "Valor total"], filas,
                  anchos=[8.5, 2.2, 3.2, 3.2], derecha=(1, 2, 3), negrita_ultima=True)
        else:
            doc.add_paragraph("Sin recursos con valor para cotizar.")

    titulo("2. Alimentación")
    filas = filas_alimentacion(cot)
    if filas:
        filas.append(["Total alimentación", "", "", "", "", cop(cot["alimentacion"]["total"])])
        tabla(["Servicio", "Menú", "Cantidad", "Valor unit.", "Domicilio", "Total"], filas,
              anchos=[3.2, 4.3, 2, 2.6, 2.4, 2.6], derecha=(2, 3, 4, 5), negrita_ultima=True)
    else:
        doc.add_paragraph("No se incluye alimentación.")

    titulo("3. Transporte")
    filas = filas_transporte(cot)
    if filas:
        filas.append(["Total transporte", "", "", cop(cot["transporte"]["total"])])
        tabla(["Vehículo", "Cantidad", "Valor unitario", "Subtotal"], filas,
              anchos=[6, 3, 4, 4], derecha=(1, 2, 3), negrita_ultima=True)
    else:
        doc.add_paragraph("No se incluye transporte.")

    titulo("4. Resumen económico")
    tabla(["Concepto", "Valor"], filas_resumen(cot), anchos=[11, 6], derecha=(1,),
          negrita_ultima=True)

    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(14)
    r = p.add_run(
        "Cotización generada con Kumara el "
        + datetime.now().strftime("%d/%m/%Y %H:%M")
        + ". Los valores están expresados en pesos colombianos (COP)."
    )
    r.italic = True
    r.font.size = Pt(8)
    r.font.color.rgb = RGBColor(0x80, 0x80, 0x80)

    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()


# -----------------------------------------------------------------------------
#  PDF
# -----------------------------------------------------------------------------
def generar_pdf(evento, cot):
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import ParagraphStyle
    from reportlab.lib.units import cm
    from reportlab.platypus import (Image, Paragraph, SimpleDocTemplate, Table,
                                    TableStyle)

    c_azul = colors.HexColor("#" + AZUL)
    c_turq = colors.HexColor("#" + TURQUESA)
    c_verde = colors.HexColor("#" + VERDE)
    c_claro = colors.HexColor("#" + CLARO)

    buf = io.BytesIO()
    doc = SimpleDocTemplate(
        buf, pagesize=A4, leftMargin=2 * cm, rightMargin=2 * cm,
        topMargin=1.8 * cm, bottomMargin=1.8 * cm, title="Cotización Kumara",
    )
    h1 = ParagraphStyle(
        "h1", fontName="Helvetica-Bold", fontSize=20, leading=26,
        textColor=c_azul, spaceAfter=2,
    )
    sub = ParagraphStyle("sub", fontName="Helvetica", fontSize=11, textColor=c_turq, spaceAfter=8)
    h2 = ParagraphStyle(
        "h2", fontName="Helvetica-Bold", fontSize=12, textColor=c_azul,
        spaceBefore=10, spaceAfter=4,
    )
    h3 = ParagraphStyle(
        "h3", fontName="Helvetica-Bold", fontSize=10, textColor=c_turq,
        spaceBefore=6, spaceAfter=3,
    )
    normal = ParagraphStyle("n", fontName="Helvetica", fontSize=9)
    pie = ParagraphStyle(
        "pie", fontName="Helvetica-Oblique", fontSize=7.5,
        textColor=colors.grey, spaceBefore=12,
    )
    celda = ParagraphStyle("c", fontName="Helvetica", fontSize=8.5, leading=10)

    def tabla(encabezados, filas, anchos, derecha=(), ultima_resaltada=False):
        datos = [encabezados] + [
            [Paragraph(str(v), celda) if i == 0 else str(v) for i, v in enumerate(f)]
            for f in filas
        ]
        t = Table(datos, colWidths=[a * cm for a in anchos], repeatRows=1)
        estilo = [
            ("BACKGROUND", (0, 0), (-1, 0), c_turq),
            ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
            ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
            ("FONTSIZE", (0, 0), (-1, -1), 8.5),
            ("GRID", (0, 0), (-1, -1), 0.3, colors.HexColor("#C9D3DC")),
            ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, c_claro]),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("TOPPADDING", (0, 0), (-1, -1), 4),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
        ]
        for i in derecha:
            estilo.append(("ALIGN", (i, 0), (i, -1), "RIGHT"))
        if ultima_resaltada:
            n = len(datos) - 1
            estilo += [
                ("BACKGROUND", (0, n), (-1, n), c_verde),
                ("FONTNAME", (0, n), (-1, n), "Helvetica-Bold"),
            ]
        t.setStyle(TableStyle(estilo))
        return t

    s = []
    if os.path.exists(LOGO):
        s.append(Image(LOGO, height=1.6 * cm, width=1.6 * cm, kind="proportional"))
    s += [Paragraph("KUMARA", h1), Paragraph("Cotización de evento de emergencias", sub)]

    datos = [
        [Paragraph(f"<b>{k_lbl}</b>", celda), Paragraph(str(v_lbl), celda)]
        for k_lbl, v_lbl in encabezado(evento, cot)
    ]
    t = Table(datos, colWidths=[4 * cm, 13 * cm])
    t.setStyle(TableStyle([
        ("GRID", (0, 0), (-1, -1), 0.3, colors.HexColor("#C9D3DC")),
        ("BACKGROUND", (0, 0), (0, -1), c_claro),
        ("TOPPADDING", (0, 0), (-1, -1), 3),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
    ]))
    s.append(t)

    s.append(Paragraph("1. Pistas de emergencia", h2))
    activas = [pk for pk in cot["pistas"] if pk["activa"]]
    if not activas:
        s.append(Paragraph("No se seleccionaron pistas.", normal))
    for pista in activas:
        s.append(Paragraph(pista["nombre"], h3))
        filas = filas_pista(pista)
        if filas:
            filas.append(["Subtotal pista", "", "", cop(pista["subtotal"])])
            s.append(tabla(
                ["Recurso", "Cantidad", "Valor unitario", "Valor total"], filas,
                [8.3, 2.2, 3.3, 3.2], derecha=(1, 2, 3), ultima_resaltada=True,
            ))
        else:
            s.append(Paragraph("Sin recursos con valor para cotizar.", normal))

    s.append(Paragraph("2. Alimentación", h2))
    filas = filas_alimentacion(cot)
    if filas:
        filas.append(["Total alimentación", "", "", "", "", cop(cot["alimentacion"]["total"])])
        s.append(tabla(
            ["Servicio", "Menú", "Cant.", "Valor unit.", "Domicilio", "Total"], filas,
            [3.2, 4.2, 1.8, 2.7, 2.4, 2.7], derecha=(2, 3, 4, 5), ultima_resaltada=True,
        ))
    else:
        s.append(Paragraph("No se incluye alimentación.", normal))

    s.append(Paragraph("3. Transporte", h2))
    filas = filas_transporte(cot)
    if filas:
        filas.append(["Total transporte", "", "", cop(cot["transporte"]["total"])])
        s.append(tabla(
            ["Vehículo", "Cantidad", "Valor unitario", "Subtotal"], filas,
            [6, 3.3, 4, 3.7], derecha=(1, 2, 3), ultima_resaltada=True,
        ))
    else:
        s.append(Paragraph("No se incluye transporte.", normal))

    s.append(Paragraph("4. Resumen económico", h2))
    s.append(tabla(
        ["Concepto", "Valor"], filas_resumen(cot), [11, 6], derecha=(1,),
        ultima_resaltada=True,
    ))

    s.append(Paragraph(
        "Cotización generada con Kumara el "
        + datetime.now().strftime("%d/%m/%Y %H:%M")
        + ". Valores en pesos colombianos (COP).", pie,
    ))
    doc.build(s)
    return buf.getvalue()
