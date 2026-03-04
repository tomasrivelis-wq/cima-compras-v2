"""
CIMA Planning v2.0 r4 — pdf_generator.py
==========================================
Genera el PDF de Planificación de Compras en formato VERTICAL (Portrait).
Usa un modelo de tabla continua para máxima compacidad y estética de Excel.
Corrige superposición de márgenes en los encabezados.
"""

from __future__ import annotations

import io
from datetime import datetime
from pathlib import Path
from typing import Optional

import pandas as pd
from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER, TA_LEFT, TA_RIGHT
from reportlab.lib.pagesizes import A4, portrait
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import cm, mm
from reportlab.platypus import (
    HRFlowable,
    Image,
    KeepTogether,
    PageBreak,
    Paragraph,
    SimpleDocTemplate,
    Spacer,
    Table,
    TableStyle,
)

# ─── Paleta corporativa ───────────────────────────────────────────────────────
C_NAVY     = colors.HexColor("#0F2D54")
C_BLUE_LT  = colors.HexColor("#2E6BB0")
C_BLUE_PAL = colors.HexColor("#EEF4FB")
C_ACCENT   = colors.HexColor("#F0A500")
C_WHITE    = colors.white
C_GRAY     = colors.HexColor("#6B7280")
C_TEXT_LT  = colors.HexColor("#374151")


def generate_pdf(
    df: pd.DataFrame,
    logo_path: Optional[str]         = None,
    roadmap_logo_path: Optional[str] = None,
    single_family: bool              = False,
    forecast_fecha: str              = "",
) -> bytes:
    buf = io.BytesIO()

    # CAMBIO A VERTICAL (Portrait) y márgenes reducidos (1 cm)
    doc = SimpleDocTemplate(
        buf,
        pagesize=portrait(A4),
        leftMargin=1*cm, rightMargin=1*cm,
        topMargin=1.5*cm, bottomMargin=1.5*cm,
        title="CIMA Planificación de Compras",
    )

    styles = _build_styles()
    story  = []

    # 1. ENCABEZADO
    story += _build_header(styles, logo_path, roadmap_logo_path, forecast_fecha)
    
    # ¡SOLUCIÓN DE SUPERPOSICIÓN! Spacer grande obligatorio antes de las tablas
    story.append(Spacer(1, 0.8*cm)) 

    proveedores   = df["PROVEEDOR"].unique()
    grand_total   = 0
    family_totals: dict[str, int] = {}

    # 2. TABLAS POR PROVEEDOR (Tabla Continua)
    for prov in proveedores:
        df_prov = df[df["PROVEEDOR"] == prov]
        
        # Construimos una sola gran tabla compacta por proveedor
        t_prov, prov_total, fam_totals_dict = _build_provider_table(prov, df_prov, single_family)
        
        grand_total += prov_total
        for f_name, f_tot in fam_totals_dict.items():
            family_totals[f_name] = family_totals.get(f_name, 0) + f_tot

        story.append(t_prov)
        story.append(Spacer(1, 0.6*cm)) # Espacio entre proveedores

    # 3. RESUMEN FINAL
    story.append(PageBreak())
    story += _build_summary(family_totals, grand_total, styles)

    doc.build(
        story,
        onFirstPage=_make_footer_fn(),
        onLaterPages=_make_footer_fn(),
    )
    buf.seek(0)
    return buf.read()


# ─── Constructores de Tablas ──────────────────────────────────────────────────

def _build_provider_table(prov: str, df_prov: pd.DataFrame, single_family: bool):
    """
    Construye una tabla única y continua para todo el proveedor,
    emulando el diseño de Excel para ahorrar muchísimo espacio.
    """
    data = []
    
    # Estilos base para toda la tabla
    styles = [
        ('FONTNAME', (0,0), (-1,-1), 'Helvetica'),
        ('FONTSIZE', (0,0), (-1,-1), 8),
        ('VALIGN', (0,0), (-1,-1), 'MIDDLE'),
        ('TOPPADDING', (0,0), (-1,-1), 2),     # Padding súper compacto
        ('BOTTOMPADDING', (0,0), (-1,-1), 2),
        ('LEFTPADDING', (0,0), (-1,-1), 3),
        ('RIGHTPADDING', (0,0), (-1,-1), 3),
        ('ALIGN', (2,0), (-1,-1), 'RIGHT'),    # Números a la derecha
        ('ALIGN', (0,0), (0,-1), 'CENTER'),    # Códigos centrados
    ]
    
    row_idx = 0
    
    # Fila 1: Título del Proveedor
    data.append([f"PROVEEDOR: {prov.upper()}", "", "", "", ""])
    styles.extend([
        ('SPAN', (0, row_idx), (-1, row_idx)),
        ('BACKGROUND', (0, row_idx), (-1, row_idx), C_NAVY),
        ('TEXTCOLOR', (0, row_idx), (-1, row_idx), C_WHITE),
        ('FONTNAME', (0, row_idx), (-1, row_idx), 'Helvetica-Bold'),
        ('ALIGN', (0, row_idx), (-1, row_idx), 'LEFT'),
        ('TOPPADDING', (0, row_idx), (-1, row_idx), 4),
        ('BOTTOMPADDING', (0, row_idx), (-1, row_idx), 4),
    ])
    row_idx += 1
    
    # Fila 2: Cabeceras de Columna
    data.append(["CÓDIGO", "DESCRIPCIÓN DEL ARTÍCULO", "STOCK ACT.", "STOCK MÍN.", "A PEDIR"])
    styles.extend([
        ('BACKGROUND', (0, row_idx), (-1, row_idx), C_BLUE_LT),
        ('TEXTCOLOR', (0, row_idx), (-1, row_idx), C_WHITE),
        ('FONTNAME', (0, row_idx), (-1, row_idx), 'Helvetica-Bold'),
        ('ALIGN', (0, row_idx), (-1, row_idx), 'CENTER'),
    ])
    row_idx += 1
    
    prov_total = 0
    fam_totals_dict = {}
    
    # Filas de Datos (Iterando por Familia)
    for familia in df_prov["FAMILIA"].unique():
        df_fam = df_prov[df_prov["FAMILIA"] == familia]
        fam_total = int(df_fam["PEDIR"].sum())
        prov_total += fam_total
        fam_totals_dict[familia] = fam_total
        
        # Subtítulo de Familia
        if not single_family:
            data.append([f"Familia: {familia}", "", "", "", ""])
            styles.extend([
                ('SPAN', (0, row_idx), (-1, row_idx)),
                ('BACKGROUND', (0, row_idx), (-1, row_idx), C_BLUE_PAL),
                ('TEXTCOLOR', (0, row_idx), (-1, row_idx), C_NAVY),
                ('FONTNAME', (0, row_idx), (-1, row_idx), 'Helvetica-Bold'),
                ('ALIGN', (0, row_idx), (-1, row_idx), 'LEFT'),
                ('TOPPADDING', (0, row_idx), (-1, row_idx), 3),
                ('BOTTOMPADDING', (0, row_idx), (-1, row_idx), 3),
            ])
            row_idx += 1
            
        # Artículos
        for row in df_fam.itertuples():
            codigo = str(row.CODIGO)
            desc = str(row.DESCRIPCION)[:65] # Truncado de seguridad
            stk = str(int(row.CANTIDAD))
            smin = str(int(row.S_MIN))
            pedir = int(row.PEDIR)
            
            data.append([codigo, desc, stk, smin, str(pedir)])
            
            # Formato columna "A PEDIR" (Negrita y azul)
            styles.append(('FONTNAME', (4, row_idx), (4, row_idx), 'Helvetica-Bold'))
            styles.append(('TEXTCOLOR', (4, row_idx), (4, row_idx), C_NAVY))
            
            # Línea separadora sutil
            styles.append(('LINEBELOW', (0, row_idx), (-1, row_idx), 0.25, colors.HexColor("#E5EAF2")))
            row_idx += 1
            
        # Subtotal Familia
        if not single_family:
            data.append(["", "", "", f"Subtotal {familia}:", str(fam_total)])
            styles.extend([
                ('FONTNAME', (0, row_idx), (-1, row_idx), 'Helvetica-Bold'),
                ('TEXTCOLOR', (0, row_idx), (-1, row_idx), C_NAVY),
                ('BACKGROUND', (0, row_idx), (-1, row_idx), colors.HexColor("#F8FAFC")),
                ('LINEBELOW', (0, row_idx), (-1, row_idx), 0.5, C_BLUE_LT),
            ])
            row_idx += 1
            
    # Total Final Proveedor
    data.append(["", "", "", f"TOTAL {prov.upper()}:", str(prov_total)])
    styles.extend([
        ('FONTNAME', (0, row_idx), (-1, row_idx), 'Helvetica-Bold'),
        ('TEXTCOLOR', (0, row_idx), (-1, row_idx), C_NAVY),
        ('BACKGROUND', (0, row_idx), (-1, row_idx), colors.HexColor("#E2E8F0")),
        ('TOPPADDING', (0, row_idx), (-1, row_idx), 4),
        ('BOTTOMPADDING', (0, row_idx), (-1, row_idx), 4),
    ])
    
    # Anchos de columna para Formato A4 Vertical (19cm utilizables)
    col_widths = [2.5*cm, 10.0*cm, 2.0*cm, 2.25*cm, 2.25*cm]
    
    t = Table(data, colWidths=col_widths, repeatRows=2) # Repite la cabecera si salta de página
    t.setStyle(TableStyle(styles))
    
    return t, prov_total, fam_totals_dict


def _build_header(styles, logo_path, roadmap_logo_path, forecast_fecha: str) -> list:
    now      = datetime.now()
    elements = []

    title_para = Paragraph("<b>PLANIFICACIÓN DE COMPRAS</b>", styles["doc_title"])

    fecha_fc_line = ""
    if forecast_fecha and forecast_fecha != "Sin archivo":
        fecha_fc_line = (
            f"<br/><font color='#1A4D8F'>"
            f"Última modificación de pronóstico: <b>{forecast_fecha}</b>"
            f"</font>"
        )

    subtitle_para = Paragraph(
        f"Generado el: {now.strftime('%d/%m/%Y')} a las {now.strftime('%H:%M')} hs.<br/>"
        f"<font color='#6B7280'>Stock actualizado al: {now.strftime('%d/%m/%Y %H:%M')}</font>"
        f"{fecha_fc_line}",
        styles["subtitle"],
    )

    logo_cell  = ""
    right_cell = ""
    if logo_path and Path(logo_path).exists():
        logo_cell = Image(logo_path, width=4*cm, height=2*cm, kind="proportional")
    if roadmap_logo_path and Path(roadmap_logo_path).exists():
        right_cell = Image(roadmap_logo_path, width=2*cm, height=1.2*cm, kind="proportional")

    header_table = Table(
        [[logo_cell, [title_para, Spacer(1, 1*mm), subtitle_para], right_cell]],
        colWidths=["20%", "60%", "20%"],
    )
    header_table.setStyle(TableStyle([
        ("ALIGN",        (0,0), (0,0), "LEFT"),
        ("ALIGN",        (1,0), (1,0), "CENTER"),
        ("ALIGN",        (2,0), (2,0), "RIGHT"),
        ("VALIGN",       (0,0), (-1,-1), "MIDDLE"),
        ("TOPPADDING",   (0,0), (-1,-1), 0),
        ("BOTTOMPADDING",(0,0), (-1,-1), 0),
    ]))

    elements.append(header_table)
    elements.append(Spacer(1, 0.3*cm))
    elements.append(HRFlowable(width="100%", thickness=2, color=C_NAVY, spaceAfter=0))
    return elements


def _build_summary(family_totals: dict, grand_total: int, styles) -> list:
    elements = []
    elements.append(Paragraph("<b>RESUMEN GENERAL DE PEDIDOS</b>", styles["summary_title"]))
    elements.append(Spacer(1, 4*mm))

    rows = []
    for familia, total in sorted(family_totals.items()):
        rows.append([
            Paragraph(f"Total {familia}:", styles["summary_label"]),
            Paragraph(f"<b>{total:,}</b>".replace(",","."), styles["summary_val"]),
        ])
    rows.append([
        Paragraph("<b>TOTAL UNIDADES A PEDIR:</b>", styles["summary_grand_label"]),
        Paragraph(f"<b>{grand_total:,}</b>".replace(",","."), styles["summary_grand_val"]),
    ])

    t = Table(rows, colWidths=[12*cm, 5*cm])
    ts = TableStyle([
        ("FONT",          (0,0), (-1,-2), "Helvetica",      9),
        ("FONT",          (0,-1), (-1,-1), "Helvetica-Bold", 11),
        ("TOPPADDING",    (0,0), (-1,-1), 4),
        ("BOTTOMPADDING", (0,0), (-1,-1), 4),
        ("LEFTPADDING",   (0,0), (-1,-1), 8),
        ("RIGHTPADDING",  (0,0), (-1,-1), 8),
        ("LINEBELOW",     (0,0), (-1,-2), 0.25, colors.HexColor("#CBD5E1")),
        ("BACKGROUND",    (0,-1), (-1,-1), C_NAVY),
        ("TEXTCOLOR",     (0,-1), (-1,-1), C_WHITE),
        ("LINEABOVE",     (0,-1), (-1,-1), 1, C_ACCENT),
    ])
    for i in range(len(rows) - 1):
        if i % 2 == 0:
            ts.add("BACKGROUND", (0,i), (-1,i), C_BLUE_PAL)
    t.setStyle(ts)

    wrapper = Table([[t]], colWidths=["100%"])
    wrapper.setStyle(TableStyle([
        ("BOX",          (0,0), (-1,-1), 1, C_NAVY),
        ("TOPPADDING",   (0,0), (-1,-1), 0),
        ("BOTTOMPADDING",(0,0), (-1,-1), 0),
        ("LEFTPADDING",  (0,0), (-1,-1), 0),
        ("RIGHTPADDING", (0,0), (-1,-1), 0),
    ]))
    elements.append(wrapper)
    return elements


def _make_footer_fn():
    def _footer(canvas, doc):
        canvas.saveState()
        canvas.setFont("Helvetica", 7)
        canvas.setFillColor(C_GRAY)
        w, h = portrait(A4)
        canvas.drawString(1*cm, 1*cm, f"Página {canvas.getPageNumber()} — Roadmap Planificación")
        canvas.drawRightString(w - 1*cm, 1*cm, "CIMA Planning v2.0")
        canvas.setStrokeColor(C_NAVY)
        canvas.setLineWidth(0.5)
        canvas.line(1*cm, 1.3*cm, w - 1*cm, 1.3*cm)
        canvas.restoreState()
    return _footer


# ─── Estilos de texto ─────────────────────────────────────────────────────────

def _build_styles() -> dict:
    base = getSampleStyleSheet()
    s    = {}

    s["doc_title"] = ParagraphStyle(
        "doc_title", parent=base["Normal"],
        fontName="Helvetica-Bold", fontSize=16,
        textColor=C_NAVY, alignment=TA_CENTER, spaceAfter=2,
    )
    s["subtitle"] = ParagraphStyle(
        "subtitle", parent=base["Normal"],
        fontName="Helvetica", fontSize=8,
        textColor=C_TEXT_LT, alignment=TA_CENTER,
    )
    s["summary_title"] = ParagraphStyle(
        "summary_title", parent=base["Normal"],
        fontName="Helvetica-Bold", fontSize=13,
        textColor=C_NAVY, alignment=TA_CENTER, spaceAfter=4,
    )
    s["summary_label"] = ParagraphStyle(
        "summary_label", parent=base["Normal"],
        fontName="Helvetica", fontSize=9,
        textColor=C_NAVY, alignment=TA_RIGHT,
    )
    s["summary_val"] = ParagraphStyle(
        "summary_val", parent=base["Normal"],
        fontName="Helvetica-Bold", fontSize=9,
        textColor=C_NAVY, alignment=TA_RIGHT,
    )
    s["summary_grand_label"] = ParagraphStyle(
        "summary_grand_label", parent=base["Normal"],
        fontName="Helvetica-Bold", fontSize=11,
        textColor=C_WHITE, alignment=TA_RIGHT,
    )
    s["summary_grand_val"] = ParagraphStyle(
        "summary_grand_val", parent=base["Normal"],
        fontName="Helvetica-Bold", fontSize=12,
        textColor=C_ACCENT, alignment=TA_RIGHT,
    )
    return s