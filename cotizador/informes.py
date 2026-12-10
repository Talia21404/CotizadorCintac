"""Informe PDF de una cotización (reunión 2 con el cliente, P11)."""
import io
from datetime import timedelta
from decimal import Decimal

from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import cm
from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

from .services import clp

NARANJA = colors.HexColor("#d9531e")
OSCURO = colors.HexColor("#1f2933")
BORDE = colors.HexColor("#ddd5cd")
FONDO = colors.HexColor("#f4f1ee")


def _d(x):
    try:
        return Decimal(str(x))
    except Exception:
        return Decimal(0)


def _usd(x):
    return "US$ " + clp(_d(x))


def _tabla(datos, anchos=None, encabezado=True, alinear_derecha=()):
    t = Table(datos, colWidths=anchos, repeatRows=1 if encabezado else 0)
    estilo = [
        ("FONTSIZE", (0, 0), (-1, -1), 9),
        ("GRID", (0, 0), (-1, -1), 0.4, BORDE),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("TOPPADDING", (0, 0), (-1, -1), 4),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
    ]
    if encabezado:
        estilo += [
            ("BACKGROUND", (0, 0), (-1, 0), OSCURO),
            ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
            ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
            ("LINEBELOW", (0, 0), (-1, 0), 1.5, NARANJA),
            ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, FONDO]),
        ]
    else:
        estilo += [
            ("BACKGROUND", (0, 0), (0, -1), FONDO),
            ("FONTNAME", (0, 0), (0, -1), "Helvetica-Bold"),
        ]
    for col in alinear_derecha:
        estilo.append(("ALIGN", (col, 1 if encabezado else 0), (col, -1), "RIGHT"))
    t.setStyle(TableStyle(estilo))
    return t


def informe_cotizacion_pdf(datos):
    det = datos.get("detalle") or {}
    tc = _d(datos["tc"])
    fmin, fmax = _d(datos["min"]), _d(datos["max"])
    local = _d(det.get("costo_local") or 0)
    tot_min, tot_max = fmin + local, fmax + local
    fecha = datos["fecha"]

    estilos = getSampleStyleSheet()
    h2 = ParagraphStyle("h2", parent=estilos["Heading2"], textColor=OSCURO, spaceBefore=10, spaceAfter=6)
    normal = ParagraphStyle("n", parent=estilos["Normal"], fontSize=9.5, leading=13)
    nota = ParagraphStyle("nota", parent=normal, fontSize=8.5, textColor=colors.HexColor("#4b5563"))

    buf = io.BytesIO()
    doc = SimpleDocTemplate(
        buf,
        pagesize=A4,
        leftMargin=1.8 * cm,
        rightMargin=1.8 * cm,
        topMargin=1.6 * cm,
        bottomMargin=1.6 * cm,
        title="Informe de cotización CINTAC",
    )
    ancho = A4[0] - 3.6 * cm

    numero = f"N° {datos['numero']}" if datos.get("numero") else "Sin guardar en historial"
    el = [
        Paragraph('<font color="#d9531e">CINTAC</font> · Informe de cotización de flete marítimo', estilos["Title"]),
        Paragraph(
            f"{numero} · {fecha.strftime('%d-%m-%Y %H:%M')} · Elaborado por {datos.get('usuario') or '—'}"
            + (f" · Planilla: {datos['planilla']}" if datos.get("planilla") else ""),
            nota,
        ),
        Spacer(1, 0.3 * cm),
    ]

    # --- Datos generales
    c20, c40 = det.get("c20", 0), det.get("c40", 0)
    tr = det.get("transito") or []
    trm = det.get("transito_margen") or []
    margen = det.get("margen", 0)
    filas = [
        ["Ruta", f"{datos['origen']} → {datos['destino']}"],
        ["Carga", datos["resumen"]],
        ["Embarcador elegido", f"{det.get('embarcador') or '—'}"
         + (f" ({det['tipo_ruta']})" if det.get("tipo_ruta") else "")],
        ["Contenedores", f"{c20} × 20'  +  {c40} × 40'"],
        ["Tipo de cambio", f"$ {str(tc).replace('.', ',')} CLP por US$"],
    ]
    if tr:
        texto_tr = f"{tr[0]}–{tr[1]} días"
        if trm and margen:
            texto_tr += f"  →  con margen de contingencia {margen}%: {trm[0]}–{trm[1]} días"
        filas.append(["Tiempo de tránsito", texto_tr])
        dias = trm or tr
        filas.append([
            "Llegada estimada",
            f"Si zarpa el {fecha.strftime('%d-%m-%Y')}: entre el "
            f"{(fecha + timedelta(days=dias[0])).strftime('%d-%m-%Y')} y el "
            f"{(fecha + timedelta(days=dias[1])).strftime('%d-%m-%Y')}",
        ])
    el += [Paragraph("Resumen", h2), _tabla(filas, [4.2 * cm, ancho - 4.2 * cm], encabezado=False)]

    # --- Costos
    costos = [
        ["Concepto", "Mínimo", "Máximo"],
        ["Flete marítimo", _usd(fmin), _usd(fmax)],
    ]
    if local:
        costos.append(["Costos locales", _usd(local), _usd(local)])
        costos.append(["Total flete + costos locales", _usd(tot_min), _usd(tot_max)])
    costos.append([
        "Total en pesos chilenos",
        "$ " + clp(tot_min * tc),
        "$ " + clp(tot_max * tc),
    ])
    t = _tabla(costos, [ancho - 8 * cm, 4 * cm, 4 * cm], alinear_derecha=(1, 2))
    t.setStyle(TableStyle([("FONTNAME", (0, len(costos) - 1), (-1, len(costos) - 1), "Helvetica-Bold")]))
    el += [Paragraph("Costo estimado", h2), t]

    # --- Comparación de embarcadores
    ofertas = det.get("ofertas") or []
    if ofertas:
        comp = [["Embarcador", "Ruta", "Contenedores", "Flete US$", "Tránsito", ""]]
        for o in ofertas:
            marcas = []
            if o.get("es_barata"):
                marcas.append("Más económico")
            if o.get("es_rapida"):
                marcas.append("Más rápido")
            if o.get("embarcador") == det.get("embarcador"):
                marcas.append("Elegido")
            comp.append([
                o.get("embarcador", "—"),
                o.get("tipo", ""),
                f"{o.get('c20', 0)}×20' + {o.get('c40', 0)}×40'",
                f"{clp(_d(o['min']))} – {clp(_d(o['max']))}",
                f"{o.get('tm_min')}–{o.get('tm_max')} días",
                ", ".join(marcas),
            ])
        t = _tabla(comp, [3.4 * cm, 2.2 * cm, 3.2 * cm, 3.2 * cm, 2.4 * cm, ancho - 14.4 * cm], alinear_derecha=(3,))
        for i, o in enumerate(ofertas, start=1):
            if o.get("embarcador") == det.get("embarcador"):
                t.setStyle(TableStyle([("FONTNAME", (0, i), (-1, i), "Helvetica-Bold")]))
        el += [Paragraph(f"Comparación de embarcadores ({len(ofertas)})", h2), t]

    # --- Impuestos
    imp = det.get("impuestos")
    if imp:
        tlc = det.get("tlc")
        filas_imp = [
            ["", "Mínimo", "Máximo"],
            ["Valor mercancía", _usd(det.get("valor_merc")), _usd(det.get("valor_merc"))],
            ["Valor CIF (mercancía + flete)", _usd(imp["cif"][0]), _usd(imp["cif"][1])],
            [f"Arancel {'0% (TLC)' if tlc else '6%'}", _usd(imp["arancel"][0]), _usd(imp["arancel"][1])],
            ["IVA 19%", _usd(imp["iva"][0]), _usd(imp["iva"][1])],
            ["Total estimado", _usd(imp["total"][0]), _usd(imp["total"][1])],
        ]
        t = _tabla(filas_imp, [ancho - 8 * cm, 4 * cm, 4 * cm], alinear_derecha=(1, 2))
        t.setStyle(TableStyle([("FONTNAME", (0, -1), (-1, -1), "Helvetica-Bold")]))
        el += [Paragraph("Impuestos de internación", h2), t]

    el += [
        Spacer(1, 0.5 * cm),
        Paragraph(
            "Valores referenciales calculados con la planilla de tarifas vigente. No incluye recargos "
            "adicionales de la naviera ni el seguro de la mercancía, que CINTAC contrata directamente. "
            "Cada contenedor se calcula con un máximo de 25 toneladas.",
            nota,
        ),
    ]
    doc.build(el)
    return buf.getvalue()
