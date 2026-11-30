# -*- coding: utf-8 -*-
"""Genera los archivos .xlsx del plan de emprendimiento y convierte el MD a .docx."""
from pathlib import Path
from datetime import date, timedelta
import re

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.chart import BarChart, LineChart, PieChart, Reference
from openpyxl.formatting.rule import FormulaRule

from docx import Document
from docx.shared import Pt, RGBColor, Cm
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

BASE = Path(__file__).resolve().parent

# Paleta tomada del Wireframes.jpeg (Etapa 4)
NAVY = "1A3456"          # azul marino: color dominante / textos
AZUL = "205088"          # azul: cabeceras y acentos
CELESTE = "C3D5E1"       # celeste: bordes y rellenos suaves
BLANCO_AZULADO = "F8FCFF"  # fondo
GRIS = "708797"          # gris pizarra: textos secundarios
ARENA = "E8C090"         # arena: acentos e hitos
TEAL = "185848"          # verde teal: estados activos / OK
WHITE = "FFFFFF"         # texto sobre fondos oscuros
MONEY = '$ #.##0'

thin = Side(style="thin", color=CELESTE)
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)


# ---------------------------------------------------------------- helpers
def title(ws, text, subtitle, ncols):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncols)
    c = ws.cell(1, 1, text)
    c.font = Font(name="Poppins", size=15, bold=True, color=WHITE)
    c.fill = PatternFill("solid", fgColor=AZUL)
    c.alignment = Alignment(vertical="center", indent=1)
    ws.row_dimensions[1].height = 30
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=ncols)
    c = ws.cell(2, 1, subtitle)
    c.font = Font(name="Inter", size=10, italic=True, color=GRIS)
    c.alignment = Alignment(vertical="center", indent=1)
    ws.row_dimensions[2].height = 22


def header(ws, row, headers, start=1):
    for j, h in enumerate(headers, start):
        c = ws.cell(row, j, h)
        c.font = Font(name="Poppins", size=10, bold=True, color=WHITE)
        c.fill = PatternFill("solid", fgColor=NAVY)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = BORDER
    ws.row_dimensions[row].height = 34


def row_values(ws, row, values, start=1, wrap=(), money_cols=(), center_cols=()):
    for j, v in enumerate(values, start):
        c = ws.cell(row, j, v)
        c.font = Font(name="Inter", size=10, color=NAVY)
        c.border = BORDER
        c.alignment = Alignment(
            vertical="center",
            wrap_text=(j - start in wrap),
            horizontal="center" if (j - start in center_cols) else "left",
        )
        if j - start in money_cols:
            c.number_format = MONEY
    return row + 1


def widths(ws, mapping):
    for col, w in mapping.items():
        ws.column_dimensions[col].width = w


def total_row(ws, row, label, formula, ncols, money_col):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=money_col - 1)
    c = ws.cell(row, 1, label)
    c.font = Font(name="Poppins", size=10, bold=True, color=WHITE)
    c.fill = PatternFill("solid", fgColor=AZUL)
    c.alignment = Alignment(vertical="center", indent=1, horizontal="right")
    c = ws.cell(row, money_col, formula)
    c.font = Font(name="Poppins", size=10, bold=True, color=WHITE)
    c.fill = PatternFill("solid", fgColor=AZUL)
    c.number_format = MONEY
    c.alignment = Alignment(vertical="center", horizontal="right")
    for j in range(money_col + 1, ncols + 1):
        ws.cell(row, j).fill = PatternFill("solid", fgColor=AZUL)
    ws.row_dimensions[row].height = 24


def link(ws, cell_ref, url):
    c = ws[cell_ref]
    c.hyperlink = url
    c.font = Font(name="Inter", size=10, color=AZUL, underline="single")


# ---------------------------------------------------------------- constants
INSUMOS = [
    ("I-01", "Infraestructura digital", "Dominio .org.ar", 1, "dominio", 0, "NIC Argentina", "Inversión única", "https://nic.ar/", "Registrar a nombre de la precooperativa; confirmar arancel vigente."),
    ("I-02", "Infraestructura digital", "Hosting web (plan Hobby)", 12, "mes", 0, "Netlify", "Costo mensual", "https://www.netlify.com/pricing/", "Plan gratuito para proyectos personales y sin fines de lucro; verificar condiciones."),
    ("I-03", "Infraestructura digital", "Base de datos y autenticación (plan Free)", 12, "mes", 0, "Supabase", "Costo mensual", "https://supabase.com/pricing", "Plan free suficiente para el piloto; monitorear límites."),
    ("I-04", "Infraestructura digital", "Correo y Drive institucional", 12, "mes", 0, "Google for Nonprofits", "Costo mensual", "https://www.google.com/nonprofits/", "Requiere verificación de organización sin fines de lucro."),
    ("I-05", "Infraestructura digital", "Repositorio de código y despliegue", 1, "cuenta", 0, "GitHub", "Costo mensual", "https://github.com/", "Cuenta organización gratuita; historial y colaboración."),
    ("I-06", "Equipamiento", "Notebook reacondicionada para biblioteca", 2, "unidad", 450000, "Mercado Libre (reacondicionados)", "Inversión única", "https://www.mercadolibre.com.ar/jm/search?as_word=notebook%20reacondicionada", "Precio de referencia por unidad; buscar garantía y estado excelente."),
    ("I-07", "Equipamiento", "Lector de código de barras USB", 1, "unidad", 45000, "Mercado Libre", "Inversión única", "https://www.mercadolibre.com.ar/jm/search?as_word=lector%20codigo%20de%20barras%20usb", "Útil para acelerar préstamos; postergable a v1.1 si no hay presupuesto."),
    ("I-08", "Equipamiento", "Impresora térmica de etiquetas + rollos", 1, "kit", 120000, "Mercado Libre", "Inversión única", "https://www.mercadolibre.com.ar/jm/search?as_word=impresora%20termica%20etiquetas", "Para códigos de estante y etiquetas de ejemplares."),
    ("I-09", "Mobiliario", "Estantería metálica 5 niveles", 4, "unidad", 180000, "Easy / Blaisten", "Inversión única", "https://www.easy.com.ar/", "Comparar con https://www.blaisten.com.ar/ antes de comprar."),
    ("I-10", "Mobiliario", "Mesa de trabajo", 1, "unidad", 150000, "Blaisten", "Inversión única", "https://www.blaisten.com.ar/", "Se usa para registro y jornadas de donación."),
    ("I-11", "Mobiliario", "Silla", 2, "unidad", 90000, "Frávega / Easy", "Inversión única", "https://www.fravega.com/", "Precio de referencia por unidad."),
    ("I-12", "Papelería", "Papel, cartulinas, carpetas y fibrones", 1, "lote", 60000, "Librería local / Mercado Libre", "Inversión única", "https://www.mercadolibre.com.ar/jm/search?as_word=papeleria%20lote%20escolar", "Para carteleras, guías impresas y señalética."),
    ("I-13", "Difusión", "Impresión de afiches y folletos", 1, "lote", 70000, "Imprenta local / Mercado Libre", "Inversión única", "https://www.mercadolibre.com.ar/jm/search?as_word=impresion%20afiches", "Incluye QR de acceso al catálogo."),
    ("I-14", "Formación", "Refrigerio para jornadas de capacitación", 2, "jornada", 40000, "Comercio local", "Inversión única", "https://www.mercadolibre.com.ar/jm/search?as_word=refrigerio%20eventos", "Dos encuentros de una hora cada uno."),
    ("I-15", "Acervo", "Libros para catálogo inicial (100 ejemplares)", 100, "ejemplar", 0, "Campaña de donación", "Donación", "https://www.mercadolibre.com.ar/jm/search?as_word=libros%20usados%20lote", "Costo evitado estimado: $350.000 (100 x $3.500 de referencia)."),
    ("I-16", "Software", "Canva Pro (opcional)", 12, "mes", 9000, "Canva", "Costo mensual", "https://www.canva.com/", "Se puede usar la versión gratuita y reducir el costo a $0."),
    ("I-17", "Servicios", "Mantenimiento y soporte técnico", 12, "mes", 15000, "Profesional independiente (referido por la escuela)", "Costo mensual", "", "Sin link público: contacto institucional. Incluye actualizaciones y respaldo."),
    ("I-18", "Servicios", "Reposición y encuadernación de libros", 12, "mes", 18000, "Librería local", "Costo mensual", "https://www.mercadolibre.com.ar/jm/search?as_word=encuadernacion%20libros", "Se reinvierte el excedente en conservación del acervo."),
    ("I-19", "Servicios", "Difusión digital y materiales", 12, "mes", 10000, "Proveedores locales", "Costo mensual", "https://www.mercadolibre.com.ar/", "Afiches, historias y soportes de campaña."),
    ("I-20", "Servicios", "Imprevistos y reposiciones menores", 12, "mes", 20000, "Sin proveedor fijo", "Costo mensual", "", "Reserva para reposiciones y fallas de equipos."),
]

PROVEEDORES = [
    ("NIC Argentina", "Dominios .ar", "Registro online / WhatsApp institucional", "https://nic.ar/", "Arancel vigente a confirmar", "Registro oficial de dominios argentinos"),
    ("Netlify", "Hosting y despliegue", "Cuenta online", "https://www.netlify.com/pricing/", "Plan Hobby sin costo", "Verificar uso comercial/sin fines de lucro"),
    ("Supabase", "Base de datos y auth", "Cuenta online", "https://supabase.com/pricing", "Plan Free", "Monitorear límites de filas y ancho de banda"),
    ("Google for Nonprofits", "Correo, Drive, Meet", "Verificación de ONG", "https://www.google.com/nonprofits/", "Sin costo para organizaciones elegibles", "Trámite de verificación con documentación de la cooperativa"),
    ("GitHub", "Repositorio y CI", "Cuenta online", "https://github.com/", "Plan gratuito", "Usar cuenta de organización"),
    ("Mercado Libre", "Equipamiento y papelería", "Compra online", "https://www.mercadolibre.com.ar/", "Precios variables", "Comparar vendedores y pedir factura"),
    ("Easy", "Mobiliario", "Compra online / tienda", "https://www.easy.com.ar/", "Precios variables", "Retiro en tienda para ahorrar envío"),
    ("Blaisten", "Mobiliario", "Compra online / tienda", "https://www.blaisten.com.ar/", "Precios variables", "Comparar con Easy"),
    ("Frávega", "Tecnología y mobiliario", "Compra online / tienda", "https://www.fravega.com/", "Precios variables", "Consultar financiación y garantía"),
    ("Canva", "Diseño gráfico", "Cuenta online", "https://www.canva.com/", "Plan gratuito o Pro de referencia", "Pro opcional: $9.000/mes de referencia"),
]

# ---------------------------------------------------------------- 02 insumos
wb = Workbook()
ws = wb.active
ws.title = "Insumos y costos"
title(ws, "Planilla de insumos, costos y proveedores — LibroVivo",
      "Precios de referencia en ARS consultados el 30/11/2026. Verificar al momento de la compra.", 11)
header(ws, 4, ["ID", "Categoría", "Insumo / servicio", "Cant.", "Unidad",
               "Precio unit. ref. (ARS)", "Subtotal (ARS)", "Proveedor", "Tipo",
               "Link actualizado (30/11/2026)", "Observaciones"])
r = 5
for item in INSUMOS:
    id_, cat, name, qty, unit, price, prov, tipo, url, obs = item
    row_values(ws, r, [id_, cat, name, qty, unit, price, f"=D{r}*F{r}", prov, tipo, url or "Sin link público", obs],
               wrap=(2, 8, 9, 10), money_cols=(5, 6), center_cols=(3, 4))
    ws.cell(r, 6).number_format = MONEY
    ws.cell(r, 7).number_format = MONEY
    ws.cell(r, 7).font = Font(name="Inter", size=10, bold=True, color=AZUL)
    if url:
        link(ws, f"J{r}", url)
    r += 1
last = r - 1
total_row(ws, r + 1, "TOTAL INVERSIÓN ÚNICA", f'=SUMIF($I$5:$I${last},"Inversión única",$G$5:$G${last})', 11, 7)
total_row(ws, r + 2, "TOTAL COSTO MENSUAL", f'=SUMIF($I$5:$I${last},"Costo mensual",$G$5:$G${last})', 11, 7)
ws.cell(r + 4, 1, "Nota: I-15 es una donación (costo directo $0). Costo evitado estimado: $350.000.")
ws.cell(r + 4, 1).font = Font(name="Inter", size=9, italic=True, color=GRIS)
ws.freeze_panes = "A5"
ws.auto_filter.ref = f"A4:K{last}"
widths(ws, {"A": 8, "B": 20, "C": 38, "D": 8, "E": 11, "F": 18, "G": 18,
            "H": 30, "I": 16, "J": 52, "K": 52})

ws2 = wb.create_sheet("Proveedores")
title(ws2, "Proveedores y condiciones", "Links verificados el 30/11/2026.", 6)
header(ws2, 4, ["Proveedor", "Rubro", "Contacto / canal", "Link", "Condiciones", "Observaciones"])
for i, p in enumerate(PROVEEDORES, start=5):
    row_values(ws2, i, list(p), wrap=(1, 2, 4, 5))
    link(ws2, f"D{i}", p[3])
widths(ws2, {"A": 26, "B": 24, "C": 32, "D": 58, "E": 34, "F": 46})
ws2.freeze_panes = "A5"

ws3 = wb.create_sheet("Notas metodológicas")
title(ws3, "Notas metodológicas", "Cómo usar y actualizar esta planilla.", 2)
notes = [
    ("Fecha de consulta", "30 de noviembre de 2026."),
    ("Moneda", "Pesos argentinos (ARS). Importes redondeados de referencia."),
    ("Cómo actualizar", "Reemplazar el precio unitario en la columna F. El subtotal y los totales se recalculan solos."),
    ("Links", "Se verificó que los links responden el 30/11/2026. Los enlaces de Mercado Libre son búsquedas: el precio exacto depende del vendedor."),
    ("Servicios sin link público", "Mantenimiento e imprevistos se contratan por contacto institucional; no tienen link verificable."),
    ("Tipo", "Inversión única = pago inicial. Costo mensual = egreso operativo. Donación = sin costo directo."),
    ("Libros donados", "100 ejemplares a $0 directo. Costo evitado estimado $350.000 si se compraran a $3.500 c/u."),
    ("Proveedores alternativos", "Comparar siempre entre Marketplace, tienda física y donaciones antes de comprar."),
    ("Responsable de actualizar", "Tesorería, con revisión de la Coordinación General antes de cada compra."),
]
header(ws3, 4, ["Tema", "Detalle"])
for i, n in enumerate(notes, start=5):
    row_values(ws3, i, list(n), wrap=(1,))
widths(ws3, {"A": 30, "B": 105})
wb.save(BASE / "02_Insumos_Proveedores_Costos.xlsx")


# ---------------------------------------------------------------- 03 contabilidad
wb = Workbook()
ws = wb.active
ws.title = "Supuestos"
title(ws, "Supuestos del modelo económico — LibroVivo", "Organización sin fines de lucro: el excedente se reinvierte, no se distribuye.", 4)
header(ws, 4, ["Parámetro", "Valor", "Unidad", "Fuente / observación"])
SUPUESTOS = [
    ("Cuota solidaria mensual por socio/a", 2000, "ARS", "Aporte voluntario de socios"),
    ("Donaciones mensuales", 60000, "ARS", "Campañas y donantes"),
    ("Subsidio municipal (meses 1, 6 y 12)", 150000, "ARS", "Aporte del municipio"),
    ("Costo mensual: servicios digitales", 0, "ARS", "Netlify, Supabase, Google, GitHub, dominio"),
    ("Costo mensual: Canva (opcional)", 9000, "ARS", "Ver planilla de insumos I-16"),
    ("Costo mensual: mantenimiento", 15000, "ARS", "Ver planilla de insumos I-17"),
    ("Costo mensual: difusión", 10000, "ARS", "Ver planilla de insumos I-19"),
    ("Costo mensual: reposición de libros", 18000, "ARS", "Ver planilla de insumos I-18"),
    ("Costo mensual: imprevistos", 20000, "ARS", "Ver planilla de insumos I-20"),
    ("Inversión inicial total", 2325000, "ARS", "Suma de ítems de inversión única"),
    ("Financiación inicial", 2500000, "ARS", "Subsidio 1.500.000 + donaciones 800.000 + cooperativa 200.000"),
]
srow = {}
r = 5
for name, value, unit, src in SUPUESTOS:
    row_values(ws, r, [name, value, unit, src], wrap=(0, 3), money_cols=(1,))
    srow[name] = r
    r += 1
row_values(ws, r, ["Saldo inicial disponible", f"=B{srow['Financiación inicial']}-B{srow['Inversión inicial total']}", "ARS", "Financiación menos inversión"], wrap=(0, 3), money_cols=(1,))
srow["Saldo inicial disponible"] = r
r += 1
row_values(ws, r, ["Meses del ejercicio", 12, "meses", "Diciembre 2026 a noviembre 2027"], wrap=(0, 3))
srow["Meses del ejercicio"] = r
widths(ws, {"A": 42, "B": 18, "C": 12, "D": 72})
ws.freeze_panes = "A5"

ws = wb.create_sheet("Inversión inicial")
title(ws, "Inversión inicial y financiación", "Ítems de pago único; coincide con la planilla de insumos.", 4)
header(ws, 4, ["Ítem", "Cantidad", "Precio unit. (ARS)", "Subtotal (ARS)"])
items_inv = [
    ("Notebooks reacondicionadas", 2, 450000),
    ("Lector de código de barras", 1, 45000),
    ("Impresora térmica y etiquetas", 1, 120000),
    ("Estanterías metálicas", 4, 180000),
    ("Mesa de trabajo", 1, 150000),
    ("Sillas", 2, 90000),
    ("Papelería y señalética", 1, 60000),
    ("Afiches y folletos", 1, 70000),
    ("Refrigerio de capacitaciones", 2, 40000),
]
r = 5
for name, qty, price in items_inv:
    row_values(ws, r, [name, qty, price, f"=B{r}*C{r}"], money_cols=(2, 3), center_cols=(1,))
    r += 1
last_inv = r - 1
total_row(ws, r, "TOTAL INVERSIÓN INICIAL", f"=SUM(D5:D{last_inv})", 4, 4)
r += 2
header(ws, r, ["Fuente de financiación", "Importe (ARS)", "Estado", "Observación"])
fin = [
    ("Subsidio municipal", 1500000, "Confirmado", "Aporte para equipamiento"),
    ("Donaciones de campaña", 800000, "En gestión", "Campañas en redes y librerías"),
    ("Aporte de la precooperativa", 200000, "Confirmado", "Aporte de socios fundadores"),
]
for name, amount, state, obs in fin:
    row_values(ws, r + 1, [name, amount, state, obs], money_cols=(1,), wrap=(3,))
    r += 1
total_row(ws, r + 1, "TOTAL FINANCIACIÓN INICIAL", f"=SUM(B{last_inv+3}:B{r})", 4, 2)
widths(ws, {"A": 38, "B": 18, "C": 20, "D": 62})

ws = wb.create_sheet("Flujo de caja")
title(ws, "Flujo de caja proyectado — 12 meses", "Ingresos = cuotas + donaciones + subsidios. Egresos = operación digital y reposición.", 15)
header(ws, 4, ["Mes", "Socios/as", "Cuotas", "Donaciones", "Subsidio", "Total ingresos",
               "Servicios digitales", "Canva", "Mantenimiento", "Difusión", "Reposición libros",
               "Imprevistos", "Total egresos", "Resultado mensual", "Saldo acumulado"])
socios = [30 + 2 * i for i in range(11)] + [50]
for i, n in enumerate(socios):
    r = 5 + i
    mes = i + 1
    row_values(ws, r, [
        mes, n,
        f"=B{r}*Supuestos!$B${srow['Cuota solidaria mensual por socio/a']}",
        f"=Supuestos!$B${srow['Donaciones mensuales']}",
        f'=IF(OR(A{r}=1,A{r}=6,A{r}=12),Supuestos!$B${srow["Subsidio municipal (meses 1, 6 y 12)"]},0)',
        f"=SUM(C{r}:E{r})",
        f"=Supuestos!$B${srow['Costo mensual: servicios digitales']}",
        f"=Supuestos!$B${srow['Costo mensual: Canva (opcional)']}",
        f"=Supuestos!$B${srow['Costo mensual: mantenimiento']}",
        f"=Supuestos!$B${srow['Costo mensual: difusión']}",
        f"=Supuestos!$B${srow['Costo mensual: reposición de libros']}",
        f"=Supuestos!$B${srow['Costo mensual: imprevistos']}",
        f"=SUM(G{r}:L{r})",
        f"=F{r}-M{r}",
        (f"=Supuestos!$B${srow['Saldo inicial disponible']}+N{r}" if i == 0 else f"=O{r-1}+N{r}"),
    ], money_cols=tuple(range(2, 16)), center_cols=(0, 1))
ws.cell(17, 1, "TOTALES")
ws.cell(17, 1).font = Font(name="Poppins", size=10, bold=True, color=WHITE)
for col in range(2, 15):
    letter = get_column_letter(col)
    c = ws.cell(17, col, f"=SUM({letter}5:{letter}16)")
    c.number_format = MONEY
    c.font = Font(name="Poppins", size=10, bold=True, color=WHITE)
ws.cell(17, 15, "=O16").number_format = MONEY
ws.cell(17, 15).font = Font(name="Poppins", size=10, bold=True, color=WHITE)
for col in range(1, 16):
    ws.cell(17, col).fill = PatternFill("solid", fgColor=AZUL)
for rr in range(5, 18):
    ws.cell(rr, 14).font = Font(name="Inter", size=10, bold=True, color=AZUL)
ws.freeze_panes = "B5"
widths(ws, {"A": 8, "B": 11, "C": 14, "D": 15, "E": 14, "F": 18, "G": 18, "H": 12,
            "I": 16, "J": 12, "K": 18, "L": 14, "M": 16, "N": 18, "O": 19})

ws = wb.create_sheet("Indicadores")
title(ws, "Indicadores de viabilidad", "Métricas económicas y sociales del ejercicio proyectado.", 4)
header(ws, 4, ["Indicador", "Valor", "Unidad", "Interpretación"])
ind = [
    ("Ingresos operativos 12 meses", "='Flujo de caja'!F17", "ARS", "Cuotas + donaciones + subsidios"),
    ("Egresos operativos 12 meses", "='Flujo de caja'!M17", "ARS", "Costos mensuales totales"),
    ("Resultado del ejercicio", "='Flujo de caja'!N17", "ARS", "Excedente reinvertible"),
    ("Saldo inicial", f"=Supuestos!B{srow['Saldo inicial disponible']}", "ARS", "Financiación menos inversión"),
    ("Saldo final a 12 meses", "='Flujo de caja'!O16", "ARS", "Caja disponible para v1.1"),
    ("Cobertura de costos (mes 6, sin subsidio)", "=('Flujo de caja'!F10-'Flujo de caja'!E10)/'Flujo de caja'!M10", "%", "Cuotas + donaciones / egresos"),
    ("Cobertura con subsidio (mes 6)", "='Flujo de caja'!F10/'Flujo de caja'!M10", "%", "Incluye aporte municipal"),
    ("Punto de equilibrio en socios/as", f"='Flujo de caja'!M5/Supuestos!B{srow['Cuota solidaria mensual por socio/a']}", "socios", "Sin donaciones ni subsidios"),
    ("Escenario pesimista (donaciones -30%)", "=('Flujo de caja'!C10+'Flujo de caja'!D10*0.7)/'Flujo de caja'!M10", "%", "Sigue cubriendo los costos"),
    ("Cobertura de la inversión inicial", f"=Supuestos!B{srow['Financiación inicial']}/Supuestos!B{srow['Inversión inicial total']}", "%", "Financiación inicial / inversión inicial"),
    ("Socios/as al cierre", "='Flujo de caja'!B16", "socios", "Crecimiento mensual de 2 socios"),
    ("Préstamos mensuales estimados", 120, "operaciones", "Estimación del piloto escalado"),
]
r = 5
for name, formula, unit, interp in ind:
    row_values(ws, r, [name, formula, unit, interp], wrap=(0, 3))
    if unit == "%":
        ws.cell(r, 2).number_format = "0%"
    elif unit == "meses":
        ws.cell(r, 2).number_format = "0.0"
    else:
        ws.cell(r, 2).number_format = MONEY
    ws.cell(r, 2).font = Font(name="Poppins", size=10, bold=True, color=AZUL)
    r += 1
widths(ws, {"A": 42, "B": 20, "C": 14, "D": 66})

ws = wb.create_sheet("Gráficos")
title(ws, "Gráficos de viabilidad", "Datos tomados de las hojas Flujo de caja e Indicadores.", 12)
header(ws, 4, ["Composición de egresos mensuales", "Importe (ARS)"])
comp = [
    ("Canva (opcional)", f"=Supuestos!B{srow['Costo mensual: Canva (opcional)']}"),
    ("Mantenimiento", f"=Supuestos!B{srow['Costo mensual: mantenimiento']}"),
    ("Difusión", f"=Supuestos!B{srow['Costo mensual: difusión']}"),
    ("Reposición de libros", f"=Supuestos!B{srow['Costo mensual: reposición de libros']}"),
    ("Imprevistos", f"=Supuestos!B{srow['Costo mensual: imprevistos']}"),
]
for i, (name, f) in enumerate(comp, start=5):
    row_values(ws, i, [name, f], money_cols=(1,))
widths(ws, {"A": 28, "B": 18})

bar = BarChart()
bar.type = "col"
bar.style = 10
bar.title = "Ingresos vs. egresos por mes"
bar.y_axis.title = "ARS"
bar.x_axis.title = "Mes"
bar.height, bar.width = 9, 20
bar.add_data(Reference(wb["Flujo de caja"], min_col=6, min_row=4, max_row=16), titles_from_data=True)
bar.add_data(Reference(wb["Flujo de caja"], min_col=13, min_row=4, max_row=16), titles_from_data=True)
bar.set_categories(Reference(wb["Flujo de caja"], min_col=1, min_row=5, max_row=16))
ws.add_chart(bar, "D4")

line = LineChart()
line.title = "Evolución del saldo acumulado"
line.y_axis.title = "ARS"
line.x_axis.title = "Mes"
line.height, line.width = 9, 20
line.add_data(Reference(wb["Flujo de caja"], min_col=15, min_row=4, max_row=16), titles_from_data=True)
line.set_categories(Reference(wb["Flujo de caja"], min_col=1, min_row=5, max_row=16))
ws.add_chart(line, "D23")

pie = PieChart()
pie.title = "Composición del egreso mensual"
pie.height, pie.width = 9, 14
pie.add_data(Reference(ws, min_col=2, min_row=4, max_row=9), titles_from_data=True)
pie.set_categories(Reference(ws, min_col=1, min_row=5, max_row=9))
ws.add_chart(pie, "A13")
wb.save(BASE / "03_Contabilidad_Viabilidad.xlsx")


# ---------------------------------------------------------------- 04 responsables
wb = Workbook()
ws = wb.active
ws.title = "Organigrama"
title(ws, "Estructura administrativa — LibroVivo", "Precooperativa escolar sin fines de lucro.", 5)
header(ws, 4, ["Nivel", "Área / sector", "Rol", "Reporta a", "Integrantes"])
org = [
    ("1", "Asamblea de Socios", "Autoridad máxima", "—", "Todos/as los socios/as"),
    ("2", "Consejo Directivo", "Presidente/a", "Asamblea", "1 titular + 1 suplente"),
    ("2", "Consejo Directivo", "Secretario/a", "Asamblea", "1 titular + 1 suplente"),
    ("2", "Consejo Directivo", "Tesorero/a", "Asamblea", "1 titular + 1 suplente"),
    ("3", "Coordinación General", "Coordinador/a del proyecto", "Presidente/a", "1 titular + 1 suplente"),
    ("4", "Biblioteca y catálogo", "Bibliotecario/a", "Coordinación", "1 titular + 1 suplente"),
    ("4", "Tecnología", "Desarrollador/a full stack", "Coordinación", "1 titular + 1 suplente"),
    ("4", "Tecnología", "Referente de QA", "Coordinación", "1 titular"),
    ("4", "Diseño y comunicación", "Diseñador/a visual", "Coordinación", "1 titular"),
    ("4", "Diseño y comunicación", "Community manager", "Coordinación", "1 titular + 1 suplente"),
    ("4", "Formación", "Docente responsable", "Coordinación", "1 titular"),
    ("4", "Finanzas", "Tesorero/a", "Presidente/a", "1 titular + 1 suplente"),
    ("4", "Legal e institucional", "Asesor/a (rol rotativo)", "Consejo Directivo", "1 titular"),
]
for i, row in enumerate(org, start=5):
    row_values(ws, i, list(row), wrap=(1, 2, 4), center_cols=(0,))
widths(ws, {"A": 9, "B": 26, "C": 32, "D": 24, "E": 30})
ws.freeze_panes = "A5"

ws = wb.create_sheet("Responsables y tareas")
title(ws, "Responsables por sector y tareas", "Cada rol tiene suplente para evitar dependencia de una sola persona.", 9)
header(ws, 4, ["ID", "Sector", "Rol responsable", "Suplente", "Tareas principales",
               "Entregable", "Dedicación", "Semana ini.", "Semana fin"])
tasks = [
    ("R-01", "Dirección", "Presidente/a del Consejo", "Vicepresidente/a", "Aprobar alcance, representar a la cooperativa, firmar rendición", "Alcance aprobado y balance social", "4 h/semana", 1, 16),
    ("R-02", "Coordinación", "Coordinador/a General", "Secretario/a", "Cronograma, KPI, riesgos, actas de reunión", "Reporte quincenal", "8 h/semana", 1, 16),
    ("R-03", "Biblioteca", "Bibliotecario/a", "Docente de turno", "Alta de libros y usuarios, préstamos, devoluciones, vencidos", "Catálogo validado y piloto", "10 h/semana", 3, 14),
    ("R-04", "Tecnología", "Desarrollador/a full stack", "Referente de QA", "Funciones M1 a M10, seguridad, respaldos, despliegue", "MVP publicado", "20 h/semana", 3, 12),
    ("R-05", "Calidad", "Referente de QA", "Desarrollador/a", "Pruebas funcionales, de roles, de rendimiento y restauración", "Planilla de pruebas", "6 h/semana", 11, 13),
    ("R-06", "Diseño", "Diseñador/a visual", "Community manager", "Pantallas de personal, manual de marca, afiches", "Brand board y wireframes", "6 h/semana", 2, 10),
    ("R-07", "Comunicación", "Community manager", "Diseñador/a visual", "Reel, calendario editorial, captación de socios y donaciones", "Campaña y métricas", "6 h/semana", 10, 16),
    ("R-08", "Formación", "Docente responsable", "Bibliotecario/a", "Capacitación al personal y guía de uso", "Guía de una página", "4 h/semana", 12, 13),
    ("R-09", "Finanzas", "Tesorero/a", "Secretario/a", "Cuotas, donaciones, compras, flujo de caja y balance", "Balance mensual", "4 h/semana", 1, 16),
    ("R-10", "Legal", "Asesor/a institucional", "Presidente/a", "Dominio, privacidad de menores, consentimiento, permisos", "Protocolo de datos", "2 h/semana", 1, 6),
]
for i, t in enumerate(tasks, start=5):
    row_values(ws, i, list(t), wrap=(2, 3, 4, 5), center_cols=(7, 8))
widths(ws, {"A": 8, "B": 20, "C": 28, "D": 24, "E": 58, "F": 32, "G": 14, "H": 12, "I": 12})
ws.freeze_panes = "A5"

ws = wb.create_sheet("Matriz RACI")
title(ws, "Matriz RACI", "R = ejecuta · A = aprueba/responsable final · C = consultado · I = informado.", 8)
header(ws, 4, ["Tarea", "Asamblea", "Dirección", "Coordinación", "Biblioteca",
               "Tecnología", "Finanzas", "Comunicación"])
raci = [
    ("Aprobar alcance y presupuesto", "A", "R", "C", "C", "I", "C", "I"),
    ("Diseñar pantallas de personal", "I", "I", "A", "C", "R", "I", "C"),
    ("Configurar infraestructura", "I", "I", "A", "I", "R", "C", "I"),
    ("Desarrollar MVP M1–M10", "I", "I", "A", "C", "R", "I", "I"),
    ("Cargar catálogo y usuarios", "I", "I", "C", "R/A", "C", "I", "I"),
    ("Probar y capacitar", "I", "I", "A", "R", "R", "I", "C"),
    ("Ejecutar piloto y medir KPI", "I", "C", "A", "R", "C", "I", "I"),
    ("Campaña y captación de socios", "I", "A", "C", "C", "I", "I", "R"),
    ("Compras y control de caja", "I", "A", "I", "I", "I", "R", "I"),
    ("Rendición de cuentas en asamblea", "A", "R", "C", "C", "I", "R", "C"),
]
colors = {"R": TEAL, "A": NAVY, "C": ARENA, "I": CELESTE, "R/A": TEAL}
for i, row in enumerate(raci, start=5):
    row_values(ws, i, list(row), wrap=(0,), center_cols=tuple(range(1, 8)))
    for j in range(2, 9):
        c = ws.cell(i, j)
        key = str(c.value)
        c.fill = PatternFill("solid", fgColor=colors.get(key, WHITE))
        c.font = Font(name="Poppins", size=10, bold=True,
                      color=WHITE if key in ("R", "A", "R/A") else NAVY)
widths(ws, {"A": 40, "B": 13, "C": 13, "D": 16, "E": 14, "F": 14, "G": 13, "H": 16})
ws.freeze_panes = "B5"
wb.save(BASE / "04_Estructura_Responsables.xlsx")


# ---------------------------------------------------------------- 05 Gantt
wb = Workbook()
ws = wb.active
ws.title = "Gantt"
title(ws, "Calendario y Diagrama de Gantt — LibroVivo",
      "16 semanas del 01/12/2026 al 28/03/2027 · verde = tarea activa.", 22)
header(ws, 4, ["ID", "Tarea / fase", "Responsable", "Inicio", "Fin"] +
       [f"S{i}\n{(date(2026,12,1)+timedelta(days=7*(i-1))).strftime('%d/%m')}" for i in range(1, 17)] +
       ["Entregable / hito"])
gantt = [
    ("G-01", "Validación del diagnóstico y alcance con la bibliotecaria", "Coordinación", 1, 2, "Documento de alcance firmado"),
    ("G-02", "Identidad visual: paleta, tipografías y brand board", "Diseño", 2, 4, "Manual de marca"),
    ("G-03", "Diseño de tres pantallas críticas (panel, libro, usuario)", "Diseño + Tecnología", 3, 5, "Wireframes de personal"),
    ("G-04", "Infraestructura, dominio, despliegue y respaldo", "Tecnología", 3, 6, "Entorno listo y restauración probada"),
    ("G-05", "M1: login y roles", "Tecnología", 5, 7, "Acceso por roles"),
    ("G-06", "M2–M3: catálogo, búsqueda y ficha", "Tecnología", 6, 8, "Catálogo consultable"),
    ("G-07", "M4–M5: libros, usuarios e importación CSV", "Tecnología", 7, 9, "Altas y CSV validado"),
    ("G-08", "M6–M7: préstamos y devoluciones", "Tecnología", 8, 10, "Ciclo de circulación completo"),
    ("G-09", "M8–M10: mis préstamos, panel y reporte", "Tecnología", 10, 11, "**MVP terminado (hito S11)**"),
    ("G-10", "Carga de 500 libros y 80 usuarios", "Biblioteca", 9, 11, "Catálogo validado"),
    ("G-11", "Pruebas funcionales, seguridad y rendimiento", "QA", 11, 12, "Sin errores críticos"),
    ("G-12", "Capacitación y guía de uso de una página", "Formación", 12, 13, "Personal formado"),
    ("G-13", "Campaña de difusión, reel y captación de socios", "Comunicación", 10, 14, "500 seguidores y 40 socios"),
    ("G-14", "Piloto en 2 cursos (2 semanas)", "Biblioteca + Coordinación", 13, 14, "Datos reales del piloto"),
    ("G-15", "Medición de KPI y ajustes", "Coordinación", 15, 15, "Informe de indicadores"),
    ("G-16", "Asamblea y rendición de cuentas", "Consejo Directivo", 16, 16, "Balance social aprobado"),
]
r = 5
for gid, task, owner, ini, fin, ent in gantt:
    row_values(ws, r, [gid, task, owner, ini, fin] + [""] * 16 + [ent.replace("**", "")],
               wrap=(1, 2, 16), center_cols=(0, 3, 4))
    for col in range(6, 22):
        ws.cell(r, col).border = BORDER
        ws.cell(r, col).alignment = Alignment(horizontal="center", vertical="center")
    r += 1
last_g = r - 1
green_fill = PatternFill("solid", fgColor=TEAL)
mustard_fill = PatternFill("solid", fgColor=ARENA)
ws.conditional_formatting.add(
    f"F5:U{last_g}",
    FormulaRule(formula=['AND(F$4>=$D5,F$4<=$E5)'], fill=green_fill),
)
ws.conditional_formatting.add(
    f"F5:U{last_g}",
    FormulaRule(formula=['AND(F$4=$E5,$E5>0)'], fill=mustard_fill),
)
for rr in range(5, last_g + 1):
    ws.cell(rr, 2).font = Font(name="Poppins", size=10, bold=True, color=NAVY)
widths(ws, {"A": 8, "B": 52, "C": 26, "D": 9, "E": 9, **{get_column_letter(i): 7 for i in range(6, 22)}, "V": 40})
ws.freeze_panes = "F5"

ws = wb.create_sheet("Hitos")
title(ws, "Hitos del proyecto", "Control de hitos para la asamblea.", 5)
header(ws, 4, ["Hito", "Semana", "Fecha estimada", "Responsable", "Criterio de aceptación"])
hitos = [
    ("Alcance firmado", 2, date(2026, 12, 14), "Coordinación", "Bibliotecaria confirma el MVP"),
    ("Diseño cerrado", 5, date(2027, 1, 4), "Diseño", "Tres pantallas de personal aprobadas"),
    ("MVP terminado", 11, date(2027, 2, 15), "Tecnología", "Checklist de la Etapa 6 completo"),
    ("Inicio del piloto", 13, date(2027, 3, 1), "Biblioteca", "Capacitación realizada y guía entregada"),
    ("Cierre del piloto", 14, date(2027, 3, 8), "Coordinación", "20 préstamos y 20 devoluciones sin errores"),
    ("Rendición de cuentas", 16, date(2027, 3, 22), "Consejo Directivo", "Balance social y económico aprobado"),
]
for i, h in enumerate(hitos, start=5):
    row_values(ws, i, list(h), wrap=(0, 4), center_cols=(1,))
    ws.cell(i, 3).number_format = "dd/mm/yyyy"
widths(ws, {"A": 26, "B": 10, "C": 18, "D": 24, "E": 62})

ws = wb.create_sheet("Leyenda")
title(ws, "Leyenda y supuestos del calendario", "Cómo leer el diagrama de Gantt.", 2)
header(ws, 4, ["Elemento", "Significado"])
leyenda = [
    ("Verde", "Semana en la que la tarea está activa"),
    ("Mostaza", "Semana de cierre / hito de la tarea"),
    ("S1", "Semana del 01/12/2026 al 07/12/2026"),
    ("S16", "Semana del 22/03/2027 al 28/03/2027"),
    ("Piloto", "Semanas 13 y 14: préstamos reales en paralelo con el registro en papel como control"),
    ("Criterio de avance", "Si se cumplen al menos 4 de 5 indicadores del piloto, se escala al catálogo completo"),
    ("Replanificación", "Toda modificación de fechas debe aprobarse por escrito en la coordinación"),
]
for i, l in enumerate(leyenda, start=5):
    row_values(ws, i, list(l), wrap=(0, 1))
widths(ws, {"A": 24, "B": 100})
wb.save(BASE / "05_Calendario_Gantt.xlsx")


# ---------------------------------------------------------------- MD -> DOCX
def shade(cell, color):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:fill"), color)
    tcPr.append(shd)


def add_runs(par, text):
    tokens = re.split(r"(\*\*.*?\*\*|\[[^\]]+\]\([^)]+\)|`[^`]+`)", text)
    for t in tokens:
        if not t:
            continue
        if t.startswith("**") and t.endswith("**"):
            run = par.add_run(t[2:-2])
            run.bold = True
        elif t.startswith("["):
            m = re.match(r"\[([^\]]+)\]\(([^)]+)\)", t)
            run = par.add_run(m.group(1) if m else t)
            run.font.color.rgb = RGBColor(5, 99, 193)
            run.underline = True
        elif t.startswith("`") and t.endswith("`"):
            run = par.add_run(t[1:-1])
            run.font.name = "Consolas"
        else:
            par.add_run(t)


def md_to_docx(md_path, out_path):
    lines = md_path.read_text(encoding="utf-8").splitlines()
    doc = Document()
    sec = doc.sections[0]
    sec.top_margin = Cm(2)
    sec.bottom_margin = Cm(2)
    sec.left_margin = Cm(2.2)
    sec.right_margin = Cm(2.2)
    normal = doc.styles["Normal"]
    normal.font.name = "Inter"
    normal.font.size = Pt(10.5)
    for lvl, color in ((1, NAVY), (2, AZUL), (3, NAVY)):
        st = doc.styles[f"Heading {lvl}"]
        st.font.name = "Poppins"
        st.font.color.rgb = RGBColor.from_string(color)
        st.font.size = Pt({1: 20, 2: 14, 3: 12}[lvl])

    i = 0
    in_code = False
    code_lines = []
    while i < len(lines):
        line = lines[i].rstrip()
        if line.startswith("```"):
            if in_code:
                p = doc.add_paragraph()
                p.style = doc.styles["Normal"]
                run = p.add_run("\n".join(code_lines))
                run.font.name = "Consolas"
                run.font.size = Pt(8.5)
                in_code = False
                code_lines = []
            else:
                in_code = True
            i += 1
            continue
        if in_code:
            code_lines.append(line)
            i += 1
            continue
        if not line.strip() or line.strip() == "---":
            i += 1
            continue
        if line.startswith("# "):
            doc.add_heading(line[2:].strip(), level=1)
        elif line.startswith("## "):
            doc.add_heading(line[3:].strip(), level=2)
        elif line.startswith("### "):
            doc.add_heading(line[4:].strip(), level=3)
        elif line.startswith("> "):
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Cm(0.6)
            add_runs(p, line[2:].strip())
            for run in p.runs:
                run.italic = True
                run.font.color.rgb = RGBColor.from_string(GRIS)
        elif line.startswith("|") and i + 1 < len(lines) and re.match(r"^\|[\s:|-]+\|$", lines[i + 1].strip()):
            rows = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                raw = lines[i].strip()
                if not re.match(r"^\|[\s:|-]+\|$", raw):
                    rows.append([c.strip() for c in raw.strip("|").split("|")])
                i += 1
            ncols = max(len(r) for r in rows)
            table = doc.add_table(rows=1, cols=ncols)
            table.style = "Table Grid"
            hdr = table.rows[0].cells
            for j in range(ncols):
                hdr[j].text = ""
                p = hdr[j].paragraphs[0]
                add_runs(p, rows[0][j] if j < len(rows[0]) else "")
                for run in p.runs:
                    run.bold = True
                    run.font.color.rgb = RGBColor.from_string(WHITE)
                    run.font.size = Pt(9)
                shade(hdr[j], NAVY)
            for data in rows[1:]:
                cells = table.add_row().cells
                for j in range(ncols):
                    cells[j].text = ""
                    p = cells[j].paragraphs[0]
                    add_runs(p, data[j] if j < len(data) else "")
                    for run in p.runs:
                        run.font.size = Pt(8.5)
            doc.add_paragraph()
            continue
        elif line.startswith("- "):
            p = doc.add_paragraph(style="List Bullet")
            add_runs(p, line[2:].strip())
        elif re.match(r"^\d+\.\s", line):
            p = doc.add_paragraph(style="List Number")
            add_runs(p, re.sub(r"^\d+\.\s", "", line))
        else:
            p = doc.add_paragraph()
            add_runs(p, line.strip())
        i += 1
    doc.save(out_path)


md_to_docx(BASE / "01_Plan_de_emprendimiento.md", BASE / "01_Plan_de_emprendimiento.docx")

print("Archivos generados en:", BASE)
for f in sorted(BASE.glob("*")):
    print(" -", f.name)
