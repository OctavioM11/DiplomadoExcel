import csv
import os
import random
import datetime as dt
import unicodedata
from collections import defaultdict, OrderedDict

import xlsxwriter
from xlsxwriter.utility import xl_col_to_name

random.seed(20251111)

EXCEL_EPOCH = dt.date(1899, 12, 30)


def excel_date(d):
    return (d - EXCEL_EPOCH).days


ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DATA_DIR = os.path.join(ROOT, "datos")
OUT_XLSX = os.path.join(ROOT, "Tienda de ropa (en desarrollo).xlsx")

# ---------------------------------------------------------------------------
# Catálogos
# ---------------------------------------------------------------------------

CATEGORIAS = ["Playeras", "Blusas", "Pantalones", "Vestidos", "Abrigos", "Accesorios"]
GENEROS = ["Dama", "Caballero", "Unisex", "Niño", "Niña"]
MARCAS = ["Básica", "Urbana", "Elegante", "Infantil"]
COLORES = ["Negro", "Blanco", "Azul", "Rosa", "Beige", "Verde", "Rojo"]

CAT_ID = {cat: f"C{i + 1:02d}" for i, cat in enumerate(CATEGORIAS)}
GEN_ID = {gen: f"G{i + 1:02d}" for i, gen in enumerate(GENEROS)}


def slug(text):
    text = unicodedata.normalize("NFKD", text).encode("ascii", "ignore").decode("ascii")
    return text.replace(" ", "_")


def unique(values):
    seen = set()
    result = []
    for value in values:
        if value not in seen:
            seen.add(value)
            result.append(value)
    return result

TALLAS = [
    ("XS", 1), ("S", 2), ("M", 3), ("L", 4), ("XL", 5), ("XXL", 6),
    ("28", 7), ("30", 8), ("32", 9), ("34", 10), ("36", 11), ("38", 12),
    ("2", 13), ("4", 14), ("6", 15), ("8", 16), ("10", 17),
]
TALLA_ORDEN = dict(TALLAS)

TIPOS_CLIENTE = [
    ("TC01", "Público general", 0.00),
    ("TC02", "Frecuente", 0.05),
    ("TC03", "Mayoreo", 0.10),
]

METODOS_PAGO = [
    ("MP01", "Efectivo"),
    ("MP02", "Tarjeta"),
    ("MP03", "Transferencia"),
]

VENDEDORES = [
    ("V01", "Laura Gómez", "Matutino", dt.date(2022, 3, 15)),
    ("V02", "Carlos Ruiz", "Vespertino", dt.date(2021, 8, 9)),
    ("V03", "Ana Torres", "Matutino", dt.date(2023, 1, 23)),
    ("V04", "Miguel Santos", "Mixto", dt.date(2022, 11, 7)),
    ("V05", "Sofía Herrera", "Vespertino", dt.date(2024, 2, 19)),
    ("V06", "Jorge Méndez", "Mixto", dt.date(2020, 6, 1)),
]

NOMBRES = [
    "María", "José", "Ana", "Luis", "Sofía", "Carlos", "Fernanda", "Miguel",
    "Daniela", "Jorge", "Paola", "Ricardo", "Valeria", "Diego", "Camila",
    "Andrés", "Gabriela", "Emilio", "Regina", "Javier", "Natalia", "Raúl",
    "Ximena", "Héctor", "Alejandra", "Óscar", "Mariana", "Pablo", "Lucía",
    "Sergio",
]
APELLIDOS = [
    "Hernández", "Martínez", "García", "López", "Pérez", "Sánchez",
    "Ramírez", "Cruz", "Flores", "Gómez", "Díaz", "Reyes", "Morales",
    "Jiménez", "Torres", "Ruiz", "Mendoza", "Vargas", "Castillo", "Romero",
]

# 20 estilos. Cada uno genera 4 SKU.
ESTILOS = [
    ("Playera básica cuello redondo", "Playeras", "Unisex", "Básica", 80, 199, ["S", "M", "L", "XL"], ["Negro", "Blanco"]),
    ("Playera estampada", "Playeras", "Unisex", "Urbana", 95, 249, ["S", "M", "L", "XL"], ["Azul", "Rosa"]),
    ("Blusa manga larga", "Blusas", "Dama", "Urbana", 120, 299, ["S", "M", "L", "XL"], ["Rosa", "Blanco"]),
    ("Blusa campesina", "Blusas", "Dama", "Básica", 110, 279, ["S", "M", "L", "XL"], ["Beige", "Verde"]),
    ("Pantalón recto", "Pantalones", "Caballero", "Urbana", 250, 499, ["30", "32", "34", "36"], ["Azul", "Negro"]),
    ("Pantalón mezclilla", "Pantalones", "Caballero", "Básica", 280, 549, ["30", "32", "34", "36"], ["Azul"]),
    ("Vestido casual", "Vestidos", "Dama", "Elegante", 300, 699, ["S", "M", "L", "XL"], ["Beige", "Rosa"]),
    ("Vestido de fiesta", "Vestidos", "Dama", "Elegante", 450, 999, ["S", "M", "L", "XL"], ["Negro", "Rojo"]),
    ("Abrigo largo", "Abrigos", "Dama", "Elegante", 550, 1199, ["S", "M", "L", "XL"], ["Negro", "Beige"]),
    ("Chamarra deportiva", "Abrigos", "Unisex", "Urbana", 400, 899, ["S", "M", "L", "XL"], ["Azul", "Negro"]),
    ("Sudadera con capucha", "Abrigos", "Unisex", "Urbana", 220, 499, ["S", "M", "L", "XL"], ["Verde", "Negro"]),
    ("Camisa de vestir", "Playeras", "Caballero", "Elegante", 180, 399, ["S", "M", "L", "XL"], ["Blanco", "Azul"]),
    ("Polo", "Playeras", "Caballero", "Básica", 150, 349, ["S", "M", "L", "XL"], ["Negro", "Blanco"]),
    ("Short deportivo", "Pantalones", "Unisex", "Urbana", 120, 279, ["30", "32", "34", "36"], ["Negro", "Azul"]),
    ("Leggings", "Pantalones", "Dama", "Básica", 100, 249, ["S", "M", "L", "XL"], ["Negro", "Rosa"]),
    ("Bufanda", "Accesorios", "Unisex", "Elegante", 60, 149, ["M"], ["Beige", "Rojo", "Negro", "Verde"]),
    ("Gorra", "Accesorios", "Unisex", "Urbana", 50, 129, ["M"], ["Negro", "Azul", "Blanco", "Rojo"]),
    ("Cinturón", "Accesorios", "Caballero", "Elegante", 80, 199, ["M"], ["Negro", "Beige", "Azul", "Rojo"]),
    ("Conjunto infantil", "Playeras", "Niño", "Infantil", 90, 199, ["4", "6", "8", "10"], ["Azul", "Verde"]),
    ("Vestido infantil", "Vestidos", "Niña", "Infantil", 150, 349, ["4", "6", "8", "10"], ["Rosa", "Blanco"]),
]


def make_combos(sizes, colors):
    if len(sizes) >= 4:
        return [
            (sizes[0], colors[0]),
            (sizes[1], colors[0]),
            (sizes[2], colors[0]),
            (sizes[3], colors[1 % len(colors)]),
        ]
    if len(sizes) == 1:
        return [(sizes[0], colors[i % len(colors)]) for i in range(4)]
    if len(sizes) == 2:
        return [
            (sizes[0], colors[0]),
            (sizes[0], colors[1 % len(colors)]),
            (sizes[1], colors[0]),
            (sizes[1], colors[1 % len(colors)]),
        ]
    return [
        (sizes[0], colors[0]),
        (sizes[1], colors[0]),
        (sizes[2], colors[0]),
        (sizes[0], colors[1 % len(colors)]),
    ]


productos = []
pid = 1
for nombre, categoria, genero, marca, costo, precio, sizes, colors in ESTILOS:
    for talla, color in make_combos(sizes, colors):
        productos.append({
            "IDProducto": f"P{pid:04d}",
            "NombreProducto": nombre,
            "IDCategoria": CAT_ID[categoria],
            "IDGenero": GEN_ID[genero],
            "Categoria": categoria,
            "Genero": genero,
            "Talla": talla,
            "OrdenTalla": TALLA_ORDEN[talla],
            "Color": color,
            "Marca": marca,
            "PrecioCosto": costo,
            "PrecioVenta": precio,
            "Activo": "Sí",
        })
        pid += 1

assert len(productos) == 80, len(productos)

# Clientes
clientes = [{
    "IDCliente": "C000",
    "NombreCompleto": "Público general",
    "TipoCliente": "Público general",
    "Genero": "No especificado",
    "Municipio": "",
    "Estado": "",
    "FechaAlta": dt.date(2025, 1, 1),
    "Activo": "Sí",
}]
used_names = {"Público general"}
for i in range(1, 61):
    while True:
        nombre = random.choice(NOMBRES)
        ap1 = random.choice(APELLIDOS)
        ap2 = random.choice(APELLIDOS)
        full = f"{nombre} {ap1} {ap2}"
        if full not in used_names:
            used_names.add(full)
            break
    tipo = random.choices(
        ["Público general", "Frecuente", "Mayoreo"],
        weights=[0.60, 0.30, 0.10],
    )[0]
    genero = random.choices(
        ["Dama", "Caballero", "No especificado"],
        weights=[0.52, 0.45, 0.03],
    )[0]
    clientes.append({
        "IDCliente": f"C{i:03d}",
        "NombreCompleto": full,
        "TipoCliente": tipo,
        "Genero": genero,
        "Municipio": random.choice(["Texcoco", "Chiconcuac", "Chiautla", "Atenco"]),
        "Estado": "México",
        "FechaAlta": dt.date(2023, 1, 1) + dt.timedelta(days=random.randint(0, 790)),
        "Activo": "Sí",
    })

# Calendario 2025
MESES = [
    "enero", "febrero", "marzo", "abril", "mayo", "junio",
    "julio", "agosto", "septiembre", "octubre", "noviembre", "diciembre",
]
DIAS = ["lunes", "martes", "miércoles", "jueves", "viernes", "sábado", "domingo"]
calendario = []
for i in range(365):
    d = dt.date(2025, 1, 1) + dt.timedelta(days=i)
    calendario.append({
        "Fecha": d,
        "Anio": d.year,
        "Mes": d.month,
        "NombreMes": MESES[d.month - 1],
        "Trimestre": (d.month - 1) // 3 + 1,
        "DiaSemana": d.isoweekday(),
        "NombreDia": DIAS[d.weekday()],
        "Semana": d.isocalendar()[1],
        "EsFinSemana": "Sí" if d.weekday() >= 5 else "No",
    })

# ---------------------------------------------------------------------------
# Ventas simuladas: 1,200 tickets, 3,000 líneas
# ---------------------------------------------------------------------------

MONTH_WEIGHTS = {
    1: 0.06, 2: 0.06, 3: 0.07, 4: 0.07, 5: 0.08, 6: 0.07,
    7: 0.08, 8: 0.08, 9: 0.08, 10: 0.09, 11: 0.12, 12: 0.14,
}
WEEKDAY_WEIGHTS = {1: 0.8, 2: 0.8, 3: 0.9, 4: 0.9, 5: 1.2, 6: 1.5, 7: 1.1}

date_weights = []
for d in [dt.date(2025, 1, 1) + dt.timedelta(days=i) for i in range(365)]:
    date_weights.append(MONTH_WEIGHTS[d.month] * WEEKDAY_WEIGHTS[d.isoweekday()])

ticket_dates = random.choices(
    [dt.date(2025, 1, 1) + dt.timedelta(days=i) for i in range(365)],
    weights=date_weights,
    k=1200,
)
ticket_dates.sort()

line_counts = [1] * 1200
for _ in range(1800):
    idx = random.randrange(1200)
    while line_counts[idx] >= 5:
        idx = random.randrange(1200)
    line_counts[idx] += 1
assert sum(line_counts) == 3000

client_weights = []
for c in clientes:
    if c["IDCliente"] == "C000":
        client_weights.append(0.55)
    else:
        client_weights.append(0.45 / 60)

vendor_weights = [0.25, 0.20, 0.18, 0.15, 0.12, 0.10]
payment_weights = [0.50, 0.35, 0.15]

ventas = []
for t in range(1200):
    ticket_id = 1001 + t
    fecha = ticket_dates[t]
    cliente = random.choices(clientes, weights=client_weights)[0]
    vendedor = random.choices(VENDEDORES, weights=vendor_weights)[0]
    metodo = random.choices(METODOS_PAGO, weights=payment_weights)[0]
    seleccion = random.sample(productos, line_counts[t])
    for prod in seleccion:
        qty = random.choices([1, 2, 3, 4], weights=[0.70, 0.20, 0.08, 0.02])[0]
        desc = {"Público general": 0.00, "Frecuente": 0.05, "Mayoreo": 0.10}[cliente["TipoCliente"]]
        if random.random() < 0.05:
            desc = min(0.15, desc + 0.05)
        precio = prod["PrecioVenta"]
        costo = prod["PrecioCosto"]
        importe = round(qty * precio * (1 - desc), 2)
        ventas.append({
            "IDVenta": ticket_id,
            "Fecha": fecha,
            "IDCliente": cliente["IDCliente"],
            "IDVendedor": vendedor[0],
            "IDMetodoPago": metodo[0],
            "IDProducto": prod["IDProducto"],
            "Cantidad": qty,
            "PrecioUnitario": precio,
            "Descuento": desc,
            "Importe": importe,
            "CostoUnitario": costo,
        })

ventas.sort(key=lambda r: (r["Fecha"], r["IDVenta"], r["IDProducto"]))
assert len(ventas) == 3000
assert len({r["IDVenta"] for r in ventas}) == 1200

# ---------------------------------------------------------------------------
# Cálculos y resúmenes
# ---------------------------------------------------------------------------

producto_por_id = {p["IDProducto"]: p for p in productos}
cliente_por_id = {c["IDCliente"]: c for c in clientes}
vendedor_por_id = {v[0]: v for v in VENDEDORES}
metodo_por_id = {m[0]: m for m in METODOS_PAGO}

calculos = []
seen_tickets = set()
for r in ventas:
    prod = producto_por_id[r["IDProducto"]]
    cli = cliente_por_id[r["IDCliente"]]
    ven = vendedor_por_id[r["IDVendedor"]]
    met = metodo_por_id[r["IDMetodoPago"]]
    costo_total = round(r["Cantidad"] * r["CostoUnitario"], 2)
    utilidad = round(r["Importe"] - costo_total, 2)
    margen = utilidad / r["Importe"] if r["Importe"] else 0
    d = r["Fecha"]
    es_primera = 1 if r["IDVenta"] not in seen_tickets else 0
    seen_tickets.add(r["IDVenta"])
    calculos.append({
        **r,
        "NombreCliente": cli["NombreCompleto"],
        "TipoCliente": cli["TipoCliente"],
        "NombreVendedor": ven[1],
        "NombreMetodo": met[1],
        "NombreProducto": prod["NombreProducto"],
        "Categoria": prod["Categoria"],
        "Genero": prod["Genero"],
        "Talla": prod["Talla"],
        "Color": prod["Color"],
        "Marca": prod["Marca"],
        "CostoTotal": costo_total,
        "Utilidad": utilidad,
        "Margen": margen,
        "Mes": d.month,
        "NombreMes": MESES[d.month - 1],
        "DiaSemana": d.isoweekday(),
        "NombreDia": DIAS[d.weekday()],
        "EsPrimeraLinea": es_primera,
    })

total_ventas = round(sum(r["Importe"] for r in calculos), 2)
total_tickets = len({r["IDVenta"] for r in calculos})
total_utilidad = round(sum(r["Utilidad"] for r in calculos), 2)
total_unidades = sum(r["Cantidad"] for r in calculos)
ticket_promedio = total_ventas / total_tickets if total_tickets else 0
margen_total = total_utilidad / total_ventas if total_ventas else 0

monthly = defaultdict(lambda: {"ventas": 0.0, "utilidad": 0.0, "tickets": set(), "unidades": 0})
category = defaultdict(lambda: {"ventas": 0.0, "utilidad": 0.0, "unidades": 0, "lineas": 0})
vendor = defaultdict(lambda: {"ventas": 0.0, "tickets": set()})
payment = defaultdict(float)
product_sales = defaultdict(float)
for r in calculos:
    m = r["Mes"]
    monthly[m]["ventas"] += r["Importe"]
    monthly[m]["utilidad"] += r["Utilidad"]
    monthly[m]["tickets"].add(r["IDVenta"])
    monthly[m]["unidades"] += r["Cantidad"]
    c = r["Categoria"]
    category[c]["ventas"] += r["Importe"]
    category[c]["utilidad"] += r["Utilidad"]
    category[c]["unidades"] += r["Cantidad"]
    category[c]["lineas"] += 1
    v = r["NombreVendedor"]
    vendor[v]["ventas"] += r["Importe"]
    vendor[v]["tickets"].add(r["IDVenta"])
    payment[r["NombreMetodo"]] += r["Importe"]
    product_sales[r["NombreProducto"]] += r["Importe"]

top_products = sorted(product_sales.items(), key=lambda kv: kv[1], reverse=True)[:10]


def write_csv(filename, headers, rows):
    with open(os.path.join(DATA_DIR, filename), "w", encoding="utf-8-sig", newline="") as f:
        writer = csv.writer(f)
        writer.writerow(headers)
        writer.writerows(rows)


os.makedirs(DATA_DIR, exist_ok=True)

clientes_h = ["IDCliente", "NombreCompleto", "TipoCliente", "Genero", "Municipio", "Estado", "FechaAlta", "Activo"]
vendedores_h = ["IDVendedor", "NombreVendedor", "Turno", "FechaIngreso", "Activo"]
metodospago_h = ["IDMetodoPago", "NombreMetodo", "Activo"]
calendario_h = ["Fecha", "Anio", "Mes", "NombreMes", "Trimestre", "DiaSemana", "NombreDia", "Semana", "EsFinSemana"]
categorias_h = ["IDCategoria", "Categoria"]
generos_h = ["IDGenero", "Genero"]
productos_h = ["IDProducto", "NombreProducto", "IDCategoria", "IDGenero", "Talla", "OrdenTalla", "Color", "Marca", "PrecioCosto", "PrecioVenta", "Activo"]
ventas_h = ["IDVenta", "Fecha", "IDCliente", "IDVendedor", "IDMetodoPago", "IDProducto", "Cantidad", "PrecioUnitario", "Descuento", "Importe", "CostoUnitario", "NombreProducto", "Categoria", "NombreVendedor", "Mes"]

write_csv("clientes.csv", clientes_h, [[c[h] for h in clientes_h] for c in clientes])
write_csv("vendedores.csv", vendedores_h, [[v[0], v[1], v[2], v[3], "Sí"] for v in VENDEDORES])
write_csv("metodospago.csv", metodospago_h, [[m[0], m[1], "Sí"] for m in METODOS_PAGO])
write_csv("calendario.csv", calendario_h, [[c[h] for h in calendario_h] for c in calendario])
write_csv("categorias.csv", categorias_h, [[CAT_ID[c], c] for c in CATEGORIAS])
write_csv("generos.csv", generos_h, [[GEN_ID[g], g] for g in GENEROS])
write_csv("productos.csv", productos_h, [[p[h] for h in productos_h] for p in productos])
write_csv("ventas.csv", ventas_h, [[c[h] for h in ventas_h] for c in calculos])

# ---------------------------------------------------------------------------
# Libro
# ---------------------------------------------------------------------------

workbook = xlsxwriter.Workbook(OUT_XLSX, {"strings_to_numbers": False})
workbook.set_properties({
    "title": "Mi Tienda de Ropa — Desarrollo compatible",
    "subject": "Proyecto integrador de Excel Avanzado",
    "author": "Big Pickle",
    "company": "Curso de Excel Avanzado",
    "comments": "Datos simulados para el curso. No usar para operación real.",
})

# Formatos
F_TITLE = workbook.add_format({"bold": True, "font_size": 22, "font_color": "#FFFFFF", "bg_color": "#1F3864", "align": "center", "valign": "vcenter"})
F_SUBTITLE = workbook.add_format({"font_size": 12, "font_color": "#595959", "align": "center", "valign": "vcenter"})
F_SECTION = workbook.add_format({"bold": True, "font_size": 13, "font_color": "#1F3864", "bottom": 1, "bottom_color": "#1F3864"})
F_LABEL = workbook.add_format({"bold": True, "font_color": "#404040"})
F_INPUT = workbook.add_format({"bg_color": "#FFF2CC", "border": 1, "border_color": "#BF9000"})
F_NOTE = workbook.add_format({"italic": True, "font_color": "#7F7F7F", "text_wrap": True, "valign": "top"})
F_CURRENCY = workbook.add_format({"num_format": "$#,##0.00"})
F_CURRENCY0 = workbook.add_format({"num_format": "$#,##0"})
F_PERCENT = workbook.add_format({"num_format": "0.0%"})
F_INT = workbook.add_format({"num_format": "#,##0"})
F_DATE = workbook.add_format({"num_format": "yyyy-mm-dd"})
F_HEADER = workbook.add_format({"bold": True, "font_color": "#FFFFFF", "bg_color": "#2F5597", "border": 1, "align": "center", "valign": "vcenter", "text_wrap": True})
F_KPI_LABEL = workbook.add_format({"bold": True, "font_size": 10, "font_color": "#595959", "bg_color": "#D9E2F3", "align": "center", "valign": "vcenter", "border": 1, "border_color": "#8EA9DB"})
F_KPI_VALUE = workbook.add_format({"bold": True, "font_size": 18, "font_color": "#1F3864", "bg_color": "#FFFFFF", "align": "center", "valign": "vcenter", "border": 1, "border_color": "#8EA9DB"})
F_KPI_CURRENCY = workbook.add_format({"bold": True, "font_size": 18, "font_color": "#1F3864", "bg_color": "#FFFFFF", "align": "center", "valign": "vcenter", "border": 1, "border_color": "#8EA9DB", "num_format": "$#,##0"})
F_KPI_PERCENT = workbook.add_format({"bold": True, "font_size": 18, "font_color": "#1F3864", "bg_color": "#FFFFFF", "align": "center", "valign": "vcenter", "border": 1, "border_color": "#8EA9DB", "num_format": "0.0%"})
F_KPI_INT = workbook.add_format({"bold": True, "font_size": 18, "font_color": "#1F3864", "bg_color": "#FFFFFF", "align": "center", "valign": "vcenter", "border": 1, "border_color": "#8EA9DB", "num_format": "#,##0"})
F_TOTAL = workbook.add_format({"bold": True, "bg_color": "#E2EFDA", "border": 1, "border_color": "#A9D08E", "num_format": "$#,##0.00"})
F_TOTAL_LABEL = workbook.add_format({"bold": True, "bg_color": "#E2EFDA", "border": 1, "border_color": "#A9D08E"})
F_BUTTON = workbook.add_format({"bold": True, "font_color": "#FFFFFF", "bg_color": "#2F5597", "align": "center", "valign": "vcenter", "border": 1})
F_WRAP = workbook.add_format({"text_wrap": True, "valign": "top"})

# ---------------------------------------------------------------------------
# 00_Inicio
# ---------------------------------------------------------------------------
ws = workbook.add_worksheet("00_Inicio")
ws.hide_gridlines(2)
ws.set_tab_color("#FFC000")
ws.set_column("A:A", 3)
ws.set_column("B:B", 28)
ws.set_column("C:H", 18)
ws.merge_range("B2:H3", "MI TIENDA DE ROPA", F_TITLE)
ws.merge_range("B4:H4", "Proyecto integrador de Excel Avanzado — Desarrollo compatible v1.0", F_SUBTITLE)
ws.write("B6", "Qué es este libro", F_SECTION)
ws.merge_range("B7:H7", "Un mini punto de venta en Excel para una tienda de ropa. Incluye catálogos, ventas simuladas, caja, cálculos, análisis y dashboard. Los datos son ficticios y sirven para aprender, no para operar una tienda real.", F_WRAP)
ws.write("B9", "Mapa de hojas", F_SECTION)
index_rows = [
    ("00_Inicio", "Portada, instrucciones y este índice."),
    ("01_Diccionario", "Tablas, columnas, tipos y reglas."),
    ("02_Parametros", "Descuentos, catálogos maestros y listas dependientes (oculta)."),
    ("03_Productos", "Catálogo de 80 SKU con IDCategoria e IDGenero."),
    ("04_Clientes", "Catálogo de 61 clientes."),
    ("05_Vendedores", "Catálogo de 6 vendedores."),
    ("06_MetodosPago", "Efectivo, tarjeta y transferencia."),
    ("07_Calendario", "Calendario completo de 2025."),
    ("08_Ventas", "3,000 líneas / 1,200 tickets (oculta)."),
    ("09_Calculos", "Columnas de apoyo y medidas (oculta)."),
    ("10_Caja", "Ticket sin VBA: captura en cascada y 5 líneas calculadas."),
    ("11_Analisis", "Resúmenes y gráficas."),
    ("12_Modelo", "Tablas del modelo, relaciones y medidas."),
    ("13_Dashboard", "Tablero ejecutivo."),
    ("14_Ayuda", "Preguntas frecuentes y atajos."),
    ("15_DatosSucios", "Laboratorio de limpieza (oculta)."),
]
row = 10
for sheet_name, desc in index_rows:
    ws.write_url(row, 1, f"internal:'{sheet_name}'!A1", workbook.add_format({"font_color": "#0563C1", "underline": 1}), sheet_name)
    ws.write(row, 2, desc)
    row += 1
ws.write("B28", "Cómo probar la caja", F_SECTION)
steps = [
    "1. Ve a 10_Caja.",
    "2. En R4:W8 elige categoría → género → producto → talla → color y cantidad. Hay tres líneas de ejemplo.",
    "3. El ID en X, las cinco líneas de A:P, precio, descuento e importe se calculan solos; elige vendedor, cliente y método en el encabezado.",
    "4. Pasa las líneas no vacías a 08_Ventas con Pegado especial → Valores.",
    "5. Recalcula con F9 y revisa 13_Dashboard.",
]
for i, s in enumerate(steps):
    ws.merge_range(28 + i, 1, 28 + i, 7, s, F_WRAP)
ws.merge_range("B35:H35", "Las hojas 02, 08, 09 y 15 están ocultas. Para mostrarlas: clic derecho en una pestaña > Mostrar. La hoja 12_Modelo está visible para revisión; en la versión final se puede ocultar.", F_NOTE)
ws.merge_range("B37:H37", "Versión 1.0 — Big Pickle — 11 de noviembre de 2026", F_NOTE)

# ---------------------------------------------------------------------------
# 01_Diccionario
# ---------------------------------------------------------------------------
ws = workbook.add_worksheet("01_Diccionario")
ws.set_tab_color("#FFC000")
ws.set_column("A:A", 20)
ws.set_column("B:B", 24)
ws.set_column("C:C", 14)
ws.set_column("D:D", 60)
ws.write("A1", "Diccionario de datos", F_TITLE)
ws.merge_range("A2:D2", "Resumen de las tablas y columnas principales. El detalle completo está en docs/01_modelo_relacional.md.", F_SUBTITLE)
headers = ["Tabla", "Columna", "Tipo", "Regla"]
for j, h in enumerate(headers):
    ws.write(3, j, h, F_HEADER)
dic = [
    ("Productos", "IDProducto", "Texto", "PK. SKU vendible. Ejemplo P0001."),
    ("Productos", "NombreProducto", "Texto", "Estilo. Se repite en cada talla/color."),
    ("Productos", "Categoria", "Texto", "Playeras, Blusas, Pantalones, Vestidos, Abrigos, Accesorios."),
    ("Productos", "Genero", "Texto", "Dama, Caballero, Niño, Niña, Unisex."),
    ("Productos", "Talla", "Texto", "XS a XXL, 28 a 38, 2 a 10."),
    ("Productos", "Color", "Texto", "Negro, Blanco, Azul, Rosa, Beige, Verde, Rojo."),
    ("Productos", "PrecioCosto", "Moneda", "Costo de referencia. En la venta se guarda una foto."),
    ("Productos", "PrecioVenta", "Moneda", "Precio de lista. En la venta se guarda una foto."),
    ("Clientes", "IDCliente", "Texto", "PK. C000 = Público general."),
    ("Clientes", "NombreCompleto", "Texto", "Nombre + apellidos."),
    ("Clientes", "TipoCliente", "Texto", "Público general, Frecuente, Mayoreo."),
    ("Clientes", "Genero", "Texto", "Dama, Caballero, No especificado."),
    ("Vendedores", "IDVendedor", "Texto", "PK. V01 a V06."),
    ("Vendedores", "Turno", "Texto", "Matutino, Vespertino, Mixto."),
    ("MetodosPago", "IDMetodoPago", "Texto", "PK. MP01 a MP03."),
    ("Calendario", "Fecha", "Fecha", "PK. Una fila por día de 2025."),
    ("Calendario", "NombreMes", "Texto", "Para ordenar y mostrar meses."),
    ("Ventas", "IDVenta", "Entero", "Folio del ticket. Se repite en cada línea."),
    ("Ventas", "Fecha", "Fecha", "FK a Calendario."),
    ("Ventas", "IDCliente", "Texto", "FK a Clientes. Siempre existe C000."),
    ("Ventas", "IDVendedor", "Texto", "FK a Vendedores."),
    ("Ventas", "IDMetodoPago", "Texto", "FK a MetodosPago."),
    ("Ventas", "IDProducto", "Texto", "FK a Productos. SKU vendido."),
    ("Ventas", "Cantidad", "Entero", "Mayor que cero."),
    ("Ventas", "PrecioUnitario", "Moneda", "Foto del precio al momento de la venta."),
    ("Ventas", "Descuento", "Porcentaje", "0 a 15%."),
    ("Ventas", "Importe", "Moneda", "Cantidad * PrecioUnitario * (1 - Descuento)."),
    ("Ventas", "CostoUnitario", "Moneda", "Foto del costo al momento de la venta."),
    ("Caja", "N9:N13", "Rango", "Lista de nombres de producto; E9:E13 calcula el ID."),
    ("Caja", "I15", "Moneda", "Total del ticket: suma de importes."),
]
for i, row_data in enumerate(dic, start=4):
    for j, value in enumerate(row_data):
        ws.write(i, j, value, F_WRAP if j == 3 else None)
ws.add_table(3, 0, 3 + len(dic), 3, {
    "name": "Diccionario",
    "style": "Table Style Medium 2",
    "columns": [{"header": h} for h in headers],
})

# ---------------------------------------------------------------------------
# 02_Parametros
# ---------------------------------------------------------------------------
ws = workbook.add_worksheet("02_Parametros")
ws.set_tab_color("#FFC000")
ws.set_column("A:A", 26)
ws.set_column("B:B", 14)
ws.set_column("C:C", 50)
ws.set_column("D:D", 34)
ws.write("A1", "Parámetros del negocio", F_TITLE)
ws.merge_range("A2:C2", "Valores de apoyo para fórmulas y listas. Hoja oculta en la versión final.", F_SUBTITLE)
ws.write_row(3, 0, ["Parametro", "Valor", "Descripcion"], F_HEADER)
params = [
    ("IVA", 0, "Impuesto simplificado. En el curso se explica, pero no se aplica."),
    ("DescuentoMaximo", 0.15, "Tope de descuento por línea."),
    ("TicketInicial", 1001, "Primer folio de la caja."),
    ("AnioCurso", 2025, "Año de los datos simulados."),
]
for i, row_data in enumerate(params, start=4):
    ws.write_row(i, 0, row_data)
ws.add_table(3, 0, 3 + len(params), 2, {
    "name": "Parametros",
    "style": "Table Style Medium 2",
    "columns": [{"header": h} for h in ["Parametro", "Valor", "Descripcion"]],
})
ws.write_row(10, 0, ["TipoCliente", "Descuento"], F_HEADER)
for i, (_, tipo, desc) in enumerate(TIPOS_CLIENTE, start=11):
    ws.write(i, 0, tipo)
    ws.write(i, 1, desc, F_PERCENT)
ws.add_table(10, 0, 10 + len(TIPOS_CLIENTE), 1, {
    "name": "DescuentosTipoCliente",
    "style": "Table Style Medium 2",
    "columns": [{"header": h} for h in ["TipoCliente", "Descuento"]],
})
nombres_unicos = unique(p["NombreProducto"] for p in productos)
ws.write("F1", "NombreProducto", F_HEADER)
for i, nombre in enumerate(nombres_unicos, start=1):
    ws.write(i, 5, nombre)

ws.write_row(16, 0, ["IDCategoria", "Categoria"], F_HEADER)
for i, cat in enumerate(CATEGORIAS, start=17):
    ws.write(i, 0, CAT_ID[cat])
    ws.write(i, 1, cat)
ws.add_table(16, 0, 16 + len(CATEGORIAS), 1, {
    "name": "Categorias",
    "style": "Table Style Medium 2",
    "columns": [{"header": h} for h in ["IDCategoria", "Categoria"]],
})

ws.write_row(16, 3, ["IDGenero", "Genero"], F_HEADER)
for i, gen in enumerate(GENEROS, start=17):
    ws.write(i, 3, GEN_ID[gen])
    ws.write(i, 4, gen)
ws.add_table(16, 3, 16 + len(GENEROS), 4, {
    "name": "Generos",
    "style": "Table Style Medium 2",
    "columns": [{"header": h} for h in ["IDGenero", "Genero"]],
})

list_defs = OrderedDict()
for cat in CATEGORIAS:
    list_defs[f"Gen_{slug(cat)}"] = unique(
        p["Genero"] for p in productos if p["Categoria"] == cat
    )
for cat, gen in unique((p["Categoria"], p["Genero"]) for p in productos):
    list_defs[f"Prod_{slug(cat)}_{slug(gen)}"] = unique(
        p["NombreProducto"] for p in productos
        if p["Categoria"] == cat and p["Genero"] == gen
    )
for nombre in nombres_unicos:
    list_defs[f"Talla_{slug(nombre)}"] = unique(
        p["Talla"] for p in productos if p["NombreProducto"] == nombre
    )
for nombre, talla in unique((p["NombreProducto"], p["Talla"]) for p in productos):
    list_defs[f"Color_{slug(nombre)}_{slug(talla)}"] = unique(
        p["Color"] for p in productos
        if p["NombreProducto"] == nombre and p["Talla"] == talla
    )

helper_col = 6
for name, values in list_defs.items():
    col_letter = xl_col_to_name(helper_col)
    ws.write(0, helper_col, name, F_HEADER)
    for i, value in enumerate(values, start=1):
        ws.write(i, helper_col, value)
    workbook.define_name(
        name,
        f"='02_Parametros'!${col_letter}$2:${col_letter}${len(values) + 1}",
    )
    helper_col += 1

ws.hide()

# ---------------------------------------------------------------------------
# 03_Productos
# ---------------------------------------------------------------------------
ws = workbook.add_worksheet("03_Productos")
ws.set_tab_color("#2F5597")
ws.set_column("A:A", 12)
ws.set_column("B:B", 34)
ws.set_column("C:H", 12)
ws.set_column("I:J", 12)
ws.set_column("K:K", 9)
ws.set_column("L:M", 14)
ws.set_column("N:N", 40)
headers = [
    "IDProducto", "NombreProducto", "IDCategoria", "IDGenero", "Talla",
    "OrdenTalla", "Color", "Marca", "PrecioCosto", "PrecioVenta", "Activo",
    "Categoria", "Genero", "Clave",
]
for j, h in enumerate(headers):
    ws.write(0, j, h, F_HEADER)
for i, p in enumerate(productos, start=1):
    excel_row = i + 1
    ws.write(i, 0, p["IDProducto"])
    ws.write(i, 1, p["NombreProducto"])
    ws.write(i, 2, p["IDCategoria"])
    ws.write(i, 3, p["IDGenero"])
    ws.write(i, 4, p["Talla"])
    ws.write(i, 5, p["OrdenTalla"])
    ws.write(i, 6, p["Color"])
    ws.write(i, 7, p["Marca"])
    ws.write(i, 8, p["PrecioCosto"], F_CURRENCY)
    ws.write(i, 9, p["PrecioVenta"], F_CURRENCY)
    ws.write(i, 10, p["Activo"])
    ws.write_formula(
        i, 11,
        f'=IFERROR(VLOOKUP(C{excel_row},\'02_Parametros\'!$A$18:$B$23,2,FALSE),"")',
        None, p["Categoria"],
    )
    ws.write_formula(
        i, 12,
        f'=IFERROR(VLOOKUP(D{excel_row},\'02_Parametros\'!$D$18:$E$22,2,FALSE),"")',
        None, p["Genero"],
    )
    ws.write(i, 13, f'{p["NombreProducto"]}|{p["Talla"]}|{p["Color"]}')
ws.add_table(0, 0, len(productos), len(headers) - 1, {
    "name": "Productos",
    "style": "Table Style Medium 9",
    "columns": [{"header": h} for h in headers],
})
ws.freeze_panes(1, 0)

# ---------------------------------------------------------------------------
# 04_Clientes
# ---------------------------------------------------------------------------
ws = workbook.add_worksheet("04_Clientes")
ws.set_tab_color("#2F5597")
ws.set_column("A:A", 11)
ws.set_column("B:B", 30)
ws.set_column("C:D", 16)
ws.set_column("E:F", 14)
ws.set_column("G:G", 12)
ws.set_column("H:H", 9)
headers = ["IDCliente", "NombreCompleto", "TipoCliente", "Genero", "Municipio", "Estado", "FechaAlta", "Activo"]
for j, h in enumerate(headers):
    ws.write(0, j, h, F_HEADER)
for i, c in enumerate(clientes, start=1):
    ws.write(i, 0, c["IDCliente"])
    ws.write(i, 1, c["NombreCompleto"])
    ws.write(i, 2, c["TipoCliente"])
    ws.write(i, 3, c["Genero"])
    ws.write(i, 4, c["Municipio"])
    ws.write(i, 5, c["Estado"])
    ws.write_datetime(i, 6, c["FechaAlta"], F_DATE)
    ws.write(i, 7, c["Activo"])
ws.add_table(0, 0, len(clientes), len(headers) - 1, {
    "name": "Clientes",
    "style": "Table Style Medium 9",
    "columns": [{"header": h} for h in headers],
})
ws.freeze_panes(1, 0)

# ---------------------------------------------------------------------------
# 05_Vendedores
# ---------------------------------------------------------------------------
ws = workbook.add_worksheet("05_Vendedores")
ws.set_tab_color("#2F5597")
ws.set_column("A:A", 12)
ws.set_column("B:B", 24)
ws.set_column("C:C", 14)
ws.set_column("D:D", 12)
ws.set_column("E:E", 9)
headers = ["IDVendedor", "NombreVendedor", "Turno", "FechaIngreso", "Activo"]
for j, h in enumerate(headers):
    ws.write(0, j, h, F_HEADER)
for i, v in enumerate(VENDEDORES, start=1):
    ws.write(i, 0, v[0])
    ws.write(i, 1, v[1])
    ws.write(i, 2, v[2])
    ws.write_datetime(i, 3, v[3], F_DATE)
    ws.write(i, 4, "Sí")
ws.add_table(0, 0, len(VENDEDORES), len(headers) - 1, {
    "name": "Vendedores",
    "style": "Table Style Medium 9",
    "columns": [{"header": h} for h in headers],
})

# ---------------------------------------------------------------------------
# 06_MetodosPago
# ---------------------------------------------------------------------------
ws = workbook.add_worksheet("06_MetodosPago")
ws.set_tab_color("#2F5597")
ws.set_column("A:A", 14)
ws.set_column("B:B", 20)
ws.set_column("C:C", 9)
headers = ["IDMetodoPago", "NombreMetodo", "Activo"]
for j, h in enumerate(headers):
    ws.write(0, j, h, F_HEADER)
for i, m in enumerate(METODOS_PAGO, start=1):
    ws.write(i, 0, m[0])
    ws.write(i, 1, m[1])
    ws.write(i, 2, "Sí")
ws.add_table(0, 0, len(METODOS_PAGO), len(headers) - 1, {
    "name": "MetodosPago",
    "style": "Table Style Medium 9",
    "columns": [{"header": h} for h in headers],
})

# ---------------------------------------------------------------------------
# 07_Calendario
# ---------------------------------------------------------------------------
ws = workbook.add_worksheet("07_Calendario")
ws.set_tab_color("#2F5597")
ws.set_column("A:A", 12)
ws.set_column("B:B", 8)
ws.set_column("C:C", 8)
ws.set_column("D:D", 14)
ws.set_column("E:E", 10)
ws.set_column("F:F", 11)
ws.set_column("G:G", 13)
ws.set_column("H:H", 9)
ws.set_column("I:I", 12)
headers = ["Fecha", "Anio", "Mes", "NombreMes", "Trimestre", "DiaSemana", "NombreDia", "Semana", "EsFinSemana"]
for j, h in enumerate(headers):
    ws.write(0, j, h, F_HEADER)
for i, c in enumerate(calendario, start=1):
    ws.write_datetime(i, 0, c["Fecha"], F_DATE)
    ws.write(i, 1, c["Anio"])
    ws.write(i, 2, c["Mes"])
    ws.write(i, 3, c["NombreMes"])
    ws.write(i, 4, c["Trimestre"])
    ws.write(i, 5, c["DiaSemana"])
    ws.write(i, 6, c["NombreDia"])
    ws.write(i, 7, c["Semana"])
    ws.write(i, 8, c["EsFinSemana"])
ws.add_table(0, 0, len(calendario), len(headers) - 1, {
    "name": "Calendario",
    "style": "Table Style Medium 9",
    "columns": [{"header": h} for h in headers],
})
ws.freeze_panes(1, 0)

# ---------------------------------------------------------------------------
# 08_Ventas
# ---------------------------------------------------------------------------
ws = workbook.add_worksheet("08_Ventas")
ws.set_tab_color("#2F5597")
ws.set_column("A:A", 10)
ws.set_column("B:B", 12)
ws.set_column("C:C", 11)
ws.set_column("D:D", 11)
ws.set_column("E:E", 13)
ws.set_column("F:F", 12)
ws.set_column("G:G", 10)
ws.set_column("H:H", 13)
ws.set_column("I:I", 11)
ws.set_column("J:J", 12)
ws.set_column("K:K", 13)
ws.set_column("L:L", 28)
ws.set_column("M:M", 14)
ws.set_column("N:N", 18)
ws.set_column("O:O", 8)
headers = ["IDVenta", "Fecha", "IDCliente", "IDVendedor", "IDMetodoPago", "IDProducto", "Cantidad", "PrecioUnitario", "Descuento", "Importe", "CostoUnitario", "NombreProducto", "Categoria", "NombreVendedor", "Mes"]
for j, h in enumerate(headers):
    ws.write(0, j, h, F_HEADER)
for i, r in enumerate(ventas, start=1):
    ws.write_number(i, 0, r["IDVenta"])
    ws.write_datetime(i, 1, r["Fecha"], F_DATE)
    ws.write(i, 2, r["IDCliente"])
    ws.write(i, 3, r["IDVendedor"])
    ws.write(i, 4, r["IDMetodoPago"])
    ws.write(i, 5, r["IDProducto"])
    ws.write_number(i, 6, r["Cantidad"])
    ws.write_number(i, 7, r["PrecioUnitario"], F_CURRENCY)
    ws.write_number(i, 8, r["Descuento"], F_PERCENT)
    ws.write_number(i, 9, r["Importe"], F_CURRENCY)
    ws.write_number(i, 10, r["CostoUnitario"], F_CURRENCY)
    prod = producto_por_id[r["IDProducto"]]
    ven = vendedor_por_id[r["IDVendedor"]]
    ws.write(i, 11, prod["NombreProducto"])
    ws.write(i, 12, prod["Categoria"])
    ws.write(i, 13, ven[1])
    ws.write_number(i, 14, r["Fecha"].month)
ws.add_table(0, 0, len(ventas), len(headers) - 1, {
    "name": "Ventas",
    "style": "Table Style Medium 9",
    "columns": [{"header": h} for h in headers],
})
ws.freeze_panes(1, 0)
ws.hide()

# ---------------------------------------------------------------------------
# 09_Calculos
# ---------------------------------------------------------------------------
ws = workbook.add_worksheet("09_Calculos")
ws.set_tab_color("#7F7F7F")
headers = [
    "IDVenta", "Fecha", "IDCliente", "NombreCliente", "TipoCliente",
    "IDVendedor", "NombreVendedor", "IDMetodoPago", "NombreMetodo",
    "IDProducto", "NombreProducto", "Categoria", "Genero", "Talla", "Color", "Marca",
    "Cantidad", "PrecioUnitario", "Descuento", "Importe", "CostoUnitario",
    "CostoTotal", "Utilidad", "Margen", "Mes", "NombreMes", "DiaSemana", "NombreDia", "EsPrimeraLinea",
]
for j, h in enumerate(headers):
    ws.write(0, j, h, F_HEADER)
for i, r in enumerate(calculos, start=1):
    ws.write_number(i, 0, r["IDVenta"])
    ws.write_datetime(i, 1, r["Fecha"], F_DATE)
    ws.write(i, 2, r["IDCliente"])
    ws.write(i, 3, r["NombreCliente"])
    ws.write(i, 4, r["TipoCliente"])
    ws.write(i, 5, r["IDVendedor"])
    ws.write(i, 6, r["NombreVendedor"])
    ws.write(i, 7, r["IDMetodoPago"])
    ws.write(i, 8, r["NombreMetodo"])
    ws.write(i, 9, r["IDProducto"])
    ws.write(i, 10, r["NombreProducto"])
    ws.write(i, 11, r["Categoria"])
    ws.write(i, 12, r["Genero"])
    ws.write(i, 13, r["Talla"])
    ws.write(i, 14, r["Color"])
    ws.write(i, 15, r["Marca"])
    ws.write_number(i, 16, r["Cantidad"])
    ws.write_number(i, 17, r["PrecioUnitario"], F_CURRENCY)
    ws.write_number(i, 18, r["Descuento"], F_PERCENT)
    ws.write_number(i, 19, r["Importe"], F_CURRENCY)
    ws.write_number(i, 20, r["CostoUnitario"], F_CURRENCY)
    ws.write_formula(i, 21, f"=Q{i+1}*U{i+1}", F_CURRENCY, r["CostoTotal"])
    ws.write_formula(i, 22, f"=T{i+1}-V{i+1}", F_CURRENCY, r["Utilidad"])
    ws.write_formula(i, 23, f"=IFERROR(W{i+1}/T{i+1},0)", F_PERCENT, r["Margen"])
    ws.write_formula(i, 24, f"=MONTH(B{i+1})", None, r["Mes"])
    ws.write_formula(i, 25, f"=TEXT(B{i+1},\"mmmm\")", None, r["NombreMes"])
    ws.write_formula(i, 26, f"=WEEKDAY(B{i+1},2)", None, r["DiaSemana"])
    ws.write_formula(i, 27, f"=TEXT(B{i+1},\"dddd\")", None, r["NombreDia"])
    ws.write_number(i, 28, r["EsPrimeraLinea"])
ws.add_table(0, 0, len(calculos), len(headers) - 1, {
    "name": "Calculos",
    "style": "Table Style Medium 9",
    "columns": [{"header": h} for h in headers],
})
ws.freeze_panes(1, 0)
ws.hide()

# ---------------------------------------------------------------------------
# 10_Caja
# ---------------------------------------------------------------------------
ws = workbook.add_worksheet("10_Caja")
ws.set_tab_color("#00B050")
ws.set_column("A:A", 8)
ws.set_column("B:B", 13)
ws.set_column("C:C", 13)
ws.set_column("D:D", 14)
ws.set_column("E:E", 13)
ws.set_column("F:F", 10)
ws.set_column("G:H", 12)
ws.set_column("I:K", 13)
ws.set_column("L:M", 13)
ws.set_column("N:N", 32)
ws.set_column("O:P", 10)
ws.merge_range("A1:P1", "MI TIENDA DE ROPA — CAJA", F_TITLE)
ws.write("A2", "Folio", F_LABEL)
ws.write_formula("B2", "=IF(COUNT(Ventas[IDVenta])=0,1001,MAX(Ventas[IDVenta])+1)", None, 2201)
ws.write("A3", "Fecha", F_LABEL)
ws.write_formula("B3", "=MAX(Ventas[Fecha])", F_DATE, excel_date(dt.date(2025, 12, 31)))
ws.write("A4", "Vendedor", F_LABEL)
ws.write("B4", "Laura Gómez", F_INPUT)
ws.write_formula("C4", '=IFERROR(INDEX(\'05_Vendedores\'!$A$2:$A$7,MATCH(B4,\'05_Vendedores\'!$B$2:$B$7,0)),"V01")', None, "V01")
ws.write("A5", "Cliente", F_LABEL)
ws.write("B5", "Público general", F_INPUT)
ws.write_formula("C5", '=IFERROR(INDEX(\'04_Clientes\'!$A$2:$A$62,MATCH(B5,\'04_Clientes\'!$B$2:$B$62,0)),"C000")', None, "C000")
ws.write_formula("D5", '=IFERROR(INDEX(\'04_Clientes\'!$C$2:$C$62,MATCH(B5,\'04_Clientes\'!$B$2:$B$62,0)),"Público general")', None, "Público general")
ws.write("A6", "Método", F_LABEL)
ws.write("B6", "Efectivo", F_INPUT)
ws.write_formula("C6", '=IFERROR(INDEX(\'06_MetodosPago\'!$A$2:$A$4,MATCH(B6,\'06_MetodosPago\'!$B$2:$B$4,0)),"MP01")', None, "MP01")

headers = ["IDVenta", "Fecha", "IDCliente", "IDVendedor", "IDProducto", "Cantidad", "PrecioUnitario", "Descuento", "Importe", "IDMetodoPago", "CostoUnitario", "CostoTotal", "Utilidad", "NombreProducto", "Talla", "Color"]
for j, h in enumerate(headers):
    ws.write(7, j, h, F_HEADER)

ws.set_column("R:R", 14)
ws.set_column("S:S", 13)
ws.set_column("T:T", 34)
ws.set_column("U:V", 12)
ws.set_column("W:W", 11)
ws.set_column("X:X", 13)
ws.set_column("Y:Y", 14)
ws.merge_range("R2:Y2", "Captura rápida — sin macros", F_SECTION)
form_headers = ["Categoria", "Genero", "Producto", "Talla", "Color", "Cantidad", "IDProducto", "Importe"]
for j, h in enumerate(form_headers):
    ws.write(2, 17 + j, h, F_HEADER)

sample_lines = [
    ("Playera básica cuello redondo", "P0001", 1, 199.0, 80.0, "S", "Negro"),
    ("Pantalón recto", "P0017", 1, 499.0, 250.0, "30", "Azul"),
    ("Bufanda", "P0061", 2, 149.0, 60.0, "M", "Beige"),
]
sample_captures = []
for nombre, prod_id, qty, price, cost, talla, color in sample_lines:
    prod = producto_por_id[prod_id]
    sample_captures.append((prod["Categoria"], prod["Genero"], nombre, talla, color, qty, prod_id, round(qty * price, 2)))

id_formula = '=IF(OR($T{er}="",$U{er}="",$V{er}=""),"",IFERROR(INDEX(\'03_Productos\'!$A$2:$A$81,MATCH($T{er}&"|"&$U{er}&"|"&$V{er},\'03_Productos\'!$N$2:$N$81,0)),""))'
import_formula = '=IF($X{er}="","",IF($W{er}="","",$W{er}*IFERROR(VLOOKUP($X{er},\'03_Productos\'!$A$2:$N$81,10,FALSE),0)*(1-IFERROR(VLOOKUP($D$5,\'02_Parametros\'!$A$11:$B$14,2,FALSE),0))))'
for k in range(5):
    cap = 4 + k
    if k < len(sample_captures):
        cat, gen, nombre, talla, color, qty, prod_id, importe = sample_captures[k]
        ws.write(f"R{cap}", cat, F_INPUT)
        ws.write(f"S{cap}", gen, F_INPUT)
        ws.write(f"T{cap}", nombre, F_INPUT)
        ws.write(f"U{cap}", talla, F_INPUT)
        ws.write(f"V{cap}", color, F_INPUT)
        ws.write_number(f"W{cap}", qty, F_INPUT)
        ws.write_formula(f"X{cap}", id_formula.format(er=cap), None, prod_id)
        ws.write_formula(f"Y{cap}", import_formula.format(er=cap), F_CURRENCY, importe)
    else:
        for col in "RSTUV":
            ws.write(f"{col}{cap}", "", F_INPUT)
        ws.write(f"W{cap}", "", F_INPUT)
        ws.write_formula(f"X{cap}", id_formula.format(er=cap), None, "")
        ws.write_formula(f"Y{cap}", import_formula.format(er=cap), F_CURRENCY, "")

formula_id = '=IF($X{cap}="","",$X{cap})'
formula_qty = '=IF($X{cap}="","",$W{cap})'
formula_price = '=IF($E{r}="","",IFERROR(VLOOKUP($E{r},\'03_Productos\'!$A$2:$N$81,10,FALSE),0))'
formula_discount = '=IF($E{r}="","",IFERROR(VLOOKUP($D$5,\'02_Parametros\'!$A$11:$B$14,2,FALSE),0))'
formula_import = '=IF($E{r}="","",$F{r}*$G{r}*(1-$H{r}))'
formula_cost = '=IF($E{r}="","",IFERROR(VLOOKUP($E{r},\'03_Productos\'!$A$2:$N$81,9,FALSE),0))'
formula_cost_total = '=IF($E{r}="","",$F{r}*$K{r})'
formula_profit = '=IF($E{r}="","",$I{r}-$L{r})'
formula_name = '=IF($X{cap}="","",$T{cap})'
formula_size = '=IF($X{cap}="","",$U{cap})'
formula_color = '=IF($X{cap}="","",$V{cap})'
for k in range(5):
    r = 9 + k
    cap = 4 + k
    sample = sample_captures[k] if k < len(sample_captures) else None
    cached_id = sample[6] if sample else ""
    cached_qty = sample[5] if sample else ""
    cached_price = sample_lines[k][3] if sample else ""
    cached_cost = sample_lines[k][4] if sample else ""
    cached_import = sample[7] if sample else ""
    ws.write_formula(f"A{r}", "=$B$2", None, 2201)
    ws.write_formula(f"B{r}", "=$B$3", F_DATE, excel_date(dt.date(2025, 12, 31)))
    ws.write_formula(f"C{r}", "=$C$5", None, "C000")
    ws.write_formula(f"D{r}", "=$C$4", None, "V01")
    ws.write_formula(f"E{r}", formula_id.format(cap=cap), None, cached_id)
    ws.write_formula(f"F{r}", formula_qty.format(cap=cap), F_INPUT, cached_qty)
    ws.write_formula(f"G{r}", formula_price.format(r=r), F_CURRENCY, cached_price)
    ws.write_formula(f"H{r}", formula_discount.format(r=r), F_PERCENT, 0.0 if sample else "")
    ws.write_formula(f"I{r}", formula_import.format(r=r), F_CURRENCY, cached_import)
    ws.write_formula(f"J{r}", "=$C$6", None, "MP01")
    ws.write_formula(f"K{r}", formula_cost.format(r=r), F_CURRENCY, cached_cost)
    ws.write_formula(f"L{r}", formula_cost_total.format(r=r), F_CURRENCY, round(cached_qty * cached_cost, 2) if sample else "")
    ws.write_formula(f"M{r}", formula_profit.format(r=r), F_CURRENCY, round(cached_import - cached_qty * cached_cost, 2) if sample else "")
    ws.write_formula(f"N{r}", formula_name.format(cap=cap), None, sample[2] if sample else "")
    ws.write_formula(f"O{r}", formula_size.format(cap=cap), None, sample[3] if sample else "")
    ws.write_formula(f"P{r}", formula_color.format(cap=cap), None, sample[4] if sample else "")

ws.write("A15", "Totales", F_TOTAL_LABEL)
ws.write("H15", "Total", F_TOTAL_LABEL)
ws.write_formula("I15", "=SUM(I9:I13)", F_TOTAL, 996.0)
ws.write("K15", "Costo", F_TOTAL_LABEL)
ws.write_formula("L15", "=SUM(L9:L13)", F_TOTAL, 450.0)
ws.write("M15", "Utilidad", F_TOTAL_LABEL)
ws.write_formula("N15", "=SUM(M9:M13)", F_TOTAL, 546.0)

ws.data_validation("B4", {"validate": "list", "source": "=ListaVendedoresNombres"})
ws.data_validation("B5", {"validate": "list", "source": "=ListaClientesNombres"})
ws.data_validation("B6", {"validate": "list", "source": "=ListaMetodosNombres"})
ws.data_validation("R4:R8", {"validate": "list", "source": "=ListaCategorias", "error_title": "Categoría no válida", "error_message": "Elige una categoría del catálogo."})
ws.data_validation("S4:S8", {"validate": "list", "source": '=INDIRECT("Gen_"&SUBSTITUTE(SUBSTITUTE($R4," ","_"),"ñ","n"))'})
ws.data_validation("T4:T8", {"validate": "list", "source": '=INDIRECT("Prod_"&SUBSTITUTE(SUBSTITUTE($R4," ","_"),"ñ","n")&"_"&SUBSTITUTE(SUBSTITUTE($S4," ","_"),"ñ","n"))'})
ws.data_validation("U4:U8", {"validate": "list", "source": '=INDIRECT("Talla_"&SUBSTITUTE(SUBSTITUTE($T4," ","_"),"ñ","n"))'})
ws.data_validation("V4:V8", {"validate": "list", "source": '=INDIRECT("Color_"&SUBSTITUTE(SUBSTITUTE($T4," ","_"),"ñ","n")&"_"&SUBSTITUTE(SUBSTITUTE($U4," ","_"),"ñ","n"))'})
ws.data_validation("W4:W8", {"validate": "integer", "criteria": "between", "minimum": 1, "maximum": 10, "error_message": "Cantidad entre 1 y 10."})
ws.merge_range("A18:Y18", "1) En R4:W8 elige categoría → género → producto → talla → color y cantidad. 2) El ID en X y las 5 líneas de A:P se calculan solos. 3) Pasa las líneas a 08_Ventas con Pegado especial → Valores.", F_NOTE)

# ---------------------------------------------------------------------------
# 11_Analisis
# ---------------------------------------------------------------------------
ws = workbook.add_worksheet("11_Analisis")
ws.set_tab_color("#ED7D31")
ws.set_column("A:A", 20)
ws.set_column("B:F", 14)
ws.set_column("G:G", 2)
ws.set_column("H:H", 20)
ws.set_column("I:M", 14)
ws.write("A1", "Análisis de ventas", F_TITLE)
ws.merge_range("A2:M2", "Resúmenes calculados con SUMAR.SI.CONJUNTO / CONTAR.SI.CONJUNTO. Las tablas dinámicas están en 12_Modelo.", F_SUBTITLE)

# Ventas por mes
ws.write("A3", "Ventas por mes", F_SECTION)
mes_headers = ["Mes", "NombreMes", "Ventas", "Tickets", "TicketPromedio", "Utilidad"]
for j, h in enumerate(mes_headers):
    ws.write(3, j, h, F_HEADER)
for i in range(12):
    r = 4 + i
    m = i + 1
    ventas_m = round(monthly[m]["ventas"], 2)
    tickets_m = len(monthly[m]["tickets"])
    util_m = round(monthly[m]["utilidad"], 2)
    ws.write_number(r, 0, m)
    ws.write(r, 1, MESES[i])
    ws.write_formula(r, 2, f"=SUMIFS(Calculos[Importe],Calculos[Mes],A{r+1})", F_CURRENCY, ventas_m)
    ws.write_formula(r, 3, f"=SUMIFS(Calculos[EsPrimeraLinea],Calculos[Mes],A{r+1})", F_INT, tickets_m)
    ws.write_formula(r, 4, f"=IFERROR(C{r+1}/D{r+1},0)", F_CURRENCY, ventas_m / tickets_m if tickets_m else 0)
    ws.write_formula(r, 5, f"=SUMIFS(Calculos[Utilidad],Calculos[Mes],A{r+1})", F_CURRENCY, util_m)
ws.add_table(3, 0, 15, 5, {
    "name": "ResumenMes",
    "style": "Table Style Medium 2",
    "columns": [{"header": h} for h in mes_headers],
})
chart = workbook.add_chart({"type": "line"})
chart.add_series({
    "name": "Ventas",
    "categories": ["11_Analisis", 4, 1, 15, 1],
    "values": ["11_Analisis", 4, 2, 15, 2],
    "line": {"color": "#2F5597", "width": 2.5},
})
chart.set_title({"name": "Ventas por mes"})
chart.set_y_axis({"num_format": "$#,##0", "major_gridlines": {"visible": False}})
chart.set_legend({"none": True})
chart.set_size({"width": 520, "height": 300})
ws.insert_chart("H4", chart)

# Ventas por categoría
ws.write("A18", "Ventas por categoría", F_SECTION)
cat_headers = ["Categoria", "Ventas", "Utilidad", "Unidades", "Lineas"]
for j, h in enumerate(cat_headers):
    ws.write(18, j, h, F_HEADER)
for i, cat in enumerate(CATEGORIAS):
    r = 19 + i
    ventas_c = round(category[cat]["ventas"], 2)
    util_c = round(category[cat]["utilidad"], 2)
    ws.write(r, 0, cat)
    ws.write_formula(r, 1, f"=SUMIFS(Calculos[Importe],Calculos[Categoria],A{r+1})", F_CURRENCY, ventas_c)
    ws.write_formula(r, 2, f"=SUMIFS(Calculos[Utilidad],Calculos[Categoria],A{r+1})", F_CURRENCY, util_c)
    ws.write_formula(r, 3, f"=SUMIFS(Calculos[Cantidad],Calculos[Categoria],A{r+1})", F_INT, category[cat]["unidades"])
    ws.write_formula(r, 4, f"=COUNTIFS(Calculos[Categoria],A{r+1})", F_INT, category[cat]["lineas"])
ws.add_table(18, 0, 24, 4, {
    "name": "ResumenCategoria",
    "style": "Table Style Medium 2",
    "columns": [{"header": h} for h in cat_headers],
})
chart = workbook.add_chart({"type": "column"})
chart.add_series({
    "name": "Ventas",
    "categories": ["11_Analisis", 19, 0, 24, 0],
    "values": ["11_Analisis", 19, 1, 24, 1],
    "fill": {"color": "#ED7D31"},
})
chart.set_title({"name": "Ventas por categoría"})
chart.set_y_axis({"num_format": "$#,##0", "major_gridlines": {"visible": False}})
chart.set_legend({"none": True})
chart.set_size({"width": 520, "height": 300})
ws.insert_chart("H19", chart)

# Ventas por vendedor
ws.write("A28", "Ventas por vendedor", F_SECTION)
ven_headers = ["NombreVendedor", "Ventas", "Tickets", "TicketPromedio"]
for j, h in enumerate(ven_headers):
    ws.write(28, j, h, F_HEADER)
for i, v in enumerate(VENDEDORES):
    r = 29 + i
    name = v[1]
    ventas_v = round(vendor[name]["ventas"], 2)
    tickets_v = len(vendor[name]["tickets"])
    ws.write(r, 0, name)
    ws.write_formula(r, 1, f"=SUMIFS(Calculos[Importe],Calculos[NombreVendedor],A{r+1})", F_CURRENCY, ventas_v)
    ws.write_formula(r, 2, f"=SUMIFS(Calculos[EsPrimeraLinea],Calculos[NombreVendedor],A{r+1})", F_INT, tickets_v)
    ws.write_formula(r, 3, f"=IFERROR(B{r+1}/C{r+1},0)", F_CURRENCY, ventas_v / tickets_v if tickets_v else 0)
ws.add_table(28, 0, 34, 3, {
    "name": "ResumenVendedor",
    "style": "Table Style Medium 2",
    "columns": [{"header": h} for h in ven_headers],
})
chart = workbook.add_chart({"type": "bar"})
chart.add_series({
    "name": "Ventas",
    "categories": ["11_Analisis", 29, 0, 34, 0],
    "values": ["11_Analisis", 29, 1, 34, 1],
    "fill": {"color": "#70AD47"},
})
chart.set_title({"name": "Ventas por vendedor"})
chart.set_x_axis({"num_format": "$#,##0"})
chart.set_legend({"none": True})
chart.set_size({"width": 520, "height": 300})
ws.insert_chart("H29", chart)

# Métodos de pago
ws.write("A38", "Métodos de pago", F_SECTION)
met_headers = ["NombreMetodo", "Ventas", "Participacion"]
for j, h in enumerate(met_headers):
    ws.write(38, j, h, F_HEADER)
for i, m in enumerate(METODOS_PAGO):
    r = 39 + i
    name = m[1]
    ventas_m = round(payment[name], 2)
    ws.write(r, 0, name)
    ws.write_formula(r, 1, f"=SUMIFS(Calculos[Importe],Calculos[NombreMetodo],A{r+1})", F_CURRENCY, ventas_m)
    ws.write_formula(r, 2, f"=IFERROR(B{r+1}/SUM($B$40:$B$42),0)", F_PERCENT, ventas_m / total_ventas if total_ventas else 0)
ws.add_table(38, 0, 41, 2, {
    "name": "ResumenMetodo",
    "style": "Table Style Medium 2",
    "columns": [{"header": h} for h in met_headers],
})
chart = workbook.add_chart({"type": "pie"})
chart.add_series({
    "name": "Métodos de pago",
    "categories": ["11_Analisis", 39, 0, 41, 0],
    "values": ["11_Analisis", 39, 1, 41, 1],
    "data_labels": {"percentage": True, "category": False, "value": False},
})
chart.set_title({"name": "Métodos de pago"})
chart.set_size({"width": 420, "height": 300})
ws.insert_chart("H39", chart)

# Top productos
ws.write("A45", "Top 10 productos", F_SECTION)
top_headers = ["NombreProducto", "Ventas"]
for j, h in enumerate(top_headers):
    ws.write(45, j, h, F_HEADER)
for i, (name, value) in enumerate(top_products):
    r = 46 + i
    ws.write(r, 0, name)
    ws.write_number(r, 1, round(value, 2), F_CURRENCY)
ws.add_table(45, 0, 55, 1, {
    "name": "TopProductos",
    "style": "Table Style Medium 2",
    "columns": [{"header": h} for h in top_headers],
})
chart = workbook.add_chart({"type": "bar"})
chart.add_series({
    "name": "Ventas",
    "categories": ["11_Analisis", 46, 0, 55, 0],
    "values": ["11_Analisis", 46, 1, 55, 1],
    "fill": {"color": "#4472C4"},
})
chart.set_title({"name": "Top 10 productos"})
chart.set_x_axis({"num_format": "$#,##0"})
chart.set_legend({"none": True})
chart.set_size({"width": 520, "height": 300})
ws.insert_chart("H45", chart)

# ---------------------------------------------------------------------------
# 12_Modelo
# ---------------------------------------------------------------------------
ws = workbook.add_worksheet("12_Modelo")
ws.set_tab_color("#ED7D31")
ws.set_column("A:A", 22)
ws.set_column("B:B", 14)
ws.set_column("C:C", 24)
ws.set_column("D:D", 22)
ws.set_column("E:E", 18)
ws.write("A1", "Modelo de datos", F_TITLE)
ws.merge_range("A2:E2", "Tablas, relaciones y medidas del modelo estrella. Las tablas dinámicas de apoyo están al final de la hoja.", F_SUBTITLE)

ws.write("A4", "Tablas del modelo", F_SECTION)
tab_headers = ["Tabla", "Filas", "Rol", "Llave"]
for j, h in enumerate(tab_headers):
    ws.write(4, j, h, F_HEADER)
model_tables = [
    ("Ventas", 3000, "Hechos", "IDVenta (degenerada)"),
    ("Productos", 80, "Dimensión", "IDProducto"),
    ("Clientes", 61, "Dimensión", "IDCliente"),
    ("Vendedores", 6, "Dimensión", "IDVendedor"),
    ("MetodosPago", 3, "Dimensión", "IDMetodoPago"),
    ("Calendario", 365, "Dimensión", "Fecha"),
]
for i, row_data in enumerate(model_tables, start=5):
    for j, value in enumerate(row_data):
        ws.write(i, j, value)
ws.add_table(4, 0, 4 + len(model_tables), 3, {
    "name": "ModeloTablas",
    "style": "Table Style Medium 2",
    "columns": [{"header": h} for h in tab_headers],
})

ws.write("A13", "Relaciones", F_SECTION)
rel_headers = ["Desde", "Hacia", "Cardinalidad"]
for j, h in enumerate(rel_headers):
    ws.write(13, j, h, F_HEADER)
model_rel = [
    ("Ventas[IDProducto]", "Productos[IDProducto]", "*:1"),
    ("Ventas[IDCliente]", "Clientes[IDCliente]", "*:1"),
    ("Ventas[IDVendedor]", "Vendedores[IDVendedor]", "*:1"),
    ("Ventas[IDMetodoPago]", "MetodosPago[IDMetodoPago]", "*:1"),
    ("Ventas[Fecha]", "Calendario[Fecha]", "*:1"),
]
for i, row_data in enumerate(model_rel, start=14):
    for j, value in enumerate(row_data):
        ws.write(i, j, value)
ws.add_table(13, 0, 13 + len(model_rel), 2, {
    "name": "ModeloRelaciones",
    "style": "Table Style Medium 2",
    "columns": [{"header": h} for h in rel_headers],
})

ws.write("A21", "Medidas DAX", F_SECTION)
med_headers = ["Medida", "Formula", "Uso"]
for j, h in enumerate(med_headers):
    ws.write(21, j, h, F_HEADER)
medidas = [
    ("Total Ventas", "SUM(Ventas[Importe])", "Ingresos"),
    ("Tickets", "DISTINCTCOUNT(Ventas[IDVenta])", "Número de tickets"),
    ("Ticket Promedio", "DIVIDE([Total Ventas],[Tickets])", "Promedio por ticket"),
    ("Unidades", "SUM(Ventas[Cantidad])", "Piezas vendidas"),
    ("Costo Total", "SUMX(Ventas,Ventas[Cantidad]*Ventas[CostoUnitario])", "Costo de lo vendido"),
    ("Utilidad", "[Total Ventas]-[Costo Total]", "Utilidad bruta"),
    ("Margen", "DIVIDE([Utilidad],[Total Ventas])", "Margen porcentual"),
    ("Lineas", "COUNTROWS(FILTER(Ventas,LEN(TRIM(Ventas[IDProducto]))>0))", "Líneas reales, sin vacías"),
]
for i, row_data in enumerate(medidas, start=22):
    for j, value in enumerate(row_data):
        ws.write(i, j, value)
ws.add_table(21, 0, 21 + len(medidas), 2, {
    "name": "ModeloMedidas",
    "style": "Table Style Medium 2",
    "columns": [{"header": h} for h in med_headers],
})

ws.merge_range("A32:E32", "Nota: este libro usa tablas dinámicas clásicas para que funcione en cualquier Excel. En la sesión de Power Pivot se crea el modelo con las tablas y relaciones de arriba; las medidas DAX reemplazan las fórmulas del dashboard.", F_NOTE)
ws.write("A34", "Tablas dinámicas de apoyo", F_SECTION)

# ---------------------------------------------------------------------------
# 13_Dashboard
# ---------------------------------------------------------------------------
ws = workbook.add_worksheet("13_Dashboard")
ws.set_tab_color("#7030A0")
ws.hide_gridlines(2)
ws.set_column("A:A", 2)
ws.set_column("B:M", 14)
ws.merge_range("B2:M3", "MI TIENDA DE ROPA — TABLERO", F_TITLE)
ws.merge_range("B4:M4", "Resumen ejecutivo de ventas 2025. Datos simulados para el curso.", F_SUBTITLE)

kpis = [
    ("B", "Ventas totales", "=SUM(Calculos[Importe])", total_ventas, F_KPI_CURRENCY),
    ("D", "Tickets", "=SUM(Calculos[EsPrimeraLinea])", total_tickets, F_KPI_INT),
    ("F", "Ticket promedio", "=IFERROR(B6/D6,0)", ticket_promedio, F_KPI_CURRENCY),
    ("H", "Utilidad", "=SUM(Calculos[Utilidad])", total_utilidad, F_KPI_CURRENCY),
    ("J", "Margen", "=IFERROR(H6/B6,0)", margen_total, F_KPI_PERCENT),
    ("L", "Unidades", "=SUM(Calculos[Cantidad])", total_unidades, F_KPI_INT),
]
for col, label, formula, value, fmt in kpis:
    ws.write(f"{col}5", label, F_KPI_LABEL)
    ws.write_formula(f"{col}6", formula, fmt, value)

ws.merge_range("B8:G8", "Ventas por mes", F_SECTION)
chart = workbook.add_chart({"type": "line"})
chart.add_series({
    "name": "Ventas",
    "categories": ["11_Analisis", 4, 1, 15, 1],
    "values": ["11_Analisis", 4, 2, 15, 2],
    "line": {"color": "#2F5597", "width": 2.5},
})
chart.set_title({"name": "Ventas por mes"})
chart.set_y_axis({"num_format": "$#,##0", "major_gridlines": {"visible": False}})
chart.set_legend({"none": True})
chart.set_size({"width": 560, "height": 300})
ws.insert_chart("B9", chart)

ws.merge_range("H8:M8", "Ventas por categoría", F_SECTION)
chart = workbook.add_chart({"type": "column"})
chart.add_series({
    "name": "Ventas",
    "categories": ["11_Analisis", 19, 0, 24, 0],
    "values": ["11_Analisis", 19, 1, 24, 1],
    "fill": {"color": "#ED7D31"},
})
chart.set_title({"name": "Ventas por categoría"})
chart.set_y_axis({"num_format": "$#,##0", "major_gridlines": {"visible": False}})
chart.set_legend({"none": True})
chart.set_size({"width": 560, "height": 300})
ws.insert_chart("H9", chart)

ws.merge_range("B25:G25", "Top 10 productos", F_SECTION)
chart = workbook.add_chart({"type": "bar"})
chart.add_series({
    "name": "Ventas",
    "categories": ["11_Analisis", 46, 0, 55, 0],
    "values": ["11_Analisis", 46, 1, 55, 1],
    "fill": {"color": "#4472C4"},
})
chart.set_title({"name": "Top 10 productos"})
chart.set_x_axis({"num_format": "$#,##0"})
chart.set_legend({"none": True})
chart.set_size({"width": 560, "height": 300})
ws.insert_chart("B26", chart)

ws.merge_range("H25:M25", "Métodos de pago", F_SECTION)
chart = workbook.add_chart({"type": "pie"})
chart.add_series({
    "name": "Métodos de pago",
    "categories": ["11_Analisis", 39, 0, 41, 0],
    "values": ["11_Analisis", 39, 1, 41, 1],
    "data_labels": {"percentage": True, "category": False, "value": False},
})
chart.set_title({"name": "Métodos de pago"})
chart.set_size({"width": 460, "height": 300})
ws.insert_chart("H26", chart)

ws.merge_range("B42:M42", "Segmentaciones y actualización automática: se agregan al conectar las tablas dinámicas del modelo. Mientras tanto, recalcula con F9 o Ctrl+Alt+F9.", F_NOTE)
ws.set_landscape()
ws.set_paper(9)
ws.fit_to_pages(1, 1)

# ---------------------------------------------------------------------------
# 14_Ayuda
# ---------------------------------------------------------------------------
ws = workbook.add_worksheet("14_Ayuda")
ws.set_tab_color("#FFC000")
ws.set_column("A:A", 4)
ws.set_column("B:B", 28)
ws.set_column("C:C", 80)
ws.write("B2", "Ayuda y preguntas frecuentes", F_TITLE)
ws.merge_range("B3:C3", "Lo que más se pregunta en clase.", F_SUBTITLE)
faq = [
    ("¿Por qué no se mueve el tablero?", "Recalcula con F9 o Ctrl+Alt+F9. Si cambiaste datos, actualiza las tablas dinámicas en 12_Modelo."),
    ("¿Cómo muestro las hojas ocultas?", "Clic derecho en una pestaña > Mostrar > selecciona la hoja."),
    ("¿Este libro usa macros?", "No. La caja funciona solo con tablas, listas dependientes y fórmulas; no hay botones ni VBA."),
    ("¿Por qué BUSCARV devuelve #N/A?", "El ID no existe en el catálogo, hay espacios extra o el formato no coincide. Usa ESPACIOS y revisa IDCategoria, IDGenero y la llave de producto."),
    ("¿Cómo agrego una venta?", "Ve a 10_Caja y captura en R4:W8 en orden: categoría, género, producto, talla, color y cantidad. El ID y las líneas se calculan solos."),
    ("¿Cómo cambio el descuento?", "El descuento depende del tipo de cliente. Se configura en 02_Parametros."),
    ("¿Dónde están las tablas dinámicas?", "En 12_Modelo. En la versión final se pueden mover al dashboard."),
    ("¿Puedo agregar más líneas a la caja?", "La caja tiene cinco líneas fijas. Pasa las líneas no vacías a 08_Ventas con Pegado especial → Valores."),
]
row = 5
for q, a in faq:
    ws.write(row, 1, q, F_LABEL)
    ws.write(row, 2, a, F_WRAP)
    row += 2
ws.write("B22", "Atajos útiles", F_SECTION)
shortcuts = [
    ("F9", "Recalcular la hoja"),
    ("Ctrl + Alt + F9", "Recalcular todo"),
    ("Ctrl + T", "Crear tabla"),
    ("Alt + N + V", "Insertar tabla dinámica"),
]
for i, (key, action) in enumerate(shortcuts, start=23):
    ws.write(i, 1, key, F_LABEL)
    ws.write(i, 2, action)

# ---------------------------------------------------------------------------
# 15_DatosSucios
# ---------------------------------------------------------------------------
ws = workbook.add_worksheet("15_DatosSucios")
ws.set_tab_color("#7F7F7F")
ws.set_column("A:A", 10)
ws.set_column("B:B", 12)
ws.set_column("C:C", 20)
ws.set_column("D:D", 16)
ws.set_column("E:E", 18)
ws.set_column("F:F", 14)
ws.set_column("G:G", 10)
ws.set_column("H:H", 10)
ws.set_column("I:I", 10)
headers = ["ID_Venta", "Fecha", "Cliente", "Genero", "Producto", "Talla", "Cantidad", "Precio", "Total"]
for j, h in enumerate(headers):
    ws.write(0, j, h, F_HEADER)
dirty = [
    (1, dt.date(2025, 1, 5), "Juan", "Hombre", "Playera", "chica", 1, 199, 199),
    (2, dt.date(2025, 1, 5), "juan", "hombre", "Playera", "Mediano", 1, 199, 199),
    (3, dt.date(2025, 1, 6), "MARIA", "HOMBRE", "Blusa", "Grande", 2, 299, 598),
    (4, dt.date(2025, 1, 6), "María", "Mujer", "Blusa", "Extra Grande", 1, 299, 299),
    (5, dt.date(2025, 1, 7), "Luis", "Hombres", "Pantalon", "32", 1, 499, 499),
    (6, dt.date(2025, 1, 7), "Luis", "Hombre", "Pantalón", "32", 1, 499, 499),
    (7, dt.date(2025, 1, 8), "Ana", "Mujer", "Vestido", "M", 1, 699, 699),
    (8, dt.date(2025, 1, 8), "ANA", "mujer", "Vestido", "Mediano", 1, 699, 699),
    (9, dt.date(2025, 1, 9), "", "No especificado", "Gorra", "", 1, 129, 129),
    (10, dt.date(2025, 1, 9), "Pedro", "Hombre", "Cinturón", "", 1, 199, 199),
    (11, dt.date(2025, 1, 10), "Sofía", "Mujer", "Bufanda", "", 1, 149, 149),
    (12, dt.date(2025, 1, 10), "Sofía", "Mujer", "Bufanda", "", 1, 149, 298),
    (13, dt.date(2025, 1, 11), "Carlos", "Hombre", "Playera", "L", 2, 199, 398),
    (14, dt.date(2025, 1, 11), "Carlos", "Hombre", "Playera", "L", 2, 199, 398),
    (15, dt.date(2025, 1, 12), "Marta", "Mujer", "Abrigo", "XL", 1, 1199, 1199),
]
for i, row_data in enumerate(dirty, start=1):
    ws.write_number(i, 0, row_data[0])
    ws.write_datetime(i, 1, row_data[1], F_DATE)
    ws.write(i, 2, row_data[2])
    ws.write(i, 3, row_data[3])
    ws.write(i, 4, row_data[4])
    ws.write(i, 5, row_data[5])
    ws.write_number(i, 6, row_data[6])
    ws.write_number(i, 7, row_data[7], F_CURRENCY)
    ws.write_number(i, 8, row_data[8], F_CURRENCY)
ws.add_table(0, 0, len(dirty), len(headers) - 1, {
    "name": "DatosSucios",
    "style": "Table Style Medium 9",
    "columns": [{"header": h} for h in headers],
})
ws.hide()

# ---------------------------------------------------------------------------
# Nombres definidos
# ---------------------------------------------------------------------------
workbook.define_name("ListaNombresProductos", f"='02_Parametros'!$F$2:$F${1 + len(nombres_unicos)}")
workbook.define_name("ListaCategorias", "='02_Parametros'!$B$18:$B$23")
workbook.define_name("ListaGeneros", "='02_Parametros'!$E$18:$E$22")
workbook.define_name("ListaClientesNombres", "='04_Clientes'!$B$2:$B$62")
workbook.define_name("ListaVendedoresNombres", "='05_Vendedores'!$B$2:$B$7")
workbook.define_name("ListaMetodosNombres", "='06_MetodosPago'!$B$2:$B$4")

workbook.close()
print(OUT_XLSX)
print(f"Ventas: {len(ventas)} lineas, {total_tickets} tickets, ${total_ventas:,.2f}")
print(f"Utilidad: ${total_utilidad:,.2f}, margen {margen_total:.2%}")
