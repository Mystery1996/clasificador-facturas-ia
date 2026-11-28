"""
Genera las facturas FICTICIAS (sin valor fiscal) de una gestión completa de un micronegocio,
para demostrar el sistema multi-agente.

Micronegocio: taller de reparación de computadoras "TECNOSERVICE JF (EJEMPLO)", NIT 1234567019.
Incluye: ventas de cada mes, compras del rubro, compras personales que NO aplican al rubro,
una factura duplicada, una de otra gestión y una emitida a otro NIT.

Uso:  python generar_facturas_ejemplo.py   (crea la carpeta facturas_ejemplo/)
"""
import random
import sys
from pathlib import Path

from PIL import Image, ImageDraw, ImageFont
from reportlab.lib.pagesizes import letter
from reportlab.pdfgen import canvas

OUT = Path(sys.argv[1]) if len(sys.argv) > 1 else Path(__file__).parent / "facturas_ejemplo"
OUT.mkdir(parents=True, exist_ok=True)
for old in OUT.iterdir():
    old.unlink()
random.seed(2025)

EMPRESA = ("TECNOSERVICE JF (EJEMPLO)", "1234567019")
CLIENTES = [("COMERCIAL LOS ANDES SRL", "3021456017"), ("FARMACIA SALUD TOTAL", "4455667012"),
            ("COLEGIO SAN MARTÍN", "1029384016"), ("ESTUDIO JURÍDICO ROCA", "6677889015"),
            ("CLÍNICA DENTAL SONRISAS", "2233445018"), ("CARLOS MENDOZA", "5544332")]
PROV = {
    "alquiler": ("INMOBILIARIA ORIENTE DEMO", "1011121314"),
    "luz": ("DISTRIBUIDORA ELÉCTRICA DEMO S.A.", "1023456028"),
    "telefonia": ("TELECOMUNICACIONES DEMO S.A.", "1020304050"),
    "repuestos": ("IMPORTADORA DIGITAL DEMO", "3344556019"),
    "herramientas": ("TECNOEQUIPOS DEMO SRL", "4433221017"),
    "combustible": ("ESTACIÓN DE SERVICIO DEMO", "7788990011"),
    "super": ("SUPERMERCADO FAMILIAR DEMO", "8899001122"),
    "ropa": ("BOUTIQUE MODA DEMO", "9900112233"),
    "jugueteria": ("JUGUETERÍA MUNDO FELIZ DEMO", "1122334455"),
    "restaurante": ("RESTAURANTE EL PATIO DEMO", "2211334466"),
    "viajes": ("AGENCIA DE VIAJES DEMO", "3322114477"),
}
facturas = []
num = {"venta": 1000}


def add(tipo, archivo, emisor, cliente, fecha, items, numero=None, fmt="pdf"):
    if numero is None:
        num.setdefault(emisor[1], random.randint(100, 9000))
        num[emisor[1]] += random.randint(1, 40)
        numero = num[emisor[1]]
    cuf = "EJ" + "".join(random.choice("0123456789ABCDEF") for _ in range(18))
    facturas.append(dict(archivo=f"{archivo}.{fmt}", emisor=emisor, cliente=cliente, fecha=fecha,
                         items=items, numero=numero, cuf=cuf, fmt=fmt))
    return facturas[-1]


VENTAS_MES = [(1800, 2400), (3200, 4100), (3500, 2900), (2100, 1900), (2300, 2600), (2000, 2200),
              (1900, 2500), (2400, 2100), (2600, 2300), (2500, 2800), (3100, 2900), (3900, 4400)]
SERVICIOS = ["Mantenimiento preventivo de equipos", "Reparación de laptop (cambio de pantalla)",
             "Instalación de red y cableado", "Formateo e instalación de software",
             "Reparación de impresoras", "Soporte técnico mensual"]

for m in range(1, 13):
    mm = f"{m:02d}"
    for k, monto in enumerate(VENTAS_MES[m - 1]):
        cli = random.choice(CLIENTES)
        add("venta", f"2025_{mm}_venta_{k + 1}", EMPRESA, cli, f"{5 + 12 * k:02d}/{mm}/2025",
            [(random.choice(SERVICIOS), 1, float(monto))])
    add("compra", f"2025_{mm}_compra_alquiler", PROV["alquiler"], EMPRESA, f"02/{mm}/2025",
        [("Alquiler de local comercial (taller)", 1, 1500.00)])
    add("compra", f"2025_{mm}_compra_luz", PROV["luz"], EMPRESA, f"10/{mm}/2025",
        [("Consumo de energía eléctrica del local", 1, round(random.uniform(180, 320), 2))])
    if m % 3 == 0:
        add("compra", f"2025_{mm}_compra_internet", PROV["telefonia"], EMPRESA, f"12/{mm}/2025",
            [("Servicio de internet empresarial (trimestre)", 1, 540.00)])
    if m in (1, 2, 4, 5, 7, 8, 10, 11):
        add("compra", f"2025_{mm}_compra_repuestos", PROV["repuestos"], EMPRESA, f"15/{mm}/2025",
            [("Discos SSD 480GB", random.randint(2, 5), 290.00), ("Memorias RAM 8GB", random.randint(2, 4), 185.00),
             ("Pasta térmica", 3, 25.00)])
    if m in (3, 6, 9):
        add("compra", f"2025_{mm}_compra_combustible", PROV["combustible"], EMPRESA, f"20/{mm}/2025",
            [("Gasolina especial (litros)", 40, 3.74)], fmt="png")

add("compra", "2025_03_compra_herramientas", PROV["herramientas"], EMPRESA, "18/03/2025",
    [("Estación de soldadura y retrabajo SMD", 1, 3900.00), ("Osciloscopio digital", 1, 2600.00)])
add("compra", "2025_09_compra_herramientas", PROV["herramientas"], EMPRESA, "08/09/2025",
    [("Kit de destornilladores de precisión", 2, 180.00), ("Multímetro digital", 1, 240.00)])

# Compras personales o familiares (no deberían generar crédito fiscal)
add("compra", "2025_04_compra_supermercado", PROV["super"], EMPRESA, "26/04/2025",
    [("Compra de víveres para el hogar", 1, 860.40)])
add("compra", "2025_07_compra_supermercado", PROV["super"], EMPRESA, "27/07/2025",
    [("Compra de víveres para el hogar", 1, 912.70)])
add("compra", "2025_05_compra_ropa", PROV["ropa"], EMPRESA, "11/05/2025",
    [("Vestido de fiesta", 1, 650.00), ("Zapatos de vestir", 1, 480.00)])
add("compra", "2025_08_compra_jugueteria", PROV["jugueteria"], EMPRESA, "06/08/2025",
    [("Juguetes para el día del niño", 1, 520.00)])
add("compra", "2025_12_compra_restaurante", PROV["restaurante"], EMPRESA, "24/12/2025",
    [("Cena familiar de Navidad", 1, 740.00)])
add("compra", "2025_10_compra_viaje", PROV["viajes"], EMPRESA, "14/10/2025",
    [("Paquete turístico Samaipata 3 días (2 personas)", 1, 1980.00)])

# Casos para el Agente Verificador
original = next(f for f in facturas if f["archivo"].startswith("2025_05_compra_repuestos"))
dup = dict(original, archivo="2025_05_compra_repuestos_COPIA.pdf")
facturas.append(dup)
add("compra", "2024_12_compra_repuestos_otra_gestion", PROV["repuestos"], EMPRESA, "28/12/2024",
    [("Fuente de poder 500W", 2, 310.00)])
add("compra", "2025_06_compra_a_nombre_de_otro_NIT", PROV["repuestos"], ("JUAN PÉREZ", "7654321"), "21/06/2025",
    [("Teclado y mouse inalámbrico", 1, 260.00)])


def lineas(f):
    total = round(sum(q * p for _, q, p in f["items"]), 2)
    ls = ["FACTURA", "*** FACTURA DE EJEMPLO - SIN VALOR FISCAL - DATOS FICTICIOS ***", "",
          f"Emisor: {f['emisor'][0]}", f"NIT emisor: {f['emisor'][1]}", f"Factura Nº: {f['numero']}",
          f"Código de autorización (CUF): {f['cuf']}", f"Fecha de emisión: {f['fecha']}", "",
          f"Nombre/Razón social cliente: {f['cliente'][0]}", f"NIT/CI cliente: {f['cliente'][1]}", "", "Detalle:"]
    ls += [f"  {d}  |  Cant: {q}  |  P. unit: {p:,.2f}  |  Subtotal: {q * p:,.2f}" for d, q, p in f["items"]]
    ls += ["", f"IMPORTE TOTAL Bs: {total:,.2f}", f"Importe base para crédito fiscal Bs: {total:,.2f}", "",
           "Documento generado para la demostración del proyecto Khipus.ai AI Hackathon."]
    return ls


def pdf(f):
    c = canvas.Canvas(str(OUT / f["archivo"]), pagesize=letter)
    y = 740
    for i, line in enumerate(lineas(f)):
        c.setFont("Helvetica-Bold" if i in (0, 1) or line.startswith("IMPORTE TOTAL") else "Helvetica",
                  16 if i == 0 else 10)
        c.drawString(60, y, line)
        y -= 22 if i == 0 else 16
    c.save()


def png(f):
    img = Image.new("RGB", (1000, 660), "white")
    d = ImageDraw.Draw(img)
    try:
        font, bold = ImageFont.truetype("DejaVuSans.ttf", 20), ImageFont.truetype("DejaVuSans-Bold.ttf", 22)
    except OSError:
        font = bold = ImageFont.load_default()
    y = 30
    for i, line in enumerate(lineas(f)):
        d.text((40, y), line, fill="black", font=bold if i in (0, 1) or line.startswith("IMPORTE") else font)
        y += 30
    img.save(OUT / f["archivo"])


for f in facturas:
    (png if f["fmt"] == "png" else pdf)(f)
print(f"{len(facturas)} facturas generadas en {OUT}")
