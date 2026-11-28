"""
Declaración Inteligente de Impuestos con Agentes de IA
Khipus.ai - AI Hackathon - Proyecto Final
Autor: Jorge Miguel Flores Medina

Aplicación web que coordina 6 agentes (ver agentes.py) para leer las facturas de una gestión,
clasificarlas, validar su relación con el rubro, liquidar IVA e IT mes a mes y redactar un
informe de planificación tributaria. El resultado se descarga en Excel.
"""

import io
import os
from datetime import datetime

from dotenv import load_dotenv
from flask import Flask, render_template_string, request, send_file, session
from openai import OpenAI
from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, PieChart, Reference
from openpyxl.styles import Alignment, Font, PatternFill

from agentes import AgenteCoordinador

load_dotenv()

AZURE_OPENAI_API_KEY = os.getenv("AZURE_OPENAI_API_KEY", "")
AZURE_OPENAI_API_BASE = os.getenv(
    "AZURE_OPENAI_API_BASE", "https://khipus-ai-dev-chmrq-resource.openai.azure.com/openai/v1")
AZURE_OPENAI_CHAT_DEPLOYMENT = os.getenv("AZURE_OPENAI_CHAT_DEPLOYMENT", "gpt-4.1-mini")
MAX_FILES = 100

app = Flask(__name__)
app.secret_key = os.getenv("FLASK_SECRET_KEY", os.urandom(24))
app.config["MAX_CONTENT_LENGTH"] = 60 * 1024 * 1024
RESULTS = {}


def get_client():
    if not AZURE_OPENAI_API_KEY or AZURE_OPENAI_API_KEY.startswith("YOUR_"):
        raise RuntimeError("Configura AZURE_OPENAI_API_KEY en el archivo .env")
    return OpenAI(api_key=AZURE_OPENAI_API_KEY, base_url=AZURE_OPENAI_API_BASE.rstrip("/") + "/", max_retries=5)


# ---------------------------------------------------------------- Excel
HEADER_FILL = PatternFill("solid", fgColor="1F4E78")
MONEY = "#,##0.00"


def _sheet(ws, nombre, titulo, columnas, filas, totalizar=()):
    ws.title = nombre
    ws.append([titulo])
    ws["A1"].font = Font(bold=True, size=12)
    ws.append([])
    ws.append([c[0] for c in columnas])
    for cell in ws[3]:
        cell.fill, cell.font = HEADER_FILL, Font(bold=True, color="FFFFFF")
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for i, f in enumerate(filas, start=1):
        ws.append([i if k == "#" else f.get(k, "") for _, k in columnas])
    first, last = 4, 3 + len(filas)
    if filas and totalizar:
        ws.append(["TOTALES"] + [""] * (len(columnas) - 1))
        for idx, (_, k) in enumerate(columnas, start=1):
            if k in totalizar:
                col = ws.cell(row=3, column=idx).column_letter
                ws.cell(row=last + 1, column=idx, value=f"=SUM({col}{first}:{col}{last})")
        for cell in ws[last + 1]:
            cell.font = Font(bold=True)
    money_keys = {"importe_total", "iva", "credito_computable", "ventas", "debito", "compras", "credito",
                  "credito_no_computable", "saldo_anterior", "iva_pagar", "saldo_siguiente", "it", "total_pagar"}
    for row in ws.iter_rows(min_row=first, max_row=ws.max_row):
        for cell in row:
            if columnas[cell.column - 1][1] in money_keys:
                cell.number_format = MONEY
    for idx, (name, _) in enumerate(columnas, start=1):
        ws.column_dimensions[ws.cell(row=3, column=idx).column_letter].width = max(11, min(42, len(name) + 6))
    ws.row_dimensions[3].height = 32


def _graficos_resumen(ws, n):
    """Gráfico de barras (débito vs. crédito) con línea de IVA a pagar, debajo del resumen mensual."""
    first, last = 4, 3 + n
    cats = Reference(ws, min_col=1, min_row=first, max_row=last)
    bar = BarChart()
    bar.type, bar.grouping = "col", "clustered"
    bar.title, bar.y_axis.title = "IVA mes a mes (Bs)", "Bs"
    for col in (3, 5):  # Débito fiscal, Crédito computable
        bar.add_data(Reference(ws, min_col=col, min_row=3, max_row=last), titles_from_data=True)
    bar.set_categories(cats)
    line = LineChart()
    for col in (8, 10):  # IVA a pagar, IT
        line.add_data(Reference(ws, min_col=col, min_row=3, max_row=last), titles_from_data=True)
    for serie in line.series:
        serie.smooth = False
    bar += line
    bar.height, bar.width = 9, 22
    ws.add_chart(bar, f"A{last + 4}")


def _hoja_iue(ws, res):
    iue = res["totales"]["iue"]
    ws.column_dimensions["A"].width, ws.column_dimensions["B"].width = 62, 18
    ws.append([f"IUE preliminar - gestión {res['gestion']} - NIT {res['nit']}"])
    ws["A1"].font = Font(bold=True, size=12)
    ws.append([])
    filas = [("Ingresos netos (ventas sin débito fiscal IVA)", iue["ingresos_netos"]),
             ("(-) Compras deducibles del rubro (sin crédito fiscal IVA)", iue["costos_deducibles"]),
             ("(-) IT pagado en la gestión (gasto deducible)", iue["it_deducible"]),
             ("Utilidad neta estimada", iue["utilidad"]),
             ("IUE estimado (25 %)", iue["iue"]),
             ("IT de la gestión siguiente cubierto por el IUE (con ventas similares)", iue["it_compensable"])]
    for nombre, valor in filas:
        ws.append([nombre, valor])
        ws.cell(row=ws.max_row, column=2).number_format = MONEY
        if nombre.startswith(("Utilidad", "IUE")):
            ws.cell(row=ws.max_row, column=1).font = ws.cell(row=ws.max_row, column=2).font = Font(bold=True)
    ws.append([])
    ws.append(["Estimación preliminar con la información de las facturas: no incluye sueldos, depreciaciones, "
               "previsiones ni otros gastos. Las compras que no aplican al rubro o son dudosas no se deducen."])
    ws.cell(row=ws.max_row, column=1).alignment = Alignment(wrap_text=True)
    ws.row_dimensions[ws.max_row].height = 45
    ws.append([])
    ws.append(["Composición de las compras (Agente Normativo)", "Bs"])
    inicio = ws.max_row + 1
    for etiqueta, k in (("Aplican al rubro", "SI"), ("No aplican", "NO"), ("Dudosas", "DUDOSO")):
        ws.append([etiqueta, res["composicion"][k]])
        ws.cell(row=ws.max_row, column=2).number_format = MONEY
    pie = PieChart()
    pie.title = "Compras según el Agente Normativo"
    pie.add_data(Reference(ws, min_col=2, min_row=inicio - 1, max_row=inicio + 2), titles_from_data=True)
    pie.set_categories(Reference(ws, min_col=1, min_row=inicio, max_row=inicio + 2))
    pie.height, pie.width = 8, 12
    ws.add_chart(pie, f"D{inicio - 1}")


def build_excel(res):
    wb = Workbook()
    cab = f"NIT {res['nit']} - Rubro: {res['rubro']} - Gestión {res['gestion']}"
    _sheet(wb.active, "Resumen mensual", f"Resumen mensual IVA-IT - {cab}",
           [("Mes", "mes"), ("Ventas", "ventas"), ("Débito fiscal", "debito"), ("Compras", "compras"),
            ("Crédito fiscal computable", "credito"), ("Crédito NO computable", "credito_no_computable"),
            ("Saldo a favor anterior", "saldo_anterior"), ("IVA a pagar", "iva_pagar"),
            ("Saldo a favor siguiente", "saldo_siguiente"), ("IT 3%", "it"), ("Total a pagar (IVA+IT)", "total_pagar")],
           res["meses"], totalizar=("ventas", "debito", "compras", "credito", "credito_no_computable",
                                    "iva_pagar", "it", "total_pagar"))
    _graficos_resumen(wb.active, len(res["meses"]))
    _hoja_iue(wb.create_sheet("IUE preliminar"), res)
    compras = [r for r in res["filas"] if r["tipo"] == "COMPRA" and r["valida"]]
    ventas = [r for r in res["filas"] if r["tipo"] == "VENTA" and r["valida"]]
    _sheet(wb.create_sheet(), "Libro de Compras", f"Libro de Compras - {cab}",
           [("Nº", "#"), ("Fecha", "fecha"), ("NIT proveedor", "nit_emisor"), ("Razón social", "razon_social_emisor"),
            ("Nº factura", "numero_factura"), ("Cód. autorización / CUF", "codigo_autorizacion"),
            ("Descripción", "descripcion"), ("Categoría", "categoria"), ("Importe total", "importe_total"),
            ("IVA 13%", "iva"), ("¿Aplica al rubro?", "aplica_rubro"), ("Motivo (Agente Normativo)", "motivo_rubro"),
            ("Crédito computable", "credito_computable")],
           compras, totalizar=("importe_total", "iva", "credito_computable"))
    _sheet(wb.create_sheet(), "Libro de Ventas", f"Libro de Ventas - {cab}",
           [("Nº", "#"), ("Fecha", "fecha"), ("NIT/CI cliente", "nit_cliente"),
            ("Razón social cliente", "razon_social_cliente"), ("Nº factura", "numero_factura"),
            ("Cód. autorización / CUF", "codigo_autorizacion"), ("Descripción", "descripcion"),
            ("Importe total", "importe_total"), ("Débito fiscal 13%", "iva")],
           ventas, totalizar=("importe_total", "iva"))
    otras = [r for r in res["filas"] if not r["valida"]]
    _sheet(wb.create_sheet(), "Excluidas o para revisar", f"Facturas excluidas o para revisar - {cab}",
           [("Nº", "#"), ("Archivo", "archivo"), ("Tipo", "tipo"), ("Fecha", "fecha"), ("NIT emisor", "nit_emisor"),
            ("NIT cliente", "nit_cliente"), ("Importe total", "importe_total"), ("Observaciones", "observaciones")],
           otras)
    ws = wb.create_sheet("Informe y bitácora")
    ws.column_dimensions["A"].width = 26
    ws.column_dimensions["B"].width = 110
    ws.append(["Informe de planificación tributaria (Agente Coordinador)"])
    ws["A1"].font = Font(bold=True, size=12)
    for linea in res["informe"].splitlines():
        if linea.strip():
            ws.append(["", linea.strip()])
    ws.append([])
    ws.append(["Hallazgos del Agente Verificador"])
    ws.cell(row=ws.max_row, column=1).font = Font(bold=True, size=12)
    for h in res["hallazgos"] or ["Sin hallazgos."]:
        ws.append(["", h])
    ws.append([])
    ws.append(["Bitácora de agentes"])
    ws.cell(row=ws.max_row, column=1).font = Font(bold=True, size=12)
    for p in res["bitacora"]:
        ws.append([f"{p['hora']} {p['agente']}", p["mensaje"]])
    for row in ws.iter_rows():
        for cell in row:
            cell.alignment = Alignment(wrap_text=True, vertical="top")
    out = io.BytesIO()
    wb.save(out)
    out.seek(0)
    return out


# ---------------------------------------------------------------- Web
PAGE = """
<!doctype html>
<html lang="es">
<head>
<meta charset="utf-8">
<title>Declaración Inteligente de Impuestos</title>
<style>
  body { font-family: Segoe UI, Arial, sans-serif; background:#f4f6f9; margin:0; color:#1d2733; }
  header { background:#1F4E78; color:white; padding:18px 32px; }
  header h1 { margin:0; font-size:24px; } header p { margin:4px 0 0; opacity:.85; }
  main { max-width:1250px; margin:22px auto; padding:0 16px; }
  .card { background:white; border-radius:10px; padding:18px 22px; box-shadow:0 1px 4px rgba(0,0,0,.08); margin-bottom:18px; }
  h2 { font-size:18px; margin:0 0 12px; color:#1F4E78; }
  .grid { display:flex; gap:18px; flex-wrap:wrap; }
  label { font-weight:600; display:block; margin:8px 0 5px; }
  input[type=text], input[type=number] { padding:8px; width:240px; border:1px solid #c5ccd6; border-radius:6px; }
  button, .btn { background:#1F4E78; color:white; border:0; padding:10px 18px; border-radius:6px; cursor:pointer;
                 font-size:15px; text-decoration:none; display:inline-block; margin-top:12px; }
  .btn-green { background:#217346; }
  table { width:100%; border-collapse:collapse; font-size:12.5px; }
  th { background:#1F4E78; color:white; padding:7px; text-align:left; position:sticky; top:0; }
  td { padding:6px 7px; border-bottom:1px solid #e3e7ec; vertical-align:top; }
  td.n { text-align:right; white-space:nowrap; }
  tr.total td { font-weight:700; background:#eef3f8; }
  .tag { padding:2px 7px; border-radius:10px; font-weight:700; font-size:11px; white-space:nowrap; }
  .COMPRA { background:#dbeafe; color:#1e40af; } .VENTA { background:#dcfce7; color:#166534; }
  .REVISAR, .ERROR, .NO { background:#fee2e2; color:#991b1b; } .SI { background:#dcfce7; color:#166534; }
  .DUDOSO { background:#fef3c7; color:#92400e; }
  .boxes { display:flex; gap:12px; flex-wrap:wrap; }
  .box { flex:1; min-width:150px; background:#f8fafc; border-radius:8px; padding:10px 14px; font-size:13px; }
  .box b { font-size:19px; display:block; }
  .log { font-family: Consolas, monospace; font-size:12.5px; background:#0f172a; color:#d1e7ff; border-radius:8px; padding:12px 14px; }
  .log div { margin:3px 0; } .log span { color:#7dd3fc; }
  .informe { white-space:pre-wrap; line-height:1.5; font-size:14px; }
  .error { color:#991b1b; font-weight:600; } .note { font-size:12.5px; color:#5b6573; }
  .scroll { max-height:460px; overflow:auto; }
  ul.h { margin:0; padding-left:18px; font-size:13px; }
  .charts { display:flex; gap:20px; flex-wrap:wrap; align-items:center; }
  .chart-wide { flex:2; min-width:520px; height:320px; } .chart-small { flex:1; min-width:280px; height:320px; }
</style>
</head>
<body>
<header>
  <h1>Declaración Inteligente de Impuestos con Agentes de IA</h1>
  <p>IVA e IT de micronegocios · Khipus.ai AI Hackathon · Jorge Miguel Flores Medina</p>
</header>
<main>
  <div class="card">
    <form method="post" action="/procesar" enctype="multipart/form-data">
      <div class="grid">
        <div><label>NIT de la empresa</label><input type="text" name="nit" value="{{ f.nit }}" required placeholder="Ej. 1234567019"></div>
        <div><label>Rubro o actividad</label><input type="text" name="rubro" value="{{ f.rubro }}" required placeholder="Ej. Taller de reparación de computadoras"></div>
        <div><label>Gestión</label><input type="number" name="gestion" value="{{ f.gestion }}" required min="2000" max="2100"></div>
      </div>
      <label>Facturas de la gestión (PDF, JPG o PNG, hasta {{ max_files }})</label>
      <input type="file" name="facturas" multiple required accept=".pdf,.png,.jpg,.jpeg,.webp">
      <br><button type="submit">Procesar con los agentes de IA</button>
    </form>
    <p class="note">Seis agentes trabajan en cadena: Lector → Clasificador → Normativo → Verificador → Calculador → Coordinador.
      Para unas 50 facturas el proceso tarda entre 1 y 2 minutos. El resultado es orientativo: el contador debe revisarlo antes de declarar.</p>
    {% if error %}<p class="error">{{ error }}</p>{% endif %}
  </div>

  {% if r %}
  <div class="card">
    <h2>Bitácora de los agentes</h2>
    <div class="log">{% for p in r.bitacora %}<div>{{ p.hora }} <span>[{{ p.agente }}]</span> {{ p.mensaje }}</div>{% endfor %}</div>
  </div>

  <div class="card">
    <h2>Gestión {{ r.gestion }} · {{ r.rubro }}</h2>
    <div class="boxes">
      <div class="box">Ventas<b>Bs {{ "{:,.2f}".format(r.totales.ventas) }}</b>Débito fiscal Bs {{ "{:,.2f}".format(r.totales.debito) }}</div>
      <div class="box">Crédito fiscal computable<b>Bs {{ "{:,.2f}".format(r.totales.credito) }}</b>Compras del rubro</div>
      <div class="box">Crédito NO computable<b>Bs {{ "{:,.2f}".format(r.totales.credito_no_computable) }}</b>Compras ajenas al rubro o dudosas</div>
      <div class="box">IVA a pagar<b>Bs {{ "{:,.2f}".format(r.totales.iva_pagar) }}</b>Saldo a favor final Bs {{ "{:,.2f}".format(r.totales.saldo_final) }}</div>
      <div class="box">IT 3%<b>Bs {{ "{:,.2f}".format(r.totales.it) }}</b>Total IVA + IT Bs {{ "{:,.2f}".format(r.totales.total_pagar) }}</div>
      <div class="box">IUE estimado (25%)<b>Bs {{ "{:,.2f}".format(r.totales.iue.iue) }}</b>Compensable con IT siguiente gestión</div>
    </div>
    <a class="btn btn-green" href="/descargar">Descargar Excel (resumen, libros, observaciones e informe)</a>
  </div>

  <div class="card">
    <h2>Gráficos de la gestión</h2>
    <div class="charts">
      <div class="chart-wide"><canvas id="chartMeses"></canvas></div>
      <div class="chart-small"><canvas id="chartCompras"></canvas></div>
    </div>
  </div>

  <div class="card">
    <h2>Liquidación mensual (Agente Calculador)</h2>
    <table>
      <tr><th>Mes</th><th>Ventas</th><th>Débito</th><th>Compras</th><th>Crédito computable</th><th>Crédito no computable</th>
          <th>Saldo a favor anterior</th><th>IVA a pagar</th><th>Saldo a favor siguiente</th><th>IT 3%</th><th>Total a pagar</th></tr>
      {% for m in r.meses %}
      <tr><td>{{ m.mes }}</td>{% for k in ['ventas','debito','compras','credito','credito_no_computable','saldo_anterior','iva_pagar','saldo_siguiente','it','total_pagar'] %}<td class="n">{{ "{:,.2f}".format(m[k]) }}</td>{% endfor %}</tr>
      {% endfor %}
      <tr class="total"><td>TOTAL</td>{% for k in ['ventas','debito','compras','credito','credito_no_computable'] %}<td class="n">{{ "{:,.2f}".format(r.totales[k]) }}</td>{% endfor %}<td></td><td class="n">{{ "{:,.2f}".format(r.totales.iva_pagar) }}</td><td></td><td class="n">{{ "{:,.2f}".format(r.totales.it) }}</td><td class="n">{{ "{:,.2f}".format(r.totales.total_pagar) }}</td></tr>
    </table>
  </div>

  <div class="card">
    <h2>IUE preliminar de la gestión (Agente Calculador)</h2>
    <table style="max-width:640px">
      <tr><td>Ingresos netos (ventas sin débito fiscal IVA)</td><td class="n">{{ "{:,.2f}".format(r.totales.iue.ingresos_netos) }}</td></tr>
      <tr><td>(−) Compras deducibles del rubro (sin crédito fiscal IVA)</td><td class="n">{{ "{:,.2f}".format(r.totales.iue.costos_deducibles) }}</td></tr>
      <tr><td>(−) IT pagado en la gestión (gasto deducible)</td><td class="n">{{ "{:,.2f}".format(r.totales.iue.it_deducible) }}</td></tr>
      <tr class="total"><td>Utilidad neta estimada</td><td class="n">{{ "{:,.2f}".format(r.totales.iue.utilidad) }}</td></tr>
      <tr class="total"><td>IUE estimado (25 %)</td><td class="n">{{ "{:,.2f}".format(r.totales.iue.iue) }}</td></tr>
      <tr><td>IT de la gestión siguiente cubierto por el IUE (con ventas similares)</td><td class="n">{{ "{:,.2f}".format(r.totales.iue.it_compensable) }}</td></tr>
    </table>
    <p class="note">Estimación preliminar con la información de las facturas: no incluye sueldos, depreciaciones,
      previsiones ni otros gastos de los estados financieros. Las compras que no aplican o son dudosas no se deducen.</p>
  </div>

  <div class="card">
    <h2>Informe de planificación tributaria (Agente Coordinador)</h2>
    <div class="informe">{{ r.informe }}</div>
  </div>

  <div class="card">
    <h2>Hallazgos del Agente Verificador ({{ r.hallazgos|length }})</h2>
    {% if r.hallazgos %}<ul class="h">{% for h in r.hallazgos %}<li>{{ h }}</li>{% endfor %}</ul>{% else %}<p>Sin hallazgos.</p>{% endif %}
  </div>

  <div class="card">
    <h2>Facturas procesadas ({{ r.filas|length }})</h2>
    <div class="scroll"><table>
      <tr><th>Archivo</th><th>Tipo</th><th>Fecha</th><th>Nº</th><th>Emisor</th><th>Descripción</th><th>Total Bs</th><th>IVA</th><th>¿Aplica al rubro?</th><th>Motivo / observaciones</th></tr>
      {% for x in r.filas %}
      <tr><td>{{ x.archivo }}</td><td><span class="tag {{ x.tipo }}">{{ x.tipo }}</span>{% if x.tipo in ['COMPRA','VENTA'] and not x.valida %}<br><span class="tag REVISAR">EXCLUIDA</span>{% endif %}</td>
        <td>{{ x.fecha }}</td><td>{{ x.numero_factura }}</td><td>{{ x.razon_social_emisor }}</td><td>{{ x.descripcion }}</td>
        <td class="n">{{ "{:,.2f}".format(x.importe_total) }}</td><td class="n">{{ "{:,.2f}".format(x.iva) }}</td>
        <td>{% if x.aplica_rubro != '-' %}<span class="tag {{ x.aplica_rubro }}">{{ x.aplica_rubro }}</span>{% endif %}</td>
        <td>{{ x.motivo_rubro }} {{ x.observaciones }}</td></tr>
      {% endfor %}
    </table></div>
  </div>
  <script src="https://cdn.jsdelivr.net/npm/chart.js@4.4.1/dist/chart.umd.min.js"></script>
  <script>
    const meses = {{ r.meses|tojson }};
    const etiquetas = meses.map(m => m.mes.slice(0, 3));
    new Chart(document.getElementById('chartMeses'), {
      data: { labels: etiquetas, datasets: [
        { type: 'bar', label: 'Débito fiscal', data: meses.map(m => m.debito), backgroundColor: '#1F4E78' },
        { type: 'bar', label: 'Crédito computable', data: meses.map(m => m.credito), backgroundColor: '#5B9BD5' },
        { type: 'line', label: 'IVA a pagar', data: meses.map(m => m.iva_pagar), borderColor: '#C00000', backgroundColor: '#C00000', tension: .25 },
        { type: 'line', label: 'IT 3%', data: meses.map(m => m.it), borderColor: '#ED7D31', backgroundColor: '#ED7D31', borderDash: [5, 4], tension: .25 } ] },
      options: { maintainAspectRatio: false, plugins: { title: { display: true, text: 'IVA e IT mes a mes (Bs)' } } }
    });
    const comp = {{ r.composicion|tojson }};
    new Chart(document.getElementById('chartCompras'), {
      type: 'doughnut',
      data: { labels: ['Aplican al rubro', 'No aplican', 'Dudosas'],
              datasets: [{ data: [comp.SI, comp.NO, comp.DUDOSO], backgroundColor: ['#217346', '#C00000', '#F4B400'] }] },
      options: { maintainAspectRatio: false, plugins: { title: { display: true, text: 'Compras según el Agente Normativo (Bs)' } } }
    });
  </script>
  {% endif %}
</main>
</body>
</html>
"""


def _form():
    return {"nit": session.get("nit", ""), "rubro": session.get("rubro", ""),
            "gestion": session.get("gestion", datetime.now().year - 1)}


@app.route("/")
def home():
    return render_template_string(PAGE, r=None, f=_form(), max_files=MAX_FILES, error=None)


@app.route("/procesar", methods=["POST"])
def procesar():
    nit = "".join(ch for ch in request.form.get("nit", "") if ch.isdigit())
    rubro = request.form.get("rubro", "").strip()[:120]
    try:
        gestion = int(request.form.get("gestion", ""))
    except ValueError:
        gestion = datetime.now().year - 1
    session.update(nit=nit, rubro=rubro, gestion=gestion)
    archivos = [(f.filename, f.read()) for f in request.files.getlist("facturas") if f.filename][:MAX_FILES]
    try:
        coordinador = AgenteCoordinador(get_client(), AZURE_OPENAI_CHAT_DEPLOYMENT)
        resultado = coordinador.ejecutar(archivos, nit, rubro, gestion)
    except Exception as exc:
        return render_template_string(PAGE, r=None, f=_form(), max_files=MAX_FILES, error=f"Error: {exc}")
    resultado["composicion"] = {k: round(sum(x["importe_total"] for x in resultado["filas"]
                                             if x["tipo"] == "COMPRA" and x["valida"] and x["aplica_rubro"] == k), 2)
                                 for k in ("SI", "NO", "DUDOSO")}
    sid = session.setdefault("id", os.urandom(8).hex())
    RESULTS[sid] = resultado
    return render_template_string(PAGE, r=resultado, f=_form(), max_files=MAX_FILES, error=None)


@app.route("/descargar")
def descargar():
    res = RESULTS.get(session.get("id", ""))
    if not res:
        return render_template_string(PAGE, r=None, f=_form(), max_files=MAX_FILES,
                                      error="Primero procesa las facturas.")
    return send_file(build_excel(res), as_attachment=True,
                     download_name=f"declaracion_{res['gestion']}_NIT{res['nit']}.xlsx",
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


if __name__ == "__main__":
    app.run(host="127.0.0.1", port=5000, debug=False)
