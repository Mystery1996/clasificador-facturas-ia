# Declaración Inteligente de Impuestos con Agentes de IA

**Khipus.ai AI Hackathon - Proyecto Final**
**Autor:** Jorge Miguel Flores Medina, Contador Público Autorizado
**Tema:** Business Productivity and Automation

Sistema **multi-agente** que lee las facturas de una gestión completa de un micronegocio, las clasifica, verifica si cada compra se vincula con el rubro (crédito fiscal), liquida el **IVA** y el **IT** mes a mes, estima el **IUE** de la gestión y redacta un **informe de planificación tributaria**. Todo se descarga en un Excel.

## El problema

En Bolivia, los contadores y los micronegocios dedican muchas horas a transcribir facturas, armar los Libros de Compras y Ventas y liquidar el IVA y el IT de cada mes. Además, es común que se mezclen gastos personales con los del negocio: esas facturas **no generan crédito fiscal** (Ley 843, art. 8) y, si se computan, provocan observaciones del SIN. Sin una visión de toda la gestión, tampoco se planifican las compras para optimizar los impuestos.

## La solución: 6 agentes

| Agente | Tipo | Qué hace |
|---|---|---|
| 1. **Lector** | IA generativa (visión) | Extrae NIT, razón social, número, código de autorización, fecha, importe y detalle de cada factura (PDF o foto). Lee varias en paralelo. |
| 2. **Clasificador** | Reglas | Separa compras y ventas comparando el NIT y valida cada factura: datos obligatorios, gestión correcta, a nombre de la empresa. |
| 3. **Normativo** | IA + normativa | Con la Ley 843 como referencia, decide si cada compra se vincula con el rubro (SÍ / NO / DUDOSO) y explica el motivo. Solo el "SÍ" genera crédito fiscal. |
| 4. **Calculador** | Reglas | Liquida mes a mes: débito, crédito computable y no computable, IVA a pagar, arrastre del saldo a favor e IT 3 %. Estima el IUE (25 %) de la gestión y cuánto IT del año siguiente compensaría. |
| 5. **Verificador** | Reglas | Detecta facturas duplicadas, diferencias entre el detalle y el total, lecturas de baja confianza y casos dudosos; recalcula los totales para verificar la liquidación. |
| 6. **Coordinador** | IA + orquestación | Reparte las tareas, junta los resultados, deja una bitácora de cada paso y redacta el informe de planificación tributaria. |

**Principio de diseño:** la IA se usa donde aporta (leer documentos variados y razonar sobre el rubro), y los cálculos fiscales se hacen con reglas determinísticas, para que sean exactos, explicables y auditables.

## Resultado

- En pantalla: bitácora de los agentes, resumen anual, gráficos (IVA e IT mes a mes y composición de las compras), liquidación mensual, IUE preliminar, informe de planificación, hallazgos y detalle de cada factura.
- En Excel: *Resumen mensual* con gráfico, *IUE preliminar* con gráfico de torta, *Libro de Compras* (con "¿Aplica al rubro?" y el motivo), *Libro de Ventas*, *Excluidas o para revisar* e *Informe y bitácora*.

## Tecnologías

| Componente | Uso |
|---|---|
| Azure OpenAI `gpt-4.1-mini` (endpoint v1) | Agentes Lector (texto y visión), Normativo y Coordinador |
| `openai` (Python SDK) + JSON mode | Llamadas al modelo con salida estructurada |
| Arquitectura multi-agente en Python | Orquestación propia (`agentes.py`), ejecución en paralelo con `ThreadPoolExecutor` |
| `Flask` + Chart.js | Interfaz web local con gráficos |
| `pypdf` | Texto de facturas PDF |
| `openpyxl` | Excel con libros, resumen e informe |
| `python-dotenv` | Clave de API fuera del código |

## Instalación y uso

```bash
git clone https://github.com/<tu-usuario>/clasificador-facturas-ia.git
cd clasificador-facturas-ia
pip install -r requirements.txt
```

1. Copia `.env.example` como `.env` y escribe tu clave de Azure OpenAI.
2. Ejecuta `python app.py` y abre `http://127.0.0.1:5000`.
3. Para la demostración usa:
   - NIT: `1234567019`
   - Rubro: `Taller de reparación de computadoras`
   - Gestión: `2025`
   - Facturas: todos los archivos de `facturas_ejemplo/`.

## Datos de ejemplo

`facturas_ejemplo/` contiene **74 facturas ficticias, sin valor fiscal**, de la gestión 2025 de un taller de computadoras: ventas de cada mes, compras del rubro (alquiler, luz, internet, repuestos, herramientas), compras de combustible en foto, compras personales que no aplican (supermercado, ropa, juguetes, viaje, cena) y casos de prueba para el verificador (una factura duplicada, una de otra gestión y una a nombre de otro NIT). Se regeneran con `python generar_facturas_ejemplo.py`.

## IUE preliminar

Pensado para micronegocios unipersonales del régimen general, cuya información principal son las facturas:

- Utilidad estimada = ventas netas de débito fiscal − compras del rubro netas de crédito fiscal − IT pagado.
- IUE = 25 % de la utilidad (Ley 843, art. 50). Gestión al 31 de diciembre (empresas de servicios).
- El IUE se compensa con el IT de la gestión siguiente; la app estima cuánto IT quedaría cubierto con ventas similares.
- No incluye sueldos, depreciaciones, previsiones ni otros gastos de los estados financieros.

## Simplificaciones y próximos pasos

Es una herramienta de apoyo, no un sistema de declaración: no actualiza el saldo a favor por UFV y no valida las facturas contra los servicios del SIN. Próximos pasos: calendario de vencimientos según el NIT, datos listos para los formularios 200 (IVA) y 400 (IT), validación con el SIN y conciliación bancaria. Todo resultado debe ser revisado por un contador.

## IA responsable

- **Revisión humana:** la app no presenta declaraciones; las compras dudosas no se computan hasta que el contador las revise.
- **Explicabilidad:** cada decisión del Agente Normativo tiene su motivo, y la bitácora muestra qué hizo cada agente.
- **Sin datos inventados:** los agentes tienen instrucciones de no inventar montos, NIT ni normas.
- **Privacidad y seguridad:** las facturas se procesan en memoria; la clave está en `.env`, que no se sube; el contenido de las facturas se trata como dato y se ignoran instrucciones ocultas.
