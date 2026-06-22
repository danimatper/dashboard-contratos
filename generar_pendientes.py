"""
GENERADOR DE RESUMEN DE PENDIENTES
===================================
Coloca este script en la misma carpeta que el archivo Excel.
Ejecútalo con doble clic (o desde la terminal: python generar_pendientes.py)

Genera automáticamente: RESUMEN_PENDIENTES.xlsx
con todos los contratos que tienen mercancía pendiente de retirar,
incluyendo agricultores.
"""

import os
import sys
import openpyxl
from openpyxl.styles import (
    PatternFill, Font, Alignment, Border, Side
)
from openpyxl.utils import get_column_letter
from collections import defaultdict
from datetime import datetime

# ─────────────────────────────────────────────
# CONFIGURACIÓN
# ─────────────────────────────────────────────
NOMBRE_EXCEL_ORIGEN  = "CONTRATOS - COMPRAS.xlsx"
NOMBRE_EXCEL_DESTINO = "RESUMEN_PENDIENTES.xlsx"
UMBRAL_PENDIENTE     = 0.5   # Tm mínimas para considerar que hay pendiente real
ESTADOS_EXCLUIR      = {"CANCELADO", "ANULADO", "CANDELADO"}

# Paleta de colores
COLOR_CABECERA       = "1F4E79"   # azul oscuro
COLOR_CABECERA_FONT  = "FFFFFF"   # blanco
COLOR_FILA_PAR       = "EBF3FB"   # azul muy claro
COLOR_FILA_IMPAR     = "FFFFFF"   # blanco
COLOR_RESUMEN_CAB    = "2E75B6"   # azul medio
COLOR_ALERTA         = "FFF2CC"   # amarillo suave para pendiente alto


def encontrar_excel(nombre):
    """Busca el Excel en la misma carpeta que el script."""
    carpeta = os.path.dirname(os.path.abspath(__file__))
    ruta = os.path.join(carpeta, nombre)
    if not os.path.exists(ruta):
        print(f"\n❌  No se encontró el archivo: {nombre}")
        print(f"    Asegúrate de que esté en la misma carpeta que este script:")
        print(f"    {carpeta}")
        input("\nPulsa ENTER para cerrar...")
        sys.exit(1)
    return ruta


def leer_contratos(ruta):
    """Lee la hoja COMPRAS y devuelve lista de contratos con pendiente real."""
    print("  Leyendo Excel (esto puede tardar unos segundos)...")
    wb = openpyxl.load_workbook(ruta, data_only=True)

    if "COMPRAS" not in wb.sheetnames:
        print("❌  No se encontró la hoja 'COMPRAS' en el archivo.")
        input("\nPulsa ENTER para cerrar...")
        sys.exit(1)

    ws = wb["COMPRAS"]
    contratos = []

    for i, row in enumerate(ws.iter_rows(values_only=True)):
        if i == 0:
            continue  # saltar cabecera
        if not any(v is not None for v in row[:12]):
            continue  # fila vacía

        estado    = str(row[11]).strip().upper() if row[11] else ""
        pendiente = row[10]

        # Excluir cancelados/anulados
        if estado in ESTADOS_EXCLUIR:
            continue

        # Solo contratos con pendiente real
        if not isinstance(pendiente, (int, float)):
            continue
        if pendiente <= UMBRAL_PENDIENTE:
            continue

        # Formatear fecha
        fecha = row[0]
        if isinstance(fecha, datetime):
            fecha_str = fecha.strftime("%d/%m/%Y")
        else:
            fecha_str = str(fecha) if fecha else ""

        # Limpiar producto (hay variantes con espacios extra)
        producto = str(row[5]).strip() if row[5] else "SIN PRODUCTO"

        contratos.append({
            "fecha":     fecha_str,
            "contrato":  str(row[1]).strip() if row[1] else "",
            "agente":    str(row[2]).strip() if row[2] else "",
            "vendedor":  str(row[3]).strip() if row[3] else "",
            "posicion":  str(row[4]).strip() if row[4] else "",
            "producto":  producto,
            "cantidad":  row[6] if isinstance(row[6], (int, float)) else 0,
            "precio":    str(row[7]).strip() if row[7] else "",
            "cargado":   round(row[9], 2) if isinstance(row[9], (int, float)) else 0,
            "pendiente": round(pendiente, 2),
            "estado":    estado if estado else "ACTIVO",
        })

    wb.close()
    return contratos


def estilo_cabecera(ws, fila, columnas, color_fondo=COLOR_CABECERA, color_fuente=COLOR_CABECERA_FONT):
    fill   = PatternFill("solid", fgColor=color_fondo)
    font   = Font(bold=True, color=color_fuente, name="Calibri", size=10)
    alin   = Alignment(horizontal="center", vertical="center", wrap_text=True)
    borde  = Border(
        bottom=Side(style="medium", color="1F4E79"),
        top=Side(style="thin", color="AAAAAA"),
    )
    for col in columnas:
        cell = ws.cell(row=fila, column=col)
        cell.fill  = fill
        cell.font  = font
        cell.alignment = alin
        cell.border = borde


def aplicar_tabla_detalle(ws, contratos):
    """Rellena la hoja de detalle con todos los contratos."""
    CABECERAS = [
        "FECHA", "CONTRATO", "AGENTE", "VENDEDOR",
        "POSICIÓN", "PRODUCTO", "CANTIDAD (Tm)",
        "PRECIO", "CARGADO (Tm)", "PENDIENTE (Tm)", "ESTADO"
    ]
    ANCHOS = [12, 16, 30, 32, 35, 32, 13, 14, 13, 14, 10]

    # Título
    ws.merge_cells("A1:K1")
    titulo = ws["A1"]
    titulo.value     = f"CONTRATOS CON MERCANCÍA PENDIENTE DE RETIRAR  —  {datetime.now().strftime('%d/%m/%Y %H:%M')}"
    titulo.font      = Font(bold=True, color="FFFFFF", name="Calibri", size=12)
    titulo.fill      = PatternFill("solid", fgColor=COLOR_CABECERA)
    titulo.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 24

    # Cabecera columnas
    for col, texto in enumerate(CABECERAS, 1):
        ws.cell(row=2, column=col).value = texto
    estilo_cabecera(ws, 2, range(1, len(CABECERAS) + 1))
    ws.row_dimensions[2].height = 30

    # Datos
    fill_par   = PatternFill("solid", fgColor=COLOR_FILA_PAR)
    fill_impar = PatternFill("solid", fgColor=COLOR_FILA_IMPAR)
    fill_alerta= PatternFill("solid", fgColor=COLOR_ALERTA)
    font_dato  = Font(name="Calibri", size=9)
    font_pdte  = Font(name="Calibri", size=9, bold=True, color="C00000")

    for idx, c in enumerate(contratos):
        fila = idx + 3
        valores = [
            c["fecha"], c["contrato"], c["agente"], c["vendedor"],
            c["posicion"], c["producto"], c["cantidad"],
            c["precio"], c["cargado"], c["pendiente"], c["estado"]
        ]
        fill = fill_par if idx % 2 == 0 else fill_impar
        for col, valor in enumerate(valores, 1):
            cell = ws.cell(row=fila, column=col, value=valor)
            cell.font      = font_pdte if col == 10 else font_dato
            cell.fill      = fill
            cell.alignment = Alignment(vertical="center",
                                       horizontal="right" if col in (7, 9, 10) else "left")
        ws.row_dimensions[fila].height = 15

    # Ancho de columnas
    for col, ancho in enumerate(ANCHOS, 1):
        ws.column_dimensions[get_column_letter(col)].width = ancho

    # Autofiltro
    ws.auto_filter.ref = f"A2:K{len(contratos) + 2}"

    # Fijar cabecera al hacer scroll
    ws.freeze_panes = "A3"

    return len(contratos)


def hoja_resumen_producto(ws, contratos):
    """Crea la hoja de resumen por producto."""
    # Agrupar
    datos = defaultdict(lambda: {"contratos": 0, "cantidad": 0.0, "cargado": 0.0, "pendiente": 0.0})
    for c in contratos:
        prod = c["producto"].upper()
        datos[prod]["contratos"]  += 1
        datos[prod]["cantidad"]   += c["cantidad"]
        datos[prod]["cargado"]    += c["cargado"]
        datos[prod]["pendiente"]  += c["pendiente"]

    ordenado = sorted(datos.items(), key=lambda x: -x[1]["pendiente"])

    # Título
    ws.merge_cells("A1:F1")
    t = ws["A1"]
    t.value     = f"RESUMEN POR PRODUCTO  —  {datetime.now().strftime('%d/%m/%Y')}"
    t.font      = Font(bold=True, color="FFFFFF", name="Calibri", size=12)
    t.fill      = PatternFill("solid", fgColor=COLOR_RESUMEN_CAB)
    t.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 24

    CABECERAS = ["PRODUCTO", "Nº CONTRATOS", "TOTAL CONTRATADO (Tm)",
                 "TOTAL CARGADO (Tm)", "TOTAL PENDIENTE (Tm)", "% RETIRADO"]
    ANCHOS    = [40, 14, 22, 20, 22, 12]

    for col, texto in enumerate(CABECERAS, 1):
        ws.cell(row=2, column=col).value = texto
    estilo_cabecera(ws, 2, range(1, 7), COLOR_RESUMEN_CAB)
    ws.row_dimensions[2].height = 30

    fill_par   = PatternFill("solid", fgColor=COLOR_FILA_PAR)
    fill_impar = PatternFill("solid", fgColor=COLOR_FILA_IMPAR)
    font_n     = Font(name="Calibri", size=9)
    font_b     = Font(name="Calibri", size=9, bold=True)

    total_pdte = 0
    for idx, (prod, d) in enumerate(ordenado):
        fila = idx + 3
        pct  = round(d["cargado"] / d["cantidad"] * 100, 1) if d["cantidad"] else 0
        fill = fill_par if idx % 2 == 0 else fill_impar
        vals = [prod, d["contratos"], round(d["cantidad"], 2),
                round(d["cargado"], 2), round(d["pendiente"], 2), f"{pct}%"]
        for col, v in enumerate(vals, 1):
            cell = ws.cell(row=fila, column=col, value=v)
            cell.fill      = fill
            cell.font      = font_b if col == 5 else font_n
            cell.alignment = Alignment(
                vertical="center",
                horizontal="right" if col > 1 else "left"
            )
        ws.row_dimensions[fila].height = 15
        total_pdte += d["pendiente"]

    # Fila total
    fila_total = len(ordenado) + 3
    ws.cell(row=fila_total, column=1, value="TOTAL").font = Font(bold=True, name="Calibri", size=10)
    ws.cell(row=fila_total, column=5, value=round(total_pdte, 2)).font = Font(bold=True, name="Calibri", size=10, color="C00000")
    for col in range(1, 7):
        ws.cell(row=fila_total, column=col).fill = PatternFill("solid", fgColor="D9E1F2")

    for col, ancho in enumerate(ANCHOS, 1):
        ws.column_dimensions[get_column_letter(col)].width = ancho

    ws.auto_filter.ref = f"A2:F{len(ordenado) + 2}"
    ws.freeze_panes = "A3"


def hoja_resumen_agente(ws, contratos):
    """Crea la hoja de resumen por agente."""
    datos = defaultdict(lambda: {"contratos": 0, "pendiente": 0.0})
    for c in contratos:
        ag = c["agente"] or "SIN AGENTE"
        datos[ag]["contratos"]  += 1
        datos[ag]["pendiente"]  += c["pendiente"]

    ordenado = sorted(datos.items(), key=lambda x: -x[1]["pendiente"])

    ws.merge_cells("A1:D1")
    t = ws["A1"]
    t.value     = f"RESUMEN POR AGENTE  —  {datetime.now().strftime('%d/%m/%Y')}"
    t.font      = Font(bold=True, color="FFFFFF", name="Calibri", size=12)
    t.fill      = PatternFill("solid", fgColor="375623")
    t.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 24

    CABECERAS = ["AGENTE", "Nº CONTRATOS", "Tm PENDIENTES", "% SOBRE TOTAL"]
    ANCHOS    = [42, 14, 16, 14]

    for col, texto in enumerate(CABECERAS, 1):
        ws.cell(row=2, column=col).value = texto
    estilo_cabecera(ws, 2, range(1, 5), "375623")
    ws.row_dimensions[2].height = 30

    total_pdte = sum(d["pendiente"] for _, d in ordenado)
    fill_par   = PatternFill("solid", fgColor="EBF5EB")
    fill_impar = PatternFill("solid", fgColor=COLOR_FILA_IMPAR)
    font_n     = Font(name="Calibri", size=9)
    font_b     = Font(name="Calibri", size=9, bold=True)

    for idx, (ag, d) in enumerate(ordenado):
        fila = idx + 3
        pct  = round(d["pendiente"] / total_pdte * 100, 1) if total_pdte else 0
        fill = fill_par if idx % 2 == 0 else fill_impar
        vals = [ag, d["contratos"], round(d["pendiente"], 2), f"{pct}%"]
        for col, v in enumerate(vals, 1):
            cell = ws.cell(row=fila, column=col, value=v)
            cell.fill      = fill
            cell.font      = font_b if col == 3 else font_n
            cell.alignment = Alignment(
                vertical="center",
                horizontal="right" if col > 1 else "left"
            )
        ws.row_dimensions[fila].height = 15

    for col, ancho in enumerate(ANCHOS, 1):
        ws.column_dimensions[get_column_letter(col)].width = ancho

    ws.auto_filter.ref = f"A2:D{len(ordenado) + 2}"
    ws.freeze_panes = "A3"


def generar_excel(contratos, ruta_destino):
    """Crea el Excel de resumen con las tres hojas."""
    wb = openpyxl.Workbook()

    # ── Hoja 1: Detalle completo ──
    ws1 = wb.active
    ws1.title = "📋 Detalle contratos"
    total = aplicar_tabla_detalle(ws1, contratos)

    # ── Hoja 2: Resumen por producto ──
    ws2 = wb.create_sheet("📦 Por producto")
    hoja_resumen_producto(ws2, contratos)

    # ── Hoja 3: Resumen por agente ──
    ws3 = wb.create_sheet("🏷️ Por agente")
    hoja_resumen_agente(ws3, contratos)

    wb.save(ruta_destino)
    return total


def main():
    print()
    print("=" * 55)
    print("  GENERADOR DE RESUMEN DE PENDIENTES")
    print("=" * 55)

    carpeta      = os.path.dirname(os.path.abspath(__file__))
    ruta_origen  = encontrar_excel(NOMBRE_EXCEL_ORIGEN)
    ruta_destino = os.path.join(carpeta, NOMBRE_EXCEL_DESTINO)

    print(f"\n  Archivo origen:  {NOMBRE_EXCEL_ORIGEN}")
    print(f"  Archivo destino: {NOMBRE_EXCEL_DESTINO}")
    print()

    contratos = leer_contratos(ruta_origen)
    print(f"  ✅  Contratos con pendiente encontrados: {len(contratos)}")

    print("  Generando Excel de resumen...")
    generar_excel(contratos, ruta_destino)

    print()
    print(f"  ✅  Archivo generado correctamente:")
    print(f"      {ruta_destino}")
    print()
    print("  Hojas generadas:")
    print("    📋  Detalle contratos  →  tabla filtrable con todos los contratos")
    print("    📦  Por producto       →  Tm pendientes agrupadas por producto")
    print("    🏷️   Por agente         →  Tm pendientes agrupadas por agente")
    print()
    print("=" * 55)
    input("  Pulsa ENTER para cerrar...")


if __name__ == "__main__":
    main()
