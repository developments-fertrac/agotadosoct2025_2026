
import os
import re
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Font, Alignment
from openpyxl.utils import get_column_letter

# ═══════════════════════════════════════════════════════════════════
# CONFIGURACIÓN — ajusta estas rutas antes de correr el script
# ═══════════════════════════════════════════════════════════════════
CARPETA_ARCHIVOS = r"C:\ruta\a\tu\carpeta"        # Carpeta con los 196 Excel
ARCHIVO_SALIDA   = r"C:\ruta\a\tu\agotados.xlsx"  # Excel de salida
COLUMNA_REF      = "REFERENCIA"                   # Columna de referencia
HOJA             = "COSTOS INV FINAL"             # Hoja dentro de cada archivo
# ═══════════════════════════════════════════════════════════════════


def encontrar_columna(columnas, patron):
    """Busca una columna que coincida con el patrón regex dado."""
    for col in columnas:
        if re.match(patron, str(col).strip(), re.IGNORECASE):
            return col
    return None


def extraer_fecha_columna(nombre_col):
    """
    Extrae etiqueta legible del nombre de columna tipo 'INV 26 NOV'.
    Devuelve ej: '26 NOV'
    """
    match = re.search(r'(\d{1,2})\s+(\w{3,})', str(nombre_col), re.IGNORECASE)
    if match:
        return f"{match.group(1).zfill(2)} {match.group(2).upper()}"
    return str(nombre_col)


def procesar_archivos():
    archivos = sorted([
        f for f in os.listdir(CARPETA_ARCHIVOS)
        if f.lower().endswith(('.xlsx', '.xls'))
    ])

    print(f"📂 {len(archivos)} archivos encontrados.\n")

    # Diccionario: { referencia: { "DIA 1": valor, "DIA 2": valor, ... } }
    datos = {}
    columnas_dias = []  # Orden cronológico de los días

    for i, archivo in enumerate(archivos, 1):
        ruta = os.path.join(CARPETA_ARCHIVOS, archivo)
        label_dia = f"DIA {i}"
        columnas_dias.append(label_dia)

        try:
            df = pd.read_excel(ruta, sheet_name=HOJA)

            # Buscar columna de inventario (INV DD MMM)
            col_inv = encontrar_columna(df.columns, r'INV\s+\d{1,2}\s+\w{3}')
            if col_inv is None:
                print(f"  ⚠️  [{i}] {archivo} → Sin columna INV. Se asigna vacío.")
                for ref in datos:
                    datos[ref][label_dia] = None
                continue

            if COLUMNA_REF not in df.columns:
                print(f"  ⚠️  [{i}] {archivo} → Sin columna '{COLUMNA_REF}'. Se omite.")
                continue

            # Limpiar y convertir inventario
            df[col_inv] = pd.to_numeric(df[col_inv], errors='coerce')
            df = df.dropna(subset=[COLUMNA_REF])

            fecha_label = extraer_fecha_columna(col_inv)
            print(f"  ✅  [{i:>3}] {archivo[:50]:<50} → {label_dia} ({fecha_label})")

            for _, row in df.iterrows():
                ref = str(row[COLUMNA_REF]).strip()
                inv = row[col_inv]
                if ref not in datos:
                    datos[ref] = {}
                datos[ref][label_dia] = inv

        except Exception as e:
            print(f"  ❌  [{i}] {archivo} → Error: {e}")
            continue

    if not datos:
        print("\n⚠️  No se encontraron datos.")
        return

    # ── Construir DataFrame final ──────────────────────────────────
    print(f"\n📊 Construyendo tabla con {len(datos)} referencias y {len(columnas_dias)} días...")

    filas = []
    for ref, dias in sorted(datos.items()):
        fila = {COLUMNA_REF: ref}
        for dia in columnas_dias:
            fila[dia] = dias.get(dia, None)

        valores = [v for v in [dias.get(d) for d in columnas_dias] if v is not None]
        dias_agotado = sum(1 for v in valores if v == 0)

        fila["1. DIAS EN AGOTADO"] = dias_agotado
        fila["2. UND PROMEDIO VENTA DIARIA"] = ""   # Se calculará después
        fila["3. VENTA PERDIDA POR AGOTADOS"] = ""  # Se calculará después
        filas.append(fila)

    df_final = pd.DataFrame(filas)

    # ── Guardar en Excel con formato ──────────────────────────────
    df_final.to_excel(ARCHIVO_SALIDA, index=False, sheet_name="AGOTADOS")

    # ── Aplicar formato visual (amarillo en columnas de resumen) ──
    wb = load_workbook(ARCHIVO_SALIDA)
    ws = wb["AGOTADOS"]

    amarillo     = PatternFill("solid", fgColor="FFFF00")
    azul_claro   = PatternFill("solid", fgColor="00B0F0")
    fuente_bold  = Font(bold=True)
    centrado     = Alignment(horizontal="center", vertical="center", wrap_text=True)

    # Identificar columnas de resumen (las últimas 3)
    total_cols = ws.max_column
    cols_resumen = [total_cols - 2, total_cols - 1, total_cols]

    for col_idx in range(1, total_cols + 1):
        col_letra = get_column_letter(col_idx)
        header_cell = ws[f"{col_letra}1"]

        if col_idx == 1:
            # Columna REFERENCIA — azul
            header_cell.fill = azul_claro
            header_cell.font = fuente_bold
            header_cell.alignment = centrado
            ws.column_dimensions[col_letra].width = 18
        elif col_idx in cols_resumen:
            # Columnas de resumen — amarillo
            header_cell.fill = amarillo
            header_cell.font = fuente_bold
            header_cell.alignment = centrado
            ws.column_dimensions[col_letra].width = 18
            # Colorear toda la columna
            for row_idx in range(2, ws.max_row + 1):
                ws[f"{col_letra}{row_idx}"].fill = amarillo
                ws[f"{col_letra}{row_idx}"].alignment = Alignment(horizontal="center")
        else:
            # Columnas de días
            header_cell.font = fuente_bold
            header_cell.alignment = centrado
            ws.column_dimensions[col_letra].width = 10

    # Fila de encabezado — altura
    ws.row_dimensions[1].height = 50

    # Congelar primera columna y encabezado
    ws.freeze_panes = "B2"

    wb.save(ARCHIVO_SALIDA)
    print(f"\n🎉 Listo. Archivo guardado en:\n   {ARCHIVO_SALIDA}")
    print(f"   Referencias: {len(datos)}")
    print(f"   Días procesados: {len(columnas_dias)}")


if __name__ == "__main__":
    procesar_archivos()