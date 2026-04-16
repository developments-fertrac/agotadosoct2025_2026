import os
import re
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Font, Alignment
from openpyxl.utils import get_column_letter
import win32com.client
import pythoncom

# ═══════════════════════════════════════════════════════════════════
# CONFIGURACIÓN — ajusta estas rutas antes de correr el script
# ═══════════════════════════════════════════════════════════════════
CARPETA_ARCHIVOS = r"C:\Users\lmartinez\Documents\19_Agotados_oct_2025_2026\agotados\agotados"        # Carpeta con los 196 Excel
ARCHIVO_SALIDA   = r"C:\Users\lmartinez\Documents\19_Agotados_oct_2025_2026\agotados.xlsx"  # Excel de salida
COLUMNA_REF      = "REFERENCIA FERTRAC"                   # Columna de referencia
HOJA             = "COSTOS INV FINAL"             # Hoja dentro de cada archivo
FILA_HEADER      = 3                              # Fila donde están los encabezados

# Contraseñas a intentar en orden
CONTRASENAS = [
    "Compras2025",
    "Compras2026",
    "Compras2027",
    "Compras2028",
]
# ═══════════════════════════════════════════════════════════════════

MESES_ES = {
    "ENERO": 1, "FEBRERO": 2, "MARZO": 3, "ABRIL": 4,
    "MAYO": 5, "JUNIO": 6, "JULIO": 7, "AGOSTO": 8,
    "SEPTIEMBRE": 9, "OCTUBRE": 10, "NOVIEMBRE": 11, "DICIEMBRE": 12
}

MESES_ABREV = {
    1: "ENE", 2: "FEB", 3: "MAR", 4: "ABR",
    5: "MAY", 6: "JUN", 7: "JUL", 8: "AGO",
    9: "SEP", 10: "OCT", 11: "NOV", 12: "DIC"
}


def extraer_fecha_nombre(nombre_archivo):
    """
    Extrae año, mes y día del nombre del archivo.
    Ejemplo: '$2025 INVENTARIO MYR EXISTENCIA 26 NOVIEMBRE'
    → anio=2025, mes=11, dia=26, label='26 NOV 2025'
    """
    nombre = nombre_archivo.upper()

    # Año
    anio_match = re.search(r'\b(20\d{2})\b', nombre)
    anio = int(anio_match.group(1)) if anio_match else None

    # Mes en español
    mes_num = None
    for mes_str, num in MESES_ES.items():
        if mes_str in nombre:
            mes_num = num
            break

    # Día: primer número de 1-2 dígitos que no sea el año
    dia = None
    for m in re.finditer(r'\b(\d{1,2})\b', nombre):
        val = int(m.group(1))
        if 1 <= val <= 31:
            dia = val
            break

    if anio and mes_num and dia:
        label = f"{str(dia).zfill(2)} {MESES_ABREV[mes_num]} {anio}"
        return anio, mes_num, dia, label

    return 9999, 99, 99, nombre_archivo


def leer_excel_con_win32(ruta, hoja, fila_header):
    """
    Abre el archivo con Excel via COM probando cada contraseña.
    Toma el header desde fila_header (base 1).
    """
    pythoncom.CoInitialize()
    excel = win32com.client.Dispatch("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False

    wb = None
    contrasena_usada = None

    try:
        for pwd in CONTRASENAS:
            try:
                wb = excel.Workbooks.Open(ruta, 0, True, None, pwd)
                contrasena_usada = pwd
                break
            except Exception:
                continue

        if wb is None:
            try:
                wb = excel.Workbooks.Open(ruta, 0, True)
                contrasena_usada = "(sin contraseña)"
            except Exception:
                raise ValueError("No se pudo abrir con ninguna contraseña")

        # Buscar hoja por nombre
        ws = None
        for sh in wb.Sheets:
            if sh.Name.strip().upper() == hoja.strip().upper():
                ws = sh
                break

        if ws is None:
            wb.Close(False)
            raise ValueError(f"Hoja '{hoja}' no encontrada")

        used = ws.UsedRange
        data = used.Value

        if not data:
            wb.Close(False)
            raise ValueError("Hoja vacía")

        # Header en fila indicada (data es base 0)
        idx_header = fila_header - 1
        headers = [
            str(c).strip() if c is not None else f"COL_{i}"
            for i, c in enumerate(data[idx_header])
        ]
        rows = data[idx_header + 1:]

        df = pd.DataFrame(list(rows), columns=headers)
        wb.Close(False)
        return df, contrasena_usada

    finally:
        excel.Quit()
        pythoncom.CoUninitialize()


def encontrar_columna(columnas, patron):
    for col in columnas:
        if re.match(patron, str(col).strip(), re.IGNORECASE):
            return col
    return None


def procesar_archivos():
    archivos_raw = [
        f for f in os.listdir(CARPETA_ARCHIVOS)
        if f.lower().endswith(('.xlsx', '.xls'))
    ]

    # Extraer fecha de cada archivo y ordenar cronológicamente
    archivos_con_fecha = []
    for archivo in archivos_raw:
        nombre_sin_ext = os.path.splitext(archivo)[0]
        anio, mes, dia, label = extraer_fecha_nombre(nombre_sin_ext)
        archivos_con_fecha.append((archivo, anio, mes, dia, label))

    archivos_con_fecha.sort(key=lambda x: (x[1], x[2], x[3]))

    print(f"📂 {len(archivos_con_fecha)} archivos encontrados.\n")

    datos = {}
    columnas_fechas = []

    for i, (archivo, anio, mes, dia, label_fecha) in enumerate(archivos_con_fecha, 1):
        ruta = os.path.abspath(os.path.join(CARPETA_ARCHIVOS, archivo))
        columnas_fechas.append(label_fecha)

        try:
            df, pwd_usada = leer_excel_con_win32(ruta, HOJA, FILA_HEADER)

            col_inv = encontrar_columna(df.columns, r'INV\s+\d{1,2}\s+\w{3}')
            if col_inv is None:
                print(f"  ⚠️  [{i:>3}] {archivo[:55]} → Sin columna INV.")
                continue

            if COLUMNA_REF not in df.columns:
                print(f"  ⚠️  [{i:>3}] {archivo[:55]} → Sin columna '{COLUMNA_REF}'.")
                continue

            df[col_inv] = pd.to_numeric(df[col_inv], errors='coerce')
            df = df.dropna(subset=[COLUMNA_REF])

            print(f"  ✅  [{i:>3}] {archivo[:46]:<46} → {label_fecha} [{pwd_usada}]")

            for _, row in df.iterrows():
                ref = str(row[COLUMNA_REF]).strip()
                inv = row[col_inv]
                if ref not in datos:
                    datos[ref] = {}
                datos[ref][label_fecha] = inv

        except Exception as e:
            print(f"  ❌  [{i:>3}] {archivo[:55]} → Error: {e}")
            continue

    if not datos:
        print("\n⚠️  No se encontraron datos.")
        return

    # ── Construir DataFrame final ──────────────────────────────────
    print(f"\n📊 Construyendo tabla con {len(datos)} referencias y {len(columnas_fechas)} días...")

    filas = []
    for ref, dias in sorted(datos.items()):
        fila = {COLUMNA_REF: ref}
        for fecha in columnas_fechas:
            fila[fecha] = dias.get(fecha, None)

        valores = [v for v in [dias.get(f) for f in columnas_fechas] if v is not None]
        dias_agotado = sum(1 for v in valores if v == 0)

        fila["1. DIAS EN AGOTADO"]            = dias_agotado
        fila["2. UND PROMEDIO VENTA DIARIA"]  = ""
        fila["3. VENTA PERDIDA POR AGOTADOS"] = ""
        filas.append(fila)

    df_final = pd.DataFrame(filas)

    # ── Guardar en Excel ───────────────────────────────────────────
    df_final.to_excel(ARCHIVO_SALIDA, index=False, sheet_name="AGOTADOS")

    # ── Aplicar formato visual ─────────────────────────────────────
    wb = load_workbook(ARCHIVO_SALIDA)
    ws = wb["AGOTADOS"]

    amarillo    = PatternFill("solid", fgColor="FFFF00")
    azul_claro  = PatternFill("solid", fgColor="00B0F0")
    fuente_bold = Font(bold=True)
    centrado    = Alignment(horizontal="center", vertical="center", wrap_text=True)

    total_cols   = ws.max_column
    cols_resumen = [total_cols - 2, total_cols - 1, total_cols]

    for col_idx in range(1, total_cols + 1):
        col_letra   = get_column_letter(col_idx)
        header_cell = ws[f"{col_letra}1"]

        if col_idx == 1:
            header_cell.fill      = azul_claro
            header_cell.font      = fuente_bold
            header_cell.alignment = centrado
            ws.column_dimensions[col_letra].width = 18
        elif col_idx in cols_resumen:
            header_cell.fill      = amarillo
            header_cell.font      = fuente_bold
            header_cell.alignment = centrado
            ws.column_dimensions[col_letra].width = 20
            for row_idx in range(2, ws.max_row + 1):
                ws[f"{col_letra}{row_idx}"].fill      = amarillo
                ws[f"{col_letra}{row_idx}"].alignment = Alignment(horizontal="center")
        else:
            header_cell.font      = fuente_bold
            header_cell.alignment = centrado
            ws.column_dimensions[col_letra].width = 11

    ws.row_dimensions[1].height = 50
    ws.freeze_panes = "B2"

    wb.save(ARCHIVO_SALIDA)
    print(f"\n🎉 Listo. Archivo guardado en:\n   {ARCHIVO_SALIDA}")
    print(f"   Referencias: {len(datos)}")
    print(f"   Días procesados: {len(columnas_fechas)}")


if __name__ == "__main__":
    procesar_archivos()