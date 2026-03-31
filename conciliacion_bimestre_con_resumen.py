import pandas as pd
import shutil
import os
from openpyxl import Workbook, load_workbook
from openpyxl.styles import PatternFill, Font, Alignment
from openpyxl.utils import get_column_letter

AMARILLO = PatternFill(fill_type="solid", start_color="FFF59D", end_color="FFF59D")
GRIS = PatternFill(fill_type="solid", start_color="D9D9D9", end_color="D9D9D9")
NARANJA = PatternFill(fill_type="solid", start_color="F4B183", end_color="F4B183")
SIN_COLOR = PatternFill(fill_type=None)

FILL_TITULO = PatternFill(fill_type="solid", start_color="1F4E78", end_color="1F4E78")
FILL_SUBHEADER = PatternFill(fill_type="solid", start_color="D9EAF7", end_color="D9EAF7")


def leer_excel_con_header_dinamico(path, columnas_clave, sheet_name=0):
    df_raw = leer_excel(path, sheet_name=sheet_name, header=None)

    fila_header = None
    for i, row in df_raw.iterrows():
        valores = row.astype(str).str.strip().tolist()
        if all(col in valores for col in columnas_clave):
            fila_header = i
            break

    if fila_header is None:
        raise ValueError(f"No encontré encabezado con columnas: {columnas_clave}")

    df = leer_excel(path, sheet_name=sheet_name, header=fila_header)
    df.columns = [str(col).strip() for col in df.columns]
    return df, fila_header

def limpiar_ruta(ruta):
    if isinstance(ruta, str):
        return ruta.strip().strip('"').strip("'")
    return ruta


def limpiar_importe(valor):
    if pd.isna(valor):
        return None

    s = str(valor).strip()
    if s == "":
        return None

    s = s.replace("$", "").replace("UYU", "").replace(" ", "")

    if "," in s and "." in s:
        if s.rfind(".") > s.rfind(","):
            # americano: ejem 107,884.00
            s = s.replace(",", "")
        else:
            # latino: ejem 17.057,00
            s = s.replace(".", "").replace(",", ".")
    elif "," in s:
        s = s.replace(".", "").replace(",", ".")
    elif "." in s:
        if s.count(".") > 1:
            s = s.replace(".", "")

    try:
        return round(float(s), 2)
    except Exception:
        return None


def limpiar_colores(path_archivo, sheet_name=0):
    wb = load_workbook(path_archivo)
    ws = wb.worksheets[sheet_name] if isinstance(sheet_name, int) else wb[sheet_name]

    for fila in ws.iter_rows():
        for celda in fila:
            celda.fill = SIN_COLOR

    wb.save(path_archivo)

def pintar_filas(path_entrada, path_salida, filas_amarillas, filas_grises=None, filas_naranjas=None, sheet_name=0):
    if filas_grises is None:
        filas_grises = []
    if filas_naranjas is None:
        filas_naranjas = []

    # Si el archivo de entrada es .xls, convertirlo a .xlsx primero
    if path_entrada.lower().endswith(".xls"):
        df_temp = leer_excel(path_entrada, sheet_name=sheet_name)
        with pd.ExcelWriter(path_salida, engine="openpyxl") as writer:
            df_temp.to_excel(writer, index=False, sheet_name="Sheet1")
    else:
        shutil.copy(path_entrada, path_salida)

    limpiar_colores(path_salida, sheet_name=sheet_name)

    wb = load_workbook(path_salida)
    ws = wb.worksheets[sheet_name] if isinstance(sheet_name, int) else wb[sheet_name]

    filas_amarillas = set(filas_amarillas)
    filas_grises = set(filas_grises) - filas_amarillas
    filas_naranjas = set(filas_naranjas) - filas_amarillas - filas_grises

    for fila in filas_grises:
        for celda in ws[fila]:
            celda.fill = GRIS

    for fila in filas_naranjas:
        for celda in ws[fila]:
            celda.fill = NARANJA

    for fila in filas_amarillas:
        for celda in ws[fila]:
            celda.fill = AMARILLO

    wb.save(path_salida)

def conciliar_uno_a_uno(df_origen, col_origen, df_banco, col_banco):
    origen = df_origen.copy()
    banco = df_banco.copy()

    origen["_occ"] = origen.groupby(col_origen).cumcount()
    banco["_occ"] = banco.groupby(col_banco).cumcount()

    merge_origen = origen.merge(
        banco[[col_banco, "_occ"]],
        left_on=[col_origen, "_occ"],
        right_on=[col_banco, "_occ"],
        how="left",
        indicator=True
    )

    conciliados_origen = merge_origen[merge_origen["_merge"] == "both"].copy()
    no_conciliados_origen = merge_origen[merge_origen["_merge"] == "left_only"].copy()

    merge_banco = banco.merge(
        origen[[col_origen, "_occ"]],
        left_on=[col_banco, "_occ"],
        right_on=[col_origen, "_occ"],
        how="left",
        indicator=True
    )

    conciliados_banco = merge_banco[merge_banco["_merge"] == "both"].copy()
    no_conciliados_banco = merge_banco[merge_banco["_merge"] == "left_only"].copy()

    return conciliados_origen, no_conciliados_origen, conciliados_banco, no_conciliados_banco


def crear_resumen_partidas(path_salida, df_pend_sistema, df_pend_banco):
    wb = Workbook()
    ws = wb.active
    ws.title = "Resumen"

    # Títulos con totales
    ws["A1"] = "(-) PARTIDAS PENDIENTES EN CTA SISTEMA"


    ws["D1"] = "(-) PARTIDAS PEND. EN BANCO GASTOS"
    
    # calcular hasta qué fila llegan los datos
    fila_fin_sistema = 3 + len(df_pend_sistema)
    fila_fin_banco = 3 + len(df_pend_banco)

    # si no hay datos, evitar error
    if fila_fin_sistema >= 4:
        ws["B1"] = f"=SUM(B4:B{fila_fin_sistema})"
    else:
        ws["B1"] = 0

    if fila_fin_banco >= 4:
        ws["E1"] = f"=SUM(E4:E{fila_fin_banco})"
    else:
        ws["E1"] = 0

    for cell in ["A1", "B1", "D1", "E1"]:
        ws[cell].fill = FILL_TITULO
        ws[cell].font = Font(color="FFFFFF", bold=True)
        ws[cell].alignment = Alignment(horizontal="center")

    # Subheaders
    ws["A3"] = "Proveedor"
    ws["B3"] = "Total"
    ws["D3"] = "Asunto"
    ws["E3"] = "Débito"

    for cell in ["A3", "B3", "D3", "E3"]:
        ws[cell].fill = FILL_SUBHEADER
        ws[cell].font = Font(bold=True)
        ws[cell].alignment = Alignment(horizontal="center")

    # Datos sistema
    fila = 4
    for _, row in df_pend_sistema.iterrows():
        ws.cell(fila, 1, row["Nombre"])
        ws.cell(fila, 2, row["Monto"])
        fila += 1

    # Datos banco
    fila = 4
    for _, row in df_pend_banco.iterrows():
        ws.cell(fila, 4, row["Nombre"])
        ws.cell(fila, 5, row["Monto"])
        fila += 1

    # Formatos
    for col in ["B", "E"]:
        for c in ws[col]:
            if c.row >= 1 and isinstance(c.value, (int, float)):
                c.number_format = '#,##0.00'

    ws.column_dimensions["A"].width = 40
    ws.column_dimensions["B"].width = 16
    ws.column_dimensions["C"].width = 4
    ws.column_dimensions["D"].width = 40
    ws.column_dimensions["E"].width = 16

    ws.freeze_panes = "A4"

    wb.save(path_salida)

def pedir_ruta(mensaje):
    while True:
        ruta_original = input(mensaje).strip()
        ruta = limpiar_ruta(ruta_original)
        if os.path.exists(ruta):
            return ruta
        else:
            print("❌ Ruta inválida, probá de nuevo")

def leer_excel(path, **kwargs):
    if path.lower().endswith(".xls"):
        return pd.read_excel(path, engine="xlrd", **kwargs)
    else:
        return pd.read_excel(path, engine="openpyxl", **kwargs)


# =========================
# ARCHIVOS
# =========================

file_bimestre = pedir_ruta("Ruta archivo INFORMACIÓN BIMESTRE: ")
file_banco_1 = pedir_ruta("Ruta archivo ESTADO DE CUENTA MES 1: ")
file_banco_2 = pedir_ruta("Ruta archivo ESTADO DE CUENTA MES 2: ")

# =========================
# LEER ARCHIVOS
# =========================
df_bimestre, header_bimestre = leer_excel_con_header_dinamico(
    file_bimestre,
    columnas_clave=["ID", "Fecha de pago", "Proveedor", "Total", "Diario"]
)

df_banco_1, header_banco_1 = leer_excel_con_header_dinamico(
    file_banco_1,
    columnas_clave=["Fecha", "Descripción", "Débito", "Asunto"]
)

df_banco_2, header_banco_2 = leer_excel_con_header_dinamico(
    file_banco_2,
    columnas_clave=["Fecha", "Descripción", "Débito", "Asunto"]
)

# fila real de Excel
df_bimestre["_excel_row"] = df_bimestre.index + header_bimestre + 2
df_banco_1["_excel_row"] = df_banco_1.index + header_banco_1 + 2
df_banco_2["_excel_row"] = df_banco_2.index + header_banco_2 + 2

# =========================
# FILTRAR BIMESTRE
# =========================
diario = df_bimestre["Diario"].fillna("").astype(str).str.strip()
mask_banco = diario.str.contains("Banco", case=False, na=False)
mask_caja = diario.str.contains("Caja", case=False, na=False)

df_bimestre_comparable = df_bimestre[mask_banco & ~mask_caja].copy()
df_bimestre_ignorado = df_bimestre[~(mask_banco & ~mask_caja)].copy()

# =========================
# LIMPIAR IMPORTES
# =========================
df_bimestre_comparable["Total_limpio"] = df_bimestre_comparable["Total"].apply(limpiar_importe)
df_banco_1["Debito_limpio"] = df_banco_1["Débito"].apply(limpiar_importe)
df_banco_2["Debito_limpio"] = df_banco_2["Débito"].apply(limpiar_importe)

bimestre_invalidos = df_bimestre_comparable[df_bimestre_comparable["Total_limpio"].isna()].copy()
df_bimestre_validos = df_bimestre_comparable[df_bimestre_comparable["Total_limpio"].notna()].copy()

df_banco_1_validos = df_banco_1[df_banco_1["Debito_limpio"].notna()].copy()
df_banco_2_validos = df_banco_2[df_banco_2["Debito_limpio"].notna()].copy()

# =========================
# NARANJA = REPETIDOS DESBALANCEADOS
# =========================
conteo_bimestre = df_bimestre_validos["Total_limpio"].value_counts()
conteo_banco_total = pd.concat([
    df_banco_1_validos["Debito_limpio"],
    df_banco_2_validos["Debito_limpio"]
]).value_counts()

todos_los_importes = set(conteo_bimestre.index).union(set(conteo_banco_total.index))
importes_naranja = set()

for imp in todos_los_importes:
    cant_bim = conteo_bimestre.get(imp, 0)
    cant_bank = conteo_banco_total.get(imp, 0)
    if cant_bim != cant_bank and (cant_bim > 1 or cant_bank > 1):
        importes_naranja.add(imp)

filas_naranjas_bimestre = df_bimestre_validos.loc[
    df_bimestre_validos["Total_limpio"].isin(importes_naranja),
    "_excel_row"
].tolist()

filas_naranjas_banco_1 = df_banco_1_validos.loc[
    df_banco_1_validos["Debito_limpio"].isin(importes_naranja),
    "_excel_row"
].tolist()

filas_naranjas_banco_2 = df_banco_2_validos.loc[
    df_banco_2_validos["Debito_limpio"].isin(importes_naranja),
    "_excel_row"
].tolist()

# =========================
# PASO 1: BIMESTRE vs BANCO 1
# =========================
conciliados_bim_1, resto_bim_1, conciliados_bank_1, no_en_bimestre_1 = conciliar_uno_a_uno(
    df_bimestre_validos,
    "Total_limpio",
    df_banco_1_validos,
    "Debito_limpio"
)

columnas_bimestre = df_bimestre_validos.columns.tolist()
resto_bim_1 = resto_bim_1[columnas_bimestre].copy()

# =========================
# PASO 2: RESTO DE BIMESTRE vs BANCO 2
# =========================
conciliados_bim_2, resto_bim_final, conciliados_bank_2, no_en_bimestre_2 = conciliar_uno_a_uno(
    resto_bim_1,
    "Total_limpio",
    df_banco_2_validos,
    "Debito_limpio"
)
resto_bim_final = resto_bim_final[columnas_bimestre].copy()

# =========================
# FILAS A PINTAR
# =========================
filas_amarillas_bimestre = resto_bim_final["_excel_row"].tolist()
filas_grises_bimestre = (
    df_bimestre_ignorado["_excel_row"].tolist()
    + bimestre_invalidos["_excel_row"].tolist()
)

filas_amarillas_banco_1 = no_en_bimestre_1["_excel_row"].tolist()
filas_amarillas_banco_2 = no_en_bimestre_2["_excel_row"].tolist()

# =========================
# GUARDAR COPIAS RESALTADAS
# =========================
salida_bimestre = "Informacion bimestre SIRC_resaltado.xlsx"
salida_banco_1 = "Estado de cuenta mes 1 resaltado.xlsx"
salida_banco_2 = "Estado de cuenta mes 2 resaltado.xlsx"

pintar_filas(
    file_bimestre,
    salida_bimestre,
    filas_amarillas=filas_amarillas_bimestre,
    filas_grises=filas_grises_bimestre,
    filas_naranjas=filas_naranjas_bimestre
)

pintar_filas(
    file_banco_1,
    salida_banco_1,
    filas_amarillas=filas_amarillas_banco_1,
    filas_grises=[],
    filas_naranjas=filas_naranjas_banco_1
)

pintar_filas(
    file_banco_2,
    salida_banco_2,
    filas_amarillas=filas_amarillas_banco_2,
    filas_grises=[],
    filas_naranjas=filas_naranjas_banco_2
)

# =========================
# RESUMEN DE PARTIDAS PENDIENTES
# Amarillos + naranjas
# =========================
filas_resumen_bimestre = set(filas_amarillas_bimestre) | set(filas_naranjas_bimestre)
filas_resumen_banco = (
    set(filas_amarillas_banco_1) | set(filas_naranjas_banco_1) |
    set(filas_amarillas_banco_2) | set(filas_naranjas_banco_2)
)

df_pend_sistema = df_bimestre_validos[df_bimestre_validos["_excel_row"].isin(filas_resumen_bimestre)].copy()
df_pend_sistema_resumen = df_pend_sistema[["Proveedor", "Total_limpio"]].copy()
df_pend_sistema_resumen.columns = ["Nombre", "Monto"]
df_pend_sistema_resumen = df_pend_sistema_resumen.sort_values(["Nombre", "Monto"], na_position="last")

df_pend_banco_total = pd.concat([df_banco_1_validos, df_banco_2_validos], ignore_index=True)
df_pend_banco = df_pend_banco_total[df_pend_banco_total["_excel_row"].isin(filas_resumen_banco)].copy()
# crear columna nombre fallback
df_pend_banco["Nombre_final"] = df_pend_banco["Asunto"]

# si Asunto está vacío → usar Descripción
df_pend_banco["Nombre_final"] = df_pend_banco["Nombre_final"].fillna("")
df_pend_banco.loc[
    df_pend_banco["Nombre_final"].str.strip() == "",
    "Nombre_final"
] = df_pend_banco["Descripción"]

# si todavía está vacío → poner texto genérico
df_pend_banco["Nombre_final"] = df_pend_banco["Nombre_final"].fillna("SIN ASUNTO")

# usar esto en el resumen
df_pend_banco_resumen = df_pend_banco[["Nombre_final", "Debito_limpio"]].copy()
df_pend_banco_resumen.columns = ["Nombre", "Monto"]
df_pend_banco_resumen = df_pend_banco_resumen.sort_values(["Nombre", "Monto"], na_position="last")

salida_resumen = "Partidas_pendientes.xlsx"
crear_resumen_partidas(salida_resumen, df_pend_sistema_resumen, df_pend_banco_resumen)

print("Archivos generados:")
print(salida_bimestre)
print(salida_banco_1)
print(salida_banco_2)
print(salida_resumen)
