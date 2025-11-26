# app.py
from flask import Flask, render_template, request, send_file, redirect, url_for
import pandas as pd
import os
import re
import time
import numpy as np
from datetime import datetime, timedelta
from openpyxl import load_workbook

app = Flask(__name__)


BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DATA_DIR = os.path.join(BASE_DIR, "data")
SALIDA_DIR = os.path.join(BASE_DIR, "SALIDA")

os.makedirs(DATA_DIR, exist_ok=True)
os.makedirs(SALIDA_DIR, exist_ok=True)



def cargar_datos(archivo_excel):
    print("Cargando datos desde el archivo:", archivo_excel)
    try:
        df = pd.read_excel(archivo_excel)
        df.columns = df.columns.astype(str).str.strip()
        df = df.fillna(0)
        print("Datos cargados correctamente.")
        return df
    except FileNotFoundError:
        print("Error: El archivo no fue encontrado:", archivo_excel)
        return None
    except Exception as e:
        print(f"Error al cargar los datos: {e}")
        return None

def clasificar_filas(df):
    print("Aplicando clasificación de SKUs y reglas por línea (ABC)...")
    df = df.copy()

    # Asegurar columnas mínimas
    for col in ['VENTAS', 'DISPERSIÓN', 'TIEMPO']:
        if col not in df.columns:
            df[col] = 0

    # ===================== CLASIFICACION_SKU =====================
    df['CLASIFICACION_SKU'] = "NORMAL"

    # 1. SKU NUEVO
    mask_sku_nuevo = (df['VENTAS'] >= 0) & (df['DISPERSIÓN'] >= 3) & (df['TIEMPO'] <= 25)
    df.loc[mask_sku_nuevo, 'CLASIFICACION_SKU'] = "SKU NUEVO PARA LA TIENDA"

    # 2. MALA ROTACION
    mask_mala_rot = (df['VENTAS'] <= 1) & (df['DISPERSIÓN'] >= 3) & (df['TIEMPO'] > 25) & (df['TIEMPO'] < 45)
    df.loc[mask_mala_rot, 'CLASIFICACION_SKU'] = "SKU DE BAJA ROTACION EN TIENDA"

    # 3. POSIBLE ENCARGO
    mask_pos_enc = (df['VENTAS'] <= 1) & (df['DISPERSIÓN'] < 3) & (df['TIEMPO'] < 30)
    df.loc[mask_pos_enc, 'CLASIFICACION_SKU'] = "POSIBLE ENCARGO"

    # 4. EMG - TM
    mask_tienda_merc = (df['VENTAS'] <= 0) & (df['DISPERSIÓN'] < 3) & (df['TIEMPO'] >= 30)
    df.loc[mask_tienda_merc, 'CLASIFICACION_SKU'] = "ENCARGO MAL GESTIONADO - TIENDA MERCADO"

    # Reglas especiales por tienda
    df['TIENDA_STR'] = df['TIENDA'].astype(str)

    outlet106 = ['10601']
    df.loc[df['TIENDA_STR'].isin(outlet106), 'CLASIFICACION_SKU'] = "OUTLET GUAYABAL"
    
    outlet107 = ['10701']
    df.loc[df['TIENDA_STR'].isin(outlet107), 'CLASIFICACION_SKU'] = "OUTLET ITAGUI"
    
    muestra = ['13301']
    df.loc[df['TIENDA_STR'].isin(muestra), 'CLASIFICACION_SKU'] = "MUESTRA GUARNE 2"

    # Condiciones y resultados para la columna DISTRIBUCIÓN
    condiciones = [
        # OUTLET ITAGUI
        (df['CLASIFICACION_SKU'] == 'OUTLET ITAGUI') & (df['ABC'].isin(['B1','B2','B3','C1','C2','C3','D'])), #1
        (df['CLASIFICACION_SKU'] == 'OUTLET ITAGUI') & (df['ABC'].isin(['A1','A2','A3'])), #2

        # OUTLET GUAYABAL
        (df['CLASIFICACION_SKU'] == 'OUTLET GUAYABAL') & (df['ABC'].isin(['C1','C2','C3','D'])) & (df['DISPERSIÓN'] < 3) & (df['TIEMPO'] > 30),
        (df['CLASIFICACION_SKU'] == 'OUTLET GUAYABAL') & (df['ABC'].isin(['C1','C2','C3','D'])) & (df['DISPERSIÓN'] < 3) & (df['TIEMPO'] <= 30),
        (df['CLASIFICACION_SKU'] == 'OUTLET GUAYABAL') & (df['ABC'].isin(['C1','C2','C3','D'])) & (df['DISPERSIÓN'] >= 3) & (df['TIEMPO'] >= 0), 
        (df['CLASIFICACION_SKU'] == 'OUTLET GUAYABAL') & (df['ABC'].isin(['A1','A2','A3','B1','B2','B3'])), #6
        

        # NORMAL
        (df['CLASIFICACION_SKU'] == 'NORMAL') & (df['ABC'] == 'D'), #7
        (df['CLASIFICACION_SKU'] == 'NORMAL') & (df['ABC'].isin(['C1','C2','C3'])), #8
        (df['CLASIFICACION_SKU'] == 'NORMAL') & (df['ABC'].isin(['A2','A3','B1','B2','B3'])), #9
        (df['CLASIFICACION_SKU'] == 'NORMAL') & (df['ABC'] == 'A1') & (df['TIEMPO'] <= 25) & (df['DISPERSIÓN'] >= 3), #10
        (df['CLASIFICACION_SKU'] == 'NORMAL') & (df['ABC'] == 'A1') & (df['TIEMPO'] <= 25) & (df['DISPERSIÓN'] < 3), #11
        (df['CLASIFICACION_SKU'] == 'NORMAL') & (df['ABC'] == 'A1') & (df['TIEMPO'] > 25), #11

        # EMG - TM
        (df['CLASIFICACION_SKU'] == 'ENCARGO MAL GESTIONADO - TIENDA MERCADO') & (df['ABC'] == 'D'), #12
        (df['CLASIFICACION_SKU'] == 'ENCARGO MAL GESTIONADO - TIENDA MERCADO') & (df['ABC'].isin(['C1','C2','C3'])), #13
        (df['CLASIFICACION_SKU'] == 'ENCARGO MAL GESTIONADO - TIENDA MERCADO') & (df['ABC'].isin(['A1','A2','A3','B1','B2','B3'])), #14

        # SKU DE BAJA ROTACION EN TIENDA
        (df['CLASIFICACION_SKU'] == 'SKU DE BAJA ROTACION EN TIENDA') & (df['ABC'] == 'D'), #15
        (df['CLASIFICACION_SKU'] == 'SKU DE BAJA ROTACION EN TIENDA') & (df['ABC'].isin(['C1','C2','C3'])),
        (df['CLASIFICACION_SKU'] == 'SKU DE BAJA ROTACION EN TIENDA') & (df['ABC'].isin(['A1','A2','A3','B1','B2','B3']))  & (df['TIEMPO'] >= 25),
        (df['CLASIFICACION_SKU'] == 'SKU DE BAJA ROTACION EN TIENDA') & (df['ABC'].isin(['A1','A2','A3','B1','B2','B3']))  & (df['TIEMPO'] < 25),

        # SKU NUEVO PARA LA TIENDA
        (df['CLASIFICACION_SKU'] == 'SKU NUEVO PARA LA TIENDA') & (df['ABC'].isin(['A1','A2','A3','B1','B2','B3'])),
        (df['CLASIFICACION_SKU'] == 'SKU NUEVO PARA LA TIENDA') & (df['ABC'].isin(['C1','C2','C3','D'])),        

        # POSIBLE ENCARGO
        (df['CLASIFICACION_SKU'] == 'POSIBLE ENCARGO') & (df['ABC'].isin(['C1','C2','C3'])),
        (df['CLASIFICACION_SKU'] == 'POSIBLE ENCARGO') & (df['ABC'] == 'D'),
        (df['CLASIFICACION_SKU'] == 'POSIBLE ENCARGO') & (df['ABC'].isin(['A1','A2','A3','B1','B2','B3'])),
        
        # MUESTRA
        (df['CLASIFICACION_SKU'] == 'MUESTRA GUARNE 2'),
    ]

    resultados = [
        # OUTLET ITAGUI
        'NO APLICA',
        'NO APLICA', #REVISAR TODO
        
        # OUTLET GUAYABAL
        'MANDAR A ITAGUI',
        'NO APLICA',
        'NO APLICA',
        'DISTRIBUCIÓN XYZ',
        
        
        'MANDAR A ITAGUI',
        'MANDAR A OUTLETS',
        'DISTRIBUCIÓN XYZ',
        'NO APLICA',
        'DISTRIBUCIÓN XYZ',
        'DISTRIBUCIÓN XYZ',
        
        'MANDAR A ITAGUI',
        'MANDAR A OUTLETS',
        'DISTRIBUCIÓN XYZ',
        
        
        'MANDAR A ITAGUI',
        'MANDAR A OUTLETS',
        'DISTRIBUCIÓN XYZ',
        'SACAR PROFUNDIDAD',
        
        
        'NO APLICA',
        'NO APLICA - REVISAR MOVIMIENTOS',
        'MANDAR A OUTLETS',
        'MANDAR A ITAGUI',
        'DISTRIBUCIÓN XYZ',
        '126133'
    ]

    df['DISTRIBUCIÓN'] = np.select(condiciones, resultados, default='SIN DISTRIBUCIÓN')

    print("Clasificación aplicada (CLASIFICACION_SKU + DISTRIBUCIÓN).")
    return df


def calcular_valor_transferencia(df):
    print("Calculando el valor de transferencia...")
    df = df.copy()
    # Evitar división por cero
    df.loc[:, 'TIEMPO'] = df['TIEMPO'].replace(0, np.nan)
    df.loc[:, 'Valor Transferencia'] = ((df['DISPERSIÓN'] * df['VENTAS']) / df['TIEMPO']).fillna(0) * 100
    df['TIEMPO'] = df['TIEMPO'].fillna(0)  # restaurar si hacía falta
    print("Valor de transferencia calculado con la nueva fórmula.")
    return df

def ordenar_tiendas(df):
    print("Ordenando tiendas por 'Valor Transferencia' y 'DISPERSIÓN' (de mayor a menor)...")
    df = df.sort_values(by=['Valor Transferencia', 'DISPERSIÓN'], ascending=[False, False])
    print("Tiendas ordenadas correctamente.")
    return df

def dividir_tiendas(df):
    print("Dividiendo tiendas en grupos...")
    df = df.copy()
    # Manejo seguro si las columnas de tallas no existen
    talla_cols = ['35', '36', '37', '38', '39', '40']
    for c in talla_cols:
        if c not in df.columns:
            df[c] = 0
    total_unidades_sku = df[talla_cols].sum().sum()
    # Si no hay unidades, devolvemos todo en reducir (evita dividir por cero)
    if total_unidades_sku == 0:
        print("Total de unidades del SKU es 0; no hay nivelación posible.")
        return pd.DataFrame(columns=df.columns), df.copy()
    umbral = round(total_unidades_sku / 7.5) 
    df['Total Unidades'] = df[talla_cols].sum(axis=1)
    df_nivelar = df.iloc[:umbral].copy()
    df_reducir = df.iloc[umbral:].copy()
    df_nivelar = df_nivelar.sort_values(by=['DISPERSIÓN'], ascending=True)
    df_reducir = df_reducir.sort_values(by=['DISPERSIÓN'], ascending=False)
    print(f"Umbral calculado con total de unidades del SKU: {umbral}")
    print("Tiendas divididas y reordenadas correctamente.")
    return df_nivelar, df_reducir

codigo_tienda = {
    "10101": 1, "10201": 2, "10401": 3, "10501": 4, "10601": 5,
    "10701": 6, "10801": 7, "10901": 8, "11001": 9, "11101": 10,
    "11201": 11, "11401": 12, "11501": 13, "11601": 14, "11801": 15,
    "12001": 16, "12101": 17, "12201": 18, "12301": 19, "12501": 20,
    "12601": 21, "12701": 22, "12801": 23, "12901": 24, "13001": 25,
    "13101": 26, "13301": 27, "13401": 28, "13501": 29, "13701": 30,
    "13601": 32, "13901":39, "14001":40
}

def redistribuir_inventario(tiendas_nivelar, tiendas_reducir, referencia, color, consecutivo):
    print(f"Redistribuyendo inventario para referencia {referencia}, color {color}...")
    movimientos = []
    datos_exportar = []
    fecha_entrega = (datetime.today() + timedelta(days=8)).strftime('%Y%m%d')

    def transferir(tiendas_nivelar, tiendas_reducir, max_recepcion, consecutivo):
        # Asegurar columnas de tallas
        talla_cols = ['35', '36', '37', '38', '39', '40']
        for talla in talla_cols:
            for index_reducir, tienda_reducir in tiendas_reducir.iterrows():
                cantidad_a_transferir = tienda_reducir.get(talla, 0)
                if cantidad_a_transferir > 0:
                    tiendas_nivelar = tiendas_nivelar.sort_values(by=[talla], ascending=True)
                    for index_nivelar, tienda_nivelar in tiendas_nivelar.iterrows():
                        if tienda_nivelar.get(talla, 0) < max_recepcion:
                            unidades_a_transferir = min(cantidad_a_transferir, max_recepcion - tienda_nivelar.get(talla, 0))
                            if unidades_a_transferir > 0:
                                # Actualizar valores en los DataFrames (usando .at)
                                tiendas_nivelar.at[index_nivelar, talla] = tienda_nivelar.get(talla, 0) + unidades_a_transferir
                                tiendas_reducir.at[index_reducir, talla] = tienda_reducir.get(talla, 0) - unidades_a_transferir

                                movimientos.append((tienda_nivelar['TIENDA'], talla, unidades_a_transferir, referencia, color, "reducir", tienda_reducir['TIENDA']))
                                codigo = codigo_tienda.get(str(tienda_reducir['TIENDA']), "")
                                datos_exportar.append([
                                    str(tienda_nivelar['TIENDA'])[:3], "CQT", str(codigo), consecutivo, referencia, color, talla,
                                    tienda_reducir['TIENDA'], "PAR", unidades_a_transferir, fecha_entrega,
                                    str(tienda_reducir['TIENDA'])[:3], "02"
                                ])
                                consecutivo += 1
                                cantidad_a_transferir -= unidades_a_transferir
                                if cantidad_a_transferir <= 0:
                                    break
        return tiendas_nivelar, tiendas_reducir, consecutivo

    # Primera vuelta: hasta 3 unidades por talla
    tiendas_nivelar, tiendas_reducir, consecutivo = transferir(tiendas_nivelar, tiendas_reducir, max_recepcion=3, consecutivo=consecutivo)

    # Segunda vuelta: absorber remanentes hasta llegar a 4 unidades por talla
    tiendas_nivelar, tiendas_reducir, consecutivo = transferir(tiendas_nivelar, tiendas_reducir, max_recepcion=4, consecutivo=consecutivo)

    print("Redistribución completada.")
    return tiendas_nivelar, tiendas_reducir, movimientos, datos_exportar, consecutivo

def procesar_datos_inicial(archivo_excel, carpeta_salida="SALIDA"):
    print("Iniciando procesamiento inicial (clasificación y export por DISTRIBUCIÓN)...")
    df = cargar_datos(archivo_excel)
    if df is None:
        return None

    # Aplicar clasificacion
    df = clasificar_filas(df)

    # Crear carpeta de salida si no existe
    if not os.path.exists(carpeta_salida):
        os.makedirs(carpeta_salida)
        print(f"Carpeta creada: {carpeta_salida}")

    # Exportar por DISTRIBUCIÓN (un archivo por cada valor)
    if 'DISTRIBUCIÓN' in df.columns:
        print("\nExportando archivos por cada DISTRIBUCIÓN a la carpeta:", carpeta_salida)
        grupos = dict(tuple(df.groupby('DISTRIBUCIÓN')))

        for clasificacion, df_sub in grupos.items():
            safe_name = re.sub(r'[\\/*?:"<>|]', "_", str(clasificacion))
            safe_name = safe_name.replace(" ", "_")[:180]  # limitar largo nombre
            ruta = os.path.join(carpeta_salida, f"{safe_name}.xlsx")
            df_sub.to_excel(ruta, index=False)
            print(f"  - {ruta}  ({len(df_sub)} filas)")
    else:
        print("No se encontró la columna 'DISTRIBUCIÓN' para exportar por distribución.")

    print("Export por DISTRIBUCIÓN completado.")
    return df  # devolvemos df clasificado por si se quiere usar

# -----------------------
# PROCESAR ARCHIVOS POR DISTRIBUCIÓN (OPCION B: leer desde carpeta SALIDA)
# -----------------------
def procesar_archivos_distribuciones(carpeta_salida="SALIDA", solicitante="", notas=""):

    print("\n Iniciando procesamiento por archivos en carpeta:", carpeta_salida)
    if not os.path.exists(carpeta_salida):
        print("Carpeta de salida no existe:", carpeta_salida)
        return

    archivos = [f for f in os.listdir(carpeta_salida) if f.lower().endswith(".xlsx")]
    if not archivos:
        print("No hay archivos .xlsx en la carpeta SALIDA para procesar.")
        return

    # Variables globales donde almacenar salidas combinadas si se desea
    movimientos_global = []
    datos_exportar_global = []
    inventario_final_global = []

    consecutivo_global = 1

    for archivo in archivos:
        ruta = os.path.join(carpeta_salida, archivo)
        nombre_sin_ext = os.path.splitext(archivo)[0].upper()
        print(f"\nProcesando archivo: {ruta}")

        if "DISTRIBUCION_XYZ".upper() in nombre_sin_ext or "DISTRIBUCIÓN_XYZ".upper() in nombre_sin_ext:
            # Llama a la función que implementa la lógica XYZ (que leerá el archivo)
            tiendas_nivelar, tiendas_reducir, movimientos, datos_exportar, inventario_final, consecutivo_global = distribucion_xyz(ruta, consecutivo_global)
            movimientos_global.extend(movimientos)
            datos_exportar_global.extend(datos_exportar)
            if inventario_final is not None and not inventario_final.empty:
                inventario_final_global.append(inventario_final)
        elif "OUTLETS" in nombre_sin_ext:
            print("Archivo identificado como OUTLETS. Lógica pendiente.")
            distribucion_outlets(ruta)
        elif "PROFUNDIDAD" in nombre_sin_ext or "SACAR_PROFUNDIDAD" in nombre_sin_ext:
            print("Archivo identificado como PROFUNDIDAD. Lógica pendiente.")
            distribucion_profundidad(ruta)
        else:
            print(f"Archivo {archivo} no corresponde a una distribución conocida. Se omite.")

    # Exportar movimientos globales si se generaron
    if datos_exportar_global:
        columnas_exportar = [
            "Centro Operacion Dcto","Tipo Docto","Cons. Doc","Numero registro movto (n20)","Referencia Item",
            "Color","Talla","Bodega Salida","unidad de medida","cantidad","Fecha entrega (AAAAMMDD)",
            "Centro operación movto","unidad negocio movto"
        ]
        df_exportar = pd.DataFrame(datos_exportar_global, columns=columnas_exportar)
        df_exportar.to_excel("Movimientos.xlsx", index=False)
        print("MOVIMIENTOS GLOBAL EXPORTADOS CORRECTAMENTE: Movimientos.xlsx")

        # Añadir la hoja Documentos como hacías antes
        try:
            wb = load_workbook("Movimientos.xlsx")
            hoja_original = wb.active
            hoja_original.title = "Movimientos"

            encabezados = [
                "Centro Operacion", "Tipo Docto", "Cons. Documento", "Fecha Docto (AAAAMMDD)",
                "Codigo Solicitante", "Fecha Entrega (AAAAMMDD)",
                "Estado Docto (0=En elaboración, 1=Aprobado/Contabilizado, 2=Anulado)",
                "Notas Documento", "Bodega Salida", "Bodega Entrada"
            ]

            hoja_documentos = wb.create_sheet("Documentos", 0)
            hoja_documentos.append(encabezados)

            # Preguntar una sola vez (si el script se corre en modo interactivo)
            codigo_solicitante = solicitante
            notas_documento = notas


            fecha_actual = datetime.now()
            fecha_docto = fecha_actual.strftime("%Y%m%d")
            fecha_entrega = (fecha_actual + timedelta(days=8)).strftime("%Y%m%d")

            hoja_movimientos = wb["Movimientos"]
            for fila in hoja_movimientos.iter_rows(min_row=2, values_only=True):
                centro_operacion = fila[0]
                tipo_docto = fila[1]
                cons_documento = fila[2]
                bodega_salida = fila[7]
                bodega_entrada = f"{centro_operacion}01"

                hoja_documentos.append([
                    centro_operacion,
                    tipo_docto,
                    cons_documento,
                    fecha_docto,
                    codigo_solicitante,
                    fecha_entrega,
                    1,
                    notas_documento,
                    bodega_salida,
                    bodega_entrada
                ])

            # Eliminar duplicados
            datos_vistos = set()
            filas_a_eliminar = []
            for row in range(2, hoja_documentos.max_row + 1):
                fila_valores = tuple(hoja_documentos.cell(row=row, column=col).value for col in range(1, hoja_documentos.max_column + 1))
                if fila_valores in datos_vistos:
                    filas_a_eliminar.append(row)
                else:
                    datos_vistos.add(fila_valores)

            for row in reversed(filas_a_eliminar):
                hoja_documentos.delete_rows(row)

            wb.save("Movimientos.xlsx")
            print("Archivo 'Movimientos.xlsx' guardado y hoja 'Documentos' creada sin duplicados.")
        except Exception as e:
            print("No se pudo modificar 'Movimientos.xlsx':", e)

    # Exportar inventario final combinado si se generó
    if inventario_final_global:
        try:
            df_inventario_final = pd.concat(inventario_final_global, ignore_index=True)
            df_inventario_final.to_excel("Inventario_Final_Nivelado.xlsx", index=False)
            print("INVENTARIO FINAL NIVELADO EXPORTADO CORRECTAMENTE: Inventario_Final_Nivelado.xlsx")
        except Exception as e:
            print("Error exportando inventario final combinado:", e)

    print("\n Procesamiento por archivos en SALIDA finalizado.")
    return

# -----------------------
# IMPLEMENTACIÓN: DISTRIBUCIÓN XYZ (lee el archivo DISTRIBUCION_XYZ.xlsx)
# -----------------------
def distribucion_xyz(ruta_archivo_xyz, consecutivo_global=1):
    """
    Lee el archivo ruta_archivo_xyz (ej. SALIDA/DISTRIBUCION_XYZ.xlsx) y aplica
    la lógica completa de nivelación y redistribución que tenías en el script original.
    Devuelve (tiendas_nivelar, tiendas_reducir, movimientos, datos_exportar, inventario_final, consecutivo_global)
    """
    print(f"Leyendo archivo DISTRIBUCION XYZ desde: {ruta_archivo_xyz}")
    try:
        df_xyz = pd.read_excel(ruta_archivo_xyz)
        df_xyz.columns = df_xyz.columns.astype(str).str.strip()
        df_xyz = df_xyz.fillna(0)
    except Exception as e:
        print("❌ Error leyendo DISTRIBUCION_XYZ:", e)
        return pd.DataFrame(), pd.DataFrame(), [], [], pd.DataFrame(), consecutivo_global

    # Variables para acumulación
    total_movimientos = []
    total_datos_exportar = []
    inventario_final_list = []

    skus = df_xyz[['REFERENCIA', 'COLOR']].drop_duplicates()

    for _, sku in skus.iterrows():
        referencia = sku['REFERENCIA']
        color = sku['COLOR']
        print(f"Procesando SKU: Referencia {referencia}, Color {color}")
        df_sku = df_xyz[(df_xyz['REFERENCIA'] == referencia) & (df_xyz['COLOR'] == color)].copy()

        # Aplicar cálculo / ordenamiento / división / redistribución
        df_sku = calcular_valor_transferencia(df_sku)
        df_sku = ordenar_tiendas(df_sku)
        tiendas_nivelar, tiendas_reducir = dividir_tiendas(df_sku)

        if tiendas_nivelar.empty and tiendas_reducir.empty:
            print(f"No hay datos para nivelar para {referencia} - {color}.")
            continue

        tiendas_nivelar, tiendas_reducir, movimientos, datos_exportar, consecutivo_global = redistribuir_inventario(
            tiendas_nivelar, tiendas_reducir, referencia, color, consecutivo_global
        )

        total_movimientos.extend(movimientos)
        total_datos_exportar.extend(datos_exportar)
        # concatenar inventarios para reporte final
        inventario_final_list.append(pd.concat([tiendas_nivelar, tiendas_reducir], ignore_index=True))

    # Unir inventario final por todos los SKUs procesados (si existe)
    if inventario_final_list:
        df_inventario_final = pd.concat(inventario_final_list, ignore_index=True)
        # Evitar duplicados por tienda/referencia/color
        df_inventario_final = df_inventario_final.drop_duplicates(subset=['TIENDA', 'REFERENCIA', 'COLOR'])
    else:
        df_inventario_final = pd.DataFrame()

    print("Distribución XYZ: procesamiento por SKU finalizado.")
    return None, None, total_movimientos, total_datos_exportar, df_inventario_final, consecutivo_global

# -----------------------
# FUNCIONES PENDIENTES PARA OTRAS DISTRIBUCIONES (esqueleto)
# -----------------------
def distribucion_outlets(ruta_archivo_outlets):
    """
    Placeholder para la lógica de OUTLETS.
    Por ahora solo lee el archivo y lo deja listo para implementar.
    """
    print(f"Leyendo archivo OUTLETS: {ruta_archivo_outlets}")
    try:
        df = pd.read_excel(ruta_archivo_outlets)
        print(f"OUTLETS cargado ({len(df)} filas). Implementar lógica específica aquí.")
    except Exception as e:
        print("Error leyendo archivo OUTLETS:", e)
    return

def distribucion_profundidad(ruta_archivo_prof):
    """
    Placeholder para la lógica de SACAR PROFUNDIDAD.
    """
    print(f"Leyendo archivo PROFUNDIDAD: {ruta_archivo_prof}")
    try:
        df = pd.read_excel(ruta_archivo_prof)
        print(f"PROFUNDIDAD cargado ({len(df)} filas). Implementar lógica específica aquí.")
    except Exception as e:
        print("Error leyendo archivo PROFUNDIDAD:", e)
    return

# ===========================
# FLASK ROUTES
# ===========================
@app.route("/", methods=["GET", "POST"])
def home():
    if request.method == "POST":
        file = request.files.get("archivo")
        #solicitante = request.form.get("solicitante", "")
        #notas = request.form.get("notas", "")
        solicitante = request.form['solicitante']
        notas = request.form['notas']

        if file:
            # Guardar archivo subido en data/
            nombre_guardado = os.path.join(DATA_DIR, "NIVELACION DATA.xlsx")
            file.save(nombre_guardado)
            print(f"Archivo recibido y guardado en: {nombre_guardado}")

            # 1) Procesamiento inicial: clasificación y export por DISTRIBUCIÓN en SALIDA/
            df_clasificado = procesar_datos_inicial(nombre_guardado, carpeta_salida=SALIDA_DIR)

            # 2) Procesar los archivos que quedaron en SALIDA/ por distribución (OPCION B)
            procesar_archivos_distribuciones(carpeta_salida=SALIDA_DIR, solicitante=solicitante, notas=notas)


            mensaje = "Nivelación completada con exito"
            return render_template("index.html", mensaje=mensaje)

    return render_template("index.html")

# Ruta opcional para descargar Movimientos.xlsx si existe
@app.route("/descargar/movimientos")
def descargar_movimientos():
    ruta = os.path.join(BASE_DIR, "Movimientos.xlsx")
    if os.path.exists(ruta):
        return send_file(ruta, as_attachment=True)
    return redirect(url_for("home"))

# Ruta opcional para descargar Inventario final
@app.route("/descargar/inventario")
def descargar_inventario():
    ruta = os.path.join(BASE_DIR, "Inventario_Final_Nivelado.xlsx")
    if os.path.exists(ruta):
        return send_file(ruta, as_attachment=True)
    return redirect(url_for("home"))

# ===========================
# RUN
# ===========================
if __name__ == "__main__":
    app.run(debug=True)
