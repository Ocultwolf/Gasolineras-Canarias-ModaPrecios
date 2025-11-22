import os
import shutil
import time
import socket
import pandas as pd
import requests
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Border, Side
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.utils import get_column_letter

# 📌 Definir carpetas de resultados
carpeta_resultados = "./resultados"
carpeta_original = os.path.join(carpeta_resultados, "ORIGINAL")
carpeta_tf = os.path.join(carpeta_resultados, "Tenerife")
carpeta_gc = os.path.join(carpeta_resultados, "Gran Canaria")
os.makedirs(carpeta_original, exist_ok=True)
os.makedirs(carpeta_tf, exist_ok=True)
os.makedirs(carpeta_gc, exist_ok=True)


columnas_precios = ["Precio gasolina 95 E5", "Precio gasolina 98 E5", "Precio gasóleo A", "Precio gasóleo Premium"]
frames = {}

# 📌 Función para verificar conexión a internet
def esperar_internet(timeout=60):
    tiempo_inicial = time.time()
    while time.time() - tiempo_inicial < timeout:
        try:
            socket.create_connection(("8.8.8.8", 53), timeout=5)
            print("✅ Conexión a Internet detectada.")
            return True
        except OSError:
            print("⏳ Esperando conexión a Internet...")
            time.sleep(5)
    print("❌ No se detectó conexión a Internet en el tiempo límite.")
    return False

# 📌 Función para descargar el archivo de datos
def descargar_archivo(url, carpeta_destino):
    nombre_archivo = url.split('/')[-1]
    ruta_archivo = os.path.join(carpeta_destino, nombre_archivo)
    try:
        print("⬇ Descargando el archivo...")
        response = requests.get(url)
        if response.status_code == 200:
            with open(ruta_archivo, "wb") as archivo:
                archivo.write(response.content)
            print(f"✅ Archivo descargado en: {ruta_archivo}")
            return ruta_archivo
        else:
            print(f"❌ Error al descargar. Código {response.status_code}")
            return None
    except Exception as e:
        print(f"❌ Error en la descarga: {e}")
        return None

# 📌 Función para procesar el archivo y extraer datos
def procesar_archivo(ruta_archivo):
    print(f"📄 Procesando el archivo: {os.path.basename(ruta_archivo)}")
    df = pd.read_excel(ruta_archivo, header=3)
    headeroriginal = pd.read_excel(ruta_archivo, header=None, nrows=3)
    
    # Extraer la fecha del archivo
    header = headeroriginal.T.dropna(how="all").copy()
    header.columns = header.iloc[0]
    header = header[1:].reset_index(drop=True)
 


    hora = header["Fecha:"][0][-5:].replace(':','-')




 







    header["Fecha:"] = header["Fecha:"].str.extract(r'(\d{2}/\d{2}/\d{4})')
    header["Fecha:"] = pd.to_datetime(header["Fecha:"], format="%d/%m/%Y")
    fecha = header['Fecha:'][0].strftime('%Y-%m-%d')

    df['fecha'] = pd.to_datetime(df['Toma de datos'].str.split(' ').str[0], format='%d/%m/%Y')
    df = df[(df['fecha'] >= fecha - pd.Timedelta(days=7)) & (df['fecha'] <= fecha)]


    columnas_necesarias = ["Provincia", "Municipio", "Localidad", "Código postal", "Dirección", "Rótulo"] + columnas_precios
    df = df[columnas_necesarias]

    for columna in columnas_precios:
        
        df[columna] = (
            df[columna]
            .str.replace(",", ".")  # Reemplazar ',' por '.'
            .replace("", pd.NA)  # Convertir vacíos en NaN
            .astype(float)  # Convertir a float
            .mul(1000)  # Multiplicar por 1000 para convertir a entero
            
        )

    frames.update({'header': header, 'body': df})

    nombre = f'{fecha}__{hora}'
    print(nombre)
    return df, headeroriginal, nombre




def filtrar_Provincia(df,provincia, cp):


    df_provincial = df[df["Provincia"] == provincia].copy()

    df_provincial = df_provincial.sort_values(by="Código postal", ascending=True)
    df_provincial = df_provincial[df_provincial["Código postal"] < cp]



    gasolineras_bp = [ "BP SANTIDAD", "BP EL CARRIZAL", "BP ARGUINEGUIN","BP SAN LORENZO","BP SAN JOSE","BP CIDELMAR","BP CIUDAD JARDIN (CAN)", "BP LOMO LOS FRAILES","BP TAMARACEITE II","BP GUANARTEME","BP ALTAVISTA", "BP EL VERIL","BP CRUZ DE LA GALLINA LOMO LA FRANCIA","BP JINAMAR","BP LAS TERRAZAS","BP CRUCE DE MELENARA","BP EL CALERO","BP COOP SAN SEBASTIAN","BP SIAM MALL","BP POLIGONO GUIMAR","BP LOS CRISTIANOS","BP PLAYA LAS AMERICAS","BP EL RAMAL", "BP EL TROMPO", "BP PUERTO DE LA CRUZ", "BP TEJINA", "BP TACO NORTE", "BP CRUZ DEL SEÑOR", "BP AVENIDA 3 DE MAYO", " BP TACO", "BP TEGUESTE","BP AVENIDA 3 DE MAYO","BP GUIA"]

    datos = {'tipo': [], 'moda1': [], 'count_1': [], 'q3': [],
        'moda2': [], 'count_2': [], 'moda3': [], 'count_3': [],
        'ModasBP': [], 'Q3BP': [], 'count_BP': []}

    for columna in columnas_precios:
        
        tipo = columna.replace("Precio ", "")
        modas = df_provincial[columna].mode().to_list()
        count_1 = (df_provincial[columna] == modas[0]).sum()
        q3 = df_provincial[columna].quantile(0.75)

        # Almacenar primera moda y Q3
        datos['tipo'].append(tipo)
        datos['moda1'].append(modas)
        datos['count_1'].append(count_1)
        datos['q3'].append(q3)

    
        df_temp = df_provincial[~df_provincial[columna].isin(modas)].copy()

        for i in range(2, 4):  # moda2 y moda3

            modas = df_temp[columna].mode().to_list()
            count_actual = (df_temp[columna] ==modas[0]).sum()
            df_temp = df_temp[~df_temp[columna].isin(modas)]
        
            datos[f'moda{i}'].append(modas)
            datos[f'count_{i}'].append(count_actual)

        # Cálculo especial para BP en Tenerife
        
        
        df_bp = df_provincial[df_provincial["Rótulo"].isin(gasolineras_bp)]

        modas_bp = df_bp[columna].mode().to_list()
        count_bp = (df_bp[columna] == modas_bp[0]).sum()
        q3_bp = df_bp[columna].quantile(0.75)

        datos['ModasBP'].append(modas_bp)
        datos['Q3BP'].append(q3_bp)
        datos['count_BP'].append(count_bp)


    df_calculos = pd.DataFrame(datos)

    # Ajustar valores en df_calculos dividiendo por 1000 solo en columnas con "moda" o "q3"
    for col in df_calculos.columns:
        if "moda" in col.lower() or "q3" in col.lower():
            df_calculos[col] = df_calculos[col].apply(
                lambda x: [v / 1000 for v in x] if isinstance(x, list) else x / 1000
            )

    for col in df_provincial:
        if col in columnas_precios:
            df_provincial[col] = df_provincial[col].apply(
                lambda x: [v / 1000 for v in x] if isinstance(x, list) else x / 1000
            )

    


    return df_provincial, df_bp, df_calculos





# 📌 Función para detectar límites de una tabla en Excel
def detectar_rango_tabla(ws):
    filas_con_datos = []
    columnas_con_datos = set()

    for row in ws.iter_rows():
        for cell in row:
            if cell.value is not None:
                filas_con_datos.append(cell.row)
                columnas_con_datos.add(cell.column)

    if filas_con_datos and columnas_con_datos:
        return min(filas_con_datos), max(filas_con_datos), min(columnas_con_datos), max(columnas_con_datos)
    return None, None, None, None

# 📌 Función para aplicar formato de tabla en Excel
def aplicar_formato_tabla(ws, fila_inicio, fila_fin, col_inicio, col_fin, nombre_tabla):
    col_inicio_letra = get_column_letter(col_inicio)
    col_fin_letra = get_column_letter(col_fin)
    rango_tabla = f"{col_inicio_letra}{fila_inicio}:{col_fin_letra}{fila_fin}"

    # Evitar nombres duplicados
    nombre_tabla = nombre_tabla.replace(" ", "_")

    # Verificar si la tabla ya existe
    for tbl in ws._tables:
        if tbl.displayName == nombre_tabla:
            print(f"⚠ La tabla '{nombre_tabla}' ya existe en {ws.title}, omitiendo.")
            return

    tabla = Table(displayName=nombre_tabla, ref=rango_tabla)
    tabla.tableStyleInfo = TableStyleInfo(
        name="TableStyleMedium9", showFirstColumn=False, showLastColumn=False,
        showRowStripes=True, showColumnStripes=False
    )

    ws.add_table(tabla)

    # Aplicar bordes y alineación
    for row in ws.iter_rows(min_row=fila_inicio, max_row=fila_fin, min_col=col_inicio, max_col=col_fin):
        for cell in row:
            cell.alignment = Alignment(wrap_text=False, vertical="center", horizontal="left")
            cell.border = Border(left=Side(style="thin"), right=Side(style="thin"),
                                 top=Side(style="thin"), bottom=Side(style="thin"))

    print(f"✅ Tabla '{nombre_tabla}' creada en {ws.title} - Rango: {rango_tabla}")

# 📌 Función para formatear un archivo Excel
def formatear_excel(ruta_excel, nombre_provincia):
    wb = load_workbook(ruta_excel)

    nombres_tablas = {
        "Datos": f"Tabla_{nombre_provincia}_Completo",
        "BP": f"Tabla_{nombre_provincia}_BP",
        "Cálculos": f"Tabla_{nombre_provincia}_Calculos"
    }

    for sheet_name, nombre_tabla in nombres_tablas.items():
        if sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            fila_inicio, fila_fin, col_inicio, col_fin = detectar_rango_tabla(ws)
            if fila_inicio and fila_fin and col_inicio and col_fin:
                aplicar_formato_tabla(ws, fila_inicio, fila_fin, col_inicio, col_fin, nombre_tabla)
                ajustar_ancho_columnas(ws)  # Ajustar ancho de columnas

    wb.save(ruta_excel)
    print(f"✅ Formato aplicado a {ruta_excel}")




def ajustar_ancho_columnas(ws):
    for col in ws.columns:
        max_length = 0
        col_letter = get_column_letter(col[0].column)  # Obtener la letra de la columna
        for cell in col:
            if cell.value:
                max_length = max(max_length, len(str(cell.value)))
        ws.column_dimensions[col_letter].width = max_length + 2  # Ajuste con margen extra

# 📌 Función para guardar y formatear el archivo Excel
def guardar_y_formatear(nombre_provincia, datos, fecha, carpeta_destino):
    df_provincial, df_bp, df_calculos = datos
    ruta_excel = os.path.join(carpeta_destino, f"{fecha} -- {nombre_provincia}.xlsx")

    with pd.ExcelWriter(ruta_excel, engine="openpyxl") as writer:
        df_provincial.to_excel(writer, sheet_name="Datos", index=False)
        df_bp.to_excel(writer, sheet_name="BP", index=False)
        df_calculos.to_excel(writer, sheet_name="Cálculos", index=False)

    formatear_excel(ruta_excel, nombre_provincia)

# 📌 Función principal
def main():
    if esperar_internet():
        url = "https://geoportalgasolineras.es/geoportal/resources/files/preciosEESS_es.xls"
        ruta_archivo = descargar_archivo(url, carpeta_original)

        if ruta_archivo:
            df, headeroriginal, fecha = procesar_archivo(ruta_archivo)
            shutil.move(ruta_archivo, os.path.join(carpeta_original, f"{fecha} ORIGINAL.xlsx"))
            
            frames.update({
                'Tenerife': filtrar_Provincia(df,"SANTA CRUZ DE TENERIFE", 38700),
                'Las Palmas': filtrar_Provincia(df,"PALMAS (LAS)", 35500)
            })

            guardar_y_formatear("Tenerife", frames["Tenerife"], fecha, carpeta_tf)
            guardar_y_formatear("Las Palmas", frames["Las Palmas"], fecha, carpeta_gc)

            print("✅ Procesamiento finalizado con éxito.")
        else:
            print("❌ Error en la descarga del archivo.")
    else:
        print("❌ No hay conexión. Saliendo.")

if __name__ == "__main__":
    main()




