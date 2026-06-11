# -*- coding: utf-8 -*-
import os
from pdb import find_function
from sys import argv
import openpyxl
import oracledb
import requests as req
import re
import wget
import shutil
from xml.sax import parseString
import urllib3
import PyPDF2
import csv
import glob
import zipfile
from osgeo import ogr
import math
import platform
import subprocess
import geopandas as gpd
from openpyxl.utils.dataframe import dataframe_to_rows
from openpyxl.drawing.image import Image
import pandas as pd
import unicodedata
import base64
import sys
import requests
from bs4 import BeautifulSoup
import logging
import subprocess
import decimal
import importlib
import stat
import time
from datetime import datetime, timedelta
import traceback
from shapely import force_2d
from shapely.geometry import Polygon

def help():
    print(datetime.now(),'Error->> Se interrumpió la ejecución cuando el procesamiento ',funcion)
def estimar_det():
    bytes_totales = 0
    insumo_csv = work_dir +'/INSUMOS/TDT/CSV'
    with os.scandir(insumo_csv) as lista:
        for elemento_csv in lista:
            bytes_totales += elemento_csv.stat().st_size
    query = """select "K" from ESTATUS_PYTHON where "SECCION" = 'SERVICIO_TDT'"""
    print(datetime.now(),query)
    cursor.execute(query)
    results = cursor.fetchall()
    for result in results:
        K=float(result[0])
        t=K*bytes_totales*1.93/(1024*1024)
    query_estimacion="""UPDATE "ESTATUS_PYTHON" SET "T_RESTANTE"="""+str(t)+""" WHERE "SECCION"='SERVICIO_TDT'"""
    print(datetime.now(),query_estimacion)
    cursor.execute(query_estimacion)
    conexion_servicios.commit()
def estimar_png():
    bytes_totales = 0
    insumo_csv = work_dir +'/INSUMOS/TDT/CSV'
    with os.scandir(insumo_csv) as lista:
        for elemento_csv in lista:
            bytes_totales += elemento_csv.stat().st_size
    query = """select "K" from ESTATUS_PYTHON where "SECCION" = 'SERVICIO_TDT'"""
    #print(query)
    cursor.execute(query)
    results = cursor.fetchall()
    for result in results:
        K=float(result[0])
    t=K*bytes_totales*0.03535/(1024*1024)
    query_estimacion="""UPDATE "ESTATUS_PYTHON" SET "T_RESTANTE"="""+str(t)+""" WHERE "SECCION"='SERVICIO_TDT'"""
    #print(query_estimacion)
    cursor.execute(query_estimacion)
    conexion_servicios.commit()
def estimar_kmz_ac():
    bytes_totales = 0
    insumo_csv = work_dir +'/INSUMOS/TDT/CSV'
    with os.scandir(insumo_csv) as lista:
        for elemento_csv in lista:
            bytes_totales += elemento_csv.stat().st_size
    query = """select "K" from ESTATUS_PYTHON where "SECCION" = 'SERVICIO_TDT'"""
    #print(query)
    cursor.execute(query)
    results = cursor.fetchall()
    for result in results:
        K=float(result[0])
    t=K*bytes_totales*0.0222/(1024*1024)
    query_estimacion="""UPDATE "ESTATUS_PYTHON" SET "T_RESTANTE"="""+str(t)+""" WHERE "SECCION"='SERVICIO_TDT'"""
    #print(query_estimacion)
    cursor.execute(query_estimacion)
    conexion_servicios.commit()
def estimar_kmz_zc():
    bytes_totales = 0
    insumo_csv = work_dir +'/INSUMOS/TDT/CSV'
    with os.scandir(insumo_csv) as lista:
        for elemento_csv in lista:
            bytes_totales += elemento_csv.stat().st_size
    query = """select "K" from ESTATUS_PYTHON where "SECCION" = 'SERVICIO_TDT'"""
    #print(query)
    cursor.execute(query)
    results = cursor.fetchall()
    for result in results:
        K=float(result[0])
    t=K*bytes_totales*0.0066/(1024*1024)
    query_estimacion="""UPDATE "ESTATUS_PYTHON" SET "T_RESTANTE"="""+str(t)+""" WHERE "SECCION"='SERVICIO_TDT'"""
    #print(query_estimacion)
    cursor.execute(query_estimacion)
    conexion_servicios.commit()
def borrar_servicios():
    query = """UPDATE ESTACIONES SET ACTUAL=2, EDITABLE=0 WHERE SERVICIO = 'TDT' AND EDITABLE=1"""
    cursor.execute(query)
    conexion_servicios.commit()
    print(query)
    print("""Borra registros en lotes para evitar sobrecargar la base de datos.""")
    script = "/u01/cpcrelusr/borrar_borrables.py"
    with open('borrablesTDT.out', 'w') as outfile:
        subprocess.Popen(['nohup', 'python3', script], stdout=outfile, stderr=subprocess.STDOUT)
def normalize_string(input_string):
    normalized_string = unicodedata.normalize('NFD', input_string).encode('ascii', 'ignore').decode('utf-8')
    return normalized_string
def ajustar_latitud(latitud):
    # Convertir la latitud a Decimal para mantener la precisión
    latitud = decimal.Decimal(latitud)
    while True:
        # Truncar la latitud a tres decimales
        latitud_truncada = latitud.quantize(decimal.Decimal('0.000'))
        # Ejecutar la consulta SQL para contar los registros que coinciden con la latitud truncada
        cursor.execute("""
            SELECT COUNT(*) 
            FROM estaciones 
            WHERE servicio = 'TDT' 
            AND editable = 1 
            AND TRUNC(latitud, 3) = :latitud
        """, {'latitud': float(latitud_truncada)})
        # Obtener el resultado de la consulta
        count = cursor.fetchone()[0]
        # Si no hay coincidencias, devolver la latitud actual
        if count == 0:
            return float(latitud)
        # Si hay coincidencias, incrementar la latitud en 0.001 y repetir el proceso
        latitud += decimal.Decimal('0.001')
def det():
    print(datetime.now(),'Comenzando registro de datos técnicos')
    os.chdir(work_dir)
    dir_XLSX = work_dir + '/INSUMOS/TDT/XLSX/'
    dir_CSV = work_dir + '/INSUMOS/TDT/CSV/'
    dir_SHP = work_dir + '/INSUMOS/TDT/SHP/'
    rangos={}
    rangos[2]='54 - 60'
    rangos[3]='60 - 66'
    rangos[4]='66 - 72'
    rangos[5]='76 - 82'
    rangos[6]='82 - 88'
    rangos[7]='174 - 180'
    rangos[8]='180 - 186'
    rangos[9]='186 - 192'
    rangos[10]='192 - 198'
    rangos[11]='198 - 204'
    rangos[12]='204 - 210'
    rangos[13]='210 - 216'
    rangos[14]='470 - 476'
    rangos[15]='476 - 482'
    rangos[16]='482 - 488'
    rangos[17]='488 - 494'
    rangos[18]='494 - 500'
    rangos[19]='500 - 506'
    rangos[20]='506 - 512'
    rangos[21]='512 - 518'
    rangos[22]='518 - 524'
    rangos[23]='524 - 530'
    rangos[24]='530 - 536'
    rangos[25]='536 - 542'
    rangos[26]='542 - 548'
    rangos[27]='548 - 554'
    rangos[28]='554 - 560'
    rangos[29]='560 - 566'
    rangos[30]='566 - 572'
    rangos[31]='572 - 578'
    rangos[32]='578 - 584'
    rangos[33]='584 - 590'
    rangos[34]='590 - 596'
    rangos[35]='596 - 602'
    rangos[36]='602 - 608'
     #En windows no tiene relevancia el uso de mayusculas y minusculas
    #listResultsMay = list(sorted(set(glob.glob(os.path.join(dir_XLSX, '*.XLSX')))))
    listResultsMin = list(sorted(set(glob.glob(os.path.join(dir_XLSX, '*.xlsx')))))
    #lista_de_XLSXs = listResultsMay + listResultsMin
    lista_de_XLSXs = listResultsMin
    for x in lista_de_XLSXs:
        excel_dataframe = openpyxl.load_workbook(x)
        dataframe = excel_dataframe.active
        data = []
        tope = dataframe.max_row
        registros = tope - 5
        counter = 0
        for row in dataframe:
            if str(row[1].value) in str(row[12].value):
                counter += 1
                file = normalize_string(str(row[12].value))
                duda_csv = dir_CSV+file+'.csv'
                duda_shp = dir_SHP+file+'.shp'
                duda_shx = dir_SHP+file+'.shx'
                existencia_csv=os.path.isfile(duda_csv)
                existencia_shp=os.path.isfile(duda_shp)
                existencia_shx=os.path.isfile(duda_shx)
                if existencia_csv:
                    pass
                else:
                    print(datetime.now(),'Falta el archivo: ', duda_csv)
                existencia_shp=os.path.isfile(duda_shp)
                if existencia_shp:
                    pass
                else:
                    print(datetime.now(),'Falta el archivo: ', duda_shp)
                existencia_shx=os.path.isfile(duda_shx)
                if existencia_shx:
                    pass
                else:
                    print(datetime.now(),'Falta el archivo: ', duda_shx)
                all_files=existencia_csv and existencia_shp and existencia_shx            
                print(row[12].value,all_files)
                if (all_files):
                    procesar = True
                    tipo_de_transmisor = str(row[0].value)
                    distintivo = str(row[1].value)
                    canal = (row[3].value)
                    if canal == 'Canal': tipo=type(canal)
                    else: 
                        canal = int (canal)
                        cic = 48
                        if canal < 14 : cic = 43
                        if canal < 7 : cic = 35
                        cic = str(cic)
                    frecuencia=rangos[canal]
                    canal = str(canal)
                    poblacion_principal = str(row[4].value)
                    entidad = str(row[5].value)   
                    latitud = ''
                    posicion=0
                    for c in str(row[6].value):
                        if c.isnumeric():
                            posicion +=1
                            latitud=latitud+c
                            if (posicion ==2):
                                latitud=latitud+'.'
                    lati = float(latitud)
                    latitud = (int(lati))+(((int((100*(lati-(int(lati))))))+((int((100*((100*(lati-(int(lati))))-(int((100*(lati-(int(lati))))))))))/60))/60)
                    latitud = str(latitud)
                    #Ajustaremos la latitud con una milesima para evitar perdodas por superponerlas en las mismas coordenadas dentro de la api de google
                    lata=latitud[:6]
                    f_lata=float(lata)
                    latitud=str(ajustar_latitud(f_lata))
                    longitud = ''
                    posicion=0
                    for c in str(row[7].value):
                        if c.isnumeric():
                            posicion +=1
                            longitud=longitud+c
                            if (int(longitud[0])==1 and posicion==3):
                                longitud=longitud+'.'
                            if (int(longitud[0])> 7 and posicion ==2):
                                longitud=longitud+'.'
                    longitud = '-'+longitud
                    long = float(longitud)
                    longitud = (int(long))-(((int((100*(abs(long) -abs((int(long)))))))+((int((100*((100*(abs(long) -abs((int(long)))))-(int((100*(abs(long) -abs((int(long)))))))))))/60))/60)
                    longitud = str(longitud)
                    acesli = str(row[8].value)
                    if acesli == 'None': acesli='NULL'
                    valor = row[9].value
                    try: 
                        haat = str(float(valor)) 
                    except (TypeError, ValueError): 
                        haat = 'NULL'
                    potencia = str(row[10].value)
                    tipo_de_antena = str(row[11].value)
                    nombre_de_archivo = file
                    if procesar:
                        #print('Si hay archivo')
                        query= ("""INSERT INTO ESTACIONES (TIPO_DE_TRANSMISOR, DISTINTIVO, SERVICIO,  CANAL, FRECUENCIA, CIC, POBLACION_PRINCIPAL, ENTIDAD, LATITUD, LONGITUD, ACESLI, HAAT, POTENCIA, TIPO_DE_ANTENA, NOMBRE_DE_ARCHIVO, XLSX_SERVICIO_DET ) VALUES ('"""+ tipo_de_transmisor+"""','"""+distintivo+"""','TDT','"""+canal+"""','"""+frecuencia+"""',"""+cic+""",'"""+poblacion_principal+"""','"""+entidad+"""',"""+latitud+""","""+longitud+""","""+acesli+""","""+haat+""","""+potencia+""",'"""+tipo_de_antena+"""','"""+nombre_de_archivo+"""',1)""")
                        try:
                            print(datetime.now(), query)  # Si falla aqui vemos la query que no se proceso
                            cursor.execute(query)
                            conexion_servicios.commit()
                        except Exception as e:
                            print(datetime.now(), 'Error al procesar la consulta:', query)
                            print('Detalle del error:', str(e))          
        if consulta_abortar():
            abortar()
        break
    print(datetime.now(),'Finalizo los registros DET de TDT' )
def clean_det():
    print(datetime.now(),'Comienza la depuración de los registros DET de TDT' )
    # Obtener los distintivos que se quedan en editables
    query = "SELECT DISTINCT DISTINTIVO FROM ESTACIONES WHERE EDITABLE=1 AND SERVICIO='TDT' AND TIPO_DE_TRANSMISOR = 'PRINCIPAL'"
    print(datetime.now(),query)
    cursor.execute(query)
    distintivos_que_se_quedan = [row[0] for row in cursor]
    print(datetime,'Distintivos que se quedan: ',len(distintivos_que_se_quedan))

    # Obtener todos los distintivos de editables
    query = "SELECT DISTINCT DISTINTIVO FROM ESTACIONES WHERE EDITABLE=1 AND SERVICIO='TDT'"
    print(datetime.now(),query)
    cursor.execute(query)
    todos_los_distintivos = [row[0] for row in cursor]
    print(datetime,'Total de Distintivos registrados: ',len(todos_los_distintivos))

    # Calcular los distintivos que se borrarán
    distintivos_a_borrar = set(todos_los_distintivos) - set(distintivos_que_se_quedan)
    print(datetime,'Total de Distintivos a borrar: ',len(distintivos_a_borrar))

    # Borrar los distintivos que no contienen al menos un registro con TIPO_DE_TRANSMISOR = 'PRINCIPAL'
    for distintivo in distintivos_a_borrar:
        query= "DELETE FROM ESTACIONES WHERE SERVICIO= 'TDT' AND EDITABLE=1 AND DISTINTIVO = '"+distintivo+"'"
        print(datetime.now(),query)
        cursor.execute(query)
        conexion_servicios.commit()

def rpc():
    '''
    Versión dinámica y robusta (Enero 2026 en adelante)
    
    El sitio ahora publica:
    - Un archivo TV: 2_infraestructura_estaciones_tv_[DDMMYYYY].xlsx
    
    Los enlaces "Descargar" en la página /downloads son botones que apuntan a URLs directas
    en /vrpc/assets/publish/uploads/infraestructura/
    https://rpc.ift.org.mx/vrpc/assets/publish/uploads/infraestructura/1_infraestructura_estaciones_radio_am_fm_26122025.xlsx
    https://rpc.ift.org.mx/vrpc/assets/publish/uploads/infraestructura/2_infraestructura_estaciones_tv_26122025.xlsx
    
    Esta versión:
    1. Obtiene el HTML de la página de descargas.
    2. Busca todas las URLs que terminen en .xlsx (capturando tanto relativas como absolutas).
    3. Selecciona automáticamente la más reciente para TV basada en el patrón de fecha.
    4. Descarga ese archivo y lo procesa solo para estaciones TDT.
    '''
    path_xlsx = work_dir + '/RPC_TDT/'
    if os.path.isdir(path_xlsx):
        shutil.rmtree(path_xlsx)
    os.makedirs(path_xlsx, exist_ok=True)

    print(datetime.now(), 'Obteniendo página de descargas para encontrar el XLSX más reciente...')
    logging.info('Obteniendo HTML de https://rpc.ift.org.mx/vrpc/visor/downloads')

    try:
        infra_web = req.get('https://rpc.ift.org.mx/vrpc/visor/downloads', verify=True, timeout=120)
        infra_web.raise_for_status()
        content = infra_web.text  # Usamos .text para mejor manejo de regex en HTML
        logging.info('Página de descargas obtenida exitosamente')
    except Exception as e:
        print(datetime.now(), 'Error al obtener la página de descargas:', str(e))
        logging.error(f'Error obteniendo página: {str(e)}')
        raise

    # Patrón amplio para capturar cualquier href que termine en .xlsx
    # Captura tanto rutas relativas como URLs completas
    xlsx_links = re.findall(r'href=["\']([^"\']*\.xlsx)["\']', content, re.IGNORECASE)

    if not xlsx_links:
        print(datetime.now(), 'No se encontraron enlaces .xlsx en la página. El sitio pudo haber cambiado nuevamente.')
        logging.warning('No se encontraron enlaces XLSX en el HTML')
        raise ValueError('No se detectaron archivos XLSX en la página de descargas')

    # Convertir a URLs absolutas y filtrar las de TV
    base_url = 'https://rpc.ift.org.mx'
    radio_candidates = []
    
    for link in xlsx_links:
        if link.startswith('http'):
            full_url = link
        else:
            full_url = base_url + link if link.startswith('/') else base_url + '/' + link
        
        # Filtrar por nombre característico de TV
        if 'tv' in full_url.lower():
            radio_candidates.append(full_url)

    if not radio_candidates:
        print(datetime.now(), 'No se encontró enlace para estaciones de TV')
        logging.warning('No hay candidatos para TDT')
        raise ValueError('Archivo de TDT no encontrado en la página')

    # Seleccionar el más reciente: extraer fecha DDMMYYYY del nombre y ordenar
    def extract_date(url):
        """
        Extrae fecha del nombre del archivo en formato:
        - DDMMYYYY, ejemplo: 26122025
        - DDMMYY, ejemplo: 261225

        Devuelve un datetime para ordenar correctamente.
        Si no encuentra fecha válida, devuelve datetime.min.
        """
        match = re.search(r'(\d{6}|\d{8})\.xlsx$', url, re.IGNORECASE)

        if not match:
            return datetime.min

        raw_date = match.group(1)

        try:
            if len(raw_date) == 8:
                # DDMMYYYY
                return datetime.strptime(raw_date, '%d%m%Y')

            if len(raw_date) == 6:
                # DDMMYY -> se interpreta como 20YY
                day = raw_date[0:2]
                month = raw_date[2:4]
                year = '20' + raw_date[4:6]
                normalized_date = day + month + year
                return datetime.strptime(normalized_date, '%d%m%Y')

        except ValueError:
            logging.warning(f'Fecha inválida detectada en URL: {url}')
            return datetime.min

        return datetime.min

    radio_candidates.sort(key=extract_date, reverse=True)
    url_selected = radio_candidates[0]

    print(datetime.now(), f'Selectedo archivo más reciente para TDT: {url_selected}')
    logging.info(f'Archivo seleccionado para TDT: {url_selected}')

    # Descarga del archivo seleccionado
    archivo_destino = f'{path_xlsx}RPC_TDT.xlsx'

    try:
        print(datetime.now(), 'Descargando archivo de TDT...')
        respuesta = req.get(url_selected, verify=True, timeout=180)
        respuesta.raise_for_status()
        with open(archivo_destino, 'wb') as f:
            f.write(respuesta.content)
        print(datetime.now(), 'Descarga completada')
        logging.info(f'Descarga exitosa: {url_selected}')
    except Exception as e:
        print(datetime.now(), 'Error en descarga:', str(e))
        logging.error(f'Error descarga: {str(e)}')
        raise
    queries = []
    excel_dataframe = openpyxl.load_workbook(work_dir + '/RPC_TDT/RPC_TDT.xlsx')
    dataframe = excel_dataframe.active
    data = []
    tope = dataframe.max_row
    registros = tope - 5
    counter = 0
    for row in dataframe:
        counter += 1
        if counter > 2 :
            concesionario = str(row[6].value)
            folio_electronico_rpc = str(row[1].value)
            tipo_de_concesion = str(row[4].value)
            tipo_de_uso = str(row[5].value)
            distintivo = str(row[7].value)
            query =''
            if distintivo == 'None':
                query = ''
            else:
                query=(""" UPDATE ESTACIONES SET CONCESIONARIO = '"""+concesionario+"""', FOLIO_ELECTRONICO_RPC = '"""+folio_electronico_rpc+"""', TIPO_DE_CONCESION = '"""+tipo_de_concesion+
                       """', TIPO_DE_USO = '"""+tipo_de_uso+"""', XLSX_SERVICIO_RPC = 1 where (EDITABLE=1 AND DISTINTIVO = '"""+distintivo+"""' and SERVICIO = 'TDT')""")
                cursor.execute(query)
                conexion_servicios.commit()
                print(datetime.now(),'Actualizando ',counter,' registros RPC de TDT' )   
    
def clean_rpc():
    servicio='TDT'
    # Subconsulta para obtener los distintivos de las estaciones con las condiciones especificadas
    subquery = """
    SELECT DISTINTIVO
    FROM estaciones
    WHERE SERVICIO = '"""+servicio+"""'
    AND TIPO_DE_TRANSMISOR = 'PRINCIPAL'
    AND EDITABLE = 1
    AND FOLIO_ELECTRONICO_RPC IS NULL
    """
    print(datetime,subquery)
    cursor.execute(subquery)
    distintivos_eliminables = [row[0] for row in cursor.fetchall()]
        
    print(len(distintivos_eliminables))
    if len(distintivos_eliminables)>0:
        conjunto_eliminable=''
        i=0
        for distintivo_eliminable in distintivos_eliminables :
            i = i+1
            # Generar una lista de distintivos en el formato adecuado para la consulta SQL
            if i==1:
                conjunto_eliminable="""'"""+distintivo_eliminable+"""'"""
            if i>1:
                conjunto_eliminable+=""",'"""+distintivo_eliminable+"""'"""
                
        # Consulta para eliminar las estaciones que cumplen con las condiciones dadas
        update_query = """
        UPDATE ESTACIONES SET EDITABLE=0, ACTUAL=2
        WHERE SERVICIO = '"""+servicio+"""'
            AND EDITABLE = 1
          AND DISTINTIVO IN ("""+conjunto_eliminable+""")
        """
        try:
            print(datetime,update_query)
            cursor.execute(update_query)
            conexion_servicios.commit()
            print("Se han eliminado las estaciones correspondientes a los distintivos: """+conjunto_eliminable)
    
        except oracledb.DatabaseError as e:
            error, = e.args
            print(f"Error de base de datos: {error.code} - {error.message}")
def descargar_pdf(url, cadena, nombre_archivo):
    # Obtén el contenido de la página web
    respuesta = requests.get(url)
    soup = BeautifulSoup(respuesta.text, 'html.parser')

    # Crea el directorio 'umca' si no existe
    os.makedirs('umca', mode=0o777, exist_ok=True)

    # Busca todos los enlaces en la página
    for enlace in soup.find_all('a'):
        href = enlace.get('href')

        # Si el enlace contiene la cadena y termina en .pdf, es un archivo PDF
        if href and cadena in href and href.endswith('.pdf'):
            # Descarga el archivo PDF
            # respuesta = requests.get(href)
            #La version de 2025 no se encontraba en esta ubicacion, por ello el hardcode
            pdf_url = 'https://umca.ift.org.mx/uploads/contenido_tema/141/listadocv2da080425versionaccesible.pdf'
            respuesta = requests.get(pdf_url)
            # Guarda el archivo PDF en la carpeta 'umca' con el nombre especificado
            nombre_archivo = os.path.join(os.getcwd(), 'umca', nombre_archivo)
            with open(nombre_archivo, 'wb') as f:
                f.write(respuesta.content)

            print(f'Archivo PDF descargado: {nombre_archivo}')
            break
def check_openjdk():
    try:
        result = subprocess.run(['java', '-version'], capture_output=True, text=True)
        if result.returncode == 0:
            print("OpenJDK está instalado.")
        else:
            print("OpenJDK no está instalado o no está en la variable PATH.")
    except FileNotFoundError:
        print("OpenJDK no está instalado o no está en la variable PATH.")

def check_python_library(library_name):
    try:
        importlib.import_module(library_name)
        print(f"La librería '{library_name}' está instalada.")
    except ImportError:
        print(f"La librería '{library_name}' no está instalada.")

def umca():
    '''
    Realiza una consulta en la URL de IFT para obtener enlaces a archivos PDF y procesa su contenido.
    '''
    try:
        urllib3.disable_warnings()
        descargar_pdf('https://www.ift.org.mx/industria/umca/canales-virtuales', 'versionaccesible', 'canales_virtuales.pdf')
    except Exception as e:
        print(f"Error al descargar el PDF: {e}")
        return

    try:
        print(f"{datetime.now()} - Convirtiendo PDF en TXT...")
        Archivo_TXT = os.path.join(os.getcwd(), "umca", "canales_virtuales.txt")
        
        with open(Archivo_TXT, "w") as txt:
            with open(os.path.join(os.getcwd(), 'umca', 'canales_virtuales.pdf'), 'rb') as archivo_pdf:
                contenido = PyPDF2.PdfFileReader(archivo_pdf)
                pages = contenido.numPages

                for i in range(pages):
                    pagina = contenido.getPage(i)
                    texto = pagina.extractText()
                    txt.write(texto)
                    
    except Exception as e:
        print(f"Error al convertir el PDF a texto: {e}")
        return

    try:
        print("Iniciando el procesamiento del archivo de texto...")
    
        with open(Archivo_TXT, 'r', encoding='utf-8') as archivo_canales:
            lineas = archivo_canales.readlines()
        
            for linea in lineas:
                # Limpiar la línea
                linea_limpia = unicodedata.normalize('NFKD', linea).encode('ASCII', 'ignore').decode('ASCII').strip()
            
             # Saltar líneas de encabezado o vacías
                if not linea_limpia or "LISTADO CANALES VIRTUALES" in linea_limpia:
                    continue
                
                print('linea_limpia:', linea_limpia)
            
                # Preprocesamiento: asegurar espacio antes de X...-TDT
                linea_modificada = re.sub(r'([^ ])(X[EHW][A-Z]+-TDT)', r'\1 \2', linea_limpia)
            
                # Expresión regular unificada mejorada
                pattern = re.compile(r'(X[EHW][A-Z]+)-TDT.*?(\d+\.\d+)')
                match = pattern.search(linea_modificada)
            
                if match:
                    distintivo = match.group(1)  # Captura solo la parte antes de -TDT
                    canal_virtual = match.group(2)
                
                    print('distintivo_match:', distintivo)
                    print('canal_virtual_match:', canal_virtual)
                
                    # Consulta SQL con parámetros para evitar inyección
                    query = """UPDATE estaciones SET canal_virtual=:1 
                            WHERE editable=1 AND SERVICIO='TDT' AND distintivo=:2"""
                    print(f"Ejecutando: {query} con valores ({canal_virtual}, {distintivo})")
                
                    try:
                        cursor.execute(query, (canal_virtual, distintivo))
                        conexion_servicios.commit()
                        print("Actualización exitosa")
                    except Exception as sql_error:
                        print(f"Error SQL al ejecutar la consulta: {sql_error}")
                        conexion_servicios.rollback()
                else:
                    print('No se encontró patrón en la línea')

    except Exception as e:
        print(f"Error al procesar el archivo de texto: {e}")

    print("Verificando dependencias...")
    check_openjdk()
    check_python_library('tabula')
    check_python_library('JPype1')

    try:
        print("\nEjecutando el script complementarios...")
        result = subprocess.run(
            ['python3', 'complementarios.py'],
            capture_output=True,
            text=True,
            check=True,
            timeout=60
        )
        print("Script complementarios completado exitosamente.")
        print("Salida del script:")
        print(result.stdout)
    except subprocess.TimeoutExpired:
        print("El script complementarios tardó demasiado en ejecutarse.")
    except subprocess.CalledProcessError as e:
        print(f"El script complementarios terminó con un error: {e}")
        print(f"Salida de error: {e.stderr}")
    except Exception as e:
        print(f"Error al ejecutar el script complementarios: {e}")
    print("Aquí termina umca")

def clean_dit_table():
    max_attempts = 3
    wait_seconds = 120  # 2 minutos entre intentos
    
    # Intento 1: TRUNCATE
    for attempt in range(max_attempts):
        try:
            cursor.execute("TRUNCATE TABLE DIT_TDT")
            conexion_servicios.commit()
            print("Tabla DIT_TDT truncada exitosamente.")
            return True
        except Exception as e:
            conexion_servicios.rollback()
            print(f"Intento {attempt + 1}: Error al truncar (TRUNCATE) la tabla DIT_TDT: {e}")
            if attempt < max_attempts - 1:
                print(f"Esperando {wait_seconds} segundos antes de reintentar...")
                time.sleep(wait_seconds)
    
    # Intento 2: DELETE
    try:
        print("Intentando con DELETE...")
        cursor.execute("DELETE FROM DIT_TDT")
        conexion_servicios.commit()
        print("Registros eliminados de DIT_TDT usando DELETE.")
        return True
    except Exception as e:
        conexion_servicios.rollback()
        print(f"Error al eliminar registros (DELETE) de DIT_TDT: {e}")

def dit():
    print("Comienza DIT limpiando tabla coberturas del servicio")
    
    if not clean_dit_table():
        print("ERROR: No se pudo limpiar la tabla DIT_TDT. Abortando proceso.")
        return
    
    print (datetime.now(),'Leyendo todos los CSV contenidos en la carpeta CSV')
    dir_CSV = work_dir + '/INSUMOS/TDT/CSV/'
    # Obtendremos un diccionario con los bytes a procesar en cada archivo csv
    todos_los_csvs = {}
    bytes_totales = 0
    with os.scandir(dir_CSV) as lista:
        for elemento_csv in lista:
            bytes_del_csv =elemento_csv.stat().st_size
            bytes_totales += bytes_del_csv
            elemento_csv=str(elemento_csv)
            elemento_csv =elemento_csv[11:-2]
            todos_los_csvs[elemento_csv]=bytes_del_csv
    bytes_procesados = 0
    bytes_restantes = bytes_totales
    #En windows no tiene relevancia el uso de mayusculas y minusculas
    #listResultsMay = list(sorted(set(glob.glob(os.path.join(dir_CSV, '*.CSV')))))
    listResultsMin = list(sorted(set(glob.glob(os.path.join(dir_CSV, '*.csv')))))
    #lista_de_CSVs = listResultsMay + listResultsMin
    lista_de_CSVs = listResultsMin
    for x in lista_de_CSVs:
        archivo = ''
        for i in range(len(dir_CSV),(len(x))):
            archivo = archivo +x[i]
        filename=(archivo.split('.')[0])
        #al final de este ciclo ya contatenamos el nombre del archivo
        #ahora buscamos la estacion involucrada en este CSV
        query_A = """SELECT "ID_ESTACION" FROM "ESTACIONES" WHERE (EDITABLE=1 AND "SERVICIO" = 'TDT' AND "TIPO_DE_TRANSMISOR" ='PRINCIPAL' AND "DISTINTIVO" =(SELECT DISTINCT "DISTINTIVO" FROM ESTACIONES WHERE EDITABLE=1 AND NOMBRE_DE_ARCHIVO='"""+filename+"""') )"""
        print(datetime.now(),query_A)
        cursor.execute(query_A)
        results_A = cursor.fetchall()
        for result_A in results_A:
            estacion_id = str(result_A[0])
            if len(estacion_id) == 0:
                pass
            else: 
                query_B = """INSERT INTO DIT_TDT ("ID_ESTACION_TDT", "ARCHIVO_CSV") VALUES ("""+estacion_id+""", '"""+archivo+"""') """
                print(datetime.now(),query_B)
                cursor.execute(query_B)
                conexion_servicios.commit()     
    # En este punto ya registramos todos los archivos CSV y ya podemos comenzar a buscar estaciones Principales o complementarias para registar su cobertura    
    query_C = """select "ID_ESTACION_TDT", "ARCHIVO_CSV" FROM DIT_TDT"""
    print(datetime.now(),query_C)
    cursor.execute(query_C)
    results_C = cursor.fetchall()
    tiempo_inicial_para_estimacion = datetime.now()
    os.chdir(dir_CSV)
    for resultC in results_C:
        estacion_id = str(resultC[0])
        nombre_csv = str(resultC[1])
        valorar = nombre_csv
        print(datetime.now(),estacion_id,nombre_csv)
        queries_cob=[]
        lineas=0
        cuantificar=0
        with open(valorar, newline='',encoding='latin-1') as midiendo:
            csv_reader  = csv.reader(midiendo, delimiter=',')
            s = 0
            for row in csv_reader :
                cuantificar+=1
        midiendo.close()
        print(datetime.now(),'Archivo CSV con ',str(cuantificar),' lineas')
        with open(nombre_csv, newline='',encoding='latin-1') as csvfile:
            csv_reader  = csv.reader(csvfile, delimiter=',')
            s = 0
            for row in csv_reader :
                lineas+=1
                print(datetime.now(),lineas)
                locid=str(row[s])
                if len(locid)>14:
                    locid=locid[:-7]
                print(datetime.now(),'linea:',str(lineas),' - locid: ',locid)
                if len(locid)>0:
                    if len(locid) ==8 or len(locid) ==9:
                        if len(locid) ==9:
                            no_ent= locid[0]+locid[1]
                        if len(locid) ==8:
                            no_ent= locid[0]
                        if (locid[0].isnumeric()) and (locid[1].isnumeric()) and (locid[3].isnumeric()) and (locid[4].isnumeric()) and (locid[5].isnumeric()) and (locid[6].isnumeric()):
                            # Primero verificamos si la localidad existe
                            query_verificacion = f"""SELECT 1 FROM "LOCALIDADES" WHERE "ID_LOCALIDAD" = {locid}"""
                            cursor.execute(query_verificacion)
                            resultado = cursor.fetchone()
                            resultado = 1

                            if resultado:
                                print(nombre_csv,":",lineas)
                                # Si la localidad existe, realizamos el INSERT
                                query_cob = f"""INSERT INTO "COBERTURAS_TDT_{no_ent}" ("ID_LOCALIDAD","ID_ESTACION") VALUES ({locid},{estacion_id})"""
                                print(datetime.now(), query_cob)
                                cursor.execute(query_cob)
                                conexion_servicios.commit()
                                print("Registro insertado correctamente")
                            else:
                                print(f"La localidad con ID {locid} no existe, no se realizó el INSERT")
                               
        if consulta_abortar():
            abortar()
        
        tiempo_n_para_estimacion = datetime.now()
        bytes_del_csv = todos_los_csvs[nombre_csv]
        print(datetime.now(),'tipo de Bytes del CSV: ',type(bytes_del_csv))
        bytes_procesados += bytes_del_csv
        print(datetime.now(),'Bytes procesados',bytes_procesados)
        bytes_restantes=bytes_totales-bytes_procesados
        tiempo_del_proceso= (tiempo_n_para_estimacion-tiempo_inicial_para_estimacion).total_seconds()
        print(datetime.now(),tiempo_del_proceso)
        query = """select "K" from ESTATUS_PYTHON where "SECCION" = 'SERVICIO_TDT'"""
        #print(datetime.now(),query)
        cursor.execute(query)
        results = cursor.fetchall()
        for result in results:
            K=float(result[0])
            t=K*bytes_totales*.095/(1024*1024)
        tiempo_restante= 14200+int((tiempo_del_proceso)*(bytes_restantes)/(bytes_procesados))+int(t)
        t=str(tiempo_restante)
        queryT = """UPDATE "ESTATUS_PYTHON" SET "T_RESTANTE" = """+t+""" WHERE "SECCION" = 'SERVICIO_TDT'"""
        #print(datetime.now(),queryT)
        cursor.execute(queryT)
        conexion_servicios.commit()
    os.chdir(work_dir)
    print(datetime.now(),' En este punto ya tenemos registradas las localidades de todas las estaciones,')
    print(datetime.now(),' Por ello en este momento ya podemos hacer la suma de poblacional volviendo a consultar cada estacion principal y')
    print(datetime.now(),' sumando la pop de los 32 estados')
def kill_previous_process(substrings):
    try:
        # Ejecutar el comando `ps aux` y redirigir la salida a un archivo temporal
        ps_output = os.popen('ps aux').read()
        
        # Dividir la salida del comando en líneas
        processes = ps_output.splitlines()

        # Iterar sobre los procesos y matar aquellos que contengan las subcadenas específicas
        for process in processes:
            if all(substring in process for substring in substrings):
                # Extraer el PID del proceso (el segundo campo en la salida de `ps aux`)
                pid = int(process.split()[1])
                print(f"Matando proceso con PID: {pid}")
                os.system(f'kill -9 {pid}')
    except Exception as e:
        print(f"Error al intentar matar procesos: {e}")
def run_and_wait(command):
    """Ejecuta un comando y espera a que termine, capturando la salida y errores."""
    
    try:
        # Captura stdout y stderr
        process = subprocess.Popen(command, shell=True, stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True)
        stdout, stderr = process.communicate()  # Espera a que termine y captura la salida
        
        # Imprimir la salida y los errores si existen
        if stdout:
            print(f"Output:\n{stdout}")
        if stderr:
            print(f"Error:\n{stderr}")
        
        # Verificar si el proceso terminó con errores
        if process.returncode != 0:
            print(f"El comando falló con el código de retorno {process.returncode}: {command}")
        
    except Exception as e:
        print(f"Error al ejecutar el comando: {e}")
    query = """UPDATE ESTATUS_PYTHON SET "ESTADO" = ' ' WHERE "ESTADO"!='Completo'  AND "SECCION" = 'SERVICIO_TDT'"""
    print(datetime.now(),query)
    cursor.execute(query)
    conexion_servicios.commit()
    query = """UPDATE ESTATUS_PYTHON SET "ESTADO" = 'Procesando...' WHERE "ESTADO"!='Completo'  AND "SECCION" = 'SERVICIO_TDT' AND PROCESO='Procesamiento Geodésico'"""
    print(datetime.now(),query)
    cursor.execute(query)
    conexion_servicios.commit()
def png():
    print(datetime.now(),'Iniciando la obtencion de PNGs de cobertura')
    t_inicial=datetime.now()
    os.environ['PATH'] = "/u01/cpcrelusr:" + os.environ['PATH']
    queries = []
    counter=0
    # Carpeta para PNG
    dir_CSV = work_dir+'/INSUMOS/TDT/CSV/'
    temp_dir = work_dir +'/TDT'
    if os.path.isdir(temp_dir):
        shutil.rmtree(temp_dir)
    if not os.path.isdir(temp_dir):
        os.mkdir(temp_dir)
    kmz_ac_dir = temp_dir +'/AC'
    if os.path.isdir(kmz_ac_dir):
        shutil.rmtree(kmz_ac_dir)
    if not os.path.isdir(kmz_ac_dir):
        os.mkdir(kmz_ac_dir)
    png_dir = kmz_ac_dir +'/files'
    if os.path.isdir(png_dir):
        shutil.rmtree(png_dir)
    if not os.path.isdir(png_dir):
        os.mkdir(png_dir)
    source = work_dir + '/logo_CRT.png'
    destination = png_dir + '/logo_CRT.png'
    shutil.copyfile(source, destination)
    source = work_dir + '/P.png'
    destination = png_dir + '/P.png'
    shutil.copyfile(source, destination)
    source = work_dir + '/C.png'
    destination = png_dir + '/C.png'
    shutil.copyfile(source, destination)
    
    insumos = work_dir + '/INSUMOS/TDT/SHP/'
    os.chdir(insumos)
    files_shp = glob.glob('*.shp')
    i = 0
    todos=len(files_shp)
    for shp_in in files_shp:
        i+= 1
        filenames = shp_in.split('.')
        filename =filenames[0]
        print(datetime.now(),filename)
         #Solo ejecutaremos cuando existan los archivos necesarios
        duda_csv = dir_CSV+filename+'.csv'
        duda_shp = insumos+filename+'.shp'
        duda_shx = insumos+filename+'.shx'
        existencia_csv=os.path.isfile(duda_csv)
        existencia_shp=os.path.isfile(duda_shp)
        existencia_shx=os.path.isfile(duda_shx)
        all_files=existencia_csv and existencia_shp and existencia_shx
        if (all_files):
            source = work_dir + '/fix_png.dbf'
            destination = insumos + filename + '.dbf'
            shutil.copyfile(source, destination)
            carpeta_eliminable = temp_dir+'/eliminable'
            if os.path.isdir(carpeta_eliminable):
                shutil.rmtree(carpeta_eliminable)
            if not os.path.isdir(carpeta_eliminable):
                os.mkdir(carpeta_eliminable)
            tif_out = carpeta_eliminable + '/temp_TDT.tif'
            png_out = carpeta_eliminable + '/temp_TDT.png'
            png_ok = png_dir +'/'+ str(filename) + '_OK.png'
            png_final = png_dir+'/' + str(filename) + '.png'
            if sistema_operativo == "Linux":
                # Código específico para Linux
                # Agrega aquí las líneas de código para Linux
                ############################ SECCION LINUX
                orden_1 = """gdal_rasterize -a NAME -tr 0.0008 0.0008 '""" + shp_in + """' '""" + tif_out + """' -q"""
                orden_2 = """magick convert -quiet -channel RB -fill black -colorize 100% +channel '""" + tif_out + """' '""" + png_out + """'"""
                orden_3 = """magick convert -transparent "#000000" '""" + png_out + """' '""" + png_ok + """'"""
                #orden_4 = """magick convert '""" +png_ok+"""' -fill "#FFFFFF" -opaque "#00FF00" '"""+png_final +"""'"""
                
                kill_previous_process(['gdal_rasterize','TDT'])
                #os.system(orden_1)
                run_and_wait(orden_1)
                kill_previous_process(['convert','TDT'])
                #os.system(orden_2)
                run_and_wait(orden_2)
                kill_previous_process(['convert','TDT'])
                #os.system(orden_3)
                run_and_wait(orden_3)
                #os.system(orden_4)

            elif sistema_operativo == "Windows":
                # Código específico para Windows
                print(datetime.now(),"Ejecutando código para Windows")
                # Agrega aquí las líneas de código para Windows
                 ############################  SECCION WINDOWS
                os.system('cmd /c && gdal_rasterize -a NAME -tr 0.0008 0.0008 "' + shp_in + '" "' + tif_out + '" -q')
                os.system('cmd /c && magick convert -quiet -channel RB -fill black -colorize 100% +channel "' + tif_out + '" "' + png_out + '"')
                os.system('cmd /c && magick convert -transparent "#000000" "' + png_out + '" "' + png_ok + '"')
                #os.system('cmd /c && magick convert "' +png_ok+'" -fill "#FFFFFF" -opaque "#00FF00" "'+png_final +'"')

            else:
                print(datetime.now(),f"Sistema operativo no compatible: {sistema_operativo}")
            dir_bin = '/usr/local/bin'
            out_terminal  = os.popen(
                'gdalinfo "{tif_out}"'.format(dir_bin=dir_bin, tif_out=tif_out)
                    ).read()
            corners = re.findall('[t]\s+\((.*?)\) ', out_terminal)
            corner_labels = ['upper_left', 'lower_left', 'upper_right', 'lower_right']
            coords = {
                label: coord.split(', ') for coord, label in zip(corners, corner_labels)
            }
            north = str(float(coords['upper_left'][1]))
            west = str(float(coords['upper_left'][0]))
            south = str(float(coords['lower_right'][1]))
            east = str(float(coords['lower_right'][0]))
            query = """UPDATE ESTACIONES SET "PNG_PARA_KMZ"=1, "NORTE" ="""+north+""", "SUR" = """+south+""", "ESTE" = """+east+""", "OESTE" = """+west+""" where EDITABLE=1 AND "NOMBRE_DE_ARCHIVO" = '"""+filename+"""'"""
            #print(datetime.now(),query)
            cursor.execute(query)
            conexion_servicios.commit()
            print (datetime.now(),'\tRasterizado con exito ',filename)
            t_ahora=datetime.now()
            print('t_ahora',t_ahora)
            t_transcurrido=(t_ahora-t_inicial).total_seconds()
            print('t_transcurrido',t_transcurrido)
            t_total=int(todos*(t_transcurrido)/i)
            print('t_total',t_total)
            t_restante=int(600+t_total-t_transcurrido)
            print('t_restante',t_restante)
            t=str(t_restante)
            print('t',t)
            # queryT = """UPDATE "ESTATUS_PYTHON" SET "T_RESTANTE" = """+t+""" WHERE "SECCION" = 'SERVICIO_TDT'"""
            # print(datetime.now(),queryT)
            # cursor.execute(queryT)
            # conexion_servicios.commit()
            params = {"t": t, "seccion": "SERVICIO_TDT"}
            queryT = """
                UPDATE "ESTATUS_PYTHON"
                SET "T_RESTANTE" = :t
                WHERE "SECCION" = :seccion
            """
            try:
                print(datetime.now(), "Ejecutando UPDATE:", queryT.strip(), "params=", params)
                cursor.execute(queryT, params)
                conexion_servicios.commit()
                print(datetime.now(), f"Commit OK. Filas afectadas: {cursor.rowcount}")

            except oracledb.Error as e:
                # Siempre intenta revertir si algo falla en la transacción
                try:
                    conexion_servicios.rollback()
                    print(datetime.now(), "Rollback realizado.")
                except Exception as rb_err:
                    print(datetime.now(), "Error durante rollback:", rb_err)

                # Detalle del error Oracle (código y mensaje)
                err, = e.args
                print(datetime.now(), f"Oracle-Error {err.code}: {err.message}")

                # Si quieres propagar para que el proceso falle arriba:
                raise

            except Exception as e:
                # Cualquier otro error no-Oracle (tipo, formato, etc.)
                try:
                    conexion_servicios.rollback()
                except Exception:
                    pass
                print(datetime.now(), "Error inesperado:", repr(e))
                raise
            if consulta_abortar():
                abortar()
            
    if os.path.isdir(carpeta_eliminable):
        shutil.rmtree(carpeta_eliminable)
def pivotes():
    print(datetime.now(),'Buscaremos el cuadrante cuya densidad sea la mas alta')
    query="""SELECT MAX(LATITUD) FROM ESTACIONES WHERE EDITABLE=1 AND SERVICIO='TDT' AND TIPO_DE_TRANSMISOR='PRINCIPAL'"""
    print(query)
    cursor.execute(query)
    results=cursor.fetchall()
    for result in results:y_10=float(result[0])
    query="""SELECT MIN(LATITUD) FROM ESTACIONES WHERE EDITABLE=1 AND SERVICIO='TDT' AND TIPO_DE_TRANSMISOR='PRINCIPAL'"""
    print(query)
    cursor.execute(query)
    results=cursor.fetchall()
    for result in results:y_0=float(result[0])
    query="""SELECT MAX(LONGITUD) FROM ESTACIONES WHERE EDITABLE=1 AND SERVICIO='TDT' AND TIPO_DE_TRANSMISOR='PRINCIPAL'"""
    print(query)
    cursor.execute(query)
    results=cursor.fetchall()
    for result in results:x_10=float(result[0])
    query="""SELECT MIN(LONGITUD) FROM ESTACIONES WHERE EDITABLE=1 AND SERVICIO='TDT' AND TIPO_DE_TRANSMISOR='PRINCIPAL'"""
    print(query)
    cursor.execute(query)
    results=cursor.fetchall()
    for result in results:x_0=float(result[0])
    dx=(x_10-x_0)/10
    dy=(y_10-y_0)/10
    queries=[]
    for i in range (0,10):
        for j in range (0,10):
            query="""SELECT COUNT(*) FROM ESTACIONES WHERE EDITABLE=1 AND SERVICIO='TDT'  AND TIPO_DE_TRANSMISOR='PRINCIPAL' AND LONGITUD BETWEEN """+str(x_0+i*dx)+""" AND """+str(x_0+(1+i)*dx)+""" AND LATITUD BETWEEN """+str(y_0+j*dy)+""" AND """+str(y_0+(1+j)*dy)
            queries.append(query)
    cuadrantes=[]
    i=0
    j=0
    top_densidad=0
    for query in queries:
        cursor.execute(query)
        results=cursor.fetchall()
        for result in results:
            densidad=int(result[0])
            if densidad>top_densidad:
                top_densidad=densidad
                I=i
                J=j
            j+=1
            if j==10:
                i+=1
                j=0
    i=I
    j=J
    #print(datetime.now(),'Dentro del cuadrante de mayor densidad, buscamos la estacion de posicion central respecto a las demas')
    query="""SELECT LONGITUD, LATITUD, ID_ESTACION FROM ESTACIONES WHERE EDITABLE=1 AND SERVICIO='TDT' AND LONGITUD BETWEEN """+str(x_0+i*dx)+""" AND """+str(x_0+(1+i)*dx)+""" AND LATITUD BETWEEN """+str(y_0+j*dy)+""" AND """+str(y_0+(1+j)*dy)
    print(query)
    cursor.execute(query)
    results=cursor.fetchall()
    todas=len(results)
    longitud_promedio=0
    latitud_promedio=0
    D=100000*math.sqrt(dx*dx+dy*dy)
    pre_pins=[]
    # print(datetime.now(),'Buscamos')
    for result in results:
        long=float(result[0])
        lati=float(result[1])
        id=int(result[2])
        longitud_promedio+=long/todas
        latitud_promedio+=lati/todas
        pre_pin=(long,lati,id)
        pre_pins.append(pre_pin)
    for pre_pin in pre_pins:
        long=pre_pin[0]
        lati=pre_pin[1]
        id=pre_pin[2]
        Dx=100000*(long-longitud_promedio)
        Dy=100000*(lati-latitud_promedio)
        distancia=math.sqrt(Dx*Dx+Dy*Dy)
        if (distancia)<D:
            D=distancia
            pivote=(id,long,lati)
    print(datetime.now(),'Pivote_0 en ID: ',pivote[0])
    #Trabajaremos con una tabla para asignar los colores tan distantes entre si como sea posible
    #print(datetime.now(),'con el pitove inicial identificado, asignaremos a las 15 estaciones mas cercanas el color que emplearemos en el kmz')
    #Crearemos los diccionarios de latitudes, longitudes y distancias, esta ultimo diccionario será el mas dinamico, ya que se reconstruirá tantas veces como se creen pivotes
    #los pivotes serán la estacion mas cercana, que no posea aun un color asignado
    query="""TRUNCATE TABLE ASIGNADOS_TDT"""
    cursor.execute(query)
    conexion_servicios.commit()
    latitudes={}
    longitudes={}
    distancias={}
    queries=[]
    query="""SELECT LONGITUD, LATITUD, ID_ESTACION FROM ESTACIONES WHERE EDITABLE=1 AND SERVICIO='TDT' AND "TIPO_DE_TRANSMISOR"='PRINCIPAL'"""
    print(query)
    cursor.execute(query)
    pines=cursor.fetchall()
    for pin in pines:
        longitud=float(pin[0])
        latitud=float(pin[1])
        id_estacion=int(pin[2])
        distancia=100000*(math.sqrt((longitud-pivote[1])*(longitud-pivote[1])+(latitud-pivote[2])*(latitud-pivote[2])))
        latitudes[id_estacion]=latitud
        longitudes[id_estacion]=longitud
        distancias[id_estacion]=distancia
        query="""INSERT INTO ASIGNADOS_TDT (ID_ASIGNADO_TDT,DISTANCIA) VALUES ("""+str(id_estacion)+""","""+str(distancia)+""")"""
        print(datetime.now(),query)
        cursor.execute(query)
        conexion_servicios.commit()
    queries=[]
    colores=0
    query="""SELECT ID_ASIGNADO_TDT, COLOR, CON_COLOR FROM ASIGNADOS_TDT ORDER BY DISTANCIA"""
    print(query)
    cursor.execute(query)
    asignables=cursor.fetchall()
    for asignable in asignables:
        colores+=1
        ID_ASIGNADO_TDT=asignable[0]
        query="""UPDATE ASIGNADOS_TDT SET  COLOR="""+str(colores)+""", CON_COLOR=1 WHERE ID_ASIGNADO_TDT="""+str(ID_ASIGNADO_TDT)
        cursor.execute(query)
        conexion_servicios.commit()
        if colores==15:
            break   
    for asignable in asignables:
        con_color=asignable[2]
        if con_color==0:
            ID_ASIGNADO_TDT=asignable[0]
            break
    print(datetime.now(),'Nuevo pivote id:',ID_ASIGNADO_TDT)
    long=longitudes[ID_ASIGNADO_TDT]
    lati=latitudes[ID_ASIGNADO_TDT]
    pivote=(ID_ASIGNADO_TDT,long,lati)
    distancias={}
    queries=[]
    for pin in pines:
        longitud=float(pin[0])
        latitud=float(pin[1])
        id_estacion=int(pin[2])
        distancia=100000*(math.sqrt((longitud-pivote[1])*(longitud-pivote[1])+(latitud-pivote[2])*(latitud-pivote[2])))
        distancias[id_estacion]=distancia
        query="""UPDATE ASIGNADOS_TDT SET DISTANCIA="""+str(distancia)+"""WHERE ID_ASIGNADO_TDT="""+ str(id_estacion)
        cursor.execute(query)
        conexion_servicios.commit()  
    consulta_colorear(latitudes,longitudes,pines)
def consulta_colorear(latitudes,longitudes,pines):
    query="""SELECT COUNT(*) FROM ASIGNADOS_TDT WHERE CON_COLOR=0"""
    cursor.execute(query)
    results=cursor.fetchall()
    for result in results:
        consulta_continuar=int(result[0])
    if consulta_continuar>0:
        print(datetime.now(),'Hay '+str(consulta_continuar)+' estaciones por colorear')
        asignar_colores(latitudes,longitudes,pines)
    else:
        print(datetime.now(),'Ya no hay estaciones por colorear')
        kmz_ac()
def asignar_colores(latitudes,longitudes,pines):
    query="""SELECT ID_ASIGNADO_TDT, COLOR, CON_COLOR FROM ASIGNADOS_TDT ORDER BY DISTANCIA"""
    cursor.execute(query)
    asignables=cursor.fetchall()
    hex_colores=[1,2,3,4,5,6,7,8,9,10,11,12,13,14,15]
    pines_por_colorear=[]
    lista_completa=0
    for asignable in asignables:
        lista_completa+=1
        ID_ASIGNADO_TDT=asignable[0]
        color=asignable[1]
        con_color=asignable[2]
        if con_color==1:
            if (color) in hex_colores:
                hex_colores.remove(color)
        else:
            pin_por_colorear=(ID_ASIGNADO_TDT)
            pines_por_colorear.append(pin_por_colorear)
        if len(pines_por_colorear)==len(hex_colores):
            break
    i=0
    print(datetime.now(),'variable lista completa: ',lista_completa)
    for colores in hex_colores:
        query="""UPDATE ASIGNADOS_TDT SET  COLOR="""+str(colores)+""", CON_COLOR=1 WHERE ID_ASIGNADO_TDT="""+str(pines_por_colorear[i])
        cursor.execute(query)
        conexion_servicios.commit()
        i+=1
        if i==len(pines_por_colorear):
            break
    for asignable in asignables:
        con_color=asignable[2]
        if con_color==0:
            ID_ASIGNADO_TDT=asignable[0]
            break
    long=longitudes[ID_ASIGNADO_TDT]
    lati=latitudes[ID_ASIGNADO_TDT]
    pivote=(ID_ASIGNADO_TDT,long,lati)
    distancias={}
    queries=[]
    for pin in pines:
        longitud=float(pin[0])
        latitud=float(pin[1])
        id_estacion=int(pin[2])
        distancia=100000*(math.sqrt((longitud-pivote[1])*(longitud-pivote[1])+(latitud-pivote[2])*(latitud-pivote[2])))
        distancias[id_estacion]=distancia
        query="""UPDATE ASIGNADOS_TDT SET DISTANCIA="""+str(distancia)+"""WHERE ID_ASIGNADO_TDT="""+ str(id_estacion)
        cursor.execute(query)
        conexion_servicios.commit()
    if lista_completa==len(pines):
        kmz_ac()
    else:
        consulta_colorear(latitudes,longitudes,pines)
def csv_inegi():
    funcion = 'comienzan los registros poblacionales inegi CSV'
    print(datetime.now(), funcion)
    CSV_dir = work_dir + '/TDT/CSV'
    # Asegurarse de que la carpeta CSV no exista, y si existe, eliminarla
    if os.path.isdir(CSV_dir):
        shutil.rmtree(CSV_dir)
    
    # Crear la carpeta CSV con permisos de lectura, escritura y ejecución
    os.makedirs(CSV_dir, exist_ok=True)
    os.chmod(CSV_dir, 0o777)
    print('Se ha creado la carpeta CSV_dir con permisos de escritura')

    # Imprimir los permisos actuales de la carpeta recién creada
    permisos = oct(os.stat(CSV_dir).st_mode)[-3:]
    print(f'Permisos actuales de la carpeta CSV_dir: {permisos}')
    
    # Cambiar el directorio de trabajo a la carpeta CSV
    os.chdir(CSV_dir)

    # Consulta principal para obtener las estaciones
    query = """SELECT "ID_ESTACION", "NOMBRE_DE_ARCHIVO", "DISTINTIVO" 
               FROM "ESTACIONES" 
               WHERE "TIPO_DE_TRANSMISOR"='PRINCIPAL' AND "SERVICIO" = 'TDT' AND "EDITABLE"=1 """
    print(datetime.now(), query)
    cursor.execute(query)
    estaciones = cursor.fetchall()

    updates = []  # Lista para almacenar las consultas UPDATE

    for estacion in estaciones:
        id_estacion = str(estacion[0])
        filename = str(estacion[1])
        distintivo = str(estacion[2])
        print(id_estacion, filename, distintivo)

        filename = normalize_string(filename)
        csv_file = filename + '.csv'
        print(csv_file)
        poblacion_cubierta = 0  # Inicializar poblacion_cubierta para cada estacion
        # Asegurarse de que la carpeta CSV exista antes de cada archivo
        if not os.path.exists(CSV_dir):
            os.makedirs(CSV_dir)
            os.chmod(CSV_dir, 0o777)
            print('Se ha vuelto a crear la carpeta CSV_dir')
        # Abrir el archivo CSV y crear el escritor CSV
        with open(csv_file, 'w', newline='', encoding='latin1') as csvfile:
            csv_writer = csv.writer(csvfile)
            encabezados_escritos = False
            for i in range(1, 33):
                query_localidades = """SELECT DISTINCT "ID_LOCALIDAD" FROM "COBERTURAS_TDT_{}" WHERE "ID_ESTACION" = {}""".format(i, id_estacion)
                cursor.execute(query_localidades)
                localidades = cursor.fetchall()

                for localidad in localidades:
                    loc = localidad[0]
                    query_inegi = """SELECT "locID" AS "_ID",
                                        "pop_total" AS "Pop total",
                                        "gms_long" AS "Long",
                                        "gms_lat" AS "Lat",
                                        "altitud_m" AS "Altitud m",
                                        "hombres" AS "Hombres",
                                        "mujeres" AS "Mujeres",
                                        "tot_hogares" AS "Total hoga",
                                        "vivparha" AS "Vivparha",
                                        "vivpar_0" AS "O vivpar",
                                        "vph_radio" AS "Vph radio",
                                        "vph_tv" AS "Vph tv",
                                        "pop_0_17" AS "Pob 0-17",
                                        "pop_18_59" AS "Pob 18-59",
                                        "pop_mayor_60" AS "Pob mayor",
                                        "no_ent" AS "No_ent",
                                        "ent" AS "Entidad",
                                        "no_mpio" AS "No_Mpio",
                                        "mpio" AS "Municipio",
                                        "no_loc" AS "No_loc",
                                        "loc" AS "Location",
                                        "dec_long" AS "Longitud",
                                        "dec_lat" AS "Latitud",
                                        "gm_2020" AS "GM_2020",
                                        "superficie" AS "Superficie"
                                    FROM "pop_inegi"
                                    WHERE "locID" = {}""".format(loc)
                    cursor.execute(query_inegi)
                    inegi = cursor.fetchall()

                    if len(inegi) > 0:
                        if not encabezados_escritos:
                            csv_writer.writerow([desc[0] for desc in cursor.description])
                            encabezados_escritos = True
                        inegi_decoded = [[str(col) for col in row] for row in inegi]
                        csv_writer.writerows(inegi_decoded)

                        # Sumar población total de cada localidad
                        for row in inegi:
                            try:
                                poblacion_cubierta += int(row[1])
                                print(f"La suma parcial de la población es: {poblacion_cubierta}")
                            except ValueError:
                                continue
        if not encabezados_escritos:
            with open(csv_file, 'w', newline='', encoding='latin1') as csvfile:
                csv_writer = csv.writer(csvfile)
                headers = ["_ID","Pop total","Long","Lat","Altitud m","Hombres","Mujeres","Total hoga",
                           "Vivparha","O vivpar","Vph radio","Vph tv","Pob 0-17","Pob 18-59","Pob mayor",
                           "No_ent","Entidad","No_Mpio","Municipio","No_loc","Location","Longitud","Latitud",
                           "GM_2020","Superficie"]
                csv_writer.writerow(headers)
                # fila placeholder: todo vacío excepto Location
                row = [""] * len(headers)
                row[20] = "Esta estacion no cuenta con habitantes registrados"  # índice de "Location"
                csv_writer.writerow(row)
        print(f'Datos guardados en {csv_file}')
        print(f"La suma de la población total es: {poblacion_cubierta}")

        # Almacenar la consulta UPDATE en la lista de actualizaciones
        query_update = """UPDATE "ESTACIONES" 
                          SET "POBLACION_CUBIERTA" = {}, "CSV_INEGI" = 1 
                          WHERE "EDITABLE"=1 AND "SERVICIO"='TDT' 
                          AND "FOLIO_ELECTRONICO_RPC" = (
                              SELECT "FOLIO_ELECTRONICO_RPC" 
                              FROM "ESTACIONES" 
                              WHERE "ID_ESTACION"={}
                          )""".format(poblacion_cubierta, id_estacion)
        updates.append(query_update)

    # Ejecutar todas las consultas UPDATE después de recorrer las estaciones
    for update_query in updates:
        cursor.execute(update_query)

    conexion_servicios.commit()  # Confirmar los cambios en la base de datos

    funcion = 'Terminan los registros poblacionales inegi CSV'
    print(datetime.now(), funcion)
    os.chdir(work_dir)

def sumar_pop():
    print(datetime.now(),'Iniciando la suma poblacional')
    counter=0
    query = """SELECT "ID_ESTACION_TDT" FROM "DIT_TDT" group by ID_ESTACION_TDT"""
    cursor.execute(query)
    ids_estaciones = cursor.fetchall()
    for id_de_estacion in ids_estaciones:
        counter+=1
        estacion_id = str(id_de_estacion[0])
        poblacion_cubierta=0
        for edo in range(1,33):
            #Ahora contruiremos las consultas en cada estado para conocer su suma poblacional
            query="""SELECT SUM(p."pop_total") AS suma_poblacion FROM "pop_inegi" p JOIN "COBERTURAS_TDT_"""+str(edo)+"""" c ON p."locID" = c."ID_LOCALIDAD" WHERE c."ID_ESTACION" ="""+estacion_id
            #print(datetime.now(),query)
            cursor.execute(query)
            sumas_pop= cursor.fetchall()
            for suma in sumas_pop:
                pop=suma[0]
                if pop is not None:
                    poblacion_cubierta = poblacion_cubierta + pop
        # Aqui ya tenemos la sumatoria de la población cubierta, ahora debemos registrarla en la tabla de estaciones
        poblacion_cubierta = str(poblacion_cubierta)
        query="""UPDATE "ESTACIONES" SET "POBLACION_CUBIERTA" = """+poblacion_cubierta+""" , "CSV_INEGI" = 1 WHERE EDITABLE=1 AND SERVICIO='TDT' AND "DISTINTIVO" = (SELECT "DISTINTIVO" FROM "ESTACIONES" WHERE "ID_ESTACION"="""+estacion_id+""")"""
        #print(datetime.now(),query)
        cursor.execute(query)
        conexion_servicios.commit()
        numero_d_estaciones=len(ids_estaciones)
        print(datetime.now(),'Se ha registrado la suma de la población cubierta en '+str(counter)+ ' de '+str(numero_d_estaciones)+' estaciones')
def kmz_ac():
    funcion='Genera archivos KMZ-AC'
    print(datetime.now(),'Comenzamos la construccion de KMZ_AC')
    hoy=str(datetime.today().strftime('%d-%m-%Y'))
    temp_dir = work_dir +'/TDT'
    kmz_ac_dir = temp_dir +'/AC'
    num_kmz_ac=0
    os.chdir(kmz_ac_dir)
    colores={}
    query="""SELECT ID_ASIGNADO_TDT, COLOR FROM ASIGNADOS_TDT"""
    cursor.execute(query)
    colores_asignados=cursor.fetchall()
    for color_asignado in colores_asignados:
        id_asignado=color_asignado[0]
        color=color_asignado[1]
        colores[id_asignado]=color
    query = "select distinct distintivo from estaciones where editable=1 and servicio = 'TDT' and PNG_PARA_KMZ =1 and tipo_de_transmisor='PRINCIPAL'"
    #print(datetime.now(),query)
    cursor.execute(query)
    distintives = cursor.fetchall()
    print(datetime.now(),len(distintives))
    for distintive in distintives:
        png_files=[]
        logoift ='files/logo_CRT.png'
        png_files.append(logoift)
        pin_c='files/C.png'
        png_files.append(pin_c)
        pin_p='files/P.png'
        png_files.append(pin_p)
        antenas = []
        distintivo = str(distintive[0])
        queryB = """
        select tipo_de_transmisor, poblacion_principal, entidad, frecuencia, cic, canal_virtual, potencia, latitud, longitud, norte, sur, este, oeste, tipo_de_antena, concesionario, folio_electronico_rpc, tipo_de_concesion, tipo_de_uso, poblacion_cubierta, nombre_de_archivo, id_estacion, canal, acesli,haat from estaciones where editable=1 and servicio= 'TDT' and distintivo = '"""+distintivo+"""' order by tipo_de_transmisor desc"""
        #print(datetime.now(),queryB)
        cursor.execute(queryB)
        results_B = cursor.fetchall()
        antenas = []
        print(datetime.now(),len(results_B))
        for resultB in results_B:
            if consulta_abortar():
                abortar()
            tipo_de_transmisor = ''
            poblacion_principal = ''
            entidad = ''
            frecuencia = ''
            cic = ''
            canal_virtual = ''
            potencia = ''
            latitud = ''
            longitud = ''
            norte = ''
            sur = ''
            este = ''
            oeste = ''
            tipo_de_antena = ''
            concesionario = ''
            folio_electronico_rpc = ''
            tipo_de_concesion = ''
            tipo_de_uso = ''
            poblacion_cubierta = ''
            nombre_de_archivo = ''
            canal=''
            acesli=''
            haat=''
            for i in range(24):
                valorar = True
                if resultB[i]==None:
                    if i==6 or i==22 or i==23:
                        valor = 'NA'
                else:
                    valor = resultB[i]
                print(datetime.now(),str(i)+':'+str(valor))
                if valorar:
                    if (i==0 ):tipo_de_transmisor=valor
                    if (i==1 ):poblacion_principal=valor
                    if (i==2 ):entidad=valor
                    if (i==3 ):frecuencia=valor
                    if (i==4 ):cic=valor
                    if (i==5 ):canal_virtual=valor
                    if (i==6 ):
                        if valor=='NA':
                            potencia=valor
                        else:
                            potencia=float(valor)
                            potencia=("{:.3f}".format(potencia))+(' kW')
                    if (i==7 ):latitud=valor
                    if (i==8 ):longitud=valor
                    if (i==9 ):norte=valor
                    if (i==10 ):sur=valor
                    if (i==11 ):este=valor
                    if (i==12 ):oeste=valor
                    if (i==13 ):
                        if valor=='NO DIRECCIONAL':
                            tipo_de_antena='No Direccional'
                        if valor=='DIRECCIONAL':
                            tipo_de_antena='Direccional'
                    if (i==14 ):concesionario=valor
                    if (i==15 ):folio_electronico_rpc=valor
                    if (i==16 ):tipo_de_concesion=valor
                    if (i==17 ):tipo_de_uso=valor
                    if (i==18 ):poblacion_cubierta=valor
                    if (i==19 ):nombre_de_archivo=valor
                    if (i==20 ):
                        if tipo_de_transmisor=='PRINCIPAL':
                            id_estacion=int(valor)
                    if (i==21 ):canal =valor
                    if (i==22 ):
                        if valor=='NA':
                            acesli=valor
                        else:
                            acesli =float(valor)
                            acesli=("{:.2f}".format(acesli))+(' m')
                    if (i==23 ):
                        if valor=='NA':
                            haat=valor
                        else:
                            haat= float(valor)
                            haat=("{:.2f}".format(haat))+(' m')
            print(datetime.now(),'Aqui comenzamos a construir antenas P y C de un distintivo')
            if tipo_de_transmisor=='PRINCIPAL':
                print(datetime.now(),'Antena Principal de la estacion, define pop y colores para el distintivo')
                poc='P'
                pop=int(poblacion_cubierta)
                pop="{:,}".format(pop)
                print(datetime.now(),pop)
            else : poc='C'
            print(datetime.now(),colores[id_estacion])
            color_numero=int(colores[id_estacion])
            print(datetime.now(),'color_numero:',color_numero)
            hex_codes=['000000','00FF00', 'FF00FF', 'FFFF00', '0000FF', 'FA8072', 'FF0000','FF9900', '6600FF', 'FF1493', '0082C8', '2874A6', '7239B3', 'D48E15', '7E8087', 'a10705']
            color_ac = hex_codes[color_numero]
            f_color='000000'
            if color_ac in ['6E2C00','800080','800000','FF0000','4A235A','000080','943126','186A3B','0B5345','a10705', 'FF1493']:
                f_color='FFFFFF'
            color_html=color_ac[4:6]+color_ac[2:4]+color_ac[0:2]
            if color_html == "9314FF": f_color='FFFFFF'
            antena=(poc, poblacion_principal, entidad, frecuencia, cic, canal_virtual, potencia, latitud, longitud, norte, sur, este, oeste, tipo_de_antena, concesionario, folio_electronico_rpc, tipo_de_concesion, tipo_de_uso, poblacion_cubierta, nombre_de_archivo,canal,acesli,haat)
            print(antena)
            antenas.append(antena)
            print(len(antenas))
        #Con la info de las antenas del distintivo actual construiremos los KMZ_AC
        docto= distintivo+"""-TDT_AC"""
        png_files=[]
        logoift ='files/logo_CRT.png'
        png_files.append(logoift)
        #
        distintivo = str(distintive[0])
        kml_ac=''
        for antena in antenas:
            poc =  str(antena[0])
            poblacion_principal= str(antena[1])
            entidad= str(antena[2])
            frecuencia= str(antena[3])
            cic= str(antena[4])
            canal_virtual= str(antena[5])
            potencia= str(antena[6])
            latitud= str(antena[7])
            longitud= str(antena[8])
            norte=  str(antena[9])
            sur= str(antena[10])
            este=  str(antena[11])
            oeste= str(antena[12])
            tipo_de_antena= str(antena[13])
            concesionario= str(antena[14])
            folio_electronico_rpc= str(antena[15])
            #tipo_de_concesion= str(antena[16])
            # if tipo_de_concesion=='CONCESIÓN':
            tipo_de_concesion='Concesión'
            tipo_de_uso=  str(antena[17])
            if tipo_de_uso=='PUBLICO':
                tipo_de_uso='Público'
            if tipo_de_uso=='COMERCIAL':
                tipo_de_uso='Comercial'
            if tipo_de_uso=='SOCIAL INDIGENA':
                tipo_de_uso='Social Indígena'
            if tipo_de_uso=='SOCIAL':
                tipo_de_uso='Social'
            if tipo_de_uso=='SOCIAL COMUNITARIA':
                tipo_de_uso='Social Comunitaria'
            poblacion_cubierta = int(antena[18])
            poblacion_cubierta ="{:,}".format(poblacion_cubierta)
            nombre_de_archivo= str(antena[19])
            png_file='files/'+nombre_de_archivo+'.png'
            png_file_pre='files/'+nombre_de_archivo+'_OK.png'
            opaca = 'files/mancha_opaca.png'
            transparente = 'files/mancha_transparent.png'
            final = 'files/mancha_final.png'
            ###############################################################################################################################
            ### COLOREAR MANCHA DE COBERTURA
            nc = str(color_html)
            if sistema_operativo == "Linux":
                orden_H =  """magick convert '"""+png_file_pre+"""' -fill "#"""+nc+"""" -opaque "#00FF00" '"""+opaca+"""'"""
                orden_M = """magick convert '"""+opaca+"""' -fuzz 10% -transparent white '"""+transparente+"""'"""
                orden_E = """magick convert '"""+transparente+"""' -alpha set -channel A  -evaluate multiply .5 '"""+final+"""'"""
                            
                if os.path.exists(png_file_pre):
                    print(f"El archivo {png_file_pre} existe y se procederá a procesarlo.")
                    print(f"Ejecutando: {orden_H}")
                    result_H = subprocess.run(orden_H, shell=True, capture_output=True, text=True)
                    if result_H.returncode != 0:
                        print(f"Error en orden_H: {result_H.stderr}")
                        raise Exception("Error al convertir mancha opaca")
                    print("Convert mancha opaca        ...OK")
                    #Segundo nivel
                    if os.path.exists(opaca):
                        print(f"El archivo {opaca} existe y se procederá a procesarlo.")
                        print(f"Ejecutando: {orden_M}")
                        result_M = subprocess.run(orden_M, shell=True, capture_output=True, text=True)
                        if result_M.returncode != 0:
                            print(f"Error en orden_M: {result_M.stderr}")
                            raise Exception("Error al convertir mancha transparente")
                        print("Convert mancha transparente ...OK")
                        #Tercer Nivel
                        if os.path.exists(transparente):
                            print(f"El archivo {transparente} existe y se procederá a procesarlo.")
                            print(f"Ejecutando: {orden_E}")
                            try:
                                result_E = subprocess.run(
                                    orden_E, shell=True, capture_output=True, text=True, check=True
                                )
                                print("Convert mancha final        ...OK")

                            except subprocess.CalledProcessError as e:
                                print(f"Error en orden_E (returncode={e.returncode}): {e.stderr}")
                                raise Exception("Error al convertir mancha final") from e
                        else:
                            print(f"El archivo {transparente} no existe. Verifica la ruta transparente. Omitir ESTE KMZ")
                    else:
                        print(f"El archivo {opaca} no existe. Verifica la ruta opaca. Omitir ESTE KMZ")
                else:
                    print(f"El archivo {png_file_pre} no existe. Verifica la ruta png_file_pre. Omitir ESTE KMZ")

            else:
                # Comando windows
                os.system('cmd /c && magick convert "'+png_file_pre+'" -fill "#'+nc+'" -opaque "#00FF00" "'+png_file +'"')
            source = final
            destination = png_file
            shutil.copyfile(source, destination)
            ###############################################################################################################################
            canal= str(antena[20])
            acesli= str(antena[21])
            haat= str(antena[22])
            
            png_files.append(png_file)
            print(datetime.now(),len(png_files))
            #-----------Ejemplo de peticion de nombre de archivo: XHAAL-TDT 97.7 A Saltillo, COAH
            if poc=='P':
                nombre_kmz=distintivo+'-TDT '+canal+' P '+poblacion_principal+', '+entidad
                apertura="""<?xml version="1.0" encoding="UTF-8"?><kml xmlns="http://www.opengis.net/kml/2.2" xmlns:gx="http://www.google.com/kml/ext/2.2" xmlns:kml="http://www.opengis.net/kml/2.2" xmlns:atom="http://www.w3.org/2005/Atom">\n<Folder>\n\t<name>""" + nombre_kmz +"""</name>"""
            kml_ac +=  """\n\t<Document>\n\t\t<name>""" + distintivo +"""-TDT """+canal+' '+poc+' '+poblacion_principal+""", """+entidad+"""</name>"""
            kml_ac += """\n\t\t\t\n\t\t\t<Style id="P_1">\n\t\t\t\t<IconStyle id="P_1">\n\t"""
            kml_ac += """\n\t\t\t\t<heading>0</heading>\n\t\t\t\t<Icon id="P_1"><href>http://maps.google.com/mapfiles/kml/paddle/P.png</href></Icon></IconStyle></Style>\n\t\t\t"""
            kml_ac += """\n\t\t\t\n\t\t\t<Style id="C_1">\n\t\t\t\t<IconStyle id="C_1">\n\t"""
            kml_ac += """\n\t\t\t\t<heading>0</heading>\n\t\t\t\t<Icon id="C_1"><href>http://maps.google.com/mapfiles/kml/paddle/C.png</href></Icon></IconStyle></Style>\n\t\t\t"""
            kml_ac += """<Placemark> \n\t\t\t\t<name>"""
            kml_ac +=  distintivo +"""-TDT """+canal+' '+poc+' '+poblacion_principal+""", """+entidad
            kml_ac +=  """</name>\n\t\t\t\t<styleUrl>#"""+poc+"""_1</styleUrl><description><![CDATA[<gx:options><hr color="#"""+color_html
            kml_ac +=  """" />\n\t\t\t\t\t<table border="1" width="100%"><tr><th colspan="2" align="center" bgcolor="#"""+color_html
            kml_ac +=  """"><font color="#"""+f_color+"""" size="+1.3"><div align="center"><b>"""+ distintivo+"""-TDT"""
            kml_ac +=  """</b></div></font></th></tr><tr>\n\t\t\t\t\t<td style="text-align:left"><font color="#333333"><b>Población principal a servir</b></font></td><td style="text-align:center"><font color="#666666"><div align="center"><b>"""
            kml_ac +=  poblacion_principal+"""</b></div></font></td></tr><tr><td style="text-align:left"><font color="#333333"><b>Entidad Federativa</b></font></td><td style="text-align:center"><font color="#666666"><div align="center"><b>"""
            kml_ac +=  entidad+"""</b></div></font></td></tr><tr><td style="text-align:left"><font color="#333333"><b>Frecuencia (Canal)</b></font></td><td style="text-align:center"><font color="#666666"><div align="center"><b>"""
            kml_ac +=  frecuencia+""" MHz ("""+canal+""") </b></div></font></td></tr><tr><td style="text-align:left"><font color="#333333"><b>P.R.A.<sup>(1)</sup>  </b></font></td><td style="text-align:center"><font color="#666666"><div align="center"><b>"""
            kml_ac +=  potencia + """</b></div></font></td></tr><tr><td style="text-align:left"><font color="#333333"><b>Canal virtual</b></font></td><td style="text-align:center"><font color="#666666"><div align="center"><b>"""
            kml_ac +=  canal_virtual+"""</b></div></font></td></tr><tr><td style="text-align:left"><font color="#333333"><b>Tipo de antena</b></font></td><td style="text-align:center"><font color="#666666"><div align="center"><b>"""
            kml_ac +=  tipo_de_antena+"""</b></div></font></td></tr><tr><td style="text-align:left"><font color="#333333"><b>Contorno de Intensidad de Campo</b></font></td><td style="text-align:center"><font color="#666666"><div align="center"><b>"""
            kml_ac +=  cic+""" dBu</b></div></font></td></tr><tr><td style="text-align:left"><font color="#333333"><b>ACESLI<sup>(2)</sup></b></font></td><td style="text-align:center"><font color="#666666"><div align="center"><b>"""
            kml_ac +=  acesli+""" </b></div></font></td></tr><tr><td style="text-align:left"><font color="#333333"><b>HAAT<sup>(3)</sup></b></font></td><td style="text-align:center"><font color="#666666"><div align="center"><b>"""
            kml_ac +=  haat+"""</b></div></font></td></tr><tr><td style="text-align:left"><font color="#333333"><b>Población cubierta<sup>(4)</sup></b></font></td><td style="text-align:center"><font color="#666666"><div align="center"><b>"""
            kml_ac +=  pop+""" habitantes</b></div></font></td></tr><tr><th colspan="2" align="center"" style="border: hidden"><font size="+1.3">&nbsp</b></font></th>"""
            kml_ac +=  """<tr><th colspan="2" align="center""><font size="+1.3"><b>Registro Público de Concesiones</b></font></th></tr><tr><td style="text-align:left">"""
            kml_ac +=  """<font color="#333333"><b>Folio electrónico</b></font></td><td style="text-align:center"><font color="#666666"><div align="center"><b><a href="http://rpc.ift.org.mx/vrpc/RpcSearchController/showConcesionInfo?idConcesion="""
            kml_ac +=  folio_electronico_rpc+"""" title="Registro Público de Concesiones. IFT">"""
            kml_ac +=  folio_electronico_rpc+"""</a></b></div></font></td></tr><tr><td style="text-align:left"><font color="#333333"><b>Tipo</b></font></td><td style="text-align:center"><font color="#666666"><div align="center"><b>"""
            kml_ac +=  tipo_de_concesion+"""</b></div></font></td></tr><tr><td style="text-align:left"><font color="#333333"><b>Tipo de Uso</b></font></td><td style="text-align:center"><font color="#666666"><div align="center"><b>"""
            kml_ac +=  tipo_de_uso+"""</b></div></font></td></tr><tr><td style="text-align:left"><font color="#333333"><b>Referencia</b></font></td><td style="text-align:center"><font color="#666666"><div align="center"><b>"""
            kml_ac +=  concesionario+"""</b></font></td></div></tr></table><br/><table border="0" width="100%"><tr><td><font color="#333333"><sup>(1)</sup> Potencia Radiada Aparente.</font></td></tr><tr><td>"""
            kml_ac +=  """<font color="#333333"><sup>(2)</sup> Altura del Centro Eléctrico Sobre el Lugar de Instalación.</font></td></tr><tr><td><font color="#333333"><sup>(3)</sup> Height Above Average Terrain.</font></td></tr> <tr><td><font color="#333333"><sup>(4)</sup> Población total dentro del área de """
            kml_ac +=  """servicio de conformidad con el censo <a href="https://www.inegi.org.mx/" title="Instituto Nacional de Estadística, Geografía e Informatica.">INEGI</a> 2020.</font></td></tr>"""
            kml_ac +=  """<tr><td><br/><font color="#333333">Consulta otra cobertura <a href="https://mapasradiodifusion.crt.gob.mx/CPCREL-web/consultaCoberturas/consultaCoberturaspasodos.xhtml" title="Sistema de consulta y"""
            kml_ac +=  """ preanalisis de coberturas de radiodifusión en línea">aquí</a>.</font></td></tr></table><br/><table border="0" width="100%"><tr><td align="right"><font color="#333333" size="2">Fecha de actualización: """
            kml_ac +=  hoy +"""</font></td></tr></table><hr color="#"""+ color_html+"""" /><br/>"""
            kml_ac +=  """<table border="0" width="100%"><tr><td style="text-align:left">"""
            kml_ac +=  """<a href="https://www.gob.mx/crt/es"><img src="files/logo_CRT.png" style="width:226px;" alt="picture" .../></a></td></tr></table>]]></description><Style id="style_1">"""
            kml_ac +=  """<LabelStyle><outlineWidth>1</outlineWidth></LabelStyle></Style><Point><coordinates>"""+longitud+""","""+latitud
            kml_ac +=  """,0</coordinates> </Point><gx:screenXY><x>0.5</x> <!-- 0.5 indica el centro horizontal --><y>1.0</y> <!-- 1.0 indica la parte inferior vertical --></gx:screenXY></Placemark><GroundOverlay><name>Área de Servicio ("""+cic+""" dBu)</name><Icon><href>files/"""
            kml_ac +=  nombre_de_archivo+""".png</href></Icon><LatLonBox><north>"""+norte+"""</north><south>"""+sur
            kml_ac += """</south><east>"""+este+"""</east><west>"""+oeste+"""</west></LatLonBox></GroundOverlay></Document>"""
        kml_ac = apertura + kml_ac + """</Folder></kml>"""
        with open(kmz_ac_dir + '/doc.kml', 'w') as f:
            f.write(kml_ac)
        os.chdir(kmz_ac_dir)
        with zipfile.ZipFile('doc.zip', 'w') as zf:
            zf.write('doc.kml')
            for png_file in png_files:
                    zf.write(png_file)
        nombre_kmz = normalize_string(nombre_kmz)
        if len(nombre_kmz) > max_length:
            nombre_kmz = nombre_kmz[:max_length]
        kmz_ac_file=nombre_kmz+'_AC.kmz'
        num_kmz_ac+=1
        print(datetime.now(),num_kmz_ac,kmz_ac_file)
        shutil.move('doc.zip', kmz_ac_file)
        os.remove(kmz_ac_dir + '/doc.kml')
        query = """UPDATE ESTACIONES SET "KMZ_AC"='"""+ kmz_ac_file +"""' WHERE EDITABLE=1 AND "DISTINTIVO" = '"""+distintivo+"""' AND "SERVICIO"='TDT'"""
        print(datetime.now(),query)
        cursor.execute(query)
        conexion_servicios.commit()
    os.chdir(work_dir)

def kmz_zc():
    funcion='comienza la creacion de KMZ-ZC'
    print(datetime.now(),funcion)
    hoy=str(datetime.today().strftime('%d-%m-%Y'))
    num_kmz_zc=0
    # --- FIX: soporte geometria 3D (PolygonZ/XYZM) y KML robusto ---
    try:
        from shapely import force_2d as _force_2d
    except Exception:
        _force_2d = None

    def _to_2d(geom):
        """Devuelve geometria 2D (XY). Si viene XYZ/XYZM, elimina Z/M."""
        if geom is None:
            return None
        if _force_2d is not None:
            try:
                return _force_2d(geom)
            except Exception:
                pass
        # Fallback: reconstruye solo exterior con XY
        try:
            if getattr(geom, 'geom_type', None) == 'Polygon':
                from shapely.geometry import Polygon
                ext_xy = [(c[0], c[1]) for c in geom.exterior.coords]
                return Polygon(ext_xy)
        except Exception:
            return geom
        return geom

    def _kml_coords_from_polygon(poly):
        """Convierte el exterior del poligono a string KML lon,lat,0 (cierra anillo)."""
        poly = _to_2d(poly)
        coords = list(poly.exterior.coords)
        if coords and coords[0] != coords[-1]:
            coords.append(coords[0])
        return ' '.join([f"{c[0]},{c[1]},0" for c in coords]) + ' '

    ######### Comienza obtención de rangos radiales
    print(datetime.now(),'Comenzando obtención de rangos radiales')
    os.chdir(work_dir)
    queries = []
    dir_XLSXZC = work_dir + '/INSUMOS/TDT/XLSXZC/'
    #En windows no tiene relevancia el uso de mayusculas y minusculas
    #listResultsMay = list(sorted(set(glob.glob(os.path.join(dir_XLSXZC, '*.XLSX')))))
    listResultsMin = list(sorted(set(glob.glob(os.path.join(dir_XLSXZC, '*.xlsx')))))
    #lista_de_XLSXs = listResultsMay + listResultsMin
    lista_de_XLSXs = listResultsMin
    for x in lista_de_XLSXs:
        workbook = openpyxl.load_workbook(x)
        sheet = workbook[workbook.sheetnames[0]]
        data = sheet.values
        columns = next(data)
        df = pd.DataFrame(data, columns=columns)
        df.sort_values(by=[df.columns[5], df.columns[8]], ascending=[True, False], inplace=True)
        for r_idx, row in enumerate(dataframe_to_rows(df, index=False, header=True), 1):
            for c_idx, value in enumerate(row, 1):
                sheet.cell(row=r_idx, column=c_idx, value=value)
        workbook.save(dir_XLSXZC+"archivo_ordenado.xlsx")
        funcion='termino de guardar archivo XLSX ordenado por distintivo y luego por estacion'
        print(datetime.now(),funcion)
##################
    y=dir_XLSXZC+"archivo_ordenado.xlsx"
    excel_dataframe = openpyxl.load_workbook(y)
    dataframe = excel_dataframe.active
    data = []
    tope = dataframe.max_row
    registros = tope - 5
    counter = 0
    distintivo_anterior=''
    radiales={} 
    funcion='con el excel ordenado obtendra los radiales'
    print(datetime.now(),funcion)
    for row in dataframe:
        pre_rangos_zc=[]
        rangos_zc=[]
        if row[11].value is not None and not isinstance(row[11].value, str):
            sectores=int(row[11].value)
            for s in range(0,sectores):
                pre_rango_zc=[]
                rango_zc=[]
                n=s+1
                # Posiciones de valores dentro del archivo excel
                # i -> inicio posicion  = 11+3n
                # a -> apertura posicion= 10+3n
                # d -> alcance posicion = 9+3n
                i=11+3*n
                a=10+3*n
                d=9+3*n
                inicio_n=int(row[i].value)
                fin_n=int(row[a].value)+int(row[i].value)
                if fin_n>360:fin_n=fin_n-360
                alcance_n=str(row[d].value)+ ' Kms'
                pre_rango_zc=[inicio_n,fin_n,alcance_n]
                pre_rangos_zc.append(pre_rango_zc)                
            pre_rangos_zc=sorted(pre_rangos_zc, key=lambda x: x[0])
            for pre_rango_zc in pre_rangos_zc:
                rango_zc=[str(pre_rango_zc[0])+'° a '+str(pre_rango_zc[1])+'°',str(pre_rango_zc[2])]
                rangos_zc.append(rango_zc)
            distintivo=str(row[5].value)
            funcion='ha ordenado los rangos de los radiales de la estación '+str(distintivo)
            print(datetime.now(),funcion)
            estacion=str(row[8].value)
            poblacion_principal=str(row[3].value)
            corregir=[' PENON','MEXICO','TLAN ','QUERETARO',' NICOLAS','TORREON','APATZINGAN','MEXICALI', 'CANCUN', ' BAHIA','CION ','MICHOACAN', 'OBREGON', 'CULIACAN',' JIMENEZ',' GOMEZ',' FARIAS','PATZCUARO','CUAUHTEMOC',' ACUNA','POTOSI',' COMITAN', ' DOMINGUEZ', ' TEHUACAN','PENITAS','ACAMBARO','GUAMUCHIL','CORDOBA',' JOSE ',' GUTIERREZ',' ALARCON','LAZARO','CARDENAS','PENASCO',' ANDRES','JERECUARO',' LEON ','PENJAMO',' UNION ','MARAVATIO','CRISTOBAL','MERIDA ','GUZMAN',' AREA ','VELARDENA','SIMON' ]
            corregida=[' PEÑON','MÉXICO','TLÁN ','QUERÉTARO',' NICOLÁS','TORREÓN','APATZINGÁN','MÉXICALI', 'CANCÚN', ' BAHÍA','CIÓN ','MICHOACÁN', 'OBREGÓN', 'CULIACÁN',' JIMÉNEZ',' GÓMEZ',' FARÍAS','PÁTZCUARO','CUAUHTÉMOC',' ACUÑA','POTOSÍ',' COMITÁN', ' DOMÍNGUEZ', ' TEHUACÁN','PEÑITAS','ACÁMBARO','GUAMÚCHIL','CÓRDOBA',' JOSÉ ',' GUTIÉRREZ',' ALARCÓN','LÁZARO','CÁRDENAS','PEÑASCO',' ANDRÉS','JERÉCUARO',' LEÓN ','PÉNJAMO',' UNIÓN ','MARAVATÍO','CRISTÓBAL','MÉRIDA ','GÚZMAN',' ÁREA ','VELARDEÑA' ,'SIMÓN']
            palabras=len(corregir)
            for i in range(0,palabras):
                print('buscando : ',corregir[i],' en :',poblacion_principal)
                if corregir[i] in poblacion_principal:
                    poblacion_principal = poblacion_principal.replace(corregir[i],corregida[i])
                    print('se ha cambiado '+corregir[i]+' por '+corregida[i])
            entidad=str(row[2].value)
            if estacion=='PRINCIPAL':
                tabla=[poblacion_principal,entidad,'P',rangos_zc]
                radiales[distintivo]=tabla
            else:
                radiales[distintivo].append(poblacion_principal)
                radiales[distintivo].append(entidad)  
                radiales[distintivo].append('C')  
                radiales[distintivo].append(rangos_zc)  
            print(distintivo, sectores, radiales[distintivo]) 
    funcion='terminó de obtener los radiales de todas las estaciones'
    print(datetime.now(),funcion)
    os.remove(dir_XLSXZC+"archivo_ordenado.xlsx")
    print('Se ha eliminado el excel ordenado')     
    ######### Termina obtención de rangos radiales
    temp_dir = work_dir +'/TDT'
    kmz_zc_dir = temp_dir +'/ZC'
    if os.path.isdir(kmz_zc_dir):
        shutil.rmtree(kmz_zc_dir)
    if not os.path.isdir(kmz_zc_dir):
        os.mkdir(kmz_zc_dir)
    csv_dir = temp_dir +'/csv'
    if os.path.isdir(csv_dir):
        shutil.rmtree(csv_dir)
    if not os.path.isdir(csv_dir):
        os.mkdir(csv_dir)
    logo_dir = kmz_zc_dir +'/files'
    if os.path.isdir(logo_dir):
        shutil.rmtree(logo_dir)
    if not os.path.isdir(logo_dir):
        os.mkdir(logo_dir)
    source = work_dir + '/logo_CRT.png'
    destination = logo_dir + '/logo_CRT.png'
    shutil.copyfile(source, destination)
    source = work_dir + '/P.png'
    destination = logo_dir + '/P.png'
    shutil.copyfile(source, destination)
    source = work_dir + '/C.png'
    destination = logo_dir + '/C.png'
    shutil.copyfile(source, destination)
    print('Se han copiado los pines en formato png')
    ####################################
    ###Creamos los pines de colores
    hex_codes=['000000','00FF00', 'FF00FF', 'FFFF00', '0000FF', 'FA8072', 'FF0000','FF9900', '6600FF', 'FF1493', '0082C8', '2874A6', '7239B3', 'D48E15', '7E8087', 'a10705']
    for codigo in hex_codes:
        color_html=(str(codigo[4:6])+str(codigo[2:4])+str(codigo[0:2]))
        nc = str(color_html)
        nombre_salida_P = kmz_zc_dir+f'/files/P_{nc}.png'
        nombre_salida_C = kmz_zc_dir+f'/files/C_{nc}.png'
        if sistema_operativo == "Linux":
            orden_P = """magick convert '"""+kmz_zc_dir+"""/files/P.png' -fill "#"""+nc+"""" -opaque "#FFFFFF" '"""+nombre_salida_P +"""'"""
            orden_C = """magick convert '"""+kmz_zc_dir+"""/files/C.png' -fill "#"""+nc+"""" -opaque "#FFFFFF" '"""+nombre_salida_C +"""'"""
            print(orden_P)
            os.system(orden_P)
            os.system(orden_C)
        else:
            os.system('cmd /c && magick convert "'+kmz_zc_dir+'/files/P.png" -fill "#'+nc+'" -opaque "#FFFFFF" "'+nombre_salida_P +'"')
            os.system('cmd /c && magick convert "'+kmz_zc_dir+'/files/C.png" -fill "#'+nc+'" -opaque "#FFFFFF" "'+nombre_salida_C +'"')
    ####################################
    print('Se han creado los pines en formato png y en los colores necesarios')
    insumos = work_dir + '/INSUMOS/TDT/SHPZC/'
    os.chdir(insumos)
    colores={}
    query="""SELECT ID_ASIGNADO_TDT, COLOR FROM ASIGNADOS_TDT"""
    print(query)
    cursor.execute(query)
    colores_asignados=cursor.fetchall()
    for color_asignado in colores_asignados:
        id_asignado=color_asignado[0]
        color=color_asignado[1]
        colores[id_asignado]=color
    files_shp = glob.glob('*.shp')
    for shp_in in files_shp:
        filenames = shp_in.split('.')
        filename =filenames[0]
        source = work_dir + '/fix_zc.dbf'
        destination = insumos + filename + '.dbf'
        shutil.copyfile(source, destination)
    
    os.chdir(insumos)
    puntos={}
    print('fix_zc.dbf aplicado')
    for shp_in in files_shp:
        filenames = shp_in.split('.')
        filename =filenames[0]
        if filename[0] =='X':
            distintivos = shp_in.split('-')
            distintivo =distintivos[0]
        else:
            distintivos = shp_in.split(')')
            distintivo =distintivos[0]
            distintivo = distintivo.replace('(', '')
        print(datetime.now(),distintivo)
        
        gdf = gpd.read_file(shp_in)
        gdf_exploded = gdf.explode(index_parts=True)
        c=0
        # FIX: reiniciar lista de cuerpos por distintivo para evitar colapsos
        puntos[distintivo] = []
        for i, row in gdf_exploded.iterrows():
            geometry = row['geometry']
            puntos_del_cuerpo = ''
            c+=1
            if geometry is not None and (not geometry.is_empty) and geometry.geom_type == 'Polygon':
                # FIX: eliminar Z/M si existe y asegurar anillo cerrado
                puntos_del_cuerpo = _kml_coords_from_polygon(geometry)
            # FIX: siempre agregar (aunque venga vacio) para conservar indices
            puntos[distintivo].append(puntos_del_cuerpo)
        print('La cantidad de cuerpos que podemos dibujar son: ',len(puntos[distintivo]))
        print('La cantidad que conforman el ultimo cuerpo son: ',len(puntos[distintivo][0]) if len(puntos[distintivo])>0 else 0)
        # Almacena las coordenadas en el diccionario usando la variable 'puntos[distintivo]'
    
        #Ahora si existe este distintivo del shapefile en los radiales, crearemos su KMZ-ZC
        if distintivo in radiales:
            print(datetime.now(),distintivo, "si tiene radianes")
            query_kmz_zc ="""SELECT "LONGITUD", "LATITUD", "ID_ESTACION", "CANAL", "POBLACION_PRINCIPAL", "ENTIDAD" FROM "ESTACIONES" WHERE EDITABLE=1 AND "SERVICIO"='TDT' AND "DISTINTIVO"='"""+distintivo+"""' AND TIPO_DE_TRANSMISOR='PRINCIPAL' """
            print(datetime.now(),query_kmz_zc)
            cursor.execute(query_kmz_zc)
            results_kmz_zc = cursor.fetchall()
            antenas=(len(results_kmz_zc))
            if antenas > 0:
                #Ahora si existe este distintivo en la BD, crearemos su KMZ-ZC
                print('El distintivo '+distintivo+' tiene archivo SHP, tiene radiales y esta en la BD')
                existentes=1
                apertura=   ("""<?xml version="1.0" encoding="UTF-8"?><kml xmlns="http://www.opengis.net/kml/2.2" xmlns:gx="http://www.google.com/kml/ext/2.2" xmlns:kml="http://www.opengis.net/kml/2.2" xmlns:atom="http://www.w3.org/2005/Atom"><Document>""")
                cierre =("""</Document></kml>""")
                cuerpo=''
                for result_kmz_zc in results_kmz_zc:
                    existentes+=1
                    longitud=str(float(result_kmz_zc[0])+.001)
                    latitud=str(float(result_kmz_zc[1]))
                    id_estacion=int(result_kmz_zc[2])
                    canal=str(result_kmz_zc[3])
                    poblacion_principal=str(result_kmz_zc[4])
                    entidad=str(result_kmz_zc[5])
                    nombre_kmz=distintivo+'-TDT '+canal+' P '+poblacion_principal+', '+entidad
                    color_numero=int(colores[id_estacion])
                    hex_codes=['000000','00FF00', 'FF00FF', 'FFFF00', '0000FF', 'FA8072', 'FF0000','FF9900', '6600FF', 'FF1493', '0082C8', '2874A6', '7239B3', 'D48E15', '7E8087', 'a10705']
                    color_ac = hex_codes[color_numero]
                    n=0
                    for radial in radiales[distintivo]:
                        n+=1
                        if n ==4:
                            rangos_zc = radial
                            if len(rangos_zc)>0:
                                pass
                            else:color_ac='0000FF'
                    f_color='000000'
                    if color_ac in ['6E2C00','800080','800000','FF0000','4A235A','000080','943126','186A3B','0B5345','626567','a10705', 'FF1493']:
                        f_color='FFFFFF'
                    color_html=color_ac[4:6]+color_ac[2:4]+color_ac[0:2]
                    if color_html == "9314FF": f_color='FFFFFF'
                    hoy=str(datetime.today().strftime('%d-%m-%Y'))
                    print('Construyendo cuerpo kmz_ZC.kml')
                    cuerpo = cuerpo + """<open>1</open>
                            <Style id="pinPrincipal"> 
                            <IconStyle><color>EE"""+color_ac+"""</color>
                                <Icon>
                                    <href>http://maps.google.com/mapfiles/kml/paddle/wht-circle.png</href> 
                                </Icon>
                            </IconStyle>
                            </Style>
                            <Style id="pinComplementario"> 
                            <IconStyle><color>EE"""+color_ac+"""</color>
                                <Icon>
                                    <href>http://maps.google.com/mapfiles/kml/paddle/wht-circle.png</href> 
                                </Icon>
                            </IconStyle>
                            </Style>
                            <Style id="pinP"> 
                            <IconStyle><color>EE"""+color_ac+"""</color>
                                <Icon>
                                    <href>http://maps.google.com/mapfiles/kml/paddle/wht-circle.png</href> 
                                </Icon>
                            </IconStyle>
                            </Style>
                            <Style id="pinC"> 
                            <IconStyle><color>EE"""+color_ac+"""</color>
                                <Icon>
                                    <href>http://maps.google.com/mapfiles/kml/paddle/wht-circle.png</href> 
                                </Icon>
                            </IconStyle>
                            </Style>
                            <Style id="contorno"> 
                            <LineStyle>
                            <color>EE"""+color_ac+"""</color> <!-- Full opacity for outline -->
                            </LineStyle>
                            <PolyStyle>
                                <color>EE"""+color_ac+"""</color> <!-- 50% transparent fill -->
                                <fill>0</fill>          <!-- Enable filling -->
                                <outline>1</outline>   <!-- Enable outline -->
                            </PolyStyle>

                            </Style>
                            
                            """
                    for s in range(0,len(puntos[distintivo])):
                        if s==0:
                            nombre_del_contorno='Principal'
                        else:
                            nombre_del_contorno='Complementario'    
                        coordenadas = puntos[distintivo][s]
                        cuerpo=cuerpo+"""<Placemark id="contorno_"""+str(s)+""""><name>"""+nombre_del_contorno+"""</name>
                                    <gx:drawOrder>1</gx:drawOrder>
                                <styleUrl>#contorno</styleUrl>
                                <Polygon>     
                                    <outerBoundaryIs>
                                        <LinearRing>
                                            <coordinates>
                                                """+coordenadas+"""
                                            </coordinates>
                                        </LinearRing>
                                    </outerBoundaryIs>
                                </Polygon>
                                <hotSpot x="32" y="1" xunits="pixels" yunits="pixels"/><altitude>0</altitude><heading>1</heading><tilt>0</tilt><altitudeMode>absolute</altitudeMode>
                            </Placemark>"""
                        
                    cuerpo = cuerpo +"""<Placemark>
                                    <gx:drawOrder>2</gx:drawOrder>
                                    <name>"""+distintivo+"""-TDT</name><styleUrl>#pin"""+nombre_del_contorno+"""</styleUrl>
                                        \n\t<description><![CDATA[<html><head><meta charset="UTF-8"><style>
                            h3.reduce-spacing {
                                margin: 0; /* Elimina el margen externo (espacio alrededor de la etiqueta) */
                                padding: 0; /* Elimina el relleno interno (espacio dentro de la etiqueta) */
                                line-height: 1; /* Establece el espacio entre líneas al mínimo */
                            }
                            h2.spacing {
                                margin: 2; /* Elimina el margen externo (espacio alrededor de la etiqueta) */
                                padding: 0; /* Elimina el relleno interno (espacio dentro de la etiqueta) */
                                
                            }
                            </style></head><body>
                            \n\t<hr color="#"""+color_html+""""><div align="center"><h6 align=center width=100%>Zona de Cobertura</h6></div><table width=100% align=center border=1>
                            <tr><td bgcolor="#"""+color_html+"""" align="center" ><h6 align="center"><font color="#"""+f_color+"""" align="center"><b>"""+distintivo+"""-TDT</b></h6></td></tr></table>"""
                    print('Base del KML construida')
                    print('Radiales del distintivo: ',(radiales[distintivo]))
                    print('Cantidad de elementos: ',len(radiales[distintivo]))
                    n=0
                    
                    for radial in radiales[distintivo]:
                        n+=1
                        if n in (1, 5, 9, 13, 17, 21, 25, 29, 33):
                            poblacion_principal = radial
                            print(poblacion_principal)
                        if n in (2, 6, 10, 14, 18, 22, 26, 30, 34):
                            entidad = radial
                            print(entidad)
                        if n in (3, 7, 11, 15, 19, 23, 27, 31, 35):
                            poc = radial
                            print(poc)
                        if n in (4, 8, 12, 16, 20, 24, 28, 32, 36):
                            rangos_zc = radial
                            print(rangos_zc) #http://maps.google.com/mapfiles/kml/paddle/wht-circle.png
                            if poc=='P':poc='Principal:'
                            else:poc='Complementario:'
                            if (entidad+",") in poblacion_principal or (entidad+".") in poblacion_principal:
                                cuerpo = cuerpo+"""\n\t<br>\n\t<h6 >"""+poc+"""</h6><h6 >"""+poblacion_principal+""" </h6>"""
                            else:
                                cuerpo = cuerpo+"""\n\t<br>\n\t<h6 >"""+poc+"""</h6><h6 >"""+poblacion_principal+""", """+entidad+"""</h6>"""
                            if len(rangos_zc)>0:
                                cuerpo = cuerpo+"""<table border=1 width=100% align=center>\n\t<tr bgcolor="""+color_html+"""><th><font color="#"""+f_color+"""" ><b>Sector</font></th><th><font color="#"""+f_color+"""" ><b>Rango</font></th><th><font color="#"""+f_color+""""><b>Alcance</font></th></tr>"""
                                sector=0
                                for rango in rangos_zc:
                                    sector+=1
                                    sec=str(sector)
                                    abertura=rango[0]
                                    alcance=rango[1]
                                    cuerpo = cuerpo + """\n\t<tr><td align=center>"""+sec+"""</td><td align=center>"""+abertura+"""</td><td align=center>"""+alcance+"""</td></tr>"""
                                cuerpo = cuerpo + """\n\t</table>"""
                            else:cuerpo = cuerpo+"""<table align=center border=1><tr bgcolor="""+color_html+"""><td align=center><font color="#"""+f_color+"""" ><b>Alcance</font></td></tr><tr><td><b>Cobertura Estatal</td></tr></table>"""
                    print('Las tablas de radiales se han agregado al KML')
                    print('hoy',hoy)
                    print('color html', color_html)
                    print('logo', logo_CRT)
                    print('long', longitud)
                    print('lati', latitud)
                    print('cuerpo1', cuerpo)
                    cuerpo = cuerpo +"""<br><table width=100%><tr><td align=right>Fecha de actualización: """+hoy+"""</td></tr></table><hr color="#"""+color_html+""""><br></table><tr><td align=right><a href="https://www.gob.mx/crt/es"><img src="files/logo_CRT.png" style="width:226px;" alt="picture" .../></a></td></tr></table></body</html>]]></description>
                            <LookAt>
                            <longitude>"""+longitud+"""</longitude>
                            <latitude>"""+latitud+"""</latitude>
                            <altitude>0</altitude>
                            <heading>0</heading>
                            <tilt>0</tilt>
                            <range>370766</range>
                            <gx:altitudeMode>relativeToSeaFloor</gx:altitudeMode>
                        </LookAt>
                        <Point>
                            <gx:drawOrder>1</gx:drawOrder>
                            <coordinates>"""+longitud+""","""+latitud+""",0</coordinates>
                        </Point>
                    </Placemark>"""
                    print('cuerpo2', cuerpo)
                    kml_completo = apertura+cuerpo+cierre
                    print('KML full terminado')
                    os.chdir(kmz_zc_dir)
                    with open('doc.kml', 'w') as f:
                        f.write(kml_completo)
                    with zipfile.ZipFile('docto.zip', 'w') as zf:
                        zf.write('doc.kml')
                        zf.write('files/logo_CRT.png')
                        zf.write('files/P_'+str(color_html)+'.png')
                        zf.write('files/C_'+str(color_html)+'.png')
                    print('Normalizando nombre ...')
                    nombre_kmz = normalize_string(nombre_kmz)
                    if len(nombre_kmz) > max_length:
                        nombre_kmz = nombre_kmz[:max_length]
                    kmz_zc_file=nombre_kmz+'_ZC.kmz'
                    num_kmz_zc+=1
                    print(datetime.now(),num_kmz_zc,kmz_zc_file)
                    shutil.move('docto.zip', kmz_zc_file)
                    os.remove('doc.kml')
                    os.chdir(insumos)
                    queryZC = """UPDATE ESTACIONES SET "KMZ_ZC"='"""+ kmz_zc_file +"""' WHERE TIPO_DE_TRANSMISOR='PRINCIPAL' AND EDITABLE=1 AND SERVICIO='TDT' AND "DISTINTIVO" = '"""+distintivo+"""'"""
                    #print(datetime.now(),queryZC)
                    cursor.execute(queryZC)
                    conexion_servicios.commit()
                    queryZC = """UPDATE ESTACIONES SET CSV_SERVICIO_COBERTURA=1 WHERE EDITABLE=1 AND SERVICIO='TDT' AND "DISTINTIVO" = '"""+distintivo+"""'"""
                    #print(datetime.now(),queryZC)
                    cursor.execute(queryZC)
                    conexion_servicios.commit()
                    if consulta_abortar():
                        abortar()
    os.chdir(work_dir)        

def clear_zc():
    query_radiales = """SELECT DISTINTIVO FROM ESTACIONES WHERE EDITABLE=1 AND "SERVICIO"='TDT' AND TIPO_DE_TRANSMISOR='PRINCIPAL' AND KMZ_ZC IS NULL"""
    cursor.execute(query_radiales)
    sin_radiales = cursor.fetchall()
    if len(sin_radiales)>0:
        print(datetime.now(),'Verificar insumos ZC de los distintivos:')
        for sin_radial in sin_radiales:
            print(sin_radial)
        query_clear = """DELETE ESTACIONES WHERE EDITABLE=1 AND "SERVICIO"='TDT' AND TIPO_DE_TRANSMISOR='PRINCIPAL' AND KMZ_ZC IS NULL"""
        cursor.execute(query_clear)
        conexion_servicios.commit()
def estimar_megas(path='.'):
    megas = 0
    with os.scandir(path) as lista:
        for elemento in lista:
            if elemento.is_file():
                megas += elemento.stat().st_size
            elif elemento.is_dir():
                megas += estimar_megas(elemento.path)
    return megas
def borrar_y_copiar_kmz():
    # Ejecutar el script Python
    script = "/u01/cpcrelusr/borrar_y_copiar_kmz.py"
    script2 = "/u01/cpcrelusr/borrar_y_copiar_kmz_actual.py"
    servicio="TDT"
    os.system(f"python3 {script} {servicio}")
    #os.system(f"python3 {script2} {servicio}")
    pass
def consulta_abortar():
    orden_abortar=False
    queryKill = """SELECT COUNT(*) FROM "ESTATUS_PYTHON" WHERE "SECCION" = 'SERVICIO_TDT' AND "ESTADO"='Abortando...' """
    #print(datetime.now(),queryKill)
    cursor.execute(queryKill)
    results_Kill = cursor.fetchall()
    for result_Kill in results_Kill:
            peticion_abortar = int(result_Kill[0])
    if peticion_abortar>0:
        orden_abortar=True
    return(orden_abortar)
def abortar():
    funcion='fue Error por el usuario'
    query = """UPDATE ESTATUS_PYTHON SET "ESTADO" = 'Error' WHERE "ESTADO"!='Completo' "SECCION" = 'SERVICIO_TDT'"""
    cursor.execute(query)
    conexion_servicios.commit()
    print(datetime.now(),sys.exit())
def borrar_registros_por_lotes(conexion, batch_size=1):
    """Borra registros en lotes para evitar sobrecargar la base de datos."""
    with conexion.cursor() as cursor:
        while True:
            cursor.execute("DELETE FROM ESTACIONES WHERE servicio='TDT' AND actual = 2 AND ROWNUM <= :batch_size", [batch_size])
            conexion.commit()
            if cursor.rowcount == 0:
                break

try:
    # try:
    #     os.environ['TMPDIR'] = '/u01/cpcrelusr/tmp'
    #     os.environ['MAGICK_TEMPORARY_PATH'] = '/u01/cpcrelusr/im_tmp'
    #     os.environ['GDAL_CACHEMAX'] = '1024'
    #     os.environ['GDAL_NUM_THREADS'] = 'ALL_CPUS'
    #     os.environ['CPL_TMPDIR'] = '/u01/cpcrelusr/gd_tmp'
    # except Exception as e:
    #     print(f"Existe un error de carpetas temporales: {e}")
    funcion='comienza la inicialización'
    logging.basicConfig(filename='logging_TDT.log', level=logging.DEBUG, 
                    format='%(asctime)s - %(levelname)s - %(message)s')
    print(datetime.now(),funcion)
    # los nombres de archivo no podran tener una longitud mayor a 230 caracteres +4 de la extension
    max_length = 90 
    sistema_operativo = platform.system()
    if sistema_operativo=='Windows':
        work_dir = os.getcwd()
    if sistema_operativo=='Linux':
        work_dir = '/u01/cpcrelusr'
    logo_CRT="""data:image/png;base64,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0YNDDjmEDRs28Pzzz3v3+P777+Pz+Rg3bhznn38+EyZMYOTIkei6zttvvw1OZ7+jd7K7dLkQDR48mCOOOIL33nuPCRMmcOmll3L55Zcza9YscATmhBNOIBQK8fDDD3PNNdfwk5/8hDfffJNgMMhpp52G6NTGzjvlttwXuvfee6NpGr1796auro7q6moCgYCnxhiGwaOPPopt2yxevJi7774bnALtv/jFL7jkkku48sor+fvf/05dXR3Dhw/HNE0efPBBPvnkEyorK/n5z3/OunXrABg1ahTHHnssS5Ys4eabb+aKK67gRz/6Eel0mjPPPJMhQ4Z49+33+xFFEdlZ4e+AAw5g4MCBXo+/I0ef7BSUd+cXLS0tnH766Wiaxg033EAmk/GKl+RyOZ599lkuuugiLr/8cq6//npPJamrq+OMM85g+fLlTJgwgZ/+9Kf861//8joyy0lWHDZsGAceeCAvvfQSV1xxBVdeeSWvv/46I0eO5Mgjj2yjdjY3N/PBBx9wzTXXMH78eH70ox9h2zYzZ84klUpRV1fHCSecwJgxY9h333255ppraGhoYN68edi2TSAQIBgM8uWXX3LjjTdy5ZVXMm3aNIYOHcpVV10FzohTVFTEz372MzZu3Mi0adO4+OKLueaaa1BVlVGjRnHJJZeAM7olk0kMp6CMbdtcddVV+P1+XnjhBbZs2QLA7NmzyeVyjBgxguOPP56RI0dy+umnU1JS4qmb7eflnUG6/fbbb2//YWcIh8OMHDmS2tpab0J+wgkncOSRRxKLxTBNk169ejF48GAGDhxILpejoqKCk08+mQkTJhAKhbzStpZlkclkGDRoED169KC6uppQKMTQoUPp27cvyWTSc7aVlJRgGAZbtmxh2LBh9O3bl0AgwNChQwkEAuy5557Ijh/oyCOP5KyzzqK6uhpRFGloaKBnz5707NmTuro6ampqKC0tJZlMMmLECGpqaqioqKC4uJiDDjqIU045hWOOOQbD8Znouu45kYcOHYrP50OSJPr06YMoigwYMICBAwd6qlAhkpO5Gw6HvRyooqIievbsSd++fbFtm5qaGnRdR5IkBg8ezB577MG+++5L7969GTBgAIIgUFRUxIABA+jbt6/XwIqLiznttNMYNWoUPp/PO27YsGGUlpZSV1dH//79OemkkzjjjDMIOOWEcXrqqqoq+vfvT48ePRg6dCj9+vVj//33Z8uWLZSVlXHwwQfTs2dPRLHVb1RaWoplWVRUVNCnTx8kpy5DbW0tlZWV7LPPPpx11ln84Ac/IBKJeN+zbdu7J8GxpJaUlDBu3DhOOeUUz9AjyzKWE20yePBgrxZFjx49PPN8VVUVqlMVdujQod5oWlxcjOAYK9xrK5xDdYZvxNlaSKEX2e0NpXaee9MJQcnlclRXV3u6e3sPs1mQT+Tq8O3PtT3sHWStui9mRw9T30Wqg2tVK7wuN1Kh/bWzGzk17X+3/X3LstzmntwJd+E9tv/MHRF39rzc68tms9tY2DQnCkRRlDZziZSTPJnJZDy11KVwDtb+dwuv332OLplMBkVRvGfl7lcLlu1xaf9MrXY5RpqmecLX/j1v7z47wjcuRN10899Ol8+Juunmf41uIeqmm07SLUTddNNJulyIXN+G+29DQwM4E1tVVT3fjGtKdf0cO/Lou8639rjn3bhxI5ZloWkaDQ0NnoPPtm0aGhramJjdfe45DcNoc/7Nmzd71+f6YzRNI++EAFGQ2+L6YnDOvXnz5jYOTJx7dk3b23O2rl69Gpw0CoANGzawfPlyb39TU5N3zk2bNnmfA57frT3ZgtytVCpFNptt47R1HdRutEXOCeMpvJ9C/xkFeTy6rm/j4NadFIn20Rvucbque471ZEEtb/caE4nENud0sSxrm2spxH227rW717K9SJRCF4NrJOkqutyw8Oijj/LJJ5/Q2NiIbdv069ePkpISrrjiCoqKitA0DcuyuOqqqzAdb73thPy4UdeFXHPNNeRyOVRVpbq6mkwmQzqdZp999uGmm27illtuIZlM0tDQgKqqSJLE+PHjOeGEE3j88ceZO3cuF154IYMGDdqmss91111HMplsY9adNGkSouPtfu2115g+fTqbNm3C5/PRp08fTjrpJEaNGoUsyzzzzDN88sknJJ1VwZPJJGeccYYXSeDe04IFC1i/fj1PPPEEgUDAK6V82223sXHjRkRR5A9/+ANFRUXcf//9zJs3j9tvv51+/fqB0/iuvvpqysvLuffee8lkMtxyyy3egtIPPfQQkUjEixj497//zZ/+9CfKysq4+OKLMU3T8xX97W9/o6KiAlVVmTp1Kq+99ho9evRg8+bNbNmyhUcffZSqqipwGt6ECROwbZvDDz+cSy+9FMFZBdHNXXrkkUd46623PGtqPp/n6aef5qGHHvIChhOJBFdccQXHHXccAO+++y7//ve/+eijjygtLaWsrIxhw4Zx6aWXojqR4lOnTmXWrFn4fD5uueUWYrEYJSUlrFu3jl/84hecffbZnHrqqbS0tPCzn/0MTdMwTdOLtbzxxhvp3bs3c+fOZfLkyV6n2KdPH375y19u193QUbp8JIpEIsTjccaMGcMZZ5yBJEksWbKEm266iUQigSzLBAIBdGd91REjRjB69GiOPvro7Y5Gw4YNY9y4cUSjUTZv3sz+++/P8ccf70WF53I5crkcp512Gj/60Y8499xzGTx4MDhCIUkSVVVVXkCri6IoxONxampqOPfccxkzZgyjR4/Gsiz8fj+zZs1i2rRp+Hw+LrjgAi677DIvulqWZWbMmMFLL72EZVkccsgh3tqpzzzzDC+99BKiKNLc3Oy9VLdGtht319zczNKlSxGdQpOKopB1CjwWFRVRXV3tXW8kEkEQBG891XA4jN/vp7KyEtM0vTyeqqoqRCc0xnUk3n777VRVVdGjRw/uueceSkpK0DSNe++9l+eff57S0lKOO+44Tj31VPr06eP5WXBytkRRpLKykvnz53smafffW265hbfffpt+/fpxwQUXcPrppzN06FAvVvHkk09GFEVOO+00LxLl7bff5o9//CNLlixhwoQJ/PCHP6SyspKpU6cyZcoU/H4/kiRRXFxMcXEx2WyWJ5980rtuTdOIRCL06NED3UlOVBSFmpoaxo4dy5gxYzj66KPp2bMn2WyWp59+muLiYq666ipOOOEET9jce+wKtu8g6QRuOMrBBx/sOdcmTpzIzJkzmT59Oueff77nI8hkMpx99tkEnaIfbu9WyAUXXIAkSSxevJjPPvuMH/zgB5SVlXkjmqqqtLS0cM4552zjbxAEgcbGRk842/teZCe8Z/To0Z5vxjRNstksM2bMIB6Pc9ddd3lOPXekA3j55Zfx+/1cfvnl9O7dm0AgwLhx47j66qt57bXXOP7444lGo0iSRDweJxAI8NVXX3m/M3/+fEQnEHPLli2YTmq07ITqJAuKE2ac9HfXI4+T2pDNZqmurmbmzJkcc8wxlJSUtFFbGhsbqaurI5fLkUqlGDBgADireH/44Yfsu+++/OY3v/HuaezYseDk+AC8/vrriKLI2LFj+e1vf8vChQsZMmQIgUCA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"""
    hex_codes=['000000','00FF00', 'FF00FF', 'FFFF00', '0000FF', 'FA8072', 'FF0000','FF9900', '6600FF', 'FF1493', '0082C8', '2874A6', '7239B3', 'D48E15', '7E8087', 'a10705']
    #             LIMA     FUCHSIA   AMARI     AZUL      SALMON      ROJO
    colors_c = ['00FF00', 'FF00FF', 'FFFF00', '0000FF', 'FA8072', 'FF0000',
                'FF9900', '6600FF', 'FF1493', '0082C8', '2874A6', '7239B3', 'D48E15', '7E8087', 'a10705',]
    #           NARANJA    PURPURA     ROSA    AZUL_C   VERDE_NAVI  UVA     PLATANO    PLATA      FRESA

    colors_l = ['66ff66', 'ff66ff', 'ffff66', '4d79ff', 'FA8072', 'ff6666',
                'ffb84d', 'c266ff', 'ff99cf', '80ccff', '2471A3', 'CD9EF7', 'FFE16B', 'D4D4D4', 'ed5353',]

    color_png = colors_c[0]
    color_label = colors_l[0]
    
    #Recuperando fragmentos del pass codificado
    db_dsn = os.environ.get('DB_DSN')
    print('db_dsn',db_dsn)
    db_username = os.environ.get('DB_USERNAME')
    print('db_username',db_username)
    db_encoding = os.environ.get('DB_ENCODING')
    print('db_encoding',db_encoding)
    db_seg_a = os.environ.get('DB_A')
    print('db_seg_a',db_seg_a)
    db_seg_a = os.environ.get('DB_A')
    print('db_seg_a',db_seg_a)
    db_seg_b = os.environ.get('DB_B')
    print('db_seg_b',db_seg_b)
    db_seg_c = os.environ.get('DB_C')
    print('db_seg_c',db_seg_c)
    db_seg_d = os.environ.get('DB_D')
    print('db_seg_d',db_seg_d)
    if db_seg_a and db_seg_b and db_seg_c and db_seg_d:
        db_encripted_password=db_seg_a+db_seg_b+db_seg_c+db_seg_d
        print('DB_PASSWORD_ENCRYPTED',db_encripted_password)
    else:
        print('Al menos una variable no esta definida para BD')

    # Imprimir todas las variables de entorno
    for key, value in os.environ.items():
        print(f'{key}: {value}')

    if (db_dsn and db_username and db_encripted_password):
        
        # Decodificar la contraseña desde base64
        encoding = 'UTF-8'
        decoded_password_bytes = base64.b64decode(db_encripted_password.encode(encoding))
        db_password = decoded_password_bytes.decode(encoding)
        print("Variables de Entorno OK: Todas las variables de entorno están definidas.",db_dsn,db_username,db_password)
        
    else:
        print("Error: Al menos una de las variables de entorno no está definida. Por favor solicite nuevamente la edición del archivo setDomainEnv.sh")

    conexion_servicios = oracledb.connect(user=db_username, password=db_password, dsn=db_dsn, encoding =db_encoding)
    cursor = conexion_servicios.cursor()
    query1 = """UPDATE ESTATUS_PYTHON SET "ESTADO" = ' ' WHERE "SECCION" = 'SERVICIO_TDT'"""
    #print(datetime.now(),query1)
    cursor.execute(query1)
    conexion_servicios.commit()
    query2 = """UPDATE ESTATUS_PYTHON SET "ESTADO" = 'Completo' WHERE "SECCION" = 'SERVICIO_TDT' and "PROCESO"='Carga de insumos'"""
    #print(datetime.now(),query2)
    cursor.execute(query2)
    conexion_servicios.commit()
    #estimar_det()
    query2 = """UPDATE ESTATUS_PYTHON SET "ESTADO" = 'Procesando...' WHERE "SECCION" = 'SERVICIO_TDT' and "PROCESO"='Registro de datos Técnicos'"""
    #print(datetime.now(),query2)
    cursor.execute(query2)
    conexion_servicios.commit()
    #Registrando los datos tecnicos
    inicio_det = datetime.now()
    if consulta_abortar():
            abortar()
    else:
        funcion='borra registros del servicio TDT'
        borrar_servicios()
        funcion='registra los datos técnicos'
        det()
        clean_det()
        pass
    query = """UPDATE ESTATUS_PYTHON SET "ESTADO" = 'Completo' WHERE "SECCION" = 'SERVICIO_TDT' and "PROCESO"='Registro de datos Técnicos'"""
    cursor.execute(query)
    conexion_servicios.commit()
    fin_det = datetime.now()
    tiempo_det = ((fin_det)-(inicio_det)).total_seconds()
    print(datetime.now(),'Tiempo DET: ',tiempo_det)
    #Registrando los datos del RPC
    #estimar_rpc()
    query = """UPDATE ESTATUS_PYTHON SET "ESTADO" = 'Procesando...' WHERE "SECCION" = 'SERVICIO_TDT' and "PROCESO"='Registro de datos del RPC'"""
    cursor.execute(query)
    conexion_servicios.commit()
    inicio_rpc = datetime.now()
    if consulta_abortar():
        abortar()
    else:
        funcion='descarga y registra datos del RPC'
        rpc()
        clean_rpc()
        fin_rpc = datetime.now()
        tiempo_rpc = ((fin_rpc)-(inicio_rpc)).total_seconds()
        print(datetime.now(),'Tiempo RPC: ',tiempo_rpc)
    query = """UPDATE ESTATUS_PYTHON SET "ESTADO" = 'Completo' WHERE "SECCION" = 'SERVICIO_TDT' and "PROCESO"='Registro de datos del RPC'"""
    cursor.execute(query)
    conexion_servicios.commit()
    fin_rpc = datetime.now()

    #Registrando los datos de la UMCA
    #estimar_umca()
    query = """UPDATE ESTATUS_PYTHON SET "ESTADO" = 'Procesando...' WHERE "SECCION" = 'SERVICIO_TDT' and "PROCESO"='Registro de datos de la UMCA'"""
    cursor.execute(query)
    conexion_servicios.commit()
    inicio_umca = datetime.now()
    conexion_servicios.close()
    conexion_servicios = oracledb.connect(user=db_username, password=db_password, dsn=db_dsn, encoding =db_encoding)
    cursor = conexion_servicios.cursor()
    if consulta_abortar():
        abortar()
    else:
        funcion='descarga y registra datos de la umca'
        umca()
        pass
    query = """UPDATE ESTATUS_PYTHON SET "ESTADO" = 'Completo' WHERE "SECCION" = 'SERVICIO_TDT' and "PROCESO"='Registro de datos de la UMCA'"""
    cursor.execute(query)
    conexion_servicios.commit()
    fin_umca = datetime.now()

    #Registrando los datos poblacionales
    inicio_dit = datetime.now()
    query = """UPDATE ESTATUS_PYTHON SET "ESTADO" = 'Procesando...' WHERE "SECCION" = 'SERVICIO_TDT' and "PROCESO"='Procesamiento Poblacional'"""
    cursor.execute(query)
    conexion_servicios.commit()
    funcion='registra las localidades por estación'
    dit()
    funcion='suma la población cubierta'
    #Para corregir el error de la suma de poblacion haremos la suma al obtener el CSV poblacional
    #sumar_pop()
    
    fin_dit=datetime.now()
    tiempo_dit= ((fin_dit)-(inicio_dit)).total_seconds()
    query = """UPDATE ESTATUS_PYTHON SET "ESTADO" = 'Completo' WHERE "SECCION" = 'SERVICIO_TDT' and "PROCESO"='Procesamiento Poblacional'"""
    cursor.execute(query)
    conexion_servicios.commit()
    fin_dit=datetime.now()
    #Creando PNG_PARA KMZ_AC desde los archivos SHP
    estimar_png()
    query = """UPDATE ESTATUS_PYTHON SET "ESTADO" = 'Procesando...' WHERE "SECCION" = 'SERVICIO_TDT' and "PROCESO"='Procesamiento Geodésico'"""
    cursor.execute(query)
    conexion_servicios.commit()
    inicio_png = datetime.now()
    if consulta_abortar():
        abortar()
    else:
        funcion='Genera archivos PNG'
        png()
        csv_inegi()
        fin_png = datetime.now()
        tiempo_png=((fin_png)-(inicio_png)).total_seconds()
    query = """UPDATE ESTATUS_PYTHON SET "ESTADO" = 'Completo' WHERE "SECCION" = 'SERVICIO_TDT' and "PROCESO"='Procesamiento Geodésico'"""
    cursor.execute(query)
    conexion_servicios.commit()
    fin_png = datetime.now()
    #Creando KMZ_AC desde los archivos SHP
    estimar_kmz_ac()
    inicio_kmz_ac= datetime.now()
    query = """UPDATE ESTATUS_PYTHON SET "ESTADO" = 'Procesando ...' WHERE "SECCION" = 'SERVICIO_TDT' and "PROCESO"='Creación de archivos KMZ'"""
    cursor.execute(query)
    conexion_servicios.commit()
    if consulta_abortar():
        abortar()
    else:
        funcion='asigna colores a los distintivos'
        pivotes()
        #kmz_ac()
        ###Es importante aclarar que pivotes invoca la funcón kmz_ac, por lo que cuando omitimos la ejecución de pivotes debemos descomentar kmz_ac()
        
        fin_kmz_ac = datetime.now()
        tiempo_kmz_ac=((fin_kmz_ac)-(inicio_kmz_ac)).total_seconds()
    query = """UPDATE ESTATUS_PYTHON SET "ESTADO" = 'Completo' WHERE "SECCION" = 'SERVICIO_TDT' and "PROCESO"='Creación de archivos KMZ'"""
    cursor.execute(query)
    conexion_servicios.commit()
    fin_kmz_ac = datetime.now()
    #Creando KMZ_ZC como cuerpos de SHP que aun no nos entregan, emplearemos los mismos shp que para KMZ_AC y CSV del reporte de estación
    estimar_kmz_zc()
    inicio_kmz_zc= datetime.now()
    query = """UPDATE ESTATUS_PYTHON SET "ESTADO" = 'Procesando ...' WHERE "SECCION" = 'SERVICIO_TDT' and "PROCESO"='Creación de archivos KMZ'"""
    cursor.execute(query)
    conexion_servicios.commit()
    if consulta_abortar():
        abortar()
    else:
        funcion='Genera archivos KMZ-ZC'
        kmz_zc()
        funcion='Devuelve los descargables al servidor weblogc'
        borrar_y_copiar_kmz()
        query = """UPDATE ESTATUS_PYTHON SET "T_RESTANTE" = 0, "ESTADO" = 'Completo' WHERE "SECCION" = 'SERVICIO_TDT'"""
        print(datetime.now(),query)
        cursor.execute(query)
        conexion_servicios.commit()
    
    fin_kmz_zc = datetime.now()
    tiempo_kmz_zc=((fin_kmz_zc)-(inicio_kmz_zc)).total_seconds()
    #Iniciando registro estadístico
    funcion='registra valores estadisticos'
    os.chdir(work_dir+'/INSUMOS/TDT/CSV')
    files_csv = glob.glob('*.csv')
    numero_CSVs=len(files_csv)
    print(datetime.now(),numero_CSVs)
    numero_megas = estimar_megas(work_dir+'/INSUMOS/TDT')
    print(datetime.now(),numero_megas)
    os.chdir(work_dir)
    fin_fin = datetime.now()
    tiempo_total = ((fin_fin)-(inicio_det)).total_seconds()
    print(datetime.now(),'Tiempo DET: ',tiempo_det)
    if tiempo_det>0:
        k_det=float((tiempo_total-tiempo_det)/(tiempo_det))
    else:
        k_det=1
    print(datetime.now(),'K DET:', k_det )
    print(datetime.now(),'Tiempo RPC: ',tiempo_rpc)
    if (tiempo_det+tiempo_rpc)>0:
        k_rpc=float((tiempo_total-tiempo_det-tiempo_rpc)/(tiempo_det+tiempo_rpc))
    else:
        k_rpc=1
    print(datetime.now(),'K RPC: ',k_rpc)
    print(datetime.now(),'Tiempo_DIT: ',tiempo_dit)
    if (tiempo_det+tiempo_rpc+tiempo_dit)>0:
        k_dit=float((tiempo_total-tiempo_det-tiempo_rpc-tiempo_dit)/(tiempo_det+tiempo_rpc+tiempo_dit))
    else:
        k_dit=1
    print(datetime.now(),'K DIT: ',k_dit)
    print(datetime.now(),'Tiempo PNG: ',tiempo_png)
    print(datetime.now(),'Tiempo KMZ_AC: ',tiempo_kmz_ac)
    print(datetime.now(),'Tiempo KMZ_ZC: ',tiempo_kmz_zc)
    print(datetime.now(),'segundos en total: ',tiempo_total)
    if numero_megas>0:
        k= (tiempo_total/numero_megas)
    else:
        k=1
    print(datetime.now(),k)
    #proporciones de ajuste a la estimacion en proceso
    query = """UPDATE PARAMETROS SET K_DET = """+str(k_det)+""", K_RPC="""+str(k_rpc)+""", K_DIT=""" +str(k_dit)+""" WHERE "SERVICIO" = 'TDT'"""
    print(datetime.now(),query)
    cursor.execute(query)
    conexion_servicios.commit()
    query = """UPDATE ESTATUS_PYTHON SET K = """+str(k)+""" WHERE SECCION = 'SERVICIO_TDT'"""
    print(datetime.now(),query)
    cursor.execute(query)
    conexion_servicios.commit()
    
except ValueError as e:
    logging.error("Value Error: %s", e)
except Exception as e:  # Catch-all for unexpected errors
    logging.error("Unexpected Error: %s", e)
    help()
    inicio_fallo = datetime.now()
    query = """UPDATE ESTATUS_PYTHON SET "ESTADO" = 'Error' WHERE "ESTADO"!='Completo'  AND "SECCION" = 'SERVICIO_TDT'"""
    print(datetime.now(),query)
    cursor.execute(query)
    conexion_servicios.commit()
    exit()
cursor.close()
conexion_servicios.close()