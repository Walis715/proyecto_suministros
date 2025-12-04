import pandas as pd
import sqlite3
import os
from flask import Flask, render_template, redirect, url_for, request, make_response, jsonify
from selenium import webdriver
from selenium.webdriver.chrome.service import Service as ChromeService
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import TimeoutException
import time
from bs4 import BeautifulSoup
import re
from datetime import datetime
import io 

# --- CONFIGURACIÓN ---
URL_BASE = 'http://compras.bb.mun.gba.gov.ar'
URL_SUMINISTROS = URL_BASE + '/presupuesto'
CARPETA_DATOS = 'datos'
ARCHIVO_SGC = os.path.join(CARPETA_DATOS, 'SGC.txt')
ARCHIVO_GASTOS_EXCEL = os.path.join(CARPETA_DATOS, 'PED EN PRESUPUESTO CON CUOTA.XLSX')
BASE_DE_DATOS = os.path.join(CARPETA_DATOS, 'control_suministros.db')
app = Flask(__name__)

# --- VARIABLES GLOBALES ---
LISTA_DE_SUMINISTROS_OBTENIDA = []
driver_global = None
df_sgc_global = None
df_gastos_global = None

# --- FUNCIONES DE SCRAPING Y BD ---
def iniciar_sesion_y_obtener_driver():
    global driver_global
    if driver_global: return driver_global
    print("--- Abriendo navegador Chrome para iniciar sesión ---")
    try:
        service = ChromeService(executable_path='./chromedriver.exe')
        driver_global = webdriver.Chrome(service=service)
    except Exception as e:
        print(f"[ERROR CRÍTICO] No se pudo iniciar el WebDriver. Error: {e}")
        return None
    driver_global.get(URL_SUMINISTROS)
    input("\n>>> Por favor, inicia sesión en la ventana de Chrome. \n>>> Cuando termines, vuelve aquí y presiona 'Enter'...")
    return driver_global

def obtener_lista_suministros(driver):
    print("\n--- Recopilando datos de todas las páginas... ---")
    numeros_encontrados = set()
    driver.get(URL_SUMINISTROS)
    wait = WebDriverWait(driver, 20)
    try:
        while True:
            wait.until(EC.visibility_of_element_located((By.CSS_SELECTOR, "#suministros-table tbody tr")))
            primer_suministro_actual = driver.find_element(By.CSS_SELECTOR, "#suministros-table tbody tr:first-child td:nth-child(3)").text
            soup = BeautifulSoup(driver.page_source, 'html.parser')
            tabla = soup.find('table', id='suministros-table')
            if tabla:
                for fila in tabla.find('tbody').find_all('tr'):
                    celdas = fila.find_all('td')
                    if len(celdas) > 2:
                        numero = celdas[2].text.strip()
                        if numero.isdigit(): numeros_encontrados.add(numero)
            
            next_button_li = driver.find_element(By.ID, "suministros-table_next")
            if "disabled" in next_button_li.get_attribute("class"):
                print("Última página alcanzada. Fin de la recopilación.")
                break
            else:
                print(f"Datos leídos: {len(numeros_encontrados)}. Pasando a la siguiente página...")
                driver.execute_script("arguments[0].click();", next_button_li)
                wait.until(lambda d: d.find_element(By.CSS_SELECTOR, "#suministros-table tbody tr:first-child td:nth-child(3)").text != primer_suministro_actual)
    except TimeoutException:
        print("[AVISO] El tiempo de espera se agotó. Se asume que es la última página.")
    except Exception as e:
        print(f"[AVISO] Proceso de paginación terminado o con error: {e}")
    
    print(f"Recopilación finalizada. Se encontraron {len(numeros_encontrados)} suministros.")
    return list(numeros_encontrados)

def inicializar_bd():
    if not os.path.exists(CARPETA_DATOS):
        os.makedirs(CARPETA_DATOS)
    conn = sqlite3.connect(BASE_DE_DATOS)
    cursor = conn.cursor()
    cursor.execute('''CREATE TABLE IF NOT EXISTS suministros (numero TEXT PRIMARY KEY, estado TEXT NOT NULL)''')
    cursor.execute('''CREATE TABLE IF NOT EXISTS log_acciones (
                        id INTEGER PRIMARY KEY AUTOINCREMENT,
                        numero_suministro TEXT NOT NULL,
                        accion TEXT NOT NULL,
                        timestamp DATETIME NOT NULL,
                        gasto TEXT
                     )''')
    conn.commit()
    conn.close()

def registrar_accion(numero_suministro, accion, gasto=None):
    conn = sqlite3.connect(BASE_DE_DATOS)
    cursor = conn.cursor()
    cursor.execute("INSERT INTO log_acciones (numero_suministro, accion, timestamp, gasto) VALUES (?, ?, ?, ?)",
                   (numero_suministro, accion, datetime.now(), gasto))
    conn.commit()
    conn.close()

def _obtener_detalles_suministro(driver, numero, ejercicio):
    print(f"Buscando detalles para el suministro #{numero} del año {ejercicio}...")
    if not driver: return None
    url_detalle = f"{URL_BASE}/suministros/{numero}/{ejercicio}"
    driver.get(url_detalle)
    detalles = {'numero': numero, 'ejercicio': ejercicio, 'observaciones': 'No encontrado', 'importe': 'No encontrado', 'fuente_codigo': 'N/D', 'fuente_origen': 'No encontrado', 'oficina': 'No encontrado', 'jurisdiccion_codigo': 'N/D', 'jurisdiccion_nombre': 'No encontrado', 'categoria': 'No encontrado', 'pedido_anterior_ejercicio': '', 'pedido_anterior_numero': '', 'presupuesto': [], 'lista_items': [], 'archivos': [], 'gasto_unificado': 'N/D'}
    try:
        wait = WebDriverWait(driver, 10)
        wait.until(EC.visibility_of_element_located((By.XPATH, "//*[contains(text(), 'Estado Presupuestario')]")))
        soup = BeautifulSoup(driver.page_source, 'html.parser')
        def find_value_by_label_text(soup_obj, label_text):
            element = soup_obj.find(lambda tag: tag.name == 'label' and label_text in tag.get_text(separator=" ", strip=True));
            if element and element.find('strong'): return element.find('strong').get_text(strip=True)
            return "No encontrado"
        fuente_raw = find_value_by_label_text(soup, "Fuente de financiamiento")
        if fuente_raw != "No encontrado" and '-' in fuente_raw: parts = fuente_raw.split('-', 1); detalles['fuente_codigo'] = parts[0].strip(); detalles['fuente_origen'] = parts[1].strip()
        else: detalles['fuente_origen'] = fuente_raw
        jurisdiccion_raw = find_value_by_label_text(soup, "Jurisdicción")
        if jurisdiccion_raw != "No encontrado" and '-' in jurisdiccion_raw: parts = jurisdiccion_raw.split('-', 1); detalles['jurisdiccion_codigo'] = parts[0].strip(); detalles['jurisdiccion_nombre'] = parts[1].strip()
        else: detalles['jurisdiccion_nombre'] = jurisdiccion_raw
        detalles['oficina'] = find_value_by_label_text(soup, "N° de oficina"); detalles['categoria'] = find_value_by_label_text(soup, "Categoría Programatica"); detalles['observaciones'] = find_value_by_label_text(soup, "Observaciones"); detalles['importe'] = find_value_by_label_text(soup, "Importe")
        pedido_anterior_label = soup.find('label', string=re.compile(r'Ejercicio y número del pedido anterior'))
        if pedido_anterior_label:
            form_controls = pedido_anterior_label.find_next_sibling('div').find_all('div', class_='form-control')
            if len(form_controls) == 2: detalles['pedido_anterior_ejercicio'] = form_controls[0].get_text(strip=True); detalles['pedido_anterior_numero'] = form_controls[1].get_text(strip=True)
        adjuntos_header = soup.find('h4', string='Archivos Adjuntos')
        if adjuntos_header:
            panel_adjuntos = adjuntos_header.find_parent('div', class_='panel');
            if panel_adjuntos:
                for link in panel_adjuntos.find_all('a'):
                    nombre_archivo = link.get_text(strip=True); url_archivo = link.get('href')
                    if nombre_archivo and url_archivo: url_completa = URL_BASE + url_archivo if url_archivo.startswith('/') else url_archivo; detalles['archivos'].append({'nombre': nombre_archivo, 'url': url_completa})
        presupuesto_header = soup.find('h4', string='Estado Presupuestario')
        if presupuesto_header:
            tabla_presupuesto = presupuesto_header.find_parent('div', class_='panel').find('table')
            if tabla_presupuesto:
                for fila in tabla_presupuesto.find_all('tr')[1:]:
                    celdas = [td.get_text(strip=True) for td in fila.find_all('td')];
                    if len(celdas) >= 6: detalles['presupuesto'].append(dict(zip(['inciso', 'p_principal', 'p_parcial', 'denominacion', 'importe', 'saldo'], celdas)))
        if detalles['presupuesto']:
            primer_item = detalles['presupuesto'][0]
            gasto_str = f"{primer_item['inciso']}.{primer_item['p_principal']}.{primer_item['p_parcial']}.0"
            detalles['gasto_unificado'] = gasto_str
        tablas_items = soup.find_all('table', id='suministros-table')
        if tablas_items:
            tabla_items = tablas_items[-1]
            for fila in tabla_items.find('tbody').find_all('tr'):
                celdas = [td.get_text(strip=True) for td in fila.find_all('td')]
                if 'TOTAL' not in celdas[0]:
                    if len(celdas) == 5: detalles['lista_items'].append(dict(zip(['cantidad', 'unidad', 'descripcion', 'costo_unitario', 'subtotal'], celdas)))
    except Exception as e:
        print(f"No se pudieron extraer todos los detalles para {numero}/{ejercicio}: {e}")
        return None 
    return detalles

def _limpiar_y_convertir_importe(importe_str):
    if not isinstance(importe_str, str) or importe_str == 'No encontrado':
        return 0.0
    try:
        numero_limpio = importe_str.replace('$', '').replace('.', '').replace(',', '.').strip()
        return float(numero_limpio)
    except (ValueError, TypeError):
        return 0.0

def _obtener_datos_comparativos(fecha_inicio, fecha_fin, tipo_gasto='publicidad'):
    print(f"--- [MODO RÁPIDO V2] Iniciando recopilación para reporte '{tipo_gasto}' ({fecha_inicio} a {fecha_fin}) ---")

    conn = sqlite3.connect(BASE_DE_DATOS)
    df_aprobados = pd.read_sql_query(f"""
        SELECT 
            strftime('%Y-%m-%d %H:%M', timestamp) as fecha_aprobacion,
            numero_suministro,
            gasto
        FROM log_acciones
        WHERE accion = 'Aprobado' AND DATE(timestamp) BETWEEN '{fecha_inicio}' AND '{fecha_fin}'
    """, conn)
    conn.close()

    if df_aprobados.empty:
        print("No se encontraron suministros aprobados en la base de datos para este período.")
        return []

    df_aprobados['gasto'] = df_aprobados['gasto'].str.strip()
    if tipo_gasto == 'publicidad':
        df_filtrado = df_aprobados[df_aprobados['gasto'] == '3.6.1.0'].copy()
    else:
        df_filtrado = df_aprobados[df_aprobados['gasto'] != '3.6.1.0'].copy()

    if df_filtrado.empty:
        print(f"No se encontraron suministros aprobados del tipo '{tipo_gasto}' en el período.")
        return []
    
    print(f"Se encontraron {len(df_filtrado)} suministros. Cruzando con SGC.txt...")

    df_filtrado.rename(columns={'numero_suministro': 'Número'}, inplace=True)
    
    # --- INICIO DE LA MODIFICACIÓN 1: Añadimos 'Categoria_Prog' ---
    columnas_sgc = ['Número', 'Ejercicio', 'Monto', 'Nombre_Jurisdicción', 'Caratula', 
                    'Pedido_Anterior_Numero', 'Pedido_Anterior_Ejercicio', 'Categoria_Prog']
    
    df_reporte = pd.merge(df_filtrado, df_sgc_global[columnas_sgc], on='Número', how='left')
    
    df_reporte['Pedido_Anterior_Numero'] = df_reporte['Pedido_Anterior_Numero'].str.strip().fillna('')
    df_reporte['importe_actual_num'] = df_reporte['Monto'].str.replace('$', '').str.replace('.', '', regex=False).str.replace(',', '.', regex=False).astype(float)

    df_montos_anteriores = df_sgc_global[['Número', 'Monto']].copy()
    df_montos_anteriores.rename(columns={'Monto': 'importe_anterior_str'}, inplace=True)
    
    df_reporte = pd.merge(
        df_reporte, df_montos_anteriores,
        left_on='Pedido_Anterior_Numero', right_on='Número',
        how='left', suffixes=('', '_drop')
    ).drop('Número_drop', axis=1) # Limpiamos la columna duplicada del merge
    
    df_reporte['importe_anterior_num'] = df_reporte['importe_anterior_str'].str.replace('$', '').str.replace('.', '', regex=False).str.replace(',', '.', regex=False).fillna('0').astype(float)

    import numpy as np
    df_reporte['variacion'] = np.where(
        df_reporte['importe_anterior_num'] > 0,
        ((df_reporte['importe_actual_num'] - df_reporte['importe_anterior_num']) / df_reporte['importe_anterior_num']) * 100,
        np.nan
    )
    
    df_reporte['variacion_str'] = df_reporte['variacion'].apply(lambda x: f"{x:+.2f}%" if pd.notna(x) else 'N/A')

    # --- INICIO DE LA MODIFICACIÓN 2: Preparamos el diccionario final LIMPIO y ORDENADO ---
    df_final_reporte = pd.DataFrame({
        'fecha_aprobacion': df_reporte['fecha_aprobacion'],
        'numero_aprobado': df_reporte['Número'],
        'ejercicio_aprobado': df_reporte['Ejercicio'],
        'importe_aprobado': df_reporte['Monto'],
        'gasto': df_reporte['gasto'],
        'categoria_programatica': df_reporte['Categoria_Prog'],
        'jurisdiccion': df_reporte['Nombre_Jurisdicción'],
        'observaciones_aprobado': df_reporte['Caratula'],
        'numero_anterior': df_reporte['Pedido_Anterior_Numero'],
        'ejercicio_anterior': df_reporte['Pedido_Anterior_Ejercicio'],
        'importe_anterior': df_reporte['importe_anterior_str'],
        'variacion': df_reporte['variacion_str']
    })

    df_final_reporte.fillna('N/A', inplace=True)

    datos_reporte = df_final_reporte.to_dict(orient='records')
    
    print("--- Recopilación de datos finalizada en segundos. ---")
    return datos_reporte


# --- RUTAS DE LA APLICACIÓN ---
@app.route('/')
def index():
    search_numero = request.args.get('filtro_numero', '').strip()
    search_caratula = request.args.get('filtro_caratula', '').strip()
    search_jurisdiccion = request.args.get('filtro_jurisdiccion', '').strip()
    search_categoria = request.args.get('filtro_categoria', '').strip()
    search_gasto = request.args.get('filtro_gasto', '').strip()
    sort_by = request.args.get('sort_by', 'Número') 
    order = request.args.get('order', 'desc')
    search_values = {'numero': search_numero, 'caratula': search_caratula, 'jurisdiccion': search_jurisdiccion, 'categoria': search_categoria, 'gasto': search_gasto}

    if not LISTA_DE_SUMINISTROS_OBTENIDA: return "Por favor, reinicia el programa."
    conn = sqlite3.connect(BASE_DE_DATOS)
    cursor = conn.cursor()
    cursor.execute("SELECT numero FROM suministros")
    numeros_vistos = set(row[0] for row in cursor.fetchall())
    for num in LISTA_DE_SUMINISTROS_OBTENIDA:
        if num not in numeros_vistos:
            cursor.execute("INSERT OR IGNORE INTO suministros (numero, estado) VALUES (?, ?)", (num, 'Nuevo'))
    conn.commit()
    
    df_filtrado = df_sgc_global[df_sgc_global['Número'].isin(LISTA_DE_SUMINISTROS_OBTENIDA)]
    
    df_gastos_subset = df_gastos_global[['Número', 'GASTO', 'Credito Disp.']]
    df_con_gasto = pd.merge(df_filtrado, df_gastos_subset, on='Número', how='left')
    
    df_estados = pd.read_sql_query("SELECT * FROM suministros", conn)
    df_final = pd.merge(df_con_gasto, df_estados, left_on='Número', right_on='numero', how='left')
    
    df_final['estado'] = df_final['estado'].fillna('Visto')
    
    df_final.rename(columns={
        'Fecha_Pedido': 'Fecha_Mod',
        'Categoria_Prog': 'Categoria',
        'Código_FF': 'Fuente'
    }, inplace=True)

    if 'GASTO' in df_final.columns:
        df_final.rename(columns={'GASTO': 'Gasto'}, inplace=True)
        df_final['Gasto'] = df_final['Gasto'].fillna('---')
    else:
        df_final['Gasto'] = 'Error de Unión'
        
    if 'Credito Disp.' in df_final.columns:
        df_final.rename(columns={'Credito Disp.': 'Saldo'}, inplace=True)
        # Convertir a numérico para poder formatear, manejando errores
        df_final['Saldo_num'] = pd.to_numeric(df_final['Saldo'], errors='coerce')
        # Formatear como moneda, y dejar '---' si no es un número
        df_final['Saldo'] = df_final['Saldo_num'].apply(lambda x: f"${x:,.2f}" if pd.notna(x) else '---')
    else:
        df_final['Saldo'] = 'Error de Unión'

    counts = {'nuevos': 0, 'vistos': 0, 'total': 0} 
    if not df_final.empty:
        status_counts = df_final['estado'].value_counts().to_dict()
        counts['nuevos'] = status_counts.get('Nuevo', 0)
        counts['vistos'] = status_counts.get('Visto', 0)
        counts['total'] = counts['nuevos'] + counts['vistos']

    if search_numero: df_final = df_final[df_final['Número'].str.contains(search_numero, case=False, na=False)]
    if search_caratula: df_final = df_final[df_final['Caratula'].str.contains(search_caratula, case=False, na=False)]
    if search_jurisdiccion: df_final = df_final[df_final['Nombre_Jurisdicción'].str.contains(search_jurisdiccion, case=False, na=False)]
    if search_categoria: df_final = df_final[df_final['Categoria'].astype(str).str.contains(search_categoria, case=False, na=False)]
    if search_gasto: df_final = df_final[df_final['Gasto'].astype(str).str.contains(search_gasto, case=False, na=False)]

    df_final['Número_num'] = pd.to_numeric(df_final['Número'], errors='coerce')
    df_final['Fecha_Mod_dt'] = pd.to_datetime(df_final['Fecha_Mod'], dayfirst=True, errors='coerce')
    sort_map = {'Número': 'Número_num', 'Fecha_Mod': 'Fecha_Mod_dt'}
    secondary_sort_column = sort_map.get(sort_by, 'Número_num')
    is_secondary_ascending = order == 'asc'
    df_final = df_final.sort_values(by=['estado', secondary_sort_column], ascending=[True, is_secondary_ascending])
    
    columnas_a_mostrar = ['Número', 'Caratula', 'Monto', 'Nombre_Jurisdicción', 'Categoria', 'Gasto', 'Fuente', 'Saldo', 'Fecha_Mod', 'Referente', 'estado', 'Ejercicio']
    
    columnas_existentes = [col for col in columnas_a_mostrar if col in df_final.columns]
    lista_suministros = df_final[columnas_existentes].to_dict(orient='records')
    conn.close()

    sort_info = {'by': sort_by, 'order': order}
    next_order = 'desc' if order == 'asc' else 'asc'
    
    return render_template('index.html', suministros=lista_suministros, search_values=search_values, sort_info=sort_info, next_order=next_order, counts=counts)


@app.route('/marcar_visto/<numero_suministro>')
def marcar_visto(numero_suministro):
    conn = sqlite3.connect(BASE_DE_DATOS)
    cursor = conn.cursor()
    cursor.execute("UPDATE suministros SET estado = 'Visto' WHERE numero = ?", (numero_suministro,))
    conn.commit()
    conn.close()
    registrar_accion(numero_suministro, 'Visto')
    filter_args = request.args.to_dict()
    return redirect(url_for('index', **filter_args))


@app.route('/suministro/<numero>/<ejercicio>')
def detalle_suministro(numero, ejercicio):
    driver = iniciar_sesion_y_obtener_driver()
    
    detalles_actual = _obtener_detalles_suministro(driver, numero, ejercicio)
    if not detalles_actual:
        return "Error al obtener los detalles del suministro."

    detalles_anterior = None
    num_anterior = detalles_actual.get('pedido_anterior_numero')
    eje_anterior = detalles_actual.get('pedido_anterior_ejercicio')
    
    if num_anterior and eje_anterior:
        print(f"Encontrado pedido anterior: {num_anterior}/{eje_anterior}. Obteniendo sus detalles...")
        detalles_anterior = _obtener_detalles_suministro(driver, num_anterior, eje_anterior)

    variacion = {'valor': 0, 'texto': 'No se puede calcular'}
    if detalles_anterior:
        importe_actual_float = _limpiar_y_convertir_importe(detalles_actual.get('importe'))
        importe_anterior_float = _limpiar_y_convertir_importe(detalles_anterior.get('importe'))
        if importe_anterior_float > 0:
            diferencia = importe_actual_float - importe_anterior_float
            porcentaje = (diferencia / importe_anterior_float) * 100
            variacion['valor'] = round(porcentaje, 2)
            variacion['texto'] = f"{porcentaje:+.2f}%"
        else:
            variacion['texto'] = "El importe anterior es cero."

    return render_template('detalle.html', 
                           detalles_actual=detalles_actual, 
                           detalles_anterior=detalles_anterior,
                           variacion=variacion)


@app.route('/comparar/<numero>/<ejercicio>')
def comparar_suministro(numero, ejercicio):
    driver = iniciar_sesion_y_obtener_driver()
    if not driver:
        return "Error crítico: no se pudo iniciar el navegador."
    detalles_actual = _obtener_detalles_suministro(driver, numero, ejercicio)
    if not detalles_actual:
        return f"No se pudieron encontrar los detalles para el suministro actual {numero}/{ejercicio}."
    detalles_anterior = None
    num_anterior = detalles_actual.get('pedido_anterior_numero')
    eje_anterior = detalles_actual.get('pedido_anterior_ejercicio')
    
    if num_anterior and eje_anterior:
        print(f"Encontrado pedido anterior: {num_anterior}/{eje_anterior}. Obteniendo sus detalles...")
        detalles_anterior = _obtener_detalles_suministro(driver, num_anterior, eje_anterior)
    else:
        print("No se encontró información de un pedido anterior.")

    variacion = {'valor': 0, 'texto': 'No se puede calcular'}
    importe_actual_float = _limpiar_y_convertir_importe(detalles_actual.get('importe'))
    
    if detalles_anterior:
        importe_anterior_float = _limpiar_y_convertir_importe(detalles_anterior.get('importe'))
        if importe_anterior_float > 0:
            diferencia = importe_actual_float - importe_anterior_float
            porcentaje = (diferencia / importe_anterior_float) * 100
            variacion['valor'] = round(porcentaje, 2)
            variacion['texto'] = f"{porcentaje:+.2f}%"
        else:
            variacion['texto'] = "El importe anterior es cero."
    
    return render_template('comparar.html', 
                           actual=detalles_actual, 
                           anterior=detalles_anterior,
                           variacion=variacion)


@app.route('/publicidad')
def vista_publicidad():
    conn = sqlite3.connect(BASE_DE_DATOS)
    df_filtrado = df_sgc_global[df_sgc_global['Número'].isin(LISTA_DE_SUMINISTROS_OBTENIDA)]
    df_gastos_subset = df_gastos_global[['Número', 'GASTO']]
    df_con_gasto = pd.merge(df_filtrado, df_gastos_subset, on='Número', how='left')
    
    df_publicidad = df_con_gasto[df_con_gasto['GASTO'] == '3.6.1.0'].copy()
    
    df_publicidad.rename(columns={
        'Fecha_Pedido': 'Fecha_Mod',
        'GASTO': 'Gasto'
    }, inplace=True)
    
    df_publicidad['Número_num'] = pd.to_numeric(df_publicidad['Número'], errors='coerce')
    df_publicidad.sort_values(by='Número_num', ascending=False, inplace=True)
    
    columnas_a_mostrar = ['Número', 'Caratula', 'Monto', 'Nombre_Jurisdicción', 'Gasto', 'Fecha_Mod', 'Ejercicio']
    columnas_existentes = [col for col in columnas_a_mostrar if col in df_publicidad.columns]
    lista_suministros = df_publicidad[columnas_existentes].to_dict(orient='records')
    conn.close()

    return render_template('publicidad.html', suministros=lista_suministros)


@app.route('/accionar/<string:numero>/<string:ejercicio>', methods=['POST'])
def accionar_suministro(numero, ejercicio):
    accion = request.form.get('accion')
    observaciones_texto = request.form.get('observaciones')

    # --- INICIO DE LA NUEVA CAPTURA DE GASTO ---
    gasto_actual = 'N/D' # Empezamos con un valor por defecto
    print(f"--- Buscando GASTO para Suministro #{numero} ---")
    
    # Verificamos que las columnas necesarias existan en el DataFrame del Excel
    if 'Número' in df_gastos_global.columns and 'GASTO' in df_gastos_global.columns:
        # Buscamos la fila que coincide con el número de suministro
        fila = df_gastos_global[df_gastos_global['Número'] == numero]
        
        if not fila.empty:
            # Si encontramos la fila, extraemos el valor de la columna GASTO
            gasto_capturado = fila['GASTO'].iloc[0]
            if pd.notna(gasto_capturado): # Verificamos que no esté vacío
                gasto_actual = str(gasto_capturado).strip()
                print(f"-> ¡Éxito! Gasto encontrado: '{gasto_actual}'")
            else:
                print(f"-> [AVISO] Se encontró el suministro, pero la celda de GASTO está vacía.")
        else:
            print(f"-> [AVISO] No se encontró el Suministro #{numero} en el archivo Excel en este momento.")
    else:
        print(f"-> [ERROR CRÍTICO] Las columnas 'Número' y/o 'GASTO' no se encuentran en el archivo Excel.")
        print(f"   Columnas disponibles: {df_gastos_global.columns.tolist()}")
    # --- FIN DE LA NUEVA CAPTURA DE GASTO ---


    print(f"Iniciando acción '{accion}' para el suministro #{numero} con GASTO: '{gasto_actual}'")
    driver = iniciar_sesion_y_obtener_driver()
    if not driver: return "Error al obtener el driver de Selenium."
    url_detalle = f"{URL_BASE}/suministros/{numero}/{ejercicio}"
    driver.get(url_detalle)
    try:
        wait = WebDriverWait(driver, 10)
        wait.until(EC.presence_of_element_located((By.NAME, 'aprobar')))
        
        observaciones_box = driver.find_element(By.NAME, 'observaciones')
        observaciones_box.send_keys(observaciones_texto)
        time.sleep(1)

        if accion == 'aprobar':
            boton = driver.find_element(By.NAME, 'aprobar')
            registrar_accion(numero, 'Aprobado', gasto=gasto_actual)
        elif accion == 'desaprobar':
            boton = driver.find_element(By.NAME, 'desaprobar')
            registrar_accion(numero, 'Rechazado', gasto=gasto_actual)
        else:
            return "Acción no válida."
        
        driver.execute_script("arguments[0].click();", boton)
        print(f"¡Acción '{accion}' ejecutada para el suministro #{numero}!")
        time.sleep(2)
        global LISTA_DE_SUMINISTROS_OBTENIDA
        if numero in LISTA_DE_SUMINISTROS_OBTENIDA:
            LISTA_DE_SUMINISTROS_OBTENIDA.remove(numero)
    except Exception as e:
        print(f"Error al ejecutar la acción: {e}")
    filter_args = request.args.to_dict()
    return redirect(url_for('index', **filter_args))

@app.route('/reporte')
def reporte():
    today = datetime.now().strftime('%Y-%m-%d')
    fecha_inicio = request.args.get('fecha_inicio', today)
    fecha_fin = request.args.get('fecha_fin', today)
    conn = sqlite3.connect(BASE_DE_DATOS)
    cursor = conn.cursor()
    query_detalle = """
        SELECT numero_suministro, accion, strftime('%Y-%m-%d %H:%M:%S', timestamp) as fecha
        FROM log_acciones
        WHERE DATE(timestamp) BETWEEN ? AND ?
        ORDER BY timestamp DESC
    """
    cursor.execute(query_detalle, (fecha_inicio, fecha_fin))
    acciones_detalle = cursor.fetchall()
    query_resumen = """
        SELECT accion, COUNT(*) as total
        FROM log_acciones
        WHERE DATE(timestamp) BETWEEN ? AND ?
        GROUP BY accion
    """
    cursor.execute(query_resumen, (fecha_inicio, fecha_fin))
    resumen_raw = cursor.fetchall()
    resumen_final = {'Aprobado': 0, 'Rechazado': 0, 'Visto': 0}
    for accion, total in resumen_raw:
        resumen_final[accion] = total
    conn.close()
    return render_template('reporte.html', 
                           acciones=acciones_detalle, 
                           resumen=resumen_final, 
                           fecha_inicio=fecha_inicio, 
                           fecha_fin=fecha_fin)


@app.route('/reporte_publicidad')
def reporte_publicidad():
    today = datetime.now().strftime('%Y-%m-%d')
    fecha_inicio = request.args.get('fecha_inicio', today)
    fecha_fin = request.args.get('fecha_fin', today)
    datos_reporte = _obtener_datos_comparativos(fecha_inicio, fecha_fin, tipo_gasto='publicidad')
    return render_template('reporte_aprobados.html', 
                           reporte=datos_reporte,
                           fecha_inicio=fecha_inicio,
                           fecha_fin=fecha_fin)


@app.route('/reporte_general')
def reporte_general():
    today = datetime.now().strftime('%Y-%m-%d')
    fecha_inicio = request.args.get('fecha_inicio', today)
    fecha_fin = request.args.get('fecha_fin', today)
    datos_reporte = _obtener_datos_comparativos(fecha_inicio, fecha_fin, tipo_gasto='general')
    return render_template('reporte_aprobados_general.html', 
                           reporte=datos_reporte,
                           fecha_inicio=fecha_inicio,
                           fecha_fin=fecha_fin)


@app.route('/exportar_publicidad')
def exportar_publicidad():
    today = datetime.now().strftime('%Y-%m-%d')
    fecha_inicio = request.args.get('fecha_inicio', today)
    fecha_fin = request.args.get('fecha_fin', today)
    datos_reporte = _obtener_datos_comparativos(fecha_inicio, fecha_fin, tipo_gasto='publicidad')
    
    if not datos_reporte:
        return "No hay datos para exportar.", 404

    df = pd.DataFrame(datos_reporte)
    
    # Reordenamos las columnas según tu especificación final
    column_order = [
        'fecha_aprobacion', 'numero_aprobado', 'ejercicio_aprobado', 'importe_aprobado',
        'gasto', 'categoria_programatica', 'jurisdiccion', 'observaciones_aprobado',
        'numero_anterior', 'ejercicio_anterior', 'importe_anterior', 'variacion'
    ]
    df = df[column_order]

    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='xlsxwriter') as writer:
        df.to_excel(writer, index=False, sheet_name='Reporte Publicidad')
        for column in df:
            column_length = max(df[column].astype(str).map(len).max(), len(column))
            col_idx = df.columns.get_loc(column)
            writer.sheets['Reporte Publicidad'].set_column(col_idx, col_idx, column_length + 2)
    output.seek(0)
    filename = f"ReportePublicidad_{fecha_inicio}_a_{fecha_fin}.xlsx"
    response = make_response(output.read())
    response.headers["Content-Disposition"] = f"attachment; filename={filename}"
    response.headers["Content-type"] = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    return response


@app.route('/exportar_general')
def exportar_general():
    today = datetime.now().strftime('%Y-%m-%d')
    fecha_inicio = request.args.get('fecha_inicio', today)
    fecha_fin = request.args.get('fecha_fin', today)
    datos_reporte = _obtener_datos_comparativos(fecha_inicio, fecha_fin, tipo_gasto='general')

    if not datos_reporte:
        return "No hay datos para exportar.", 404
        
    df = pd.DataFrame(datos_reporte)
    
    # Reordenamos las columnas según tu especificación final
    column_order = [
        'fecha_aprobacion', 'numero_aprobado', 'ejercicio_aprobado', 'importe_aprobado',
        'gasto', 'categoria_programatica', 'jurisdiccion', 'observaciones_aprobado',
        'numero_anterior', 'ejercicio_anterior', 'importe_anterior', 'variacion'
    ]
    df = df[column_order]

    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='xlsxwriter') as writer:
        df.to_excel(writer, index=False, sheet_name='Reporte General')
        for column in df:
            column_length = max(df[column].astype(str).map(len).max(), len(column))
            col_idx = df.columns.get_loc(column)
            writer.sheets['Reporte General'].set_column(col_idx, col_idx, column_length + 2)
    output.seek(0)
    filename = f"ReporteGeneral_{fecha_inicio}_a_{fecha_fin}.xlsx"
    response = make_response(output.read())
    response.headers["Content-Disposition"] = f"attachment; filename={filename}"
    response.headers["Content-type"] = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    return response


# --- BLOQUE DE EJECUCIÓN PRINCIPAL ---
if __name__ == "__main__":
    inicializar_bd()
    
    try:
        print("--- Precargando SGC.txt en memoria... ---")
        df_sgc_global = pd.read_csv(ARCHIVO_SGC, delimiter='|', encoding='utf-8', dtype=str)
        print("¡SGC.txt listo!")
    except FileNotFoundError:
        print(f"[ERROR CRÍTICO] No se encontró el archivo '{ARCHIVO_SGC}'. Asegúrate de que está en la carpeta '{CARPETA_DATOS}'.")
        exit()

    try:
        print(f"--- Precargando {os.path.basename(ARCHIVO_GASTOS_EXCEL)} en memoria... ---")
        df_gastos_global = pd.read_excel(ARCHIVO_GASTOS_EXCEL, sheet_name='CUOTA', dtype=str)
        df_gastos_global.drop_duplicates(subset=['Número'], keep='first', inplace=True)
        print(f"¡{os.path.basename(ARCHIVO_GASTOS_EXCEL)} listo y sin duplicados!")
    except FileNotFoundError:
        print(f"[ERROR CRÍTICO] No se encontró el archivo '{os.path.basename(ARCHIVO_GASTOS_EXCEL)}'. Asegúrate de que está en la carpeta '{CARPETA_DATOS}'.")
        exit()
    
    df_sgc_global['Número'] = df_sgc_global['Número'].astype(str).str.strip()
    df_gastos_global['Número'] = df_gastos_global['Número'].astype(str).str.strip()

    driver = iniciar_sesion_y_obtener_driver()
    if driver:
        LISTA_DE_SUMINISTROS_OBTENIDA = obtener_lista_suministros(driver)
        if LISTA_DE_SUMINISTROS_OBTENIDA:
            print("\n--- Datos cargados. Iniciando servidor web. ---")
            print("Ahora puedes abrir tu navegador e ir a: http://127.0.0.1:5000")
            app.run(host="0.0.0.0", port=5000)
        else:
            print("\n--- No se obtuvieron datos. El servidor no se iniciará. ---")
            driver.quit()
    else:
        print("\n--- Fallo al iniciar el navegador. El programa terminará. ---")
