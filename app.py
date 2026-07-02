# =============================================================================
# Herramienta de Conciliación Automática - Grupo Frutioro SPR de RL
# =============================================================================
# Este archivo contiene todo el código necesario para ejecutar la aplicación web.
# Más adelante te enseñaré cómo guardar este texto en tu computadora y ejecutarlo.

import streamlit as st
import pandas as pd
import pdfplumber
import re
from datetime import datetime, timedelta
import numpy as np
from scipy.optimize import linear_sum_assignment
import io

# =============================================================================
# CONFIGURACIÓN VISUAL Y DE PÁGINA (Reglas de Diseño)
# =============================================================================
st.set_page_config(
    page_title="Conciliación - Frutioro",
    layout="wide",
    initial_sidebar_state="collapsed"
)

# Inyectamos CSS (estilos visuales) para cumplir con el diseño corporativo serio
st.markdown("""
    <style>
        /* Tipografía y fondo general */
        html, body, [class*="css"]  {
            font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, Helvetica, Arial, sans-serif;
            background-color: #F8F9FA;
        }
        
        /* Colores corporativos y de estado */
        :root {
            --azul-corporativo: #003366;
            --verde-exacto: #28a745;
            --ambar-tolerancia: #ffc107;
            --rojo-sin-conciliar: #dc3545;
        }

        /* Títulos */
        .titulo-principal {
            color: var(--azul-corporativo);
            font-size: 2.2rem;
            font-weight: 700;
            margin-bottom: 0px;
            padding-bottom: 0px;
        }
        .subtitulo {
            color: #495057;
            font-size: 1.2rem;
            font-weight: 500;
            margin-top: 0px;
            margin-bottom: 0px;
        }
        .tercer-nivel {
            color: #6c757d;
            font-size: 1rem;
            font-weight: 400;
            margin-top: 0px;
            margin-bottom: 30px;
        }

        /* Tarjetas (Cards) para el Dashboard */
        .metric-card {
            background-color: white;
            border: 1px solid #dee2e6;
            border-radius: 8px;
            padding: 20px;
            box-shadow: 0 2px 4px rgba(0,0,0,0.02);
            text-align: center;
        }
        .metric-value {
            font-size: 2rem;
            font-weight: 700;
            color: var(--azul-corporativo);
        }
        .metric-label {
            font-size: 0.9rem;
            color: #6c757d;
            text-transform: uppercase;
            letter-spacing: 0.5px;
        }
    </style>
""", unsafe_allow_html=True)


# =============================================================================
# LÓGICA DE EXTRACCIÓN DE DATOS (Parsers)
# =============================================================================

def limpiar_monto(texto):
    """Convierte un texto como '$ 11,300.00' a un número decimal (float)."""
    if pd.isna(texto) or texto == "":
        return 0.0
    texto = str(texto).replace('$', '').replace(',', '').strip()
    try:
        return float(texto)
    except ValueError:
        return 0.0

def procesar_pdf_banco(archivo_pdf):
    """Lee el PDF de BBVA y extrae los movimientos a una tabla."""
    movimientos = []
    
    # Expresión regular para buscar líneas que empiecen con una fecha DD-MM
    patron_fecha = re.compile(r'^(\d{2}-\d{2})\s+(.+)')
    año_actual = datetime.now().year # Usamos el año actual ya que el PDF no lo trae
    
    with pdfplumber.open(archivo_pdf) as pdf:
        for pagina in pdf.pages:
            texto = pagina.extract_text()
            if not texto:
                continue
                
            lineas = texto.split('\n')
            for i, linea in enumerate(lineas):
                match = patron_fecha.match(linea)
                if match:
                    fecha_str = match.group(1)
                    resto_linea = match.group(2)
                    
                    # Intentar convertir la fecha
                    try:
                        fecha = datetime.strptime(f"{fecha_str}-{año_actual}", "%d-%m-%Y")
                    except ValueError:
                        continue # Si falla, no es una fila válida
                    
                    # Extraer montos buscando patrones de números al final de la línea
                    # Buscamos números con formato 1,234.56
                    patron_montos = re.findall(r'[\d,]+\.\d{2}', resto_linea)
                    
                    cargo = 0.0
                    abono = 0.0
                    
                    # Lógica simple: si hay 2 montos, usualmente el primero es cargo/abono y el segundo saldo
                    # Si la línea tiene la palabra "ABONO" o el contexto lo dice (requeriría un análisis más profundo de columnas exactas)
                    # Para este MVP, asumiremos que intentamos separar por espacios si el PDF lo permite.
                    # En un caso real con BBVA, las columnas tienen posiciones fijas. Usaremos un approach heurístico:
                    
                    # Como no tenemos el PDF real para medir posiciones, asumiremos que el último número es saldo,
                    # el penúltimo es Cargo o Abono. 
                    if len(patron_montos) >= 2:
                        monto_operacion = limpiar_monto(patron_montos[-2])
                        # Determinar si es cargo o abono basado en un patrón básico (en BBVA los cargos suelen ir antes)
                        # Por ahora lo asignaremos a Cargo a menos que el concepto diga lo contrario, 
                        # o el usuario modifique la regla.
                        # *NOTA TÉCNICA*: Para producción real, aquí se usaría pdfplumber `extract_words()` 
                        # comprobando la coordenada 'x0' de la palabra para saber si cayó en la columna Cargo o Abono.
                        
                        # Simulación basada en texto:
                        concepto = resto_linea.replace(patron_montos[-1], '').replace(patron_montos[-2], '').strip()
                        
                        # Asignación temporal de prueba (se debe ajustar viendo un PDF real)
                        cargo = monto_operacion # Por defecto asume cargo
                    else:
                        concepto = resto_linea.strip()
                        
                    movimientos.append({
                        'Fecha': fecha,
                        'Concepto': concepto,
                        'Cargo': cargo,
                        'Abono': abono,
                        'Origen': 'Banco'
                    })
    
    df = pd.DataFrame(movimientos)
    return df

def procesar_excel_erp(archivo_excel):
    """Lee el Excel del ERP, encuentra la cabecera dinámica y limpia los datos."""
    # Leer sin cabeceras primero para encontrar la fila correcta
    df_raw = pd.read_excel(archivo_excel, header=None)
    
    fila_header = -1
    for i, fila in df_raw.iterrows():
        # Buscamos la fila que contenga la palabra 'Fecha' (ignorando mayúsculas/minúsculas)
        if any(str(celda).strip().lower() == 'fecha' for celda in fila):
            fila_header = i
            break
            
    if fila_header == -1:
        raise ValueError("No se encontró una fila de encabezados que contenga la columna 'Fecha' en el Excel.")
        
    # Re-leer usando la fila encontrada como encabezado
    df = pd.read_excel(archivo_excel, header=fila_header)
    
    # Limpiar nombres de columnas (quitar espacios extra)
    df.columns = [str(c).strip() for c in df.columns]
    
    # Convertir fechas
    df['Fecha'] = pd.to_datetime(df['Fecha'], errors='coerce')
    
    # Limpiar montos
    if 'Egresos' in df.columns:
        df['Egresos'] = df['Egresos'].apply(limpiar_monto)
    else:
        df['Egresos'] = 0.0
        
    if 'Ingresos' in df.columns:
        df['Ingresos'] = df['Ingresos'].apply(limpiar_monto)
    else:
        df['Ingresos'] = 0.0
        
    # Eliminar filas donde la fecha sea nula (suelen ser totales o filas vacías al final)
    df = df.dropna(subset=['Fecha'])
    df['Origen'] = 'ERP'
    
    return df


# =============================================================================
# MOTOR DE CONCILIACIÓN (Algoritmo Húngaro / Bipartite Matching)
# =============================================================================

def conciliar_datasets(df_banco, df_erp):
    """
    Ejecuta el algoritmo de asignación óptima para emparejar movimientos.
    Retorna dataframes etiquetados.
    """
    if df_banco.empty or df_erp.empty:
        return df_banco, df_erp
        
    # Separar en listas de diccionarios para procesamiento iterativo
    banco_records = df_banco.to_dict('records')
    erp_records = df_erp.to_dict('records')
    
    # Guardaremos los resultados aquí
    resultados = []
    
    # 1. Emparejar Cargos (Banco) vs Egresos (ERP)
    cargos_idx = [i for i, r in enumerate(banco_records) if r['Cargo'] > 0]
    egresos_idx = [i for i, r in enumerate(erp_records) if r['Egresos'] > 0]
    
    _ejecutar_matching(cargos_idx, egresos_idx, banco_records, erp_records, 'Cargo', 'Egresos')
    
    # 2. Emparejar Abonos (Banco) vs Ingresos (ERP)
    abonos_idx = [i for i, r in enumerate(banco_records) if r.get('Abono', 0) > 0]
    ingresos_idx = [i for i, r in enumerate(erp_records) if r.get('Ingresos', 0) > 0]
    
    _ejecutar_matching(abonos_idx, ingresos_idx, banco_records, erp_records, 'Abono', 'Ingresos')
    
    # Reconstruir DataFrames con los estados
    df_banco_resultado = pd.DataFrame(banco_records)
    df_erp_resultado = pd.DataFrame(erp_records)
    
    return df_banco_resultado, df_erp_resultado

def _ejecutar_matching(idx_banco, idx_erp, records_banco, records_erp, col_monto_b, col_monto_e):
    """Sub-función que ejecuta el algoritmo húngaro para un subconjunto de datos."""
    if not idx_banco or not idx_erp:
        return

    n = len(idx_banco)
    m = len(idx_erp)
    cost_matrix = np.full((n, m), 999999.0) # Matriz de costos inicializada con valor alto (infinito)
    
    # Llenar matriz de costos
    for i, b_idx in enumerate(idx_banco):
        for j, e_idx in enumerate(idx_erp):
            rb = records_banco[b_idx]
            re = records_erp[e_idx]
            
            diff_monto = abs(rb[col_monto_b] - re[col_monto_e])
            diff_dias = abs((rb['Fecha'] - re['Fecha']).days)
            
            # Reglas de negocio: Tolerancia de 3 centavos y 2 días
            if diff_monto <= 0.03 and diff_dias <= 2:
                # El costo es una combinación de diferencia de días y monto.
                # Penalizamos más los centavos de diferencia para preferir emparejamientos exactos.
                costo = diff_dias + (diff_monto * 1000)
                cost_matrix[i, j] = costo

    # Resolver el problema de asignación lineal (Minimizar costos)
    row_ind, col_ind = linear_sum_assignment(cost_matrix)
    
    # Aplicar asignaciones
    for i, j in zip(row_ind, col_ind):
        costo = cost_matrix[i, j]
        if costo < 999999.0: # Si es una asignación válida (dentro de tolerancia)
            b_idx = idx_banco[i]
            e_idx = idx_erp[j]
            
            rb = records_banco[b_idx]
            re = records_erp[e_idx]
            
            diff_monto = abs(rb[col_monto_b] - re[col_monto_e])
            diff_dias = abs((rb['Fecha'] - re['Fecha']).days)
            
            estado = "✅ Exacto" if diff_monto == 0 and diff_dias == 0 else "⚠️ Tolerancia"
            detalle = f"{diff_dias} días dif, {diff_monto:.2f} dif monto" if estado != "✅ Exacto" else "Perfecto"
            
            # Marcar ambos registros como conciliados
            records_banco[b_idx]['Estado'] = estado
            records_banco[b_idx]['Detalle_Match'] = detalle
            records_banco[b_idx]['ID_Match_ERP'] = e_idx
            
            records_erp[e_idx]['Estado'] = estado
            records_erp[e_idx]['Detalle_Match'] = detalle
            records_erp[e_idx]['ID_Match_Banco'] = b_idx


# =============================================================================
# INTERFAZ GRÁFICA (Streamlit)
# =============================================================================

# Encabezados corporativos
st.markdown('<p class="titulo-principal">Herramienta de Conciliación Automática</p>', unsafe_allow_html=True)
st.markdown('<p class="subtitulo">Gerencia de Administración y Finanzas</p>', unsafe_allow_html=True)
st.markdown('<p class="tercer-nivel">Tesorería</p>', unsafe_allow_html=True)

# Inicializar sesión para guardar datos si recargamos la página
if 'df_banco' not in st.session_state:
    st.session_state.df_banco = None
if 'df_erp' not in st.session_state:
    st.session_state.df_erp = None
if 'conciliacion_hecha' not in st.session_state:
    st.session_state.conciliacion_hecha = False

# Layout de subida de archivos (2 columnas)
col1, col2 = st.columns(2)

with col1:
    st.markdown("### 🏦 Estado de Cuenta Banco (PDF)")
    archivo_banco = st.file_uploader("Arrastra el PDF de BBVA aquí", type=['pdf'])

with col2:
    st.markdown("### 📊 Reporte ERP (Excel)")
    archivo_erp = st.file_uploader("Arrastra el Excel del ERP aquí", type=['xlsx', 'xls'])

# Botón de ejecución
st.markdown("---")
col_btn1, col_btn2, col_btn3 = st.columns([1, 2, 1])
with col_btn2:
    ejecutar = st.button("🚀 Ejecutar Conciliación", use_container_width=True, type="primary")

# Lógica al presionar el botón
if ejecutar:
    if archivo_banco and archivo_erp:
        with st.spinner("Parseando documentos y ejecutando algoritmo de asignación óptima..."):
            try:
                # 1. Parsear datos
                df_b_raw = procesar_pdf_banco(archivo_banco)
                df_e_raw = procesar_excel_erp(archivo_erp)
                
                # Inicializar columnas de estado
                df_b_raw['Estado'] = '❌ Solo en Banco'
                df_b_raw['Detalle_Match'] = ''
                df_e_raw['Estado'] = '❌ Solo en ERP'
                df_e_raw['Detalle_Match'] = ''
                
                # 2. Conciliar
                df_b_res, df_e_res = conciliar_datasets(df_b_raw, df_e_raw)
                
                # 3. Guardar en sesión
                st.session_state.df_banco = df_b_res
                st.session_state.df_erp = df_e_res
                st.session_state.conciliacion_hecha = True
                
                st.success("¡Conciliación completada con éxito!")
            except Exception as e:
                st.error(f"Ocurrió un error al procesar los archivos: {str(e)}")
    else:
        st.warning("⚠️ Por favor sube ambos archivos (Banco y ERP) antes de ejecutar.")

# =============================================================================
# DASHBOARD DE RESULTADOS
# =============================================================================

if st.session_state.conciliacion_hecha:
    st.markdown("---")
    df_b = st.session_state.df_banco
    df_e = st.session_state.df_erp
    
    # Cálculos para las métricas
    total_banco = len(df_b)
    total_erp = len(df_e)
    conciliados_banco = len(df_b[df_b['Estado'].str.contains('Exacto|Tolerancia')])
    pct_conciliados = (conciliados_banco / total_banco * 100) if total_banco > 0 else 0
    pendientes_banco = len(df_b[df_b['Estado'] == '❌ Solo en Banco'])
    pendientes_erp = len(df_e[df_e['Estado'] == '❌ Solo en ERP'])
    
    # Mostrar tarjetas de métricas usando HTML custom para el diseño
    st.markdown(f"""
        <div style="display: flex; gap: 20px; justify-content: space-between; margin-bottom: 20px;">
            <div class="metric-card" style="flex: 1;">
                <div class="metric-label">Total Movimientos Banco</div>
                <div class="metric-value">{total_banco}</div>
            </div>
            <div class="metric-card" style="flex: 1;">
                <div class="metric-label">% Conciliado (Banco)</div>
                <div class="metric-value" style="color: {'#28a745' if pct_conciliados > 90 else '#ffc107'};">{pct_conciliados:.1f}%</div>
            </div>
            <div class="metric-card" style="flex: 1;">
                <div class="metric-label">Pendientes Banco</div>
                <div class="metric-value" style="color: #dc3545;">{pendientes_banco}</div>
            </div>
            <div class="metric-card" style="flex: 1;">
                <div class="metric-label">Pendientes ERP</div>
                <div class="metric-value" style="color: #dc3545;">{pendientes_erp}</div>
            </div>
        </div>
    """, unsafe_allow_html=True)
    
    # =============================================================================
    # TABLAS DE DETALLE (Pestañas)
    # =============================================================================
    tab1, tab2, tab3 = st.tabs(["✅ Conciliados (Exactos y Tolerancia)", "❌ Pendientes en Banco", "❌ Pendientes en ERP"])
    
    with tab1:
        st.markdown("### Movimientos Emparejados")
        # Filtrar solo conciliados del banco (ya que tienen el ID de la contraparte)
        df_conciliados = df_b[df_b['Estado'].str.contains('Exacto|Tolerancia')].copy()
        
        # Formatear fechas para mejor visualización
        df_display = df_conciliados[['Estado', 'Fecha', 'Concepto', 'Cargo', 'Abono', 'Detalle_Match']].copy()
        if not df_display.empty:
            df_display['Fecha'] = df_display['Fecha'].dt.strftime('%Y-%m-%d')
            st.dataframe(df_display, use_container_width=True)
        else:
            st.info("No se encontraron movimientos conciliados.")
            
    with tab2:
        st.markdown("### Movimientos en Estado de Cuenta SIN registro en ERP")
        df_pend_banco = df_b[df_b['Estado'] == '❌ Solo en Banco'].copy()
        if not df_pend_banco.empty:
            df_pend_banco['Fecha'] = df_pend_banco['Fecha'].dt.strftime('%Y-%m-%d')
            st.dataframe(df_pend_banco[['Fecha', 'Concepto', 'Cargo', 'Abono']], use_container_width=True)
        else:
            st.success("¡Excelente! No hay movimientos huérfanos en el banco.")
            
    with tab3:
        st.markdown("### Movimientos en ERP SIN registro en Estado de Cuenta")
        df_pend_erp = df_e[df_e['Estado'] == '❌ Solo en ERP'].copy()
        if not df_pend_erp.empty:
            df_pend_erp['Fecha'] = df_pend_erp['Fecha'].dt.strftime('%Y-%m-%d')
            columnas_mostrar = ['Fecha', 'Proveedor', 'Referencia', 'Egresos', 'Ingresos']
            # Asegurar que las columnas existan
            cols = [c for c in columnas_mostrar if c in df_pend_erp.columns]
            st.dataframe(df_pend_erp[cols], use_container_width=True)
        else:
            st.success("¡Excelente! No hay movimientos pendientes en el ERP.")

    # =============================================================================
    # EXPORTACIÓN A EXCEL
    # =============================================================================
    st.markdown("---")
    
    # Función para generar el excel en memoria
    def generar_excel_resultado():
        output = io.BytesIO()
        with pd.ExcelWriter(output, engine='openpyxl') as writer:
            if not df_b.empty:
                df_b.to_excel(writer, sheet_name='Resultado_Banco', index=False)
            if not df_e.empty:
                df_e.to_excel(writer, sheet_name='Resultado_ERP', index=False)
        return output.getvalue()

    excel_data = generar_excel_resultado()
    
    col_dl1, col_dl2, col_dl3 = st.columns([1,2,1])
    with col_dl2:
        st.download_button(
            label="💾 Descargar Resultados en Excel",
            data=excel_data,
            file_name=f"Conciliacion_Frutioro_{datetime.now().strftime('%Y%m%d')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True
        )