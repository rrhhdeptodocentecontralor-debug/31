import streamlit as st
import pandas as pd
import numpy as np
import matplotlib.pyplot as plt
from io import BytesIO

# ==================== CONFIGURACIÓN ====================
st.set_page_config(layout="wide", page_title="Sistema Académico PRO", page_icon="🏛️")
st.title("🏛️ Sistema Académico Institucional PRO - Consultas Personalizables")

# ==================== ESTADOS ====================
if 'authenticated' not in st.session_state:
    st.session_state.authenticated = False
if 'df' not in st.session_state:
    st.session_state.df = None
if 'df_procesado' not in st.session_state:
    st.session_state.df_procesado = None

# ==================== LOGIN ====================
def login_ui():
    if st.session_state.authenticated:
        with st.sidebar:
            st.success("✅ Conectado")
            if st.button("🚪 Cerrar Sesión"):
                st.session_state.authenticated = False
                st.rerun()
        return True
    with st.sidebar:
        st.markdown("### 🔐 Acceso")
        user = st.text_input("Usuario")
        pwd = st.text_input("Contraseña", type="password")
        if st.button("Ingresar"):
            if user == "admin" and pwd == "admin123":
                st.session_state.authenticated = True
                st.rerun()
            else:
                st.error("Credenciales incorrectas")
    return False

# ==================== CARGA DE DATOS ====================
def cargar_excel(archivo):
    """Carga archivos Excel en formato .xlsx o .xls"""
    if archivo is not None:
        try:
            # Intentar primero con openpyxl (para .xlsx)
            return pd.read_excel(archivo, engine='openpyxl')
        except:
            try:
                # Intentar con xlrd (para .xls)
                return pd.read_excel(archivo, engine='xlrd')
            except:
                try:
                    # Dejar que pandas decida
                    return pd.read_excel(archivo)
                except Exception as e:
                    st.error(f"Error al leer el archivo: {e}")
                    st.info("💡 Asegúrate de que el archivo sea un Excel válido (.xlsx o .xls)")
                    return None
    return None

def procesar_datos(df):
    if df is None:
        return None
    
    df = df.copy()
    
    # Mapeo de columnas comunes
    mapeo = {
        'Carrera/Nombre': 'Carrera',
        'Asignatura/Nombre mostrado': 'Asignatura',
        'Cursos/Alumnos activos': 'Alumnos_Activos',
        'Asignatura/Horas Docente': 'Horas_Docente',
        'Cursos/Detalles/Docentes': 'Docentes',
        'Cursos/Turno (Nombre)/Nombre mostrado': 'Turno',
        'Departamento Académico/Nombre': 'Departamento',
        'Estado': 'Estado',
        'Remanentes': 'Remanentes',
        'Aprobadas': 'Aprobadas',
        'Tomadas': 'Tomadas',
        'Cursos/Código': 'Codigo_Curso',
        'Código Asignatura': 'Codigo_Asignatura',
        'Centro/Nombre mostrado': 'Centro'
    }
    
    for old, new in mapeo.items():
        if old in df.columns:
            df[new] = df[old]
    
    # Limpiar
    if 'Asignatura' in df.columns:
        df = df.dropna(subset=['Asignatura'])
    
    # Convertir números
    for col in ['Alumnos_Activos', 'Horas_Docente', 'Remanentes', 'Aprobadas', 'Tomadas']:
        if col in df.columns:
            df[col] = pd.to_numeric(df[col], errors='coerce').fillna(0)
    
    return df

# ==================== CONSULTAS PERSONALIZABLES ====================
def consulta_personalizada(df):
    st.subheader("🎯 CONSULTAS PERSONALIZADAS")
    st.markdown("Selecciona las columnas y filtros que quieres ver")
    
    columnas_disponibles = df.columns.tolist()
    
    # ========== SECCIÓN 1: SELECCIONAR COLUMNAS ==========
    st.markdown("### 📋 1. Selecciona las columnas que quieres ver")
    
    columnas_por_defecto = []
    columnas_recomendadas = ['Codigo_Curso', 'Asignatura', 'Carrera', 'Docentes', 'Alumnos_Activos', 'Estado']
    for col in columnas_recomendadas:
        if col in columnas_disponibles:
            columnas_por_defecto.append(col)
    
    columnas_seleccionadas = st.multiselect(
        "Columnas a mostrar:",
        columnas_disponibles,
        default=columnas_por_defecto
    )
    
    if not columnas_seleccionadas:
        st.warning("Selecciona al menos una columna")
        return df
    
    # ========== SECCIÓN 2: FILTROS ==========
    st.markdown("### 🔍 2. Aplica filtros")
    
    df_filtrado = df.copy()
    filtros_aplicados = []
    
    # Filtros categóricos
    columnas_categoricas = ['Carrera', 'Turno', 'Estado', 'Departamento', 'Centro']
    
    for col in columnas_categoricas:
        if col in df.columns:
            valores = df[col].dropna().unique().tolist()
            if len(valores) > 0 and len(valores) < 50:
                seleccion = st.multiselect(f"Filtrar por {col}:", valores, key=f"filtro_{col}")
                if seleccion:
                    df_filtrado = df_filtrado[df_filtrado[col].isin(seleccion)]
                    filtros_aplicados.append(f"{col}: {', '.join(seleccion)}")
    
    # Filtros numéricos
    st.markdown("### 📊 3. Filtros numéricos")
    
    columnas_numericas = ['Alumnos_Activos', 'Horas_Docente', 'Remanentes', 'Aprobadas', 'Tomadas']
    
    for col in columnas_numericas:
        if col in df.columns:
            min_val = float(df[col].min())
            max_val = float(df[col].max())
            
            if min_val != max_val:
                rango = st.slider(
                    f"{col}:",
                    min_value=min_val,
                    max_value=max_val,
                    value=(min_val, max_val),
                    key=f"num_{col}"
                )
                df_filtrado = df_filtrado[(df_filtrado[col] >= rango[0]) & (df_filtrado[col] <= rango[1])]
                filtros_aplicados.append(f"{col}: {rango[0]} - {rango[1]}")
    
    # ========== SECCIÓN 3: CONDICIONES ESPECIALES ==========
    st.markdown("### ⚡ 4. Condiciones especiales")
    
    col_cond1, col_cond2, col_cond3 = st.columns(3)
    
    with col_cond1:
        if 'Alumnos_Activos' in df.columns:
            if st.checkbox("📭 Cursos sin alumnos (Alumnos = 0)"):
                df_filtrado = df_filtrado[df_filtrado['Alumnos_Activos'] == 0]
                filtros_aplicados.append("Sin alumnos")
    
    with col_cond2:
        if 'Alumnos_Activos' in df.columns:
            if st.checkbox("⚠️ Baja matrícula (menos de 10 alumnos)"):
                df_filtrado = df_filtrado[df_filtrado['Alumnos_Activos'] < 10]
                filtros_aplicados.append("Menos de 10 alumnos")
    
    with col_cond3:
        if 'Estado' in df.columns:
            if st.checkbox("✅ Cursos completados"):
                df_filtrado = df_filtrado[df_filtrado['Estado'] == 'Completada']
                filtros_aplicados.append("Completados")
    
    if filtros_aplicados:
        st.caption(f"🎯 Filtros activos: {' | '.join(filtros_aplicados)}")
    
    # ========== SECCIÓN 4: RESULTADOS ==========
    st.markdown("### 📋 5. Resultados")
    
    col1, col2, col3 = st.columns(3)
    col1.metric("Total registros", len(df_filtrado))
    
    if 'Alumnos_Activos' in df_filtrado.columns:
        col2.metric("Total alumnos", f"{int(df_filtrado['Alumnos_Activos'].sum()):,}")
    
    if len(df_filtrado) > 0 and 'Alumnos_Activos' in df_filtrado.columns:
        col3.metric("Promedio alumnos", f"{df_filtrado['Alumnos_Activos'].mean():.1f}")
    
    st.dataframe(df_filtrado[columnas_seleccionadas], use_container_width=True, height=400)
    
    if st.button("📥 Descargar esta consulta"):
        output = BytesIO()
        with pd.ExcelWriter(output, engine='openpyxl') as writer:
            df_filtrado[columnas_seleccionadas].to_excel(writer, sheet_name="Consulta", index=False)
        st.download_button(
            label="📥 Hacer clic para descargar",
            data=output.getvalue(),
            file_name="consulta_personalizada.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )
    
    return df_filtrado

# ==================== CONSULTAS PREDEFINIDAS ====================
def consultas_predefinidas(df):
    st.subheader("📌 CONSULTAS PREDEFINIDAS")
    
    consultas = {
        "📚 Cursos con código y docente": ["Codigo_Curso", "Asignatura", "Docentes"],
        "👨‍🎓 Cursos sin alumnos": ["Codigo_Curso", "Asignatura", "Alumnos_Activos", "Docentes"],
        "📖 Cursos por carrera": ["Carrera", "Asignatura", "Alumnos_Activos"],
        "👨‍🏫 Docentes y sus cursos": ["Docentes", "Asignatura", "Codigo_Curso"],
        "⚠️ Cursos con baja matrícula (<10)": ["Asignatura", "Alumnos_Activos", "Carrera"],
        "✅ Cursos completados": ["Asignatura", "Estado", "Alumnos_Activos"],
        "📦 Cursos con remanentes": ["Asignatura", "Remanentes", "Alumnos_Activos"]
    }
    
    consulta_seleccionada = st.selectbox("Selecciona una consulta rápida:", list(consultas.keys()))
    
    columnas_necesarias = consultas[consulta_seleccionada]
    columnas_existentes = [col for col in columnas_necesarias if col in df.columns]
    
    if columnas_existentes:
        df_resultado = df.copy()
        
        if "sin alumnos" in consulta_seleccionada.lower() and 'Alumnos_Activos' in df.columns:
            df_resultado = df_resultado[df_resultado['Alumnos_Activos'] == 0]
        elif "baja matrícula" in consulta_seleccionada.lower() and 'Alumnos_Activos' in df.columns:
            df_resultado = df_resultado[df_resultado['Alumnos_Activos'] < 10]
        elif "completados" in consulta_seleccionada.lower() and 'Estado' in df.columns:
            df_resultado = df_resultado[df_resultado['Estado'] == 'Completada']
        elif "remanentes" in consulta_seleccionada.lower() and 'Remanentes' in df.columns:
            df_resultado = df_resultado[df_resultado['Remanentes'] > 0]
        
        st.dataframe(df_resultado[columnas_existentes], use_container_width=True)
        
        if st.button("📥 Exportar consulta", key="export_predef"):
            output = BytesIO()
            with pd.ExcelWriter(output, engine='openpyxl') as writer:
                df_resultado[columnas_existentes].to_excel(writer, sheet_name="Consulta", index=False)
            st.download_button(
                label="Descargar",
                data=output.getvalue(),
                file_name="consulta_predefinida.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )
    else:
        st.warning("No hay datos disponibles para esta consulta")

# ==================== VISUALIZACIONES ====================
def visualizaciones(df):
    st.subheader("📊 VISUALIZACIONES")
    
    tipo = st.selectbox("Tipo de gráfico:", [
        "Distribución por Carrera",
        "Top 10 cursos con más alumnos",
        "Distribución de alumnos"
    ])
    
    if tipo == "Distribución por Carrera" and 'Carrera' in df.columns:
        data = df['Carrera'].value_counts()
        fig, ax = plt.subplots(figsize=(10, 6))
        ax.pie(data.values, labels=data.index, autopct='%1.1f%%')
        ax.set_title("Distribución por Carrera")
        st.pyplot(fig)
    
    elif tipo == "Top 10 cursos con más alumnos" and 'Alumnos_Activos' in df.columns:
        top = df.nlargest(10, 'Alumnos_Activos')[['Asignatura', 'Alumnos_Activos']]
        fig, ax = plt.subplots(figsize=(10, 6))
        ax.barh(top['Asignatura'], top['Alumnos_Activos'])
        ax.set_xlabel("Alumnos")
        ax.set_title("Top 10 Cursos con más Alumnos")
        st.pyplot(fig)
    
    elif tipo == "Distribución de alumnos" and 'Alumnos_Activos' in df.columns:
        fig, ax = plt.subplots(figsize=(10, 6))
        ax.hist(df['Alumnos_Activos'], bins=20, edgecolor='black')
        ax.set_xlabel("Número de Alumnos")
        ax.set_ylabel("Frecuencia")
        ax.set_title("Distribución de Alumnos por Curso")
        st.pyplot(fig)

# ==================== INTERFAZ PRINCIPAL ====================
if not login_ui():
    st.stop()

# Cargar archivo
with st.sidebar:
    st.markdown("---")
    archivo = st.file_uploader("📂 Cargar Excel", type=["xlsx", "xls"])
    
    if archivo:
        if st.button("🔄 Cargar"):
            with st.spinner("Cargando..."):
                st.session_state.df = cargar_excel(archivo)
                if st.session_state.df is not None:
                    st.session_state.df_procesado = procesar_datos(st.session_state.df)
                    st.success(f"✅ {len(st.session_state.df)} registros cargados")
                    st.rerun()
    
    if st.session_state.df is not None:
        st.success(f"📊 {len(st.session_state.df)} registros")
        
        with st.expander("📋 Columnas disponibles"):
            cols = st.session_state.df_procesado.columns.tolist() if st.session_state.df_procesado is not None else []
            for col in cols:
                st.caption(f"- {col}")

# Mostrar contenido
if st.session_state.df is None:
    st.info("📂 **Carga un archivo Excel para comenzar**")
    st.markdown("""
    ### 🎯 EJEMPLOS DE CONSULTAS QUE PUEDES HACER:
    
    1. **Código de curso con docente y sin alumnos**
    2. **Cursos por carrera con más de 30 alumnos**
    3. **Docentes con más de 3 cursos a cargo**
    
    ### Formatos soportados:
    - ✅ Archivos `.xlsx` (Excel moderno)
    - ✅ Archivos `.xls` (Excel antiguo)
    """)
    st.stop()

df = st.session_state.df_procesado

# Menú principal
menu = st.sidebar.radio("📌 SELECCIONAR MÓDULO:", [
    "🎯 CONSULTA PERSONALIZADA",
    "📌 CONSULTAS PREDEFINIDAS",
    "📊 VISUALIZACIONES",
    "📋 VER TODOS LOS DATOS"
])

if menu == "🎯 CONSULTA PERSONALIZADA":
    consulta_personalizada(df)
elif menu == "📌 CONSULTAS PREDEFINIDAS":
    consultas_predefinidas(df)
elif menu == "📊 VISUALIZACIONES":
    visualizaciones(df)
else:
    st.subheader("📋 Todos los datos")
    st.dataframe(df, use_container_width=True)
    
    if st.button("📥 Descargar todos los datos"):
        output = BytesIO()
        with pd.ExcelWriter(output, engine='openpyxl') as writer:
            df.to_excel(writer, sheet_name="Datos", index=False)
        st.download_button(
            label="Descargar",
            data=output.getvalue(),
            file_name="todos_los_datos.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )