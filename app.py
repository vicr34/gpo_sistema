
import streamlit as st
import sys
import os

# 🚨 AGREGAR ESTO AL INICIO de app.py (después de los imports)
if getattr(sys, 'frozen', False):
    # Si estamos ejecutando como .exe
    application_path = sys._MEIPASS
else:
    # Si estamos ejecutando desde Python normal
    application_path = os.path.dirname(os.path.abspath(__file__))

# Agregar al path
sys.path.append(application_path)
# Configuración de página
st.set_page_config(
    page_title="GAMMA HOTEL ",
    page_icon="🏨",
    layout="wide",
    initial_sidebar_state="expanded"
)

# Importar componentes
from state import EstadoApp
from orquestador import OrchestratorGPO

# ========== INICIALIZAR ESTADO ==========
if 'estado' not in st.session_state:
    st.session_state.estado = EstadoApp()

if 'orquestador' not in st.session_state:
    st.session_state.orquestador = OrchestratorGPO()

if 'page' not in st.session_state:
    st.session_state.page = "home"

# ========== CSS PERSONALIZADO ==========
# (Tu CSS actual completo - copia todo el CSS de tu interfaz_streamlit.py aquí)
# Solo reemplaza el CSS existente manteniendo todos los estilos

# ========== SIDEBAR ==========
with st.sidebar:
    # Logo
    st.markdown("""
    <div class="sidebar-logo">
        <h2 style="color: white; margin: 0;">🏨 GAMMA HOTEL</h2>
        <p style="color: rgba(255, 255, 255, 0.8); margin: 5px 0 0 0; font-size: 14px;">Hotel Management System</p>
    </div>
    """, unsafe_allow_html=True)
    
    # Menú de navegación
    st.markdown('<div class="sidebar-menu">', unsafe_allow_html=True)
    
    # Estado del procesamiento
    if st.session_state.estado.procesado_ok:
        st.success("✅ Datos procesados")
    elif st.session_state.estado.procesando:
        st.warning("🔄 Procesando...")
    else:
        st.info("📝 Esperando datos")
    
    # Botones de navegación
    col_nav1, col_nav2 = st.columns(2)
    
    with col_nav1:
        if st.button("🏠", help="Inicio", use_container_width=True):
            st.session_state.page = "home"
            st.rerun()
    
    with col_nav2:
        if st.button("📊", help="Reportes", use_container_width=True):
            if st.session_state.estado.procesado_ok:
                st.session_state.page = "reporte1"
            else:
                st.warning("Primero procesa datos en Home")
            st.rerun()
    
    # Separador
    st.markdown("---")
    
    # Información del estado actual
    if st.session_state.estado.procesado_ok:
        st.markdown("""
        **📋 Estado Actual:**
        - Archivo: {}
        - Período: {}
        - Secciones: {}
        """.format(
            st.session_state.estado.archivo_subido or "N/A",
            st.session_state.estado.rango_fechas.get("texto_largo", "N/A"),
            len(st.session_state.estado.secciones)
        ))
    
    # Botones de reportes (solo si hay datos)
    if st.session_state.estado.procesado_ok:
        st.markdown("**📈 Reportes:**")
        
        col_rep1, col_rep2 = st.columns(2)
        with col_rep1:
            if st.button("Reporte 1", use_container_width=True):
                st.session_state.page = "reporte1"
                st.rerun()
        
        with col_rep2:
            if st.button("Reporte 2", use_container_width=True):
                st.session_state.page = "reporte2"
                st.rerun()
    
    # Footer del sidebar
    st.markdown("---")
    st.markdown("""
    <div style="padding: 1rem; color: rgba(255, 255, 255, 0.8); font-size: 12px;">
        <p><strong>Usuario:</strong> Administrador</p>
        <p><strong>Sistema:</strong> GPO v2.0</p>
        <p><strong>Estado:</strong> {}</p>
    </div>
    """.format(
        "🟢 Activo" if st.session_state.estado.procesado_ok else 
        "🟡 Pendiente" if st.session_state.estado.procesando else 
        "⚪ Inactivo"
    ), unsafe_allow_html=True)

# ========== CONTENIDO PRINCIPAL ==========
# Routing a páginas
if st.session_state.page == "home":
    import modules.home as home
    home.mostrar()

elif st.session_state.page == "reporte1":
    import modules.reporte1 as reporte1
    reporte1.mostrar()

elif st.session_state.page == "reporte2":
    import modules.reporte2 as reporte2
    reporte2.mostrar()

else:
    st.error(f"Página desconocida: {st.session_state.page}")
    st.session_state.page = "home"
    st.rerun()

# ========== BOTÓN DE AYUDA FLOTANTE ==========
# (Copia el botón de ayuda de tu interfaz_streamlit.py aquí)

# ========== FOOTER GLOBAL ==========
st.markdown("---")
st.markdown("""
<div style="text-align: center; color: #6B7280; font-size: 12px; padding: 10px 0;">
    <strong>Sistema GPO Hotelero v2.0</strong> • 
    © 2024 • 
    Página: <code>{}</code> • 
    Estado: <code>{}</code>
</div>
""".format(
    st.session_state.page.upper(),
    "PROCESADO" if st.session_state.estado.procesado_ok else 
    "PROCESANDO" if st.session_state.estado.procesando else 
    "ESPERANDO"
), unsafe_allow_html=True)

