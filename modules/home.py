import streamlit as st
import tempfile
import os
from datetime import datetime as dt
import pandas as pd

def mostrar():
    """Página principal para cargar archivos y configurar período"""
    
    # Título y descripción
    st.markdown("""
    <div class="main-header">
        <h1 style="color: ; margin-bottom: 10px;">🏨 GAMMA HOTEL </h1>
        <p style="color: #6B7280; font-size: 16px;">Carga tu archivo Excel y configura el período de análisis</p>
    </div>
    """, unsafe_allow_html=True)
    
    # ========== SECCIÓN 1: CONFIGURAR PERÍODO ==========
    st.markdown("### 📅 Configurar Período de Análisis")
    
    col_f1, col_f2 = st.columns(2)
    with col_f1:
        fecha_inicio = st.date_input(
            "**Fecha Inicio**",
            value=dt(2024, 9, 1),
            min_value=dt(2024, 1, 1),
            max_value=dt(2024, 12, 31),
            help="Primer día del período a analizar",
            key="fecha_inicio"
        )
    
    with col_f2:
        fecha_termino = st.date_input(
            "**Fecha Término**", 
            value=dt(2024, 9, 30),
            min_value=fecha_inicio,
            max_value=dt(2024, 12, 31),
            help="Último día del período a analizar",
            key="fecha_termino"
        )
    
    # Validar fechas
    if fecha_termino < fecha_inicio:
        st.error("❌ **Error:** La fecha término debe ser posterior a la fecha inicio.")
        return
    
    # Calcular días del período
    dias_periodo = (fecha_termino - fecha_inicio).days + 1
    
    # Mostrar resumen del período
    st.info(f"""
    **📋 Resumen del Período:**
    - **Días analizados:** {dias_periodo} día{'s' if dias_periodo > 1 else ''}
    - **Del:** {fecha_inicio.strftime('%A, %d de %B de %Y')}
    - **Al:** {fecha_termino.strftime('%A, %d de %B de %Y')}
    """)
    
    # ========== SECCIÓN 2: CARGAR ARCHIVO ==========
    st.markdown("### 📁 Cargar Archivo Excel")
    
    uploaded_file = st.file_uploader(
        "Arrastra tu archivo Excel aquí o haz clic para seleccionar",
        type=['xlsx', 'xls'],
        help="""
        **Formatos soportados:** .xlsx, .xls
        
        **Requisitos del archivo:**
        - Debe contener las hojas 'balanza' y 'Hoja1'
        - Debe seguir la estructura del sistema GPO
        """,
        label_visibility="collapsed"
    )
    
    if uploaded_file is not None:
        # Mostrar información del archivo
        file_details = {
            "Nombre": uploaded_file.name,
            "Tipo": uploaded_file.type,
            "Tamaño": f"{uploaded_file.size / 1024:.1f} KB"
        }
        
        st.success(f"✅ **Archivo cargado:** {uploaded_file.name}")
        
        # Vista previa si es pequeño
        if uploaded_file.size < 2 * 1024 * 1024:  # Menos de 2MB
            try:
                if uploaded_file.name.endswith('.xlsx') or uploaded_file.name.endswith('.xls'):
                    df_preview = pd.read_excel(uploaded_file, nrows=5)
                    with st.expander("👁️ **Vista previa del archivo**", expanded=False):
                        st.dataframe(df_preview, use_container_width=True)
            except Exception as e:
                st.warning(f"No se pudo mostrar vista previa: {str(e)}")
    
    # ========== SECCIÓN 3: BOTÓN PROCESAR ==========
    st.markdown("### ⚙️ Procesar Datos")
    
    # Importar sys para path
    import sys
    sys.path.append("..")
    
    if uploaded_file is not None:
        # Botón procesar en el centro
        col_b1, col_b2, col_b3 = st.columns([1, 2, 1])
        
        with col_b2:
            procesar = st.button(
                "🚀 **PROCESAR DATOS**",
                type="primary",
                use_container_width=True,
                help="Ejecuta el sistema GPO completo con los datos cargados",
                key="btn_procesar"
            )
        
        if procesar:
            # Crear archivo temporal
            with tempfile.NamedTemporaryFile(delete=False, suffix='.xlsx') as tmp_file:
                tmp_file.write(uploaded_file.getvalue())
                ruta_temporal = tmp_file.name
            
            try:
                # Guardar configuración en estado
                st.session_state.estado.archivo_subido = uploaded_file.name
                st.session_state.estado.ruta_archivo_temporal = ruta_temporal
                st.session_state.estado.rango_fechas = {
                    "inicio": fecha_inicio,
                    "termino": fecha_termino,
                    "dias": dias_periodo,
                    "texto_largo": f"{fecha_inicio.strftime('%d/%m/%Y')} al {fecha_termino.strftime('%d/%m/%Y')}",
                    "texto_corto": f"{fecha_inicio.strftime('%d/%m')}-{fecha_termino.strftime('%d/%m/%Y')}",
                    "mes": fecha_inicio.strftime("%B"),
                    "anio": fecha_inicio.year,
                    "es_mes_completo": dias_periodo >= 28
                }
                
                # Mostrar estado de procesamiento
                with st.spinner(f"🔄 Procesando datos del período {fecha_inicio.strftime('%d/%m/%Y')} al {fecha_termino.strftime('%d/%m/%Y')}..."):
                    
                    # Importar y usar el orquestador
                    from orquestador import OrchestratorGPO
                    
                    # Inicializar orquestador si no existe
                    if 'orquestador' not in st.session_state:
                        st.session_state.orquestador = OrchestratorGPO()
                    
                    # Procesar archivo con el rango de fechas
                    resultado = st.session_state.orquestador.procesar_con_rango(
                        ruta_excel=ruta_temporal,
                        rango_fechas=st.session_state.estado.rango_fechas
                    )
                    
                    if resultado.get("success", False):
                        # Guardar resultados en estado
                        st.session_state.estado.datos_extraidos = resultado.get("datos_extraidos", {})
                        st.session_state.estado.resultados_gpo = resultado.get("resultados", {})
                        st.session_state.estado.secciones = resultado.get("secciones", {})
                        st.session_state.estado.metricas_graficas = resultado.get("metricas_graficas", {})
                        st.session_state.estado.resumen = resultado.get("resumen", {})
                        st.session_state.estado.procesado_ok = True
                        st.session_state.estado.error_procesamiento = None
                        
                        # Mostrar éxito
                        st.success(f"""
                        ✅ **¡Procesamiento completado!**
                        
                        **Resultados:**
                        - Secciones procesadas: {len(st.session_state.estado.secciones)}
                        - Celdas calculadas: {len(st.session_state.estado.resultados_gpo)}
                        - Período: {st.session_state.estado.rango_fechas['texto_largo']}
                        """)
                        
                        # Redirigir a Reporte 1 después de 2 segundos
                        st.balloons()
                        st.session_state.page = "reporte1"
                        st.rerun()
                        
                    else:
                        error_msg = resultado.get("error", "Error desconocido en el procesamiento")
                        st.session_state.estado.error_procesamiento = error_msg
                        st.error(f"❌ **Error en el procesamiento:** {error_msg}")
                        
            except Exception as e:
                error_msg = f"Error inesperado: {type(e).__name__}: {str(e)}"
                st.session_state.estado.error_procesamiento = error_msg
                st.error(f"❌ **Error crítico:** {error_msg}")
                import traceback
                st.code(traceback.format_exc(), language="python")
            
            finally:
                # Limpiar archivo temporal si existe
                if 'ruta_temporal' in locals() and os.path.exists(ruta_temporal):
                    try:
                        os.unlink(ruta_temporal)
                    except:
                        pass
    
    else:
        st.warning("📝 **Por favor, carga un archivo Excel para continuar.**")
    
    # ========== SECCIÓN 4: BOTÓN DE DESCARGA ==========
    # Solo mostrar si ya hay datos procesados
    if st.session_state.estado.procesado_ok:
        st.markdown("---")
        st.markdown("### 📥 Descargar Reporte")
        
        # Información del archivo procesado
        st.info(f"""
        **📋 Archivo procesado:** {st.session_state.estado.archivo_subido}
        **📅 Período:** {st.session_state.estado.rango_fechas.get('texto_largo', 'N/A')}
        **📊 Resultados:** {len(st.session_state.estado.resultados_gpo)} celdas calculadas
        """)
        
        # Botón para descargar Excel
        col_d1, col_d2 = st.columns([2, 1])
        
        with col_d1:
            if st.button("💾 **DESCARGAR REPORTE EXCEL**", 
                        type="secondary", 
                        use_container_width=True,
                        help="Descarga el reporte GPO completo en formato Excel",
                        key="btn_descargar_excel"):
                
                try:
                    # Generar nombre de archivo con fecha y período
                    from datetime import datetime
                    fecha_descarga = datetime.now().strftime("%Y%m%d_%H%M")
                    periodo = st.session_state.estado.rango_fechas.get('texto_corto', 'Periodo')
                    # Quitar barras del nombre
                    periodo_sin_barras = periodo.replace('/', '-').replace('\\', '-')
                    nombre_archivo = f"GPO_{periodo_sin_barras}_{fecha_descarga}.xlsx"
                    
                    # Verificar que el processor existe
                    if (st.session_state.orquestador and 
                        st.session_state.orquestador.processor):
                        
                        # Exportar usando tu processor existente
                        exito = st.session_state.orquestador.processor.exportar_a_excel(
                            template_path="templates/plantilla_gpo.xlsx",
                            output_path=nombre_archivo
                        )
                        
                        if exito:
                            # Leer el archivo generado
                            with open(nombre_archivo, "rb") as file:
                                archivo_bytes = file.read()
                            
                            # Botón de descarga de Streamlit
                            st.download_button(
                                label="⬇️ **HACER CLIC PARA DESCARGAR EXCEL**",
                                data=archivo_bytes,
                                file_name=nombre_archivo,
                                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                use_container_width=True,
                                key="descargar_excel_final"
                            )
                            
                            # Limpiar archivo temporal después de un tiempo
                            import time
                            time.sleep(2)  # Dar tiempo para descargar
                            if os.path.exists(nombre_archivo):
                                os.remove(nombre_archivo)
                        else:
                            st.error("❌ No se pudo generar el archivo Excel. Verifica la plantilla.")
                    
                    else:
                        st.warning("⚠️ No hay datos procesados disponibles para exportar.")
                        
                except FileNotFoundError as e:
                    st.error(f"❌ No se encontró la plantilla: {e}")
                    st.info("**Solución:** Asegúrate de que existe `templates/plantilla_gpo.xlsx`")
                except Exception as e:
                    st.error(f"❌ Error al generar Excel: {str(e)}")
                    import traceback
                    with st.expander("Detalles técnicos"):
                        st.code(traceback.format_exc())
        
        with col_d2:
            # Botón para procesar nuevo archivo
            if st.button("🔄 **NUEVO ARCHIVO**", 
                        use_container_width=True,
                        help="Cargar y procesar un nuevo archivo",
                        key="btn_nuevo_archivo"):
                st.session_state.estado.resetear_para_nuevo_archivo()
                st.rerun()
    
    # ========== SECCIÓN 5: HISTORIAL DE PROCESAMIENTO ==========
    if st.session_state.estado.error_procesamiento:
        with st.expander("⚠️ **Detalles del último error**", expanded=False):
            st.error(st.session_state.estado.error_procesamiento)
    
    # Footer informativo
    st.markdown("---")
    st.markdown("""
    <div style="text-align: center; color: #6B7280; font-size: 12px; padding: 10px 0;">
        <strong>Sistema GPO Hotelero v2.0</strong> • 
        Carga y procesamiento de datos financieros •
        <code>Estado: {'✅ Procesado' if st.session_state.estado.procesado_ok else '⏳ Pendiente'}</code>
    </div>
    """, unsafe_allow_html=True)

# Función helper para formatear fechas en español (sin conflicto con datetime)
def formatear_fecha_es(fecha):
    """Formatea fecha en español"""
    meses = [
        "Enero", "Febrero", "Marzo", "Abril", "Mayo", "Junio",
        "Julio", "Agosto", "Septiembre", "Octubre", "Noviembre", "Diciembre"
    ]
    dias_semana = [
        "Lunes", "Martes", "Miércoles", "Jueves", 
        "Viernes", "Sábado", "Domingo"
    ]
    
    return {
        "dia_semana": dias_semana[fecha.weekday()],
        "dia": fecha.day,
        "mes": meses[fecha.month - 1],
        "anio": fecha.year,
        "completa": f"{dias_semana[fecha.weekday()]}, {fecha.day} de {meses[fecha.month - 1]} de {fecha.year}"
    }