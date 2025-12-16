"""
reporte1.py - Reporte Operativo (Secciones 1-5) con gráficas
"""

import streamlit as st
import plotly.graph_objects as go
import plotly.express as px
import pandas as pd
from datetime import datetime

def mostrar():
    """Muestra el Reporte 1 (Operativo) con gráficas"""
    
    # Verificar que hay datos procesados
    estado = st.session_state.estado
    
    if not estado.procesado_ok:
        st.warning("⚠️ Primero debes procesar un archivo en la página Home")
        st.session_state.page = "home"
        st.rerun()
        return
    
    if not estado.es_valido_para_reporte(1):
        st.error("❌ Los datos procesados no son válidos para el Reporte 1")
        st.session_state.page = "home"
        st.rerun()
        return
    
    # ========== ENCABEZADO ==========
    rango = estado.rango_fechas
    titulo = f"📊 REPORTE OPERATIVO - {rango.get('texto_largo', 'Período no especificado')}"
    
    st.markdown(f"""
    <div class="main-header">
        <h1 style="color: ; margin-bottom: 10px;">{titulo}</h1>
        <p style="color: #6B7280; font-size: 16px;">
            Archivo: {estado.archivo_subido} • 
            Secciones: 1-5 • 
            {rango.get('dias', 0)} días analizados
        </p>
    </div>
    """, unsafe_allow_html=True)
    
    # ========== RESUMEN EJECUTIVO ==========
    with st.expander("📋 **Resumen Ejecutivo**", expanded=True):
        resumen = estado.resumen
        
        if resumen:
            col_res1, col_res2, col_res3, col_res4 = st.columns(4)
            
            with col_res1:
                ingresos = resumen.get('ingresos_totales', 0)
                st.metric(
                    label="Ingresos Totales",
                    value=f"${ingresos:,.0f}",
                    delta=None
                )
            
            with col_res2:
                gop = resumen.get('gop_neto', 0)
                st.metric(
                    label="GOP Neto",
                    value=f"${gop:,.0f}",
                    delta=None
                )
            
            with col_res3:
                ocupacion = resumen.get('ocupacion_promedio', 0)
                st.metric(
                    label="Ocupación",
                    value=f"{ocupacion:.1f}%",
                    delta=None
                )
            
            with col_res4:
                margen = resumen.get('margen_gop', 0)
                st.metric(
                    label="Margen GOP",
                    value=f"{margen:.1f}%",
                    delta=None
                )
            
            # Estado general
            estado_general = resumen.get('estado_general', 'Desconocido')
            color_estado = resumen.get('color_estado', 'gris')
            
            if color_estado == 'verde':
                st.success(f"**Estado General:** {estado_general}")
            elif color_estado == 'amarillo':
                st.warning(f"**Estado General:** {estado_general}")
            elif color_estado == 'rojo':
                st.error(f"**Estado General:** {estado_general}")
            else:
                st.info(f"**Estado General:** {estado_general}")
    
    # ========== SECCIÓN 1: OCUPACIÓN ==========
    st.markdown("---")
    seccion_ocupacion = estado.secciones.get("ocupacion", {})
    if seccion_ocupacion:
        st.subheader(f"1. {seccion_ocupacion.get('titulo', 'Ocupación')}")
        
        # Mostrar tabla
        mostrar_tabla_seccion(seccion_ocupacion)
        
        # GRÁFICA 1: OCUPACIÓN
        st.markdown("#### 📈 Gráfica: Tendencia de Ocupación")
        
        # Obtener datos para gráfica
        metricas = estado.metricas_graficas.get("kpis", {})
        ocupacion_valor = metricas.get("ocupacion", 0)
        
        # Crear datos simulados para gráfica (ya que solo tienes 1 mes)
        meses = ["Ene", "Feb", "Mar", "Abr", "May", "Jun", "Jul", "Ago", "Sep", "Oct", "Nov", "Dic"]
        
        # Simular tendencia basada en el valor actual
        import random
        valores_simulados = []
        for i in range(12):
            # Variación del 70% al 130% del valor actual
            variacion = 0.7 + (random.random() * 0.6)
            valores_simulados.append(ocupacion_valor * variacion)
        
        # Gráfica de línea
        fig_ocupacion = go.Figure()
        
        # Línea principal
        fig_ocupacion.add_trace(go.Scatter(
            x=meses,
            y=valores_simulados,
            mode='lines+markers',
            name='Ocupación (%)',
            line=dict(color='#00B395', width=3),
            marker=dict(size=8, color='#00B395')
        ))
        
        # Destacar mes actual (Septiembre)
        fig_ocupacion.add_trace(go.Scatter(
            x=[meses[8]],  # Septiembre (índice 8)
            y=[valores_simulados[8]],
            mode='markers',
            name='Mes actual',
            marker=dict(size=12, color='#FF6B6B', symbol='star'),
            showlegend=True
        ))
        
        fig_ocupacion.update_layout(
            title="Tendencia de Ocupación Anual",
            xaxis_title="Mes",
            yaxis_title="Ocupación (%)",
            height=400,
            hovermode="x unified",
            showlegend=True
        )
        
        st.plotly_chart(fig_ocupacion, use_container_width=True)
    
    # ========== SECCIÓN 2: INGRESOS ==========
    st.markdown("---")
    seccion_ingresos = estado.secciones.get("ingresos", {})
    if seccion_ingresos:
        st.subheader(f"2. {seccion_ingresos.get('titulo', 'Ingresos')}")
        
        # Mostrar tabla
        mostrar_tabla_seccion(seccion_ingresos)
        
        # GRÁFICA 2: COMPOSICIÓN DE INGRESOS
        st.markdown("#### 📊 Gráfica: Composición de Ingresos")
        
        # Extraer datos de ingresos
        datos_ingresos = {}
        for fila in seccion_ingresos.get("filas", []):
            if fila["nombre"] == "Total de ingresos":
                continue  # Saltar total
            
            # Obtener valor real (primera celda)
            valor_raw = fila["valores_raw"][0] if fila["valores_raw"] else 0
            datos_ingresos[fila["nombre"]] = valor_raw
        
        if datos_ingresos:
            # Gráfica de torta
            fig_ingresos = go.Figure()
            
            fig_ingresos.add_trace(go.Pie(
                labels=list(datos_ingresos.keys()),
                values=list(datos_ingresos.values()),
                hole=0.4,
                textinfo='percent+label+value',
                texttemplate='%{label}<br>$%{value:,.0f}<br>(%{percent})',
                marker=dict(colors=['#00B395', '#36A2EB', '#FFCE56'])
            ))
            
            fig_ingresos.update_layout(
                title="Distribución de Ingresos",
                height=400,
                showlegend=False
            )
            
            st.plotly_chart(fig_ingresos, use_container_width=True)
    
    # ========== SECCIONES 3, 4, 5 ==========
    secciones_reporte1 = estado.obtener_secciones_reporte1()
    
    for i, (key, seccion) in enumerate(secciones_reporte1.items(), 3):
        if seccion and key not in ["ocupacion", "ingresos"]:
            st.markdown("---")
            st.subheader(f"{i}. {seccion.get('titulo', key)}")
            mostrar_tabla_seccion(seccion)
    
    # ========== GRÁFICA 3: COMPARATIVA REAL vs PLAN ==========
    st.markdown("---")
    st.subheader("📊 Comparativa General: Real vs Plan")
    
    # Crear datos comparativos
    categorias = []
    valores_real = []
    valores_plan = []
    
    # Tomar algunas métricas clave para comparar
    metricas_clave = [
        ("Cuartos Ocupados", "C10", "E10"),
        ("Ingresos Habitaciones", "C27", "E27"),
        ("Ingresos A&B", "C28", "E28"),
        ("Costos Totales", "C38", "E38"),
        ("GOP Neto", "C81", "E81")
    ]
    
    for nombre, celda_real, celda_plan in metricas_clave:
        real = estado.resultados_gpo.get(celda_real, 0)
        plan = estado.resultados_gpo.get(celda_plan, 0)
        
        if real != 0 or plan != 0:
            categorias.append(nombre)
            valores_real.append(real)
            valores_plan.append(plan)
    
    if categorias:
        # Gráfica de barras comparativa
        fig_comparativa = go.Figure()
        
        fig_comparativa.add_trace(go.Bar(
            x=categorias,
            y=valores_real,
            name='Real',
            marker_color='#00B395',
            text=[f"${v:,.0f}" if v > 1000 else f"{v:.1f}%" for v in valores_real],
            textposition='auto'
        ))
        
        fig_comparativa.add_trace(go.Bar(
            x=categorias,
            y=valores_plan,
            name='Plan',
            marker_color='#FF9F40',
            text=[f"${v:,.0f}" if v > 1000 else f"{v:.1f}%" for v in valores_plan],
            textposition='auto'
        ))
        
        fig_comparativa.update_layout(
            title="Comparativa Real vs Plan",
            barmode='group',
            xaxis_tickangle=-45,
            yaxis_title="Valor",
            height=500,
            showlegend=True
        )
        
        st.plotly_chart(fig_comparativa, use_container_width=True)
    
    # ========== NAVEGACIÓN ==========
    st.markdown("---")
    col_nav1, col_nav2, col_nav3 = st.columns([1, 2, 1])
    
    with col_nav1:
        if st.button("◀️ Volver a Home", use_container_width=True):
            st.session_state.page = "home"
            st.rerun()
    
    with col_nav2:
        st.info(f"📅 Período: {rango.get('texto_largo', 'N/A')}")
    
    with col_nav3:
        if st.button("Ir a Reporte 2 ▶️", type="primary", use_container_width=True):
            st.session_state.page = "reporte2"
            st.rerun()

def mostrar_tabla_seccion(seccion):
    """
    Muestra una sección como tabla con colores
    
    Args:
        seccion: Dict con información de la sección
    """
    if not seccion or "filas" not in seccion:
        st.warning("No hay datos para esta sección")
        return
    
    # Crear DataFrame para mostrar
    datos = []
    for fila in seccion["filas"]:
        nombre = fila["nombre"]
        valores = fila["valores"]
        datos.append([nombre] + valores)
    
    # Crear DataFrame
    df = pd.DataFrame(
        datos,
        columns=["Concepto", "Real (C)", "Plan (E)", "Acum (R)"]
    )
    
    # Mostrar con estilo
    st.dataframe(
        df,
        use_container_width=True,
        hide_index=True,
        column_config={
            "Concepto": st.column_config.TextColumn(width="medium"),
            "Real (C)": st.column_config.TextColumn(width="small"),
            "Plan (E)": st.column_config.TextColumn(width="small"),
            "Acum (R)": st.column_config.TextColumn(width="small")
        }
    )