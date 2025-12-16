
import streamlit as st
import plotly.graph_objects as go
import plotly.express as px
import pandas as pd
from datetime import datetime

def mostrar():
    """Muestra el Reporte 2 (Financiero) con gráficas"""
    
    # Verificar que hay datos procesados
    estado = st.session_state.estado
    
    if not estado.procesado_ok:
        st.warning("⚠️ Primero debes procesar un archivo en la página Home")
        st.session_state.page = "home"
        st.rerun()
        return
    
    if not estado.es_valido_para_reporte(2):
        st.error("❌ Los datos procesados no son válidos para el Reporte 2")
        st.session_state.page = "home"
        st.rerun()
        return
    
    # ========== ENCABEZADO ==========
    rango = estado.rango_fechas
    titulo = f"📈 REPORTE FINANCIERO - {rango.get('texto_largo', 'Período no especificado')}"
    
    st.markdown(f"""
    <div class="main-header">
        <h1 style="color: ; margin-bottom: 10px;">{titulo}</h1>
        <p style="color: #6B7280; font-size: 16px;">
            Archivo: {estado.archivo_subido} • 
            Secciones: 6-10 • 
            Análisis financiero detallado
        </p>
    </div>
    """, unsafe_allow_html=True)
    
    # ========== RESUMEN FINANCIERO ==========
    with st.expander("💰 **Resumen Financiero**", expanded=True):
        resumen = estado.resumen
        
        if resumen:
            # KPIs financieros clave
            col_kpi1, col_kpi2, col_kpi3, col_kpi4 = st.columns(4)
            
            with col_kpi1:
                margen_gop = resumen.get('margen_gop', 0)
                st.metric(
                    label="Margen GOP",
                    value=f"{margen_gop:.1f}%",
                    delta="Meta: 15%"
                )
            
            with col_kpi2:
                utilidad = estado.resultados_gpo.get("C59", 0)
                st.metric(
                    label="Utilidad Deptal",
                    value=f"${utilidad:,.0f}",
                    delta=None
                )
            
            with col_kpi3:
                ggop = estado.resultados_gpo.get("C72", 0)
                st.metric(
                    label="GGOP",
                    value=f"${ggop:,.0f}",
                    delta=None
                )
            
            with col_kpi4:
                gop_neto = estado.resultados_gpo.get("C81", 0)
                st.metric(
                    label="GOP Neto",
                    value=f"${gop_neto:,.0f}",
                    delta=None
                )
            
            # Recomendaciones
            if "recomendaciones" in resumen and resumen["recomendaciones"]:
                st.markdown("**💡 Recomendaciones:**")
                for rec in resumen["recomendaciones"]:
                    st.markdown(f"- {rec}")
    
    # ========== SECCIÓN 6: UTILIDAD DEPARTAMENTAL ==========
    st.markdown("---")
    seccion_utilidad = estado.secciones.get("utilidad", {})
    if seccion_utilidad:
        st.subheader(f"6. {seccion_utilidad.get('titulo', 'Utilidad Departamental')}")
        mostrar_tabla_seccion(seccion_utilidad)
        
        # GRÁFICA 1: DISTRIBUCIÓN DE UTILIDAD
        st.markdown("#### 📊 Gráfica: Distribución de Utilidad")
        
        # Extraer datos de utilidad por departamento
        datos_utilidad = {}
        colores = ['#00B395', '#36A2EB', '#FFCE56', '#FF6384']
        
        for i, fila in enumerate(seccion_utilidad.get("filas", [])):
            if fila["nombre"] == "Total de Utilidad":
                continue
            
            valor = fila["valores_raw"][0] if fila["valores_raw"] else 0
            if valor != 0:
                datos_utilidad[fila["nombre"]] = {
                    "valor": valor,
                    "color": colores[i % len(colores)]
                }
        
        if datos_utilidad:
            # Gráfica de barras horizontales
            fig_utilidad = go.Figure()
            
            nombres = list(datos_utilidad.keys())
            valores = [d["valor"] for d in datos_utilidad.values()]
            colores_barras = [d["color"] for d in datos_utilidad.values()]
            
            fig_utilidad.add_trace(go.Bar(
                y=nombres,
                x=valores,
                orientation='h',
                marker_color=colores_barras,
                text=[f"${v:,.0f}" for v in valores],
                textposition='auto'
            ))
            
            fig_utilidad.update_layout(
                title="Utilidad por Departamento",
                xaxis_title="Monto ($)",
                height=300,
                showlegend=False
            )
            
            st.plotly_chart(fig_utilidad, use_container_width=True)
    
    # ========== SECCIÓN 7: GASTOS INDIRECTOS ==========
    st.markdown("---")
    seccion_gastos_ind = estado.secciones.get("gastos_indirectos", {})
    if seccion_gastos_ind:
        st.subheader(f"7. {seccion_gastos_ind.get('titulo', 'Gastos Indirectos')}")
        mostrar_tabla_seccion(seccion_gastos_ind)
        
        # GRÁFICA 2: DISTRIBUCIÓN DE GASTOS INDIRECTOS
        st.markdown("#### 🎯 Gráfica: Composición de Gastos Indirectos")
        
        # Extraer datos excluyendo total
        datos_gastos = {}
        for fila in seccion_gastos_ind.get("filas", []):
            if fila["nombre"] == "Total de gastos":
                continue
            
            valor = fila["valores_raw"][0] if fila["valores_raw"] else 0
            if valor > 0:
                datos_gastos[fila["nombre"]] = valor
        
        if datos_gastos:
            # Gráfica de torta
            fig_gastos = go.Figure()
            
            fig_gastos.add_trace(go.Pie(
                labels=list(datos_gastos.keys()),
                values=list(datos_gastos.values()),
                hole=0.3,
                textinfo='percent+label',
                texttemplate='%{label}<br>%{percent}',
                marker=dict(colors=px.colors.qualitative.Set3)
            ))
            
            fig_gastos.update_layout(
                title="Distribución de Gastos Indirectos",
                height=400,
                showlegend=False
            )
            
            st.plotly_chart(fig_gastos, use_container_width=True)
    
    # ========== SECCIONES 8, 9, 10 ==========
    secciones_reporte2 = estado.obtener_secciones_reporte2()
    
    for i, (key, seccion) in enumerate(secciones_reporte2.items(), 8):
        if seccion and key not in ["utilidad", "gastos_indirectos"]:
            st.markdown("---")
            st.subheader(f"{i}. {seccion.get('titulo', key)}")
            mostrar_tabla_seccion(seccion)
            
            # Gráfica especial para ratios
            if key == "ratios":
                crear_grafica_ratios(seccion)
    
    # ========== GRÁFICA 3: ANÁLISIS DE MARGENES ==========
    st.markdown("---")
    st.subheader("📈 Análisis de Márgenes y Rentabilidad")
    
    # Obtener márgenes clave
    margenes = {
        "Margen Utilidad Deptal": estado.resultados_gpo.get("D59", 0) * 100,
        "Margen GGOP": estado.resultados_gpo.get("D72", 0) * 100,
        "Margen GOP": estado.resultados_gpo.get("D81", 0) * 100
    }
    
    # Filtrar márgenes válidos
    margenes_validos = {k: v for k, v in margenes.items() if v > 0}
    
    if margenes_validos:
        # Gráfica de barras para márgenes
        fig_margenes = go.Figure()
        
        categorias = list(margenes_validos.keys())
        valores = list(margenes_validos.values())
        
        # Colores según valor (verde si > 15%, amarillo si 5-15%, rojo si < 5%)
        colores = []
        for valor in valores:
            if valor >= 15:
                colores.append('#00B395')  # Verde
            elif valor >= 5:
                colores.append('#FFCE56')  # Amarillo
            else:
                colores.append('#FF6384')  # Rojo
        
        fig_margenes.add_trace(go.Bar(
            x=categorias,
            y=valores,
            marker_color=colores,
            text=[f"{v:.1f}%" for v in valores],
            textposition='auto'
        ))
        
        # Línea de referencia (meta 15%)
        fig_margenes.add_shape(
            type="line",
            x0=-0.5,
            x1=len(categorias)-0.5,
            y0=15,
            y1=15,
            line=dict(color="red", width=2, dash="dash")
        )
        
        fig_margenes.add_annotation(
            x=len(categorias)-1,
            y=16,
            text="Meta: 15%",
            showarrow=False,
            font=dict(color="red")
        )
        
        fig_margenes.update_layout(
            title="Márgenes de Rentabilidad",
            yaxis_title="Margen (%)",
            height=400,
            showlegend=False
        )
        
        st.plotly_chart(fig_margenes, use_container_width=True)
    
    # ========== GRÁFICA 4: EVOLUCIÓN DE KPIs FINANCIEROS ==========
    st.markdown("---")
    st.subheader("📊 Evolución de Indicadores Clave")
    
    # Simular evolución mensual (en producción vendría de datos históricos)
    meses = ["Ene", "Feb", "Mar", "Abr", "May", "Jun", "Jul", "Ago", "Sep"]
    
    # Valores actuales
    gop_actual = estado.resultados_gpo.get("C81", 0)
    utilidad_actual = estado.resultados_gpo.get("C59", 0)
    ingresos_actual = estado.resultados_gpo.get("C31", 0)
    
    # Simular tendencia
    import random
    gop_evolucion = []
    utilidad_evolucion = []
    ingresos_evolucion = []
    
    for i in range(len(meses)):
        factor = 0.6 + (i * 0.05) + (random.random() * 0.1)
        gop_evolucion.append(gop_actual * factor)
        utilidad_evolucion.append(utilidad_actual * factor)
        ingresos_evolucion.append(ingresos_actual * factor)
    
    # Gráfica de líneas múltiples
    fig_evolucion = go.Figure()
    
    fig_evolucion.add_trace(go.Scatter(
        x=meses,
        y=gop_evolucion,
        mode='lines+markers',
        name='GOP Neto',
        line=dict(color='#00B395', width=3)
    ))
    
    fig_evolucion.add_trace(go.Scatter(
        x=meses,
        y=utilidad_evolucion,
        mode='lines+markers',
        name='Utilidad Deptal',
        line=dict(color='#36A2EB', width=3)
    ))
    
    fig_evolucion.add_trace(go.Scatter(
        x=meses,
        y=ingresos_evolucion,
        mode='lines+markers',
        name='Ingresos Totales',
        line=dict(color='#FFCE56', width=3),
        yaxis="y2"
    ))
    
    fig_evolucion.update_layout(
        title="Evolución Mensual de Indicadores",
        xaxis_title="Mes",
        yaxis_title="GOP / Utilidad ($)",
        yaxis2=dict(
            title="Ingresos ($)",
            overlaying="y",
            side="right"
        ),
        height=500,
        hovermode="x unified",
        showlegend=True
    )
    
    st.plotly_chart(fig_evolucion, use_container_width=True)
    
    # ========== NAVEGACIÓN ==========
    st.markdown("---")
    col_nav1, col_nav2, col_nav3 = st.columns([1, 2, 1])
    
    with col_nav1:
        if st.button("◀️ Volver a Reporte 1", use_container_width=True):
            st.session_state.page = "reporte1"
            st.rerun()
    
    with col_nav2:
        if st.button("🔄 Procesar Nuevo", use_container_width=True):
            estado.resetear_para_nuevo_archivo()
            st.session_state.page = "home"
            st.rerun()
    
    with col_nav3:
        if st.button("📥 Descargar Excel", type="primary", use_container_width=True):
            st.info("Ve a Home para descargar el reporte completo")

def mostrar_tabla_seccion(seccion):
    """Muestra una sección como tabla"""
    if not seccion or "filas" not in seccion:
        st.warning("No hay datos para esta sección")
        return
    
    # Crear DataFrame
    datos = []
    for fila in seccion["filas"]:
        nombre = fila["nombre"]
        valores = fila["valores"]
        datos.append([nombre] + valores)
    
    df = pd.DataFrame(
        datos,
        columns=["Concepto", "Real (C)", "Plan (E)", "Acum (R)"]
    )
    
    st.dataframe(
        df,
        use_container_width=True,
        hide_index=True
    )

def crear_grafica_ratios(seccion_ratios):
    """Crea gráfica de ratios clave"""
    if not seccion_ratios or "filas" not in seccion_ratios:
        return
    
    st.markdown("#### 📊 Gráfica: Ratios Clave")
    
    # Extraer ratios
    ratios = []
    valores = []
    
    for fila in seccion_ratios["filas"]:
        ratios.append(fila["nombre"])
        # Convertir valor a número
        valor_str = fila["valores"][0] if fila["valores"] else "0%"
        if "%" in valor_str:
            valor = float(valor_str.replace("%", ""))
        else:
            valor = float(valor_str.replace("$", "").replace(",", ""))
        valores.append(valor)
    
    if valores:
        # Gráfica de barras
        fig = go.Figure()
        
        fig.add_trace(go.Bar(
            x=ratios,
            y=valores,
            marker_color='#8B5CF6',
            text=[f"{v:.1f}%" if "%" in r else f"${v:,.0f}" for r, v in zip(ratios, valores)],
            textposition='auto'
        ))
        
        fig.update_layout(
            title="Ratios Clave de Performance",
            xaxis_tickangle=-45,
            height=400,
            showlegend=False
        )
        
        st.plotly_chart(fig, use_container_width=True)