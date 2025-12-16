"""
orquestador.py - Coordina el procesamiento GPO con manejo de rangos de fechas
"""

import os
import json
from datetime import datetime
from extractor import LimpiadorGenerico
from processor import CalculadorGPO

class OrchestratorGPO:
    """Orquestador principal del sistema GPO con manejo de rangos de fechas"""
    
    def __init__(self, config_path="config.json"):
        """
        Inicializa el orquestador
        
        Args:
            config_path: Ruta al archivo de configuración JSON
        """
        self.config_path = config_path
        self.extractor = None
        self.processor = None
        self.ultimo_error = None
        self.resultados_procesados = None
        
        # Inicializar componentes
        self._inicializar_componentes()
    
    def _inicializar_componentes(self):
        """Inicializa extractor y otros componentes"""
        try:
            self.extractor = LimpiadorGenerico(self.config_path)
            return True
        except Exception as e:
            self.ultimo_error = f"Error inicializando extractor: {str(e)}"
            return False
    
    def procesar_con_rango(self, ruta_excel, rango_fechas):
        """
        Procesa un archivo Excel para un rango específico de fechas
        
        Args:
            ruta_excel: Ruta al archivo Excel
            rango_fechas: Dict con inicio, termino, dias, etc.
            
        Returns:
            Dict con resultados del procesamiento
        """
        try:
            # 1. VERIFICAR ARCHIVO
            if not os.path.exists(ruta_excel):
                return {
                    "success": False,
                    "error": f"Archivo no encontrado: {ruta_excel}",
                    "paso": "verificacion_archivo"
                }
            
            # 2. EXTRAER DATOS BASE
            datos_extraidos = self.extractor.extraer_datos(ruta_excel)
            
            if not datos_extraidos:
                return {
                    "success": False,
                    "error": "No se pudieron extraer datos del archivo",
                    "paso": "extraccion_datos"
                }
            
            # 3. PROCESAR CÁLCULOS GPO
            self.processor = CalculadorGPO(datos_extraidos)
            self.processor.calcular_todo()
            
            if not self.processor.resultados:
                return {
                    "success": False,
                    "error": "No se generaron resultados en el cálculo GPO",
                    "paso": "procesamiento_gpo"
                }
            
            # 4. ORGANIZAR EN SECCIONES
            secciones = self._organizar_en_secciones(self.processor.resultados)
            
            # 5. PREPARAR MÉTRICAS PARA GRÁFICAS
            metricas_graficas = self._preparar_metricas_graficas(
                self.processor.resultados,
                rango_fechas
            )
            
            # 6. GENERAR RESUMEN EJECUTIVO
            resumen = self._generar_resumen_ejecutivo(
                self.processor.resultados,
                rango_fechas
            )
            
            # 7. RETORNAR RESULTADOS COMPLETOS
            self.resultados_procesados = {
                "datos_extraidos": datos_extraidos,
                "resultados": self.processor.resultados,
                "secciones": secciones,
                "metricas_graficas": metricas_graficas,
                "resumen": resumen,
                "rango_fechas": rango_fechas
            }
            
            return {
                "success": True,
                **self.resultados_procesados
            }
            
        except Exception as e:
            error_msg = f"Error en procesamiento con rango: {type(e).__name__}: {str(e)}"
            self.ultimo_error = error_msg
            return {
                "success": False,
                "error": error_msg,
                "paso": "procesamiento_general"
            }
    
    def _organizar_en_secciones(self, resultados):
        """
        Organiza los resultados en las 10 secciones del reporte GPO
        
        Args:
            resultados: Dict con todos los resultados calculados
            
        Returns:
            Dict con las 10 secciones organizadas
        """
        # DEFINICIÓN COMPLETA DE LAS 10 SECCIONES
        estructura_secciones = {
            "ocupacion": {
                "titulo": "Sección de Ocupación",
                "filas": [
                    {"nombre": "Cuartos Ocupados", "celdas": ["C10", "E10", "R10"]},
                    {"nombre": "Cuartos Disponibles", "celdas": ["C11", "E11", "R11"]},
                    {"nombre": "Tarifa promedio", "celdas": ["C14", "E14", "R14"]},
                ]
            },
            "ingresos": {
                "titulo": "Sección de Ingresos",
                "filas": [
                    {"nombre": "Habitaciones", "celdas": ["C27", "E27", "R27"]},
                    {"nombre": "Alimentos, Bebidas y otros", "celdas": ["C28", "E28", "R28"]},
                    {"nombre": "Otros", "celdas": ["C29", "E29", "R29"]},
                    {"nombre": "Total de ingresos", "celdas": ["C31", "E31", "R31"]},
                ]
            },
            "costos": {
                "titulo": "Sección de Costos",
                "filas": [
                    {"nombre": "Alimentos", "celdas": ["C34", "E34", "R34"]},
                    {"nombre": "Bebidas", "celdas": ["C35", "E35", "R35"]},
                    {"nombre": "Otros", "celdas": ["C36", "E36", "R36"]},
                    {"nombre": "Total de Costos", "celdas": ["C38", "E38", "R38"]},
                ]
            },
            "nomina": {
                "titulo": "Sección de Nómina",
                "filas": [
                    {"nombre": "Habitaciones", "celdas": ["C41", "E41", "R41"]},
                    {"nombre": "Alimentos y Bebidas", "celdas": ["C42", "E42", "R42"]},
                    {"nombre": "Otros", "celdas": ["C43", "E43", "R43"]},
                    {"nombre": "Total de Nómina", "celdas": ["C45", "E45", "R45"]},
                ]
            },
            "gastos": {
                "titulo": "Sección de Gastos",
                "filas": [
                    {"nombre": "Habitaciones", "celdas": ["C48", "E48", "R48"]},
                    {"nombre": "Alimentos y Bebidas", "celdas": ["C49", "E49", "R49"]},
                    {"nombre": "Otros", "celdas": ["C50", "E50", "R50"]},
                    {"nombre": "Total de Gastos", "celdas": ["C52", "E52", "R52"]},
                ]
            },
            "utilidad": {
                "titulo": "Sección de Utilidad Departamental",
                "filas": [
                    {"nombre": "Habitaciones", "celdas": ["C55", "E55", "R55"]},
                    {"nombre": "Alimentos, Bebidas y otros", "celdas": ["C56", "E56", "R56"]},
                    {"nombre": "Otros", "celdas": ["C57", "E57", "R57"]},
                    {"nombre": "Total de Utilidad", "celdas": ["C59", "E59", "R59"]},
                ]
            },
            "gastos_indirectos": {
                "titulo": "Sección de Gastos Indirectos",
                "filas": [
                    {"nombre": "Admon. y Grales.", "celdas": ["C62", "E62", "R62"]},
                    {"nombre": "Entretenimiento All Inclusive", "celdas": ["C63", "E63", "R63"]},
                    {"nombre": "Ventas", "celdas": ["C64", "E64", "R64"]},
                    {"nombre": "Mantenimiento", "celdas": ["C65", "E65", "R65"]},
                    {"nombre": "Recursos humanos", "celdas": ["C66", "E66", "R66"]},
                    {"nombre": "Energéticos", "celdas": ["C67", "E67", "R67"]},
                    {"nombre": "Otros", "celdas": ["C68", "E68", "R68"]},
                    {"nombre": "Total de gastos", "celdas": ["C70", "E70", "R70"]},
                ]
            },
            "nomina_completa": {
                "titulo": "Sección de NÓMINA",
                "filas": [
                    {"nombre": "Deptales.", "celdas": ["C84", "E84", "R84"]},
                    {"nombre": "Admon. y Grales.", "celdas": ["C85", "E85", "R85"]},
                    {"nombre": "Entretenimiento AI", "celdas": ["C86", "E86", "R86"]},
                    {"nombre": "Ventas", "celdas": ["C87", "E87", "R87"]},
                    {"nombre": "Mantenimiento", "celdas": ["C88", "E88", "R88"]},
                    {"nombre": "Recursos Humanos", "celdas": ["C89", "E89", "R89"]},
                    {"nombre": "Lavanderia", "celdas": ["C90", "E90", "R90"]},
                    {"nombre": "Otros", "celdas": ["C91", "E91", "R91"]},
                    {"nombre": "Nómina Total", "celdas": ["C93", "E93", "R93"]},
                ]
            },
            "alimentos_bebidas": {
                "titulo": "Sección de Alimentos y Bebidas",
                "filas": [
                    {"nombre": "Ing Alimentos", "celdas": ["C95", "E95", "R95"]},
                    {"nombre": "Ing Bebidas", "celdas": ["C96", "E96", "R96"]},
                    {"nombre": "Ing Otros A&B", "celdas": ["C97", "E97", "R97"]},
                    {"nombre": "Total Alimentos y Bebidas", "celdas": ["C99", "E99", "R99"]},
                ]
            },
            "ratios": {
                "titulo": "Ratios Clave",
                "filas": [
                    {"nombre": "% Ocupación", "celdas": ["D13", "F13", "S13"]},
                    {"nombre": "Tarifa Promedio", "celdas": ["C14", "E14", "R14"]},
                    {"nombre": "Tarifa Efectiva", "celdas": ["C15", "E15", "R15"]},
                    {"nombre": "Cheque Promedio Alim", "celdas": ["C18", "E18", "R18"]},
                    {"nombre": "Margen Utilidad Deptal", "celdas": ["D59", "F59", "S59"]},
                    {"nombre": "Margen GOP", "celdas": ["D81", "F81", "S81"]},
                ]
            }
        }
        
        # LLENAR CADA SECCIÓN CON VALORES REALES
        secciones_llenas = {}
        
        for seccion_key, seccion_info in estructura_secciones.items():
            seccion_llena = {
                "titulo": seccion_info["titulo"],
                "filas": []
            }
            
            for fila_info in seccion_info["filas"]:
                fila_llena = {
                    "nombre": fila_info["nombre"],
                    "celdas": fila_info["celdas"],
                    "valores": [],
                    "valores_raw": [],
                    "colores": []  # Para rojo/verde luego
                }
                
                # Obtener valores de cada celda
                for celda in fila_info["celdas"]:
                    valor_raw = resultados.get(celda, 0)
                    fila_llena["valores_raw"].append(valor_raw)
                    
                    # Formatear según tipo de celda
                    if celda.startswith(("D", "F", "I", "S", "U", "X")):
                        # Porcentajes
                        valor_formateado = f"{valor_raw:.1%}" if valor_raw is not None else "0.0%"
                    else:
                        # Valores monetarios
                        if valor_raw is not None and valor_raw != 0:
                            valor_formateado = f"${valor_raw:,.0f}"
                        else:
                            valor_formateado = "$0"
                    
                    fila_llena["valores"].append(valor_formateado)
                    
                    # Determinar color (rojo/verde) - lógica básica
                    # Aquí puedes personalizar según tus criterios
                    if valor_raw is not None:
                        if "E" in celda or "F" in celda:  # Columnas de plan
                            # Comparar Real vs Plan
                            celda_real = celda.replace("E", "C").replace("F", "D")
                            valor_real = resultados.get(celda_real, 0)
                            if valor_real >= valor_raw:
                                fila_llena["colores"].append("verde")
                            else:
                                fila_llena["colores"].append("rojo")
                        else:
                            # Para otras columnas, verde si positivo
                            if valor_raw >= 0:
                                fila_llena["colores"].append("verde")
                            else:
                                fila_llena["colores"].append("rojo")
                    else:
                        fila_llena["colores"].append("gris")
                
                seccion_llena["filas"].append(fila_llena)
            
            secciones_llenas[seccion_key] = seccion_llena
        
        return secciones_llenas
    
    def _preparar_metricas_graficas(self, resultados, rango_fechas):
        """
        Prepara métricas para las gráficas de tendencia
        
        Args:
            resultados: Dict con resultados GPO
            rango_fechas: Dict con información del rango
            
        Returns:
            Dict con métricas para gráficas
        """
        # Extraer KPIs clave para gráficas
        kpis = {
            "ocupacion": resultados.get("D13", 0) * 100,  # Convertir a porcentaje
            "tarifa_promedio": resultados.get("C14", 0),
            "tarifa_efectiva": resultados.get("C15", 0),
            "cheque_promedio": resultados.get("C18", 0),
            "ingresos_totales": resultados.get("C31", 0),
            "costos_totales": resultados.get("C38", 0),
            "nomina_total": resultados.get("C45", 0),
            "gastos_totales": resultados.get("C52", 0),
            "utilidad_deptal": resultados.get("C59", 0),
            "gastos_ind_totales": resultados.get("C70", 0),
            "ggop": resultados.get("C72", 0),
            "gop_neto": resultados.get("C81", 0),
        }
        
        # Calcular márgenes
        ingresos = resultados.get("C31", 1)
        if ingresos > 0:
            kpis["margen_utilidad"] = (resultados.get("C59", 0) / ingresos) * 100
            kpis["margen_gop"] = (resultados.get("C81", 0) / ingresos) * 100
        else:
            kpis["margen_utilidad"] = 0
            kpis["margen_gop"] = 0
        
        # Generar datos para gráficas de tendencia
        # Por ahora, datos simulados para un solo mes
        # En producción, esto vendría de datos históricos
        tendencia_mensual = self._generar_tendencia_simulada(kpis, rango_fechas)
        
        return {
            "kpis": kpis,
            "tendencia_mensual": tendencia_mensual,
            "rangos_graficas": self._definir_rangos_graficas(rango_fechas)
        }
    
    def _generar_tendencia_simulada(self, kpis, rango_fechas):
        """
        Genera datos de tendencia simulados (para desarrollo)
        En producción, se usarían datos históricos reales
        
        Args:
            kpis: Dict con KPIs actuales
            rango_fechas: Información del rango
            
        Returns:
            Lista con datos de tendencia
        """
        # Simular tendencia para los últimos 6 meses
        meses = ["Abr", "May", "Jun", "Jul", "Ago", "Sep"]
        tendencia = {}
        
        for kpi, valor_actual in kpis.items():
            if isinstance(valor_actual, (int, float)):
                # Generar valores históricos simulados
                valores = []
                for i in range(len(meses)):
                    # Variación aleatoria del 80% al 120% del valor actual
                    import random
                    factor = 0.8 + (random.random() * 0.4)
                    valores.append(valor_actual * factor)
                
                tendencia[kpi] = {
                    "meses": meses,
                    "valores": valores,
                    "actual": valor_actual
                }
        
        return tendencia
    
    def _definir_rangos_graficas(self, rango_fechas):
        """
        Define cómo mostrar las gráficas según el rango seleccionado
        
        Args:
            rango_fechas: Dict con información del rango
            
        Returns:
            Configuración para gráficas
        """
        dias = rango_fechas.get("dias", 30)
        
        if dias == 1:
            # Día único - gráfica de indicador
            return {
                "tipo": "indicador",
                "eje_x": ["Día actual"],
                "descripcion": f"Valor del día {rango_fechas.get('inicio').strftime('%d/%m/%Y')}"
            }
        elif dias <= 7:
            # Semana - gráfica por día
            return {
                "tipo": "diaria",
                "eje_x": [f"Día {i+1}" for i in range(dias)],
                "descripcion": f"Tendencia diaria ({dias} días)"
            }
        elif dias <= 31:
            # Mes - gráfica por día o semana
            return {
                "tipo": "semanal",
                "eje_x": ["Sem 1", "Sem 2", "Sem 3", "Sem 4"][:((dias-1)//7)+1],
                "descripcion": f"Tendencia de {dias} días"
            }
        else:
            # Múltiples meses - gráfica mensual
            return {
                "tipo": "mensual",
                "eje_x": ["Últimos 6 meses"],
                "descripcion": "Comparativa mensual"
            }
    
    def _generar_resumen_ejecutivo(self, resultados, rango_fechas):
        """
        Genera un resumen ejecutivo de los resultados
        
        Args:
            resultados: Dict con resultados GPO
            rango_fechas: Información del rango
            
        Returns:
            Dict con resumen ejecutivo
        """
        # Extraer métricas clave para el resumen
        ingresos = resultados.get("C31", 0)
        gop_neto = resultados.get("C81", 0)
        ocupacion = resultados.get("D13", 0) * 100
        
        # Calcular márgenes
        margen_gop = (gop_neto / ingresos * 100) if ingresos > 0 else 0
        
        # Determinar estado general
        if margen_gop >= 20:
            estado = "Excelente"
            color_estado = "verde"
        elif margen_gop >= 10:
            estado = "Bueno"
            color_estado = "verde_claro"
        elif margen_gop >= 0:
            estado = "Regular"
            color_estado = "amarillo"
        else:
            estado = "Crítico"
            color_estado = "rojo"
        
        return {
            "periodo": rango_fechas.get("texto_largo", "Período no especificado"),
            "ingresos_totales": ingresos,
            "gop_neto": gop_neto,
            "ocupacion_promedio": ocupacion,
            "margen_gop": margen_gop,
            "estado_general": estado,
            "color_estado": color_estado,
            "metricas_clave": [
                {"nombre": "Ocupación", "valor": f"{ocupacion:.1f}%", "tendencia": "estable"},
                {"nombre": "Tarifa Promedio", "valor": f"${resultados.get('C14', 0):,.0f}", "tendencia": "alta"},
                {"nombre": "Margen GOP", "valor": f"{margen_gop:.1f}%", "tendencia": "estable"},
                {"nombre": "GOP Neto", "valor": f"${gop_neto:,.0f}", "tendencia": "alta"},
            ],
            "recomendaciones": self._generar_recomendaciones(resultados)
        }
    
    def _generar_recomendaciones(self, resultados):
        """
        Genera recomendaciones basadas en los resultados
        
        Args:
            resultados: Dict con resultados GPO
            
        Returns:
            Lista de recomendaciones
        """
        recomendaciones = []
        
        # Análisis de ocupación
        ocupacion = resultados.get("D13", 0) * 100
        if ocupacion < 60:
            recomendaciones.append("🚨 **Ocupación baja:** Considerar estrategias de marketing o promociones")
        elif ocupacion > 90:
            recomendaciones.append("✅ **Ocupación óptima:** Mantener estrategias actuales")
        
        # Análisis de márgenes
        margen_gop = (resultados.get("C81", 0) / resultados.get("C31", 1) * 100) if resultados.get("C31", 0) > 0 else 0
        if margen_gop < 10:
            recomendaciones.append("📉 **Margen GOP bajo:** Revisar estructura de costos y gastos")
        
        # Análisis de costos vs ingresos
        costos = resultados.get("C38", 0)
        ingresos = resultados.get("C31", 0)
        if ingresos > 0 and (costos / ingresos) > 0.4:
            recomendaciones.append("💰 **Costos elevados:** Optimizar compras y control de inventarios")
        
        return recomendaciones
    
    def exportar_reporte_excel(self, template_path, output_path):
        """
        Exporta los resultados a Excel usando plantilla
        
        Args:
            template_path: Ruta a la plantilla Excel
            output_path: Ruta donde guardar el reporte
            
        Returns:
            bool indicando éxito
        """
        if not self.processor:
            return False
        
        try:
            return self.processor.exportar_a_excel(template_path, output_path)
        except Exception as e:
            self.ultimo_error = f"Error exportando a Excel: {str(e)}"
            return False
    
    def obtener_resumen_para_ui(self):
        """
        Obtiene un resumen formateado para la UI
        
        Returns:
            Dict con resumen formateado
        """
        if not self.resultados_procesados:
            return {}
        
        return {
            "periodo": self.resultados_procesados.get("rango_fechas", {}).get("texto_largo", "N/A"),
            "secciones_procesadas": len(self.resultados_procesados.get("secciones", {})),
            "celdas_calculadas": len(self.resultados_procesados.get("resultados", {})),
            "estado": "completado" if self.resultados_procesados else "pendiente",
            "ultimo_error": self.ultimo_error
        }