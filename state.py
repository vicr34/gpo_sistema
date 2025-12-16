"""
state.py - Maneja el estado global de la aplicación
"""

from datetime import datetime

class EstadoApp:
    """Estado global compartido entre todas las páginas"""
    
    def __init__(self):
        # ========== ESTADO DE ARCHIVOS ==========
        self.archivo_subido = None          # Nombre del archivo subido
        self.ruta_archivo_temporal = None   # Ruta temporal del Excel
        self.tamanio_archivo = 0            # Tamaño en bytes
        
        # ========== CONFIGURACIÓN DE ANÁLISIS ==========
        self.rango_fechas = {
            "inicio": datetime(2024, 9, 1),
            "termino": datetime(2024, 9, 30),
            "dias": 30,
            "texto_largo": "01/09/2024 al 30/09/2024",
            "texto_corto": "Sep 2024",
            "mes": "Septiembre",
            "anio": 2024,
            "es_mes_completo": True
        }
        
        # ========== RESULTADOS DEL PROCESAMIENTO ==========
        self.datos_extraidos = {}          # Datos crudos del extractor
        self.resultados_gpo = {}           # Resultados del processor (C10:X99)
        self.secciones = {}                # Secciones organizadas
        self.metricas_graficas = {}        # Datos para gráficas
        self.resumen = {}                  # Resumen ejecutivo
        
        # ========== ESTADO DEL PROCESAMIENTO ==========
        self.procesado_ok = False          # Indica si el procesamiento fue exitoso
        self.procesando = False            # Indica si está procesando actualmente
        self.progreso = 0                  # Progreso actual (0-100)
        self.mensaje_progreso = ""         # Mensaje descriptivo del progreso
        
        # ========== ERRORES Y MENSAJES ==========
        self.error_procesamiento = None    # Último error ocurrido
        self.errores = []                  # Historial de errores
        self.mensajes = []                 # Mensajes informativos
        self.advertencias = []             # Advertencias no críticas
        
        # ========== METADATAS ==========
        self.fecha_procesamiento = None    # Cuándo se procesó
        self.duracion_procesamiento = 0    # Duración en segundos
        self.version_sistema = "2.0"       # Versión del sistema
        
        # ========== ESTADO DE LA UI ==========
        self.pagina_actual = "home"        # Página actual
        self.vista_actual = "tabla"        # Vista actual (tabla/grafica)
        self.filtros_aplicados = {}        # Filtros activos
        self.ordenamiento = {}             # Ordenamiento actual
        
        # ========== CACHE Y PERFORMANCE ==========
        self.cache_resultados = {}         # Cache de resultados calculados
        self.ultima_actualizacion = None   # Última actualización del estado
        
    def resetear_para_nuevo_archivo(self):
        """
        Resetea el estado para procesar un nuevo archivo
        Mantiene configuración pero limpia resultados
        """
        # Limpiar resultados anteriores
        self.datos_extraidos = {}
        self.resultados_gpo = {}
        self.secciones = {}
        self.metricas_graficas = {}
        self.resumen = {}
        
        # Resetear estado de procesamiento
        self.procesado_ok = False
        self.procesando = False
        self.progreso = 0
        self.error_procesamiento = None
        
        # Limpiar errores previos
        self.errores = []
        self.mensajes = []
        self.advertencias = []
        
        # Actualizar metadata
        self.fecha_procesamiento = None
        self.duracion_procesamiento = 0
        
        # Limpiar cache
        self.cache_resultados = {}
    
    def actualizar_progreso(self, progreso, mensaje=""):
        """
        Actualiza el progreso del procesamiento
        
        Args:
            progreso: Valor entre 0 y 100
            mensaje: Mensaje descriptivo opcional
        """
        self.progreso = max(0, min(100, progreso))
        self.mensaje_progreso = mensaje
        self.ultima_actualizacion = datetime.now()
    
    def agregar_error(self, error_msg, detalle="", nivel="error"):
        """
        Agrega un error al historial
        
        Args:
            error_msg: Mensaje del error
            detalle: Detalle técnico opcional
            nivel: 'error', 'warning', 'info'
        """
        error_entry = {
            "timestamp": datetime.now().isoformat(),
            "mensaje": error_msg,
            "detalle": detalle,
            "nivel": nivel
        }
        
        if nivel == "error":
            self.errores.append(error_entry)
            self.error_procesamiento = error_msg
        elif nivel == "warning":
            self.advertencias.append(error_entry)
        else:
            self.mensajes.append(error_entry)
    
    def guardar_resultados(self, datos_extraidos, resultados_gpo, secciones, 
                          metricas_graficas, resumen):
        """
        Guarda resultados del procesamiento
        
        Args:
            datos_extraidos: Datos crudos del extractor
            resultados_gpo: Resultados calculados
            secciones: Secciones organizadas
            metricas_graficas: Datos para gráficas
            resumen: Resumen ejecutivo
        """
        self.datos_extraidos = datos_extraidos
        self.resultados_gpo = resultados_gpo
        self.secciones = secciones
        self.metricas_graficas = metricas_graficas
        self.resumen = resumen
        
        self.procesado_ok = True
        self.procesando = False
        self.progreso = 100
        self.fecha_procesamiento = datetime.now()
    
    def obtener_secciones_reporte1(self):
        """
        Obtiene las secciones para el Reporte 1 (Operativo)
        
        Returns:
            Dict con secciones 1-5
        """
        return {
            "ocupacion": self.secciones.get("ocupacion", {}),
            "ingresos": self.secciones.get("ingresos", {}),
            "costos": self.secciones.get("costos", {}),
            "nomina": self.secciones.get("nomina", {}),
            "gastos": self.secciones.get("gastos", {})
        }
    
    def obtener_secciones_reporte2(self):
        """
        Obtiene las secciones para el Reporte 2 (Financiero)
        
        Returns:
            Dict con secciones 6-10
        """
        return {
            "utilidad": self.secciones.get("utilidad", {}),
            "gastos_indirectos": self.secciones.get("gastos_indirectos", {}),
            "nomina_completa": self.secciones.get("nomina_completa", {}),
            "alimentos_bebidas": self.secciones.get("alimentos_bebidas", {}),
            "ratios": self.secciones.get("ratios", {})
        }
    
    def obtener_metricas_graficas_reporte1(self):
        """
        Obtiene métricas para gráficas del Reporte 1
        
        Returns:
            Dict con métricas para Reporte 1
        """
        kpis = self.metricas_graficas.get("kpis", {})
        tendencia = self.metricas_graficas.get("tendencia_mensual", {})
        
        return {
            "ocupacion": {
                "actual": kpis.get("ocupacion", 0),
                "tendencia": tendencia.get("ocupacion", {}),
                "titulo": "Tendencia de Ocupación"
            },
            "ingresos": {
                "actual": kpis.get("ingresos_totales", 0),
                "tendencia": tendencia.get("ingresos_totales", {}),
                "titulo": "Tendencia de Ingresos"
            },
            "margenes": {
                "actual": kpis.get("margen_utilidad", 0),
                "tendencia": tendencia.get("margen_utilidad", {}),
                "titulo": "Tendencia de Márgenes"
            }
        }
    
    def obtener_metricas_graficas_reporte2(self):
        """
        Obtiene métricas para gráficas del Reporte 2
        
        Returns:
            Dict con métricas para Reporte 2
        """
        kpis = self.metricas_graficas.get("kpis", {})
        tendencia = self.metricas_graficas.get("tendencia_mensual", {})
        
        return {
            "gop": {
                "actual": kpis.get("gop_neto", 0),
                "tendencia": tendencia.get("gop_neto", {}),
                "titulo": "Tendencia GOP Neto"
            },
            "costos_vs_ingresos": {
                "actual": {
                    "ingresos": kpis.get("ingresos_totales", 0),
                    "costos": kpis.get("costos_totales", 0)
                },
                "titulo": "Ingresos vs Costos"
            },
            "ratios_clave": {
                "actual": {
                    "tarifa_promedio": kpis.get("tarifa_promedio", 0),
                    "cheque_promedio": kpis.get("cheque_promedio", 0),
                    "margen_gop": kpis.get("margen_gop", 0)
                },
                "titulo": "Ratios Clave"
            }
        }
    
    def obtener_resumen_estado(self):
        """
        Obtiene un resumen del estado actual
        
        Returns:
            Dict con resumen
        """
        return {
            "archivo": self.archivo_subido or "Ninguno",
            "procesado": self.procesado_ok,
            "procesando": self.procesando,
            "progreso": self.progreso,
            "secciones": len(self.secciones),
            "resultados": len(self.resultados_gpo),
            "errores": len(self.errores),
            "advertencias": len(self.advertencias),
            "ultima_actualizacion": self.ultima_actualizacion.isoformat() if self.ultima_actualizacion else "Nunca"
        }
    
    def es_valido_para_reporte(self, numero_reporte):
        """
        Verifica si el estado es válido para mostrar un reporte
        
        Args:
            numero_reporte: 1 o 2
            
        Returns:
            bool indicando validez
        """
        if not self.procesado_ok:
            return False
        
        if numero_reporte == 1:
            secciones_necesarias = ["ocupacion", "ingresos", "costos", "nomina", "gastos"]
        elif numero_reporte == 2:
            secciones_necesarias = ["utilidad", "gastos_indirectos", "nomina_completa", "alimentos_bebidas", "ratios"]
        else:
            return False
        
        # Verificar que existan las secciones necesarias
        for seccion in secciones_necesarias:
            if seccion not in self.secciones:
                return False
        
        return True
    
    def limpiar_cache(self):
        """Limpia la cache de resultados"""
        self.cache_resultados = {}
    
    def to_dict(self):
        """
        Convierte el estado a dict (para debug)
        
        Returns:
            Dict con estado
        """
        return {
            "archivo_subido": self.archivo_subido,
            "procesado_ok": self.procesado_ok,
            "rango_fechas": self.rango_fechas,
            "num_secciones": len(self.secciones),
            "num_resultados": len(self.resultados_gpo),
            "errores": len(self.errores),
            "advertencias": len(self.advertencias)
        }