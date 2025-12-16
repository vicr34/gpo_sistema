import json
import math
import os
from openpyxl import load_workbook

class CalculadorGPO:
    def __init__(self, datos_extraidos):
        # ANTES de asignar, limpia los datos
        self.datos = self._limpiar_datos(datos_extraidos)
        self.resultados = {}
        self._inicializar_matriz()
    
    def _calcular_suma_fila(self, fila_num):
        """Calcula suma de C,E,G,I,K,M,O,Q,S para una fila - VERSIÓN CON NOMBRES CORRECTOS"""
        columnas = ['C', 'E', 'G', 'I', 'K', 'M', 'O', 'Q', 'S']
        total = 0
        
        print(f"    [SUMA] Calculando T para fila equivalente a S{fila_num}")
        
        # Mapeo de nombres REALES según config_referencias.json
        # Fila en Hoja1 -> Nombres en datos extraídos
        nombres_hoja1 = {
            # Para T10 (suma fila 12)
            12: {
                'C': "Hoja1_real_plan_cuartos_ocupados",
                'E': "Hoja1_E12",
                'G': "Hoja1_G12", 
                'I': "Hoja1_I12",
                'K': "Hoja1_K12",
                'M': "Hoja1_M12",
                'O': "Hoja1_O12",
                'Q': "Hoja1_Q12",
                'S': "Hoja1_plan_cuartos_ocupados"
            },
            # Para T11 (suma fila 13)
            13: {
                'C': "Hoja1_real_plan_cuartos_disponibles",
                'E': "Hoja1_E13",
                'G': "Hoja1_G13",
                'I': "Hoja1_I13",
                'K': "Hoja1_K13",
                'M': "Hoja1_M13",
                'O': "Hoja1_O13",
                'Q': "Hoja1_Q13",
                'S': "Hoja1_plan_cuartos_disponibles"
            },
            # Para T17 (suma fila 17)
            17: {
                'C': "Hoja1_real_plan_no_cubiertos",
                'E': "Hoja1_E17",
                'G': "Hoja1_G17",
                'I': "Hoja1_I17",
                'K': "Hoja1_K17",
                'M': "Hoja1_M17",
                'O': "Hoja1_O17",
                'Q': "Hoja1_Q17",
                'S': "Hoja1_plan_no_cubiertos"
            },
            # Para T27 (suma fila 21)
            21: {
                'C': "Hoja1_real_plan_ingreso_habitaciones",
                'E': "Hoja1_E21",
                'G': "Hoja1_G21",
                'I': "Hoja1_I21",
                'K': "Hoja1_K21",
                'M': "Hoja1_M21",
                'O': "Hoja1_O21",
                'Q': "Hoja1_Q21",
                'S': "Hoja1_plan_ingreso_habitaciones"
            },
            # Para T28 (suma fila 26)
            26: {
                'C': "Hoja1_C26",
                'E': "Hoja1_E26",
                'G': "Hoja1_G26",
                'I': "Hoja1_I26",
                'K': "Hoja1_K26",
                'M': "Hoja1_M26",
                'O': "Hoja1_O26",
                'Q': "Hoja1_Q26",
                'S': "Hoja1_plan_ingreso_ayb"
            },
            # Para T29 (suma fila 29)
            29: {
                'C': "Hoja1_C29",
                'E': "Hoja1_E29",
                'G': "Hoja1_G29",
                'I': "Hoja1_I29",
                'K': "Hoja1_K29",
                'M': "Hoja1_M29",
                'O': "Hoja1_O29",
                'Q': "Hoja1_Q29",
                'S': "Hoja1_plan_ingreso_otros"
            },
            # Para T18 (suma fila 18) - cheque promedio
            18: {
                'C': "Hoja1_C18",
                'E': "Hoja1_E18",
                'G': "Hoja1_G18",
                'I': "Hoja1_I18",
                'K': "Hoja1_K18",
                'M': "Hoja1_M18",
                'O': "Hoja1_O18",
                'Q': "Hoja1_Q18",
                'S': "Hoja1_plan_cheque_promedio"
            }
        }
        
        if fila_num not in nombres_hoja1:
            print(f"    ⚠️  No hay mapeo para fila {fila_num}")
            return 0
        
        for col in columnas:
            clave = nombres_hoja1[fila_num][col]
            valor = self.datos.get(clave, 0)
            
            if valor != 0:
                print(f"    [SUMA] {col}{fila_num} ({clave}): {valor}")
            else:
                print(f"    [SUMA] {col}{fila_num} ({clave}): 0")
            
            total += valor
        
        print(f"    [SUMA] Total T para fila {fila_num} = {total}")
        return total
    
    def _calcular_columna_E(self, fila_num):
        """Calcula columna E (Plan) - VERSIÓN CORREGIDA CON DATOS REALES"""
        
        # PRIMERO: Intentar obtener directamente de resultados (si ya se calculó)
        e_key = f"E{fila_num}"
        if e_key in self.resultados and self.resultados[e_key] != 0:
            return self.resultados[e_key]
        
        # SEGUNDO: Buscar en datos extraídos con nombres CORRECTOS
        # Según tu tabla de referencias: E10 = S12, E11 = S13, E17 = S17, etc.
        
        mapeo_directo = {
            # Fila en GPO -> Nombre en datos extraídos
            10: "Hoja1_plan_cuartos_ocupados",      # S12
            11: "Hoja1_plan_cuartos_disponibles",   # S13
            17: "Hoja1_plan_no_cubiertos",          # S17
            18: "Hoja1_plan_cheque_promedio",       # S18
            21: "Hoja1_plan_no_huespedes",          # S7 (¡CUIDADO! Es S7, no S21)
            27: "Hoja1_plan_ingreso_habitaciones",  # S21
            28: "Hoja1_plan_ingreso_ayb",           # S26
            29: "Hoja1_plan_ingreso_otros",         # S29
            34: "Hoja1_plan_costo_alimentos",       # S34
            35: "Hoja1_plan_costo_bebidas",         # S35
            36: "Hoja1_plan_costo_otros",           # S36
            41: "Hoja1_plan_nomina_habitaciones",   # S45
            42: "Hoja1_plan_nomina_ayb",            # S51
            43: "Hoja1_plan_nomina_otros",          # S57
            48: "Hoja1_plan_gasto_habitaciones",    # S68
            49: "Hoja1_plan_gasto_ayb",             # S77
            50: "Hoja1_plan_gasto_otros",           # S82
        }
        
        if fila_num in mapeo_directo:
            dato_key = mapeo_directo[fila_num]
            valor = self._safe_get(dato_key, 0)
            if valor != 0:
                print(f"    [DEBUG E] Fila {fila_num}: usando {dato_key} = {valor}")
                return valor
        
        # TERCERO: Para filas que son cálculos (porcentajes, promedios)
        if fila_num == 13:  # % Ocupación Plan = E10/E11
            e10 = self._calcular_columna_E(10)
            e11 = self._calcular_columna_E(11)
            return self._safe_divide(e10, e11)
        
        elif fila_num == 14:  # Tarifa Promedio Plan = E27/E10
            e27 = self._calcular_columna_E(27)
            e10 = self._calcular_columna_E(10)
            return self._safe_divide(e27, e10)
        
        elif fila_num == 15:  # Tarifa Efectiva Plan = E27/E11
            e27 = self._calcular_columna_E(27)
            e11 = self._calcular_columna_E(11)
            return self._safe_divide(e27, e11)
        
        elif fila_num == 19:  # Ingresos A&B POR Plan = E28/E10
            e28 = self._calcular_columna_E(28)
            e10 = self._calcular_columna_E(10)
            return self._safe_divide(e28, e10)
        
        elif fila_num == 31:  # Total Ingresos Plan = E27 + E28 + E29
            e27 = self._calcular_columna_E(27)
            e28 = self._calcular_columna_E(28)
            e29 = self._calcular_columna_E(29)
            return e27 + e28 + e29
        
        elif fila_num == 38:  # Total Costos Plan = E34 + E35 + E36
            e34 = self._calcular_columna_E(34)
            e35 = self._calcular_columna_E(35)
            e36 = self._calcular_columna_E(36)
            return e34 + e35 + e36
        
        elif fila_num == 45:  # Total Nómina Plan = E41 + E42 + E43
            e41 = self._calcular_columna_E(41)
            e42 = self._calcular_columna_E(42)
            e43 = self._calcular_columna_E(43)
            return e41 + e42 + e43
        
        elif fila_num == 52:  # Total Gastos Plan = E48 + E49 + E50
            e48 = self._calcular_columna_E(48)
            e49 = self._calcular_columna_E(49)
            e50 = self._calcular_columna_E(50)
            return e48 + e49 + e50
        
        # CUARTO: Si no se encuentra, devolver 0
        print(f"    [DEBUG E] Fila {fila_num}: no se encontró valor (devolviendo 0)")
        return 0
    
    def _completar_calculos_fila(self, fila_num, c_valor):
        """Completa cálculos D, F, H, I para una fila dada su valor C"""
        try:
            # 1. Calcular E (Plan)
            e_valor = self._calcular_columna_E(fila_num)
            self.resultados[f"E{fila_num}"] = e_valor
            
            # 2. Calcular H = C - E (Variación)
            h_valor = c_valor - e_valor
            self.resultados[f"H{fila_num}"] = h_valor
            
            # 3. Calcular I = H / E (% Variación)
            i_valor = self._safe_divide(h_valor, e_valor)
            self.resultados[f"I{fila_num}"] = i_valor
            
            # 4. Calcular D y F (porcentajes sobre total)
            # Esto depende del contexto, por ahora simple
            if fila_num >= 27 and fila_num <= 31:  # Ingresos
                total_c = self.resultados.get("C31", 1)
                total_e = self.resultados.get("E31", 1)
                self.resultados[f"D{fila_num}"] = self._safe_divide(c_valor, total_c)
                self.resultados[f"F{fila_num}"] = self._safe_divide(e_valor, total_e)
            
            print(f"    [COMPLETADO] Fila {fila_num}: C={c_valor:,.2f}, E={e_valor:,.2f}, H={h_valor:,.2f}, I={i_valor:.2%}")
            
        except Exception as e:
            print(f"⚠️  Error completando fila {fila_num}: {e}")
    
    def _completar_calculos_fila(self, fila_num, c_valor):
        """Completa cálculos D, F, H, I para una fila dada su valor C"""
        try:
            # 1. Calcular E (Plan)
            e_valor = self._calcular_columna_E(fila_num)
            self.resultados[f"E{fila_num}"] = e_valor
            
            # 2. Calcular H = C - E (Variación)
            h_valor = c_valor - e_valor
            self.resultados[f"H{fila_num}"] = h_valor
            
            # 3. Calcular I = H / E (% Variación)
            i_valor = self._safe_divide(h_valor, e_valor)
            self.resultados[f"I{fila_num}"] = i_valor
            
            # 4. Calcular D y F (porcentajes sobre total)
            # Esto depende del contexto, por ahora simple
            if fila_num >= 27 and fila_num <= 31:  # Ingresos
                total_c = self.resultados.get("C31", 1)
                total_e = self.resultados.get("E31", 1)
                self.resultados[f"D{fila_num}"] = self._safe_divide(c_valor, total_c)
                self.resultados[f"F{fila_num}"] = self._safe_divide(e_valor, total_e)
            
            print(f"    [COMPLETADO] Fila {fila_num}: C={c_valor:,.2f}, E={e_valor:,.2f}, H={h_valor:,.2f}, I={i_valor:.2%}")
            
        except Exception as e:
            print(f"⚠️  Error completando fila {fila_num}: {e}")
            
    def _limpiar_datos(self, datos):
        """Convierte todos los None a 0 y asegura que sean números"""
        datos_limpios = {}
        for clave, valor in datos.items():
            if valor is None:
                datos_limpios[clave] = 0
            elif isinstance(valor, str):
                try:
                    datos_limpios[clave] = float(valor)
                except:
                    datos_limpios[clave] = 0
            elif isinstance(valor, (int, float)):
                datos_limpios[clave] = float(valor)
            else:
                datos_limpios[clave] = 0
        return datos_limpios
    
    def _inicializar_matriz(self):
        """Inicializa la matriz de resultados (filas 10-99, columnas C-X)"""
        self.columnas = ['C', 'D', 'E', 'F', 'H', 'I', 'R', 'S', 'T', 'U', 'W', 'X']
        
        for fila in range(10, 100):
            for col in self.columnas:
                self.resultados[f"{col}{fila}"] = 0.0
    
    def _safe_get(self, clave, default=0):
        return self.datos.get(clave, default)
    
    def _safe_divide(self, numerador, denominador):
        """División segura"""
        try:
            numerador = float(numerador) if numerador is not None else 0
            denominador = float(denominador) if denominador is not None else 0
            return numerador / denominador if denominador != 0 else 0
        except:
            return 0
    
    def calcular_todo(self):
        """Ejecuta cálculos en ORDEN CORRECTO de dependencias"""
        print("Calculando GPO en orden CORRECTO...")
        
        try:
            # ========== FASE 1: DATOS BASE (directos del Excel) ==========
            print("\n📊 FASE 1: DATOS BASE")
            print("  - Métricas operativas base...")
            
            # Estas solo leen datos directos, no dependen de otros cálculos
            self._calcular_fila_10()  # C10 = balanza_Q469 (directo)
            self._calcular_fila_11()  # C11 = balanza_Q470 (directo)
            self._calcular_fila_17()  # C17 = balanza_Q473 (directo)
            self._calcular_fila_21()  # C21 = balanza_Q471 (directo)
            
            # ========== FASE 2: INGRESOS (necesarios para TODO) ==========
            print("\n💰 FASE 2: INGRESOS (base para cálculos)")
            print("  - Calculando ingresos...")
            self._calcular_ingresos()  # ¡ESTE DEBE calcular C27, C28, C29, C31 PRIMERO!
            
            # ========== FASE 3: CÁLCULOS QUE DEPENDEN DE INGRESOS ==========
            print("\n🧮 FASE 3: CÁLCULOS CON INGRESOS")
            print("  - Tarifas y porcentajes...")
            
            # ESTAS dependen de C27 (ingresos habitaciones)
            self._calcular_fila_14()  # C14 = C27 / C10 ← ¡AHORA C27 EXISTE!
            self._calcular_fila_15()  # C15 = C27 / C11 ← ¡AHORA C27 EXISTE!
            self._calcular_fila_13()  # % Ocupación (necesita C10, C11, E10, E11)
            self._calcular_fila_18()  # C18 = C28 / C17 ← ¡AHORA C28 EXISTE!
            self._calcular_fila_19()  # C19 = C28 / C10 ← ¡AHORA C28 EXISTE!
            
            # ========== FASE 4: COSTOS Y GASTOS ==========
            print("\n📉 FASE 4: COSTOS Y GASTOS")
            print("  - Calculando costos...")
            self._calcular_costos()           # C34, C35, C36, C38
            self._calcular_fila_36()          # Otros costos
            self._calcular_nomina()           # C41, C42, C43, C45
            self._calcular_gastos_operativos() # C48, C49, C50, C52
            
            # ========== FASE 5: GASTOS INDIRECTOS ==========
            print("\n🏢 FASE 5: GASTOS INDIRECTOS")
            self._calcular_gastos_indirectos() # C62, C64, C70
            
            # ========== FASE 6: UTILIDADES (depende de TODO lo anterior) ==========
            print("\n📈 FASE 6: UTILIDADES")
            print("  - Calculando utilidad...")
            self._calcular_utilidad_departamental()  # C55, C56, C57, C59
            
            # ========== FASE 7: GGOP Y GOP ==========
            print("\n🎯 FASE 7: GGOP Y GOP")
            self._calcular_ggop_gop()  # C72, C77, C78, C79, C81
            
            # ========== FASE 8: DETALLES FINALES ==========
            print("\n🔍 FASE 8: DETALLES FINALES")
            self._calcular_nomina_indirecta()        # C85, C93
            self._calcular_ingresos_ayb_detallados() # C95, C96, C99
            
            print("\n🔍 FASE 9: VERIFICACIÓN FINAL")
            self._verificar_columnas_completas()
            
            print("\n✅ ¡CÁLCULO COMPLETADO EN ORDEN CORRECTO!")
            
            print("\n🔧 CORRIGIENDO ACUMULADOS FALTANTES...")
            
            # Para cada fila problemática
            for fila in [17, 27, 28, 29, 31]:
                r_key = f"R{fila}"
                t_key = f"T{fila}"
                u_key = f"U{fila}"
                w_key = f"W{fila}"
                x_key = f"X{fila}"
                
                r_valor = self.resultados.get(r_key, 0)
                t_valor = self.resultados.get(t_key, 1)
                
                # Solo corregir si están en 0 pero deberían tener valor
                if (self.resultados.get(u_key, 0) == 0 and 
                    self.resultados.get(w_key, 0) == 0 and 
                    r_valor != 0 and t_valor != 0):
                    
                    self.resultados[u_key] = self._safe_divide(r_valor, t_valor)
                    self.resultados[w_key] = r_valor - t_valor
                    self.resultados[x_key] = self._safe_divide(r_valor - t_valor, t_valor)
                    
                    print(f"    ✓ Corregido fila {fila}: U={self.resultados[u_key]:.2%}, W={self.resultados[w_key]:,.2f}")
                    
        except Exception as e:
            print(f"❌ Error en cálculo: {type(e).__name__}: {e}")
            import traceback
            traceback.print_exc()
            raise

    
    # --- MÉTRICAS OPERATIVAS (YA DEFINIDAS CORRECTAMENTE) ---
    def _calcular_fila_10(self):
        """Fila 10: Cuartos Ocupados - VERSIÓN CORREGIDA"""
        try:
            # C10 = Real contable (de balanza)
            c10 = self._safe_get("balanza_cuartos_ocupados_real")  # Q469
            self.resultados["C10"] = c10
            
            # E10 = Plan (S12 en Hoja1)
            e10 = self._safe_get("Hoja1_plan_cuartos_ocupados")   # S12 = 1,670
            self.resultados["E10"] = e10
            
            # F10 = % Real vs Plan
            self.resultados["F10"] = self._safe_divide(c10, e10)
            
            # H10 = Variación (Real contable - Plan)
            self.resultados["H10"] = c10 - e10
            self.resultados["I10"] = self._safe_divide(c10 - e10, e10)
            
            # R10 = Acumulado Real (K469 + Q469)
            k469 = self._safe_get("balanza_cuartos_ocupados_acum_anterior")
            r10 = k469 + c10
            self.resultados["R10"] = r10
            
            # ¡¡IMPORTANTE!! T10 = Suma de C12+E12+G12+... en Hoja1
            # Esto es el "real del plan acumulado"
            t10 = self._calcular_suma_fila(12)  # Suma de C12(820)+E12+...+S12(1,670)
            self.resultados["T10"] = t10
            
            # U10 = % Acumulado Real vs Plan acumulado
            self.resultados["U10"] = self._safe_divide(r10, t10)
            
            # W10 = Variación acumulada
            self.resultados["W10"] = r10 - t10
            self.resultados["X10"] = self._safe_divide(r10 - t10, t10)
            
            print(f"    F10: C10(contable)={c10}, E10(plan)={e10}, T10(acum plan)={t10}")
            
        except Exception as e:
            print(f"⚠️  Error en fila 10: {e}")
                
    def _calcular_fila_11(self):
        """Fila 11: Cuartos Disponibles"""
        try:
            c11 = self._safe_get("balanza_cuartos_disponibles_real")
            e11 = self._safe_get("Hoja1_plan_cuartos_disponibles")
            
            self.resultados["C11"] = c11
            self.resultados["E11"] = e11
            self.resultados["F11"] = self._safe_divide(c11, e11)
            self.resultados["H11"] = c11 - e11
            self.resultados["I11"] = self._safe_divide(c11 - e11, e11)
            
            # Acumulado
            k470 = self._safe_get("balanza_cuartos_disponibles_acum_anterior")
            r11 = k470 + c11
            self.resultados["R11"] = r11
            
            # Usar nuevo método
            t11 = self._calcular_suma_fila(13)  # Usa Hoja1_suma_13
            self.resultados["T11"] = t11
            
            self.resultados["U11"] = self._safe_divide(r11, t11)
            self.resultados["W11"] = r11 - t11
            self.resultados["X11"] = self._safe_divide(r11 - t11, t11)
            
            print(f"    DEBUG F11: C11={c11}, R11={r11}, T11={t11} (de Hoja1_suma_13)")
            
        except Exception as e:
            print(f"⚠️  Error en fila 11: {e}")
    
    def _calcular_fila_13(self):
        """Fila 13: % Ocupación"""
        try:
            c10 = self.resultados.get("C10", 0)
            c11 = self.resultados.get("C11", 0)
            e10 = self.resultados.get("E10", 0)
            e11 = self.resultados.get("E11", 0)
            r10 = self.resultados.get("R10", 0)
            r11 = self.resultados.get("R11", 0)
            t10 = self.resultados.get("T10", 0)
            t11 = self.resultados.get("T11", 0)
            
            # % Ocupación Real
            self.resultados["D13"] = self._safe_divide(c10, c11)
            
            # % Ocupación Plan
            self.resultados["F13"] = self._safe_divide(e10, e11)
            
            # Variación % Ocupación
            self.resultados["I13"] = self.resultados.get("D13", 0) - self.resultados.get("F13", 0)
            
            # % Ocupación Acumulado Real
            self.resultados["S13"] = self._safe_divide(r10, r11)
            
            # % Ocupación Acumulado Plan
            self.resultados["U13"] = self._safe_divide(t10, t11)
            
            # Variación % Ocupación Acumulada
            self.resultados["X13"] = self.resultados.get("S13", 0) - self.resultados.get("U13", 0)
            
            print(f"    F13: % Ocupación Real={self.resultados['D13']:.2%}, Plan={self.resultados['F13']:.2%}")
            
        except Exception as e:
            print(f"⚠️  Error en fila 13: {e}")
    
    def _calcular_fila_14(self):
    
        """Fila 14: Tarifa Promedio - CORREGIDO"""
        print(f"    [F14] Calculando tarifa promedio...")
        
        try:
            # VERIFICAR que C27 existe
            c27 = self.resultados.get("C27")
            c10 = self.resultados.get("C10")
            
            if c27 is None:
                print(f"    ⚠️  C27 no existe, calculando...")
                # Calcular C27 en el momento si falta
                r143 = self._safe_get("balanza_ingreso_habitaciones_recuperacion", 0)
                q143 = self._safe_get("balanza_ingreso_habitaciones_real", 0)
                c27 = r143 - q143
                self.resultados["C27"] = c27
                print(f"    [F14] C27 calculado: {c27:,.2f}")
            
            if c10 is None:
                c10 = self._safe_get("balanza_cuartos_ocupados_real", 0)
                self.resultados["C10"] = c10
            
            print(f"    [F14] C27 = {c27:,.2f}, C10 = {c10}")
            
            # Cálculo principal
            self.resultados["C14"] = self._safe_divide(c27, c10)
            print(f"    [F14] C14 = {c27} / {c10} = {self.resultados['C14']}")
            
            # Completar E, F, H, I para fila 14
            self._completar_calculos_fila(14, self.resultados["C14"])
            
        except Exception as e:
            print(f"    ⚠️  ERROR en fila 14: {e}")
    
    def _calcular_fila_15(self):
        """Fila 15: Tarifa Efectiva"""
        try:
            c27 = self.resultados.get("C27", 0)
            e27 = self.resultados.get("E27", 0)
            c11 = self.resultados.get("C11", 0)
            e11 = self.resultados.get("E11", 0)
            r27 = self.resultados.get("R27", 0)
            t27 = self.resultados.get("T27", 0)
            r11 = self.resultados.get("R11", 0)
            t11 = self.resultados.get("T11", 0)
            
            self.resultados["C15"] = self._safe_divide(c27, c11)
            self.resultados["E15"] = self._safe_divide(e27, e11)
            self.resultados["F15"] = self._safe_divide(self.resultados["C15"], self.resultados["E15"])
            self.resultados["H15"] = self.resultados["C15"] - self.resultados["E15"]
            self.resultados["I15"] = self._safe_divide(self.resultados["H15"], self.resultados["E15"])
            
            self.resultados["R15"] = self._safe_divide(r27, r11)
            self.resultados["T15"] = self._safe_divide(t27, t11)
            self.resultados["U15"] = self._safe_divide(self.resultados["R15"], self.resultados["T15"])
            self.resultados["W15"] = self.resultados["R15"] - self.resultados["T15"]
            self.resultados["X15"] = self._safe_divide(self.resultados["W15"], self.resultados["T15"])
            
        except Exception as e:
            print(f"⚠️  Error en fila 15: {e}")
    
    def _calcular_fila_17(self):
        
        """Fila 17: No. De Cubiertos - VERSIÓN COMPLETA CORREGIDA"""
        try:
            print(f"    [F17] Calculando fila 17...")
            
            c17 = self._safe_get("balanza_no_cubiertos_real")
            e17 = self._safe_get("Hoja1_plan_no_cubiertos")
            
            self.resultados["C17"] = c17
            self.resultados["E17"] = e17
            self.resultados["F17"] = self._safe_divide(c17, e17)
            self.resultados["H17"] = c17 - e17
            self.resultados["I17"] = self._safe_divide(c17 - e17, e17)
            
            # Acumulados
            k473 = self._safe_get("balanza_no_cubiertos_acum_anterior")
            r17 = k473 + c17
            self.resultados["R17"] = r17
            
            t17 = self._calcular_suma_fila(17)
            self.resultados["T17"] = t17
            
            # ¡ESTOS SON LOS QUE FALTAN!
            self.resultados["U17"] = self._safe_divide(r17, t17)
            self.resultados["W17"] = r17 - t17
            self.resultados["X17"] = self._safe_divide(r17 - t17, t17)
            
            print(f"    [F17] Completado: C17={c17}, R17={r17}, T17={t17}, U17={self.resultados['U17']:.2%}")
            
        except Exception as e:
            print(f"⚠️  Error en fila 17: {e}")
            import traceback
            traceback.print_exc()
    
    def _calcular_fila_18(self):
        """Fila 18: Cheque Promedio Alim"""
        try:
            c28 = self.resultados.get("C28", 0)
            c17 = self.resultados.get("C17", 0)
            e18 = self._safe_get("Hoja1_plan_cheque_promedio")
            
            self.resultados["C18"] = self._safe_divide(c28, c17)
            self.resultados["E18"] = e18
            self.resultados["F18"] = self._safe_divide(self.resultados["C18"], e18)
            self.resultados["H18"] = self.resultados["C18"] - e18
            self.resultados["I18"] = self._safe_divide(self.resultados["H18"], e18)
            
            r28 = self.resultados.get("R28", 0)
            r17 = self.resultados.get("R17", 0)
            t18 = self._safe_get("Hoja1_suma_18")
            
            self.resultados["R18"] = self._safe_divide(r28, r17)
            self.resultados["T18"] = t18
            self.resultados["U18"] = self._safe_divide(self.resultados["R18"], t18)
            self.resultados["W18"] = self.resultados["R18"] - t18
            self.resultados["X18"] = self._safe_divide(self.resultados["W18"], t18)
            
        except Exception as e:
            print(f"⚠️  Error en fila 18: {e}")
    
    def _calcular_fila_19(self):
        """Fila 19: Ingresos De AyB POR"""
        try:
            c28 = self.resultados.get("C28", 0)
            e28 = self.resultados.get("E28", 0)
            c10 = self.resultados.get("C10", 0)
            e10 = self.resultados.get("E10", 0)
            r28 = self.resultados.get("R28", 0)
            t28 = self.resultados.get("T28", 0)
            r10 = self.resultados.get("R10", 0)
            t10 = self.resultados.get("T10", 0)
            
            self.resultados["C19"] = self._safe_divide(c28, c10)
            self.resultados["E19"] = self._safe_divide(e28, e10)
            self.resultados["H19"] = self.resultados["C19"] - self.resultados["E19"]
            
            self.resultados["R19"] = self._safe_divide(r28, r10)
            self.resultados["T19"] = self._safe_divide(t28, t10)
            self.resultados["W19"] = self.resultados["R19"] - self.resultados["T19"]
            
        except Exception as e:
            print(f"⚠️  Error en fila 19: {e}")
    
    def _calcular_fila_21(self):
        """Fila 21: No. Huéspedes - VERSIÓN CORREGIDA"""
        try:
            c21 = self._safe_get("balanza_no_huespedes_real")
            e21 = self._safe_get("Hoja1_plan_no_huespedes")
            
            self.resultados["C21"] = c21
            self.resultados["E21"] = e21
            self.resultados["H21"] = c21 - e21
            self.resultados["I21"] = self._safe_divide(c21 - e21, e21)
            
            # Acumulado Real
            k471 = self._safe_get("balanza_no_huespedes_acum_anterior")
            r21 = k471 + c21
            self.resultados["R21"] = r21
            
            # T21: =+[1]Hoja1!C7+E7+G7+I7+K7+M7+O7+Q7+S7
            # ¡IMPORTANTE! Es fila 7, no 21
            t21 = self._calcular_suma_fila_especial(7)  # Necesitamos método especial para fila 7
            self.resultados["T21"] = t21
            
            # U21: =+R21/T21
            self.resultados["U21"] = self._safe_divide(r21, t21)
            
            # W21: =+R21-T21
            self.resultados["W21"] = r21 - t21
            
            # X21: =+W21/T21
            self.resultados["X21"] = self._safe_divide(r21 - t21, t21)
            
            print(f"    F21: C21={c21}, E21={e21}, R21={r21}, T21={t21}")
            
        except Exception as e:
            print(f"⚠️  Error en fila 21: {e}")

    def _calcular_suma_fila_especial(self, fila_num):
        """Método especial para filas no estándar como fila 7"""
        # Para fila 7 (T21)
        if fila_num == 7:
            columnas = ['C', 'E', 'G', 'I', 'K', 'M', 'O', 'Q', 'S']
            total = 0
            
            # Los nombres pueden ser diferentes, necesitamos ver config_referencias.json
            nombres_fila7 = {
                'C': "Hoja1_C7",
                'E': "Hoja1_E7",
                'G': "Hoja1_G7",
                'I': "Hoja1_I7",
                'K': "Hoja1_K7",
                'M': "Hoja1_M7",
                'O': "Hoja1_O7",
                'Q': "Hoja1_Q7",
                'S': "Hoja1_plan_no_huespedes"  # S7
            }
            
            for col in columnas:
                clave = nombres_fila7.get(col, f"Hoja1_{col}{fila_num}")
                valor = self.datos.get(clave, 0)
                total += valor
            
            return total
        
        # Para otras filas especiales
        return 0
    
    # --- INGRESOS ---
    
    def _calcular_ingresos(self):
        """Calcula ingresos (filas 27-31) - VERSIÓN COMPLETA CON TODOS LOS CÁLCULOS"""
        try:
            print("  - Calculando ingresos...")
            print("  ⚠️  REGLA: Todos los ingresos = recuperacion - real")
            
            # ========== 1. CALCULAR C27, C28, C29 (VALORES BASE DIARIOS) ==========
            print("    📊 Calculando valores base C (diarios)...")
            
            # C27: =+[1]balanza!R143-[1]balanza!Q143
            r143 = self._safe_get("balanza_ingreso_habitaciones_recuperacion", 0)
            q143 = self._safe_get("balanza_ingreso_habitaciones_real", 0)
            c27 = r143 - q143
            print(f"      C27 = R143({r143:,.2f}) - Q143({q143:,.2f}) = {c27:,.2f}")
            self.resultados["C27"] = c27
            
            # C28: =+[1]balanza!R145-Q145 + R151-Q151 + R154-Q154
            term1_c28 = self._safe_get("balanza_ingreso_alimentos_recuperacion", 0) - self._safe_get("balanza_ingreso_alimentos_real", 0)
            term2_c28 = self._safe_get("balanza_ingreso_bebidas_recuperacion", 0) - self._safe_get("balanza_ingreso_bebidas_real", 0)
            term3_c28 = self._safe_get("balanza_ingreso_otros_a&b_recuperacion", 0) - self._safe_get("balanza_ingreso_otros_a&b_real", 0)
            c28 = term1_c28 + term2_c28 + term3_c28
            print(f"      C28 = ({term1_c28:,.2f}) + ({term2_c28:,.2f}) + ({term3_c28:,.2f}) = {c28:,.2f}")
            self.resultados["C28"] = c28
            
            # C29: =+[1]balanza!R158-Q158 + R165-Q165 + R167-Q167
            term1_c29 = self._safe_get("balanza_ingreso_otros_1_recuperacion", 0) - self._safe_get("balanza_ingreso_otros_1_real", 0)
            term2_c29 = self._safe_get("balanza_ingreso_otros_2_recuperacion", 0) - self._safe_get("balanza_ingreso_otros_2_real", 0)
            term3_c29 = self._safe_get("balanza_ingreso_otros_3_recuperacion", 0) - self._safe_get("balanza_ingreso_otros_3_real", 0)
            c29 = term1_c29 + term2_c29 + term3_c29
            print(f"      C29 = ({term1_c29:,.2f}) + ({term2_c29:,.2f}) + ({term3_c29:,.2f}) = {c29:,.2f}")
            self.resultados["C29"] = c29
            
            # C31: =SUM(C27:C30)
            c31 = c27 + c28 + c29
            self.resultados["C31"] = c31
            print(f"      C31 (Total diario) = {c31:,.2f}")
            
            # ========== 2. CALCULAR E27, E28, E29, E31 (PLAN DIARIO) ==========
            print("    📈 Calculando valores plan E (diarios)...")
            
            # Usar método _calcular_columna_E para cada fila
            e27 = self._calcular_columna_E(27)
            e28 = self._calcular_columna_E(28)
            e29 = self._calcular_columna_E(29)
            e31 = e27 + e28 + e29  # O usar _calcular_columna_E(31)
            
            self.resultados["E27"] = e27
            self.resultados["E28"] = e28
            self.resultados["E29"] = e29
            self.resultados["E31"] = e31
            
            print(f"      E27={e27:,.2f}, E28={e28:,.2f}, E29={e29:,.2f}, E31={e31:,.2f}")
            
            # ========== 3. CALCULAR D, F, H, I (PORCENTAJES Y VARIACIONES DIARIAS) ==========
            print("    📊 Calculando porcentajes D, F, H, I (diarios)...")
            
            # D27: =+C27/C31 (% sobre total diario)
            self.resultados["D27"] = self._safe_divide(c27, c31)
            self.resultados["D28"] = self._safe_divide(c28, c31)
            self.resultados["D29"] = self._safe_divide(c29, c31)
            self.resultados["D31"] = 1.0
            
            # F27: =+E27/E31 (% plan sobre total plan diario)
            self.resultados["F27"] = self._safe_divide(e27, e31)
            self.resultados["F28"] = self._safe_divide(e28, e31)
            self.resultados["F29"] = self._safe_divide(e29, e31)
            self.resultados["F31"] = 1.0
            
            # H27: =+C27-E27 (Variación diaria)
            self.resultados["H27"] = c27 - e27
            self.resultados["H28"] = c28 - e28
            self.resultados["H29"] = c29 - e29
            self.resultados["H31"] = c31 - e31
            
            # I27: =+H27/E27 (% Variación diaria)
            self.resultados["I27"] = self._safe_divide(c27 - e27, e27)
            self.resultados["I28"] = self._safe_divide(c28 - e28, e28)
            self.resultados["I29"] = self._safe_divide(c29 - e29, e29)
            self.resultados["I31"] = self._safe_divide(c31 - e31, e31)
            
            print(f"      H27={c27-e27:,.2f} (I27={self.resultados['I27']:.2%})")
            print(f"      H28={c28-e28:,.2f} (I28={self.resultados['I28']:.2%})")
            print(f"      H29={c29-e29:,.2f} (I29={self.resultados['I29']:.2%})")
            
            # ========== 4. CALCULAR R27, R28, R29, R31 (ACUMULADOS REALES) ==========
            print("\n    🔄 Calculando acumulados R (reales)...")
            
            # R27: =+[1]balanza!V143
            r27 = self._safe_get("balanza_ingreso_habitaciones_acum_real", 0)
            self.resultados["R27"] = r27
            print(f"      R27 (V143) = {r27:,.2f}")
            
            # R28: =+[1]balanza!V145+[1]balanza!V150
            v145 = self._safe_get("balanza_ingreso_alimentos_acum_real", 0)
            v150 = self._safe_get("balanza_ingreso_ayb_acum_real", 0)
            r28 = v145 + v150
            self.resultados["R28"] = r28
            print(f"      R28 = V145({v145:,.2f}) + V150({v150:,.2f}) = {r28:,.2f}")
            
            # R29: =+[1]balanza!V158+[1]balanza!V165+[1]balanza!V167
            v158 = self._safe_get("balanza_ingreso_otros_1_acum_real", 0)
            v165 = self._safe_get("balanza_ingreso_otros_2_acum_real", 0)
            v167 = self._safe_get("balanza_ingreso_otros_3_acum_real", 0)
            r29 = v158 + v165 + v167
            self.resultados["R29"] = r29
            print(f"      R29 = V158({v158:,.2f}) + V165({v165:,.2f}) + V167({v167:,.2f}) = {r29:,.2f}")
            
            # R31: =SUM(R27:R30)
            r31 = r27 + r28 + r29
            self.resultados["R31"] = r31
            print(f"      R31 (Total acumulado real) = {r31:,.2f}")
            
            # ========== 5. CALCULAR T27, T28, T29, T31 (ACUMULADOS PLAN) ==========
            print("    📅 Calculando acumulados T (plan)...")
            
            # T27: =+[1]Hoja1!C21+E21+G21+I21+K21+M21+O21+Q21+S21
            t27 = self._calcular_suma_fila(21)
            self.resultados["T27"] = t27
            print(f"      T27 (suma fila 21) = {t27:,.2f}")
            
            # T28: =+[1]Hoja1!C26+E26+G26+I26+K26+M26+O26+Q26+S26
            t28 = self._calcular_suma_fila(26)
            self.resultados["T28"] = t28
            print(f"      T28 (suma fila 26) = {t28:,.2f}")
            
            # T29: =+[1]Hoja1!C29+E29+G29+I29+K29+M29+O29+Q29+S29
            t29 = self._calcular_suma_fila(29)
            self.resultados["T29"] = t29
            print(f"      T29 (suma fila 29) = {t29:,.2f}")
            
            # T31: =SUM(T27:T30)
            t31 = t27 + t28 + t29
            self.resultados["T31"] = t31
            print(f"      T31 (Total acumulado plan) = {t31:,.2f}")
            
            # ========== 6. CALCULAR S27, S28, S29, S31 (PORCENTAJES ACUMULADOS REALES) ==========
            print("    📊 Calculando porcentajes S (acumulados reales)...")
            
            # S27: =+R27/R31
            self.resultados["S27"] = self._safe_divide(r27, r31)
            self.resultados["S28"] = self._safe_divide(r28, r31)
            self.resultados["S29"] = self._safe_divide(r29, r31)
            self.resultados["S31"] = 1.0
            
            print(f"      S27 = {self.resultados['S27']:.2%}, S28 = {self.resultados['S28']:.2%}, S29 = {self.resultados['S29']:.2%}")
            
            # ========== 7. CALCULAR U27, U28, U29, U31 (PORCENTAJES ACUMULADOS PLAN) ==========
            print("    📈 Calculando porcentajes U (acumulados plan)...")
            
            # U27: =+T27/T31
            self.resultados["U27"] = self._safe_divide(t27, t31)
            self.resultados["U28"] = self._safe_divide(t28, t31)
            self.resultados["U29"] = self._safe_divide(t29, t31)
            self.resultados["U31"] = 1.0
            
            print(f"      U27 = {self.resultados['U27']:.2%}, U28 = {self.resultados['U28']:.2%}, U29 = {self.resultados['U29']:.2%}")
            
            # ========== 8. CALCULAR W27, W28, W29, W31 (VARIACIONES ACUMULADAS) ==========
            print("    📉 Calculando variaciones W (acumuladas)...")
            
            # W27: =+R27-T27
            self.resultados["W27"] = r27 - t27
            self.resultados["W28"] = r28 - t28
            self.resultados["W29"] = r29 - t29
            self.resultados["W31"] = r31 - t31
            
            print(f"      W27 = {r27-t27:,.2f}, W28 = {r28-t28:,.2f}, W29 = {r29-t29:,.2f}")
            print(f"      Variación total acumulada (W31) = {r31-t31:,.2f}")
            
            # ========== 9. CALCULAR X27, X28, X29, X31 (% VARIACIONES ACUMULADAS) ==========
            print("    📊 Calculando porcentajes X (% variaciones acumuladas)...")
            
            # X27: =+W27/T27
            self.resultados["X27"] = self._safe_divide(r27 - t27, t27)
            self.resultados["X28"] = self._safe_divide(r28 - t28, t28)
            self.resultados["X29"] = self._safe_divide(r29 - t29, t29)
            self.resultados["X31"] = self._safe_divide(r31 - t31, t31)
            
            print(f"      X27 = {self.resultados['X27']:.2%}, X28 = {self.resultados['X28']:.2%}, X29 = {self.resultados['X29']:.2%}")
            print(f"      X31 (Total) = {self.resultados['X31']:.2%}")
            
            # ========== 10. RESUMEN FINAL ==========
            print("\n    ✅ RESUMEN INGRESOS:")
            print(f"      Diario: C31={c31:,.2f} vs E31={e31:,.2f} (H={c31-e31:,.2f}, I={self.resultados['I31']:.2%})")
            print(f"      Acumulado: R31={r31:,.2f} vs T31={t31:,.2f} (W={r31-t31:,.2f}, X={self.resultados['X31']:.2%})")
            
            return True
            
        except Exception as e:
            print(f"❌ Error en cálculo de ingresos: {e}")
            import traceback
            traceback.print_exc()
            return False
    
    # --- COSTOS ---
    
    def _calcular_costos(self):
        """Calcula costos (filas 34-38)"""
        try:
            print("  - Calculando costos...")
            
            # Fila 34: Alimentos
            costo_alim_real = (
                self._safe_get("balanza_costo_alimentos_real", 0) -
                self._safe_get("balanza_costo_alimentos_recuperacion", 0)
            )
            self.resultados["C34"] = costo_alim_real
            
            costo_alim_plan = self._safe_get("Hoja1_plan_costo_alimentos", 0)
            self.resultados["E34"] = costo_alim_plan
            
            self.resultados["H34"] = costo_alim_plan - costo_alim_real
            self.resultados["I34"] = self._safe_divide(costo_alim_plan - costo_alim_real, costo_alim_plan)
            
            costo_alim_acum = self._safe_get("balanza_costo_alimentos_acum_real", 0)
            self.resultados["R34"] = costo_alim_acum
            
            costo_alim_plan_acum = self._safe_get("Hoja1_suma_34", 0)
            self.resultados["T34"] = costo_alim_plan_acum
            
            self.resultados["W34"] = costo_alim_plan_acum - costo_alim_acum
            self.resultados["X34"] = self._safe_divide(costo_alim_plan_acum - costo_alim_acum, costo_alim_plan_acum)
            
            # Fila 35: Bebidas
            costo_beb_real = (
                self._safe_get("balanza_costo_bebidas_real", 0) -
                self._safe_get("balanza_costo_bebidas_recuperacion", 0)
            )
            self.resultados["C35"] = costo_beb_real
            
            costo_beb_plan = self._safe_get("Hoja1_plan_costo_bebidas", 0)
            self.resultados["E35"] = costo_beb_plan
            
            self.resultados["H35"] = costo_beb_plan - costo_beb_real
            self.resultados["I35"] = self._safe_divide(costo_beb_plan - costo_beb_real, costo_beb_plan)
            
            costo_beb_acum = self._safe_get("balanza_costo_bebidas_acum_real", 0)
            self.resultados["R35"] = costo_beb_acum
            
            costo_beb_plan_acum = self._safe_get("Hoja1_suma_35", 0)
            self.resultados["T35"] = costo_beb_plan_acum
            
            self.resultados["W35"] = costo_beb_plan_acum - costo_beb_acum
            self.resultados["X35"] = self._safe_divide(costo_beb_plan_acum - costo_beb_acum, costo_beb_plan_acum)
            
            # Fila 37: (supongamos que existe, ajustar según necesidades)
            self.resultados["C37"] = 0
            self.resultados["E37"] = 0
            self.resultados["H37"] = 0
            self.resultados["I37"] = 0
            self.resultados["R37"] = 0
            self.resultados["T37"] = 0
            self.resultados["W37"] = 0
            self.resultados["X37"] = 0
        
        # Fila 38: Total de Costo - ¡CALCULAR!
            c38 = (
                self.resultados.get("C34", 0) +
                self.resultados.get("C35", 0) +
                self.resultados.get("C36", 0) +
                self.resultados.get("C37", 0)
            )
            self.resultados["C38"] = c38
        
            e38 = (
                self.resultados.get("E34", 0) +
                self.resultados.get("E35", 0) +
                self.resultados.get("E36", 0) +
                self.resultados.get("E37", 0)
            )
            self.resultados["E38"] = e38
        
            h38 = (
                self.resultados.get("H34", 0) +
                self.resultados.get("H35", 0) +
                self.resultados.get("H36", 0) +
                self.resultados.get("H37", 0)
            )
            self.resultados["H38"] = h38
        
            self.resultados["I38"] = self._safe_divide(h38, e38)
        
            # Acumulados
            r38 = (
                self.resultados.get("R34", 0) +
                self.resultados.get("R35", 0) +
                self.resultados.get("R36", 0) +
                self.resultados.get("R37", 0)
            )
            self.resultados["R38"] = r38
        
            t38 = (
            self.resultados.get("T34", 0) +
            self.resultados.get("T35", 0) +
            self.resultados.get("T36", 0) +
            self.resultados.get("T37", 0)
            )
            self.resultados["T38"] = t38
        
            w38 = (
                self.resultados.get("W34", 0) +
                self.resultados.get("W35", 0) +
                self.resultados.get("W36", 0) +
                self.resultados.get("W37", 0)
            )
            self.resultados["W38"] = w38
        
            self.resultados["X38"] = self._safe_divide(w38, t38)
        
            print(f"    DEBUG: Total Costos C38 = {c38}")
        
    
            
        except Exception as e:
            print(f"⚠️  Error en cálculo de costos: {e}")
    
    def _calcular_fila_36(self):
        """Fila 36: Otros costos - ¡FALTABA ESTE MÉTODO!"""
        try:
        # Según fórmulas: C36: =+[1]balanza!Q178-[1]balanza!R178+[1]balanza!Q180-[1]balanza!R180
            costo_otros_real = (
                self._safe_get("balanza_costo_otros_1_real", 0) -      # Q178
                self._safe_get("balanza_costo_otros_1_recuperacion", 0) +  # R178
                self._safe_get("balanza_costo_otros_2_real", 0) -      # Q180
                self._safe_get("balanza_costo_otros_2_recuperacion", 0)    # R180
            )
            self.resultados["C36"] = costo_otros_real
        
            costo_otros_plan = self._safe_get("Hoja1_plan_costo_otros", 0)
            self.resultados["E36"] = costo_otros_plan
        
            self.resultados["H36"] = costo_otros_plan - costo_otros_real
            self.resultados["I36"] = self._safe_divide(costo_otros_plan - costo_otros_real, costo_otros_plan)
        
            # Acumulados
            costo_otros_acum = (
                self._safe_get("balanza_costo_otros_1_acum_real", 0) +  # U178
                self._safe_get("balanza_costo_otros_2_acum_real", 0)    # U180
            )
            self.resultados["R36"] = costo_otros_acum
        
            costo_otros_plan_acum = self._safe_get("Hoja1_suma_36", 0)
            self.resultados["T36"] = costo_otros_plan_acum
        
            self.resultados["W36"] = costo_otros_plan_acum - costo_otros_acum
            self.resultados["X36"] = self._safe_divide(costo_otros_plan_acum - costo_otros_acum, costo_otros_plan_acum)
        
            print(f"    DEBUG: C36 (Otros costos) = {costo_otros_real}")
        
        except Exception as e:
            print(f"⚠️  Error en fila 36: {e}")
    
    def _calcular_fila_37(self):
        """Fila 37: (Si existe en tus fórmulas)"""
        # Por ahora vacía, completar si es necesario
        pass
    
    # --- MÉTODOS STUB (para completar) ---
    
    def _calcular_nomina(self):
        """Calcula nómina departamental (filas 41-45)"""
        try:
            print("  - Calculando nómina departamental...")
        
            # ========== FILA 41: HABITACIONES ==========
            # C41: =+[1]balanza!Q184-[1]balanza!R184
            # ¡CUIDADO! Para NÓMINA es Q - R (inverso de ingresos)
            q184 = self._safe_get("balanza_nomina_habitaciones_real", 0)      # Q184
            r184 = self._safe_get("balanza_nomina_habitaciones_recuperacion", 0)  # R184
            c41 = q184 - r184
        
            print(f"    C41 = Q184({q184:,.2f}) - R184({r184:,.2f}) = {c41:,.2f}")
            self.resultados["C41"] = c41
        
            e41 = self._safe_get("Hoja1_plan_nomina_habitaciones", 0)
            self.resultados["E41"] = e41
        
            # Para costos/nómina: H = Plan - Real (ahorro)
            self.resultados["H41"] = e41 - c41
            self.resultados["I41"] = self._safe_divide(e41 - c41, e41)
        
            # Acumulados
            r41 = self._safe_get("balanza_nomina_habitaciones_acum_real", 0)  # U184
            self.resultados["R41"] = r41
        
            t41 = self._safe_get("Hoja1_suma_45", 0)
            self.resultados["T41"] = t41
        
            self.resultados["W41"] = t41 - r41
            self.resultados["X41"] = self._safe_divide(t41 - r41, t41)
        
            # ========== FILA 42: ALIMENTOS Y BEBIDAS ==========
            # C42: =+[1]balanza!Q228-[1]balanza!R228
            q228 = self._safe_get("balanza_nomina_a&b_real", 0)
            r228 = self._safe_get("balanza_nomina_a&b_recuperacion", 0)
            c42 = q228 - r228
        
            self.resultados["C42"] = c42
            e42 = self._safe_get("Hoja1_plan_nomina_a&b", 0)
            self.resultados["E42"] = e42
            self.resultados["H42"] = e42 - c42
            self.resultados["I42"] = self._safe_divide(e42 - c42, e42)
        
            r42 = self._safe_get("balanza_nomina_a&b_acum_real", 0)
            self.resultados["R42"] = r42
            t42 = self._safe_get("Hoja1_suma_51", 0)
            self.resultados["T42"] = t42
            self.resultados["W42"] = t42 - r42
            self.resultados["X42"] = self._safe_divide(t42 - r42, t42)
        
            # ========== FILA 43: OTROS ==========
            # C43: =+[1]balanza!Q281-[1]balanza!R281+[1]balanza!Q276-[1]balanza!R276
            q281 = self._safe_get("balanza_nomina_otros_1_real", 0)
            r281 = self._safe_get("balanza_nomina_otros_1_recuperacion", 0)
            q276 = self._safe_get("balanza_nomina_otros_2_real", 0)
            r276 = self._safe_get("balanza_nomina_otros_2_recuperacion", 0)
            c43 = (q281 - r281) + (q276 - r276)
        
            self.resultados["C43"] = c43
            e43 = self._safe_get("Hoja1_plan_nomina_otros", 0)
            self.resultados["E43"] = e43
            self.resultados["H43"] = e43 - c43
            self.resultados["I43"] = self._safe_divide(e43 - c43, e43)
        
            r43 = (
                self._safe_get("balanza_nomina_otros_1_acum_real", 0) +
                self._safe_get("balanza_nomina_otros_2_acum_real", 0)
            )
            self.resultados["R43"] = r43
            t43 = self._safe_get("Hoja1_suma_57", 0)
            self.resultados["T43"] = t43
            self.resultados["W43"] = t43 - r43
            self.resultados["X43"] = self._safe_divide(t43 - r43, t43)
        
            # ========== FILA 45: TOTAL NÓMINA ==========
            c45 = c41 + c42 + c43
            e45 = e41 + e42 + e43
            h45 = (e41 - c41) + (e42 - c42) + (e43 - c43)
            r45 = r41 + r42 + r43
            t45 = t41 + t42 + t43
            w45 = (t41 - r41) + (t42 - r42) + (t43 - r43)
        
            self.resultados["C45"] = c45
            self.resultados["E45"] = e45
            self.resultados["H45"] = h45
            self.resultados["I45"] = self._safe_divide(h45, e45)
            self.resultados["R45"] = r45
            self.resultados["T45"] = t45
            self.resultados["W45"] = w45
            self.resultados["X45"] = self._safe_divide(w45, t45)
        
            # Porcentajes sobre total
            self.resultados["D41"] = self._safe_divide(c41, self.resultados.get("C27", 1))
            self.resultados["D42"] = self._safe_divide(c42, self.resultados.get("C28", 1))
            self.resultados["D43"] = self._safe_divide(c43, self.resultados.get("C29", 1))
            self.resultados["D45"] = self._safe_divide(c45, self.resultados.get("C31", 1))
        
            self.resultados["F41"] = self._safe_divide(e41, self.resultados.get("E27", 1))
            self.resultados["F42"] = self._safe_divide(e42, self.resultados.get("E28", 1))
            self.resultados["F43"] = self._safe_divide(e43, self.resultados.get("E29", 1))
            self.resultados["F45"] = self._safe_divide(e45, self.resultados.get("E31", 1))
        
            self.resultados["S41"] = self._safe_divide(r41, self.resultados.get("R27", 1))
            self.resultados["S42"] = self._safe_divide(r42, self.resultados.get("R28", 1))
            self.resultados["S43"] = self._safe_divide(r43, self.resultados.get("R29", 1))
            self.resultados["S45"] = self._safe_divide(r45, self.resultados.get("R31", 1))
        
            self.resultados["U41"] = self._safe_divide(t41, self.resultados.get("T27", 1))
            self.resultados["U42"] = self._safe_divide(t42, self.resultados.get("T28", 1))
            self.resultados["U43"] = self._safe_divide(t43, self.resultados.get("T29", 1))
            self.resultados["U45"] = self._safe_divide(t45, self.resultados.get("T31", 1))
        
            print(f"    ✅ Nómina calculada: Total = {c45:,.2f}")
        
        except Exception as e:
            print(f"⚠️  Error en cálculo de nómina: {e}")
    
    def _calcular_gastos_operativos(self):
        
        try:
            print("  - Calculando gastos operativos...")
        
        # ========== FILA 48: HABITACIONES ==========
        # C48: Suma de Q195, Q200, Q205, Q208, Q210, Q216, Q218, Q223 - sus respectivas R
        # Patrón: Q - R para cada par
        
            gastos_hab_q = [
                self._safe_get("balanza_gasto_habitaciones_1_real", 0),
                self._safe_get("balanza_gasto_habitaciones_2_real", 0),
                self._safe_get("balanza_gasto_habitaciones_3_real", 0),
                self._safe_get("balanza_gasto_habitaciones_4_real", 0),
                self._safe_get("balanza_gasto_habitaciones_5_real", 0),
                self._safe_get("balanza_gasto_habitaciones_6_real", 0),
                self._safe_get("balanza_gasto_habitaciones_7_real", 0),
                self._safe_get("balanza_gasto_habitaciones_8_real", 0)
            ]
        
            gastos_hab_r = [
                self._safe_get("balanza_gasto_habitaciones_1_recuperacion", 0),
                self._safe_get("balanza_gasto_habitaciones_2_recuperacion", 0),
                self._safe_get("balanza_gasto_habitaciones_3_recuperacion", 0),
                self._safe_get("balanza_gasto_habitaciones_4_recuperacion", 0),
                self._safe_get("balanza_gasto_habitaciones_5_recuperacion", 0),
                self._safe_get("balanza_gasto_habitaciones_6_recuperacion", 0),
                self._safe_get("balanza_gasto_habitaciones_7_recuperacion", 0),
                self._safe_get("balanza_gasto_habitaciones_8_recuperacion", 0)
            ]
        
            c48 = sum(q - r for q, r in zip(gastos_hab_q, gastos_hab_r))
            self.resultados["C48"] = c48
            
            e48 = self._safe_get("Hoja1_plan_gasto_habitaciones", 0)
            self.resultados["E48"] = e48
            self.resultados["H48"] = e48 - c48
            self.resultados["I48"] = self._safe_divide(e48 - c48, e48)
            
            # Acumulados (U195, U200, etc.)
            gastos_hab_u = [
                self._safe_get("balanza_gasto_habitaciones_1_acum_real", 0),
                self._safe_get("balanza_gasto_habitaciones_2_acum_real", 0),
                self._safe_get("balanza_gasto_habitaciones_3_acum_real", 0),
                self._safe_get("balanza_gasto_habitaciones_4_acum_real", 0),
                self._safe_get("balanza_gasto_habitaciones_5_acum_real", 0),
                self._safe_get("balanza_gasto_habitaciones_6_acum_real", 0),
                self._safe_get("balanza_gasto_habitaciones_7_acum_real", 0),
                self._safe_get("balanza_gasto_habitaciones_8_acum_real", 0)
            ]
            
            r48 = sum(gastos_hab_u)
            self.resultados["R48"] = r48
            
            t48 = self._safe_get("Hoja1_suma_68", 0)
            self.resultados["T48"] = t48
            self.resultados["W48"] = t48 - r48
            self.resultados["X48"] = self._safe_divide(t48 - r48, t48)
            
            # ========== FILA 49: ALIMENTOS Y BEBIDAS ==========
            gastos_ayb_q = [
                self._safe_get("balanza_gasto_a&b_1_real", 0),
                self._safe_get("balanza_gasto_a&b_2_real", 0),
                self._safe_get("balanza_gasto_a&b_3_real", 0),
                self._safe_get("balanza_gasto_a&b_4_real", 0),
                self._safe_get("balanza_gasto_a&b_5_real", 0),
                self._safe_get("balanza_gasto_a&b_6_real", 0),
                self._safe_get("balanza_gasto_a&b_7_real", 0),
                self._safe_get("balanza_gasto_a&b_8_real", 0)
            ]
            
            gastos_ayb_r = [
                self._safe_get("balanza_gasto_a&b_1_recuperacion", 0),
                self._safe_get("balanza_gasto_a&b_2_recuperacion", 0),
                self._safe_get("balanza_gasto_a&b_3_recuperacion", 0),
                self._safe_get("balanza_gasto_a&b_4_recuperacion", 0),
                self._safe_get("balanza_gasto_a&b_5_recuperacion", 0),
                self._safe_get("balanza_gasto_a&b_6_recuperacion", 0),
                self._safe_get("balanza_gasto_a&b_7_recuperacion", 0),
                self._safe_get("balanza_gasto_a&b_8_recuperacion", 0)
            ]
            
            c49 = sum(q - r for q, r in zip(gastos_ayb_q, gastos_ayb_r))
            self.resultados["C49"] = c49
            
            e49 = self._safe_get("Hoja1_plan_gasto_a&b", 0)
            self.resultados["E49"] = e49
            self.resultados["H49"] = e49 - c49
            self.resultados["I49"] = self._safe_divide(e49 - c49, e49)
            
            gastos_ayb_u = [
                self._safe_get("balanza_gasto_a&b_1_acum_real", 0),
                self._safe_get("balanza_gasto_a&b_2_acum_real", 0),
                self._safe_get("balanza_gasto_a&b_3_acum_real", 0),
                self._safe_get("balanza_gasto_a&b_4_acum_real", 0),
                self._safe_get("balanza_gasto_a&b_5_acum_real", 0),
                self._safe_get("balanza_gasto_a&b_6_acum_real", 0),
                self._safe_get("balanza_gasto_a&b_7_acum_real", 0),
                self._safe_get("balanza_gasto_a&b_8_acum_real", 0)
            ]
            
            r49 = sum(gastos_ayb_u)
            self.resultados["R49"] = r49
            
            t49 = self._safe_get("Hoja1_suma_77", 0)
            self.resultados["T49"] = t49
            self.resultados["W49"] = t49 - r49
            self.resultados["X49"] = self._safe_divide(t49 - r49, t49)
            
            # ========== FILA 50: OTROS ==========
            gastos_otros_q = [
                self._safe_get("balanza_gasto_otros_1_real", 0),
                self._safe_get("balanza_gasto_otros_2_real", 0),
                self._safe_get("balanza_gasto_otros_3_real", 0),
                self._safe_get("balanza_gasto_otros_4_real", 0),
                self._safe_get("balanza_gasto_otros_5_real", 0)
            ]
            
            gastos_otros_r = [
                self._safe_get("balanza_gasto_otros_1_recuperacion", 0),
                self._safe_get("balanza_gasto_otros_2_recuperacion", 0),
                self._safe_get("balanza_gasto_otros_3_recuperacion", 0),
                self._safe_get("balanza_gasto_otros_4_recuperacion", 0),
                self._safe_get("balanza_gasto_otros_5_recuperacion", 0)
            ]
            
            c50 = sum(q - r for q, r in zip(gastos_otros_q, gastos_otros_r))
            self.resultados["C50"] = c50
            
            e50 = self._safe_get("Hoja1_plan_gasto_otros", 0)
            self.resultados["E50"] = e50
            self.resultados["H50"] = e50 - c50
            self.resultados["I50"] = self._safe_divide(e50 - c50, e50)
            
            gastos_otros_u = [
                self._safe_get("balanza_gasto_otros_1_acum_real", 0),
                self._safe_get("balanza_gasto_otros_2_acum_real", 0),
                self._safe_get("balanza_gasto_otros_3_acum_real", 0),
                self._safe_get("balanza_gasto_otros_4_acum_real", 0),
                self._safe_get("balanza_gasto_otros_5_acum_real", 0)
            ]
            
            r50 = sum(gastos_otros_u)
            self.resultados["R50"] = r50
            
            t50 = self._safe_get("Hoja1_suma_82", 0)
            self.resultados["T50"] = t50
            self.resultados["W50"] = t50 - r50
            self.resultados["X50"] = self._safe_divide(t50 - r50, t50)
            
            # ========== FILA 52: TOTAL GASTOS ==========
            c52 = c48 + c49 + c50
            e52 = e48 + e49 + e50
            h52 = (e48 - c48) + (e49 - c49) + (e50 - c50)
            r52 = r48 + r49 + r50
            t52 = t48 + t49 + t50
            w52 = (t48 - r48) + (t49 - r49) + (t50 - r50)
            
            self.resultados["C52"] = c52
            self.resultados["E52"] = e52
            self.resultados["H52"] = h52
            self.resultados["I52"] = self._safe_divide(h52, e52)
            self.resultados["R52"] = r52
            self.resultados["T52"] = t52
            self.resultados["W52"] = w52
            self.resultados["X52"] = self._safe_divide(w52, t52)
            
            # Porcentajes
            self.resultados["D48"] = self._safe_divide(c48, self.resultados.get("C27", 1))
            self.resultados["D49"] = self._safe_divide(c49, self.resultados.get("C28", 1))
            self.resultados["D50"] = self._safe_divide(c50, self.resultados.get("C29", 1))
            self.resultados["D52"] = self._safe_divide(c52, self.resultados.get("C29", 1))
            
            self.resultados["F48"] = self._safe_divide(e48, self.resultados.get("E27", 1))
            self.resultados["F49"] = self._safe_divide(e49, self.resultados.get("E28", 1))
            self.resultados["F50"] = self._safe_divide(e50, self.resultados.get("E29", 1))
            self.resultados["F52"] = self._safe_divide(e52, self.resultados.get("E29", 1))
            
            self.resultados["S48"] = self._safe_divide(r48, self.resultados.get("R27", 1))
            self.resultados["S49"] = self._safe_divide(r49, self.resultados.get("R28", 1))
            self.resultados["S50"] = self._safe_divide(r50, self.resultados.get("R29", 1))
            self.resultados["S52"] = self._safe_divide(r52, self.resultados.get("R29", 1))
            
            self.resultados["U48"] = self._safe_divide(t48, self.resultados.get("T27", 1))
            self.resultados["U49"] = self._safe_divide(t49, self.resultados.get("T28", 1))
            self.resultados["U50"] = self._safe_divide(t50, self.resultados.get("T29", 1))
            self.resultados["U52"] = self._safe_divide(t52, self.resultados.get("T29", 1))
            
            print(f"    ✅ Gastos operativos calculados: Total = {c52:,.2f}")
        
        except Exception as e:
            print(f"⚠️  Error en cálculo de gastos operativos: {e}")
        
    def _calcular_utilidad_departamental(self):
        """Calcula utilidad departamental (filas 55-59)"""
        try:
            print("  - Calculando utilidad departamental...")
            
            # ========== FILA 55: HABITACIONES ==========
            # C55: =+C27-C41-C48 (Ingresos - Nómina - Gastos)
            c55 = (
                self.resultados.get("C27", 0) -
                self.resultados.get("C41", 0) -
                self.resultados.get("C48", 0)
            )
            self.resultados["C55"] = c55
            
            e55 = (
                self.resultados.get("E27", 0) -
                self.resultados.get("E41", 0) -
                self.resultados.get("E48", 0)
            )
            self.resultados["E55"] = e55
            
            # Porcentaje sobre ingresos
            self.resultados["D55"] = self._safe_divide(c55, self.resultados.get("C27", 1))
            self.resultados["F55"] = self._safe_divide(e55, self.resultados.get("E27", 1))
            
            self.resultados["H55"] = c55 - e55
            self.resultados["I55"] = self._safe_divide(c55 - e55, e55)
            
            # Acumulados
            r55 = (
                self.resultados.get("R27", 0) -
                self.resultados.get("R41", 0) -
                self.resultados.get("R48", 0)
            )
            self.resultados["R55"] = r55
            
            t55 = (
                self.resultados.get("T27", 0) -
                self.resultados.get("T41", 0) -
                self.resultados.get("T48", 0)
            )
            self.resultados["T55"] = t55
            
            self.resultados["S55"] = self._safe_divide(r55, self.resultados.get("R27", 1))
            self.resultados["U55"] = self._safe_divide(t55, self.resultados.get("T27", 1))
            
            self.resultados["W55"] = r55 - t55
            self.resultados["X55"] = self._safe_divide(r55 - t55, t55)
            
            # ========== FILA 56: ALIMENTOS, BEBIDAS Y OTROS ==========
            # C56: =+C28-C34-C35-C42-C49
            c56 = (
                self.resultados.get("C28", 0) -
                self.resultados.get("C34", 0) -
                self.resultados.get("C35", 0) -
                self.resultados.get("C42", 0) -
                self.resultados.get("C49", 0)
            )
            self.resultados["C56"] = c56
            
            e56 = (
                self.resultados.get("E28", 0) -
                self.resultados.get("E34", 0) -
                self.resultados.get("E35", 0) -
                self.resultados.get("E42", 0) -
                self.resultados.get("E49", 0)
            )
            self.resultados["E56"] = e56
            
            self.resultados["D56"] = self._safe_divide(c56, self.resultados.get("C28", 1))
            self.resultados["F56"] = self._safe_divide(e56, self.resultados.get("E28", 1))
            self.resultados["H56"] = c56 - e56
            self.resultados["I56"] = self._safe_divide(c56 - e56, e56)
            
            r56 = (
                self.resultados.get("R28", 0) -
                self.resultados.get("R34", 0) -
                self.resultados.get("R35", 0) -
                self.resultados.get("R42", 0) -
                self.resultados.get("R49", 0)
            )
            self.resultados["R56"] = r56
            
            t56 = (
                self.resultados.get("T28", 0) -
                self.resultados.get("T34", 0) -
                self.resultados.get("T35", 0) -
                self.resultados.get("T42", 0) -
                self.resultados.get("T49", 0)
            )
            self.resultados["T56"] = t56
            
            self.resultados["S56"] = self._safe_divide(r56, self.resultados.get("R28", 1))
            self.resultados["U56"] = self._safe_divide(t56, self.resultados.get("T28", 1))
            self.resultados["W56"] = r56 - t56
            self.resultados["X56"] = self._safe_divide(r56 - t56, t56)
            
            # ========== FILA 57: OTROS ==========
            # C57: =+C29-C36-C43-C50
            c57 = (
                self.resultados.get("C29", 0) -
                self.resultados.get("C36", 0) -
                self.resultados.get("C43", 0) -
                self.resultados.get("C50", 0)
            )
            self.resultados["C57"] = c57
            
            e57 = (
                self.resultados.get("E29", 0) -
                self.resultados.get("E36", 0) -
                self.resultados.get("E43", 0) -
                self.resultados.get("E50", 0)
            )
            self.resultados["E57"] = e57
            
            self.resultados["D57"] = self._safe_divide(c57, self.resultados.get("C29", 1))
            self.resultados["F57"] = self._safe_divide(e57, self.resultados.get("E29", 1))
            self.resultados["H57"] = c57 - e57
            self.resultados["I57"] = self._safe_divide(c57 - e57, e57)
            
            r57 = (
                self.resultados.get("R29", 0) -
                self.resultados.get("R36", 0) -
                self.resultados.get("R43", 0) -
                self.resultados.get("R50", 0)
            )
            self.resultados["R57"] = r57
            
            t57 = (
                self.resultados.get("T29", 0) -
                self.resultados.get("T36", 0) -
                self.resultados.get("T43", 0) -
                self.resultados.get("T50", 0)
            )
            self.resultados["T57"] = t57
            
            self.resultados["S57"] = self._safe_divide(r57, self.resultados.get("R29", 1))
            self.resultados["U57"] = self._safe_divide(t57, self.resultados.get("T29", 1))
            self.resultados["W57"] = r57 - t57
            self.resultados["X57"] = self._safe_divide(r57 - t57, t57)
            
            # ========== FILA 59: TOTAL UTILIDAD DEPARTAMENTAL ==========
            c59 = c55 + c56 + c57
            e59 = e55 + e56 + e57
            h59 = (c55 - e55) + (c56 - e56) + (c57 - e57)
            r59 = r55 + r56 + r57
            t59 = t55 + t56 + t57
            w59 = (r55 - t55) + (r56 - t56) + (r57 - t57)
            
            self.resultados["C59"] = c59
            self.resultados["E59"] = e59
            self.resultados["D59"] = self._safe_divide(c59, self.resultados.get("C31", 1))
            self.resultados["F59"] = self._safe_divide(e59, self.resultados.get("E31", 1))
            self.resultados["H59"] = h59
            self.resultados["I59"] = self._safe_divide(h59, e59)
            self.resultados["R59"] = r59
            self.resultados["S59"] = self._safe_divide(r59, self.resultados.get("R31", 1))
            self.resultados["T59"] = t59
            self.resultados["U59"] = self._safe_divide(t59, self.resultados.get("T31", 1))
            self.resultados["W59"] = w59
            self.resultados["X59"] = self._safe_divide(w59, t59)
            
            print(f"    ✅ Utilidad departamental: Hab={c55:,.2f}, A&B={c56:,.2f}, Otros={c57:,.2f}, Total={c59:,.2f}")
            
        except Exception as e:
            print(f"⚠️  Error en cálculo de utilidad departamental: {e}")
    
    def _calcular_gastos_indirectos(self):
        """Calcula gastos indirectos (filas 62-70)"""
        try:
            print("  - Calculando gastos indirectos...")
            
            # ========== FILA 62: ADMON. Y GENERALES ==========
            # Suma de varios pares Q-R
            gastos_admon_q = [
                self._safe_get("balanza_gasto_admon_1_real", 0),
                self._safe_get("balanza_gasto_admon_2_real", 0),
                self._safe_get("balanza_gasto_admon_3_real", 0),
                self._safe_get("balanza_gasto_admon_4_real", 0),
                self._safe_get("balanza_gasto_admon_5_real", 0),
                self._safe_get("balanza_gasto_admon_6_real", 0),
                self._safe_get("balanza_gasto_admon_7_real", 0),
                self._safe_get("balanza_gasto_admon_8_real", 0),
                self._safe_get("balanza_gasto_admon_9_real", 0),
                self._safe_get("balanza_gasto_admon_10_real", 0)
            ]
            
            gastos_admon_r = [
                self._safe_get("balanza_gasto_admon_1_recuperacion", 0),
                self._safe_get("balanza_gasto_admon_2_recuperacion", 0),
                self._safe_get("balanza_gasto_admon_3_recuperacion", 0),
                self._safe_get("balanza_gasto_admon_4_recuperacion", 0),
                self._safe_get("balanza_gasto_admon_5_recuperacion", 0),
                self._safe_get("balanza_gasto_admon_6_recuperacion", 0),
                self._safe_get("balanza_gasto_admon_7_recuperacion", 0),
                self._safe_get("balanza_gasto_admon_8_recuperacion", 0),
                self._safe_get("balanza_gasto_admon_9_recuperacion", 0),
                self._safe_get("balanza_gasto_admon_10_recuperacion", 0)
            ]
            
            c62 = sum(q - r for q, r in zip(gastos_admon_q, gastos_admon_r))
            self.resultados["C62"] = c62
            
            e62 = self._safe_get("Hoja1_plan_gasto_admon", 0)
            self.resultados["E62"] = e62
            self.resultados["H62"] = e62 - c62
            self.resultados["I62"] = self._safe_divide(e62 - c62, e62)
            
            # Acumulados
            gastos_admon_u = [
                self._safe_get("balanza_gasto_admon_1_acum_real", 0),
                self._safe_get("balanza_gasto_admon_2_acum_real", 0),
                self._safe_get("balanza_gasto_admon_3_acum_real", 0),
                self._safe_get("balanza_gasto_admon_4_acum_real", 0),
                self._safe_get("balanza_gasto_admon_5_acum_real", 0),
                self._safe_get("balanza_gasto_admon_6_acum_real", 0),
                self._safe_get("balanza_gasto_admon_7_acum_real", 0),
                self._safe_get("balanza_gasto_admon_8_acum_real", 0),
                self._safe_get("balanza_gasto_admon_9_acum_real", 0),
                self._safe_get("balanza_gasto_admon_10_acum_real", 0)
            ]
            
            r62 = sum(gastos_admon_u)
            self.resultados["R62"] = r62
            
            t62 = self._safe_get("Hoja1_suma_100", 0)
            self.resultados["T62"] = t62
            self.resultados["W62"] = t62 - r62
            self.resultados["X62"] = self._safe_divide(t62 - r62, t62)
            
            # Porcentaje sobre ingresos totales
            self.resultados["D62"] = self._safe_divide(c62, self.resultados.get("C31", 1))
            self.resultados["F62"] = self._safe_divide(e62, self.resultados.get("E31", 1))
            self.resultados["S62"] = self._safe_divide(r62, self.resultados.get("R31", 1))
            self.resultados["U62"] = self._safe_divide(t62, self.resultados.get("T31", 1))
            
            # ========== FILA 63: ENTERTAINMENT ALL INCLUSIVE ==========
            # Según fórmulas: C63: 0 (siempre cero)
            self.resultados["C63"] = 0
            self.resultados["E63"] = 0
            self.resultados["H63"] = 0
            self.resultados["I63"] = 0
            self.resultados["R63"] = 0
            self.resultados["T63"] = 0
            self.resultados["W63"] = 0
            self.resultados["X63"] = 0
            self.resultados["D63"] = 0
            self.resultados["F63"] = 0
            self.resultados["S63"] = 0
            self.resultados["U63"] = 0
            
            # ========== FILA 64: VENTAS ==========
            gastos_ventas_q = [
                self._safe_get("balanza_gasto_ventas_1_real", 0),
                self._safe_get("balanza_gasto_ventas_2_real", 0),
                self._safe_get("balanza_gasto_ventas_3_real", 0),
                self._safe_get("balanza_gasto_ventas_4_real", 0),
                self._safe_get("balanza_gasto_ventas_5_real", 0),
                self._safe_get("balanza_gasto_ventas_6_real", 0),
                self._safe_get("balanza_gasto_ventas_7_real", 0)
            ]
            
            gastos_ventas_r = [
                self._safe_get("balanza_gasto_ventas_1_recuperacion", 0),
                self._safe_get("balanza_gasto_ventas_2_recuperacion", 0),
                self._safe_get("balanza_gasto_ventas_3_recuperacion", 0),
                self._safe_get("balanza_gasto_ventas_4_recuperacion", 0),
                self._safe_get("balanza_gasto_ventas_5_recuperacion", 0),
                self._safe_get("balanza_gasto_ventas_6_recuperacion", 0),
                self._safe_get("balanza_gasto_ventas_7_recuperacion", 0)
            ]
            
            c64 = sum(q - r for q, r in zip(gastos_ventas_q, gastos_ventas_r))
            self.resultados["C64"] = c64
            
            e64 = self._safe_get("Hoja1_plan_gasto_ventas", 0)
            self.resultados["E64"] = e64
            self.resultados["H64"] = e64 - c64
            self.resultados["I64"] = self._safe_divide(e64 - c64, e64)
            
            gastos_ventas_u = [
                self._safe_get("balanza_gasto_ventas_1_acum_real", 0),
                self._safe_get("balanza_gasto_ventas_2_acum_real", 0),
                self._safe_get("balanza_gasto_ventas_3_acum_real", 0),
                self._safe_get("balanza_gasto_ventas_4_acum_real", 0),
                self._safe_get("balanza_gasto_ventas_5_acum_real", 0),
                self._safe_get("balanza_gasto_ventas_6_acum_real", 0),
                self._safe_get("balanza_gasto_ventas_7_acum_real", 0)
            ]
            
            r64 = sum(gastos_ventas_u)
            self.resultados["R64"] = r64
            
            t64 = self._safe_get("Hoja1_suma_105", 0)
            self.resultados["T64"] = t64
            self.resultados["W64"] = t64 - r64
            self.resultados["X64"] = self._safe_divide(t64 - r64, t64)
            
            self.resultados["D64"] = self._safe_divide(c64, self.resultados.get("C31", 1))
            self.resultados["F64"] = self._safe_divide(e64, self.resultados.get("E31", 1))
            self.resultados["S64"] = self._safe_divide(r64, self.resultados.get("R31", 1))
            self.resultados["U64"] = self._safe_divide(t64, self.resultados.get("T31", 1))
            
            # ========== FILA 70: TOTAL GASTOS INDIRECTOS ==========
            # Sumar filas 62-69 (por ahora solo 62, 63, 64)
            c70 = c62 + 0 + c64  # + otros cuando existan
            e70 = e62 + 0 + e64
            h70 = (e62 - c62) + 0 + (e64 - c64)
            r70 = r62 + 0 + r64
            t70 = t62 + 0 + t64
            w70 = (t62 - r62) + 0 + (t64 - r64)
            
            self.resultados["C70"] = c70
            self.resultados["E70"] = e70
            self.resultados["D70"] = self._safe_divide(c70, self.resultados.get("C31", 1))
            self.resultados["F70"] = self._safe_divide(e70, self.resultados.get("E31", 1))
            self.resultados["H70"] = h70
            self.resultados["I70"] = self._safe_divide(h70, e70)
            self.resultados["R70"] = r70
            self.resultados["S70"] = self._safe_divide(r70, self.resultados.get("R31", 1))
            self.resultados["T70"] = t70
            self.resultados["U70"] = self._safe_divide(t70, self.resultados.get("T31", 1))
            self.resultados["W70"] = w70
            self.resultados["X70"] = self._safe_divide(w70, t70)
            
            print(f"    ✅ Gastos indirectos: Admon={c62:,.2f}, Ventas={c64:,.2f}, Total={c70:,.2f}")
            
        except Exception as e:
            print(f"⚠️  Error en cálculo de gastos indirectos: {e}")
    
    def _calcular_ggop_gop(self):
    
        """Calcula GGOP y GOP Neto (filas 72-81)"""
        try:
            print("  - Calculando GGOP y GOP...")
            
            # ========== FILA 72: G.G.O.P. (Gross Operating Profit) ==========
            # C72: =+C59-C70 (Utilidad Dept - Gastos Indirectos)
            c72 = self.resultados.get("C59", 0) - self.resultados.get("C70", 0)
            self.resultados["C72"] = c72
            
            e72 = self.resultados.get("E59", 0) - self.resultados.get("E70", 0)
            self.resultados["E72"] = e72
            
            # Porcentajes sobre ingresos
            self.resultados["D72"] = self._safe_divide(c72, self.resultados.get("C31", 1))
            self.resultados["F72"] = self._safe_divide(e72, self.resultados.get("E31", 1))
            
            self.resultados["H72"] = c72 - e72
            self.resultados["I72"] = self._safe_divide(c72 - e72, e72)
            
            # Acumulados
            r72 = self.resultados.get("R59", 0) - self.resultados.get("R70", 0)
            self.resultados["R72"] = r72
            
            t72 = self.resultados.get("T59", 0) - self.resultados.get("T70", 0)
            self.resultados["T72"] = t72
            
            self.resultados["S72"] = self._safe_divide(r72, self.resultados.get("R31", 1))
            self.resultados["U72"] = self._safe_divide(t72, self.resultados.get("T31", 1))
            
            self.resultados["W72"] = r72 - t72
            self.resultados["X72"] = self._safe_divide(r72 - t72, t72)
            
            # ========== FILA 77: CUOTA ÚNICA ==========
            # C77: =+[1]balanza!Q379-[1]balanza!R379
            q379 = self._safe_get("balanza_cuota_unica_real", 0)
            r379 = self._safe_get("balanza_cuota_unica_recuperacion", 0)
            c77 = q379 - r379
            
            self.resultados["C77"] = c77
            
            e77 = self._safe_get("Hoja1_plan_cuota_unica", 0)
            self.resultados["E77"] = e77
            self.resultados["H77"] = e77 - c77
            self.resultados["I77"] = self._safe_divide(e77 - c77, e77)
            
            # Porcentaje sobre ingresos habitaciones
            self.resultados["D77"] = self._safe_divide(c77, self.resultados.get("C27", 1))
            self.resultados["F77"] = self._safe_divide(e77, self.resultados.get("E27", 1))
            
            # Acumulados
            r77 = self._safe_get("balanza_cuota_unica_acum_real", 0)
            self.resultados["R77"] = r77
            
            t77 = self._safe_get("Hoja1_suma_151", 0)
            self.resultados["T77"] = t77
            
            self.resultados["S77"] = self._safe_divide(r77, self.resultados.get("R27", 1))
            self.resultados["U77"] = self._safe_divide(t77, self.resultados.get("T27", 1))
            
            self.resultados["W77"] = t77 - r77
            self.resultados["X77"] = self._safe_divide(t77 - r77, t77)
            
            # ========== FILA 78: FEE FRANQUICIA ==========
            # C78: =+[1]balanza!Q380-[1]balanza!R380
            q380 = self._safe_get("balanza_fee_franquicia_real", 0)
            r380 = self._safe_get("balanza_fee_franquicia_recuperacion", 0)
            c78 = q380 - r380
            
            self.resultados["C78"] = c78
            
            e78 = self._safe_get("Hoja1_plan_fee_franquicia", 0)
            self.resultados["E78"] = e78
            self.resultados["H78"] = e78 - c78
            self.resultados["I78"] = self._safe_divide(e78 - c78, e78)
            
            self.resultados["D78"] = self._safe_divide(c78, self.resultados.get("C27", 1))
            self.resultados["F78"] = self._safe_divide(e78, self.resultados.get("E27", 1))
            
            r78 = self._safe_get("balanza_fee_franquicia_acum_real", 0)
            self.resultados["R78"] = r78
            
            t78 = self._safe_get("Hoja1_suma_152", 0)
            self.resultados["T78"] = t78
            
            self.resultados["S78"] = self._safe_divide(r78, self.resultados.get("R27", 1))
            self.resultados["U78"] = self._safe_divide(t78, self.resultados.get("T27", 1))
            
            self.resultados["W78"] = t78 - r78
            self.resultados["X78"] = self._safe_divide(t78 - r78, t78)
            
            # ========== FILA 79: FEE ÚNICO ==========
            # C79: =+[1]balanza!Q381-[1]balanza!R381
            q381 = self._safe_get("balanza_fee_unico_real", 0)
            r381 = self._safe_get("balanza_fee_unico_recuperacion", 0)
            c79 = q381 - r381
            
            self.resultados["C79"] = c79
            
            e79 = self._safe_get("Hoja1_plan_fee_unico", 0)
            self.resultados["E79"] = e79
            self.resultados["H79"] = e79 - c79
            self.resultados["I79"] = self._safe_divide(e79 - c79, e79)
            
            self.resultados["D79"] = self._safe_divide(c79, self.resultados.get("C27", 1))
            self.resultados["F79"] = self._safe_divide(e79, self.resultados.get("E27", 1))
            
            r79 = self._safe_get("balanza_fee_unico_acum_real", 0)
            self.resultados["R79"] = r79
            
            t79 = self._safe_get("Hoja1_suma_153", 0)
            self.resultados["T79"] = t79
            
            self.resultados["S79"] = self._safe_divide(r79, self.resultados.get("R27", 1))
            self.resultados["U79"] = self._safe_divide(t79, self.resultados.get("T27", 1))
            
            self.resultados["W79"] = t79 - r79
            self.resultados["X79"] = self._safe_divide(t79 - r79, t79)
            
            # ========== FILA 81: G.O.P. NETO ==========
            # C81: =+C72-C77-C78-C79 (GGOP - Cuotas/Fees)
            c81 = c72 - c77 - c78 - c79
            self.resultados["C81"] = c81
            
            e81 = e72 - e77 - e78 - e79
            self.resultados["E81"] = e81
            
            self.resultados["D81"] = self._safe_divide(c81, self.resultados.get("C27", 1))
            self.resultados["F81"] = self._safe_divide(e81, self.resultados.get("E27", 1))
            
            h81 = (c72 - e72) - (c77 - e77) - (c78 - e78) - (c79 - e79)
            self.resultados["H81"] = h81
            
            # ¡CUIDADO! En fórmulas: I81: =+H81/H27 (no /E27 como otros)
            h27 = self.resultados.get("H27", 1)
            self.resultados["I81"] = self._safe_divide(h81, h27)
            
            # Acumulados
            r81 = r72 - r77 - r78 - r79
            self.resultados["R81"] = r81
            
            t81 = t72 - t77 - t78 - t79
            self.resultados["T81"] = t81
            
            self.resultados["S81"] = self._safe_divide(r81, self.resultados.get("R27", 1))
            self.resultados["U81"] = self._safe_divide(t81, self.resultados.get("T27", 1))
            
            w81 = (r72 - t72) - (r77 - t77) - (r78 - t78) - (r79 - t79)
            self.resultados["W81"] = w81
            
            # ¡CUIDADO! X81: =+W81/W27 (no /T27 como otros)
            w27 = self.resultados.get("W27", 1)
            self.resultados["X81"] = self._safe_divide(w81, w27)
            
            print(f"    ✅ GGOP = {c72:,.2f}, GOP Neto = {c81:,.2f}")
            print(f"    Cuotas/Fees: Cuota={c77:,.2f}, Franquicia={c78:,.2f}, Único={c79:,.2f}")
            
        except Exception as e:
            print(f"⚠️  Error en cálculo GGOP/GOP: {e}")
    
    def _calcular_nomina_indirecta(self):
        """Calcula nómina indirecta (filas 85-93)"""
        try:
            print("  - Calculando nómina indirecta...")
            
            # ========== FILA 85: ADMON. Y GENERALES ==========
            # C85: =+[1]balanza!Q310-[1]balanza!R310
            q310 = self._safe_get("balanza_nomina_admon_real", 0)
            r310 = self._safe_get("balanza_nomina_admon_recuperacion", 0)
            c85 = q310 - r310
            
            self.resultados["C85"] = c85
            
            e85 = self._safe_get("Hoja1_plan_nomina_admon", 0)
            self.resultados["E85"] = e85
            self.resultados["H85"] = e85 - c85
            self.resultados["I85"] = self._safe_divide(e85 - c85, e85)
            
            # Porcentaje sobre ingresos totales
            self.resultados["D85"] = self._safe_divide(c85, self.resultados.get("C31", 1))
            self.resultados["F85"] = self._safe_divide(e85, self.resultados.get("E31", 1))
            
            # Acumulados
            r85 = self._safe_get("balanza_nomina_admon_acum_real", 0)
            self.resultados["R85"] = r85
            
            t85 = self._safe_get("Hoja1_suma_129", 0)
            self.resultados["T85"] = t85
            
            self.resultados["S85"] = self._safe_divide(r85, self.resultados.get("R31", 1))
            self.resultados["U85"] = self._safe_divide(t85, self.resultados.get("T31", 1))
            
            self.resultados["W85"] = t85 - r85
            self.resultados["X85"] = self._safe_divide(t85 - r85, t85)
            
            # ========== FILA 93: NÓMINA TOTAL (DIRECTA + INDIRECTA) ==========
            # C93: =SUM(C85:C92) - pero por ahora solo C85
            c93 = c85
            e93 = e85
            h93 = e85 - c85
            r93 = r85
            t93 = t85
            w93 = t85 - r85
            
            self.resultados["C93"] = c93
            self.resultados["E93"] = e93
            self.resultados["D93"] = self._safe_divide(c93, self.resultados.get("C31", 1))
            self.resultados["F93"] = self._safe_divide(e93, self.resultados.get("E31", 1))
            self.resultados["H93"] = h93
            self.resultados["I93"] = self._safe_divide(h93, e93)
            self.resultados["R93"] = r93
            self.resultados["S93"] = self._safe_divide(r93, self.resultados.get("R31", 1))
            self.resultados["T93"] = t93
            self.resultados["U93"] = self._safe_divide(t93, self.resultados.get("T31", 1))
            self.resultados["W93"] = w93
            self.resultados["X93"] = self._safe_divide(w93, t93)
            
            print(f"    ✅ Nómina indirecta (Admon): {c85:,.2f}")
            print(f"    Nómina Total (Directa+Indirecta): {c93 + self.resultados.get('C45',0):,.2f}")
            
        except Exception as e:
            print(f"⚠️  Error en cálculo de nómina indirecta: {e}")
    
    def _calcular_ingresos_ayb_detallados(self):
    
        """Calcula ingresos A&B detallados (filas 95-99)"""
        try:
            print("  - Calculando ingresos A&B detallados...")
            
            # ========== FILA 95: INGRESOS ALIMENTOS ==========
            # C95: =+[1]balanza!R147-[1]balanza!Q147+[1]balanza!R152-[1]balanza!Q152+[1]balanza!R155-[1]balanza!Q155
            # REGLA: R - Q (recuperacion - real)
            
            term1_alim = (
                self._safe_get("balanza_ing_alimentos_1_recuperacion", 0) -  # R147
                self._safe_get("balanza_ing_alimentos_1_real", 0)            # Q147
            )
            
            term2_alim = (
                self._safe_get("balanza_ing_alimentos_2_recuperacion", 0) -  # R152
                self._safe_get("balanza_ing_alimentos_2_real", 0)            # Q152
            )
            
            term3_alim = (
                self._safe_get("balanza_ing_alimentos_3_recuperacion", 0) -  # R155
                self._safe_get("balanza_ing_alimentos_3_real", 0)            # Q155
            )
            
            c95 = term1_alim + term2_alim + term3_alim
            self.resultados["C95"] = c95
            
            e95 = (
                self._safe_get("Hoja1_plan_ing_alimentos_1", 0) +
                self._safe_get("Hoja1_plan_ing_alimentos_2", 0)
            )
            self.resultados["E95"] = e95
            
            # Porcentaje sobre total A&B detallado (se calculará con C99)
            self.resultados["H95"] = c95 - e95
            self.resultados["I95"] = self._safe_divide(c95 - e95, e95)
            
            # Acumulados
            r95 = (
                self._safe_get("balanza_ing_alimentos_1_acum_real", 0) +  # V147
                self._safe_get("balanza_ing_alimentos_2_acum_real", 0) +  # V152
                self._safe_get("balanza_ing_alimentos_3_acum_real", 0)    # V155
            )
            self.resultados["R95"] = r95
            
            t95 = (
                self._safe_get("Hoja1_suma_22", 0) +
                self._safe_get("Hoja1_suma_24", 0)
            )
            self.resultados["T95"] = t95
            
            self.resultados["W95"] = r95 - t95
            self.resultados["X95"] = self._safe_divide(r95 - t95, t95)
            
            # ========== FILA 96: INGRESOS BEBIDAS ==========
            # C96: =+[1]balanza!R148-[1]balanza!Q148+[1]balanza!R153-[1]balanza!Q153
            term1_beb = (
                self._safe_get("balanza_ing_bebidas_1_recuperacion", 0) -  # R148
                self._safe_get("balanza_ing_bebidas_1_real", 0)            # Q148
            )
            
            term2_beb = (
                self._safe_get("balanza_ing_bebidas_2_recuperacion", 0) -  # R153
                self._safe_get("balanza_ing_bebidas_2_real", 0)            # Q153
            )
            
            c96 = term1_beb + term2_beb
            self.resultados["C96"] = c96
            
            e96 = (
                self._safe_get("Hoja1_plan_ing_bebidas_1", 0) +
                self._safe_get("Hoja1_plan_ing_bebidas_2", 0)
            )
            self.resultados["E96"] = e96
            
            self.resultados["H96"] = c96 - e96
            self.resultados["I96"] = self._safe_divide(c96 - e96, e96)
            
            r96 = (
                self._safe_get("balanza_ing_bebidas_1_acum_real", 0) +  # V148
                self._safe_get("balanza_ing_bebidas_2_acum_real", 0) +  # V153
                self._safe_get("balanza_ing_bebidas_3_acum_real", 0)    # V156
            )
            self.resultados["R96"] = r96
            
            t96 = (
                self._safe_get("Hoja1_suma_23", 0) +
                self._safe_get("Hoja1_suma_25", 0)
            )
            self.resultados["T96"] = t96
            
            self.resultados["W96"] = r96 - t96
            self.resultados["X96"] = self._safe_divide(r96 - t96, t96)
            
            # ========== FILA 99: TOTAL ALIMENTOS Y BEBIDAS ==========
            # Debería ser igual a C28 (Ingresos A&B)
            c99 = c95 + c96  # + C97 + C98 si existen
            e99 = e95 + e96
            h99 = (c95 - e95) + (c96 - e96)
            r99 = r95 + r96
            t99 = t95 + t96
            w99 = (r95 - t95) + (r96 - t96)
            
            self.resultados["C99"] = c99
            self.resultados["E99"] = e99
            self.resultados["H99"] = h99
            self.resultados["I99"] = self._safe_divide(h99, e99)
            self.resultados["R99"] = r99
            self.resultados["T99"] = t99
            self.resultados["W99"] = w99
            self.resultados["X99"] = self._safe_divide(w99, t99)
            
            # Porcentajes sobre total A&B detallado
            self.resultados["D95"] = self._safe_divide(c95, c99)
            self.resultados["D96"] = self._safe_divide(c96, c99)
            self.resultados["D99"] = 1.0
            
            self.resultados["F95"] = self._safe_divide(e95, e99)
            self.resultados["F96"] = self._safe_divide(e96, e99)
            self.resultados["F99"] = 1.0
            
            self.resultados["S95"] = self._safe_divide(r95, r99)
            self.resultados["S96"] = self._safe_divide(r96, r99)
            
            self.resultados["U95"] = self._safe_divide(t95, t99)
            self.resultados["U96"] = self._safe_divide(t96, t99)
            
            print(f"    ✅ Ingresos A&B detallados: Alimentos={c95:,.2f}, Bebidas={c96:,.2f}, Total={c99:,.2f}")
            print(f"    Comparación: C28 (A&B total) = {self.resultados.get('C28',0):,.2f}, C99 (detallado) = {c99:,.2f}")
            
        except Exception as e:
            print(f"⚠️  Error en cálculo de ingresos A&B detallados: {e}")
            
    def _verificar_columnas_completas(self):
        """Verifica que todas las columnas clave tengan valores"""
        print("  - Verificando columnas completas...")
        
        columnas_verificar = [
            ("C27", "Ingresos Habitaciones"),
            ("E27", "Plan Habitaciones"),
            ("H27", "Variación Habitaciones"),
            ("I27", "% Variación Habitaciones"),
            ("C28", "Ingresos A&B"),
            ("E28", "Plan A&B"),
            ("C31", "Total Ingresos"),
            ("E31", "Total Plan"),
            ("C72", "GGOP"),
            ("C81", "GOP Neto")
        ]
        
        problemas = []
        for celda, nombre in columnas_verificar:
            valor = self.resultados.get(celda)
            if valor is None or valor == 0:
                problemas.append(f"{celda} ({nombre})")
            else:
                print(f"    ✓ {celda}: {valor:,.2f}")
        
        if problemas:
            print(f"    ⚠️  Columnas faltantes: {', '.join(problemas)}")
        else:
            print("    ✅ Todas las columnas clave tienen valores")
    
    def guardar_resultados(self, output_path="resultados_gpo.json"):
        """Guarda los resultados en JSON"""
        try:
            resultados_limpios = {}
            for clave, valor in self.resultados.items():
                if isinstance(valor, float):
                    if math.isnan(valor) or math.isinf(valor):
                        valor = 0
                elif valor is None:
                    valor = 0
                resultados_limpios[clave] = valor
            
            with open(output_path, 'w', encoding='utf-8') as f:
                json.dump(resultados_limpios, f, indent=2, ensure_ascii=False)
            print(f"✅ Resultados guardados en: {output_path}")
            
        except Exception as e:
            print(f"❌ Error al guardar resultados: {e}")
    
    def mostrar_resumen(self):

        """Muestra un resumen ejecutivo completo"""
        print("\n" + "="*60)
        print("📊 INFORME GPO - RESUMEN EJECUTIVO")
        print("="*60)
        
        # Métricas clave de rentabilidad
        print("\n🏨 MÉTRICAS DE RENTABILIDAD:")
        print("-" * 40)
        
        metricas = [
            ("C10", "Cuartos Ocupados", ""),
            ("C14", "Tarifa Promedio", "$"),
            ("C15", "Tarifa Efectiva", "$"),
            ("C27", "Ingresos Habitaciones", "$"),
            ("C28", "Ingresos A&B", "$"),
            ("C31", "TOTAL INGRESOS", "$"),
            ("C38", "Total Costos", "$"),
            ("C45", "Nómina Directa", "$"),
            ("C52", "Gastos Operativos", "$"),
            ("C59", "UTILIDAD DEPARTAMENTAL", "$"),
            ("C70", "Gastos Indirectos", "$"),
            ("C72", "GGOP (Gross Operating Profit)", "$"),
            ("C81", "GOP NETO", "$"),
        ]
        
        for celda, nombre, simbolo in metricas:
            valor = self.resultados.get(celda)
            if valor is not None:
                # Calcular porcentaje sobre ingresos si aplica
                porc = ""
                if celda in ["C59", "C72", "C81"] and self.resultados.get("C31"):
                    porc_valor = (valor / self.resultados["C31"]) * 100
                    porc = f" ({porc_valor:.1f}%)"
                
                print(f"{nombre:30} {simbolo}{valor:15,.2f}{porc}")
        
        # Ratios clave
        print("\n📈 RATIOS CLAVE:")
        print("-" * 40)
        
        if self.resultados.get("C10") and self.resultados.get("C11"):
            ocupacion = (self.resultados["C10"] / self.resultados["C11"]) * 100
            print(f"Ocupación: {ocupacion:.1f}%")
        
        if self.resultados.get("C27") and self.resultados.get("C10"):
            tarifa_prom = self.resultados["C27"] / self.resultados["C10"]
            print(f"Tarifa Promedio: ${tarifa_prom:,.2f}")
        
        if self.resultados.get("C81") and self.resultados.get("C31"):
            margen_gop = (self.resultados["C81"] / self.resultados["C31"]) * 100
            print(f"Margen GOP: {margen_gop:.1f}%")
            
    def exportar_a_excel(self, template_path, output_path):
        """Llena tu plantilla Excel con los resultados calculados"""
        try:
            print(f"\n📤 Exportando a Excel...")
            print(f"   Plantilla: {template_path}")
            print(f"   Salida: {output_path}")
            
            # 1. Cargar tu plantilla
            wb = load_workbook(template_path)
            ws = wb.active
            
            # 2. Contador para seguimiento
            celdas_llenadas = 0
            celdas_con_error = []
            
            # 3. Llenar TODAS las celdas C10:X99
            for fila in range(10, 100):  # Filas 10 a 99
                for col in ['C', 'D', 'E', 'F', 'H', 'I', 'R', 'S', 'T', 'U', 'W', 'X']:
                    celda = f"{col}{fila}"
                    valor = self.resultados.get(celda)
                    
                    if valor is not None:
                        try:
                            # Poner el valor en la celda
                            ws[celda] = float(valor)
                            celdas_llenadas += 1
                            
                            # Aplicar formato automático según tipo de celda
                            if col in ['C', 'E', 'H', 'R', 'T', 'W']:
                                # Valores monetarios
                                ws[celda].number_format = '#,##0.00'
                            elif col in ['D', 'F', 'I', 'S', 'U', 'X']:
                                # Porcentajes
                                ws[celda].number_format = '0.00%'
                                
                        except Exception as e:
                            celdas_con_error.append(celda)
            
            # 4. Guardar el archivo
            wb.save(output_path)
            
            # 5. Mostrar resumen
            print(f"✅ Exportación completada:")
            print(f"   • Celdas llenadas: {celdas_llenadas}")
            print(f"   • Celdas con error: {len(celdas_con_error)}")
            
            if celdas_con_error:
                print(f"   ⚠️  Errores en: {', '.join(celdas_con_error[:5])}...")
            
            print(f"📁 Archivo guardado: {output_path}")
            
            # 6. Abrir automáticamente (Windows)
            if os.name == 'nt':
                os.startfile(output_path)
            
            return True
            
        except Exception as e:
            print(f"❌ Error al exportar a Excel: {e}")
            return False
        
# Función de ayuda
def calcular_gpo_desde_json(json_path):
    """Calcula GPO desde archivo JSON de datos extraídos"""
    with open(json_path, 'r') as f:
        datos = json.load(f)
    
    calculador = CalculadorGPO(datos)
    calculador.calcular_todo()
    calculador.guardar_resultados()
    calculador.mostrar_resumen()
    return calculador


if __name__ == "__main__":
    # Prueba directa
    try:
        calculador = calcular_gpo_desde_json("datos_extraidos.json")
        print("\n✅ Prueba completada!")
    except FileNotFoundError:
        print("❌ Error: No se encontró 'datos_extraidos.json'")
        print("💡 Ejecuta primero el limpiador para extraer datos")
    except Exception as e:
        print(f"❌ Error inesperado: {e}")