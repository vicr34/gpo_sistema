import json
import pandas as pd
from openpyxl import load_workbook
import warnings

class LimpiadorGenerico:
    def __init__(self, config_path="config_referencias.json"):
        with open(config_path, 'r', encoding='utf-8') as f:
            self.config = json.load(f)
        
    def extraer_datos(self, excel_path):
        """Extrae todos los datos de un archivo Excel según configuración"""
        datos = {}
        
        try:
            wb = load_workbook(filename=excel_path, data_only=True)
            
            # Extraer datos de balanza
            if 'balanza' in wb.sheetnames:
                hoja_balanza = wb['balanza']
                datos.update(self._extraer_hoja_balanza(hoja_balanza))
            
            # Extraer datos de Hoja1 (nueva forma)
            if 'Hoja1' in wb.sheetnames:
                hoja1 = wb['Hoja1']
                datos.update(self._extraer_hoja1(hoja1))
            
            print(f"✅ Se extrajeron {len(datos)} valores correctamente")
            return datos
            
        except Exception as e:
            print(f"Error al extraer datos: {e}")
            return {}
    
    def _extraer_hoja_balanza(self, hoja):
        """Extrae datos de la hoja balanza"""
        datos_hoja = {}
        config_hoja = self.config['hojas']['balanza']
        
        for columna, celdas in config_hoja.items():
            if columna.startswith('celdas_'):
                for celda, nombre in celdas.items():
                    try:
                        valor = hoja[celda].value
                        
                        # Convertir None a 0 y manejar tipos
                        if valor is None:
                            valor = 0
                        elif isinstance(valor, str):
                            # Intentar convertir string a número
                            try:
                                valor_str = valor.replace('$', '').replace(',', '').replace('%', '').strip()
                                valor = float(valor_str) if valor_str else 0
                            except:
                                valor = 0
                        elif not isinstance(valor, (int, float)):
                            valor = 0
                        
                        datos_hoja[f"balanza_{nombre}"] = float(valor)
                    except Exception as e:
                        print(f"⚠️  Error en celda balanza!{celda}: {e}")
                        datos_hoja[f"balanza_{nombre}"] = 0
        
        return datos_hoja
    
    def _extraer_hoja1(self, hoja):
        """Extrae datos de la hoja Hoja1 (celdas individuales)"""
        datos_hoja = {}
        config_hoja = self.config['hojas']['Hoja1']
        
        # Extraer celdas individuales
        if "celdas_individuales" in config_hoja:
            for celda, nombre in config_hoja["celdas_individuales"].items():
                try:
                    valor = hoja[celda].value
                    
                    # Convertir None a 0 y manejar tipos
                    if valor is None:
                        valor = 0
                    elif isinstance(valor, str):
                        try:
                            valor_str = valor.replace('$', '').replace(',', '').replace('%', '').strip()
                            valor = float(valor_str) if valor_str else 0
                        except:
                            valor = 0
                    elif not isinstance(valor, (int, float)):
                        valor = 0
                    
                    datos_hoja[f"Hoja1_{nombre}"] = float(valor)
                except Exception as e:
                    print(f"⚠️  Error en celda Hoja1!{celda}: {e}")
                    datos_hoja[f"Hoja1_{nombre}"] = 0
        
        return datos_hoja
    def _extraer_sumas_por_fila(self, hoja):
        """Extrae y calcula sumas por fila de Hoja1 - VERSIÓN CORREGIDA"""
        datos_sumas = {}
        sumas_config = self.config['hojas']['Hoja1']['sumas_por_fila']
        
        for fila_nombre, celdas in sumas_config.items():
            try:
                # Extraer número de fila
                fila_num = int(fila_nombre.split('_')[1])
                total = 0
                
                print(f"    Calculando suma fila {fila_num}: {celdas}")
                
                for celda_ref in celdas:
                    # Ejemplo: "C12" -> columna "C", fila 12
                    col = celda_ref[0]  # "C"
                    fila = int(celda_ref[1:])  # 12
                    
                    # VERIFICAR que estamos en la fila correcta
                    if fila != fila_num:
                        print(f"    ⚠️  ADVERTENCIA: Celda {celda_ref} no coincide con fila {fila_num}")
                        continue
                    
                    # Obtener valor
                    valor = hoja[celda_ref].value
                    if valor is not None:
                        try:
                            total += float(valor)
                            print(f"      {celda_ref}: {valor}")
                        except:
                            print(f"      ⚠️  {celda_ref}: No numérico")
                
                datos_sumas[f"Hoja1_suma_{fila_num}"] = total
                print(f"    Total fila {fila_num}: {total}\n")
                
            except Exception as e:
                print(f"    ❌ Error en fila {fila_nombre}: {e}")
                datos_sumas[f"Hoja1_suma_{fila_num}"] = 0
        
        return datos_sumas
    
    def guardar_datos(self, datos, output_path="datos_extraidos.json"):
        """Guarda los datos extraídos en JSON"""
        with open(output_path, 'w', encoding='utf-8') as f:
            json.dump(datos, f, indent=2, ensure_ascii=False)
        print(f"Datos guardados en: {output_path}")

# Uso:
if __name__ == "__main__":
    limpiador = LimpiadorGenerico()
    datos = limpiador.extraer_datos("tu_archivo_excel.xlsx")
    limpiador.guardar_datos(datos)