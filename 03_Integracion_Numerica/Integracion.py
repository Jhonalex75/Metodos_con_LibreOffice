# ======================================
# Script para Integración Numérica en Ingeniería Mecánica
# Capítulo 3: Regla del Trapecio y Regla de Simpson
# ======================================

import uno
import math
from typing import List

# ================================
# 1. CONEXIÓN CON LIBREOFFICE
# ================================
def conectar_con_libreoffice():
    """Establece la conexión con la instancia de LibreOffice en modo servidor."""
    try:
        localContext = uno.getComponentContext()
        resolver = localContext.ServiceManager.createInstanceWithContext(
            "com.sun.star.bridge.UnoUrlResolver", localContext
        )
        context = resolver.resolve(
            "uno:socket,host=localhost,port=2002;urp;StarOffice.ComponentContext"
        )
        desktop = context.ServiceManager.createInstanceWithContext(
            "com.sun.star.frame.Desktop", context
        )
        print("Conexión con LibreOffice establecida.")
        return desktop
    except Exception as e:
        print(f"Error: No se pudo conectar con LibreOffice. Detalle: {e}")
        return None

# ================================
# 2. ABRIR O CREAR EL ARCHIVO .ODS
# ================================
def crear_documento_calc(desktop):
    """Crea un nuevo documento de hoja de cálculo y lo devuelve."""
    try:
        doc = desktop.loadComponentFromURL("private:factory/scalc", "_blank", 0, ())
        # Eliminar la hoja por defecto para empezar con un documento limpio
        if doc.Sheets.hasByName('Sheet1'):
            doc.Sheets.removeByName('Sheet1')
        print("Nuevo documento de Calc creado.")
        return doc
    except Exception as e:
        print(f"Error al crear un nuevo documento: {e}")
        return None

# ================================
# 3. IMPLEMENTACIÓN DE MÉTODOS DE INTEGRACIÓN
# ================================

def regla_trapecio(y_vals: List[float], h: float) -> float:
    """
    Calcula la integral de un conjunto de datos usando la regla del trapecio.
    y_vals: Lista de valores y (mediciones).
    h: espaciado constante entre los puntos x.
    """
    if len(y_vals) < 2:
        return 0.0
    
    integral = (y_vals[0] + y_vals[-1]) / 2.0
    for i in range(1, len(y_vals) - 1):
        integral += y_vals[i]
    
    return integral * h

def regla_simpson(y_vals: List[float], h: float) -> float:
    """
    Calcula la integral de un conjunto de datos usando la regla de Simpson 1/3.
    y_vals: Lista de valores y (mediciones). Debe tener un número impar de puntos.
    h: espaciado constante entre los puntos x.
    """
    n = len(y_vals)
    if n < 3 or n % 2 == 0:
        print("Advertencia: La regla de Simpson requiere un número impar de puntos. No se puede aplicar.")
        return 0.0

    integral = y_vals[0] + y_vals[-1]
    
    # Suma de términos impares
    for i in range(1, n - 1, 2):
        integral += 4 * y_vals[i]
        
    # Suma de términos pares
    for i in range(2, n - 2, 2):
        integral += 2 * y_vals[i]
        
    return integral * h / 3.0

# ================================
# 4. CASOS DE ESTUDIO DE INGENIERÍA MECÁNICA
# ================================
# Datos realistas para los ejemplos
casos_de_estudio = [
    {
        "nombre_hoja": "Trabajo_Piston",
        "titulo": "Trabajo en un Ciclo de Motor (P-V)",
        "eje_x_label": "Volumen (m^3)",
        "eje_y_label": "Presión (kPa)",
        # Datos de una expansión de motor
        "x_vals": [0.0005, 0.0006, 0.0007, 0.0008, 0.0009, 0.0010, 0.0011],
        "y_vals": [6000, 5250, 4650, 4150, 3750, 3400, 3100]
    },
    {
        "nombre_hoja": "Caudal_Tuberia",
        "titulo": "Caudal en una Tubería con Perfil de Velocidad",
        "eje_x_label": "Radio (m)",
        "eje_y_label": "Velocidad (m/s)",
        # Perfil de velocidad en una tubería de radio 0.1m
        "x_vals": [0.0, 0.02, 0.04, 0.06, 0.08, 0.1,0.11],
        # Para integrar Q = integral(v(r) * 2*pi*r dr), necesitamos integrar f(r) = v(r)*2*pi*r
        "y_integrando": lambda r, v: v * 2 * math.pi * r,
        "y_velocidad": [1.5, 1.45, 1.3, 1.05, 0.7, 0.0,0.6]
    },
    {
        "nombre_hoja": "Momento_Viga",
        "titulo": "Momento Flector a partir de Fuerza Cortante",
        "eje_x_label": "Posición (m)",
        "eje_y_label": "Fuerza Cortante (N)",
        # Vigasimply apoyada de 4m con carga distribuida
        "x_vals": [0.0, 0.5, 1.0, 1.5, 2.0, 2.5, 3.0, 3.5, 4.0],
        "y_vals": [1000, 750, 500, 250, 0, -250, -500, -750, -1000]
    }
]

# ================================
# 5. PROCESAR CASOS Y ESCRIBIR EN CALC
# ================================
def procesar_y_escribir(doc, casos):
    sheets = doc.Sheets
    for caso in casos:
        nombre_hoja = caso["nombre_hoja"]
        print(f"Procesando caso: {nombre_hoja}...")
        
        # --- Crear y limpiar hoja ---
        if sheets.hasByName(nombre_hoja):
            sheets.removeByName(nombre_hoja)
        sheets.insertNewByName(nombre_hoja, sheets.getCount())
        hoja = sheets.getByName(nombre_hoja)
        
        # --- Escribir cabecera y datos ---
        hoja.getCellByPosition(0, 0).String = caso["titulo"]
        hoja.getCellByPosition(0, 2).String = caso["eje_x_label"]
        hoja.getCellByPosition(1, 2).String = caso["eje_y_label"]
        
        x_vals = caso["x_vals"]
        y_vals = caso.get("y_vals") # Usar .get por si no está definido
        h = x_vals[1] - x_vals[0] if len(x_vals) > 1 else 0

        # --- Lógica específica para cada caso ---
        if nombre_hoja == "Caudal_Tuberia":
            # Para el caudal, el integrando es v(r)*2*pi*r
            y_integrar = [caso["y_integrando"](r, v) for r, v in zip(x_vals, caso["y_velocidad"])]
            hoja.getCellByPosition(2, 2).String = "Integrando f(r)=v*2*pi*r"
            for i, (x, y, f_r) in enumerate(zip(x_vals, caso["y_velocidad"], y_integrar), start=3):
                hoja.getCellByPosition(0, i).Value = x
                hoja.getCellByPosition(1, i).Value = y
                hoja.getCellByPosition(2, i).Value = f_r
        else:
            # Para los otros casos, el integrando son los datos y
            y_integrar = y_vals
            for i, (x, y) in enumerate(zip(x_vals, y_vals), start=3):
                hoja.getCellByPosition(0, i).Value = x
                hoja.getCellByPosition(1, i).Value = y

        # --- Calcular y mostrar resultados ---
        resultado_trapecio = regla_trapecio(y_integrar, h)
        resultado_simpson = regla_simpson(y_integrar, h)
        
        fila_resultado = len(x_vals) + 5
        hoja.getCellByPosition(0, fila_resultado).String = "Resultados de la Integración Numérica:"
        
        hoja.getCellByPosition(0, fila_resultado + 1).String = "Método del Trapecio:"
        hoja.getCellByPosition(1, fila_resultado + 1).Value = resultado_trapecio
        
        hoja.getCellByPosition(0, fila_resultado + 2).String = "Método de Simpson 1/3:"
        if resultado_simpson > 0:
            hoja.getCellByPosition(1, fila_resultado + 2).Value = resultado_simpson
        else:
            hoja.getCellByPosition(1, fila_resultado + 2).String = "No aplicable (se necesita un número impar de puntos)."
            
        # Ajustar ancho de columnas
        hoja.getColumns().getByIndex(0).OptimalWidth = True
        hoja.getColumns().getByIndex(1).OptimalWidth = True
        if hoja.getColumns().getCount() > 2:
            hoja.getColumns().getByIndex(2).OptimalWidth = True

        print(f"Caso {nombre_hoja} completado.")

# ================================
# 6. FUNCIÓN PRINCIPAL Y EJECUCIÓN
# ================================
def main():
    desktop = conectar_con_libreoffice()
    if not desktop:
        return

    doc = crear_documento_calc(desktop)
    if not doc:
        return

    procesar_y_escribir(doc, casos_de_estudio)

    # --- Guardar y cerrar ---
    try:
        ruta_guardado = "c:/Users/User/OneDrive/Documents/libreoffice_cal/ejercicios_metodos_numericos/03_Integracion_Numerica/Integracion.ods"
        url_guardado = uno.systemPathToFileUrl(ruta_guardado)
        doc.storeAsURL(url_guardado, ()) 
        print(f"\nArchivo guardado exitosamente en: {ruta_guardado}")
    except Exception as e:
        print(f"\nError al guardar el archivo: {e}")
    finally:
        doc.close(True)
        print("Documento cerrado.")

if __name__ == "__main__":
    main()

# ================================
# INSTRUCCIONES DE EJECUCIÓN
# ================================
# 1. Abrir PowerShell o CMD
# 2. Ejecutar el comando para iniciar LibreOffice:
# & "C:\Program Files\LibreOffice\program\soffice.exe" '--accept=socket,host=localhost,port=2002;urp;' --norestore --nologo --nodefault
# 3. En otra terminal, ejecutar el script de Python:
# & "C:\Program Files\LibreOffice\program\python.exe" "c:\Users\User\OneDrive\Documents\libreoffice_cal\ejercicios_metodos_numericos\03_Integracion_Numerica\Integracion.py"
print("Script de Integración Numérica listo para ser ejecutado.")
