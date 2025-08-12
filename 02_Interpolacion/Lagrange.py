# ======================================
# Script para Interpolación de Lagrange en Ingeniería Mecánica
# ESTRUCTURA SIMPLE Y DIRECTA (Estilo Bisección)
# ======================================

import uno
import math
from typing import List, Tuple

# ================================
# 1. CONEXIÓN CON LIBREOFFICE
# ================================
# Se conecta con una instancia de LibreOffice corriendo en modo servidor UNO.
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
except Exception as e:
    print("Error: No se pudo conectar con LibreOffice. Asegúrate de que esté corriendo con el comando correcto.")
    print(f"Detalle: {e}")
    exit()

# ================================
# 2. ABRIR EL ARCHIVO .ODS
# ================================
# Abre el archivo de LibreOffice Calc donde se guardarán los resultados.
try:
    # Asegúrate de que esta ruta sea correcta para tu archivo de Lagrange
    # ¡Bien hecho al usar 'r' aquí! Esto previene el mismo error en esta línea.
    ruta = r"C:\Users\User\OneDrive\Documents\libreoffice_cal\ejercicios_metodos_numericos\02_Interpolacion\Lagrange.ods"
    url = uno.systemPathToFileUrl(ruta)
    # Abre el documento en modo oculto para una ejecución más limpia
    prop = (uno.createUnoStruct('com.sun.star.beans.PropertyValue'),)
    prop[0].Name = 'Hidden'
    prop[0].Value = True
    doc = desktop.loadComponentFromURL(url, "_blank", 0, prop)
except Exception as e:
    print(f"Error: No se pudo abrir el archivo en la ruta: {ruta}")
    print(f"Detalle: {e}")
    exit()

# ================================
# 3. FUNCIONES DE LÓGICA (Interpolación y Gráficos)
# ================================

def interpolar(x: float, x_vals: List[float], y_vals: List[float]) -> float:
    """Función que implementa la interpolación de Lagrange en un punto x."""
    result = 0.0
    for i in range(len(x_vals)):
        termino = y_vals[i]
        for j in range(len(x_vals)):
            if i != j:
                termino *= (x - x_vals[j]) / (x_vals[i] - x_vals[j])
        result += termino
    return result

def generar_puntos(x_vals: List[float], y_vals: List[float], n_puntos=50) -> Tuple[List[float], List[float]]:
    """Función que genera puntos suaves para la curva interpolada."""
    if len(x_vals) < 2:
        return x_vals, y_vals
    
    x_min, x_max = min(x_vals), max(x_vals)
    x_smooth, y_smooth = [], []
    step = (x_max - x_min) / (n_puntos - 1) if n_puntos > 1 else 0
    
    for i in range(n_puntos):
        current_x = x_min + i * step
        if i == n_puntos - 1:
            current_x = x_max
        y_interpolado = interpolar(current_x, x_vals, y_vals)
        x_smooth.append(current_x)
        y_smooth.append(y_interpolado)
        
    return x_smooth, y_smooth

def crear_grafico_xy(hoja, rangos_datos: dict, titulo: str, ejex: str, ejey: str, log_x_axis=False):
    """Función que crea un gráfico XY (dispersión) en la hoja especificada."""
    try:
        rect = uno.createUnoStruct("com.sun.star.awt.Rectangle")
        rect.X, rect.Y, rect.Width, rect.Height = 8000, 500, 20000, 12000
        
        # Limpia gráficos antiguos de la hoja
        if hoja.getCharts().getCount() > 0:
            for chart_name in hoja.getCharts().getElementNames():
                hoja.getCharts().removeByName(chart_name)
            
        chart_doc = hoja.getCharts().addNewByName(f"Grafico_{titulo.replace(' ', '_')}", rect, (), True, True)
        chart = chart_doc.getEmbeddedObject()
        chart.setDiagram(chart.createInstance("com.sun.star.chart.XYDiagram"))
        diagrama = chart.getDiagram()

        chart.getTitle().String = titulo
        diagrama.getAxisX().getAxisTitle().String = ejex
        diagrama.getAxisY().getAxisTitle().String = ejey
        if log_x_axis:
            diagrama.getAxisX().Logarithmic = True

        coord_system = diagrama.getCoordinateSystems()[0]
        data_provider = chart.getDataProvider()

        # Serie de datos 1: Puntos Originales (Símbolos)
        # CORRECCIÓN: Los rangos de datos en UNO necesitan el nombre de la hoja explícitamente.
        rango_original_abs = f"'{hoja.Name}'.{rangos_datos['original']}"
        datos_originales = data_provider.createDataSequenceByRangeRepresentation(rango_original_abs)
        
        serie_original = chart.createInstance("com.sun.star.chart.ChartDataSeries")
        serie_original.setData(datos_originales)
        serie_original.SymbolType = uno.getConstantByName("com.sun.star.chart.ChartSymbolType.SYMBOL")
        serie_original.SymbolStyle = 1 # Círculo
        serie_original.LineStyle = uno.getConstantByName("com.sun.star.drawing.LineStyle.NONE")
        
        # Serie de datos 2: Curva Interpolada (Línea Suave)
        rango_interpolado_abs = f"'{hoja.Name}'.{rangos_datos['interpolado']}"
        datos_interpolados = data_provider.createDataSequenceByRangeRepresentation(rango_interpolado_abs)

        serie_suave = chart.createInstance("com.sun.star.chart.ChartDataSeries")
        serie_suave.setData(datos_interpolados)
        serie_suave.LineStyle = uno.getConstantByName("com.sun.star.drawing.LineStyle.SOLID")
        serie_suave.Color = 0x0000FF # Azul
        serie_suave.SymbolStyle = -3 # Sin símbolos
        serie_suave.CurveStyle = uno.getConstantByName("com.sun.star.chart.ChartCurveStyle.CUBIC_SPLINE")
        serie_suave.CurveResolution = 100

        series_container = coord_system.getChartData().getDataSeries()
        series_container.append(serie_original)
        series_container.append(serie_suave)

    except Exception as e:
        print(f"Error al crear el gráfico '{titulo}': {e}")


# ================================
# 4. CASOS DE ESTUDIO DE INGENIERÍA MECÁNICA
# ================================
casos_de_estudio = [
    {
        "nombre_hoja": "Esfuerzo_Deformacion",
        "x_vals": [0.0, 0.002, 0.004, 0.006, 0.008, 0.01],
        "y_vals": [0.0, 200.0, 410.0, 630.0, 850.0, 1100.0],
        "titulo": "Relación Esfuerzo-Deformación",
        "ejex": "Deformación [mm/mm]",
        "ejey": "Esfuerzo [MPa]"
    },
    {
        "nombre_hoja": "Par_Velocidad_Motor",
        "x_vals": [0, 500, 1000, 1500, 2000, 2500, 3000],
        "y_vals": [12.5, 12.0, 11.5, 10.8, 9.5, 8.0, 6.0],
        "titulo": "Curva Par-Velocidad del Motor",
        "ejex": "Velocidad [rpm]",
        "ejey": "Par [Nm]"
    },
    {
        "nombre_hoja": "Coeficiente_Arrastre",
        "x_vals": [1, 10, 100, 1000, 10000, 100000, 1000000],
        "y_vals": [24.0, 4.0, 1.1, 0.4, 0.4, 0.4, 0.4],
        "titulo": "Coeficiente de Arrastre vs Número de Reynolds",
        "ejex": "Número de Reynolds",
        "ejey": "Coeficiente de Arrastre (Cd)"
    }
]

# ================================
# 5. PROCESAR, LLENAR HOJAS Y CREAR GRÁFICOS
# ================================
FLAGS_LIMPIAR_TODO = (
    uno.getConstantByName("com.sun.star.sheet.CellFlags.VALUE") |
    uno.getConstantByName("com.sun.star.sheet.CellFlags.DATETIME") |
    uno.getConstantByName("com.sun.star.sheet.CellFlags.STRING") |
    uno.getConstantByName("com.sun.star.sheet.CellFlags.ANNOTATION") |
    uno.getConstantByName("com.sun.star.sheet.CellFlags.FORMULA") |
    uno.getConstantByName("com.sun.star.sheet.CellFlags.HARDATTR") |
    uno.getConstantByName("com.sun.star.sheet.CellFlags.STYLES") |
    uno.getConstantByName("com.sun.star.sheet.CellFlags.OBJECTS")
)

sheets = doc.Sheets # Obtiene la colección de hojas una sola vez

for caso in casos_de_estudio:
    nombre_hoja = caso["nombre_hoja"]
    print(f"Procesando caso: {nombre_hoja}...")
    
    # --- Obtener o crear la hoja (método robusto de Biseccion.py) ---
    if sheets.hasByName(nombre_hoja):
        hoja = sheets.getByName(nombre_hoja)
    else:
        sheets.insertNewByName(nombre_hoja, sheets.getCount())
        hoja = sheets.getByName(nombre_hoja)

    # --- Limpiar hoja ---
    # Es más seguro seleccionar un rango grande que toda la hoja
    rango_a_limpiar = hoja.getCellRangeByName("A1:Z1000")
    rango_a_limpiar.clearContents(FLAGS_LIMPIAR_TODO)
    
    # --- Interpolar y escribir datos ---
    x_smooth, y_smooth = generar_puntos(caso["x_vals"], caso["y_vals"])
    
    # Escribir datos originales en Columnas A y B
    hoja.getCellByPosition(0, 0).String = "Datos Originales"
    hoja.getCellByPosition(0, 1).String = caso["ejex"]
    hoja.getCellByPosition(1, 1).String = caso["ejey"]
    for i, (x, y) in enumerate(zip(caso["x_vals"], caso["y_vals"]), start=2):
        hoja.getCellByPosition(0, i).Value = x
        hoja.getCellByPosition(1, i).Value = y
    
    # Escribir datos interpolados en Columnas D y E
    hoja.getCellByPosition(3, 0).String = "Polinomio de Lagrange (Interpolado)"
    hoja.getCellByPosition(3, 1).String = caso["ejex"]
    hoja.getCellByPosition(4, 1).String = caso["ejey"]
    for i, (x, y) in enumerate(zip(x_smooth, y_smooth), start=2):
        hoja.getCellByPosition(3, i).Value = x
        hoja.getCellByPosition(4, i).Value = y
    
    # Ajustar ancho de columnas
    for col_idx in [0, 1, 3, 4]:
        hoja.getColumns().getByIndex(col_idx).OptimalWidth = True

    # --- Crear gráfico ---
    rangos_grafico = {
        "original": f"A3:B{2 + len(caso['x_vals'])}",
        "interpolado": f"D3:E{2 + len(x_smooth)}"
    }
    es_log = "Reynolds" in caso["titulo"]
    crear_grafico_xy(hoja, rangos_grafico, caso["titulo"], caso["ejex"], caso["ejey"], log_x_axis=es_log)
    print(f"Gráfico para '{nombre_hoja}' creado.")

# ================================
# 6. GUARDAR Y CERRAR
# ================================
try:
    doc.store()
    doc.close(True)
    print("\nProceso completado exitosamente. Archivo guardado y cerrado.")
except Exception as e:
    print(f"No se pudo guardar o cerrar el documento. Error: {e}")
    

# ================================
# EJECUCIÓN EN POWERSHELL (AHORA COMO COMENTARIO SEGURO)
# ================================
# Comando para iniciar LibreOffice en modo servidor:
# & "C:\Program Files\LibreOffice\program\soffice.exe" '--accept=socket,host=localhost,port=2002;urp;' --norestore --nologo --nodefault

# Comando para ejecutar este script:
# & "C:\Program Files\LibreOffice\program\python.exe" "C:\Users\User\OneDrive\Documents\libreoffice_cal\ejercicios_metodos_numericos\02_Interpolacion\Lagrange.py"

# El error original era un SyntaxError debido a las barras invertidas en las rutas de arriba,
# específicamente en la secuencia '\U' de 'C:\Users'. Al usar '#' para comentar cada
# línea, el intérprete de Python ignora este texto y el error desaparece.