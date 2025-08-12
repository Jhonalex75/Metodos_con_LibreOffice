# ======================================
# Script para Ecuaciones Diferenciales Ordinarias (EDO)
# Capítulo 4: Métodos de Euler y Runge-Kutta (RK4)
# ======================================

import uno
import math
from typing import List, Callable

# ================================
# 1. CONEXIÓN Y MANEJO DE DOCUMENTOS
# ================================
def conectar_con_libreoffice():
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
        print(f"Error al conectar con LibreOffice: {e}")
        return None

def crear_documento_calc(desktop):
    try:
        doc = desktop.loadComponentFromURL("private:factory/scalc", "_blank", 0, ())
        if doc.Sheets.hasByName('Sheet1'):
            doc.Sheets.removeByName('Sheet1')
        print("Nuevo documento de Calc creado.")
        return doc
    except Exception as e:
        print(f"Error al crear el documento: {e}")
        return None

# ================================
# 2. IMPLEMENTACIÓN DE MÉTODOS DE EDO
# ================================
# Solucionador genérico que puede usar cualquier método (Euler, RK4)
def solve_ode(solver: Callable, dydt: Callable, y0: List[float], t_span: List[float], h: float) -> (List[float], List[List[float]]):
    """Resuelve un sistema de EDOs usando el método especificado."""
    t_values = [t_span[0]]
    y_values = [y0]
    
    current_t = t_span[0]
    current_y = list(y0)
    
    while current_t < t_span[1]:
        if current_t + h > t_span[1]:
            h = t_span[1] - current_t
        
        current_y = solver(dydt, current_y, current_t, h)
        current_t += h
        
        t_values.append(current_t)
        y_values.append(list(current_y))
        
    return t_values, y_values

def euler_step(dydt: Callable, y: List[float], t: float, h: float) -> List[float]:
    """Realiza un único paso de integración con el método de Euler."""
    y_dot = dydt(t, y)
    return [y_i + h * y_dot_i for y_i, y_dot_i in zip(y, y_dot)]

def rk4_step(dydt: Callable, y: List[float], t: float, h: float) -> List[float]:
    """Realiza un único paso de integración con el método RK4."""
    k1 = dydt(t, y)
    k2 = dydt(t + 0.5 * h, [y_i + 0.5 * h * k1_i for y_i, k1_i in zip(y, k1)])
    k3 = dydt(t + 0.5 * h, [y_i + 0.5 * h * k2_i for y_i, k2_i in zip(y, k2)])
    k4 = dydt(t + 1.0 * h, [y_i + h * k3_i for y_i, k3_i in zip(y, k3)])
    
    return [y[i] + (h / 6.0) * (k1[i] + 2*k2[i] + 2*k3[i] + k4[i]) for i in range(len(y))]

# ================================
# 3. FUNCIÓN PARA CREAR GRÁFICOS
# ================================
def crear_grafico(hoja, rango_datos_str: str, titulo: str, ejex: str, ejey: str, num_series: int):
    try:
        rect = uno.createUnoStruct("com.sun.star.awt.Rectangle")
        rect.X, rect.Y, rect.Width, rect.Height = 10000, 500, 22000, 12000
        
        if hoja.getCharts().hasByName("Grafico"): 
            hoja.getCharts().removeByName("Grafico")

        rango_addr = hoja.getCellRangeByName(rango_datos_str).getRangeAddress()
        chart = hoja.getCharts().addNewByName("Grafico", rect, (uno.Any('com.sun.star.table.CellRangeAddress', rango_addr),), True, True)
        
        chart.setDiagram(chart.createInstance("com.sun.star.chart.XYDiagram"))
        diagrama = chart.getDiagram()
        chart.getTitle().String = titulo
        diagrama.getAxisX().getAxisTitle().String = ejex
        diagrama.getAxisY().getAxisTitle().String = ejey
        
        # Personalizar series
        data_provider = chart.getDataProvider()
        series_container = diagrama.getCoordinateSystems()[0].getChartData().getDataSeries()
        
        colores = [0xFF0000, 0x0000FF, 0x00FF00] # Rojo para Euler, Azul para RK4, Verde para Exacta
        nombres_series = ["Euler", "RK4", "Solución Exacta"]

        for i in range(num_series):
            serie = series_container[i]
            serie.SymbolStyle = -3 # Sin símbolos
            serie.LineStyle = uno.getConstantByName("com.sun.star.drawing.LineStyle.SOLID")
            serie.Color = colores[i % len(colores)]
            # El nombre de la serie se toma de la cabecera de la columna Y

        chart.createInstance('com.sun.star.chart.ChartLegend').IsVisible = True
        print(f"Gráfico '{titulo}' creado exitosamente.")
    except Exception as e:
        print(f"Error al crear el gráfico '{titulo}': {e}")

# ================================
# 4. CASOS DE ESTUDIO (DEFINICIÓN DE EDOs)
# ================================
casos_de_estudio = [
    {
        "nombre_hoja": "1_Enfriamiento",
        "titulo": "Ley de Enfriamiento de Newton",
        "dydt": lambda t, y: [-0.07 * (y[0] - 20)], # y[0] es la Temperatura
        "y0": [100.0], # Temperatura inicial de 100°C
        "t_span": [0, 100], # Simular por 100 segundos
        "h": 2.0,
        "headers": ["Tiempo (s)", "Temp Euler (°C)", "Temp RK4 (°C)", "Temp Exacta (°C)"],
        "sol_exacta": lambda t: 20 + 80 * math.exp(-0.07 * t)
    },
    {
        "nombre_hoja": "2_Masa_Resorte",
        "titulo": "Sistema Masa-Resorte-Amortiguador",
        # y[0] = posición (x), y[1] = velocidad (v)
        # dx/dt = v
        # dv/dt = -(k/m)x - (c/m)v
        "dydt": lambda t, y: [y[1], -(20/1.0)*y[0] - (2/1.0)*y[1]],
        "y0": [1.0, 0.0], # Posición inicial 1m, velocidad inicial 0 m/s
        "t_span": [0, 10],
        "h": 0.1,
        "headers": ["Tiempo (s)", "Posición Euler (m)", "Posición RK4 (m)"]
    },
    {
        "nombre_hoja": "3_Proyectil_Arrastre",
        "titulo": "Proyectil con Resistencia del Aire",
        # y[0]=x, y[1]=vx, y[2]=z, y[3]=vz
        # dx/dt = vx
        # dvx/dt = -(b/m) * sqrt(vx^2+vz^2) * vx
        # dz/dt = vz
        # dvz/dt = -g - (b/m) * sqrt(vx^2+vz^2) * vz
        "dydt": lambda t, y: [
            y[1],
            -(0.05/0.2) * math.sqrt(y[1]**2 + y[3]**2) * y[1],
            y[3],
            -9.81 - (0.05/0.2) * math.sqrt(y[1]**2 + y[3]**2) * y[3]
        ],
        "y0": [0, 50, 0, 50], # x0, vx0, z0, vz0
        "t_span": [0, 7],
        "h": 0.1,
        "headers": ["Tiempo (s)", "X Euler (m)", "Z Euler (m)", "X RK4 (m)", "Z RK4 (m)"]
    }
]

# ================================
# 5. PROCESAMIENTO PRINCIPAL
# ================================
def main():
    desktop = conectar_con_libreoffice()
    if not desktop: return
    doc = crear_documento_calc(desktop)
    if not doc: return

    for caso in casos_de_estudio:
        nombre_hoja = caso["nombre_hoja"]
        print(f"--- Procesando caso: {nombre_hoja} ---")
        
        # Resolver la EDO con ambos métodos
        t_euler, y_euler = solve_ode(euler_step, caso["dydt"], caso["y0"], caso["t_span"], caso["h"])
        t_rk4, y_rk4 = solve_ode(rk4_step, caso["dydt"], caso["y0"], caso["t_span"], caso["h"])
        
        # Crear y preparar hoja
        if doc.Sheets.hasByName(nombre_hoja): doc.Sheets.removeByName(nombre_hoja)
        doc.Sheets.insertNewByName(nombre_hoja, doc.Sheets.getCount())
        hoja = doc.Sheets.getByName(nombre_hoja)
        
        # Escribir cabeceras
        for i, header in enumerate(caso["headers"]):
            hoja.getCellByPosition(i, 0).String = header

        # Escribir datos
        num_filas = len(t_euler)
        if caso["nombre_hoja"] == "3_Proyectil_Arrastre":
            for i in range(num_filas):
                hoja.getCellByPosition(0, i + 1).Value = t_euler[i]
                hoja.getCellByPosition(1, i + 1).Value = y_euler[i][0] # X Euler
                hoja.getCellByPosition(2, i + 1).Value = y_euler[i][2] # Z Euler
                hoja.getCellByPosition(3, i + 1).Value = y_rk4[i][0]   # X RK4
                hoja.getCellByPosition(4, i + 1).Value = y_rk4[i][2]   # Z RK4
        else:
            for i in range(num_filas):
                hoja.getCellByPosition(0, i + 1).Value = t_euler[i]
                hoja.getCellByPosition(1, i + 1).Value = y_euler[i][0]
                hoja.getCellByPosition(2, i + 1).Value = y_rk4[i][0]
                if "sol_exacta" in caso:
                    hoja.getCellByPosition(3, i + 1).Value = caso["sol_exacta"](t_euler[i])

        # Crear gráfico
        if caso["nombre_hoja"] == "3_Proyectil_Arrastre":
            # Gráfico de trayectoria Z vs X
            rango_euler = f"B2:C{num_filas + 1}"
            rango_rk4 = f"D2:E{num_filas + 1}"
            # Esta función de gráfico es más simple, se necesitaría una más avanzada para múltiples rangos
            print("Gráfico de trayectoria para Proyectil no implementado automáticamente en esta versión.")
        else:
            num_series = len(caso["headers"]) - 1
            rango_str = f"A1:{chr(ord('A') + num_series)}{num_filas + 1}"
            crear_grafico(hoja, rango_str, caso["titulo"], caso["headers"], "Valor", num_series)

    # Guardar
    try:
        ruta_guardado = f"c:/Users/User/OneDrive/Documents/libreoffice_cal/ejercicios_metodos_numericos/{casos_de_estudio[-1]['nombre_hoja'].split('_')[0]}_Ecuaciones_Diferenciales/EDO.ods"
        url_guardado = uno.systemPathToFileUrl(ruta_guardado)
        doc.storeAsURL(url_guardado, ()) 
        print(f"\nArchivo guardado en: {ruta_guardado}")
    except Exception as e:
        print(f"\nError al guardar: {e}")
    finally:
        doc.close(True)
        print("Documento cerrado.")

if __name__ == "__main__":
    main()
# ================================>
# INSTRUCCIONES DE EJECUCIÓN EN POWERSHELL
# ================================>
# 1. Abrir una terminal PowerShell y ejecutar el siguiente comando para iniciar LibreOffice en modo servidor:
# & "C:\Program Files\LibreOffice\program\soffice.exe" '--accept=socket,host=localhost,port=2002;urp;' --norestore --nologo --nodefault

# 2. Abrir OTRA terminal PowerShell y ejecutar este script con el Python de LibreOffice:
# & "C:\Program Files\LibreOffice\program\python.exe" "c:\Users\User\OneDrive\Documents\libreoffice_cal\ejercicios_metodos_numericos\04_Ecuaciones_Diferenciales\EDO.py"
