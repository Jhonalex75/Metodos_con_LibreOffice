# ===================================================================================
# SCRIPT EDUCATIVO PARA LIBREOFFICE - MATEMÁTICAS APLICADAS A INGENIERÍA MECÁNICA
# ===================================================================================
#
# VERSIÓN 2.1: Corrige un error de tipeo en la función de conexión.
#
# PROPÓSITO:
# Este script se conecta a LibreOffice Calc para generar un archivo .ods con 5 hojas,
# cada una demostrando un concepto matemático fundamental de la ingeniería mecánica.
#
# CÓMO EJECUTAR:
# 1. Inicia LibreOffice en modo servidor.
# 2. Ejecuta este script usando el Python de LibreOffice.
# 3. El script creará el archivo 'Industrial_Mathematics.ods' en la ruta especificada.
#
# ===================================================================================

# -------------------------------------
# 1. IMPORTACIÓN DE BIBLIOTECAS
# -------------------------------------
import uno
import math    # Para funciones matemáticas (sqrt, exp, cos, sin, etc.)
import random  # Para la generación de números aleatorios (distribución Gaussiana)
import os      # Para manejar rutas de archivos

# ===============================================================================
# SECCIÓN DE FUNCIONES DE AYUDA
# ===============================================================================

# --- Funciones para LibreOffice ---

def conectar_con_libreoffice():
    """Establece la conexión con la instancia de LibreOffice en modo servidor."""
    try:
        localContext = uno.getComponentContext()
        # LA CORRECCIÓN ESTÁ EN LA SIGUIENTE LÍNEA:
        resolver = localContext.ServiceManager.createInstanceWithContext(
            "com.sun.star.bridge.UnoUrlResolver", localContext
        )
        context = resolver.resolve(
            "uno:socket,host=localhost,port=2002;urp;StarOffice.ComponentContext"
        )
        desktop = context.ServiceManager.createInstanceWithContext(
            "com.sun.star.frame.Desktop", context
        )
        print("Conexión con LibreOffice establecida exitosamente.")
        return desktop
    except Exception as e:
        print(f"Error: No se pudo conectar con LibreOffice. Detalle: {e}")
        return None

def crear_nuevo_documento_calc(desktop):
    """Crea un nuevo documento de hoja de cálculo en blanco."""
    try:
        doc = desktop.loadComponentFromURL("private:factory/scalc", "_blank", 0, ())
        print("Nuevo documento de Calc creado.")
        return doc
    except Exception as e:
        print(f"Error al crear un nuevo documento: {e}")
        return None

# --- Funciones para reemplazar a NumPy ---

def linspace(start, stop, num):
    """Genera una lista de 'num' puntos espaciados uniformemente entre start y stop."""
    if num == 0:
        return []
    if num == 1:
        return [start]
    step = (stop - start) / (num - 1)
    return [start + i * step for i in range(num)]

def mean(data):
    """Calcula el promedio (media) de una lista de números."""
    return sum(data) / len(data)

def std_dev(data, mean_val):
    """Calcula la desviación estándar de una lista de números."""
    variance = sum([(x - mean_val) ** 2 for x in data]) / len(data)
    return math.sqrt(variance)

def linear_regression(x_data, y_data):
    """Realiza una regresión lineal simple. Devuelve (pendiente, intercepto)."""
    n = len(x_data)
    mean_x = mean(x_data)
    mean_y = mean(y_data)
    
    numer = sum([(x_data[i] - mean_x) * (y_data[i] - mean_y) for i in range(n)])
    denom = sum([(x - mean_x) ** 2 for x in x_data])
    
    if denom == 0:
        return 0, mean_y # Evita división por cero
        
    pendiente = numer / denom
    intercepto = mean_y - pendiente * mean_x
    return pendiente, intercepto

# ===================================================================================
# BLOQUES DE EJEMPLOS (El resto del código no cambia)
# ===================================================================================

def ejemplo_masa_resorte(doc):
    """Modela la respuesta de un sistema masa-resorte-amortiguador."""
    nombre_hoja = "1_Sistema_Masa_Resorte"
    sheets = doc.Sheets
    sheets.insertNewByName(nombre_hoja, sheets.getCount())
    ws = sheets.getByName(nombre_hoja)

    ws.getCellByPosition(0, 0).String = "Ejemplo 1: Sistema Masa-Resorte-Amortiguador"

    m, k = 1.0, 20.0
    omega_n = math.sqrt(k / m)
    c_critico = 2 * m * omega_n
    c_sub, c_sobre = 0.5 * c_critico, 1.5 * c_critico
    
    t_list = linspace(0, 4, 200)
    
    zeta_sub = c_sub / c_critico
    omega_d = omega_n * math.sqrt(1 - zeta_sub**2)
    x_sub = [math.exp(-zeta_sub * omega_n * ti) * (math.cos(omega_d * ti) + (zeta_sub * omega_n / omega_d) * math.sin(omega_d * ti)) for ti in t_list]
    x_critico = [(1 + omega_n * ti) * math.exp(-omega_n * ti) for ti in t_list]
    zeta_sobre = c_sobre / c_critico
    r1, r2 = -zeta_sobre * omega_n + omega_n * math.sqrt(zeta_sobre**2 - 1), -zeta_sobre * omega_n - omega_n * math.sqrt(zeta_sobre**2 - 1)
    c1, c2 = r2 / (r2 - r1), -r1 / (r2 - r1)
    x_sobre = [c1 * math.exp(r1 * ti) + c2 * math.exp(r2 * ti) for ti in t_list]

    headers = ["Tiempo (s)", "Posición Subamortiguado (m)", "Posición Crítico (m)", "Posición Sobreamortiguado (m)"]
    for i, header in enumerate(headers):
        ws.getCellByPosition(i, 12).String = header

    for i in range(len(t_list)):
        fila_actual = 13 + i
        ws.getCellByPosition(0, fila_actual).Value = t_list[i]
        ws.getCellByPosition(1, fila_actual).Value = x_sub[i]
        ws.getCellByPosition(2, fila_actual).Value = x_critico[i]
        ws.getCellByPosition(3, fila_actual).Value = x_sobre[i]

def ejemplo_ensayo_traccion(doc):
    """Calcula el Módulo de Young usando regresión lineal."""
    nombre_hoja = "2_Ensayo_Traccion_Regresion"
    sheets = doc.Sheets
    sheets.insertNewByName(nombre_hoja, sheets.getCount())
    ws = sheets.getByName(nombre_hoja)
    
    ws.getCellByPosition(0, 0).String = "Ejemplo 2: Regresión Lineal para un Ensayo de Tracción"
    
    deformacion = [0.0, 0.0005, 0.0010, 0.0015, 0.0020, 0.0025]
    esfuerzo = [0, 105, 205, 300, 410, 505]
    
    pendiente, intercepto = linear_regression(deformacion, esfuerzo)
    modulo_young = pendiente

    headers = ["Deformación Unitaria (ε) [mm/mm]", "Esfuerzo (σ) [MPa]"]
    ws.getCellByPosition(0, 9).String = headers[0]
    ws.getCellByPosition(1, 9).String = headers[1]
    
    for i in range(len(deformacion)):
        ws.getCellByPosition(0, 10 + i).Value = deformacion[i]
        ws.getCellByPosition(1, 10 + i).Value = esfuerzo[i]
        
    ws.getCellByPosition(3, 9).String = "Módulo de Young (E):"
    ws.getCellByPosition(4, 9).String = f"{modulo_young:.2f} MPa"

def ejemplo_fiabilidad_montecarlo(doc):
    """Estima el MTBF de un sistema en serie usando Monte Carlo."""
    nombre_hoja = "3_Fiabilidad_Monte_Carlo"
    sheets = doc.Sheets
    sheets.insertNewByName(nombre_hoja, sheets.getCount())
    ws = sheets.getByName(nombre_hoja)

    ws.getCellByPosition(0, 0).String = "Ejemplo 3: Fiabilidad con Simulación de Monte Carlo"

    componentes = {'Motor': {'media': 20000, 'std_dev': 3000}, 'Rodamiento': {'media': 25000, 'std_dev': 5000}, 'Eje': {'media': 40000, 'std_dev': 8000}}
    num_simulaciones = 10000
    tiempos_fallo_sistema = []
    
    for _ in range(num_simulaciones):
        tiempos_fallo_componentes = [max(0, random.gauss(p['media'], p['std_dev'])) for p in componentes.values()]
        tiempos_fallo_sistema.append(min(tiempos_fallo_componentes))
        
    mtbf_sistema = mean(tiempos_fallo_sistema)

    ws.getCellByPosition(0, 15).String = f"MTBF del Sistema simulado: {mtbf_sistema:.2f} horas"

def ejemplo_conduccion_calor(doc):
    """Resuelve la ecuación de calor 1D con diferencias finitas."""
    nombre_hoja = "4_Conduccion_Calor_1D"
    sheets = doc.Sheets
    sheets.insertNewByName(nombre_hoja, sheets.getCount())
    ws = sheets.getByName(nombre_hoja)
    
    ws.getCellByPosition(0, 0).String = "Ejemplo 4: Conducción de Calor 1D"

    L, N, alpha, h, T_total = 1.0, 11, 0.0001, 0.4, 100
    dx = L / (N - 1)
    dt = h * dx**2 / alpha
    pasos_t = int(T_total / dt)
    u = [20.0] * N
    u[0] = 100.0
    u[-1] = 50.0
    
    headers = ["Tiempo (s)"] + [f"x={i*dx:.2f} m" for i in range(N)]
    for i, h_val in enumerate(headers): ws.getCellByPosition(i, 10).String = h_val
    for i, u_val in enumerate(u): ws.getCellByPosition(i + 1, 11).Value = u_val
    ws.getCellByPosition(0, 11).Value = 0.0

    fila_actual = 12
    for j in range(pasos_t):
        u_ant = list(u) # Copiar la lista
        for i in range(1, N - 1): u[i] = u_ant[i] + h * (u_ant[i+1] - 2*u_ant[i] + u_ant[i-1])
        if (j + 1) % 100 == 0:
            ws.getCellByPosition(0, fila_actual).Value = (j + 1) * dt
            for i, u_val in enumerate(u): ws.getCellByPosition(i + 1, fila_actual).Value = u_val
            fila_actual += 1

def ejemplo_calidad_taguchi(doc):
    """Compara dos procesos de fabricación usando la QLF de Taguchi."""
    nombre_hoja = "5_Calidad_Taguchi"
    sheets = doc.Sheets
    sheets.insertNewByName(nombre_hoja, sheets.getCount())
    ws = sheets.getByName(nombre_hoja)

    ws.getCellByPosition(0, 0).String = "Ejemplo 5: Función de Pérdida de Calidad de Taguchi"

    objetivo, tol, costo_rechazo = 25.0, 0.1, 10.0
    k = costo_rechazo / (tol**2)
    proc_A = {'media': 25.00, 'std_dev': 0.05}
    proc_B = {'media': 25.02, 'std_dev': 0.02}
    
    sesgo_A = proc_A['media'] - objetivo
    perdida_A = k * (proc_A['std_dev']**2 + sesgo_A**2)
    sesgo_B = proc_B['media'] - objetivo
    perdida_B = k * (proc_B['std_dev']**2 + sesgo_B**2)
    
    ws.getCellByPosition(0, 14).String = f"Pérdida Esperada Proceso A: {perdida_A:.4f} € por pieza"
    ws.getCellByPosition(0, 18).String = f"Pérdida Esperada Proceso B: {perdida_B:.4f} € por pieza"
    ws.getCellByPosition(0, 21).String = "El Proceso B es MEJOR por su menor pérdida económica a largo plazo."


# ---------------------------------------------------
# FUNCIÓN PRINCIPAL
# ---------------------------------------------------
def main():
    desktop = conectar_con_libreoffice()
    if not desktop: return

    doc = crear_nuevo_documento_calc(desktop)
    if not doc: return

    if doc.Sheets.hasByName('Sheet1'):
        doc.Sheets.removeByName('Sheet1')

    print("Generando ejemplos...")
    ejemplo_masa_resorte(doc)
    ejemplo_ensayo_traccion(doc)
    ejemplo_fiabilidad_montecarlo(doc)
    ejemplo_conduccion_calor(doc)
    ejemplo_calidad_taguchi(doc)
    
    ruta_completa = r"C:\Users\User\OneDrive\Documents\libreoffice_cal\ejercicios_metodos_numericos\02_Interpolacion\Industrial_Mathematics.ods"
    url_guardado = uno.systemPathToFileUrl(ruta_completa)
    
    try:
        doc.storeAsURL(url_guardado, ())
        print(f"\n¡Éxito! El archivo se ha guardado en:")
        print(ruta_completa)
    except Exception as e:
        print(f"\nError al guardar el archivo. ¿La carpeta existe y tienes permisos? Detalle: {e}")
    finally:
        doc.close(True)
        print("Documento cerrado.")

# ---------------------------------------------------
# Punto de entrada del script
# ---------------------------------------------------
if __name__ == "__main__":
    main()

#comandos para ejecutar el script en LibreOffice:

# & "C:\Program Files\LibreOffice\program\soffice.exe" --accept="socket,host=localhost,port=2002;urp;" --norestore --nologo --nodefault





# & "C:\Program Files\LibreOffice\program\python.exe" "C:\Users\User\OneDrive\Documents\libreoffice_cal\ejercicios_metodos_numericos\02_Interpolacion\mathematics.py"

