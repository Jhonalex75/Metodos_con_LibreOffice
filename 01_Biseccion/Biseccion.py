# ======================================
# Script para el método de bisección en Ingeniería Mecánica
# Genera resultados y datos listos para graficar en LibreOffice Calc
# ======================================

import uno
import math

# ================================
# 1. CONEXIÓN CON LIBREOFFICE
# ================================
# Se conecta con una instancia de LibreOffice corriendo en modo servidor UNO.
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

# ================================
# 2. ABRIR EL ARCHIVO .ODS
# ================================
# Abre el archivo de LibreOffice Calc donde se guardarán los resultados.
ruta = r"C:\Users\User\OneDrive\Documents\libreoffice_cal\ejercicios_metodos_numericos\01_Biseccion\Biseccion.ods"
url = uno.systemPathToFileUrl(ruta)
doc = desktop.loadComponentFromURL(url, "_blank", 0, ())

# ================================
# 3. CREAR Y LLENAR LA HOJA DE DATOS PRINCIPAL
# ================================
sheet1 = doc.Sheets[0]
sheet1.Name = "Metodo de Bisección"

# ================================
# 4. FUNCIÓN DEL MÉTODO DE BISECCIÓN
# ================================
# Esta función implementa el método de bisección para encontrar raíces de ecuaciones no lineales.
# Recibe como argumentos:
#   f        : función a la que se le busca la raíz
#   a, b     : extremos del intervalo inicial [a, b]
#   tol      : tolerancia para el criterio de paro
#   max_iter : número máximo de iteraciones
# Devuelve una lista de listas con los datos de cada iteración.
def biseccion(f, a, b, tol, max_iter):
    datos = []  # Lista para almacenar los datos de cada iteración
    fa = f(a)
    fb = f(b)
    # Verifica que haya cambio de signo en el intervalo
    if fa * fb > 0:
        raise ValueError("No hay cambio de signo en el intervalo, el método de bisección no es aplicable.")
    for i in range(1, max_iter+1):
        xr = (a + b) / 2.0  # Punto medio
        fxr = f(xr)
        error = abs(b - a) / 2.0  # Error estimado
        datos.append([i, a, b, xr, f(a), f(b), fxr, error])
        # Criterios de paro: si f(xr) es suficientemente pequeño o el error es menor a la tolerancia
        if abs(fxr) < tol or error < tol:
            break
        # Decidir el nuevo intervalo según el signo
        if fa * fxr < 0:
            b = xr
            fb = fxr
        else:
            a = xr
            fa = fxr
    return datos

# ================================
# 5. EJEMPLOS REPRESENTATIVOS DE INGENIERÍA MECÁNICA
# ================================
# Cada ejemplo se resuelve con el método de bisección y los resultados se guardan en una hoja distinta.

# Ejemplo 1: Transferencia de calor en una aleta
# ----------------------------------------------
# Se busca la temperatura T donde la ecuación de balance de energía se anula:
#   f(T) = h*A*(T_inf - T) + q = 0
# Parámetros: h=10 W/m2K, A=0.01 m2, T_inf=25°C, q=5 W
# Intervalo de búsqueda: T en [0, 100] °C (ajustado para cambio de signo)
f1 = lambda T: 10*0.01*(25 - T) + 5
intervalo1 = (0, 100)

# Ejemplo 2: Momento en una viga simplemente apoyada con carga puntual
# --------------------------------------------------------------------
# Se busca la posición x donde el momento flector es cero:
#   f(x) = M(x) = P*a*x/L - P*x^2/(2*L)
# Parámetros: P=1000 N, a=2 m, L=4 m
# Intervalo de búsqueda: x en [0.1, 4] m (ajustado para evitar raíz exacta en el extremo)
f2 = lambda x: 1000*2*x/4 - 1000*x**2/(2*4)
intervalo2 = (0.1, 4)

# Ejemplo 3: Factor de fricción de Darcy-Weisbach (ecuación de Colebrook simplificada)
# ------------------------------------------------------------------------------------
# Se busca el factor de fricción f que satisface:
#   f(f) = 1/sqrt(f) + 2*log10(e/D/3.7 + 2.51/(Re*sqrt(f))) = 0
# Parámetros: e/D=0.01, Re=10000
# Intervalo de búsqueda: f en [0.008, 0.1]
f3 = lambda f: 1/math.sqrt(f) + 2*math.log10(0.01/3.7 + 2.51/(10000*math.sqrt(f)))
intervalo3 = (0.008, 0.1)

# ================================
# 6. CREAR HOJAS Y GUARDAR DATOS DE ITERACIONES
# ================================
# Para cada ejemplo, se crea (o reutiliza) una hoja y se escriben los datos de cada iteración.
# Así podrás graficar fácilmente en LibreOffice Calc.
TOL = 1e-5  # Tolerancia para el método de bisección
MAX_ITER = 30  # Máximo de iteraciones permitidas
nombres_hojas = ["Aleta_Calor", "Viga_Momento", "Friccion_Colebrook"]  # Lista con los nombres de las hojas

sheets = doc.Sheets  # Obtiene todas las hojas del documento
for idx, nombre in enumerate(nombres_hojas):  # Recorre cada nombre de hoja y su posición
    if sheets.hasByName(nombre):  # Si la hoja ya existe
        hoja = sheets.getByName(nombre)  # La obtiene
    else:
        sheets.insertNewByName(nombre, idx+1)  # Si no existe, la crea en la posición idx+1
        hoja = sheets.getByName(nombre)  # Y la obtiene
    for i in range(100):  # Recorre las primeras 100 filas
        for j in range(8):  # Recorre las primeras 8 columnas
            hoja.getCellByPosition(j, i).String = ""  # Limpia la celda (la deja vacía)

funcs = [f1, f2, f3]  # Lista de funciones a usar
intervalos = [intervalo1, intervalo2, intervalo3]  # Lista de intervalos para cada función

for idx, (f, intervalo, nombre_hoja) in enumerate(zip(funcs, intervalos, nombres_hojas)):  # Recorre funciones, intervalos y nombres de hoja juntos
    hoja = sheets.getByName(nombre_hoja)  # Obtiene la hoja correspondiente
    try:
        datos = biseccion(f, intervalo[0], intervalo[1], TOL, MAX_ITER)  # Ejecuta el método de bisección y guarda los resultados
        headers = ["Iter", "a", "b", "xr", "f(a)", "f(b)", "f(xr)", "Error"]  # Nombres de las columnas
        for col, h in enumerate(headers):  # Recorre cada nombre de columna y su posición
            hoja.getCellByPosition(col, 0).String = h  # Escribe el nombre en la primera fila
        hoja.getCellByPosition(0, len(datos)+2).String = "Para graficar: Selecciona las columnas Iter y Error, luego ve a Insertar > Gráfico."  # Instrucción para graficar
        for row, fila in enumerate(datos, start=1):  # Recorre cada fila de datos, empezando en la fila 1
            for col, valor in enumerate(fila):  # Recorre cada valor de la fila y su columna
                hoja.getCellByPosition(col, row).Value = float(valor)  # Escribe el valor en la celda correspondiente
    except ValueError as e:  # Si ocurre un error (por ejemplo, intervalo inválido)
        hoja.getCellByPosition(0, 0).String = "Error"  # Escribe "Error" en la hoja
        hoja.getCellByPosition(1, 0).String = str(e)  # Escribe el mensaje de error

nombres_hojas = ["Aleta_Calor", "Viga_Momento", "Friccion_Colebrook"]

sheets = doc.Sheets
for idx, nombre in enumerate(nombres_hojas):
    # Si la hoja ya existe, la reutiliza; si no, la crea
    if sheets.hasByName(nombre):
        hoja = sheets.getByName(nombre)
    else:
        sheets.insertNewByName(nombre, idx+1)
        hoja = sheets.getByName(nombre)
    # Limpia las primeras 100 filas y 8 columnas (opcional, para evitar datos viejos)
    for i in range(100):
        for j in range(8):
            hoja.getCellByPosition(j, i).String = ""

funcs = [f1, f2, f3]
intervalos = [intervalo1, intervalo2, intervalo3]

for idx, (f, intervalo, nombre_hoja) in enumerate(zip(funcs, intervalos, nombres_hojas)):
    hoja = sheets.getByName(nombre_hoja)  # Obtiene la hoja correspondiente
    try:  # Intenta ejecutar el bloque de código siguiente
        datos = biseccion(f, intervalo[0], intervalo[1], TOL, MAX_ITER)  # Llama a la función bisección y guarda los resultados
        headers = ["Iter", "a", "b", "xr", "f(a)", "f(b)", "f(xr)", "Error"]  # Lista con los nombres de las columnas
        for col, h in enumerate(headers):  # Recorre cada nombre de columna y su posición
            hoja.getCellByPosition(col, 0).String = h  # Escribe el nombre de la columna en la primera fila
        # Instrucción para graficar en Calc
        hoja.getCellByPosition(0, len(datos)+2).String = "Para graficar: Selecciona las columnas Iter y Error, luego ve a Insertar > Gráfico."  # Escribe una instrucción para graficar debajo de los datos
        for row, fila in enumerate(datos, start=1):  # Recorre cada fila de datos, empezando desde la fila 1
            for col, valor in enumerate(fila):  # Recorre cada valor de la fila y su posición (columna)
                hoja.getCellByPosition(col, row).Value = float(valor)  # Escribe el valor en la celda correspondiente, como número
    except ValueError as e:  # Si ocurre un error de tipo ValueError (por ejemplo, intervalo inválido)
        # Si el intervalo no es válido, se muestra el error en la hoja
        hoja.getCellByPosition(0, 0).String = "Error"  # Escribe la palabra "Error" en la primera celda de la hoja
        hoja.getCellByPosition(1, 0).String = str(e)  # Escribe el mensaje de error en la segunda celda de la hoja

# ================================
# 7. MENSAJE FINAL
# ================================
print("Ejemplos de bisección completados. Los datos están listos para graficar en LibreOffice Calc.")  # Mensaje final en la consola


#usar en la teminal del powershell (primero en ejecutar)
# & "C:\Program Files\LibreOffice\program\soffice.exe" '--accept=socket,host=localhost,port=2002;urp;' --norestore --nologo --nodefault
#usar en terminal vs code (segundo en ejecutar)
#  & "C:\Program Files\LibreOffice\program\python.exe" "C:\Users\User\OneDrive\Documents\libreoffice_cal\ejercicios_metodos_numericos\01_Biseccion\Biseccion.py"