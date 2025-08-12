# Métodos Numéricos con LibreOffice Calc y Python

Este repositorio contiene una colección de ejercicios de métodos numéricos implementados en Python, con el objetivo de interactuar con LibreOffice Calc para la visualización de datos y resultados. Cada método se encuentra en su propia carpeta, conteniendo un archivo de Calc (.ods), un script de Python (.py) y un notebook de Jupyter (.ipynb) con la explicación teórica.

## Estructura del Repositorio

El proyecto está organizado en las siguientes carpetas:

-   **/01_Biseccion**: Implementa el Método de Bisección para encontrar raíces de ecuaciones. El script de Python calcula las iteraciones y las escribe en el archivo `.ods` para su posterior análisis y graficación.
-   **/02_Interpolacion**: Contiene métodos de interpolación, como el Polinomio de Lagrange. El script genera un polinomio a partir de un conjunto de puntos y lo evalúa, guardando los resultados en la hoja de cálculo.
-   **/03_Integracion_Numerica**: Aplica reglas de integración numérica (como la regla del Trapecio o Simpson) para aproximar el valor de integrales definidas. Los resultados del proceso se exportan a Calc.
-   **/04_Ecuaciones_Diferenciales**: Proporciona soluciones a ecuaciones diferenciales ordinarias (EDO) usando métodos como el de Euler o Runge-Kutta. El script calcula la solución paso a paso y la almacena en el archivo `.ods`.

---

## Uso de la API de LibreOffice con Python (UNO)

La comunicación entre los scripts de Python y LibreOffice Calc se realiza a través de la API **UNO (Universal Network Objects)**. Esta API permite controlar la suite de LibreOffice desde lenguajes externos como Python.

### ¿Cómo funciona?

1.  **Servidor UNO**: Para que un script externo pueda comunicarse con LibreOffice, la aplicación debe iniciarse en un modo "escucha", aceptando conexiones a través de un socket. Esto se logra con un comando específico que abre LibreOffice y lo deja listo para recibir instrucciones.

2.  **Conexión desde Python**:
    El script de Python utiliza la librería `uno` para conectarse a esa instancia de LibreOffice en ejecución.
    ```python
    import uno

    # Obtener el contexto del componente local
    localContext = uno.getComponentContext()
    resolver = localContext.ServiceManager.createInstanceWithContext(
        "com.sun.star.bridge.UnoUrlResolver", localContext
    )
    # Conectarse al socket que LibreOffice está escuchando
    context = resolver.resolve(
        "uno:socket,host=localhost,port=2002;urp;StarOffice.ComponentContext"
    )
    desktop = context.ServiceManager.createInstanceWithContext(
        "com.sun.star.frame.Desktop", context
    )
    ```

3.  **Manipulación de Documentos**:
    Una vez conectado, el script puede manipular los documentos de Calc:
    -   **Abrir un archivo**:
        ```python
        ruta_del_archivo = "C:/.../Biseccion.ods"
        url = uno.systemPathToFileUrl(ruta_del_archivo)
        doc = desktop.loadComponentFromURL(url, "_blank", 0, ())
        ```
    -   **Acceder a las hojas (Sheets)**:
        ```python
        # Por índice o por nombre
        sheet = doc.Sheets[0]
        sheet = doc.Sheets.getByName("MiHoja")
        ```
    -   **Acceder a las celdas (Cells)**:
        ```python
        # Por posición (columna, fila)
        cell = sheet.getCellByPosition(0, 0) # Celda A1
        ```
    -   **Escribir y leer datos**:
        ```python
        # Escribir un valor numérico
        cell.setValue(3.14159)

        # Escribir texto
        cell.setString("Hola Mundo")

        # Leer un valor
        valor = cell.getValue()
        ```

### ¿Cómo ejecutar los scripts?

Para que la comunicación funcione, debes seguir dos pasos en orden:

1.  **Iniciar LibreOffice en modo servidor**:
    Abre una terminal (como PowerShell o CMD) y ejecuta el siguiente comando. Esto abrirá LibreOffice y lo dejará esperando instrucciones del script.
    ```sh
    & "C:\Program Files\LibreOffice\program\soffice.exe" '--accept=socket,host=localhost,port=2002;urp;' --norestore --nologo --nodefault
    ```
    *Nota: Deja esta terminal abierta mientras ejecutas el script de Python.*

2.  **Ejecutar el script de Python**:
    Abre una **segunda terminal** y usa el intérprete de Python que viene incluido con LibreOffice para ejecutar tu archivo `.py`. Esto es crucial, ya que este intérprete tiene acceso a la librería `uno`.
    ```sh
    & "C:\Program Files\LibreOffice\program\python.exe" "C:\ruta\completa\a\tu\script.py"
    ```
    Por ejemplo, para el método de bisección:
    ```sh
    & "C:\Program Files\LibreOffice\program\python.exe" "C:\Users\User\OneDrive\Documents\libreoffice_cal\ejercicios_metodos_numericos\01_Biseccion\Biseccion.py"
    ```

Al ejecutar el script, verás cómo la hoja de cálculo de LibreOffice se llena automáticamente con los datos calculados.
