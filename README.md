
# Bulk File Renamer

![Python](https://img.shields.io/badge/Python-3.10%2B-3776AB?logo=python&logoColor=white)
![OpenPyXL](https://img.shields.io/badge/OpenPyXL-3.1.5-217346)
![Windows](https://img.shields.io/badge/Windows-Compatible-0078D6?logo=windows)
![Git](https://img.shields.io/badge/Git-Version_Control-F05032?logo=git&logoColor=white)
![Status](https://img.shields.io/badge/Status-Functional-brightgreen)

## 1. Descripción del proyecto

**Bulk File Renamer** es una herramienta desarrollada en Python que permite renombrar archivos de manera masiva utilizando un inventario documental en formato Excel (.xlsx).

El programa permite seleccionar un archivo Excel, identificar las rutas originales de los archivos, preparar los nuevos nombres, realizar validaciones preventivas y ejecutar el renombrado previa autorización del usuario.

Finalmente, genera un reporte en Excel con los resultados de la operación, incluyendo los archivos renombrados, las rutas originales, las nuevas rutas y los errores identificados.

La herramienta está orientada a optimizar la gestión documental, reducir el trabajo manual y facilitar la estandarización de nombres de archivos.

---

## 2. Objetivos

- Automatizar el renombrado masivo de archivos.
- Reducir el tiempo dedicado a la gestión documental.
- Estandarizar la nomenclatura de documentos.
- Reducir errores humanos durante el renombrado.
- Detectar conflictos antes de modificar los archivos.
- Evitar la sobrescritura accidental de archivos existentes.
- Generar reportes de trazabilidad documental.
- Facilitar la organización de grandes volúmenes de información.

---

## 3. Aplicaciones

El programa puede utilizarse en diferentes sectores y actividades:

- Gestión documental de proyectos de ingeniería.
- Organización de documentos técnicos.
- Administración de expedientes de licitación.
- Organización de planos y especificaciones técnicas.
- Clasificación de material académico.
- Organización de fotografías y videos.
- Administración de documentos empresariales.
- Preparación de documentos para sistemas RAG.
- Estandarización de archivos para bases de conocimiento.
- Organización de documentos para agentes de inteligencia artificial.

---

## 4. Características principales

- Selección del archivo Excel mediante una interfaz gráfica.
- Lectura de inventarios documentales.
- Renombrado masivo de archivos.
- Conservación de la extensión original.
- Conservación de la ubicación original del archivo.
- Identificación de archivos inexistentes.
- Detección de nombres inválidos.
- Detección de destinos duplicados.
- Validación de nombres reservados de Windows.
- Validación preventiva de longitud de rutas.
- Vista previa de los cambios mediante la terminal.
- Confirmación del usuario antes del renombrado.
- Manejo individual de errores durante la ejecución.
- Generación automática de reportes Excel.
- Registro de fecha y hora de ejecución.

---

## 5. Tecnologías utilizadas

| Tecnología | Aplicación |
|---|---|
| Python | Lenguaje principal de programación |
| OpenPyXL | Lectura y generación de archivos Excel |
| Pathlib | Gestión de archivos y rutas |
| Tkinter | Interfaz gráfica para seleccionar archivos |
| Datetime | Registro de fecha y hora |
| Re | Validación mediante expresiones regulares |
| Git | Control de versiones |
| GitHub | Almacenamiento del código fuente |
| Visual Studio Code | Entorno de desarrollo |

### Dependencias externas

La dependencia externa principal del proyecto es:

```txt
openpyxl==3.1.5
```

OpenPyXL utiliza adicionalmente la dependencia `et_xmlfile`.

Las demás librerías utilizadas forman parte de la biblioteca estándar de Python.

---

## 6. Estructura del proyecto

```text
bulk-file-renamer/
│
├── main.py
├── requirements.txt
├── README.md
├── .gitignore
│
└── .venv/                 # Entorno virtual local
```

### Descripción de los archivos

| Archivo | Descripción |
|---|---|
| main.py | Código principal del programa |
| requirements.txt | Dependencias necesarias |
| README.md | Documentación del proyecto |
| .gitignore | Archivos excluidos del control de versiones |
| .venv | Entorno virtual de Python |

El entorno virtual `.venv` no debe subirse a GitHub.

---

## 7. Requisitos del sistema

- Python 3.10 o superior.
- Sistema operativo Windows recomendado.
- Tkinter disponible en la instalación de Python.
- Acceso de lectura y escritura a los archivos.
- Inventario documental en formato `.xlsx`.
- Microsoft Excel o una aplicación compatible para preparar el inventario.

No es necesario tener Microsoft Excel instalado para que Python pueda leer o generar los archivos `.xlsx`.

El programa está orientado principalmente a Windows debido a sus reglas de validación de nombres y rutas.

---

## 8. Instalación

### 8.1. Clonar el repositorio

```bash
git clone URL_DEL_REPOSITORIO
```

Ingresar a la carpeta del proyecto:

```bash
cd bulk-file-renamer
```

### 8.2. Crear un entorno virtual

```bash
python -m venv .venv
```

### 8.3. Activar el entorno virtual

En Windows utilizando Git Bash:

```bash
source .venv/Scripts/activate
```

En Windows utilizando PowerShell:

```powershell
.venv\Scripts\Activate.ps1
```

En Windows utilizando CMD:

```cmd
.venv\Scripts\activate.bat
```

En Linux o macOS:

```bash
source .venv/bin/activate
```

La compatibilidad completa del programa con Linux y macOS no ha sido verificada.

### 8.4. Instalar las dependencias

```bash
pip install -r requirements.txt
```

Alternativamente:

```bash
pip install openpyxl
```

### 8.5. Verificar las dependencias instaladas

```bash
pip list
```

---

## 9. Preparación del archivo Excel

El programa utiliza un inventario documental como fuente de información para identificar los archivos que serán renombrados.

El proceso requiere dos etapas:

1. Elaboración del inventario documental inicial.
2. Incorporación de los nuevos nombres de los archivos.

### 9.1. Excel inicial

El inventario inicial debe contener como mínimo las siguientes columnas:

| N° | Archivo | Ruta_completa |
|---:|---|---|
| 1 | Clase 01.pdf | C:\Documentos\Clase 01.pdf |
| 2 | Video 01.mp4 | C:\Documentos\Video 01.mp4 |
| 3 | Actividad.docx | C:\Documentos\Actividad.docx |
| 4 | Presupuesto.xlsx | C:\Documentos\Presupuesto.xlsx |

#### Descripción de las columnas

| Columna | Descripción |
|---|---|
| N° | Identificador del archivo |
| Archivo | Nombre actual del archivo, incluyendo su extensión |
| Ruta_completa | Ubicación completa del archivo dentro del sistema |

Se recomienda utilizar identificadores únicos en la columna `N°`.

La columna `Ruta_completa` debe contener la ruta del archivo, incluyendo su nombre y extensión.

Ejemplo correcto:

```text
C:\Documentos\Clase 01.pdf
```

Ejemplo incorrecto:

```text
C:\Documentos\
```

El segundo ejemplo corresponde a una carpeta y no a un archivo.

**Importante:** el Excel inicial todavía no puede utilizarse directamente para ejecutar el renombrado. Primero debe incorporarse la columna `Nuevo_nombre`.

---

### 9.2. Inventario documental ampliado

El programa también admite inventarios que contienen información adicional.

Por ejemplo:

| Columna | Encabezado | Obligatoria |
|---|---|---|
| A | N° | Sí |
| B | Archivo | Sí |
| C | Nombre | No |
| D | Extensión | No |
| E | Carpeta | No |
| F | Tamaño_MB | No |
| G | Fecha_modificación | No |
| H | Ruta_completa | Sí |
| I | Nuevo_nombre | Sí |

Las columnas adicionales pueden utilizarse para complementar la gestión documental.

El programa identifica las columnas por sus encabezados, por lo que no es necesario conservar un orden específico.

Los encabezados deben encontrarse en la primera fila de la hoja activa del Excel.

---

### 9.3. Excel preparado para el renombrado

Al inventario inicial se debe agregar una columna denominada exactamente:

```text
Nuevo_nombre
```

En esta columna se ingresarán los nuevos nombres de los archivos.

Ejemplo:

| N° | Archivo | Ruta_completa | Nuevo_nombre |
|---:|---|---|---|
| 1 | Clase 01.pdf | C:\Documentos\Clase 01.pdf | M01-S01-DIA_Diagnostico |
| 2 | Video 01.mp4 | C:\Documentos\Video 01.mp4 | M01-S01-VID_Diagnostico |
| 3 | Actividad.docx | C:\Documentos\Actividad.docx | M01-S01-ACT_Diagnostico |
| 4 | Presupuesto.xlsx | C:\Documentos\Presupuesto.xlsx | |

Las cuatro columnas obligatorias para ejecutar el programa son:

```text
N°
Archivo
Ruta_completa
Nuevo_nombre
```

Los encabezados deben respetar exactamente los nombres indicados.

---

### 9.4. Reglas para ingresar los nuevos nombres

- Se recomienda ingresar los nombres sin extensión.
- El programa agrega automáticamente la extensión original.
- Si el nuevo nombre ya contiene la extensión original, no se vuelve a agregar.
- Las celdas vacías de `Nuevo_nombre` se ignoran.
- No se deben ingresar rutas completas en `Nuevo_nombre`.
- No se deben utilizar caracteres prohibidos por Windows.
- Se recomienda utilizar nombres cortos y descriptivos.
- Se recomienda guardar y cerrar el Excel antes de ejecutar el programa.

Ejemplo:

```text
Nombre original: Clase 01.pdf
Nuevo_nombre: M01-S01-DIA_Diagnostico
Resultado: M01-S01-DIA_Diagnostico.pdf
```

También es válido:

```text
Nuevo_nombre: M01-S01-DIA_Diagnostico.pdf
```

El programa evita duplicar la extensión original.

Sin embargo, no convierte formatos de archivos. Si se introduce una extensión diferente, el programa puede agregar igualmente la extensión original.

---

### 9.5. Archivos que no deben renombrarse

Si un archivo debe conservar su nombre original, se debe dejar vacía la columna `Nuevo_nombre`.

Ejemplo:

| N° | Archivo | Nuevo_nombre | Acción |
|---:|---|---|---|
| 1 | Clase 01.pdf | M01-S01-DIA_Diagnostico | Renombrar |
| 2 | Video 01.mp4 | M01-S01-VID_Diagnostico | Renombrar |
| 3 | Actividad.docx | | Ignorar |
| 4 | Presupuesto.xlsx | | Ignorar |

En este ejemplo, solamente se prepararán los archivos 1 y 2 para el renombrado.

---

## 10. Ejecución del programa

### 10.1. Iniciar el programa

Desde la terminal:

```bash
python main.py
```

### 10.2. Seleccionar el archivo Excel

El programa abrirá una ventana gráfica para seleccionar el inventario documental.

Por defecto, la ventana se abre en la carpeta:

```text
Downloads
```

Seleccionar el archivo Excel que contiene la columna `Nuevo_nombre`.

### 10.3. Revisar las validaciones

El programa mostrará en la terminal los nombres originales, los nuevos nombres y el resultado de las validaciones.

Ejemplo ilustrativo:

```text
==================================================
BULK FILE RENAMER
==================================================

Excel seleccionado: inventario_documental.xlsx
Total de archivos: 4
Archivos por renombrar: 3

RESULTADO DE VALIDACIONES
==================================================

Archivo N°: 1
Actual: Clase 01.pdf
Nuevo:  M01-S01-DIA_Diagnostico.pdf
Estado: VALIDO

--------------------------------------------------

Archivo N°: 2
Actual: Video 01.mp4
Nuevo:  M01-S01-VID_Diagnostico.mp4
Estado: VALIDO

--------------------------------------------------

Archivo N°: 3
Actual: Actividad.docx
Nuevo:  M01-S01-ACT_Diagnostico.docx
Estado: VALIDO

--------------------------------------------------

RESUMEN
==================================================
Archivos válidos: 3
Archivos con errores: 0
```

### 10.4. Confirmar el renombrado

El programa solicitará autorización antes de modificar los archivos.

```text
¿Desea renombrar los 3 archivos válidos? (S/N):
```

Opciones:

| Respuesta | Acción |
|---|---|
| S | Ejecutar el renombrado |
| N | Cancelar la operación |

Cualquier respuesta diferente de `S`, después de eliminar espacios y convertirla a mayúsculas, cancela la operación.

### 10.5. Resultado final

```text
EJECUTANDO RENOMBRADO
==================================================

[OK] Clase 01.pdf
  -> M01-S01-DIA_Diagnostico.pdf

[OK] Video 01.mp4
  -> M01-S01-VID_Diagnostico.mp4

[OK] Actividad.docx
  -> M01-S01-ACT_Diagnostico.docx

RESULTADO FINAL
==================================================
Archivos procesados: 3
Archivos renombrados: 3
Archivos con errores: 0
```

---

## 11. Flujo de funcionamiento

```mermaid
flowchart TD
    A[Inicio] --> B[Seleccionar archivo Excel]
    B --> C[Leer inventario documental]
    C --> D[Verificar columnas obligatorias]
    D --> E[Preparar nuevos nombres]
    E --> F[Validar archivos y rutas]
    F --> G[Mostrar resultados de validacion]
    G --> H{Existen archivos validos?}
    H -->|No| I[Generar reporte Excel]
    H -->|Si| J{Usuario confirma?}
    J -->|No| K[Cancelar operacion]
    J -->|Si| L[Renombrar archivos validos]
    L --> M[Registrar resultados y errores]
    M --> I
    I --> N[Fin]
    K --> N
```

---

## 12. Arquitectura del código

El programa está organizado mediante funciones independientes, facilitando su comprensión, mantenimiento y ampliación.

| Función | Responsabilidad |
|---|---|
| solicitar_ruta_excel() | Seleccionar el archivo Excel |
| leer_excel() | Leer y estructurar los registros |
| preparar_cambios() | Construir las rutas originales y nuevas |
| validar_cambios() | Verificar las condiciones del renombrado |
| renombrar_archivos() | Ejecutar los cambios autorizados |
| generar_reporte() | Generar el reporte Excel |
| main() | Coordinar el flujo principal |

### 12.1. solicitar_ruta_excel()

```python
def solicitar_ruta_excel() -> Path:
```

Utiliza Tkinter para abrir una ventana gráfica que permite seleccionar un archivo Excel.

Retorna un objeto `Path` con la ubicación del archivo seleccionado.

Si el usuario cancela la selección, el programa finaliza.

### 12.2. leer_excel()

```python
def leer_excel(ruta_excel: Path) -> list[dict]:
```

Responsabilidades:

- Abrir el archivo Excel en modo lectura.
- Seleccionar la hoja activa.
- Identificar los encabezados.
- Verificar las columnas obligatorias.
- Ignorar filas completamente vacías.
- Convertir cada registro en un diccionario.
- Cerrar el archivo Excel.

Retorna una lista de diccionarios con la información del inventario.

### 12.3. preparar_cambios()

```python
def preparar_cambios(registros: list[dict]) -> list[dict]:
```

Responsabilidades:

- Identificar los archivos con nuevos nombres.
- Ignorar las celdas vacías.
- Eliminar espacios al inicio y al final.
- Detectar caracteres prohibidos.
- Obtener la extensión original.
- Construir la nueva ruta.
- Mantener la ubicación original del archivo.

Retorna una lista de cambios propuestos.

### 12.4. validar_cambios()

```python
def validar_cambios(cambios: list[dict]) -> list[dict]:
```

Evalúa las condiciones necesarias antes de ejecutar el renombrado.

Asigna a cada cambio uno de los siguientes estados:

- VALIDO
- ERROR

También registra las observaciones correspondientes.

### 12.5. renombrar_archivos()

```python
def renombrar_archivos(cambios: list[dict]) -> list[dict]:
```

Ejecuta el renombrado únicamente de los archivos que superaron las validaciones.

Utiliza el método:

```python
original.rename(nueva)
```

Antes de ejecutar el cambio, comprueba nuevamente la existencia del archivo original y la disponibilidad del destino.

Captura los errores del sistema operativo mediante `OSError`.

### 12.6. generar_reporte()

```python
def generar_reporte(cambios: list[dict]) -> Path:
```

Genera un archivo Excel con los resultados del proceso.

El reporte contiene:

- Identificación del archivo.
- Nombre original.
- Nombre nuevo.
- Ruta original.
- Ruta nueva.
- Estado final.
- Observaciones.
- Fecha y hora de ejecución.

Retorna la ruta del reporte generado.

### 12.7. main()

```python
def main():
```

Coordina la ejecución de todas las funciones del programa.

El punto de entrada se define mediante:

```python
if __name__ == "__main__":
    main()
```

---

## 13. Validaciones de seguridad

El programa incorpora las siguientes validaciones preventivas:

| Validación | Descripción |
|---|---|
| Archivo original | Comprueba que el archivo exista |
| Nombre diferente | Comprueba que el nombre realmente cambie |
| Archivo destino | Comprueba que el destino no exista |
| Caracteres prohibidos | Detecta caracteres inválidos en Windows |
| Nombres reservados | Detecta nombres reservados del sistema |
| Longitud de ruta | Rechaza rutas de 260 caracteres o más |
| Destinos duplicados | Detecta destinos repetidos dentro del inventario |
| Confirmación | Solicita autorización antes de modificar archivos |

### 13.1. Caracteres prohibidos

El programa utiliza expresiones regulares para identificar caracteres no permitidos:

```text
< > : " / \ | ? *
```

También detecta caracteres de control.

### 13.2. Nombres reservados de Windows

El programa identifica los siguientes nombres reservados:

```text
CON
PRN
AUX
NUL
COM1 - COM9
LPT1 - LPT9
```

### 13.3. Longitud de las rutas

El programa establece un límite preventivo de 260 caracteres para la ruta absoluta del archivo.

Este límite busca reducir problemas de compatibilidad con Windows y aplicaciones que utilizan restricciones tradicionales de longitud de rutas.

No representa necesariamente el límite máximo de todas las configuraciones modernas de Windows.

### 13.4. Destinos duplicados

El programa utiliza un conjunto de Python (`set`) para identificar rutas de destino repetidas.

La comparación utiliza `casefold()` para reducir conflictos relacionados con diferencias entre mayúsculas y minúsculas.

Cuando encuentra un destino repetido, marca como error la aparición posterior.

---

## 14. Reporte de resultados

El programa genera automáticamente un archivo Excel después de ejecutar el renombrado.

También genera un reporte cuando no existen archivos válidos para renombrar.

### 14.1. Ubicación del reporte

```text
C:\Users\Usuario\Downloads\Bulk_File_Renamer\
```

La ubicación se construye dinámicamente mediante:

```python
Path.home() / "Downloads" / "Bulk_File_Renamer"
```

Si la carpeta no existe, el programa la crea automáticamente.

### 14.2. Nombre del reporte

El reporte utiliza la fecha, hora y microsegundos de ejecución.

```text
Reporte_Renombrado_YYYYMMDD_HHMMSS_microsegundos.xlsx
```

Ejemplo:

```text
Reporte_Renombrado_20261202_183045_123456.xlsx
```

Esto reduce la posibilidad de sobrescribir reportes anteriores.

### 14.3. Estructura del reporte

| Columna | Encabezado | Descripción |
|---|---|---|
| A | N° | Identificador del archivo |
| B | Nombre_original | Nombre anterior |
| C | Nombre_nuevo | Nombre propuesto |
| D | Ruta_original | Ubicación anterior |
| E | Ruta_nueva | Ubicación propuesta |
| F | Estado | Resultado del proceso |
| G | Observaciones | Errores identificados |
| H | Fecha_ejecucion | Fecha y hora del proceso |

La hoja del reporte se denomina:

```text
Resultados
```

El reporte incluye filtros automáticos e inmovilización de la primera fila y la primera columna.

### 14.4. Estados del programa

| Estado | Descripción |
|---|---|
| VALIDO | El archivo superó las validaciones |
| ERROR | Se identificó un problema |
| RENOMBRADO | El archivo fue renombrado correctamente |

### 14.5. Ejemplo de resultados

| N° | Nombre_original | Nombre_nuevo | Estado | Observaciones |
|---:|---|---|---|---|
| 1 | Clase 01.pdf | M01-S01-DIA.pdf | RENOMBRADO | |
| 2 | Video 01.mp4 | M01-S01-VID.mp4 | RENOMBRADO | |
| 3 | Actividad.docx | M01-S01-ACT.docx | ERROR | El archivo original no existe |

El reporte real contiene también las rutas completas y la fecha de ejecución.

---

## 15. Caso práctico: gestión documental académica

Una aplicación del programa consiste en organizar documentos de programas académicos, cursos y especializaciones.

### 15.1. Nomenclatura documental

Se propone la siguiente estructura:

```text
MODULO-SESION-TIPO_Tema.extension
```

Ejemplo:

```text
M03-S01-VID_Experiencia_Operaciones.mp4
```

### 15.2. Componentes de la nomenclatura

| Componente | Descripción |
|---|---|
| M03 | Módulo 03 |
| S01 | Sesión 01 |
| VID | Tipo de documento |
| Experiencia_Operaciones | Tema del documento |
| .mp4 | Extensión original |

### 15.3. Tipos de documentos

| Código | Tipo documental |
|---|---|
| VID | Video |
| TRA | Transcripción |
| DIA | Diapositivas |
| LEC | Lectura |
| ACT | Actividad |
| HER | Herramienta |
| LIB | Libro |
| CAS | Caso de estudio |
| RES | Resumen |
| APL | Aplicación práctica |
| ENT | Entregable |

### 15.4. Ejemplo antes del renombrado

```text
Documentos/
│
├── GMT20261023-000942_Recording.mp4
├── Exp y Ops.pptx
├── Diseño de una atención memorable.docx
└── Kit gestión operaciones.xlsx
```

### 15.5. Ejemplo después del renombrado

```text
Documentos/
│
├── M03-S01-VID_Experiencia_Operaciones.mp4
├── M03-S01-DIA_Experiencia_Operaciones.pptx
├── M03-S00-ACT_Atencion_Memorable.docx
└── M03-S00-HER_Gestion_Operaciones.xlsx
```

Esta nomenclatura facilita la identificación, clasificación y recuperación de documentos relacionados.

El código `S00` puede utilizarse para documentos generales que no pertenecen a una sesión específica.

La nomenclatura es un ejemplo de aplicación. El programa no genera automáticamente estos códigos; deben definirse en el Excel.

---

## 16. Manejo de errores

### Error: falta una columna obligatoria

```text
ValueError: Falta la columna obligatoria: Nuevo_nombre
```

Solución:

Verificar que el Excel contenga los cuatro encabezados obligatorios en la primera fila de la hoja activa.

### Error: el archivo original no existe

```text
El archivo original no existe.
```

Solución:

Verificar que la ruta registrada en el Excel corresponda a la ubicación actual del archivo.

### Error: el archivo destino ya existe

```text
El archivo destino ya existe.
```

Solución:

Modificar el nuevo nombre o revisar si el archivo fue renombrado anteriormente.

### Error: ruta demasiado extensa

```text
La ruta supera el límite preventivo.
```

Solución:

Reducir la longitud del nombre del archivo o utilizar una ubicación con una ruta más corta.

### Error: destino duplicado

```text
Destino duplicado en el Excel.
```

Solución:

Verificar que los archivos ubicados en una misma carpeta no tengan asignado el mismo nombre de destino.

### Error: nombre reservado

```text
Nombre reservado por Windows.
```

Solución:

Utilizar un nombre diferente que no corresponda a una palabra reservada del sistema operativo.

### Error: módulo no encontrado

```text
ModuleNotFoundError: No module named 'openpyxl'
```

Solución:

Activar el entorno virtual e instalar las dependencias:

```bash
source .venv/Scripts/activate
pip install -r requirements.txt
```

### Error: permisos insuficientes

El sistema operativo puede impedir el renombrado si un archivo está abierto, bloqueado o protegido.

Solución:

- Cerrar el archivo.
- Verificar los permisos de escritura.
- Revisar si otro programa está utilizando el archivo.
- Ejecutar nuevamente el proceso después de corregir el problema.

---

## 17. Limitaciones de la versión actual

- No genera automáticamente el inventario documental inicial.
- No genera automáticamente los nuevos nombres.
- No actualiza el Excel original después del renombrado.
- No incorpora una función automática de reversión.
- No crea copias de seguridad de los archivos originales.
- No permite mover archivos entre carpetas.
- No convierte formatos de archivos.
- No permite renombrar carpetas.
- No admite archivos Excel en formato `.xls`.
- Solamente procesa la hoja activa del archivo Excel.
- Los registros con nombres que contienen caracteres prohibidos pueden descartarse durante la preparación y no aparecer en el reporte.
- Si el usuario cancela la confirmación, no se genera un reporte.
- El reporte se genera al finalizar el proceso y no durante cada operación.
- El renombrado no es una operación transaccional: algunos archivos pueden renombrarse correctamente aunque otros presenten errores.
- No admite intercambios directos de nombres entre archivos cuyos destinos ya existen.

Después de ejecutar el programa, se recomienda generar un nuevo inventario documental o actualizar manualmente las rutas del Excel original.

---

## 18. Roadmap

### Funcionalidades implementadas

- [x] Selección gráfica del archivo Excel.
- [x] Lectura del inventario documental.
- [x] Validación de columnas obligatorias.
- [x] Preparación de nuevos nombres.
- [x] Conservación de extensiones.
- [x] Validación de archivos y rutas.
- [x] Detección de destinos duplicados.
- [x] Vista previa del renombrado.
- [x] Confirmación del usuario.
- [x] Renombrado masivo.
- [x] Manejo individual de errores.
- [x] Generación de reportes Excel.

### Mejoras futuras

- [ ] Actualización automática del inventario original.
- [ ] Generación de copias de seguridad del inventario.
- [ ] Función para revertir el renombrado.
- [ ] Registro completo de archivos omitidos.
- [ ] Validaciones adicionales de integridad documental.
- [ ] Generación automática de inventarios.
- [ ] Generación automática de nomenclaturas.
- [ ] Incorporación de reglas de renombrado.
- [ ] Interfaz gráfica completa.
- [ ] Implementación de pruebas unitarias.
- [ ] Integración con sistemas de gestión documental.
- [ ] Integración con agentes de inteligencia artificial.
- [ ] Generación de un archivo ejecutable (.exe).

---

## 19. Buenas prácticas

Antes de ejecutar un renombrado masivo:

1. Realizar una copia de seguridad de los archivos.
2. Verificar que las rutas del Excel estén actualizadas.
3. Revisar cuidadosamente los nuevos nombres.
4. Utilizar identificadores únicos.
5. Ejecutar una prueba con pocos archivos.
6. Revisar los resultados de las validaciones.
7. Confirmar el renombrado únicamente si los cambios son correctos.
8. Conservar el reporte generado.
9. Actualizar el inventario documental después de la ejecución.

El programa modifica directamente los nombres de los archivos originales.

No genera copias de los archivos renombrados.

---

## 20. Control de versiones y privacidad

Se recomienda utilizar el siguiente contenido en el archivo `.gitignore`:

```gitignore
# Entorno virtual
.venv/

# Archivos temporales de Python
__pycache__/
*.pyc

# Archivos Excel
*.xlsx
*.xls

# Variables de entorno
.env

# Archivos temporales
*.tmp

# Configuración local
.vscode/
```

Los inventarios documentales y reportes reales pueden contener información privada, nombres de proyectos y rutas locales.

Por este motivo, no se recomienda publicarlos directamente en GitHub.

Para compartir ejemplos, utilizar datos ficticios que no contengan información confidencial.

---

## 21. Documentación de referencia

- [Python Documentation](https://docs.python.org/3/)
- [Pathlib](https://docs.python.org/3/library/pathlib.html)
- [Tkinter](https://docs.python.org/3/library/tkinter.html)
- [OpenPyXL](https://openpyxl.readthedocs.io/)
- [Regular Expressions](https://docs.python.org/3/library/re.html)
- [Datetime](https://docs.python.org/3/library/datetime.html)
- [Git Documentation](https://git-scm.com/doc)
- [GitHub Documentation](https://docs.github.com/)

---

## 22. Autor

**Walter Oswaldo Milla Pérez**

Bachiller en Ingeniería Mecánica.

Áreas de interés:

- Ingeniería y gestión de proyectos.
- Presupuestos y estimación de costos.
- Automatización de procesos.
- Gestión documental.
- Desarrollo de herramientas con Python.
- Inteligencia artificial.
- Sistemas RAG.
- Desarrollo de agentes inteligentes.

---

## 23. Licencia

La licencia del proyecto se encuentra pendiente de definición.

---

## 24. Estado del proyecto

**Functional - Initial Version**

El proyecto cuenta con las funcionalidades principales necesarias para ejecutar el renombrado masivo de archivos mediante inventarios Excel.

Las futuras versiones estarán orientadas a mejorar la trazabilidad, seguridad, automatización y experiencia del usuario.

---

> Automating repetitive tasks to focus on high-value engineering activities.

**Bulk File Renamer | Python Automation Project**
