from pathlib import Path
from openpyxl import load_workbook, Workbook
from tkinter import Tk, filedialog
from datetime import datetime
import re


def solicitar_ruta_excel() -> Path:
    """Permite seleccionar un archivo Excel mediante una ventana."""

    # Crear la ventana principal
    ventana = Tk()

    # Ocultar la ventana principal
    ventana.withdraw()

    # Mostrar el explorador de archivos
    ruta = filedialog.askopenfilename(
        title="Seleccionar archivo Excel",
        initialdir=Path.home() / "Downloads",
        filetypes=[("Archivos Excel", "*.xlsx")]
    )

    # Cerrar la ventana principal
    ventana.destroy()

    # Validar que se seleccionó un archivo
    if not ruta:
        raise SystemExit("No se seleccionó ningún archivo.")

    return Path(ruta)


def leer_excel(ruta_excel: Path) -> list[dict]:
    """Lee el inventario Excel y retorna una lista de diccionarios."""

    # Abrir el archivo Excel
    libro = load_workbook(ruta_excel, read_only=True)

    try:
        # Seleccionar la hoja activa
        hoja = libro.active

        # Obtener los encabezados de la primera fila
        encabezados = [
            celda.value for celda in hoja[1]
        ]

        # Columnas necesarias para el funcionamiento del programa
        columnas_requeridas = [
            "N°",
            "Archivo",
            "Ruta_completa",
            "Nuevo_nombre"
        ]

        # Identificar las columnas faltantes
        for columna in columnas_requeridas:

            if columna not in encabezados:
                raise ValueError(
                    f"Falta la columna obligatoria: {columna}"
                )
        
        # Crear una lista vacía para almacenar los registros
        registros = []

        # Recorrer las filas desde la segunda fila
        for fila in hoja.iter_rows(
            min_row=2,
            values_only=True
        ):

            # Ignorar filas completamente vacías
            if all(valor is None for valor in fila):
                continue

            # Convertir cada fila en un diccionario
            registro = dict(zip(encabezados, fila))

            # Agregar el diccionario a la lista
            registros.append(registro)

        return registros

    finally:
        # Cerrar el archivo Excel
        libro.close()



def preparar_cambios(registros: list[dict]) -> list[dict]:
    """Prepara las rutas originales y las nuevas rutas."""

    # Lista para almacenar los cambios
    cambios = []

    for registro in registros:

        # 1. Obtener el nuevo nombre desde Excel
        nuevo_nombre = registro["Nuevo_nombre"]

        # 2. Ignorar celdas vacías
        if nuevo_nombre is None:
            continue

        # 3. Convertir a string y eliminar espacios
        nuevo_nombre = str(nuevo_nombre).strip()

        if not nuevo_nombre:
            continue

        # 4. Validar caracteres prohibidos
        if re.search(r'[<>:"/\\|?*\x00-\x1f]', nuevo_nombre):
            print(f"Archivo N° {registro['N°']}: nombre inválido.")
            continue

        # 5. Convertir la ruta original en un objeto Path
        ruta_original = Path(registro["Ruta_completa"])

        # 6. Obtener la extensión original
        extension = ruta_original.suffix

        # 7. Evitar duplicar la extensión
        if nuevo_nombre.lower().endswith(extension.lower()):
            nombre_completo = nuevo_nombre
        else:
            nombre_completo = nuevo_nombre + extension

        # 8. Construir la nueva ruta
        ruta_nueva = ruta_original.with_name(nombre_completo)

        # 9. Crear el diccionario del cambio
        cambio = {
            "numero": registro["N°"],
            "ruta_original": ruta_original,
            "ruta_nueva": ruta_nueva
        }

        # 10. Agregar el diccionario a la lista
        cambios.append(cambio)

    return cambios



def validar_cambios(cambios: list[dict]) -> list[dict]:
    """Valida los cambios antes de renombrar los archivos."""

    destinos = set()

    for cambio in cambios:

        original = cambio["ruta_original"]
        nueva = cambio["ruta_nueva"]

        errores = []

        # 1. Validar que el archivo original exista
        if not original.is_file():
            errores.append("El archivo original no existe.")

        # 2. Validar que los nombres sean diferentes
        if original == nueva:
            errores.append("El nombre no ha cambiado.")

        # 3. Validar que el destino no exista
        elif nueva.exists():
            errores.append("El archivo destino ya existe.")

        # 4. Validar caracteres prohibidos en Windows
        if re.search(r'[<>:"/\\|?*\x00-\x1f]', nueva.name):
            errores.append("El nombre contiene caracteres prohibidos.")

        # 5. Validar nombres reservados de Windows
        nombre_base = nueva.name.split(".")[0].upper()

        if re.fullmatch(
            r"CON|PRN|AUX|NUL|COM[1-9]|LPT[1-9]",
            nombre_base
        ):
            errores.append("Nombre reservado por Windows.")

        # 6. Validar longitud de la ruta
        if len(str(nueva.absolute())) >= 260:
            errores.append("La ruta supera el límite preventivo.")

        # 7. Validar destinos duplicados
        destino = str(nueva.absolute()).casefold()

        if destino in destinos:
            errores.append("Destino duplicado en el Excel.")

        destinos.add(destino)

        # 8. Registrar el resultado
        cambio["errores"] = errores

        if errores:
            cambio["estado"] = "ERROR"
        else:
            cambio["estado"] = "VALIDO"

    return cambios


def renombrar_archivos(cambios: list[dict]) -> list[dict]:
    """Ejecuta el renombrado de los archivos válidos."""

    for cambio in cambios:

        # Ignorar archivos que no superaron las validaciones
        if cambio["estado"] != "VALIDO":
            continue

        original = cambio["ruta_original"]
        nueva = cambio["ruta_nueva"]

        try:

            # Comprobar nuevamente que el original exista
            if not original.is_file():
                raise FileNotFoundError(
                    "El archivo original no existe."
                )

            # Evitar sobrescribir archivos existentes
            if nueva.exists() or nueva.is_symlink():
                raise FileExistsError(
                    "El archivo destino ya existe."
                )

            # Ejecutar el cambio de nombre
            original.rename(nueva)

            # Registrar el resultado
            cambio["estado"] = "RENOMBRADO"

            print(f"[OK] {original.name}")
            print(f"  -> {nueva.name}")

        except OSError as error:

            cambio["estado"] = "ERROR"
            cambio["errores"].append(str(error))

            print(f"[ERROR] {original.name}")
            print(f"Motivo: {error}")

    return cambios


def generar_reporte(cambios: list[dict]) -> Path:
    """Genera un reporte Excel con los resultados del renombrado."""

    # 1. Obtener la fecha y hora de ejecución
    fecha = datetime.now()

    # 2. Definir la carpeta de reportes
    carpeta_reportes = (
        Path.home()
        / "Downloads"
        / "Bulk_File_Renamer"
    )

    # 3. Crear la carpeta si no existe
    carpeta_reportes.mkdir(
        parents=True,
        exist_ok=True
    )

    # 4. Generar un nombre único para el reporte
    nombre_reporte = (
        f"Reporte_Renombrado_{fecha:%Y%m%d_%H%M%S_%f}.xlsx"
    )

    ruta_reporte = carpeta_reportes / nombre_reporte

    # 5. Crear un nuevo libro Excel
    libro = Workbook()
    hoja = libro.active
    hoja.title = "Resultados"

    # 6. Definir los encabezados
    encabezados = [
        "N°",
        "Nombre_original",
        "Nombre_nuevo",
        "Ruta_original",
        "Ruta_nueva",
        "Estado",
        "Observaciones",
        "Fecha_ejecucion"
    ]

    hoja.append(encabezados)

    # 7. Agregar los resultados
    for cambio in cambios:

        hoja.append([
            cambio["numero"],
            cambio["ruta_original"].name,
            cambio["ruta_nueva"].name,
            str(cambio["ruta_original"]),
            str(cambio["ruta_nueva"]),
            cambio["estado"],
            " | ".join(cambio["errores"]),
            fecha.strftime("%d/%m/%Y %H:%M:%S")
        ])

    # 8. Configurar la presentación
    hoja.freeze_panes = "B2"
    hoja.auto_filter.ref = hoja.dimensions

    # 9. Guardar el reporte
    libro.save(ruta_reporte)
    libro.close()

    # 10. Retornar la ubicación del reporte
    return ruta_reporte


def main():

    print("=" * 50)
    print("BULK FILE RENAMER")
    print("=" * 50)

    # Seleccionar Excel
    ruta_excel = solicitar_ruta_excel()

    # Leer registros
    registros = leer_excel(ruta_excel)

    # Preparar cambios
    cambios = preparar_cambios(registros)

    # Validar cambios
    cambios = validar_cambios(cambios)

    print(f"\nExcel seleccionado: {ruta_excel.name}")
    print(f"Total de archivos: {len(registros)}")
    print(f"Archivos por renombrar: {len(cambios)}")

    print("\nRESULTADO DE VALIDACIONES")
    print("=" * 50)

    for cambio in cambios:

        print(f"\nArchivo N°: {cambio['numero']}")
        print(f"Actual: {cambio['ruta_original'].name}")
        print(f"Nuevo:  {cambio['ruta_nueva'].name}")
        print(f"Estado: {cambio['estado']}")

        for error in cambio["errores"]:
            print(f"  ERROR: {error}")

        print("-" * 50)

    # Contabilizar resultados
    validos = sum(
        1 for cambio in cambios
        if cambio["estado"] == "VALIDO"
    )

    invalidos = len(cambios) - validos

    print("\nRESUMEN")
    print("=" * 50)
    print(f"Archivos válidos: {validos}")
    print(f"Archivos con errores: {invalidos}")


    # Finalizar si no existen archivos válidos
    if validos == 0:
        print("\nNo existen archivos válidos para renombrar.")

        ruta_reporte = generar_reporte(cambios)

        print(f"Reporte generado: {ruta_reporte}")

        return

    # Solicitar autorización al usuario
    confirmacion = input(
        f"\n¿Desea renombrar los {validos} archivos válidos? (S/N): "
    ).strip().upper()

    if confirmacion != "S":
        print("\nOperación cancelada por el usuario.")
        return

    # Ejecutar el renombrado
    print("\nEJECUTANDO RENOMBRADO")
    print("=" * 50)

    cambios = renombrar_archivos(cambios)

    # Contabilizar los resultados finales
    renombrados = sum(
        1 for cambio in cambios
        if cambio["estado"] == "RENOMBRADO"
    )

    errores = sum(
        1 for cambio in cambios
        if cambio["estado"] == "ERROR"
    )

    print("\nRESULTADO FINAL")
    print("=" * 50)

    print(f"Archivos procesados: {len(cambios)}")
    print(f"Archivos renombrados: {renombrados}")
    print(f"Archivos con errores: {errores}")

    # Generar reporte Excel
    ruta_reporte = generar_reporte(cambios)

    print("\nREPORTE GENERADO")
    print("=" * 50)
    print(f"Ubicación: {ruta_reporte}")

if __name__ == "__main__":
    main()
