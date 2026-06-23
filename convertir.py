from pathlib import Path
from openpyxl import Workbook
from tqdm import tqdm

# ==================================================
# CONFIGURACION
# ==================================================

CARPETA_ENTRADA = Path("txts")
ARCHIVO_SALIDA = "convertidos/consolidado.xlsx"
ENCODING = "latin-1"

# Limite oficial de Excel
MAX_FILAS_POR_HOJA = 1_048_576

# ==================================================
# VARIABLES GLOBALES
# ==================================================

wb = Workbook(write_only=True)

encabezados = None
hoja_actual = None
numero_hoja = 1
filas_en_hoja = 0

total_registros = 0
archivos_procesados = 0
archivos_omitidos = 0

# ==================================================
# FUNCIONES
# ==================================================

def crear_nueva_hoja():
    """
    Crea una nueva hoja y escribe los encabezados.
    """
    global hoja_actual
    global numero_hoja
    global filas_en_hoja

    hoja_actual = wb.create_sheet(f"Datos_{numero_hoja}")
    numero_hoja += 1

    hoja_actual.append(encabezados)

    # Contamos el encabezado
    filas_en_hoja = 1

    print(f"\nCreando hoja: {hoja_actual.title}")


# ==================================================
# INICIO
# ==================================================

archivos_txt = sorted(CARPETA_ENTRADA.glob("*.txt"))

if not archivos_txt:
    print("No se encontraron archivos TXT.")
    exit()

print(f"Archivos encontrados: {len(archivos_txt)}")

# ==================================================
# PROCESAMIENTO
# ==================================================

for archivo in tqdm(archivos_txt, desc="Procesando TXT"):

    try:

        with open(archivo, "r", encoding=ENCODING) as f:

            # Leer encabezado
            encabezado_archivo = f.readline().strip()

            if not encabezado_archivo:
                print(f"\nArchivo vacío: {archivo.name}")
                archivos_omitidos += 1
                continue

            encabezados_actuales = encabezado_archivo.split("|")

            # Primer archivo
            if encabezados is None:
                encabezados = encabezados_actuales
                crear_nueva_hoja()

            # Validar encabezados
            elif encabezados_actuales != encabezados:
                print(
                    f"\nEncabezados distintos detectados en: {archivo.name}"
                )
                archivos_omitidos += 1
                continue

            # Leer registros
            for linea in f:

                linea = linea.strip()

                if not linea:
                    continue

                # Si alcanzamos el límite de Excel,
                # crear nueva hoja
                if filas_en_hoja >= MAX_FILAS_POR_HOJA:
                    crear_nueva_hoja()

                fila = linea.split("|")

                hoja_actual.append(fila)

                filas_en_hoja += 1
                total_registros += 1

            archivos_procesados += 1

    except Exception as e:
        print(f"\nError procesando {archivo.name}: {e}")
        archivos_omitidos += 1

# ==================================================
# GUARDAR
# ==================================================

print("\nGuardando Excel...")
wb.save(ARCHIVO_SALIDA)

# ==================================================
# RESUMEN
# ==================================================

print("\n========================================")
print("PROCESO FINALIZADO")
print("========================================")
print(f"Archivo generado: {ARCHIVO_SALIDA}")
print(f"Archivos procesados: {archivos_procesados}")
print(f"Archivos omitidos: {archivos_omitidos}")
print(f"Registros consolidados: {total_registros}")
print(f"Hojas generadas: {numero_hoja - 1}")
print("========================================")