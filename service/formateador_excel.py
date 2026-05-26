from pathlib import Path
from openpyxl import Workbook 
from formats.formato_presupuestos import eliminar_encabezado, formato_celdas_pesos, agrandar_columnas, combinar_celdas_y_negrita, alinear_datos, filtrar_cuentas
import csv

def procesar_carpeta(carpeta):

    print("----------------recorda que el procesdo puede tardar entre 3-5 minutos-----------------------")

    carpeta_entrada = Path(carpeta)
    carpeta_salida = Path("./data/output")
    carpeta_salida.mkdir(exist_ok=True)

    for archivo in carpeta_entrada.glob("*.csv"):

        wb = Workbook()
        ws = wb.active

        with open(archivo, encoding="latin1") as f:
            
            lector = csv.reader(f, delimiter=";")

            for fila in lector:
                ws.append(fila)

            #formatos ejecutandose 
            eliminar_encabezado(ws)
            formato_celdas_pesos(ws)
            agrandar_columnas(ws)
            combinar_celdas_y_negrita(ws)
            alinear_datos(ws)
            filtrar_cuentas(ws)

            destino = carpeta_salida / f"{archivo.stem}.xlsx"

            wb.save(destino)

        print(archivo)
        print ("formateador_excel ejecutado")

       

        