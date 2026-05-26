from pathlib import Path
from openpyxl import load_workbook
from openpyxl.styles import Alignment


def consolidar_archivos():

    plantilla = load_workbook(
        "./templates/plantilla - Para armado final según reporte de bienes.xlsx",
        keep_vba=False
    )

    ws_destino = plantilla["Saldos SyS por Serv Cble"]

    fila_destino = 3


    for archivo in Path("./data/output").glob("*.xlsx"):

        if archivo.name == "plantilla - Para armado final según reporte de bienes.xlsx":
            continue

        codigo = archivo.stem.split("_")[0]


        wb_origen = load_workbook(archivo)
        ws_origen = wb_origen.active


        for fila in range(3, ws_origen.max_row + 1):

            if not ws_origen[f"A{fila}"].value:
                continue


            celda = ws_destino[f"A{fila_destino}"]

            celda.value = str(codigo)
            celda.number_format = "@"
            celda.alignment = Alignment(horizontal="center")


            for col in range(1,9):
                ws_destino.cell(
                    row=fila_destino,
                    column=col+1
                ).value = ws_origen.cell(
                    row=fila,
                    column=col
                ).value

            fila_destino +=1


    plantilla.save(
        "./data/output/plantilla - Para armado final según reporte de bienes.xlsx"
    )

    print("pegado en plantilla Saldos SyS por Serv Cble OK")
