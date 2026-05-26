from openpyxl import load_workbook
from tqdm import tqdm

def distribucion():

    wb = load_workbook(
        "./data/output/plantilla - Para armado final según reporte de bienes.xlsx"
    )

    origen = wb["Saldos SyS por Serv Cble"]

    hoja_web = wb["Saldos SyS web"]
    hoja_dep = wb["Saldos SyS Depreciaciones"]
    hoja_no_web = wb["Saldos SyS no web"]


    fila_web = 3
    fila_dep = 3
    fila_no_web = 3


    for fila in tqdm( range(3, origen.max_row+1),desc="Distribuyendo"):

        cuenta = str(origen[f"B{fila}"].value)


        if cuenta.startswith("1.2.4.10"):

            destino = hoja_web
            fila_destino = fila_web
            fila_web +=1


        elif cuenta.startswith("1.2.5.01"):

            destino = hoja_dep
            fila_destino = fila_dep
            fila_dep +=1


        else:

            destino = hoja_no_web
            fila_destino = fila_no_web
            fila_no_web +=1


        for col in range(1,10):
            destino.cell(
                row=fila_destino,
                column=col
            ).value = origen.cell(
                row=fila,
                column=col
            ).value


        wb.save(
        "./data/output/plantilla - Para armado final según reporte de bienes.xlsx"


    )
    print("""
╔══════════════════════════════════════╗
║          PROCESO FINALIZADO          ║
╠══════════════════════════════════════╣
║        ✔ Carga completada            ║
║        ✔ Archivos procesados         ║
║        ✔ Consolidación OK            ║
╚══════════════════════════════════════╝

      🎉 Todo listo para usar 🎉
""")      

