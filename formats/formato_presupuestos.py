from openpyxl.styles import Font, Alignment
from openpyxl.utils import get_column_letter

def eliminar_encabezado(ws):
    ws.delete_rows(1,17)

    
def formato_celdas_pesos(ws): 

    for col in ["C","D","E","F","G","H"]:
        for fila in range(1, ws.max_row + 1):
            celda = ws[f"{col}{fila}"]
            try:
                valor = str(celda.value).replace(",", ".")
                celda.value = float(valor)
                celda.number_format = '$ #,##0.00'
            except:
                pass
    

def agrandar_columnas(ws):
    
    for columna in ws.columns:
        largo_maximo = 0
        letra_columna = get_column_letter(columna[0].column)
        for celda in columna:
            if celda.value:
                largo = len(str(celda.value))
                if largo > largo_maximo:
                    largo_maximo = largo
        ws.column_dimensions[letra_columna].width = largo_maximo + 5
    
    


def combinar_celdas_y_negrita(ws):
    ws.merge_cells("C1:D1")
    ws.merge_cells("E1:F1")
    ws.merge_cells("G1:H1")

    negrita = Font(bold=True)

    for fila in [1,2]:

        for celda in ws[fila]:
            celda.font = negrita

    
def alinear_datos(ws):
    for fila in ws.iter_rows():

        for celda in fila:

            celda.alignment = Alignment(
                horizontal="center",
                vertical="center"
            )

def filtrar_cuentas(ws):

    for fila in range(ws.max_row,2,-1):

        cuenta = str(ws[f"A{fila}"].value).strip()
        descripcion = str(ws[f"B{fila}"].value).strip().upper() #transforma cualquier forma que este escrita "total :" en "TOTAL"

        if "TOTAL" in descripcion:
            ws.delete_rows(fila)
            continue

        try:
            grupo = tuple(map(int, cuenta.split(".")[:4]))

            if not (
                (1,2,4,4) <= grupo <= (1,2,5,1)
            ):
                ws.delete_rows(fila)

        except:
            pass


