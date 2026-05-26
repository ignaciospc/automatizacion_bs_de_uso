from openpyxl import Workbook, load_workbook


def crear_base_altas():

    wb_origen = load_workbook(
        "./data/input/Planilla_de_control/Planilla control de saldos.xlsx"
    )

    ws_origen = wb_origen["Altas"]


    wb_destino = Workbook()
    ws_destino = wb_destino.active
    ws_destino.title = "Base_Altas"


    ws_destino.append([
        "Servicio",
        "Cuenta",
        "Debe"
    ])


    cuentas_validas = {
        "124100001",
        "124100002",
        "124100003",
        "124100004"
    }


    servicio_actual = None


    for fila in range(1, ws_origen.max_row + 1):

        valor_a = ws_origen[f"A{fila}"].value
        valor_c = ws_origen[f"C{fila}"].value


        if str(valor_a).strip().upper() == "SERV CTBLE":

            servicio_actual = valor_c
            continue


        cuenta = str(valor_a).strip()


        if cuenta in cuentas_validas:

            importe = ws_origen[f"B{fila}"].value

            ws_destino.append([
                servicio_actual,
                cuenta,
                importe
            ])


    wb_destino.save(
        "./data/output/Base_Altas.xlsx"
    )

    print("Base_Altas.xlsx creado correctamente")






'''

def crear_base_altas():

    wb = load_workbook(
        "./data/input/Planilla_de_control/Planilla control de saldos.xlsx"
    )

    ws_origen = wb["Altas"]

    if "Base_Altas" in wb.sheetnames:
        del wb["Base_Altas"]

    ws_destino = wb.create_sheet("Base_Altas")

    ws_destino.append([
        "Servicio",
        "Cuenta",
        "Debe"
    ])

    cuentas_validas = {
        "124100001",
        "124100002",
        "124100003",
        "124100004"
    }

    servicio_actual = None

    for fila in range(1, ws_origen.max_row + 1):

        valor_a = ws_origen[f"A{fila}"].value
        valor_c = ws_origen[f"C{fila}"].value

        # Detectar SERV CTBLE
        if str(valor_a).strip().upper() == "SERV CTBLE":
            servicio_actual = valor_c
            continue

        cuenta = str(valor_a).strip()

        if cuenta in cuentas_validas:

            importe = ws_origen[f"B{fila}"].value

            ws_destino.append([
                servicio_actual,
                cuenta,
                importe
            ])

    wb.save(
        "./data/input/Planilla_de_control/Planilla control de saldos.xlsx"
    )

    print("Base_Altas creada correctamente")

from openpyxl import Workbook, load_workbook


def crear_base_altas():

    wb_origen = load_workbook(
        "./data/input/Planilla_de_control/Planilla control de saldos.xlsx"
    )

    ws_origen = wb_origen["Altas"]


    wb_destino = Workbook()
    ws_destino = wb_destino.active
    ws_destino.title = "Base_Altas"


    ws_destino.append([
        "Servicio",
        "Cuenta",
        "Debe"
    ])


    cuentas_validas = {
        "124100001",
        "124100002",
        "124100003",
        "124100004"
    }


    servicio_actual = None


    for fila in range(1, ws_origen.max_row + 1):

        valor_a = ws_origen[f"A{fila}"].value
        valor_c = ws_origen[f"C{fila}"].value


        if str(valor_a).strip().upper() == "SERV CTBLE":

            servicio_actual = valor_c
            continue


        cuenta = str(valor_a).strip()


        if cuenta in cuentas_validas:

            importe = ws_origen[f"B{fila}"].value

            ws_destino.append([
                servicio_actual,
                cuenta,
                importe
            ])


    wb_destino.save(
        "./data/output/Base_Altas.xlsx"
    )

    print("Base_Altas.xlsx creado correctamente")

    '''