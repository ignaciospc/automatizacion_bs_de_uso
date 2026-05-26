from openpyxl import load_workbook


def plantilla_control():

    wb_control = load_workbook(
        "./data/input/Planilla_de_control/Planilla control de saldos.xlsx"
    )

    wb_base_altas = load_workbook(
        "./data/output/Base_Altas.xlsx"
    )

    wb_plantilla = load_workbook(
        "./data/output/plantilla - Para armado final según reporte de bienes.xlsx"
    )

     # ===== ALTAS =====

    ws_origen = wb_base_altas["Base_Altas"]
    ws_destino = wb_plantilla["Altas"]

    if ws_destino.max_row > 1:
        ws_destino.delete_rows(2, ws_destino.max_row)

    fila_destino = 2

    for fila in range(2, ws_origen.max_row + 1):

        servicio = ws_origen[f"A{fila}"].value
        cuenta = ws_origen[f"B{fila}"].value
        debe = ws_origen[f"C{fila}"].value

        ws_destino[f"A{fila_destino}"] = servicio
        ws_destino[f"B{fila_destino}"] = cuenta
        ws_destino[f"C{fila_destino}"] = debe

        fila_destino += 1   

    # ===== OTRAS HOJAS =====
   

    hojas = [
        "Bajas",
        "Altas por transferencia",
        "Bajas por transferencia",
        "Depreciaciones"
    ]

    for nombre_hoja in hojas:

        print(f"Copiando hoja: {nombre_hoja}")

        ws_origen = wb_control[nombre_hoja]
        ws_destino = wb_plantilla[nombre_hoja]

        # Limpiar datos existentes
        if ws_destino.max_row > 1:
            ws_destino.delete_rows(2, ws_destino.max_row)

        fila_destino = 2

        for fila in range(2, ws_origen.max_row + 1):

            cuenta = ws_origen[f"B{fila}"].value

            # Ignorar filas sin cuenta
            if cuenta is None:
                continue

            cuenta = str(cuenta).strip()

            # Ignorar filas que no sean cuentas
            if not cuenta.isdigit():
                continue

            # Copiar columnas A:H
            for col in range(1, 9):

                ws_destino.cell(
                    row=fila_destino,
                    column=col
                ).value = ws_origen.cell(
                    row=fila,
                    column=col
                ).value

            fila_destino += 1

    wb_plantilla.save(
        "./data/output/plantilla - Para armado final según reporte de bienes.xlsx"
    )

    print("Planilla de control copiada correctamente")