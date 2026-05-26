from pathlib import Path
from service.formateador_excel import procesar_carpeta
from service.consolidar_plantilla import consolidar_archivos
from service.distribucion_por_cuenta import distribucion
from service.plantilla_control import plantilla_control
from service.base_altas import crear_base_altas


ruta = Path("./data/input/SyS")

procesar_carpeta(ruta) #da un formato a los csv bajados de SIGAF y guarda cada SyS con las cuentas que vamos a utilzar

consolidar_archivos() #pega en la hoja principal "Saldos SyS por Serv Cble" los datos de los distintos CSV de los SyS

distribucion() #se distribuye lo de la hoja principal "Saldos SyS por Serv Cble" en las hojas de web, no web y depreciaciones.

crear_base_altas() #crea una hoja en la planilla de control de saldos para completar con las altas correspondientes, porque el archvio base viene con formato de asientos

plantilla_control() #trabaja con la plantilla de control y pega la info las hojas correspondientes.


