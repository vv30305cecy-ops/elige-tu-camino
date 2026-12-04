from flask import Flask, render_template, jsonify
from openpyxl import Workbook, load_workbook
from datetime import datetime
from flask import Flask, render_template, request
import pandas as pd
import os


app = Flask(__name__)

ARCHIVO_EXCEL = "visitas.xlsx"


def registrar_visita():
    #  Se crea el archivo. 
    if not os.path.exists(ARCHIVO_EXCEL):
        libro = Workbook()
        hoja = libro.active
        hoja.title = "Visitas"
        
        hoja.append([
            "Número de visita",
            "Fecha",
            "Hora"
        ])

        libro.save(ARCHIVO_EXCEL)

    # Abre el excel
    libro = load_workbook(ARCHIVO_EXCEL)
    hoja = libro["Visitas"]

    # Registra el numero de visita
    numero_visita = hoja.max_row

    # obtiene la fecha y hora actuales
    ahora = datetime.now()    
    fecha = ahora.strftime("%d/%m/%Y")
    hora = ahora.strftime("%H:%M:%S")

    # registra la visita
    hoja.append([
        numero_visita,
        fecha,
        hora
    ])

    libro.save(ARCHIVO_EXCEL)

    return numero_visita


@app.route("/")
def index():
    # Registra una visita cada vez que se abre el index
    total_visitas = registrar_visita()

    return render_template(
        "index.html",
        total_visitas=total_visitas
    )


@app.route("/contador")
def contador():
    # Obtiene el total
    if not os.path.exists(ARCHIVO_EXCEL):
        total = 0
    else:
        libro = load_workbook(ARCHIVO_EXCEL)
        hoja = libro["Visitas"]

        # a el excel, restamos la columna de los encabezados
        total = hoja.max_row - 1

    return jsonify({
        "visitas": total
    })

@app.route("/informacion")
def inicio1():
    return render_template("informacion.html")

@app.route("/prevencion")
def inicio2():
    return render_template("prevencion.html")
@app.route("/ayuda")
def inicio3():
    return render_template("ayuda.html")

@app.route("/mensaje")
def inicio4():
    return render_template("mensaje.html")
    

if __name__=="__main__":
    app.run (debug=True)