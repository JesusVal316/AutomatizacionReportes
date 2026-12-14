import sqlite3
import string

import pandas as pd
from openpyxl import load_workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Font
from openpyxl.utils.dataframe import dataframe_to_rows

BASE_DE_DATOS = "ventas.db"                           # NUEVO


def guardar_en_sql(datos):                            # NUEVO
    """Guarda las ventas del Excel en una tabla de SQLite."""
    conexion = sqlite3.connect(BASE_DE_DATOS)
    datos.to_sql("ventas", conexion, if_exists="replace", index=False)
    conexion.close()


def consultar_sql():                                  # NUEVO
    """Consulta SQL: resumen de ventas por línea de producto."""
    consulta = """
        SELECT "Product line"        AS linea_producto,
               COUNT(*)              AS num_ventas,
               ROUND(SUM(Total), 2)  AS total_ventas,
               ROUND(AVG(Total), 2)  AS ticket_promedio
        FROM ventas
        GROUP BY "Product line"
        ORDER BY total_ventas DESC
    """
    conexion = sqlite3.connect(BASE_DE_DATOS)
    resultado = pd.read_sql_query(consulta, conexion)
    conexion.close()
    print(resultado)
    return resultado


def automatizar_excel(nombre_archivo, referencia):
    archivo_excel = pd.read_excel(referencia)

    # NUEVO: guardar los datos en SQL y consultarlos
    guardar_en_sql(archivo_excel)
    resumen_sql = consultar_sql()

    tabla_pivote = archivo_excel.pivot_table(index="Gender", columns="Product line",
                                             values="Total", aggfunc="sum").round(0)

    mes = nombre_archivo.split(".")[0]                # "Enero"
    anio = nombre_archivo.split(".")[1]               # "2022"
    archivo_reporte = f"reporte_{mes}_{anio}.xlsx"

    tabla_pivote.to_excel(archivo_reporte, startrow=4, sheet_name="Reporte")

    wb = load_workbook(archivo_reporte)
    pestaña = wb["Reporte"]

    min_col = wb.active.min_column
    max_col = wb.active.max_column
    min_fila = wb.active.min_row
    max_fila = wb.active.max_row

    # Gráfico
    barchart = BarChart()
    data = Reference(pestaña, min_col=min_col + 1, max_col=max_col,
                     min_row=min_fila, max_row=max_fila)
    categorias = Reference(pestaña, min_col=min_col, max_col=min_col,
                           min_row=min_fila + 1, max_row=max_fila)
    barchart.add_data(data, titles_from_data=True)
    barchart.set_categories(categorias)
    pestaña.add_chart(barchart, "B12")
    barchart.style = 2
    barchart.title = "Ventas por género y línea de producto"

    # Fila de totales
    abecedario_excel = string.ascii_uppercase[0:max_col]
    for letra in abecedario_excel:
        if letra != "A":
            pestaña[f"{letra}{max_fila + 1}"] = f"=SUM({letra}{min_fila + 1}:{letra}{max_fila})"
            pestaña[f"{letra}{max_fila + 1}"].style = "Currency"
    pestaña[f"A{max_fila + 1}"] = "Total"

    # Títulos
    pestaña["A1"] = "Reporte de ventas"
    pestaña["A2"] = mes
    pestaña["A1"].font = Font("Arial", bold=True, size=20)
    pestaña["A2"].font = Font("Arial", bold=True, size=18)

    # NUEVO: hoja con el resultado de la consulta SQL
    hoja_sql = wb.create_sheet("Consulta SQL")
    for fila in dataframe_to_rows(resumen_sql, index=False, header=True):
        hoja_sql.append(fila)
    for celda in hoja_sql[1]:
        celda.font = Font(bold=True)

    wb.save(archivo_reporte)


automatizar_excel("Enero.2022", "supermarket_sales.xlsx")