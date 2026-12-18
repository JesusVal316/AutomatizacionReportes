import sqlite3
from contextlib import closing

import pandas as pd
from openpyxl import load_workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter
from openpyxl.utils.dataframe import dataframe_to_rows

BASE_DE_DATOS = "ventas.db"
FORMATO_MONEDA = '"$"#,##0'  
MESES = {
    "enero": 1, "febrero": 2, "marzo": 3, "abril": 4, "mayo": 5, "junio": 6,
    "julio": 7, "agosto": 8, "septiembre": 9, "octubre": 10, "noviembre": 11, "diciembre": 12,
}


def leer_periodo(periodo: str) -> tuple[str, int, int]:
    nombre_mes, anio = periodo.split(".")
    numero_mes = MESES.get(nombre_mes.lower())
    if numero_mes is None:
        raise ValueError(f"Mes no válido: {nombre_mes}")
    return nombre_mes.capitalize(), numero_mes, int(anio)


def filtrar_mes(ventas: pd.DataFrame, numero_mes: int, anio: int) -> pd.DataFrame:
    fechas = pd.to_datetime(ventas["Date"])
    ventas_mes = ventas[(fechas.dt.month == numero_mes) & (fechas.dt.year == anio)]
    if ventas_mes.empty:
        disponibles = ", ".join(sorted(fechas.dt.strftime("%Y-%m").unique()))
        raise ValueError(f"No hay ventas de {anio}-{numero_mes:02d}. El archivo trae: {disponibles}")
    return ventas_mes


def guardar_en_sql(ventas_mes: pd.DataFrame, clave_periodo: str) -> None:
    ventas_mes = ventas_mes.assign(periodo=clave_periodo)
    with closing(sqlite3.connect(BASE_DE_DATOS)) as conexion:
        existe = conexion.execute(
            "SELECT 1 FROM sqlite_master WHERE type = 'table' AND name = 'ventas_mensuales'"
        ).fetchone()
        if existe:
            conexion.execute("DELETE FROM ventas_mensuales WHERE periodo = ?", (clave_periodo,))
        ventas_mes.to_sql("ventas_mensuales", conexion, if_exists="append", index=False)
        conexion.commit()


def consultar_sql(clave_periodo: str) -> pd.DataFrame:
    consulta = """
        SELECT "Payment"        AS metodo_pago,
               COUNT(*)              AS num_ventas,
               ROUND(SUM(Total), 2)  AS total_ventas,
               ROUND(AVG(Total), 2)  AS ticket_promedio
        FROM ventas_mensuales
        WHERE periodo = ?
        GROUP BY "Payment"
        ORDER BY total_ventas DESC
    """
    with closing(sqlite3.connect(BASE_DE_DATOS)) as conexion:
        resultado = pd.read_sql_query(consulta, conexion, params=(clave_periodo,))
    print(resultado)
    return resultado


def automatizar_excel(periodo: str, archivo_ventas: str) -> str:
    """Crea reporte_<Mes>_<Año>.xlsx y regresa el nombre del archivo."""
    nombre_mes, numero_mes, anio = leer_periodo(periodo)
    clave_periodo = f"{anio}-{numero_mes:02d}"

    ventas = pd.read_excel(archivo_ventas)
    ventas_mes = filtrar_mes(ventas, numero_mes, anio)

    guardar_en_sql(ventas_mes, clave_periodo)
    resumen_sql = consultar_sql(clave_periodo)

    tabla_pivote = ventas_mes.pivot_table(index="Gender", columns="Product line",
                                          values="Total", aggfunc="sum").round(0)

    archivo_reporte = f"reporte_{nombre_mes}_{anio}.xlsx"
    tabla_pivote.to_excel(archivo_reporte, startrow=4, sheet_name="Reporte")

    wb = load_workbook(archivo_reporte)
    hoja = wb["Reporte"]
    min_col, max_col = hoja.min_column, hoja.max_column
    min_fila, max_fila = hoja.min_row, hoja.max_row

    # Gráfico de barras
    grafico = BarChart()
    datos = Reference(hoja, min_col=min_col + 1, max_col=max_col,
                      min_row=min_fila, max_row=max_fila)
    categorias = Reference(hoja, min_col=min_col, max_col=min_col,
                           min_row=min_fila + 1, max_row=max_fila)
    grafico.add_data(datos, titles_from_data=True)
    grafico.set_categories(categorias)
    grafico.title = "Ventas por género y línea de producto"
    grafico.style = 2
    grafico.x_axis.delete = False 
    grafico.y_axis.delete = False
    hoja.add_chart(grafico, f"B{max_fila + 4}") 

    # Darle Formato a la tabla
    hoja.column_dimensions["A"].width = 12
    for columna in range(min_col + 1, max_col + 1):
        letra = get_column_letter(columna)  
        encabezado = hoja[f"{letra}{min_fila}"].value
        hoja.column_dimensions[letra].width = max(12, len(str(encabezado)) + 2)
        for fila in range(min_fila + 1, max_fila + 1):
            hoja[f"{letra}{fila}"].number_format = FORMATO_MONEDA
        total = hoja[f"{letra}{max_fila + 1}"]
        total.value = f"=SUM({letra}{min_fila + 1}:{letra}{max_fila})"
        total.number_format = FORMATO_MONEDA
        total.font = Font(bold=True)
    hoja[f"A{max_fila + 1}"] = "Total"
    hoja[f"A{max_fila + 1}"].font = Font(bold=True)

    # Títulos
    hoja["A1"] = "Reporte de ventas"
    hoja["A2"] = f"{nombre_mes} {anio}"
    hoja["A1"].font = Font("Arial", bold=True, size=20)
    hoja["A2"].font = Font("Arial", bold=True, size=18)

    # Resultado de la consulta SQL
    hoja_sql = wb.create_sheet("Consulta SQL")
    for fila in dataframe_to_rows(resumen_sql, index=False, header=True):
        hoja_sql.append(fila)
    for celda in hoja_sql[1]:
        celda.font = Font(bold=True)

    wb.save(archivo_reporte)
    print(f"Reporte creado: {archivo_reporte}")
    return archivo_reporte


if __name__ == "__main__":
    automatizar_excel("enero.2019", "supermarket_sales.xlsx")