import requests
from bs4 import BeautifulSoup
from datetime import datetime
import openpyxl
import os
from openpyxl.styles import PatternFill

url = "https://books.toscrape.com"
respuesta = requests.get(url)

soup = BeautifulSoup(respuesta.text, "html.parser")

libros = soup.find_all("article", class_="product_pod")
# Guardar en Excel
if os.path.exists("historial_precios.xlsx"):
    wb = openpyxl.load_workbook("historial_precios.xlsx")
    hoja = wb.active
else:
    wb = openpyxl.Workbook()
    hoja = wb.active
    hoja.title = "Historial"
    hoja.append(["Fecha", "Titulo", "Precio"])

def obtener_precios_anterior(titulo):
    precio_anterior = None
    for fila in hoja.iter_rows(min_row=2, values_only=True):
        if fila[1] == titulo:
            precio_anterior = fila[2]
    return precio_anterior

# Datos
for libro in libros:
    titulo = libro.h3.a["title"]
    precio = libro.find("p", class_="price_color").text.encode("latin-1").decode("utf-8")
    precio = precio.replace("£", "")
    precio = float(precio)
    precio_anterior = obtener_precios_anterior(titulo)
    if precio_anterior is not None:
        cambio = ((precio - precio_anterior) / precio_anterior) * 100
        print(f"{titulo}: {cambio:.2f}%")
    fecha = datetime.now().strftime("%Y-%m-%d %H:%M")
    hoja.append([fecha, titulo, precio])
    print(titulo, "_", precio)

if "Reporte" in wb.sheetnames:
    del wb["Reporte"]

hoja_reporte = wb.create_sheet("Reporte")
hoja_reporte.append(["Titulo", "Precio Anterior", "Precio Actual", "Cambio %"])

titulos_vistos = set()

for fila in hoja.iter_rows(min_row=2, values_only=True):
    titulo = fila[1]
    
    if titulo in titulos_vistos:
        continue
    
    precio_actual = fila[2]
    precio_anterior = obtener_precios_anterior(titulo)
    if precio_anterior is not None:
        cambio = ((precio_actual - precio_anterior) / precio_anterior) * 100
        hoja_reporte.append([titulo, precio_anterior, precio_actual, cambio])
        if cambio > 0:
            for cell in hoja_reporte[hoja_reporte.max_row]:
                cell.fill = PatternFill(start_color="FF0000", end_color="FF0000", fill_type="solid")
        elif cambio < 0:
            for cell in hoja_reporte[hoja_reporte.max_row]:
                cell.fill = PatternFill(start_color="00FF00", end_color="00FF00", fill_type="solid")
        else:
            for cell in hoja_reporte[hoja_reporte.max_row]:
                cell.fill = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
    else:
        hoja_reporte.append([titulo, "N/A", precio_actual, "N/A"])
    
    titulos_vistos.add(titulo)

wb.save("historial_precios.xlsx")
print("Archivo guardado correctamente.")





    