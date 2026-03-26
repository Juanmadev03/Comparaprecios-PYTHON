import requests
from bs4 import BeautifulSoup
from openpyxl import Workbook

producto = input("Busque un producto: ").replace(" ", "+")

headers = {
    "User-Agent": "Mozilla/5.0"
}

resultados = []

# AMAZON (simple)
url = f"https://www.amazon.es/s?k={producto}"
r = requests.get(url, headers=headers)
soup = BeautifulSoup(r.text, "html.parser")

try:
    nombre = soup.select_one("h2 span").text
    precio = soup.select_one(".a-price-whole").text
    resultados.append(["Amazon", nombre, precio + "€"])
except:
    pass

# PCComponentes
url = f"https://www.pccomponentes.com/search/?query={producto}"
r = requests.get(url, headers=headers)
soup = BeautifulSoup(r.text, "html.parser")

try:
    nombre = soup.select_one("h3").text
    precio = soup.select_one(".price").text
    resultados.append(["PcComponentes", nombre, precio])
except:
    pass

# Mostrar resultados
for tienda, nombre, precio in resultados:
    print(tienda, "|", precio)
    print(nombre)
    print()

# Excel
wb = Workbook()
ws = wb.active
ws.append(["Tienda", "Producto", "Precio"])

for r in resultados:
    ws.append(r)

wb.save("precios.xlsx")

print("Excel creado: precios.xlsx")