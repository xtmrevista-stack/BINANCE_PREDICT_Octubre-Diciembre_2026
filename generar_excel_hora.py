"""Genera el Excel de la hora anterior completa (12 rondas de 5 minutos)
con precios verdaderos de Binance Spot BTC/USDT y lo envia por correo.
Se ejecuta cada hora en GitHub Actions. Sin clave de Binance: datos publicos.
El correo usa dos secretos de GitHub: CORREO_USUARIO y CORREO_CLAVE_APP.
"""
import json, os, smtplib, urllib.request
from datetime import datetime, timedelta
from email.message import EmailMessage
from zoneinfo import ZoneInfo
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

TZ = ZoneInfo("America/Mexico_City")
ahora = datetime.now(TZ)
fin = ahora.replace(minute=0, second=0, microsecond=0)
inicio = fin - timedelta(hours=1)
ini_ms, fin_ms = int(inicio.timestamp()*1000), int(fin.timestamp()*1000)
url = ("https://data-api.binance.vision/api/v3/klines?symbol=BTCUSDT"
       f"&interval=5m&startTime={ini_ms}&endTime={fin_ms-1}&limit=12")
with urllib.request.urlopen(url, timeout=30) as r:
    velas = json.load(r)
assert len(velas) == 12, f"Se esperaban 12 rondas, llegaron {len(velas)}"

wb = Workbook(); ws = wb.active
ws.title = "Resultados por hora"
titulo = f"BTC Predict - resultados {inicio:%Y-%m-%d %H:%M} a {fin:%H:%M} CDMX"
ws.append([titulo]); ws["A1"].font = Font(bold=True, size=14)
ws.append(["N","Fecha","Hora inicio","Hora fin","Precio entrada","Precio salida",
           "Diferencia USDT","Variacion %","Resultado","Maximo","Minimo","Volumen BTC","Fuente"])
for c in ws[2]:
    c.font = Font(bold=True, color="FFFFFF")
    c.fill = PatternFill("solid", fgColor="1E2329")
subio = bajo = 0
for i, v in enumerate(velas, 1):
    e, s = float(v[1]), float(v[4]); dif = s - e
    res = "SUBIO" if dif > 0 else "BAJO" if dif < 0 else "IGUAL"
    subio += res == "SUBIO"; bajo += res == "BAJO"
    t0 = datetime.fromtimestamp(v[0]/1000, TZ); t1 = t0 + timedelta(minutes=5)
    ws.append([i, f"{t0:%Y-%m-%d}", f"{t0:%H:%M}", f"{t1:%H:%M}", e, s, dif,
               dif/e*100, res, float(v[2]), float(v[3]), float(v[5]),
               "Binance Spot BTCUSDT 5m"])
    fila = ws.max_row
    color = "0A9D6C" if res == "SUBIO" else "E5484D" if res == "BAJO" else "666666"
    for col in (7, 8, 9):
        ws.cell(row=fila, column=col).font = Font(bold=True, color=color)
primera, ultima = float(velas[0][1]), float(velas[-1][4])
ws.append([]); ws.append([f"Resumen: {subio} SUBIO, {bajo} BAJO, de 12 rondas. "
    f"De {primera:,.2f} a {ultima:,.2f} USDT, neto {ultima-primera:+,.2f} USDT."])
for col, ancho in zip("ABCDEFGHIJKLM", [5,12,12,10,15,15,15,12,11,13,13,13,24]):
    ws.column_dimensions[col].width = ancho
nombre = f"BTC_Predict_{inicio:%Y-%m-%d_%H}00-{fin:%H}00.xlsx"
wb.save(nombre); print("Excel creado:", nombre)

usuario, clave = os.environ.get("CORREO_USUARIO"), os.environ.get("CORREO_CLAVE_APP")
if usuario and clave:
    msg = EmailMessage()
    msg["From"], msg["To"] = usuario, "xtm.revista@gmail.com"
    msg["Subject"] = f"BTC Predict - resultados {inicio:%Y-%m-%d %H:%M} a {fin:%H:%M} CDMX, 12 rondas"
    msg.set_content(f"Te envio los resultados de la hora {inicio:%H:%M} a {fin:%H:%M} CDMX.\n"
                    f"{subio} SUBIO, {bajo} BAJO, de 12 rondas de 5 minutos.\n"
                    f"De {primera:,.2f} a {ultima:,.2f} USDT, neto {ultima-primera:+,.2f} USDT.\n"
                    "Precios verdaderos de Binance Spot BTC/USDT, entrada = apertura, salida = cierre.")
    with open(nombre, "rb") as f:
        msg.add_attachment(f.read(), maintype="application",
            subtype="vnd.openxmlformats-officedocument.spreadsheetml.sheet", filename=nombre)
    with smtplib.SMTP_SSL("smtp.gmail.com", 465) as smtp:
        smtp.login(usuario, clave); smtp.send_message(msg)
    print("Correo enviado a xtm.revista@gmail.com")
else:
    print("Sin secretos de correo: solo se genero el Excel (prueba local).")
