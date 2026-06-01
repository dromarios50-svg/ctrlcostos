import win32com.client 
import time 
import pandas as pd 

# -------------------------------
# 1. Conectar a SAP GUI
# -------------------------------
SapGuiAuto = win32com.client.GetObject("SAPGUI") 
application = SapGuiAuto.GetScriptingEngine
connection = application.Children(0)
session = connection.Children(0)

print("✅ Conectado a SAP GUI")

# -------------------------------
# 2. Ejecutar transacción ZVMCO018
# -------------------------------
session.StartTransaction("ZVMCO018")

time.sleep(2)

# Ejemplo de filtros (depende de tu SAP)
session.findById("wnd[0]/usr/ctxtS_AUFNR-LOW").text = ""
session.findById("wnd[0]/usr/ctxtS_WERKS-LOW").text = "1000"

session.findById("wnd[0]/tbar[1]/btn[8]").press()  # Ejecutar

time.sleep(5)

print("✅ ZVMCO018 ejecutada")

# -------------------------------
# 3. Exportar a Excel
# -------------------------------
session.findById("wnd[0]/mbar/menu[0]/menu[3]/menu[1]").select()
session.findById("wnd[1]/usr/ctxtDY_FILENAME").text = "Ordenes_IW38.xlsx"
session.findById("wnd[1]/tbar[0]/btn[11]").press()

print("📊 Exportado IW38")

# -------------------------------
# 4. Ejecutar MB51
# -------------------------------
session.StartTransaction("MB51")

time.sleep(2)

# Filtros ejemplo
session.findById("wnd[0]/usr/ctxtWERKS-LOW").text = "1000"

session.findById("wnd[0]/tbar[1]/btn[8]").press()

time.sleep(5)

print("✅ MB51 ejecutada")

# -------------------------------
# 5. Exportar MB51
# -------------------------------
session.findById("wnd[0]/mbar/menu[0]/menu[3]/menu[1]").select()
session.findById("wnd[1]/usr/ctxtDY_FILENAME").text = "MB51.xlsx"
session.findById("wnd[1]/tbar[0]/btn[11]").press()

print("📊 Exportado MB51")