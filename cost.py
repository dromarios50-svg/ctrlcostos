import win32com.client
import os
import time
import pyautogui

# Obtener SAP GUI
SapGuiAuto = win32com.client.GetObject("SAPGUI")
application = SapGuiAuto.GetScriptingEngine

# Obtener conexión y sesión
connection = application.Children(0)
session = connection.Children(0)

# Maximizar ventana
session.findById("wnd[0]").maximize()

# Login
session.findById("wnd[0]/usr/txtRSYST-BNAME").text = "MDIOGENESRE"
session.findById("wnd[0]/usr/pwdRSYST-BCODE").text = "Miperu3***"
session.findById("wnd[0]/usr/pwdRSYST-BCODE").setFocus()
session.findById("wnd[0]/usr/pwdRSYST-BCODE").caretPosition = 10
session.findById("wnd[0]").sendVKey(0)

# Ejecutar transacción
session.findById("wnd[0]/tbar[0]/okcd").text = "zvmco018"
session.findById("wnd[0]").sendVKey(0)

# Navegación
session.findById("wnd[0]/tbar[1]/btn[17]").press()
session.findById("wnd[1]/usr/cntlALV_CONTAINER_1/shellcont/shell").setCurrentCell(6, "TEXT")
session.findById("wnd[1]/usr/cntlALV_CONTAINER_1/shellcont/shell").selectedRows = "6"
session.findById("wnd[1]/usr/cntlALV_CONTAINER_1/shellcont/shell").doubleClickCurrentCell()

session.findById("wnd[0]/tbar[1]/btn[8]").press()
session.findById("wnd[1]/tbar[0]/btn[0]").press()

# Menú
session.findById("wnd[0]/mbar/menu[3]/menu[2]/menu[1]").select()

# Selección layout
shell = session.findById(
    "wnd[1]/usr/subSUB_CONFIGURATION:SAPLSALV_CUL_LAYOUT_CHOOSE:0500/cntlD500_CONTAINER/shellcont/shell"
)
shell.currentCellRow = 11
shell.selectedRows = "11"
shell.clickCurrentCell()

# Exportar / acción final
session.findById("wnd[0]/tbar[1]/btn[43]").press()
session.findById("wnd[1]/tbar[0]/btn[20]").press()

# RUTA EN DODE SE DEBE GUARDAR LA DATA EXCEL
# Ruta final
ruta_archivo = r"C:\DR\Proyecto\02_Costos\EXPORT.xlsx"

# Eliminar si existe (IMPORTANTE)
if os.path.exists(ruta_archivo):
    os.remove(ruta_archivo)

# Esperar ventana
time.sleep(3)

# Escribir nombre
pyautogui.write("EXPORT.xlsx")

time.sleep(1)

# Presionar ENTER (guardar)
pyautogui.press("enter")

time.sleep(2)

# Si aparece "Reemplazar archivo"
pyautogui.press("left")   # Selecciona "Sí"
pyautogui.press("enter")