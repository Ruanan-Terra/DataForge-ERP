import os
import sys

def fecha_excel():
    """Fecha processos do Excel em ambiente Windows de forma segura."""
    if sys.platform.startswith("win"):
        try:
            os.system("taskkill /f /im excel.exe")
        except Exception:
            pass
