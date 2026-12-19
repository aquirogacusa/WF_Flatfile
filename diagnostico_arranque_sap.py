# -*- coding: utf-8 -*-
"""
Diagnostico del ARRANQUE de SAP Logon cuando lo lanza un proceso Python.

Reproduce las 3 formas de lanzamiento y registra segundo a segundo si el
proceso saplogon.exe sigue vivo, si registra el objeto COM 'SAPGUI', el
nivel de elevacion del proceso y los errores de aplicacion recientes
(Event Viewer) para saplogon.exe.

Uso (en un CMD normal, SIN SAP abierto):
  python diagnostico_arranque_sap.py
"""
import ctypes
import os
import subprocess
import sys
import time
from datetime import datetime, timedelta

SAP_LOGON = r"C:\Program Files\SAP\FrontEnd\SAPGUI\saplogon.exe"


def com_ready():
    try:
        import win32com.client
        win32com.client.GetObject("SAPGUI")
        return True
    except Exception:
        return False


def proc_alive():
    try:
        out = subprocess.run(
            ["tasklist", "/FI", "IMAGENAME eq saplogon.exe"],
            capture_output=True, text=True,
        ).stdout or ""
        return "saplogon.exe" in out.lower()
    except Exception:
        return None


def elevation_info():
    try:
        admin = bool(ctypes.windll.shell32.IsUserAnAdmin())
    except Exception:
        admin = None
    try:
        out = subprocess.run(
            ["whoami", "/groups"], capture_output=True, text=True
        ).stdout or ""
        level = "desconocido"
        for line in out.splitlines():
            low = line.lower()
            if "s-1-16-12288" in low or "high" in low and "mandatory" in low:
                level = "ALTO (elevado/admin)"
            elif "s-1-16-8192" in low or "medium" in low and "mandatory" in low:
                level = "MEDIO (normal, sin elevacion)"
        return admin, level
    except Exception:
        return admin, "desconocido"


def track(name, launcher):
    print(f"\n--- Prueba: {name} ---")
    try:
        launcher()
    except Exception as e:
        print(f"  ERROR al lanzar: {e!r}")
        return
    print(f"  Lanzado. Monitoreando 30 segundos...")
    com_seen = False
    last_alive = None
    for i in range(30):
        time.sleep(1)
        alive = proc_alive()
        com = com_ready()
        if com and not com_seen:
            print(f"  t+{i+1}s: COM 'SAPGUI' REGISTRADO (¿ventana visible?)")
            com_seen = True
        if alive != last_alive:
            print(f"  t+{i+1}s: proceso saplogon.exe vivo: "
                  f"{ {True: 'SI', False: 'NO', None: '?'}[alive] }")
            last_alive = alive
        if com_seen and alive:
            print("  >>> ARRANQUE EXITOSO: proceso vivo y COM registrado.")
            return
    print("  >>> ARRANQUE FALLIDO tras 30s "
          f"(proceso vivo: { {True:'SI',False:'NO',None:'?'}[proc_alive()] }, COM: {'SI' if com_seen else 'NO'}).")


def event_log_errors():
    print("\n--- Errores de aplicacion recientes (Event Viewer, Application) ---")
    since = (datetime.now() - timedelta(hours=3)).strftime("%Y-%m-%dT%H:%M:%S")
    try:
        ps = (
            "Get-WinEvent -FilterHashtable @{LogName='Application'; "
            "ProviderName='Application Error'; StartTime='" + since + "'} -MaxEvents 10 "
            "| Where-Object { $_.Message -like '*saplogon*' } "
            "| ForEach-Object { $_.TimeCreated; $_.Message.Substring(0, [Math]::Min(600, $_.Message.Length)); '----' }"
        )
        res = subprocess.run(
            ["powershell", "-NoProfile", "-Command", ps],
            capture_output=True, text=True,
        )
        out = (res.stdout or "").strip()
        print(out if out else "(Sin errores 'Application Error' de saplogon.exe en las ultimas 3 horas)")
    except Exception as e:
        print(f"  No se pudo consultar el visor de eventos: {e}")


def main():
    if not os.path.isfile(SAP_LOGON):
        print(f"ERROR: no existe {SAP_LOGON}")
        return 1

    admin, level = elevation_info()
    print("=" * 62)
    print("Diagnostico de arranque de SAP Logon desde Python")
    print("=" * 62)
    print(f"[0] Python: {sys.executable}")
    print(f"[0] Proceso elevado/admin: {admin} | Nivel integridad: {level}")
    print("IMPORTANTE: cierra SAP Logon y verifica con el Administrador de")
    print("tareas que no quede ningun saplogon.exe antes de continuar.")
    input("Presiona ENTER cuando SAP Logon este cerrado...")

    # 1) Via os.startfile (lo que usa hoy el agente)
    track("os.startfile (la que usa el agente)", lambda: os.startfile(SAP_LOGON))

    if not com_ready():
        # 2) Via cmd start (equivalente a doble click desde shell)
        subprocess.run(["taskkill", "/F", "/IM", "saplogon.exe"],
                       capture_output=True)
        time.sleep(2)
        track("cmd /c start (via cmd.exe)",
              lambda: subprocess.Popen(["cmd", "/c", "start", "", SAP_LOGON]))

    if not com_ready():
        subprocess.run(["taskkill", "/F", "/IM", "saplogon.exe"],
                       capture_output=True)
        time.sleep(2)
        # 3) Via Popen directo
        track("subprocess.Popen (CreateProcess crudo)",
              lambda: subprocess.Popen([SAP_LOGON], cwd=os.path.dirname(SAP_LOGON)))

    event_log_errors()
    print("\nCopia TODO este output y envialo.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
