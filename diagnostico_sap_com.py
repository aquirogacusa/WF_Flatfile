# -*- coding: utf-8 -*-
"""
Diagnostico COM de SAP GUI Scripting en esta maquina.

Uso:
  1) Abra SAP Logon MANUALMENTE y deje la ventana abierta en pantalla.
  2) Ejecute:  python diagnostico_sap_com.py
  3) Lea la interpretacion al final del output.

Copia este archivo a la carpeta del agente en produccion
(C:\\Automatizacion\\WF_Agent) y ejecutelo con el mismo python
que usa el agente.
"""
import subprocess
import sys


def main():
    print("=" * 60)
    print("Diagnostico SAP GUI Scripting (objeto COM 'SAPGUI')")
    print("=" * 60)

    # 0) Que python esta corriendo esto
    print(f"\n[0] Python usado: {sys.executable}")

    # 1) ¿saplogon.exe esta corriendo?
    try:
        res = subprocess.run(
            ["tasklist", "/FI", "IMAGENAME eq saplogon.exe"],
            capture_output=True, text=True,
        )
        out = (res.stdout or "")
        running = "saplogon.exe" in out.lower()
        print(f"[1] saplogon.exe corriendo: {'SI' if running else 'NO'}")
        if not running:
            print("    -> Abra SAP Logon MANUALMENTE y vuelva a ejecutar este script.")
    except Exception as e:
        print(f"[1] No se pudo consultar tasklist: {e}")

    # 2) ¿El objeto COM 'SAPGUI' esta registrado?
    try:
        import win32com.client
    except ImportError:
        print(f"[2] FALLO: pywin32 no esta instalado en este python ({sys.executable}).")
        print("    Instale con: pip install pywin32")
        return 1

    try:
        obj = win32com.client.GetObject("SAPGUI")
        print("[2] OK: objeto COM 'SAPGUI' registrado y accesible.")
    except Exception as e:
        print(f"[2] FALLO: GetObject('SAPGUI') -> {e!r}")
        print("\n" + "=" * 60)
        print("INTERPRETACION:")
        print("  Con SAP Logon ABIERTO en pantalla y este fallo, la causa es una de estas:")
        print("  a) SAP GUI Scripting esta DESHABILITADO en esta instalacion local.")
        print("     Solucion: SAP Logon -> Options (engranaje) -> Scripting ->")
        print("     marque 'Enable scripting' y acepte. Reinicie SAP Logon y repita.")
        print("  b) La instalacion de SAP GUI NO incluye el componente 'SAP GUI Scripting'")
        print("     (si en Options no existe la pestana/entrada Scripting).")
        print("     Solucion: reinstale/repare SAP GUI marcando ese componente.")
        print("=" * 60)
        return 1

    # 3) ¿El motor de scripting responde?
    try:
        engine = obj.GetScriptingEngine
        print("[3] OK: GetScriptingEngine respondio.")
        print("\n" + "=" * 60)
        print(">>> TODO BIEN: esta maquina expone SAP GUI Scripting correctamente.")
        print(">>> Si el agente aun falla, la causa es el CONTEXTO de ejecucion:")
        print("    - El Programador de Tareas debe ejecutar la tarea con")
        print("      'Run only when user is logged on' (sesion interactiva)")
        print("      y con el mismo usuario que tiene SAP Logon configurado.")
        print("    - Si corre 'whether user is logged on or not', SAP GUI no")
        print("      puede abrir su ventana y el objeto COM nunca se registra.")
        print("=" * 60)
    except Exception as e:
        print(f"[3] FALLO: GetScriptingEngine -> {e!r}")
        print("\n    El objeto existe pero el motor de scripting falla: revise la")
        print("    configuracion de Scripting en Options de SAP Logon.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
