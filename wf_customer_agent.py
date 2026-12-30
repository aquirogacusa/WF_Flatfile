import os
import re
import base64
import zipfile
import logging
import smtplib
import sys
import traceback
import pandas as pd
from datetime import datetime
from logging.handlers import TimedRotatingFileHandler
from email.mime.application import MIMEApplication
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
import argparse
import shutil
import time
import threading
import subprocess
import ctypes
from ctypes import wintypes
import pythoncom
import win32com.client
import win32gui
import win32con
import win32process
# ===== COLUMNA URL DEL PDF: DESHABILITADA TEMPORALMENTE =====
# Al habilitarla: descomentar estos imports, las funciones encrypt_invoice_no/build_url,
# la asignación de df_csv["URL"] (paso 3.2) y el campo "URL" en new_rows (paso 6).
# Requiere: pip install pycryptodome y configurar URL_BASE en .env
# from Crypto.Cipher import AES
# from Crypto.Util.Padding import pad
# ===========================================================
from dotenv import load_dotenv

# Cargar variables de entorno
load_dotenv()

# Configuración de encriptación AES-256-CBC
AES_SECRET_KEY = b"aURADJRBs1eVjCDTplxWUHDfYjmC61Hr"  # 32 bytes = AES-256
AES_IV = b"HQCDTon0AEqcHkGM"  # 16 bytes = block size AES
URL_BASE = os.getenv(
    "URL_BASE",
    "https://digitaldocs.gruponutresa.com/nrw/?t=facturadeventa&txId=",
)
DUMMY_INVOICE_NO = "99-99999999"

AGENT_NAME = "Wells Fargo Customer Agent"
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
LOG_FILENAME = "wf_customer_agent.log"

logger = logging.getLogger("wf_customer_agent")

def setup_logging():
    # Registro de logs en archivo (rotación diaria, 30 días de histórico) y consola
    default_log_dir = os.path.join(BASE_DIR, "logs")
    log_dir = os.getenv("LOG_DIR") or default_log_dir
    os.makedirs(log_dir, exist_ok=True)
    log_file = os.path.join(log_dir, LOG_FILENAME)

    formatter = logging.Formatter(
        fmt="%(asctime)s | %(levelname)-8s | %(message)s",
        datefmt="%Y-%m-%d %H:%M:%S",
    )

    file_handler = TimedRotatingFileHandler(
        log_file, when="midnight", interval=1, backupCount=30, encoding="utf-8"
    )
    file_handler.setFormatter(formatter)

    console_handler = logging.StreamHandler()
    console_handler.setFormatter(formatter)

    logger.setLevel(logging.INFO)
    logger.handlers.clear()
    logger.addHandler(file_handler)
    logger.addHandler(console_handler)
    logger.info(f"Log de ejecución: {log_file}")
    return logger

def send_notification_email(subject, body, attachment_path=None, recipients_env="ALERT_TO"):
    # Envía una notificación por correo usando la configuración SMTP del archivo .env
    smtp_host = os.getenv("SMTP_HOST")
    smtp_port = int(os.getenv("SMTP_PORT", "587"))
    smtp_user = os.getenv("SMTP_USER")
    smtp_password = os.getenv("SMTP_PASSWORD")
    use_ssl = os.getenv("SMTP_USE_SSL", "false").strip().lower() in ("1", "true", "yes")
    use_tls = os.getenv("SMTP_USE_TLS", "true").strip().lower() in ("1", "true", "yes")
    mail_from = os.getenv("ALERT_FROM") or smtp_user

    def parse(value):
        return [r.strip() for r in value.replace(";", ",").split(",") if r.strip()]

    recipients = parse(os.getenv(recipients_env, ""))
    if not recipients and recipients_env != "ALERT_TO":
        recipients = parse(os.getenv("ALERT_TO", ""))

    if not smtp_host or not mail_from or not recipients:
        logger.error(f"Notificación NO enviada: configure SMTP_HOST, ALERT_FROM y {recipients_env} en el archivo .env")
        return False

    message = MIMEMultipart()
    message["From"] = mail_from
    message["To"] = ", ".join(recipients)
    message["Subject"] = subject
    message.attach(MIMEText(body, "plain", "utf-8"))

    if attachment_path and os.path.exists(attachment_path):
        with open(attachment_path, "rb") as f:
            part = MIMEApplication(f.read())
        part.add_header(
            "Content-Disposition",
            "attachment",
            filename=os.path.basename(attachment_path),
        )
        message.attach(part)

    try:
        if use_ssl:
            server = smtplib.SMTP_SSL(smtp_host, smtp_port, timeout=30)
        else:
            server = smtplib.SMTP(smtp_host, smtp_port, timeout=30)
        with server:
            if use_tls and not use_ssl:
                server.starttls()
            if smtp_user and smtp_password:
                server.login(smtp_user, smtp_password)
            server.sendmail(mail_from, recipients, message.as_string())
        logger.info(f"Notificación enviada a: {', '.join(recipients)}")
        return True
    except Exception as e:
        logger.error(f"No se pudo enviar la notificación por correo: {e}")
        return False

def notify_failure(step, detail):
    # Notifica por correo cualquier fallo que anule el proceso
    logger.error(f"Fallo en {step}: {detail}")
    subject = f"[ALERTA] {AGENT_NAME} - fallo: {step}"
    body = (
        f"Se presentó un fallo durante la ejecución del agente y el proceso fue ANULADO.\n\n"
        f"Fecha/hora: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n"
        f"Etapa: {step}\n"
        f"Detalle: {detail}\n\n"
        f"El archivo de salida no se regeneró, por lo que Wells Fargo conserva la "
        f"información de la última carga exitosa.\n"
        f"Revise el log del agente para más información.\n"
    )
    return send_notification_email(subject, body)

def send_transformation_email(subject, body):
    # Alerta exclusiva de los procesos de transformacion (Maestro Clientes y
    # Upload EasyRoute); se envia a ALERT_TO_TRANSFORM y usa ALERT_TO de respaldo.
    return send_notification_email(subject, body, recipients_env="ALERT_TO_TRANSFORM")

def is_flatfile_empty(df):
    # El archivo se considera vacío si no tiene filas o si ninguna fila trae dato en la llave Auth
    # (se aceptan tanto NaN como cadenas vacías, pues la entrada Excel se normaliza a texto)
    if df.empty:
        return True
    if "Auth" in df.columns:
        auth = df["Auth"]
        has_value = auth.notna() & (auth.astype(str).str.strip() != "")
        return has_value.sum() == 0
    return False

# ===== COLUMNA URL DEL PDF: DESHABILITADA TEMPORALMENTE =====
# def encrypt_invoice_no(invoice_no):
#     # Quitar el guion intermedio, p.ej. 22-60331413 -> 2260331413
#     clean = str(invoice_no).strip().replace("-", "")
#     # AES-256-CBC con padding PKCS5 (equivale a PKCS7 en bloques de 16 bytes)
#     cipher = AES.new(AES_SECRET_KEY, AES.MODE_CBC, AES_IV)
#     padded = pad(clean.encode("utf-8"), AES.block_size)
#     encrypted = cipher.encrypt(padded)
#     # Codificar en Base64 estándar
#     return base64.b64encode(encrypted).decode("utf-8")
#
# def build_url(invoice_no):
#     # Solo aplica a filas originales; las dummy quedan vacías
#     if str(invoice_no).strip() == DUMMY_INVOICE_NO:
#         return ""
#     return URL_BASE + encrypt_invoice_no(invoice_no)
# ===========================================================

def _sapgui_object_ready():
    try:
        win32com.client.GetObject("SAPGUI")
        return True
    except Exception:
        return False

def _kill_stale_sap_logon():
    # saplogon.exe es de instancia unica: si queda un proceso colgado/oculto
    # (de una corrida anterior que fallo, o de otra sesion), los arranques
    # nuevos le ceden el control y no abren ventana ni registran el objeto COM.
    # Solo se invoca cuando el objeto COM NO esta disponible, por lo que nunca
    # cierra una sesion SAP que este utilizable.
    try:
        result = subprocess.run(
            ["taskkill", "/F", "/IM", "saplogon.exe"],
            capture_output=True, text=True, timeout=15,
        )
        if result.returncode == 0:
            logger.info("Limpieza: procesos saplogon.exe previos finalizados (sin objeto COM registrado).")
            time.sleep(2) # Dar tiempo a que Windows libere el proceso
    except Exception as e:
        logger.warning(f"No se pudo finalizar procesos saplogon.exe previos: {e}")

def _sap_logon_candidates():
    # Rutas candidatas de saplogon.exe. SAP_LOGON_PATH (.env) tiene prioridad:
    # permite fijar la instalacion que funciona en cada maquina (p.ej. 64-bit),
    # ya que con un python 64-bit el COM de scripting de un SAP GUI 32-bit
    # puede no ser visible (error 'Invalid syntax').
    candidates = []
    env_path = os.getenv("SAP_LOGON_PATH", "").strip()
    if env_path:
        candidates.append(env_path)
    candidates.extend([
        r"C:\Program Files (x86)\SAP\FrontEnd\SAPGUI\saplogon.exe",
        r"C:\Program Files\SAP\FrontEnd\SAPGUI\saplogon.exe",
    ])
    # Quitar duplicados y conservar solo las rutas que existen
    seen, existing = set(), []
    for path in candidates:
        key = os.path.normcase(os.path.normpath(path))
        if key in seen or not os.path.isfile(path):
            continue
        seen.add(key)
        existing.append(path)
    return existing

def _sap_logon_shortcuts():
    # Localiza accesos directos (.lnk) que apuntan a saplogon.exe. Abrirlos via
    # Shell (invocar el verbo "open") es lo mas parecido al doble click real
    # del usuario, que en produccion si funciona.
    found = []

    def _add(full):
        key = os.path.normcase(os.path.abspath(full))
        if key not in {os.path.normcase(os.path.abspath(p)) for p in found}:
            found.append(full)

    env_lnk = os.getenv("SAP_LOGON_LNK", "").strip()
    if env_lnk and os.path.isfile(env_lnk):
        _add(env_lnk)

    try:
        wsh = win32com.client.Dispatch("WScript.Shell")
    except Exception:
        wsh = None
    if wsh is not None:
        desktop_dirs = []
        for special in ("Desktop", "AllUsersDesktop"):
            try:
                d = wsh.SpecialFolders(special)
                if d:
                    desktop_dirs.append(d)
            except Exception:
                pass
        if not desktop_dirs:
            desktop_dirs = [
                os.path.join(os.path.expanduser("~"), "Desktop"),
                r"C:\Users\Public\Desktop",
            ]
        for desktop_dir in desktop_dirs:
            try:
                names = os.listdir(desktop_dir)
            except Exception:
                continue
            for name in names:
                if not name.lower().endswith(".lnk"):
                    continue
                full = os.path.join(desktop_dir, name)
                try:
                    target = wsh.CreateShortcut(full).TargetPath
                except Exception:
                    continue
                if target and os.path.basename(target).lower() == "saplogon.exe":
                    _add(full)
    return found

def _invoke_shortcut(lnk_path):
    # Equivalente al doble click sobre el icono: invoca el verbo "open" del
    # elemento tal como lo hace el Shell de Windows (Explorer).
    shell = win32com.client.Dispatch("Shell.Application")
    folder, name = os.path.split(lnk_path)
    item = shell.Namespace(folder).ParseName(name)
    if item is None:
        raise RuntimeError(f"El Shell no encontro el acceso directo: {lnk_path}")
    item.InvokeVerb("open")

def _saplogon_process_running():
    # ¿Hay algun saplogon.exe vivo? Diagnostico del arranque: si no queda vivo
    # tras el lanzamiento, el proceso sale de inmediato (instancia unica que
    # cede a otra, crash silencioso o bloqueo de antivirus).
    try:
        result = subprocess.run(
            ["tasklist", "/FI", "IMAGENAME eq saplogon.exe"],
            capture_output=True, text=True, timeout=15,
        )
        return "saplogon.exe" in (result.stdout or "").lower()
    except Exception:
        return None

def ensure_sap_running(wait_seconds=45, max_launches=6):
    # Requisito operativo: en el servidor SAP GUI se deja ABIERTO siempre
    # (SAP Logon en el escritorio, sin sesion iniciada). El agente solo abre
    # la conexion e inicia sesion con usuario/password.
    #
    # El lanzamiento automatico de saplogon.exe / accesos directos queda
    # DESHABILITADO. Antes se usaba Shell.Application -> InvokeVerb("open"),
    # una llamada COM sincrona sin timeout que, con la sesion RDP desconectada
    # o bloqueada, quedaba esperando indefinidamente y congelaba todo el
    # pipeline (incluido el ZIP de Wells Fargo).
    #
    # Si SAP GUI no esta abierto se retorna False de inmediato (sin esperas ni
    # reintentos) para que el proceso continue con la generacion del ZIP.
    if _sapgui_object_ready():
        return True

    logger.warning(
        "SAP GUI no está abierto (objeto COM 'SAPGUI' no disponible). "
        "No se intenta iniciarlo automáticamente: el requisito es dejar SAP GUI "
        "abierto en el servidor. Se omite la extracción de SAP y se continúa "
        "de inmediato con el proceso de Wells Fargo."
    )
    return False

    # ===== LANZAMIENTO AUTOMATICO DE SAP GUI DESHABILITADO =====
    # Se conserva el codigo anterior como referencia por si algun dia se
    # vuelve a habilitar (con timeout obligatorio en la llamada al Shell).
    #
    # shortcuts = _sap_logon_shortcuts()
    # candidates = _sap_logon_candidates()
    # targets = [("lnk", p) for p in shortcuts] + [("exe", p) for p in candidates]
    #
    # if not targets:
    #     logger.error(
    #         "No se pudo encontrar el ejecutable saplogon.exe ni accesos directos "
    #         "(configure SAP_LOGON_PATH / SAP_LOGON_LNK en .env)."
    #     )
    #     return False
    # for kind, path in targets:
    #     logger.info(f"Objetivo SAP Logon disponible ({kind}): {path}")
    #
    # for idx, (kind, path) in enumerate(targets):
    #     attempts = max_launches if idx == 0 else 2
    #     for launch in range(1, attempts + 1):
    #         _kill_stale_sap_logon()
    #         launched_via = None
    #         try:
    #             if kind == "lnk":
    #                 try:
    #                     _invoke_shortcut(path)
    #                     launched_via = "InvokeVerb('open') sobre acceso directo (doble click simulado)"
    #                 except Exception:
    #                     os.startfile(path)
    #                     launched_via = "os.startfile sobre acceso directo"
    #             else:
    #                 try:
    #                     os.startfile(path)
    #                     launched_via = "os.startfile (ShellExecute)"
    #                 except Exception:
    #                     subprocess.Popen([path], cwd=os.path.dirname(path))
    #                     launched_via = "subprocess.Popen"
    #         except Exception as e:
    #             logger.error(f"Error al intentar abrir SAP Logon ({path}): {e}")
    #             break
    #
    #         logger.info(
    #             f"Abriendo SAP Logon (intento {launch}/{attempts}, {path}, via {launched_via}). "
    #             f"Esperando a que el sistema inicialice (hasta {wait_seconds} segundos)..."
    #         )
    #         deadline = time.time() + wait_seconds
    #         died_early = False
    #         while time.time() < deadline:
    #             time.sleep(2)
    #             if _sapgui_object_ready():
    #                 time.sleep(2)
    #                 logger.info(f"SAP Logon disponible ({path}, objeto COM 'SAPGUI' registrado).")
    #                 return True
    #             running = _saplogon_process_running()
    #             if running is False:
    #                 logger.warning(
    #                     f"Intento {launch}: saplogon.exe murió tras el lanzamiento "
    #                     f"(crash de SAP GUI). Relanzando de inmediato..."
    #                 )
    #                 died_early = True
    #                 break
    #         if died_early:
    #             continue
    #         running = _saplogon_process_running()
    #         state = {True: "SI", False: "NO", None: "?"}[running]
    #         logger.warning(
    #             f"SAP Logon ({path}) no registró el objeto COM 'SAPGUI' "
    #             f"después de {wait_seconds} segundos (proceso vivo: {state})."
    #         )
    #         if running is False:
    #             continue
    #         break
    #
    # _kill_stale_sap_logon()
    # logger.error(
    #     f"SAP Logon no quedó disponible tras agotar los lanzamientos..."
    # )
    # return False

def _iter_sap_controls(component, max_depth=12):
    # Recorre recursivamente el arbol de controles de un componente de SAP GUI
    def walk(node, depth):
        if depth > max_depth:
            return
        try:
            children = list(node.Children)
        except Exception:
            return
        for child in children:
            yield child
            yield from walk(child, depth + 1)

    yield from walk(component, 0)

def _select_menu_item_by_text(session, menu_path, text_prefix):
    # Selecciona un item de menu por su texto para no depender de los indices (separadores)
    try:
        for item in session.findById(menu_path).Children:
            try:
                text = (item.Text or "").strip()
            except Exception:
                continue
            if text.lower().startswith(text_prefix.lower()):
                item.select()
                return True
    except Exception:
        pass
    return False

def _select_spreadsheet_format(session):
    # Si SAP muestra el dialogo "Select Spreadsheet", selecciona la opcion de Excel (preferir XXL).
    # Si el dialogo no aparece (formato recordado por el usuario), continua directo al guardado.
    try:
        popup = session.findById("wnd[1]")
    except Exception:
        return

    try:
        session.findById("wnd[1]/usr/ctxtDY_PATH")
        return  # Ya es el dialogo de guardado de archivo
    except Exception:
        pass

    excel_radio = None
    excel_xxl_radio = None
    for control in _iter_sap_controls(popup):
        try:
            if control.Type != "GuiRadioButton":
                continue
            text = (control.Text or "").strip()
        except Exception:
            continue
        lower = text.lower()
        if "excel" not in lower:
            continue
        if "xxl" in lower:
            excel_xxl_radio = control
            break
        if excel_radio is None:
            excel_radio = control

    chosen = excel_xxl_radio or excel_radio
    if chosen is not None:
        chosen.select()
        logger.info(f"Formato de exportación seleccionado: {chosen.Text}")
    else:
        logger.warning("No se identificó el formato Excel en el diálogo 'Select Spreadsheet'; se usará el formato por defecto.")

    session.findById("wnd[1]/tbar[0]/btn[0]").press() # Continuar
    time.sleep(1)

def _wait_for_save_dialog(session, timeout=20):
    # Espera el dialogo estandar de guardado de archivo, cerrando popups intermedios
    deadline = time.time() + timeout
    while time.time() < deadline:
        try:
            session.findById("wnd[1]/usr/ctxtDY_PATH")
            return True
        except Exception:
            pass
        try:
            if session.findById("wnd[1]"):
                session.findById("wnd[1]").sendVKey(0)
        except Exception:
            pass
        time.sleep(0.5)
    return False

def _close_unexpected_popup(session):
    # Cierra popups (informativos o de confirmacion) que SAP pueda mostrar durante la exportacion.
    # Si hay un dialogo nativo de Windows abierto, las llamadas a SAP se bloquean: no tocar la sesion.
    if _find_windows_save_dialog(timeout=0):
        return
    try:
        popup = session.findById("wnd[1]")
    except Exception:
        return
    try:
        text = (popup.Text or "").strip()
    except Exception:
        text = ""
    logger.warning(f"Cerrando diálogo de SAP durante la exportación: {text!r}")
    for button_id in ("wnd[1]/usr/btnSPOP-OPTION1", "wnd[1]/tbar[0]/btn[0]"):
        try:
            session.findById(button_id).press()
            return
        except Exception:
            continue
    try:
        popup.sendVKey(0)
    except Exception:
        pass

def _wait_for_exported_file(session, output_file, since, timeout):
    # Espera a que SAP genere el archivo Excel (mtime posterior al inicio de la exportacion)
    base, ext = os.path.splitext(output_file)
    candidates = [output_file]
    for alt_ext in (".xlsx", ".xls"):
        for candidate in (base + alt_ext, output_file + alt_ext):
            # base + .xls cubre también .XLS (Windows no distingue mayúsculas);
            # output_file + alt_ext cubre el caso en que SAP duplique la extensión
            if candidate not in candidates:
                candidates.append(candidate)

    def new_file_size(candidate):
        try:
            if (
                os.path.exists(candidate)
                and os.path.getsize(candidate) > 0
                and os.path.getmtime(candidate) + 2 >= since
            ):
                return os.path.getsize(candidate)
        except OSError:
            pass
        return None

    deadline = time.time() + timeout
    last_sizes = {}
    while time.time() < deadline:
        for candidate in candidates:
            size = new_file_size(candidate)
            if size is None:
                continue
            if last_sizes.get(candidate) == size:
                return candidate
            last_sizes[candidate] = size
        _close_unexpected_popup(session)
        time.sleep(2)

    for candidate in candidates:
        if new_file_size(candidate) is not None:
            return candidate
    return None

def _sap_process_ids():
    # PIDs de los procesos del SAP GUI: el dialogo "Guardar como" de Windows pertenece a uno de ellos
    pids = set()

    def enum_callback(hwnd, _):
        try:
            class_name = win32gui.GetClassName(hwnd) or ""
            if class_name.startswith("SAP_FRONTEND") or class_name == "SapGuiShell":
                _, pid = win32process.GetWindowThreadProcessId(hwnd)
                pids.add(pid)
        except Exception:
            pass
        return True

    try:
        win32gui.EnumWindows(enum_callback, None)
    except Exception:
        pass
    return pids

def _find_child_windows(parent, class_name):
    matches = []

    def enum_callback(hwnd, _):
        try:
            if (win32gui.GetClassName(hwnd) or "") == class_name:
                matches.append(hwnd)
        except Exception:
            pass
        return True

    try:
        win32gui.EnumChildWindows(parent, enum_callback, None)
    except Exception:
        pass
    return matches

def _get_dlg_item(hwnd, control_id):
    # GetDlgItem lanza excepcion si el control no existe
    try:
        return win32gui.GetDlgItem(hwnd, control_id)
    except Exception:
        return 0

def _find_button_by_text(hwnd_dlg, texts):
    # Busca un boton por el texto (los dialogos modernos de Windows no usan IDs clasicos)
    for button in _find_child_windows(hwnd_dlg, "Button"):
        try:
            text = (win32gui.GetWindowText(button) or "").strip().lower().replace("&", "")
        except Exception:
            continue
        if text in texts:
            return button
    return 0

class _GuiThreadInfo(ctypes.Structure):
    _fields_ = [
        ("cbSize", wintypes.DWORD),
        ("flags", wintypes.DWORD),
        ("hwndActive", wintypes.HWND),
        ("hwndFocus", wintypes.HWND),
        ("hwndCapture", wintypes.HWND),
        ("hwndMenuOwner", wintypes.HWND),
        ("hwndMoveSize", wintypes.HWND),
        ("hwndCaret", wintypes.HWND),
        ("rcCaret", wintypes.RECT),
    ]

def _get_focused_hwnd(hwnd):
    # Control con el foco del hilo que posee la ventana
    try:
        tid, _ = win32process.GetWindowThreadProcessId(hwnd)
        info = _GuiThreadInfo()
        info.cbSize = ctypes.sizeof(_GuiThreadInfo)
        if ctypes.windll.user32.GetGUIThreadInfo(tid, ctypes.byref(info)):
            return info.hwndFocus or 0
    except Exception:
        pass
    return 0

def _find_filename_edit(hwnd_dlg):
    # Campo "Nombre de archivo" del dialogo de guardado
    combo = _get_dlg_item(hwnd_dlg, 1148)
    if combo:
        if (win32gui.GetClassName(combo) or "") == "Edit":
            return combo
        edits = _find_child_windows(combo, "Edit")
        if edits:
            return edits[0]
    for edit in _find_child_windows(hwnd_dlg, "Edit"):
        if win32gui.IsWindowVisible(edit) and (win32gui.GetWindowText(edit) or "").strip():
            return edit
    edits = [e for e in _find_child_windows(hwnd_dlg, "Edit") if win32gui.IsWindowVisible(e)]
    return edits[0] if edits else None

def _is_windows_save_dialog(hwnd):
    # Debe ser el dialogo de archivos: se valida por titulo o por la estructura
    # del dialogo moderno (DUIViewWndClassName), para no confundirlo con otras
    # ventanas #32770 del proceso SAP (p.ej. "SAP Logon 800")
    try:
        title = (win32gui.GetWindowText(hwnd) or "").strip().lower()
        if "save as" in title or "guardar como" in title:
            return True
        return bool(_find_child_windows(hwnd, "DUIViewWndClassName"))
    except Exception:
        return False

def _find_windows_save_dialog(timeout=60):
    # Busca el dialogo nativo de Windows "Guardar como" que SAP abre para el export Spreadsheet
    deadline = time.time() + timeout
    while time.time() < deadline:
        sap_pids = _sap_process_ids()
        candidates = []

        def enum_callback(hwnd, _):
            try:
                if not win32gui.IsWindowVisible(hwnd):
                    return True
                if (win32gui.GetClassName(hwnd) or "") != "#32770":
                    return True
                _, pid = win32process.GetWindowThreadProcessId(hwnd)
                if pid not in sap_pids:
                    return True
                if not _is_windows_save_dialog(hwnd):
                    return True
                candidates.append(hwnd)
            except Exception:
                pass
            return True

        try:
            win32gui.EnumWindows(enum_callback, None)
        except Exception:
            pass
        if candidates:
            return candidates[0]
        time.sleep(0.5)
    return None

def _has_confirm_dialog(sap_pids):
    # Indica si hay una confirmacion de sobrescritura pendiente
    found = []

    def enum_callback(hwnd, _):
        try:
            if not win32gui.IsWindowVisible(hwnd):
                return True
            if (win32gui.GetClassName(hwnd) or "") != "#32770":
                return True
            _, pid = win32process.GetWindowThreadProcessId(hwnd)
            if pid not in sap_pids:
                return True
            title = (win32gui.GetWindowText(hwnd) or "").strip().lower()
            if "confirm" in title or _get_dlg_item(hwnd, 6):
                found.append(hwnd)
        except Exception:
            pass
        return True

    try:
        win32gui.EnumWindows(enum_callback, None)
    except Exception:
        pass
    return found[0] if found else None

def _press_save_in_windows_dialog(hwnd_dlg, edit):
    # Intenta presionar "Guardar" por varias vias. Siempre con PostMessage (asincrono):
    # un click modal puede abrir la confirmacion de sobrescritura y un SendMessage
    # sincrono quedaria bloqueado esperando a que esa confirmacion se cierre.
    attempts = []
    save_button = _find_button_by_text(hwnd_dlg, ("save", "guardar")) or _get_dlg_item(hwnd_dlg, 1)
    if save_button:
        attempts.append(("click", save_button))
    if edit:
        attempts.append(("enter", edit))
    attempts.append(("idok", hwnd_dlg))

    sap_pids = _sap_process_ids()
    for kind, target in attempts:
        if not win32gui.IsWindow(hwnd_dlg):
            return True
        if _has_confirm_dialog(sap_pids):
            return True  # Ya apareció la confirmación: la maneja _confirm_windows_overwrite
        try:
            if kind == "click":
                win32gui.PostMessage(target, win32con.BM_CLICK, 0, 0)
            elif kind == "enter":
                win32gui.PostMessage(target, win32con.WM_KEYDOWN, win32con.VK_RETURN, 0)
                win32gui.PostMessage(target, win32con.WM_KEYUP, win32con.VK_RETURN, 0)
            else:
                win32gui.PostMessage(target, win32con.WM_COMMAND, 1, 0)  # IDOK (boton por defecto)
        except Exception:
            continue
        time.sleep(0.8)

    if win32gui.IsWindow(hwnd_dlg) and not _has_confirm_dialog(sap_pids):
        try:
            win32gui.SetForegroundWindow(hwnd_dlg)
        except Exception:
            pass
        win32com.client.Dispatch("WScript.Shell").SendKeys("{ENTER}")
    return True

def _uia_edit_text(edit):
    try:
        return edit.get_value() or ""
    except Exception:
        pass
    try:
        return edit.window_text() or ""
    except Exception:
        return ""

def _fill_windows_save_dialog_uia(hwnd_dlg, output_file):
    # Los dialogos modernos de Windows 10/11 (DirectUI) no aceptan WM_SETTEXT/GetWindowText
    # cross-proceso, por lo que se usa UI Automation (pywinauto) para escribir la ruta.
    try:
        from pywinauto import Application
    except ImportError:
        logger.warning("pywinauto no está instalado; se usará el método clásico para el diálogo de guardado.")
        return False

    try:
        app = Application(backend="uia").connect(handle=hwnd_dlg)
        dlg = app.window(handle=hwnd_dlg)

        edits = []
        for control in dlg.descendants(control_type="Edit"):
            try:
                edits.append(control)
            except Exception:
                continue
        if not edits:
            logger.warning("UIA: no se encontró el campo de nombre de archivo.")
            return False

        logger.info(f"UIA: {len(edits)} controles Edit en el diálogo.")
        for control in edits:
            try:
                info = control.element_info
                logger.info(
                    f"  Edit: name={info.name!r} auto_id={info.automation_id!r} "
                    f"top={control.rectangle().top} valor={(_uia_edit_text(control) or '')[:40]!r}"
                )
            except Exception:
                continue

        # Se elige el campo "Nombre de archivo" por su etiqueta accesible y, si no hay,
        # el Edit más abajo en el diálogo (el buscador está arriba a la derecha).
        edit = None
        for control in edits:
            try:
                label = (control.element_info.name or "").lower()
                if "file name" in label or "nombre" in label:
                    edit = control
                    break
            except Exception:
                continue
        if edit is None:
            best_top = None
            for control in edits:
                try:
                    top = control.rectangle().top
                except Exception:
                    continue
                if best_top is None or top > best_top:
                    best_top = top
                    edit = control
        if edit is None:
            logger.warning("UIA: no se encontró el campo de nombre de archivo.")
            return False

        # Se escribe con teclado real (igual que un usuario) para que el diálogo
        # procese la ruta como si se digitara; ValuePattern queda como respaldo.
        text_ok = False
        try:
            edit.set_focus()
            time.sleep(0.3)
            edit.type_keys("^a", pause=0.05)
            edit.type_keys(output_file, with_spaces=True, pause=0.01)
            time.sleep(0.5)
            text_ok = output_file.lower() in _uia_edit_text(edit).lower()
        except Exception as e:
            logger.warning(f"UIA: no se pudo escribir con teclado: {e}")

        if not text_ok:
            try:
                edit.set_edit_text(output_file)
                time.sleep(0.4)
                text_ok = output_file.lower() in _uia_edit_text(edit).lower()
            except Exception:
                pass

        if not text_ok:
            logger.warning("UIA: no se pudo escribir ni verificar la ruta en el diálogo de guardado.")
            return False
        logger.info("Ruta escrita en el diálogo de guardado (UIA).")

        save_button = None
        for control in dlg.descendants(control_type="Button"):
            try:
                if control.window_text().strip().lower() in ("save", "guardar"):
                    save_button = control
                    break
            except Exception:
                continue

        if save_button is not None:
            save_button.invoke()
        else:
            dlg.type_keys("{ENTER}")

        # Verificación: el diálogo debe cerrarse (o quedar solo la confirmación de sobrescritura)
        time.sleep(2)
        if win32gui.IsWindow(hwnd_dlg) and not _has_confirm_dialog(_sap_process_ids()):
            logger.warning("El diálogo de guardado sigue abierto; reintentando con Enter.")
            try:
                dlg.type_keys("{ENTER}")
            except Exception:
                pass
            time.sleep(1)
        logger.info("Guardado confirmado en el diálogo de Windows (UIA).")
        return True
    except Exception as e:
        logger.warning(f"UI Automation falló en el diálogo de guardado: {e}")
        return False

def _fill_windows_save_dialog(hwnd_dlg, output_file):
    # Escribe la ruta completa en el campo de nombre y confirma el guardado.
    # Primero UI Automation (funciona con los diálogos modernos tipo DirectUI);
    # si no está disponible, se usa el método clásico con SendMessage/SendKeys.
    if _fill_windows_save_dialog_uia(hwnd_dlg, output_file):
        return

    edit = _find_filename_edit(hwnd_dlg)
    written = False
    if edit:
        try:
            win32gui.SendMessage(edit, win32con.WM_SETTEXT, 0, output_file)
            written = output_file.lower() in (win32gui.GetWindowText(edit) or "").lower()
        except Exception:
            written = False

    if written:
        logger.info("Ruta escrita en el diálogo de guardado de Windows.")
        _press_save_in_windows_dialog(hwnd_dlg, edit)
        return

    # Fallback: el campo de nombre tiene el foco al abrir el dialogo, se escribe con SendKeys
    logger.warning("No se pudo escribir la ruta directamente; se usará SendKeys.")
    try:
        win32gui.SetForegroundWindow(hwnd_dlg)
    except Exception:
        pass
    shell = win32com.client.Dispatch("WScript.Shell")
    time.sleep(0.3)
    shell.SendKeys("^a")
    shell.SendKeys(output_file)  # la ruta no contiene caracteres especiales de SendKeys
    time.sleep(0.5)
    shell.SendKeys("{ENTER}")

def _press_enter_in_dialog(hwnd_dlg):
    # Envia Enter al control con el foco del dialogo (el aviso interno de sobrescritura
    # de Windows 11 tiene el boton "Si" como accion por defecto)
    target = _get_focused_hwnd(hwnd_dlg) or hwnd_dlg
    try:
        win32gui.PostMessage(target, win32con.WM_KEYDOWN, win32con.VK_RETURN, 0)
        win32gui.PostMessage(target, win32con.WM_KEYUP, win32con.VK_RETURN, 0)
    except Exception:
        pass

def _confirm_windows_overwrite(hwnd_save_dialog, timeout=15):
    # Si el archivo ya existe, Windows pide confirmar la sobrescritura: puede ser una
    # ventana separada ("Confirmar guardar como") o un aviso dentro del mismo dialogo.
    # Devuelve True cuando ya no queda ninguna confirmacion pendiente.
    deadline = time.time() + timeout
    attempts = 0
    while time.time() < deadline:
        if not win32gui.IsWindow(hwnd_save_dialog):
            return True  # El dialogo se cerro: ya no hay confirmacion pendiente

        sap_pids = _sap_process_ids()
        confirm_hwnd = _has_confirm_dialog(sap_pids)
        if confirm_hwnd:
            yes_button = _find_button_by_text(
                confirm_hwnd, ("yes", "si", "sí", "aceptar", "continuar", "ok")
            ) or _get_dlg_item(confirm_hwnd, 6)  # Confirmacion clasica
            if yes_button:
                win32gui.PostMessage(yes_button, win32con.BM_CLICK, 0, 0)
            else:
                _press_enter_in_dialog(confirm_hwnd)
            logger.info("Confirmada la sobrescritura del archivo existente.")
            time.sleep(0.6)
            continue

        # Aviso interno dentro del dialogo: Enter equivale a "Si"
        attempts += 1
        if attempts in (3, 6, 9, 12):
            _press_enter_in_dialog(hwnd_save_dialog)
        time.sleep(0.5)
    return False

def _is_modern_save_dialog(hwnd_dlg):
    # Diálogo moderno de Windows 10/11 (DirectUI): no acepta WM_SETTEXT cross-proceso
    # de forma confiable, por lo que se maneja sin digitar.
    return bool(_find_child_windows(hwnd_dlg, "DUIViewWndClassName"))

def _default_sap_save_folder():
    folder = os.path.join(os.path.expanduser("~"), "Documents", "SAP", "SAP GUI")
    return folder if os.path.isdir(folder) else None

def _dialog_current_folder_win32(hwnd_dlg):
    # Lee la carpeta actual del diálogo desde su barra de direcciones (solo lectura)
    for toolbar in _find_child_windows(hwnd_dlg, "ToolbarWindow32"):
        try:
            text = (win32gui.GetWindowText(toolbar) or "").strip()
        except Exception:
            continue
        lower = text.lower()
        for prefix in ("address:", "dirección:", "direccion:"):
            if lower.startswith(prefix):
                folder = text[len(prefix):].strip()
                if folder and os.path.isdir(folder):
                    return folder
        if text and os.path.isdir(text):
            return text
    return None

def _read_save_dialog_defaults(hwnd_dlg):
    # Lee (carpeta, nombre por defecto) del diálogo SIN digitar nada, para luego
    # mover el archivo a la ruta destino. Funciona sin sesión interactiva.
    try:
        from pywinauto import Application
    except ImportError:
        return None
    try:
        app = Application(backend="uia").connect(handle=hwnd_dlg)
        dlg = app.window(handle=hwnd_dlg)
    except Exception:
        return None

    filename = None
    try:
        for control in dlg.descendants(control_type="Edit"):
            try:
                label = (control.element_info.name or "").lower()
                if "file name" in label or "nombre" in label:
                    filename = (control.get_value() or control.window_text() or "").strip()
                    break
            except Exception:
                continue
    except Exception:
        pass
    if not filename:
        return None

    if not os.path.splitext(filename)[1]:
        ext = None
        try:
            for control in dlg.descendants(control_type="ComboBox"):
                try:
                    text = (control.window_text() or "").strip()
                except Exception:
                    continue
                found = re.search(r"\(\*(\.\w+)\)", text)
                if found:
                    ext = found.group(1)
                    break
        except Exception:
            pass
        filename = filename + (ext or ".xlsx")

    folder = _dialog_current_folder_win32(hwnd_dlg) or _default_sap_save_folder()
    if not folder:
        return None
    return folder, filename

def _press_save(hwnd_dlg):
    # Presiona "Guardar" en el diálogo sin usar el teclado (funciona sin sesión interactiva)
    try:
        from pywinauto import Application
        dlg = Application(backend="uia").connect(handle=hwnd_dlg).window(handle=hwnd_dlg)
        for control in dlg.descendants(control_type="Button"):
            try:
                if control.window_text().strip().lower() in ("save", "guardar"):
                    control.invoke()
                    return True
            except Exception:
                continue
    except Exception:
        pass
    try:
        save_button = _find_button_by_text(hwnd_dlg, ("save", "guardar")) or _get_dlg_item(hwnd_dlg, 1)
        if save_button:
            win32gui.PostMessage(save_button, win32con.BM_CLICK, 0, 0)
            return True
    except Exception:
        pass
    return False

def _wait_for_new_file(path, since, timeout, poll=2):
    deadline = time.time() + timeout
    last_size = None
    while time.time() < deadline:
        try:
            if os.path.exists(path) and os.path.getsize(path) > 0 and os.path.getmtime(path) + 2 >= since:
                size = os.path.getsize(path)
                if last_size == size:
                    return path
                last_size = size
        except OSError:
            pass
        time.sleep(poll)
    return None

def _copy_with_retry(src, dst, attempts=8):
    import shutil as _shutil
    for _ in range(attempts):
        try:
            _shutil.copy2(src, dst)
            return True
        except OSError:
            time.sleep(1)
    return False

def _save_windows_dialog_to_target(hwnd_dlg, output_file):
    # Guarda el archivo del diálogo de Windows directamente en la ruta destino.
    # Estrategia principal (sin teclado, funciona sin sesión interactiva): se deja el
    # nombre por defecto del diálogo, se presiona Guardar, se cierra la app que SAP
    # abre automáticamente y se COPIA el archivo a la ruta destino (sin borrar el
    # original para no dejar colgado a SAP si aún lo está abriendo).
    if _is_modern_save_dialog(hwnd_dlg):
        defaults = _read_save_dialog_defaults(hwnd_dlg)
        if defaults:
            folder, default_name = defaults
            default_file = os.path.join(folder, default_name)
            logger.info(f"El diálogo propone guardar como: {default_file}")
            try:
                if os.path.exists(default_file):
                    os.remove(default_file)
                    logger.info("Se eliminó el archivo por defecto anterior para evitar la confirmación.")
            except Exception as e:
                logger.warning(f"No se pudo eliminar el archivo por defecto del diálogo: {e}")
            pressed_at = time.time()
            if _press_save(hwnd_dlg):
                _confirm_windows_overwrite(hwnd_dlg)
                found = _wait_for_new_file(default_file, pressed_at - 5, timeout=90)
                if found:
                    time.sleep(2)  # Dar tiempo a que SAP abra el archivo con la app asociada
                    # Copiar primero (el archivo ya tiene tamaño estable) para no
                    # depender de que el cierre de Excel/ventana responda.
                    copied = _copy_with_retry(default_file, output_file)
                    if not copied:
                        logger.warning(
                            "No se pudo copiar el archivo aún; se intenta cerrar "
                            "Excel/ventana y reintentar la copia..."
                        )
                    _close_exported_excel_file(default_file)
                    _close_app_windows_for_file(default_file)
                    if not copied:
                        copied = _copy_with_retry(default_file, output_file)
                    if copied:
                        logger.info(f"Archivo copiado a la ruta destino: {output_file}")
                        return True
                    logger.error("No se pudo copiar el archivo generado a la ruta destino.")
                    return False
            logger.warning("No apareció el archivo por defecto del diálogo; se intentará escribir la ruta.")

    # Respaldo: escribir la ruta completa en el campo de nombre (requiere sesión interactiva)
    _fill_windows_save_dialog(hwnd_dlg, output_file)
    _confirm_windows_overwrite(hwnd_dlg)
    return True

def _move_previous_output(output_file, previous_file):
    # Aparta el archivo anterior (respaldo temporal) para que Windows no pida
    # confirmar la sobrescritura al exportar
    try:
        if os.path.exists(previous_file):
            os.remove(previous_file)
        if os.path.exists(output_file):
            os.replace(output_file, previous_file)
            logger.info(f"Archivo anterior apartado temporalmente: {previous_file}")
            return True
    except Exception as e:
        logger.warning(f"No se pudo apartar el archivo anterior ({e}); se continuará sin respaldo.")
    return False

def _close_exported_excel_file(file_path, timeout=8):
    # SAP abre Excel automáticamente con el archivo exportado; se cierra para que no
    # quede bloqueado (otro proceso lo lee y la siguiente ejecución lo reemplaza).
    #
    # Las llamadas COM a Excel pueden bloquearse indefinidamente si Excel muestra
    # un diálogo (autosave/OneDrive "closing file", archivo en uso, etc.), dejando
    # la extracción SAP colgada y la sesión SAP abierta en la transacción. Por eso
    # el cierre se ejecuta en un hilo con timeout: si no responde, se continúa.
    def _close_com():
        excel = win32com.client.GetObject(Class="Excel.Application")
        try:
            excel.DisplayAlerts = False
        except Exception:
            pass
        target = os.path.basename(file_path).lower()
        closed_any = False
        for index in range(excel.Workbooks.Count, 0, -1):
            try:
                book = excel.Workbooks(index)
                if os.path.basename(book.FullName).lower() == target:
                    book.Close(SaveChanges=False)
                    closed_any = True
            except Exception:
                continue
        try:
            if excel.Workbooks.Count == 0:
                excel.Quit()
        except Exception:
            pass
        return closed_any

    try:
        result = _run_with_timeout(_close_com, timeout)
    except Exception as e:
        logger.warning(f"No se pudo cerrar el Excel del archivo exportado: {e}")
        return
    if result == "timeout":
        logger.warning(
            f"El cierre de Excel por COM excedió {timeout} s (posible diálogo de "
            f"autosave/OneDrive); no se espera a Excel y se continúa."
        )
        return
    if result:
        logger.info("Se cerró el Excel abierto automáticamente por SAP.")

def _process_image_name(pid):
    # Devuelve la ruta del ejecutable de un PID (Windows), o "" si no se puede.
    try:
        PROCESS_QUERY_LIMITED_INFORMATION = 0x1000
        kernel32 = ctypes.windll.kernel32
        handle = kernel32.OpenProcess(PROCESS_QUERY_LIMITED_INFORMATION, False, int(pid))
        if not handle:
            return ""
        try:
            buf = ctypes.create_unicode_buffer(1024)
            size = wintypes.DWORD(len(buf))
            if kernel32.QueryFullProcessImageNameW(handle, 0, buf, ctypes.byref(size)):
                return buf.value
        finally:
            kernel32.CloseHandle(handle)
    except Exception:
        pass
    return ""


def _excel_pids_for_file(file_path):
    # PIDs de Excel con ventanas abiertas que correspondan al archivo exportado
    # (p. ej. "export.XLSX - Saving..." o "export.XLSX - Excel").
    name = os.path.basename(file_path).lower()
    default_name = "export.xlsx"
    pids = set()

    def enum_callback(hwnd, _):
        try:
            if not win32gui.IsWindowVisible(hwnd):
                return True
            title = (win32gui.GetWindowText(hwnd) or "").strip().lower()
            if (name and name in title) or default_name in title:
                _, pid = win32process.GetWindowThreadProcessId(hwnd)
                if pid and _process_image_name(pid).lower().endswith("excel.exe"):
                    pids.add(pid)
        except Exception:
            pass
        return True

    try:
        win32gui.EnumWindows(enum_callback, None)
    except Exception:
        pass
    return pids


def _close_app_windows_for_file(file_path, timeout=12):
    # SAP abre automáticamente el archivo exportado con la aplicación asociada. En los
    # equipos sin Excel se abre con otra app (p. ej. Notepad) o aparece el diálogo
    # "Elegir una aplicación": se cierran esas ventanas para no dejar el archivo bloqueado.
    # También se cierran restos con el nombre por defecto "export.xlsx" que SAP usa si el
    # guardado no tomó la ruta indicada.
    #
    # Si es Excel y tiene un diálogo modal (autosave/OneDrive "Refresh Needed",
    # "closing file", etc.) el WM_CLOSE no lo cierra; al agotar el tiempo se
    # fuerza el cierre únicamente del proceso Excel que abrió el export.
    name = os.path.basename(file_path).lower()
    default_name = "export.xlsx"
    dialogo_claves = (
        "select an app",
        "abrir con",
        "open with",
        "how do you want to open",
        "cómo quieres abrir",
        "selecciona una aplicaci",
    )
    deadline = time.time() + timeout
    closed_titles = []
    target_pids = set()
    while time.time() < deadline:
        matches = []
        file_pids = _excel_pids_for_file(file_path)
        target_pids |= file_pids

        def enum_callback(hwnd, _):
            try:
                if not win32gui.IsWindowVisible(hwnd):
                    return True
                title = (win32gui.GetWindowText(hwnd) or "").strip()
                lower = title.lower()
                if name and name in lower:
                    matches.append((hwnd, title))
                elif default_name in lower:
                    matches.append((hwnd, title))
                elif ".xlsx" in lower and any(key in lower for key in dialogo_claves):
                    matches.append((hwnd, title))
            except Exception:
                pass
            return True

        try:
            win32gui.EnumWindows(enum_callback, None)
        except Exception:
            pass

        for hwnd, title in matches:
            try:
                win32gui.PostMessage(hwnd, win32con.WM_CLOSE, 0, 0)
                closed_titles.append(title)
            except Exception:
                pass

        # Cerrar también los diálogos modales (p. ej. "Refresh Needed") de esos
        # mismos procesos Excel enviándoles WM_CLOSE.
        if file_pids:
            def enum_pid_windows(hwnd, _):
                try:
                    if win32gui.IsWindowVisible(hwnd):
                        _, pid = win32process.GetWindowThreadProcessId(hwnd)
                        if pid in file_pids:
                            win32gui.PostMessage(hwnd, win32con.WM_CLOSE, 0, 0)
                except Exception:
                    pass
                return True
            try:
                win32gui.EnumWindows(enum_pid_windows, None)
            except Exception:
                pass

        if closed_titles and not matches and not file_pids:
            break
        time.sleep(0.5)

    # Si el proceso Excel sigue vivo (diálogo modal/OneDrive), forzar cierre.
    for pid in list(target_pids):
        if _process_image_name(pid).lower().endswith("excel.exe"):
            try:
                subprocess.run(
                    ["taskkill", "/F", "/PID", str(pid), "/T"],
                    capture_output=True, text=True, timeout=10,
                )
                logger.warning(
                    f"Se forzó el cierre del proceso Excel (PID {pid}) que quedó "
                    f"abierto con el archivo exportado."
                )
            except Exception as e:
                logger.warning(f"No se pudo forzar el cierre de Excel (PID {pid}): {e}")

    if closed_titles:
        logger.info(f"Se cerró la ventana que abrió el archivo exportado: {closed_titles[0]!r}")

def _restore_previous_output(previous_file, output_file):
    # Si la exportación falló, se restaura el archivo anterior para no perder el respaldo
    try:
        if os.path.exists(previous_file) and not os.path.exists(output_file):
            os.replace(previous_file, output_file)
            logger.warning("La exportación no generó archivo nuevo; se restauró el archivo anterior.")
    except Exception as e:
        logger.error(f"No se pudo restaurar el archivo anterior {previous_file}: {e}")

def _refresh_sap_session(session=None):
    # El export a Excel invalida la referencia COM de la sesión de SAP Scripting
    # ("Object is not connected to server") aunque la sesión siga viva en SAP GUI:
    # se re-adquiere una referencia nueva para continuar trabajando.
    session_name = None
    try:
        session_name = session.Name
    except Exception:
        pass

    application = win32com.client.GetObject("SAPGUI").GetScriptingEngine
    target_connection = os.getenv("SAP_CONNECTION")
    fallback = None
    preferred = []
    for connection in application.Children:
        try:
            description = connection.Description
        except Exception:
            description = None
        try:
            sessions = list(connection.Children)
        except Exception:
            continue
        for candidate in sessions:
            if fallback is None:
                fallback = candidate
            if target_connection and description == target_connection:
                preferred.append(candidate)
                try:
                    if session_name and candidate.Name == session_name:
                        return candidate
                except Exception:
                    continue
    if preferred:
        return preferred[-1]  # la sesión más reciente de la conexión del agente
    if fallback is not None:
        return fallback
    raise RuntimeError("No hay ninguna sesión de SAP disponible.")

def _select_spreadsheet_menu(session):
    # Inicia la exportación de la lista actual a Excel: primero se intenta Shift+F9
    # (acceso directo de SAP GUI a List > Export > Spreadsheet) y, si no está
    # disponible, la ruta de menú. Se ejecuta en un hilo aparte porque en SAP GUI 8
    # la llamada puede quedarse bloqueada hasta que el diálogo modal de Windows
    # se cierre. Cada hilo que usa COM debe inicializar su propio apartamento.
    try:
        pythoncom.CoInitialize()
    except Exception:
        pass
    try:
        try:
            session.findById("wnd[0]").sendVKey(21)  # Shift+F9: exportar a Spreadsheet
        except Exception:
            _select_spreadsheet_menu_run(session)
    except Exception:
        try:
            # Reintento con una referencia COM creada en este mismo hilo
            sapgui = win32com.client.GetObject("SAPGUI")
            sess = sapgui.GetScriptingEngine.Children(0).Children(0)
            try:
                sess.findById("wnd[0]").sendVKey(21)
            except Exception:
                _select_spreadsheet_menu_run(sess)
        except Exception as e:
            logger.warning(f"No se pudo iniciar la exportación a Excel desde SAP: {e}")
    finally:
        try:
            pythoncom.CoUninitialize()
        except Exception:
            pass

def _select_spreadsheet_menu_run(session):
    if not _select_menu_item_by_text(session, "wnd[0]/mbar/menu[0]/menu[3]", "Spreadsheet"):
        session.findById("wnd[0]/mbar/menu[0]/menu[3]/menu[1]").select()

def _run_with_timeout(fn, timeout):
    # Ejecuta fn() en un hilo aparte y espera hasta timeout segundos.
    # Devuelve el resultado de fn(), o "timeout" si sigue bloqueada
    # (p.ej. una llamada a SAP GUI Scripting bloqueada por un diálogo modal).
    result = {}

    def runner():
        try:
            pythoncom.CoInitialize()
        except Exception:
            pass
        try:
            result["value"] = fn()
        except Exception as e:
            result["error"] = e
        finally:
            try:
                pythoncom.CoUninitialize()
            except Exception:
                pass

    thread = threading.Thread(target=runner, daemon=True)
    thread.start()
    thread.join(timeout)
    if thread.is_alive():
        return "timeout"
    if "error" in result:
        raise result["error"]
    return result.get("value")

def _export_via_sap_dialogs(session, out_dir, out_name):
    # Flujo para SAP GUI clásico: diálogos de SAP ("Select Spreadsheet" y archivo).
    # Devuelve True si el guardado se inició correctamente.
    _select_spreadsheet_format(session)
    if not _wait_for_save_dialog(session, timeout=10):
        return False
    session.findById("wnd[1]/usr/ctxtDY_PATH").text = out_dir
    logger.info(f"Guardando en (diálogo SAP): {os.path.join(out_dir, out_name)}")
    session.findById("wnd[1]/usr/ctxtDY_FILENAME").text = out_name
    try:
        session.findById("wnd[1]/usr/chkSCR-EXEC").selected = False  # No abrir Excel al finalizar
    except Exception:
        pass
    session.findById("wnd[1]/tbar[0]/btn[11]").press() # Replace (Sobrescribir si existe)
    return True

def export_sap_report_to_file(session, output_file, timeout=180):
    # Exporta la lista ALV actual a un archivo Excel real usando List > Export > Spreadsheet.
    # OJO: mientras hay un diálogo modal abierto (el "Guardar como" nativo de Windows),
    # las llamadas a SAP GUI Scripting quedan bloqueadas; por eso no se debe llamar a
    # session.findById() hasta que el diálogo se resuelva.
    output_file = os.path.abspath(output_file)
    out_dir = os.path.dirname(output_file)
    out_name = os.path.basename(output_file)

    logger.info(f"Exportando reporte a Excel (Spreadsheet): {output_file}...")

    # List > Export > Spreadsheet... Se lanza en segundo plano porque la llamada a
    # SAP puede quedar bloqueada hasta que el diálogo modal de Windows se cierre.
    threading.Thread(target=_select_spreadsheet_menu, args=(session,), daemon=True).start()
    time.sleep(2)

    previous_file = output_file + ".previo"
    moved_previous = False
    export_started = None

    # 1) Esperar el diálogo nativo de Windows usando solo Win32 (sin tocar SAP).
    #    La exportación puede tardar varios minutos en prepararse antes de mostrarlo.
    hwnd_dlg = _find_windows_save_dialog(timeout=30)

    # 2) Sin diálogo de Windows: probar el flujo clásico de SAP (GUI antiguos).
    #    Se ejecuta en un hilo con timeout por si la sesión está bloqueada.
    if hwnd_dlg is None:
        try:
            classic_done = _run_with_timeout(
                lambda: _export_via_sap_dialogs(session, out_dir, out_name), timeout=25
            )
        except Exception as e:
            logger.warning(f"El flujo clásico de SAP falló: {e}")
            classic_done = None
        if classic_done is True:
            export_started = time.time()
        else:
            # Sesión ocupada preparando la exportación: esperar con más paciencia
            hwnd_dlg = _find_windows_save_dialog(timeout=300)

    # 3) Resolver el diálogo nativo de Windows
    if hwnd_dlg and export_started is None:
        # Se aparta el archivo anterior para que Windows no muestre la confirmación
        # de sobrescritura (el proceso siempre debe sobrescribir)
        moved_previous = _move_previous_output(output_file, previous_file)

        logger.info(f"Guardando en (diálogo Windows): {output_file}")
        export_started = time.time()
        if not _save_windows_dialog_to_target(hwnd_dlg, output_file):
            logger.error("No fue posible guardar el archivo desde el diálogo de Windows.")
            return None
        _confirm_windows_overwrite(hwnd_dlg)

    if export_started is None:
        logger.error("No apareció ningún diálogo de guardado (ni SAP ni Windows).")
        return None

    exported = _wait_for_exported_file(session, output_file, export_started, timeout)

    if exported:
        _close_exported_excel_file(exported)
        _close_app_windows_for_file(exported)

    if moved_previous:
        if exported:
            try:
                os.remove(previous_file)
            except Exception:
                pass
        else:
            _restore_previous_output(previous_file, output_file)
    if exported:
        logger.info(f"Reporte exportado: {exported}")
    else:
        logger.error(f"El archivo Excel no se generó en {timeout} segundos: {output_file}")
    return exported

def _logout_sap_session(session=None, timeout=20):
    # Cierra la sesión SAP (logoff) sin cerrar saplogon.exe. Se ejecuta en un
    # hilo con timeout porque las llamadas COM de SAP también pueden bloquearse
    # si hay un diálogo/modal pendiente.
    def _do_logout():
        sess = session
        try:
            if sess is None:
                raise RuntimeError("Sesión vacía")
            try:
                sess.findById("wnd[0]")
            except Exception:
                sess = _refresh_sap_session(session)
        except Exception:
            sess = _refresh_sap_session(session)
        if sess is None:
            return False
        for _ in range(2):
            try:
                sess.findById("wnd[0]/tbar[0]/btn[3]").press()  # Back (F3)
            except Exception:
                pass
        try:
            sess.findById("wnd[0]/tbar[0]/btn[15]").press()  # Exit (Shift+F3)
        except Exception:
            pass
        try:
            sess.findById("wnd[1]/usr/btnSPOP-OPTION1").press()  # Sí, cerrar sesión
        except Exception:
            pass
        return True

    try:
        result = _run_with_timeout(_do_logout, timeout)
    except Exception as e:
        logger.warning(f"No se pudo cerrar la sesión de SAP: {e}")
        return False
    if result == "timeout":
        logger.warning(f"El cierre de la sesión SAP excedió {timeout} s; se omite.")
        return False
    return bool(result)


def _cleanup_stale_sap_sessions():
    # Logoff de sesiones SAP que hayan quedado abiertas (p. ej. cuando el
    # proceso hijo de extracción se mató por timeout). No cierra SAP Logon.
    if not _sapgui_object_ready():
        return False
    try:
        application = win32com.client.GetObject("SAPGUI").GetScriptingEngine
    except Exception as e:
        logger.warning(f"Limpieza SAP: no se pudo acceder a SAPGUI: {e}")
        return False

    target_connection = os.getenv("SAP_CONNECTION")
    sap_user = (os.getenv("SAP_USER") or "").strip().lower()
    sessions = []
    try:
        for connection in application.Children:
            try:
                description = connection.Description
            except Exception:
                description = None
            if target_connection and description != target_connection:
                continue
            try:
                sessions.extend(list(connection.Children))
            except Exception:
                continue
    except Exception as e:
        logger.warning(f"Limpieza SAP: error enumerando sesiones: {e}")
        return False

    if not sessions:
        logger.info("Limpieza SAP: no había sesiones abiertas que cerrar.")
        return False

    closed = 0
    for sess in sessions:
        try:
            user = (sess.Info.User or "").strip().lower()
        except Exception:
            user = ""
        if sap_user and user != sap_user:
            continue
        if _logout_sap_session(sess, timeout=10):
            closed += 1
    logger.info(f"Limpieza SAP: sesiones cerradas: {closed}/{len(sessions)}.")
    return closed > 0


def extract_sap_report(base_path):
    logger.info("Iniciando extracción de reporte desde SAP...")
    
    # Credenciales y config (idealmente en .env)
    sap_user = os.getenv("SAP_USER")
    sap_password = os.getenv("SAP_PASSWORD")
    sap_connection = os.getenv("SAP_CONNECTION")
    sap_client = os.getenv("SAP_CLIENT", "300")
    sap_lang = os.getenv("SAP_LANGUAGE", "EN")
    session = None
    
    try:
        # Verificar y abrir SAP si es necesario
        if not ensure_sap_running():
            logger.error("No fue posible iniciar SAP Logon.")
            return False

        # Cerrar sesiones SAP huérfanas de corridas anteriores (p. ej. dejadas
        # por un timeout) antes de abrir la conexión nueva.
        try:
            _cleanup_stale_sap_sessions()
        except Exception as e:
            logger.warning(f"No se pudo limpiar sesiones SAP previas: {e}")

        logger.info("Conectando a SAP GUI...")
        SapGuiAuto = win32com.client.GetObject("SAPGUI")
        application = SapGuiAuto.GetScriptingEngine
        
        # Iniciar una nueva conexión
        logger.info(f"Abriendo conexión: {sap_connection}...")
        connection = application.OpenConnection(sap_connection, True)
        session = connection.Children(0)
        
        # Hacer Login
        logger.info("Realizando login...")
        session.findById("wnd[0]/usr/txtRSYST-MANDT").text = sap_client
        session.findById("wnd[0]/usr/txtRSYST-BNAME").text = sap_user
        session.findById("wnd[0]/usr/pwdRSYST-BCODE").text = sap_password
        session.findById("wnd[0]/usr/txtRSYST-LANGU").text = sap_lang
        session.findById("wnd[0]").sendVKey(0) # Enter
        
        # Verificar si hay popup de mensajes (ej. copyright)
        try:
            if session.findById("wnd[1]"):
                session.findById("wnd[1]").sendVKey(0)
        except:
            pass

        # Ir a la transacción
        logger.info("Ejecutando transacción ZSD_POS_1052...")
        session.StartTransaction("ZSD_POS_1052")
        time.sleep(1)
        
        # Cargar Variante CUSA-WF
        logger.info("Cargando variante CUSA-WF...")
        session.findById("wnd[0]").sendVKey(17) # Shift+F5 (Get Variant)
        time.sleep(1)
        session.findById("wnd[1]/usr/txtV-LOW").text = "CUSA-WF"
        session.findById("wnd[1]/usr/txtENAME-LOW").text = "" # Limpiar usuario para buscar globalmente
        session.findById("wnd[1]/tbar[0]/btn[8]").press() # Execute (variante)
        time.sleep(1)
        
        # Ejecutar reporte (Partner Functions = ZA según variante CUSA-WF)
        logger.info("Ejecutando reporte...")
        session.findById("wnd[0]/tbar[1]/btn[8]").press() # Ejecutar F8
        time.sleep(5) # Esperar a que cargue el reporte
        
        # Exportar a Excel (Spreadsheet) -> Customers_SAP.xlsx (proceso WF)
        exported = export_sap_report_to_file(session, os.path.join(base_path, "Customers_SAP.xlsx"))
        if not exported:
            raise RuntimeError("No fue posible exportar el reporte de clientes (Partner Function = ZA) desde SAP.")

        # La referencia COM de la sesión queda desconectada tras el export: re-adquirirla
        session = _refresh_sap_session(session)

        # Segunda ejecución de la transacción con Partner Functions = Z5 -> Customers_SAP_Z5.xlsx
        # (lo consume otro proceso, no el agente WF)
        try:
            logger.info("Regresando a la pantalla de selección para la segunda ejecución...")
            session.findById("wnd[0]/tbar[0]/btn[3]").press() # Back (F3)
            time.sleep(2)
            logger.info("Cambiando Partner Functions a Z5...")
            session.findById("wnd[0]/usr/ctxtP_PARVW-LOW").text = "Z5"
            logger.info("Ejecutando reporte con Partner Functions = Z5...")
            session.findById("wnd[0]/tbar[1]/btn[8]").press() # Ejecutar F8
            time.sleep(5)
            export_sap_report_to_file(session, os.path.join(base_path, "Customers_SAP_Z5.xlsx"))
            session = _refresh_sap_session(session)
            logger.info("Reporte Z5 exportado correctamente.")
        except Exception as e:
            logger.error(f"No se pudo generar el archivo Customers_SAP_Z5.xlsx: {e}")
            send_notification_email(
                f"[ALERTA] {AGENT_NAME} - fallo al extraer reporte Z5 de SAP",
                f"No fue posible extraer el reporte con Partner Functions = Z5 "
                f"(transacción ZSD_POS_1052).\n\n"
                f"Fecha/hora: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n"
                f"Carpeta de datos: {os.path.abspath(base_path)}\n\n"
                f"El archivo Customers_SAP.xlsx (Partner Functions = ZA) sí fue generado y el "
                f"proceso de Wells Fargo continúa. El proceso que consume Customers_SAP_Z5.xlsx "
                f"se verá afectado. Revise el log del agente para más información.\n"
            )
        
        # Hacer logout (mejor esfuerzo: un fallo aquí no debe invalidar una exportación exitosa)
        logger.info("Cerrando sesión en SAP...")
        if not _logout_sap_session(session, timeout=20):
            logger.warning("No se pudo cerrar la sesión de SAP correctamente.")
        
        # SAP GUI debe quedar ABIERTO siempre (requisito del servidor): ya se
        # hizo logout limpio de la sesión SAP y NO se mata saplogon.exe, para
        # que la próxima corrida solo tenga que iniciar sesión con usuario y
        # contraseña (el agente ya no lanza SAP GUI automáticamente).
        logger.info("Se deja SAP Logon abierto (solo se cerró la sesión SAP).")

        logger.info("Extracción completada.")
        return True

    except Exception as e:
        logger.error(f"Error en automatización SAP: {str(e)}")
        # Intentar cerrar (logoff) la sesión SAP que quedó abierta en la
        # transacción para no dejar la siguiente corrida con sesiones colgadas.
        try:
            if session is not None:
                _logout_sap_session(session, timeout=15)
        except Exception as logout_err:
            logger.warning(f"No se pudo cerrar la sesión SAP tras el error: {logout_err}")
        # No se mata saplogon.exe: la premisa es que SAP GUI quede abierto en el
        # servidor. Un fallo de login/exportación no debe tumbar la aplicación.
        logger.warning("SAP Logon se deja abierto; no se cierra el proceso saplogon.exe.")
        return False

def _parse_quoted_concatenated_flatfile(csv_path, encoding):
    # SAP BO puede exportar el FlatFile sin delimitador, con los campos entre comillas:
    #   "Payer Code""Auth""Customer"...
    # Se extraen los valores entre comillas de cada línea.
    rows = []
    with open(csv_path, "r", encoding=encoding, errors="replace", newline="") as f:
        for line in f:
            line = line.rstrip("\r\n")
            if not line:
                continue
            fields = re.findall(r'"([^"]*)"', line)
            if fields:
                rows.append(fields)
    if len(rows) < 2:
        return None
    header = rows[0]
    if "Auth" not in header:
        return None
    width = len(header)
    data = [row for row in rows[1:] if len(row) == width]
    return pd.DataFrame(data, columns=header)

def read_flatfile_csv(csv_path):
    # Lee el FlatFile.csv y devuelve (DataFrame, layout, encoding), o (None, None, None).
    # Soporta el CSV estándar (separado por comas) y el formato de SAP BO sin delimitador.
    encodings = ("utf-8-sig", "utf-8", "cp1252", "latin-1")
    for enc in encodings:
        try:
            df = pd.read_csv(csv_path, dtype={"Auth": str}, encoding=enc)
        except UnicodeDecodeError:
            logger.warning(f"No se pudo leer el FlatFile con codificación {enc}. Probando la siguiente...")
            continue
        except pd.errors.EmptyDataError:
            return pd.DataFrame(), "comma", enc
        except Exception as e:
            logger.warning(f"Error leyendo el FlatFile con codificación {enc}: {e}")
            continue

        if "Auth" in df.columns:
            if enc != "utf-8-sig":
                logger.info(f"FlatFile leído con codificación {enc} (CSV estándar).")
            return df, "comma", enc

        # El CSV estándar no encontró la columna Auth: probar el formato de SAP BO
        df_quoted = _parse_quoted_concatenated_flatfile(csv_path, enc)
        if df_quoted is not None:
            logger.info(f"FlatFile leído con codificación {enc} (formato SAP BO sin delimitador).")
            return df_quoted, "quoted", enc
    return None, None, None

def write_flatfile_csv(df, csv_path, layout, encoding="utf-8"):
    # Guarda el FlatFile preservando el formato del archivo original
    if layout == "quoted":
        lines = ['"' + '""'.join(str(col).replace('"', " ") for col in df.columns) + '"']
        for row in df.itertuples(index=False, name=None):
            fields = []
            for value in row:
                try:
                    empty = pd.isna(value)
                except Exception:
                    empty = False
                text = "" if empty else str(value)
                fields.append(text.replace('"', " "))  # las comillas romperían el formato
            lines.append('"' + '""'.join(fields) + '"')
        with open(csv_path, "w", encoding=encoding, errors="replace", newline="") as f:
            f.write("\r\n".join(lines) + "\r\n")
    else:
        df.to_csv(csv_path, index=False, quoting=1) # quoting=1 (QUOTE_ALL)

EXCEL_EPOCH = datetime(1899, 12, 30)
# Rango plausible de seriales Excel para Due Date (1947-2064 aprox.).
# Se limita la conversión automática a la columna "Due Date" para no
# alterar importes u otros códigos numéricos que coincidan en rango.
EXCEL_SERIAL_MIN = 20000
EXCEL_SERIAL_MAX = 60000

def _format_mmddyyyy(dt):
    # Formato M/D/YYYY sin ceros a la izquierda, como lo muestra el
    # FlatFile OK (p. ej. "9/30/2026", "11/8/2026").
    return f"{dt.month}/{dt.day}/{dt.year}"

def _excel_serial_to_mmddyyyy(serial):
    # Convierte un serial de Excel (días desde 1899-12-30) a M/D/YYYY.
    # Devuelve None si está fuera del rango plausible de Due Date.
    try:
        days = int(float(serial))
    except Exception:
        return None
    if not (EXCEL_SERIAL_MIN <= days <= EXCEL_SERIAL_MAX):
        return None
    try:
        frac = float(serial) - days
    except Exception:
        frac = 0
    try:
        dt = EXCEL_EPOCH + pd.Timedelta(days=days, seconds=round(frac * 86400))
    except Exception:
        dt = EXCEL_EPOCH + pd.Timedelta(days=days)
    return _format_mmddyyyy(dt)

def _normalize_due_date_text(text):
    # Normaliza un texto ya convertido de la columna Due Date:
    # seriales ("46341", "46341.0") -> M/D/YYYY; fechas con "/" o "-"
    # se reformatean a M/D/YYYY; lo demás se deja intacto.
    s = str(text).strip()
    if not s:
        return ""
    if "/" in s or "-" in s:
        # Ya parece fecha: intentar normalizar a M/D/YYYY sin ceros.
        m = re.fullmatch(r"(\d{1,4})\s*/\s*(\d{1,2})\s*/\s*(\d{2,4})(?:\s+\d{1,2}:\d{2}(:\d{2})?)?", s)
        if m:
            a, b, c = int(m.group(1)), int(m.group(2)), int(m.group(3))
            if c < 100:
                c += 2000
            # Si el primer grupo es año (YYYY/M/D), reordenar a M/D/YYYY.
            if a > 31 and len(m.group(1)) == 4:
                year, month, day = a, b, c
            else:
                month, day, year = a, b, c
            try:
                return _format_mmddyyyy(datetime(year, month, day))
            except ValueError:
                return s
        m = re.fullmatch(r"(\d{4})-(\d{1,2})-(\d{1,2})(?:[T ]\d{1,2}:\d{2}(:\d{2})?)?", s)
        if m:
            try:
                return _format_mmddyyyy(datetime(int(m.group(1)), int(m.group(2)), int(m.group(3))))
            except ValueError:
                return s
        m = re.fullmatch(r"(\d{1,2})-(\d{1,2})-(\d{4})", s)
        if m:
            try:
                return _format_mmddyyyy(datetime(int(m.group(3)), int(m.group(1)), int(m.group(2))))
            except ValueError:
                return s
        return s
    # Posible serial como texto ("46341", "46341.0")
    try:
        num = float(s.replace(",", ""))
    except Exception:
        return s
    if num.is_integer() or True:
        converted = _excel_serial_to_mmddyyyy(num)
        if converted is not None:
            return converted
    return s

def _flatfile_excel_cell(value, is_due_date=False):
    # Normaliza una celda del Excel de SAP BO a texto plano (como la leía el CSV):
    # vacíos -> "", fechas -> M/D/YYYY, flotantes enteros -> sin ".0".
    # Los seriales numéricos de Excel en la columna Due Date (p. ej. 46341)
    # se convierten a M/D/YYYY; en otras columnas se dejan como número.
    if value is None:
        return ""
    try:
        if pd.isna(value):
            return ""
    except Exception:
        pass
    if isinstance(value, (datetime, pd.Timestamp)):
        try:
            return _format_mmddyyyy(value)
        except Exception:
            return value.strftime("%m/%d/%Y")
    if isinstance(value, (int, float)):
        if is_due_date:
            converted = _excel_serial_to_mmddyyyy(value)
            if converted is not None:
                return converted
        if isinstance(value, float) and value.is_integer():
            return str(int(value))
        return str(value).strip()
    text = str(value).strip()
    if is_due_date and text:
        return _normalize_due_date_text(text)
    return text

def read_flatfile_excel(xlsx_path):
    # Lee el FlatFile en formato Excel (SAP BO) y devuelve un DataFrame de texto
    # con las mismas columnas del CSV (Payer Code, Auth, ...). Devuelve None si
    # no se identifica la fila de encabezados (debe contener "Auth").
    last_error = None
    raw = None
    for attempt in range(3):
        for engine in (None, "openpyxl", "xlrd"):
            try:
                read_kwargs = {} if engine is None else {"engine": engine}
                raw = pd.read_excel(xlsx_path, header=None, dtype=object, **read_kwargs)
                break
            except Exception as e:
                last_error = e
        if raw is not None:
            break
        time.sleep(3)
    if raw is None:
        logger.error(f"No se pudo leer el Excel de entrada {xlsx_path}: {last_error}")
        return None

    header_idx = None
    for idx in range(min(len(raw), 20)):
        values = [str(v).strip() if pd.notna(v) else "" for v in raw.iloc[idx]]
        if "Auth" in values:
            header_idx = idx
            break
    if header_idx is None:
        logger.error(f"No se encontró la columna 'Auth' en las primeras filas de {xlsx_path}.")
        return None

    header = [str(v).strip() if pd.notna(v) else "" for v in raw.iloc[header_idx]]
    data = raw.iloc[header_idx + 1:].copy()
    data.columns = list(range(len(header)))
    due_date_positions = {
        idx for idx, name in enumerate(header)
        if str(name).strip().lower() == "due date"
    }
    df = pd.DataFrame(
        [
            [_flatfile_excel_cell(v, is_due_date=(idx in due_date_positions)) for idx, v in enumerate(row)]
            for row in data.itertuples(index=False, name=None)
        ],
        columns=header,
    )
    # Segunda pasada de seguridad: si algún serial llegó como texto
    # (p. ej. "46341"), convertirlo también a M/D/YYYY.
    for col in [c for c in df.columns if str(c).strip().lower() == "due date"]:
        df[col] = df[col].apply(
            lambda v: _normalize_due_date_text(v) if str(v).strip() else v
        )
    # Eliminar filas totalmente vacías y columnas sin encabezado
    df = df.loc[:, [c for c in df.columns if str(c).strip() != ""]]
    df = df[(df.astype(str) != "").any(axis=1)].reset_index(drop=True)
    logger.info(f"Excel de entrada leído: {len(df)} filas de información.")
    return df

def _detect_sap_columns_without_header(raw, required_columns):
    # El export "Spreadsheet" de SAP GUI 8 no incluye la fila de encabezados: solo datos.
    # Se detectan las columnas por su contenido, usando como pista el layout conocido
    # del reporte (Customer=2, Name 1=4, Terms Paym=29).
    sample = raw.iloc[: min(len(raw), 500)]

    def column_values(idx):
        return [str(v).strip() for v in sample.iloc[:, idx].tolist() if pd.notna(v)]

    # Customer: códigos con relleno de SAP ("00" + 8 dígitos)
    customer_col = None
    best_ratio = 0.0
    for idx in range(raw.shape[1]):
        values = column_values(idx)
        if len(values) < 5:
            continue
        hits = sum(1 for v in values if re.fullmatch(r"00\d{8}", v))
        ratio = hits / len(values)
        if ratio > best_ratio:
            best_ratio = ratio
            customer_col = idx
    if customer_col is None or best_ratio < 0.5:
        # Pista de layout: columna 2
        values = [str(v).strip() for v in raw.iloc[:, 2].tolist() if pd.notna(v)] if raw.shape[1] > 2 else []
        hits = sum(1 for v in values if re.fullmatch(r"\d{8,10}", v))
        if values and hits / len(values) >= 0.5:
            customer_col = 2
            best_ratio = hits / len(values)
    if customer_col is None:
        return None

    # El resto de columnas se ubican respecto a Customer según el layout del reporte
    offsets = {"Name 1": 2, "Terms Paym": 27}
    detected = {"Customer": customer_col}
    for name in required_columns:
        if name == "Customer":
            continue
        offset = offsets.get(name)
        idx = customer_col + offset if offset is not None else None
        if idx is not None and 0 <= idx < raw.shape[1]:
            detected[name] = idx

    if "Terms Paym" in required_columns and "Terms Paym" not in detected:
        # Búsqueda de respaldo: columna con valores tipo C030 / C008
        best_ratio = 0.0
        for idx in range(raw.shape[1]):
            values = column_values(idx)
            if len(values) < 5:
                continue
            hits = sum(1 for v in values if re.fullmatch(r"[A-Z]\d{3}", v))
            ratio = hits / len(values)
            if ratio > best_ratio:
                best_ratio = ratio
                detected["Terms Paym"] = idx
        if best_ratio < 0.5:
            detected.pop("Terms Paym", None)

    logger.info(f"Columnas detectadas sin encabezado: {detected} (layout del reporte SAP)")
    return detected

def read_sap_report_excel(excel_path, required_columns):
    # Lee el Excel exportado de SAP (Spreadsheet). Devuelve un DataFrame con las columnas
    # requeridas, o None si no es posible identificarlas.
    last_error = None
    raw = None
    for attempt in range(3):
        # Se prueban los engines por si el contenido no coincide con la extensión del archivo
        for engine in (None, "openpyxl", "xlrd"):
            try:
                read_kwargs = {} if engine is None else {"engine": engine}
                raw = pd.read_excel(excel_path, header=None, dtype=object, **read_kwargs)
                break
            except Exception as e:
                last_error = e
        if raw is not None:
            break
        time.sleep(3)
    if raw is None:
        raise last_error

    # Caso 1: el archivo trae la fila de encabezados (formatos anteriores)
    header_idx = None
    for idx in range(min(len(raw), 200)):
        values = [str(v).strip() if pd.notna(v) else "" for v in raw.iloc[idx]]
        if all(col in values for col in required_columns):
            header_idx = idx
            break

    if header_idx is not None:
        df = raw.iloc[header_idx + 1:].copy()
        df.columns = [str(v).strip() if pd.notna(v) else "" for v in raw.iloc[header_idx]]
        return df.dropna(how="all")

    # Caso 2: el export moderno viene sin encabezados: se detectan las columnas por contenido
    detected = _detect_sap_columns_without_header(raw, required_columns)
    if detected is None:
        return None

    data = raw.dropna(how="all").reset_index(drop=True)
    result = pd.DataFrame()
    for name in required_columns:
        idx = detected.get(name)
        if idx is None:
            result[name] = ""
        else:
            result[name] = data.iloc[:, idx].values
    return result.dropna(how="all")

def resolve_sap_excel_path(base_path, filename):
    # SAP/Excel pueden guardar el reporte con extensión .xlsx o .xls: se resuelve cuál existe
    expected = os.path.join(base_path, filename)
    if os.path.exists(expected):
        return expected
    base = os.path.splitext(expected)[0]
    for candidate in (base + ".xlsx", base + ".xls"):
        if os.path.exists(candidate):
            logger.info(f"Archivo exportado de SAP encontrado: {candidate}")
            return candidate
    return expected

def resolve_maestro_file_name():
    # Nombre canonico del archivo Maestro Clientes: lo usa el merge para escribirlo
    # y Upload EasyRoute para leerlo, para que nunca queden desincronizados.
    return (os.getenv("CUSTOMER_MERGE_OUTPUT_FILE_NAME", "").strip()
            or os.getenv("MAESTRO_FILE_NAME", "").strip()
            or os.getenv("OUTPUT_FILE_NAME", "").strip()
            or "Maestro Clientes (Pre) {date}.xlsx")

def get_transformation_folder(base_path):
    # Las transformaciones (Maestro Clientes / Upload EasyRoute) corren sobre
    # SOURCE_FOLDER del .env si esta definida; si no, sobre la carpeta de datos WF.
    folder = os.getenv("SOURCE_FOLDER", "").strip()
    if not folder:
        return base_path
    if os.path.normcase(os.path.abspath(folder)) == os.path.normcase(os.path.abspath(base_path)):
        return base_path
    return folder

def sync_sap_files_for_transform(base_path, target_folder):
    # Copia los Customers_SAP*.xlsx recien extraidos hacia la carpeta de las
    # transformaciones cuando esta es distinta de DATA_PATH (asi el merge y el
    # Upload EasyRoute siempre usan la extraccion mas reciente del dia).
    if target_folder == base_path:
        return
    try:
        os.makedirs(target_folder, exist_ok=True)
    except Exception as e:
        logger.warning(f"[TRANSFORM] No se pudo crear {target_folder}: {e}")
        return
    for fname in (os.getenv("CUSTOMER_MERGE_BASE_FILE_NAME", "Customers_SAP.xlsx").strip(),
                  os.getenv("CUSTOMER_MERGE_Z5_FILE_NAME", "Customers_SAP_Z5.xlsx").strip()):
        src = resolve_sap_excel_path(base_path, fname)
        if not os.path.isfile(src):
            logger.warning(f"[TRANSFORM] No existe {src} para copiar; se omite.")
            continue
        dst = os.path.join(target_folder, os.path.basename(src))
        try:
            shutil.copy2(src, dst)
            logger.info(f"[TRANSFORM] Copiado {src} -> {dst}")
        except Exception as e:
            logger.warning(f"[TRANSFORM] No se pudo copiar {src} a {dst}: {e}")

def cleanup_data_path(base_path, keep_path, preserve_customers=False):
    # Al final del proceso exitoso, DATA_PATH debe quedar solo con el ZIP de salida:
    # se eliminan los Customers_SAP*.xlsx (ya copiados a SOURCE_FOLDER) y restos.
    # Si SOURCE_FOLDER == DATA_PATH no se borran (son los mismos archivos).
    # Con preserve_customers=True (extraccion SAP fallida) NO se eliminan los
    # Customers_SAP*: son la informacion mas reciente disponible y NO quedaron
    # copiados en SOURCE_FOLDER, asi que borrarlos perderia la copia mas nueva.
    if get_transformation_folder(base_path) == base_path:
        logger.info("SOURCE_FOLDER coincide con DATA_PATH: no se eliminan archivos intermedios.")
        return
    candidates = set()
    for env_key, default in (
        ("CUSTOMER_MERGE_BASE_FILE_NAME", "Customers_SAP.xlsx"),
        ("CUSTOMER_MERGE_Z5_FILE_NAME", "Customers_SAP_Z5.xlsx"),
    ):
        candidates.add(os.getenv(env_key, default).strip() or default)
    candidates.update({
        "Customers_SAP.xlsx", "Customers_SAP.xls",
        "Customers_SAP.xlsx.previo",
        "Customers_SAP_Z5.xlsx", "Customers_SAP_Z5.xls",
        "Customers_SAP_Z5.xlsx.previo",
        "FlatFile.csv",
    })
    keep_abs = os.path.abspath(keep_path)
    for name in sorted(candidates):
        if not name:
            continue
        if preserve_customers and name.startswith("Customers_SAP"):
            logger.info(f"Extracción SAP fallida: se conserva {name} en DATA_PATH (información más reciente disponible).")
            continue
        path = os.path.join(base_path, name)
        if os.path.abspath(path) == keep_abs:
            continue
        try:
            if os.path.isfile(path):
                os.remove(path)
                logger.info(f"Archivo intermedio eliminado de DATA_PATH: {name}")
        except Exception as e:
            logger.warning(f"No se pudo eliminar {path}: {e}")

def run_customers_master_merge(base_path):
    # Genera el "Maestro Clientes" combinando Customers_SAP.xlsx + Customers_SAP_Z5.xlsx.
    # Delega en el agente de C:\AIWorkspace\Customers Master Data; un fallo aqui NO
    # interrumpe el proceso de Wells Fargo, solo genera alerta por correo.
    if os.getenv("CUSTOMER_MERGE_ENABLED", "true").strip().lower() not in ("1", "true", "yes"):
        logger.info("Merge de Maestro Clientes deshabilitado (CUSTOMER_MERGE_ENABLED=false).")
        return True

    # Por defecto usa la copia local (customers_agent.py en este mismo repo)
    agent_dir = os.getenv("CUSTOMER_MERGE_AGENT_PATH", "").strip() or os.path.dirname(os.path.abspath(__file__))
    script = os.path.join(agent_dir, "customers_agent.py")
    if not os.path.isfile(script):
        msg = f"No se encontro el agente de merge en {script}"
        logger.error(msg)
        send_transformation_email(
            f"[ALERTA] {AGENT_NAME} - fallo al generar Maestro Clientes",
            f"{msg}\n\nFecha/hora: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n"
        )
        return False

    target_folder = get_transformation_folder(base_path)
    sync_sap_files_for_transform(base_path, target_folder)
    env = os.environ.copy()
    env["SOURCE_FOLDER"] = target_folder
    env["BASE_FILE_NAME"] = os.getenv("CUSTOMER_MERGE_BASE_FILE_NAME", "Customers_SAP.xlsx")
    env["Z5_FILE_NAME"] = os.getenv("CUSTOMER_MERGE_Z5_FILE_NAME", "Customers_SAP_Z5.xlsx")
    env["OUTPUT_FILE_NAME"] = resolve_maestro_file_name()
    env.pop("OUTPUT_BASE_NAME", None)

    logger.info("Generando Maestro Clientes (merge SAP + Z5)...")
    try:
        result = subprocess.run(
            [sys.executable, script],
            cwd=agent_dir, capture_output=True, text=True, timeout=1800, env=env,
        )
    except Exception as e:
        logger.error(f"No se pudo ejecutar el agente de merge: {e}")
        send_transformation_email(
            f"[ALERTA] {AGENT_NAME} - fallo al generar Maestro Clientes",
            f"Error al lanzar el merge de clientes:\n{e}\n\n"
            f"Carpeta de datos: {target_folder}\n"
            f"Fecha/hora: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n"
        )
        return False

    for line in (result.stdout or "").splitlines():
        logger.info(f"[MERGE] {line}")
    if result.returncode == 0:
        logger.info("Maestro Clientes generado correctamente.")
        return True

    for line in (result.stderr or "").splitlines():
        logger.error(f"[MERGE] {line}")
    send_transformation_email(
        f"[ALERTA] {AGENT_NAME} - fallo al generar Maestro Clientes",
        f"El merge de Customers_SAP.xlsx + Customers_SAP_Z5.xlsx termino con codigo "
        f"{result.returncode}.\n\n"
        f"Carpeta de datos: {target_folder}\n"
        f"Fecha/hora: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n\n"
        f"Salida del agente:\n{result.stdout or ''}\n{result.stderr or ''}\n"
    )
    return False

def run_easyroute_upload(base_path):
    # Genera "Upload EasyRoute MM.DD.YYYY.xlsx" filtrando el Maestro Clientes por
    # los codigos de vendedor de Sales Rep DSD.xlsx (easyroute_agent.py en este repo).
    # Un fallo aqui NO interrumpe el proceso de Wells Fargo, solo genera alerta por correo.
    if os.getenv("EASYROUTE_ENABLED", "true").strip().lower() not in ("1", "true", "yes"):
        logger.info("Proceso Upload EasyRoute deshabilitado (EASYROUTE_ENABLED=false).")
        return True

    agent_dir = os.getenv("EASYROUTE_AGENT_PATH", "").strip() or os.path.dirname(os.path.abspath(__file__))
    script = os.path.join(agent_dir, "easyroute_agent.py")
    if not os.path.isfile(script):
        msg = f"No se encontro el agente de Upload EasyRoute en {script}"
        logger.error(msg)
        send_transformation_email(
            f"[ALERTA] {AGENT_NAME} - fallo al generar Upload EasyRoute",
            f"{msg}\n\nFecha/hora: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n"
        )
        return False

    target_folder = get_transformation_folder(base_path)
    sync_sap_files_for_transform(base_path, target_folder)
    env = os.environ.copy()
    env["SOURCE_FOLDER"] = target_folder
    env["MAESTRO_FILE_NAME"] = resolve_maestro_file_name()
    upload_name = os.getenv("EASYROUTE_OUTPUT_FILE_NAME", "").strip()
    if upload_name:
        env["UPLOAD_FILE_NAME"] = upload_name

    logger.info("Generando Upload EasyRoute (maestro filtrado por vendedores DSD)...")
    try:
        result = subprocess.run(
            [sys.executable, script],
            cwd=agent_dir, capture_output=True, text=True, timeout=1800, env=env,
        )
    except Exception as e:
        logger.error(f"No se pudo ejecutar el agente de Upload EasyRoute: {e}")
        send_transformation_email(
            f"[ALERTA] {AGENT_NAME} - fallo al generar Upload EasyRoute",
            f"Error al lanzar la generacion de Upload EasyRoute:\n{e}\n\n"
            f"Carpeta de datos: {target_folder}\n"
            f"Fecha/hora: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n"
        )
        return False

    for line in (result.stdout or "").splitlines():
        logger.info(f"[EASYROUTE] {line}")
    if result.returncode == 0:
        logger.info("Upload EasyRoute generado correctamente.")
        return True

    for line in (result.stderr or "").splitlines():
        logger.error(f"[EASYROUTE] {line}")
    send_transformation_email(
        f"[ALERTA] {AGENT_NAME} - fallo al generar Upload EasyRoute",
        f"La generacion de Upload EasyRoute a partir del Maestro Clientes termino con "
        f"codigo {result.returncode}.\n\n"
        f"Carpeta de datos: {target_folder}\n"
        f"Fecha/hora: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n\n"
        f"Salida del agente:\n{result.stdout or ''}\n{result.stderr or ''}\n"
    )
    return False

def extract_sap_report_safe(base_path):
    # Ejecuta la extracción SAP en un proceso hijo con timeout duro. Si SAP GUI
    # no está abierto, si una llamada COM se bloquea (antivirus, diálogo modal,
    # sesión RDP desconectada) o si el proceso excede SAP_EXTRACT_TIMEOUT
    # (default 900 s), se mata solo el hijo y el pipeline de Wells Fargo
    # continúa de inmediato para construir el ZIP diario de cartera.
    try:
        timeout = int(float(os.getenv("SAP_EXTRACT_TIMEOUT", "900")))
    except (TypeError, ValueError):
        timeout = 900
    if timeout <= 0:
        timeout = 900

    script = os.path.abspath(__file__)
    cmd = [sys.executable, script, "--sap-extract-only", "--path", base_path]

    # Cerrar restos de Excel "export.XLSX" que hayan quedado abiertos de una
    # corrida previa (autosave/OneDrive o un cierre forzado del proceso hijo).
    try:
        _close_app_windows_for_file("export.xlsx", timeout=2)
    except Exception:
        pass

    def _cleanup_sap_sessions_after_failure():
        # Si el hijo murió por timeout o error, puede haber dejado la sesión
        # SAP abierta en la transacción. Se cierra (logoff) en otro hijo con
        # timeout corto, sin cerrar SAP Logon.
        cleanup_cmd = [sys.executable, script, "--sap-cleanup-only", "--path", base_path]
        try:
            subprocess.run(cleanup_cmd, cwd=BASE_DIR, timeout=45)
        except Exception as e:
            logger.warning(f"Limpieza de sesiones SAP tras fallo no completó: {e}")

    # Si SAP GUI no está abierto, ni siquiera se lanza el hijo: salida rápida.
    if not _sapgui_object_ready():
        ensure_sap_running()  # deja el warning explícito en el log
        return False

    logger.info(
        f"Lanzando extracción SAP en proceso separado (timeout {timeout} s)..."
    )
    try:
        result = subprocess.run(cmd, cwd=BASE_DIR, timeout=timeout)
    except subprocess.TimeoutExpired:
        logger.error(
            f"La extracción SAP excedió el tiempo máximo de {timeout} s y fue "
            f"terminada. Se continúa de inmediato con el proceso de Wells Fargo."
        )
        _cleanup_sap_sessions_after_failure()
        return False
    except Exception as e:
        logger.error(
            f"No se pudo ejecutar la extracción SAP en proceso separado: {e}. "
            f"Se continúa con el proceso de Wells Fargo."
        )
        return False

    if result.returncode == 0:
        return True
    logger.warning(
        f"La extracción SAP terminó con código {result.returncode}. "
        f"Se continúa con el proceso de Wells Fargo."
    )
    _cleanup_sap_sessions_after_failure()
    return False

def process_wells_fargo_files(base_path):
    logger.info("=" * 70)
    logger.info(f"Inicio de ejecución - {AGENT_NAME}")
    logger.info(f"Carpeta de datos: {os.path.abspath(base_path)}")

    # 1. Ejecutar extracción de SAP (nunca bloquea el resto del pipeline)
    sap_extraction_ok = extract_sap_report_safe(base_path)
    if not sap_extraction_ok:
        logger.warning("La extracción desde SAP no finalizó correctamente; se continuará con el archivo Customers_SAP.xlsx existente si está disponible.")
        send_notification_email(
            f"[ALERTA] {AGENT_NAME} - fallo al extraer reporte de SAP",
            f"No fue posible extraer el reporte de SAP (transacción ZSD_POS_1052).\n\n"
            f"Fecha/hora: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n"
            f"Carpeta de datos: {os.path.abspath(base_path)}\n\n"
            f"El agente continuó el proceso del ZIP con el archivo Customers_SAP.xlsx "
            f"existente (puede estar desactualizado).\n"
            f"NO se generaron Maestro Clientes ni Upload EasyRoute en esta corrida "
            f"para no publicar datos desactualizados como si fueran nuevos.\n"
            f"Revise el log del agente para más información.\n"
        )
        # Regla de fiabilidad: si la extracción falló NO se generan los archivos
        # de transformación (Maestro Clientes / Upload EasyRoute) con la fecha de
        # hoy, porque representarían datos viejos como si fueran nuevos.
        logger.warning(
            "Extracción SAP fallida: se omiten Maestro Clientes y Upload EasyRoute "
            "(no se generan archivos con datos desactualizados)."
        )
    else:
        # 1.1 Maestro Clientes: merge de Customers_SAP.xlsx + Customers_SAP_Z5.xlsx
        run_customers_master_merge(base_path)

        # 1.2 Upload EasyRoute: filtrado del Maestro Clientes por vendedores DSD
        run_easyroute_upload(base_path)
    
    input_xlsx_filename = os.getenv(
        "INPUT_XLSX_FILENAME",
        "Wells Fargo Bill File Original.xlsx",
    )
    input_zip_filename = os.getenv(
        "INPUT_ZIP_FILENAME",
        "Wells Fargo Bill File Original.zip",
    )
    output_zip_filename = os.getenv(
        "OUTPUT_ZIP_FILENAME",
        "Wells Fargo Bill File.zip",
    )
    sap_filename = "Customers_SAP.xlsx"
    csv_filename = "FlatFile.csv"

    input_xlsx_path = os.path.join(base_path, input_xlsx_filename)
    input_zip_path = os.path.join(base_path, input_zip_filename)
    output_zip_path = os.path.join(base_path, output_zip_filename)
    sap_path = resolve_sap_excel_path(base_path, sap_filename)
    temp_csv_path = os.path.join(base_path, csv_filename)

    # 2. Leer el archivo de entrada de SAP BO.
    #    Fuente principal: Excel suelto en DATA_PATH (el job de SAP BO ya no genera CSV).
    #    Respaldo temporal: el ZIP anterior con FlatFile.csv dentro (periodo de transición).
    df_csv = None
    csv_layout, csv_encoding = "comma", "utf-8"
    input_source = None
    input_desc = ""
    if os.path.isfile(input_xlsx_path):
        logger.info(f"Leyendo archivo de entrada Excel: {input_xlsx_path}...")
        input_source = "xlsx"
        input_desc = input_xlsx_filename
        df_csv = read_flatfile_excel(input_xlsx_path)
        if df_csv is None:
            notify_failure(
                "lectura del archivo de entrada",
                f"No fue posible leer el archivo {input_xlsx_path}: no se identificó "
                f"la fila de encabezados con la columna 'Auth'.",
            )
            return False
    elif os.path.isfile(input_zip_path):
        logger.info(f"Respaldo: descomprimiendo {input_zip_path}...")
        input_source = "zip"
        input_desc = f"{input_zip_filename} -> {csv_filename}"
        try:
            with zipfile.ZipFile(input_zip_path, 'r') as zip_ref:
                if csv_filename not in zip_ref.namelist():
                    notify_failure("lectura del archivo de entrada", f"El archivo {input_zip_filename} no contiene {csv_filename}")
                    return False
                zip_ref.extract(csv_filename, path=base_path)
        except zipfile.BadZipFile:
            notify_failure("lectura del archivo de entrada", f"El archivo {input_zip_path} no es un ZIP válido o está corrupto.")
            return False

        # Leer CSV. Puede venir en UTF-8 o Windows-1252, y en dos formatos:
        #  - CSV estándar separado por comas
        #  - Formato de SAP BO sin delimitador: "campo1""campo2""campo3"
        df_csv, csv_layout, csv_encoding = read_flatfile_csv(temp_csv_path)
        if df_csv is None:
            notify_failure(
                "lectura del archivo de entrada",
                f"No fue posible leer/decodificar {temp_csv_path} en ninguno de los formatos "
                f"ni codificaciones esperadas.",
            )
            return False
    else:
        notify_failure(
            "lectura del archivo de entrada",
            f"No se encontró el archivo de entrada en {os.path.abspath(base_path)}: "
            f"ni {input_xlsx_filename} ni {input_zip_filename}.",
        )
        return False

    # 3. Localizar archivo(s) de SAP
    logger.info(f"Buscando archivo de SAP {sap_filename}...")
    if not os.path.isfile(sap_path):
        # Los Customers_SAP*.xlsx ya se copiaron a SOURCE_FOLDER: usar esa copia
        # como respaldo (en DATA_PATH pudieron haberse limpiado en una corrida anterior).
        alt_folder = get_transformation_folder(base_path)
        alt_path = resolve_sap_excel_path(alt_folder, sap_filename)
        if os.path.isfile(alt_path):
            logger.info(f"Usando copia de {sap_filename} en la carpeta de transformación: {alt_path}")
            sap_path = alt_path
    # Si no existe Customers_SAP.xlsx NO se aborta: el ZIP de cartera es
    # obligatorio a diario y se genera sin agregar clientes faltantes.

    # 3.1 CONTINGENCIA: el archivo de entrada viene vacío (solo encabezado) por falla en la recarga de SAP BO.
    # No se puede enviar un archivo vacío a Wells Fargo: se anula el proceso y se alerta por correo.
    if is_flatfile_empty(df_csv):
        logger.error(
            f"CONTINGENCIA ACTIVADA: {input_desc} no contiene filas de información "
            f"(solo encabezado o archivo vacío). Se anula el proceso para no enviar "
            f"un archivo vacío a Wells Fargo."
        )
        subject = f"[ALERTA] {AGENT_NAME} - archivo de entrada vacío: proceso anulado"
        body = (
            f"Se detectó que el archivo de entrada ({input_desc}) "
            f"no tiene filas de información (solo encabezado o archivo vacío).\n\n"
            f"Fecha/hora de detección: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n"
            f"Carpeta de datos: {os.path.abspath(base_path)}\n"
            f"Archivo origen: {os.path.join(os.path.abspath(base_path), input_desc.split(' -> ')[0])}\n\n"
            f"Acción tomada: el proceso fue ANULADO. No se envió ni se regeneró el archivo "
            f"{output_zip_filename}, por lo que Wells Fargo conserva la información de la "
            f"última carga exitosa.\n\n"
            f"Causa probable: falla en la recarga de SAP BO que origina el archivo.\n"
            f"Por favor revisar la fuente y volver a ejecutar el agente.\n"
        )
        attach_path = input_xlsx_path if input_source == "xlsx" else temp_csv_path
        send_notification_email(subject, body, attachment_path=attach_path)
        logger.warning(
            f"Proceso anulado. El archivo de entrada ({input_desc}) y el ZIP de salida "
            f"({output_zip_filename}) quedaron intactos."
        )
        return False

    logger.info(f"{csv_filename} contiene {len(df_csv)} filas de información.")

    # ===== COLUMNA URL DEL PDF: DESHABILITADA TEMPORALMENTE =====
    # Para habilitarla: descomentar la siguiente línea y el campo "URL" en new_rows (paso 6).
    # df_csv["URL"] = df_csv["Biller Invoice No."].apply(build_url)
    # ===========================================================
    
    # Leer Excel exportado de SAP (List > Export > Spreadsheet)
    # El layout del reporte ALV puede cambiar de orden: se localiza dinámicamente la fila
    # de encabezados y se toman únicamente las columnas necesarias por nombre.
    # IMPORTANTE: si el archivo de SAP no existe, no se puede leer o no trae las
    # columnas esperadas, NO se aborta el proceso. El ZIP de cartera es
    # obligatorio a diario; simplemente se genera sin agregar clientes faltantes
    # (la extracción de clientes puede sobrevivir con datos de días anteriores).
    required_columns = ['Customer', 'Name 1', 'Terms Paym']
    df_sap_raw = None
    sap_data_error = None
    if not os.path.exists(sap_path):
        sap_data_error = (
            f"No se encontró el archivo {sap_filename} en {base_path} "
            f"ni en la carpeta de transformación."
        )
        logger.warning(
            f"{sap_data_error} Se generará el ZIP sin agregar clientes faltantes de SAP."
        )
    else:
        logger.info(f"Leyendo archivo de SAP {sap_path}...")
        try:
            df_sap_raw = read_sap_report_excel(sap_path, required_columns)
        except Exception as e:
            sap_data_error = f"Error leyendo el archivo {sap_path}: {e}"
            logger.error(
                f"{sap_data_error} Se continúa sin agregar clientes faltantes de SAP."
            )
        else:
            if df_sap_raw is None:
                sap_data_error = (
                    f"No se encontraron las columnas {', '.join(required_columns)} "
                    f"en {sap_filename}."
                )
                logger.error(
                    f"{sap_data_error} Se continúa sin agregar clientes faltantes de SAP."
                )

    if sap_data_error and sap_extraction_ok:
        send_notification_email(
            f"[ALERTA] {AGENT_NAME} - no se pudo usar Customers_SAP.xlsx",
            f"{sap_data_error}\n\n"
            f"Fecha/hora: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n"
            f"Carpeta de datos: {os.path.abspath(base_path)}\n\n"
            f"El ZIP de Wells Fargo se generó igualmente, sin agregar clientes "
            f"faltantes de SAP.\n"
        )

    # 4. Procesar y filtrar datos de SAP
    missing_customers = pd.DataFrame()
    if df_sap_raw is not None:
        # Se toman solo las columnas necesarias, sin importar su posición en el layout
        df_sap = df_sap_raw[required_columns].copy()
        df_sap.columns = ['Customer_SAP', 'Name 1', 'Terms of payment']

        # Convertir a string
        df_sap['Customer_SAP'] = df_sap['Customer_SAP'].astype(str)
        df_sap['Terms of payment'] = df_sap['Terms of payment'].astype(str)

        # Remover los 2 ceros a la izquierda del código (si tiene 10 caracteres y empieza con 00)
        def clean_customer_code(code):
            code = str(code).strip()
            # En caso de que se haya leído como float "0010380463.0"
            if code.endswith('.0'):
                code = code[:-2]

            # Excel puede exportar el código como número y perder los ceros a la izquierda:
            # se restituye el relleno estándar de SAP (10 caracteres)
            if code.isdigit() and len(code) < 10:
                code = code.zfill(10)

            # Eliminar 2 ceros a la izquierda
            if len(code) == 10 and code.startswith('00'):
                return code[2:]
            return code

        df_sap['Clean_Customer'] = df_sap['Customer_SAP'].apply(clean_customer_code)

        # 5. Identificar clientes faltantes
        # Llave CSV: Auth (segunda columna)
        # Llave SAP: Clean_Customer
        csv_auth_list = set(
            a for a in df_csv['Auth'].dropna().unique() if str(a).strip() != ""
        )

        # Obtener todos los clientes de SAP que no estén en el CSV y eliminar duplicados
        missing_customers = df_sap[~df_sap['Clean_Customer'].isin(csv_auth_list)].drop_duplicates(subset=['Clean_Customer'])
    else:
        logger.warning(
            "Sin Customers_SAP utilizable: no se agregan clientes faltantes; "
            "el CSV y el ZIP de Wells Fargo se generan igualmente."
        )
    
    if missing_customers.empty:
        logger.info("No se encontraron clientes faltantes en SAP.")
        df_updated = df_csv
    else:
        logger.info(f"Insertando {len(missing_customers)} clientes faltantes...")
        
        # 6. Preparar datos dummy
        today_str = _format_mmddyyyy(datetime.now())
        
        new_rows = []
        for _, row in missing_customers.iterrows():
            new_rows.append({
                "Payer Code": row["Clean_Customer"],
                "Auth": row["Clean_Customer"],
                "Customer": row["Name 1"],
                "Due Date": today_str,
                "Amount Due": 0,
                "Biller Invoice No.": "99-99999999",
                "P.O.": "POAdvance",
                "Customer Name": row["Name 1"],
                "Bank Account": "4942472523",
                # "URL": ""   # COLUMNA URL DEL PDF: deshabilitada temporalmente
            })
        
        df_new = pd.DataFrame(new_rows)
        df_updated = pd.concat([df_csv, df_new], ignore_index=True)

    # Guardar CSV actualizado (la salida a Wells Fargo siempre es CSV estándar;
    # si la entrada fue ZIP se preserva su formato original)
    write_flatfile_csv(df_updated, temp_csv_path, csv_layout, csv_encoding)
    logger.info(f"CSV actualizado guardado con {len(df_updated)} filas en total.")

    # 7. Repackage y Cleanup
    logger.info("Repackaging ZIP y limpiando...")

    # Eliminar el archivo de entrada (Excel suelto o ZIP anterior)
    input_path_to_remove = input_xlsx_path if input_source == "xlsx" else input_zip_path
    try:
        os.remove(input_path_to_remove)
    except FileNotFoundError:
        pass

    # Crear nuevo zip con el CSV actualizado (escritura atómica: primero a un
    # temporal y luego reemplazo, para no dejar un ZIP corrupto si algo falla)
    tmp_output_zip = output_zip_path + ".tmp"
    try:
        logger.info(f"Creando {output_zip_path}...")
        with zipfile.ZipFile(tmp_output_zip, 'w', zipfile.ZIP_DEFLATED) as zip_new:
            zip_new.write(temp_csv_path, arcname=csv_filename)
        os.replace(tmp_output_zip, output_zip_path)
        logger.info(f"ZIP creado: {output_zip_path}")
    except Exception:
        try:
            if os.path.exists(tmp_output_zip):
                os.remove(tmp_output_zip)
        except Exception:
            pass
        raise

    # Eliminar el CSV temporal
    try:
        os.remove(temp_csv_path)
    except FileNotFoundError:
        pass

    # Dejar en DATA_PATH solamente el ZIP de salida (los Customers_SAP*.xlsx ya
    # quedaron copiados en SOURCE_FOLDER antes de las transformaciones). Si la
    # extraccion fallo, se conservan: son la informacion mas reciente disponible.
    cleanup_data_path(base_path, output_zip_path, preserve_customers=not sap_extraction_ok)
    
    # 8. Notificación de éxito con resumen ejecutivo (se desactiva con SUCCESS_NOTIFICATION=false en .env)
    send_success = os.getenv("SUCCESS_NOTIFICATION", "true").strip().lower() in ("1", "true", "yes")
    if send_success:
        total_cartera = pd.to_numeric(df_csv["Amount Due"], errors="coerce").sum()
        if not sap_extraction_ok:
            stale_note = (
                "ATENCIÓN: la extracción de SAP falló en esta corrida; el ZIP se generó "
                "con el archivo Customers_SAP.xlsx más reciente disponible (puede ser "
                "de una fecha anterior). No se generaron Maestro Clientes ni Upload "
                "EasyRoute.\n\n"
            )
        elif sap_data_error:
            stale_note = (
                "ATENCIÓN: la extracción de SAP terminó pero Customers_SAP.xlsx no se "
                "pudo usar; el ZIP se generó sin agregar clientes faltantes de SAP.\n\n"
            )
        else:
            stale_note = ""
        success_body = (
            f"Resumen ejecutivo - {AGENT_NAME}\n\n"
            f"Fecha: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n"
            f"Total valor de cartera: ${total_cartera:,.2f}\n"
            f"Clientes con cartera: {df_csv['Auth'].nunique()}\n"
            f"Clientes agregados sin cartera: {len(missing_customers)}\n\n"
            f"{stale_note}"
            f"Se dejó en el path de red el archivo {output_zip_filename} para transmitir a Wells Fargo exitosamente.\n"
        )
        send_notification_email(f"[INFO] {AGENT_NAME} - proceso exitoso", success_body)
    else:
        logger.info("Notificación de éxito deshabilitada (SUCCESS_NOTIFICATION=false).")

    logger.info("Proceso completado exitosamente.")
    logger.info("=" * 70)
    return True

def main():
    parser = argparse.ArgumentParser(description="Wells Fargo Customer Agent")
    parser.add_argument(
        "--path",
        default=os.getenv("DATA_PATH", "."),
        help="Ruta donde se encuentran los archivos",
    )
    parser.add_argument(
        "--sap-extract-only",
        action="store_true",
        help=argparse.SUPPRESS,
    )
    parser.add_argument(
        "--sap-cleanup-only",
        action="store_true",
        help=argparse.SUPPRESS,
    )
    args = parser.parse_args()

    setup_logging()
    if args.sap_extract_only:
        # Modo hijo: ejecuta solo la extracción SAP. El proceso principal lo
        # lanza con timeout para que un bloqueo de SAP nunca congele el ZIP.
        try:
            ok = extract_sap_report(args.path)
        except Exception:
            logger.exception("Error no controlado en extracción SAP (proceso hijo).")
            ok = False
        sys.exit(0 if ok else 1)
    if args.sap_cleanup_only:
        try:
            _close_app_windows_for_file("export.xlsx", timeout=3)
            _cleanup_stale_sap_sessions()
        except Exception:
            logger.exception("Error no controlado en limpieza de sesiones SAP.")
        sys.exit(0)
    try:
        success = process_wells_fargo_files(args.path)
    except Exception:
        logger.exception("Error no controlado durante la ejecución del agente.")
        send_notification_email(
            f"[ALERTA] {AGENT_NAME} - error no controlado",
            f"El agente terminó de forma inesperada y el proceso fue ANULADO.\n\n"
            f"Fecha/hora: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n"
            f"Carpeta de datos: {os.path.abspath(args.path)}\n\n"
            f"Detalle técnico:\n{traceback.format_exc()}\n"
        )
        sys.exit(1)
    
    sys.exit(0 if success else 1)

if __name__ == "__main__":
    main()
