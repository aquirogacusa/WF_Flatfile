# Solución: dejar SAP Logon abierto tras la extracción (`SAP_KEEP_OPEN=true`)

**Documento de traspaso para aplicar la misma solución en otro agente que usa SAP Logon
(transacción ZSD_POS_1052 / scripting COM de SAP GUI) y sufre el mismo problema de arranque.**

Referencia de implementación: `C:\AIWorkspace\WF_Flatfile\wf_customer_agent.py`
(commit `2eccda1` — "feat: SAP_KEEP_OPEN para dejar SAP Logon abierto tras extraccion exitosa").

---

## 1. TL;DR para implementar en el otro agente

1. Revisa cómo tu agente **lanza** SAP Logon y cómo lo **cierra** al terminar una extracción exitosa.
2. En el **cierre de una extracción exitosa**: en lugar de matar siempre `saplogon.exe`
   (taskkill / CloseConnection / etc.), haz que **solo haga logout de la sesión SAP** y deje
   el proceso de SAP Logon **abierto** cuando la variable de entorno `SAP_KEEP_OPEN=true`.
   Con el valor por defecto (`false`) el comportamiento no cambia.
3. En el **arranque**: si SAP Logon ya está abierto, el agente debe **detectarlo y saltarse el
   lanzamiento** (en WF_Flatfile es la comprobación `win32com.client.GetObject("SAPGUI")` al
   inicio de `ensure_sap_running()` — si el objeto COM responde, retorna True sin lanzar nada).
4. En el `.env` de producción agrega:
   ```ini
   SAP_KEEP_OPEN=true
   ```
5. Copia el `.py` actualizado a producción, ejecuta **una vez con SAP Logon abierto manualmente**
   (para que la extracción sea exitosa), y de ahí en adelante las siguientes corridas encuentran
   SAP abierto y se saltan el eslabón roto.

---

## 2. Contexto / causa raíz (por qué existe esta solución)

En la máquina de producción (`C:\Automatizacion\WF_Agent`, usuario `UCaquiroga_Pam`) el
arranque automático de **SAP Logon** falla de forma **intermitente** (a veces sí, a veces no):

- `saplogon.exe` **crashea al arrancar** con excepción `0xc0000409` (fail-fast) en
  `ucrtbase.dll` (offset `0x1cba8`). Evidencia en Event Viewer (Application, Event ID 1000).
- Causa no 100% probada, pero el entorno es:
  - **SAP GUI 8.00 64-bit, build 8000.1.0.1161 (feb-2023, muy viejo)**
  - **Windows 11 24H2, OS Build 26100.34034** (muy actualizado)
  - **CrowdStrike Falcon Sensor 8.12.21608.0** activo y conectado
  - **KB5055523 descartada**: la máquina tiene un build posterior (superseded) y no aparece en
    DISM / QFE / Get-HotFix. La KBA SAP 3595651 (KB5055523 + CrowdStrike 7.22/7.23 +
    SAP GUI 800 32-bit) aplica a un binario/versión anterior — patrón parecido, pero no es la
    misma firma ni la misma versión de sensor.
- **Lo importante**: cuando SAP Logon **ya está abierto**, la automatización **funciona perfecta**
  de punta a punta (login, transacción ZSD_POS_1052, variante, export ZA+Z5, merge, EasyRoute).
  Probado en producción: log del `2026-12-19 03:40` (corrida completa).
- Además, una vez lograda una extracción exitosa, el agente **mataba `saplogon.exe`** al final
  (`taskkill /F /IM saplogon.exe`), devolviendo la máquina al estado "SAP cerrado" y obligando a
  la siguiente corrida a depender otra vez del arranque roto. Ese es el ciclo que rompe
  `SAP_KEEP_OPEN`.

Acción de largo plazo paralela (ya solicitada a TI, no bloquea): actualizar SAP GUI 64-bit a la
última versión soportada (último patch 8.00 / 8.10 / 9.00). Cuando lo hagan, esta mitigación
puede quedarse activa sin problema.

---

## 3. Implementación exacta en WF_Flatfile (`wf_customer_agent.py`)

### 3.1 Cierre tras extracción exitosa — `extract_sap_report()`

Dentro de `extract_sap_report()`, al final del camino feliz (después del export Z5):

```python
        # Hacer logout (mejor esfuerzo: un fallo aquí no debe invalidar una exportación exitosa)
        logger.info("Cerrando sesión en SAP...")
        try:
            session = _refresh_sap_session(session)
            session.findById("wnd[0]/tbar[0]/btn[3]").press()   # Back (F3)
            session.findById("wnd[0]/tbar[0]/btn[3]").press()   # Back (F3) again to home
            session.findById("wnd[0]/tbar[0]/btn[15]").press()  # Exit (Shift+F3)
            session.findById("wnd[1]/usr/btnSPOP-OPTION1").press()  # Yes to log off
        except Exception as e:
            logger.warning(f"No se pudo cerrar la sesión de SAP correctamente: {e}")

        # Cerrar completamente SAP Logon, salvo SAP_KEEP_OPEN=true: con eso se
        # deja SAP Logon abierto tras la extraccion exitosa (ya se hizo logout
        # limpio) para que la proxima corrida no necesite lanzarlo de nuevo
        # (util si el arrancar saplogon.exe es intermitente por el entorno).
        if os.getenv("SAP_KEEP_OPEN", "false").strip().lower() in ("1", "true", "yes"):
            logger.info("SAP_KEEP_OPEN=true: se deja SAP Logon abierto para la próxima ejecución.")
        else:
            logger.info("Cerrando aplicación SAP Logon...")
            subprocess.run(["taskkill", "/F", "/IM", "saplogon.exe"], capture_output=True)

        logger.info("Extracción completada.")
        return True
```

**El camino de error NO cambia** (hilado de higiene): si la automatización falla a mitad de
camino, se sigue cerrando SAP (`taskkill /F /IM saplogon.exe`) para no dejar sesiones a medias:

```python
    except Exception as e:
        logger.error(f"Error en automatización SAP: {str(e)}")
        # Evitar dejar una sesión de SAP abierta que bloquee la próxima ejecución
        try:
            subprocess.run(["taskkill", "/F", "/IM", "saplogon.exe"], capture_output=True)
        except Exception:
            pass
        return False
```

### 3.2 Arranque: si SAP ya está abierto, no lanzar nada

`ensure_sap_running()` empieza con esto — si el objeto COM `SAPGUI` responde, retorna `True`
inmediatamente y **no** ejecuta ningún lanzamiento (por eso las corridas siguientes se saltan
el eslabón roto):

```python
def _sapgui_object_ready():
    try:
        win32com.client.GetObject("SAPGUI")
        return True
    except Exception:
        return False

def ensure_sap_running(...):
    if _sapgui_object_ready():
        return True
    # ... aquí recién intenta lanzar SAP (accesos directos .lnk del escritorio,
    #     os.startfile, reintentos, taskkill de zombis, etc.)
```

### 3.3 `.env` (sección SAP)

```ini
SAP_KEEP_OPEN=true
```

Default si no existe: `false` (comportamiento original, cerrar SAP Logon).

En `.env.example` de este repo quedó documentada la variable con su comentario.

---

## 4. Cómo adaptarlo al OTRO agente (checklist)

1. **Localiza el cierre de SAP** al terminar la extracción exitosa en el otro agente:
   - Busca `taskkill`, `saplogon`, `CloseConnection`, `hardExit`, `Cerrando aplicación SAP`,
     `Cerrando sesión` en su código.
   - Si cierra la ventana/sesión con teclas (Back/Exit/log off) y LUEGO mata `saplogon.exe`:
     igual que en WF_Flatfile → gatea solo la parte que mata `saplogon.exe` con
     `SAP_KEEP_OPEN`.
   - Si usa `connection.CloseConnection()` / cierre COM que termina el proceso de SAP Logon:
     verifica si deja el logon pad vivo; si no, sustituye el cierre total por logout de la
     conexión y deja el proceso `saplogon.exe` vivo cuando `SAP_KEEP_OPEN=true`.
   - El logout de la sesión SAP **sí debe hacerse siempre** (para no dejar la sesión colgada);
     solo se evita el cierre del proceso SAP Logon.
2. **Localiza el arranque**: debe existir la comprobación "¿el objeto COM `SAPGUI` ya responde?"
   al inicio, que salte el lanzamiento si SAP está abierto. Si no existe, añádela con la
   función `_sapgui_object_ready()` (arriba).
3. **Gatea el cierre** con la misma expresión de entorno que WF_Flatfile:
   ```python
   if os.getenv("SAP_KEEP_OPEN", "false").strip().lower() in ("1", "true", "yes"):
       logger.info("SAP_KEEP_OPEN=true: se deja SAP Logon abierto para la próxima ejecución.")
   else:
       logger.info("Cerrando aplicación SAP Logon...")
       subprocess.run(["taskkill", "/F", "/IM", "saplogon.exe"], capture_output=True)
   ```
4. **No toques el camino de excepción** (en fallo, cerrar SAP sigue siendo lo correcto).
5. Agrega `SAP_KEEP_OPEN=true` en el `.env` de producción de ese agente (y documéntala en su
   `.env.example`).
6. **Despliegue** (si no hay git en producción): copia manual del/los `.py` modificados a la
   carpeta del agente en producción, con respaldo `.bak`;
   en WF_Flatfile producción es `C:\Automatizacion\WF_Agent` (o la carpeta propia del otro
   agente).
7. **Primera corrida**: SAP Logon debe estar abierto manualmente. Si el agente venía de una
   corrida fallida anterior, abre SAP Logon (doble click al icono del escritorio), ejecuta el
   agente → extracción exitosa → verifica que en el log aparezca:
   ```
   SAP_KEEP_OPEN=true: se deja SAP Logon abierto para la próxima ejecución.
   ```
   y que el proceso `saplogon.exe` sigue vivo al terminar.
8. **Segunda corrida** (con SAP abierto): el log debe mostrar que **no** intentó lanzar SAP
   (sin líneas tipo "SAP Logon no está abierto... Abriendo SAP Logon...") y pasar directo a
   `Conectando a SAP GUI...` / login.

---

## 5. Comportamiento operativo y limitaciones

- **Mientras SAP Logon quede abierto** (y la sesión de Windows siga iniciada, sin reinicio ni
  cierre de sesión), todas las corridas siguientes se saltan el arranque roto.
- **Cuándo se pierde el estado**: reinicio de la máquina, cierre de sesión de Windows, o si
  SAP Logon se cae/crashea estando abierto → hay que abrirlo manualmente una vez más.
- **Si una corrida falla a mitad de la automatización**, el camino de error cierra SAP
  (higiene) → la siguiente vuelve a depender del arranque (o de abrir SAP a mano).
- Si se desea abrir SAP desde el scheduler (System Scheduler) antes de la corrida como refuerzo:
  ojo, independiente de quién lo lance, el arranque de `saplogon.exe` en esta máquina es
  intermitente por el crash descrito; por eso la estrategia principal es "SAP abierto +
  keep-open".
- Dejar SAP Logon abierto consume una ventana del logon pad en la sesión interactiva de la
  máquina; no interfiere con el scripting (es el estado normal en el que SAP GUI automatiza).

---

## 6. Evidencia de validación (producción, 2026-12-19 03:40)

- Corrida con SAP Logon ya abierto: detección directa (`Conectando a SAP GUI...`, sin intento
  de lanzamiento), export `Customers_SAP.xlsx` + `Customers_SAP_Z5.xlsx`, logout,
  `SAP_KEEP_OPEN=true: se deja SAP Logon abierto...`, `Maestro Clientes (Pre) 12.19.2026.xlsx`,
  `Upload EasyRoute 12.19.2026.xlsx`. SAP Logon quedó abierto al finalizar.
- La línea de error de "no se encontró el archivo de entrada (Wells Fargo Bill File Original)"
  es porque SAP BO genera ese archivo una vez al día por la madrugada; no es del agente.

---

## 7. Otros refuerzos de arranque aplicados en WF_Flatfile (referencia, opcionales)

Aunque la solución principal es `SAP_KEEP_OPEN`, en WF_Flatfile el arranque quedó reforzado
(por si algún día toca lanzar SAP de nuevo):

- `ensure_sap_running()`:
  - `_sapgui_object_ready()` (COM `SAPGUI`) al inicio; si responde, True sin lanzar.
  - `_sap_logon_shortcuts()`: busca accesos directos `.lnk` en el escritorio (Desktop y
    AllUsersDesktop reales vía Shell `SpecialFolders`) cuyo target sea `saplogon.exe`, y los
    abre con `Shell.Application` → `ParseName(...).InvokeVerb("open")` (equivalente al doble
    click). Fallback `os.startfile(.lnk)`.
  - Luego exe directo: `os.startfile()` → fallback `subprocess.Popen(..., cwd=...)`.
  - Reintentos rápidos (`max_launches=6` por objetivo): si `saplogon.exe` muere temprano
    (crash), relanza de inmediato; si queda vivo sin COM espera `wait_seconds=45` una vez.
  - `_kill_stale_sap_logon()`: `taskkill /F /IM saplogon.exe` antes de lanzar (clear de procesos
    zombie de instancias únicas), solo cuando el COM no está disponible.
- Variables opcionales en `.env`:
  - `SAP_LOGON_PATH=C:\Program Files\SAP\FrontEnd\SAPGUI\saplogon.exe` (ruta exacta del exe).
  - `SAP_LOGON_LNK=C:\Users\...\Desktop\SAP Logon 64.lnk` (ruta exacta del acceso directo).
- Scripts de diagnóstico útiles en este repo:
  - `diagnostico_sap_com.py` — verifica COM `SAPGUI` y scripting con SAP Logon abierto.
  - `diagnostico_arranque_sap.py` — prueba los 3 métodos de lanzamiento, liveness por segundo,
    elevación y Event Viewer (Application Error).
- Ojo PowerShell: `sc` es alias de `Set-Content`; usar `sc.exe query ...` o `Get-Service`.

---

## 8. Comandos rápidos de verificación en producción

```powershell
# ¿SAP Logon está abierto y el COM responde?
python diagnostico_sap_com.py

# ¿Quedó abierto el proceso tras la corrida?
tasklist /FI "IMAGENAME eq saplogon.exe"

# Crash de SAP GUI en Event Viewer (si querés confirmar la firma)
Get-WinEvent -FilterHashtable @{LogName='Application'; Id=1000; StartTime=(Get-Date).AddDays(-1)} |
  Where-Object { $_.Message -match 'saplogon' } | Select-Object -First 3 TimeCreated, Message
```

---

## 9. Cambio 2026-12-29: SAP GUI siempre abierto y ZIP diario garantizado

- Se **deshabilitó** el lanzamiento automático de SAP GUI (`ensure_sap_running` ya no llama a
  `_invoke_shortcut` / `os.startfile` / `Popen`). El requisito operativo pasa a ser dejar
  SAP Logon abierto en el servidor; el agente solo abre conexión e inicia sesión.
- Si el objeto COM `SAPGUI` no está disponible, `ensure_sap_running` retorna `False` de
  inmediato (sin esperas ni reintentos).
- La extracción SAP corre en un **proceso hijo** con timeout duro (`SAP_EXTRACT_TIMEOUT`,
  default 900 s). Si se bloquea o excede el tiempo, se mata solo el hijo y el pipeline de
  Wells Fargo continúa.
- El agente ya **no mata SAP Logon** (`saplogon.exe`) ni al terminar con éxito ni ante error.
- Si `Customers_SAP.xlsx` no existe, no se puede leer o está corrupto, **no se aborta**: el
  CSV se procesa y el `Wells Fargo Bill File.zip` se genera igual (sin agregar clientes
  faltantes de SAP). La extracción de clientes puede quedar desactualizada; la cartera no.
- El ZIP se escribe de forma atómica (`.tmp` + `os.replace`).
- Cierre de Excel acotado: `_close_exported_excel_file` corre COM en hilo con timeout de 8 s
  (Excel + autosave/OneDrive pueden bloquear `book.Close`/`Quit` indefinidamente). En el
  diálogo de guardado se copia el archivo antes de intentar cerrar Excel/ventana.
  Si Excel sigue vivo con el export abierto (`export.XLSX`, incluso con diálogos modales
  de OneDrive/autosave como "Refresh Needed"), `_close_app_windows_for_file` fuerza el
  cierre (`taskkill /F /PID`) solo del proceso EXCEL.EXE asociado a ese archivo.
- Logout SAP acotado (`_logout_sap_session`, 20 s) también ante errores. Si el hijo de
  extracción muere por timeout/error, el proceso principal ejecuta
  `--sap-cleanup-only` (timeout 45 s) para hacer logoff de sesiones huérfanas de
  `SAP_USER` en la conexión configurada, sin cerrar SAP Logon. Al inicio de cada
  extracción también se limpian sesiones previas.
