# ---IMPORTS-----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------

import os
import sys
import logging
import time
from pathlib import Path
from dotenv import load_dotenv
from typing import Literal
from typing import Optional
from dataclasses import dataclass

load_dotenv(Path(__file__).resolve().parent.parent / ".env")

# ---CONFIGURACIONES---------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------

# DE MODULO
if sys.stdout is not None and hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding='utf-8', errors='replace')

# BASICAS (en el orden del flujo; el orquestador las fija en cada acción con --bandera / --no-bandera)
DESCARGAR_CASE = False
DESCARGAR_SAP = False
GENERAR_REPORTE_FINAL = True
EJECUTAR_SCRIPTS = False
PASAR_CASOS = False
DESCARGAR_FB03 = False
CERRAR_CASOS = False
ENVIAR_CORREO = False
RESUMEN_DESDE_LOGS = False # Solo para el correo sin pasar ni cerrar casos (acción correo_causaciones): el resumen del sistema de casos sale de los logs de hoy
SIMULAR = False           # Solo para pasar y cerrar casos: muestra en el log qué haría en el sistema de casos sin cambiar nada
FECHA_FB03 = None          # Fecha de registro del FB03 (dd/mm/aaaa, --fecha); None = hoy

# AVANZADAS
LOGGER_NAME = "Automatizacion scripts causaciones"

MAIL_SUBJECT = "REPORTE DE NOVEDADES – BOT CAUSACIONES"
MAIL_TO = 'finance-team@example.com'
MAIL_CC = 'manager@example.com; user@example.com'
MAIL_SUMMARY_MAX_ROWS = 50
MAIL_CIERRE_ADJUNTO = "Detalle cierre de casos"   # Excel con el detalle del cierre que se adjunta al correo (se le agrega la fecha)

BROWSER_PROFILE_MAX_MB = 300
CAPTCHA_TIMEOUT = 5 * 60
ATTACH_MODE = True
HUMAN_INPUT = True
WARM_PROFILE = True
CAPTCHA_DECISION_SECONDS = 30
LOGIN_WITHOUT_DRIVER = True
CAPTCHA_CLICK_METHOD = "os"
RECAPTCHA_ANCHOR_OFFSET = (26, 39)
SAP_SCRIPTING_TIMEOUT = 120
SAP_EXPORT_WINDOW_TIMEOUT = 120
FILE_UNLOCK_TIMEOUT = 60
OUTLOOK_TIMEOUT = 60
LOGIN_TIMEOUT = 60
HTTP_TIMEOUT = 120

# CASE (peticiones capturadas del flujo manual: Bandeja de entrada > Opciones > Exportar)
CASE_BASE_URL = os.environ.get("CASE_SYSTEM_URL", "https://cases.example.com")
CASE_EXPORT_ENDPOINT = "/bpmbandeja/ExportInbox"
CASE_DOWNLOAD_ENDPOINT = "/Common/DownloadExport"
CASE_PROCESO_CAUSACIONES_ID = os.environ.get("CASE_PROCESS_ID", "00000000-0000-0000-0000-000000000001")
CASE_EXPORT_ESTADO = 7

# CASE - pasar casos (Bandeja > Adjuntar documentos y/o acciones masivas > Solo los casos seleccionados)
CASE_INBOX_ENDPOINT = "/bpmbandeja/GetInbox"
CASE_FORM_MASIVO_ENDPOINT = "/bpmbandeja/BulkAssign"
CASE_DECISION_MASIVA_ENDPOINT = "/bpmbandeja/BulkDecision"
CASE_CAMPO_USUARIO_CAUSACION_ID = os.environ.get("CASE_ASSIGNEE_FIELD_ID", "00000000-0000-0000-0000-000000000002")
CASE_USUARIO_CAUSACION = os.environ.get("CASE_ASSIGNEE", "ASSIGNEE_USER")
CASE_DECISION_ES_CAUSACION_ID = os.environ.get("CASE_IS_POSTING_DECISION_ID", "00000000-0000-0000-0000-000000000003")
CASE_ACTIVIDAD_ORIGEN = "Reparto"
CASE_LOTE = 50
CASE_PAGINA = 500
SAP_COMPANY_CODE = os.environ.get("SAP_COMPANY_CODE", "0001")

# CASE - cierre de casos (abrir caso > Agregar > Enviar nota > Aprobar > Aceptar)
CASE_ACTIVIDAD_CAUSACIONES = "Causaciones"
CASE_NOTA_ENDPOINT = "/bpmbandeja/AddNote"
CASE_APROBAR_ENDPOINT = "/bpmbandeja/ApproveItem"
CASE_DECISION_APROBADO_ID = os.environ.get("CASE_APPROVED_DECISION_ID", "00000000-0000-0000-0000-000000000004")

# SAP - plantillas con varias órdenes de compra por factura (MIRO > Selección múltiple, grabaciones templates/company_b_posting.vbs y company_a_posting.vbs)
COLUMNAS_ORDENES = ['ORDEN', 'DOS', 'TRES', 'CUATRO', 'CINCO', 'SEIS', 'SIETE', 'OCHO', 'NUEVE', 'DIEZ', 'ONCE', 'DOCE', 'TRECE', 'CATORCE', 'QUINCE']   # de la 16 en adelante: ORDEN 16, ORDEN 17, ... (order_columns)
PLANTILLAS_VARIAS_ORDENES = ("COMPANY_B", "COMPANY_A")   # tipos de la maestra con varias órdenes por factura; las columnas de órdenes de su plantilla se generan según la factura con más órdenes
FILAS_GRUPO_ORDENES = 5   # la selección múltiple se llena en grupos de 5 filas, bajando la tabla entre grupos (company_a_posting.vbs)
COMPANY_B_CASILLAS_GRABACION = 7   # company_b_posting.vbs escribe 7 filas sin bajar la tabla; con más órdenes se usan los grupos de 5
MIRO_BOTON_SELECCION_MULTIPLE = "wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/subITEMS:SAPLMR1M:6010/tabsITEMTAB/tabpITEMS_PO/ssubTABS:SAPLMR1M:6020/subREFERENZBELEG:SAPLMR1M:6211/btnRM08M-XMSEL"
MIRO_TABLA_SELECCION_MULTIPLE = "wnd[1]/usr/subMSEL:SAPLMR1M:6221/tblSAPLMR1MTC_MSEL_BEST"

logger = logging.getLogger(LOGGER_NAME)
config = None
execution_steps = []
row_results = {}
case_http_session = None
case_summary = {}
closed_rows_detail = []   # filas del cierre de casos de esta ejecución, para el Excel que se adjunta al correo

# ---RUTAS-------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------

BASE_FOLDER_PATH = Path(__file__).resolve().parent.parent
CASE_INPUT_PATH = BASE_FOLDER_PATH / "input" / "CASE"
SAP_INPUT_PATH = BASE_FOLDER_PATH / "input" / "SAP"
MAPPING_FOLDER_PATH = BASE_FOLDER_PATH / "input" / "MAPPING"
OUTPUT_FOLDER_PATH = BASE_FOLDER_PATH / "output"
RESULT_FILE_PATH = OUTPUT_FOLDER_PATH / "Resultado.xlsx"
LOGS_FOLDER_PATH = BASE_FOLDER_PATH / "logs" / "scripts_causaciones"
LOGS_FILE_PATH = LOGS_FOLDER_PATH /"log_documentos_procesados.xlsx"
HISTORY_FOLDER_PATH = LOGS_FOLDER_PATH / "historico"
FB03_INPUT_PATH = BASE_FOLDER_PATH / "input" / "FB03"
PASAR_LOGS_FILE_PATH = BASE_FOLDER_PATH / "logs" / "cambiar_estado" / "logs_documentos_procesados.xlsx"
PASAR_HISTORY_FOLDER_PATH = BASE_FOLDER_PATH / "logs" / "cambiar_estado" / "historico"
CIERRE_LOGS_FILE_PATH = BASE_FOLDER_PATH / "logs" / "cierre_casos" / "logs_documentos_procesados.xlsx"
CIERRE_HISTORY_FOLDER_PATH = BASE_FOLDER_PATH / "logs" / "cierre_casos" / "historico"

BROWSER_DATA_PATH = Path(os.environ.get("LOCALAPPDATA") or Path.home() / "AppData" / "Local") / "PostingBot" / "browser"

BOTS_LOCK_PATH = Path(os.environ.get("BOTS_LOCK_PATH", BASE_FOLDER_PATH / "orquestador.lock"))

# ---CLASES/FUNCIONES--------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------

@dataclass
class ElementLocator:
    by: Literal["id", "xpath", "text", "css"]
    value: str

@dataclass
class InteractionOptions:
    click: bool = False
    click_type: Literal["classic", "actionchains", "javascript"] = "actionchains"
    send_text: Optional[str] = None
    scroll: bool = True
    scroll_type: Literal["actionchains", "js_classic", "js_behaviour", "js_coords"] = "actionchains"
    clear: bool = False
    enter: bool = False
    paste: bool = False
    timeout: int = 30

class TimelineFormatter(logging.Formatter):
    '''
    Formato del log de información: incluye advertencias y errores en una sola línea (sin traceback) para que ese log
    muestre la línea de tiempo completa de la ejecución; el traceback completo queda en el log de errores.
    '''
    def format(self, record):
        exc_info, exc_text, stack_info = record.exc_info, record.exc_text, record.stack_info
        record.exc_info, record.exc_text, record.stack_info = None, None, None
        try:
            text = " ".join(line.strip() for line in super().format(record).splitlines() if line.strip())
        finally:
            record.exc_info, record.exc_text, record.stack_info = exc_info, exc_text, stack_info
        if exc_info and exc_info[0] is not None:
            text += " (traceback en log_errores)"
        return text

class ResilientFileHandler(logging.FileHandler):
    '''
    FileHandler para la carpeta de red: si falla la escritura (p. ej. se cae la conexión en una ejecución larga), reabre
    el archivo y reintenta; si vuelve a fallar, escribe la línea en el log local de respaldo y no vuelve a intentar con
    la red durante RETRY_SECONDS (para no frenar el bot esperando timeouts de red). Nunca deja que un error del log
    detenga el bot.
    '''
    RETRY_SECONDS = 60

    def __init__(self, *args, **kwargs):
        super().__init__(*args, **kwargs)
        self.retry_after = 0
        self.fallback_lines = 0
        self.fallback_path = BROWSER_DATA_PATH.parent / "logs_respaldo" / LOGGER_NAME / os.path.basename(self.baseFilename)

    def emit(self, record):
        import time
        if time.monotonic() < self.retry_after:
            self.write_fallback(record)
            return
        try:
            super().emit(record)
        except Exception:
            self.handleError(record)

    def handleError(self, record):
        import time
        try:
            if self.stream is not None:
                try:
                    self.stream.close()
                except Exception:
                    pass
            self.stream = None
            self.stream = self._open()
            self.stream.write(self.format(record) + self.terminator)
            self.stream.flush()
        except Exception:
            self.stream = None
            self.retry_after = time.monotonic() + self.RETRY_SECONDS
            self.write_fallback(record)

    def write_fallback(self, record):
        try:
            self.fallback_path.parent.mkdir(parents=True, exist_ok=True)
            with open(self.fallback_path, "a", encoding="utf-8") as file:
                file.write(self.format(record) + self.terminator)
            self.fallback_lines += 1
        except Exception:
            pass

class LevelCounter(logging.Handler):
    '''
    Cuenta las advertencias y errores registrados durante la ejecución para el resumen final.
    '''
    def __init__(self):
        super().__init__(level=logging.WARNING)
        self.counts = {}
    def emit(self, record):
        self.counts[record.levelname] = self.counts.get(record.levelname, 0) + 1

class UserFilter(logging.Filter):
    def __init__(self):
        import getpass
        super().__init__()
        try:
            self.username = getpass.getuser()
        except Exception:
            self.username = os.environ.get("USERNAME", "system")
    def filter(self, record):
        record.username = self.username
        return True

class FloatingAlert:
    def __init__(self, window_title="⚠️ Atención requerida", message="Resuelve el CAPTCHA en el navegador y pulsa *Continuar*", position="bottom-left", width=420, height=120):
        import tkinter as tk
        from tkinter import ttk
        self.clicked = False
        self.width = width
        self.height = height
        self.position = position
        self.root = tk.Tk()
        self.root.withdraw()
        self.root.title(window_title)
        self.root.overrideredirect(True)
        self.root.attributes("-topmost", True)
        bg_color = "#fff8e1"
        self.border_color = "#ffa000"
        self.accent_color = "#ff6f00"
        self.frm = tk.Frame(self.root, bg=bg_color, bd=3, relief="solid", highlightbackground=self.border_color)
        self.frm.pack(fill="both", expand=True)
        lbl_title = tk.Label(self.frm, text=window_title, bg=bg_color, fg=self.accent_color, font=("Segoe UI", 14, "bold"), anchor="w")
        lbl_title.pack(fill="x", pady=(4, 0), padx=8)
        lbl_msg = tk.Label(self.frm, text=message, bg=bg_color, fg="#333", font=("Segoe UI", 11), justify="left", wraplength=width - 30)
        lbl_msg.pack(fill="x", padx=8, pady=(4, 6))
        style = ttk.Style()
        style.configure("Accent.TButton", font=("Segoe UI", 10, "bold"), padding=6)
        self._position_window()
        self.root.update_idletasks()

    def _position_window(self):
        screen_w = self.root.winfo_screenwidth()
        screen_h = self.root.winfo_screenheight()
        margin = 20
        if self.position == "bottom-right":
            x = screen_w - self.width - margin - 18
            y = screen_h - self.height - margin - 40
        elif self.position == "bottom-left":
            x = margin
            y = screen_h - self.height - margin - 40
        elif self.position == "top-left":
            x = margin
            y = margin
        else:
            x = screen_w - self.width - margin
            y = margin
        self.root.geometry(f"{self.width}x{self.height}+{x}+{y}")

    def close(self):
        try:
            self.root.destroy()
        except Exception:
            pass

    def show(self, timeout=None, until=None):
        """Muestra la alerta y bloquea hasta que el usuario pulse Continuar, `until()` retorne True (p. ej. CAPTCHA ya
        resuelto) o se agote el timeout. Retorna True si se puede continuar."""
        self.root.deiconify()
        self.root.lift()
        self._blink_border(timeout, until)
        return self.clicked

    def _blink_border(self, timeout=None, until=None):
        import time
        colors = [self.border_color, self.accent_color]
        deadline = time.monotonic() + timeout if timeout else None
        i = 0
        while True:
            if deadline is not None and time.monotonic() > deadline:
                self.close()
                break
            if until is not None and i % 3 == 0:
                try:
                    if until():
                        self.clicked = True
                        self.close()
                        break
                except Exception:
                    self.close()
                    break
            try:
                self.frm.config(highlightbackground=colors[i % 2])
                self.root.update()
                i += 1
                time.sleep(0.3)
            except Exception:
                break

def clean_old_logs(logs_path, days=30):
    from datetime import datetime
    '''
    Limpia los archivos de las carpetas "execution_info" y "execution_errors" que tienen mas de 30 días
    '''
    now = datetime.now()
    for subfolder in ("execution_info", "execution_errors"):
        folder = os.path.join(logs_path, subfolder)
        if not os.path.isdir(folder):
            continue
        for filename in os.listdir(folder):
            filepath = os.path.join(folder, filename)
            if not os.path.isfile(filepath):
                continue
            try:
                modified_time = datetime.fromtimestamp(os.path.getmtime(filepath))
                age_days = (now - modified_time).days
                if age_days > days:
                    os.remove(filepath)
            except OSError:
                continue

def setup_logging(logs_path, name="app"):
    from datetime import datetime
    '''
    Configuración del logger
        -Crea los directorios donde se guardarán los logs
        -Limpia logs que tengan más de 30 días en la carpeta
        -log_info: línea de tiempo completa de la ejecución (todos los niveles, errores en una línea)
        -log_errores: solo errores, con traceback completo
        -Aplica formato personalizado a los logs con información útil
        -Configura todos los logs para también aparecer en la consola
        -Cuenta advertencias y errores para el resumen final
        -Si falla la escritura en la carpeta de red, reintenta y usa un log local de respaldo (ResilientFileHandler)
    '''
    logging.raiseExceptions = False
    LOG_DIR_INFO = os.path.join(logs_path, "execution_info")
    LOG_DIR_ERROR = os.path.join(logs_path, "execution_errors")
    os.makedirs(LOG_DIR_INFO, exist_ok=True)
    os.makedirs(LOG_DIR_ERROR, exist_ok=True)
    clean_old_logs(logs_path, days=30)
    timestamp = datetime.now().strftime("%d_%m_%Y_%H_%M_%S")
    logger = logging.getLogger(name)
    logger.propagate = False
    logger.setLevel(logging.INFO)
    if logger.hasHandlers():
        logger.handlers.clear()
    formatter = logging.Formatter(
        "%(asctime)s | %(levelname)-8s | USER = %(username)s | SYS = %(name)s | MOD = %(module)s | FUNC = %(funcName)s | LN = %(lineno)d | MSG = %(message)s",
        datefmt="%Y-%m-%d %H:%M:%S"
    )
    user_filter = UserFilter()
    info_handler = ResilientFileHandler(
        os.path.join(LOG_DIR_INFO, f"log_info_{timestamp}.log"),
        encoding="utf-8"
    )
    info_handler.setLevel(logging.INFO)
    info_handler.setFormatter(TimelineFormatter(formatter._fmt, datefmt=formatter.datefmt))
    info_handler.addFilter(user_filter)
    error_handler = ResilientFileHandler(
        os.path.join(LOG_DIR_ERROR, f"log_errores_{timestamp}.log"),
        encoding="utf-8",
        delay=True
    )
    error_handler.setLevel(logging.ERROR)
    error_handler.setFormatter(formatter)
    error_handler.addFilter(user_filter)
    logger.addHandler(info_handler)
    logger.addHandler(error_handler)
    logger.addHandler(LevelCounter())
    if sys.stdout is not None:
        console_handler = logging.StreamHandler(sys.stdout)
        console_handler.setLevel(logging.INFO)
        console_handler.setFormatter(formatter)
        console_handler.addFilter(user_filter)
        logger.addHandler(console_handler)
    return logger

def init_logger():
    '''
    Inicializa el logger global, en caso de error al configurar el logger, usa la configuración basica o de respaldo
    '''
    global logger
    try:
        logger = setup_logging(LOGS_FOLDER_PATH, name=LOGGER_NAME)
    except Exception as e:
        print(f"Ocurrió un error al inicializar el logger: {e}")
        fallback_path = BROWSER_DATA_PATH.parent / "logs_respaldo" / LOGGER_NAME
        try:
            logger = setup_logging(fallback_path, name=LOGGER_NAME)
            logger.warning(f"No fue posible escribir los logs en '{LOGS_FOLDER_PATH}' ({e}); se usan los logs de respaldo en: {fallback_path}")
        except Exception as e_respaldo:
            logging.basicConfig(level=logging.INFO)
            logger = logging.getLogger("fallback")
            logger.warning(f"Usando logger de respaldo (consola únicamente): {e} | {e_respaldo}")
    def log_uncaught_exception(exc_type, exc_value, exc_traceback):
        logger.critical("Excepción no controlada: la ejecución terminó de forma inesperada.", exc_info=(exc_type, exc_value, exc_traceback))
    sys.excepthook = log_uncaught_exception
    return logger

def process_alive(pid, started_at=None):
    '''
    True si el proceso `pid` de este PC sigue vivo (y no es otro proceso que reutilizó el mismo PID después de
    `started_at`). Ante cualquier duda retorna True, para no liberar un lock que sí está en uso.
    '''
    import ctypes
    from ctypes import wintypes
    try:
        kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)
        handle = kernel32.OpenProcess(0x1000, False, int(pid))
        if not handle:
            return ctypes.get_last_error() != 87
        try:
            exit_code = wintypes.DWORD()
            if kernel32.GetExitCodeProcess(handle, ctypes.byref(exit_code)) and exit_code.value != 259:
                return False
            times = [wintypes.FILETIME() for _ in range(4)]
            if started_at and kernel32.GetProcessTimes(handle, *[ctypes.byref(t) for t in times]):
                created = ((times[0].dwHighDateTime << 32) + times[0].dwLowDateTime) / 1e7 - 11644473600
                if created > float(started_at) + 5:
                    return False
            return True
        finally:
            kernel32.CloseHandle(handle)
    except Exception:
        return True

def acquire_bots_lock():
    '''
    Evita que este bot corra al mismo tiempo que una orden del orquestador u otro bot ejecutado a mano (comparten Chrome,
    SAP y Outlook): toma el mismo lock del orquestador. Si lo lanzó el orquestador (variable ORQUESTADOR_EN_EJECUCION)
    no hace nada, porque el orquestador ya tiene el lock. Un lock de este equipo creado antes del último arranque de
    Windows o cuyo proceso ya no existe se aparta y se descarta. Retorna False si otra ejecución tiene el lock; si no se
    puede acceder a la carpeta del orquestador deja una advertencia y continúa.
    '''
    import json
    import time
    import ctypes
    import getpass
    import platform
    from datetime import datetime
    if os.environ.get("ORQUESTADOR_EN_EJECUCION"):
        return True
    info = {"equipo": platform.node(), "usuario": getpass.getuser(), "pid": os.getpid(), "inicio": datetime.now().isoformat(timespec="seconds"), "inicio_ts": time.time(), "origen": f"manual: {LOGGER_NAME}"}
    try:
        for _ in range(2):
            try:
                fd = os.open(BOTS_LOCK_PATH, os.O_CREAT | os.O_EXCL | os.O_WRONLY)
                with os.fdopen(fd, "w", encoding="utf-8") as file:
                    json.dump(info, file)
                return True
            except FileExistsError:
                try:
                    text = BOTS_LOCK_PATH.read_text(encoding="utf-8-sig")
                except FileNotFoundError:
                    continue
                try:
                    holder = json.loads(text)
                except json.JSONDecodeError:
                    holder = {}
                stale = False
                if holder.get("equipo") == platform.node():
                    try:
                        ctypes.windll.kernel32.GetTickCount64.restype = ctypes.c_ulonglong
                        boot_time = time.time() - ctypes.windll.kernel32.GetTickCount64() / 1000
                    except Exception:
                        boot_time = None
                    started_at = holder.get("inicio_ts")
                    if boot_time and (not isinstance(started_at, (int, float)) or started_at < boot_time):
                        stale = True
                    elif holder.get("pid"):
                        stale = not process_alive(holder["pid"], started_at)
                if not stale:
                    logger.error(f"Hay otra ejecución en curso (orquestador u otro bot): {holder or 'sin datos'}. No se ejecuta este bot para no chocar en Chrome, SAP u Outlook. Si no hay nada corriendo, borra el archivo {BOTS_LOCK_PATH}.")
                    return False
                aside_path = BOTS_LOCK_PATH.with_name(f"orquestador.lock.abandonado_{os.getpid()}")
                try:
                    os.replace(BOTS_LOCK_PATH, aside_path)
                except FileNotFoundError:
                    continue
                if aside_path.read_text(encoding="utf-8-sig") != text:
                    try:
                        os.rename(aside_path, BOTS_LOCK_PATH)
                    except OSError:
                        pass
                    logger.error("Otra ejecución tomó el lock en este momento; no se ejecuta este bot.")
                    return False
                logger.warning(f"Lock de bots abandonado descartado: {text}")
                aside_path.unlink(missing_ok=True)
    except OSError as e:
        logger.warning(f"No fue posible verificar el lock de bots en {BOTS_LOCK_PATH} ({e}); se continúa sin él.")
        return True
    return False

def release_bots_lock():
    '''
    Libera el lock de bots solo si lo tomó este proceso (ejecución manual).
    '''
    import json
    if os.environ.get("ORQUESTADOR_EN_EJECUCION"):
        return
    try:
        if json.loads(BOTS_LOCK_PATH.read_text(encoding="utf-8-sig")).get("pid") == os.getpid():
            BOTS_LOCK_PATH.unlink(missing_ok=True)
    except Exception:
        pass

def start_execution():
    from datetime import datetime
    '''
    Registra y devuelve la hora a la que inicia el flujo
    '''
    import platform
    start_date = datetime.now()
    logger.info(f"Inicio de la ejecución: {start_date.strftime('%d/%m/%Y %I:%M %p')}")
    logger.info(f"Script: {Path(__file__).resolve()} | Equipo: {platform.node()} | Python {platform.python_version()} | PID {os.getpid()}")
    flags = ', '.join(f'{name}={value}' for name, value in globals().items() if name.isupper() and isinstance(value, bool))
    if flags:
        logger.info(f"Configuración: {flags}")
    return start_date

def end_execution(start, exit_code=None):
    '''
    Registra la hora a la que finaliza el flujo, su duración total y el resumen de la ejecución
    (resultado de cada paso, advertencias, errores y resultado final).
    '''
    from datetime import datetime
    try:
        end = datetime.now()
        logger.info(f"Fin de ejecución: {end.strftime('%d/%m/%Y %I:%M %p')}")
        if start is not None:
            duration = end - start
            h, r = divmod(duration.total_seconds(), 3600)
            m, s = divmod(r, 60)
            logger.info(f"Duración total: {int(h):02}:{int(m):02}:{int(s):02}")
        logger.info("---------- RESUMEN DE LA EJECUCIÓN ----------")
        for step_name, status, elapsed in execution_steps:
            logger.info(f"{step_name} | {status} | {elapsed}")
        for handler in logger.handlers:
            if isinstance(handler, ResilientFileHandler) and handler.fallback_lines:
                logger.warning(f"{handler.fallback_lines} línea(s) de este log no se pudieron escribir en la carpeta de red y quedaron en el respaldo local: {handler.fallback_path}")
        counter = next((handler for handler in logger.handlers if isinstance(handler, LevelCounter)), None)
        counts = counter.counts if counter is not None else {}
        warnings = counts.get("WARNING", 0)
        errors = counts.get("ERROR", 0) + counts.get("CRITICAL", 0)
        if exit_code == 0 and errors == 0:
            logger.info(f"RESULTADO: EXITOSA | exit code {exit_code} | líneas WARNING: {warnings} | líneas ERROR: {errors}")
        elif exit_code == 0:
            logger.error(f"RESULTADO: COMPLETADA CON ERRORES | exit code {exit_code} | líneas WARNING: {warnings} | líneas ERROR: {errors}")
        else:
            logger.error(f"RESULTADO: FALLIDA | exit code {exit_code} | líneas WARNING: {warnings} | líneas ERROR: {errors}")
    except Exception as e:
        logger.error(f"Ocurrió un error al registrar la hora de finalización de la ejecución del script:\n\n {str(e)} \n\n", exc_info=True)

def format_elapsed(seconds):
    m, s = divmod(int(seconds), 60)
    return f"{m // 60:02}:{m % 60:02}:{s:02}"

def log_step(step_name):
    '''
    Decorador para los pasos del flujo principal: registra inicio, fin, duración y resultado (OK / FALLÓ) de cada paso
    y lo agrega al resumen de la ejecución. Un paso FALLA si retorna False / None o si lanza una excepción.
    '''
    import time
    import functools
    def decorator(func):
        @functools.wraps(func)
        def wrapper(*args, **kwargs):
            logger.info(f"========== INICIO PASO: {step_name} ==========", stacklevel=2)
            begin = time.monotonic()
            status = "FALLÓ"
            try:
                result = func(*args, **kwargs)
                status = "OK" if result is not None and result is not False else "FALLÓ"
                return result
            except Exception as e:
                status = f"FALLÓ ({type(e).__name__}: {e})"
                raise
            finally:
                elapsed = format_elapsed(time.monotonic() - begin)
                execution_steps.append((step_name, status, elapsed))
                if status == "OK":
                    logger.info(f"========== FIN PASO: {step_name} | {status} | {elapsed} ==========", stacklevel=2)
                else:
                    logger.error(f"========== FIN PASO: {step_name} | {status} | {elapsed} ==========", stacklevel=2)
        return wrapper
    return decorator

def skip_step(step_name, reason, is_error=False):
    '''
    Registra en el log y en el resumen un paso que no se ejecutó: OMITIDO si su bandera está desactivada,
    NO EJECUTADO (error) si estaba activo pero le faltó un insumo.
    '''
    if is_error:
        execution_steps.append((step_name, f"NO EJECUTADO ({reason})", "-"))
        logger.error(f"========== PASO NO EJECUTADO: {step_name} | {reason} ==========", stacklevel=2)
    else:
        execution_steps.append((step_name, f"OMITIDO ({reason})", "-"))
        logger.info(f"========== PASO OMITIDO: {step_name} | {reason} ==========", stacklevel=2)

@log_step("Carga de credenciales")
def load_credentials():
    '''
    Obtiene las credenciales de las variables de entorno y levanta un error si llega a faltar alguna credencial.
    '''
    data = {
        "CASE": {"USER": os.getenv("CASE_USER"), "PASSWORD": os.getenv("CASE_PASSWORD")},
        "SAP": {"USER": os.getenv("SAP_USER"), "PASSWORD": os.getenv("SAP_PASSWORD")},
    }
    names = {("CASE", "USER"): "CASE_USER", ("CASE", "PASSWORD"): "CASE_PASSWORD", ("SAP", "USER"): "SAP_USER", ("SAP", "PASSWORD"): "SAP_PASSWORD"}
    faltantes = [
        names[(sistema, campo)]
        for sistema in ("CASE", "SAP")
        for campo in ("USER", "PASSWORD")
        if not data[sistema][campo]
    ]
    if faltantes:
        raise KeyError(f"Faltan variables de entorno de credenciales: {', '.join(faltantes)}")
    return data

def clean_folder(folder_path):
    '''
    Crea la carpeta de la ruta proporcionada si no existe, si detecta archivos en la carpeta los elimina todos.
    '''
    try:
        os.makedirs(folder_path, exist_ok=True)
        files = [file for file in os.listdir(folder_path) if os.path.isfile(os.path.join(folder_path, file))]
        if files:
            logger.info(f"Limpiando carpeta {folder_path}: {len(files)} archivo(s) anterior(es) {files}")
            for file in files:
                try:
                    os.remove(os.path.join(folder_path, file))
                except OSError as e:
                    logger.warning(f"No se pudo eliminar '{file}' (¿está abierto?): {e}")
        else:
            logger.info(f"La carpeta {folder_path} ya estaba vacía.")
    except Exception as e:
        logger.error(f"Ocurrió un error al limpiar la carpeta {folder_path}:\n\n {str(e)} \n\n", exc_info=True)

def find_chrome():
    """
    Ubica chrome.exe buscandolo en el registro de windows y en la carpeta PROGRAMFILES, Devuelve la ubicación y la versión.
    """
    import winreg
    import win32api
    candidates = []
    for hive in (winreg.HKEY_LOCAL_MACHINE, winreg.HKEY_CURRENT_USER):
        try:
            with winreg.OpenKey(hive, r"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\chrome.exe") as key:
                candidates.append(os.path.expandvars(winreg.QueryValue(key, None).strip('"')))
        except OSError:
            pass
    for base in (os.environ.get("PROGRAMFILES"), os.environ.get("PROGRAMFILES(X86)"), os.environ.get("LOCALAPPDATA")):
        if base:
            candidates.append(os.path.join(base, "Google", "Chrome", "Application", "chrome.exe"))
    for path in candidates:
        if os.path.isfile(path):
            info = win32api.GetFileVersionInfo(path, "\\")
            ms, ls = info["FileVersionMS"], info["FileVersionLS"]
            return path, f"{ms >> 16}.{ms & 0xFFFF}.{ls >> 16}.{ls & 0xFFFF}"
    raise FileNotFoundError("No se encontró Google Chrome instalado en este PC.")

def close_driver(driver):
    """Cierra Chrome de forma ordenada (así guarda en disco las cookies del CAPTCHA) y libera el perfil."""
    import psutil
    if driver is None:
        return
    processes = []
    try:
        browser = psutil.Process(driver.browser_pid)
        processes = [browser] + browser.children(recursive=True)
    except Exception:
        pass
    try:
        driver.execute_cdp_cmd("Browser.close", {})
    except Exception:
        pass
    _, alive = psutil.wait_procs(processes, timeout=10)
    driver.browser_pid = None
    try:
        driver.quit()
    except Exception as e:
        logger.warning(f"Error al cerrar el driver: {e}")
    if alive:
        logger.warning(f"{len(alive)} proceso(s) de Chrome no cerraron en 10s; se fuerza su cierre.")
    for proc in alive:
        try:
            proc.kill()
        except psutil.Error:
            pass
    psutil.wait_procs(alive, timeout=5)
    job = getattr(driver, "_bot_job", None)
    if job is not None:
        import win32job
        try:
            win32job.TerminateJobObject(job, 0)
        except Exception:
            pass
        job.Close()
        driver._bot_job = None
    logger.info("Navegador cerrado.")

def _download(url, timeout=60):
    """descarga un JSON público de Google ("Chrome for Testing") que dice dónde se descarga cada versión de Chrome y de chromedriver."""
    import ssl
    import urllib.error
    import urllib.request
    relaxed = ssl.create_default_context()
    relaxed.verify_flags &= ~ssl.VERIFY_X509_STRICT
    contexts = (ssl.create_default_context(), relaxed)
    for i, context in enumerate(contexts):
        try:
            with urllib.request.urlopen(url, context=context, timeout=timeout) as response:
                return response.read()
        except urllib.error.URLError as e:
            if not isinstance(e.reason, ssl.SSLCertVerificationError) or i == len(contexts) - 1:
                raise

def get_chromedriver(major, force=False):
    """
    Obtiene el chromedriver de acuerdo a la version (major) dada, si no lo encuentra, 
    lo descarga junto con su patcher (clase de undetected_chromedriver (uc) que modifica el ejecutable para que las páginas web lo detecten menos.)
    y además limpia las carpetas de versiones anteriores del chromedriver
    """
    import io
    import json
    import shutil
    import zipfile
    from undetected_chromedriver.patcher import Patcher

    CHROME_FOR_TESTING_URL = "https://googlechromelabs.github.io/chrome-for-testing/latest-versions-per-milestone-with-downloads.json"

    drivers_dir = BROWSER_DATA_PATH / "drivers"
    target = drivers_dir / str(major) / "chromedriver.exe"
    if target.is_file() and not force:
        return target
    drivers_dir.mkdir(parents=True, exist_ok=True)
    logger.info(f"Descargando chromedriver para Chrome {major} (solo ocurre cuando Chrome se actualiza)...")
    milestone = json.loads(_download(CHROME_FOR_TESTING_URL))["milestones"][str(major)]
    url = next(d["url"] for d in milestone["downloads"]["chromedriver"] if d["platform"] == "win32")
    with zipfile.ZipFile(io.BytesIO(_download(url))) as package:
        data = package.read(next(n for n in package.namelist() if n.endswith("chromedriver.exe")))
    target.parent.mkdir(parents=True, exist_ok=True)
    temp_exe = target.with_name("chromedriver_tmp.exe")
    temp_exe.write_bytes(data)
    patcher = Patcher(executable_path=str(temp_exe), version_main=major)
    patcher.auto()
    if not patcher.is_binary_patched(str(temp_exe)):
        with open(temp_exe, "ab") as file:
            file.write(b"undetected chromedriver")
        logger.warning("uc no encontró qué parchear en este chromedriver; se usará sin parche.")
    os.replace(temp_exe, target)
    for old in drivers_dir.iterdir():
        if old.is_dir() and old.name != str(major):
            shutil.rmtree(old, ignore_errors=True)
    logger.info(f"chromedriver {major} listo en: {target}")
    return target

def _kill_profile_orphans(profile):
    """
    Cierra un Chrome que haya quedado abierto con este perfil (p. ej. de un script que murió antes de cerrarlo).
    """
    import psutil
    target = os.path.normcase(str(profile))
    orphans = []
    for proc in psutil.process_iter(["name", "cmdline"]):
        try:
            if (proc.info["name"] or "").lower() != "chrome.exe":
                continue
            for arg in proc.info["cmdline"] or []:
                if arg.startswith("--user-data-dir=") and os.path.normcase(arg.split("=", 1)[1].strip('"')) == target:
                    orphans.append(proc)
                    break
        except psutil.Error:
            continue
    for proc in orphans:
        try:
            proc.kill()
        except psutil.Error:
            pass
    psutil.wait_procs(orphans, timeout=10)
    if orphans:
        logger.warning(f"Se cerraron {len(orphans)} procesos de Chrome huérfanos del perfil {profile.name}.")

def _merge_dict(base, extra):
    for key, value in extra.items():
        if isinstance(value, dict) and isinstance(base.get(key), dict):
            _merge_dict(base[key], value)
        else:
            base[key] = value
    return base

def _write_preferences(profile):
    import json
    """Fija las mismas preferencias en todos los PC y guarda el archivo en ASCII puro: uc lo relee como latin-1 en cada
    arranque, y en un perfil reutilizado cualquier tilde/ñ (p. ej. en una ruta) se corrompería más en cada ejecución."""
    prefs_path = profile / "Default" / "Preferences"
    prefs = {}
    if prefs_path.is_file():
        try:
            prefs = json.loads(prefs_path.read_text(encoding="utf-8"))
        except (ValueError, UnicodeDecodeError):
            logger.warning(f"Preferencias del perfil {profile.name} dañadas; se regeneran.")
    downloads = str(Path.home() / "Downloads")
    os.makedirs(downloads, exist_ok=True)
    _merge_dict(prefs, {
        "download": {"default_directory": downloads, "prompt_for_download": False, "directory_upgrade": True},
        "savefile": {"default_directory": downloads},
        "credentials_enable_service": False,
        "autofill": {"profile_enabled": False, "credit_card_enabled": False},
        "translate": {"enabled": False},
        "profile": {
            "exited_cleanly": True,
            "password_manager_enabled": False,
            "password_manager_leak_detection": False,
            "default_content_setting_values": {"automatic_downloads": 1, "notifications": 2},
        },
    })
    prefs_path.parent.mkdir(parents=True, exist_ok=True)
    temp_path = prefs_path.with_name("Preferences.tmp")
    temp_path.write_text(json.dumps(prefs, ensure_ascii=True), encoding="ascii")
    os.replace(temp_path, prefs_path)

def _prepare_profile(profile):
    '''
    Elimina todos los archivos innecesarios del perfil que crecen con el uso, si perfil aun asi supera los el máximo de MB, 
    reinicia por completo el perfil, además configura las preferencias del navegador
    '''
    """Deja el perfil siempre en el mismo punto de partida y con tamaño acotado. Retorna su tamaño en MB."""
    import shutil

    BROWSER_PRUNE_ROOT = (
        "ShaderCache", "GrShaderCache", "GraphiteDawnCache", "GPUPersistentCache", "Crashpad", "BrowserMetrics",
        "CrashpadMetrics", "optimization_guide_model_store", "OptGuideOnDevice", "screen_ai", "component_crx_cache",
        "extensions_crx_cache", "Webstore Downloads", "segmentation_platform", "SwReporter", "Snapshots"
    )

    BROWSER_PRUNE_DEFAULT = (
        "Cache", "Code Cache", "GPUCache", "DawnGraphiteCache", "DawnWebGPUCache", "DawnCache",
        "Service Worker", "Sessions", "Session Storage", "History", "Visited Links", "Top Sites",
        "Favicons", "Shortcuts", "Network Action Predictor", "blob_storage", "Download Service",
        "optimization_guide", "Feature Engagement Tracker", "Segmentation Platform", "shared_proto_db",
        "commerce_subscription_db", "discounts_db", "parcel_tracking_db", "chrome_cart_db",
        "Site Characteristics Database", "BudgetDatabase", "heavy_ad_intervention_opt_out", "GCM Store"
    )

    try:
        (profile / "lockfile").unlink(missing_ok=True)
    except PermissionError:
        _kill_profile_orphans(profile)
    for base, prefixes in ((profile, BROWSER_PRUNE_ROOT), (profile / "Default", BROWSER_PRUNE_DEFAULT)):
        if not base.is_dir():
            continue
        for item in base.iterdir():
            if item.name.startswith(prefixes) or item.suffix == ".pma":
                try:
                    if item.is_dir():
                        shutil.rmtree(item)
                    else:
                        item.unlink()
                except OSError as e:
                    logger.warning(f"No se pudo limpiar {item}: {e}")
    size_mb = sum(f.stat().st_size for f in profile.rglob("*") if f.is_file()) / 2**20 if profile.is_dir() else 0
    _prepare_profile.was_reset = False
    if size_mb > BROWSER_PROFILE_MAX_MB:
        if WARM_PROFILE:
            logger.warning(f"El perfil {profile.name} ocupa {size_mb:.0f} MB (límite {BROWSER_PROFILE_MAX_MB} MB); se conserva para mantener las cookies de Google.")
        else:
            logger.warning(f"El perfil {profile.name} ocupa {size_mb:.0f} MB (límite {BROWSER_PROFILE_MAX_MB} MB); se reinicia.")
            shutil.rmtree(profile, ignore_errors=True)
            size_mb = 0
            _prepare_profile.was_reset = True
    _write_preferences(profile)
    return size_mb

BROWSER_ARGS = (
    "--lang=es-CO",
    "--disable-background-timer-throttling",
    "--disable-backgrounding-occluded-windows",
    "--disable-renderer-backgrounding",
    "--disable-features=CalculateNativeWinOcclusion,IntensiveWakeUpThrottling,OptimizationGuideModelDownloading,OptimizationHintsFetching,OptimizationTargetPrediction,OptimizationHints",
    "--disable-component-update",
    "--disable-extensions",
    "--disable-default-apps",
    "--disk-cache-size=52428800",
    "--hide-crash-restore-bubble",
)

def _launch_browser(chrome_path, major, driver_path, profile, zoom_percentage):
    import undetected_chromedriver as uc

    options = uc.ChromeOptions()
    for arg in BROWSER_ARGS:
        options.add_argument(arg)
    options.add_argument(f"--force-device-scale-factor={zoom_percentage / 100.0}")
    options.add_argument("about:blank")
    return uc.Chrome(
        options=options, user_data_dir=str(profile), driver_executable_path=str(driver_path),
        browser_executable_path=chrome_path, version_main=major
    )

def _free_port():
    import socket
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as sock:
        sock.bind(("127.0.0.1", 0))
        return sock.getsockname()[1]

def _launch_plain_chrome(chrome_path, profile, port, zoom_percentage, start_url="about:blank", minimal_args=False):
    import subprocess
    if minimal_args:
        args = [
            chrome_path,
            f"--remote-debugging-port={port}",
            f"--user-data-dir={profile}",
            "--no-first-run",
            "--no-default-browser-check",
            start_url,
        ]
    else:
        args = [
            chrome_path,
            f"--remote-debugging-port={port}",
            f"--user-data-dir={profile}",
            "--no-first-run",
            "--no-default-browser-check",
            *BROWSER_ARGS,
            f"--force-device-scale-factor={zoom_percentage / 100.0}",
            start_url,
        ]
    return subprocess.Popen(args, close_fds=True)

def _connect_driver(driver_path, port, process):
    import time
    from selenium import webdriver
    from selenium.webdriver.chrome.options import Options
    from selenium.webdriver.chrome.service import Service
    options = Options()
    options.add_experimental_option("debuggerAddress", f"127.0.0.1:{port}")
    deadline = time.time() + 30
    last_error = None
    while time.time() < deadline:
        try:
            driver = webdriver.Chrome(service=Service(str(driver_path)), options=options)
            driver.browser_pid = process.pid
            return driver
        except Exception as e:
            last_error = e
            time.sleep(1)
    raise RuntimeError(f"No fue posible conectar con el navegador en el puerto {port}: {last_error}")

def _attach_driver(chrome_path, driver_path, profile, zoom_percentage):
    _kill_profile_orphans(profile)
    port = _free_port()
    process = _launch_plain_chrome(chrome_path, profile, port, zoom_percentage)
    try:
        return _connect_driver(driver_path, port, process)
    except RuntimeError:
        try:
            process.terminate()
        except Exception:
            pass
        _kill_profile_orphans(profile)
        raise

def _kill_on_close_job(*pids):
    """Agrupa Chrome y chromedriver en un 'job' de Windows: si el script muere (error, Ctrl+C, cierran la consola),
    Windows los cierra también y no quedan navegadores huérfanos consumiendo memoria ni bloqueando el perfil."""
    import win32api
    import win32con
    import win32job
    job = win32job.CreateJobObject(None, "")
    info = win32job.QueryInformationJobObject(job, win32job.JobObjectExtendedLimitInformation)
    info["BasicLimitInformation"]["LimitFlags"] |= win32job.JOB_OBJECT_LIMIT_KILL_ON_JOB_CLOSE
    win32job.SetInformationJobObject(job, win32job.JobObjectExtendedLimitInformation, info)
    for pid in pids:
        try:
            handle = win32api.OpenProcess(win32con.PROCESS_SET_QUOTA | win32con.PROCESS_TERMINATE, False, pid)
            try:
                win32job.AssignProcessToJobObject(job, handle)
            finally:
                handle.Close()
        except Exception as e:
            logger.warning(f"No se pudo asociar el proceso {pid} al job del navegador: {e}")
    return job

def open_driver(url, zoom_percentage=80):
    import shutil
    import selenium
    import undetected_chromedriver as uc
    '''
    Inicializa el driver de chrome
    '''
    driver = None
    try:
        logger.info(f"Iniciando navegador...")
        chrome_path, chrome_version = find_chrome()
        major = int(chrome_version.split(".")[0])
        driver_path = get_chromedriver(major)
        profile = BROWSER_DATA_PATH / "perfil"

        mode = "uc"
        profile_reset = False
        if ATTACH_MODE:
            try:
                size_mb = _prepare_profile(profile)
                profile_reset = profile_reset or _prepare_profile.was_reset
                driver = _attach_driver(chrome_path, driver_path, profile, zoom_percentage)
                mode = "attach"
            except Exception as e:
                logger.warning(f"No fue posible abrir Chrome en modo attach, se usa el modo uc: {str(e).strip().splitlines()[0] if str(e).strip() else type(e).__name__}")
                driver = None
        if driver is None:
            for attempt in range(1, 4):
                size_mb = _prepare_profile(profile)
                profile_reset = profile_reset or _prepare_profile.was_reset
                try:
                    driver = _launch_browser(chrome_path, major, driver_path, profile, zoom_percentage)
                    break
                except Exception as e:
                    if attempt == 3:
                        raise
                    logger.warning(f"Chrome no arrancó (intento {attempt}/3): {str(e).strip().splitlines()[0] if str(e).strip() else type(e).__name__}")
                    _kill_profile_orphans(profile)
                    if "only supports chrome version" in str(e).lower():
                        driver_path = get_chromedriver(major, force=True)
                    elif attempt == 2:
                        logger.warning(f"Se reinicia el perfil {profile.name} por posible daño.")
                        shutil.rmtree(profile, ignore_errors=True)
                        profile_reset = True
        driver._bot_job = _kill_on_close_job(driver.browser_pid, driver.service.process.pid)
        logger.info(f"Navegador listo | Chrome {chrome_version} | {chrome_path} | perfil {profile.name} ({size_mb:.0f} MB) | modo {mode} | uc {uc.__version__} | selenium {selenium.__version__}")
        for handle in driver.window_handles:
            if handle != driver.current_window_handle:
                driver.switch_to.window(handle)
                driver.close()
        driver.switch_to.window(driver.window_handles[0])
        driver.maximize_window()
        logger.info(f"Abriendo: {url}")
        driver.get(url)
        try:
            webdriver_flag = driver.execute_script("return navigator.webdriver")
        except Exception:
            webdriver_flag = None
        driver._bot_launch_info = {
            "mode": mode, "chrome": chrome_version, "profile_mb": size_mb,
            "profile_reset": profile_reset, "webdriver": webdriver_flag,
        }
        logger.info(f"Navegador en modo {mode} | webdriver {webdriver_flag}")
        return driver
    except Exception as e:
        logger.error(f"Ocurrió un error al iniciar el navegador:\n\n {str(e)} \n\n", exc_info=True)
        if driver is not None:
            close_driver(driver)

def _xpath_literal(value):
    """Escapa un texto para usarlo dentro de una expresión XPath (evita que comillas rompan/alteren el selector)."""
    if "'" not in value:
        return f"'{value}'"
    if '"' not in value:
        return f'"{value}"'
    parts = value.split("'")
    return "concat(" + ", \"'\", ".join(f"'{p}'" for p in parts) + ")"

def find_element(driver, locator: ElementLocator):
    '''
    Encuentra un elemento dentro del un driver usando un selector de cualquiera de los siguientes tipos: [ID, XPATH, CSS_SELECTOR]
    '''
    from selenium.webdriver.common.by import By
    if locator.by == "text":
        final_locator = (By.XPATH, f"//*[contains(text(), {_xpath_literal(locator.value)})]")
    else:
        by_map = {"id": By.ID, "xpath": By.XPATH, "css": By.CSS_SELECTOR}
        final_locator = (by_map[locator.by], locator.value)
    return driver.find_element(*final_locator)

def interact_with_element(driver, locator: ElementLocator, options: Optional[InteractionOptions] = None):
    import time
    from selenium.webdriver.common.keys import Keys
    from selenium.webdriver.common.action_chains import ActionChains
    from selenium.common.exceptions import WebDriverException, NoSuchWindowException, InvalidSessionIdException
    if driver is None:
        raise RuntimeError("El navegador no está disponible (driver = None).")
    options = options or InteractionOptions()
    deadline = time.monotonic() + options.timeout
    attempt = 0
    last_error = None
    while True:
        attempt += 1
        try:
            element = find_element(driver, locator)
            if options.scroll:
                if options.scroll_type == "actionchains":
                    ActionChains(driver).move_to_element(element).perform()
                elif options.scroll_type == "js_classic":
                    driver.execute_script("arguments[0].scrollIntoView(true);", element)
                elif options.scroll_type == "js_behaviour":
                    driver.execute_script("arguments[0].scrollIntoView({behavior: 'auto', block: 'center', inline: 'nearest'});", element)
                elif options.scroll_type == "js_coords":
                    y = element.location['y']
                    driver.execute_script("window.scrollTo(0, arguments[0]);", y - 200)
            if options.click:
                if options.click_type == "classic":
                    element.click()
                elif options.click_type == "actionchains":
                    ActionChains(driver).click(element).perform()
                elif options.click_type == "javascript":
                    driver.execute_script("arguments[0].click();", element)
            if options.paste:
                ActionChains(driver).click(element).key_down(Keys.CONTROL).send_keys('v').key_up(Keys.CONTROL).perform()
            if options.clear:
                element.clear()
            if options.send_text:
                element.send_keys(options.send_text)
            if options.enter:
                element.send_keys(Keys.RETURN)
            return element
        except (NoSuchWindowException, InvalidSessionIdException):
            # El navegador fue cerrado: no tiene sentido seguir reintentando
            raise
        except WebDriverException as e:
            last_error = e
        if time.monotonic() >= deadline:
            raise TimeoutError(f"No fue posible interactuar con el elemento '{locator.value}' después de {attempt} intentos ({options.timeout}s).") from last_error
        if attempt == 1 or attempt % 10 == 0:
            print(f"reintentando... {locator.value}...")
        time.sleep(0.5)

def capture_browser_state(driver, context):
    '''
    Deja en el log la URL y el título de la página donde quedó el navegador al fallar, y guarda una captura de pantalla
    en la carpeta execution_errors para poder ver exactamente qué mostraba la página.
    '''
    from datetime import datetime
    if driver is None:
        logger.warning(f"[{context}] No hay navegador abierto para capturar su estado.")
        return
    try:
        logger.error(f"[{context}] Página al fallar: URL='{driver.current_url}' | título='{driver.title}'")
        screenshot_path = LOGS_FOLDER_PATH / "execution_errors" / f"captura_{context}_{datetime.now().strftime('%d_%m_%Y_%H_%M_%S')}.png"
        if driver.save_screenshot(str(screenshot_path)):
            logger.error(f"[{context}] Captura de pantalla guardada en: {screenshot_path}")
    except Exception as e:
        logger.warning(f"[{context}] No fue posible capturar el estado del navegador: {e}")

def get_credential(system, field):
    if config is None:
        raise RuntimeError("Las credenciales no han sido cargadas.")
    return config[system][field]

CAPTCHA_STATE_JS = """
const solved = Array.from(document.querySelectorAll('textarea[name="g-recaptcha-response"]')).some(t => t.value.length > 0);
if (solved) return 'solved';
const challenge = Array.from(document.querySelectorAll('iframe[src*="recaptcha"][src*="bframe"]'))
    .some(f => getComputedStyle(f).visibility === 'visible' && f.getBoundingClientRect().height > 0);
return challenge ? 'challenge' : 'pending';
"""

def captcha_state(driver):
    """'solved' si Google ya validó el CAPTCHA, 'challenge' si está mostrando el reto de imágenes, 'pending' si aún no decide."""
    from selenium.common.exceptions import WebDriverException, NoSuchWindowException, InvalidSessionIdException

    try:
        return driver.execute_script(CAPTCHA_STATE_JS)
    except (NoSuchWindowException, InvalidSessionIdException):
        raise
    except WebDriverException:
        return "pending"


def _human_type(driver, element, text):
    import time
    import random
    from selenium.webdriver.common.action_chains import ActionChains
    ActionChains(driver).click(element).perform()
    if element.get_attribute("value"):
        element.clear()
    for char in text:
        element.send_keys(char)
        time.sleep(random.uniform(0.06, 0.18))
        if random.random() < 0.08:
            time.sleep(random.uniform(0.3, 0.7))
    driver._bot_last_field = element

def _fill_login_field(driver, locator: ElementLocator, text):
    import time
    import random
    if not HUMAN_INPUT:
        interact_with_element(driver, locator, InteractionOptions(send_text=text))
        return
    element = interact_with_element(driver, locator)
    _human_type(driver, element, text)
    time.sleep(random.uniform(0.4, 1.0))

def _bezier_points(origin, target, view_w, view_h):
    import random
    def clamp(x, y):
        return int(round(min(max(x, 1), view_w - 1))), int(round(min(max(y, 1), view_h - 1)))
    dx, dy = target[0] - origin[0], target[1] - origin[1]
    c1 = (origin[0] + dx * random.uniform(0.15, 0.4) + random.uniform(-0.2, 0.2) * abs(dy), origin[1] + dy * random.uniform(0.0, 0.3) + random.uniform(-0.2, 0.2) * abs(dx))
    c2 = (origin[0] + dx * random.uniform(0.6, 0.9) + random.uniform(-0.1, 0.1) * abs(dy), origin[1] + dy * random.uniform(0.7, 1.0) + random.uniform(-0.1, 0.1) * abs(dx))
    steps = random.randint(25, 40)
    points = []
    for i in range(1, steps + 1):
        u = i / steps
        t = u * u * (3 - 2 * u)
        mt = 1 - t
        x = mt**3 * origin[0] + 3 * mt**2 * t * c1[0] + 3 * mt * t**2 * c2[0] + t**3 * target[0]
        y = mt**3 * origin[1] + 3 * mt**2 * t * c1[1] + 3 * mt * t**2 * c2[1] + t**3 * target[1]
        point = clamp(x, y)
        if i == steps:
            point = clamp(*target)
        points.append(point)
    return points

def _human_move_and_click(driver, iframe_element):
    import time
    import random
    from selenium.webdriver.common.actions.action_builder import ActionBuilder
    driver.switch_to.default_content()
    driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", iframe_element)
    time.sleep(random.uniform(0.2, 0.5))
    frame_left, frame_top = driver.execute_script("const r = arguments[0].getBoundingClientRect(); return [r.left, r.top];", iframe_element)
    view_w, view_h = driver.execute_script("return [window.innerWidth, window.innerHeight];")
    origin = None
    last_field = getattr(driver, "_bot_last_field", None)
    if last_field is not None:
        try:
            origin = driver.execute_script("const r = arguments[0].getBoundingClientRect(); return [r.left + r.width / 2, r.top + r.height / 2];", last_field)
        except Exception:
            origin = None
    if origin is None:
        origin = [random.uniform(0.1, 0.9) * view_w, random.uniform(0.05, 0.5) * view_h]
    try:
        driver.switch_to.frame(iframe_element)
        anchor = interact_with_element(driver, ElementLocator("id", "recaptcha-anchor"), InteractionOptions(scroll=False))
        anchor_x, anchor_y = driver.execute_script("const r = arguments[0].getBoundingClientRect(); return [r.left + r.width / 2, r.top + r.height / 2];", anchor)
    finally:
        driver.switch_to.default_content()
    target = (frame_left + anchor_x + random.uniform(-4, 4), frame_top + anchor_y + random.uniform(-4, 4))
    points = _bezier_points(origin, target, view_w, view_h)
    for point in points:
        builder = ActionBuilder(driver, duration=random.randint(8, 25))
        builder.pointer_action.move_to_location(*point)
        builder.perform()
    time.sleep(random.uniform(0.15, 0.45))
    builder = ActionBuilder(driver)
    builder.pointer_action.pointer_down()
    builder.perform()
    time.sleep(random.uniform(0.06, 0.14))
    builder = ActionBuilder(driver)
    builder.pointer_action.pointer_up()
    builder.perform()
    return points[-1]

def _captcha_result_line(driver, result, final, decision_s, user_s, entry="directa"):
    info = getattr(driver, "_bot_launch_info", None) or {}
    webdriver_flag = info.get("webdriver")
    profile_mb = info.get("profile_mb")
    profile_reset = info.get("profile_reset")
    return (
        f"CAPTCHA_RESULT | resultado={result} | final={final} | decision_s={decision_s:.1f} | "
        f"usuario_s={'-' if user_s is None else f'{user_s:.1f}'} | modo={info.get('mode', '?')} | entrada={entry} | "
        f"teclado={info.get('keyboard', '-')} | anchor={info.get('anchor', '-')} | "
        f"webdriver={'?' if webdriver_flag is None else str(bool(webdriver_flag)).lower()} | "
        f"chrome={info.get('chrome', '?')} | perfil_mb={'?' if profile_mb is None else f'{profile_mb:.0f}'} | "
        f"perfil_reiniciado={'?' if profile_reset is None else ('si' if profile_reset else 'no')} | "
        f"equipo={os.environ.get('COMPUTERNAME', '?')} | bot=causaciones"
    )

def _captcha_decision_line(driver, result, decision_s, entry):
    info = getattr(driver, "_bot_launch_info", None) or {}
    profile_mb = info.get("profile_mb")
    profile_reset = info.get("profile_reset")
    return (
        f"CAPTCHA_DECISION | resultado={result} | decision_s={decision_s:.1f} | modo={info.get('mode', '?')} | entrada={entry} | "
        f"teclado={info.get('keyboard', '-')} | anchor={info.get('anchor', '-')} | "
        f"chrome={info.get('chrome', '?')} | perfil_mb={'?' if profile_mb is None else f'{profile_mb:.0f}'} | "
        f"perfil_reiniciado={'?' if profile_reset is None else ('si' if profile_reset else 'no')} | "
        f"equipo={os.environ.get('COMPUTERNAME', '?')} | bot=causaciones"
    )

def _cdp_targets(port):
    import json
    import urllib.request
    opener = urllib.request.build_opener(urllib.request.ProxyHandler({}))
    with opener.open(f"http://127.0.0.1:{port}/json/list", timeout=5) as response:
        return json.loads(response.read().decode("utf-8"))

def _xpath_expression(xpath):
    import json
    return f"document.evaluate({json.dumps(xpath)}, document, null, 9, null).singleNodeValue"

CDP_KEY_CODES = {
    0x02: "Digit1", 0x03: "Digit2", 0x04: "Digit3", 0x05: "Digit4", 0x06: "Digit5", 0x07: "Digit6", 0x08: "Digit7",
    0x09: "Digit8", 0x0A: "Digit9", 0x0B: "Digit0", 0x0C: "Minus", 0x0D: "Equal",
    0x10: "KeyQ", 0x11: "KeyW", 0x12: "KeyE", 0x13: "KeyR", 0x14: "KeyT", 0x15: "KeyY", 0x16: "KeyU", 0x17: "KeyI",
    0x18: "KeyO", 0x19: "KeyP", 0x1A: "BracketLeft", 0x1B: "BracketRight",
    0x1E: "KeyA", 0x1F: "KeyS", 0x20: "KeyD", 0x21: "KeyF", 0x22: "KeyG", 0x23: "KeyH", 0x24: "KeyJ", 0x25: "KeyK",
    0x26: "KeyL", 0x27: "Semicolon", 0x28: "Quote", 0x29: "Backquote", 0x2B: "Backslash",
    0x2C: "KeyZ", 0x2D: "KeyX", 0x2E: "KeyC", 0x2F: "KeyV", 0x30: "KeyB", 0x31: "KeyN", 0x32: "KeyM",
    0x33: "Comma", 0x34: "Period", 0x35: "Slash", 0x39: "Space", 0x56: "IntlBackslash",
}

def _key_fields(char):
    import win32api
    result = win32api.VkKeyScan(char)
    if result == -1:
        return None
    vk = result & 0xFF
    state = (result >> 8) & 0xFF
    code = CDP_KEY_CODES.get(win32api.MapVirtualKey(vk, 0))
    if vk == 0xFF or code is None or state & 6:
        return None
    return {"vk": vk, "code": code, "shift": bool(state & 1)}

class CdpSession:
    def __init__(self, ws_url, pid=None):
        import websocket
        self.ws = websocket.create_connection(ws_url, timeout=15, suppress_origin=True, http_no_proxy=["127.0.0.1", "localhost"])
        self.call_id = 0
        self.context_id = None
        self.pid = pid
        self.last_point = None
        self.keyboard = "cdp_completo"

    def close(self):
        try:
            self.ws.close()
        except Exception:
            pass

    def send(self, method, params=None):
        import json
        self.call_id += 1
        call_id = self.call_id
        self.ws.send(json.dumps({"id": call_id, "method": method, "params": params or {}}))
        while True:
            message = json.loads(self.ws.recv())
            if message.get("id") != call_id:
                continue
            if "error" in message:
                raise RuntimeError(f"CDP {method}: {message['error'].get('message')}")
            return message.get("result", {})

    def evaluate(self, expression):
        last_error = None
        for attempt in range(3):
            try:
                if self.context_id is None:
                    frame_id = self.send("Page.getFrameTree")["frameTree"]["frame"]["id"]
                    self.context_id = self.send("Page.createIsolatedWorld", {"frameId": frame_id, "worldName": "bot_world"})["executionContextId"]
                result = self.send("Runtime.evaluate", {"expression": expression, "contextId": self.context_id, "returnByValue": True, "awaitPromise": True})
            except RuntimeError as e:
                last_error = e
                self.context_id = None
                time.sleep(0.5)
                continue
            if "exceptionDetails" in result:
                details = result["exceptionDetails"]
                raise RuntimeError(f"CDP Runtime.evaluate: {details.get('exception', {}).get('description') or details.get('text')}")
            return result["result"].get("value")
        raise last_error

    def wait_for(self, xpath, timeout=30):
        deadline = time.monotonic() + timeout
        while True:
            try:
                if self.evaluate(f"{_xpath_expression(xpath)} !== null"):
                    return
            except RuntimeError:
                pass
            if time.monotonic() > deadline:
                raise RuntimeError(f"No apareció el elemento '{xpath}' en {timeout}s.")
            time.sleep(0.5)

    def click_at(self, x, y, view_w, view_h):
        import random
        if CAPTCHA_CLICK_METHOD == "os":
            try:
                _os_move_click(self.pid, (x, y), view_w)
                self.last_point = (x, y)
                return "os"
            except Exception as e:
                logger.warning(f"No fue posible el clic con eventos del sistema, se usa el clic CDP: {str(e).strip().splitlines()[0] if str(e).strip() else type(e).__name__}")
        try:
            origin = self.last_point or (random.uniform(0.1, 0.9) * view_w, random.uniform(0.05, 0.5) * view_h)
            points = _bezier_points(origin, (x, y), view_w, view_h)
            _cdp_click(self, points)
            self.last_point = points[-1]
            return "cdp"
        except Exception as e:
            logger.warning(f"No fue posible el clic CDP: {str(e).strip().splitlines()[0] if str(e).strip() else type(e).__name__}")
        return None

    def select_all(self):
        key = {"key": "Control", "code": "ControlLeft", "windowsVirtualKeyCode": 17, "nativeVirtualKeyCode": 17}
        letter = {"key": "a", "code": "KeyA", "windowsVirtualKeyCode": 65, "nativeVirtualKeyCode": 65}
        self.send("Input.dispatchKeyEvent", {"type": "rawKeyDown", "modifiers": 2, **key})
        self.send("Input.dispatchKeyEvent", {"type": "rawKeyDown", "modifiers": 2, "commands": ["selectAll"], **letter})
        self.send("Input.dispatchKeyEvent", {"type": "keyUp", "modifiers": 2, **letter})
        self.send("Input.dispatchKeyEvent", {"type": "keyUp", "modifiers": 0, **key})

    def type_char(self, char):
        import random
        fields = _key_fields(char)
        base = {"key": char, "text": char, "unmodifiedText": char}
        shift = False
        if fields is None:
            self.keyboard = "cdp_simple"
        else:
            base.update({"code": fields["code"], "windowsVirtualKeyCode": fields["vk"], "nativeVirtualKeyCode": fields["vk"]})
            shift = fields["shift"]
        shift_key = {"key": "Shift", "code": "ShiftLeft", "windowsVirtualKeyCode": 16, "nativeVirtualKeyCode": 16}
        if shift:
            self.send("Input.dispatchKeyEvent", {"type": "rawKeyDown", "modifiers": 8, **shift_key})
            time.sleep(random.uniform(0.02, 0.06))
        modifiers = 8 if shift else 0
        self.send("Input.dispatchKeyEvent", {"type": "keyDown", "modifiers": modifiers, **base})
        up = {k: v for k, v in base.items() if k not in ("text", "unmodifiedText")}
        self.send("Input.dispatchKeyEvent", {"type": "keyUp", "modifiers": modifiers, **up})
        if shift:
            time.sleep(random.uniform(0.02, 0.06))
            self.send("Input.dispatchKeyEvent", {"type": "keyUp", "modifiers": 0, **shift_key})

    def type_text(self, xpath, text):
        import random
        self.wait_for(xpath)
        deadline = time.monotonic() + 30
        while time.monotonic() < deadline and self.evaluate("document.readyState") != "complete":
            time.sleep(0.3)
        for attempt in range(1, 4):
            left, top, width, height, view_w, view_h, current = self.evaluate(
                "(() => { const el = " + _xpath_expression(xpath) + "; el.scrollIntoView({block: 'center'}); const r = el.getBoundingClientRect(); "
                "return [r.left, r.top, r.width, r.height, window.innerWidth, window.innerHeight, (el.value || '').length]; })()"
            )
            if self.click_at(left + width * random.uniform(0.3, 0.7), top + height * random.uniform(0.3, 0.7), view_w, view_h) is None:
                self.evaluate("(() => { const el = " + _xpath_expression(xpath) + "; el.focus(); })()")
            time.sleep(random.uniform(0.2, 0.5))
            if attempt > 1 or current:
                self.select_all()
            for char in text:
                self.type_char(char)
                time.sleep(random.uniform(0.06, 0.18))
                if random.random() < 0.08:
                    time.sleep(random.uniform(0.3, 0.7))
            typed = self.evaluate(_xpath_expression(xpath) + ".value") or ""
            if typed == text:
                break
            if attempt == 3:
                raise RuntimeError(f"El campo {xpath} no quedó con el valor esperado tras 3 intentos.")
            logger.warning(f"El campo {xpath} quedó con {len(typed)} de {len(text)} caracteres; se vuelve a escribir (intento {attempt}/3)")
        time.sleep(random.uniform(0.4, 1.0))

def _cdp_anchor_center(port):
    for target in _cdp_targets(port):
        url = target.get("url", "")
        if target.get("type") == "iframe" and "recaptcha" in url and "anchor" in url:
            session = CdpSession(target["webSocketDebuggerUrl"])
            try:
                return session.evaluate("(() => { const r = document.getElementById('recaptcha-anchor').getBoundingClientRect(); return [r.left + r.width / 2, r.top + r.height / 2]; })()")
            finally:
                session.close()
    return None

def _cdp_captcha_state(session):
    return session.evaluate("(() => {" + CAPTCHA_STATE_JS + "})()")

def _chrome_process_tree(pid):
    import psutil
    tree = {pid}
    try:
        tree.update(child.pid for child in psutil.Process(pid).children(recursive=True))
    except psutil.Error:
        pass
    return tree

def _find_chrome_render_window(tree):
    import win32gui
    import win32process
    windows = []
    def collect(hwnd, _):
        if win32gui.IsWindowVisible(hwnd) and win32gui.GetClassName(hwnd) == "Chrome_WidgetWin_1" and win32process.GetWindowThreadProcessId(hwnd)[1] in tree:
            windows.append(hwnd)
        return True
    win32gui.EnumWindows(collect, None)
    for window in windows:
        children = []
        def collect_child(hwnd, _):
            if win32gui.IsWindowVisible(hwnd) and win32gui.GetClassName(hwnd) == "Chrome_RenderWidgetHostHWND":
                children.append(hwnd)
            return True
        win32gui.EnumChildWindows(window, collect_child, None)
        if children:
            return window, children[0]
    raise RuntimeError("No se encontró la ventana visible de Chrome.")

def _focus_chrome_window(window):
    import win32api
    import win32con
    import win32gui
    if win32gui.IsIconic(window):
        win32gui.ShowWindow(window, win32con.SW_RESTORE)
    if win32gui.GetForegroundWindow() == window:
        return
    win32api.keybd_event(win32con.VK_MENU, 0, 0, 0)
    try:
        win32gui.SetForegroundWindow(window)
    except Exception:
        pass
    finally:
        win32api.keybd_event(win32con.VK_MENU, 0, win32con.KEYEVENTF_KEYUP, 0)
    time.sleep(0.4)

def _bring_chrome_to_front(pid):
    window, _ = _find_chrome_render_window(_chrome_process_tree(pid))
    _focus_chrome_window(window)

def _os_move_click(pid, target, view_w):
    import ctypes
    import random
    import win32api
    import win32con
    import win32gui
    import win32process
    user32 = ctypes.windll.user32
    user32.SetThreadDpiAwarenessContext.argtypes = [ctypes.c_void_p]
    user32.SetThreadDpiAwarenessContext.restype = ctypes.c_void_p
    previous = user32.SetThreadDpiAwarenessContext(ctypes.c_void_p(-4))
    try:
        window, render = _find_chrome_render_window(_chrome_process_tree(pid))
        _focus_chrome_window(window)
        left, top, right, _ = win32gui.GetWindowRect(render)
        scale = (right - left) / view_w
        screen_target = (left + target[0] * scale, top + target[1] * scale)
        origin = win32api.GetCursorPos()
        virtual_left = win32api.GetSystemMetrics(win32con.SM_XVIRTUALSCREEN)
        virtual_top = win32api.GetSystemMetrics(win32con.SM_YVIRTUALSCREEN)
        virtual_w = win32api.GetSystemMetrics(win32con.SM_CXVIRTUALSCREEN)
        virtual_h = win32api.GetSystemMetrics(win32con.SM_CYVIRTUALSCREEN)
        relative_points = _bezier_points(
            (origin[0] - virtual_left, origin[1] - virtual_top),
            (screen_target[0] - virtual_left, screen_target[1] - virtual_top),
            virtual_w, virtual_h
        )
        screen_points = [(x + virtual_left, y + virtual_top) for x, y in relative_points]
        hit = win32gui.WindowFromPoint(screen_points[-1])
        hit_pid = win32process.GetWindowThreadProcessId(hit)[1] if hit else None
        if hit_pid not in _chrome_process_tree(pid):
            raise RuntimeError(f"El punto de clic {screen_points[-1]} no pertenece a Chrome (proceso {hit_pid}).")
        for point in screen_points:
            win32api.SetCursorPos(point)
            time.sleep(random.uniform(0.008, 0.025))
        time.sleep(random.uniform(0.15, 0.45))
        win32api.mouse_event(win32con.MOUSEEVENTF_LEFTDOWN, 0, 0, 0, 0)
        time.sleep(random.uniform(0.06, 0.14))
        win32api.mouse_event(win32con.MOUSEEVENTF_LEFTUP, 0, 0, 0, 0)
    finally:
        if previous:
            user32.SetThreadDpiAwarenessContext(ctypes.c_void_p(previous))

def _cdp_click(session, points):
    import random
    for x, y in points:
        session.send("Input.dispatchMouseEvent", {"type": "mouseMoved", "x": x, "y": y})
        time.sleep(random.uniform(0.008, 0.025))
    time.sleep(random.uniform(0.15, 0.45))
    x, y = points[-1]
    session.send("Input.dispatchMouseEvent", {"type": "mousePressed", "x": x, "y": y, "button": "left", "buttons": 1, "clickCount": 1})
    time.sleep(random.uniform(0.06, 0.14))
    session.send("Input.dispatchMouseEvent", {"type": "mouseReleased", "x": x, "y": y, "button": "left", "buttons": 0, "clickCount": 1})

def _solve_captcha_without_driver(session, port, iframe_xpath, info, timeout=CAPTCHA_TIMEOUT):
    import random
    import types
    holder = types.SimpleNamespace(_bot_launch_info=info)
    session.wait_for(iframe_xpath)
    time.sleep(random.uniform(0.8, 1.6))
    session.evaluate("(() => { const el = " + _xpath_expression(iframe_xpath) + "; el.scrollIntoView({block: 'center'}); })()")
    time.sleep(0.4)
    view_w, view_h, frame_left, frame_top = session.evaluate(
        "(() => { const r = " + _xpath_expression(iframe_xpath) + ".getBoundingClientRect(); return [window.innerWidth, window.innerHeight, r.left, r.top]; })()"
    )
    anchor = None
    try:
        anchor = _cdp_anchor_center(port)
    except Exception as e:
        logger.warning(f"No fue posible leer la posición de la casilla del CAPTCHA, se usa el desplazamiento fijo: {str(e).strip().splitlines()[0] if str(e).strip() else type(e).__name__}")
    if anchor is None:
        anchor = RECAPTCHA_ANCHOR_OFFSET
        info["anchor"] = "fijo"
    else:
        info["anchor"] = f"leido {round(anchor[0])},{round(anchor[1])}"
    info["keyboard"] = session.keyboard
    entry = session.click_at(frame_left + anchor[0] + random.uniform(-4, 4), frame_top + anchor[1] + random.uniform(-4, 4), view_w, view_h)
    if entry is None:
        raise RuntimeError("No fue posible hacer clic en la casilla del CAPTCHA.")
    click_time = time.monotonic()
    deadline = click_time + CAPTCHA_DECISION_SECONDS
    state = "pending"
    while time.monotonic() < deadline:
        state = _cdp_captcha_state(session)
        if state != "pending":
            break
        time.sleep(0.5)
    decision_s = time.monotonic() - click_time
    result = "sin_reto" if state == "solved" else ("reto_imagenes" if state == "challenge" else "sin_decision")
    logger.info(_captcha_decision_line(holder, result, decision_s, entry))
    if state == "solved":
        logger.info("CAPTCHA aprobado sin reto.")
        logger.info(_captcha_result_line(holder, "sin_reto", "auto", decision_s, None, entry))
        return
    logger.warning(f"CAPTCHA no aprobado automáticamente (estado: {state}); esperando a que el usuario lo resuelva (máx. {timeout // 60} min)...")
    alert = FloatingAlert(message="Resuelve el CAPTCHA en el navegador. El proceso continuará solo al terminar.")
    alert_start = time.monotonic()
    wait_state = {"logged": alert_start}
    def is_solved():
        try:
            current = _cdp_captcha_state(session)
        except Exception:
            current = "error"
        now = time.monotonic()
        if now - wait_state["logged"] >= 60:
            wait_state["logged"] = now
            logger.info(f"CAPTCHA_ESPERA | s={now - alert_start:.0f} | estado={current}")
        return current == "solved"
    try:
        if not alert.show(timeout=timeout, until=is_solved):
            logger.error(_captcha_result_line(holder, result, "timeout", decision_s, time.monotonic() - alert_start, entry))
            raise TimeoutError(f"El CAPTCHA no fue resuelto en {timeout // 60} minutos.")
    finally:
        alert.close()
    user_s = time.monotonic() - alert_start
    logger.info("CAPTCHA resuelto por el usuario.")
    logger.info(_captcha_result_line(holder, result, "usuario", decision_s, user_s, entry))

def solve_captcha(driver, iframe_locator: ElementLocator, timeout=CAPTCHA_TIMEOUT):
    import time
    import random
    """Marca el checkbox del reCAPTCHA. Solo si Google muestra el reto de imágenes se avisa al usuario, y el proceso
    continúa solo apenas queda resuelto (ya no hace falta pulsar Continuar)."""
    captcha_iframe = interact_with_element(driver, iframe_locator)
    time.sleep(random.uniform(0.8, 1.6))
    entry = "directa"
    if HUMAN_INPUT:
        try:
            _human_move_and_click(driver, captcha_iframe)
            entry = "humana"
        except Exception as e:
            logger.warning(f"No fue posible el clic humano en el CAPTCHA, se usa el clic directo: {str(e).strip().splitlines()[0] if str(e).strip() else type(e).__name__}")
            driver.switch_to.default_content()
    if entry == "directa":
        driver.switch_to.frame(captcha_iframe)
        try:
            interact_with_element(driver, ElementLocator("id", "recaptcha-anchor"), InteractionOptions(click=True))
        finally:
            driver.switch_to.default_content()
    click_time = time.monotonic()
    deadline = click_time + CAPTCHA_DECISION_SECONDS
    state = "pending"
    while time.monotonic() < deadline:
        state = captcha_state(driver)
        if state != "pending":
            break
        time.sleep(0.5)
    decision_s = time.monotonic() - click_time
    decision_result = "sin_reto" if state == "solved" else ("reto_imagenes" if state == "challenge" else "sin_decision")
    logger.info(_captcha_decision_line(driver, decision_result, decision_s, entry))
    if state == "solved":
        logger.info("CAPTCHA aprobado sin reto.")
        logger.info(_captcha_result_line(driver, "sin_reto", "auto", decision_s, None, entry))
        return
    result = "reto_imagenes" if state == "challenge" else "sin_decision"
    logger.warning(f"CAPTCHA no aprobado automáticamente (estado: {state}); esperando a que el usuario lo resuelva (máx. {timeout // 60} min)...")
    alert = FloatingAlert(message="Resuelve el CAPTCHA en el navegador. El proceso continuará solo al terminar.")
    alert_start = time.monotonic()
    try:
        if not alert.show(timeout=timeout, until=lambda: captcha_state(driver) == "solved"):
            logger.error(_captcha_result_line(driver, result, "timeout", decision_s, time.monotonic() - alert_start, entry))
            raise TimeoutError(f"El CAPTCHA no fue resuelto en {timeout // 60} minutos.")
    finally:
        alert.close()
    user_s = time.monotonic() - alert_start
    logger.info("CAPTCHA resuelto por el usuario.")
    logger.info(_captcha_result_line(driver, result, "usuario", decision_s, user_s, entry))

def login_without_driver(url, profile, user_xpath, password_xpath, captcha_iframe_xpath, login_button_xpath, user, password, zoom_percentage=80):
    import selenium
    import undetected_chromedriver as uc
    driver = None
    sessions = []
    success = False
    try:
        logger.info("Iniciando navegador sin driver...")
        chrome_path, chrome_version = find_chrome()
        major = int(chrome_version.split(".")[0])
        driver_path = get_chromedriver(major)
        size_mb = _prepare_profile(profile)
        profile_reset = _prepare_profile.was_reset
        _kill_profile_orphans(profile)
        port = _free_port()
        process = _launch_plain_chrome(chrome_path, profile, port, zoom_percentage, url, minimal_args=True)
        logger.info(f"Abriendo: {url}")
        deadline = time.monotonic() + 30
        target = None
        while target is None:
            try:
                target = next((t for t in _cdp_targets(port) if t.get("type") == "page" and t.get("url", "").startswith("http") and t.get("webSocketDebuggerUrl")), None)
            except Exception:
                target = None
            if target is None:
                if time.monotonic() > deadline:
                    raise RuntimeError(f"No fue posible leer la pestaña de Chrome en el puerto {port}.")
                time.sleep(0.5)
        session = CdpSession(target["webSocketDebuggerUrl"], process.pid)
        sessions.append(session)
        logger.info("Ingresando credenciales del sistema de casos y resolviendo CAPTCHA sin driver...")
        time.sleep(2.5)
        if CAPTCHA_CLICK_METHOD == "os":
            try:
                _bring_chrome_to_front(process.pid)
            except Exception as e:
                logger.warning(f"No fue posible traer Chrome al frente: {str(e).strip().splitlines()[0] if str(e).strip() else type(e).__name__}")
        fingerprint = session.evaluate("[window.devicePixelRatio, screen.width, screen.height, window.innerWidth, window.innerHeight, navigator.language, navigator.languages.join(','), navigator.platform, navigator.hardwareConcurrency, navigator.webdriver]")
        logger.info(
            f"HUELLA_NAVEGADOR | dpr={fingerprint[0]} | pantalla={fingerprint[1]}x{fingerprint[2]} | ventana={fingerprint[3]}x{fingerprint[4]} | "
            f"idioma={fingerprint[5]} | idiomas={fingerprint[6]} | plataforma={fingerprint[7]} | nucleos={fingerprint[8]} | "
            f"webdriver={str(fingerprint[9]).lower()} | args=minimos"
        )
        session.type_text(user_xpath, user)
        session.type_text(password_xpath, password)
        info ={"mode": "sin_driver", "chrome": chrome_version, "profile_mb": size_mb, "profile_reset": profile_reset, "webdriver": None}
        _solve_captcha_without_driver(session, port, captcha_iframe_xpath, info)
        session.evaluate(_xpath_expression(login_button_xpath) + ".click()")
        deadline = time.monotonic() + LOGIN_TIMEOUT
        while True:
            current_url = next((t.get("url", "") for t in _cdp_targets(port) if t.get("id") == target["id"]), "")
            if current_url and "/account" not in current_url.lower():
                break
            if time.monotonic() > deadline:
                raise TimeoutError(f"El sistema de casos no completó el inicio de sesión en {LOGIN_TIMEOUT}s (¿credenciales o CAPTCHA inválidos?).")
            time.sleep(0.5)
        for opened in sessions:
            opened.close()
        sessions.clear()
        driver = _connect_driver(driver_path, port, process)
        driver._bot_job = _kill_on_close_job(driver.browser_pid, driver.service.process.pid)
        logger.info(f"Navegador listo | Chrome {chrome_version} | {chrome_path} | perfil {profile.name} ({size_mb:.0f} MB) | modo sin_driver | uc {uc.__version__} | selenium {selenium.__version__}")
        for handle in driver.window_handles:
            if handle != driver.current_window_handle:
                driver.switch_to.window(handle)
                driver.close()
        driver.switch_to.window(driver.window_handles[0])
        driver.maximize_window()
        try:
            webdriver_flag = driver.execute_script("return navigator.webdriver")
        except Exception:
            webdriver_flag = None
        driver._bot_launch_info = {
            "mode": "sin_driver", "chrome": chrome_version, "profile_mb": size_mb,
            "profile_reset": profile_reset, "webdriver": webdriver_flag,
        }
        logger.info(f"Navegador en modo sin_driver | webdriver {webdriver_flag}")
        success = True
        return driver
    finally:
        for opened in sessions:
            opened.close()
        if not success:
            if driver is not None:
                close_driver(driver)
            else:
                _kill_profile_orphans(profile)

def wait_for_login(driver, timeout=LOGIN_TIMEOUT):
    '''
    Espera a que el sistema de casos salga de la página de inicio de sesión (/account), que es cuando ya entregó las cookies de sesión.
    '''
    import time
    deadline = time.monotonic() + timeout
    while "/account" in driver.current_url.lower():
        if time.monotonic() > deadline:
            raise TimeoutError(f"El sistema de casos no completó el inicio de sesión en {timeout}s (¿credenciales o CAPTCHA inválidos?).")
        time.sleep(0.5)

def build_http_session(driver):
    '''
    Crea una sesión de requests con las cookies y el User-Agent del navegador ya autenticado, para hacer las peticiones
    directamente sin seguir navegando por la página.
    '''
    import requests
    session = requests.Session()
    session.headers.update({
        "User-Agent": driver.execute_script("return navigator.userAgent"),
        "X-Requested-With": "XMLHttpRequest",
        "Referer": f"{CASE_BASE_URL}/Bpm/Inbox",
    })
    for cookie in driver.get_cookies():
        session.cookies.set(cookie["name"], cookie["value"], domain=cookie.get("domain"), path=cookie.get("path", "/"))
    return session

def export_bandeja_case(session, destination_folder):
    '''
    Descarga el Excel de "Casos en bandeja" con las mismas dos peticiones que hace el botón Exportar:
        1. POST al endpoint de exportación: el servidor genera el Excel y responde {"FileId", "FileName"}
        2. GET a DownloadXlsx con ese FileId: devuelve el archivo (el FileId sirve una sola vez)
    '''
    payload = {"ID": CASE_PROCESO_CAUSACIONES_ID, "Estado": CASE_EXPORT_ESTADO, "FiltroMasivoCampo": "", "FiltroMasivoValores": "[]"}
    response = session.post(f"{CASE_BASE_URL}{CASE_EXPORT_ENDPOINT}", json=payload, timeout=HTTP_TIMEOUT)
    response.raise_for_status()
    try:
        data = response.json()
    except ValueError:
        raise RuntimeError(f"La exportación no respondió JSON (¿sesión vencida o cambió el endpoint?): {response.text[:200]!r}")
    file_id, file_name = data.get("FileId"), data.get("FileName")
    if not file_id or not file_name:
        raise RuntimeError(f"La exportación no devolvió el archivo: {data}")
    logger.info(f"El sistema de casos generó el informe '{file_name}' (FileId {file_id}); descargando...")
    response = session.get(f"{CASE_BASE_URL}{CASE_DOWNLOAD_ENDPOINT}", params={"fileGuid": file_id, "filename": file_name}, timeout=HTTP_TIMEOUT)
    response.raise_for_status()
    if not response.content.startswith(b"PK"):
        raise RuntimeError(f"La descarga no es un Excel válido ({response.headers.get('Content-Type')}, {len(response.content)} bytes).")
    os.makedirs(destination_folder, exist_ok=True)
    final_path = Path(destination_folder) / file_name
    final_path.write_bytes(response.content)
    logger.info(f"Informe guardado ({len(response.content) / 1024:.0f} KB) en: {final_path}")
    return final_path

@log_step("Descarga informe del sistema de casos")
def download_case():
    '''
    Descarga y guarda el informe del sistema de casos: el navegador solo inicia sesión (CAPTCHA) y el informe se pide por HTTP.
    La sesión HTTP queda en el sistema de casos_http_session para reutilizarla al pasar y cerrar casos.
    '''
    global case_http_session
    URL = f"{CASE_BASE_URL}/account/index"

    USER_INPUT = '//*[@id="usuario"]'
    PASSWORD_INPUT = '//*[@id="clave"]'
    CAPTCHA_IFRAME = '//*[@id="contenedorCaptcha"]/div/div/div/iframe'
    LOGIN_BUTTON = '//*[@id="btnIngresar"]'

    profile = BROWSER_DATA_PATH / "perfil"

    driver = None
    try:
        logger.info(f"Iniciando descarga del informe del sistema de casos...")
        clean_folder(CASE_INPUT_PATH)
        if LOGIN_WITHOUT_DRIVER:
            try:
                driver = login_without_driver(
                    URL, profile, USER_INPUT, PASSWORD_INPUT, CAPTCHA_IFRAME, LOGIN_BUTTON,
                    get_credential('CASE', 'USER'), get_credential('CASE', 'PASSWORD')
                )
            except TimeoutError:
                raise
            except Exception as e:
                logger.warning(f"No fue posible iniciar sesión sin driver, se usa el flujo con driver: {str(e).strip().splitlines()[0] if str(e).strip() else type(e).__name__}")
                _kill_profile_orphans(profile)
                driver = None
        if driver is None:
            driver = open_driver(URL)
            if driver is None:
                raise RuntimeError("No fue posible abrir el navegador paral sistema de casos.")
            logger.info("Ingresando credenciales del sistema de casos y resolviendo CAPTCHA...")
            _fill_login_field(driver, ElementLocator("xpath", USER_INPUT), get_credential('CASE', 'USER'))
            _fill_login_field(driver, ElementLocator("xpath", PASSWORD_INPUT), get_credential('CASE', 'PASSWORD'))
            solve_captcha(driver, ElementLocator("xpath", CAPTCHA_IFRAME))
            interact_with_element(driver, ElementLocator('xpath', LOGIN_BUTTON), InteractionOptions(click=True))
        wait_for_login(driver)
        logger.info("Inicio de sesión completo; se pide el informe directamente por HTTP.")
        session = build_http_session(driver)
        downloaded = export_bandeja_case(session, CASE_INPUT_PATH)
        logger.info(f"Informe del sistema de casos descargado: {downloaded}")
        case_http_session = session
        return True
    except Exception as e:
        logger.error(f"Ocurrió un error al descargar el informe del sistema de casos:\n\n {str(e)} \n\n", exc_info=True)
        capture_browser_state(driver, "download_case")
        return False
    finally:
        close_driver(driver)

def stablish_sap_connection():
    import time
    import win32com.client
    logger.info("Iniciando conexión con SAP...")
    SAP_LOGON_PATH = r"C:\Program Files\SAP\FrontEnd\SAPGUI\saplogon.exe"
    CONNECTION_NAMES = [name.strip() for name in os.environ.get("SAP_CONNECTION_NAMES", "SAP-EXAMPLE").split(",") if name.strip()]
    os.startfile(SAP_LOGON_PATH)
    app = None
    deadline = time.monotonic() + SAP_SCRIPTING_TIMEOUT
    while app is None:
        try:
            sapgui = win32com.client.GetObject("SAPGUI")
            app = sapgui.GetScriptingEngine
        except Exception as e:
            if time.monotonic() >= deadline:
                raise TimeoutError(f"SAP GUI Scripting no estuvo disponible en {SAP_SCRIPTING_TIMEOUT}s (¿SAP Logon abrió? ¿scripting habilitado?).") from e
            time.sleep(1)
    connection = None
    for name in CONNECTION_NAMES:
        try:
            connection = app.OpenConnection(name, True)
            if connection is not None:
                logger.info(f"Conexión establecida correctamente con: {name}.")
                break
        except Exception as e:
            logger.warning(f"No fue posible conectar con {name}: {e}")
    if connection is None:
        raise ConnectionError(f"No fue posible conectar con ninguna entrada de SAP Logon: {CONNECTION_NAMES}")
    return connection.Children(0)

def sap_status(session):
    '''
    Retorna la ventana activa y la barra de estado de SAP (tipo y mensaje) para dejar en el log el punto exacto donde quedó SAP.
    '''
    try:
        sbar = session.findById("wnd[0]/sbar")
        return f"ventana activa='{session.ActiveWindow.Text}' | barra de estado [{sbar.MessageType or '-'}]: '{sbar.Text}'"
    except Exception as e:
        return f"no fue posible leer el estado de SAP ({e})"

def verify_sap_login(session):
    '''
    Confirma el inicio de sesión en SAP: si SAP responde con error (clave incorrecta, usuario bloqueado...) lanza el error
    con el mensaje de SAP. Si aparece el aviso de inicio de sesión múltiple, continúa con una sesión nueva sin cerrar las
    demás (el usuario lo usan varias personas en otros equipos); cualquier otra ventana emergente la deja en el log.
    '''
    sbar = session.findById("wnd[0]/sbar")
    if sbar.MessageType in ("E", "A"):
        raise PermissionError(f"SAP rechazó el inicio de sesión: [{sbar.MessageType}] {sbar.Text}")
    try:
        popup = session.findById("wnd[1]", False)
        if popup is not None:
            multi_logon = session.findById("wnd[1]/usr/radMULTI_LOGON_OPT2", False)
            if multi_logon is not None:
                logger.info("SAP avisó que el usuario ya tiene otras sesiones abiertas (inicio de sesión múltiple); se continúa con una sesión nueva sin cerrar las demás.")
                multi_logon.Select()
                session.findById("wnd[1]").sendVKey(0)
            else:
                logger.warning(f"SAP mostró una ventana emergente después del inicio de sesión: '{popup.Text}'")
        info = session.Info
        if info.User:
            logger.info(f"Sesión SAP iniciada | usuario {info.User} | sistema {info.SystemName} | mandante {info.Client}")
        else:
            logger.warning(f"No se pudo confirmar el inicio de sesión en SAP | {sap_status(session)}")
    except Exception as e:
        logger.warning(f"No fue posible leer la información de la sesión SAP: {e}")

def get_window_by_title(window_title, exact_match=False, print_available_windows=True):
    import win32gui, win32con
    found_windows = []
    total_windows = []
    def enum_windows(window, _):
        title = win32gui.GetWindowText(window)
        total_windows.append((window, title))
        if exact_match:
            if title == window_title:
                found_windows.append((window, title))
        else:
            if window_title.lower() in title.lower():
                found_windows.append((window, title))
    win32gui.EnumWindows(enum_windows, None)
    if found_windows:
        print("Found windows:")
        for _, title in found_windows:
            print(f"{title}")
        window_handler = found_windows[0][0]
        title_text = found_windows[0][1]
        try:
            win32gui.ShowWindow(window_handler, win32con.SW_RESTORE)
            win32gui.MoveWindow(window_handler, 0, 0, 500, 500, True)
            win32gui.ShowWindow(window_handler, win32con.SW_MAXIMIZE)
        except Exception as e:
            logger.warning(f"No se pudo maximizar la ventana '{title_text}': {e}")
        return window_handler, title_text
    print(f"No window found with title: {window_title}")
    if print_available_windows:
        try:
            print("\nAvailable windows:")
            for _, title in total_windows:
                print(f"- {title}")
        except UnicodeEncodeError:
            print("Some window titles contain special characters")
    return None

def wait_for_window(window_title, timeout, exact_match=False):
    import time
    deadline = time.monotonic() + timeout
    while True:
        found = get_window_by_title(window_title, exact_match=exact_match, print_available_windows=False)
        if found:
            return found
        if time.monotonic() >= deadline:
            return None
        print("la ventana aún no ha sido encontrada, reintentando...")
        time.sleep(1)

def wait_for_file_unlocked(file_path, timeout=FILE_UNLOCK_TIMEOUT, poll_interval=1):
    import time
    '''
    Espera a que otro proceso (p. ej. Excel) libere el archivo. Retorna True si quedó disponible.
    '''
    deadline = time.monotonic() + timeout
    while True:
        try:
            with open(file_path, "r+b"):
                return True
        except FileNotFoundError:
            pass
        except PermissionError:
            pass
        if time.monotonic() >= deadline:
            return False
        time.sleep(poll_interval)

def generate_pivot_table(file_path):
    import pandas as pd
    try:
        logger.info("Generando tabla dinámica...")
        if not wait_for_file_unlocked(file_path):
            raise PermissionError(f"El archivo sigue bloqueado por otro proceso después de {FILE_UNLOCK_TIMEOUT}s: {file_path}")
        df = pd.read_excel(file_path, sheet_name="Data")
        pivot_table = (
            df.groupby(
                [
                    "Fecha contabiliz.", "Documento compras", "Clave referencia 1", "Clave referencia 3"
                ], dropna=False
            )["Valor de moneda de sociedad"].sum().reset_index()
        )
        fechas = pivot_table["Fecha contabiliz."]
        if not pd.api.types.is_datetime64_any_dtype(fechas):
            fechas = pd.to_datetime(fechas, dayfirst=True, errors="coerce")
        pivot_table["Fecha contabiliz."] = fechas.dt.strftime("%d/%m/%Y")
        with pd.ExcelWriter(file_path, engine="openpyxl", mode="a", if_sheet_exists="replace") as writer:
            pivot_table.to_excel(writer, sheet_name="Tabla Dinamica", index=False)
        logger.info(f"Tabla dinámica generada: {len(pivot_table)} fila(s) a partir de {len(df)} registro(s) de SAP.")
        if df.empty:
            logger.warning("El informe de SAP no trae registros (hoja 'Data' vacía).")
        return True
    except Exception as e:
        logger.error(f"Ocurrió un error al generar la tabla dinámica:\n\n {str(e)} \n\n", exc_info=True)
        return False

@log_step("Descarga informe SAP (FAGLL03H)")
def download_sap():
    import win32gui
    import win32con
    from datetime import datetime
    timestamp = datetime.now().strftime("%d_%m_%Y_%H_%M_%S")
    today = datetime.now().strftime("%d.%m.%Y")
    session = None
    try:
        logger.info("Iniciando descarga del informe de SAP...")
        clean_folder(SAP_INPUT_PATH)
        session = stablish_sap_connection()
        session.findById("wnd[0]").Maximize()
        session.findById("wnd[0]/usr/txtRSYST-BNAME").Text = get_credential('SAP', 'USER')
        session.findById("wnd[0]/usr/pwdRSYST-BCODE").Text = get_credential('SAP', 'PASSWORD')
        session.findById("wnd[0]").SendVKey(0)
        verify_sap_login(session)
        logger.info(f"Ejecutando FAGLL03H con fecha {today}...")
        session.findById("wnd[0]/tbar[0]/okcd").Text = "FAGLL03H"
        session.findById("wnd[0]").SendVKey(0)
        session.findById("wnd[0]/tbar[1]/btn[17]").Press()
        session.findById("wnd[1]/tbar[0]/btn[8]").Press()
        session.findById("wnd[0]/usr/ctxtP_KEYDO").Text = today
        session.findById("wnd[0]/tbar[1]/btn[8]").Press()
        logger.info(f"FAGLL03H ejecutada | {sap_status(session)}")
        session.findById("wnd[0]/shellcont/shell").contextMenu()
        session.findById("wnd[0]/shellcont/shell").selectContextMenuItem("&XXL")
        session.findById("wnd[1]/usr/ssubSUB_CONFIGURATION:SAPLSALV_GUI_CUL_EXPORT_AS:0512/txtGS_EXPORT-FILE_NAME").Text = f"Informe cuentas {timestamp}"
        session.findById("wnd[1]/tbar[0]/btn[20]").Press()
        session.findById("wnd[1]/usr/ctxtDY_PATH").Text = str(SAP_INPUT_PATH)
        session.findById("wnd[1]/tbar[0]/btn[11]").Press()
        final_path = os.path.join(SAP_INPUT_PATH, f"Informe cuentas {timestamp}.xlsx")
        window_name, _ = os.path.splitext(final_path)
        found = wait_for_window(os.path.basename(window_name), timeout=SAP_EXPORT_WINDOW_TIMEOUT)
        if found:
            handler, _ = found
            try:
                win32gui.PostMessage(handler, win32con.WM_CLOSE, 0, 0)
                logger.info("Informe cerrado exitosamente.")
            except Exception as e:
                logger.error(f"Ocurrió un error al cerrar el informe descargado:\n\n {str(e)} \n\n", exc_info=True)
        else:
            logger.warning(f"No apareció la ventana de Excel del informe en {SAP_EXPORT_WINDOW_TIMEOUT}s; se continúa si el archivo existe.")
        if not os.path.isfile(final_path):
            raise FileNotFoundError(f"SAP no generó el archivo esperado: {final_path}")
        logger.info(f"Informe de SAP guardado: {final_path} ({os.path.getsize(final_path) / 1024:.0f} KB)")
        if not generate_pivot_table(final_path):
            raise RuntimeError("No se pudo generar la hoja 'Tabla Dinamica' del informe de SAP.")
        return True
    except Exception as e:
        logger.error(f"Ocurrió un error al descargar el informe de SAP:\n\n {str(e)} \n\n", exc_info=True)
        if session is not None:
            logger.error(f"Estado de SAP al fallar: {sap_status(session)}")
        return False
    finally:
        if session is not None:
            try:
                session.findById("wnd[0]/tbar[0]/okcd").Text = "/nex"
                session.findById("wnd[0]").sendVKey(0)
                logger.info("Sesión de SAP cerrada.")
            except Exception as e:
                logger.warning(f"No fue posible cerrar la sesión de SAP: {e}")

def format_sap_date(value):
    """Formato dd.mm.aaaa para SAP; soporta texto 'dd/mm/aaaa' o fechas que Excel entregue como datetime."""
    import pandas as pd
    from datetime import datetime
    if value is None or (not isinstance(value, str) and pd.isna(value)):
        return ""
    if isinstance(value, (datetime, pd.Timestamp)):
        return value.strftime("%d.%m.%Y")
    return str(value).strip().replace('/', '.')

def parse_amount(series):
    """Convierte montos en formato colombiano ('1.234.567,89') o numéricos a float. Valores inválidos -> NaN.
    Antes se hacía astype(str).replace('.', ''), que multiplicaba por 10 los valores que Excel entregaba como número (1234.5 -> 12345)."""
    import numpy as np

    def convert(value):
        if value is None:
            return np.nan
        if isinstance(value, (int, float, np.integer, np.floating)) and not isinstance(value, bool):
            return float(value)
        text = str(value).strip().replace("$", "").replace(" ", "")
        if text == "" or text.lower() == "nan":
            return np.nan
        text = text.replace(".", "").replace(",", ".")
        try:
            return float(text)
        except ValueError:
            return np.nan
    return series.map(convert).astype(float)

def normalize_id(series):
    """Normaliza NIT / documentos a texto sin espacios ni '.0' final (un NIT leído como float no cruzaba nunca)."""
    return series.astype(str).str.strip().str.replace(r"\.0$", "", regex=True)

def consolidate_sap_documents(sap_df):
    """Deja una sola fila por 'Documento compras' con la suma de 'Valor de moneda de sociedad'. La tabla dinámica separa un mismo documento por fecha
    o clave de referencia 3 y esas filas repetidas mandaban el caso a novedades aunque el total cuadrara con el sistema de casos. Se agrupa también por
    'Clave referencia 1' para que un documento con NIT distintos no se mezcle (sigue repetido y queda como novedad). Las filas sin documento ('0') no se tocan."""
    import pandas as pd
    sap_df = sap_df.copy()
    sap_df['Valor de moneda de sociedad'] = pd.to_numeric(sap_df['Valor de moneda de sociedad'], errors='coerce')
    with_document = sap_df['Documento compras'] != '0'
    keys = ['Documento compras', 'Clave referencia 1']
    aggregations = {column: 'first' for column in sap_df.columns if column not in keys}
    aggregations['Valor de moneda de sociedad'] = lambda values: values.sum(min_count=1)
    consolidated = sap_df[with_document].groupby(keys, dropna=False, sort=False, as_index=False).agg(aggregations)
    merged_rows = with_document.sum() - len(consolidated)
    if merged_rows:
        repeated = sap_df.loc[with_document, 'Documento compras'].duplicated(keep=False)
        logger.info(f"SAP: {sap_df.loc[with_document, 'Documento compras'][repeated].nunique()} documento(s) de compra repetidos se consolidaron en una sola fila sumando su valor ({merged_rows} fila(s) menos).")
    return pd.concat([consolidated, sap_df[~with_document]], ignore_index=True)[sap_df.columns]

def parse_purchase_orders(value):
    '''
    Órdenes de compra del campo "Orden_de_compra" del sistema de casos, que puede traer una o varias separadas por espacios (u otro
    separador). Retorna la lista sin repetidas y en el mismo orden; un número que Excel entregue como numérico se toma completo.
    '''
    import re
    import numbers
    import pandas as pd
    if value is None or (not isinstance(value, str) and pd.isna(value)):
        return []
    if isinstance(value, numbers.Real) and not isinstance(value, bool):
        return [str(int(value))]
    return list(dict.fromkeys(re.findall(r"\d+", str(value))))

def cross_multiple_orders(cases_df, tipos, sap_docs):
    '''
    Cruce con SAP de los casos cuyo tipo en la maestra usa una plantilla de varias órdenes de compra (PLANTILLAS_VARIAS_ORDENES).
    'doc comp' trae las órdenes del caso separadas por espacio: se suma el valor de SAP de todas ('formula valor') y se toma su
    NIT en SAP ('FORMULA BUSCAR NIT SAP'), así la DIFERENCIA y la VALIDACIÓN se calculan igual que con una sola orden.
    Retorna los casos con esas dos columnas y '_novedad_oc' = True en los que deben quedar en NOVEDADES DIFERENCIAS aunque la
    diferencia cuadre: sin órdenes, con órdenes sin valor en SAP o con órdenes de NIT distintos (las columnas de órdenes de la
    plantilla se generan según las órdenes de la factura, así que ya no hay un máximo de órdenes).
    '''
    import numpy as np
    valor_por_orden = sap_docs.groupby('Documento compras')['Valor de moneda de sociedad'].sum(min_count=1)
    nits_por_orden = sap_docs.groupby('Documento compras')['Clave referencia 1'].agg(lambda nits: list(dict.fromkeys(nits.dropna())))
    valores, nits, novedades = [], [], []
    for numero, tipo, doc_comp in zip(cases_df['Numero'], tipos, cases_df['doc comp']):
        ordenes = [orden for orden in str(doc_comp).split() if orden != '0']
        valores_oc = valor_por_orden.reindex(ordenes)
        faltantes = valores_oc.index[valores_oc.isna()].tolist()
        nits_caso = list(dict.fromkeys(nit for orden in ordenes for nit in nits_por_orden.get(orden, [])))
        motivos = []
        if not ordenes:
            motivos.append("no trae órdenes de compra")
        if faltantes:
            motivos.append(f"{len(faltantes)} orden(es) sin valor en SAP: {', '.join(faltantes)}")
        if len(nits_caso) > 1:
            motivos.append(f"las órdenes son de NIT distintos en SAP: {nits_caso}")
        if motivos:
            logger.warning(f"Caso {numero} ({tipo}, {len(ordenes)} orden(es) de compra) queda en NOVEDADES DIFERENCIAS: {'; '.join(motivos)}.")
        valores.append(valores_oc.sum(min_count=1))
        nits.append(nits_caso[0] if nits_caso else np.nan)
        novedades.append(bool(motivos))
    return cases_df.assign(**{'FORMULA BUSCAR NIT SAP': nits, 'formula valor': valores, '_novedad_oc': novedades})

def order_columns(cantidad):
    '''Nombres de las `cantidad` columnas de órdenes de las plantillas de varias órdenes: los de las grabaciones (ORDEN a QUINCE) y luego ORDEN 16, ORDEN 17, ...'''
    return [COLUMNAS_ORDENES[i] if i < len(COLUMNAS_ORDENES) else f"ORDEN {i + 1}" for i in range(cantidad)]

def row_purchase_orders(fila):
    '''Órdenes de una fila de plantilla de varias órdenes: las columnas de órdenes (ORDEN, DOS, ..., ORDEN 16, ...) con valor, en su orden.'''
    columnas = [columna for columna in fila.index if columna in COLUMNAS_ORDENES or str(columna).startswith("ORDEN ")]
    return [str(fila[columna]).strip() for columna in columnas if str(fila[columna]).strip()]

def build_report(case_df, sap_df, mapping_df):
    """Lógica de cruce (sin E/S). Retorna un dict {nombre_hoja: DataFrame} en el orden en que se deben escribir."""
    import numpy as np
    import pandas as pd
    PLANTILLA_SOURCE_COLUMNS = {
        'FECHA': 'fecha factura',
        'REFERENCIA': 'referencia',
        'IMPORTE': 'importe',
        'TEX': 'formula texto',
        'INDICADOR': 'INDICADOR FORMULA',
        'TEXTOREF': 'formula texto',
        'ORDEN': 'doc comp',
        'RETEIVA': 'reteiva',
        'BASE RTE ICA': 'valor SIN IVA',
        'BASE': 'importe',
    }
    PLANTILLA_COLUMNS = {
        '3R': ['FECHA', 'REFERENCIA', 'IMPORTE', 'TEX', 'INDICADOR', 'TEXTOREF', 'ORDEN', 'RETEIVA'],
        'RSTC': ['FECHA', 'REFERENCIA', 'IMPORTE', 'TEX', 'INDICADOR', 'TEXTOREF', 'ORDEN', 'RETEIVA', 'BASE RTE ICA'],
        'RSTS': ['FECHA', 'REFERENCIA', 'IMPORTE', 'TEX', 'INDICADOR', 'TEXTOREF', 'ORDEN', 'RETEIVA'],
        'GC': ['FECHA', 'REFERENCIA', 'IMPORTE', 'TEX', 'INDICADOR', 'TEXTOREF', 'ORDEN'],
        'GCA': ['FECHA', 'REFERENCIA', 'IMPORTE', 'TEX', 'INDICADOR', 'TEXTOREF', 'ORDEN', 'BASE'],
        '2RA': ['FECHA', 'REFERENCIA', 'IMPORTE', 'TEX', 'INDICADOR', 'TEXTOREF', 'ORDEN', 'RETEIVA', 'BASE'],
        '2R': ['FECHA', 'REFERENCIA', 'IMPORTE', 'TEX', 'INDICADOR', 'TEXTOREF', 'ORDEN', 'RETEIVA'],
        'COMPANY_B': ['FECHA', 'REFERENCIA', 'IMPORTE', 'TEX', 'INDICADOR', 'TEXTOREF', 'ORDEN'],   # 'ORDEN' se reemplaza por las columnas de órdenes (order_columns)
        'COMPANY_A': ['FECHA', 'REFERENCIA', 'IMPORTE', 'TEX', 'INDICADOR', 'TEXTOREF', 'ORDEN', 'RETEIVA'],
    }
    result_df = case_df.copy()
    result_df['Fecha_factura'] = result_df["Fecha_factura"].map(format_sap_date)
    result_df["Valor_bruto"] = parse_amount(result_df["Valor_bruto"]).round().astype("Int64")
    result_df = result_df.rename(
        columns={
            "Caso": "Numero",
            "Fecha_factura": "fecha factura",
            "Nit_proveedor": "nit",
            "Nombre_proveedor": "proveedor",
            "Numero_factura": "referencia",
            "Valor_bruto": "valor SIN IVA",
            "Orden_de_compra": "doc comp",
        }
    )
    # Los proveedores con plantilla de varias órdenes (PLANTILLAS_VARIAS_ORDENES) traen en 'doc comp' todas sus órdenes separadas por espacio
    # y se cruzan con la suma de SAP de esas órdenes; los demás siguen con una sola orden (si traen varias, quedan en NOVEDADES DIFERENCIAS).
    mapping_df['NIT'] = normalize_id(mapping_df['NIT'])
    tipo_maestra = normalize_id(result_df['nit']).map(mapping_df.drop_duplicates('NIT').set_index('NIT')['ESTADO'].astype('string').str.strip().str.upper())
    multiple_orders_mask = tipo_maestra.isin(list(PLANTILLAS_VARIAS_ORDENES)).fillna(False).astype(bool)
    ordenes = result_df['doc comp'].map(parse_purchase_orders)
    otras_varias_mask = ~multiple_orders_mask & (ordenes.map(len) > 1)
    if otras_varias_mask.any():
        logger.warning(f"{int(otras_varias_mask.sum())} caso(s) traen varias órdenes de compra pero su tipo en la maestra admite una sola; quedan en NOVEDADES DIFERENCIAS: {result_df.loc[otras_varias_mask, 'Numero'].tolist()}")
    result_df['doc comp'] = (pd.to_numeric(result_df['doc comp'], errors='coerce').fillna(0).astype('Int64').astype(str).str.strip())
    result_df.loc[multiple_orders_mask, 'doc comp'] = ordenes[multiple_orders_mask].map(lambda lista: " ".join(lista) or "0")
    result_df['_fila'] = range(len(result_df))
    sap_df['Documento compras'] = (sap_df['Documento compras'].fillna(0).astype(int).astype(str).str.strip())
    sap_df = consolidate_sap_documents(sap_df)
    sap_docs = sap_df.loc[sap_df['Documento compras'] != '0', ['Documento compras', 'Clave referencia 1', 'Valor de moneda de sociedad']]
    multiple_orders_df = result_df[multiple_orders_mask]
    result_df = result_df[~multiple_orders_mask].merge(
        right=sap_docs,
        left_on='doc comp',
        right_on='Documento compras',
        how='left'
    )
    result_df = result_df.drop(columns=['Documento compras'])
    result_df = result_df.rename(
        columns={
            'Valor de moneda de sociedad': 'formula valor',
            'Clave referencia 1': 'FORMULA BUSCAR NIT SAP',
        }
    )
    result_df['_novedad_oc'] = False
    if not multiple_orders_df.empty:
        multiple_orders_df = cross_multiple_orders(multiple_orders_df, tipo_maestra[multiple_orders_mask], sap_docs)
        result_df = pd.concat([result_df, multiple_orders_df[result_df.columns]], ignore_index=True).sort_values('_fila', kind='stable', ignore_index=True)
        logger.info(f"Casos con plantilla de varias órdenes de compra: {len(multiple_orders_df)} ({tipo_maestra[multiple_orders_mask].value_counts().to_dict()}), {int(multiple_orders_df['_novedad_oc'].sum())} con novedad en sus órdenes.")
    result_df['valor SIN IVA'] = pd.to_numeric(result_df['valor SIN IVA'], errors="coerce")
    result_df['formula valor'] = pd.to_numeric(result_df['formula valor'], errors="coerce")
    result_df['DIFERENCIA'] = result_df['valor SIN IVA'] + result_df['formula valor']
    # Una orden de compra repetida (en dos casos, o dos veces en SAP con NIT distintos) manda todos esos casos a novedades.
    # Se revisa orden por orden para cubrir también las órdenes que vienen dentro de un caso de varias órdenes.
    ordenes_por_fila = result_df['doc comp'].str.split().explode()
    ordenes_repetidas = ordenes_por_fila[ordenes_por_fila.duplicated(keep=False)]
    duplicated_doc_comp_mask = pd.Series(result_df.index.isin(ordenes_repetidas.index), index=result_df.index)
    casos_comparten_oc = sorted(set(result_df.loc[ordenes_repetidas[ordenes_repetidas != '0'].index, 'Numero']))
    if casos_comparten_oc:
        logger.warning(f"{len(casos_comparten_oc)} caso(s) comparten orden de compra con otro caso (o la orden está repetida en SAP); quedan en NOVEDADES DIFERENCIAS: {casos_comparten_oc}")
    difference_mask = result_df['DIFERENCIA'].astype(float).abs().fillna(float('inf')) > 1000
    iva_errors_mask = duplicated_doc_comp_mask | difference_mask | result_df['_novedad_oc'].astype(bool)
    result_df = result_df.drop(columns=['_fila', '_novedad_oc'])
    iva_errors_df = result_df[iva_errors_mask].copy()
    result_df = result_df[~iva_errors_mask].copy()
    result_df['nit'] = normalize_id(result_df['nit'])
    result_df = result_df.merge(
        right=mapping_df[['NIT', 'ESTADO', 'TEXTO', 'tipo indicador']],
        left_on='nit',
        right_on='NIT',
        how='left'
    )
    result_df = result_df.drop(columns=['NIT'])
    result_df = result_df.rename(
        columns={
            'ESTADO': 'formula tipo',
            'TEXTO': 'formula texto',
        }
    )
    result_df['formula tipo'] = result_df['formula tipo'].astype('string').str.strip().str.upper().replace('', pd.NA)
    # El texto va al campo "Txt.cab.doc." de MIRO (máximo 25 caracteres): un espacio sobrante en la maestra lo pasaba de 25 y SAP
    # rechazaba la fila ("The method got an invalid argument"). Se limpia aquí y se avisa si aun así queda más largo.
    result_df['formula texto'] = result_df['formula texto'].str.strip()
    textos_largos = result_df.loc[result_df['formula texto'].str.len() > 25, ['nit', 'formula texto']].drop_duplicates()
    if not textos_largos.empty:
        logger.warning(f"{len(textos_largos)} texto(s) de la maestra tienen más de 25 caracteres y SAP rechazará esas filas; corregir la maestra: {textos_largos.values.tolist()}")
    result_df["Valor_iva"] = parse_amount(result_df["Valor_iva"]).round()
    invalid_iva_mask = result_df["Valor_iva"].isna()
    result_df['tipo indicador'] = result_df['tipo indicador'].astype('string').str.strip().str.upper().fillna('')
    result_df['INDICADOR FORMULA'] = np.where(
        (result_df['Valor_iva'] == 0), 'VA', result_df['tipo indicador']
    )
    missing_indicator_mask = (result_df['INDICADOR FORMULA'] == '') & result_df['formula tipo'].notna()
    if missing_indicator_mask.any():
        logger.warning(f"{int(missing_indicator_mask.sum())} caso(s) con IVA no tienen 'tipo indicador' en la maestra; quedan en NOVEDADES VALIDACIÓN: {result_df.loc[missing_indicator_mask, 'Numero'].tolist()}")
    result_df['importe'] = result_df['valor SIN IVA'] + result_df['Valor_iva'].round(0)
    result_df['reteiva'] = np.where(
        (result_df["INDICADOR FORMULA"] == "VC") & (result_df["valor SIN IVA"] >= 105000), "02", np.where(
            (result_df["INDICADOR FORMULA"] == "VB") & (result_df["valor SIN IVA"] >= 524000), "01", " "
        )
    )
    result_df['SIN DIGITO'] = (pd.to_numeric(result_df['FORMULA BUSCAR NIT SAP'], errors='coerce').astype('Int64').astype(str).str[:-1])
    result_df['VALIDACION'] = np.where(result_df['SIN DIGITO'] == result_df['nit'], "SI", "NO")
    result_df.loc[invalid_iva_mask, 'VALIDACION'] = "NO (IVA inválido)"
    result_df.loc[missing_indicator_mask & ~invalid_iva_mask, 'VALIDACION'] = "NO (sin tipo indicador en la maestra)"
    validation_errors_df = result_df[result_df['VALIDACION'] != 'SI'].copy()
    result_df = result_df[result_df['VALIDACION'] == 'SI'].copy()
    result_df['Valor_iva'] = result_df['Valor_iva'].astype('int64')
    result_df['importe'] = result_df['importe'].astype('Int64')
    result_df = result_df[['Numero', 'fecha factura', 'nit', 'proveedor', 'referencia', 'valor SIN IVA', 'doc comp', 'formula valor', 'DIFERENCIA', 'formula tipo', 'formula texto', 'INDICADOR FORMULA', 'Valor_iva', 'importe', 'reteiva', 'FORMULA BUSCAR NIT SAP', 'SIN DIGITO', 'VALIDACION']]
    missing_mapping_mask = ~result_df['formula tipo'].isin(PLANTILLA_COLUMNS.keys())
    missing_mapping_df = result_df[missing_mapping_mask].copy()
    result_df = result_df[~missing_mapping_mask].copy()
    if not missing_mapping_df.empty:
        logger.warning(f"{len(missing_mapping_df)} registro(s) sin tipo válido en la maestra; no se causarán. Tipos encontrados: {missing_mapping_df['formula tipo'].fillna('VACÍO').unique().tolist()}")
    plantillas = {}
    for tipo_estado in result_df['formula tipo'].unique():
        subset = result_df[result_df['formula tipo'] == tipo_estado]
        columns = PLANTILLA_COLUMNS[tipo_estado]
        ordenes = subset['doc comp'].str.split()
        columnas_oc = []
        if tipo_estado in PLANTILLAS_VARIAS_ORDENES:
            # Tantas columnas de órdenes como órdenes trae la factura con más órdenes de este tipo (ORDEN, DOS, ..., ORDEN 16, ...)
            columnas_oc = order_columns(max(1, int(ordenes.map(len).max())))
            columns = [nueva for column in columns for nueva in (columnas_oc if column == 'ORDEN' else [column])]
        plantillas[tipo_estado] = pd.DataFrame({
            column: ordenes.str.get(columnas_oc.index(column)) if column in columnas_oc else subset[PLANTILLA_SOURCE_COLUMNS[column]]
            for column in columns
        })
    sheets = {
        "MAESTRA": mapping_df,
        "SAP": sap_df,
        "CASE": case_df,
        "NOVEDADES DIFERENCIAS": iva_errors_df,
    }
    if not validation_errors_df.empty:
        sheets["NOVEDADES VALIDACIÓN"] = validation_errors_df
    if not missing_mapping_df.empty:
        sheets["NOVEDADES MAESTRA"] = missing_mapping_df
    sheets["CRUCE"] = result_df
    for tipo_estado, df in plantillas.items():
        sheets[f"plantilla script {tipo_estado}"[:31]] = df
    return sheets

def latest_file(folder):
    '''
    Retorna el archivo más reciente de la carpeta (ignora temporales de Excel '~$'). Si la carpeta no existe o está vacía
    lanza un error claro (antes max() fallaba con "max() arg is an empty sequence").
    '''
    from datetime import datetime
    files = [os.path.join(folder, f) for f in os.listdir(folder) if not f.startswith("~$") and os.path.isfile(os.path.join(folder, f))] if os.path.isdir(folder) else []
    if not files:
        raise FileNotFoundError(f"No hay archivos de entrada en: {folder}")
    path = max(files, key=os.path.getmtime)
    logger.info(f"Archivo de entrada: '{os.path.basename(path)}' (modificado {datetime.fromtimestamp(os.path.getmtime(path)).strftime('%d/%m/%Y %I:%M %p')})")
    return path

@log_step("Generación de Resultado.xlsx")
def generate_final_report():
    import pandas as pd
    """Genera el Resultado.xlsx. Retorna la ruta del archivo o None si falló."""
    try:
        logger.info("Iniciando generación de informe...")
        case_file_path = latest_file(CASE_INPUT_PATH)
        sap_file_path = latest_file(SAP_INPUT_PATH)
        mapping_file_path = latest_file(MAPPING_FOLDER_PATH)
        logger.info(f"Archivos de entrada: CASE='{os.path.basename(case_file_path)}', SAP='{os.path.basename(sap_file_path)}', MAESTRA='{os.path.basename(mapping_file_path)}'")
        case_df = pd.read_excel(case_file_path, usecols=['Caso', 'Nit_proveedor', 'Nombre_proveedor', 'Numero_factura', 'Valor_bruto', 'Orden_de_compra', 'Fecha_factura', 'Valor_iva'])
        sap_df = pd.read_excel(sap_file_path, sheet_name="Tabla Dinamica")
        mapping_df = pd.read_excel(mapping_file_path)
        logger.info(f"Registros leídos: CASE={len(case_df)}, SAP={len(sap_df)}, MAESTRA={len(mapping_df)}")
        if case_df.empty:
            logger.warning("El informe del sistema de casos no trae casos; el CRUCE quedará vacío.")
        sheets = build_report(case_df, sap_df, mapping_df)
        logger.info(f"Hojas generadas (filas): {', '.join(f'{name}={len(df)}' for name, df in sheets.items())}")
        os.makedirs(OUTPUT_FOLDER_PATH, exist_ok=True)
        temp_path = os.path.join(OUTPUT_FOLDER_PATH, f"_tmp_Resultado_{os.getpid()}.xlsx")
        try:
            with pd.ExcelWriter(temp_path, engine='openpyxl') as writer:
                for sheet_name, df in sheets.items():
                    df.to_excel(writer, sheet_name=sheet_name, index=False)
            try:
                os.replace(temp_path, RESULT_FILE_PATH)
            except PermissionError as e:
                raise PermissionError(f"No se pudo reemplazar '{RESULT_FILE_PATH}'. ¿Está abierto en Excel? Ciérrelo y vuelva a ejecutar.") from e
        finally:
            if os.path.exists(temp_path):
                os.remove(temp_path)
        logger.info(f"Informe generado: {RESULT_FILE_PATH}")
        return RESULT_FILE_PATH
    except Exception as e:
        logger.error(f"Ocurrió un error al generar el informe:\n\n {str(e)} \n\n", exc_info=True)
        return None

@log_step("Validación de Resultado.xlsx existente")
def existing_report_from_today():
    """Cuando no se genera el reporte en esta ejecución, solo se permite usar uno generado hoy (evita enviar/causar un reporte viejo)."""
    from datetime import datetime
    if not os.path.isfile(RESULT_FILE_PATH):
        logger.error(f"No existe el reporte {RESULT_FILE_PATH}.")
        return None
    modified = datetime.fromtimestamp(os.path.getmtime(RESULT_FILE_PATH))
    if modified.date() != datetime.now().date():
        logger.error(f"El reporte existente es del {modified.strftime('%d/%m/%Y %I:%M %p')}, no de hoy; no se usará.")
        return None
    logger.warning(f"Se usará el reporte existente generado el {modified.strftime('%d/%m/%Y %I:%M %p')}.")
    return RESULT_FILE_PATH

def kill_process(process):
    """Termina los procesos cuyo nombre sea EXACTAMENTE `process` (antes coincidía por subcadena en nombre y línea de comandos, pudiendo matar procesos ajenos)."""
    import psutil
    found = False
    target = process.lower()
    for proc in psutil.process_iter(['pid', 'name']):
        try:
            name = proc.info.get('name') or ''
            if name.lower() == target:
                logger.info(f"Cerrando proceso: {name} (PID: {proc.pid})")
                proc.terminate()
                try:
                    proc.wait(timeout=3)
                except psutil.TimeoutExpired:
                    proc.kill()
                found = True
        except (psutil.NoSuchProcess, psutil.AccessDenied, psutil.ZombieProcess):
            continue
    return found

def verify_process_running(process_name):
    import psutil
    for process in psutil.process_iter(['name']):
        if process.info['name'] and process.info['name'].lower() == process_name.lower():
            return True
    return False

def open_app(exe_paths, subprocess_exe, window_title=None, maximize=True, timeout=10):
    import time
    import subprocess
    for exe_path in exe_paths:
        if not os.path.isfile(exe_path):
            continue
        try:
            print(f"Intentando abrir la aplicación desde: {exe_path}")
            subprocess.Popen([exe_path])
            start_time = time.time()
            while not verify_process_running(subprocess_exe):
                if time.time() - start_time >= timeout:
                    raise TimeoutError(f"La aplicación no inició en {timeout} segundos.")
                print("Waiting for the app to open...")
                time.sleep(0.5)
            logger.info(f"Aplicación iniciada correctamente: {exe_path}")
            if maximize and window_title:
                wait_for_window(window_title, timeout=timeout)
            return True
        except Exception as e:
            logger.warning(f"No se pudo iniciar la aplicación desde: {exe_path}: {e}")
    logger.error("No fue posible iniciar la aplicación con ninguna de las rutas.")
    return False

def get_outlook():
    import time
    import win32com.client
    OUTLOOK_PATHS = [
        r"C:\Program Files\Microsoft Office\root\Office16\OUTLOOK.EXE",
        r"C:\Program Files (x86)\Microsoft Office\root\Office16\OUTLOOK.EXE"
    ]
    if verify_process_running("OUTLOOK.EXE"):
        try:
            outlook = win32com.client.Dispatch("Outlook.Application")
            outlook.GetNamespace("MAPI")
            logger.info("Outlook ya estaba abierto y responde; se usa esa instancia (no se reinicia).")
            return outlook
        except Exception as e:
            logger.warning(f"Outlook está abierto pero no responde por COM ({e}); se reinicia.")
    kill_process("OUTLOOK.EXE")
    open_app(OUTLOOK_PATHS, "OUTLOOK.EXE", "Bandeja de entrada", timeout=30)
    deadline = time.monotonic() + OUTLOOK_TIMEOUT
    while True:
        try:
            outlook = win32com.client.Dispatch("Outlook.Application")
            namespace = outlook.GetNamespace("MAPI")
            namespace.GetDefaultFolder(6)
            if outlook.ActiveExplorer() is None:
                raise RuntimeError("La ventana principal de Outlook aún no está cargada.")
            logger.info("Outlook completamente desplegado y disponible por COM.")
            return outlook
        except Exception as e:
            if time.monotonic() >= deadline:
                raise TimeoutError(f"Outlook no quedó completamente desplegado en {OUTLOOK_TIMEOUT}s.") from e
            time.sleep(2)

def build_close_detail_file():
    '''
    Excel con el detalle del cierre de casos de esta ejecución (las mismas filas que se guardaron en el log de cierre):
    factura/referencia, caso del sistema de casos, documento SAP con que quedó (el de la nota), fecha de contabilización, estado y
    hora. Las filas que no se cerraron quedan resaltadas. Se guarda en output con la fecha del día, reemplazando el de
    días anteriores, para adjuntarlo al correo.
    Retorna la ruta, o None si en esta ejecución no se procesó ninguna fila del cierre o no se pudo crear el archivo (en
    ese caso el correo sale igual, solo con Resultado.xlsx).
    '''
    import pandas as pd
    from datetime import datetime
    from openpyxl.styles import Font, PatternFill
    from openpyxl.utils import get_column_letter
    if not closed_rows_detail:
        return None
    try:
        columnas = {
            "Referencia": "Factura / referencia",
            "Caso": "Caso sistema",
            "Documento": "Documento SAP (nota)",
            "Fecha contabilización": "Fecha contabilización",
            "Estado": "Estado",
            "Fecha y hora causación": "Fecha y hora del cierre",
        }
        df = pd.DataFrame(closed_rows_detail)[list(columnas)].rename(columns=columnas)
        for columna in ("Caso sistema", "Documento SAP (nota)"):
            df[columna] = [int(valor) if str(valor).strip().isdigit() else valor for valor in df[columna]]
        os.makedirs(OUTPUT_FOLDER_PATH, exist_ok=True)
        for anterior in OUTPUT_FOLDER_PATH.glob(f"{MAIL_CIERRE_ADJUNTO} *.xlsx"):
            try:
                anterior.unlink()
            except OSError as e:
                logger.warning(f"No se pudo borrar el detalle de cierre anterior '{anterior.name}': {e}")
        path = OUTPUT_FOLDER_PATH / f"{MAIL_CIERRE_ADJUNTO} {datetime.now().strftime('%d_%m_%Y')}.xlsx"
        hoja = "Cierre de casos"
        with pd.ExcelWriter(path, engine="openpyxl") as writer:
            df.to_excel(writer, sheet_name=hoja, index=False)
            ws = writer.sheets[hoja]
            ws.freeze_panes = "A2"
            ws.auto_filter.ref = ws.dimensions
            for celda in ws[1]:
                celda.font = Font(bold=True, color="FFFFFF")
                celda.fill = PatternFill("solid", fgColor="1F4E78")
            resaltado = PatternFill("solid", fgColor="FFF2CC")
            col_estado = list(df.columns).index("Estado") + 1
            for fila in ws.iter_rows(min_row=2):
                if str(fila[col_estado - 1].value).strip() != "Procesado exitosamente":
                    for celda in fila:
                        celda.fill = resaltado
            for i, columna in enumerate(df.columns, 1):
                ancho = max([len(str(columna))] + [len(str(valor)) for valor in df[columna]])
                ws.column_dimensions[get_column_letter(i)].width = min(ancho + 2, 90)
        pendientes = sum(str(estado).strip() != "Procesado exitosamente" for estado in df["Estado"])
        logger.info(f"Detalle del cierre para el correo: {path.name} ({len(df)} fila(s), {pendientes} sin cerrar).")
        return path
    except Exception as e:
        logger.warning(f"No se pudo crear el Excel con el detalle del cierre; el correo sale solo con Resultado.xlsx: {e}")
        return None

@log_step("Envío de correo")
def send_mail(file_path):
    try:
        logger.info("Enviando correo...")
        if not os.path.isfile(file_path):
            raise FileNotFoundError(f"No existe el adjunto: {file_path}")
        adjuntos = [Path(file_path)]
        detalle_cierre = build_close_detail_file()
        if detalle_cierre:
            adjuntos.append(detalle_cierre)
        body = build_mail_html(detalle_cierre)
        outlook = get_outlook()
        mail = outlook.CreateItem(0)
        for adjunto in adjuntos:
            mail.Attachments.Add(str(adjunto))
        mail.Subject = MAIL_SUBJECT
        mail.HTMLBody = body
        mail.To = MAIL_TO
        mail.CC = MAIL_CC
        mail.Send()
        logger.info(f"Correo enviado | Para: {MAIL_TO} | CC: {MAIL_CC} | Adjuntos: {', '.join(adjunto.name for adjunto in adjuntos)}")
        return True
    except Exception as e:
        logger.error(f"Ocurrió un error al enviar el correo:\n\n {str(e)} \n\n", exc_info=True)
        return False

def save_processed_row(referencia=None, indicador=None, orden=None, reteiva=None, hoja=None, estado=None):
    import os
    import pandas as pd
    from datetime import datetime
    def normalizar(valor, default="N/A"):
        """Convierte None, NaN o strings vacíos en un valor por defecto seguro."""
        if valor is None:
            return default
        if isinstance(valor, float) and pd.isna(valor):
            return default
        if isinstance(valor, str) and valor.strip() == "":
            return default
        return valor
    new_row = None
    try:
        timestamp = datetime.now().strftime("%d/%m/%Y %I:%M %p")
        referencia_norm = normalizar(referencia)
        indicador_norm = normalizar(indicador)
        orden_norm = normalizar(orden)
        reteiva_norm = normalizar(reteiva)
        hoja_norm = normalizar(hoja)
        estado_norm = normalizar(estado, default="Sin estado")
        new_row = pd.DataFrame({
            'Fecha y hora causación': [timestamp],
            'Referencia': [referencia_norm],
            'Indicador': [indicador_norm],
            'Orden': [orden_norm],
            'Reteiva': [reteiva_norm],
            'Hoja': [hoja_norm],
            'Estado': [estado_norm]
        })
        if os.path.exists(LOGS_FILE_PATH):
            try:
                df_existente = pd.read_excel(LOGS_FILE_PATH, dtype=str)
                df_actualizado = pd.concat([df_existente, new_row], ignore_index=True)
            except Exception as e_lectura:
                backup_path = LOGS_FILE_PATH.with_name(f"{LOGS_FILE_PATH.stem}_ilegible_{datetime.now().strftime('%Y_%m_%d_%H_%M_%S')}.xlsx")
                os.replace(LOGS_FILE_PATH, backup_path)
                logger.error(f"No se pudo leer el log de documentos procesados ({e_lectura}); se conserva como '{backup_path.name}' y se crea uno nuevo con esta fila.")
                df_actualizado = new_row
        else:
            df_actualizado = new_row
        df_actualizado.to_excel(LOGS_FILE_PATH, index=False)
        return True
    except Exception as e:
        logger.error(f"Ocurrió un error al guardar el registro ({referencia} - {estado}):\n\n {str(e)} \n\n", exc_info=True)
        if new_row is not None:
            try:
                backup_csv = BROWSER_DATA_PATH.parent / "logs_respaldo" / LOGGER_NAME / f"{LOGS_FILE_PATH.stem}_respaldo_{datetime.now().strftime('%Y_%m_%d')}.csv"
                backup_csv.parent.mkdir(parents=True, exist_ok=True)
                new_row.to_csv(backup_csv, mode="a", header=not backup_csv.exists(), index=False, sep=";", encoding="utf-8-sig")
                logger.warning(f"El registro se guardó en el respaldo local: {backup_csv}")
            except Exception as e_respaldo:
                logger.error(f"Tampoco se pudo guardar el registro en el respaldo local: {e_respaldo}")
        return False

def register_row_result(hoja, result):
    '''
    Acumula por plantilla el resultado de cada fila causada (OK / ADVERTENCIA / ERROR) para el resumen de run_scripts.
    '''
    row_results.setdefault(hoja, {"OK": 0, "ADVERTENCIA": 0, "ERROR": 0})[result] += 1

def sap_row_result(session, hoja, fila, referencia):
    '''
    Lee la barra de estado de SAP después de guardar (F11) y deja en el log si la fila quedó contabilizada (S con "Se ha creado el doc."),
    sin confirmación (W / I / sin mensaje / S sin documento creado, p. ej. "El documento factura aún contiene mensajes") o rechazada
    por SAP (E / A). Retorna el texto de la barra de estado.
    '''
    sbar = session.findById("wnd[0]/sbar")
    estado, tipo = sbar.Text, sbar.MessageType
    if tipo == "S" and "se ha creado el doc" in estado.lower():
        register_row_result(hoja, "OK")
        logger.info(f"[{hoja}] Fila {fila} ({referencia}) CONTABILIZADA | SAP [{tipo}]: {estado}")
    elif tipo in ("E", "A"):
        register_row_result(hoja, "ERROR")
        logger.error(f"[{hoja}] Fila {fila} ({referencia}) RECHAZADA por SAP | SAP [{tipo}]: {estado}")
    else:
        register_row_result(hoja, "ADVERTENCIA")
        logger.warning(f"[{hoja}] Fila {fila} ({referencia}) SIN CONFIRMACIÓN de contabilización | {sap_status(session)}")
    return estado

def sap_window_texts(session, wnd, limite=12):
    '''
    Textos visibles de una ventana de SAP (etiquetas y campos de su área de usuario, máximo `limite`), para dejar en el log
    qué mostró una ventana emergente.
    '''
    textos = []
    def recorrer(componente):
        hijos = componente.Children
        for i in range(hijos.Count):
            if len(textos) >= limite:
                return
            hijo = hijos.ElementAt(i)
            try:
                texto = str(hijo.Text).strip()
            except Exception:
                texto = ""
            if texto:
                textos.append(texto)
            if hijo.ContainerType:
                recorrer(hijo)
    try:
        recorrer(session.findById(f"{wnd}/usr"))
    except Exception:
        pass
    return textos

def unexpected_popup_error(session, wnd, contexto):
    '''
    Error para una ventana emergente que la grabación no tiene en ese paso: no se pulsa nada en ella; la fila queda en ERROR
    (sin contabilizar) y `close_sap_popups` la cancela con F12. El mensaje lleva el título y los textos que mostró SAP.
    '''
    ventana = session.findById(wnd)
    return RuntimeError(f"SAP mostró la ventana '{ventana.Text}' {contexto}, que la grabación no tiene en ese paso; no se pulsó nada en ella. Textos: {sap_window_texts(session, wnd)}")

def press_recorded_popup_key(session, wnd, contexto, boton=None):
    '''
    Paso de la grabación sobre una ventana emergente de confirmación: si SAP la muestra, deja en el log su título y textos y
    pulsa UNA vez lo mismo que la grabación (Enter, o el botón `boton` de su barra, p. ej. "btn[0]"); si después sigue abierta
    una ventana en ese nivel, lanza error sin pulsar nada más. Si SAP no la muestra, no hay nada que pulsar y se sigue.
    '''
    ventana = session.findById(wnd, False)
    if ventana is None:
        logger.info(f"{contexto}: SAP no mostró la ventana {wnd} que aparece en la grabación; no hay nada que pulsar.")
        return
    tecla = f"su botón {boton}" if boton else "Enter"
    logger.info(f"{contexto}: SAP mostró la ventana '{ventana.Text}': {sap_window_texts(session, wnd)}; se pulsa {tecla} como en la grabación.")
    if boton:
        session.findById(f"{wnd}/tbar[0]/{boton}").press()
    else:
        ventana.sendVKey(0)
    if session.findById(wnd, False) is not None:
        raise unexpected_popup_error(session, wnd, f"{contexto} después de pulsar {tecla}")

def close_alternative_account_list(session, contexto):
    '''
    Lista "Alterna a ..." (cuentas de mayor alternativas del proveedor) que SAP abre al validar las órdenes de COMPANY_A: se
    CIERRA sin elegir ninguna línea y se sigue, como la grabación de noviembre de 2026 (Script1.vbs: wnd[2].close). Antes se
    elegía la línea lbl[12,20] de company_a_posting.vbs y eso llevaba a una cuenta bloqueada para contabilizaciones.
    Retorna True si cerró la lista y False si SAP no abrió ninguna ventana. Si la ventana no es esa lista, o sigue abierta
    después de cerrarla, lanza error sin pulsar nada más.
    '''
    ventana = session.findById("wnd[2]", False)
    if ventana is None:
        return False
    titulo = str(ventana.Text)
    if not titulo.startswith("Alterna a"):
        raise unexpected_popup_error(session, "wnd[2]", contexto)
    logger.info(f"{contexto}: SAP abrió la lista '{titulo}'; se cierra sin elegir ninguna línea, como en la grabación.")
    ventana.Close()
    if session.findById("wnd[2]", False) is not None:
        raise unexpected_popup_error(session, "wnd[2]", f"{contexto} después de cerrar la lista '{titulo}'")
    return True

def close_sap_popups(session, limite=5):
    '''
    Cierra (F12 = Cancelar) las ventanas emergentes que hayan quedado abiertas después de un error, de la más reciente a la
    primera, para que la siguiente fila arranque desde la ventana principal (p. ej. si falló dentro de la selección múltiple).
    '''
    try:
        for _ in range(limite):
            abiertas = [numero for numero in range(1, 6) if session.findById(f"wnd[{numero}]", False) is not None]
            if not abiertas:
                return
            ventana = session.findById(f"wnd[{abiertas[-1]}]")
            logger.info(f"Se cierra la ventana '{ventana.Text}' que quedó abierta en SAP.")
            ventana.sendVKey(12)
    except Exception as e:
        logger.warning(f"No fue posible cerrar las ventanas emergentes de SAP: {e}")

def enter_company_code(session):
    '''
    Primera MIRO de la sesión: si SAP pide la sociedad, ingresa el código de sociedad configurado. Se revisa en cada fila (no solo en la primera) para no
    depender de qué fila o plantilla abrió la primera MIRO. Retorna False (ya no hay que pedir la sociedad), como
    `ingresar_sociedad` en las demás plantillas.
    '''
    sociedad = session.findById("wnd[1]/usr/ctxtBKPF-BUKRS", False)
    if sociedad is not None:
        sociedad.Text = SAP_COMPANY_CODE
        session.findById("wnd[1]/tbar[0]/btn[0]").Press()
    return False

def recorded_order_cells(ordenes, casillas):
    '''Las `casillas` órdenes que escribe la grabación: las de la factura y en blanco las que sobran, como el VBS con celdas vacías.'''
    if len(ordenes) > casillas:
        raise ValueError(f"la factura trae {len(ordenes)} órdenes y la grabación solo tiene {casillas} casillas")
    return list(ordenes) + [""] * (casillas - len(ordenes))

def adopt_purchase_orders(session):
    '''Adoptar (F8) en la selección múltiple, como las grabaciones; lanza error si la ventana de selección no se cerró.'''
    session.findById("wnd[1]/tbar[0]/btn[8]").press()
    if session.findById(MIRO_TABLA_SELECCION_MULTIPLE, False) is not None:
        raise RuntimeError(f"la selección múltiple de órdenes no se cerró al adoptar las posiciones (F8) | {sap_status(session)}")

def write_purchase_orders_in_groups(session, ordenes, revisar_ventana):
    '''
    Escribe las órdenes en la tabla de "Selección múltiple" en grupos de FILAS_GRUPO_ORDENES filas, como company_a_posting.vbs, tantos
    grupos como órdenes traiga la factura: las que sobran del último grupo en blanco y, entre grupos, baja la tabla de una en
    una (posiciones 1 a 5, 6 a 10, ...). Después de cada desplazamiento llama `revisar_ventana(momento)` para atender la
    ventana que SAP abra. Si la tabla no baja lo suficiente para todas las órdenes lanza error antes de escribir encima de otras.
    '''
    grupos = max(1, -(-len(ordenes) // FILAS_GRUPO_ORDENES))
    casillas = recorded_order_cells(ordenes, FILAS_GRUPO_ORDENES * grupos)
    for grupo in range(grupos):
        if grupo:
            for posicion in range(FILAS_GRUPO_ORDENES * (grupo - 1) + 1, FILAS_GRUPO_ORDENES * grupo + 1):
                barra = session.findById(MIRO_TABLA_SELECCION_MULTIPLE).VerticalScrollbar
                if posicion > barra.Maximum:
                    raise RuntimeError(f"la tabla de selección múltiple solo baja hasta la posición {barra.Maximum} y se necesita la {posicion} para las {len(ordenes)} órdenes")
                barra.Position = posicion
                revisar_ventana(f"al bajar la tabla de órdenes a la posición {posicion}")
        for fila, orden in enumerate(casillas[FILAS_GRUPO_ORDENES * grupo:FILAS_GRUPO_ORDENES * (grupo + 1)]):
            session.findById(f"{MIRO_TABLA_SELECCION_MULTIPLE}/ctxtRM08M-EBELN[0,{fila}]").Text = orden

def select_purchase_orders_company_a(session, ordenes, contexto):
    '''
    "Selección múltiple" de órdenes en MIRO como company_a_posting.vbs, con los ajustes de la grabación de noviembre de 2026
    (Script1.vbs): escribe las órdenes en grupos de 5 filas (`write_purchase_orders_in_groups`, tantos grupos como órdenes) y,
    si SAP abre la lista "Alterna a ..." al bajar la tabla o al adoptar, la cierra sin elegir ninguna línea
    (`close_alternative_account_list`). Luego Adoptar (F8), sin ✓ antes. Si la lista aparece al adoptar y la selección sigue
    abierta, se pulsa Adoptar una vez más. Cualquier otra ventana deja la fila en ERROR sin contabilizar.
    '''
    session.findById(MIRO_BOTON_SELECCION_MULTIPLE).press()
    write_purchase_orders_in_groups(session, ordenes, lambda momento: close_alternative_account_list(session, f"{contexto} {momento}"))
    session.findById("wnd[1]/tbar[0]/btn[8]").press()
    lista_cerrada = close_alternative_account_list(session, f"{contexto} al adoptar las órdenes (F8)")
    if session.findById(MIRO_TABLA_SELECCION_MULTIPLE, False) is not None:
        if not lista_cerrada:
            raise RuntimeError(f"la selección múltiple de órdenes no se cerró al adoptar las posiciones (F8) | {sap_status(session)}")
        logger.info(f"{contexto}: la selección múltiple sigue abierta después de cerrar la lista; se pulsa Adoptar (F8) otra vez.")
        adopt_purchase_orders(session)

def select_purchase_orders_company_b(session, ordenes, contexto):
    '''
    "Selección múltiple" de órdenes en MIRO igual que company_b_posting.vbs (líneas 60 a 72): escribe las 7 casillas (ORDEN a SIETE;
    las vacías en blanco), ✓ (btn[0]), en la ventana que SAP abre (wnd[2]) pulsa su ✓ (btn[0]) y Adoptar (F8). Si la factura
    trae más de 7 órdenes, las escribe en grupos de 5 filas bajando la tabla (`write_purchase_orders_in_groups`, como COMPANY_A);
    si SAP abre la lista "Alterna a ..." al bajar la tabla, pulsa su ✓ (btn[0]) igual que la grabación al validar las órdenes.
    Cualquier otra ventana deja la fila en ERROR sin contabilizar.
    '''
    def revisar_ventana(momento):
        ventana = session.findById("wnd[2]", False)
        if ventana is None:
            return
        if not str(ventana.Text).startswith("Alterna a"):
            raise unexpected_popup_error(session, "wnd[2]", f"{contexto} {momento}")
        press_recorded_popup_key(session, "wnd[2]", f"{contexto} {momento}", boton="btn[0]")

    session.findById(MIRO_BOTON_SELECCION_MULTIPLE).press()
    if len(ordenes) <= COMPANY_B_CASILLAS_GRABACION:
        casillas = recorded_order_cells(ordenes, COMPANY_B_CASILLAS_GRABACION)
        for fila, orden in enumerate(casillas):
            session.findById(f"{MIRO_TABLA_SELECCION_MULTIPLE}/ctxtRM08M-EBELN[0,{fila}]").Text = orden
    else:
        write_purchase_orders_in_groups(session, ordenes, revisar_ventana)
    session.findById("wnd[1]/tbar[0]/btn[0]").press()
    press_recorded_popup_key(session, "wnd[2]", f"{contexto} al validar las órdenes", boton="btn[0]")
    adopt_purchase_orders(session)

def script_3R(df, session, ingresar_sociedad):
    HOJA = "3R"
    for _, fila in df.iterrows(): 
        FECHA = fila["FECHA"] 
        REFERENCIA = fila["REFERENCIA"] 
        IMPORTE = fila["IMPORTE"] 
        TEX = fila["TEX"] 
        INDICADOR = fila["INDICADOR"] 
        TEXTOREF = fila["TEXTOREF"] 
        ORDEN = fila["ORDEN"] 
        RETEIVA = fila["RETEIVA"]
        logger.info(f"[{HOJA}] Procesando fila {_ + 1}: {FECHA, REFERENCIA, IMPORTE, TEX, INDICADOR, TEXTOREF, ORDEN, RETEIVA}")
        try:
            session.findById("wnd[0]/tbar[0]/okcd").Text = "/NMIRO"
            session.findById("wnd[0]").SendVKey(0)
            if ingresar_sociedad and _ == 0:
                session.findById("wnd[1]/usr/ctxtBKPF-BUKRS").Text = SAP_COMPANY_CODE
                session.findById("wnd[1]/tbar[0]/btn[0]").Press() 
                ingresar_sociedad = False 
            session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_TOTAL/ssubHEADER_SCREEN:SAPLFDCB:0010/ctxtINVFO-BLDAT").Text = FECHA
            session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_TOTAL/ssubHEADER_SCREEN:SAPLFDCB:0010/txtINVFO-XBLNR").Text = REFERENCIA
            session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_TOTAL/ssubHEADER_SCREEN:SAPLFDCB:0010/txtINVFO-WRBTR").Text = IMPORTE
            session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_TOTAL/ssubHEADER_SCREEN:SAPLFDCB:0010/chkINVFO-XMWST").Selected = True 
            session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_FI/ssubHEADER_SCREEN:SAPLFDCB:0150/txtINVFO-BKTXT").Text = TEX
            session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_TOTAL").Select() 
            session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_TOTAL/ssubHEADER_SCREEN:SAPLFDCB:0010/cmbINVFO-MWSKZ").Key = INDICADOR
            session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_TOTAL/ssubHEADER_SCREEN:SAPLFDCB:0010/ctxtINVFO-SGTXT").text = TEXTOREF
            session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/subITEMS:SAPLMR1M:6010/tabsITEMTAB/tabpITEMS_PO/ssubTABS:SAPLMR1M:6020/subREFERENZBELEG:SAPLMR1M:6211/ctxtRM08M-EBELN").Text = ORDEN
            session.findById("wnd[0]").SendVKey(0) 
            session.findById("wnd[1]").SendVKey(0) 
            session.findById("wnd[0]").SendVKey(12)
            session.findById("wnd[0]").SendVKey(0) 
            session.findById("wnd[0]").SendVKey(0) 
            session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_WT").Select() 
            session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_WT/ssubHEADER_SCREEN:SAPLFDCB:0080/subSUB_WT:SAPLFWTD:0120/tblSAPLFWTDWT_DIALOG/ctxtACWT_ITEM-WT_WITHCD[1,1]").Text = RETEIVA
            session.findById("wnd[0]").SendVKey(11)
            estado = sap_row_result(session, HOJA, _ + 1, referencia=REFERENCIA)
            session.findById("wnd[0]/tbar[0]/btn[3]").Press()
            save_processed_row(REFERENCIA, INDICADOR, ORDEN, RETEIVA, HOJA, estado)
        except Exception as e:
            logger.error(f"[{HOJA}] Ocurrió un error en la fila {_ + 1}, ({REFERENCIA}) | {sap_status(session)}:\n\n {str(e)} \n\n", exc_info=True)
            register_row_result(HOJA, "ERROR")
            save_processed_row(REFERENCIA, INDICADOR, ORDEN, RETEIVA, HOJA, f"ERROR: {e}")
    return ingresar_sociedad

def script_RSTC(df, session, ingresar_sociedad):
    HOJA = "RSTC"
    for _, fila in df.iterrows(): 
        FECHA = fila['FECHA'] 
        REFERENCIA = fila['REFERENCIA'] 
        IMPORTE = fila['IMPORTE'] 
        TEX = fila['TEX'] 
        INDICADOR = fila['INDICADOR'] 
        TEXTOREF = fila['TEXTOREF'] 
        ORDEN = fila['ORDEN'] 
        RETEIVA = fila['RETEIVA'] 
        BASERTEICA = fila['BASE RTE ICA'] 
        logger.info(f"[{HOJA}] Procesando fila {_ + 1}: {FECHA, REFERENCIA, IMPORTE, TEX, INDICADOR, TEXTOREF, ORDEN, RETEIVA, BASERTEICA}") 
        try:
            session.findById("wnd[0]/tbar[0]/okcd").Text = "/NMIRO" 
            session.findById("wnd[0]").SendVKey(0) 
            if ingresar_sociedad and _ == 0:
                session.findById("wnd[1]/usr/ctxtBKPF-BUKRS").Text = SAP_COMPANY_CODE 
                session.findById("wnd[1]/tbar[0]/btn[0]").Press() 
                ingresar_sociedad = False 
            session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_TOTAL/ssubHEADER_SCREEN:SAPLFDCB:0010/ctxtINVFO-BLDAT").Text = FECHA 
            session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_TOTAL/ssubHEADER_SCREEN:SAPLFDCB:0010/txtINVFO-XBLNR").Text = REFERENCIA 
            session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_TOTAL/ssubHEADER_SCREEN:SAPLFDCB:0010/txtINVFO-WRBTR").Text = IMPORTE 
            session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_TOTAL/ssubHEADER_SCREEN:SAPLFDCB:0010/chkINVFO-XMWST").Selected = True 
            session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_FI/ssubHEADER_SCREEN:SAPLFDCB:0150/txtINVFO-BKTXT").Text = TEX 
            session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_TOTAL").Select() 
            session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_TOTAL/ssubHEADER_SCREEN:SAPLFDCB:0010/cmbINVFO-MWSKZ").Key = INDICADOR
            session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_TOTAL/ssubHEADER_SCREEN:SAPLFDCB:0010/ctxtINVFO-SGTXT").text = TEXTOREF 
            session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/subITEMS:SAPLMR1M:6010/tabsITEMTAB/tabpITEMS_PO/ssubTABS:SAPLMR1M:6020/subREFERENZBELEG:SAPLMR1M:6211/ctxtRM08M-EBELN").Text = ORDEN 
            session.findById("wnd[0]").SendVKey(0)
            session.findById("wnd[1]").SendVKey(0)
            session.findById("wnd[0]").SendVKey(12)
            session.findById("wnd[0]").SendVKey(0)
            session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_WT").Select()
            session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_WT/ssubHEADER_SCREEN:SAPLFDCB:0080/subSUB_WT:SAPLFWTD:0120/tblSAPLFWTDWT_DIALOG/ctxtACWT_ITEM-WT_WITHCD[1,0]").Text = RETEIVA
            session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_WT/ssubHEADER_SCREEN:SAPLFDCB:0080/subSUB_WT:SAPLFWTD:0120/tblSAPLFWTDWT_DIALOG/txtACWT_ITEM-WT_QSSHB[2,1]").Text = BASERTEICA 
            session.findById("wnd[0]").SendVKey(11)
            estado = sap_row_result(session, HOJA, _ + 1, REFERENCIA)
            session.findById("wnd[0]/tbar[0]/btn[3]").Press()
            save_processed_row(REFERENCIA, INDICADOR, ORDEN, RETEIVA, HOJA, estado)
        except Exception as e:
            logger.error(f"[{HOJA}] Ocurrió un error en la fila {_ + 1}, ({REFERENCIA}) | {sap_status(session)}:\n\n {str(e)} \n\n", exc_info=True)
            register_row_result(HOJA, "ERROR")
            save_processed_row(REFERENCIA, INDICADOR, ORDEN, RETEIVA, HOJA, f"ERROR: {e}")
    return ingresar_sociedad

def script_RSTS(df, session, ingresar_sociedad):
    HOJA = "RSTS"
    for _, fila in df.iterrows():
        FECHA = fila["FECHA"]
        REFERENCIA = fila["REFERENCIA"]
        IMPORTE = fila["IMPORTE"]
        TEX = fila["TEX"]
        INDICADOR = fila["INDICADOR"]
        TEXTOREF = fila["TEXTOREF"]
        ORDEN = fila["ORDEN"]
        RETEIVA = fila["RETEIVA"]
        logger.info(f"[{HOJA}] Procesando fila {_ + 1}: {FECHA, REFERENCIA, IMPORTE, TEX, INDICADOR, TEXTOREF, ORDEN, RETEIVA}")
        try:
            session.findById("wnd[0]/tbar[0]/okcd").Text = "/NMIRO"
            session.findById("wnd[0]").SendVKey(0)
            if ingresar_sociedad and _ == 0:
                session.findById("wnd[1]/usr/ctxtBKPF-BUKRS").Text = SAP_COMPANY_CODE
                session.findById("wnd[1]/tbar[0]/btn[0]").Press()
                ingresar_sociedad = False
            session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_TOTAL/ssubHEADER_SCREEN:SAPLFDCB:0010/ctxtINVFO-BLDAT").Text = FECHA
            session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_TOTAL/ssubHEADER_SCREEN:SAPLFDCB:0010/txtINVFO-XBLNR").Text = REFERENCIA 
            session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_TOTAL/ssubHEADER_SCREEN:SAPLFDCB:0010/txtINVFO-WRBTR").Text = IMPORTE 
            session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_TOTAL/ssubHEADER_SCREEN:SAPLFDCB:0010/chkINVFO-XMWST").Selected = True 
            session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_FI/ssubHEADER_SCREEN:SAPLFDCB:0150/txtINVFO-BKTXT").Text = TEX 
            session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_TOTAL").Select() 
            session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_TOTAL/ssubHEADER_SCREEN:SAPLFDCB:0010/cmbINVFO-MWSKZ").Key = INDICADOR 
            session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_TOTAL/ssubHEADER_SCREEN:SAPLFDCB:0010/ctxtINVFO-SGTXT").Text = TEXTOREF 
            session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/subITEMS:SAPLMR1M:6010/tabsITEMTAB/tabpITEMS_PO/ssubTABS:SAPLMR1M:6020/subREFERENZBELEG:SAPLMR1M:6211/ctxtRM08M-EBELN").Text = ORDEN 
            session.findById("wnd[0]").SendVKey(0) 
            session.findById("wnd[1]").SendVKey(0) 
            session.findById("wnd[0]").SendVKey(12) 
            session.findById("wnd[0]").SendVKey(0) 
            session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_WT").Select() 
            session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_WT/ssubHEADER_SCREEN:SAPLFDCB:0080/subSUB_WT:SAPLFWTD:0120/tblSAPLFWTDWT_DIALOG/ctxtACWT_ITEM-WT_WITHCD[1,0]").Text = RETEIVA 
            session.findById("wnd[0]").SendVKey(11)
            estado = sap_row_result(session, HOJA, _ + 1, REFERENCIA)
            session.findById("wnd[0]/tbar[0]/btn[3]").Press()
            save_processed_row(REFERENCIA, INDICADOR, ORDEN, RETEIVA, HOJA, estado)
        except Exception as e:
            logger.error(f"[{HOJA}] Ocurrió un error en la fila {_ + 1}, ({REFERENCIA}) | {sap_status(session)}:\n\n {str(e)} \n\n", exc_info=True)
            register_row_result(HOJA, "ERROR")
            save_processed_row(REFERENCIA, INDICADOR, ORDEN, RETEIVA, HOJA, f"ERROR: {e}")
    return ingresar_sociedad 

def script_GC(df, session, ingresar_sociedad):
    HOJA = "GC"
    for _, fila in df.iterrows(): 
        FECHA = fila['FECHA'] 
        REFERENCIA = fila['REFERENCIA'] 
        IMPORTE = fila['IMPORTE'] 
        TEX = fila['TEX'] 
        INDICADOR = fila['INDICADOR'] 
        TEXTOREF = fila['TEXTOREF'] 
        ORDEN = fila['ORDEN'] 
        logger.info(f"[{HOJA}] Procesando fila {_ + 1}: {FECHA, REFERENCIA, IMPORTE, TEX, INDICADOR, TEXTOREF, ORDEN}") 
        try:
            session.findById("wnd[0]/tbar[0]/okcd").Text = "/NMIRO" 
            session.findById("wnd[0]").SendVKey(0) 
            if ingresar_sociedad and _ == 0:
                session.findById("wnd[1]/usr/ctxtBKPF-BUKRS").Text = SAP_COMPANY_CODE 
                session.findById("wnd[1]/tbar[0]/btn[0]").Press() 
                ingresar_sociedad = False 
            session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_TOTAL/ssubHEADER_SCREEN:SAPLFDCB:0010/ctxtINVFO-BLDAT").Text = FECHA 
            session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_TOTAL/ssubHEADER_SCREEN:SAPLFDCB:0010/txtINVFO-XBLNR").Text = REFERENCIA 
            session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_TOTAL/ssubHEADER_SCREEN:SAPLFDCB:0010/txtINVFO-WRBTR").Text = IMPORTE 
            session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_TOTAL/ssubHEADER_SCREEN:SAPLFDCB:0010/chkINVFO-XMWST").Selected = True 
            session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_FI/ssubHEADER_SCREEN:SAPLFDCB:0150/txtINVFO-BKTXT").Text = TEX 
            session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_TOTAL").Select() 
            session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_TOTAL/ssubHEADER_SCREEN:SAPLFDCB:0010/cmbINVFO-MWSKZ").Key = INDICADOR 
            session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_TOTAL/ssubHEADER_SCREEN:SAPLFDCB:0010/ctxtINVFO-SGTXT").text = TEXTOREF 
            session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/subITEMS:SAPLMR1M:6010/tabsITEMTAB/tabpITEMS_PO/ssubTABS:SAPLMR1M:6020/subREFERENZBELEG:SAPLMR1M:6211/ctxtRM08M-EBELN").Text = ORDEN 
            session.findById("wnd[0]").SendVKey(0) 
            session.findById("wnd[1]").SendVKey(0) 
            session.findById("wnd[0]").SendVKey(12) 
            session.findById("wnd[0]").SendVKey(0) 
            session.findById("wnd[0]").SendVKey(0) 
            session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_TAX").Select() 
            session.findById("wnd[0]").SendVKey(0) 
            session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_WT").Select() 
            session.findById("wnd[0]").SendVKey(0) 
            session.findById("wnd[0]").SendVKey(11)
            estado = sap_row_result(session, HOJA, _ + 1, REFERENCIA)
            session.findById("wnd[0]/tbar[0]/btn[3]").Press()
            save_processed_row(REFERENCIA, INDICADOR, ORDEN, hoja=HOJA, estado=estado)
        except Exception as e:
            logger.error(f"[{HOJA}] Ocurrió un error en la fila {_ + 1}, ({REFERENCIA}) | {sap_status(session)}:\n\n {str(e)} \n\n", exc_info=True)
            register_row_result(HOJA, "ERROR")
            save_processed_row(REFERENCIA, INDICADOR, ORDEN, hoja=HOJA, estado=f"ERROR: {e}")
    return ingresar_sociedad

def script_GCA(df, session, ingresar_sociedad):
    HOJA = "GCA"
    for _, fila in df.iterrows():
        FECHA = fila['FECHA'] 
        REFERENCIA = fila['REFERENCIA'] 
        IMPORTE = fila['IMPORTE'] 
        TEX = fila['TEX'] 
        INDICADOR = fila['INDICADOR'] 
        TEXTOREF = fila['TEXTOREF'] 
        ORDEN = fila['ORDEN']
        BASE = fila['BASE']
        logger.info(f"[{HOJA}] Procesando fila {_ + 1}: {FECHA, REFERENCIA, IMPORTE, TEX, INDICADOR, TEXTOREF, ORDEN, BASE}")
        try:
            session.findById("wnd[0]/tbar[0]/okcd").Text = "/NMIRO"
            session.findById("wnd[0]").SendVKey(0) 
            if ingresar_sociedad and _ == 0:
                session.findById("wnd[1]/usr/ctxtBKPF-BUKRS").Text = SAP_COMPANY_CODE 
                session.findById("wnd[1]/tbar[0]/btn[0]").Press() 
                ingresar_sociedad = False 
            session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_TOTAL/ssubHEADER_SCREEN:SAPLFDCB:0010/ctxtINVFO-BLDAT").Text = FECHA 
            session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_TOTAL/ssubHEADER_SCREEN:SAPLFDCB:0010/txtINVFO-XBLNR").Text = REFERENCIA 
            session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_TOTAL/ssubHEADER_SCREEN:SAPLFDCB:0010/txtINVFO-WRBTR").Text = IMPORTE 
            session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_TOTAL/ssubHEADER_SCREEN:SAPLFDCB:0010/chkINVFO-XMWST").Selected = True 
            session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_FI/ssubHEADER_SCREEN:SAPLFDCB:0150/txtINVFO-BKTXT").Text = TEX 
            session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_TOTAL").Select() 
            session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_TOTAL/ssubHEADER_SCREEN:SAPLFDCB:0010/cmbINVFO-MWSKZ").Key = INDICADOR 
            session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_TOTAL/ssubHEADER_SCREEN:SAPLFDCB:0010/ctxtINVFO-SGTXT").text = TEXTOREF 
            session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/subITEMS:SAPLMR1M:6010/tabsITEMTAB/tabpITEMS_PO/ssubTABS:SAPLMR1M:6020/subREFERENZBELEG:SAPLMR1M:6211/ctxtRM08M-EBELN").Text = ORDEN 
            session.findById("wnd[0]").SendVKey(0)
            session.findById("wnd[1]").SendVKey(0)
            session.findById("wnd[0]").SendVKey(12)
            session.findById("wnd[0]").SendVKey(0)
            session.findById("wnd[0]").SendVKey(0)
            session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_TAX").Select()
            session.findById("wnd[0]").SendVKey(0)
            session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_WT").Select()
            tbl_ica = session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_WT/ssubHEADER_SCREEN:SAPLFDCB:0080/subSUB_WT:SAPLFWTD:0120/tblSAPLFWTDWT_DIALOG")
            for fila_ica in range(tbl_ica.RowCount):
                try:
                    desc_ica = tbl_ica.GetCell(fila_ica, 0).Text
                except Exception:
                    desc_ica = ""
                if "ICA" in desc_ica.upper():
                    campo_ica = session.findById(
                        f"wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_WT/ssubHEADER_SCREEN:SAPLFDCB:0080/subSUB_WT:SAPLFWTD:0120/tblSAPLFWTDWT_DIALOG/txtACWT_ITEM-WT_QSSHB[2,{fila_ica}]"
                    )
                    campo_ica.SetFocus()
                    campo_ica.Text = BASE
                    break
            else:
                logger.warning(f"[{HOJA}] Fila {_ + 1} ({REFERENCIA}): no se encontró la retención ICA en la pestaña de retenciones; no se ingresó la BASE.")
            session.findById("wnd[0]").SendVKey(0)
            session.findById("wnd[0]").SendVKey(11)
            estado = sap_row_result(session, HOJA, _ + 1, REFERENCIA)
            session.findById("wnd[0]/tbar[0]/btn[3]").Press()
            save_processed_row(REFERENCIA, INDICADOR, ORDEN, hoja=HOJA, estado=estado)
        except Exception as e:
            logger.error(f"[{HOJA}] Ocurrió un error en la fila {_ + 1}, ({REFERENCIA}) | {sap_status(session)}:\n\n {str(e)} \n\n", exc_info=True)
            register_row_result(HOJA, "ERROR")
            save_processed_row(REFERENCIA, INDICADOR, ORDEN, hoja=HOJA, estado=f"ERROR: {e}")
    return ingresar_sociedad

def script_2RA(df, session, ingresar_sociedad):
    HOJA = "2RA"
    for _, fila in df.iterrows():
        FECHA = fila['FECHA']
        REFERENCIA = fila['REFERENCIA']
        IMPORTE = fila['IMPORTE']
        TEX = fila['TEX']
        INDICADOR = fila['INDICADOR']
        TEXTOREF = fila['TEXTOREF']
        ORDEN = fila['ORDEN']
        RETEIVA = fila['RETEIVA']
        BASE = fila['BASE']
        logger.info(f"[{HOJA}] Procesando fila {_ + 1}: {FECHA, REFERENCIA, IMPORTE, TEX, INDICADOR, TEXTOREF, ORDEN, RETEIVA, BASE}")
        try:
            session.findById("wnd[0]/tbar[0]/okcd").Text = "/NMIRO"
            session.findById("wnd[0]").SendVKey(0)
            if ingresar_sociedad and _ == 0:
                session.findById("wnd[1]/usr/ctxtBKPF-BUKRS").Text = SAP_COMPANY_CODE
                session.findById("wnd[1]/tbar[0]/btn[0]").Press()
                ingresar_sociedad = False
            session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_TOTAL/ssubHEADER_SCREEN:SAPLFDCB:0010/ctxtINVFO-BLDAT").Text = FECHA
            session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_TOTAL/ssubHEADER_SCREEN:SAPLFDCB:0010/txtINVFO-XBLNR").Text = REFERENCIA
            session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_TOTAL/ssubHEADER_SCREEN:SAPLFDCB:0010/txtINVFO-WRBTR").Text = IMPORTE
            session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_TOTAL/ssubHEADER_SCREEN:SAPLFDCB:0010/chkINVFO-XMWST").Selected = True
            session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_FI/ssubHEADER_SCREEN:SAPLFDCB:0150/txtINVFO-BKTXT").Text = TEX
            session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_TOTAL").Select()
            session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_TOTAL/ssubHEADER_SCREEN:SAPLFDCB:0010/cmbINVFO-MWSKZ").Key = INDICADOR
            session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_TOTAL/ssubHEADER_SCREEN:SAPLFDCB:0010/ctxtINVFO-SGTXT").text = TEXTOREF
            session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/subITEMS:SAPLMR1M:6010/tabsITEMTAB/tabpITEMS_PO/ssubTABS:SAPLMR1M:6020/subREFERENZBELEG:SAPLMR1M:6211/ctxtRM08M-EBELN").Text = ORDEN
            session.findById("wnd[0]").SendVKey(0)
            session.findById("wnd[1]").SendVKey(0)
            session.findById("wnd[0]").SendVKey(12)
            session.findById("wnd[0]").SendVKey(0)
            session.findById("wnd[0]").SendVKey(0)
            session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_TAX").Select()
            session.findById("wnd[0]").SendVKey(0)
            session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_WT").Select()
            tbl_ret = session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_WT/ssubHEADER_SCREEN:SAPLFDCB:0080/subSUB_WT:SAPLFWTD:0120/tblSAPLFWTDWT_DIALOG")
            retenciones = []
            for fila_ret in range(tbl_ret.RowCount):
                try:
                    desc_ret = tbl_ret.GetCell(fila_ret, 0).Text
                except Exception:
                    desc_ret = ""
                retenciones.append(desc_ret)
                if "RETEIVA" in desc_ret.upper():
                    session.findById(f"wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_WT/ssubHEADER_SCREEN:SAPLFDCB:0080/subSUB_WT:SAPLFWTD:0120/tblSAPLFWTDWT_DIALOG/ctxtACWT_ITEM-WT_WITHCD[1,{fila_ret}]").Text = RETEIVA
                elif "ICA" in desc_ret.upper():
                    session.findById(f"wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_WT/ssubHEADER_SCREEN:SAPLFDCB:0080/subSUB_WT:SAPLFWTD:0120/tblSAPLFWTDWT_DIALOG/txtACWT_ITEM-WT_QSSHB[2,{fila_ret}]").Text = BASE
            if not any("RETEIVA" in d.upper() for d in retenciones) or not any("ICA" in d.upper() for d in retenciones):
                logger.warning(f"[{HOJA}] Fila {_ + 1} ({REFERENCIA}): falta RETEIVA o ICA en la pestaña de retenciones {retenciones}; no se ingresó ese valor.")
            session.findById("wnd[0]").SendVKey(0)
            session.findById("wnd[0]").SendVKey(11)
            estado = sap_row_result(session, HOJA, _ + 1, REFERENCIA)
            session.findById("wnd[0]/tbar[0]/btn[3]").Press()
            save_processed_row(REFERENCIA, INDICADOR, ORDEN, RETEIVA, HOJA, estado)
        except Exception as e:
            logger.error(f"[{HOJA}] Ocurrió un error en la fila {_ + 1}, ({REFERENCIA}) | {sap_status(session)}:\n\n {str(e)} \n\n", exc_info=True)
            register_row_result(HOJA, "ERROR")
            save_processed_row(REFERENCIA, INDICADOR, ORDEN, RETEIVA, HOJA, f"ERROR: {e}")
    return ingresar_sociedad

def script_2R(df, session, ingresar_sociedad):
    HOJA = "2R"
    for _, fila in df.iterrows():
        FECHA = fila['FECHA']
        REFERENCIA = fila['REFERENCIA']
        IMPORTE = fila['IMPORTE']
        TEX = fila['TEX']
        INDICADOR = fila['INDICADOR']
        TEXTOREF = fila['TEXTOREF']
        ORDEN = fila['ORDEN']
        RETEIVA = fila['RETEIVA']
        logger.info(f"[{HOJA}] Procesando fila {_ + 1}: {FECHA, REFERENCIA, IMPORTE, TEX, INDICADOR, TEXTOREF, ORDEN, RETEIVA}")
        try:
            session.findById("wnd[0]/tbar[0]/okcd").Text = "/NMIRO"
            session.findById("wnd[0]").SendVKey(0)
            if ingresar_sociedad and _ == 0:
                session.findById("wnd[1]/usr/ctxtBKPF-BUKRS").Text = SAP_COMPANY_CODE
                session.findById("wnd[1]/tbar[0]/btn[0]").Press()
                ingresar_sociedad = False
            session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_TOTAL/ssubHEADER_SCREEN:SAPLFDCB:0010/ctxtINVFO-BLDAT").Text = FECHA
            session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_TOTAL/ssubHEADER_SCREEN:SAPLFDCB:0010/txtINVFO-XBLNR").Text = REFERENCIA
            session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_TOTAL/ssubHEADER_SCREEN:SAPLFDCB:0010/txtINVFO-WRBTR").Text = IMPORTE
            session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_TOTAL/ssubHEADER_SCREEN:SAPLFDCB:0010/chkINVFO-XMWST").Selected = True
            session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_FI/ssubHEADER_SCREEN:SAPLFDCB:0150/txtINVFO-BKTXT").Text = TEX
            session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_TOTAL").Select()
            session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_TOTAL/ssubHEADER_SCREEN:SAPLFDCB:0010/cmbINVFO-MWSKZ").Key = INDICADOR
            session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_TOTAL/ssubHEADER_SCREEN:SAPLFDCB:0010/ctxtINVFO-SGTXT").text = TEXTOREF
            session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/subITEMS:SAPLMR1M:6010/tabsITEMTAB/tabpITEMS_PO/ssubTABS:SAPLMR1M:6020/subREFERENZBELEG:SAPLMR1M:6211/ctxtRM08M-EBELN").Text = ORDEN
            session.findById("wnd[0]").SendVKey(0)
            session.findById("wnd[1]").SendVKey(0)
            session.findById("wnd[0]").SendVKey(12)
            session.findById("wnd[0]").SendVKey(0)
            session.findById("wnd[0]").SendVKey(0)
            session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_TAX").Select()
            session.findById("wnd[0]").SendVKey(0)
            session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_WT").Select()
            tbl_ret = session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_WT/ssubHEADER_SCREEN:SAPLFDCB:0080/subSUB_WT:SAPLFWTD:0120/tblSAPLFWTDWT_DIALOG")
            retenciones = []
            for fila_ret in range(tbl_ret.RowCount):
                try:
                    desc_ret = tbl_ret.GetCell(fila_ret, 0).Text
                except Exception:
                    desc_ret = ""
                retenciones.append(desc_ret)
                if "RETEIVA" in desc_ret.upper():
                    session.findById(f"wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_WT/ssubHEADER_SCREEN:SAPLFDCB:0080/subSUB_WT:SAPLFWTD:0120/tblSAPLFWTDWT_DIALOG/ctxtACWT_ITEM-WT_WITHCD[1,{fila_ret}]").Text = RETEIVA
            if not any("RETEIVA" in d.upper() for d in retenciones):
                logger.warning(f"[{HOJA}] Fila {_ + 1} ({REFERENCIA}): no se encontró RETEIVA en la pestaña de retenciones {retenciones}; no se ingresó RETEIVA.")
            session.findById("wnd[0]").SendVKey(0)
            session.findById("wnd[0]").SendVKey(11)
            estado = sap_row_result(session, HOJA, _ + 1, REFERENCIA)
            session.findById("wnd[0]/tbar[0]/btn[3]").Press()
            save_processed_row(REFERENCIA, INDICADOR, ORDEN, RETEIVA, HOJA, estado)
        except Exception as e:
            logger.error(f"[{HOJA}] Ocurrió un error en la fila {_ + 1}, ({REFERENCIA}) | {sap_status(session)}:\n\n {str(e)} \n\n", exc_info=True)
            register_row_result(HOJA, "ERROR")
            save_processed_row(REFERENCIA, INDICADOR, ORDEN, RETEIVA, HOJA, f"ERROR: {e}")
    return ingresar_sociedad

def script_COMPANY_B(df, session, ingresar_sociedad):
    '''
    Plantilla COMPANY_B (templates/company_b_posting.vbs): MIRO con varias órdenes de compra por factura (columnas ORDEN, DOS, ...),
    sin retenciones por ingresar. En el log de documentos la orden queda como todas las órdenes separadas por espacio, igual
    que 'doc comp' en la hoja CRUCE, para el cruce por documento del cierre de casos.
    '''
    HOJA = "COMPANY_B"
    for _, fila in df.iterrows():
        FECHA = fila['FECHA']
        REFERENCIA = fila['REFERENCIA']
        IMPORTE = fila['IMPORTE']
        TEX = fila['TEX']
        INDICADOR = fila['INDICADOR']
        TEXTOREF = fila['TEXTOREF']
        ORDENES = row_purchase_orders(fila)
        ORDEN = " ".join(ORDENES)
        CONTEXTO = f"[{HOJA}] Fila {_ + 1} ({REFERENCIA})"
        logger.info(f"[{HOJA}] Procesando fila {_ + 1}: {FECHA, REFERENCIA, IMPORTE, TEX, INDICADOR, TEXTOREF} | {len(ORDENES)} orden(es): {ORDEN}")
        try:
            if not ORDENES:
                raise ValueError("la fila no trae órdenes de compra")
            session.findById("wnd[0]/tbar[0]/okcd").Text = "/NMIRO"
            session.findById("wnd[0]").SendVKey(0)
            ingresar_sociedad = enter_company_code(session)
            session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_TOTAL/ssubHEADER_SCREEN:SAPLFDCB:0010/ctxtINVFO-BLDAT").Text = FECHA
            session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_TOTAL/ssubHEADER_SCREEN:SAPLFDCB:0010/txtINVFO-XBLNR").Text = REFERENCIA
            session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_TOTAL/ssubHEADER_SCREEN:SAPLFDCB:0010/txtINVFO-WRBTR").Text = IMPORTE
            session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_TOTAL/ssubHEADER_SCREEN:SAPLFDCB:0010/chkINVFO-XMWST").Selected = True
            session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_FI/ssubHEADER_SCREEN:SAPLFDCB:0150/txtINVFO-BKTXT").Text = TEX
            session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_TOTAL").Select()
            session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_TOTAL/ssubHEADER_SCREEN:SAPLFDCB:0010/cmbINVFO-MWSKZ").Key = INDICADOR
            session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_TOTAL/ssubHEADER_SCREEN:SAPLFDCB:0010/ctxtINVFO-SGTXT").Text = TEXTOREF
            select_purchase_orders_company_b(session, ORDENES, CONTEXTO)
            session.findById("wnd[0]").SendVKey(12)
            session.findById("wnd[0]").SendVKey(0)
            if session.findById("wnd[1]", False) is not None:
                raise unexpected_popup_error(session, "wnd[1]", f"{CONTEXTO} después de adoptar las órdenes")
            session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_TAX").Select()
            session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_WT").Select()
            session.findById("wnd[0]").SendVKey(11)
            estado = sap_row_result(session, HOJA, _ + 1, REFERENCIA)
            session.findById("wnd[0]/tbar[0]/btn[3]").Press()
            save_processed_row(REFERENCIA, INDICADOR, ORDEN, hoja=HOJA, estado=estado)
        except Exception as e:
            logger.error(f"[{HOJA}] Ocurrió un error en la fila {_ + 1}, ({REFERENCIA}) | {sap_status(session)}:\n\n {str(e)} \n\n", exc_info=True)
            register_row_result(HOJA, "ERROR")
            save_processed_row(REFERENCIA, INDICADOR, ORDEN, hoja=HOJA, estado=f"ERROR: {e}")
            close_sap_popups(session)
    return ingresar_sociedad

def script_COMPANY_A(df, session, ingresar_sociedad):
    '''
    Plantilla COMPANY_A (templates/company_a_posting.vbs): MIRO con varias órdenes de compra por factura (columnas ORDEN, DOS, ...) y
    RETEIVA en la segunda fila de la pestaña de retenciones, como 3R. En el log de documentos la orden queda como todas las
    órdenes separadas por espacio, igual que 'doc comp' en la hoja CRUCE, para el cruce por documento del cierre de casos.
    '''
    HOJA = "COMPANY_A"
    for _, fila in df.iterrows():
        FECHA = fila['FECHA']
        REFERENCIA = fila['REFERENCIA']
        IMPORTE = fila['IMPORTE']
        TEX = fila['TEX']
        INDICADOR = fila['INDICADOR']
        TEXTOREF = fila['TEXTOREF']
        RETEIVA = fila['RETEIVA']
        ORDENES = row_purchase_orders(fila)
        ORDEN = " ".join(ORDENES)
        CONTEXTO = f"[{HOJA}] Fila {_ + 1} ({REFERENCIA})"
        logger.info(f"[{HOJA}] Procesando fila {_ + 1}: {FECHA, REFERENCIA, IMPORTE, TEX, INDICADOR, TEXTOREF, RETEIVA} | {len(ORDENES)} orden(es): {ORDEN}")
        try:
            if not ORDENES:
                raise ValueError("la fila no trae órdenes de compra")
            session.findById("wnd[0]/tbar[0]/okcd").Text = "/NMIRO"
            session.findById("wnd[0]").SendVKey(0)
            ingresar_sociedad = enter_company_code(session)
            session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_TOTAL/ssubHEADER_SCREEN:SAPLFDCB:0010/ctxtINVFO-BLDAT").Text = FECHA
            session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_TOTAL/ssubHEADER_SCREEN:SAPLFDCB:0010/txtINVFO-XBLNR").Text = REFERENCIA
            session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_TOTAL/ssubHEADER_SCREEN:SAPLFDCB:0010/txtINVFO-WRBTR").Text = IMPORTE
            session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_TOTAL/ssubHEADER_SCREEN:SAPLFDCB:0010/chkINVFO-XMWST").Selected = True
            session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_FI/ssubHEADER_SCREEN:SAPLFDCB:0150/txtINVFO-BKTXT").Text = TEX
            session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_TOTAL").Select()
            session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_TOTAL/ssubHEADER_SCREEN:SAPLFDCB:0010/cmbINVFO-MWSKZ").Key = INDICADOR
            session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_TOTAL/ssubHEADER_SCREEN:SAPLFDCB:0010/ctxtINVFO-SGTXT").Text = TEXTOREF
            select_purchase_orders_company_a(session, ORDENES, CONTEXTO)
            session.findById("wnd[0]").SendVKey(12)
            session.findById("wnd[0]").SendVKey(0)
            press_recorded_popup_key(session, "wnd[1]", f"{CONTEXTO} después de adoptar las órdenes")
            session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_TAX").Select()
            session.findById("wnd[0]").SendVKey(0)
            session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_WT").Select()
            session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_WT/ssubHEADER_SCREEN:SAPLFDCB:0080/subSUB_WT:SAPLFWTD:0120/tblSAPLFWTDWT_DIALOG/ctxtACWT_ITEM-WT_WITHCD[1,1]").Text = RETEIVA
            session.findById("wnd[0]").SendVKey(0)
            session.findById("wnd[0]").SendVKey(11)
            estado = sap_row_result(session, HOJA, _ + 1, REFERENCIA)
            session.findById("wnd[0]/tbar[0]/btn[3]").Press()
            save_processed_row(REFERENCIA, INDICADOR, ORDEN, RETEIVA, HOJA, estado)
        except Exception as e:
            logger.error(f"[{HOJA}] Ocurrió un error en la fila {_ + 1}, ({REFERENCIA}) | {sap_status(session)}:\n\n {str(e)} \n\n", exc_info=True)
            register_row_result(HOJA, "ERROR")
            save_processed_row(REFERENCIA, INDICADOR, ORDEN, RETEIVA, HOJA, f"ERROR: {e}")
            close_sap_popups(session)
    return ingresar_sociedad

def archive_processed_log(log_path=None, history_path=None):
    """Mueve un log de documentos procesados a su histórico (por defecto el de la causación en SAP)."""
    from datetime import datetime
    log_path = Path(log_path or LOGS_FILE_PATH)
    history_path = history_path or HISTORY_FOLDER_PATH
    try:
        os.makedirs(history_path, exist_ok=True)
        if os.path.isfile(log_path):
            stamp = datetime.fromtimestamp(os.path.getmtime(log_path)).strftime("%Y_%m_%d_%H_%M_%S")
            destination = os.path.join(history_path, f"log_documentos_procesados_{stamp}.xlsx")
            os.replace(log_path, destination)
            logger.info(f"Log de documentos anterior archivado en: {destination}")
        else:
            logger.info(f"No había log de documentos procesados anterior para archivar ({log_path.parent.name}).")
    except Exception as e:
        logger.warning(f"No se pudo archivar el log de documentos procesados ({log_path.parent.name}): {e}")

@log_step("Causación en SAP (MIRO)")
def run_scripts(report_path):
    '''
    Ejecuta las plantillas de causación en SAP. Retorna True solo si recorrió todas las plantillas y ninguna fila quedó con error.
    '''
    import pandas as pd
    scripts = {
        "3R": script_3R,
        "RSTC": script_RSTC,
        "RSTS": script_RSTS,
        "GC": script_GC,
        "GCA": script_GCA,
        "2RA": script_2RA,
        "2R": script_2R,
        "COMPANY_B": script_COMPANY_B,
        "COMPANY_A": script_COMPANY_A,
    }
    session = None
    completed = False
    row_results.clear()
    try:
        logger.info("Iniciando ejecución de scripts de causaciones...")
        archive_processed_log()
        df_tipos = pd.read_excel(report_path, sheet_name="CRUCE", usecols=['formula tipo'])
        tipos = (df_tipos['formula tipo'].dropna().astype(str).str.strip().str.upper().unique())
        logger.info(f"CRUCE: {len(df_tipos)} registro(s) | plantillas a procesar: {list(tipos)}")
        if len(tipos) == 0:
            logger.warning("La hoja CRUCE no tiene registros para causar.")
        session = stablish_sap_connection()
        session.findById("wnd[0]").Maximize()
        session.findById("wnd[0]/usr/txtRSYST-BNAME").Text = config['SAP']['USER']
        session.findById("wnd[0]/usr/pwdRSYST-BCODE").Text = config['SAP']['PASSWORD']
        session.findById("wnd[0]").SendVKey(0)
        verify_sap_login(session)
        ingresar_sociedad = True
        for libro in tipos:
            script = scripts.get(libro)
            if script is None:
                logger.warning(f"El tipo '{libro}' no tiene script de causación asociado; se omite.")
                continue
            df = pd.read_excel(report_path, sheet_name=f"plantilla script {libro}", dtype=str)
            sin_fecha = int(df['FECHA'].isna().sum())
            if sin_fecha:
                logger.warning(f"[{libro}] {sin_fecha} fila(s) sin FECHA se descartan y no se causarán.")
            df = df[df['FECHA'].notna()]
            df = df.fillna("")
            logger.info(f"[{libro}] Registros a procesar: {len(df)}")
            session.findById("wnd[0]").Maximize()
            ingresar_sociedad = script(df, session, ingresar_sociedad)
            logger.info(f"[{libro}] Resultado: {row_results.get(libro, {'OK': 0, 'ADVERTENCIA': 0, 'ERROR': 0})}")
        completed = True
    except Exception as e:
        logger.error(f"Ocurrió un error al ejecutar los scripts de causaciones:\n\n {str(e)} \n\n", exc_info=True)
        if session is not None:
            logger.error(f"Estado de SAP al fallar: {sap_status(session)}")
    finally:
        if session is not None:
            try:
                session.findById("wnd[0]/tbar[0]/okcd").Text = "/nex"
                session.findById("wnd[0]").sendVKey(0)
                logger.info("Sesión de SAP cerrada.")
            except Exception as e:
                logger.warning(f"No fue posible cerrar la sesión de SAP: {e}")
    total_errors = sum(result["ERROR"] for result in row_results.values())
    logger.info(f"Total causación: {sum(sum(result.values()) for result in row_results.values())} fila(s) | por plantilla: {row_results}")
    if total_errors:
        logger.error(f"{total_errors} fila(s) quedaron con error en SAP; revisar {LOGS_FILE_PATH.name}.")
    return completed and total_errors == 0

def append_log_rows(log_path, new_rows):
    '''
    Agrega filas (DataFrame) a un log de documentos procesados en una sola escritura (con cientos de casos, escribir el
    Excel de la red una vez por caso tomaba minutos). Si el log existente no se puede leer lo conserva aparte y crea uno
    nuevo; si falla la escritura deja las filas en un CSV de respaldo local.
    '''
    import pandas as pd
    from datetime import datetime
    if new_rows is None or new_rows.empty:
        return True
    try:
        if os.path.exists(log_path):
            try:
                df_existente = pd.read_excel(log_path, dtype=str)
                df_actualizado = pd.concat([df_existente, new_rows], ignore_index=True)
            except Exception as e_lectura:
                backup_path = log_path.with_name(f"{log_path.stem}_ilegible_{datetime.now().strftime('%Y_%m_%d_%H_%M_%S')}.xlsx")
                os.replace(log_path, backup_path)
                logger.error(f"No se pudo leer el log '{log_path.name}' ({e_lectura}); se conserva como '{backup_path.name}' y se crea uno nuevo con estas filas.")
                df_actualizado = new_rows
        else:
            df_actualizado = new_rows
        os.makedirs(log_path.parent, exist_ok=True)
        df_actualizado.to_excel(log_path, index=False)
        logger.info(f"Registros guardados en {log_path.parent.name}/{log_path.name}: {len(new_rows)}")
        return True
    except Exception as e:
        logger.error(f"Ocurrió un error al guardar {len(new_rows)} registro(s) en '{log_path}':\n\n {str(e)} \n\n", exc_info=True)
        try:
            backup_csv = BROWSER_DATA_PATH.parent / "logs_respaldo" / LOGGER_NAME / f"{log_path.parent.name}_{log_path.stem}_respaldo_{datetime.now().strftime('%Y_%m_%d')}.csv"
            backup_csv.parent.mkdir(parents=True, exist_ok=True)
            new_rows.to_csv(backup_csv, mode="a", header=not backup_csv.exists(), index=False, sep=";", encoding="utf-8-sig")
            logger.warning(f"Los registros se guardaron en el respaldo local: {backup_csv}")
        except Exception as e_respaldo:
            logger.error(f"Tampoco se pudieron guardar los registros en el respaldo local: {e_respaldo}")
        return False

def normalize_log_value(valor, default="N/A"):
    """Convierte None, NaN o strings vacíos en un valor por defecto seguro."""
    import pandas as pd
    if valor is None:
        return default
    if isinstance(valor, float) and pd.isna(valor):
        return default
    if isinstance(valor, str) and valor.strip() == "":
        return default
    return valor

def save_passed_rows(registros):
    '''
    Log del paso "Pasar casos a causación" (mismas columnas del antiguo bot de cambiar estado): una fila por cada (numero, estado).
    '''
    import pandas as pd
    from datetime import datetime
    timestamp = datetime.now().strftime("%d/%m/%Y %I:%M %p")
    return append_log_rows(PASAR_LOGS_FILE_PATH, pd.DataFrame({
        'Fecha y hora': [timestamp] * len(registros),
        'Numero': [normalize_log_value(numero) for numero, _ in registros],
        'Estado': [normalize_log_value(estado, "Sin estado") for _, estado in registros]
    }))

def save_closed_rows(registros):
    '''
    Log del paso "Cierre de casos en el sistema de casos": una fila por cada (referencia, caso, documento, fecha contabilización, estado).
    Son las columnas del antiguo bot de cierre más "Caso" (número del caso en el sistema de casos; vacío si no se encontró ninguno).
    Las filas también quedan en closed_rows_detail para el Excel que se adjunta al correo.
    '''
    import pandas as pd
    from datetime import datetime
    timestamp = datetime.now().strftime("%d/%m/%Y %I:%M %p")
    filas = pd.DataFrame({
        'Fecha y hora causación': [timestamp] * len(registros),
        'Referencia': [normalize_log_value(referencia) for referencia, _, _, _, _ in registros],
        'Caso': [normalize_log_value(caso, "") for _, caso, _, _, _ in registros],
        'Documento': [normalize_log_value(documento) for _, _, documento, _, _ in registros],
        'Fecha contabilización': [normalize_log_value(fecha) for _, _, _, fecha, _ in registros],
        'Estado': [normalize_log_value(estado, "Sin estado") for _, _, _, _, estado in registros]
    })
    closed_rows_detail.extend(filas.to_dict("records"))
    return append_log_rows(CIERRE_LOGS_FILE_PATH, filas)

def get_passed_today():
    """Casos ya pasados a causación HOY (log actual + histórico del día), para reanudar sin repetirlos."""
    import pandas as pd
    from datetime import datetime
    hoy = datetime.now()
    procesados = set()
    archivos = [PASAR_LOGS_FILE_PATH] + sorted(PASAR_HISTORY_FOLDER_PATH.glob(f"log_documentos_procesados_{hoy.strftime('%Y_%m_%d')}_*.xlsx"))
    for archivo in archivos:
        if not os.path.isfile(archivo):
            continue
        try:
            df = pd.read_excel(archivo, dtype=str)
            df = df[df['Estado'].str.strip().eq("Fila procesada exitosamente.") & df['Fecha y hora'].str.startswith(hoy.strftime("%d/%m/%Y"), na=False)]
            procesados.update(pd.to_numeric(df['Numero'], errors="coerce").dropna().astype(int).tolist())
        except Exception as e:
            logger.warning(f"No se pudo leer el log de casos pasados '{Path(archivo).name}' para la reanudación: {e}")
    return procesados

def get_closed_today():
    """Filas (referencia, documento) del FB03 ya cerradas HOY (log actual + histórico del día), para reanudar sin repetirlas."""
    import pandas as pd
    from datetime import datetime
    hoy = datetime.now()
    procesados = set()
    archivos = [CIERRE_LOGS_FILE_PATH] + sorted(CIERRE_HISTORY_FOLDER_PATH.glob(f"log_documentos_procesados_{hoy.strftime('%Y_%m_%d')}_*.xlsx"))
    for archivo in archivos:
        if not os.path.isfile(archivo):
            continue
        try:
            df = pd.read_excel(archivo, dtype=str)
            df = df[df['Estado'].str.strip().eq("Procesado exitosamente") & df['Fecha y hora causación'].str.startswith(hoy.strftime("%d/%m/%Y"), na=False)]
            procesados.update(zip(df['Referencia'].str.strip(), df['Documento'].str.strip()))
        except Exception as e:
            logger.warning(f"No se pudo leer el log de cierres '{Path(archivo).name}' para la reanudación: {e}")
    return procesados

def set_summary(step, **values):
    '''
    Guarda el resumen de un paso del sistema de casos ("pasar" o "cerrar") para el cuerpo del correo.
    '''
    case_summary[step] = values

def not_executed(step_name, summary_key, reason):
    '''
    Paso del sistema de casos activo que no se pudo ejecutar: queda como NO EJECUTADO en el log, en el resumen y en el correo.
    '''
    skip_step(step_name, reason, is_error=True)
    set_summary(summary_key, estado="NO EJECUTADO", mensaje=f"No se ejecutó: {reason}.")

def omitted(step_name, summary_key, reason):
    '''
    Paso del sistema de casos desactivado en esta ejecución: queda como OMITIDO en el log, en el resumen y en el correo.
    '''
    skip_step(step_name, reason)
    set_summary(summary_key, estado="OMITIDO", mensaje=f"No se incluyó en esta ejecución ({reason}).")

def miro_caused_count():
    '''
    Filas que la causación en SAP de ESTA ejecución dejó contabilizadas o sin confirmación (OK + ADVERTENCIA).
    '''
    return sum(result["OK"] + result["ADVERTENCIA"] for result in row_results.values())

def get_cruce_cases(report_path):
    '''
    Números de caso de la hoja CRUCE de Resultado.xlsx (sin vacíos ni repetidos, en el mismo orden).
    '''
    import pandas as pd
    logger.info(f"Obteniendo los casos de la hoja CRUCE de {Path(report_path).name}...")
    df = pd.read_excel(report_path, sheet_name="CRUCE")
    df_limpio = df.dropna(subset=['Numero'])
    if len(df_limpio) < len(df):
        logger.warning(f"Se descartaron {len(df) - len(df_limpio)} filas sin número.")
    registros = df_limpio['Numero'].astype(int).tolist()
    unicos = list(dict.fromkeys(registros))
    if len(unicos) < len(registros):
        logger.warning(f"La hoja CRUCE tiene {len(registros) - len(unicos)} caso(s) repetido(s); cada caso se pasa una sola vez.")
    logger.info(f"Registros leídos de CRUCE: {len(df)} | casos a procesar: {len(unicos)}")
    return unicos

def fb03_date():
    """Fecha de registro para el FB03 en formato SAP (dd.mm.aaaa): FECHA_FB03 (dd/mm/aaaa, --fecha) o la de hoy, como el bot de cierre."""
    from datetime import datetime
    date = datetime.strptime(FECHA_FB03, "%d/%m/%Y") if FECHA_FB03 else datetime.now()
    return date.strftime("%d.%m.%Y")

def get_fb03_data():
    '''
    Lee el informe FB03 de la carpeta FB03_INPUT_PATH con las mismas columnas que usaba el bot de cierre
    (documento = columna 1, referencia = columna 2, fecha de contabilización = columna 7) y, para el cruce por documento,
    el documento de la causación en SAP que viene en la clave de referencia (columna 3 = documento + ejercicio de la columna 4).
    Descarta los documentos anulados (columna "Anulado" marcada o "Anulado con" con un documento): no se cierra ningún
    caso con ellos.
    '''
    import pandas as pd
    files = sorted((f for f in os.listdir(FB03_INPUT_PATH) if f.lower().endswith(".xlsx") and not f.startswith("~$")),
                   key=lambda f: os.path.getmtime(os.path.join(FB03_INPUT_PATH, f)), reverse=True) if os.path.isdir(FB03_INPUT_PATH) else []
    if not files:
        raise FileNotFoundError(f"No se encontró ningún informe FB03 en la carpeta: {FB03_INPUT_PATH}")
    if len(files) > 1:
        logger.warning(f"Hay {len(files)} informes en la carpeta del FB03 {files}; se usará el más reciente '{files[0]}'.")
    logger.info(f"Obteniendo información del archivo {files[0]}...")
    df = pd.read_excel(os.path.join(FB03_INPUT_PATH, files[0]), dtype=str)
    col_referencia, col_documento, col_fecha, col_clave, col_ejercicio = 2, 1, 7, 3, 4
    total = len(df)
    df = df.dropna(subset=[df.columns[col_referencia], df.columns[col_documento]])
    if len(df) < total:
        logger.warning(f"Se descartaron {total - len(df)} filas sin referencia o documento.")
    columnas_anulacion = [columna for columna in df.columns if str(columna).strip().lower() in ("anulado", "anulado con")]
    if columnas_anulacion:
        anulados = df[columnas_anulacion].fillna("").apply(lambda columna: columna.str.strip() != "").any(axis=1)
        if anulados.any():
            logger.warning(f"Se descartan {int(anulados.sum())} documento(s) anulado(s) del FB03; no se cierra ningún caso con ellos: "
                           f"{[f'{r.strip()} ({d.strip()})' for r, d in zip(df.loc[anulados].iloc[:, col_referencia], df.loc[anulados].iloc[:, col_documento])]}")
            df = df[~anulados]
    else:
        logger.warning("El FB03 no trae las columnas 'Anulado' / 'Anulado con'; no se pueden descartar documentos anulados.")
    fechas = pd.to_datetime(df.iloc[:, col_fecha], errors="coerce")
    if fechas.isna().any():
        logger.warning(f"{fechas.isna().sum()} filas tienen fecha vacía o inválida; se registrarán como N/A.")
    logger.info(f"Registros leídos: {total} | registros a procesar: {len(df)}")
    def documento_causacion(clave, ejercicio):
        clave, ejercicio = str(clave if pd.notna(clave) else "").strip(), str(ejercicio if pd.notna(ejercicio) else "").strip()
        return clave[:-len(ejercicio)] if ejercicio and clave.endswith(ejercicio) and len(clave) > len(ejercicio) else ""
    return [
        {"referencia": r.strip(), "documento": d.strip(), "fecha": f.strftime("%Y/%m/%d") if pd.notna(f) else "N/A", "doc_causacion": documento_causacion(c, e)}
        for r, d, f, c, e in zip(df.iloc[:, col_referencia], df.iloc[:, col_documento], fechas, df.iloc[:, col_clave], df.iloc[:, col_ejercicio])
    ]

@log_step("Descarga informe SAP (FB03)")
def download_FB03(date):
    '''
    Descarga el FB03 de los documentos RE que registró el usuario del bot en la fecha indicada (dd.mm.aaaa), igual
    que el bot de cierre (el ejercicio ahora sale de la fecha en vez de estar fijo en 2026).
    Retorna True si guardó el informe, "SIN_DOCUMENTOS" si SAP no encontró documentos (no hay grilla que exportar)
    o False si falló.
    '''
    import win32con, win32gui
    from datetime import datetime
    timestamp = datetime.now().strftime("%d_%m_%Y_%H_%M_%S")
    session = None
    try:
        logger.info("Iniciando descarga del informe de la transacción FB03")
        clean_folder(FB03_INPUT_PATH)
        session = stablish_sap_connection()
        logger.info("Iniciando sesión en SAP...")
        session.findById("wnd[0]").Maximize()
        session.findById("wnd[0]/usr/txtRSYST-BNAME").Text = get_credential('SAP', 'USER')
        session.findById("wnd[0]/usr/pwdRSYST-BCODE").Text = get_credential('SAP', 'PASSWORD')
        session.findById("wnd[0]").SendVKey(0)
        verify_sap_login(session)
        ejercicio = date[-4:]
        logger.info(f"Obteniendo informe FB03 | sociedad {SAP_COMPANY_CODE} | ejercicio {ejercicio} | clase RE | fecha de registro {date} | usuario del bot...")
        session.findById("wnd[0]/tbar[0]/okcd").Text = "/nFB03"
        session.findById("wnd[0]").SendVKey(0)
        session.findById("wnd[0]/tbar[1]/btn[20]").Press()
        session.findById("wnd[0]/usr/ctxtBR_BUKRS-LOW").Text = SAP_COMPANY_CODE
        session.findById("wnd[0]/usr/txtBR_GJAHR-LOW").Text = ejercicio
        session.findById("wnd[0]/usr/ctxtBR_BLART-LOW").Text = "RE"
        session.findById("wnd[0]/usr/ctxtBR_CPUDT-LOW").Text = date
        session.findById("wnd[0]/usr/ctxtBR_CPUDT-HIGH").Text = date
        session.findById("wnd[0]/tbar[1]/btn[16]").Press()
        session.findById("wnd[0]/usr/ssub%_SUBSCREEN_%_SUB%_CONTAINER:SAPLSSEL:2001/ssubSUBSCREEN_CONTAINER2:SAPLSSEL:2000/ssubSUBSCREEN_CONTAINER:SAPLSSEL:1106/txt%%DYN005-LOW").Text = get_credential('SAP', 'USER')
        session.findById("wnd[0]/usr/ssub%_SUBSCREEN_%_SUB%_CONTAINER:SAPLSSEL:2001/ssubSUBSCREEN_CONTAINER2:SAPLSSEL:2000/ssubSUBSCREEN_CONTAINER:SAPLSSEL:1106/txt%%DYN005-LOW").SetFocus()
        session.findById("wnd[0]/tbar[1]/btn[8]").Press()
        logger.info(f"FB03 ejecutada | {sap_status(session)}")
        grid = session.findById("wnd[0]/usr/cntlGRID1/shellcont/shell/shellcont[1]/shell", False)
        if grid is None:
            logger.warning(f"El FB03 no trajo documentos para la fecha {date} (no hay lista para exportar) | {sap_status(session)}")
            return "SIN_DOCUMENTOS"
        logger.info("Iniciando exportación del informe...")
        grid.ContextMenu()
        grid.SelectContextMenuItem("&XXL")
        session.findById("wnd[1]/usr/ssubSUB_CONFIGURATION:SAPLSALV_GUI_CUL_EXPORT_AS:0512/txtGS_EXPORT-FILE_NAME").Text = f"Informe FB03 {timestamp}"
        session.findById("wnd[1]/tbar[0]/btn[20]").Press()
        session.findById("wnd[1]/usr/ctxtDY_PATH").Text = str(FB03_INPUT_PATH)
        session.findById("wnd[1]/tbar[0]/btn[11]").Press()
        final_path = os.path.join(FB03_INPUT_PATH, f"Informe FB03 {timestamp}.xlsx")
        window_name, _ = os.path.splitext(final_path)
        found = wait_for_window(os.path.basename(window_name)+".xlsx", timeout=SAP_EXPORT_WINDOW_TIMEOUT)
        if found:
            handler, _ = found
            try:
                win32gui.PostMessage(handler, win32con.WM_CLOSE, 0, 0)
                logger.info("Informe cerrado exitosamente.")
            except Exception as e:
                logger.error(f"Ocurrió un error al cerrar el informe descargado:\n\n {str(e)} \n\n", exc_info=True)
        else:
            logger.warning(f"No apareció la ventana de Excel del informe en {SAP_EXPORT_WINDOW_TIMEOUT}s; se continúa si el archivo existe.")
        if not os.path.isfile(final_path):
            raise FileNotFoundError(f"SAP no generó el archivo esperado: {final_path}")
        logger.info(f"Informe FB03 guardado: {final_path} ({os.path.getsize(final_path) / 1024:.0f} KB)")
        return True
    except Exception as e:
        logger.error(f"Ocurrió un error al descargar el informe de SAP:\n\n {str(e)} \n\n", exc_info=True)
        if session is not None:
            logger.error(f"Estado de SAP al fallar: {sap_status(session)}")
        return False
    finally:
        if session is not None:
            try:
                session.findById("wnd[0]/tbar[0]/okcd").Text = "/nex"
                session.findById("wnd[0]").sendVKey(0)
                logger.info("Sesión de SAP cerrada.")
            except Exception as e:
                logger.warning(f"No fue posible cerrar la sesión de SAP: {e}")

@log_step("Inicio de sesión en el sistema de casos")
def open_case_session():
    '''
    Abre Chrome solo para iniciar sesión en el sistema de casos (usuario, contraseña y CAPTCHA), copia las cookies a una sesión HTTP y
    cierra el navegador: los pasos siguientes se hacen con peticiones directas. Retorna la sesión o None si falló.
    '''
    URL = f"{CASE_BASE_URL}/account/index"

    USER_INPUT = '//*[@id="usuario"]'
    PASSWORD_INPUT = '//*[@id="clave"]'
    CAPTCHA_IFRAME = '//*[@id="contenedorCaptcha"]/div/div/div/iframe'
    LOGIN_BUTTON = '//*[@id="btnIngresar"]'

    profile = BROWSER_DATA_PATH / "perfil"

    driver = None
    try:
        if LOGIN_WITHOUT_DRIVER:
            try:
                driver = login_without_driver(
                    URL, profile, USER_INPUT, PASSWORD_INPUT, CAPTCHA_IFRAME, LOGIN_BUTTON,
                    get_credential('CASE', 'USER'), get_credential('CASE', 'PASSWORD')
                )
            except TimeoutError:
                raise
            except Exception as e:
                logger.warning(f"No fue posible iniciar sesión sin driver, se usa el flujo con driver: {str(e).strip().splitlines()[0] if str(e).strip() else type(e).__name__}")
                _kill_profile_orphans(profile)
                driver = None
        if driver is None:
            driver = open_driver(URL)
            if driver is None:
                raise RuntimeError("No fue posible abrir el navegador paral sistema de casos.")
            logger.info("Ingresando credenciales del sistema de casos y resolviendo CAPTCHA...")
            _fill_login_field(driver, ElementLocator("xpath", USER_INPUT), get_credential('CASE', 'USER'))
            _fill_login_field(driver, ElementLocator("xpath", PASSWORD_INPUT), get_credential('CASE', 'PASSWORD'))
            solve_captcha(driver, ElementLocator("xpath", CAPTCHA_IFRAME))
            interact_with_element(driver, ElementLocator('xpath', LOGIN_BUTTON), InteractionOptions(click=True))
        wait_for_login(driver)
        session = build_http_session(driver)
        logger.info("Inicio de sesión completo; se cierra el navegador y los pasos siguientes se hacen por HTTP.")
        return session
    except Exception as e:
        logger.error(f"Ocurrió un error al iniciar sesión en el sistema de casos: {str(e) or type(e).__name__}", exc_info=True)
        capture_browser_state(driver, "open_case_session")
        return None
    finally:
        close_driver(driver)

def case_session_alive(session):
    '''
    True si la sesión HTTP del sistema de casos sigue autenticada (la bandeja responde JSON). Se usa para reutilizar la sesión de la
    descarga del informe y no resolver otro CAPTCHA si no hace falta.
    '''
    try:
        data = case_post(session, CASE_INBOX_ENDPOINT, {
            "id": CASE_PROCESO_CAUSACIONES_ID, "filtroMasivoCampo": "", "filtroMasivoValores": "[]",
            "take": 1, "skip": 0, "page": 1, "pageSize": 1,
        })
        return isinstance(data, dict) and "total" in data
    except Exception as e:
        logger.info(f"La sesión del sistema de casos anterior ya no es válida ({str(e).strip().splitlines()[0] if str(e).strip() else type(e).__name__}).")
        return False

def get_case_session():
    '''
    Sesión HTTP del sistema de casos para pasar y cerrar casos: reutiliza la de la descarga del informe si sigue activa; si no,
    inicia sesión de nuevo (navegador + CAPTCHA). Retorna la sesión o None si no se pudo iniciar sesión.
    '''
    global case_http_session
    if case_http_session is not None and case_session_alive(case_http_session):
        logger.info("Se reutiliza la sesión del sistema de casos abierta en esta ejecución (sin nuevo CAPTCHA).")
        return case_http_session
    case_http_session = open_case_session()
    return case_http_session

def case_post(session, endpoint, data):
    '''
    Hace un POST de formulario al sistema de casos y devuelve la respuesta decodificada del JSON. Si el sistema de casos responde HTML (p. ej. la
    página de inicio de sesión porque la sesión venció) lanza un error claro.
    '''
    response = session.post(f"{CASE_BASE_URL}{endpoint}", data=data, timeout=HTTP_TIMEOUT)
    response.raise_for_status()
    try:
        return response.json()
    except ValueError:
        raise RuntimeError(f"El sistema de casos no respondió JSON en {endpoint} (¿sesión vencida o cambió el endpoint?): {response.text[:200]!r}")

def get_bandeja(session):
    '''
    Descarga todos los casos de la bandeja del proceso CAUSACIONES directamente del servidor (la misma consulta que llena
    la grilla, sin depender de lo que la pantalla alcance a mostrar), página por página hasta completar el total.
    El sistema de casos pagina con "skip" (desde qué fila) y "pageSize" (cuántas filas); ignora "page" y "take". El salto de cada
    página se calcula con las filas realmente recibidas, por si el sistema de casos devuelve menos de las pedidas.
    Retorna {número de caso: datos del caso}, donde vienen el GUID interno (IDG), la Actividad y la factura (C3).
    Ojo: el IDG cambia cada vez que el caso pasa de actividad, por eso se consulta de nuevo antes de cada paso.
    '''
    casos = {}
    recibidas = 0
    total = 0
    while True:
        data = case_post(session, CASE_INBOX_ENDPOINT, {
            "id": CASE_PROCESO_CAUSACIONES_ID, "filtroMasivoCampo": "", "filtroMasivoValores": "[]",
            "take": CASE_PAGINA, "skip": recibidas, "page": recibidas // CASE_PAGINA + 1, "pageSize": CASE_PAGINA,
        })
        if not isinstance(data, dict):
            raise RuntimeError(f"Respuesta inesperada al consultar la bandeja: {str(data)[:200]!r}")
        filas = data.get("data") or []
        total = int(data.get("total") or 0)
        recibidas += len(filas)
        for fila in filas:
            casos[int(fila["ID"])] = fila
        if not filas or recibidas >= total:
            break
    if len(casos) < total:
        raise RuntimeError(f"La bandeja reporta {total} casos pero solo se descargaron {len(casos)}; se detiene para no marcar casos como no encontrados por error.")
    return casos

def parse_procesados(mensaje):
    '''
    Interpreta la respuesta de las acciones masivas del sistema de casos ("Procesado 3 de 3" / "Procesado: 3 de 3").
    Retorna (procesados, total) o None si el mensaje no tiene ese formato.
    '''
    import re
    match = re.search(r"Procesado:?\s*(\d+)\s*de\s*(\d+)", str(mensaje), re.IGNORECASE)
    return (int(match.group(1)), int(match.group(2))) if match else None

def move_batch_to_causaciones(session, casos):
    '''
    Pasa un lote de casos a causación con las mismas dos peticiones que hace la ventana "Adjuntar documentos y/o acciones
    masivas" con "Solo los casos seleccionados" (los GUID de todos los casos van en una sola petición, separados por comas):
        1. Actualizar formulario: "Usuario causación" = usuario configurado (CASE_ASSIGNEE)
        2. Decisión masiva: "¿Es causación?" = Sí
    Si el paso 1 no procesa todo el lote no se envía la decisión, para no pasar casos sin el responsable correcto.
    Retorna None si ambas peticiones procesaron todo el lote, o el motivo del fallo.
    '''
    import json
    ids = ",".join(caso["IDG"] for caso in casos)
    formulario = json.dumps([{"ID": CASE_CAMPO_USUARIO_CAUSACION_ID, "Valor": CASE_USUARIO_CAUSACION}], separators=(",", ":"))
    mensaje = case_post(session, CASE_FORM_MASIVO_ENDPOINT, {"ids": ids, "ida": "", "d": formulario, "masivo": "true"})
    logger.info(f"Asignación de responsable {CASE_USUARIO_CAUSACION} ({len(casos)} caso(s)): {mensaje}")
    if parse_procesados(mensaje) != (len(casos), len(casos)):
        return f"El sistema de casos no asignó el responsable a todo el lote; no se envió la decisión: {mensaje}"
    ruta = json.dumps([{"IDAct": CASE_DECISION_ES_CAUSACION_ID, "Decision": 1}], separators=(",", ":"))
    mensaje = case_post(session, CASE_DECISION_MASIVA_ENDPOINT, {"id": ids, "ruta": ruta})
    logger.info(f"Decisión '¿Es causación? Sí' ({len(casos)} caso(s)): {mensaje}")
    if parse_procesados(mensaje) != (len(casos), len(casos)):
        return f"El sistema de casos no aplicó la decisión a todo el lote: {mensaje}"
    return None

@log_step("Pasar casos a causación")
def change_case_state(session, report_path):
    '''
    Pasa a causación los casos de la hoja CRUCE por HTTP, en lotes de CASE_LOTE (dos peticiones por lote). Al final se
    vuelve a consultar la bandeja para registrar caso por caso si salió de Reparto.
    Con SIMULAR = True solo muestra qué casos enviaría, sin cambiar nada en el sistema de casos.
    Deja el resumen del paso en el sistema de casos_summary["pasar"] para el correo.
    '''
    registros = []
    resumen = {"estado": "ERROR", "simulado": SIMULAR, "total": 0, "ya_procesados": 0, "procesados": 0, "no_encontrados": 0, "errores": 0, "detalle": [], "mensaje": ""}
    try:
        logger.info("Iniciando paso de casos a causación en el sistema de casos...")
        data = get_cruce_cases(report_path)
        resumen["total"] = len(data)
        if not data:
            logger.warning("La hoja CRUCE no tiene casos para pasar a causación.")
            resumen["estado"] = "OK"
            return True
        sin_causar = get_cases_not_posted(report_path)
        if sin_causar:
            data = [numero for numero in data if numero not in sin_causar]
            resumen["sin_causar"] = len(sin_causar)
            for numero, estado in sin_causar.items():
                logger.warning(f"Caso {numero} NO se pasa a causación: no quedó contabilizado en SAP ({estado}).")
                registros.append((numero, f"Novedad; no se pasa a causación: no quedó contabilizado en SAP ({estado})."))
                resumen["detalle"].append((f"Caso {numero}", "", f"Novedad: no contabilizado en SAP ({estado})"))
            logger.info(f"{len(sin_causar)} caso(s) de CRUCE no quedaron contabilizados en SAP y no se pasan a causación; quedan {len(data)}.")
        procesados_hoy = get_passed_today()
        omitidos = [numero for numero in data if numero in procesados_hoy]
        if omitidos:
            data = [numero for numero in data if numero not in procesados_hoy]
            resumen["ya_procesados"] = len(omitidos)
            logger.info(f"Reanudación: se omiten {len(omitidos)} caso(s) ya pasados a causación hoy; quedan {len(data)} por procesar.")
        if not data:
            logger.info("Todos los casos de CRUCE ya fueron pasados a causación hoy; no hay nada pendiente.")
            resumen["estado"] = "OK"
            return True
        if not SIMULAR:
            archive_processed_log(PASAR_LOGS_FILE_PATH, PASAR_HISTORY_FOLDER_PATH)

        bandeja = get_bandeja(session)
        en_origen = sum(caso.get("Actividad") == CASE_ACTIVIDAD_ORIGEN for caso in bandeja.values())
        logger.info(f"Bandeja consultada: {len(bandeja)} caso(s), {en_origen} en {CASE_ACTIVIDAD_ORIGEN}.")
        resultados = {"PROCESADO": 0, "NO ENCONTRADO": 0, "ERROR": 0}
        pendientes = []
        for numero in data:
            caso = bandeja.get(numero)
            if caso is None or caso.get("Actividad") != CASE_ACTIVIDAD_ORIGEN:
                detalle = "no está en la bandeja" if caso is None else f"está en la actividad '{caso.get('Actividad')}'"
                logger.warning(f"Caso {numero} NO ENCONTRADO en {CASE_ACTIVIDAD_ORIGEN} ({detalle}).")
                resultados["NO ENCONTRADO"] += 1
                registros.append((numero, f"Error; número no encontrado en {CASE_ACTIVIDAD_ORIGEN} ({detalle})."))
                if caso is None or caso.get("Actividad") != CASE_ACTIVIDAD_CAUSACIONES:   # si ya está en Causaciones no es novedad: no va a la tabla del correo
                    resumen["detalle"].append((f"Caso {numero}", "", f"No encontrado en {CASE_ACTIVIDAD_ORIGEN}: {detalle}"))
                else:
                    resumen["en_causaciones"] = resumen.get("en_causaciones", 0) + 1
                continue
            pendientes.append(caso)
        lotes = [pendientes[i:i + CASE_LOTE] for i in range(0, len(pendientes), CASE_LOTE)]
        logger.info(f"Casos a pasar a causación: {len(pendientes)} en {len(lotes)} lote(s) de hasta {CASE_LOTE}.")

        if SIMULAR:
            for n, lote in enumerate(lotes, 1):
                logger.info(f"[SIMULACIÓN] Lote {n} de {len(lotes)}: casos {[caso['ID'] for caso in lote]} (no se envía nada al sistema de casos).")
            logger.info(f"[SIMULACIÓN] {len(pendientes)} caso(s) se pasarían a causación | {resultados['NO ENCONTRADO']} no encontrado(s) | no se modificó nada en el sistema de casos ni en el log de procesados.")
            resumen.update(estado="OK", procesados=len(pendientes), no_encontrados=resultados["NO ENCONTRADO"])
            registros = []
            return True

        errores_lote = {}
        for n, lote in enumerate(lotes, 1):
            logger.info(f"Lote {n} de {len(lotes)}: enviando {len(lote)} caso(s)...")
            try:
                error = move_batch_to_causaciones(session, lote)
            except Exception as e:
                error = (str(e).strip().splitlines() or [type(e).__name__])[0]
            if error:
                logger.error(f"Lote {n} de {len(lotes)}: {error}")
                errores_lote.update({int(caso["ID"]): error for caso in lote})

        bandeja_final = get_bandeja(session) if pendientes else {}
        for caso in pendientes:
            numero = int(caso["ID"])
            actividad = (bandeja_final.get(numero) or {}).get("Actividad")
            if actividad == CASE_ACTIVIDAD_ORIGEN:
                motivo = errores_lote.get(numero, f"El sistema de casos respondió sin error, pero el caso sigue en {CASE_ACTIVIDAD_ORIGEN}.")
                logger.error(f"Caso {numero} sigue en {CASE_ACTIVIDAD_ORIGEN}: {motivo}")
                resultados["ERROR"] += 1
                registros.append((numero, f"Error en el proceso: {motivo}"))
                resumen["detalle"].append((f"Caso {numero}", "", f"Sigue en {CASE_ACTIVIDAD_ORIGEN}: {motivo}"))
            else:
                logger.info(f"Caso {numero} PROCESADO (ahora en: {actividad or 'fuera de la bandeja de este usuario'}).")
                resultados["PROCESADO"] += 1
                registros.append((numero, "Fila procesada exitosamente."))
        logger.info(f"Proceso finalizado. Resultado: {resultados} de {len(data)} registro(s).")
        resumen.update(procesados=resultados["PROCESADO"], no_encontrados=resultados["NO ENCONTRADO"], errores=resultados["ERROR"])
        resumen["estado"] = "OK" if resultados["ERROR"] == 0 else "ERROR"
        return resultados["ERROR"] == 0
    except Exception as e:
        logger.error(f"Ocurrió un error al cambiar el estado de los casos en la bandeja: {str(e) or type(e).__name__}", exc_info=True)
        resumen["estado"] = "ERROR"
        resumen["mensaje"] = f"El paso se detuvo por un error: {(str(e).strip().splitlines() or [type(e).__name__])[0]}"
        return False
    finally:
        save_passed_rows(registros)
        set_summary("pasar", **resumen)

def normalize_invoice(valor):
    """Mayúsculas y solo letras/números, para comparar la factura del caso con la referencia del FB03 (igual que el bot de cierre)."""
    import re
    return re.sub(r'[^A-Z0-9]', '', str(valor or '').upper())

def get_cases_not_posted(report_path):
    '''
    Casos de la hoja CRUCE cuya factura no quedó contabilizada hoy en SAP (sin "Se ha creado el doc." en el log de la
    causación en SAP de hoy: "El documento factura aún contiene mensajes", errores o filas sin causar). Son novedades:
    no se pasan a causación. Retorna {número de caso: estado en SAP}.
    '''
    import re
    import pandas as pd
    from datetime import datetime
    hoy = datetime.now()
    archivos = [LOGS_FILE_PATH] + sorted(HISTORY_FOLDER_PATH.glob(f"log_documentos_procesados_{hoy.strftime('%Y_%m_%d')}_*.xlsx"))
    estados = {}
    for archivo in archivos:
        if not os.path.isfile(archivo):
            continue
        df = pd.read_excel(archivo, dtype=str).fillna("")
        df = df[df['Fecha y hora causación'].str.startswith(hoy.strftime("%d/%m/%Y"))]
        for referencia, orden, estado in zip(df['Referencia'], df['Orden'], df['Estado']):
            clave = (normalize_invoice(referencia), str(orden).strip())
            if re.search(r"doc(?:umento)?\.?\s*(\d{6,})", estado, re.IGNORECASE):
                estados[clave] = "CONTABILIZADA"
            elif estados.get(clave) != "CONTABILIZADA":
                estados[clave] = estado
    cruce = pd.read_excel(report_path, sheet_name="CRUCE", dtype=str).dropna(subset=['Numero'])
    novedades = {}
    for numero, referencia, orden in zip(cruce['Numero'], cruce['referencia'], cruce['doc comp']):
        estado = estados.get((normalize_invoice(referencia), str(orden).strip()), "sin registro de causación en SAP hoy")
        if estado != "CONTABILIZADA":
            novedades[int(float(numero))] = estado
    return novedades

def get_cases_by_document():
    '''
    Cruce por documento para ir al caso exacto (p. ej. dos proveedores con la misma factura):
        - log de la causación en SAP (actual + histórico de hoy y de la fecha del FB03): documento creado -> referencia y orden de compra
        - hoja CRUCE de Resultado.xlsx: referencia + orden de compra ("doc comp") -> número de caso ("Numero")
    El FB03 trae el documento de la causación en la clave de referencia (ver get_fb03_data).
    Retorna {documento de la causación: (número de caso, referencia)}; los documentos sin un único caso no se incluyen
    y se cierran con la búsqueda por factura. Si algo falla retorna {} (todo se cierra con la búsqueda por factura).
    '''
    import re
    import pandas as pd
    from datetime import datetime
    try:
        fechas = {datetime.now().strftime('%Y_%m_%d'), datetime.strptime(fb03_date(), "%d.%m.%Y").strftime('%Y_%m_%d')}
        archivos = [LOGS_FILE_PATH] + sorted(f for fecha in fechas for f in HISTORY_FOLDER_PATH.glob(f"log_documentos_procesados_{fecha}_*.xlsx"))
        documentos = {}
        for archivo in archivos:
            if not os.path.isfile(archivo):
                continue
            df = pd.read_excel(archivo, dtype=str)
            for referencia, orden, estado in zip(df['Referencia'], df['Orden'], df['Estado']):
                match = re.search(r"doc(?:umento)?\.?\s*(\d{6,})", str(estado), re.IGNORECASE)
                if match:
                    documentos[match.group(1)] = (str(referencia).strip(), str(orden).strip())
        cruce = pd.read_excel(RESULT_FILE_PATH, sheet_name="CRUCE", dtype=str).dropna(subset=['Numero'])
        casos = {}
        for numero, referencia, orden in zip(cruce['Numero'], cruce['referencia'], cruce['doc comp']):
            casos.setdefault((normalize_invoice(referencia), str(orden).strip()), set()).add(int(float(numero)))
        resultado = {}
        for documento, (referencia, orden) in documentos.items():
            encontrados = casos.get((normalize_invoice(referencia), orden), set())
            if len(encontrados) == 1:
                resultado[documento] = (next(iter(encontrados)), referencia)
        logger.info(f"Cruce por documento: {len(documentos)} documento(s) en el log de la causación en SAP, {len(resultado)} con un único caso en CRUCE.")
        return resultado
    except Exception as e:
        logger.warning(f"No se pudo armar el cruce por documento ({str(e) or type(e).__name__}); se cierra con la búsqueda por factura.")
        return {}

def find_case_for_document(bandeja, numero, referencia_cruce, referencia):
    '''
    Caso identificado por el cruce por documento: verifica número de caso y referencia antes de cerrarlo.
        - la referencia del cruce debe ser la misma del FB03;
        - el caso debe estar en la bandeja, su "Numero factura" (C3) debe coincidir con la referencia y debe estar en Causaciones.
    No se usa la búsqueda por factura como respaldo: si el caso del documento no cumple, se informa y no se toca otro caso.
    Retorna (caso, None) si se debe cerrar, o (caso o None, estado para el log) si no.
    '''
    if normalize_invoice(referencia_cruce) != normalize_invoice(referencia):
        return None, f"Novedad: el documento de la causación corresponde a la referencia '{referencia_cruce}' (caso {numero}), no a '{referencia}'"
    caso = bandeja.get(numero)
    if caso is None:
        return None, f"Error: No encontrado (el caso {numero} del cruce por documento no está en la bandeja)"
    if normalize_invoice(caso.get("C3")) != normalize_invoice(referencia):
        return caso, f"Novedad: la factura del caso {numero} ('{caso.get('C3')}') no coincide con la referencia '{referencia}'"
    if caso.get("Actividad") != CASE_ACTIVIDAD_CAUSACIONES:
        return caso, f"Novedad: el caso {numero} está en la actividad '{caso.get('Actividad')}', no en {CASE_ACTIVIDAD_CAUSACIONES}; no se agrega nota ni se aprueba"
    return caso, None

def find_case_for_reference(bandeja, referencia):
    '''
    Replica la búsqueda del bot de cierre sobre la columna "Numero factura" (C3) de la bandeja completa:
        - el filtro de la grilla busca los valores de factura que contienen la referencia: 0 valores = no encontrado,
          más de 1 = selección ambigua, salvo que solo uno sea igual a la referencia (coincidencia exacta);
        - con 1 valor, si hay más de un caso con esa factura es selección ambigua; si hay uno, verifica que su "Numero factura"
          coincida con la referencia (si no, es novedad y no lo toca).
    Además, solo se aprueba si el caso está en Causaciones: en otra actividad el botón "Aprobar" haría otra cosa
    (p. ej. en Reparto lo pasaría a causación en vez de cerrarlo).
    Retorna (caso, None) si se debe cerrar, o (caso encontrado o None, estado para el log) si no se debe tocar; en las
    novedades se devuelve el caso para que el log diga cuál era.
    '''
    texto = str(referencia).strip().lower()
    valores = sorted({str(caso.get("C3") or "").strip() for caso in bandeja.values() if texto and texto in str(caso.get("C3") or "").lower()})
    if not valores:
        return None, "Error: No encontrado (0 articulos seleccionados)"
    if len(valores) > 1:
        exactos = [valor for valor in valores if normalize_invoice(valor) == normalize_invoice(referencia)]
        if len(exactos) != 1:
            return None, f"Error: selección ambigua ({len(valores)} articulos seleccionados: {', '.join(valores[:5])})"
        logger.info(f"Referencia {referencia}: {len(valores)} facturas la contienen ({', '.join(valores[:5])}); se toma la coincidencia exacta '{exactos[0]}'.")
        valores = exactos
    casos = sorted((caso for caso in bandeja.values() if str(caso.get("C3") or "").strip() == valores[0]), key=lambda caso: caso.get("Orden") or 0)
    caso = casos[0]
    if len(casos) > 1:
        return None, f"Error: selección ambigua ({len(casos)} casos con la factura '{valores[0]}': {[c['ID'] for c in casos]}; no se sabe a cuál corresponde el documento)"
    if normalize_invoice(caso.get("C3")) != normalize_invoice(referencia):
        return caso, f"Novedad: la factura del caso ('{caso.get('C3')}') no coincide con la referencia '{referencia}'"
    if caso.get("Actividad") != CASE_ACTIVIDAD_CAUSACIONES:
        return caso, f"Novedad: el caso {caso['ID']} está en la actividad '{caso.get('Actividad')}', no en {CASE_ACTIVIDAD_CAUSACIONES}; no se agrega nota ni se aprueba"
    return caso, None

def add_case_note(session, caso, nota):
    '''
    Registra la nota del caso como los botones "Agregar" > "Enviar nota" (nota no prioritaria). El sistema de casos responde vacío
    si la registró; cualquier otro texto es el motivo del rechazo. Retorna None si quedó registrada, o el motivo.
    '''
    response = session.post(f"{CASE_BASE_URL}{CASE_NOTA_ENDPOINT}", data={"id": caso["IDG"], "nota": nota, "pr": "false"}, timeout=HTTP_TIMEOUT)
    response.raise_for_status()
    texto = response.text.strip()
    if texto in ("", '""'):
        return None
    try:
        mensaje = response.json()
    except ValueError:
        raise RuntimeError(f"El sistema de casos no respondió como se esperaba al registrar la nota (¿sesión vencida o cambió el endpoint?): {texto[:200]!r}")
    return None if mensaje == "" else str(mensaje)

def approve_case(session, caso):
    '''
    Aprueba el caso como los botones "Aprobar" > "Aceptar" del caso abierto (decisión "¿Aprobado?" = Sí). En Causaciones
    el formulario del caso no tiene campos, por eso "d" va vacío igual que lo envía la página.
    El sistema de casos responde {"Item1": ""} si lo aprobó. Retorna None si quedó aprobado, o el motivo.
    '''
    import json
    ruta = json.dumps([{"IDAct": CASE_DECISION_APROBADO_ID, "Decision": 1}], separators=(",", ":"))
    respuesta = case_post(session, CASE_APROBAR_ENDPOINT, {"id": caso["IDG"], "d": "[]", "ruta": ruta})
    if not isinstance(respuesta, dict):
        return f"respuesta inesperada al aprobar: {str(respuesta)[:200]}"
    motivo = respuesta.get("Item1")
    if motivo == "":
        return None
    return "el caso no está disponible (el sistema de casos respondió 'na')" if motivo == "na" else str(motivo)

@log_step("Cierre de casos en el sistema de casos")
def close_case_cases(session):
    '''
    Cierra los casos del informe FB03 con el mismo proceso del bot de cierre, fila por fila, pero por HTTP:
        1. Identifica el caso con el cruce por documento (FB03 -> log de la causación en SAP -> CRUCE) verificando número
           de caso y referencia; si el documento no está en el cruce, busca por la referencia en la columna "Numero factura"
           de la bandeja (mismas validaciones: no encontrado, selección ambigua y novedad si la factura no coincide)
        2. Registra la nota con el número de documento SAP ("Agregar" > "Enviar nota")
        3. Aprueba el caso ("Aprobar" > "Aceptar")
    Al final se vuelve a consultar la bandeja para confirmar que cada caso aprobado salió de Causaciones.
    Con SIMULAR = True solo muestra qué haría, sin cambiar nada en el sistema de casos.
    Deja el resumen del paso en el sistema de casos_summary["cerrar"] para el correo.
    '''
    registros = []
    resumen = {"estado": "ERROR", "simulado": SIMULAR, "total": 0, "ya_procesados": 0, "cerrados": 0, "no_encontrados": 0, "ambiguos": 0, "novedades": 0, "errores": 0, "detalle": [], "mensaje": ""}
    try:
        logger.info('Iniciando cierre de documentos en el sistema de casos...')
        data = get_fb03_data()
        resumen["total"] = len(data)
        if not data:
            logger.warning("El informe FB03 no tiene filas para cerrar.")
            resumen["estado"] = "OK"
            return True
        cerrados_hoy = get_closed_today()
        omitidos = [row for row in data if (row['referencia'], row['documento']) in cerrados_hoy]
        if omitidos:
            data = [row for row in data if (row['referencia'], row['documento']) not in cerrados_hoy]
            resumen["ya_procesados"] = len(omitidos)
            logger.info(f"Reanudación: se omiten {len(omitidos)} fila(s) ya cerradas hoy; quedan {len(data)} por procesar.")
        if not data:
            logger.info("Todas las filas del informe ya fueron cerradas hoy; no hay nada pendiente.")
            resumen["estado"] = "OK"
            return True
        if not SIMULAR:
            archive_processed_log(CIERRE_LOGS_FILE_PATH, CIERRE_HISTORY_FOLDER_PATH)

        bandeja = get_bandeja(session)
        en_causaciones = sum(caso.get("Actividad") == CASE_ACTIVIDAD_CAUSACIONES for caso in bandeja.values())
        logger.info(f"Bandeja consultada: {len(bandeja)} caso(s), {en_causaciones} en {CASE_ACTIVIDAD_CAUSACIONES}. Filas totales a procesar: {len(data)}")
        resultados = {"CERRADO": 0, "NO ENCONTRADO": 0, "SELECCIÓN AMBIGUA": 0, "NOVEDAD": 0, "ERROR": 0}
        aprobados = []
        usados = {}
        casos_por_documento = get_cases_by_document()
        por_documento = 0
        for contador, row in enumerate(data, 1):
            referencia, documento, fecha = row['referencia'], row['documento'], row['fecha']
            if row.get('doc_causacion') in casos_por_documento:
                por_documento += 1
                caso, estado = find_case_for_document(bandeja, *casos_por_documento[row['doc_causacion']], referencia)
            else:
                caso, estado = find_case_for_reference(bandeja, referencia)
            if estado is None and int(caso["ID"]) in usados:
                estado = f"Error: selección ambigua (el caso {caso['ID']} ya se cerró con el documento {usados[int(caso['ID'])]})"
            if estado is not None:
                tipo = "NO ENCONTRADO" if "No encontrado" in estado else "SELECCIÓN AMBIGUA" if "ambigua" in estado else "NOVEDAD"
                resultados[tipo] += 1
                logger.warning(f"Fila {contador} de {len(data)} ({referencia}): {tipo} | {estado}")
                registros.append((referencia, caso["ID"] if caso else "", documento, fecha, estado))
                continue
            usados[int(caso["ID"])] = documento
            if SIMULAR:
                logger.info(f"[SIMULACIÓN] Fila {contador} de {len(data)} ({referencia}): caso {caso['ID']} | se registraría la nota '{documento}' y se aprobaría.")
                continue
            error = add_case_note(session, caso, documento)
            if error:
                resultados["ERROR"] += 1
                logger.error(f"Fila {contador} de {len(data)} ({referencia}): no se registró la nota en el caso {caso['ID']}: {error}; no se aprueba.")
                registros.append((referencia, caso["ID"], documento, fecha, f"ERROR: no se registró la nota: {error}"))
                continue
            error = approve_case(session, caso)
            if error:
                resultados["ERROR"] += 1
                logger.error(f"Fila {contador} de {len(data)} ({referencia}): la nota quedó registrada pero el caso {caso['ID']} no se aprobó: {error}")
                registros.append((referencia, caso["ID"], documento, fecha, f"ERROR: nota registrada pero el caso no se aprobó: {error}"))
                continue
            resultados["CERRADO"] += 1
            registros.append((referencia, caso["ID"], documento, fecha, "Procesado exitosamente"))
            aprobados.append((len(registros) - 1, contador, row, caso))
            logger.info(f"Fila {contador} de {len(data)} ({referencia}): CERRADA | nota '{documento}' agregada y caso {caso['ID']} aprobado.")

        if SIMULAR:
            logger.info(f"[SIMULACIÓN] Resultado: {resultados} de {len(data)} fila(s) | {len(usados)} caso(s) se cerrarían | no se modificó nada en el sistema de casos ni en el log de cierres.")
            resumen.update(estado="OK", cerrados=len(usados), no_encontrados=resultados["NO ENCONTRADO"], ambiguos=resultados["SELECCIÓN AMBIGUA"], novedades=resultados["NOVEDAD"])
            resumen["detalle"] = [(close_review_label(referencia, caso), documento, estado) for referencia, caso, documento, _, estado in registros]
            registros = []
            return True

        bandeja_final = get_bandeja(session) if aprobados else {}
        for indice, contador, row, caso in aprobados:
            actividad = (bandeja_final.get(int(caso["ID"])) or {}).get("Actividad")
            if actividad == CASE_ACTIVIDAD_CAUSACIONES:
                resultados["CERRADO"] -= 1
                resultados["ERROR"] += 1
                logger.error(f"Fila {contador} ({row['referencia']}): el sistema de casos aceptó la aprobación pero el caso {caso['ID']} sigue en {CASE_ACTIVIDAD_CAUSACIONES}.")
                registros[indice] = (row['referencia'], caso["ID"], row['documento'], row['fecha'], f"ERROR: el sistema de casos aceptó la aprobación pero el caso sigue en {CASE_ACTIVIDAD_CAUSACIONES}")
        logger.info(f"Resultado del cierre: {resultados} de {len(data)} fila(s) | {por_documento} con el cruce por documento y {len(data) - por_documento} con la búsqueda por factura.")
        resumen.update(cerrados=resultados["CERRADO"], no_encontrados=resultados["NO ENCONTRADO"], ambiguos=resultados["SELECCIÓN AMBIGUA"], novedades=resultados["NOVEDAD"], errores=resultados["ERROR"])
        resumen["estado"] = "OK" if resultados["ERROR"] == 0 else "ERROR"
        return resultados["ERROR"] == 0
    except Exception as e:
        logger.error(f"Ocurrió un error al cerrar los documentos en el sistema de casos: {str(e) or type(e).__name__}", exc_info=True)
        resumen["estado"] = "ERROR"
        resumen["mensaje"] = f"El paso se detuvo por un error: {(str(e).strip().splitlines() or [type(e).__name__])[0]}"
        return False
    finally:
        if not resumen["detalle"]:
            resumen["detalle"] = [(close_review_label(referencia, caso), documento, estado) for referencia, caso, documento, _, estado in registros if estado != "Procesado exitosamente"]
        save_closed_rows(registros)
        set_summary("cerrar", **resumen)

def load_case_summary_from_logs(report_path):
    '''
    Correo sin pasar ni cerrar casos en esta ejecución (RESUMEN_DESDE_LOGS, acción correo_causaciones del orquestador):
    arma el resumen del sistema de casos del correo como lo dejó la última ejecución de hoy de esos pasos, con su log actual (solo
    filas de hoy). Los casos de la hoja CRUCE y las filas del último FB03 que ya se habían procesado hoy en ejecuciones
    anteriores (histórico del día) quedan como "ya se habían pasado/cerrado hoy". Las filas del cierre también quedan en
    closed_rows_detail para el Excel que se adjunta. Solo reemplaza los pasos que en esta ejecución quedaron omitidos;
    si un paso no tiene log de hoy, sigue como no incluido.
    '''
    import pandas as pd
    from datetime import datetime
    hoy = datetime.now().strftime("%d/%m/%Y")

    def filas_de_hoy(log_path, columna_fecha):
        if not os.path.isfile(log_path):
            return None
        df = pd.read_excel(log_path, dtype=str).fillna("")
        df = df[df[columna_fecha].str.startswith(hoy)]
        return None if df.empty else df

    def numero_caso(valor):
        try:
            return int(float(valor))
        except (TypeError, ValueError):
            return None

    if (case_summary.get("pasar") or {}).get("estado", "OMITIDO") == "OMITIDO":
        try:
            pasar = filas_de_hoy(PASAR_LOGS_FILE_PATH, 'Fecha y hora')
            if pasar is None:
                logger.warning("No hay registros de hoy en el log de pasar casos; el correo lo muestra como no incluido.")
            else:
                resumen = {"estado": "OK", "simulado": False, "total": 0, "ya_procesados": 0, "procesados": 0, "no_encontrados": 0, "en_causaciones": 0, "errores": 0, "detalle": [], "mensaje": ""}
                for numero, estado in zip(pasar['Numero'], pasar['Estado'].str.strip()):
                    if estado == "Fila procesada exitosamente.":
                        resumen["procesados"] += 1
                    elif estado.startswith("Error; número no encontrado"):
                        resumen["no_encontrados"] += 1
                        detalle = estado[estado.find("(") + 1:estado.rfind(")")]
                        if f"actividad '{CASE_ACTIVIDAD_CAUSACIONES}'" in detalle:
                            resumen["en_causaciones"] += 1
                        else:
                            resumen["detalle"].append((f"Caso {numero}", "", f"No encontrado en {CASE_ACTIVIDAD_ORIGEN}: {detalle}"))
                    else:
                        resumen["errores"] += 1
                        resumen["detalle"].append((f"Caso {numero}", "", f"Sigue en {CASE_ACTIVIDAD_ORIGEN}: {estado.replace('Error en el proceso: ', '', 1)}"))
                try:
                    en_log = {numero_caso(numero) for numero in pasar['Numero']}
                    pasados_hoy = get_passed_today()
                    resumen["ya_procesados"] = sum(numero not in en_log and numero in pasados_hoy for numero in get_cruce_cases(report_path))
                except Exception as e:
                    logger.warning(f"No se pudo calcular cuántos casos de CRUCE ya se habían pasado hoy: {e}")
                resumen["total"] = len(pasar) + resumen["ya_procesados"]
                resumen["estado"] = "OK" if resumen["errores"] == 0 else "ERROR"
                set_summary("pasar", **resumen)
                logger.info(f"Resumen de pasar casos tomado del log de hoy ({len(pasar)} fila(s)): {resumen['procesados']} pasados, {resumen['no_encontrados']} no encontrados ({resumen['en_causaciones']} ya en {CASE_ACTIVIDAD_CAUSACIONES}), {resumen['errores']} con error, {resumen['ya_procesados']} ya pasados antes.")
        except Exception as e:
            logger.warning(f"No se pudo armar el resumen de pasar casos desde el log de hoy: {e}")

    if (case_summary.get("cerrar") or {}).get("estado", "OMITIDO") == "OMITIDO":
        try:
            cierre = filas_de_hoy(CIERRE_LOGS_FILE_PATH, 'Fecha y hora causación')
            if cierre is None:
                logger.warning("No hay registros de hoy en el log de cierre de casos; el correo lo muestra como no incluido.")
            else:
                resumen = {"estado": "OK", "simulado": False, "total": 0, "ya_procesados": 0, "cerrados": 0, "no_encontrados": 0, "ambiguos": 0, "novedades": 0, "errores": 0, "detalle": [], "mensaje": ""}
                for fila in cierre.to_dict("records"):
                    estado = fila['Estado'].strip()
                    if estado == "Procesado exitosamente":
                        resumen["cerrados"] += 1
                        continue
                    if estado.startswith("ERROR"):
                        resumen["errores"] += 1
                    elif "No encontrado" in estado:
                        resumen["no_encontrados"] += 1
                    elif "ambigua" in estado:
                        resumen["ambiguos"] += 1
                    else:
                        resumen["novedades"] += 1
                    resumen["detalle"].append((close_review_label(fila['Referencia'], fila['Caso']), fila['Documento'], estado))
                try:
                    en_log = set(zip(cierre['Referencia'].str.strip(), cierre['Documento'].str.strip()))
                    cerrados_hoy = get_closed_today()
                    resumen["ya_procesados"] = sum((row['referencia'], row['documento']) not in en_log and (row['referencia'], row['documento']) in cerrados_hoy for row in get_fb03_data())
                except Exception as e:
                    logger.warning(f"No se pudo calcular cuántas filas del FB03 ya se habían cerrado hoy: {e}")
                resumen["total"] = len(cierre) + resumen["ya_procesados"]
                resumen["estado"] = "OK" if resumen["errores"] == 0 else "ERROR"
                closed_rows_detail.extend(cierre.to_dict("records"))
                set_summary("cerrar", **resumen)
                logger.info(f"Resumen del cierre tomado del log de hoy ({len(cierre)} fila(s)): {resumen['cerrados']} cerrados, {resumen['no_encontrados']} no encontrados, {resumen['ambiguos']} ambiguos, {resumen['novedades']} con novedad, {resumen['errores']} con error, {resumen['ya_procesados']} ya cerrados antes.")
        except Exception as e:
            logger.warning(f"No se pudo armar el resumen del cierre desde el log de hoy: {e}")

def close_review_label(referencia, caso):
    """Texto de la columna "Caso / Factura" del correo para una fila del cierre: la factura y, si se encontró, su caso."""
    return f"{referencia} (caso {caso})" if caso else referencia

def summary_status(resumen):
    '''
    Etiqueta y color del resultado de un paso del sistema de casos para el correo.
    '''
    estado = resumen.get("estado")
    if estado == "OMITIDO":
        return "No incluido", "#57606a"
    if estado == "NO EJECUTADO":
        return "No se ejecutó", "#cf222e"
    if estado == "ERROR":
        etiqueta, color = "Con errores", "#cf222e"
    elif resumen.get("no_encontrados", 0) - resumen.get("en_causaciones", 0) or resumen.get("ambiguos") or resumen.get("novedades"):   # los que ya estaban en Causaciones no son novedad
        etiqueta, color = "Con novedades", "#9a6700"
    else:
        etiqueta, color = "Exitoso", "#1a7f37"
    if resumen.get("simulado"):
        etiqueta += " (simulación)"
    return etiqueta, color

def describe_pass(resumen):
    '''
    Texto del resultado del paso "Pasar casos a causación" para el correo.
    '''
    if resumen.get("estado") in ("OMITIDO", "NO EJECUTADO"):
        return resumen.get("mensaje", "")
    total = resumen.get("total", 0)
    if not total:
        texto = "La hoja CRUCE no tiene casos para pasar a causación."
    else:
        verbo = "se pasarían" if resumen.get("simulado") else "pasados"
        partes = [f"{resumen.get('procesados', 0)} {verbo} a causación ({CASE_USUARIO_CAUSACION})"]
        if resumen.get("ya_procesados"):
            partes.append(f"{resumen['ya_procesados']} ya se habían pasado hoy")
        if resumen.get("no_encontrados"):
            en_causaciones = resumen.get("en_causaciones", 0)
            if not en_causaciones:
                aclaracion = ""
            elif en_causaciones == resumen["no_encontrados"]:
                aclaracion = f" (ya se encontraban en {CASE_ACTIVIDAD_CAUSACIONES})"
            else:
                aclaracion = f" ({en_causaciones} ya se encontraban en {CASE_ACTIVIDAD_CAUSACIONES})"
            partes.append(f"{resumen['no_encontrados']} no encontrado(s) en {CASE_ACTIVIDAD_ORIGEN}{aclaracion}")
        if resumen.get("errores"):
            partes.append(f"{resumen['errores']} con error")
        texto = f"{total} caso(s) en CRUCE: " + ", ".join(partes) + "."
    return f"{texto} {resumen['mensaje']}".strip() if resumen.get("mensaje") else texto

def describe_close(resumen):
    '''
    Texto del resultado del paso "Cierre de casos en el sistema de casos" para el correo.
    '''
    if resumen.get("estado") in ("OMITIDO", "NO EJECUTADO"):
        return resumen.get("mensaje", "")
    total = resumen.get("total", 0)
    if not total:
        texto = "El FB03 no trajo documentos causados por el bot para cerrar."
    else:
        verbo = "se cerrarían" if resumen.get("simulado") else "cerrados"
        partes = [f"{resumen.get('cerrados', 0)} casos {verbo} (nota con el documento SAP y aprobación)"]
        if resumen.get("ya_procesados"):
            partes.append(f"{resumen['ya_procesados']} ya se habían cerrado hoy")
        if resumen.get("no_encontrados"):
            partes.append(f"{resumen['no_encontrados']} no encontrado(s)")
        if resumen.get("ambiguos"):
            partes.append(f"{resumen['ambiguos']} con selección ambigua")
        if resumen.get("novedades"):
            partes.append(f"{resumen['novedades']} con novedad")
        if resumen.get("errores"):
            partes.append(f"{resumen['errores']} con error")
        texto = f"{total} documento(s) en el FB03: " + ", ".join(partes) + "."
    return f"{texto} {resumen['mensaje']}".strip() if resumen.get("mensaje") else texto

def build_case_summary_html():
    '''
    Sección "Resumen de la ejecución en el sistema de casos" del correo: una tabla con el resultado de pasar y cerrar casos y, si hay,
    otra con los casos que requieren revisión (máximo MAIL_SUMMARY_MAX_ROWS filas; el resto queda en los logs).
    Solo usa estilos en línea porque Outlook no respeta hojas de estilo.
    '''
    from html import escape
    TD = 'style="border: 1px solid #d0d7de; padding: 6px 10px; vertical-align: top;"'
    TH = 'style="border: 1px solid #d0d7de; padding: 6px 10px; background-color: #f3f4f6; text-align: left;"'
    TABLE = 'cellpadding="0" cellspacing="0" style="border-collapse: collapse; font-family: Calibri; font-size: 11pt;"'
    pasos = [
        ("Pasar casos a causación", "Pasar casos", "pasar", describe_pass),
        ("Cierre de casos en el sistema de casos", "Cierre", "cerrar", describe_close),
    ]
    filas = []
    revisar = []
    for nombre, nombre_corto, clave, describir in pasos:
        resumen = case_summary.get(clave) or {"estado": "OMITIDO", "mensaje": "No se incluyó en esta ejecución."}
        etiqueta, color = summary_status(resumen)
        filas.append(
            f'<tr><td {TD}><b>{escape(nombre)}</b></td>'
            f'<td {TD}><span style="color: {color}; font-weight: bold;">&#9679;&nbsp;{escape(etiqueta)}</span></td>'
            f'<td {TD}>{escape(describir(resumen))}</td></tr>'
        )
        revisar += [(nombre_corto, *fila) for fila in resumen.get("detalle", [])]
    html = (
        '<p style="margin-top: 18px;"><b>Resumen de la ejecución en el sistema de casos</b></p>'
        f'<table {TABLE}><tr><th {TH}>Paso</th><th {TH}>Resultado</th><th {TH}>Detalle</th></tr>{"".join(filas)}</table>'
    )
    if revisar:
        filas_revisar = "".join(
            f'<tr><td {TD}>{escape(paso)}</td><td {TD}>{escape(str(caso))}</td><td {TD}>{escape(str(documento or "—"))}</td><td {TD}>{escape(str(motivo))}</td></tr>'
            for paso, caso, documento, motivo in revisar[:MAIL_SUMMARY_MAX_ROWS]
        )
        html += (
            '<p style="margin-top: 14px;"><b>Casos que requieren revisión</b></p>'
            f'<table {TABLE}><tr><th {TH}>Paso</th><th {TH}>Caso / Factura</th><th {TH}>Documento SAP</th><th {TH}>Motivo</th></tr>{filas_revisar}</table>'
        )
        if len(revisar) > MAIL_SUMMARY_MAX_ROWS:
            html += f'<p style="font-size: 10pt; color: #57606a;">... y {len(revisar) - MAIL_SUMMARY_MAX_ROWS} más; el detalle completo está en los logs del bot.</p>'
    return html

def build_mail_html(detalle_cierre=None):
    '''
    Cuerpo del correo de causaciones: el mismo texto de siempre más el resumen de los pasos del sistema de casos y, si se adjunta,
    la mención del Excel con el detalle del cierre (detalle_cierre = ruta de ese Excel).
    '''
    from html import escape
    nota_detalle = (
        f'<p style="margin-top: 14px;"> También se adjunta <b>{escape(Path(detalle_cierre).name)}</b>, con la factura, el caso del sistema de casos y el '
        'documento SAP con que quedó cada caso del cierre; las filas resaltadas son las que no se cerraron. </p>'
    ) if detalle_cierre else ""
    return f"""
            <html>
                <body style="font-family: Calibri; font-size: 12pt;">
                    <p> Buen día, </p>
                    <p> Adjunto encontrarán el reporte generado automáticamente por el Bot de Causaciones correspondiente a la ejecución del día de hoy. </p>
                    <p> El archivo contiene el detalle de los registros procesados y las novedades identificadas para su validación. </p>
                    {build_case_summary_html()}
                    {nota_detalle}
                    <p style="margin-top: 18px;"> Por favor revisar la información y, en caso de requerir ajustes o correcciones, informar a la mayor brevedad posible para su gestión. </p>
                    <p> Este correo fue generado y enviado de manera automática por el Bot de Causaciones. </p>
                    <p> Quedo atento ante cualquier inquietud. </p>
                    <p> <strong>Analyst</strong><br> Finance Analytics </p>
                </body>
            </html>
        """

def apply_arguments():
    '''
    Permite sobrescribir las configuraciones desde la línea de comandos, como lo hace el orquestador de bots
    (p. ej. --no-enviar-correo, --pasar-casos o --fecha 03/11/2026 para el FB03).
    Sin argumentos se usan los valores definidos en CONFIGURACIONES.
    '''
    import argparse
    from datetime import datetime
    def fecha(value):
        return datetime.strptime(value, "%d/%m/%Y").strftime("%d/%m/%Y")
    parser = argparse.ArgumentParser()
    for name in ("DESCARGAR_CASE", "DESCARGAR_SAP", "GENERAR_REPORTE_FINAL", "EJECUTAR_SCRIPTS", "PASAR_CASOS", "DESCARGAR_FB03", "CERRAR_CASOS", "ENVIAR_CORREO", "RESUMEN_DESDE_LOGS", "SIMULAR"):
        parser.add_argument(f"--{name.lower().replace('_', '-')}", dest=name, action=argparse.BooleanOptionalAction, default=globals()[name])
    parser.add_argument("--fecha", dest="FECHA_FB03", type=fecha, default=FECHA_FB03, help="Fecha de registro del FB03 (dd/mm/aaaa); por defecto, hoy.")
    globals().update(vars(parser.parse_args()))

def run_pass_step(report_path, chain_ok):
    '''
    Paso "Pasar casos a causación": solo corre si hay reporte y todo lo anterior terminó sin errores (como la cadena de
    órdenes del orquestador: cambiar estado solo corría si causaciones terminaba bien). Retorna True si no hubo error.
    '''
    STEP = "Pasar casos a causación"
    if not PASAR_CASOS:
        omitted(STEP, "pasar", "PASAR_CASOS=False")
        return True
    if not report_path:
        not_executed(STEP, "pasar", "no hay un Resultado.xlsx válido de hoy")
        return False
    if not chain_ok:
        not_executed(STEP, "pasar", "la causación en SAP o un paso anterior terminó con errores")
        return False
    try:
        pasados = get_passed_today()
        pendiente = any(numero not in pasados for numero in get_cruce_cases(report_path))
    except Exception:
        pendiente = True
    session = None
    if pendiente:
        session = get_case_session()
        if session is None:
            not_executed(STEP, "pasar", "no se pudo iniciar sesión en el sistema de casos")
            return False
    else:
        logger.info("No hay casos de CRUCE pendientes por pasar hoy; no se inicia sesión en el sistema de casos.")
    return change_case_state(session, report_path)

def run_close_step(chain_ok):
    '''
    Paso "Cierre de casos en el sistema de casos": descarga el FB03 y cierra los casos. Solo corre si todo lo anterior terminó sin
    errores (como la cadena del orquestador: el cierre solo corría si cambiar estado terminaba bien).
    Retorna True si no hubo error.
    '''
    STEP = "Cierre de casos en el sistema de casos"
    if not CERRAR_CASOS:
        skip_step("Descarga informe SAP (FB03)", "CERRAR_CASOS=False")
        omitted(STEP, "cerrar", "CERRAR_CASOS=False")
        return True
    if not chain_ok:
        skip_step("Descarga informe SAP (FB03)", "un paso anterior terminó con errores", is_error=True)
        not_executed(STEP, "cerrar", "un paso anterior (causación en SAP o pasar casos) terminó con errores")
        return False
    if DESCARGAR_FB03:
        fb03 = download_FB03(fb03_date())
        if not fb03:
            not_executed(STEP, "cerrar", "falló la descarga del informe FB03 de SAP")
            return False
        if fb03 == "SIN_DOCUMENTOS":
            causados = miro_caused_count()
            if causados:
                not_executed(STEP, "cerrar", f"el FB03 no trajo documentos aunque la causación de esta ejecución contabilizó {causados} fila(s)")
                return False
            skip_step(STEP, "el FB03 no trajo documentos causados por el bot")
            set_summary("cerrar", estado="OK", total=0, mensaje="")
            return True
    else:
        skip_step("Descarga informe SAP (FB03)", "DESCARGAR_FB03=False (se usa el informe que ya está en la carpeta)")
    try:
        cerrados = get_closed_today()
        pendiente = any((row['referencia'], row['documento']) not in cerrados for row in get_fb03_data())
    except Exception:
        pendiente = True
    session = None
    if pendiente:
        session = get_case_session()
        if session is None:
            not_executed(STEP, "cerrar", "no se pudo iniciar sesión en el sistema de casos")
            return False
    else:
        logger.info("No hay filas del FB03 pendientes por cerrar hoy; no se inicia sesión en el sistema de casos.")
    return close_case_cases(session)

# ---FLUJO PRINCIPAL---------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------

def main():
    '''
    Flujo diario completo de causaciones (antes eran tres bots: scripts_causaciones, cambiar_estado y cierre de casos):
        1. Descarga el informe del sistema de casos (por HTTP) y el de SAP (FAGLL03H)
        2. Genera Resultado.xlsx
        3. Causa en SAP (MIRO) las plantillas de la hoja CRUCE
        4. Pasa a causación en el sistema de casos los casos de CRUCE (por lotes, por HTTP)
        5. Descarga el FB03 y cierra en el sistema de casos los casos causados (nota + aprobación, por HTTP)
        6. Envía el correo con Resultado.xlsx y el resumen de los pasos 4 y 5
    Los pasos del sistema de casos solo corren si todo lo anterior terminó sin errores. El correo se envía al final aunque algún
    paso falle, para que el resumen muestre qué pasó.
    '''
    global config
    exit_code = 0
    apply_arguments()
    init_logger()
    start = start_execution()
    try:
        if not acquire_bots_lock():
            exit_code = 1
            return exit_code
        try:
            config = load_credentials()
        except Exception as e:
            logger.critical(f"No fue posible cargar las credenciales:\n\n {str(e)} \n\n", exc_info=True)
            exit_code = 1
            return exit_code

        report_path = None
        try:
            downloads_ok = True

            if DESCARGAR_CASE:
                downloads_ok &= download_case()
            else:
                skip_step("Descarga informe del sistema de casos", "DESCARGAR_CASE=False")

            if DESCARGAR_SAP:
                downloads_ok &= download_sap()
            else:
                skip_step("Descarga informe SAP (FAGLL03H)", "DESCARGAR_SAP=False")

            if GENERAR_REPORTE_FINAL:
                if downloads_ok:
                    report_path = generate_final_report()
                else:
                    skip_step("Generación de Resultado.xlsx", "falló alguna descarga (se evitaría cruzar información incompleta o vieja)", is_error=True)
            elif ENVIAR_CORREO or EJECUTAR_SCRIPTS or PASAR_CASOS:
                report_path = existing_report_from_today()

            if not downloads_ok or (GENERAR_REPORTE_FINAL and not report_path):
                exit_code = 1

            if EJECUTAR_SCRIPTS:
                if report_path:
                    if not run_scripts((report_path)):
                        exit_code = 1
                else:
                    skip_step("Causación en SAP (MIRO)", "no hay un reporte válido", is_error=True)
                    exit_code = 1
            else:
                skip_step("Causación en SAP (MIRO)", "EJECUTAR_SCRIPTS=False")

            if not run_pass_step(report_path, exit_code == 0):
                exit_code = 1

            if not run_close_step(exit_code == 0):
                exit_code = 1
        except Exception as e:
            logger.error(f"Ocurrió un error en el flujo principal:\n\n {str(e)} \n\n", exc_info=True)
            exit_code = 1

        if ENVIAR_CORREO:
            if report_path:
                if RESUMEN_DESDE_LOGS:
                    load_case_summary_from_logs(report_path)
                if not send_mail(report_path):
                    exit_code = 1
            else:
                skip_step("Envío de correo", "no hay un reporte válido", is_error=True)
                exit_code = 1
        else:
            skip_step("Envío de correo", "ENVIAR_CORREO=False")
    except KeyboardInterrupt:
        logger.critical("Ejecución interrumpida manualmente (Ctrl+C).")
        exit_code = 1
    except Exception as e:
        logger.error(f"Ocurrió un error en el flujo principal:\n\n {str(e)} \n\n", exc_info=True)
        exit_code = 1
    finally:
        release_bots_lock()
        end_execution(start, exit_code)
    return exit_code

if __name__ == "__main__":
    sys.exit(main())