import os
import sys
import time
import argparse
from pathlib import Path
from datetime import datetime

TEST_FOLDER_PATH = Path(__file__).resolve().parent
BASE_FOLDER_PATH = TEST_FOLDER_PATH.parent
sys.path.insert(0, str(BASE_FOLDER_PATH / "src"))

import main

INPUT_FILE_PATH = TEST_FOLDER_PATH / "input" / "facturas_3r_novedades.xlsx"
INPUT_SHEET = "plantilla script 3R"
LOGS_FOLDER_PATH = TEST_FOLDER_PATH / "logs"
CAPTURES_FOLDER_PATH = TEST_FOLDER_PATH / "capturas"
LOGGER_NAME = "Supervision script 3R"
HOJA = "3R"

logger = None


class StepRecorder:
    '''
    Ejecuta los pasos del script 3R uno a uno: espera `pausa` segundos (o Enter si `paso_a_paso`), ejecuta el paso y deja
    en el log y en una captura la ventana activa, la barra de estado y las ventanas emergentes abiertas.
    '''
    def __init__(self, session, carpeta, pausa, paso_a_paso):
        self.session = session
        self.carpeta = carpeta
        self.pausa = pausa
        self.paso_a_paso = paso_a_paso
        self.numero = 0
        self.carpeta.mkdir(parents=True, exist_ok=True)

    def step(self, descripcion, accion):
        self.numero += 1
        if self.paso_a_paso:
            input(f"[Paso {self.numero:02d}] {descripcion} -> Enter para ejecutar...")
        else:
            time.sleep(self.pausa)
        accion()
        time.sleep(self.pausa)
        estado = main.sap_status(self.session)
        logger.info(f"[Paso {self.numero:02d}] {descripcion} | {estado}")
        for numero in range(1, 4):
            ventana = self.session.findById(f"wnd[{numero}]", False)
            if ventana is not None:
                logger.info(f"    Ventana emergente wnd[{numero}] '{ventana.Text}': {main.sap_window_texts(self.session, f'wnd[{numero}]', limite=40)}")
        self.capture(descripcion)

    def capture(self, descripcion):
        nombre = "".join(c if c.isalnum() else "_" for c in descripcion)[:60]
        ruta = self.carpeta / f"{self.numero:02d}_{nombre}.png"
        try:
            self.session.ActiveWindow.HardCopy(str(ruta), 2)
        except Exception as e:
            try:
                from PIL import ImageGrab
                ImageGrab.grab().save(ruta)
            except Exception as e2:
                logger.warning(f"    No fue posible guardar la captura '{ruta.name}': {e} | {e2}")
                return
        logger.info(f"    Captura: {ruta}")


def supervise_row(session, fila, numero, ingresar_sociedad, args):
    '''
    Pasos de main.script_3R para una fila, en el mismo orden y con los mismos valores, uno a uno y con captura. Después
    de ingresar los datos se pausa: Enter sigue con Grabar (F11) y Volver como el script; Ctrl+C detiene sin grabar.
    '''
    FECHA = fila["FECHA"]
    REFERENCIA = fila["REFERENCIA"]
    IMPORTE = fila["IMPORTE"]
    TEX = fila["TEX"]
    INDICADOR = fila["INDICADOR"]
    TEXTOREF = fila["TEXTOREF"]
    ORDEN = fila["ORDEN"]
    RETEIVA = fila["RETEIVA"]
    carpeta = CAPTURES_FOLDER_PATH / args.marca / f"{numero:02d}_{''.join(c if c.isalnum() else '_' for c in REFERENCIA)}"
    recorder = StepRecorder(session, carpeta, args.pausa, args.paso_a_paso)
    logger.info(f"[{HOJA}] Procesando fila {numero}: {FECHA, REFERENCIA, IMPORTE, TEX, INDICADOR, TEXTOREF, ORDEN, RETEIVA} | capturas en {carpeta}")

    def okcd_miro():
        session.findById("wnd[0]/tbar[0]/okcd").Text = "/NMIRO"

    def sociedad():
        session.findById("wnd[1]/usr/ctxtBKPF-BUKRS").Text = main.SAP_COMPANY_CODE

    def iva():
        session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_TOTAL/ssubHEADER_SCREEN:SAPLFDCB:0010/chkINVFO-XMWST").Selected = True

    def indicador():
        session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_TOTAL/ssubHEADER_SCREEN:SAPLFDCB:0010/cmbINVFO-MWSKZ").Key = INDICADOR

    def texto(id_campo, valor):
        def escribir():
            session.findById(id_campo).Text = valor
        return escribir

    recorder.step("okcd = /NMIRO", okcd_miro)
    recorder.step("wnd[0] Enter", lambda: session.findById("wnd[0]").SendVKey(0))
    if ingresar_sociedad and numero == 1:
        recorder.step(f"Sociedad (BKPF-BUKRS) = {main.SAP_COMPANY_CODE}", sociedad)
        recorder.step("wnd[1] btn[0]", lambda: session.findById("wnd[1]/tbar[0]/btn[0]").Press())
        ingresar_sociedad = False
    recorder.step(f"Fecha factura (INVFO-BLDAT) = {FECHA}", texto("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_TOTAL/ssubHEADER_SCREEN:SAPLFDCB:0010/ctxtINVFO-BLDAT", FECHA))
    recorder.step(f"Referencia (INVFO-XBLNR) = {REFERENCIA}", texto("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_TOTAL/ssubHEADER_SCREEN:SAPLFDCB:0010/txtINVFO-XBLNR", REFERENCIA))
    recorder.step(f"Importe (INVFO-WRBTR) = {IMPORTE}", texto("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_TOTAL/ssubHEADER_SCREEN:SAPLFDCB:0010/txtINVFO-WRBTR", IMPORTE))
    recorder.step("Calcular impuestos (INVFO-XMWST) = marcado", iva)
    recorder.step(f"Texto cabecera (INVFO-BKTXT) = {TEX}", texto("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_FI/ssubHEADER_SCREEN:SAPLFDCB:0150/txtINVFO-BKTXT", TEX))
    recorder.step("Pestaña Datos básicos (tabpHEADER_TOTAL)", lambda: session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_TOTAL").Select())
    recorder.step(f"Indicador de impuestos (INVFO-MWSKZ) = {INDICADOR}", indicador)
    recorder.step(f"Texto (INVFO-SGTXT) = {TEXTOREF}", texto("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_TOTAL/ssubHEADER_SCREEN:SAPLFDCB:0010/ctxtINVFO-SGTXT", TEXTOREF))
    recorder.step(f"Pedido (RM08M-EBELN) = {ORDEN}", texto("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/subITEMS:SAPLMR1M:6010/tabsITEMTAB/tabpITEMS_PO/ssubTABS:SAPLMR1M:6020/subREFERENZBELEG:SAPLMR1M:6211/ctxtRM08M-EBELN", ORDEN))
    recorder.step("wnd[0] Enter", lambda: session.findById("wnd[0]").SendVKey(0))
    recorder.step("wnd[1] Enter", lambda: session.findById("wnd[1]").SendVKey(0))
    recorder.step("wnd[0] F12", lambda: session.findById("wnd[0]").SendVKey(12))
    recorder.step("wnd[0] Enter", lambda: session.findById("wnd[0]").SendVKey(0))
    recorder.step("wnd[0] Enter", lambda: session.findById("wnd[0]").SendVKey(0))
    recorder.step("Pestaña Retenciones (tabpHEADER_WT)", lambda: session.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_WT").Select())
    recorder.step(f"Retención fila 2 (ACWT_ITEM-WT_WITHCD[1,1]) = {RETEIVA}", texto("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/tabsHEADER/tabpHEADER_WT/ssubHEADER_SCREEN:SAPLFDCB:0080/subSUB_WT:SAPLFWTD:0120/tblSAPLFWTDWT_DIALOG/ctxtACWT_ITEM-WT_WITHCD[1,1]", RETEIVA))
    logger.info(f"[{HOJA}] Fila {numero} ({REFERENCIA}): datos ingresados; script en pausa antes de Grabar (F11).")
    input(f"\nDatos de {REFERENCIA} ingresados en MIRO. Revisa SAP y pulsa Enter para seguir con Grabar (F11) y Volver como el script, o Ctrl+C para detener sin grabar...")
    recorder.step("wnd[0] F11 (Grabar)", lambda: session.findById("wnd[0]").SendVKey(11))
    estado = main.sap_row_result(session, HOJA, numero, referencia=REFERENCIA)
    recorder.step("Volver (tbar[0]/btn[3])", lambda: session.findById("wnd[0]/tbar[0]/btn[3]").Press())
    return ingresar_sociedad, estado


def load_rows(args):
    '''
    Filas de la hoja "plantilla script 3R" del archivo de prueba, filtradas por --referencias y --limite.
    '''
    import pandas as pd
    df = pd.read_excel(args.archivo, sheet_name=INPUT_SHEET, dtype=str).fillna("")
    if args.referencias:
        referencias = [r.strip() for r in args.referencias.split(",") if r.strip()]
        df = df[df["REFERENCIA"].isin(referencias)]
    if args.limite:
        df = df.head(args.limite)
    return df.reset_index(drop=True)


def parse_arguments():
    parser = argparse.ArgumentParser(description="Supervisión paso a paso del script 3R de causaciones en SAP (MIRO), con capturas de cada paso.")
    parser.add_argument("--archivo", default=str(INPUT_FILE_PATH), help="Excel de prueba con la hoja 'plantilla script 3R'.")
    parser.add_argument("--referencias", default="", help="Referencias a probar, separadas por coma (por defecto todas las del archivo).")
    parser.add_argument("--limite", type=int, default=1, help="Máximo de filas a probar (0 = todas). Por defecto 1.")
    parser.add_argument("--pausa", type=float, default=1.0, help="Segundos de espera antes y después de cada paso.")
    parser.add_argument("--paso-a-paso", action="store_true", help="Espera Enter en la consola antes de cada paso.")
    args = parser.parse_args()
    args.marca = datetime.now().strftime("%Y_%m_%d_%H_%M_%S")
    return args


def main_supervision():
    global logger
    args = parse_arguments()
    logger = main.setup_logging(LOGS_FOLDER_PATH, name=LOGGER_NAME)
    main.logger = logger
    exit_code = 0
    session = None
    resultados = []
    if not main.acquire_bots_lock():
        logger.error("Otra ejecución (orquestador u otro bot) tiene el lock; no se inicia la supervisión.")
        return 1
    try:
        df = load_rows(args)
        logger.info(f"Supervisión 3R | archivo: {args.archivo} | filas: {len(df)} | pausa: {args.pausa}s | paso a paso: {args.paso_a_paso}")
        if df.empty:
            logger.warning("No hay filas para probar con los filtros indicados.")
            return exit_code
        config = main.load_credentials()
        session = main.stablish_sap_connection()
        session.findById("wnd[0]").Maximize()
        session.findById("wnd[0]/usr/txtRSYST-BNAME").Text = config['SAP']['USER']
        session.findById("wnd[0]/usr/pwdRSYST-BCODE").Text = config['SAP']['PASSWORD']
        session.findById("wnd[0]").SendVKey(0)
        main.verify_sap_login(session)
        session.findById("wnd[0]").Maximize()
        ingresar_sociedad = True
        for indice, fila in df.iterrows():
            try:
                ingresar_sociedad, estado = supervise_row(session, fila, indice + 1, ingresar_sociedad, args)
                resultados.append((fila["REFERENCIA"], estado))
            except KeyboardInterrupt:
                logger.warning(f"[{HOJA}] Fila {indice + 1} ({fila['REFERENCIA']}): detenido por el usuario sin grabar | {main.sap_status(session)}")
                resultados.append((fila["REFERENCIA"], "Detenido por el usuario sin grabar"))
                session = None
                break
            except Exception as e:
                logger.error(f"[{HOJA}] Ocurrió un error en la fila {indice + 1}, ({fila['REFERENCIA']}) | {main.sap_status(session)}:\n\n {str(e)} \n\n", exc_info=True)
                resultados.append((fila["REFERENCIA"], f"ERROR: {e}"))
                exit_code = 1
    except Exception as e:
        logger.error(f"Ocurrió un error en la supervisión del script 3R:\n\n {str(e)} \n\n", exc_info=True)
        exit_code = 1
    finally:
        if session is not None:
            try:
                session.findById("wnd[0]/tbar[0]/okcd").Text = "/nex"
                session.findById("wnd[0]").sendVKey(0)
                logger.info("Sesión de SAP cerrada.")
            except Exception as e:
                logger.warning(f"No fue posible cerrar la sesión de SAP: {e}")
        main.release_bots_lock()
        for referencia, estado in resultados:
            logger.info(f"Resultado | {referencia} | {estado}")
        logger.info(f"Capturas de esta ejecución: {CAPTURES_FOLDER_PATH / args.marca}")
    return exit_code


if __name__ == "__main__":
    sys.exit(main_supervision())
