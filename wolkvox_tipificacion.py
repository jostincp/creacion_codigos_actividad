"""
Script de creación de códigos de tipificación en Wolkvox.

Funciones principales:
- Lee el archivo Excel `plantilla_tipificacion.xlsx` (primera fila = nombres de parámetros).
- Interfaz por consola guiada (solicita servidor de 4 dígitos y token).
- Dos modos de operación:
  * Inserción unitaria (valida un registro por ejecución y avanza sin repetir).
  * Inserción masiva (procesa todos los registros restantes con progreso visible).
- Sistema de logs:
  * Mantiene un único archivo de log durante la ejecución.
  * Acumula logs en la misma ejecución; crea un nuevo documento solo al finalizar o si reinicia/cancela.
- Persistencia de progreso para no repetir registros entre ejecuciones.

Requisitos de librerías:
- requests (HTTP API)
- openpyxl (Lectura Excel)

Instalación (si es necesario):
  pip install requests openpyxl

Uso:
  - Coloque este script en el mismo directorio del archivo `plantilla_tipificacion.xlsx`.
  - Ejecútelo con Python:
      python wolkvox_tipificacion.py

Documentación de API:
  https://developers.wolkvox.com/es-apis-v2/3-creacion-de-codigos-actividad/
"""

from __future__ import annotations

import json
import logging
import os
import sys
import time
from datetime import datetime
from typing import Any, Dict, List, Tuple
import hashlib

try:
    import requests
except ImportError:
    print("Error: falta la librería 'requests'. Instale con: pip install requests")
    sys.exit(1)

try:
    from openpyxl import load_workbook
except ImportError:
    print("Error: falta la librería 'openpyxl'. Instale con: pip install openpyxl")
    sys.exit(1)


# Constantes y rutas
EXCEL_FILENAME = "plantilla_tipificacion.xlsx"
PROGRESS_FILE = ".progress_tipificacion.json"
LOGS_DIR = "logs"

# Campos esperados por la API
REQUIRED_FIELDS = [
    "type_code",
    "cod_act",
    "description_cod_act",
    "hit",
    "rpc",
    "chat",
    "studio",
    "voice",
    "interactions",
]


class ExcelLogWriter:
    """Escritor de logs en Excel por sesión.

    Crea un archivo .xlsx en logs/ por cada ejecución
    y agrega filas con: timestamp, cod_act, description_cod_act,
    result, message, http_status, api_code.
    """

    def __init__(self) -> None:
        from openpyxl import Workbook

        os.makedirs(LOGS_DIR, exist_ok=True)
        session_id = datetime.now().strftime("%Y%m%d_%H%M%S")
        self.path = os.path.join(LOGS_DIR, f"tipificacion_{session_id}.xlsx")

        self.wb = Workbook()
        self.ws = self.wb.active
        self.ws.title = "logs"
        self.ws.append([
            "timestamp",
            "cod_act",
            "description_cod_act",
            "result",
            "message",
            "http_status",
            "api_code",
        ])
        self.wb.save(self.path)

    def append(self, cod_act: str, description: str, result: str, message: str, http_status: Any, api_code: Any) -> None:
        ts = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        self.ws.append([ts, cod_act, description, result, message, http_status, api_code])
        # Guardar en cada inserción para asegurar persistencia durante la ejecución
        self.wb.save(self.path)


def setup_logging() -> Tuple[logging.Logger, ExcelLogWriter]:
    """Configura logger de consola y ExcelLogWriter.

    Retorna (logger_consola, excel_log_writer).
    """
    logger = logging.getLogger("tipificacion")
    logger.setLevel(logging.INFO)
    logger.handlers.clear()

    ch = logging.StreamHandler(sys.stdout)
    ch.setLevel(logging.INFO)
    formatter = logging.Formatter(
        fmt="%(asctime)s | %(levelname)s | %(message)s",
        datefmt="%Y-%m-%d %H:%M:%S",
    )
    ch.setFormatter(formatter)
    logger.addHandler(ch)

    excel_logger = ExcelLogWriter()
    return logger, excel_logger


def compute_file_signature(file_path: str) -> str:
    """Calcula un hash SHA256 del archivo para detectar cambios entre ejecuciones."""
    hasher = hashlib.sha256()
    with open(file_path, "rb") as f:
        for chunk in iter(lambda: f.read(8192), b""):
            hasher.update(chunk)
    return hasher.hexdigest()


def load_excel_rows(file_path: str, logger: logging.Logger) -> List[Dict[str, Any]]:
    """Lee el archivo Excel y retorna una lista de filas como dicts.

    La primera fila se toma como encabezados.
    """
    if not os.path.exists(file_path):
        logger.error(f"No se encontró el archivo Excel: {file_path}")
        raise FileNotFoundError(file_path)

    wb = load_workbook(filename=file_path)
    ws = wb.active

    headers: List[str] = []
    rows: List[Dict[str, Any]] = []

    first_row = True
    for row in ws.iter_rows(values_only=True):
        if first_row:
            headers = [str(h).strip() if h is not None else "" for h in row]
            first_row = False
            continue
        values = list(row)
        record: Dict[str, Any] = {}
        for i, header in enumerate(headers):
            record[header] = values[i] if i < len(values) else None
        rows.append(record)

    return rows


def validate_headers(rows: List[Dict[str, Any]]) -> Tuple[bool, List[str]]:
    """Valida que los encabezados requeridos estén presentes."""
    if not rows:
        return False, REQUIRED_FIELDS
    headers_present = set(rows[0].keys())
    missing = [f for f in REQUIRED_FIELDS if f not in headers_present]
    return len(missing) == 0, missing


def normalize_yes_no(value: Any) -> str:
    """Normaliza valores a 'yes'/'no' aceptando múltiples formas."""
    if value is None:
        return "no"  # por defecto
    s = str(value).strip().lower()
    if s in {"yes", "si", "sí", "true", "1", "y"}:
        return "yes"
    if s in {"no", "false", "0", "n"}:
        return "no"
    # Si viene cualquier otra cosa, mantener tal cual pero avisar
    return s


def build_payload(record: Dict[str, Any]) -> Dict[str, Any]:
    """Construye el payload conforme a la API."""
    payload = {
        "type_code": str(record.get("type_code", "")).strip(),
        "cod_act": str(record.get("cod_act", "")).strip(),
        "description_cod_act": str(record.get("description_cod_act", "")).strip(),
        "hit": normalize_yes_no(record.get("hit")),
        "rpc": normalize_yes_no(record.get("rpc")),
        "chat": normalize_yes_no(record.get("chat")),
        "studio": normalize_yes_no(record.get("studio")),
        "voice": normalize_yes_no(record.get("voice")),
        "interactions": normalize_yes_no(record.get("interactions")),
    }
    return payload


def api_create_cod_act(server_code: str, token: str, payload: Dict[str, Any]) -> Tuple[int, Dict[str, Any]]:
    """Llama a la API de Wolkvox para crear el código de actividad.

    Retorna (status_code_http, response_json_dict).
    """
    url = f"https://wv{server_code}.wolkvox.com/api/v2/configuration.php?api=create_cod_act"
    headers = {
        "wolkvox_server": server_code,
        "wolkvox-token": token,
        "Content-Type": "application/json",
    }
    try:
        resp = requests.post(url, headers=headers, json=payload, timeout=30)
        try:
            data = resp.json()
        except ValueError:
            data = {"raw": resp.text}
        return resp.status_code, data
    except requests.RequestException as e:
        return 0, {"error": str(e)}


def is_already_exists(status: int, data: Any) -> bool:
    """Detecta si la respuesta indica que el código ya existe.

    Caso especial: HTTP 404 con mensaje que contenga 'already exists'.
    """
    if status != 404:
        return False
    try:
        if isinstance(data, dict):
            msg = str(data.get("msg") or "").lower()
            err = str(data.get("error") or "").lower()
            if "already exists" in msg or "already exists" in err:
                return True
        else:
            s = str(data).lower()
            return "already exists" in s
    except Exception:
        return False
    return False


def read_progress(progress_path: str, file_sig: str) -> int:
    """Lee el índice del siguiente registro a procesar desde el archivo de progreso.

    Si el archivo Excel cambió (firma distinta), reinicia el progreso a 0.
    """
    if not os.path.exists(progress_path):
        return 0
    try:
        with open(progress_path, "r", encoding="utf-8") as f:
            data = json.load(f)
        if data.get("file_signature") != file_sig:
            return 0
        idx = int(data.get("next_index", 0))
        return idx if idx >= 0 else 0
    except Exception:
        return 0


def write_progress(progress_path: str, next_index: int, file_sig: str) -> None:
    """Escribe el progreso al archivo JSON."""
    data = {"next_index": next_index, "file_signature": file_sig}
    with open(progress_path, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)


def prompt_server_code() -> str:
    """Solicita y valida el número de servidor (4 dígitos)."""
    while True:
        s = input("Ingrese el número de servidor (4 dígitos, ej: 0067): ").strip()
        if len(s) == 4 and s.isdigit():
            return s
        print("Formato inválido. Debe ser exactamente 4 dígitos (ej: 0067).")


def prompt_token() -> str:
    """Solicita el token de autenticación."""
    while True:
        t = input("Ingrese el wolkvox-token: ").strip()
        if t:
            return t
        print("El token no puede estar vacío.")


def prompt_operation_mode() -> str:
    """Solicita el modo de operación (unitaria o masiva)."""
    print("\nSeleccione el modo de operación:")
    print("  1) Inserción unitaria (validación)")
    print("  2) Inserción masiva (todos los restantes)")
    while True:
        choice = input("Opción (1/2): ").strip()
        if choice in {"1", "2"}:
            return "unit" if choice == "1" else "bulk"
        print("Opción inválida. Escriba 1 o 2.")


def preview_rows(rows: List[Dict[str, Any]], max_rows: int = 3) -> None:
    """Muestra por consola los encabezados y las primeras filas del Excel."""
    if not rows:
        print("No hay filas de datos en el Excel.")
        return
    headers = list(rows[0].keys())
    print("\nEncabezados detectados:")
    print(", ".join(headers))
    print("\nPrimeras filas:")
    for i, r in enumerate(rows[:max_rows], start=1):
        print(f"[{i}] " + ", ".join(f"{k}={r.get(k)!r}" for k in headers))


def process_unit(logger: logging.Logger, excel_log: ExcelLogWriter, server: str, token: str, rows: List[Dict[str, Any]], next_index: int, progress_path: str, file_sig: str) -> int:
    """Procesa una inserción unitaria. Retorna el nuevo next_index.

    Agrega log a Excel en cada intento.
    """
    total = len(rows)
    if next_index >= total:
        logger.info("No hay registros restantes para insertar.")
        return next_index

    record = rows[next_index]
    payload = build_payload(record)
    logger.info(f"[Unitario] Procesando índice {next_index+1}/{total} | cod_act={payload.get('cod_act')!r}")
    status, data = api_create_cod_act(server, token, payload)

    # Preparar valores para Excel log
    cod_act = payload.get("cod_act", "")
    description = payload.get("description_cod_act", "")
    api_code = None
    message = None
    if isinstance(data, dict):
        api_code = data.get("code")
        message = data.get("msg") or json.dumps(data, ensure_ascii=False)
    else:
        message = str(data)

    if status == 201 and (isinstance(api_code, (int, str)) and str(api_code) == "201"):
        logger.info(f"Éxito (HTTP {status}) | Respuesta: {data}")
        excel_log.append(cod_act, description, "success", message or "", status, api_code)
        next_index += 1  # Avanza solo si fue exitoso para evitar duplicados
    elif is_already_exists(status, data):
        logger.warning("El código ya existe. Se omite y se avanza al siguiente registro.")
        excel_log.append(cod_act, description, "skipped (already exists)", message or "", status, api_code)
        next_index += 1
    else:
        logger.error(f"Fallo (HTTP {status}) | Respuesta: {data}")
        excel_log.append(cod_act, description, "error", message or "", status, api_code)
        logger.info("No se avanza el índice para permitir reintento en la siguiente ejecución.")

    write_progress(progress_path, next_index, file_sig)
    return next_index


def confirm_ready_for_bulk() -> bool:
    """Confirma con el usuario que la validación unitaria fue correcta antes de masivo."""
    print("\nAntes de la inserción masiva, confirme que la validación unitaria fue exitosa.")
    while True:
        ans = input("¿Confirmas que la validación fue correcta? (s/n): ").strip().lower()
        if ans in {"s", "si", "sí"}:
            return True
        if ans in {"n", "no"}:
            return False
        print("Respuesta inválida. Escriba 's' o 'n'.")


def process_bulk(logger: logging.Logger, excel_log: ExcelLogWriter, server: str, token: str, rows: List[Dict[str, Any]], next_index: int, progress_path: str, file_sig: str) -> int:
    """Procesa inserción masiva desde next_index hasta el final. Retorna el nuevo next_index."""
    total = len(rows)
    if next_index >= total:
        logger.info("No hay registros restantes para insertar.")
        return next_index

    logger.info(f"Inicio inserción masiva. Registros a procesar: {total - next_index}")
    start = next_index
    for i in range(start, total):
        record = rows[i]
        payload = build_payload(record)
        # Progreso visible
        msg = f"[Masivo] {i+1}/{total} ({round((i+1)/total*100, 2)}%) | cod_act={payload.get('cod_act')!r}"
        print(msg)
        logger.info(msg)

        status, data = api_create_cod_act(server, token, payload)
        cod_act = payload.get("cod_act", "")
        description = payload.get("description_cod_act", "")
        api_code = data.get("code") if isinstance(data, dict) else None
        message = (data.get("msg") if isinstance(data, dict) else None) or json.dumps(data, ensure_ascii=False)

        if status == 201 and (isinstance(api_code, (int, str)) and str(api_code) == "201"):
            logger.info(f"Éxito (HTTP {status}) | Respuesta: {data}")
            excel_log.append(cod_act, description, "success", message or "", status, api_code)
            next_index = i + 1
            write_progress(progress_path, next_index, file_sig)
        elif is_already_exists(status, data):
            logger.warning("El código ya existe. Se omite y se avanza al siguiente registro.")
            excel_log.append(cod_act, description, "skipped (already exists)", message or "", status, api_code)
            next_index = i + 1
            write_progress(progress_path, next_index, file_sig)
        else:
            logger.error(f"Fallo (HTTP {status}) | Respuesta: {data}")
            excel_log.append(cod_act, description, "error", message or "", status, api_code)
            # Continuar con el siguiente, pero mantener progreso en el último exitoso
            continue

    logger.info("Inserción masiva completada.")
    return next_index


def main() -> None:
    logger, excel_log = setup_logging()
    logger.info("Inicializando script de tipificación Wolkvox.")
    logger.info(f"Log Excel de esta ejecución: {excel_log.path}")

    # 1) Carga de Excel
    try:
        rows = load_excel_rows(EXCEL_FILENAME, logger)
    except Exception as e:
        logger.exception("Error al leer el Excel.")
        print("Revise que el archivo 'plantilla_tipificacion.xlsx' exista y sea válido.")
        return

    # Vista previa de encabezados y primeras filas
    preview_rows(rows, max_rows=3)

    # Validar encabezados
    ok, missing = validate_headers(rows)
    if not ok:
        logger.error(f"Encabezados faltantes en el Excel: {missing}")
        print("Error: faltan columnas requeridas en el Excel:")
        for m in missing:
            print(f"  - {m}")
        return

    # 2) Interfaz de usuario: solicitar servidor y token
    print("\nConfiguración de conexión:")
    server = prompt_server_code()
    token = prompt_token()

    # Progreso persistente (no repetir registros entre ejecuciones)
    file_sig = compute_file_signature(EXCEL_FILENAME)
    progress_path = os.path.join(os.getcwd(), PROGRESS_FILE)
    next_index = read_progress(progress_path, file_sig)
    logger.info(f"Progreso actual: siguiente índice a procesar = {next_index}")

    # 3) Bucle de menú de operación
    try:
        while True:
            mode = prompt_operation_mode()
            if mode == "unit":
                logger.info("Modo: Inserción unitaria (validación)")
                # Bucle interactivo de inserción unitaria
                while True:
                    next_index = process_unit(logger, excel_log, server, token, rows, next_index, progress_path, file_sig)
                    logger.info(f"Estado actual. Próximo índice: {next_index}")
                    # Si no quedan registros, salir al menú
                    if next_index >= len(rows):
                        print("No hay más registros para procesar.")
                        break
                    # Preguntar qué hacer
                    print("\n¿Qué deseas hacer ahora?")
                    print("  s) Insertar el siguiente registro")
                    print("  m) Volver al menú principal")
                    print("  x) Salir del script")
                    choice = input("Opción (s/m/x): ").strip().lower()
                    if choice == "s":
                        continue
                    elif choice == "m":
                        break
                    elif choice == "x":
                        logger.info("Salida solicitada por el usuario.")
                        return
                    else:
                        print("Opción inválida. Volviendo al menú principal.")
                        break
            else:
                logger.info("Modo: Inserción masiva")
                if not confirm_ready_for_bulk():
                    logger.info("Usuario no confirmó la validación. Se cancela inserción masiva.")
                    print("Inserción masiva cancelada por el usuario.")
                    # Volver al menú
                    continue
                next_index = process_bulk(logger, excel_log, server, token, rows, next_index, progress_path, file_sig)
                logger.info(f"Proceso masivo finalizado. Próximo índice: {next_index}")
                print("Inserción masiva completada. El script finaliza automáticamente.")
                return
    except KeyboardInterrupt:
        logger.warning("Ejecución cancelada por el usuario.")
        print("Ejecución cancelada por el usuario.")
        return
    except Exception as e:
        logger.exception("Error inesperado durante la ejecución.")
        print("Ocurrió un error inesperado. Revise el log para más detalles.")
        return


if __name__ == "__main__":
    main()