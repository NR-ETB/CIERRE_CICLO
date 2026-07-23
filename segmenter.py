"""Motor de segmentación para bases de órdenes en CSV o XLSX.

El módulo usa únicamente la biblioteca estándar de Python y procesa los
archivos por flujo. De esta manera puede trabajar con bases grandes sin cargar
la hoja completa en memoria.
"""

from __future__ import annotations

import csv
import hashlib
import json
import math
import os
import re
import unicodedata
from collections import Counter
from datetime import date, datetime, time, timedelta, timezone
from functools import lru_cache
from itertools import chain
from pathlib import Path
from typing import Callable, Iterable, Iterator
from xml.etree import ElementTree as ET
from zipfile import BadZipFile, ZipFile, is_zipfile


class ProcessingError(Exception):
    """Error de validación o procesamiento que puede mostrarse al usuario."""


ProgressCallback = Callable[[str, int, int | None, str], None]

CANONICAL_COLUMNS = (
    "FECHA_CREACION",
    "FECHA_MODIFICACION",
    "NUMERO_ORDEN",
    "ESTADO_ORDEN",
    "DESCRIPCION_TIPO_TRAMITE",
    "PRECIO_CON_IVA",
    "ID_CUENTA_FACTURACION",
    "FECHA_EJECUCION",
    "NOMBRE_ANT",
    "PRODUCTO_BUNDLE",
)

REQUIRED_COLUMNS = {
    "FECHA_CREACION",
    "FECHA_MODIFICACION",
    "ESTADO_ORDEN",
    "DESCRIPCION_TIPO_TRAMITE",
    "PRECIO_CON_IVA",
    "ID_CUENTA_FACTURACION",
    "FECHA_EJECUCION",
    "NOMBRE_ANT",
    "PRODUCTO_BUNDLE",
}

RETENTION_REQUIRED_COLUMNS = {
    "FECHA_CREACIONI",
    "DESCRIPCION",
    "FAMILIA_ACCION",
    "TECNOLOGIA",
}

INTENT_FILTER_REQUIRED_COLUMNS = {
    "CUENTA_FACTURACION",
    "MOTIVO",
}

EXCLUDED_CANCELLATION_REASON = "negacion contractual - no contactar"
BOGOTA_TIMEZONE = timezone(timedelta(hours=-5))
OUTPUT_SCHEMA_VERSION = 2

DATE_COLUMNS = {"FECHA_CREACION", "FECHA_MODIFICACION", "FECHA_EJECUCION"}

ORDER_OUTPUT_COLUMNS = (
    "SEGMENTO",
    "CAMPANAS",
    "DESCRIPCION_TIPO_TRAMITE",
    "ESTADO_ORDEN",
    "FECHA_CREACION",
    "FECHA_CREACION_MAS_1",
    "FECHA_MODIFICACION",
    "FECHA_EJECUCION",
    "NOMBRE_ANT",
    "PRODUCTO_BUNDLE",
    "PRECIO_CON_IVA",
    "ID_CUENTA_FACTURACION",
    "NUMERO_ORDEN",
)

RETENTION_OUTPUT_COLUMNS = (
    "SEGMENTO",
    "CAMPANAS",
    "NUMERO_RETENCION",
    "FAMILIA_ACCION",
    "DESCRIPCION",
    "TECNOLOGIA",
    "FECHA_CREACIONI",
    "FECHA_CREACION",
    "FECHA_EJECUCION",
    "CUENTA_FACTURACION",
)

# Alias conservado para integraciones que ya consumen el esquema de Órdenes.
OUTPUT_COLUMNS = ORDER_OUTPUT_COLUMNS

SEGMENT_ORDER = (
    "Cambio de Plan",
    "Traslado Exitoso",
    "Cancelación Completada",
    "Cancelación Pendiente",
)

RETENTION_SEGMENT_ORDER = ("Retenciones",)

CAMPAIGN_BY_SEGMENT = {
    "Retenciones": "Exp_Cierre_Ciclo_Retenciones",
    "Cancelación Pendiente": "Exp_Cierre_Ciclo_CancelacionPendiente",
    "Traslado Exitoso": "Exp_Cierre_Ciclo_Traslado",
    "Cancelación Completada": "Exp_Cierre_Ciclo_CancelacionCompletada",
    "Cambio de Plan": "Exp_Cierre_Ciclo_CambioPlan",
}

RULES = (
    {
        "segment": "Cambio de Plan",
        "description": "Cambio de Plan",
        "states": "Todos los estados",
        "detail": "Coincidencia exacta y FECHA_MODIFICACION del día de proceso en Bogotá.",
    },
    {
        "segment": "Traslado Exitoso",
        "description": "Traslado",
        "states": "RM-CA Exitoso",
        "detail": "Descripción Traslado, estado RM-CA Exitoso y FECHA_MODIFICACION del día.",
    },
    {
        "segment": "Cancelación Completada",
        "description": "Cancelación Voluntaria",
        "states": "Orden Completada / Aprovisionamiento Exitoso",
        "detail": "FECHA_EJECUCION del día y exclusión del motivo RF configurado.",
    },
    {
        "segment": "Cancelación Pendiente",
        "description": "Cancelación Voluntaria",
        "states": "Cancelación pendiente / Aprovisionamiento Pendiente",
        "detail": "FECHA_CREACION + 1 día debe coincidir con el día de proceso.",
    },
)

RETENTION_RULES = (
    {
        "segment": "Retenciones",
        "description": "Retenido",
        "states": "Cesión / Oferta / Suspensión · FTTH · FECHA_CREACIONI D-1",
        "detail": (
            "Solo aplica tecnología FTTH. Oferta y Cesión usan la fecha de corte "
            "como FECHA_EJECUCION; Suspensión conserva la ejecución real."
        ),
    },
)

_MAIN_NS = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
_DOC_REL_NS = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
_PKG_REL_NS = "{http://schemas.openxmlformats.org/package/2006/relationships}"
_CELL_REF_RE = re.compile(r"([A-Z]+)")
_DIMENSION_RE = re.compile(rb'<dimension\s+ref="[A-Z]+\d+:?[A-Z]*(\d+)?"')
_CANONICAL_DATETIME_RE = re.compile(r"\d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2}")


@lru_cache(maxsize=4096)
def _normalize_text_cached(text_value: str) -> str:
    decomposed = unicodedata.normalize("NFKD", text_value)
    without_accents = "".join(char for char in decomposed if not unicodedata.combining(char))
    return " ".join(without_accents.casefold().split())


def normalize_text(value: object) -> str:
    """Normaliza texto y reutiliza resultados frecuentes sin alterar el original."""

    return _normalize_text_cached("" if value is None else str(value))


def normalize_header(value: object) -> str:
    normalized = normalize_text(value).upper()
    return re.sub(r"[^A-Z0-9]+", "_", normalized).strip("_")


_HEADER_ALIASES_RAW = {
    "FECHA_CREACION": ("FECHA_CREACION", "FECHA DE CREACION", "FECHA CREACION"),
    "FECHA_MODIFICACION": ("FECHA_MODIFICACION", "FECHA DE MODIFICACION", "FECHA MODIFICACION"),
    "NUMERO_ORDEN": ("NUMERO_ORDEN", "NUMERO DE ORDEN", "ORDEN"),
    "ESTADO_ORDEN": ("ESTADO_ORDEN", "ESTADO DE ORDEN", "ESTADO"),
    "DESCRIPCION_TIPO_TRAMITE": (
        "DESCRIPCION_TIPO_TRAMITE",
        "DESCRIPCION TIPO TRAMITE",
        "DESCRIPCION DEL TIPO DE TRAMITE",
        "DESCRIPCION",
    ),
    "PRECIO_CON_IVA": ("PRECIO_CON_IVA", "PRECIO CON IVA"),
    "ID_CUENTA_FACTURACION": (
        "ID_CUENTA_FACTURACION",
        "ID CUENTA FACTURACION",
        "CUENTA_FACTURACION",
        "CUENTA FACTURACION",
    ),
    "FECHA_EJECUCION": ("FECHA_EJECUCION", "FECHA DE EJECUCION", "FECHA EJECUCION"),
    "NOMBRE_ANT": ("NOMBRE_ANT", "NOMBRE ANTERIOR", "NOMBRE ANT"),
    "PRODUCTO_BUNDLE": ("PRODUCTO_BUNDLE", "PRODUCTO BUNDLE"),
}

HEADER_ALIASES = {
    normalize_header(alias): canonical
    for canonical, aliases in _HEADER_ALIASES_RAW.items()
    for alias in aliases
}

_RETENTION_HEADER_ALIASES_RAW = {
    "FECHA_CREACIONI": (
        ("FECHA_CREACIONI", 0),
        ("FECHACREACIONI", 1),
        ("FECHA CREACIONI", 2),
    ),
    "FECHA_CREACION": (
        ("FECHA_CREACION", 0),
        ("FECHA CREACION", 1),
    ),
    "FECHA_EJECUCION": (
        ("FECHA_EJECUCION", 0),
        ("FECHA EJECUCION", 1),
        ("FECHA_MODIFICACION", 2),
        ("FECHA MODIFICACION", 3),
    ),
    "NUMERO_RETENCION": (
        ("NUMERO_RETENCION", 0),
        ("NUMERO RETENCION", 1),
    ),
    "CUENTA_FACTURACION": (
        ("CUENTA_FACTURACION", 0),
        ("CUENTA FACTURACION", 1),
    ),
    "DESCRIPCION": (("DESCRIPCION", 0),),
    "FAMILIA_ACCION": (
        ("FAMILIA_ACCION", 0),
        ("FAMILIA ACCION", 1),
    ),
    "TECNOLOGIA": (
        ("TECNOLOGIA_AGR", 0),
        ("TECNOLOGIA", 1),
        ("TECNOLOGIA_PL", 2),
    ),
    "MOTIVO": (
        ("MOTIVO", 0),
        ("MOTIVO_INTENCION", 1),
        ("MOTIVO INTENCION", 2),
    ),
}

RETENTION_HEADER_ALIASES: dict[str, tuple[str, int]] = {}
for _canonical, _aliases in _RETENTION_HEADER_ALIASES_RAW.items():
    for _alias, _priority in _aliases:
        _normalized_alias = normalize_header(_alias)
        _existing_alias = RETENTION_HEADER_ALIASES.get(_normalized_alias)
        if _existing_alias is None or _priority < _existing_alias[1]:
            RETENTION_HEADER_ALIASES[_normalized_alias] = (_canonical, _priority)


_INTENT_FILTER_HEADER_ALIASES_RAW = {
    "CUENTA_FACTURACION": (
        ("CUENTA_FACTURACION", 0),
        ("CUENTA FACTURACION", 1),
        ("ID_CUENTA_FACTURACION", 2),
        ("ID CUENTA FACTURACION", 3),
    ),
    "MOTIVO": (
        ("MOTIVO", 0),
        ("MOTIVO_INTENCION", 1),
        ("MOTIVO INTENCION", 2),
    ),
}

INTENT_FILTER_HEADER_ALIASES: dict[str, tuple[str, int]] = {}
for _canonical, _aliases in _INTENT_FILTER_HEADER_ALIASES_RAW.items():
    for _alias, _priority in _aliases:
        INTENT_FILTER_HEADER_ALIASES[normalize_header(_alias)] = (_canonical, _priority)


def canonical_header(value: object) -> str | None:
    return HEADER_ALIASES.get(normalize_header(value))


def _build_header_map(headers: list[str]) -> dict[str, int]:
    mapping: dict[str, int] = {}
    duplicates: set[str] = set()
    for index, header in enumerate(headers):
        canonical = canonical_header(header)
        if not canonical:
            continue
        if canonical in mapping:
            duplicates.add(canonical)
        else:
            mapping[canonical] = index
    if duplicates:
        duplicated = ", ".join(sorted(duplicates))
        raise ProcessingError(f"Hay columnas duplicadas o ambiguas: {duplicated}.")
    return mapping


def _validate_headers(header_map: dict[str, int]) -> None:
    missing = sorted(REQUIRED_COLUMNS - set(header_map))
    if missing:
        raise ProcessingError(
            "Faltan columnas obligatorias: " + ", ".join(missing) + "."
        )


def _build_retention_header_map(headers: list[str]) -> dict[str, int]:
    """Mapea la primera sección válida y prioriza TECNOLOGIA_AGR."""

    mapping: dict[str, int] = {}
    priorities: dict[str, int] = {}
    for index, header in enumerate(headers):
        match = RETENTION_HEADER_ALIASES.get(normalize_header(header))
        if not match:
            continue
        canonical, priority = match
        if canonical not in mapping or priority < priorities[canonical]:
            mapping[canonical] = index
            priorities[canonical] = priority
    return mapping


def _build_intent_filter_header_map(headers: list[str]) -> dict[str, int]:
    mapping: dict[str, int] = {}
    priorities: dict[str, int] = {}
    for index, header in enumerate(headers):
        match = INTENT_FILTER_HEADER_ALIASES.get(normalize_header(header))
        if not match:
            continue
        canonical, priority = match
        if canonical not in mapping or priority < priorities[canonical]:
            mapping[canonical] = index
            priorities[canonical] = priority
    return mapping


def _validate_intent_filter_headers(header_map: dict[str, int]) -> None:
    missing = sorted(INTENT_FILTER_REQUIRED_COLUMNS - set(header_map))
    if missing:
        raise ProcessingError(
            "Faltan columnas obligatorias en la base RF para el cruce: "
            + ", ".join(missing)
            + "."
        )


def _validate_retention_headers(header_map: dict[str, int]) -> None:
    missing = sorted(RETENTION_REQUIRED_COLUMNS - set(header_map))
    if missing:
        raise ProcessingError(
            "Faltan columnas obligatorias para Retenciones: " + ", ".join(missing) + "."
        )


def excel_serial_to_datetime(value: object) -> datetime | None:
    try:
        serial = float(str(value).strip())
    except (TypeError, ValueError):
        return None
    if not math.isfinite(serial) or serial < 0 or serial > 2_958_465:
        return None
    return datetime(1899, 12, 30) + timedelta(days=serial)


_DATE_FORMATS = (
    "%Y-%m-%d %H:%M:%S",
    "%Y-%m-%d %H:%M",
    "%Y-%m-%d",
    "%d/%m/%Y %H:%M:%S",
    "%d/%m/%Y %H:%M",
    "%d/%m/%Y",
    "%d-%m-%Y %H:%M:%S",
    "%d-%m-%Y %H:%M",
    "%d-%m-%Y",
    "%m/%d/%Y %H:%M:%S",
    "%m/%d/%Y %H:%M",
)


def parse_datetime(value: object) -> datetime | None:
    if value is None or value == "":
        return None
    if isinstance(value, datetime):
        return value.replace(tzinfo=None)
    if isinstance(value, date):
        return datetime.combine(value, time.min)

    raw = str(value).strip()
    if not raw:
        return None

    if re.fullmatch(r"\d+(?:\.\d+)?", raw):
        converted = excel_serial_to_datetime(raw)
        if converted:
            return converted

    iso_candidate = raw.replace("T", " ").rstrip("Z")
    try:
        return datetime.fromisoformat(iso_candidate).replace(tzinfo=None)
    except ValueError:
        pass

    for date_format in _DATE_FORMATS:
        try:
            return datetime.strptime(raw, date_format)
        except ValueError:
            continue
    return None


def format_datetime(value: object) -> str:
    if isinstance(value, str):
        stripped = value.strip()
        if _CANONICAL_DATETIME_RE.fullmatch(stripped):
            return stripped
    parsed = parse_datetime(value)
    if not parsed:
        return "" if value is None else str(value).strip()
    return parsed.strftime("%Y-%m-%d %H:%M:%S")


def clean_identifier(value: object) -> str:
    raw = "" if value is None else str(value).strip()
    if re.fullmatch(r"\d+\.0+", raw):
        return raw.split(".", 1)[0]
    return raw


def identifier_key(value: object) -> str:
    """Normaliza una cuenta para cruces sin modificar el valor exportado."""

    cleaned = clean_identifier(value)
    if re.fullmatch(r"\d+", cleaned):
        return cleaned.lstrip("0") or "0"
    return normalize_text(cleaned)


def parse_cutoff(value: str | datetime | date) -> datetime:
    parsed = parse_datetime(value)
    if not parsed:
        raise ProcessingError("La fecha de ejecución o corte no es válida.")
    return parsed


def bogota_today() -> date:
    """Devuelve el día operativo actual sin depender de la zona horaria del servidor."""

    return datetime.now(BOGOTA_TIMEZONE).date()


def parse_order_date(value: str | datetime | date | None = None) -> date:
    """Resuelve el día operativo de Órdenes; por defecto usa la fecha actual de Bogotá."""

    if value is None:
        return bogota_today()
    parsed = parse_datetime(value)
    if not parsed:
        raise ProcessingError("La fecha operativa de Órdenes no es válida.")
    return parsed.date()


def _notify(
    callback: ProgressCallback | None,
    phase: str,
    processed: int,
    total: int | None,
    message: str,
) -> None:
    if callback:
        callback(phase, processed, total, message)


def _detect_csv_format(path: Path) -> tuple[str, str]:
    with path.open("rb") as sample_file:
        sample_bytes = sample_file.read(131_072)
    encoding = "utf-8-sig"
    decoded = ""
    for candidate in ("utf-8-sig", "utf-8", "cp1252", "latin-1"):
        try:
            decoded = sample_bytes.decode(candidate)
            encoding = candidate
            break
        except UnicodeDecodeError:
            continue
    try:
        dialect = csv.Sniffer().sniff(decoded, delimiters=",;\t|")
        delimiter = dialect.delimiter
    except csv.Error:
        delimiter = ","
    return encoding, delimiter


def _iter_csv_rows(
    path: Path,
    metadata: dict[str, object],
    callback: ProgressCallback | None,
) -> Iterator[dict[str, str]]:
    encoding, delimiter = _detect_csv_format(path)
    metadata.update({"source_type": "CSV", "encoding": encoding, "delimiter": delimiter})
    with path.open("r", encoding=encoding, newline="", buffering=1024 * 1024) as csv_file:
        reader = csv.reader(csv_file, delimiter=delimiter)
        try:
            headers = next(reader)
        except StopIteration as exc:
            raise ProcessingError("El CSV está vacío.") from exc
        text_headers = [str(value) for value in headers]
        retention_map = _build_retention_header_map(text_headers)
        if RETENTION_REQUIRED_COLUMNS.issubset(retention_map):
            header_map = retention_map
            metadata["source_kind"] = "retentions"
        else:
            header_map = _build_header_map(text_headers)
            _validate_headers(header_map)
            metadata["source_kind"] = "orders"
        metadata["recognized_columns"] = sorted(header_map)
        for row_number, values in enumerate(reader, start=2):
            if not values or not any(str(value).strip() for value in values):
                continue
            if len(values) != len(headers):
                raise ProcessingError(
                    f"La fila {row_number:,} del CSV tiene {len(values)} columnas; "
                    f"se esperaban {len(headers)}. Revisa delimitadores o comillas."
                )
            row = {
                canonical: values[index].strip() if index < len(values) else ""
                for canonical, index in header_map.items()
            }
            if row_number % 10_000 == 0:
                _notify(callback, "processing", row_number - 1, None, "Procesando registros del CSV")
            yield row


def _load_shared_strings(archive: ZipFile, callback: ProgressCallback | None) -> list[str]:
    if "xl/sharedStrings.xml" not in archive.namelist():
        return []
    _notify(callback, "reading", 0, None, "Leyendo catálogo de textos del archivo XLSX")
    strings: list[str] = []
    with archive.open("xl/sharedStrings.xml") as stream:
        for _, element in ET.iterparse(stream, events=("end",)):
            if element.tag == f"{_MAIN_NS}si":
                strings.append("".join(node.text or "" for node in element.iter(f"{_MAIN_NS}t")))
                element.clear()
    return strings


def _workbook_sheets(archive: ZipFile) -> list[tuple[str, str]]:
    try:
        workbook_root = ET.fromstring(archive.read("xl/workbook.xml"))
        rels_root = ET.fromstring(archive.read("xl/_rels/workbook.xml.rels"))
    except KeyError as exc:
        raise ProcessingError("El archivo XLSX no contiene una estructura de libro válida.") from exc

    relationships = {
        relation.attrib["Id"]: relation.attrib["Target"]
        for relation in rels_root.findall(f"{_PKG_REL_NS}Relationship")
        if "Id" in relation.attrib and "Target" in relation.attrib
    }
    sheets: list[tuple[str, str]] = []
    for sheet in workbook_root.iter(f"{_MAIN_NS}sheet"):
        relation_id = sheet.attrib.get(f"{_DOC_REL_NS}id")
        target = relationships.get(relation_id or "")
        if not target or "worksheet" not in target:
            continue
        normalized = target.replace("\\", "/").lstrip("/")
        if not normalized.startswith("xl/"):
            normalized = f"xl/{normalized}"
        sheets.append((sheet.attrib.get("name", "Hoja"), normalized))
    return sheets


def _column_number(cell_reference: str) -> int:
    match = _CELL_REF_RE.match(cell_reference)
    if not match:
        return -1
    result = 0
    for char in match.group(1):
        result = result * 26 + ord(char) - 64
    return result - 1


def _read_xlsx_cell(cell: ET.Element, shared_strings: list[str]) -> str:
    cell_type = cell.attrib.get("t")
    if cell_type == "inlineStr":
        return "".join(node.text or "" for node in cell.iter(f"{_MAIN_NS}t"))
    value_node = cell.find(f"{_MAIN_NS}v")
    if value_node is None or value_node.text is None:
        return ""
    raw = value_node.text
    if cell_type == "s":
        try:
            return shared_strings[int(raw)]
        except (IndexError, ValueError) as exc:
            raise ProcessingError("El catálogo de textos del XLSX está dañado.") from exc
    if cell_type == "b":
        return "TRUE" if raw == "1" else "FALSE"
    return raw


def _iter_raw_xlsx_rows(
    archive: ZipFile,
    sheet_path: str,
    shared_strings: list[str],
    limit: int | None = None,
) -> Iterator[tuple[int, dict[int, str]]]:
    with archive.open(sheet_path) as stream:
        for _, row_element in ET.iterparse(stream, events=("end",)):
            if row_element.tag != f"{_MAIN_NS}row":
                continue
            row_number = int(row_element.attrib.get("r", "0"))
            values: dict[int, str] = {}
            for cell in row_element.findall(f"{_MAIN_NS}c"):
                index = _column_number(cell.attrib.get("r", ""))
                if index >= 0:
                    values[index] = _read_xlsx_cell(cell, shared_strings)
            yield row_number, values
            row_element.clear()
            if limit is not None and row_number >= limit:
                return


def _sheet_total_rows(archive: ZipFile, sheet_path: str) -> int | None:
    with archive.open(sheet_path) as stream:
        prefix = stream.read(16_384)
    match = re.search(rb'<dimension\s+ref="[A-Z]+\d+(?::[A-Z]+(\d+))?"', prefix)
    if not match or not match.group(1):
        return None
    return max(int(match.group(1)) - 1, 0)


def _select_sheet_and_header(
    archive: ZipFile,
    shared_strings: list[str],
) -> tuple[str, str, int, dict[str, int]]:
    best: tuple[int, str, str, int, dict[str, int]] | None = None
    for sheet_name, sheet_path in _workbook_sheets(archive):
        if sheet_path not in archive.namelist():
            continue
        for row_number, row_values in _iter_raw_xlsx_rows(archive, sheet_path, shared_strings, limit=20):
            if not row_values:
                continue
            last_index = max(row_values)
            headers = [row_values.get(index, "") for index in range(last_index + 1)]
            try:
                header_map = _build_header_map(headers)
            except ProcessingError:
                continue
            score = len(REQUIRED_COLUMNS.intersection(header_map))
            candidate = (score, sheet_name, sheet_path, row_number, header_map)
            if best is None or candidate[0] > best[0]:
                best = candidate
    if best is None:
        raise ProcessingError("No fue posible encontrar una hoja con encabezados válidos.")
    _, sheet_name, sheet_path, header_row, header_map = best
    _validate_headers(header_map)
    return sheet_name, sheet_path, header_row, header_map


def _select_retention_sheet_and_header(
    archive: ZipFile,
    shared_strings: list[str],
) -> tuple[str, str, int, dict[str, int]] | None:
    best: tuple[int, str, str, int, dict[str, int]] | None = None
    for sheet_name, sheet_path in _workbook_sheets(archive):
        if sheet_path not in archive.namelist():
            continue
        for row_number, row_values in _iter_raw_xlsx_rows(
            archive, sheet_path, shared_strings, limit=20
        ):
            if not row_values:
                continue
            last_index = max(row_values)
            headers = [row_values.get(index, "") for index in range(last_index + 1)]
            header_map = _build_retention_header_map(headers)
            score = len(RETENTION_REQUIRED_COLUMNS.intersection(header_map))
            candidate = (score, sheet_name, sheet_path, row_number, header_map)
            if best is None or candidate[0] > best[0]:
                best = candidate
    if best is None or best[0] < len(RETENTION_REQUIRED_COLUMNS):
        return None
    _, sheet_name, sheet_path, header_row, header_map = best
    _validate_retention_headers(header_map)
    return sheet_name, sheet_path, header_row, header_map


def _select_data_sheet_and_header(
    archive: ZipFile,
    shared_strings: list[str],
) -> tuple[str, str, str, int, dict[str, int]]:
    """Detecta Órdenes o Retenciones recorriendo cada cabecera XLSX una sola vez."""

    best_orders: tuple[int, str, str, int, dict[str, int]] | None = None
    best_retentions: tuple[int, str, str, int, dict[str, int]] | None = None
    archive_names = set(archive.namelist())
    for sheet_name, sheet_path in _workbook_sheets(archive):
        if sheet_path not in archive_names:
            continue
        for row_number, row_values in _iter_raw_xlsx_rows(
            archive, sheet_path, shared_strings, limit=20
        ):
            if not row_values:
                continue
            headers = [row_values.get(index, "") for index in range(max(row_values) + 1)]

            retention_map = _build_retention_header_map(headers)
            retention_score = len(RETENTION_REQUIRED_COLUMNS.intersection(retention_map))
            retention_candidate = (
                retention_score,
                sheet_name,
                sheet_path,
                row_number,
                retention_map,
            )
            if best_retentions is None or retention_score > best_retentions[0]:
                best_retentions = retention_candidate

            try:
                order_map = _build_header_map(headers)
            except ProcessingError:
                continue
            order_score = len(REQUIRED_COLUMNS.intersection(order_map))
            order_candidate = order_score, sheet_name, sheet_path, row_number, order_map
            if best_orders is None or order_score > best_orders[0]:
                best_orders = order_candidate

    if best_retentions and best_retentions[0] == len(RETENTION_REQUIRED_COLUMNS):
        _, sheet_name, sheet_path, header_row, header_map = best_retentions
        _validate_retention_headers(header_map)
        return "retentions", sheet_name, sheet_path, header_row, header_map
    if best_orders is None:
        raise ProcessingError("No fue posible encontrar una hoja con encabezados válidos.")
    _, sheet_name, sheet_path, header_row, header_map = best_orders
    _validate_headers(header_map)
    return "orders", sheet_name, sheet_path, header_row, header_map


def _select_intent_filter_sheet_and_header(
    archive: ZipFile,
    shared_strings: list[str],
) -> tuple[str, str, int, dict[str, int]]:
    best: tuple[int, str, str, int, dict[str, int]] | None = None
    for sheet_name, sheet_path in _workbook_sheets(archive):
        if sheet_path not in archive.namelist():
            continue
        for row_number, row_values in _iter_raw_xlsx_rows(
            archive, sheet_path, shared_strings, limit=20
        ):
            if not row_values:
                continue
            last_index = max(row_values)
            headers = [row_values.get(index, "") for index in range(last_index + 1)]
            header_map = _build_intent_filter_header_map(headers)
            score = len(INTENT_FILTER_REQUIRED_COLUMNS.intersection(header_map))
            candidate = (score, sheet_name, sheet_path, row_number, header_map)
            if best is None or candidate[0] > best[0]:
                best = candidate
    if best is None:
        raise ProcessingError("No fue posible encontrar encabezados válidos en la base RF.")
    _, sheet_name, sheet_path, header_row, header_map = best
    _validate_intent_filter_headers(header_map)
    return sheet_name, sheet_path, header_row, header_map


def _iter_intent_filter_rows(path: Path) -> Iterator[dict[str, str]]:
    extension = path.suffix.casefold()
    if extension == ".csv":
        encoding, delimiter = _detect_csv_format(path)
        with path.open("r", encoding=encoding, newline="", buffering=1024 * 1024) as csv_file:
            reader = csv.reader(csv_file, delimiter=delimiter)
            try:
                headers = next(reader)
            except StopIteration as exc:
                raise ProcessingError("La base RF está vacía.") from exc
            header_map = _build_intent_filter_header_map([str(value) for value in headers])
            _validate_intent_filter_headers(header_map)
            for row_number, values in enumerate(reader, start=2):
                if not values or not any(str(value).strip() for value in values):
                    continue
                if len(values) != len(headers):
                    raise ProcessingError(
                        f"La fila {row_number:,} de la base RF tiene {len(values)} columnas; "
                        f"se esperaban {len(headers)}. Revisa delimitadores o comillas."
                    )
                yield {
                    canonical: values[index].strip() if index < len(values) else ""
                    for canonical, index in header_map.items()
                }
        return

    if extension == ".xlsx":
        if not is_zipfile(path):
            raise ProcessingError("La base RF no es un XLSX válido.")
        try:
            with ZipFile(path) as archive:
                shared_strings = _load_shared_strings(archive, None)
                _, sheet_path, header_row, header_map = _select_intent_filter_sheet_and_header(
                    archive, shared_strings
                )
                for row_number, row_values in _iter_raw_xlsx_rows(
                    archive, sheet_path, shared_strings
                ):
                    if row_number <= header_row:
                        continue
                    row = {
                        canonical: row_values.get(index, "")
                        for canonical, index in header_map.items()
                    }
                    if any(str(value).strip() for value in row.values()):
                        yield row
        except BadZipFile as exc:
            raise ProcessingError("La base RF está dañada o incompleta.") from exc
        return

    raise ProcessingError("Formato no permitido para la base RF. Usa un archivo .csv o .xlsx.")


def _load_excluded_cancellation_accounts(path: Path) -> tuple[set[str], int]:
    if not path.is_file():
        raise ProcessingError("No se encontró la base RF para realizar el cruce.")
    accounts: set[str] = set()
    matching_rows = 0
    for row in _iter_intent_filter_rows(path):
        if normalize_text(row.get("MOTIVO")) != EXCLUDED_CANCELLATION_REASON:
            continue
        account = identifier_key(row.get("CUENTA_FACTURACION"))
        if account:
            accounts.add(account)
            matching_rows += 1
    return accounts, matching_rows


def _iter_xlsx_rows(
    path: Path,
    metadata: dict[str, object],
    callback: ProgressCallback | None,
) -> Iterator[dict[str, str]]:
    if not is_zipfile(path):
        raise ProcessingError("El archivo no es un XLSX válido.")
    try:
        with ZipFile(path) as archive:
            shared_strings = _load_shared_strings(archive, callback)
            source_kind, sheet_name, sheet_path, header_row, header_map = (
                _select_data_sheet_and_header(archive, shared_strings)
            )
            total_rows = _sheet_total_rows(archive, sheet_path)
            metadata.update(
                {
                    "source_type": "XLSX",
                    "source_kind": source_kind,
                    "source_sheet": sheet_name,
                    "total_rows": total_rows,
                    "recognized_columns": sorted(header_map),
                }
            )
            _notify(callback, "processing", 0, total_rows, f"Procesando la hoja {sheet_name}")
            processed = 0
            for row_number, row_values in _iter_raw_xlsx_rows(archive, sheet_path, shared_strings):
                if row_number <= header_row:
                    continue
                row = {
                    canonical: row_values.get(index, "")
                    for canonical, index in header_map.items()
                }
                if not any(str(value).strip() for value in row.values()):
                    continue
                processed += 1
                if processed % 10_000 == 0:
                    _notify(callback, "processing", processed, total_rows, "Aplicando reglas de segmentación")
                yield row
    except BadZipFile as exc:
        raise ProcessingError("El archivo XLSX está dañado o incompleto.") from exc


def _source_rows(
    path: Path,
    metadata: dict[str, object],
    callback: ProgressCallback | None,
) -> Iterable[dict[str, str]]:
    extension = path.suffix.casefold()
    if extension == ".csv":
        return _iter_csv_rows(path, metadata, callback)
    if extension == ".xlsx":
        return _iter_xlsx_rows(path, metadata, callback)
    raise ProcessingError("Formato no permitido. Usa un archivo .csv o .xlsx.")


def _retention_base_match(row: dict[str, str]) -> bool:
    family = normalize_text(row.get("FAMILIA_ACCION"))
    description = normalize_text(row.get("DESCRIPCION"))
    technology = normalize_text(row.get("TECNOLOGIA"))
    return (
        family in {"cesion", "oferta", "suspension"}
        and description == "retenido"
        and technology == "ftth"
    )


def _classify(
    row: dict[str, str],
    source_kind: str = "orders",
    cutoff: datetime | None = None,
) -> str | None:
    if source_kind == "retentions":
        if not _retention_base_match(row) or cutoff is None:
            return None
        creation = parse_datetime(row.get("FECHA_CREACIONI"))
        target_date = (cutoff - timedelta(days=1)).date()
        return "Retenciones" if creation and creation.date() == target_date else None

    description = normalize_text(row.get("DESCRIPCION_TIPO_TRAMITE"))
    state = normalize_text(row.get("ESTADO_ORDEN"))
    if description == "cambio de plan":
        return "Cambio de Plan"
    if description == "traslado" and state == "rm-ca exitoso":
        return "Traslado Exitoso"
    if description == "cancelacion voluntaria" and state in {
        "orden completada",
        "aprovisionamiento exitoso",
    }:
        return "Cancelación Completada"
    if description == "cancelacion voluntaria" and state in {
        "cancelacion pendiente",
        "aprovisionamiento pendiente",
    }:
        return "Cancelación Pendiente"
    return None


def _matches_order_date(
    row: dict[str, str],
    segment: str,
    processing_date: date,
) -> bool | None:
    """Aplica el campo de fecha diario propio de cada segmento de Órdenes."""

    if segment in {"Cambio de Plan", "Traslado Exitoso"}:
        candidate = parse_datetime(row.get("FECHA_MODIFICACION"))
    elif segment == "Cancelación Completada":
        candidate = parse_datetime(row.get("FECHA_EJECUCION"))
    elif segment == "Cancelación Pendiente":
        creation = parse_datetime(row.get("FECHA_CREACION"))
        candidate = creation + timedelta(days=1) if creation else None
    else:
        return False
    return candidate.date() == processing_date if candidate else None


def _output_row(
    row: dict[str, str],
    segment: str,
    cutoff: datetime | None,
) -> tuple[dict[str, str], bool | None]:
    if segment == "Retenciones":
        if cutoff is None:
            raise ProcessingError("Retenciones requiere una fecha de corte válida.")
        output = {column: "" for column in RETENTION_OUTPUT_COLUMNS}
        output.update(
            {
                "SEGMENTO": segment,
                "CAMPANAS": CAMPAIGN_BY_SEGMENT[segment],
                "NUMERO_RETENCION": clean_identifier(row.get("NUMERO_RETENCION")),
                "FAMILIA_ACCION": str(row.get("FAMILIA_ACCION", "")).strip(),
                "DESCRIPCION": str(row.get("DESCRIPCION", "")).strip(),
                "TECNOLOGIA": str(row.get("TECNOLOGIA", "")).strip(),
                "FECHA_CREACION": format_datetime(row.get("FECHA_CREACION")),
                "CUENTA_FACTURACION": clean_identifier(row.get("CUENTA_FACTURACION")),
            }
        )
        retention_creation = parse_datetime(row.get("FECHA_CREACIONI"))
        if retention_creation:
            output["FECHA_CREACIONI"] = retention_creation.strftime("%Y-%m-%d")
        elif row.get("FECHA_CREACIONI"):
            output["FECHA_CREACIONI"] = str(row.get("FECHA_CREACIONI", "")).strip()
        family = normalize_text(row.get("FAMILIA_ACCION"))
        if family in {"oferta", "cesion"}:
            output["FECHA_EJECUCION"] = cutoff.strftime("%Y-%m-%d %H:%M:%S")
        elif family == "suspension":
            output["FECHA_EJECUCION"] = format_datetime(row.get("FECHA_EJECUCION"))
        return output, None

    output = {column: "" for column in ORDER_OUTPUT_COLUMNS}
    output.update(
        {
            "SEGMENTO": segment,
            "CAMPANAS": CAMPAIGN_BY_SEGMENT[segment],
            "DESCRIPCION_TIPO_TRAMITE": str(row.get("DESCRIPCION_TIPO_TRAMITE", "")).strip(),
            "ESTADO_ORDEN": str(row.get("ESTADO_ORDEN", "")).strip(),
            "FECHA_CREACION": format_datetime(row.get("FECHA_CREACION")),
            "FECHA_MODIFICACION": format_datetime(row.get("FECHA_MODIFICACION")),
            "FECHA_EJECUCION": format_datetime(row.get("FECHA_EJECUCION")),
            "NOMBRE_ANT": str(row.get("NOMBRE_ANT", "")).strip(),
            "PRODUCTO_BUNDLE": str(row.get("PRODUCTO_BUNDLE", "")).strip(),
            "PRECIO_CON_IVA": str(row.get("PRECIO_CON_IVA", "")).strip(),
            "ID_CUENTA_FACTURACION": clean_identifier(row.get("ID_CUENTA_FACTURACION")),
            "NUMERO_ORDEN": clean_identifier(row.get("NUMERO_ORDEN")),
        }
    )
    pending_result: bool | None = None
    if segment == "Cancelación Pendiente":
        creation = parse_datetime(row.get("FECHA_CREACION"))
        if creation:
            creation_plus_one = creation + timedelta(days=1)
            pending_result = True
            output["FECHA_CREACION_MAS_1"] = creation_plus_one.strftime("%Y-%m-%d %H:%M:%S")
    return output, pending_result


def _update_row_digest(
    digest: "hashlib._Hash",
    row: dict[str, str],
    output_columns: tuple[str, ...],
) -> None:
    """Añade una fila al control de integridad sin ambigüedad entre columnas."""

    serialized = bytearray()
    for column in output_columns:
        encoded = str(row.get(column, "")).encode("utf-8")
        serialized.extend(len(encoded).to_bytes(8, "big"))
        serialized.extend(encoded)
    digest.update(serialized)


def _validate_output(
    path: Path,
    expected_counts: Counter[str],
    expected_total: int,
    expected_digest: str,
    output_columns: tuple[str, ...],
) -> str:
    actual_counts: Counter[str] = Counter()
    actual_total = 0
    actual_digest = hashlib.sha256()
    with path.open(
        "r", encoding="utf-8-sig", newline="", buffering=1024 * 1024
    ) as csv_file:
        reader = csv.DictReader(csv_file)
        if tuple(reader.fieldnames or ()) != output_columns:
            raise ProcessingError("La validación final detectó encabezados inesperados en el CSV.")
        for row in reader:
            actual_total += 1
            actual_counts[row.get("SEGMENTO", "")] += 1
            _update_row_digest(actual_digest, row, output_columns)
    if actual_total != expected_total or actual_counts != expected_counts:
        raise ProcessingError("La validación final detectó una diferencia en los conteos del CSV.")
    actual_hexdigest = actual_digest.hexdigest()
    if actual_hexdigest != expected_digest:
        raise ProcessingError("La validación final detectó una alteración en el contenido del CSV.")
    return actual_hexdigest


def process_file(
    input_path: str | Path,
    output_path: str | Path,
    cutoff: str | datetime | date | None = None,
    progress: ProgressCallback | None = None,
    intent_path: str | Path | None = None,
    order_date: str | datetime | date | None = None,
) -> dict[str, object]:
    """Procesa un CSV/XLSX y devuelve un resumen auditable."""

    source = Path(input_path)
    destination = Path(output_path)
    if not source.is_file():
        raise ProcessingError("No se encontró el archivo cargado.")
    destination.parent.mkdir(parents=True, exist_ok=True)
    temporary = destination.with_suffix(destination.suffix + ".tmp")

    metadata: dict[str, object] = {}
    segment_counts: Counter[str] = Counter()
    processed_rows = 0
    segmented_rows = 0
    pending_yes = 0
    pending_no = 0
    invalid_pending_dates = 0
    invalid_order_dates = 0
    invalid_retention_dates = 0
    excluded_order_date_rows = 0
    excluded_cancellation_rows = 0
    excluded_retention_rows = 0
    excluded_retention_direct_reason_rows = 0
    excluded_rf_rows = 0
    excluded_rf_accounts: set[str] = set()
    expected_digest = hashlib.sha256()
    output_digest = ""

    try:
        source_iterator = iter(_source_rows(source, metadata, progress))
        try:
            first_row = next(source_iterator)
            source_rows: Iterable[dict[str, str]] = chain((first_row,), source_iterator)
        except StopIteration:
            source_rows = ()
        source_kind = str(metadata.get("source_kind", "orders"))
        cutoff_datetime = parse_cutoff(cutoff) if source_kind == "retentions" else None
        order_target_date = parse_order_date(order_date) if source_kind == "orders" else None
        rf_source: Path | None = Path(intent_path) if intent_path is not None else None
        if rf_source is not None:
            excluded_rf_accounts, excluded_rf_rows = _load_excluded_cancellation_accounts(
                rf_source
            )
        output_columns = (
            RETENTION_OUTPUT_COLUMNS
            if source_kind == "retentions"
            else ORDER_OUTPUT_COLUMNS
        )
        with temporary.open(
            "w", encoding="utf-8-sig", newline="", buffering=1024 * 1024
        ) as output_file:
            writer = csv.DictWriter(
                output_file,
                fieldnames=output_columns,
                extrasaction="ignore",
            )
            writer.writeheader()
            for row in source_rows:
                processed_rows += 1
                if (
                    source_kind == "retentions"
                    and _retention_base_match(row)
                    and not parse_datetime(row.get("FECHA_CREACIONI"))
                ):
                    invalid_retention_dates += 1
                segment = _classify(row, source_kind, cutoff_datetime)
                if not segment:
                    continue
                if source_kind == "orders":
                    date_match = _matches_order_date(row, segment, order_target_date)
                    if date_match is None:
                        invalid_order_dates += 1
                        if segment == "Cancelación Pendiente":
                            invalid_pending_dates += 1
                        continue
                    if not date_match:
                        excluded_order_date_rows += 1
                        if segment == "Cancelación Pendiente":
                            pending_no += 1
                        continue
                    if segment == "Cancelación Pendiente":
                        pending_yes += 1
                if source_kind == "retentions" and (
                    normalize_text(row.get("MOTIVO")) == EXCLUDED_CANCELLATION_REASON
                    or identifier_key(row.get("CUENTA_FACTURACION"))
                    in excluded_rf_accounts
                ):
                    excluded_retention_rows += 1
                    if normalize_text(row.get("MOTIVO")) == EXCLUDED_CANCELLATION_REASON:
                        excluded_retention_direct_reason_rows += 1
                    continue
                if (
                    source_kind == "orders"
                    and segment in {"Cancelación Completada", "Cancelación Pendiente"}
                    and identifier_key(row.get("ID_CUENTA_FACTURACION"))
                    in excluded_rf_accounts
                ):
                    excluded_cancellation_rows += 1
                    continue
                output, pending_result = _output_row(row, segment, cutoff_datetime)
                if segment == "Cancelación Pendiente":
                    if pending_result is not True:
                        continue
                writer.writerow(output)
                _update_row_digest(expected_digest, output, output_columns)
                segmented_rows += 1
                segment_counts[segment] += 1

        _notify(progress, "validating", processed_rows, processed_rows, "Validando el CSV generado")
        output_digest = _validate_output(
            temporary,
            segment_counts,
            segmented_rows,
            expected_digest.hexdigest(),
            output_columns,
        )
        os.replace(temporary, destination)
    except Exception:
        temporary.unlink(missing_ok=True)
        raise

    warnings: list[str] = []
    if invalid_pending_dates:
        warnings.append(
            f"{invalid_pending_dates:,} cancelaciones pendientes tienen FECHA_CREACION inválida o vacía."
        )
    if invalid_order_dates:
        warnings.append(
            f"{invalid_order_dates:,} órdenes candidatas tienen inválida o vacía la fecha usada por su segmento."
        )
    if invalid_retention_dates:
        warnings.append(
            f"{invalid_retention_dates:,} candidatos de Retenciones tienen FECHA_CREACIONI inválida o vacía."
        )
    if source_kind == "orders" and intent_path is None:
        warnings.append(
            "No se proporcionó una base RF; no se aplicó la exclusión por MOTIVO a las cancelaciones voluntarias."
        )
    recognized_columns = set(metadata.get("recognized_columns", []))
    if (
        source_kind == "retentions"
        and intent_path is None
        and "MOTIVO" not in recognized_columns
    ):
        warnings.append(
            "La base de Retenciones no contiene MOTIVO y no se proporcionó una base RF; "
            "no se aplicó la exclusión de Negación contractual - No contactar."
        )
    if segmented_rows == 0:
        warnings.append("Ningún registro coincidió con las reglas configuradas.")

    source_kind = str(metadata.get("source_kind", "orders"))
    active_segments = RETENTION_SEGMENT_ORDER if source_kind == "retentions" else SEGMENT_ORDER
    active_rules = RETENTION_RULES if source_kind == "retentions" else RULES
    ordered_counts = {
        segment: int(segment_counts.get(segment, 0)) for segment in active_segments
    }
    retention_target_date = (
        (cutoff_datetime - timedelta(days=1)).date().isoformat()
        if cutoff_datetime is not None
        else None
    )
    summary: dict[str, object] = {
        "source_file": source.name,
        "source_type": metadata.get("source_type", source.suffix.lstrip(".").upper()),
        "source_kind": source_kind,
        "source_sheet": metadata.get("source_sheet"),
        "output_schema_version": OUTPUT_SCHEMA_VERSION,
        "cutoff": cutoff_datetime.strftime("%Y-%m-%d %H:%M:%S") if cutoff_datetime else None,
        "order_target_date": order_target_date.isoformat() if order_target_date else None,
        "processed_rows": processed_rows,
        "segmented_rows": segmented_rows,
        "ignored_rows": processed_rows - segmented_rows,
        "segment_counts": ordered_counts,
        "pending_eligible": pending_yes,
        "pending_not_eligible": pending_no,
        "invalid_pending_dates": invalid_pending_dates,
        "invalid_order_dates": invalid_order_dates,
        "excluded_order_date_rows": excluded_order_date_rows,
        "invalid_retention_dates": invalid_retention_dates,
        "retention_target_date": retention_target_date,
        "retention_matches": int(segment_counts.get("Retenciones", 0)),
        "rf_source_file": Path(intent_path).name if intent_path is not None else None,
        "rf_filter_applied": intent_path is not None,
        "rf_excluded_reason_rows": excluded_rf_rows,
        "rf_excluded_accounts": len(excluded_rf_accounts),
        "excluded_cancellation_rows": excluded_cancellation_rows,
        "excluded_retention_rows": excluded_retention_rows,
        "excluded_retention_direct_reason_rows": excluded_retention_direct_reason_rows,
        "retention_motive_filter_applied": (
            source_kind == "retentions"
            and (intent_path is not None or "MOTIVO" in recognized_columns)
        ),
        "warnings": warnings,
        "rules": list(active_rules),
        "recognized_columns": metadata.get("recognized_columns", []),
        "output_columns": list(output_columns),
        "validation": "OK",
        "row_content_sha256": output_digest,
        "output_file": destination.name,
    }
    _notify(progress, "completed", processed_rows, processed_rows, "Segmentación completada")
    return summary


def save_summary(summary: dict[str, object], path: str | Path) -> None:
    Path(path).write_text(json.dumps(summary, ensure_ascii=False, indent=2), encoding="utf-8")
