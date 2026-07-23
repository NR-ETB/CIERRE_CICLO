"""Servidor web local del Segmentador de Órdenes."""

from __future__ import annotations

import argparse
import base64
import hmac
import json
import logging
import mimetypes
import os
import re
import secrets
import shutil
import threading
import traceback
import urllib.parse
import webbrowser
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime, timedelta
from http import HTTPStatus
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path

from segmenter import OUTPUT_SCHEMA_VERSION, ProcessingError, process_file, save_summary


BASE_DIR = Path(__file__).resolve().parent
STATIC_DIR = BASE_DIR / "static"
JOBS_DIR = BASE_DIR / "instance" / "jobs"
MAX_UPLOAD_BYTES = 2 * 1024 * 1024 * 1024
MAX_TOTAL_UPLOAD_BYTES = MAX_UPLOAD_BYTES * 2
RETENTION_HOURS = 24
ALLOWED_EXTENSIONS = {".csv", ".xlsx"}


def _environment_flag(name: str, default: bool = False) -> bool:
    value = os.getenv(name)
    if value is None:
        return default
    return value.strip().casefold() in {"1", "true", "yes", "si", "sí", "on"}


APP_USERNAME = os.getenv("APP_USERNAME", "").strip()
APP_PASSWORD = os.getenv("APP_PASSWORD", "")
AUTH_REQUIRED = _environment_flag("APP_REQUIRE_AUTH")
if AUTH_REQUIRED and (not APP_USERNAME or not APP_PASSWORD):
    raise RuntimeError(
        "APP_REQUIRE_AUTH está activo, pero faltan APP_USERNAME o APP_PASSWORD."
    )
AUTH_ENABLED = bool(APP_USERNAME and APP_PASSWORD)

JOBS: dict[str, dict[str, object]] = {}
JOBS_LOCK = threading.Lock()
EXECUTOR = ThreadPoolExecutor(max_workers=1, thread_name_prefix="segmentador")

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s %(levelname)s %(message)s",
)
LOGGER = logging.getLogger("segmentador")


def _public_job(job: dict[str, object]) -> dict[str, object]:
    blocked = {"input_path", "rf_path", "output_path", "job_dir"}
    return {key: value for key, value in job.items() if key not in blocked}


def _update_job(job_id: str, **changes: object) -> None:
    with JOBS_LOCK:
        if job_id in JOBS:
            JOBS[job_id].update(changes)


def _load_completed_job(job_id: str) -> dict[str, object] | None:
    if not re.fullmatch(r"[0-9a-f]{16}", job_id):
        return None
    summary_path = JOBS_DIR / job_id / "resumen.json"
    output_path = JOBS_DIR / job_id / "datos_segmentados.csv"
    if not summary_path.is_file() or not output_path.is_file():
        return None
    try:
        summary = json.loads(summary_path.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError):
        return None
    if summary.get("output_schema_version") != OUTPUT_SCHEMA_VERSION:
        return None
    return {
        "id": job_id,
        "status": "completed",
        "phase": "completed",
        "percent": 100,
        "message": "Segmentación completada",
        "summary": summary,
        "download_url": f"/api/jobs/{job_id}/download",
        "output_path": str(output_path),
        "job_dir": str(summary_path.parent),
    }


def get_job(job_id: str) -> dict[str, object] | None:
    with JOBS_LOCK:
        job = JOBS.get(job_id)
        if job:
            return dict(job)
    completed = _load_completed_job(job_id)
    if completed:
        with JOBS_LOCK:
            JOBS[job_id] = completed
        return dict(completed)
    return None


def _cleanup_old_jobs() -> None:
    JOBS_DIR.mkdir(parents=True, exist_ok=True)
    threshold = datetime.now() - timedelta(hours=RETENTION_HOURS)
    for child in JOBS_DIR.iterdir():
        if not child.is_dir() or not re.fullmatch(r"[0-9a-f]{16}", child.name):
            continue
        try:
            modified = datetime.fromtimestamp(child.stat().st_mtime)
            resolved = child.resolve()
            if modified < threshold and resolved.parent == JOBS_DIR.resolve():
                shutil.rmtree(resolved)
                with JOBS_LOCK:
                    JOBS.pop(child.name, None)
        except OSError:
            LOGGER.warning("No fue posible limpiar el trabajo temporal %s", child.name)


def _run_job(
    job_id: str,
    input_path: Path,
    cutoff: str,
    original_name: str,
    rf_path: Path | None = None,
    original_rf_name: str | None = None,
) -> None:
    job_dir = input_path.parent
    output_path = job_dir / "datos_segmentados.csv"
    summary_path = job_dir / "resumen.json"

    def progress(phase: str, processed: int, total: int | None, message: str) -> None:
        if phase == "reading":
            percent = 5
        elif phase == "validating":
            percent = 96
        elif phase == "completed":
            percent = 100
        elif total:
            percent = min(95, max(8, int((processed / max(total, 1)) * 87) + 8))
        else:
            percent = 15
        _update_job(
            job_id,
            status="processing",
            phase=phase,
            processed_rows=processed,
            total_rows=total,
            percent=percent,
            message=message,
        )

    try:
        _update_job(job_id, status="processing", phase="reading", percent=3, message="Preparando el archivo")
        summary = process_file(
            input_path,
            output_path,
            cutoff,
            progress,
            intent_path=rf_path,
        )
        summary["source_file"] = original_name
        if rf_path is not None:
            summary["rf_source_file"] = original_rf_name or rf_path.name
        summary["generated_at"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        summary["retention_hours"] = RETENTION_HOURS
        save_summary(summary, summary_path)
        _update_job(
            job_id,
            status="completed",
            phase="completed",
            percent=100,
            message="Segmentación completada",
            summary=summary,
            download_url=f"/api/jobs/{job_id}/download",
            output_path=str(output_path),
        )
    except ProcessingError as exc:
        LOGGER.warning("Trabajo %s rechazado: %s", job_id, exc)
        _update_job(
            job_id,
            status="failed",
            phase="failed",
            percent=0,
            message=str(exc),
            error=str(exc),
        )
    except Exception:
        LOGGER.error("Fallo inesperado en el trabajo %s\n%s", job_id, traceback.format_exc())
        _update_job(
            job_id,
            status="failed",
            phase="failed",
            percent=0,
            message="Ocurrió un error inesperado al procesar el archivo.",
            error="Ocurrió un error inesperado al procesar el archivo. Revisa la consola para más detalles.",
        )
    finally:
        input_path.unlink(missing_ok=True)
        if rf_path is not None:
            rf_path.unlink(missing_ok=True)


class SegmentadorHandler(BaseHTTPRequestHandler):
    server_version = "SegmentadorOrdenes/1.0"

    def log_message(self, format_string: str, *args: object) -> None:
        LOGGER.info("%s - %s", self.client_address[0], format_string % args)

    def _security_headers(self, cache_control: str = "no-store") -> None:
        self.send_header("X-Content-Type-Options", "nosniff")
        self.send_header("X-Frame-Options", "DENY")
        self.send_header("Referrer-Policy", "no-referrer")
        self.send_header("Permissions-Policy", "camera=(), microphone=(), geolocation=()")
        self.send_header(
            "Content-Security-Policy",
            "default-src 'self'; script-src 'self'; style-src 'self'; "
            "img-src 'self' data:; connect-src 'self'; base-uri 'none'; "
            "form-action 'self'; frame-ancestors 'none'",
        )
        self.send_header("Cache-Control", cache_control)

    def _json(self, payload: object, status: HTTPStatus = HTTPStatus.OK) -> None:
        data = json.dumps(payload, ensure_ascii=False).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(data)))
        self._security_headers()
        self.end_headers()
        self.wfile.write(data)

    def _require_authorization(self) -> bool:
        """Solicita autenticación básica cuando está configurada para el despliegue."""

        if not AUTH_ENABLED:
            return False
        authorization = self.headers.get("Authorization", "")
        expected = base64.b64encode(
            f"{APP_USERNAME}:{APP_PASSWORD}".encode("utf-8")
        ).decode("ascii")
        supplied = authorization[6:].strip() if authorization.startswith("Basic ") else ""
        if supplied and hmac.compare_digest(supplied, expected):
            return False

        data = "Autenticación requerida.".encode("utf-8")
        self.send_response(HTTPStatus.UNAUTHORIZED)
        self.send_header("WWW-Authenticate", 'Basic realm="Segmentador ETB", charset="UTF-8"')
        self.send_header("Content-Type", "text/plain; charset=utf-8")
        self.send_header("Content-Length", str(len(data)))
        self._security_headers()
        self.end_headers()
        self.wfile.write(data)
        return True

    def _serve_static(self, route: str) -> None:
        static_routes = {
            "/": "index.html",
            "/index.html": "index.html",
            "/resumen.html": "resumen.html",
            "/styles.css": "styles.css",
            "/index.js": "index.js",
            "/resumen.js": "resumen.js",
            "/favicon.svg": "favicon.svg",
            "/favicon.ico": "app-icon.ico",
            "/etb-logo.png": "etb-logo.png",
            "/app-icon.png": "app-icon.png",
            "/app-icon.ico": "app-icon.ico",
        }
        filename = static_routes.get(route)
        if not filename:
            self.send_error(HTTPStatus.NOT_FOUND)
            return
        file_path = STATIC_DIR / filename
        if not file_path.is_file():
            self.send_error(HTTPStatus.NOT_FOUND)
            return
        data = file_path.read_bytes()
        content_type = mimetypes.guess_type(file_path.name)[0] or "application/octet-stream"
        self.send_response(HTTPStatus.OK)
        self.send_header("Content-Type", f"{content_type}; charset=utf-8" if content_type.startswith("text/") else content_type)
        self.send_header("Content-Length", str(len(data)))
        cache_control = (
            "public, max-age=3600"
            if file_path.suffix in {".css", ".js", ".svg"}
            else "no-cache"
        )
        self._security_headers(cache_control)
        self.end_headers()
        self.wfile.write(data)

    def do_GET(self) -> None:  # noqa: N802 - firma requerida por BaseHTTPRequestHandler
        parsed = urllib.parse.urlparse(self.path)
        route = parsed.path
        if route == "/health":
            self._json({"status": "ok", "service": "segmentador-etb"})
            return
        if self._require_authorization():
            return
        if route.startswith("/api/jobs/"):
            parts = [part for part in route.split("/") if part]
            if len(parts) == 3:
                job = get_job(parts[2])
                if not job:
                    self._json({"error": "Trabajo no encontrado."}, HTTPStatus.NOT_FOUND)
                    return
                self._json(_public_job(job))
                return
            if len(parts) == 4 and parts[3] == "download":
                self._download(parts[2])
                return
        self._serve_static(route)

    def do_POST(self) -> None:  # noqa: N802 - firma requerida por BaseHTTPRequestHandler
        parsed = urllib.parse.urlparse(self.path)
        if self._require_authorization():
            return
        if parsed.path != "/api/jobs":
            self._json({"error": "Ruta no encontrada."}, HTTPStatus.NOT_FOUND)
            return

        try:
            content_length = int(self.headers.get("Content-Length", "0"))
        except ValueError:
            content_length = 0
        if content_length <= 0:
            self._json({"error": "El archivo está vacío."}, HTTPStatus.BAD_REQUEST)
            return
        if content_length > MAX_TOTAL_UPLOAD_BYTES:
            self._json(
                {"error": "La carga combinada supera el límite local de 4 GB."},
                HTTPStatus.REQUEST_ENTITY_TOO_LARGE,
            )
            return

        encoded_name = self.headers.get("X-Filename", "")
        original_name = Path(urllib.parse.unquote(encoded_name)).name
        extension = Path(original_name).suffix.casefold()
        if extension not in ALLOWED_EXTENSIONS:
            self._json({"error": "Formato no permitido. Usa un archivo CSV o XLSX."}, HTTPStatus.BAD_REQUEST)
            return

        encoded_rf_name = self.headers.get("X-RF-Filename", "")
        original_rf_name = Path(urllib.parse.unquote(encoded_rf_name)).name
        rf_extension = Path(original_rf_name).suffix.casefold() if original_rf_name else ""
        if original_rf_name and rf_extension not in ALLOWED_EXTENSIONS:
            self._json(
                {"error": "Formato RF no permitido. Usa un archivo CSV o XLSX."},
                HTTPStatus.BAD_REQUEST,
            )
            return

        primary_size_header = self.headers.get("X-Primary-Size", "").strip()
        try:
            primary_size = int(primary_size_header) if primary_size_header else content_length
        except ValueError:
            primary_size = -1
        rf_size = content_length - primary_size
        if primary_size <= 0 or primary_size > MAX_UPLOAD_BYTES:
            self._json(
                {"error": "La base principal está vacía o supera el límite de 2 GB."},
                HTTPStatus.BAD_REQUEST,
            )
            return
        if original_rf_name:
            if not primary_size_header or rf_size <= 0 or rf_size > MAX_UPLOAD_BYTES:
                self._json(
                    {"error": "La base RF está vacía o supera el límite de 2 GB."},
                    HTTPStatus.BAD_REQUEST,
                )
                return
        elif rf_size != 0:
            self._json({"error": "La carga contiene datos RF sin nombre de archivo."}, HTTPStatus.BAD_REQUEST)
            return

        cutoff = self.headers.get("X-Cutoff", "").strip()
        try:
            datetime.fromisoformat(cutoff)
        except ValueError:
            self._json({"error": "La fecha de ejecución o corte no es válida."}, HTTPStatus.BAD_REQUEST)
            return

        _cleanup_old_jobs()
        job_id = secrets.token_hex(8)
        job_dir = JOBS_DIR / job_id
        job_dir.mkdir(parents=True, exist_ok=False)
        input_path = job_dir / f"entrada{extension}"
        rf_path = job_dir / f"intenciones_rf{rf_extension}" if original_rf_name else None

        try:
            remaining = primary_size
            with input_path.open("wb", buffering=1024 * 1024) as uploaded:
                while remaining > 0:
                    chunk = self.rfile.read(min(1024 * 1024, remaining))
                    if not chunk:
                        raise ConnectionError("La carga se interrumpió antes de completarse.")
                    uploaded.write(chunk)
                    remaining -= len(chunk)
            if rf_path is not None:
                remaining = rf_size
                with rf_path.open("wb", buffering=1024 * 1024) as uploaded_rf:
                    while remaining > 0:
                        chunk = self.rfile.read(min(1024 * 1024, remaining))
                        if not chunk:
                            raise ConnectionError("La carga RF se interrumpió antes de completarse.")
                        uploaded_rf.write(chunk)
                        remaining -= len(chunk)
        except Exception as exc:
            shutil.rmtree(job_dir, ignore_errors=True)
            LOGGER.warning("Carga incompleta: %s", exc)
            self._json({"error": "La carga del archivo se interrumpió."}, HTTPStatus.BAD_REQUEST)
            return

        job = {
            "id": job_id,
            "status": "queued",
            "phase": "queued",
            "percent": 1,
            "processed_rows": 0,
            "total_rows": None,
            "message": "Archivo recibido. El procesamiento está por comenzar.",
            "original_name": original_name,
            "created_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "input_path": str(input_path),
            "rf_path": str(rf_path) if rf_path is not None else None,
            "rf_original_name": original_rf_name or None,
            "job_dir": str(job_dir),
        }
        with JOBS_LOCK:
            JOBS[job_id] = job
        EXECUTOR.submit(
            _run_job,
            job_id,
            input_path,
            cutoff,
            original_name,
            rf_path,
            original_rf_name or None,
        )
        self._json({"job_id": job_id}, HTTPStatus.ACCEPTED)

    def _download(self, job_id: str) -> None:
        job = get_job(job_id)
        if not job or job.get("status") != "completed":
            self._json({"error": "El CSV todavía no está disponible."}, HTTPStatus.NOT_FOUND)
            return
        summary = job.get("summary")
        if not isinstance(summary, dict) or summary.get("output_schema_version") != OUTPUT_SCHEMA_VERSION:
            self._json(
                {"error": "Este CSV pertenece a una versión anterior. Procesa nuevamente la base."},
                HTTPStatus.CONFLICT,
            )
            return
        output_path = Path(str(job.get("output_path", "")))
        expected_parent = (JOBS_DIR / job_id).resolve()
        try:
            resolved = output_path.resolve()
        except OSError:
            self._json({"error": "No se encontró el CSV generado."}, HTTPStatus.NOT_FOUND)
            return
        if not resolved.is_file() or resolved.parent != expected_parent:
            self._json({"error": "No se encontró el CSV generado."}, HTTPStatus.NOT_FOUND)
            return
        size = resolved.stat().st_size
        self.send_response(HTTPStatus.OK)
        self.send_header("Content-Type", "text/csv; charset=utf-8")
        self.send_header("Content-Length", str(size))
        self.send_header("Content-Disposition", 'attachment; filename="datos_segmentados.csv"')
        self._security_headers()
        self.end_headers()
        with resolved.open("rb") as csv_file:
            shutil.copyfileobj(csv_file, self.wfile, length=1024 * 1024)


def create_server(host: str = "127.0.0.1", port: int = 5000) -> ThreadingHTTPServer:
    JOBS_DIR.mkdir(parents=True, exist_ok=True)
    _cleanup_old_jobs()
    server = ThreadingHTTPServer((host, port), SegmentadorHandler)
    server.daemon_threads = True
    return server


def main() -> None:
    parser = argparse.ArgumentParser(description="Segmentador local de órdenes")
    parser.add_argument("--host", default="127.0.0.1")
    parser.add_argument("--port", type=int, default=5000)
    parser.add_argument("--no-browser", action="store_true")
    args = parser.parse_args()

    server = create_server(args.host, args.port)
    url = f"http://{args.host}:{server.server_address[1]}"
    print(f"Segmentador disponible en {url}")
    print("Presiona Ctrl+C para detenerlo.")
    if not args.no_browser:
        threading.Timer(0.8, lambda: webbrowser.open(url)).start()
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("\nServidor detenido.")
    finally:
        server.server_close()
        EXECUTOR.shutdown(wait=False, cancel_futures=True)


if __name__ == "__main__":
    main()
