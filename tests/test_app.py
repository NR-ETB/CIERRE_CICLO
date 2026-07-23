from __future__ import annotations

import json
import tempfile
import threading
import time
import unittest
import base64
import urllib.error
import urllib.request
from pathlib import Path

import app
import segmenter
from tests.test_segmenter import write_csv, write_retention_csv


class WebAppTests(unittest.TestCase):
    def test_health_endpoint_and_optional_basic_auth(self):
        original_username = app.APP_USERNAME
        original_password = app.APP_PASSWORD
        original_auth_enabled = app.AUTH_ENABLED
        server = None
        try:
            app.APP_USERNAME = "operador"
            app.APP_PASSWORD = "clave-segura"
            app.AUTH_ENABLED = True
            server = app.create_server("127.0.0.1", 0)
            thread = threading.Thread(target=server.serve_forever, daemon=True)
            thread.start()
            host, port = server.server_address
            base_url = f"http://{host}:{port}"

            with urllib.request.urlopen(base_url + "/health", timeout=5) as response:
                health = json.loads(response.read().decode("utf-8"))
            self.assertEqual(health["status"], "ok")

            with self.assertRaises(urllib.error.HTTPError) as context:
                urllib.request.urlopen(base_url + "/", timeout=5)
            self.assertEqual(context.exception.code, 401)

            credentials = base64.b64encode(b"operador:clave-segura").decode("ascii")
            request = urllib.request.Request(
                base_url + "/",
                headers={"Authorization": f"Basic {credentials}"},
            )
            with urllib.request.urlopen(request, timeout=5) as response:
                homepage = response.read().decode("utf-8")
            self.assertIn("Segmentador de Órdenes", homepage)
        finally:
            if server is not None:
                server.shutdown()
                server.server_close()
            app.APP_USERNAME = original_username
            app.APP_PASSWORD = original_password
            app.AUTH_ENABLED = original_auth_enabled

    def test_upload_status_and_download_flow(self):
        with tempfile.TemporaryDirectory() as temporary:
            original_jobs_dir = app.JOBS_DIR
            original_process_file = app.process_file
            app.JOBS_DIR = Path(temporary) / "jobs"
            app.process_file = lambda *args, **kwargs: segmenter.process_file(
                *args,
                **kwargs,
                order_date="2026-07-17",
            )
            app.JOBS.clear()
            server = app.create_server("127.0.0.1", 0)
            thread = threading.Thread(target=server.serve_forever, daemon=True)
            thread.start()
            host, port = server.server_address
            base_url = f"http://{host}:{port}"
            try:
                with urllib.request.urlopen(base_url + "/", timeout=5) as response:
                    homepage = response.read().decode("utf-8")
                    self.assertIn("Content-Security-Policy", response.headers)
                self.assertIn("Segmentador de Órdenes", homepage)

                with urllib.request.urlopen(base_url + "/resumen.html", timeout=5) as response:
                    summary_page = response.read().decode("utf-8")
                self.assertIn("Descargar CSV segmentado", summary_page)

                source = Path(temporary) / "base.csv"
                write_csv(source)
                request = urllib.request.Request(
                    base_url + "/api/jobs",
                    data=source.read_bytes(),
                    method="POST",
                    headers={
                        "Content-Type": "application/octet-stream",
                        "X-Filename": "base.csv",
                        "X-Cutoff": "2026-07-17T12:00:00",
                    },
                )
                with urllib.request.urlopen(request, timeout=10) as response:
                    payload = json.loads(response.read().decode("utf-8"))
                    self.assertEqual(response.status, 202)
                job_id = payload["job_id"]

                job = None
                for _ in range(50):
                    with urllib.request.urlopen(base_url + f"/api/jobs/{job_id}", timeout=5) as response:
                        job = json.loads(response.read().decode("utf-8"))
                    if job["status"] in {"completed", "failed"}:
                        break
                    time.sleep(0.1)
                self.assertEqual(job["status"], "completed", job)
                self.assertEqual(job["summary"]["segmented_rows"], 4)
                self.assertRegex(job["summary"]["row_content_sha256"], r"^[0-9a-f]{64}$")

                with urllib.request.urlopen(base_url + job["download_url"], timeout=5) as response:
                    downloaded = response.read().decode("utf-8-sig")
                self.assertIn("SEGMENTO", downloaded)
                self.assertIn("Traslado Exitoso", downloaded)

                rf_source = Path(temporary) / "intenciones_rf.csv"
                rf_source.write_text(
                    "CUENTA_FACTURACION,MOTIVO\n"
                    "789, Negación contractual - No contactar \n"
                    "900,Otro motivo\n",
                    encoding="utf-8",
                )
                combined_request = urllib.request.Request(
                    base_url + "/api/jobs",
                    data=source.read_bytes() + rf_source.read_bytes(),
                    method="POST",
                    headers={
                        "Content-Type": "application/octet-stream",
                        "X-Filename": "base.csv",
                        "X-Primary-Size": str(source.stat().st_size),
                        "X-RF-Filename": "intenciones_rf.csv",
                        "X-Cutoff": "2026-07-17T12:00:00",
                    },
                )
                with urllib.request.urlopen(combined_request, timeout=10) as response:
                    combined_payload = json.loads(response.read().decode("utf-8"))
                combined_job = None
                for _ in range(50):
                    with urllib.request.urlopen(
                        base_url + f"/api/jobs/{combined_payload['job_id']}", timeout=5
                    ) as response:
                        combined_job = json.loads(response.read().decode("utf-8"))
                    if combined_job["status"] in {"completed", "failed"}:
                        break
                    time.sleep(0.1)
                self.assertEqual(combined_job["status"], "completed", combined_job)
                self.assertEqual(combined_job["summary"]["excluded_cancellation_rows"], 1)
                self.assertTrue(combined_job["summary"]["rf_filter_applied"])
                self.assertNotIn("rf_path", combined_job)

                retention_source = Path(temporary) / "retenciones.csv"
                write_retention_csv(retention_source)
                retention_request = urllib.request.Request(
                    base_url + "/api/jobs",
                    data=retention_source.read_bytes(),
                    method="POST",
                    headers={
                        "Content-Type": "application/octet-stream",
                        "X-Filename": "retenciones.csv",
                        "X-Cutoff": "2026-07-17T12:00:00",
                    },
                )
                with urllib.request.urlopen(retention_request, timeout=10) as response:
                    retention_payload = json.loads(response.read().decode("utf-8"))
                retention_job = None
                for _ in range(50):
                    with urllib.request.urlopen(
                        base_url + f"/api/jobs/{retention_payload['job_id']}", timeout=5
                    ) as response:
                        retention_job = json.loads(response.read().decode("utf-8"))
                    if retention_job["status"] in {"completed", "failed"}:
                        break
                    time.sleep(0.1)
                self.assertEqual(retention_job["status"], "completed", retention_job)
                self.assertEqual(retention_job["summary"]["source_kind"], "retentions")
                self.assertEqual(retention_job["summary"]["segment_counts"], {"Retenciones": 3})
            finally:
                server.shutdown()
                server.server_close()
                app.JOBS_DIR = original_jobs_dir
                app.process_file = original_process_file


if __name__ == "__main__":
    unittest.main()
