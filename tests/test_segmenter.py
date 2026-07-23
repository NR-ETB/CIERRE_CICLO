from __future__ import annotations

import csv
import tempfile
import unittest
from pathlib import Path
from zipfile import ZIP_DEFLATED, ZipFile

from segmenter import (
    OUTPUT_COLUMNS,
    RETENTION_OUTPUT_COLUMNS,
    ProcessingError,
    normalize_text,
    process_file,
)


HEADERS = [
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
]


def sample_rows():
    return [
        ["2026-07-16 08:00:00", "2026-07-17 09:00:00", "ORD-1", "Orden Completada", "Cambio de Plan", "89900", "00123", "2026-07-16 10:00:00", "Plan A", "Plan B"],
        ["2026-07-16 08:00:00", "2026-07-17 09:00:00", "ORD-2", "rm-ca exitoso", "TRASLADO", "", "456", "", "", ""],
        ["2026-07-12 08:00:00", "2026-07-12 09:00:00", "ORD-3", "Aprovisionamiento Exitoso", "Cancelación Voluntaria", "", "789", "2026-07-17 10:00:00", "", ""],
        ["2026-07-16 10:00:00", "2026-07-16 11:00:00", "ORD-4", "Cancelación pendiente", "Cancelacion Voluntaria", "", "900", "2026-07-20 10:00:00", "", ""],
        ["2026-07-17 11:00:00", "2026-07-17 11:10:00", "ORD-5", "Aprovisionamiento Pendiente", "Cancelación Voluntaria", "", "901", "2026-07-22 10:00:00", "", ""],
        ["2026-07-13 08:00:00", "2026-07-13 09:00:00", "ORD-6", "Catálogo", "Venta", "50000", "999", "", "", ""],
    ]


def write_csv(path: Path, rows=None):
    with path.open("w", encoding="utf-8-sig", newline="") as output:
        writer = csv.writer(output)
        writer.writerow(HEADERS)
        writer.writerows(sample_rows() if rows is None else rows)


RETENTION_HEADERS = [
    "NUMERO_RETENCION",
    "FECHA_CREACIONI",
    "FECHA_CREACION",
    "FECHA_MODIFICACION",
    "CUENTA_FACTURACION",
    "DESCRIPCION",
    "FAMILIA_ACCION",
    "FAMILIA_ACCION",
    "TECNOLOGIA_PL",
    "TECNOLOGIA_AGR",
    "MOTIVO",
]


def retention_rows():
    return [
        ["RF-1", "2026-07-16", "2026-07-16 08:00:00", "2026-07-16 08:30:00", "00123", "Retenido", "Oferta", "Información general", "HFC", "FTTH", "Otro motivo"],
        ["RF-2", "2026-07-16", "2026-07-16 09:00:00", "2026-07-16 09:45:00", "00456", "RETENIDO", "Cesión", "Oferta", "FTTH", "FTTH", "Otro motivo"],
        ["RF-3", "2026-07-15", "2026-07-15 10:00:00", "2026-07-15 10:20:00", "00789", "Retenido", "Suspensión", "Suspensión", "FTTH", "FTTH", "Otro motivo"],
        ["RF-4", "2026-07-16", "2026-07-16 11:00:00", "2026-07-16 11:20:00", "00900", "Retenido", "Suspension", "Suspensión", "FTTH", "HFC", "Otro motivo"],
        ["RF-5", "fecha mala", "", "", "00901", "Retenido", "Oferta", "Oferta", "FTTH", "FTTH", "Otro motivo"],
        ["RF-6", "2026-07-16", "2026-07-16 12:00:00", "2026-07-16 12:20:00", "00902", "No_Retenido", "Oferta", "Oferta", "FTTH", "FTTH", "Otro motivo"],
        ["RF-7", "2026-07-16", "2026-07-16 13:00:00", "2026-07-16 13:35:00", "00903", "Retenido", "Suspensión", "Suspensión", "FTTH", "FTTH", "Otro motivo"],
        ["RF-8", "2026-07-16", "2026-07-16 14:00:00", "2026-07-16 14:10:00", "00904", "Retenido", "Oferta", "Oferta", "FTTH", "FTTH", "Negación contractual - No contactar"],
    ]


def write_retention_csv(path: Path):
    with path.open("w", encoding="utf-8-sig", newline="") as output:
        writer = csv.writer(output)
        writer.writerow(RETENTION_HEADERS)
        writer.writerows(retention_rows())


def column_letter(index: int) -> str:
    result = ""
    number = index + 1
    while number:
        number, remainder = divmod(number - 1, 26)
        result = chr(65 + remainder) + result
    return result


def inline_cell(reference: str, value: object) -> str:
    escaped = str(value).replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
    return f'<c r="{reference}" t="inlineStr"><is><t>{escaped}</t></is></c>'


def write_minimal_xlsx(path: Path):
    rows = [HEADERS, sample_rows()[1]]
    xml_rows = []
    for row_index, row in enumerate(rows, start=1):
        cells = "".join(inline_cell(f"{column_letter(col)}{row_index}", value) for col, value in enumerate(row))
        xml_rows.append(f'<row r="{row_index}">{cells}</row>')
    sheet_xml = (
        '<?xml version="1.0" encoding="UTF-8"?>'
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        f'<dimension ref="A1:J{len(rows)}"/><sheetData>{"".join(xml_rows)}</sheetData></worksheet>'
    )
    workbook_xml = (
        '<?xml version="1.0" encoding="UTF-8"?>'
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        '<sheets><sheet name="Datos" sheetId="1" r:id="rId1"/></sheets></workbook>'
    )
    rels_xml = (
        '<?xml version="1.0" encoding="UTF-8"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" '
        'Target="worksheets/sheet1.xml"/></Relationships>'
    )
    with ZipFile(path, "w", ZIP_DEFLATED) as archive:
        archive.writestr("xl/workbook.xml", workbook_xml)
        archive.writestr("xl/_rels/workbook.xml.rels", rels_xml)
        archive.writestr("xl/worksheets/sheet1.xml", sheet_xml)


class SegmenterTests(unittest.TestCase):
    def test_normalization_is_accent_and_case_insensitive(self):
        self.assertEqual(normalize_text("  CANCELACIÓN   Voluntaria "), "cancelacion voluntaria")

    def test_csv_rules_and_validation(self):
        with tempfile.TemporaryDirectory() as temporary:
            source = Path(temporary) / "base.csv"
            output = Path(temporary) / "resultado.csv"
            write_csv(source)
            summary = process_file(
                source,
                output,
                "2030-01-01 12:00:00",
                order_date="2026-07-17",
            )

            self.assertEqual(summary["processed_rows"], 6)
            self.assertEqual(summary["segmented_rows"], 4)
            self.assertEqual(summary["pending_eligible"], 1)
            self.assertEqual(summary["pending_not_eligible"], 1)
            self.assertEqual(summary["validation"], "OK")
            self.assertRegex(summary["row_content_sha256"], r"^[0-9a-f]{64}$")
            self.assertEqual(summary["segment_counts"]["Cambio de Plan"], 1)
            self.assertEqual(summary["segment_counts"]["Traslado Exitoso"], 1)
            self.assertEqual(summary["segment_counts"]["Cancelación Completada"], 1)
            self.assertEqual(summary["segment_counts"]["Cancelación Pendiente"], 1)
            self.assertIsNone(summary["cutoff"])
            self.assertEqual(summary["order_target_date"], "2026-07-17")
            self.assertEqual(summary["output_schema_version"], 2)

            with output.open("r", encoding="utf-8-sig", newline="") as csv_file:
                result = list(csv.DictReader(csv_file))
            self.assertEqual(tuple(result[0]), OUTPUT_COLUMNS)
            self.assertEqual(result[0]["ID_CUENTA_FACTURACION"], "00123")
            by_segment = {row["SEGMENTO"]: row for row in result if row["SEGMENTO"] != "Cancelación Pendiente"}
            plan_change = by_segment["Cambio de Plan"]
            self.assertEqual(plan_change["CAMPANAS"], "Exp_Cierre_Ciclo_CambioPlan")
            self.assertEqual(plan_change["DESCRIPCION_TIPO_TRAMITE"], "Cambio de Plan")
            self.assertEqual(plan_change["FECHA_MODIFICACION"], "2026-07-17 09:00:00")
            self.assertEqual(plan_change["NOMBRE_ANT"], "Plan A")
            self.assertEqual(plan_change["PRODUCTO_BUNDLE"], "Plan B")
            self.assertEqual(plan_change["PRECIO_CON_IVA"], "89900")
            self.assertEqual(plan_change["ID_CUENTA_FACTURACION"], "00123")
            transfer = by_segment["Traslado Exitoso"]
            self.assertEqual(transfer["CAMPANAS"], "Exp_Cierre_Ciclo_Traslado")
            self.assertEqual(transfer["ESTADO_ORDEN"], "rm-ca exitoso")
            self.assertEqual(transfer["FECHA_MODIFICACION"], "2026-07-17 09:00:00")
            self.assertEqual(transfer["ID_CUENTA_FACTURACION"], "456")
            completed = by_segment["Cancelación Completada"]
            self.assertEqual(completed["CAMPANAS"], "Exp_Cierre_Ciclo_CancelacionCompletada")
            self.assertEqual(completed["FECHA_EJECUCION"], "2026-07-17 10:00:00")
            pending = [row for row in result if row["SEGMENTO"] == "Cancelación Pendiente"]
            self.assertEqual(
                {row["CAMPANAS"] for row in pending},
                {"Exp_Cierre_Ciclo_CancelacionPendiente"},
            )
            self.assertNotIn("CUMPLE_FILTRO_1_DIA", result[0])
            self.assertEqual(
                {row["FECHA_EJECUCION"] for row in pending},
                {"2026-07-20 10:00:00"},
            )

    def test_missing_columns_are_rejected(self):
        with tempfile.TemporaryDirectory() as temporary:
            source = Path(temporary) / "incompleto.csv"
            source.write_text("ESTADO_ORDEN,DESCRIPCION_TIPO_TRAMITE\nRM-CA Exitoso,Traslado\n", encoding="utf-8")
            with self.assertRaisesRegex(ProcessingError, "Faltan columnas"):
                process_file(source, Path(temporary) / "resultado.csv", order_date="2026-07-17")

    def test_malformed_csv_row_is_rejected(self):
        with tempfile.TemporaryDirectory() as temporary:
            source = Path(temporary) / "malformado.csv"
            output = Path(temporary) / "resultado.csv"
            write_csv(source, rows=[])
            with source.open("a", encoding="utf-8", newline="") as csv_file:
                csv_file.write("2026-07-10,2026-07-10,ORD-1,Orden Completada,Cambio de Plan\n")
            with self.assertRaisesRegex(ProcessingError, "fila 2.*columnas"):
                process_file(source, output, order_date="2026-07-17")

    def test_retention_csv_is_detected_and_uses_calendar_d_minus_one(self):
        with tempfile.TemporaryDirectory() as temporary:
            source = Path(temporary) / "retenciones.csv"
            output = Path(temporary) / "resultado.csv"
            write_retention_csv(source)
            summary = process_file(source, output, "2026-07-17 12:00:00")

            self.assertEqual(summary["source_kind"], "retentions")
            self.assertEqual(summary["retention_target_date"], "2026-07-16")
            self.assertEqual(summary["processed_rows"], 8)
            self.assertEqual(summary["segmented_rows"], 3)
            self.assertEqual(summary["segment_counts"], {"Retenciones": 3})
            self.assertEqual(summary["invalid_retention_dates"], 1)
            self.assertEqual(summary["excluded_retention_rows"], 1)
            self.assertEqual(summary["excluded_retention_direct_reason_rows"], 1)
            self.assertTrue(summary["retention_motive_filter_applied"])
            self.assertEqual(len(summary["warnings"]), 1)

            with output.open("r", encoding="utf-8-sig", newline="") as csv_file:
                result = list(csv.DictReader(csv_file))
            self.assertEqual(tuple(result[0]), RETENTION_OUTPUT_COLUMNS)
            self.assertEqual(
                {row["CAMPANAS"] for row in result},
                {"Exp_Cierre_Ciclo_Retenciones"},
            )
            self.assertEqual({row["NUMERO_RETENCION"] for row in result}, {"RF-1", "RF-2", "RF-7"})
            self.assertEqual(result[0]["CUENTA_FACTURACION"], "00123")
            self.assertEqual({row["FECHA_CREACIONI"] for row in result}, {"2026-07-16"})
            by_retention = {row["NUMERO_RETENCION"]: row for row in result}
            self.assertEqual(by_retention["RF-1"]["FECHA_EJECUCION"], "2026-07-17 12:00:00")
            self.assertEqual(by_retention["RF-2"]["FECHA_EJECUCION"], "2026-07-17 12:00:00")
            self.assertEqual(by_retention["RF-7"]["FECHA_EJECUCION"], "2026-07-16 13:35:00")

    def test_retentions_can_exclude_motive_from_separate_rf_base(self):
        with tempfile.TemporaryDirectory() as temporary:
            source = Path(temporary) / "retenciones.csv"
            rf_source = Path(temporary) / "intenciones_rf.csv"
            output = Path(temporary) / "resultado.csv"
            write_retention_csv(source)
            with rf_source.open("w", encoding="utf-8-sig", newline="") as csv_file:
                writer = csv.writer(csv_file)
                writer.writerow(["CUENTA_FACTURACION", "MOTIVO"])
                writer.writerow(["456", "Negación contractual - No contactar"])

            summary = process_file(
                source,
                output,
                "2026-07-17 12:00:00",
                intent_path=rf_source,
            )

            self.assertTrue(summary["rf_filter_applied"])
            self.assertTrue(summary["retention_motive_filter_applied"])
            self.assertEqual(summary["excluded_retention_rows"], 2)
            with output.open("r", encoding="utf-8-sig", newline="") as csv_file:
                result = list(csv.DictReader(csv_file))
            self.assertEqual({row["NUMERO_RETENCION"] for row in result}, {"RF-1", "RF-7"})

    def test_xlsx_stream_reader(self):
        with tempfile.TemporaryDirectory() as temporary:
            source = Path(temporary) / "base.xlsx"
            output = Path(temporary) / "resultado.csv"
            write_minimal_xlsx(source)
            summary = process_file(source, output, order_date="2026-07-17")
            self.assertEqual(summary["source_type"], "XLSX")
            self.assertEqual(summary["source_sheet"], "Datos")
            self.assertEqual(summary["segment_counts"]["Traslado Exitoso"], 1)

    def test_voluntary_cancellations_exclude_accounts_from_rf_reason(self):
        with tempfile.TemporaryDirectory() as temporary:
            source = Path(temporary) / "ordenes.csv"
            rf_source = Path(temporary) / "intenciones_rf.csv"
            output = Path(temporary) / "resultado.csv"
            order_headers = HEADERS + ["MOTIVO"]
            order_rows = [
                [
                    "2026-07-12 08:00:00", "2026-07-12 09:00:00", "ORD-BLOQ",
                    "Orden Completada", "Cancelación Voluntaria", "", "00123",
                    "2026-07-12 10:00:00", "", "", ""
                ],
                [
                    "2026-07-12 08:00:00", "2026-07-12 09:00:00", "ORD-OK",
                    "Orden Completada", "Cancelación Voluntaria", "", "00456",
                    "2026-07-12 10:00:00", "", "", ""
                ],
            ]
            with source.open("w", encoding="utf-8-sig", newline="") as csv_file:
                writer = csv.writer(csv_file)
                writer.writerow(order_headers)
                writer.writerows(order_rows)
            with rf_source.open("w", encoding="utf-8-sig", newline="") as csv_file:
                writer = csv.writer(csv_file)
                writer.writerow(["CUENTA_FACTURACION", "MOTIVO"])
                writer.writerows([
                    ["123", " Negación contractual - No contactar "],
                    ["456", "Otro motivo"],
                ])

            summary = process_file(
                source,
                output,
                "2026-07-17 12:00:00",
                intent_path=rf_source,
                order_date="2026-07-12",
            )

            self.assertEqual(summary["segmented_rows"], 1)
            self.assertEqual(summary["excluded_cancellation_rows"], 1)
            self.assertEqual(summary["rf_excluded_accounts"], 1)
            with output.open("r", encoding="utf-8-sig", newline="") as csv_file:
                result = list(csv.DictReader(csv_file))
            self.assertEqual([row["NUMERO_ORDEN"] for row in result], ["ORD-OK"])


if __name__ == "__main__":
    unittest.main()
