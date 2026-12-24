"""Verify that database pilot reports never call Resensys sensor services."""

import tempfile
import unittest
from datetime import datetime
from pathlib import Path
from unittest.mock import Mock, patch

from docx import Document

import main
from pilot_measurements import PilotDatabase


class DatabasePilotTest(unittest.TestCase):
    def test_database_report_renders_all_status_tables_without_api(self):
        types = ("Strain", "Accelerometer", "SNMX Gateway", "Water Sensor")
        sensors = [
            {"device_id": f"15-03-70-0{n}", "Code_name": f"TEST-{n}", "type": kind}
            for n, kind in enumerate(types, 1)
        ]
        metadata = {"regions": [{"bridges": [{"sites": [{"site_id": "49-57", "sensors": sensors}]}]}]}
        stamp = datetime(2026, 3, 1, 23, 45, 12)
        database = PilotDatabase.__new__(PilotDatabase)
        database.reader = type("Reader", (), {"db": None})()
        database.reader.select = Mock(return_value=[(12_345_600,)])

        def samples(sid, did, df, start, end, *, latest=False):
            self.assertEqual(sid, "49-57")
            return [(stamp, df / 1000)] if df != 22002 else []

        with tempfile.TemporaryDirectory() as tmp:
            folder = Path(tmp)
            template = folder / "template.docx"
            Document().save(template)
            with (
                patch.object(main, "measurement_source", return_value="db"),
                patch.object(main, "REPORT_GRAPH_ROOT", folder / "graphs" / "api"),
                patch.object(main, "PILOT_REPORTS_DIR", folder / "copies"),
                patch.object(main, "PilotDatabase", return_value=database),
                patch.object(database, "_read_samples", side_effect=samples),
                patch.object(database, "water_level_samples", return_value=[]) as water_chart,
                patch.object(main, "build_tag_map", return_value={}),
                patch.object(main, "process_all_sensor_data", return_value={
                    "pilot_start": "2026-01-01", "pilot_finish": "2026-03-01",
                }),
                patch("data_consumption.mysql.connector.connect") as separate_sql,
                patch.object(main, "_run_all_checkers") as api_checks,
                patch.object(main, "resensys_login") as portal_login,
                patch("wls_raw_charts._fetch_wls_data") as api_water,
            ):
                output = main.generate_bridge_docx(
                    "TEST", template, folder, data=metadata, source_influence_lines=[])
            api_checks.assert_not_called()
            portal_login.assert_not_called()
            api_water.assert_not_called()
            separate_sql.assert_not_called()
            water_chart.assert_called_once()
            sql, params = database.reader.select.call_args.args
            self.assertIn("`Data.00004957.4957.3003`", sql)
            self.assertIn("Time >= %s AND Time < %s", sql)
            self.assertEqual(params, (datetime(2026, 1, 1), datetime(2026, 3, 2)))
            self.assertTrue(any("12.3456 MB" in p.text for p in Document(output).paragraphs))
            rows = [[cell.text for cell in row.cells]
                    for table in Document(output).tables for row in table.rows[1:]]
            for value in ("3.003", "32.000", "33.000", "22.006", "35.004"):
                matching = [row for row in rows if value in row]
                self.assertTrue(matching, value)
                self.assertTrue(all("01/03/2026 23:45:12" in row for row in matching))
                self.assertTrue(all("Καλή" not in row for row in matching))
