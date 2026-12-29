from contextlib import chdir
from io import BytesIO
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import Mock, patch
from zipfile import ZipFile

from docx import Document
from docx.oxml.ns import qn
import pandas as pd
from PIL import Image

import main
import data_consumption
import region_report
import run_bridge
import sensor_data
from bridge_info import build_tag_map
from influence_lines import load_influence_lines, select_influence_lines, stage_onedrive_influence_lines
import influence_lines
from pilot_measurements import pilot_dated_metadata, portal_plot_points


ROOT = Path(__file__).resolve().parent


class PilotReportTests(unittest.TestCase):
    def test_corrected_kma_026_dates_reach_bridge_and_region_plans(self):
        code = "ΚΜΑ_026_ΣΙΔ"
        sensor = {"Pilot_Date_Start": "2025-01-29", "Pilot_Date_Finish": "2025-03-29"}
        data = {"regions": [{"bridges": [{"sites": [{"site_id": "49-52", "sensors": [sensor]}]}]}]}
        expected = ("2026-01-29", "2026-03-29")
        with (
            patch.object(run_bridge, "fetch_bridge", return_value=data),
            patch.object(region_report, "fetch_bridge", return_value=data),
        ):
            plan = run_bridge.fetch_plan(code)
            self.assertEqual((plan["pilot_start"], plan["pilot_finish"]), expected)
            self.assertEqual(region_report._collect_date_range([code]), expected)
        self.assertIs(pilot_dated_metadata("ΚΜΑ_030_ΠΛΑ", data), data)
        self.assertEqual(sensor["Pilot_Date_Start"], "2025-01-29")
        self.assertEqual(sensor["Pilot_Date_Finish"], "2025-03-29")

    def test_repository_jpeg_without_jfif_and_with_zero_dpi_embeds_in_word(self):
        image = Image.new("RGB", (20, 10), "blue")
        original = BytesIO()
        image.save(original, format="JPEG", dpi=(0, 0))
        jpeg = original.getvalue()
        self.assertEqual(jpeg[2:4], b"\xff\xe0")
        app0_end = 4 + int.from_bytes(jpeg[4:6], "big")

        for data in (jpeg, jpeg[:2] + jpeg[app0_end:]):
            with self.subTest(data_length=len(data)):
                doc = Document()
                doc.add_paragraph("{BRIDGE_INFO_IMAGE}")
                with patch.object(main, "_download_image", return_value=BytesIO(data)):
                    main._replace_image_placeholders(doc, {"BRIDGE_INFO_IMAGE": "https://example.test/a.jpg"})
                self.assertEqual(len(doc.inline_shapes), 1)

    def test_repository_photo_tries_the_next_url_when_first_is_invalid(self):
        doc = Document()
        doc.add_paragraph("{BRIDGE_INFO_IMAGE}")
        image = BytesIO()
        Image.new("RGB", (20, 10)).save(image, format="PNG")
        tags = {
            "BRIDGE_INFO_IMAGE": "https://example.test/first.jpg",
            "BRIDGE_INFO_IMAGE_URLS": '["https://example.test/first.jpg", "https://example.test/second.png"]',
        }
        with patch.object(main, "_download_image", side_effect=[BytesIO(b"not an image"), image]) as download:
            main._replace_image_placeholders(doc, tags)
        self.assertEqual(download.call_count, 2)
        self.assertEqual(len(doc.inline_shapes), 1)

    def test_disabled_staging_status_is_explicitly_unavailable(self):
        import status_checker

        with (
            patch.object(status_checker, "API_ROOT", "https://offline.invalid/staging/api/v3"),
            patch.object(status_checker, "API_KEY", "synthetic-staging"),
            patch.object(status_checker, "acquire_slot"),
            patch.object(status_checker, "release_slot"),
            patch.object(status_checker, "wait_for_gap"),
            patch.object(status_checker.requests, "post", return_value=Mock(
                status_code=403, text="This route is disabled in the read-only staging API",
            )),
        ):
            result = status_checker.check_status(
                "test", endpoint="strain_status", log_label="strain",
                explain_good="", explain_bad="", metrics=(),
            )
        self.assertFalse(result["ok"])
        self.assertFalse(result["fetch_ok"])
        self.assertIn("staging", result["error"])

    def test_regional_report_uses_readable_templates_and_one_section_b(self):
        codes = ["ΙΟΝ_001_ΓΙΑ", "ΙΟΝ_002_ΖΗΤ"]
        region = {"region_name_el_report": "ΙΟΝΙΩΝ ΝΗΣΩΝ"}

        def bridge_data(code):
            return {
                "code_name": code,
                "bridge_info": {"name": f"Γέφυρα {code}", "description": "Περιγραφή"},
            }

        with TemporaryDirectory() as tmp:
            out = Path(tmp) / "report.docx"
            influence = Path(tmp) / "influence"
            influence.mkdir()
            stem = "IL_ΙΟΝ_001_ΓΙΑ_SG-01"
            Image.new("RGB", (20, 20)).save(influence / f"{stem}.png")
            (influence / f"{stem}.txt").write_text(
                "Περιγραφή γραμμής επιρροής\n\nΣχήμα Χ: Αισθητήρας SG-01.", encoding="utf-8-sig"
            )
            with (
                patch.object(region_report, "fetch_region_bridges", return_value=(codes, region)),
                patch.object(region_report, "fetch_bridge", side_effect=bridge_data),
                patch.object(region_report, "REGIONAL_REPORTS_DIR", Path(tmp) / "copy"),
                patch.object(main, "_cached_fetch_bridge", side_effect=bridge_data),
                patch.object(main, "PILOT_REPORTS_DIR", Path(tmp) / "bridges"),
                patch("bridge_info.resensys_login", return_value=(None, "")),
            ):
                region_report.generate_region_report(
                    "ΙΟΝ", None, ROOT / "template.docx", ROOT / "region_template.docx", out,
                    influence_lines_dir=influence,
                )

            with ZipFile(out) as archive:
                self.assertIsNone(archive.testzip())
            doc = Document(out)
            xml_text = "".join(node.text or "" for node in doc.element.iter(qn("w:t")))
            self.assertIn("ΕΛΛΗΝΙΚΗ ΔΗΜΟΚΡΑΤΙΑ", xml_text)
            self.assertIn("ΠΕΡΙΦΕΡΕΙΑ ΙΟΝΙΩΝ ΝΗΣΩΝ", xml_text)
            self.assertRegex(xml_text, r"Πίνακας 1\s*: Γενικά στοιχεία τεχνικού")
            self.assertNotIn("Ξ•Ξ", xml_text)
            self.assertEqual(sum(
                p.style.name.startswith("Heading")
                and "Αναλυτική παρουσίαση αποτελεσμάτων ανά γέφυρα" in p.text
                for p in doc.paragraphs
            ), 1)
            self.assertEqual(
                [node.text.strip() for node in doc.element.iter(qn("w:instrText")) if "TOC" in node.text],
                [r'TOC \o "1-3" \h \z \u'],
            )
            self.assertNotIn("{CONTENTS}", xml_text)
            self.assertTrue(any(p.text.startswith("2.\tΓέφυρα") for p in doc.paragraphs))
            self.assertEqual(xml_text.count("Σχήμα 1: Αισθητήρας SG-01."), 1)
            self.assertEqual(xml_text.count("Δεν υπάρχουν διαθέσιμες γραμμές επιρροής"), 1)

    def test_incomplete_influence_pair_is_rejected(self):
        with TemporaryDirectory() as tmp:
            path = Path(tmp)
            Image.new("RGB", (20, 20)).save(path / "IL_ΙΟΝ_001_ΓΙΑ_SG-01.png")
            with self.assertRaisesRegex(ValueError, "incomplete"):
                load_influence_lines(path)

    def test_automatic_staging_shares_empty_regional_snapshot(self):
        with TemporaryDirectory() as tmp:
            def stage(command, **kwargs):
                folder = Path(command[command.index("--out") + 1])
                folder.mkdir()
                (folder / "source_manifest.json").write_text('{"files": []}')
                return Mock(returncode=0)

            codes = ["ΗΠΕ_001_ΑΡΑ", "ΗΠΕ_002_ΑΝΝ"]
            # The sync script counts as installed, on any computer.
            with patch.object(influence_lines, "SOURCE_SYNC", Path(__file__)), \
                    patch.object(influence_lines.subprocess, "run", side_effect=stage) as command:
                self.assertEqual(stage_onedrive_influence_lines(codes, Path(tmp)), dict.fromkeys(codes, []))
            command.assert_called_once()

    def test_bridge_level_note_is_included_without_an_image(self):
        with TemporaryDirectory() as tmp:
            note = "Για τις τοξωτές γέφυρες δεν εξάγονται γραμμές επιρροής."
            (Path(tmp) / "IL_ΔΕ_005_ΦPA.txt").write_text(note, encoding="utf-8-sig")
            lines = select_influence_lines(load_influence_lines(Path(tmp)), ["ΔΕ_005_ΦΡΑ"])
            doc = Document()
            main.add_influence_lines_section_to_docx(doc, source_influence_lines=lines["ΔΕ_005_ΦΡΑ"])
            self.assertIn(note, [paragraph.text for paragraph in doc.paragraphs])
            self.assertEqual(len(doc.inline_shapes), 0)

    def test_central_macedonia_legacy_codes_select_the_matching_plots(self):
        source = {"ΚΜΑ_005_Α05": [Mock()], "ΚΜΑ_019_TOP": [Mock()]}
        selected = select_influence_lines(source, ["ΚΜΑ_KMA_005_A05", "ΚΜΑ_019_ΤΟΠ"])
        self.assertEqual(selected["ΚΜΑ_KMA_005_A05"], source["ΚΜΑ_005_Α05"])
        self.assertEqual(selected["ΚΜΑ_019_ΤΟΠ"], source["ΚΜΑ_019_TOP"])

    def test_onedrive_failure_prevents_regional_bridge_generation(self):
        with TemporaryDirectory() as tmp:
            out = Path(tmp) / "report.docx"
            with (
                patch.object(region_report, "fetch_region_bridges", return_value=(["ΗΠΕ_001_ΑΡΑ"], {"region_code": "ΗΠΕ"})),
                patch.object(influence_lines, "SOURCE_SYNC", Path(__file__)),
                patch.object(influence_lines.subprocess, "run", return_value=Mock(returncode=1, stderr="Microsoft sign-in required")),
                patch.object(region_report, "_generate_bridge_docx") as bridge,
            ):
                with self.assertRaisesRegex(RuntimeError, "Microsoft sign-in required"):
                    region_report.generate_region_report(
                        "ΗΠΕ", None, ROOT / "template.docx", ROOT / "region_template.docx", out,
                    )
            bridge.assert_not_called()
            self.assertFalse(out.exists())

    def test_technical_fields_use_one_unit_and_handle_missing_values(self):
        tags = build_tag_map({
            "bridge_info": {
                "lat": 39.6, "lng": 19.9,
                "diastaseis_odostrwmatos": "18,5 μέτρα / 10 μέτρα",
            },
        })
        self.assertAlmostEqual(float(tags["BRIDGE_INFO_EGSA_X"]), 147783.13, places=1)
        with TemporaryDirectory() as tmp:
            out = Path(tmp) / "bridge.docx"
            main.render_docx(ROOT / "template.docx", tags, out)
            cells = [cell.text.strip() for table in Document(out).tables for row in table.rows for cell in row.cells]
        self.assertIn("18,5 m", cells)
        self.assertIn("Μη διαθέσιμο", cells)
        self.assertNotIn("+m", [cell.strip() for cell in cells])
        self.assertNotIn("{BRIDGE_INFO_EGSA_X}", cells)

    def test_pilot_strain_chart_keeps_samples_removed_from_statistics(self):
        readings = {"data": [
            {"Time": 1780272000 + i * 5, "Strain(ue)": value}
            for i, value in enumerate([392.3, 399.7, 404.9, 392.5])
        ]}
        sensor = {"type": "strain", "device_id": "device", "site_id": "site", "Code_name": "SG-01"}
        with (
            TemporaryDirectory() as tmp,
            patch.object(sensor_data, "_api_configured", return_value=True),
            patch.object(sensor_data, "_fetch_strain_data", return_value=readings),
            patch.object(sensor_data, "_fetch_temperature_data", return_value={}),
            patch.object(sensor_data, "cleaning_applicable", return_value=(True, 15, 60)),
            patch.object(sensor_data, "clean_frame", side_effect=lambda frame, **_: (frame.iloc[[0, 3]], {})),
            patch.object(sensor_data, "cleaning_log_lines", return_value=[]),
            patch.object(sensor_data, "_create_raw_strain_chart") as plot,
        ):
            stats, _, _ = sensor_data.process_strain_data(
                [sensor], Path(tmp), "2026-06-01", "2026-06-08",
            )
            points = plot.call_args.args[0]
            self.assertEqual(points["value"].tolist(), [392.3, 399.7, 404.9, 392.5])
            self.assertEqual(pd.read_csv(stats)["Μέγιστη τιμή (με)"].tolist(), [392.5])

    def test_portal_display_preserves_first_sample_and_registration_precision(self):
        readings = pd.DataFrame({"value": [i + 0.125 for i in range(8192)]})
        points = portal_plot_points(readings, "value", precision=2)
        self.assertEqual(points.index.tolist(), list(range(0, 8192, 2)))
        self.assertEqual(points["value"].iloc[:2].tolist(), [0.12, 2.12])
        self.assertEqual(readings["value"].iloc[0], 0.125)

    def test_comparison_keeps_burst_samples_and_breaks_correction_without_temperature(self):
        clean = pd.DataFrame({"ts_sec": [i * 15 for i in range(24)], "value": [400 + 2 * i for i in range(24)]})
        temp = pd.DataFrame({"ts_sec": clean["ts_sec"], "value": [10 + i for i in range(24)]})
        points = pd.DataFrame({"ts_sec": [5, 5, 20, 8000], "value": [420, 422, 427, 430]})
        points["time"] = pd.to_datetime(points["ts_sec"], unit="s", utc=True)
        paired = sensor_data._temperature_compensate_strain(points, clean, temp, e0=400)
        self.assertEqual(paired["value"].tolist(), points["value"].tolist())
        self.assertEqual(paired["compensated"].iloc[:3].tolist(), [443, 445, 448])
        self.assertTrue(pd.isna(paired["compensated"].iloc[3]))
        with TemporaryDirectory() as tmp:
            out = Path(tmp) / "compensated.png"
            with patch.object(sensor_data.plt, "close"):
                try:
                    self.assertEqual(sensor_data._create_strain_comp_chart(paired, str(out)), str(out))
                    self.assertTrue(out.is_file())
                    traces = sensor_data.plt.gcf().axes[0].lines
                    self.assertEqual(list(traces[0].get_ydata()), points["value"].tolist())
                    self.assertEqual(list(traces[1].get_ydata())[:3], [443, 445, 448])
                finally:
                    figure = sensor_data.plt.gcf()
            sensor_data.plt.close(figure)

    def test_bridge_report_is_withheld_when_strain_fetch_fails(self):
        sensor = {
            "type": "strain", "device_id": "device", "Code_name": "SG-01",
            "Pilot_Date_Start": "2026-03-12", "Pilot_Date_Finish": "2026-05-12",
        }
        data = {"regions": [{"bridges": [{
            "code_name": "ΙΟΝ_001_ΓΙΑ", "bridge_info": {"name": "Γέφυρα"},
            "sites": [{"site_id": "site", "sensors": [sensor]}],
        }]}]}
        temperature = {"data": [{"Time": 1773273600, "Value": 12}, {"Time": 1773277200, "Value": 14}]}
        with TemporaryDirectory() as tmp, chdir(tmp):
            prior = Path("output") / "ΙΟΝ_001_ΓΙΑ.docx"
            prior.parent.mkdir()
            prior.write_bytes(b"previous output")
            with (
                patch.object(main, "measurement_source", return_value="api"),
                patch.object(sensor_data, "_api_configured", return_value=True),
                patch.object(sensor_data, "_fetch_strain_data", side_effect=TimeoutError),
                patch.object(sensor_data, "_fetch_temperature_data", return_value=temperature),
                patch.object(main, "_run_all_checkers", return_value={"battery": {}, "strain": {}}),
                patch.object(main, "generate_wls_charts"),
                patch.object(main, "get_site_data_consumption", return_value=None),
                patch.object(main, "PILOT_REPORTS_DIR", Path("copies")),
                patch("requests.sessions.Session.request") as network_request,
            ):
                report = main.generate_bridge_docx(
                    "ΙΟΝ_001_ΓΙΑ", ROOT / "template.docx", Path("output"),
                    data=data, session=object(), source_influence_lines=[],
                )
            network_request.assert_not_called()
            self.assertIsNone(report)
            self.assertEqual(prior.read_bytes(), b"previous output")

    def test_gateway_total_requires_readings_for_each_site(self):
        connection = Mock()
        cursor = connection.cursor.return_value
        with (
            patch.object(data_consumption, "MYSQL_USER", "test"),
            patch.object(data_consumption, "MYSQL_PASSWORD", "test"),
            patch.object(data_consumption.mysql.connector, "connect", return_value=connection),
        ):
            cursor.fetchall.side_effect = [[(6_500_001,)], [(None,)], [(6_500_001,)], [(0,)]]
            args = ("2026-03-12", "2026-05-12", ["49-52", "49-57"])
            self.assertIsNone(data_consumption.get_site_data_consumption(*args))
            self.assertEqual(data_consumption.get_site_data_consumption(*args), 6.500001)


if __name__ == "__main__":
    unittest.main()
