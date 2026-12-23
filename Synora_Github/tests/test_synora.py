from __future__ import annotations

import tempfile
import threading
import time
import unittest
from unittest.mock import Mock
from concurrent.futures import Future
from pathlib import Path
from unittest.mock import patch

from openpyxl import Workbook
from PIL import Image

import core.engine as engine_module
import core.extracteur_produits as extraction
from core.preview_manager import build_preview
from core.engine import SynoraEngine
from core.cache_manager import clear_cache, cache_path
from core.excel_manager import inspect_workbook


class SynoraTests(unittest.TestCase):
    def setUp(self) -> None:
        self.tempdir = tempfile.TemporaryDirectory()
        self.root = Path(self.tempdir.name)
        self.source = self.root / "products.xlsx"
        workbook = Workbook()
        sheet = workbook.active
        sheet.title = "Products"
        sheet.append(["Reference", "Designation", "Brand", "Product URL"])
        sheet.append(["A-001", "Bluetooth headset", "Example", ""])
        sheet.append(["A-002", "Wireless mouse", "Example", ""])
        workbook.save(self.source)
        workbook.close()

    def tearDown(self) -> None:
        self.tempdir.cleanup()

    def test_inspect_detects_columns_and_rows(self) -> None:
        inspection = inspect_workbook(self.source)
        self.assertTrue(inspection["valid"])
        self.assertEqual(inspection["row_count"], 2)
        self.assertIn("ref", inspection["recognized"])
        self.assertIn("designation", inspection["recognized"])

    def test_export_removes_only_requested_output_columns(self) -> None:
        output = self.root / "export.xlsx"
        original = self.source.read_bytes()
        result = {cle: "" for cle, _ in extraction.COLONNES_SORTIE}
        result.update({
            "titre": "Bluetooth headset",
            "marque_trouvee": "Example",
            "url_finale": "https://example.test/headset",
            "image_principale": "https://example.test/headset.jpg",
            "images": "https://example.test/headset.jpg",
            "nb_images": "1",
            "prix": "99",
            "devise": "EUR",
            "dispo": "En stock",
            "sku": "A-001",
            "gtin": "1234567890123",
            "description": "Description",
            "specs": "Couleur: Noir",
            "site_marque": "https://example.test",
            "type_image": "exacte",
            "requete_image": "Bluetooth headset",
            "origine": "Search",
            "fichier_image": "",
            "confiance": 65,
            "statut": "✅ complete",
        })
        with (
            patch.object(extraction, "_cache_save"),
            patch.object(extraction, "_log"),
            patch.object(extraction, "traiter_produit", return_value=result),
        ):
            extraction.traiter_excel(
                self.source, output, "Products", source_path=self.source
            )

        from openpyxl import load_workbook
        workbook = load_workbook(output, read_only=True, data_only=True)
        try:
            headers = [cell.value for cell in workbook.active[1]]
        finally:
            workbook.close()
        removed = extraction.COLONNES_EXPORT_A_SUPPRIMER
        self.assertTrue(removed.isdisjoint(headers))
        self.assertIn("URL finale", headers)
        self.assertIn("Image principale", headers)
        self.assertIn("Description", headers)
        self.assertIn("Caractéristiques", headers)
        self.assertIn("Confiance", headers)
        self.assertIn("Statut", headers)
        self.assertEqual(self.source.read_bytes(), original)

    def test_preview_reads_first_20_rows_and_prioritized_columns(self) -> None:
        output = self.root / "preview.xlsx"
        images_dir = self.root / "images"
        workbook = Workbook()
        sheet = workbook.active
        sheet.title = "Products"
        headers = [
            "Reference", "Designation", "Description", "Titre", "Statut",
            "Confiance", "Type d'image", "Nb images", "URL finale",
            "Image principale",
        ]
        sheet.append(headers)
        for index in range(25):
            sheet.append([
                f"A-{index:03}", f"Product {index}", f"Description {index}",
                f"Title {index}", "✅ complete", 65, "exacte",
                1 if index < 2 else 0,
                f"https://example.test/{index}",
                f"https://example.test/{index}.jpg" if index < 2 else "",
            ])
        workbook.save(output)
        workbook.close()

        preview = build_preview(
            output,
            self.source,
            images_dir,
            "Products",
            {"lignes": 25, "ok": 20, "ko": 5},
            12.34,
        )

        self.assertEqual(preview["overview"]["processed"], 25)
        self.assertEqual(preview["overview"]["successful"], 20)
        self.assertEqual(preview["overview"]["unsuccessful"], 5)
        self.assertEqual(preview["overview"]["with_images"], 2)
        self.assertEqual(preview["overview"]["duration_seconds"], 12.34)
        self.assertEqual(preview["excel"]["rows_count"], 25)
        self.assertEqual(preview["excel"]["columns"], 10)
        self.assertEqual(len(preview["excel"]["rows"]), 20)
        self.assertEqual(
            preview["excel"]["headers"][:8],
            [
                "Reference", "Designation", "Titre", "Statut", "Confiance",
                "Type d'image", "Nb images", "URL finale",
            ],
        )

    def test_preview_uses_existing_local_image_files(self) -> None:
        output = self.root / "preview_images.xlsx"
        images_dir = self.root / "preview_images"
        images_dir.mkdir()
        image_path = images_dir / "A-001.png"
        Image.new("RGB", (20, 20), "red").save(image_path)
        workbook = Workbook()
        sheet = workbook.active
        sheet.title = "Products"
        sheet.append(["Reference", "Designation", "Statut", "Image principale"])
        sheet.append(["A-001", "Bluetooth headset", "✅ complete", ""])
        workbook.save(output)
        workbook.close()

        preview = build_preview(
            output,
            self.source,
            images_dir,
            "Products",
            {"lignes": 1, "ok": 1, "ko": 0},
            None,
        )

        image_urls = preview["excel"]["image_data_urls"]
        self.assertEqual(len(image_urls), 1)
        self.assertTrue(image_urls[0].startswith("data:image"))

    def test_tls_certificate_error_retries_without_verification(self) -> None:
        response = Mock()
        response.status_code = 200
        response.headers = {"Content-Type": "text/html"}
        response.text = "<html>" + ("x" * 500)
        response.url = "https://example.test/product"
        session = Mock()
        session.get.side_effect = [
            Exception("CERTIFICATE_VERIFY_FAILED"),
            response,
        ]
        extraction._HTML_CACHE.clear()
        with (
            patch.object(extraction, "_session", return_value=session),
            patch.object(extraction, "disable_warnings"),
        ):
            html, final_url, error = extraction.recuperer(
                "https://example.test/product"
            )

        self.assertEqual(final_url, response.url)
        self.assertEqual(error, "")
        self.assertIn("<html>", html)
        self.assertEqual(session.get.call_count, 2)
        self.assertFalse(session.get.call_args_list[1].kwargs["verify"])

    def test_text_search_runs_when_images_are_disabled(self) -> None:
        page = {
            "titre": "Bluetooth headset",
            "images": [],
            "url_finale": "https://example.test/headset",
            "specs": [],
            "prix": None,
            "devise": "",
            "dispo": "",
            "sku": "",
            "gtin": "",
            "marque": "Example",
            "description": "",
            "page_listing": False,
            "erreur": "",
        }
        candidate = {
            "href": "https://example.test/headset",
            "title": "Bluetooth headset",
            "body": "",
        }
        with (
            patch.object(extraction.CONFIG, "search_characteristics", True),
            patch.object(extraction.CONFIG, "search_images", False),
            patch.object(extraction.CONFIG, "rapide", False),
            patch.object(extraction.CONFIG, "max_pages", 3),
            patch.object(extraction, "trouver_urls", return_value=[candidate])
                as text_search,
            patch.object(extraction, "_meilleure_page", return_value=page)
                as page_search,
            patch.object(extraction, "_log"),
        ):
            result = extraction.traiter_produit(
                "A-001", "Bluetooth headset", "Example", ""
            )

        text_search.assert_called_once()
        page_search.assert_called_once()
        self.assertEqual(result["titre"], "Bluetooth headset")

    def test_best_page_returns_colab_exact_match_early(self) -> None:
        first = Future()
        second = Future()
        first.set_result({
            "titre": "Bluetooth headset",
            "url_finale": "https://example.test/first",
            "images": [{"url": "https://example.test/first.jpg", "score": 1}],
            "prix": None,
        })
        second.set_result({
            "titre": "Bluetooth headset",
            "url_finale": "https://example.test/second",
            "images": [{"url": "https://example.test/second.jpg", "score": 1}],
            "prix": 99,
        })
        with (
            patch.object(
                extraction._FETCH_POOL,
                "submit",
                side_effect=[first, second],
            ),
            patch.object(extraction, "as_completed",
                         return_value=[first, second]),
        ):
            selected = extraction._meilleure_page(
                ["https://example.test/first",
                 "https://example.test/second"],
                "",
                "Bluetooth headset",
                "Example",
            )

        self.assertEqual(
            selected["url_finale"], "https://example.test/first"
        )

    def test_zero_confidence_products_are_retried_up_to_three_times(self) -> None:
        source = self.root / "retry.xlsx"
        output = self.root / "retry_output.xlsx"
        workbook = Workbook()
        sheet = workbook.active
        sheet.title = "Products"
        sheet.append(["Reference", "Designation"])
        sheet.append(["A-001", "Bluetooth headset"])
        workbook.save(source)
        workbook.close()

        def result(confidence: int) -> dict:
            res = {cle: "" for cle, _ in extraction.COLONNES_SORTIE}
            res["confiance"] = confidence
            res["nb_images"] = 0
            res["statut"] = (
                "❌ nothing found" if confidence == 0 else "✅ complete"
            )
            return res

        with (
            patch.object(extraction.CONFIG, "threads", 1),
            patch.object(extraction.CONFIG, "pause", 0),
            patch.object(extraction.CONFIG, "stop_requested", False),
            patch.object(extraction, "_cache_save"),
            patch.object(extraction, "_log"),
            patch.object(
                extraction,
                "traiter_produit",
                side_effect=[result(0), result(0), result(0), result(0)],
            ) as process,
        ):
            summary = extraction.traiter_excel(
                source, output, "Products", source_path=source
            )

        self.assertEqual(process.call_count, 4)
        self.assertEqual(summary["retry_attempts"], 3)
        self.assertEqual(summary["retry_remaining"], 1)
        self.assertEqual(summary["ko"], 1)

    def test_zero_confidence_product_stops_retrying_after_success(self) -> None:
        source = self.root / "retry_success.xlsx"
        output = self.root / "retry_success_output.xlsx"
        workbook = Workbook()
        sheet = workbook.active
        sheet.title = "Products"
        sheet.append(["Reference", "Designation"])
        sheet.append(["A-001", "Bluetooth headset"])
        workbook.save(source)
        workbook.close()

        def result(confidence: int) -> dict:
            res = {cle: "" for cle, _ in extraction.COLONNES_SORTIE}
            res["confiance"] = confidence
            res["nb_images"] = 0
            res["statut"] = (
                "❌ nothing found" if confidence == 0 else "✅ complete"
            )
            return res

        with (
            patch.object(extraction.CONFIG, "threads", 1),
            patch.object(extraction.CONFIG, "pause", 0),
            patch.object(extraction.CONFIG, "stop_requested", False),
            patch.object(extraction, "_cache_save"),
            patch.object(extraction, "_log"),
            patch.object(
                extraction,
                "traiter_produit",
                side_effect=[result(0), result(50)],
            ) as process,
        ):
            summary = extraction.traiter_excel(
                source, output, "Products", source_path=source
            )

        self.assertEqual(process.call_count, 2)
        self.assertEqual(summary["retry_attempts"], 1)
        self.assertEqual(summary["retry_remaining"], 0)
        self.assertEqual(summary["ok"], 1)

    def test_no_network_mode_creates_distinct_output(self) -> None:
        output_dir = self.root / "exports"
        original_bytes = self.source.read_bytes()
        engine_module.EXPORTS_DIR = output_dir
        result = SynoraEngine().process(
            self.source,
            "Products",
            {
                "characteristics": False,
                "images": False,
                "threads": 1,
                "cache": False,
            },
            progress_callback=lambda _payload: None,
        )
        output = Path(result["output"])
        self.assertTrue(output.exists())
        self.assertNotEqual(output, self.source)
        self.assertEqual(self.source.read_bytes(), original_bytes)
        self.assertEqual(result["result"]["lignes"], 2)

    def test_process_uses_colab_like_search_settings(self) -> None:
        output_dir = self.root / "colab_settings"
        engine_module.EXPORTS_DIR = output_dir
        with patch.object(
            engine_module.engine,
            "traiter_excel",
            return_value={"lignes": 0},
        ) as process:
            SynoraEngine().process(
                self.source,
                "Products",
                {
                    "characteristics": True,
                    "images": True,
                    "download_images": False,
                    "download_all_images": False,
                    "threads": 7,
                    "cache": True,
                    "force": False,
                },
                progress_callback=lambda _payload: None,
            )

            process.assert_called_once()
            self.assertEqual(engine_module.engine.CONFIG.threads, 7)
            self.assertTrue(engine_module.engine.CONFIG.search_images)
            self.assertFalse(engine_module.engine.CONFIG.telecharger)
            self.assertFalse(engine_module.engine.CONFIG.toutes_images)
            self.assertFalse(engine_module.engine.CONFIG.force)
            self.assertTrue(engine_module.engine.CONFIG.use_cache)

    def test_stop_request_is_honored(self) -> None:
        source = self.root / "stop.xlsx"
        workbook = Workbook()
        sheet = workbook.active
        sheet.append(["Reference", "Designation"])
        for index in range(50):
            sheet.append([f"S-{index}", f"Product {index}"])
        workbook.save(source)
        workbook.close()

        output_dir = self.root / "stop_exports"
        engine_module.EXPORTS_DIR = output_dir
        engine = SynoraEngine()
        holder = {}

        def process() -> None:
            holder["result"] = engine.process(
                source,
                sheet.title,
                {
                    "characteristics": False,
                    "images": False,
                    "threads": 4,
                    "pause": 0.1,
                    "cache": False,
                },
                progress_callback=lambda _payload: None,
            )

        thread = threading.Thread(target=process)
        thread.start()
        time.sleep(0.05)
        engine.request_stop()
        thread.join(timeout=5)

        self.assertFalse(thread.is_alive())
        self.assertTrue(holder["result"]["result"]["stopped"])

    def test_resume_uses_original_source_columns(self) -> None:
        output_dir = self.root / "resume_exports"
        original_bytes = self.source.read_bytes()
        engine_module.EXPORTS_DIR = output_dir

        first = SynoraEngine().process(
            self.source,
            "Products",
            {
                "characteristics": False,
                "images": False,
                "threads": 1,
                "cache": False,
                "limit": 1,
            },
            progress_callback=lambda _payload: None,
        )
        self.assertEqual(first["result"]["lignes"], 1)

        second = SynoraEngine().process(
            self.source,
            "Products",
            {
                "characteristics": False,
                "images": False,
                "threads": 1,
                "cache": False,
                "limit": 1,
            },
            progress_callback=lambda _payload: None,
        )
        self.assertEqual(second["result"]["lignes"], 1)
        self.assertEqual(self.source.read_bytes(), original_bytes)

    def test_cache_cleanup_removes_file_and_disables_cache(self) -> None:
        path = cache_path(self.root)
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_text('{"test": true}', encoding="utf-8")

        clear_cache(self.root)

        self.assertFalse(path.exists())
        self.assertFalse(engine_module.engine.CONFIG.use_cache)


if __name__ == "__main__":
    unittest.main()
