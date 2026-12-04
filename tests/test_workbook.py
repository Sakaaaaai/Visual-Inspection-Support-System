from __future__ import annotations

import unittest
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Border, Side

from animal_assistant.workbook import (
    AnimalWorkbook,
    animal_code,
    capture_sort_key,
    device_folder,
    get_status,
    is_review_target,
    normalized_manual_values,
    sequence_key_and_frame,
)
import app as app_module


def make_batch(tmp_path: Path) -> Path:
    batch = tmp_path / "003001_260721"
    image_dir = batch / "server" / "003001_260721_inf_serow"
    image_dir.mkdir(parents=True)
    (image_dir / "003_001_test.jpg").write_bytes(b"not-a-real-jpeg")

    book = Workbook()
    sheet = book.active
    sheet.title = "Sheet"
    sheet["B2"] = "装置番号: 003001"
    sheet["C2"] = "解析画像数: 1/1"
    sheet["D2"] = "解析日: 260721"
    headers = [
        None,
        "ファイル名",
        "ファイル更新日時",
        "動物名",
        "目視による動物名",
        "数",
        "目視による数",
        "デバイス",
        "最大確信度",
    ]
    for column, value in enumerate(headers, 1):
        sheet.cell(3, column).value = value
    sheet.cell(4, 2).value = "003_001_test.jpg"
    sheet.cell(4, 4).value = "serow（カモシカ）"
    sheet.cell(4, 6).value = 1
    sheet.cell(4, 8).value = "サーバー"
    sheet.cell(4, 9).value = 0.95
    sheet.cell(4, 9).number_format = "0.000"
    book.save(batch / "result_003001_260721_all.xlsx")
    return batch


class WorkbookTests(unittest.TestCase):
    def test_path_components(self):
        self.assertEqual(animal_code("serow（カモシカ）"), "serow")
        self.assertEqual(device_folder("サーバー"), "server")
        self.assertEqual(device_folder("装置"), "device")
        self.assertEqual(
            sequence_key_and_frame("003_004_2026.06.12.1939_4.jpeg"),
            ("003_004_2026.06.12.1939", 4),
        )
        self.assertEqual(capture_sort_key("003_004_2026.06.12.1939_4.jpeg")[1], 4)

    def test_review_rules(self):
        self.assertEqual(normalized_manual_values("serow（カモシカ）", "serow（カモシカ）", "1"), (None, 1))
        self.assertEqual(normalized_manual_values("serow（カモシカ）", "boar（イノシシ）", 2), ("boar（イノシシ）", 2))
        self.assertEqual(normalized_manual_values("serow（カモシカ）", "いない", ""), ("いない", None))
        self.assertEqual(get_status(None, 1), "reviewed")
        self.assertEqual(get_status("いない", None), "reviewed")
        self.assertEqual(get_status("保留", None), "hold")
        self.assertEqual(get_status(None, None), "pending")
        with self.assertRaises(ValueError):
            normalized_manual_values("serow（カモシカ）", "serow（カモシカ）", "1.5")

    def test_open_resolve_and_save_without_touching_other_cells(self):
        with __import__("tempfile").TemporaryDirectory() as temporary:
            batch = make_batch(Path(temporary))
            book = AnimalWorkbook.open_batch(batch)
            self.assertEqual(book.device_number, "003001")
            self.assertEqual(book.analysis_date, "260721")
            self.assertTrue(book.image_path_for_row(book.rows[0]).is_file())
            self.assertEqual(book.completed_count(), 0)

            book.save_review(0, "serow（カモシカ）", 1)
            self.assertIsNotNone(book.backup_path)
            self.assertTrue(book.backup_path.is_file())
            book.close()

            saved = load_workbook(batch / "result_003001_260721_all.xlsx")
            sheet = saved["Sheet"]
            self.assertIsNone(sheet.cell(4, 5).value)
            self.assertEqual(sheet.cell(4, 7).value, 1)
            self.assertEqual(sheet.cell(4, 9).value, 0.95)
            self.assertEqual(sheet.cell(4, 9).number_format, "0.000")
            saved.close()

    def test_org_image_is_used_when_inf_image_is_absent(self):
        with __import__("tempfile").TemporaryDirectory() as temporary:
            batch = make_batch(Path(temporary))
            inf_image = batch / "server" / "003001_260721_inf_serow" / "003_001_test.jpg"
            org_dir = batch / "server" / "003001_260721_org_serow"
            org_dir.mkdir()
            org_image = org_dir / inf_image.name
            inf_image.replace(org_image)

            book = AnimalWorkbook.open_batch(batch)
            self.assertEqual(book.image_path_for_row(book.rows[0]), org_image)
            self.assertTrue(book.row_data(0)["imageExists"])
            book.close()

    def test_inf_image_with_jpg_extension_is_preferred_for_excel_jpeg(self):
        with __import__("tempfile").TemporaryDirectory() as temporary:
            batch = make_batch(Path(temporary))
            workbook_path = batch / "result_003001_260721_all.xlsx"
            excel = load_workbook(workbook_path)
            excel.active.cell(4, 2).value = "003_001_test.jpeg"
            excel.save(workbook_path)
            excel.close()

            inf_dir = batch / "server" / "003001_260721_inf_serow"
            jpg_image = inf_dir / "003_001_test.jpg"
            org_dir = batch / "server" / "003001_260721_org_serow"
            org_dir.mkdir()
            (org_dir / "003_001_test.jpeg").write_bytes(b"org")

            book = AnimalWorkbook.open_batch(batch)
            self.assertEqual(book.image_path_for_row(book.rows[0]), jpg_image)
            self.assertEqual(
                book.image_path_for_row(book.rows[0], variant="org"),
                org_dir / "003_001_test.jpeg",
            )
            self.assertEqual(
                book.image_path_for_row(book.rows[0], variant="inf"),
                jpg_image,
            )
            book.close()

    def test_org_variant_resolves_alternate_extension_and_reports_availability(self):
        with __import__("tempfile").TemporaryDirectory() as temporary:
            batch = make_batch(Path(temporary))
            workbook_path = batch / "result_003001_260721_all.xlsx"
            excel = load_workbook(workbook_path)
            excel.active.cell(4, 2).value = "003_001_test.jpeg"
            excel.save(workbook_path)
            excel.close()

            book = AnimalWorkbook.open_batch(batch)
            row_without_org = book.row_data(0)
            self.assertTrue(row_without_org["imageExists"])
            self.assertTrue(row_without_org["infImageExists"])
            self.assertFalse(row_without_org["orgImageExists"])
            self.assertEqual(row_without_org["orgImagePath"], "")
            self.assertFalse(book.image_path_for_row(book.rows[0], variant="org").is_file())
            with self.assertRaises(ValueError):
                book.image_path_for_row(book.rows[0], variant="unknown")

            org_dir = batch / "server" / "003001_260721_org_serow"
            org_dir.mkdir()
            org_jpg = org_dir / "003_001_test.jpg"
            org_jpg.write_bytes(b"org-jpg-bytes")

            self.assertEqual(book.image_path_for_row(book.rows[0], variant="org"), org_jpg)
            row_with_org = book.row_data(0)
            self.assertTrue(row_with_org["infImageExists"])
            self.assertTrue(row_with_org["orgImageExists"])
            self.assertEqual(row_with_org["orgImagePath"], str(org_jpg))
            book.close()

    def test_org_only_row_reports_inf_absent_and_org_present(self):
        with __import__("tempfile").TemporaryDirectory() as temporary:
            batch = make_batch(Path(temporary))
            inf_image = batch / "server" / "003001_260721_inf_serow" / "003_001_test.jpg"
            org_dir = batch / "server" / "003001_260721_org_serow"
            org_dir.mkdir()
            org_image = org_dir / inf_image.name
            inf_image.replace(org_image)

            book = AnimalWorkbook.open_batch(batch)
            row = book.row_data(0)
            self.assertTrue(row["imageExists"])
            self.assertFalse(row["infImageExists"])
            self.assertTrue(row["orgImageExists"])
            self.assertEqual(row["orgImagePath"], str(org_image))
            book.close()

    def test_context_images_include_adjacent_frames_across_animal_folders(self):
        with __import__("tempfile").TemporaryDirectory() as temporary:
            batch = make_batch(Path(temporary))
            workbook_path = batch / "result_003001_260721_all.xlsx"
            excel = load_workbook(workbook_path)
            sheet = excel.active
            sheet.cell(4, 2).value = "003_001_2026.07.06.1309_1.jpg"
            for row, frame, animal in ((5, 0, "boar（イノシシ）"), (6, 2, "serow（カモシカ）")):
                sheet.cell(row, 2).value = f"003_001_2026.07.06.1309_{frame}.jpg"
                sheet.cell(row, 4).value = animal
                sheet.cell(row, 6).value = 1
                sheet.cell(row, 8).value = "サーバー"
            excel.save(workbook_path)
            excel.close()

            serow_dir = batch / "server" / "003001_260721_inf_serow"
            (serow_dir / "003_001_test.jpg").replace(
                serow_dir / "003_001_2026.07.06.1309_1.jpg"
            )
            (serow_dir / "003_001_2026.07.06.1309_2.jpg").write_bytes(b"frame2")
            boar_dir = batch / "server" / "003001_260721_inf_boar"
            boar_dir.mkdir()
            (boar_dir / "003_001_2026.07.06.1309_0.jpg").write_bytes(b"frame0")

            book = AnimalWorkbook.open_batch(batch)
            context = book.context_images(0)
            self.assertEqual([item["frame"] for item in context], [0, 1, 2])
            self.assertEqual(sum(item["isCurrent"] for item in context), 1)
            self.assertTrue(all(item["imageExists"] for item in context))
            book.close()

    def test_context_images_include_nearby_capture_times(self):
        with __import__("tempfile").TemporaryDirectory() as temporary:
            batch = make_batch(Path(temporary))
            workbook_path = batch / "result_003001_260721_all.xlsx"
            excel = load_workbook(workbook_path)
            sheet = excel.active
            for row, time_value in ((4, "1309"), (5, "1308"), (6, "1310")):
                sheet.cell(row, 2).value = f"003_001_2026.07.06.{time_value}_0.jpg"
                sheet.cell(row, 4).value = "serow（カモシカ）"
                sheet.cell(row, 6).value = 1
                sheet.cell(row, 8).value = "サーバー"
            excel.save(workbook_path)
            excel.close()

            image_dir = batch / "server" / "003001_260721_inf_serow"
            (image_dir / "003_001_test.jpg").replace(
                image_dir / "003_001_2026.07.06.1309_0.jpg"
            )
            for time_value in ("1308", "1310"):
                (image_dir / f"003_001_2026.07.06.{time_value}_0.jpg").write_bytes(b"nearby")

            book = AnimalWorkbook.open_batch(batch)
            context = book.context_images(0)
            self.assertEqual(
                [item["capturedAt"] for item in context],
                ["2026-07-06 13:08", "2026-07-06 13:09", "2026-07-06 13:10"],
            )
            book.close()

    def test_context_images_include_undetected_files_not_in_excel(self):
        with __import__("tempfile").TemporaryDirectory() as temporary:
            batch = make_batch(Path(temporary))
            workbook_path = batch / "result_003001_260721_all.xlsx"
            excel = load_workbook(workbook_path)
            excel.active.cell(4, 2).value = "003_001_2026.07.06.1309_0.jpg"
            excel.save(workbook_path)
            excel.close()

            inf_dir = batch / "server" / "003001_260721_inf_serow"
            (inf_dir / "003_001_test.jpg").replace(
                inf_dir / "003_001_2026.07.06.1309_0.jpg"
            )
            server_root = batch / "server"
            for time_value in ("1308", "1310"):
                (server_root / f"003_001_2026.07.06.{time_value}_0.jpg").write_bytes(b"undetected")

            book = AnimalWorkbook.open_batch(batch)
            context = book.context_images(0)
            self.assertEqual(len(context), 3)
            self.assertEqual([item["detected"] for item in context], [False, True, False])
            self.assertIn("1308", book.context_image_path(0, 0).name)
            book.close()

    def test_absent_saves_blank_count(self):
        with __import__("tempfile").TemporaryDirectory() as temporary:
            batch = make_batch(Path(temporary))
            book = AnimalWorkbook.open_batch(batch)
            book.save_review(0, "いない", "")
            self.assertEqual(book.completed_count(), 1)
            book.close()

            saved = load_workbook(batch / "result_003001_260721_all.xlsx")
            sheet = saved["Sheet"]
            self.assertEqual(sheet.cell(4, 5).value, "いない")
            self.assertIsNone(sheet.cell(4, 7).value)
            saved.close()

    def test_reference_sample_is_never_used_as_test_target(self):
        sample = Path(r"C:\Users\yudai\Desktop\画像解析260721\003001_260721")
        self.assertIn("Desktop", str(sample))
        self.assertFalse(Path(__file__).resolve().is_relative_to(sample))

    def test_local_api_flow_uses_generated_copy(self):
        with __import__("tempfile").TemporaryDirectory() as temporary:
            batch = make_batch(Path(temporary))
            client = app_module.app.test_client()

            opened = client.post("/api/open", json={"path": str(batch)})
            self.assertEqual(opened.status_code, 200)
            self.assertEqual(opened.get_json()["total"], 1)

            row = client.get("/api/row/0")
            self.assertEqual(row.status_code, 200)
            self.assertTrue(row.get_json()["row"]["imageExists"])

            image = client.get("/api/image/0")
            self.assertEqual(image.status_code, 200)
            image.close()

            saved = client.post(
                "/api/save",
                json={"index": 0, "animal": "serow（カモシカ）", "count": 1},
            )
            self.assertEqual(saved.status_code, 200)
            self.assertEqual(saved.get_json()["completed"], 1)

            if app_module.session is not None:
                app_module.session.close()
                app_module.session = None

    def test_api_explains_excel_file_lock(self):
        with __import__("tempfile").TemporaryDirectory() as temporary:
            batch = make_batch(Path(temporary))
            client = app_module.app.test_client()
            opened = client.post("/api/open", json={"path": str(batch)})
            self.assertEqual(opened.status_code, 200)

            original_save = app_module.session._save_atomic
            locked = PermissionError(5, "Access is denied")
            locked.winerror = 5
            app_module.session._save_atomic = lambda: (_ for _ in ()).throw(locked)
            try:
                response = client.post(
                    "/api/save",
                    json={"index": 0, "animal": "serow（カモシカ）", "count": 1},
                )
                self.assertEqual(response.status_code, 400)
                self.assertIn("対象Excelを閉じて", response.get_json()["error"])
            finally:
                app_module.session._save_atomic = original_save
                app_module.session.close()
                app_module.session = None

    def test_api_image_variant_org_and_missing_org(self):
        with __import__("tempfile").TemporaryDirectory() as temporary:
            batch = make_batch(Path(temporary))
            client = app_module.app.test_client()
            opened = client.post("/api/open", json={"path": str(batch)})
            self.assertEqual(opened.status_code, 200)
            try:
                row_missing = client.get("/api/row/0").get_json()["row"]
                self.assertTrue(row_missing["infImageExists"])
                self.assertFalse(row_missing["orgImageExists"])

                missing_org = client.get("/api/image/0?variant=org")
                self.assertEqual(missing_org.status_code, 404)
                missing_org.close()

                invalid_variant = client.get("/api/image/0?variant=foo")
                self.assertEqual(invalid_variant.status_code, 400)
                invalid_variant.close()

                org_dir = batch / "server" / "003001_260721_org_serow"
                org_dir.mkdir()
                (org_dir / "003_001_test.jpeg").write_bytes(b"org-image-data")

                inf_resp = client.get("/api/image/0")
                self.assertEqual(inf_resp.status_code, 200)
                self.assertEqual(inf_resp.data, b"not-a-real-jpeg")
                inf_resp.close()

                org_resp = client.get("/api/image/0?variant=org")
                self.assertEqual(org_resp.status_code, 200)
                self.assertEqual(org_resp.data, b"org-image-data")
                org_resp.close()

                row_present = client.get("/api/row/0").get_json()["row"]
                self.assertTrue(row_present["orgImageExists"])
                self.assertTrue(row_present["orgImagePath"].endswith("003_001_test.jpeg"))
            finally:
                if app_module.session is not None:
                    app_module.session.close()
                    app_module.session = None

    def test_is_review_target_excludes_man_only(self):
        self.assertFalse(is_review_target("man（ヒト）"))
        self.assertFalse(is_review_target("man(ヒト)"))
        self.assertFalse(is_review_target("man"))
        self.assertFalse(is_review_target(" MAN（ヒト） "))
        self.assertTrue(is_review_target("maskedmusang（ハクビシン）"))
        self.assertTrue(is_review_target("serow（カモシカ）"))
        self.assertTrue(is_review_target("?"))
        self.assertTrue(is_review_target("いない"))
        self.assertTrue(is_review_target(""))
        self.assertTrue(is_review_target(None))

    def test_man_rows_are_skipped_in_navigation_progress_and_groups_but_kept_in_context(self):
        with __import__("tempfile").TemporaryDirectory() as temporary:
            batch = make_batch(Path(temporary))
            workbook_path = batch / "result_003001_260721_all.xlsx"
            excel = load_workbook(workbook_path)
            sheet = excel.active
            # Rows (Excel 4..8, indices 0..4):
            # 0: man (reviewed)
            # 1: serow (pending)
            # 2: man (pending)
            # 3: man (hold)
            # 4: boar (hold)
            rows_spec = [
                (4, "003_001_2026.07.06.1308_0.jpg", "man（ヒト）", "いない", 1, None),
                (5, "003_001_2026.07.06.1309_0.jpg", "serow（カモシカ）", None, 1, None),
                (6, "003_001_2026.07.06.1310_0.jpg", "man（ヒト）", None, 1, None),
                (7, "003_001_2026.07.06.1311_0.jpg", "man（ヒト）", "保留", 1, None),
                (8, "003_001_2026.07.06.1312_0.jpg", "boar（イノシシ）", "保留", 2, None),
            ]
            for excel_row, filename, predicted, manual_animal, predicted_count, manual_count in rows_spec:
                sheet.cell(excel_row, 2).value = filename
                sheet.cell(excel_row, 4).value = predicted
                sheet.cell(excel_row, 5).value = manual_animal
                sheet.cell(excel_row, 6).value = predicted_count
                sheet.cell(excel_row, 7).value = manual_count
                sheet.cell(excel_row, 8).value = "サーバー"
            excel.save(workbook_path)
            excel.close()

            serow_dir = batch / "server" / "003001_260721_inf_serow"
            (serow_dir / "003_001_test.jpg").replace(serow_dir / "003_001_2026.07.06.1309_0.jpg")
            man_dir = batch / "server" / "003001_260721_inf_man"
            man_dir.mkdir()
            (man_dir / "003_001_2026.07.06.1308_0.jpg").write_bytes(b"man0")
            (man_dir / "003_001_2026.07.06.1310_0.jpg").write_bytes(b"man2")
            (man_dir / "003_001_2026.07.06.1311_0.jpg").write_bytes(b"man3")
            boar_dir = batch / "server" / "003001_260721_inf_boar"
            boar_dir.mkdir()
            (boar_dir / "003_001_2026.07.06.1312_0.jpg").write_bytes(b"boar4")

            book = AnimalWorkbook.open_batch(batch)
            try:
                # Excel rows unchanged
                self.assertEqual(book.rows, [4, 5, 6, 7, 8])
                # Progress excludes man from both total and completed
                self.assertEqual(book.review_target_count(), 2)
                self.assertEqual(book.completed_count(), 0)
                # First review target skips index 0 (man)
                self.assertEqual(book.first_review_index(), 1)
                # Adjacent navigation skips consecutive man rows (2, 3)
                self.assertIsNone(book.adjacent_review_index(1, -1))
                self.assertEqual(book.adjacent_review_index(1, 1), 4)
                self.assertEqual(book.adjacent_review_index(4, -1), 1)
                self.assertIsNone(book.adjacent_review_index(4, 1))
                # row_data preserves index/excelRow and exposes review navigation metadata
                row1 = book.row_data(1)
                self.assertEqual(row1["index"], 1)
                self.assertEqual(row1["excelRow"], 5)
                self.assertIsNone(row1["prevIndex"])
                self.assertEqual(row1["nextIndex"], 4)
                self.assertEqual(row1["reviewPosition"], 1)
                row4 = book.row_data(4)
                self.assertEqual(row4["prevIndex"], 1)
                self.assertIsNone(row4["nextIndex"])
                self.assertEqual(row4["reviewPosition"], 2)
                # next_with_status skips man rows (pending index 2, hold index 3)
                self.assertEqual(book.next_with_status(4, ["pending"]), 1)
                self.assertEqual(book.next_with_status(1, ["hold"]), 4)
                # rows_by_animal excludes man
                groups = book.rows_by_animal()
                self.assertNotIn("man（ヒト）", groups)
                self.assertEqual(groups, {"serow（カモシカ）": [1], "boar（イノシシ）": [4]})
                # context_images still includes nearby man photos as reference
                context_files = [item["filename"] for item in book.context_images(1)]
                self.assertIn("003_001_2026.07.06.1308_0.jpg", context_files)
                self.assertIn("003_001_2026.07.06.1310_0.jpg", context_files)

                # Saving a non-man row updates completed without modifying man rows in Excel
                book.save_review(1, "serow（カモシカ）", 1)
                self.assertEqual(book.completed_count(), 1)
                self.assertIsNone(book.next_with_status(1, ["pending"]))
            finally:
                book.close()

            saved = load_workbook(workbook_path)
            try:
                s = saved["Sheet"]
                self.assertEqual(s.cell(4, 5).value, "いない")
                self.assertIsNone(s.cell(6, 5).value)
                self.assertEqual(s.cell(7, 5).value, "保留")
                self.assertEqual(s.cell(5, 7).value, 1)
            finally:
                saved.close()

    def test_api_skips_man_on_open_sidebar_grid_and_jumps(self):
        with __import__("tempfile").TemporaryDirectory() as temporary:
            batch = make_batch(Path(temporary))
            workbook_path = batch / "result_003001_260721_all.xlsx"
            excel = load_workbook(workbook_path)
            sheet = excel.active
            sheet.cell(4, 2).value = "003_001_man.jpg"
            sheet.cell(4, 4).value = "man（ヒト）"
            sheet.cell(4, 5).value = "いない"
            sheet.cell(4, 6).value = 1
            sheet.cell(4, 8).value = "サーバー"

            sheet.cell(5, 2).value = "003_001_test.jpg"
            sheet.cell(5, 4).value = "serow（カモシカ）"
            sheet.cell(5, 6).value = 1
            sheet.cell(5, 8).value = "サーバー"
            excel.save(workbook_path)
            excel.close()

            client = app_module.app.test_client()
            try:
                opened = client.post("/api/open", json={"path": str(batch)})
                self.assertEqual(opened.status_code, 200)
                data = opened.get_json()
                self.assertEqual(data["total"], 1)
                self.assertEqual(data["completed"], 0)
                self.assertEqual(data["row"]["index"], 1)
                self.assertEqual(data["row"]["predictedAnimal"], "serow（カモシカ）")
                self.assertEqual(data["row"]["reviewPosition"], 1)

                animals = client.get("/api/animals").get_json()["gridAnimals"]
                names = [item["name"] for item in animals]
                self.assertNotIn("man（ヒト）", names)
                self.assertNotIn("すべて", names)
                self.assertEqual([r["index"] for r in client.get("/api/grid/serow（カモシカ）").get_json()["rows"]], [1])

                self.assertEqual(client.get("/api/next-unreviewed/0").get_json()["index"], 1)
                self.assertIsNone(client.get("/api/next-hold/1").get_json()["index"])
            finally:
                if app_module.session is not None:
                    app_module.session.close()
                    app_module.session = None

    def test_api_open_rejects_batch_with_only_man_rows(self):
        with __import__("tempfile").TemporaryDirectory() as temporary:
            batch = make_batch(Path(temporary))
            workbook_path = batch / "result_003001_260721_all.xlsx"
            excel = load_workbook(workbook_path)
            excel.active.cell(4, 4).value = "man（ヒト）"
            excel.save(workbook_path)
            excel.close()

            client = app_module.app.test_client()
            try:
                opened = client.post("/api/open", json={"path": str(batch)})
                self.assertEqual(opened.status_code, 400)
                self.assertFalse(opened.get_json()["ok"])
            finally:
                if app_module.session is not None:
                    app_module.session.close()
                    app_module.session = None

    def _make_finalize_batch(self, tmp_path: Path) -> Path:
        batch = tmp_path / "003001_260721"
        batch.mkdir(parents=True)
        thin = Side(style="thin")
        box = Border(left=thin, right=thin, top=thin, bottom=thin)

        all_headers = [
            "bear（クマ）",
            "boar（イノシシ）",
            "racoondog（タヌキ）",
            "man（ヒト）",
            "car（クルマ）",
            "maskedmusang（ハクビシン）",
            "dog（イヌ）",
            "cat（ネコ）",
            "deer（シカ）",
            "fox（キツネ）",
            "serow（カモシカ）",
            "rabbit（ウサギ）",
            "craw（カラス）",
            "monkey（サル）",
            "badger（アナグマ）",
            "racoon（アライグマ）",
            "その他の鳥",
            "その他の動物",
            "不明",
            "合計",
        ]
        summary_headers = [
            "bear（クマ）",
            "boar（イノシシ）",
            "deer（シカ）",
            "monkey（サル）",
            "その他の鳥",
            "その他の動物",
            "不明",
            "合計",
        ]

        # Build _all.xlsx
        wb_all = Workbook()
        ws_all = wb_all.active
        ws_all.title = "Sheet"
        ws_all["B2"] = "装置番号: 003001"
        ws_all["D2"] = "解析日: 260721"
        ws_all.merge_cells("D2:L2")
        for col, text in enumerate(
            ["ファイル名", "ファイル更新日時", "動物名", "目視による動物名", "数", "目視による数", "デバイス"],
            2,
        ):
            ws_all.cell(3, col).value = text

        rows = [
            # (filename, pred_animal, manual_animal, pred_count, manual_count, device)
            ("a01.jpg", "boar（イノシシ）", None, 1, 3, "装置"),
            ("a02.jpg", "bear（クマ）", None, 2, None, "装置"),
            ("a03.jpg", "craw（カラス）", None, 1, 4, "装置"),
            ("a04.jpg", "fox（キツネ）", "racoondog（タヌキ）", 1, 2, "装置"),
            ("a05.jpg", "car（クルマ）", None, 1, 2, "装置"),
            ("a06.jpg", "deer（シカ）", "?", 1, 1, "装置"),
            ("a07.jpg", "boar（イノシシ）", "いない", 2, None, "装置"),
            ("a08.jpg", "man（ヒト）", "craw（カラス）", 1, 5, "装置"),
            ("a09.jpg", "boar（イノシシ）", "man（ヒト）", 1, 3, "装置"),
            ("b01.jpg", "monkey（サル）", None, 1, 2, "サーバー"),
            ("b02.jpg", "badger（アナグマ）", None, 1, 3, "サーバー"),
            ("b03.jpg", "serow（カモシカ）", None, 1, 1, "サーバー"),
            ("b04.jpg", "fox（キツネ）", "?", 1, 2, "サーバー"),
            ("b05.jpg", "man（ヒト）", "いない", 1, None, "サーバー"),
        ]
        for idx, (fn, pa, ma, pc, mc, dev) in enumerate(rows, 4):
            ws_all.cell(idx, 2).value = fn
            ws_all.cell(idx, 4).value = pa
            ws_all.cell(idx, 5).value = ma
            ws_all.cell(idx, 6).value = pc
            ws_all.cell(idx, 7).value = mc
            ws_all.cell(idx, 8).value = dev

        base = 4 + len(rows) + 1
        ws_all.cell(base, 2).value = "検出（装置）"
        for offset, h in enumerate(all_headers):
            ws_all.cell(base + 1, 2 + offset).value = h
            ws_all.cell(base + 1, 2 + offset).border = box
            ws_all.cell(base + 2, 2 + offset).value = 99
            ws_all.cell(base + 2, 2 + offset).border = box
            ws_all.cell(base + 3, 2 + offset).border = box

        srv = base + 5
        ws_all.cell(srv, 2).value = "検出（サーバー）"
        for offset, h in enumerate(all_headers):
            ws_all.cell(srv + 1, 2 + offset).value = h
            ws_all.cell(srv + 1, 2 + offset).border = box
            ws_all.cell(srv + 2, 2 + offset).value = 88
            ws_all.cell(srv + 2, 2 + offset).border = box
            ws_all.cell(srv + 3, 2 + offset).border = box

        mail_all = srv + 5
        ws_all.cell(mail_all, 2).value = "メール"
        ws_all.cell(mail_all + 1, 2).value = "メール周知数"
        ws_all.cell(mail_all + 1, 3).value = 2
        ws_all.cell(mail_all + 3, 2).value = "追い払い"
        ws_all.cell(mail_all + 4, 2).value = "走って逃げた"
        ws_all.cell(mail_all + 5, 2).value = 1
        wb_all.save(batch / "result_003001_260721_all.xlsx")
        wb_all.close()

        # Build result_003001_260721.xlsx (no 検出（サーバー） table)
        wb_res = Workbook()
        ws_res = wb_res.active
        ws_res.title = "Sheet"
        ws_res["B2"] = "装置番号: 003001"
        ws_res["D2"] = "解析日: 260721"
        ws_res.merge_cells("D2:I2")
        ws_res.cell(3, 2).value = "ファイル名"
        ws_res.cell(4, 2).value = "a01.jpg"
        ws_res.cell(4, 4).value = "boar（イノシシ）"
        ws_res.cell(4, 5).value = 1

        ws_res.cell(6, 2).value = "検出（装置）"
        for offset, h in enumerate(summary_headers):
            ws_res.cell(7, 2 + offset).value = h
            ws_res.cell(7, 2 + offset).border = box
            ws_res.cell(8, 2 + offset).value = 77 if offset < 4 or offset == 7 else None
            ws_res.cell(8, 2 + offset).border = box
            ws_res.cell(9, 2 + offset).border = box

        # Row 10 blank, Row 11 メール (with a merged note cell), Row 15 追い払い
        ws_res.cell(11, 2).value = "メール"
        ws_res.cell(11, 4).value = "備考"
        ws_res.merge_cells("D11:E11")
        ws_res.cell(12, 2).value = "メール周知数"
        ws_res.cell(12, 2).border = box
        ws_res.cell(12, 3).value = 2
        ws_res.cell(12, 3).border = box
        ws_res.cell(13, 2).value = "実際のメール周知数"
        ws_res.cell(13, 2).border = box
        ws_res.cell(13, 3).border = box
        ws_res.cell(15, 2).value = "追い払い"
        ws_res.cell(16, 2).value = "走って逃げた"
        ws_res.cell(16, 2).border = box
        ws_res.cell(17, 2).value = 4
        ws_res.cell(17, 2).border = box
        wb_res.save(batch / "result_003001_260721.xlsx")
        wb_res.close()
        return batch

    def test_finalize_summaries_aggregates_shifts_and_is_idempotent(self):
        with __import__("tempfile").TemporaryDirectory() as temporary:
            batch = self._make_finalize_batch(Path(temporary))
            book = AnimalWorkbook.open_batch(batch)
            try:
                first = book.finalize_summaries()
                self.assertEqual(
                    first["writtenFiles"],
                    ["result_003001_260721_all.xlsx", "result_003001_260721.xlsx"],
                )
                self.assertEqual(len(first["backups"]), 2)
                for b in first["backups"]:
                    self.assertTrue(Path(b).is_file())

                # Verify _all.xlsx
                wb_all = load_workbook(batch / "result_003001_260721_all.xlsx")
                ws_all = wb_all["Sheet"]
                dev_row = next(r for r in range(1, ws_all.max_row + 1) if ws_all.cell(r, 2).value == "検出（装置）")
                srv_row = next(r for r in range(1, ws_all.max_row + 1) if ws_all.cell(r, 2).value == "検出（サーバー）")
                dev_vals = {ws_all.cell(dev_row + 1, c).value: ws_all.cell(dev_row + 2, c).value for c in range(2, 22)}
                srv_vals = {ws_all.cell(srv_row + 1, c).value: ws_all.cell(srv_row + 2, c).value for c in range(2, 22)}

                self.assertEqual(dev_vals["bear（クマ）"], 2)
                self.assertEqual(dev_vals["boar（イノシシ）"], 3)
                self.assertEqual(dev_vals["racoondog（タヌキ）"], 2)
                self.assertIsNone(dev_vals["man（ヒト）"])
                self.assertEqual(dev_vals["car（クルマ）"], 2)
                self.assertEqual(dev_vals["craw（カラス）"], 4)
                self.assertEqual(dev_vals["deer（シカ）"], 0)
                self.assertIsNone(dev_vals["その他の鳥"])
                self.assertIsNone(dev_vals["その他の動物"])
                self.assertEqual(dev_vals["不明"], 1)
                self.assertEqual(dev_vals["合計"], 14)

                self.assertEqual(srv_vals["monkey（サル）"], 2)
                self.assertEqual(srv_vals["badger（アナグマ）"], 3)
                self.assertEqual(srv_vals["serow（カモシカ）"], 1)
                self.assertIsNone(srv_vals["man（ヒト）"])
                self.assertIsNone(srv_vals["その他の鳥"])
                self.assertIsNone(srv_vals["その他の動物"])
                self.assertEqual(srv_vals["不明"], 2)
                self.assertEqual(srv_vals["合計"], 8)
                # Verify untouched upper rows & mail/repel
                self.assertEqual(ws_all.cell(4, 2).value, "a01.jpg")
                mail_row_all = next(r for r in range(1, ws_all.max_row + 1) if ws_all.cell(r, 2).value == "メール")
                self.assertEqual(ws_all.cell(mail_row_all + 1, 3).value, 2)
                wb_all.close()

                # Verify result_003001_260721.xlsx
                wb_res = load_workbook(batch / "result_003001_260721.xlsx")
                ws_res = wb_res["Sheet"]
                self.assertEqual(ws_res.cell(4, 2).value, "a01.jpg")
                res_dev_rows = [r for r in range(1, ws_res.max_row + 1) if ws_res.cell(r, 2).value == "検出（装置）"]
                res_srv_rows = [r for r in range(1, ws_res.max_row + 1) if ws_res.cell(r, 2).value == "検出（サーバー）"]
                self.assertEqual(res_dev_rows, [6])
                self.assertEqual(res_srv_rows, [11])

                res_dev_vals = {ws_res.cell(7, c).value: ws_res.cell(8, c).value for c in range(2, 10)}
                res_srv_vals = {ws_res.cell(12, c).value: ws_res.cell(13, c).value for c in range(2, 10)}
                self.assertEqual(
                    res_dev_vals,
                    {
                        "bear（クマ）": 2,
                        "boar（イノシシ）": 3,
                        "deer（シカ）": 0,
                        "monkey（サル）": 0,
                        "その他の鳥": 4,
                        "その他の動物": 2,
                        "不明": 1,
                        "合計": 12,
                    },
                )
                self.assertEqual(
                    res_srv_vals,
                    {
                        "bear（クマ）": 0,
                        "boar（イノシシ）": 0,
                        "deer（シカ）": 0,
                        "monkey（サル）": 2,
                        "その他の鳥": 0,
                        "その他の動物": 4,
                        "不明": 2,
                        "合計": 8,
                    },
                )
                # Styles copied to 検出（サーバー） table
                self.assertEqual(ws_res.cell(12, 2).border.top.style, "thin")
                self.assertEqual(ws_res.cell(13, 2).border.bottom.style, "thin")
                # メール & 追い払い shifted down with merged cell and borders preserved
                mail_row = next(r for r in range(1, ws_res.max_row + 1) if ws_res.cell(r, 2).value == "メール")
                repel_row = next(r for r in range(1, ws_res.max_row + 1) if ws_res.cell(r, 2).value == "追い払い")
                self.assertEqual(mail_row, 16)
                self.assertEqual(ws_res.cell(mail_row, 4).value, "備考")
                self.assertEqual(ws_res.cell(mail_row + 1, 3).value, 2)
                self.assertEqual(ws_res.cell(mail_row + 1, 3).border.left.style, "thin")
                self.assertEqual(repel_row, 20)
                self.assertEqual(ws_res.cell(repel_row + 2, 2).value, 4)
                merged_strs = {str(r) for r in ws_res.merged_cells.ranges}
                self.assertIn("D2:I2", merged_strs)
                self.assertIn("D16:E16", merged_strs)
                first_max_row = ws_res.max_row
                wb_res.close()

                # result.xlsx 側の書き込み失敗（Excel で開いている等）では _all.xlsx も元に戻る
                all_path = batch / "result_003001_260721_all.xlsx"
                all_before = all_path.read_bytes()
                ws_mem = book.sheet
                ws_mem.cell(dev_row + 2, 3).value = 99  # 書き戻されるかを見る目印
                import animal_assistant.workbook as wb_module
                orig_write = wb_module._write_workbook_atomic
                def fail_on_summary(workbook, path):
                    if path.name == "result_003001_260721.xlsx":
                        raise PermissionError(13, "locked")
                    orig_write(workbook, path)
                wb_module._write_workbook_atomic = fail_on_summary
                try:
                    with self.assertRaises(PermissionError):
                        book.finalize_summaries()
                finally:
                    wb_module._write_workbook_atomic = orig_write
                self.assertEqual(ws_mem.cell(dev_row + 2, 3).value, 99)
                self.assertEqual(all_path.read_bytes(), all_before)
                ws_mem.cell(dev_row + 2, 3).value = 3

                # 2nd finalize must not duplicate 検出（サーバー） or accumulate values
                second = book.finalize_summaries()
                self.assertEqual(second["writtenFiles"], first["writtenFiles"])
                wb_res2 = load_workbook(batch / "result_003001_260721.xlsx")
                ws_res2 = wb_res2["Sheet"]
                res_srv_rows2 = [r for r in range(1, ws_res2.max_row + 1) if ws_res2.cell(r, 2).value == "検出（サーバー）"]
                self.assertEqual(res_srv_rows2, [11])
                self.assertEqual(ws_res2.max_row, first_max_row)
                self.assertEqual(ws_res2.cell(13, 9).value, 8)
                self.assertEqual(ws_res2.cell(16, 2).value, "メール")
                wb_res2.close()
            finally:
                book.close()

    def test_api_finalize_requires_100_percent_and_handles_lock(self):
        with __import__("tempfile").TemporaryDirectory() as temporary:
            batch = self._make_finalize_batch(Path(temporary))
            client = app_module.app.test_client()
            opened = client.post("/api/open", json={"path": str(batch)})
            self.assertEqual(opened.status_code, 200)
            try:
                # Row index 1 (a02.jpg) has manual_count=None -> not 100% yet
                not_ready = client.post("/api/finalize", json={})
                self.assertEqual(not_ready.status_code, 400)
                self.assertIn("未確認", not_ready.get_json()["error"])

                # Put index 1 on hold -> still not 100%
                held = client.post("/api/hold", json={"indices": [1]})
                self.assertEqual(held.status_code, 200)
                still_not_ready = client.post("/api/finalize", json={})
                self.assertEqual(still_not_ready.status_code, 400)

                # Save index 1 -> reaches 100%
                saved = client.post(
                    "/api/save",
                    json={"index": 1, "animal": "bear（クマ）", "count": 2},
                )
                self.assertEqual(saved.status_code, 200)
                self.assertEqual(saved.get_json()["completed"], saved.get_json()["total"])

                # Simulate locked Excel file
                orig_finalize = app_module.session.finalize_summaries
                locked = PermissionError(32, "Sharing violation")
                locked.winerror = 32
                app_module.session.finalize_summaries = lambda: (_ for _ in ()).throw(locked)
                try:
                    locked_resp = client.post("/api/finalize", json={})
                    self.assertEqual(locked_resp.status_code, 400)
                    self.assertIn("対象Excelを閉じて", locked_resp.get_json()["error"])
                finally:
                    app_module.session.finalize_summaries = orig_finalize

                # Finalize succeeds
                ok_resp = client.post("/api/finalize", json={})
                self.assertEqual(ok_resp.status_code, 200)
                payload = ok_resp.get_json()
                self.assertTrue(payload["ok"])
                self.assertEqual(
                    payload["writtenFiles"],
                    ["result_003001_260721_all.xlsx", "result_003001_260721.xlsx"],
                )
            finally:
                if app_module.session is not None:
                    app_module.session.close()
                    app_module.session = None

    def test_api_animals_omits_all_and_grid_includes_variant_flags(self):
        with __import__("tempfile").TemporaryDirectory() as temporary:
            batch = make_batch(Path(temporary))
            workbook_path = batch / "result_003001_260721_all.xlsx"
            excel = load_workbook(workbook_path)
            sheet = excel.active
            sheet.cell(5, 2).value = "003_001_boar.jpg"
            sheet.cell(5, 4).value = "boar（イノシシ）"
            sheet.cell(5, 6).value = 1
            sheet.cell(5, 7).value = 1
            sheet.cell(5, 8).value = "サーバー"
            excel.save(workbook_path)
            excel.close()

            boar_dir = batch / "server" / "003001_260721_inf_boar"
            boar_dir.mkdir()
            (boar_dir / "003_001_boar.jpg").write_bytes(b"boar-inf")
            org_serow = batch / "server" / "003001_260721_org_serow"
            org_serow.mkdir()
            (org_serow / "003_001_test.jpg").write_bytes(b"serow-org")

            client = app_module.app.test_client()
            opened = client.post("/api/open", json={"path": str(batch)})
            self.assertEqual(opened.status_code, 200)
            try:
                animals_resp = client.get("/api/animals")
                self.assertEqual(animals_resp.status_code, 200)
                grid_animals = animals_resp.get_json()["gridAnimals"]
                self.assertEqual(
                    grid_animals,
                    [
                        {"name": "serow（カモシカ）", "total": 1, "reviewed": 0},
                        {"name": "boar（イノシシ）", "total": 1, "reviewed": 1},
                    ],
                )
                self.assertNotIn("すべて", [item["name"] for item in grid_animals])

                all_grid = client.get("/api/grid/すべて").get_json()
                self.assertEqual(all_grid["totalImages"], 0)
                self.assertEqual(all_grid["rows"], [])

                serow_grid = client.get("/api/grid/serow（カモシカ）").get_json()
                self.assertEqual(serow_grid["totalImages"], 1)
                row = serow_grid["rows"][0]
                self.assertTrue(row["imageExists"])
                self.assertTrue(row["infImageExists"])
                self.assertTrue(row["orgImageExists"])
                self.assertTrue(row["orgImagePath"].endswith("003_001_test.jpg"))

                boar_grid = client.get("/api/grid/boar（イノシシ）").get_json()
                self.assertEqual(boar_grid["totalImages"], 1)
                self.assertTrue(boar_grid["rows"][0]["infImageExists"])
                self.assertFalse(boar_grid["rows"][0]["orgImageExists"])
            finally:
                if app_module.session is not None:
                    app_module.session.close()
                    app_module.session = None


if __name__ == "__main__":
    unittest.main()
