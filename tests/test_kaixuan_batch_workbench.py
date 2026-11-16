import tempfile
import unittest
import zipfile
from pathlib import Path
from unittest.mock import patch

from app.batch_fast_workbench import load_ledger, save_ledger
from app.kaixuan_batch_workbench import (
    BATCH_ID,
    export_generated_images_to_desktop,
    fetch_reference_images,
    import_archive,
    payload,
    referenced_file,
    start_image_generation,
)


class DistributionWorkbenchTests(unittest.TestCase):
    def setUp(self):
        self.temp_dir = tempfile.TemporaryDirectory()
        self.root = Path(self.temp_dir.name)
        self.ledger = self.root / "ledger.json"
        self.files = self.root / "files"
        self.archive = self.root / "铺货资料.zip"
        with zipfile.ZipFile(self.archive, "w") as output:
            output.writestr("10.26二店上新25个/已上传成功/圣诞印章V1.xlsm", b"uploaded")
            output.writestr("10.26二店上新25个/报价缺失/泡泡棒V1.xlsm", b"missing-price")
            output.writestr("10.26二店上新25个/冻结的/跳跳玩具V1.xlsm", b"frozen")
            output.writestr("10.26二店上新25个/气球套装V1.xlsm", b"ready")

    def tearDown(self):
        self.temp_dir.cleanup()

    def test_import_creates_three_owner_tabs_and_maps_source_groups(self):
        result = import_archive(self.archive, self.ledger, self.files)
        self.assertEqual(4, result["count"])

        data = payload(self.ledger)
        self.assertEqual(["cccady", "图图", "凯旋 · 10.26"], [batch["name"] for batch in data["batches"]])
        kaixuan = next(batch for batch in data["batches"] if batch["id"] == BATCH_ID)
        self.assertEqual(["2店"], kaixuan["stores"])
        self.assertEqual(4, len(kaixuan["rows"]))
        by_group = {row["source_group"]: row for row in kaixuan["rows"]}
        self.assertEqual("已上传", by_group["已上传成功"]["status"])
        self.assertEqual("需修正", by_group["报价缺失"]["status"])
        self.assertEqual("冻结", by_group["冻结的"]["status"])
        self.assertEqual("可上传", by_group["待上传"]["status"])
        self.assertTrue(all(row["files"]["output_file"]["exists"] for row in kaixuan["rows"]))
        self.assertEqual("圣诞印章", by_group["已上传成功"]["product_name"])

    def test_second_owner_import_preserves_kaixuan_and_keeps_filename_version(self):
        import_archive(self.archive, self.ledger, self.files)
        tutu_archive = self.root / "图图资料.zip"
        with zipfile.ZipFile(tutu_archive, "w") as output:
            output.writestr("10.26链接完整_WESSP_adult/金色皇冠V3_已改for adult.xlsm", b"tutu-v3")

        result = import_archive(
            tutu_archive,
            self.ledger,
            self.files,
            owner="图图",
            store_id="1店",
        )

        self.assertEqual("distribution-tutu-2026-10-26", result["batch_id"])
        data = payload(self.ledger)
        self.assertEqual(
            ["cccady", "图图 · 10.26", "凯旋 · 10.26"],
            [batch["name"] for batch in data["batches"]],
        )
        self.assertEqual(4, len(next(batch for batch in data["batches"] if batch["id"] == BATCH_ID)["rows"]))
        tutu = next(batch for batch in data["batches"] if batch["id"] == result["batch_id"])
        self.assertEqual(["1店"], tutu["stores"])
        self.assertEqual("金色皇冠", tutu["rows"][0]["product_name"])
        self.assertEqual(3, tutu["rows"][0]["output_versions"][-1]["version"])
        self.assertEqual("V3", tutu["rows"][0]["output_versions"][0]["label"])

    def test_image_flow_uses_only_current_amazon_link_and_keeps_images_on_reimport(self):
        import_archive(self.archive, self.ledger, self.files)
        data = load_ledger(self.ledger)
        rows = next(batch["rows"] for batch in data["batches"] if batch["id"] == BATCH_ID)
        amazon, supplier_only, replacement = rows[:3]
        amazon["link"] = "https://www.amazon.com/dp/B0ABCDEFGH"
        supplier_only["link"] = "https://detail.1688.com/offer/123.html"
        replacement["link"] = "https://www.amazon.com/dp/B0REPLACED"
        replacement["replaced_reference"] = {"link": "https://www.amazon.com/dp/B0OLDITEM00"}
        reference = self.root / "reference.jpg"
        reference.write_bytes(b"reference")
        amazon["image_groups"] = {"default": {"reference_files": [str(reference)], "status": "待生成"}}
        save_ledger(data, self.ledger)

        rendered = payload(self.ledger)
        by_id = {row["id"]: row for batch in rendered["batches"] for row in batch["rows"]}
        self.assertTrue(by_id[amazon["id"]]["image_source_available"])
        self.assertEqual(1, by_id[amazon["id"]]["image_group"]["reference_count"])
        self.assertFalse(by_id[supplier_only["id"]]["image_source_available"])
        self.assertFalse(by_id[replacement["id"]]["image_source_available"])
        self.assertEqual(reference.resolve(), referenced_file(reference, self.ledger, self.files))

        with patch("app.kaixuan_batch_workbench._fetch_reference_images", return_value={"count": 1}) as fetched:
            self.assertEqual({"count": 1}, fetch_reference_images(BATCH_ID, amazon["id"], ledger_path=self.ledger, files_dir=self.files))
            self.assertEqual([amazon["link"]], fetched.call_args.args[2])
        with patch("app.kaixuan_batch_workbench._start_image_generation", return_value={"status": "生成中"}) as started:
            self.assertEqual("生成中", start_image_generation(BATCH_ID, amazon["id"], ledger_path=self.ledger, files_dir=self.files)["status"])
            self.assertEqual(self.ledger, started.call_args.args[2])
        for row in (supplier_only, replacement):
            with self.assertRaisesRegex(ValueError, "亚马逊原链接"):
                fetch_reference_images(BATCH_ID, row["id"], ledger_path=self.ledger, files_dir=self.files)
            with self.assertRaisesRegex(ValueError, "亚马逊原链接"):
                start_image_generation(BATCH_ID, row["id"], ledger_path=self.ledger, files_dir=self.files)

        import_archive(self.archive, self.ledger, self.files)
        reimported = load_ledger(self.ledger)
        stored = next(row for batch in reimported["batches"] for row in batch["rows"] if row["id"] == amazon["id"])
        self.assertEqual(amazon["link"], stored["link"])
        self.assertEqual(amazon["image_groups"], stored["image_groups"])

    def test_export_generated_images_uses_distribution_desktop_folder(self):
        import_archive(self.archive, self.ledger, self.files)
        data = load_ledger(self.ledger)
        row = next(batch["rows"][0] for batch in data["batches"] if batch["id"] == BATCH_ID)
        row["link"] = "https://www.amazon.com/dp/B0ABCDEFGH"
        generated = self.root / "new.jpg"
        generated.write_bytes(b"new image")
        row["image_groups"] = {"default": {"generated_files": [str(generated)], "status": "已生成"}}
        save_ledger(data, self.ledger)

        result = export_generated_images_to_desktop(BATCH_ID, row["id"], ledger_path=self.ledger, desktop_dir=self.root)
        target = Path(result["path"])
        self.assertEqual("铺货新图组", target.parents[2].name)
        self.assertEqual(BATCH_ID, target.parents[1].name)
        self.assertEqual(b"new image", (target / "new.jpg").read_bytes())


if __name__ == "__main__":
    unittest.main()
