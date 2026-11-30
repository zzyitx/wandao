from __future__ import annotations

import importlib.util
import io
import json
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path
from unittest.mock import patch
from xml.etree import ElementTree as ET


REPO_ROOT = Path(__file__).resolve().parents[1]
MODULE_PATH = REPO_ROOT / "plugins" / "dingtalk" / "backend" / "import_dingtalk.py"
if str(REPO_ROOT) not in sys.path:
    sys.path.insert(0, str(REPO_ROOT))
SPEC = importlib.util.spec_from_file_location("wandao_dingtalk_import", MODULE_PATH)
assert SPEC and SPEC.loader
dingtalk_import = importlib.util.module_from_spec(SPEC)
sys.modules[SPEC.name] = dingtalk_import
SPEC.loader.exec_module(dingtalk_import)


class DingTalkImportTests(unittest.TestCase):
    def create_source_tree(self, root: Path) -> Path:
        source = root / "导入根目录"
        (source / "01-图文").mkdir(parents=True)
        (source / "02-嵌套" / "03-更深").mkdir(parents=True)
        (source / "assets").mkdir()
        (source / "assets" / "图片.png").write_bytes(b"png-test-data")
        (source / "assets" / "未引用.png").write_bytes(b"unused-image")
        (source / "00-说明.md").write_text("# 说明\n", encoding="utf-8")
        (source / "01-图文" / "图文.md").write_text(
            "# 图文\n\n![本地图片](../assets/%E5%9B%BE%E7%89%87.png)\n\n<img src=\"../assets/图片.png\">\n",
            encoding="utf-8",
        )
        (source / "02-嵌套" / "03-更深" / "正文.txt").write_text("纯文本", encoding="utf-8")
        (source / "无法导入.pdf").write_bytes(b"not-a-pdf")
        return source

    def test_parse_target_url_supports_folder_and_node_links(self) -> None:
        self.assertEqual(
            dingtalk_import.parse_target_url("https://docs.dingtalk.com/i/desktop/folders/folder_123?from=copy"),
            "folder_123",
        )
        self.assertEqual(
            dingtalk_import.parse_target_url("https://alidocs.dingtalk.com/i/nodes/node_456"),
            "node_456",
        )
        with self.assertRaises(dingtalk_import.ExportError):
            dingtalk_import.parse_target_url("https://example.com/i/desktop/folders/not-dingtalk")

    def test_rewrite_markdown_images_uses_opaque_placeholders_and_keeps_remote_urls(self) -> None:
        with tempfile.TemporaryDirectory() as temporary:
            root = Path(temporary)
            source = self.create_source_tree(root)
            markdown_path = source / "01-图文" / "图文.md"
            resources: dict[str, object] = {}
            rewritten, local_resources, references, warnings = dingtalk_import.rewrite_markdown_images(
                markdown_path.read_text(encoding="utf-8"),
                document_path=markdown_path,
                source_root=source,
                resource_cache=resources,
            )
            self.assertEqual(references, 2)
            self.assertEqual(len(local_resources), 1)
            self.assertIn("wandao-resource://image-", rewritten)
            self.assertNotIn("../assets/图片.png", rewritten)
            self.assertEqual(warnings, [])

            remote, remote_resources, remote_refs, remote_warnings = dingtalk_import.rewrite_markdown_images(
                "![远程](https://example.com/image.png)\n![缺失](missing.png)\n",
                document_path=markdown_path,
                source_root=source,
                resource_cache={},
            )
            self.assertIn("https://example.com/image.png", remote)
            self.assertEqual(remote_resources, [])
            self.assertEqual(remote_refs, 0)
            self.assertEqual(remote_warnings[0]["error"], "本地图片不存在，已保留原链接")

    def test_build_plan_preserves_document_folders_but_not_assets_only_folder(self) -> None:
        with tempfile.TemporaryDirectory() as temporary:
            source = self.create_source_tree(Path(temporary))
            args = dingtalk_import.parse_args([
                "--target-url", "https://docs.dingtalk.com/i/desktop/folders/target_123",
                "--source-dir", str(source),
                "--plan",
            ])
            plan = dingtalk_import.build_import_plan(args)
            self.assertEqual([doc.relative_path.as_posix() for doc in plan.documents], [
                "00-说明.md", "01-图文/图文.md", "02-嵌套/03-更深/正文.txt",
            ])
            self.assertEqual([doc.title for doc in plan.documents], ["说明", "图文", "正文"])
            self.assertEqual(plan.folders, [("图文",), ("嵌套",), ("嵌套", "更深")])
            self.assertNotIn(("assets",), plan.folders)
            self.assertEqual(len(plan.referenced_resources), 1)
            skipped = {item["path"]: item["reason"] for item in plan.skipped_files}
            self.assertIn("无法导入.pdf", skipped)
            self.assertIn("assets/未引用.png", skipped)

    def test_keep_number_prefix_preserves_original_filenames_and_folder_names(self) -> None:
        with tempfile.TemporaryDirectory() as temporary:
            source = self.create_source_tree(Path(temporary))
            args = dingtalk_import.parse_args([
                "--target-url", "https://docs.dingtalk.com/i/desktop/folders/target_123",
                "--source-dir", str(source),
                "--plan",
                "--keep-number-prefix",
            ])
            plan = dingtalk_import.build_import_plan(args)
            self.assertEqual([doc.title for doc in plan.documents], ["00-说明", "图文", "正文"])
            self.assertEqual(plan.folders, [("01-图文",), ("02-嵌套",), ("02-嵌套", "03-更深")])

    def test_strip_export_number_prefix_keeps_dates_and_non_empty_fallback(self) -> None:
        self.assertEqual(dingtalk_import.strip_export_number_prefix("56-邮件通知模板"), "邮件通知模板")
        self.assertEqual(dingtalk_import.strip_export_number_prefix("10-业务文档"), "业务文档")
        self.assertEqual(dingtalk_import.strip_export_number_prefix("2026-11-30-会议纪要"), "2026-11-30-会议纪要")
        self.assertEqual(dingtalk_import.strip_export_number_prefix("2025-Q1规划"), "2025-Q1规划")
        self.assertEqual(dingtalk_import.strip_export_number_prefix("01-"), "01-")

    def test_resolve_target_folder_falls_back_to_alternate_dingtalk_host_on_auth_error(self) -> None:
        class FakeCdp:
            def __init__(self) -> None:
                self.navigated: list[str] = []

            def navigate(self, url: str) -> None:
                self.navigated.append(url)

            def evaluate(self, _expression: str, timeout: int = 0):
                host = "docs.dingtalk.com" if self.navigated else "alidocs.dingtalk.com"
                return {"host": host, "pathname": "/i/nodes/node_456", "readyState": "complete", "navToken": ""}

        cdp = FakeCdp()
        calls = 0

        def fake_call(_cdp, method, uuid, timeout=0):
            nonlocal calls
            calls += 1
            self.assertEqual(method, "targetInfo")
            self.assertEqual(uuid, "node_456")
            if calls == 1:
                raise dingtalk_import.ExportError("钉钉登录已失效，请重新登录并保存会话。（域名=alidocs.dingtalk.com, HTTP 401, 52600001: 未知错误）（接口：targetInfo）")
            return {"dentryUuid": "node_456", "name": "GPT项目文档", "isFolder": True}

        with patch.object(dingtalk_import, "call_import_helper", side_effect=fake_call):
            result = dingtalk_import.resolve_target_folder(cdp, "https://alidocs.dingtalk.com/i/nodes/node_456")
        self.assertEqual(calls, 2)
        self.assertEqual(cdp.navigated, ["https://docs.dingtalk.com/i/nodes/node_456"])
        self.assertEqual(result["dentryUuid"], "node_456")

    def test_import_one_uses_first_supported_document_when_no_file_is_chosen(self) -> None:
        with tempfile.TemporaryDirectory() as temporary:
            source = self.create_source_tree(Path(temporary))
            args = dingtalk_import.parse_args([
                "--target-url", "https://docs.dingtalk.com/i/desktop/folders/target_123",
                "--source-dir", str(source),
                "--import-one",
            ])
            plan = dingtalk_import.build_import_plan(args)
            self.assertEqual([doc.relative_path.as_posix() for doc in plan.documents], ["00-说明.md"])

    def test_helper_uses_content_type_and_does_not_expose_temporary_urls(self) -> None:
        helper = dingtalk_import.DINGTALK_IMPORT_HELPER_JS
        self.assertEqual(dingtalk_import.IMPORT_HELPER_VERSION, 3)
        self.assertIn("fetchAccessToken", helper)
        self.assertIn("TOKEN_CACHE_TTL_MS", helper)
        self.assertIn("'Content-Type':item.contentType", helper)
        self.assertIn("conflictHandleStrategy:'return_existing_dentry'", helper)
        self.assertIn("wandao-resource:\\/\\/", helper)
        self.assertIn("resources.set(resourceId", helper)
        self.assertIn("result.failReason", helper)
        self.assertIn("150000", helper)
        self.assertNotIn("return {resourceId, accessUrl", helper)

    def test_save_import_auth_summary_reuses_profile_without_second_fetch(self) -> None:
        with tempfile.TemporaryDirectory() as temporary:
            auth_file = Path(temporary) / ".dingtalk_auth.json"
            args = dingtalk_import.parse_args(["--auth-file", str(auth_file), "--profile-dir", temporary])
            with patch.object(dingtalk_import, "call_import_helper", return_value={"loggedIn": True, "displayName": "测试用户"}) as helper_call:
                summary = dingtalk_import.save_import_auth_summary(args, object())
            helper_call.assert_called_once()
            self.assertEqual(summary["displayName"], "测试用户")
            saved = json.loads(auth_file.read_text(encoding="utf-8"))
            self.assertTrue(saved["loggedIn"])
            self.assertEqual(saved["displayName"], "测试用户")

    def test_call_import_helper_formats_cdp_js_exception(self) -> None:
        class FakeCdp:
            def evaluate(self, expression, timeout=0):
                if "window.__wandaoDingTalkImport =" in expression:
                    return True
                raise dingtalk_import.ExportError(
                    "Page evaluation failed: {'exceptionId': 21, "
                    "'text': 'Uncaught (in promise) Error: 钉钉登录已失效，请重新登录并保存会话。（页面=https://alidocs.dingtalk.com, HTTP 401）', "
                    "'exception': {'description': 'Error: 钉钉登录已失效，请重新登录并保存会话。（页面=https://alidocs.dingtalk.com, HTTP 401）\\n at fetchAccessToken (<anonymous>:55:13)'}}"
                )

        with self.assertRaises(dingtalk_import.ExportError) as ctx:
            dingtalk_import.call_import_helper(FakeCdp(), "createFolder", "parent", "目录")
        self.assertIn("HTTP 401", str(ctx.exception))
        self.assertIn("（接口：createFolder）", str(ctx.exception))
        self.assertNotIn("exceptionId", str(ctx.exception))

    def test_ensure_folder_creates_nested_structure_once(self) -> None:
        created: list[tuple[str, str]] = []

        def fake_call(_cdp, method, *args, **_kwargs):
            self.assertEqual(method, "createFolder")
            parent, name = args
            created.append((parent, name))
            return {"dentryUuid": f"id-{name}"}

        folder_map: dict[str, str] = {}
        with patch.object(dingtalk_import, "call_import_helper", side_effect=fake_call):
            dingtalk_import._ensure_folder(
                object(), folder_map=folder_map, checkpoint=None,
                parts=("根目录",), parent_uuid="target",
            )
            dingtalk_import._ensure_folder(
                object(), folder_map=folder_map, checkpoint=None,
                parts=("根目录", "子目录"), parent_uuid="target",
            )
            result = dingtalk_import._ensure_folder(
                object(), folder_map=folder_map, checkpoint=None,
                parts=("根目录", "子目录", "更深层"), parent_uuid="target",
            )
        self.assertEqual(result, "id-更深层")
        self.assertEqual(created, [("target", "根目录"), ("id-根目录", "子目录"), ("id-子目录", "更深层")])
        self.assertEqual(folder_map["根目录/子目录/更深层"], "id-更深层")

    def test_import_documents_creates_tree_uploads_image_once_and_writes_report(self) -> None:
        class FakeCdp:
            def close(self) -> None:
                return None

        with tempfile.TemporaryDirectory() as temporary:
            source = self.create_source_tree(Path(temporary))
            args = dingtalk_import.parse_args([
                "--target-url", "https://docs.dingtalk.com/i/desktop/folders/target_123",
                "--source-dir", str(source),
                "--import-all", "--yes", "--request-delay", "0", "--request-jitter", "0",
            ])
            created_folders: list[tuple[str, str]] = []
            imported: list[dict[str, object]] = []
            finishes: list[str] = []

            def fake_call(_cdp, method, *call_args, **_kwargs):
                if method == "clear":
                    return {"cleared": True}
                if method == "createFolder":
                    parent, name = call_args
                    created_folders.append((str(parent), str(name)))
                    return {"dentryUuid": f"folder-{name}"}
                if method == "beginUpload":
                    return {"resourceId": str(call_args[0])}
                if method == "appendUpload":
                    return {"resourceId": str(call_args[0]), "chunks": 1}
                if method == "finishUpload":
                    finishes.append(str(call_args[0]))
                    return {"resourceId": str(call_args[0]), "size": 12}
                if method == "importDocument":
                    payload = call_args[0]
                    imported.append(payload)
                    return {"dentryUuid": f"doc-{len(imported)}", "status": 0}
                raise AssertionError(method)

            with (
                patch.object(dingtalk_import, "connect_dingtalk_browser", return_value=(FakeCdp(), None)),
                patch.object(dingtalk_import, "resolve_target_folder", return_value={"dentryUuid": "target", "name": "目标", "resolvedFrom": "folder"}),
                patch.object(dingtalk_import, "call_import_helper", side_effect=fake_call),
                patch.object(dingtalk_import, "default_data_dir", return_value=Path(temporary) / "wandao-data"),
            ):
                report = dingtalk_import.import_documents(args)

            self.assertEqual(report["importedDocs"], 3)
            self.assertEqual(report["imageUploads"], 1)
            self.assertEqual(len(imported), 3)
            self.assertTrue(all(item["fileSize"] == 12 for item in imported))
            self.assertIn(("target", source.name), created_folders)
            report_file = Path(report["reportFile"])
            self.assertTrue(report_file.is_file())
            self.assertFalse((source / "00-钉钉导入报告.json").exists())
            persisted = json.loads(report_file.read_text(encoding="utf-8"))
            self.assertEqual(persisted["importedDocs"], 3)
            self.assertGreaterEqual(len(finishes), 4)  # one image plus three documents

    def test_file_content_type_maps_office_and_spreadsheet_formats_explicitly(self) -> None:
        with patch.object(dingtalk_import.mimetypes, "guess_type", return_value=(None, None)):
            self.assertEqual(
                dingtalk_import._file_content_type(Path("report.xlsx"), "xlsx"),
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )
            self.assertEqual(
                dingtalk_import._file_content_type(Path("legacy.xls"), "xls"),
                "application/vnd.ms-excel",
            )
            self.assertEqual(
                dingtalk_import._file_content_type(Path("data.csv"), "csv"),
                "text/csv",
            )
            self.assertEqual(
                dingtalk_import._file_content_type(Path("data.tsv"), "tsv"),
                "text/tab-separated-values",
            )
            self.assertEqual(
                dingtalk_import._file_content_type(Path("doc.docx"), "docx"),
                "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            )

    def test_delimited_table_to_xlsx_bytes_preserves_types_leading_zeros_and_text_safety(self) -> None:
        csv_text = (
            "工号,姓名,金额,身份证号,备注\r\n"
            "00123,张三,128.5,110101199001011234,\"=SUM(A1:A2)\"\r\n"
            "00456,李四,-42,13800138000,\"含\x00控制字符与\n换行\"\r\n"
        )
        raw = dingtalk_import.delimited_table_to_xlsx_bytes(csv_text, delimiter=",", sheet_name="01:员工/明细表")
        with zipfile.ZipFile(io.BytesIO(raw), mode="r") as archive:
            names = set(archive.namelist())
            self.assertTrue({
                "[Content_Types].xml",
                "_rels/.rels",
                "xl/workbook.xml",
                "xl/_rels/workbook.xml.rels",
                "xl/styles.xml",
                "xl/sharedStrings.xml",
                "xl/worksheets/sheet1.xml",
            }.issubset(names))
            workbook_xml = ET.fromstring(archive.read("xl/workbook.xml"))
            ns = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
            sheet_el = workbook_xml.find(".//m:sheet", ns)
            self.assertIsNotNone(sheet_el)
            assert sheet_el is not None
            self.assertEqual(sheet_el.attrib["name"], "01_员工_明细表")

            sst_xml = ET.fromstring(archive.read("xl/sharedStrings.xml"))
            sst = ["".join(si.itertext()) for si in sst_xml.findall(".//m:si", ns)]
            sheet_xml = ET.fromstring(archive.read("xl/worksheets/sheet1.xml"))
            cells = {
                cell.attrib["r"]: (cell.attrib.get("t", ""), (cell.find("m:v", ns).text if cell.find("m:v", ns) is not None else ""))
                for cell in sheet_xml.findall(".//m:c", ns)
            }
            # Leading-zero ID, 18-digit ID, and formula-like text stay shared strings (never formula evaluated or truncated).
            self.assertEqual(cells["A2"][0], "s")
            self.assertEqual(sst[int(cells["A2"][1])], "00123")
            self.assertEqual(cells["D2"][0], "s")
            self.assertEqual(sst[int(cells["D2"][1])], "110101199001011234")
            self.assertEqual(cells["E2"][0], "s")
            self.assertEqual(sst[int(cells["E2"][1])], "=SUM(A1:A2)")
            # Standard finite numbers become numeric cells.
            self.assertEqual(cells["C2"], ("", "128.5"))
            self.assertEqual(cells["C3"], ("", "-42"))
            # XML control chars stripped while preserving newline.
            self.assertEqual(sst[int(cells["E3"][1])], "含控制字符与\n换行")

        # Empty CSV still yields a valid empty workbook.
        empty_xlsx = dingtalk_import.delimited_table_to_xlsx_bytes("", delimiter=",", sheet_name="")
        with zipfile.ZipFile(io.BytesIO(empty_xlsx), mode="r") as archive:
            self.assertIn("xl/worksheets/sheet1.xml", archive.namelist())

    def test_spreadsheet_plan_and_import_supports_xlsx_xls_csv_tsv_and_yuque_export(self) -> None:
        from plugins.yuque.backend.yuque_excel import lake_html_to_xlsx_bytes

        class FakeCdp:
            def close(self) -> None:
                return None

        with tempfile.TemporaryDirectory() as temporary:
            source = Path(temporary) / "表格导入集"
            source.mkdir()
            (source / "01-语雀导出表.xlsx").write_bytes(
                lake_html_to_xlsx_bytes(
                    "<h1>排期</h1><table><tr><th>任务</th><th>工时</th></tr><tr><td>研发</td><td>8</td></tr></table>",
                    title="语雀导出表",
                )
            )
            (source / "02-旧版报表.xls").write_bytes(b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1fake-xls-body")
            (source / "03-销售清单.csv").write_bytes("地区,销售额\n华东,1000\n".encode("gb18030"))
            (source / "04-指标明细.tsv").write_bytes("\ufeff指标\t数值\n转化率\t0.25\n".encode("utf-8"))

            args = dingtalk_import.parse_args([
                "--target-url", "https://docs.dingtalk.com/i/desktop/folders/target_123",
                "--source-dir", str(source),
                "--import-all", "--yes", "--request-delay", "0", "--request-jitter", "0",
            ])
            plan = dingtalk_import.build_import_plan(args)
            plan_payload = dingtalk_import.plan_json(plan)
            self.assertEqual(plan_payload["totalDocs"], 4)
            self.assertEqual(plan_payload["spreadsheetCount"], 4)
            docs_by_path = {item["path"]: item for item in plan_payload["documents"]}
            self.assertEqual(docs_by_path["01-语雀导出表.xlsx"]["documentType"], 1)
            self.assertEqual(docs_by_path["01-语雀导出表.xlsx"]["documentTypeName"], "表格")
            self.assertEqual(docs_by_path["01-语雀导出表.xlsx"]["uploadSuffix"], "xlsx")
            self.assertEqual(docs_by_path["02-旧版报表.xls"]["uploadSuffix"], "xls")
            self.assertEqual(docs_by_path["03-销售清单.csv"]["uploadSuffix"], "xlsx")
            self.assertEqual(docs_by_path["03-销售清单.csv"]["convertedFrom"], "csv")
            self.assertEqual(docs_by_path["04-指标明细.tsv"]["uploadSuffix"], "xlsx")
            self.assertEqual(docs_by_path["04-指标明细.tsv"]["convertedFrom"], "tsv")

            uploads: list[dict[str, object]] = []
            imports: list[dict[str, object]] = []

            def fake_call(_cdp, method, *call_args, **_kwargs):
                if method == "clear":
                    return {"cleared": True}
                if method == "createFolder":
                    return {"dentryUuid": f"folder-{call_args[1]}"}
                if method == "beginUpload":
                    uploads.append(dict(call_args[1]))
                    return {"resourceId": str(call_args[0])}
                if method == "appendUpload":
                    return {"resourceId": str(call_args[0]), "chunks": 1}
                if method == "finishUpload":
                    return {"resourceId": str(call_args[0]), "size": uploads[-1]["size"]}
                if method == "importDocument":
                    payload = dict(call_args[0])
                    imports.append(payload)
                    return {"dentryUuid": f"sheet-{len(imports)}", "status": 0}
                raise AssertionError(method)

            with (
                patch.object(dingtalk_import, "connect_dingtalk_browser", return_value=(FakeCdp(), None)),
                patch.object(dingtalk_import, "resolve_target_folder", return_value={"dentryUuid": "target", "name": "目标", "resolvedFrom": "folder"}),
                patch.object(dingtalk_import, "call_import_helper", side_effect=fake_call),
                patch.object(dingtalk_import, "default_data_dir", return_value=Path(temporary) / "wandao-data"),
            ):
                report = dingtalk_import.import_documents(args)

            self.assertEqual(report["importedDocs"], 4)
            self.assertEqual(report["spreadsheetCount"], 4)
            self.assertEqual(report["failures"], [])
            self.assertEqual(
                [(item["name"], item["suffix"], item["documentType"]) for item in imports],
                [
                    ("语雀导出表", "xlsx", 1),
                    ("旧版报表", "xls", 1),
                    ("销售清单", "xlsx", 1),
                    ("指标明细", "xlsx", 1),
                ],
            )
            self.assertEqual(
                [(item["name"], item["suffix"], item["contentType"]) for item in uploads],
                [
                    ("01-语雀导出表.xlsx", "xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"),
                    ("02-旧版报表.xls", "xls", "application/vnd.ms-excel"),
                    ("03-销售清单.xlsx", "xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"),
                    ("04-指标明细.xlsx", "xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"),
                ],
            )

    def test_prepare_document_rejects_empty_or_corrupt_spreadsheets(self) -> None:
        with tempfile.TemporaryDirectory() as temporary:
            root = Path(temporary)
            bad_xlsx = root / "损坏.xlsx"
            bad_xlsx.write_bytes(b"not-a-zip")
            doc_bad = dingtalk_import._make_document(bad_xlsx, root)
            assert doc_bad is not None
            with self.assertRaises(dingtalk_import.ExportError) as bad_ctx:
                dingtalk_import.prepare_document(doc_bad, root, {})
            self.assertIn("无效的 Excel (.xlsx) 文件", str(bad_ctx.exception))

            missing_wb_xlsx = root / "缺工作簿.xlsx"
            with zipfile.ZipFile(missing_wb_xlsx, mode="w") as archive:
                archive.writestr("hello.txt", "world")
            doc_missing = dingtalk_import._make_document(missing_wb_xlsx, root)
            assert doc_missing is not None
            with self.assertRaises(dingtalk_import.ExportError) as wb_ctx:
                dingtalk_import.prepare_document(doc_missing, root, {})
            self.assertIn("缺少工作簿结构", str(wb_ctx.exception))

            empty_xls = root / "空表格.xls"
            empty_xls.write_bytes(b"")
            doc_empty = dingtalk_import._make_document(empty_xls, root)
            assert doc_empty is not None
            with self.assertRaises(dingtalk_import.ExportError) as empty_ctx:
                dingtalk_import.prepare_document(doc_empty, root, {})
            self.assertIn("表格文件为空", str(empty_ctx.exception))

    def test_build_plan_preserves_distinct_folders_when_stripped_names_collide(self) -> None:
        with tempfile.TemporaryDirectory() as temporary:
            source = Path(temporary) / "客户资料库"
            (source / "01-客户").mkdir(parents=True)
            (source / "02-客户").mkdir(parents=True)
            (source / "03-01-客户").mkdir(parents=True)
            (source / "04-研发" / "01-资料").mkdir(parents=True)
            (source / "01-客户" / "报告.txt").write_text("客户A报告", encoding="utf-8")
            (source / "02-客户" / "报告.txt").write_text("客户B报告", encoding="utf-8")
            (source / "03-01-客户" / "报告.txt").write_text("客户C报告", encoding="utf-8")
            (source / "04-研发" / "01-资料" / "说明.txt").write_text("研发说明", encoding="utf-8")

            args = dingtalk_import.parse_args([
                "--target-url", "https://docs.dingtalk.com/i/desktop/folders/target_123",
                "--source-dir", str(source),
                "--plan",
            ])
            plan = dingtalk_import.build_import_plan(args)
            docs_by_path = {doc.relative_path.as_posix(): doc for doc in plan.documents}
            self.assertEqual(docs_by_path["01-客户/报告.txt"].folders, ("01-客户",))
            self.assertEqual(docs_by_path["02-客户/报告.txt"].folders, ("02-客户",))
            self.assertEqual(docs_by_path["03-01-客户/报告.txt"].folders, ("03-01-客户",))
            # Unrelated non-colliding sibling folders still strip their numeric prefixes cleanly.
            self.assertEqual(docs_by_path["04-研发/01-资料/说明.txt"].folders, ("研发", "资料"))
            self.assertEqual(
                plan.folders,
                [("01-客户",), ("02-客户",), ("03-01-客户",), ("研发",), ("研发", "资料")],
            )
            payload = dingtalk_import.plan_json(plan)
            conflict_sources = {item["sourcePath"] for item in payload["folderConflicts"]}
            self.assertEqual(conflict_sources, {"01-客户", "02-客户", "03-01-客户"})

            # Single-document modes (--import-one / --source-file with --source-dir) stay consistent with full plan.
            one_args = dingtalk_import.parse_args([
                "--target-url", "https://docs.dingtalk.com/i/desktop/folders/target_123",
                "--source-dir", str(source),
                "--import-one",
            ])
            one_plan = dingtalk_import.build_import_plan(one_args)
            self.assertEqual(one_plan.documents[0].folders, ("01-客户",))

            file_args = dingtalk_import.parse_args([
                "--target-url", "https://docs.dingtalk.com/i/desktop/folders/target_123",
                "--source-dir", str(source),
                "--source-file", str(source / "02-客户" / "报告.txt"),
                "--import-one",
            ])
            file_plan = dingtalk_import.build_import_plan(file_args)
            self.assertEqual(file_plan.documents[0].folders, ("02-客户",))
            self.assertEqual({item["sourcePath"] for item in file_plan.folder_conflicts}, {"02-客户"})


if __name__ == "__main__":
    unittest.main()
