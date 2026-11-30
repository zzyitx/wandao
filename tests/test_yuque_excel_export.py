import io
import json
import os
import shutil
import subprocess
import sys
import tempfile
import unittest
import urllib.parse
import zipfile
import zlib
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import patch
from xml.etree import ElementTree as ET

from plugins.yuque.backend import export_yuque
from plugins.yuque.backend.yuque_excel import (
    ExcelExportLimitError,
    decompress_lakesheet_bytes,
    lake_html_to_xlsx_bytes,
    lakesheet_content_to_xlsx_bytes,
    normalize_color_argb,
    read_xlsx_custom_properties,
)


NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS_PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships"
REPO_ROOT = Path(__file__).resolve().parents[1]


def make_lakesheet(payload: object) -> str:
    raw = json.dumps(payload, ensure_ascii=False, separators=(",", ":")).encode("utf-8")
    compressed = zlib.compress(raw).decode("latin-1")
    return json.dumps({"format": "lakesheet", "sheet": compressed}, ensure_ascii=True)


def open_xlsx(data: bytes) -> zipfile.ZipFile:
    return zipfile.ZipFile(io.BytesIO(data), "r")


def parse_xml(zf: zipfile.ZipFile, member: str) -> ET.Element:
    return ET.fromstring(zf.read(member))


def shared_strings(zf: zipfile.ZipFile) -> list[ET.Element]:
    root = parse_xml(zf, "xl/sharedStrings.xml")
    return list(root.findall(f"{{{NS_MAIN}}}si"))


def si_text(si: ET.Element) -> str:
    return "".join(t.text or "" for t in si.iter(f"{{{NS_MAIN}}}t"))


class YuqueExcelColorTests(unittest.TestCase):
    def test_normalizes_hex_rgb_rgba_named_and_dict_colors(self) -> None:
        self.assertEqual(normalize_color_argb("#f0a"), "FFFF00AA")
        self.assertEqual(normalize_color_argb("#1677ff"), "FF1677FF")
        self.assertEqual(normalize_color_argb("rgb(255, 0, 128)"), "FFFF0080")
        self.assertEqual(normalize_color_argb("rgba(255, 0, 0, 0.5)"), "FFFF8080")
        self.assertEqual(normalize_color_argb("#ff000080"), "FFFF7F7F")
        self.assertEqual(normalize_color_argb("red"), "FFFF4D4F")
        self.assertEqual(normalize_color_argb({"rgb": "#52c41a"}), "FF52C41A")
        self.assertIsNone(normalize_color_argb("transparent"))
        self.assertIsNone(normalize_color_argb("rgba(0, 0, 0, 0)"))


class YuqueLakeSheetExcelTests(unittest.TestCase):
    def test_lakesheet_exports_styles_colors_comments_merges_formulas_and_settings(self) -> None:
        sheet_payload = [
            {
                "name": "项目计划",
                "tabColor": "#1677ff",
                "showGridLines": False,
                "frozenRowCount": 1,
                "frozenColCount": 1,
                "autoFilter": "A1:E4",
                "rows": {"0": {"height": 36}, "3": {"hidden": True}},
                "columns": {"0": {"width": 180}, "4": {"hidden": True}},
                "mergeCells": [{"row": 0, "col": 0, "rowCount": 1, "colCount": 2}],
                "dataValidations": [
                    {
                        "sqref": "C2:C4",
                        "type": "list",
                        "options": ["未开始", "进行中", "已完成"],
                        "promptTitle": "状态",
                        "prompt": "请选择任务状态",
                    }
                ],
                "conditionalFormats": [
                    {
                        "sqref": "C2:C4",
                        "type": "containsText",
                        "operator": "containsText",
                        "text": "风险",
                        "formula": 'NOT(ISERROR(SEARCH("风险",C2)))',
                        "format": {"fc": "#cf1322", "bg": "#fff1f0", "bold": True},
                    }
                ],
                "comments": {
                    "1_0": {"value": "需要优先确认排期", "author": "产品经理", "time": "2026-11-01"},
                },
                "data": {
                    "0": {
                        "0": {
                            "v": "Q4 发布清单",
                            "fc": "#ffffff",
                            "bg": "#1677ff",
                            "fs": 14,
                            "ff": "PingFang SC",
                            "bl": 1,
                            "ht": 0,
                            "vt": 0,
                            "bd": {
                                "l": {"style": "medium", "color": "#0958d9"},
                                "r": {"style": "medium", "color": "#0958d9"},
                                "t": {"style": "medium", "color": "#0958d9"},
                                "b": {"style": "medium", "color": "#0958d9"},
                            },
                        },
                        "2": {"v": "状态", "bl": 1, "bg": "#f0f2f5"},
                        "3": {"v": "预算", "bl": 1, "bg": "#f0f2f5"},
                        "4": {"v": "隐藏备注", "bl": 1},
                    },
                    "1": {
                        "0": {
                            "v": "导出模块",
                            "fc": "#cf1322",
                            "bg": "#fff1f0",
                            "it": 1,
                            "un": 1,
                            "cl": 1,
                            "tb": 2,
                            "ti": 1,
                            "link": {"url": "https://www.yuque.com/team/book/plan", "tooltip": "查看详情"},
                        },
                        "1": {
                            "ct": {
                                "s": [
                                    {"v": "普通文本 ", "fc": "#262626"},
                                    {"v": "重点红色", "fc": "#ff0000", "bl": 1, "bg": "#fff3b0"},
                                    {"v": " 绿色标记", "fc": "#389e0d", "bg": "#d9f7be"},
                                ]
                            }
                        },
                        "2": {
                            "v": "进行中",
                            "checked": True,
                            "tags": [{"label": "P0", "color": "red"}],
                            "ps": {"value": "单元格内嵌批注", "author": "研发"},
                        },
                        "3": {
                            "v": 12500.5,
                            "ct": {"fa": "¥#,##0.00"},
                        },
                    },
                    "2": {
                        "0": {"v": "合计"},
                        "3": {"f": "=SUM(D2:D2)", "v": 12500.5, "ct": {"fa": "¥#,##0.00"}},
                    },
                },
            },
            {
                "name": "第二张表/含非法:字符*测试超长名称12345678901234567890",
                "celldata": [
                    {"r": 0, "c": 0, "v": {"v": "来自celldata", "bg": "#e6f4ff", "fc": "#0958d9"}},
                ],
            },
        ]

        xlsx_bytes = lakesheet_content_to_xlsx_bytes(
            make_lakesheet(sheet_payload),
            "Q4计划",
            doc_id="998877",
            source_url="https://www.yuque.com/team/book/q4",
            include_source=True,
            comments=[{"body": "文档级评论", "user": {"name": "审核人"}, "created_at": "2026-11-02"}],
        )

        with open_xlsx(xlsx_bytes) as zf:
            names = set(zf.namelist())
            # Core OOXML parts & comment/VML pair must all exist and parse as valid XML
            for required in (
                "[Content_Types].xml",
                "_rels/.rels",
                "docProps/custom.xml",
                "xl/workbook.xml",
                "xl/styles.xml",
                "xl/sharedStrings.xml",
                "xl/worksheets/sheet1.xml",
                "xl/worksheets/_rels/sheet1.xml.rels",
                "xl/comments1.xml",
                "xl/drawings/vmlDrawing1.vml",
                "xl/worksheets/sheet2.xml",
                "xl/worksheets/sheet3.xml",
                "xl/worksheets/sheet4.xml",
            ):
                self.assertIn(required, names, f"missing {required}")
                parse_xml(zf, required)

            # Workbook sheet names sanitized & deduplicated
            wb_xml = parse_xml(zf, "xl/workbook.xml")
            sheet_names = [s.attrib["name"] for s in wb_xml.findall(f".//{{{NS_MAIN}}}sheet")]
            self.assertEqual(sheet_names[0], "项目计划")
            self.assertLessEqual(len(sheet_names[1]), 31)
            self.assertNotIn("/", sheet_names[1])
            self.assertIn("批注与标注", sheet_names)
            self.assertIn("来源信息", sheet_names)

            # Sheet1 view settings: tabColor, showGridLines=0, freeze pane, autoFilter, merges, validations, CF, hyperlinks, legacyDrawing
            s1 = parse_xml(zf, "xl/worksheets/sheet1.xml")
            tab_color = s1.find(f".//{{{NS_MAIN}}}tabColor")
            self.assertIsNotNone(tab_color)
            self.assertEqual(tab_color.attrib["rgb"], "FF1677FF")
            sv = s1.find(f".//{{{NS_MAIN}}}sheetView")
            self.assertEqual(sv.attrib.get("showGridLines"), "0")
            pane = s1.find(f".//{{{NS_MAIN}}}pane")
            self.assertEqual(pane.attrib["xSplit"], "1")
            self.assertEqual(pane.attrib["ySplit"], "1")
            self.assertEqual(pane.attrib["state"], "frozen")
            self.assertEqual(s1.find(f".//{{{NS_MAIN}}}autoFilter").attrib["ref"], "A1:E4")
            merges = [m.attrib["ref"] for m in s1.findall(f".//{{{NS_MAIN}}}mergeCell")]
            self.assertIn("A1:B1", merges)
            self.assertEqual(len(s1.findall(f".//{{{NS_MAIN}}}dataValidation")), 1)
            self.assertEqual(len(s1.findall(f".//{{{NS_MAIN}}}conditionalFormatting")), 1)
            self.assertEqual(len(s1.findall(f".//{{{NS_MAIN}}}hyperlink")), 1)
            self.assertIsNotNone(s1.find(f".//{{{NS_MAIN}}}legacyDrawing"))

            # Hidden row & column preserved
            hidden_rows = [r.attrib["r"] for r in s1.findall(f".//{{{NS_MAIN}}}row") if r.attrib.get("hidden") == "1"]
            self.assertIn("4", hidden_rows)
            hidden_cols = [c.attrib["min"] for c in s1.findall(f".//{{{NS_MAIN}}}col") if c.attrib.get("hidden") == "1"]
            self.assertIn("5", hidden_cols)

            # Formula preserved on D3
            d3 = s1.find(f".//{{{NS_MAIN}}}c[@r='D3']")
            self.assertIsNotNone(d3)
            self.assertEqual(d3.find(f"{{{NS_MAIN}}}f").text, "SUM(D2:D2)")
            self.assertEqual(d3.find(f"{{{NS_MAIN}}}v").text, "12500.5")

            # Styles XML preserves font colors, background fills, borders, bold/italic/underline/strike, numFmts, dxfs
            styles_xml = parse_xml(zf, "xl/styles.xml")
            font_colors = {c.attrib.get("rgb") for c in styles_xml.findall(f".//{{{NS_MAIN}}}fonts/{{{NS_MAIN}}}font/{{{NS_MAIN}}}color")}
            self.assertIn("FFFFFFFF", font_colors)
            self.assertIn("FFCF1322", font_colors)
            fill_colors = {c.attrib.get("rgb") for c in styles_xml.findall(f".//{{{NS_MAIN}}}fills//{{{NS_MAIN}}}fgColor")}
            self.assertIn("FF1677FF", fill_colors)
            self.assertIn("FFFFF1F0", fill_colors)
            self.assertIn("FFFFF3B0", fill_colors)
            self.assertTrue(styles_xml.findall(f".//{{{NS_MAIN}}}fonts//{{{NS_MAIN}}}strike"))
            self.assertTrue(styles_xml.findall(f".//{{{NS_MAIN}}}fonts//{{{NS_MAIN}}}u"))
            self.assertTrue(styles_xml.findall(f".//{{{NS_MAIN}}}fonts//{{{NS_MAIN}}}i"))
            num_fmts = {nf.attrib["formatCode"] for nf in styles_xml.findall(f".//{{{NS_MAIN}}}numFmt")}
            self.assertIn("¥#,##0.00", num_fmts)
            self.assertEqual(styles_xml.find(f"{{{NS_MAIN}}}dxfs").attrib["count"], "1")

            # Rich text runs preserved in sharedStrings.xml with distinct colors & rFont
            sis = shared_strings(zf)
            rich_sis = [si for si in sis if si.findall(f"{{{NS_MAIN}}}r")]
            self.assertTrue(rich_sis)
            rich_colors = {c.attrib.get("rgb") for si in rich_sis for c in si.findall(f".//{{{NS_MAIN}}}color")}
            self.assertIn("FFFF0000", rich_colors)
            self.assertIn("FF389E0D", rich_colors)

            # Comments XML preserves sheet-level comments, cell-level ps comments, and multi-bg highlight annotations
            cmts_xml = parse_xml(zf, "xl/comments1.xml")
            cmt_map = {
                c.attrib["ref"]: "".join(t.text or "" for t in c.iter(f"{{{NS_MAIN}}}t"))
                for c in cmts_xml.findall(f".//{{{NS_MAIN}}}comment")
            }
            self.assertIn("A2", cmt_map)
            self.assertIn("需要优先确认排期", cmt_map["A2"])
            self.assertIn("C2", cmt_map)
            self.assertIn("单元格内嵌批注", cmt_map["C2"])
            self.assertIn("B2", cmt_map)
            self.assertIn("高亮标记", cmt_map["B2"])

            # VML drawing count matches comments count
            vml_xml = parse_xml(zf, "xl/drawings/vmlDrawing1.vml")
            vml_shapes = [el for el in vml_xml if el.tag.endswith("shape")]
            self.assertEqual(len(vml_shapes), len(cmt_map))

        # Custom properties readable for incremental export
        with tempfile.TemporaryDirectory() as tmp:
            xlsx_path = Path(tmp) / "test.xlsx"
            xlsx_path.write_bytes(xlsx_bytes)
            props = read_xlsx_custom_properties(xlsx_path)
            self.assertEqual(props.get("yuque_doc_id"), "998877")
            self.assertEqual(props.get("yuque_doc_format"), "lakesheet")

    def test_lakesheet_vstore_indexed_styles_offset_richtext_order_and_hidden(self) -> None:
        sheets_payload = [
            {
                "name": "隐藏草稿表",
                "index": 1,
                "hidden": True,
                "vStore": {
                    "style": ["b0_w7_h2"],
                    "style_backColor": ["#D9EAFC"],
                },
                "data": {
                    "0": {"0": {"v": "隐藏内容", "s": 0}},
                },
            },
            {
                "name": "主映射表",
                "index": 0,
                "frozenRow": 2,
                "frozenCol": 1,
                "vStore": {
                    "style": [
                        'b0_c0_w7_h2_v2_o3_z11_d{"top":{"color":"#D8DAD9","lineStyle":"normal"},"right":{"color":"#595959","lineStyle":"dash"}}',
                        "c1_t1",
                        "c2_s2_u1",
                        "b1_o3",
                        "o3",
                    ],
                    "style_backColor": ["#FADB14", "#FFFFFF"],
                    "style_color": ["#262626", "rgb(223, 42, 63)", "#1677FF"],
                    "type": ["n2", "n4_d2"],
                },
                "data": {
                    "0": {
                        "0": {"v": "标题单元格", "s": 0, "n": {"value": "单字母批注", "author": "测试"}},
                        "1": {"v": "收发通(Max: 150)", "s": 0, "r": [{"t": 4, "e": 11, "s": 1, "l": "https://example.com/spec"}]},
                        "2": {"v": {"class": "select", "value": ["已完成"], "optionId": "opt-1"}, "s": 4},
                        "3": {"v": 0.85, "s": 4, "t": 1},
                        "4": {"v": "斜体下划线", "s": 2},
                    },
                    "1": {
                        # Styled empty cell with visible fill & border must be preserved
                        "0": {"s": 0},
                        # Pure white borderless empty cell should be pruned
                        "1": {"s": 3},
                        # Plain borderless empty cell with only wrap should be pruned
                        "2": {"s": 4},
                    },
                },
            },
        ]
        raw = json.dumps(sheets_payload, ensure_ascii=False, separators=(",", ":")).encode("utf-8")
        envelope = {
            "format": "lakesheet",
            "version": "3.5.5",
            "useIndex": True,
            "sheet": zlib.compress(raw).decode("latin-1"),
            "notes": {"0": {"0:4": "来自顶层notes的批注"}},
            "selectOptions": {
                "opt-1": {"multi": False, "options": [{"value": "已完成", "color": "green"}]}
            },
        }
        xlsx_bytes = lakesheet_content_to_xlsx_bytes(
            json.dumps(envelope, ensure_ascii=True),
            "索引样式表",
            doc_id="555111",
            source_url="https://uifox-tech.yuque.com/team/book/sheet",
            include_source=True,
        )

        with open_xlsx(xlsx_bytes) as zf:
            wb_xml = parse_xml(zf, "xl/workbook.xml")
            sheet_nodes = wb_xml.findall(f".//{{{NS_MAIN}}}sheet")
            self.assertEqual([s.attrib["name"] for s in sheet_nodes], ["主映射表", "隐藏草稿表", "来源信息"])
            self.assertIsNone(sheet_nodes[0].attrib.get("state"))
            self.assertEqual(sheet_nodes[1].attrib.get("state"), "hidden")

            styles_xml = parse_xml(zf, "xl/styles.xml")
            fill_colors = {c.attrib.get("rgb") for c in styles_xml.findall(f".//{{{NS_MAIN}}}fills//{{{NS_MAIN}}}fgColor")}
            self.assertIn("FFFADB14", fill_colors)
            self.assertIn("FFD9EAFC", fill_colors)
            self.assertIn("FFF6FFED", fill_colors)  # green select option color

            font_colors = {c.attrib.get("rgb") for c in styles_xml.findall(f".//{{{NS_MAIN}}}fonts/{{{NS_MAIN}}}font/{{{NS_MAIN}}}color")}
            self.assertIn("FF262626", font_colors)
            self.assertIn("FF1677FF", font_colors)
            self.assertTrue(styles_xml.findall(f".//{{{NS_MAIN}}}fonts//{{{NS_MAIN}}}i"))
            self.assertTrue(styles_xml.findall(f".//{{{NS_MAIN}}}fonts//{{{NS_MAIN}}}u"))

            border_styles = {
                side.attrib.get("style")
                for b in styles_xml.findall(f".//{{{NS_MAIN}}}borders/{{{NS_MAIN}}}border")
                for side in b
                if side.attrib.get("style")
            }
            self.assertIn("thin", border_styles)
            self.assertIn("dashed", border_styles)

            # Offset-based rich text on B1 ("Max: 150" must be red + strike)
            sis = shared_strings(zf)
            rich_sis = [si for si in sis if si.findall(f"{{{NS_MAIN}}}r")]
            self.assertEqual(len(rich_sis), 1)
            runs = rich_sis[0].findall(f"{{{NS_MAIN}}}r")
            run_texts = ["".join(t.text or "" for t in r.iter(f"{{{NS_MAIN}}}t")) for r in runs]
            self.assertEqual(run_texts, ["收发通(", "Max: 150", ")"])
            mid_rpr = runs[1].find(f"{{{NS_MAIN}}}rPr")
            self.assertIsNotNone(mid_rpr.find(f"{{{NS_MAIN}}}strike"))
            self.assertEqual(mid_rpr.find(f"{{{NS_MAIN}}}color").attrib["rgb"], "FFDF2A3F")

            # Sheet1 checks: hyperlink from r.l, empty styled A2 preserved, B2/C2 pruned
            s1 = parse_xml(zf, "xl/worksheets/sheet1.xml")
            cell_refs = {c.attrib["r"] for c in s1.findall(f".//{{{NS_MAIN}}}c")}
            self.assertIn("A2", cell_refs)
            self.assertNotIn("B2", cell_refs)
            self.assertNotIn("C2", cell_refs)
            self.assertEqual(len(s1.findall(f".//{{{NS_MAIN}}}hyperlink")), 1)

            # Comments: cell.n on A1 + top-level envelope notes on E1
            cmts_xml = parse_xml(zf, "xl/comments1.xml")
            cmt_map = {
                c.attrib["ref"]: "".join(t.text or "" for t in c.iter(f"{{{NS_MAIN}}}t"))
                for c in cmts_xml.findall(f".//{{{NS_MAIN}}}comment")
            }
            self.assertIn("单字母批注", cmt_map.get("A1", ""))
            self.assertIn("来自顶层notes的批注", cmt_map.get("E1", ""))


class YuqueLakeDocumentExcelTests(unittest.TestCase):
    def test_lake_html_exports_highlights_labels_colors_tables_and_comments(self) -> None:
        label_val = "data:" + urllib.parse.quote(json.dumps({"label": "高优先级", "color": "red"}, ensure_ascii=False))
        html_doc = (
            '<h2 style="color:#0958d9; text-align:center;">一、评审结论</h2>'
            '<p>包含 <span style="color:#cf1322; font-weight:bold;">红色加粗</span>、'
            '<mark>黄色高亮标注</mark>、'
            '<span style="background-color:#d9f7be; text-decoration:underline line-through;">绿底双修饰</span>、'
            f'<card name="label" value="{label_val}"></card> 与 '
            '<span data-comment-id="c-101">划词评审段落</span>。</p>'
            '<blockquote class="lake-alert lake-alert-warning"><p>注意：发布前务必核对配置。</p></blockquote>'
            '<ul><li data-checked="true">已完成冒烟</li><li data-checked="false">待回归</li></ul>'
            "<table>"
            "<tr><th colspan=\"2\" style=\"background-color:#e6f4ff;\">模块汇总</th><th>负责人</th></tr>"
            '<tr><td rowspan="2" style="background-color:#fffbe6; color:#ad6800;">导出</td>'
            '<td><a href="https://files.example.test/spec.pdf">规格说明.pdf</a></td>'
            '<td style="text-align:right; color:#389e0d;">张三</td></tr>'
            '<tr><td>样式保留</td><td>李四</td></tr>'
            "</table>"
        )
        comments = [
            {"id": "c-101", "quote": "划词评审段落", "body": "这里需要补充回滚步骤", "user": {"name": "架构师"}, "created_at": "2026-11-10"},
        ]
        resource_map = {"https://files.example.test/spec.pdf": "attachments/12345678-spec.pdf"}

        xlsx_bytes = lake_html_to_xlsx_bytes(
            html_doc,
            "技术方案评审",
            doc_id="445566",
            source_url="https://www.yuque.com/team/book/review",
            include_source=True,
            comments=comments,
            resource_map=resource_map,
        )

        with open_xlsx(xlsx_bytes) as zf:
            wb_xml = parse_xml(zf, "xl/workbook.xml")
            sheet_names = [s.attrib["name"] for s in wb_xml.findall(f".//{{{NS_MAIN}}}sheet")]
            self.assertEqual(sheet_names, ["技术方案评审", "批注与标注"])

            s1 = parse_xml(zf, "xl/worksheets/sheet1.xml")
            # Embedded table colspan & rowspan preserved as merges
            merges = [m.attrib["ref"] for m in s1.findall(f".//{{{NS_MAIN}}}mergeCell")]
            self.assertTrue(any(ref.startswith("A") and ":B" in ref for ref in merges))
            self.assertTrue(any(ref.split(":")[0][0] == "A" and ref.split(":")[1][0] == "A" for ref in merges))

            # Localized attachment hyperlink written to sheet1 rels
            rels_xml = parse_xml(zf, "xl/worksheets/_rels/sheet1.xml.rels")
            targets = [r.attrib["Target"] for r in rels_xml.findall(f"{{{NS_PKG_REL}}}Relationship")]
            self.assertIn("attachments/12345678-spec.pdf", targets)

            # Inline highlights, status label, and selection comment attached as native comments
            cmts_xml = parse_xml(zf, "xl/comments1.xml")
            all_comment_text = "\n".join(
                "".join(t.text or "" for t in c.iter(f"{{{NS_MAIN}}}t"))
                for c in cmts_xml.findall(f".//{{{NS_MAIN}}}comment")
            )
            self.assertIn("高亮标注", all_comment_text)
            self.assertIn("状态标签：高优先级", all_comment_text)
            self.assertIn("这里需要补充回滚步骤", all_comment_text)

            # Colors present in styles & sharedStrings
            styles_xml = parse_xml(zf, "xl/styles.xml")
            fill_colors = {c.attrib.get("rgb") for c in styles_xml.findall(f".//{{{NS_MAIN}}}fills//{{{NS_MAIN}}}fgColor")}
            self.assertIn("FFFFFBE6", fill_colors)
            self.assertIn("FFE6F4FF", fill_colors)

            sis = shared_strings(zf)
            all_text = "\n".join(si_text(si) for si in sis)
            self.assertIn("【高优先级】", all_text)
            self.assertIn("☑ 已完成冒烟", all_text)
            self.assertIn("☐ 待回归", all_text)
            self.assertIn("语雀文档ID: 445566", all_text)


class YuqueExcelBackendIntegrationTests(unittest.TestCase):
    def test_parse_args_and_paths_support_excel_format(self) -> None:
        args = export_yuque.parse_args(
            ["--book-url", "https://www.yuque.com/team/book", "--output", "out", "--export-format", "excel"]
        )
        self.assertEqual(args.export_format, "excel")

        default_args = export_yuque.parse_args(["--book-url", "https://www.yuque.com/team/book", "--output", "out"])
        self.assertEqual(default_args.export_format, "markdown")

        with tempfile.TemporaryDirectory() as tmp:
            toc = [
                {"uuid": "dir1", "parent_uuid": "", "type": "TITLE", "title": "目录一"},
                {"uuid": "d1", "parent_uuid": "dir1", "type": "DOC", "doc_id": 101, "title": "需求表"},
            ]
            paths, _ = export_yuque.build_doc_paths(toc, Path(tmp), export_format="excel")
            self.assertTrue(str(paths["101"]).endswith("01-需求表.xlsx"))

    def test_export_book_excel_end_to_end_and_incremental_skip(self) -> None:
        toc = [
            {"uuid": "doc-sheet", "parent_uuid": "", "type": "DOC", "doc_id": 201, "url": "sheet-1", "title": "排期表", "level": 0},
            {"uuid": "doc-lake", "parent_uuid": "", "type": "DOC", "doc_id": 202, "url": "doc-1", "title": "周报", "level": 0},
        ]
        sheet_content = make_lakesheet(
            [{"name": "排期", "data": {"0": {"0": {"v": "任务", "fc": "#ffffff", "bg": "#1677ff", "bl": 1}}}}]
        )

        class FakeCdp:
            def __init__(self) -> None:
                self.calls = 0

            def evaluate(self, expression: str, timeout: int = 0) -> dict:
                self.calls += 1
                if "/api/docs/sheet-1" in expression:
                    return {
                        "data": {"id": 201, "title": "排期表", "slug": "sheet-1", "type": "Sheet", "format": "lakesheet", "content": sheet_content},
                        "isLakeSheet": True,
                        "comments": [],
                        "images": [],
                        "resources": [],
                    }
                return {
                    "data": {"id": 202, "title": "周报", "slug": "doc-1", "type": "Doc", "format": "lake"},
                    "rawContent": '<p><mark>重点事项</mark> <span style="color:#ff0000;">红色告警</span></p>',
                    "markdown": "# 周报\n\n重点事项 红色告警\n",
                    "comments": [{"id": "1", "body": "已阅", "user": {"name": "主管"}}],
                    "images": [],
                    "resources": [],
                }

            def close(self) -> None:
                return None

        with tempfile.TemporaryDirectory() as tmp:
            out_dir = Path(tmp) / "exports"
            args = export_yuque.parse_args(
                [
                    "--book-url",
                    "https://www.yuque.com/team/book",
                    "--output",
                    str(out_dir),
                    "--export-format",
                    "excel",
                    "--skip-auth-load",
                    "--request-delay",
                    "0",
                    "--request-jitter",
                    "0",
                ]
            )
            fake_cdp = FakeCdp()
            with patch.object(export_yuque, "connect_book_browser", return_value=(fake_cdp, None)), patch.object(
                export_yuque, "load_book", return_value={"book": {"id": 9, "slug": "book", "name": "研发库"}, "toc": toc}
            ), patch.object(export_yuque, "emit"):
                report = export_yuque.export_book(args)

            self.assertEqual(report["exportFormat"], "excel")
            self.assertEqual(report["exportedDocs"], 2)
            self.assertEqual(report["skippedDocs"], 0)
            xlsx_files = sorted(out_dir.glob("*.xlsx"))
            self.assertEqual(len(xlsx_files), 2)
            index_md = (out_dir / "00-知识库入口.md").read_text(encoding="utf-8")
            self.assertIn(".xlsx", index_md)

            # Incremental re-run must detect exported .xlsx files by custom yuque_doc_id and skip them
            inc_args = export_yuque.parse_args(
                [
                    "--book-url",
                    "https://www.yuque.com/team/book",
                    "--output",
                    str(out_dir),
                    "--export-format",
                    "excel",
                    "--incremental",
                    "--skip-auth-load",
                    "--request-delay",
                    "0",
                    "--request-jitter",
                    "0",
                ]
            )
            fake_cdp_2 = FakeCdp()
            with patch.object(export_yuque, "connect_book_browser", return_value=(fake_cdp_2, None)), patch.object(
                export_yuque, "load_book", return_value={"book": {"id": 9, "slug": "book", "name": "研发库"}, "toc": toc}
            ), patch.object(export_yuque, "emit"):
                inc_report = export_yuque.export_book(inc_args)

            self.assertEqual(inc_report["exportedDocs"], 0)
            self.assertEqual(inc_report["skippedDocs"], 2)
            self.assertEqual(fake_cdp_2.calls, 0)

    def test_provider_manifest_and_desktop_ui_expose_excel_export_format(self) -> None:
        manifest = json.loads((REPO_ROOT / "plugins" / "yuque" / "providers" / "yuque" / "provider.json").read_text(encoding="utf-8"))
        field_map = {item["name"]: item for item in manifest["fields"]}
        self.assertIn("export_format", field_map)
        self.assertEqual(field_map["export_format"]["arg"], "--export-format")
        option_values = {opt["value"] for opt in field_map["export_format"]["options"]}
        self.assertEqual(option_values, {"markdown", "excel"})

        index_html = (REPO_ROOT / "wandao_electron" / "renderer" / "index.html").read_text(encoding="utf-8")
        app_js = (REPO_ROOT / "wandao_electron" / "renderer" / "app.js").read_text(encoding="utf-8")
        self.assertIn('id="yuque-export-format"', index_html)
        self.assertIn('value="excel"', index_html)
        self.assertIn("yuque-export-format", app_js)
        self.assertIn("--export-format", app_js)


class YuqueExcelPrivacyAndLocalIndexTests(unittest.TestCase):
    def _assert_xlsx_has_no_source_leak(self, xlsx_bytes: bytes, *, doc_id: str, source_url: str) -> None:
        with open_xlsx(xlsx_bytes) as zf:
            names = set(zf.namelist())
            self.assertNotIn("docProps/custom.xml", names)
            for member in names:
                raw_text = zf.read(member).decode("utf-8", errors="ignore")
                self.assertNotIn(source_url, raw_text, f"{member} leaked source_url")
                self.assertNotIn(doc_id, raw_text, f"{member} leaked doc_id")
                self.assertNotIn("yuque_doc_id", raw_text, f"{member} leaked yuque_doc_id")
                self.assertNotIn("yuque_source_url", raw_text, f"{member} leaked yuque_source_url")

    def test_include_source_false_omits_custom_properties_and_visible_source_for_both_doc_types(self) -> None:
        doc_id = "88442211"
        source_url = "https://secret-corp.yuque.com/internal-team/private-book/secret-slug"

        lake_bytes = lake_html_to_xlsx_bytes(
            "<p>对外发布正文内容</p><table><tr><th>列1</th></tr><tr><td>数据</td></tr></table>",
            "对外说明",
            doc_id=doc_id,
            source_url=source_url,
            include_source=False,
        )
        self._assert_xlsx_has_no_source_leak(lake_bytes, doc_id=doc_id, source_url=source_url)

        sheet_bytes = lakesheet_content_to_xlsx_bytes(
            make_lakesheet([{"name": "对外报价", "data": {"0": {"0": {"v": "条目"}, "1": {"v": 100}}}}]),
            "对外报价表",
            doc_id=doc_id,
            source_url=source_url,
            include_source=False,
        )
        self._assert_xlsx_has_no_source_leak(sheet_bytes, doc_id=doc_id, source_url=source_url)
        with open_xlsx(sheet_bytes) as zf:
            wb_xml = parse_xml(zf, "xl/workbook.xml")
            sheet_names = [s.attrib["name"] for s in wb_xml.findall(f".//{{{NS_MAIN}}}sheet")]
            self.assertNotIn("来源信息", sheet_names)

    def test_no_source_excel_incremental_export_relies_on_local_index(self) -> None:
        toc = [
            {"uuid": "doc-sheet", "parent_uuid": "", "type": "DOC", "doc_id": 301, "url": "sheet-no-src", "title": "对外排期", "level": 0},
            {"uuid": "doc-lake", "parent_uuid": "", "type": "DOC", "doc_id": 302, "url": "doc-no-src", "title": "对外手册", "level": 0},
        ]
        sheet_content = make_lakesheet(
            [{"name": "计划", "data": {"0": {"0": {"v": "里程碑"}}}}]
        )

        class FakeCdp:
            def __init__(self) -> None:
                self.calls = 0

            def evaluate(self, expression: str, timeout: int = 0) -> dict:
                self.calls += 1
                if "/api/docs/sheet-no-src" in expression:
                    return {
                        "data": {"id": 301, "title": "对外排期", "slug": "sheet-no-src", "type": "Sheet", "format": "lakesheet", "content": sheet_content},
                        "isLakeSheet": True,
                        "comments": [],
                        "images": [],
                        "resources": [],
                    }
                return {
                    "data": {"id": 302, "title": "对外手册", "slug": "doc-no-src", "type": "Doc", "format": "lake"},
                    "rawContent": "<p>干净正文</p>",
                    "markdown": "# 对外手册\n\n干净正文\n",
                    "comments": [],
                    "images": [],
                    "resources": [],
                }

            def close(self) -> None:
                return None

        with tempfile.TemporaryDirectory() as tmp:
            out_dir = Path(tmp) / "exports"
            args = export_yuque.parse_args(
                [
                    "--book-url",
                    "https://secret.yuque.com/team/book",
                    "--output",
                    str(out_dir),
                    "--export-format",
                    "excel",
                    "--no-source",
                    "--skip-auth-load",
                    "--request-delay",
                    "0",
                    "--request-jitter",
                    "0",
                ]
            )
            fake_cdp = FakeCdp()
            with patch.object(export_yuque, "connect_book_browser", return_value=(fake_cdp, None)), patch.object(
                export_yuque, "load_book", return_value={"book": {"id": 9, "slug": "book", "name": "保密库"}, "toc": toc}
            ), patch.object(export_yuque, "emit"):
                report = export_yuque.export_book(args)

            self.assertEqual(report["exportedDocs"], 2)
            xlsx_files = sorted(out_dir.glob("*.xlsx"))
            self.assertEqual(len(xlsx_files), 2)
            for xlsx_file in xlsx_files:
                self.assertEqual(read_xlsx_custom_properties(xlsx_file), {})
                self._assert_xlsx_has_no_source_leak(
                    xlsx_file.read_bytes(),
                    doc_id="301" if "排期" in xlsx_file.name else "302",
                    source_url="https://secret.yuque.com/team/book",
                )

            index_file = out_dir / ".wandao" / "yuque-export-index.json"
            self.assertTrue(index_file.is_file())

            # Inject a path-traversal entry to verify scan_exported_docs safely ignores it
            idx_payload = json.loads(index_file.read_text(encoding="utf-8"))
            idx_payload["formats"]["excel"]["999"] = {"path": "../outside.xlsx"}
            index_file.write_text(json.dumps(idx_payload, ensure_ascii=False), encoding="utf-8")
            scanned = export_yuque.scan_exported_docs(out_dir, export_format="excel")
            self.assertEqual(set(scanned.keys()), {"301", "302"})

            # Incremental re-run with --no-source skips both via local index
            inc_args = export_yuque.parse_args(
                [
                    "--book-url",
                    "https://secret.yuque.com/team/book",
                    "--output",
                    str(out_dir),
                    "--export-format",
                    "excel",
                    "--no-source",
                    "--incremental",
                    "--skip-auth-load",
                    "--request-delay",
                    "0",
                    "--request-jitter",
                    "0",
                ]
            )
            fake_cdp_2 = FakeCdp()
            with patch.object(export_yuque, "connect_book_browser", return_value=(fake_cdp_2, None)), patch.object(
                export_yuque, "load_book", return_value={"book": {"id": 9, "slug": "book", "name": "保密库"}, "toc": toc}
            ), patch.object(export_yuque, "emit"):
                inc_report = export_yuque.export_book(inc_args)

            self.assertEqual(inc_report["exportedDocs"], 0)
            self.assertEqual(inc_report["skippedDocs"], 2)
            self.assertEqual(fake_cdp_2.calls, 0)

            # Deleting one exported file causes only that file to be re-exported
            xlsx_files[0].unlink()
            fake_cdp_3 = FakeCdp()
            with patch.object(export_yuque, "connect_book_browser", return_value=(fake_cdp_3, None)), patch.object(
                export_yuque, "load_book", return_value={"book": {"id": 9, "slug": "book", "name": "保密库"}, "toc": toc}
            ), patch.object(export_yuque, "emit"):
                inc_report_2 = export_yuque.export_book(inc_args)

            self.assertEqual(inc_report_2["exportedDocs"], 1)
            self.assertEqual(inc_report_2["skippedDocs"], 1)
            self.assertEqual(fake_cdp_3.calls, 1)


class YuqueMemoryBudgetProtectionTests(unittest.TestCase):
    def test_html_table_huge_rowspan_colspan_fails_before_expansion(self) -> None:
        evil_html = '<table><tr><td rowspan="10000" colspan="10000">boom</td></tr></table>'
        with self.assertRaises(ExcelExportLimitError):
            lake_html_to_xlsx_bytes(evil_html, "恶意表格", include_source=False)

    def test_html_table_cumulative_spans_exceeding_budget_fails_before_expansion(self) -> None:
        rows = "".join('<tr><td rowspan="5" colspan="10">cell</td></tr>' for _ in range(5))
        html_doc = f"<table>{rows}</table>"
        # 5 cells * 50 span = 250 cells (+ title row) > 120 budget
        with self.assertRaises(ExcelExportLimitError):
            lake_html_to_xlsx_bytes(html_doc, "累计超限表", include_source=False, max_cells=120)

        # Within budget succeeds cleanly
        ok_bytes = lake_html_to_xlsx_bytes(html_doc, "合法表", include_source=False, max_cells=300)
        with open_xlsx(ok_bytes) as zf:
            parse_xml(zf, "xl/worksheets/sheet1.xml")

    def test_lakesheet_border_range_huge_expansion_fails_before_allocation(self) -> None:
        payload = [
            {
                "name": "边框炸弹",
                "config": {
                    "borderInfo": [
                        {
                            "rangeType": "range",
                            "borderType": "border-all",
                            "style": "thin",
                            "color": "#000000",
                            "range": [{"row": [0, 50000], "column": [0, 1000]}],
                        }
                    ]
                },
                "data": {"0": {"0": {"v": "ok"}}},
            }
        ]
        with self.assertRaises(ExcelExportLimitError):
            lakesheet_content_to_xlsx_bytes(make_lakesheet(payload), "边框炸弹", include_source=False)

    def test_lakesheet_styled_merge_huge_expansion_fails_before_allocation(self) -> None:
        payload = [
            {
                "name": "合并炸弹",
                "mergeCells": [{"row": 0, "col": 0, "rowCount": 10000, "colCount": 1000}],
                "data": {"0": {"0": {"v": "大合并", "bg": "#fff3b0"}}},
            }
        ]
        with self.assertRaises(ExcelExportLimitError):
            lakesheet_content_to_xlsx_bytes(make_lakesheet(payload), "合并炸弹", include_source=False)

    def test_lakesheet_decompression_bomb_is_capped_for_excel_and_markdown(self) -> None:
        # Compress 4 MiB of zeros into a few KiB
        bomb_raw = b"[" + b" " * (4 * 1024 * 1024) + b"]"
        zlib_bomb = zlib.compress(bomb_raw)
        self.assertLess(len(zlib_bomb), 16 * 1024)

        with self.assertRaises(ExcelExportLimitError):
            decompress_lakesheet_bytes(zlib_bomb, max_bytes=256 * 1024)

        envelope = json.dumps({"format": "lakesheet", "sheet": zlib_bomb.decode("latin-1")}, ensure_ascii=True)
        with self.assertRaises(ExcelExportLimitError):
            lakesheet_content_to_xlsx_bytes(envelope, "解压炸弹", max_decompressed_bytes=256 * 1024)
        with self.assertRaises(export_yuque.ExportError):
            export_yuque.lakesheet_content_to_markdown(envelope, "解压炸弹", max_decompressed_bytes=256 * 1024)

        # Raw deflate bomb is also capped
        comp = zlib.compressobj(wbits=-zlib.MAX_WBITS)
        raw_deflate_bomb = comp.compress(bomb_raw) + comp.flush()
        with self.assertRaises(ExcelExportLimitError):
            decompress_lakesheet_bytes(raw_deflate_bomb, max_bytes=256 * 1024)

        # Exact limit succeeds
        exact_payload = b'[{"name":"ok","data":{}}]'
        self.assertEqual(
            decompress_lakesheet_bytes(zlib.compress(exact_payload), max_bytes=len(exact_payload)),
            exact_payload,
        )

    def test_lakesheet_markdown_sparse_far_coordinates_respects_cell_budget(self) -> None:
        payload = [
            {
                "name": "稀疏炸弹",
                "data": {
                    "0": {"0": {"v": "起点"}},
                    "10000": {"10000": {"v": "终点"}},
                },
            }
        ]
        with self.assertRaises(export_yuque.ExportError):
            export_yuque.lakesheet_content_to_markdown(make_lakesheet(payload), "稀疏表格")

    def test_batch_export_isolates_limit_error_to_offending_document(self) -> None:
        toc = [
            {"uuid": "d1", "parent_uuid": "", "type": "DOC", "doc_id": 401, "url": "ok-sheet", "title": "正常表格", "level": 0},
            {"uuid": "d2", "parent_uuid": "", "type": "DOC", "doc_id": 402, "url": "evil-doc", "title": "恶意文档", "level": 0},
            {"uuid": "d3", "parent_uuid": "", "type": "DOC", "doc_id": 403, "url": "ok-doc", "title": "正常文档", "level": 0},
        ]
        ok_sheet = make_lakesheet([{"name": "Sheet1", "data": {"0": {"0": {"v": "正常"}}}}])

        class FakeCdp:
            def evaluate(self, expression: str, timeout: int = 0) -> dict:
                if "/api/docs/ok-sheet" in expression:
                    return {
                        "data": {"id": 401, "title": "正常表格", "slug": "ok-sheet", "type": "Sheet", "format": "lakesheet", "content": ok_sheet},
                        "isLakeSheet": True,
                        "comments": [],
                        "images": [],
                        "resources": [],
                    }
                if "/api/docs/evil-doc" in expression:
                    return {
                        "data": {"id": 402, "title": "恶意文档", "slug": "evil-doc", "type": "Doc", "format": "lake"},
                        "rawContent": '<table><tr><td rowspan="10000" colspan="10000">boom</td></tr></table>',
                        "markdown": "# 恶意文档\n",
                        "comments": [],
                        "images": [],
                        "resources": [],
                    }
                return {
                    "data": {"id": 403, "title": "正常文档", "slug": "ok-doc", "type": "Doc", "format": "lake"},
                    "rawContent": "<p>第三篇正常导出</p>",
                    "markdown": "# 正常文档\n\n第三篇正常导出\n",
                    "comments": [],
                    "images": [],
                    "resources": [],
                }

            def close(self) -> None:
                return None

        with tempfile.TemporaryDirectory() as tmp:
            out_dir = Path(tmp) / "exports"
            args = export_yuque.parse_args(
                [
                    "--book-url",
                    "https://www.yuque.com/team/book",
                    "--output",
                    str(out_dir),
                    "--export-format",
                    "excel",
                    "--no-source",
                    "--skip-auth-load",
                    "--request-delay",
                    "0",
                    "--request-jitter",
                    "0",
                ]
            )
            with patch.object(export_yuque, "connect_book_browser", return_value=(FakeCdp(), None)), patch.object(
                export_yuque, "load_book", return_value={"book": {"id": 9, "slug": "book", "name": "批量测试库"}, "toc": toc}
            ), patch.object(export_yuque, "emit"):
                report = export_yuque.export_book(args)

            self.assertEqual(report["exportedDocs"], 2)
            self.assertEqual(len(report["failures"]), 1)
            self.assertEqual(report["failures"][0]["title"], "恶意文档")
            exported_names = sorted(p.name for p in out_dir.glob("*.xlsx"))
            self.assertEqual(exported_names, ["01-正常表格.xlsx", "03-正常文档.xlsx"])
            # Failed doc must not be recorded in local index
            scanned = export_yuque.scan_exported_docs(out_dir, export_format="excel")
            self.assertEqual(set(scanned.keys()), {"401", "403"})

    def test_installed_plugin_layout_boots_export_yuque_without_plugins_package(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            tmp_root = Path(tmp)
            installed_plugin = tmp_root / "installed-plugins" / "yuque" / "1.0.9"
            shutil.copytree(REPO_ROOT / "plugins" / "yuque", installed_plugin)

            runtime_dir = tmp_root / "runtime"
            runtime_dir.mkdir()
            shutil.copytree(REPO_ROOT / "wandao_core", runtime_dir / "wandao_core")
            shutil.copy2(REPO_ROOT / "wandao_cli.py", runtime_dir / "wandao_cli.py")

            env = dict(os.environ)
            env["PYTHONPATH"] = str(runtime_dir)
            script_path = installed_plugin / "backend" / "export_yuque.py"
            proc = subprocess.run(
                [sys.executable, str(script_path), "--help"],
                cwd=str(tmp_root),
                env=env,
                capture_output=True,
                text=True,
                timeout=30,
                check=False,
            )
            self.assertEqual(proc.returncode, 0, msg=f"stderr={proc.stderr}\nstdout={proc.stdout}")
            self.assertIn("--export-format", proc.stdout)

    def test_excel_export_drop_failed_images_strips_remote_urls_from_hyperlinks(self) -> None:
        failed_img_https = "https://cdn.nlark.com/yuque/0/2026/png/secret-token/failed-img.png"
        failed_card_http = "http://cdn.nlark.com/yuque/0/2026/png/secret-token/card-img.png"
        card_value = "data:" + urllib.parse.quote(json.dumps({"src": failed_card_http, "name": "架构图"}))
        raw_html = (
            f'<h1>图文文档</h1>'
            f'<p><img src="{failed_img_https}" alt="流程图"/></p>'
            f'<p><card name="image" value="{card_value}"></card></p>'
        )
        toc = [
            {"uuid": "d1", "parent_uuid": "", "type": "DOC", "doc_id": 501, "url": "img-doc", "title": "图片文档", "level": 0},
        ]

        class FakeCdp:
            def evaluate(self, expression: str, timeout: int = 0) -> dict:
                return {
                    "data": {"id": 501, "title": "图片文档", "slug": "img-doc", "type": "Doc", "format": "lake"},
                    "rawContent": raw_html,
                    "markdown": f"# 图片文档\n\n![流程图]({failed_img_https})\n",
                    "comments": [],
                    "images": [failed_img_https],
                    "resources": [
                        {"url": failed_card_http, "kind": "image", "title": "架构图"},
                    ],
                }

            def close(self) -> None:
                return None

        with tempfile.TemporaryDirectory() as tmp:
            drop_dir = Path(tmp) / "drop"
            drop_args = export_yuque.parse_args(
                [
                    "--book-url",
                    "https://www.yuque.com/team/book",
                    "--output",
                    str(drop_dir),
                    "--export-format",
                    "excel",
                    "--drop-failed-images",
                    "--no-source",
                    "--skip-auth-load",
                    "--request-delay",
                    "0",
                    "--request-jitter",
                    "0",
                ]
            )
            with patch.object(export_yuque, "connect_book_browser", return_value=(FakeCdp(), None)), patch.object(
                export_yuque, "load_book", return_value={"book": {"id": 10, "slug": "book", "name": "图片测试库"}, "toc": toc}
            ), patch.object(
                export_yuque, "download_resource", side_effect=RuntimeError("403 Forbidden")
            ) as download_mock, patch.object(export_yuque, "emit"):
                report = export_yuque.export_book(drop_args)

            self.assertEqual(download_mock.call_count, 2)
            self.assertEqual(report["exportedDocs"], 1)
            xlsx_path = drop_dir / "01-图片文档.xlsx"
            self.assertTrue(xlsx_path.is_file())
            with open_xlsx(xlsx_path.read_bytes()) as zf:
                for member in zf.namelist():
                    content = zf.read(member).decode("utf-8", errors="ignore")
                    self.assertNotIn("secret-token", content, msg=f"Leaked failed image URL in {member}")
                    self.assertNotIn("failed-img.png", content, msg=f"Leaked failed image URL in {member}")
                    self.assertNotIn("card-img.png", content, msg=f"Leaked failed image URL in {member}")
                self.assertNotIn("xl/worksheets/_rels/sheet1.xml.rels", zf.namelist())

            # Conversely, default keep_remote_images=True preserves remote URLs.
            keep_dir = Path(tmp) / "keep"
            keep_args = export_yuque.parse_args(
                [
                    "--book-url",
                    "https://www.yuque.com/team/book",
                    "--output",
                    str(keep_dir),
                    "--export-format",
                    "excel",
                    "--no-source",
                    "--skip-auth-load",
                    "--request-delay",
                    "0",
                    "--request-jitter",
                    "0",
                ]
            )
            with patch.object(export_yuque, "connect_book_browser", return_value=(FakeCdp(), None)), patch.object(
                export_yuque, "load_book", return_value={"book": {"id": 10, "slug": "book", "name": "图片测试库"}, "toc": toc}
            ), patch.object(
                export_yuque, "download_resource", side_effect=RuntimeError("403 Forbidden")
            ), patch.object(export_yuque, "emit"):
                export_yuque.export_book(keep_args)

            with open_xlsx((keep_dir / "01-图片文档.xlsx").read_bytes()) as zf:
                rels_xml = zf.read("xl/worksheets/_rels/sheet1.xml.rels").decode("utf-8")
                self.assertIn("failed-img.png", rels_xml)
                self.assertIn("card-img.png", rels_xml)


if __name__ == "__main__":
    unittest.main()
