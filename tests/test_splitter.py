import unittest
from pathlib import Path
from tempfile import TemporaryDirectory
from types import SimpleNamespace
from unittest.mock import patch

import split_xhs_daily_reports_v6 as splitter


class CellParsingTests(unittest.TestCase):
    def test_self_closing_empty_cell_keeps_following_column(self):
        row = (
            b'<row r="2">'
            b'<c r="L2" t="inlineStr"><is><t>note</t></is></c>'
            b'<c r="M2" s="1"/>'
            b'<c r="N2"><v>37.15</v></c>'
            b"</row>"
        )

        values = splitter.parse_needed_cells(row, [], {12, 13, 14})

        self.assertEqual(values[12], "note")
        self.assertIsNone(values[13])
        self.assertEqual(values[14], 37.15)

    def test_consecutive_empty_cells_do_not_consume_next_value(self):
        row = (
            b'<row r="2">'
            b'<c r="M2"/>'
            b'<c r="N2"/>'
            b'<c r="O2"><v>8</v></c>'
            b"</row>"
        )

        values = splitter.parse_needed_cells(row, [], {13, 14, 15})

        self.assertIsNone(values[13])
        self.assertIsNone(values[14])
        self.assertEqual(values[15], 8)


class FormulaTranslationTests(unittest.TestCase):
    def test_progress_formula_uses_local_sheet_layout(self):
        formula = (
            'TEXT(MINIFS(投放规划数据!B:B,投放规划数据!A:A,C12),"mm/dd")'
            '+SUMIF(汇总数据源!$D:$D,项目进度!$C12,H12)'
        )

        translated = splitter.translate_progress_formula(
            formula,
            progress_col_offset=86,
            planning_col_offset=92,
        )

        self.assertEqual(
            translated,
            'TEXT(MINIFS(投放规划数据!CP:CP,投放规划数据!CO:CO,CK12),"mm/dd")'
            '+SUMIF(汇总数据源!$D:$D,项目进度!$CK12,CP12)',
        )

    def test_shared_formula_translation_respects_absolute_references(self):
        translated = splitter.translate_shared_formula(
            "IF($A3=B$2,C3,0)",
            delta_col=0,
            delta_row=9,
        )

        self.assertEqual(translated, "IF($A12=B$2,C12,0)")

    def test_progress_row_is_compacted_below_header(self):
        translated = splitter.translate_progress_formula(
            "ROW(A12)-2+$H12+项目进度!$C12+投放规划数据!B:B",
            progress_col_offset=86,
            planning_col_offset=92,
            progress_row_offset=-9,
        )

        self.assertEqual(
            translated,
            "ROW(CI3)-2+$CP3+项目进度!$CK3+投放规划数据!CP:CP",
        )

    def test_formula_text_literals_are_not_translated(self):
        translated = splitter.translate_progress_formula(
            'IF(A12="A1",B12,0)',
            progress_col_offset=86,
            planning_col_offset=92,
            progress_row_offset=-9,
        )

        self.assertEqual(translated, 'IF(CI3="A1",CJ3,0)')

    def test_external_workbook_reference_becomes_local_sheet_reference(self):
        translated = splitter.translate_progress_formula(
            "SUM('C:/old/[日报.xlsx]投放规划数据'!A:A)",
            progress_col_offset=86,
            planning_col_offset=92,
        )

        self.assertEqual(translated, "SUM(投放规划数据!CO:CO)")


class PackageCleanupTests(unittest.TestCase):
    def test_pivot_source_range_is_limited_to_project_rows(self):
        cache = (
            '<pivotCacheDefinition recordCount="100">'
            '<cacheFields count="4">'
            '<cacheField/><cacheField/><cacheField/>'
            '<cacheField><sharedItems count="2">'
            '<s v="旧项目"/><s v="其他项目"/>'
            '</sharedItems></cacheField>'
            '</cacheFields>'
            '<cacheSource><worksheetSource '
            'ref="A1:AC1048576" sheet="汇总数据源"/>'
            '</cacheSource>'
            '</pivotCacheDefinition>'
        ).encode("utf-8")

        patched = splitter.patch_pivot_cache_project(
            cache,
            "当前项目",
            summary_count=1056,
        )

        self.assertIn(b'ref="A1:AC1057"', patched)
        self.assertNotIn(b"1048576", patched)

    def test_workbook_does_not_force_duplicate_full_recalculation(self):
        workbook = (
            b'<workbook><calcPr calcMode="manual" '
            b'fullCalcOnLoad="1" forceFullCalc="1"/></workbook>'
        )
        pivot = (
            b'<pivotCacheDefinition refreshOnLoad="1" '
            b'enableRefresh="0"></pivotCacheDefinition>'
        )

        workbook = splitter.patch_calc_and_refresh(
            "xl/workbook.xml",
            workbook,
        )
        pivot = splitter.patch_calc_and_refresh(
            "xl/pivotCache/pivotCacheDefinition1.xml",
            pivot,
        )

        self.assertIn(b'calcMode="auto"', workbook)
        self.assertNotIn(b"fullCalcOnLoad", workbook)
        self.assertNotIn(b"forceFullCalc", workbook)
        self.assertIn(b'refreshOnLoad="0"', pivot)
        self.assertIn(b'enableRefresh="1"', pivot)

    def test_external_and_calc_chain_relationships_are_removed(self):
        relationships = (
            b'<Relationships>'
            b'<Relationship Id="r1" Type="x/externalLink" Target="externalLinks/a.xml"/>'
            b'<Relationship Id="r2" Type="x/calcChain" Target="calcChain.xml"/>'
            b'<Relationship Id="r3" Type="x/styles" Target="styles.xml"/>'
            b"</Relationships>"
        )

        cleaned = splitter.patch_package_links(
            "xl/_rels/workbook.xml.rels",
            relationships,
        )

        self.assertNotIn(b"externalLink", cleaned)
        self.assertNotIn(b"calcChain", cleaned)
        self.assertIn(b"styles.xml", cleaned)

    def test_pivot_cache_records_are_cleared(self):
        records = (
            '<pivotCacheRecords count="2">'
            '<r><s v="项目A"/></r><r><s v="项目B"/></r>'
            "</pivotCacheRecords>"
        ).encode("utf-8")

        cleaned = splitter.patch_pivot_cache_records(records)

        self.assertEqual(
            cleaned,
            b'<pivotCacheRecords count="0"></pivotCacheRecords>',
        )

    def test_unused_shared_strings_are_removed_and_reindexed(self):
        parts = {
            "xl/sharedStrings.xml": (
                '<sst count="3" uniqueCount="3">'
                "<si><t>保留A</t></si>"
                "<si><t>删除B</t></si>"
                "<si><t>保留C</t></si>"
                "</sst>"
            ).encode(
                "utf-8"
            ),
            "xl/worksheets/sheet1.xml": (
                b'<worksheet><sheetData><row r="1">'
                b'<c r="A1" t="s"><v>2</v></c>'
                b'<c r="B1" t="s"><v>0</v></c>'
                b"</row></sheetData></worksheet>"
            ),
        }

        splitter.compact_shared_strings(parts)

        self.assertNotIn("删除B".encode(), parts["xl/sharedStrings.xml"])
        self.assertIn(b'count="2" uniqueCount="2"', parts["xl/sharedStrings.xml"])
        self.assertIn(b'<c r="A1" t="s"><v>1</v></c>', parts["xl/worksheets/sheet1.xml"])
        self.assertIn(b'<c r="B1" t="s"><v>0</v></c>', parts["xl/worksheets/sheet1.xml"])

    def test_pivot_result_rows_are_cleared_but_headers_are_kept(self):
        sheet = (
            b'<worksheet><sheetData>'
            b'<row r="1"><c r="A1" t="inlineStr"><is><t>header</t></is></c></row>'
            b'<row r="2"><c r="A2"><v>12</v></c>'
            b'<c r="U2" t="inlineStr"><is><t>regular value</t></is></c>'
            b'<c r="V2"><f>A2</f><v>12</v></c></row>'
            b"</sheetData></worksheet>"
        )

        cleaned = splitter.clear_pivot_result_cells(
            sheet,
            [(1, 2, 20, 3)],
        )
        cleaned = splitter.clear_formula_cached_values(cleaned)

        self.assertIn(b'header', cleaned)
        self.assertNotIn(b'r="A2"', cleaned)
        self.assertIn(b"regular value", cleaned)
        self.assertIn(b'<c r="V2"><f>A2</f></c>', cleaned)


class SummaryLayoutTests(unittest.TestCase):
    @staticmethod
    def _new_order_source_header():
        # 7.24 新大日报：达人名称/现金消费提前，笔记id 移到 M，新增单元名称
        names = [
            "年", "月", "日", "归属项目", "阅读量", "发布形式",
            "达人名称", "现金消费", "日期", "账户名称", "计划名称",
            "广告类型", "笔记id", "优化目标", "账面消费", "展现量",
            "单元名称",
        ]
        return {i + 1: name for i, name in enumerate(names)}

    @staticmethod
    def _old_order_template_header():
        names = [
            "年", "月", "日", "归属项目", "阅读量", "发布形式",
            "日期", "账户名称", "计划名称", "广告类型", "达人名称",
            "笔记id", "优化目标", "账面消费", "展现量",
        ]
        return {i + 1: name for i, name in enumerate(names)}

    def test_layout_maps_reordered_columns_by_header_name(self):
        layout = splitter.resolve_summary_layout(
            self._new_order_source_header(),
            self._old_order_template_header(),
        )

        by_target = {tgt: src for src, tgt in layout.mapping}
        self.assertEqual(by_target[11], 7)   # 模板达人名称 <- 大日报 G
        self.assertEqual(by_target[12], 13)  # 模板笔记id <- 大日报 M
        self.assertEqual(by_target[7], 9)    # 模板日期 <- 大日报 I
        self.assertEqual(by_target[9], 11)   # 模板计划名称 <- 大日报 K
        self.assertEqual(layout.project_col, 4)
        self.assertEqual(layout.plan_col, 11)
        self.assertEqual(layout.note_col, 13)
        self.assertEqual(layout.target_max_col, 15)
        # 简化模板里没有现金消费/单元名称 -> 两列都被忽略并给出提示
        self.assertEqual(layout.dropped_source_names, ["现金消费", "单元名称"])
        self.assertEqual(layout.missing_template_names, [])

    def test_layout_missing_project_header_raises(self):
        source = self._new_order_source_header()
        del source[4]
        with self.assertRaisesRegex(ValueError, "归属项目"):
            splitter.resolve_summary_layout(
                source,
                self._old_order_template_header(),
            )

    def test_layout_reports_template_column_missing_in_source(self):
        source = self._new_order_source_header()
        template = self._old_order_template_header()
        template[16] = "现金消费"  # 模板保留了旧位置的现金消费 -> 名称映射仍能命中
        template[17] = "新指标"

        layout = splitter.resolve_summary_layout(source, template)

        by_target = {tgt: src for src, tgt in layout.mapping}
        self.assertEqual(by_target[16], 8)   # 现金消费按名称命中大日报 H
        self.assertIsNone(by_target[17])     # 新指标在大日报不存在
        self.assertEqual(layout.missing_template_names, ["新指标"])

    def test_map_source_to_target_uses_header_layout(self):
        layout = splitter.resolve_summary_layout(
            self._new_order_source_header(),
            self._old_order_template_header(),
        )
        values = {
            4: "项目A",      # 归属项目
            7: "达人甲",     # 达人名称（新位置 G）
            8: 1234.5,       # 现金消费（新位置 H）
            13: "note-1",    # 笔记id（新位置 M）
            15: 88.0,        # 账面消费（新位置 O）
        }

        row = splitter.map_source_to_target(values, layout)

        self.assertEqual(len(row), 15)
        self.assertEqual(row[3], "项目A")    # D 归属项目
        self.assertEqual(row[10], "达人甲")  # K 模板达人名称
        self.assertEqual(row[11], "note-1")  # L 模板笔记id
        self.assertEqual(row[13], 88.0)      # N 模板账面消费
        # 模板没有现金消费列 -> 不出现在行内；空位保持 None
        self.assertIsNone(row[6])            # G 模板日期 <- 大日报 I 未给值
        self.assertNotIn(1234.5, row)


class ExcelFinalizeTests(unittest.TestCase):
    def test_powershell_refresh_script_is_ascii_for_windows_powershell_5(self):
        script_path = Path(splitter.__file__).with_name(
            "refresh_xlsx_with_excel.ps1"
        )

        script_path.read_bytes().decode("ascii")

    def test_powershell_does_not_set_application_calculation_mode(self):
        script_path = Path(splitter.__file__).with_name(
            "refresh_xlsx_with_excel.ps1"
        )
        script = script_path.read_text(encoding="ascii")

        self.assertNotIn("$excel.Calculation =", script)
        self.assertIn("$excel.CalculateFull()", script)
        self.assertNotIn("CalculateFullRebuild", script)

    def test_non_windows_skips_excel_finalize(self):
        with (
            patch.object(splitter.sys, "platform", "darwin"),
            patch.object(splitter.subprocess, "run") as run,
        ):
            finalized = splitter.finalize_workbooks_with_excel(
                [Path("/tmp/report.xlsx")]
            )

        self.assertFalse(finalized)
        run.assert_not_called()

    def test_windows_passes_utf8_path_list_to_powershell(self):
        captured = {}

        def fake_run(command, check):
            list_path = Path(command[-1])
            captured["command"] = command
            captured["paths"] = list_path.read_text(
                encoding="utf-8-sig"
            ).splitlines()
            return SimpleNamespace(returncode=0)

        with TemporaryDirectory() as tmp:
            workbook = Path(tmp) / "中文项目.xlsx"
            with (
                patch.object(splitter.sys, "platform", "win32"),
                patch.object(
                    splitter.subprocess,
                    "run",
                    side_effect=fake_run,
                ),
            ):
                finalized = splitter.finalize_workbooks_with_excel(
                    [workbook]
                )

        self.assertTrue(finalized)
        self.assertEqual(captured["command"][0], "powershell.exe")
        self.assertEqual(captured["paths"], [str(workbook.resolve())])

    def test_windows_excel_failure_blocks_delivery(self):
        with (
            patch.object(splitter.sys, "platform", "win32"),
            patch.object(
                splitter.subprocess,
                "run",
                return_value=SimpleNamespace(returncode=1),
            ),
        ):
            with self.assertRaisesRegex(
                RuntimeError,
                "请勿直接发送当前文件",
            ):
                splitter.finalize_workbooks_with_excel(
                    [Path("/tmp/report.xlsx")]
                )


class OutputPublishingTests(unittest.TestCase):
    def test_report_only_publish_preserves_existing_workbooks(self):
        with TemporaryDirectory() as tmp:
            root = Path(tmp)
            output_dir = root / "output"
            staging_dir = root / "staging"
            output_dir.mkdir()
            staging_dir.mkdir()
            workbook = output_dir / "旧日报.xlsx"
            workbook.write_bytes(b"old")
            (output_dir / "未匹配项目.csv").write_text(
                "old",
                encoding="utf-8",
            )
            (staging_dir / "项目拆分清单.csv").write_text(
                "new",
                encoding="utf-8",
            )

            splitter.publish_split_outputs(
                staging_dir,
                output_dir,
                include_workbooks=False,
            )

            self.assertEqual(workbook.read_bytes(), b"old")
            self.assertFalse((output_dir / "未匹配项目.csv").exists())
            self.assertEqual(
                (output_dir / "项目拆分清单.csv").read_text(
                    encoding="utf-8"
                ),
                "new",
            )

    def test_successful_publish_replaces_existing_workbook_set(self):
        with TemporaryDirectory() as tmp:
            root = Path(tmp)
            output_dir = root / "output"
            staging_dir = root / "staging"
            output_dir.mkdir()
            staging_dir.mkdir()
            (output_dir / "旧日报.xlsx").write_bytes(b"old")
            (output_dir / "项目拆分清单.csv").write_text(
                "项目名,状态,行数,输出文件\n"
                "旧项目,已生成,1,旧日报.xlsx\n",
                encoding="utf-8-sig",
            )
            (staging_dir / "新日报.xlsx").write_bytes(b"new")
            (staging_dir / "项目拆分清单.csv").write_text(
                "manifest",
                encoding="utf-8",
            )

            splitter.publish_split_outputs(
                staging_dir,
                output_dir,
                include_workbooks=True,
            )

            self.assertFalse((output_dir / "旧日报.xlsx").exists())
            self.assertEqual(
                (output_dir / "新日报.xlsx").read_bytes(),
                b"new",
            )

    def test_publish_does_not_delete_unmanaged_workbooks(self):
        with TemporaryDirectory() as tmp:
            root = Path(tmp)
            output_dir = root / "output"
            staging_dir = root / "staging"
            output_dir.mkdir()
            staging_dir.mkdir()
            unrelated = output_dir / "其他业务文件.xlsx"
            unrelated.write_bytes(b"unrelated")
            (staging_dir / "新日报.xlsx").write_bytes(b"new")
            (staging_dir / "项目拆分清单.csv").write_text(
                "manifest",
                encoding="utf-8",
            )

            splitter.publish_split_outputs(
                staging_dir,
                output_dir,
                include_workbooks=True,
            )

            self.assertEqual(unrelated.read_bytes(), b"unrelated")


if __name__ == "__main__":
    unittest.main()
