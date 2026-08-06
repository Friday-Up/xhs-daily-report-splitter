import os
import unittest
import zipfile
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import patch

import send_xhs_daily_emails as mailer


def _cell(ref, value):
    if isinstance(value, str):
        return f'<c r="{ref}" t="inlineStr"><is><t>{value}</t></is></c>'
    return f'<c r="{ref}"><v>{value}</v></c>'


def write_by_project_xlsx(path: Path, first_pivot_project: str) -> None:
    """构造一个带 BY项目 双透视布局的最小 xlsx（项目汇总 + 按日期）。"""
    header = ["项目", "现金消费", "CTR", "综合得分"]
    rows_xml = [
        [_cell("A1", "项目"), _cell("B1", "现金消费"), _cell("C1", "CTR"), _cell("D1", "综合得分")],
        [_cell("A2", first_pivot_project), _cell("B2", 245999.19), _cell("C2", 0.03), _cell("D2", 74)],
        [_cell("A3", "总计"), _cell("B3", 245999.19), _cell("C3", 0.03), _cell("D3", 74)],
        [],
        [_cell("A5", "归属项目"), _cell("B5", "(全部)")],
        [_cell("A6", "项目"), _cell("B6", "现金消费"), _cell("C6", "CTR"), _cell("D6", "综合得分")],
        [_cell("A7", "(空白)"), _cell("B7", 0), _cell("C7", 0), _cell("D7", 0)],
        [_cell("A8", 46224), _cell("B8", 1016.0564), _cell("C8", 0.0019), _cell("D8", 2)],
        [_cell("A9", "2026/7/20"), _cell("B9", 0), _cell("C9", 0), _cell("D9", 0)],
        [_cell("A10", "总计"), _cell("B10", 245999.19), _cell("C10", 0.03), _cell("D10", 74)],
    ]
    sheet_rows = []
    for i, cells in enumerate(rows_xml, 1):
        sheet_rows.append(f'<row r="{i}">' + "".join(cells) + "</row>")
    sheet_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<worksheet xmlns="{mailer.NS_MAIN}"><sheetData>'
        + "".join(sheet_rows)
        + "</sheetData></worksheet>"
    )
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr(
            "[Content_Types].xml",
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/>'
            '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
            '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
            "</Types>",
        )
        zf.writestr(
            "_rels/.rels",
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
            "</Relationships>",
        )
        zf.writestr(
            "xl/_rels/workbook.xml.rels",
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>'
            "</Relationships>",
        )
        zf.writestr(
            "xl/workbook.xml",
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            f'<workbook xmlns="{mailer.NS_MAIN}" xmlns:r="{mailer.NS_REL}">'
            f'<sheets><sheet name="{mailer.PIVOT_SHEET_NAME}" sheetId="1" r:id="rId1"/></sheets>'
            "</workbook>",
        )
        zf.writestr("xl/worksheets/sheet1.xml", sheet_xml)


class ByProjectTableTests(unittest.TestCase):
    def test_extracts_date_rows_and_total_from_refreshed_file(self):
        with TemporaryDirectory() as tmp:
            xlsx = Path(tmp) / "测试项目A.xlsx"
            write_by_project_xlsx(xlsx, "测试项目A")

            result = mailer.extract_by_project_table(xlsx, "测试项目A")

            self.assertIsNotNone(result)
            headers, rows = result
            self.assertEqual(headers, ["日期", "现金消费", "CTR", "综合得分"])
            # (空白) 行被跳过，2 个日期行 + 总计
            self.assertEqual(len(rows), 3)
            self.assertEqual(rows[0], (["2026/7/21", "1016.06", "0.19%", "2"], False))
            self.assertEqual(rows[1], (["2026/7/20", "0.00", "0.00%", "0"], False))
            self.assertEqual(rows[2], (["总计", "245999.19", "3.00%", "74"], True))

    def test_rejects_stale_pivot_cache_from_other_project(self):
        with TemporaryDirectory() as tmp:
            xlsx = Path(tmp) / "测试项目A.xlsx"
            write_by_project_xlsx(xlsx, "别人的项目")

            self.assertIsNone(mailer.extract_by_project_table(xlsx, "测试项目A"))

    def test_returns_none_when_sheet_missing(self):
        with TemporaryDirectory() as tmp:
            xlsx = Path(tmp) / "plain.xlsx"
            mailer.write_simple_xlsx(xlsx, ["A"], [["1"]])

            self.assertIsNone(mailer.extract_by_project_table(xlsx, "测试项目A"))

    def test_serial_date_and_metric_formatting(self):
        self.assertEqual(mailer._parse_serial_date("46224"), "2026/7/21")
        self.assertEqual(mailer._parse_serial_date("2026-07-21"), "2026/7/21")
        self.assertIsNone(mailer._parse_serial_date("123"))
        self.assertIsNone(mailer._parse_serial_date("测试项目A"))
        self.assertEqual(mailer._format_metric("CTR", "0.0300"), "3.00%")
        self.assertEqual(mailer._format_metric("阅读量", "12351"), "12351")
        self.assertEqual(mailer._format_metric("现金消费", "1016.0564"), "1016.06")
        self.assertEqual(mailer._format_metric("综合得分", "73.6"), "74")

    def test_html_body_contains_table_and_stays_compact(self):
        with TemporaryDirectory() as tmp:
            xlsx = Path(tmp) / "测试项目A.xlsx"
            write_by_project_xlsx(xlsx, "测试项目A")
            table = mailer.extract_by_project_table(xlsx, "测试项目A")
            html = mailer.compose_html_body(
                "Dear，请查收。", mailer.build_pivot_table_html(*table)
            )

            self.assertIn("2026/7/21", html)
            self.assertIn("Dear，请查收。", html)
            self.assertLess(html.index("Dear，请查收。"), html.index("<table"))

    def test_send_one_email_uses_multipart_alternative_with_html(self):
        sent = {}

        class FakeSMTP:
            def __init__(self, *args, **kwargs):
                pass

            def __enter__(self):
                return self

            def __exit__(self, *args):
                return False

            def ehlo(self):
                pass

            def starttls(self):
                pass

            def login(self, user, password):
                pass

            def sendmail(self, sender, recipients, message):
                sent["message"] = message

        with TemporaryDirectory() as tmp:
            attachment = Path(tmp) / "附件.xlsx"
            mailer.write_simple_xlsx(attachment, ["A"], [["1"]])
            with patch("smtplib.SMTP", FakeSMTP):
                mailer.send_one_email(
                    smtp_host="smtp.example.com",
                    smtp_port=25,
                    user="u",
                    password="p",
                    sender="s@example.com",
                    recipients=["r@example.com"],
                    cc=[],
                    subject="主题",
                    body="纯文本正文",
                    attachment_path=attachment,
                    use_tls=False,
                    html_body="<html><body>HTML 正文</body></html>",
                )

        message = sent["message"]
        self.assertIn("multipart/alternative", message)
        self.assertIn("text/html", message)


class MailConfigSafetyTests(unittest.TestCase):
    def test_generated_outputs_excludes_unmatched_and_missing_files(self):
        with TemporaryDirectory() as tmp:
            output_dir = Path(tmp)
            valid = output_dir / "项目A.xlsx"
            mailer.write_simple_xlsx(valid, ["A"], [["1"]])
            manifest = output_dir / "项目拆分清单.csv"
            manifest.write_text(
                "项目名,状态,行数,输出文件\n"
                "项目A,已生成,1,项目A.xlsx\n"
                "项目B,未匹配,0,\n"
                "项目C,已生成,1,项目C.xlsx\n",
                encoding="utf-8-sig",
            )

            generated = mailer.load_generated_outputs(output_dir)

            self.assertEqual(generated, {"项目A": valid})

    def test_invalid_existing_config_is_not_overwritten(self):
        with TemporaryDirectory() as tmp:
            root = Path(tmp)
            output_dir = root / "output"
            output_dir.mkdir()
            workbook = output_dir / "项目A.xlsx"
            mailer.write_simple_xlsx(workbook, ["A"], [["1"]])
            (output_dir / "项目拆分清单.csv").write_text(
                "项目名,状态,行数,输出文件\n"
                "项目A,已生成,1,项目A.xlsx\n",
                encoding="utf-8-sig",
            )
            config = root / "邮件配置表.xlsx"
            original = b"not-an-xlsx"
            config.write_bytes(original)

            with self.assertRaisesRegex(
                mailer.EmailSendError,
                "已停止同步以避免覆盖原配置",
            ):
                mailer.sync_mail_config(config, output_dir)

            self.assertEqual(config.read_bytes(), original)

    def test_attachment_validation_rejects_corrupt_xlsx(self):
        with TemporaryDirectory() as tmp:
            attachment = Path(tmp) / "broken.xlsx"
            attachment.write_bytes(b"not-a-zip")

            error = mailer.validate_xlsx_attachment(attachment)

            self.assertIn("无法读取", error)

    def test_email_lists_are_case_insensitively_deduplicated(self):
        parsed = mailer.parse_email_list(
            "A@example.com;a@example.com;b@example.com"
        )

        self.assertEqual(parsed, ["A@example.com", "b@example.com"])

    def test_dotenv_unescapes_ui_saved_quotes(self):
        with TemporaryDirectory() as tmp:
            env_path = Path(tmp) / ".env"
            env_path.write_text(
                'XHS_TEST_PASSWORD="abc\\"123"\n',
                encoding="utf-8",
            )
            with patch.dict(os.environ, {}, clear=False):
                os.environ.pop("XHS_TEST_PASSWORD", None)
                mailer.load_dotenv(env_path)
                self.assertEqual(
                    os.environ["XHS_TEST_PASSWORD"],
                    'abc"123',
                )
                os.environ.pop("XHS_TEST_PASSWORD", None)

    def test_second_mail_process_lock_is_rejected(self):
        with TemporaryDirectory() as tmp:
            lock_path = Path(tmp) / ".email-send.lock"
            first = mailer.acquire_send_lock(lock_path)
            try:
                with self.assertRaisesRegex(
                    mailer.EmailSendError,
                    "另一个邮件发送任务正在运行",
                ):
                    mailer.acquire_send_lock(lock_path)
            finally:
                mailer.release_send_lock(first)


if __name__ == "__main__":
    unittest.main()
