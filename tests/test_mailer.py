import os
import unittest
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import patch

import send_xhs_daily_emails as mailer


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
