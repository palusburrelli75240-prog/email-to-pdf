import tempfile
import unittest
from email.message import EmailMessage
from pathlib import Path

import email_to_pdf as app


class EmailToPdfTests(unittest.TestCase):
    def test_parse_eml_and_attachment(self):
        message = EmailMessage()
        message["Subject"] = "测试邮件"
        message["From"] = "张三 <zhangsan@example.com>"
        message["To"] = "李四 <lisi@example.com>"
        message.set_content("中文正文")
        message.add_attachment(b"attachment", maintype="application", subtype="octet-stream",
                               filename="证据.bin")
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "sample.eml"
            path.write_bytes(message.as_bytes())
            mail, attachments = app.parse_eml(path)
        self.assertEqual(mail.subject, "测试邮件")
        self.assertIn("中文正文", mail.body)
        self.assertEqual(attachments[0][0], "证据.bin")
        self.assertEqual(attachments[0][1], b"attachment")

    def test_collect_mixed_email_files(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            (root / "a.MSG").write_bytes(b"a")
            (root / "b.eml").write_bytes(b"b")
            (root / "ignore.txt").write_text("x")
            found = app.collect_emails(root)
        self.assertEqual([path.suffix.lower() for path in found], [".msg", ".eml"])


if __name__ == "__main__":
    unittest.main()
