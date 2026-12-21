import tempfile
import unittest
import zipfile
from pathlib import Path

from olmConvert import convertOLM, writeMessage


class OutputTests(unittest.TestCase):
    def test_colliding_messages_and_existing_output(self):
        with tempfile.TemporaryDirectory() as folder:
            archive = Path(folder) / "input.olm"
            output = Path(folder) / "out"
            with zipfile.ZipFile(archive, "w") as olm:
                for i, subject in enumerate(("Status!", "Status?", "Status")):
                    olm.writestr(
                        f"Accounts/test/com.microsoft.__Messages/Inbox/message_{i:05d}.xml",
                        "<emails><email>"
                        f"<OPFMessageCopyMessageID>{i}@example.invalid</OPFMessageCopyMessageID>"
                        "<OPFMessageCopyHTMLBody>HTML</OPFMessageCopyHTMLBody>"
                        "<OPFMessageCopySentTime>2022-05-26T17:55:40</OPFMessageCopySentTime>"
                        f"<OPFMessageCopySubject>{subject}</OPFMessageCopySubject>"
                        f"<OPFMessageCopyBody>Body{i}</OPFMessageCopyBody>"
                        "</email></emails>",
                    )

            convertOLM(archive, output)
            files = list((output / "test" / "Inbox").glob("*.eml"))
            self.assertEqual(len(files), 3)
            bodies = [p.read_text(encoding="utf-8") for p in files]
            for i in range(3):
                self.assertEqual(sum(f"Body{i}" in body for body in bodies), 1)

            files[0].write_bytes(b"existing file")
            convertOLM(archive, output)
            self.assertEqual(files[0].read_bytes(), b"existing file")
            self.assertEqual(len(list(output.rglob("*.eml"))), 6)

    def test_long_subject_reserves_suffix_and_extension(self):
        with tempfile.TemporaryDirectory() as folder:
            first = writeMessage(folder, "\u65e5" * 200, "html", "first")
            second = writeMessage(folder, "\u65e5" * 200, "html", "second")
            self.assertEqual(first.read_text(), "first")
            self.assertEqual(second.read_text(), "second")
            self.assertTrue(second.name.endswith(" (2).html"))
            self.assertLessEqual(len(second.name.encode("utf-8")), 255)
