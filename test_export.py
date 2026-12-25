"""Exercise the export with a synthetic Outlook store and a real workbook."""

import sys
import tempfile
import unittest
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import MagicMock, patch

from openpyxl import load_workbook


class ExportTest(unittest.TestCase):
    def test_message_text_is_preserved_as_text(self):
        with tempfile.TemporaryDirectory() as tmp:
            folder = Path(tmp)
            pst = folder / "sample.pst"
            pst.touch()
            message = SimpleNamespace(
                MessageClass="IPM.Note",
                SenderName="Example Sender",
                SenderEmailAddress="sender@example.invalid",
                Subject="=1+1",
                Body="#N/A",
                ConversationTopic="=topic",
                Recipients=SimpleNamespace(Count=0),
            )
            root = SimpleNamespace(
                Name="Inbox", Items=SimpleNamespace(Count=1, Item=lambda i: message)
            )
            com = MagicMock()
            outlook = com.client.Dispatch.return_value.GetNamespace.return_value
            outlook.Stores.Count = 1
            store = outlook.Stores.Item.return_value
            store.FilePath = str(pst)
            store.GetRootFolder.return_value = root

            with patch.dict(sys.modules, {"win32com": com, "win32com.client": com.client}):
                import pst_to_excel
                with patch.object(pst_to_excel, "win32com", com), patch.object(
                    sys, "argv", ["pst_to_excel.py", str(pst)]
                ):
                    pst_to_excel.main()

            workbook = load_workbook(folder / "pst_export" / "emails.xlsx")
            try:
                sheet = workbook["Emails"]
                self.assertEqual(sheet.max_row, 2)
                for col, text in {"A": "Inbox", "B": "Received", "H": "=1+1",
                                  "L": "=topic", "M": "#N/A"}.items():
                    with self.subTest(col=col):
                        cell = sheet[col + "2"]
                        self.assertEqual(cell.value, text)
                        self.assertEqual(cell.data_type, "s")
            finally:
                workbook.close()
            outlook.RemoveStore.assert_called_once_with(root)


if __name__ == "__main__":
    unittest.main()
