"""Exercise edit-photo preparation without accessing Google Drive or Sheets."""
import ast
import json
from pathlib import Path
from types import SimpleNamespace
import unittest
from unittest.mock import MagicMock

tree = ast.parse(Path(__file__).with_name("app.py").read_text(encoding="utf-8"))
helpers = {"parse_installation_photo_list", "installation_photos_from_record", "add_installation_edit_photos"}
nodes = [node for node in tree.body if isinstance(node, ast.FunctionDef) and node.name in helpers]


class EditPhotoTests(unittest.TestCase):
    def setUp(self):
        self.upload = MagicMock(return_value={"id": "new-id", "name": "新照片.jpg", "url": "new-link"})
        self.delete = MagicMock()
        self.ns = dict(json=json, upload_installation_photo=self.upload, delete_dev_attachment=self.delete)
        exec(compile(ast.Module(nodes, type_ignores=[]), "app.py", "exec"), self.ns)
        self.add = self.ns["add_installation_edit_photos"]
        self.record = {"廠別": "VIS 5", "案件": "Multi", "機台名稱": "BBB",
                       "照片檔名": '["舊1.jpg","舊2.jpg"]', "照片連結": '["","old-link"]',
                       "照片ID": '["old-id",""]'}
        self.photo = SimpleNamespace(name="新照片.jpg", type="image/jpeg", getvalue=lambda: b"photo")

    def test_append_preserves_order_and_empty_positions(self):
        result = self.add(self.record, [self.photo])
        self.upload.assert_called_once_with({"name": "新照片.jpg", "type": "image/jpeg", "data": b"photo"},
                                            "VIS 5", "Multi", "BBB")
        self.assertEqual(self.ns["installation_photos_from_record"](result), [
            {"附件檔名": "舊1.jpg", "附件連結": "", "附件ID": "old-id"},
            {"附件檔名": "舊2.jpg", "附件連結": "old-link", "附件ID": ""},
            {"附件檔名": "新照片.jpg", "附件連結": "new-link", "附件ID": "new-id"},
        ])
        self.delete.assert_not_called()

    def test_no_selection_or_invalid_batch_does_not_upload(self):
        self.assertEqual(self.add(self.record, []), {})
        with self.assertRaisesRegex(ValueError, "10 張"):
            self.add(self.record, [self.photo] * 11)
        for invalid_bytes in (b"", b"x" * (10 * 1024 * 1024 + 1)):
            invalid = SimpleNamespace(name="invalid.jpg", type="image/jpeg", getvalue=lambda: invalid_bytes)
            with self.assertRaises(ValueError):
                self.add(self.record, [self.photo, invalid])
        self.upload.assert_not_called()
        self.delete.assert_not_called()

    def test_partial_failure_only_trashes_new_uploads(self):
        self.upload.side_effect = [self.upload.return_value, RuntimeError("upload failed")]
        with self.assertRaisesRegex(RuntimeError, "upload failed"):
            self.add(self.record, [self.photo, self.photo])
        self.delete.assert_called_once_with("new-id")


if __name__ == "__main__":
    unittest.main()
