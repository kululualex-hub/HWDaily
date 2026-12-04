"""Check that previous notes carry their original work date through both preview paths."""
import ast
import re
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import MagicMock

source = Path(__file__).with_name("app.py").read_text(encoding="utf-8")
tree = ast.parse(source)
names = {"build_previous_installation_prefill", "prepare_dev_preview", "show_dev_reason_dialog",
         "show_previous_record_dialog", "format_incomplete_reason"}
nodes = [node for node in tree.body if isinstance(node, ast.FunctionDef) and node.name in names]
for node in nodes:
    node.decorator_list = []
ui = MagicMock()
ui.session_state = SimpleNamespace(dev_reason_dialog_key=0)
ui.columns.return_value = [MagicMock(), MagicMock()]
ns = {"st": ui, "re": re}
exec(compile(ast.Module(body=nodes, type_ignores=[]), "app.py", "exec"), ns)
prefill = ns["build_previous_installation_prefill"]
prepare = ns["prepare_dev_preview"]

previous = {
    "日期": "2026-11-30", "建立時間": "2026-12-01", "更新時間": "2026-12-02",
    "狀態": "未完成", "項目確認": "✅ 測試", "Remark": "等工程師\n明天確認",
    "未完成或缺貨原因": "缺料",
}
before = previous.copy()
filled = prefill(previous)
assert previous == before
assert filled["項目確認"] == "✅ 測試"
assert filled["日期"] == "2026-11-30"
assert filled["Remark"] == "【前次裝機 2026-11-30｜備註】\n等工程師\n明天確認"
assert filled["未完成或缺貨原因"] == "【前次裝機 2026-11-30｜未完成原因】\n缺料"
assert prefill({"Remark": "  ", "未完成或缺貨原因": None})["Remark"] == ""
assert prefill({"Remark": "  ", "未完成或缺貨原因": None})["未完成或缺貨原因"] == ""
assert "日期未記錄" in prefill({"Remark": "有備註"})["Remark"]

ui.session_state.dev_pending_previous_record = {
    "基本資料": {"廠別": "T8", "案件": "Test", "機台名稱": "M1"},
    "上次資料": previous,
}
ui.session_state.dev_add_form_key = ui.session_state.dev_checklist_key = 0
ui.button.side_effect = lambda label, **_: label == "帶入上次資料"
ns["show_previous_record_dialog"]()
assert ui.session_state.dev_previous_prefill == filled
assert ui.session_state.dev_pending_previous_record is None
assert previous == before
ui.error.assert_not_called()  # This namespace intentionally has no Sheet mutation helpers.

prepare({**filled, "日期": "2026-12-03", "_送出識別碼": "draft1"})
assert ui.session_state.dev_add_preview is None
assert ui.session_state.dev_pending_preview["日期"] == "2026-12-03"
ui.text_area.return_value = filled["未完成或缺貨原因"] + "\n本次補充：仍在等料"
ui.button.side_effect = lambda label, **_: label == "確認並產生預覽"
ns["show_dev_reason_dialog"]()
assert ui.text_area.call_args.kwargs["value"] == filled["未完成或缺貨原因"]
assert ui.session_state.dev_add_preview["未完成或缺貨原因"].endswith("本次補充：仍在等料")

prepare({**filled, "狀態": "已完成", "Remark": "本次已裝機"})
assert ui.session_state.dev_add_preview["未完成或缺貨原因"] == ""
assert ui.session_state.dev_add_preview["Remark"] == "本次已裝機\n\n" + filled["未完成或缺貨原因"]
assert ui.session_state.dev_pending_preview is None
prepare({"狀態": "已完成", "Remark": "本次記錄"})
assert ui.session_state.dev_add_preview["Remark"] == "本次記錄"

confirm = next(node for node in ast.walk(tree) if isinstance(node, ast.If)
               and isinstance(node.test, ast.Call) and node.test.args
               and isinstance(node.test.args[0], ast.Constant)
               and node.test.args[0].value == "確認新增裝機紀錄")
calls = [node for node in ast.walk(confirm) if isinstance(node, ast.Call)
         and isinstance(node.func, ast.Name)]
append = next(node for node in calls if node.func.id == "append_new_installation_records")
updates = [node for node in calls if node.func.id == "complete_matching_new_installation_records"]
assert len(updates) == 2 and all(node.lineno > append.lineno for node in updates)
print("previous installation notes tests passed")
