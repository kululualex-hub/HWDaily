"""Offline checks for per-person reasons and the app's Excel export."""
import ast
import io
from datetime import date, datetime, timezone
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import Mock

import xlsxwriter
from openpyxl import load_workbook

tree = ast.parse(Path(__file__).with_name("app.py").read_text(encoding="utf-8"))
names = {"read_attendance_reason_values", "save_monthly_attendance_reasons",
         "build_monthly_attendance_excel"}
nodes = [node for node in tree.body if isinstance(node, ast.FunctionDef) and node.name in names]
sheet, book, loader = Mock(), Mock(), Mock()
book.add_worksheet.return_value = sheet
state = SimpleNamespace(get=lambda name: getattr(state, name, None), user_role="管理者", user_id="tester")
headers = ["姓名", "未出勤日期", "原因", "更新時間", "更新者"]
ns = dict(st=SimpleNamespace(session_state=state), io=io, xlsxwriter=xlsxwriter,
          ATTENDANCE_REASONS_HEADERS=headers, ATTENDANCE_REASONS_SHEET="未出勤原因",
          get_attendance_reasons_sheet=lambda: sheet, sh=book, datetime=datetime,
          TAIPEI_TZ=timezone.utc, load_monthly_attendance_reasons=loader,
          read_order_review_sheet=lambda read: read())
exec(compile(ast.Module(body=nodes, type_ignores=[]), "app.py", "exec"), ns)
read = ns["read_attendance_reason_values"]
save = ns["save_monthly_attendance_reasons"]
day, other_day = date(2026, 12, 2), date(2026, 12, 3)
sheet.get.return_value = [headers[:3], ["甲", "2026-12-02", "舊原因"], ["甲", "2026-12-02", "更新"],
                          ["甲", "2026-11-02", "上月"], ["乙", "2026-12-02", "乙的原因"]]
current, has_headers = read(sheet, "2026-12")
assert has_headers and current == {("甲", day.isoformat()): "更新", ("乙", day.isoformat()): "乙的原因"}
assert save("2026-12", "甲", [day], [{"日期": day.isoformat(), "原因": "更新"}], current) == 0
assert save("2026-12", "甲", [day], [{"日期": day.isoformat(), "原因": ""}], current) == 1
assert sheet.append_rows.call_args.args[0][0][:3] == ["甲", day.isoformat(), ""]
assert sheet.append_rows.call_args.kwargs["value_input_option"] == "RAW"
sheet.get.return_value.append(["甲", day.isoformat(), ""])
assert ("甲", day.isoformat()) not in read(sheet, "2026-12")[0]
sheet.append_rows.reset_mock()
for dates, original in [([other_day], current), ([day], current)]:
    try:
        save("2026-12", "甲", dates, [{"日期": day.isoformat(), "原因": "更改"}], original)
        raise AssertionError("invalid or stale save accepted")
    except ValueError:
        pass
state.user_role = "工程師"
try:
    save("2026-12", "甲", [day], [{"日期": day.isoformat(), "原因": "更改"}], {})
    raise AssertionError("non-admin save accepted")
except PermissionError:
    pass
sheet.append_rows.assert_not_called()
state.user_role = "管理者"
ns["get_attendance_reasons_sheet"] = lambda: None
assert save("2026-12", "甲", [day], [{"日期": day.isoformat(), "原因": "=純文字"}], {}) == 1
book.add_worksheet.assert_called_once_with(title="未出勤原因", rows=200, cols=5)
sheet.update.assert_called_once_with(range_name="A1:E1", values=[headers], raw=True)

summary = {"姓名": "甲", "整月應出勤天數": 20, "截至統計日應出勤天數": 3,
           "有裝機紀錄天數": 1, "未出勤天數": 2, "未出勤日期": "12/02、12/03"}
excel = ns["build_monthly_attendance_excel"]("2026-12", [summary], {"甲": [day, other_day], "乙": [day]},
                                            {("甲", day.isoformat()): "=純文字", ("乙", day.isoformat()): "不匯出"})
workbook = load_workbook(io.BytesIO(excel))
assert workbook.sheetnames == ["未出勤統計", "未出勤明細"]
assert workbook["未出勤統計"]["F5"].value == 2
details = workbook["未出勤明細"]
assert details["C5"].value.date() == day and details["C6"].value.date() == other_day
assert details["D5"].value == "=純文字" and details["D5"].data_type == "s"
assert details["D6"].value in (None, "") and details.max_row == 6
assert details.freeze_panes == "A5" and details.auto_filter.ref == "B4:D6"
print("monthly attendance reason persistence and Excel tests passed")
