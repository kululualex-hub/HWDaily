"""Read-only mocked tests for delta preview and atomic manual confirmation."""
import ast
import json
import re
from datetime import datetime
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import MagicMock, Mock
import pandas as pd

source = Path(__file__).with_name('app.py').read_text(encoding='utf-8')
tree = ast.parse(source)
compile(source, 'app.py', 'exec')
names = {'append_report_entry', 'report_integer', 'normalize_report_plant_name',
         'calculate_unrecorded_report_counts', 'confirm_pending_comparison',
         'read_pending_comparison_item', 'defer_pending_comparison',
         'mark_installation_items_recorded'}
nodes = [n for n in tree.body if isinstance(n, ast.FunctionDef) and n.name in names]
for n in nodes:
    n.decorator_list = []
comparison = Mock(id=11)
report = Mock(id=22)
report.col_values.return_value = ['建立時間', 'old']
state = SimpleNamespace(user_name='tester', user_role='管理者')
state.get = lambda key: getattr(state, key, None)
existing = {'年度':2026, '區域':'北', '廠區':'T8', '工程名稱':'Test',
            '建立時間':'2026-11-20 01:00:00', '訂單數量':10, '已出貨':4, '已安裝':2}
loader = Mock(return_value=pd.DataFrame([existing]))
headers = ['建立時間','建立者','區域','廠區','工程名稱','訂單數量','已出貨','未出貨',
           '已安裝','已出貨待安裝',*[f'{m}月份完成率' for m in range(4,13)],'年度']
ns = dict(pd=pd, re=re, json=json, datetime=datetime, st=SimpleNamespace(session_state=state),
          get_report_entry_worksheet=lambda:report, get_installation_comparison_worksheet=lambda:comparison,
          load_report_entry_records=loader, load_report_active_month=lambda:11,
          REPORT_ENTRY_HEADERS=headers, REPORT_MONTH_COLUMNS=headers[10:19], ws_log=Mock(),
          clear_installation_comparison_cache=Mock(), read_order_review_sheet=lambda fetch: fetch())
exec(compile(ast.Module(body=nodes, type_ignores=[]), 'app.py', 'exec'), ns)
raw = {'品號':'P1','訂單數量':3,'已交數量':0,'未交數量':3}
item = {'工作表列':2, '比較ID':'CMP1', '差異分類':'新增項目',
        '_原始差異資料':raw, **raw}
row = {'比較ID':'CMP1', '紀錄類型':'新增項目', '處理狀態':'未紀錄', '資料JSON':json.dumps(raw)}
def set_live_row(record):
    comparison.get.return_value = [[record['比較ID'], record['紀錄類型'], *([''] * 7),
                                    record['資料JSON'], record['處理狀態']]]
set_live_row(row)
calculate = ns['calculate_unrecorded_report_counts']
assert calculate(item, existing)['訂單變化'] == 3
assert calculate({**item,'差異分類':'刪除項目'},existing)['已出貨變化'] == 3
for old,new,expected in [(2,5,3),(5,2,0),(2,2,0)]:
    assert calculate({'差異分類':'數量變更','_原始差異資料':{'原已交數量':old,'新已交數量':new}},existing)['已出貨變化'] == expected
report.spreadsheet.batch_update.assert_not_called()
confirm = ns['confirm_pending_comparison']
confirm(item,'北','T8','Test',13,4,2,existing)
report.append_row.assert_not_called()
comparison.batch_update.assert_not_called()
requests = report.spreadsheet.batch_update.call_args.args[0]['requests']
assert len(requests) == 2
assert requests[0]['appendCells']['sheetId'] == 22
cells = requests[0]['appendCells']['rows'][0]['values']
assert cells[5]['userEnteredValue'] == {'numberValue':13}
assert cells[7]['userEnteredValue'] == {'formulaValue':'=F3-G3'}
update = requests[1]['updateCells']
assert update['range']['sheetId'] == 11 and update['range']['startRowIndex'] == 1
saved = update['rows'][0]['values']
assert saved[1]['userEnteredValue']['stringValue'] == '已記錄'
payload = json.loads(saved[0]['userEnteredValue']['stringValue'])
assert payload['_品號工程對照']['品號'] == 'P1'
assert payload['_報告統計']['列入統計'] is True
report.spreadsheet.batch_update.reset_mock()
set_live_row({**row,'處理狀態':'已記錄'})
try:
    confirm(item,'北','T8','Test',13,4,2,existing)
    raise AssertionError('repeat accepted')
except ValueError:
    pass
report.spreadsheet.batch_update.assert_not_called()
set_live_row(row)
defer = ns['defer_pending_comparison']
defer(item)
comparison.update.assert_called_once_with(range_name='K2', values=[['未確定']], raw=True)
report.spreadsheet.batch_update.assert_not_called()
set_live_row({**row, '處理狀態':'未確定'})
try:
    confirm(item,'北','T8','Test',13,4,2,existing)
    raise AssertionError('stale pre-deferral screen accepted')
except ValueError:
    pass
report.spreadsheet.batch_update.assert_not_called()
confirm({**item,'紀錄狀態':'未確定'},'北','T8','Test',13,4,2,existing)
report.spreadsheet.batch_update.assert_called_once()
report.spreadsheet.batch_update.reset_mock()
set_live_row(row)
loader.return_value = pd.DataFrame([{**existing,'訂單數量':12}])
try:
    confirm(item,'北','T8','Test',13,4,2,existing)
    raise AssertionError('stale report accepted')
except ValueError:
    pass
report.spreadsheet.batch_update.assert_not_called()
loader.return_value = pd.DataFrame([existing])
report.spreadsheet.batch_update.side_effect = RuntimeError('network failure')
try:
    confirm(item,'北','T8','Test',13,4,2,existing)
    raise AssertionError('failure hidden')
except RuntimeError:
    pass
comparison.batch_update.assert_not_called()
comparison.get.reset_mock()
report.spreadsheet.batch_update.reset_mock()
mark = ns['mark_installation_items_recorded']
assert mark([2], expected_item=item) == 1
comparison.get.assert_called_once_with('A2:K2')
comparison.get_all_records.assert_not_called()
exclusion = comparison.batch_update.call_args.args[0][0]
assert exclusion['range'] == 'J2:M2'
assert json.loads(exclusion['values'][0][0])['_報告統計']['列入統計'] is False
report.spreadsheet.batch_update.assert_not_called()
comparison.batch_update.reset_mock()
set_live_row({**row, '資料JSON': json.dumps({**raw, '訂單數量': 7})})
try:
    mark([2], expected_item=item)
    raise AssertionError('changed source accepted')
except ValueError:
    pass
comparison.batch_update.assert_not_called()
state.user_role = '工程師'
try:
    confirm(item,'北','T8','Test',13,4,2,existing)
    raise AssertionError('unauthorized confirmation')
except PermissionError:
    pass
try:
    defer(item)
    raise AssertionError('unauthorized deferral')
except PermissionError:
    pass
assert 'scope="confirmation"' in source
assert '"訂單增加量": deltas["訂單變化"]' in source
assert '"已出貨增加量": deltas["已出貨變化"]' in source

# The pictured prompt exposes all three decisions; the category stays visible even when empty.
ui = MagicMock()
ui.session_state = SimpleNamespace(
    installation_unrecorded_pending={"步驟": "詢問", "項目": item},
    installation_unrecorded_grid_key=0, installation_unrecorded_dialog_key=0,
    installation_unrecorded_flash="",
)
ui.columns.return_value = [MagicMock(), MagicMock(), MagicMock()]
ui.button.side_effect = lambda label, **_: label == "未確定"
defer_choice = Mock()
verify_access = Mock(return_value=True)
ui_ns = dict(st=ui, normalize_report_plant_name=ns["normalize_report_plant_name"],
             defer_pending_comparison=defer_choice, load_unrecorded_installation_items=lambda: [],
             verify_order_review_write_access=verify_access)
ui_names = {"show_unrecorded_report_dialog", "dismiss_unrecorded_report_dialog",
            "render_unrecorded_installation_items_panel", "advance_unrecorded_report_dialog"}
ui_nodes = [n for n in tree.body if isinstance(n, ast.FunctionDef) and n.name in ui_names]
for n in ui_nodes:
    n.decorator_list = []
exec(compile(ast.Module(body=ui_nodes, type_ignores=[]), 'app.py', 'exec'), ui_ns)
ui_ns["show_unrecorded_report_dialog"]()
assert [call.args[0] for call in ui.button.call_args_list] == [
    "是，列入統計", "未確定", "不列入，改為已記錄",
]
advance = ui.button.call_args_list[0].kwargs["on_click"]
verify_access.assert_called_once_with()
defer_choice.assert_called_once_with(item)
assert ui.session_state.installation_unrecorded_pending is None
ui.segmented_control.return_value = "未確定分類"
ui_ns["render_unrecorded_installation_items_panel"](scope="confirmation")
assert "未確定分類" in ui.segmented_control.call_args.args[1]
assert ui.segmented_control.call_args.kwargs["format_func"]("未確定分類") == "未確定分類（0）"
ui.info.assert_called_once_with("目前沒有未紀錄項目。")
ui.data_editor.assert_not_called()
ui.session_state.installation_unrecorded_pending = {"步驟": "詢問", "項目": item}
ui.rerun.reset_mock()
verify_access.return_value = False
defer_choice.reset_mock()
ui_ns["show_unrecorded_report_dialog"]()
defer_choice.assert_not_called()
assert ui.session_state.installation_unrecorded_pending["項目"] == item
advance()
assert ui.session_state.installation_unrecorded_pending["步驟"] == "確認數量"
ui.rerun.assert_not_called()
print('pending comparison deltas, atomic confirmation and stale-state tests passed')
