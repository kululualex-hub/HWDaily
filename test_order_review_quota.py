"""Verify shared comparison reads and bounded 429 retries offline."""
import ast
import json
from functools import lru_cache
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import Mock, call


class APIError(Exception):
    def __init__(self, code):
        self.response = SimpleNamespace(status_code=code)


def cache_data(**_):
    def decorate(fn):
        wrapped = lru_cache()(fn)
        wrapped.clear = wrapped.cache_clear
        return wrapped
    return decorate


sheet, sleep = Mock(), Mock()
ns = dict(st=SimpleNamespace(cache_data=cache_data), json=json,
          gspread=SimpleNamespace(exceptions=SimpleNamespace(APIError=APIError)),
          time=SimpleNamespace(sleep=sleep), secrets=SimpleNamespace(randbelow=lambda _: 0),
          get_installation_comparison_worksheet=lambda: sheet,
          build_plant_part_project_mappings=lambda _: {})
tree = ast.parse(Path(__file__).with_name("app.py").read_text(encoding="utf-8"))
names = {"is_sheets_quota_error", "read_order_review_sheet", "load_installation_comparison_rows",
         "clear_installation_comparison_cache", "load_installation_excel_comparisons",
         "load_unrecorded_installation_items"}
nodes = [node for node in tree.body if isinstance(node, ast.FunctionDef) and node.name in names]
exec(compile(ast.Module(nodes, type_ignores=[]), "app.py", "exec"), ns)
sheet.get_all_records.side_effect = [APIError(429), APIError(429), []]
assert ns["load_installation_excel_comparisons"]() == []
assert ns["load_unrecorded_installation_items"]() == []
assert sheet.get_all_records.call_count == 3  # Both views share the third, successful fetch.
assert sleep.call_args_list == [call(2.0), call(5.0)]

ns["clear_installation_comparison_cache"]()
sheet.get_all_records.side_effect = None
sheet.get_all_records.return_value = []
assert ns["load_unrecorded_installation_items"]() == []
assert ns["load_installation_excel_comparisons"]() == []
assert sheet.get_all_records.call_count == 4

for code, attempts in [(403, 1), (429, 3)]:
    read = Mock(side_effect=APIError(code))
    try:
        ns["read_order_review_sheet"](read)
        raise AssertionError("read error swallowed")
    except APIError:
        assert read.call_count == attempts
print("order review shared reads and quota retry tests passed")
