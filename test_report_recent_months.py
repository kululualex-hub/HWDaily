"""Check display-only month selection without reading or changing report data."""
import ast
import re
from pathlib import Path

import pandas as pd

source = Path(__file__).with_name("app.py").read_text(encoding="utf-8")
names = {"format_report_completion_rate", "recent_report_completion_columns", "latest_report_settled_month"}
nodes = [n for n in ast.parse(source).body if isinstance(n, ast.FunctionDef) and n.name in names]
columns = [f"{month}月份完成率" for month in range(4, 13)]
ns = {"pd": pd, "re": re}
exec(compile(ast.Module(body=nodes, type_ignores=[]), "app.py", "exec"), ns)
recent = ns["recent_report_completion_columns"]
latest = ns["latest_report_settled_month"]
def event(action, key="目前統計月份"):
    return {"設定鍵": key, "操作": action}

data = pd.DataFrame([
    {"年度": 2025, columns[8]: "100%"},
    {"年度": 2026, columns[0]: "15%", columns[1]: "30%", columns[3]: 0,
     columns[4]: "待料", columns[5]: "  ", columns[6]: "80%", columns[7]: "90%"},
])
before = data.copy(deep=True)
settings = [event("結算 6 月並切換至 7 月"), event("結算 9 月並切換至 10 月"),
            event("將目前統計月份由 10 月調整為 12 月"),
            event("結算 10 月並切換至 11 月", "其他鍵"), event("結算 10 月並切換至 12 月")]
assert latest(settings) == 9
assert recent(latest(settings)) == ["7月份完成率", "8月份完成率", "9月份完成率"]
assert recent(latest([event("結算 4 月並切換至 5 月")])) == ["2月份完成率", "3月份完成率", "4月份完成率"]
assert recent(latest([event("將目前統計月份由 10 月調整為 12 月")])) == []
display = data.reindex(columns=recent(latest(settings))).map(ns["format_report_completion_rate"])
assert list(display.iloc[1]) == ["0%", "待料", ""]
pd.testing.assert_frame_equal(data, before)
print("report recent completion months tests passed")
