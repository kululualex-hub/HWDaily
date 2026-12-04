import ast
from pathlib import Path

source = Path(__file__).with_name('app.py').read_text(encoding='utf-8')
compile(source, 'app.py', 'exec')
nodes = [n for n in ast.parse(source).body if isinstance(n, ast.FunctionDef)
         and n.name in {'unrecorded_item_display_category', 'is_unrecorded_manpower_item'}]
ns = {}
exec(compile(ast.Module(body=nodes, type_ignores=[]), 'app.py', 'exec'), ns)
categorize = ns['unrecorded_item_display_category']
items = []
for category in ['新增項目', '刪除項目', '數量變更']:
    for part in ['PM-0001-00', ' pm-0001-00 ', 'PM-0001-001', 'OTHER', None]:
        for mapped_project in ['已配對工程', '', '  ', None]:
            for status in ['未紀錄', '未確定']:
                item = {'品號': part, '差異分類': category, '配對工程': mapped_project, '紀錄狀態': status}
                before = dict(item)
                manpower = part in ['PM-0001-00', ' pm-0001-00 ']
                expected = '未確定分類' if status == '未確定' else '人力' if manpower else category
                assert categorize(item) == expected
                assert item == before
                items.append(item)
groups = {category: [i for i in items if categorize(i) == category]
          for category in ['新增項目', '刪除項目', '數量變更', '人力', '未確定分類']}
assert sum(map(len, groups.values())) == len(items)
assert len(groups['人力']) == 24
assert len(groups['未確定分類']) == 60
print('unrecorded order difference grouping tests passed')
