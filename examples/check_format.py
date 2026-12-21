"""README에 있는 Excel 편집 예시와 거부 조건을 확인한다."""
import json
from pathlib import Path

from jsonschema import Draft202012Validator

here = Path(__file__).parent
schema = json.loads((here / "excel-format.schema.json").read_text(encoding="utf-8"))
Draft202012Validator.check_schema(schema)
validator = Draft202012Validator(schema)
readme = (here.parent / "README.md").read_text(encoding="utf-8")
example = json.loads(readme.split("```json\n", 1)[1].split("```", 1)[0])
validator.validate(example)
action = example["actions"][0]
base = {"action": "format_cells", "target": "selection.first_row"}
validator.validate({"actions": [dict(base, bold=False)]})

invalid = [
    {"actions": []},
    {"actions": [action, action]},
    {"actions": [action], "approved": True},
    {"actions": [base]},
]
for change in [
    {"action": "run_macro"}, {"target": "A1:XFD100"}, {"formula": "=1"},
    {"background": "navy"}, {"font_color": "#FFFFFF\n"}, {"bold": "true"},
]:
    invalid.append({"actions": [{**action, **change}]})

for case in invalid:
    if validator.is_valid(case):
        raise AssertionError(case)
print(f"정상 2건, 거부 {len(invalid)}건 통과")
