import csv
from pathlib import Path

from openpyxl import load_workbook


ROOT = Path(__file__).resolve().parents[1]
DELIVERABLES = ROOT / "deliverables"
HEADERS = [
    "问题编号", "所在端口与页面", "WCAG 条款", "严重程度", "现象描述",
    "截图", "修复建议", "负责人", "修复版本", "复验结果",
]
SEVERITIES = ["阻断", "严重", "一般", "建议"]


def test_workbook_has_exact_fields_examples_and_levels():
    path = DELIVERABLES / "无障碍问题登记与修复跟踪模板.xlsx"
    workbook = load_workbook(path, read_only=True, data_only=True)
    assert workbook.sheetnames == ["问题登记模板", "填写示例", "严重程度标准"]

    template = workbook["问题登记模板"]
    assert [template.cell(row=1, column=col).value for col in range(1, 11)] == HEADERS

    examples = workbook["填写示例"]
    assert [examples.cell(row=1, column=col).value for col in range(1, 11)] == HEADERS
    assert examples.max_row == 6
    assert all(examples.cell(row=row, column=1).value.startswith("ACC-EX-") for row in range(2, 7))
    assert {examples.cell(row=row, column=4).value for row in range(2, 7)} == set(SEVERITIES)

    standards = workbook["严重程度标准"]
    assert [standards.cell(row=1, column=col).value for col in range(1, 4)] == ["严重程度", "判定说明", "处理建议"]
    assert [standards.cell(row=row, column=1).value for row in range(2, 6)] == SEVERITIES
    assert all(standards.cell(row=row, column=2).value for row in range(2, 6))


def test_import_csv_files_have_ten_columns_and_expected_rows():
    template_path = DELIVERABLES / "无障碍问题导入模板.csv"
    examples_path = DELIVERABLES / "无障碍问题虚构示例.csv"

    with template_path.open(encoding="utf-8-sig", newline="") as handle:
        rows = list(csv.reader(handle))
    assert rows == [HEADERS]

    with examples_path.open(encoding="utf-8-sig", newline="") as handle:
        rows = list(csv.reader(handle))
    assert rows[0] == HEADERS
    assert len(rows) == 6
    assert all(len(row) == 10 for row in rows)
    assert all(row[0].startswith("ACC-EX-") for row in rows[1:])
