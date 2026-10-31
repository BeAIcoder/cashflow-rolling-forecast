import sys
from pathlib import Path

filepath = r"D:\Documents\AICode\现金流滚动预测表自动化填报\V1\cashflow_autofill.py"

with open(filepath, "r", encoding="utf-8") as f:
    lines = f.readlines()

# Change A: Replace line 1513 (index 1512)
# Current line 1513: raise ValueError("模板中未找到包含"滚动预测"的工作表。")
# We need to replace just this line with the multi-line version
old_line = lines[1512]  # line 1513, 0-indexed
print(f"Old line 1513: {repr(old_line)}")

new_lines_block = (
    '    available = "\u3001".join(workbook.sheetnames)\n'
    '    raise ValueError(\n'
    '        f"\u6a21\u677f\u4e2d\u672a\u627e\u5230\u5305\u542b\'滚动预测\'\u7684\u5de5\u4f5c\u8868\u3002\\n"\n'
    '        f"\u8be5\u6587\u4ef6\u4e2d\u5b9e\u9645\u5305\u542b\u7684\u5de5\u4f5c\u8868\u4e3a\uff1a{available}\\n"\n'
    '        f"\u8bf7\u786e\u8ba4\u60a8\u9009\u62e9\u7684\u662f\u73b0\u91d1\u6d41\u91cf\u6eda\u52a8\u9884\u6d4b\u6a21\u677f\uff0c\u800c\u975e\u8d44\u91d1\u8ba1\u5212\u8868\u6216\u5176\u4ed6\u6587\u4ef6\u3002"\n'
    '    )\n'
)

lines[1512] = new_lines_block

# Change B: Insert validate_template_file function before def run_autofill
# Find the line with "def run_autofill"
insert_idx = None
for i, line in enumerate(lines):
    if line.startswith("def run_autofill"):
        insert_idx = i
        break

print(f"Found 'def run_autofill' at line {insert_idx + 1}")

validate_func = (
    'def validate_template_file(template_path: Path) -> None:\n'
    '    """\u9884\u68c0\u67e5\u6a21\u677f\u6587\u4ef6\u683c\u5f0f\u662f\u5426\u6b63\u786e\u3002"""\n'
    '    wb = load_workbook(template_path)\n'
    '    try:\n'
    '        select_prediction_sheet(wb)\n'
    '    except ValueError as e:\n'
    '        raise ValueError(f"\u6a21\u677f\u6587\u4ef6\u6821\u9a8c\u5931\u8d25\uff1a{e}") from e\n'
    '    finally:\n'
    '        wb.close()\n'
    '\n'
    '\n'
)

lines.insert(insert_idx, validate_func)

# Change C: Modify the run_autofill function to call validate_template_file
# After the change B insertion, line numbers shift by the number of lines we added
# The validate_func has 12 lines, so insert_idx shifted everything after by 12

# Find the relevant section in the modified lines
content = "".join(lines)

# Find and replace the prev_template_file section
old_section = (
    '    if source_files.prev_template_file:\n'
    '        print(f"\u53d1\u73b0\u4e0a\u6708\u6a21\u677f: {source_files.prev_template_file.name}")\n'
    '    else:\n'
    '        print("\u672a\u53d1\u73b0\u4e0a\u6708\u6a21\u677f\uff0c\u8df3\u8fc7\u8ba1\u5212\u5217\u6eda\u52a8\u586b\u5145")\n'
    '\n'
    '    transactions = read_bank_ledger(source_files.bank_file)\n'
)

new_section = (
    '    if source_files.prev_template_file:\n'
    '        print(f"\u53d1\u73b0\u4e0a\u6708\u6a21\u677f: {source_files.prev_template_file.name}")\n'
    '        validate_template_file(source_files.prev_template_file)\n'
    '    else:\n'
    '        print("\u672a\u53d1\u73b0\u4e0a\u6708\u6a21\u677f\uff0c\u8df3\u8fc7\u8ba1\u5212\u5217\u6eda\u52a8\u586b\u5145")\n'
    '\n'
    '    validate_template_file(source_files.template_file)\n'
    '    transactions = read_bank_ledger(source_files.bank_file)\n'
)

if old_section in content:
    content = content.replace(old_section, new_section, 1)
    print("Change C: applied")
else:
    print("Change C: old section NOT found")
    # Show what's around the area
    idx = content.find("发现上月模板")
    if idx >= 0:
        print(f"Found '发现上月模板' at index {idx}")
        print(repr(content[idx-100:idx+300]))

with Path(filepath).open("w", encoding="utf-8", newline="") as f:
    f.write(content)

print("Done!")
