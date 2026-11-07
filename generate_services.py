# -*- coding: utf-8 -*-
"""由 converge.csv 批量生成服务文件 (sce/services/dbsync/*.py)

用法:
  python generate_services.py

CSV 列:
  task_name     -> SERVICE["name"]
  sync_table    -> SERVICE["extract_sql"]
  target_table  -> SERVICE["target_table"]
  field_map     -> SERVICE["field_map"]  (JSON 字符串)
  pre_sql       -> SERVICE["pre_sql"]
  mark_sql      -> SERVICE["mark_sql"]
"""
import csv
import json
import os

CSV_PATH = r"C:\Users\yangj\Desktop\converge.csv"
OUT_DIR = r"D:\WestlakeGroup\code\Project\sce\services\dbsync"

# 已手动创建的服务文件, 跳过以防覆盖
SKIP = {"dwd_outbound.py", "dwd_outbound_whole.py", "__init__.py"}


def infer_unit(name):
    """根据任务名推断业务单元 (CSV 无该列)。"""
    if name.startswith("DWD_Outbound") and name.endswith("_Way"):
        return "WMS出库(回传)"
    if name.startswith("DWD_Outbound"):
        return "WMS出库"
    if name.startswith("DWD_Return"):
        return "退货"
    if name.startswith("DWD_Discrepancy"):
        return "差异"
    if name.startswith("DWD_Inbount"):
        return "入库"
    if name.startswith("DWD_Pick"):
        return "拣货"
    return "未分类"


def main():
    count = 0
    with open(CSV_PATH, "r", encoding="utf-8-sig", newline="") as f:
        reader = csv.DictReader(f)
        for row in reader:
            task_name = (row.get("task_name") or "").strip()
            if not task_name:
                continue
            mod = task_name.lower()
            fname = mod + ".py"
            if fname in SKIP:
                print(f"跳过(已存在): {fname}")
                continue

            sync_table = (row.get("sync_table") or "").strip()
            target_table = (row.get("target_table") or "").strip()
            field_map_raw = (row.get("field_map") or "").strip()
            pre_sql = (row.get("pre_sql") or "").strip()
            mark_sql = (row.get("mark_sql") or "").strip()

            try:
                field_map = json.loads(field_map_raw)
            except Exception as e:
                print(f"  [WARN] {task_name} field_map 解析失败: {e}")
                field_map = {}

            bu = infer_unit(task_name)
            # field_map 格式化: 内部 4 空格缩进, 整体再 +4 空格与 SERVICE 对齐
            fm_txt = json.dumps(field_map, ensure_ascii=False, indent=4)
            fm_block = "\n".join("    " + ln for ln in fm_txt.split("\n"))

            content = (
                '# -*- coding: utf-8 -*-\n'
                f'"""{task_name} -- 同步服务 (由 converge.csv 自动生成)\n'
                f'业务单元: {bu}\n'
                f'目标表: {target_table}\n'
                '"""\n\n'
                'SERVICE = {\n'
                f'    "name": "{task_name}",\n'
                f'    "business_unit": "{bu}",\n'
                '    "enabled": True,\n\n'
                f'    "target_table": "{target_table}",\n\n'
                '    "pre_sql": """\n'
                f'{pre_sql}\n'
                '""",\n\n'
                '    "extract_sql": """\n'
                f'{sync_table}\n'
                '""",\n\n'
                '    "field_map": ' + fm_block + ',\n\n'
                '    "mark_sql": """\n'
                f'{mark_sql}\n'
                '""",\n\n'
                '    "post_sql": "",\n'
                '}\n'
            )

            out_path = os.path.join(OUT_DIR, fname)
            with open(out_path, "w", encoding="utf-8") as fo:
                fo.write(content)
            count += 1
            print(f"生成: {fname}  ({task_name} -> {target_table}, 字段 {len(field_map)})")

    print(f"\n完成, 共生成 {count} 个服务文件")


if __name__ == "__main__":
    main()
