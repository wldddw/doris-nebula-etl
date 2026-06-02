#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Doris → NebulaGraph ETL 脚本生成器
从 Excel 配置表自动生成 Python ETL 脚本
与 hanler_cm_device.py 模板格式完全一致

默认数据源: 同目录下的 图库配置文件.xlsx
"""

import sys
import os
import re
import argparse
from datetime import datetime

try:
    from openpyxl import load_workbook
except ImportError:
    print("需要安装 openpyxl: pip install openpyxl")
    sys.exit(1)


# 条件字段定义：(1-indexed列号, 字段名)
CONDITION_FIELDS = [
    (12, "spec_id"),           # L - SPEC_ID
    (13, "network_role_id"),   # M - NETWORK_ROLE_ID
    (14, "device_type_id"),    # N - DEVICE_TYPE_ID
    (15, "apply_net_id"),      # O - APPLY_NET_ID
    (16, "owner_net_id"),      # P - OWNER_NET_ID
    (17, "use_type_id"),       # Q - USE_TYPE_ID
    (18, "virtual_real_id"),   # R - VIRTUAL_REAL_ID
    (19, "pool_type_id"),      # S - POOL_TYPE_ID
]


def read_excel(excel_path, target_source=None, target_tag=None):
    wb = load_workbook(excel_path, data_only=True)
    results = []
    source_table = None

    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        for row in ws.iter_rows(min_row=4, values_only=True):
            if not row or len(row) < 19:
                continue
            tag_name = str(row[6] or '').strip()      # G列
            data_source = str(row[7] or '').strip()    # H列
            if not tag_name or not data_source:
                continue
            if target_source and data_source.upper() != target_source.upper():
                continue
            if target_tag and tag_name != target_tag:
                continue
            source_table = data_source
            item = {"name": tag_name}
            for col_num, field_name in CONDITION_FIELDS:
                cell_value = row[col_num - 1]
                if cell_value is not None and str(cell_value).strip():
                    val_str = str(cell_value).strip()
                    num_match = re.match(r'^(\d+)', val_str)
                    if num_match:
                        item[field_name] = int(num_match.group(1))
            results.append(item)
    return results, source_table


def generate_python_script(model_list, source_table, output_path=None):
    now = datetime.now().strftime("%Y/%m/%d %H:%M")
    if output_path is None:
        output_path = f"hanler_{source_table.lower()}.py"

    all_condition_keys = []
    seen = set()
    for item in model_list:
        for k in item.keys():
            if k != "name" and k not in seen:
                all_condition_keys.append(k)
                seen.add(k)

    lines = []
    lines.append("#!/usr/bin/env python3")
    lines.append("# --*-- conding:utf-8 --*--")
    lines.append(f"# @Time : {now}")
    lines.append("# @Author : auto-gen")
    lines.append(f"# @File : hanler_{source_table.lower()}.py")
    lines.append("")
    lines.append("from doris_to_nebula import  *")
    lines.append("")
    lines.append(f"model_vertex_{source_table.lower()}=[")

    for i, item in enumerate(model_list):
        comma = "," if i < len(model_list) - 1 else ""
        parts = [f'"name": "{item["name"]}"']
        for k, v in item.items():
            if k == "name":
                continue
            parts.append(f'"{k}": {v}')
        lines.append(f'    {{{", ".join(parts)}}}{comma}')

    lines.append("]")
    lines.append("")
    lines.append("")
    lines.append('if __name__ == "__main__":')
    lines.append("    init_nebula_pool() ##初始化")
    lines.append(f"    for dataDict in model_vertex_{source_table.lower()}:")

    lines.append("""        baseSql = f''' 
                     select
                   	id,
                   	name,
                   	code,
                   	spec_id,
                   	nm_ip,
                   	nm_code,
                   	nm_name,
                   	region_id,
                   	leaf_region_id,
                   	'' as region_name,
                   	'' as leaf_region_name,
                   	network_role_id,
                   	device_type_id,
                   	longitude,
                   	latitude,
                   	facility_id,
                   	tml_id,
                   	sharding_id
                   from
                   	CM_DEVICE
                   where
                   	spec_id = {dataDict['spec_id']} 
                    '''""")

    for field in all_condition_keys:
        if field == "spec_id":
            continue
        lines.append(f"        if dataDict.get('{field}',''):")
        lines.append(f"            baseSql = baseSql + f''' and {field}={{dataDict['{field}']}} '''")

    lines.append("")
    lines.append("""        insertSql = f'''insert vertex {dataDict['name']} (ID, NAME, CODE, SPEC_ID, NM_IP, NM_CODE, NM_NAME, REGION_ID, LEAF_REGION_ID, REGION_NAME, LEAF_REGION_NAME,NETWORK_ROLE_ID, DEVICE_TYPE_ID, LONGITUDE, LATITUDE, FACILITY_ID, TML_ID, SHARDING_ID) VALUES  '''""")
    lines.append("")
    lines.append("""        insertSqlValue= '''  '{id}':('{id}','{name}','{code}',{spec_id},'{nm_ip}','{nm_code}','{nm_name}','{region_id}','{leaf_region_id}','{region_name}','{leaf_region_name}','{network_role_id}','{device_type_id}','{longitude}','{latitude}','{facility_id}','{tml_id}','{sharding_id}')  '''""")
    lines.append("")
    lines.append("        handler_data(dataDict['name'], baseSql, insertSqlValue, insertSql)")

    with open(output_path, "w", encoding="utf-8") as f:
        f.write("\n".join(lines))

    print(f"✅ 脚本已生成: {os.path.abspath(output_path)}")
    print(f"   共 {len(model_list)} 个图库标签")
    print(f"   数据源表: {source_table}")
    print(f"   条件字段: {', '.join(all_condition_keys)}")


def main():
    # 默认 Excel 路径: 脚本同级目录下的 图库配置文件.xlsx
    default_excel = os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "data", "图库配置文件.xlsx")

    parser = argparse.ArgumentParser(description="Doris → NebulaGraph ETL 脚本生成器")
    parser.add_argument("excel_path", nargs="?", default=default_excel,
                        help=f"Excel 配置表路径 (默认: {default_excel})")
    parser.add_argument("--source", "-s", default="CM_DEVICE", help="筛选数据源（H列值），默认 CM_DEVICE")
    parser.add_argument("--tag", "-t", default=None, help="指定单个图库标签名称")
    parser.add_argument("--output", "-o", default=None, help="输出文件路径")
    parser.add_argument("--list-tags", "-l", action="store_true", help="仅列出所有可用标签")

    args = parser.parse_args()

    if not os.path.exists(args.excel_path):
        print(f"❌ 文件不存在: {args.excel_path}")
        sys.exit(1)

    model_list, source_table = read_excel(args.excel_path, args.source, args.tag)

    if not model_list:
        print(f"❌ 未找到匹配的数据行 (source={args.source}, tag={args.tag})")
        sys.exit(1)

    if args.list_tags:
        print(f"\n📋 数据源 [{source_table}] 共 {len(model_list)} 个标签:\n")
        for item in model_list:
            conditions = ", ".join(f"{k}={v}" for k, v in item.items() if k != "name")
            cond_str = f" ({conditions})" if conditions else ""
            print(f"  • {item['name']}{cond_str}")
        return

    generate_python_script(model_list, source_table, args.output)


if __name__ == "__main__":
    main()
