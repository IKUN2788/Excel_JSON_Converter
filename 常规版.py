# -*- coding: UTF-8 -*-
'''
@Project ：华东2组-凌丽-得物匹配体积_实际重量 
@File    ：1-write_json.py
@IDE     ：PyCharm 
@Author  ：庄志权(01426442)
@Date    ：2025/12/24 16:54 
'''


import json
import os
import python_calamine

if not os.path.exists('./json数据/'):
    os.mkdir('./json数据/')


def roster_json(file_path, key_columns, value_columns, json_name, accumulate_or_not, columns_mapping=None):
    if columns_mapping is None:
        columns_mapping = {}
        
    data_dict = {}
    f_r = open(file_path, 'rb')
    # 打开Excel文件
    xls = python_calamine.CalamineWorkbook.from_filelike(f_r)
    rows = iter(xls.get_sheet_by_index(0).to_python())  # 通过索引读取
    head = list(map(str, next(rows)))
    print(head)

    key_indices = [head.index(k) for k in key_columns]
    value_indices = [head.index(v) for v in value_columns]

    for row in rows:
        # key
        key_parts = []
        for idx in key_indices:
            val = row[idx] if idx < len(row) and row[idx] is not None else ''
            key_parts.append(str(val))
        key = '_'.join(key_parts)

        # value
        row_values = {}
        for idx, col in zip(value_indices, value_columns):
            # 获取映射后的列名，如果没有映射则使用原列名
            mapped_col = columns_mapping.get(col, col)
            
            val = row[idx] if idx < len(row) else None
            if col in accumulate_or_not:
                try:
                    val = float(val) if val is not None and val != '' else 0.0
                except (ValueError, TypeError):
                    val = 0.0
            else:
                if val is None:
                    val = ''
            row_values[mapped_col] = val

        if key in data_dict:
            for col in value_columns:
                mapped_col = columns_mapping.get(col, col)
                if col in accumulate_or_not:
                    data_dict[key][mapped_col] += row_values[mapped_col]
                else:
                    data_dict[key][mapped_col] = row_values[mapped_col]
        else:
            data_dict[key] = row_values

    # Create directory if it doesn't exist
    output_dir = './json数据/'
    if not os.path.exists(output_dir):
        os.makedirs(output_dir, exist_ok=True)
    output_file = os.path.join(output_dir, f'{json_name}.json')
    with open(output_file, 'w', encoding='utf-8') as f:
        json.dump(data_dict, f, ensure_ascii=False, indent=4)


if __name__ == '__main__':
    roster_json('./子母件/' + os.listdir('./子母件/')[0],
                key_columns=['母单单号'],
                value_columns=['实际重量', '体积', '件数'],
                json_name='子母件',
                accumulate_or_not=['实际重量', '体积']
                )

    roster_json('./体积表/' + os.listdir('./体积表/')[0],
                key_columns=['waybill_no'],
                value_columns=['下单体积', 'total_length', 'total_width', 'total_height', '下单实际重量', 'bill_long', 'bill_width', 'bill_high', '揽收体积', '揽收实际重量'],
                json_name='体积表',
                accumulate_or_not=[],
                columns_mapping={
                'total_length':'下单体积-长',
                'total_width':'下单体积-宽',
                'total_height':'下单体积-高',
                'bill_long': '揽收体积-长',
                'bill_width': '揽收体积-宽',
                'bill_high': '揽收体积-高',
                }
                )