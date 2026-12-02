"""主流程：读取进出场记录 → 计算加班 → 截断 → 写回 Excel。"""

import logging
from copy import deepcopy

from . import state
from .adjustments import apply_row10_adjustments
from .excel_writer import write_dict_overtime_to_excel
from .overtime_calc import calculate_dict_overtime, calculate_dict_overtime_night
from .truncation import calculate_36h_truncation, calculate_night_truncation
from .utils import dedup_consecutive, format_date, load_workbook_safe


def calculate_main(ids: list, night_ids: list = None) -> None:
    """主计算函数
    Args:
        ids: 标准人员工号列表
        night_ids: 夜班人员工号列表
    """
    if night_ids is None:
        night_ids = []

    state.dict_id_to_name = {}
    dict_id_to_name = state.dict_id_to_name

    logging.info("开始读取进出场记录...")
    wb = load_workbook_safe("进出场记录.xlsx")
    dict_in_out = {}
    ws = wb["Sheet1"]
    for row in ws.rows:
        if row[17].value == "进厂":
            emp_id_value = row[11].value
            emp_name_value = row[1].value
            if emp_id_value is not None and emp_name_value is not None:
                dict_id_to_name[emp_id_value] = emp_name_value
            dict_in_out.setdefault(emp_id_value, []).append((row[0].value, "in"))
        elif row[17].value == "出厂":
            emp_id_value = row[11].value
            emp_name_value = row[1].value
            if emp_id_value is not None and emp_name_value is not None:
                dict_id_to_name[emp_id_value] = emp_name_value
            dict_in_out.setdefault(emp_id_value, []).append((row[0].value, "out"))

    logging.info("开始转换数据格式...")
    for k in dict_in_out:
        temp = {}
        for v in dict_in_out[k]:
            d, _, t = str(v[0]).partition(" ")
            temp.setdefault(format_date(d), []).append((t, v[1]))
        dict_in_out[k] = {
            d: dedup_consecutive(sorted(temp[d], key=lambda x: x[0]))
            for d in sorted(temp)
        }
    dict_in_out = {k: dict_in_out[k] for k in sorted(dict_in_out)}
    logging.info("开始计算加班时长...")
    dict_overtime = {}
    dict_overtime_night = {}
    for id in ids:
        if id not in dict_in_out:
            logging.warning(f"工号 {id} 不存在于进出场记录中，已跳过")
            continue
        dict_overtime[id] = {}
        dict_overtime_night[id] = []
        for d in dict_in_out[id]:
            if id in night_ids:
                dict_overtime_night[id].append(
                    calculate_dict_overtime_night(dict_in_out, id, d)
                )
            else:
                dict_overtime[id][d] = calculate_dict_overtime(dict_in_out, id, d)

    dict_used_overtime = deepcopy(dict_overtime)
    for id in night_ids:
        dict_used_overtime.pop(id, None)

    # 保存夜班原始加班数据（用于统计表"时长"列和明细表E-H列）
    dict_overtime_night_original = deepcopy(dict_overtime_night)

    logging.info("开始应用调整值...")
    wb2 = load_workbook_safe("计算结果.xlsx")
    ws2 = wb2["统计表"]
    rows = list(ws2.rows)
    total_chuanxiu = apply_row10_adjustments(
        rows,
        dict_used_overtime,
        dict_overtime,
        dict_overtime_night,
        night_ids,
    )
    logging.info(f"调整值应用完成，共处理 {len(total_chuanxiu)} 名员工")

    logging.info("开始处理夜班人员数据...")
    dict_used_overtime_night = {}
    for id in night_ids:
        if id not in dict_overtime_night:
            continue
        dict_used_overtime_night[id] = []
        for data in dict_overtime_night[id]:
            result1 = [x[0] if isinstance(x, tuple) else x for x in data]
            result2 = [x[1] if isinstance(x, tuple) else x for x in data]
            dict_used_overtime_night[id].append(result1)
            dict_used_overtime_night[id].append(result2)
        dict_used_overtime_night[id] = [
            x for x in dict_used_overtime_night[id] if x[1] != 0
        ]
        dict_used_overtime_night[id].sort(key=lambda x: x[2], reverse=True)

    logging.info("开始计算36小时截断...")
    valid_ids = [id for id in ids if id not in night_ids]
    dict_used_overtime = calculate_36h_truncation(
        valid_ids, dict_used_overtime, state.weekday
    )
    dict_used_overtime_night = calculate_night_truncation(
        night_ids, dict_used_overtime_night, state.weekday, dict_overtime_night_original
    )

    logging.info("开始写入Excel结果...")
    write_dict_overtime_to_excel(
        valid_ids,
        night_ids,
        dict_in_out,
        dict_overtime,
        dict_overtime_night,
        dict_overtime_night_original,
        dict_used_overtime,
        dict_used_overtime_night,
        total_chuanxiu
    )
    logging.info("计算完成，结果已写入 计算结果.xlsx")
