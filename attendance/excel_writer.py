"""将加班计算结果写回 Excel（统计表、记录表、明细表）。"""

import datetime
import logging

import config

from . import state
from .adjustments import get_total_adjustment_hours
from .utils import (
    _set_if_nonzero,
    floor_half,
    format_date,
    get_night_type_display,
    load_workbook_safe,
)


def _write_mingxi_row(row: list, emp_id: str, total: float, work: float,
                      rest: float, holiday: float, pay_work: float,
                      pay_rest: float, pay_holiday: float,
                      adjustment_total: float) -> None:
    """写入明细表单行的公共逻辑
    Args:
        row: 工作表行对象
        emp_id: 工号
        total: 总加班时长
        work: 工作日加班
        rest: 休息日加班
        holiday: 节假日加班
        pay_work: 工作日转加班费
        pay_rest: 休息日转加班费
        pay_holiday: 节假日转加班费
        adjustment_total: 串休调整总和
    """
    _set_if_nonzero(row[4], round(total, 2))
    _set_if_nonzero(row[5], round(work, 2))
    _set_if_nonzero(row[6], round(rest, 2))
    _set_if_nonzero(row[7], round(holiday, 2))
    _set_if_nonzero(row[8], adjustment_total)
    floored_pay_work = floor_half(round(pay_work, 2))
    floored_pay_rest = floor_half(round(pay_rest, 2))
    floored_pay_holiday = floor_half(round(pay_holiday, 2))
    _set_if_nonzero(row[10], floored_pay_work)
    _set_if_nonzero(row[11], floored_pay_rest)
    _set_if_nonzero(row[12], floored_pay_holiday)
    _set_if_nonzero(
        row[9],
        round(floored_pay_work + floored_pay_rest + floored_pay_holiday, 2),
    )

    # 加班费金额：工资基数 = round(基本工资 / 21.75 / 8, 2)
    # 使用最低工资阈值：若 basic_salary < MIN_WAGE 则使用 MIN_WAGE 作为基数
    # P列工作日1.5倍 / Q列公休日2倍 / R列节假日3倍，O列为三者之和，加班费取整数
    basic_salary = row[3].value
    try:
        min_wage = float(config.MIN_WAGE)
    except Exception:
        min_wage = 0.0

    if isinstance(basic_salary, (int, float)) and basic_salary > 0:
        effective_salary = basic_salary if basic_salary >= min_wage else min_wage
    else:
        effective_salary = min_wage

    base_rate = round(effective_salary / 21.75 / 8, 2)
    p_value = round(base_rate * 1.5 * floored_pay_work)
    q_value = round(base_rate * 2 * floored_pay_rest)
    r_value = round(base_rate * 3 * floored_pay_holiday)
    o_value = round(p_value + q_value + r_value)
    _set_if_nonzero(row[15], p_value)
    _set_if_nonzero(row[16], q_value)
    _set_if_nonzero(row[17], r_value)
    _set_if_nonzero(row[14], o_value)


def write_dict_overtime_to_excel(
    ids,
    night_ids,
    dict_in_out,
    dict_overtime,
    dict_overtime_night,
    dict_overtime_night_original,
    dict_used_overtime,
    dict_used_overtime_night,
    total_chuanxiu=None,
):
    """将加班结果写入Excel文件（统计表、记录表、明细表）"""
    wb = load_workbook_safe("计算结果.xlsx")

    # ============ 统计表 ============
    ws = wb["统计表"]
    all_ids_set = set(ids) | set(night_ids)

    # 1) 清空目标 id 之前写入的单元格
    clear_cols_stat = {3, 4, 6, 7, 8, 9}
    for row in ws.iter_rows(min_row=2):
        if row[1].value not in all_ids_set:
            continue
        for col in clear_cols_stat:
            row[col].value = None

    # 2) 为夜班人员构建按日期索引的加班数据（调整后，用于加班费/串休）
    night_overtime_by_date = {}
    for night_id in night_ids:
        night_overtime_by_date[night_id] = {}
        if night_id in dict_overtime_night:
            for entry in dict_overtime_night[night_id]:
                date = entry[0]
                total_hours = sum(entry[1])
                night_type = entry[3]
                night_overtime_by_date[night_id][date] = [total_hours, night_type]

    # 2.1) 为夜班人员构建按日期索引的原始加班数据（未调整，用于统计表"时长"列）
    night_overtime_by_date_original = {}
    for night_id in night_ids:
        night_overtime_by_date_original[night_id] = {}
        if night_id in dict_overtime_night_original:
            for entry in dict_overtime_night_original[night_id]:
                date = entry[0]
                total_hours = sum(entry[1])
                night_type = entry[3]
                night_overtime_by_date_original[night_id][date] = [total_hours, night_type]
            logging.info(f"夜班人员 {night_id}: {len(dict_overtime_night[night_id])} 条加班记录")

    # 3) 为夜班人员构建按日期索引的加班费/串休数据（累加同一天的多条记录）
    # dict_used_overtime_night 结构: {id: [[date, t, coe, night_type, x, y], ...]}
    # x = 转加班费, y = 转串休
    night_pay_by_date = {}
    for night_id in night_ids:
        night_pay_by_date[night_id] = {}
        if night_id in dict_used_overtime_night:
            for entry in dict_used_overtime_night[night_id]:
                date = entry[0]
                x = entry[4]
                y = entry[5]
                if date in night_pay_by_date[night_id]:
                    night_pay_by_date[night_id][date][0] += x
                    night_pay_by_date[night_id][date][1] += y
                else:
                    night_pay_by_date[night_id][date] = [x, y]

    # 4) 重新写入所有人员（标准 + 夜班）
    for row in ws.rows:
        id = row[1].value
        if id not in all_ids_set:
            continue

        dt = format_date(row[2].value)
        if dt not in dict_in_out.get(id, {}):
            continue

        row[3].value = str(dict_in_out[id][dt])

        is_night = id in night_ids

        if is_night:
            # 加班费/串休使用调整后的值
            if dt in night_overtime_by_date.get(id, {}):
                _, night_type_for_pay = night_overtime_by_date[id][dt]
            else:
                night_type_for_pay = "unknown"
            # 时长列使用原始值（不含adjustments）
            if dt in night_overtime_by_date_original.get(id, {}):
                total_hours, night_type = night_overtime_by_date_original[id][dt]
            else:
                total_hours, night_type = 0, "unknown"
        else:
            if dt in dict_overtime.get(id, {}):
                total_hours, night_type = dict_overtime[id][dt]
            else:
                total_hours, night_type = 0, "unknown"

        wd_value = state.weekday.get(dt)
        row[4].value = get_night_type_display(str(night_type), wd_value)

        if dt in state.weekday:
            if state.weekday[dt] == 1.5:
                row[6].value = "工作日"
            elif state.weekday[dt] == 2:
                row[6].value = "休息日"
            elif state.weekday[dt] == 3:
                row[6].value = "节假日"

        _set_if_nonzero(row[8], total_hours)
        row[9].value = "夜班" if is_night else "标准"

        if is_night:
            if dt in night_pay_by_date.get(id, {}):
                pay, comp_off = night_pay_by_date[id][dt]
                if pay > 0 or comp_off > 0:
                    row[7].value = f"转加班费{round(pay, 2)}；转串休{round(comp_off, 2)}"
        else:
            if dt in dict_used_overtime.get(id, {}):
                pay = dict_used_overtime[id][dt][2]
                comp_off = dict_used_overtime[id][dt][3]
                if pay > 0 or comp_off > 0:
                    row[7].value = f"转加班费{round(pay, 2)}；转串休{round(comp_off, 2)}"

    # ============ 记录表 ============
    ws = wb["记录表"]
    date_col = {}
    for cell in ws[2]:
        if isinstance(cell.value, datetime.datetime):
            date_col[cell.value.strftime("%Y%m%d")] = cell.column
    ah_col = next((c.column for c in ws[2] if c.value == "合计"), None)
    ai_col = next((c.column for c in ws[2] if c.value == "可串休时间"), None)
    write_cols_jilu = set(date_col.values())
    if ah_col:
        write_cols_jilu.add(ah_col)
    if ai_col:
        write_cols_jilu.add(ai_col)

    # 1) 清空目标 id 之前写入的单元格
    all_ids_jilu = set(ids) | set(night_ids)
    for row in ws.iter_rows(min_row=3):
        if row[1].value not in all_ids_jilu:
            continue
        for col in write_cols_jilu:
            row[col - 1].value = None

    # 2) 写入标准人员加班记录
    for row in ws.iter_rows(min_row=3):
        id = row[1].value
        if id not in ids or id not in dict_used_overtime:
            continue
        total_hours = 0.0
        total_comp_off = 0.0
        for d, col in date_col.items():
            if d in dict_used_overtime[id]:
                hours, _, pay, comp_off = dict_used_overtime[id][d]
                _set_if_nonzero(row[col - 1], hours)
                total_hours += hours
                total_comp_off += comp_off
        if ah_col:
            _set_if_nonzero(row[ah_col - 1], round(total_hours, 2))
        if ai_col:
            _set_if_nonzero(row[ai_col - 1], round(total_comp_off, 2))

    # 3) 写入夜班人员的加班记录
    for row in ws.iter_rows(min_row=3):
        id = row[1].value
        if id not in night_ids or id not in dict_used_overtime_night:
            continue
        night_agg = {}
        for entry in dict_used_overtime_night[id]:
            date, t, coe, night_type, x, y = entry
            if date not in night_agg:
                night_agg[date] = {"pay": 0.0, "comp_off": 0.0}
            night_agg[date]["pay"] += x
            night_agg[date]["comp_off"] += y
        night_total_pay_comp = 0.0
        night_total_comp_off = 0.0
        for d, col in date_col.items():
            if d in night_agg:
                day_value = night_agg[d]["pay"] + night_agg[d]["comp_off"]
                _set_if_nonzero(row[col - 1], round(day_value, 2))
                night_total_pay_comp += day_value
                night_total_comp_off += night_agg[d]["comp_off"]
        if ah_col:
            _set_if_nonzero(row[ah_col - 1], round(night_total_pay_comp, 2))
        if ai_col:
            _set_if_nonzero(row[ai_col - 1], round(night_total_comp_off, 2))

    # ============ 明细表 ============
    ws = wb["明细表"]
    write_cols_mingxi = {5, 6, 7, 8, 9, 10, 11, 12, 13, 15, 16, 17, 18}

    # 1) 清空目标 id 的写入区域
    all_ids_mingxi = set(ids) | set(night_ids)
    for row in ws.iter_rows(min_row=4):
        if row[2].value not in all_ids_mingxi:
            continue
        for col in write_cols_mingxi:
            row[col - 1].value = None

    # 2) 重新写入（标准人员）
    for row in ws.iter_rows(min_row=4):
        id = row[2].value
        if id not in ids or id not in dict_overtime:
            continue
        total = work = rest = holiday = 0.0

        for d, entry in dict_overtime[id].items():
            hours, _ = entry
            total += hours
            wd = state.weekday.get(d, 0)
            if wd == 1.5:
                work += hours
            elif wd == 2:
                rest += hours
            elif wd == 3:
                holiday += hours

        adjustment_total = get_total_adjustment_hours(total_chuanxiu, id)

        pay_total = pay_work = pay_rest = pay_holiday = 0.0
        for d in dict_used_overtime[id]:
            pay_total += dict_used_overtime[id][d][2]
            wd = state.weekday.get(d, 0)
            if wd == 1.5:
                pay_work += dict_used_overtime[id][d][2]
            elif wd == 2:
                pay_rest += dict_used_overtime[id][d][2]
            elif wd == 3:
                pay_holiday += dict_used_overtime[id][d][2]

        _write_mingxi_row(row, id, total, work, rest, holiday,
                         pay_work, pay_rest, pay_holiday, adjustment_total)

    # 3) 写入夜班人员的加班记录
    # 夜班人员E-H列：截断后 x+y 的总和（= 加班费+串休 = 调整前总加班 - work_hours）
    #            J-M列：使用截断后 x 的值（加班费，不超过36小时）
    # 数据流：dict_overtime_night_original → [+workhours] → dict_overtime_night → [36h截断] → dict_used_overtime_night
    # E-H列 = 截断后 x+y 之和（= 调整前总加班 - work_hours）
    # J-M列 = 截断后 x 的值
    for row in ws.iter_rows(min_row=4):
        id = row[2].value
        if id not in night_ids or id not in dict_used_overtime_night:
            continue

        # E-H列：使用截断后的 dict_used_overtime_night 中 x+y 之和
        # 结构: [date, t, coe, night_type, x, y]
        night_data = dict_used_overtime_night[id]
        total = work = rest = holiday = 0.0  # E-H列（x+y 按 coe 分类）
        pay_work = pay_rest = pay_holiday = 0.0  # J-M列（仅 x）

        for entry in night_data:
            date, t, coe, night_type, x, y = entry
            hours = x + y  # 加班费 + 串休
            total += hours
            if coe == 1.5:
                work += hours
                pay_work += x
            elif coe == 2:
                rest += hours
                pay_rest += x
            elif coe == 3:
                holiday += hours
                pay_holiday += x

        total = round(total, 2)
        work = round(work, 2)
        rest = round(rest, 2)
        holiday = round(holiday, 2)

        adjustment_total = get_total_adjustment_hours(total_chuanxiu, id)

        _write_mingxi_row(row, id, total, work, rest, holiday,
                         pay_work, pay_rest, pay_holiday, adjustment_total)

    wb.save(filename="计算结果.xlsx")
    wb.close()
