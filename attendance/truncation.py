"""加班费上限截断：标准人员与夜班人员的加班费 / 串休拆分。"""

import logging

import config

from .utils import floor_half

# 标准人员加班费上限的默认值（小时）
DEFAULT_PAY_LIMIT_HOURS = 36.0


def _normalize_id(value) -> str:
    """把职号统一成字符串，兼容 int / float（如 60836 与 60836.0）。"""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def _validate_limit(value, default: float) -> float:
    """把配置值转成正数小时；非法值回退到 default。"""
    try:
        limit = float(value)
    except (TypeError, ValueError):
        return default
    if limit < 0:
        return default
    return limit


def resolve_pay_limit_hours(emp_id=None) -> float:
    """读取指定职号的加班费上限（小时）。

    取 ``config.STANDARD_OVERTIME_PAY_LIMIT_HOURS``：

    - 若为字典 ``{"职号": 小时数}``，按职号查找；未列出的职号回退到默认 36 小时；
    - 若为单个数字，则所有职号统一使用该值；
    - 配置缺失或取值非法时，回退到默认 36 小时。
    """
    try:
        raw = config.STANDARD_OVERTIME_PAY_LIMIT_HOURS
    except AttributeError:
        return DEFAULT_PAY_LIMIT_HOURS

    if isinstance(raw, dict):
        target = _normalize_id(emp_id)
        for key, value in raw.items():
            if _normalize_id(key) == target:
                return _validate_limit(value, DEFAULT_PAY_LIMIT_HOURS)
        return DEFAULT_PAY_LIMIT_HOURS

    return _validate_limit(raw, DEFAULT_PAY_LIMIT_HOURS)


def calculate_36h_truncation(valid_ids: list, dict_used_overtime: dict,
                             weekday: dict, LIMIT: float = None) -> dict:
    """只计算标准人员的加班费上限截断

    LIMIT 为 None 时，按职号读取 ``config.STANDARD_OVERTIME_PAY_LIMIT_HOURS``，
    未指定的职号默认 36 小时；显式传入 LIMIT 时对所有职号统一生效。

    按 weekday 分组（节假日/休息日/工作日），每组内按小时数降序排列
    节假日优先 fill：节假日总 ≥ 上限时按降序逐个扣直到上限
    否则节假日全 pay，剩余预算给休息日，最后给工作日
    """
    for id in valid_ids:
        if id not in dict_used_overtime:
            continue
        if not dict_used_overtime[id]:
            continue

        limit = LIMIT if LIMIT is not None else resolve_pay_limit_hours(id)

        day_dict = dict_used_overtime[id]

        # 单次遍历分组：按 weekday 分成 3 个子字典
        holiday_items, weekday_items, workday_items = {}, {}, {}
        for d, v in day_dict.items():
            wd = weekday.get(d)
            if wd == 3:
                holiday_items[d] = v[0]
            elif wd == 2:
                weekday_items[d] = v[0]
            elif wd == 1.5:
                workday_items[d] = v[0]

        dictfee_holiday = dict(
            sorted(holiday_items.items(), key=lambda item: item[1], reverse=True)
        )
        dictfee_weekday = dict(
            sorted(weekday_items.items(), key=lambda item: item[1], reverse=True)
        )
        dictfee_workday = dict(
            sorted(workday_items.items(), key=lambda item: item[1], reverse=True)
        )

        cash_dict = {}
        rest_dict = {}
        remainer = limit

        def assign_all(category_dict):
            """整组全 pay，剩余预算相应减少"""
            nonlocal remainer, cash_dict
            for date_key, hours in category_dict.items():
                cash_dict[date_key] = hours
            remainer = round(remainer - floor_half(sum(category_dict.values())), 2)

        def fill_until_zero(category_dict):
            """按降序逐个扣，直到扣满上限（remainer ≤ 0）或该组扣完"""
            nonlocal remainer, cash_dict, rest_dict
            for date_key, hours in category_dict.items():
                if remainer <= 0:
                    rest_dict[date_key] = hours
                    continue
                if hours <= remainer:
                    cash_dict[date_key] = hours
                    remainer = round(remainer - hours, 2)
                else:
                    cash_dict[date_key] = remainer
                    rest_dict[date_key] = round(hours - remainer, 2)
                    remainer = 0
            return remainer == 0

        if sum(dictfee_holiday.values()) >= remainer:
            fill_until_zero(dictfee_holiday)
        else:
            assign_all(dictfee_holiday)
            if remainer > 0:
                if sum(dictfee_weekday.values()) >= remainer:
                    fill_until_zero(dictfee_weekday)
                else:
                    assign_all(dictfee_weekday)
                    if remainer > 0:
                        fill_until_zero(dictfee_workday)

        for d in dict_used_overtime[id]:
            hours, night_type = (
                dict_used_overtime[id][d][0],
                dict_used_overtime[id][d][1],
            )
            pay = cash_dict.get(d, 0)
            comp_off = rest_dict.get(d, 0)
            if d not in cash_dict and d not in rest_dict:
                pay = 0
                comp_off = hours
            dict_used_overtime[id][d] = [hours, night_type, pay, comp_off]

    return dict_used_overtime


def calculate_night_truncation(night_ids: list, dict_used_overtime_night: dict,
                               weekday: dict,
                               dict_overtime_night_original: dict = None) -> dict:
    """夜班加班截断计算
    加班费上限按职号读取 ``config.STANDARD_OVERTIME_PAY_LIMIT_HOURS``
    （与标准制人员同一份配置，未指定的职号默认 36 小时）。

    按系数从大到小遍历：
    Phase 1 (加班费): sum < pay_limit → x=t, y=0
    Phase 2 (截断): 达到 pay_limit 时, x=剩余, y=t-x
    Phase 3 (串休): sum_comp < comp_limit → x=0, y=t
    Phase 4 (串休截断): 达到 comp_limit 时, y=剩余, 超出部分 x=0,y=0

    Args:
        night_ids: 夜班人员工号列表
        dict_used_overtime_night: 夜班加班数据字典
        weekday: 工作日类型字典
        dict_overtime_night_original: 调整前的夜班加班数据（用于计算total_hours）
    Returns:
        处理后的夜班加班数据字典
    """
    for emp_id in night_ids:
        if emp_id not in dict_used_overtime_night:
            continue
        entries = dict_used_overtime_night[emp_id]
        if not entries:
            continue

        # 优先使用调整前的总加班（不包含adjustments的影响）
        if dict_overtime_night_original and emp_id in dict_overtime_night_original:
            total_hours = sum(
                day + night
                for _, (day, night), _, _ in dict_overtime_night_original[emp_id]
            )
        else:
            total_hours = sum(x[1] for x in entries)
        # 计算当月工作日总小时（工作日按 8 小时计）
        work_hours = sum(1 for x in weekday if weekday[x] == 1.5) * 8

        #9月特殊情况，统计9月21日-9月30日
        # work_hours = 7 * 8
        # 对夜班人员按工号从 config 中读取年假天数并从 work_hours 中扣减（d * 8）
        try:
            vac_days = int(config.NIGHT_EMPLOYEE_VACATION_DAYS.get(emp_id, 0))
            if vac_days > 0:
                work_hours = max(0, work_hours - vac_days * 8)
        except Exception:
            # 配置异常则忽略扣减，保留原始 work_hours
            pass

        # 加班费上限：与标准制人员共用 config 配置，未指定的职号默认 36 小时
        pay_cap = resolve_pay_limit_hours(emp_id)

        if total_hours > work_hours:
            overtime = total_hours - work_hours
            pay_limit = min(overtime, pay_cap)
            comp_limit = max(overtime - pay_cap, 0)
        else:
            pay_limit = 0
            comp_limit = 0

        sum_pay = 0.0
        sum_comp = 0.0

        for i, entry in enumerate(entries):
            date, t, coe, night_type = entry
            x, y = 0.0, 0.0
            remaining = t

            if sum_pay < pay_limit and remaining > 0:
                pay_amount = min(remaining, pay_limit - sum_pay)
                x = pay_amount
                sum_pay += pay_amount
                remaining -= pay_amount

            if comp_limit > 0 and sum_comp < comp_limit and remaining > 0:
                comp_amount = min(remaining, comp_limit - sum_comp)
                y = comp_amount
                sum_comp += comp_amount
                remaining -= comp_amount

            entries[i] = [date, t, coe, night_type, x, y]

        dict_used_overtime_night[emp_id] = entries
        logging.info(f"夜班人员 {emp_id}: 加班费 {sum_pay:.2f}h, 串休 {sum_comp:.2f}h")
    return dict_used_overtime_night
