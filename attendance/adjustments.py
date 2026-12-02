"""统计表 row[10]（K 列）调整值的读取与应用。"""

from .utils import format_date


def apply_row10_adjustments(
    rows,
    dict_used_overtime=None,
    dict_overtime=None,
    dict_overtime_night=None,
    night_ids=None,
):
    """读取统计表 row[10] 的非 0 调整值，并把它们应用到加班结果。"""
    adjustments = {}
    for row in rows:
        id_value = row[1].value
        date_value = format_date(row[2].value)
        value = row[10].value
        if not id_value:
            continue
        if value in (None, 0, 0.0, "", False):
            continue

        adjustments.setdefault(id_value, {})[date_value] = value

        if dict_used_overtime is None or dict_overtime is None:
            continue

        if id_value in dict_used_overtime and date_value in dict_used_overtime[id_value]:
            dict_used_overtime[id_value][date_value][0] = (
                dict_overtime[id_value][date_value][0] + value
            )

        if night_ids is not None and id_value in night_ids:
            for i, entry in enumerate(dict_overtime_night[id_value]):
                if entry[0] != date_value:
                    continue
                dayvalue, nightvalue = entry[1]
                if nightvalue + value > 0:
                    nightvalue += value
                else:
                    s = nightvalue + value
                    nightvalue = 0
                    dayvalue += s
                dict_overtime_night[id_value][i] = [
                    entry[0],
                    (dayvalue, nightvalue),
                    entry[2],
                    entry[3],
                ]
    return adjustments


def collect_adjustments(*args, **kwargs):
    """兼容旧调用入口，实际委托给 apply_row10_adjustments。"""
    return apply_row10_adjustments(*args, **kwargs)


def get_total_adjustment_hours(total_chuanxiu, id_value):
    """汇总某个工号在总调整值字典中的和。"""
    if not total_chuanxiu or id_value not in total_chuanxiu:
        return 0.0
    return round(sum(total_chuanxiu[id_value].values()), 2)
