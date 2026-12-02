"""单日加班时长的核心计算逻辑（标准人员与夜班人员）。"""

import calendar
import datetime
import logging

from . import state
from .constants import T0, T8, T12, T13, T17, T18, T24
from .utils import to_sec

# 走道时间（秒）：出厂打卡比实际收工晚 0.5 小时（车间→厂门），需从加班时长中扣除。
# - normal：加班起点 = 17:00 + 走道 = 17:30（实际出厂时间再把这段扣掉）
# - front ：17:00 起算，出厂时直接减走道
# - 休息日/节假日：全天起算，同样减走道
WALKWAY_SECONDS = 1800


def calculate_dict_overtime(dict_in_out: dict, emp_id: str, d: str) -> list:
    """计算标准人员日加班时长
    Args:
        dict_in_out: 进出场记录字典
        emp_id: 工号
        d: 日期字符串
    Returns:
        [加班时长, 夜班类型]
    """
    records = dict_in_out[emp_id][d]
    if not records:
        return [0, "unknown"]
    if d not in state.weekday:
        return [0, "unknown"]
    wd = state.weekday[d]

    def overlap(a: int, b: int, x: int, y: int) -> int:
        """计算两个区间的重叠秒数"""
        return max(0, min(b, y) - max(a, x))

    in_count = sum(1 for _, direction in records if direction == "in")
    out_count = sum(1 for _, direction in records if direction == "out")

    # 班次类型说明：
    # - 前半夜加班 = 17:00-24:00 加班
    # - 后半夜加班 = 0:00-8:00 加班
    # - 纯前半夜（front）= 当天首次进厂 ≥ 17:00，在场完全落在前半夜窗口内
    # - 白天 = 8:00-17:00（白班 8 点起步，进厂 < 8:00 按 8:00 算）
    # - 0.5 小时走道时间：出厂打卡时间比实际收工晚 0.5 小时（车间→厂门），
    #   只对当天自闭合、有真实出厂打卡的 normal / front 扣减；
    #   normal 的加班起点直接取 17:30（见下方 intervals），且 18:00 前离厂不计加班
    # - 跨月份边界：若 d 是该月第一天则前一日视为无数据（可默认未出厂）；
    #              若 d 是该月最后一天则后一日视为无数据（可默认正常出厂）。
    #
    # 情况一：进厂记录多于出厂记录 → 白天+前半夜（混合模式）
    # 判定当天是否有白天+前半夜加班：看第二天该人员最后一条记录
    # 第二天最后记录为出厂 → 有白天+前半夜加班（次日 0:00 之后出厂）
    # 第二天最后记录为进厂 → 无白天+前半夜加班，记录不闭合
    # 第二天无数据：
    #   - d 是该月最后一天 → 默认正常出厂，视为有白天+前半夜加班
    #   - 否则 → 视为有进无出的连续不闭合记录，无法判定
    if in_count > out_count:
        next_d = (
            datetime.datetime.strptime(d, "%Y%m%d")
            + datetime.timedelta(days=1)
        ).strftime("%Y%m%d")
        next_records = dict_in_out.get(emp_id, {}).get(next_d, [])
        if next_records and next_records[-1][1] == "in":
            name = state.dict_id_to_name.get(emp_id, "")
            logging.warning(
                f"{name}（{emp_id}）{d} 进厂多于出厂，且第二天{next_d}最后记录为进厂，无法判定白天+前半夜加班"
            )
            night_type = "unknown"
            return [0, night_type]
        if not next_records:
            d_obj = datetime.datetime.strptime(d, "%Y%m%d")
            last_day = calendar.monthrange(d_obj.year, d_obj.month)[1]
            if d_obj.day != last_day:
                name = state.dict_id_to_name.get(emp_id, "")
                logging.warning(
                    f"{name}（{emp_id}）{d} 进厂多于出厂，且第二天{next_d}无数据（非月末最后一天），无法判定白天+前半夜加班"
                )
                night_type = "unknown"
                return [0, night_type]
        # 补齐 24:00 作为白天+前半夜加班的最晚结束时间
        records = list(records) + [("24:00:00", "out")]
        # 情况一：仅 1 条 in + 补齐 24:00，必然有白天+前半夜
        night_type = "day+front"
    # 情况二：进厂记录少于出厂记录 → 后半夜+白天（混合模式）
    # 判定当天是否有后半夜+白天加班：看前一天该人员最后一条记录
    # 前一天最后记录为进厂（即前一天未出厂，延续到今天）→ 有后半夜+白天加班
    # 前一天最后记录为出厂 → 无后半夜+白天加班依据，记录不闭合
    # 前一天无数据：
    #   - d 是该月第一天 → 默认未出厂，视为有后半夜+白天加班
    #   - 否则 → 视为有出无进的连续不闭合记录，无法判定
    elif in_count < out_count:
        prev_d = (
            datetime.datetime.strptime(
                d, "%Y%m%d") - datetime.timedelta(days=1)
        ).strftime("%Y%m%d")
        prev_records = dict_in_out.get(emp_id, {}).get(prev_d, [])
        if prev_records and prev_records[-1][1] == "out":
            name = state.dict_id_to_name.get(emp_id, "")
            logging.warning(
                f"{name}（{emp_id}）{d} 出厂多于进厂，且前一天{prev_d}最后记录为出厂，无法判定后半夜+白天加班"
            )
            night_type = "unknown"
            return [0, night_type]
        if not prev_records:
            d_obj = datetime.datetime.strptime(d, "%Y%m%d")
            if d_obj.day != 1:
                name = state.dict_id_to_name.get(emp_id, "")
                logging.warning(
                    f"{name}（{emp_id}）{d} 出厂多于进厂，且前一天{prev_d}无数据（非月初第一天），无法判定后半夜+白天加班"
                )
                night_type = "unknown"
                return [0, night_type]
        # 补齐 0:00 作为后半夜+白天加班的延续开始时间（前一天最后一刻进厂）
        records = [("00:00:00", "in")] + list(records)
        # 根据最后一条 out 时间判定班次类型
        out_times = [to_sec(t)
                     for t, direction in records if direction == "out"]
        if out_times and max(out_times) >= T8:
            # out ≥ 8:00 → 真正有后半夜+白天
            night_type = "back+day"
        else:
            # out < 8:00 → 仅后半夜加班，无白天
            night_type = "back"
    # 情况三：进出相等 → 分两种子情况处理
    # 3a) 最大出厂 < 最小入厂 → 后半夜 + 前半夜
    #     判定后半夜加班：看前一天该人员最后一条记录
    #         前一天最后记录为进厂（未出厂）→ 有后半夜加班
    #         前一天最后记录为出厂 → 无后半夜加班，记录不闭合
    #         前一天无数据 → 默认未出厂，视为有后半夜加班
    #     判定前半夜加班：看第二天该人员最后一条记录
    #         第二天最后记录为出厂 → 有前半夜加班
    #         第二天最后记录为进厂 → 无前半夜加班，记录不闭合
    #         第二天无数据 → 默认正常出厂，视为有前半夜加班
    # 3b) 首条 in 且末条 out → 标准班
    # 3c) 其他不闭合情况 → unknown
    elif in_count == out_count:
        out_times = [to_sec(t)
                     for t, direction in records if direction == "out"]
        in_times = [to_sec(t) for t, direction in records if direction == "in"]
        if max(out_times) < min(in_times):
            # 后半夜验证：前一天最后记录
            prev_d = (
                datetime.datetime.strptime(
                    d, "%Y%m%d") - datetime.timedelta(days=1)
            ).strftime("%Y%m%d")
            prev_records = dict_in_out.get(emp_id, {}).get(prev_d, [])
            if prev_records and prev_records[-1][1] == "out":
                logging.warning(
                    f"{d} 最大出厂早于最小入厂，但前一天{prev_d}最后记录为出厂，无法判定后半夜加班"
                )
                night_type = "unknown"
                return [0, night_type]
            # 前半夜验证：第二天最后记录
            next_d = (
                datetime.datetime.strptime(d, "%Y%m%d")
                + datetime.timedelta(days=1)
            ).strftime("%Y%m%d")
            next_records = dict_in_out.get(emp_id, {}).get(next_d, [])
            if next_records and next_records[-1][1] == "in":
                logging.warning(
                    f"{d} 最大出厂早于最小入厂，但第二天{next_d}最后记录为进厂，无法判定前半夜加班"
                )
                night_type = "unknown"
                return [0, night_type]
            night_type = "front+back"
            if wd == 1.5:
                intervals = [(T0, T8), (T17, T24)]
            elif wd in (2, 3):
                intervals = [(T0, T12), (T13, T24)]
            else:
                intervals = []
            dict_overtime_sec = 0
            for lo, hi in intervals:
                dict_overtime_sec += overlap(0, min(out_times), lo, hi)
                dict_overtime_sec += overlap(max(in_times), T24, lo, hi)
            return [round(max(0, dict_overtime_sec / 3600), 2), night_type]
        elif records[0][1] == "in" and records[-1][1] == "out":
            night_type = "normal"
        else:
            logging.warning(f"{d} 进出场记录不闭合，且不匹配已知情况")
            night_type = "unknown"
            return [0, night_type]
    else:
        logging.warning(f"{d} 进出场记录不闭合，且不匹配已知情况")
        night_type = "unknown"
        return [0, night_type]

    # 纯前半夜：当天第一次进场在 17:00 之后 → 当天在场完全落在前半夜窗口内。
    # normal（首 in 末 out）与 day+front（有进无出）都可能命中；
    # 跨零点的 front+back 已在上面提前 return，不受影响。
    in_times_all = [to_sec(t) for t, direction in records if direction == "in"]
    if (
        night_type in ("normal", "day+front")
        and in_times_all
        and min(in_times_all) >= T17
    ):
        night_type = "front"

    # 走道时间调整：仅对当天自闭合、有真实出厂打卡的 normal / front 生效。
    # day+front（有进无出，出厂时间补的是 24:00）没有真实出厂打卡，
    # 不存在走道时间占用，因此不调整，保持原数值。
    adjust = night_type in ("normal", "front") and in_count == out_count

    if wd == 1.5:
        if night_type == "back":
            # 后半夜加班：0:00-8:00
            intervals = [(T0, T8)]
        elif night_type == "front":
            # 前半夜加班：17:00-24:00
            intervals = [(T17, T24)]
        elif night_type == "day+front":
            # 白天+前半夜（工作日）：仅前半夜 17:00-24:00（17:00 前不算加班）
            intervals = [(T0, T8), (T17, T24)]
        elif night_type == "back+day":
            # 后半夜+白天（工作日）：仅后半夜 0:00-8:00（17:00 前不算加班）
            intervals = [(T0, T8), (T17, T24)]
        else:
            # normal（白班延长型）：17:30 起算，即 17:00 下班到实际出厂再减去 0.5h 走道
            intervals = [(T17 + WALKWAY_SECONDS, T24)]
    elif wd in (2, 3):
        if night_type == "back":
            intervals = [(T0, T8)]
        elif night_type == "front":
            intervals = [(T17, T24)]
        elif night_type == "day+front":
            # 白天+前半夜：8:00-17:00（休息日/节假日）+ 17:00-24:00
            intervals = [(T8, T12), (T13, T17), (T17, T24)]
        elif night_type == "back+day":
            # 后半夜+白天（休息日/节假日）：0:00-8:00 + 8:00-17:00
            intervals = [(T0, T8), (T8, T12), (T13, T17)]
        else:
            intervals = [(T8, T12), (T13, T24)]
    else:
        intervals = []

    dict_overtime_sec = 0
    in_time = None
    # 白班 8 点起步：day+front 模式下 in < 8:00 视为 8:00
    round_in_to_t8 = night_type == "day+front"
    for t, direction in records:
        ts = to_sec(t)
        if direction == "in":
            in_time = ts
            if round_in_to_t8 and in_time < T8:
                in_time = T8
        elif direction == "out" and in_time is not None:
            out_time = ts
            for lo, hi in intervals:
                dict_overtime_sec += overlap(in_time, out_time, lo, hi)
            in_time = None

    # ---------------------------------------------------
    # 支持特殊工号的自定义算法（）
    # if emp_id in ["QB33"]:
    #     if d in ["20260903", "20260904", "20260907", "20260908", "20260909", "20260910", "20260911", "20260914", "20260915", "20260916"]:
    #         try:
    #             dict_overtime_sec = 0
    #         except Exception as e:
    #             logging.warning(f"special overtime standard failed for {emp_id} {d}: {e}, fallback to default")

    # -----------------------------------------------------

    # normal：18:00 前离厂不计加班
    if wd == 1.5 and night_type == "normal":
        out_times = [to_sec(t) for t, direction in records if direction == "out"]
        if not out_times or max(out_times) <= T18:
            dict_overtime_sec = 0

    # 走道时间：normal 已在窗口起点（17:30）扣过，这里只处理 front 与休息日/节假日
    if adjust and dict_overtime_sec > 0:
        if wd == 1.5:
            if night_type == "front":
                dict_overtime_sec -= WALKWAY_SECONDS
        elif wd in (2, 3):
            dict_overtime_sec -= WALKWAY_SECONDS

    return [round(max(0, dict_overtime_sec / 3600), 2), night_type]


def calculate_dict_overtime_night(dict_in_out: dict, emp_id: str, d: str) -> list:
    """夜班加班计算逻辑，融合自 overtime_night.py
    Args:
        dict_in_out: 进出场记录字典
        emp_id: 工号
        d: 日期字符串
    Returns:
        [日期, 总加班时长元组, 系数元组, 夜班类型]
    """
    records = dict_in_out[emp_id][d]

    if not records:
        return [d, (0, 0), (0, 0), "unknown"]
    if d not in state.weekday:
        return [d, (0, 0), (0, 0), "unknown"]
    wd = state.weekday[d]

    def calday(time1: int, time2: int) -> float:
        """计算白天加班（扣除午休）"""
        hour = 0
        if time2 > time1:
            if time1 < T8:
                time1 = T8
            if time2 < T8:
                time2 = T8
            if T12 < time1 < T13:
                time1 = T12
            if T12 < time2 < T13:
                time2 = T13
            if time1 <= T12 and time2 >= T13:
                hour = round((time2 - time1) / 3600, 2) - 1.5
            else:
                hour = round((time2 - time1) / 3600, 2) - 0.5
            if hour < 0:
                hour = 0
            return round(hour, 2)
        return 0

    def get_coe(wd_val: float) -> tuple:
        """根据班次获取加班和时间"""
        if wd_val == 1.5:
            return (1.5, 1.5)
        elif wd_val == 2:
            return (2, 1.5)
        elif wd_val == 3:
            return (3, 2)
        else:
            return (0.0, 0.0)

    in_times = [to_sec(t) for t, direction in records if direction == "in"]
    out_times = [to_sec(t) for t, direction in records if direction == "out"]

    time1 = in_times[0] if in_times else None
    time2 = out_times[-1] if out_times else None

    total_hours = (0.0, 0.0)
    coe = (0.0, 0.0)
    night_type = "unknown"

    # 场景 1: 夜班上半夜 (有进无出，且进厂时间 >= 12:00)
    if time1 is not None and time2 is None and time1 >= T12:
        night_type = "front"
        if time1 < T17:
            time1 = T17
        total_hours = (0.0, round((T24 - time1) / 3600, 2))
        coe = get_coe(wd)

    # 场景 2: 夜班下半夜 (无进有出，且出厂时间 <= 12:00)
    elif time1 is None and time2 is not None and time2 <= T12:
        night_type = "back"
        if time2 > T8:
            time2 = T8
        total_hours = (0.0, round((time2 - T0) / 3600, 2))
        coe = get_coe(wd)

    # 场景 3: 白天 + 前半夜 (有进无出，且进厂时间 <= 12:00)
    elif time1 is not None and time1 <= T12 and time2 is None:
        night_type = "day_front"
        day_value = calday(time1, T17)
        night_value = round((T24 - T17) / 3600, 2)
        total_hours = (day_value, night_value)
        coe = get_coe(wd)

    # 场景 4: 后半夜 + 白天 (无进有出，且出厂时间 >= 13:00)
    elif time1 is None and time2 is not None and time2 >= T13:
        night_type = "day_back"
        night_value = round((T8 - T0) / 3600, 2)
        if time2 > T17:
            time2 = T17
        day_value = calday(T8, time2)
        total_hours = (day_value, night_value)
        coe = get_coe(wd)

    # 场景 5: 纯白班 (有进有出)
    elif time1 is not None and time2 is not None and time1 < time2:
        night_type = "day"
        hour = calday(time1, min(time2, T17))
        total_hours = (hour, 0.0)
        coe = get_coe(wd)

    # 场景 6: 连续上夜班，前半夜+后半夜
    elif time1 is not None and time2 is not None and time2 < time1:
        night_type = "front+back"
        if time1 < T17:
            time1 = T17
        if time2 > T8:
            time2 = T8
        total_hours = (0.0, round((T24 - time1) /
                       3600 + (time2 - T0) / 3600, 2))
        coe = get_coe(wd)
    else:
        logging.warning(f"{d} 进出场记录异常，无法判定夜班类型")
        return [d, (0.0, 0.0), (0.0, 0.0), "unknown"]

    return [d, total_hours, coe, night_type]
