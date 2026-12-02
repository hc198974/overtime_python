"""通用工具函数：时间转换、日期格式化、Excel 辅助等。"""

import datetime
import logging

from openpyxl import load_workbook

from .constants import NIGHT_TYPE_MAP


def get_night_type_display(night_type: str, wd) -> str:
    """根据夜班类型和工作日类型返回显示文字。
    - 混合模式 day+front / back+day 仅在休息日/节假日（wd=2/3）显示"白天"部分
    - 工作日（wd=1.5）下，17:00 前不算加班，混合模式只保留前后夜段
    Args:
        night_type: 班次类型字符串
        wd: 工作日类型（1.5=工作日, 2=休息日, 3=节假日）
    Returns:
        统计表 E 列显示文字
    """
    if night_type == "day+front":
        if wd in (2, 3):
            return "白天+前半夜"
        return "前半夜"
    if night_type == "back+day":
        if wd in (2, 3):
            return "后半夜+白天"
        return "后半夜"
    return NIGHT_TYPE_MAP.get(str(night_type), str(night_type))


def to_sec(t: str) -> int:
    """时间字符串转秒数
    Args:
        t: 时间字符串，格式 HH:MM:SS
    Returns:
        对应的秒数
    """
    h, m, s = map(int, t.split(":"))
    return h * 3600 + m * 60 + s


def load_workbook_safe(filename: str):
    """安全加载Excel文件，添加异常处理
    Args:
        filename: Excel文件名
    Returns:
        工作簿对象
    Raises:
        FileNotFoundError: 文件不存在
        PermissionError: 文件被占用
    """
    try:
        return load_workbook(filename=filename)
    except FileNotFoundError:
        logging.error(f"文件 {filename} 不存在")
        raise
    except PermissionError:
        logging.error(f"文件 {filename} 被占用，请先关闭后重试")
        raise


def format_date(value) -> str:
    """将日期值统一格式化为%Y%m%d字符串
    Args:
        value: 日期值，支持datetime.datetime、str等类型
    Returns:
        格式化后的日期字符串
    """
    if isinstance(value, datetime.datetime):
        return value.strftime("%Y%m%d")
    elif isinstance(value, str):
        for fmt in ["%Y-%m-%d", "%Y/%m/%d", "%Y%m%d"]:
            try:
                return datetime.datetime.strptime(value, fmt).strftime("%Y%m%d")
            except ValueError:
                continue
        return value
    else:
        return ""


def dedup_consecutive(records: list) -> list:
    """去重连续同向记录
    连续 in 保留最小（最早），连续 out 保留最大（最晚）
    Args:
        records: 已按时间升序排列的记录列表
    Returns:
        去重后的记录列表
    """
    if not records:
        return records
    result = [records[0]]
    for t, direction in records[1:]:
        last_t, last_dir = result[-1]
        if direction == last_dir:
            if direction == "in":
                continue
            else:
                result[-1] = (t, direction)
        else:
            result.append((t, direction))
    return result


def floor_half(hours: float) -> float:
    """向下取 0.5 的整数倍
    Args:
        hours: 小时数
    Returns:
        向下取整后的小时数
    """
    return int(hours * 2) / 2


def _set_if_nonzero(cell, value) -> None:
    """值非 0 时才写入单元格；0 / 0.0 / None / '' 跳过
    Args:
        cell: Excel单元格对象
        value: 要写入的值
    """
    if value in (0, 0.0, None, ""):
        return
    cell.value = value
