"""加班计算 attendance 包。

按职责拆分自原 ``process_attendance.py``：

- ``constants``    : 时间/班次常量
- ``state``        : 运行期共享状态（weekday、dict_id_to_name）
- ``utils``        : 通用工具（时间转换、日期格式化、去重等）
- ``overtime_calc``: 单日加班时长核心算法
- ``adjustments``  : 统计表 K 列调整值处理
- ``truncation``   : 36 小时截断
- ``excel_writer`` : 结果写回 Excel
- ``pipeline``     : 主流程 calculate_main
"""

from . import state
from .adjustments import (
    apply_row10_adjustments,
    collect_adjustments,
    get_total_adjustment_hours,
)
from .constants import NIGHT_TYPE_MAP, T0, T8, T12, T13, T17, T18, T24
from .excel_writer import _write_mingxi_row, write_dict_overtime_to_excel
from .overtime_calc import calculate_dict_overtime, calculate_dict_overtime_night
from .pipeline import calculate_main
from .truncation import (
    DEFAULT_PAY_LIMIT_HOURS,
    calculate_36h_truncation,
    calculate_night_truncation,
    resolve_pay_limit_hours,
)
from .utils import (
    _set_if_nonzero,
    dedup_consecutive,
    floor_half,
    format_date,
    get_night_type_display,
    load_workbook_safe,
    to_sec,
)

__all__ = [
    "state",
    "T0", "T8", "T12", "T13", "T17", "T18", "T24",
    "NIGHT_TYPE_MAP",
    "get_night_type_display",
    "to_sec",
    "load_workbook_safe",
    "format_date",
    "dedup_consecutive",
    "floor_half",
    "_set_if_nonzero",
    "calculate_dict_overtime",
    "calculate_dict_overtime_night",
    "apply_row10_adjustments",
    "collect_adjustments",
    "get_total_adjustment_hours",
    "_write_mingxi_row",
    "write_dict_overtime_to_excel",
    "calculate_36h_truncation",
    "calculate_night_truncation",
    "resolve_pay_limit_hours",
    "DEFAULT_PAY_LIMIT_HOURS",
    "calculate_main",
]
