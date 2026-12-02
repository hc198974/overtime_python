"""兼容入口模块。

原 ``process_attendance.py`` 体积过大、可读性差，已按职责拆分到 ``attendance`` 包：

- ``attendance/constants.py``     : 时间/班次常量
- ``attendance/state.py``         : 运行期共享状态（weekday、dict_id_to_name）
- ``attendance/utils.py``         : 通用工具（时间转换、日期格式化、去重等）
- ``attendance/overtime_calc.py`` : 单日加班时长核心算法
- ``attendance/adjustments.py``   : 统计表 K 列调整值处理
- ``attendance/truncation.py``    : 36 小时截断
- ``attendance/excel_writer.py``  : 结果写回 Excel
- ``attendance/pipeline.py``      : 主流程 calculate_main

本模块仅做转发，保证 ``from process_attendance import calculate_main`` 等旧用法继续可用。
"""

import logging

from attendance import *  # noqa: F401,F403
from attendance import state
from attendance.constants import (  # noqa: F401
    NIGHT_TYPE_MAP,
    T0,
    T8,
    T12,
    T13,
    T17,
    T18,
    T24,
)

logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(levelname)s - %(message)s')

# 兼容旧代码对模块级状态变量的直接引用
weekday = state.weekday
dict_id_to_name = state.dict_id_to_name
