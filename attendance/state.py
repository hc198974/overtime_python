"""运行期共享状态：工作日倍率与工号 → 姓名映射。

原 ``process_attendance.py`` 通过模块级全局变量保存这些状态，拆分后集中放
在本模块中，避免各子模块之间产生循环依赖。

- ``weekday``: {YYYYMMDD: 1.5/2/3}，导入时即由 Crili 抓取（保持原有行为）
- ``dict_id_to_name``: 工号 → 姓名，由 ``pipeline.calculate_main`` 填充
"""

import config
from demos import Crili

# 工作日倍率（工作日 1.5 / 休息日 2 / 节假日 3）
_crili = Crili(config.YEAR, config.MONTH)
weekday = _crili.parseHTML()

# 工号 → 姓名 映射（由 calculate_main 读取进出场记录时填充）
dict_id_to_name = {}
