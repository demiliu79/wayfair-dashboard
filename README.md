# Wayfair 智能运营数据看板 · 本机数据访问修复版 1.0.6

## 固定看板网址
启动后始终使用同一个本机网址：`http://127.0.0.1:8766/`。

## 本次修复
- Wayfair Excel 文件可能把工作表范围标记为 1,048,576 行；解析前重置虚假范围，避免导入卡住。
- 修复导入成功后数据已写入、但 API 因返回时间戳 KeyError 又报告失败的问题。
- 本机 JSON 损坏时不再静默回退空数据；存在有效备份则自动恢复并保留损坏原件，无备份则明确报错、不覆盖原件。
- 每次保存前自动备份 `data/store.json`，保留最近 9 份备份。
- 新增 `/api/health` 数据访问诊断接口。
- 多渠道订单 CSV/Excel 可同时选择多个文件，按日期归档并合并；同渠道同一订单行号更新，未提供订单行号时仅排除完全相同记录。
- 服务器动态兼容旧版 HTML，补入多渠道订单入口并禁用页面缓存；无需更换本机看板地址。

## 数据安全
业务数据只保存在本机 `data/store.json`、`data/backups/` 和 `data/screenshots/`。自动更新器只更新白名单程序文件，不读取、上传、覆盖或删除 `data/`。公开 GitHub 仓库不包含业务报表或本机数据。

## 启动
双击 `启动看板.cmd`。要求 Windows Python 3.12、openpyxl 和 tzdata。启动时检查程序更新，再启动本机服务。请保持命令窗口打开。

## 数据导入
1. 库存和订单 Excel：订单按工作表月份替换；未上传月份保留；库存、库龄和映射快照按完整工作簿刷新。
2. 多渠道订单：必需 PO Date（或 Order Date）及订单号；渠道取 Store Name / Channel 或手工填写。不同渠道同月累加，历史订单与库存保留。
3. 广告 Excel：Product + Keyword 按报告日期合并，同报告类型同日期覆盖，其他历史日期保留；Campaign 不重复计入。
4. 价格变化 Excel、退款 CSV、Incident & Return CSV、Price Competitiveness Excel 按各自入口导入。

截图只存储在本机，须核对后才纳入业务数据。CSV 模板为 `订单CSV导入模板.csv`。

## 1.0.6 上传诊断
上传前读取本机文件内容，明确区分文件读取失败、连接中断和服务器业务错误。导入界面汇总每个文件结果；通过 `/api/health` 可核对版本和本机数据路径。单个文件大小上限 200 MB。未取得订单行号时，不自动猜测变化后的记录是否为同一订单行。

## 1.0.6 CastleGate / Dropship 原生订单报表兼容
- 支持 CastleGate_SC_Export 和 Dropship_PO_Export 的 Excel 原始表头，无需转 CSV；按文件名自动识别履约渠道，保留 Store Name 与 Sales Channel 原始口径。
- PO Date 从 MM/DD/YYYY 统一为 YYYY-MM-DD；Item Number 映射 Part Number；Destination Country 映射 Country；Ship To State 映射 Region（已有字段优先）。
- 修复文件选择器只获取单个 DOM 元素、无法执行多选监听与提交的问题。多渠道订单入口可批量选择文件并逐个提交；每个文件独立保存，失败显示原因。
- 同渠道同 PO Number + 唯一订单行号或 Item Number 合并；无唯一匹配时保留原始明细或拒绝有歧义的更新，避免静默覆盖。不同履约渠道分开统计。
- 启动后 /api/health 返回 version 1.0.6；原网址和本地数据目录不变。
