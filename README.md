# Wayfair 智能运营数据看板 · 本机数据访问修复版 1.0.4

## 固定看板网址
启动后始终使用同一个本机网址：`http://127.0.0.1:8766/`。

## 本次修复
- Wayfair Excel 文件可能把工作表范围标记为 1,048,576 行；解析前重置虚假范围，避免导入卡住。
- 修复导入成功后数据已写入、但 API 因返回时间戳 KeyError 又报告失败的问题。
- 本机 JSON 损坏时不再静默回退空数据；存在有效备份则自动恢复并保留损坏原件，无备份则明确报错、不覆盖原件。
- 每次保存前自动备份 `data/store.json`，保留最近 9 份备份。
- 新增 `/api/health` 数据访问诊断接口。
- 订单 CSV 按 PO Date 自动归档为 YYYY-MM，只替换涉及月份，不清空库存、库龄、映射或其他月份。
- 服务器动态兼容旧版 HTML，补入订单 CSV 入口并禁用页面缓存；无需更换本机看板地址。

## 数据安全
业务数据只保存在本机 `data/store.json`、`data/backups/` 和 `data/screenshots/`。自动更新器只更新白名单程序文件，不读取、上传、覆盖或删除 `data/`。公开 GitHub 仓库不包含业务报表或本机数据。

## 启动
双击 `启动看板.cmd`。要求 Windows Python 3.12、openpyxl 和 tzdata。启动时检查程序更新，再启动本机服务。请保持命令窗口打开。

## 数据导入
1. 库存和订单 Excel：订单按工作表月份替换；未上传月份保留；库存、库龄和映射快照按完整工作簿刷新。
2. 订单 CSV：必需 PO Date（或 Order Date）；按日期分组到 YYYY-MM，只替换涉及月份。
3. 广告 Excel：Product + Keyword 按报告日期合并，同报告类型同日期覆盖，其他历史日期保留；Campaign 不重复计入。
4. 价格变化 Excel、退款 CSV、Incident & Return CSV、Price Competitiveness Excel 按各自入口导入。

截图只存储在本机，须核对后才纳入业务数据。CSV 模板为 `订单CSV导入模板.csv`。
