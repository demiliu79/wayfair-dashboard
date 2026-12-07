# Wayfair 智能运营数据看板

这是本机运行版。看板程序代码公开托管在 GitHub；业务数据仅保存在使用者自己的电脑上。

## 启动方式

1. Windows 安装 Python 3.12（安装时勾选 Python Launcher / `py`）。
2. 双击 `启动看板.cmd`。
3. 浏览器打开固定地址：`http://127.0.0.1:8766/`。
4. 使用期间保持命令窗口运行；关闭窗口会停止本机服务。

## 自动更新

启动脚本会先运行 `update_dashboard.py`，从本仓库读取 `update_manifest.json`，下载程序文件并校验 SHA-256，然后启动服务。更新只在启动时应用；发布新版本后，关闭旧窗口并再次双击启动脚本即可使用新版本。网络暂时不可用时，会继续启动本机已有版本。

自动更新只允许覆盖程序文件和看板前端文件，不会下载、覆盖或删除 `data/`、截图、导入的报表、`outputs/build_metadata.json` 或其他本地业务数据。订单、库存、广告、退款和价格数据不会上传到 GitHub。

## 数据位置

- `data/store.json`：本机导入数据的持久化文件。
- `data/screenshots/`：本机保存的辅助截图。
- `outputs/wayfair_inventory_dashboard.html`：看板前端程序文件。

`data/`、截图、业务报表、压缩包和本机生成的构建元数据均不属于公开仓库内容。

## 依赖和验证

```bat
py -3.12 -m pip install -r requirements.txt
node validate_dashboard_js.mjs
py -3.12 -m py_compile dashboard_server.py build_combined_dashboard.py update_dashboard.py
```

订单数据 CSV 模板只提供字段标题，不包含真实订单记录。

## 隐私边界

本仓库仅存放看板程序代码、静态界面、更新器、依赖声明和不含业务记录的导入模板。不要将真实 Excel/CSV 报表、`data/store.json`、截图或含业务数据的构建产物提交到 GitHub。
