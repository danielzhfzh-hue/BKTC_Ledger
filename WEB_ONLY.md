# Ledger Web 1.16.0 纯本地网页预览版

分支 `feature/web-only-1.16` 从混合版 f49803a 分出。只使用浏览器作为界面，后台 Python 服务仅监听 127.0.0.1 随机端口。无需安装桌面版或启动混合版。业务数据存放在本地 SQLite，浏览器清理缓存不会删除数据库。

## 试用

- Mac ARM 本地入口为 `releases/web-only/1.16.0/LedgerWeb.app`。双击启动默认浏览器。源码运行请安装 requirements.txt 后执行 `python preview.py`。在终端用 `python preview.py --no-browser` 可手动打开一次启动链接。链接含本机访问凭据，请勿分享。
- 首次启动以只读方式复制当前配置的数据库。副本存放在用户配置目录的 `web-only-preview/preview.db`，之后保留测试修改。无来源库时创建空库。与 `hybrid-preview` 相互独立。不要用 app.py 试用，它沿用业务库配置。
- 同次启动可刷新页面。其他标签页保存后，过期页面需要先保留修改再刷新。书签不能跨服务重启使用。设置中的停止服务按钮可立即退出。正常关闭最后一页约 15 秒后退出。浏览器崩溃或长时间冻结时，后台约 30 分钟未收到心跳会清理会话。
- 可编辑 Excel 从浏览器下载。导入选择本地 .xlsx，最大 23 MiB，数据仅发送至本机，差异预览和二次确认保留。台账等业务导出仍会在本机产生文件，下载副本由浏览器管理。
- 「检查界面更新」使用独立的 `/ledger/web-only/v1/latest.json`，仅接受签名、版本及接口匹配的网页包，缓存可离线使用。此开发频道尚未发布。签名包工具为 scripts/package_web.py。服务本身升级需要替换启动程序。

## 本地打包

仅针对 macOS arm64 和 Windows x64。请使用 preview.py 作为试用入口，避免使用稳定版发布流程。

```sh
# Mac ARM
python -m PyInstaller --windowed --name LedgerWeb --add-data "ui:ui" preview.py
plutil -replace LSUIElement -bool true dist/LedgerWeb.app/Contents/Info.plist
codesign --force --deep --sign - dist/LedgerWeb.app

# Windows x64
python -m PyInstaller --windowed --onefile --name LedgerWeb --add-data "ui;ui" preview.py
```

验证命令为 `python -m unittest discover -s tests -q`。
