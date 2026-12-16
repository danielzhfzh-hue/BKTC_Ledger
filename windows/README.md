# 上海康肯营业管理系统 · 1.16.6

## 使用

Windows x64 使用安装程序。升级前请备份并关闭所有窗口。1.16.5 用户也可关闭所有页面后在托盘选择「检查服务更新」。从旧版升级需要安装一次。旧安装目录、注册表键和配置路径沿用原名，以保留浏览器授权和历史数据。

- Windows 桌面及开始菜单的「上海康肯营业管理系统」打开 WebView2 客户端。首次用浏览器请从托盘选择「在浏览器打开」，授权后收藏默认地址 http://127.0.0.1:18765/ 。两种入口访问同一数据库。不要在多个窗口同时修改同一笔数据。
- 服务进程位于 %LOCALAPPDATA%\Programs\LedgerWeb\runtime。登录启动参数为 --background。用户配置、运行日志和默认数据位于 %LOCALAPPDATA%\BKTC_LedgerWeb。初次启动会读取旧版 %APPDATA%\BKTC_Ledger\config.json。若发现已配置的数据库不存在，会停止启动，防止误用空库。
- macOS Apple 芯片用户将 .app 放到可写的应用目录后启动。应用使用 WebKit 和仅在客户端运行期间存在的本机回环接口，不安装登录服务。沿用 ~/Library/Application Support/BKTC_Ledger/config.json。初次启动请在设置中核对数据库路径与订单数量。
- 从 1.16.6 开始，在「设置」中选择「检查更新」。下载完成后保存工作并关闭其他窗口，在发起下载的窗口点击「立即重启」。更新器在程序目录外运行，自动备份、替换并启动。新版本未在规定时间内加载指定数据库会触发回滚。更新备份位于配置目录下的「更新备份」。
- 分发清单使用 Ed25519 签名。Windows 未签 Authenticode，Mac 采用本地 ad hoc 签名，未经 Apple 公证。跨电脑分发时可能看到系统安全提示。

## 构建与发布

使用 Windows x64 Python 3.11、PyInstaller onedir 和 Inno Setup 6。工作流 windows-web.yml 输出首次安装程序和完整运行时 Kanken-x64.zip。Mac ARM 使用安装了 requirements.txt 和 PyInstaller 的原生 Python 执行 bash scripts/build_mac_client.sh。

将 Windows 运行时压缩包和 Mac 打包生成的 Kanken-arm64.tar.gz 放在同一版本目录。运行时更新包只供更新器使用。首次分发使用 Windows 安装程序和 macOS .app 或其 ZIP。发布私钥只保存在发布机。

```sh
python scripts/publish_web_windows.py --version 1.16.6 --installer releases/windows-web/1.16.6/LedgerWeb-1.16.6-Windows-x64-Setup.exe --clients releases/clients/1.16.6 --notes "版本说明"
```

完整发布同时更新 /web-only/client/latest.json、/web-only/windows-x64/latest.json 和 /web-only/v1/latest.json。仅兼容的网页更新省略 --installer 与 --clients，版本号必须递增。勿覆盖已发布版本。旧桌面 stable 频道独立维护。
