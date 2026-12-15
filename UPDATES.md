# VPS 在线更新

入口为 `https://107.172.82.216/ledger/stable/latest.json`。应用只下载版本清单和程序包，不上传数据库、台账或备份。客户端内置专用 TLS 信任证书及 Ed25519 发布公钥；浏览器未安装该专用证书时会显示证书提示，不影响客户端验证。

首次使用：原 GitHub 更新客户端需要手动安装一次 1.15.0 过渡版。关闭旧程序后，macOS 替换原 `.app`；Windows 解压包，将原本地 `data` 文件夹放回新程序目录，或在设置中选回原数据库。先备份再替换，确认数据库路径正确后移除旧程序。后续在设置中检查更新、下载并安装即可。

## 发布新版本

仅构建和发布 Apple 芯片 macOS arm64 与 Windows x86_64。保留其他平台已签名的历史清单，不再为其创建新包。Windows 单文件程序放在有写入权限的独立目录中。1.15.11 起设置页显示下载进度，校验通过后选择立即重启安装或本次运行内稍后安装。旧客户端第一次更新仍使用原流程。

提升 app.py 版本号后，在 `main` 分支手动运行 `.github/workflows/vps-build.yml`，构建 Windows x86_64 和 macOS arm64 的纯程序更新包。Windows 使用 PyInstaller onefile，`package_update.py` 接收 `dist/BKTC_Ledger.exe` 并生成只含根目录 EXE 的 ZIP；macOS 仍打包 `.app`。Mac arm64 也可在本机用 PyInstaller 构建。在线更新包不允许包含 data、数据库、Excel、PDF 或发布私钥；打包脚本和客户端均执行检查。

```sh
release_version=1.15.2
.venv/bin/python scripts/package_update.py dist/BKTC_Ledger.app --output "releases/updates/${release_version}"
.venv/bin/python scripts/publish_update.py "releases/updates/${release_version}/BKTC_Ledger-macOS-arm64.tar.gz" --version "$release_version" --key macOS-arm64 --notes '更新说明'
.venv/bin/python scripts/publish_update.py "releases/updates/${release_version}/BKTC_Ledger-Windows-x86_64.zip" --version "$release_version" --key Windows-x86_64 --notes '更新说明'
```

Windows 更新包从 GitHub Actions artifact 下载后，在这台发布电脑执行发布命令。不要手工改 latest.json；发布脚本会验包、签名，先上传包，再原子替换清单。同版本已发布的包不可覆盖，需提升版本号。不同系统架构分别记录版本，没有对应架构时客户端显示未发布。

发布私钥保存在本机 `~/.config/BKTC_Ledger/publishing/release-signing.pem`；SSH 发布密钥为 `~/.ssh/ledger_updates_vps`。它们不在仓库和程序包中。请将发布密钥目录做离线加密备份。TLS 证书及密钥也在本机发布目录中，服务端副本位于 `/etc/nginx/tls.crt` 和 `/etc/nginx/tls.key`。更换服务器证书或签名公钥前，应先发布同时信任旧、新密钥的过渡客户端。

## 数据保留与恢复

客户端先校验发布签名、大小与 SHA-256，再解包暂存。旧进程退出后再创建最终 SQLite 一致性快照，包含已提交的 WAL 数据。Windows 程序目录中的 data、备份和导出文档在本机保留；外置数据库路径保持原位。新进程通过显式参数打开原数据库，并核对启动回执中的版本和数据库路径。失败时恢复程序、数据库及台账。

健康检查成功才删除旧程序目录、下载包和暂存文件；被占用的旧目录登记清理任务，下次启动重试。更新数据库快照保留最近 10 份，位于用户配置目录的“更新备份”。VPS 的版本目录为发布归档，不包含客户数据。

更新时应关闭其他正在使用同一数据库的 Ledger 实例；不要在更新过程中断电。自动恢复不能覆盖所有磁盘故障和系统中断，重要数据库仍需独立备份。macOS 当前为临时签名，首次安装可能需要右键打开；Windows 可能出现 SmartScreen 提示。应用安装目录需要当前用户具有写入权限。
