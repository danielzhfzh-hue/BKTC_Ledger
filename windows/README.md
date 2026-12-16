# Ledger Web · Windows x64

本目录对应常驻服务版本，入口为 windows_host.py。此安装包会使用真实的本地数据库。测试副本启动器仍为 preview.py，不能用它制作正式安装包。

## 部署和使用

安装文件 LedgerWeb-1.16.2-Windows-x64-Setup.exe 面向当前 Windows 用户。安装前退出旧版并备份数据库，保留原数据文件夹。安装目录为 %LOCALAPPDATA%\Programs\LedgerWeb，用户配置和新建数据位于 %LOCALAPPDATA%\BKTC_LedgerWeb。安装后启动默认浏览器，按 Ctrl+D 收藏 http://127.0.0.1:18765/ 。运行时只监听本机，不允许从局域网连接。

初次启动读取 %APPDATA%\BKTC_Ledger\config.json 的 database_path。已有路径失效时停止启动。找不到配置时创建空库。新版本已有自己的 config.json 后优先使用自己的配置。开始录入前核对设置页的路径和订单数。卸载不会删除数据库和用户配置。

HKCU 的 Run 项通过 --background 静默启动。登录后可以直接点击收藏夹。新浏览器或清理站点数据后，从开始菜单或托盘重新打开以授权默认浏览器。授权链接 90 秒内有效且只能使用一次，收藏不应包含 # 后的内容。只在可信电脑和自己的浏览器配置中使用。换人前从托盘撤销授权并退出服务。

托盘菜单提供数据库目录、备份、日志、启动项、界面更新、服务更新、重启和退出。日志为 service.log。端口冲突时，在用户配置目录新建 port.txt，写入 1024 至 65535 间未使用的端口号，重新启动并重新收藏。

## 构建

通过 .github/workflows/windows-web.yml 从当前分支生成安装包。使用 Windows x64 Python 3.11、PyInstaller onedir 和 Inno Setup 6。安装器引导程序为 PE32，内含的服务为 x64。windows/smoke.py 仅可在一次性 GitHub Windows 运行器使用，验证安装、启动项命令、固定地址、重连、退出及卸载。确认整个工作流通过再发布。安装文件不含业务库。发布清单的 Ed25519 签名不提供 Windows Authenticode 签名。

## 发布

在持有发布密钥的本机、与构建一致的工作树中执行。安装器版本应与 app.py、windows/ledger.iss 和验证脚本一致。运行发布前检查提交和文件名。不要把发布密钥交给 CI。

```sh
python scripts/publish_web_windows.py --version 1.16.2 --installer releases/windows-web/1.16.2/LedgerWeb-1.16.2-Windows-x64-Setup.exe
```

只发布网页时省略 --installer，并使用高于当前网页版本的版本号。网页频道为 /ledger/web-only/v1/latest.json，服务频道为 /ledger/web-only/windows-x64/latest.json。保留桌面版 /ledger/stable/latest.json。网页接口不兼容时升级 API 和频道，不向旧服务推送不兼容前端。服务启动约 20 秒后检查网页，随后约每 12 小时检查一次。服务整包由用户通过托盘检查、确认安装。服务离线时使用内置页面或已验证的缓存。
