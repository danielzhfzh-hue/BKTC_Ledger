# 工程交接

## 1.15.11 更新流程

今后只构建和发布 macOS arm64 和 Windows x86_64。沿用 main，发布步骤见 UPDATES.md。Windows 仅替换 EXE，禁止整体替换用户所在文件夹。

## 2026-12-15 尾差处理 · 1.15.9

- 当前本机应用为 `releases/ui/1.15.9/BKTC_Ledger.app`。继续使用原业务库。旧版本不支持尾差核销，请避免混用。
- `residuals.py` 管理限额、来源指纹及处理记录。`erp_store.process_residuals` 在事务中复核版本、金额和限额。历史保存在规则中，普通保存和 Excel 导入不能覆盖历史。
- 财务确认由操作人勾选，未接入审批系统。核销、撤销及补款后失效均需保留审计记录。

## 2026-12-15 主线切换 · 1.15.8

- 唯一开发入口为 `main`。本机主工作树是 `BKTC_Ledger-ui/`，沿用 1.15.7 的工作台、订单档案、应收人工调整和日期控件，合入 1.15.6 的搬入依頼書及 AM／PM 支持。
- 旧远程主线保留在 `archive/main-before-ui`（590007b），旧发布线 1617597 仅供历史回查。下方是历史交接记录。
- 本机原 `BKTC_Ledger/data/` 继续存放唯一业务库和 Excel 导出，切换工作树时不复制数据库。旧工作树保留 Git 元数据，请勿直接移除。
- 本机 Apple 芯片应用在 `releases/ui/1.15.8/BKTC_Ledger.app`。构建与推送主分支不会自动更新 VPS 清单。
- 验证命令为 `python -m unittest discover -s tests`。发布前检查跨平台构建和目标系统安装。

## 2026-12-08 打包 1.15.6

- 源码分支为 `release/vps-updater-1.15.6`，构建提交为 `7ad447b`。Windows x64 和 macOS arm64 的[构建和测试](https://github.com/danielzhfzh-hue/BKTC_Ledger/actions/runs/47983472669)均已通过。
- 打包前在 Chromium 和 WebKit 通过正常按钮走完搬入依頼書的生成流程，并调用实际 SQLite 后端写出 XLSX。核对了单批次选择限制、缺日期提示、AM／PM 圈选、设备对应关系、原版栏位和 A4 分页。2 台样张为 1 页，31 台样张为 3 页。
- 已校验程序包内嵌版本、前端文件和 AM／PM 导出依赖；macOS arm64 的代码签名与命令行启动也通过。Windows 仍待桌面实机安装验收。
- 此次为本地归档。Windows x64 和 macOS arm64 的 VPS 在线版本仍为 1.15.5。

| 平台 | 程序包 | 本地程序 |
| --- | --- | --- |
| Windows x64 | [ZIP](releases/updates/1.15.6/BKTC_Ledger-Windows-x86_64.zip) | [EXE](releases/builds/1.15.6/Windows-x86_64/BKTC_Ledger.exe) |
| Apple 芯片 Mac | [tar.gz](releases/updates/1.15.6/BKTC_Ledger-macOS-arm64.tar.gz) | [App](releases/builds/1.15.6/BKTC_Ledger.app) |

## 2026-12-08 发布 1.15.5

- 源码位于 `release/vps-updater-1.15.5`。构建提交为 `5e9568b`，[Windows x64 和 Apple 芯片 Mac 的构建与测试通过](https://github.com/danielzhfzh-hue/BKTC_Ledger/actions/runs/47980002724)。
- 两个更新包均已发布至 VPS。使用客户端的 TLS 信任和签名验证规则下载两个程序包，实际大小和 SHA-256 均与签名清单一致。Intel Mac 的线上版本保留 1.15.1。
- 日期选中后即关闭日历。搬入依頼書按 KE-403 参考版式每行显示一台设备，设备较多时自动分页。
- Apple 芯片 Mac 已验证包签名和命令行启动。Windows 已核对 EXE 架构、内置版本和前端内容。两端桌面客户端的实际安装替换流程待验收。

| 平台 | 更新包 | 本地程序 |
| --- | --- | --- |
| Windows x64 | [ZIP](releases/updates/1.15.5/BKTC_Ledger-Windows-x86_64.zip) | [EXE](releases/builds/1.15.5/Windows-x86_64/BKTC_Ledger.exe) |
| Apple 芯片 Mac | [tar.gz](releases/updates/1.15.5/BKTC_Ledger-macOS-arm64.tar.gz) | [App](releases/builds/1.15.5/BKTC_Ledger.app) |

## 2026-11-09 历史交接

## 当前基线

- 活动项目为 `BKTC_Ledger/`，源码工作版本为 `1.15.4`。
- 当前分支为 `release/vps-updater-1.15.2`，HEAD 为 `997b139`。分支名称沿用最初更新修复版本，工作区包含后续 1.15.3/1.15.4 修改。
- 当前有未提交的应用、界面、构建流程和文档修改，以及既有 `AUDIT.md` 删除。继续开发前核对 `git status --short`，在现有工作区基础上修改。
- 本机程序归档按系统和架构各保留最新版本。Windows x86_64 为 `1.15.4`，macOS arm64 为 `1.15.3`。
- 线上发布状态沿用 2026-11-07 的验证记录，Windows x86_64 为 `1.15.4`、macOS arm64 为 `1.15.3`、macOS x86_64 为 `1.15.1`。macOS x86_64 的更新包仅有线上记录，本机没有该平台归档。

## 已完成与待验收

- 1.15.2 已纳入订单中心合同/付款条件维护、批量维护、导航整合、日期选择器及语言切换修复。
- UI/UX 审计 A01～A04 已修复，覆盖筛选排序下的批量定位、独立联系人 ID、报价异步保存输入保护和模板副本隔离。原生 macOS 源码窗口验收已通过，持续回归位于 `tests/test_audit_regressions.py`、`tests/test_order_center.py` 等文件。
- 1.15.2 已修复 Windows 更新 helper 的进程等待逻辑，改用 Windows 同步句柄。更新链路保留程序包校验、数据库一致性快照及失败恢复。
- 1.15.3 已实现 Windows 首次启动数据库选择、按程序目录记忆外部数据库、订单运营多型号换行，以及 Windows onefile EXE 打包。
- 1.15.4 基于 1.15.3 提升版本号，用于 Windows 更新链路测试。交接记录中的 GitHub Actions run `42167345355` 三平台构建和 unittest 均成功。Windows 更新包已于 2026-11-07 发布并核对签名、下载大小和 SHA-256。
- 待验收为 Windows 客户端实际桌面启动与端到端在线更新。构建和单元测试结果已记录，客户端实机更新验收仍待完成。
- UI/UX 后续改进需求保留于 [审计报告](UI_UX_ERP_AUDIT_2026-11-05.md)。详细版本历史见 [changelog.md](changelog.md)。

## 本机最新程序包

| 平台 | 版本 | 在线更新包 | 可执行程序 |
| --- | --- | --- | --- |
| Windows x86_64 | 1.15.4 | [ZIP](releases/updates/1.15.4/BKTC_Ledger-Windows-x86_64.zip) | [EXE](releases/builds/1.15.4/Windows-x86_64/BKTC_Ledger.exe) |
| macOS arm64 | 1.15.3 | [tar.gz](releases/updates/1.15.3/BKTC_Ledger-macOS-arm64.tar.gz) | [App](releases/builds/1.15.3/BKTC_Ledger.app) |

- Windows ZIP 为 22,462,019 字节，SHA-256 为 `bf7e005940cb032a6db94d10d04f4fcf270812a3b35f2b2219f3e33268043b3c`。包内仅有根目录 `BKTC_Ledger.exe`。
- Windows EXE 为 22,789,406 字节，SHA-256 为 `bd2c46aa541b48d30618d0a37a975f999f0be4b5e9f82d06df1e8e3d08a41dcc`。
- macOS arm64 tar.gz 为 21,701,636 字节，SHA-256 为 `c1e8e2560710ca0579f53826df34d424d32db44238a8605522d372c4cdcd5f64`。本机另保留同版本 `.app`。
- 发布和恢复流程见 [UPDATES.md](UPDATES.md)。

## 本机业务数据基线

- 权威数据库为 [data/BKTC_Ledger.db](data/BKTC_Ledger.db)，schema 11、revision 19，最后业务保存时间为 2026-11-05 12:33。
- 合同 46、付款条件 98、设备 632、发货批次 141、开票 109、回款 127。2026-11-09 只读复核 SQLite 完整性为 `ok`，外键违规为 0。
- 台账导出为 [data/BKTC_Ledger.xlsx](data/BKTC_Ledger.xlsx)。上次业务交接记录为 revision 19、48 个工作表，未回收 72 行、合计 ¥23,445,289.02。
- 保留 schema 升级前回滚点 [data/备份/BKTC_Ledger_pre_schema_v10_to_v11_20261105_144214_992.db](data/备份/BKTC_Ledger_pre_schema_v10_to_v11_20261105_144214_992.db)，schema 10、revision 19。
- 业务数据修改前使用 SQLite backup API 建立一致性快照。真实数据库、备份、导出及客户交付文件仅保存在本机，发布时仅打包程序。

## 2026-11-09 目录清理

- 删除 1.15.2 两平台更新包，以及已被 1.15.4 替代的 Windows 1.15.3 ZIP 和 EXE。
- 删除两轮 2026-11-05 原生验收的合成数据库、启动配置、截图、JSON 断言、测试导出及一次性验收记录，并删除报价模板测试导出。
- 删除父目录 `qa_contract/` 排版校验文件、费用统计 inspect 日志和两份生成 manifest。
- 删除父目录旧 JSON/Excel 导入、Feishu/DingTalk 同步脚本及旧导入日志。这些脚本依赖早期数据源，已由当前 SQLite 应用工作流接替。
- 清理项目自身的 Python 缓存和 `.DS_Store`。
- 保留当前 CI 回归测试、开发环境、业务数据库、升级前备份，以及正式费用表、工程合同、报价单和业绩汇总。父目录两份交付生成脚本一并保留。

## 本轮验证

- 2026-11-09 完整 unittest 回归 194 项通过，三个前端脚本的 `node --check` 和 `git diff --check` 通过。
- 以清理前 SHA-256 基线复核，522 个保留文件内容一致，文档调整集中于工作区说明、协作说明、应用说明、交接和审计状态。
- 两份最新更新包的大小和 SHA-256 与交接记录一致，Windows ZIP 内的唯一 EXE 与保留的可执行文件一致。
- 当前文档中的本机链接均可解析，正式工程费用统计和工程合同分别保留 8 份。

## 目录索引

- [README.md](README.md) 提供应用使用方式、架构与验证命令。
- [UPDATES.md](UPDATES.md) 提供在线更新构建、签名、发布和恢复流程。
- [README_win.md](README_win.md) 提供 Windows 使用说明。
- `tests/` 为持续维护的 CI 回归测试源码。
- `output/`、`outputs/` 为本机正式报价单和汇总演示文稿。
- `releases/updates/`、`releases/builds/` 按平台保存上表中的最新程序包。
- `.venv/` 为本机开发环境。
