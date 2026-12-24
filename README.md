# 聚水潭物流轨迹批量查询工具

批量查询聚水潭 ERP（erp321.com）订单出库单物流轨迹的桌面工具，适用于 Windows x64。

## 项目简介

电商/仓储人员在聚水潭 ERP 里核对订单物流时，经常需要逐个点开「出库单」查看物流轨迹，效率很低。本工具帮你**批量输入出仓单号，自动逐个查询物流轨迹**，快速筛选出「有轨迹 / 无轨迹」的订单，并可一键复制单号或导出 CSV。

## 快速开始

从 [GitHub Releases](https://github.com/JaylonChun10/jst-QueryTheLogisticsTrajectory/releases/latest) 下载 lookexpress-windows-x64.exe，放在可写的本地文件夹中运行。首次使用请按引导设置 Cookie。详见 [使用说明](docs/使用说明.md)。

## 在线更新

启动后自动检查更新，也可点击左下角「检查更新」。更新源固定为 JaylonChun10/jst-QueryTheLogisticsTrajectory。

程序读取 GitHub 标为 Latest 的正式版，按三段数字比较。确认下载后校验大小和 SHA-256。请先导出结果，再确认重启。升级保留同目录的数据文件，旧程序保存在 `.exe.bak`。如果进程启动后异常，请关闭程序，将新版移到别处，再把备份改回原名。请使用可写的本地 NTFS 目录。源码模式只打开发布页。

### 发布新版

保持仓库公开并启用 Actions，推送新的正式版标签（如 `v1.0.2`）。工作流会从标签和仓库名生成版本信息，运行测试，打包并发布 `lookexpress-windows-x64.exe`。请按递增顺序发布。已有旧版没有更新入口，需手动换成支持更新的 EXE 一次。

本地验证和构建（Windows，Python 3.11 x64，在项目根目录执行）

```powershell
python -m pip install pywin32 requests openpyxl xlrd "pyinstaller>=6.9,<7"
python -m unittest discover -s tests -v
python -m PyInstaller --noconfirm src/聚水潭物流轨迹查询.spec
```

产物位于 `dist/聚水潭物流轨迹查询.exe`。从 v1.0.3 起，遇到 GitHub API 限流时会改读同一仓库 Latest 附件中的 `update.json`，仍会校验仓库、版本、大小及摘要。日常安装请使用 Releases 的最新版。

## 核心功能

- 批量输入出仓单号（逗号/空格/换行分隔，或从 Excel/txt 文件导入）
- 自动查询物流轨迹，结果显示「有 / 无 / 失败」
- 一键复制出仓单号 / 快递单号（可筛选项）
- 导出 CSV
- 无轨迹订单自动用表格里的快递单号填充
- 抗风控：Session 复用、随机并发（1~4 条/秒）、连续失败自动暂停

## 安全与合规提示

- 本工具仅用于查询**本人 / 本公司账号**的订单数据。
- 请遵守 erp321 服务条款与 robots.txt，勿用于超量高频抓取。
- 不要将 `cookies.dpapi`（登录凭据）提交到代码仓库；本仓库已通过 `.gitignore` 排除。
- 查询频率默认保守（1~4 条/秒），如需提速请自行承担被封风险。

## 许可证

本项目仅供学习与内部使用。

## 企业与登录设置

从使用者提供的 Cookie 读取 u_co_id，同时用于企业和货主参数。只适用于两者相同的场景。缺失或冲突时请切换至正确企业后重新设置。程序会在首次读取旧版 cookies.json 时加密并验证，成功后删除旧文件。加密文件仅供原 Windows 用户使用，仍需妥善保管。
