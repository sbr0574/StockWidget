<p align="center">
  <img src="resources/icons/StockWidget.png" width="100" alt="StockWidget">
</p>

<h1 align="center">StockWidget</h1>

<div align="center">

简洁的桌面行情显示工具，用置顶浮窗查看自选行情

支持**A股、港股、美股**的股票、基金、指数和上期所期货

兼容 **Windows、macOS 和 Linux**

<img width="303" height="140" alt="image" src="https://github.com/user-attachments/assets/e6fa4447-68a5-4dd6-a124-9e14bc8c8f4b" />

</div><br>

<div align="center">

[![Release](https://img.shields.io/badge/下载-Releases-blue?style=flat-square&logo=github)](https://github.com/sbr0574/StockWidget/releases) [![Version](https://img.shields.io/github/v/tag/sbr0574/StockWidget?sort=semver&label=版本&style=flat-square)](https://github.com/sbr0574/StockWidget/tags) [![Stars](https://img.shields.io/github/stars/sbr0574/StockWidget?style=flat-square&label=Star)](https://github.com/sbr0574/StockWidget) ![License](https://img.shields.io/badge/License-Apache--2.0-lightgrey?style=flat-square)

[![Windows](https://img.shields.io/badge/Windows-supported-0078D4?style=flat-square&logo=windows&logoColor=white)](https://github.com/sbr0574/StockWidget/releases) [![macOS](https://img.shields.io/badge/macOS-supported-000000?style=flat-square&logo=apple&logoColor=white)](https://github.com/sbr0574/StockWidget/releases) [![Linux](https://img.shields.io/badge/Linux-supported-FCC624?style=flat-square&logo=linux&logoColor=black)](https://github.com/sbr0574/StockWidget/releases)

</div>

作者：[sbr0574](https://github.com/sbr0574)。官方仓库：[GitHub](https://github.com/sbr0574/StockWidget) · [Gitee 镜像](https://gitee.com/sbr0574/StockWidget)。如果这个工具对你有帮助，欢迎在 GitHub 仓库右上角点一个 **Star ⭐**，支持后续维护。

## 功能

启动时如果当前数据目录没有配置文件，程序会自动打开 **设置 → 自选列表**，可直接搜索并添加行情。已有配置的用户仍按原设置启动。

### 自选与行情指标

自选列表支持添加 ***A 股***（沪深京）、***港股***、***美股*** 的个股、基金和指数，以及上期所**期货**。可按类别、地区**筛选添加**；支持**代码**、**名称**、**拼音**、**缩写**搜索，可用空格分隔多个**关键词**。

- 自选列表支持**双击空白快速添加**，**双击已有条目编辑**，**拖动调整顺序**；可选择在浮窗中显示的条目。

    <img width="469" height="349" alt="image" src="https://github.com/user-attachments/assets/54c3a42a-8496-475d-8ccf-3762e254f6cf" />

持仓按证券交易币种分组。[沪市 B 股](https://english.sse.com.cn/start/trading/mechanism/)使用美元并显示三位小数，[深市 B 股](https://investor.szse.cn/knowledge/t20200408_575791.html)使用港币。港股按[港交所证券代号分配方案](https://www.hkex.com.hk/-/media/HKEX-Market/Products/Securities/Stock-Code-Allocation-Plan/scap_c.pdf)区分港币、人民币和美元柜台。

- 浮窗可选显示指标：**名称、现价、涨跌、涨幅、浮盈、一档数量、委比、成交量、成交额、均值、量比、迷你图**。在“数据与显示 → 指标显示”中添加、移除或排序；Windows / macOS 可开关**浮窗与任务栏 / 菜单栏共用指标排布**（默认关闭），下方左右分为**浮窗**和**任务栏 / 菜单栏**指标池，三端均支持**双行**（双行开启时左侧显示 `"1"` / `"2"` 标记），主浮窗切换指标排列方向为“纵向”时改为**双列**（所有指标居中，双行对齐支持左/中/右、双列对齐支持顶部/居中/底部，且始终可编辑）。

    <img width="330" height="141" alt="image" src="https://github.com/user-attachments/assets/41207091-8124-4f2f-8794-9c17ce1b0102" />

- 现价触及当日最高或最低时显示 `↑` / `↓`。

- 单击表头**排序**，按“降序 → 升序 → 不排序”循环，右键菜单也可排序。

在“数据与显示 → 指标设置”中可设置：

- **名称**字数可选择显示字数，可选是否显示代码、市场。

- **均值**为当日均值或 MA5 / 10 / 20 / 30 / 60；

- **迷你图**为日 K 线、走势或幅值图。走势图为五分钟粒度当日分时；幅值图用横线表示当日最低至最高涨幅，小圆点表示当前涨幅，多股同列。

    <img width="327" height="117" alt="image" src="https://github.com/user-attachments/assets/71a17194-8008-4245-a15a-1c0d8a71b994" />

### 行情图表

单击浮窗中的个股，可打开行情图表，展示 **当日分时** / **5日分时** / **30日K线**，可选**成交量**、**均线**、**五档盘口**、**扩展数据**、**大盘总览**数据显示。

- 图表背景颜色与主浮窗一致。不透明度可以独立调整，Windows 和 macOS 支持模糊背景；

    <img width="319" height="236" alt="image" src="https://github.com/user-attachments/assets/1f6054e0-5e90-40bd-818e-6cf9c0cded19" />

- 在图表浮窗的非按钮区域拖动可移动图表，拖动边缘可调整大小；

- **显示数据**按钮：可在图表上方展示基础行情数据，点击基础数据可进一步展开扩展数据面板；

- **固定**按钮：可切换固定状态。固定后点击图表外部或按 Esc 不会关闭图表，关闭或隐藏再打开时会恢复上次关闭时的位置；

- **大盘总览**按钮：可查看主要指数情况，打开成交量显示沪深北总成交量较昨日变化，打开涨跌分布（五档按钮）显示全市场涨跌家数分布。

    <img width="314" height="221" alt="image" src="https://github.com/user-attachments/assets/3998abb3-1681-4e6c-84b2-cc0ad40e313d" />



### 浮窗外观与操作

浮窗用于展示自选股行情指标，支持全区域**拖动**、**双击隐藏**、**鼠标穿透**。

- 支持**自定义颜色、不透明度、字体、字号和行距**。强调色可跟随系统或单独设置，涨跌色可随时调整。

    <img width="491" height="331" alt="image" src="https://github.com/user-attachments/assets/2910ae74-d9da-412e-ae02-e9f7774db9b3" />


- 默认**置顶**显示；

- 右键打开**不透明度**子菜单，可选择 20%、40%、60%、80% 或 100%，也可在支持的系统上选择**背景模糊**。macOS 26 及以上还可选择**液态玻璃**。图表浮窗可选**同步主浮窗**，跟随主浮窗的背景样式和不透明度。

- 主浮窗支持**纵向 / 横向 / 矩阵**排列与**双行 / 双列**显示，并在“数据与显示 → 布局与翻页”中统一控制**行间距**、**列间距**（同步作用于主浮窗与 macOS 菜单栏）、**显示分隔线**（正交单行表格绘制网格线，其余模式绘制个股分隔线，三端同步）以及三端翻页方式；

    <img width="341" height="123" alt="image" src="https://github.com/user-attachments/assets/e3e3adc0-6ee3-4ded-aa69-2cce16e42b4b" />

- 托盘菜单中的**显示浮窗位置**会在当前显示位置高亮行情，并暂时将其不透明度设为 100%。再次选择该项，或按下高亮的行情窗口，即可结束定位。行情隐藏时，该项不可用。

- 默认图标为**经典**；在“设置 → 外观 → 图标”中可切换**经典**、**聚焦**、**玻璃**的浅色或深色图标，也可选择自定义图片。macOS 菜单栏按系列使用单色图标，随系统外观自动变色。
- Windows 支持单击任务栏托盘图标显示 / 隐藏浮窗；Windows 与 macOS 均可在“设置 → 常规 → 程序”中隐藏托盘 / 菜单栏程序图标。开机启动与 macOS 的**始终显示程序坞图标**（默认关闭，开启后点击程序坞图标切换显示或隐藏行情）均位于“设置 → 常规 → 程序”中。

- Windows 可在任务栏显示行情，macOS 可在菜单栏显示行情。在“设置 → 数据与显示 → 布局与翻页”中开启对应模式，或右键点击任务栏或菜单栏中的行情，选择**同时显示浮窗**。两种模式均可自定义字号和颜色，Windows 任务栏还可调节不透明度。

    <img width="172" height="74" alt="image" src="https://github.com/user-attachments/assets/7cdc5c21-0f44-4035-a712-2df3aadb97fb" />

在“设置 → 快捷键”中可逐项启用或修改**全局快捷键**。首次使用时，只有显示 / 隐藏行情默认开启。支持组合键，Windows 和 Linux X11 也支持单独使用 F1–F12。

| 默认快捷键 | 操作 |
| --- | --- |
| `Ctrl+Alt+F` | 显示 / 隐藏行情组件 |
| `Ctrl+Alt+C` | 开启 / 关闭鼠标穿透 |
| `Ctrl+Alt+U` | 开启 / 关闭统一颜色 |
| `Ctrl+Alt+[` | 当前显示的行情翻到上一页 |
| `Ctrl+Alt+]` | 当前显示的行情翻到下一页 |
| `Ctrl+Alt+T` | 启用 / 关闭任务栏 / 菜单栏行情模式（Windows / macOS） |
| `Ctrl+Alt+X` | 打开 / 关闭图表浮窗（关闭时恢复上次关闭前的个股） |
| `Ctrl+Alt+P` | 固定 / 取消固定当前图表浮窗 |
| `Ctrl+Alt+M` | 打开大盘总览 |
| `Ctrl+Alt+S` | 打开设置窗口 |

在“设置 → 快捷键 → 图表浮窗快捷键”中可逐项启用或修改**图表浮窗窗口内快捷键**（仅在图表浮窗获焦时生效，支持单键或组合键，默认全部开启，跨平台可用）：

| 默认快捷键 | 操作 |
| --- | --- |
| `Left` / `Right` | 切换上一只 / 下一只自选 |
| `1` / `2` / `3` | 切换分时 / 5日 / 日K（兼容小键盘数字键） |
| `V` | 开关成交量 |
| `B` | 开关五档 / 涨跌分布 |
| `D` | 开关显示数据 |
| `M` | 开关大盘总览 |
| `P` | 固定 / 取消固定图表浮窗 |
| `X` | 关闭图表浮窗 |

### 数据目录与缓存

配置和行情缓存默认保存在同一目录，各平台的默认位置如下。

- Windows : `%APPDATA%\StockWidget`，无权限时自动回退到程序所在文件夹；

- macOS : `~/Library/Application Support/StockWidget`；

- Linux : `~/StockWidget`。

在“设置 → 常规 → 数据与缓存目录”中可分别选择配置和行情缓存的保存位置。配置目录保存自选、设置、图标、日志和更新包，行情缓存目录下的 `data` 和 `cache` 分别保存代码列表和图表历史。点击“跟随配置”可恢复合并存放。更改目录时保留原件，并在目标目录备份已有的应用数据，重启后生效。

**清理缓存**按钮右侧显示图表缓存和错误日志的总大小。点击按钮可一并清除这些内容，保留设置、自选、代码列表和已下载的更新包。在“设置 → 关于 → 证券数据”中可查看各类别代码数量、更新时间与合计。

各平台只在本机数据目录的 `logs` 文件夹内记录错误，不记录日常操作。`stockwidget.log` 保存错误时间、类型、代码位置和网络故障原因，不写入原始请求地址、凭据或异常原文。`crash.log` 可能包含崩溃时的调用栈，反馈前请检查并遮盖个人路径等敏感信息。

### 布局与翻页

设置页顺序为：**自选列表、数据与显示、外观、常规、快捷键、关于**。在“设置 → 数据与显示 → 布局与翻页”中，主浮窗支持以下排列方式：

- **排列方式**：可选**纵向**、**横向**或**矩阵**。单行/单列模式下可开关**限制浮窗显示数量**（1–20 只，开关与数量同行），未开启时显示全部自选。
- **矩阵排列**：可设置**矩阵行数**与**矩阵列数**（1–20），并选择**排列顺序**（**行优先**或**列优先**，排序时同样生效）。
- **指标排列方向与表头**：可选指标**横向**或**纵向**排列（纵向时所有指标居中）；双行/双列模式下**横向**为上下双行、**纵向**为左右双列；表头仅在正交单行表格模式（纵向排列+横向指标或横向排列+纵向指标）且未开启双行/双列时可用。
- **双行 / 双列对齐**：支持双行**左对齐 / 居中 / 右对齐**或双列**顶部对齐 / 居中 / 底部对齐**（同时作用于 macOS 菜单栏双行显示，始终可编辑）。
- **间距、数量与翻页**：在同一“布局与翻页”组中可调整**行间距**、**列间距**（作用于主浮窗列宽与 macOS 菜单栏间距）、Windows **任务栏行数限制**、macOS **菜单栏显示数量**、三端同步的**显示分隔线**，以及三端展开式**不翻页 / 手动翻页 / 自动翻页**与共用**自动翻页间隔**滑块（**1–60 秒**）。

### Windows 任务栏显示

在“设置 → 数据与显示 → 布局与翻页”中开启**在任务栏中显示行情**（默认关闭），或保持**拖动浮窗至任务栏启用任务栏行情**（默认开启）并直接将浮窗拖入任务栏。

- 默认显示在浮窗所在屏幕**任务栏右侧空白处**。可沿任务栏左右拖动行情，也可拖到另一屏幕的任务栏。松手保存屏幕和位置，按 Esc 撤销拖动。

- 在“数据与显示 → 布局与翻页”中可设置**任务栏行数限制**（单行最多 **4 行**，双行最多 **2 行**）和翻页方式，在“外观 → 文字 / 背景”中可设置文字大小、跑道形“自动”/自定义文字颜色与不透明度；也可从右键菜单快捷调整不透明度。

- 指标排布（含单/双行）在“数据与显示 → 指标显示”中配置，均可选择共用浮窗排布或独立设置。

- 关闭**拖动浮窗至任务栏启用任务栏行情**后，拖动浮窗不会自动切换到任务栏，但在单开时仍可将任务栏行情拖回桌面。

- 右键点击任务栏行情，勾选**同时显示浮窗**即可独立拖动浮窗，任务栏行情保持停靠。取消勾选可隐藏主浮窗，选择**关闭任务栏行情**可恢复为仅显示浮窗。

- 可在“常规 → 程序”中隐藏托盘图标，随后通过行情右键菜单或快捷键操作程序。

### macOS 菜单栏显示

通过浮窗右键菜单、程序菜单或在“设置 → 数据与显示 → 布局与翻页”中开启**在菜单栏中显示行情**后，程序图标和最多 4 只股票会紧凑排列在同一个菜单栏项内。点击图标打开程序菜单，左键点击个股在其下方查看、切换或关闭图表，右键或按住 Control 点击个股打开行情菜单。开启翻页时可选择“上一页 / 下一页”，手动翻页且多于 1 页时还可点击行情两侧的细线箭头翻页。隐藏程序图标后仍可操作个股。

- 在行情右键菜单中勾选**同时显示浮窗**可同时查看两处行情。选择**关闭菜单栏行情**后，浮窗会回到原有位置。
- 可在“常规 → 程序”中开启**始终显示程序坞图标**（默认关闭），常驻后点击程序坞图标可切换显示或隐藏行情。
- 可在“数据与显示 → 布局与翻页”中自定义**菜单栏显示数量**、**列间距**、翻页方式与统一的**显示分隔线**开关，在“外观 → 文字”中设置字号和自动或自定义文字颜色。菜单栏行情始终以 100% 不透明度显示。

### 自动隐藏与贴边收起

支持每天最多三个**定时隐藏**时间，也可在全部行情超过 30 秒未更新时，延迟 5 秒后**自动隐藏**。

“常规 → 窗口行为 → 保持在屏幕内”会将越界浮窗调整回屏幕内。“贴边收起”可在屏幕四边将浮窗缩为窄条，鼠标移入展开，移出收起；下侧收起会避开任务栏或 Dock。

Windows 需先开启“保持在屏幕内”。Linux - Wayland 下无法可靠手动定位，贴边收起不可用。

## 下载与使用

前往 [Releases 下载](https://github.com/sbr0574/StockWidget/releases)，选择适合系统的发布包。请使用官方仓库发布的文件。

| 平台与处理器 | 系统版本要求 | 发布包 |
| --- | --- | --- |
| Windows，Intel / AMD 64位 | Windows 10 1809及以上，或 Windows 11 | `StockWidget-Windows-x64-Setup.exe` 或 `StockWidget-Windows-x64.zip` |
| Windows，ARM64 | Windows 11 ARM64 | `StockWidget-Windows-arm64-Setup.exe` 或 `StockWidget-Windows-arm64.zip` |
| macOS，Intel | macOS 13 Ventura及以上 | `StockWidget-macOS-x64.dmg` |
| macOS，Apple Silicon（M系列） | macOS 13 Ventura及以上 | `StockWidget-macOS-arm64.dmg` |
| Linux，Intel / AMD 64位 | Ubuntu 22.04及以上，或提供 glibc 2.35及以上的同类发行版 | `StockWidget-Linux-x64.zip` |
| Linux，ARM64 | Ubuntu 24.04及以上，或提供 glibc 2.39及以上的同类发行版 | `StockWidget-Linux-arm64.zip` |

`x64`（也写作 `x86_64`、`amd64`）与 `arm64`（也写作 `aarch64`）是两种不同的 64 位处理器架构，请同时匹配操作系统和处理器类型。

- Windows 安装版通过 `Setup.exe` 为当前用户安装。选择可写的安装目录，再指定配置与行情缓存目录，缓存位置留空时跟随配置。已有数据需迁移时请在程序设置内更改路径。可从开始菜单启动，卸载后保留配置和缓存。
- Windows ZIP 版解压后运行 `StockWidget.exe`。两种版本均通过 ZIP 更新程序文件。
- macOS：双击挂载 `.dmg` 镜像，在弹出窗口中将 `StockWidget.app` 拖入 `Applications`（应用程序）文件夹完成安装，随后从“应用程序”或启动台运行。
- Linux：解压后在该文件夹的终端运行 `./StockWidget`；两种架构同时提供同名的 `.deb`、`.rpm` 安装包，例如 `StockWidget-Linux-x64.deb`、`StockWidget-Linux-arm64.deb`。安装包会检查对应的 glibc 最低版本。

**若设备未在上表中支持，可尝试下载源码使用**，需要 python 3.12 以上版本：

先安装所需依赖：`pip install -r requirements.txt`

然后编译资源文件：`pyside6-rcc resources/resources.qrc -o resources/resources_rc.py`

最后直接运行 `python main.py` 或打包使用 `python package.py`（macOS 下同时在 `dist/` 生成 `StockWidget.app` 与 `StockWidget.dmg`）

在 Windows 上生成目录版后，安装 NSIS 3 并将 `makensis` 加入 PATH。执行 `python .github/scripts/package-windows.py --arch x64` 生成安装包，ARM64 构建使用 `--arch arm64`。

### 程序更新

在 **设置 → 关于 → 更新** 中选择检查范围。默认的 **稳定版** 只检查正式发布的版本，**开发版** 还会检查预发布版本。切换范围不会自动降级。程序启动时及运行期间每 24 小时检查一次，也可以点 **检查更新**。

Windows 和 macOS 发行包支持 **自动下载更新** 和 **自动安装更新**，默认均开启（后者需先开启前者）。发现新版本后会在后台下载并校验，运行期间不会自动安装；更新包就绪后，可在设置页点击 **立即更新** 或在菜单栏 / 任务栏 / 浮窗 / 托盘右键菜单点击 **安装更新** 重启安装，也可在下次启动时自动安装。更新组内同时提供 **手动下载** 按钮，当前版本与证券数据均以绿 / 黄 / 红实心圆点标识最新、待更新与检查失败状态。下载优先使用 GitHub，连接失败或最近 10 秒平均速度低于 50 KB/s 时自动尝试 Gitee。切到镜像后，下载进度可能从头开始。

- Windows 请将整个 ZIP 解压到独立、可写的文件夹，并保留 `StockWidget.files.json`。macOS 请先把 `StockWidget.app` 拖到应用程序文件夹，再打开程序。
- 启动时自动安装已下载的更新，浮窗会显示“安装更新中，请等待程序重启...”。程序会自行重启，无需再次打开。
- 首次从旧版升级到支持自动更新的版本，需要手动安装一次。Linux 和源码运行环境继续使用手动更新。
- 如遇系统权限限制，可点击更新组内的 **手动下载** 进入官方发行页。若签名或文件校验失败，请勿安装该文件，稍后重试或向项目反馈。

### 第一次打开的安全提示

**Windows**：首次运行可能出现“Windows 已保护你的电脑”，这是 SmartScreen 对尚未建立信誉的下载程序的提示。确认文件来自上方官方 Releases 且你信任该程序后，点击“更多信息”→“仍要运行”。如果没有“仍要运行”，可能受 Smart App Control 或组织策略限制，请按系统提示处理；不要为此关闭整个系统的安全保护。可参阅 [Microsoft 的 SmartScreen 说明](https://learn.microsoft.com/en-us/windows/apps/package-and-deploy/smartscreen-reputation)。

**macOS**：如果提示“无法验证开发者”或“Apple 无法检查 App 是否包含恶意软件”，先尝试打开一次，再进入“系统设置”→“隐私与安全性”，向下找到 StockWidget 的拦截提示，点击“仍要打开”，按提示确认。旧版 macOS 对应“系统偏好设置”→“安全性与隐私”。这只为该 App 添加例外，后续可正常双击打开。具体步骤见 [Apple 的打开 App 说明](https://support.apple.com/zh-cn/102445)。若提示 App 已损坏或将损坏电脑，先从官方 Releases 重新下载，仍有问题时提交反馈并附上系统版本和提示内容。

### 开始使用

1. 从托盘菜单打开“设置”，在“自选列表”中添加并勾选需要显示的标的。
2. 在“数据与显示”中选择显示指标、排列方式与间距；在“外观”中调整颜色、字体和透明度。
3. 按住浮窗任意区域拖动，双击隐藏；通过托盘菜单或已启用的快捷键恢复。
4. 自选较多时，可在“数据与显示 → 布局与翻页”中调整为横向/矩阵排列、限制显示数量或配置翻页。Windows / macOS 用户还可在“数据与显示 → 行情数据”中启用任务栏或菜单栏显示。

## 常见问题

**Windows下任务栏遮挡浮窗**

在“常规 → 窗口行为”中开启**增强置顶效果**，或在“数据与显示 → 行情数据”中开启**在任务栏中显示行情**，将行情固定在任务栏上。

**隐藏或开启鼠标穿透后如何操作？**

通过托盘菜单或已启用的快捷键恢复显示、关闭穿透。关闭托盘图标显示和快捷键时，不建议使用鼠标穿透。

**为什么部分设置没有显示或无法使用？**

Linux X11 支持全局快捷键和鼠标穿透，而 Wayland 下这些功能及窗口不透明度不可用。以当前界面的选项和提示为准。

**行情无法刷新怎么办？**

查看浮窗错误提示，检查网络或已有代理设置。新浪支持的市场范围及实时、历史数据可用情况可能不同。反馈问题时请附上系统、程序版本、标的代码和错误提示。

## 数据说明

基本行情与图表来自 **新浪财经**，沪深北个股内外盘统计来自 **腾讯**，可能存在延迟、缺失或暂时不可用，仅供参考。程序只展示行情，不接入证券账户，不执行交易。使用第三方数据源时请遵守其使用条款。

## 许可与署名

本项目基于 **Apache License 2.0** 发布，完整文本见 [LICENSE](LICENSE)，署名信息见 [NOTICE](NOTICE)。再分发时必须保留许可、版权与署名信息，注明原作者 **sbr0574** 和[原始仓库](https://github.com/sbr0574/StockWidget)。
