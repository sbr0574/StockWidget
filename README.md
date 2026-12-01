<p align="center">
  <img src="resources/icons/StockWidget.png" width="100" alt="MyProject Logo">
</p>

<h1 align="center">StockWidget</h1>

<div align="center">

简洁的桌面行情显示工具，用置顶浮窗查看自选行情

支持**A股、港股、美股**的股票、基金、指数和上期所期货

兼容 **Windows、macOS 和 Linux**

<img width="303" height="140" alt="image" src="https://github.com/user-attachments/assets/e6fa4447-68a5-4dd6-a124-9e14bc8c8f4b" />

</div><br>

<div align="center">

[![Release](https://img.shields.io/badge/下载-Releases-blue?style=flat-square&logo=github)](https://github.com/sbr0574/StockWidget/releases) [![Downloads](https://img.shields.io/github/downloads/sbr0574/StockWidget/total?label=下载量&style=flat-square)](https://github.com/sbr0574/StockWidget/releases) [![Version](https://img.shields.io/github/v/tag/sbr0574/StockWidget?sort=semver&label=版本&style=flat-square)](https://github.com/sbr0574/StockWidget/tags) [![Stars](https://img.shields.io/github/stars/sbr0574/StockWidget?style=flat-square&label=Star)](https://github.com/sbr0574/StockWidget) ![License](https://img.shields.io/badge/License-Apache--2.0-lightgrey?style=flat-square)

[![Windows](https://img.shields.io/badge/Windows-supported-0078D4?style=flat-square&logo=windows&logoColor=white)](https://github.com/sbr0574/StockWidget/releases) [![macOS](https://img.shields.io/badge/macOS-supported-000000?style=flat-square&logo=apple&logoColor=white)](https://github.com/sbr0574/StockWidget/releases) [![Linux](https://img.shields.io/badge/Linux-supported-FCC624?style=flat-square&logo=linux&logoColor=black)](https://github.com/sbr0574/StockWidget/releases)

</div>

作者：[sbr0574](https://github.com/sbr0574)。官方仓库：[GitHub](https://github.com/sbr0574/StockWidget) · [Gitee 镜像](https://gitee.com/sbr0574/StockWidget)。如果这个工具对你有帮助，欢迎在 GitHub 仓库右上角点一个 **Star ⭐**，支持后续维护。

## 功能

### 自选与行情指标

自选列表支持添加 ***A 股***（沪深京）、***港股***、***美股*** 的个股、基金和指数，以及上期所**期货**。可按类别、地区**筛选添加**；支持**代码**、**名称**、**拼音**、**缩写**搜索，可用空格分隔多个**关键词**。

- 自选列表支持**双击空白快速添加**，**双击已有条目编辑**，**拖动调整顺序**；可选择在浮窗中显示的条目。

    <img width="469" height="349" alt="image" src="https://github.com/user-attachments/assets/54c3a42a-8496-475d-8ccf-3762e254f6cf" />

- 浮窗可选显示指标：**名称、现价、涨跌、涨幅、浮盈、一档数量、委比、成交量、成交额、均值、量比、迷你图**。在“数据 → 指标显示”添加、移除或排序。

    <img width="330" height="141" alt="image" src="https://github.com/user-attachments/assets/41207091-8124-4f2f-8794-9c17ce1b0102" />

- 现价触及当日最高或最低时显示 `↑` / `↓`。

- 单击表头**排序**，按“降序 → 升序 → 不排序”循环，右键菜单也可排序。

在“数据 → 指标设置”中可设置：

- **名称**字数可选择显示字数，可选是否显示代码、市场。

- **均值**为当日均值或 MA5 / 10 / 20 / 30 / 60；

- **迷你图**为日 K 线、走势或幅值图。走势图为五分钟粒度当日分时；幅值图用横线表示当日最低至最高涨幅，小圆点表示当前涨幅，多股同列。

    <img width="327" height="117" alt="image" src="https://github.com/user-attachments/assets/71a17194-8008-4245-a15a-1c0d8a71b994" />

### 行情图表

单击浮窗中的个股，可打开行情图表，展示 **当日分时** / **5日分时** / **30日K线**，可选**成交量**、**均线**、**五档盘口**数据显示。

- 图表颜色与主浮窗一致。开启同步时，主浮窗的背景和整体不透明度同时写入图表设置。关闭同步后，图表从当前数值开始独立调整。

    <img width="300" height="300" alt="image" src="https://github.com/user-attachments/assets/b3ad942d-d682-4b08-9ded-7ee17a59456c" />

- 在图表浮窗的非按钮区域拖动可移动图表，拖动边缘可调整大小，双击可同时隐藏图表和主浮窗；
- 点击左上角名称左侧的**左右按钮**，可按自选列表顺序循环切换个股；
- 点击右上角的**显示数据**按钮，可在图表上方展示基础行情数据：左侧显示现价、涨跌与涨幅，同高度右侧按固定列宽显示基础指标（最小宽度为 3 行 2 列：成交量、成交额、总市值 / 市盈TTM、换手、量比；窗口加宽后仅扩大左右间距，空间足够时在最左列自动增显高、低、开）；点击右侧数据列可进一步展开或收起涵盖市盈率、市净率、内外盘、市值与股本等的扩展数据面板（共 20 项指标），展开时根据窗口空间局部覆盖图表区域且不改变窗口尺寸；
- 点击右上角的**固定按钮**可切换固定状态。未固定时，点击图表外部或按 Esc 可关闭图表（扩展数据展开时按 Esc 优先收起扩展数据），每次在默认相邻位置打开，主浮窗隐藏后恢复时不自动重新打开图表。固定后，图表在这些操作后继续显示，关闭或隐藏再打开时会恢复上次关闭时的位置（超出屏幕时自动回拉至屏幕内）；若图表处于开启且固定状态时通过双击浮窗、快捷键、右键菜单或托盘隐藏程序，恢复显示主浮窗时会一并恢复图表浮窗显示。关闭再打开时沿用上次的固定状态；
- 可使用全局快捷键直接打开图表浮窗，并恢复上次关闭前查看的个股（若未查看过或该标的已移除则显示首条已勾选自选）；单击主浮窗或任务栏中的个股则直接打开对应个股；
- 点击图表浮窗的**大盘总览**按钮可查看主要指数、成交额和涨跌分布，再点一次返回个股图表。也可用快捷键直接打开总览。若已有图表，返回时沿用当前个股和周期。若原本没有打开图表，则按自选列表顺序显示第一条已勾选的证券。没有勾选项时显示空图表。
- 图表浮窗获得焦点时支持**窗口内快捷键**（默认全部开启，可在“设置 → 快捷键 → 图表浮窗快捷键”逐项开关或自定义），对应切换自选、切换分时/5日/日K 与右上角按钮功能；
- 右键点击图表浮窗，可关闭当前图表、切换固定状态、大盘总览、显示数据、成交量、五档/涨跌分布、均线，选择不透明度、打开设置或隐藏所有行情浮窗。

### 浮窗外观与操作

浮窗用于展示自选股行情指标，支持全区域**拖动**、**双击隐藏**、**鼠标穿透**。

- 支持**自定义颜色、不透明度、字体、字号和行距**。强调色可跟随系统或单独设置，涨跌色可随时调整。

    <img width="336" height="264" alt="image" src="https://github.com/user-attachments/assets/941f157d-d9a7-4696-b4ed-f423ae9c9a2c" />

- 默认**置顶**显示；

- 右键打开**快捷菜单**，可将整体不透明度快速设为 20%、40%、60%、80% 或 100%。

- 支持**双栏**显示，支持**浮窗高度限制**和**翻页**；

    <img width="341" height="123" alt="image" src="https://github.com/user-attachments/assets/e3e3adc0-6ee3-4ded-aa69-2cce16e42b4b" />

- 托盘菜单中的**显示浮窗位置**会在当前显示位置高亮行情，并暂时将其不透明度设为 100%。再次选择该项，或按下高亮的行情窗口，即可结束定位。行情隐藏时，该项不可用。
- Windows 支持单击任务栏托盘图标显示 / 隐藏浮窗，也可在设置中隐藏托盘图标。

- Windows 支持将浮窗固定在任务栏，可单独设置外观和显示指标等。

    <img width="172" height="74" alt="image" src="https://github.com/user-attachments/assets/7cdc5c21-0f44-4035-a712-2df3aadb97fb" />

在“设置 → 快捷键”中可逐项启用或修改**全局快捷键**。首次使用时，只有显示 / 隐藏行情默认开启。支持组合键，Windows 和 Linux X11 也支持单独使用 F1–F12。

| 默认快捷键 | 操作 |
| --- | --- |
| `Ctrl+Alt+F` | 显示 / 隐藏行情组件 |
| `Ctrl+Alt+C` | 开启 / 关闭鼠标穿透 |
| `Ctrl+Alt+U` | 开启 / 关闭统一颜色 |
| `Ctrl+Alt+[` | 当前显示的行情翻到上一页 |
| `Ctrl+Alt+]` | 当前显示的行情翻到下一页 |
| `Ctrl+Alt+T` | 启用 / 关闭任务栏行情模式（Windows） |
| `Ctrl+Alt+K` | 打开图表浮窗（恢复上次关闭前的个股） |
| `Ctrl+Alt+P` | 固定 / 取消固定当前图表浮窗 |
| `Ctrl+Alt+X` | 关闭当前图表浮窗 |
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

缓存目录用于储存软件配置、代码列表和图表缓存。默认位置：

- Windows : `%APPDATA%\StockWidget`，无权限时自动回退到程序所在文件夹；

- macOS : `~/Library/Application Support/StockWidget`；

- Linux : `~/StockWidget`。

目录位置可在“设置 - 常规页”中更改。

### 翻页与分栏

浮窗**可限制每栏行数**，超出限制后，可选不翻页、手动翻页或自动翻页（间隔 **1–60 秒**）。

开启**分栏**后，当前页按顺序分为**左右两栏**。

### Windows 任务栏显示

在“设置 → 任务栏”开启“任务栏行情模式”。

- 默认显示在浮窗所在屏幕**任务栏右侧空白处**。可沿任务栏左右拖动行情，也可拖到另一屏幕的任务栏。松手保存屏幕和位置，按 Esc 撤销拖动。

- 限制最多显示 **4 行**，支持翻页、分栏；指标、翻页和分栏可分别同步浮窗，或独立设置；

- 任务栏文字大小、颜色与不透明度独立设置。可从右键菜单快捷调整任务栏不透明度，也可开启**自动文字颜色**跟随系统深浅模式。

- 单开时可将行情拖出任务栏。浮窗拖入时只在垂直方向吸附，横向随鼠标移动。

- 开启“**允许浮窗与任务栏同时显示**”后，任务栏行情在拖动过程中保持停靠，浮窗可独立拖动。

- 可隐藏托盘图标，随后通过行情右键菜单或快捷键操作程序。

### 自动隐藏与贴边收起

支持每天最多三个**定时隐藏**时间，也可在全部行情超过 30 秒未更新时，延迟 5 秒后**自动隐藏**。

“常规 → 窗口行为 → 保持在屏幕内”会将越界浮窗调整回屏幕内。“贴边收起”可在屏幕四边将浮窗缩为窄条，鼠标移入展开，移出收起；下侧收起会避开任务栏或 Dock。

Windows 需先开启“保持在屏幕内”。Linux - Wayland 下无法可靠手动定位，贴边收起不可用。

## 下载与使用

前往 [Releases 下载](https://github.com/sbr0574/StockWidget/releases)，选择适合系统的发布包。请使用官方仓库发布的文件。

| 平台与处理器 | 系统版本要求 | ZIP 发布包 |
| --- | --- | --- |
| Windows，Intel / AMD 64位 | Windows 10 1809及以上，或 Windows 11 | `StockWidget-Windows-x64.zip` |
| Windows，ARM64 | Windows 11 ARM64 | `StockWidget-Windows-arm64.zip` |
| macOS，Intel | macOS 13 Ventura及以上 | `StockWidget-macOS-x64.zip` |
| macOS，Apple Silicon（M系列） | macOS 13 Ventura及以上 | `StockWidget-macOS-arm64.zip` |
| Linux，Intel / AMD 64位 | Ubuntu 22.04及以上，或提供 glibc 2.35及以上的同类发行版 | `StockWidget-Linux-x64.zip` |
| Linux，ARM64 | Ubuntu 24.04及以上，或提供 glibc 2.39及以上的同类发行版 | `StockWidget-Linux-arm64.zip` |

`x64`（也写作 `x86_64`、`amd64`）与 `arm64`（也写作 `aarch64`）是两种不同的 64 位处理器架构，请同时匹配操作系统和处理器类型。

- Windows：解压后运行 `StockWidget.exe`，或在桌面和开始菜单创建快捷链接启动。
- macOS：解压后将 `StockWidget.app` 拷贝到“应用程序”并运行。
- Linux：解压后在该文件夹的终端运行 `./StockWidget`；两种架构同时提供同名的 `.deb`、`.rpm` 安装包，例如 `StockWidget-Linux-x64.deb`、`StockWidget-Linux-arm64.deb`。安装包会检查对应的 glibc 最低版本。

**若设备未在上表中支持，可尝试下载源码使用**，需要 python 3.12 以上版本：

先安装所需依赖：`pip install -r requirements.txt`

然后编译资源文件：`pyside6-rcc resources/resources.qrc -o resources/resources_rc.py`

最后直接运行 `python main.py` 或打包使用 `python package.py`

### 第一次打开的安全提示

**Windows**：首次运行可能出现“Windows 已保护你的电脑”，这是 SmartScreen 对尚未建立信誉的下载程序的提示。确认文件来自上方官方 Releases 且你信任该程序后，点击“更多信息”→“仍要运行”。如果没有“仍要运行”，可能受 Smart App Control 或组织策略限制，请按系统提示处理；不要为此关闭整个系统的安全保护。可参阅 [Microsoft 的 SmartScreen 说明](https://learn.microsoft.com/en-us/windows/apps/package-and-deploy/smartscreen-reputation)。

**macOS**：如果提示“无法验证开发者”或“Apple 无法检查 App 是否包含恶意软件”，先尝试打开一次，再进入“系统设置”→“隐私与安全性”，向下找到 StockWidget 的拦截提示，点击“仍要打开”，按提示确认。旧版 macOS 对应“系统偏好设置”→“安全性与隐私”。这只为该 App 添加例外，后续可正常双击打开。具体步骤见 [Apple 的打开 App 说明](https://support.apple.com/zh-cn/102445)。若提示 App 已损坏或将损坏电脑，先从官方 Releases 重新下载，仍有问题时提交反馈并附上系统版本和提示内容。

### 开始使用

1. 从托盘菜单打开“设置”，在“自选列表”中添加并勾选需要显示的标的。
2. 在“数据”中选择显示指标，拖动调整顺序；在“外观”中调整颜色、字体和透明度。
3. 按住浮窗任意区域拖动，双击隐藏；通过托盘菜单或已启用的快捷键恢复。
4. 自选较多时，开启行数限制、翻页或分栏。Windows 用户还可在“任务栏”中启用任务栏显示。

## 常见问题

**Windows下任务栏遮挡浮窗**

在“常规 → 窗口行为”中开启强制置顶，或打开任务栏行情模式开关，将行情显示固定在任务栏上。

**隐藏或开启鼠标穿透后如何操作？**

通过托盘菜单或已启用的快捷键恢复显示、关闭穿透。关闭托盘图标显示和快捷键时，不建议使用鼠标穿透

**为什么部分设置没有显示或无法使用？**

Linux X11 支持全局快捷键和鼠标穿透，而 Wayland 下这些功能及窗口不透明度不可用。以当前界面的选项和提示为准。

**行情无法刷新怎么办？**

查看浮窗错误提示，检查网络或已有代理设置。新浪支持的市场范围及实时、历史数据可用情况可能不同。反馈问题时请附上系统、程序版本、标的代码和错误提示。

## 数据说明

基本行情与图表来自 **新浪财经**，沪深北个股内外盘统计来自 **腾讯**，可能存在延迟、缺失或暂时不可用，仅供参考。程序只展示行情，不接入证券账户，不执行交易。使用第三方数据源时请遵守其使用条款。

## 许可与署名

本项目基于 **Apache License 2.0** 发布，完整文本见 [LICENSE](LICENSE)，署名信息见 [NOTICE](NOTICE)。再分发时必须保留许可、版权与署名信息，注明原作者 **sbr0574** 和[原始仓库](https://github.com/sbr0574/StockWidget)。
