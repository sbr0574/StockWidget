<p align="center">
  <img src="resources/icons/StockWidget.png" width="80" alt="StockWidget">
</p>

<h1 align="center">StockWidget</h1>

<p align="center">适用于 Windows、macOS 和 Linux 的桌面行情工具</p>

<div align="center">

[![下载](https://img.shields.io/badge/下载-Releases-blue?style=flat-square&logo=github)](https://github.com/sbr0574/StockWidget/releases) [![版本](https://img.shields.io/github/v/tag/sbr0574/StockWidget?sort=semver&label=版本&style=flat-square)](https://github.com/sbr0574/StockWidget/tags) [![Star](https://img.shields.io/github/stars/sbr0574/StockWidget?label=Star&style=flat-square)](https://github.com/sbr0574/StockWidget) [![许可](https://img.shields.io/badge/License-Apache--2.0-lightgrey?style=flat-square)](LICENSE)

</div>

<p align="center">
  <img src="docs/images/macos-quotes.png" width="464" alt="macOS 行情浮窗，显示六个指数的现价、涨跌、涨幅、成交额和分时走势">
</p>

## 主要功能

- **自选行情**　支持 A 股、B 股、港股、美股、基金、指数、上期所期货和 26 个汇率品种，可按代码、名称或拼音搜索。
- **桌面显示**　可自定义浮窗指标、迷你图、布局和配色，支持置顶、翻页、贴边收起和鼠标穿透。也可在 Windows 任务栏或 macOS 菜单栏显示行情。
- **行情图表**　查看分时、5 日、日 K、周 K 和月 K，搭配均线、成交量和五档盘口。大盘总览展示主要指数、市场成交额和涨跌分布。
- **持仓统计**　手动填写数量和成本，按原币汇总市值和盈亏，也可按最新汇率折算成人民币，查看跨币种持仓占比。

<p align="center">
  <img src="docs/images/macos-weekly.png" width="400" alt="macOS 深色周 K 图，显示均线和成交量">
  <img src="docs/images/macos-overview.png" width="400" alt="macOS 浅色大盘总览，显示主要指数、全市场成交额和涨跌分布">
  <br>
  <sub>以上为 macOS 实机截图，行情均为模拟数据。</sub>
</p>

## 下载与使用

从 [GitHub Releases](https://github.com/sbr0574/StockWidget/releases) 下载与系统和处理器匹配的文件。Intel 和 AMD 的 64 位处理器选 `x64`，Apple 芯片等 ARM 设备选 `arm64`。

| 平台 | 系统要求 | 使用方式 |
| --- | --- | --- |
| Windows | x64 支持 Windows 10 1809 及以上，ARM64 需要 Windows 11 | 完整解压便携版 ZIP 至独立、可写的文件夹，运行 `StockWidget.exe` |
| macOS | macOS 13 Ventura 及以上 | 打开 DMG，将 StockWidget 拖入“应用程序”后启动 |
| Linux | x64 需要 glibc 2.35 及以上，ARM64 需要 glibc 2.39 及以上 | 安装 DEB 或 RPM，或解压 ZIP 后运行 `./StockWidget` |

首次启动会打开**自选列表**，搜索并勾选要显示的标的即可。单击行情打开图表，在 K 线图内左右拖动可回看历史，用滚轮缩放，点击右上角的重置按钮恢复默认范围。

双击行情浮窗，或双击图表浮窗中按钮以外的区域，可**隐藏所有浮窗**。通过托盘或菜单栏恢复显示，也可使用默认快捷键 `Ctrl+Alt+F`，macOS 上为 `⌘+⌥+F`。

### 更新与常见问题

- **程序更新**　Windows 和 macOS 发行包支持自动更新。首次从 2.2 升级需手动安装，接收预发布版请在“设置 → 关于”选择开发版。Windows 请保留 `StockWidget.files.json`。Linux 和源码用户请手动更新。
- **首次打开被系统拦截**　请先核实下载来源，再参阅 [Windows 说明](https://learn.microsoft.com/en-us/windows/apps/package-and-deploy/smartscreen-reputation) 或 [macOS 说明](https://support.apple.com/zh-cn/102445)。文件校验失败时请勿安装。
- **行情无法刷新**　检查网络和代理设置，恢复后可右键选择“重试行情”。图表右下角的黄色感叹号可查看失败原因。
- **部分功能不可用**　不同平台支持的功能有所区别。Linux Wayland 下暂不支持全局快捷键、鼠标穿透、贴边收起和窗口不透明度调节。

## 本地数据

配置、自选和行情缓存共用一个数据目录，可在“设置 → 常规”中更改。程序会保留原文件，重启后切换至新目录。

| Windows | macOS | Linux |
| --- | --- | --- |
| `%APPDATA%\StockWidget` | `~/Library/Application Support/StockWidget` | `~/StockWidget` |

“清理缓存”会删除图表缓存和错误日志，保留设置与自选。批量清空持仓、自选或全部设置前，程序会将配置备份为 `stock_widget_config.json.before-clear`。备份可能包含持仓信息，反馈问题时请勿公开上传。

<details>
<summary>从源码运行</summary>

使用 Python 3.12 或更高版本，推荐 3.13。在项目根目录创建并激活虚拟环境后运行以下命令。

```sh
python -m pip install -r requirements.txt
pyside6-rcc resources/resources.qrc -o resources/resources_rc.py
python main.py
```

如需本地打包，运行 `python package.py`，产物位于 `dist/`。

</details>

## 数据来源与许可

行情、图表和汇率来自新浪财经，沪深北个股内外盘数据来自腾讯。数据可能延迟或缺失，仅供参考。外币盈亏按最新汇率折算，不含汇兑损益。StockWidget 只展示行情，不接入证券账户或执行交易。

作者 [sbr0574](https://github.com/sbr0574) · [GitHub 仓库](https://github.com/sbr0574/StockWidget) · [Gitee 镜像](https://gitee.com/sbr0574/StockWidget) · [问题反馈](https://github.com/sbr0574/StockWidget/issues)

本项目采用 [Apache License 2.0](LICENSE)。再分发时请保留版权、许可和 [署名信息](NOTICE)，注明原作者和原始仓库。
