
# -*- coding: utf-8 -*-
"""
StockWidget
极简透明盯盘 Widget 浮窗, 按指定股票代码实时显示行情表格

Copyright © 2026 sbr0574

官方仓库地址 Official website:
https://github.com/sbr0574/StockWidget
https://gitee.com/sbr0574/StockWidget

邮箱 Email:
sbr0574@qq.com

本项目基于 Apache License 2.0 开源协议发布, 请遵守相关协议
Licensed under Apache License 2.0
"""

import sys

from stockwidget.platform import updater

if __name__ == "__main__":
    if sys.argv[1:2] == [updater.APPLY]:
        sys.exit(updater.run_helper(sys.argv[2:]))

    from PySide6.QtCore import QTimer
    from stockwidget.app import App

    args = sys.argv[1:]
    app = App(sys.argv)
    if args[:1] in ([updater.UPDATED], [updater.RESTORED]):
        QTimer.singleShot(0, lambda: updater.confirm_start(app, args))
    sys.exit(app.exec())
