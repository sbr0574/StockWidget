# -*- coding: utf-8 -*-

################################################################################
## Form generated from reading UI file 'history.ui'
##
## Created by: Qt User Interface Compiler version 6.9.3
##
## WARNING! All changes made in this file will be lost when recompiling UI file!
################################################################################

from PySide6.QtCore import (QCoreApplication, QDate, QDateTime, QLocale,
    QMetaObject, QObject, QPoint, QRect,
    QSize, QTime, QUrl, Qt)
from PySide6.QtGui import (QBrush, QColor, QConicalGradient, QCursor,
    QFont, QFontDatabase, QGradient, QIcon,
    QImage, QKeySequence, QLinearGradient, QPainter,
    QPalette, QPixmap, QRadialGradient, QTransform)
from PySide6.QtWidgets import (QApplication, QDialog, QHBoxLayout, QLabel,
    QLayout, QPushButton, QSizePolicy, QSpacerItem,
    QVBoxLayout, QWidget)

from stockwidget.ui.controls.history_chart import HistoryChart
from stockwidget.ui.controls.history_details import (HistoryQuoteHeader, MarketOverviewWidget, OrderBookWidget)
from stockwidget.ui.controls.settings_widgets import MaToggleButton

class Ui_HistoryDialog(object):
    def setupUi(self, HistoryDialog):
        if not HistoryDialog.objectName():
            HistoryDialog.setObjectName(u"HistoryDialog")
        HistoryDialog.resize(480, 340)
        self.chart_layout = QVBoxLayout(HistoryDialog)
        self.chart_layout.setSpacing(4)
        self.chart_layout.setObjectName(u"chart_layout")
        self.chart_layout.setSizeConstraint(QLayout.SizeConstraint.SetNoConstraint)
        self.chart_layout.setContentsMargins(8, 8, 8, 8)
        self.title_row = QWidget(HistoryDialog)
        self.title_row.setObjectName(u"title_row")
        self.title_layout = QHBoxLayout(self.title_row)
        self.title_layout.setSpacing(3)
        self.title_layout.setObjectName(u"title_layout")
        self.title_layout.setContentsMargins(0, 0, 0, 0)
        self.quote_navigation = QWidget(self.title_row)
        self.quote_navigation.setObjectName(u"quote_navigation")
        self.quote_navigation_layout = QHBoxLayout(self.quote_navigation)
        self.quote_navigation_layout.setSpacing(2)
        self.quote_navigation_layout.setObjectName(u"quote_navigation_layout")
        self.quote_navigation_layout.setContentsMargins(0, 0, 0, 0)
        self.btn_previous = QPushButton(self.quote_navigation)
        self.btn_previous.setObjectName(u"btn_previous")
        self.btn_previous.setAutoDefault(False)
        self.btn_previous.setMinimumSize(QSize(22, 26))
        self.btn_previous.setMaximumSize(QSize(22, 26))

        self.quote_navigation_layout.addWidget(self.btn_previous)

        self.btn_next = QPushButton(self.quote_navigation)
        self.btn_next.setObjectName(u"btn_next")
        self.btn_next.setAutoDefault(False)
        self.btn_next.setMinimumSize(QSize(22, 26))
        self.btn_next.setMaximumSize(QSize(22, 26))

        self.quote_navigation_layout.addWidget(self.btn_next)


        self.title_layout.addWidget(self.quote_navigation)

        self.title = QLabel(self.title_row)
        self.title.setObjectName(u"title")
        sizePolicy = QSizePolicy(QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Preferred)
        sizePolicy.setHorizontalStretch(1)
        sizePolicy.setVerticalStretch(0)
        sizePolicy.setHeightForWidth(self.title.sizePolicy().hasHeightForWidth())
        self.title.setSizePolicy(sizePolicy)

        self.title_layout.addWidget(self.title)

        self.volume_button = QPushButton(self.title_row)
        self.volume_button.setObjectName(u"volume_button")
        self.volume_button.setAutoDefault(False)
        self.volume_button.setMinimumSize(QSize(26, 26))
        self.volume_button.setMaximumSize(QSize(26, 26))
        self.volume_button.setCheckable(True)

        self.title_layout.addWidget(self.volume_button)

        self.order_book_button = QPushButton(self.title_row)
        self.order_book_button.setObjectName(u"order_book_button")
        self.order_book_button.setAutoDefault(False)
        self.order_book_button.setMinimumSize(QSize(26, 26))
        self.order_book_button.setMaximumSize(QSize(26, 26))
        self.order_book_button.setCheckable(True)

        self.title_layout.addWidget(self.order_book_button)

        self.details_button = QPushButton(self.title_row)
        self.details_button.setObjectName(u"details_button")
        self.details_button.setAutoDefault(False)
        self.details_button.setMinimumSize(QSize(26, 26))
        self.details_button.setMaximumSize(QSize(26, 26))
        self.details_button.setCheckable(True)

        self.title_layout.addWidget(self.details_button)

        self.overview_button = QPushButton(self.title_row)
        self.overview_button.setObjectName(u"overview_button")
        self.overview_button.setAutoDefault(False)
        self.overview_button.setMinimumSize(QSize(26, 26))
        self.overview_button.setMaximumSize(QSize(26, 26))
        self.overview_button.setCheckable(True)

        self.title_layout.addWidget(self.overview_button)

        self.pin_button = QPushButton(self.title_row)
        self.pin_button.setObjectName(u"pin_button")
        self.pin_button.setAutoDefault(False)
        self.pin_button.setMinimumSize(QSize(26, 26))
        self.pin_button.setMaximumSize(QSize(26, 26))
        self.pin_button.setCheckable(True)

        self.title_layout.addWidget(self.pin_button)

        self.close_button = QPushButton(self.title_row)
        self.close_button.setObjectName(u"close_button")
        self.close_button.setAutoDefault(False)
        self.close_button.setMinimumSize(QSize(26, 26))
        self.close_button.setMaximumSize(QSize(26, 26))
        self.close_button.setProperty(u"destructive", True)

        self.title_layout.addWidget(self.close_button)


        self.chart_layout.addWidget(self.title_row)

        self.quote_header = HistoryQuoteHeader(HistoryDialog)
        self.quote_header.setObjectName(u"quote_header")

        self.chart_layout.addWidget(self.quote_header)

        self.content_layout = QHBoxLayout()
        self.content_layout.setSpacing(6)
        self.content_layout.setObjectName(u"content_layout")
        self.left_layout = QVBoxLayout()
        self.left_layout.setSpacing(4)
        self.left_layout.setObjectName(u"left_layout")
        self.toolbar = QWidget(HistoryDialog)
        self.toolbar.setObjectName(u"toolbar")
        self.toolbar_layout = QHBoxLayout(self.toolbar)
        self.toolbar_layout.setSpacing(2)
        self.toolbar_layout.setObjectName(u"toolbar_layout")
        self.toolbar_layout.setContentsMargins(0, 0, 0, 0)
        self.btn_intraday = QPushButton(self.toolbar)
        self.btn_intraday.setObjectName(u"btn_intraday")
        self.btn_intraday.setCheckable(True)
        self.btn_intraday.setChecked(True)
        self.btn_intraday.setAutoDefault(False)
        self.btn_intraday.setMinimumSize(QSize(28, 24))
        self.btn_intraday.setMaximumSize(QSize(16777215, 24))

        self.toolbar_layout.addWidget(self.btn_intraday)

        self.btn_five_day = QPushButton(self.toolbar)
        self.btn_five_day.setObjectName(u"btn_five_day")
        self.btn_five_day.setCheckable(True)
        self.btn_five_day.setAutoDefault(False)
        self.btn_five_day.setMinimumSize(QSize(28, 24))
        self.btn_five_day.setMaximumSize(QSize(16777215, 24))

        self.toolbar_layout.addWidget(self.btn_five_day)

        self.btn_daily = QPushButton(self.toolbar)
        self.btn_daily.setObjectName(u"btn_daily")
        self.btn_daily.setCheckable(True)
        self.btn_daily.setAutoDefault(False)
        self.btn_daily.setMinimumSize(QSize(28, 24))
        self.btn_daily.setMaximumSize(QSize(16777215, 24))

        self.toolbar_layout.addWidget(self.btn_daily)

        self.btn_weekly = QPushButton(self.toolbar)
        self.btn_weekly.setObjectName(u"btn_weekly")
        self.btn_weekly.setCheckable(True)
        self.btn_weekly.setAutoDefault(False)
        self.btn_weekly.setMinimumSize(QSize(28, 24))
        self.btn_weekly.setMaximumSize(QSize(16777215, 24))

        self.toolbar_layout.addWidget(self.btn_weekly)

        self.btn_monthly = QPushButton(self.toolbar)
        self.btn_monthly.setObjectName(u"btn_monthly")
        self.btn_monthly.setCheckable(True)
        self.btn_monthly.setAutoDefault(False)
        self.btn_monthly.setMinimumSize(QSize(28, 24))
        self.btn_monthly.setMaximumSize(QSize(16777215, 24))

        self.toolbar_layout.addWidget(self.btn_monthly)

        self.toolbar_space = QSpacerItem(8, 0, QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Minimum)

        self.toolbar_layout.addItem(self.toolbar_space)

        self.navigation_button = QPushButton(self.toolbar)
        self.navigation_button.setObjectName(u"navigation_button")
        self.navigation_button.setCheckable(True)
        self.navigation_button.setAutoDefault(False)
        self.navigation_button.setMinimumSize(QSize(54, 24))
        self.navigation_button.setMaximumSize(QSize(16777215, 24))

        self.toolbar_layout.addWidget(self.navigation_button)


        self.left_layout.addWidget(self.toolbar)

        self.ma_row = QWidget(HistoryDialog)
        self.ma_row.setObjectName(u"ma_row")
        self.ma_layout = QHBoxLayout(self.ma_row)
        self.ma_layout.setSpacing(2)
        self.ma_layout.setObjectName(u"ma_layout")
        self.ma_layout.setContentsMargins(0, 0, 0, 0)
        self.cb_ma5 = MaToggleButton(self.ma_row)
        self.cb_ma5.setObjectName(u"cb_ma5")
        self.cb_ma5.setCheckable(True)
        self.cb_ma5.setAutoDefault(False)

        self.ma_layout.addWidget(self.cb_ma5)

        self.cb_ma10 = MaToggleButton(self.ma_row)
        self.cb_ma10.setObjectName(u"cb_ma10")
        self.cb_ma10.setCheckable(True)
        self.cb_ma10.setAutoDefault(False)

        self.ma_layout.addWidget(self.cb_ma10)

        self.cb_ma20 = MaToggleButton(self.ma_row)
        self.cb_ma20.setObjectName(u"cb_ma20")
        self.cb_ma20.setCheckable(True)
        self.cb_ma20.setAutoDefault(False)

        self.ma_layout.addWidget(self.cb_ma20)

        self.cb_ma30 = MaToggleButton(self.ma_row)
        self.cb_ma30.setObjectName(u"cb_ma30")
        self.cb_ma30.setCheckable(True)
        self.cb_ma30.setAutoDefault(False)

        self.ma_layout.addWidget(self.cb_ma30)

        self.cb_ma60 = MaToggleButton(self.ma_row)
        self.cb_ma60.setObjectName(u"cb_ma60")
        self.cb_ma60.setCheckable(True)
        self.cb_ma60.setAutoDefault(False)

        self.ma_layout.addWidget(self.cb_ma60)

        self.ma_space = QSpacerItem(0, 0, QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Minimum)

        self.ma_layout.addItem(self.ma_space)


        self.left_layout.addWidget(self.ma_row)

        self.chart = HistoryChart(HistoryDialog)
        self.chart.setObjectName(u"chart")
        self.chart.setMinimumSize(QSize(200, 100))

        self.left_layout.addWidget(self.chart)

        self.market_overview = MarketOverviewWidget(HistoryDialog)
        self.market_overview.setObjectName(u"market_overview")

        self.left_layout.addWidget(self.market_overview)

        self.chart_readout = QLabel(HistoryDialog)
        self.chart_readout.setObjectName(u"chart_readout")
        self.chart_readout.setWordWrap(False)
        self.chart_readout.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
        sizePolicy1 = QSizePolicy(QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Preferred)
        sizePolicy1.setHorizontalStretch(0)
        sizePolicy1.setVerticalStretch(0)
        sizePolicy1.setHeightForWidth(self.chart_readout.sizePolicy().hasHeightForWidth())
        self.chart_readout.setSizePolicy(sizePolicy1)

        self.left_layout.addWidget(self.chart_readout)

        self.left_layout.setStretch(2, 1)
        self.left_layout.setStretch(3, 1)

        self.content_layout.addLayout(self.left_layout)

        self.order_book = OrderBookWidget(HistoryDialog)
        self.order_book.setObjectName(u"order_book")

        self.content_layout.addWidget(self.order_book)

        self.content_layout.setStretch(0, 1)

        self.chart_layout.addLayout(self.content_layout)

        self.status = QLabel(HistoryDialog)
        self.status.setObjectName(u"status")
        sizePolicy2 = QSizePolicy(QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Fixed)
        sizePolicy2.setHorizontalStretch(0)
        sizePolicy2.setVerticalStretch(0)
        sizePolicy2.setHeightForWidth(self.status.sizePolicy().hasHeightForWidth())
        self.status.setSizePolicy(sizePolicy2)
        self.status.setProperty(u"settingDescription", True)
        self.status.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)

        self.chart_layout.addWidget(self.status)

        self.chart_layout.setStretch(2, 1)

        self.retranslateUi(HistoryDialog)

        QMetaObject.connectSlotsByName(HistoryDialog)
    # setupUi

    def retranslateUi(self, HistoryDialog):
        self.btn_previous.setText("")
#if QT_CONFIG(tooltip)
        self.btn_previous.setToolTip(QCoreApplication.translate("HistoryDialog", u"\u4e0a\u4e00\u53ea\u81ea\u9009", None))
#endif // QT_CONFIG(tooltip)
#if QT_CONFIG(accessibility)
        self.btn_previous.setAccessibleName(QCoreApplication.translate("HistoryDialog", u"\u4e0a\u4e00\u53ea\u81ea\u9009", None))
#endif // QT_CONFIG(accessibility)
        self.btn_next.setText("")
#if QT_CONFIG(tooltip)
        self.btn_next.setToolTip(QCoreApplication.translate("HistoryDialog", u"\u4e0b\u4e00\u53ea\u81ea\u9009", None))
#endif // QT_CONFIG(tooltip)
#if QT_CONFIG(accessibility)
        self.btn_next.setAccessibleName(QCoreApplication.translate("HistoryDialog", u"\u4e0b\u4e00\u53ea\u81ea\u9009", None))
#endif // QT_CONFIG(accessibility)
        self.volume_button.setText("")
#if QT_CONFIG(tooltip)
        self.volume_button.setToolTip(QCoreApplication.translate("HistoryDialog", u"\u6210\u4ea4\u91cf", None))
#endif // QT_CONFIG(tooltip)
#if QT_CONFIG(accessibility)
        self.volume_button.setAccessibleName(QCoreApplication.translate("HistoryDialog", u"\u6210\u4ea4\u91cf", None))
#endif // QT_CONFIG(accessibility)
        self.order_book_button.setText("")
#if QT_CONFIG(tooltip)
        self.order_book_button.setToolTip(QCoreApplication.translate("HistoryDialog", u"\u4e94\u6863", None))
#endif // QT_CONFIG(tooltip)
#if QT_CONFIG(accessibility)
        self.order_book_button.setAccessibleName(QCoreApplication.translate("HistoryDialog", u"\u4e94\u6863", None))
#endif // QT_CONFIG(accessibility)
        self.details_button.setText("")
#if QT_CONFIG(tooltip)
        self.details_button.setToolTip(QCoreApplication.translate("HistoryDialog", u"\u663e\u793a\u6570\u636e", None))
#endif // QT_CONFIG(tooltip)
#if QT_CONFIG(accessibility)
        self.details_button.setAccessibleName(QCoreApplication.translate("HistoryDialog", u"\u663e\u793a\u6570\u636e", None))
#endif // QT_CONFIG(accessibility)
        self.overview_button.setText("")
#if QT_CONFIG(tooltip)
        self.overview_button.setToolTip(QCoreApplication.translate("HistoryDialog", u"\u5927\u76d8\u603b\u89c8", None))
#endif // QT_CONFIG(tooltip)
#if QT_CONFIG(accessibility)
        self.overview_button.setAccessibleName(QCoreApplication.translate("HistoryDialog", u"\u5927\u76d8\u603b\u89c8", None))
#endif // QT_CONFIG(accessibility)
        self.pin_button.setText("")
#if QT_CONFIG(tooltip)
        self.pin_button.setToolTip(QCoreApplication.translate("HistoryDialog", u"\u56fa\u5b9a\u56fe\u8868", None))
#endif // QT_CONFIG(tooltip)
#if QT_CONFIG(accessibility)
        self.pin_button.setAccessibleName(QCoreApplication.translate("HistoryDialog", u"\u56fa\u5b9a\u56fe\u8868", None))
#endif // QT_CONFIG(accessibility)
        self.close_button.setText(QCoreApplication.translate("HistoryDialog", u"\u00d7", None))
#if QT_CONFIG(tooltip)
        self.close_button.setToolTip(QCoreApplication.translate("HistoryDialog", u"\u5173\u95ed\u56fe\u8868", None))
#endif // QT_CONFIG(tooltip)
#if QT_CONFIG(accessibility)
        self.close_button.setAccessibleName(QCoreApplication.translate("HistoryDialog", u"\u5173\u95ed\u56fe\u8868", None))
#endif // QT_CONFIG(accessibility)
        self.btn_intraday.setText(QCoreApplication.translate("HistoryDialog", u"\u5206\u65f6", None))
        self.btn_five_day.setText(QCoreApplication.translate("HistoryDialog", u"5\u65e5", None))
        self.btn_daily.setText(QCoreApplication.translate("HistoryDialog", u"\u65e5K", None))
        self.btn_weekly.setText(QCoreApplication.translate("HistoryDialog", u"\u5468K", None))
        self.btn_monthly.setText(QCoreApplication.translate("HistoryDialog", u"\u6708K", None))
        self.navigation_button.setText(QCoreApplication.translate("HistoryDialog", u"\u62d6\u52a8\u7f29\u653e", None))
#if QT_CONFIG(tooltip)
        self.navigation_button.setToolTip(QCoreApplication.translate("HistoryDialog", u"\u5f00\u542f\u540e\uff0c\u5728 K \u7ebf\u56fe\u4e0a\u5de6\u53f3\u62d6\u52a8\uff0c\u6eda\u8f6e\u7f29\u653e\uff0c\u53cc\u51fb\u56de\u5230\u6700\u65b0 30 \u6839\u3002\u5173\u95ed\u540e\u62d6\u52a8\u56fe\u8868\u53ef\u79fb\u52a8\u6d6e\u7a97\u3002", None))
#endif // QT_CONFIG(tooltip)
#if QT_CONFIG(accessibility)
        self.navigation_button.setAccessibleName(QCoreApplication.translate("HistoryDialog", u"K \u7ebf\u62d6\u52a8\u7f29\u653e", None))
#endif // QT_CONFIG(accessibility)
        self.cb_ma5.setText(QCoreApplication.translate("HistoryDialog", u"MA5", None))
        self.cb_ma10.setText(QCoreApplication.translate("HistoryDialog", u"MA10", None))
        self.cb_ma20.setText(QCoreApplication.translate("HistoryDialog", u"MA20", None))
        self.cb_ma30.setText(QCoreApplication.translate("HistoryDialog", u"MA30", None))
        self.cb_ma60.setText(QCoreApplication.translate("HistoryDialog", u"MA60", None))
        self.chart_readout.setText(QCoreApplication.translate("HistoryDialog", u"\u4ef7\u683c \u2014 (\u2014)  \u5747 \u2014  \u91cf \u2014", None))
        pass
    # retranslateUi
