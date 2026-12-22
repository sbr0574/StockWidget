# -*- coding: utf-8 -*-

################################################################################
## Form generated from reading UI file 'metric_pool.ui'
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
from PySide6.QtWidgets import (QApplication, QFrame, QHBoxLayout, QLabel,
    QListView, QListWidgetItem, QSizePolicy, QSpacerItem,
    QVBoxLayout, QWidget)

from stockwidget.ui.controls.metrics import (MetricCatalogWidget, MetricListWidget)
from stockwidget.ui.controls.settings_widgets import ToggleSwitch

class Ui_MetricPool(object):
    def setupUi(self, metric_pool):
        if not metric_pool.objectName():
            metric_pool.setObjectName(u"metric_pool")
        metric_pool.resize(480, 260)
        self.metricPoolLayout = QVBoxLayout(metric_pool)
        self.metricPoolLayout.setSpacing(5)
        self.metricPoolLayout.setObjectName(u"metricPoolLayout")
        self.metricPoolLayout.setContentsMargins(0, 0, 0, 0)
        self.available_label = QLabel(metric_pool)
        self.available_label.setObjectName(u"available_label")
        self.available_label.setMinimumSize(QSize(0, 28))
        self.available_label.setMaximumSize(QSize(16777215, 28))
        self.available_label.setProperty(u"settingTitle", True)

        self.metricPoolLayout.addWidget(self.available_label)

        self.available_description = QLabel(metric_pool)
        self.available_description.setObjectName(u"available_description")
        self.available_description.setWordWrap(True)
        self.available_description.setProperty(u"settingDescription", True)
        self.available_description.setAlignment(Qt.AlignmentFlag.AlignLeft|Qt.AlignmentFlag.AlignTop)

        self.metricPoolLayout.addWidget(self.available_description)

        self.metric_available_pool = MetricCatalogWidget(metric_pool)
        self.metric_available_pool.setObjectName(u"metric_available_pool")
        self.metric_available_pool.setFlow(QListView.Flow.LeftToRight)
        self.metric_available_pool.setWrapping(True)
        self.metric_available_pool.setSpacing(2)
        self.metric_available_pool.setMinimumSize(QSize(0, 56))
        self.metric_available_pool.setMaximumSize(QSize(16777215, 56))

        self.metricPoolLayout.addWidget(self.metric_available_pool)

        self.displayedPanelsLayout = QHBoxLayout()
        self.displayedPanelsLayout.setSpacing(10)
        self.displayedPanelsLayout.setObjectName(u"displayedPanelsLayout")
        self.displayedPanelsLayout.setContentsMargins(0, 4, 0, 0)
        self.metric_left_panel = QWidget(metric_pool)
        self.metric_left_panel.setObjectName(u"metric_left_panel")
        sizePolicy = QSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Preferred)
        sizePolicy.setHorizontalStretch(1)
        sizePolicy.setVerticalStretch(0)
        sizePolicy.setHeightForWidth(self.metric_left_panel.sizePolicy().hasHeightForWidth())
        self.metric_left_panel.setSizePolicy(sizePolicy)
        self.metricLeftPanelLayout = QVBoxLayout(self.metric_left_panel)
        self.metricLeftPanelLayout.setSpacing(5)
        self.metricLeftPanelLayout.setObjectName(u"metricLeftPanelLayout")
        self.metricLeftPanelLayout.setContentsMargins(0, 0, 0, 0)
        self.displayedHeaderLayout = QHBoxLayout()
        self.displayedHeaderLayout.setSpacing(6)
        self.displayedHeaderLayout.setObjectName(u"displayedHeaderLayout")
        self.displayed_label = QLabel(self.metric_left_panel)
        self.displayed_label.setObjectName(u"displayed_label")
        self.displayed_label.setMinimumSize(QSize(0, 28))
        self.displayed_label.setMaximumSize(QSize(16777215, 28))
        self.displayed_label.setProperty(u"settingTitle", True)

        self.displayedHeaderLayout.addWidget(self.displayed_label)

        self.displayedHeaderSpacer = QSpacerItem(8, 20, QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Minimum)

        self.displayedHeaderLayout.addItem(self.displayedHeaderSpacer)

        self.float_two_line_label = QLabel(self.metric_left_panel)
        self.float_two_line_label.setObjectName(u"float_two_line_label")
        self.float_two_line_label.setProperty(u"settingDescription", True)

        self.displayedHeaderLayout.addWidget(self.float_two_line_label)

        self.float_two_line_switch = ToggleSwitch(self.metric_left_panel)
        self.float_two_line_switch.setObjectName(u"float_two_line_switch")
        self.float_two_line_switch.setMinimumSize(QSize(44, 26))
        self.float_two_line_switch.setMaximumSize(QSize(44, 26))

        self.displayedHeaderLayout.addWidget(self.float_two_line_switch)


        self.metricLeftPanelLayout.addLayout(self.displayedHeaderLayout)

        self.displayed_description = QLabel(self.metric_left_panel)
        self.displayed_description.setObjectName(u"displayed_description")
        self.displayed_description.setWordWrap(True)
        self.displayed_description.setProperty(u"settingDescription", True)
        self.displayed_description.setAlignment(Qt.AlignmentFlag.AlignLeft|Qt.AlignmentFlag.AlignTop)

        self.metricLeftPanelLayout.addWidget(self.displayed_description)

        self.metric_displayed_container = QFrame(self.metric_left_panel)
        self.metric_displayed_container.setObjectName(u"metric_displayed_container")
        self.metric_displayed_container.setFrameShape(QFrame.Shape.NoFrame)
        self.metricDisplayedContainerLayout = QVBoxLayout(self.metric_displayed_container)
        self.metricDisplayedContainerLayout.setSpacing(0)
        self.metricDisplayedContainerLayout.setObjectName(u"metricDisplayedContainerLayout")
        self.metricDisplayedContainerLayout.setContentsMargins(0, 0, 0, 0)
        self.metric_displayed_pool = MetricListWidget(self.metric_displayed_container)
        self.metric_displayed_pool.setObjectName(u"metric_displayed_pool")
        self.metric_displayed_pool.setMinimumSize(QSize(0, 56))
        self.metric_displayed_pool.setMaximumSize(QSize(16777215, 56))
        self.metric_displayed_pool.setFlow(QListView.Flow.LeftToRight)
        self.metric_displayed_pool.setWrapping(True)
        self.metric_displayed_pool.setSpacing(2)

        self.metricDisplayedContainerLayout.addWidget(self.metric_displayed_pool)

        self.metric_rows_divider = QFrame(self.metric_displayed_container)
        self.metric_rows_divider.setObjectName(u"metric_rows_divider")
        self.metric_rows_divider.setMinimumSize(QSize(0, 1))
        self.metric_rows_divider.setMaximumSize(QSize(16777215, 1))
        self.metric_rows_divider.setFrameShape(QFrame.Shape.HLine)

        self.metricDisplayedContainerLayout.addWidget(self.metric_rows_divider)

        self.metric_displayed_bottom_pool = MetricListWidget(self.metric_displayed_container)
        self.metric_displayed_bottom_pool.setObjectName(u"metric_displayed_bottom_pool")
        self.metric_displayed_bottom_pool.setMinimumSize(QSize(0, 34))
        self.metric_displayed_bottom_pool.setMaximumSize(QSize(16777215, 34))
        self.metric_displayed_bottom_pool.setFlow(QListView.Flow.LeftToRight)
        self.metric_displayed_bottom_pool.setWrapping(True)
        self.metric_displayed_bottom_pool.setSpacing(2)

        self.metricDisplayedContainerLayout.addWidget(self.metric_displayed_bottom_pool)


        self.metricLeftPanelLayout.addWidget(self.metric_displayed_container)


        self.displayedPanelsLayout.addWidget(self.metric_left_panel)

        self.metric_right_panel = QWidget(metric_pool)
        self.metric_right_panel.setObjectName(u"metric_right_panel")
        sizePolicy.setHeightForWidth(self.metric_right_panel.sizePolicy().hasHeightForWidth())
        self.metric_right_panel.setSizePolicy(sizePolicy)
        self.metricRightPanelLayout = QVBoxLayout(self.metric_right_panel)
        self.metricRightPanelLayout.setSpacing(5)
        self.metricRightPanelLayout.setObjectName(u"metricRightPanelLayout")
        self.metricRightPanelLayout.setContentsMargins(0, 0, 0, 0)
        self.barDisplayedHeaderLayout = QHBoxLayout()
        self.barDisplayedHeaderLayout.setSpacing(6)
        self.barDisplayedHeaderLayout.setObjectName(u"barDisplayedHeaderLayout")
        self.bar_displayed_label = QLabel(self.metric_right_panel)
        self.bar_displayed_label.setObjectName(u"bar_displayed_label")
        self.bar_displayed_label.setMinimumSize(QSize(0, 28))
        self.bar_displayed_label.setMaximumSize(QSize(16777215, 28))
        self.bar_displayed_label.setProperty(u"settingTitle", True)

        self.barDisplayedHeaderLayout.addWidget(self.bar_displayed_label)

        self.barDisplayedHeaderSpacer = QSpacerItem(8, 20, QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Minimum)

        self.barDisplayedHeaderLayout.addItem(self.barDisplayedHeaderSpacer)

        self.bar_two_line_label = QLabel(self.metric_right_panel)
        self.bar_two_line_label.setObjectName(u"bar_two_line_label")
        self.bar_two_line_label.setProperty(u"settingDescription", True)

        self.barDisplayedHeaderLayout.addWidget(self.bar_two_line_label)

        self.bar_two_line_switch = ToggleSwitch(self.metric_right_panel)
        self.bar_two_line_switch.setObjectName(u"bar_two_line_switch")
        self.bar_two_line_switch.setMinimumSize(QSize(44, 26))
        self.bar_two_line_switch.setMaximumSize(QSize(44, 26))

        self.barDisplayedHeaderLayout.addWidget(self.bar_two_line_switch)


        self.metricRightPanelLayout.addLayout(self.barDisplayedHeaderLayout)

        self.bar_displayed_description = QLabel(self.metric_right_panel)
        self.bar_displayed_description.setObjectName(u"bar_displayed_description")
        self.bar_displayed_description.setWordWrap(True)
        self.bar_displayed_description.setProperty(u"settingDescription", True)
        self.bar_displayed_description.setAlignment(Qt.AlignmentFlag.AlignLeft|Qt.AlignmentFlag.AlignTop)

        self.metricRightPanelLayout.addWidget(self.bar_displayed_description)

        self.metric_bar_displayed_container = QFrame(self.metric_right_panel)
        self.metric_bar_displayed_container.setObjectName(u"metric_bar_displayed_container")
        self.metric_bar_displayed_container.setFrameShape(QFrame.Shape.NoFrame)
        self.metricBarDisplayedContainerLayout = QVBoxLayout(self.metric_bar_displayed_container)
        self.metricBarDisplayedContainerLayout.setSpacing(0)
        self.metricBarDisplayedContainerLayout.setObjectName(u"metricBarDisplayedContainerLayout")
        self.metricBarDisplayedContainerLayout.setContentsMargins(0, 0, 0, 0)
        self.metric_bar_displayed_pool = MetricListWidget(self.metric_bar_displayed_container)
        self.metric_bar_displayed_pool.setObjectName(u"metric_bar_displayed_pool")
        self.metric_bar_displayed_pool.setMinimumSize(QSize(0, 56))
        self.metric_bar_displayed_pool.setMaximumSize(QSize(16777215, 56))
        self.metric_bar_displayed_pool.setFlow(QListView.Flow.LeftToRight)
        self.metric_bar_displayed_pool.setWrapping(True)
        self.metric_bar_displayed_pool.setSpacing(2)

        self.metricBarDisplayedContainerLayout.addWidget(self.metric_bar_displayed_pool)

        self.metric_bar_rows_divider = QFrame(self.metric_bar_displayed_container)
        self.metric_bar_rows_divider.setObjectName(u"metric_bar_rows_divider")
        self.metric_bar_rows_divider.setMinimumSize(QSize(0, 1))
        self.metric_bar_rows_divider.setMaximumSize(QSize(16777215, 1))
        self.metric_bar_rows_divider.setFrameShape(QFrame.Shape.HLine)

        self.metricBarDisplayedContainerLayout.addWidget(self.metric_bar_rows_divider)

        self.metric_bar_displayed_bottom_pool = MetricListWidget(self.metric_bar_displayed_container)
        self.metric_bar_displayed_bottom_pool.setObjectName(u"metric_bar_displayed_bottom_pool")
        self.metric_bar_displayed_bottom_pool.setMinimumSize(QSize(0, 34))
        self.metric_bar_displayed_bottom_pool.setMaximumSize(QSize(16777215, 34))
        self.metric_bar_displayed_bottom_pool.setFlow(QListView.Flow.LeftToRight)
        self.metric_bar_displayed_bottom_pool.setWrapping(True)
        self.metric_bar_displayed_bottom_pool.setSpacing(2)

        self.metricBarDisplayedContainerLayout.addWidget(self.metric_bar_displayed_bottom_pool)


        self.metricRightPanelLayout.addWidget(self.metric_bar_displayed_container)


        self.displayedPanelsLayout.addWidget(self.metric_right_panel)


        self.metricPoolLayout.addLayout(self.displayedPanelsLayout)


        self.retranslateUi(metric_pool)

        QMetaObject.connectSlotsByName(metric_pool)
    # setupUi

    def retranslateUi(self, metric_pool):
        self.available_label.setText(QCoreApplication.translate("MetricPool", u"\u53ef\u7528\u6307\u6807", None))
        self.available_description.setText(QCoreApplication.translate("MetricPool", u"\u53cc\u51fb\u6216\u62d6\u52a8\u6307\u6807\u5757\u81f3\u4e0b\u65b9\u5df2\u663e\u793a\u6307\u6807\u6c60\uff0c\u7070\u8272\u4e3a\u5df2\u6dfb\u52a0\u3002", None))
        self.metric_available_pool.setProperty(u"emptyText", QCoreApplication.translate("MetricPool", u"\u5df2\u5168\u90e8\u663e\u793a", None))
        self.displayed_label.setText(QCoreApplication.translate("MetricPool", u"\u5df2\u663e\u793a\u6307\u6807", None))
        self.float_two_line_label.setText(QCoreApplication.translate("MetricPool", u"\u53cc\u884c\u663e\u793a", None))
        self.float_two_line_switch.setText(QCoreApplication.translate("MetricPool", u"\u53cc\u884c\u663e\u793a", None))
#if QT_CONFIG(accessibility)
        self.float_two_line_switch.setAccessibleName(QCoreApplication.translate("MetricPool", u"\u53cc\u884c\u663e\u793a", None))
#endif // QT_CONFIG(accessibility)
#if QT_CONFIG(accessibility)
        self.float_two_line_switch.setAccessibleDescription(QCoreApplication.translate("MetricPool", u"\u5f00\u542f\u540e\u6309\u4e0a\u4e0b\u4e24\u884c\u663e\u793a\u6307\u6807\uff0c\u53ef\u5c06\u6307\u6807\u62d6\u52a8\u5230\u4efb\u610f\u884c\u3002", None))
#endif // QT_CONFIG(accessibility)
        self.displayed_description.setText(QCoreApplication.translate("MetricPool", u"\u62d6\u52a8\u6307\u6807\u5757\u6392\u5e8f\uff0c\u53cc\u51fb\u6216\u62d6\u56de\u4e0a\u65b9\u4ee5\u53d6\u6d88\u663e\u793a\u3002", None))
        self.metric_displayed_pool.setProperty(u"emptyText", QCoreApplication.translate("MetricPool", u"\u62d6\u5165\u8981\u663e\u793a\u7684\u6307\u6807", None))
        self.metric_displayed_bottom_pool.setProperty(u"emptyText", QCoreApplication.translate("MetricPool", u"\u7b2c\u4e8c\u884c\uff08\u62d6\u5165\u6307\u6807\uff09", None))
        self.bar_displayed_label.setText(QCoreApplication.translate("MetricPool", u"\u4efb\u52a1\u680f\u663e\u793a\u6307\u6807", None))
        self.bar_two_line_label.setText(QCoreApplication.translate("MetricPool", u"\u53cc\u884c\u663e\u793a", None))
        self.bar_two_line_switch.setText(QCoreApplication.translate("MetricPool", u"\u53cc\u884c\u663e\u793a", None))
#if QT_CONFIG(accessibility)
        self.bar_two_line_switch.setAccessibleName(QCoreApplication.translate("MetricPool", u"\u7cfb\u7edf\u680f\u53cc\u884c\u663e\u793a", None))
#endif // QT_CONFIG(accessibility)
#if QT_CONFIG(accessibility)
        self.bar_two_line_switch.setAccessibleDescription(QCoreApplication.translate("MetricPool", u"\u5f00\u542f\u540e\u7cfb\u7edf\u680f\u6309\u4e0a\u4e0b\u4e24\u884c\u663e\u793a\u6307\u6807\uff0c\u53ef\u5c06\u6307\u6807\u62d6\u52a8\u5230\u4efb\u610f\u884c\u3002", None))
#endif // QT_CONFIG(accessibility)
        self.bar_displayed_description.setText(QCoreApplication.translate("MetricPool", u"\u62d6\u52a8\u6307\u6807\u5757\u6392\u5e8f\uff0c\u53cc\u51fb\u6216\u62d6\u56de\u4e0a\u65b9\u4ee5\u53d6\u6d88\u663e\u793a\u3002", None))
        self.metric_bar_displayed_pool.setProperty(u"emptyText", QCoreApplication.translate("MetricPool", u"\u62d6\u5165\u8981\u663e\u793a\u7684\u6307\u6807", None))
        self.metric_bar_displayed_bottom_pool.setProperty(u"emptyText", QCoreApplication.translate("MetricPool", u"\u7b2c\u4e8c\u884c\uff08\u62d6\u5165\u6307\u6807\uff09", None))
        pass
    # retranslateUi
