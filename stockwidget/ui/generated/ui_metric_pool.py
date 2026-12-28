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
from PySide6.QtWidgets import (QAbstractItemView, QApplication, QFrame, QGridLayout,
    QHBoxLayout, QLabel, QListView, QListWidgetItem,
    QSizePolicy, QSpacerItem, QVBoxLayout, QWidget)

from stockwidget.ui.controls.metrics import (MetricCatalogWidget, MetricLimitBadge, MetricListWidget)
from stockwidget.ui.controls.settings_widgets import ToggleSwitch

class Ui_MetricPool(object):
    def setupUi(self, MetricPool):
        if not MetricPool.objectName():
            MetricPool.setObjectName(u"MetricPool")
        self.metricPoolLayout = QVBoxLayout(MetricPool)
        self.metricPoolLayout.setSpacing(6)
        self.metricPoolLayout.setObjectName(u"metricPoolLayout")
        self.metricPoolLayout.setContentsMargins(0, 0, 0, 0)
        self.metric_available_section = QWidget(MetricPool)
        self.metric_available_section.setObjectName(u"metric_available_section")
        sizePolicy = QSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Preferred)
        sizePolicy.setHorizontalStretch(0)
        sizePolicy.setVerticalStretch(0)
        sizePolicy.setHeightForWidth(self.metric_available_section.sizePolicy().hasHeightForWidth())
        self.metric_available_section.setSizePolicy(sizePolicy)
        self.metricAvailableSectionLayout = QVBoxLayout(self.metric_available_section)
        self.metricAvailableSectionLayout.setSpacing(6)
        self.metricAvailableSectionLayout.setObjectName(u"metricAvailableSectionLayout")
        self.metricAvailableSectionLayout.setContentsMargins(0, 0, 0, 0)
        self.available_label = QLabel(self.metric_available_section)
        self.available_label.setObjectName(u"available_label")
        self.available_label.setMinimumHeight(22)
        self.available_label.setMaximumHeight(22)
        self.available_label.setProperty(u"settingTitle", True)

        self.metricAvailableSectionLayout.addWidget(self.available_label)

        self.available_description = QLabel(self.metric_available_section)
        self.available_description.setObjectName(u"available_description")
        self.available_description.setWordWrap(True)
        self.available_description.setAlignment(Qt.AlignmentFlag.AlignLeft|Qt.AlignmentFlag.AlignTop)
        self.available_description.setProperty(u"settingDescription", True)

        self.metricAvailableSectionLayout.addWidget(self.available_description)

        self.metric_available_pool = MetricCatalogWidget(self.metric_available_section)
        self.metric_available_pool.setObjectName(u"metric_available_pool")
        sizePolicy1 = QSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Fixed)
        sizePolicy1.setHorizontalStretch(0)
        sizePolicy1.setVerticalStretch(0)
        sizePolicy1.setHeightForWidth(self.metric_available_pool.sizePolicy().hasHeightForWidth())
        self.metric_available_pool.setSizePolicy(sizePolicy1)
        self.metric_available_pool.setMinimumSize(QSize(0, 56))
        self.metric_available_pool.setMaximumSize(QSize(16777215, 56))
        self.metric_available_pool.setFrameShape(QFrame.Shape.NoFrame)
        self.metric_available_pool.setDragEnabled(True)
        self.metric_available_pool.setDragDropMode(QAbstractItemView.DragDropMode.DragDrop)
        self.metric_available_pool.setDefaultDropAction(Qt.DropAction.MoveAction)
        self.metric_available_pool.setFlow(QListView.Flow.LeftToRight)
        self.metric_available_pool.setProperty(u"isWrapping", True)
        self.metric_available_pool.setResizeMode(QListView.ResizeMode.Adjust)
        self.metric_available_pool.setSpacing(2)

        self.metricAvailableSectionLayout.addWidget(self.metric_available_pool)


        self.metricPoolLayout.addWidget(self.metric_available_section)

        self.metric_displayed_section = QWidget(MetricPool)
        self.metric_displayed_section.setObjectName(u"metric_displayed_section")
        sizePolicy2 = QSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Preferred)
        sizePolicy2.setHorizontalStretch(1)
        sizePolicy2.setVerticalStretch(0)
        sizePolicy2.setHeightForWidth(self.metric_displayed_section.sizePolicy().hasHeightForWidth())
        self.metric_displayed_section.setSizePolicy(sizePolicy2)
        self.metricDisplayedSectionLayout = QVBoxLayout(self.metric_displayed_section)
        self.metricDisplayedSectionLayout.setSpacing(6)
        self.metricDisplayedSectionLayout.setObjectName(u"metricDisplayedSectionLayout")
        self.metricDisplayedSectionLayout.setContentsMargins(0, 0, 0, 0)
        self.displayed_section_label = QLabel(self.metric_displayed_section)
        self.displayed_section_label.setObjectName(u"displayed_section_label")
        self.displayed_section_label.setMinimumHeight(22)
        self.displayed_section_label.setMaximumHeight(22)
        self.displayed_section_label.setProperty(u"settingTitle", True)

        self.metricDisplayedSectionLayout.addWidget(self.displayed_section_label)

        self.displayed_description = QLabel(self.metric_displayed_section)
        self.displayed_description.setObjectName(u"displayed_description")
        self.displayed_description.setWordWrap(True)
        self.displayed_description.setAlignment(Qt.AlignmentFlag.AlignLeft|Qt.AlignmentFlag.AlignTop)
        self.displayed_description.setProperty(u"settingDescription", True)

        self.metricDisplayedSectionLayout.addWidget(self.displayed_description)

        self.displayedPanelsLayout = QHBoxLayout()
        self.displayedPanelsLayout.setSpacing(12)
        self.displayedPanelsLayout.setObjectName(u"displayedPanelsLayout")
        self.metric_left_panel = QWidget(self.metric_displayed_section)
        self.metric_left_panel.setObjectName(u"metric_left_panel")
        sizePolicy2.setHeightForWidth(self.metric_left_panel.sizePolicy().hasHeightForWidth())
        self.metric_left_panel.setSizePolicy(sizePolicy2)
        self.metricLeftPanelLayout = QVBoxLayout(self.metric_left_panel)
        self.metricLeftPanelLayout.setSpacing(6)
        self.metricLeftPanelLayout.setObjectName(u"metricLeftPanelLayout")
        self.metricLeftPanelLayout.setContentsMargins(0, 0, 0, 0)
        self.displayedHeaderLayout = QGridLayout()
        self.displayedHeaderLayout.setObjectName(u"displayedHeaderLayout")
        self.displayedHeaderLayout.setHorizontalSpacing(6)
        self.displayedHeaderLayout.setVerticalSpacing(4)
        self.displayedHeaderLayout.setContentsMargins(0, 0, 0, 0)
        self.displayed_label = QLabel(self.metric_left_panel)
        self.displayed_label.setObjectName(u"displayed_label")
        self.displayed_label.setMinimumHeight(26)
        self.displayed_label.setMaximumHeight(26)
        self.displayed_label.setProperty(u"settingTitle", True)

        self.displayedHeaderLayout.addWidget(self.displayed_label, 0, 0, 1, 1, Qt.AlignmentFlag.AlignLeft|Qt.AlignmentFlag.AlignVCenter)

        self.float_header_controls = QWidget(self.metric_left_panel)
        self.float_header_controls.setObjectName(u"float_header_controls")
        self.floatHeaderControlsLayout = QHBoxLayout(self.float_header_controls)
        self.floatHeaderControlsLayout.setSpacing(4)
        self.floatHeaderControlsLayout.setObjectName(u"floatHeaderControlsLayout")
        self.floatHeaderControlsLayout.setContentsMargins(0, 0, 0, 0)
        self.float_two_line_label = QLabel(self.float_header_controls)
        self.float_two_line_label.setObjectName(u"float_two_line_label")
        self.float_two_line_label.setMinimumHeight(26)
        self.float_two_line_label.setMaximumHeight(26)

        self.floatHeaderControlsLayout.addWidget(self.float_two_line_label)

        self.float_two_line_switch = ToggleSwitch(self.float_header_controls)
        self.float_two_line_switch.setObjectName(u"float_two_line_switch")
        self.float_two_line_switch.setMinimumSize(QSize(44, 26))
        self.float_two_line_switch.setMaximumSize(QSize(44, 26))

        self.floatHeaderControlsLayout.addWidget(self.float_two_line_switch)


        self.displayedHeaderLayout.addWidget(self.float_header_controls, 0, 1, 1, 1, Qt.AlignmentFlag.AlignRight|Qt.AlignmentFlag.AlignVCenter)


        self.metricLeftPanelLayout.addLayout(self.displayedHeaderLayout)

        self.metric_displayed_container = QFrame(self.metric_left_panel)
        self.metric_displayed_container.setObjectName(u"metric_displayed_container")
        self.metric_displayed_container.setFrameShape(QFrame.Shape.NoFrame)
        self.metricDisplayedContainerLayout = QVBoxLayout(self.metric_displayed_container)
        self.metricDisplayedContainerLayout.setSpacing(0)
        self.metricDisplayedContainerLayout.setObjectName(u"metricDisplayedContainerLayout")
        self.metricDisplayedContainerLayout.setContentsMargins(0, 0, 0, 0)
        self.metric_top_row = QWidget(self.metric_displayed_container)
        self.metric_top_row.setObjectName(u"metric_top_row")
        self.metricTopRowLayout = QHBoxLayout(self.metric_top_row)
        self.metricTopRowLayout.setSpacing(0)
        self.metricTopRowLayout.setObjectName(u"metricTopRowLayout")
        self.metricTopRowLayout.setContentsMargins(0, 0, 0, 0)
        self.metric_row1_badge = QLabel(self.metric_top_row)
        self.metric_row1_badge.setObjectName(u"metric_row1_badge")
        self.metric_row1_badge.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.metric_row1_badge.setMinimumSize(QSize(22, 22))
        self.metric_row1_badge.setMaximumSize(QSize(22, 22))

        self.metricTopRowLayout.addWidget(self.metric_row1_badge, 0, Qt.AlignmentFlag.AlignVCenter)

        self.metric_displayed_pool = MetricListWidget(self.metric_top_row)
        self.metric_displayed_pool.setObjectName(u"metric_displayed_pool")
        sizePolicy1.setHeightForWidth(self.metric_displayed_pool.sizePolicy().hasHeightForWidth())
        self.metric_displayed_pool.setSizePolicy(sizePolicy1)
        self.metric_displayed_pool.setMinimumSize(QSize(0, 56))
        self.metric_displayed_pool.setMaximumSize(QSize(16777215, 56))
        self.metric_displayed_pool.setFrameShape(QFrame.Shape.NoFrame)
        self.metric_displayed_pool.setDragEnabled(True)
        self.metric_displayed_pool.setDragDropMode(QAbstractItemView.DragDropMode.DragDrop)
        self.metric_displayed_pool.setDefaultDropAction(Qt.DropAction.MoveAction)
        self.metric_displayed_pool.setFlow(QListView.Flow.LeftToRight)
        self.metric_displayed_pool.setProperty(u"isWrapping", True)
        self.metric_displayed_pool.setResizeMode(QListView.ResizeMode.Adjust)
        self.metric_displayed_pool.setSpacing(2)

        self.metricTopRowLayout.addWidget(self.metric_displayed_pool)


        self.metricDisplayedContainerLayout.addWidget(self.metric_top_row)

        self.metric_rows_divider = QFrame(self.metric_displayed_container)
        self.metric_rows_divider.setObjectName(u"metric_rows_divider")
        self.metric_rows_divider.setMinimumSize(QSize(0, 1))
        self.metric_rows_divider.setMaximumSize(QSize(16777215, 1))
        self.metric_rows_divider.setFrameShape(QFrame.Shape.HLine)

        self.metricDisplayedContainerLayout.addWidget(self.metric_rows_divider)

        self.metric_bottom_row = QWidget(self.metric_displayed_container)
        self.metric_bottom_row.setObjectName(u"metric_bottom_row")
        self.metricBottomRowLayout = QHBoxLayout(self.metric_bottom_row)
        self.metricBottomRowLayout.setSpacing(0)
        self.metricBottomRowLayout.setObjectName(u"metricBottomRowLayout")
        self.metricBottomRowLayout.setContentsMargins(0, 0, 0, 0)
        self.metric_row2_badge = QLabel(self.metric_bottom_row)
        self.metric_row2_badge.setObjectName(u"metric_row2_badge")
        self.metric_row2_badge.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.metric_row2_badge.setMinimumSize(QSize(22, 22))
        self.metric_row2_badge.setMaximumSize(QSize(22, 22))

        self.metricBottomRowLayout.addWidget(self.metric_row2_badge, 0, Qt.AlignmentFlag.AlignVCenter)

        self.metric_displayed_bottom_pool = MetricListWidget(self.metric_bottom_row)
        self.metric_displayed_bottom_pool.setObjectName(u"metric_displayed_bottom_pool")
        sizePolicy1.setHeightForWidth(self.metric_displayed_bottom_pool.sizePolicy().hasHeightForWidth())
        self.metric_displayed_bottom_pool.setSizePolicy(sizePolicy1)
        self.metric_displayed_bottom_pool.setMinimumSize(QSize(0, 26))
        self.metric_displayed_bottom_pool.setMaximumSize(QSize(16777215, 26))
        self.metric_displayed_bottom_pool.setFrameShape(QFrame.Shape.NoFrame)
        self.metric_displayed_bottom_pool.setDragEnabled(True)
        self.metric_displayed_bottom_pool.setDragDropMode(QAbstractItemView.DragDropMode.DragDrop)
        self.metric_displayed_bottom_pool.setDefaultDropAction(Qt.DropAction.MoveAction)
        self.metric_displayed_bottom_pool.setFlow(QListView.Flow.LeftToRight)
        self.metric_displayed_bottom_pool.setProperty(u"isWrapping", True)
        self.metric_displayed_bottom_pool.setResizeMode(QListView.ResizeMode.Adjust)
        self.metric_displayed_bottom_pool.setSpacing(2)

        self.metricBottomRowLayout.addWidget(self.metric_displayed_bottom_pool)


        self.metricDisplayedContainerLayout.addWidget(self.metric_bottom_row)


        self.metricLeftPanelLayout.addWidget(self.metric_displayed_container)


        self.displayedPanelsLayout.addWidget(self.metric_left_panel)

        self.metric_right_panel = QWidget(self.metric_displayed_section)
        self.metric_right_panel.setObjectName(u"metric_right_panel")
        sizePolicy2.setHeightForWidth(self.metric_right_panel.sizePolicy().hasHeightForWidth())
        self.metric_right_panel.setSizePolicy(sizePolicy2)
        self.metricRightPanelLayout = QVBoxLayout(self.metric_right_panel)
        self.metricRightPanelLayout.setSpacing(6)
        self.metricRightPanelLayout.setObjectName(u"metricRightPanelLayout")
        self.metricRightPanelLayout.setContentsMargins(0, 0, 0, 0)
        self.barDisplayedHeaderLayout = QGridLayout()
        self.barDisplayedHeaderLayout.setObjectName(u"barDisplayedHeaderLayout")
        self.barDisplayedHeaderLayout.setHorizontalSpacing(6)
        self.barDisplayedHeaderLayout.setVerticalSpacing(4)
        self.barDisplayedHeaderLayout.setContentsMargins(0, 0, 0, 0)
        self.bar_title_container = QWidget(self.metric_right_panel)
        self.bar_title_container.setObjectName(u"bar_title_container")
        self.barTitleContainerLayout = QHBoxLayout(self.bar_title_container)
        self.barTitleContainerLayout.setSpacing(5)
        self.barTitleContainerLayout.setObjectName(u"barTitleContainerLayout")
        self.barTitleContainerLayout.setContentsMargins(0, 0, 0, 0)
        self.bar_displayed_label = QLabel(self.bar_title_container)
        self.bar_displayed_label.setObjectName(u"bar_displayed_label")
        self.bar_displayed_label.setMinimumHeight(26)
        self.bar_displayed_label.setMaximumHeight(26)
        self.bar_displayed_label.setProperty(u"settingTitle", True)

        self.barTitleContainerLayout.addWidget(self.bar_displayed_label)

        self.bar_limit_badge = MetricLimitBadge(self.bar_title_container)
        self.bar_limit_badge.setObjectName(u"bar_limit_badge")
        self.bar_limit_badge.setMinimumSize(QSize(16, 16))
        self.bar_limit_badge.setMaximumSize(QSize(16, 16))

        self.barTitleContainerLayout.addWidget(self.bar_limit_badge, 0, Qt.AlignmentFlag.AlignVCenter)


        self.barDisplayedHeaderLayout.addWidget(self.bar_title_container, 0, 0, 1, 1, Qt.AlignmentFlag.AlignLeft|Qt.AlignmentFlag.AlignVCenter)

        self.bar_header_controls = QWidget(self.metric_right_panel)
        self.bar_header_controls.setObjectName(u"bar_header_controls")
        self.barHeaderControlsLayout = QHBoxLayout(self.bar_header_controls)
        self.barHeaderControlsLayout.setSpacing(4)
        self.barHeaderControlsLayout.setObjectName(u"barHeaderControlsLayout")
        self.barHeaderControlsLayout.setContentsMargins(0, 0, 0, 0)
        self.bar_sync_label = QLabel(self.bar_header_controls)
        self.bar_sync_label.setObjectName(u"bar_sync_label")
        self.bar_sync_label.setMinimumHeight(26)
        self.bar_sync_label.setMaximumHeight(26)

        self.barHeaderControlsLayout.addWidget(self.bar_sync_label)

        self.bar_sync_switch = ToggleSwitch(self.bar_header_controls)
        self.bar_sync_switch.setObjectName(u"bar_sync_switch")
        self.bar_sync_switch.setMinimumSize(QSize(44, 26))
        self.bar_sync_switch.setMaximumSize(QSize(44, 26))

        self.barHeaderControlsLayout.addWidget(self.bar_sync_switch)

        self.barHeaderControlsGap = QSpacerItem(4, 0, QSizePolicy.Policy.Fixed, QSizePolicy.Policy.Minimum)

        self.barHeaderControlsLayout.addItem(self.barHeaderControlsGap)

        self.bar_two_line_label = QLabel(self.bar_header_controls)
        self.bar_two_line_label.setObjectName(u"bar_two_line_label")
        self.bar_two_line_label.setMinimumHeight(26)
        self.bar_two_line_label.setMaximumHeight(26)

        self.barHeaderControlsLayout.addWidget(self.bar_two_line_label)

        self.bar_two_line_switch = ToggleSwitch(self.bar_header_controls)
        self.bar_two_line_switch.setObjectName(u"bar_two_line_switch")
        self.bar_two_line_switch.setMinimumSize(QSize(44, 26))
        self.bar_two_line_switch.setMaximumSize(QSize(44, 26))

        self.barHeaderControlsLayout.addWidget(self.bar_two_line_switch)


        self.barDisplayedHeaderLayout.addWidget(self.bar_header_controls, 0, 1, 1, 1, Qt.AlignmentFlag.AlignRight|Qt.AlignmentFlag.AlignVCenter)


        self.metricRightPanelLayout.addLayout(self.barDisplayedHeaderLayout)

        self.metric_bar_displayed_container = QFrame(self.metric_right_panel)
        self.metric_bar_displayed_container.setObjectName(u"metric_bar_displayed_container")
        self.metric_bar_displayed_container.setFrameShape(QFrame.Shape.NoFrame)
        self.metricBarDisplayedContainerLayout = QVBoxLayout(self.metric_bar_displayed_container)
        self.metricBarDisplayedContainerLayout.setSpacing(0)
        self.metricBarDisplayedContainerLayout.setObjectName(u"metricBarDisplayedContainerLayout")
        self.metricBarDisplayedContainerLayout.setContentsMargins(0, 0, 0, 0)
        self.metric_bar_top_row = QWidget(self.metric_bar_displayed_container)
        self.metric_bar_top_row.setObjectName(u"metric_bar_top_row")
        self.metricBarTopRowLayout = QHBoxLayout(self.metric_bar_top_row)
        self.metricBarTopRowLayout.setSpacing(0)
        self.metricBarTopRowLayout.setObjectName(u"metricBarTopRowLayout")
        self.metricBarTopRowLayout.setContentsMargins(0, 0, 0, 0)
        self.metric_bar_row1_badge = QLabel(self.metric_bar_top_row)
        self.metric_bar_row1_badge.setObjectName(u"metric_bar_row1_badge")
        self.metric_bar_row1_badge.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.metric_bar_row1_badge.setMinimumSize(QSize(22, 22))
        self.metric_bar_row1_badge.setMaximumSize(QSize(22, 22))

        self.metricBarTopRowLayout.addWidget(self.metric_bar_row1_badge, 0, Qt.AlignmentFlag.AlignVCenter)

        self.metric_bar_displayed_pool = MetricListWidget(self.metric_bar_top_row)
        self.metric_bar_displayed_pool.setObjectName(u"metric_bar_displayed_pool")
        sizePolicy1.setHeightForWidth(self.metric_bar_displayed_pool.sizePolicy().hasHeightForWidth())
        self.metric_bar_displayed_pool.setSizePolicy(sizePolicy1)
        self.metric_bar_displayed_pool.setMinimumSize(QSize(0, 56))
        self.metric_bar_displayed_pool.setMaximumSize(QSize(16777215, 56))
        self.metric_bar_displayed_pool.setFrameShape(QFrame.Shape.NoFrame)
        self.metric_bar_displayed_pool.setDragEnabled(True)
        self.metric_bar_displayed_pool.setDragDropMode(QAbstractItemView.DragDropMode.DragDrop)
        self.metric_bar_displayed_pool.setDefaultDropAction(Qt.DropAction.MoveAction)
        self.metric_bar_displayed_pool.setFlow(QListView.Flow.LeftToRight)
        self.metric_bar_displayed_pool.setProperty(u"isWrapping", True)
        self.metric_bar_displayed_pool.setResizeMode(QListView.ResizeMode.Adjust)
        self.metric_bar_displayed_pool.setSpacing(2)

        self.metricBarTopRowLayout.addWidget(self.metric_bar_displayed_pool)


        self.metricBarDisplayedContainerLayout.addWidget(self.metric_bar_top_row)

        self.metric_bar_rows_divider = QFrame(self.metric_bar_displayed_container)
        self.metric_bar_rows_divider.setObjectName(u"metric_bar_rows_divider")
        self.metric_bar_rows_divider.setMinimumSize(QSize(0, 1))
        self.metric_bar_rows_divider.setMaximumSize(QSize(16777215, 1))
        self.metric_bar_rows_divider.setFrameShape(QFrame.Shape.HLine)

        self.metricBarDisplayedContainerLayout.addWidget(self.metric_bar_rows_divider)

        self.metric_bar_bottom_row = QWidget(self.metric_bar_displayed_container)
        self.metric_bar_bottom_row.setObjectName(u"metric_bar_bottom_row")
        self.metricBarBottomRowLayout = QHBoxLayout(self.metric_bar_bottom_row)
        self.metricBarBottomRowLayout.setSpacing(0)
        self.metricBarBottomRowLayout.setObjectName(u"metricBarBottomRowLayout")
        self.metricBarBottomRowLayout.setContentsMargins(0, 0, 0, 0)
        self.metric_bar_row2_badge = QLabel(self.metric_bar_bottom_row)
        self.metric_bar_row2_badge.setObjectName(u"metric_bar_row2_badge")
        self.metric_bar_row2_badge.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.metric_bar_row2_badge.setMinimumSize(QSize(22, 22))
        self.metric_bar_row2_badge.setMaximumSize(QSize(22, 22))

        self.metricBarBottomRowLayout.addWidget(self.metric_bar_row2_badge, 0, Qt.AlignmentFlag.AlignVCenter)

        self.metric_bar_displayed_bottom_pool = MetricListWidget(self.metric_bar_bottom_row)
        self.metric_bar_displayed_bottom_pool.setObjectName(u"metric_bar_displayed_bottom_pool")
        sizePolicy1.setHeightForWidth(self.metric_bar_displayed_bottom_pool.sizePolicy().hasHeightForWidth())
        self.metric_bar_displayed_bottom_pool.setSizePolicy(sizePolicy1)
        self.metric_bar_displayed_bottom_pool.setMinimumSize(QSize(0, 26))
        self.metric_bar_displayed_bottom_pool.setMaximumSize(QSize(16777215, 26))
        self.metric_bar_displayed_bottom_pool.setFrameShape(QFrame.Shape.NoFrame)
        self.metric_bar_displayed_bottom_pool.setDragEnabled(True)
        self.metric_bar_displayed_bottom_pool.setDragDropMode(QAbstractItemView.DragDropMode.DragDrop)
        self.metric_bar_displayed_bottom_pool.setDefaultDropAction(Qt.DropAction.MoveAction)
        self.metric_bar_displayed_bottom_pool.setFlow(QListView.Flow.LeftToRight)
        self.metric_bar_displayed_bottom_pool.setProperty(u"isWrapping", True)
        self.metric_bar_displayed_bottom_pool.setResizeMode(QListView.ResizeMode.Adjust)
        self.metric_bar_displayed_bottom_pool.setSpacing(2)

        self.metricBarBottomRowLayout.addWidget(self.metric_bar_displayed_bottom_pool)


        self.metricBarDisplayedContainerLayout.addWidget(self.metric_bar_bottom_row)


        self.metricRightPanelLayout.addWidget(self.metric_bar_displayed_container)


        self.displayedPanelsLayout.addWidget(self.metric_right_panel)


        self.metricDisplayedSectionLayout.addLayout(self.displayedPanelsLayout)


        self.metricPoolLayout.addWidget(self.metric_displayed_section)


        self.retranslateUi(MetricPool)

        QMetaObject.connectSlotsByName(MetricPool)
    # setupUi

    def retranslateUi(self, MetricPool):
        self.available_label.setText(QCoreApplication.translate("MetricPool", u"\u53ef\u7528\u6307\u6807", None))
        self.available_description.setText(QCoreApplication.translate("MetricPool", u"\u53cc\u51fb\u6216\u62d6\u52a8\u6307\u6807\u5757\u6dfb\u52a0\u5230\u4e0b\u65b9\u663e\u793a\u6307\u6807\u6c60\u3002", None))
        self.metric_available_pool.setProperty(u"emptyText", "")
        self.displayed_section_label.setText(QCoreApplication.translate("MetricPool", u"\u663e\u793a\u6307\u6807", None))
        self.displayed_description.setText(QCoreApplication.translate("MetricPool", u"\u62d6\u52a8\u6307\u6807\u5757\u8c03\u6574\u987a\u5e8f\u6216\u5206\u5165\u7b2c\u4e00/\u4e8c\u884c\uff0c\u53cc\u51fb\u6216\u62d6\u56de\u4e0a\u65b9\u53d6\u6d88\u663e\u793a\u3002", None))
        self.displayed_label.setText(QCoreApplication.translate("MetricPool", u"\u6d6e\u7a97", None))
        self.float_two_line_label.setText(QCoreApplication.translate("MetricPool", u"\u53cc\u884c", None))
        self.float_two_line_switch.setText(QCoreApplication.translate("MetricPool", u"\u53cc\u884c", None))
#if QT_CONFIG(accessibility)
        self.float_two_line_switch.setAccessibleName(QCoreApplication.translate("MetricPool", u"\u53cc\u884c", None))
#endif // QT_CONFIG(accessibility)
        self.metric_row1_badge.setText(QCoreApplication.translate("MetricPool", u"1", None))
#if QT_CONFIG(accessibility)
        self.metric_row1_badge.setAccessibleName(QCoreApplication.translate("MetricPool", u"\u7b2c 1 \u884c", None))
#endif // QT_CONFIG(accessibility)
        self.metric_displayed_pool.setProperty(u"emptyText", QCoreApplication.translate("MetricPool", u"\u62d6\u5165\u8981\u663e\u793a\u7684\u6307\u6807", None))
        self.metric_row2_badge.setText(QCoreApplication.translate("MetricPool", u"2", None))
#if QT_CONFIG(accessibility)
        self.metric_row2_badge.setAccessibleName(QCoreApplication.translate("MetricPool", u"\u7b2c 2 \u884c", None))
#endif // QT_CONFIG(accessibility)
        self.metric_displayed_bottom_pool.setProperty(u"emptyText", QCoreApplication.translate("MetricPool", u"\u62d6\u5165\u6307\u6807", None))
        self.bar_displayed_label.setText(QCoreApplication.translate("MetricPool", u"\u83dc\u5355\u680f", None))
        self.bar_sync_label.setText(QCoreApplication.translate("MetricPool", u"\u540c\u6b65\u6d6e\u7a97", None))
#if QT_CONFIG(tooltip)
        self.bar_sync_switch.setToolTip(QCoreApplication.translate("MetricPool", u"\u5f00\u542f\u540e\u8ddf\u968f\u6d6e\u7a97\u663e\u793a\u6307\u6807\uff0c\u5173\u95ed\u540e\u6062\u590d\u539f\u6709\u6307\u6807\u3001\u987a\u5e8f\u548c\u884c\u6570\u3002", None))
#endif // QT_CONFIG(tooltip)
        self.bar_sync_switch.setText(QCoreApplication.translate("MetricPool", u"\u540c\u6b65\u6d6e\u7a97", None))
#if QT_CONFIG(accessibility)
        self.bar_sync_switch.setAccessibleName(QCoreApplication.translate("MetricPool", u"\u540c\u6b65\u6d6e\u7a97", None))
#endif // QT_CONFIG(accessibility)
        self.bar_two_line_label.setText(QCoreApplication.translate("MetricPool", u"\u53cc\u884c", None))
        self.bar_two_line_switch.setText(QCoreApplication.translate("MetricPool", u"\u53cc\u884c", None))
#if QT_CONFIG(accessibility)
        self.bar_two_line_switch.setAccessibleName(QCoreApplication.translate("MetricPool", u"\u53cc\u884c", None))
#endif // QT_CONFIG(accessibility)
        self.metric_bar_row1_badge.setText(QCoreApplication.translate("MetricPool", u"1", None))
#if QT_CONFIG(accessibility)
        self.metric_bar_row1_badge.setAccessibleName(QCoreApplication.translate("MetricPool", u"\u7b2c 1 \u884c", None))
#endif // QT_CONFIG(accessibility)
        self.metric_bar_displayed_pool.setProperty(u"emptyText", QCoreApplication.translate("MetricPool", u"\u62d6\u5165\u8981\u663e\u793a\u7684\u6307\u6807", None))
        self.metric_bar_row2_badge.setText(QCoreApplication.translate("MetricPool", u"2", None))
#if QT_CONFIG(accessibility)
        self.metric_bar_row2_badge.setAccessibleName(QCoreApplication.translate("MetricPool", u"\u7b2c 2 \u884c", None))
#endif // QT_CONFIG(accessibility)
        self.metric_bar_displayed_bottom_pool.setProperty(u"emptyText", QCoreApplication.translate("MetricPool", u"\u62d6\u5165\u6307\u6807", None))
        pass
    # retranslateUi
