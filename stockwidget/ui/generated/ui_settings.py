# -*- coding: utf-8 -*-

################################################################################
## Form generated from reading UI file 'settings.ui'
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
from PySide6.QtWidgets import (QAbstractItemView, QApplication, QCheckBox, QComboBox,
    QDialog, QFontComboBox, QFrame, QGridLayout,
    QGroupBox, QHBoxLayout, QHeaderView, QLabel,
    QLineEdit, QListView, QListWidget, QListWidgetItem,
    QPushButton, QRadioButton, QScrollArea, QSizePolicy,
    QSlider, QSpacerItem, QSpinBox, QStackedWidget,
    QTableWidget, QTableWidgetItem, QTimeEdit, QVBoxLayout,
    QWidget)

from stockwidget.ui.controls.metrics import MetricPoolWidget
from stockwidget.ui.controls.mini_chart_preview import MiniChartOption
from stockwidget.ui.controls.settings_widgets import (CustomIconButton, HideTimeList, HotkeySequenceEdit, HotkeyStatus,
    ToggleSwitch)
from stockwidget.ui.watchlist.editor import WatchlistTable

class Ui_SettingDialog(object):
    def setupUi(self, SettingDialog):
        if not SettingDialog.objectName():
            SettingDialog.setObjectName(u"SettingDialog")
        SettingDialog.resize(880, 580)
        SettingDialog.setMinimumSize(QSize(840, 500))
        SettingDialog.setSizeGripEnabled(False)
        self.settingsShellLayout = QHBoxLayout(SettingDialog)
        self.settingsShellLayout.setSpacing(0)
        self.settingsShellLayout.setObjectName(u"settingsShellLayout")
        self.settingsShellLayout.setContentsMargins(0, 0, 0, 0)
        self.settings_sidebar = QFrame(SettingDialog)
        self.settings_sidebar.setObjectName(u"settings_sidebar")
        self.settings_sidebar.setMinimumSize(QSize(184, 0))
        self.settings_sidebar.setMaximumSize(QSize(184, 16777215))
        self.settingsSidebarLayout = QVBoxLayout(self.settings_sidebar)
        self.settingsSidebarLayout.setSpacing(12)
        self.settingsSidebarLayout.setObjectName(u"settingsSidebarLayout")
        self.settingsSidebarLayout.setContentsMargins(8, 18, 8, 16)
        self.settings_sidebar_title = QLabel(self.settings_sidebar)
        self.settings_sidebar_title.setObjectName(u"settings_sidebar_title")
        self.settings_sidebar_title.setMinimumSize(QSize(0, 28))

        self.settingsSidebarLayout.addWidget(self.settings_sidebar_title)

        self.settings_navigation = QListWidget(self.settings_sidebar)
        QListWidgetItem(self.settings_navigation)
        QListWidgetItem(self.settings_navigation)
        QListWidgetItem(self.settings_navigation)
        QListWidgetItem(self.settings_navigation)
        QListWidgetItem(self.settings_navigation)
        QListWidgetItem(self.settings_navigation)
        QListWidgetItem(self.settings_navigation)
        self.settings_navigation.setObjectName(u"settings_navigation")
        self.settings_navigation.setFrameShape(QFrame.Shape.NoFrame)
        self.settings_navigation.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.settings_navigation.setUniformItemSizes(True)
        self.settings_navigation.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.settings_navigation.setSelectionMode(QAbstractItemView.SelectionMode.SingleSelection)
        self.settings_navigation.setSpacing(2)
        self.settings_navigation.setIconSize(QSize(20, 20))

        self.settingsSidebarLayout.addWidget(self.settings_navigation)


        self.settingsShellLayout.addWidget(self.settings_sidebar)

        self.settings_pages = QStackedWidget(SettingDialog)
        self.settings_pages.setObjectName(u"settings_pages")
        self.watchlist = QWidget()
        self.watchlist.setObjectName(u"watchlist")
        self.watchlistPageLayout = QVBoxLayout(self.watchlist)
        self.watchlistPageLayout.setSpacing(0)
        self.watchlistPageLayout.setObjectName(u"watchlistPageLayout")
        self.watchlistPageLayout.setContentsMargins(0, 0, 0, 0)
        self.watchlist_scroll = QScrollArea(self.watchlist)
        self.watchlist_scroll.setObjectName(u"watchlist_scroll")
        self.watchlist_scroll.setFrameShape(QFrame.Shape.NoFrame)
        self.watchlist_scroll.setWidgetResizable(True)
        self.watchlist_scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.watchlist_content = QWidget()
        self.watchlist_content.setObjectName(u"watchlist_content")
        self.watchlistContentLayout = QVBoxLayout(self.watchlist_content)
        self.watchlistContentLayout.setSpacing(14)
        self.watchlistContentLayout.setObjectName(u"watchlistContentLayout")
        self.watchlistContentLayout.setContentsMargins(20, 20, 20, 20)
        self.watchlist_title = QLabel(self.watchlist_content)
        self.watchlist_title.setObjectName(u"watchlist_title")
        self.watchlist_title.setMinimumSize(QSize(0, 30))
        self.watchlist_title.setMaximumSize(QSize(16777215, 30))

        self.watchlistContentLayout.addWidget(self.watchlist_title)

        self.gb_list = QWidget(self.watchlist_content)
        self.gb_list.setObjectName(u"gb_list")
        sizePolicy = QSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Expanding)
        sizePolicy.setHorizontalStretch(0)
        sizePolicy.setVerticalStretch(0)
        sizePolicy.setHeightForWidth(self.gb_list.sizePolicy().hasHeightForWidth())
        self.gb_list.setSizePolicy(sizePolicy)
        self.gb_listLayout = QVBoxLayout(self.gb_list)
        self.gb_listLayout.setSpacing(10)
        self.gb_listLayout.setObjectName(u"gb_listLayout")
        self.gb_listLayout.setContentsMargins(0, 0, 0, 0)
        self.watchlistToolbar = QHBoxLayout()
        self.watchlistToolbar.setSpacing(8)
        self.watchlistToolbar.setObjectName(u"watchlistToolbar")
        self.btn_add = QPushButton(self.gb_list)
        self.btn_add.setObjectName(u"btn_add")
        self.btn_add.setAutoDefault(False)
        self.btn_add.setFlat(True)
        self.btn_add.setMinimumSize(QSize(110, 28))
        self.btn_add.setMaximumSize(QSize(110, 28))

        self.watchlistToolbar.addWidget(self.btn_add)

        self.btn_del = QPushButton(self.gb_list)
        self.btn_del.setObjectName(u"btn_del")
        self.btn_del.setAutoDefault(False)
        self.btn_del.setFlat(True)
        self.btn_del.setMinimumSize(QSize(110, 28))
        self.btn_del.setMaximumSize(QSize(110, 28))

        self.watchlistToolbar.addWidget(self.btn_del)

        self.btn_top = QPushButton(self.gb_list)
        self.btn_top.setObjectName(u"btn_top")
        self.btn_top.setAutoDefault(False)
        self.btn_top.setFlat(True)
        self.btn_top.setMinimumSize(QSize(110, 28))
        self.btn_top.setMaximumSize(QSize(110, 28))

        self.watchlistToolbar.addWidget(self.btn_top)

        self.watchlistToolbarSpacer = QSpacerItem(0, 0, QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Minimum)

        self.watchlistToolbar.addItem(self.watchlistToolbarSpacer)

        self.btn_clear_watchlist = QPushButton(self.gb_list)
        self.btn_clear_watchlist.setObjectName(u"btn_clear_watchlist")
        self.btn_clear_watchlist.setAutoDefault(False)
        self.btn_clear_watchlist.setFlat(True)
        self.btn_clear_watchlist.setMinimumSize(QSize(110, 28))
        self.btn_clear_watchlist.setMaximumSize(QSize(110, 28))
        self.btn_clear_watchlist.setProperty(u"destructive", True)

        self.watchlistToolbar.addWidget(self.btn_clear_watchlist, 0, Qt.AlignmentFlag.AlignRight)


        self.gb_listLayout.addLayout(self.watchlistToolbar)

        self.list_codes = WatchlistTable(self.gb_list)
        if (self.list_codes.columnCount() < 7):
            self.list_codes.setColumnCount(7)
        self.list_codes.setObjectName(u"list_codes")
        self.list_codes.setAcceptDrops(True)
        self.list_codes.setEditTriggers(QAbstractItemView.EditTrigger.AnyKeyPressed|QAbstractItemView.EditTrigger.DoubleClicked|QAbstractItemView.EditTrigger.EditKeyPressed|QAbstractItemView.EditTrigger.SelectedClicked)
        self.list_codes.setDragEnabled(True)
        self.list_codes.setDragDropOverwriteMode(False)
        self.list_codes.setDragDropMode(QAbstractItemView.DragDropMode.InternalMove)
        self.list_codes.setDefaultDropAction(Qt.DropAction.MoveAction)
        self.list_codes.setSelectionMode(QAbstractItemView.SelectionMode.SingleSelection)
        self.list_codes.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.list_codes.setShowGrid(False)
        self.list_codes.setRowCount(0)
        self.list_codes.setColumnCount(7)
        sizePolicy.setHeightForWidth(self.list_codes.sizePolicy().hasHeightForWidth())
        self.list_codes.setSizePolicy(sizePolicy)
        self.list_codes.setMinimumSize(QSize(0, 200))
        self.list_codes.horizontalHeader().setCascadingSectionResizes(True)
        self.list_codes.horizontalHeader().setHighlightSections(False)
        self.list_codes.verticalHeader().setVisible(False)
        self.list_codes.verticalHeader().setCascadingSectionResizes(False)
        self.list_codes.verticalHeader().setDefaultSectionSize(46)

        self.gb_listLayout.addWidget(self.list_codes)

        self.watchlist_summary_bar = QFrame(self.gb_list)
        self.watchlist_summary_bar.setObjectName(u"watchlist_summary_bar")
        self.watchlist_summary_bar.setFrameShape(QFrame.Shape.NoFrame)
        self.watchlistSummaryLayout = QVBoxLayout(self.watchlist_summary_bar)
        self.watchlistSummaryLayout.setSpacing(0)
        self.watchlistSummaryLayout.setObjectName(u"watchlistSummaryLayout")
        self.watchlistSummaryLayout.setContentsMargins(14, 8, 14, 8)
        self.watchlist_summary_label = QLabel(self.watchlist_summary_bar)
        self.watchlist_summary_label.setObjectName(u"watchlist_summary_label")
        self.watchlist_summary_label.setWordWrap(True)
        self.watchlist_summary_label.setTextFormat(Qt.TextFormat.RichText)
        self.watchlist_summary_label.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)

        self.watchlistSummaryLayout.addWidget(self.watchlist_summary_label)


        self.gb_listLayout.addWidget(self.watchlist_summary_bar)


        self.watchlistContentLayout.addWidget(self.gb_list)

        self.watchlist_scroll.setWidget(self.watchlist_content)

        self.watchlistPageLayout.addWidget(self.watchlist_scroll)

        self.settings_pages.addWidget(self.watchlist)
        self.data = QWidget()
        self.data.setObjectName(u"data")
        self.dataPageLayout = QVBoxLayout(self.data)
        self.dataPageLayout.setSpacing(0)
        self.dataPageLayout.setObjectName(u"dataPageLayout")
        self.dataPageLayout.setContentsMargins(0, 0, 0, 0)
        self.data_scroll = QScrollArea(self.data)
        self.data_scroll.setObjectName(u"data_scroll")
        self.data_scroll.setFrameShape(QFrame.Shape.NoFrame)
        self.data_scroll.setWidgetResizable(True)
        self.data_scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.data_content = QWidget()
        self.data_content.setObjectName(u"data_content")
        self.dataContentLayout = QVBoxLayout(self.data_content)
        self.dataContentLayout.setSpacing(14)
        self.dataContentLayout.setObjectName(u"dataContentLayout")
        self.dataContentLayout.setContentsMargins(20, 20, 20, 20)
        self.data_title = QLabel(self.data_content)
        self.data_title.setObjectName(u"data_title")
        self.data_title.setMinimumSize(QSize(0, 30))
        self.data_title.setMaximumSize(QSize(16777215, 30))

        self.dataContentLayout.addWidget(self.data_title)

        self.gb_data_setting = QGroupBox(self.data_content)
        self.gb_data_setting.setObjectName(u"gb_data_setting")
        self.gb_data_setting.setStyleSheet(u"")
        self.gb_data_setting.setAlignment(Qt.AlignmentFlag.AlignLeft)
        sizePolicy1 = QSizePolicy(QSizePolicy.Policy.Preferred, QSizePolicy.Policy.Maximum)
        sizePolicy1.setHorizontalStretch(0)
        sizePolicy1.setVerticalStretch(0)
        sizePolicy1.setHeightForWidth(self.gb_data_setting.sizePolicy().hasHeightForWidth())
        self.gb_data_setting.setSizePolicy(sizePolicy1)
        self.gb_data_setting.setFlat(False)
        self.gb_data_settingLayout = QVBoxLayout(self.gb_data_setting)
        self.gb_data_settingLayout.setSpacing(10)
        self.gb_data_settingLayout.setObjectName(u"gb_data_settingLayout")
        self.gb_data_settingLayout.setContentsMargins(10, 15, 10, 10)
        self.refresh_interval_row = QWidget(self.gb_data_setting)
        self.refresh_interval_row.setObjectName(u"refresh_interval_row")
        self.refresh_interval_row_layout = QGridLayout(self.refresh_interval_row)
        self.refresh_interval_row_layout.setObjectName(u"refresh_interval_row_layout")
        self.refresh_interval_row_layout.setHorizontalSpacing(12)
        self.refresh_interval_row_layout.setVerticalSpacing(5)
        self.refresh_interval_row_layout.setContentsMargins(0, 0, 0, 0)
        self.label_interval = QLabel(self.refresh_interval_row)
        self.label_interval.setObjectName(u"label_interval")
        self.label_interval.setProperty(u"settingTitle", True)
        self.label_interval.setMinimumHeight(28)
        self.label_interval.setMaximumHeight(28)

        self.refresh_interval_row_layout.addWidget(self.label_interval, 0, 0, 1, 1)

        self.sb_interval = QSpinBox(self.refresh_interval_row)
        self.sb_interval.setObjectName(u"sb_interval")
        self.sb_interval.setMinimum(1)
        self.sb_interval.setMaximum(60)
        self.sb_interval.setMinimumSize(QSize(100, 28))
        self.sb_interval.setMaximumSize(QSize(100, 28))

        self.refresh_interval_row_layout.addWidget(self.sb_interval, 0, 1, 1, 1, Qt.AlignmentFlag.AlignRight|Qt.AlignmentFlag.AlignVCenter)


        self.gb_data_settingLayout.addWidget(self.refresh_interval_row)

        self.chart_enabled_row = QWidget(self.gb_data_setting)
        self.chart_enabled_row.setObjectName(u"chart_enabled_row")
        self.chart_enabled_layout = QGridLayout(self.chart_enabled_row)
        self.chart_enabled_layout.setObjectName(u"chart_enabled_layout")
        self.chart_enabled_layout.setHorizontalSpacing(10)
        self.chart_enabled_layout.setVerticalSpacing(5)
        self.chart_enabled_layout.setContentsMargins(0, 0, 0, 0)
        self.chart_enabled_title = QLabel(self.chart_enabled_row)
        self.chart_enabled_title.setObjectName(u"chart_enabled_title")
        self.chart_enabled_title.setProperty(u"settingTitle", True)
        self.chart_enabled_title.setMinimumHeight(28)
        self.chart_enabled_title.setMaximumHeight(28)

        self.chart_enabled_layout.addWidget(self.chart_enabled_title, 0, 0, 1, 1)

        self.cb_chart_enabled = ToggleSwitch(self.chart_enabled_row)
        self.cb_chart_enabled.setObjectName(u"cb_chart_enabled")

        self.chart_enabled_layout.addWidget(self.cb_chart_enabled, 0, 1, 1, 1, Qt.AlignmentFlag.AlignRight|Qt.AlignmentFlag.AlignVCenter)


        self.gb_data_settingLayout.addWidget(self.chart_enabled_row)


        self.dataContentLayout.addWidget(self.gb_data_setting)

        self.gb_data = QGroupBox(self.data_content)
        self.gb_data.setObjectName(u"gb_data")
        self.gb_data.setAlignment(Qt.AlignmentFlag.AlignLeft)
        sizePolicy1.setHeightForWidth(self.gb_data.sizePolicy().hasHeightForWidth())
        self.gb_data.setSizePolicy(sizePolicy1)
        self.gb_data.setFlat(False)
        self.gb_dataLayout = QVBoxLayout(self.gb_data)
        self.gb_dataLayout.setSpacing(10)
        self.gb_dataLayout.setObjectName(u"gb_dataLayout")
        self.gb_dataLayout.setContentsMargins(10, 15, 10, 10)
        self.float_metric_pool = MetricPoolWidget(self.gb_data)
        self.float_metric_pool.setObjectName(u"float_metric_pool")

        self.gb_dataLayout.addWidget(self.float_metric_pool)

        self.cb_head_row = QWidget(self.gb_data)
        self.cb_head_row.setObjectName(u"cb_head_row")
        sizePolicy2 = QSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Maximum)
        sizePolicy2.setHorizontalStretch(0)
        sizePolicy2.setVerticalStretch(0)
        sizePolicy2.setHeightForWidth(self.cb_head_row.sizePolicy().hasHeightForWidth())
        self.cb_head_row.setSizePolicy(sizePolicy2)
        self.cb_head_row_layout = QGridLayout(self.cb_head_row)
        self.cb_head_row_layout.setSpacing(5)
        self.cb_head_row_layout.setObjectName(u"cb_head_row_layout")
        self.cb_head_row_layout.setHorizontalSpacing(12)
        self.cb_head_row_layout.setContentsMargins(0, 0, 0, 0)
        self.cb_head_title = QLabel(self.cb_head_row)
        self.cb_head_title.setObjectName(u"cb_head_title")
        self.cb_head_title.setMinimumSize(QSize(0, 28))
        self.cb_head_title.setMaximumSize(QSize(16777215, 28))
        self.cb_head_title.setProperty(u"settingTitle", True)

        self.cb_head_row_layout.addWidget(self.cb_head_title, 0, 0, 1, 1)

        self.cb_head = ToggleSwitch(self.cb_head_row)
        self.cb_head.setObjectName(u"cb_head")
        self.cb_head.setMinimumSize(QSize(44, 26))
        self.cb_head.setMaximumSize(QSize(44, 26))

        self.cb_head_row_layout.addWidget(self.cb_head, 0, 1, 1, 1, Qt.AlignmentFlag.AlignRight|Qt.AlignmentFlag.AlignVCenter)


        self.gb_dataLayout.addWidget(self.cb_head_row)


        self.dataContentLayout.addWidget(self.gb_data)

        self.gb_metric_options = QGroupBox(self.data_content)
        self.gb_metric_options.setObjectName(u"gb_metric_options")
        self.gb_metric_options.setFlat(False)
        self.metric_options_layout = QVBoxLayout(self.gb_metric_options)
        self.metric_options_layout.setSpacing(10)
        self.metric_options_layout.setObjectName(u"metric_options_layout")
        self.metric_options_layout.setContentsMargins(10, 15, 10, 10)
        self.cmb_name_length_row = QWidget(self.gb_metric_options)
        self.cmb_name_length_row.setObjectName(u"cmb_name_length_row")
        sizePolicy3 = QSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Fixed)
        sizePolicy3.setHorizontalStretch(0)
        sizePolicy3.setVerticalStretch(0)
        sizePolicy3.setHeightForWidth(self.cmb_name_length_row.sizePolicy().hasHeightForWidth())
        self.cmb_name_length_row.setSizePolicy(sizePolicy3)
        self.cmb_name_length_row_layout = QGridLayout(self.cmb_name_length_row)
        self.cmb_name_length_row_layout.setSpacing(5)
        self.cmb_name_length_row_layout.setObjectName(u"cmb_name_length_row_layout")
        self.cmb_name_length_row_layout.setHorizontalSpacing(12)
        self.cmb_name_length_row_layout.setContentsMargins(0, 0, 0, 0)
        self.cmb_name_length_title = QLabel(self.cmb_name_length_row)
        self.cmb_name_length_title.setObjectName(u"cmb_name_length_title")
        self.cmb_name_length_title.setProperty(u"settingTitle", True)
        self.cmb_name_length_title.setMinimumSize(QSize(0, 28))
        self.cmb_name_length_title.setMaximumSize(QSize(16777215, 28))

        self.cmb_name_length_row_layout.addWidget(self.cmb_name_length_title, 0, 0, 1, 1)

        self.cmb_name_length = QComboBox(self.cmb_name_length_row)
        self.cmb_name_length.addItem("")
        self.cmb_name_length.addItem("")
        self.cmb_name_length.addItem("")
        self.cmb_name_length.addItem("")
        self.cmb_name_length.addItem("")
        self.cmb_name_length.addItem("")
        self.cmb_name_length.setObjectName(u"cmb_name_length")
        self.cmb_name_length.setMinimumSize(QSize(110, 28))
        self.cmb_name_length.setMaximumSize(QSize(110, 28))

        self.cmb_name_length_row_layout.addWidget(self.cmb_name_length, 0, 1, 1, 1, Qt.AlignmentFlag.AlignRight|Qt.AlignmentFlag.AlignVCenter)


        self.metric_options_layout.addWidget(self.cmb_name_length_row)

        self.cb_code_visible_row = QWidget(self.gb_metric_options)
        self.cb_code_visible_row.setObjectName(u"cb_code_visible_row")
        sizePolicy3.setHeightForWidth(self.cb_code_visible_row.sizePolicy().hasHeightForWidth())
        self.cb_code_visible_row.setSizePolicy(sizePolicy3)
        self.cb_code_visible_row_layout = QGridLayout(self.cb_code_visible_row)
        self.cb_code_visible_row_layout.setSpacing(5)
        self.cb_code_visible_row_layout.setObjectName(u"cb_code_visible_row_layout")
        self.cb_code_visible_row_layout.setHorizontalSpacing(12)
        self.cb_code_visible_row_layout.setContentsMargins(0, 0, 0, 0)
        self.cb_code_visible_title = QLabel(self.cb_code_visible_row)
        self.cb_code_visible_title.setObjectName(u"cb_code_visible_title")
        self.cb_code_visible_title.setProperty(u"settingTitle", True)
        self.cb_code_visible_title.setMinimumSize(QSize(0, 28))
        self.cb_code_visible_title.setMaximumSize(QSize(16777215, 28))

        self.cb_code_visible_row_layout.addWidget(self.cb_code_visible_title, 0, 0, 1, 1)

        self.cb_code_visible = ToggleSwitch(self.cb_code_visible_row)
        self.cb_code_visible.setObjectName(u"cb_code_visible")
        self.cb_code_visible.setMinimumSize(QSize(44, 26))
        self.cb_code_visible.setMaximumSize(QSize(44, 26))

        self.cb_code_visible_row_layout.addWidget(self.cb_code_visible, 0, 1, 1, 1, Qt.AlignmentFlag.AlignRight|Qt.AlignmentFlag.AlignVCenter)


        self.metric_options_layout.addWidget(self.cb_code_visible_row)

        self.cb_type_visible_row = QWidget(self.gb_metric_options)
        self.cb_type_visible_row.setObjectName(u"cb_type_visible_row")
        sizePolicy3.setHeightForWidth(self.cb_type_visible_row.sizePolicy().hasHeightForWidth())
        self.cb_type_visible_row.setSizePolicy(sizePolicy3)
        self.cb_type_visible_row_layout = QGridLayout(self.cb_type_visible_row)
        self.cb_type_visible_row_layout.setSpacing(5)
        self.cb_type_visible_row_layout.setObjectName(u"cb_type_visible_row_layout")
        self.cb_type_visible_row_layout.setHorizontalSpacing(12)
        self.cb_type_visible_row_layout.setContentsMargins(0, 0, 0, 0)
        self.cb_type_visible_title = QLabel(self.cb_type_visible_row)
        self.cb_type_visible_title.setObjectName(u"cb_type_visible_title")
        self.cb_type_visible_title.setProperty(u"settingTitle", True)
        self.cb_type_visible_title.setMinimumSize(QSize(0, 28))
        self.cb_type_visible_title.setMaximumSize(QSize(16777215, 28))

        self.cb_type_visible_row_layout.addWidget(self.cb_type_visible_title, 0, 0, 1, 1)

        self.cb_type_visible = ToggleSwitch(self.cb_type_visible_row)
        self.cb_type_visible.setObjectName(u"cb_type_visible")
        self.cb_type_visible.setMinimumSize(QSize(44, 26))
        self.cb_type_visible.setMaximumSize(QSize(44, 26))

        self.cb_type_visible_row_layout.addWidget(self.cb_type_visible, 0, 1, 1, 1, Qt.AlignmentFlag.AlignRight|Qt.AlignmentFlag.AlignVCenter)


        self.metric_options_layout.addWidget(self.cb_type_visible_row)

        self.cmb_unit_mode_row = QWidget(self.gb_metric_options)
        self.cmb_unit_mode_row.setObjectName(u"cmb_unit_mode_row")
        sizePolicy3.setHeightForWidth(self.cmb_unit_mode_row.sizePolicy().hasHeightForWidth())
        self.cmb_unit_mode_row.setSizePolicy(sizePolicy3)
        self.cmb_unit_mode_row_layout = QGridLayout(self.cmb_unit_mode_row)
        self.cmb_unit_mode_row_layout.setSpacing(5)
        self.cmb_unit_mode_row_layout.setObjectName(u"cmb_unit_mode_row_layout")
        self.cmb_unit_mode_row_layout.setHorizontalSpacing(12)
        self.cmb_unit_mode_row_layout.setContentsMargins(0, 0, 0, 0)
        self.cmb_unit_mode_title = QLabel(self.cmb_unit_mode_row)
        self.cmb_unit_mode_title.setObjectName(u"cmb_unit_mode_title")
        self.cmb_unit_mode_title.setProperty(u"settingTitle", True)
        self.cmb_unit_mode_title.setMinimumSize(QSize(0, 28))
        self.cmb_unit_mode_title.setMaximumSize(QSize(16777215, 28))

        self.cmb_unit_mode_row_layout.addWidget(self.cmb_unit_mode_title, 0, 0, 1, 1)

        self.cmb_unit_mode = QComboBox(self.cmb_unit_mode_row)
        self.cmb_unit_mode.addItem("")
        self.cmb_unit_mode.addItem("")
        self.cmb_unit_mode.addItem("")
        self.cmb_unit_mode.setObjectName(u"cmb_unit_mode")
        self.cmb_unit_mode.setMinimumSize(QSize(110, 28))
        self.cmb_unit_mode.setMaximumSize(QSize(16777215, 28))
        self.cmb_unit_mode.setSizeAdjustPolicy(QComboBox.SizeAdjustPolicy.AdjustToContents)

        self.cmb_unit_mode_row_layout.addWidget(self.cmb_unit_mode, 0, 1, 1, 1, Qt.AlignmentFlag.AlignRight|Qt.AlignmentFlag.AlignVCenter)


        self.metric_options_layout.addWidget(self.cmb_unit_mode_row)

        self.average_period_row = QWidget(self.gb_metric_options)
        self.average_period_row.setObjectName(u"average_period_row")
        self.average_period_layout = QGridLayout(self.average_period_row)
        self.average_period_layout.setObjectName(u"average_period_layout")
        self.average_period_layout.setHorizontalSpacing(12)
        self.average_period_layout.setVerticalSpacing(5)
        self.average_period_layout.setContentsMargins(0, 0, 0, 0)
        self.average_period_title = QLabel(self.average_period_row)
        self.average_period_title.setObjectName(u"average_period_title")
        self.average_period_title.setProperty(u"settingTitle", True)
        self.average_period_title.setMinimumHeight(28)
        self.average_period_title.setMaximumHeight(28)

        self.average_period_layout.addWidget(self.average_period_title, 0, 0, 1, 1)

        self.cmb_average_period = QComboBox(self.average_period_row)
        self.cmb_average_period.addItem("")
        self.cmb_average_period.addItem("")
        self.cmb_average_period.addItem("")
        self.cmb_average_period.addItem("")
        self.cmb_average_period.addItem("")
        self.cmb_average_period.addItem("")
        self.cmb_average_period.setObjectName(u"cmb_average_period")
        self.cmb_average_period.setMinimumSize(QSize(110, 28))
        self.cmb_average_period.setMaximumSize(QSize(110, 28))

        self.average_period_layout.addWidget(self.cmb_average_period, 0, 1, 1, 1, Qt.AlignmentFlag.AlignRight|Qt.AlignmentFlag.AlignVCenter)


        self.metric_options_layout.addWidget(self.average_period_row)

        self.mini_chart_options = QWidget(self.gb_metric_options)
        self.mini_chart_options.setObjectName(u"mini_chart_options")
        self.mini_chart_layout = QVBoxLayout(self.mini_chart_options)
        self.mini_chart_layout.setSpacing(10)
        self.mini_chart_layout.setObjectName(u"mini_chart_layout")
        self.mini_chart_layout.setContentsMargins(0, 0, 0, 0)
        self.mini_chart_title = QLabel(self.mini_chart_options)
        self.mini_chart_title.setObjectName(u"mini_chart_title")
        self.mini_chart_title.setProperty(u"settingTitle", True)
        self.mini_chart_title.setMinimumHeight(28)
        self.mini_chart_title.setMaximumHeight(28)

        self.mini_chart_layout.addWidget(self.mini_chart_title)

        self.mini_chart_types_layout = QHBoxLayout()
        self.mini_chart_types_layout.setSpacing(8)
        self.mini_chart_types_layout.setObjectName(u"mini_chart_types_layout")
        self.btn_mini_kline = MiniChartOption(self.mini_chart_options)
        self.btn_mini_kline.setObjectName(u"btn_mini_kline")
        self.btn_mini_kline.setCheckable(True)
        self.btn_mini_kline.setAutoDefault(False)
        self.btn_mini_kline.setProperty(u"miniChartOption", True)
        sizePolicy4 = QSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Fixed)
        sizePolicy4.setHorizontalStretch(1)
        sizePolicy4.setVerticalStretch(0)
        sizePolicy4.setHeightForWidth(self.btn_mini_kline.sizePolicy().hasHeightForWidth())
        self.btn_mini_kline.setSizePolicy(sizePolicy4)
        self.btn_mini_kline.setMinimumSize(QSize(0, 112))
        self.btn_mini_kline.setMaximumSize(QSize(16777215, 112))

        self.mini_chart_types_layout.addWidget(self.btn_mini_kline)

        self.btn_mini_trend = MiniChartOption(self.mini_chart_options)
        self.btn_mini_trend.setObjectName(u"btn_mini_trend")
        self.btn_mini_trend.setCheckable(True)
        self.btn_mini_trend.setAutoDefault(False)
        self.btn_mini_trend.setProperty(u"miniChartOption", True)
        sizePolicy4.setHeightForWidth(self.btn_mini_trend.sizePolicy().hasHeightForWidth())
        self.btn_mini_trend.setSizePolicy(sizePolicy4)
        self.btn_mini_trend.setMinimumSize(QSize(0, 112))
        self.btn_mini_trend.setMaximumSize(QSize(16777215, 112))

        self.mini_chart_types_layout.addWidget(self.btn_mini_trend)

        self.btn_mini_amplitude = MiniChartOption(self.mini_chart_options)
        self.btn_mini_amplitude.setObjectName(u"btn_mini_amplitude")
        self.btn_mini_amplitude.setCheckable(True)
        self.btn_mini_amplitude.setAutoDefault(False)
        self.btn_mini_amplitude.setProperty(u"miniChartOption", True)
        sizePolicy4.setHeightForWidth(self.btn_mini_amplitude.sizePolicy().hasHeightForWidth())
        self.btn_mini_amplitude.setSizePolicy(sizePolicy4)
        self.btn_mini_amplitude.setMinimumSize(QSize(0, 112))
        self.btn_mini_amplitude.setMaximumSize(QSize(16777215, 112))

        self.mini_chart_types_layout.addWidget(self.btn_mini_amplitude)


        self.mini_chart_layout.addLayout(self.mini_chart_types_layout)


        self.metric_options_layout.addWidget(self.mini_chart_options)


        self.dataContentLayout.addWidget(self.gb_metric_options)

        self.dataBottomSpacer = QSpacerItem(0, 0, QSizePolicy.Policy.Minimum, QSizePolicy.Policy.Expanding)

        self.dataContentLayout.addItem(self.dataBottomSpacer)

        self.data_scroll.setWidget(self.data_content)

        self.dataPageLayout.addWidget(self.data_scroll)

        self.settings_pages.addWidget(self.data)
        self.general = QWidget()
        self.general.setObjectName(u"general")
        self.generalPageLayout = QVBoxLayout(self.general)
        self.generalPageLayout.setSpacing(0)
        self.generalPageLayout.setObjectName(u"generalPageLayout")
        self.generalPageLayout.setContentsMargins(0, 0, 0, 0)
        self.general_scroll = QScrollArea(self.general)
        self.general_scroll.setObjectName(u"general_scroll")
        self.general_scroll.setFrameShape(QFrame.Shape.NoFrame)
        self.general_scroll.setWidgetResizable(True)
        self.general_scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.general_content = QWidget()
        self.general_content.setObjectName(u"general_content")
        self.generalContentLayout = QVBoxLayout(self.general_content)
        self.generalContentLayout.setSpacing(14)
        self.generalContentLayout.setObjectName(u"generalContentLayout")
        self.generalContentLayout.setContentsMargins(20, 20, 20, 20)
        self.general_title = QLabel(self.general_content)
        self.general_title.setObjectName(u"general_title")
        self.general_title.setMinimumSize(QSize(0, 30))
        self.general_title.setMaximumSize(QSize(16777215, 30))

        self.generalContentLayout.addWidget(self.general_title)

        self.cb_auto_start_row = QWidget(self.general_content)
        self.cb_auto_start_row.setObjectName(u"cb_auto_start_row")
        sizePolicy2.setHeightForWidth(self.cb_auto_start_row.sizePolicy().hasHeightForWidth())
        self.cb_auto_start_row.setSizePolicy(sizePolicy2)
        self.cb_auto_start_row_layout = QGridLayout(self.cb_auto_start_row)
        self.cb_auto_start_row_layout.setSpacing(5)
        self.cb_auto_start_row_layout.setObjectName(u"cb_auto_start_row_layout")
        self.cb_auto_start_row_layout.setHorizontalSpacing(12)
        self.cb_auto_start_row_layout.setContentsMargins(14, 0, 14, 0)
        self.cb_auto_start_title = QLabel(self.cb_auto_start_row)
        self.cb_auto_start_title.setObjectName(u"cb_auto_start_title")
        self.cb_auto_start_title.setMinimumSize(QSize(0, 28))
        self.cb_auto_start_title.setMaximumSize(QSize(16777215, 28))
        self.cb_auto_start_title.setProperty(u"settingTitle", True)

        self.cb_auto_start_row_layout.addWidget(self.cb_auto_start_title, 0, 0, 1, 1)

        self.cb_auto_start = ToggleSwitch(self.cb_auto_start_row)
        self.cb_auto_start.setObjectName(u"cb_auto_start")
        self.cb_auto_start.setMinimumSize(QSize(44, 26))
        self.cb_auto_start.setMaximumSize(QSize(44, 26))

        self.cb_auto_start_row_layout.addWidget(self.cb_auto_start, 0, 1, 1, 1, Qt.AlignmentFlag.AlignRight|Qt.AlignmentFlag.AlignVCenter)


        self.generalContentLayout.addWidget(self.cb_auto_start_row)

        self.gb_fcn = QGroupBox(self.general_content)
        self.gb_fcn.setObjectName(u"gb_fcn")
        self.gb_fcn.setAlignment(Qt.AlignmentFlag.AlignLeft)
        sizePolicy1.setHeightForWidth(self.gb_fcn.sizePolicy().hasHeightForWidth())
        self.gb_fcn.setSizePolicy(sizePolicy1)
        self.gb_fcn.setFlat(False)
        self.gb_fcnLayout = QVBoxLayout(self.gb_fcn)
        self.gb_fcnLayout.setSpacing(10)
        self.gb_fcnLayout.setObjectName(u"gb_fcnLayout")
        self.gb_fcnLayout.setContentsMargins(10, 15, 10, 10)
        self.cb_grid_row = QWidget(self.gb_fcn)
        self.cb_grid_row.setObjectName(u"cb_grid_row")
        sizePolicy2.setHeightForWidth(self.cb_grid_row.sizePolicy().hasHeightForWidth())
        self.cb_grid_row.setSizePolicy(sizePolicy2)
        self.cb_grid_row_layout = QGridLayout(self.cb_grid_row)
        self.cb_grid_row_layout.setSpacing(5)
        self.cb_grid_row_layout.setObjectName(u"cb_grid_row_layout")
        self.cb_grid_row_layout.setHorizontalSpacing(12)
        self.cb_grid_row_layout.setContentsMargins(0, 0, 0, 0)
        self.cb_grid_title = QLabel(self.cb_grid_row)
        self.cb_grid_title.setObjectName(u"cb_grid_title")
        self.cb_grid_title.setMinimumSize(QSize(0, 28))
        self.cb_grid_title.setMaximumSize(QSize(16777215, 28))
        self.cb_grid_title.setProperty(u"settingTitle", True)

        self.cb_grid_row_layout.addWidget(self.cb_grid_title, 0, 0, 1, 1)

        self.cb_grid = ToggleSwitch(self.cb_grid_row)
        self.cb_grid.setObjectName(u"cb_grid")
        self.cb_grid.setMinimumSize(QSize(44, 26))
        self.cb_grid.setMaximumSize(QSize(44, 26))

        self.cb_grid_row_layout.addWidget(self.cb_grid, 0, 1, 1, 1, Qt.AlignmentFlag.AlignRight|Qt.AlignmentFlag.AlignVCenter)


        self.gb_fcnLayout.addWidget(self.cb_grid_row)

        self.cb_float_on_top_row = QWidget(self.gb_fcn)
        self.cb_float_on_top_row.setObjectName(u"cb_float_on_top_row")
        sizePolicy2.setHeightForWidth(self.cb_float_on_top_row.sizePolicy().hasHeightForWidth())
        self.cb_float_on_top_row.setSizePolicy(sizePolicy2)
        self.cb_float_on_top_row_layout = QGridLayout(self.cb_float_on_top_row)
        self.cb_float_on_top_row_layout.setSpacing(5)
        self.cb_float_on_top_row_layout.setObjectName(u"cb_float_on_top_row_layout")
        self.cb_float_on_top_row_layout.setHorizontalSpacing(12)
        self.cb_float_on_top_row_layout.setContentsMargins(0, 0, 0, 0)
        self.cb_float_on_top_title = QLabel(self.cb_float_on_top_row)
        self.cb_float_on_top_title.setObjectName(u"cb_float_on_top_title")
        self.cb_float_on_top_title.setMinimumSize(QSize(0, 28))
        self.cb_float_on_top_title.setMaximumSize(QSize(16777215, 28))
        self.cb_float_on_top_title.setProperty(u"settingTitle", True)

        self.cb_float_on_top_row_layout.addWidget(self.cb_float_on_top_title, 0, 0, 1, 1)

        self.cb_float_on_top = ToggleSwitch(self.cb_float_on_top_row)
        self.cb_float_on_top.setObjectName(u"cb_float_on_top")
        self.cb_float_on_top.setChecked(True)
        self.cb_float_on_top.setMinimumSize(QSize(44, 26))
        self.cb_float_on_top.setMaximumSize(QSize(44, 26))

        self.cb_float_on_top_row_layout.addWidget(self.cb_float_on_top, 0, 1, 1, 1, Qt.AlignmentFlag.AlignRight|Qt.AlignmentFlag.AlignVCenter)


        self.gb_fcnLayout.addWidget(self.cb_float_on_top_row)

        self.cb_force_top_row = QWidget(self.gb_fcn)
        self.cb_force_top_row.setObjectName(u"cb_force_top_row")
        sizePolicy2.setHeightForWidth(self.cb_force_top_row.sizePolicy().hasHeightForWidth())
        self.cb_force_top_row.setSizePolicy(sizePolicy2)
        self.cb_force_top_row_layout = QGridLayout(self.cb_force_top_row)
        self.cb_force_top_row_layout.setSpacing(5)
        self.cb_force_top_row_layout.setObjectName(u"cb_force_top_row_layout")
        self.cb_force_top_row_layout.setHorizontalSpacing(12)
        self.cb_force_top_row_layout.setContentsMargins(0, 0, 0, 0)
        self.cb_force_top_title = QLabel(self.cb_force_top_row)
        self.cb_force_top_title.setObjectName(u"cb_force_top_title")
        self.cb_force_top_title.setMinimumSize(QSize(0, 28))
        self.cb_force_top_title.setMaximumSize(QSize(16777215, 28))
        self.cb_force_top_title.setProperty(u"settingTitle", True)

        self.cb_force_top_row_layout.addWidget(self.cb_force_top_title, 0, 0, 1, 1)

        self.cb_force_top = ToggleSwitch(self.cb_force_top_row)
        self.cb_force_top.setObjectName(u"cb_force_top")
        self.cb_force_top.setMinimumSize(QSize(44, 26))
        self.cb_force_top.setMaximumSize(QSize(44, 26))

        self.cb_force_top_row_layout.addWidget(self.cb_force_top, 0, 1, 1, 1, Qt.AlignmentFlag.AlignRight|Qt.AlignmentFlag.AlignVCenter)


        self.gb_fcnLayout.addWidget(self.cb_force_top_row)

        self.cb_click_through_row = QWidget(self.gb_fcn)
        self.cb_click_through_row.setObjectName(u"cb_click_through_row")
        sizePolicy2.setHeightForWidth(self.cb_click_through_row.sizePolicy().hasHeightForWidth())
        self.cb_click_through_row.setSizePolicy(sizePolicy2)
        self.cb_click_through_row_layout = QGridLayout(self.cb_click_through_row)
        self.cb_click_through_row_layout.setSpacing(5)
        self.cb_click_through_row_layout.setObjectName(u"cb_click_through_row_layout")
        self.cb_click_through_row_layout.setHorizontalSpacing(12)
        self.cb_click_through_row_layout.setContentsMargins(0, 0, 0, 0)
        self.cb_click_through_title = QLabel(self.cb_click_through_row)
        self.cb_click_through_title.setObjectName(u"cb_click_through_title")
        self.cb_click_through_title.setMinimumSize(QSize(0, 28))
        self.cb_click_through_title.setMaximumSize(QSize(16777215, 28))
        self.cb_click_through_title.setProperty(u"settingTitle", True)

        self.cb_click_through_row_layout.addWidget(self.cb_click_through_title, 0, 0, 1, 1)

        self.cb_click_through = ToggleSwitch(self.cb_click_through_row)
        self.cb_click_through.setObjectName(u"cb_click_through")
        self.cb_click_through.setMinimumSize(QSize(44, 26))
        self.cb_click_through.setMaximumSize(QSize(44, 26))

        self.cb_click_through_row_layout.addWidget(self.cb_click_through, 0, 1, 1, 1, Qt.AlignmentFlag.AlignRight|Qt.AlignmentFlag.AlignVCenter)


        self.gb_fcnLayout.addWidget(self.cb_click_through_row)

        self.cb_boundary_check_row = QWidget(self.gb_fcn)
        self.cb_boundary_check_row.setObjectName(u"cb_boundary_check_row")
        sizePolicy2.setHeightForWidth(self.cb_boundary_check_row.sizePolicy().hasHeightForWidth())
        self.cb_boundary_check_row.setSizePolicy(sizePolicy2)
        self.cb_boundary_check_row_layout = QGridLayout(self.cb_boundary_check_row)
        self.cb_boundary_check_row_layout.setSpacing(5)
        self.cb_boundary_check_row_layout.setObjectName(u"cb_boundary_check_row_layout")
        self.cb_boundary_check_row_layout.setHorizontalSpacing(12)
        self.cb_boundary_check_row_layout.setContentsMargins(0, 0, 0, 0)
        self.cb_boundary_check_title = QLabel(self.cb_boundary_check_row)
        self.cb_boundary_check_title.setObjectName(u"cb_boundary_check_title")
        self.cb_boundary_check_title.setMinimumSize(QSize(0, 28))
        self.cb_boundary_check_title.setMaximumSize(QSize(16777215, 28))
        self.cb_boundary_check_title.setProperty(u"settingTitle", True)

        self.cb_boundary_check_row_layout.addWidget(self.cb_boundary_check_title, 0, 0, 1, 1)

        self.cb_boundary_check = ToggleSwitch(self.cb_boundary_check_row)
        self.cb_boundary_check.setObjectName(u"cb_boundary_check")
        self.cb_boundary_check.setChecked(False)
        self.cb_boundary_check.setMinimumSize(QSize(44, 26))
        self.cb_boundary_check.setMaximumSize(QSize(44, 26))

        self.cb_boundary_check_row_layout.addWidget(self.cb_boundary_check, 0, 1, 1, 1, Qt.AlignmentFlag.AlignRight|Qt.AlignmentFlag.AlignVCenter)


        self.gb_fcnLayout.addWidget(self.cb_boundary_check_row)

        self.cb_edge_hide_row = QWidget(self.gb_fcn)
        self.cb_edge_hide_row.setObjectName(u"cb_edge_hide_row")
        sizePolicy2.setHeightForWidth(self.cb_edge_hide_row.sizePolicy().hasHeightForWidth())
        self.cb_edge_hide_row.setSizePolicy(sizePolicy2)
        self.cb_edge_hide_row_layout = QGridLayout(self.cb_edge_hide_row)
        self.cb_edge_hide_row_layout.setSpacing(5)
        self.cb_edge_hide_row_layout.setObjectName(u"cb_edge_hide_row_layout")
        self.cb_edge_hide_row_layout.setHorizontalSpacing(12)
        self.cb_edge_hide_row_layout.setContentsMargins(0, 0, 0, 0)
        self.cb_edge_hide_title = QLabel(self.cb_edge_hide_row)
        self.cb_edge_hide_title.setObjectName(u"cb_edge_hide_title")
        self.cb_edge_hide_title.setMinimumSize(QSize(0, 28))
        self.cb_edge_hide_title.setMaximumSize(QSize(16777215, 28))
        self.cb_edge_hide_title.setProperty(u"settingTitle", True)

        self.cb_edge_hide_row_layout.addWidget(self.cb_edge_hide_title, 0, 0, 1, 1)

        self.cb_edge_hide = ToggleSwitch(self.cb_edge_hide_row)
        self.cb_edge_hide.setObjectName(u"cb_edge_hide")
        self.cb_edge_hide.setChecked(False)
        self.cb_edge_hide.setEnabled(False)
        self.cb_edge_hide.setMinimumSize(QSize(44, 26))
        self.cb_edge_hide.setMaximumSize(QSize(44, 26))

        self.cb_edge_hide_row_layout.addWidget(self.cb_edge_hide, 0, 1, 1, 1, Qt.AlignmentFlag.AlignRight|Qt.AlignmentFlag.AlignVCenter)


        self.gb_fcnLayout.addWidget(self.cb_edge_hide_row)


        self.generalContentLayout.addWidget(self.gb_fcn)

        self.float_split_settings = QGroupBox(self.general_content)
        self.float_split_settings.setObjectName(u"float_split_settings")
        self.float_split_settings.setCheckable(True)
        sizePolicy1.setHeightForWidth(self.float_split_settings.sizePolicy().hasHeightForWidth())
        self.float_split_settings.setSizePolicy(sizePolicy1)
        self.float_split_settings.setAlignment(Qt.AlignmentFlag.AlignLeft)
        self.float_split_settings.setFlat(False)
        self.float_split_settings_outer = QVBoxLayout(self.float_split_settings)
        self.float_split_settings_outer.setSpacing(5)
        self.float_split_settings_outer.setObjectName(u"float_split_settings_outer")
        self.float_split_settings_outer.setContentsMargins(10, 15, 10, 10)
        self.float_split_settings_body = QWidget(self.float_split_settings)
        self.float_split_settings_body.setObjectName(u"float_split_settings_body")
        self.float_split_settings_layout = QHBoxLayout(self.float_split_settings_body)
        self.float_split_settings_layout.setSpacing(5)
        self.float_split_settings_layout.setObjectName(u"float_split_settings_layout")
        self.float_split_settings_layout.setContentsMargins(0, 0, 0, 0)
        self.float_split_separator_row = QWidget(self.float_split_settings_body)
        self.float_split_separator_row.setObjectName(u"float_split_separator_row")
        sizePolicy2.setHeightForWidth(self.float_split_separator_row.sizePolicy().hasHeightForWidth())
        self.float_split_separator_row.setSizePolicy(sizePolicy2)
        self.float_split_separator_row_layout = QGridLayout(self.float_split_separator_row)
        self.float_split_separator_row_layout.setSpacing(5)
        self.float_split_separator_row_layout.setObjectName(u"float_split_separator_row_layout")
        self.float_split_separator_row_layout.setHorizontalSpacing(12)
        self.float_split_separator_row_layout.setContentsMargins(0, 0, 0, 0)
        self.float_split_separator_title = QLabel(self.float_split_separator_row)
        self.float_split_separator_title.setObjectName(u"float_split_separator_title")
        self.float_split_separator_title.setMinimumSize(QSize(0, 28))
        self.float_split_separator_title.setMaximumSize(QSize(16777215, 28))
        self.float_split_separator_title.setProperty(u"settingTitle", True)

        self.float_split_separator_row_layout.addWidget(self.float_split_separator_title, 0, 0, 1, 1)

        self.float_split_separator = ToggleSwitch(self.float_split_separator_row)
        self.float_split_separator.setObjectName(u"float_split_separator")
        self.float_split_separator.setMinimumSize(QSize(44, 26))
        self.float_split_separator.setMaximumSize(QSize(44, 26))

        self.float_split_separator_row_layout.addWidget(self.float_split_separator, 0, 1, 1, 1, Qt.AlignmentFlag.AlignRight|Qt.AlignmentFlag.AlignVCenter)


        self.float_split_settings_layout.addWidget(self.float_split_separator_row)


        self.float_split_settings_outer.addWidget(self.float_split_settings_body)


        self.generalContentLayout.addWidget(self.float_split_settings)

        self.float_row_settings = QGroupBox(self.general_content)
        self.float_row_settings.setObjectName(u"float_row_settings")
        self.float_row_settings.setCheckable(True)
        sizePolicy1.setHeightForWidth(self.float_row_settings.sizePolicy().hasHeightForWidth())
        self.float_row_settings.setSizePolicy(sizePolicy1)
        self.float_row_settings.setAlignment(Qt.AlignmentFlag.AlignLeft)
        self.float_row_settings.setFlat(False)
        self.float_row_settings_outer = QVBoxLayout(self.float_row_settings)
        self.float_row_settings_outer.setSpacing(5)
        self.float_row_settings_outer.setObjectName(u"float_row_settings_outer")
        self.float_row_settings_outer.setContentsMargins(10, 15, 10, 10)
        self.float_row_settings_body = QWidget(self.float_row_settings)
        self.float_row_settings_body.setObjectName(u"float_row_settings_body")
        self.float_row_settings_layout = QGridLayout(self.float_row_settings_body)
        self.float_row_settings_layout.setSpacing(10)
        self.float_row_settings_layout.setObjectName(u"float_row_settings_layout")
        self.float_row_settings_layout.setContentsMargins(0, 0, 0, 0)
        self.float_row_settings_layout_label_0 = QLabel(self.float_row_settings_body)
        self.float_row_settings_layout_label_0.setObjectName(u"float_row_settings_layout_label_0")
        self.float_row_settings_layout_label_0.setMinimumSize(QSize(0, 28))
        self.float_row_settings_layout_label_0.setMaximumSize(QSize(16777215, 28))
        self.float_row_settings_layout_label_0.setProperty(u"settingTitle", True)

        self.float_row_settings_layout.addWidget(self.float_row_settings_layout_label_0, 0, 0, 1, 1)

        self.float_max_rows = QSpinBox(self.float_row_settings_body)
        self.float_max_rows.setObjectName(u"float_max_rows")
        self.float_max_rows.setMinimum(1)
        self.float_max_rows.setValue(3)
        self.float_max_rows.setMinimumSize(QSize(100, 28))
        self.float_max_rows.setMaximumSize(QSize(100, 28))
        self.float_max_rows.setMaximum(20)

        self.float_row_settings_layout.addWidget(self.float_max_rows, 0, 1, 1, 1, Qt.AlignmentFlag.AlignRight|Qt.AlignmentFlag.AlignVCenter)

        self.float_paging_enabled_row = QWidget(self.float_row_settings_body)
        self.float_paging_enabled_row.setObjectName(u"float_paging_enabled_row")
        sizePolicy3.setHeightForWidth(self.float_paging_enabled_row.sizePolicy().hasHeightForWidth())
        self.float_paging_enabled_row.setSizePolicy(sizePolicy3)
        self.float_paging_enabled_row_layout = QGridLayout(self.float_paging_enabled_row)
        self.float_paging_enabled_row_layout.setSpacing(5)
        self.float_paging_enabled_row_layout.setObjectName(u"float_paging_enabled_row_layout")
        self.float_paging_enabled_row_layout.setHorizontalSpacing(12)
        self.float_paging_enabled_row_layout.setContentsMargins(0, 0, 0, 0)
        self.float_paging_enabled_title = QLabel(self.float_paging_enabled_row)
        self.float_paging_enabled_title.setObjectName(u"float_paging_enabled_title")
        self.float_paging_enabled_title.setProperty(u"settingTitle", True)
        self.float_paging_enabled_title.setMinimumSize(QSize(0, 28))
        self.float_paging_enabled_title.setMaximumSize(QSize(16777215, 28))

        self.float_paging_enabled_row_layout.addWidget(self.float_paging_enabled_title, 0, 0, 1, 1)

        self.float_paging_enabled = ToggleSwitch(self.float_paging_enabled_row)
        self.float_paging_enabled.setObjectName(u"float_paging_enabled")
        self.float_paging_enabled.setMinimumSize(QSize(44, 26))
        self.float_paging_enabled.setMaximumSize(QSize(44, 26))

        self.float_paging_enabled_row_layout.addWidget(self.float_paging_enabled, 0, 1, 1, 1, Qt.AlignmentFlag.AlignRight|Qt.AlignmentFlag.AlignVCenter)


        self.float_row_settings_layout.addWidget(self.float_paging_enabled_row, 1, 0, 1, 2)

        self.float_paging_settings_body = QWidget(self.float_row_settings_body)
        self.float_paging_settings_body.setObjectName(u"float_paging_settings_body")
        self.float_paging_settings_layout = QHBoxLayout(self.float_paging_settings_body)
        self.float_paging_settings_layout.setSpacing(5)
        self.float_paging_settings_layout.setObjectName(u"float_paging_settings_layout")
        self.float_paging_settings_layout.setContentsMargins(0, 0, 0, 0)
        self.float_page_mode = QCheckBox(self.float_paging_settings_body)
        self.float_page_mode.setObjectName(u"float_page_mode")
        self.float_page_mode.setMinimumSize(QSize(140, 28))
        self.float_page_mode.setMaximumSize(QSize(140, 28))
        self.float_page_mode.setProperty(u"settingTitle", True)

        self.float_paging_settings_layout.addWidget(self.float_page_mode)

        self.floatPagingSpacer = QSpacerItem(0, 0, QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Minimum)

        self.float_paging_settings_layout.addItem(self.floatPagingSpacer)

        self.float_paging_settings_layout_label_1 = QLabel(self.float_paging_settings_body)
        self.float_paging_settings_layout_label_1.setObjectName(u"float_paging_settings_layout_label_1")
        self.float_paging_settings_layout_label_1.setMinimumSize(QSize(52, 28))
        self.float_paging_settings_layout_label_1.setMaximumSize(QSize(52, 28))
        self.float_paging_settings_layout_label_1.setProperty(u"settingTitle", True)

        self.float_paging_settings_layout.addWidget(self.float_paging_settings_layout_label_1)

        self.float_page_interval = QSpinBox(self.float_paging_settings_body)
        self.float_page_interval.setObjectName(u"float_page_interval")
        self.float_page_interval.setMinimumSize(QSize(100, 28))
        self.float_page_interval.setMaximumSize(QSize(100, 28))
        self.float_page_interval.setMinimum(1)
        self.float_page_interval.setMaximum(60)
        self.float_page_interval.setValue(5)

        self.float_paging_settings_layout.addWidget(self.float_page_interval, 0, Qt.AlignmentFlag.AlignRight|Qt.AlignmentFlag.AlignVCenter)


        self.float_row_settings_layout.addWidget(self.float_paging_settings_body, 2, 0, 1, 2)


        self.float_row_settings_outer.addWidget(self.float_row_settings_body)


        self.generalContentLayout.addWidget(self.float_row_settings)

        self.gb_scheduled_hide = QGroupBox(self.general_content)
        self.gb_scheduled_hide.setObjectName(u"gb_scheduled_hide")
        self.gb_scheduled_hide.setCheckable(True)
        self.gb_scheduled_hide.setChecked(False)
        sizePolicy1.setHeightForWidth(self.gb_scheduled_hide.sizePolicy().hasHeightForWidth())
        self.gb_scheduled_hide.setSizePolicy(sizePolicy1)
        self.gb_scheduled_hide.setAlignment(Qt.AlignmentFlag.AlignLeft)
        self.gb_scheduled_hide.setFlat(False)
        self.scheduledHideLayout = QVBoxLayout(self.gb_scheduled_hide)
        self.scheduledHideLayout.setSpacing(10)
        self.scheduledHideLayout.setObjectName(u"scheduledHideLayout")
        self.scheduledHideLayout.setContentsMargins(10, 15, 10, 10)
        self.label_hide_status = QLabel(self.gb_scheduled_hide)
        self.label_hide_status.setObjectName(u"label_hide_status")
        self.label_hide_status.setMinimumSize(QSize(310, 18))
        self.label_hide_status.setMaximumSize(QSize(310, 16777215))
        self.label_hide_status.setWordWrap(True)
        self.label_hide_status.setProperty(u"settingDescription", True)
        self.label_hide_status.setAlignment(Qt.AlignmentFlag.AlignLeft|Qt.AlignmentFlag.AlignTop)

        self.scheduledHideLayout.addWidget(self.label_hide_status)

        self.cb_auto_hide_row = QWidget(self.gb_scheduled_hide)
        self.cb_auto_hide_row.setObjectName(u"cb_auto_hide_row")
        sizePolicy2.setHeightForWidth(self.cb_auto_hide_row.sizePolicy().hasHeightForWidth())
        self.cb_auto_hide_row.setSizePolicy(sizePolicy2)
        self.cb_auto_hide_row_layout = QGridLayout(self.cb_auto_hide_row)
        self.cb_auto_hide_row_layout.setSpacing(5)
        self.cb_auto_hide_row_layout.setObjectName(u"cb_auto_hide_row_layout")
        self.cb_auto_hide_row_layout.setHorizontalSpacing(12)
        self.cb_auto_hide_row_layout.setContentsMargins(0, 0, 0, 0)
        self.cb_auto_hide_title = QLabel(self.cb_auto_hide_row)
        self.cb_auto_hide_title.setObjectName(u"cb_auto_hide_title")
        self.cb_auto_hide_title.setMinimumSize(QSize(0, 28))
        self.cb_auto_hide_title.setMaximumSize(QSize(16777215, 28))
        self.cb_auto_hide_title.setProperty(u"settingTitle", True)

        self.cb_auto_hide_row_layout.addWidget(self.cb_auto_hide_title, 0, 0, 1, 1)

        self.cb_auto_hide_description = QLabel(self.cb_auto_hide_row)
        self.cb_auto_hide_description.setObjectName(u"cb_auto_hide_description")
        self.cb_auto_hide_description.setWordWrap(True)
        self.cb_auto_hide_description.setProperty(u"settingDescription", True)
        self.cb_auto_hide_description.setMaximumSize(QSize(310, 16777215))
        self.cb_auto_hide_description.setAlignment(Qt.AlignmentFlag.AlignLeft|Qt.AlignmentFlag.AlignTop)
        self.cb_auto_hide_description.setMinimumSize(QSize(310, 0))

        self.cb_auto_hide_row_layout.addWidget(self.cb_auto_hide_description, 1, 0, 1, 1)

        self.cb_auto_hide = ToggleSwitch(self.cb_auto_hide_row)
        self.cb_auto_hide.setObjectName(u"cb_auto_hide")
        self.cb_auto_hide.setMinimumSize(QSize(44, 26))
        self.cb_auto_hide.setMaximumSize(QSize(44, 26))

        self.cb_auto_hide_row_layout.addWidget(self.cb_auto_hide, 0, 1, 1, 1, Qt.AlignmentFlag.AlignRight|Qt.AlignmentFlag.AlignVCenter)


        self.scheduledHideLayout.addWidget(self.cb_auto_hide_row)

        self.scheduledHideCaptionLayout = QVBoxLayout()
        self.scheduledHideCaptionLayout.setSpacing(5)
        self.scheduledHideCaptionLayout.setObjectName(u"scheduledHideCaptionLayout")
        self.label_scheduled_title = QLabel(self.gb_scheduled_hide)
        self.label_scheduled_title.setObjectName(u"label_scheduled_title")
        self.label_scheduled_title.setProperty(u"settingTitle", True)
        self.label_scheduled_title.setMinimumSize(QSize(0, 28))
        self.label_scheduled_title.setMaximumSize(QSize(16777215, 28))

        self.scheduledHideCaptionLayout.addWidget(self.label_scheduled_title)

        self.label_scheduled_description = QLabel(self.gb_scheduled_hide)
        self.label_scheduled_description.setObjectName(u"label_scheduled_description")
        self.label_scheduled_description.setProperty(u"settingDescription", True)
        self.label_scheduled_description.setWordWrap(True)
        self.label_scheduled_description.setMinimumSize(QSize(310, 0))
        self.label_scheduled_description.setMaximumSize(QSize(310, 16777215))

        self.scheduledHideCaptionLayout.addWidget(self.label_scheduled_description)


        self.scheduledHideLayout.addLayout(self.scheduledHideCaptionLayout)

        self.scheduledHideControls = QHBoxLayout()
        self.scheduledHideControls.setSpacing(10)
        self.scheduledHideControls.setObjectName(u"scheduledHideControls")
        self.scheduledHideEntryLayout = QVBoxLayout()
        self.scheduledHideEntryLayout.setSpacing(10)
        self.scheduledHideEntryLayout.setObjectName(u"scheduledHideEntryLayout")
        self.scheduledHideEntryLayout.setAlignment(Qt.AlignmentFlag.AlignTop|Qt.AlignmentFlag.AlignLeft)
        self.scheduledHideEntryLayout.setContentsMargins(0, 0, 0, 0)
        self.hide_time_edit = QTimeEdit(self.gb_scheduled_hide)
        self.hide_time_edit.setObjectName(u"hide_time_edit")
        self.hide_time_edit.setTime(QTime(15, 0, 0))
        self.hide_time_edit.setMinimumSize(QSize(110, 28))
        self.hide_time_edit.setMaximumSize(QSize(110, 28))

        self.scheduledHideEntryLayout.addWidget(self.hide_time_edit, 0, Qt.AlignmentFlag.AlignLeft|Qt.AlignmentFlag.AlignVCenter)

        self.btn_add_hide_time = QPushButton(self.gb_scheduled_hide)
        self.btn_add_hide_time.setObjectName(u"btn_add_hide_time")
        self.btn_add_hide_time.setAutoDefault(False)
        self.btn_add_hide_time.setMinimumSize(QSize(110, 28))
        self.btn_add_hide_time.setMaximumSize(QSize(110, 28))

        self.scheduledHideEntryLayout.addWidget(self.btn_add_hide_time, 0, Qt.AlignmentFlag.AlignLeft|Qt.AlignmentFlag.AlignVCenter)


        self.scheduledHideControls.addLayout(self.scheduledHideEntryLayout)

        self.list_hide_times = HideTimeList(self.gb_scheduled_hide)
        self.list_hide_times.setObjectName(u"list_hide_times")
        self.list_hide_times.setFlow(QListView.Flow.TopToBottom)
        self.list_hide_times.setSpacing(0)
        self.list_hide_times.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.list_hide_times.setVerticalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAsNeeded)
        self.list_hide_times.setWrapping(False)
        self.list_hide_times.setMinimumSize(QSize(170, 82))
        self.list_hide_times.setMaximumSize(QSize(170, 82))
        self.list_hide_times.setUniformItemSizes(True)

        self.scheduledHideControls.addWidget(self.list_hide_times, 0, Qt.AlignmentFlag.AlignTop|Qt.AlignmentFlag.AlignLeft)

        self.scheduledHideSpacer = QSpacerItem(0, 0, QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Minimum)

        self.scheduledHideControls.addItem(self.scheduledHideSpacer)


        self.scheduledHideLayout.addLayout(self.scheduledHideControls)


        self.generalContentLayout.addWidget(self.gb_scheduled_hide)

        self.data_directory_settings = QGroupBox(self.general_content)
        self.data_directory_settings.setObjectName(u"data_directory_settings")
        self.data_directory_settings.setFlat(False)
        self.data_directory_settings_outer = QVBoxLayout(self.data_directory_settings)
        self.data_directory_settings_outer.setSpacing(10)
        self.data_directory_settings_outer.setObjectName(u"data_directory_settings_outer")
        self.data_directory_settings_outer.setContentsMargins(10, 15, 10, 10)
        self.data_directory_settings_body = QWidget(self.data_directory_settings)
        self.data_directory_settings_body.setObjectName(u"data_directory_settings_body")
        self.data_directory_settings_layout = QVBoxLayout(self.data_directory_settings_body)
        self.data_directory_settings_layout.setSpacing(10)
        self.data_directory_settings_layout.setObjectName(u"data_directory_settings_layout")
        self.data_directory_settings_layout.setContentsMargins(0, 0, 0, 0)
        self.data_directory_choice_row = QWidget(self.data_directory_settings_body)
        self.data_directory_choice_row.setObjectName(u"data_directory_choice_row")
        sizePolicy3.setHeightForWidth(self.data_directory_choice_row.sizePolicy().hasHeightForWidth())
        self.data_directory_choice_row.setSizePolicy(sizePolicy3)
        self.data_directory_choice_row_layout = QGridLayout(self.data_directory_choice_row)
        self.data_directory_choice_row_layout.setSpacing(5)
        self.data_directory_choice_row_layout.setObjectName(u"data_directory_choice_row_layout")
        self.data_directory_choice_row_layout.setHorizontalSpacing(12)
        self.data_directory_choice_row_layout.setContentsMargins(0, 0, 0, 0)
        self.data_directory_choice_title = QLabel(self.data_directory_choice_row)
        self.data_directory_choice_title.setObjectName(u"data_directory_choice_title")
        self.data_directory_choice_title.setMinimumSize(QSize(0, 28))
        self.data_directory_choice_title.setMaximumSize(QSize(16777215, 28))
        self.data_directory_choice_title.setProperty(u"settingTitle", True)

        self.data_directory_choice_row_layout.addWidget(self.data_directory_choice_title, 0, 0, 1, 1)

        self.data_directory_choice_description = QLabel(self.data_directory_choice_row)
        self.data_directory_choice_description.setObjectName(u"data_directory_choice_description")
        self.data_directory_choice_description.setWordWrap(True)
        self.data_directory_choice_description.setProperty(u"settingDescription", True)
        self.data_directory_choice_description.setMaximumSize(QSize(310, 16777215))
        self.data_directory_choice_description.setAlignment(Qt.AlignmentFlag.AlignLeft|Qt.AlignmentFlag.AlignTop)
        self.data_directory_choice_description.setMinimumSize(QSize(310, 0))

        self.data_directory_choice_row_layout.addWidget(self.data_directory_choice_description, 1, 0, 1, 1)

        self.btn_data_directory = QPushButton(self.data_directory_choice_row)
        self.btn_data_directory.setObjectName(u"btn_data_directory")
        self.btn_data_directory.setAutoDefault(False)
        self.btn_data_directory.setFlat(True)
        self.btn_data_directory.setMinimumSize(QSize(110, 28))
        self.btn_data_directory.setMaximumSize(QSize(110, 28))

        self.data_directory_choice_row_layout.addWidget(self.btn_data_directory, 0, 1, 1, 1, Qt.AlignmentFlag.AlignRight|Qt.AlignmentFlag.AlignVCenter)


        self.data_directory_settings_layout.addWidget(self.data_directory_choice_row)

        self.data_directory = QLineEdit(self.data_directory_settings_body)
        self.data_directory.setObjectName(u"data_directory")
        self.data_directory.setReadOnly(True)

        self.data_directory_settings_layout.addWidget(self.data_directory)

        self.data_directory_status = QLabel(self.data_directory_settings_body)
        self.data_directory_status.setObjectName(u"data_directory_status")
        self.data_directory_status.setWordWrap(True)
        self.data_directory_status.setProperty(u"settingDescription", True)

        self.data_directory_settings_layout.addWidget(self.data_directory_status)

        self.dataDirectoryActionsLayout = QHBoxLayout()
        self.dataDirectoryActionsLayout.setSpacing(10)
        self.dataDirectoryActionsLayout.setObjectName(u"dataDirectoryActionsLayout")
        self.dataDirectoryActionsLayout.setContentsMargins(0, 0, 0, 0)
        self.btn_open_cache_dir = QPushButton(self.data_directory_settings_body)
        self.btn_open_cache_dir.setObjectName(u"btn_open_cache_dir")
        self.btn_open_cache_dir.setAutoDefault(False)
        self.btn_open_cache_dir.setFlat(True)
        self.btn_open_cache_dir.setMinimumSize(QSize(110, 28))
        self.btn_open_cache_dir.setMaximumSize(QSize(110, 28))

        self.dataDirectoryActionsLayout.addWidget(self.btn_open_cache_dir)

        self.btn_clear_cache = QPushButton(self.data_directory_settings_body)
        self.btn_clear_cache.setObjectName(u"btn_clear_cache")
        self.btn_clear_cache.setAutoDefault(False)
        self.btn_clear_cache.setFlat(True)
        self.btn_clear_cache.setMinimumSize(QSize(110, 28))
        self.btn_clear_cache.setMaximumSize(QSize(110, 28))

        self.dataDirectoryActionsLayout.addWidget(self.btn_clear_cache)

        self.dataDirectoryActionsSpacer = QSpacerItem(0, 0, QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Minimum)

        self.dataDirectoryActionsLayout.addItem(self.dataDirectoryActionsSpacer)


        self.data_directory_settings_layout.addLayout(self.dataDirectoryActionsLayout)


        self.data_directory_settings_outer.addWidget(self.data_directory_settings_body)


        self.generalContentLayout.addWidget(self.data_directory_settings)

        self.generalBottomSpacer = QSpacerItem(0, 0, QSizePolicy.Policy.Minimum, QSizePolicy.Policy.Expanding)

        self.generalContentLayout.addItem(self.generalBottomSpacer)

        self.general_scroll.setWidget(self.general_content)

        self.generalPageLayout.addWidget(self.general_scroll)

        self.settings_pages.addWidget(self.general)
        self.shortcuts = QWidget()
        self.shortcuts.setObjectName(u"shortcuts")
        self.shortcutsPageLayout = QVBoxLayout(self.shortcuts)
        self.shortcutsPageLayout.setSpacing(0)
        self.shortcutsPageLayout.setObjectName(u"shortcutsPageLayout")
        self.shortcutsPageLayout.setContentsMargins(0, 0, 0, 0)
        self.shortcuts_scroll = QScrollArea(self.shortcuts)
        self.shortcuts_scroll.setObjectName(u"shortcuts_scroll")
        self.shortcuts_scroll.setFrameShape(QFrame.Shape.NoFrame)
        self.shortcuts_scroll.setWidgetResizable(True)
        self.shortcuts_scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.shortcuts_content = QWidget()
        self.shortcuts_content.setObjectName(u"shortcuts_content")
        self.shortcutsContentLayout = QVBoxLayout(self.shortcuts_content)
        self.shortcutsContentLayout.setSpacing(14)
        self.shortcutsContentLayout.setObjectName(u"shortcutsContentLayout")
        self.shortcutsContentLayout.setContentsMargins(20, 20, 20, 20)
        self.shortcutsHeaderLayout = QHBoxLayout()
        self.shortcutsHeaderLayout.setObjectName(u"shortcutsHeaderLayout")
        self.shortcuts_title = QLabel(self.shortcuts_content)
        self.shortcuts_title.setObjectName(u"shortcuts_title")
        self.shortcuts_title.setMinimumSize(QSize(0, 30))
        self.shortcuts_title.setMaximumSize(QSize(16777215, 30))

        self.shortcutsHeaderLayout.addWidget(self.shortcuts_title)

        self.shortcutsHeaderSpacer = QSpacerItem(0, 0, QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Minimum)

        self.shortcutsHeaderLayout.addItem(self.shortcutsHeaderSpacer)

        self.btn_reset_shortcuts = QPushButton(self.shortcuts_content)
        self.btn_reset_shortcuts.setObjectName(u"btn_reset_shortcuts")
        self.btn_reset_shortcuts.setAutoDefault(False)
        self.btn_reset_shortcuts.setFlat(True)
        self.btn_reset_shortcuts.setMinimumSize(QSize(124, 28))
        self.btn_reset_shortcuts.setMaximumSize(QSize(124, 28))
        self.btn_reset_shortcuts.setProperty(u"destructive", True)

        self.shortcutsHeaderLayout.addWidget(self.btn_reset_shortcuts)


        self.shortcutsContentLayout.addLayout(self.shortcutsHeaderLayout)

        self.gb_hotkeys = QGroupBox(self.shortcuts_content)
        self.gb_hotkeys.setObjectName(u"gb_hotkeys")
        self.gb_hotkeys.setAlignment(Qt.AlignmentFlag.AlignLeft)
        sizePolicy1.setHeightForWidth(self.gb_hotkeys.sizePolicy().hasHeightForWidth())
        self.gb_hotkeys.setSizePolicy(sizePolicy1)
        self.gb_hotkeys.setFlat(False)
        self.gb_hotkeysLayout = QGridLayout(self.gb_hotkeys)
        self.gb_hotkeysLayout.setSpacing(10)
        self.gb_hotkeysLayout.setObjectName(u"gb_hotkeysLayout")
        self.gb_hotkeysLayout.setContentsMargins(10, 15, 10, 10)
        self.cb_hotkey_hide = QCheckBox(self.gb_hotkeys)
        self.cb_hotkey_hide.setObjectName(u"cb_hotkey_hide")
        self.cb_hotkey_hide.setMinimumSize(QSize(160, 28))
        self.cb_hotkey_hide.setMaximumSize(QSize(160, 28))
        self.cb_hotkey_hide.setProperty(u"settingTitle", True)

        self.gb_hotkeysLayout.addWidget(self.cb_hotkey_hide, 0, 0, 1, 1, Qt.AlignmentFlag.AlignLeft|Qt.AlignmentFlag.AlignVCenter)

        self.keyseq_hide = HotkeySequenceEdit(self.gb_hotkeys)
        self.keyseq_hide.setObjectName(u"keyseq_hide")
        self.keyseq_hide.setMinimumSize(QSize(0, 28))
        self.keyseq_hide.setMaximumSize(QSize(16777215, 28))

        self.gb_hotkeysLayout.addWidget(self.keyseq_hide, 0, 1, 1, 1)

        self.hotkey_status = HotkeyStatus(self.gb_hotkeys)
        self.hotkey_status.setObjectName(u"hotkey_status")
        self.hotkey_status.setMinimumSize(QSize(28, 28))
        self.hotkey_status.setMaximumSize(QSize(28, 28))

        self.gb_hotkeysLayout.addWidget(self.hotkey_status, 0, 2, 1, 1, Qt.AlignmentFlag.AlignLeft|Qt.AlignmentFlag.AlignVCenter)

        self.cb_hotkey_click_through = QCheckBox(self.gb_hotkeys)
        self.cb_hotkey_click_through.setObjectName(u"cb_hotkey_click_through")
        self.cb_hotkey_click_through.setMinimumSize(QSize(160, 28))
        self.cb_hotkey_click_through.setMaximumSize(QSize(160, 28))
        self.cb_hotkey_click_through.setProperty(u"settingTitle", True)

        self.gb_hotkeysLayout.addWidget(self.cb_hotkey_click_through, 1, 0, 1, 1, Qt.AlignmentFlag.AlignLeft|Qt.AlignmentFlag.AlignVCenter)

        self.keyseq_click_through = HotkeySequenceEdit(self.gb_hotkeys)
        self.keyseq_click_through.setObjectName(u"keyseq_click_through")
        self.keyseq_click_through.setMinimumSize(QSize(0, 28))
        self.keyseq_click_through.setMaximumSize(QSize(16777215, 28))

        self.gb_hotkeysLayout.addWidget(self.keyseq_click_through, 1, 1, 1, 1)

        self.hotkey_click_through_status = HotkeyStatus(self.gb_hotkeys)
        self.hotkey_click_through_status.setObjectName(u"hotkey_click_through_status")
        self.hotkey_click_through_status.setMinimumSize(QSize(28, 28))
        self.hotkey_click_through_status.setMaximumSize(QSize(28, 28))

        self.gb_hotkeysLayout.addWidget(self.hotkey_click_through_status, 1, 2, 1, 1, Qt.AlignmentFlag.AlignLeft|Qt.AlignmentFlag.AlignVCenter)

        self.cb_hotkey_unicolor = QCheckBox(self.gb_hotkeys)
        self.cb_hotkey_unicolor.setObjectName(u"cb_hotkey_unicolor")
        self.cb_hotkey_unicolor.setMinimumSize(QSize(160, 28))
        self.cb_hotkey_unicolor.setMaximumSize(QSize(16777215, 28))
        self.cb_hotkey_unicolor.setProperty(u"settingTitle", True)

        self.gb_hotkeysLayout.addWidget(self.cb_hotkey_unicolor, 2, 0, 1, 1, Qt.AlignmentFlag.AlignLeft|Qt.AlignmentFlag.AlignVCenter)

        self.keyseq_unicolor = HotkeySequenceEdit(self.gb_hotkeys)
        self.keyseq_unicolor.setObjectName(u"keyseq_unicolor")
        self.keyseq_unicolor.setMinimumSize(QSize(0, 28))
        self.keyseq_unicolor.setMaximumSize(QSize(16777215, 28))

        self.gb_hotkeysLayout.addWidget(self.keyseq_unicolor, 2, 1, 1, 1)

        self.hotkey_unicolor_status = HotkeyStatus(self.gb_hotkeys)
        self.hotkey_unicolor_status.setObjectName(u"hotkey_unicolor_status")
        self.hotkey_unicolor_status.setMinimumSize(QSize(28, 28))
        self.hotkey_unicolor_status.setMaximumSize(QSize(28, 28))

        self.gb_hotkeysLayout.addWidget(self.hotkey_unicolor_status, 2, 2, 1, 1, Qt.AlignmentFlag.AlignLeft|Qt.AlignmentFlag.AlignVCenter)

        self.cb_hotkey_prev_page = QCheckBox(self.gb_hotkeys)
        self.cb_hotkey_prev_page.setObjectName(u"cb_hotkey_prev_page")
        self.cb_hotkey_prev_page.setMinimumSize(QSize(160, 28))
        self.cb_hotkey_prev_page.setMaximumSize(QSize(16777215, 28))
        self.cb_hotkey_prev_page.setProperty(u"settingTitle", True)

        self.gb_hotkeysLayout.addWidget(self.cb_hotkey_prev_page, 3, 0, 1, 1, Qt.AlignmentFlag.AlignLeft|Qt.AlignmentFlag.AlignVCenter)

        self.keyseq_prev_page = HotkeySequenceEdit(self.gb_hotkeys)
        self.keyseq_prev_page.setObjectName(u"keyseq_prev_page")
        self.keyseq_prev_page.setMinimumSize(QSize(0, 28))
        self.keyseq_prev_page.setMaximumSize(QSize(16777215, 28))

        self.gb_hotkeysLayout.addWidget(self.keyseq_prev_page, 3, 1, 1, 1)

        self.hotkey_prev_page_status = HotkeyStatus(self.gb_hotkeys)
        self.hotkey_prev_page_status.setObjectName(u"hotkey_prev_page_status")
        self.hotkey_prev_page_status.setMinimumSize(QSize(28, 28))
        self.hotkey_prev_page_status.setMaximumSize(QSize(28, 28))

        self.gb_hotkeysLayout.addWidget(self.hotkey_prev_page_status, 3, 2, 1, 1, Qt.AlignmentFlag.AlignLeft|Qt.AlignmentFlag.AlignVCenter)

        self.cb_hotkey_next_page = QCheckBox(self.gb_hotkeys)
        self.cb_hotkey_next_page.setObjectName(u"cb_hotkey_next_page")
        self.cb_hotkey_next_page.setMinimumSize(QSize(160, 28))
        self.cb_hotkey_next_page.setMaximumSize(QSize(16777215, 28))
        self.cb_hotkey_next_page.setProperty(u"settingTitle", True)

        self.gb_hotkeysLayout.addWidget(self.cb_hotkey_next_page, 4, 0, 1, 1, Qt.AlignmentFlag.AlignLeft|Qt.AlignmentFlag.AlignVCenter)

        self.keyseq_next_page = HotkeySequenceEdit(self.gb_hotkeys)
        self.keyseq_next_page.setObjectName(u"keyseq_next_page")
        self.keyseq_next_page.setMinimumSize(QSize(0, 28))
        self.keyseq_next_page.setMaximumSize(QSize(16777215, 28))

        self.gb_hotkeysLayout.addWidget(self.keyseq_next_page, 4, 1, 1, 1)

        self.hotkey_next_page_status = HotkeyStatus(self.gb_hotkeys)
        self.hotkey_next_page_status.setObjectName(u"hotkey_next_page_status")
        self.hotkey_next_page_status.setMinimumSize(QSize(28, 28))
        self.hotkey_next_page_status.setMaximumSize(QSize(28, 28))

        self.gb_hotkeysLayout.addWidget(self.hotkey_next_page_status, 4, 2, 1, 1, Qt.AlignmentFlag.AlignLeft|Qt.AlignmentFlag.AlignVCenter)

        self.cb_hotkey_taskbar = QCheckBox(self.gb_hotkeys)
        self.cb_hotkey_taskbar.setObjectName(u"cb_hotkey_taskbar")
        self.cb_hotkey_taskbar.setMinimumSize(QSize(160, 28))
        self.cb_hotkey_taskbar.setMaximumSize(QSize(16777215, 28))
        self.cb_hotkey_taskbar.setProperty(u"settingTitle", True)

        self.gb_hotkeysLayout.addWidget(self.cb_hotkey_taskbar, 5, 0, 1, 1, Qt.AlignmentFlag.AlignLeft|Qt.AlignmentFlag.AlignVCenter)

        self.keyseq_taskbar = HotkeySequenceEdit(self.gb_hotkeys)
        self.keyseq_taskbar.setObjectName(u"keyseq_taskbar")
        self.keyseq_taskbar.setMinimumSize(QSize(0, 28))
        self.keyseq_taskbar.setMaximumSize(QSize(16777215, 28))

        self.gb_hotkeysLayout.addWidget(self.keyseq_taskbar, 5, 1, 1, 1)

        self.hotkey_taskbar_status = HotkeyStatus(self.gb_hotkeys)
        self.hotkey_taskbar_status.setObjectName(u"hotkey_taskbar_status")
        self.hotkey_taskbar_status.setMinimumSize(QSize(28, 28))
        self.hotkey_taskbar_status.setMaximumSize(QSize(28, 28))

        self.gb_hotkeysLayout.addWidget(self.hotkey_taskbar_status, 5, 2, 1, 1, Qt.AlignmentFlag.AlignLeft|Qt.AlignmentFlag.AlignVCenter)

        self.cb_hotkey_chart_open = QCheckBox(self.gb_hotkeys)
        self.cb_hotkey_chart_open.setObjectName(u"cb_hotkey_chart_open")
        self.cb_hotkey_chart_open.setMinimumSize(QSize(160, 28))
        self.cb_hotkey_chart_open.setMaximumSize(QSize(16777215, 28))
        self.cb_hotkey_chart_open.setProperty(u"settingTitle", True)

        self.gb_hotkeysLayout.addWidget(self.cb_hotkey_chart_open, 6, 0, 1, 1, Qt.AlignmentFlag.AlignLeft|Qt.AlignmentFlag.AlignVCenter)

        self.keyseq_chart_open = HotkeySequenceEdit(self.gb_hotkeys)
        self.keyseq_chart_open.setObjectName(u"keyseq_chart_open")
        self.keyseq_chart_open.setMinimumSize(QSize(0, 28))
        self.keyseq_chart_open.setMaximumSize(QSize(16777215, 28))

        self.gb_hotkeysLayout.addWidget(self.keyseq_chart_open, 6, 1, 1, 1)

        self.hotkey_chart_open_status = HotkeyStatus(self.gb_hotkeys)
        self.hotkey_chart_open_status.setObjectName(u"hotkey_chart_open_status")
        self.hotkey_chart_open_status.setMinimumSize(QSize(28, 28))
        self.hotkey_chart_open_status.setMaximumSize(QSize(28, 28))

        self.gb_hotkeysLayout.addWidget(self.hotkey_chart_open_status, 6, 2, 1, 1, Qt.AlignmentFlag.AlignLeft|Qt.AlignmentFlag.AlignVCenter)

        self.cb_hotkey_chart_pin = QCheckBox(self.gb_hotkeys)
        self.cb_hotkey_chart_pin.setObjectName(u"cb_hotkey_chart_pin")
        self.cb_hotkey_chart_pin.setMinimumSize(QSize(160, 28))
        self.cb_hotkey_chart_pin.setMaximumSize(QSize(16777215, 28))
        self.cb_hotkey_chart_pin.setProperty(u"settingTitle", True)

        self.gb_hotkeysLayout.addWidget(self.cb_hotkey_chart_pin, 7, 0, 1, 1, Qt.AlignmentFlag.AlignLeft|Qt.AlignmentFlag.AlignVCenter)

        self.keyseq_chart_pin = HotkeySequenceEdit(self.gb_hotkeys)
        self.keyseq_chart_pin.setObjectName(u"keyseq_chart_pin")
        self.keyseq_chart_pin.setMinimumSize(QSize(0, 28))
        self.keyseq_chart_pin.setMaximumSize(QSize(16777215, 28))

        self.gb_hotkeysLayout.addWidget(self.keyseq_chart_pin, 7, 1, 1, 1)

        self.hotkey_chart_pin_status = HotkeyStatus(self.gb_hotkeys)
        self.hotkey_chart_pin_status.setObjectName(u"hotkey_chart_pin_status")
        self.hotkey_chart_pin_status.setMinimumSize(QSize(28, 28))
        self.hotkey_chart_pin_status.setMaximumSize(QSize(28, 28))

        self.gb_hotkeysLayout.addWidget(self.hotkey_chart_pin_status, 7, 2, 1, 1, Qt.AlignmentFlag.AlignLeft|Qt.AlignmentFlag.AlignVCenter)

        self.cb_hotkey_chart_close = QCheckBox(self.gb_hotkeys)
        self.cb_hotkey_chart_close.setObjectName(u"cb_hotkey_chart_close")
        self.cb_hotkey_chart_close.setMinimumSize(QSize(160, 28))
        self.cb_hotkey_chart_close.setMaximumSize(QSize(16777215, 28))
        self.cb_hotkey_chart_close.setProperty(u"settingTitle", True)

        self.gb_hotkeysLayout.addWidget(self.cb_hotkey_chart_close, 8, 0, 1, 1, Qt.AlignmentFlag.AlignLeft|Qt.AlignmentFlag.AlignVCenter)

        self.keyseq_chart_close = HotkeySequenceEdit(self.gb_hotkeys)
        self.keyseq_chart_close.setObjectName(u"keyseq_chart_close")
        self.keyseq_chart_close.setMinimumSize(QSize(0, 28))
        self.keyseq_chart_close.setMaximumSize(QSize(16777215, 28))

        self.gb_hotkeysLayout.addWidget(self.keyseq_chart_close, 8, 1, 1, 1)

        self.hotkey_chart_close_status = HotkeyStatus(self.gb_hotkeys)
        self.hotkey_chart_close_status.setObjectName(u"hotkey_chart_close_status")
        self.hotkey_chart_close_status.setMinimumSize(QSize(28, 28))
        self.hotkey_chart_close_status.setMaximumSize(QSize(28, 28))

        self.gb_hotkeysLayout.addWidget(self.hotkey_chart_close_status, 8, 2, 1, 1, Qt.AlignmentFlag.AlignLeft|Qt.AlignmentFlag.AlignVCenter)

        self.cb_hotkey_market_overview = QCheckBox(self.gb_hotkeys)
        self.cb_hotkey_market_overview.setObjectName(u"cb_hotkey_market_overview")
        self.cb_hotkey_market_overview.setMinimumSize(QSize(160, 28))
        self.cb_hotkey_market_overview.setMaximumSize(QSize(16777215, 28))
        self.cb_hotkey_market_overview.setProperty(u"settingTitle", True)

        self.gb_hotkeysLayout.addWidget(self.cb_hotkey_market_overview, 9, 0, 1, 1, Qt.AlignmentFlag.AlignLeft|Qt.AlignmentFlag.AlignVCenter)

        self.keyseq_market_overview = HotkeySequenceEdit(self.gb_hotkeys)
        self.keyseq_market_overview.setObjectName(u"keyseq_market_overview")
        self.keyseq_market_overview.setMinimumSize(QSize(0, 28))
        self.keyseq_market_overview.setMaximumSize(QSize(16777215, 28))

        self.gb_hotkeysLayout.addWidget(self.keyseq_market_overview, 9, 1, 1, 1)

        self.hotkey_market_overview_status = HotkeyStatus(self.gb_hotkeys)
        self.hotkey_market_overview_status.setObjectName(u"hotkey_market_overview_status")
        self.hotkey_market_overview_status.setMinimumSize(QSize(28, 28))
        self.hotkey_market_overview_status.setMaximumSize(QSize(28, 28))

        self.gb_hotkeysLayout.addWidget(self.hotkey_market_overview_status, 9, 2, 1, 1, Qt.AlignmentFlag.AlignLeft|Qt.AlignmentFlag.AlignVCenter)

        self.cb_hotkey_settings = QCheckBox(self.gb_hotkeys)
        self.cb_hotkey_settings.setObjectName(u"cb_hotkey_settings")
        self.cb_hotkey_settings.setMinimumSize(QSize(160, 28))
        self.cb_hotkey_settings.setMaximumSize(QSize(16777215, 28))
        self.cb_hotkey_settings.setProperty(u"settingTitle", True)

        self.gb_hotkeysLayout.addWidget(self.cb_hotkey_settings, 10, 0, 1, 1, Qt.AlignmentFlag.AlignLeft|Qt.AlignmentFlag.AlignVCenter)

        self.keyseq_settings = HotkeySequenceEdit(self.gb_hotkeys)
        self.keyseq_settings.setObjectName(u"keyseq_settings")
        self.keyseq_settings.setMinimumSize(QSize(0, 28))
        self.keyseq_settings.setMaximumSize(QSize(16777215, 28))

        self.gb_hotkeysLayout.addWidget(self.keyseq_settings, 10, 1, 1, 1)

        self.hotkey_settings_status = HotkeyStatus(self.gb_hotkeys)
        self.hotkey_settings_status.setObjectName(u"hotkey_settings_status")
        self.hotkey_settings_status.setMinimumSize(QSize(28, 28))
        self.hotkey_settings_status.setMaximumSize(QSize(28, 28))

        self.gb_hotkeysLayout.addWidget(self.hotkey_settings_status, 10, 2, 1, 1, Qt.AlignmentFlag.AlignLeft|Qt.AlignmentFlag.AlignVCenter)


        self.shortcutsContentLayout.addWidget(self.gb_hotkeys)

        self.gb_chart_shortcuts = QGroupBox(self.shortcuts_content)
        self.gb_chart_shortcuts.setObjectName(u"gb_chart_shortcuts")
        self.gb_chart_shortcuts.setAlignment(Qt.AlignmentFlag.AlignLeft)
        sizePolicy1.setHeightForWidth(self.gb_chart_shortcuts.sizePolicy().hasHeightForWidth())
        self.gb_chart_shortcuts.setSizePolicy(sizePolicy1)
        self.gb_chart_shortcuts.setFlat(False)
        self.gb_chart_shortcutsLayout = QGridLayout(self.gb_chart_shortcuts)
        self.gb_chart_shortcutsLayout.setSpacing(10)
        self.gb_chart_shortcutsLayout.setObjectName(u"gb_chart_shortcutsLayout")
        self.gb_chart_shortcutsLayout.setContentsMargins(10, 15, 10, 10)
        self.cb_chart_shortcut_prev_stock = QCheckBox(self.gb_chart_shortcuts)
        self.cb_chart_shortcut_prev_stock.setObjectName(u"cb_chart_shortcut_prev_stock")
        self.cb_chart_shortcut_prev_stock.setMinimumSize(QSize(160, 28))
        self.cb_chart_shortcut_prev_stock.setMaximumSize(QSize(16777215, 28))
        self.cb_chart_shortcut_prev_stock.setProperty(u"settingTitle", True)

        self.gb_chart_shortcutsLayout.addWidget(self.cb_chart_shortcut_prev_stock, 0, 0, 1, 1, Qt.AlignmentFlag.AlignLeft|Qt.AlignmentFlag.AlignVCenter)

        self.keyseq_chart_shortcut_prev_stock = HotkeySequenceEdit(self.gb_chart_shortcuts)
        self.keyseq_chart_shortcut_prev_stock.setObjectName(u"keyseq_chart_shortcut_prev_stock")
        self.keyseq_chart_shortcut_prev_stock.setMinimumSize(QSize(0, 28))
        self.keyseq_chart_shortcut_prev_stock.setMaximumSize(QSize(16777215, 28))

        self.gb_chart_shortcutsLayout.addWidget(self.keyseq_chart_shortcut_prev_stock, 0, 1, 1, 1)

        self.chart_shortcut_prev_stock_status = HotkeyStatus(self.gb_chart_shortcuts)
        self.chart_shortcut_prev_stock_status.setObjectName(u"chart_shortcut_prev_stock_status")
        self.chart_shortcut_prev_stock_status.setMinimumSize(QSize(28, 28))
        self.chart_shortcut_prev_stock_status.setMaximumSize(QSize(28, 28))

        self.gb_chart_shortcutsLayout.addWidget(self.chart_shortcut_prev_stock_status, 0, 2, 1, 1, Qt.AlignmentFlag.AlignLeft|Qt.AlignmentFlag.AlignVCenter)

        self.cb_chart_shortcut_next_stock = QCheckBox(self.gb_chart_shortcuts)
        self.cb_chart_shortcut_next_stock.setObjectName(u"cb_chart_shortcut_next_stock")
        self.cb_chart_shortcut_next_stock.setMinimumSize(QSize(160, 28))
        self.cb_chart_shortcut_next_stock.setMaximumSize(QSize(16777215, 28))
        self.cb_chart_shortcut_next_stock.setProperty(u"settingTitle", True)

        self.gb_chart_shortcutsLayout.addWidget(self.cb_chart_shortcut_next_stock, 1, 0, 1, 1, Qt.AlignmentFlag.AlignLeft|Qt.AlignmentFlag.AlignVCenter)

        self.keyseq_chart_shortcut_next_stock = HotkeySequenceEdit(self.gb_chart_shortcuts)
        self.keyseq_chart_shortcut_next_stock.setObjectName(u"keyseq_chart_shortcut_next_stock")
        self.keyseq_chart_shortcut_next_stock.setMinimumSize(QSize(0, 28))
        self.keyseq_chart_shortcut_next_stock.setMaximumSize(QSize(16777215, 28))

        self.gb_chart_shortcutsLayout.addWidget(self.keyseq_chart_shortcut_next_stock, 1, 1, 1, 1)

        self.chart_shortcut_next_stock_status = HotkeyStatus(self.gb_chart_shortcuts)
        self.chart_shortcut_next_stock_status.setObjectName(u"chart_shortcut_next_stock_status")
        self.chart_shortcut_next_stock_status.setMinimumSize(QSize(28, 28))
        self.chart_shortcut_next_stock_status.setMaximumSize(QSize(28, 28))

        self.gb_chart_shortcutsLayout.addWidget(self.chart_shortcut_next_stock_status, 1, 2, 1, 1, Qt.AlignmentFlag.AlignLeft|Qt.AlignmentFlag.AlignVCenter)

        self.cb_chart_shortcut_intraday = QCheckBox(self.gb_chart_shortcuts)
        self.cb_chart_shortcut_intraday.setObjectName(u"cb_chart_shortcut_intraday")
        self.cb_chart_shortcut_intraday.setMinimumSize(QSize(160, 28))
        self.cb_chart_shortcut_intraday.setMaximumSize(QSize(16777215, 28))
        self.cb_chart_shortcut_intraday.setProperty(u"settingTitle", True)

        self.gb_chart_shortcutsLayout.addWidget(self.cb_chart_shortcut_intraday, 2, 0, 1, 1, Qt.AlignmentFlag.AlignLeft|Qt.AlignmentFlag.AlignVCenter)

        self.keyseq_chart_shortcut_intraday = HotkeySequenceEdit(self.gb_chart_shortcuts)
        self.keyseq_chart_shortcut_intraday.setObjectName(u"keyseq_chart_shortcut_intraday")
        self.keyseq_chart_shortcut_intraday.setMinimumSize(QSize(0, 28))
        self.keyseq_chart_shortcut_intraday.setMaximumSize(QSize(16777215, 28))

        self.gb_chart_shortcutsLayout.addWidget(self.keyseq_chart_shortcut_intraday, 2, 1, 1, 1)

        self.chart_shortcut_intraday_status = HotkeyStatus(self.gb_chart_shortcuts)
        self.chart_shortcut_intraday_status.setObjectName(u"chart_shortcut_intraday_status")
        self.chart_shortcut_intraday_status.setMinimumSize(QSize(28, 28))
        self.chart_shortcut_intraday_status.setMaximumSize(QSize(28, 28))

        self.gb_chart_shortcutsLayout.addWidget(self.chart_shortcut_intraday_status, 2, 2, 1, 1, Qt.AlignmentFlag.AlignLeft|Qt.AlignmentFlag.AlignVCenter)

        self.cb_chart_shortcut_five_day = QCheckBox(self.gb_chart_shortcuts)
        self.cb_chart_shortcut_five_day.setObjectName(u"cb_chart_shortcut_five_day")
        self.cb_chart_shortcut_five_day.setMinimumSize(QSize(160, 28))
        self.cb_chart_shortcut_five_day.setMaximumSize(QSize(16777215, 28))
        self.cb_chart_shortcut_five_day.setProperty(u"settingTitle", True)

        self.gb_chart_shortcutsLayout.addWidget(self.cb_chart_shortcut_five_day, 3, 0, 1, 1, Qt.AlignmentFlag.AlignLeft|Qt.AlignmentFlag.AlignVCenter)

        self.keyseq_chart_shortcut_five_day = HotkeySequenceEdit(self.gb_chart_shortcuts)
        self.keyseq_chart_shortcut_five_day.setObjectName(u"keyseq_chart_shortcut_five_day")
        self.keyseq_chart_shortcut_five_day.setMinimumSize(QSize(0, 28))
        self.keyseq_chart_shortcut_five_day.setMaximumSize(QSize(16777215, 28))

        self.gb_chart_shortcutsLayout.addWidget(self.keyseq_chart_shortcut_five_day, 3, 1, 1, 1)

        self.chart_shortcut_five_day_status = HotkeyStatus(self.gb_chart_shortcuts)
        self.chart_shortcut_five_day_status.setObjectName(u"chart_shortcut_five_day_status")
        self.chart_shortcut_five_day_status.setMinimumSize(QSize(28, 28))
        self.chart_shortcut_five_day_status.setMaximumSize(QSize(28, 28))

        self.gb_chart_shortcutsLayout.addWidget(self.chart_shortcut_five_day_status, 3, 2, 1, 1, Qt.AlignmentFlag.AlignLeft|Qt.AlignmentFlag.AlignVCenter)

        self.cb_chart_shortcut_daily = QCheckBox(self.gb_chart_shortcuts)
        self.cb_chart_shortcut_daily.setObjectName(u"cb_chart_shortcut_daily")
        self.cb_chart_shortcut_daily.setMinimumSize(QSize(160, 28))
        self.cb_chart_shortcut_daily.setMaximumSize(QSize(16777215, 28))
        self.cb_chart_shortcut_daily.setProperty(u"settingTitle", True)

        self.gb_chart_shortcutsLayout.addWidget(self.cb_chart_shortcut_daily, 4, 0, 1, 1, Qt.AlignmentFlag.AlignLeft|Qt.AlignmentFlag.AlignVCenter)

        self.keyseq_chart_shortcut_daily = HotkeySequenceEdit(self.gb_chart_shortcuts)
        self.keyseq_chart_shortcut_daily.setObjectName(u"keyseq_chart_shortcut_daily")
        self.keyseq_chart_shortcut_daily.setMinimumSize(QSize(0, 28))
        self.keyseq_chart_shortcut_daily.setMaximumSize(QSize(16777215, 28))

        self.gb_chart_shortcutsLayout.addWidget(self.keyseq_chart_shortcut_daily, 4, 1, 1, 1)

        self.chart_shortcut_daily_status = HotkeyStatus(self.gb_chart_shortcuts)
        self.chart_shortcut_daily_status.setObjectName(u"chart_shortcut_daily_status")
        self.chart_shortcut_daily_status.setMinimumSize(QSize(28, 28))
        self.chart_shortcut_daily_status.setMaximumSize(QSize(28, 28))

        self.gb_chart_shortcutsLayout.addWidget(self.chart_shortcut_daily_status, 4, 2, 1, 1, Qt.AlignmentFlag.AlignLeft|Qt.AlignmentFlag.AlignVCenter)

        self.cb_chart_shortcut_volume = QCheckBox(self.gb_chart_shortcuts)
        self.cb_chart_shortcut_volume.setObjectName(u"cb_chart_shortcut_volume")
        self.cb_chart_shortcut_volume.setMinimumSize(QSize(160, 28))
        self.cb_chart_shortcut_volume.setMaximumSize(QSize(16777215, 28))
        self.cb_chart_shortcut_volume.setProperty(u"settingTitle", True)

        self.gb_chart_shortcutsLayout.addWidget(self.cb_chart_shortcut_volume, 5, 0, 1, 1, Qt.AlignmentFlag.AlignLeft|Qt.AlignmentFlag.AlignVCenter)

        self.keyseq_chart_shortcut_volume = HotkeySequenceEdit(self.gb_chart_shortcuts)
        self.keyseq_chart_shortcut_volume.setObjectName(u"keyseq_chart_shortcut_volume")
        self.keyseq_chart_shortcut_volume.setMinimumSize(QSize(0, 28))
        self.keyseq_chart_shortcut_volume.setMaximumSize(QSize(16777215, 28))

        self.gb_chart_shortcutsLayout.addWidget(self.keyseq_chart_shortcut_volume, 5, 1, 1, 1)

        self.chart_shortcut_volume_status = HotkeyStatus(self.gb_chart_shortcuts)
        self.chart_shortcut_volume_status.setObjectName(u"chart_shortcut_volume_status")
        self.chart_shortcut_volume_status.setMinimumSize(QSize(28, 28))
        self.chart_shortcut_volume_status.setMaximumSize(QSize(28, 28))

        self.gb_chart_shortcutsLayout.addWidget(self.chart_shortcut_volume_status, 5, 2, 1, 1, Qt.AlignmentFlag.AlignLeft|Qt.AlignmentFlag.AlignVCenter)

        self.cb_chart_shortcut_order_book = QCheckBox(self.gb_chart_shortcuts)
        self.cb_chart_shortcut_order_book.setObjectName(u"cb_chart_shortcut_order_book")
        self.cb_chart_shortcut_order_book.setMinimumSize(QSize(160, 28))
        self.cb_chart_shortcut_order_book.setMaximumSize(QSize(16777215, 28))
        self.cb_chart_shortcut_order_book.setProperty(u"settingTitle", True)

        self.gb_chart_shortcutsLayout.addWidget(self.cb_chart_shortcut_order_book, 6, 0, 1, 1, Qt.AlignmentFlag.AlignLeft|Qt.AlignmentFlag.AlignVCenter)

        self.keyseq_chart_shortcut_order_book = HotkeySequenceEdit(self.gb_chart_shortcuts)
        self.keyseq_chart_shortcut_order_book.setObjectName(u"keyseq_chart_shortcut_order_book")
        self.keyseq_chart_shortcut_order_book.setMinimumSize(QSize(0, 28))
        self.keyseq_chart_shortcut_order_book.setMaximumSize(QSize(16777215, 28))

        self.gb_chart_shortcutsLayout.addWidget(self.keyseq_chart_shortcut_order_book, 6, 1, 1, 1)

        self.chart_shortcut_order_book_status = HotkeyStatus(self.gb_chart_shortcuts)
        self.chart_shortcut_order_book_status.setObjectName(u"chart_shortcut_order_book_status")
        self.chart_shortcut_order_book_status.setMinimumSize(QSize(28, 28))
        self.chart_shortcut_order_book_status.setMaximumSize(QSize(28, 28))

        self.gb_chart_shortcutsLayout.addWidget(self.chart_shortcut_order_book_status, 6, 2, 1, 1, Qt.AlignmentFlag.AlignLeft|Qt.AlignmentFlag.AlignVCenter)

        self.cb_chart_shortcut_details = QCheckBox(self.gb_chart_shortcuts)
        self.cb_chart_shortcut_details.setObjectName(u"cb_chart_shortcut_details")
        self.cb_chart_shortcut_details.setMinimumSize(QSize(160, 28))
        self.cb_chart_shortcut_details.setMaximumSize(QSize(16777215, 28))
        self.cb_chart_shortcut_details.setProperty(u"settingTitle", True)

        self.gb_chart_shortcutsLayout.addWidget(self.cb_chart_shortcut_details, 7, 0, 1, 1, Qt.AlignmentFlag.AlignLeft|Qt.AlignmentFlag.AlignVCenter)

        self.keyseq_chart_shortcut_details = HotkeySequenceEdit(self.gb_chart_shortcuts)
        self.keyseq_chart_shortcut_details.setObjectName(u"keyseq_chart_shortcut_details")
        self.keyseq_chart_shortcut_details.setMinimumSize(QSize(0, 28))
        self.keyseq_chart_shortcut_details.setMaximumSize(QSize(16777215, 28))

        self.gb_chart_shortcutsLayout.addWidget(self.keyseq_chart_shortcut_details, 7, 1, 1, 1)

        self.chart_shortcut_details_status = HotkeyStatus(self.gb_chart_shortcuts)
        self.chart_shortcut_details_status.setObjectName(u"chart_shortcut_details_status")
        self.chart_shortcut_details_status.setMinimumSize(QSize(28, 28))
        self.chart_shortcut_details_status.setMaximumSize(QSize(28, 28))

        self.gb_chart_shortcutsLayout.addWidget(self.chart_shortcut_details_status, 7, 2, 1, 1, Qt.AlignmentFlag.AlignLeft|Qt.AlignmentFlag.AlignVCenter)

        self.cb_chart_shortcut_overview = QCheckBox(self.gb_chart_shortcuts)
        self.cb_chart_shortcut_overview.setObjectName(u"cb_chart_shortcut_overview")
        self.cb_chart_shortcut_overview.setMinimumSize(QSize(160, 28))
        self.cb_chart_shortcut_overview.setMaximumSize(QSize(16777215, 28))
        self.cb_chart_shortcut_overview.setProperty(u"settingTitle", True)

        self.gb_chart_shortcutsLayout.addWidget(self.cb_chart_shortcut_overview, 8, 0, 1, 1, Qt.AlignmentFlag.AlignLeft|Qt.AlignmentFlag.AlignVCenter)

        self.keyseq_chart_shortcut_overview = HotkeySequenceEdit(self.gb_chart_shortcuts)
        self.keyseq_chart_shortcut_overview.setObjectName(u"keyseq_chart_shortcut_overview")
        self.keyseq_chart_shortcut_overview.setMinimumSize(QSize(0, 28))
        self.keyseq_chart_shortcut_overview.setMaximumSize(QSize(16777215, 28))

        self.gb_chart_shortcutsLayout.addWidget(self.keyseq_chart_shortcut_overview, 8, 1, 1, 1)

        self.chart_shortcut_overview_status = HotkeyStatus(self.gb_chart_shortcuts)
        self.chart_shortcut_overview_status.setObjectName(u"chart_shortcut_overview_status")
        self.chart_shortcut_overview_status.setMinimumSize(QSize(28, 28))
        self.chart_shortcut_overview_status.setMaximumSize(QSize(28, 28))

        self.gb_chart_shortcutsLayout.addWidget(self.chart_shortcut_overview_status, 8, 2, 1, 1, Qt.AlignmentFlag.AlignLeft|Qt.AlignmentFlag.AlignVCenter)

        self.cb_chart_shortcut_pin = QCheckBox(self.gb_chart_shortcuts)
        self.cb_chart_shortcut_pin.setObjectName(u"cb_chart_shortcut_pin")
        self.cb_chart_shortcut_pin.setMinimumSize(QSize(160, 28))
        self.cb_chart_shortcut_pin.setMaximumSize(QSize(16777215, 28))
        self.cb_chart_shortcut_pin.setProperty(u"settingTitle", True)

        self.gb_chart_shortcutsLayout.addWidget(self.cb_chart_shortcut_pin, 9, 0, 1, 1, Qt.AlignmentFlag.AlignLeft|Qt.AlignmentFlag.AlignVCenter)

        self.keyseq_chart_shortcut_pin = HotkeySequenceEdit(self.gb_chart_shortcuts)
        self.keyseq_chart_shortcut_pin.setObjectName(u"keyseq_chart_shortcut_pin")
        self.keyseq_chart_shortcut_pin.setMinimumSize(QSize(0, 28))
        self.keyseq_chart_shortcut_pin.setMaximumSize(QSize(16777215, 28))

        self.gb_chart_shortcutsLayout.addWidget(self.keyseq_chart_shortcut_pin, 9, 1, 1, 1)

        self.chart_shortcut_pin_status = HotkeyStatus(self.gb_chart_shortcuts)
        self.chart_shortcut_pin_status.setObjectName(u"chart_shortcut_pin_status")
        self.chart_shortcut_pin_status.setMinimumSize(QSize(28, 28))
        self.chart_shortcut_pin_status.setMaximumSize(QSize(28, 28))

        self.gb_chart_shortcutsLayout.addWidget(self.chart_shortcut_pin_status, 9, 2, 1, 1, Qt.AlignmentFlag.AlignLeft|Qt.AlignmentFlag.AlignVCenter)

        self.cb_chart_shortcut_close = QCheckBox(self.gb_chart_shortcuts)
        self.cb_chart_shortcut_close.setObjectName(u"cb_chart_shortcut_close")
        self.cb_chart_shortcut_close.setMinimumSize(QSize(160, 28))
        self.cb_chart_shortcut_close.setMaximumSize(QSize(16777215, 28))
        self.cb_chart_shortcut_close.setProperty(u"settingTitle", True)

        self.gb_chart_shortcutsLayout.addWidget(self.cb_chart_shortcut_close, 10, 0, 1, 1, Qt.AlignmentFlag.AlignLeft|Qt.AlignmentFlag.AlignVCenter)

        self.keyseq_chart_shortcut_close = HotkeySequenceEdit(self.gb_chart_shortcuts)
        self.keyseq_chart_shortcut_close.setObjectName(u"keyseq_chart_shortcut_close")
        self.keyseq_chart_shortcut_close.setMinimumSize(QSize(0, 28))
        self.keyseq_chart_shortcut_close.setMaximumSize(QSize(16777215, 28))

        self.gb_chart_shortcutsLayout.addWidget(self.keyseq_chart_shortcut_close, 10, 1, 1, 1)

        self.chart_shortcut_close_status = HotkeyStatus(self.gb_chart_shortcuts)
        self.chart_shortcut_close_status.setObjectName(u"chart_shortcut_close_status")
        self.chart_shortcut_close_status.setMinimumSize(QSize(28, 28))
        self.chart_shortcut_close_status.setMaximumSize(QSize(28, 28))

        self.gb_chart_shortcutsLayout.addWidget(self.chart_shortcut_close_status, 10, 2, 1, 1, Qt.AlignmentFlag.AlignLeft|Qt.AlignmentFlag.AlignVCenter)


        self.shortcutsContentLayout.addWidget(self.gb_chart_shortcuts)

        self.shortcutsBottomSpacer = QSpacerItem(0, 0, QSizePolicy.Policy.Minimum, QSizePolicy.Policy.Expanding)

        self.shortcutsContentLayout.addItem(self.shortcutsBottomSpacer)

        self.shortcuts_scroll.setWidget(self.shortcuts_content)

        self.shortcutsPageLayout.addWidget(self.shortcuts_scroll)

        self.settings_pages.addWidget(self.shortcuts)
        self.floating = QWidget()
        self.floating.setObjectName(u"floating")
        self.floatingPageLayout = QVBoxLayout(self.floating)
        self.floatingPageLayout.setSpacing(0)
        self.floatingPageLayout.setObjectName(u"floatingPageLayout")
        self.floatingPageLayout.setContentsMargins(0, 0, 0, 0)
        self.floating_scroll = QScrollArea(self.floating)
        self.floating_scroll.setObjectName(u"floating_scroll")
        self.floating_scroll.setFrameShape(QFrame.Shape.NoFrame)
        self.floating_scroll.setWidgetResizable(True)
        self.floating_scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.floating_content = QWidget()
        self.floating_content.setObjectName(u"floating_content")
        self.floatingContentLayout = QVBoxLayout(self.floating_content)
        self.floatingContentLayout.setSpacing(14)
        self.floatingContentLayout.setObjectName(u"floatingContentLayout")
        self.floatingContentLayout.setContentsMargins(20, 20, 20, 20)
        self.appearanceHeaderLayout = QHBoxLayout()
        self.appearanceHeaderLayout.setObjectName(u"appearanceHeaderLayout")
        self.floating_title = QLabel(self.floating_content)
        self.floating_title.setObjectName(u"floating_title")
        self.floating_title.setMinimumSize(QSize(0, 30))
        self.floating_title.setMaximumSize(QSize(16777215, 30))

        self.appearanceHeaderLayout.addWidget(self.floating_title)

        self.appearanceHeaderSpacer = QSpacerItem(0, 0, QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Minimum)

        self.appearanceHeaderLayout.addItem(self.appearanceHeaderSpacer)

        self.btn_reset_appearance = QPushButton(self.floating_content)
        self.btn_reset_appearance.setObjectName(u"btn_reset_appearance")
        self.btn_reset_appearance.setAutoDefault(False)
        self.btn_reset_appearance.setFlat(True)
        self.btn_reset_appearance.setMinimumSize(QSize(110, 28))
        self.btn_reset_appearance.setMaximumSize(QSize(110, 28))
        self.btn_reset_appearance.setProperty(u"destructive", True)

        self.appearanceHeaderLayout.addWidget(self.btn_reset_appearance)


        self.floatingContentLayout.addLayout(self.appearanceHeaderLayout)

        self.gb_theme = QGroupBox(self.floating_content)
        self.gb_theme.setObjectName(u"gb_theme")
        self.gb_theme.setAlignment(Qt.AlignmentFlag.AlignLeft)
        sizePolicy1.setHeightForWidth(self.gb_theme.sizePolicy().hasHeightForWidth())
        self.gb_theme.setSizePolicy(sizePolicy1)
        self.gb_theme.setFlat(False)
        self.gb_themeLayout = QVBoxLayout(self.gb_theme)
        self.gb_themeLayout.setSpacing(10)
        self.gb_themeLayout.setObjectName(u"gb_themeLayout")
        self.gb_themeLayout.setContentsMargins(10, 15, 10, 10)
        self.color_mode_row = QWidget(self.gb_theme)
        self.color_mode_row.setObjectName(u"color_mode_row")
        sizePolicy3.setHeightForWidth(self.color_mode_row.sizePolicy().hasHeightForWidth())
        self.color_mode_row.setSizePolicy(sizePolicy3)
        self.color_mode_row_layout = QGridLayout(self.color_mode_row)
        self.color_mode_row_layout.setSpacing(5)
        self.color_mode_row_layout.setObjectName(u"color_mode_row_layout")
        self.color_mode_row_layout.setHorizontalSpacing(12)
        self.color_mode_row_layout.setContentsMargins(0, 0, 0, 0)
        self.color_mode_title = QLabel(self.color_mode_row)
        self.color_mode_title.setObjectName(u"color_mode_title")
        self.color_mode_title.setProperty(u"settingTitle", True)
        self.color_mode_title.setMinimumSize(QSize(0, 28))
        self.color_mode_title.setMaximumSize(QSize(16777215, 28))

        self.color_mode_row_layout.addWidget(self.color_mode_title, 0, 0, 1, 1)

        self.color_mode_options = QWidget(self.color_mode_row)
        self.color_mode_options.setObjectName(u"color_mode_options")
        self.color_mode_options_layout = QHBoxLayout(self.color_mode_options)
        self.color_mode_options_layout.setSpacing(2)
        self.color_mode_options_layout.setObjectName(u"color_mode_options_layout")
        self.color_mode_options_layout.setContentsMargins(0, 0, 0, 0)
        self.rb_color_system = QRadioButton(self.color_mode_options)
        self.rb_color_system.setObjectName(u"rb_color_system")
        self.rb_color_system.setMinimumSize(QSize(68, 26))
        self.rb_color_system.setMaximumSize(QSize(16777215, 26))

        self.color_mode_options_layout.addWidget(self.rb_color_system)

        self.rb_color_light = QRadioButton(self.color_mode_options)
        self.rb_color_light.setObjectName(u"rb_color_light")
        self.rb_color_light.setMinimumSize(QSize(68, 26))
        self.rb_color_light.setMaximumSize(QSize(16777215, 26))

        self.color_mode_options_layout.addWidget(self.rb_color_light)

        self.rb_color_dark = QRadioButton(self.color_mode_options)
        self.rb_color_dark.setObjectName(u"rb_color_dark")
        self.rb_color_dark.setMinimumSize(QSize(68, 26))
        self.rb_color_dark.setMaximumSize(QSize(16777215, 26))

        self.color_mode_options_layout.addWidget(self.rb_color_dark)


        self.color_mode_row_layout.addWidget(self.color_mode_options, 0, 1, 1, 1, Qt.AlignmentFlag.AlignRight|Qt.AlignmentFlag.AlignVCenter)


        self.gb_themeLayout.addWidget(self.color_mode_row)

        self.cb_accent_follow_system_row = QWidget(self.gb_theme)
        self.cb_accent_follow_system_row.setObjectName(u"cb_accent_follow_system_row")
        sizePolicy2.setHeightForWidth(self.cb_accent_follow_system_row.sizePolicy().hasHeightForWidth())
        self.cb_accent_follow_system_row.setSizePolicy(sizePolicy2)
        self.cb_accent_follow_system_row_layout = QGridLayout(self.cb_accent_follow_system_row)
        self.cb_accent_follow_system_row_layout.setSpacing(5)
        self.cb_accent_follow_system_row_layout.setObjectName(u"cb_accent_follow_system_row_layout")
        self.cb_accent_follow_system_row_layout.setHorizontalSpacing(12)
        self.cb_accent_follow_system_row_layout.setContentsMargins(0, 0, 0, 0)
        self.cb_accent_follow_system_title = QLabel(self.cb_accent_follow_system_row)
        self.cb_accent_follow_system_title.setObjectName(u"cb_accent_follow_system_title")
        self.cb_accent_follow_system_title.setMinimumSize(QSize(0, 28))
        self.cb_accent_follow_system_title.setMaximumSize(QSize(16777215, 28))
        self.cb_accent_follow_system_title.setProperty(u"settingTitle", True)

        self.cb_accent_follow_system_row_layout.addWidget(self.cb_accent_follow_system_title, 0, 0, 1, 1)

        self.cb_accent_follow_system = ToggleSwitch(self.cb_accent_follow_system_row)
        self.cb_accent_follow_system.setObjectName(u"cb_accent_follow_system")
        self.cb_accent_follow_system.setBaseSize(QSize(0, 0))
        self.cb_accent_follow_system.setMinimumSize(QSize(44, 26))
        self.cb_accent_follow_system.setMaximumSize(QSize(44, 26))

        self.cb_accent_follow_system_row_layout.addWidget(self.cb_accent_follow_system, 0, 1, 1, 1, Qt.AlignmentFlag.AlignRight|Qt.AlignmentFlag.AlignVCenter)


        self.gb_themeLayout.addWidget(self.cb_accent_follow_system_row)

        self.btn_accent_color_row = QWidget(self.gb_theme)
        self.btn_accent_color_row.setObjectName(u"btn_accent_color_row")
        sizePolicy3.setHeightForWidth(self.btn_accent_color_row.sizePolicy().hasHeightForWidth())
        self.btn_accent_color_row.setSizePolicy(sizePolicy3)
        self.btn_accent_color_row_layout = QGridLayout(self.btn_accent_color_row)
        self.btn_accent_color_row_layout.setSpacing(5)
        self.btn_accent_color_row_layout.setObjectName(u"btn_accent_color_row_layout")
        self.btn_accent_color_row_layout.setHorizontalSpacing(12)
        self.btn_accent_color_row_layout.setContentsMargins(0, 0, 0, 0)
        self.btn_accent_color_title = QLabel(self.btn_accent_color_row)
        self.btn_accent_color_title.setObjectName(u"btn_accent_color_title")
        self.btn_accent_color_title.setMinimumSize(QSize(0, 28))
        self.btn_accent_color_title.setMaximumSize(QSize(16777215, 28))
        self.btn_accent_color_title.setProperty(u"settingTitle", True)

        self.btn_accent_color_row_layout.addWidget(self.btn_accent_color_title, 0, 0, 1, 1)

        self.btn_accent_color = QPushButton(self.btn_accent_color_row)
        self.btn_accent_color.setObjectName(u"btn_accent_color")
        self.btn_accent_color.setIconSize(QSize(12, 12))
        self.btn_accent_color.setAutoDefault(False)
        self.btn_accent_color.setFlat(True)
        self.btn_accent_color.setMinimumSize(QSize(110, 28))
        self.btn_accent_color.setMaximumSize(QSize(110, 28))

        self.btn_accent_color_row_layout.addWidget(self.btn_accent_color, 0, 1, 1, 1, Qt.AlignmentFlag.AlignRight|Qt.AlignmentFlag.AlignVCenter)


        self.gb_themeLayout.addWidget(self.btn_accent_color_row)


        self.floatingContentLayout.addWidget(self.gb_theme)

        self.gb_text = QGroupBox(self.floating_content)
        self.gb_text.setObjectName(u"gb_text")
        self.gb_text.setAlignment(Qt.AlignmentFlag.AlignLeft)
        sizePolicy1.setHeightForWidth(self.gb_text.sizePolicy().hasHeightForWidth())
        self.gb_text.setSizePolicy(sizePolicy1)
        self.gb_text.setFlat(False)
        self.gb_textLayout = QVBoxLayout(self.gb_text)
        self.gb_textLayout.setSpacing(10)
        self.gb_textLayout.setObjectName(u"gb_textLayout")
        self.gb_textLayout.setContentsMargins(10, 15, 10, 10)
        self.text_typography_grid = QGridLayout()
        self.text_typography_grid.setSpacing(10)
        self.text_typography_grid.setObjectName(u"text_typography_grid")
        self.label_font = QLabel(self.gb_text)
        self.label_font.setObjectName(u"label_font")
        self.label_font.setMinimumSize(QSize(150, 28))
        self.label_font.setMaximumSize(QSize(150, 28))
        self.label_font.setProperty(u"settingTitle", True)

        self.text_typography_grid.addWidget(self.label_font, 0, 0, 1, 1)

        self.cmb_font = QFontComboBox(self.gb_text)
        self.cmb_font.setObjectName(u"cmb_font")
        self.cmb_font.setEditable(False)
        self.cmb_font.setMinimumSize(QSize(0, 28))
        self.cmb_font.setMaximumSize(QSize(16777215, 28))

        self.text_typography_grid.addWidget(self.cmb_font, 0, 1, 1, 2, Qt.AlignmentFlag.AlignRight|Qt.AlignmentFlag.AlignVCenter)

        self.label_font_size = QLabel(self.gb_text)
        self.label_font_size.setObjectName(u"label_font_size")
        self.label_font_size.setMinimumSize(QSize(150, 28))
        self.label_font_size.setMaximumSize(QSize(150, 28))
        self.label_font_size.setProperty(u"settingTitle", True)

        self.text_typography_grid.addWidget(self.label_font_size, 1, 0, 1, 1)

        self.slider_font_size = QSlider(self.gb_text)
        self.slider_font_size.setObjectName(u"slider_font_size")
        self.slider_font_size.setMinimum(5)
        self.slider_font_size.setMaximum(15)
        self.slider_font_size.setValue(10)
        self.slider_font_size.setOrientation(Qt.Orientation.Horizontal)
        self.slider_font_size.setMinimumSize(QSize(0, 28))
        self.slider_font_size.setMaximumSize(QSize(16777215, 28))
        self.slider_font_size.setTracking(False)

        self.text_typography_grid.addWidget(self.slider_font_size, 1, 1, 1, 1)

        self.label_current_font_size = QLabel(self.gb_text)
        self.label_current_font_size.setObjectName(u"label_current_font_size")
        self.label_current_font_size.setAlignment(Qt.AlignmentFlag.AlignRight|Qt.AlignmentFlag.AlignVCenter)
        self.label_current_font_size.setMinimumSize(QSize(60, 28))
        self.label_current_font_size.setMaximumSize(QSize(60, 28))

        self.text_typography_grid.addWidget(self.label_current_font_size, 1, 2, 1, 1)

        self.label_line_interval = QLabel(self.gb_text)
        self.label_line_interval.setObjectName(u"label_line_interval")
        self.label_line_interval.setMinimumSize(QSize(150, 28))
        self.label_line_interval.setMaximumSize(QSize(150, 28))
        self.label_line_interval.setProperty(u"settingTitle", True)

        self.text_typography_grid.addWidget(self.label_line_interval, 2, 0, 1, 1)

        self.slider_line_interval = QSlider(self.gb_text)
        self.slider_line_interval.setObjectName(u"slider_line_interval")
        self.slider_line_interval.setMaximum(20)
        self.slider_line_interval.setValue(3)
        self.slider_line_interval.setOrientation(Qt.Orientation.Horizontal)
        self.slider_line_interval.setMinimumSize(QSize(0, 28))
        self.slider_line_interval.setMaximumSize(QSize(16777215, 28))
        self.slider_line_interval.setTracking(False)

        self.text_typography_grid.addWidget(self.slider_line_interval, 2, 1, 1, 1)

        self.label_current_line_interval = QLabel(self.gb_text)
        self.label_current_line_interval.setObjectName(u"label_current_line_interval")
        self.label_current_line_interval.setAlignment(Qt.AlignmentFlag.AlignRight|Qt.AlignmentFlag.AlignVCenter)
        self.label_current_line_interval.setMinimumSize(QSize(60, 28))
        self.label_current_line_interval.setMaximumSize(QSize(60, 28))

        self.text_typography_grid.addWidget(self.label_current_line_interval, 2, 2, 1, 1)


        self.gb_textLayout.addLayout(self.text_typography_grid)

        self.btn_fg_color_row = QWidget(self.gb_text)
        self.btn_fg_color_row.setObjectName(u"btn_fg_color_row")
        sizePolicy3.setHeightForWidth(self.btn_fg_color_row.sizePolicy().hasHeightForWidth())
        self.btn_fg_color_row.setSizePolicy(sizePolicy3)
        self.btn_fg_color_row_layout = QGridLayout(self.btn_fg_color_row)
        self.btn_fg_color_row_layout.setSpacing(5)
        self.btn_fg_color_row_layout.setObjectName(u"btn_fg_color_row_layout")
        self.btn_fg_color_row_layout.setHorizontalSpacing(12)
        self.btn_fg_color_row_layout.setContentsMargins(0, 0, 0, 0)
        self.btn_fg_color_title = QLabel(self.btn_fg_color_row)
        self.btn_fg_color_title.setObjectName(u"btn_fg_color_title")
        self.btn_fg_color_title.setMinimumSize(QSize(0, 28))
        self.btn_fg_color_title.setMaximumSize(QSize(16777215, 28))
        self.btn_fg_color_title.setProperty(u"settingTitle", True)

        self.btn_fg_color_row_layout.addWidget(self.btn_fg_color_title, 0, 0, 1, 1)

        self.btn_fg_color = QPushButton(self.btn_fg_color_row)
        self.btn_fg_color.setObjectName(u"btn_fg_color")
        self.btn_fg_color.setIconSize(QSize(12, 12))
        self.btn_fg_color.setAutoDefault(False)
        self.btn_fg_color.setFlat(True)
        self.btn_fg_color.setMinimumSize(QSize(110, 28))
        self.btn_fg_color.setMaximumSize(QSize(110, 28))

        self.btn_fg_color_row_layout.addWidget(self.btn_fg_color, 0, 1, 1, 1, Qt.AlignmentFlag.AlignRight|Qt.AlignmentFlag.AlignVCenter)


        self.gb_textLayout.addWidget(self.btn_fg_color_row)

        self.cb_unicolor_row = QWidget(self.gb_text)
        self.cb_unicolor_row.setObjectName(u"cb_unicolor_row")
        sizePolicy2.setHeightForWidth(self.cb_unicolor_row.sizePolicy().hasHeightForWidth())
        self.cb_unicolor_row.setSizePolicy(sizePolicy2)
        self.cb_unicolor_row_layout = QGridLayout(self.cb_unicolor_row)
        self.cb_unicolor_row_layout.setSpacing(5)
        self.cb_unicolor_row_layout.setObjectName(u"cb_unicolor_row_layout")
        self.cb_unicolor_row_layout.setHorizontalSpacing(12)
        self.cb_unicolor_row_layout.setContentsMargins(0, 0, 0, 0)
        self.cb_unicolor_title = QLabel(self.cb_unicolor_row)
        self.cb_unicolor_title.setObjectName(u"cb_unicolor_title")
        self.cb_unicolor_title.setMinimumSize(QSize(0, 28))
        self.cb_unicolor_title.setMaximumSize(QSize(16777215, 28))
        self.cb_unicolor_title.setProperty(u"settingTitle", True)

        self.cb_unicolor_row_layout.addWidget(self.cb_unicolor_title, 0, 0, 1, 1)

        self.cb_unicolor_description = QLabel(self.cb_unicolor_row)
        self.cb_unicolor_description.setObjectName(u"cb_unicolor_description")
        self.cb_unicolor_description.setWordWrap(True)
        self.cb_unicolor_description.setProperty(u"settingDescription", True)
        self.cb_unicolor_description.setMaximumSize(QSize(310, 16777215))
        self.cb_unicolor_description.setAlignment(Qt.AlignmentFlag.AlignLeft|Qt.AlignmentFlag.AlignTop)
        self.cb_unicolor_description.setMinimumSize(QSize(310, 0))

        self.cb_unicolor_row_layout.addWidget(self.cb_unicolor_description, 1, 0, 1, 1)

        self.cb_unicolor = ToggleSwitch(self.cb_unicolor_row)
        self.cb_unicolor.setObjectName(u"cb_unicolor")
        self.cb_unicolor.setBaseSize(QSize(0, 0))
        self.cb_unicolor.setMinimumSize(QSize(44, 26))
        self.cb_unicolor.setMaximumSize(QSize(44, 26))

        self.cb_unicolor_row_layout.addWidget(self.cb_unicolor, 0, 1, 1, 1, Qt.AlignmentFlag.AlignRight|Qt.AlignmentFlag.AlignVCenter)


        self.gb_textLayout.addWidget(self.cb_unicolor_row)

        self.btn_up_color_row = QWidget(self.gb_text)
        self.btn_up_color_row.setObjectName(u"btn_up_color_row")
        sizePolicy3.setHeightForWidth(self.btn_up_color_row.sizePolicy().hasHeightForWidth())
        self.btn_up_color_row.setSizePolicy(sizePolicy3)
        self.btn_up_color_row_layout = QGridLayout(self.btn_up_color_row)
        self.btn_up_color_row_layout.setSpacing(5)
        self.btn_up_color_row_layout.setObjectName(u"btn_up_color_row_layout")
        self.btn_up_color_row_layout.setHorizontalSpacing(12)
        self.btn_up_color_row_layout.setContentsMargins(0, 0, 0, 0)
        self.btn_up_color_title = QLabel(self.btn_up_color_row)
        self.btn_up_color_title.setObjectName(u"btn_up_color_title")
        self.btn_up_color_title.setMinimumSize(QSize(0, 28))
        self.btn_up_color_title.setMaximumSize(QSize(16777215, 28))
        self.btn_up_color_title.setProperty(u"settingTitle", True)

        self.btn_up_color_row_layout.addWidget(self.btn_up_color_title, 0, 0, 1, 1)

        self.btn_up_color = QPushButton(self.btn_up_color_row)
        self.btn_up_color.setObjectName(u"btn_up_color")
        self.btn_up_color.setIconSize(QSize(12, 12))
        self.btn_up_color.setAutoDefault(False)
        self.btn_up_color.setFlat(True)
        self.btn_up_color.setMinimumSize(QSize(110, 28))
        self.btn_up_color.setMaximumSize(QSize(110, 28))

        self.btn_up_color_row_layout.addWidget(self.btn_up_color, 0, 1, 1, 1, Qt.AlignmentFlag.AlignRight|Qt.AlignmentFlag.AlignVCenter)


        self.gb_textLayout.addWidget(self.btn_up_color_row)

        self.btn_down_color_row = QWidget(self.gb_text)
        self.btn_down_color_row.setObjectName(u"btn_down_color_row")
        sizePolicy3.setHeightForWidth(self.btn_down_color_row.sizePolicy().hasHeightForWidth())
        self.btn_down_color_row.setSizePolicy(sizePolicy3)
        self.btn_down_color_row_layout = QGridLayout(self.btn_down_color_row)
        self.btn_down_color_row_layout.setSpacing(5)
        self.btn_down_color_row_layout.setObjectName(u"btn_down_color_row_layout")
        self.btn_down_color_row_layout.setHorizontalSpacing(12)
        self.btn_down_color_row_layout.setContentsMargins(0, 0, 0, 0)
        self.btn_down_color_title = QLabel(self.btn_down_color_row)
        self.btn_down_color_title.setObjectName(u"btn_down_color_title")
        self.btn_down_color_title.setMinimumSize(QSize(0, 28))
        self.btn_down_color_title.setMaximumSize(QSize(16777215, 28))
        self.btn_down_color_title.setProperty(u"settingTitle", True)

        self.btn_down_color_row_layout.addWidget(self.btn_down_color_title, 0, 0, 1, 1)

        self.btn_down_color = QPushButton(self.btn_down_color_row)
        self.btn_down_color.setObjectName(u"btn_down_color")
        self.btn_down_color.setIconSize(QSize(12, 12))
        self.btn_down_color.setAutoDefault(False)
        self.btn_down_color.setFlat(True)
        self.btn_down_color.setMinimumSize(QSize(110, 28))
        self.btn_down_color.setMaximumSize(QSize(110, 28))

        self.btn_down_color_row_layout.addWidget(self.btn_down_color, 0, 1, 1, 1, Qt.AlignmentFlag.AlignRight|Qt.AlignmentFlag.AlignVCenter)


        self.gb_textLayout.addWidget(self.btn_down_color_row)

        self.btn_neutral_color_row = QWidget(self.gb_text)
        self.btn_neutral_color_row.setObjectName(u"btn_neutral_color_row")
        sizePolicy3.setHeightForWidth(self.btn_neutral_color_row.sizePolicy().hasHeightForWidth())
        self.btn_neutral_color_row.setSizePolicy(sizePolicy3)
        self.btn_neutral_color_row_layout = QGridLayout(self.btn_neutral_color_row)
        self.btn_neutral_color_row_layout.setSpacing(5)
        self.btn_neutral_color_row_layout.setObjectName(u"btn_neutral_color_row_layout")
        self.btn_neutral_color_row_layout.setHorizontalSpacing(12)
        self.btn_neutral_color_row_layout.setContentsMargins(0, 0, 0, 0)
        self.btn_neutral_color_title = QLabel(self.btn_neutral_color_row)
        self.btn_neutral_color_title.setObjectName(u"btn_neutral_color_title")
        self.btn_neutral_color_title.setMinimumSize(QSize(0, 28))
        self.btn_neutral_color_title.setMaximumSize(QSize(16777215, 28))
        self.btn_neutral_color_title.setProperty(u"settingTitle", True)

        self.btn_neutral_color_row_layout.addWidget(self.btn_neutral_color_title, 0, 0, 1, 1)

        self.btn_neutral_color = QPushButton(self.btn_neutral_color_row)
        self.btn_neutral_color.setObjectName(u"btn_neutral_color")
        self.btn_neutral_color.setIconSize(QSize(12, 12))
        self.btn_neutral_color.setAutoDefault(False)
        self.btn_neutral_color.setFlat(True)
        self.btn_neutral_color.setMinimumSize(QSize(110, 28))
        self.btn_neutral_color.setMaximumSize(QSize(110, 28))

        self.btn_neutral_color_row_layout.addWidget(self.btn_neutral_color, 0, 1, 1, 1, Qt.AlignmentFlag.AlignRight|Qt.AlignmentFlag.AlignVCenter)


        self.gb_textLayout.addWidget(self.btn_neutral_color_row)


        self.floatingContentLayout.addWidget(self.gb_text)

        self.gb_background = QGroupBox(self.floating_content)
        self.gb_background.setObjectName(u"gb_background")
        self.gb_background.setAlignment(Qt.AlignmentFlag.AlignLeft)
        sizePolicy1.setHeightForWidth(self.gb_background.sizePolicy().hasHeightForWidth())
        self.gb_background.setSizePolicy(sizePolicy1)
        self.gb_background.setFlat(False)
        self.gb_backgroundLayout = QVBoxLayout(self.gb_background)
        self.gb_backgroundLayout.setSpacing(10)
        self.gb_backgroundLayout.setObjectName(u"gb_backgroundLayout")
        self.gb_backgroundLayout.setContentsMargins(10, 15, 10, 10)
        self.btn_bg_color_row = QWidget(self.gb_background)
        self.btn_bg_color_row.setObjectName(u"btn_bg_color_row")
        sizePolicy3.setHeightForWidth(self.btn_bg_color_row.sizePolicy().hasHeightForWidth())
        self.btn_bg_color_row.setSizePolicy(sizePolicy3)
        self.btn_bg_color_row_layout = QGridLayout(self.btn_bg_color_row)
        self.btn_bg_color_row_layout.setSpacing(5)
        self.btn_bg_color_row_layout.setObjectName(u"btn_bg_color_row_layout")
        self.btn_bg_color_row_layout.setHorizontalSpacing(12)
        self.btn_bg_color_row_layout.setContentsMargins(0, 0, 0, 0)
        self.btn_bg_color_title = QLabel(self.btn_bg_color_row)
        self.btn_bg_color_title.setObjectName(u"btn_bg_color_title")
        self.btn_bg_color_title.setMinimumSize(QSize(0, 28))
        self.btn_bg_color_title.setMaximumSize(QSize(16777215, 28))
        self.btn_bg_color_title.setProperty(u"settingTitle", True)

        self.btn_bg_color_row_layout.addWidget(self.btn_bg_color_title, 0, 0, 1, 1)

        self.btn_bg_color = QPushButton(self.btn_bg_color_row)
        self.btn_bg_color.setObjectName(u"btn_bg_color")
        self.btn_bg_color.setIconSize(QSize(12, 12))
        self.btn_bg_color.setAutoDefault(False)
        self.btn_bg_color.setFlat(True)
        self.btn_bg_color.setMinimumSize(QSize(110, 28))
        self.btn_bg_color.setMaximumSize(QSize(110, 28))

        self.btn_bg_color_row_layout.addWidget(self.btn_bg_color, 0, 1, 1, 1, Qt.AlignmentFlag.AlignRight|Qt.AlignmentFlag.AlignVCenter)


        self.gb_backgroundLayout.addWidget(self.btn_bg_color_row)

        self.float_bg_style_row = QWidget(self.gb_background)
        self.float_bg_style_row.setObjectName(u"float_bg_style_row")
        sizePolicy2.setHeightForWidth(self.float_bg_style_row.sizePolicy().hasHeightForWidth())
        self.float_bg_style_row.setSizePolicy(sizePolicy2)
        self.float_bg_style_row_layout = QGridLayout(self.float_bg_style_row)
        self.float_bg_style_row_layout.setSpacing(5)
        self.float_bg_style_row_layout.setObjectName(u"float_bg_style_row_layout")
        self.float_bg_style_row_layout.setHorizontalSpacing(12)
        self.float_bg_style_row_layout.setContentsMargins(0, 0, 0, 0)
        self.float_bg_style_title = QLabel(self.float_bg_style_row)
        self.float_bg_style_title.setObjectName(u"float_bg_style_title")
        self.float_bg_style_title.setMinimumSize(QSize(0, 28))
        self.float_bg_style_title.setMaximumSize(QSize(16777215, 28))
        self.float_bg_style_title.setProperty(u"settingTitle", True)

        self.float_bg_style_row_layout.addWidget(self.float_bg_style_title, 0, 0, 1, 1)

        self.float_bg_style_description = QLabel(self.float_bg_style_row)
        self.float_bg_style_description.setObjectName(u"float_bg_style_description")
        self.float_bg_style_description.setWordWrap(True)
        self.float_bg_style_description.setProperty(u"settingDescription", True)
        self.float_bg_style_description.setAlignment(Qt.AlignmentFlag.AlignLeft|Qt.AlignmentFlag.AlignTop)

        self.float_bg_style_row_layout.addWidget(self.float_bg_style_description, 1, 0, 1, 2)

        self.float_bg_style_options = QWidget(self.float_bg_style_row)
        self.float_bg_style_options.setObjectName(u"float_bg_style_options")
        self.float_bg_style_options_layout = QHBoxLayout(self.float_bg_style_options)
        self.float_bg_style_options_layout.setSpacing(2)
        self.float_bg_style_options_layout.setObjectName(u"float_bg_style_options_layout")
        self.float_bg_style_options_layout.setContentsMargins(0, 0, 0, 0)
        self.rb_float_bg_transparent = QRadioButton(self.float_bg_style_options)
        self.rb_float_bg_transparent.setObjectName(u"rb_float_bg_transparent")
        self.rb_float_bg_transparent.setMinimumSize(QSize(68, 26))
        self.rb_float_bg_transparent.setMaximumSize(QSize(16777215, 26))

        self.float_bg_style_options_layout.addWidget(self.rb_float_bg_transparent)

        self.rb_float_bg_blur = QRadioButton(self.float_bg_style_options)
        self.rb_float_bg_blur.setObjectName(u"rb_float_bg_blur")
        self.rb_float_bg_blur.setMinimumSize(QSize(68, 26))
        self.rb_float_bg_blur.setMaximumSize(QSize(16777215, 26))

        self.float_bg_style_options_layout.addWidget(self.rb_float_bg_blur)

        self.rb_float_bg_glass = QRadioButton(self.float_bg_style_options)
        self.rb_float_bg_glass.setObjectName(u"rb_float_bg_glass")
        self.rb_float_bg_glass.setMinimumSize(QSize(68, 26))
        self.rb_float_bg_glass.setMaximumSize(QSize(16777215, 26))

        self.float_bg_style_options_layout.addWidget(self.rb_float_bg_glass)


        self.float_bg_style_row_layout.addWidget(self.float_bg_style_options, 0, 1, 1, 1, Qt.AlignmentFlag.AlignRight|Qt.AlignmentFlag.AlignVCenter)


        self.gb_backgroundLayout.addWidget(self.float_bg_style_row)

        self.float_opacity_grid = QGridLayout()
        self.float_opacity_grid.setSpacing(10)
        self.float_opacity_grid.setObjectName(u"float_opacity_grid")
        self.label_bg = QLabel(self.gb_background)
        self.label_bg.setObjectName(u"label_bg")
        self.label_bg.setMinimumSize(QSize(150, 28))
        self.label_bg.setMaximumSize(QSize(150, 28))
        self.label_bg.setProperty(u"settingTitle", True)

        self.float_opacity_grid.addWidget(self.label_bg, 0, 0, 1, 1)

        self.slider_bg_alpha = QSlider(self.gb_background)
        self.slider_bg_alpha.setObjectName(u"slider_bg_alpha")
        self.slider_bg_alpha.setMinimum(1)
        self.slider_bg_alpha.setMaximum(100)
        self.slider_bg_alpha.setValue(60)
        self.slider_bg_alpha.setOrientation(Qt.Orientation.Horizontal)
        self.slider_bg_alpha.setMinimumSize(QSize(0, 28))
        self.slider_bg_alpha.setMaximumSize(QSize(16777215, 28))
        self.slider_bg_alpha.setTracking(False)

        self.float_opacity_grid.addWidget(self.slider_bg_alpha, 0, 1, 1, 1)

        self.label_bg_alpha = QLabel(self.gb_background)
        self.label_bg_alpha.setObjectName(u"label_bg_alpha")
        self.label_bg_alpha.setAlignment(Qt.AlignmentFlag.AlignRight|Qt.AlignmentFlag.AlignVCenter)
        self.label_bg_alpha.setMinimumSize(QSize(60, 28))
        self.label_bg_alpha.setMaximumSize(QSize(60, 28))

        self.float_opacity_grid.addWidget(self.label_bg_alpha, 0, 2, 1, 1)

        self.label_all = QLabel(self.gb_background)
        self.label_all.setObjectName(u"label_all")
        self.label_all.setMinimumSize(QSize(150, 28))
        self.label_all.setMaximumSize(QSize(150, 28))
        self.label_all.setProperty(u"settingTitle", True)

        self.float_opacity_grid.addWidget(self.label_all, 1, 0, 1, 1)

        self.slider_all_alpha = QSlider(self.gb_background)
        self.slider_all_alpha.setObjectName(u"slider_all_alpha")
        self.slider_all_alpha.setMinimum(10)
        self.slider_all_alpha.setMaximum(100)
        self.slider_all_alpha.setValue(80)
        self.slider_all_alpha.setOrientation(Qt.Orientation.Horizontal)
        self.slider_all_alpha.setMinimumSize(QSize(0, 28))
        self.slider_all_alpha.setMaximumSize(QSize(16777215, 28))
        self.slider_all_alpha.setTracking(False)

        self.float_opacity_grid.addWidget(self.slider_all_alpha, 1, 1, 1, 1)

        self.label_all_alpha = QLabel(self.gb_background)
        self.label_all_alpha.setObjectName(u"label_all_alpha")
        self.label_all_alpha.setAlignment(Qt.AlignmentFlag.AlignRight|Qt.AlignmentFlag.AlignVCenter)
        self.label_all_alpha.setMinimumSize(QSize(60, 28))
        self.label_all_alpha.setMaximumSize(QSize(60, 28))

        self.float_opacity_grid.addWidget(self.label_all_alpha, 1, 2, 1, 1)


        self.gb_backgroundLayout.addLayout(self.float_opacity_grid)

        self.chart_sync_opacity_row = QWidget(self.gb_background)
        self.chart_sync_opacity_row.setObjectName(u"chart_sync_opacity_row")
        sizePolicy2.setHeightForWidth(self.chart_sync_opacity_row.sizePolicy().hasHeightForWidth())
        self.chart_sync_opacity_row.setSizePolicy(sizePolicy2)
        self.chart_sync_opacity_layout = QGridLayout(self.chart_sync_opacity_row)
        self.chart_sync_opacity_layout.setSpacing(5)
        self.chart_sync_opacity_layout.setObjectName(u"chart_sync_opacity_layout")
        self.chart_sync_opacity_layout.setHorizontalSpacing(12)
        self.chart_sync_opacity_layout.setContentsMargins(0, 0, 0, 0)
        self.chart_sync_opacity_title = QLabel(self.chart_sync_opacity_row)
        self.chart_sync_opacity_title.setObjectName(u"chart_sync_opacity_title")
        self.chart_sync_opacity_title.setMinimumSize(QSize(0, 28))
        self.chart_sync_opacity_title.setMaximumSize(QSize(16777215, 28))
        self.chart_sync_opacity_title.setProperty(u"settingTitle", True)

        self.chart_sync_opacity_layout.addWidget(self.chart_sync_opacity_title, 0, 0, 1, 1)

        self.cb_chart_sync_opacity = ToggleSwitch(self.chart_sync_opacity_row)
        self.cb_chart_sync_opacity.setObjectName(u"cb_chart_sync_opacity")
        self.cb_chart_sync_opacity.setBaseSize(QSize(0, 0))
        self.cb_chart_sync_opacity.setMinimumSize(QSize(44, 26))
        self.cb_chart_sync_opacity.setMaximumSize(QSize(44, 26))

        self.chart_sync_opacity_layout.addWidget(self.cb_chart_sync_opacity, 0, 1, 1, 1, Qt.AlignmentFlag.AlignRight|Qt.AlignmentFlag.AlignVCenter)


        self.gb_backgroundLayout.addWidget(self.chart_sync_opacity_row)

        self.chart_bg_style_row = QWidget(self.gb_background)
        self.chart_bg_style_row.setObjectName(u"chart_bg_style_row")
        sizePolicy2.setHeightForWidth(self.chart_bg_style_row.sizePolicy().hasHeightForWidth())
        self.chart_bg_style_row.setSizePolicy(sizePolicy2)
        self.chart_bg_style_row_layout = QGridLayout(self.chart_bg_style_row)
        self.chart_bg_style_row_layout.setSpacing(5)
        self.chart_bg_style_row_layout.setObjectName(u"chart_bg_style_row_layout")
        self.chart_bg_style_row_layout.setHorizontalSpacing(12)
        self.chart_bg_style_row_layout.setContentsMargins(0, 0, 0, 0)
        self.chart_bg_style_title = QLabel(self.chart_bg_style_row)
        self.chart_bg_style_title.setObjectName(u"chart_bg_style_title")
        self.chart_bg_style_title.setMinimumSize(QSize(0, 28))
        self.chart_bg_style_title.setMaximumSize(QSize(16777215, 28))
        self.chart_bg_style_title.setProperty(u"settingTitle", True)

        self.chart_bg_style_row_layout.addWidget(self.chart_bg_style_title, 0, 0, 1, 1)

        self.chart_bg_style_description = QLabel(self.chart_bg_style_row)
        self.chart_bg_style_description.setObjectName(u"chart_bg_style_description")
        self.chart_bg_style_description.setWordWrap(True)
        self.chart_bg_style_description.setProperty(u"settingDescription", True)
        self.chart_bg_style_description.setAlignment(Qt.AlignmentFlag.AlignLeft|Qt.AlignmentFlag.AlignTop)

        self.chart_bg_style_row_layout.addWidget(self.chart_bg_style_description, 1, 0, 1, 2)

        self.chart_bg_style_options = QWidget(self.chart_bg_style_row)
        self.chart_bg_style_options.setObjectName(u"chart_bg_style_options")
        self.chart_bg_style_options_layout = QHBoxLayout(self.chart_bg_style_options)
        self.chart_bg_style_options_layout.setSpacing(2)
        self.chart_bg_style_options_layout.setObjectName(u"chart_bg_style_options_layout")
        self.chart_bg_style_options_layout.setContentsMargins(0, 0, 0, 0)
        self.rb_chart_bg_transparent = QRadioButton(self.chart_bg_style_options)
        self.rb_chart_bg_transparent.setObjectName(u"rb_chart_bg_transparent")
        self.rb_chart_bg_transparent.setMinimumSize(QSize(68, 26))
        self.rb_chart_bg_transparent.setMaximumSize(QSize(16777215, 26))

        self.chart_bg_style_options_layout.addWidget(self.rb_chart_bg_transparent)

        self.rb_chart_bg_blur = QRadioButton(self.chart_bg_style_options)
        self.rb_chart_bg_blur.setObjectName(u"rb_chart_bg_blur")
        self.rb_chart_bg_blur.setMinimumSize(QSize(68, 26))
        self.rb_chart_bg_blur.setMaximumSize(QSize(16777215, 26))

        self.chart_bg_style_options_layout.addWidget(self.rb_chart_bg_blur)

        self.rb_chart_bg_glass = QRadioButton(self.chart_bg_style_options)
        self.rb_chart_bg_glass.setObjectName(u"rb_chart_bg_glass")
        self.rb_chart_bg_glass.setMinimumSize(QSize(68, 26))
        self.rb_chart_bg_glass.setMaximumSize(QSize(16777215, 26))

        self.chart_bg_style_options_layout.addWidget(self.rb_chart_bg_glass)


        self.chart_bg_style_row_layout.addWidget(self.chart_bg_style_options, 0, 1, 1, 1, Qt.AlignmentFlag.AlignRight|Qt.AlignmentFlag.AlignVCenter)


        self.gb_backgroundLayout.addWidget(self.chart_bg_style_row)

        self.chart_opacity_grid = QGridLayout()
        self.chart_opacity_grid.setSpacing(10)
        self.chart_opacity_grid.setObjectName(u"chart_opacity_grid")
        self.label_chart_bg = QLabel(self.gb_background)
        self.label_chart_bg.setObjectName(u"label_chart_bg")
        self.label_chart_bg.setMinimumSize(QSize(150, 28))
        self.label_chart_bg.setMaximumSize(QSize(150, 28))
        self.label_chart_bg.setProperty(u"settingTitle", True)

        self.chart_opacity_grid.addWidget(self.label_chart_bg, 0, 0, 1, 1)

        self.slider_chart_bg_alpha = QSlider(self.gb_background)
        self.slider_chart_bg_alpha.setObjectName(u"slider_chart_bg_alpha")
        self.slider_chart_bg_alpha.setMinimum(1)
        self.slider_chart_bg_alpha.setMaximum(100)
        self.slider_chart_bg_alpha.setValue(60)
        self.slider_chart_bg_alpha.setOrientation(Qt.Orientation.Horizontal)
        self.slider_chart_bg_alpha.setMinimumSize(QSize(0, 28))
        self.slider_chart_bg_alpha.setMaximumSize(QSize(16777215, 28))
        self.slider_chart_bg_alpha.setTracking(False)

        self.chart_opacity_grid.addWidget(self.slider_chart_bg_alpha, 0, 1, 1, 1)

        self.label_chart_bg_alpha = QLabel(self.gb_background)
        self.label_chart_bg_alpha.setObjectName(u"label_chart_bg_alpha")
        self.label_chart_bg_alpha.setAlignment(Qt.AlignmentFlag.AlignRight|Qt.AlignmentFlag.AlignVCenter)
        self.label_chart_bg_alpha.setMinimumSize(QSize(60, 28))
        self.label_chart_bg_alpha.setMaximumSize(QSize(60, 28))

        self.chart_opacity_grid.addWidget(self.label_chart_bg_alpha, 0, 2, 1, 1)

        self.label_chart_all = QLabel(self.gb_background)
        self.label_chart_all.setObjectName(u"label_chart_all")
        self.label_chart_all.setMinimumSize(QSize(150, 28))
        self.label_chart_all.setMaximumSize(QSize(150, 28))
        self.label_chart_all.setProperty(u"settingTitle", True)

        self.chart_opacity_grid.addWidget(self.label_chart_all, 1, 0, 1, 1)

        self.slider_chart_all_alpha = QSlider(self.gb_background)
        self.slider_chart_all_alpha.setObjectName(u"slider_chart_all_alpha")
        self.slider_chart_all_alpha.setMinimum(10)
        self.slider_chart_all_alpha.setMaximum(100)
        self.slider_chart_all_alpha.setValue(80)
        self.slider_chart_all_alpha.setOrientation(Qt.Orientation.Horizontal)
        self.slider_chart_all_alpha.setMinimumSize(QSize(0, 28))
        self.slider_chart_all_alpha.setMaximumSize(QSize(16777215, 28))
        self.slider_chart_all_alpha.setTracking(False)

        self.chart_opacity_grid.addWidget(self.slider_chart_all_alpha, 1, 1, 1, 1)

        self.label_chart_all_alpha = QLabel(self.gb_background)
        self.label_chart_all_alpha.setObjectName(u"label_chart_all_alpha")
        self.label_chart_all_alpha.setAlignment(Qt.AlignmentFlag.AlignRight|Qt.AlignmentFlag.AlignVCenter)
        self.label_chart_all_alpha.setMinimumSize(QSize(60, 28))
        self.label_chart_all_alpha.setMaximumSize(QSize(60, 28))

        self.chart_opacity_grid.addWidget(self.label_chart_all_alpha, 1, 2, 1, 1)


        self.gb_backgroundLayout.addLayout(self.chart_opacity_grid)


        self.floatingContentLayout.addWidget(self.gb_background)

        self.gb_icon = QGroupBox(self.floating_content)
        self.gb_icon.setObjectName(u"gb_icon")
        self.gb_icon.setAlignment(Qt.AlignmentFlag.AlignLeft)
        sizePolicy1.setHeightForWidth(self.gb_icon.sizePolicy().hasHeightForWidth())
        self.gb_icon.setSizePolicy(sizePolicy1)
        self.gb_icon.setFlat(False)
        self.gb_iconLayout = QVBoxLayout(self.gb_icon)
        self.gb_iconLayout.setSpacing(10)
        self.gb_iconLayout.setObjectName(u"gb_iconLayout")
        self.gb_iconLayout.setContentsMargins(10, 15, 10, 10)
        self.iconChoicesRow = QHBoxLayout()
        self.iconChoicesRow.setSpacing(22)
        self.iconChoicesRow.setObjectName(u"iconChoicesRow")
        self.iconClassicLayout = QVBoxLayout()
        self.iconClassicLayout.setSpacing(4)
        self.iconClassicLayout.setObjectName(u"iconClassicLayout")
        self.iconClassicButtons = QHBoxLayout()
        self.iconClassicButtons.setSpacing(6)
        self.iconClassicButtons.setObjectName(u"iconClassicButtons")
        self.btn_icon_lightClassic = QPushButton(self.gb_icon)
        self.btn_icon_lightClassic.setObjectName(u"btn_icon_lightClassic")
        icon = QIcon()
        icon.addFile(u":/StockWidget.ico", QSize(), QIcon.Mode.Normal, QIcon.State.Off)
        self.btn_icon_lightClassic.setIcon(icon)
        self.btn_icon_lightClassic.setIconSize(QSize(32, 32))
        self.btn_icon_lightClassic.setCheckable(True)
        self.btn_icon_lightClassic.setAutoExclusive(True)
        self.btn_icon_lightClassic.setAutoDefault(False)
        self.btn_icon_lightClassic.setFlat(True)
        self.btn_icon_lightClassic.setMinimumSize(QSize(40, 40))
        self.btn_icon_lightClassic.setMaximumSize(QSize(40, 40))

        self.iconClassicButtons.addWidget(self.btn_icon_lightClassic, 0, Qt.AlignmentFlag.AlignHCenter)

        self.btn_icon_darkClassic = QPushButton(self.gb_icon)
        self.btn_icon_darkClassic.setObjectName(u"btn_icon_darkClassic")
        icon1 = QIcon()
        icon1.addFile(u":/DarkSW.ico", QSize(), QIcon.Mode.Normal, QIcon.State.Off)
        self.btn_icon_darkClassic.setIcon(icon1)
        self.btn_icon_darkClassic.setIconSize(QSize(32, 32))
        self.btn_icon_darkClassic.setCheckable(True)
        self.btn_icon_darkClassic.setAutoExclusive(True)
        self.btn_icon_darkClassic.setAutoDefault(False)
        self.btn_icon_darkClassic.setFlat(True)
        self.btn_icon_darkClassic.setMinimumSize(QSize(40, 40))
        self.btn_icon_darkClassic.setMaximumSize(QSize(40, 40))

        self.iconClassicButtons.addWidget(self.btn_icon_darkClassic, 0, Qt.AlignmentFlag.AlignHCenter)


        self.iconClassicLayout.addLayout(self.iconClassicButtons)

        self.iconClassicCaption = QLabel(self.gb_icon)
        self.iconClassicCaption.setObjectName(u"iconClassicCaption")
        self.iconClassicCaption.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.iconClassicCaption.setProperty(u"settingDescription", True)

        self.iconClassicLayout.addWidget(self.iconClassicCaption)


        self.iconChoicesRow.addLayout(self.iconClassicLayout)

        self.iconFocusLayout = QVBoxLayout()
        self.iconFocusLayout.setSpacing(4)
        self.iconFocusLayout.setObjectName(u"iconFocusLayout")
        self.iconFocusButtons = QHBoxLayout()
        self.iconFocusButtons.setSpacing(6)
        self.iconFocusButtons.setObjectName(u"iconFocusButtons")
        self.btn_icon_lightG = QPushButton(self.gb_icon)
        self.btn_icon_lightG.setObjectName(u"btn_icon_lightG")
        icon2 = QIcon()
        icon2.addFile(u":/Light_Focus.ico", QSize(), QIcon.Mode.Normal, QIcon.State.Off)
        self.btn_icon_lightG.setIcon(icon2)
        self.btn_icon_lightG.setIconSize(QSize(32, 32))
        self.btn_icon_lightG.setCheckable(True)
        self.btn_icon_lightG.setAutoExclusive(True)
        self.btn_icon_lightG.setAutoDefault(False)
        self.btn_icon_lightG.setFlat(True)
        self.btn_icon_lightG.setMinimumSize(QSize(40, 40))
        self.btn_icon_lightG.setMaximumSize(QSize(40, 40))

        self.iconFocusButtons.addWidget(self.btn_icon_lightG, 0, Qt.AlignmentFlag.AlignHCenter)

        self.btn_icon_darkG = QPushButton(self.gb_icon)
        self.btn_icon_darkG.setObjectName(u"btn_icon_darkG")
        icon3 = QIcon()
        icon3.addFile(u":/Dark_Focus.ico", QSize(), QIcon.Mode.Normal, QIcon.State.Off)
        self.btn_icon_darkG.setIcon(icon3)
        self.btn_icon_darkG.setIconSize(QSize(32, 32))
        self.btn_icon_darkG.setCheckable(True)
        self.btn_icon_darkG.setAutoExclusive(True)
        self.btn_icon_darkG.setAutoDefault(False)
        self.btn_icon_darkG.setFlat(True)
        self.btn_icon_darkG.setMinimumSize(QSize(40, 40))
        self.btn_icon_darkG.setMaximumSize(QSize(40, 40))

        self.iconFocusButtons.addWidget(self.btn_icon_darkG, 0, Qt.AlignmentFlag.AlignHCenter)


        self.iconFocusLayout.addLayout(self.iconFocusButtons)

        self.iconFocusCaption = QLabel(self.gb_icon)
        self.iconFocusCaption.setObjectName(u"iconFocusCaption")
        self.iconFocusCaption.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.iconFocusCaption.setProperty(u"settingDescription", True)

        self.iconFocusLayout.addWidget(self.iconFocusCaption)


        self.iconChoicesRow.addLayout(self.iconFocusLayout)

        self.iconDefaultLayout = QVBoxLayout()
        self.iconDefaultLayout.setSpacing(4)
        self.iconDefaultLayout.setObjectName(u"iconDefaultLayout")
        self.iconDefaultButtons = QHBoxLayout()
        self.iconDefaultButtons.setSpacing(6)
        self.iconDefaultButtons.setObjectName(u"iconDefaultButtons")
        self.btn_icon_default = QPushButton(self.gb_icon)
        self.btn_icon_default.setObjectName(u"btn_icon_default")
        icon4 = QIcon()
        icon4.addFile(u":/Light_Default.ico", QSize(), QIcon.Mode.Normal, QIcon.State.Off)
        self.btn_icon_default.setIcon(icon4)
        self.btn_icon_default.setIconSize(QSize(32, 32))
        self.btn_icon_default.setCheckable(True)
        self.btn_icon_default.setAutoExclusive(True)
        self.btn_icon_default.setAutoDefault(False)
        self.btn_icon_default.setFlat(True)
        self.btn_icon_default.setMinimumSize(QSize(40, 40))
        self.btn_icon_default.setMaximumSize(QSize(40, 40))

        self.iconDefaultButtons.addWidget(self.btn_icon_default, 0, Qt.AlignmentFlag.AlignHCenter)

        self.btn_icon_dark = QPushButton(self.gb_icon)
        self.btn_icon_dark.setObjectName(u"btn_icon_dark")
        icon5 = QIcon()
        icon5.addFile(u":/Dark_Default.ico", QSize(), QIcon.Mode.Normal, QIcon.State.Off)
        self.btn_icon_dark.setIcon(icon5)
        self.btn_icon_dark.setIconSize(QSize(32, 32))
        self.btn_icon_dark.setCheckable(True)
        self.btn_icon_dark.setAutoExclusive(True)
        self.btn_icon_dark.setAutoDefault(False)
        self.btn_icon_dark.setFlat(True)
        self.btn_icon_dark.setMinimumSize(QSize(40, 40))
        self.btn_icon_dark.setMaximumSize(QSize(40, 40))

        self.iconDefaultButtons.addWidget(self.btn_icon_dark, 0, Qt.AlignmentFlag.AlignHCenter)


        self.iconDefaultLayout.addLayout(self.iconDefaultButtons)

        self.iconDefaultCaption = QLabel(self.gb_icon)
        self.iconDefaultCaption.setObjectName(u"iconDefaultCaption")
        self.iconDefaultCaption.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.iconDefaultCaption.setProperty(u"settingDescription", True)

        self.iconDefaultLayout.addWidget(self.iconDefaultCaption)


        self.iconChoicesRow.addLayout(self.iconDefaultLayout)

        self.iconCustomLayout = QVBoxLayout()
        self.iconCustomLayout.setSpacing(4)
        self.iconCustomLayout.setObjectName(u"iconCustomLayout")
        self.iconCustomButtons = QHBoxLayout()
        self.iconCustomButtons.setSpacing(6)
        self.iconCustomButtons.setObjectName(u"iconCustomButtons")
        self.btn_icon_custom = CustomIconButton(self.gb_icon)
        self.btn_icon_custom.setObjectName(u"btn_icon_custom")
        self.btn_icon_custom.setIconSize(QSize(32, 32))
        self.btn_icon_custom.setCheckable(True)
        self.btn_icon_custom.setAutoExclusive(True)
        self.btn_icon_custom.setAutoDefault(False)
        self.btn_icon_custom.setFlat(True)
        self.btn_icon_custom.setMinimumSize(QSize(40, 40))
        self.btn_icon_custom.setMaximumSize(QSize(40, 40))

        self.iconCustomButtons.addWidget(self.btn_icon_custom, 0, Qt.AlignmentFlag.AlignHCenter)


        self.iconCustomLayout.addLayout(self.iconCustomButtons)

        self.iconCustomCaption = QLabel(self.gb_icon)
        self.iconCustomCaption.setObjectName(u"iconCustomCaption")
        self.iconCustomCaption.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.iconCustomCaption.setProperty(u"settingDescription", True)

        self.iconCustomLayout.addWidget(self.iconCustomCaption)


        self.iconChoicesRow.addLayout(self.iconCustomLayout)

        self.iconChoicesRowSpacer = QSpacerItem(0, 0, QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Minimum)

        self.iconChoicesRow.addItem(self.iconChoicesRowSpacer)


        self.gb_iconLayout.addLayout(self.iconChoicesRow)


        self.floatingContentLayout.addWidget(self.gb_icon)

        self.floatingBottomSpacer = QSpacerItem(0, 0, QSizePolicy.Policy.Minimum, QSizePolicy.Policy.Expanding)

        self.floatingContentLayout.addItem(self.floatingBottomSpacer)

        self.floating_scroll.setWidget(self.floating_content)

        self.floatingPageLayout.addWidget(self.floating_scroll)

        self.settings_pages.addWidget(self.floating)
        self.taskbar = QWidget()
        self.taskbar.setObjectName(u"taskbar")
        self.taskbarPageLayout = QVBoxLayout(self.taskbar)
        self.taskbarPageLayout.setSpacing(0)
        self.taskbarPageLayout.setObjectName(u"taskbarPageLayout")
        self.taskbarPageLayout.setContentsMargins(0, 0, 0, 0)
        self.taskbar_scroll = QScrollArea(self.taskbar)
        self.taskbar_scroll.setObjectName(u"taskbar_scroll")
        self.taskbar_scroll.setFrameShape(QFrame.Shape.NoFrame)
        self.taskbar_scroll.setWidgetResizable(True)
        self.taskbar_scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.taskbar_content = QWidget()
        self.taskbar_content.setObjectName(u"taskbar_content")
        self.taskbarContentLayout = QVBoxLayout(self.taskbar_content)
        self.taskbarContentLayout.setSpacing(14)
        self.taskbarContentLayout.setObjectName(u"taskbarContentLayout")
        self.taskbarContentLayout.setContentsMargins(20, 20, 20, 20)
        self.taskbar_title = QLabel(self.taskbar_content)
        self.taskbar_title.setObjectName(u"taskbar_title")
        self.taskbar_title.setMinimumSize(QSize(0, 30))
        self.taskbar_title.setMaximumSize(QSize(16777215, 30))

        self.taskbarContentLayout.addWidget(self.taskbar_title)

        self.taskbar_settings = QWidget(self.taskbar_content)
        self.taskbar_settings.setObjectName(u"taskbar_settings")
        sizePolicy2.setHeightForWidth(self.taskbar_settings.sizePolicy().hasHeightForWidth())
        self.taskbar_settings.setSizePolicy(sizePolicy2)
        self.taskbar_settings_outer = QVBoxLayout(self.taskbar_settings)
        self.taskbar_settings_outer.setSpacing(10)
        self.taskbar_settings_outer.setObjectName(u"taskbar_settings_outer")
        self.taskbar_settings_outer.setContentsMargins(0, 0, 0, 0)
        self.taskbar_enabled_row = QWidget(self.taskbar_settings)
        self.taskbar_enabled_row.setObjectName(u"taskbar_enabled_row")
        sizePolicy3.setHeightForWidth(self.taskbar_enabled_row.sizePolicy().hasHeightForWidth())
        self.taskbar_enabled_row.setSizePolicy(sizePolicy3)
        self.taskbar_enabled_row_layout = QGridLayout(self.taskbar_enabled_row)
        self.taskbar_enabled_row_layout.setSpacing(5)
        self.taskbar_enabled_row_layout.setObjectName(u"taskbar_enabled_row_layout")
        self.taskbar_enabled_row_layout.setHorizontalSpacing(12)
        self.taskbar_enabled_row_layout.setContentsMargins(14, 0, 14, 0)
        self.taskbar_enabled_title = QLabel(self.taskbar_enabled_row)
        self.taskbar_enabled_title.setObjectName(u"taskbar_enabled_title")
        self.taskbar_enabled_title.setMinimumSize(QSize(0, 28))
        self.taskbar_enabled_title.setMaximumSize(QSize(16777215, 28))
        self.taskbar_enabled_title.setProperty(u"settingTitle", True)

        self.taskbar_enabled_row_layout.addWidget(self.taskbar_enabled_title, 0, 0, 1, 1)

        self.taskbar_enabled_description = QLabel(self.taskbar_enabled_row)
        self.taskbar_enabled_description.setObjectName(u"taskbar_enabled_description")
        self.taskbar_enabled_description.setWordWrap(True)
        self.taskbar_enabled_description.setProperty(u"settingDescription", True)
        self.taskbar_enabled_description.setMaximumSize(QSize(310, 16777215))
        self.taskbar_enabled_description.setAlignment(Qt.AlignmentFlag.AlignLeft|Qt.AlignmentFlag.AlignTop)
        self.taskbar_enabled_description.setMinimumSize(QSize(310, 0))

        self.taskbar_enabled_row_layout.addWidget(self.taskbar_enabled_description, 1, 0, 1, 1)

        self.taskbar_enabled = ToggleSwitch(self.taskbar_enabled_row)
        self.taskbar_enabled.setObjectName(u"taskbar_enabled")
        self.taskbar_enabled.setMinimumSize(QSize(44, 26))
        self.taskbar_enabled.setMaximumSize(QSize(44, 26))

        self.taskbar_enabled_row_layout.addWidget(self.taskbar_enabled, 0, 1, 1, 1, Qt.AlignmentFlag.AlignRight|Qt.AlignmentFlag.AlignVCenter)


        self.taskbar_settings_outer.addWidget(self.taskbar_enabled_row)

        self.taskbar_settings_body = QWidget(self.taskbar_settings)
        self.taskbar_settings_body.setObjectName(u"taskbar_settings_body")
        self.taskbar_settings_layout = QVBoxLayout(self.taskbar_settings_body)
        self.taskbar_settings_layout.setSpacing(14)
        self.taskbar_settings_layout.setObjectName(u"taskbar_settings_layout")
        self.taskbar_settings_layout.setContentsMargins(0, 0, 0, 0)
        self.taskbar_dual_open_row = QWidget(self.taskbar_settings_body)
        self.taskbar_dual_open_row.setObjectName(u"taskbar_dual_open_row")
        sizePolicy2.setHeightForWidth(self.taskbar_dual_open_row.sizePolicy().hasHeightForWidth())
        self.taskbar_dual_open_row.setSizePolicy(sizePolicy2)
        self.taskbar_dual_open_row_layout = QGridLayout(self.taskbar_dual_open_row)
        self.taskbar_dual_open_row_layout.setSpacing(5)
        self.taskbar_dual_open_row_layout.setObjectName(u"taskbar_dual_open_row_layout")
        self.taskbar_dual_open_row_layout.setHorizontalSpacing(12)
        self.taskbar_dual_open_row_layout.setContentsMargins(14, 0, 14, 0)
        self.taskbar_dual_open_title = QLabel(self.taskbar_dual_open_row)
        self.taskbar_dual_open_title.setObjectName(u"taskbar_dual_open_title")
        self.taskbar_dual_open_title.setMinimumSize(QSize(0, 28))
        self.taskbar_dual_open_title.setMaximumSize(QSize(16777215, 28))
        self.taskbar_dual_open_title.setProperty(u"settingTitle", True)

        self.taskbar_dual_open_row_layout.addWidget(self.taskbar_dual_open_title, 0, 0, 1, 1)

        self.taskbar_dual_open_description = QLabel(self.taskbar_dual_open_row)
        self.taskbar_dual_open_description.setObjectName(u"taskbar_dual_open_description")
        self.taskbar_dual_open_description.setWordWrap(True)
        self.taskbar_dual_open_description.setProperty(u"settingDescription", True)
        self.taskbar_dual_open_description.setMaximumSize(QSize(310, 16777215))
        self.taskbar_dual_open_description.setAlignment(Qt.AlignmentFlag.AlignLeft|Qt.AlignmentFlag.AlignTop)
        self.taskbar_dual_open_description.setMinimumSize(QSize(310, 0))

        self.taskbar_dual_open_row_layout.addWidget(self.taskbar_dual_open_description, 1, 0, 1, 1)

        self.taskbar_dual_open = ToggleSwitch(self.taskbar_dual_open_row)
        self.taskbar_dual_open.setObjectName(u"taskbar_dual_open")
        self.taskbar_dual_open.setMinimumSize(QSize(44, 26))
        self.taskbar_dual_open.setMaximumSize(QSize(44, 26))

        self.taskbar_dual_open_row_layout.addWidget(self.taskbar_dual_open, 0, 1, 1, 1, Qt.AlignmentFlag.AlignRight|Qt.AlignmentFlag.AlignVCenter)


        self.taskbar_settings_layout.addWidget(self.taskbar_dual_open_row)

        self.taskbar_style_settings = QGroupBox(self.taskbar_settings_body)
        self.taskbar_style_settings.setObjectName(u"taskbar_style_settings")
        self.taskbar_style_settings.setFlat(False)
        sizePolicy2.setHeightForWidth(self.taskbar_style_settings.sizePolicy().hasHeightForWidth())
        self.taskbar_style_settings.setSizePolicy(sizePolicy2)
        self.taskbar_style_settings.setAlignment(Qt.AlignmentFlag.AlignLeft)
        self.taskbar_style_settings_outer = QVBoxLayout(self.taskbar_style_settings)
        self.taskbar_style_settings_outer.setSpacing(10)
        self.taskbar_style_settings_outer.setObjectName(u"taskbar_style_settings_outer")
        self.taskbar_style_settings_outer.setContentsMargins(10, 15, 10, 10)
        self.taskbar_style_settings_body = QWidget(self.taskbar_style_settings)
        self.taskbar_style_settings_body.setObjectName(u"taskbar_style_settings_body")
        self.taskbar_style_settings_layout = QVBoxLayout(self.taskbar_style_settings_body)
        self.taskbar_style_settings_layout.setSpacing(10)
        self.taskbar_style_settings_layout.setObjectName(u"taskbar_style_settings_layout")
        self.taskbar_style_settings_layout.setContentsMargins(0, 0, 0, 0)
        self.taskbar_rows_row = QWidget(self.taskbar_style_settings_body)
        self.taskbar_rows_row.setObjectName(u"taskbar_rows_row")
        sizePolicy3.setHeightForWidth(self.taskbar_rows_row.sizePolicy().hasHeightForWidth())
        self.taskbar_rows_row.setSizePolicy(sizePolicy3)
        self.taskbar_rows_row_layout = QGridLayout(self.taskbar_rows_row)
        self.taskbar_rows_row_layout.setSpacing(5)
        self.taskbar_rows_row_layout.setObjectName(u"taskbar_rows_row_layout")
        self.taskbar_rows_row_layout.setHorizontalSpacing(12)
        self.taskbar_rows_row_layout.setContentsMargins(0, 0, 0, 0)
        self.taskbarLimitsLayout_label_0 = QLabel(self.taskbar_rows_row)
        self.taskbarLimitsLayout_label_0.setObjectName(u"taskbarLimitsLayout_label_0")
        self.taskbarLimitsLayout_label_0.setMinimumSize(QSize(0, 28))
        self.taskbarLimitsLayout_label_0.setMaximumSize(QSize(16777215, 28))
        self.taskbarLimitsLayout_label_0.setProperty(u"settingTitle", True)

        self.taskbar_rows_row_layout.addWidget(self.taskbarLimitsLayout_label_0, 0, 0, 1, 1)

        self.taskbar_rows = QSpinBox(self.taskbar_rows_row)
        self.taskbar_rows.setObjectName(u"taskbar_rows")
        self.taskbar_rows.setMinimum(1)
        self.taskbar_rows.setMaximum(4)
        self.taskbar_rows.setValue(3)
        self.taskbar_rows.setMinimumSize(QSize(100, 28))
        self.taskbar_rows.setMaximumSize(QSize(100, 28))

        self.taskbar_rows_row_layout.addWidget(self.taskbar_rows, 0, 1, 1, 1, Qt.AlignmentFlag.AlignRight|Qt.AlignmentFlag.AlignVCenter)


        self.taskbar_style_settings_layout.addWidget(self.taskbar_rows_row)

        self.taskbarStyleValuesLayout = QGridLayout()
        self.taskbarStyleValuesLayout.setSpacing(10)
        self.taskbarStyleValuesLayout.setObjectName(u"taskbarStyleValuesLayout")
        self.taskbar_style_settings_layout_label_3 = QLabel(self.taskbar_style_settings_body)
        self.taskbar_style_settings_layout_label_3.setObjectName(u"taskbar_style_settings_layout_label_3")
        self.taskbar_style_settings_layout_label_3.setMinimumSize(QSize(100, 28))
        self.taskbar_style_settings_layout_label_3.setMaximumSize(QSize(100, 28))
        self.taskbar_style_settings_layout_label_3.setProperty(u"settingTitle", True)

        self.taskbarStyleValuesLayout.addWidget(self.taskbar_style_settings_layout_label_3, 1, 0, 1, 1)

        self.taskbar_opacity_pct = QSlider(self.taskbar_style_settings_body)
        self.taskbar_opacity_pct.setObjectName(u"taskbar_opacity_pct")
        self.taskbar_opacity_pct.setMinimum(10)
        self.taskbar_opacity_pct.setMaximum(100)
        self.taskbar_opacity_pct.setOrientation(Qt.Orientation.Horizontal)
        self.taskbar_opacity_pct.setValue(50)
        self.taskbar_opacity_pct.setMinimumSize(QSize(0, 28))
        self.taskbar_opacity_pct.setMaximumSize(QSize(16777215, 28))
        self.taskbar_opacity_pct.setTracking(False)

        self.taskbarStyleValuesLayout.addWidget(self.taskbar_opacity_pct, 1, 1, 1, 1)

        self.taskbar_opacity_pct_label = QLabel(self.taskbar_style_settings_body)
        self.taskbar_opacity_pct_label.setObjectName(u"taskbar_opacity_pct_label")
        self.taskbar_opacity_pct_label.setAlignment(Qt.AlignmentFlag.AlignRight|Qt.AlignmentFlag.AlignVCenter)
        self.taskbar_opacity_pct_label.setMinimumSize(QSize(60, 28))
        self.taskbar_opacity_pct_label.setMaximumSize(QSize(60, 28))

        self.taskbarStyleValuesLayout.addWidget(self.taskbar_opacity_pct_label, 1, 2, 1, 1)

        self.taskbar_size_title = QLabel(self.taskbar_style_settings_body)
        self.taskbar_size_title.setObjectName(u"taskbar_size_title")
        self.taskbar_size_title.setMinimumSize(QSize(140, 28))
        self.taskbar_size_title.setMaximumSize(QSize(140, 28))
        self.taskbar_size_title.setProperty(u"settingTitle", True)

        self.taskbarStyleValuesLayout.addWidget(self.taskbar_size_title, 0, 0, 1, 1)

        self.taskbar_font_size = QSlider(self.taskbar_style_settings_body)
        self.taskbar_font_size.setObjectName(u"taskbar_font_size")
        self.taskbar_font_size.setMinimum(5)
        self.taskbar_font_size.setMaximum(15)
        self.taskbar_font_size.setValue(8)
        self.taskbar_font_size.setOrientation(Qt.Orientation.Horizontal)
        self.taskbar_font_size.setMinimumSize(QSize(0, 28))
        self.taskbar_font_size.setMaximumSize(QSize(16777215, 28))
        self.taskbar_font_size.setTracking(False)

        self.taskbarStyleValuesLayout.addWidget(self.taskbar_font_size, 0, 1, 1, 1)

        self.taskbar_font_size_label = QLabel(self.taskbar_style_settings_body)
        self.taskbar_font_size_label.setObjectName(u"taskbar_font_size_label")
        self.taskbar_font_size_label.setAlignment(Qt.AlignmentFlag.AlignRight|Qt.AlignmentFlag.AlignVCenter)
        self.taskbar_font_size_label.setMinimumSize(QSize(60, 28))
        self.taskbar_font_size_label.setMaximumSize(QSize(60, 28))

        self.taskbarStyleValuesLayout.addWidget(self.taskbar_font_size_label, 0, 2, 1, 1)


        self.taskbar_style_settings_layout.addLayout(self.taskbarStyleValuesLayout)

        self.taskbar_auto_color_row = QWidget(self.taskbar_style_settings_body)
        self.taskbar_auto_color_row.setObjectName(u"taskbar_auto_color_row")
        sizePolicy3.setHeightForWidth(self.taskbar_auto_color_row.sizePolicy().hasHeightForWidth())
        self.taskbar_auto_color_row.setSizePolicy(sizePolicy3)
        self.taskbar_auto_color_row_layout = QGridLayout(self.taskbar_auto_color_row)
        self.taskbar_auto_color_row_layout.setSpacing(5)
        self.taskbar_auto_color_row_layout.setObjectName(u"taskbar_auto_color_row_layout")
        self.taskbar_auto_color_row_layout.setHorizontalSpacing(12)
        self.taskbar_auto_color_row_layout.setContentsMargins(0, 0, 0, 0)
        self.taskbar_auto_color_title = QLabel(self.taskbar_auto_color_row)
        self.taskbar_auto_color_title.setObjectName(u"taskbar_auto_color_title")
        self.taskbar_auto_color_title.setMinimumSize(QSize(0, 28))
        self.taskbar_auto_color_title.setMaximumSize(QSize(16777215, 28))
        self.taskbar_auto_color_title.setProperty(u"settingTitle", True)

        self.taskbar_auto_color_row_layout.addWidget(self.taskbar_auto_color_title, 0, 0, 1, 1)

        self.taskbar_auto_color_description = QLabel(self.taskbar_auto_color_row)
        self.taskbar_auto_color_description.setObjectName(u"taskbar_auto_color_description")
        self.taskbar_auto_color_description.setWordWrap(True)
        self.taskbar_auto_color_description.setProperty(u"settingDescription", True)
        self.taskbar_auto_color_description.setMaximumSize(QSize(310, 16777215))
        self.taskbar_auto_color_description.setAlignment(Qt.AlignmentFlag.AlignLeft|Qt.AlignmentFlag.AlignTop)
        self.taskbar_auto_color_description.setMinimumSize(QSize(310, 0))

        self.taskbar_auto_color_row_layout.addWidget(self.taskbar_auto_color_description, 1, 0, 1, 1)

        self.taskbar_auto_color = ToggleSwitch(self.taskbar_auto_color_row)
        self.taskbar_auto_color.setObjectName(u"taskbar_auto_color")
        self.taskbar_auto_color.setMinimumSize(QSize(44, 26))
        self.taskbar_auto_color.setMaximumSize(QSize(44, 26))
        self.taskbar_auto_color.setChecked(True)

        self.taskbar_auto_color_row_layout.addWidget(self.taskbar_auto_color, 0, 1, 1, 1, Qt.AlignmentFlag.AlignRight|Qt.AlignmentFlag.AlignVCenter)


        self.taskbar_style_settings_layout.addWidget(self.taskbar_auto_color_row)

        self.btn_taskbar_color_row = QWidget(self.taskbar_style_settings_body)
        self.btn_taskbar_color_row.setObjectName(u"btn_taskbar_color_row")
        sizePolicy3.setHeightForWidth(self.btn_taskbar_color_row.sizePolicy().hasHeightForWidth())
        self.btn_taskbar_color_row.setSizePolicy(sizePolicy3)
        self.btn_taskbar_color_row_layout = QGridLayout(self.btn_taskbar_color_row)
        self.btn_taskbar_color_row_layout.setSpacing(5)
        self.btn_taskbar_color_row_layout.setObjectName(u"btn_taskbar_color_row_layout")
        self.btn_taskbar_color_row_layout.setHorizontalSpacing(12)
        self.btn_taskbar_color_row_layout.setContentsMargins(0, 0, 0, 0)
        self.taskbar_color_caption = QLabel(self.btn_taskbar_color_row)
        self.taskbar_color_caption.setObjectName(u"taskbar_color_caption")
        self.taskbar_color_caption.setMinimumSize(QSize(0, 28))
        self.taskbar_color_caption.setMaximumSize(QSize(16777215, 28))
        self.taskbar_color_caption.setProperty(u"settingTitle", True)

        self.btn_taskbar_color_row_layout.addWidget(self.taskbar_color_caption, 0, 0, 1, 1)

        self.btn_taskbar_color_description = QLabel(self.btn_taskbar_color_row)
        self.btn_taskbar_color_description.setObjectName(u"btn_taskbar_color_description")
        self.btn_taskbar_color_description.setWordWrap(True)
        self.btn_taskbar_color_description.setProperty(u"settingDescription", True)
        self.btn_taskbar_color_description.setMaximumSize(QSize(310, 16777215))
        self.btn_taskbar_color_description.setAlignment(Qt.AlignmentFlag.AlignLeft|Qt.AlignmentFlag.AlignTop)
        self.btn_taskbar_color_description.setMinimumSize(QSize(310, 0))

        self.btn_taskbar_color_row_layout.addWidget(self.btn_taskbar_color_description, 1, 0, 1, 1)

        self.btn_taskbar_color = QPushButton(self.btn_taskbar_color_row)
        self.btn_taskbar_color.setObjectName(u"btn_taskbar_color")
        self.btn_taskbar_color.setFlat(True)
        self.btn_taskbar_color.setAutoDefault(False)
        self.btn_taskbar_color.setIconSize(QSize(12, 12))
        self.btn_taskbar_color.setMinimumSize(QSize(110, 28))
        self.btn_taskbar_color.setMaximumSize(QSize(110, 28))

        self.btn_taskbar_color_row_layout.addWidget(self.btn_taskbar_color, 0, 1, 1, 1, Qt.AlignmentFlag.AlignRight|Qt.AlignmentFlag.AlignVCenter)


        self.taskbar_style_settings_layout.addWidget(self.btn_taskbar_color_row)


        self.taskbar_style_settings_outer.addWidget(self.taskbar_style_settings_body)


        self.taskbar_settings_layout.addWidget(self.taskbar_style_settings)

        self.taskbar_metric_settings = QGroupBox(self.taskbar_settings_body)
        self.taskbar_metric_settings.setObjectName(u"taskbar_metric_settings")
        self.taskbar_metric_settings.setFlat(False)
        sizePolicy2.setHeightForWidth(self.taskbar_metric_settings.sizePolicy().hasHeightForWidth())
        self.taskbar_metric_settings.setSizePolicy(sizePolicy2)
        self.taskbar_metric_settings.setAlignment(Qt.AlignmentFlag.AlignLeft)
        self.taskbar_metric_settings_outer = QVBoxLayout(self.taskbar_metric_settings)
        self.taskbar_metric_settings_outer.setSpacing(10)
        self.taskbar_metric_settings_outer.setObjectName(u"taskbar_metric_settings_outer")
        self.taskbar_metric_settings_outer.setContentsMargins(10, 15, 10, 10)
        self.taskbar_sync_metrics_row = QWidget(self.taskbar_metric_settings)
        self.taskbar_sync_metrics_row.setObjectName(u"taskbar_sync_metrics_row")
        sizePolicy3.setHeightForWidth(self.taskbar_sync_metrics_row.sizePolicy().hasHeightForWidth())
        self.taskbar_sync_metrics_row.setSizePolicy(sizePolicy3)
        self.taskbar_sync_metrics_row_layout = QGridLayout(self.taskbar_sync_metrics_row)
        self.taskbar_sync_metrics_row_layout.setSpacing(5)
        self.taskbar_sync_metrics_row_layout.setObjectName(u"taskbar_sync_metrics_row_layout")
        self.taskbar_sync_metrics_row_layout.setHorizontalSpacing(12)
        self.taskbar_sync_metrics_row_layout.setContentsMargins(0, 0, 0, 0)
        self.taskbar_sync_metrics_title = QLabel(self.taskbar_sync_metrics_row)
        self.taskbar_sync_metrics_title.setObjectName(u"taskbar_sync_metrics_title")
        self.taskbar_sync_metrics_title.setMinimumSize(QSize(0, 28))
        self.taskbar_sync_metrics_title.setMaximumSize(QSize(16777215, 28))
        self.taskbar_sync_metrics_title.setProperty(u"settingTitle", True)

        self.taskbar_sync_metrics_row_layout.addWidget(self.taskbar_sync_metrics_title, 0, 0, 1, 1)

        self.taskbar_sync_metrics_description = QLabel(self.taskbar_sync_metrics_row)
        self.taskbar_sync_metrics_description.setObjectName(u"taskbar_sync_metrics_description")
        self.taskbar_sync_metrics_description.setWordWrap(True)
        self.taskbar_sync_metrics_description.setProperty(u"settingDescription", True)
        self.taskbar_sync_metrics_description.setMaximumSize(QSize(310, 16777215))
        self.taskbar_sync_metrics_description.setAlignment(Qt.AlignmentFlag.AlignLeft|Qt.AlignmentFlag.AlignTop)
        self.taskbar_sync_metrics_description.setMinimumSize(QSize(310, 0))

        self.taskbar_sync_metrics_row_layout.addWidget(self.taskbar_sync_metrics_description, 1, 0, 1, 1)

        self.taskbar_sync_metrics = ToggleSwitch(self.taskbar_sync_metrics_row)
        self.taskbar_sync_metrics.setObjectName(u"taskbar_sync_metrics")
        self.taskbar_sync_metrics.setMinimumSize(QSize(44, 26))
        self.taskbar_sync_metrics.setMaximumSize(QSize(44, 26))

        self.taskbar_sync_metrics_row_layout.addWidget(self.taskbar_sync_metrics, 0, 1, 1, 1, Qt.AlignmentFlag.AlignRight|Qt.AlignmentFlag.AlignVCenter)


        self.taskbar_metric_settings_outer.addWidget(self.taskbar_sync_metrics_row)

        self.taskbar_metric_settings_body = QWidget(self.taskbar_metric_settings)
        self.taskbar_metric_settings_body.setObjectName(u"taskbar_metric_settings_body")
        self.taskbar_metric_settings_layout = QVBoxLayout(self.taskbar_metric_settings_body)
        self.taskbar_metric_settings_layout.setSpacing(10)
        self.taskbar_metric_settings_layout.setObjectName(u"taskbar_metric_settings_layout")
        self.taskbar_metric_settings_layout.setContentsMargins(0, 0, 0, 0)
        self.taskbar_metric_pool = MetricPoolWidget(self.taskbar_metric_settings_body)
        self.taskbar_metric_pool.setObjectName(u"taskbar_metric_pool")

        self.taskbar_metric_settings_layout.addWidget(self.taskbar_metric_pool)


        self.taskbar_metric_settings_outer.addWidget(self.taskbar_metric_settings_body)


        self.taskbar_settings_layout.addWidget(self.taskbar_metric_settings)

        self.taskbar_paging_settings = QGroupBox(self.taskbar_settings_body)
        self.taskbar_paging_settings.setObjectName(u"taskbar_paging_settings")
        self.taskbar_paging_settings.setFlat(False)
        sizePolicy2.setHeightForWidth(self.taskbar_paging_settings.sizePolicy().hasHeightForWidth())
        self.taskbar_paging_settings.setSizePolicy(sizePolicy2)
        self.taskbar_paging_settings.setAlignment(Qt.AlignmentFlag.AlignLeft)
        self.taskbar_paging_settings_outer = QVBoxLayout(self.taskbar_paging_settings)
        self.taskbar_paging_settings_outer.setSpacing(10)
        self.taskbar_paging_settings_outer.setObjectName(u"taskbar_paging_settings_outer")
        self.taskbar_paging_settings_outer.setContentsMargins(10, 15, 10, 10)
        self.taskbar_sync_paging_row = QWidget(self.taskbar_paging_settings)
        self.taskbar_sync_paging_row.setObjectName(u"taskbar_sync_paging_row")
        sizePolicy3.setHeightForWidth(self.taskbar_sync_paging_row.sizePolicy().hasHeightForWidth())
        self.taskbar_sync_paging_row.setSizePolicy(sizePolicy3)
        self.taskbar_sync_paging_row_layout = QGridLayout(self.taskbar_sync_paging_row)
        self.taskbar_sync_paging_row_layout.setSpacing(5)
        self.taskbar_sync_paging_row_layout.setObjectName(u"taskbar_sync_paging_row_layout")
        self.taskbar_sync_paging_row_layout.setHorizontalSpacing(12)
        self.taskbar_sync_paging_row_layout.setContentsMargins(0, 0, 0, 0)
        self.taskbar_sync_paging_title = QLabel(self.taskbar_sync_paging_row)
        self.taskbar_sync_paging_title.setObjectName(u"taskbar_sync_paging_title")
        self.taskbar_sync_paging_title.setMinimumSize(QSize(0, 28))
        self.taskbar_sync_paging_title.setMaximumSize(QSize(16777215, 28))
        self.taskbar_sync_paging_title.setProperty(u"settingTitle", True)

        self.taskbar_sync_paging_row_layout.addWidget(self.taskbar_sync_paging_title, 0, 0, 1, 1)

        self.taskbar_sync_paging_description = QLabel(self.taskbar_sync_paging_row)
        self.taskbar_sync_paging_description.setObjectName(u"taskbar_sync_paging_description")
        self.taskbar_sync_paging_description.setWordWrap(True)
        self.taskbar_sync_paging_description.setProperty(u"settingDescription", True)
        self.taskbar_sync_paging_description.setMaximumSize(QSize(310, 16777215))
        self.taskbar_sync_paging_description.setAlignment(Qt.AlignmentFlag.AlignLeft|Qt.AlignmentFlag.AlignTop)
        self.taskbar_sync_paging_description.setMinimumSize(QSize(310, 0))

        self.taskbar_sync_paging_row_layout.addWidget(self.taskbar_sync_paging_description, 1, 0, 1, 1)

        self.taskbar_sync_paging = ToggleSwitch(self.taskbar_sync_paging_row)
        self.taskbar_sync_paging.setObjectName(u"taskbar_sync_paging")
        self.taskbar_sync_paging.setMinimumSize(QSize(44, 26))
        self.taskbar_sync_paging.setMaximumSize(QSize(44, 26))

        self.taskbar_sync_paging_row_layout.addWidget(self.taskbar_sync_paging, 0, 1, 1, 1, Qt.AlignmentFlag.AlignRight|Qt.AlignmentFlag.AlignVCenter)


        self.taskbar_paging_settings_outer.addWidget(self.taskbar_sync_paging_row)

        self.taskbar_paging_settings_body = QWidget(self.taskbar_paging_settings)
        self.taskbar_paging_settings_body.setObjectName(u"taskbar_paging_settings_body")
        self.taskbar_paging_settings_layout = QVBoxLayout(self.taskbar_paging_settings_body)
        self.taskbar_paging_settings_layout.setSpacing(10)
        self.taskbar_paging_settings_layout.setObjectName(u"taskbar_paging_settings_layout")
        self.taskbar_paging_settings_layout.setContentsMargins(0, 0, 0, 0)
        self.taskbarPagingValuesLayout = QGridLayout()
        self.taskbarPagingValuesLayout.setSpacing(10)
        self.taskbarPagingValuesLayout.setObjectName(u"taskbarPagingValuesLayout")
        self.taskbar_paging_settings_layout_label_0 = QLabel(self.taskbar_paging_settings_body)
        self.taskbar_paging_settings_layout_label_0.setObjectName(u"taskbar_paging_settings_layout_label_0")
        self.taskbar_paging_settings_layout_label_0.setMinimumSize(QSize(100, 28))
        self.taskbar_paging_settings_layout_label_0.setMaximumSize(QSize(100, 28))
        self.taskbar_paging_settings_layout_label_0.setProperty(u"settingTitle", True)

        self.taskbarPagingValuesLayout.addWidget(self.taskbar_paging_settings_layout_label_0, 0, 0, 1, 1)

        self.taskbar_page_mode = QComboBox(self.taskbar_paging_settings_body)
        self.taskbar_page_mode.addItem("")
        self.taskbar_page_mode.addItem("")
        self.taskbar_page_mode.addItem("")
        self.taskbar_page_mode.setObjectName(u"taskbar_page_mode")
        self.taskbar_page_mode.setMinimumSize(QSize(140, 28))
        self.taskbar_page_mode.setMaximumSize(QSize(140, 28))

        self.taskbarPagingValuesLayout.addWidget(self.taskbar_page_mode, 0, 1, 1, 1, Qt.AlignmentFlag.AlignRight|Qt.AlignmentFlag.AlignVCenter)

        self.taskbar_paging_settings_layout_label_1 = QLabel(self.taskbar_paging_settings_body)
        self.taskbar_paging_settings_layout_label_1.setObjectName(u"taskbar_paging_settings_layout_label_1")
        self.taskbar_paging_settings_layout_label_1.setMinimumSize(QSize(100, 28))
        self.taskbar_paging_settings_layout_label_1.setMaximumSize(QSize(100, 28))
        self.taskbar_paging_settings_layout_label_1.setProperty(u"settingTitle", True)

        self.taskbarPagingValuesLayout.addWidget(self.taskbar_paging_settings_layout_label_1, 1, 0, 1, 1)

        self.taskbar_page_interval = QSpinBox(self.taskbar_paging_settings_body)
        self.taskbar_page_interval.setObjectName(u"taskbar_page_interval")
        self.taskbar_page_interval.setMinimum(1)
        self.taskbar_page_interval.setMaximum(3600)
        self.taskbar_page_interval.setValue(5)
        self.taskbar_page_interval.setMinimumSize(QSize(140, 28))
        self.taskbar_page_interval.setMaximumSize(QSize(140, 28))

        self.taskbarPagingValuesLayout.addWidget(self.taskbar_page_interval, 1, 1, 1, 1, Qt.AlignmentFlag.AlignRight|Qt.AlignmentFlag.AlignVCenter)


        self.taskbar_paging_settings_layout.addLayout(self.taskbarPagingValuesLayout)


        self.taskbar_paging_settings_outer.addWidget(self.taskbar_paging_settings_body)


        self.taskbar_settings_layout.addWidget(self.taskbar_paging_settings)

        self.taskbar_split_settings = QGroupBox(self.taskbar_settings_body)
        self.taskbar_split_settings.setObjectName(u"taskbar_split_settings")
        self.taskbar_split_settings.setFlat(False)
        sizePolicy2.setHeightForWidth(self.taskbar_split_settings.sizePolicy().hasHeightForWidth())
        self.taskbar_split_settings.setSizePolicy(sizePolicy2)
        self.taskbar_split_settings.setAlignment(Qt.AlignmentFlag.AlignLeft)
        self.taskbar_split_settings_outer = QVBoxLayout(self.taskbar_split_settings)
        self.taskbar_split_settings_outer.setSpacing(10)
        self.taskbar_split_settings_outer.setObjectName(u"taskbar_split_settings_outer")
        self.taskbar_split_settings_outer.setContentsMargins(10, 15, 10, 10)
        self.taskbar_sync_split_row = QWidget(self.taskbar_split_settings)
        self.taskbar_sync_split_row.setObjectName(u"taskbar_sync_split_row")
        sizePolicy3.setHeightForWidth(self.taskbar_sync_split_row.sizePolicy().hasHeightForWidth())
        self.taskbar_sync_split_row.setSizePolicy(sizePolicy3)
        self.taskbar_sync_split_row_layout = QGridLayout(self.taskbar_sync_split_row)
        self.taskbar_sync_split_row_layout.setSpacing(5)
        self.taskbar_sync_split_row_layout.setObjectName(u"taskbar_sync_split_row_layout")
        self.taskbar_sync_split_row_layout.setHorizontalSpacing(12)
        self.taskbar_sync_split_row_layout.setContentsMargins(0, 0, 0, 0)
        self.taskbar_sync_split_title = QLabel(self.taskbar_sync_split_row)
        self.taskbar_sync_split_title.setObjectName(u"taskbar_sync_split_title")
        self.taskbar_sync_split_title.setMinimumSize(QSize(0, 28))
        self.taskbar_sync_split_title.setMaximumSize(QSize(16777215, 28))
        self.taskbar_sync_split_title.setProperty(u"settingTitle", True)

        self.taskbar_sync_split_row_layout.addWidget(self.taskbar_sync_split_title, 0, 0, 1, 1)

        self.taskbar_sync_split_description = QLabel(self.taskbar_sync_split_row)
        self.taskbar_sync_split_description.setObjectName(u"taskbar_sync_split_description")
        self.taskbar_sync_split_description.setWordWrap(True)
        self.taskbar_sync_split_description.setProperty(u"settingDescription", True)
        self.taskbar_sync_split_description.setMaximumSize(QSize(310, 16777215))
        self.taskbar_sync_split_description.setAlignment(Qt.AlignmentFlag.AlignLeft|Qt.AlignmentFlag.AlignTop)
        self.taskbar_sync_split_description.setMinimumSize(QSize(310, 0))

        self.taskbar_sync_split_row_layout.addWidget(self.taskbar_sync_split_description, 1, 0, 1, 1)

        self.taskbar_sync_split = ToggleSwitch(self.taskbar_sync_split_row)
        self.taskbar_sync_split.setObjectName(u"taskbar_sync_split")
        self.taskbar_sync_split.setMinimumSize(QSize(44, 26))
        self.taskbar_sync_split.setMaximumSize(QSize(44, 26))

        self.taskbar_sync_split_row_layout.addWidget(self.taskbar_sync_split, 0, 1, 1, 1, Qt.AlignmentFlag.AlignRight|Qt.AlignmentFlag.AlignVCenter)


        self.taskbar_split_settings_outer.addWidget(self.taskbar_sync_split_row)

        self.taskbar_split_settings_body = QWidget(self.taskbar_split_settings)
        self.taskbar_split_settings_body.setObjectName(u"taskbar_split_settings_body")
        self.taskbar_split_settings_layout = QVBoxLayout(self.taskbar_split_settings_body)
        self.taskbar_split_settings_layout.setSpacing(10)
        self.taskbar_split_settings_layout.setObjectName(u"taskbar_split_settings_layout")
        self.taskbar_split_settings_layout.setContentsMargins(0, 0, 0, 0)
        self.taskbar_split_enabled_row = QWidget(self.taskbar_split_settings_body)
        self.taskbar_split_enabled_row.setObjectName(u"taskbar_split_enabled_row")
        sizePolicy2.setHeightForWidth(self.taskbar_split_enabled_row.sizePolicy().hasHeightForWidth())
        self.taskbar_split_enabled_row.setSizePolicy(sizePolicy2)
        self.taskbar_split_enabled_row_layout = QGridLayout(self.taskbar_split_enabled_row)
        self.taskbar_split_enabled_row_layout.setSpacing(5)
        self.taskbar_split_enabled_row_layout.setObjectName(u"taskbar_split_enabled_row_layout")
        self.taskbar_split_enabled_row_layout.setHorizontalSpacing(12)
        self.taskbar_split_enabled_row_layout.setContentsMargins(0, 0, 0, 0)
        self.taskbar_split_enabled_title = QLabel(self.taskbar_split_enabled_row)
        self.taskbar_split_enabled_title.setObjectName(u"taskbar_split_enabled_title")
        self.taskbar_split_enabled_title.setMinimumSize(QSize(0, 28))
        self.taskbar_split_enabled_title.setMaximumSize(QSize(16777215, 28))
        self.taskbar_split_enabled_title.setProperty(u"settingTitle", True)

        self.taskbar_split_enabled_row_layout.addWidget(self.taskbar_split_enabled_title, 0, 0, 1, 1)

        self.taskbar_split_enabled = ToggleSwitch(self.taskbar_split_enabled_row)
        self.taskbar_split_enabled.setObjectName(u"taskbar_split_enabled")
        self.taskbar_split_enabled.setMinimumSize(QSize(44, 26))
        self.taskbar_split_enabled.setMaximumSize(QSize(44, 26))

        self.taskbar_split_enabled_row_layout.addWidget(self.taskbar_split_enabled, 0, 1, 1, 1, Qt.AlignmentFlag.AlignRight|Qt.AlignmentFlag.AlignVCenter)


        self.taskbar_split_settings_layout.addWidget(self.taskbar_split_enabled_row)

        self.taskbar_split_separator_row = QWidget(self.taskbar_split_settings_body)
        self.taskbar_split_separator_row.setObjectName(u"taskbar_split_separator_row")
        sizePolicy2.setHeightForWidth(self.taskbar_split_separator_row.sizePolicy().hasHeightForWidth())
        self.taskbar_split_separator_row.setSizePolicy(sizePolicy2)
        self.taskbar_split_separator_row_layout = QGridLayout(self.taskbar_split_separator_row)
        self.taskbar_split_separator_row_layout.setSpacing(5)
        self.taskbar_split_separator_row_layout.setObjectName(u"taskbar_split_separator_row_layout")
        self.taskbar_split_separator_row_layout.setHorizontalSpacing(12)
        self.taskbar_split_separator_row_layout.setContentsMargins(0, 0, 0, 0)
        self.taskbar_split_separator_title = QLabel(self.taskbar_split_separator_row)
        self.taskbar_split_separator_title.setObjectName(u"taskbar_split_separator_title")
        self.taskbar_split_separator_title.setMinimumSize(QSize(0, 28))
        self.taskbar_split_separator_title.setMaximumSize(QSize(16777215, 28))
        self.taskbar_split_separator_title.setProperty(u"settingTitle", True)

        self.taskbar_split_separator_row_layout.addWidget(self.taskbar_split_separator_title, 0, 0, 1, 1)

        self.taskbar_split_separator = ToggleSwitch(self.taskbar_split_separator_row)
        self.taskbar_split_separator.setObjectName(u"taskbar_split_separator")
        self.taskbar_split_separator.setMinimumSize(QSize(44, 26))
        self.taskbar_split_separator.setMaximumSize(QSize(44, 26))

        self.taskbar_split_separator_row_layout.addWidget(self.taskbar_split_separator, 0, 1, 1, 1, Qt.AlignmentFlag.AlignRight|Qt.AlignmentFlag.AlignVCenter)


        self.taskbar_split_settings_layout.addWidget(self.taskbar_split_separator_row)


        self.taskbar_split_settings_outer.addWidget(self.taskbar_split_settings_body)


        self.taskbar_settings_layout.addWidget(self.taskbar_split_settings)


        self.taskbar_settings_outer.addWidget(self.taskbar_settings_body)


        self.taskbarContentLayout.addWidget(self.taskbar_settings)

        self.menubar_settings = QWidget(self.taskbar_content)
        self.menubar_settings.setObjectName(u"menubar_settings")
        sizePolicy2.setHeightForWidth(self.menubar_settings.sizePolicy().hasHeightForWidth())
        self.menubar_settings.setSizePolicy(sizePolicy2)
        self.menubar_settings_outer = QVBoxLayout(self.menubar_settings)
        self.menubar_settings_outer.setSpacing(10)
        self.menubar_settings_outer.setObjectName(u"menubar_settings_outer")
        self.menubar_settings_outer.setContentsMargins(0, 0, 0, 0)
        self.menubar_enabled_row = QWidget(self.menubar_settings)
        self.menubar_enabled_row.setObjectName(u"menubar_enabled_row")
        sizePolicy3.setHeightForWidth(self.menubar_enabled_row.sizePolicy().hasHeightForWidth())
        self.menubar_enabled_row.setSizePolicy(sizePolicy3)
        self.menubar_enabled_row_layout = QGridLayout(self.menubar_enabled_row)
        self.menubar_enabled_row_layout.setSpacing(5)
        self.menubar_enabled_row_layout.setObjectName(u"menubar_enabled_row_layout")
        self.menubar_enabled_row_layout.setHorizontalSpacing(12)
        self.menubar_enabled_row_layout.setContentsMargins(14, 0, 14, 0)
        self.menubar_enabled_title = QLabel(self.menubar_enabled_row)
        self.menubar_enabled_title.setObjectName(u"menubar_enabled_title")
        self.menubar_enabled_title.setMinimumSize(QSize(0, 28))
        self.menubar_enabled_title.setMaximumSize(QSize(16777215, 28))
        self.menubar_enabled_title.setProperty(u"settingTitle", True)

        self.menubar_enabled_row_layout.addWidget(self.menubar_enabled_title, 0, 0, 1, 1)

        self.menubar_enabled_description = QLabel(self.menubar_enabled_row)
        self.menubar_enabled_description.setObjectName(u"menubar_enabled_description")
        self.menubar_enabled_description.setWordWrap(True)
        self.menubar_enabled_description.setProperty(u"settingDescription", True)
        self.menubar_enabled_description.setMaximumSize(QSize(310, 16777215))
        self.menubar_enabled_description.setAlignment(Qt.AlignmentFlag.AlignLeft|Qt.AlignmentFlag.AlignTop)
        self.menubar_enabled_description.setMinimumSize(QSize(310, 0))

        self.menubar_enabled_row_layout.addWidget(self.menubar_enabled_description, 1, 0, 1, 1)

        self.menubar_enabled = ToggleSwitch(self.menubar_enabled_row)
        self.menubar_enabled.setObjectName(u"menubar_enabled")
        self.menubar_enabled.setMinimumSize(QSize(44, 26))
        self.menubar_enabled.setMaximumSize(QSize(44, 26))

        self.menubar_enabled_row_layout.addWidget(self.menubar_enabled, 0, 1, 1, 1, Qt.AlignmentFlag.AlignRight|Qt.AlignmentFlag.AlignVCenter)


        self.menubar_settings_outer.addWidget(self.menubar_enabled_row)

        self.menubar_settings_body = QWidget(self.menubar_settings)
        self.menubar_settings_body.setObjectName(u"menubar_settings_body")
        self.menubar_settings_layout = QVBoxLayout(self.menubar_settings_body)
        self.menubar_settings_layout.setSpacing(14)
        self.menubar_settings_layout.setObjectName(u"menubar_settings_layout")
        self.menubar_settings_layout.setContentsMargins(0, 0, 0, 0)
        self.menubar_dual_open_row = QWidget(self.menubar_settings_body)
        self.menubar_dual_open_row.setObjectName(u"menubar_dual_open_row")
        sizePolicy2.setHeightForWidth(self.menubar_dual_open_row.sizePolicy().hasHeightForWidth())
        self.menubar_dual_open_row.setSizePolicy(sizePolicy2)
        self.menubar_dual_open_row_layout = QGridLayout(self.menubar_dual_open_row)
        self.menubar_dual_open_row_layout.setSpacing(5)
        self.menubar_dual_open_row_layout.setObjectName(u"menubar_dual_open_row_layout")
        self.menubar_dual_open_row_layout.setHorizontalSpacing(12)
        self.menubar_dual_open_row_layout.setContentsMargins(14, 0, 14, 0)
        self.menubar_dual_open_title = QLabel(self.menubar_dual_open_row)
        self.menubar_dual_open_title.setObjectName(u"menubar_dual_open_title")
        self.menubar_dual_open_title.setMinimumSize(QSize(0, 28))
        self.menubar_dual_open_title.setMaximumSize(QSize(16777215, 28))
        self.menubar_dual_open_title.setProperty(u"settingTitle", True)

        self.menubar_dual_open_row_layout.addWidget(self.menubar_dual_open_title, 0, 0, 1, 1)

        self.menubar_dual_open_description = QLabel(self.menubar_dual_open_row)
        self.menubar_dual_open_description.setObjectName(u"menubar_dual_open_description")
        self.menubar_dual_open_description.setWordWrap(True)
        self.menubar_dual_open_description.setProperty(u"settingDescription", True)
        self.menubar_dual_open_description.setMaximumSize(QSize(310, 16777215))
        self.menubar_dual_open_description.setAlignment(Qt.AlignmentFlag.AlignLeft|Qt.AlignmentFlag.AlignTop)
        self.menubar_dual_open_description.setMinimumSize(QSize(310, 0))

        self.menubar_dual_open_row_layout.addWidget(self.menubar_dual_open_description, 1, 0, 1, 1)

        self.menubar_dual_open = ToggleSwitch(self.menubar_dual_open_row)
        self.menubar_dual_open.setObjectName(u"menubar_dual_open")
        self.menubar_dual_open.setMinimumSize(QSize(44, 26))
        self.menubar_dual_open.setMaximumSize(QSize(44, 26))

        self.menubar_dual_open_row_layout.addWidget(self.menubar_dual_open, 0, 1, 1, 1, Qt.AlignmentFlag.AlignRight|Qt.AlignmentFlag.AlignVCenter)


        self.menubar_settings_layout.addWidget(self.menubar_dual_open_row)

        self.menubar_style_settings = QGroupBox(self.menubar_settings_body)
        self.menubar_style_settings.setObjectName(u"menubar_style_settings")
        self.menubar_style_settings.setFlat(False)
        sizePolicy2.setHeightForWidth(self.menubar_style_settings.sizePolicy().hasHeightForWidth())
        self.menubar_style_settings.setSizePolicy(sizePolicy2)
        self.menubar_style_settings.setAlignment(Qt.AlignmentFlag.AlignLeft)
        self.menubar_style_settings_outer = QVBoxLayout(self.menubar_style_settings)
        self.menubar_style_settings_outer.setSpacing(10)
        self.menubar_style_settings_outer.setObjectName(u"menubar_style_settings_outer")
        self.menubar_style_settings_outer.setContentsMargins(10, 15, 10, 10)
        self.menubar_style_settings_body = QWidget(self.menubar_style_settings)
        self.menubar_style_settings_body.setObjectName(u"menubar_style_settings_body")
        self.menubar_style_settings_layout = QVBoxLayout(self.menubar_style_settings_body)
        self.menubar_style_settings_layout.setSpacing(10)
        self.menubar_style_settings_layout.setObjectName(u"menubar_style_settings_layout")
        self.menubar_style_settings_layout.setContentsMargins(0, 0, 0, 0)
        self.menubar_max_items_row = QWidget(self.menubar_style_settings_body)
        self.menubar_max_items_row.setObjectName(u"menubar_max_items_row")
        sizePolicy3.setHeightForWidth(self.menubar_max_items_row.sizePolicy().hasHeightForWidth())
        self.menubar_max_items_row.setSizePolicy(sizePolicy3)
        self.menubar_max_items_row_layout = QGridLayout(self.menubar_max_items_row)
        self.menubar_max_items_row_layout.setSpacing(5)
        self.menubar_max_items_row_layout.setObjectName(u"menubar_max_items_row_layout")
        self.menubar_max_items_row_layout.setHorizontalSpacing(12)
        self.menubar_max_items_row_layout.setContentsMargins(0, 0, 0, 0)
        self.menubar_max_items_title = QLabel(self.menubar_max_items_row)
        self.menubar_max_items_title.setObjectName(u"menubar_max_items_title")
        self.menubar_max_items_title.setMinimumSize(QSize(0, 28))
        self.menubar_max_items_title.setMaximumSize(QSize(16777215, 28))
        self.menubar_max_items_title.setProperty(u"settingTitle", True)

        self.menubar_max_items_row_layout.addWidget(self.menubar_max_items_title, 0, 0, 1, 1)

        self.menubar_max_items = QSpinBox(self.menubar_max_items_row)
        self.menubar_max_items.setObjectName(u"menubar_max_items")
        self.menubar_max_items.setMinimum(1)
        self.menubar_max_items.setMaximum(4)
        self.menubar_max_items.setValue(4)
        self.menubar_max_items.setMinimumSize(QSize(100, 28))
        self.menubar_max_items.setMaximumSize(QSize(100, 28))

        self.menubar_max_items_row_layout.addWidget(self.menubar_max_items, 0, 1, 1, 1, Qt.AlignmentFlag.AlignRight|Qt.AlignmentFlag.AlignVCenter)


        self.menubar_style_settings_layout.addWidget(self.menubar_max_items_row)

        self.menubarStyleValuesLayout = QGridLayout()
        self.menubarStyleValuesLayout.setSpacing(10)
        self.menubarStyleValuesLayout.setObjectName(u"menubarStyleValuesLayout")
        self.menubar_size_title = QLabel(self.menubar_style_settings_body)
        self.menubar_size_title.setObjectName(u"menubar_size_title")
        self.menubar_size_title.setMinimumSize(QSize(140, 28))
        self.menubar_size_title.setMaximumSize(QSize(140, 28))
        self.menubar_size_title.setProperty(u"settingTitle", True)

        self.menubarStyleValuesLayout.addWidget(self.menubar_size_title, 0, 0, 1, 1)

        self.menubar_font_size = QSlider(self.menubar_style_settings_body)
        self.menubar_font_size.setObjectName(u"menubar_font_size")
        self.menubar_font_size.setMinimum(5)
        self.menubar_font_size.setMaximum(15)
        self.menubar_font_size.setValue(9)
        self.menubar_font_size.setOrientation(Qt.Orientation.Horizontal)
        self.menubar_font_size.setMinimumSize(QSize(0, 28))
        self.menubar_font_size.setMaximumSize(QSize(16777215, 28))
        self.menubar_font_size.setTracking(False)

        self.menubarStyleValuesLayout.addWidget(self.menubar_font_size, 0, 1, 1, 1)

        self.menubar_font_size_label = QLabel(self.menubar_style_settings_body)
        self.menubar_font_size_label.setObjectName(u"menubar_font_size_label")
        self.menubar_font_size_label.setAlignment(Qt.AlignmentFlag.AlignRight|Qt.AlignmentFlag.AlignVCenter)
        self.menubar_font_size_label.setMinimumSize(QSize(60, 28))
        self.menubar_font_size_label.setMaximumSize(QSize(60, 28))

        self.menubarStyleValuesLayout.addWidget(self.menubar_font_size_label, 0, 2, 1, 1)

        self.menubar_opacity_title = QLabel(self.menubar_style_settings_body)
        self.menubar_opacity_title.setObjectName(u"menubar_opacity_title")
        self.menubar_opacity_title.setMinimumSize(QSize(100, 28))
        self.menubar_opacity_title.setMaximumSize(QSize(100, 28))
        self.menubar_opacity_title.setProperty(u"settingTitle", True)

        self.menubarStyleValuesLayout.addWidget(self.menubar_opacity_title, 1, 0, 1, 1)

        self.menubar_opacity_pct = QSlider(self.menubar_style_settings_body)
        self.menubar_opacity_pct.setObjectName(u"menubar_opacity_pct")
        self.menubar_opacity_pct.setMinimum(10)
        self.menubar_opacity_pct.setMaximum(100)
        self.menubar_opacity_pct.setOrientation(Qt.Orientation.Horizontal)
        self.menubar_opacity_pct.setValue(100)
        self.menubar_opacity_pct.setMinimumSize(QSize(0, 28))
        self.menubar_opacity_pct.setMaximumSize(QSize(16777215, 28))
        self.menubar_opacity_pct.setTracking(False)

        self.menubarStyleValuesLayout.addWidget(self.menubar_opacity_pct, 1, 1, 1, 1)

        self.menubar_opacity_pct_label = QLabel(self.menubar_style_settings_body)
        self.menubar_opacity_pct_label.setObjectName(u"menubar_opacity_pct_label")
        self.menubar_opacity_pct_label.setAlignment(Qt.AlignmentFlag.AlignRight|Qt.AlignmentFlag.AlignVCenter)
        self.menubar_opacity_pct_label.setMinimumSize(QSize(60, 28))
        self.menubar_opacity_pct_label.setMaximumSize(QSize(60, 28))

        self.menubarStyleValuesLayout.addWidget(self.menubar_opacity_pct_label, 1, 2, 1, 1)

        self.menubar_item_spacing_title = QLabel(self.menubar_style_settings_body)
        self.menubar_item_spacing_title.setObjectName(u"menubar_item_spacing_title")
        self.menubar_item_spacing_title.setMinimumSize(QSize(100, 28))
        self.menubar_item_spacing_title.setMaximumSize(QSize(100, 28))
        self.menubar_item_spacing_title.setProperty(u"settingTitle", True)

        self.menubarStyleValuesLayout.addWidget(self.menubar_item_spacing_title, 2, 0, 1, 1)

        self.menubar_item_spacing = QSlider(self.menubar_style_settings_body)
        self.menubar_item_spacing.setObjectName(u"menubar_item_spacing")
        self.menubar_item_spacing.setMinimum(0)
        self.menubar_item_spacing.setMaximum(20)
        self.menubar_item_spacing.setOrientation(Qt.Orientation.Horizontal)
        self.menubar_item_spacing.setValue(4)
        self.menubar_item_spacing.setMinimumSize(QSize(0, 28))
        self.menubar_item_spacing.setMaximumSize(QSize(16777215, 28))
        self.menubar_item_spacing.setTracking(False)

        self.menubarStyleValuesLayout.addWidget(self.menubar_item_spacing, 2, 1, 1, 1)

        self.menubar_item_spacing_label = QLabel(self.menubar_style_settings_body)
        self.menubar_item_spacing_label.setObjectName(u"menubar_item_spacing_label")
        self.menubar_item_spacing_label.setAlignment(Qt.AlignmentFlag.AlignRight|Qt.AlignmentFlag.AlignVCenter)
        self.menubar_item_spacing_label.setMinimumSize(QSize(60, 28))
        self.menubar_item_spacing_label.setMaximumSize(QSize(60, 28))

        self.menubarStyleValuesLayout.addWidget(self.menubar_item_spacing_label, 2, 2, 1, 1)


        self.menubar_style_settings_layout.addLayout(self.menubarStyleValuesLayout)

        self.menubar_show_separator_row = QWidget(self.menubar_style_settings_body)
        self.menubar_show_separator_row.setObjectName(u"menubar_show_separator_row")
        sizePolicy3.setHeightForWidth(self.menubar_show_separator_row.sizePolicy().hasHeightForWidth())
        self.menubar_show_separator_row.setSizePolicy(sizePolicy3)
        self.menubar_show_separator_row_layout = QGridLayout(self.menubar_show_separator_row)
        self.menubar_show_separator_row_layout.setSpacing(5)
        self.menubar_show_separator_row_layout.setObjectName(u"menubar_show_separator_row_layout")
        self.menubar_show_separator_row_layout.setHorizontalSpacing(12)
        self.menubar_show_separator_row_layout.setContentsMargins(0, 0, 0, 0)
        self.menubar_show_separator_title = QLabel(self.menubar_show_separator_row)
        self.menubar_show_separator_title.setObjectName(u"menubar_show_separator_title")
        self.menubar_show_separator_title.setMinimumSize(QSize(0, 28))
        self.menubar_show_separator_title.setMaximumSize(QSize(16777215, 28))
        self.menubar_show_separator_title.setProperty(u"settingTitle", True)

        self.menubar_show_separator_row_layout.addWidget(self.menubar_show_separator_title, 0, 0, 1, 1)

        self.menubar_show_separator_description = QLabel(self.menubar_show_separator_row)
        self.menubar_show_separator_description.setObjectName(u"menubar_show_separator_description")
        self.menubar_show_separator_description.setWordWrap(True)
        self.menubar_show_separator_description.setProperty(u"settingDescription", True)
        self.menubar_show_separator_description.setMaximumSize(QSize(310, 16777215))
        self.menubar_show_separator_description.setAlignment(Qt.AlignmentFlag.AlignLeft|Qt.AlignmentFlag.AlignTop)
        self.menubar_show_separator_description.setMinimumSize(QSize(310, 0))

        self.menubar_show_separator_row_layout.addWidget(self.menubar_show_separator_description, 1, 0, 1, 1)

        self.menubar_show_separator = ToggleSwitch(self.menubar_show_separator_row)
        self.menubar_show_separator.setObjectName(u"menubar_show_separator")
        self.menubar_show_separator.setMinimumSize(QSize(44, 26))
        self.menubar_show_separator.setMaximumSize(QSize(44, 26))
        self.menubar_show_separator.setChecked(False)

        self.menubar_show_separator_row_layout.addWidget(self.menubar_show_separator, 0, 1, 1, 1, Qt.AlignmentFlag.AlignRight|Qt.AlignmentFlag.AlignVCenter)


        self.menubar_style_settings_layout.addWidget(self.menubar_show_separator_row)

        self.menubar_auto_color_row = QWidget(self.menubar_style_settings_body)
        self.menubar_auto_color_row.setObjectName(u"menubar_auto_color_row")
        sizePolicy3.setHeightForWidth(self.menubar_auto_color_row.sizePolicy().hasHeightForWidth())
        self.menubar_auto_color_row.setSizePolicy(sizePolicy3)
        self.menubar_auto_color_row_layout = QGridLayout(self.menubar_auto_color_row)
        self.menubar_auto_color_row_layout.setSpacing(5)
        self.menubar_auto_color_row_layout.setObjectName(u"menubar_auto_color_row_layout")
        self.menubar_auto_color_row_layout.setHorizontalSpacing(12)
        self.menubar_auto_color_row_layout.setContentsMargins(0, 0, 0, 0)
        self.menubar_auto_color_title = QLabel(self.menubar_auto_color_row)
        self.menubar_auto_color_title.setObjectName(u"menubar_auto_color_title")
        self.menubar_auto_color_title.setMinimumSize(QSize(0, 28))
        self.menubar_auto_color_title.setMaximumSize(QSize(16777215, 28))
        self.menubar_auto_color_title.setProperty(u"settingTitle", True)

        self.menubar_auto_color_row_layout.addWidget(self.menubar_auto_color_title, 0, 0, 1, 1)

        self.menubar_auto_color_description = QLabel(self.menubar_auto_color_row)
        self.menubar_auto_color_description.setObjectName(u"menubar_auto_color_description")
        self.menubar_auto_color_description.setWordWrap(True)
        self.menubar_auto_color_description.setProperty(u"settingDescription", True)
        self.menubar_auto_color_description.setMaximumSize(QSize(310, 16777215))
        self.menubar_auto_color_description.setAlignment(Qt.AlignmentFlag.AlignLeft|Qt.AlignmentFlag.AlignTop)
        self.menubar_auto_color_description.setMinimumSize(QSize(310, 0))

        self.menubar_auto_color_row_layout.addWidget(self.menubar_auto_color_description, 1, 0, 1, 1)

        self.menubar_auto_color = ToggleSwitch(self.menubar_auto_color_row)
        self.menubar_auto_color.setObjectName(u"menubar_auto_color")
        self.menubar_auto_color.setMinimumSize(QSize(44, 26))
        self.menubar_auto_color.setMaximumSize(QSize(44, 26))
        self.menubar_auto_color.setChecked(True)

        self.menubar_auto_color_row_layout.addWidget(self.menubar_auto_color, 0, 1, 1, 1, Qt.AlignmentFlag.AlignRight|Qt.AlignmentFlag.AlignVCenter)


        self.menubar_style_settings_layout.addWidget(self.menubar_auto_color_row)

        self.btn_menubar_color_row = QWidget(self.menubar_style_settings_body)
        self.btn_menubar_color_row.setObjectName(u"btn_menubar_color_row")
        sizePolicy3.setHeightForWidth(self.btn_menubar_color_row.sizePolicy().hasHeightForWidth())
        self.btn_menubar_color_row.setSizePolicy(sizePolicy3)
        self.btn_menubar_color_row_layout = QGridLayout(self.btn_menubar_color_row)
        self.btn_menubar_color_row_layout.setSpacing(5)
        self.btn_menubar_color_row_layout.setObjectName(u"btn_menubar_color_row_layout")
        self.btn_menubar_color_row_layout.setHorizontalSpacing(12)
        self.btn_menubar_color_row_layout.setContentsMargins(0, 0, 0, 0)
        self.menubar_color_caption = QLabel(self.btn_menubar_color_row)
        self.menubar_color_caption.setObjectName(u"menubar_color_caption")
        self.menubar_color_caption.setMinimumSize(QSize(0, 28))
        self.menubar_color_caption.setMaximumSize(QSize(16777215, 28))
        self.menubar_color_caption.setProperty(u"settingTitle", True)

        self.btn_menubar_color_row_layout.addWidget(self.menubar_color_caption, 0, 0, 1, 1)

        self.btn_menubar_color_description = QLabel(self.btn_menubar_color_row)
        self.btn_menubar_color_description.setObjectName(u"btn_menubar_color_description")
        self.btn_menubar_color_description.setWordWrap(True)
        self.btn_menubar_color_description.setProperty(u"settingDescription", True)
        self.btn_menubar_color_description.setMaximumSize(QSize(310, 16777215))
        self.btn_menubar_color_description.setAlignment(Qt.AlignmentFlag.AlignLeft|Qt.AlignmentFlag.AlignTop)
        self.btn_menubar_color_description.setMinimumSize(QSize(310, 0))

        self.btn_menubar_color_row_layout.addWidget(self.btn_menubar_color_description, 1, 0, 1, 1)

        self.btn_menubar_color = QPushButton(self.btn_menubar_color_row)
        self.btn_menubar_color.setObjectName(u"btn_menubar_color")
        self.btn_menubar_color.setFlat(True)
        self.btn_menubar_color.setAutoDefault(False)
        self.btn_menubar_color.setIconSize(QSize(12, 12))
        self.btn_menubar_color.setMinimumSize(QSize(110, 28))
        self.btn_menubar_color.setMaximumSize(QSize(110, 28))

        self.btn_menubar_color_row_layout.addWidget(self.btn_menubar_color, 0, 1, 1, 1, Qt.AlignmentFlag.AlignRight|Qt.AlignmentFlag.AlignVCenter)


        self.menubar_style_settings_layout.addWidget(self.btn_menubar_color_row)


        self.menubar_style_settings_outer.addWidget(self.menubar_style_settings_body)


        self.menubar_settings_layout.addWidget(self.menubar_style_settings)

        self.menubar_metric_settings = QGroupBox(self.menubar_settings_body)
        self.menubar_metric_settings.setObjectName(u"menubar_metric_settings")
        self.menubar_metric_settings.setFlat(False)
        sizePolicy2.setHeightForWidth(self.menubar_metric_settings.sizePolicy().hasHeightForWidth())
        self.menubar_metric_settings.setSizePolicy(sizePolicy2)
        self.menubar_metric_settings.setAlignment(Qt.AlignmentFlag.AlignLeft)
        self.menubar_metric_settings_outer = QVBoxLayout(self.menubar_metric_settings)
        self.menubar_metric_settings_outer.setSpacing(10)
        self.menubar_metric_settings_outer.setObjectName(u"menubar_metric_settings_outer")
        self.menubar_metric_settings_outer.setContentsMargins(10, 15, 10, 10)
        self.menubar_sync_metrics_row = QWidget(self.menubar_metric_settings)
        self.menubar_sync_metrics_row.setObjectName(u"menubar_sync_metrics_row")
        sizePolicy3.setHeightForWidth(self.menubar_sync_metrics_row.sizePolicy().hasHeightForWidth())
        self.menubar_sync_metrics_row.setSizePolicy(sizePolicy3)
        self.menubar_sync_metrics_row_layout = QGridLayout(self.menubar_sync_metrics_row)
        self.menubar_sync_metrics_row_layout.setSpacing(5)
        self.menubar_sync_metrics_row_layout.setObjectName(u"menubar_sync_metrics_row_layout")
        self.menubar_sync_metrics_row_layout.setHorizontalSpacing(12)
        self.menubar_sync_metrics_row_layout.setContentsMargins(0, 0, 0, 0)
        self.menubar_sync_metrics_title = QLabel(self.menubar_sync_metrics_row)
        self.menubar_sync_metrics_title.setObjectName(u"menubar_sync_metrics_title")
        self.menubar_sync_metrics_title.setMinimumSize(QSize(0, 28))
        self.menubar_sync_metrics_title.setMaximumSize(QSize(16777215, 28))
        self.menubar_sync_metrics_title.setProperty(u"settingTitle", True)

        self.menubar_sync_metrics_row_layout.addWidget(self.menubar_sync_metrics_title, 0, 0, 1, 1)

        self.menubar_sync_metrics_description = QLabel(self.menubar_sync_metrics_row)
        self.menubar_sync_metrics_description.setObjectName(u"menubar_sync_metrics_description")
        self.menubar_sync_metrics_description.setWordWrap(True)
        self.menubar_sync_metrics_description.setProperty(u"settingDescription", True)
        self.menubar_sync_metrics_description.setMaximumSize(QSize(310, 16777215))
        self.menubar_sync_metrics_description.setAlignment(Qt.AlignmentFlag.AlignLeft|Qt.AlignmentFlag.AlignTop)
        self.menubar_sync_metrics_description.setMinimumSize(QSize(310, 0))

        self.menubar_sync_metrics_row_layout.addWidget(self.menubar_sync_metrics_description, 1, 0, 1, 1)

        self.menubar_sync_metrics = ToggleSwitch(self.menubar_sync_metrics_row)
        self.menubar_sync_metrics.setObjectName(u"menubar_sync_metrics")
        self.menubar_sync_metrics.setMinimumSize(QSize(44, 26))
        self.menubar_sync_metrics.setMaximumSize(QSize(44, 26))

        self.menubar_sync_metrics_row_layout.addWidget(self.menubar_sync_metrics, 0, 1, 1, 1, Qt.AlignmentFlag.AlignRight|Qt.AlignmentFlag.AlignVCenter)


        self.menubar_metric_settings_outer.addWidget(self.menubar_sync_metrics_row)

        self.menubar_metric_settings_body = QWidget(self.menubar_metric_settings)
        self.menubar_metric_settings_body.setObjectName(u"menubar_metric_settings_body")
        self.menubar_metric_settings_layout = QVBoxLayout(self.menubar_metric_settings_body)
        self.menubar_metric_settings_layout.setSpacing(10)
        self.menubar_metric_settings_layout.setObjectName(u"menubar_metric_settings_layout")
        self.menubar_metric_settings_layout.setContentsMargins(0, 0, 0, 0)
        self.menubar_two_lines_row = QWidget(self.menubar_metric_settings_body)
        self.menubar_two_lines_row.setObjectName(u"menubar_two_lines_row")
        sizePolicy3.setHeightForWidth(self.menubar_two_lines_row.sizePolicy().hasHeightForWidth())
        self.menubar_two_lines_row.setSizePolicy(sizePolicy3)
        self.menubar_two_lines_row_layout = QGridLayout(self.menubar_two_lines_row)
        self.menubar_two_lines_row_layout.setSpacing(5)
        self.menubar_two_lines_row_layout.setObjectName(u"menubar_two_lines_row_layout")
        self.menubar_two_lines_row_layout.setHorizontalSpacing(12)
        self.menubar_two_lines_row_layout.setContentsMargins(0, 0, 0, 0)
        self.menubar_two_lines_title = QLabel(self.menubar_two_lines_row)
        self.menubar_two_lines_title.setObjectName(u"menubar_two_lines_title")
        self.menubar_two_lines_title.setMinimumSize(QSize(0, 28))
        self.menubar_two_lines_title.setMaximumSize(QSize(16777215, 28))
        self.menubar_two_lines_title.setProperty(u"settingTitle", True)

        self.menubar_two_lines_row_layout.addWidget(self.menubar_two_lines_title, 0, 0, 1, 1)

        self.menubar_two_lines_description = QLabel(self.menubar_two_lines_row)
        self.menubar_two_lines_description.setObjectName(u"menubar_two_lines_description")
        self.menubar_two_lines_description.setWordWrap(True)
        self.menubar_two_lines_description.setProperty(u"settingDescription", True)
        self.menubar_two_lines_description.setMaximumSize(QSize(310, 16777215))
        self.menubar_two_lines_description.setAlignment(Qt.AlignmentFlag.AlignLeft|Qt.AlignmentFlag.AlignTop)
        self.menubar_two_lines_description.setMinimumSize(QSize(310, 0))

        self.menubar_two_lines_row_layout.addWidget(self.menubar_two_lines_description, 1, 0, 1, 1)

        self.menubar_two_lines = ToggleSwitch(self.menubar_two_lines_row)
        self.menubar_two_lines.setObjectName(u"menubar_two_lines")
        self.menubar_two_lines.setMinimumSize(QSize(44, 26))
        self.menubar_two_lines.setMaximumSize(QSize(44, 26))

        self.menubar_two_lines_row_layout.addWidget(self.menubar_two_lines, 0, 1, 1, 1, Qt.AlignmentFlag.AlignRight|Qt.AlignmentFlag.AlignVCenter)


        self.menubar_metric_settings_layout.addWidget(self.menubar_two_lines_row)

        self.menubar_metric_pool = MetricPoolWidget(self.menubar_metric_settings_body)
        self.menubar_metric_pool.setObjectName(u"menubar_metric_pool")

        self.menubar_metric_settings_layout.addWidget(self.menubar_metric_pool)


        self.menubar_metric_settings_outer.addWidget(self.menubar_metric_settings_body)


        self.menubar_settings_layout.addWidget(self.menubar_metric_settings)

        self.menubar_paging_settings = QGroupBox(self.menubar_settings_body)
        self.menubar_paging_settings.setObjectName(u"menubar_paging_settings")
        self.menubar_paging_settings.setFlat(False)
        sizePolicy2.setHeightForWidth(self.menubar_paging_settings.sizePolicy().hasHeightForWidth())
        self.menubar_paging_settings.setSizePolicy(sizePolicy2)
        self.menubar_paging_settings.setAlignment(Qt.AlignmentFlag.AlignLeft)
        self.menubar_paging_settings_outer = QVBoxLayout(self.menubar_paging_settings)
        self.menubar_paging_settings_outer.setSpacing(10)
        self.menubar_paging_settings_outer.setObjectName(u"menubar_paging_settings_outer")
        self.menubar_paging_settings_outer.setContentsMargins(10, 15, 10, 10)
        self.menubar_paging_settings_body = QWidget(self.menubar_paging_settings)
        self.menubar_paging_settings_body.setObjectName(u"menubar_paging_settings_body")
        self.menubar_paging_settings_layout = QVBoxLayout(self.menubar_paging_settings_body)
        self.menubar_paging_settings_layout.setSpacing(10)
        self.menubar_paging_settings_layout.setObjectName(u"menubar_paging_settings_layout")
        self.menubar_paging_settings_layout.setContentsMargins(0, 0, 0, 0)
        self.menubarPagingValuesLayout = QGridLayout()
        self.menubarPagingValuesLayout.setSpacing(10)
        self.menubarPagingValuesLayout.setObjectName(u"menubarPagingValuesLayout")
        self.menubar_paging_mode_label = QLabel(self.menubar_paging_settings_body)
        self.menubar_paging_mode_label.setObjectName(u"menubar_paging_mode_label")
        self.menubar_paging_mode_label.setMinimumSize(QSize(100, 28))
        self.menubar_paging_mode_label.setMaximumSize(QSize(100, 28))
        self.menubar_paging_mode_label.setProperty(u"settingTitle", True)

        self.menubarPagingValuesLayout.addWidget(self.menubar_paging_mode_label, 0, 0, 1, 1)

        self.menubar_page_mode = QComboBox(self.menubar_paging_settings_body)
        self.menubar_page_mode.addItem("")
        self.menubar_page_mode.addItem("")
        self.menubar_page_mode.setObjectName(u"menubar_page_mode")
        self.menubar_page_mode.setMinimumSize(QSize(140, 28))
        self.menubar_page_mode.setMaximumSize(QSize(140, 28))

        self.menubarPagingValuesLayout.addWidget(self.menubar_page_mode, 0, 1, 1, 1, Qt.AlignmentFlag.AlignRight|Qt.AlignmentFlag.AlignVCenter)

        self.menubar_paging_interval_label = QLabel(self.menubar_paging_settings_body)
        self.menubar_paging_interval_label.setObjectName(u"menubar_paging_interval_label")
        self.menubar_paging_interval_label.setMinimumSize(QSize(100, 28))
        self.menubar_paging_interval_label.setMaximumSize(QSize(100, 28))
        self.menubar_paging_interval_label.setProperty(u"settingTitle", True)

        self.menubarPagingValuesLayout.addWidget(self.menubar_paging_interval_label, 1, 0, 1, 1)

        self.menubar_page_interval = QSpinBox(self.menubar_paging_settings_body)
        self.menubar_page_interval.setObjectName(u"menubar_page_interval")
        self.menubar_page_interval.setMinimum(1)
        self.menubar_page_interval.setMaximum(3600)
        self.menubar_page_interval.setValue(5)
        self.menubar_page_interval.setMinimumSize(QSize(140, 28))
        self.menubar_page_interval.setMaximumSize(QSize(140, 28))

        self.menubarPagingValuesLayout.addWidget(self.menubar_page_interval, 1, 1, 1, 1, Qt.AlignmentFlag.AlignRight|Qt.AlignmentFlag.AlignVCenter)


        self.menubar_paging_settings_layout.addLayout(self.menubarPagingValuesLayout)


        self.menubar_paging_settings_outer.addWidget(self.menubar_paging_settings_body)


        self.menubar_settings_layout.addWidget(self.menubar_paging_settings)


        self.menubar_settings_outer.addWidget(self.menubar_settings_body)


        self.taskbarContentLayout.addWidget(self.menubar_settings)

        self.cb_hide_tray_icon_row = QWidget(self.taskbar_content)
        self.cb_hide_tray_icon_row.setObjectName(u"cb_hide_tray_icon_row")
        sizePolicy3.setHeightForWidth(self.cb_hide_tray_icon_row.sizePolicy().hasHeightForWidth())
        self.cb_hide_tray_icon_row.setSizePolicy(sizePolicy3)
        self.cb_hide_tray_icon_row_layout = QGridLayout(self.cb_hide_tray_icon_row)
        self.cb_hide_tray_icon_row_layout.setSpacing(5)
        self.cb_hide_tray_icon_row_layout.setObjectName(u"cb_hide_tray_icon_row_layout")
        self.cb_hide_tray_icon_row_layout.setHorizontalSpacing(12)
        self.cb_hide_tray_icon_row_layout.setContentsMargins(14, 0, 14, 0)
        self.cb_hide_tray_icon_title = QLabel(self.cb_hide_tray_icon_row)
        self.cb_hide_tray_icon_title.setObjectName(u"cb_hide_tray_icon_title")
        self.cb_hide_tray_icon_title.setProperty(u"settingTitle", True)
        self.cb_hide_tray_icon_title.setMinimumSize(QSize(0, 28))
        self.cb_hide_tray_icon_title.setMaximumSize(QSize(16777215, 28))

        self.cb_hide_tray_icon_row_layout.addWidget(self.cb_hide_tray_icon_title, 0, 0, 1, 1)

        self.cb_hide_tray_icon_description = QLabel(self.cb_hide_tray_icon_row)
        self.cb_hide_tray_icon_description.setObjectName(u"cb_hide_tray_icon_description")
        self.cb_hide_tray_icon_description.setProperty(u"settingDescription", True)
        self.cb_hide_tray_icon_description.setWordWrap(True)
        self.cb_hide_tray_icon_description.setMaximumSize(QSize(310, 16777215))
        self.cb_hide_tray_icon_description.setAlignment(Qt.AlignmentFlag.AlignLeft|Qt.AlignmentFlag.AlignTop)
        self.cb_hide_tray_icon_description.setMinimumSize(QSize(310, 0))

        self.cb_hide_tray_icon_row_layout.addWidget(self.cb_hide_tray_icon_description, 1, 0, 1, 1)

        self.cb_hide_tray_icon = ToggleSwitch(self.cb_hide_tray_icon_row)
        self.cb_hide_tray_icon.setObjectName(u"cb_hide_tray_icon")
        self.cb_hide_tray_icon.setMinimumSize(QSize(44, 26))
        self.cb_hide_tray_icon.setMaximumSize(QSize(44, 26))

        self.cb_hide_tray_icon_row_layout.addWidget(self.cb_hide_tray_icon, 0, 1, 1, 1, Qt.AlignmentFlag.AlignRight|Qt.AlignmentFlag.AlignVCenter)


        self.taskbarContentLayout.addWidget(self.cb_hide_tray_icon_row)

        self.taskbarBottomSpacer = QSpacerItem(0, 0, QSizePolicy.Policy.Minimum, QSizePolicy.Policy.Expanding)

        self.taskbarContentLayout.addItem(self.taskbarBottomSpacer)

        self.taskbar_scroll.setWidget(self.taskbar_content)

        self.taskbarPageLayout.addWidget(self.taskbar_scroll)

        self.settings_pages.addWidget(self.taskbar)
        self.about = QWidget()
        self.about.setObjectName(u"about")
        self.aboutPageLayout = QVBoxLayout(self.about)
        self.aboutPageLayout.setSpacing(0)
        self.aboutPageLayout.setObjectName(u"aboutPageLayout")
        self.aboutPageLayout.setContentsMargins(0, 0, 0, 0)
        self.about_scroll = QScrollArea(self.about)
        self.about_scroll.setObjectName(u"about_scroll")
        self.about_scroll.setFrameShape(QFrame.Shape.NoFrame)
        self.about_scroll.setWidgetResizable(True)
        self.about_scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.about_content = QWidget()
        self.about_content.setObjectName(u"about_content")
        self.aboutContentLayout = QVBoxLayout(self.about_content)
        self.aboutContentLayout.setSpacing(14)
        self.aboutContentLayout.setObjectName(u"aboutContentLayout")
        self.aboutContentLayout.setContentsMargins(20, 20, 20, 20)
        self.about_title = QLabel(self.about_content)
        self.about_title.setObjectName(u"about_title")
        self.about_title.setMinimumSize(QSize(0, 30))
        self.about_title.setMaximumSize(QSize(16777215, 30))

        self.aboutContentLayout.addWidget(self.about_title)

        self.gb_about = QGroupBox(self.about_content)
        self.gb_about.setObjectName(u"gb_about")
        self.gb_about.setAlignment(Qt.AlignmentFlag.AlignLeft)
        sizePolicy1.setHeightForWidth(self.gb_about.sizePolicy().hasHeightForWidth())
        self.gb_about.setSizePolicy(sizePolicy1)
        self.gb_about.setFlat(False)
        self.gb_aboutLayout = QVBoxLayout(self.gb_about)
        self.gb_aboutLayout.setSpacing(10)
        self.gb_aboutLayout.setObjectName(u"gb_aboutLayout")
        self.gb_aboutLayout.setContentsMargins(10, 15, 10, 10)
        self.aboutVersionLayout = QHBoxLayout()
        self.aboutVersionLayout.setSpacing(10)
        self.aboutVersionLayout.setObjectName(u"aboutVersionLayout")
        self.aboutVersionLayout.setContentsMargins(0, 0, 0, 0)
        self.label_version_state = QLabel(self.gb_about)
        self.label_version_state.setObjectName(u"label_version_state")
        self.label_version_state.setTextFormat(Qt.TextFormat.RichText)
        self.label_version_state.setOpenExternalLinks(True)
        self.label_version_state.setMinimumSize(QSize(0, 28))
        self.label_version_state.setMaximumSize(QSize(16777215, 28))

        self.aboutVersionLayout.addWidget(self.label_version_state)

        self.aboutVersionSpacer = QSpacerItem(0, 0, QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Minimum)

        self.aboutVersionLayout.addItem(self.aboutVersionSpacer)


        self.gb_aboutLayout.addLayout(self.aboutVersionLayout)

        self.label_data_state = QLabel(self.gb_about)
        self.label_data_state.setObjectName(u"label_data_state")
        self.label_data_state.setMinimumSize(QSize(0, 28))
        self.label_data_state.setMaximumSize(QSize(16777215, 28))

        self.gb_aboutLayout.addWidget(self.label_data_state)

        self.label_about_info = QLabel(self.gb_about)
        self.label_about_info.setObjectName(u"label_about_info")
        self.label_about_info.setTextFormat(Qt.TextFormat.RichText)
        self.label_about_info.setAlignment(Qt.AlignmentFlag.AlignLeading|Qt.AlignmentFlag.AlignLeft|Qt.AlignmentFlag.AlignTop)
        self.label_about_info.setOpenExternalLinks(True)
        self.label_about_info.setMinimumSize(QSize(0, 190))
        self.label_about_info.setWordWrap(True)

        self.gb_aboutLayout.addWidget(self.label_about_info)


        self.aboutContentLayout.addWidget(self.gb_about)

        self.gb_code_lists = QGroupBox(self.about_content)
        self.gb_code_lists.setObjectName(u"gb_code_lists")
        self.gb_code_lists.setAlignment(Qt.AlignmentFlag.AlignLeft)
        sizePolicy1.setHeightForWidth(self.gb_code_lists.sizePolicy().hasHeightForWidth())
        self.gb_code_lists.setSizePolicy(sizePolicy1)
        self.gb_code_lists.setFlat(False)
        self.gb_code_listsLayout = QVBoxLayout(self.gb_code_lists)
        self.gb_code_listsLayout.setSpacing(6)
        self.gb_code_listsLayout.setObjectName(u"gb_code_listsLayout")
        self.gb_code_listsLayout.setContentsMargins(10, 15, 10, 10)
        self.table_code_lists = QTableWidget(self.gb_code_lists)
        if (self.table_code_lists.columnCount() < 3):
            self.table_code_lists.setColumnCount(3)
        __qtablewidgetitem = QTableWidgetItem()
        self.table_code_lists.setHorizontalHeaderItem(0, __qtablewidgetitem)
        __qtablewidgetitem1 = QTableWidgetItem()
        self.table_code_lists.setHorizontalHeaderItem(1, __qtablewidgetitem1)
        __qtablewidgetitem2 = QTableWidgetItem()
        self.table_code_lists.setHorizontalHeaderItem(2, __qtablewidgetitem2)
        self.table_code_lists.setObjectName(u"table_code_lists")
        self.table_code_lists.setFocusPolicy(Qt.FocusPolicy.NoFocus)
        self.table_code_lists.setFrameShape(QFrame.Shape.NoFrame)
        self.table_code_lists.setVerticalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.table_code_lists.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.table_code_lists.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.table_code_lists.setSelectionMode(QAbstractItemView.SelectionMode.NoSelection)
        self.table_code_lists.setShowGrid(False)
        self.table_code_lists.setWordWrap(False)
        self.table_code_lists.setCornerButtonEnabled(False)

        self.gb_code_listsLayout.addWidget(self.table_code_lists)


        self.aboutContentLayout.addWidget(self.gb_code_lists)

        self.aboutActionsLayout = QHBoxLayout()
        self.aboutActionsLayout.setSpacing(10)
        self.aboutActionsLayout.setObjectName(u"aboutActionsLayout")
        self.btn_check_update = QPushButton(self.about_content)
        self.btn_check_update.setObjectName(u"btn_check_update")
        self.btn_check_update.setAutoDefault(False)
        self.btn_check_update.setFlat(True)
        self.btn_check_update.setMinimumSize(QSize(140, 28))
        self.btn_check_update.setMaximumSize(QSize(140, 28))

        self.aboutActionsLayout.addWidget(self.btn_check_update)

        self.btn_reset_settings = QPushButton(self.about_content)
        self.btn_reset_settings.setObjectName(u"btn_reset_settings")
        self.btn_reset_settings.setAutoDefault(False)
        self.btn_reset_settings.setFlat(True)
        self.btn_reset_settings.setMinimumSize(QSize(140, 28))
        self.btn_reset_settings.setMaximumSize(QSize(140, 28))
        self.btn_reset_settings.setProperty(u"destructive", True)

        self.aboutActionsLayout.addWidget(self.btn_reset_settings)

        self.aboutActionsLayoutSpacer = QSpacerItem(0, 0, QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Minimum)

        self.aboutActionsLayout.addItem(self.aboutActionsLayoutSpacer)


        self.aboutContentLayout.addLayout(self.aboutActionsLayout)

        self.aboutBottomSpacer = QSpacerItem(0, 0, QSizePolicy.Policy.Minimum, QSizePolicy.Policy.Expanding)

        self.aboutContentLayout.addItem(self.aboutBottomSpacer)

        self.about_scroll.setWidget(self.about_content)

        self.aboutPageLayout.addWidget(self.about_scroll)

        self.settings_pages.addWidget(self.about)

        self.settingsShellLayout.addWidget(self.settings_pages)

#if QT_CONFIG(shortcut)
        self.average_period_title.setBuddy(self.cmb_average_period)
#endif // QT_CONFIG(shortcut)

        self.retranslateUi(SettingDialog)
        self.settings_navigation.currentRowChanged.connect(self.settings_pages.setCurrentIndex)
        self.settings_pages.currentChanged.connect(self.settings_navigation.setCurrentRow)

        self.settings_pages.setCurrentIndex(0)


        QMetaObject.connectSlotsByName(SettingDialog)
    # setupUi

    def retranslateUi(self, SettingDialog):
        SettingDialog.setWindowTitle(QCoreApplication.translate("SettingDialog", u"\u8bbe\u7f6e", None))
        self.settings_sidebar_title.setText(QCoreApplication.translate("SettingDialog", u"\u8bbe\u7f6e", None))

        __sortingEnabled = self.settings_navigation.isSortingEnabled()
        self.settings_navigation.setSortingEnabled(False)
        ___qlistwidgetitem = self.settings_navigation.item(0)
        ___qlistwidgetitem.setText(QCoreApplication.translate("SettingDialog", u"\u81ea\u9009\u5217\u8868", None));
        ___qlistwidgetitem1 = self.settings_navigation.item(1)
        ___qlistwidgetitem1.setText(QCoreApplication.translate("SettingDialog", u"\u6570\u636e", None));
        ___qlistwidgetitem2 = self.settings_navigation.item(2)
        ___qlistwidgetitem2.setText(QCoreApplication.translate("SettingDialog", u"\u5e38\u89c4", None));
        ___qlistwidgetitem3 = self.settings_navigation.item(3)
        ___qlistwidgetitem3.setText(QCoreApplication.translate("SettingDialog", u"\u5feb\u6377\u952e", None));
        ___qlistwidgetitem4 = self.settings_navigation.item(4)
        ___qlistwidgetitem4.setText(QCoreApplication.translate("SettingDialog", u"\u5916\u89c2", None));
        ___qlistwidgetitem5 = self.settings_navigation.item(5)
        ___qlistwidgetitem5.setText(QCoreApplication.translate("SettingDialog", u"\u4efb\u52a1\u680f", None));
        ___qlistwidgetitem6 = self.settings_navigation.item(6)
        ___qlistwidgetitem6.setText(QCoreApplication.translate("SettingDialog", u"\u5173\u4e8e", None));
        self.settings_navigation.setSortingEnabled(__sortingEnabled)

#if QT_CONFIG(accessibility)
        self.settings_navigation.setAccessibleName(QCoreApplication.translate("SettingDialog", u"\u8bbe\u7f6e\u5206\u7c7b", None))
#endif // QT_CONFIG(accessibility)
        self.watchlist_title.setText(QCoreApplication.translate("SettingDialog", u"\u81ea\u9009\u5217\u8868", None))
#if QT_CONFIG(accessibility)
        self.watchlist_title.setAccessibleName(QCoreApplication.translate("SettingDialog", u"\u81ea\u9009\u5217\u8868\u8bbe\u7f6e", None))
#endif // QT_CONFIG(accessibility)
        self.btn_add.setText(QCoreApplication.translate("SettingDialog", u"\u6dfb\u52a0", None))
        self.btn_del.setText(QCoreApplication.translate("SettingDialog", u"\u5220\u9664", None))
        self.btn_top.setText(QCoreApplication.translate("SettingDialog", u"\u7f6e\u9876", None))
        self.btn_clear_watchlist.setText(QCoreApplication.translate("SettingDialog", u"\u6e05\u7a7a\u81ea\u9009\u5217\u8868", None))
#if QT_CONFIG(tooltip)
        self.btn_clear_watchlist.setToolTip(QCoreApplication.translate("SettingDialog", u"\u6e05\u9664\u6240\u6709\u81ea\u9009\u6761\u76ee\u3001\u6301\u4ed3\u53ca\u6210\u672c", None))
#endif // QT_CONFIG(tooltip)
        self.watchlist_summary_label.setText(QCoreApplication.translate("SettingDialog", u"\u6682\u65e0\u6301\u4ed3", None))
        self.data_title.setText(QCoreApplication.translate("SettingDialog", u"\u6570\u636e", None))
#if QT_CONFIG(accessibility)
        self.data_title.setAccessibleName(QCoreApplication.translate("SettingDialog", u"\u6570\u636e\u8bbe\u7f6e", None))
#endif // QT_CONFIG(accessibility)
        self.gb_data_setting.setTitle(QCoreApplication.translate("SettingDialog", u"\u884c\u60c5\u6570\u636e", None))
        self.label_interval.setText(QCoreApplication.translate("SettingDialog", u"\u6570\u636e\u5237\u65b0\u95f4\u9694", None))
        self.sb_interval.setSuffix(QCoreApplication.translate("SettingDialog", u" \u79d2", None))
        self.chart_enabled_title.setText(QCoreApplication.translate("SettingDialog", u"\u5141\u8bb8\u901a\u8fc7\u5355\u51fb\u6d6e\u7a97\u663e\u793a\u884c\u60c5\u56fe\u8868", None))
#if QT_CONFIG(tooltip)
        self.cb_chart_enabled.setToolTip(QCoreApplication.translate("SettingDialog", u"\u5f00\u542f\u540e\uff0c\u6d6e\u7a97\u548c\u4efb\u52a1\u680f\u7684\u884c\u60c5\u884c\u5747\u53ef\u5355\u51fb\u6253\u5f00\u56fe\u8868\u3002\u62d6\u52a8\u53ca\u53cc\u51fb\u9690\u85cf\u4fdd\u6301\u539f\u6709\u64cd\u4f5c\uff1b\u5173\u95ed\u540e\u4e0d\u8bf7\u6c42\u6216\u663e\u793a\u56fe\u8868\u3002", None))
#endif // QT_CONFIG(tooltip)
        self.cb_chart_enabled.setText(QCoreApplication.translate("SettingDialog", u"\u5141\u8bb8\u901a\u8fc7\u5355\u51fb\u6d6e\u7a97\u663e\u793a\u884c\u60c5\u56fe\u8868", None))
#if QT_CONFIG(accessibility)
        self.cb_chart_enabled.setAccessibleName(QCoreApplication.translate("SettingDialog", u"\u5141\u8bb8\u901a\u8fc7\u5355\u51fb\u6d6e\u7a97\u663e\u793a\u884c\u60c5\u56fe\u8868", None))
#endif // QT_CONFIG(accessibility)
        self.gb_data.setTitle(QCoreApplication.translate("SettingDialog", u"\u6307\u6807\u663e\u793a", None))
        self.cb_head_title.setText(QCoreApplication.translate("SettingDialog", u"\u663e\u793a\u8868\u5934", None))
        self.cb_head.setText(QCoreApplication.translate("SettingDialog", u"\u663e\u793a\u8868\u5934", None))
#if QT_CONFIG(accessibility)
        self.cb_head.setAccessibleName(QCoreApplication.translate("SettingDialog", u"\u663e\u793a\u8868\u5934", None))
#endif // QT_CONFIG(accessibility)
#if QT_CONFIG(accessibility)
        self.cb_head.setAccessibleDescription(QCoreApplication.translate("SettingDialog", u"\u5728\u884c\u60c5\u9876\u90e8\u663e\u793a\u6307\u6807\u540d\u79f0\uff0c\u652f\u6301\u7684\u8868\u5934\u53ef\u5355\u51fb\u6392\u5e8f\u3002", None))
#endif // QT_CONFIG(accessibility)
        self.gb_metric_options.setTitle(QCoreApplication.translate("SettingDialog", u"\u6307\u6807\u8bbe\u7f6e", None))
        self.cmb_name_length_title.setText(QCoreApplication.translate("SettingDialog", u"\u540d\u79f0\u7684\u663e\u793a\u5b57\u6570", None))
        self.cmb_name_length.setItemText(0, QCoreApplication.translate("SettingDialog", u"\u4e0d\u663e\u793a", None))
        self.cmb_name_length.setItemText(1, QCoreApplication.translate("SettingDialog", u"\u5b8c\u6574\u663e\u793a", None))
        self.cmb_name_length.setItemText(2, QCoreApplication.translate("SettingDialog", u"1\u4e2a\u5b57", None))
        self.cmb_name_length.setItemText(3, QCoreApplication.translate("SettingDialog", u"2\u4e2a\u5b57", None))
        self.cmb_name_length.setItemText(4, QCoreApplication.translate("SettingDialog", u"3\u4e2a\u5b57", None))
        self.cmb_name_length.setItemText(5, QCoreApplication.translate("SettingDialog", u"4\u4e2a\u5b57", None))

        self.cb_code_visible_title.setText(QCoreApplication.translate("SettingDialog", u"\u5728\u540d\u79f0\u524d\u663e\u793a\u8bc1\u5238\u4ee3\u7801", None))
        self.cb_code_visible.setText(QCoreApplication.translate("SettingDialog", u"\u5728\u540d\u79f0\u524d\u663e\u793a\u8bc1\u5238\u4ee3\u7801", None))
#if QT_CONFIG(accessibility)
        self.cb_code_visible.setAccessibleName(QCoreApplication.translate("SettingDialog", u"\u5728\u540d\u79f0\u524d\u663e\u793a\u8bc1\u5238\u4ee3\u7801", None))
#endif // QT_CONFIG(accessibility)
        self.cb_type_visible_title.setText(QCoreApplication.translate("SettingDialog", u"\u5728\u540d\u79f0\u524d\u663e\u793a\u8bc1\u5238\u7684\u5e02\u573a\u7c7b\u578b", None))
        self.cb_type_visible.setText(QCoreApplication.translate("SettingDialog", u"\u5728\u540d\u79f0\u524d\u663e\u793a\u8bc1\u5238\u7684\u5e02\u573a\u7c7b\u578b", None))
#if QT_CONFIG(accessibility)
        self.cb_type_visible.setAccessibleName(QCoreApplication.translate("SettingDialog", u"\u5728\u540d\u79f0\u524d\u663e\u793a\u8bc1\u5238\u7684\u5e02\u573a\u7c7b\u578b", None))
#endif // QT_CONFIG(accessibility)
        self.cmb_unit_mode_title.setText(QCoreApplication.translate("SettingDialog", u"\u6210\u4ea4\u91cf\u548c\u6210\u4ea4\u989d\u7684\u6570\u503c\u5355\u4f4d", None))
        self.cmb_unit_mode.setItemText(0, QCoreApplication.translate("SettingDialog", u"\u6309\u5e02\u573a\u5730\u533a\u81ea\u52a8\u9009\u62e9", None))
        self.cmb_unit_mode.setItemText(1, QCoreApplication.translate("SettingDialog", u"\u4e2d\u6587\uff08\u4e07/\u4ebf/\u4e07\u4ebf\uff09", None))
        self.cmb_unit_mode.setItemText(2, QCoreApplication.translate("SettingDialog", u"\u82f1\u6587\uff08K/M/B\uff09", None))

        self.average_period_title.setText(QCoreApplication.translate("SettingDialog", u"\u5747\u503c\u7c7b\u578b", None))
        self.cmb_average_period.setItemText(0, QCoreApplication.translate("SettingDialog", u"\u5f53\u65e5\u5747\u503c", None))
        self.cmb_average_period.setItemText(1, QCoreApplication.translate("SettingDialog", u"MA5", None))
        self.cmb_average_period.setItemText(2, QCoreApplication.translate("SettingDialog", u"MA10", None))
        self.cmb_average_period.setItemText(3, QCoreApplication.translate("SettingDialog", u"MA20", None))
        self.cmb_average_period.setItemText(4, QCoreApplication.translate("SettingDialog", u"MA30", None))
        self.cmb_average_period.setItemText(5, QCoreApplication.translate("SettingDialog", u"MA60", None))

        self.mini_chart_title.setText(QCoreApplication.translate("SettingDialog", u"\u8ff7\u4f60\u56fe\u6837\u5f0f", None))
        self.btn_mini_kline.setText(QCoreApplication.translate("SettingDialog", u"\u65e5K\u7ebf", None))
#if QT_CONFIG(tooltip)
        self.btn_mini_kline.setToolTip(QCoreApplication.translate("SettingDialog", u"\u663e\u793a\u5f53\u65e5\u5f00\u76d8\u3001\u73b0\u4ef7\u3001\u6700\u9ad8\u548c\u6700\u4f4e\u4ef7\uff0c\u5e76\u6807\u51fa\u6628\u6536\u4f4d\u7f6e\u3002", None))
#endif // QT_CONFIG(tooltip)
#if QT_CONFIG(accessibility)
        self.btn_mini_kline.setAccessibleName(QCoreApplication.translate("SettingDialog", u"\u65e5K\u7ebf\uff0c\u70b9\u51fb\u9009\u62e9\uff1b\u4e0b\u65b9\u4e3a\u4e09\u884c\u793a\u4f8b\u9884\u89c8", None))
#endif // QT_CONFIG(accessibility)
        self.btn_mini_trend.setText(QCoreApplication.translate("SettingDialog", u"\u8d70\u52bf", None))
#if QT_CONFIG(tooltip)
        self.btn_mini_trend.setToolTip(QCoreApplication.translate("SettingDialog", u"\u63095\u5206\u949f\u5206\u8fa8\u7387\u663e\u793a\u5f53\u65e5\u8d70\u52bf\uff0c\u6574\u6761\u7ebf\u6309\u5f53\u524d\u4ef7\u683c\u76f8\u5bf9\u6628\u6536\u7740\u8272\uff1b\u7070\u8272\u865a\u7ebf\u4e3a\u6628\u6536\u96f6\u8f74\u3002", None))
#endif // QT_CONFIG(tooltip)
#if QT_CONFIG(accessibility)
        self.btn_mini_trend.setAccessibleName(QCoreApplication.translate("SettingDialog", u"\u8d70\u52bf\uff0c\u70b9\u51fb\u9009\u62e9\uff1b\u4e0b\u65b9\u4e3a\u4e09\u884c\u793a\u4f8b\u9884\u89c8", None))
#endif // QT_CONFIG(accessibility)
        self.btn_mini_amplitude.setText(QCoreApplication.translate("SettingDialog", u"\u5e45\u503c\u56fe", None))
#if QT_CONFIG(tooltip)
        self.btn_mini_amplitude.setToolTip(QCoreApplication.translate("SettingDialog", u"\u6a2a\u7ebf\u8868\u793a\u5f53\u65e5\u6700\u4f4e\u81f3\u6700\u9ad8\u6da8\u5e45\uff0c\u5706\u70b9\u8868\u793a\u5f53\u524d\u6da8\u5e45\u3002\u540c\u5217\u91c7\u7528\u7edf\u4e00\u5c3a\u5ea6\u4e0e\u96f6\u8f74\uff0c\u4fbf\u4e8e\u6bd4\u8f83\u3002", None))
#endif // QT_CONFIG(tooltip)
#if QT_CONFIG(accessibility)
        self.btn_mini_amplitude.setAccessibleName(QCoreApplication.translate("SettingDialog", u"\u5e45\u503c\u56fe\uff0c\u70b9\u51fb\u9009\u62e9\uff1b\u4e0b\u65b9\u4e3a\u4e09\u884c\u793a\u4f8b\u9884\u89c8", None))
#endif // QT_CONFIG(accessibility)
        self.general_title.setText(QCoreApplication.translate("SettingDialog", u"\u5e38\u89c4", None))
#if QT_CONFIG(accessibility)
        self.general_title.setAccessibleName(QCoreApplication.translate("SettingDialog", u"\u5e38\u89c4\u8bbe\u7f6e", None))
#endif // QT_CONFIG(accessibility)
        self.cb_auto_start_title.setText(QCoreApplication.translate("SettingDialog", u"\u5f00\u673a\u542f\u52a8", None))
        self.cb_auto_start.setText(QCoreApplication.translate("SettingDialog", u"\u5f00\u673a\u542f\u52a8", None))
#if QT_CONFIG(accessibility)
        self.cb_auto_start.setAccessibleName(QCoreApplication.translate("SettingDialog", u"\u5f00\u673a\u542f\u52a8", None))
#endif // QT_CONFIG(accessibility)
#if QT_CONFIG(accessibility)
        self.cb_auto_start.setAccessibleDescription(QCoreApplication.translate("SettingDialog", u"\u767b\u5f55\u7cfb\u7edf\u540e\u81ea\u52a8\u542f\u52a8 StockWidget\u3002", None))
#endif // QT_CONFIG(accessibility)
        self.gb_fcn.setTitle(QCoreApplication.translate("SettingDialog", u"\u7a97\u53e3\u884c\u4e3a", None))
        self.cb_grid_title.setText(QCoreApplication.translate("SettingDialog", u"\u663e\u793a\u7f51\u683c", None))
        self.cb_grid.setText(QCoreApplication.translate("SettingDialog", u"\u663e\u793a\u7f51\u683c", None))
#if QT_CONFIG(accessibility)
        self.cb_grid.setAccessibleName(QCoreApplication.translate("SettingDialog", u"\u663e\u793a\u7f51\u683c", None))
#endif // QT_CONFIG(accessibility)
#if QT_CONFIG(accessibility)
        self.cb_grid.setAccessibleDescription(QCoreApplication.translate("SettingDialog", u"\u663e\u793a\u8868\u683c\u7f51\u683c\u3001\u8868\u5934\u5206\u9694\u4e0e\u5706\u89d2\u8fb9\u6846\u3002", None))
#endif // QT_CONFIG(accessibility)
        self.cb_float_on_top_title.setText(QCoreApplication.translate("SettingDialog", u"\u4fdd\u6301\u6d6e\u7a97\u7f6e\u9876", None))
        self.cb_float_on_top.setText(QCoreApplication.translate("SettingDialog", u"\u4fdd\u6301\u6d6e\u7a97\u7f6e\u9876", None))
#if QT_CONFIG(accessibility)
        self.cb_float_on_top.setAccessibleName(QCoreApplication.translate("SettingDialog", u"\u4fdd\u6301\u6d6e\u7a97\u7f6e\u9876", None))
#endif // QT_CONFIG(accessibility)
#if QT_CONFIG(accessibility)
        self.cb_float_on_top.setAccessibleDescription(QCoreApplication.translate("SettingDialog", u"\u4f7f\u6d6e\u7a97\u4fdd\u6301\u5728\u666e\u901a\u7a97\u53e3\u4e0a\u65b9\u3002", None))
#endif // QT_CONFIG(accessibility)
        self.cb_force_top_title.setText(QCoreApplication.translate("SettingDialog", u"\u589e\u5f3a\u7f6e\u9876\u6548\u679c", None))
#if QT_CONFIG(tooltip)
        self.cb_force_top.setToolTip(QCoreApplication.translate("SettingDialog", u"\u9047\u5230\u7f6e\u9876\u51b2\u7a81\u65f6\u542f\u7528\uff0c\u9700\u5148\u5f00\u542f\u6d6e\u7a97\u7f6e\u9876", None))
#endif // QT_CONFIG(tooltip)
        self.cb_force_top.setText(QCoreApplication.translate("SettingDialog", u"\u589e\u5f3a\u7f6e\u9876\u6548\u679c", None))
#if QT_CONFIG(accessibility)
        self.cb_force_top.setAccessibleName(QCoreApplication.translate("SettingDialog", u"\u589e\u5f3a\u7f6e\u9876\u6548\u679c", None))
#endif // QT_CONFIG(accessibility)
#if QT_CONFIG(accessibility)
        self.cb_force_top.setAccessibleDescription(QCoreApplication.translate("SettingDialog", u"\u9047\u5230\u7f6e\u9876\u51b2\u7a81\u65f6\u542f\u7528\uff0c\u9700\u5148\u5f00\u542f\u6d6e\u7a97\u7f6e\u9876", None))
#endif // QT_CONFIG(accessibility)
        self.cb_click_through_title.setText(QCoreApplication.translate("SettingDialog", u"\u9f20\u6807\u7a7f\u900f", None))
        self.cb_click_through.setText(QCoreApplication.translate("SettingDialog", u"\u9f20\u6807\u7a7f\u900f", None))
#if QT_CONFIG(accessibility)
        self.cb_click_through.setAccessibleName(QCoreApplication.translate("SettingDialog", u"\u9f20\u6807\u7a7f\u900f", None))
#endif // QT_CONFIG(accessibility)
#if QT_CONFIG(accessibility)
        self.cb_click_through.setAccessibleDescription(QCoreApplication.translate("SettingDialog", u"\u9f20\u6807\u64cd\u4f5c\u7a7f\u8fc7\u6d6e\u7a97\uff0c\u53ef\u4f7f\u7528\u6258\u76d8\u6216\u5feb\u6377\u952e\u6062\u590d\u3002", None))
#endif // QT_CONFIG(accessibility)
        self.cb_boundary_check_title.setText(QCoreApplication.translate("SettingDialog", u"\u4fdd\u6301\u5728\u5c4f\u5e55\u5185", None))
        self.cb_boundary_check.setText(QCoreApplication.translate("SettingDialog", u"\u4fdd\u6301\u5728\u5c4f\u5e55\u5185", None))
#if QT_CONFIG(accessibility)
        self.cb_boundary_check.setAccessibleName(QCoreApplication.translate("SettingDialog", u"\u4fdd\u6301\u5728\u5c4f\u5e55\u5185", None))
#endif // QT_CONFIG(accessibility)
#if QT_CONFIG(accessibility)
        self.cb_boundary_check.setAccessibleDescription(QCoreApplication.translate("SettingDialog", u"\u62d6\u52a8\u65f6\u53ef\u79fb\u51fa\u5c4f\u5e55\uff0c\u677e\u5f00\u540e\u5c06\u6d6e\u7a97\u8c03\u6574\u56de\u5c4f\u5e55\u5185\u3002", None))
#endif // QT_CONFIG(accessibility)
        self.cb_edge_hide_title.setText(QCoreApplication.translate("SettingDialog", u"\u8d34\u8fb9\u6536\u8d77", None))
        self.cb_edge_hide.setText(QCoreApplication.translate("SettingDialog", u"\u8d34\u8fb9\u6536\u8d77", None))
#if QT_CONFIG(accessibility)
        self.cb_edge_hide.setAccessibleName(QCoreApplication.translate("SettingDialog", u"\u8d34\u8fb9\u6536\u8d77", None))
#endif // QT_CONFIG(accessibility)
#if QT_CONFIG(accessibility)
        self.cb_edge_hide.setAccessibleDescription(QCoreApplication.translate("SettingDialog", u"\u8d34\u4f4f\u5c4f\u5e55\u5de6\u3001\u4e0a\u3001\u53f3\u4fa7\u65f6\u6536\u8d77\u4e3a\u7a84\u6761\uff0c\u79fb\u5165\u65f6\u5c55\u5f00\u3002", None))
#endif // QT_CONFIG(accessibility)
        self.float_split_settings.setTitle(QCoreApplication.translate("SettingDialog", u"\u5206\u680f", None))
        self.float_split_separator_title.setText(QCoreApplication.translate("SettingDialog", u"\u663e\u793a\u5206\u9694\u7ebf", None))
        self.float_split_separator.setText(QCoreApplication.translate("SettingDialog", u"\u663e\u793a\u5206\u9694\u7ebf", None))
#if QT_CONFIG(accessibility)
        self.float_split_separator.setAccessibleName(QCoreApplication.translate("SettingDialog", u"\u663e\u793a\u5206\u9694\u7ebf", None))
#endif // QT_CONFIG(accessibility)
#if QT_CONFIG(accessibility)
        self.float_split_separator.setAccessibleDescription(QCoreApplication.translate("SettingDialog", u"\u5728\u5de6\u53f3\u4e24\u680f\u4e4b\u95f4\u663e\u793a\u5206\u9694\u7ebf\u3002", None))
#endif // QT_CONFIG(accessibility)
        self.float_row_settings.setTitle(QCoreApplication.translate("SettingDialog", u"\u9650\u5236\u884c\u6570", None))
        self.float_row_settings_layout_label_0.setText(QCoreApplication.translate("SettingDialog", u"\u6700\u5927\u884c\u6570", None))
        self.float_max_rows.setSuffix(QCoreApplication.translate("SettingDialog", u" \u884c", None))
        self.float_paging_enabled_title.setText(QCoreApplication.translate("SettingDialog", u"\u7ffb\u9875", None))
        self.float_paging_enabled.setText(QCoreApplication.translate("SettingDialog", u"\u7ffb\u9875", None))
#if QT_CONFIG(accessibility)
        self.float_paging_enabled.setAccessibleName(QCoreApplication.translate("SettingDialog", u"\u7ffb\u9875", None))
#endif // QT_CONFIG(accessibility)
#if QT_CONFIG(accessibility)
        self.float_paging_enabled.setAccessibleDescription(QCoreApplication.translate("SettingDialog", u"\u5f00\u542f\u540e\u53ef\u4f7f\u7528\u624b\u52a8\u7ffb\u9875\uff1b\u81ea\u52a8\u7ffb\u9875\u53ef\u6309\u95f4\u9694\u5faa\u73af\u3002", None))
#endif // QT_CONFIG(accessibility)
        self.float_page_mode.setText(QCoreApplication.translate("SettingDialog", u"\u81ea\u52a8\u7ffb\u9875", None))
        self.float_paging_settings_layout_label_1.setText(QCoreApplication.translate("SettingDialog", u"\u95f4\u9694\uff1a", None))
        self.float_page_interval.setSuffix(QCoreApplication.translate("SettingDialog", u" \u79d2", None))
        self.gb_scheduled_hide.setTitle(QCoreApplication.translate("SettingDialog", u"\u81ea\u52a8\u9690\u85cf", None))
        self.label_hide_status.setText(QCoreApplication.translate("SettingDialog", u"\u7a0b\u5e8f\u672a\u542f\u7528\u81ea\u52a8\u9690\u85cf", None))
        self.cb_auto_hide_title.setText(QCoreApplication.translate("SettingDialog", u"\u81ea\u52a8\u8bc6\u522b", None))
        self.cb_auto_hide_description.setText(QCoreApplication.translate("SettingDialog", u"\u884c\u60c5\u8d8530\u79d2\u65e0\u66f4\u65b0\u65f6\u81ea\u52a8\u9690\u85cf\u884c\u60c5\u7ec4\u4ef6", None))
        self.cb_auto_hide.setText(QCoreApplication.translate("SettingDialog", u"\u81ea\u52a8\u8bc6\u522b", None))
#if QT_CONFIG(accessibility)
        self.cb_auto_hide.setAccessibleName(QCoreApplication.translate("SettingDialog", u"\u81ea\u52a8\u8bc6\u522b", None))
#endif // QT_CONFIG(accessibility)
#if QT_CONFIG(accessibility)
        self.cb_auto_hide.setAccessibleDescription(QCoreApplication.translate("SettingDialog", u"\u884c\u60c5\u8d8530\u79d2\u65e0\u66f4\u65b0\u65f6\u81ea\u52a8\u9690\u85cf\u884c\u60c5\u7ec4\u4ef6", None))
#endif // QT_CONFIG(accessibility)
        self.label_scheduled_title.setText(QCoreApplication.translate("SettingDialog", u"\u5b9a\u65f6\u9690\u85cf", None))
        self.label_scheduled_description.setText(QCoreApplication.translate("SettingDialog", u"\u6bcf\u5929\u5728\u6307\u5b9a\u65f6\u95f4\u9690\u85cf\u884c\u60c5\uff0c\u6700\u591a\u8bbe\u7f6e\u4e09\u4e2a\u65f6\u95f4\u3002", None))
        self.hide_time_edit.setDisplayFormat(QCoreApplication.translate("SettingDialog", u"HH:mm", None))
        self.btn_add_hide_time.setText(QCoreApplication.translate("SettingDialog", u"\u6dfb\u52a0", None))
        self.data_directory_settings.setTitle(QCoreApplication.translate("SettingDialog", u"\u6570\u636e\u4e0e\u7f13\u5b58\u76ee\u5f55", None))
        self.data_directory_choice_title.setText(QCoreApplication.translate("SettingDialog", u"\u4fdd\u5b58\u4f4d\u7f6e", None))
        self.data_directory_choice_description.setText(QCoreApplication.translate("SettingDialog", u"\u7a0b\u5e8f\u914d\u7f6e\u3001\u6570\u636e\u4e0e\u7f13\u5b58\u76ee\u5f55\uff0c\u4fee\u6539\u540e\u91cd\u542f\u7a0b\u5e8f\u751f\u6548\u3002", None))
        self.btn_data_directory.setText(QCoreApplication.translate("SettingDialog", u"\u66f4\u6539\u76ee\u5f55\u2026", None))
        self.data_directory_status.setText("")
        self.btn_open_cache_dir.setText(QCoreApplication.translate("SettingDialog", u"\u6253\u5f00\u6570\u636e\u76ee\u5f55", None))
        self.btn_clear_cache.setText(QCoreApplication.translate("SettingDialog", u"\u6e05\u7406\u7f13\u5b58", None))
#if QT_CONFIG(tooltip)
        self.btn_clear_cache.setToolTip(QCoreApplication.translate("SettingDialog", u"\u6e05\u9664\u5206\u65f6\u3001K\u7ebf\u56fe\u4e0e\u8d22\u52a1\u8d44\u6599\u7684\u672c\u5730\u7f13\u5b58\uff0c\u4e0b\u6b21\u67e5\u770b\u65f6\u91cd\u65b0\u52a0\u8f7d\u3002", None))
#endif // QT_CONFIG(tooltip)
        self.shortcuts_title.setText(QCoreApplication.translate("SettingDialog", u"\u5feb\u6377\u952e", None))
#if QT_CONFIG(accessibility)
        self.shortcuts_title.setAccessibleName(QCoreApplication.translate("SettingDialog", u"\u5feb\u6377\u952e\u8bbe\u7f6e", None))
#endif // QT_CONFIG(accessibility)
        self.btn_reset_shortcuts.setText(QCoreApplication.translate("SettingDialog", u"\u6062\u590d\u9ed8\u8ba4\u5feb\u6377\u952e", None))
        self.gb_hotkeys.setTitle(QCoreApplication.translate("SettingDialog", u"\u5168\u5c40\u5feb\u6377\u952e", None))
        self.cb_hotkey_hide.setText(QCoreApplication.translate("SettingDialog", u"\u663e\u793a / \u9690\u85cf\u884c\u60c5", None))
        self.cb_hotkey_click_through.setText(QCoreApplication.translate("SettingDialog", u"\u9f20\u6807\u7a7f\u900f", None))
        self.cb_hotkey_unicolor.setText(QCoreApplication.translate("SettingDialog", u"\u5207\u6362\u7edf\u4e00\u989c\u8272", None))
        self.cb_hotkey_prev_page.setText(QCoreApplication.translate("SettingDialog", u"\u884c\u60c5\u4e0a\u4e00\u9875", None))
        self.cb_hotkey_next_page.setText(QCoreApplication.translate("SettingDialog", u"\u884c\u60c5\u4e0b\u4e00\u9875", None))
        self.cb_hotkey_taskbar.setText(QCoreApplication.translate("SettingDialog", u"\u5207\u6362\u4efb\u52a1\u680f\u884c\u60c5\u6a21\u5f0f", None))
        self.cb_hotkey_chart_open.setText(QCoreApplication.translate("SettingDialog", u"\u6253\u5f00\u56fe\u8868\u6d6e\u7a97", None))
        self.cb_hotkey_chart_pin.setText(QCoreApplication.translate("SettingDialog", u"\u56fa\u5b9a / \u53d6\u6d88\u56fa\u5b9a\u56fe\u8868\u6d6e\u7a97", None))
        self.cb_hotkey_chart_close.setText(QCoreApplication.translate("SettingDialog", u"\u5173\u95ed\u56fe\u8868\u6d6e\u7a97", None))
        self.cb_hotkey_market_overview.setText(QCoreApplication.translate("SettingDialog", u"\u6253\u5f00\u5927\u76d8\u603b\u89c8", None))
        self.cb_hotkey_settings.setText(QCoreApplication.translate("SettingDialog", u"\u6253\u5f00\u8bbe\u7f6e\u7a97\u53e3", None))
        self.gb_chart_shortcuts.setTitle(QCoreApplication.translate("SettingDialog", u"\u56fe\u8868\u6d6e\u7a97\u5feb\u6377\u952e", None))
        self.cb_chart_shortcut_prev_stock.setText(QCoreApplication.translate("SettingDialog", u"\u4e0a\u4e00\u53ea\u81ea\u9009", None))
        self.cb_chart_shortcut_next_stock.setText(QCoreApplication.translate("SettingDialog", u"\u4e0b\u4e00\u53ea\u81ea\u9009", None))
        self.cb_chart_shortcut_intraday.setText(QCoreApplication.translate("SettingDialog", u"\u5206\u65f6", None))
        self.cb_chart_shortcut_five_day.setText(QCoreApplication.translate("SettingDialog", u"5\u65e5", None))
        self.cb_chart_shortcut_daily.setText(QCoreApplication.translate("SettingDialog", u"\u65e5K", None))
        self.cb_chart_shortcut_volume.setText(QCoreApplication.translate("SettingDialog", u"\u6210\u4ea4\u91cf", None))
        self.cb_chart_shortcut_order_book.setText(QCoreApplication.translate("SettingDialog", u"\u4e94\u6863 / \u6da8\u8dcc\u5206\u5e03", None))
        self.cb_chart_shortcut_details.setText(QCoreApplication.translate("SettingDialog", u"\u663e\u793a\u6570\u636e", None))
        self.cb_chart_shortcut_overview.setText(QCoreApplication.translate("SettingDialog", u"\u5927\u76d8\u603b\u89c8", None))
        self.cb_chart_shortcut_pin.setText(QCoreApplication.translate("SettingDialog", u"\u56fa\u5b9a / \u53d6\u6d88\u56fa\u5b9a", None))
        self.cb_chart_shortcut_close.setText(QCoreApplication.translate("SettingDialog", u"\u5173\u95ed\u56fe\u8868", None))
        self.floating_title.setText(QCoreApplication.translate("SettingDialog", u"\u5916\u89c2", None))
#if QT_CONFIG(accessibility)
        self.floating_title.setAccessibleName(QCoreApplication.translate("SettingDialog", u"\u6d6e\u7a97\u8bbe\u7f6e", None))
#endif // QT_CONFIG(accessibility)
        self.btn_reset_appearance.setText(QCoreApplication.translate("SettingDialog", u"\u6062\u590d\u9ed8\u8ba4\u5916\u89c2", None))
        self.gb_theme.setTitle(QCoreApplication.translate("SettingDialog", u"\u4e3b\u9898", None))
        self.color_mode_title.setText(QCoreApplication.translate("SettingDialog", u"\u989c\u8272\u6a21\u5f0f", None))
        self.rb_color_system.setText(QCoreApplication.translate("SettingDialog", u"\u8ddf\u968f\u7cfb\u7edf", None))
        self.rb_color_light.setText(QCoreApplication.translate("SettingDialog", u"\u6d45\u8272", None))
        self.rb_color_dark.setText(QCoreApplication.translate("SettingDialog", u"\u6df1\u8272", None))
        self.cb_accent_follow_system_title.setText(QCoreApplication.translate("SettingDialog", u"\u5f3a\u8c03\u8272\u8ddf\u968f\u7cfb\u7edf\u4e3b\u9898", None))
        self.cb_accent_follow_system.setText(QCoreApplication.translate("SettingDialog", u"\u5f3a\u8c03\u8272\u8ddf\u968f\u7cfb\u7edf\u4e3b\u9898", None))
#if QT_CONFIG(accessibility)
        self.cb_accent_follow_system.setAccessibleName(QCoreApplication.translate("SettingDialog", u"\u5f3a\u8c03\u8272\u8ddf\u968f\u7cfb\u7edf\u4e3b\u9898", None))
#endif // QT_CONFIG(accessibility)
        self.btn_accent_color_title.setText(QCoreApplication.translate("SettingDialog", u"\u5f3a\u8c03\u989c\u8272", None))
        self.btn_accent_color.setText(QCoreApplication.translate("SettingDialog", u"#0078D4", None))
        self.gb_text.setTitle(QCoreApplication.translate("SettingDialog", u"\u6587\u5b57", None))
        self.label_font.setText(QCoreApplication.translate("SettingDialog", u"\u5b57\u4f53\u6837\u5f0f", None))
        self.label_font_size.setText(QCoreApplication.translate("SettingDialog", u"\u5b57\u4f53\u5927\u5c0f", None))
        self.label_current_font_size.setText(QCoreApplication.translate("SettingDialog", u"00 pt", None))
        self.label_line_interval.setText(QCoreApplication.translate("SettingDialog", u"\u884c\u95f4\u8ddd", None))
        self.label_current_line_interval.setText(QCoreApplication.translate("SettingDialog", u"+0 px", None))
        self.btn_fg_color_title.setText(QCoreApplication.translate("SettingDialog", u"\u6587\u5b57\u989c\u8272", None))
        self.btn_fg_color.setText(QCoreApplication.translate("SettingDialog", u"FFFFFF", None))
        self.cb_unicolor_title.setText(QCoreApplication.translate("SettingDialog", u"\u7edf\u4e00\u989c\u8272", None))
        self.cb_unicolor_description.setText(QCoreApplication.translate("SettingDialog", u"\u6240\u6709\u6307\u6807\u4f7f\u7528\u6587\u5b57\u989c\u8272\uff1b\u5173\u95ed\u540e\uff0c\u6309\u6da8\u8dcc\u5206\u522b\u7740\u8272\u3002", None))
        self.cb_unicolor.setText(QCoreApplication.translate("SettingDialog", u"\u7edf\u4e00\u989c\u8272", None))
#if QT_CONFIG(accessibility)
        self.cb_unicolor.setAccessibleName(QCoreApplication.translate("SettingDialog", u"\u7edf\u4e00\u989c\u8272", None))
#endif // QT_CONFIG(accessibility)
#if QT_CONFIG(accessibility)
        self.cb_unicolor.setAccessibleDescription(QCoreApplication.translate("SettingDialog", u"\u6240\u6709\u6307\u6807\u4f7f\u7528\u6587\u5b57\u989c\u8272\uff1b\u5173\u95ed\u540e\uff0c\u6309\u6da8\u8dcc\u5206\u522b\u7740\u8272\u3002", None))
#endif // QT_CONFIG(accessibility)
        self.btn_up_color_title.setText(QCoreApplication.translate("SettingDialog", u"\u4e0a\u6da8\u989c\u8272", None))
        self.btn_up_color.setText(QCoreApplication.translate("SettingDialog", u"FFFFFF", None))
        self.btn_down_color_title.setText(QCoreApplication.translate("SettingDialog", u"\u4e0b\u8dcc\u989c\u8272", None))
        self.btn_down_color.setText(QCoreApplication.translate("SettingDialog", u"FFFFFF", None))
        self.btn_neutral_color_title.setText(QCoreApplication.translate("SettingDialog", u"\u4e2d\u6027\u989c\u8272", None))
        self.btn_neutral_color.setText(QCoreApplication.translate("SettingDialog", u"FFFFFF", None))
        self.gb_background.setTitle(QCoreApplication.translate("SettingDialog", u"\u80cc\u666f", None))
        self.btn_bg_color_title.setText(QCoreApplication.translate("SettingDialog", u"\u80cc\u666f\u989c\u8272", None))
        self.btn_bg_color.setText(QCoreApplication.translate("SettingDialog", u"FFFFFF", None))
        self.float_bg_style_title.setText(QCoreApplication.translate("SettingDialog", u"\u4e3b\u6d6e\u7a97\u80cc\u666f\u6837\u5f0f", None))
        self.float_bg_style_description.setText(QCoreApplication.translate("SettingDialog", u"\u9009\u62e9\u6a21\u7cca\u6216\u6db2\u6001\u73bb\u7483\u65f6\uff0c\u6d6e\u7a97\u6574\u4f53\u4e0d\u900f\u660e\u5ea6\u4e0d\u53ef\u8c03\u6574\uff0c\u9f20\u6807\u7a7f\u900f\u529f\u80fd\u5c06\u88ab\u5173\u95ed\u3002", None))
        self.rb_float_bg_transparent.setText(QCoreApplication.translate("SettingDialog", u"\u900f\u660e", None))
        self.rb_float_bg_blur.setText(QCoreApplication.translate("SettingDialog", u"\u6a21\u7cca", None))
        self.rb_float_bg_glass.setText(QCoreApplication.translate("SettingDialog", u"\u6db2\u6001\u73bb\u7483", None))
        self.label_bg.setText(QCoreApplication.translate("SettingDialog", u"\u4e3b\u6d6e\u7a97\u80cc\u666f\u4e0d\u900f\u660e\u5ea6", None))
        self.label_bg_alpha.setText(QCoreApplication.translate("SettingDialog", u"100%", None))
        self.label_all.setText(QCoreApplication.translate("SettingDialog", u"\u4e3b\u6d6e\u7a97\u6574\u4f53\u4e0d\u900f\u660e\u5ea6", None))
        self.label_all_alpha.setText(QCoreApplication.translate("SettingDialog", u"100%", None))
        self.chart_sync_opacity_title.setText(QCoreApplication.translate("SettingDialog", u"\u56fe\u8868\u6d6e\u7a97\u6837\u5f0f\u540c\u6b65", None))
        self.cb_chart_sync_opacity.setText(QCoreApplication.translate("SettingDialog", u"\u56fe\u8868\u6d6e\u7a97\u6837\u5f0f\u540c\u6b65", None))
#if QT_CONFIG(accessibility)
        self.cb_chart_sync_opacity.setAccessibleName(QCoreApplication.translate("SettingDialog", u"\u56fe\u8868\u6d6e\u7a97\u6837\u5f0f\u540c\u6b65", None))
#endif // QT_CONFIG(accessibility)
        self.chart_bg_style_title.setText(QCoreApplication.translate("SettingDialog", u"\u56fe\u8868\u6d6e\u7a97\u80cc\u666f\u6837\u5f0f", None))
        self.chart_bg_style_description.setText(QCoreApplication.translate("SettingDialog", u"\u9009\u62e9\u6a21\u7cca\u6216\u6db2\u6001\u73bb\u7483\u65f6\uff0c\u56fe\u8868\u6d6e\u7a97\u6574\u4f53\u4e0d\u900f\u660e\u5ea6\u4e0d\u53ef\u8c03\u6574\u3002", None))
        self.rb_chart_bg_transparent.setText(QCoreApplication.translate("SettingDialog", u"\u900f\u660e", None))
        self.rb_chart_bg_blur.setText(QCoreApplication.translate("SettingDialog", u"\u6a21\u7cca", None))
        self.rb_chart_bg_glass.setText(QCoreApplication.translate("SettingDialog", u"\u6db2\u6001\u73bb\u7483", None))
        self.label_chart_bg.setText(QCoreApplication.translate("SettingDialog", u"\u56fe\u8868\u6d6e\u7a97\u80cc\u666f\u4e0d\u900f\u660e\u5ea6", None))
        self.label_chart_bg_alpha.setText(QCoreApplication.translate("SettingDialog", u"100%", None))
        self.label_chart_all.setText(QCoreApplication.translate("SettingDialog", u"\u56fe\u8868\u6d6e\u7a97\u6574\u4f53\u4e0d\u900f\u660e\u5ea6", None))
        self.label_chart_all_alpha.setText(QCoreApplication.translate("SettingDialog", u"100%", None))
        self.gb_icon.setTitle(QCoreApplication.translate("SettingDialog", u"\u56fe\u6807", None))
#if QT_CONFIG(tooltip)
        self.btn_icon_lightClassic.setToolTip(QCoreApplication.translate("SettingDialog", u"\u7ecf\u5178 \u6d45\u8272", None))
#endif // QT_CONFIG(tooltip)
        self.btn_icon_lightClassic.setText("")
#if QT_CONFIG(tooltip)
        self.btn_icon_darkClassic.setToolTip(QCoreApplication.translate("SettingDialog", u"\u7ecf\u5178 \u6df1\u8272", None))
#endif // QT_CONFIG(tooltip)
        self.btn_icon_darkClassic.setText("")
        self.iconClassicCaption.setText(QCoreApplication.translate("SettingDialog", u"\u7ecf\u5178", None))
#if QT_CONFIG(tooltip)
        self.btn_icon_lightG.setToolTip(QCoreApplication.translate("SettingDialog", u"\u805a\u7126 \u6d45\u8272", None))
#endif // QT_CONFIG(tooltip)
        self.btn_icon_lightG.setText("")
#if QT_CONFIG(tooltip)
        self.btn_icon_darkG.setToolTip(QCoreApplication.translate("SettingDialog", u"\u805a\u7126 \u6df1\u8272", None))
#endif // QT_CONFIG(tooltip)
        self.btn_icon_darkG.setText("")
        self.iconFocusCaption.setText(QCoreApplication.translate("SettingDialog", u"\u805a\u7126", None))
#if QT_CONFIG(tooltip)
        self.btn_icon_default.setToolTip(QCoreApplication.translate("SettingDialog", u"\u73bb\u7483 \u6d45\u8272", None))
#endif // QT_CONFIG(tooltip)
        self.btn_icon_default.setText("")
#if QT_CONFIG(tooltip)
        self.btn_icon_dark.setToolTip(QCoreApplication.translate("SettingDialog", u"\u73bb\u7483 \u6df1\u8272", None))
#endif // QT_CONFIG(tooltip)
        self.btn_icon_dark.setText("")
        self.iconDefaultCaption.setText(QCoreApplication.translate("SettingDialog", u"\u73bb\u7483", None))
#if QT_CONFIG(tooltip)
        self.btn_icon_custom.setToolTip(QCoreApplication.translate("SettingDialog", u"\u9009\u62e9\u81ea\u5b9a\u4e49\u56fe\u6807", None))
#endif // QT_CONFIG(tooltip)
        self.btn_icon_custom.setText(QCoreApplication.translate("SettingDialog", u"+", None))
        self.iconCustomCaption.setText(QCoreApplication.translate("SettingDialog", u"\u81ea\u5b9a\u4e49", None))
        self.taskbar_title.setText(QCoreApplication.translate("SettingDialog", u"\u4efb\u52a1\u680f", None))
#if QT_CONFIG(accessibility)
        self.taskbar_title.setAccessibleName(QCoreApplication.translate("SettingDialog", u"\u4efb\u52a1\u680f\u8bbe\u7f6e", None))
#endif // QT_CONFIG(accessibility)
        self.taskbar_enabled_title.setText(QCoreApplication.translate("SettingDialog", u"\u4efb\u52a1\u680f\u884c\u60c5\u6a21\u5f0f", None))
        self.taskbar_enabled_description.setText(QCoreApplication.translate("SettingDialog", u"\u5c06\u884c\u60c5\u5d4c\u5165 Windows \u4efb\u52a1\u680f\uff0c\u53ef\u6cbf\u4efb\u52a1\u680f\u5de6\u53f3\u62d6\u52a8\u3002", None))
        self.taskbar_enabled.setText(QCoreApplication.translate("SettingDialog", u"\u4efb\u52a1\u680f\u884c\u60c5\u6a21\u5f0f", None))
#if QT_CONFIG(accessibility)
        self.taskbar_enabled.setAccessibleName(QCoreApplication.translate("SettingDialog", u"\u4efb\u52a1\u680f\u884c\u60c5\u6a21\u5f0f", None))
#endif // QT_CONFIG(accessibility)
#if QT_CONFIG(accessibility)
        self.taskbar_enabled.setAccessibleDescription(QCoreApplication.translate("SettingDialog", u"\u5c06\u884c\u60c5\u6d6e\u7a97\u5d4c\u5165Windows\u4efb\u52a1\u680f\u4e2d\u663e\u793a\u3002", None))
#endif // QT_CONFIG(accessibility)
#if QT_CONFIG(tooltip)
        self.taskbar_enabled.setToolTip(QCoreApplication.translate("SettingDialog", u"\u5f00\u542f\u540e\u7acb\u5373\u663e\u793a\u4efb\u52a1\u680f\u884c\u60c5\uff1b\u5173\u95ed\u540e\u6062\u590d\u6d6e\u7a97\uff0c\u5e76\u505c\u6b62\u4efb\u52a1\u680f\u663e\u793a\u3002", None))
#endif // QT_CONFIG(tooltip)
        self.taskbar_dual_open_title.setText(QCoreApplication.translate("SettingDialog", u"\u5141\u8bb8\u6d6e\u7a97\u4e0e\u4efb\u52a1\u680f\u540c\u65f6\u663e\u793a", None))
        self.taskbar_dual_open_description.setText(QCoreApplication.translate("SettingDialog", u"\u540c\u65f6\u663e\u793a\u6d6e\u7a97\u548c\u4efb\u52a1\u680f\u884c\u60c5\uff0c\u4e24\u5904\u540c\u6b65\u9690\u85cf\u548c\u6062\u590d\u3002", None))
        self.taskbar_dual_open.setText(QCoreApplication.translate("SettingDialog", u"\u5141\u8bb8\u6d6e\u7a97\u4e0e\u4efb\u52a1\u680f\u540c\u65f6\u663e\u793a", None))
#if QT_CONFIG(accessibility)
        self.taskbar_dual_open.setAccessibleName(QCoreApplication.translate("SettingDialog", u"\u5141\u8bb8\u6d6e\u7a97\u4e0e\u4efb\u52a1\u680f\u540c\u65f6\u663e\u793a", None))
#endif // QT_CONFIG(accessibility)
#if QT_CONFIG(accessibility)
        self.taskbar_dual_open.setAccessibleDescription(QCoreApplication.translate("SettingDialog", u"\u540c\u65f6\u663e\u793a\u6d6e\u7a97\u548c\u4efb\u52a1\u680f\u884c\u60c5\uff0c\u4e24\u5904\u540c\u6b65\u9690\u85cf\u548c\u6062\u590d\u3002", None))
#endif // QT_CONFIG(accessibility)
        self.taskbar_style_settings.setTitle(QCoreApplication.translate("SettingDialog", u"\u5916\u89c2", None))
        self.taskbarLimitsLayout_label_0.setText(QCoreApplication.translate("SettingDialog", u"\u884c\u6570\u9650\u5236", None))
        self.taskbar_rows.setSuffix(QCoreApplication.translate("SettingDialog", u" \u884c", None))
        self.taskbar_style_settings_layout_label_3.setText(QCoreApplication.translate("SettingDialog", u"\u4e0d\u900f\u660e\u5ea6", None))
#if QT_CONFIG(tooltip)
        self.taskbar_opacity_pct.setToolTip(QCoreApplication.translate("SettingDialog", u"\u4efb\u52a1\u680f\u6587\u5b57\u4e0d\u900f\u660e\u5ea6", None))
#endif // QT_CONFIG(tooltip)
        self.taskbar_opacity_pct_label.setText(QCoreApplication.translate("SettingDialog", u"50%", None))
        self.taskbar_size_title.setText(QCoreApplication.translate("SettingDialog", u"\u6587\u5b57\u5927\u5c0f", None))
        self.taskbar_font_size_label.setText(QCoreApplication.translate("SettingDialog", u"8 pt", None))
        self.taskbar_auto_color_title.setText(QCoreApplication.translate("SettingDialog", u"\u81ea\u52a8\u6587\u5b57\u989c\u8272", None))
        self.taskbar_auto_color_description.setText(QCoreApplication.translate("SettingDialog", u"\u8ddf\u968f\u7cfb\u7edf\u4e3b\u9898\uff1a\u6df1\u8272\u6a21\u5f0f\u4f7f\u7528\u767d\u8272\uff0c\u6d45\u8272\u6a21\u5f0f\u4f7f\u7528\u9ed1\u8272\u3002", None))
        self.taskbar_auto_color.setText(QCoreApplication.translate("SettingDialog", u"\u81ea\u52a8\u6587\u5b57\u989c\u8272", None))
#if QT_CONFIG(accessibility)
        self.taskbar_auto_color.setAccessibleName(QCoreApplication.translate("SettingDialog", u"\u81ea\u52a8\u6587\u5b57\u989c\u8272", None))
#endif // QT_CONFIG(accessibility)
#if QT_CONFIG(accessibility)
        self.taskbar_auto_color.setAccessibleDescription(QCoreApplication.translate("SettingDialog", u"\u8ddf\u968f\u7cfb\u7edf\u4e3b\u9898\uff1a\u6df1\u8272\u6a21\u5f0f\u4f7f\u7528\u767d\u8272\uff0c\u6d45\u8272\u6a21\u5f0f\u4f7f\u7528\u9ed1\u8272\u3002", None))
#endif // QT_CONFIG(accessibility)
        self.taskbar_color_caption.setText(QCoreApplication.translate("SettingDialog", u"\u6587\u5b57\u989c\u8272", None))
        self.btn_taskbar_color_description.setText(QCoreApplication.translate("SettingDialog", u"\u5173\u95ed\u81ea\u52a8\u6587\u5b57\u989c\u8272\u540e\uff0c\u53ef\u9009\u62e9\u4efb\u52a1\u680f\u6587\u5b57\u7684\u989c\u8272\u3002", None))
        self.btn_taskbar_color.setText(QCoreApplication.translate("SettingDialog", u"FFFFFF", None))
        self.taskbar_metric_settings.setTitle(QCoreApplication.translate("SettingDialog", u"\u6307\u6807", None))
        self.taskbar_sync_metrics_title.setText(QCoreApplication.translate("SettingDialog", u"\u540c\u6b65\u6d6e\u7a97\u6307\u6807", None))
        self.taskbar_sync_metrics_description.setText(QCoreApplication.translate("SettingDialog", u"\u8ddf\u968f\u6d6e\u7a97\u9009\u62e9\u7684\u663e\u793a\u6307\u6807\u53ca\u6392\u5217\u987a\u5e8f\u3002", None))
        self.taskbar_sync_metrics.setText(QCoreApplication.translate("SettingDialog", u"\u540c\u6b65\u6d6e\u7a97\u6307\u6807", None))
#if QT_CONFIG(accessibility)
        self.taskbar_sync_metrics.setAccessibleName(QCoreApplication.translate("SettingDialog", u"\u540c\u6b65\u6d6e\u7a97\u6307\u6807", None))
#endif // QT_CONFIG(accessibility)
#if QT_CONFIG(accessibility)
        self.taskbar_sync_metrics.setAccessibleDescription(QCoreApplication.translate("SettingDialog", u"\u8ddf\u968f\u6d6e\u7a97\u9009\u62e9\u7684\u663e\u793a\u6307\u6807\u53ca\u6392\u5217\u987a\u5e8f\u3002", None))
#endif // QT_CONFIG(accessibility)
        self.taskbar_paging_settings.setTitle(QCoreApplication.translate("SettingDialog", u"\u7ffb\u9875", None))
        self.taskbar_sync_paging_title.setText(QCoreApplication.translate("SettingDialog", u"\u540c\u6b65\u6d6e\u7a97\u7ffb\u9875", None))
        self.taskbar_sync_paging_description.setText(QCoreApplication.translate("SettingDialog", u"\u8ddf\u968f\u6d6e\u7a97\u7684\u7ffb\u9875\u65b9\u5f0f\u53ca\u81ea\u52a8\u7ffb\u9875\u95f4\u9694\u3002", None))
        self.taskbar_sync_paging.setText(QCoreApplication.translate("SettingDialog", u"\u540c\u6b65\u6d6e\u7a97\u7ffb\u9875", None))
#if QT_CONFIG(accessibility)
        self.taskbar_sync_paging.setAccessibleName(QCoreApplication.translate("SettingDialog", u"\u540c\u6b65\u6d6e\u7a97\u7ffb\u9875", None))
#endif // QT_CONFIG(accessibility)
#if QT_CONFIG(accessibility)
        self.taskbar_sync_paging.setAccessibleDescription(QCoreApplication.translate("SettingDialog", u"\u8ddf\u968f\u6d6e\u7a97\u7684\u7ffb\u9875\u65b9\u5f0f\u53ca\u81ea\u52a8\u7ffb\u9875\u95f4\u9694\u3002", None))
#endif // QT_CONFIG(accessibility)
        self.taskbar_paging_settings_layout_label_0.setText(QCoreApplication.translate("SettingDialog", u"\u7ffb\u9875\u65b9\u5f0f", None))
        self.taskbar_page_mode.setItemText(0, QCoreApplication.translate("SettingDialog", u"\u4e0d\u7ffb\u9875", None))
        self.taskbar_page_mode.setItemText(1, QCoreApplication.translate("SettingDialog", u"\u624b\u52a8\u7ffb\u9875", None))
        self.taskbar_page_mode.setItemText(2, QCoreApplication.translate("SettingDialog", u"\u81ea\u52a8\u7ffb\u9875", None))

        self.taskbar_paging_settings_layout_label_1.setText(QCoreApplication.translate("SettingDialog", u"\u81ea\u52a8\u95f4\u9694", None))
        self.taskbar_page_interval.setSuffix(QCoreApplication.translate("SettingDialog", u" \u79d2", None))
        self.taskbar_split_settings.setTitle(QCoreApplication.translate("SettingDialog", u"\u5206\u680f", None))
        self.taskbar_sync_split_title.setText(QCoreApplication.translate("SettingDialog", u"\u540c\u6b65\u6d6e\u7a97\u5206\u680f", None))
        self.taskbar_sync_split_description.setText(QCoreApplication.translate("SettingDialog", u"\u8ddf\u968f\u6d6e\u7a97\u7684\u5206\u680f\u4e0e\u5206\u9694\u7ebf\u8bbe\u7f6e\u3002", None))
        self.taskbar_sync_split.setText(QCoreApplication.translate("SettingDialog", u"\u540c\u6b65\u6d6e\u7a97\u5206\u680f", None))
#if QT_CONFIG(accessibility)
        self.taskbar_sync_split.setAccessibleName(QCoreApplication.translate("SettingDialog", u"\u540c\u6b65\u6d6e\u7a97\u5206\u680f", None))
#endif // QT_CONFIG(accessibility)
#if QT_CONFIG(accessibility)
        self.taskbar_sync_split.setAccessibleDescription(QCoreApplication.translate("SettingDialog", u"\u8ddf\u968f\u6d6e\u7a97\u7684\u5206\u680f\u4e0e\u5206\u9694\u7ebf\u8bbe\u7f6e\u3002", None))
#endif // QT_CONFIG(accessibility)
        self.taskbar_split_enabled_title.setText(QCoreApplication.translate("SettingDialog", u"\u542f\u7528\u5206\u680f", None))
        self.taskbar_split_enabled.setText(QCoreApplication.translate("SettingDialog", u"\u542f\u7528\u5206\u680f", None))
#if QT_CONFIG(accessibility)
        self.taskbar_split_enabled.setAccessibleName(QCoreApplication.translate("SettingDialog", u"\u542f\u7528\u5206\u680f", None))
#endif // QT_CONFIG(accessibility)
#if QT_CONFIG(accessibility)
        self.taskbar_split_enabled.setAccessibleDescription(QCoreApplication.translate("SettingDialog", u"\u5c06\u5f53\u524d\u9875\u6807\u7684\u5206\u4e3a\u5de6\u53f3\u4e24\u680f\uff0c\u4e24\u680f\u5171\u540c\u7ffb\u9875\u3002", None))
#endif // QT_CONFIG(accessibility)
        self.taskbar_split_separator_title.setText(QCoreApplication.translate("SettingDialog", u"\u663e\u793a\u5206\u9694\u7ebf", None))
        self.taskbar_split_separator.setText(QCoreApplication.translate("SettingDialog", u"\u663e\u793a\u5206\u9694\u7ebf", None))
#if QT_CONFIG(accessibility)
        self.taskbar_split_separator.setAccessibleName(QCoreApplication.translate("SettingDialog", u"\u663e\u793a\u5206\u9694\u7ebf", None))
#endif // QT_CONFIG(accessibility)
#if QT_CONFIG(accessibility)
        self.taskbar_split_separator.setAccessibleDescription(QCoreApplication.translate("SettingDialog", u"\u5728\u5de6\u53f3\u4e24\u680f\u4e4b\u95f4\u663e\u793a\u5206\u9694\u7ebf\u3002", None))
#endif // QT_CONFIG(accessibility)
        self.menubar_enabled_title.setText(QCoreApplication.translate("SettingDialog", u"\u83dc\u5355\u680f\u884c\u60c5\u6a21\u5f0f", None))
        self.menubar_enabled_description.setText(QCoreApplication.translate("SettingDialog", u"\u5728\u5c4f\u5e55\u9876\u90e8\u83dc\u5355\u680f\u663e\u793a\u884c\u60c5\uff0c\u53ef\u901a\u8fc7\u53f3\u952e\u83dc\u5355\u5207\u6362\u3002\u70b9\u51fb\u4e2a\u80a1\u67e5\u770b\u56fe\u8868\uff0c\u70b9\u51fb\u7a0b\u5e8f\u56fe\u6807\u6216\u53f3\u952e\u6253\u5f00\u83dc\u5355\u3002", None))
        self.menubar_enabled.setText(QCoreApplication.translate("SettingDialog", u"\u83dc\u5355\u680f\u884c\u60c5\u6a21\u5f0f", None))
#if QT_CONFIG(accessibility)
        self.menubar_enabled.setAccessibleName(QCoreApplication.translate("SettingDialog", u"\u83dc\u5355\u680f\u884c\u60c5\u6a21\u5f0f", None))
#endif // QT_CONFIG(accessibility)
#if QT_CONFIG(accessibility)
        self.menubar_enabled.setAccessibleDescription(QCoreApplication.translate("SettingDialog", u"\u5c06\u81ea\u9009\u884c\u60c5\u5e76\u6392\u663e\u793a\u5728 macOS \u83dc\u5355\u680f\u4e2d\u3002", None))
#endif // QT_CONFIG(accessibility)
#if QT_CONFIG(tooltip)
        self.menubar_enabled.setToolTip(QCoreApplication.translate("SettingDialog", u"\u5f00\u542f\u540e\u7acb\u5373\u5728\u83dc\u5355\u680f\u663e\u793a\u884c\u60c5\uff1b\u5173\u95ed\u540e\u6062\u590d\u6d6e\u7a97\u3002", None))
#endif // QT_CONFIG(tooltip)
        self.menubar_dual_open_title.setText(QCoreApplication.translate("SettingDialog", u"\u5141\u8bb8\u6d6e\u7a97\u4e0e\u83dc\u5355\u680f\u540c\u65f6\u663e\u793a", None))
        self.menubar_dual_open_description.setText(QCoreApplication.translate("SettingDialog", u"\u540c\u65f6\u663e\u793a\u6d6e\u7a97\u548c\u83dc\u5355\u680f\u884c\u60c5\uff0c\u4e24\u5904\u540c\u6b65\u9690\u85cf\u548c\u6062\u590d\u3002", None))
        self.menubar_dual_open.setText(QCoreApplication.translate("SettingDialog", u"\u5141\u8bb8\u6d6e\u7a97\u4e0e\u83dc\u5355\u680f\u540c\u65f6\u663e\u793a", None))
#if QT_CONFIG(accessibility)
        self.menubar_dual_open.setAccessibleName(QCoreApplication.translate("SettingDialog", u"\u5141\u8bb8\u6d6e\u7a97\u4e0e\u83dc\u5355\u680f\u540c\u65f6\u663e\u793a", None))
#endif // QT_CONFIG(accessibility)
#if QT_CONFIG(accessibility)
        self.menubar_dual_open.setAccessibleDescription(QCoreApplication.translate("SettingDialog", u"\u540c\u65f6\u663e\u793a\u6d6e\u7a97\u548c\u83dc\u5355\u680f\u884c\u60c5\uff0c\u4e24\u5904\u540c\u6b65\u9690\u85cf\u548c\u6062\u590d\u3002", None))
#endif // QT_CONFIG(accessibility)
        self.menubar_style_settings.setTitle(QCoreApplication.translate("SettingDialog", u"\u5916\u89c2", None))
        self.menubar_max_items_title.setText(QCoreApplication.translate("SettingDialog", u"\u663e\u793a\u6570\u91cf", None))
        self.menubar_max_items.setSuffix(QCoreApplication.translate("SettingDialog", u" \u53ea", None))
        self.menubar_size_title.setText(QCoreApplication.translate("SettingDialog", u"\u6587\u5b57\u5927\u5c0f", None))
        self.menubar_font_size_label.setText(QCoreApplication.translate("SettingDialog", u"9 pt", None))
        self.menubar_opacity_title.setText(QCoreApplication.translate("SettingDialog", u"\u4e0d\u900f\u660e\u5ea6", None))
#if QT_CONFIG(tooltip)
        self.menubar_opacity_pct.setToolTip(QCoreApplication.translate("SettingDialog", u"\u83dc\u5355\u680f\u6587\u5b57\u4e0d\u900f\u660e\u5ea6", None))
#endif // QT_CONFIG(tooltip)
        self.menubar_opacity_pct_label.setText(QCoreApplication.translate("SettingDialog", u"100%", None))
        self.menubar_item_spacing_title.setText(QCoreApplication.translate("SettingDialog", u"\u95f4\u8ddd", None))
#if QT_CONFIG(tooltip)
        self.menubar_item_spacing.setToolTip(QCoreApplication.translate("SettingDialog", u"\u7a0b\u5e8f\u56fe\u6807\u4e0e\u5404\u4e2a\u80a1\u4e4b\u95f4\u7684\u95f4\u8ddd", None))
#endif // QT_CONFIG(tooltip)
        self.menubar_item_spacing_label.setText(QCoreApplication.translate("SettingDialog", u"4 px", None))
        self.menubar_show_separator_title.setText(QCoreApplication.translate("SettingDialog", u"\u663e\u793a\u5206\u9694\u7ebf", None))
        self.menubar_show_separator_description.setText(QCoreApplication.translate("SettingDialog", u"\u5728\u7a0b\u5e8f\u56fe\u6807\u4e0e\u5404\u4e2a\u80a1\u4e4b\u95f4\u663e\u793a\u7ad6\u5411\u5206\u9694\u7ebf\u3002", None))
        self.menubar_show_separator.setText(QCoreApplication.translate("SettingDialog", u"\u663e\u793a\u5206\u9694\u7ebf", None))
#if QT_CONFIG(accessibility)
        self.menubar_show_separator.setAccessibleName(QCoreApplication.translate("SettingDialog", u"\u663e\u793a\u5206\u9694\u7ebf", None))
#endif // QT_CONFIG(accessibility)
#if QT_CONFIG(accessibility)
        self.menubar_show_separator.setAccessibleDescription(QCoreApplication.translate("SettingDialog", u"\u5728\u7a0b\u5e8f\u56fe\u6807\u4e0e\u5404\u4e2a\u80a1\u4e4b\u95f4\u663e\u793a\u7ad6\u5411\u5206\u9694\u7ebf\u3002", None))
#endif // QT_CONFIG(accessibility)
        self.menubar_auto_color_title.setText(QCoreApplication.translate("SettingDialog", u"\u81ea\u52a8\u6587\u5b57\u989c\u8272", None))
        self.menubar_auto_color_description.setText(QCoreApplication.translate("SettingDialog", u"\u8ddf\u968f\u83dc\u5355\u680f\u5916\u89c2\uff1a\u6df1\u8272\u83dc\u5355\u680f\u4f7f\u7528\u767d\u8272\uff0c\u6d45\u8272\u83dc\u5355\u680f\u4f7f\u7528\u9ed1\u8272\u3002", None))
        self.menubar_auto_color.setText(QCoreApplication.translate("SettingDialog", u"\u81ea\u52a8\u6587\u5b57\u989c\u8272", None))
#if QT_CONFIG(accessibility)
        self.menubar_auto_color.setAccessibleName(QCoreApplication.translate("SettingDialog", u"\u81ea\u52a8\u6587\u5b57\u989c\u8272", None))
#endif // QT_CONFIG(accessibility)
#if QT_CONFIG(accessibility)
        self.menubar_auto_color.setAccessibleDescription(QCoreApplication.translate("SettingDialog", u"\u8ddf\u968f\u83dc\u5355\u680f\u5916\u89c2\uff1a\u6df1\u8272\u83dc\u5355\u680f\u4f7f\u7528\u767d\u8272\uff0c\u6d45\u8272\u83dc\u5355\u680f\u4f7f\u7528\u9ed1\u8272\u3002", None))
#endif // QT_CONFIG(accessibility)
        self.menubar_color_caption.setText(QCoreApplication.translate("SettingDialog", u"\u6587\u5b57\u989c\u8272", None))
        self.btn_menubar_color_description.setText(QCoreApplication.translate("SettingDialog", u"\u5173\u95ed\u81ea\u52a8\u6587\u5b57\u989c\u8272\u540e\uff0c\u53ef\u9009\u62e9\u83dc\u5355\u680f\u6587\u5b57\u7684\u989c\u8272\u3002", None))
        self.btn_menubar_color.setText(QCoreApplication.translate("SettingDialog", u"FFFFFF", None))
        self.menubar_metric_settings.setTitle(QCoreApplication.translate("SettingDialog", u"\u6307\u6807", None))
        self.menubar_sync_metrics_title.setText(QCoreApplication.translate("SettingDialog", u"\u540c\u6b65\u6d6e\u7a97\u6307\u6807", None))
        self.menubar_sync_metrics_description.setText(QCoreApplication.translate("SettingDialog", u"\u8ddf\u968f\u6d6e\u7a97\u9009\u62e9\u7684\u663e\u793a\u6307\u6807\u53ca\u6392\u5217\u987a\u5e8f\uff0c\u5e76\u4ee5\u5355\u884c\u663e\u793a\u3002", None))
        self.menubar_sync_metrics.setText(QCoreApplication.translate("SettingDialog", u"\u540c\u6b65\u6d6e\u7a97\u6307\u6807", None))
#if QT_CONFIG(accessibility)
        self.menubar_sync_metrics.setAccessibleName(QCoreApplication.translate("SettingDialog", u"\u540c\u6b65\u6d6e\u7a97\u6307\u6807", None))
#endif // QT_CONFIG(accessibility)
#if QT_CONFIG(accessibility)
        self.menubar_sync_metrics.setAccessibleDescription(QCoreApplication.translate("SettingDialog", u"\u8ddf\u968f\u6d6e\u7a97\u9009\u62e9\u7684\u663e\u793a\u6307\u6807\u53ca\u6392\u5217\u987a\u5e8f\uff0c\u5e76\u4ee5\u5355\u884c\u663e\u793a\u3002", None))
#endif // QT_CONFIG(accessibility)
        self.menubar_two_lines_title.setText(QCoreApplication.translate("SettingDialog", u"\u53cc\u884c\u663e\u793a", None))
        self.menubar_two_lines_description.setText(QCoreApplication.translate("SettingDialog", u"\u5f00\u542f\u540e\u83dc\u5355\u680f\u6309\u4e0a\u4e0b\u4e24\u884c\u663e\u793a\uff0c\u53ef\u5c06\u4e0b\u65b9\u5df2\u663e\u793a\u6307\u6807\u62d6\u52a8\u5230\u4efb\u610f\u884c\u3002", None))
        self.menubar_two_lines.setText(QCoreApplication.translate("SettingDialog", u"\u53cc\u884c\u663e\u793a", None))
#if QT_CONFIG(accessibility)
        self.menubar_two_lines.setAccessibleName(QCoreApplication.translate("SettingDialog", u"\u53cc\u884c\u663e\u793a", None))
#endif // QT_CONFIG(accessibility)
#if QT_CONFIG(accessibility)
        self.menubar_two_lines.setAccessibleDescription(QCoreApplication.translate("SettingDialog", u"\u5f00\u542f\u540e\u83dc\u5355\u680f\u6309\u4e0a\u4e0b\u4e24\u884c\u663e\u793a\uff0c\u53ef\u5c06\u4e0b\u65b9\u5df2\u663e\u793a\u6307\u6807\u62d6\u52a8\u5230\u4efb\u610f\u884c\u3002", None))
#endif // QT_CONFIG(accessibility)
        self.menubar_paging_settings.setTitle(QCoreApplication.translate("SettingDialog", u"\u7ffb\u9875", None))
        self.menubar_paging_mode_label.setText(QCoreApplication.translate("SettingDialog", u"\u7ffb\u9875\u65b9\u5f0f", None))
        self.menubar_page_mode.setItemText(0, QCoreApplication.translate("SettingDialog", u"\u53ea\u663e\u793a\u524d N \u53ea", None))
        self.menubar_page_mode.setItemText(1, QCoreApplication.translate("SettingDialog", u"\u81ea\u52a8\u7ffb\u9875", None))

        self.menubar_paging_interval_label.setText(QCoreApplication.translate("SettingDialog", u"\u81ea\u52a8\u95f4\u9694", None))
        self.menubar_page_interval.setSuffix(QCoreApplication.translate("SettingDialog", u" \u79d2", None))
        self.cb_hide_tray_icon_title.setText(QCoreApplication.translate("SettingDialog", u"\u9690\u85cf\u6258\u76d8\u56fe\u6807", None))
        self.cb_hide_tray_icon_description.setText(QCoreApplication.translate("SettingDialog", u"\u5f00\u542f\u540e\u4e0d\u5728 Windows \u6258\u76d8\u4e2d\u663e\u793a\u672c\u7a0b\u5e8f\u56fe\u6807\u3002", None))
        self.cb_hide_tray_icon.setText(QCoreApplication.translate("SettingDialog", u"\u9690\u85cf\u6258\u76d8\u56fe\u6807", None))
#if QT_CONFIG(accessibility)
        self.cb_hide_tray_icon.setAccessibleName(QCoreApplication.translate("SettingDialog", u"\u9690\u85cf\u6258\u76d8\u56fe\u6807", None))
#endif // QT_CONFIG(accessibility)
#if QT_CONFIG(accessibility)
        self.cb_hide_tray_icon.setAccessibleDescription(QCoreApplication.translate("SettingDialog", u"\u5f00\u542f\u540e\u4e0d\u5728 Windows \u6258\u76d8\u4e2d\u663e\u793a\u672c\u7a0b\u5e8f\u56fe\u6807\u3002", None))
#endif // QT_CONFIG(accessibility)
        self.about_title.setText(QCoreApplication.translate("SettingDialog", u"\u5173\u4e8e", None))
#if QT_CONFIG(accessibility)
        self.about_title.setAccessibleName(QCoreApplication.translate("SettingDialog", u"\u5173\u4e8e\u8bbe\u7f6e", None))
#endif // QT_CONFIG(accessibility)
        self.gb_about.setTitle(QCoreApplication.translate("SettingDialog", u"StockWidget - \u6781\u7b80\u684c\u9762\u76ef\u76d8", None))
        self.label_version_state.setText(QCoreApplication.translate("SettingDialog", u"\U0001f4e6 \U00005f53\U0000524d\U00007a0b\U00005e8f\U00007248\U0000672c", None))
        self.label_data_state.setText(QCoreApplication.translate("SettingDialog", u"\u5e02\u573a\u4ee3\u7801\u6570\u636e", None))
        self.label_about_info.setText("")
        self.gb_code_lists.setTitle(QCoreApplication.translate("SettingDialog", u"\u5e02\u573a\u4ee3\u7801\u5217\u8868", None))
        ___qtablewidgetitem = self.table_code_lists.horizontalHeaderItem(0)
        ___qtablewidgetitem.setText(QCoreApplication.translate("SettingDialog", u"\u7c7b\u522b", None));
        ___qtablewidgetitem1 = self.table_code_lists.horizontalHeaderItem(1)
        ___qtablewidgetitem1.setText(QCoreApplication.translate("SettingDialog", u"\u8bc1\u5238\u6570\u91cf", None));
        ___qtablewidgetitem2 = self.table_code_lists.horizontalHeaderItem(2)
        ___qtablewidgetitem2.setText(QCoreApplication.translate("SettingDialog", u"\u66f4\u65b0\u65f6\u95f4", None));
        self.btn_check_update.setText(QCoreApplication.translate("SettingDialog", u"\u68c0\u67e5\u7a0b\u5e8f\u66f4\u65b0", None))
        self.btn_reset_settings.setText(QCoreApplication.translate("SettingDialog", u"\u6062\u590d\u9ed8\u8ba4\u8bbe\u7f6e", None))
#if QT_CONFIG(tooltip)
        self.btn_reset_settings.setToolTip(QCoreApplication.translate("SettingDialog", u"\u6062\u590d\u5237\u65b0\u95f4\u9694\u3001\u6307\u6807\u3001\u529f\u80fd\u5f00\u5173\u548c\u5feb\u6377\u952e", None))
#endif // QT_CONFIG(tooltip)
    # retranslateUi
