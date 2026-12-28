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
    QLineEdit, QListWidget, QListWidgetItem, QProgressBar,
    QPushButton, QRadioButton, QScrollArea, QSizePolicy,
    QSlider, QSpacerItem, QSpinBox, QStackedWidget,
    QTableWidget, QTableWidgetItem, QTimeEdit, QVBoxLayout,
    QWidget)

from stockwidget.ui.controls.metrics import MetricPoolWidget
from stockwidget.ui.controls.mini_chart_preview import MiniChartOption
from stockwidget.ui.controls.settings_widgets import (CustomIconButton, HideTimeChipBar, HotkeySequenceEdit, HotkeyStatus,
    PillToggleButton, StatusDot, ToggleSwitch)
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
        self.watchlistHeaderLayout = QHBoxLayout()
        self.watchlistHeaderLayout.setObjectName(u"watchlistHeaderLayout")
        self.watchlist_title = QLabel(self.watchlist_content)
        self.watchlist_title.setObjectName(u"watchlist_title")
        self.watchlist_title.setMinimumSize(QSize(0, 30))
        self.watchlist_title.setMaximumSize(QSize(16777215, 30))

        self.watchlistHeaderLayout.addWidget(self.watchlist_title)

        self.watchlistHeaderSpacer = QSpacerItem(0, 0, QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Minimum)

        self.watchlistHeaderLayout.addItem(self.watchlistHeaderSpacer)

        self.btn_clear_watchlist = QPushButton(self.watchlist_content)
        self.btn_clear_watchlist.setObjectName(u"btn_clear_watchlist")
        self.btn_clear_watchlist.setAutoDefault(False)
        self.btn_clear_watchlist.setFlat(True)
        self.btn_clear_watchlist.setMinimumSize(QSize(124, 28))
        self.btn_clear_watchlist.setMaximumSize(QSize(124, 28))
        self.btn_clear_watchlist.setProperty(u"destructive", True)

        self.watchlistHeaderLayout.addWidget(self.btn_clear_watchlist)


        self.watchlistContentLayout.addLayout(self.watchlistHeaderLayout)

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
        self.btn_add.setMinimumSize(QSize(72, 28))
        self.btn_add.setMaximumSize(QSize(72, 28))

        self.watchlistToolbar.addWidget(self.btn_add)

        self.btn_del = QPushButton(self.gb_list)
        self.btn_del.setObjectName(u"btn_del")
        self.btn_del.setAutoDefault(False)
        self.btn_del.setFlat(True)
        self.btn_del.setMinimumSize(QSize(72, 28))
        self.btn_del.setMaximumSize(QSize(72, 28))

        self.watchlistToolbar.addWidget(self.btn_del)

        self.btn_top = QPushButton(self.gb_list)
        self.btn_top.setObjectName(u"btn_top")
        self.btn_top.setAutoDefault(False)
        self.btn_top.setFlat(True)
        self.btn_top.setMinimumSize(QSize(72, 28))
        self.btn_top.setMaximumSize(QSize(72, 28))

        self.watchlistToolbar.addWidget(self.btn_top)

        self.watchlistToolbarSpacer = QSpacerItem(0, 0, QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Minimum)

        self.watchlistToolbar.addItem(self.watchlistToolbarSpacer)

        self.btn_clear_holdings = QPushButton(self.gb_list)
        self.btn_clear_holdings.setObjectName(u"btn_clear_holdings")
        self.btn_clear_holdings.setAutoDefault(False)
        self.btn_clear_holdings.setFlat(True)
        self.btn_clear_holdings.setMinimumSize(QSize(124, 28))
        self.btn_clear_holdings.setMaximumSize(QSize(124, 28))
        self.btn_clear_holdings.setProperty(u"destructive", True)

        self.watchlistToolbar.addWidget(self.btn_clear_holdings, 0, Qt.AlignmentFlag.AlignRight)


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
        self.dataHeaderLayout = QHBoxLayout()
        self.dataHeaderLayout.setObjectName(u"dataHeaderLayout")
        self.data_title = QLabel(self.data_content)
        self.data_title.setObjectName(u"data_title")
        self.data_title.setMinimumSize(QSize(0, 30))
        self.data_title.setMaximumSize(QSize(16777215, 30))

        self.dataHeaderLayout.addWidget(self.data_title)

        self.dataHeaderSpacer = QSpacerItem(0, 0, QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Minimum)

        self.dataHeaderLayout.addItem(self.dataHeaderSpacer)

        self.btn_reset_data = QPushButton(self.data_content)
        self.btn_reset_data.setObjectName(u"btn_reset_data")
        self.btn_reset_data.setAutoDefault(False)
        self.btn_reset_data.setFlat(True)
        self.btn_reset_data.setMinimumSize(QSize(124, 28))
        self.btn_reset_data.setMaximumSize(QSize(124, 28))
        self.btn_reset_data.setProperty(u"destructive", True)

        self.dataHeaderLayout.addWidget(self.btn_reset_data)


        self.dataContentLayout.addLayout(self.dataHeaderLayout)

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
        self.float_metric_dir_row = QWidget(self.gb_data)
        self.float_metric_dir_row.setObjectName(u"float_metric_dir_row")
        sizePolicy2 = QSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Fixed)
        sizePolicy2.setHorizontalStretch(0)
        sizePolicy2.setVerticalStretch(0)
        sizePolicy2.setHeightForWidth(self.float_metric_dir_row.sizePolicy().hasHeightForWidth())
        self.float_metric_dir_row.setSizePolicy(sizePolicy2)
        self.float_metric_dir_row_layout = QGridLayout(self.float_metric_dir_row)
        self.float_metric_dir_row_layout.setSpacing(5)
        self.float_metric_dir_row_layout.setObjectName(u"float_metric_dir_row_layout")
        self.float_metric_dir_row_layout.setHorizontalSpacing(12)
        self.float_metric_dir_row_layout.setContentsMargins(0, 0, 0, 0)
        self.float_metric_dir_row_title = QLabel(self.float_metric_dir_row)
        self.float_metric_dir_row_title.setObjectName(u"float_metric_dir_row_title")
        self.float_metric_dir_row_title.setProperty(u"settingTitle", True)
        self.float_metric_dir_row_title.setMinimumSize(QSize(0, 28))
        self.float_metric_dir_row_title.setMaximumSize(QSize(16777215, 28))

        self.float_metric_dir_row_layout.addWidget(self.float_metric_dir_row_title, 0, 0, 1, 1)

        self.float_metric_dir_options = QWidget(self.float_metric_dir_row)
        self.float_metric_dir_options.setObjectName(u"float_metric_dir_options")
        self.float_metric_dir_options_layout = QHBoxLayout(self.float_metric_dir_options)
        self.float_metric_dir_options_layout.setSpacing(2)
        self.float_metric_dir_options_layout.setObjectName(u"float_metric_dir_options_layout")
        self.float_metric_dir_options_layout.setContentsMargins(0, 0, 0, 0)
        self.rb_metric_col = QRadioButton(self.float_metric_dir_options)
        self.rb_metric_col.setObjectName(u"rb_metric_col")
        self.rb_metric_col.setMinimumSize(QSize(64, 26))
        self.rb_metric_col.setMaximumSize(QSize(16777215, 26))

        self.float_metric_dir_options_layout.addWidget(self.rb_metric_col)

        self.rb_metric_row = QRadioButton(self.float_metric_dir_options)
        self.rb_metric_row.setObjectName(u"rb_metric_row")
        self.rb_metric_row.setMinimumSize(QSize(64, 26))
        self.rb_metric_row.setMaximumSize(QSize(16777215, 26))

        self.float_metric_dir_options_layout.addWidget(self.rb_metric_row)


        self.float_metric_dir_row_layout.addWidget(self.float_metric_dir_options, 0, 1, 1, 1, Qt.AlignmentFlag.AlignRight|Qt.AlignmentFlag.AlignVCenter)


        self.gb_dataLayout.addWidget(self.float_metric_dir_row)

        self.float_metric_pool = MetricPoolWidget(self.gb_data)
        self.float_metric_pool.setObjectName(u"float_metric_pool")

        self.gb_dataLayout.addWidget(self.float_metric_pool)

        self.float_dual_align_row = QWidget(self.gb_data)
        self.float_dual_align_row.setObjectName(u"float_dual_align_row")
        sizePolicy2.setHeightForWidth(self.float_dual_align_row.sizePolicy().hasHeightForWidth())
        self.float_dual_align_row.setSizePolicy(sizePolicy2)
        self.float_dual_align_row_layout = QGridLayout(self.float_dual_align_row)
        self.float_dual_align_row_layout.setSpacing(5)
        self.float_dual_align_row_layout.setObjectName(u"float_dual_align_row_layout")
        self.float_dual_align_row_layout.setHorizontalSpacing(12)
        self.float_dual_align_row_layout.setContentsMargins(0, 0, 0, 0)
        self.float_dual_align_row_title = QLabel(self.float_dual_align_row)
        self.float_dual_align_row_title.setObjectName(u"float_dual_align_row_title")
        self.float_dual_align_row_title.setProperty(u"settingTitle", True)
        self.float_dual_align_row_title.setMinimumSize(QSize(0, 28))
        self.float_dual_align_row_title.setMaximumSize(QSize(16777215, 28))

        self.float_dual_align_row_layout.addWidget(self.float_dual_align_row_title, 0, 0, 1, 1)

        self.float_dual_align_options = QWidget(self.float_dual_align_row)
        self.float_dual_align_options.setObjectName(u"float_dual_align_options")
        self.float_dual_align_options_layout = QHBoxLayout(self.float_dual_align_options)
        self.float_dual_align_options_layout.setSpacing(2)
        self.float_dual_align_options_layout.setObjectName(u"float_dual_align_options_layout")
        self.float_dual_align_options_layout.setContentsMargins(0, 0, 0, 0)
        self.rb_dual_align_left = QRadioButton(self.float_dual_align_options)
        self.rb_dual_align_left.setObjectName(u"rb_dual_align_left")
        self.rb_dual_align_left.setMinimumSize(QSize(56, 26))
        self.rb_dual_align_left.setMaximumSize(QSize(16777215, 26))

        self.float_dual_align_options_layout.addWidget(self.rb_dual_align_left)

        self.rb_dual_align_center = QRadioButton(self.float_dual_align_options)
        self.rb_dual_align_center.setObjectName(u"rb_dual_align_center")
        self.rb_dual_align_center.setMinimumSize(QSize(56, 26))
        self.rb_dual_align_center.setMaximumSize(QSize(16777215, 26))

        self.float_dual_align_options_layout.addWidget(self.rb_dual_align_center)

        self.rb_dual_align_right = QRadioButton(self.float_dual_align_options)
        self.rb_dual_align_right.setObjectName(u"rb_dual_align_right")
        self.rb_dual_align_right.setMinimumSize(QSize(56, 26))
        self.rb_dual_align_right.setMaximumSize(QSize(16777215, 26))

        self.float_dual_align_options_layout.addWidget(self.rb_dual_align_right)


        self.float_dual_align_row_layout.addWidget(self.float_dual_align_options, 0, 1, 1, 1, Qt.AlignmentFlag.AlignRight|Qt.AlignmentFlag.AlignVCenter)


        self.gb_dataLayout.addWidget(self.float_dual_align_row)

        self.cb_head_row = QWidget(self.gb_data)
        self.cb_head_row.setObjectName(u"cb_head_row")
        sizePolicy3 = QSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Maximum)
        sizePolicy3.setHorizontalStretch(0)
        sizePolicy3.setVerticalStretch(0)
        sizePolicy3.setHeightForWidth(self.cb_head_row.sizePolicy().hasHeightForWidth())
        self.cb_head_row.setSizePolicy(sizePolicy3)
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

        self.cb_head_description = QLabel(self.cb_head_row)
        self.cb_head_description.setObjectName(u"cb_head_description")
        self.cb_head_description.setWordWrap(True)
        self.cb_head_description.setProperty(u"settingDescription", True)

        self.cb_head_row_layout.addWidget(self.cb_head_description, 1, 0, 1, 2)


        self.gb_dataLayout.addWidget(self.cb_head_row)


        self.dataContentLayout.addWidget(self.gb_data)

        self.gb_layout = QGroupBox(self.data_content)
        self.gb_layout.setObjectName(u"gb_layout")
        self.gb_layout.setFlat(False)
        sizePolicy3.setHeightForWidth(self.gb_layout.sizePolicy().hasHeightForWidth())
        self.gb_layout.setSizePolicy(sizePolicy3)
        self.gb_layout.setAlignment(Qt.AlignmentFlag.AlignLeft)
        self.gb_layoutLayout = QVBoxLayout(self.gb_layout)
        self.gb_layoutLayout.setSpacing(10)
        self.gb_layoutLayout.setObjectName(u"gb_layoutLayout")
        self.gb_layoutLayout.setContentsMargins(10, 15, 10, 10)
        self.bar_enabled_row = QWidget(self.gb_layout)
        self.bar_enabled_row.setObjectName(u"bar_enabled_row")
        sizePolicy3.setHeightForWidth(self.bar_enabled_row.sizePolicy().hasHeightForWidth())
        self.bar_enabled_row.setSizePolicy(sizePolicy3)
        self.bar_enabled_row_layout = QGridLayout(self.bar_enabled_row)
        self.bar_enabled_row_layout.setSpacing(5)
        self.bar_enabled_row_layout.setObjectName(u"bar_enabled_row_layout")
        self.bar_enabled_row_layout.setHorizontalSpacing(12)
        self.bar_enabled_row_layout.setContentsMargins(0, 0, 0, 0)
        self.bar_enabled_title = QLabel(self.bar_enabled_row)
        self.bar_enabled_title.setObjectName(u"bar_enabled_title")
        self.bar_enabled_title.setMinimumSize(QSize(0, 28))
        self.bar_enabled_title.setMaximumSize(QSize(16777215, 28))
        self.bar_enabled_title.setProperty(u"settingTitle", True)

        self.bar_enabled_row_layout.addWidget(self.bar_enabled_title, 0, 0, 1, 1)

        self.bar_enabled = ToggleSwitch(self.bar_enabled_row)
        self.bar_enabled.setObjectName(u"bar_enabled")
        self.bar_enabled.setMinimumSize(QSize(44, 26))
        self.bar_enabled.setMaximumSize(QSize(44, 26))

        self.bar_enabled_row_layout.addWidget(self.bar_enabled, 0, 1, 1, 1, Qt.AlignmentFlag.AlignRight|Qt.AlignmentFlag.AlignVCenter)


        self.gb_layoutLayout.addWidget(self.bar_enabled_row)

        self.bar_dual_open_row = QWidget(self.gb_layout)
        self.bar_dual_open_row.setObjectName(u"bar_dual_open_row")
        sizePolicy3.setHeightForWidth(self.bar_dual_open_row.sizePolicy().hasHeightForWidth())
        self.bar_dual_open_row.setSizePolicy(sizePolicy3)
        self.bar_dual_open_row_layout = QGridLayout(self.bar_dual_open_row)
        self.bar_dual_open_row_layout.setSpacing(5)
        self.bar_dual_open_row_layout.setObjectName(u"bar_dual_open_row_layout")
        self.bar_dual_open_row_layout.setHorizontalSpacing(12)
        self.bar_dual_open_row_layout.setContentsMargins(0, 0, 0, 0)
        self.bar_dual_open_title = QLabel(self.bar_dual_open_row)
        self.bar_dual_open_title.setObjectName(u"bar_dual_open_title")
        self.bar_dual_open_title.setMinimumSize(QSize(0, 28))
        self.bar_dual_open_title.setMaximumSize(QSize(16777215, 28))
        self.bar_dual_open_title.setProperty(u"settingTitle", True)

        self.bar_dual_open_row_layout.addWidget(self.bar_dual_open_title, 0, 0, 1, 1)

        self.bar_dual_open = ToggleSwitch(self.bar_dual_open_row)
        self.bar_dual_open.setObjectName(u"bar_dual_open")
        self.bar_dual_open.setMinimumSize(QSize(44, 26))
        self.bar_dual_open.setMaximumSize(QSize(44, 26))

        self.bar_dual_open_row_layout.addWidget(self.bar_dual_open, 0, 1, 1, 1, Qt.AlignmentFlag.AlignRight|Qt.AlignmentFlag.AlignVCenter)


        self.gb_layoutLayout.addWidget(self.bar_dual_open_row)

        self.float_layout_subgroup = QWidget(self.gb_layout)
        self.float_layout_subgroup.setObjectName(u"float_layout_subgroup")
        sizePolicy3.setHeightForWidth(self.float_layout_subgroup.sizePolicy().hasHeightForWidth())
        self.float_layout_subgroup.setSizePolicy(sizePolicy3)
        self.floatLayoutSubgroupLayout = QVBoxLayout(self.float_layout_subgroup)
        self.floatLayoutSubgroupLayout.setSpacing(6)
        self.floatLayoutSubgroupLayout.setObjectName(u"floatLayoutSubgroupLayout")
        self.floatLayoutSubgroupLayout.setContentsMargins(0, 0, 0, 0)
        self.float_layout_subgroup_title = QLabel(self.float_layout_subgroup)
        self.float_layout_subgroup_title.setObjectName(u"float_layout_subgroup_title")
        self.float_layout_subgroup_title.setMinimumHeight(20)
        self.float_layout_subgroup_title.setMaximumHeight(20)
        self.float_layout_subgroup_title.setProperty(u"subGroupTitle", True)

        self.floatLayoutSubgroupLayout.addWidget(self.float_layout_subgroup_title)

        self.float_layout_subgroup_card = QFrame(self.float_layout_subgroup)
        self.float_layout_subgroup_card.setObjectName(u"float_layout_subgroup_card")
        self.float_layout_subgroup_card.setFrameShape(QFrame.Shape.NoFrame)
        self.floatLayoutSubgroupCardLayout = QVBoxLayout(self.float_layout_subgroup_card)
        self.floatLayoutSubgroupCardLayout.setSpacing(8)
        self.floatLayoutSubgroupCardLayout.setObjectName(u"floatLayoutSubgroupCardLayout")
        self.floatLayoutSubgroupCardLayout.setContentsMargins(0, 0, 0, 0)
        self.float_layout_row = QWidget(self.float_layout_subgroup_card)
        self.float_layout_row.setObjectName(u"float_layout_row")
        sizePolicy2.setHeightForWidth(self.float_layout_row.sizePolicy().hasHeightForWidth())
        self.float_layout_row.setSizePolicy(sizePolicy2)
        self.float_layout_row_layout = QGridLayout(self.float_layout_row)
        self.float_layout_row_layout.setSpacing(5)
        self.float_layout_row_layout.setObjectName(u"float_layout_row_layout")
        self.float_layout_row_layout.setHorizontalSpacing(12)
        self.float_layout_row_layout.setContentsMargins(0, 0, 0, 0)
        self.float_layout_row_title = QLabel(self.float_layout_row)
        self.float_layout_row_title.setObjectName(u"float_layout_row_title")
        self.float_layout_row_title.setProperty(u"settingTitle", True)
        self.float_layout_row_title.setMinimumSize(QSize(0, 28))
        self.float_layout_row_title.setMaximumSize(QSize(16777215, 28))

        self.float_layout_row_layout.addWidget(self.float_layout_row_title, 0, 0, 1, 1)

        self.float_layout_options = QWidget(self.float_layout_row)
        self.float_layout_options.setObjectName(u"float_layout_options")
        self.float_layout_options_layout = QHBoxLayout(self.float_layout_options)
        self.float_layout_options_layout.setSpacing(2)
        self.float_layout_options_layout.setObjectName(u"float_layout_options_layout")
        self.float_layout_options_layout.setContentsMargins(0, 0, 0, 0)
        self.rb_layout_vertical = QRadioButton(self.float_layout_options)
        self.rb_layout_vertical.setObjectName(u"rb_layout_vertical")
        self.rb_layout_vertical.setMinimumSize(QSize(56, 26))
        self.rb_layout_vertical.setMaximumSize(QSize(16777215, 26))

        self.float_layout_options_layout.addWidget(self.rb_layout_vertical)

        self.rb_layout_horizontal = QRadioButton(self.float_layout_options)
        self.rb_layout_horizontal.setObjectName(u"rb_layout_horizontal")
        self.rb_layout_horizontal.setMinimumSize(QSize(56, 26))
        self.rb_layout_horizontal.setMaximumSize(QSize(16777215, 26))

        self.float_layout_options_layout.addWidget(self.rb_layout_horizontal)

        self.rb_layout_matrix = QRadioButton(self.float_layout_options)
        self.rb_layout_matrix.setObjectName(u"rb_layout_matrix")
        self.rb_layout_matrix.setMinimumSize(QSize(56, 26))
        self.rb_layout_matrix.setMaximumSize(QSize(16777215, 26))

        self.float_layout_options_layout.addWidget(self.rb_layout_matrix)


        self.float_layout_row_layout.addWidget(self.float_layout_options, 0, 1, 1, 1, Qt.AlignmentFlag.AlignRight|Qt.AlignmentFlag.AlignVCenter)


        self.floatLayoutSubgroupCardLayout.addWidget(self.float_layout_row)

        self.float_limit_container = QWidget(self.float_layout_subgroup_card)
        self.float_limit_container.setObjectName(u"float_limit_container")
        sizePolicy3.setHeightForWidth(self.float_limit_container.sizePolicy().hasHeightForWidth())
        self.float_limit_container.setSizePolicy(sizePolicy3)
        self.float_limit_container_layout = QVBoxLayout(self.float_limit_container)
        self.float_limit_container_layout.setSpacing(8)
        self.float_limit_container_layout.setObjectName(u"float_limit_container_layout")
        self.float_limit_container_layout.setContentsMargins(0, 0, 0, 0)
        self.cb_float_limit_enabled_row = QWidget(self.float_limit_container)
        self.cb_float_limit_enabled_row.setObjectName(u"cb_float_limit_enabled_row")
        sizePolicy3.setHeightForWidth(self.cb_float_limit_enabled_row.sizePolicy().hasHeightForWidth())
        self.cb_float_limit_enabled_row.setSizePolicy(sizePolicy3)
        self.cb_float_limit_enabled_row_layout = QGridLayout(self.cb_float_limit_enabled_row)
        self.cb_float_limit_enabled_row_layout.setSpacing(5)
        self.cb_float_limit_enabled_row_layout.setObjectName(u"cb_float_limit_enabled_row_layout")
        self.cb_float_limit_enabled_row_layout.setHorizontalSpacing(12)
        self.cb_float_limit_enabled_row_layout.setContentsMargins(0, 0, 0, 0)
        self.cb_float_limit_enabled_title = QLabel(self.cb_float_limit_enabled_row)
        self.cb_float_limit_enabled_title.setObjectName(u"cb_float_limit_enabled_title")
        self.cb_float_limit_enabled_title.setMinimumSize(QSize(0, 28))
        self.cb_float_limit_enabled_title.setMaximumSize(QSize(16777215, 28))
        self.cb_float_limit_enabled_title.setProperty(u"settingTitle", True)

        self.cb_float_limit_enabled_row_layout.addWidget(self.cb_float_limit_enabled_title, 0, 0, 1, 1)

        self.float_limit_controls = QWidget(self.cb_float_limit_enabled_row)
        self.float_limit_controls.setObjectName(u"float_limit_controls")
        self.float_limit_controls_layout = QHBoxLayout(self.float_limit_controls)
        self.float_limit_controls_layout.setSpacing(10)
        self.float_limit_controls_layout.setObjectName(u"float_limit_controls_layout")
        self.float_limit_controls_layout.setContentsMargins(0, 0, 0, 0)
        self.cb_float_limit_enabled = ToggleSwitch(self.float_limit_controls)
        self.cb_float_limit_enabled.setObjectName(u"cb_float_limit_enabled")
        self.cb_float_limit_enabled.setMinimumSize(QSize(44, 26))
        self.cb_float_limit_enabled.setMaximumSize(QSize(44, 26))

        self.float_limit_controls_layout.addWidget(self.cb_float_limit_enabled, 0, Qt.AlignmentFlag.AlignVCenter)

        self.sb_float_max_items = QSpinBox(self.float_limit_controls)
        self.sb_float_max_items.setObjectName(u"sb_float_max_items")
        self.sb_float_max_items.setMinimum(1)
        self.sb_float_max_items.setMaximum(20)
        self.sb_float_max_items.setValue(3)
        self.sb_float_max_items.setMinimumSize(QSize(100, 28))
        self.sb_float_max_items.setMaximumSize(QSize(100, 28))

        self.float_limit_controls_layout.addWidget(self.sb_float_max_items, 0, Qt.AlignmentFlag.AlignVCenter)


        self.cb_float_limit_enabled_row_layout.addWidget(self.float_limit_controls, 0, 1, 1, 1, Qt.AlignmentFlag.AlignRight|Qt.AlignmentFlag.AlignVCenter)


        self.float_limit_container_layout.addWidget(self.cb_float_limit_enabled_row)


        self.floatLayoutSubgroupCardLayout.addWidget(self.float_limit_container)

        self.float_matrix_container = QWidget(self.float_layout_subgroup_card)
        self.float_matrix_container.setObjectName(u"float_matrix_container")
        sizePolicy3.setHeightForWidth(self.float_matrix_container.sizePolicy().hasHeightForWidth())
        self.float_matrix_container.setSizePolicy(sizePolicy3)
        self.float_matrix_container_layout = QVBoxLayout(self.float_matrix_container)
        self.float_matrix_container_layout.setSpacing(8)
        self.float_matrix_container_layout.setObjectName(u"float_matrix_container_layout")
        self.float_matrix_container_layout.setContentsMargins(0, 0, 0, 0)
        self.matrix_dims_row = QWidget(self.float_matrix_container)
        self.matrix_dims_row.setObjectName(u"matrix_dims_row")
        sizePolicy3.setHeightForWidth(self.matrix_dims_row.sizePolicy().hasHeightForWidth())
        self.matrix_dims_row.setSizePolicy(sizePolicy3)
        self.matrix_dims_grid = QGridLayout(self.matrix_dims_row)
        self.matrix_dims_grid.setSpacing(5)
        self.matrix_dims_grid.setObjectName(u"matrix_dims_grid")
        self.matrix_dims_grid.setHorizontalSpacing(12)
        self.matrix_dims_grid.setContentsMargins(0, 0, 0, 0)
        self.matrix_dims_label = QLabel(self.matrix_dims_row)
        self.matrix_dims_label.setObjectName(u"matrix_dims_label")
        self.matrix_dims_label.setMinimumSize(QSize(0, 28))
        self.matrix_dims_label.setMaximumSize(QSize(16777215, 28))
        self.matrix_dims_label.setProperty(u"settingTitle", True)

        self.matrix_dims_grid.addWidget(self.matrix_dims_label, 0, 0, 1, 1)

        self.float_matrix_dims_controls = QWidget(self.matrix_dims_row)
        self.float_matrix_dims_controls.setObjectName(u"float_matrix_dims_controls")
        self.float_matrix_dims_controls_layout = QHBoxLayout(self.float_matrix_dims_controls)
        self.float_matrix_dims_controls_layout.setSpacing(6)
        self.float_matrix_dims_controls_layout.setObjectName(u"float_matrix_dims_controls_layout")
        self.float_matrix_dims_controls_layout.setContentsMargins(0, 0, 0, 0)
        self.sb_float_matrix_rows = QSpinBox(self.float_matrix_dims_controls)
        self.sb_float_matrix_rows.setObjectName(u"sb_float_matrix_rows")
        self.sb_float_matrix_rows.setMinimum(2)
        self.sb_float_matrix_rows.setMaximum(10)
        self.sb_float_matrix_rows.setValue(3)
        self.sb_float_matrix_rows.setMinimumSize(QSize(74, 28))
        self.sb_float_matrix_rows.setMaximumSize(QSize(74, 28))

        self.float_matrix_dims_controls_layout.addWidget(self.sb_float_matrix_rows)

        self.matrix_dims_x_label = QLabel(self.float_matrix_dims_controls)
        self.matrix_dims_x_label.setObjectName(u"matrix_dims_x_label")
        self.matrix_dims_x_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.matrix_dims_x_label.setMinimumHeight(28)
        self.matrix_dims_x_label.setMaximumHeight(28)

        self.float_matrix_dims_controls_layout.addWidget(self.matrix_dims_x_label)

        self.sb_float_matrix_cols = QSpinBox(self.float_matrix_dims_controls)
        self.sb_float_matrix_cols.setObjectName(u"sb_float_matrix_cols")
        self.sb_float_matrix_cols.setMinimum(2)
        self.sb_float_matrix_cols.setMaximum(10)
        self.sb_float_matrix_cols.setValue(2)
        self.sb_float_matrix_cols.setMinimumSize(QSize(74, 28))
        self.sb_float_matrix_cols.setMaximumSize(QSize(74, 28))

        self.float_matrix_dims_controls_layout.addWidget(self.sb_float_matrix_cols)


        self.matrix_dims_grid.addWidget(self.float_matrix_dims_controls, 0, 1, 1, 1, Qt.AlignmentFlag.AlignRight|Qt.AlignmentFlag.AlignVCenter)


        self.float_matrix_container_layout.addWidget(self.matrix_dims_row)

        self.float_matrix_order_row = QWidget(self.float_matrix_container)
        self.float_matrix_order_row.setObjectName(u"float_matrix_order_row")
        sizePolicy2.setHeightForWidth(self.float_matrix_order_row.sizePolicy().hasHeightForWidth())
        self.float_matrix_order_row.setSizePolicy(sizePolicy2)
        self.float_matrix_order_row_layout = QGridLayout(self.float_matrix_order_row)
        self.float_matrix_order_row_layout.setSpacing(5)
        self.float_matrix_order_row_layout.setObjectName(u"float_matrix_order_row_layout")
        self.float_matrix_order_row_layout.setHorizontalSpacing(12)
        self.float_matrix_order_row_layout.setContentsMargins(0, 0, 0, 0)
        self.float_matrix_order_row_title = QLabel(self.float_matrix_order_row)
        self.float_matrix_order_row_title.setObjectName(u"float_matrix_order_row_title")
        self.float_matrix_order_row_title.setProperty(u"settingTitle", True)
        self.float_matrix_order_row_title.setMinimumSize(QSize(0, 28))
        self.float_matrix_order_row_title.setMaximumSize(QSize(16777215, 28))

        self.float_matrix_order_row_layout.addWidget(self.float_matrix_order_row_title, 0, 0, 1, 1)

        self.float_matrix_order_options = QWidget(self.float_matrix_order_row)
        self.float_matrix_order_options.setObjectName(u"float_matrix_order_options")
        self.float_matrix_order_options_layout = QHBoxLayout(self.float_matrix_order_options)
        self.float_matrix_order_options_layout.setSpacing(2)
        self.float_matrix_order_options_layout.setObjectName(u"float_matrix_order_options_layout")
        self.float_matrix_order_options_layout.setContentsMargins(0, 0, 0, 0)
        self.rb_matrix_row_major = QRadioButton(self.float_matrix_order_options)
        self.rb_matrix_row_major.setObjectName(u"rb_matrix_row_major")
        self.rb_matrix_row_major.setMinimumSize(QSize(64, 26))
        self.rb_matrix_row_major.setMaximumSize(QSize(16777215, 26))

        self.float_matrix_order_options_layout.addWidget(self.rb_matrix_row_major)

        self.rb_matrix_col_major = QRadioButton(self.float_matrix_order_options)
        self.rb_matrix_col_major.setObjectName(u"rb_matrix_col_major")
        self.rb_matrix_col_major.setMinimumSize(QSize(64, 26))
        self.rb_matrix_col_major.setMaximumSize(QSize(16777215, 26))

        self.float_matrix_order_options_layout.addWidget(self.rb_matrix_col_major)


        self.float_matrix_order_row_layout.addWidget(self.float_matrix_order_options, 0, 1, 1, 1, Qt.AlignmentFlag.AlignRight|Qt.AlignmentFlag.AlignVCenter)


        self.float_matrix_container_layout.addWidget(self.float_matrix_order_row)


        self.floatLayoutSubgroupCardLayout.addWidget(self.float_matrix_container)


        self.floatLayoutSubgroupLayout.addWidget(self.float_layout_subgroup_card)


        self.gb_layoutLayout.addWidget(self.float_layout_subgroup)

        self.taskbar_layout_subgroup = QWidget(self.gb_layout)
        self.taskbar_layout_subgroup.setObjectName(u"taskbar_layout_subgroup")
        sizePolicy3.setHeightForWidth(self.taskbar_layout_subgroup.sizePolicy().hasHeightForWidth())
        self.taskbar_layout_subgroup.setSizePolicy(sizePolicy3)
        self.taskbarLayoutSubgroupLayout = QVBoxLayout(self.taskbar_layout_subgroup)
        self.taskbarLayoutSubgroupLayout.setSpacing(6)
        self.taskbarLayoutSubgroupLayout.setObjectName(u"taskbarLayoutSubgroupLayout")
        self.taskbarLayoutSubgroupLayout.setContentsMargins(0, 0, 0, 0)
        self.taskbar_layout_subgroup_title = QLabel(self.taskbar_layout_subgroup)
        self.taskbar_layout_subgroup_title.setObjectName(u"taskbar_layout_subgroup_title")
        self.taskbar_layout_subgroup_title.setMinimumHeight(20)
        self.taskbar_layout_subgroup_title.setMaximumHeight(20)
        self.taskbar_layout_subgroup_title.setProperty(u"subGroupTitle", True)

        self.taskbarLayoutSubgroupLayout.addWidget(self.taskbar_layout_subgroup_title)

        self.taskbar_layout_subgroup_card = QFrame(self.taskbar_layout_subgroup)
        self.taskbar_layout_subgroup_card.setObjectName(u"taskbar_layout_subgroup_card")
        self.taskbar_layout_subgroup_card.setFrameShape(QFrame.Shape.NoFrame)
        self.taskbarLayoutSubgroupCardLayout = QVBoxLayout(self.taskbar_layout_subgroup_card)
        self.taskbarLayoutSubgroupCardLayout.setSpacing(8)
        self.taskbarLayoutSubgroupCardLayout.setObjectName(u"taskbarLayoutSubgroupCardLayout")
        self.taskbarLayoutSubgroupCardLayout.setContentsMargins(0, 0, 0, 0)
        self.taskbar_layout_row = QWidget(self.taskbar_layout_subgroup_card)
        self.taskbar_layout_row.setObjectName(u"taskbar_layout_row")
        sizePolicy2.setHeightForWidth(self.taskbar_layout_row.sizePolicy().hasHeightForWidth())
        self.taskbar_layout_row.setSizePolicy(sizePolicy2)
        self.taskbar_layout_row_layout = QGridLayout(self.taskbar_layout_row)
        self.taskbar_layout_row_layout.setSpacing(5)
        self.taskbar_layout_row_layout.setObjectName(u"taskbar_layout_row_layout")
        self.taskbar_layout_row_layout.setHorizontalSpacing(12)
        self.taskbar_layout_row_layout.setContentsMargins(0, 0, 0, 0)
        self.taskbar_layout_row_title = QLabel(self.taskbar_layout_row)
        self.taskbar_layout_row_title.setObjectName(u"taskbar_layout_row_title")
        self.taskbar_layout_row_title.setProperty(u"settingTitle", True)
        self.taskbar_layout_row_title.setMinimumSize(QSize(0, 28))
        self.taskbar_layout_row_title.setMaximumSize(QSize(16777215, 28))

        self.taskbar_layout_row_layout.addWidget(self.taskbar_layout_row_title, 0, 0, 1, 1)

        self.taskbar_layout_options = QWidget(self.taskbar_layout_row)
        self.taskbar_layout_options.setObjectName(u"taskbar_layout_options")
        self.taskbar_layout_options_layout = QHBoxLayout(self.taskbar_layout_options)
        self.taskbar_layout_options_layout.setSpacing(2)
        self.taskbar_layout_options_layout.setObjectName(u"taskbar_layout_options_layout")
        self.taskbar_layout_options_layout.setContentsMargins(0, 0, 0, 0)
        self.rb_taskbar_layout_vertical = QRadioButton(self.taskbar_layout_options)
        self.rb_taskbar_layout_vertical.setObjectName(u"rb_taskbar_layout_vertical")
        self.rb_taskbar_layout_vertical.setMinimumSize(QSize(56, 26))
        self.rb_taskbar_layout_vertical.setMaximumSize(QSize(16777215, 26))

        self.taskbar_layout_options_layout.addWidget(self.rb_taskbar_layout_vertical)

        self.rb_taskbar_layout_horizontal = QRadioButton(self.taskbar_layout_options)
        self.rb_taskbar_layout_horizontal.setObjectName(u"rb_taskbar_layout_horizontal")
        self.rb_taskbar_layout_horizontal.setMinimumSize(QSize(56, 26))
        self.rb_taskbar_layout_horizontal.setMaximumSize(QSize(16777215, 26))

        self.taskbar_layout_options_layout.addWidget(self.rb_taskbar_layout_horizontal)

        self.rb_taskbar_layout_matrix = QRadioButton(self.taskbar_layout_options)
        self.rb_taskbar_layout_matrix.setObjectName(u"rb_taskbar_layout_matrix")
        self.rb_taskbar_layout_matrix.setMinimumSize(QSize(56, 26))
        self.rb_taskbar_layout_matrix.setMaximumSize(QSize(16777215, 26))

        self.taskbar_layout_options_layout.addWidget(self.rb_taskbar_layout_matrix)


        self.taskbar_layout_row_layout.addWidget(self.taskbar_layout_options, 0, 1, 1, 1, Qt.AlignmentFlag.AlignRight|Qt.AlignmentFlag.AlignVCenter)


        self.taskbarLayoutSubgroupCardLayout.addWidget(self.taskbar_layout_row)

        self.taskbar_rows_row = QWidget(self.taskbar_layout_subgroup_card)
        self.taskbar_rows_row.setObjectName(u"taskbar_rows_row")
        sizePolicy2.setHeightForWidth(self.taskbar_rows_row.sizePolicy().hasHeightForWidth())
        self.taskbar_rows_row.setSizePolicy(sizePolicy2)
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


        self.taskbarLayoutSubgroupCardLayout.addWidget(self.taskbar_rows_row)

        self.taskbar_max_items_row = QWidget(self.taskbar_layout_subgroup_card)
        self.taskbar_max_items_row.setObjectName(u"taskbar_max_items_row")
        sizePolicy2.setHeightForWidth(self.taskbar_max_items_row.sizePolicy().hasHeightForWidth())
        self.taskbar_max_items_row.setSizePolicy(sizePolicy2)
        self.taskbar_max_items_row_layout = QGridLayout(self.taskbar_max_items_row)
        self.taskbar_max_items_row_layout.setSpacing(5)
        self.taskbar_max_items_row_layout.setObjectName(u"taskbar_max_items_row_layout")
        self.taskbar_max_items_row_layout.setHorizontalSpacing(12)
        self.taskbar_max_items_row_layout.setContentsMargins(0, 0, 0, 0)
        self.taskbar_max_items_title = QLabel(self.taskbar_max_items_row)
        self.taskbar_max_items_title.setObjectName(u"taskbar_max_items_title")
        self.taskbar_max_items_title.setMinimumSize(QSize(0, 28))
        self.taskbar_max_items_title.setMaximumSize(QSize(16777215, 28))
        self.taskbar_max_items_title.setProperty(u"settingTitle", True)

        self.taskbar_max_items_row_layout.addWidget(self.taskbar_max_items_title, 0, 0, 1, 1)

        self.sb_taskbar_max_items = QSpinBox(self.taskbar_max_items_row)
        self.sb_taskbar_max_items.setObjectName(u"sb_taskbar_max_items")
        self.sb_taskbar_max_items.setMinimum(1)
        self.sb_taskbar_max_items.setMaximum(20)
        self.sb_taskbar_max_items.setValue(3)
        self.sb_taskbar_max_items.setMinimumSize(QSize(100, 28))
        self.sb_taskbar_max_items.setMaximumSize(QSize(100, 28))

        self.taskbar_max_items_row_layout.addWidget(self.sb_taskbar_max_items, 0, 1, 1, 1, Qt.AlignmentFlag.AlignRight|Qt.AlignmentFlag.AlignVCenter)


        self.taskbarLayoutSubgroupCardLayout.addWidget(self.taskbar_max_items_row)

        self.taskbar_matrix_container = QWidget(self.taskbar_layout_subgroup_card)
        self.taskbar_matrix_container.setObjectName(u"taskbar_matrix_container")
        sizePolicy3.setHeightForWidth(self.taskbar_matrix_container.sizePolicy().hasHeightForWidth())
        self.taskbar_matrix_container.setSizePolicy(sizePolicy3)
        self.taskbar_matrix_container_layout = QVBoxLayout(self.taskbar_matrix_container)
        self.taskbar_matrix_container_layout.setSpacing(8)
        self.taskbar_matrix_container_layout.setObjectName(u"taskbar_matrix_container_layout")
        self.taskbar_matrix_container_layout.setContentsMargins(0, 0, 0, 0)
        self.taskbar_matrix_dims_row = QWidget(self.taskbar_matrix_container)
        self.taskbar_matrix_dims_row.setObjectName(u"taskbar_matrix_dims_row")
        sizePolicy3.setHeightForWidth(self.taskbar_matrix_dims_row.sizePolicy().hasHeightForWidth())
        self.taskbar_matrix_dims_row.setSizePolicy(sizePolicy3)
        self.taskbar_matrix_dims_grid = QGridLayout(self.taskbar_matrix_dims_row)
        self.taskbar_matrix_dims_grid.setSpacing(5)
        self.taskbar_matrix_dims_grid.setObjectName(u"taskbar_matrix_dims_grid")
        self.taskbar_matrix_dims_grid.setHorizontalSpacing(12)
        self.taskbar_matrix_dims_grid.setContentsMargins(0, 0, 0, 0)
        self.taskbar_matrix_dims_label = QLabel(self.taskbar_matrix_dims_row)
        self.taskbar_matrix_dims_label.setObjectName(u"taskbar_matrix_dims_label")
        self.taskbar_matrix_dims_label.setMinimumSize(QSize(0, 28))
        self.taskbar_matrix_dims_label.setMaximumSize(QSize(16777215, 28))
        self.taskbar_matrix_dims_label.setProperty(u"settingTitle", True)

        self.taskbar_matrix_dims_grid.addWidget(self.taskbar_matrix_dims_label, 0, 0, 1, 1)

        self.taskbar_matrix_dims_controls = QWidget(self.taskbar_matrix_dims_row)
        self.taskbar_matrix_dims_controls.setObjectName(u"taskbar_matrix_dims_controls")
        self.taskbar_matrix_dims_controls_layout = QHBoxLayout(self.taskbar_matrix_dims_controls)
        self.taskbar_matrix_dims_controls_layout.setSpacing(6)
        self.taskbar_matrix_dims_controls_layout.setObjectName(u"taskbar_matrix_dims_controls_layout")
        self.taskbar_matrix_dims_controls_layout.setContentsMargins(0, 0, 0, 0)
        self.sb_taskbar_matrix_rows = QSpinBox(self.taskbar_matrix_dims_controls)
        self.sb_taskbar_matrix_rows.setObjectName(u"sb_taskbar_matrix_rows")
        self.sb_taskbar_matrix_rows.setMinimum(2)
        self.sb_taskbar_matrix_rows.setMaximum(4)
        self.sb_taskbar_matrix_rows.setValue(2)
        self.sb_taskbar_matrix_rows.setMinimumSize(QSize(74, 28))
        self.sb_taskbar_matrix_rows.setMaximumSize(QSize(74, 28))

        self.taskbar_matrix_dims_controls_layout.addWidget(self.sb_taskbar_matrix_rows)

        self.taskbar_matrix_dims_x_label = QLabel(self.taskbar_matrix_dims_controls)
        self.taskbar_matrix_dims_x_label.setObjectName(u"taskbar_matrix_dims_x_label")
        self.taskbar_matrix_dims_x_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.taskbar_matrix_dims_x_label.setMinimumHeight(28)
        self.taskbar_matrix_dims_x_label.setMaximumHeight(28)

        self.taskbar_matrix_dims_controls_layout.addWidget(self.taskbar_matrix_dims_x_label)

        self.sb_taskbar_matrix_cols = QSpinBox(self.taskbar_matrix_dims_controls)
        self.sb_taskbar_matrix_cols.setObjectName(u"sb_taskbar_matrix_cols")
        self.sb_taskbar_matrix_cols.setMinimum(2)
        self.sb_taskbar_matrix_cols.setMaximum(10)
        self.sb_taskbar_matrix_cols.setValue(2)
        self.sb_taskbar_matrix_cols.setMinimumSize(QSize(74, 28))
        self.sb_taskbar_matrix_cols.setMaximumSize(QSize(74, 28))

        self.taskbar_matrix_dims_controls_layout.addWidget(self.sb_taskbar_matrix_cols)


        self.taskbar_matrix_dims_grid.addWidget(self.taskbar_matrix_dims_controls, 0, 1, 1, 1, Qt.AlignmentFlag.AlignRight|Qt.AlignmentFlag.AlignVCenter)


        self.taskbar_matrix_container_layout.addWidget(self.taskbar_matrix_dims_row)

        self.taskbar_matrix_order_row = QWidget(self.taskbar_matrix_container)
        self.taskbar_matrix_order_row.setObjectName(u"taskbar_matrix_order_row")
        sizePolicy2.setHeightForWidth(self.taskbar_matrix_order_row.sizePolicy().hasHeightForWidth())
        self.taskbar_matrix_order_row.setSizePolicy(sizePolicy2)
        self.taskbar_matrix_order_row_layout = QGridLayout(self.taskbar_matrix_order_row)
        self.taskbar_matrix_order_row_layout.setSpacing(5)
        self.taskbar_matrix_order_row_layout.setObjectName(u"taskbar_matrix_order_row_layout")
        self.taskbar_matrix_order_row_layout.setHorizontalSpacing(12)
        self.taskbar_matrix_order_row_layout.setContentsMargins(0, 0, 0, 0)
        self.taskbar_matrix_order_row_title = QLabel(self.taskbar_matrix_order_row)
        self.taskbar_matrix_order_row_title.setObjectName(u"taskbar_matrix_order_row_title")
        self.taskbar_matrix_order_row_title.setProperty(u"settingTitle", True)
        self.taskbar_matrix_order_row_title.setMinimumSize(QSize(0, 28))
        self.taskbar_matrix_order_row_title.setMaximumSize(QSize(16777215, 28))

        self.taskbar_matrix_order_row_layout.addWidget(self.taskbar_matrix_order_row_title, 0, 0, 1, 1)

        self.taskbar_matrix_order_options = QWidget(self.taskbar_matrix_order_row)
        self.taskbar_matrix_order_options.setObjectName(u"taskbar_matrix_order_options")
        self.taskbar_matrix_order_options_layout = QHBoxLayout(self.taskbar_matrix_order_options)
        self.taskbar_matrix_order_options_layout.setSpacing(2)
        self.taskbar_matrix_order_options_layout.setObjectName(u"taskbar_matrix_order_options_layout")
        self.taskbar_matrix_order_options_layout.setContentsMargins(0, 0, 0, 0)
        self.rb_taskbar_matrix_row_major = QRadioButton(self.taskbar_matrix_order_options)
        self.rb_taskbar_matrix_row_major.setObjectName(u"rb_taskbar_matrix_row_major")
        self.rb_taskbar_matrix_row_major.setMinimumSize(QSize(64, 26))
        self.rb_taskbar_matrix_row_major.setMaximumSize(QSize(16777215, 26))

        self.taskbar_matrix_order_options_layout.addWidget(self.rb_taskbar_matrix_row_major)

        self.rb_taskbar_matrix_col_major = QRadioButton(self.taskbar_matrix_order_options)
        self.rb_taskbar_matrix_col_major.setObjectName(u"rb_taskbar_matrix_col_major")
        self.rb_taskbar_matrix_col_major.setMinimumSize(QSize(64, 26))
        self.rb_taskbar_matrix_col_major.setMaximumSize(QSize(16777215, 26))

        self.taskbar_matrix_order_options_layout.addWidget(self.rb_taskbar_matrix_col_major)


        self.taskbar_matrix_order_row_layout.addWidget(self.taskbar_matrix_order_options, 0, 1, 1, 1, Qt.AlignmentFlag.AlignRight|Qt.AlignmentFlag.AlignVCenter)


        self.taskbar_matrix_container_layout.addWidget(self.taskbar_matrix_order_row)


        self.taskbarLayoutSubgroupCardLayout.addWidget(self.taskbar_matrix_container)


        self.taskbarLayoutSubgroupLayout.addWidget(self.taskbar_layout_subgroup_card)


        self.gb_layoutLayout.addWidget(self.taskbar_layout_subgroup)

        self.menubar_max_items_row = QWidget(self.gb_layout)
        self.menubar_max_items_row.setObjectName(u"menubar_max_items_row")
        sizePolicy2.setHeightForWidth(self.menubar_max_items_row.sizePolicy().hasHeightForWidth())
        self.menubar_max_items_row.setSizePolicy(sizePolicy2)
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


        self.gb_layoutLayout.addWidget(self.menubar_max_items_row)

        self.cb_grid_row = QWidget(self.gb_layout)
        self.cb_grid_row.setObjectName(u"cb_grid_row")
        sizePolicy3.setHeightForWidth(self.cb_grid_row.sizePolicy().hasHeightForWidth())
        self.cb_grid_row.setSizePolicy(sizePolicy3)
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


        self.gb_layoutLayout.addWidget(self.cb_grid_row)

        self.float_paging_settings = QWidget(self.gb_layout)
        self.float_paging_settings.setObjectName(u"float_paging_settings")
        sizePolicy2.setHeightForWidth(self.float_paging_settings.sizePolicy().hasHeightForWidth())
        self.float_paging_settings.setSizePolicy(sizePolicy2)
        self.float_paging_settings_layout = QGridLayout(self.float_paging_settings)
        self.float_paging_settings_layout.setSpacing(5)
        self.float_paging_settings_layout.setObjectName(u"float_paging_settings_layout")
        self.float_paging_settings_layout.setHorizontalSpacing(12)
        self.float_paging_settings_layout.setContentsMargins(0, 0, 0, 0)
        self.float_paging_mode_label = QLabel(self.float_paging_settings)
        self.float_paging_mode_label.setObjectName(u"float_paging_mode_label")
        self.float_paging_mode_label.setMinimumSize(QSize(0, 28))
        self.float_paging_mode_label.setMaximumSize(QSize(16777215, 28))
        self.float_paging_mode_label.setProperty(u"settingTitle", True)

        self.float_paging_settings_layout.addWidget(self.float_paging_mode_label, 0, 0, 1, 1)

        self.float_page_mode_options = QWidget(self.float_paging_settings)
        self.float_page_mode_options.setObjectName(u"float_page_mode_options")
        self.float_page_mode_options_layout = QHBoxLayout(self.float_page_mode_options)
        self.float_page_mode_options_layout.setSpacing(2)
        self.float_page_mode_options_layout.setObjectName(u"float_page_mode_options_layout")
        self.float_page_mode_options_layout.setContentsMargins(0, 0, 0, 0)
        self.rb_float_page_first = QRadioButton(self.float_page_mode_options)
        self.rb_float_page_first.setObjectName(u"rb_float_page_first")
        self.rb_float_page_first.setMinimumSize(QSize(60, 26))
        self.rb_float_page_first.setMaximumSize(QSize(16777215, 26))

        self.float_page_mode_options_layout.addWidget(self.rb_float_page_first)

        self.rb_float_page_manual = QRadioButton(self.float_page_mode_options)
        self.rb_float_page_manual.setObjectName(u"rb_float_page_manual")
        self.rb_float_page_manual.setMinimumSize(QSize(60, 26))
        self.rb_float_page_manual.setMaximumSize(QSize(16777215, 26))

        self.float_page_mode_options_layout.addWidget(self.rb_float_page_manual)

        self.rb_float_page_auto = QRadioButton(self.float_page_mode_options)
        self.rb_float_page_auto.setObjectName(u"rb_float_page_auto")
        self.rb_float_page_auto.setMinimumSize(QSize(60, 26))
        self.rb_float_page_auto.setMaximumSize(QSize(16777215, 26))

        self.float_page_mode_options_layout.addWidget(self.rb_float_page_auto)


        self.float_paging_settings_layout.addWidget(self.float_page_mode_options, 0, 1, 1, 1, Qt.AlignmentFlag.AlignRight|Qt.AlignmentFlag.AlignVCenter)


        self.gb_layoutLayout.addWidget(self.float_paging_settings)

        self.menubar_paging_settings = QWidget(self.gb_layout)
        self.menubar_paging_settings.setObjectName(u"menubar_paging_settings")
        sizePolicy2.setHeightForWidth(self.menubar_paging_settings.sizePolicy().hasHeightForWidth())
        self.menubar_paging_settings.setSizePolicy(sizePolicy2)
        self.menubar_paging_settings_layout = QGridLayout(self.menubar_paging_settings)
        self.menubar_paging_settings_layout.setSpacing(5)
        self.menubar_paging_settings_layout.setObjectName(u"menubar_paging_settings_layout")
        self.menubar_paging_settings_layout.setHorizontalSpacing(12)
        self.menubar_paging_settings_layout.setContentsMargins(0, 0, 0, 0)
        self.menubar_paging_mode_label = QLabel(self.menubar_paging_settings)
        self.menubar_paging_mode_label.setObjectName(u"menubar_paging_mode_label")
        self.menubar_paging_mode_label.setMinimumSize(QSize(0, 28))
        self.menubar_paging_mode_label.setMaximumSize(QSize(16777215, 28))
        self.menubar_paging_mode_label.setProperty(u"settingTitle", True)

        self.menubar_paging_settings_layout.addWidget(self.menubar_paging_mode_label, 0, 0, 1, 1)

        self.menubar_page_mode_options = QWidget(self.menubar_paging_settings)
        self.menubar_page_mode_options.setObjectName(u"menubar_page_mode_options")
        self.menubar_page_mode_options_layout = QHBoxLayout(self.menubar_page_mode_options)
        self.menubar_page_mode_options_layout.setSpacing(2)
        self.menubar_page_mode_options_layout.setObjectName(u"menubar_page_mode_options_layout")
        self.menubar_page_mode_options_layout.setContentsMargins(0, 0, 0, 0)
        self.rb_menubar_page_first = QRadioButton(self.menubar_page_mode_options)
        self.rb_menubar_page_first.setObjectName(u"rb_menubar_page_first")
        self.rb_menubar_page_first.setMinimumSize(QSize(60, 26))
        self.rb_menubar_page_first.setMaximumSize(QSize(16777215, 26))

        self.menubar_page_mode_options_layout.addWidget(self.rb_menubar_page_first)

        self.rb_menubar_page_manual = QRadioButton(self.menubar_page_mode_options)
        self.rb_menubar_page_manual.setObjectName(u"rb_menubar_page_manual")
        self.rb_menubar_page_manual.setMinimumSize(QSize(60, 26))
        self.rb_menubar_page_manual.setMaximumSize(QSize(16777215, 26))

        self.menubar_page_mode_options_layout.addWidget(self.rb_menubar_page_manual)

        self.rb_menubar_page_auto = QRadioButton(self.menubar_page_mode_options)
        self.rb_menubar_page_auto.setObjectName(u"rb_menubar_page_auto")
        self.rb_menubar_page_auto.setMinimumSize(QSize(60, 26))
        self.rb_menubar_page_auto.setMaximumSize(QSize(16777215, 26))

        self.menubar_page_mode_options_layout.addWidget(self.rb_menubar_page_auto)


        self.menubar_paging_settings_layout.addWidget(self.menubar_page_mode_options, 0, 1, 1, 1, Qt.AlignmentFlag.AlignRight|Qt.AlignmentFlag.AlignVCenter)


        self.gb_layoutLayout.addWidget(self.menubar_paging_settings)

        self.taskbar_paging_settings = QWidget(self.gb_layout)
        self.taskbar_paging_settings.setObjectName(u"taskbar_paging_settings")
        sizePolicy2.setHeightForWidth(self.taskbar_paging_settings.sizePolicy().hasHeightForWidth())
        self.taskbar_paging_settings.setSizePolicy(sizePolicy2)
        self.taskbar_paging_settings_layout = QGridLayout(self.taskbar_paging_settings)
        self.taskbar_paging_settings_layout.setSpacing(5)
        self.taskbar_paging_settings_layout.setObjectName(u"taskbar_paging_settings_layout")
        self.taskbar_paging_settings_layout.setHorizontalSpacing(12)
        self.taskbar_paging_settings_layout.setContentsMargins(0, 0, 0, 0)
        self.taskbar_paging_mode_label = QLabel(self.taskbar_paging_settings)
        self.taskbar_paging_mode_label.setObjectName(u"taskbar_paging_mode_label")
        self.taskbar_paging_mode_label.setMinimumSize(QSize(0, 28))
        self.taskbar_paging_mode_label.setMaximumSize(QSize(16777215, 28))
        self.taskbar_paging_mode_label.setProperty(u"settingTitle", True)

        self.taskbar_paging_settings_layout.addWidget(self.taskbar_paging_mode_label, 0, 0, 1, 1)

        self.taskbar_page_mode_options = QWidget(self.taskbar_paging_settings)
        self.taskbar_page_mode_options.setObjectName(u"taskbar_page_mode_options")
        self.taskbar_page_mode_options_layout = QHBoxLayout(self.taskbar_page_mode_options)
        self.taskbar_page_mode_options_layout.setSpacing(2)
        self.taskbar_page_mode_options_layout.setObjectName(u"taskbar_page_mode_options_layout")
        self.taskbar_page_mode_options_layout.setContentsMargins(0, 0, 0, 0)
        self.rb_taskbar_page_first = QRadioButton(self.taskbar_page_mode_options)
        self.rb_taskbar_page_first.setObjectName(u"rb_taskbar_page_first")
        self.rb_taskbar_page_first.setMinimumSize(QSize(60, 26))
        self.rb_taskbar_page_first.setMaximumSize(QSize(16777215, 26))

        self.taskbar_page_mode_options_layout.addWidget(self.rb_taskbar_page_first)

        self.rb_taskbar_page_manual = QRadioButton(self.taskbar_page_mode_options)
        self.rb_taskbar_page_manual.setObjectName(u"rb_taskbar_page_manual")
        self.rb_taskbar_page_manual.setMinimumSize(QSize(60, 26))
        self.rb_taskbar_page_manual.setMaximumSize(QSize(16777215, 26))

        self.taskbar_page_mode_options_layout.addWidget(self.rb_taskbar_page_manual)

        self.rb_taskbar_page_auto = QRadioButton(self.taskbar_page_mode_options)
        self.rb_taskbar_page_auto.setObjectName(u"rb_taskbar_page_auto")
        self.rb_taskbar_page_auto.setMinimumSize(QSize(60, 26))
        self.rb_taskbar_page_auto.setMaximumSize(QSize(16777215, 26))

        self.taskbar_page_mode_options_layout.addWidget(self.rb_taskbar_page_auto)


        self.taskbar_paging_settings_layout.addWidget(self.taskbar_page_mode_options, 0, 1, 1, 1, Qt.AlignmentFlag.AlignRight|Qt.AlignmentFlag.AlignVCenter)


        self.gb_layoutLayout.addWidget(self.taskbar_paging_settings)

        self.page_interval_row = QWidget(self.gb_layout)
        self.page_interval_row.setObjectName(u"page_interval_row")
        sizePolicy2.setHeightForWidth(self.page_interval_row.sizePolicy().hasHeightForWidth())
        self.page_interval_row.setSizePolicy(sizePolicy2)
        self.page_interval_row_layout = QGridLayout(self.page_interval_row)
        self.page_interval_row_layout.setSpacing(10)
        self.page_interval_row_layout.setObjectName(u"page_interval_row_layout")
        self.page_interval_row_layout.setContentsMargins(0, 0, 0, 0)
        self.page_interval_label = QLabel(self.page_interval_row)
        self.page_interval_label.setObjectName(u"page_interval_label")
        self.page_interval_label.setMinimumSize(QSize(150, 28))
        self.page_interval_label.setMaximumSize(QSize(150, 28))
        self.page_interval_label.setProperty(u"settingTitle", True)

        self.page_interval_row_layout.addWidget(self.page_interval_label, 0, 0, 1, 1)

        self.slider_page_interval = QSlider(self.page_interval_row)
        self.slider_page_interval.setObjectName(u"slider_page_interval")
        self.slider_page_interval.setOrientation(Qt.Orientation.Horizontal)
        self.slider_page_interval.setMinimum(1)
        self.slider_page_interval.setMaximum(60)
        self.slider_page_interval.setValue(5)
        self.slider_page_interval.setMinimumSize(QSize(0, 28))
        self.slider_page_interval.setMaximumSize(QSize(16777215, 28))
        self.slider_page_interval.setTracking(False)

        self.page_interval_row_layout.addWidget(self.slider_page_interval, 0, 1, 1, 1)

        self.label_page_interval = QLabel(self.page_interval_row)
        self.label_page_interval.setObjectName(u"label_page_interval")
        self.label_page_interval.setMinimumSize(QSize(60, 28))
        self.label_page_interval.setMaximumSize(QSize(60, 28))
        self.label_page_interval.setAlignment(Qt.AlignmentFlag.AlignRight|Qt.AlignmentFlag.AlignVCenter)

        self.page_interval_row_layout.addWidget(self.label_page_interval, 0, 2, 1, 1)


        self.gb_layoutLayout.addWidget(self.page_interval_row)

        self.line_interval_row = QWidget(self.gb_layout)
        self.line_interval_row.setObjectName(u"line_interval_row")
        sizePolicy2.setHeightForWidth(self.line_interval_row.sizePolicy().hasHeightForWidth())
        self.line_interval_row.setSizePolicy(sizePolicy2)
        self.line_interval_row_layout = QGridLayout(self.line_interval_row)
        self.line_interval_row_layout.setSpacing(10)
        self.line_interval_row_layout.setObjectName(u"line_interval_row_layout")
        self.line_interval_row_layout.setContentsMargins(0, 0, 0, 0)
        self.label_line_interval = QLabel(self.line_interval_row)
        self.label_line_interval.setObjectName(u"label_line_interval")
        self.label_line_interval.setMinimumSize(QSize(150, 28))
        self.label_line_interval.setMaximumSize(QSize(150, 28))
        self.label_line_interval.setProperty(u"settingTitle", True)

        self.line_interval_row_layout.addWidget(self.label_line_interval, 0, 0, 1, 1)

        self.slider_line_interval = QSlider(self.line_interval_row)
        self.slider_line_interval.setObjectName(u"slider_line_interval")
        self.slider_line_interval.setOrientation(Qt.Orientation.Horizontal)
        self.slider_line_interval.setMinimum(0)
        self.slider_line_interval.setMaximum(20)
        self.slider_line_interval.setValue(3)
        self.slider_line_interval.setMinimumSize(QSize(0, 28))
        self.slider_line_interval.setMaximumSize(QSize(16777215, 28))
        self.slider_line_interval.setTracking(False)

        self.line_interval_row_layout.addWidget(self.slider_line_interval, 0, 1, 1, 1)

        self.label_current_line_interval = QLabel(self.line_interval_row)
        self.label_current_line_interval.setObjectName(u"label_current_line_interval")
        self.label_current_line_interval.setMinimumSize(QSize(60, 28))
        self.label_current_line_interval.setMaximumSize(QSize(60, 28))
        self.label_current_line_interval.setAlignment(Qt.AlignmentFlag.AlignRight|Qt.AlignmentFlag.AlignVCenter)

        self.line_interval_row_layout.addWidget(self.label_current_line_interval, 0, 2, 1, 1)


        self.gb_layoutLayout.addWidget(self.line_interval_row)

        self.column_spacing_row = QWidget(self.gb_layout)
        self.column_spacing_row.setObjectName(u"column_spacing_row")
        sizePolicy2.setHeightForWidth(self.column_spacing_row.sizePolicy().hasHeightForWidth())
        self.column_spacing_row.setSizePolicy(sizePolicy2)
        self.column_spacing_row_layout = QGridLayout(self.column_spacing_row)
        self.column_spacing_row_layout.setSpacing(10)
        self.column_spacing_row_layout.setObjectName(u"column_spacing_row_layout")
        self.column_spacing_row_layout.setContentsMargins(0, 0, 0, 0)
        self.menubar_item_spacing_title = QLabel(self.column_spacing_row)
        self.menubar_item_spacing_title.setObjectName(u"menubar_item_spacing_title")
        self.menubar_item_spacing_title.setMinimumSize(QSize(150, 28))
        self.menubar_item_spacing_title.setMaximumSize(QSize(150, 28))
        self.menubar_item_spacing_title.setProperty(u"settingTitle", True)

        self.column_spacing_row_layout.addWidget(self.menubar_item_spacing_title, 0, 0, 1, 1)

        self.menubar_item_spacing = QSlider(self.column_spacing_row)
        self.menubar_item_spacing.setObjectName(u"menubar_item_spacing")
        self.menubar_item_spacing.setOrientation(Qt.Orientation.Horizontal)
        self.menubar_item_spacing.setMinimum(0)
        self.menubar_item_spacing.setMaximum(20)
        self.menubar_item_spacing.setValue(4)
        self.menubar_item_spacing.setMinimumSize(QSize(0, 28))
        self.menubar_item_spacing.setMaximumSize(QSize(16777215, 28))
        self.menubar_item_spacing.setTracking(False)

        self.column_spacing_row_layout.addWidget(self.menubar_item_spacing, 0, 1, 1, 1)

        self.menubar_item_spacing_label = QLabel(self.column_spacing_row)
        self.menubar_item_spacing_label.setObjectName(u"menubar_item_spacing_label")
        self.menubar_item_spacing_label.setMinimumSize(QSize(60, 28))
        self.menubar_item_spacing_label.setMaximumSize(QSize(60, 28))
        self.menubar_item_spacing_label.setAlignment(Qt.AlignmentFlag.AlignRight|Qt.AlignmentFlag.AlignVCenter)

        self.column_spacing_row_layout.addWidget(self.menubar_item_spacing_label, 0, 2, 1, 1)


        self.gb_layoutLayout.addWidget(self.column_spacing_row)


        self.dataContentLayout.addWidget(self.gb_layout)

        self.gb_metric_options = QGroupBox(self.data_content)
        self.gb_metric_options.setObjectName(u"gb_metric_options")
        self.gb_metric_options.setFlat(False)
        self.metric_options_layout = QVBoxLayout(self.gb_metric_options)
        self.metric_options_layout.setSpacing(10)
        self.metric_options_layout.setObjectName(u"metric_options_layout")
        self.metric_options_layout.setContentsMargins(10, 15, 10, 10)
        self.cmb_name_length_row = QWidget(self.gb_metric_options)
        self.cmb_name_length_row.setObjectName(u"cmb_name_length_row")
        sizePolicy2.setHeightForWidth(self.cmb_name_length_row.sizePolicy().hasHeightForWidth())
        self.cmb_name_length_row.setSizePolicy(sizePolicy2)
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
        sizePolicy2.setHeightForWidth(self.cb_code_visible_row.sizePolicy().hasHeightForWidth())
        self.cb_code_visible_row.setSizePolicy(sizePolicy2)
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
        sizePolicy2.setHeightForWidth(self.cb_type_visible_row.sizePolicy().hasHeightForWidth())
        self.cb_type_visible_row.setSizePolicy(sizePolicy2)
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
        sizePolicy2.setHeightForWidth(self.cmb_unit_mode_row.sizePolicy().hasHeightForWidth())
        self.cmb_unit_mode_row.setSizePolicy(sizePolicy2)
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
        self.btn_reset_appearance.setMinimumSize(QSize(124, 28))
        self.btn_reset_appearance.setMaximumSize(QSize(124, 28))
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
        sizePolicy2.setHeightForWidth(self.color_mode_row.sizePolicy().hasHeightForWidth())
        self.color_mode_row.setSizePolicy(sizePolicy2)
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
        sizePolicy3.setHeightForWidth(self.cb_accent_follow_system_row.sizePolicy().hasHeightForWidth())
        self.cb_accent_follow_system_row.setSizePolicy(sizePolicy3)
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
        sizePolicy2.setHeightForWidth(self.btn_accent_color_row.sizePolicy().hasHeightForWidth())
        self.btn_accent_color_row.setSizePolicy(sizePolicy2)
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


        self.gb_textLayout.addLayout(self.text_typography_grid)

        self.menubar_font_size_row = QWidget(self.gb_text)
        self.menubar_font_size_row.setObjectName(u"menubar_font_size_row")
        sizePolicy2.setHeightForWidth(self.menubar_font_size_row.sizePolicy().hasHeightForWidth())
        self.menubar_font_size_row.setSizePolicy(sizePolicy2)
        self.menubar_font_size_row_layout = QGridLayout(self.menubar_font_size_row)
        self.menubar_font_size_row_layout.setSpacing(10)
        self.menubar_font_size_row_layout.setObjectName(u"menubar_font_size_row_layout")
        self.menubar_font_size_row_layout.setContentsMargins(0, 0, 0, 0)
        self.menubar_size_title = QLabel(self.menubar_font_size_row)
        self.menubar_size_title.setObjectName(u"menubar_size_title")
        self.menubar_size_title.setMinimumSize(QSize(150, 28))
        self.menubar_size_title.setMaximumSize(QSize(150, 28))
        self.menubar_size_title.setProperty(u"settingTitle", True)

        self.menubar_font_size_row_layout.addWidget(self.menubar_size_title, 0, 0, 1, 1)

        self.menubar_font_size = QSlider(self.menubar_font_size_row)
        self.menubar_font_size.setObjectName(u"menubar_font_size")
        self.menubar_font_size.setOrientation(Qt.Orientation.Horizontal)
        self.menubar_font_size.setMinimum(5)
        self.menubar_font_size.setMaximum(15)
        self.menubar_font_size.setValue(9)
        self.menubar_font_size.setMinimumSize(QSize(0, 28))
        self.menubar_font_size.setMaximumSize(QSize(16777215, 28))
        self.menubar_font_size.setTracking(False)

        self.menubar_font_size_row_layout.addWidget(self.menubar_font_size, 0, 1, 1, 1)

        self.menubar_font_size_label = QLabel(self.menubar_font_size_row)
        self.menubar_font_size_label.setObjectName(u"menubar_font_size_label")
        self.menubar_font_size_label.setMinimumSize(QSize(60, 28))
        self.menubar_font_size_label.setMaximumSize(QSize(60, 28))
        self.menubar_font_size_label.setAlignment(Qt.AlignmentFlag.AlignRight|Qt.AlignmentFlag.AlignVCenter)

        self.menubar_font_size_row_layout.addWidget(self.menubar_font_size_label, 0, 2, 1, 1)


        self.gb_textLayout.addWidget(self.menubar_font_size_row)

        self.taskbar_font_size_row = QWidget(self.gb_text)
        self.taskbar_font_size_row.setObjectName(u"taskbar_font_size_row")
        sizePolicy2.setHeightForWidth(self.taskbar_font_size_row.sizePolicy().hasHeightForWidth())
        self.taskbar_font_size_row.setSizePolicy(sizePolicy2)
        self.taskbar_font_size_row_layout = QGridLayout(self.taskbar_font_size_row)
        self.taskbar_font_size_row_layout.setSpacing(10)
        self.taskbar_font_size_row_layout.setObjectName(u"taskbar_font_size_row_layout")
        self.taskbar_font_size_row_layout.setContentsMargins(0, 0, 0, 0)
        self.taskbar_size_title = QLabel(self.taskbar_font_size_row)
        self.taskbar_size_title.setObjectName(u"taskbar_size_title")
        self.taskbar_size_title.setMinimumSize(QSize(150, 28))
        self.taskbar_size_title.setMaximumSize(QSize(150, 28))
        self.taskbar_size_title.setProperty(u"settingTitle", True)

        self.taskbar_font_size_row_layout.addWidget(self.taskbar_size_title, 0, 0, 1, 1)

        self.taskbar_font_size = QSlider(self.taskbar_font_size_row)
        self.taskbar_font_size.setObjectName(u"taskbar_font_size")
        self.taskbar_font_size.setOrientation(Qt.Orientation.Horizontal)
        self.taskbar_font_size.setMinimum(5)
        self.taskbar_font_size.setMaximum(15)
        self.taskbar_font_size.setValue(8)
        self.taskbar_font_size.setMinimumSize(QSize(0, 28))
        self.taskbar_font_size.setMaximumSize(QSize(16777215, 28))
        self.taskbar_font_size.setTracking(False)

        self.taskbar_font_size_row_layout.addWidget(self.taskbar_font_size, 0, 1, 1, 1)

        self.taskbar_font_size_label = QLabel(self.taskbar_font_size_row)
        self.taskbar_font_size_label.setObjectName(u"taskbar_font_size_label")
        self.taskbar_font_size_label.setMinimumSize(QSize(60, 28))
        self.taskbar_font_size_label.setMaximumSize(QSize(60, 28))
        self.taskbar_font_size_label.setAlignment(Qt.AlignmentFlag.AlignRight|Qt.AlignmentFlag.AlignVCenter)

        self.taskbar_font_size_row_layout.addWidget(self.taskbar_font_size_label, 0, 2, 1, 1)


        self.gb_textLayout.addWidget(self.taskbar_font_size_row)

        self.btn_fg_color_row = QWidget(self.gb_text)
        self.btn_fg_color_row.setObjectName(u"btn_fg_color_row")
        sizePolicy2.setHeightForWidth(self.btn_fg_color_row.sizePolicy().hasHeightForWidth())
        self.btn_fg_color_row.setSizePolicy(sizePolicy2)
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

        self.btn_menubar_color_row = QWidget(self.gb_text)
        self.btn_menubar_color_row.setObjectName(u"btn_menubar_color_row")
        sizePolicy2.setHeightForWidth(self.btn_menubar_color_row.sizePolicy().hasHeightForWidth())
        self.btn_menubar_color_row.setSizePolicy(sizePolicy2)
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

        self.menubar_color_controls = QWidget(self.btn_menubar_color_row)
        self.menubar_color_controls.setObjectName(u"menubar_color_controls")
        self.menubar_color_controls_layout = QHBoxLayout(self.menubar_color_controls)
        self.menubar_color_controls_layout.setSpacing(8)
        self.menubar_color_controls_layout.setObjectName(u"menubar_color_controls_layout")
        self.menubar_color_controls_layout.setContentsMargins(0, 0, 0, 0)
        self.menubar_auto_color = PillToggleButton(self.menubar_color_controls)
        self.menubar_auto_color.setObjectName(u"menubar_auto_color")
        self.menubar_auto_color.setCheckable(True)
        self.menubar_auto_color.setChecked(True)
        self.menubar_auto_color.setAutoDefault(False)
        self.menubar_auto_color.setMinimumSize(QSize(54, 26))
        self.menubar_auto_color.setMaximumSize(QSize(68, 26))

        self.menubar_color_controls_layout.addWidget(self.menubar_auto_color, 0, Qt.AlignmentFlag.AlignVCenter)

        self.btn_menubar_color = QPushButton(self.menubar_color_controls)
        self.btn_menubar_color.setObjectName(u"btn_menubar_color")
        self.btn_menubar_color.setFlat(True)
        self.btn_menubar_color.setAutoDefault(False)
        self.btn_menubar_color.setIconSize(QSize(12, 12))
        self.btn_menubar_color.setMinimumSize(QSize(110, 28))
        self.btn_menubar_color.setMaximumSize(QSize(110, 28))

        self.menubar_color_controls_layout.addWidget(self.btn_menubar_color, 0, Qt.AlignmentFlag.AlignVCenter)


        self.btn_menubar_color_row_layout.addWidget(self.menubar_color_controls, 0, 1, 1, 1, Qt.AlignmentFlag.AlignRight|Qt.AlignmentFlag.AlignVCenter)


        self.gb_textLayout.addWidget(self.btn_menubar_color_row)

        self.btn_taskbar_color_row = QWidget(self.gb_text)
        self.btn_taskbar_color_row.setObjectName(u"btn_taskbar_color_row")
        sizePolicy2.setHeightForWidth(self.btn_taskbar_color_row.sizePolicy().hasHeightForWidth())
        self.btn_taskbar_color_row.setSizePolicy(sizePolicy2)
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

        self.taskbar_color_controls = QWidget(self.btn_taskbar_color_row)
        self.taskbar_color_controls.setObjectName(u"taskbar_color_controls")
        self.taskbar_color_controls_layout = QHBoxLayout(self.taskbar_color_controls)
        self.taskbar_color_controls_layout.setSpacing(8)
        self.taskbar_color_controls_layout.setObjectName(u"taskbar_color_controls_layout")
        self.taskbar_color_controls_layout.setContentsMargins(0, 0, 0, 0)
        self.taskbar_auto_color = PillToggleButton(self.taskbar_color_controls)
        self.taskbar_auto_color.setObjectName(u"taskbar_auto_color")
        self.taskbar_auto_color.setCheckable(True)
        self.taskbar_auto_color.setChecked(True)
        self.taskbar_auto_color.setAutoDefault(False)
        self.taskbar_auto_color.setMinimumSize(QSize(54, 26))
        self.taskbar_auto_color.setMaximumSize(QSize(68, 26))

        self.taskbar_color_controls_layout.addWidget(self.taskbar_auto_color, 0, Qt.AlignmentFlag.AlignVCenter)

        self.btn_taskbar_color = QPushButton(self.taskbar_color_controls)
        self.btn_taskbar_color.setObjectName(u"btn_taskbar_color")
        self.btn_taskbar_color.setFlat(True)
        self.btn_taskbar_color.setAutoDefault(False)
        self.btn_taskbar_color.setIconSize(QSize(12, 12))
        self.btn_taskbar_color.setMinimumSize(QSize(110, 28))
        self.btn_taskbar_color.setMaximumSize(QSize(110, 28))

        self.taskbar_color_controls_layout.addWidget(self.btn_taskbar_color, 0, Qt.AlignmentFlag.AlignVCenter)


        self.btn_taskbar_color_row_layout.addWidget(self.taskbar_color_controls, 0, 1, 1, 1, Qt.AlignmentFlag.AlignRight|Qt.AlignmentFlag.AlignVCenter)


        self.gb_textLayout.addWidget(self.btn_taskbar_color_row)

        self.cb_unicolor_row = QWidget(self.gb_text)
        self.cb_unicolor_row.setObjectName(u"cb_unicolor_row")
        sizePolicy3.setHeightForWidth(self.cb_unicolor_row.sizePolicy().hasHeightForWidth())
        self.cb_unicolor_row.setSizePolicy(sizePolicy3)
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
        sizePolicy2.setHeightForWidth(self.btn_up_color_row.sizePolicy().hasHeightForWidth())
        self.btn_up_color_row.setSizePolicy(sizePolicy2)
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
        sizePolicy2.setHeightForWidth(self.btn_down_color_row.sizePolicy().hasHeightForWidth())
        self.btn_down_color_row.setSizePolicy(sizePolicy2)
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
        sizePolicy2.setHeightForWidth(self.btn_neutral_color_row.sizePolicy().hasHeightForWidth())
        self.btn_neutral_color_row.setSizePolicy(sizePolicy2)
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
        sizePolicy2.setHeightForWidth(self.btn_bg_color_row.sizePolicy().hasHeightForWidth())
        self.btn_bg_color_row.setSizePolicy(sizePolicy2)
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
        sizePolicy3.setHeightForWidth(self.float_bg_style_row.sizePolicy().hasHeightForWidth())
        self.float_bg_style_row.setSizePolicy(sizePolicy3)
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
        sizePolicy3.setHeightForWidth(self.chart_sync_opacity_row.sizePolicy().hasHeightForWidth())
        self.chart_sync_opacity_row.setSizePolicy(sizePolicy3)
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
        sizePolicy3.setHeightForWidth(self.chart_bg_style_row.sizePolicy().hasHeightForWidth())
        self.chart_bg_style_row.setSizePolicy(sizePolicy3)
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

        self.taskbar_opacity_row = QWidget(self.gb_background)
        self.taskbar_opacity_row.setObjectName(u"taskbar_opacity_row")
        sizePolicy2.setHeightForWidth(self.taskbar_opacity_row.sizePolicy().hasHeightForWidth())
        self.taskbar_opacity_row.setSizePolicy(sizePolicy2)
        self.taskbar_opacity_row_layout = QGridLayout(self.taskbar_opacity_row)
        self.taskbar_opacity_row_layout.setSpacing(10)
        self.taskbar_opacity_row_layout.setObjectName(u"taskbar_opacity_row_layout")
        self.taskbar_opacity_row_layout.setContentsMargins(0, 0, 0, 0)
        self.taskbar_style_settings_layout_label_3 = QLabel(self.taskbar_opacity_row)
        self.taskbar_style_settings_layout_label_3.setObjectName(u"taskbar_style_settings_layout_label_3")
        self.taskbar_style_settings_layout_label_3.setMinimumSize(QSize(150, 28))
        self.taskbar_style_settings_layout_label_3.setMaximumSize(QSize(150, 28))
        self.taskbar_style_settings_layout_label_3.setProperty(u"settingTitle", True)

        self.taskbar_opacity_row_layout.addWidget(self.taskbar_style_settings_layout_label_3, 0, 0, 1, 1)

        self.taskbar_opacity_pct = QSlider(self.taskbar_opacity_row)
        self.taskbar_opacity_pct.setObjectName(u"taskbar_opacity_pct")
        self.taskbar_opacity_pct.setOrientation(Qt.Orientation.Horizontal)
        self.taskbar_opacity_pct.setMinimum(10)
        self.taskbar_opacity_pct.setMaximum(100)
        self.taskbar_opacity_pct.setValue(50)
        self.taskbar_opacity_pct.setMinimumSize(QSize(0, 28))
        self.taskbar_opacity_pct.setMaximumSize(QSize(16777215, 28))
        self.taskbar_opacity_pct.setTracking(False)

        self.taskbar_opacity_row_layout.addWidget(self.taskbar_opacity_pct, 0, 1, 1, 1)

        self.taskbar_opacity_pct_label = QLabel(self.taskbar_opacity_row)
        self.taskbar_opacity_pct_label.setObjectName(u"taskbar_opacity_pct_label")
        self.taskbar_opacity_pct_label.setMinimumSize(QSize(60, 28))
        self.taskbar_opacity_pct_label.setMaximumSize(QSize(60, 28))
        self.taskbar_opacity_pct_label.setAlignment(Qt.AlignmentFlag.AlignRight|Qt.AlignmentFlag.AlignVCenter)

        self.taskbar_opacity_row_layout.addWidget(self.taskbar_opacity_pct_label, 0, 2, 1, 1)


        self.gb_backgroundLayout.addWidget(self.taskbar_opacity_row)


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
        self.generalHeaderLayout = QHBoxLayout()
        self.generalHeaderLayout.setObjectName(u"generalHeaderLayout")
        self.general_title = QLabel(self.general_content)
        self.general_title.setObjectName(u"general_title")
        self.general_title.setMinimumSize(QSize(0, 30))
        self.general_title.setMaximumSize(QSize(16777215, 30))

        self.generalHeaderLayout.addWidget(self.general_title)

        self.generalHeaderSpacer = QSpacerItem(0, 0, QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Minimum)

        self.generalHeaderLayout.addItem(self.generalHeaderSpacer)

        self.btn_reset_general = QPushButton(self.general_content)
        self.btn_reset_general.setObjectName(u"btn_reset_general")
        self.btn_reset_general.setAutoDefault(False)
        self.btn_reset_general.setFlat(True)
        self.btn_reset_general.setMinimumSize(QSize(124, 28))
        self.btn_reset_general.setMaximumSize(QSize(124, 28))
        self.btn_reset_general.setProperty(u"destructive", True)

        self.generalHeaderLayout.addWidget(self.btn_reset_general)


        self.generalContentLayout.addLayout(self.generalHeaderLayout)

        self.gb_app = QGroupBox(self.general_content)
        self.gb_app.setObjectName(u"gb_app")
        sizePolicy1.setHeightForWidth(self.gb_app.sizePolicy().hasHeightForWidth())
        self.gb_app.setSizePolicy(sizePolicy1)
        self.gb_appLayout = QVBoxLayout(self.gb_app)
        self.gb_appLayout.setSpacing(10)
        self.gb_appLayout.setObjectName(u"gb_appLayout")
        self.gb_appLayout.setContentsMargins(10, 15, 10, 10)
        self.cb_auto_start_row = QWidget(self.gb_app)
        self.cb_auto_start_row.setObjectName(u"cb_auto_start_row")
        sizePolicy3.setHeightForWidth(self.cb_auto_start_row.sizePolicy().hasHeightForWidth())
        self.cb_auto_start_row.setSizePolicy(sizePolicy3)
        self.cb_auto_start_row_layout = QGridLayout(self.cb_auto_start_row)
        self.cb_auto_start_row_layout.setSpacing(5)
        self.cb_auto_start_row_layout.setObjectName(u"cb_auto_start_row_layout")
        self.cb_auto_start_row_layout.setHorizontalSpacing(12)
        self.cb_auto_start_row_layout.setContentsMargins(0, 0, 0, 0)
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


        self.gb_appLayout.addWidget(self.cb_auto_start_row)

        self.cb_show_dock_icon_row = QWidget(self.gb_app)
        self.cb_show_dock_icon_row.setObjectName(u"cb_show_dock_icon_row")
        sizePolicy3.setHeightForWidth(self.cb_show_dock_icon_row.sizePolicy().hasHeightForWidth())
        self.cb_show_dock_icon_row.setSizePolicy(sizePolicy3)
        self.cb_show_dock_icon_row_layout = QGridLayout(self.cb_show_dock_icon_row)
        self.cb_show_dock_icon_row_layout.setSpacing(5)
        self.cb_show_dock_icon_row_layout.setObjectName(u"cb_show_dock_icon_row_layout")
        self.cb_show_dock_icon_row_layout.setHorizontalSpacing(12)
        self.cb_show_dock_icon_row_layout.setContentsMargins(0, 0, 0, 0)
        self.cb_show_dock_icon_title = QLabel(self.cb_show_dock_icon_row)
        self.cb_show_dock_icon_title.setObjectName(u"cb_show_dock_icon_title")
        self.cb_show_dock_icon_title.setMinimumSize(QSize(0, 28))
        self.cb_show_dock_icon_title.setMaximumSize(QSize(16777215, 28))
        self.cb_show_dock_icon_title.setProperty(u"settingTitle", True)

        self.cb_show_dock_icon_row_layout.addWidget(self.cb_show_dock_icon_title, 0, 0, 1, 1)

        self.cb_show_dock_icon = ToggleSwitch(self.cb_show_dock_icon_row)
        self.cb_show_dock_icon.setObjectName(u"cb_show_dock_icon")
        self.cb_show_dock_icon.setMinimumSize(QSize(44, 26))
        self.cb_show_dock_icon.setMaximumSize(QSize(44, 26))

        self.cb_show_dock_icon_row_layout.addWidget(self.cb_show_dock_icon, 0, 1, 1, 1, Qt.AlignmentFlag.AlignRight|Qt.AlignmentFlag.AlignVCenter)


        self.gb_appLayout.addWidget(self.cb_show_dock_icon_row)

        self.cb_hide_tray_icon_row = QWidget(self.gb_app)
        self.cb_hide_tray_icon_row.setObjectName(u"cb_hide_tray_icon_row")
        sizePolicy2.setHeightForWidth(self.cb_hide_tray_icon_row.sizePolicy().hasHeightForWidth())
        self.cb_hide_tray_icon_row.setSizePolicy(sizePolicy2)
        self.cb_hide_tray_icon_row_layout = QGridLayout(self.cb_hide_tray_icon_row)
        self.cb_hide_tray_icon_row_layout.setSpacing(5)
        self.cb_hide_tray_icon_row_layout.setObjectName(u"cb_hide_tray_icon_row_layout")
        self.cb_hide_tray_icon_row_layout.setHorizontalSpacing(12)
        self.cb_hide_tray_icon_row_layout.setContentsMargins(0, 0, 0, 0)
        self.cb_hide_tray_icon_title = QLabel(self.cb_hide_tray_icon_row)
        self.cb_hide_tray_icon_title.setObjectName(u"cb_hide_tray_icon_title")
        self.cb_hide_tray_icon_title.setProperty(u"settingTitle", True)
        self.cb_hide_tray_icon_title.setMinimumSize(QSize(0, 28))
        self.cb_hide_tray_icon_title.setMaximumSize(QSize(16777215, 28))

        self.cb_hide_tray_icon_row_layout.addWidget(self.cb_hide_tray_icon_title, 0, 0, 1, 1)

        self.cb_hide_tray_icon = ToggleSwitch(self.cb_hide_tray_icon_row)
        self.cb_hide_tray_icon.setObjectName(u"cb_hide_tray_icon")
        self.cb_hide_tray_icon.setMinimumSize(QSize(44, 26))
        self.cb_hide_tray_icon.setMaximumSize(QSize(44, 26))

        self.cb_hide_tray_icon_row_layout.addWidget(self.cb_hide_tray_icon, 0, 1, 1, 1, Qt.AlignmentFlag.AlignRight|Qt.AlignmentFlag.AlignVCenter)


        self.gb_appLayout.addWidget(self.cb_hide_tray_icon_row)


        self.generalContentLayout.addWidget(self.gb_app)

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
        self.cb_float_on_top_row = QWidget(self.gb_fcn)
        self.cb_float_on_top_row.setObjectName(u"cb_float_on_top_row")
        sizePolicy3.setHeightForWidth(self.cb_float_on_top_row.sizePolicy().hasHeightForWidth())
        self.cb_float_on_top_row.setSizePolicy(sizePolicy3)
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
        sizePolicy3.setHeightForWidth(self.cb_force_top_row.sizePolicy().hasHeightForWidth())
        self.cb_force_top_row.setSizePolicy(sizePolicy3)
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
        sizePolicy3.setHeightForWidth(self.cb_click_through_row.sizePolicy().hasHeightForWidth())
        self.cb_click_through_row.setSizePolicy(sizePolicy3)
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
        sizePolicy3.setHeightForWidth(self.cb_boundary_check_row.sizePolicy().hasHeightForWidth())
        self.cb_boundary_check_row.setSizePolicy(sizePolicy3)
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
        sizePolicy3.setHeightForWidth(self.cb_edge_hide_row.sizePolicy().hasHeightForWidth())
        self.cb_edge_hide_row.setSizePolicy(sizePolicy3)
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

        self.taskbar_drag_enable_row = QWidget(self.gb_fcn)
        self.taskbar_drag_enable_row.setObjectName(u"taskbar_drag_enable_row")
        sizePolicy3.setHeightForWidth(self.taskbar_drag_enable_row.sizePolicy().hasHeightForWidth())
        self.taskbar_drag_enable_row.setSizePolicy(sizePolicy3)
        self.taskbar_drag_enable_row_layout = QGridLayout(self.taskbar_drag_enable_row)
        self.taskbar_drag_enable_row_layout.setSpacing(5)
        self.taskbar_drag_enable_row_layout.setObjectName(u"taskbar_drag_enable_row_layout")
        self.taskbar_drag_enable_row_layout.setHorizontalSpacing(12)
        self.taskbar_drag_enable_row_layout.setContentsMargins(0, 0, 0, 0)
        self.taskbar_drag_enable_title = QLabel(self.taskbar_drag_enable_row)
        self.taskbar_drag_enable_title.setObjectName(u"taskbar_drag_enable_title")
        self.taskbar_drag_enable_title.setMinimumSize(QSize(0, 28))
        self.taskbar_drag_enable_title.setMaximumSize(QSize(16777215, 28))
        self.taskbar_drag_enable_title.setProperty(u"settingTitle", True)

        self.taskbar_drag_enable_row_layout.addWidget(self.taskbar_drag_enable_title, 0, 0, 1, 1)

        self.taskbar_drag_enable = ToggleSwitch(self.taskbar_drag_enable_row)
        self.taskbar_drag_enable.setObjectName(u"taskbar_drag_enable")
        self.taskbar_drag_enable.setMinimumSize(QSize(44, 26))
        self.taskbar_drag_enable.setMaximumSize(QSize(44, 26))
        self.taskbar_drag_enable.setChecked(True)

        self.taskbar_drag_enable_row_layout.addWidget(self.taskbar_drag_enable, 0, 1, 1, 1, Qt.AlignmentFlag.AlignRight|Qt.AlignmentFlag.AlignVCenter)


        self.gb_fcnLayout.addWidget(self.taskbar_drag_enable_row)


        self.generalContentLayout.addWidget(self.gb_fcn)

        self.gb_scheduled_hide = QGroupBox(self.general_content)
        self.gb_scheduled_hide.setObjectName(u"gb_scheduled_hide")
        self.gb_scheduled_hide.setCheckable(False)
        sizePolicy1.setHeightForWidth(self.gb_scheduled_hide.sizePolicy().hasHeightForWidth())
        self.gb_scheduled_hide.setSizePolicy(sizePolicy1)
        self.gb_scheduled_hide.setAlignment(Qt.AlignmentFlag.AlignLeft)
        self.gb_scheduled_hide.setFlat(False)
        self.scheduledHideLayout = QVBoxLayout(self.gb_scheduled_hide)
        self.scheduledHideLayout.setSpacing(10)
        self.scheduledHideLayout.setObjectName(u"scheduledHideLayout")
        self.scheduledHideLayout.setContentsMargins(10, 15, 10, 10)
        self.cb_hide_enabled_row = QWidget(self.gb_scheduled_hide)
        self.cb_hide_enabled_row.setObjectName(u"cb_hide_enabled_row")
        sizePolicy3.setHeightForWidth(self.cb_hide_enabled_row.sizePolicy().hasHeightForWidth())
        self.cb_hide_enabled_row.setSizePolicy(sizePolicy3)
        self.cb_hide_enabled_row_layout = QGridLayout(self.cb_hide_enabled_row)
        self.cb_hide_enabled_row_layout.setSpacing(5)
        self.cb_hide_enabled_row_layout.setObjectName(u"cb_hide_enabled_row_layout")
        self.cb_hide_enabled_row_layout.setHorizontalSpacing(12)
        self.cb_hide_enabled_row_layout.setContentsMargins(0, 0, 0, 0)
        self.cb_hide_enabled_title = QLabel(self.cb_hide_enabled_row)
        self.cb_hide_enabled_title.setObjectName(u"cb_hide_enabled_title")
        self.cb_hide_enabled_title.setMinimumSize(QSize(0, 28))
        self.cb_hide_enabled_title.setMaximumSize(QSize(16777215, 28))
        self.cb_hide_enabled_title.setProperty(u"settingTitle", True)

        self.cb_hide_enabled_row_layout.addWidget(self.cb_hide_enabled_title, 0, 0, 1, 1)

        self.label_hide_status = QLabel(self.cb_hide_enabled_row)
        self.label_hide_status.setObjectName(u"label_hide_status")
        self.label_hide_status.setWordWrap(True)
        self.label_hide_status.setProperty(u"settingDescription", True)
        self.label_hide_status.setAlignment(Qt.AlignmentFlag.AlignLeft|Qt.AlignmentFlag.AlignTop)

        self.cb_hide_enabled_row_layout.addWidget(self.label_hide_status, 1, 0, 1, 1)

        self.cb_hide_enabled = ToggleSwitch(self.cb_hide_enabled_row)
        self.cb_hide_enabled.setObjectName(u"cb_hide_enabled")
        self.cb_hide_enabled.setMinimumSize(QSize(44, 26))
        self.cb_hide_enabled.setMaximumSize(QSize(44, 26))

        self.cb_hide_enabled_row_layout.addWidget(self.cb_hide_enabled, 0, 1, 2, 1, Qt.AlignmentFlag.AlignRight|Qt.AlignmentFlag.AlignVCenter)


        self.scheduledHideLayout.addWidget(self.cb_hide_enabled_row)

        self.cb_auto_hide_row = QWidget(self.gb_scheduled_hide)
        self.cb_auto_hide_row.setObjectName(u"cb_auto_hide_row")
        sizePolicy3.setHeightForWidth(self.cb_auto_hide_row.sizePolicy().hasHeightForWidth())
        self.cb_auto_hide_row.setSizePolicy(sizePolicy3)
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

        self.scheduled_hide_row = QWidget(self.gb_scheduled_hide)
        self.scheduled_hide_row.setObjectName(u"scheduled_hide_row")
        sizePolicy3.setHeightForWidth(self.scheduled_hide_row.sizePolicy().hasHeightForWidth())
        self.scheduled_hide_row.setSizePolicy(sizePolicy3)
        self.scheduledHideRowLayout = QVBoxLayout(self.scheduled_hide_row)
        self.scheduledHideRowLayout.setSpacing(8)
        self.scheduledHideRowLayout.setObjectName(u"scheduledHideRowLayout")
        self.scheduledHideRowLayout.setContentsMargins(0, 0, 0, 0)
        self.scheduledHideCaption = QWidget(self.scheduled_hide_row)
        self.scheduledHideCaption.setObjectName(u"scheduledHideCaption")
        self.scheduledHideCaptionLayout = QVBoxLayout(self.scheduledHideCaption)
        self.scheduledHideCaptionLayout.setSpacing(3)
        self.scheduledHideCaptionLayout.setObjectName(u"scheduledHideCaptionLayout")
        self.scheduledHideCaptionLayout.setContentsMargins(0, 0, 0, 0)
        self.label_scheduled_title = QLabel(self.scheduledHideCaption)
        self.label_scheduled_title.setObjectName(u"label_scheduled_title")
        self.label_scheduled_title.setMinimumSize(QSize(0, 22))
        self.label_scheduled_title.setMaximumSize(QSize(16777215, 22))
        self.label_scheduled_title.setProperty(u"settingTitle", True)

        self.scheduledHideCaptionLayout.addWidget(self.label_scheduled_title)

        self.label_scheduled_description = QLabel(self.scheduledHideCaption)
        self.label_scheduled_description.setObjectName(u"label_scheduled_description")
        self.label_scheduled_description.setMinimumSize(QSize(0, 18))
        self.label_scheduled_description.setMaximumSize(QSize(16777215, 18))
        self.label_scheduled_description.setProperty(u"settingDescription", True)
        self.label_scheduled_description.setWordWrap(True)

        self.scheduledHideCaptionLayout.addWidget(self.label_scheduled_description)


        self.scheduledHideRowLayout.addWidget(self.scheduledHideCaption)

        self.scheduledHideControls = QHBoxLayout()
        self.scheduledHideControls.setSpacing(8)
        self.scheduledHideControls.setObjectName(u"scheduledHideControls")
        self.scheduledHideControls.setContentsMargins(0, 0, 0, 0)
        self.hide_time_edit = QTimeEdit(self.scheduled_hide_row)
        self.hide_time_edit.setObjectName(u"hide_time_edit")
        self.hide_time_edit.setTime(QTime(15, 0, 0))
        self.hide_time_edit.setFocusPolicy(Qt.FocusPolicy.StrongFocus)
        self.hide_time_edit.setMinimumSize(QSize(84, 28))
        self.hide_time_edit.setMaximumSize(QSize(84, 28))

        self.scheduledHideControls.addWidget(self.hide_time_edit)

        self.btn_add_hide_time = QPushButton(self.scheduled_hide_row)
        self.btn_add_hide_time.setObjectName(u"btn_add_hide_time")
        self.btn_add_hide_time.setMinimumSize(QSize(46, 26))
        self.btn_add_hide_time.setMaximumSize(QSize(46, 26))

        self.scheduledHideControls.addWidget(self.btn_add_hide_time)

        self.hide_times_bar = HideTimeChipBar(self.scheduled_hide_row)
        self.hide_times_bar.setObjectName(u"hide_times_bar")
        sizePolicy2.setHeightForWidth(self.hide_times_bar.sizePolicy().hasHeightForWidth())
        self.hide_times_bar.setSizePolicy(sizePolicy2)
        self.hide_times_bar.setMinimumSize(QSize(0, 26))
        self.hide_times_bar.setMaximumSize(QSize(16777215, 26))

        self.scheduledHideControls.addWidget(self.hide_times_bar)


        self.scheduledHideRowLayout.addLayout(self.scheduledHideControls)


        self.scheduledHideLayout.addWidget(self.scheduled_hide_row)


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
        sizePolicy2.setHeightForWidth(self.data_directory_choice_row.sizePolicy().hasHeightForWidth())
        self.data_directory_choice_row.setSizePolicy(sizePolicy2)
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
        self.data_directory_choice_description.setAlignment(Qt.AlignmentFlag.AlignLeft|Qt.AlignmentFlag.AlignTop)

        self.data_directory_choice_row_layout.addWidget(self.data_directory_choice_description, 1, 0, 1, 1)


        self.data_directory_settings_layout.addWidget(self.data_directory_choice_row)

        self.data_directory_path_row = QHBoxLayout()
        self.data_directory_path_row.setSpacing(8)
        self.data_directory_path_row.setObjectName(u"data_directory_path_row")
        self.data_directory_path_row.setContentsMargins(0, 0, 0, 0)
        self.data_directory = QLineEdit(self.data_directory_settings_body)
        self.data_directory.setObjectName(u"data_directory")
        self.data_directory.setReadOnly(True)
        self.data_directory.setMinimumSize(QSize(0, 28))
        self.data_directory.setMaximumSize(QSize(16777215, 28))

        self.data_directory_path_row.addWidget(self.data_directory)

        self.btn_data_directory = QPushButton(self.data_directory_settings_body)
        self.btn_data_directory.setObjectName(u"btn_data_directory")
        self.btn_data_directory.setAutoDefault(False)
        self.btn_data_directory.setFlat(True)
        self.btn_data_directory.setMinimumSize(QSize(110, 28))
        self.btn_data_directory.setMaximumSize(QSize(110, 28))

        self.data_directory_path_row.addWidget(self.btn_data_directory)


        self.data_directory_settings_layout.addLayout(self.data_directory_path_row)

        self.cache_directory_choice_row = QWidget(self.data_directory_settings_body)
        self.cache_directory_choice_row.setObjectName(u"cache_directory_choice_row")
        sizePolicy2.setHeightForWidth(self.cache_directory_choice_row.sizePolicy().hasHeightForWidth())
        self.cache_directory_choice_row.setSizePolicy(sizePolicy2)
        self.cache_directory_choice_row_layout = QGridLayout(self.cache_directory_choice_row)
        self.cache_directory_choice_row_layout.setSpacing(5)
        self.cache_directory_choice_row_layout.setObjectName(u"cache_directory_choice_row_layout")
        self.cache_directory_choice_row_layout.setHorizontalSpacing(12)
        self.cache_directory_choice_row_layout.setContentsMargins(0, 0, 0, 0)
        self.cache_directory_choice_title = QLabel(self.cache_directory_choice_row)
        self.cache_directory_choice_title.setObjectName(u"cache_directory_choice_title")
        self.cache_directory_choice_title.setMinimumSize(QSize(0, 28))
        self.cache_directory_choice_title.setMaximumSize(QSize(16777215, 28))
        self.cache_directory_choice_title.setProperty(u"settingTitle", True)

        self.cache_directory_choice_row_layout.addWidget(self.cache_directory_choice_title, 0, 0, 1, 1)

        self.cache_directory_choice_description = QLabel(self.cache_directory_choice_row)
        self.cache_directory_choice_description.setObjectName(u"cache_directory_choice_description")
        self.cache_directory_choice_description.setWordWrap(True)
        self.cache_directory_choice_description.setProperty(u"settingDescription", True)
        self.cache_directory_choice_description.setAlignment(Qt.AlignmentFlag.AlignLeft|Qt.AlignmentFlag.AlignTop)

        self.cache_directory_choice_row_layout.addWidget(self.cache_directory_choice_description, 1, 0, 1, 1)


        self.data_directory_settings_layout.addWidget(self.cache_directory_choice_row)

        self.cache_directory_path_row = QHBoxLayout()
        self.cache_directory_path_row.setSpacing(8)
        self.cache_directory_path_row.setObjectName(u"cache_directory_path_row")
        self.cache_directory_path_row.setContentsMargins(0, 0, 0, 0)
        self.cache_directory = QLineEdit(self.data_directory_settings_body)
        self.cache_directory.setObjectName(u"cache_directory")
        self.cache_directory.setReadOnly(True)
        self.cache_directory.setMinimumSize(QSize(0, 28))
        self.cache_directory.setMaximumSize(QSize(16777215, 28))

        self.cache_directory_path_row.addWidget(self.cache_directory)

        self.btn_follow_data_directory = QPushButton(self.data_directory_settings_body)
        self.btn_follow_data_directory.setObjectName(u"btn_follow_data_directory")
        self.btn_follow_data_directory.setAutoDefault(False)
        self.btn_follow_data_directory.setFlat(True)
        self.btn_follow_data_directory.setMinimumSize(QSize(90, 28))
        self.btn_follow_data_directory.setMaximumSize(QSize(90, 28))

        self.cache_directory_path_row.addWidget(self.btn_follow_data_directory)

        self.btn_cache_directory = QPushButton(self.data_directory_settings_body)
        self.btn_cache_directory.setObjectName(u"btn_cache_directory")
        self.btn_cache_directory.setAutoDefault(False)
        self.btn_cache_directory.setFlat(True)
        self.btn_cache_directory.setMinimumSize(QSize(110, 28))
        self.btn_cache_directory.setMaximumSize(QSize(110, 28))

        self.cache_directory_path_row.addWidget(self.btn_cache_directory)


        self.data_directory_settings_layout.addLayout(self.cache_directory_path_row)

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

        self.cache_size_label = QLabel(self.data_directory_settings_body)
        self.cache_size_label.setObjectName(u"cache_size_label")
        self.cache_size_label.setProperty(u"settingDescription", True)

        self.dataDirectoryActionsLayout.addWidget(self.cache_size_label)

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

        self.cb_hotkey_chart_close = QCheckBox(self.gb_hotkeys)
        self.cb_hotkey_chart_close.setObjectName(u"cb_hotkey_chart_close")
        self.cb_hotkey_chart_close.setMinimumSize(QSize(160, 28))
        self.cb_hotkey_chart_close.setMaximumSize(QSize(16777215, 28))
        self.cb_hotkey_chart_close.setProperty(u"settingTitle", True)

        self.gb_hotkeysLayout.addWidget(self.cb_hotkey_chart_close, 6, 0, 1, 1, Qt.AlignmentFlag.AlignLeft|Qt.AlignmentFlag.AlignVCenter)

        self.keyseq_chart_close = HotkeySequenceEdit(self.gb_hotkeys)
        self.keyseq_chart_close.setObjectName(u"keyseq_chart_close")
        self.keyseq_chart_close.setMinimumSize(QSize(0, 28))
        self.keyseq_chart_close.setMaximumSize(QSize(16777215, 28))

        self.gb_hotkeysLayout.addWidget(self.keyseq_chart_close, 6, 1, 1, 1)

        self.hotkey_chart_close_status = HotkeyStatus(self.gb_hotkeys)
        self.hotkey_chart_close_status.setObjectName(u"hotkey_chart_close_status")
        self.hotkey_chart_close_status.setMinimumSize(QSize(28, 28))
        self.hotkey_chart_close_status.setMaximumSize(QSize(28, 28))

        self.gb_hotkeysLayout.addWidget(self.hotkey_chart_close_status, 6, 2, 1, 1, Qt.AlignmentFlag.AlignLeft|Qt.AlignmentFlag.AlignVCenter)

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

        self.cb_hotkey_market_overview = QCheckBox(self.gb_hotkeys)
        self.cb_hotkey_market_overview.setObjectName(u"cb_hotkey_market_overview")
        self.cb_hotkey_market_overview.setMinimumSize(QSize(160, 28))
        self.cb_hotkey_market_overview.setMaximumSize(QSize(16777215, 28))
        self.cb_hotkey_market_overview.setProperty(u"settingTitle", True)

        self.gb_hotkeysLayout.addWidget(self.cb_hotkey_market_overview, 8, 0, 1, 1, Qt.AlignmentFlag.AlignLeft|Qt.AlignmentFlag.AlignVCenter)

        self.keyseq_market_overview = HotkeySequenceEdit(self.gb_hotkeys)
        self.keyseq_market_overview.setObjectName(u"keyseq_market_overview")
        self.keyseq_market_overview.setMinimumSize(QSize(0, 28))
        self.keyseq_market_overview.setMaximumSize(QSize(16777215, 28))

        self.gb_hotkeysLayout.addWidget(self.keyseq_market_overview, 8, 1, 1, 1)

        self.hotkey_market_overview_status = HotkeyStatus(self.gb_hotkeys)
        self.hotkey_market_overview_status.setObjectName(u"hotkey_market_overview_status")
        self.hotkey_market_overview_status.setMinimumSize(QSize(28, 28))
        self.hotkey_market_overview_status.setMaximumSize(QSize(28, 28))

        self.gb_hotkeysLayout.addWidget(self.hotkey_market_overview_status, 8, 2, 1, 1, Qt.AlignmentFlag.AlignLeft|Qt.AlignmentFlag.AlignVCenter)

        self.cb_hotkey_settings = QCheckBox(self.gb_hotkeys)
        self.cb_hotkey_settings.setObjectName(u"cb_hotkey_settings")
        self.cb_hotkey_settings.setMinimumSize(QSize(160, 28))
        self.cb_hotkey_settings.setMaximumSize(QSize(16777215, 28))
        self.cb_hotkey_settings.setProperty(u"settingTitle", True)

        self.gb_hotkeysLayout.addWidget(self.cb_hotkey_settings, 9, 0, 1, 1, Qt.AlignmentFlag.AlignLeft|Qt.AlignmentFlag.AlignVCenter)

        self.keyseq_settings = HotkeySequenceEdit(self.gb_hotkeys)
        self.keyseq_settings.setObjectName(u"keyseq_settings")
        self.keyseq_settings.setMinimumSize(QSize(0, 28))
        self.keyseq_settings.setMaximumSize(QSize(16777215, 28))

        self.gb_hotkeysLayout.addWidget(self.keyseq_settings, 9, 1, 1, 1)

        self.hotkey_settings_status = HotkeyStatus(self.gb_hotkeys)
        self.hotkey_settings_status.setObjectName(u"hotkey_settings_status")
        self.hotkey_settings_status.setMinimumSize(QSize(28, 28))
        self.hotkey_settings_status.setMaximumSize(QSize(28, 28))

        self.gb_hotkeysLayout.addWidget(self.hotkey_settings_status, 9, 2, 1, 1, Qt.AlignmentFlag.AlignLeft|Qt.AlignmentFlag.AlignVCenter)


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

        self.cb_chart_shortcut_weekly = QCheckBox(self.gb_chart_shortcuts)
        self.cb_chart_shortcut_weekly.setObjectName(u"cb_chart_shortcut_weekly")
        self.cb_chart_shortcut_weekly.setMinimumSize(QSize(160, 28))
        self.cb_chart_shortcut_weekly.setMaximumSize(QSize(16777215, 28))
        self.cb_chart_shortcut_weekly.setProperty(u"settingTitle", True)

        self.gb_chart_shortcutsLayout.addWidget(self.cb_chart_shortcut_weekly, 5, 0, 1, 1, Qt.AlignmentFlag.AlignLeft|Qt.AlignmentFlag.AlignVCenter)

        self.keyseq_chart_shortcut_weekly = HotkeySequenceEdit(self.gb_chart_shortcuts)
        self.keyseq_chart_shortcut_weekly.setObjectName(u"keyseq_chart_shortcut_weekly")
        self.keyseq_chart_shortcut_weekly.setMinimumSize(QSize(0, 28))
        self.keyseq_chart_shortcut_weekly.setMaximumSize(QSize(16777215, 28))

        self.gb_chart_shortcutsLayout.addWidget(self.keyseq_chart_shortcut_weekly, 5, 1, 1, 1)

        self.chart_shortcut_weekly_status = HotkeyStatus(self.gb_chart_shortcuts)
        self.chart_shortcut_weekly_status.setObjectName(u"chart_shortcut_weekly_status")
        self.chart_shortcut_weekly_status.setMinimumSize(QSize(28, 28))
        self.chart_shortcut_weekly_status.setMaximumSize(QSize(28, 28))

        self.gb_chart_shortcutsLayout.addWidget(self.chart_shortcut_weekly_status, 5, 2, 1, 1, Qt.AlignmentFlag.AlignLeft|Qt.AlignmentFlag.AlignVCenter)

        self.cb_chart_shortcut_monthly = QCheckBox(self.gb_chart_shortcuts)
        self.cb_chart_shortcut_monthly.setObjectName(u"cb_chart_shortcut_monthly")
        self.cb_chart_shortcut_monthly.setMinimumSize(QSize(160, 28))
        self.cb_chart_shortcut_monthly.setMaximumSize(QSize(16777215, 28))
        self.cb_chart_shortcut_monthly.setProperty(u"settingTitle", True)

        self.gb_chart_shortcutsLayout.addWidget(self.cb_chart_shortcut_monthly, 6, 0, 1, 1, Qt.AlignmentFlag.AlignLeft|Qt.AlignmentFlag.AlignVCenter)

        self.keyseq_chart_shortcut_monthly = HotkeySequenceEdit(self.gb_chart_shortcuts)
        self.keyseq_chart_shortcut_monthly.setObjectName(u"keyseq_chart_shortcut_monthly")
        self.keyseq_chart_shortcut_monthly.setMinimumSize(QSize(0, 28))
        self.keyseq_chart_shortcut_monthly.setMaximumSize(QSize(16777215, 28))

        self.gb_chart_shortcutsLayout.addWidget(self.keyseq_chart_shortcut_monthly, 6, 1, 1, 1)

        self.chart_shortcut_monthly_status = HotkeyStatus(self.gb_chart_shortcuts)
        self.chart_shortcut_monthly_status.setObjectName(u"chart_shortcut_monthly_status")
        self.chart_shortcut_monthly_status.setMinimumSize(QSize(28, 28))
        self.chart_shortcut_monthly_status.setMaximumSize(QSize(28, 28))

        self.gb_chart_shortcutsLayout.addWidget(self.chart_shortcut_monthly_status, 6, 2, 1, 1, Qt.AlignmentFlag.AlignLeft|Qt.AlignmentFlag.AlignVCenter)

        self.cb_chart_shortcut_volume = QCheckBox(self.gb_chart_shortcuts)
        self.cb_chart_shortcut_volume.setObjectName(u"cb_chart_shortcut_volume")
        self.cb_chart_shortcut_volume.setMinimumSize(QSize(160, 28))
        self.cb_chart_shortcut_volume.setMaximumSize(QSize(16777215, 28))
        self.cb_chart_shortcut_volume.setProperty(u"settingTitle", True)

        self.gb_chart_shortcutsLayout.addWidget(self.cb_chart_shortcut_volume, 7, 0, 1, 1, Qt.AlignmentFlag.AlignLeft|Qt.AlignmentFlag.AlignVCenter)

        self.keyseq_chart_shortcut_volume = HotkeySequenceEdit(self.gb_chart_shortcuts)
        self.keyseq_chart_shortcut_volume.setObjectName(u"keyseq_chart_shortcut_volume")
        self.keyseq_chart_shortcut_volume.setMinimumSize(QSize(0, 28))
        self.keyseq_chart_shortcut_volume.setMaximumSize(QSize(16777215, 28))

        self.gb_chart_shortcutsLayout.addWidget(self.keyseq_chart_shortcut_volume, 7, 1, 1, 1)

        self.chart_shortcut_volume_status = HotkeyStatus(self.gb_chart_shortcuts)
        self.chart_shortcut_volume_status.setObjectName(u"chart_shortcut_volume_status")
        self.chart_shortcut_volume_status.setMinimumSize(QSize(28, 28))
        self.chart_shortcut_volume_status.setMaximumSize(QSize(28, 28))

        self.gb_chart_shortcutsLayout.addWidget(self.chart_shortcut_volume_status, 7, 2, 1, 1, Qt.AlignmentFlag.AlignLeft|Qt.AlignmentFlag.AlignVCenter)

        self.cb_chart_shortcut_order_book = QCheckBox(self.gb_chart_shortcuts)
        self.cb_chart_shortcut_order_book.setObjectName(u"cb_chart_shortcut_order_book")
        self.cb_chart_shortcut_order_book.setMinimumSize(QSize(160, 28))
        self.cb_chart_shortcut_order_book.setMaximumSize(QSize(16777215, 28))
        self.cb_chart_shortcut_order_book.setProperty(u"settingTitle", True)

        self.gb_chart_shortcutsLayout.addWidget(self.cb_chart_shortcut_order_book, 8, 0, 1, 1, Qt.AlignmentFlag.AlignLeft|Qt.AlignmentFlag.AlignVCenter)

        self.keyseq_chart_shortcut_order_book = HotkeySequenceEdit(self.gb_chart_shortcuts)
        self.keyseq_chart_shortcut_order_book.setObjectName(u"keyseq_chart_shortcut_order_book")
        self.keyseq_chart_shortcut_order_book.setMinimumSize(QSize(0, 28))
        self.keyseq_chart_shortcut_order_book.setMaximumSize(QSize(16777215, 28))

        self.gb_chart_shortcutsLayout.addWidget(self.keyseq_chart_shortcut_order_book, 8, 1, 1, 1)

        self.chart_shortcut_order_book_status = HotkeyStatus(self.gb_chart_shortcuts)
        self.chart_shortcut_order_book_status.setObjectName(u"chart_shortcut_order_book_status")
        self.chart_shortcut_order_book_status.setMinimumSize(QSize(28, 28))
        self.chart_shortcut_order_book_status.setMaximumSize(QSize(28, 28))

        self.gb_chart_shortcutsLayout.addWidget(self.chart_shortcut_order_book_status, 8, 2, 1, 1, Qt.AlignmentFlag.AlignLeft|Qt.AlignmentFlag.AlignVCenter)

        self.cb_chart_shortcut_details = QCheckBox(self.gb_chart_shortcuts)
        self.cb_chart_shortcut_details.setObjectName(u"cb_chart_shortcut_details")
        self.cb_chart_shortcut_details.setMinimumSize(QSize(160, 28))
        self.cb_chart_shortcut_details.setMaximumSize(QSize(16777215, 28))
        self.cb_chart_shortcut_details.setProperty(u"settingTitle", True)

        self.gb_chart_shortcutsLayout.addWidget(self.cb_chart_shortcut_details, 9, 0, 1, 1, Qt.AlignmentFlag.AlignLeft|Qt.AlignmentFlag.AlignVCenter)

        self.keyseq_chart_shortcut_details = HotkeySequenceEdit(self.gb_chart_shortcuts)
        self.keyseq_chart_shortcut_details.setObjectName(u"keyseq_chart_shortcut_details")
        self.keyseq_chart_shortcut_details.setMinimumSize(QSize(0, 28))
        self.keyseq_chart_shortcut_details.setMaximumSize(QSize(16777215, 28))

        self.gb_chart_shortcutsLayout.addWidget(self.keyseq_chart_shortcut_details, 9, 1, 1, 1)

        self.chart_shortcut_details_status = HotkeyStatus(self.gb_chart_shortcuts)
        self.chart_shortcut_details_status.setObjectName(u"chart_shortcut_details_status")
        self.chart_shortcut_details_status.setMinimumSize(QSize(28, 28))
        self.chart_shortcut_details_status.setMaximumSize(QSize(28, 28))

        self.gb_chart_shortcutsLayout.addWidget(self.chart_shortcut_details_status, 9, 2, 1, 1, Qt.AlignmentFlag.AlignLeft|Qt.AlignmentFlag.AlignVCenter)

        self.cb_chart_shortcut_overview = QCheckBox(self.gb_chart_shortcuts)
        self.cb_chart_shortcut_overview.setObjectName(u"cb_chart_shortcut_overview")
        self.cb_chart_shortcut_overview.setMinimumSize(QSize(160, 28))
        self.cb_chart_shortcut_overview.setMaximumSize(QSize(16777215, 28))
        self.cb_chart_shortcut_overview.setProperty(u"settingTitle", True)

        self.gb_chart_shortcutsLayout.addWidget(self.cb_chart_shortcut_overview, 10, 0, 1, 1, Qt.AlignmentFlag.AlignLeft|Qt.AlignmentFlag.AlignVCenter)

        self.keyseq_chart_shortcut_overview = HotkeySequenceEdit(self.gb_chart_shortcuts)
        self.keyseq_chart_shortcut_overview.setObjectName(u"keyseq_chart_shortcut_overview")
        self.keyseq_chart_shortcut_overview.setMinimumSize(QSize(0, 28))
        self.keyseq_chart_shortcut_overview.setMaximumSize(QSize(16777215, 28))

        self.gb_chart_shortcutsLayout.addWidget(self.keyseq_chart_shortcut_overview, 10, 1, 1, 1)

        self.chart_shortcut_overview_status = HotkeyStatus(self.gb_chart_shortcuts)
        self.chart_shortcut_overview_status.setObjectName(u"chart_shortcut_overview_status")
        self.chart_shortcut_overview_status.setMinimumSize(QSize(28, 28))
        self.chart_shortcut_overview_status.setMaximumSize(QSize(28, 28))

        self.gb_chart_shortcutsLayout.addWidget(self.chart_shortcut_overview_status, 10, 2, 1, 1, Qt.AlignmentFlag.AlignLeft|Qt.AlignmentFlag.AlignVCenter)

        self.cb_chart_shortcut_pin = QCheckBox(self.gb_chart_shortcuts)
        self.cb_chart_shortcut_pin.setObjectName(u"cb_chart_shortcut_pin")
        self.cb_chart_shortcut_pin.setMinimumSize(QSize(160, 28))
        self.cb_chart_shortcut_pin.setMaximumSize(QSize(16777215, 28))
        self.cb_chart_shortcut_pin.setProperty(u"settingTitle", True)

        self.gb_chart_shortcutsLayout.addWidget(self.cb_chart_shortcut_pin, 11, 0, 1, 1, Qt.AlignmentFlag.AlignLeft|Qt.AlignmentFlag.AlignVCenter)

        self.keyseq_chart_shortcut_pin = HotkeySequenceEdit(self.gb_chart_shortcuts)
        self.keyseq_chart_shortcut_pin.setObjectName(u"keyseq_chart_shortcut_pin")
        self.keyseq_chart_shortcut_pin.setMinimumSize(QSize(0, 28))
        self.keyseq_chart_shortcut_pin.setMaximumSize(QSize(16777215, 28))

        self.gb_chart_shortcutsLayout.addWidget(self.keyseq_chart_shortcut_pin, 11, 1, 1, 1)

        self.chart_shortcut_pin_status = HotkeyStatus(self.gb_chart_shortcuts)
        self.chart_shortcut_pin_status.setObjectName(u"chart_shortcut_pin_status")
        self.chart_shortcut_pin_status.setMinimumSize(QSize(28, 28))
        self.chart_shortcut_pin_status.setMaximumSize(QSize(28, 28))

        self.gb_chart_shortcutsLayout.addWidget(self.chart_shortcut_pin_status, 11, 2, 1, 1, Qt.AlignmentFlag.AlignLeft|Qt.AlignmentFlag.AlignVCenter)

        self.cb_chart_shortcut_close = QCheckBox(self.gb_chart_shortcuts)
        self.cb_chart_shortcut_close.setObjectName(u"cb_chart_shortcut_close")
        self.cb_chart_shortcut_close.setMinimumSize(QSize(160, 28))
        self.cb_chart_shortcut_close.setMaximumSize(QSize(16777215, 28))
        self.cb_chart_shortcut_close.setProperty(u"settingTitle", True)

        self.gb_chart_shortcutsLayout.addWidget(self.cb_chart_shortcut_close, 12, 0, 1, 1, Qt.AlignmentFlag.AlignLeft|Qt.AlignmentFlag.AlignVCenter)

        self.keyseq_chart_shortcut_close = HotkeySequenceEdit(self.gb_chart_shortcuts)
        self.keyseq_chart_shortcut_close.setObjectName(u"keyseq_chart_shortcut_close")
        self.keyseq_chart_shortcut_close.setMinimumSize(QSize(0, 28))
        self.keyseq_chart_shortcut_close.setMaximumSize(QSize(16777215, 28))

        self.gb_chart_shortcutsLayout.addWidget(self.keyseq_chart_shortcut_close, 12, 1, 1, 1)

        self.chart_shortcut_close_status = HotkeyStatus(self.gb_chart_shortcuts)
        self.chart_shortcut_close_status.setObjectName(u"chart_shortcut_close_status")
        self.chart_shortcut_close_status.setMinimumSize(QSize(28, 28))
        self.chart_shortcut_close_status.setMaximumSize(QSize(28, 28))

        self.gb_chart_shortcutsLayout.addWidget(self.chart_shortcut_close_status, 12, 2, 1, 1, Qt.AlignmentFlag.AlignLeft|Qt.AlignmentFlag.AlignVCenter)


        self.shortcutsContentLayout.addWidget(self.gb_chart_shortcuts)

        self.shortcutsBottomSpacer = QSpacerItem(0, 0, QSizePolicy.Policy.Minimum, QSizePolicy.Policy.Expanding)

        self.shortcutsContentLayout.addItem(self.shortcutsBottomSpacer)

        self.shortcuts_scroll.setWidget(self.shortcuts_content)

        self.shortcutsPageLayout.addWidget(self.shortcuts_scroll)

        self.settings_pages.addWidget(self.shortcuts)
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
        self.aboutHeaderLayout = QHBoxLayout()
        self.aboutHeaderLayout.setObjectName(u"aboutHeaderLayout")
        self.about_title = QLabel(self.about_content)
        self.about_title.setObjectName(u"about_title")
        self.about_title.setMinimumSize(QSize(0, 30))
        self.about_title.setMaximumSize(QSize(16777215, 30))

        self.aboutHeaderLayout.addWidget(self.about_title)

        self.aboutHeaderSpacer = QSpacerItem(0, 0, QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Minimum)

        self.aboutHeaderLayout.addItem(self.aboutHeaderSpacer)

        self.btn_reset_settings = QPushButton(self.about_content)
        self.btn_reset_settings.setObjectName(u"btn_reset_settings")
        self.btn_reset_settings.setAutoDefault(False)
        self.btn_reset_settings.setFlat(True)
        self.btn_reset_settings.setMinimumSize(QSize(124, 28))
        self.btn_reset_settings.setMaximumSize(QSize(124, 28))
        self.btn_reset_settings.setProperty(u"destructive", True)

        self.aboutHeaderLayout.addWidget(self.btn_reset_settings)


        self.aboutContentLayout.addLayout(self.aboutHeaderLayout)

        self.gb_update = QGroupBox(self.about_content)
        self.gb_update.setObjectName(u"gb_update")
        self.gb_update.setAlignment(Qt.AlignmentFlag.AlignLeft)
        sizePolicy1.setHeightForWidth(self.gb_update.sizePolicy().hasHeightForWidth())
        self.gb_update.setSizePolicy(sizePolicy1)
        self.gb_update.setFlat(False)
        self.gb_updateLayout = QVBoxLayout(self.gb_update)
        self.gb_updateLayout.setSpacing(10)
        self.gb_updateLayout.setObjectName(u"gb_updateLayout")
        self.gb_updateLayout.setContentsMargins(10, 15, 10, 10)
        self.about_version_row = QWidget(self.gb_update)
        self.about_version_row.setObjectName(u"about_version_row")
        sizePolicy3.setHeightForWidth(self.about_version_row.sizePolicy().hasHeightForWidth())
        self.about_version_row.setSizePolicy(sizePolicy3)
        self.aboutVersionLayout = QVBoxLayout(self.about_version_row)
        self.aboutVersionLayout.setSpacing(6)
        self.aboutVersionLayout.setObjectName(u"aboutVersionLayout")
        self.aboutVersionLayout.setContentsMargins(0, 0, 0, 0)
        self.aboutVersionHeaderLayout = QHBoxLayout()
        self.aboutVersionHeaderLayout.setSpacing(12)
        self.aboutVersionHeaderLayout.setObjectName(u"aboutVersionHeaderLayout")
        self.aboutVersionHeaderLayout.setContentsMargins(0, 0, 0, 0)
        self.versionStateRowLayout = QHBoxLayout()
        self.versionStateRowLayout.setSpacing(6)
        self.versionStateRowLayout.setObjectName(u"versionStateRowLayout")
        self.versionStateRowLayout.setContentsMargins(0, 0, 0, 0)
        self.version_status_dot = StatusDot(self.about_version_row)
        self.version_status_dot.setObjectName(u"version_status_dot")
        self.version_status_dot.setMinimumSize(QSize(12, 12))
        self.version_status_dot.setMaximumSize(QSize(12, 12))

        self.versionStateRowLayout.addWidget(self.version_status_dot, 0, Qt.AlignmentFlag.AlignVCenter)

        self.label_version_state = QLabel(self.about_version_row)
        self.label_version_state.setObjectName(u"label_version_state")
        self.label_version_state.setTextFormat(Qt.TextFormat.RichText)
        self.label_version_state.setOpenExternalLinks(True)
        self.label_version_state.setMinimumSize(QSize(0, 28))
        self.label_version_state.setMaximumSize(QSize(16777215, 28))
        sizePolicy2.setHeightForWidth(self.label_version_state.sizePolicy().hasHeightForWidth())
        self.label_version_state.setSizePolicy(sizePolicy2)

        self.versionStateRowLayout.addWidget(self.label_version_state)


        self.aboutVersionHeaderLayout.addLayout(self.versionStateRowLayout)

        self.aboutVersionButtonsLayout = QHBoxLayout()
        self.aboutVersionButtonsLayout.setSpacing(8)
        self.aboutVersionButtonsLayout.setObjectName(u"aboutVersionButtonsLayout")
        self.aboutVersionButtonsLayout.setContentsMargins(0, 0, 0, 0)
        self.btn_manual_download = QPushButton(self.about_version_row)
        self.btn_manual_download.setObjectName(u"btn_manual_download")
        self.btn_manual_download.setAutoDefault(False)
        self.btn_manual_download.setFlat(True)
        self.btn_manual_download.setMinimumSize(QSize(92, 28))
        self.btn_manual_download.setMaximumSize(QSize(92, 28))

        self.aboutVersionButtonsLayout.addWidget(self.btn_manual_download)

        self.btn_check_update = QPushButton(self.about_version_row)
        self.btn_check_update.setObjectName(u"btn_check_update")
        self.btn_check_update.setAutoDefault(False)
        self.btn_check_update.setFlat(True)
        self.btn_check_update.setMinimumSize(QSize(96, 28))
        self.btn_check_update.setMaximumSize(QSize(96, 28))

        self.aboutVersionButtonsLayout.addWidget(self.btn_check_update)


        self.aboutVersionHeaderLayout.addLayout(self.aboutVersionButtonsLayout)

        self.aboutVersionHeaderLayout.setStretch(0, 1)

        self.aboutVersionLayout.addLayout(self.aboutVersionHeaderLayout)

        self.label_latest_version = QLabel(self.about_version_row)
        self.label_latest_version.setObjectName(u"label_latest_version")
        self.label_latest_version.setTextFormat(Qt.TextFormat.RichText)
        self.label_latest_version.setOpenExternalLinks(True)
        self.label_latest_version.setWordWrap(True)
        self.label_latest_version.setProperty(u"settingDescription", True)
        sizePolicy5 = QSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Preferred)
        sizePolicy5.setHorizontalStretch(0)
        sizePolicy5.setVerticalStretch(0)
        sizePolicy5.setHeightForWidth(self.label_latest_version.sizePolicy().hasHeightForWidth())
        self.label_latest_version.setSizePolicy(sizePolicy5)
        self.label_latest_version.setMinimumSize(QSize(0, 0))

        self.aboutVersionLayout.addWidget(self.label_latest_version)

        self.update_progress = QProgressBar(self.about_version_row)
        self.update_progress.setObjectName(u"update_progress")
        self.update_progress.setMinimumSize(QSize(0, 6))
        self.update_progress.setMaximumSize(QSize(16777215, 6))
        self.update_progress.setTextVisible(False)
        self.update_progress.setValue(0)

        self.aboutVersionLayout.addWidget(self.update_progress)

        self.update_status_row = QWidget(self.about_version_row)
        self.update_status_row.setObjectName(u"update_status_row")
        sizePolicy3.setHeightForWidth(self.update_status_row.sizePolicy().hasHeightForWidth())
        self.update_status_row.setSizePolicy(sizePolicy3)
        self.updateStatusLayout = QHBoxLayout(self.update_status_row)
        self.updateStatusLayout.setSpacing(10)
        self.updateStatusLayout.setObjectName(u"updateStatusLayout")
        self.updateStatusLayout.setContentsMargins(0, 0, 0, 0)
        self.label_update_status = QLabel(self.update_status_row)
        self.label_update_status.setObjectName(u"label_update_status")
        self.label_update_status.setTextFormat(Qt.TextFormat.PlainText)
        self.label_update_status.setWordWrap(True)
        self.label_update_status.setProperty(u"settingDescription", True)
        sizePolicy5.setHeightForWidth(self.label_update_status.sizePolicy().hasHeightForWidth())
        self.label_update_status.setSizePolicy(sizePolicy5)

        self.updateStatusLayout.addWidget(self.label_update_status)

        self.btn_update_action = QPushButton(self.update_status_row)
        self.btn_update_action.setObjectName(u"btn_update_action")
        self.btn_update_action.setAutoDefault(False)
        self.btn_update_action.setFlat(True)
        self.btn_update_action.setMinimumSize(QSize(116, 28))
        self.btn_update_action.setMaximumSize(QSize(116, 28))

        self.updateStatusLayout.addWidget(self.btn_update_action, 0, Qt.AlignmentFlag.AlignRight|Qt.AlignmentFlag.AlignVCenter)


        self.aboutVersionLayout.addWidget(self.update_status_row)


        self.gb_updateLayout.addWidget(self.about_version_row)

        self.update_channel_row = QWidget(self.gb_update)
        self.update_channel_row.setObjectName(u"update_channel_row")
        sizePolicy2.setHeightForWidth(self.update_channel_row.sizePolicy().hasHeightForWidth())
        self.update_channel_row.setSizePolicy(sizePolicy2)
        self.update_channel_row_layout = QGridLayout(self.update_channel_row)
        self.update_channel_row_layout.setSpacing(5)
        self.update_channel_row_layout.setObjectName(u"update_channel_row_layout")
        self.update_channel_row_layout.setHorizontalSpacing(12)
        self.update_channel_row_layout.setContentsMargins(0, 0, 0, 0)
        self.update_channel_title = QLabel(self.update_channel_row)
        self.update_channel_title.setObjectName(u"update_channel_title")
        self.update_channel_title.setProperty(u"settingTitle", True)
        self.update_channel_title.setMinimumSize(QSize(0, 28))
        self.update_channel_title.setMaximumSize(QSize(16777215, 28))

        self.update_channel_row_layout.addWidget(self.update_channel_title, 0, 0, 1, 1)

        self.update_channel_options = QWidget(self.update_channel_row)
        self.update_channel_options.setObjectName(u"update_channel_options")
        self.update_channel_options_layout = QHBoxLayout(self.update_channel_options)
        self.update_channel_options_layout.setSpacing(2)
        self.update_channel_options_layout.setObjectName(u"update_channel_options_layout")
        self.update_channel_options_layout.setContentsMargins(0, 0, 0, 0)
        self.rb_update_stable = QRadioButton(self.update_channel_options)
        self.rb_update_stable.setObjectName(u"rb_update_stable")
        self.rb_update_stable.setMinimumSize(QSize(68, 26))
        self.rb_update_stable.setMaximumSize(QSize(16777215, 26))

        self.update_channel_options_layout.addWidget(self.rb_update_stable)

        self.rb_update_development = QRadioButton(self.update_channel_options)
        self.rb_update_development.setObjectName(u"rb_update_development")
        self.rb_update_development.setMinimumSize(QSize(68, 26))
        self.rb_update_development.setMaximumSize(QSize(16777215, 26))

        self.update_channel_options_layout.addWidget(self.rb_update_development)


        self.update_channel_row_layout.addWidget(self.update_channel_options, 0, 1, 1, 1, Qt.AlignmentFlag.AlignRight|Qt.AlignmentFlag.AlignVCenter)


        self.gb_updateLayout.addWidget(self.update_channel_row)

        self.cb_auto_download_row = QWidget(self.gb_update)
        self.cb_auto_download_row.setObjectName(u"cb_auto_download_row")
        sizePolicy3.setHeightForWidth(self.cb_auto_download_row.sizePolicy().hasHeightForWidth())
        self.cb_auto_download_row.setSizePolicy(sizePolicy3)
        self.cb_auto_download_row_layout = QGridLayout(self.cb_auto_download_row)
        self.cb_auto_download_row_layout.setSpacing(5)
        self.cb_auto_download_row_layout.setObjectName(u"cb_auto_download_row_layout")
        self.cb_auto_download_row_layout.setHorizontalSpacing(12)
        self.cb_auto_download_row_layout.setContentsMargins(0, 0, 0, 0)
        self.cb_auto_download_title = QLabel(self.cb_auto_download_row)
        self.cb_auto_download_title.setObjectName(u"cb_auto_download_title")
        self.cb_auto_download_title.setMinimumSize(QSize(0, 28))
        self.cb_auto_download_title.setMaximumSize(QSize(16777215, 28))
        self.cb_auto_download_title.setProperty(u"settingTitle", True)

        self.cb_auto_download_row_layout.addWidget(self.cb_auto_download_title, 0, 0, 1, 1)

        self.cb_auto_download = ToggleSwitch(self.cb_auto_download_row)
        self.cb_auto_download.setObjectName(u"cb_auto_download")
        self.cb_auto_download.setMinimumSize(QSize(44, 26))
        self.cb_auto_download.setMaximumSize(QSize(44, 26))
        self.cb_auto_download.setChecked(True)

        self.cb_auto_download_row_layout.addWidget(self.cb_auto_download, 0, 1, 1, 1, Qt.AlignmentFlag.AlignRight|Qt.AlignmentFlag.AlignVCenter)


        self.gb_updateLayout.addWidget(self.cb_auto_download_row)

        self.cb_auto_install_row = QWidget(self.gb_update)
        self.cb_auto_install_row.setObjectName(u"cb_auto_install_row")
        sizePolicy3.setHeightForWidth(self.cb_auto_install_row.sizePolicy().hasHeightForWidth())
        self.cb_auto_install_row.setSizePolicy(sizePolicy3)
        self.cb_auto_install_row_layout = QGridLayout(self.cb_auto_install_row)
        self.cb_auto_install_row_layout.setSpacing(5)
        self.cb_auto_install_row_layout.setObjectName(u"cb_auto_install_row_layout")
        self.cb_auto_install_row_layout.setHorizontalSpacing(12)
        self.cb_auto_install_row_layout.setContentsMargins(0, 0, 0, 0)
        self.cb_auto_install_title = QLabel(self.cb_auto_install_row)
        self.cb_auto_install_title.setObjectName(u"cb_auto_install_title")
        self.cb_auto_install_title.setMinimumSize(QSize(0, 28))
        self.cb_auto_install_title.setMaximumSize(QSize(16777215, 28))
        self.cb_auto_install_title.setProperty(u"settingTitle", True)

        self.cb_auto_install_row_layout.addWidget(self.cb_auto_install_title, 0, 0, 1, 1)

        self.cb_auto_install = ToggleSwitch(self.cb_auto_install_row)
        self.cb_auto_install.setObjectName(u"cb_auto_install")
        self.cb_auto_install.setMinimumSize(QSize(44, 26))
        self.cb_auto_install.setMaximumSize(QSize(44, 26))
        self.cb_auto_install.setChecked(True)

        self.cb_auto_install_row_layout.addWidget(self.cb_auto_install, 0, 1, 1, 1, Qt.AlignmentFlag.AlignRight|Qt.AlignmentFlag.AlignVCenter)


        self.gb_updateLayout.addWidget(self.cb_auto_install_row)


        self.aboutContentLayout.addWidget(self.gb_update)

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
        self.codeListsHeaderLayout = QHBoxLayout()
        self.codeListsHeaderLayout.setSpacing(6)
        self.codeListsHeaderLayout.setObjectName(u"codeListsHeaderLayout")
        self.codeListsHeaderLayout.setContentsMargins(0, 0, 0, 0)
        self.data_status_dot = StatusDot(self.gb_code_lists)
        self.data_status_dot.setObjectName(u"data_status_dot")
        self.data_status_dot.setMinimumSize(QSize(12, 12))
        self.data_status_dot.setMaximumSize(QSize(12, 12))

        self.codeListsHeaderLayout.addWidget(self.data_status_dot, 0, Qt.AlignmentFlag.AlignVCenter)

        self.label_data_state = QLabel(self.gb_code_lists)
        self.label_data_state.setObjectName(u"label_data_state")
        self.label_data_state.setMinimumSize(QSize(0, 28))
        self.label_data_state.setMaximumSize(QSize(16777215, 28))

        self.codeListsHeaderLayout.addWidget(self.label_data_state)

        self.codeListsHeaderSpacer = QSpacerItem(0, 0, QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Minimum)

        self.codeListsHeaderLayout.addItem(self.codeListsHeaderSpacer)

        self.btn_toggle_code_lists = QPushButton(self.gb_code_lists)
        self.btn_toggle_code_lists.setObjectName(u"btn_toggle_code_lists")
        self.btn_toggle_code_lists.setCheckable(True)
        self.btn_toggle_code_lists.setAutoDefault(False)
        self.btn_toggle_code_lists.setFlat(True)
        self.btn_toggle_code_lists.setMinimumSize(QSize(84, 28))
        self.btn_toggle_code_lists.setMaximumSize(QSize(84, 28))

        self.codeListsHeaderLayout.addWidget(self.btn_toggle_code_lists, 0, Qt.AlignmentFlag.AlignVCenter)


        self.gb_code_listsLayout.addLayout(self.codeListsHeaderLayout)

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
        self.label_about_info = QLabel(self.gb_about)
        self.label_about_info.setObjectName(u"label_about_info")
        self.label_about_info.setTextFormat(Qt.TextFormat.RichText)
        self.label_about_info.setAlignment(Qt.AlignmentFlag.AlignLeading|Qt.AlignmentFlag.AlignLeft|Qt.AlignmentFlag.AlignTop)
        self.label_about_info.setOpenExternalLinks(True)
        self.label_about_info.setMinimumSize(QSize(0, 0))
        self.label_about_info.setWordWrap(True)

        self.gb_aboutLayout.addWidget(self.label_about_info)


        self.aboutContentLayout.addWidget(self.gb_about)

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
        ___qlistwidgetitem1.setText(QCoreApplication.translate("SettingDialog", u"\u6570\u636e\u4e0e\u663e\u793a", None));
        ___qlistwidgetitem2 = self.settings_navigation.item(2)
        ___qlistwidgetitem2.setText(QCoreApplication.translate("SettingDialog", u"\u5916\u89c2", None));
        ___qlistwidgetitem3 = self.settings_navigation.item(3)
        ___qlistwidgetitem3.setText(QCoreApplication.translate("SettingDialog", u"\u5e38\u89c4", None));
        ___qlistwidgetitem4 = self.settings_navigation.item(4)
        ___qlistwidgetitem4.setText(QCoreApplication.translate("SettingDialog", u"\u5feb\u6377\u952e", None));
        ___qlistwidgetitem5 = self.settings_navigation.item(5)
        ___qlistwidgetitem5.setText(QCoreApplication.translate("SettingDialog", u"\u5173\u4e8e", None));
        self.settings_navigation.setSortingEnabled(__sortingEnabled)

#if QT_CONFIG(accessibility)
        self.settings_navigation.setAccessibleName(QCoreApplication.translate("SettingDialog", u"\u8bbe\u7f6e\u5206\u7c7b", None))
#endif // QT_CONFIG(accessibility)
        self.watchlist_title.setText(QCoreApplication.translate("SettingDialog", u"\u81ea\u9009\u5217\u8868", None))
#if QT_CONFIG(accessibility)
        self.watchlist_title.setAccessibleName(QCoreApplication.translate("SettingDialog", u"\u81ea\u9009\u5217\u8868\u8bbe\u7f6e", None))
#endif // QT_CONFIG(accessibility)
        self.btn_clear_watchlist.setText(QCoreApplication.translate("SettingDialog", u"\u6e05\u7a7a\u81ea\u9009\u5217\u8868", None))
#if QT_CONFIG(tooltip)
        self.btn_clear_watchlist.setToolTip(QCoreApplication.translate("SettingDialog", u"\u6e05\u9664\u6240\u6709\u81ea\u9009\u6761\u76ee\u3001\u6301\u4ed3\u53ca\u6210\u672c", None))
#endif // QT_CONFIG(tooltip)
        self.btn_add.setText(QCoreApplication.translate("SettingDialog", u"\u6dfb\u52a0", None))
        self.btn_del.setText(QCoreApplication.translate("SettingDialog", u"\u5220\u9664", None))
        self.btn_top.setText(QCoreApplication.translate("SettingDialog", u"\u7f6e\u9876", None))
        self.btn_clear_holdings.setText(QCoreApplication.translate("SettingDialog", u"\u6e05\u7a7a\u6301\u4ed3\u4fe1\u606f", None))
#if QT_CONFIG(tooltip)
        self.btn_clear_holdings.setToolTip(QCoreApplication.translate("SettingDialog", u"\u6e05\u9664\u6240\u6709\u81ea\u9009\u6761\u76ee\u7684\u6301\u4ed3\u6570\u91cf\u4e0e\u6210\u672c\u4ef7", None))
#endif // QT_CONFIG(tooltip)
        self.watchlist_summary_label.setText(QCoreApplication.translate("SettingDialog", u"\u6682\u65e0\u6301\u4ed3", None))
        self.data_title.setText(QCoreApplication.translate("SettingDialog", u"\u6570\u636e\u4e0e\u663e\u793a", None))
#if QT_CONFIG(accessibility)
        self.data_title.setAccessibleName(QCoreApplication.translate("SettingDialog", u"\u6570\u636e\u8bbe\u7f6e", None))
#endif // QT_CONFIG(accessibility)
        self.btn_reset_data.setText(QCoreApplication.translate("SettingDialog", u"\u6062\u590d\u9ed8\u8ba4\u663e\u793a", None))
#if QT_CONFIG(tooltip)
        self.btn_reset_data.setToolTip(QCoreApplication.translate("SettingDialog", u"\u6062\u590d\u884c\u60c5\u6570\u636e\u3001\u6307\u6807\u663e\u793a\u3001\u5e03\u5c40\u7ffb\u9875\u4e0e\u6307\u6807\u8bbe\u7f6e\u4e3a\u9ed8\u8ba4\u8bbe\u7f6e", None))
#endif // QT_CONFIG(tooltip)
        self.gb_data_setting.setTitle(QCoreApplication.translate("SettingDialog", u"\u884c\u60c5\u6570\u636e", None))
        self.label_interval.setText(QCoreApplication.translate("SettingDialog", u"\u6570\u636e\u5237\u65b0\u95f4\u9694", None))
        self.sb_interval.setSuffix(QCoreApplication.translate("SettingDialog", u" \u79d2", None))
        self.chart_enabled_title.setText(QCoreApplication.translate("SettingDialog", u"\u5141\u8bb8\u5355\u51fb\u6761\u76ee\u663e\u793a\u884c\u60c5\u56fe\u8868", None))
#if QT_CONFIG(tooltip)
        self.cb_chart_enabled.setToolTip(QCoreApplication.translate("SettingDialog", u"\u5f00\u542f\u540e\uff0c\u6d6e\u7a97\u3001\u83dc\u5355\u680f\u548c\u4efb\u52a1\u680f\u7684\u884c\u60c5\u6761\u76ee\u5747\u53ef\u5355\u51fb\u6253\u5f00\u56fe\u8868\u3002\u62d6\u52a8\u53ca\u53cc\u51fb\u9690\u85cf\u4fdd\u6301\u539f\u6709\u64cd\u4f5c\uff1b\u5173\u95ed\u540e\u4e0d\u8bf7\u6c42\u6216\u663e\u793a\u56fe\u8868\u3002", None))
#endif // QT_CONFIG(tooltip)
        self.cb_chart_enabled.setText(QCoreApplication.translate("SettingDialog", u"\u5141\u8bb8\u5355\u51fb\u6761\u76ee\u663e\u793a\u884c\u60c5\u56fe\u8868", None))
#if QT_CONFIG(accessibility)
        self.cb_chart_enabled.setAccessibleName(QCoreApplication.translate("SettingDialog", u"\u5141\u8bb8\u5355\u51fb\u6761\u76ee\u663e\u793a\u884c\u60c5\u56fe\u8868", None))
#endif // QT_CONFIG(accessibility)
        self.gb_data.setTitle(QCoreApplication.translate("SettingDialog", u"\u6307\u6807\u663e\u793a", None))
        self.float_metric_dir_row_title.setText(QCoreApplication.translate("SettingDialog", u"\u6307\u6807\u6392\u5217\u65b9\u5411", None))
        self.rb_metric_col.setText(QCoreApplication.translate("SettingDialog", u"\u6a2a\u5411", None))
        self.rb_metric_row.setText(QCoreApplication.translate("SettingDialog", u"\u7eb5\u5411", None))
        self.float_dual_align_row_title.setText(QCoreApplication.translate("SettingDialog", u"\u53cc\u884c\u5bf9\u9f50", None))
        self.rb_dual_align_left.setText(QCoreApplication.translate("SettingDialog", u"\u5de6\u5bf9\u9f50", None))
        self.rb_dual_align_center.setText(QCoreApplication.translate("SettingDialog", u"\u5c45\u4e2d", None))
        self.rb_dual_align_right.setText(QCoreApplication.translate("SettingDialog", u"\u53f3\u5bf9\u9f50", None))
        self.cb_head_title.setText(QCoreApplication.translate("SettingDialog", u"\u663e\u793a\u8868\u5934", None))
        self.cb_head.setText(QCoreApplication.translate("SettingDialog", u"\u663e\u793a\u8868\u5934", None))
#if QT_CONFIG(accessibility)
        self.cb_head.setAccessibleName(QCoreApplication.translate("SettingDialog", u"\u663e\u793a\u8868\u5934", None))
#endif // QT_CONFIG(accessibility)
#if QT_CONFIG(accessibility)
        self.cb_head.setAccessibleDescription(QCoreApplication.translate("SettingDialog", u"\u6307\u6807\u53cc\u884c\u663e\u793a\u6216\u77e9\u9635\u5e03\u5c40\u65f6\u4e0d\u652f\u6301\u8868\u5934\u663e\u793a", None))
#endif // QT_CONFIG(accessibility)
        self.cb_head_description.setText(QCoreApplication.translate("SettingDialog", u"\u6307\u6807\u53cc\u884c\u663e\u793a\u6216\u77e9\u9635\u5e03\u5c40\u65f6\u4e0d\u652f\u6301\u8868\u5934\u663e\u793a", None))
        self.gb_layout.setTitle(QCoreApplication.translate("SettingDialog", u"\u5e03\u5c40\u4e0e\u7ffb\u9875", None))
        self.bar_enabled_title.setText(QCoreApplication.translate("SettingDialog", u"\u5728\u4efb\u52a1\u680f\u4e2d\u663e\u793a\u884c\u60c5", None))
        self.bar_enabled.setText(QCoreApplication.translate("SettingDialog", u"\u5728\u4efb\u52a1\u680f\u4e2d\u663e\u793a\u884c\u60c5", None))
#if QT_CONFIG(accessibility)
        self.bar_enabled.setAccessibleName(QCoreApplication.translate("SettingDialog", u"\u5728\u4efb\u52a1\u680f\u4e2d\u663e\u793a\u884c\u60c5", None))
#endif // QT_CONFIG(accessibility)
        self.bar_dual_open_title.setText(QCoreApplication.translate("SettingDialog", u"\u5f00\u542f\u4efb\u52a1\u680f\u884c\u60c5\u65f6\u4fdd\u7559\u6d6e\u7a97", None))
        self.bar_dual_open.setText(QCoreApplication.translate("SettingDialog", u"\u5f00\u542f\u4efb\u52a1\u680f\u884c\u60c5\u65f6\u4fdd\u7559\u6d6e\u7a97", None))
#if QT_CONFIG(accessibility)
        self.bar_dual_open.setAccessibleName(QCoreApplication.translate("SettingDialog", u"\u5f00\u542f\u4efb\u52a1\u680f\u884c\u60c5\u65f6\u4fdd\u7559\u6d6e\u7a97", None))
#endif // QT_CONFIG(accessibility)
        self.float_layout_subgroup_title.setText(QCoreApplication.translate("SettingDialog", u"\u6d6e\u7a97\u5e03\u5c40", None))
        self.float_layout_row_title.setText(QCoreApplication.translate("SettingDialog", u"\u6392\u5217\u65b9\u5f0f", None))
        self.rb_layout_vertical.setText(QCoreApplication.translate("SettingDialog", u"\u7eb5\u5411", None))
        self.rb_layout_horizontal.setText(QCoreApplication.translate("SettingDialog", u"\u6a2a\u5411", None))
        self.rb_layout_matrix.setText(QCoreApplication.translate("SettingDialog", u"\u77e9\u9635", None))
        self.cb_float_limit_enabled_title.setText(QCoreApplication.translate("SettingDialog", u"\u9650\u5236\u663e\u793a\u6570\u91cf", None))
        self.cb_float_limit_enabled.setText(QCoreApplication.translate("SettingDialog", u"\u9650\u5236\u663e\u793a\u6570\u91cf", None))
#if QT_CONFIG(accessibility)
        self.cb_float_limit_enabled.setAccessibleName(QCoreApplication.translate("SettingDialog", u"\u9650\u5236\u663e\u793a\u6570\u91cf", None))
#endif // QT_CONFIG(accessibility)
#if QT_CONFIG(accessibility)
        self.cb_float_limit_enabled.setAccessibleDescription(QCoreApplication.translate("SettingDialog", u"\u9650\u5236\u663e\u793a\u6570\u91cf", None))
#endif // QT_CONFIG(accessibility)
        self.sb_float_max_items.setSuffix(QCoreApplication.translate("SettingDialog", u" \u53ea", None))
        self.matrix_dims_label.setText(QCoreApplication.translate("SettingDialog", u"\u77e9\u9635\u884c\u5217", None))
        self.sb_float_matrix_rows.setSuffix(QCoreApplication.translate("SettingDialog", u" \u884c", None))
        self.matrix_dims_x_label.setText(QCoreApplication.translate("SettingDialog", u"\u00d7", None))
        self.sb_float_matrix_cols.setSuffix(QCoreApplication.translate("SettingDialog", u" \u5217", None))
        self.float_matrix_order_row_title.setText(QCoreApplication.translate("SettingDialog", u"\u6392\u5217\u987a\u5e8f", None))
        self.rb_matrix_row_major.setText(QCoreApplication.translate("SettingDialog", u"\u884c\u4f18\u5148", None))
        self.rb_matrix_col_major.setText(QCoreApplication.translate("SettingDialog", u"\u5217\u4f18\u5148", None))
        self.taskbar_layout_subgroup_title.setText(QCoreApplication.translate("SettingDialog", u"\u4efb\u52a1\u680f\u884c\u60c5\u5e03\u5c40", None))
        self.taskbar_layout_row_title.setText(QCoreApplication.translate("SettingDialog", u"\u6392\u5217\u65b9\u5f0f", None))
        self.rb_taskbar_layout_vertical.setText(QCoreApplication.translate("SettingDialog", u"\u7eb5\u5411", None))
        self.rb_taskbar_layout_horizontal.setText(QCoreApplication.translate("SettingDialog", u"\u6a2a\u5411", None))
        self.rb_taskbar_layout_matrix.setText(QCoreApplication.translate("SettingDialog", u"\u77e9\u9635", None))
        self.taskbarLimitsLayout_label_0.setText(QCoreApplication.translate("SettingDialog", u"\u884c\u6570\u9650\u5236", None))
        self.taskbar_rows.setSuffix(QCoreApplication.translate("SettingDialog", u" \u884c", None))
        self.taskbar_max_items_title.setText(QCoreApplication.translate("SettingDialog", u"\u663e\u793a\u6570\u91cf", None))
        self.sb_taskbar_max_items.setSuffix(QCoreApplication.translate("SettingDialog", u" \u53ea", None))
        self.taskbar_matrix_dims_label.setText(QCoreApplication.translate("SettingDialog", u"\u77e9\u9635\u884c\u5217", None))
        self.sb_taskbar_matrix_rows.setSuffix(QCoreApplication.translate("SettingDialog", u" \u884c", None))
        self.taskbar_matrix_dims_x_label.setText(QCoreApplication.translate("SettingDialog", u"\u00d7", None))
        self.sb_taskbar_matrix_cols.setSuffix(QCoreApplication.translate("SettingDialog", u" \u5217", None))
        self.taskbar_matrix_order_row_title.setText(QCoreApplication.translate("SettingDialog", u"\u6392\u5217\u987a\u5e8f", None))
        self.rb_taskbar_matrix_row_major.setText(QCoreApplication.translate("SettingDialog", u"\u884c\u4f18\u5148", None))
        self.rb_taskbar_matrix_col_major.setText(QCoreApplication.translate("SettingDialog", u"\u5217\u4f18\u5148", None))
        self.menubar_max_items_title.setText(QCoreApplication.translate("SettingDialog", u"\u83dc\u5355\u680f\u663e\u793a\u6570\u91cf", None))
        self.menubar_max_items.setSuffix(QCoreApplication.translate("SettingDialog", u" \u53ea", None))
        self.cb_grid_title.setText(QCoreApplication.translate("SettingDialog", u"\u663e\u793a\u5206\u9694\u7ebf", None))
        self.cb_grid.setText(QCoreApplication.translate("SettingDialog", u"\u663e\u793a\u5206\u9694\u7ebf", None))
#if QT_CONFIG(accessibility)
        self.cb_grid.setAccessibleName(QCoreApplication.translate("SettingDialog", u"\u663e\u793a\u5206\u9694\u7ebf", None))
#endif // QT_CONFIG(accessibility)
#if QT_CONFIG(accessibility)
        self.cb_grid.setAccessibleDescription(QCoreApplication.translate("SettingDialog", u"\u6b63\u4ea4\u5355\u884c\u8868\u683c\u7ed8\u5236\u7f51\u683c\u7ebf\uff0c\u5176\u4f59\u6a21\u5f0f\u7ed8\u5236\u4e2a\u80a1\u5206\u9694\u7ebf\u3002", None))
#endif // QT_CONFIG(accessibility)
        self.float_paging_mode_label.setText(QCoreApplication.translate("SettingDialog", u"\u6d6e\u7a97\u7ffb\u9875\u65b9\u5f0f", None))
        self.rb_float_page_first.setText(QCoreApplication.translate("SettingDialog", u"\u4e0d\u7ffb\u9875", None))
        self.rb_float_page_manual.setText(QCoreApplication.translate("SettingDialog", u"\u624b\u52a8\u7ffb\u9875", None))
        self.rb_float_page_auto.setText(QCoreApplication.translate("SettingDialog", u"\u81ea\u52a8\u7ffb\u9875", None))
        self.menubar_paging_mode_label.setText(QCoreApplication.translate("SettingDialog", u"\u83dc\u5355\u680f\u7ffb\u9875\u65b9\u5f0f", None))
        self.rb_menubar_page_first.setText(QCoreApplication.translate("SettingDialog", u"\u4e0d\u7ffb\u9875", None))
        self.rb_menubar_page_manual.setText(QCoreApplication.translate("SettingDialog", u"\u624b\u52a8\u7ffb\u9875", None))
        self.rb_menubar_page_auto.setText(QCoreApplication.translate("SettingDialog", u"\u81ea\u52a8\u7ffb\u9875", None))
        self.taskbar_paging_mode_label.setText(QCoreApplication.translate("SettingDialog", u"\u4efb\u52a1\u680f\u7ffb\u9875\u65b9\u5f0f", None))
        self.rb_taskbar_page_first.setText(QCoreApplication.translate("SettingDialog", u"\u4e0d\u7ffb\u9875", None))
        self.rb_taskbar_page_manual.setText(QCoreApplication.translate("SettingDialog", u"\u624b\u52a8\u7ffb\u9875", None))
        self.rb_taskbar_page_auto.setText(QCoreApplication.translate("SettingDialog", u"\u81ea\u52a8\u7ffb\u9875", None))
        self.page_interval_label.setText(QCoreApplication.translate("SettingDialog", u"\u81ea\u52a8\u7ffb\u9875\u95f4\u9694", None))
        self.label_page_interval.setText(QCoreApplication.translate("SettingDialog", u"5 \u79d2", None))
        self.label_line_interval.setText(QCoreApplication.translate("SettingDialog", u"\u884c\u95f4\u8ddd", None))
        self.label_current_line_interval.setText(QCoreApplication.translate("SettingDialog", u"0 px", None))
        self.menubar_item_spacing_title.setText(QCoreApplication.translate("SettingDialog", u"\u5217\u95f4\u8ddd", None))
#if QT_CONFIG(tooltip)
        self.menubar_item_spacing.setToolTip(QCoreApplication.translate("SettingDialog", u"\u6d6e\u7a97\u3001\u4efb\u52a1\u680f\u4e0e\u83dc\u5355\u680f\u7684\u5217\u95f4\u8ddd\u4e0e\u9879\u95f4\u8ddd", None))
#endif // QT_CONFIG(tooltip)
        self.menubar_item_spacing_label.setText(QCoreApplication.translate("SettingDialog", u"4 px", None))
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
        self.menubar_size_title.setText(QCoreApplication.translate("SettingDialog", u"\u83dc\u5355\u680f\u6587\u5b57\u5927\u5c0f", None))
        self.menubar_font_size_label.setText(QCoreApplication.translate("SettingDialog", u"9 pt", None))
        self.taskbar_size_title.setText(QCoreApplication.translate("SettingDialog", u"\u4efb\u52a1\u680f\u6587\u5b57\u5927\u5c0f", None))
        self.taskbar_font_size_label.setText(QCoreApplication.translate("SettingDialog", u"8 pt", None))
        self.btn_fg_color_title.setText(QCoreApplication.translate("SettingDialog", u"\u6587\u5b57\u989c\u8272", None))
        self.btn_fg_color.setText(QCoreApplication.translate("SettingDialog", u"FFFFFF", None))
        self.menubar_color_caption.setText(QCoreApplication.translate("SettingDialog", u"\u83dc\u5355\u680f\u6587\u5b57\u989c\u8272", None))
        self.menubar_auto_color.setText(QCoreApplication.translate("SettingDialog", u"\u81ea\u52a8", None))
#if QT_CONFIG(accessibility)
        self.menubar_auto_color.setAccessibleName(QCoreApplication.translate("SettingDialog", u"\u83dc\u5355\u680f\u81ea\u52a8\u6587\u5b57\u989c\u8272", None))
#endif // QT_CONFIG(accessibility)
        self.btn_menubar_color.setText(QCoreApplication.translate("SettingDialog", u"FFFFFF", None))
        self.taskbar_color_caption.setText(QCoreApplication.translate("SettingDialog", u"\u4efb\u52a1\u680f\u6587\u5b57\u989c\u8272", None))
        self.taskbar_auto_color.setText(QCoreApplication.translate("SettingDialog", u"\u81ea\u52a8", None))
#if QT_CONFIG(accessibility)
        self.taskbar_auto_color.setAccessibleName(QCoreApplication.translate("SettingDialog", u"\u4efb\u52a1\u680f\u81ea\u52a8\u6587\u5b57\u989c\u8272", None))
#endif // QT_CONFIG(accessibility)
        self.btn_taskbar_color.setText(QCoreApplication.translate("SettingDialog", u"FFFFFF", None))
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
        self.taskbar_style_settings_layout_label_3.setText(QCoreApplication.translate("SettingDialog", u"\u4efb\u52a1\u680f\u884c\u60c5\u4e0d\u900f\u660e\u5ea6", None))
        self.taskbar_opacity_pct_label.setText(QCoreApplication.translate("SettingDialog", u"50%", None))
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
        self.general_title.setText(QCoreApplication.translate("SettingDialog", u"\u5e38\u89c4", None))
#if QT_CONFIG(accessibility)
        self.general_title.setAccessibleName(QCoreApplication.translate("SettingDialog", u"\u5e38\u89c4\u8bbe\u7f6e", None))
#endif // QT_CONFIG(accessibility)
        self.btn_reset_general.setText(QCoreApplication.translate("SettingDialog", u"\u6062\u590d\u9ed8\u8ba4\u914d\u7f6e", None))
#if QT_CONFIG(tooltip)
        self.btn_reset_general.setToolTip(QCoreApplication.translate("SettingDialog", u"\u6062\u590d\u7a0b\u5e8f\u3001\u7a97\u53e3\u884c\u4e3a\u4e0e\u81ea\u52a8\u9690\u85cf\u4e3a\u9ed8\u8ba4\u8bbe\u7f6e", None))
#endif // QT_CONFIG(tooltip)
        self.gb_app.setTitle(QCoreApplication.translate("SettingDialog", u"\u7a0b\u5e8f", None))
        self.cb_auto_start_title.setText(QCoreApplication.translate("SettingDialog", u"\u5f00\u673a\u542f\u52a8", None))
        self.cb_auto_start.setText(QCoreApplication.translate("SettingDialog", u"\u5f00\u673a\u542f\u52a8", None))
#if QT_CONFIG(accessibility)
        self.cb_auto_start.setAccessibleName(QCoreApplication.translate("SettingDialog", u"\u5f00\u673a\u542f\u52a8", None))
#endif // QT_CONFIG(accessibility)
#if QT_CONFIG(accessibility)
        self.cb_auto_start.setAccessibleDescription(QCoreApplication.translate("SettingDialog", u"\u767b\u5f55\u7cfb\u7edf\u540e\u81ea\u52a8\u542f\u52a8 StockWidget\u3002", None))
#endif // QT_CONFIG(accessibility)
        self.cb_show_dock_icon_title.setText(QCoreApplication.translate("SettingDialog", u"\u59cb\u7ec8\u663e\u793a\u7a0b\u5e8f\u575e\u56fe\u6807", None))
        self.cb_show_dock_icon.setText(QCoreApplication.translate("SettingDialog", u"\u59cb\u7ec8\u663e\u793a\u7a0b\u5e8f\u575e\u56fe\u6807", None))
#if QT_CONFIG(accessibility)
        self.cb_show_dock_icon.setAccessibleName(QCoreApplication.translate("SettingDialog", u"\u59cb\u7ec8\u663e\u793a\u7a0b\u5e8f\u575e\u56fe\u6807", None))
#endif // QT_CONFIG(accessibility)
#if QT_CONFIG(accessibility)
        self.cb_show_dock_icon.setAccessibleDescription(QCoreApplication.translate("SettingDialog", u"\u5f00\u542f\u540e\u5e38\u9a7b\u663e\u793a\u7a0b\u5e8f\u575e\u56fe\u6807\uff0c\u70b9\u51fb\u56fe\u6807\u53ef\u5207\u6362\u663e\u793a\u6216\u9690\u85cf\u884c\u60c5\u3002", None))
#endif // QT_CONFIG(accessibility)
        self.cb_hide_tray_icon_title.setText(QCoreApplication.translate("SettingDialog", u"\u9690\u85cf\u6258\u76d8\u56fe\u6807", None))
        self.cb_hide_tray_icon.setText(QCoreApplication.translate("SettingDialog", u"\u9690\u85cf\u6258\u76d8\u56fe\u6807", None))
#if QT_CONFIG(accessibility)
        self.cb_hide_tray_icon.setAccessibleName(QCoreApplication.translate("SettingDialog", u"\u9690\u85cf\u6258\u76d8\u56fe\u6807", None))
#endif // QT_CONFIG(accessibility)
        self.gb_fcn.setTitle(QCoreApplication.translate("SettingDialog", u"\u7a97\u53e3\u884c\u4e3a", None))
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
        self.taskbar_drag_enable_title.setText(QCoreApplication.translate("SettingDialog", u"\u62d6\u52a8\u6d6e\u7a97\u81f3\u4efb\u52a1\u680f\u542f\u7528\u4efb\u52a1\u680f\u884c\u60c5", None))
        self.taskbar_drag_enable.setText(QCoreApplication.translate("SettingDialog", u"\u62d6\u52a8\u6d6e\u7a97\u81f3\u4efb\u52a1\u680f\u542f\u7528\u4efb\u52a1\u680f\u884c\u60c5", None))
#if QT_CONFIG(accessibility)
        self.taskbar_drag_enable.setAccessibleName(QCoreApplication.translate("SettingDialog", u"\u62d6\u52a8\u6d6e\u7a97\u81f3\u4efb\u52a1\u680f\u542f\u7528\u4efb\u52a1\u680f\u884c\u60c5", None))
#endif // QT_CONFIG(accessibility)
        self.gb_scheduled_hide.setTitle(QCoreApplication.translate("SettingDialog", u"\u81ea\u52a8\u9690\u85cf", None))
        self.cb_hide_enabled_title.setText(QCoreApplication.translate("SettingDialog", u"\u81ea\u52a8\u9690\u85cf", None))
        self.label_hide_status.setText(QCoreApplication.translate("SettingDialog", u"\u7a0b\u5e8f\u672a\u542f\u7528\u81ea\u52a8\u9690\u85cf", None))
        self.cb_hide_enabled.setText(QCoreApplication.translate("SettingDialog", u"\u81ea\u52a8\u9690\u85cf", None))
#if QT_CONFIG(accessibility)
        self.cb_hide_enabled.setAccessibleName(QCoreApplication.translate("SettingDialog", u"\u81ea\u52a8\u9690\u85cf", None))
#endif // QT_CONFIG(accessibility)
#if QT_CONFIG(accessibility)
        self.cb_hide_enabled.setAccessibleDescription(QCoreApplication.translate("SettingDialog", u"\u7a0b\u5e8f\u672a\u542f\u7528\u81ea\u52a8\u9690\u85cf", None))
#endif // QT_CONFIG(accessibility)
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
        self.data_directory_choice_title.setText(QCoreApplication.translate("SettingDialog", u"\u914d\u7f6e\u4e0e\u81ea\u9009\u5217\u8868", None))
        self.data_directory_choice_description.setText(QCoreApplication.translate("SettingDialog", u"\u4fdd\u5b58\u8bbe\u7f6e\u3001\u81ea\u9009\u3001\u56fe\u6807\u3001\u9519\u8bef\u65e5\u5fd7\u548c\u66f4\u65b0\u5305\u3002\u66f4\u6539\u76ee\u5f55\u540e\u91cd\u542f\u751f\u6548\u3002", None))
        self.btn_data_directory.setText(QCoreApplication.translate("SettingDialog", u"\u66f4\u6539\u76ee\u5f55\u2026", None))
        self.cache_directory_choice_title.setText(QCoreApplication.translate("SettingDialog", u"\u884c\u60c5\u7f13\u5b58", None))
        self.cache_directory_choice_description.setText(QCoreApplication.translate("SettingDialog", u"\u4ee3\u7801\u5217\u8868\u548c\u5386\u53f2\u884c\u60c5\u9ed8\u8ba4\u8ddf\u968f\u914d\u7f6e\u76ee\u5f55\uff0c\u4e5f\u53ef\u72ec\u7acb\u5b58\u653e\u3002", None))
        self.btn_follow_data_directory.setText(QCoreApplication.translate("SettingDialog", u"\u8ddf\u968f\u914d\u7f6e", None))
        self.btn_cache_directory.setText(QCoreApplication.translate("SettingDialog", u"\u66f4\u6539\u7f13\u5b58\u2026", None))
        self.data_directory_status.setText("")
        self.btn_open_cache_dir.setText(QCoreApplication.translate("SettingDialog", u"\u6253\u5f00\u6570\u636e\u76ee\u5f55", None))
        self.btn_clear_cache.setText(QCoreApplication.translate("SettingDialog", u"\u6e05\u7406\u7f13\u5b58", None))
#if QT_CONFIG(tooltip)
        self.btn_clear_cache.setToolTip(QCoreApplication.translate("SettingDialog", u"\u6e05\u9664\u5206\u65f6\u3001K \u7ebf\u548c\u8d22\u52a1\u8d44\u6599\u7684\u7f13\u5b58\uff0c\u4ee5\u53ca\u672c\u5730\u9519\u8bef\u65e5\u5fd7\u3002", None))
#endif // QT_CONFIG(tooltip)
        self.cache_size_label.setText(QCoreApplication.translate("SettingDialog", u"0 B", None))
#if QT_CONFIG(accessibility)
        self.cache_size_label.setAccessibleName(QCoreApplication.translate("SettingDialog", u"\u7f13\u5b58\u548c\u65e5\u5fd7\u5927\u5c0f", None))
#endif // QT_CONFIG(accessibility)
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
        self.cb_hotkey_chart_close.setText(QCoreApplication.translate("SettingDialog", u"\u6253\u5f00 / \u5173\u95ed\u56fe\u8868\u6d6e\u7a97", None))
        self.cb_hotkey_chart_pin.setText(QCoreApplication.translate("SettingDialog", u"\u56fa\u5b9a / \u53d6\u6d88\u56fa\u5b9a\u56fe\u8868\u6d6e\u7a97", None))
        self.cb_hotkey_market_overview.setText(QCoreApplication.translate("SettingDialog", u"\u6253\u5f00\u5927\u76d8\u603b\u89c8", None))
        self.cb_hotkey_settings.setText(QCoreApplication.translate("SettingDialog", u"\u6253\u5f00\u8bbe\u7f6e\u7a97\u53e3", None))
        self.gb_chart_shortcuts.setTitle(QCoreApplication.translate("SettingDialog", u"\u56fe\u8868\u6d6e\u7a97\u5feb\u6377\u952e", None))
        self.cb_chart_shortcut_prev_stock.setText(QCoreApplication.translate("SettingDialog", u"\u4e0a\u4e00\u53ea\u81ea\u9009", None))
        self.cb_chart_shortcut_next_stock.setText(QCoreApplication.translate("SettingDialog", u"\u4e0b\u4e00\u53ea\u81ea\u9009", None))
        self.cb_chart_shortcut_intraday.setText(QCoreApplication.translate("SettingDialog", u"\u5206\u65f6", None))
        self.cb_chart_shortcut_five_day.setText(QCoreApplication.translate("SettingDialog", u"5\u65e5", None))
        self.cb_chart_shortcut_daily.setText(QCoreApplication.translate("SettingDialog", u"\u65e5K", None))
        self.cb_chart_shortcut_weekly.setText(QCoreApplication.translate("SettingDialog", u"\u5468K", None))
        self.cb_chart_shortcut_monthly.setText(QCoreApplication.translate("SettingDialog", u"\u6708K", None))
        self.cb_chart_shortcut_volume.setText(QCoreApplication.translate("SettingDialog", u"\u6210\u4ea4\u91cf", None))
        self.cb_chart_shortcut_order_book.setText(QCoreApplication.translate("SettingDialog", u"\u4e94\u6863 / \u6da8\u8dcc\u5206\u5e03", None))
        self.cb_chart_shortcut_details.setText(QCoreApplication.translate("SettingDialog", u"\u663e\u793a\u6570\u636e", None))
        self.cb_chart_shortcut_overview.setText(QCoreApplication.translate("SettingDialog", u"\u5927\u76d8\u603b\u89c8", None))
        self.cb_chart_shortcut_pin.setText(QCoreApplication.translate("SettingDialog", u"\u56fa\u5b9a / \u53d6\u6d88\u56fa\u5b9a", None))
        self.cb_chart_shortcut_close.setText(QCoreApplication.translate("SettingDialog", u"\u5173\u95ed\u56fe\u8868", None))
        self.about_title.setText(QCoreApplication.translate("SettingDialog", u"\u5173\u4e8e", None))
#if QT_CONFIG(accessibility)
        self.about_title.setAccessibleName(QCoreApplication.translate("SettingDialog", u"\u5173\u4e8e\u8bbe\u7f6e", None))
#endif // QT_CONFIG(accessibility)
        self.btn_reset_settings.setText(QCoreApplication.translate("SettingDialog", u"\u6e05\u7a7a\u6240\u6709\u8bbe\u7f6e", None))
#if QT_CONFIG(tooltip)
        self.btn_reset_settings.setToolTip(QCoreApplication.translate("SettingDialog", u"\u6e05\u7a7a\u6240\u6709\u9875\u9762\u914d\u7f6e\u3001\u81ea\u9009\u5217\u8868\u5e76\u91cd\u7f6e\u6d6e\u7a97\u4f4d\u7f6e", None))
#endif // QT_CONFIG(tooltip)
        self.gb_update.setTitle(QCoreApplication.translate("SettingDialog", u"\u66f4\u65b0", None))
        self.label_version_state.setText(QCoreApplication.translate("SettingDialog", u"\u5f53\u524d\u7248\u672c", None))
        self.btn_manual_download.setText(QCoreApplication.translate("SettingDialog", u"\u624b\u52a8\u4e0b\u8f7d", None))
        self.btn_check_update.setText(QCoreApplication.translate("SettingDialog", u"\u68c0\u67e5\u66f4\u65b0", None))
        self.label_latest_version.setText("")
#if QT_CONFIG(accessibility)
        self.update_progress.setAccessibleName(QCoreApplication.translate("SettingDialog", u"\u4e0b\u8f7d\u8fdb\u5ea6", None))
#endif // QT_CONFIG(accessibility)
        self.label_update_status.setText("")
        self.btn_update_action.setText(QCoreApplication.translate("SettingDialog", u"\u4e0b\u8f7d\u66f4\u65b0", None))
        self.update_channel_title.setText(QCoreApplication.translate("SettingDialog", u"\u68c0\u67e5\u8303\u56f4", None))
        self.rb_update_stable.setText(QCoreApplication.translate("SettingDialog", u"\u7a33\u5b9a\u7248", None))
#if QT_CONFIG(tooltip)
        self.rb_update_stable.setToolTip(QCoreApplication.translate("SettingDialog", u"\u4ec5\u68c0\u67e5\u6b63\u5f0f\u53d1\u5e03\u7684\u7a33\u5b9a\u7248\u672c", None))
#endif // QT_CONFIG(tooltip)
        self.rb_update_development.setText(QCoreApplication.translate("SettingDialog", u"\u5f00\u53d1\u7248", None))
#if QT_CONFIG(tooltip)
        self.rb_update_development.setToolTip(QCoreApplication.translate("SettingDialog", u"\u540c\u65f6\u68c0\u67e5\u7a33\u5b9a\u7248\u548c\u9884\u53d1\u5e03\u7248", None))
#endif // QT_CONFIG(tooltip)
        self.cb_auto_download_title.setText(QCoreApplication.translate("SettingDialog", u"\u81ea\u52a8\u4e0b\u8f7d\u66f4\u65b0", None))
        self.cb_auto_download.setText(QCoreApplication.translate("SettingDialog", u"\u81ea\u52a8\u4e0b\u8f7d\u66f4\u65b0", None))
#if QT_CONFIG(accessibility)
        self.cb_auto_download.setAccessibleName(QCoreApplication.translate("SettingDialog", u"\u81ea\u52a8\u4e0b\u8f7d\u66f4\u65b0", None))
#endif // QT_CONFIG(accessibility)
        self.cb_auto_install_title.setText(QCoreApplication.translate("SettingDialog", u"\u81ea\u52a8\u5b89\u88c5\u66f4\u65b0", None))
        self.cb_auto_install.setText(QCoreApplication.translate("SettingDialog", u"\u81ea\u52a8\u5b89\u88c5\u66f4\u65b0", None))
#if QT_CONFIG(accessibility)
        self.cb_auto_install.setAccessibleName(QCoreApplication.translate("SettingDialog", u"\u81ea\u52a8\u5b89\u88c5\u66f4\u65b0", None))
#endif // QT_CONFIG(accessibility)
        self.gb_code_lists.setTitle(QCoreApplication.translate("SettingDialog", u"\u8bc1\u5238\u6570\u636e", None))
        self.label_data_state.setText(QCoreApplication.translate("SettingDialog", u"\u5e02\u573a\u4ee3\u7801\u6570\u636e", None))
        self.btn_toggle_code_lists.setText(QCoreApplication.translate("SettingDialog", u"\u5c55\u5f00\u8be6\u60c5", None))
        ___qtablewidgetitem = self.table_code_lists.horizontalHeaderItem(0)
        ___qtablewidgetitem.setText(QCoreApplication.translate("SettingDialog", u"\u7c7b\u522b", None));
        ___qtablewidgetitem1 = self.table_code_lists.horizontalHeaderItem(1)
        ___qtablewidgetitem1.setText(QCoreApplication.translate("SettingDialog", u"\u8bc1\u5238\u6570\u91cf", None));
        ___qtablewidgetitem2 = self.table_code_lists.horizontalHeaderItem(2)
        ___qtablewidgetitem2.setText(QCoreApplication.translate("SettingDialog", u"\u66f4\u65b0\u65f6\u95f4", None));
        self.gb_about.setTitle(QCoreApplication.translate("SettingDialog", u"\u8f6f\u4ef6\u4fe1\u606f", None))
        self.label_about_info.setText("")
    # retranslateUi
