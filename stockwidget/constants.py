# -*- coding: utf-8 -*-
"""全局常量：应用名/版本、配置文件、市场代码列表文件与下载地址。"""

APP_NAME = "StockWidget"
APP_VERSION = "2.3.1"
APP_PRERELEASE = True  # 预发布用 True，正式发布用 False。签名清单与 Release 共用此值。
UPDATE_PUBLIC_KEY = "3b6697dbf076062c658f7f671827e8082be296353693236ab3d56764cb7819a3"
DEFAULT_APP_ICON = "Light_Classic"
CONFIG_FILE = "stock_widget_config.json"

# 分类代码列表（服务器更新到独立数据分支，客户端按状态清单整组同步）。
CODE_LIST_FILES = (
    "stock_sh.json",
    "stock_sz.json",
    "stock_bj.json",
    "fund_cn.json",
    "stock_hk.json",
    "stock_us.json",
    "index_cn.json",
    "index_global.json",
    "futures_sh.json",
)
CODE_LIST_LABELS = {
    "stock_sh.json": "沪市股票",
    "stock_sz.json": "深市股票",
    "stock_bj.json": "北交所股票",
    "fund_cn.json": "国内基金",
    "stock_hk.json": "港股",
    "stock_us.json": "美股",
    "index_cn.json": "国内指数",
    "index_global.json": "国际指数",
    "futures_sh.json": "上期所期货",
}
CODES_STATUS_FILE = "codes_update_status.json"
CODES_SOURCE_URLS = (
    "https://raw.githubusercontent.com/sbr0574/StockWidget/codes-data/resources/{name}",
    "https://raw.giteeusercontent.com/sbr0574/StockWidget/raw/codes-data/resources/{name}",
    "https://gitee.com/api/v5/repos/sbr0574/StockWidget/contents/resources/{name}?ref=codes-data",
)
