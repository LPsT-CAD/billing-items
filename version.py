# -*- coding: utf-8 -*-
"""版本號。發新版：改 APP_VERSION → 打包 → 發 GitHub Release → 更新版本公告（Gist）。"""
APP_VERSION = (2026, 12, 29, 2)
VERSION_TEXT = '.'.join(map(str, APP_VERSION))
REPO = 'LPsT-CAD/billing-items'
ASSET = 'billing-items.zip'
# 版本公告：version / date / notes / sha256，不用登入就讀得到
UPDATE_INFO_URL = 'https://gist.githubusercontent.com/yang91889/0078a6a8b19d420d20993bd539c31993/raw/billing-items-version.json'


def parse_version(text):
    try:
        return tuple(int(p) for p in str(text).strip().lstrip('v').split('.'))
    except ValueError:
        return None
