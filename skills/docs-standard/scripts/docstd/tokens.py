# -*- coding: utf-8 -*-
"""读取样式参数 tokens.yml 与项目配置 docs-standard.yml。"""
import os

import yaml

HERE = os.path.dirname(os.path.abspath(__file__))
SKILL_DIR = os.path.normpath(os.path.join(HERE, "..", ".."))
TOKENS_PATH = os.path.join(SKILL_DIR, "tokens.yml")
CONFIG_NAME = "docs-standard.yml"

CONFIG_DEFAULTS = {
    "system": "",            # 系统正式名称，封面用；留空取标题行里的名称
    "system_short": "",      # 系统短名，页眉与文档名称用；留空取标题行里的名称
    "project_code": "",      # 项目代号，文档编号与文件名的前缀
    "client": "",            # 委托方
    "vendor": "",            # 实施方
    "category": "软件类",    # 封面括号里的类别
    "secrecy": "内部资料  请勿外传",
    "forbidden_words": [],   # 交付文档里不得出现的词，逐项目配置
}


def load_tokens(path=None):
    with open(path or TOKENS_PATH, encoding="utf-8") as f:
        return yaml.safe_load(f)


def text_width_cm(tokens):
    """版心宽 = 纸宽减左右边距。"""
    p = tokens["page"]
    return round(p["width_cm"] - p["margin_left_cm"] - p["margin_right_cm"], 2)


def find_config(start):
    """从 start 所在目录逐级向上找项目配置，找不到返回 None。"""
    d = os.path.abspath(start if os.path.isdir(start) else os.path.dirname(start))
    while True:
        p = os.path.join(d, CONFIG_NAME)
        if os.path.isfile(p):
            return p
        parent = os.path.dirname(d)
        if parent == d:
            return None
        d = parent


def load_config(start=None, path=None):
    """项目配置：显式给路径优先，否则从 start 向上找；没有配置时全部取默认值。"""
    cfg = dict(CONFIG_DEFAULTS)
    path = path or (find_config(start) if start else None)
    if path:
        with open(path, encoding="utf-8") as f:
            data = yaml.safe_load(f) or {}
        unknown = sorted(set(data) - set(CONFIG_DEFAULTS))
        if unknown:
            raise ValueError("%s 里有不认识的配置项：%s" % (path, "、".join(unknown)))
        cfg.update(data)
    cfg["_path"] = path
    return cfg
