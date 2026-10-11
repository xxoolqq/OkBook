# -*- coding: utf-8 -*-
"""settings.py — 运行时配置（读取 settings.json，取代旧的 on_off.py）

所有可调参数放在 settings.json 中，修改后无需改代码、重新打包。

settings.json 位置
==================
- **开发态**：``src/settings.json``（与本文件同目录）
- **打包态**：``OkBook.exe`` 同目录的 ``settings.json``。首次运行时自动从
  包内模板释放一份到 exe 旁边，之后只读写该外部文件，便于用户随时修改。

读取失败（文件缺失 / JSON 非法 / 值类型不对）时自动回退默认值，
不会阻断程序启动。
"""

from __future__ import annotations

import json
import shutil
import sys
from pathlib import Path

SETTINGS_FILENAME = "settings.json"

# 默认配置（同时作为缺失键与非法值的回退）
DEFAULTS: dict[str, object] = {
    # docx → md：图片以 base64 data URI 内嵌（true）还是写出为 png 文件（false）
    "enable_typora_image_base64": True,
    # 关闭 base64 时图片写出目录；md → docx 时也作为图片查找兜底目录
    "image_path": r"D:\Data\TyporaImages",
    # 调试模式（详细日志）
    "debug_mode": False,
}

_BOOL_KEYS = {"enable_typora_image_base64", "debug_mode"}


def _external_path() -> Path:
    """settings.json 的外部读写路径（exe 同目录 / 源码同目录）。"""
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent / SETTINGS_FILENAME
    return Path(__file__).resolve().parent / SETTINGS_FILENAME


def _ensure_external_file(path: Path) -> None:
    """打包态首次运行：把包内默认 settings.json 释放到 exe 旁边。"""
    if path.exists() or not getattr(sys, "frozen", False):
        return
    meipass = getattr(sys, "_MEIPASS", None)
    template = Path(meipass) / SETTINGS_FILENAME if meipass else None
    try:
        if template is not None and template.exists():
            shutil.copyfile(template, path)
        else:
            path.write_text(
                json.dumps(DEFAULTS, ensure_ascii=False, indent=2) + "\n",
                encoding="utf-8")
    except OSError:
        # 无写权限时静默：后续 load 会回退默认值
        pass


def load_settings() -> dict[str, object]:
    """加载 settings.json，与默认值合并并校验类型。"""
    path = _external_path()
    _ensure_external_file(path)

    cfg: dict[str, object] = dict(DEFAULTS)
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
    except FileNotFoundError:
        return cfg
    except (OSError, json.JSONDecodeError) as e:
        print(f"! 读取 {path} 失败（{e}），已使用默认配置", file=sys.stderr)
        return cfg

    if not isinstance(data, dict):
        print(f"! {path} 内容不是 JSON 对象，已使用默认配置", file=sys.stderr)
        return cfg

    for key, default in DEFAULTS.items():
        val = data.get(key, default)
        if key in _BOOL_KEYS:
            val = val if isinstance(val, bool) else default
        else:
            val = val if isinstance(val, str) and val.strip() else default
        cfg[key] = val
    return cfg


_settings = load_settings()

# 兼容旧 on_off.py 的常量名（from settings import ... 即可直接替换）
Enable_Typora_Image_Base64: bool = bool(
    _settings["enable_typora_image_base64"])
Image_Path: str = str(_settings["image_path"])
DEBUG_MODE: bool = bool(_settings["debug_mode"])
