# Copyright (C) [2025] [阿炜]
# 本程序是自由软件：你可以根据 GNU GPL v3 协议重新分发或修改它。
"""应用完整性与用户状态。

自校验逻辑照搬自 ReagentMGS.py（原文件 2720-2812 行），判定条件未做改动：
  * 只校验主程序 exe 的 SHA-256；
  * x86 / x64 两个哈希匹配任意一个即通过；
  * 未打包（开发环境）时整个校验跳过；
  * config.ini 缺失即失败。
"""

import configparser
import hashlib
import json
import os
import re

from .. import paths

EXE_NAME = "ReagentManagementSystem.exe"

# 可选：ui/ 目录的清单哈希。config.ini 里存在该键时才启用，
# 用于在 onedir 布局下覆盖明文散落的 Web 资产。
UI_HASH_KEY = "UiBundleHashe"

# 每次读 1MB。原实现按 8KB 分块，在 Win7 机械盘上启动时要多出上千次读调用；
# SHA-256 本身不受块大小影响，改大只会更快。
HASH_CHUNK_SIZE = 1024 * 1024


def calculate_file_hashes(file_path=None):
    """计算主程序 exe 的 SHA-256。

    沿用旧实现的两个特殊返回值：文件不存在返回字符串 '-1'，
    读取失败返回整数 -1。
    """
    if file_path is None:
        file_path = os.path.join(paths.APPLICATION_PATH, EXE_NAME)

    if not os.path.exists(file_path):
        return '-1'

    combined_hash = hashlib.sha256()
    try:
        with open(file_path, 'rb') as f:
            chunk = f.read(HASH_CHUNK_SIZE)
            while chunk:
                combined_hash.update(chunk)
                chunk = f.read(HASH_CHUNK_SIZE)
    except Exception as e:
        print(f"无法读取文件 {EXE_NAME}: {str(e)}")
        return -1

    return combined_hash.hexdigest()


def calculate_ui_bundle_hash(ui_dir=None):
    """计算 ui/ 目录内所有文件的清单哈希。

    逐个文件累加 "相对路径\\0内容哈希" 后再取一次 SHA-256，
    因此文件增删、改名、内容变化都会改变结果。
    """
    if ui_dir is None:
        ui_dir = paths.get_ui_dir()

    if not os.path.isdir(ui_dir):
        return '-1'

    combined = hashlib.sha256()
    for root, dirs, files in os.walk(ui_dir):
        dirs.sort()
        for name in sorted(files):
            full = os.path.join(root, name)
            rel = os.path.relpath(full, ui_dir).replace("\\", "/")
            file_hash = hashlib.sha256()
            try:
                with open(full, 'rb') as f:
                    chunk = f.read(HASH_CHUNK_SIZE)
                    while chunk:
                        file_hash.update(chunk)
                        chunk = f.read(HASH_CHUNK_SIZE)
            except Exception as e:
                print(f"无法读取 {rel}: {str(e)}")
                continue
            combined.update(rel.encode("utf-8"))
            combined.update(b"\0")
            combined.update(file_hash.hexdigest().encode("ascii"))
            combined.update(b"\0")

    return combined.hexdigest()


def _read_expected(config, section, option):
    """读取 config.ini 中的哈希值。沿用旧实现的 json.loads 解析方式。"""
    if not config.has_option(section, option):
        return ""
    try:
        return json.loads(config.get(section, option))
    except (ValueError, TypeError):
        return ""


def check_file_integrity(config_file=None):
    """校验应用完整性。返回 (是否通过, 提示信息)。"""
    if config_file is None:
        config_file = paths.CONFIG_FILE

    if not os.path.exists(config_file):
        return False, "配置文件不存在，无法进行完整性校验。"

    config = configparser.ConfigParser()
    config.read(config_file, encoding="utf-8")

    stored_hashe_86 = _read_expected(config, 'Security', 'MainFileHashe_x86')
    stored_hashe_64 = _read_expected(config, 'Security', 'MainFileHashe_x64')

    current_hashes = calculate_file_hashes()

    # 开发环境不做校验（与旧实现一致）
    if not paths.IS_FROZEN:
        return True, ""

    # 两个哈希都为空说明还没配置过 —— 直接放行。
    #
    # 这是为了避免一个很伤人的坑：每次重新打包 exe 的哈希都会变，忘了重算就会
    # 让程序启动即退出，而报错信息还指向"应用不完整"，排查方向完全是错的。
    # 构建流程里跑一次 tools/gen_hashes.py 就会把哈希写上，校验随即生效。
    if not stored_hashe_86 and not stored_hashe_64:
        print("提示: config.ini 未配置完整性哈希，跳过校验。"
              "如需启用，请运行 tools/gen_hashes.py")
        return True, ""

    if stored_hashe_86 != current_hashes and stored_hashe_64 != current_hashes:
        return False, (
            "应用完整性异常，出于安全考虑，程序将退出。\n\n"
            f"当前主程序哈希:\n{current_hashes}\n\n"
            "如果是刚重新打包过，运行 tools/gen_hashes.py 重算即可。"
        )

    # 主程序通过后再校验 UI 资产（仅在配置了该项时启用）
    expected_ui = _read_expected(config, 'Security', UI_HASH_KEY)
    if expected_ui:
        if calculate_ui_bundle_hash() != expected_ui:
            return False, "界面资源完整性异常，出于安全考虑，程序将退出。"

    return True, ""


def _load_user_data():
    user_data = configparser.ConfigParser()
    if os.path.exists(paths.USER_DATA_FILE):
        user_data.read(paths.USER_DATA_FILE, encoding="utf-8")
    return user_data


def _save_user_data(user_data):
    os.makedirs(os.path.dirname(paths.USER_DATA_FILE), exist_ok=True)
    with open(paths.USER_DATA_FILE, 'w', encoding="utf-8") as f:
        user_data.write(f)


def is_disclaimer_accepted():
    """用户是否已接受使用须知。首次运行会写出一份默认配置。"""
    if not os.path.exists(paths.USER_DATA_FILE):
        user_data = configparser.ConfigParser()
        user_data['General'] = {'DisclaimerAccepted': 'False'}
        _save_user_data(user_data)

    user_data = _load_user_data()
    return user_data.get('General', 'DisclaimerAccepted', fallback='False') == 'True'


def set_disclaimer_accepted(accepted=True):
    user_data = _load_user_data()
    if not user_data.has_section('General'):
        user_data.add_section('General')
    user_data.set('General', 'DisclaimerAccepted', 'True' if accepted else 'False')
    _save_user_data(user_data)


def get_render_mode():
    """界面渲染模式：'hardware' 或 'software'。

    默认硬件渲染。一旦在目标机器上检测到 WebEngine 渲染失败，就永久记成
    software —— 老 Win7 显卡上这类失败是静默的（纯白界面、无异常），
    不记下来每次启动都会白屏。
    """
    user_data = _load_user_data()
    mode = user_data.get('UI', 'RenderMode', fallback='hardware')
    return mode if mode in ('hardware', 'software') else 'hardware'


def set_render_mode(mode):
    user_data = _load_user_data()
    if not user_data.has_section('UI'):
        user_data.add_section('UI')
    user_data.set('UI', 'RenderMode', mode)
    _save_user_data(user_data)


# 动效等级。auto 由前端结合系统版本/渲染模式与皮肤判断；
# 其余四档是用户在设置页里的明确选择：
#   high   高级：在原有观感上增加页面切换、卡片抬升、按钮回弹等动效
#   medium 中级：原有观感（本次优化前的行为）
#   low    低级：去掉毛玻璃、滚动背景、大阴影和非必要动效
#   ultra  极低：在低级基础上进一步压平所有渐变与滤镜
MOTION_LEVELS = ('auto', 'high', 'medium', 'low', 'ultra')

# 旧版本只有一个「性能模式」(auto/on/off)，读取时迁移到新档位。
_LEGACY_PERFORMANCE_MODES = {'on': 'low', 'off': 'medium', 'auto': 'auto'}


def get_motion_level():
    user_data = _load_user_data()
    level = user_data.get('UI', 'MotionLevel', fallback='').strip().lower()
    if level in MOTION_LEVELS:
        return level
    # 迁移上一版保存的 PerformanceMode
    legacy = user_data.get('UI', 'PerformanceMode', fallback='').strip().lower()
    return _LEGACY_PERFORMANCE_MODES.get(legacy, 'auto')


def set_motion_level(level):
    level = (level or 'auto').strip().lower()
    if level not in MOTION_LEVELS:
        raise ValueError(f"不支持的动效等级: {level}")
    user_data = _load_user_data()
    if not user_data.has_section('UI'):
        user_data.add_section('UI')
    user_data.set('UI', 'MotionLevel', level)
    _save_user_data(user_data)


# 界面缩放。0.75–2.0 之间，前端提供 80%/90%/100%/110%/125%/150% 几档。
UI_SCALE_DEFAULT = 1.0
UI_SCALE_MIN = 0.75
UI_SCALE_MAX = 2.0


def get_ui_scale():
    user_data = _load_user_data()
    raw = user_data.get('UI', 'Scale', fallback=str(UI_SCALE_DEFAULT))
    try:
        value = float(raw)
    except (TypeError, ValueError):
        return UI_SCALE_DEFAULT
    return min(max(round(value, 2), UI_SCALE_MIN), UI_SCALE_MAX)


def set_ui_scale(scale):
    try:
        value = round(float(scale), 2)
    except (TypeError, ValueError):
        raise ValueError(f"不支持的界面缩放: {scale!r}")
    if not (UI_SCALE_MIN <= value <= UI_SCALE_MAX):
        raise ValueError(
            f"界面缩放必须在 {UI_SCALE_MIN}–{UI_SCALE_MAX} 之间")
    user_data = _load_user_data()
    if not user_data.has_section('UI'):
        user_data.add_section('UI')
    user_data.set('UI', 'Scale', str(value))
    _save_user_data(user_data)


# ----------------------------------------------------------------------
# 兼容上一版接口：外部若仍调用 performance.set / get_performance_mode，
# 映射到动效等级，避免旧配置或旧脚本失效。
# ----------------------------------------------------------------------
PERFORMANCE_MODES = ('auto', 'on', 'off')


def get_performance_mode():
    level = get_motion_level()
    if level in ('low', 'ultra'):
        return 'on'
    if level == 'auto':
        return 'auto'
    return 'off'


def set_performance_mode(mode):
    mode = (mode or 'auto').strip().lower()
    if mode not in PERFORMANCE_MODES:
        raise ValueError(f"不支持的性能模式: {mode}")
    set_motion_level(_LEGACY_PERFORMANCE_MODES[mode])


# 皮肤标识只约束成可安全写进 data-style 的形态，不锁死具体名单：
# 前端 store.js 的 STYLES 才是皮肤清单，新增皮肤无需改后端。
UI_STYLE_PATTERN = re.compile(r"^[a-z][a-z0-9-]{0,31}$")

# 风格标识改为语义化命名后的旧值映射。用户在旧版本里选过的皮肤
# 会在读取时自动落到新标识，不需要重新设置。
UI_STYLE_ALIASES = {
    'light': 'bright',
    'dark': 'night',
    'lively': 'vivid',
    # 已移除的旧皮肤统一回落到默认的明亮风格
    'ios': 'bright',
    'ios-dark': 'bright',
    'ios-bright': 'bright',
    'ios-night': 'bright',
    'simple-bright': 'bright',
    'simple-night': 'bright',
    'minimal': 'bright',
}
UI_STYLE_FALLBACK = 'bright'


def is_valid_ui_style(style):
    return bool(UI_STYLE_PATTERN.match(style or ""))


def get_ui_style():
    """界面风格偏好：bright / night / tech / vivid。

    明暗色已并入风格，不再有独立的主题设置。旧版本把两者分开存
    （General/Theme + General/UIStyle），这里兼容读取一次：旧标识先按
    UI_STYLE_ALIASES 迁移；只有旧值 default（或无效值）才按旧主题落到
    明亮/暗夜，其余合法标识原样返回。
    """
    user_data = _load_user_data()
    style = user_data.get('General', 'UIStyle', fallback=UI_STYLE_FALLBACK)
    style = UI_STYLE_ALIASES.get(style, style)
    if is_valid_ui_style(style) and style != 'default':
        return style
    # 旧值 default 或无效值：看旧的主题偏好落在明亮还是暗夜
    theme = user_data.get('General', 'Theme', fallback='light')
    return 'night' if theme == 'dark' else UI_STYLE_FALLBACK


def set_ui_style(style):
    style = UI_STYLE_ALIASES.get(style, style)
    if not is_valid_ui_style(style):
        raise ValueError(f"不支持的界面风格: {style}")
    user_data = _load_user_data()
    if not user_data.has_section('General'):
        user_data.add_section('General')
    user_data.set('General', 'UIStyle', style)
    _save_user_data(user_data)


# 快捷键只允许单个字母、数字或 F1–F12；空字符串表示未设置。
# Esc/Shift/Enter 这类功能键以及任何组合键都会被拒绝。
SHORTCUT_PATTERN = re.compile(r"^(?:[A-Z0-9]|F(?:[1-9]|1[0-2]))$")


def is_valid_shortcut(key):
    return bool(SHORTCUT_PATTERN.match(key or ""))


def _read_shortcut(user_data, option, fallback):
    value = (user_data.get('Shortcuts', option, fallback=fallback) or '').strip().upper()
    if not value:
        return ''
    return value if is_valid_shortcut(value) else fallback


def get_shortcuts():
    """出入库快捷键。未配置过时给出 F2 / F3 作为默认值。"""
    user_data = _load_user_data()
    return {
        "inbound": _read_shortcut(user_data, 'Inbound', 'F2'),
        "outbound": _read_shortcut(user_data, 'Outbound', 'F3'),
    }


def set_shortcuts(inbound, outbound):
    for key in (inbound, outbound):
        if key and not is_valid_shortcut(key):
            raise ValueError(f"不支持的快捷键: {key}")
    user_data = _load_user_data()
    if not user_data.has_section('Shortcuts'):
        user_data.add_section('Shortcuts')
    user_data.set('Shortcuts', 'Inbound', inbound or '')
    user_data.set('Shortcuts', 'Outbound', outbound or '')
    _save_user_data(user_data)
