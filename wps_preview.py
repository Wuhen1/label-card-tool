# -*- coding: utf-8 -*-
"""成品预览：按用户偏好直接用本机 WPS 表格（et.exe）打开，不走网页/内置预览。

仅负责「打开看效果」，不修改 xlsx 内容；找不到 WPS 时返回 False 由调用方提示。
"""
from __future__ import annotations

import os
import subprocess
from pathlib import Path
from typing import Optional

import winreg


def find_wps_et() -> Optional[Path]:
    """定位 WPS 表格可执行文件：注册表 App Paths 优先，其次常见安装目录。"""
    registry_fallback: Optional[Path] = None
    for hive in (winreg.HKEY_CURRENT_USER, winreg.HKEY_LOCAL_MACHINE):
        try:
            key = winreg.OpenKey(
                hive, r"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\et.exe")
            with key:
                val, _ = winreg.QueryValueEx(key, "")
                p = Path(val.strip('"'))
                if p.is_file():
                    # 部分 WPS 版本把 et.exe 的 App Paths 指向 wps.exe 综合入口，
                    # 优先取同目录真正的表格组件 et.exe
                    et = p.with_name("et.exe")
                    if et.is_file():
                        return et
                    if registry_fallback is None:
                        registry_fallback = p
        except OSError:
            pass

    pf = os.environ.get("ProgramFiles", r"C:\Program Files")
    pf86 = os.environ.get("ProgramFiles(x86)", r"C:\Program Files (x86)")
    la = os.environ.get("LOCALAPPDATA", "")
    roots = [Path(pf) / "Kingsoft", Path(pf86) / "Kingsoft"]
    if la:
        roots.append(Path(la) / "Kingsoft")
    found: list[Path] = []
    for root in roots:
        if not root.is_dir():
            continue
        try:
            found.extend(root.glob("WPS Office/*/office6/et.exe"))
            found.extend(root.glob("office6/et.exe"))
        except OSError:
            pass
    if found:
        # 目录名带版本号，取最新（字典序最大）的一个
        return sorted(found, key=lambda p: str(p))[-1]
    return registry_fallback


def _configured_wps() -> Optional[Path]:
    """任务配置.json 的 wps_exe 字段（可选，留空自动查找）。"""
    try:
        import config
        raw = str(config.load_task_config().get("wps_exe") or "").strip().strip('"')
        p = Path(raw) if raw else None
        if p is not None and p.is_file():
            return p
    except Exception:
        pass
    return None


def wps_launch_command(path) -> Optional[list]:
    """按 WPS 官方 .xlsx 关联命令（wps.exe /prometheus /et "%1"）拼启动参数。

    WPS 12.1 为单入口架构，直接 `et.exe 文件` 不会打开窗口，必须走 wps.exe 带 /et。
    """
    target = Path(path).resolve()  # 必须绝对路径：WPS 单实例进程不共享调用方 cwd
    if not target.is_file():
        return None
    configured = _configured_wps()
    if configured is not None:
        if configured.name.lower() == "wps.exe":
            return [str(configured), "/prometheus", "/et", str(target)]
        return [str(configured), str(target)]
    et = find_wps_et()
    if et is None:
        return None
    wps = et.with_name("wps.exe")
    if wps.is_file():
        return [str(wps), "/prometheus", "/et", str(target)]
    return [str(et), str(target)]


def _xlsx_associated_to_wps() -> bool:
    """当前 .xlsx 的文件关联是否指向 WPS（Kingsoft）。"""
    try:
        with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, r".xlsx") as k:
            prog, _ = winreg.QueryValueEx(k, "")
        with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT,
                            str(prog) + r"\shell\open\command") as k:
            cmd, _ = winreg.QueryValueEx(k, "")
        low = str(cmd).lower()
        return "kingsoft" in low or "wps" in low
    except OSError:
        return False


def open_in_wps(path) -> bool:
    """用 WPS 表格打开成品 xlsx；成功返回 True，未安装 WPS 返回 False。

    系统 .xlsx 关联为 WPS 时优先走 ShellExecute（os.startfile），与双击文件等价，
    已有 WPS 实例时也能在新标签打开并切到前台；否则兜底直接调用 WPS /et 命令。
    """
    target = Path(path).resolve()
    if not target.is_file():
        return False
    if _xlsx_associated_to_wps():
        try:
            os.startfile(str(target))  # noqa: S606 - Windows 专用，按文件关联打开
            return True
        except OSError:
            pass
    cmd = wps_launch_command(target)
    if cmd is None:
        return False
    try:
        subprocess.Popen(cmd, close_fds=True)
        return True
    except OSError:
        return False
