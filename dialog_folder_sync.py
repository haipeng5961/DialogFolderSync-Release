# -*- coding: utf-8 -*-
"""
DialogFolderSync - 轻量文件对话框目录跟随工具

作用：任意程序中弹出「打开 / 另存为 / 选择文件」对话框时，自动把对话框
定位到「最近打开的文件所在目录」或「最近浏览的资源管理器目录」。
等价于 Listary 的「文件对话框自动同步当前目录」这一项功能。

分发版：PyInstaller 打包为单个 exe，无 Python 依赖。
双击 exe 即自动安装到 %LOCALAPPDATA%\DialogFolderSync 并注册开机自启。
托盘右键可切换自启、卸载。
"""
from __future__ import annotations

import ctypes
import json
import os
import re
import shutil
import subprocess
import sys
import threading
import time
import traceback
from ctypes import byref, sizeof, wintypes

import pythoncom
import win32api
import win32com.client
import win32con
import win32event
import win32gui

APP_NAME = "DialogFolderSync"
RUN_KEY = r"Software\Microsoft\Windows\CurrentVersion\Run"


def is_frozen():
    return bool(getattr(sys, "frozen", False))


def user_data_dir():
    """打包版统一放在用户目录，保证任意电脑可写、可分发。"""
    if is_frozen():
        d = os.path.join(os.environ.get("LOCALAPPDATA", os.path.expanduser("~")), APP_NAME)
        os.makedirs(d, exist_ok=True)
        return d
    return os.path.dirname(os.path.abspath(__file__))


def installed_exe():
    return os.path.join(
        os.environ.get("LOCALAPPDATA", os.path.expanduser("~")),
        APP_NAME, APP_NAME + ".exe",
    )


APP_DIR = user_data_dir()
CONFIG_PATH = os.path.join(APP_DIR, "config.json")
LOG_PATH = os.path.join(APP_DIR, "debug.log")
STOP_FLAG = os.path.join(APP_DIR, "stop.flag")


def autorun_enabled():
    try:
        k = win32api.RegOpenKeyEx(win32con.HKEY_CURRENT_USER, RUN_KEY, 0, win32con.KEY_READ)
        try:
            win32api.RegQueryValueEx(k, APP_NAME)
            return True
        finally:
            win32api.RegCloseKey(k)
    except Exception:
        return False


def set_autorun(enable):
    k = win32api.RegOpenKeyEx(win32con.HKEY_CURRENT_USER, RUN_KEY, 0, win32con.KEY_SET_VALUE)
    try:
        if enable:
            win32api.RegSetValueEx(k, APP_NAME, 0, win32con.REG_SZ, '"%s"' % installed_exe())
        else:
            try:
                win32api.RegDeleteValue(k, APP_NAME)
            except Exception:
                pass
    finally:
        win32api.RegCloseKey(k)


def self_install():
    """双击 exe 时：若不在安装目录，复制自身、注册自启、启动副本。返回 True 表示原进程应退出。"""
    if not is_frozen():
        return False
    src = os.path.abspath(sys.executable)
    dst = os.path.abspath(installed_exe())
    if os.path.normcase(src) == os.path.normcase(dst):
        return False
    os.makedirs(os.path.dirname(dst), exist_ok=True)
    try:
        shutil.copy2(src, dst)
    except Exception:
        pass  # 目标进程正在运行时无法覆盖，直接复用已安装副本
    set_autorun(True)
    subprocess.Popen([dst], close_fds=True)
    return True


def self_uninstall():
    """取消自启并安排进程退出后删除安装目录。"""
    set_autorun(False)
    bat = os.path.join(os.environ.get("TEMP", APP_DIR), APP_NAME + "_uninstall.bat")
    try:
        with open(bat, "w", encoding="mbcs") as f:
            f.write("@echo off\r\n")
            f.write("ping -n 4 127.0.0.1 >nul\r\n")
            f.write('del /F /Q "%s" >nul 2>&1\r\n' % installed_exe())
            f.write('rmdir /Q "%s" >nul 2>&1\r\n' % os.path.dirname(installed_exe()))
            f.write('del /F /Q "%%~f0" >nul 2>&1\r\n')
        subprocess.Popen(["cmd", "/c", bat], close_fds=True,
                         creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0x08000000))
    except Exception:
        pass

DEFAULT_CONFIG = {
    "enabled": True,
    "poll_ms": 300,
    "min_interval_ms": 800,
    "sync_on_focus": True,
    "dialog_settle_ms": 700,
    "source": "auto",                 # auto / explorer / recent
    "nav_method": "filename",         # filename(写文件名框,推荐) / address(Ctrl+L)
    "debug_log": False,
    "extra_title_patterns": [],
}

DEBUG = False
FORCE_DEBUG = False


def log(msg):
    if not DEBUG:
        return
    try:
        with open(LOG_PATH, "a", encoding="utf-8") as f:
            f.write(time.strftime("%H:%M:%S") + "  " + str(msg) + "\n")
    except Exception:
        pass


class Config:
    def __init__(self):
        self.data = dict(DEFAULT_CONFIG)
        self.mtime = 0
        self.reload(force=True)

    def reload(self, force=False):
        global DEBUG
        try:
            m = os.path.getmtime(CONFIG_PATH)
        except FileNotFoundError:
            try:
                with open(CONFIG_PATH, "w", encoding="utf-8") as f:
                    json.dump(DEFAULT_CONFIG, f, ensure_ascii=False, indent=2)
                m = os.path.getmtime(CONFIG_PATH)
            except Exception:
                return False
        except Exception:
            return False
        if not force and m == self.mtime:
            return False
        self.mtime = m
        try:
            with open(CONFIG_PATH, encoding="utf-8") as f:
                user = json.load(f)
            if isinstance(user, dict):
                self.data = dict(DEFAULT_CONFIG)
                self.data.update(user)
        except Exception as e:
            log("config parse error: %s" % e)
        DEBUG = FORCE_DEBUG or bool(self.data.get("debug_log", False))
        return True

    def get(self, key, default=None):
        return self.data.get(key, default)


# ---------------- Unicode 键盘输入（无需剪贴板，中文路径可用） ----------------
INPUT_KEYBOARD = 1
KEYEVENTF_UNICODE = 0x0004
KEYEVENTF_KEYUP = 0x0002


class KEYBDINPUT(ctypes.Structure):
    _fields_ = [
        ("wVk", wintypes.WORD),
        ("wScan", wintypes.WORD),
        ("dwFlags", wintypes.DWORD),
        ("time", wintypes.DWORD),
        ("dwExtraInfo", ctypes.c_void_p),
    ]


class MOUSEINPUT(ctypes.Structure):
    _fields_ = [
        ("dx", wintypes.LONG), ("dy", wintypes.LONG),
        ("mouseData", wintypes.DWORD), ("dwFlags", wintypes.DWORD),
        ("time", wintypes.DWORD), ("dwExtraInfo", ctypes.c_void_p),
    ]


class HARDWAREINPUT(ctypes.Structure):
    _fields_ = [("uMsg", wintypes.DWORD),
                ("wParamL", wintypes.WORD),
                ("wParamH", wintypes.WORD)]


class INPUTUNION(ctypes.Union):
    _fields_ = [("mi", MOUSEINPUT), ("ki", KEYBDINPUT), ("hi", HARDWAREINPUT)]


class INPUT(ctypes.Structure):
    _fields_ = [("type", wintypes.DWORD), ("u", INPUTUNION)]


_user32 = ctypes.windll.user32
_user32.SendInput.argtypes = [wintypes.UINT, ctypes.POINTER(INPUT), ctypes.c_int]
_user32.SendInput.restype = wintypes.UINT


def send_unicode(text):
    """用 KEYEVENTF_UNICODE 逐字符输入，中文/特殊字符均可，且不碰剪贴板。"""
    raw = text.encode("utf-16-le")
    for i in range(0, len(raw), 2):
        code = raw[i] | (raw[i + 1] << 8)
        for flags in (KEYEVENTF_UNICODE, KEYEVENTF_UNICODE | KEYEVENTF_KEYUP):
            inp = INPUT()
            inp.type = INPUT_KEYBOARD
            inp.u.ki.wVk = 0
            inp.u.ki.wScan = code
            inp.u.ki.dwFlags = flags
            if _user32.SendInput(1, byref(inp), sizeof(INPUT)) != 1:
                log("SendInput failed at %r" % text)


def key_down(vk):
    win32api.keybd_event(vk, 0, 0, 0)


def key_up(vk):
    win32api.keybd_event(vk, 0, win32con.KEYEVENTF_KEYUP, 0)


def tap(vk):
    key_down(vk)
    key_up(vk)


def ctrl_l():
    key_down(win32con.VK_CONTROL)
    tap(ord("L"))
    key_up(win32con.VK_CONTROL)


def alt_n():
    key_down(win32con.VK_MENU)
    tap(ord("N"))
    key_up(win32con.VK_MENU)


DIALOG_RE = re.compile(
    r"(打开|另存为|选择文件|选择文件夹|选择目录|浏览|导入|加载|插入|保存文件|打开文件)"
    r"|(open|save\s+as|select\s+(?:a\s+)?file|select\s+folder|"
    r"choose\s+(?:a\s+)?file|choose\s+folder|browse|import|load)",
    re.IGNORECASE,
)


class App:
    def __init__(self):
        self.cfg = Config()
        self.running = True
        self.hwnd = 0
        self.wm_tray = win32con.WM_USER + 100
        self.hicon = win32gui.LoadIcon(0, win32con.IDI_APPLICATION)
        self.shell = None
        self.recent_dir = os.path.join(
            os.environ.get("APPDATA", ""), "Microsoft", "Windows", "Recent"
        )
        self.recent_ns = None
        self.recent_mtime = 0
        self.last_folder = None
        self.last_source = ""
        self.last_fg = 0
        self.last_nav = 0.0

    # ---------- 托盘 ----------
    def create_window(self):
        wc = win32gui.WNDCLASS()
        wc.hInstance = win32api.GetModuleHandle(None)
        wc.lpszClassName = "DialogFolderSync_WndClass"
        wc.lpfnWndProc = {
            self.wm_tray: self.on_tray,
            win32con.WM_COMMAND: self.on_command,
            win32con.WM_DESTROY: self.on_destroy,
        }
        try:
            win32gui.RegisterClass(wc)
        except win32gui.error:
            pass  # 已注册（同进程重复启动时）
        self.hwnd = win32gui.CreateWindow(
            wc.lpszClassName, "DialogFolderSync", 0, 0, 0, 0, 0,
            0, 0, wc.hInstance, None,
        )
        nid = (
            self.hwnd, 0,
            win32gui.NIF_ICON | win32gui.NIF_MESSAGE | win32gui.NIF_TIP,
            self.wm_tray, self.hicon, "DialogFolderSync 启动中",
        )
        win32gui.Shell_NotifyIcon(win32gui.NIM_ADD, nid)

    def on_tray(self, hwnd, msg, wparam, lparam):
        if lparam in (win32con.WM_LBUTTONUP, win32con.WM_LBUTTONDBLCLK):
            self.manual_sync()
        elif lparam == win32con.WM_RBUTTONUP:
            self.show_menu()
        return 0

    def show_menu(self):
        menu = win32gui.CreatePopupMenu()
        label = "暂停" if self.cfg.get("enabled") else "继续"
        autorun = "关闭开机自启" if autorun_enabled() else "开启开机自启"
        win32gui.AppendMenu(menu, win32con.MF_STRING, 1, label)
        win32gui.AppendMenu(menu, win32con.MF_STRING, 2, "立即同步当前对话框")
        win32gui.AppendMenu(menu, win32con.MF_STRING, 3, "打开配置文件")
        win32gui.AppendMenu(menu, win32con.MF_STRING, 4, "重新加载配置")
        win32gui.AppendMenu(menu, win32con.MF_SEPARATOR, 0, "")
        win32gui.AppendMenu(menu, win32con.MF_STRING, 5, autorun)
        win32gui.AppendMenu(menu, win32con.MF_STRING, 6, "卸载（取消自启并删除）")
        win32gui.AppendMenu(menu, win32con.MF_SEPARATOR, 0, "")
        win32gui.AppendMenu(menu, win32con.MF_STRING, 7, "退出")
        x, y = win32gui.GetCursorPos()
        try:
            win32gui.SetForegroundWindow(self.hwnd)
        except Exception:
            pass
        win32gui.TrackPopupMenu(
            menu, win32con.TPM_LEFTALIGN | win32con.TPM_RIGHTBUTTON,
            x, y, 0, self.hwnd, None,
        )
        win32gui.PostMessage(self.hwnd, win32con.WM_NULL, 0, 0)
        win32gui.DestroyMenu(menu)

    def on_command(self, hwnd, msg, wparam, lparam):
        cmd = wparam & 0xFFFF
        if cmd == 1:
            self.cfg.data["enabled"] = not self.cfg.get("enabled")
            self.update_tip()
        elif cmd == 2:
            self.manual_sync()
        elif cmd == 3:
            try:
                os.startfile(CONFIG_PATH)
            except Exception as e:
                log("open config err: %s" % e)
        elif cmd == 4:
            self.cfg.reload(force=True)
            self.update_tip()
        elif cmd == 5:
            try:
                set_autorun(not autorun_enabled())
            except Exception as e:
                log("autorun toggle err: %s" % e)
        elif cmd == 6:
            self_uninstall()
            self.stop()
        elif cmd == 7:
            self.stop()
        return 0

    def on_destroy(self, hwnd, msg, wparam, lparam):
        self.stop()
        return 0

    def update_tip(self):
        if not self.hwnd:
            return
        name = "尚无目标目录"
        if self.last_folder:
            name = os.path.basename(self.last_folder.rstrip("\\/")) or self.last_folder
        tip = ("已启用" if self.cfg.get("enabled") else "已暂停") + " | " + name[:55]
        try:
            nid = (
                self.hwnd, 0, win32gui.NIF_TIP, self.wm_tray, self.hicon, tip
            )
            win32gui.Shell_NotifyIcon(win32gui.NIM_MODIFY, nid)
        except Exception as e:
            log("tip err: %s" % e)

    # ---------- 目标目录跟踪 ----------
    def set_folder(self, path, source):
        if not path or path == self.last_folder:
            return
        self.last_folder = path
        self.last_source = source
        log("target <- [%s] %s" % (source, path))
        self.update_tip()

    def check_recent(self):
        try:
            entries = []
            for name in os.listdir(self.recent_dir):
                if name.lower().endswith(".lnk"):
                    fp = os.path.join(self.recent_dir, name)
                    try:
                        entries.append((os.path.getmtime(fp), name))
                    except Exception:
                        pass
            if not entries:
                return
            entries.sort(reverse=True)
            mtime, name = entries[0]
            if mtime <= self.recent_mtime:
                return
            self.recent_mtime = mtime
            if self.recent_ns is None:
                self.recent_ns = self.shell.Namespace(self.recent_dir)
            item = self.recent_ns.ParseName(name)
            target = item.GetLink.Path
            if target and os.path.exists(target):
                folder = target if os.path.isdir(target) else os.path.dirname(target)
                if folder and os.path.isdir(folder):
                    self.set_folder(folder, "recent")
        except Exception as e:
            log("recent err: %s" % e)

    def check_explorer(self, fg):
        try:
            if self.shell.Windows() is None:
                return
            for w in self.shell.Windows():
                try:
                    if getattr(w, "HWND", 0) != fg:
                        continue
                    path = w.Document.Folder.Self.Path
                    if path and os.path.isdir(path):
                        self.set_folder(path, "explorer")
                    break
                except Exception:
                    pass
        except Exception as e:
            log("explorer err: %s" % e)

    def update_target(self, fg, cls):
        src = self.cfg.get("source", "auto")
        if src in ("auto", "explorer") and cls in ("CabinetWClass", "ExploreWClass"):
            self.check_explorer(fg)
        if src in ("auto", "recent"):
            self.check_recent()

    # ---------- 对话框识别与导航 ----------
    def is_file_dialog(self, hwnd, cls=""):
        if not hwnd or not win32gui.IsWindow(hwnd):
            return False
        # 不检查 IsWindowVisible：极少数程序在对话框显示前先抢占前台，
        # 等轮询到时可见标志可能尚未刷新，仅凭 前台+类名+标题 判定更稳。
        try:
            cls = cls or win32gui.GetClassName(hwnd)
        except Exception:
            return False
        if cls != "#32770":
            return False
        try:
            title = win32gui.GetWindowText(hwnd)
        except Exception:
            return False
        if not title:
            return False
        if DIALOG_RE.search(title):
            return True
        for pat in self.cfg.get("extra_title_patterns", []) or []:
            try:
                if re.search(pat, title, re.IGNORECASE):
                    return True
            except Exception:
                pass
        return False

    @staticmethod
    def find_control(hwnd, ctrl_id, cls=None):
        out = []

        def cb(h, _):
            try:
                if win32gui.GetDlgCtrlID(h) == ctrl_id:
                    if cls is None or win32gui.GetClassName(h) == cls:
                        out.append(h)
            except Exception:
                pass

        win32gui.EnumChildWindows(hwnd, cb, None)
        return out

    def navigate(self, hwnd, folder):
        if not folder or not os.path.isdir(folder):
            log("nav skipped, invalid folder: %r" % folder)
            return
        try:
            # 主方案：写入「文件名」框（控件 ID 1148）并回车。
            # 文件对话框识别到目录路径时会进入该目录，且不会关闭对话框。
            # 该方式不依赖焦点、不占用剪贴板、不干扰用户键盘。
            edits = self.find_control(hwnd, 1148, "Edit")
            if edits and self.cfg.get("nav_method", "filename") != "address":
                edit = edits[0]
                previous = win32gui.GetWindowText(edit)
                log("edit hwnd=%s previous=%r" % (edit, previous))
                # 用带超时的发送，避免对方进程不响应时把常驻程序卡死
                win32gui.SendMessageTimeout(
                    edit, win32con.WM_SETTEXT, 0, folder, 0x0002, 800
                )
                win32gui.PostMessage(edit, win32con.WM_KEYDOWN, win32con.VK_RETURN, 0)
                win32gui.PostMessage(edit, win32con.WM_KEYUP, win32con.VK_RETURN, 0)
                if previous and previous != folder:
                    # 用户已输入内容，定位后恢复原输入，避免误覆盖
                    def restore(h=edit, text=previous):
                        time.sleep(0.25)
                        try:
                            if win32gui.IsWindow(h):
                                win32gui.SendMessageTimeout(
                                    h, win32con.WM_SETTEXT, 0, text, 0x0002, 800
                                )
                        except Exception:
                            pass

                    threading.Thread(target=restore, daemon=True).start()
                log("navigated via filename edit -> %s" % folder)
                return

            # 备用方案：Ctrl+L 聚焦地址栏后输入（部分自定义对话框没有 1148 控件）
            fg = win32gui.GetForegroundWindow()
            if fg != hwnd:
                try:
                    win32gui.SetForegroundWindow(hwnd)
                except Exception:
                    pass
                time.sleep(0.08)
            ctrl_l()
            time.sleep(0.12)
            send_unicode(folder)
            time.sleep(0.06)
            tap(win32con.VK_RETURN)
            log("navigated via address bar -> %s" % folder)
        except Exception:
            log("navigate err:\n%s" % traceback.format_exc())

    def manual_sync(self):
        fg = win32gui.GetForegroundWindow()
        if self.is_file_dialog(fg):
            if self.last_folder:
                self.navigate(fg, self.last_folder)
            else:
                log("manual sync: no target folder yet")
        else:
            log("manual sync: foreground is not a file dialog (hwnd=%s)" % fg)

    # ---------- 主循环 ----------
    def poll(self):
        self.cfg.reload()
        fg = win32gui.GetForegroundWindow()
        if not fg:
            return
        try:
            cls = win32gui.GetClassName(fg)
        except Exception:
            cls = ""
        self.update_target(fg, cls)

        if not self.cfg.get("enabled"):
            self.last_fg = fg
            return
        if fg == self.last_fg:
            return
        self.last_fg = fg
        log("fg -> %s cls=%r title=%r" % (fg, cls, win32gui.GetWindowText(fg)))

        if not self.cfg.get("sync_on_focus", True):
            return
        if not self.is_file_dialog(fg, cls):
            log("not a file dialog: hwnd=%s cls=%r title=%r visible=%s" %
                (fg, cls, win32gui.GetWindowText(fg), win32gui.IsWindowVisible(fg)))
            return
        now = time.time()
        if (now - self.last_nav) * 1000 < self.cfg.get("min_interval_ms", 800):
            log("nav suppressed by min_interval")
            return
        self.last_nav = now
        log("dialog detected: hwnd=%s title=%r target=%r" %
            (fg, win32gui.GetWindowText(fg), self.last_folder))
        # 给对话框一点初始化时间，过早写入控件可能触发默认按钮而关闭对话框
        time.sleep(float(self.cfg.get("dialog_settle_ms", 700)) / 1000.0)
        if not win32gui.IsWindow(fg) or win32gui.GetForegroundWindow() != fg:
            log("dialog gone/focus changed before navigation, skip")
            return
        self.navigate(fg, self.last_folder)

    def stop(self):
        self.running = False

    def cleanup(self):
        try:
            if self.hwnd:
                win32gui.Shell_NotifyIcon(
                    win32gui.NIM_DELETE,
                    (self.hwnd, 0, 0, 0, 0, ""),
                )
        except Exception:
            pass
        log("stopped")

    def run(self):
        pythoncom.CoInitialize()
        self.shell = win32com.client.Dispatch("Shell.Application")
        self.create_window()
        # 启动时先取一次最近文件目录
        self.check_recent()
        self.update_tip()
        log("started, target=%r" % self.last_folder)
        try:
            while self.running:
                try:
                    win32gui.PumpWaitingMessages()
                    if os.path.exists(STOP_FLAG):
                        try:
                            os.remove(STOP_FLAG)
                        except Exception:
                            pass
                        self.stop()
                        break
                    self.poll()
                    time.sleep(max(0.05, float(self.cfg.get("poll_ms", 300)) / 1000.0))
                except Exception:
                    log("loop err:\n%s" % traceback.format_exc())
                    time.sleep(0.5)
        finally:
            self.cleanup()


def main():
    global FORCE_DEBUG
    if "--debug" in sys.argv:
        FORCE_DEBUG = True
        DEBUG = True
    if self_install():
        return 0
    mutex = win32event.CreateMutex(None, True, "DialogFolderSync_SingleInstance")
    if win32api.GetLastError() == 183:  # ERROR_ALREADY_EXISTS
        return 0
    App().run()
    return 0


if __name__ == "__main__":
    sys.exit(main())
