# /// script
# requires-python = ">=3.10"
# dependencies = ["pywin32>=306; sys_platform == 'win32'"]
# ///
"""Inspect and drive visible Windows applications by handle and physical pixels."""

import argparse
import ctypes
import json
import sys
import time
from contextlib import contextmanager
from ctypes import wintypes
from pathlib import Path


class Parser(argparse.ArgumentParser):
    def error(self, message):
        raise ValueError(message)


@contextmanager
def windows_context():
    if sys.platform != "win32":
        raise ValueError("Live GUI commands require an interactive Windows desktop.")
    from win32 import win32gui

    user = ctypes.WinDLL("user32", use_last_error=True)
    setup = user.SetThreadDpiAwarenessContext
    setup.argtypes = [ctypes.c_void_p]
    setup.restype = ctypes.c_void_p
    previous = setup(ctypes.c_void_p(-4))
    if not previous:
        raise ctypes.WinError(ctypes.get_last_error())
    try:
        yield win32gui, user
    finally:
        setup(previous)


def identity(hwnd):
    from win32process import GetWindowThreadProcessId

    return GetWindowThreadProcessId(hwnd)


def visible_windows(gui):
    handles = []
    gui.EnumWindows(lambda hwnd, _: handles.append(hwnd) or True, None)
    return [hwnd for hwnd in handles if gui.IsWindowVisible(hwnd)]


def select_window(gui, hwnd=None, title_contains=None, window_title=None):
    if hwnd is not None:
        if not gui.IsWindow(hwnd) or not gui.IsWindowVisible(hwnd):
            raise ValueError("The requested handle does not identify a visible window.")
        return hwnd
    hits = []
    for handle in visible_windows(gui):
        title = gui.GetWindowText(handle)
        if window_title is not None and title == window_title:
            hits.append(handle)
        elif title_contains and title_contains.casefold() in title.casefold():
            hits.append(handle)
    if len(hits) != 1:
        raise ValueError(f"Expected one visible window, found {len(hits)}. Use list-windows and --hwnd.")
    return hits[0]


def visible_bounds(gui, hwnd):
    # DWM excludes the invisible sizing border included in GetWindowRect.
    dwm = ctypes.WinDLL("dwmapi")
    bounds = wintypes.RECT()
    result = dwm.DwmGetWindowAttribute(wintypes.HWND(hwnd), 9, ctypes.byref(bounds),
                                       ctypes.sizeof(bounds))
    if result != 0:
        return gui.GetWindowRect(hwnd)
    return bounds.left, bounds.top, bounds.right, bounds.bottom


def is_maximized(gui, hwnd):
    return gui.GetWindowPlacement(hwnd)[1] == 3  # SW_SHOWMAXIMIZED


def window_row(gui, hwnd):
    left, top, right, bottom = visible_bounds(gui, hwnd)
    return dict(hwnd=hwnd, pid=identity(hwnd)[1], title=gui.GetWindowText(hwnd),
                rect_xyxy=(left, top, right, bottom), width=right - left,
                height=bottom - top, is_maximized=is_maximized(gui, hwnd))


def check_foreground(gui, hwnd):
    foreground = gui.GetForegroundWindow()
    pid = identity(hwnd)[1]
    if not foreground or identity(foreground)[1] != pid:
        raise ValueError(f"Foreground window does not belong to target PID {pid}.")


def check_uncovered(gui, hwnd):
    pid = identity(hwnd)[1]
    left, top, right, bottom = visible_bounds(gui, hwnd)
    # Check the intersections of higher z-order windows, including small overlays.
    for higher in visible_windows(gui):
        if higher == hwnd:
            break
        if gui.IsIconic(higher) or identity(higher)[1] == pid:
            continue
        x0, y0, x1, y1 = visible_bounds(gui, higher)
        x0, y0, x1, y1 = max(x0, left), max(y0, top), min(x1, right), min(y1, bottom)
        if x1 > x0 and y1 > y0:
            hit = gui.WindowFromPoint(((x0 + x1) // 2, (y0 + y1) // 2))
            if hit and identity(hit)[1] != pid:
                raise ValueError(f"Another application covers the target window (handle {hit}).")


def guard(gui, user, hwnd, min_width, min_height):
    from win32api import GetCurrentThreadId

    if min_width < 1 or min_height < 1:
        raise ValueError("Minimum window dimensions must be positive.")
    if not is_maximized(gui, hwnd):
        active = gui.GetForegroundWindow()
        if gui.IsIconic(hwnd):
            gui.ShowWindow(hwnd, 9)  # SW_RESTORE
        gui.ShowWindow(hwnd, 3)  # SW_MAXIMIZE
        if active:
            other_thread = identity(active)[0]
        else:
            other_thread = 0
    else:
        active = gui.GetForegroundWindow()
        other_thread = identity(active)[0] if active else 0
        # The target app may already be showing an owned modal dialog.
        if active and identity(active)[1] == identity(hwnd)[1]:
            other_thread = 0
    current = GetCurrentThreadId()
    attached = []
    if other_thread or not active:
        try:
            for thread in {other_thread, identity(hwnd)[0]} - {0, current}:
                if user.AttachThreadInput(current, thread, True):
                    attached.append(thread)
            gui.BringWindowToTop(hwnd)
            gui.SetForegroundWindow(hwnd)
        finally:
            for thread in reversed(attached):
                user.AttachThreadInput(current, thread, False)
    deadline = time.monotonic() + 2
    while True:
        row = window_row(gui, hwnd)
        if row["is_maximized"] and row["width"] >= min_width and row["height"] >= min_height:
            break
        if time.monotonic() >= deadline:
            raise ValueError(f"Target did not maximize to at least {min_width} × {min_height}.")
        time.sleep(.05)
    check_foreground(gui, hwnd)
    check_uncovered(gui, hwnd)
    return row


def inspect(gui, hwnd):
    left, top, _, _ = visible_bounds(gui, hwnd)
    controls = []
    message = ctypes.WinDLL("user32").SendMessageTimeoutW
    message.argtypes = [wintypes.HWND, wintypes.UINT, wintypes.WPARAM, wintypes.LPARAM,
                        wintypes.UINT, wintypes.UINT, ctypes.POINTER(ctypes.c_size_t)]
    message.restype = ctypes.c_ssize_t

    def collect(child, _):
        if gui.IsWindowVisible(child):
            x0, y0, x1, y1 = gui.GetWindowRect(child)
            controls.append(dict(hwnd=child, class_name=gui.GetClassName(child),
                                 text=control_text(message, child), ctrl_id=gui.GetDlgCtrlID(child),
                                 screen_rect=(x0, y0, x1, y1),
                                 window_rel_rect=(x0-left, y0-top, x1-left, y1-top)))
        return True

    gui.EnumChildWindows(hwnd, collect, None)
    return dict(window=window_row(gui, hwnd), controls=controls)


def control_text(message, hwnd):
    # GetWindowText cannot read many cross-process controls. Bound WM_GETTEXT.
    buffer = ctypes.create_unicode_buffer(4096)
    size = ctypes.c_size_t()
    delivered = message(hwnd, 0x000D, len(buffer), ctypes.addressof(buffer),
                        2, 150, ctypes.byref(size))
    return buffer.value if delivered else ""


class MouseInput(ctypes.Structure):
    _fields_ = [("dx", wintypes.LONG), ("dy", wintypes.LONG), ("data", wintypes.DWORD),
                ("flags", wintypes.DWORD), ("time", wintypes.DWORD),
                ("extra", ctypes.c_size_t)]


class KeyInput(ctypes.Structure):
    _fields_ = [("vk", wintypes.WORD), ("scan", wintypes.WORD), ("flags", wintypes.DWORD),
                ("time", wintypes.DWORD), ("extra", ctypes.c_size_t)]


class InputPayload(ctypes.Union):
    _fields_ = [("mouse", MouseInput), ("key", KeyInput)]


class Input(ctypes.Structure):
    _fields_ = [("kind", wintypes.DWORD), ("payload", InputPayload)]


def send(user, events):
    batch = (Input * len(events))(*events)
    if user.SendInput(len(batch), batch, ctypes.sizeof(Input)) != len(batch):
        raise ValueError("SendInput did not deliver every event. Check desktop focus and elevation.")


def click(gui, user, args):
    hwnd = args.hwnd
    x, y = args.x, args.y
    if hwnd is not None:
        if x is not None or y is not None:
            raise ValueError("Use either --hwnd or both --x and --y.")
        if not gui.IsWindow(hwnd) or not gui.IsWindowVisible(hwnd) or not gui.IsWindowEnabled(hwnd):
            raise ValueError("The control must be visible and enabled.")
        check_foreground(gui, hwnd)
        x0, y0, x1, y1 = gui.GetWindowRect(hwnd)
        x, y = (x0 + x1) // 2, (y0 + y1) // 2
    elif x is None or y is None:
        raise ValueError("Provide a handle or both physical screen coordinates.")

    if args.method == "bm_click":
        if hwnd is None or args.double or args.right or gui.GetClassName(hwnd).casefold() != "button":
            raise ValueError("bm_click requires a standard Button handle and a single left click.")
        gui.SendMessageTimeout(hwnd, 0x00F5, 0, 0, 2, 1500)
    else:
        hit = gui.WindowFromPoint((x, y))
        if not hit or (hwnd and hit != hwnd and not gui.IsChild(hwnd, hit)):
            raise ValueError("The requested point is offscreen or the control is covered.")
        check_foreground(gui, hit)
        if not user.SetCursorPos(x, y):
            raise ctypes.WinError(ctypes.get_last_error())
        flags = (0x08, 0x10) if args.right else (0x02, 0x04)
        pair = [Input(0, InputPayload(mouse=MouseInput(0, 0, 0, flag, 0, 0)))
                for flag in flags]
        send(user, pair)
        if args.double:
            time.sleep(.05)
            send(user, pair)
    return dict(hwnd=hwnd, x=x, y=y, method=args.method)


def type_text(gui, user, args):
    import win32clipboard as clip

    if not args.text or "\x00" in args.text:
        raise ValueError("Paste text must be nonempty and contain no NUL characters.")
    foreground = gui.GetForegroundWindow()
    if not foreground:
        raise ValueError("Focus the target input before pasting.")
    if args.hwnd is not None:
        select_window(gui, args.hwnd)
        check_foreground(gui, args.hwnd)
    clip.OpenClipboard(foreground)
    try:
        clip.EmptyClipboard()
        clip.SetClipboardText(args.text, 13)  # CF_UNICODETEXT
    finally:
        clip.CloseClipboard()
    check_foreground(gui, foreground)

    def key(vk, release=False):
        scan = user.MapVirtualKeyW(vk, 0)
        flags = 2 if release else 0  # KEYEVENTF_KEYUP
        if scan:
            flags |= 8  # KEYEVENTF_SCANCODE
        return Input(1, InputPayload(key=KeyInput(0 if scan else vk, scan, flags, 0, 0)))

    send(user, [key(0x11), key(0x56), key(0x56, True), key(0x11, True)])
    if args.press_enter:
        time.sleep(.12)
        check_foreground(gui, foreground)
        send(user, [key(0x0D), key(0x0D, True)])
    return dict(characters=len(args.text), enter=args.press_enter)


def add_selector(parser):
    selector = parser.add_mutually_exclusive_group(required=True)
    selector.add_argument("--title-contains")
    selector.add_argument("--hwnd", type=lambda value: int(value, 0))
    return selector


def main():
    try:
        parser = Parser(description=__doc__)
        commands = parser.add_subparsers(dest="command", required=True)
        windows = commands.add_parser("list-windows")
        guarded = commands.add_parser("guard-window")
        add_selector(guarded)
        guarded.add_argument("--min-width", type=int, default=1200)
        guarded.add_argument("--min-height", type=int, default=700)
        inspected = commands.add_parser("inspect-controls")
        add_selector(inspected)
        clicked = commands.add_parser("click-control")
        clicked.add_argument("--hwnd", type=lambda value: int(value, 0))
        clicked.add_argument("--x", type=int)
        clicked.add_argument("--y", type=int)
        clicked.add_argument("--double", action="store_true")
        clicked.add_argument("--right", action="store_true")
        clicked.add_argument("--method", choices=["sendinput", "bm_click"], default="sendinput")
        typed = commands.add_parser("type-text")
        typed.add_argument("--text", required=True)
        typed.add_argument("--hwnd", type=lambda value: int(value, 0))
        typed.add_argument("--press-enter", action="store_true")
        for command in (windows, guarded, inspected, clicked, typed):
            command.add_argument("--output", type=Path)
        args = parser.parse_args()
        if args.output:
            args.output.parent.mkdir(parents=True, exist_ok=True)
            if args.output.exists() and not args.output.is_file():
                raise ValueError("--output must be a JSON file path.")
        with windows_context() as (gui, user):
            if args.command == "list-windows":
                result = [window_row(gui, hwnd) for hwnd in visible_windows(gui)]
            elif args.command == "click-control":
                result = click(gui, user, args)
            elif args.command == "type-text":
                result = type_text(gui, user, args)
            else:
                hwnd = select_window(gui, args.hwnd, args.title_contains)
                if args.command == "guard-window":
                    result = guard(gui, user, hwnd, args.min_width, args.min_height)
                else:
                    result = inspect(gui, hwnd)
        if args.output:
            args.output.write_text(json.dumps(result, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
        print(f"{args.command} complete" + (f" → {args.output}" if args.output else ""))
        return 0
    except Exception as exc:
        print(f"Error: {exc}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    sys.exit(main())
