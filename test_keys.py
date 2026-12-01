"""Drive the test instance with real shortcuts and sample the visible page."""
import ctypes
from threading import Event, Thread
import time

import win32api
import win32con
import win32gui
import win32process
import win32ui

from test_main import (
    DOCX, EYE_COLOR, NO_SAVE, check, is_tinted, package_background, package_text, wait_for,
)


def press(*keys):
    for key in keys:
        win32api.keybd_event(key, 0, 0, 0)
    for key in reversed(keys):
        win32api.keybd_event(key, 0, win32con.KEYEVENTF_KEYUP, 0)


def foreground_test_window(hwnd):
    win32gui.SetWindowPos(
        hwnd, win32con.HWND_TOPMOST, 0, 0, 0, 0,
        win32con.SWP_NOSIZE | win32con.SWP_NOMOVE,
    )
    left, top, right, bottom = win32gui.GetClientRect(hwnd)
    position = win32gui.ClientToScreen(hwnd, ((left + right) // 2, (top + bottom) // 2))
    cursor = win32gui.GetCursorPos()
    try:
        for _ in range(3):
            target = win32gui.WindowFromPoint(position)
            if not target or win32gui.GetAncestor(target, 2) != hwnd:
                raise RuntimeError("Word 测试窗口被遮挡")
            win32api.SetCursorPos(position)
            win32api.mouse_event(win32con.MOUSEEVENTF_LEFTDOWN, 0, 0)
            win32api.mouse_event(win32con.MOUSEEVENTF_LEFTUP, 0, 0)
            if wait_for(lambda: win32gui.GetForegroundWindow() == hwnd, timeout=0.7):
                return
    finally:
        win32api.SetCursorPos(cursor)
    raise RuntimeError("无法激活 Word 测试窗口")


def find_page_pixel(hwnd):
    left, top, right, bottom = win32gui.GetClientRect(hwnd)
    dc = win32gui.GetDC(0)
    try:
        for y in range((top + bottom) // 2, bottom - 50, 35):
            for x in range((left + right) // 2, right - 50, 35):
                px, py = win32gui.ClientToScreen(hwnd, (x, y))
                if win32gui.GetPixel(dc, px, py) == EYE_COLOR:
                    return px, py
    finally:
        win32gui.ReleaseDC(0, dc)
    raise AssertionError("没有找到实际渲染的 #FFF2E2 页面像素")


def sample_page(point, stop, colors):
    dc = win32gui.GetDC(0)
    try:
        while not stop.is_set():
            colors.append(win32gui.GetPixel(dc, *point))
            stop.wait(0.004)
    finally:
        win32gui.ReleaseDC(0, dc)


def sample_caret(bounds, stop, positions):
    x, y, width, height = bounds
    handle = win32gui.GetDC(0)
    screen = win32ui.CreateDCFromHandle(handle)
    memory = screen.CreateCompatibleDC()
    bitmap = win32ui.CreateBitmap()
    bitmap.CreateCompatibleBitmap(screen, width, height)
    memory.SelectObject(bitmap)
    try:
        layout = bitmap.GetInfo()
        stride = layout["bmWidthBytes"]
        pixel_size = layout["bmBitsPixel"] // 8
        if pixel_size not in (3, 4):
            raise RuntimeError("光标采样需要 24 位或 32 位桌面显示")
        rows = [
            stride * (height - 1 - row)
            for row in range(height // 4, 3 * height // 4, max(1, height // 9))
        ]
        while not stop.is_set():
            memory.BitBlt((0, 0), (width, height), screen, (x, y), win32con.SRCCOPY)
            pixels = bitmap.GetBitmapBits(True)
            for col in range(width):
                offset = col * pixel_size
                if sum(max(pixels[row + offset:row + offset + 3]) < 110 for row in rows) >= 3:
                    positions.add(col)
                    break
            stop.wait(0.004)
    finally:
        memory.DeleteDC()
        win32gui.DeleteObject(bitmap.GetHandle())
        win32gui.ReleaseDC(0, handle)


def check_caret(word):
    doc = word.Documents.Add()
    window = doc.ActiveWindow
    hwnd = window.Hwnd
    try:
        window.View.Zoom.Percentage = 100
        # The blank span lets screen sampling distinguish the caret from printed text.
        doc.Content.Text = "A" + "\u00a0" * 33 + "B"
        doc.Content.Font.Name = "Consolas"
        doc.Content.Font.Size = 14
        foreground_test_window(hwnd)
        check("光标测试文档已开启护眼", is_tinted(doc))
        press(win32con.VK_CONTROL, win32con.VK_HOME)
        press(win32con.VK_RIGHT)
        check("已将插入点定位到测试行", wait_for(lambda: word.Selection.Start == 1))
        x, y, _, height = window.GetPoint(0, 0, 0, 0, doc.Range(2, 3))
        end, end_y, _, _ = window.GetPoint(0, 0, 0, 0, doc.Range(28, 29))
        check("已定位用于采样光标的页面区域", y == end_y and end > x and height > 6)
        bounds = (x, y + 2, end - x, height - 4)
        for key, label, expected in (
            (win32con.VK_RIGHT, "右移", 25),
            (win32con.VK_LEFT, "左移", 1),
        ):
            stop = Event()
            positions = set()
            monitor = Thread(target=sample_caret, args=(bounds, stop, positions))
            monitor.start()
            try:
                for _ in range(24):
                    if win32gui.GetForegroundWindow() != hwnd:
                        raise RuntimeError("光标测试窗口失去焦点")
                    press(key)
                    time.sleep(0.02)
            finally:
                stop.set()
                monitor.join()
            check(f"快速{label}到达预期插入位置", wait_for(lambda: word.Selection.Start == expected))
            check(f"快速{label}时在屏幕上采样到移动中的光标（{len(positions)} 个位置）",
                  len(positions) >= 6)
    finally:
        doc.Close(NO_SAVE)


def run(word, work):
    check_caret(word)
    path = work / "shortcuts.docx"
    doc = word.Documents.Add()
    hwnd = doc.ActiveWindow.Hwnd
    try:
        doc.Content.Text = "EyeCare shortcuts"
        doc.SaveAs2(str(path), DOCX)
        foreground_test_window(hwnd)
        check("实际页面显示 #FFF2E2", wait_for(lambda: is_tinted(doc)))
        point = find_page_pixel(hwnd)
        for i in range(3):
            doc.Content.InsertAfter(f" + {i}")
            check("保存前 Word 测试窗口在前台", win32gui.GetForegroundWindow() == hwnd)
            stop = Event()
            colors = []
            monitor = Thread(target=sample_page, args=(point, stop, colors))
            monitor.start()
            try:
                time.sleep(0.1)
                press(win32con.VK_CONTROL, ord("S"))
                time.sleep(0.45)
            finally:
                stop.set()
                monitor.join()
            check(f"第 {i + 1} 次 Ctrl+S 未观察到闪白（{len(colors)} 次采样）",
                  len(colors) >= 10 and set(colors) == {EYE_COLOR})
            check(f"第 {i + 1} 次 Ctrl+S 已保存本次编辑",
                  wait_for(lambda: doc.Saved) and package_text(path).endswith(f" + {i}"))
            check(f"第 {i + 1} 次 Ctrl+S 落盘文件为白底", package_background(path) is None)

        press(win32con.VK_END)
        press(ord("A"))
        check("移动光标及键入不会移除护眼色", wait_for(lambda: is_tinted(doc)))
        press(win32con.VK_CONTROL, ord("Z"))
        check("撤销不会移除护眼色", wait_for(lambda: is_tinted(doc)))

        doc.Content.InsertAfter(" + cancel marker")
        original_text = doc.Content.Text
        saved_bytes = path.read_bytes()
        _, pid = win32process.GetWindowThreadProcessId(hwnd)
        press(win32con.VK_F12)
        def save_dialog():
            active = win32gui.GetForegroundWindow()
            return (
                active and active != hwnd
                and win32process.GetWindowThreadProcessId(active)[1] == pid
                and win32gui.GetClassName(active) == "#32770"
            )
        check("F12 打开 Word 的另存为对话框", wait_for(save_dialog))
        press(win32con.VK_ESCAPE)
        check("取消另存为后保持护眼色", wait_for(
            lambda: win32gui.GetForegroundWindow() == hwnd and is_tinted(doc)))
        check("取消另存为保留未保存的编辑", not doc.Saved and doc.Content.Text == original_text
              and path.read_bytes() == saved_bytes)
    finally:
        if win32gui.IsWindow(hwnd):
            win32gui.SetWindowPos(
                hwnd, win32con.HWND_NOTOPMOST, 0, 0, 0, 0,
                win32con.SWP_NOSIZE | win32con.SWP_NOMOVE | win32con.SWP_NOACTIVATE,
            )
        doc.Close(NO_SAVE)


def set_dpi_awareness():
    # Use the same coordinate system for Win32 windows and screen pixels.
    ctypes.windll.user32.SetProcessDPIAware()
