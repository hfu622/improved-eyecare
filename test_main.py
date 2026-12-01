"""Verify document behavior and the saved Word package."""
import stat
import time
from pathlib import Path
from uuid import uuid4
import zipfile
from xml.etree import ElementTree

import pywintypes
import win32com.client

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
EYE_COLOR = 0xE2F2FF
NO_SAVE = 0
DOCX = 12


def check(label, condition):
    if not condition:
        raise AssertionError(label)
    print(f"[PASS] {label}", flush=True)


def wait_for(condition, timeout=5):
    deadline = time.monotonic() + timeout
    while time.monotonic() < deadline:
        try:
            if condition():
                return True
        except pywintypes.com_error as error:
            # Word may still be exiting the Save As dialog.
            if error.hresult not in (-2147418111, -2147417846):
                raise
        time.sleep(0.05)
    return False


def is_tinted(doc, color=EYE_COLOR):
    saved = doc.Saved
    try:
        fill = doc.Background.Fill
        return (
            doc.ActiveWindow.View.DisplayBackgrounds
            and fill.Visible == -1
            and fill.ForeColor.RGB == color
        )
    finally:
        # Reading Fill properties through COM can mark the test document dirty.
        if doc.Saved != saved:
            doc.Saved = saved


def package_background(path):
    with zipfile.ZipFile(path) as document:
        return ElementTree.fromstring(document.read("word/document.xml")).find(W + "background")


def package_text(path):
    with zipfile.ZipFile(path) as document:
        root = ElementTree.fromstring(document.read("word/document.xml"))
        return "".join(node.text or "" for node in root.iter(W + "t"))


def open_startup_document(word, work):
    path = work / "startup.DOCX"
    doc = word.Documents.Add()
    doc.Content.Text = "First document opens before the Ribbon loads"
    doc.SaveAs2(str(path), DOCX)
    doc.Close(NO_SAVE)
    return word.Documents.Open(str(path), False, False, False)


def run(word, work):
    path = work / "baseline.docx"
    other = work / "save-as.docx"
    doc = word.Documents.Add()
    try:
        check("新建文档自动显示 #FFF2E2", is_tinted(doc))
        doc.Content.Text = "EyeCare baseline"
        doc.SaveAs2(str(path), DOCX)
        check("新建文档另存为白底", package_background(path) is None)
        check("另存为后无需输入即恢复护眼色", wait_for(lambda: is_tinted(doc)))

        doc.Content.InsertAfter(" + saved")
        doc.Save()
        check("COM 保存的 DOCX 为白底", package_background(path) is None)
        check("COM 保存后自动恢复护眼色", wait_for(lambda: is_tinted(doc)))
        check("恢复护眼色保留已保存状态", doc.Saved)

        doc.SaveAs2(str(other), DOCX)
        check("另存为新文件仍为白底", package_background(other) is None)
        check("另存为后恢复护眼色", wait_for(lambda: is_tinted(doc)))

        word.Run("EyeCare.EyeCareCore.EyeCare_Toggle")
        check("关闭护眼保留已保存状态", doc.Saved)
        check("关闭护眼恢复白底", not is_tinted(doc))
        word.Run("EyeCare.EyeCareCore.EyeCare_Toggle")
        check("切换回护眼色", is_tinted(doc))

        doc.Close(NO_SAVE)
        doc = word.Documents.Open(str(other), AddToRecentFiles=False)
        check("重开文档自动显示护眼色", is_tinted(doc))
        check("重开文档无额外修改", doc.Saved)

        second = word.Documents.Add()
        try:
            doc.Content.InsertAfter(" + other window")
            doc.Save()
            check("保存另一个窗口的文档时，当前窗口保持护眼色", is_tinted(second))
            check("两个窗口均保持护眼色，另一个文档的编辑已保存",
                  wait_for(lambda: is_tinted(doc)) and package_text(other).endswith(" + other window"))
        finally:
            second.Close(NO_SAVE)
        doc.Close(NO_SAVE)
        doc = None
        other.chmod(stat.S_IREAD)
        try:
            doc = word.Documents.Open(str(other), False, True, False)
            check("只读文档保持原有显示", doc.ReadOnly and not is_tinted(doc))
        finally:
            other.chmod(stat.S_IREAD | stat.S_IWRITE)
    finally:
        if doc is not None:
            doc.Close(NO_SAVE)

    check_custom_background(word, work)
    check_preferences(word, work)
    check_export(word, work)


def check_export(word, work):
    name = f"EyeCare-test-{uuid4().hex}"
    original = work / f"{name}.docx"
    desktop = win32com.client.Dispatch("WScript.Shell").SpecialFolders("Desktop")
    copy = Path(desktop) / f"{name}-白底.docx"
    doc = word.Documents.Add()
    try:
        doc.Content.Text = "Saved body"
        doc.Sections(1).Headers(1).Range.Text = "Test header"
        doc.SaveAs2(str(original), DOCX)
        check("导出前原文档显示护眼色", wait_for(lambda: is_tinted(doc)))
        doc.Content.InsertAfter(" plus unsaved edit")
        word.Run("EyeCare.EyeCareCore.EyeCare_CleanCopy")
        check("白底副本成功导出", copy.is_file() and package_background(copy) is None)
        check("白底副本包含当前编辑", package_text(copy).endswith(" plus unsaved edit"))
        with zipfile.ZipFile(copy) as package:
            headers = [
                ElementTree.fromstring(package.read(name))
                for name in package.namelist()
                if name.startswith("word/header") and name.endswith(".xml")
            ]
            check("白底副本保留页眉",
                  any("Test header" in "".join(header.itertext()) for header in headers))
        check("导出后原文档的内容、文件名及护眼色保持正常",
              doc.FullName == str(original) and not doc.Saved and is_tinted(doc)
              and package_text(original) == "Saved body")
    finally:
        doc.Close(NO_SAVE)
        copy.unlink(missing_ok=True)


def check_custom_background(word, work):
    custom_path = work / "custom-background.docx"
    word.Run("EyeCare.EyeCareCore.EyeCare_Toggle")
    doc = word.Documents.Add()
    try:
        fill = doc.Background.Fill
        fill.Solid()
        fill.ForeColor.RGB = 0xC0A080
        fill.Visible = -1
        doc.SaveAs2(str(custom_path), DOCX)
        before = package_background(custom_path)
        check("已创建自定义背景测试文档", before is not None)
        word.Run("EyeCare.EyeCareCore.EyeCare_Toggle")
        check("已设置自定义护眼色", word.Run("EyeCare_SetRGB", "172, 227, 198"))
        doc.Content.Text = "保留原来的页面背景"
        doc.Save()
        after = package_background(custom_path)
        check("保存时保留用户设置的页面背景", after is not None and after.attrib == before.attrib)
    finally:
        word.Run("EyeCare_SetRGB", "255, 242, 226")
        doc.Close(NO_SAVE)


def check_preferences(word, work):
    path = work / "auto-open.DOCX"
    doc = word.Documents.Add()
    second = word.Documents.Add()
    color = 174 | (224 << 8) | (210 << 16)
    try:
        doc.Content.Text = "RGB and automatic opening"
        doc.SaveAs2(str(path), DOCX)
        check("设置颜色前已正常保存", wait_for(lambda: is_tinted(doc)) and doc.Saved)
        check("RGB 支持逗号、中文逗号和首尾空格", word.Run("EyeCare_SetRGB", "174， 224, 210 "))
        check("两个已打开的文档立即使用自定义颜色", is_tinted(doc, color) and is_tinted(second, color))
        check("切换颜色保留文档已保存状态", doc.Saved)
        word.Run("EyeCare_OnColorChange", word, " #c7edcc ")
        check("功能区接受带井号的十六进制颜色并保持 RGB 通道顺序", is_tinted(doc, 0xCCEDC7))
        check("接受不带井号的六位十六进制颜色",
              word.Run("EyeCare_SetRGB", "01020a") and is_tinted(doc, 0x0A0201))
        for invalid in ("256, 1, 2", "-1, 1, 2", "1.2, 3, 4", "1, 2", "#FF2",
                        "#FF00G0", "#12345678"):
            check(f"拒绝无效颜色输入 {invalid}", not word.Run("EyeCare_SetRGB", invalid))
        check("输入无效时保留原有颜色", is_tinted(doc, 0x0A0201))
        check("接受 RGB 通道边界值", word.Run("EyeCare_SetRGB", "0, 255, 0")
              and is_tinted(doc, 0x00FF00))
        check("可再次修改自定义颜色", word.Run("EyeCare_SetRGB", "174, 224, 210"))
        doc.Undo(1)
        doc.Content.InsertAfter(" + saved")
        doc.Save()
        check("撤销改色后保存仍自动恢复所选护眼色", wait_for(lambda: is_tinted(doc, color)))
        check("撤销改色后，之前的护眼色也不会写入 DOCX", package_background(path) is None)

        doc.Close(NO_SAVE)
        doc = None
        word.Run("EyeCare.EyeCareCore.EyeCare_Toggle")
        doc = word.Documents.Open(str(path), False, False, False)
        check("自动开启未勾选时，打开 DOCX 保留手动关闭状态", not is_tinted(doc, color))
        word.Run("EyeCare_SetAutoOpen", True)
        check("在 DOCX 中勾选后，当前文档立即开启护眼", is_tinted(doc, color))
        word.Run("EyeCare.EyeCareCore.EyeCare_Toggle")
        second.Activate()
        doc.Activate()
        check("手动关闭后切回已打开的 DOCX，护眼仍保持关闭", not is_tinted(doc, color))
        doc.Close(NO_SAVE)
        doc = None

        for i in range(2):
            doc = word.Documents.Open(str(path), False, False, False)
            check(f"第 {i + 1} 次打开 DOCX 自动开启护眼并使用自定义颜色", is_tinted(doc, color))
            check(f"第 {i + 1} 次自动开启后保留 DOCX 的已保存状态", doc.Saved)
            doc.Close(NO_SAVE)
            doc = None
            if i == 0:
                word.Run("EyeCare.EyeCareCore.EyeCare_Toggle")
    finally:
        word.Run("EyeCare_SetAutoOpen", False)
        word.Run("EyeCare_SetRGB", "255, 242, 226")
        if doc is not None:
            doc.Close(NO_SAVE)
        second.Close(NO_SAVE)
