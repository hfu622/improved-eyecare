# -*- coding: utf-8 -*-
"""
Build the EyeCare add-in for Microsoft Word.
1. Create a macro-enabled template with Word COM and import the VBA source.
2. Embed the custom Ribbon definition in the template package.
"""
import os
from tempfile import TemporaryDirectory
import zipfile
import winreg
from xml.dom import minidom

HERE = os.path.dirname(os.path.abspath(__file__))
TARGET = os.path.join(HERE, "EyeCare.dotm")
SEC_KEY = r"Software\Microsoft\Office\16.0\Word\Security"

WD_FORMAT_XML_TEMPLATE_MACRO = 15
VBEXT_CT_STD_MODULE = 1
VBEXT_CT_CLASS_MODULE = 2
UI_PART = "customUI/customUI14.xml"
UI_REL_TYPE = "http://schemas.microsoft.com/office/2007/relationships/ui/extensibility"


def read_text(fn):
    with open(os.path.join(HERE, fn), "r", encoding="utf-8") as f:
        return f.read()


def set_access_vbom(value):
    with winreg.CreateKey(winreg.HKEY_CURRENT_USER, SEC_KEY) as k:
        if value is None:
            try:
                winreg.DeleteValue(k, "AccessVBOM")
            except FileNotFoundError:
                pass
        else:
            winreg.SetValueEx(k, "AccessVBOM", 0, winreg.REG_DWORD, value)


def get_access_vbom():
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, SEC_KEY) as k:
            return winreg.QueryValueEx(k, "AccessVBOM")[0]
    except FileNotFoundError:
        return None


def build_with_word(path):
    import win32com.client as win32

    word = None
    try:
        word = win32.DispatchEx("Word.Application")
        word.Visible = False
        word.DisplayAlerts = 0

        doc = word.Documents.Add()
        proj = doc.VBProject

        td = None
        for c in proj.VBComponents:
            if c.Name.lower() == "thisdocument":
                td = c
                break
        if td is None:
            raise RuntimeError("未找到 ThisDocument 组件")
        cm = td.CodeModule
        if cm.CountOfLines > 0:
            cm.DeleteLines(1, cm.CountOfLines)
        cm.AddFromString(read_text("ThisDocument.txt"))
        print("[i] ThisDocument 写入 OK")

        for c in list(proj.VBComponents):
            if c.Name == "EyeCareCore":
                proj.VBComponents.Remove(c)
        std = proj.VBComponents.Add(VBEXT_CT_STD_MODULE)
        std.Name = "EyeCareCore"
        std.CodeModule.AddFromString(read_text("Module1.txt"))
        print("[i] EyeCareCore 写入 OK (%d 行)" % std.CodeModule.CountOfLines)

        for name in ("EyeCareApp", "EyeCareTint"):
            for c in list(proj.VBComponents):
                if c.Name == name:
                    proj.VBComponents.Remove(c)
            cls = proj.VBComponents.Add(VBEXT_CT_CLASS_MODULE)
            cls.Name = name
            cls.CodeModule.AddFromString(read_text(name + ".txt"))
            print(f"[i] {name} 类模块写入 OK")

        try:
            proj.Name = "EyeCare"
            print("[i] VBA 工程名 -> %s" % proj.Name)
        except Exception as e:
            print("[!] 改工程名失败: %s" % e)

        doc.SaveAs2(path, WD_FORMAT_XML_TEMPLATE_MACRO)
        doc.Close(0)
        print("[i] Word 已生成宏启用模板")
    finally:
        if word is not None:
            try:
                word.Quit(0)
            except Exception:
                pass


def inject_customui(path):
    with zipfile.ZipFile(path, "r") as z:
        parts = {n: z.read(n) for n in z.namelist()}

    rels = parts["_rels/.rels"].decode("utf-8")
    if UI_PART not in rels:
        rel = ('<Relationship Id="rIdEyeCareUI" Type="%s" Target="%s"/>'
               % (UI_REL_TYPE, UI_PART))
        rels = rels.replace("</Relationships>", rel + "</Relationships>")
        parts["_rels/.rels"] = rels.encode("utf-8")

    ct = parts["[Content_Types].xml"].decode("utf-8")
    ov = '<Override PartName="/%s" ContentType="application/xml"/>' % UI_PART
    if ov not in ct:
        ct = ct.replace("</Types>", ov + "</Types>")
        parts["[Content_Types].xml"] = ct.encode("utf-8")

    parts[UI_PART] = read_text("CustomUI14.xml").encode("utf-8")

    # Word stamps the local Office user's name into the generated template.
    core_part = "docProps/core.xml"
    if core_part in parts:
        with minidom.parseString(parts[core_part]) as core:
            for namespace, name in (
                ("http://purl.org/dc/elements/1.1/", "creator"),
                ("http://schemas.openxmlformats.org/package/2006/metadata/core-properties", "lastModifiedBy"),
            ):
                for node in core.getElementsByTagNameNS(namespace, name):
                    node.parentNode.removeChild(node)
            parts[core_part] = core.toxml(encoding="UTF-8")

    tmp = path + ".tmp"
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as z:
        for n in parts:
            z.writestr(n, parts[n])
    os.replace(tmp, path)
    print("[i] CustomUI14 已注入")


def main():
    with TemporaryDirectory(dir=HERE) as work:
        path = os.path.join(work, "EyeCare.dotm")
        old = get_access_vbom()
        set_access_vbom(1)
        try:
            build_with_word(path)
        finally:
            set_access_vbom(old)
        inject_customui(path)
        with zipfile.ZipFile(path) as z:
            if z.testzip() or "word/vbaProject.bin" not in z.namelist():
                raise RuntimeError("加载项包校验失败")
        os.replace(path, TARGET)
    print("[OK] %s (%.1f KB)" % (TARGET, os.path.getsize(TARGET) / 1024.0))


if __name__ == "__main__":
    main()
