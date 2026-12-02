"""Test the built add-in in a separate Word instance and disposable documents."""
import argparse
import gc
from pathlib import Path
from shutil import copyfile
import tempfile
import winreg

import win32com.client

import test_keys
import test_main
import test_pdf

CONFIG = r"Software\VB and VBA Program Settings\EyeCare\Config"
DEFAULTS = {"Enabled": "1", "ColorRGB": "255, 242, 226", "AutoOpenDocx": "0", "PdfUseTint": None}


def main(template=None, config=CONFIG):
    parser = argparse.ArgumentParser()
    parser.add_argument("--skip-keys", action="store_true", help="跳过需要交互桌面的真实按键测试")
    args = parser.parse_args()
    test_keys.set_dpi_awareness()
    if template is None:
        template = Path(__file__).with_name("EyeCare.dotm")
    word = None
    addin = None
    with winreg.CreateKey(winreg.HKEY_CURRENT_USER, config) as key:
        original = {}
        for name in DEFAULTS:
            try:
                original[name] = winreg.QueryValueEx(key, name)
            except FileNotFoundError:
                original[name] = None
        try:
            for name, value in DEFAULTS.items():
                if value is None:
                    if original[name] is not None:
                        winreg.DeleteValue(key, name)
                else:
                    winreg.SetValueEx(key, name, 0, winreg.REG_SZ, value)
            with tempfile.TemporaryDirectory(prefix="eyecare-verify-") as temp:
                # A different template name also keeps OnTime separate from the Startup copy.
                test_template = Path(temp) / "EyeCareVerification.dotm"
                copyfile(template, test_template)
                word = win32com.client.DispatchEx("Word.Application")
                try:
                    word.DisplayAlerts = 0
                    word.AutomationSecurity = 1
                    word.Visible = True
                    print(f"Microsoft Word {word.Version}，版本号 {word.Build}", flush=True)
                    # When an installed copy is present, test only the build under delivery.
                    for installed in word.AddIns:
                        if installed.Installed and installed.Name.casefold() == "eyecare.dotm":
                            installed.Installed = False
                    first = test_main.open_startup_document(word, Path(temp))
                    winreg.SetValueEx(key, "Enabled", 0, winreg.REG_SZ, "0")
                    winreg.SetValueEx(key, "AutoOpenDocx", 0, winreg.REG_SZ, "1")
                    winreg.SetValueEx(key, "ColorRGB", 0, winreg.REG_SZ, "199, 237, 204")
                    addin = word.AddIns.Add(str(test_template), True)
                    test_main.check("先打开 DOCX 再加载功能区，也会自动应用已保存的护眼色",
                                    test_main.wait_for(lambda: test_main.is_tinted(first, 0xCCEDC7)))
                    first.Close(0)
                    word.Run("EyeCare_SetAutoOpen", False)
                    word.Run("EyeCare_SetRGB", "#FFF2E2")
                    test_main.run(word, Path(temp))
                    test_pdf.run(word, Path(temp))
                    if not args.skip_keys:
                        test_keys.run(word, Path(temp))
                finally:
                    try:
                        # The native Save As dialog can leave this folder as Word's CWD.
                        word.ChangeFileOpenDirectory(tempfile.gettempdir())
                        if addin is not None:
                            addin.Installed = False
                    finally:
                        word.Quit(0)
                        addin = word = None
                        gc.collect()
        finally:
            for name, setting in original.items():
                if setting is None:
                    try:
                        winreg.DeleteValue(key, name)
                    except FileNotFoundError:
                        pass
                else:
                    value, value_type = setting
                    winreg.SetValueEx(key, name, 0, value_type, value)
        message = "Word 文档与文件检查全部通过。" if args.skip_keys else "Word 加载与回归检查全部通过。"
        print(message, flush=True)


if __name__ == "__main__":
    main()
