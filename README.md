# Improved EyeCare · Microsoft Word 护眼加载项

Improved EyeCare 是面向 Windows 桌面版 Microsoft Word 的 VBA 加载项。它可以在打印布局中为普通白底页面显示护眼色，保存后的 DOCX 仍保持白底。默认护眼色为暖米色（`#FFF2E2`）。

## 安装

1. 关闭 Word。
2. 下载 [EyeCare.dotm](https://github.com/hfu622/improved-eyecare/raw/refs/heads/main/EyeCare.dotm)，复制到 `%APPDATA%\Microsoft\Word\STARTUP\`。如已安装旧版，替换同名文件即可。
3. 重新打开 Word，在功能区选择 **护眼模式** 选项卡。

如果你自定义了 Word 的启动文件夹，请将模板放入该文件夹。加载项能否运行取决于 Office 的宏设置和受信任位置设置。[微软的宏启用模板说明](https://learn.microsoft.com/en-us/microsoft-365-apps/security/internet-macros-blocked#macro-enabled-template-files-for-word-powerpoint-and-excel)

## 使用

| 功能区选项 | 用途 |
| --- | --- |
| **护眼模式** | 手动开启或关闭护眼色。功能区快捷键为 `Alt` → `Y` → `H`。 |
| **护眼颜色** | 输入六位十六进制颜色，如 `#C7EDCC` 或 `C7EDCC`，也可输入 RGB 值，如 `199, 237, 204`。每个 RGB 分量须为 0 至 255 的整数，输入后按 Enter 生效。输入 `#FFF2E2` 可恢复默认色。 |
| **打开 DOCX 时自动开启** | 为当前 DOCX 开启护眼模式，以后每次打开 DOCX 时也会自动开启，包括双击文件启动 Word。已打开的文档仍可手动关闭护眼模式。 |
| **导出白底副本** | 将包含当前编辑内容的独立 DOCX 副本导出到桌面，文件名以 `-白底.docx` 结尾。 |
| **导出 PDF** | 打开 Word 的对话框，选择 PDF 的保存位置。如需只导出部分页面，可在“选项”中指定页码范围。 |
| **PDF 使用护眼色** | 默认关闭，普通白底页面导出后仍为白底。勾选后，PDF 会采用当前页面显示的护眼色。文档原有的页面背景按 Word 原样导出。 |

重启 Word 后，护眼颜色、自动开启和 PDF 导出设置都会保留。护眼模式开启时，修改颜色会同步更新符合条件的已打开文档。

除了功能区的 **导出 PDF**，也可以使用 **文件 → 导出 → 创建 PDF/XPS**，或按 `F12` 在“另存为”中选择 PDF。这些入口都使用同一个颜色开关。Word 的“选项”仍可选择全部页面、当前页或指定页码。

从其他 VBA 宏导出时，可调用 `ok = Application.Run("EyeCare_ExportPdfTo", pdfPath)`，其中 `pdfPath` 是目标 PDF 的完整路径。该命令按上述开关导出当前文档的全部页面，并包含尚未保存的编辑。成功时返回 `True`，失败时返回 `False`，并在 Word 状态栏显示原因。

## 保存与兼容性

- `Ctrl+S` 和 `F12` 使用 Word 原有的保存命令。写入文件时，加载项会移除临时护眼色，保存后再恢复屏幕显示。通过 Word 自动化接口保存时，护眼色会在 Word 空闲后恢复。
- 原本带有页面颜色、图片或渐变背景的文档会保留自身背景。只读文档和受保护视图中的文档保持原有显示。

如需卸载，请关闭 Word，再从 Word 的启动文件夹移除 `EyeCare.dotm`。

## 从源码构建与验证

在装有桌面版 Word 和 Python 的 Windows 电脑上，进入仓库目录并运行以下命令。

```powershell
python -m pip install pywin32 pymupdf
python build_dotm.py
python verify_delivery.py
```

`build_dotm.py` 会在仓库目录生成 `EyeCare.dotm`。构建时会临时开启对 Word VBA 项目的程序化访问，结束后恢复原设置。

`verify_delivery.py` 使用独立的 Word 实例。它会创建多页文档，在不同的护眼色和打印设置下导出 PDF，逐页检查正文、页眉页脚及颜色。完整测试还会发送键盘快捷键并采样屏幕像素，需要可交互的 Windows 桌面。运行 `python verify_delivery.py --skip-keys` 可跳过键盘与屏幕测试。

| 源码文件 | 用途 |
| --- | --- |
| `Module1.txt` | 核心逻辑、设置、保存命令和功能区回调 |
| `EyeCareApp.txt` | Word 应用程序事件处理 |
| `EyeCareTint.txt` | 跟踪临时护眼色 |
| `ThisDocument.txt` | 模板文档模块 |
| `CustomUI14.xml` | 功能区定义 |

## 站在巨人的肩膀上

本项目基于 Kasaliya 的 [word-eye-care-addin](https://github.com/Kasaliya/word-eye-care-addin)。

如有不足欢迎指出以便后续改进。
