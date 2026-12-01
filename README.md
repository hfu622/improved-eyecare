# Improved EyeCare for Microsoft Word

Improved EyeCare is a VBA add-in for desktop Microsoft Word on Windows. It tints plain white pages in Print Layout while keeping saved DOCX files white. The default tint is warm cream (`#FFF2E2`).

## Install

1. Close Word.
2. Download [EyeCare.dotm](https://github.com/hfu622/improved-eyecare/raw/refs/heads/main/EyeCare.dotm) and copy it to `%APPDATA%\Microsoft\Word\STARTUP\`. Replace the previous copy if you are updating.
3. Reopen Word and select the **护眼模式** (EyeCare) tab on the Ribbon.

If you use a custom Word startup folder, copy the template there instead. Word loads the add-in subject to your Office macro and trusted-location settings. [Microsoft's guidance on macro-enabled templates](https://learn.microsoft.com/en-us/microsoft-365-apps/security/internet-macros-blocked#macro-enabled-template-files-for-word-powerpoint-and-excel)

## Use the add-in

The Ribbon controls are labeled in Chinese.

| Ribbon control | What it does |
| --- | --- |
| **护眼模式** (EyeCare) | Turns the tint on or off. The Ribbon shortcut is `Alt` → `Y` → `H`. |
| **护眼颜色** (EyeCare Color) | Enter a six-digit hex color, such as `#C7EDCC` or `C7EDCC`, or an RGB triplet, such as `199, 237, 204`. Press Enter to apply it. Each RGB channel accepts an integer from 0 to 255. Enter `#FFF2E2` to restore the default. |
| **打开 DOCX 时自动开启** (Enable When Opening DOCX) | Turns EyeCare on for the current DOCX and whenever a DOCX opens, including when you launch Word by double-clicking a file. You can still turn EyeCare off manually for documents that are already open. |
| **导出白底副本** (Export White-Background Copy) | Exports a separate DOCX to your desktop, including your current edits. The filename ends in `-白底.docx` (white background). |

The selected color and automatic-opening preference persist across Word sessions. Changing the color updates eligible open documents when EyeCare is enabled.

## Saving and compatibility

- `Ctrl+S` and `F12` use Word's save commands. EyeCare removes its temporary page tint for the file write and restores it on screen. Saves initiated through Word automation restore the tint when Word is idle.
- Documents with existing page colors, images, or gradients keep their own backgrounds. Read-only documents and documents in Protected View keep their original display.
- The build was tested on Windows desktop Word version 16.0.17932 with local DOCX files. OneDrive AutoSave was outside the tested scenarios.

To uninstall, close Word and remove `EyeCare.dotm` from the Word startup folder.

## Build and test

From the repository directory on a Windows computer with desktop Word and Python installed, run:

```powershell
python -m pip install pywin32
python build_dotm.py
python verify_delivery.py
```

`build_dotm.py` generates `EyeCare.dotm` in the repository directory. It temporarily enables programmatic access to the Word VBA project and restores the previous setting after the build.

`verify_delivery.py` uses a separate Word instance and disposable DOCX files. The full test sends keyboard shortcuts and samples rendered page pixels, so it requires an interactive Windows desktop. Run `python verify_delivery.py --skip-keys` for the document and file checks.

| Source file | Purpose |
| --- | --- |
| `Module1.txt` | Core logic, settings, save commands, and Ribbon callbacks |
| `EyeCareApp.txt` | Word application event handlers |
| `EyeCareTint.txt` | Tracking for temporary page colors |
| `ThisDocument.txt` | Template document module |
| `CustomUI14.xml` | Ribbon definition |

## License and attribution

This project builds on Kasaliya's [word-eye-care-addin](https://github.com/Kasaliya/word-eye-care-addin). It retains the upstream copyright notice and is distributed under the [MIT License](LICENSE).
