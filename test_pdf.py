"""Exercise the add-in's PDF export in Word and inspect every rendered page."""
import os
from pathlib import Path

import pymupdf

from test_main import DOCX, NO_SAVE, check, is_tinted, package_background, wait_for

WHITE = (255, 255, 255)
CREAM = (255, 242, 226)
MINT = (172, 227, 198)
AUTHOR = (225, 186, 155)
INK = (32, 84, 154)
PAGE_MARKERS = ("FIRST-PAGE", "MIDDLE-PAGE", "FINAL-PAGE")
UNSAVED = "LIVE-EDIT"


def word_rgb(channels):
    red, green, blue = channels
    return red | green << 8 | blue << 16


def pdf_rgb(color):
    return tuple(round(value * 255) for value in color)


def page_background(page):
    # White is implicit on a PDF page without a background paint operation.
    background = WHITE
    interior = page.rect + (1, 1, -1, -1)
    for drawing in page.get_drawings():
        if drawing["fill"] is not None and interior in drawing["rect"]:
            assert drawing["fill_opacity"] == 1
            background = pdf_rgb(drawing["fill"])
    return background


def check_marker_color(page, marker):
    # Word may split a marker into multiple text runs that use the same ink.
    boxes = page.search_for(marker)
    assert boxes
    spans = [span for span in page.get_texttrace()
             if any(box.intersects(span["bbox"]) for box in boxes)]
    assert spans and all(pdf_rgb(span["color"]) == INK for span in spans), (marker, spans)


def render_page_background(path, page):
    preview = os.environ.get("EYECARE_PDF_PREVIEW_DIR")
    if preview:
        Path(preview).mkdir(parents=True, exist_ok=True)
    pixmap = page.get_pixmap(colorspace=pymupdf.csRGB, alpha=False)
    if preview:
        pixmap.save(str(Path(preview) / f"{path.stem}-page-{page.number + 1}.png"))
    width, height = pixmap.width, pixmap.height
    background = page_background(page)
    colors = {
        tuple(pixmap.pixel(x, y))
        for x in (8, width // 2, width - 9)
        for y in (8, height // 2, height - 9)
    }
    # Rasterizers can quantize the same PDF operand to an adjacent 8-bit value.
    assert all(max(abs(a - b) for a, b in zip(color, background)) <= 1
               for color in colors), (path.name, page.number, colors, background)
    return width, height, background


def inspect_pdf(path, *, live_edit=False, expected=None):
    result = []
    with pymupdf.open(path) as pdf:
        assert not pdf.is_repaired, f"{path.name}: malformed PDF"
        assert len(pdf) == len(PAGE_MARKERS), (path.name, len(pdf))
        for index, page in enumerate(pdf):
            text = page.get_text()
            assert "PDF-HEADER" in text and "PDF-FOOTER" in text, (path.name, index, text)
            assert [m for m in PAGE_MARKERS if m in text] == [PAGE_MARKERS[index]], text
            assert (UNSAVED in text) == (live_edit and index == len(pdf) - 1), text
            check_marker_color(page, PAGE_MARKERS[index])
            width, height, background = render_page_background(path, page)
            if expected is not None:
                assert background == expected, (path.name, index, background, expected)
            result.append((width, height, background))
    return result


def fill_document(doc):
    doc.Content.Text = "\f".join(PAGE_MARKERS)
    doc.Content.Font.Name = "Arial"
    doc.Content.Font.Size = 22
    doc.Content.Font.Bold = True
    doc.Content.Font.Color = word_rgb(INK)
    doc.Sections(1).Headers(1).Range.Text = "PDF-HEADER"
    doc.Sections(1).Footers(1).Range.Text = "PDF-FOOTER"
    doc.Repaginate()
    assert doc.ComputeStatistics(2) == len(PAGE_MARKERS)


def run(word, work):
    check("未设置 PDF 选项时默认不导出护眼色", not word.Run("EyeCare_PdfTintEnabled"))
    initial_print = word.Options.PrintBackgrounds
    try:
        check_plain(word, work)
        check_authored(word, work)
        check_mixed_layout(word, work)
    finally:
        word.Options.PrintBackgrounds = initial_print
        word.Run("EyeCare_SetPdfTint", False)
        word.Run("EyeCare_SetRGB", "#FFF2E2")


def check_plain(word, work):
    source = work / "PDF 测试.docx"
    doc = word.Documents.Add()
    try:
        fill_document(doc)
        doc.SaveAs2(str(source), DOCX)
        assert wait_for(lambda: is_tinted(doc))
        saved_bytes = source.read_bytes()
        assert package_background(source) is None
        assert doc.Saved
        word.Options.PrintBackgrounds = True
        default_path = work / "PDF 默认.pdf"
        word.Run("EyeCare_ExportPdfTo", str(default_path))
        inspect_pdf(default_path, expected=WHITE)
        check("默认导出为三页白底，页序、页眉页脚和文字颜色正确", doc.Saved and is_tinted(doc))

        word.Run("EyeCare_SetPdfTint", True)
        word.Options.PrintBackgrounds = False
        cream_path = work / "cream.pdf"
        word.Run("EyeCare_ExportPdfTo", str(cream_path))
        inspect_pdf(cream_path, expected=CREAM)
        check("开启后导出默认米色，同时保留已保存状态和 Word 打印设置",
              doc.Saved and is_tinted(doc) and not word.Options.PrintBackgrounds)

        assert word.Run("EyeCare_SetRGB", "#ACE3C6")
        doc.Content.InsertAfter(" " + UNSAVED)
        doc.Range(1, 4).Select()
        for tint in (False, True):
            word.Run("EyeCare_SetPdfTint", tint)
            assert bool(word.Run("EyeCare_PdfTintEnabled")) == tint
            for print_background in (False, True):
                word.Options.PrintBackgrounds = print_background
                path = work / f"tint-{int(tint)}-print-{int(print_background)}.pdf"
                word.Run("EyeCare_ExportPdfTo", str(path))
                inspect_pdf(path, live_edit=True, expected=MINT if tint else WHITE)
                check(f"PDF 护眼色={tint}、Word 打印背景={print_background}：逐页内容与颜色正确",
                      bool(word.Options.PrintBackgrounds) == print_background
                      and not doc.Saved and is_tinted(doc, word_rgb(MINT))
                      and word.ActiveDocument.FullName == str(source)
                      and doc.Content.Text.rstrip().endswith(UNSAVED)
                      and source.read_bytes() == saved_bytes)

        word.Options.PrintBackgrounds = False
        for tint in (False, True):
            word.Run("EyeCare_SetPdfTint", tint)
            assert not word.Run("EyeCare_ExportPdfTo", str(work / "missing-folder" / "failure.pdf"))
            check(f"PDF export failure restores the editor and print settings (tint={tint})",
                  not word.Options.PrintBackgrounds and not doc.Saved and is_tinted(doc, word_rgb(MINT))
                  and source.read_bytes() == saved_bytes)
            retry = work / f"retry-{int(tint)}.pdf"
            word.Run("EyeCare_ExportPdfTo", str(retry))
            inspect_pdf(retry, live_edit=True, expected=MINT if tint else WHITE)

        word.Run("EyeCare.EyeCareCore.EyeCare_Toggle")
        try:
            for tint in (False, True):
                word.Run("EyeCare_SetPdfTint", tint)
                path = work / f"screen-off-{int(tint)}.pdf"
                word.Run("EyeCare_ExportPdfTo", str(path))
                inspect_pdf(path, live_edit=True, expected=WHITE)
                check(f"An untinted document exports with its own background (tint={tint})",
                      not doc.Saved and not is_tinted(doc, word_rgb(MINT))
                      and source.read_bytes() == saved_bytes)
        finally:
            word.Run("EyeCare.EyeCareCore.EyeCare_Toggle")
    finally:
        doc.Close(NO_SAVE)


def check_authored(word, work):
    source = work / "authored.docx"
    doc = word.Documents.Add()
    try:
        fill_document(doc)
        fill = doc.Background.Fill
        fill.Solid()
        fill.ForeColor.RGB = word_rgb(AUTHOR)
        fill.Visible = -1
        doc.SaveAs2(str(source), DOCX)
    finally:
        doc.Close(NO_SAVE)
    saved_bytes = source.read_bytes()
    assert package_background(source) is not None

    doc = word.Documents.Open(str(source), AddToRecentFiles=False)
    try:
        for print_background in (False, True):
            word.Options.PrintBackgrounds = print_background
            native_path = work / f"native-author-{int(print_background)}.pdf"
            doc.ExportAsFixedFormat(str(native_path), 17)
            native_pages = inspect_pdf(native_path)
            if print_background:
                assert all(page[2] == AUTHOR for page in native_pages), native_pages
            for tint in (False, True):
                word.Run("EyeCare_SetPdfTint", tint)
                path = work / f"author-{int(print_background)}-{int(tint)}.pdf"
                word.Run("EyeCare_ExportPdfTo", str(path))
                check(f"原有页面颜色与 Word 原生导出一致（PDF 护眼色={tint}、打印背景={print_background}）",
                      inspect_pdf(path) == native_pages and doc.Saved
                      and bool(word.Options.PrintBackgrounds) == print_background
                      and source.read_bytes() == saved_bytes)
    finally:
        doc.Close(NO_SAVE)


def mixed_pages(path, expected_color):
    with pymupdf.open(path) as pdf:
        assert not pdf.is_repaired and len(pdf) == 3, (path.name, len(pdf))
        layout = []
        for page in pdf:
            width, height, color = render_page_background(path, page)
            assert color == expected_color, (path.name, page.number, color, expected_color)
            assert (width > height) == (page.number == 2), (width, height)
            layout.append((tuple(page.rect), page.get_text().strip()))
        assert "PORTRAIT-FIRST" in layout[0][1]
        assert layout[1][1] == "", (path.name, "middle page must be empty", layout[1])
        assert "Table row" in layout[2][1] and "Landscape cell" in layout[2][1]
        return layout


def check_mixed_layout(word, work):
    doc = word.Documents.Add()
    try:
        word.Run("EyeCare.EyeCareCore.EyeCare_Toggle")
        try:
            # A manual page break leaves a blank portrait page before the section break.
            doc.Sections(1).PageSetup.Orientation = 0
            doc.Content.Text = "PORTRAIT-FIRST\f\r"
            end = doc.Content.End - 1
            doc.Sections.Add(doc.Range(end, end), 2)
            doc.Sections(2).PageSetup.Orientation = 1
            end = doc.Content.End - 1
            table = doc.Tables.Add(doc.Range(end, end), 1, 2)
            table.Cell(1, 1).Range.Text = "Table row"
            table.Cell(1, 2).Range.Text = "Landscape cell"
            doc.Repaginate()
            native = work / "mixed-native.pdf"
            doc.ExportAsFixedFormat(str(native), 17)
            baseline = mixed_pages(native, WHITE)
        finally:
            word.Run("EyeCare.EyeCareCore.EyeCare_Toggle")

        assert word.Run("EyeCare_SetRGB", "#ACE3C6")
        assert is_tinted(doc, word_rgb(MINT))
        for tint in (False, True):
            word.Run("EyeCare_SetPdfTint", tint)
            path = work / f"mixed-{int(tint)}.pdf"
            word.Run("EyeCare_ExportPdfTo", str(path))
            check(f"Blank page, table, section orientations and text match native Word (tint={tint})",
                  mixed_pages(path, MINT if tint else WHITE) == baseline)
    finally:
        doc.Close(NO_SAVE)
