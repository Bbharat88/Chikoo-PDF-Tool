# Chikoo PDF Tool v2.9.0

Developed by Bharat Bhushan.

Offline desktop app (Windows and macOS): continuous multi-page PDF viewer, sign PDFs with images, rotate pages, OCR,
visual merge & export, split, resize, convert to / from layout- & table-preserved Word, PowerPoint, Excel & Text,
and trace who edited a file. Nothing is uploaded; everything runs locally.

## What's new in 2.9
- **Fixed CONVERT PDF Drop-down:** Fixed the tuple-unpacking crash in `ConvertPopup` so the `CONVERT FROM PDF` menu opens cleanly every time.
- **Edit PDF Button Wired In:** Added the **Edit PDF** action to the left panel card so smart style-matched text editing is immediately accessible.
- **OCR Repeated Words:** Removed the substring duplicate skip in `ocr_engine.py` so every repeated word on a page is indexed and searchable.
- **Responsive Split-View Window:** Lowered minimum window size so desktop split/group views resize cleanly.
- **Expanded Fonts & Underline Support:** Expanded `TEXT_FONTS` with 23 font options and initialized `underline` on text annotations.

## What's new in 2.7
- **Rotate text boxes:** select a text box and drag the round knob above it to rotate (hold Shift for 15° steps; it snaps at 0 / 90 / 180°), or use the two rotate buttons on the format bar for 90° turns. The saved PDF has the text rotated exactly as shown. Text boxes also turn with the page when you rotate a page.

## What's new in 2.6
- **Add Text works directly on the page.** Click **Add Text** and a text box appears on the page you are viewing with the sample text "Your text here 1" already selected: just type to replace it. No dialog. Double-click a box to edit it again; click outside to finish. Drag the box to move it and the 8 blue handles to resize it (the box grows with its text and the text wraps). An emptied box is removed.
- **Floating format bar** (top of the page view, shown while a text box is selected): font, size, **B** / *I*, colour swatches and a custom colour.
- **What you see is what is saved:** the text is left-aligned and wrapped with the same font metrics in the preview and in the saved PDF. Text uses PDF's built-in fonts (Helvetica / Times / Courier), so Latin text only for now.
- **New Chikoo app icon** (the fruit and leaf) for the window, taskbar, Windows `.exe` and macOS `.app`. The previous icon file was a page screenshot by mistake.

## What's new in 2.5
- **8-Handle Text Box Styling:** Placed text boxes render transparently over the PDF with a crisp sky-blue outline and 8 rounded blue square resize handles around the perimeter.
- **Complete Cross-Platform Packaging:** Includes `build_windows.bat`, `run_windows.bat`, `build_macos.sh`, `run_macos.command`, and bundled Chikoo icon assets (`assets/chikoo_icon.ico` and `assets/chikoo_icon.png`).

## What's new in 2.4
- **Reliable `--onedir` Windows Build:** Updated `build_windows.bat` with explicit hidden imports, Python launcher fallback, and frozen `_MEIPASS` icon asset resolution.

## What's new in 2.3
- **Text Box Appearance:** Placed text boxes render with a solid blue highlight fill, white text, a thin sky-blue border, and a blue circular rotation knob above the top-left edge.
- **Chikoo App Icon:** Updated window, dialog, and PyInstaller build icon to the Chikoo fruit & leaf icon.

## What's new in 2.2
- **Lean Merge Dialog with Drag-to-Position Reordering:** Hold and drag any uploaded PDF card to any order (1st, 2nd, 3rd…) or use step arrows, then click **Merge**.
- **Opens Directly in PDF View:** Merging no longer triggers a direct save prompt; the merged PDF opens right in the main viewer so you can apply signatures, text, rotation, or OCR before saving.

## What's new in 2.1
- **Add & Edit Text on PDF:** Place custom text boxes on any page (font, size, bold/italic, colour), drag to position, drag handles/knob to resize or rotate, double-click to edit, Delete to remove, and save into the exported PDF.
- **Multi-Word & Phrase Search:** Search now supports full space-separated phrases (such as `Delhi Metro Rail Corporation Limited`), including phrases spanning across line breaks.

## What's new in 2.0
- **Continuous Multi-Page Document View & Proportional Scrollbar:** All pages in the PDF are stacked continuously in the document canvas. The scrollbar thumb now scales automatically according to the total number of pages in the document, and two-finger touchpad/trackpad scrolling glides smoothly from page 1 through the last page while updating the page indicator automatically.
- **Full Table & Layout Preservation Across All Conversions (Word, PowerPoint, Excel & Text):**
  - **PDF to Word (`.docx`):** Automatically runs OCR on scanned pages, strips full-page raster scan backgrounds so scanned images are never pasted into Word, reconstructs vector ruling tables via `pdf2docx`, and rebuilds borderless/scanned multi-column tables into true bordered Word tables (`Table Grid`) with aligned rows and columns.
  - **PDF to PowerPoint (`.pptx`):** Reconstructs detected tables as native editable PowerPoint tables alongside positioned editable text boxes.
  - **PDF to Excel (`.xlsx`):** Extracts both ruled vector tables and spatially aligned OCR tables into separate formatted worksheets with styled headers and auto-fitted columns.
  - **PDF to Plain Text (`.txt`):** Preserves table rows and column boundaries cleanly.

## What's new in 1.9
- **Visual Card-Based Merge & Export Workspace:** Uploaded PDFs appear as clean document cards with first-page thumbnails, page counts, file sizes, reordering arrows, a dashed **+ Add more files** slot, a floating red **+** action button with file-count badge, an **A–Z** sort button, and an integrated **OCR & Formatting Options** card.

## Build (Windows)
1. Install 64-bit Python 3.11 or 3.12 (tick "Add to PATH").
2. Extract this folder and double-click `build_windows.bat` (internet needed only for the first build).
3. Run `dist\Chikoo PDF Tool\Chikoo PDF Tool.exe`.
To run without building: `pip install -r requirements.txt` then `python chikoo_pdf_tool.py [file.pdf]`.

## Build (macOS)
1. Install Python 3.11 or 3.12 (python.org installer, or `brew install python@3.12`). macOS 11 or later.
2. Open Terminal in this folder and run `./build_macos.sh` (internet needed only for the first build).
3. Open `dist/Chikoo PDF Tool.app` (copy it to Applications).
To run without building: double-click `run_macos.command`, or `pip install -r requirements.txt` then `python3 chikoo_pdf_tool.py [file.pdf]`.
