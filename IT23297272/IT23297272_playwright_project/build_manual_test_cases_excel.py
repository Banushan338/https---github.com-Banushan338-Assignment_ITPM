"""
Generates the Option 2 manual test case workbook (35 scenarios).
Run: python build_manual_test_cases_excel.py
Requires: openpyxl (pip install openpyxl, or use .pydeps in this folder)
"""
from __future__ import annotations

import json
import sys
from pathlib import Path

_here = Path(__file__).resolve().parent
deps = _here / ".pydeps"
if not deps.is_dir():
    deps = _here.parent / ".pydeps"
if deps.is_dir():
    sys.path.insert(0, str(deps))

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

OUT_NAME = "Manual Test Cases for Option 2.xlsx"
ROOT = Path(__file__).resolve().parent
REPORT_JSON = ROOT / "verification_report.json"
OUT_PATH = ROOT / OUT_NAME
APP = "Pixels Suite (https://www.pixelssuite.com/)"

# 35 rows: 10 features × (2 Neg + 1 Pos) + 5 additional scenarios.
# The 36th overall scenario is the Playwright automation (CSV), not listed here.
ROWS: list[tuple[str, str, str, str, str, str, str, str]] = [
    # --- 1) Document conversion ---
    (
        "Neg_0001",
        APP,
        "Document conversion",
        "Upload a plain text file (.txt) on a document/image conversion tool that only accepts documents or images.",
        "The system rejects the upload or shows a clear message that the file type is not supported.",
        "",
        "",
        "Unsupported file types should be rejected with a visible validation or error message.",
    ),
    (
        "Neg_0002",
        APP,
        "Document conversion",
        "Attempt conversion without uploading any file (leave file input empty) and trigger convert/download.",
        "The system blocks the action and prompts the user to select a file first.",
        "",
        "",
        "Conversion should not proceed without a selected input file.",
    ),
    (
        "Pos_0003",
        APP,
        "Document conversion",
        "Upload a valid supported document (e.g. PDF or DOCX, per tool labels) and run the offered conversion.",
        "The tool accepts the file, processes without error, and provides a downloadable or viewable converted output.",
        "",
        "",
        "NA",
    ),
    # --- 2) PDF editing ---
    (
        "Neg_0004",
        APP,
        "PDF editing",
        "Upload a non-PDF file (e.g. .png) to the PDF editing feature.",
        "The tool rejects the file or states that a PDF is required.",
        "",
        "",
        "Only PDF inputs should be accepted for PDF-specific editing flows.",
    ),
    (
        "Neg_0005",
        APP,
        "PDF editing",
        "Open PDF editing with a valid PDF but submit/save with invalid data if the UI allows (e.g. empty required fields).",
        "The system validates input and shows an appropriate error without corrupting the session.",
        "",
        "",
        "Invalid edits should be caught by validation where applicable.",
    ),
    (
        "Pos_0006",
        APP,
        "PDF editing",
        "Upload a valid PDF and perform a simple supported edit (e.g. add text or highlight, per available tools) then export/save.",
        "The edit is applied and the user can download or preview the updated PDF.",
        "",
        "",
        "NA",
    ),
    # --- 3) Image resizing ---
    (
        "Neg_0007",
        APP,
        "Image resizing",
        "Upload a non-image file (e.g. .txt) to the image resizing tool.",
        "Upload is rejected or a message indicates unsupported file type.",
        "",
        "",
        "Same expectation as sample appendix: unsupported types should be clearly communicated.",
    ),
    (
        "Neg_0008",
        APP,
        "Image resizing",
        "Enter non-numeric or zero/negative values for width or height (if manual entry is available) and apply resize.",
        "The tool rejects invalid dimensions or shows validation; no broken preview.",
        "",
        "",
        "Dimensions must be positive numbers where user entry exists.",
    ),
    (
        "Pos_0009",
        APP,
        "Image resizing",
        "Upload a valid PNG, set new width/height (or percentage) within stated limits, and apply resize.",
        "Resized image appears in preview and can be downloaded with expected dimensions.",
        "",
        "",
        "NA",
    ),
    # --- 4) Cropping ---
    (
        "Neg_0010",
        APP,
        "Cropping",
        "Upload a non-image file to the crop tool.",
        "The tool rejects the upload or shows unsupported format message.",
        "",
        "",
        "Cropping should only accept supported image inputs.",
    ),
    (
        "Neg_0011",
        APP,
        "Cropping",
        "Define an invalid crop (e.g. zero-width selection or crop outside image bounds if the UI allows).",
        "The tool prevents apply or shows an error explaining the invalid selection.",
        "",
        "",
        "Crop region must be valid relative to image dimensions.",
    ),
    (
        "Pos_0012",
        APP,
        "Cropping",
        "Upload a valid PNG, select a valid rectangular region, and apply crop.",
        "Cropped preview updates and cropped image can be downloaded.",
        "",
        "",
        "NA",
    ),
    # --- 5) Compression ---
    (
        "Neg_0013",
        APP,
        "Compression",
        "Upload a .txt file to the PNG/image compressor.",
        "Unsupported type rejected with clear feedback.",
        "",
        "",
        "Compressor should validate file type.",
    ),
    (
        "Neg_0014",
        APP,
        "Compression",
        "Upload a corrupted or truncated PNG file.",
        "The tool reports failure to read/process the image instead of a silent hang.",
        "",
        "",
        "Corrupt inputs should surface a readable error.",
    ),
    (
        "Pos_0015",
        APP,
        "Compression",
        "Upload a valid PNG and run compression with default or moderate settings.",
        "Smaller file size or clear success state; download available.",
        "",
        "",
        "NA",
    ),
    # --- 6) Image format conversion ---
    (
        "Neg_0016",
        APP,
        "Image format conversion",
        "Upload a file type not supported by the chosen conversion pair (e.g. unsupported extension).",
        "Clear message that conversion is not available for this input.",
        "",
        "",
        "Tool should document supported pairs and reject others.",
    ),
    (
        "Neg_0017",
        APP,
        "Image format conversion",
        "Attempt conversion without selecting target format (if format choice exists).",
        "User is prompted to choose a target format or a sensible default is explained.",
        "",
        "",
        "Target format should be explicit or justified by UI defaults.",
    ),
    (
        "Pos_0018",
        APP,
        "Image format conversion",
        "Upload a valid PNG and convert to another supported format (e.g. JPG), then download.",
        "Converted output downloads/opens correctly.",
        "",
        "",
        "NA",
    ),
    # --- 7) Meme generation (More) ---
    (
        "Neg_0019",
        APP,
        "Meme generation",
        "Open meme generator and attempt generate/download with no image/template selected.",
        "Action blocked or validation message to complete required fields.",
        "",
        "",
        "Required inputs for meme flow should be enforced.",
    ),
    (
        "Neg_0020",
        APP,
        "Meme generation",
        "Enter extremely long caption text beyond reasonable limits (if no hard limit).",
        "Text is truncated, wrapped sensibly, or user warned; layout remains usable.",
        "",
        "",
        "Long text should not break layout without feedback.",
    ),
    (
        "Pos_0021",
        APP,
        "Meme generation",
        "Select template/base image, add short top/bottom text, and generate meme.",
        "Meme preview renders and can be downloaded.",
        "",
        "",
        "NA",
    ),
    # --- 8) Color picker (More) ---
    (
        "Neg_0022",
        APP,
        "Color picker",
        "Enter an invalid hex colour string (e.g. 'GGG' or '##12345') if manual entry exists.",
        "Invalid value rejected or corrected with explanation.",
        "",
        "",
        "Hex entry should follow #RRGGBB rules where applicable.",
    ),
    (
        "Neg_0023",
        APP,
        "Color picker",
        "Paste non-colour text into colour code field (e.g. a sentence).",
        "Tool does not treat it as valid colour; shows error or ignores invalid paste.",
        "",
        "",
        "Non-hex input should not silently pass as valid colour.",
    ),
    (
        "Pos_0024",
        APP,
        "Color picker",
        "Pick a colour from the palette or screen sampler (per UI) and copy/export the hex/RGB value.",
        "Displayed values match selection and copy action works.",
        "",
        "",
        "NA",
    ),
    # --- 9) Image rotation (More) ---
    (
        "Neg_0025",
        APP,
        "Image rotation",
        "Click rotate control before any image has been uploaded.",
        "No erroneous rotation state; message or disabled control indicates upload is needed.",
        "",
        "",
        "Rotate should require a loaded image.",
    ),
    (
        "Neg_0026",
        APP,
        "Image rotation",
        "Upload unsupported file type to rotation tool.",
        "Clear unsupported-type message.",
        "",
        "",
        "Same file-type expectations as other image tools.",
    ),
    (
        "Pos_0027",
        APP,
        "Image rotation",
        "Upload valid PNG and apply 90° rotation once or twice; confirm orientation in preview.",
        "Preview updates correctly; export reflects rotation.",
        "",
        "",
        "NA",
    ),
    # --- 10) Image flipping (More) ---
    (
        "Neg_0028",
        APP,
        "Image flipping",
        "Trigger flip (horizontal/vertical) with no image loaded.",
        "Control disabled or user prompted to upload first.",
        "",
        "",
        "Flip requires an image in context.",
    ),
    (
        "Neg_0029",
        APP,
        "Image flipping",
        "Upload non-image to flip tool.",
        "Rejected with appropriate messaging.",
        "",
        "",
        "Unsupported input handling consistent with other tools.",
    ),
    (
        "Pos_0030",
        APP,
        "Image flipping",
        "Upload valid PNG and apply horizontal flip; verify preview mirror, then download.",
        "Flipped image matches expected mirror; download succeeds.",
        "",
        "",
        "NA",
    ),
    # --- Five additional scenarios (flexible allocation) ---
    (
        "Pos_0031",
        APP,
        "Image resizing",
        "Upload PNG and use 'maintain aspect ratio' (or equivalent) when changing only width.",
        "Height adjusts proportionally in preview and output matches ratio within rounding.",
        "",
        "",
        "NA",
    ),
    (
        "Neg_0032",
        APP,
        "Cropping",
        "Upload image smaller than minimum crop size advertised (if any) or drag crop to minimum edge.",
        "Minimum size rule enforced or clear explanation shown.",
        "",
        "",
        "If site documents minimum dimensions, behaviour should match.",
    ),
    (
        "Pos_0033",
        APP,
        "Document conversion",
        "Convert same valid document twice in sequence to check idempotent UI (no stale state).",
        "Second run completes cleanly; no duplicate ghost files or broken buttons.",
        "",
        "",
        "Repeated use should leave UI in consistent state.",
    ),
    (
        "Neg_0034",
        APP,
        "PDF editing",
        "Upload very large PDF if below stated limit but heavy (stress UI only—no performance mark); observe responsiveness.",
        "UI remains responsive enough to navigate OR user sees progress/loading indicator.",
        "",
        "",
        "Heavy-but-valid files should not freeze UI without feedback (usability within assignment scope).",
    ),
    (
        "Pos_0035",
        APP,
        "Compression",
        "Compress PNG then immediately download without changing other options.",
        "One-click path works; filename and download start are clear.",
        "",
        "",
        "NA",
    ),
]


def build() -> Path:
    wb = Workbook()
    ws = wb.active
    ws.title = "Manual Test Cases"

    thin = Side(style="thin", color="FF808080")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    header_fill = PatternFill("solid", fgColor="FF2F5597")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFFFF")
    title_font = Font(name="Calibri", size=14, bold=True)
    normal_font = Font(name="Calibri", size=11)
    wrap = Alignment(wrap_text=True, vertical="top")
    center = Alignment(horizontal="center", vertical="top", wrap_text=True)

    ws.merge_cells("A1:H1")
    ws["A1"] = "Manual Test Cases for Option 2 — Functional & Usability Testing"
    ws["A1"].font = title_font
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")

    ws.merge_cells("A2:H2")
    ws["A2"] = (
        "Course: IT3040 ITPM  |  Application: Pixels Suite  |  "
        "Student Registration No.: __________________  |  Test execution date: __________________"
    )
    ws["A2"].font = Font(name="Calibri", size=10, italic=True)
    ws["A2"].alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    ws.merge_cells("A3:H3")
    ws["A3"] = (
        "Note: TC IDs use prefix Neg_ (negative) or Pos_ (positive). "
        "Record Actual output and Status after each manual run. "
        "The 36th scenario is automated (Playwright → execution_results.csv): PNG preview on image format conversion. "
        "Actual output / Status may be merged from verification_report.json after running verify_pixels_suite.py."
    )
    ws["A3"].font = Font(name="Calibri", size=10)
    ws["A3"].alignment = Alignment(wrap_text=True, vertical="top")

    headers = [
        "TC ID",
        "Application",
        "Feature Tested",
        "Input",
        "Expected output",
        "Actual output",
        "Status",
        "Assumption for Expected Output",
    ]
    header_row = 4
    for col, h in enumerate(headers, start=1):
        c = ws.cell(row=header_row, column=col, value=h)
        c.font = header_font
        c.fill = header_fill
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = border

    data_start = header_row + 1
    for i, row in enumerate(ROWS):
        r = data_start + i
        for col, val in enumerate(row, start=1):
            c = ws.cell(row=r, column=col, value=val)
            c.font = normal_font
            c.border = border
            if col == 7:  # Status
                c.alignment = center
            else:
                c.alignment = wrap

    widths = [14, 38, 22, 52, 48, 48, 12, 44]
    for idx, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(idx)].width = w

    ws.row_dimensions[1].height = 26
    ws.row_dimensions[2].height = 30
    ws.row_dimensions[3].height = 36
    ws.row_dimensions[header_row].height = 36
    for r in range(data_start, data_start + len(ROWS)):
        ws.row_dimensions[r].height = 72

    ws.freeze_panes = ws.cell(row=data_start, column=1)
    ws.auto_filter.ref = f"A{header_row}:H{data_start + len(ROWS) - 1}"

    status_range = f"G{data_start}:G{data_start + len(ROWS) - 1}"
    dv = DataValidation(
        type="list",
        formula1='"Pass,Fail,Blocked"',
        allow_blank=True,
        showDropDown=True,
    )
    dv.error = "Choose Pass, Fail, or Blocked."
    dv.errorTitle = "Invalid status"
    ws.add_data_validation(dv)
    dv.add(status_range)

    if REPORT_JSON.is_file():
        report = json.loads(REPORT_JSON.read_text(encoding="utf-8"))
        meta = report.pop("_meta", {})
        for r in range(data_start, data_start + len(ROWS)):
            tid = ws.cell(row=r, column=1).value
            if tid in report:
                entry = report[tid]
                ws.cell(row=r, column=6, value=entry.get("actual", ""))
                ws.cell(row=r, column=7, value=entry.get("status", ""))
        if meta.get("executed_utc"):
            ws["A2"].value = (
                "Course: IT3040 ITPM  |  Application: Pixels Suite  |  "
                "Student Registration No.: __________________  |  "
                f"Verification recorded (UTC): {meta['executed_utc']}"
            )

    OUT_PATH.parent.mkdir(parents=True, exist_ok=True)
    wb.save(OUT_PATH)
    return OUT_PATH


if __name__ == "__main__":
    path = build()
    print(f"Wrote: {path}")
    if not REPORT_JSON.is_file():
        print("Tip: run test_automation_ui/verify_pixels_suite.py then rebuild to merge Actual/Status.")
