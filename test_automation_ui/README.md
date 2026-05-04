# Pixels Suite — Option 2 Playwright automation

This folder contains the automated test for **IT3040 Assignment 1, Option 2**: verify **PNG preview** on **image format conversion** at `https://www.pixelssuite.com/convert-to-png` using a PNG test file.

## Prerequisites

- Python **3.11** or **3.12** (3.13 usually works with current Playwright builds).
- Google **Chrome** is optional; the script uses Playwright’s bundled **Chromium**.

## One-time setup

Open a terminal in **this directory** (`test_automation_ui`) and run:

```bash
python -m pip install -U pip
pip install -r requirements.txt
python -m playwright install chromium
```

## Run the automated scenario

From this directory:

```bash
python image_preview_test.py --url "https://www.pixelssuite.com/convert-to-png" --headless
```

Optional (visible browser, slower steps for demos):

```bash
python image_preview_test.py --url "https://www.pixelssuite.com/convert-to-png" --slow-mo-ms 2000
```

## Outputs

| Output | Description |
|--------|-------------|
| `execution_results.csv` | One data row plus header: file type, path, preview flag, **PASS**/**FAIL**, screenshot path. |
| `result/preview_pass.png` | Full-page screenshot when preview is detected (**PASS**). |
| `result/preview_fail.png` | Screenshot when preview is not detected (**FAIL**). |
| `result/preview_error.png` | Screenshot if the run throws (e.g. timeout). |

A tiny `sample.png` is created automatically if you do not pass `--png`.

## Optional: regenerate manual Excel results

From this folder (repository root):

```bash
python verify_pixels_suite.py
python build_manual_test_cases_excel.py
```

`verify_pixels_suite.py` writes `verification_report.json`; the Excel builder merges **Actual output** and **Status** for each TC ID when that file is present.

## What to submit (Option 2)

Include in your CourseWeb zip (after renaming with your **registration number** as instructed):

| Item | In this folder |
|------|----------------|
| Playwright project (this repo) | all files + `README.md` |
| `execution_results.csv` | one automated run row |
| `result/preview_pass.png` (or `preview_fail.png`) | screenshot from the run |
| `Manual Test Cases for Option 2.xlsx` | 35 manual scenarios |
| `GIT_REPOSITORY_LINK.txt` | public clone URL of this project on GitHub/GitLab |

## Git repository for submission

Create a **public** GitHub (or similar) repository, push this folder as the project root, then edit `GIT_REPOSITORY_LINK.txt` with your real clone URL before zipping.
