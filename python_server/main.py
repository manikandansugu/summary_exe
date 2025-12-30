import os
import shutil
import zipfile
import py7zr
from pathlib import Path
from typing import List
import time


from fastapi import FastAPI, File, UploadFile, HTTPException, BackgroundTasks
from fastapi.responses import JSONResponse, FileResponse
from starlette.middleware.cors import CORSMiddleware


from openpyxl import load_workbook
from openpyxl.drawing.image import Image
from openpyxl.styles import Font, Alignment
from openpyxl.utils import get_column_letter
from PIL import Image as PILImage
from io import BytesIO


from selenium import webdriver
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.chrome.service import Service
from webdriver_manager.chrome import ChromeDriverManager


import threading
import base64
import re


app = FastAPI()


app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)


# Use absolute path for temp directory
BASE_DIR = Path(__file__).parent
TEMP_DIR = BASE_DIR / "temp"
TEMP_DIR.mkdir(exist_ok=True)


KEYWORDS = ["result", "summary"]
TARGET_SHEET_NAME = "単体テスト結果サマリー(コア終了)"
TARGET_COLUMN_HEADER = "対象ユニット↓"
MCDC_COLUMN_HEADER = "MC/DCカバレッジ"
STATUS_COLUMN_HEADER = "合否↓"


progress_data = {"percentage": 0, "status": "Idle"}
progress_lock = threading.Lock()
last_result = {"file_path": None, "file_name": None, "process_result": None}


def set_progress(percentage: int, status: str | None = None):
    """Update progress data with thread safety"""
    with progress_lock:
        pct = max(0, min(100, int(percentage)))
        progress_data["percentage"] = pct
        if status is not None:
            progress_data["status"] = status


def get_progress():
    """Get current progress data"""
    with progress_lock:
        return dict(progress_data)


def get_windows_file_url(path: Path) -> str:
    """Convert Windows path to file URL"""
    abs_path = path.resolve()
    posix_path = abs_path.as_posix().replace(" ", "%20")
    return f"file:///{posix_path}"


def get_unix_file_url(path: Path) -> str:
    """Convert Unix path to file URL"""
    return f"file://{path.resolve()}"


def normalize_unit_name(unit_name: str) -> str:
    """Normalize unit name for matching with directory names"""
    name = unit_name.lower()
    name = (
        name.replace(".c", "").replace(".h", "").replace(".cpp", "").replace(".hpp", "")
    )
    name = re.sub(r"[_\-\s]", "", name)
    return name


def extract_kansu_me_from_html(html_path: Path) -> str | None:
    """
    Read HTML file and extract the value of the row labeled '関数名'.
    This is done with a simple regex/text search, no full HTML parser to keep deps minimal.
    """
    try:
        text = html_path.read_text(encoding="utf-8", errors="ignore")
    except Exception:
        return None

    # Very rough extraction:
    # - try to find '関数名' and capture the text that follows, ignoring tags.
    # This may need tuning based on actual HTML structure.
    # Example pattern: 関数名</td><td>rswitch.c/rswitch2_serdes_write
    m = re.search(r"関数名[^<]*</[^>]*>\s*<[^>]*>\s*([^<\r\n]+)", text)
    if m:
        return m.group(1).strip()

    # Fallback: look for plain text line with '関数名' and take the rest of the line
    lines = text.splitlines()
    for line in lines:
        if "関数名" in line:
            # remove tags
            cleaned = re.sub(r"<[^>]+>", " ", line)
            cleaned = cleaned.replace("関数名", "")
            cleaned = cleaned.strip()
            if cleaned:
                return cleaned
    return None


def take_html_screenshot(html_file_path: Path):
    """Take full-page screenshot in Page Break Preview with 85% zoom"""
    driver = None
    try:
        chrome_options = Options()
        chrome_options.add_argument("--headless=new")
        chrome_options.add_argument("--no-sandbox")
        chrome_options.add_argument("--disable-dev-shm-usage")
        chrome_options.add_argument("--disable-gpu")
        chrome_options.add_argument("--hide-scrollbars")
        chrome_options.add_argument("--force-device-scale-factor=1")

        # Font rendering improvements
        chrome_options.add_argument("--font-render-hinting=none")
        chrome_options.add_argument("--disable-font-subpixel-positioning")
        chrome_options.add_argument("--disable-lcd-text")

        # Ensure text rendering quality
        chrome_options.add_argument("--force-color-profile=srgb")
        chrome_options.add_argument(
            "--disable-features=FontPreloadTimer,OptimizeForPrefetchedResources"
        )

        # Windows-specific optimizations
        if os.name == "nt":
            chrome_options.add_argument("--disable-blink-features=AutomationControlled")
            chrome_options.add_argument("--disable-features=VizDisplayCompositor")
            chrome_options.add_argument("--log-level=3")
            chrome_options.add_experimental_option(
                "excludeSwitches", ["enable-logging"]
            )
            chrome_options.add_experimental_option(
                "prefs",
                {
                    "plugins.always_open_pdf_externally": True,
                    "download.prompt_for_download": False,
                    "profile.default_content_setting_values.stylesheets": 1,
                    "profile.default_content_setting_values.images": 1,
                    "profile.default_content_setting_values.fonts": 1,
                },
            )

        chrome_options.add_argument("--wait-for-browser")

        try:
            service = Service(ChromeDriverManager().install())
            driver = webdriver.Chrome(service=service, options=chrome_options)
        except Exception as e:
            print(f"WebDriverManager failed: {e}")
            try:
                driver = webdriver.Chrome(options=chrome_options)
            except Exception as fallback_error:
                print(f"System ChromeDriver failed: {fallback_error}")
                return None

        driver.set_window_size(1920, 1080)

        if os.name == "nt":
            file_url = get_windows_file_url(html_file_path)
        else:
            file_url = get_unix_file_url(html_file_path)

        print(f"Loading URL: {file_url}")
        driver.get(file_url)

        time.sleep(2)

        driver.execute_script(
            """
            function setPageBreakPreview() {
                const originalStyles = {
                    margin: document.body.style.margin,
                    padding: document.body.style.padding,
                    backgroundColor: document.body.style.backgroundColor,
                    zoom: document.body.style.zoom,
                    transform: document.body.style.transform,
                    transformOrigin: document.body.style.transformOrigin
                };

                // Plain white page, no pattern
                document.body.style.backgroundColor = '#ffffff';
                document.body.style.margin = '0';
                document.body.style.padding = '0';
                document.body.style.border = 'none';

                // Reset table/cell borders so no grid is rendered
                const tables = document.getElementsByTagName('table');
                for (let table of tables) {
                    table.style.border = 'none';
                    table.style.borderCollapse = 'collapse';
                    table.style.boxShadow = 'none';
                    table.style.backgroundImage = 'none';
                }

                const cells = document.querySelectorAll('th, td');
                for (let cell of cells) {
                    cell.style.border = 'none';
                    cell.style.boxShadow = 'none';
                    cell.style.backgroundImage = 'none';
                }

                // Remove any existing overlay/indicators (no dashed/page grid)
                const oldOverlay = document.getElementById('pageBreakOverlay');
                if (oldOverlay) oldOverlay.remove();
                const oldIndicators = document.getElementById('pageBreakIndicators');
                if (oldIndicators) oldIndicators.remove();

                // Do NOT add any new overlay or dashed frame here

                if (document.fonts && document.fonts.ready) {
                    document.fonts.ready.then(() => {
                        console.log('Fonts loaded for plain preview');
                    });
                }

                return originalStyles;
            }



            window.originalStyles = setPageBreakPreview();

            const images = document.getElementsByTagName('img');
            let loadedCount = 0;
            const totalImages = images.length;

            if(totalImages === 0) {
                console.log('No images to load');
                return;
            }

            for(let img of images) {
                if(img.complete) {
                    loadedCount++;
                } else {
                    img.addEventListener('load', () => {
                        loadedCount++;
                        console.log(`Image loaded: ${loadedCount}/${totalImages}`);
                    });
                    img.addEventListener('error', () => {
                        loadedCount++;
                                                console.log(`Image failed to load: ${loadedCount}/${totalImages}`);
                    });
                }
            }
        """
        )

        time.sleep(3)

        images = driver.execute_script(
            "return document.getElementsByTagName('img').length;"
        )
        if images > 0:
            time.sleep(2)

        width = driver.execute_script(
            """
            const body = document.body;
            const html = document.documentElement;

            const width = Math.max(
                body.scrollWidth,
                body.offsetWidth,
                html.clientWidth,
                html.scrollWidth,
                html.offsetWidth
            );

            const height = Math.max(
                body.scrollHeight,
                body.offsetHeight,
                html.clientHeight,
                html.scrollHeight,
                html.offsetHeight
            );

            const scaledWidth = width * 0.85;
            const scaledHeight = height * 0.85;

            return {
                width: Math.ceil(scaledWidth) + 40,
                height: Math.ceil(scaledHeight) + 40
            };
        """
        )

        window_width = int(width["width"])
        window_height = int(width["height"])

        window_width = max(window_width, 1200)
        window_height = max(window_height, 800)

        print(f"Setting window size to: {window_width}x{window_height}")
        driver.set_window_size(window_width, window_height)

        time.sleep(2)

        screenshot = driver.get_screenshot_as_png()
        image = PILImage.open(BytesIO(screenshot))

        from PIL import ImageOps

        image = ImageOps.expand(image, border=10, fill="white")

        img_byte_arr = BytesIO()
        image.save(img_byte_arr, format="PNG", dpi=(300, 300))
        img_byte_arr.seek(0)

        driver.execute_script(
            """
            const overlay = document.getElementById('pageBreakOverlay');
            const indicators = document.getElementById('pageBreakIndicators');
            if(overlay) overlay.remove();
            if(indicators) indicators.remove();

            if(window.originalStyles) {
                document.body.style.margin = window.originalStyles.margin;
                document.body.style.padding = window.originalStyles.padding;
                document.body.style.backgroundColor = window.originalStyles.backgroundColor;
                document.body.style.transform = window.originalStyles.transform;
                document.body.style.transformOrigin = window.originalStyles.transformOrigin;
            }
        """
        )

        driver.quit()
        return img_byte_arr

    except Exception as e:
        import traceback

        traceback.print_exc()
        print(f"Screenshot error: {e}")
        if driver:
            try:
                driver.quit()
            except:
                pass
        return None


def extract_archive(archive_path: Path, extract_dir: Path):
    try:
        if archive_path.suffix.lower() == ".zip":
            with zipfile.ZipFile(archive_path, "r") as zip_ref:
                zip_ref.extractall(extract_dir)
        elif archive_path.suffix.lower() == ".7z":
            with py7zr.SevenZipFile(archive_path, mode="r") as archive:
                archive.extractall(path=extract_dir)
        else:
            return False
        return True
    except Exception:
        import traceback

        traceback.print_exc()
        return False


def find_html_for_unit(
    archive_path: Path, unit_name: str, second_level_folder_name: str
):
    """
    Find HTML file for a specific unit.
    Handle the case where archive extracts with duplicate folder name.
    """
    try:
        extract_dir = archive_path.parent / f"{archive_path.stem}_extracted"
        if not extract_dir.exists():
            if not extract_archive(archive_path, extract_dir):
                return None

        normalized_unit = normalize_unit_name(unit_name)
        print(f"Looking for HTML for unit: {unit_name}")
        print(
            f"Second level folder name (looking for this folder): {second_level_folder_name}"
        )
        print(f"Extract dir: {extract_dir}")

        # Check if there's a folder with same name as archive inside extract_dir
        base_search_dir = extract_dir
        duplicate_folder = extract_dir / archive_path.stem
        if duplicate_folder.exists() and duplicate_folder.is_dir():
            base_search_dir = duplicate_folder
            print(f"Found archive-name folder: {duplicate_folder}")

        # The folder we're looking for: second_level_folder_name (e.g., "rswitch.c")
        target_folder_name = second_level_folder_name  # Keep the .c extension

        # Priority 1: Look in OutputTestResults/TestCoverLog/{target_folder_name}
        target_path_1 = (
            base_search_dir / "OutputTestResults" / "TestCoverLog" / target_folder_name
        )
        print(f"Priority 1 - Looking for: {target_path_1}")

        if target_path_1.exists() and target_path_1.is_dir():
            print(f"✓ Found target folder: {target_path_1}")
            html_files = list(target_path_1.glob("*.html"))
            if html_files:
                print(f"✓ Found {len(html_files)} HTML files")
                return html_files[0]  # Return first HTML file
            else:
                print(f"✗ No HTML files in {target_folder_name} folder")

        # Priority 2: Look in TestCoverLog/{target_folder_name}
        target_path_2 = base_search_dir / "TestCoverLog" / target_folder_name
        print(f"Priority 2 - Looking for: {target_path_2}")

        if target_path_2.exists() and target_path_2.is_dir():
            print(f"✓ Found target folder: {target_path_2}")
            html_files = list(target_path_2.glob("*.html"))
            if html_files:
                print(f"✓ Found {len(html_files)} HTML files")
                return html_files[0]
            else:
                print(f"✗ No HTML files in {target_folder_name} folder")

        # Priority 3: Search for any folder named like second_level_folder_name
        print(f"Priority 3 - Searching for folders named like: {target_folder_name}")
        for item in base_search_dir.rglob("*"):
            if item.is_dir():
                # Compare directory names (case-insensitive, with .c extension)
                if item.name.lower() == target_folder_name.lower():
                    html_files = list(item.glob("*.html"))
                    if html_files:
                        print(
                            f"✓ Found matching folder: {item} with {len(html_files)} HTML files"
                        )
                        return html_files[0]

        # Priority 4: Search in TestCoverLog for any HTML files
        print("Priority 4 - Searching for any HTML files in TestCoverLog")
        for testcoverlog_dir in base_search_dir.rglob("TestCoverLog"):
            if testcoverlog_dir.is_dir():
                html_files = list(testcoverlog_dir.rglob("*.html"))
                if html_files:
                    print(f"✓ Found {len(html_files)} HTML files in TestCoverLog")
                    return html_files[0]

        print(f"✗ No HTML files found for {unit_name}")
        return None

    except Exception as e:
        import traceback

        traceback.print_exc()
        print(f"Error in find_html_for_unit: {e}")
        return None


def _select_best_html(self, html_files: List[Path], archive_path: Path) -> Path:
    """Select the best HTML file from a list"""
    if not html_files:
        return None

    if len(html_files) == 1:
        print(f"Using only HTML file: {html_files[0]}")
        return html_files[0]

    # Try to match by archive name
    archive_stem = archive_path.stem
    archive_stem_norm = normalize_unit_name(archive_stem)

    for html_path in html_files:
        kansu = extract_kansu_me_from_html(html_path)
        if kansu:
            kansu_norm = normalize_unit_name(kansu)
            if archive_stem_norm in kansu_norm or kansu_norm in archive_stem_norm:
                print(f"Selected HTML by 関数名 match: {html_path} (関数名={kansu})")
                return html_path

    # Try to match by file name
    for html_path in html_files:
        html_name_norm = normalize_unit_name(html_path.stem)
        if archive_stem_norm in html_name_norm or html_name_norm in archive_stem_norm:
            print(f"Selected HTML by name match: {html_path}")
            return html_path

    # Return first HTML
    print(f"Using first HTML file: {html_files[0]}")
    return html_files[0]


def find_test_results_archives(second_level_folder: Path):
    test_results_folder = second_level_folder / "TestResults"
    if not test_results_folder.exists():
        return []
    return list(test_results_folder.glob("*.zip")) + list(
        test_results_folder.glob("*.7z")
    )


def find_and_copy_first_level_xlsx_with_keywords(parent_dir: Path, keywords):
    copied_files: list[Path] = []
    for item in parent_dir.iterdir():
        if item.is_file() and item.suffix == ".xlsx" and not item.name.startswith("~$"):
            name = item.stem.lower()
            if any(word in name for word in keywords):
                copy_path = item.with_name(f"{item.stem}_copy{item.suffix}")
                shutil.copy2(item, copy_path)
                copied_files.append(copy_path)
    return copied_files


def count_files_by_type(folder_path: Path):
    total_files = 0
    c_files = 0
    h_files = 0
    try:
        for item in folder_path.rglob("*"):
            if item.is_file():
                total_files += 1
                if item.suffix.lower() == ".c":
                    c_files += 1
                elif item.suffix.lower() == ".h":
                    h_files += 1
    except Exception:
        import traceback

        traceback.print_exc()
    return total_files, c_files, h_files


def setup_sheet_formatting(sheet):
    from openpyxl.worksheet.pagebreak import Break

    sheet.page_setup.paperSize = sheet.PAPERSIZE_LETTER
    sheet.page_margins.left = 0.5
    sheet.page_margins.right = 0.5
    sheet.page_margins.top = 0.75
    sheet.page_margins.bottom = 0.75

    sheet.sheet_view.view = "pageBreakPreview"
    sheet.print_options.horizontalCentered = False

    sheet.page_setup.scale = 85
    sheet.page_setup.fitToWidth = 1
    sheet.page_setup.fitToHeight = 0

    sheet.print_options.gridLines = False
    sheet.sheet_view.showGridLines = False

    sheet.sheet_view.zoomScale = 85
    sheet.sheet_view.zoomScaleNormal = 85


def process_excel_file(file_path: Path, second_level_folder: Path):
    start_time = time.time()

    wb = load_workbook(file_path)
    if TARGET_SHEET_NAME not in wb.sheetnames:
        raise ValueError(
            f"Sheet '{TARGET_SHEET_NAME}' not found. Available sheets: {wb.sheetnames}"
        )
    target_sheet = wb[TARGET_SHEET_NAME]

    target_column = None
    header_row = None
    mcdc_column = None
    status_column = None

    for row_idx in range(1, 51):
        for col_idx in range(1, target_sheet.max_column + 1):
            cell = target_sheet.cell(row=row_idx, column=col_idx)
            cell_value = cell.value
            if cell_value:
                cleaned_value = str(cell_value).strip()
                if (
                    TARGET_COLUMN_HEADER in cleaned_value
                    or cleaned_value in TARGET_COLUMN_HEADER
                ):
                    target_column = col_idx
                    header_row = row_idx
                if MCDC_COLUMN_HEADER in cleaned_value:
                    mcdc_column = col_idx
                if STATUS_COLUMN_HEADER in cleaned_value:
                    status_column = col_idx
        if target_column and mcdc_column and status_column:
            break

    if not target_column:
        raise ValueError(f"Column '{TARGET_COLUMN_HEADER}' not found in sheet")

    unit_data = []
    for row_idx in range(header_row + 1, target_sheet.max_row + 1):
        cell_value = target_sheet.cell(row=row_idx, column=target_column).value
        status = None
        if cell_value and str(cell_value).strip():
            cleaned_name = str(cell_value).strip()
            if status_column:
                status_cell = target_sheet.cell(row=row_idx, column=status_column)
                status = (
                    str(status_cell.value).strip().upper()
                    if status_cell.value
                    else None
                )

            mcdc_value = None
            if mcdc_column:
                mcdc_cell = target_sheet.cell(row=row_idx, column=mcdc_column)
                if mcdc_cell.value is not None:
                    raw = mcdc_cell.value
                    if isinstance(raw, (int, float)):
                        mcdc_value = f"{raw * 100:.0f}%"
                    else:
                        text = str(raw).strip()
                        if text.endswith("%"):
                            mcdc_value = text
                        else:
                            try:
                                num = float(text)
                                mcdc_value = f"{num * 100:.0f}%"
                            except ValueError:
                                mcdc_value = text

            unit_data.append(
                {
                    "name": cleaned_name,
                    "row": row_idx,
                    "status": status,
                    "mcdc_raw": mcdc_value,
                }
            )

    setup_sheet_formatting(target_sheet)

    if mcdc_column:
        for unit in unit_data:
            row_idx = unit["row"]
            mcdc_cell = target_sheet.cell(row=row_idx, column=mcdc_column)
            if unit["mcdc_raw"] is not None:
                mcdc_cell.value = unit["mcdc_raw"]
            mcdc_cell.alignment = Alignment(horizontal="center", vertical="center")

    archive_files = find_test_results_archives(second_level_folder)
    print(f"Found {len(archive_files)} archive files")

    archive_dict: dict[str, Path] = {}
    for archive_file in archive_files:
        archive_key = normalize_unit_name(archive_file.stem)
        archive_dict[archive_key] = archive_file
        print(f"Archive key: {archive_key} -> {archive_file.name}")

    created_sheets = []
    screenshots_found = 0
    screenshots_missing = 0
    screenshots_skipped = 0

    base_progress = 5
    remaining_range = 95
    per_unit_progress = remaining_range / max(len(unit_data), 1)

    # Get the second level folder name for HTML search
    second_level_folder_name = second_level_folder.name
    print(f"Second level folder name: {second_level_folder_name}")

    for idx, unit_info in enumerate(unit_data):
        unit_name = unit_info["name"]
        current_percent = base_progress + int(per_unit_progress * idx)
        set_progress(current_percent, f"Processing {unit_name}...")

        safe_sheet_name = unit_name[:31]
        for char in ["/", "\\", "*", "?", ":", "[", "]"]:
            safe_sheet_name = safe_sheet_name.replace(char, "_")

        if safe_sheet_name not in wb.sheetnames:
            new_sheet = wb.create_sheet(title=safe_sheet_name)
            created_sheets.append(safe_sheet_name)

            setup_sheet_formatting(new_sheet)

            summary_sheet_name = TARGET_SHEET_NAME

            link_cell = new_sheet["A1"]
            link_cell.value = TARGET_COLUMN_HEADER

            if mcdc_column:
                target_col_letter = get_column_letter(mcdc_column)
            else:
                target_col_letter = "A"

            target_coordinate = f"{target_col_letter}{unit_info['row']}"

            escaped_sheet_name = summary_sheet_name.replace("'", "''")
            link_cell.hyperlink = f"#'{escaped_sheet_name}'!{target_coordinate}"
            link_cell.style = "Hyperlink"
            link_cell.font = Font(color="0563C1", underline="single", size=11)
            link_cell.alignment = Alignment(horizontal="left", vertical="top")

            screenshot_data = None
            normalized_unit_name = normalize_unit_name(unit_name)
            print(
                f"Looking for screenshot for unit: {unit_name} (normalized: {normalized_unit_name})"
            )

            matched_archive = None
            for archive_key, archive_file in archive_dict.items():
                if normalized_unit_name == archive_key:
                    matched_archive = archive_file
                    print(f"Exact match found: {archive_file.name}")
                    break

            if not matched_archive:
                for archive_key, archive_file in archive_dict.items():
                    if (
                        normalized_unit_name in archive_key
                        or archive_key in normalized_unit_name
                    ):
                        matched_archive = archive_file
                        print(f"Partial match found: {archive_file.name}")
                        break

            if matched_archive:
                print(f"Searching HTML in archive: {matched_archive.name}")
                # Pass the second_level_folder_name to find_html_for_unit
                html_file = find_html_for_unit(
                    matched_archive, unit_name, second_level_folder_name
                )
                if html_file and html_file.exists():
                    print(f"Found HTML file: {html_file}")
                    screenshot_data = take_html_screenshot(html_file)
                    if screenshot_data:
                        screenshots_found += 1
                        print(f"Screenshot taken successfully for {unit_name}")
                    else:
                        screenshots_missing += 1
                        print(f"Failed to take screenshot for {unit_name}")
                else:
                    screenshots_missing += 1
                    print(f"No HTML file found for {unit_name}")
            else:
                screenshots_skipped += 1
                print(f"No matching archive found for {unit_name}")

            if screenshot_data:
                try:
                    img = Image(screenshot_data)
                    img.anchor = "B2"
                    new_sheet.add_image(img)
                    new_sheet.column_dimensions["B"].width = 100
                    new_sheet.row_dimensions[2].height = 400
                except Exception as e:
                    import traceback

                    traceback.print_exc()
                    print(f"Error adding image to sheet: {e}")
        else:
            print(f"Sheet {safe_sheet_name} already exists, skipping")

    wb.save(file_path)

    total_units = len(unit_data)
    passed_units = sum(1 for u in unit_data if not u["status"] or u["status"] == "OK")
    failed_units = sum(1 for u in unit_data if u["status"] and u["status"] != "OK")
    folder_name = second_level_folder.name
    total_files, c_files, h_files = count_files_by_type(second_level_folder)

    end_time = time.time()
    elapsed_seconds = int(end_time - start_time)
    elapsed_minutes = max(1, (elapsed_seconds + 59) // 60)

    folder_summary = {
        "name": folder_name,
        "total": str(total_units),
        "passed": str(passed_units),
        "failed": str(failed_units),
        "duration": f"{elapsed_minutes} m",
        "screenshots_found": screenshots_found,
        "screenshots_missing": screenshots_missing,
        "screenshots_skipped": screenshots_skipped,
    }

    set_progress(100, "Background processing complete!")

    return {
        "processed": True,
        "created_sheets": created_sheets,
        "total_units": total_units,
        "folder_summary": folder_summary,
        "screenshots_found": screenshots_found,
        "screenshots_missing": screenshots_missing,
        "screenshots_skipped": screenshots_skipped,
    }


def heavy_job_for_folder(extract_path: Path):
    global last_result
    try:
        set_progress(0, "Starting background processing...")

        items = list(extract_path.iterdir())
        if len(items) == 1 and items[0].is_dir():
            parent_folder = items[0]
        else:
            parent_folder = extract_path

        second_level_dirs = [item for item in parent_folder.iterdir() if item.is_dir()]
        if not second_level_dirs:
            set_progress(100, "No second-level subfolders found.")
            return

        second_level_folder = second_level_dirs[0]
        print(f"Processing folder: {second_level_folder}")

        set_progress(2, "Finding Excel summary file...")
        copied_files = find_and_copy_first_level_xlsx_with_keywords(
            second_level_folder, KEYWORDS
        )

        if not copied_files:
            set_progress(100, "No matching Excel files found.")
            return

        copied_file = copied_files[0]
        print(f"Processing Excel file: {copied_file}")
        set_progress(3, "Processing workbook...")

        process_result = process_excel_file(copied_file, second_level_folder)

        last_result = {
            "file_path": str(copied_file),
            "file_name": copied_file.name,
            "process_result": process_result,
        }

        print("Processing completed successfully")
    except Exception as e:
        import traceback

        traceback.print_exc()
        set_progress(100, f"Error: {e}")
        print(f"Processing error: {e}")


def save_file_windows_compatible(file_path: Path, content: bytes):
    """Save file with Windows compatibility"""
    max_retries = 3
    for attempt in range(max_retries):
        try:
            with open(file_path, "wb") as f:
                f.write(content)
            return True
        except PermissionError:
            if attempt < max_retries - 1:
                time.sleep(0.5)
                continue
            else:
                raise
    return False


@app.get("/progress")
async def progress():
    return get_progress()


@app.get("/result")
async def get_result():
    """Return last processing result after background job finishes."""
    if not last_result.get("file_path"):
        return {"ready": False}
    return {
        "ready": True,
        "file_path": last_result["file_path"],
        "file_name": last_result["file_name"],
        "process_result": last_result["process_result"],
    }


@app.post("/upload-folder")
async def upload_folder(
    files: List[UploadFile] = File(...),
    background_tasks: BackgroundTasks = None,
):
    try:
        set_progress(0, "Files uploaded. Background processing will start.")

        timestamp = int(time.time())
        extract_path = TEMP_DIR / f"upload_{timestamp}"
        if extract_path.exists():
            shutil.rmtree(extract_path, ignore_errors=True)
        extract_path.mkdir(parents=True, exist_ok=True)

        for upload_file in files:
            content = await upload_file.read()
            relative_path = Path(upload_file.filename)
            file_save_path = extract_path / relative_path
            file_save_path.parent.mkdir(parents=True, exist_ok=True)

            if os.name == "nt":
                max_retries = 3
                for attempt in range(max_retries):
                    try:
                        with open(file_save_path, "wb") as buffer:
                            buffer.write(content)
                        break
                    except PermissionError:
                        if attempt < max_retries - 1:
                            time.sleep(0.5)
                            continue
                        else:
                            raise
            else:
                with open(file_save_path, "wb") as buffer:
                    buffer.write(content)

        if background_tasks is not None:
            background_tasks.add_task(heavy_job_for_folder, extract_path)
        else:
            heavy_job_for_folder(extract_path)

        return JSONResponse(
            content={
                "success": True,
                "message": "Upload done. Background processing started.",
                "temp_dir": str(extract_path),
            }
        )
    except Exception as e:
        import traceback

        traceback.print_exc()
        set_progress(100, "Error occurred")
        raise HTTPException(status_code=500, detail=str(e))


@app.get("/download")
async def download_file(file_path: str):
    path = Path(file_path)
    if not path.exists():
        raise HTTPException(status_code=404, detail="File not found")
    return FileResponse(
        path=path,
        filename=path.name,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


@app.get("/")
async def root():
    return {"message": "Excel Automation API is running"}


@app.get("/health")
async def health_check():
    """Health check endpoint for server monitoring"""
    return {"status": "healthy", "service": "excel-automation-api"}


@app.on_event("startup")
async def startup_event():
    """Initialize application with Windows compatibility"""
    for item in TEMP_DIR.iterdir():
        try:
            if item.is_dir():
                shutil.rmtree(item, ignore_errors=True)
            elif item.is_file():
                item.unlink()
        except:
            pass


if __name__ == "__main__":
    import uvicorn

    if os.name == "nt":
        uvicorn.run(app, host="0.0.0.0", port=8000, workers=1, loop="asyncio")
    else:
        uvicorn.run(app, host="0.0.0.0", port=8000)
