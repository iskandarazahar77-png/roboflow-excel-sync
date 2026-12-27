
import copy
import re
import shutil

from pathlib import Path
from collections import Counter

from openpyxl import load_workbook


# ==================================================
# CONFIGURATION
# ==================================================

BASE_DIR = Path(__file__).resolve().parent.parent
OUTPUTS_DIR = BASE_DIR / "outputs"
TEMPLATE_WORKBOOK = BASE_DIR / "TSS_24_Zone.xlsx"

# Existing TSS project and workbook
TSS_PROJECT_ID = "tss-thermal-anomaly-detection"

TSS_WORKBOOK = OUTPUTS_DIR / "TSS_24_Zone_20261222_113620.xlsx"

# All 24 zones
ALL_ZONES = [
    f"M{letter}{number}"
    for letter in ["A", "B", "C", "D"]
    for number in range(1, 7)
]

MAX_LOG_ROWS = 1000
OUTPUTS_DIR.mkdir(parents=True, exist_ok=True)


# ==================================================
# CHECK FORMULA
# ==================================================

CHECK_FORMULA = (
    '=IF(COUNTA(B{r}:G{r})=0,"",'
    'IF(B{r}="","Add photo",'
    'IF(D{r}="","Add decision",'
    'IF(AND(C{r}="",D{r}<>"Added by me",D{r}<>"No anomaly"),"Add model class",'
    'IF(AND(OR(D{r}="Class changed",D{r}="Added by me"),E{r}=""),"Add final class",'
    'IF(AND(D{r}="Class changed",E{r}=C{r}),"Class not changed",'
    'IF(AND(D{r}="Added by me",C{r}<>""),"Added: clear col C",'
    'IF(AND(D{r}<>"Added by me",E{r}<>"",D{r}<>"Class changed"),"Clear col E",""))))))))'
)


# ==================================================
# PROJECT WORKBOOK MANAGEMENT
# ==================================================

def get_project_workbook(project_id):
    """
    Get the workbook path based on the selected Roboflow project.

    TSS project:
        Uses the existing TSS workbook.

    Other projects:
        Each project gets its own workbook.
    """

    project_id = str(project_id).strip()

    if not project_id:
        raise ValueError("Project ID cannot be empty.")

    normalized_id = project_id.lower()

    # Keep the existing TSS workbook.
    if normalized_id == TSS_PROJECT_ID:
        return TSS_WORKBOOK

    # Convert project ID into a safe filename.
    safe_name = re.sub(
        r"[^a-zA-Z0-9_-]+",
        "_",
        project_id
    ).strip("_")

    if not safe_name:
        raise ValueError("Invalid project ID for workbook filename.")

    return OUTPUTS_DIR / f"{safe_name}_24_Zone.xlsx"


def create_project_workbook(output_file):
    """
    Create a new workbook using the existing TSS workbook
    as a template.

    Preserves:
        - Worksheet structure
        - Formatting
        - Dropdowns
        - Column widths
        - Summary layout

    Clears:
        - Existing image records
        - Existing human-review records
        - Existing Unique IDs

    The original TSS workbook is never modified here.
    """

    if not TEMPLATE_WORKBOOK.exists():
        raise FileNotFoundError(
            f"Template workbook not found:\n{TEMPLATE_WORKBOOK}"
        )

    if output_file.exists():
        return

    print("\nCreating a new project workbook...")
    print(f"Template: {TEMPLATE_WORKBOOK}")

    # Copy the original workbook as a new file.
    shutil.copy2(TEMPLATE_WORKBOOK, output_file)

    workbook = load_workbook(output_file)

    try:
        for zone in ALL_ZONES:

            sheet_name = f"Log_{zone}"

            if sheet_name not in workbook.sheetnames:
                raise ValueError(
                    f"Missing worksheet in template: {sheet_name}"
                )

            sheet = workbook[sheet_name]

            for row in range(2, MAX_LOG_ROWS + 1):

                # Clear columns A-G:
                # A: No.
                # B: Photo
                # C: Model class
                # D: Decision
                # E: Final class
                # F: Photo now Null?
                # G: Note

                for col in range(1, 8):
                    sheet.cell(row, col).value = None

                # Column H: Restore Check formula.
                sheet.cell(row, 8).value = (
                    CHECK_FORMULA.format(r=row)
                )

                # Column I: Clear Unique ID.
                sheet.cell(row, 9).value = None

        # Update Summary for an empty project workbook.
        update_summary(workbook)

        # Request Excel to recalculate formulas.
        try:
            workbook.calculation.fullCalcOnLoad = True
            workbook.calculation.forceFullCalc = True
            workbook.calculation.calcMode = "auto"
        except Exception:
            pass

        workbook.save(output_file)

        print("\nNew project workbook created successfully.")
        print(f"Workbook: {output_file}")

    finally:
        workbook.close()


# ==================================================
# HELPER FUNCTIONS
# ==================================================

def copy_row_style(sheet, source_row, target_row, max_column=9):
    """Copy formatting from an existing row."""

    for col in range(1, max_column + 1):

        source = sheet.cell(source_row, col)
        target = sheet.cell(target_row, col)

        if source.has_style:
            target._style = copy.copy(source._style)

        if source.number_format:
            target.number_format = source.number_format

        if source.alignment:
            target.alignment = copy.copy(source.alignment)

        if source.protection:
            target.protection = copy.copy(source.protection)

    if source_row in sheet.row_dimensions:
        sheet.row_dimensions[target_row].height = (
            sheet.row_dimensions[source_row].height
        )


def get_image_unique_id(image):
    """Get full filename as the unique image identifier."""

    return str(
        image.get("Unique ID", image.get("Filename", ""))
    ).strip()


def get_annotation_class_counts(classes):
    """Convert Roboflow class counts into a consistent dictionary."""

    result = {}

    if not isinstance(classes, dict):
        return result

    for class_name, count in classes.items():

        try:
            count = int(count)

        except (TypeError, ValueError):
            count = 0

        if count > 0:
            result[str(class_name)] = count

    return result


# ==================================================
# READ EXISTING EXCEL RECORDS
# ==================================================

def get_existing_zone_records(sheet):
    """
    Read existing Unique IDs and model classes.

    Column I = Unique ID
    Column C = Model class

    Existing human-review columns D-G are not modified.
    """

    existing_ids = set()
    existing_classes = {}

    for row in range(2, MAX_LOG_ROWS + 1):

        unique_id = str(
            sheet.cell(row, 9).value or ""
        ).strip()

        if not unique_id:
            continue

        existing_ids.add(unique_id)

        class_name = sheet.cell(row, 3).value

        if unique_id not in existing_classes:
            existing_classes[unique_id] = Counter()

        if class_name:
            existing_classes[unique_id][str(class_name)] += 1

    return existing_ids, existing_classes


# ==================================================
# APPEND NEW IMAGE
# ==================================================

def append_new_image(
    sheet,
    image,
    start_row,
    start_number
):
    """
    Append one new image into the worksheet.

    Images with annotations:
        One row per annotation.

    Images without annotations:
        One row with blank model class.

    Existing records are not modified.
    """

    unique_id = get_image_unique_id(image)

    photo_number = image.get("Photo Number")

    if not unique_id or photo_number is None:
        return 0

    photo_number = str(photo_number).strip().zfill(4)

    classes = get_annotation_class_counts(
        image.get("Classes", {})
    )

    annotation_records = []

    for class_name, count in classes.items():

        for _ in range(count):
            annotation_records.append(class_name)

    # Include images without model detections.
    if not annotation_records:
        annotation_records = [None]

    inserted = 0

    for class_name in annotation_records:

        current_row = start_row + inserted

        if current_row > MAX_LOG_ROWS:

            raise ValueError(
                f"Log sheet {sheet.title} exceeds "
                f"{MAX_LOG_ROWS - 1} available rows."
            )

        # Copy formatting from previous row.
        source_row = current_row - 1

        if source_row < 2:
            source_row = 2

        copy_row_style(
            sheet,
            source_row,
            current_row,
            max_column=9
        )

        # Column A: Sequential record number.
        sheet.cell(current_row, 1).value = (
            start_number + inserted
        )

        # Column B: Four-digit Photo Number.
        sheet.cell(current_row, 2).value = photo_number
        sheet.cell(current_row, 2).number_format = "@"

        # Column C: Roboflow model class.
        sheet.cell(current_row, 3).value = class_name

        # Column D-G: Reserved for human review.
        sheet.cell(current_row, 4).value = None
        sheet.cell(current_row, 5).value = None
        sheet.cell(current_row, 6).value = None
        sheet.cell(current_row, 7).value = None

        # Column H: Check formula.
        sheet.cell(current_row, 8).value = (
            CHECK_FORMULA.format(r=current_row)
        )

        # Column I: Full filename / Unique ID.
        sheet.cell(current_row, 9).value = unique_id

        inserted += 1

    return inserted


# ==================================================
# UPDATE SUMMARY FORMULAS
# ==================================================

def update_summary(workbook):
    """
    Update Summary formulas for all 24 zones.

    Column C = Photos to review
    Column G = Rows with a problem
    Column H = Boxes reviewed (model)

    Each zone refers to its own Log worksheet.
    """

    summary = workbook["Summary"]

    for index, zone in enumerate(ALL_ZONES):

        summary_row = 6 + index
        sheet_name = f"Log_{zone}"

        sheet = workbook[sheet_name]

        # COLUMN C: PHOTOS TO REVIEW
        unique_ids = {
            str(sheet.cell(row, 9).value).strip()
            for row in range(2, MAX_LOG_ROWS + 1)
            if sheet.cell(row, 9).value
        }

        summary.cell(
            summary_row,
            3
        ).value = len(unique_ids)

        # COLUMN G: ROWS WITH A PROBLEM
        summary.cell(
            summary_row,
            7
        ).value = (
            f'=COUNTIF(\'{sheet_name}\'!$H$2:$H$1000,"?*")'
        )

        # COLUMN H: BOXES REVIEWED (MODEL)
        summary.cell(
            summary_row,
            8
        ).value = (
            f'=COUNTIF(\'{sheet_name}\'!$C$2:$C$1000,"?*")'
        )

    # TOTAL ROW
    summary["C30"] = "=SUM(C6:C29)"
    summary["G30"] = "=SUM(G6:G29)"
    summary["H30"] = "=SUM(H6:H29)"

    print("\nSummary formulas updated for all 24 zones.")


# ==================================================
# INCREMENTAL SYNC
# ==================================================

def sync_existing_workbook(
    zone_data,
    project_id,
    duplicate_filenames=None,
    skipped_images=None
):
    """
    Synchronise Roboflow images into the selected project's workbook.

    1. Each project has its own workbook.
    2. New images are appended.
    3. Existing images are skipped.
    4. Existing human-review records are preserved.
    5. Changed annotations are reported only.
    6. Summary formulas are updated every run.
    """

    if not project_id:
        raise ValueError("No Roboflow project ID was provided.")

    # Determine workbook based on selected project.
    output_file = get_project_workbook(project_id)

    duplicate_filenames = duplicate_filenames or []
    skipped_images = skipped_images or []

    print("\n========== PROJECT EXCEL SYNC ==========")
    print(f"Selected project: {project_id}")
    print(f"Target workbook: {output_file}")

    # Create a separate workbook if this project is new.
    if not output_file.exists():

        if output_file == TSS_WORKBOOK:
            raise FileNotFoundError(
                f"Existing TSS workbook not found:\n{output_file}"
            )

        create_project_workbook(output_file)

    else:

        print("\nExisting project workbook found.")
        print("Updating existing workbook...")

    print("\n========== INCREMENTAL EXCEL SYNC ==========")

    workbook = load_workbook(output_file)

    total_rows_inserted = 0
    total_images_inserted = 0

    changed_annotations = []

    try:

        # PROCESS ALL 24 ZONES
        for zone in ALL_ZONES:

            sheet_name = f"Log_{zone}"

            if sheet_name not in workbook.sheetnames:

                raise ValueError(
                    f"Missing worksheet: {sheet_name}"
                )

            sheet = workbook[sheet_name]

            images = sorted(
                zone_data.get(zone, []),
                key=lambda item: get_image_unique_id(
                    item
                ).casefold()
            )

            # Read existing Excel data.
            existing_ids, existing_classes = (
                get_existing_zone_records(sheet)
            )

            # Find last row containing a Unique ID.
            last_data_row = 1

            for row in range(2, MAX_LOG_ROWS + 1):

                if sheet.cell(row, 9).value:
                    last_data_row = row

            next_row = last_data_row + 1

            # Find next sequential record number.
            existing_numbers = [
                sheet.cell(row, 1).value
                for row in range(2, last_data_row + 1)
                if isinstance(sheet.cell(row, 1).value, int)
            ]

            if existing_numbers:
                next_number = max(existing_numbers) + 1

            else:
                next_number = 1

            new_images = []

            # CHECK EACH ROBOFLOW IMAGE
            for image in images:

                unique_id = get_image_unique_id(image)

                if not unique_id:
                    continue

                incoming_classes = Counter(
                    get_annotation_class_counts(
                        image.get("Classes", {})
                    )
                )

                # Existing image.
                if unique_id in existing_ids:

                    old_classes = existing_classes.get(
                        unique_id,
                        Counter()
                    )

                    # Detect annotation changes.
                    if old_classes != incoming_classes:

                        changed_annotations.append({
                            "Zone": zone,
                            "Filename": unique_id,
                            "Excel": dict(old_classes),
                            "Roboflow": dict(incoming_classes)
                        })

                    # Do not overwrite existing records.
                    continue

                # New image.
                new_images.append(image)

            # INSERT NEW IMAGES
            zone_rows_inserted = 0

            for image in new_images:

                rows = append_new_image(
                    sheet=sheet,
                    image=image,
                    start_row=next_row,
                    start_number=next_number
                )

                if rows > 0:

                    zone_rows_inserted += rows
                    total_images_inserted += 1

                    next_row += rows
                    next_number += rows

            total_rows_inserted += zone_rows_inserted

            print(
                f"{zone}: "
                f"{len(new_images)} new image(s), "
                f"{zone_rows_inserted} row(s) added."
            )

        # UPDATE SUMMARY
        update_summary(workbook)

        # REQUEST FORMULA RECALCULATION
        try:

            workbook.calculation.fullCalcOnLoad = True
            workbook.calculation.forceFullCalc = True
            workbook.calculation.calcMode = "auto"

        except Exception:
            pass

        # SAVE THE SELECTED PROJECT WORKBOOK
        workbook.save(output_file)

        print("\nExcel successfully updated.")
        print(f"Workbook saved: {output_file}")

    except PermissionError:

        raise PermissionError(
            "\nUnable to save the Excel workbook.\n"
            "Please close the Excel file and run the program again."
        )

    finally:

        workbook.close()

    # ANNOTATION CHANGE WARNING
    if changed_annotations:

        print(
            "\n========== ANNOTATION CHANGE WARNING =========="
        )

        print(
            f"{len(changed_annotations)} existing image(s) "
            "have different annotation data in Roboflow."
        )

        print(
            "Existing Excel records were NOT modified."
        )

        for item in changed_annotations:

            print(f"\nZone: {item['Zone']}")
            print(f"Filename: {item['Filename']}")
            print(f"Excel classes: {item['Excel']}")
            print(f"Roboflow classes: {item['Roboflow']}")

    # FINAL SYNC SUMMARY
    print("\n========== SYNC COMPLETED ==========")

    print(f"New images inserted: {total_images_inserted}")
    print(f"New Excel rows inserted: {total_rows_inserted}")

    print(
        f"Annotation changes detected: "
        f"{len(changed_annotations)}"
    )

    print(f"Duplicate filenames: {len(duplicate_filenames)}")
    print(f"Skipped images: {len(skipped_images)}")

    print(f"Updated workbook: {output_file}")

    if duplicate_filenames:

        print("\nWARNING: Duplicate filenames detected.")

        for item in duplicate_filenames:
            print(item)

    if skipped_images:

        print("\nImages skipped:")

        for item in skipped_images:
            print(item)

    return output_file, total_rows_inserted
