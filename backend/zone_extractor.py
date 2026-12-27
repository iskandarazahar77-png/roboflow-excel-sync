
import os
import re
import requests

from pathlib import Path
from dotenv import load_dotenv


# ==================================================
# CONFIGURATION
# ==================================================

BASE_DIR = Path(__file__).resolve().parent.parent

load_dotenv(BASE_DIR / ".env")

API_KEY = os.getenv("ROBOFLOW_API_KEY")

WORKSPACE = "aliah-io8pg"

WORKSPACE_URL = (
    f"https://api.roboflow.com/{WORKSPACE}"
)

LIMIT = 250

ALL_ZONES = [
    f"M{letter}{number}"
    for letter in ["A", "B", "C", "D"]
    for number in range(1, 7)
]


# ==================================================
# GET AVAILABLE PROJECTS
# ==================================================

def get_available_projects():
    """
    Retrieve available projects from the Roboflow workspace.
    """

    if not API_KEY:
        raise ValueError(
            "Roboflow API key not found in .env"
        )

    print("\nConnecting to Roboflow workspace...")
    print(f"Workspace: {WORKSPACE}")

    response = requests.get(
        WORKSPACE_URL,
        params={"api_key": API_KEY},
        timeout=60
    )

    response.raise_for_status()

    data = response.json()

    workspace_data = data.get("workspace", {})

    projects = (
        workspace_data.get("projects")
        or data.get("projects")
        or []
    )

    if not projects:
        raise ValueError(
            "No projects found in this workspace "
            "or the API response did not contain a project list."
        )

    available_projects = []

    for project in projects:

        if isinstance(project, str):

            project_id = project
            project_name = project

        elif isinstance(project, dict):

            project_id = (
                project.get("id")
                or project.get("slug")
                or project.get("name")
            )

            project_name = (
                project.get("name")
                or project_id
            )

        else:
            continue

        if not project_id:
            continue

        # Remove workspace prefix if included.
        project_id = str(project_id).strip()

        if "/" in project_id:
            project_id = project_id.split("/")[-1]

        available_projects.append({
            "id": project_id,
            "name": str(project_name)
        })

    # Remove duplicate project IDs.
    unique_projects = {}
    
    for project in available_projects:
        unique_projects[project["id"]] = project

    available_projects = list(
        unique_projects.values()
    )

    if not available_projects:
        raise ValueError(
            "Unable to identify valid project IDs."
        )

    return available_projects


# ==================================================
# SELECT ROBOFLOW PROJECT
# ==================================================

def select_project():
    """
    Display available projects and allow user selection.

    Returns:
        Selected project ID / slug.
    """

    projects = get_available_projects()

    print("\n==========================================")
    print("       ROBOFLOW PROJECT SELECTION")
    print("==========================================")

    print(f"\nWorkspace: {WORKSPACE}")

    print("\nAvailable Projects:\n")

    for index, project in enumerate(projects, start=1):

        print(
            f"[{index}] {project['name']}"
        )

    print("\n==========================================")

    while True:

        try:

            selection = input(
                "\nSelect project number: "
            ).strip()

            selected_number = int(selection)

            if 1 <= selected_number <= len(projects):
                break

            print(
                f"Please enter a number between "
                f"1 and {len(projects)}."
            )

        except ValueError:

            print("Invalid input. Please enter a number.")

    selected_project = projects[selected_number - 1]

    project_id = selected_project["id"]

    print("\nSelected Project:")
    print(selected_project["name"])

    print("\n==========================================")

    return project_id


# ==================================================
# RETRIEVE IMAGES FROM SELECTED PROJECT
# ==================================================

def fetch_images():
    """
    Retrieve all images from the selected Roboflow project.

    Returns:
        all_images, project_id
    """

    if not API_KEY:
        raise ValueError(
            "Roboflow API key not found in .env"
        )

    # Ask user to select a project.
    project_id = select_project()

    api_url = (
        f"https://api.roboflow.com/"
        f"{WORKSPACE}/{project_id}/search"
    )

    all_images = []
    seen_ids = set()

    offset = 0

    print("\n==========================================")
    print("         ROBOFLOW IMAGE RETRIEVAL")
    print("==========================================")

    print(f"\nWorkspace: {WORKSPACE}")
    print(f"Project: {project_id}")

    print("\nRetrieving images...\n")

    while True:

        payload = {
            "offset": offset,
            "limit": LIMIT,
            "fields": [
                "id",
                "filename",
                "annotations",
                "tags"
            ]
        }

        response = requests.post(
            api_url,
            params={"api_key": API_KEY},
            json=payload,
            timeout=60
        )

        response.raise_for_status()

        images = response.json().get("results", [])

        if not images:
            break

        for image in images:

            image_id = image.get("id")

            if image_id and image_id not in seen_ids:

                seen_ids.add(image_id)

                all_images.append(image)

        print(
            f"Retrieved {len(all_images)} images"
        )

        offset += LIMIT

        if len(images) < LIMIT:
            break

    print("\nRetrieval completed.")

    print(f"Selected project: {project_id}")

    print(
        f"Total unique Image IDs: {len(all_images)}"
    )

    return all_images, project_id


# ==================================================
# IDENTIFY ZONES
# ==================================================

def get_zones(tags):
    """
    Identify valid zone names from Roboflow image tags.

    Supported:
        MA1-MA6
        MB1-MB6
        MC1-MC6
        MD1-MD6
    """

    if not tags:
        return []

    if isinstance(tags, str):
        tags = [tags]

    found = set()

    for tag in tags:

        matches = re.findall(
            r"(?<![A-Z0-9])MA\s*-?\s*(\d{1,2})(?!\d)|"
            r"(?<![A-Z0-9])M([BCD])\s*-?\s*(\d{1,2})(?!\d)",
            str(tag).upper()
        )

        for match in matches:

            if match[0]:

                zone = f"MA{int(match[0])}"

            else:

                zone = (
                    f"M{match[1]}{int(match[2])}"
                )

            if zone in ALL_ZONES:
                found.add(zone)

    return sorted(found)


# ==================================================
# EXTRACT PHOTO NUMBER
# ==================================================

def get_photo_number(filename):
    """
    Extract the last four-digit photo number.

    Example:
        DJI_20261105110506_0025_T.JPG

    Result:
        0025
    """

    match = re.search(
        r"_(\d{4})(?:_T)?\.(?:JPG|JPEG|PNG)$",
        filename or "",
        re.IGNORECASE
    )

    if match:
        return match.group(1)

    return None


# ==================================================
# EXTRACT ALL ZONES
# ==================================================

def extract_all_zones(images):
    """
    Organise retrieved Roboflow images into 24 zones.

    Full filename is used as the Unique ID.

    Returns:
        zone_data
        duplicate_filenames
        skipped_images
    """

    zone_data = {
        zone: []
        for zone in ALL_ZONES
    }

    seen_filenames = {}

    duplicate_filenames = []
    skipped_images = []

    for image in images:

        image_id = image.get("id")

        filename = image.get("filename", "")

        # ------------------------------------------
        # CHECK FILENAME
        # ------------------------------------------

        if not filename:

            skipped_images.append({
                "Image ID": image_id,
                "Reason": "Missing filename"
            })

            continue

        # ------------------------------------------
        # EXTRACT PHOTO NUMBER
        # ------------------------------------------

        photo_number = get_photo_number(filename)

        if not photo_number:

            skipped_images.append({
                "Image ID": image_id,
                "Filename": filename,
                "Reason": "Cannot extract photo number"
            })

            continue

        # ------------------------------------------
        # FULL FILENAME AS UNIQUE ID
        # ------------------------------------------

        unique_id = filename

        # ------------------------------------------
        # CHECK DUPLICATE FILENAMES
        # ------------------------------------------

        if unique_id in seen_filenames:

            duplicate_filenames.append({
                "Filename": unique_id,
                "First Image ID": seen_filenames[unique_id],
                "Duplicate Image ID": image_id
            })

            continue

        seen_filenames[unique_id] = image_id

        # ------------------------------------------
        # IDENTIFY ZONES
        # ------------------------------------------

        zones = get_zones(
            image.get("tags", [])
        )

        if not zones:

            skipped_images.append({
                "Image ID": image_id,
                "Filename": filename,
                "Reason": "No valid zone found"
            })

            continue

        # ------------------------------------------
        # GET ANNOTATIONS
        # ------------------------------------------

        annotations = image.get("annotations") or {}

        classes = annotations.get("classes") or {}

        record = {
            "Unique ID": unique_id,
            "Image ID": image_id,
            "Filename": filename,
            "Photo Number": photo_number,
            "Annotation Count": annotations.get("count", 0),
            "Classes": classes
        }

        # ------------------------------------------
        # ASSIGN IMAGE TO ITS ZONES
        # ------------------------------------------

        for zone in zones:

            zone_data[zone].append(
                record.copy()
            )

    return (
        zone_data,
        duplicate_filenames,
        skipped_images
    )


# ==================================================
# PRINT ZONE SUMMARY
# ==================================================

def print_zone_summary(zone_data):
    """
    Display image and annotation totals for all 24 zones.
    """

    print("\n========== ZONE SUMMARY ==========")

    total_images = 0
    total_annotations = 0

    for zone in ALL_ZONES:

        records = zone_data[zone]

        image_count = len(records)

        annotation_count = sum(
            record["Annotation Count"]
            for record in records
        )

        total_images += image_count
        total_annotations += annotation_count

        print(
            f"{zone:<5} | "
            f"Images: {image_count:<5} | "
            f"Annotations: {annotation_count}"
        )

    print("----------------------------------")

    print(
        f"Total zone-image records: {total_images}"
    )

    print(
        f"Total annotations: {total_annotations}"
    )
