
from backend.zone_extractor import (
    fetch_images,
    extract_all_zones,
    print_zone_summary
)

from backend.excel_manager import sync_existing_workbook


def main():

    print("\n==========================================")
    print("     ROBOFLOW TO EXCEL AUTOMATION SYSTEM")
    print("==========================================")

    # ------------------------------------------
    # STEP 1: RETRIEVE IMAGES
    # ------------------------------------------

    print("\n[1/3] Retrieving images from Roboflow...")

    all_images, project_id = fetch_images()

    if not all_images:
        print("No images retrieved. Process stopped.")
        return

    print(f"\nSelected Project ID: {project_id}")
    print(f"Total images retrieved: {len(all_images)}")

    # ------------------------------------------
    # STEP 2: EXTRACT ZONES
    # ------------------------------------------

    print("\n[2/3] Extracting images into 24 zones...")

    (
        zone_data,
        duplicate_filenames,
        skipped_images
    ) = extract_all_zones(all_images)

    print_zone_summary(zone_data)

    total_zone_images = sum(
        len(images)
        for images in zone_data.values()
    )

    total_annotations = sum(
        image.get("Annotation Count", 0)
        for images in zone_data.values()
        for image in images
    )

    print("\n========== EXTRACTION SUMMARY ==========")
    print(f"Selected project: {project_id}")
    print(f"Total Roboflow images: {len(all_images)}")
    print(f"Total zone-image records: {total_zone_images}")
    print(f"Total annotations: {total_annotations}")
    print(f"Duplicate filenames: {len(duplicate_filenames)}")
    print(f"Skipped images: {len(skipped_images)}")

    # ------------------------------------------
    # STEP 3: PROJECT-SPECIFIC EXCEL SYNC
    # ------------------------------------------

    print("\n[3/3] Syncing data into project Excel workbook...")

    output_file, inserted = sync_existing_workbook(
        zone_data=zone_data,
        project_id=project_id,
        duplicate_filenames=duplicate_filenames,
        skipped_images=skipped_images
    )

    # ------------------------------------------
    # FINAL SUMMARY
    # ------------------------------------------

    print("\n==========================================")
    print("          AUTOMATION COMPLETED")
    print("==========================================")

    print(f"Selected project: {project_id}")
    print(f"Roboflow images retrieved: {len(all_images)}")
    print(f"Zone-image records: {total_zone_images}")
    print(f"Total annotations extracted: {total_annotations}")
    print(f"New Excel rows inserted: {inserted}")
    print(f"Zones processed: {len(zone_data)}")
    print(f"Duplicate filenames: {len(duplicate_filenames)}")
    print(f"Skipped images: {len(skipped_images)}")

    print("\nProject Excel workbook:")
    print(output_file)

    print("\nExisting human-review records were preserved.")

    print("\n==========================================")
    print("             SYNC FINISHED")
    print("==========================================")


if __name__ == "__main__":
    main()
