import requests
import os

"""
Canvas File Cleanup Script

This script identifies and deletes files from specific Canvas course folders 
that are not in an exclusion list (e.g., course files) and are not images.
"""

import json


def load_dotenv(dotenv_path=".env"):
    """Load environment variables from a .env file if present."""
    if not os.path.exists(dotenv_path):
        return
    with open(dotenv_path, "r", encoding="utf-8") as f:
        for line in f:
            line = line.strip()
            if not line or line.startswith("#") or "=" not in line:
                continue
            key, value = line.split("=", 1)
            key = key.strip()
            value = value.strip().strip('"').strip("'")
            if key and key not in os.environ:
                os.environ[key] = value


load_dotenv()

API_TOKEN = os.getenv("API_TOKEN")
if not API_TOKEN:
    raise RuntimeError("API_TOKEN must be set in the environment or .env file")
BASE_URL = "https://gatech.instructure.com/api/v1"
COURSE_ID = "551480"
HEADERS = {"Authorization": f"Bearer {API_TOKEN}"}
EXCLUSION_FILE = r"C:\Users\olaal\OneDrive\Desktop\Projects\canvas-cleanup\cleanup\syllabus_files.json"

DRY_RUN = False

ADDITIONAL_TARGET_FOLDERS = [
    "Uploaded Media", 
    "2025-Spring HW2 Data Analysis",
    "Homework 1", 
    "HW3", 
    "Images", 
    "Module 4 Revisions"
]

def get_paginated(url):
    """
    Fetches all results from a paginated Canvas API endpoint.
    
    Args:
        url (str): The initial API URL.
        
    Returns:
        list: A list of all results from all pages.
    """
    results = []
    while url:
        response = requests.get(url, headers=HEADERS)
        response.raise_for_status()
        results.extend(response.json())
        url = None
        if 'next' in response.links:
            url = response.links['next']['url']
    return results

def is_image(file_obj):
    """
    Determines if a Canvas file object represents an image.
    
    Checks both the content-type and the file extension.
    
    Args:
        file_obj (dict): The file object from Canvas API.
        
    Returns:
        bool: True if the file is an image, False otherwise.
    """
    content_type = file_obj.get('content-type', '').lower()
    if content_type.startswith('image/'):
        return True
    img_exts = {'.jpg', '.jpeg', '.png', '.gif', '.bmp', '.webp', '.svg'}
    _, ext = os.path.splitext(file_obj['display_name'].lower())
    return ext in img_exts

def main():
    """
    Main execution logic for cleaning up course files.
    """
    if not os.path.exists(EXCLUSION_FILE):
        print(f"Error: Exclusion file not found at {EXCLUSION_FILE}")
        return

    with open(EXCLUSION_FILE, 'r', encoding='utf-8') as f:
        exclusion_names = set(json.load(f))
    
    print(f"Loaded {len(exclusion_names)} files to keep from exclusion list.")

    print("Fetching folders...")
    folders = get_paginated(f"{BASE_URL}/courses/{COURSE_ID}/folders?per_page=100")
    
    target_folder_ids = {}
    for folder in folders:
        if folder['full_name'] == 'course files':
            target_folder_ids[folder['id']] = "Root"
        elif folder['name'] in ADDITIONAL_TARGET_FOLDERS:
            target_folder_ids[folder['id']] = folder['name']
    
    if not any(name == "Root" for name in target_folder_ids.values()):
        print("Warning: Could not find root folder 'course files'")

    print(f"Targeting folders: {list(target_folder_ids.values())}")

    print("Fetching all files...")
    all_files = get_paginated(f"{BASE_URL}/courses/{COURSE_ID}/files?per_page=100")
    
    to_delete = []
    skipped_image = 0
    skipped_exclusion = 0
    skipped_folder = 0

    for f in all_files:
        if f['folder_id'] not in target_folder_ids:
            skipped_folder += 1
            continue
            
        if is_image(f):
            skipped_image += 1
            continue
            
        if f['display_name'] in exclusion_names:
            skipped_exclusion += 1
            continue
            
        to_delete.append(f)

    print(f"\nScan Complete:")
    print(f"  Total files in course: {len(all_files)}")
    print(f"  Files NOT in target folders: {skipped_folder}")
    print(f"  Images skipped: {skipped_image}")
    print(f"  Files in exclusion list saved: {skipped_exclusion}")
    print(f"  Files marked for DELETION: {len(to_delete)}")
    
    if to_delete:
        print("\nSample of files to delete:")
        for f in to_delete[:20]:
            folder_name = target_folder_ids.get(f['folder_id'], "Unknown")
            print(f"  [{folder_name}] {f['display_name']} (ID: {f['id']})")
        
        if len(to_delete) > 20:
            print(f"  ... and {len(to_delete) - 20} more.")
    else:
        print("\nNothing to delete.")
        return

    if not DRY_RUN:
        print(f"\nStarting deletion of {len(to_delete)} files...")
        for i, f in enumerate(to_delete):
            print(f"[{i+1}/{len(to_delete)}] Deleting {f['display_name']}...")
            try:
                resp = requests.delete(f"{BASE_URL}/files/{f['id']}", headers=HEADERS)
                resp.raise_for_status()
            except Exception as e:
                print(f"  Failed to delete {f['id']}: {e}")
        print("Cleanup process completed.")
    else:
        print("\nDRY RUN: No actual deletions performed.")

if __name__ == "__main__":
    main()
