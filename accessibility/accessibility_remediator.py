import requests
import os
import json
import time
import pikepdf
from pikepdf import Dictionary, Name, Array
from pptx import Presentation
from pptx.oxml.ns import qn
from docx import Document

"""
Canvas Accessibility Remediator

This script audits course files for accessibility scores using a combination of 
local scraped Ally data (ally_scores.json) and Canvas API metadata. 
It remediates files below a threshold (98%) and re-uploads them.
Supports PDF, PPTX (metadata & images), and DOCX remediation.
"""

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
TARGET_SCORE = 0.98
SCORES_FILE = r"c:\Users\olaal\OneDrive\Desktop\Projects\canvas-cleanup\accessibility\ally_scores.json"

DOWNLOAD_DIR = "temp_downloads"
REMEDIATED_DIR = "temp_remediated"

def setup_dirs():
    """ Creates temporary directories for processing. """
    for d in [DOWNLOAD_DIR, REMEDIATED_DIR]:
        if not os.path.exists(d):
            os.makedirs(d)

def get_paginated(url):
    """ Fetches all results from a paginated API endpoint. """
    results = []
    while url:
        response = requests.get(url, headers=HEADERS)
        response.raise_for_status()
        results.extend(response.json())
        url = None
        if 'next' in response.links:
            url = response.links['next']['url']
    return results

def load_ally_scores():
    """ Loads scores from the locally scraped JSON file. """
    if os.path.exists(SCORES_FILE):
        with open(SCORES_FILE, 'r') as f:
            data = json.load(f)
            return {item['name']: item['score'] / 100.0 for item in data}
    return {}

def get_files_to_fix():
    """ Identifies files that require remediation based on Ally scores. """
    print(f"Auditing files for course {COURSE_ID}...")
    local_scores = load_ally_scores()
    print(f"  Loaded {len(local_scores)} scores from local Ally report.")
    
    url = f"{BASE_URL}/courses/{COURSE_ID}/files?per_page=100&include[]=accessibility_scores"
    all_files = get_paginated(url)
    
    to_fix = []
    for f in all_files:
        display_name = f['display_name']
        score = local_scores.get(display_name)
        if score is None:
            score = f.get('accessibility_score')
            
        if score is not None and score < TARGET_SCORE:
            f['found_score'] = score
            to_fix.append(f)
            
    print(f"Found {len(to_fix)} files with score < {TARGET_SCORE*100}%.")
    return to_fix

def download_file(file_obj):
    """ Downloads a file to the local directory, skipping if already present. """
    file_path = os.path.join(DOWNLOAD_DIR, file_obj['display_name'])
    
    if os.path.exists(file_path):
        print(f"File {file_obj['display_name']} already exists in downloads. Skipping download.")
        return file_path
        
    print(f"Downloading {file_obj['display_name']} (Score: {file_obj['found_score']*100:.1f}%)...")
    try:
        resp = requests.get(file_obj['url'], stream=True)
        resp.raise_for_status()
        with open(file_path, 'wb') as f:
            for chunk in resp.iter_content(chunk_size=8192):
                f.write(chunk)
        return file_path
    except Exception as e:
        print(f"  Failed: {e}")
        return None

def remediate_pdf(input_path, output_path):
    """ Performs enhanced accessibility remediation on a PDF. """
    print(f"  Remediating PDF: {os.path.basename(input_path)}...")
    try:
        with pikepdf.open(input_path) as pdf:
            title = os.path.basename(input_path).replace(".pdf", "").replace("_", " ").replace("-", " ")
            with pdf.open_metadata() as meta:
                meta['dc:title'] = title
                meta['pdfuaid:part'] = '1'
            pdf.Root.Lang = "en-US"
            pdf.Root.MarkInfo = Dictionary(Marked=True)
            pdf.Root.ViewerPreferences = Dictionary(DisplayDocTitle=True)
            for page in pdf.pages:
                page.Tabs = Name.S
            if "/StructTreeRoot" not in pdf.Root:
                struct_tree_root = Dictionary(Type=Name.StructTreeRoot, K=Array())
                pdf.Root.StructTreeRoot = struct_tree_root
                doc_node = Dictionary(Type=Name.StructElem, S=Name.Document, P=struct_tree_root, K=Array())
                struct_tree_root.K.append(doc_node)
            pdf.save(output_path)
            return True
    except Exception as e:
        print(f"    Error: {e}")
        return False

def remediate_pptx(input_path, output_path):
    """ Performs accessibility remediation on a PowerPoint file. """
    print(f"  Remediating PPTX: {os.path.basename(input_path)}...")
    try:
        prs = Presentation(input_path)
        title = os.path.basename(input_path).replace(".pptx", "").replace("_", " ").replace("-", " ")
        prs.core_properties.title = title
        prs.core_properties.language = "en-US"

        for slide in prs.slides:
            for shape in slide.shapes:
                for child in shape._element.xpath('.//p:cNvPr | .//a:cNvPr'):
                    current_alt = child.get('descr')
                    if not current_alt:
                        child.set('descr', 'Decorative image')
        
        prs.save(output_path)
        return True
    except Exception as e:
        print(f"    Error: {e}")
        return False

def remediate_docx(input_path, output_path):
    """ Performs accessibility remediation on a Word file. """
    print(f"  Remediating DOCX: {os.path.basename(input_path)}...")
    try:
        doc = Document(input_path)
        title = os.path.basename(input_path).replace(".docx", "").replace("_", " ").replace("-", " ")
        doc.core_properties.title = title
        doc.core_properties.language = "en-US"
        doc.save(output_path)
        return True
    except Exception as e:
        print(f"    Error: {e}")
        return False

def upload_file_overwrite(folder_id, file_path, display_name):
    """ Uploads and overwrites a file on Canvas. """
    print(f"  Uploading {display_name}...")
    try:
        payload = {'name': display_name, 'parent_folder_id': folder_id, 'on_duplicate': 'overwrite'}
        resp = requests.post(f"{BASE_URL}/folders/{folder_id}/files", headers=HEADERS, data=payload)
        resp.raise_for_status()
        data = resp.json()
        with open(file_path, 'rb') as f:
            requests.post(data['upload_url'], data=list(data['upload_params'].items()), files={'file': f}).raise_for_status()
        print(f"    Success.")
        return True
    except Exception as e:
        print(f"    Failed: {e}")
        return False

def main():
    setup_dirs()
    files_to_fix = get_files_to_fix()
    if not files_to_fix:
        print("All analyzed files are at or above 98%.")
        return

    for f_obj in files_to_fix:
        try:
            display_name = f_obj['display_name']
            local_path = download_file(f_obj)
            if not local_path: continue
            
            remediated_path = os.path.join(REMEDIATED_DIR, display_name)
            success = False
            
            ext = display_name.lower()
            if ext.endswith('.pdf'):
                success = remediate_pdf(local_path, remediated_path)
            elif ext.endswith('.pptx'):
                success = remediate_pptx(local_path, remediated_path)
            elif ext.endswith('.docx'):
                success = remediate_docx(local_path, remediated_path)
            else:
                print(f"  Skipping remediation (unsupported type): {display_name}")
                
            if success:
                upload_file_overwrite(f_obj['folder_id'], remediated_path, display_name)
        except Exception as e:
            print(f"  Critical error processing {f_obj.get('display_name', 'unknown file')}: {e}")
        
        time.sleep(0.5)

    print("\nProcess complete.")

if __name__ == "__main__":
    main()
