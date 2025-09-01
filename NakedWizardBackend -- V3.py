import os
import sys
import logging
import re
from docx import Document
import PyPDF2
import fitz  # PyMuPDF
from datetime import datetime
from dateutil.parser import parse

# Optional: only needed if you truly need to read legacy .doc via COM on Windows
try:
    import win32com.client  # noqa: F401
except Exception:
    win32com = None

def configure_logging(log_dir, script_name):
    log_file = os.path.join(log_dir, f"# - LOG - {script_name}.log")
    logging.basicConfig(filename=log_file, level=logging.INFO,
                        format='%(asctime)s - %(levelname)s - %(message)s',
                        filemode='w')  # 'w' mode ensures the log file is recreated for each run

def read_doc(file_path):
    if win32com is None:
        logging.error(f"win32com not available; cannot read DOC file '{file_path}'")
        return ""
    try:
        word = win32com.client.Dispatch("Word.Application")
        doc = word.Documents.Open(file_path)
        content = []
        for paragraph in doc.Paragraphs:
            content.append(paragraph.Range.Text)
        doc.Close()
        word.Quit()
        return '\n'.join(content)
    except Exception as e:
        logging.error(f"Error reading DOC file '{file_path}': {e}")
        return ""

def read_docx(file_path):
    try:
        doc = Document(file_path)
        return '\n'.join([para.text for para in doc.paragraphs])
    except Exception as e:
        logging.error(f"Error reading DOCX file '{file_path}': {e}")
        return ""

def read_pdf(file_path):
    try:
        with open(file_path, 'rb') as f:
            reader = PyPDF2.PdfReader(f)
            content = []
            for page in reader.pages:
                text = page.extract_text()
                if text:
                    content.append(text)
            return '\n'.join(content)
    except PyPDF2.errors.PdfReadError as e:
        logging.error(f"Error reading PDF file '{file_path}': {e}")
        return ""
    except Exception as e:
        logging.error(f"Unknown error reading PDF file '{file_path}': {e}")
        return ""

def read_text(file_path):
    try:
        with open(file_path, 'r', encoding='utf-8') as f:
            return f.read()
    except Exception as e:
        logging.error(f"Error reading text file '{file_path}': {e}")
        return ""

def extract_text_from_pdf(pdf_path):
    try:
        doc = fitz.open(pdf_path)
        content = []
        for page in doc:
            text = page.get_text()
            if text:
                content.append(text)
        return '\n'.join(content)
    except Exception as e:
        logging.error(f"Error extracting text from PDF file '{pdf_path}': {e}")
        return ""

def parse_date(date_str):
    try:
        return parse(date_str)
    except ValueError:
        if date_str.lower() in ['now', 'present', 'current']:
            return datetime.now()
        return None

def find_job_dates(content, filename):
    pattern = re.compile(r"""
       \s*((Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Sept|Oct|Nov|Dec)’\d{2}|\d{2}/\d{4}|(January|February|March|April|May|June|July|August|September|October|November|December)\s\d{4}|\d{4}|(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Sept|Oct|Nov|Dec)\s\d{4})\s*(–|to|--|-|till|—)\s*(Present|present|Now|now|Current|current|date|\d{4}|(January|February|March|April|May|June|July|August|September|October|November|December)\s\d{4}|\d{2}/\d{4}|(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Sept|Oct|Nov|Dec)’\d{2})
    """, re.VERBOSE)

    lines = content.split('\n')
    found = False

    for line_number, line in enumerate(lines):
        match = pattern.search(line)
        if match:
            logging.info(f"[{filename}] -- Date string FOUND on line [{line_number + 1}]: {match.group()}")
            found = True

    return found

def get_scan_dirs(root_path, shortlist_path, tabled_path):
    """
    Return a de-duplicated list of directories to scan:
    - the root folder itself
    - # - Shortlist (if present)
    - # - Tabled (if present)
    - all first-level subfolders directly under root (non-recursive)
    Avoid duplicates and non-directories.
    """
    dirs = []
    seen = set()

    def add_dir(d):
        d = os.path.abspath(d)
        if os.path.isdir(d) and d not in seen:
            dirs.append(d)
            seen.add(d)

    add_dir(root_path)
    add_dir(shortlist_path)
    add_dir(tabled_path)

    # Add all first-level subfolders off the root
    try:
        for entry in os.scandir(root_path):
            if entry.is_dir():
                add_dir(entry.path)
    except Exception as e:
        logging.warning(f"Could not enumerate subfolders of '{root_path}': {e}")

    return dirs

def process_file(file_path, processed_files):
    """Process a single file if it hasn't been processed yet."""
    abs_path = os.path.abspath(file_path)
    if abs_path in processed_files:
        return  # skip duplicates

    processed_files.add(abs_path)
    logging.info(f"Processing file: {abs_path}")

    content = ""
    if abs_path.lower().endswith('.doc'):
        content = read_doc(abs_path)
    elif abs_path.lower().endswith('.docx'):
        content = read_docx(abs_path)
    elif abs_path.lower().endswith('.pdf'):
        content = read_pdf(abs_path)
    elif abs_path.lower().endswith('.txt'):
        content = read_text(abs_path)

    if content:
        found_dates = find_job_dates(content, os.path.basename(abs_path))
        if not found_dates and abs_path.lower().endswith('.pdf'):
            # Second pass for stubborn PDFs
            content = extract_text_from_pdf(abs_path)
            if content:
                find_job_dates(content, os.path.basename(abs_path))

if __name__ == "__main__":
    # Check if a parameter is passed in
    if len(sys.argv) > 1:
        folder_path = sys.argv[1]
    else:
        # Ask for the root folder path
        folder_path = input("Enter the root folder path to scan: ").strip()

    # Strip any extraneous quotes or whitespace
    folder_path = folder_path.strip().strip('"')
    folder_path = os.path.abspath(folder_path)  # Handle special characters and make the path absolute

    if not os.path.isdir(folder_path):
        print(f"The provided path '{folder_path}' is not a valid directory.")
        sys.exit(1)

    # Configure logging in the provided directory
    script_name = os.path.splitext(os.path.basename(__file__))[0]
    configure_logging(folder_path, script_name)

    logging.info(f"Using folder path: {folder_path}")

    shortlist_folder_path = os.path.join(folder_path, '# - Shortlist')
    tabled_folder_path = os.path.join(folder_path, '# - Tabled')

    if not os.path.isdir(shortlist_folder_path):
        logging.warning(f"The provided shortlist path '{shortlist_folder_path}' is not a valid directory.")
    if not os.path.isdir(tabled_folder_path):
        logging.warning(f"The provided tabled path '{tabled_folder_path}' is not a valid directory.")

    # Build the directory list: root + first-level subfolders (incl. Shortlist/Table)
    scan_dirs = get_scan_dirs(folder_path, shortlist_folder_path, tabled_folder_path)
    logging.info("Directories to scan (non-recursive per dir):")
    for d in scan_dirs:
        logging.info(f" - {d}")

    # Track processed files to avoid double scanning
    processed_files = set()

    # Loop through files in each directory (non-recursive per dir)
    for folder in scan_dirs:
        try:
            for entry in os.scandir(folder):
                if entry.is_file():
                    filename = entry.name
                    if '__CV' in filename:
                        process_file(entry.path, processed_files)
        except Exception as e:
            logging.warning(f"Could not list files in '{folder}': {e}")

    print(f"Ready to process files in {folder_path}")
