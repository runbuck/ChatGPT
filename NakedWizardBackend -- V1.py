import csv
import os
import sys
import logging
import re
from docx import Document
import PyPDF2
import openpyxl
from datetime import datetime

# Optional: only needed if you truly need to read legacy .doc via COM on Windows
try:
    import win32com.client  # noqa: F401
except Exception:
    win32com = None

def setup_logging(folder_path):
    log_file = os.path.join(folder_path, "#--NakedWizardBackend--V1--LOG.log")
    logging.basicConfig(filename=log_file, level=logging.DEBUG,  # Set to DEBUG level
                        format='%(asctime)s - %(levelname)s - %(message)s',
                        filemode='w')  # 'w' mode ensures the log file is recreated for each run

def read_search_strings(file_path):
    search_strings = []
    column_names = []
    variant_names = []
    total_weight = 0
    try:
        with open(file_path, 'r', encoding='utf-8') as f:
            reader = csv.reader(f, delimiter=',', quotechar='"')  # Handle quoted terms
            for line in f.readlines():
                if '|' in line:
                    terms, score = line.strip().split('|')
                    # Now split the terms by comma, respecting quotes
                    terms = next(csv.reader([terms], quotechar='"', skipinitialspace=True))
                    terms = [term.strip() for term in terms]
                    score = float(score.strip())
                    search_strings.append((terms, score))
                    column_names.append(terms[0])
                    variant_names.append(terms)
                    total_weight += score
                else:
                    logging.warning(f"Skipping malformed line in search strings file: {line}")
    except Exception as e:
        logging.error(f"Error reading search strings file: {e}")
    return search_strings, column_names, variant_names, total_weight


def read_doc(file_path):
    if win32com is None:
        logging.error(f"win32com not available; cannot read DOC file '{file_path}'")
        return ""
    try:
        word = win32com.client.Dispatch("Word.Application")
        doc = word.Documents.Open(file_path)
        content = doc.Range().Text
        doc.Close()
        word.Quit()
        return content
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

def count_mentions(content, term):
    if term == "C#":
        # Special handling for "C#"
        pattern = re.compile(re.escape(term), re.IGNORECASE)
    elif len(term) <= 3:
        # Case-sensitive search for other short terms with length <= 3
        pattern = re.compile(r'\b' + re.escape(term) + r'\b')
    else:
        # Case-insensitive search for longer terms with length > 3
        pattern = re.compile(r'\b' + re.escape(term) + r'\b', re.IGNORECASE)
    
    return len(pattern.findall(content))

def scan_file(file_path, search_strings):
    total_score = 0
    missed_terms = []
    content = ""
    
    if file_path.lower().endswith('.doc'):
        content = read_doc(file_path)
    elif file_path.lower().endswith('.docx'):
        content = read_docx(file_path)
    elif file_path.lower().endswith('.pdf'):
        content = read_pdf(file_path)
    elif file_path.lower().endswith('.txt'):
        content = read_text(file_path)

    if not content:
        logging.info(f"No content read from file '{file_path}'")
        return total_score, missed_terms, [0] * len(search_strings), [""] * len(search_strings)

    dynamic_values = [0] * len(search_strings)
    dynamic_texts = [""] * len(search_strings)
    for i, (terms, term_score) in enumerate(search_strings):
        if terms[0].lower() == "facilitator":
            logging.debug(f"******  Baseline Skill:  {terms[0]} *****")
        term_counts = {term: count_mentions(content, term) for term in terms}
        total_mentions = sum(term_counts.values())

        terms_log = ', '.join([f"{term} ({count})" for term, count in term_counts.items()])
        if terms[0].lower() == "facilitator":
            logging.debug(terms_log)

        if total_mentions > 0:
            score = term_score + 0.1 * total_mentions
            total_score += score
            dynamic_values[i] = score
            dynamic_texts[i] = f"{score:.1f} ({total_mentions}): " + ', '.join([f"{term} ({count})" for term, count in term_counts.items() if count > 0])
        else:
            dynamic_texts[i] = "--"
            missed_terms.append(', '.join(terms))

    return total_score, missed_terms, dynamic_values, dynamic_texts

def scan_folder(folder_path, search_strings, processed_files, shortlist_folder=False, tabled_folder=False):
    """
    Scan a single directory (non-recursive). Avoid double-scanning using processed_files set.
    """
    results = []
    try:
        for entry in os.scandir(folder_path):
            if entry.is_file():
                filename = entry.name
                if '__CV' in filename:
                    abs_path = os.path.abspath(entry.path)
                    if abs_path in processed_files:
                        continue
                    processed_files.add(abs_path)

                    logging.info(f"Processing file: {abs_path}")
                    shortlist_indicator = ""

                    # Determine shortlist status
                    if tabled_folder:
                        shortlist_indicator = "TABLED"
                    elif 'CV__A.' in filename:
                        shortlist_indicator = "PTS Rqstd."
                    elif 'CV__AA.' in filename:
                        shortlist_indicator = "PTS Rcvd."
                    elif 'CV__AAA.' in filename:
                        shortlist_indicator = "Ready to Submit"
                    elif shortlist_folder:
                        shortlist_indicator = "Under Review"

                    # Extract suffix from folder name after " - ", only for TABLED
                    filename_suffix = ""
                    if tabled_folder:
                        parts = os.path.basename(folder_path).split(" - ", 1)
                        if len(parts) > 1:
                            filename_suffix = f" - {parts[1]}"

                    adjusted_filename = filename + filename_suffix

                    score, missed_terms, dynamic_values, dynamic_texts = scan_file(abs_path, search_strings)
                    missed_terms_str = ', '.join(missed_terms)
                    results.append((score, shortlist_indicator, adjusted_filename, missed_terms_str, dynamic_values, dynamic_texts))
                    logging.info(f"Scanned file '{abs_path}' with score {score}")
    except Exception as e:
        logging.warning(f"Could not list files in '{folder_path}': {e}")
    return results

def get_rank_suffix(rank, total):
    if 10 <= rank % 100 <= 20:
        suffix = 'th'
    else:
        suffix = {1: 'st', 2: 'nd', 3: 'rd'}.get(rank % 10, 'th')
    return f"{rank}{suffix} out of {total} submissions."

def clean_keyword(keyword):
    # Remove prefix up to and including ":"
    if ":" in keyword:
        keyword = keyword.split(":", 1)[1].strip()
    
    # Remove suffixes like "(#)"
    keyword = re.sub(r'\s*\(\d+\)\s*', '', keyword)
    
    return keyword.strip()

def post_process_nakedwizard(output_file):
    try:
        wb = openpyxl.load_workbook(output_file)
        ws = wb.active

        # Initialize a dictionary to count mentions for each keyword (from column 5 onwards)
        keyword_count = {col: {} for col in range(5, ws.max_column + 1)}

        # Count how many resumes mention each keyword
        for row in range(3, ws.max_row + 1):  # Start from row 3 to skip the header rows
            for col in keyword_count.keys():
                cell_value = ws.cell(row=row, column=col).value
                if cell_value and cell_value != "--":  # Check if the cell is not empty or the placeholder "--"
                    keywords = cell_value.split(', ')
                    for keyword in keywords:
                        cleaned_keyword = clean_keyword(keyword)
                        if cleaned_keyword in keyword_count[col]:
                            keyword_count[col][cleaned_keyword] += 1
                        else:
                            keyword_count[col][cleaned_keyword] = 1

        # Prepare the summary row data
        single_mentions = []
        mentions_2_3 = []
        mentions_4_6 = []

        for col, keywords in keyword_count.items():
            single_mentions_in_col = []
            mentions_2_3_in_col = []
            mentions_4_6_in_col = []

            for keyword, count in keywords.items():
                if count == 1:
                    single_mentions_in_col.append(keyword)
                elif 2 <= count <= 3:
                    mentions_2_3_in_col.append(keyword)
                elif 4 <= count <= 6:
                    mentions_4_6_in_col.append(keyword)

            # Join the keywords into a comma-separated string
            single_mentions.append(", ".join(single_mentions_in_col))
            mentions_2_3.append(", ".join(mentions_2_3_in_col))
            mentions_4_6.append(", ".join(mentions_4_6_in_col))

        # Insert the new rows after row 2
        ws.insert_rows(3)
        ws.insert_rows(4)
        ws.insert_rows(5)

        # Insert labels starting in column 4
        ws.cell(row=3, column=4).value = "Single Mentions"
        ws.cell(row=4, column=4).value = "Mentions in 2-3 Resumes"
        ws.cell(row=5, column=4).value = "Mentions in 4-6 Resumes"

        # Fill the findings starting in column 5
        for col in range(5, ws.max_column + 1):
            ws.cell(row=3, column=col).value = single_mentions[col-5]
            ws.cell(row=4, column=col).value = mentions_2_3[col-5]
            ws.cell(row=5, column=col).value = mentions_4_6[col-5]

        # Save the updated workbook
        wb.save(output_file)
        logging.info(f"Post-processing complete. Updated file saved as '{output_file}'.")

    except Exception as e:
        logging.error(f"Error during post-processing of '{output_file}': {e}")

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

def main():
    # Check if a parameter is passed in
    if len(sys.argv) > 1:
        folder_path = sys.argv[1]
    else:
        # Ask for the root folder path
        folder_path = input("Enter the root folder path to scan: ").strip()

    # Strip any extraneous quotes or whitespace
    folder_path = folder_path.strip().strip('"')
    folder_path = os.path.abspath(folder_path)  # Handle special characters and make the path absolute
    
    # Setup logging
    setup_logging(folder_path)

    logging.info(f"Using folder path: {folder_path}")
    shortlist_folder_path = os.path.join(folder_path, '# - Shortlist')
    tabled_folder_path = os.path.join(folder_path, '# - Tabled')
    writeup_folder_path = os.path.join(folder_path, '# - Writeup')
    
    if not os.path.isdir(folder_path):
        logging.error(f"The provided path '{folder_path}' is not a valid directory.")
        return

    # Warn instead of aborting if special folders are missing
    if not os.path.isdir(shortlist_folder_path):
        logging.warning(f"The provided shortlist path '{shortlist_folder_path}' is not a valid directory.")
    if not os.path.isdir(tabled_folder_path):
        logging.warning(f"The provided tabled path '{tabled_folder_path}' is not a valid directory.")
    if not os.path.isdir(writeup_folder_path):
        logging.warning(f"The provided writeup path '{writeup_folder_path}' is not a valid directory.")

    search_strings_file = os.path.join(folder_path, '# - Wizard - Search Strings.txt')
    output_file = os.path.join(folder_path, '# - NakedWizard.xlsx')

    if not os.path.exists(search_strings_file):
        logging.error(f"Configuration file '{search_strings_file}' not found in the provided directory.")
        return

    search_strings, column_names, variant_names, total_weight = read_search_strings(search_strings_file)

    # Build the directory list: root + first-level subfolders (incl. Shortlist/Table if present)
    scan_dirs = get_scan_dirs(folder_path, shortlist_folder_path, tabled_folder_path)
    logging.info("Directories to scan (non-recursive per dir):")
    for d in scan_dirs:
        logging.info(f" - {d}")

    # Track processed files to avoid double scanning across overlapping dirs
    processed_files = set()
    results = []

    # 1) Scan root + all first-level subfolders (including '# - Shortlist' and '# - Tabled' if present)
    for d in scan_dirs:
        is_shortlist = (os.path.abspath(d) == os.path.abspath(shortlist_folder_path))
        is_tabled = (os.path.abspath(d) == os.path.abspath(tabled_folder_path))
        results += scan_folder(d, search_strings, processed_files, shortlist_folder=is_shortlist, tabled_folder=is_tabled)

    # 2) Preserve existing behavior: also scan first-level subfolders of Shortlist and Tabled
    if os.path.isdir(shortlist_folder_path):
        try:
            for sub in os.scandir(shortlist_folder_path):
                if sub.is_dir():
                    results += scan_folder(sub.path, search_strings, processed_files, shortlist_folder=True, tabled_folder=False)
        except Exception as e:
            logging.warning(f"Could not enumerate subfolders of '{shortlist_folder_path}': {e}")

    if os.path.isdir(tabled_folder_path):
        try:
            for sub in os.scandir(tabled_folder_path):
                if sub.is_dir():
                    results += scan_folder(sub.path, search_strings, processed_files, shortlist_folder=False, tabled_folder=True)
        except Exception as e:
            logging.warning(f"Could not enumerate subfolders of '{tabled_folder_path}': {e}")

    # Sort results by score in descending order
    results.sort(reverse=True, key=lambda x: x[0])

    total_resumes = len(results)
    best_score = results[0][0] if results else 0

    # Write results to the Excel file
    try:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "NakedWizard"
        
        # Write the header rows
        header_row_1 = ["Score", "Shortlisted", "Resume", "Gaps"] + column_names
        header_row_2 = ["", "", "", ""] + [', '.join(variants[1:]) for variants in variant_names]

        ws.append(header_row_1)
        ws.append(header_row_2)

        # Write the data rows
        for rank, (score, shortlist_indicator, filename, missed_terms, dynamic_values, dynamic_texts) in enumerate(results, start=1):
            gaps = [column_names[i] for i, value in enumerate(dynamic_values) if value == 0]
            row = [score, shortlist_indicator, filename, ', '.join(gaps)] + dynamic_texts
            ws.append(row)

        wb.save(output_file)
        logging.info(f"Results written to '{output_file}'")
        
        # Post-process the NakedWizard output file
        post_process_nakedwizard(output_file)

    except Exception as e:
        logging.error(f"Error writing to output file '{output_file}': {e}")


if __name__ == "__main__":
    main()
