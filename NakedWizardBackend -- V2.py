import os
import sys
import logging
import re
import spacy
import nltk
import openpyxl
from docx import Document
import PyPDF2
import win32com.client
from datetime import datetime
from dateutil.parser import parse
from nltk.corpus import stopwords

# Ensure NLTK stopwords are downloaded
nltk.download('stopwords')
stop_words = set(stopwords.words('english'))

# Load Spacy NLP model
nlp = spacy.load('en_core_web_sm')

# Configure logging
script_name = os.path.splitext(os.path.basename(__file__))[0]
log_file = os.path.join(os.path.dirname(__file__), f"{script_name}--LOG.log")

logging.basicConfig(filename=log_file, level=logging.INFO,
                    format='%(asctime)s - %(levelname)s - %(message)s',
                    filemode='w')  # 'w' mode ensures the log file is recreated for each run

def read_search_strings(file_path):
    search_strings = []
    column_names = []
    try:
        with open(file_path, 'r', encoding='utf-8') as f:
            lines = f.readlines()
            for line in lines:
                if '|' in line:
                    terms, score = line.strip().split('|')
                    terms = terms.split(',')
                    score = float(score.strip())
                    search_strings.append((terms, score))
                    column_names.append(terms[0].strip())
                else:
                    logging.warning(f"Skipping malformed line in search strings file: {line}")
    except Exception as e:
        logging.error(f"Error reading search strings file: {e}")
    return search_strings, column_names

def read_doc(file_path):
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
            return '\n'.join([page.extract_text() for page in reader.pages])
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

def find_phrase_offset(content, phrase):
    match = re.search(phrase, content, re.IGNORECASE)
    if match:
        return match.start()
    return -1

def parse_date(date_str):
    try:
        return parse(date_str)
    except ValueError:
        if date_str.lower() in ['now', 'present', 'current']:
            return datetime.now()
        return None

def calculate_duration(start_date, end_date):
    if start_date and end_date:
        duration = (end_date - start_date).days / 365.25
        return round(duration, 1)
    return 0

def extract_job_details(content, offset_start, offset_end):
    job_details = []
    lines = content.split('\n')[offset_start:offset_end]
    company = None
    start_date = None
    end_date = None

    for line in lines:
        parts = line.split(":")
        if len(parts) > 1:
            key, value = parts[0].strip().lower(), parts[1].strip()
            if "company" in key:
                company = value
            elif "start date" in key:
                start_date = parse_date(value)
            elif "end date" in key:
                end_date = parse_date(value)

    if start_date and not end_date:
        end_date = datetime.now()

    duration = calculate_duration(start_date, end_date)
    job_details.append((company, start_date, end_date, duration))

    return job_details

def derive_offsets(content, filename):
    # Define patterns to identify job date ranges
    date_patterns = [
        re.compile(r'\b(\d{1,2}/\d{4})\s*.\s*(present|now|current)\b', re.I),
        re.compile(r'\b(\d{1,2}/\d{4})\s*.\s*(\d{1,2}/\d{4})\b', re.I),
        re.compile(r'\b([a-zA-Z]{3,9} \d{4})\s*.\s*(present|now|current)\b', re.I),
        re.compile(r'\b([a-zA-Z]{3,9} \d{4})\s*.\s*([a-zA-Z]{3,9} \d{4})\b', re.I),
        re.compile(r'\b(\d{4})\s*.\s*(\d{4})\b', re.I),
    ]

    offsets = []
    lines = content.split('\n')
    job_start = None
    job_end = None

    # Loop through all lines to identify job sections
    for line_number, line in enumerate(lines):
        for pattern in date_patterns:
            match = pattern.search(line)
            if match:
                job_start = job_end + 1 if job_end is not None else 0
                job_end = line_number

                job_start_date, job_end_date = match.groups()
                job_start_date = parse_date(job_start_date)
                job_end_date = parse_date(job_end_date or "present")

                if not job_start_date or not job_end_date:
                    logging.warning(f"Date parsing failed for line: {line}")
                    continue

                job_start_date_str = job_start_date.strftime('%m/%Y')
                job_end_date_str = job_end_date.strftime('%m/%Y')
                job_start_end_str = f"{job_start_date_str} -- {job_end_date_str}"
                duration = calculate_duration(job_start_date, job_end_date)

                offsets.append((filename, "Job", job_start, job_end, job_start_date_str, job_end_date_str, job_start_end_str, duration))
                break

    # Create a header record if there are job sections
    if offsets:
        first_job_start = offsets[0][2]
        offsets.insert(0, (filename, "Header", 0, first_job_start - 1, None, None, None, 0.5))
    else:
        offsets.insert(0, (filename, "Header", 0, len(lines) - 1, None, None, None, 0.5))

    return offsets

def scan_resume(file_path, search_strings):
    content = ""
    if file_path.endswith('.doc'):
        content = read_doc(file_path)
    elif file_path.endswith('.docx'):
        content = read_docx(file_path)
    elif file_path.endswith('.pdf'):
        content = read_pdf(file_path)
    elif file_path.endswith('.txt'):
        content = read_text(file_path)

    if not content:
        logging.info(f"No content read from file '{file_path}'")
        return [], []

    offsets = derive_offsets(content, os.path.basename(file_path))
    mentions_dtl = []

    for terms, _ in search_strings:
        for term in terms:
            for offset in offsets:
                section_content = '\n'.join(content.split('\n')[offset[2]:offset[3]])
                if term.lower() in section_content.lower():
                    if offset[1] == "Header":
                        mentions_dtl.append((terms[0], term, offset[2], offset[1], None, 0.5))
                    elif offset[1] == "Job":
                        mentions_dtl.append((terms[0], term, offset[2], offset[1], offset[3], offset[7]))
                    elif offset[1] == "Summary":
                        mentions_dtl.append((terms[0], term, offset[2], offset[1], None, 0.5))

    return mentions_dtl, offsets

def summarize_mentions(mentions_dtl, offsets, resume_name):
    summary_tmp = []
    summary = []

    header_summary = {}
    job_summary = {}
    summary_summary = {}

    for mention in mentions_dtl:
        skill = mention[0]
        duration = mention[5]
        mention_type = mention[3]
        job_uid = mention[4]

        if mention_type == "Header":
            if skill not in header_summary:
                header_summary[skill] = 0
            header_summary[skill] = max(header_summary[skill], duration)
        elif mention_type == "Job":
            if (skill, job_uid) not in job_summary:
                job_summary[(skill, job_uid)] = 0
            job_summary[(skill, job_uid)] += duration
        elif mention_type == "Summary":
            if skill not in summary_summary:
                summary_summary[skill] = 0
            summary_summary[skill] = max(summary_summary[skill], duration)

    for skill, duration in header_summary.items():
        summary_tmp.append((resume_name, skill, "Header", None, None, None, duration))

    for (skill, job_uid), duration in job_summary.items():
        job_info = next((offset for offset in offsets if offset[3] == job_uid), None)
        if job_info:
            job_company = job_info[4]
            job_start_dt = job_info[5]
            job_end_dt = job_info[6]
            job_duration = job_info[7]
            summary_tmp.append((resume_name, skill, "Job", job_uid, job_company, job_start_dt, job_end_dt, job_duration, duration))

    for skill, duration in summary_summary.items():
        summary_tmp.append((resume_name, skill, "Summary", None, None, None, duration))

    final_summary = {}
    for summary_row in summary_tmp:
        skill = summary_row[1]
        duration = summary_row[-1]
        if skill not in final_summary:
            final_summary[skill] = 0
        final_summary[skill] += duration

    for skill, duration in final_summary.items():
        summary.append((skill, duration))

    return summary, summary_tmp

def append_to_log(log_file_path, data, headers):
    try:
        if not os.path.exists(log_file_path):
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "Summary"
            ws.append(headers)
            wb.save(log_file_path)
        
        wb = openpyxl.load_workbook(log_file_path)
        ws = wb.active

        for row in data:
            ws.append(row)
        
        wb.save(log_file_path)
    except Exception as e:
        logging.error(f"Error writing to log file '{log_file_path}': {e}")
        print(f"Error writing to log file: {e}")

def create_output_file(output_file, results, search_strings):
    try:
        if not os.path.exists(output_file):
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "NakedWizard"
            header = ["Score", "Resume", "Status", "Gaps"] + [terms[0] for terms, _ in search_strings]
            ws.append(header)
            wb.save(output_file)
        
        wb = openpyxl.load_workbook(output_file)
        ws = wb.active
        
        for result in results:
            score, filename, status, gaps, summary = result
            row = [score, filename, status, gaps]
            
            for terms, _ in search_strings:
                skill_duration = next((duration for skill, duration in summary if skill == terms[0]), 0)
                row.append(skill_duration)
            
            ws.append(row)
        
        wb.save(output_file)
        logging.info(f"Results written to '{output_file}'")
    except Exception as e:
        logging.error(f"Error writing to output file '{output_file}': {e}")
        print(f"Error writing to output file: {e}")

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
    
    logging.info(f"Using folder path: {folder_path}")
    shortlist_folder_path = os.path.join(folder_path, '# - Shortlist')
    tabled_folder_path = os.path.join(folder_path, '# - Tabled')
    
    if not os.path.isdir(folder_path):
        logging.error(f"The provided path '{folder_path}' is not a valid directory.")
        return

    if not os.path.isdir(shortlist_folder_path):
        logging.warning(f"The provided shortlist path '{shortlist_folder_path}' is not a valid directory.")
        return

    if not os.path.isdir(tabled_folder_path):
        logging.warning(f"The provided tabled path '{tabled_folder_path}' is not a valid directory.")
        return

    search_strings_file = os.path.join(folder_path, '# - 1stPassRank - Search Strings.txt')
    output_file = os.path.join(folder_path, '# - 1stPassRank - Current Ranking.xlsx')
    log_mentions_summary_path = os.path.join(folder_path, '#-Log-Mentions-Summary.xlsx')
    log_offset_path = os.path.join(folder_path, '#-Log-Offset.xlsx')

    print(f"Log file will be saved to: {log_mentions_summary_path}")

    if not os.path.exists(search_strings_file):
        logging.error(f"Configuration file '{search_strings_file}' not found in the provided directory.")
        return

    search_strings, column_names = read_search_strings(search_strings_file)
    
    # Scan the root folder
    results = []
    for folder in [folder_path, shortlist_folder_path, tabled_folder_path]:
        for filename in os.listdir(folder):
            if '__CV' in filename and os.path.isfile(os.path.join(folder, filename)):
                file_path = os.path.join(folder, filename)
                status = ""
                if 'CV__A.' in filename:
                    status = "PTS Rqstd."
                elif 'CV__AA.' in filename:
                    status = "PTS Rcvd."
                elif 'CV__AAA.' in filename:
                    status = "Ready to Submit"

                mentions_dtl, offsets = scan_resume(file_path, search_strings)
                summary, summary_tmp = summarize_mentions(mentions_dtl, offsets, filename)
                
                # Append MENTIONS-SMMRY-PASS1 to log file
                append_to_log(log_mentions_summary_path, summary_tmp, ["Resume Name", "Baseline Skill", "Type", "Job-UID", "Job-Company", "Job-Start-Dt", "Job-End-Dt", "Duration"])

                # Output OFFSET variable to an XLS file
                offsets_sorted = sorted(offsets, key=lambda x: (x[0], x[2], x[3])) # Corrected sorting
                offset_data = [(filename,) + offset for offset in offsets_sorted]
                append_to_log(log_offset_path, offset_data, ["Filename", "Type", "Line-Start", "Line-End", "Job-Start", "Job-End", "Job-Start-End", "Duration"])

                # Calculate score
                score = 0
                for skill, duration in summary:
                    for terms, weight in search_strings:
                        if terms[0] == skill:
                            score += duration * weight
                
                # Identify gaps
                gaps = [terms[0] for terms, _ in search_strings if terms[0] not in [skill for skill, _ in summary]]
                gap_str = ', '.join(gaps)
                
                results.append((score, filename, status, gap_str, summary))
                logging.info(f"Scanned file '{file_path}' with score {score}")

    # Sort results by score in descending order
    results.sort(reverse=True, key=lambda x: x[0])

    # Create the output file
    create_output_file(output_file, results, search_strings)

if __name__ == "__main__":
    main()
