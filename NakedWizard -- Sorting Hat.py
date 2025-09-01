import os
import time
import re
from watchdog.observers import Observer
from watchdog.events import FileSystemEventHandler
import docx2txt
import PyPDF2
from zipfile import BadZipFile

class FileHandler(FileSystemEventHandler):
    def __init__(self, folder_path):
        self.folder_path = folder_path

    def on_created(self, event):
        if event.is_directory:
            return
        else:
            most_recent_file = event.src_path  # Get the path of the new file
            if most_recent_file.endswith('.msg'):
                self.handle_msg_file(most_recent_file)
            else:
                if self.is_file_ready(most_recent_file):
                    try:
                        first_name, last_name = self.extract_names(most_recent_file)
                        first_name = first_name.replace(" ", "")  # Remove spaces between first and middle names
                        new_filename = self.construct_new_filename(most_recent_file, first_name, last_name)
                        new_filepath = os.path.join(self.folder_path, new_filename)
                        new_filepath = self.get_unique_filename(new_filepath)
                        self.rename_file_with_retry(most_recent_file, new_filepath)
                        print(f'Renamed file to: {new_filename}')
                    except BadZipFile:
                        print(f"Error: The file {most_recent_file} is not a valid .docx file or is currently in use.")

    def handle_msg_file(self, most_recent_file):
        most_recent_files = self.get_most_recent_files(exclude=most_recent_file)
        if most_recent_files:
            second_most_recent_file = most_recent_files[0]
            base_filename = os.path.splitext(os.path.basename(second_most_recent_file))[0]
            new_filename = base_filename.replace('__CV', '__Email') + ".msg"
            new_filepath = os.path.join(self.folder_path, new_filename)
            new_filepath = self.get_unique_filename(new_filepath)
            self.rename_file_with_retry(most_recent_file, new_filepath)
            print(f'Renamed .msg file to: {new_filename}')

    def is_file_ready(self, filepath, wait_time=1, retries=5):
        """Check if the file is ready for processing by ensuring it's not empty and its size is stable."""
        for _ in range(retries):
            if os.path.exists(filepath) and os.path.getsize(filepath) > 0:
                initial_size = os.path.getsize(filepath)
                time.sleep(wait_time)
                if os.path.getsize(filepath) == initial_size:
                    return True
            time.sleep(wait_time)
        print(f"File {filepath} is not ready for processing after {retries} retries.")
        return False

    def get_most_recent_files(self, exclude=None):
        files = [os.path.join(self.folder_path, f) for f in os.listdir(self.folder_path) if os.path.isfile(os.path.join(self.folder_path, f))]
        if exclude:
            files = [f for f in files if f != exclude]  # Exclude the current file
        files.sort(key=os.path.getmtime, reverse=True)
        return files

    def extract_names(self, filepath):
        first_name = 'TBD'
        last_name = 'TBD'
        if filepath.endswith('.pdf'):
            text = self.extract_text_from_pdf(filepath)
        elif filepath.endswith('.docx'):
            text = self.extract_text_from_docx(filepath)
        else:
            text = ""

        lines = text.splitlines()
        if lines:
            # Directly check the first few lines for a possible name
            for line in lines[:3]:  # Prioritize the first three lines
                match = re.search(r'\b([A-Z][a-zA-Z]+)\s([A-Z][a-zA-Z]+)\b', line)
                if match:
                    first_name, last_name = match.groups()
                    break
        return first_name, last_name

    def extract_text_from_pdf(self, filepath):
        text = ""
        with open(filepath, 'rb') as file:
            reader = PyPDF2.PdfReader(file)
            for page in reader.pages:
                text += page.extract_text()
        return text

    def extract_text_from_docx(self, filepath):
        try:
            text = docx2txt.process(filepath)
        except BadZipFile:
            raise BadZipFile(f"The file {filepath} is not a valid .docx file or is currently in use.")
        return text

    def construct_new_filename(self, filepath, first_name, last_name):
        _, file_extension = os.path.splitext(filepath)
        new_filename = f"{last_name},{first_name}__CV{file_extension}"
        return new_filename

    def get_unique_filename(self, filepath):
        base, extension = os.path.splitext(filepath)
        counter = 1
        new_filepath = filepath
        while os.path.exists(new_filepath):
            new_filepath = f"{base}_{counter}{extension}"
            counter += 1
        return new_filepath

    def rename_file_with_retry(self, src, dst, retries=5, delay=1):
        for i in range(retries):
            try:
                os.rename(src, dst)
                return
            except PermissionError:
                print(f"PermissionError: File is in use, retrying in {delay} seconds...")
                time.sleep(delay)
        print(f"Failed to rename {src} after {retries} retries.")

if __name__ == "__main__":
    path = input("Enter the path to the folder you want to monitor: ").strip()
    if not os.path.isdir(path):
        print(f"The path {path} is not a valid directory.")
    else:
        event_handler = FileHandler(path)
        observer = Observer()
        observer.schedule(event_handler, path, recursive=False)
        observer.start()
        print(f"Monitoring directory: {path}")

        try:
            while True:
                time.sleep(1)
        except KeyboardInterrupt:
            observer.stop()
        observer.join()
