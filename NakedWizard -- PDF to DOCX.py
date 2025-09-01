import os
from pdf2docx import Converter
from tkinter import Tk, filedialog

def select_folder():
    root = Tk()
    root.withdraw()  # Hide the root window
    folder_path = filedialog.askdirectory(title="Select Folder")
    root.destroy()
    return folder_path

def convert_pdf_to_docx(pdf_file, docx_file):
    cv = Converter(pdf_file)
    cv.convert(docx_file, start=0, end=None)
    cv.close()

def main():
    folder_path = select_folder()
    if not folder_path:
        print("No folder selected. Exiting...")
        return

    pdf_files = [f for f in os.listdir(folder_path) if f.lower().endswith('.pdf')]

    if not pdf_files:
        print("No PDF files found in the selected folder. Exiting...")
        return

    for pdf_file in pdf_files:
        pdf_path = os.path.join(folder_path, pdf_file)
        docx_file = os.path.splitext(pdf_file)[0] + '.docx'
        docx_path = os.path.join(folder_path, docx_file)
        try:
            print(f"Converting {pdf_file} to {docx_file}...")
            convert_pdf_to_docx(pdf_path, docx_path)
            print(f"Successfully converted {pdf_file} to {docx_file}.")
        except Exception as e:
            print(f"Failed to convert {pdf_file} to {docx_file}. Error: {e}")

if __name__ == "__main__":
    main()
