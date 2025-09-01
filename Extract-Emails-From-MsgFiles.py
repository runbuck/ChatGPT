import os
import extract_msg
import tkinter as tk
from tkinter import filedialog
import re

def extract_unique_emails(folder):
    emails = set()

    # Define both the main folder and "# - Tabled" subfolder
    folders_to_check = [folder]
    tabled_folder = os.path.join(folder, "# - Tabled")
    if os.path.exists(tabled_folder):
        folders_to_check.append(tabled_folder)

    # Loop through both folders
    for f in folders_to_check:
        msg_files = [file for file in os.listdir(f) if file.endswith('.msg')]
        
        for filename in msg_files:
            try:
                msg = extract_msg.Message(os.path.join(f, filename))
                sender_email = msg.sender
                if sender_email:
                    cleaned_email = clean_email(sender_email.strip())
                    if cleaned_email:
                        emails.add(cleaned_email)
            except Exception as e:
                print(f"Failed to process file {filename} in {f}: {e}")

    return emails

def clean_email(email):
    if '<' in email and '>' in email:
        match = re.search(r'<(.*?)>', email)
        if match:
            return match.group(1).strip()
    return email.strip()

def save_emails_to_file(emails, output_file):
    with open(output_file, 'w') as file:
        for email in sorted(emails):
            file.write(f"{email}\n")

def prompt_for_folder():
    root = tk.Tk()
    root.withdraw()
    folder_path = filedialog.askdirectory()
    return folder_path

def main():
    folder_path = prompt_for_folder()
    if folder_path:
        print(f"Selected folder: {folder_path}")
        emails = extract_unique_emails(folder_path)

        if emails:
            output_file = os.path.join(folder_path, f"{len(emails)} - Unique Emails.txt")
            save_emails_to_file(emails, output_file)
            print(f"Unique emails saved to {output_file}")
            print(f"Total unique emails found: {len(emails)}")
        else:
            print("No emails found in .msg files.")
    else:
        print("No folder selected.")

if __name__ == "__main__":
    main()
