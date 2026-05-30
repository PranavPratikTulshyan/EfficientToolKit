import os
import csv


def checkPath(path):
    if not os.path.exists(path):
        os.makedirs(path)
 

def is_excel_file(filename):
    allowed_extensions = ['.xlsx', '.xls']
    _, file_extension = os.path.splitext(filename)
    return file_extension.lower() in allowed_extensions


def is_json_file(filename):
    allowed_extensions = ['.json']
    _, file_extension = os.path.splitext(filename)
    return file_extension.lower() in allowed_extensions


def is_word_file(filename):
    allowed_extensions = ['.docx', '.doc']
    _, file_extension = os.path.splitext(filename)
    return file_extension.lower() in allowed_extensions


def get_file_path(path,file):
    with open(path, 'wb') as temp_file1:
        temp_file1.write(file.read())
        return temp_file1.name

    # --- RazorPayKeys ---


def check_serial_key(serial_key, csv_filename):
    try:
        with open(csv_filename, 'r') as csv_file:
            csv_reader = csv.reader(csv_file)
            for row in csv_reader:
                if serial_key in row:
                    return True
            return False
    except FileNotFoundError:
        print(f"CSV file '{csv_filename}' not found.")
        return False
    

