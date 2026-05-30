import os
import math
from PyPDF2 import PdfReader, PdfWriter, PdfMerger
import datetime
from fpdf import FPDF
import subprocess
import platform
import logging
import functools

import time
# Custom logger only for print
print_logger = logging.getLogger('apps.tools.print')
print_logger.setLevel(logging.INFO)

# Setting a handler to log to console (can be file if required)
handler = logging.StreamHandler()  # Replace with logging.FileHandler('print.log') for file logging
formatter = logging.Formatter('%(asctime)s - %(message)s')
handler.setFormatter(formatter)

# Attach handler to the print-specific logger
print_logger.addHandler(handler)

# Disable propagation so that only print statements are logged by this logger
print_logger.propagate = False

# Override print to log messages only
def print(*args, **kwargs):
    message = " ".join(map(str, args))
    print_logger.info(message)

# Logging decorator (general logger for function execution logs)
def log_decorator(func):
    general_logger = logging.getLogger('apps.tools')
    general_logger.setLevel(logging.INFO)

    @functools.wraps(func)
    def wrapper(*args, **kwargs):
        general_logger.info(f"Executing {func.__name__}")
        try:
            result = func(*args, **kwargs)
            general_logger.info(f"{func.__name__} returned {type(result)}")  # Only log the type of the result
            return result
        except Exception as e:
            general_logger.error(f"Error in {func.__name__}: {e}")
            raise
    return wrapper





@log_decorator
def split_pdf(filepath, split_type="page_wise", split_set=1):
    try:    
        output_file_list = []

        with open(filepath, 'rb') as f:
            pdf = PdfReader(f)

            if split_type == "page_wise":
                for i in range(len(pdf.pages)):
                    writer = PdfWriter()
                    writer.add_page(pdf.pages[i])  # Use add_page() instead of writer.pages[i]

                    filename = os.path.splitext(os.path.basename(filepath))[0]
                    newfile = os.path.join(os.path.dirname(filepath), f"{filename}_Page_{i+1}.pdf")
                    with open(newfile, "wb") as output:
                        writer.write(output)
                    output_file_list.append(newfile)
                    # print(f"The file has been saved as {newfile}")


            elif split_type == "cummulative":

                # Code for cumulative splitting
                writer = PdfWriter()  # Moved the initialization outside the loop
                for i in range(len(pdf.pages)):
                    page = pdf.pages[i]
                    writer.add_page(page)

                    filename = os.path.splitext(os.path.basename(filepath))[0]
                    newfile = os.path.join(os.path.dirname(filepath), f"{filename}_Page_1-{i+1}.pdf")
                    with open(newfile, "wb") as output:
                        writer.write(output)
                    output_file_list.append(newfile)

            elif split_type == "oddeven":
                writer1 = PdfWriter()
                writer2 = PdfWriter()
                # for i in range(0, pdf.getNumPages()):
                for i in range(0, len(pdf.pages)):
                    page = pdf.pages[i]
                    if (i+1) % 2 == 0:
                        writer1.add_page(page)
                    else:
                        writer2.add_page(page)

                filename = os.path.splitext(os.path.basename(filepath))[0]
                newfile_even = os.path.join(os.path.dirname(filepath), f"{filename}_Even Pages.pdf")
                newfile_odd = os.path.join(os.path.dirname(filepath), f"{filename}_Odd Pages.pdf")

                with open(newfile_even, "wb") as output_even, open(newfile_odd, "wb") as output_odd:
                    writer1.write(output_even)
                    writer2.write(output_odd)

                output_file_list.append(newfile_even)
                output_file_list.append(newfile_odd)

            elif split_type == "ranges":
                tot_page = len(pdf.pages)
                print(len(pdf.pages))
                print(type(split_set))
                print(int(split_set))
                split_set=int(split_set)

                files = math.ceil(tot_page/int(split_set))
                a = 0
                for i in range(files):
                    writer1 = PdfWriter()
                    try:
                        for j in range(0, split_set):
                            page = pdf.pages[a]
                            a += 1
                            writer1.add_page(page)

                        filename = os.path.splitext(os.path.basename(filepath))[0]
                        newfile = os.path.join(os.path.dirname(filepath), f"{filename}_Set_{i+1}.pdf")
                        output_file_list.append(newfile)
                        with open(newfile, "wb") as output:
                            writer1.write(output)

                    except IndexError:
                        for j in range(0, tot_page - a):
                            page = pdf.pages[a]
                            a += 1
                            writer1.add_page(page)
                        filename = os.path.splitext(os.path.basename(filepath))[0]
                        newfile = os.path.join(os.path.dirname(filepath), f"{filename}_Set_{i+1}.pdf")
                        output_file_list.append(newfile)
                        with open(newfile, "wb") as output:
                            writer1.write(output)

            elif split_type == "split_equal":
                set=int(split_set)
                # tot_page = pdf.getNumPages()
                tot_page = len(pdf.pages)
                set_new=math.floor(tot_page/set)

                files = math.ceil(tot_page / set)

                a = 0

                for i in range(set):

                    writer1 = PdfWriter()

                    try:
                        for j in range(0, set_new):
                            page = pdf.pages[a]
                            a = a + 1

                            writer1.add_page(page)

                        filename = os.path.splitext(os.path.basename(filepath))[0]
                        newfile = os.path.join(os.path.dirname(filepath), f"{filename}_Set_{i+1}.pdf")
                        
                        output = open(newfile, "wb")
                        writer1.write(output)

                        output.close()

                    except IndexError:
                        for j in range(0, tot_page - a):
                            page = pdf.pages[a]
                            a = a + 1

                            writer1.add_page(page)

                        filename = os.path.splitext(os.path.basename(filepath))[0]
                        newfile = os.path.join(os.path.dirname(filepath), f"{filename}_Set_{i+1}.pdf")            

                        output = open(newfile, "wb")
                        writer1.write(output)
                        output.close()
                    
                    output_file_list.append(newfile)
        
        return {
            'status': 'Success',
            'message': 'PDF has been Split Successfully',  
            "output": output_file_list
        }

    except Exception as e:
        error_message=f"Error Occured as {e} "
        return{
            'status': 'Failure',
            'message': error_message
            }
    
@log_decorator
def sort_pdf(filepath):
    try:
            
        output_pdf = PdfWriter()
        original_file = os.path.basename(filepath)
        with open(filepath, 'rb') as readfile:
            input_pdf = PdfReader(readfile)
            for page in reversed(input_pdf.pages):
                output_pdf.add_page(page)
            folder = os.path.dirname(filepath)
            timestamp=datetime.datetime.now().strftime("%d%m%Y%H%M%S")
            filename = os.path.join(folder, f"EffCorp{os.path.splitext(original_file)[0]}_{timestamp}_sorted.pdf")
            with open(filename, "wb") as writefile:
                output_pdf.write(writefile)

        return {
            'status': 'Success',
            'message': 'PDF has been Sorted in Reverse Order Successfully',  
            'output': filename
        }

        
    except Exception as e:
        error_message=f"Error Occured as {e} "
        return{
            'status': 'Failure',
            'message': error_message
            }

@log_decorator
def sort_pdf_bulk(filepaths):
    output_list = []
    mapping = {}
    success_count = 0  # Counter for successful conversions
    total_files = len(filepaths)  # Total number of files

    for filepath in filepaths:
        result = sort_pdf(filepath)
        status = result.get('status')
        output = result.get('output')
        
        if status == 'Success' and output:
            success_count += 1  # Increment success count
            output_list.append(output)                
        
        mapping[filepath] = {
            'status': status,
            'message': result.get('message'),
            'output': output if status == 'Success' else None
        }        

    # Calculate the success rate
    success_rate = success_count / total_files

    # Determine the final status based on the success count and rate
    final_status = 'Success' if success_count >= 2 or success_rate >= 0.5 else 'Failure'

    return {
        'status': final_status,
        'message': 'All PDF Files have been Sorted.' if final_status == 'Success' else 'sort_pdf processing encountered too many errors.',
        'output': output_list if final_status == 'Success' else [],
        'mapping': mapping
    }

@log_decorator
def combine_pdf(filenames, odd_even=False):
    try:
        merged = PdfMerger()

        if odd_even:
            pdf_blank = FPDF()
            pdf_blank.add_page()
            pdf_blank.output("Blankpage.pdf")

            g = open("Blankpage.pdf", 'rb')
            pdf_1 = PdfReader(g)

        for file in filenames:
            f = open(file, 'rb')
            pdf = PdfReader(f)

            if odd_even and (len(pdf.pages) + 1) % 2 == 0: #pdf.getNumPages()
                merged.append(pdf)
                merged.append(pdf_1)
                f.close()
            else:
                merged.append(pdf)
                f.close()

        if odd_even:
            g.close()
            os.remove("Blankpage.pdf")

        timestamp=datetime.datetime.now().strftime("%d%m%Y%H%M%S")

        newfile=os.path.join(os.path.dirname(filenames[0]),"Combined_Pdf_file_"+timestamp+".pdf")
        print(newfile)
        merged.write(newfile)
        merged.close()

        return {
            'status': 'Success',
            'message': 'PDF has been Combined Successfully',  
            'output': newfile
        }
    
    except Exception as e:
        error_message=f"Error Occured as {e} "
        return{
            'status': 'Failure',
            'message': error_message
            }

@log_decorator
def encrypt_pdf(filepath, password):
    
    try:
        # Read the pdf file and create a writer object
        with open(filepath, 'rb') as pdf_file:
            pdf_reader = PdfReader(pdf_file)            
            pdf_writer = PdfWriter()
            for page_num in range(len(pdf_reader.pages)):
                # pdf_writer.addPage(pdf_reader.getPage(page_num))
                pdf_writer.add_page(pdf_reader.pages[page_num])

            # Encrypt with the provided password
            pdf_writer.encrypt(password)

            # Write the output file
            folder = os.path.dirname(filepath)
            filename, ext = os.path.splitext(os.path.basename(filepath))
            output_path = os.path.join(folder, f"EffCorp_{filename}_encrypted{ext}")

            with open(output_path, 'wb') as output_file:
                pdf_writer.write(output_file)

            # print(f"The file {os.path.basename(filepath)} has been encrypted and stored in the same folder.")
            # return output_file , filename
        return {
            'status': 'Success',
            'message': 'PDF has been Encrypted Successfully with provided password',  
            'output': output_path
        }

    except Exception as e:
        error_message=f"Error Occured as {e} "
        return{
            'status': 'Failure',
            'message': error_message
            }

@log_decorator
def encrypt_pdf_bulk(filepaths,password):
    output_list = []
    mapping = {}
    success_count = 0  # Counter for successful conversions
    total_files = len(filepaths)  # Total number of files

    for filepath in filepaths:
        result = encrypt_pdf(filepath,password)
        status = result.get('status')
        output = result.get('output')
        
        if status == 'Success' and output:
            success_count += 1  # Increment success count
            output_list.append(output)                
        
        mapping[filepath] = {
            'status': status,
            'message': result.get('message'),
            'output': output if status == 'Success' else None
        }        

    # Calculate the success rate
    success_rate = success_count / total_files

    # Determine the final status based on the success count and rate
    final_status = 'Success' if success_count >= 2 or success_rate >= 0.5 else 'Failure'

    return {
        'status': final_status,
        'message': 'All PDF Files have been Encrypted.' if final_status == 'Success' else 'encrypt_pdf processing encountered too many errors.',
        'output': output_list if final_status == 'Success' else [],
        'mapping': mapping
    }


@log_decorator
def decrypt_pdf(filepath, password):

    try:
        folder = os.path.dirname(filepath)
        filename, ext = os.path.splitext(os.path.basename(filepath))

        output_path = os.path.join(folder, f"EffCorp_{filename}_decrypted{ext}")

        with open(filepath, "rb") as input_file, open(output_path, "wb") as output_file:
            reader = PdfReader(input_file)
            reader.decrypt(password)

            writer = PdfWriter()

            for page_num in range(len(reader.pages)):
                page = reader.pages[page_num]
                writer.add_page(page)

            writer.write(output_file)

        return {
            'status': 'Success',
            'message': 'PDF has been Decrypted Successfully with provided password',  
            'output': output_path
        }

    except Exception as e:
        error_message=f"Error Occured as {e} "
        return{
            'status': 'Failure',
            'message': error_message
            }

@log_decorator
def decrypt_pdf_bulk(filepaths,password):

    output_list = []
    mapping = {}
    success_count = 0  # Counter for successful conversions
    total_files = len(filepaths)  # Total number of files

    for filepath in filepaths:
        result = decrypt_pdf(filepath,password)
        status = result.get('status')
        output = result.get('output')
        
        if status == 'Success' and output:
            success_count += 1  # Increment success count
            output_list.append(output)                
        
        mapping[filepath] = {
            'status': status,
            'message': result.get('message'),
            'output': output if status == 'Success' else None
        }        

    # Calculate the success rate
    success_rate = success_count / total_files

    # Determine the final status based on the success count and rate
    final_status = 'Success' if success_count >= 2 or success_rate >= 0.5 else 'Failure'

    return {
        'status': final_status,
        'message': 'All PDF Files have been Decrypted.' if final_status == 'Success' else 'decrypt_pdf processing encountered too many errors.',
        'output': output_list if final_status == 'Success' else [],
        'mapping': mapping
    }



@log_decorator
def split_pdf_custom_range(filepaths, ranges_input):
    output_list = []
    mapping = []
    split_set = []

    # Process the ranges input
    for range_str in ranges_input.split(','):
        range_str = range_str.strip()  # Trim whitespace
        try:
            start, end = map(int, range_str.split('-'))
            if start < 1 or end < 1 or start > end:
                return {
                    'status': 'Failure',
                    'message': f"Invalid range: '{range_str}'. Ensure start is <= end and both are positive integers.",
                    'output': [],
                    'mapping': []
                }
            split_set.append([start, end])
        except ValueError:
            return {
                'status': 'Failure',
                'message': f"Invalid format: '{range_str}'. Please use the format 'start-end' (e.g., 1-3).",
                'output': [],
                'mapping': []
            }
    
    # Split PDFs based on the validated ranges
    for filepath in filepaths:
        output = []
        with open(filepath, 'rb') as f:
            pdf = PdfReader(f)
            total_pages = len(pdf.pages)

            for page_range in split_set:
                start_page = page_range[0] - 1  # Adjust for 0-based index
                end_page = page_range[1] - 1  # Adjust for 0-based index

                # Check if the range exceeds the total number of pages
                if start_page >= total_pages or end_page >= total_pages:
                    return {
                        'status': 'Failure',
                        'message': f"Page range {page_range[0]}-{page_range[1]} exceeds the total number of pages ({total_pages}) in the PDF.",
                        'output': [],
                        'mapping': []
                    }

                writer = PdfWriter()
                for page_num in range(start_page, end_page + 1):
                    writer.add_page(pdf.pages[page_num])

                # Create a new file for the current range
                filename = os.path.splitext(os.path.basename(filepath))[0]
                newfile = os.path.join(os.path.dirname(filepath), f"{filename}_Range_{page_range[0]}-{page_range[1]}.pdf")

                with open(newfile, "wb") as out_file:
                    writer.write(out_file)

                output.append(newfile)  # Append the new file path to the list

        mapping.append({
            'filepath': filepath,
            'status': 'Success',
            'output': output
        })
        output_list.extend(output)

    return {
        'status': 'Success',
        'message': 'Custom range splitting completed successfully.',
        'output': output_list,
        'mapping': mapping
    }



@log_decorator
def split_pdf_by_number(filepaths, num_pdfs):
     #this will split in number of pdf file required


    # Validate num_pdfs input
    if not isinstance(num_pdfs, int) or num_pdfs < 1:
        return {
            'status': 'Failure',
            'message': f"Invalid number of PDFs: '{num_pdfs}'. Please provide a positive integer.",
            'output': [],
            'mapping': []
        }

    output_list = []
    mapping = {}

    for filepath in filepaths:
        output = []

        # Check if the file exists
        if not os.path.isfile(filepath):
            mapping[filepath] = {
                'status': 'Failure',
                'message': f"File not found: {filepath}"
            }
            continue

        try:
            with open(filepath, 'rb') as f:
                pdf = PdfReader(f)
                total_pages = len(pdf.pages)

                # Check if num_pdfs exceeds total pages
                if num_pdfs > total_pages:
                    return {
                        'status': 'Failure',
                        'message': f"Cannot split into {num_pdfs} PDFs. The file has only {total_pages} pages.",
                        'output': [],
                        'mapping': []
                    }

                pages_per_pdf = total_pages // num_pdfs
                extra_pages = total_pages % num_pdfs
                
                start_page = 0
                for i in range(num_pdfs):
                    writer = PdfWriter()
                    end_page = start_page + pages_per_pdf + (1 if i < extra_pages else 0)
                    
                    for page_num in range(start_page, end_page):
                        writer.add_page(pdf.pages[page_num])
                    
                    # Create a new file for the current split
                    filename = os.path.splitext(os.path.basename(filepath))[0]
                    newfile = os.path.join(
                        os.path.dirname(filepath),
                        f"{filename}_Part_{i + 1}_Pages_{start_page + 1}_to_{end_page}.pdf"
                    )
                    
                    with open(newfile, "wb") as output_file:
                        writer.write(output_file)

                    output.append(newfile)
                    start_page = end_page

            mapping[filepath] = {
                'status': 'Success',
                'output': output
            }
            output_list.extend(output)

        except Exception as e:
            mapping[filepath] = {
                'status': 'Failure',
                'message': f"Error processing file {filepath}: {str(e)}"
            }

    return {
        'status': 'Success',
        'message': 'Splitting by number completed successfully.',
        'output': output_list,
        'mapping': mapping
    }



@log_decorator
def split_pdf_by_pages(filepaths, pages_per_pdf):
    #this will split as per the pages required in each pdf files
    
    # Validate pages_per_pdf input
    if not isinstance(pages_per_pdf, int) or pages_per_pdf < 1:
        return {
            'status': 'Failure',
            'message': f"Invalid pages per PDF: '{pages_per_pdf}'. Please provide a positive integer.",
            'output': [],
            'mapping': []
        }

    output_list = []
    mapping = {}

    for filepath in filepaths:
        output = []

        # Check if the file exists
        if not os.path.isfile(filepath):
            mapping[filepath] = {
                'status': 'Failure',
                'message': f"File not found: {filepath}"
            }
            continue

        try:
            with open(filepath, 'rb') as f:
                pdf = PdfReader(f)
                total_pages = len(pdf.pages)

                # Check if pages_per_pdf exceeds total pages
                if pages_per_pdf > total_pages:
                    return {
                        'status': 'Failure',
                        'message': f"Cannot create PDFs with {pages_per_pdf} pages. The file has only {total_pages} pages.",
                        'output': [],
                        'mapping': []
                    }

                for start_page in range(0, total_pages, pages_per_pdf):
                    writer = PdfWriter()
                    end_page = min(start_page + pages_per_pdf, total_pages)

                    for page_num in range(start_page, end_page):
                        writer.add_page(pdf.pages[page_num])

                    # Create a new file for the current split
                    filename = os.path.splitext(os.path.basename(filepath))[0]
                    newfile = os.path.join(
                        os.path.dirname(filepath),
                        f"{filename}_Pages_{start_page + 1}_to_{end_page}.pdf"
                    )

                    with open(newfile, "wb") as output_file:
                        writer.write(output_file)

                    output.append(newfile)

            mapping[filepath] = {
                'status': 'Success',
                'output': output
            }
            output_list.extend(output)

        except Exception as e:
            mapping[filepath] = {
                'status': 'Failure',
                'message': f"Error processing file {filepath}: {str(e)}"
            }

    return {
        'status': 'Success',
        'message': 'Splitting by pages completed successfully.',
        'output': output_list,
        'mapping': mapping
    }



def word_to_pdf(docx_filepath):
    try:
        # Check if the input is a list and handle accordingly
        if isinstance(docx_filepath, list):
            if len(docx_filepath) == 1:
                docx_filepath = docx_filepath[0]
            else:
                raise ValueError("Multiple file paths provided for single file conversion.")
        
        
        # Define output PDF file path
        folder = os.path.dirname(docx_filepath)
        filename = os.path.basename(docx_filepath)
        name, _ = os.path.splitext(filename)
        pdf_filepath = os.path.join(folder, f"{name}.pdf")
        
        # Debugging: print the file path being used
        print(f"Attempting to convert: {docx_filepath}")

        # Determine the correct command based on the operating system
        if platform.system() == 'Windows':
            # Windows path
            command = [r'C:\Program Files\LibreOffice\program\soffice.exe', '--headless', '--convert-to', 'pdf', '--outdir', folder, docx_filepath]
        else:
            # Linux command
            command = ['libreoffice', '--headless', '--convert-to', 'pdf', '--outdir', folder, docx_filepath]

        # Convert DOCX to PDF using LibreOffice's command-line interface
        print(f"Converting {docx_filepath} to PDF at {pdf_filepath}")
        subprocess.run(command, check=True)

        return {
            'status': 'Success',
            'message': f'DOCX file {filename} has been successfully converted to PDF file {os.path.basename(pdf_filepath)}.',
            'output': pdf_filepath
        }

    except subprocess.CalledProcessError as e:
        print(f"Error occurred while converting {os.path.basename(docx_filepath)}: {e}")
        return {
            'status': 'Failure',
            'message': str(e)
        }
    except Exception as e:
        print(f"Error occurred while converting {os.path.basename(docx_filepath)}: {e}")
        return {
            'status': 'Failure',
            'message': f'Error occurred while converting {os.path.basename(docx_filepath)}: {e}'
        }



# Function to convert multiple Word files to PDF in bulk
def word_to_pdf_bulk(filepaths):
    output_list = []
    mapping = {}
    success_count = 0
    total_files = len(filepaths)

    for filepath in filepaths:
        result = word_to_pdf(filepath)
        status = result.get('status')
        output = result.get('output')
        
        if status == 'Success' and output:
            success_count += 1
            output_list.append(output)
        
        mapping[filepath] = {
            'status': status,
            'message': result.get('message'),
            'output': output if status == 'Success' else None
        }
        print(f"Result for {filepath}: {result['message']}")

    success_rate = success_count / total_files if total_files > 0 else 0

    final_status = 'Success' if success_count >= 2 or success_rate >= 0.5 else 'Failure'

    return {
        'status': final_status,
        'message': 'All DOCX Files have been Converted to PDF.' if final_status == 'Success' else 'word_to_pdf processing encountered too many errors.',
        'output': output_list if final_status == 'Success' else [],
        'mapping': mapping
    }



