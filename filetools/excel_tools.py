import csv
import os
import datetime
import pandas as pd
from shutil import copyfile
from openpyxl.utils.exceptions import IllegalCharacterError
import re
import logging
import functools

# emoji and DocxTemplate imported lazily inside the functions that need them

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
def read_csv_with_encodings(file_path):
    encodings = [None, 'utf-8', 'iso-8859-1']
    for encoding in encodings:
        try:
            with open(file_path, 'r', encoding=encoding) as csv_file:
                csv_data = list(csv.reader(csv_file))
                return csv_data, encoding
        except Exception as e:
            continue
    raise ValueError(f"Unable to read file {file_path} with the specified encodings.")


@log_decorator
def combine_csv_files_old(file_paths):
    try:
        folder = os.path.dirname(file_paths[0])
        timestamp = datetime.datetime.now().strftime("%d%m%Y%H%M%S")
        new_file_name = f"EffCorp_Combined_{timestamp}.csv"
        output_file_path = os.path.join(folder, new_file_name)
        
        combined_data = []
        detected_encoding = None
        encoding_found = False

        for file_path in file_paths:
            csv_data, encoding = read_csv_with_encodings(file_path)
            if not encoding_found:
                detected_encoding = encoding
                encoding_found = True
            combined_data.extend(csv_data)

        if not encoding_found:
            error_message="No suitable encoding found for any of the files."
            return {
                'status': 'Failure',
                'message': error_message
            }

        with open(output_file_path, 'w', newline='', encoding=detected_encoding) as combined_file:
            writer = csv.writer(combined_file)
            writer.writerows(combined_data)

        return {
            'status': 'Success',
            'message': 'All CSV Files have been converted to a single CSV File',
            'output': output_file_path
        }

    except Exception as e:
        error_message = f"Error occurred: {e}"
        return {
            'status': 'Failure',
            'message': error_message
        }

@log_decorator
def combine_csv_files(file_paths):
    try:
        folder=os.path.dirname(file_paths[0])
        timestamp=datetime.datetime.now().strftime("%d%m%Y%H%M%S")
        new_file_name=f"EffCorp_Combined_{timestamp}.csv"
        output_file_path=os.path.join(folder,new_file_name)
        
        combined_data = []
        for file_path in file_paths:
            with open(file_path, 'r') as csv_file:
                csv_data = csv.reader(csv_file)
                combined_data.extend(csv_data)

        with open(output_file_path, 'w', newline='') as combined_file:
            writer = csv.writer(combined_file)
            writer.writerows(combined_data)

        return{
            'status': 'Success',
            'message': 'All CSV Files have been converted to a single CSV File',
            'output': output_file_path
            }

    except Exception as e:
        error_message=f"Error ed as {e} "
        return{
            'status': 'Failure',
            'message': error_message
            }


@log_decorator
def combine_excel(file_list, mode="file", sheet=0):

    try:
        timestamp=datetime.datetime.now().strftime("%d%m%Y%H%M%S")
        if mode == "file":
            try:
                    
                df = pd.concat((pd.read_excel(f, sheet_name=sheet).assign(File_Name=os.path.basename(f)) for f in file_list),
                                ignore_index=True, sort=False)
                dir_name = os.path.dirname(file_list[0])
                newfile = os.path.join(dir_name, "EffCorp_All_ExcelFiles_Combined_"+timestamp+".xlsx")
                df.to_excel(newfile, sheet_name="Combined", index=False)
                return {
                    'status': 'Success',
                    'message': 'Multiple Excel Files Combined Succesfully',                    
                    "output": newfile
                }

            except Exception as e:
                error_message=f"Error Occured as {e} "
                return{
                    'status': 'Failure',
                    'message': error_message
                    }

        elif mode == "sheets":
            try:
                if not os.path.isfile(file_list):
                    return {
                        'status': 'Failure',
                        'message':"Specified path is not a valid file path."
                        }
                pth = os.path.dirname(file_list)
                xl = pd.ExcelFile(file_list)

                if len(xl.sheet_names)>=2:
                        
                    df = pd.concat((pd.read_excel(file_list, sheet_name=s).assign(Sheet_Name=s) for s in xl.sheet_names),
                                    ignore_index=True, sort=False)
                    df["File_Name"]=file_list
                    newfile = os.path.join(pth, f"EffCorp_All_Sheets_Combined_{timestamp}.xlsx") 
                    df.to_excel(newfile, sheet_name="Combined", index=False)

                    return {
                        'status': 'Success',
                        'message': 'Multiple Excel Files Combined Succesfully',                     
                        "output": newfile
                    }

                else:
                    return {
                        'status': 'Failure',
                        'message': 'Please Ensure that Excel File has at least Two or More Sheets '
                    }

            except Exception as e:
                error_message=f"Error Occured as {e} "
                return{
                    'status': 'Failure',
                    'message': error_message
                    }

    except Exception as e:
        error_message=f"Error Occured as {e} "
        return{
            'status': 'Failure',
            'message': error_message
            }

@log_decorator
def combine_excel_sheets_bulk(filepaths, sheet=0):

    output_list = []
    mapping = {}
    success_count = 0  # Counter for successful conversions
    total_files = len(filepaths)  # Total number of files

    for filepath in filepaths:
        result = combine_excel(filepath,mode="sheets",sheet=sheet)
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
        'message': 'All Excel Sheets files have been Merged Individually .' if final_status == 'Success' else 'Combine Excel encountered too many errors.',
        'output': output_list if final_status == 'Success' else [],
        'mapping': mapping
    }

@log_decorator
def split_excel(filepath, cols, sheet=0, mode="file"):
    try:
        df = pd.read_excel(filepath, sheet_name=sheet)

        if cols=="":
            return {
                'status': 'Failure',
                'message': "Please provide an approiate column name"
            }


        # Normalize column names to lower case to avoid case sensitivity issues
        # df.columns = df.columns.str.lower()
        # cols = cols.lower()

        # Check if the column exists in the dataframe
        if cols not in df.columns:
            return {
                'status': 'Failure',
                'message': f"The specified column '{cols}' does not exist in the file. Check Upper Lower Case"
            }
        
        # Create a list of unique values in the column, handling special characters
        try:
            cols_list = list(set(df[cols].dropna().values))
        except Exception as e:
            return {
                'status': 'Failure',
                'message': f"Error while processing the column '{cols}': {e}"
            }
        
        # Check for issues with column values
        if any(len(str(col)) > 31 for col in cols_list):
            raise ValueError("One or more column values are too long for sheet/file names (Excel limit is 31 characters).")
        
        if any('/' in str(col) or '\\' in str(col) or '?' in str(col) or '*' in str(col) or '[' in str(col) or ']' in str(col) for col in cols_list):
            raise ValueError("One or more column values contain invalid characters for sheet/file names.")


        if mode == "file":
            try:
                output_list = []
                # Split data into separate excel files based on column values
                for i in cols_list:
                    # Handle any illegal characters in file names
                    safe_name = "".join([c if c.isalnum() or c in (' ', '_') else '_' for c in str(i)])
                    new_file = os.path.join(os.path.dirname(filepath), f"{safe_name}.xlsx")
                    output_list.append(new_file)
                    # Write data to the new file
                    df[df[cols] == i].to_excel(new_file, sheet_name=safe_name[0:25:1], index=False)

                return {
                    'status': 'Success',
                    'message': 'Single Excel Files Split Into Multiple Files Successfully',
                    'output': output_list
                }

            except Exception as e:
                error_message = f"Error Occurred as {e}"
                return {
                    'status': 'Failure',
                    'message': error_message
                }

        elif mode == "sheets":
            try:
                # Split data into separate sheets in a new excel file based on column values
                extension = os.path.splitext(filepath)[1]
                filename = os.path.basename(os.path.splitext(filepath)[0])
                new_file = os.path.join(os.path.dirname(filepath), f"EffCorp_{filename}_Sheet_Split{extension}")

                # Copy original file to new file
                copyfile(filepath, new_file)

                # Write each unique column value to a separate sheet in the new file
                writer = pd.ExcelWriter(new_file, engine='openpyxl')
                for myname in cols_list:
                    safe_name = "".join([c if c.isalnum() or c in (' ', '_') else '_' for c in str(myname)])
                    mydf = df.loc[df[cols] == myname]
                    try:
                        mydf.to_excel(writer, sheet_name=safe_name[0:25:1], index=False)
                    except IllegalCharacterError:
                        raise ValueError(f"Sheet name '{safe_name}' contains illegal characters.")

                writer.close()

                return {
                    'status': 'Success',
                    'message': 'Single Excel Files Split Into Multiple Sheets Successfully',
                    'output': new_file
                }

            except Exception as e:
                error_message = f"Error Occurred as {e}"
                return {
                    'status': 'Failure',
                    'message': error_message
                }

    except ValueError as ve:
        return {
            'status': 'Failure',
            'message': str(ve)
        }

    except Exception as e:
        error_message = f"Error Occurred as {e}"
        return {
            'status': 'Failure',
            'message': error_message
        }

    
@log_decorator
def csv_to_xlsx(csv_filepath):
    try:
        # Generate output file path
        folder = os.path.dirname(csv_filepath)
        filename = os.path.basename(csv_filepath)
        name, ext = os.path.splitext(filename)
        output_filename = f"EffCorp_{name}.xlsx"
        xlsx_filepath = os.path.join(folder, output_filename)
        
        # Read the CSV file
        df = pd.read_csv(csv_filepath)
        
        # Write to Excel file
        df.to_excel(xlsx_filepath, index=False)
        
        return {
            'status': 'Success',
            'message': f'CSV file {csv_filepath} has been successfully converted to XLSX file {xlsx_filepath}.',
            'output': xlsx_filepath
        }
    except Exception as e:
        error_message = f"Error occurred: {e}"
        return {
            'status': 'Failure',
            'message': error_message
        }
    
@log_decorator
def xlsx_to_csv(xlsx_filepath):
    try:
        # Generate output file path
        folder = os.path.dirname(xlsx_filepath)
        filename = os.path.basename(xlsx_filepath)
        name, ext = os.path.splitext(filename)
        output_filename = f"EffCorp_{name}.csv"
        csv_filepath = os.path.join(folder, output_filename)
        
        # Read the Excel file
        df = pd.read_excel(xlsx_filepath)
        
        # Write to CSV file
        df.to_csv(csv_filepath, index=False)
        
        return {
            'status': 'Success',
            'message': f'XLSX file {xlsx_filepath} has been successfully converted to CSV file {csv_filepath}.',
            'output': csv_filepath
        }
    except Exception as e:
        error_message = f"Error occurred: {e}"
        return {
            'status': 'Failure',
            'message': error_message
        }

@log_decorator
def csv_to_xlsx_bulk(filepaths):

    output_list = []
    mapping = {}
    success_count = 0  # Counter for successful conversions
    total_files = len(filepaths)  # Total number of files

    for filepath in filepaths:
        result = csv_to_xlsx(filepath)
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
        'message': 'All CSV Files have been Converted to Xlsx.' if final_status == 'Success' else 'csv_to_xlsx processing encountered too many errors.',
        'output': output_list if final_status == 'Success' else [],
        'mapping': mapping
    }

@log_decorator
def xlsx_to_csv_bulk(filepaths):

    output_list = []
    mapping = {}
    success_count = 0  # Counter for successful conversions
    total_files = len(filepaths)  # Total number of files

    for filepath in filepaths:
        result = xlsx_to_csv(filepath)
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
        'message': 'All XLSX Files have been Converted to CSV.' if final_status == 'Success' else 'xlsx_to_csv processing encountered too many errors.',
        'output': output_list if final_status == 'Success' else [],
        'mapping': mapping
    }


@log_decorator
def detect_emoji_in_file(file_path):
    """
    Detects if there are any emojis in the specified text file.
    Raises an error if emojis are found.
    """
    try:
        import emoji as _emoji_mod
        file_name = os.path.basename(file_path)
        with open(file_path, 'r', encoding='utf-8') as file:
            content = file.read()

            # Check for emojis in the content
            if any(_emoji_mod.is_emoji(char) for char in content):
                raise ValueError(f"Message from Server: Error detected in file {file_name}. Emojis are present, and as a result, processing has been terminated. Please remove emojis and try again.")
                
            print(f"No emojis detected in {file_name}. File is clean.")
            
    except FileNotFoundError:
        raise FileNotFoundError(f"File not found: {file_name}")
    except ValueError as e:
        raise ValueError(e)
    except Exception as e:
        raise Exception(f"An error occurred: {e}")

@log_decorator
def combine_text_files(filepaths):
    combined_text = ""
    for filepath in filepaths:
        try:
            with open(filepath, 'r', encoding='utf-8') as file:
                file_content = file.read()
                combined_text += file_content + "\n"  # Add a newline between file contents
        except Exception as e:
            return {
                'status': 'Failure',
                'message': f'Error reading file {filepath}: {e}',
                'output': None
            }

    return combined_text

@log_decorator
def combine_text_files_bulk(filepaths):
    if not filepaths:
        return {
            'status': 'Failure',
            'message': 'No files provided.',
            'output': [],
            'mapping': {}
        }

    # Check all files for emojis
    for filepath in filepaths:
        try:
            detect_emoji_in_file(filepath)
        except ValueError as e:
            return {
                'status': 'Failure',
                'message': str(e),
                'output': [],
                'mapping': {}
            }
        except Exception as e:
            return {
                'status': 'Failure',
                'message': str(e),
                'output': [],
                'mapping': {}
            }

    # Define output folder and file path
    folder = os.path.dirname(filepaths[0])
    output_filepath = os.path.join(folder, "combined_output.txt")

    # Process and combine text from valid files
    combined_text = combine_text_files(filepaths)

    if isinstance(combined_text, dict) and combined_text.get('status') == 'Failure':
        return combined_text  # Early return if any failure occurred

    # Try to save the combined text to a new file
    try:
        with open(output_filepath, 'w', encoding='utf-8') as output_file:
            output_file.write(combined_text)
        return {
            'status': 'Success',
            'message': 'Text files have been successfully combined.',
            'output': [output_filepath],
            'mapping': {}
        }
    except Exception as e:
        return {
            'status': 'Failure',
            'message': f'Error while writing combined output file: {e}',
            'output': [],
            'mapping': {}
        }



@log_decorator
def convert_xls_to_xlsx(xls_filepath):
    try:
        folder = os.path.dirname(xls_filepath)
        filename = os.path.basename(xls_filepath)
        name = os.path.splitext(filename)
        output_filename = f"{name}.xlsx"
        xlsx_filepath = os.path.join(folder, output_filename)
        #print(f"convarting {xls_filepath} to {xlsx_filepath}")
        xls_workbook = pd.ExcelFile(xls_filepath)

        with pd.ExcelWriter(xlsx_filepath, engine='openpyxl', mode='w') as xlsx_writer:
            for sheet_name in xls_workbook.sheet_names:
                print(f"Processing sheet: {sheet_name}")
                df = xls_workbook.parse(sheet_name)
                df.to_excel(xlsx_writer, sheet_name=sheet_name, index=False)

        return {
            'status': 'Success',
            'message': f'XLS file {xls_filepath} has been successfully converted to XLSX file {xlsx_filepath}.',
            'output': xlsx_filepath
        }
    except Exception as e:
        return {
            'status': 'Failure',
            'message': f'Error occurred while converting {xls_filepath}: {e}'
        }


@log_decorator
def convert_xls_to_xlsx_bulk(filepaths):
    output_list = []
    mapping = {}
    success_count = 0
    total_files = len(filepaths)

    for filepath in filepaths:
        result = convert_xls_to_xlsx(filepath)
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
        'message': 'All XLS Files have been Converted to XLSX.' if final_status == 'Success' else 'convert_xls_to_xlsx processing encountered too many errors.',
        'output': output_list if final_status == 'Success' else [],
        'mapping': mapping
    }






@log_decorator
def bulk_mail_merge(uploaded_files):
    output_list = []
    mapping = {}
    success_count = 0
    total_rows = 0

    try:
        excel_file = uploaded_files[0]
        word_file = uploaded_files[1]
        
        print(f"New Print {excel_file}")
        print(f"New Print {word_file}")

        # Validate file types
        if not excel_file.endswith('.xlsx'):
            raise ValueError('The first file must be an Excel file (.xlsx).')
        if not word_file.endswith('.docx'):
            raise ValueError('The second file must be a Word template (.docx).')

        
        try:
            df = pd.read_excel(excel_file, engine='openpyxl')
        except Exception as e:
            raise ValueError(f"Failed to load Excel file: {e}")

        total_rows = len(df)

        # Process each row for mail merge
        for index, row in df.iterrows():
            try:
                from docxtpl import DocxTemplate
                context = {column: str(row[column]) for column in df.columns}

                # Load the Word template and render with context
                doc = DocxTemplate(word_file)
                doc.render(context)

                # Define output file path within PROD_DOWNLOAD_ROOT and save the document
                output_filename = f"merged_document_{index + 1}.docx"
                output_dirname=os.path.dirname(excel_file)
                output_filepath = os.path.join(output_dirname, output_filename)
                doc.save(output_filepath)

                # Update success count and mapping
                success_count += 1
                output_list.append(output_filepath)
                mapping[index + 1] = {
                    'status': 'Success',
                    'message': f'Document created for row {index + 1}.',
                    'output': output_filepath
                }
            except Exception as e:
                error_message = f"Failed to process row {index + 1}: {e}"
                mapping[index + 1] = {
                    'status': 'Failure',
                    'message': error_message,
                    'output': None
                }

        # Calculate the success rate
        success_rate = success_count / total_rows if total_rows > 0 else 0

        # Determine the final status based on the success count and rate
        final_status = 'Success' if success_count >= 2 or success_rate >= 0.5 else 'Failure'

        return {
            'status': final_status,
            'message': 'Mail merge completed successfully.' if final_status == 'Success' else 'Mail merge encountered too many errors.',
            'output': output_list if final_status == 'Success' else [],
            'mapping': mapping
        }

    except Exception as e:
        error_message = f"Error occurred: {e}"
        return {
            'status': 'Failure',
            'message': error_message,
            'output': [],
            'mapping': {}
            }