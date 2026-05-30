import os
import glob
import pandas as pd
import numpy as np
import datetime

from gst_tools.constants import R2B_B2B_COL_MAPPING, R2B_B2BA_COL_MAPPING, R2B_CDNR_COL_MAPPING, R2B_CDNRA_COL_MAPPING, R2B_IMPG_COL_MAPPING, R2B_ISD_COL_MAPPING

import logging
import functools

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
def process_excel_sheets(filepath,sheet_name,drop_cols,rename_col_mapping):
    try:
        df=pd.read_excel(filepath,sheet_name =sheet_name)
        df =df.drop(drop_cols)
        df.rename(rename_col_mapping,axis=1,inplace=True)
        df['GSTR2B_Table']=sheet_name
        df['File_Name']=os.path.basename(filepath)
    except:
        df=pd.DataFrame()
    return df

@log_decorator
def gstr2b_merge(file_list):

    try:
        # Check if both files are in .xlsx format
        for filepath in file_list:
                
            if not (filepath.endswith('.xlsx')):
                return {
                    'status': 'Failure',
                    'message': 'Please provide only .xlsx files for processing.'
                }

        df_b2b=pd.DataFrame()
        df_b2ba=pd.DataFrame()
        df_cdnr=pd.DataFrame()
        df_cdnra=pd.DataFrame()
        df_isd=pd.DataFrame()
        df_impg=pd.DataFrame()

        excel_files = file_list
        print(f"The files that will be combined are:\n{excel_files}")

        print("We are combining the B2B sheets of all files...")
        df_b2b = pd.concat([process_excel_sheets(file, "B2B", [0, 1, 2, 3, 4],R2B_B2B_COL_MAPPING) for file in excel_files])

        
        print("We are combining the B2BA sheets of all files...")
        df_b2ba = pd.concat([process_excel_sheets(file, "B2BA", [0, 1, 2, 3, 4, 5],R2B_B2BA_COL_MAPPING) for file in excel_files])

        print("We are combining the CDNR sheets of all files...")
        df_cdnr = pd.concat([process_excel_sheets(file, "B2B-CDNR", [0, 1, 2, 3, 4],R2B_CDNR_COL_MAPPING) for file in excel_files])

        print("We are combining the CDNRA sheets of all files...")
        df_cdnra = pd.concat([process_excel_sheets(file, "B2B-CDNRA", [0, 1, 2, 3, 4, 5],R2B_CDNRA_COL_MAPPING) for file in excel_files])

        print("We are combining the ISD sheets of all files...")
        df_isd = pd.concat([process_excel_sheets(file, "ISD", [0, 1, 2, 3, 4],R2B_ISD_COL_MAPPING) for file in excel_files])

        print("We are combining the IMPG sheets of all files...")
        df_impg = pd.concat([process_excel_sheets(file, "IMPG", [0, 1, 2, 3, 4],R2B_IMPG_COL_MAPPING) for file in excel_files])
    
        all_sheets = [df_b2b, df_b2ba, df_cdnr, df_cdnra,df_isd,df_impg]
        
        print("Merging all the sheets created...")
        df_all = pd.concat(all_sheets)
        # df_all.reset_index(inplace=True, drop=True)
            
        print("The File is ready to download...")

        # return df_all
        timestamp=datetime.datetime.now().strftime("%d%m%Y%H%M%S")

        final_file=os.path.join(os.path.dirname(file_list[0]),"EffCorp_GSTR2B_Combined_"+timestamp+".xlsx")
        # print(final_file)
        df_all.to_excel(final_file,index=False)

        # return df_all_added
        return {
                'status': 'Success',
                'message': 'The GSTR2B Excel has been successfully Combined',
                'output': final_file
            }

    except Exception as e:
        error_message=f"Error Occured as {e} "
        return{
            'status': 'Failure',
            'message': error_message
            }

