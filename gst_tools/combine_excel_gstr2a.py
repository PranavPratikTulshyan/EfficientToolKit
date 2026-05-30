import os
import glob
import pandas as pd
import numpy as np
import datetime

from gst_tools.constants import R2A_B2B_COL_MAPPING, R2A_B2BA_COL_MAPPING, R2A_CDNR_COL_MAPPING, R2A_CDNRA_COL_MAPPING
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
def read_excel_sheet(excel_file, sheet_index, skip_rows):
    df = pd.read_excel(excel_file, sheet_name=sheet_index, skiprows=skip_rows)
    df.dropna(how="all",inplace=True)
    df['File_name'] = os.path.basename(excel_file)
    return df

@log_decorator
def get_pan_number(x):
    if isinstance(x, str):
        return x[2:12:1]
    else:
        return ''

@log_decorator
def clean_add_cols_df(df2, tran_type="B2B"):

    df3=df2.copy()
    filt = df3['Final_Invoice_CNDN_No'].str.contains('Total', na=False)
    df3 = df3.loc[~filt]

    df3.loc[:, 'Inv_CN_DN_Date_Text'] = df3['Final_Invoice_CNDN_Date'].str.replace("-", ".")
    df3.loc[:, 'Total_Tax'] = df3['IGST_Amount'] + df3['CGST_Amount'] + df3['SGST_Amount']
    df3.loc[:, 'Unique_ID'] = df3['GSTIN_of_Supplier'] + "/" + df3['Final_Invoice_CNDN_No'] + "/" + df3['Inv_CN_DN_Date_Text']
    df3.loc[:, 'PAN_Number'] = df3["GSTIN_of_Supplier"].apply(get_pan_number)
    df3['GSTR2A_Table'] = tran_type

    df3.replace(np.nan, "", inplace=True, regex=True)

    return df3

@log_decorator
def add_master_cols(df10):

    df10 = df10.replace(np.nan, "", regex=True)

    df10["Ultimate_Unique"] = df10["GSTR2A_Table"] + "/" + df10["Supply_Attract_Reverse_Charge"] + df10[
        "GSTR_1_5_Filing_Status"] + "/" + df10["Unique_ID"]

    
    #this concatanating for B2BA cases, does nt require to use np.where coz we have now recitifed and kept as Final& Jnitial
    
    df10["PAN_3_Way_Key"] = np.where(df10["GSTR2A_Table"] == "B2BA",
                                     df10["PAN_Number"] + "/" + df10["Final_Invoice_CNDN_No"] + "/"
                                     + df10["Inv_CN_DN_Date_Text"],
                                     df10["PAN_Number"] + "/" + df10["Final_Invoice_CNDN_No"]
                                     + "/" + df10["Inv_CN_DN_Date_Text"])

    df10["PAN_2_Way_Key_PAN_InvNo"] = np.where(df10["GSTR2A_Table"] == "B2BA",
                                               df10["PAN_Number"] + "/" + df10["Final_Invoice_CNDN_No"]
                                               , df10["PAN_Number"] + "/" + df10["Final_Invoice_CNDN_No"])

    df10["PAN_2_Way_Key_PAN_InvDt"] = np.where(df10["GSTR2A_Table"] == "B2BA",
                                               df10["PAN_Number"] + "/" + df10["Inv_CN_DN_Date_Text"]
                                               , df10["PAN_Number"] + "/" + df10["Inv_CN_DN_Date_Text"])

    return df10


@log_decorator
def gstr2a_merge(file_list):

    try:
        # Check if both files are in .xlsx format
        for filepath in file_list:
                
            if not (filepath.endswith('.xlsx')):
                return {
                    'status': 'Failure',
                    'message': 'Please provide only .xlsx files for processing.'
                }

        excel_files = file_list
        print(f"The files that will be combined are:\n{excel_files}")

        print("We are combining the B2B sheets of all files...")
        df_b2b = pd.concat([read_excel_sheet(file, 1, [0, 1, 2, 3, 4]) for file in excel_files])
        
        print("We are combining the B2BA sheets of all files...")
        df_b2ba = pd.concat([read_excel_sheet(file, 2, [0, 1, 2, 3, 4, 5]) for file in excel_files])
        
        print("We are combining the CDNR sheets of all files...")
        df_cdnr = pd.concat([read_excel_sheet(file, 3, [0, 1, 2, 3, 4]) for file in excel_files])
        
        print("We are combining the CDNRA sheets of all files...")
        df_cdnra = pd.concat([read_excel_sheet(file, 4, [0, 1, 2, 3, 4, 5]) for file in excel_files])

        print("Renaming the Column Names...")
        df_b2b.rename(columns=R2A_B2B_COL_MAPPING, inplace=True)
        df_b2ba.rename(columns=R2A_B2BA_COL_MAPPING, inplace=True)
        df_cdnr.rename(columns=R2A_CDNR_COL_MAPPING, inplace=True)
        df_cdnra.rename(columns=R2A_CDNRA_COL_MAPPING, inplace=True)

        print("Cleaning the data and adding columns...")
        final_b2b=clean_add_cols_df(df_b2b,tran_type="B2B")
        final_b2ba=clean_add_cols_df(df_b2ba,tran_type="B2BA")
        final_cdnr=clean_add_cols_df(df_cdnr,tran_type="CDNR")
        final_cdnra=clean_add_cols_df(df_cdnra,tran_type="CDNRA")

        all_sheets = [final_b2b, final_b2ba, final_cdnr, final_cdnra]
        
        print("Merging all the sheets created...")
        df_all = pd.concat(all_sheets)
        df_all.reset_index(inplace=True, drop=True)
        
        df_all_added=add_master_cols(df_all)
        
        print("The File is ready to download...")

        timestamp=datetime.datetime.now().strftime("%d%m%Y%H%M%S")

        final_file=os.path.join(os.path.dirname(file_list[0]),"EffCorp_GSTR2A_Combined_"+timestamp+".xlsx")
        print(final_file)
        df_all_added.to_excel(final_file,index=False)

        # return df_all_added
        return {
                'status': 'Success',
                'message': 'The GSTR1 JSON has been successfully converted to Excel File',
                'output': final_file
            }

    except Exception as e:
        error_message=f"Error Occured as {e} "
        return{
            'status': 'Failure',
            'message': error_message
            }

