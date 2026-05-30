import pandas as pd
import warnings
import json
from openpyxl import load_workbook
import os
# from utilities.CONSTANTS2 import R1_JSON_COL_MAPPING
import datetime

from gst_tools.constants import R1_JSON_COL_MAPPING, R2B_JSON_COL_MAPPING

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




def flatten_dict(dict_obj):

    warnings.filterwarnings('ignore')

    flat_dict = {}
    for key, value in dict_obj.items():
        if isinstance(value, dict):
            flat_dict.update(flatten_dict(value))
        elif isinstance(value, list):
            if len(value) == 1:
                a = value[0]
                b = flatten_dict(a)
                flat_dict.update(b)
            elif len(value) > 1:
                flat_dict.update(expand_list(value))
        else:
            flat_dict[key] = value

    return flat_dict


def expand_list(list_obj):

    warnings.filterwarnings('ignore')

    conv_dict = {}

    if len(list_obj) == 1:
        a = list_obj[0]
        b = flatten_dict(a)
        conv_dict = b
    else:
        df2 = pd.DataFrame()
        for i in list_obj:
            if isinstance(i, dict):
                flat_dictl = flatten_dict(i)
                try:
                    df1 = pd.DataFrame(flat_dictl)
                except:
                    df1 = pd.DataFrame([flat_dictl])
                df2 = pd.concat([df2, df1], ignore_index=True)

            elif isinstance(i, list):
                a = expand_list(i)
                df2 = pd.concat([df2, pd.DataFrame([a])], ignore_index=True)

            else:
                dict_whole = {i: list_obj[i]}
                df1 = pd.DataFrame([dict_whole])
                df2 = pd.concat([df2, df1], ignore_index=True)

        conv_dict = df2.to_dict(orient="list")

    return conv_dict

def rename_r1_columns(dataframe):
    
    df_copy=dataframe
    df_copy.rename(columns=R1_JSON_COL_MAPPING,inplace=True)
    
    return df_copy

def rename_r2b_columns(dataframe):
    
    df_copy=dataframe
    df_copy.rename(columns=R2B_JSON_COL_MAPPING,inplace=True)
    
    return df_copy

def gstr_table_wise(i,data,filepath,name):
    table_data = data[i]
    dic_table = expand_list(table_data)
    
    try:
        df = pd.DataFrame(dic_table)
    except ValueError:
        df = pd.DataFrame(dic_table, index=[0])


    df["GSTR1-Table"] = name
    df["Json File Name"] = os.path.basename(filepath)
                
    return df

def gstr2b_table_wise(i,data,filepath,return_period,rec_gstin):

    table_data = data[i]
    dic_table = expand_list(table_data)
    
    try:
        df = pd.DataFrame(dic_table)
    except ValueError:
        df = pd.DataFrame(dic_table, index=[0])

    df["GSTR2B-Table"] = i
    df["rtnprd"]=return_period
    df["gstin"]=rec_gstin
    df["Json File Name"]=os.path.basename(filepath)
    
    return df

@log_decorator
def gstr1_to_excel(filepath):

    warnings.filterwarnings('ignore')

    try:
            
        # Check if both files are in .xlsx format
        if not (filepath.endswith('.json')):
            return {
                'status': 'Failure',
                'message': 'Please provide only .json files for processing.'
            }

        print("We are analyzing the sheets available")
        
        folder=os.path.dirname(filepath)
        timestamp=datetime.datetime.now().strftime("%d%m%Y%H%M%S")
    
        file_base_name=os.path.basename(filepath)
        filename_without_extension = os.path.splitext(file_base_name)[0] 

        new_file_name_=f"{filename_without_extension}_{timestamp}.xlsx"

        fullpath1=os.path.join(folder,new_file_name_)
        
        writer = pd.ExcelWriter(fullpath1, engine='xlsxwriter') #, options={'strings_to_formulas': True}
        with open(filepath) as json_file:
            data = json.load(json_file)
        dic_keys = data.keys
        print(dic_keys, "dic_keys---\n\n\n")
        df_b2b=pd.DataFrame()
        df_b2cl=pd.DataFrame()
        df_cdnr=pd.DataFrame()
        df_exp=pd.DataFrame()
        
        df_all_combined=pd.DataFrame()

        for i in dic_keys():
            if i == "data":
                return {
                    'status': 'Failure',
                    'message': 'Please provide GSTR1 Json files for processing. Provided file is of format GSTR2B'
                }                

            if i == "b2b":
                df_b2b=gstr_table_wise(i,data,filepath,name="B2B")
                df_b2b=rename_r1_columns(df_b2b)
                df_b2b.to_excel(writer, sheet_name="B2B", index=False)
                df_all_combined=pd.concat([df_b2b])

            elif i == "b2cl":
                df_b2cl=gstr_table_wise(i,data,filepath,name="B2CL")
                df_b2cl=rename_r1_columns(df_b2cl)
                df_b2cl.to_excel(writer, sheet_name="B2CL", index=False)
                df_all_combined=pd.concat([df_b2cl])

            elif i == "cdnr":
                print("Fetching the CDNR data, Please wait for some time...!!")
                df_cdnr=gstr_table_wise(i,data,filepath,name="CDNR")
                df_cdnr=rename_r1_columns(df_cdnr)
                df_cdnr.to_excel(writer, sheet_name="CDNR", index=False)
                df_all_combined=pd.concat([df_cdnr])


            elif i == "exp":
                df_exp=gstr_table_wise(i,data,filepath,name="EXPORT")
                df_exp=rename_r1_columns(df_exp)
                df_exp.to_excel(writer, sheet_name="EXPORT", index=False)
                df_all_combined=pd.concat([df_exp])
                
            else:
                add_case = data[i]
                
                if isinstance(add_case, list):
                    dic_add_case = expand_list(add_case)

                    try:
                        df_add_case = pd.DataFrame(dic_add_case)
                    except ValueError:
                        df_add_case = pd.DataFrame(dic_add_case, index=[0])

                    df_add_case["GSTR1-Table"] = i
                    df_add_case.to_excel(writer, sheet_name=i, index=False)
                
                elif isinstance(add_case, dict):
                    dic_add_case = flatten_dict(add_case)

                    try:
                        df_add_case = pd.DataFrame(dic_add_case)
                    except ValueError:
                        df_add_case = pd.DataFrame(dic_add_case, index=[0])

                    df_add_case["GSTR1-Table"] = i
                    df_add_case.to_excel(writer, sheet_name=i, index=False)
                else:
                    pass

        print(data.keys())
        
        print("Consolidating All Major Tables in Single Sheet for you..!!")   
        
        df_all_combined=pd.concat([df_b2b,df_b2cl,df_cdnr,df_exp])
        df_all_combined=rename_r1_columns(df_all_combined)

        df_all_combined.to_excel(writer, sheet_name="effcorp_all_combined", index=False)
        # writer.save()
        print("All Data have been extracted Successfully! ")
        writer.close()
        print(f'The Excel Files are Extracted and kept in the below path\n{fullpath1}\n\n ')

        print(writer,"writer---\n\n\n")
        return{
            'status': 'Success',
            'message': 'The GSTR1 JSON has been successfully converted to Excel File',
            'output': fullpath1
            }

    except Exception as e:
        error_message=f"Error Occured as {e} "
        return{
            'status': 'Failure',
            'message': error_message
            }

# Wrapper function
@log_decorator
def gstr1_to_excel_bulk(filepaths):

    output_list = []
    mapping = {}
    success_count = 0  # Counter for successful conversions
    total_files = len(filepaths)  # Total number of files

    for filepath in filepaths:
        result = gstr1_to_excel(filepath)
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
        'message': 'GSTR1 JSON files have been processed.' if final_status == 'Success' else 'GSTR1 JSON processing encountered too many errors.',
        'output': output_list if final_status == 'Success' else [],
        'mapping': mapping
    }
@log_decorator
def gstr2b_to_excel(filepath):

    try:
        warnings.filterwarnings('ignore')

        original_name=os.path.basename(filepath)
        original_filename=original_name.split(".")[0]
        original_file_ext=original_name.split(".")[1]
        folder = os.path.dirname(filepath)
        timestamp=datetime.datetime.now().strftime("%d%m%Y%H%M%S")
        newfile = os.path.join(folder,"EffCorp_Converted_Excel_GSTR2B_"+timestamp+".xlsx")

        print(f"the file {original_name} has been selected... Working on it..!")
        writer = pd.ExcelWriter(newfile, engine='xlsxwriter') #, options={'strings_to_formulas': True}

        #creating empty dataframe to avoid any error
        df_impg=pd.DataFrame()
        df_isd=pd.DataFrame()
        df_cdnr=pd.DataFrame()
        df_cdnra=pd.DataFrame()
        df_b2b=pd.DataFrame()
        df_b2ba=pd.DataFrame()
        df_all_combined=pd.DataFrame()

        with open(filepath) as json_file:
            data = json.load(json_file)
            main_data=data["data"]['docdata']
            return_period=data["data"]["rtnprd"]
            rec_gstin=data["data"]["gstin"]

            for i in main_data.keys():
                if i =="b2b":

                    print(f"Fetching the {i} data, Please wait for some time...!!")
                    df_b2b=gstr2b_table_wise(i,main_data,filepath,return_period,rec_gstin)
                    df_b2b=rename_r2b_columns(df_b2b)   
                    df_b2b.to_excel(writer, sheet_name=str(i+'_data'), index=False)

                elif i=="b2ba":

                    print(f"Fetching the {i} data, Please wait for some time...!!")
                    df_b2ba=gstr2b_table_wise(i,main_data,filepath,return_period,rec_gstin)
                    df_b2ba=rename_r2b_columns(df_b2ba)                
                    df_b2ba.to_excel(writer, sheet_name=str(i+'_data'), index=False)

                elif i=="cdnr":
                    print(f"Fetching the {i} data, Please wait for some time...!!")
                    df_cdnr=gstr2b_table_wise(i,main_data,filepath,return_period,rec_gstin) 
                    df_cdnr=rename_r2b_columns(df_cdnr)               
                    df_cdnr.to_excel(writer, sheet_name=str(i+'_data'), index=False)       
                    

                elif i=="cdnra":
                    print(f"Fetching the {i} data, Please wait for some time...!!")
                    df_cdnra=gstr2b_table_wise(i,main_data,filepath,return_period,rec_gstin)
                    df_cdnra=rename_r2b_columns(df_cdnra)                
                    df_cdnra.to_excel(writer, sheet_name=str(i+'_data'), index=False)
                    
                elif i=="isd":
                    print(f"Fetching the {i} data, Please wait for some time...!!")
                    df_isd=gstr2b_table_wise(i,main_data,filepath,return_period,rec_gstin)
                    df_isd=rename_r2b_columns(df_isd)                
                    df_isd.to_excel(writer, sheet_name=str(i+'_data'), index=False)

                elif i=="impg":
                    print(f"Fetching the {i} data, Please wait for some time...!!")
                    df_impg=gstr2b_table_wise(i,main_data,filepath,return_period,rec_gstin) 
                    df_impg=rename_r2b_columns(df_impg)               
                    df_impg.to_excel(writer, sheet_name=str(i+'_data'), index=False)

            print(f"All Sheets Have been created separately in same Excel File named {newfile}")


        combined_2b=pd.concat([df_b2b,df_b2ba,df_cdnr,df_cdnra,df_isd,df_impg])
        combined_2b=rename_r2b_columns(combined_2b)

        print("Combining all sheets into one single Excel Sheet , Named 'effcorp_all_combined'")

        combined_2b.to_excel(writer,sheet_name="effcorp_all_combined",index=False)

        print(f"Please Wait...Saving the single final file as {newfile}")

        writer.close()

        return{
            'status': 'Success',
            'message': 'The GSTR2B JSON has been successfully converted to Excel File',
            "output": newfile,
            }

    except Exception as e:
        error_message=f"Error Occured as {e} "
        return{
            'status': 'Failure',
            'message': error_message
            }


# Wrapper function
@log_decorator
def gstr2b_to_excel_bulk(filepaths):


    output_list = []
    mapping = {}
    success_count = 0  # Counter for successful conversions
    total_files = len(filepaths)  # Total number of files

    for filepath in filepaths:
        result = gstr2b_to_excel(filepath)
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
        'message': 'GSTR1 JSON files have been processed.' if final_status == 'Success' else 'GSTR1 JSON processing encountered too many errors.',
        'output': output_list if final_status == 'Success' else [],
        'mapping': mapping
    }

# Add this block for independent testing
if __name__ == "__main__":
    gstr1_json_excel = r"D:\My Drive\Eff Corp Courses\Boost Productivity\2_1 Throw Away Your Mouse\ALL GST RELATED FILES\GSTR1_JSON\10AABCA9485F1ZV_052021_R1_20220107.json"
    # tol_limit = 100

    result = gstr1_to_excel(gstr1_json_excel)

    # Print the result for testing purposes
    print(result)
