import pandas as pd
import numpy as np
import os
from openpyxl import load_workbook
import warnings
import re
from difflib import get_close_matches

from gst_tools.constants import *


warnings.filterwarnings('ignore')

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





def getgstcheck(number):

    charlist=[char for char in number.upper()]

    a=1
    cumhash=[]

    if not type(number) is str:
        raise TypeError("Only strings are allowed")
    elif len(str((number)))<14:
        print ("Please ensure that the input is at least 14 digit long")
        pass
    else:
        pass

    for i in charlist[0:14:1]:
        
        if a % 2==0:
            multiplier=2
        else:
            multiplier=1

        if i.isdigit():
            intvalue=int(i)
            prod=intvalue*multiplier
            quotient=prod//36
            remain=prod%36
            hash=quotient+remain
            
        else:
            intvalue=ord(i)-55   
            prod=intvalue*multiplier
            quotient=prod//36
            remain=prod%36
            hash=quotient+remain
            

        a=a+1

        cumhash.append(hash)

    hashsum=(sum(cumhash))

    remain=hashsum%36

    checksum=36-remain

    if checksum<10:
        finalchk=str(checksum)
    
    elif checksum==36:
        finalchk=str(0)
    else:
        finalchk=chr(checksum+55)
    
    return (finalchk)


def gstchecksum(gst_no):

   
    lastchr=str(gst_no[len(gst_no)-1])
   
        
    if getgstcheck(gst_no)==lastchr:
        result="Check Sum MATCH"
    else:
        result="Check Sum MISMATCH"
    
    return (result)


def gstinvcheck(a):
    try:
        length=len(str(a))
    except:
        length=0    

    if length<=16:
        status="Invoice Number Valid"
    else:
        status="Invoice Number Invalid"
        
    return(status)


def extract_pan(gst_no):
    try:
        if not type(gst_no) is str:
            raise TypeError("Only strings are allowed")
        else:
            pass
    except:
        pass
        
    try:
        if len(gst_no)<15:
            raise Exception("Please ensure that the input is 15 digit long")
        else:
            pass
            
    except:
        pass

    try:
        pan_num=gst_no[2:12:1]
    except:
        pan_num=gst_no
    
    return(pan_num)


# Define a function to apply to each row

def compare_diff_remarks_scaled(row, tol_limit):
    if row["Difference_in_Tax"] > tol_limit*100:
        return "Excess in GSTR 2A, Less in ITR"
    elif row["Difference_in_Tax"] < -tol_limit*100:
        return "Excess in ITR, Less in GSTR2A"
    else:
        return "Exact Match within Tolerance"


# Define a function to apply to each row

def compare_diff_remarks(row, tol_limit):
    if row["Difference_in_Tax"] > tol_limit:
        return "Excess in GSTR 2A, Less in ITR"
    elif row["Difference_in_Tax"] < -tol_limit:
        return "Excess in ITR, Less in GSTR2A"
    else:
        return "Exact Match within Tolerance"


def perform_matching(gstr2a_work, itr_work, tax_column, col_to_match, tol_limit):

    gstr2a_pivot = gstr2a_work.pivot_table(values=tax_column, index=[col_to_match], aggfunc=np.sum, fill_value=0)
    itr_pivot    = itr_work.pivot_table(values=tax_column, index=[col_to_match], aggfunc=np.sum, fill_value=0)

    gstr2a_pivot = gstr2a_pivot.rename(columns={tax_column: 'Tax_as_per_GSTR2A'}).reset_index()
    itr_pivot    = itr_pivot.rename(columns={tax_column: 'Tax_as_per_ITR'}).reset_index()

    compared = gstr2a_pivot.merge(itr_pivot, on=col_to_match, how="left")

    compared["Tax_as_per_GSTR2A"] = compared["Tax_as_per_GSTR2A"].fillna(0)
    compared["Tax_as_per_ITR"]    = compared["Tax_as_per_ITR"].fillna(0)

    compared["Difference_in_Tax"] = compared["Tax_as_per_GSTR2A"] - compared["Tax_as_per_ITR"]
    compared["Remarks_Effcorp"]   = compared.apply(compare_diff_remarks, tol_limit=tol_limit, axis=1)

    mask_1 = compared["Remarks_Effcorp"].values == "Exact Match within Tolerance"
    match_list = compared.loc[mask_1, col_to_match].values
    mask_1a = gstr2a_work[col_to_match].isin(match_list)
    mask_1b = itr_work[col_to_match].isin(match_list)
    matched_gstr2a = gstr2a_work[mask_1a]
    matched_itr = itr_work[mask_1b]
    return matched_gstr2a, matched_itr, len(matched_gstr2a), sum(matched_gstr2a[tax_column]), len(matched_itr), sum(matched_itr[tax_column]), gstr2a_work[~mask_1a], itr_work[~mask_1b]


def convert_date(x):
    if isinstance(x, (pd.Timestamp, pd._libs.tslibs.timestamps.Timestamp)):
        return x.strftime("%d.%m.%Y")
    elif isinstance(x, str):
        return x.replace("/", ".").replace("-", ".")
    else:
        return x

@log_decorator
def reco_itr_2a(files_itr,files_con2a,tol_limit=100):

    # If all checks pass, proceed with the function logic
    print(f'The Consolidated GSTR2A file path is {files_con2a}')
    print(f'The ITR file path is {files_itr}')

    tol_limit = int(tol_limit)
    print(f"The tolerance limit is set to {tol_limit}")

    # Check if both files are provided
    if not files_itr or not files_con2a:
        return {
            'status': 'Failure',
            'message': 'Please provide both files. No files can be blank.'
        }

    # Check if both files are in .xlsx format
    if not (files_itr.endswith('.xlsx') and files_con2a.endswith('.xlsx')):
        return {
            'status': 'Failure',
            'message': 'Please provide only .xlsx files for processing.'
        }


    # Check if tolerance limit is within the valid range
    if tol_limit < 0 or tol_limit > 10000:
        return {
            'status': 'Failure',
            'message': 'Please keep the tolerance limit more than zero and less than or equal to 10000 to avoid paisa adjustment issues.'
        }

    pth = os.path.dirname(str(files_con2a))
    fullpath1 = os.path.join(pth , EXPORT_WORKING_NAME)
    writer = pd.ExcelWriter(fullpath1, engine='xlsxwriter', engine_kwargs={'options': {'strings_to_formulas': True}})
    fullpath1a = os.path.join(pth , EXPORT_SUMMARY_NAME)
    writer1 = pd.ExcelWriter(fullpath1a, engine='xlsxwriter', engine_kwargs={'options': {'strings_to_formulas': True}})
    df1 = pd.DataFrame()
    df1.to_excel(writer1, sheet_name=EXPORT_SUMMARY_SHEET, index=False)

    writer1.close()

    fullpath2 = fullpath1a  # this is a very useful command for defining the correct filepath

    wb = load_workbook(fullpath2)
    ws = wb[EXPORT_SUMMARY_SHEET]

    ws["A2"].value = "Categories"
    ws.merge_cells("A2:A30")

    ws["B2"].value = "SUMMARY OF THE RECONCILIATION OF GSTR2A Vs ITR"
    ws.merge_cells("B2:F2")

    ws["B5"].value = "Particulars"
    ws["C5"].value = "GSTR2A_Count"
    ws["D5"].value = "GSTR2A_Tax Amount"
    ws["E5"].value = "ITR_Count"
    ws["F5"].value = "ITR_Tax Amount"

    ws["B7"].value = "Total cases in Original Files"
    ws["B8"].value = "Less: No GST Number in Purchase Register "
    ws["B9"].value = "Less: GSTR-1 Not filed cases"
    ws["B10"].value = "Less: GSTR-1 Filed but RCM cases "
    ws["B11"].value = "Less: No Invoice Number in Purchase Register or NO Tax Amount in GSTR2A"

    ws["B12"].value = "Net cases to be Matched"
    ws["B14"].value = "Category - A1 - GST_INVNO_INVDATE_3_WAY"
    ws["B15"].value = "Category - A2 - GST_INVNO_2_WAY"
    ws["B16"].value = "Category - A3 -  GST_INVDATE_2_WAY"
    ws["B17"].value = "3 Way Matched with PAN - Diff in Amount Beyond Tolerance Limit"

    ws["B18"].value = "Identified Possible Matches - Fuzzy Logic"
    ws["B20"].value = "Category - B1 - PAN_INVNO_INVDATE_3_WAY"
    ws["B21"].value = "Category - B2 - PAN_INVNO_2_WAY"
    ws["B22"].value = "Category - B3 - PAN_INVDATE_2_WAY"

    ws["B24"].value = "Unmatched Cases"
    ws["B25"].value = "Unmatched Cases -PAN/GST not available in GSTR2A"
    ws["B26"].value = "Unmatched Cases with Invalid GSTIN"
    ws["B27"].value = "Unmatched cases with Invalid Invoice Number"

    ws["B28"].value = "Other Unmatched Cases"

    ws["B30"].value = "Check"

    # setting the tolerance limit for matching in Rupees

    ws["F1"].value = f"Tolerance Limit was {tol_limit}"

    gstr2a = pd.read_excel(files_con2a, sheet_name=GSTR2A_SHEET_NAME,dtype={R2_INVOICE_NUMBER:str, R2_INVOICE_DATE_TEXT:str, R2_TOTAL_TAX:float})
    
    gstr2a['Inv_CN_DN_Number_Finall'] = gstr2a[R2_INVOICE_NUMBER].apply(lambda x: x.lower() if isinstance(x, str) else x)
    gstr2a['Inv_CN_DN_Date_Text'] = gstr2a[R2_INVOICE_DATE_TEXT].apply(convert_date)

    gstr2a['GST_INVNO_INVDATE_3_WAY'] = gstr2a[R2_VENDOR_GSTREG_NO] + "/" + gstr2a['Inv_CN_DN_Number_Finall'] + "/" + gstr2a[R2_INVOICE_DATE_TEXT]
    gstr2a['GST_INVNO_2_WAY'] = gstr2a[R2_VENDOR_GSTREG_NO] + "/" + gstr2a['Inv_CN_DN_Number_Finall']
    gstr2a['GST_INVDATE_2_WAY'] = gstr2a[R2_VENDOR_GSTREG_NO] + "/" + gstr2a["Inv_CN_DN_Date_Text"]
    
    gstr2a['PAN_Number'] = gstr2a[R2_VENDOR_GSTREG_NO].apply(extract_pan)
    
    # the PAN number matches will be used as possible matches

    gstr2a['PAN_INVNO_INVDATE_3_WAY'] = gstr2a['PAN_Number'] + "/" + gstr2a['Inv_CN_DN_Number_Finall'] + "/" + \
                                        gstr2a["Inv_CN_DN_Date_Text"]

    gstr2a['PAN_INVNO_2_WAY'] = gstr2a['PAN_Number'] + "/" + gstr2a['Inv_CN_DN_Number_Finall']

    gstr2a['PAN_INVDATE_2_WAY'] = gstr2a['PAN_Number'] + "/" + gstr2a["Inv_CN_DN_Date_Text"]


    itr = pd.read_excel(files_itr, sheet_name=ITR_SHEET_NAME,dtype={PR_INVOICE_NUMBER:str, PR_INVOICE_DATE_TEXT:str,PR_TOTAL_TAX:object})

    itr["Invoice_Numberl"] = itr[PR_INVOICE_NUMBER].apply(lambda x: x.lower() if isinstance(x, str) else x)

    itr["Invoice_Date_Text"] = itr[PR_INVOICE_DATE_TEXT].apply(convert_date)

    itr["GST_INVNO_INVDATE_3_WAY"] = itr[PR_VENDOR_GSTREG_NO] + "/" + itr["Invoice_Numberl"] + "/" + itr[
        "Invoice_Date_Text"]

    itr["GST_INVNO_2_WAY"] = itr[PR_VENDOR_GSTREG_NO] + "/" + itr["Invoice_Numberl"]

    itr["GST_INVDATE_2_WAY"] = itr[PR_VENDOR_GSTREG_NO] + "/" + itr["Invoice_Date_Text"]
   
    itr["PAN_Number"] = itr[PR_VENDOR_GSTREG_NO].apply(extract_pan)

    # the PAN number matches will be used as possible matches

    itr["PAN_INVNO_INVDATE_3_WAY"] = itr["PAN_Number"] + "/" + itr["Invoice_Numberl"] + "/" + itr["Invoice_Date_Text"]

    itr["PAN_INVNO_2_WAY"] = itr["PAN_Number"] + "/" + itr["Invoice_Numberl"]

    itr["PAN_INVDATE_2_WAY"] = itr["PAN_Number"] + "/" + itr["Invoice_Date_Text"]
    
    
    ws["C7"].value = list(gstr2a.shape)[0]
    ws["D7"].value = sum(gstr2a["Total_Tax"])
    ws["E7"].value = list(itr.shape)[0]
    ws["F7"].value = sum(itr["Total_Tax"])


    print(f"data Cleaning Started for GSTR2A...!!")
    #data Cleaning for GSTr2A:

    try:
        gstr2a_not_filed = gstr2a[gstr2a[R2_R1_FILING_STATUS] == "N"].copy()
        gstr2a_not_filed["Final_Effcorp _Remarks"] = "GSTR-1 Status is Not Filed"
    except Exception as e:
        gstr2a_not_filed = pd.DataFrame()


    try:
        gstr2a_rcm=gstr2a[(gstr2a[R2_ATTRACT_RCM] == "Y") & (gstr2a[R2_R1_FILING_STATUS] == "Y")].copy()
        gstr2a_rcm["Final_Effcorp _Remarks"]="GSTR-1 Filed Under RCM- No Matching required"
    except Exception as e:
        gstr2a_rcm=pd.DataFrame()
    
       
    try:
        gstr2a_notax=gstr2a[(gstr2a[R2_TOTAL_TAX] < 1) & (gstr2a[R2_ATTRACT_RCM] != "Y") & (gstr2a[R2_R1_FILING_STATUS] == "Y")].copy()
        gstr2a_notax["Final_Effcorp _Remarks"]="Tax Amount is Zero or less than Re 1"
    except Exception as e:
        gstr2a_notax=pd.DataFrame()

    try:
        gstr2a_work=gstr2a[(gstr2a[R2_TOTAL_TAX] >= 1) & (gstr2a[R2_ATTRACT_RCM] != "Y") & (gstr2a[R2_R1_FILING_STATUS] == "Y")].copy()
           
    except Exception as e:
        
        #in the below blok of code ,w e are using the outer functionaly, which returns a indicator , leftonly, right nly and both , and we will 
        #be using the left only by filtering that out
        
        gstr2a_work_3=pd.merge(gstr_2a,gstr2a_not_filed,how='outer',indicator=True)
        mask_3=gstr2a_work_3['_merge']=='left_only'
        gstr2a_work_3=gstr2a_work_3[mask_3]
       
        
        gstr2a_work_2=pd.merge(gstr_2a_work_3,gstr2a_rcm,how='outer',indicator=True)
        mask_2=gstr2a_work_2['_merge']=='left_only'
        
        gstr2a_work_2=gstr2a_work_2[mask_2]
        
        gstr2a_work_1=pd.merge(gstr_2a_work_2,gstr2a_notax,how='outer',indicator=True)
        mask_1=gstr2a_work_1['_merge']=='left_only'
        
        gstr2a_work_1=gstr2a_work_1[mask_1]

        gstr2a_work=gstr2a_work_1 

    
    ws["C9"].value = len(gstr2a_not_filed[R2_VENDOR_GSTREG_NO])
    ws["D9"].value = sum(gstr2a_not_filed[R2_TOTAL_TAX])
    
    ws["C10"].value = len(gstr2a_rcm[R2_VENDOR_GSTREG_NO])
    ws["D10"].value = sum(gstr2a_rcm[R2_TOTAL_TAX])
    
    ws["C11"].value = len(gstr2a_notax[R2_VENDOR_GSTREG_NO])
    ws["D11"].value = sum(gstr2a_notax[R2_TOTAL_TAX])
    
    ws["C12"].value = len(gstr2a_work[R2_VENDOR_GSTREG_NO])
    ws["D12"].value = sum(gstr2a_work[R2_TOTAL_TAX])

    #data cleaing  for ITR as of now is only Blank GST Reg No and Blank Invoice Number.
    #So, net case to be matched will equal to Total cases

    mask=itr[PR_VENDOR_GSTREG_NO].isnull()

    try:
        itr_nogst=itr[mask]
        itr_nogst["Final_Effcorp _Remarks"]="NO GST Number in Purchase Register"
        
    except:
        itr_nogst=pd.DataFrame()


    itr_gst=itr[~mask]

    mask2=itr_gst["Invoice_Numberl"].isnull()

    try:
        itr_noinvno=itr_gst[mask2]
        itr_noinvno["Final_Effcorp _Remarks"]="No Invoice Number in Purchase Register"
    except:
        itr_noinvno=pd.DataFrame()

    itr_work=itr_gst[~mask2]


    ws["E8"].value = list(itr_nogst.shape)[0]
    ws["F8"].value = sum(itr_nogst[PR_TOTAL_TAX])

    ws["E11"].value = list(itr_noinvno.shape)[0]
    ws["F11"].value = sum(itr_noinvno[PR_TOTAL_TAX])

    ws["E12"].value = list(itr_work.shape)[0]
    ws["F12"].value = sum(itr_work[PR_TOTAL_TAX])


    print(f"Data matching Started for GSTR2A...!!")
    
    # First Cut Matching : Here we will try to do that Matching based on 3 way i.e GST No, Inv No & Inv Date being same in ITR & GSTR2A
    col_to_match="GST_INVNO_INVDATE_3_WAY"
    print(f"Data matching Started for GSTR2A...!!- part A0")
    matched_gstr2a_3way, matched_itr_3way, len_matched_gstr2a_3way, sum_matched_gstr2a_3way, len_matched_itr_3way, sum_matched_itr_3way, bal_gstr2a_1cut, bal_itr_1cut = perform_matching(gstr2a_work, itr_work, R2_TOTAL_TAX,col_to_match=col_to_match,tol_limit=tol_limit)

    print(f"Data matching Started for GSTR2A...!!- part A1")
    matched_gstr2a_3way["Matching Category"] = "3 Way matching GST + Inv No+ Inv Date"
    matched_gstr2a_3way["Final_Effcorp _Remarks"] = "Category - A1 - GSTIN 3Way"

    print(f"Data matching Started for GSTR2A...!!- part A")

    matched_itr_3way["Matching Category"] = "3 Way matching GST + Inv No+ Inv Date"
    matched_itr_3way["Final_Effcorp _Remarks"] = "Category - A1 -  GSTIN 3Way"

    print(f"Data matching Started for GSTR2A...!!- part B")

    ws["C14"].value = len_matched_gstr2a_3way
    ws["D14"].value = sum_matched_gstr2a_3way
    ws["E14"].value = len_matched_itr_3way
    ws["F14"].value = sum_matched_itr_3way

    print(f"Matching using {col_to_match} is done...Please wait...!!")

    # Second Cut Matching

    col_to_match="GST_INVNO_2_WAY"
    matched_gstr2a_2way1, matched_itr_2way1, len_matched_gstr2a_2way1, sum_matched_gstr2a_2way1, len_matched_itr_2way1, sum_matched_itr_2way1, bal_gstr2a_2cut, bal_itr_2cut = perform_matching(bal_gstr2a_1cut, bal_itr_1cut, R2_TOTAL_TAX,col_to_match=col_to_match,tol_limit=tol_limit)

    matched_gstr2a_2way1["Matching Category"] = "2 Way matching GST + Inv No"
    matched_gstr2a_2way1["Final_Effcorp _Remarks"] = "Category - A2 -  GSTIN 2Way Inv No"

    matched_itr_2way1["Matching Category"] = "2 Way matching GST + Inv No"
    matched_itr_2way1["Final_Effcorp _Remarks"] = "Category - A2 -  GSTIN 2Way Inv No"

    ws["C15"].value = len_matched_gstr2a_2way1
    ws["D15"].value = sum_matched_gstr2a_2way1
    ws["E15"].value = len_matched_itr_2way1
    ws["F15"].value = sum_matched_itr_2way1

    print(f"Matching using {col_to_match} is done...Please wait...!!")


    # Third Cut Matching : Here we will try to do that Matching based on 2 way i.e GST No & Inv Date

    col_to_match="GST_INVDATE_2_WAY"
    matched_gstr2a_2way2, matched_itr_2way2, len_matched_gstr2a_2way2, sum_matched_gstr2a_2way2, len_matched_itr_2way2, sum_matched_itr_2way2, bal_gstr2a_3cut, bal_itr_3cut = perform_matching(bal_gstr2a_2cut, bal_itr_2cut, R2_TOTAL_TAX,col_to_match=col_to_match,tol_limit=tol_limit)

    matched_gstr2a_2way2["Matching Category"] = "2 Way matching GST + Inv Date"
    matched_gstr2a_2way2["Final_Effcorp _Remarks"] = "Category - A3- GSTIN 2Way Inv Date"
    
    matched_itr_2way2["Matching Category"] = "2 Way matching GST + Inv Date"
    matched_itr_2way2["Final_Effcorp _Remarks"] = "Category - A3- GSTIN 2Way Inv Date"

    ws["C16"].value = len_matched_gstr2a_2way2
    ws["D16"].value = sum_matched_gstr2a_2way2
    ws["E16"].value = len_matched_itr_2way2
    ws["F16"].value = sum_matched_itr_2way2

    print(f"Matching using {col_to_match} is done...Please wait...!!")


    #after the matching with GST, now we try to find out the Possible matches in form of PAN matching and upper /lower case matching
    
    # Fourth Cut Matching : Here we will try to do that Matching based on 3 way With PAN No Inv NO and Inv Date

    col_to_match="PAN_INVNO_INVDATE_3_WAY"
    matched_gstr2a_3way2, matched_itr_3way2, len_matched_gstr2a_3way2, sum_matched_gstr2a_3way2, len_matched_itr_3way2, sum_matched_itr_3way2, bal_gstr2a_4cut, bal_itr_4cut = perform_matching(bal_gstr2a_3cut, bal_itr_3cut, R2_TOTAL_TAX,col_to_match=col_to_match,tol_limit=tol_limit)
    
    matched_gstr2a_3way2["Matching Category"] = "3 Way matching PAN + Inv No+ Inv Date"
    matched_gstr2a_3way2["Final_Effcorp _Remarks"] = "Category - B1- PAN 3way"
    
    matched_itr_3way2["Matching Category"] = "3 Way matching PAN + Inv No + Inv Date"
    matched_itr_3way2["Final_Effcorp _Remarks"] = "Category - B1- PAN 3 way"

    ws["C20"].value = len_matched_gstr2a_3way2
    ws["D20"].value = sum_matched_gstr2a_3way2
    ws["E20"].value = len_matched_itr_3way2
    ws["F20"].value = sum_matched_itr_3way2

    print(f"Matching using {col_to_match} is done...Please wait...!!")

    # Fifth Cut Matching : Here we will try to do that Matching based on 3 way With PAN No Inv NO

    col_to_match="PAN_INVNO_2_WAY"
    matched_gstr2a_2way3, matched_itr_2way3, len_matched_gstr2a_2way3, sum_matched_gstr2a_2way3, len_matched_itr_2way3, sum_matched_itr_2way3, bal_gstr2a_5cut, bal_itr_5cut = perform_matching(bal_gstr2a_4cut, bal_itr_4cut, R2_TOTAL_TAX,col_to_match=col_to_match,tol_limit=tol_limit)

    matched_gstr2a_2way3["Matching Category"] = "2 Way matching PAN + Inv No"
    matched_gstr2a_2way3["Final_Effcorp _Remarks"] = "Category - B2- PAN 2way Inv No"
    
    matched_itr_2way3["Matching Category"] = "2 Way matching PAN + Inv No "
    matched_itr_2way3["Final_Effcorp _Remarks"] = "Category - B2- PAN 2way Inv No"

    ws["C21"].value = len_matched_gstr2a_2way3
    ws["D21"].value = sum_matched_gstr2a_2way3
    ws["E21"].value = len_matched_itr_2way3
    ws["F21"].value = sum_matched_itr_2way3

    print(f"Matching using {col_to_match} is done...Please wait...!!")


    # Sixth Cut Matching : Here we will try to do that Matching based on 3 way With PAN No and Inv Date

    col_to_match="PAN_INVDATE_2_WAY"
    matched_gstr2a_2way4, matched_itr_2way4, len_matched_gstr2a_2way4, sum_matched_gstr2a_2way4, len_matched_itr_2way4, sum_matched_itr_2way4, bal_gstr2a_6cut, bal_itr_6cut = perform_matching(bal_gstr2a_5cut, bal_itr_5cut, R2_TOTAL_TAX,col_to_match=col_to_match,tol_limit=tol_limit)

    matched_gstr2a_2way4["Matching Category"] = "2 Way matching PAN + Inv Date"
    matched_gstr2a_2way4["Final_Effcorp _Remarks"] = "Category - B3- PAN 2way Inv Date"
    
    matched_itr_2way4["Matching Category"] = "2 Way matching PAN + Inv Date "
    matched_itr_2way4["Final_Effcorp _Remarks"] = "Category - B3- PAN 2way Inv Date"

    ws["C22"].value = len_matched_gstr2a_2way4
    ws["D22"].value = sum_matched_gstr2a_2way4
    ws["E22"].value = len_matched_itr_2way4
    ws["F22"].value = sum_matched_itr_2way4

    print(f"Matching using {col_to_match} is done...Please wait...!!")

   
    #NOw, after all matching, we are further analyzing the et Unmatched Cases


    print(f"Analyzing the Unmatched cases of ITR.... Please wait..!")

    #First, we check whether the PAN we are searching is present in GSTr2A at all or not. If not present then
    #we identify it separately. These have absolute no chaces of matching


    pan_itr=list(set(list(bal_itr_6cut["PAN_Number"].values)))
    pan_2a=bal_gstr2a_6cut["PAN_Number"].values

    maskpan=bal_itr_6cut["PAN_Number"].isin(pan_2a)

    bal_itr_6cut1=bal_itr_6cut[maskpan]

    unmatched_itr1=bal_itr_6cut[~maskpan]

    unmatched_itr1["Remarks_Effcorp"]="PAN/GST not available in GSTR2A"
    unmatched_itr1["Final_Effcorp _Remarks"] = "Unmatched- PAN/GST not in GSTR2A_2B"

    
    ws["E25"].value = len(unmatched_itr1["Remarks_Effcorp"])
    ws["F25"].value = sum(unmatched_itr1[PR_TOTAL_TAX])


    #Second, we will see the CheckSUm Digit of the GST Number. Whether the last charater which is acheck sum is matching or not
    #this is also very crucials, as If GSTIN is invalid, there is no point of matching

    bal_itr_6cut1["GSTN Status"]=bal_itr_6cut1[PR_VENDOR_GSTREG_NO].apply(lambda x:gstchecksum(x))

    mask1=bal_itr_6cut1["GSTN Status"].values=="Check Sum MATCH"

    bal_itr_6cut2=bal_itr_6cut1[mask1]

    unmatched_itr2=bal_itr_6cut1[~mask1]
    unmatched_itr2["Remarks_Effcorp"]="GST Number Check Sum Incorrect"
    unmatched_itr2["Final_Effcorp _Remarks"] = "Unmatched- CHECK SUM INCORRECT"

    ws["E26"].value = len(unmatched_itr2["Remarks_Effcorp"])
    ws["F26"].value = sum(unmatched_itr2[PR_TOTAL_TAX])

    #Third, we will be checking the Invoice Number check
    #if Invoice Number exceeds 16 digits , then we will be marking these seprately as no chaces of matching

    bal_itr_6cut2["Invoice No Check"]=bal_itr_6cut2[PR_INVOICE_NUMBER].apply(lambda x:gstinvcheck(x))

    mask2=bal_itr_6cut2["Invoice No Check"].values=="Invoice Number Valid"

    bal_itr_6cut3=bal_itr_6cut2[mask2]
    unmatched_itr3=bal_itr_6cut2[~mask2]

    unmatched_itr3["Remarks_Effcorp"]="Invoice No length exceed 16 digit"
    unmatched_itr3["Final_Effcorp _Remarks"] = "Unmatched- INV LENGTH EXCEED"

    ws["E27"].value = len(unmatched_itr3["Remarks_Effcorp"])
    ws["F27"].value = sum(unmatched_itr3[PR_TOTAL_TAX])
    
    #Here, Before we do the Fuzzy Logic, I would want to do the 3 way match using PAN , and for the cases other than Within the 
    #tolerance limit, we will say as probable matches, where only the amount is different
    
    #Other than amount matching but PAN 3 way matching
    
    gstr2a_pivot = pd.pivot_table(bal_gstr2a_6cut, values=R2_TOTAL_TAX, index=["PAN_INVNO_INVDATE_3_WAY"], aggfunc=np.sum)

    itr_pivot = pd.pivot_table(bal_itr_6cut3, values=PR_TOTAL_TAX, index=["PAN_INVNO_INVDATE_3_WAY"], aggfunc=np.sum)

    gstr2a_pivot.rename(columns={R2_TOTAL_TAX: 'Tax_as_per_GSTR2A'}, inplace=True)

    itr_pivot.rename(columns={PR_TOTAL_TAX: 'Tax_as_per_ITR'}, inplace=True)

    gstr2a_pivot.reset_index(inplace=True)

    itr_pivot.reset_index(inplace=True)

    compared = gstr2a_pivot.merge(itr_pivot, left_on="PAN_INVNO_INVDATE_3_WAY", right_on="PAN_INVNO_INVDATE_3_WAY", how="left")

    compared = compared.replace(np.nan, 0, regex=True)

    compared["Difference_in_Tax"] = compared["Tax_as_per_GSTR2A"] - compared["Tax_as_per_ITR"]
    
    #So,here we have increased the toleraance limit by 100 times.
    #so, if tol liit was 30,then difference upto 3000 will be considered as a Possible match

    compared["Remarks_Effcorp"] = compared.apply(compare_diff_remarks_scaled, tol_limit=tol_limit, axis=1)
    
    
    # The Above block of code gives us the pivot table with a comparison of the GSTR2A and the ITR with remarks column

    # now we will select the exact match within the Tolerance level

    mask_1 = compared["Remarks_Effcorp"].values == "Exact Match within Tolerance"

    match_3_way_list2 = compared[mask_1]["PAN_INVNO_INVDATE_3_WAY"].values

    mask_1a = bal_gstr2a_6cut["PAN_INVNO_INVDATE_3_WAY"].isin(match_3_way_list2)  # returns a Boolean Array

    mask_1b = bal_itr_6cut3["PAN_INVNO_INVDATE_3_WAY"].isin(match_3_way_list2)  # returns a boolean array

    prob_gstr2a_match2 = bal_gstr2a_6cut[mask_1a]
    prob_itr_match2 = bal_itr_6cut3[mask_1b]

    prob_gstr2a_match2["Matching Category"] = "Probable 3 Way matching with PAN- Amount Difference"
    prob_gstr2a_match2["Final_Effcorp _Remarks"] = "Probable Matches with Amount Diff- PAN 3way"
    
    prob_itr_match2["Matching Category"] = "Probable 3 Way matching with PAN- Amount Difference"
    prob_itr_match2["Final_Effcorp _Remarks"] = "Probable Matches with Amount Diff- PAN 3way"

    ws["C17"].value = len(prob_gstr2a_match2["PAN_INVNO_INVDATE_3_WAY"])
    ws["D17"].value = sum(prob_gstr2a_match2[R2_TOTAL_TAX])
    ws["E17"].value = len(prob_itr_match2["PAN_INVNO_INVDATE_3_WAY"])
    ws["F17"].value = sum(prob_itr_match2[PR_TOTAL_TAX])

    bal_gstr2a_6cut2 = bal_gstr2a_6cut[~mask_1a]
    bal_itr_6cut4 = bal_itr_6cut3[~mask_1b]
    
    #hre we will ttry to do the fuzzy matching of the Invoice Number with the GSTR2A

    print("Trying to do some Fuzzy matches in GSTR2A and ITR. Please wait....!!")

    cant_match=[]
    matches_itr=[]
    matches_gstr2ai=[]

    df=list(set(list(bal_itr_6cut4["PAN_Number"].values)))

    for i in df:
    #     Here the i variable is storing the PAN number each time the loop runs
        itr_balinv=bal_itr_6cut4[bal_itr_6cut4["PAN_Number"].values==i][PR_INVOICE_NUMBER].values
        
        gstr2a_balinv=(bal_gstr2a_6cut2[bal_gstr2a_6cut2["PAN_Number"].values==i]["Inv_CN_DN_Number_Finall"].values).tolist()

        zipped=zip(itr_balinv,gstr2a_balinv)
        
        if len(gstr2a_balinv)==0:
            cant_match.append(itr_balinv)
            
        else:
            for inv in itr_balinv:
                matches_gstr2a=get_close_matches(inv,gstr2a_balinv,n=1,cutoff=0.90)
                
                if len(matches_gstr2a)==1:
                    
                    # print(f"this is inv{inv}")
                    matches_itr.append(inv)
                    matches_gstr2ai.append(matches_gstr2a[0])
                    
                    try:
                        gstr2a_balinv.remove(matches_gstr2a[0])
                    except:
                        continue
                else:
                    
                    continue
            
            
            cant_match.append(list(set(itr_balinv)-set(matches_itr)))

    mask1a=bal_itr_6cut4[PR_INVOICE_NUMBER].isin(matches_itr)

    mask1b=bal_gstr2a_6cut2["Inv_CN_DN_Number_Finall"].isin(matches_gstr2ai)

    prob_itr_match=bal_itr_6cut4[mask1a]

    prob_gstr2a_match=bal_gstr2a_6cut2[mask1b]

    prob_gstr2a_match["Matching Category"] = "Probable Match- Fuzzy Logic"
    prob_gstr2a_match["Final_Effcorp _Remarks"] = "Prob Matches with PAN _Invoice No"
    
    prob_itr_match["Matching Category"] = "Probable Match- Fuzzy Logic"
    prob_itr_match["Final_Effcorp _Remarks"] = "Prob Matches with PAN _Invoice No"

    bal_itr_6cut5=bal_itr_6cut4[~mask1a]

    bal_gstr2a_7cut=bal_gstr2a_6cut2[~mask1b]

    bal_itr_6cut5["Remarks_Effcorp"]="These Cases are Not Matching"
    bal_itr_6cut5["Final_Effcorp _Remarks"] = "Finally Not Matching"

    bal_gstr2a_7cut["Final_Effcorp _Remarks"] = "Finally Not Matching"

    ws["C18"].value = len(prob_gstr2a_match["Inv_CN_DN_Number_Finall"])
    ws["D18"].value = sum(prob_gstr2a_match[R2_TOTAL_TAX])
    ws["E18"].value = len(prob_itr_match[PR_INVOICE_NUMBER])
    ws["F18"].value = sum(prob_itr_match[PR_TOTAL_TAX])

    print(f"Matching is done...Creating the 2 Files for you. Summary.xlsx & Working.xlsx")

    #now, we will be merging all these Unmatched cases of itr and final balance cut ITR

    bal_itr_7cut=pd.concat([unmatched_itr1,unmatched_itr2,unmatched_itr3,bal_itr_6cut5])

    combo_gstr2a = pd.concat([gstr2a_not_filed,gstr2a_rcm,gstr2a_notax,matched_gstr2a_3way, matched_gstr2a_2way1, 
                              matched_gstr2a_2way2,matched_gstr2a_3way2, matched_gstr2a_2way3,matched_gstr2a_2way4,
                              prob_gstr2a_match,prob_gstr2a_match2,bal_gstr2a_7cut], ignore_index=True)

    combo_itr = pd.concat([matched_itr_3way, matched_itr_2way1, matched_itr_2way2,matched_itr_3way2,
                           matched_itr_2way3, matched_itr_2way4,prob_itr_match,prob_itr_match2,bal_itr_7cut], ignore_index=True)
    
    combo_gstr2a.to_excel(writer, sheet_name='Orignal GSTR2A', index=False)

    combo_itr.to_excel(writer, sheet_name='Original ITR', index=False)

    all_matched_2a = pd.concat([matched_gstr2a_3way, matched_gstr2a_2way1, matched_gstr2a_2way2,matched_gstr2a_3way2, matched_gstr2a_2way3,matched_gstr2a_2way4,prob_gstr2a_match,prob_gstr2a_match2], ignore_index=True)

    all_matched_itr = pd.concat([matched_itr_3way, matched_itr_2way1, matched_itr_2way2,matched_itr_3way2,matched_itr_2way3, matched_itr_2way4,prob_itr_match,prob_itr_match2], ignore_index=True)

    all_matched_2a.to_excel(writer, sheet_name='Matched_GSTR2A', index=False)

    all_matched_itr.to_excel(writer, sheet_name='Matched_ITR', index=False)

    bal_gstr2a_7cut.to_excel(writer, sheet_name='Unmatched_GSTR2A', index=False)

    bal_itr_7cut.to_excel(writer, sheet_name='Unmatched_ITR', index=False)


    ws["C28"].value = len(bal_gstr2a_7cut["GST_INVDATE_2_WAY"])
    ws["D28"].value = sum(bal_gstr2a_7cut[R2_TOTAL_TAX])
    ws["E28"].value = len(bal_itr_6cut5["Remarks_Effcorp"])
    ws["F28"].value = sum(bal_itr_6cut5[PR_TOTAL_TAX])

    writer.close()

    wb.save(fullpath2)
    writer.close()

    wb.close()
    writer.close()

    print(f'Matching has been done and saved in below path \n {fullpath2}\n{fullpath1} ')

    # return (writer)
    return {
        'status': 'Success',
        'message': 'Both Input Register and GSTR Files reconciled successfully.',
        "writer": writer,
        "working": fullpath1,
        "summary": fullpath2,
    }


# Add this block for independent testing
if __name__ == "__main__":
    file_itr = r"D:\My Drive\Eff Corp Website\Eff Apps Tools Website\git repos\phase_2\eff_app\uploads\gstrreco\April_to_Aug_Reco_Finalised.xlsx"
    file_con2a = r"D:\My Drive\Eff Corp Website\Eff Apps Tools Website\git repos\phase_2\eff_app\uploads\gstrreco\All_Months_Combined_GSTR2A.xlsx"
    tol_limit = 100

    result = reco_itr_2a(file_itr, file_con2a, tol_limit)

    # Print the result for testing purposes
    print(result)