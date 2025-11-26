import shutil
import os
import sys
import json
import pandas as pd
import regex as re
import fitz
import logging
import glob
import datetime
import time
import warnings
from pandas.errors import PerformanceWarning, SettingWithCopyWarning
import traceback  # Added for better error details
from openpyxl.styles import Font
from openpyxl import Workbook, load_workbook

'''
What this script does ? 

"left to update data" folder se pdfs lega and ussi folder me report excel export karega, abhi tak isme success/failure counter
dala nhi hai, and logs bhi bohut jyada hai, wo kam karne hai 
'''

# --- PATH SETUP & IMPORTS ---
current_dir = os.path.dirname(os.path.abspath(__file__))
project_root = os.path.abspath(os.path.join(current_dir, "../../.."))

if project_root not in sys.path:
    sys.path.insert(0, project_root)

try:
    from backend.code_ocr_extraction import extraction_process_only_rectify
    from backend.utils import get_saved_pdf_dir, get_saved_excel_dir
    from backend.common_functions import (
        process_excel_to_json, process_name_n_num_df, category_add_ca,
        another_method, Upi, eod, opening_and_closing_bal, summary_sheet,
        transaction_sheet, total_investment, redemption_investment,
        creditor_list, debtor_list, cash_withdraw, cash_depo, div_int, emi,
        refund_reversal, suspense_credit, suspense_debit, payment, receipt,
        calculate_fixed_day_average, process_avg_last_6_months, extraction_process,
        color_summary_sheet, format_numbers_with_commas,
        adjust_column_widths_for_varied_sheets,
        Summary_note, Investment_note, CreditorList_note, DebtorList_note,
        CashWithdrawalt_note, Cash_Deposit_note, Emi_note, Refund_note, 
        Suspense_Credit_note, Suspense_Debit_note, add_filters_to_excel, 
        create_excel_sheet, color_excel_tabs_inplace, sort_dataframes_by_date,
        extraction_process_explicit_lines, process_transactions, get_total_pdf_pages
    )
    
    TEMP_SAVED_PDF_DIR = get_saved_pdf_dir()
    TEMP_SAVED_EXCEL_DIR = get_saved_excel_dir()

except ImportError as e:
    print(f"\nCRITICAL IMPORT ERROR: {e}")
    print("Ensure you are running this script from the correct environment.")
    def get_saved_pdf_dir(): return "saved_pdf"
    def get_saved_excel_dir(): return "saved_excel"
    TEMP_SAVED_PDF_DIR = "saved_pdf"
    TEMP_SAVED_EXCEL_DIR = "saved_excel"

# --- END IMPORTS ---

bold_font = Font(bold=True)
pd.options.display.float_format = "{:,.2f}".format
pd.set_option("display.max_columns", None)
pd.set_option("display.max_rows", None)
pd.set_option("display.width", None)

# --- WARNING FILTERS TO REDUCE CONSOLE NOISE ---
warnings.filterwarnings("ignore", category=FutureWarning)
warnings.filterwarnings("ignore", category=PerformanceWarning)
warnings.filterwarnings("ignore", category=SettingWithCopyWarning)
warnings.filterwarnings(
    "ignore",
    message="This pattern is interpreted as a regular expression, and has match groups"
)


# --- LOGGING SETUP ---
logging.basicConfig(
    level=logging.INFO,
    format='%(message)s',
    handlers=[
        logging.FileHandler("automation_log.txt"),
        logging.StreamHandler(sys.stdout)
    ]
)
logger = logging.getLogger(__name__)

# Make console (StreamHandler) show only WARNING+ to avoid clutter,
# while the file handler still captures full INFO logs.
for handler in logger.handlers:
    if isinstance(handler, logging.StreamHandler):
        handler.setLevel(logging.WARNING)

def save_to_excel(df, name_n_num_df, account_number, category_master_data_df,
                  custom_output_dir=None, custom_filename=None):

    """
    Modified to accept custom output directory and filename for automation purposes.
    """
    eod_sheet_df = eod(df)
    opening_bal, closing_bal = opening_and_closing_bal(eod_sheet_df,df)

    summary_df_list, missing_months_list = summary_sheet(
    df,
    opening_bal,
    closing_bal,
    df,
    category_master_data_df,
)


    particulars_df = summary_df_list[0]
    income_receipts_df = summary_df_list[1]
    imp_expenses_payments_df = summary_df_list[2]
    other_expenses_df = summary_df_list[3]
    contra_credit_df = summary_df_list[4]
    contra_debit_df = summary_df_list[5]

    df['Value Date'] = pd.to_datetime(df['Value Date'], format='%d-%m-%Y').dt.strftime('%d-%m-%Y')
    transaction_sheet_df = transaction_sheet(df)
    investment_df = total_investment(df)
    creditor_df = creditor_list(df)
    debtor_df = debtor_list(transaction_sheet_df)

    upi_cr_df = df[(df["Description"].str.contains("UPI", case=False)) & (df["Credit"] > 0)]
    upi_dr_df = df[(df["Description"].str.contains("UPI", case=False)) & (df["Debit"] > 0)]

    cash_withdrawal_df = cash_withdraw(df)
    cash_deposit_df = cash_depo(df)
    dividend_int_df = div_int(df)
    emi_df = emi(df)
    refund_df = refund_reversal(df)
    suspense_credit_df = suspense_credit(df)
    suspense_debit_df = suspense_debit(df)
    pay_n_receipt_df = process_transactions(df)

    bank_avg_balance_df = calculate_fixed_day_average(eod_sheet_df)
    loan_value_df = process_avg_last_6_months(bank_avg_balance_df, eod_sheet_df)

    # --- MODIFIED SAVING LOGIC ---
    if custom_output_dir and custom_filename:
        filename = os.path.join(custom_output_dir, custom_filename)
    else:
        os.makedirs(TEMP_SAVED_EXCEL_DIR, exist_ok=True)
        filename = os.path.join(TEMP_SAVED_EXCEL_DIR, f"Bank_{account_number}_Extracted_statements_file.xlsx")
    
    logger.info(f"Writing Excel to: {filename}")

    writer = pd.ExcelWriter(filename, engine="xlsxwriter")

    sheet_name = "Summary"
    name_n_num_df.to_excel(writer, sheet_name=sheet_name, index=False)

    particulars_df.to_excel(writer, sheet_name=sheet_name, startrow=name_n_num_df.shape[0] + 2, index=False)
    income_receipts_df.to_excel(writer, sheet_name=sheet_name, startrow=name_n_num_df.shape[0] + particulars_df.shape[0] + 4, index=False)
    imp_expenses_payments_df.to_excel(writer, sheet_name=sheet_name, startrow=name_n_num_df.shape[0] + particulars_df.shape[0] + income_receipts_df.shape[0] + 6, index=False)
    other_expenses_df.to_excel(writer, sheet_name=sheet_name, startrow=name_n_num_df.shape[0] + particulars_df.shape[0] + income_receipts_df.shape[0] + imp_expenses_payments_df.shape[0] + 8, index=False)
    contra_credit_df.to_excel(writer, sheet_name=sheet_name, startrow=name_n_num_df.shape[0] + particulars_df.shape[0] + income_receipts_df.shape[0] + imp_expenses_payments_df.shape[0] + other_expenses_df.shape[0] + 10, index=False)
    contra_debit_df.to_excel(writer, sheet_name=sheet_name, startrow=name_n_num_df.shape[0] + particulars_df.shape[0] + income_receipts_df.shape[0] + imp_expenses_payments_df.shape[0] + other_expenses_df.shape[0] + contra_credit_df.shape[0] + 12, index=False)

    loan_value_df.to_excel(writer, sheet_name='Opportunity to Earn', index=False)
    transaction_sheet_df.to_excel(writer, sheet_name='Transactions', index=False)
    eod_sheet_df.to_excel(writer, sheet_name='EOD', index=False)
    investment_df.to_excel(writer, sheet_name='Investment', index=False)
    creditor_df.to_excel(writer, sheet_name='Creditors', index=False)
    debtor_df.to_excel(writer, sheet_name='Debtors', index=False)
    upi_cr_df.to_excel(writer, sheet_name='UPI-CR', index=False)
    upi_dr_df.to_excel(writer, sheet_name='UPI-DR', index=False)
    cash_withdrawal_df.to_excel(writer, sheet_name='Cash Withdrawal', index=False)
    cash_deposit_df.to_excel(writer, sheet_name='Cash Deposit', index=False)
    dividend_int_df.to_excel(writer, sheet_name='Redemption, Dividend & Interest', index=False)
    emi_df.to_excel(writer, sheet_name='Probable EMI', index=False)
    refund_df.to_excel(writer, sheet_name='Refund-Reversal', index=False)
    suspense_credit_df.to_excel(writer, sheet_name='Suspense Credit', index=False)
    suspense_debit_df.to_excel(writer, sheet_name='Suspense Debit', index=False)
    pay_n_receipt_df.to_excel(writer, sheet_name='Payment & Receipt Voucher', index=False)
    
    writer.close()

    color_summary_sheet(filename)
    format_numbers_with_commas(filename)
    sheet_specs = {
        "Summary": {"A": 50, "B": 15, "C": 15, "D": 15, "E": 15, "F": 15, "G": 15, "H": 15, "I": 15, "J": 15, "K": 15, "L": 15, "M": 15, "N": 15, "O": 15},
        "DateWise Avg Balance": {"A": 35, "B": 15, "C": 15, "D": 15, "E": 15, "F": 15, "G": 15, "H": 15, "I": 15, "J": 15, "K": 15, "L": 15, "M": 15, "N": 20, "O": 20, "P": 20},
        "BankWise Eligibility": {"A": 35, "B": 20, "C": 20, "D": 25, "E": 25, "F": 25, "G": 25, "H": 25, "I": 25},
        "Transaction": {"A": 10, "B": 70, "C": 15, "D": 15, "E": 15, "F": 20, "G": 10},
        "EOD Balance": {"A": 15, "B": 15, "C": 15, "D": 15, "E": 15, "F": 15, "G": 15, "H": 15, "I": 15, "J": 15, "K": 15, "L": 15, "M": 15, "N": 15, "O": 15, "P": 15, "Q": 15, "R": 15, "S": 15, "T": 15, "U": 15, "V": 15, "W": 15, "X": 15, "Y": 15, "Z": 15},
        "Probable EMI": {"A": 10, "B": 70, "C": 15, "D": 15, "E": 15, "F": 20, "G": 10},
        "Bounce": {"A": 10, "B": 70, "C": 15, "D": 15, "E": 15, "F": 20, "G": 10},
        "Creditor": {"A": 10, "B": 70, "C": 15, "D": 15, "E": 15, "F": 20, "G": 10},
        "Debtor": {"A": 10, "B": 70, "C": 15, "D": 15, "E": 15, "F": 20, "G": 10},
        "Cash Deposit": {"A": 10, "B": 70, "C": 15, "D": 15, "E": 15, "F": 20, "G": 10},
        "Cash Withdrawal": {"A": 10, "B": 70, "C": 15, "D": 15, "E": 15, "F": 20, "G": 10},
        "POS_CR": {"A": 10, "B": 70, "C": 15, "D": 15, "E": 15, "F": 20, "G": 10},
        "UPI_CR": {"A": 10, "B": 70, "C": 15, "D": 15, "E": 15, "F": 20, "G": 10},
        "Investment": {"A": 10, "B": 70, "C": 15, "D": 15, "E": 15, "F": 20, "G": 10},
        "Subscription_Entertainment": {"A": 10, "B": 70, "C": 15, "D": 15, "E": 15, "F": 20, "G": 10},
        "Refund-Reversal": {"A": 10, "B": 70, "C": 15, "D": 15, "E": 15, "F": 20, "G": 10},
        "Suspense Credit": {"A": 10, "B": 70, "C": 15, "D": 15, "E": 15, "F": 20, "G": 10},
        "Suspense Debit": {"A": 10, "B": 70, "C": 15, "D": 15, "E": 15, "F": 20, "G": 10},
        "Redemption, Dividend & Interest": {"A": 10, "B": 70, "C": 15, "D": 15, "E": 15, "F": 20, "G": 10},
        "Bank_charges": {"A": 10, "B": 70, "C": 15, "D": 15, "E": 15, "F": 20, "G": 10},
        "Payment Voucher": {"A": 15, "B": 15, "C": 10, "D": 20, "E": 15, "F": 15, "G": 85},
        "Receipt Voucher": {"A": 15, "B": 15, "C": 20, "D": 10, "E": 15, "F": 85},
        "Payment_Receipt Voucher": {"A": 15, "B": 15, "C": 10, "D": 20, "E": 20, "F": 20, "G": 20, "H": 85},
    }
    adjust_column_widths_for_varied_sheets(filename, sheet_specs)
    Summary_note(filename, empty_rows_between=2)
    Investment_note(filename, empty_rows_between=2)
    CreditorList_note(filename, empty_rows_between=2)
    DebtorList_note(filename, empty_rows_between=2)
    CW_note = "*The above table reflects the cash withdrawals made during the year on the basis of widely used acronyms of the finance industry."
    CashWithdrawalt_note(filename, CW_note, empty_rows_between=2)
    CD_note = "*The above table reflects the cash deposits made during the year on the basis of widely used acronyms of the finance industry."
    Cash_Deposit_note(filename, CD_note, empty_rows_between=2)
    emi_note = "* Transactions in the above table are based on the widely used acronyms of the finance industry and likely reflect EMI payment. \r\nKindly confirm the same from the loan statement or the interest certificate."
    Emi_note(filename, emi_note, empty_rows_between=2)
    reef_note = "*This table likely pertains to refunds/reversals/cashbacks received from card payments/online transactions."
    Refund_note(filename, reef_note, empty_rows_between=2)
    Suspense_Credit_note(filename, empty_rows_between=2)
    Suspense_Debit_note(filename, empty_rows_between=2)
    add_filters_to_excel(filename)
    create_excel_sheet(filename, loan_value_df)
    color_excel_tabs_inplace(filename)

    def reorder_sheets(filename):
        wb = load_workbook(filename)
        desired_order_front = ["Summary", "Opportunity to Earn"]
        existing_sheets = [
            sheet for sheet in desired_order_front if sheet in wb.sheetnames
        ]
        other_sheets = [
            sheet for sheet in wb.sheetnames if sheet not in existing_sheets
        ]
        new_order = existing_sheets + other_sheets
        wb._sheets = [wb[sheet] for sheet in new_order]
        wb.save(filename)
        return "Sheets reordered successfully"

    reorder_sheets(filename)

    return filename


def returns_json_output_of_all_sheets(df, name_n_num_df,category_master_data_df):
    eod_sheet_df = eod(df)
    opening_bal, closing_bal = opening_and_closing_bal(eod_sheet_df,df)

    summary_df_list, missing_months_list = summary_sheet(df, opening_bal, closing_bal, df,category_master_data_df)

    particulars_df = summary_df_list[0]
    income_receipts_df = summary_df_list[1]
    imp_expenses_payments_df = summary_df_list[2]
    other_expenses_df = summary_df_list[3]
    contra_credit_df = summary_df_list[4]
    contra_debit_df = summary_df_list[5]

    df['Value Date'] = pd.to_datetime(df['Value Date']).dt.strftime('%d-%m-%Y')
    transaction_sheet_df = transaction_sheet(df)
    investment_df = total_investment(df)
    creditor_df = creditor_list(df)
    debtor_df = debtor_list(transaction_sheet_df)

    upi_cr_df = df[(df["Description"].str.contains("UPI", case=False)) & (df["Credit"] > 0)]
    upi_dr_df = df[(df["Description"].str.contains("UPI", case=False)) & (df["Debit"] > 0)]

    cash_withdrawal_df = cash_withdraw(df)
    cash_deposit_df = cash_depo(df)
    dividend_int_df = div_int(df)
    emi_df = emi(df)
    refund_df = refund_reversal(df)
    suspense_credit_df = suspense_credit(df)
    suspense_debit_df = suspense_debit(df)
    payment_df = payment(df)
    receipt_df = receipt(df)
    pay_n_receipt_df = process_transactions(df)

    bank_avg_balance_df = calculate_fixed_day_average(eod_sheet_df)
    loan_value_df = process_avg_last_6_months(bank_avg_balance_df, eod_sheet_df)

    result_dict = {
        "Name Acc No": name_n_num_df.to_dict(orient="records"),
        "Particulars": particulars_df.to_dict(orient="records"),
        "Income Receipts": income_receipts_df.to_dict(orient="records"),
        "Important Expenses": imp_expenses_payments_df.to_dict(orient="records"),
        "Other Expenses": other_expenses_df.to_dict(orient="records"),
        "Contra Credit": contra_credit_df.to_dict(orient="records"),
        "Contra Debit": contra_debit_df.to_dict(orient="records"),
        "Opportunity to Earn": loan_value_df.to_dict(orient="records"),
        "Transactions": transaction_sheet_df.to_dict(orient="records"),
        "EOD": eod_sheet_df.to_dict(orient="records"),
        "Investment": investment_df.to_dict(orient="records"),
        "Creditors": creditor_df.to_dict(orient="records"),
        "Debtors": debtor_df.to_dict(orient="records"),
        "UPI-CR": upi_cr_df.to_dict(orient="records"),
        "UPI-DR": upi_dr_df.to_dict(orient="records"),
        "Cash Withdrawal": cash_withdrawal_df.to_dict(orient="records"),
        "Cash Deposit": cash_deposit_df.to_dict(orient="records"),
        "Redemption, Dividend & Interest": dividend_int_df.to_dict(orient="records"),
        "Probable EMI": emi_df.to_dict(orient="records"),
        "Refund-Reversal": refund_df.to_dict(orient="records"),
        "Suspense Credit": suspense_credit_df.to_dict(orient="records"),
        "Suspense Debit": suspense_debit_df.to_dict(orient="records"),
        "Payment & Receipt Voucher": pay_n_receipt_df.to_dict(orient="records"),
        "Payment Voucher": payment_df.to_dict(orient="records"),
        "Receipt Voucher": receipt_df.to_dict(orient="records"),
    }
    
    json_output = json.dumps(result_dict, indent=4)
    return json_output, missing_months_list

def refresh_category_all_sheets(df,eod_sheet_df, new_categories,category_master_data_df):
    opening_bal, closing_bal = opening_and_closing_bal(eod_sheet_df,df)

    if not new_categories:
        summary_df_list, missing_months_list = summary_sheet(df, opening_bal, closing_bal, df,category_master_data_df)
    else:
        summary_df_list, missing_months_list = summary_sheet(df, opening_bal, closing_bal, df, category_master_data_df,new_categories)

    particulars_df = summary_df_list[0]
    income_receipts_df = summary_df_list[1]
    imp_expenses_payments_df = summary_df_list[2]
    other_expenses_df = summary_df_list[3]
    contra_credit_df = summary_df_list[4]
    contra_debit_df = summary_df_list[5]

    df['Value Date'] = pd.to_datetime(df['Value Date']).dt.strftime('%d-%m-%Y')
    bank_avg_balance_df = calculate_fixed_day_average(eod_sheet_df)
    loan_value_df = process_avg_last_6_months(bank_avg_balance_df, eod_sheet_df)

    result_dict = {
        "Particulars": particulars_df.to_dict(orient="records"),
        "Income Receipts": income_receipts_df.to_dict(orient="records"),
        "Important Expenses": imp_expenses_payments_df.to_dict(orient="records"),
        "Other Expenses": other_expenses_df.to_dict(orient="records"),
        "Contra Credit": contra_credit_df.to_dict(orient="records"),
        "Contra Debit": contra_debit_df.to_dict(orient="records"),
        "Opportunity to Earn": loan_value_df.to_dict(orient="records"),
    }

    json_output = json.dumps(result_dict, indent=4)
    return json_output

def individual_summary(transactions_df,category_master_data_df):
    transactions_df.rename(columns={
        "description": "Description",
        "category": "Category",
        "entity": "Entity",
        "voucher_type": "Voucher type"
    }, inplace=True)
    
    eod_sheet_df = eod(transactions_df)
    opening_bal, closing_bal = opening_and_closing_bal(eod_sheet_df,transactions_df)

    summary_df_list,mission_months = summary_sheet(transactions_df, opening_bal, closing_bal, transactions_df,category_master_data_df)

    particulars_df = summary_df_list[0]
    income_receipts_df = summary_df_list[1]
    imp_expenses_payments_df = summary_df_list[2]
    other_expenses_df = summary_df_list[3]
    contra_credit_df = summary_df_list[4]
    contra_debit_df = summary_df_list[5]

    result_dict = {
        "Particulars": particulars_df.to_dict(orient="records"),
        "Income Receipts": income_receipts_df.to_dict(orient="records"),
        "Important Expenses": imp_expenses_payments_df.to_dict(orient="records"),
        "Other Expenses": other_expenses_df.to_dict(orient="records"),
        "Contra Credit": contra_credit_df.to_dict(orient="records"),
        "Contra Debit": contra_debit_df.to_dict(orient="records"),
    }

    json_output = json.dumps(result_dict, indent=4)
    return json_output
    

def start_extraction_add_pdf(bank_names, pdf_paths, passwords, start_dates, end_dates, CA_ID, category_master_data_df,progress_data,is_ocr,
                             whole_transaction_sheet=None, aiyazs_array_of_array=None, custom_output_dir=None, custom_filename_prefix=None):
    account_number = ""
    dfs = {}
    name_dfs = {}
    errorz = {}

    pdf_paths_not_extracted = {
        "bank_names": [],
        "paths": [],
        "passwords": [],
        "start_dates": [],
        "end_dates": [],
        "respective_list_of_columns": [],
        "respective_reasons_for_error": []
    }
    i = 0

    for bank in bank_names:
        bank = str(f"{bank}{i}")
        pdf_path = pdf_paths[i]
        pdf_password = passwords[i]
        start_date = start_dates[i]
        end_date = end_dates[i]
        isthis_ocr=is_ocr[i]

        logger.info(f"Processing Bank: {bank}, PDF: {pdf_path}")

        try:
            if aiyazs_array_of_array:
                aiyaz_array_of_array = aiyazs_array_of_array[i]
                explicit_lines = list(
                    {coord for item in aiyaz_array_of_array for coord in (item["bounds"]["start"], item["bounds"]["end"])})
                labels = [[entry["index"], entry["column_type"]] for entry in aiyaz_array_of_array]
                if isthis_ocr:
                    dfs[bank], name_dfs[bank], errorz[bank] = extraction_process_only_rectify(bank, pdf_path, pdf_password,
                                                                                            start_date, end_date,
                                                                                            explicit_lines, labels, encoded_pdf=False)
                else:
                    dfs[bank], name_dfs[bank], errorz[bank] = extraction_process_explicit_lines(bank, pdf_path, pdf_password,
                                                                                                    start_date, end_date,
                                                                                                    explicit_lines, labels)

            else:
                dfs[bank], name_dfs[bank], errorz[bank] = extraction_process(bank, pdf_path, pdf_password, start_date,
                                                                            end_date,isthis_ocr,CA_ID)
        except Exception as e:
             logger.error(f"Failed extracting {pdf_path}: {str(e)}")
             errorz[bank] = str(e)
             dfs[bank] = pd.DataFrame() 
        
        
        if errorz[bank]:
             logger.error(f"Error returned from extraction process: {errorz[bank]}")

        logger.info(f"Extracted {bank} bank statement successfully")
      
        pdf_paths_not_extracted["respective_reasons_for_error"].append(errorz[bank])

        if bank not in dfs or dfs[bank].empty:
            logger.warning(f"DataFrame is empty for {pdf_path}")
            pdf_paths_not_extracted["bank_names"].append(re.sub(r"\d+", "", bank))

            try:
                pdf_document = fitz.open(pdf_path)
                if pdf_document.is_encrypted:
                    if not pdf_document.authenticate(pdf_password):
                         logger.error("Incorrect password. Unable to unlock the PDF.")
                    else:
                        temp_path = pdf_path + ".unlocked.pdf"
                        pdf_document.save(temp_path)
                        pdf_document.close()
                        shutil.move(temp_path, pdf_path)
                        logger.info("PDF unlocked and saved successfully in the same path")
            except Exception as e:
                logger.error(f"Error handling PDF unlock: {e}")

            pdf_paths_not_extracted["paths"].append(pdf_path)
            pdf_paths_not_extracted["passwords"].append(pdf_password)
            pdf_paths_not_extracted["start_dates"].append(start_date)
            pdf_paths_not_extracted["end_dates"].append(end_date)
            if bank in name_dfs:
                pdf_paths_not_extracted["respective_list_of_columns"].append(name_dfs[bank])
                del name_dfs[bank]
            else:
                pdf_paths_not_extracted["respective_list_of_columns"].append(None)

            pdf_paths_not_extracted["respective_reasons_for_error"].append(errorz[bank])
            if bank in dfs: del dfs[bank]
            
        i += 1

    if not dfs:
        folder_path = "saved_pdf"
        try:
            shutil.rmtree(folder_path)
            logger.info(f"Removed all contents in '{folder_path}'")
        except Exception as e:
            logger.warning(f"Failed to remove '{folder_path}': {e}")

        
        logger.error("No data extracted from any PDF.")
        return {
                    "sheets_in_json": None,
                    "pdf_paths_not_extracted": pdf_paths_not_extracted,
                    "success_page_number": 0,
                    "missing_months_list": [],
                    "transaction_count": 0,
                }


    else:
        data = []
        for key, value in name_dfs.items():
            bank_name = key
            acc_name = value[0]
            acc_num = value[1]
            if str(acc_num) == "None":
                masked_acc_num = "None"
            else:
                masked_acc_num = "X" * (len(acc_num) - 4) + acc_num[-4:]
            data.append([masked_acc_num, acc_name, bank_name])
            for item in data:
                item[2] = "".join(
                    character for character in item[2] if character.isalpha()
                )

        name_n_num_df = process_name_n_num_df(data)
        list_of_dataframes = list(dfs.values())

        if whole_transaction_sheet is not None:
            list_of_dataframes.append(whole_transaction_sheet)

        # arrange dfs
        try:
            # IMPORTANT: Strip whitespace from columns in all extracted dataframes
            for k, v in dfs.items():
                 if not v.empty:
                    v.columns = v.columns.str.strip()

            initial_df = pd.concat(sort_dataframes_by_date(list_of_dataframes)).fillna("").reset_index(drop=True)
            initial_df = initial_df.drop_duplicates(keep="first")
            
            # Double check cleaning on merged DF
            initial_df.columns = initial_df.columns.str.strip()

            # Ensure Description exists (handle case mismatch)
            col_map = {c.lower(): c for c in initial_df.columns}
            if 'description' in col_map and col_map['description'] != 'Description':
                 initial_df.rename(columns={col_map['description']: 'Description'}, inplace=True)
            
            if 'Description' not in initial_df.columns:
                 logger.error(f"Available Columns: {initial_df.columns.tolist()}")
                 raise KeyError("Description column missing. Extraction may have failed to identify headers correctly.")

            logger.info("Processing categories...")
            df = category_add_ca(initial_df,category_master_data_df)
            
            logger.info("Processing additional methods...")
            new_tran_df = another_method(df)
            
            logger.info("Processing UPI...")
            new_tran_df = Upi(new_tran_df)
            # Count final transactions for analytics
            transaction_count = len(new_tran_df) if new_tran_df is not None else 0


        except Exception as e:
            logger.error(f"Error in data processing/merging: {e}")
            logger.error(traceback.format_exc())
            return {"sheets_in_json": None, "error": str(e), "transaction_count": 0}


        # --- EXCEL SAVING BLOCK ---
        if custom_output_dir and custom_filename_prefix:
            final_filename = f"{custom_filename_prefix}_Analysis.xlsx"
            try:
                save_to_excel(
                                new_tran_df,
                                name_n_num_df,
                                account_number,
                                category_master_data_df,
                                custom_output_dir,
                                final_filename,
                            )

                logger.info(f"Successfully saved Excel to {os.path.join(custom_output_dir, final_filename)}")
            except Exception as e:
                logger.error(f"Failed to save Excel: {e}")
        # -------------------------------------------------

        json_lists_of_df, missing_months_list = returns_json_output_of_all_sheets(new_tran_df, name_n_num_df,category_master_data_df)

        try:
            all_pdf_pages = get_total_pdf_pages(pdf_paths)
            not_extracted_pages = get_total_pdf_pages(pdf_paths_not_extracted['paths'])
            time_saved_pages = all_pdf_pages - not_extracted_pages
        except:
            time_saved_pages = 0

        folder_path = "saved_pdf"
        try:
            shutil.rmtree(folder_path)
        except Exception as e:
            pass

        return {
                    "sheets_in_json": json_lists_of_df,
                    "pdf_paths_not_extracted": pdf_paths_not_extracted,
                    "success_page_number": time_saved_pages,
                    "missing_months_list": missing_months_list,
                    "transaction_count": transaction_count,
                }



# =============================================================================
# AUTOMATION ENTRY POINT
# =============================================================================
if __name__ == "__main__":
    # Configuration
    TARGET_DIR = r"C:\Users\abcom\Desktop\bank_statements_data\left_to_update_data"
    BANK_NAME_DEFAULT = "State Bank of India"
    
    # NOTE: If your PDFs are password protected, provide them here. 
    DEFAULT_PASSWORD = "" 
    
    # --- LOADING CATEGORY DATA FROM JSON ---
    json_path = r"C:\Users\abcom\Desktop\beta_testers_ca-uat\backend\Master_data.json"

    try:
            logger.info(f"Attempting to load categories from: {json_path}")
            with open(json_path, 'r', encoding='utf-8') as f:
                json_data = json.load(f)

            # Take the list under the "category" key
            if "category" in json_data and isinstance(json_data["category"], list):
                CATEGORY_MASTER_DF = pd.DataFrame(json_data["category"])
            else:
                raise ValueError("Master_data.json does not contain a 'category' list")

            # 🔧 Normalize column names
            CATEGORY_MASTER_DF.columns = [c.strip() for c in CATEGORY_MASTER_DF.columns]
            logger.info(f"Category DF columns before normalization: {CATEGORY_MASTER_DF.columns.tolist()}")

            # Map variants to what common_functions.category_add_ca expects
            rename_dict = {}

            # Description is already fine, but keep this defensive:
            col_map = {c.lower(): c for c in CATEGORY_MASTER_DF.columns}
            if "description" in col_map:
                rename_dict[col_map["description"]] = "Description"

            # 💥 THIS is the important one:
            # Your JSON: "Debit_Credit"
            # Function expects: "Debit / Credit"
            if "Debit_Credit" in CATEGORY_MASTER_DF.columns:
                rename_dict["Debit_Credit"] = "Debit / Credit"

            if "category" in col_map:
                rename_dict[col_map["category"]] = "Category"

            if rename_dict:
                CATEGORY_MASTER_DF.rename(columns=rename_dict, inplace=True)

            logger.info(f"Category DF columns after normalization: {CATEGORY_MASTER_DF.columns.tolist()}")

            # Final sanity checks
            for required_col in ["Description", "Debit / Credit", "Category"]:
                if required_col not in CATEGORY_MASTER_DF.columns:
                    raise KeyError(f"Expected '{required_col}' column not found in CATEGORY_MASTER_DF")

            logger.info(f"Successfully loaded {len(CATEGORY_MASTER_DF)} categories.")

    except Exception as e:
        logger.error(f"Error loading Master_data.json: {e}")
        logger.warning(
            "Proceeding with empty category list. Categorization will not work."
        )
        CATEGORY_MASTER_DF = pd.DataFrame(
            columns=["Description", "Debit / Credit", "Category", "Particulars", "Preferences"]
        )

    logger.info(f"Starting automation script. Scanning directory: {TARGET_DIR}")

    if not os.path.exists(TARGET_DIR):
        logger.critical(f"Directory not found: {TARGET_DIR}")
        sys.exit(1)

    # Find all PDF files
    pdf_files = glob.glob(os.path.join(TARGET_DIR, "*.pdf"))
    
    if not pdf_files:
        logger.warning("No PDF files found in the directory.")
    else:
        logger.info(f"Found {len(pdf_files)} PDF files to process.")
        
        
        
    total_pdfs = len(pdf_files)
    success_count = 0
    failure_count = 0

    # For analytics
    metrics = []  # list of dicts per PDF

    failed_dir = os.path.join(TARGET_DIR, "failed_pdfs")
    failed_dir_created = False        
        
        

    for pdf_file in pdf_files:
        file_name = os.path.basename(pdf_file)
        logger.warning(f"[START] {file_name}")

        # Try to get page count for this PDF (for analytics)
        try:
            pages_total = get_total_pdf_pages([pdf_file])
        except Exception as e:
            logger.error(f"Could not get page count for {file_name}: {e}")
            pages_total = None

        start_time = time.perf_counter()

        status = "failed"
        reason = None
        transaction_count = 0
        duration_sec = None
        time_per_page = None

        try:
            current_time_str = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
            report_prefix = f"{os.path.splitext(file_name)[0]}_{current_time_str}"
            
            # This is the report we expect this PDF to create
            expected_excel_path = os.path.join(
                TARGET_DIR,
                f"{report_prefix}_Analysis.xlsx"
            )


            # Construct Arguments
            bank_names = [BANK_NAME_DEFAULT]
            pdf_paths = [pdf_file]
            passwords = [DEFAULT_PASSWORD]

            start_dates = ["01-01-2000"]
            end_dates = [datetime.datetime.now().strftime("%d-%m-%Y")]

            CA_ID = "AUTO_USER"
            progress_data = {}
            is_ocr = [False]

            # Run Extraction
            result = start_extraction_add_pdf(
                bank_names=bank_names,
                pdf_paths=pdf_paths,
                passwords=passwords,
                start_dates=start_dates,
                end_dates=end_dates,
                CA_ID=CA_ID,
                category_master_data_df=CATEGORY_MASTER_DF,
                progress_data=progress_data,
                is_ocr=is_ocr,
                custom_output_dir=TARGET_DIR,
                custom_filename_prefix=report_prefix
            )

            duration_sec = time.perf_counter() - start_time

            excel_exists = os.path.exists(expected_excel_path)

            if result.get("sheets_in_json") or excel_exists:
                # ✅ Treat as success if either the JSON is there OR the Excel exists
                status = "success"
                success_count += 1
                transaction_count = result.get("transaction_count", 0)
                logger.warning(
                    f"[OK]     {file_name} | pages={pages_total} | txns={transaction_count}"
                )
            else:
                status = "failed"
                failure_count += 1
                # Pull reason from result if available
                reason = result.get("error")
                if not reason:
                    # Fallback to pdf_paths_not_extracted reasons
                    reasons = []
                    try:
                        reasons = result.get("pdf_paths_not_extracted", {}).get("respective_reasons_for_error", [])
                    except Exception:
                        reasons = []
                    non_empty = [r for r in reasons if r]
                    reason = "; ".join(set(non_empty)) if non_empty else "Unknown error during extraction"
                logger.error(f"[FAIL]   {file_name} | Reason: {reason}")

                # Move failed PDF to failed_pdfs folder
                if not failed_dir_created:
                    os.makedirs(failed_dir, exist_ok=True)
                    failed_dir_created = True

                dest_path = os.path.join(failed_dir, file_name)
                if os.path.exists(dest_path):
                    base, ext = os.path.splitext(file_name)
                    dest_path = os.path.join(
                        failed_dir,
                        f"{base}_{datetime.datetime.now().strftime('%Y%m%d_%H%M%S')}{ext}",
                    )
                shutil.move(pdf_file, dest_path)
                logger.error(f"Moved failed PDF to: {dest_path}")

        except Exception as e:
            duration_sec = time.perf_counter() - start_time

            # Shorten that huge pandas message
            full_msg = str(e)
            short_msg = full_msg.split("You might want to try:")[0].strip()

            # Check if Excel exists DESPITE the error
            excel_exists = os.path.exists(expected_excel_path)

            if excel_exists:
                # ✅ Excel produced -> treat as success with a warning
                status = "success"
                success_count += 1
                reason = f"Non-critical error after Excel: {short_msg}"
                logger.warning(f"[WARN]   {file_name} | {reason}")
                # We don't know transactions if result never returned, so:
                transaction_count = None  # will be ignored in txn stats
                # DO NOT move the PDF to failed_pdfs
            else:
                # ❌ Real failure: no Excel created
                status = "failed"
                failure_count += 1
                reason = f"CRITICAL FAILURE: {short_msg}"
                logger.critical(f"[CRITICAL] {file_name} | {short_msg}")

            # Move failed PDF to failed_pdfs folder
            if not failed_dir_created:
                os.makedirs(failed_dir, exist_ok=True)
                failed_dir_created = True

            dest_path = os.path.join(failed_dir, file_name)
            if os.path.exists(dest_path):
                base, ext = os.path.splitext(file_name)
                dest_path = os.path.join(
                    failed_dir,
                    f"{base}_{datetime.datetime.now().strftime('%Y%m%d_%H%M%S')}{ext}",
                )
            shutil.move(pdf_file, dest_path)
            logger.error(f"Moved failed PDF to: {dest_path}")

        # Compute time per page if possible
        if duration_sec is not None and pages_total and pages_total > 0:
            time_per_page = duration_sec / pages_total

        metrics.append(
            {
                "file": file_name,
                "status": status,
                "reason": reason,
                "pages": pages_total,
                "transactions": transaction_count,
                "duration_sec": duration_sec,
                "time_per_page": time_per_page,
            }
        )

    # --- SUMMARY & ANALYTICS ---
    if total_pdfs > 0:
        pages_list = [m["pages"] for m in metrics if m["pages"]]
        txn_list = [m["transactions"] for m in metrics if m["transactions"] is not None]
        tpp_list = [m["time_per_page"] for m in metrics if m["time_per_page"]]
        dur_list = [m["duration_sec"] for m in metrics if m["duration_sec"] is not None]

        def safe_stats(values):
            if not values:
                return (0, 0, 0)
            return (
                sum(values) / len(values),  # avg
                min(values),                # min
                max(values),                # max
            )

        # Pages & transactions stats
        avg_pages, min_pages, max_pages = safe_stats(pages_list)
        avg_txn, min_txn, max_txn = safe_stats(txn_list)

        # Time per page stats
        avg_tpp, min_tpp, max_tpp = safe_stats(tpp_list)

        # Time per PDF stats
        avg_dur, min_dur, max_dur = safe_stats(dur_list)

        # Quickest / longest PDFs (total time)
        fastest_pdf = (
            min((m for m in metrics if m["duration_sec"] is not None),
                key=lambda x: x["duration_sec"],
                default=None)
        )
        slowest_pdf = (
            max((m for m in metrics if m["duration_sec"] is not None),
                key=lambda x: x["duration_sec"],
                default=None)
        )

        # Fastest / slowest per page
        fastest_page_pdf = (
            min((m for m in metrics if m["time_per_page"] is not None),
                key=lambda x: x["time_per_page"],
                default=None)
        )
        slowest_page_pdf = (
            max((m for m in metrics if m["time_per_page"] is not None),
                key=lambda x: x["time_per_page"],
                default=None)
        )

        logger.warning("======================================")
        logger.warning("             RUN SUMMARY              ")
        logger.warning("======================================")
        logger.warning(f"Total PDFs      : {total_pdfs}")
        logger.warning(f"Success         : {success_count}")
        logger.warning(f"Failed          : {failure_count}")
        logger.warning("--------------------------------------")

        if pages_list:
            logger.warning(
                f"Pages per PDF   : avg {avg_pages:.2f} | min {min_pages} | max {max_pages}"
            )
        else:
            logger.warning("Pages per PDF   : no data")

        if txn_list:
            logger.warning(
                f"Txns per PDF    : avg {avg_txn:.2f} | min {min_txn} | max {max_txn}"
            )
        else:
            logger.warning("Txns per PDF    : no data")

        if dur_list:
            logger.warning(
                f"Time per PDF    : avg {avg_dur:.2f}s | min {min_dur:.2f}s | max {max_dur:.2f}s"
            )
        else:
            logger.warning("Time per PDF    : no data")

        if tpp_list:
            logger.warning(
                f"Time per page   : avg {avg_tpp:.3f}s | min {min_tpp:.3f}s | max {max_tpp:.3f}s"
            )
        else:
            logger.warning("Time per page   : no data")

        logger.warning("--------------------------------------")

        if fastest_pdf:
            logger.warning(
                f"Fastest PDF     : {fastest_pdf['file']} "
                f"({fastest_pdf['duration_sec']:.2f}s total)"
            )
        if slowest_pdf:
            logger.warning(
                f"Slowest PDF     : {slowest_pdf['file']} "
                f"({slowest_pdf['duration_sec']:.2f}s total)"
            )

        if fastest_page_pdf:
            logger.warning(
                f"Fastest / page  : {fastest_page_pdf['file']} "
                f"({fastest_page_pdf['time_per_page']:.3f}s/page)"
            )
        if slowest_page_pdf:
            logger.warning(
                f"Slowest / page  : {slowest_page_pdf['file']} "
                f"({slowest_page_pdf['time_per_page']:.3f}s/page)"
            )

        failed_any = [m for m in metrics if m["status"] == "failed"]
        if failed_any:
            logger.warning("--------------------------------------")
            logger.warning("Failed files:")
            for m in failed_any:
                logger.warning(f"- {m['file']} | Reason: {m['reason']}")
        logger.warning("======================================")

    logger.info("Automation run completed.")