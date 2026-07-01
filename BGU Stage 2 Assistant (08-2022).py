welcome_str                 = '''
############################################################
#       *******************************************        #
#        [][][][][]   [][][][][]     []      []            #
#         []      []   []            []      []            #
#         []     []    []            []      []            #
#         [][][][]     []  [][][]    []      []            #
#         []     []    []      []    []      []            #
#         []      []   []      []    []      []            #
#         [][][][][]   [][][][][]     [][][][]             #
#       *******************************************        #
#                                                          #
#   SuperTUT Stage-2 Automation program by Shlomi Avidan.  #
#                                                          #
############################################################
'''
print(welcome_str)
error_str                   = "[ERROR]"
success_str                 = "[SUCCESS]"
notification_str            = "[*]"
prompt_str                  = "[#]"


import os
import datetime

print(notification_str, "Checking for dependencies...")
try:
    from openpyxl import load_workbook
    from openpyxl.utils import get_column_letter
    print(success_str, "Imported OPENPYXL dependencies successfully.")
except:
    print(error_str, "Module OPENPYXL not found. Attempting to run pip install openpyxl in order to install...")
    import subprocess
    import sys
    subprocess.check_call([sys.executable, "-m", "pip", "install", "openpyxl"])
    try:
        print(success_str, "OPENPYXL dependency installed successfully. Running program...")
        from openpyxl import load_workbook
        from openpyxl.utils import get_column_letter
    except:
        try:
            with open("install.bat", 'w') as f:
                f.write("pip install openpyxl")
            print(error_str, "Failed to install module OPENPYXL. Please install manually by running the newly created 'install.bat'.")
            exit()
        except:
            print(error_str, "Failed to install module OPENPYXL. Please install manually by running 'pip install openpyxl' through CMD / Powershell / Terminal.")
            exit()

stage1_keyword              = "Stage1"
stage2_keyword              = "Stage2"
xlsx_extension              = ".xlsx"
charge_to_assoc_col_num     = 1
charge_to_bgu_col_num       = 2
net_to_bgu_col_num          = 3
remain_with_assoc_col_num   = 4
associate_transfer_col_num  = 6
gift_id_col_num             = 10
stage_col_num               = 11
amount_col_num              = 16
payment_date_col_num        = 20
        
def date_check(cell):
    cell.number_format = "DD/MM/YYYY"
    if type(cell.value) == datetime.datetime:
        cell.value = cell.value.date()

def locate_header(header_name, row_num, worksheet):
    flag = True
    for row in worksheet.iter_rows(min_row=row_num, max_col=200, max_row=row_num):
        for cell in row:
            if cell.value is None:
                continue
            if(str(header_name).strip().lower() == str(cell.value).strip().lower()):
                print(success_str, "Located", header_name, "at column", str(get_column_letter(cell.column)))
                return cell
            if(str(header_name).strip().lower() in str(cell.value).strip().lower()):
                print(success_str, "Located", header_name, "at column", str(get_column_letter(cell.column)))
                return cell

def main():
    files_list = os.listdir(".")
    stage1_filename = stage2_filename = None
    
    # Make sure all files are ready for the processing
    print(notification_str,"Please note this program does not work with CSV files!")
    print(notification_str,"Locating Stage2 file", "...")
    for file_name in files_list:
        if not xlsx_extension in file_name.lower():
            continue
        if stage2_keyword.lower() in file_name.lower():
            stage2_filename = file_name
        elif stage1_keyword.lower() in file_name.lower():
            stage1_filename = file_name
                
    if stage2_filename is None:
        print(error_str, "Failed to locate Stage2 report. Please make sure you put it in the same folder as this program and re-run!")
    # Process file
    print(notification_str,"Processing file", stage2_filename, "...")
    stage2_workbook = load_workbook(stage2_filename, read_only=False, data_only=True, keep_vba=False)
    stage2_worksheet = stage2_workbook.active #stage2_worksheet = stage2_workbook[stage2_keyword]
    stage2_new_filename = '_'.join(stage2_worksheet.cell(row=2, column=associate_transfer_col_num-1).value.split('-')).replace("/","_").replace("_Receipts","") + "_Stage 2" + xlsx_extension
    
    # Check if we can even start writing to the new file
    try:
        stage2_workbook.save(filename = stage2_new_filename)
    except:
        print(error_str, "Failed to open Stage2 destination file with write-mode.")
        print(error_str, "Please verify the file", stage2_new_filename, "is not open on your PC and re-run this program!")
        stage2_workbook.close()
        input("--- Press any key to exit. ---")
        return False
    
    # Get important field values
    associate_transfer_id = str(input("{0} Please enter a valid SalesForce ID for the Associate Transfer object: ".format(prompt_str)))
    payment_date = str(input("{0} Please enter a valid Payment Date for the transfer: ".format(prompt_str)))
    
    # Clean some stuff
    for merge in list(stage2_worksheet.merged_cells):
        stage2_worksheet.unmerge_cells(range_string=str(merge))
    for row in stage2_worksheet.iter_rows():
        for cell in row:
            cell.style = 'Normal'
            if cell.value and (type(cell.value) is str):
                cell.value = cell.value.strip()
    stage2_worksheet.sheet_view.showGridLines = True
    
    try:    
        if stage1_filename:
            print(notification_str, "Stage 1 file found:", stage1_filename, "loading workbook & worksheet", "...")
            try:
                stage1_workbook = load_workbook(stage1_filename, read_only=True, data_only=True)
                stage1_worksheet = stage1_workbook.active
            except Exception as e:
                print(error_str, "Failed to load Stage1 file.")
            print(notification_str, "Loading headers for Charge to Associate field VLookup", "...")
            file_path = os.path.abspath(".")
            stage1_gift_col = stage1_charge_col = None
            for header in ("DR Number" , "Payment Number", "Gift ID", "GIFT_ID"):
                cell = locate_header(header, 1, stage1_worksheet)
                if cell is None:
                    continue
                stage1_gift_col = cell.column
                break
                
            for header in ("Charge to Assoc", "charge to associate", "charge_to_assoc", "charge_to_associate", "% to assoc", "% to associate", "% To AABGU"):
                cell = locate_header(header, 1, stage1_worksheet)
                if cell is None:
                    continue
                stage1_charge_col = cell.column
                break
                
            if stage1_gift_col is None or stage1_charge_col is None:
                print(error_str, "Failed to locate headers from Stage1 file.")
                raise
            else:
                print(success_str, "Loaded headers for VLookup from Stage1 file.")
                print(notification_str, "Compiling Charge-GiftID dictionary, this might take a while",'...')
                charge_dict = dict()
                j=1
                while True:
                    j+=1
                    if(j % 50 == 0):
                        print(notification_str, "Still working on it, do not close me yet", "...")
                    charge_cell = stage1_worksheet.cell(row=j, column=stage1_charge_col)
                    gift_cell = stage1_worksheet.cell(row=j, column=stage1_gift_col)
                    if charge_cell.value is None:
                        break
                    try:
                        charge_dict[str(stage1_worksheet.cell(row=j, column=stage1_gift_col).value)] = stage1_worksheet.cell(row=j, column=stage1_charge_col).value
                    except:
                        continue
                print(success_str, "Dictionary compiled.")
        else:
            print(error_str, "Stage 1 file was not found.")
            raise
    except Exception as e:
        print(notification_str, "Processing file using placeholder formula for Charge to Associate field.")
        gift_id_range   = "MANUALLY_SELECT_GIFT_ID_RANGE"
        charge_range    = "MANUALLY_SELECT_CHARGE_TO_ASSOC_RANGE"
    
    i=1
    while True:
        i+=1
        stage_cell               = stage2_worksheet.cell(row=i, column=stage_col_num)
        if stage_cell.value is None: # EOF
            print(success_str, "Finished processing", i-2, "records.")
            break
        
        charge_to_assoc_cell     = stage2_worksheet.cell(row=i, column=charge_to_assoc_col_num)
        charge_to_bgu_cell       = stage2_worksheet.cell(row=i, column=charge_to_bgu_col_num)
        net_to_bgu_cell          = stage2_worksheet.cell(row=i, column=net_to_bgu_col_num)
        remain_with_assoc_cell   = stage2_worksheet.cell(row=i, column=remain_with_assoc_col_num)
        associate_transfer_cell  = stage2_worksheet.cell(row=i, column=associate_transfer_col_num)
        gift_id_cell             = stage2_worksheet.cell(row=i, column=gift_id_col_num)
        amount_cell              = stage2_worksheet.cell(row=i, column=amount_col_num)
        payment_date_cell        = stage2_worksheet.cell(row=i, column=payment_date_col_num)
        
        stage_cell.value = "Posted"
        associate_transfer_cell.value = associate_transfer_id
        payment_date_cell.value = payment_date
        try:
            date_check(payment_date_cell)
        except:
            pass
        amount_cell.value = round(float(amount_cell.value),2)
        charge_to_bgu_cell.value = "=1-${ASSOC_CHARGE}{ROW}".format(ROW=i, ASSOC_CHARGE=get_column_letter(charge_to_assoc_col_num))
        net_to_bgu_cell.value = "=${BGU_CHARGE}{ROW}*${AMOUNT}{ROW}".format(ROW=i, BGU_CHARGE=get_column_letter(charge_to_bgu_col_num), AMOUNT=get_column_letter(amount_col_num))
        remain_with_assoc_cell.value = "=${ASSOC_CHARGE}{ROW}=1".format(ROW=i, ASSOC_CHARGE=get_column_letter(charge_to_assoc_col_num))
        if stage1_filename is None:
            charge_to_assoc_val = "=_xlfn.VLOOKUP(TRUE,_xlfn.CHOOSE({{1,2}},_xlfn.EXACT(${GIFT_ID}{ROW},{GIFT_ID_RANGE}),{CHARGE_RANGE}),2,0)".format(ROW=i, GIFT_ID=get_column_letter(gift_id_col_num), GIFT_ID_RANGE=gift_id_range, CHARGE_RANGE=charge_range)
        else:
            try:
                charge_to_assoc_val = charge_dict[str(gift_id_cell.value)]
            except:
                pass
        charge_to_assoc_cell.value = charge_to_assoc_val
        if gift_id_cell.value is not None and isinstance(gift_id_cell.value, str):
            try:
                gift_id_cell.value = int(gift_id_cell.value)
            except:
                pass
        charge_to_assoc_cell.number_format  = "0.00"
        charge_to_bgu_cell.number_format    = "0.00"
        net_to_bgu_cell.number_format       = "0.00"
        amount_cell.number_format           = "0.00"
        
    # Save the new file
    try:
        stage2_workbook.save(filename = stage2_new_filename)
        print(success_str, "Processing of file", stage2_new_filename, "is done! Please do check the file for any mistakes.")
    except:
        print(error_str, "Failed to open Stage2 destination file with write-mode.")
        print(error_str, "Please verify the file", stage2_new_filename, "is not open on your PC and re-run this program!")
    finally:
        stage2_workbook.close()
        input("--- Press any key to exit. ---")
        return True
    
main()
