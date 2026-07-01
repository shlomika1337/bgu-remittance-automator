import datetime
import os

os.system("mode con cols=150 lines=50")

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
#   SuperTUT Stage-1 Automation program by Shlomi Avidan.  #
#                                                          #
############################################################
'''
error_str                   = "[ERROR] "
failure_str                 = "[X] "
success_str                 = "[SUCCESS] "
notification_str            = "[*] "
prompt_str                  = "[#] "
warning_str                 = "[!!!] "

now = datetime.datetime.now().strftime("%d-%m-%Y_%H-%M-%S")
log_str = "*** LOG START *** " + now + " ***"
log_file_name = "BGU Stage1 Automator_Log-file_" + now + ".txt"
debug_flag = True

while True:
    try:
        with open(log_file_name, 'w') as f:
            pass
        break
    except:
        print("*** Please close the file " + log_file_name + " which is open on your computer. Press any key to try again. ***")
        input()

def debug_print(string):
    global log_str
    if debug_flag:
        print(str(string))
        log_str += str(string) + "\n"

debug_print(welcome_str)

def import_pyxl():
    from openpyxl import load_workbook
    from openpyxl.utils import get_column_letter
    from openpyxl.styles import Color, PatternFill, Font, Border
    from openpyxl.formatting.formatting import ConditionalFormattingList
    from openpyxl.worksheet.views import Pane
    from openpyxl.worksheet.views import Selection

debug_print(notification_str + "Checking for dependencies...")
try:
    from openpyxl import load_workbook
    from openpyxl.utils import get_column_letter
    from openpyxl.styles import Color, PatternFill, Font, Border
    from openpyxl.formatting.formatting import ConditionalFormattingList
    from openpyxl.worksheet.views import Pane
    from openpyxl.worksheet.views import Selection
    debug_print(success_str + "Imported OPENPYXL dependencies successfully.")
except:
    debug_print(error_str + "Module OPENPYXL not found. Attempting to run pip install openpyxl in order to install...")
    import subprocess
    import sys
    subprocess.check_call([sys.executable, "-m", "pip", "install", "openpyxl"])
    try:
        debug_print(success_str + "OPENPYXL dependency installed successfully. Running program...")
        from openpyxl import load_workbook
        from openpyxl.utils import get_column_letter
        from openpyxl.styles import Color, PatternFill, Font, Border
        from openpyxl.formatting.formatting import ConditionalFormattingList
        from openpyxl.worksheet.views import Pane
        from openpyxl.worksheet.views import Selection
    except:
        try:
            with open("install.bat", 'w') as f:
                f.write("pip install openpyxl")
            debug_print(error_str + "Failed to install module OPENPYXL. Please install manually by running the newly created 'install.bat'.")
            exit()
        except:
            debug_print(error_str + "Failed to install module OPENPYXL. Please install manually by running 'pip install openpyxl' through CMD / Powershell / Terminal.")
            exit()
        
        

cabgu_gift_detail_keyword = "Remittance"
aabgu_gift_detail_keyword = "Gift Detail"
aabgu_pledge_detail_keyword = "Pledge Detail"
proposed_keyword = "Proposed"
softcredit_keyword = "Soft Credit"
ASSOC_TYPE_CABGU = "CABGU"
ASSOC_TYPE_AABGU = "AABGU"
glink_headername = "Gift ID"
gift_narrative_max_length = 255
aabgu_anon_assoc_id = 1365
aabgu_anon_bgu_id = 1623
header_file_default_txt = '''assoc_file_name = File Name
country = Country
currency = Currency
gift_id = DR Number , Payment Number, GIFT_ID , Gift ID
assoc_charge = Charge to Assoc, charge to associate, charge_to_assoc, charge_to_associate, % to assoc, % to associate, % To AABGU
date = Date of Gift , Gift Date , GIFT_DATE, Payment Date
sf_id = SF_ID
sf_lastname = SF_LASTNAME
sf_check = SF_CHECK
assoc_id = Donor ID,DONOR_ID,DONORID
bgu_id = BGU_ID,BGU Donor ID,BGUID,bgu_id
first_name = First Name,first_name
last_name = Last Name,last_name
donor_type = DONOR_TYPE_DESCR,Donor Type,donor_type
amount = Amount,Gift Amount,Payment Amount
is_pledge = Pledge Payment
gau_id = Fund ID,GAU_ID
gau_name = Fund Name,GL_CODE_DESCR,Fund Names
fund_id = GL_CODE,Fund Codes
address_type = Address_type,Address Type,address_type
address = Billing Street,Address (ADDRESS),Address
address2 = Address2,Address 2
city = Billing City, city,City (CITY)
state = Billing State/Province, Prov,state
zip = Billing Zip/Postal Code,Postal Code,zip
email = EMail (EMAIL),EMail,mail,email
home_phone = Household Phone, Home Phone,Home,home_phone
mobile_phone = Mobile Phone,Mobile,mobile_phone
automator_notes = automator_notes
glink_check = glink_check
gift_narrative = Description, GIFT_NARRATIVE, Notes
gift_narrative_length = narrative_len
account_name = Account Name
record_type = Record Type
glink = Gift ID, GIFT_ID, Payment Number'''

file_headers_filename = "BGU Stage1 Automator - Headers Dictionary (editable).txt"
proper_donor_types = ("individual", "foundation", "organization")
#problematic_headers = ["donor_type_descr", "gl_code_descr"]
problematic_narrative_words = ["sponsorship", "not a donation", "estate", "not donation", "foundation", "via", "online"]
filename_list = ("Contacts_BGUID","Contacts_ASSOCIATEID","Accounts_BGUID","Accounts_ASSOCIATEID","GAUs in System + ID")
redFill = PatternFill(start_color='00FF0000',end_color='00FF0000',fill_type='solid')
greenFill = PatternFill(start_color='0000FF00',end_color='0000FF00',fill_type='solid')
yellowFill = PatternFill(start_color='00FFFF00',end_color='00FFFF00',fill_type='solid')
blueFill = PatternFill(start_color='0000CCFF',end_color='0000CCFF',fill_type='solid')

def locate_sheet(sheet_name, workbook):
    for i in range(0,len(workbook.sheetnames)):
        if sheet_name.lower() in workbook.sheetnames[i].lower():
            debug_print(success_str + "Found Worksheet: " + sheet_name)
            return workbook.sheetnames[i]
    debug_print(error_str + "Failed to locate " + sheet_name)

def locate_header(header_name, row_num, worksheet):
    debug_print(notification_str + "Locating " + header_name)
    flag = True
    for row in worksheet.iter_rows(min_row=row_num, max_col=200, max_row=row_num):
        for cell in row:
            if cell.value is None:
                continue
            if "automator" in str(cell.value).lower() and "automator" not in str(header_name).lower():
                continue
            if ("descr" in str(cell.value).strip().lower() and "descr" not in str(header_name).strip().lower())\
            or ("descr" not in str(cell.value).strip().lower() and "descr" in str(header_name).strip().lower())\
            or ("2" in str(cell.value).strip().lower() and "2" not in str(header_name).strip().lower())\
            or ("2" not in str(cell.value).strip().lower() and "2" in str(header_name).strip().lower())\
            or ("type" in str(cell.value).strip().lower() and "type" not in str(header_name).strip().lower())\
            or ("type" not in str(cell.value).strip().lower() and "type" in str(header_name).strip().lower()):
                continue
            if(str(header_name).strip().lower() == str(cell.value).strip().lower()):
                debug_print(success_str + "Located " + header_name + " at " + str(cell))
                return cell
            if(str(header_name).strip().lower() in str(cell.value).strip().lower()):
                debug_print(success_str + "Located " + header_name + " at " + str(cell))
                return cell
    debug_print(failure_str + "Failed to locate " + header_name)
    
def get_header_row(worksheet):
    debug_print(notification_str + "Getting header row...")
    for i in range(1,8):
        if (locate_header("DR", i, worksheet) is not None or locate_header("GIFT", i, worksheet) is not None):
            debug_print(success_str + "Header row is at row " + str(i))
            return i
    debug_print(failure_str + "Failed to find header row.")
    
def get_row_maxcol(worksheet, row_num):
    debug_print(notification_str + "Getting row " + str(row_num) + " max column...")
    row = worksheet[row_num]
    counter = 0
    for cell in row:
        if cell.value is None or cell.value == " ":
                break
        counter += 1
    debug_print(success_str + "Max column is at " + str(counter))
    return counter
    
def get_col_maxrow(worksheet, col_num, header_row):
    debug_print(notification_str + "Getting maxrow for column " + str(col_num))
    counter = 1
    for row in worksheet.iter_rows(min_row=header_row, min_col=col_num ,max_col=col_num, max_row=header_row+999):
        cell = row[0]
        if cell.value is None or cell.value == " ":
            break
        counter+=1
    debug_print(success_str + "Maxrow is " + str(counter))
    return counter

def phone_check_condition(cell):
    return (('-' not in str(cell.value)) or 
            (len(str(cell.value)) != 14 and len(str(cell.value)) != 12) or
            ('(' in str(cell.value) and ')' not in str(cell.value)) or
            (')' in str(cell.value) and '(' not in str(cell.value)) or
            ('(' in str(cell.value) and ' ' not in str(cell.value)) or
            (')' in str(cell.value) and ' ' not in str(cell.value)))

def generate_receipts_name(file, assoc_type):
    debug_print(notification_str + "Generating receipts file name...")
    month_num, year, transfer_num = "", "", ""
    replacements = ("Detailed Grant Report","Monthly Remittance Report","GIFT","_"," ", "Stage1", ".xlsx")
    for word in replacements:
        file = file.replace(word, "")
    print(file)
    if assoc_type == ASSOC_TYPE_CABGU:
        months = ('January', 'February', 'March', 'April', 'May',
            'June', 'July', 'August', 'September',
            'October', 'November', 'December')
        for i in range(len(months)):
            if i+1 < 10:
                file = file.replace(months[i], "0" + str(i+1))
            else:
                file = file.replace(months[i], str(i+1))
        transfer_num = "-" + str(file)[1:4]
        month_num = str(file)[4:6]
        year = str(file)[6:10]
    elif assoc_type == ASSOC_TYPE_AABGU:
        year = str(file)[2:6]
        month_num = str(file)[6:8]
    receipts_file_name_result = str(assoc_type + "-" + month_num + "/" + year + "-Receipts" + transfer_num)
    debug_print(success_str + "Receipts file name: " + receipts_file_name_result)
    return receipts_file_name_result

def gift_id_duplicate_check(worksheet, gift_id_col, maxrow):
    for i in range(2, maxrow):
        for j in range(i, maxrow):
            if i != j:
                cell_a = worksheet.cell(row=i, column=gift_id_col)
                cell_b = worksheet.cell(row=j, column=gift_id_col)

                if str(cell_a.value) == str(cell_b.value):
                    cell_a.value = str(cell_a.value) + 'A'
                    cell_b.value = str(cell_b.value) + 'B'
                    cell_a.fill = greenFill
                    cell_b.fill = greenFill

def email_check(email):
    actions = list()
    if email.value is not None:
        email.value = str(''.join(ch for ch in email.value if 32<ord(ch)<127))
        if email.value is None or not email.value.isalnum():
            return actions
        if ('.' not in email.value or '@' not in email.value):
            actions.append("NOTICE - problematic E-mail: " + str(email.value))
            email.fill = redFill
    return actions

def zipcode_loop(zip_str, maxlen):
    if len(zip_str) > maxlen:
        return
    else:
        while len(zip_str) < maxlen:
            zip_str = "0" + zip_str
    return zip_str

def zipcode_check(zip_cell):
    actions = list()
    if 'xx' in str(zip_cell.value).lower():
        actions.append("Changed zip code from " + zip_cell.value + " to blank")
        zip_cell.value = None
        return actions
        
    if zip_cell.value is not None:
        zip_cell.value = str(zip_cell.value)
        if zip_cell.value.isnumeric() or "-" in zip_cell.value:
            tmp_zip_list = zip_cell.value.split("-")
            if len(tmp_zip_list) > 2:
                actions.append("NOTICE - Found problematic zip code: " + zip_cell.value)
                zip_cell.fill = redFill
            else:
                fixed_zip = zipcode_loop(tmp_zip_list[0], 5)
                fixed_zip_2 = ""
                if fixed_zip is None:
                    actions.append("NOTICE - Found problematic zip code: " + zip_cell.value)
                    zip_cell.fill = redFill
                elif len(tmp_zip_list) == 2:
                    fixed_zip_2 = "-" + zipcode_loop(tmp_zip_list[1], 4)
                    if fixed_zip_2 is None:
                        actions.append("NOTICE - Found problematic zip code: " + zip_cell.value)
                        zip_cell.fill = redFill
                    elif len(tmp_zip_list[1])+1 < len(fixed_zip_2):
                        #actions.append("Fixed zip code from " + zip_cell.value)
                        zip_cell.value = fixed_zip + fixed_zip_2
                        zip_cell.fill = greenFill
                if len(tmp_zip_list[0]) < len(fixed_zip):
                    #actions.append("Fixed zip code from " + zip_cell.value)
                    zip_cell.value = fixed_zip + fixed_zip_2
                    zip_cell.fill = greenFill
                
        elif ' ' not in zip_cell.value and len(zip_cell.value) != 6:
            actions.append("NOTICE - problematic zip code: " + zip_cell.value)
            zip_cell.fill = redFill
        elif ' ' not in zip_cell.value:
            #actions.append("Fixed zip code from " + zip_cell.value)
            zip_cell.value = zip_cell.value[:3] + " " + zip_cell.value[3:6]
            zip_cell.fill = greenFill
            if len(zip_cell.value) != 7:
                actions.append("NOTICE - New zip code is still problematic: " + zip_cell.value)
                zip_cell.fill = redFill
    return actions

def phone_action(phone, phone_name, actions):
    if phone.value is not None and len(phone.value):
        phone.value = str(phone.value).strip()
        if len(str(phone.value)) == 10 and str(phone.value).isnumeric():
            #actions.append("Fixed mobile phone from " + str(phone.value))
            phone.fill = greenFill
            phone.value = str(phone.value)[:3] + "-" + str(phone.value)[3:6] + "-" + str(phone.value)[6::]
        if len(str(phone.value)) == 12:
            phone.value = phone.value.replace(" ","-")
        if phone_check_condition(phone):
            actions.append("NOTICE - problematic " + phone_name + ": " + str(phone.value))
            phone.fill = redFill

def phone_check(home_phone, mobile_phone, assoc_type):
    actions = list()
    if mobile_phone is not None and home_phone.value is not None:
        if home_phone.value == mobile_phone.value and home_phone.value is not None:
            actions.append("Found matching mobile_phone & home_phone - Changed home_phone to blank")
            home_phone.value = None
            home_phone.fill = greenFill
    phone_action(mobile_phone, "Mobile Phone", actions)
    phone_action(home_phone, "Home Phone", actions)
    return actions

def donor_id_check(bgu_id, assoc_id, assoc_type):
    actions = list()
    
    if bgu_id.value == 0 or bgu_id.value == str(0):
        #actions.append("Changed BGU_ID from 0 to blank")
        bgu_id.value = None
        bgu_id.fill = greenFill
    if assoc_id.value == 0 or assoc_id.value == str(0) or assoc_id.value is None:
        actions.append("CRITICAL - ASSOC_ID is either blank or 0")
        assoc_id.fill = redFill
    elif bgu_id.value == assoc_id.value:
        actions.append("CRITICAL - BGU_ID & ASSOC_ID have matching values")
        bgu_id.fill = redFill
        assoc_id.fill = redFill
    elif (assoc_type == ASSOC_TYPE_AABGU and (assoc_id.value == aabgu_anon_assoc_id or assoc_id.value == str(aabgu_anon_assoc_id))):
        if bgu_id.value != aabgu_anon_bgu_id and bgu_id.value != str(aabgu_anon_bgu_id):
            actions.append("Found anonymous donation, changed BGU_ID to " + str(aabgu_anon_bgu_id))
            bgu_id.value = aabgu_anon_bgu_id
            bgu_id.fill = greenFill
    elif assoc_type == ASSOC_TYPE_CABGU:
        # Check if implementation is required
        pass
    return actions

def donor_type_check(donor_type, donor_type_short, assoc_type, last_name=None):
    actions = list()
    if donor_type.value is None or donor_type.value == "" or donor_type.value == " ":
        if last_name.value is None or last_name.value == "" or last_name.value == " ":
            donor_type.value = "Organization"
        else:
            donor_type.value = "Individual"
    elif donor_type.value.lower() == "company" or donor_type.value.lower() == "corporation":
        actions.append("Changed donor_type from " + str(donor_type.value) + " to Organization (OR)")
        donor_type.value = "Organization"
        donor_type.fill = greenFill
        if donor_type_short:
            donor_type_short.value = "OR"
            donor_type_short.fill = greenFill
    elif donor_type.value.lower() == "dual" or donor_type.value.lower() == "estate":
        actions.append("Changed donor_type from " + str(donor_type.value) + " to Individual (IN)")
        donor_type.value = "Individual"
        donor_type.fill = greenFill
        if donor_type_short:
            donor_type_short.value = "IN"
            donor_type_short.fill = greenFill
    elif last_name is not None and "foundation" in last_name.value.lower() and "foundation" not in donor_type.value.lower():
        actions.append("Changed donor_type from " + str(donor_type.value) + " to Foundation (FN)")
        donor_type.value = "Foundation"
        donor_type.fill = greenFill
        if donor_type_short:
            donor_type_short.value = "FN"
            donor_type_short.fill = greenFill
    elif donor_type.value.lower() not in proper_donor_types:
        actions.append("WARNING - donor_type requires further attention: " + str(donor_type.value))
        donor_type.fill = redFill
    return actions

def address_type_check(address, address_type, donor_type):
    actions = list()
    if (
    address_type.value is None or (address_type.value.lower() != "home" and address_type.value.lower() != "work")
    ):
        if donor_type.value.lower() == "individual":
            if address_type.value is not None:
                actions.append("Changed address_type from " + str(address_type.value) + " to Home")
            address_type.value = "Home"
            address_type.fill = greenFill
        else:
            if address_type.value is not None:
                actions.append("Changed address_type from " + str(address_type.value) + " to Work")
            address_type.value = "Work"
            address_type.fill = greenFill
    elif address_type.value is not None and address.value is None:
            actions.append("Changed address_type from " + str(address_type.value) + " to blank")
            address_type.value = None
            address_type.fill = greenFill
    return actions

def update_notes_cell(cell, action_list):
    for action in action_list:
        if cell.value:
            cell.value += action + " ; "
        else:
            cell.value = action + " ; "

def gift_date_check(cell, month):
    actions = list()
    cell.number_format = "DD/MM/YYYY"
    if type(cell.value) == datetime.datetime:
        cell.value = cell.value.date()
        #print(cell.value,type(cell.value))
    if type(cell.value) == datetime.date:
        month = int(month)
        if cell.value.month == month:
            return actions
        if cell.value.month != month and cell.value.day == month:
            #actions.append("Fixed gift date cell")
            cell.value = datetime.date(cell.value.year, cell.value.day, cell.value.month)
            cell.fill = greenFill
    elif type(cell.value) == str:
        for delimiter in ['-', '/', '\\', '.']:
            if len(cell.value.split(delimiter)) < 3:
                continue
            if cell.value.split(delimiter)[1] == month:
                return actions
            if cell.value.split(delimiter)[1] != month and cell.value.split(delimiter)[0] == month:
                try:
                    cell.value = "" + cell.value.split(delimiter)[1] + "/" + cell.value.split(delimiter)[0] + "/" + cell.value.split(delimiter)[2]
                    #actions.append("Fixed gift date cell")
                    cell.fill = greenFill
                except:
                    actions.append("CRITICAL - Found problematic date cell")
                    cell.fill = redFill
                finally:
                    return actions
    actions.append("CRITICAL - problematic date cell")
    cell.fill = redFill
    return actions

def old_update_soft_credit(header_dict, gift_worksheet, sc_worksheet, maxrow):
    sc_maxrow = get_col_maxrow(sc_worksheet, 1, 1)
    assoc_id_col = header_dict['assoc_id'].column
    gift_id_col = header_dict['gift_id'].column
    glink_col = header_dict['sc_glink'].column
    donor_type_col = header_dict['donor_type'].column
    automator_notes_col = header_dict['automator_notes'].column
    for i in range(2, maxrow):
        for j in range(2, sc_maxrow):
            if sc_worksheet.cell(row=j, column=glink_col).value is None or gift_worksheet.cell(row=i, column=gift_id_col).value is None:
                continue
            if str(gift_worksheet.cell(row=i, column=gift_id_col).value).strip() == str(sc_worksheet.cell(row=j, column=glink_col).value).strip():
                debug_print(notification_str + "Updating Soft-Credit for GIFT row {0}, with SC row {1}.".format(str(i),str(j)))
                result_str = ""
                for h in range(0, 5):
                    if h < 2:
                        value_type = int
                    else:
                        value_type = str
                    temp_cell = gift_worksheet.cell(row=i, column=assoc_id_col+h)
                    result_str += "; {0} -> {1}".format(str(temp_cell.value), str(sc_worksheet.cell(row=j, column=h+1).value))
                    if (sc_worksheet.cell(row=j, column=h+1).value is None 
                    or sc_worksheet.cell(row=j, column=h+1).value == 0 
                    or sc_worksheet.cell(row=j, column=h+1).value == "0"
                    or sc_worksheet.cell(row=j, column=h+1).value == " "):
                        temp_cell.value = ""
                    else:
                        temp_cell.value = value_type(sc_worksheet.cell(row=j, column=h+1).value)
                    temp_cell.fill = blueFill
                debug_print(notification_str + result_str)
                gift_worksheet.cell(row=i, column=donor_type_col + 0).value = "Individual"
                gift_worksheet.cell(row=i, column=donor_type_col + 0).fill = blueFill
                gift_worksheet.cell(row=i, column=donor_type_col + 1).value = "IN"
                gift_worksheet.cell(row=i, column=donor_type_col + 1).fill = blueFill
                update_notes_cell(gift_worksheet.cell(row=i, column=automator_notes_col), ["Updated SC & donor_type (Individual / IN)"])
    debug_print("--------------------------------------")

def update_soft_credit(header_dict, gift_worksheet, sc_worksheet, maxrow):
    sc_maxrow = get_col_maxrow(sc_worksheet, 1, 1)
    assoc_id_col = header_dict['assoc_id'].column
    gift_id_col = header_dict['glink'].column
    glink_col = header_dict['sc_glink'].column
    donor_type_col = header_dict['donor_type'].column
    automator_notes_col = header_dict['automator_notes'].column
    debug_print(notification_str + "Updating Soft Credits")
    debug_print("---------- Soft Credits ----------")
    
    try:
        # JULY 2022 FIELDS
        sc_assoc_id_col = locate_header("Account: Donor ID", 1, sc_worksheet).column
        sc_name_col = locate_header("Account: Account Name", 1, sc_worksheet).column
        account_name_col = header_dict['account_name'].column
        ###
    except:
        debug_print(failure_str + "Failed to find new headers, using old Soft Credit function...")
        try:
            old_update_soft_credit(header_dict, gift_worksheet, sc_worksheet, maxrow)
        except:
            debug_print("Failed to perform Soft Credit update, continuing...")
        finally:
            return
    for i in range(2, maxrow):
        for j in range(2, sc_maxrow):
            if sc_worksheet.cell(row=j, column=glink_col).value is None or gift_worksheet.cell(row=i, column=gift_id_col).value is None:
                continue
            if str(gift_worksheet.cell(row=i, column=gift_id_col).value).strip() == str(sc_worksheet.cell(row=j, column=glink_col).value).strip():
                debug_print(notification_str + "Updating Soft-Credit for GIFT row {0}, with SC row {1}.".format(str(i),str(j)))
                sc_assoc_id = sc_worksheet.cell(row=j, column=sc_assoc_id_col)
                sc_name = sc_worksheet.cell(row=j, column=sc_name_col)
                debug_print("; {0} -> {1}".format(str(gift_worksheet.cell(row=i, column=assoc_id_col).value), str(sc_assoc_id.value)))
                debug_print("; {0} -> {1}".format(str(gift_worksheet.cell(row=i, column=donor_type_col).value), "Individual"))
                debug_print("; {0} -> {1}".format(str(gift_worksheet.cell(row=i, column=account_name_col).value), str(sc_name.value)))
                gift_worksheet.cell(row=i, column=assoc_id_col).value = sc_assoc_id.value
                gift_worksheet.cell(row=i, column=assoc_id_col).fill = blueFill
                gift_worksheet.cell(row=i, column=donor_type_col).value = "Individual"
                gift_worksheet.cell(row=i, column=donor_type_col).fill = blueFill
                gift_worksheet.cell(row=i, column=account_name_col).value = sc_name.value
                gift_worksheet.cell(row=i, column=account_name_col).fill = blueFill
                update_notes_cell(gift_worksheet.cell(row=i, column=automator_notes_col), ["Updated SC & donor_type (Individual / IN)"])
    debug_print("--------------------------------------")
    
def narrative_check(gift_narrative, associate):
    actions = list()
    if len(str(gift_narrative.value)) > 0 and associate == ASSOC_TYPE_CABGU:
        actions.append("NOTICE - CABGU notes found, please verify that this contact exists in the system.")
    if len(str(gift_narrative.value)) > gift_narrative_max_length:
        actions.append("CRITICAL - Gift narrative length exceeded: " + str(len(str(gift_narrative.value))) + "/255")
        gift_narrative.fill = redFill
    for keyword in problematic_narrative_words:
        if keyword.lower() in str(gift_narrative.value).lower():
            actions.append("NOTICE - '" + keyword + "' keyword in GIFT_NARRATIVE, please double-check this donation's narrative.")
            gift_narrative.fill = redFill
    return actions

def last_name_check(last_name, assoc_type, account_name=None):
    actions = list()
    if last_name.value is None or str(last_name.value) == "" or type(last_name.value) is not str:
        if assoc_type != ASSOC_TYPE_AABGU or account_name is None or account_name.value is None:
            actions.append("CRITICAL - empty last_name entry, please verify the reason for this")
            last_name.fill = redFill
        else:
            actions.append("Fixed empty last name using account name.")
            last_name.value = account_name.value
            last_name.fill = greenFill
    elif str(last_name.value).lower().strip() == "anon":
        actions.append("Changed last_name from Anon to Anonymous - USA")
        last_name.value = "Anonymous - USA"
        last_name.fill = greenFill
    return actions

def pledge_check(pledge_type, record_type=None):
    actions = list()
    if ((isinstance(pledge_type.value, bool) and pledge_type.value) 
        or (str(pledge_type.value).lower() == "y" or str(pledge_type.value).lower() == "pledge")):
        actions.append("NOTICE - pledge record, please further check this record")
        pledge_type.fill = yellowFill
    elif record_type is not None and record_type.value.lower() == "paid in israel":
        actions.append("NOTICE - paid in israel record, please further check this record")
        record_type.fill = redFill
    return actions
    
def gift_amount_check(amount):
    actions = list()
    if type(amount.value) is not float or type(amount.value) is not int:
        try:
            amount.value = float(amount.value)
        except:
            actions.append("CRITICAL - Gift amount is not a number")
            amount.fill = redFill
            return actions
    if amount.value < 0:
        actions.append("WARNING - negative gift amount, please further check this record")
        amount.fill = yellowFill
    elif amount.value == 0:
        actions.append("NOTICE - zero gift amount, please further check this record")
        amount.fill = yellowFill
    return actions

def fund_code_check(fund_code, duplicate_gaus):
    actions = list()
    if fund_code.value in duplicate_gaus:
        fund_code.fill = redFill
        actions.append("CRITICAL - Fund code contains multiple records in SuperTUT, please check this record!")
    return actions

def perform_checks(worksheet, header_dict, maxrow, maxcol, assoc_type, duplicate_gaus=None):
    
    debug_print(notification_str + "Performing checks...")
    remit_month = worksheet.cell(row=2, column=header_dict['assoc_file_name'].column).value.split('-')[1].split('/')[0]
    gift_id_col = header_dict['gift_id'].column
    gift_date_col = header_dict['date'].column
    zip_col = header_dict['zip'].column
    homephone_num_col = header_dict['home_phone'].column
    assoc_id_col = header_dict['assoc_id'].column
    bgu_id_col = header_dict['bgu_id'].column
    address_type_col = header_dict['address_type'].column
    donor_type_col = header_dict['donor_type'].column
    address_col = header_dict['address'].column
    automator_notes_col = header_dict['automator_notes'].column
    donor_type_short_col = None
    last_name_col = header_dict['last_name'].column
    email_col = header_dict['email'].column
    mobilephone_num_col = header_dict['mobile_phone'].column
    amount_col = header_dict['amount'].column
    
    try:
        pledge_col = header_dict['is_pledge'].column
    except:
        header_dict['is_pledge'] = locate_header("Type", 1, worksheet)
        try:
            pledge_col = header_dict['is_pledge'].column
        except:
            pass
    
    if assoc_type == ASSOC_TYPE_CABGU:
        pass
    elif assoc_type == ASSOC_TYPE_AABGU:
        donor_type_short_col = header_dict['donor_type'].column + 1
        gift_narrative_col = header_dict['gift_narrative'].column
        try:
            account_name_col = header_dict['account_name'].column
        except:
            pass
        record_type_col = header_dict['record_type'].column
        fund_code_col = header_dict['fund_id'].column

    gift_id_duplicate_check(worksheet, gift_id_col, maxrow)
    
    for i in range(2, maxrow):
        
        zip_cell = worksheet.cell(row=i, column=zip_col)
        assoc_id = worksheet.cell(row=i, column=assoc_id_col)
        bgu_id = worksheet.cell(row=i, column=bgu_id_col)
        address_type = worksheet.cell(row=i, column=address_type_col)
        donor_type = worksheet.cell(row=i, column=donor_type_col)
        address = worksheet.cell(row=i, column=address_col)
        date = worksheet.cell(row=i, column=gift_date_col)
        home_phone = worksheet.cell(row=i, column=homephone_num_col)
        automator_notes = worksheet.cell(row=i, column=automator_notes_col)
        gift_date_cell = worksheet.cell(row=i, column=gift_date_col)
        last_name = worksheet.cell(row=i, column=last_name_col)
        email = worksheet.cell(row=i, column=email_col)
        mobile_phone = worksheet.cell(row=i, column=mobilephone_num_col)
        amount = worksheet.cell(row=i, column=amount_col)
        
        try:
            ispledge = worksheet.cell(row=i, column=pledge_col)
        except:
            pass

        try:
            if assoc_type == ASSOC_TYPE_CABGU:
                update_notes_cell(automator_notes,last_name_check(last_name, assoc_type))
                update_notes_cell(automator_notes,donor_type_check(donor_type, None, assoc_type, last_name))
                update_notes_cell(automator_notes,pledge_check(ispledge))
            elif assoc_type == ASSOC_TYPE_AABGU:
                donor_type_short = worksheet.cell(row=i, column=donor_type_short_col)
                gift_narrative = worksheet.cell(row=i, column=gift_narrative_col)
                try:
                    account_name = worksheet.cell(row=i, column=account_name_col)
                except:
                    account_name = None
                record_type = worksheet.cell(row=i, column=record_type_col)
                fund_code = worksheet.cell(row=i, column=fund_code_col)
                update_notes_cell(automator_notes,narrative_check(gift_narrative, assoc_type))
                update_notes_cell(automator_notes,donor_type_check(donor_type, donor_type_short, assoc_type, last_name))
                update_notes_cell(automator_notes,last_name_check(last_name, assoc_type, account_name))
                try:
                    update_notes_cell(automator_notes,pledge_check(ispledge, record_type))
                except:
                    pass
                update_notes_cell(automator_notes,fund_code_check(fund_code, duplicate_gaus))
            update_notes_cell(automator_notes,email_check(email))
            update_notes_cell(automator_notes,phone_check(home_phone, mobile_phone, assoc_type))
            update_notes_cell(automator_notes,gift_date_check(gift_date_cell, remit_month))
            update_notes_cell(automator_notes,zipcode_check(zip_cell))
            update_notes_cell(automator_notes,donor_id_check(bgu_id, assoc_id, assoc_type))
            update_notes_cell(automator_notes,address_type_check(address, address_type, donor_type))
            update_notes_cell(automator_notes,gift_amount_check(amount))
            
        except Exception as err:
            update_notes_cell(automator_notes, ["Exception: {0}".format(err)])
            debug_print(error_str + "Row " + str(i) + " : {0}".format(err))
            continue
        
        if automator_notes.value is None:
            debug_print("Row " + str(i) + " : " + "No changes.")
        else:
            debug_print("Row " + str(i) + " : " + str(automator_notes.value))
    
    
    debug_print(success_str + "Done performing checks.")
      
def do_cleanworksheets(gift_workbook):
    # Remove unnecessary worksheets
    for sheet in gift_workbook.sheetnames:
        if (proposed_keyword.lower() not in sheet.lower() and cabgu_gift_detail_keyword.lower() not in sheet.lower() 
        and aabgu_gift_detail_keyword.lower() not in sheet.lower() and softcredit_keyword.lower() not in sheet.lower()
        and aabgu_pledge_detail_keyword.lower() not in sheet.lower()):   
            gift_workbook.remove(gift_workbook[sheet])

def do_cleanjunk(worksheet):

    debug_print(notification_str + "Cleaning junk data...")
    
    # Remove conditional formatting
    worksheet.conditional_formatting = ConditionalFormattingList()
    
    # Unfreeze panes
    try:
        worksheet.views.sheetView[0].pane = openpyxl.worksheet.views.Pane() # makes pane empty
        worksheet.views.sheetView[0].selection[0] = openpyxl.worksheet.views.Selection()
        worksheet.views.sheetView[0].topLeftCell = 'A1' # scroll to top left corner
    except:
        pass
    
    # Unmerge all cells
    for merge in list(worksheet.merged_cells):
        worksheet.unmerge_cells(range_string=str(merge))
    
    # Remove all formatting
    for row in worksheet.iter_rows():
        for cell in row:
            cell.style = 'Normal'
            if cell.value and (type(cell.value) is str):
                cell.value = cell.value.strip()
    worksheet.sheet_view.showGridLines = True

    # Remove extra rows from above
    header_row = get_header_row(worksheet)
    for i in range(1,header_row):
        worksheet.delete_rows(1)

    # Remove extra columns to the left
    row = worksheet[1]
    for cell in row:
        if cell.value is None:
            worksheet.delete_cols(cell.column)
            break

    # Neat filter trick
    worksheet.auto_filter.ref = "A1:"+get_column_letter(get_row_maxcol(worksheet, 1))+"1"

def print_row(worksheet, row_num):
    cell_list = []
    for row in worksheet.iter_rows(min_row=1,max_row=1):
        for cell in row:
            cell_list.append(cell.value)
    print(str(cell_list))

def build_header_dict(maxcol, worksheet, flag=True):
    header_dict = dict()
    try:
        with open(file_headers_filename) as f:
            file_headers = [line.strip() for line in f]
    except:
        debug_print(error_str + "Failed to locate / open headers file. Attempting to write a new one with default input...")
        file_headers = header_file_default_txt
        try:
            with open(file_headers_filename, 'w') as f:
                f.write(file_headers)
            debug_print(notification_str + "Created new headers file. Attempting to read...")
            try:
                with open(file_headers_filename) as f:
                    file_headers = [line.strip() for line in f]
                debug_print(success_str + "Headers file read successfully.")
            except:
                debug_print(error_str + "Failed to read headers file.")
        except:
            file_headers = file_headers
            debug_print(error_str + "Failed to write headers file.")
    
    glink_headers_list = list()
    for header in file_headers:
        header_name = header.split('=')[0].strip()
        header_options = header.split('=')[1].split(',')
        header_dict[header_name] = None
        if "gift_id" == header_name:
            glink_headers_list = header_options
        debug_print(header_name + " " + str(header_options))
        for option in header_options:
            option_cell = locate_header(option.strip().lower(), 1, worksheet)
            if option_cell is not None:
                if flag:
                    option_cell.value = option_cell.value.replace("Contact: ","").replace("Account Name: ", "").strip()
                header_dict[header_name] = option_cell
                break
        if header_dict[header_name] is None:
            debug_print(failure_str + "Failed to find header - " + header_name)
            
    return header_dict, glink_headers_list

def reformat_id_column(assistance_filename):
    debug_print(notification_str + "Reformatting file " + assistance_filename)
    workbook = load_workbook(assistance_filename, read_only=False)
    worksheet = workbook[assistance_filename.split('.')[0]]
    for i in range(2,worksheet.max_row):
        worksheet.cell(row=i,column=1).number_format = "[$-,100]00000"
        worksheet.cell(row=i,column=1).value = int(str(worksheet.cell(row=i,column=1).value),10)
    workbook.save(filename=assistance_filename)
    debug_print(success_str + "Reformatted file " + assistance_filename + " successfully.")

def formula_cleaning(formula_str):
    return formula_str.replace('\n','').replace('\s','').replace('\r','').replace('\t','').replace('        ','')

def update_assisting_tables(gift_worksheet, second_worksheet_name, donation_amount, header_dict, assoc_type, absolute_path, remit_filename):
    
    assoc_file_name = generate_receipts_name(remit_filename, assoc_type).replace(ASSOC_TYPE_AABGU, "A4BGU")
    
    if assoc_type == ASSOC_TYPE_CABGU:
        currency = "CAD"
        country = "Canada"
    elif assoc_type == ASSOC_TYPE_AABGU:
        currency = "USD"
        country = "United States"
        fund_id_col = str(get_column_letter(header_dict['fund_id'].column))
        sc_glink_col = str(get_column_letter(header_dict['sc_glink'].column))
        gift_narrative_col = str(get_column_letter(header_dict['gift_narrative'].column))
    
    gift_id_col = str(get_column_letter(header_dict['gift_id'].column))
    gau_id_col = str(get_column_letter(header_dict['gau_id'].column))
    bgu_id_col = str(get_column_letter(header_dict['bgu_id'].column))
    assoc_id_col = str(get_column_letter(header_dict['assoc_id'].column))
    sf_id_col = str(get_column_letter(header_dict['sf_id'].column))
    sf_ln_col = str(get_column_letter(header_dict['sf_lastname'].column))
    lastname_col = str(get_column_letter(header_dict['last_name'].column))

    for i in range(2, donation_amount):
            
        vlookup_sf_id = formula_cleaning('''=IF(OR(ISBLANK({X0}),{X0}="0",{X0}=0),
        IFERROR(VLOOKUP({Y0},'{FP0}[Contacts_ASSOCIATEID.xlsx]Contacts_ASSOCIATEID'!$A$2:$B$99999,2,FALSE),
        IFERROR(VLOOKUP({Y0},'{FP0}[Accounts_ASSOCIATEID.xlsx]Accounts_ASSOCIATEID'!$A$2:$B$99999,2,FALSE),-1))\
        ,IFERROR(VLOOKUP({X0},'{FP0}[Contacts_BGUID.xlsx]Contacts_BGUID'!$A$2:$B$99999,2,FALSE),
        IFERROR(VLOOKUP({Y0},'{FP0}[Contacts_ASSOCIATEID.xlsx]Contacts_ASSOCIATEID'!$A$2:$B$99999,2,FALSE),
        IFERROR(VLOOKUP({X0},'{FP0}[Accounts_BGUID.xlsx]Accounts_BGUID'!$A$2:$B$99999,2,FALSE),
        IFERROR(VLOOKUP({Y0},'{FP0}[Accounts_ASSOCIATEID.xlsx]Accounts_ASSOCIATEID'!$A$2:$B$99999,2,FALSE),-1)))))
        '''.format(FP0=absolute_path,X0="$"+bgu_id_col+str(i),Y0="$"+assoc_id_col+str(i)))
        
        vlookup_sf_ln = formula_cleaning('''=IF(OR({Z0}="-1",{Z0}=-1),"Null",IF(OR(ISBLANK({X0}),{X0}="0",{X0}=0),
        IFERROR(VLOOKUP({Y0},'{FP0}[Contacts_ASSOCIATEID.xlsx]Contacts_ASSOCIATEID'!$A$2:$C$99999,3,FALSE),
        IFERROR(VLOOKUP({Y0},'{FP0}[Accounts_ASSOCIATEID.xlsx]Accounts_ASSOCIATEID'!$A$2:$C$99999,3,FALSE),-1))
        ,IFERROR(VLOOKUP({X0},'{FP0}[Contacts_BGUID.xlsx]Contacts_BGUID'!$A$2:$C$99999,3,FALSE),
        IFERROR(VLOOKUP({Y0},'{FP0}[Contacts_ASSOCIATEID.xlsx]Contacts_ASSOCIATEID'!$A$2:$C$99999,3,FALSE),
        IFERROR(VLOOKUP({X0},'{FP0}[Accounts_BGUID.xlsx]Accounts_BGUID'!$A$2:$C$99999,3,FALSE),
        IFERROR(VLOOKUP({Y0},'{FP0}[Accounts_ASSOCIATEID.xlsx]Accounts_ASSOCIATEID'!$A$2:$C$99999,3,FALSE),-1))))))
        '''.format(FP0=absolute_path,X0="$"+bgu_id_col+str(i),Y0="$"+assoc_id_col+str(i),Z0="$"+sf_id_col+str(i)))
        
        vlookup_sf_check = formula_cleaning('''=IF({Z0}=-1,"NONE",{U0}={V0})
        '''.format(Z0="$"+sf_id_col+str(i),U0="$"+sf_ln_col+str(i),V0="$"+lastname_col+str(i)))
        
        full_path = str(absolute_path) + "[" + remit_filename + "]" + second_worksheet_name
        
        if assoc_type == ASSOC_TYPE_CABGU:
            vlookup_charge = formula_cleaning('''=VLOOKUP({G0},'{U0}'!$C$2:$E$9999,3,0)
        '''.format(G0="$"+chr(ord(gau_id_col)+1)+"$"+str(i),U0=str(full_path)))
            gift_worksheet.cell(row=i, column=header_dict['assoc_charge'].column).value = vlookup_charge
        elif assoc_type == ASSOC_TYPE_AABGU:
            narrative_length = formula_cleaning('''=LEN({N0})'''.format(N0="$"+gift_narrative_col+str(i)))
            vlookup_gau_id = formula_cleaning('''=IFERROR(VLOOKUP({H0},'{FP0}[GAUs in System + ID.xlsx]GAUs in System + ID'!$A$2:$B$99999,2,FALSE),-1)
        '''.format(FP0=absolute_path,H0="$"+fund_id_col+str(i)))
            vlookup_glink = formula_cleaning('''=NOT(ISERROR(VLOOKUP({G0},'{FP0}'!${K0}$2:${K0}$9999,1,0)))
        '''.format(FP0=str(full_path),G0="$"+gift_id_col+"$"+str(i),K0=sc_glink_col))
            gift_worksheet.cell(row=i, column=header_dict['gau_id'].column).value = vlookup_gau_id
            gift_worksheet.cell(row=i, column=header_dict['glink_check'].column).value = vlookup_glink
            gift_worksheet.cell(row=i, column=header_dict['gift_narrative_length'].column).value = narrative_length
        
        gift_worksheet.cell(row=i, column=header_dict['assoc_file_name'].column).value = assoc_file_name
        gift_worksheet.cell(row=i, column=header_dict['currency'].column).value = currency
        gift_worksheet.cell(row=i, column=header_dict['country'].column).value = country
        gift_worksheet.cell(row=i, column=header_dict['sf_id'].column).value = vlookup_sf_id
        gift_worksheet.cell(row=i, column=header_dict['sf_lastname'].column).value = vlookup_sf_ln
        gift_worksheet.cell(row=i, column=header_dict['sf_check'].column).value = vlookup_sf_check

def do_insert_assisting(gift_worksheet, assoc_type):
    if assoc_type == ASSOC_TYPE_CABGU:
        gift_worksheet.insert_cols(2, 1)
        gift_worksheet.cell(row=1, column=2).value = "Charge to Assoc"
    
    gift_worksheet.insert_cols(1,3)
    gift_worksheet.cell(row=1, column=1).value = "File Name"
    gift_worksheet.cell(row=1, column=2).value = "Country"
    gift_worksheet.cell(row=1, column=3).value = "Currency"

    gift_worksheet.insert_cols(5,3)
    gift_worksheet.cell(row=1, column=5).value = "SF_ID"
    gift_worksheet.cell(row=1, column=6).value = "SF_LASTNAME"
    gift_worksheet.cell(row=1, column=7).value = "SF_CHECK"
    
    if assoc_type == ASSOC_TYPE_AABGU:
        gift_worksheet.insert_cols(8,4)
        gift_worksheet.cell(row=1,column=8).value = "GAU_ID"
        gift_worksheet.cell(row=1,column=9).value = "address_type"
        gift_worksheet.cell(row=1,column=10).value = "glink_check"
        gift_worksheet.cell(row=1,column=11).value = "narrative_len"
    
    gift_worksheet.insert_cols(1,1)
    gift_worksheet.cell(row=1, column=1).value = "AUTOMATOR_NOTES"

def sum_donations(gift_worksheet, amount_column, donation_amount):
    res = 0
    for i in range(2, donation_amount):
        res += float(gift_worksheet.cell(row=i,column=amount_column).value)
    return res

def generate_dataloader_map(header_dict, assoc_type):
    try:
        with open(assoc_type+" Stage1 DataLoader map.sdl", 'w') as f:
            f.write("#Mapping values\n")
            f.write("#Sun Dec 31 12:31:09 IST 1999\n")
            f.write(header_dict['assoc_file_name'].value.replace(' ','\ ') + "=Assoc_File_Name__c\n")
            f.write(header_dict['currency'].value.replace(' ','\ ') + "=CurrencyIsoCode\n")
            f.write(header_dict['country'].value.replace(' ','\ ') + "=Country__c\n")
            f.write(header_dict['gift_id'].value.replace(' ','\ ') + "=Gift_ID__c\n")
            f.write(header_dict['assoc_id'].value.replace(' ','\ ') + "=Donor_ID__c\n")
            f.write(header_dict['bgu_id'].value.replace(' ','\ ') + "=BGU_ID__c\n")
            f.write(header_dict['first_name'].value.replace(' ','\ ') + "=First_Name__c\n")
            f.write(header_dict['last_name'].value.replace(' ','\ ') + "=Last_Name__c\n")
            f.write(header_dict['amount'].value.replace(' ','\ ') + "=Amount__c\n")
            f.write(header_dict['date'].value.replace(' ','\ ') + "=Gift_Date__c\n")
            f.write(header_dict['gau_id'].value.replace(' ','\ ') + "=General_Accounting_Unit__c\n")
            f.write(header_dict['gau_name'].value.replace(' ','\ ') + "=Fund_Code_Description__c\n")
            f.write(header_dict['donor_type'].value.replace(' ','\ ') + "=Type__c\n")
            f.write(header_dict['address_type'].value.replace(' ','\ ') + "=Address_Type__c\n")
            f.write(header_dict['city'].value.replace(' ','\ ') + "=City__c\n")
            f.write(header_dict['state'].value.replace(' ','\ ') + "=State__c\n")
            f.write(header_dict['address'].value.replace(' ','\ ') + "=Address__c\n")
            f.write(header_dict['address2'].value.replace(' ','\ ') + "=Address2__c\n")
            f.write(header_dict['zip'].value.replace(' ','\ ') + "=ZIP__c\n")
            f.write(header_dict['home_phone'].value.replace(' ','\ ') + "=Home_Phone__c\n")
            f.write(header_dict['mobile_phone'].value.replace(' ','\ ') + "=Mobile_Phone__c\n")
            f.write(header_dict['email'].value.replace(' ','\ ') + "=Email__c\n")
            if assoc_type == ASSOC_TYPE_AABGU:
                f.write(header_dict['fund_id'].value.replace(' ','\ ') + "=Fund_Code__c\n")
                f.write(header_dict['gift_narrative'].value.replace(' ','\ ') + "=Gift_Narative__c\n")
                f.write("SOLICIT_CODE_DESCR=Solicit_Code_Description__c\n")
                f.write("RECORD_TYPE_DESCR=Gift_pledge__c\n")
                f.write("REGION=Region__c\n")
                f.write("opt_line=Opt_L__c\n")
                f.write("title=Title__c\n")
                f.write("SC_DONOR=Soft_Credit_Donor__c\n")
                f.write("SC_ID=SC_ID__c\n")
                f.write("REGION_DESCR=Region_Descr__c\n")
                f.write("SOLICIT_CODE=Solicit_Code__c\n")
    except:
        debug_print(notification_str + "Mapping file already exists.")
        raise
    debug_print(success_str + "Successfully created mapping file.")
    return

def append_missing_columns(missing_fields, header_dict, gift_worksheet):
    x=0
    for field in missing_fields:
        if header_dict[field] is None:
            debug_print(notification_str + "Fixing missing " + field + " field...")
            gift_worksheet.insert_cols(header_dict['assoc_id'].column+5+x, 1)
            header_dict[field] = gift_worksheet.cell(row=header_dict['assoc_id'].row, column=header_dict['assoc_id'].column+5+x)
            x += 1
            header_dict[field].value = field
            debug_print(success_str + "New field added: " + str(header_dict[field]) + str(header_dict[field].value))
            
def process_file(remit_filename, assoc_type, duplicate_gaus=None):

    debug_print(notification_str + "Processing file - " + str(remit_filename) + " from " + str(assoc_type))
    try:
        # Open worksheets for processing
        debug_print(notification_str + "Opening file...")
        remit_workbook = load_workbook(remit_filename, read_only=False, data_only=True, keep_vba=False)
        new_remitname = remit_filename.split(".xlsx")[0] + "_Stage1.xlsx"
        debug_print(success_str + "File read successfully.")
        if assoc_type == ASSOC_TYPE_AABGU:
            gift_detail_keyword = aabgu_gift_detail_keyword
        elif assoc_type == ASSOC_TYPE_CABGU:
            gift_detail_keyword = cabgu_gift_detail_keyword
        gift_worksheet_name = locate_sheet(gift_detail_keyword, remit_workbook)
        gift_worksheet = remit_workbook[gift_worksheet_name]
        
        # Prepare worksheets for processing
        debug_print(notification_str + "Cleaning workbook styling...")
        do_cleanworksheets(remit_workbook)
        do_cleanjunk(gift_worksheet)
        print_row(gift_worksheet, 1)
        
        # JULY 2022 - AABGU SENDS PLEDGE PAYMENT FIELD, update "Type" to be "Record Type"
        if assoc_type == ASSOC_TYPE_AABGU:
            locate_header("Type", 1, gift_worksheet).value = "Record Type"
        
        # Insert assisting tables
        do_insert_assisting(gift_worksheet, assoc_type)

        # Build header dictionary for checking data
        debug_print(notification_str + "Building header dictionary...")
        header_maxcol = get_row_maxcol(gift_worksheet, 1)
        header_dict, glink_headers_list = build_header_dict(header_maxcol, gift_worksheet)
        debug_print(success_str + "Compiled header dictionary:\n" + str(header_dict))
        
        # JULY 2022 - AABGU ARE NOT SENDING BGU_ID FIELD, manually creates an empty column
        debug_print(notification_str + "Checking for any missing headers...")
        empty_fields = ('bgu_id', 'donor_type', 'home_phone', 'address2', 'email', 'mobile_phone')
        append_missing_columns(empty_fields, header_dict, gift_worksheet)
        
        # Rebuild header dictionary with new fields
        debug_print(notification_str + "Building new header dictionary...")
        header_maxcol = get_row_maxcol(gift_worksheet, 1)
        header_dict, glink_headers_list = build_header_dict(header_maxcol, gift_worksheet)
        debug_print(success_str + "Compiled new header dictionary:\n" + str(header_dict))
            
        # Get donation amount, used in some commands
        donation_amount = get_col_maxrow(gift_worksheet,header_dict['gift_id'].column,1)
        
        # Get donation sum
        donation_sum = sum_donations(gift_worksheet, header_dict['amount'].column, donation_amount)
        
        # Delete the sum formula at the bottom of the amount column
        if(donation_amount < get_col_maxrow(gift_worksheet,header_dict['amount'].column,1)):
            debug_print(notification_str + "Deleting sum row at " + str(donation_amount))
            gift_worksheet.cell(row=donation_amount, column=header_dict['amount'].column).value = None

        # Update assisting table rows
        if assoc_type == ASSOC_TYPE_CABGU:
            second_worksheet_name = locate_sheet(proposed_keyword, remit_workbook)
            second_worksheet = remit_workbook[second_worksheet_name]
        elif assoc_type == ASSOC_TYPE_AABGU:
            second_worksheet_name = locate_sheet(softcredit_keyword, remit_workbook)
            try:
                softcredit_worksheet = remit_workbook[second_worksheet_name]
            except:
                debug_print(error_str + "Failed to locate Soft Credit worksheet! Please verify the original file.")
            pledge_worksheet_name = locate_sheet(aabgu_pledge_detail_keyword, remit_workbook)
            if pledge_worksheet_name is not None:
                do_cleanjunk(remit_workbook[pledge_worksheet_name])
            if second_worksheet_name is not None:
                do_cleanjunk(softcredit_worksheet)
                glink_headers_list = ["GLINK"] + glink_headers_list
                for header in glink_headers_list:
                    header_dict['sc_glink'] = locate_header(header.strip(), 1, softcredit_worksheet)
                    if header_dict['sc_glink'] is not None:
                        if "GLINK".lower() not in header_dict['sc_glink'].value.lower():
                            header_dict['glink'] = locate_header(header_dict['sc_glink'].value.strip(), 1, gift_worksheet)
                        break
        file_path = str(os.path.abspath(".") + "\\")
        debug_print(notification_str + "Current pathname: " + str(file_path))
        
        update_assisting_tables(gift_worksheet, second_worksheet_name, donation_amount, header_dict, assoc_type, file_path, new_remitname)
        
        # Update soft credit for A4BGU
        if assoc_type == ASSOC_TYPE_AABGU and softcredit_worksheet:
            # UPDATED ON JULY 2022
            update_soft_credit(header_dict, gift_worksheet, softcredit_worksheet, donation_amount)
        
        # Check provided data for mistakes etc.
        perform_checks(gift_worksheet, header_dict, donation_amount, header_maxcol, assoc_type, duplicate_gaus) 
        
        # Save and exit
        debug_print(notification_str + "Saving to " + new_remitname + "...")
        remit_workbook.save(filename = new_remitname)
        debug_print(success_str + "Saved successfully.")
        
        # Create mapping file
        generate_dataloader_map(header_dict, assoc_type)
        
    except Exception as e:
        debug_print(error_str + "Program ran into an error.")
        print(e)
    finally:
        debug_print(notification_str + "Closing file and exiting...")
        remit_workbook.close()
    return (donation_amount-2, round(donation_sum,2))

def determine_assoc_type(filename):
    filename = filename.lower()
    flag, assoc_type = False, None
    if (filename[0] == "~" or "stage" in filename 
    or "v1" in filename or "v2" in filename 
    or "v3" in filename or "v4" in filename 
    or "backup" in filename or "orig" in filename
    or "txt" in filename or "mapping" in filename
    or "copy" in filename or "automator" in filename
    or "log-file" in filename):
        pass
    elif "remittance" in filename or ASSOC_TYPE_CABGU.lower() in filename:
        flag, assoc_type = True, ASSOC_TYPE_CABGU
    elif "gift" in filename or ASSOC_TYPE_AABGU.lower() in filename or "receipts" in filename:
        flag, assoc_type = True, ASSOC_TYPE_AABGU
    return flag, assoc_type

def generate_duplicate_gaus_list(file):
    debug_print(notification_str + "Generating duplicate GAU IDs dictionary...")
    result = list()
    try:
        wb = load_workbook(file, read_only=True, data_only=True, keep_vba=False)
        ws = wb.active
        vals = dict()
        for row in ws.iter_rows(min_row=2,min_col=1,max_col=1):
            if row[0].value not in vals:
                vals[row[0].value] = 0
            vals[row[0].value] += 1
        for val in vals:
            if vals[val] > 1:
                result.append(val)
        debug_print(success_str + "Generated GAUs dictionary successfully.")
    except Exception as e:
        debug_print(error_str + "Ran into an error: " + str(e))
    finally:
        try:
            wb.close()
        except:
            pass
        return result
    

def main():
    files_list = os.listdir(".")
    duplicate_gaus = list()
    # Rename all assistance files and match formatting
    debug_print(notification_str + "Formatting auxiliary files (SuperTUT reports)...")
    for file_name in files_list:
        for name in filename_list:
            if name.lower() in file_name.lower():
                new_name = file_name.split("-")[0].replace(".xlsx","")+".xlsx"
                if file_name.split('.')[0].lower() != name.lower():
                    debug_print(notification_str + "Renamed assistant file " + str(name) + ".")
                    os.rename(file_name,new_name)
                if "GAU" in name:
                    duplicate_gaus = generate_duplicate_gaus_list(new_name)
                else:
                    reformat_id_column(new_name)
                break
                
    # Process files            
    for file in files_list:
        if "log-file" in file.lower() or "automator" in file.lower() or "dataloader" in file.lower() or "mapping" in file.lower():
            continue
        debug_print(notification_str + "Checking " + str(file) + "...")
        flag, assoc_type = determine_assoc_type(file)
        if flag:
            try:
                with open(str(file.split(".xlsx")[0] + "_Stage1.xlsx"), 'w') as f:
                    pass
                result = process_file(file, assoc_type, duplicate_gaus)
                debug_print(success_str + "Processed file " + file + " of " + assoc_type + " with {0} donations summing to ${1}.".format(result[0], result[1]))
            except:
                debug_print(error_str + "*** Please close the file " + str(file.split(".xlsx")[0] + "_Stage1.xlsx") + " which is open on your computer. ***\n*** Only then re-run this program! ***")
                continue
        else:
            debug_print(notification_str + "Not a valid remittance file. Skipping...")
            continue
    
    debug_print("*** Program Terminated *** " +  datetime.datetime.now().strftime("%d-%m-%Y_%H-%M-%S") + " ***")
    instructions_str = '''
    + The SF_ID is pulled using the A4BGU-ID and BGU-ID fields from the four reports provided in the process. It is the supposed ID of the donor.
    In order to verify the validity of this field, there are two auxiliary fields - SF_LASTNAME and SF_CHECK.
    The SF_LASTNAME pulls the last name as it appears in SuperTUT, while the SF_CHECK checks whether the SF_LASTNAME matches word-by-word to the Last Name provided in the transmittal.
    The values possible for SF_CHECK are:
        (1) TRUE - the last names match exactly
        (2) FALSE - the last name in SuperTUT does not match the last name in the file.
        (3) NONE - the donor does not exist.
    In order to make sure the donations are related to the correct donors, it is necessary to filter the SF_CHECK column and check that:
        (*) Any records with "FALSE" value are pointing to the correct donor.
        (*) Any records with "NONE" value do not already exist in the system.
    Possible complications if this is not performed:
        (*) If a donor exists but the value for SF_CHECK was "NONE", DataLoader will create a new donor in SuperTUT, resulting in duplicates in the system.
        (*) If the value for SF_CHECK was "FALSE" and there is no correlation between the donor whose SF_ID was provided by the program and the donor in the remittance,
        the donation will be created under the wrong donor, which will result in false information in the system and not crediting the correct person.
    These complications are severe as it is very hard to find out about them after the uploading process has been completed, so please note that you check this field.
    + The GAU_ID/Fund ID is critical for the uploading process. If it is missing, the upload will fail. Make sure that every donation has a proper GAU-ID (these usually start with 'a0e3z00000').
    + Make sure that you use the validation keyword SUPERTUTIM to complete the running of this program and save the changes.
    + Moreover, this program has created an auxiliary column called "AUTOMATOR_NOTES". This column will contain important information which includes critical warnings about the
    data in the file. Please make sure you go over these notes, with special attention to "CRITICAL" notes.
    + For your convenience, the program marks cells in the main gift details sheet. The meanings are as follows:
        (*) GREEN - there has been an automatic fix applied to this cell's value.
        (*) YELLOW - please pay attention to the value in this cell.
        (*) RED - this cell requires extra attention, possibly resulting in mishandling of the donation and/or failure in upload.
        (*) BLUE - this cell's values have been replaced using the Soft Credit sheet (A4BGU ONLY)
    + It is also recommended that you check for any misspellings in the Billing City column values, as it sometimes happen and this is not checked by this program.
    For example, some cities can be spelled with abbreviations, such as "Twp" instead of "Township". The latter should be used in this case.
    + A4BGU FILES ONLY - it is very important to make sure that the FUND CODE is not part of the duplicates (the program will notify about this possibility).
    + A4BGU FILES ONLY - Manually insert any pledges that are in the seperate dedicated sheet.
    + CABGU FILES ONLY - The donations must add up to the sums provided in the "Proposed" sheet. You need to create a Pivot Table with the key as the GAU and the value as the amount,
    and check that the values correspond to the ones provided in the "Proposed" sheet. Any discrepancy must be addressed, as this could lead to wrongly allocating donations to the wrong budget.
    + CABGU FILES ONLY - You must check that there are no #NA values in the Charge to Associate column, and manually remove the direct payments (info about those is in the Proposed sheet).
    + CABGU FILES ONLY - If there are any notes, it could be that the notes will contain a name. This means this is a Soft Credit, and therefore the following actions must be performed:
        (1) Change the DONOR_TYPE to the correct value. In most cases, the value will be "Organization" and it should be "Individual", but there are exceptions.
        The DONOR_TYPE value should be determined by the nature of the Soft Credit donor.
        (2) If the donor exists in the system, use his Associate ID, BGU-ID, First and Last names, instead of the ones provided in the file.
        (3) If the donor does NOT exist in the system, do NOT change the Associate ID provided in the file. Instead change only the First and Last names.
    '''
    while True:
        os.system('cls')
        os.system("mode con cols=200 lines=50")
        print(warning_str + "IMPORTANT - Read the following instructions " + warning_str)
        print(instructions_str)
        try:
            print(warning_str + "Exiting the program without the keyword will result in loss of data! " + warning_str + "\n\n")
            password = str(input(prompt_str + "Please type in the validation keyword to continue: "))
            if "".join([ch for ch in password.strip().lower() if ch.isalpha()]) != "supertutim":
                raise
            break
        except:
            print(error_str + "Wrong! Make sure to read the instructions carefully and then try again.\n")
            continue
    os.system('cls')
    os.system("mode con cols=150 lines=50")
    print(log_str + prompt_str + "Program finished running. Saving changes to log...")
    while True:
        try:
            with open(log_file_name, 'w') as f:
                f.write(log_str)
            print(prompt_str + "Log file saved - " + log_file_name + " .")
            break
        except:
            print("*** Please close the file " + log_file_name + " which is open on your computer and then press any key to try again. ***")
            input()
    print(prompt_str + "Press any key to exit...")
    input()
    return True
    
main()