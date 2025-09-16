import pandas as pd
import gspread
from oauth2client.service_account import ServiceAccountCredentials
import win32com.client as win32
from datetime import datetime, time
import os
import openpyxl
from pathlib import Path


try:
    excel = win32.Dispatch('Excel.Application')
    excel.Visible = True
    excel.DisplayAlerts = False
    wb = excel.Workbooks.Add()
    excel.Calculation = win32.constants.xlCalculationAutomatic

    print("Excel launched successfully!")
except Exception as e:
    print(f"Error: {e}")

print("win32com is installed and accessible.")

# Google Sheets authentication
print(f"Please wait for ~25-30 seconds as the program is about to authorise access\n")
scope = ["https://spreadsheets.google.com/feeds", "https://www.googleapis.com/auth/drive"]
creds = ServiceAccountCredentials.from_json_keyfile_name('E:/automation/GSTOEXCEL.json', scope)
client = gspread.authorize(creds)

# Open the Google Sheet
sheet = client.open("FLOODCELL").worksheet("Average Data")

# Read data from Google Sheets
D1 = sheet.get('B4:B21')  # Adjust the range as needed

RF = sheet.get('E6:F7')
OF = sheet.get('E8')
chphmwh = ['E24', 'E29', 'E34', 'E39', 'E44']
chphmwhtotal = [float(value) for cell in chphmwh if (value := sheet.acell(cell).value) not in [None, '']]

CHPH = sheet.get('B24:C48')
CHPH = [[cell if cell is not None else '' for cell in row] for row in CHPH]
RBPH = sheet.get('B53:C82')
RBPH = [[cell if cell is not None else '' for cell in row] for row in RBPH]
RBPHMWH = sheet.get('E53:F82')
i=0
for i in range(len(CHPH), 25):  # Ensuring we have 25 rows
    CHPH.append([None] * 2)
i=0
for i in range(len(RBPH), 30):  # Ensuring we have 30 rows
    RBPH.append([None] * 2)


def safe_float(value):
    try:
        return float(value)
    except ValueError:
        return value

# Convert to a list of values, handling potential empty rows
D1_values = [safe_float(item[0]) if item and item[0] not in ('', None) else 0 for item in D1]

if isinstance(D1_values[16], str):
    try:
        time_value = datetime.strptime(D1_values[16], '%H:%M:%S').time()
        D1_values[16] = time_value
    except ValueError:
        pass  # Handle cases where the time format is incorrect

RFV = pd.DataFrame(RF).apply(pd.to_numeric, errors='coerce')  # Convert to numeric, coercing errors to NaN

RBMWHFL = pd.DataFrame(RBPHMWH).apply(pd.to_numeric, errors='coerce')
CHPHSTCT = pd.DataFrame(CHPH)
RBPHSTCT = pd.DataFrame(RBPH)

excel = win32.gencache.EnsureDispatch('Excel.Application')

filepath = input("Paste the path of excel file where the data is to be written to\n")
filepath = filepath.strip()
if (filepath.startswith('"') and filepath.endswith('"')) or (filepath.startswith("'") and filepath.endswith("'")):
    filepath = filepath[1:-1]

# Normalize and get absolute path
filepath = os.path.normpath(filepath)
filepath = os.path.abspath(filepath)

print("Pathlib.exists:", Path(filepath).exists())
print("os.path.exists:", os.path.exists(filepath))
print("os.access readable:", os.access(filepath, os.R_OK))

if not os.path.exists(filepath):
    print(f"Error: File does not exist or is not accessible at:\n{filepath}")
else:
    print(f"File found. You can proceed to open:\n{filepath}\n")
#dfex = rf'D:/Flood season 2024-25/09 September 2024/{filepath}.xlsm'
#trl=input(f"Enter todays reservoir level\n")
yrl=input(f"Enter yesterdays reservoir level\n")
ypl=input(f"Enter yesterdays pond level\n")
isplevel=input(f"Enter INDIRA SAGAR PROJECT RESERVOIR LEVEL\n")
ispillway= input(f"Enter INDIRA SAGAR PROJECT SPILLWAY (cumec)\n")
isph= input(f"Enter INDIRA SAGAR PROJECT P.H. (MCM)\n")

dfex=filepath
# Load the existing Excel file
wb = excel.Workbooks.Open(dfex)
ws = wb.Sheets('DATASHEET')

nf = "0.00"

# Write data to Excel at specified location, handling potential None values
cell_mapping = {
    'F3': D1_values[0],
    'K6': D1_values[1],
    'D70': D1_values[2],
    'D71': D1_values[3],
    'D73': D1_values[4],
    'D74': D1_values[5],
    'D75': D1_values[6],
    'D76': D1_values[7],
    'F73': D1_values[8],
    'F74': D1_values[9],
    'F75': D1_values[10],
    'F76': D1_values[11],
    'F77': D1_values[12],
    'H80': D1_values[13],
    'F80': D1_values[14],
    'F81': D1_values[15] if not isinstance(D1_values[15], time) else D1_values[15].strftime('%H:%M:%S'),
    'K7': D1_values[16],
    'D77': D1_values[17],
}

for cell, value in cell_mapping.items():
    if value is not None:
        ws.Range(cell).Value = value
        if cell == 'F81':
            ws.Range(cell).NumberFormat = 'hh:mm:ss'
        else:
            ws.Range(cell).NumberFormat = nf

# Writing other values to specified cells
#ws.Range('X30').Value = OF
ws.Range('F4').Value = yrl.strip()
ws.Range('F5').Value = isplevel.strip()
ws.Range('F6').Value = isph.strip()
ws.Range('G6').Value = ispillway.strip()
ws.Range('K5').Value = ypl.strip()


ws.Range('X30').Value = OF

ws.Range('I9').Value = RFV.iloc[0, 0]
ws.Range('J9').Value = RFV.iloc[0, 1]
ws.Range('I10').Value = RFV.iloc[1, 0]
ws.Range('J10').Value = RFV.iloc[1, 1]
i=0
for i in range(25):  # Assuming you have 10 rows (from 0 to 24)
    ws.Range(f'B{9 + i}').Value = CHPHSTCT.iloc[i, 0]  # B9 to B33
    ws.Range(f'C{9 + i}').Value = CHPHSTCT.iloc[i, 1]  # C9 to C33
ws.Range('F9').Value = sum(chphmwhtotal)
i=0
for i in range(30):  # Assuming you have 10 rows (from 0 to 29)
    ws.Range(f'B{37 + i}').Value = RBPHSTCT.iloc[i, 0]  # B37 to B66
    ws.Range(f'C{37 + i}').Value = RBPHSTCT.iloc[i, 1]  # C37 to C66

ws.Range('F37').Value = RBMWHFL.iloc[0, 0]
ws.Range('F42').Value = RBMWHFL.iloc[5, 0]
ws.Range('F47').Value = RBMWHFL.iloc[10, 0]
ws.Range('F52').Value = RBMWHFL.iloc[15, 0]
ws.Range('F57').Value = RBMWHFL.iloc[20, 0]
ws.Range('F62').Value = RBMWHFL.iloc[25, 0]
ws.Range('G37').Value = RBMWHFL.iloc[0, 1]
ws.Range('G42').Value = RBMWHFL.iloc[5, 1]
ws.Range('G47').Value = RBMWHFL.iloc[10, 1]
ws.Range('G52').Value = RBMWHFL.iloc[15, 1]
ws.Range('G57').Value = RBMWHFL.iloc[20, 1]
ws.Range('G62').Value = RBMWHFL.iloc[25, 1]




# Save and close the Excel file
wb.Save()
wb.Close(SaveChanges=True)

print("Data fetched from Datasheet of Google Sheet now and written to Excel file\nNow wait for few seconds for next step\n")

wb = excel.Workbooks.Open(dfex)
# Extract data from Excel as needed

ws = wb.Sheets['DATASHEET']  # Replace with your sheet name
# Example: Read data from Excel to a list

ls = ws.Range("K14").Value  # Fetches value of cell K11
inflow = ws.Range("K25").Value  # Fetches value of cell K16
chph = ws.Range("K37").Value  # Fetches value of cell K22
rbph = ws.Range("K42").Value  # Fetches value of cell K25
evaloss = ws.Range("K47").Value  # Fetches value of cell K28
outf = ws.Range("K52").Value  # Fetches value of cell K31


# Open the Google Sheet
sheet = client.open("FLOODCELL").worksheet("Average Data")
# Write data to Google Sheet
sheet.update_cell(9, 5, inflow)
sheet.update_cell(10, 5, rbph)
sheet.update_cell(11, 5, chph)
sheet.update_cell(12, 5, outf)
sheet.update_cell(13, 5, evaloss)
sheet.update_cell(14, 5, ls)

print("Calculated values from Excel file updated on Google Sheet.\n")

print(f"Now PART 2 OF PROGRAM FOR FAX ENTRY IS STARTING\n")
sheet1 = client.open("FLOODCELL").worksheet("2025 Floodcell")
gscolumnA=sheet1.get('A5:A3699')

print(f"Enter start date and time from which data is to be fetched\n")
colA=input(f"Format for entering\ndd-mm-yyyy hh:mm\n")
print(f"Note:\nData can be accessed for following range of date only from A5 to A3699 of google sheet\n")

index = None  # Initialize index
i=0
for i, row in enumerate(gscolumnA):
    if row[0] == colA:
        index = i
        break

if index is not None:
    print(f"Row number for fetching data= {index+5}")
else:
    print("Value not found.")

gsrow1 = sheet1.get('B2:EK2')
   
gsrow1= [element.split(' ')[0].strip().upper() for element in gsrow1[0]]
bargiindex= gsrow1.index('BARGI')
tawaindex= gsrow1.index('TAWA')
hoshindex=gsrow1.index('NARMADAPURAM')
ispindex=gsrow1.index('ISP')
omkarindex=gsrow1.index('OMKARESHWAR')
garudindex=gsrow1.index('GARUDESHWAR')
bharuchindex=gsrow1.index('BHARUCH')
ssdindex=gsrow1.index('SSD')

print(f"column no of bargi level ={bargiindex+2}")
print(f"column no of tawa level ={tawaindex+2}")
print(f"column no of hoshbad level ={hoshindex+2}")
print(f"column no of Isp level ={ispindex+2}")
print(f"column no of OMKARESHWAR level ={omkarindex+2}")
print(f"column no of GARUDESHWAR level={garudindex+2}")
print(f"column no of BHARUCH GB level={bharuchindex+2}")
print(f"column no of SSP level={ssdindex+2}")

df=sheet1.get('B5:EK4000')
df=pd.DataFrame(df)
ws = wb.Sheets('FAX1')

print("\nWriting values obtained from sheet into excel")
for i in range(25):
    cellb = f"C{15 + i}"  # construct cell reference (e.g., 'C15', 'C16', ...)
    cellt = f"D{15 + i}"
    cellh = f"E{15 + i}"
    celli = f"F{15 + i}"
    cello = f"G{15 + i}"
    cellssp = f"I{15 + i}"
    cellg = f"J{15 + i}"
    cellbh= f"K{15 + i}"
    ws.Range(cellb).Value = df.iloc[index + i, bargiindex]  # write value to Excel
    ws.Range(cellt).Value = df.iloc[index + i, tawaindex]
    ws.Range(cellh).Value = df.iloc[index + i, hoshindex]
    ws.Range(celli).Value = df.iloc[index + i, ispindex]
    ws.Range(cello).Value = df.iloc[index + i, omkarindex]
    ws.Range(cellssp).Value = df.iloc[index + i, ssdindex]
    ws.Range(cellg).Value = df.iloc[index + i, garudindex+3]
    ws.Range(cellbh).Value = df.iloc[index + i, bharuchindex]
       
wb.Save()    
print("\nSaved the above file and closing it")

#from openpyxl import pyperclip
# output_folder= "D:/Flood season 2024-25/RMC 8AM"
# os.makedirs(output_folder, exist_ok=True)

# wbnotepad = pd.read_excel(dfex, sheet_name='SMS').fillna('')
# wbnotepad.columns = [col if 'Unnamed' not in col else '' for col in wbnotepad.columns]
# data_str = wbnotepad.to_csv(sep='\t', index=False)
# pyperclip.copy(data_str)
# current_date = datetime.now().strftime("%d-%m-%Y")
# filename = os.path.join(output_folder, f"sms_{current_date}.txt")

# # Write the DataFrame to a Notepad file
# with open(filename, 'w') as file:
#     file.write(pyperclip.paste())

# print(f"Data has been written to {filename}")

wb.Close(False)
