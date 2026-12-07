#!/usr/bin/env python
# coding: utf-8

# In[52]:


import pandas as pd

# Define file paths
input_file = r'c:/Users/ce/Desktop/QIP Analysis/Sep/MCC Sep Lab Monitor Report.xlsx'
output_file = r'c:/Users/ce/Desktop/QIP Analysis/Sep/MCC_Sep_QIP.xlsx'

try:
    # Load the Excel file into a DataFrame
    df = pd.read_excel(input_file)

    # Remove the first two rows (A1 and A2)
    df = df.drop([0, 1]).reset_index(drop=True)

    # Define columns to keep: A, B, C, AG, AQ
    # Columns are indexed from 0; hence AG is index 32, AQ is index 42
    columns_to_keep = [df.columns[0], df.columns[1], df.columns[2], df.columns[32], df.columns[42]]
    df = df[columns_to_keep]

    # Rename columns
    df.columns = ['MCC_Order_Status', 'MCC_PatientID', 'MCC_Name', 'SampleID', 'MCC_Test_Name']

    # Save the updated DataFrame to a new Excel file
    df.to_excel(output_file, index=False)

    print(f"File updated and saved as {output_file}")

except Exception as e:
    print(f"An error occurred: {e}")


# In[53]:


import pandas as pd

# Define file paths
file1 = r'c:/Users/ce/Desktop/QIP Analysis/Sep/LIS Sep External.xlsx'
file2 = r'c:/Users/ce/Desktop/QIP Analysis/Sep/MCC_Sep_QIP.xlsx'

# Load the Excel files into DataFrames
df1 = pd.read_excel(file1)
df2 = pd.read_excel(file2)

# Merge the DataFrames based on the 'SampleID' column
merged_df = pd.merge(df1, df2, on='SampleID', how='outer')

# Define the output file path
output_file = r'c:/Users/ce/Desktop/QIP Analysis/Sep/Merged_Sep_QIP.xlsx'

# Save the merged DataFrame to a new Excel file
merged_df.to_excel(output_file, index=False)

print(f"Files merged and saved as {output_file}")


# In[54]:


import openpyxl
from datetime import datetime, timedelta

# Load the workbook and select the active worksheet
wb = openpyxl.load_workbook(r'c:/Users/ce/Desktop/QIP Analysis/Aug/Merged_Aug_QIP.xlsx')
ws = wb.active

# Define the headers
ws['Y1'] = 'TAT'
ws['Z1'] = 'Actual TAT'
ws['AA1'] = 'TAT WD'
ws['AB1'] = 'Actual TAT WD'

# Define the mapping for columns Y (days) and AA (Working days)
y_mapping = {
    'GMISC': 'varying', '1FUNG': 20, 'BRCAG': 21, 'NGTSO': 42, 'F1CDX': 42,
    'OSTR2': 21, 'OSTR7': 14, 'KTRAK': 30, 'JAK2E': 60, 'STR': 30, 'NUS2': 14,
    'PANOB': 14, 'PANOM': 14, 'WES': 56, '3BGP': 42, 'PANOC': 14, 'CNGEN': 21,
    'INVT': 42, 'NUS5': 14, 'HCVL': 0.208333333333333, '6HCVH': 28, '1HAVR': 28,
    '1HEVR': 14, 'GMTB': 0.208333333333333, '1HPVF': 14, 'CTNG': 0.208333333333333,
    'RAPS': 0.166666666666667, 'CDIFF': 0.208333333333333, 'GMRSA': 0.125,
    'CARBA': 0.208333333333333, '1MAP': 14, '1CHIP': 5, '1MELA': 30, 'BRCS': 21,
    'HRRS': 28, 'LIBRA': 28, 'LUSCE': 28, 'BRCAL': 28, 'HRD': 28, 'MSIT': 5,
    'BRCAS': 21, '1BRCA': 21, 'HRRT': 28, 'HRRB': 28, 'HRDD': 28, 'NHRRS': 28,
    'NHRRG': 28, 'BRCSJ': 28, 'BRHRT': 28, 'BRHRG': 28, 'NG500': 42, 'NGTMB': 42,
    'NG170': 42, 'NG161': 28, 'NGSHL': 10, 'SCCC': 28, 'NGCCP': 28, 'ONPDO': 28,
    'F1LDX': 42, 'ACTMF': 14, 'ACTMS': 14, 'ACTRI': 14, 'ACTC': 14, 'ACTO': 14,
    'ACTD': 14, 'ACTL': 14, 'ACTF': 14, 'ONCDX': 28, 'GBCT': 21, 'TMPUS': 28,
    'TMLBX': 28, 'TMTUO': 28, 'TMDYP': 28, 'TMMR': 28, 'ACTSS': 14, 'MLPB1': 14,
    'MLPB2': 14, 'ACTBT': 14, 'ACTBB': 14, 'ACTHT': 14, 'ACTHR': 14, 'LLHFP': 21,
    'LLH15': 21, 'MI5': 21, 'MITS': 21, 'MIT1I': 21, 'MIT2I': 21, 'IHCTM': 21,
    'MLH1': 14, 'LYNCP': 28, 'CHR1Q': 21, 'ARRAY': 21, 'SDH': 28, 'WESB': 28,
    'WEST': 'varying', 'OSTR1': 21, 'OSTR3': 21, 'OSTR4': 21, 'OSTR5': 28,
    'OSTR6': 28, 'OSTR8': 14, 'OSTR9': 14, '2BRCA': 42, 'NGS45': 42, 'NGS35': 42,
    'ODEEP': 28, 'OSELE': 28, 'PROSG': 21, 'MAMMA': 21, 'KTRAF': 14, 'SPOTM': 30,
    '1KAR': 14, 'POC': 14, 'POCP': 28, '1AMF': 14, 'CACVS': 14, '1CRMO': 14,
    'GBCR': 'varying', 'JAK2': 14, 'JAK2V': 14, '1MPL': 60, '4NPM': 30, '4FLT': 14,
    '4PML': 30, '1ALL': 14, '1AML': 14, '1RB5': 14, 'HLAB': 14, 'MYELP': 28,
    'AMLP': 28, 'MPDP': 28, '1MMYE': 28, 'FHEME': 42, 'F1HPA': 42, 'NUS1': 21,
    'NUS3': 35, 'NUS4': 7, 'NUS6': 14, 'NUS7': 14, 'NUS8': 7, 'NUS9': 21,
    'NUS10': 'call Mol', 'NUS11': 'call Mol', 'NUS12': 21, 'NPMQ': 'call Mol',
    'FCLL': 'call Mol', 'IN60': 28, 'IN75': 28, 'IN145': 28, 'INVH': 28,
    'CONGE': 28, 'CHRMA': 28, 'SCASC': 30, 'WGS': 70, 'WGST': 70, 'CLAC': 70,
    'REFFP': 70, 'RETT': '3 months', 'UPD15': '3 months', 'BTHAL': 30, 'DSEQA': 42,
    'DSEQB': 42, 'PATHA': 14, 'PBTHA': 14, 'HUNT': 42, 'FRAGX': 42, 'MYOTD': 42,
    'SCATY': 42, 'YCHR': 42, 'METPR': 42, 'ACHON': 42, 'KENND': 42, 'CRAN': 42,
    'SCRAN': 42, 'ADHYP': 42, 'DUCHE': 'call Mol', 'SMACT': 42, 'SMADD': 'call Mol',
    '1HFEG': 7, '1CHC': 14, '3BGD': 42, '3BGT': 42, '3BEP': 42, '3BED': 42,
    '3BET': 42, '3BVP': 14, '3BVS': 14, '3BVPS': 14, 'SILVE': 42, 'HELI': 21
    
}

aa_mapping = {
    'CMVO': 2, 'BKVL': 3, 'NPCG': 5, 'MOTT': 10, '1VZVP': 3, '1TROP': 3,
    '1DZC': 2, '1TPCR': 3, 'SPDL1': 3, 'APEXL': 10, 'T790M': 7, 'RASM': 7,
    'CRCP': 7, '1MSI': 7, 'NGLPT': 5, 'NGCOL': 5, 'ONLLM': 'varying', 'OPBRG': 15,
    'APEX': 10, 'COMPS': 10, 'HER2': 7, '1EWSR': 7, '1PDL1': 3, 'LYMPB': 7,
    'BCRAB': 7, '9BMC': 10, 'CHRAN': 10, 'MYELD': 15, 'OSG': 15, 'ONCMP': 10,
    'OMPNB': 7, 'OAMLC': 10, 'OAMLN': 15, 'OAMLF': 15, 'OALLF': 15, 'VNIPT': 10,
    'NIP20': 7, 'THAAP': 14, 'ABTHD': 14, 'LPCR': 3, '13NIC': 10, 'ONCC': 15,
    'NIPT': 10, 'PLAA': 7, 'GMISC': 'varying', '2BRAF': 7, 'METT': 'varying',
    'ONCEP': 'varying', 'ORUNX': 'varying', 'THABP': 14, 'CMVL': 3, '1EBVP': 3,
    'HBVL': 7, 'HIVL': 4, 'C10Q': 10, 'HRNA': 7, 'HPVL': 5, 'APTP': 7, 'TBW': 7,
    'QGAV': 7, 'BGV': 10, 'OAMF': 7, 'TRODE': 15, 'ENH': 15, 'MPTX': 15,
    'ALTEQ': 15, 'SKER': 15, 'ATU': 15, 'THIN': 14, 'ABEC': 14, 'ALTO': 14,
    'TUBE': 7, 'SCS': 15, 'LCM': 15, 'INCRT': 15, 'NPM': 10, 'HRMS': 10, 'OAMP': 10,
    'HPOT': 10, 'MPOT': 7, 'NIMD': 10, 'PTCA': 7, 'RTHA': 7, 'RRD': 10,
    'NGRT': 10, 'SCCA': 10, 'ALAM': 7, 'NANC': 10, 'NTST': 10, 'APAN': 10,
    'LRL': 10, 'RACE': 10, 'EGS': 7, 'SUGR': 10, '1NPM': 10, 'NLR': 10, 'CLPD': 15,
    'NMLM': 10, 'REAB': 15, 'PSR': 15, 'TB': 7, '1HSV': 3, 'UVEIT': 1, '1LEPT': 3,
    'ONCFM': 15, 'ONP28': 10, 'OTMSI': 10, 'OPMLR': 10, 'OC67M': 10, 'PIK3F': 7,
    'OBRCA': 15, 'EXT1': 21, 'CHRP': 21, '1FXXY': 7, 'UAA': 7, 'FEMCK': 5, 'HER2': 7,
    'NG52P': 15, 'ONAVA': 7, 'MEGFR': 7, 'NIPS': 7, 'BAIMR': 5

}



# Iterate through rows and update columns V and X based on values in column H
for row in range(2, ws.max_row + 1):
    h_value = ws[f'H{row}'].value
    ws[f'Y{row}'].value = y_mapping.get(h_value, 'Not Found')
    ws[f'AA{row}'].value = aa_mapping.get(h_value, 'Not Found')

# Define the date to exclude
exclude_date = datetime(2024, 8, 31)

# Function to calculate TAT excluding weekends and specific date
def calculate_tat_excluding_weekends(start_time, end_time):
    if not start_time or not end_time:
        return None
    
    total_days = 0
    current_day = start_time

    while current_day < end_time:
        if current_day.date() != exclude_date.date() and current_day.weekday() < 5:
            if current_day.date() == end_time.date():
                total_days += (end_time - current_day).total_seconds() / 86400
                break
            else:
                next_day = min(end_time, current_day + timedelta(days=1))
                total_days += (next_day - current_day).total_seconds() / 86400
                current_day = next_day
        else:
            current_day += timedelta(days=1)

    return total_days

# Function to calculate TAT including weekends but excluding specific date
def calculate_tat_including_weekends(start_time, end_time):
    if not start_time or not end_time:
        return None
    
    if start_time.date() == exclude_date.date():
        start_time += timedelta(days=1)
    if end_time.date() == exclude_date.date():
        end_time += timedelta(days=1)
    
    total_days = (end_time - start_time).days
    if total_days == 0:
        total_seconds = (end_time - start_time).seconds
        return total_seconds / 86400  # Convert seconds to days
    
    return total_days + (end_time - start_time).seconds / 86400  # Convert seconds to days and add to total days

# Iterate through rows and calculate TAT
for row in range(2, ws.max_row + 1):
    q_value = ws[f'Q{row}'].value  # Start date and time
    s_value = ws[f'S{row}'].value  # End date and time
    
    if isinstance(q_value, datetime) and isinstance(s_value, datetime):
        tat_excl_wknds = calculate_tat_excluding_weekends(q_value, s_value)
        tat_incl_wknds = calculate_tat_including_weekends(q_value, s_value)
        
        ws[f'AB{row}'].value = round(tat_excl_wknds, 1)  # Record TAT in column AB rounded to 1 decimal
        ws[f'Z{row}'].value = round(tat_incl_wknds, 1)  # Record TAT in column Z rounded to 1 decimal

# Save the workbook with changes
wb.save(r'c:/Users/ce/Desktop/QIP Analysis/Sep/Merged_Sep_QIP_updated.xlsx')


# In[55]:


import pandas as pd

# Define the file path
input_file = r'c:/Users/ce/Desktop/QIP Analysis/Sep/Merged_Sep_QIP_updated.xlsx'

# Load the Excel file into a DataFrame
df = pd.read_excel(input_file)

# Ensure the 27th column exists and give it a header called Within_TAT
if 'Within_TAT' not in df.columns:
    df.insert(26, 'Within_TAT', '')

# Ensure the 30th column exists and give it a header called Within_TAT_WD
if 'Within_TAT_WD' not in df.columns:
    df.insert(29, 'Within_TAT_WD', '')

# Function to apply the conditions for Within_TAT
def check_within_tat(row):
    try:
        tat_value = float(row['TAT'])
        actual_tat_value = float(row['Actual TAT'])
        
        if tat_value - actual_tat_value >= 0:
            return 'Yes'
        else:
            return 'No'
    except ValueError:
        if row['TAT'] == 'Not Found':
            return ''
        else:
            return ''

# Function to apply the conditions for Within_TAT_WD
def check_within_tat_wd(row):
    try:
        tat_wd_value = float(row['TAT WD'])
        actual_tat_wd_value = float(row['Actual TAT WD'])
        
        if tat_wd_value - actual_tat_wd_value >= 0:
            return 'Yes'
        else:
            return 'No'
    except ValueError:
        if row['TAT WD'] == 'Not Found':
            return ''
        else:
            return ''

# Apply the functions to each row in the DataFrame
df['Within_TAT'] = df.apply(check_within_tat, axis=1)
df['Within_TAT_WD'] = df.apply(check_within_tat_wd, axis=1)

# Save the updated DataFrame back to the Excel file
df.to_excel(input_file, index=False)

print(f"File updated and saved as {input_file}")


# In[56]:


import pandas as pd

# Define the file path
input_file = r'c:/Users/ce/Desktop/QIP Analysis/Sep/Merged_Sep_QIP_updated.xlsx'

# Load the Excel file into a DataFrame
df = pd.read_excel(input_file)

# Ensure the 27th column exists and give it a header called Within_TAT
if len(df.columns) < 27:
    raise ValueError("The file does not have enough columns.")
df.columns.values[26] = 'Within_TAT'

# Ensure the 30th column exists and give it a header called Within_TAT_WD
if len(df.columns) < 30:
    raise ValueError("The file does not have enough columns.")
df.columns.values[29] = 'Within_TAT_WD'

# Ensure the 31st column exists and give it a header called Combined
if len(df.columns) < 31:
    df.insert(30, 'Combined', '')

# Function to apply the conditions for Within_TAT
def check_within_tat(row):
    tat_value = row['TAT']
    actual_tat_value = row['Actual TAT']
    
    if isinstance(tat_value, (int, float)) and isinstance(actual_tat_value, (int, float)):
        if tat_value - actual_tat_value >= 0:
            return 'Yes'
        else:
            return 'No'
    elif tat_value == 'Not Found':
        return ''
    else:
        return ''

# Function to apply the conditions for Within_TAT_WD
def check_within_tat_wd(row):
    tat_wd_value = row['TAT WD']
    actual_tat_wd_value = row['Actual TAT WD']
    
    if isinstance(tat_wd_value, (int, float)) and isinstance(actual_tat_wd_value, (int, float)):
        if tat_wd_value - actual_tat_wd_value >= 0:
            return 'Yes'
        else:
            return 'No'
    elif tat_wd_value == 'Not Found':
        return ''
    else:
        return ''

# Apply the functions to each row in the DataFrame
df['Within_TAT'] = df.apply(check_within_tat, axis=1)
df['Within_TAT_WD'] = df.apply(check_within_tat_wd, axis=1)

# Function to determine the Combined column
def check_combined(row):
    if row['Within_TAT'] == 'Yes' or row['Within_TAT_WD'] == 'Yes':
        return 'Yes'
    elif row['Within_TAT'] == 'No' or row['Within_TAT_WD'] == 'No':
        return 'No'
    else:
        return ''

# Apply the function to determine the Combined column
df['Combined'] = df.apply(check_combined, axis=1)

# Save the updated DataFrame back to the Excel file
df.to_excel(input_file, index=False)

print(f"File updated and saved as {input_file}")


# In[ ]:




