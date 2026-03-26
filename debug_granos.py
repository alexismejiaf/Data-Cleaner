import sys
import pandas as pd
sys.stdout.reconfigure(encoding='utf-8')

from data_cleaner import SurveyStructureParser

# Load the data
df = pd.read_excel('Analisis de Necesidades SAN corredor seco A02.xlsx')

# Parse the structure
parser = SurveyStructureParser('Encuesta Analisis SAN corredor Seco A02 (1).docx')
parser.parse()

# Find columns about granos
granos_cols = [col for col in df.columns if 'granos' in col.lower() and 'reserva' in col.lower()]

print(f"Found {len(granos_cols)} column(s) about granos in Excel file:\n")

for col in granos_cols:
    print(f"Column from Excel: '{col}'")
    print(f"Length: {len(col)}")
    print(f"Last char ASCII: {ord(col[-1])}")
    print()
    
    # Try to find matching question
    matched = parser.find_matching_column(col)
    
    print(f"Matched question: {matched}")
    if matched:
        print(f"Is multi-select: {parser.is_multi_select(matched)}")
    else:
        print("ERROR: No match found!")
    print()
    
    # Show some data
    print("Sample values:")
    for i, val in enumerate(df[col].dropna().head(3), 1):
        print(f"  {i}. '{val}'")
    print()
