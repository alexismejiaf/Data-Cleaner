import sys
import pandas as pd
sys.stdout.reconfigure(encoding='utf-8')

from data_cleaner import SurveyStructureParser

# Load the data
df = pd.read_excel('Analisis de Necesidades SAN corredor seco A02.xlsx')

# Parse the structure
parser = SurveyStructureParser('Encuesta Analisis SAN corredor Seco A02 (1).docx')
parser.parse()

# The question from .docx
granos_q = "Actualmente ¿De qué tipo de granos tiene reserva de granos básicos para consumo en el hogar?"

# The column from .xlsx
granos_col = "Actualmente ¿De qué tipo de granos tiene reserva de granos básicos para consumo en el hogar? "

print(f".docx question: '{granos_q}'")
print(f"Length: {len(granos_q)}")
print()
print(f".xlsx column:   '{granos_col}'")
print(f"Length: {len(granos_col)}")
print()
print(f"Are they equal: {granos_q == granos_col}")
print(f"Stripped equal: {granos_q.strip() == granos_col.strip()}")
print()

# Try to find matching column
matched = parser.find_matching_column(granos_q, df.columns.tolist())
print(f"find_matching_column result: {matched}")
print()

# Check if the column is in the DataFrame
print(f"Column exists in DataFrame: {granos_col in df.columns}")
