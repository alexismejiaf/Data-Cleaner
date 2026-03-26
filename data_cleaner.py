"""
Data Cleaner for Survey Data
Processes survey data with multi-value fields for Power BI analysis
Can use survey structure from .docx to intelligently process data
"""

import pandas as pd
import numpy as np
import re
import sys
import argparse
from pathlib import Path
from docx import Document
import warnings
warnings.filterwarnings('ignore')


class SurveyStructureParser:
    """Parse survey structure from .docx file"""
    
    def __init__(self, docx_path):
        self.docx_path = Path(docx_path)
        self.questions = {}
        self.single_choice_questions = []  # (unica)
        self.multi_choice_questions = []   # (Multiple)
        self.open_questions = []           # (abierta)
        
    def parse(self):
        """Parse the .docx file to extract survey structure"""
        print(f"📋 Parsing survey structure from: {self.docx_path.name}")
        
        doc = Document(self.docx_path)
        current_question = None
        current_options = []
        current_type = None  # 'unica', 'multiple', 'abierta'
        
        for para in doc.paragraphs:
            text = para.text.strip()
            
            if not text:
                continue
            
            # Detect question type markers
            question_type = None
            if '(unica)' in text.lower() or '(única)' in text.lower():
                question_type = 'unica'
            elif '(multiple)' in text.lower() or '(múltiple)' in text.lower():
                question_type = 'multiple'
            elif '(abierta)' in text.lower():
                question_type = 'abierta'
            
            # Detect question (contains ¿ or ? or ends with ?)
            if '¿' in text or text.endswith('?') or text.endswith('?required') or question_type:
                # Save previous question
                if current_question:
                    self.questions[current_question] = {
                        'options': current_options.copy(),
                        'type': current_type,
                        'is_multi_choice': current_type == 'multiple'
                    }
                
                # Clean question text - remove markers
                current_question = text.replace('required', '').strip()
                current_question = re.sub(r'\(unica\)|\(única\)|\(multiple\)|\(múltiple\)|\(abierta\)', '', current_question, flags=re.IGNORECASE).strip()
                current_options = []
                current_type = question_type
                
            # Detect answer options (start with number like "1.", "2.")
            elif re.match(r'^\d+\.', text):
                option = re.sub(r'^\d+\.\s*', '', text).strip()
                current_options.append(option)
        
        # Save last question
        if current_question:
            self.questions[current_question] = {
                'options': current_options.copy(),
                'type': current_type,
                'is_multi_choice': current_type == 'multiple'
            }
        
        # Categorize questions
        for question, info in self.questions.items():
            if info['type'] == 'unica':
                self.single_choice_questions.append(question)
            elif info['type'] == 'multiple':
                self.multi_choice_questions.append(question)
            elif info['type'] == 'abierta':
                self.open_questions.append(question)
            elif info.get('is_multi_choice'):
                # Fallback for old detection
                self.multi_choice_questions.append(question)
            else:
                self.open_questions.append(question)
        
        print(f"   ✓ Found {len(self.questions)} questions")
        print(f"   ✓ Single-choice (unica): {len(self.single_choice_questions)}")
        print(f"   ✓ Multi-choice (Multiple): {len(self.multi_choice_questions)}")
        print(f"   ✓ Open-ended (abierta): {len(self.open_questions)}")
        
        return self
    
    def find_matching_column(self, column_name):
        """Find which question this column matches"""
        # Normalize: remove special whitespace, strip, lowercase
        column_clean = ' '.join(column_name.strip().lower().split())
        
        best_match = None
        best_score = 0
        
        for question in self.questions.keys():
            question_clean = ' '.join(question.strip().lower().split())
            
            # Check for exact match first
            if column_clean == question_clean:
                return question
            
            # Try to match key parts of the question
            question_words = set(re.findall(r'\w+', question_clean))
            column_words = set(re.findall(r'\w+', column_clean))
            
            # Calculate overlap score
            overlap = len(question_words & column_words)
            total_words = len(column_words)
            
            # Score: number of overlapping words + percentage match
            if total_words > 0:
                score = overlap + (overlap / total_words)
                
                # Keep track of best match
                if score > best_score and overlap >= 3:  # At least 3 words must match
                    best_score = score
                    best_match = question
        
        return best_match
    
    def is_multi_select(self, question):
        """Check if question allows multiple selections"""
        if not question:
            return False
        
        # Check if marked as multiple in structure
        if question in self.questions:
            return self.questions[question].get('type') == 'multiple'
        
        # Fallback to old detection
        question_lower = question.lower()
        multi_indicators = ['tres', 'cinco', 'varios', 'cuales', 'cuáles', 'múltiples']
        return any(indicator in question_lower for indicator in multi_indicators)
    
    def is_single_select(self, question):
        """Check if question is single selection (unica)"""
        if not question:
            return False
        
        if question in self.questions:
            return self.questions[question].get('type') == 'unica'
        return False
    
    def is_open_ended(self, question):
        """Check if question is open-ended (abierta)"""
        if not question:
            return False
        
        if question in self.questions:
            return self.questions[question].get('type') == 'abierta'
        return False
    
    def get_valid_options(self, question):
        """Get valid answer options for a question"""
        if question in self.questions:
            return self.questions[question]['options']
        return []


class SurveyDataCleaner:
    def __init__(self, input_file, structure_file=None):
        self.input_file = Path(input_file)
        self.structure_file = Path(structure_file) if structure_file else None
        self.df = None
        self.df_expanded = None
        self.structure_parser = None
        
        # Spanish connecting words to remove from open responses
        self.connecting_words = [
            'y', 'o', 'de', 'del', 'la', 'el', 'los', 'las', 'un', 'una', 
            'unos', 'unas', 'al', 'para', 'por', 'con', 'sin', 'sobre',
            'entre', 'hasta', 'desde', 'en', 'a', 'que', 'como'
        ]
        
        # Multi-value columns (will be auto-detected if structure file provided)
        self.multi_value_columns = []
    
    def load_structure(self):
        """Load and parse survey structure from .docx file"""
        if not self.structure_file or not self.structure_file.exists():
            print("ℹ️  No structure file provided - using auto-detection")
            return self
        
        try:
            self.structure_parser = SurveyStructureParser(self.structure_file)
            self.structure_parser.parse()
            return self
        except Exception as e:
            print(f"⚠️  Warning: Could not parse structure file: {str(e)}")
            print("   Falling back to auto-detection")
            return self
    
    def load_data(self):
        """Load data from CSV or XLSX file"""
        print(f"📂 Loading data from: {self.input_file.name}")
        
        if self.input_file.suffix.lower() == '.csv':
            # Try different encodings
            for encoding in ['utf-8', 'latin-1', 'iso-8859-1', 'cp1252']:
                try:
                    self.df = pd.read_csv(self.input_file, encoding=encoding, low_memory=False)
                    print(f"   ✓ Loaded with {encoding} encoding")
                    break
                except:
                    continue
        else:
            self.df = pd.read_excel(self.input_file)
        
        print(f"   ✓ Loaded {len(self.df)} rows and {len(self.df.columns)} columns")
        return self
    
    def fix_encoding(self, text):
        """Fix encoding issues in text"""
        if pd.isna(text) or not isinstance(text, str):
            return text
        
        # Fix ¿ at the beginning of questions
        text = re.sub(r'�([^?]+\?)', r'¿\1', text)
        
        # Fix ñ in common Spanish words
        text = re.sub(r'a�os', 'años', text)
        text = re.sub(r'caba�as', 'cabañas', text)
        text = re.sub(r'ni�os', 'niños', text)
        text = re.sub(r'ni�as', 'niñas', text)
        text = re.sub(r'ense�ar', 'enseñar', text)
        text = re.sub(r'compa�ia', 'compañía', text)
        text = re.sub(r'espa�ol', 'español', text)
        text = re.sub(r'monta�a', 'montaña', text)
        text = re.sub(r'ba�o', 'baño', text)
        text = re.sub(r'sue�o', 'sueño', text)
        text = re.sub(r'oto�o', 'otoño', text)
        text = re.sub(r'peque�o', 'pequeño', text)
        text = re.sub(r'da�o', 'daño', text)
        
        # Generic ñ replacement for pattern like "X�X" where it's between letters
        text = re.sub(r'([a-záéíóú])�([a-záéíóú])', r'\1ñ\2', text)
        
        return text
    
    def clean_text(self, text, is_open_response=False):
        """Clean and standardize text"""
        if pd.isna(text):
            return text
        
        if not isinstance(text, str):
            return text
        
        # Replace --- with No Aplica
        if text.strip() == '---':
            return 'No Aplica'
        
        # Fix encoding
        text = self.fix_encoding(text)
        
        # For open responses, remove connecting words
        if is_open_response:
            words = text.split()
            words = [w for w in words if w.lower() not in self.connecting_words]
            text = ' '.join(words)
        
        # Standardize: lowercase, replace underscores, clean spaces
        text = text.lower().strip()
        text = text.replace('_', ' ')
        text = re.sub(r'\s+', ' ', text)  # Multiple spaces to single space
        
        # Capitalize first letter (preserving accent marks)
        if text:
            text = text[0].upper() + text[1:]
        
        return text
    
    def clean_column_names(self):
        """Clean and fix encoding in column names"""
        print("🔧 Cleaning column names...")
        self.df.columns = [self.fix_encoding(col) for col in self.df.columns]
        print(f"   ✓ Column names cleaned")
        return self
    
    def clean_data(self):
        """Clean all data in the dataframe"""
        print("🧹 Cleaning data...")
        
        # Identify open response columns
        open_response_cols = [col for col in self.df.columns if 'especif' in col.lower()]
        
        # Identify Multiple columns for special handling
        multi_choice_cols = []
        
        # Use structure to identify column types
        if self.structure_parser:
            for col in self.df.columns:
                question = self.structure_parser.find_matching_column(col)
                if question:
                    if self.structure_parser.is_open_ended(question):
                        if col not in open_response_cols:
                            open_response_cols.append(col)
                            print(f"      - Open-ended (abierta): {col[:50]}")
                    elif self.structure_parser.is_multi_select(question):
                        multi_choice_cols.append(col)
        
        total_cols = len(self.df.columns)
        for idx, col in enumerate(self.df.columns, 1):
            if idx % 20 == 0:
                print(f"   Processing column {idx}/{total_cols}...")
            
            is_open = col in open_response_cols
            self.df[col] = self.df[col].apply(lambda x: self.clean_text(x, is_open))
        
        # Capitalize each word in ALL columns (unica, multiple, abierta)
        for col in self.df.columns:
            def capitalize_all_words(value):
                if pd.isna(value) or not isinstance(value, str):
                    return value
                
                # Split by comma and capitalize each word in each option
                if ',' in value:
                    options = value.split(',')
                    capitalized = []
                    for option in options:
                        words = option.strip().split()
                        cap_words = [w.capitalize() for w in words]
                        capitalized.append(' '.join(cap_words))
                    return ','.join(capitalized)
                else:
                    # Single value - capitalize each word
                    words = value.strip().split()
                    return ' '.join(w.capitalize() for w in words)
            
            self.df[col] = self.df[col].apply(capitalize_all_words)
        
        print(f"   ✓ Cleaned {total_cols} columns")
        return self
    
    def standardize_multi_value_format(self):
        """Convert space-separated multi-values to comma-separated format"""
        print("🔄 Standardizing multi-value format based on question types...")
        
        converted_count = 0
        single_choice_count = 0
        
        # Process columns based on their question type
        for col in self.df.columns:
            if not self.structure_parser:
                # Fallback to auto-detection if no structure
                continue
            
            question = self.structure_parser.find_matching_column(col)
            
            if not question:
                continue
            
            # Handle (unica) - single choice, don't modify
            if self.structure_parser.is_single_select(question):
                single_choice_count += 1
                continue
            
            # Handle (Multiple) - convert to comma-separated and capitalize
            if self.structure_parser.is_multi_select(question):
                def convert_multiple(value):
                    if pd.isna(value) or value in ['no aplica', 'nan', '']:
                        return value
                    
                    if not isinstance(value, str):
                        return value
                    
                    # If already comma-separated without numbers, keep as is
                    if ',' in value and not re.search(r'\d+\.', value):
                        values = [v.strip().capitalize() for v in value.split(',')]
                        return ','.join(values)
                    
                    # Check if value has numbered format (1., 2., etc.)
                    if re.search(r'\d+\.', value):
                        # Split by numbered options (1., 2., 3., etc.)
                        parts = re.split(r'\d+\.\s*', value)
                        # First part is usually empty (before "1."), filter it out
                        values = []
                        for part in parts:
                            if part.strip():
                                # Replace underscores with spaces first
                                part_clean = part.strip().replace('_', ' ')
                                # Capitalize each word in the option
                                words = part_clean.split()
                                capitalized = ' '.join(w.capitalize() for w in words)
                                values.append(capitalized)
                    else:
                        # Detect delimiter: underscore or plain space
                        # If has underscores, options are space-separated with underscores inside
                        # If no underscores, options are space-separated words
                        
                        if '_' in value:
                            # Space-separated options, underscores within options
                            # Split by spaces, but keep underscored parts together
                            raw_options = value.split()
                            values = []
                            
                            for opt in raw_options:
                                # Replace underscores with spaces and capitalize each word
                                words = opt.split('_')
                                formatted = ' '.join(w.capitalize() for w in words if w)
                                values.append(formatted)
                        else:
                            # Simple space-separated words (each word is a separate option)
                            # "maiz frijol arroz" -> "Maiz,Frijol,Arroz"
                            values = [w.capitalize() for w in value.split() if w]
                    
                    if len(values) > 1:
                        return ','.join(values)
                    elif len(values) == 1:
                        return values[0]
                    
                    return value
                
                self.df[col] = self.df[col].apply(convert_multiple)
                converted_count += 1
                print(f"      - Multiple: {col[:55]}")
            
            # Handle (abierta) - open-ended, handled separately in clean_data
        
        # If no structure parser, use auto-detection for backward compatibility
        if not self.structure_parser:
            print("   Using auto-detection (no structure markers found)...")
            for col in self.df.columns:
                sample = self.df[col].dropna().head(50)
                
                if len(sample) == 0:
                    continue
                
                # Check if values look like space-separated multi-values
                def looks_like_multi_value(value):
                    if not isinstance(value, str):
                        return False
                    
                    if ',' in value:
                        return False
                    
                    if value in ['no aplica', 'nan', ''] or len(value) < 5:
                        return False
                    
                    words = value.split()
                    if len(words) < 2:
                        return False
                    
                    has_underscores = '_' in value
                    has_punctuation = any(p in value for p in ['.', '!', '?', ';', ':'])
                    
                    if has_underscores and not has_punctuation:
                        return True
                    
                    avg_word_len = sum(len(w) for w in words) / len(words)
                    mostly_lowercase = sum(1 for w in words if w.islower() or '_' in w) / len(words) > 0.7
                    
                    return avg_word_len < 15 and mostly_lowercase and len(words) <= 10
                
                multi_value_ratio = sample.apply(looks_like_multi_value).mean()
                
                if multi_value_ratio > 0.3:
                    def convert_to_comma(value):
                        if pd.isna(value) or value == 'no aplica':
                            return value
                        
                        if looks_like_multi_value(value):
                            return ','.join(value.split())
                        
                        return value
                    
                    self.df[col] = self.df[col].apply(convert_to_comma)
                    converted_count += 1
        
        if converted_count > 0:
            print(f"   ✓ Converted {converted_count} (Multiple) columns to comma-separated format")
        if single_choice_count > 0:
            print(f"   ✓ Preserved {single_choice_count} (unica) columns unchanged")
        if converted_count == 0 and single_choice_count == 0:
            print("   ✓ All columns already in correct format")
        
        return self
    
    def remove_duplicates(self):
        """Remove exact duplicate rows"""
        print("🔍 Removing duplicate rows...")
        initial_count = len(self.df)
        self.df = self.df.drop_duplicates()
        removed = initial_count - len(self.df)
        print(f"   ✓ Removed {removed} duplicate rows")
        return self
    
    def identify_multi_value_columns(self):
        """Identify columns with multi-value data using structure or auto-detection"""
        multi_val_cols = []
        
        # If we have structure, use it
        if self.structure_parser:
            print("   Using structure file to identify multi-value columns...")
            
            for col in self.df.columns:
                question = self.structure_parser.find_matching_column(col)
                
                if question and self.structure_parser.is_multi_select(question):
                    multi_val_cols.append(col)
                    print(f"      - {col[:60]}")
        
        # Fall back to auto-detection
        if not multi_val_cols:
            print("   Auto-detecting multi-value columns...")
            
            for col in self.df.columns:
                # Check if column has comma-separated values
                sample = self.df[col].dropna().head(100)
                if len(sample) > 0:
                    # Check for comma-separated values
                    comma_ratio = sample.apply(
                        lambda x: ',' in str(x) if isinstance(x, str) else False
                    ).mean()
                    
                    # If more than 30% of samples have commas, it's multi-value
                    if comma_ratio > 0.3:
                        multi_val_cols.append(col)
        
        return multi_val_cols
    
    def expand_multi_value_columns(self):
        """Expand multi-value columns to long format for Power BI"""
        print("📊 Expanding multi-value columns to long format...")
        
        # Identify multi-value columns
        multi_val_cols = self.identify_multi_value_columns()
        
        if not multi_val_cols:
            print("   ℹ No multi-value columns detected")
            self.df_expanded = self.df.copy()
            return self
        
        print(f"   Found {len(multi_val_cols)} multi-value columns")
        
        # Create expanded datasets for each multi-value column
        expanded_tables = {}
        
        for col in multi_val_cols:
            print(f"   Expanding: {col[:50]}...")
            
            # Create a table with expanded values
            expanded_rows = []
            
            for idx, row in self.df.iterrows():
                value = row[col]
                
                if pd.isna(value) or value == 'no aplica':
                    # Keep single row with No Aplica
                    expanded_rows.append({
                        'record_id': row['formid'] if 'formid' in row else idx,
                        'column_name': col,
                        'value': 'no aplica',
                        'original_value': 'no aplica'
                    })
                elif isinstance(value, str):
                    # Split by comma and create multiple rows
                    values = [v.strip() for v in value.split(',')]
                    if len(values) > 1:
                        for val in values:
                            if val.strip():  # Skip empty strings
                                expanded_rows.append({
                                    'record_id': row['formid'] if 'formid' in row else idx,
                                    'column_name': col,
                                    'value': val.strip(),
                                    'original_value': value
                                })
                    else:
                        # Single value, keep as is
                        expanded_rows.append({
                            'record_id': row['formid'] if 'formid' in row else idx,
                            'column_name': col,
                            'value': value,
                            'original_value': value
                        })
                else:
                    expanded_rows.append({
                        'record_id': row['formid'] if 'formid' in row else idx,
                        'column_name': col,
                        'value': str(value),
                        'original_value': str(value)
                    })
            
            expanded_tables[col] = pd.DataFrame(expanded_rows)
        
        # Combine all expanded tables
        self.df_expanded = pd.concat(expanded_tables.values(), ignore_index=True)
        
        print(f"   ✓ Created expanded table with {len(self.df_expanded)} rows")
        return self
    
    def export_data(self, output_dir=None):
        """Export cleaned data to both XLSX and CSV"""
        if output_dir is None:
            output_dir = self.input_file.parent
        
        output_dir = Path(output_dir)
        output_dir.mkdir(exist_ok=True)
        
        # Base filename
        base_name = self.input_file.stem + "_cleaned"
        
        print(f"💾 Exporting cleaned data...")
        
        # Export main cleaned data
        xlsx_file = output_dir / f"{base_name}.xlsx"
        csv_file = output_dir / f"{base_name}.csv"
        
        self.df.to_excel(xlsx_file, index=False, engine='openpyxl')
        self.df.to_csv(csv_file, index=False, encoding='utf-8-sig')
        
        print(f"   ✓ Main data exported:")
        print(f"      - {xlsx_file.name}")
        print(f"      - {csv_file.name}")
        
        # Export expanded multi-value data if exists
        if self.df_expanded is not None and len(self.df_expanded) > 0:
            xlsx_expanded = output_dir / f"{base_name}_expanded.xlsx"
            csv_expanded = output_dir / f"{base_name}_expanded.csv"
            
            self.df_expanded.to_excel(xlsx_expanded, index=False, engine='openpyxl')
            self.df_expanded.to_csv(csv_expanded, index=False, encoding='utf-8-sig')
            
            print(f"   ✓ Expanded data exported:")
            print(f"      - {xlsx_expanded.name}")
            print(f"      - {csv_expanded.name}")
        
        return self
    
    def get_summary(self):
        """Print summary statistics"""
        print("\n" + "="*60)
        print("📈 CLEANING SUMMARY")
        print("="*60)
        print(f"Total records: {len(self.df)}")
        print(f"Total columns: {len(self.df.columns)}")
        print(f"\nMissing values by column:")
        missing = self.df.isna().sum()
        missing = missing[missing > 0].sort_values(ascending=False).head(10)
        if len(missing) > 0:
            for col, count in missing.items():
                print(f"  - {col[:50]}: {count} ({count/len(self.df)*100:.1f}%)")
        else:
            print("  No missing values!")
        
        if self.df_expanded is not None:
            print(f"\nExpanded multi-value records: {len(self.df_expanded)}")
            print(f"Unique columns expanded: {self.df_expanded['column_name'].nunique()}")
        
        print("="*60)


def get_input_file():
    """Get input file from user interactively"""
    print("\n📂 Please provide the data file (.xlsx):")
    print("   You can drag and drop the file here, or paste the full path")
    print("   Supported formats: .xlsx, .xls, .csv")
    
    while True:
        user_input = input("\n   File path: ").strip()
        
        # Remove quotes if user added them
        user_input = user_input.strip('"').strip("'")
        
        file_path = Path(user_input)
        
        if file_path.exists() and file_path.is_file():
            if file_path.suffix.lower() in ['.xlsx', '.xls', '.csv']:
                return file_path
            else:
                print(f"   ❌ Unsupported format: {file_path.suffix}")
                print("   Please provide a .xlsx, .xls, or .csv file")
        else:
            print(f"   ❌ File not found: {user_input}")
            print("   Please check the path and try again")


def get_structure_file():
    """Get structure file from user interactively"""
    print("\n📋 Do you have a survey structure file (.docx)?")
    print("   This helps the cleaner understand your survey better")
    
    response = input("\n   Use structure file? (y/n): ").strip().lower()
    
    if response not in ['y', 'yes']:
        return None
    
    print("\n📂 Please provide the structure file (.docx):")
    print("   You can drag and drop the file here, or paste the full path")
    
    while True:
        user_input = input("\n   File path: ").strip()
        
        # Remove quotes if user added them
        user_input = user_input.strip('"').strip("'")
        
        file_path = Path(user_input)
        
        if file_path.exists() and file_path.is_file():
            if file_path.suffix.lower() == '.docx':
                return file_path
            else:
                print(f"   ❌ Unsupported format: {file_path.suffix}")
                print("   Please provide a .docx file")
        else:
            print(f"   ❌ File not found: {user_input}")
            print("   Please check the path and try again")


def parse_arguments():
    """Parse command-line arguments"""
    parser = argparse.ArgumentParser(
        description='Clean survey data with multi-value fields for Power BI analysis',
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Examples:
  python data_cleaner.py data.xlsx -s structure.docx
  python data_cleaner.py survey_data.xlsx -s survey_structure.docx
  python data_cleaner.py "C:/path/to/survey data.xlsx" -s "C:/path/to/structure.docx"
  python data_cleaner.py data.xlsx -s structure.docx -o output_folder
  python data_cleaner.py data.xlsx -s structure.docx --no-expand
        """
    )
    
    parser.add_argument(
        'input_file',
        nargs='?',
        help='Path to input data file (.xlsx, .xls, or .csv)'
    )
    
    parser.add_argument(
        '-s', '--structure',
        dest='structure_file',
        required=False,
        help='Path to survey structure file (.docx) - RECOMMENDED for better multi-value field detection'
    )
    
    parser.add_argument(
        '-o', '--output',
        dest='output_dir',
        help='Output directory for cleaned files (default: same as input file)'
    )
    
    parser.add_argument(
        '--no-expand',
        action='store_true',
        help='Skip expanding multi-value columns'
    )
    
    return parser.parse_args()


def main():
    """Main execution function"""
    print("\n" + "="*60)
    print("🚀 SURVEY DATA CLEANER")
    print("="*60 + "\n")
    
    # Parse command-line arguments
    args = parse_arguments()
    
    # Get input file
    if args.input_file:
        input_file = Path(args.input_file)
        if not input_file.exists():
            print(f"❌ Error: File not found: {args.input_file}")
            sys.exit(1)
        if input_file.suffix.lower() not in ['.xlsx', '.xls', '.csv']:
            print(f"❌ Error: Unsupported format: {input_file.suffix}")
            print("   Supported formats: .xlsx, .xls, .csv (prefer .xlsx)")
            sys.exit(1)
    else:
        # Interactive mode
        input_file = get_input_file()
    
    # Get structure file
    if args.structure_file:
        structure_file = Path(args.structure_file)
        if not structure_file.exists():
            print(f"⚠️  Warning: Structure file not found: {args.structure_file}")
            structure_file = None
        elif structure_file.suffix.lower() != '.docx':
            print(f"⚠️  Warning: Structure file must be .docx format")
            structure_file = None
    else:
        # In interactive mode, ask if user wants to provide structure
        if not args.input_file:
            structure_file = get_structure_file()
        else:
            structure_file = None
    
    # Get output directory
    output_dir = Path(args.output_dir) if args.output_dir else None
    
    print(f"\n📄 Processing: {input_file.name}")
    if structure_file:
        print(f"📋 Using structure: {structure_file.name}")
    if output_dir:
        print(f"📁 Output to: {output_dir}")
    
    # Create cleaner and process
    cleaner = SurveyDataCleaner(input_file, structure_file)
    
    # Execute cleaning pipeline
    try:
        cleaner.load_structure().load_data().clean_column_names().standardize_multi_value_format().clean_data().remove_duplicates()
        
        # Expand multi-value columns unless disabled
        if not args.no_expand:
            cleaner.expand_multi_value_columns()
        else:
            print("⏭️  Skipping multi-value expansion (--no-expand flag)")
        
        cleaner.export_data(output_dir).get_summary()
        
        print("\n✅ Data cleaning completed successfully!\n")
        
    except Exception as e:
        print(f"\n❌ Error during processing: {str(e)}")
        import traceback
        traceback.print_exc()
        sys.exit(1)


if __name__ == "__main__":
    main()
