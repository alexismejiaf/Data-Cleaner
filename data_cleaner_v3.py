"""
Data Cleaner V3
Reusable, modular, and heuristic-based survey data cleaner.
"""

import sys
import argparse
import logging
import re
from enum import Enum, auto
from pathlib import Path
from typing import Dict, List, Optional, Any, Union
import pandas as pd
import warnings

# Suppress warnings
warnings.filterwarnings('ignore')

# Configure logging
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(levelname)s - %(message)s',
    datefmt='%H:%M:%S'
)
logger = logging.getLogger(__name__)


class ColumnType(Enum):
    """Enumeration of partial column types."""
    SINGLE = auto()
    MULTIPLE = auto()
    OPEN = auto()
    UNKNOWN = auto()


class TextCleaner:
    """Static utility class for text processing and cleaning."""

    CONNECTING_WORDS = {
        'y', 'o', 'de', 'del', 'la', 'el', 'los', 'las', 'un', 'una',
        'unos', 'unas', 'al', 'para', 'por', 'con', 'sin', 'sobre',
        'entre', 'hasta', 'desde', 'en', 'a', 'que', 'como'
    }

    @staticmethod
    def fix_encoding(text: Any) -> Any:
        """Fixes common encoding mojibake issues in Spanish text."""
        if pd.isna(text) or not isinstance(text, str):
            return text

        # Fix ? at start of questions
        text = re.sub(r'([^?]+\?)', r'¿\1', text)
        
        # Common Spanish encoding errors
        replacements = [
            (r'aos', 'años'), (r'cabaas', 'cabañas'),
            (r'nios', 'niños'), (r'nias', 'niñas'),
            (r'ensear', 'enseñar'), (r'compaia', 'compañía'),
            (r'espaol', 'español'), (r'montaa', 'montaña'),
            (r'bao', 'baño'), (r'sueo', 'sueño'),
            (r'otoo', 'otoño'), (r'pequeo', 'pequeño'),
            (r'dao', 'daño')
        ]
        
        for pattern, replacement in replacements:
            text = re.sub(pattern, replacement, text)
            
        # Generic ñ replacement for pattern like "XX" where it's between letters
        # Only apply if the special character is present (hex \ufffd)
        text = re.sub(r'([a-záéíóú])\ufffd([a-záéíóú])', r'\1ñ\2', text)
            
        return text

    @staticmethod
    def clean_standard(text: str) -> str:
        """Standard cleaning: strip, fix encoding, normalize spaces."""
        if pd.isna(text) or not isinstance(text, str):
            if text == '---': return 'No Aplica'
            return text
            
        text = str(text)
        if text.strip() == '---':
            return 'No Aplica'
            
        text = TextCleaner.fix_encoding(text)
        text = text.strip()
        text = re.sub(r'\s+', ' ', text)
        return text

    @staticmethod
    def title_case(text: str) -> str:
        """Capitalize first letter of every word (Title Case)."""
        if pd.isna(text) or not isinstance(text, str):
            return text
        return ' '.join(word.capitalize() for word in text.split())

    @staticmethod
    def sentence_case(text: str) -> str:
        """Capitalize only the first letter of the sentence."""
        if pd.isna(text) or not isinstance(text, str):
            return text
        if not text:
            return ""
        return text[0].upper() + text[1:].lower()

    @staticmethod
    def remove_stopwords(text: str) -> str:
        """Remove common connecting words for open text analysis."""
        if pd.isna(text) or not isinstance(text, str):
            return text
        
        words = text.split()
        cleaned_words = [w for w in words if w.lower() not in TextCleaner.CONNECTING_WORDS]
        return ' '.join(cleaned_words)


class ColumnAnalyzer:
    """Analyzes data to determine column types using heuristics."""

    def __init__(self, multiple_delimiter: str = ';', 
                 multiple_threshold: float = 0.05,
                 open_text_avg_len: int = 40):
        self.delimiter = multiple_delimiter
        self.multiple_threshold = multiple_threshold
        self.open_text_avg_len = open_text_avg_len

    def detect_type(self, series: pd.Series) -> ColumnType:
        """Detects the type of a single column."""
        # 1. Clean and convert to string for analysis
        clean_series = series.dropna().astype(str)
        if clean_series.empty:
            return ColumnType.UNKNOWN

        # 2. Check for Multiple Selection (Delimiter presence)
        # Calculate ratio of rows containing the delimiter
        delimiter_counts = clean_series.str.contains(re.escape(self.delimiter), regex=True).sum()
        multiple_ratio = delimiter_counts / len(clean_series)
        
        if multiple_ratio > self.multiple_threshold:
            return ColumnType.MULTIPLE

        # 3. Check for Open Answer vs Single Choice
        # Open answers usually have longer text and high cardinality
        avg_len = clean_series.str.len().mean()
        unique_ratio = clean_series.nunique() / len(clean_series)
        
        # Heuristic: Long text -> Open
        if avg_len > self.open_text_avg_len:
            return ColumnType.OPEN
            
        # Heuristic: Short text but extremely high variety relative to count -> Open (e.g. names)
        if avg_len > 15 and unique_ratio > 0.8 and len(clean_series) > 20:
             return ColumnType.OPEN

        # Default fallback
        return ColumnType.SINGLE


class SurveyProcessor:
    """Main application logic for processing the survey file."""
    
    def __init__(self, input_path: Path, output_dir: Optional[Path] = None):
        self.input_path = Path(input_path)
        self.output_dir = Path(output_dir) if output_dir else self.input_path.parent
        self.df: Optional[pd.DataFrame] = None
        self.df_expanded: Optional[pd.DataFrame] = None
        self.column_types: Dict[str, ColumnType] = {}
        self.analyzer = ColumnAnalyzer()

    def load_data(self):
        """Loads data from Excel or CSV."""
        logger.info(f"Loading data from {self.input_path.name}")
        
        if self.input_path.suffix.lower() == '.csv':
            try:
                self.df = pd.read_csv(self.input_path, low_memory=False)
            except UnicodeDecodeError:
                self.df = pd.read_csv(self.input_path, encoding='latin-1', low_memory=False)
        else:
            self.df = pd.read_excel(self.input_path)
            
        # Clean column headers immediately
        self.df.columns = [TextCleaner.fix_encoding(col).strip() for col in self.df.columns]
        logger.info(f"Loaded {len(self.df)} rows and {len(self.df.columns)} columns.")

    def analyze_columns(self):
        """Analyzes each column to determine its type."""
        logger.info("Analyzing column types...")
        
        for col in self.df.columns:
            # Skip ID-like columns usually
            if col.lower() in ['id', 'start', 'end', 'start time', 'end time', 'index']:
                self.column_types[col] = ColumnType.SINGLE
                continue
                
            col_type = self.analyzer.detect_type(self.df[col])
            self.column_types[col] = col_type
            
            # Log interesting findings
            if col_type == ColumnType.MULTIPLE:
                logger.info(f"  [MULTIPLE] {col[:50]}...")
            elif col_type == ColumnType.OPEN:
                logger.debug(f"  [OPEN]     {col[:50]}...")

    def process_data(self):
        """Applies cleaning logic based on detected types."""
        logger.info("Cleaning data content...")
        
        cleaned_data = {}
        
        for col in self.df.columns:
            series = self.df[col]
            type_ = self.column_types.get(col, ColumnType.UNKNOWN)
            
            # Base cleaning (encoding, strip)
            series = series.apply(TextCleaner.clean_standard)
            
            if type_ == ColumnType.SINGLE:
                # Title case for single choice categories
                cleaned_data[col] = series.apply(TextCleaner.title_case)
                
            elif type_ == ColumnType.MULTIPLE:
                # Title case each part of the selection
                def clean_multiple(val):
                    if pd.isna(val) or val == 'No Aplica': return val
                    parts = [p.strip() for p in val.split(';')]
                    parts = [p.capitalize() for p in parts if p]
                    return ';'.join(parts)
                cleaned_data[col] = series.apply(clean_multiple)
                
            elif type_ == ColumnType.OPEN:
                # Sentence case for open text, optionally remove stopwords if needed
                # For now, just sentence case to be safe
                cleaned_data[col] = series.apply(TextCleaner.sentence_case)
            else:
                cleaned_data[col] = series
                
        self.df = pd.DataFrame(cleaned_data)
        self.df.drop_duplicates(inplace=True)

    def expand_multiple_columns(self):
        """Creates a long-format dataframe for Multiple Selection columns."""
        logger.info("Expanding multiple selection columns...")
        
        multi_cols = [col for col, type_ in self.column_types.items() if type_ == ColumnType.MULTIPLE]
        
        if not multi_cols:
            logger.info("No multiple selection columns found to expand.")
            return

        # Find ID column (case insensitive)
        id_col = next((col for col in self.df.columns if col.lower() == 'id'), None)
        # If no explicit ID, look for commonly used id names
        if not id_col:
             id_col = next((col for col in self.df.columns if col.lower() in ['_id', 'uuid', 'index']), None)
        
        logger.info(f"Using '{id_col if id_col else 'row index'}' as record identifier.")

        expanded_dfs = []
        
        for col in multi_cols:
            # Create a subset for this column
            temp_df = self.df[[col]].copy()
            temp_df['original_value'] = temp_df[col]
            
            # Use ID column if available, else use index
            if id_col:
                temp_df['record_id'] = self.df[id_col]
            else:
                temp_df['record_id'] = temp_df.index
            
            # Split and explode
            temp_df[col] = temp_df[col].astype(str).str.split(';')
            exploded = temp_df.explode(col)
            
            # Renaissance attributes
            exploded = exploded.rename(columns={col: 'value'})
            exploded['column_name'] = col
            exploded['value'] = exploded['value'].str.strip()
            
            # Filter out empty or 'nan' string artifacts
            exploded = exploded[~exploded['value'].isin(['nan', '', 'None'])]
            
            expanded_dfs.append(exploded[['record_id', 'column_name', 'value', 'original_value']])
            
        if expanded_dfs:
            self.df_expanded = pd.concat(expanded_dfs, ignore_index=True)
            logger.info(f"Created expanded dataset with {len(self.df_expanded)} rows.")

    def save(self):
        """Saves cleaned and expanded files."""
        self.output_dir.mkdir(exist_ok=True, parents=True)
        base_name = self.input_path.stem
        
        # 1. Main Cleaned File
        out_xlsx = self.output_dir / f"{base_name}_cleaned.xlsx"
        out_csv = self.output_dir / f"{base_name}_cleaned.csv"
        
        logger.info(f"Saving cleaned data to {out_xlsx}...")
        self.df.to_excel(out_xlsx, index=False)
        self.df.to_csv(out_csv, index=False, encoding='utf-8-sig')
        
        # 2. Expanded File
        if self.df_expanded is not None and not self.df_expanded.empty:
            out_exp_xlsx = self.output_dir / f"{base_name}_expanded.xlsx"
            out_exp_csv = self.output_dir / f"{base_name}_expanded.csv"
            
            logger.info(f"Saving expanded data to {out_exp_xlsx}...")
            self.df_expanded.to_excel(out_exp_xlsx, index=False)
            self.df_expanded.to_csv(out_exp_csv, index=False, encoding='utf-8-sig')


def main():
    parser = argparse.ArgumentParser(description="Clean Data V3: Heuristic Survey Cleaner")
    parser.add_argument("input_file", nargs='?', help="Path to input .xlsx file")
    parser.add_argument("-o", "--output", help="Output directory")
    
    args = parser.parse_args()
    
    # Interactive mode if no args
    if not args.input_file:
        print("Please provide the input file path:")
        input_file = input("Path: ").strip().strip('"').strip("'")
    else:
        input_file = args.input_file
        
    path = Path(input_file)
    if not path.exists():
        logger.error(f"File not found: {path}")
        sys.exit(1)
        
    processor = SurveyProcessor(path, args.output)
    
    try:
        processor.load_data()
        processor.analyze_columns()
        processor.process_data()
        processor.expand_multiple_columns()
        processor.save()
        logger.info("Processing complete!")
    except Exception as e:
        logger.error(f"An error occurred: {e}", exc_info=True)
        sys.exit(1)

if __name__ == "__main__":
    main()
