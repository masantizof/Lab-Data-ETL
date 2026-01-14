import pandas as pd
import openpyxl
from openpyxl.utils.dataframe import dataframe_to_rows
import os
import warnings

# Suppress warnings for cleaner output (e.g., openpyxl style warnings)
warnings.filterwarnings('ignore')

# ==========================================
# CONFIGURATION
# ==========================================

# Use raw strings (r"...") to handle Windows backslashes
BASE_DIR = r"apoyo bd\base"
TEMPLATE_PATH = r"\apoyo bd\plantilla\PLANTILLA_RESULTADOS_ANALISIS_QUIMICOS.xlsx"
OUTPUT_DIR = r"apoyo bd\resultados"

# Ensure output directory exists
os.makedirs(OUTPUT_DIR, exist_ok=True)

# List of files to process (based on your description)
FILES_TO_PROCESS = [
    "MD25239720.XLS",
    "MD25307755.XLS",
    "MD25290096.XLS",
    "MD25290099.XLS",
    "MD25328501.XLS",
    "MD25290049.XLS",
    "MD25342463.XLS",
    "MD25315278.XLS",
    "MD25299263.XLS",
    "MD25299268.XLS",
    "MD25328439.XLS",
    "MD25336537.XLS"
    
]

def clean_unit(unit_value):
    """Replaces '%' with 'per', otherwise returns the unit as is."""
    if pd.isna(unit_value):
        return ""
    if str(unit_value).strip() == "%":
        return "per"
    return str(unit_value)

def get_technique_map(df_header):
    """
    Parses the header rows to map techniques to their column indices.
    Row 8 (index 7): Technique Name
    Row 9 (index 8): Element Name
    Row 10 (index 9): Unit
    """
    techniques = df_header.iloc[7] # Row 8
    elements = df_header.iloc[8]   # Row 9
    units = df_header.iloc[9]      # Row 10
    
    # Forward fill techniques because merged cells in Excel usually result in NaNs in Pandas
    techniques = techniques.fillna(method='ffill')
    
    tech_map = {}
    
    # Iterate starting from Column B (Index 1)
    for col_idx in range(1, len(techniques)):
        tech_name = techniques.iloc[col_idx]
        element = elements.iloc[col_idx]
        unit = units.iloc[col_idx]
        
        # Skip if technique name is empty or looks like metadata
        if pd.isna(tech_name) or str(tech_name).strip() == "":
            continue
            
        if tech_name not in tech_map:
            tech_map[tech_name] = {
                'cols': [],
                'elements': [],
                'units': []
            }
        
        tech_map[tech_name]['cols'].append(col_idx)
        tech_map[tech_name]['elements'].append(element)
        tech_map[tech_name]['units'].append(clean_unit(unit))
        
    return tech_map

def process_file(file_name):
    file_path = os.path.join(BASE_DIR, file_name)
    if not os.path.exists(file_path):
        print(f"[Warning] File not found: {file_path}")
        return

    print(f"Processing report: {file_name}...")
    
    try:
        # Load sheets. Using header=None to handle the complex header structure manually
        # Note: 'xlrd' is needed for .xls, 'openpyxl' for .xlsx. 
        # Pandas read_excel attempts to auto-detect.
        xls = pd.ExcelFile(file_path)
        
        # 1. READ ANALYTICAL DATA (For Headers and content)
        df_analytical = pd.read_excel(xls, sheet_name=0, header=None)
        
        # Map techniques from the first sheet
        tech_map = get_technique_map(df_analytical)
        
        # 2. READ OTHER SHEETS
        # We read from row 10 (index 10) downwards for data to align with structure
        # Column A is assumed to be Description/SampleID
        
        # Helper to get clean data part
        def get_data_block(sheet_idx):
            df = pd.read_excel(xls, sheet_name=sheet_idx, header=None)
            # Data starts at row 11 (index 10)
            return df.iloc[10:].reset_index(drop=True)

        df_data_s1 = get_data_block(0) # Analytical Data
        df_data_s2 = get_data_block(1) # Lab Duplicates
        df_data_s3 = get_data_block(2) # Lab Standards

        report_name_clean = os.path.splitext(file_name)[0]

        # PROCESS EACH TECHNIQUE
        for tech_name, info in tech_map.items():
            print(f"  > Generating file for technique: {tech_name}")
            
            col_indices = info['cols'] # Indices in the source file
            
            # ---------------------------------------------------------
            # PREPARE DATA FROM SHEET 1 (Analytical Data)
            # ---------------------------------------------------------
            # Extract Sample IDs (Col A, index 0) and Values (Specific Cols)
            s1_subset = df_data_s1.iloc[:, [0] + col_indices].copy()
            s1_subset.columns = ['ID'] + info['elements']
            
            # Filter: Drop rows where all value columns are NaN/Empty
            s1_subset = s1_subset.dropna(subset=info['elements'], how='all')
            
            # Add Template Metadata
            s1_subset['COD_MUESTRA_SGC'] = s1_subset['ID']
            s1_subset['TIPO_MUESTRA_LAB'] = "M-Muestra"
            s1_subset['COD_MUESTRA_LABORATORIO'] = s1_subset['ID']
            s1_subset['TESTIGO'] = "si"
            
            # ---------------------------------------------------------
            # PREPARE DATA FROM SHEET 2 (Lab Duplicates)
            # ---------------------------------------------------------
            s2_subset = df_data_s2.iloc[:, [0] + col_indices].copy()
            s2_subset.columns = ['ID'] + info['elements']
            s2_subset = s2_subset.dropna(subset=info['elements'], how='all')
            
            # LOGIC: Only copy the SECOND occurrence (duplicates)
            # duplicated(keep='first') returns True for the duplicates (2nd, 3rd appearance)
            # We assume pairs, so this gets the second one.
            duplicates_mask = s2_subset.duplicated(subset=['ID'], keep='first')
            s2_subset = s2_subset[duplicates_mask]
            
            # Add Template Metadata
            s2_subset['COD_MUESTRA_SGC'] = s2_subset['ID']
            s2_subset['TIPO_MUESTRA_LAB'] = "D-Duplicado análisis"
            s2_subset['COD_MUESTRA_LABORATORIO'] = s2_subset['ID']
            s2_subset['TESTIGO'] = "si"
            
            # ---------------------------------------------------------
            # PREPARE DATA FROM SHEET 3 (Lab Standards)
            # ---------------------------------------------------------
            s3_subset = df_data_s3.iloc[:, [0] + col_indices].copy()
            s3_subset.columns = ['ID'] + info['elements']
            s3_subset = s3_subset.dropna(subset=info['elements'], how='all')
            
            # Logic for Type assignment
            def get_std_type(val):
                val_str = str(val).upper()
                if "BLANK" in val_str:
                    return "BM-Blanco de muestra"
                return "MRC-Material de referencia certificado"

            s3_subset['COD_MUESTRA_SGC'] = s3_subset['ID']
            s3_subset['TIPO_MUESTRA_LAB'] = s3_subset['ID'].apply(get_std_type)
            s3_subset['COD_MUESTRA_LABORATORIO'] = s3_subset['ID']
            s3_subset['TESTIGO'] = None # Not specified for standards, usually empty or calculated
            
            # ---------------------------------------------------------
            # CONSOLIDATE DATA
            # ---------------------------------------------------------
            # Standardizing columns for concatenation
            final_cols = ['COD_MUESTRA_SGC', 'TIPO_MUESTRA_LAB', 'COD_MUESTRA_LABORATORIO', 'TESTIGO'] + info['elements']
            
            df_final = pd.concat([
                s1_subset,
                s2_subset,
                s3_subset
            ], ignore_index=True)
            
            # ---------------------------------------------------------
            # WRITE TO TEMPLATE
            # ---------------------------------------------------------
            # Load the template
            wb = openpyxl.load_workbook(TEMPLATE_PATH)
            ws = wb.active # Assuming data goes into the first/active sheet
            
            # 1. Write Headers (Elements and Units) -> Row 1 and 2, starting Col F (index 6)
            for i, (elem, unit) in enumerate(zip(info['elements'], info['units'])):
                col_idx = 6 + i # Column F is 6
                ws.cell(row=1, column=col_idx, value=elem)
                ws.cell(row=2, column=col_idx, value=unit)
            
            # 2. Write Data -> Starting Row 4
            # We iterate through the dataframe and write cell by cell to preserve template style
            start_row = 4
            
            for r_idx, row_data in df_final.iterrows():
                current_row = start_row + r_idx
                
                # Write Metadata (Cols A, B, C, E)
                ws.cell(row=current_row, column=1, value=row_data['COD_MUESTRA_SGC']) # A
                ws.cell(row=current_row, column=2, value=row_data['TIPO_MUESTRA_LAB']) # B
                ws.cell(row=current_row, column=3, value=row_data['COD_MUESTRA_LABORATORIO']) # C
                ws.cell(row=current_row, column=5, value=row_data['TESTIGO']) # E
                
                # Write Values (Cols F onwards)
                for c_idx, elem in enumerate(info['elements']):
                    val = row_data[elem]
                    # Handle Nan/None - Don't write anything if empty
                    if pd.notna(val):
                        ws.cell(row=current_row, column=6 + c_idx, value=val)

            # Save File
            output_filename = f"Plantilla_{report_name_clean}_{tech_name}.xlsx"
            # Sanitize filename (remove characters that are illegal in windows filenames)
            output_filename = output_filename.replace("/", "-").replace("\\", "-")
            output_path = os.path.join(OUTPUT_DIR, output_filename)
            
            wb.save(output_path)
            print(f"    Saved: {output_filename}")

    except Exception as e:
        print(f"[Error] Failed to process {file_name}: {e}")
        import traceback
        traceback.print_exc()

# ==========================================
# EXECUTION
# ==========================================
if __name__ == "__main__":
    print("Starting Automation...")
    for f in FILES_TO_PROCESS:
        process_file(f)
    print("Process Completed.")
    