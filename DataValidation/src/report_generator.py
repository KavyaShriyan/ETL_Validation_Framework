import os
import ast
import re
import json
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.utils import get_column_letter
from datetime import datetime

# Global variables to store table names
SOURCE_TABLE = "Source Table"
TARGET_TABLE = "Target Table"

def set_table_names(source, target):
    """Set the source and target table names for reports"""
    global SOURCE_TABLE, TARGET_TABLE
    SOURCE_TABLE = source
    TARGET_TABLE = target

def parse_and_display_structure_details(ws, output_text, source_table, target_table):
    """Parse structure validation output and display it in Excel with proper formatting"""
    # Extract column information using regex
    
    # Section 1: Source Table Structure
    ws.append(["SOURCE TABLE STRUCTURE"])
    ws.append([""])
    
    # Try to extract source table column information
    source_match = re.search(r'Source table name:\s*(.+?)\n.*?Number of columns:\s*(\d+)', output_text, re.DOTALL)
    if source_match:
        num_cols_src = source_match.group(2)
        ws.append(["Table Name:", source_table])
        ws.append(["Number of Columns:", num_cols_src])
        ws.append([""])
    
    # Extract column details for source
    column_details_pattern = r'Column Details:\s*\n((?:\s+-\s+.*?\n)+)'
    source_section = re.search(r'Source table name:.*?(?=Target table name:|Structure Comparison Issues:|$)', output_text, re.DOTALL)
    
    if source_section:
        source_text = source_section.group(0)
        col_details = re.search(column_details_pattern, source_text, re.DOTALL)
        
        if col_details:
            # Parse column details
            ws.append(["Column Name", "Data Type", "Nullable"])
            
            column_lines = col_details.group(1).strip().split('\n')
            for line in column_lines:
                # Parse line like: "Name (varchar, NULLABLE)" or "🔴 Name (varchar, NULLABLE)"
                line = line.strip().lstrip('-').strip()
                if '(' in line and ')' in line:
                    # Remove red circle emoji if present
                    line = line.replace('🔴', '').strip()
                    
                    # Extract column name and details
                    col_name = line.split('(')[0].strip()
                    details = line.split('(')[1].split(')')[0]
                    
                    # Split details by comma
                    parts = [p.strip() for p in details.split(',')]
                    data_type = parts[0] if len(parts) > 0 else 'N/A'
                    nullable = parts[1] if len(parts) > 1 else 'N/A'
                    
                    ws.append([col_name, data_type, nullable])
    
    ws.append([""])
    
    # Section 2: Target Table Structure
    ws.append(["TARGET TABLE STRUCTURE"])
    ws.append([""])
    
    # Try to extract target table column information
    target_match = re.search(r'Target table name:\s*(.+?)\n.*?Number of columns:\s*(\d+)', output_text, re.DOTALL)
    if target_match:
        num_cols_tgt = target_match.group(2)
        ws.append(["Table Name:", target_table])
        ws.append(["Number of Columns:", num_cols_tgt])
        ws.append([""])
    
    # Extract column details for target
    target_section = re.search(r'Target table name:.*?(?=Structure Comparison Issues:|$)', output_text, re.DOTALL)
    
    if target_section:
        target_text = target_section.group(0)
        col_details = re.search(column_details_pattern, target_text, re.DOTALL)
        
        if col_details:
            # Parse column details
            ws.append(["Column Name", "Data Type", "Nullable"])
            
            column_lines = col_details.group(1).strip().split('\n')
            for line in column_lines:
                # Parse line like: "Name (varchar, NULLABLE)" or "🔴 Name (varchar, NULLABLE)"
                line = line.strip().lstrip('-').strip()
                if '(' in line and ')' in line:
                    # Remove red circle emoji if present
                    line = line.replace('🔴', '').strip()
                    
                    # Extract column name and details
                    col_name = line.split('(')[0].strip()
                    details = line.split('(')[1].split(')')[0]
                    
                    # Split details by comma
                    parts = [p.strip() for p in details.split(',')]
                    data_type = parts[0] if len(parts) > 0 else 'N/A'
                    nullable = parts[1] if len(parts) > 1 else 'N/A'
                    
                    ws.append([col_name, data_type, nullable])
    
    ws.append([""])
    
    # Section 3: Structure Comparison Issues (if any)
    if "Structure Comparison Issues:" in output_text:
        ws.append(["STRUCTURE COMPARISON ISSUES"])
        ws.append([""])
        
        # Extract columns only in source
        source_only_pattern = r'Columns in SOURCE but NOT in TARGET:\s*\n((?:\s+🔴.*?\n)+)'
        source_only_match = re.search(source_only_pattern, output_text, re.DOTALL)
        
        if source_only_match:
            ws.append(["Columns in SOURCE but NOT in TARGET"])
            ws.append(["Column Name", "Data Type", "Nullable"])
            
            lines = source_only_match.group(1).strip().split('\n')
            for line in lines:
                line = line.strip().replace('🔴', '').strip()
                if '(' in line and ')' in line:
                    col_name = line.split('(')[0].strip()
                    details = line.split('(')[1].split(')')[0]
                    parts = [p.strip() for p in details.split(',')]
                    data_type = parts[0] if len(parts) > 0 else 'N/A'
                    nullable = parts[1] if len(parts) > 1 else 'N/A'
                    ws.append([col_name, data_type, nullable])
            ws.append([""])
        
        # Extract columns only in target
        target_only_pattern = r'Columns in TARGET but NOT in SOURCE:\s*\n((?:\s+🔴.*?\n)+)'
        target_only_match = re.search(target_only_pattern, output_text, re.DOTALL)
        
        if target_only_match:
            ws.append(["Columns in TARGET but NOT in SOURCE"])
            ws.append(["Column Name", "Data Type", "Nullable"])
            
            lines = target_only_match.group(1).strip().split('\n')
            for line in lines:
                line = line.strip().replace('🔴', '').strip()
                if '(' in line and ')' in line:
                    col_name = line.split('(')[0].strip()
                    details = line.split('(')[1].split(')')[0]
                    parts = [p.strip() for p in details.split(',')]
                    data_type = parts[0] if len(parts) > 0 else 'N/A'
                    nullable = parts[1] if len(parts) > 1 else 'N/A'
                    ws.append([col_name, data_type, nullable])
            ws.append([""])
        
        # Extract type mismatches
        type_mismatch_pattern = r'Columns with DIFFERENT DATA TYPES or NULLABILITY:\s*\n((?:\s+🔴.*?\n)+)'
        type_mismatch_match = re.search(type_mismatch_pattern, output_text, re.DOTALL)
        
        if type_mismatch_match:
            ws.append(["Columns with DIFFERENT DATA TYPES or NULLABILITY"])
            ws.append(["Column Name", "Source Type", "Target Type"])
            
            lines = type_mismatch_match.group(1).strip().split('\n')
            for line in lines:
                line = line.strip().replace('🔴', '').strip()
                # Parse lines like "ActiveStatus: (varchar,  NULLABLE) vs (varchar, NOT NULL)"
                if ':' in line and ' vs ' in line:
                    col_name = line.split(':')[0].strip()
                    types = line.split(':')[1].strip()
                    source_type = types.split(' vs ')[0].strip()
                    target_type = types.split(' vs ')[1].strip() if ' vs ' in types else 'N/A'
                    ws.append([col_name, source_type, target_type])
            ws.append([""])

def generate_excel_report(results, output_file="reports/etl_validation_report.xlsx", source_table=None, target_table=None, sample_size=0, source_db_config=None, target_db_config=None):
    """Generate comprehensive Excel report with tabular data for duplicates and mismatches"""
    os.makedirs(os.path.dirname(output_file), exist_ok=True)
    
    # Set table names if provided (treat empty strings as None)
    print(f"[DEBUG] generate_excel_report called with source_table='{source_table}', target_table='{target_table}', sample_size={sample_size}")
    src_table = source_table if source_table and source_table.strip() else SOURCE_TABLE
    tgt_table = target_table if target_table and target_table.strip() else TARGET_TABLE
    print(f"[DEBUG] Using src_table='{src_table}', tgt_table='{tgt_table}'")
    
    wb = Workbook()
    
    # ===== Sheet 1: Executive Summary =====
    ws_summary = wb.active
    ws_summary.title = "Executive Summary"
    
    # Header
    ws_summary.append(["ETL Validation Report"])
    ws_summary.append([f"Generated: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}"])
    ws_summary.append([""])
    
    # SOURCE CONFIGURATION
    ws_summary.append(["SOURCE CONFIGURATION"])
    if source_db_config:
        db_type = source_db_config.get('type', 'SQL Server')
        
        # Map database types to display names
        db_type_mapping = {
            'sqlserver': 'SQL Server',
            'default': 'SQL Server',
            'databricks': 'Databricks',
            'databricks_example': 'Databricks',
            'azuresynapse': 'Azure Synapse',
            'fabric': 'Microsoft Fabric',
            'mysql': 'MySQL',
            'postgresql': 'PostgreSQL',
            'oracle': 'Oracle Database',
            'mongodb': 'MongoDB',
            's3': 'AWS S3',
            'azureblob': 'Azure Blob Storage',
            'gcs': 'Google Cloud Storage',
            'powerbi': 'Power BI'
        }
        
        db_type_display = db_type_mapping.get(db_type, db_type)
        is_databricks = db_type in ('databricks', 'databricks_example')
        
        ws_summary.append(["Source Database Type:", db_type_display])
        
        # Extract appropriate fields based on database type
        if is_databricks:
            # Databricks specific fields
            workspace_url = source_db_config.get('workspace_url', 'N/A')
            catalog = source_db_config.get('catalog', 'N/A')
            schema = source_db_config.get('schema', 'N/A')
            
            ws_summary.append(["Server/Host:", workspace_url])
            ws_summary.append(["Database:", f"{catalog}.{schema}" if catalog != 'N/A' and schema != 'N/A' else catalog])
            
            # Databricks authentication
            databricks_auth = source_db_config.get('databricks_auth_type', source_db_config.get('auth_type', 'token'))
            if databricks_auth == 'token':
                auth_display = 'Access Token'
            elif databricks_auth == 'azure_ad':
                auth_display = 'Azure AD Service Principal'
            else:
                auth_display = databricks_auth
            ws_summary.append(["Authentication:", auth_display])
        else:
            # RDBMS and other types - use standard fields
            ws_summary.append(["Server/Host:", source_db_config.get('server', source_db_config.get('host', 'N/A'))])
            ws_summary.append(["Database:", source_db_config.get('database', 'N/A')])
            
            auth_type = source_db_config.get('authType', source_db_config.get('auth_type', 'Windows'))
            if auth_type == 'windows' or auth_type == 'yes':
                auth_type = 'Windows Authentication'
            elif auth_type == 'ActiveDirectoryMfa':
                auth_type = 'Azure AD MFA'
            elif source_db_config.get('username'):
                auth_type = 'Username/Password'
            ws_summary.append(["Authentication:", auth_type])
    else:
        ws_summary.append(["Source Database Type:", "SQL Server"])
        ws_summary.append(["Server/Host:", "Default Connection"])
        ws_summary.append(["Database:", "N/A"])
        ws_summary.append(["Authentication:", "Windows"])
    ws_summary.append(["Table/Query:", src_table])
    ws_summary.append([""])
    
    # TARGET CONFIGURATION
    ws_summary.append(["TARGET CONFIGURATION"])
    if target_db_config:
        db_type = target_db_config.get('type', 'SQL Server')
        
        # Map database types to display names
        db_type_mapping = {
            'sqlserver': 'SQL Server',
            'default': 'SQL Server',
            'databricks': 'Databricks',
            'databricks_example': 'Databricks',
            'azuresynapse': 'Azure Synapse',
            'fabric': 'Microsoft Fabric',
            'mysql': 'MySQL',
            'postgresql': 'PostgreSQL',
            'oracle': 'Oracle Database',
            'mongodb': 'MongoDB',
            's3': 'AWS S3',
            'azureblob': 'Azure Blob Storage',
            'gcs': 'Google Cloud Storage',
            'powerbi': 'Power BI'
        }
        
        db_type_display = db_type_mapping.get(db_type, db_type)
        is_databricks = db_type in ('databricks', 'databricks_example')
        
        ws_summary.append(["Target Database Type:", db_type_display])
        
        # Extract appropriate fields based on database type
        if is_databricks:
            # Databricks specific fields
            workspace_url = target_db_config.get('workspace_url', 'N/A')
            catalog = target_db_config.get('catalog', 'N/A')
            schema = target_db_config.get('schema', 'N/A')
            
            ws_summary.append(["Server/Host:", workspace_url])
            ws_summary.append(["Database:", f"{catalog}.{schema}" if catalog != 'N/A' and schema != 'N/A' else catalog])
            
            # Databricks authentication
            databricks_auth = target_db_config.get('databricks_auth_type', target_db_config.get('auth_type', 'token'))
            if databricks_auth == 'token':
                auth_display = 'Access Token'
            elif databricks_auth == 'azure_ad':
                auth_display = 'Azure AD Service Principal'
            else:
                auth_display = databricks_auth
            ws_summary.append(["Authentication:", auth_display])
        else:
            # RDBMS and other types - use standard fields
            ws_summary.append(["Server/Host:", target_db_config.get('server', target_db_config.get('host', 'N/A'))])
            ws_summary.append(["Database:", target_db_config.get('database', 'N/A')])
            
            auth_type = target_db_config.get('authType', target_db_config.get('auth_type', 'Windows'))
            if auth_type == 'windows' or auth_type == 'yes':
                auth_type = 'Windows Authentication'
            elif auth_type == 'ActiveDirectoryMfa':
                auth_type = 'Azure AD MFA'
            elif target_db_config.get('username'):
                auth_type = 'Username/Password'
            ws_summary.append(["Authentication:", auth_type])
    else:
        ws_summary.append(["Target Database Type:", "SQL Server"])
        ws_summary.append(["Server/Host:", "Default Connection"])
        ws_summary.append(["Database:", "N/A"])
        ws_summary.append(["Authentication:", "Windows"])
    ws_summary.append(["Table/Query:", tgt_table])
    ws_summary.append([""])
    
    if sample_size > 0:
        ws_summary.append(["Sampling:", f"TOP {sample_size} records (for performance optimization)"])
        ws_summary.append([""])
    
    # Summary Statistics
    ws_summary.append(["VALIDATION SUMMARY"])
    ws_summary.append(["Check", "Status", "Details"])
    
    # Define checks - combine Null Check and Duplicate Check
    individual_checks = [
        ("Structure Validation", "Structure Validation"),
        ("Record Count Check", "Record Count Check"),
        ("Null Check", ["Null Check (Source Table)", "Null Check (Target Table)"]),
        ("Duplicate Check", ["Duplicate Check (Source Table)", "Duplicate Check (Target Table)"]),
        ("Row-wise Data Validation", "Row-wise Data Validation")
    ]
    
    total_validations = 5  # Fixed: 5 main validation types
    pass_count = 0
    fail_count = 0
    
    for display_name, keys in individual_checks:
        # Handle combined checks (Null and Duplicate)
        if isinstance(keys, list):
            combined_status = "PASS"
            combined_details = []
            
            for key in keys:
                result = results.get(key, {})
                if isinstance(result, dict):
                    if not result.get("passed", False):
                        combined_status = "FAIL"
                    output = result.get("output", "")
                    detail = get_summary_details(key, output)
                    # Extract table type (Source/Target)
                    table_type = "Source" if "Source" in key else "Target"
                    combined_details.append(f"{table_type}: {detail}")
            
            # Join details
            final_details = ", ".join(combined_details) if combined_details else "Checked"
            ws_summary.append([display_name, combined_status, final_details])
            
            if combined_status == "PASS":
                pass_count += 1
            else:
                fail_count += 1
        else:
            # Single check
            result = results.get(keys, {})
            
            if isinstance(result, dict):
                status = "PASS" if result.get("passed", False) else "FAIL"
                output = result.get("output", "")
            else:
                status = "INFO"
                output = str(result)
            
            if status == "PASS":
                pass_count += 1
            elif status == "FAIL":
                fail_count += 1
            
            details = get_summary_details(keys, output if isinstance(result, dict) else result)
            ws_summary.append([display_name, status, details])
    
    ws_summary.append([""])
    ws_summary.append(["Total Validations", total_validations])
    ws_summary.append(["Passed", pass_count])
    ws_summary.append(["Failed", fail_count])
    ws_summary.append([""])
    ws_summary.append(["OVERALL RESULT", f"Passed: {pass_count}, Failed: {fail_count}"])
    
    # Style summary sheet
    style_summary_sheet(ws_summary)
    
    # ===== Sheet 2: Mismatch Records (Source vs Target Comparison) =====
    ws_mismatch = wb.create_sheet("Mismatch Records")
    mismatch_data = parse_mismatch_log("logs/row_data_mismatch_log.txt")
    
    ws_mismatch.append(["ROW DATA MISMATCH SUMMARY"])
    ws_mismatch.append(["Source Table:", src_table])
    ws_mismatch.append(["Target Table:", tgt_table])
    ws_mismatch.append([""])
    ws_mismatch.append(["Category", "Count"])
    ws_mismatch.append(["Records only in Source", len(mismatch_data['source'])])
    ws_mismatch.append(["Records only in Target", len(mismatch_data['target'])])
    ws_mismatch.append(["Total Mismatches", len(mismatch_data['source']) + len(mismatch_data['target'])])
    ws_mismatch.append([""])
    
    # Create source vs target comparison table
    if mismatch_data['source'] or mismatch_data['target']:
        ws_mismatch.append(["SOURCE VS TARGET COMPARISON"])
        ws_mismatch.append([""])
        
        # Get all columns from both source and target, remove src_/tgt_ prefixes
        all_columns = set()
        for record in mismatch_data['source']:
            try:
                if record.startswith('{'):
                    record_dict = ast.literal_eval(record)
                    for key in record_dict.keys():
                        clean_key = key.replace('src_', '').replace('tgt_', '')
                        all_columns.add(clean_key)
            except:
                pass
        
        for record in mismatch_data['target']:
            try:
                if record.startswith('{'):
                    record_dict = ast.literal_eval(record)
                    for key in record_dict.keys():
                        clean_key = key.replace('src_', '').replace('tgt_', '')
                        all_columns.add(clean_key)
            except:
                pass
        
        columns = sorted(list(all_columns))
        
        if columns:
            # Create header row with source and target columns side by side
            header_row = ["Row #"]
            for col in columns:
                header_row.append(f"src_{col}")
                header_row.append(f"tgt_{col}")
            ws_mismatch.append(header_row)
            
            # Match source and target records by key (employee_id or first field)
            source_map = {}
            target_map = {}
            all_keys = set()
            
            # Parse source records into map
            for record in mismatch_data['source']:
                try:
                    if record.startswith('{'):
                        record_dict = ast.literal_eval(record)
                        # Try to find employee_id as key
                        key = None
                        for k in ['src_employee_id', 'employee_id', 'tgt_employee_id', 'Emp_id', 'src_Emp_id', 'tgt_Emp_id']:
                            if k in record_dict:
                                key = record_dict[k]
                                break
                        if key is None and record_dict:
                            key = list(record_dict.values())[0]
                        
                        if key is not None:
                            source_map[key] = record_dict
                            all_keys.add(key)
                except:
                    pass
            
            # Parse target records into map
            for record in mismatch_data['target']:
                try:
                    if record.startswith('{'):
                        record_dict = ast.literal_eval(record)
                        # Try to find employee_id as key
                        key = None
                        for k in ['tgt_employee_id', 'employee_id', 'src_employee_id', 'Emp_id', 'tgt_Emp_id', 'src_Emp_id']:
                            if k in record_dict:
                                key = record_dict[k]
                                break
                        if key is None and record_dict:
                            key = list(record_dict.values())[0]
                        
                        if key is not None:
                            target_map[key] = record_dict
                            all_keys.add(key)
                except:
                    pass
            
            # Create comparison rows
            row_num = 0
            for key in sorted(all_keys, key=lambda x: (isinstance(x, str), x)):
                source_rec = source_map.get(key, {})
                target_rec = target_map.get(key, {})
                
                comparison_row = [row_num]
                
                for col in columns:
                    # Get source value (check with and without prefix)
                    src_value = source_rec.get(f'src_{col}', source_rec.get(col, ''))
                    # Get target value (check with and without prefix)
                    tgt_value = target_rec.get(f'tgt_{col}', target_rec.get(col, ''))
                    
                    comparison_row.append(src_value if src_value != '' else 'N/A')
                    comparison_row.append(tgt_value if tgt_value != '' else 'N/A')
                
                ws_mismatch.append(comparison_row)
                row_num += 1
    
    style_mismatch_sheet_comparison(ws_mismatch)
    
    # ===== Sheet 3: Matched Records =====
    ws_matched = wb.create_sheet("Matched Records")
    matched_data = parse_matched_csv("logs")
    
    # Calculate actual matched count (data rows, excluding header)
    matched_count = len(matched_data) - 1 if matched_data else 0
    
    ws_matched.append(["MATCHED RECORDS SUMMARY"])
    ws_matched.append(["Source Table:", src_table])
    ws_matched.append(["Target Table:", tgt_table])
    ws_matched.append([""])
    ws_matched.append(["Total Matched Records", matched_count])
    ws_matched.append([""])
    
    if matched_data and matched_count > 0:
        ws_matched.append(["MATCHED RECORD DETAILS (Sample - First 100)"])
        
        # Get columns from first record
        if matched_data and len(matched_data[0]) > 0:
            columns = matched_data[0]  # First row is header
            ws_matched.append(columns)
            
            # Add data rows (limit to 100 for performance)
            for row_data in matched_data[1:101]:
                ws_matched.append(row_data)
            
            if len(matched_data) > 101:
                ws_matched.append([""])
                ws_matched.append([f"... and {len(matched_data) - 101} more matched rows"])
    else:
        ws_matched.append(["No matched records found."])
    
    style_matched_sheet(ws_matched)
    
    # ===== Add Individual Validation Sheets (Remove Duplicate Records and Record Counts sheets) =====
    # Only create: Structure Validation, Record Count Validation, Null Check, Duplicate Check
    
    # Structure Validation Sheet
    ws_struct = wb.create_sheet("Structure Validation")
    ws_struct.append(["STRUCTURE VALIDATION"])
    ws_struct.append([f"Generated: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}"])
    ws_struct.append([""])
    ws_struct.append(["Source Table:", src_table])
    ws_struct.append(["Target Table:", tgt_table])
    ws_struct.append([""])
    ws_struct.append(["Summary Statistics"])
    ws_struct.append(["Total Validations:", total_validations])
    ws_struct.append(["Passed:", pass_count])
    ws_struct.append(["Failed:", fail_count])
    ws_struct.append([""])
    ws_struct.append(["Validation Details"])
    ws_struct.append(["Check", "Status", "Output"])
    
    # Add Structure Validation with detailed parsing
    result = results.get("Structure Validation", {})
    if isinstance(result, dict):
        status = "PASS" if result.get("passed", False) else "FAIL"
        output = strip_html_tags(str(result.get("output", "")))
    else:
        status = "INFO"
        output = str(result)
    ws_struct.append(["Structure Validation", status, "See detailed breakdown below"])
    ws_struct.append([""])
    
    # Parse and display detailed structure information
    parse_and_display_structure_details(ws_struct, output, src_table, tgt_table)
    
    style_validation_detail_sheet(ws_struct)
    
    # Record Count Validation Sheet
    ws_count = wb.create_sheet("Record Count Validation")
    ws_count.append(["RECORD COUNT VALIDATION"])
    ws_count.append([f"Generated: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}"])
    ws_count.append([""])
    ws_count.append(["Source Table:", src_table])
    ws_count.append(["Target Table:", tgt_table])
    ws_count.append([""])
    ws_count.append(["Summary Statistics"])
    ws_count.append(["Total Validations:", total_validations])
    ws_count.append(["Passed:", pass_count])
    ws_count.append(["Failed:", fail_count])
    ws_count.append([""])
    ws_count.append(["Validation Details"])
    ws_count.append(["Check", "Status", "Output"])
    
    # Add only Record Count Check
    result = results.get("Record Count Check", {})
    if isinstance(result, dict):
        status = "PASS" if result.get("passed", False) else "FAIL"
        output = strip_html_tags(str(result.get("output", "")))
    else:
        status = "INFO"
        output = str(result)
    ws_count.append(["Record Count Check", status, output[:1000]])
    style_validation_detail_sheet(ws_count)
    
    # Null Check Sheet
    ws_null = wb.create_sheet("Null Check")
    ws_null.append(["NULL CHECK VALIDATION"])
    ws_null.append([f"Generated: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}"])
    ws_null.append([""])
    ws_null.append(["Source Table:", src_table])
    ws_null.append(["Target Table:", tgt_table])
    ws_null.append([""])
    ws_null.append(["Summary Statistics"])
    ws_null.append(["Total Validations:", total_validations])
    ws_null.append(["Passed:", pass_count])
    ws_null.append(["Failed:", fail_count])
    ws_null.append([""])
    ws_null.append(["Validation Details"])
    ws_null.append(["Check", "Status", "Output"])
    
    # Add Null Check for Source and Target
    for null_key in ["Null Check (Source Table)", "Null Check (Target Table)"]:
        result = results.get(null_key, {})
        if isinstance(result, dict):
            status = "PASS" if result.get("passed", False) else "FAIL"
            output = strip_html_tags(str(result.get("output", "")))
        else:
            status = "INFO"
            output = str(result)
        table_type = "Source" if "Source" in null_key else "Target"
        ws_null.append([f"Null Check ({table_type})", status, output[:500]])
    style_validation_detail_sheet(ws_null)
    
    # Duplicate Check Sheet
    ws_dup = wb.create_sheet("Duplicate Check")
    ws_dup.append(["DUPLICATE CHECK VALIDATION"])
    ws_dup.append([f"Generated: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}"])
    ws_dup.append([""])
    ws_dup.append(["Source Table:", src_table])
    ws_dup.append(["Target Table:", tgt_table])
    ws_dup.append([""])
    ws_dup.append(["Summary Statistics"])
    ws_dup.append(["Total Validations:", total_validations])
    ws_dup.append(["Passed:", pass_count])
    ws_dup.append(["Failed:", fail_count])
    ws_dup.append([""])
    ws_dup.append(["Validation Details"])
    ws_dup.append(["Check", "Status", "Output"])
    
    # Add Duplicate Check for Source and Target
    for dup_key in ["Duplicate Check (Source Table)", "Duplicate Check (Target Table)"]:
        result = results.get(dup_key, {})
        if isinstance(result, dict):
            status = "PASS" if result.get("passed", False) else "FAIL"
            output = strip_html_tags(str(result.get("output", "")))
        else:
            status = "INFO"
            output = str(result)
        table_type = "Source" if "Source" in dup_key else "Target"
        ws_dup.append([f"Duplicate Check ({table_type})", status, output[:500]])
    style_validation_detail_sheet(ws_dup)
    
    # Auto-size columns for all sheets
    auto_size_columns(wb)
    
    wb.save(output_file)
    return output_file


def generate_mismatch_preview_section(mismatch_data):
    """Generate a preview section showing sample mismatched records"""
    total_mismatches = len(mismatch_data['source']) + len(mismatch_data['target'])
    
    if total_mismatches == 0:
        return ""
    
    # Combine source and target records for preview (limit to 10 total)
    preview_records = []
    
    # Add source records with indicator
    for record in mismatch_data['source'][:5]:
        preview_records.append(('SOURCE', record))
    
    # Add target records with indicator
    for record in mismatch_data['target'][:5]:
        preview_records.append(('TARGET', record))
    
    if not preview_records:
        return ""
    
    # Get columns from first record
    columns = None
    first_record = preview_records[0][1]
    if first_record.startswith('{'):
        try:
            record_dict = ast.literal_eval(first_record)
            columns = list(record_dict.keys())
        except:
            pass
    
    if not columns:
        return ""
    
    # Generate HTML table
    html = '''
        <div class="section">
            <h2>📋 Sample Mismatched Records</h2>
            <table class="mismatch-table">
                <thead>
                    <tr>
                        <th style="width: 60px; background: #2c3e50;">#</th>
    '''
    
    for col in columns:
        html += f'<th>{col}</th>'
    
    html += '''
                    </tr>
                </thead>
                <tbody>
    '''
    
    for idx, (location, record) in enumerate(preview_records[:10]):
        try:
            record_dict = ast.literal_eval(record)
            row_class = 'odd-row' if idx % 2 == 0 else 'even-row'
            
            html += f'<tr class="{row_class}"><td class="row-number">{idx}</td>'
            for col in columns:
                value = record_dict.get(col, '')
                html += f'<td>{value}</td>'
            html += '</tr>'
        except:
            pass
    
    html += '''
                </tbody>
            </table>
            <p style="margin-top: 1rem; color: #666; font-style: italic;">
                Showing sample of mismatched records. View full details in sections below.
            </p>
        </div>
    '''
    
    return html


def generate_html_dashboard(results, output_file="reports/etl_dashboard.html", source_table=None, target_table=None):
    """Generate comprehensive HTML dashboard with high-level summary and detailed tables"""
    os.makedirs(os.path.dirname(output_file), exist_ok=True)
    
    src_table = source_table or SOURCE_TABLE
    tgt_table = target_table or TARGET_TABLE
    
    # Parse log files
    mismatch_data = parse_mismatch_log("logs/row_data_mismatch_log.txt")
    duplicate_data = parse_duplicate_log("logs/duplicate_combined_log.txt")
    
    # Extract counts
    count_result = results.get("Record Count Check", "")
    source_count = extract_count(count_result, 'source')
    target_count = extract_count(count_result, 'target')
    
    # Calculate validation stats
    checks = [
        ("Structure Validation", "Structure Validation"),
        ("Record Count Check", "Record Count Check"),
        ("Null Check (Source)", "Null Check (Source Table)"),
        ("Null Check (Target)", "Null Check (Target Table)"),
        ("Duplicate Check (Source)", "Duplicate Check (Source Table)"),
        ("Duplicate Check (Target)", "Duplicate Check (Target Table)"),
        ("Row-wise Data Validation", "Row-wise Data Validation")
    ]
    
    pass_count = 0
    fail_count = 0
    validation_rows = ""
    
    for display_name, key in checks:
        result = results.get(key, {})
        
        # Handle both structured (dict) and legacy (string) formats
        if isinstance(result, dict):
            status = "PASS" if result.get("passed", False) else "FAIL"
            status_class = "status-pass" if status == "PASS" else "status-fail"
            output = result.get("output", "")
        else:
            # Legacy string format
            result_str = str(result).lower()
            if "[success]" in result_str or "matched" in result_str or "no duplicates" in result_str or "✅" in str(result):
                status = "PASS"
                status_class = "status-pass"
            elif "[error]" in result_str or "mismatch" in result_str or "❌" in str(result):
                status = "FAIL"
                status_class = "status-fail"
            else:
                status = "INFO"
                status_class = "status-info"
            output = result
        
        if status == "PASS":
            pass_count += 1
        elif status == "FAIL":
            fail_count += 1
        
        details = get_summary_details(key, output if isinstance(result, dict) else result)
        validation_rows += f"""
            <tr>
                <td>{display_name}</td>
                <td class="{status_class}">{status}</td>
                <td>{details}</td>
            </tr>
        """
    
    # Generate mismatch table HTML
    mismatch_source_table = generate_html_table(mismatch_data['source'], "Source Only Records")
    mismatch_target_table = generate_html_table(mismatch_data['target'], "Target Only Records")
    
    # Generate duplicate table HTML
    duplicate_table = generate_html_table(duplicate_data, "Duplicate Records")
    
    # Generate detailed validation sections
    detail_sections = ""
    for check_name, result in results.items():
        result_str = str(result).lower()
        # Special handling for Row-wise Data Validation
        if "row-wise" in check_name.lower():
            has_source_only = "only in source" in result_str or "rows present only in source" in result_str
            has_target_only = "only in target" in result_str or "rows present only in target" in result_str
            if has_source_only or has_target_only:
                status_class = "fail"
            else:
                status_class = "pass"
        elif "[SUCCESS]" in str(result) or "matched" in result_str or "✅" in str(result):
            status_class = "pass"
        elif "[ERROR]" in str(result) or "mismatch" in result_str or "❌" in str(result):
            status_class = "fail"
        else:
            status_class = "info"
            
        detail_sections += f"""
        <div class="detail-card {status_class}">
            <h4>{check_name}</h4>
            <pre>{str(result)}</pre>
        </div>
        """
    # Debug: ensure detail_sections is not empty
    if not detail_sections:
        detail_sections = '<div class="detail-card info"><h4>Debug</h4><div class="result-content">No detailed results available</div></div>'
    
    html = f"""<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>ETL Validation Dashboard</title>
    <style>
        * {{ margin: 0; padding: 0; box-sizing: border-box; }}
        body {{ font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif; background: #f5f7fa; color: #333; line-height: 1.6; }}
        
        .header {{ background: linear-gradient(135deg, #667eea 0%, #764ba2 100%); color: white; padding: 3rem; text-align: center; }}
        .header h1 {{ font-size: 3rem; margin-bottom: 1rem; font-weight: 700; letter-spacing: -0.5px; }}
        .header .subtitle {{ opacity: 0.95; font-size: 1.25rem; margin-bottom: 1rem; }}
        .header .tables {{ margin-top: 1.5rem; font-size: 1.2rem; background: rgba(255,255,255,0.15); padding: 1rem 2rem; border-radius: 10px; display: inline-block; }}
        
        .container {{ max-width: 1400px; margin: 0 auto; padding: 3rem; }}
        
        .summary-cards {{ display: grid; grid-template-columns: repeat(auto-fit, minmax(240px, 1fr)); gap: 1.5rem; margin-bottom: 2rem; }}
        .summary-card {{ background: white; border-radius: 12px; padding: 2rem; text-align: center; box-shadow: 0 4px 15px rgba(0,0,0,0.08); }}
        .summary-card h3 {{ font-size: 1.1rem; color: #666; margin-bottom: 0.75rem; text-transform: uppercase; letter-spacing: 0.5px; }}
        .summary-card .value {{ font-size: 3.5rem; font-weight: 700; }}
        .summary-card.source .value {{ color: #3498db; }}
        .summary-card.target .value {{ color: #9b59b6; }}
        .summary-card.pass .value {{ color: #27ae60; }}
        .summary-card.fail .value {{ color: #e74c3c; }}
        .summary-card.mismatch .value {{ color: #f39c12; }}
        
        .section {{ background: white; border-radius: 12px; padding: 2rem; margin-bottom: 1.5rem; box-shadow: 0 4px 15px rgba(0,0,0,0.08); }}
        .section h2 {{ font-size: 1.75rem; margin-bottom: 1.25rem; padding-bottom: 0.75rem; border-bottom: 2px solid #eee; color: #444; font-weight: 600; }}
        
        table {{ width: 100%; border-collapse: collapse; margin-top: 1rem; font-size: 1.1rem; }}
        th {{ background: #667eea; color: white; padding: 16px 18px; text-align: left; font-weight: 600; font-size: 1.1rem; }}
        td {{ padding: 14px 18px; border-bottom: 1px solid #eee; font-size: 1.1rem; }}
        tr:hover {{ background: #f8f9fa; }}
        
        .status-pass {{ background: #d4edda; color: #155724; font-weight: 600; padding: 8px 16px; border-radius: 6px; font-size: 1rem; }}
        .status-fail {{ background: #f8d7da; color: #721c24; font-weight: 600; padding: 8px 16px; border-radius: 6px; font-size: 1rem; }}
        .status-info {{ background: #fff3cd; color: #856404; font-weight: 600; padding: 8px 16px; border-radius: 6px; font-size: 1rem; }}
        
        .detail-card {{ border-radius: 10px; padding: 1.5rem; margin-bottom: 1rem; }}
        .detail-card.pass {{ background: #f0fff4; border-left: 5px solid #27ae60; }}
        .detail-card.fail {{ background: #fff5f5; border-left: 5px solid #e74c3c; }}
        .detail-card.info {{ background: #fffbeb; border-left: 5px solid #f39c12; }}
        .detail-card h4 {{ margin-bottom: 0.75rem; color: #333; font-size: 1.25rem; font-weight: 600; }}
        .result-content {{ padding: 1rem; background: #f8f9fa; border-radius: 6px; word-wrap: break-word; overflow-wrap: break-word; font-size: 1.05rem; }}
        .result-content pre {{ margin: 0; white-space: pre-wrap; word-wrap: break-word; font-size: 1.05rem; }}

        .count-display {{ text-align: center; font-size: 1.3rem; }}
        .count-label {{ font-weight: 600; color: #555; }}
        .count-value {{ font-size: 1.5rem; font-weight: 700; color: #27ae60; }}

        .data-validation-display {{ display: flex; justify-content: space-around; flex-wrap: wrap; }}
        .validation-stat {{ text-align: center; margin: 0.75rem; }}
        .stat-label {{ display: block; font-weight: 600; color: #555; margin-bottom: 0.5rem; font-size: 1.1rem; }}
        .stat-value {{ font-size: 1.75rem; font-weight: 700; }}

        .structure-display, .null-display, .duplicate-display {{ text-align: center; font-size: 1.3rem; font-weight: 600; }}
        .success-icon {{ color: #27ae60; margin-right: 0.5rem; }}
        .error-icon {{ color: #e74c3c; margin-right: 0.5rem; }}
        
        .data-table {{ font-size: 1.05rem; }}
        .data-table th {{ background: #34495e; font-size: 1rem; }}
        .data-table td {{ font-size: 1rem; }}
        
        /* Mismatch Table Styles */
        .mismatch-section-title {{ 
            font-size: 1.3rem; 
            font-weight: 600; 
            color: #2c3e50; 
            margin-bottom: 1rem; 
            padding: 0.5rem; 
            background: #e8f4f8;
            border-left: 4px solid #3498db;
        }}
        
        .mismatch-table {{ 
            width: 100%; 
            border-collapse: collapse; 
            margin-top: 0.5rem; 
            font-size: 0.95rem; 
            box-shadow: 0 2px 8px rgba(0,0,0,0.1);
        }}
        
        .mismatch-table th {{ 
            background: #4a90e2; 
            color: white; 
            padding: 12px 14px; 
            text-align: left; 
            font-weight: 600; 
            font-size: 0.95rem; 
            border: 1px solid #3498db;
        }}
        
        .mismatch-table td {{ 
            padding: 10px 14px; 
            font-size: 0.9rem; 
            border: 1px solid #ddd;
        }}
        
        .mismatch-table .row-number {{ 
            background: #4a90e2; 
            color: white; 
            font-weight: 600; 
            text-align: center; 
            width: 60px;
        }}
        
        .mismatch-table .odd-row {{ 
            background: #fce8e8; 
        }}
        
        .mismatch-table .even-row {{ 
            background: #ffffff; 
        }}
        
        .mismatch-table tr:hover {{ 
            background: #e3f2fd !important; 
        }}
        
        .tabs {{ display: flex; gap: 0.5rem; margin-bottom: 1rem; }}
        .tab-btn {{ padding: 0.85rem 1.75rem; border: none; background: #e9ecef; border-radius: 6px; cursor: pointer; font-weight: 500; font-size: 1.1rem; }}
        .tab-btn.active {{ background: #667eea; color: white; }}
        .tab-content {{ display: none; }}
        .tab-content.active {{ display: block; }}
        
        .no-data {{ text-align: center; padding: 2rem; color: #666; font-style: italic; font-size: 1.2rem; }}
        
        .footer {{ text-align: center; padding: 1.25rem; color: #666; font-size: 1.1rem; }}
    </style>
</head>
<body>
    <div class="header">
        <h1>ETL Validation Dashboard</h1>
        <div class="subtitle">Generated on {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}</div>
        <div class="tables">
            <strong>Source:</strong> {src_table} &nbsp;|&nbsp; <strong>Target:</strong> {tgt_table}
        </div>
    </div>
    
    <div class="container">
        <!-- Summary Cards -->
        <div class="summary-cards">
            <div class="summary-card source">
                <h3>Source Records</h3>
                <div class="value">{source_count}</div>
            </div>
            <div class="summary-card target">
                <h3>Target Records</h3>
                <div class="value">{target_count}</div>
            </div>
            <div class="summary-card pass">
                <h3>Validations Passed</h3>
                <div class="value">{pass_count}</div>
            </div>
            <div class="summary-card fail">
                <h3>Validations Failed</h3>
                <div class="value">{fail_count}</div>
            </div>
            <div class="summary-card mismatch">
                <h3>Mismatched Records</h3>
                <div class="value">{len(mismatch_data['source']) + len(mismatch_data['target'])}</div>
            </div>
        </div>
        
        <!-- Validation Summary -->
        <div class="section">
            <h2>Validation Summary</h2>
            <table>
                <thead>
                    <tr>
                        <th>Validation Check</th>
                        <th>Status</th>
                        <th>Details</th>
                    </tr>
                </thead>
                <tbody>
                    {validation_rows}
                </tbody>
            </table>
        </div>
        
        <!-- Sample Mismatched Records Preview -->
        {generate_mismatch_preview_section(mismatch_data)}
        
        <!-- Mismatch Records -->
        <div class="section">
            <h2>Mismatch Records</h2>
            <div class="tabs">
                <button class="tab-btn active" onclick="showTab('source-mismatch')">Only in Source ({len(mismatch_data['source'])})</button>
                <button class="tab-btn" onclick="showTab('target-mismatch')">Only in Target ({len(mismatch_data['target'])})</button>
            </div>
            <div id="source-mismatch" class="tab-content active">
                {mismatch_source_table}
            </div>
            <div id="target-mismatch" class="tab-content">
                {mismatch_target_table}
            </div>
        </div>
        
        <!-- Duplicate Records -->
        <div class="section">
            <h2>Duplicate Records ({len(duplicate_data)} found)</h2>
            {duplicate_table}
        </div>
        
        <!-- Detailed Validation Results -->
        <div class="section">
            <h2>Detailed Validation Results</h2>
            {detail_sections}
        </div>
    </div>
    
    <div class="footer">
        ETL Validation Framework | Powered by PyTest & FastAPI
    </div>
    
    <script>
        function showTab(tabId) {{
            document.querySelectorAll('.tab-content').forEach(t => t.classList.remove('active'));
            document.querySelectorAll('.tab-btn').forEach(b => b.classList.remove('active'));
            document.getElementById(tabId).classList.add('active');
            event.target.classList.add('active');
        }}
    </script>
</body>
</html>"""
    
    with open(output_file, 'w', encoding='utf-8') as f:
        f.write(html)
    
    return output_file


# ===== Helper Functions =====

def get_summary_details(key, result):
    """Get summary details for a validation check"""
    if not result:
        return "No data"
    
    result_str = str(result)
    
    if "Structure" in key:
        if "Number of columns:" in result_str:
            cols = result_str.split("Number of columns:")[1].split("\n")[0].strip()
            return f"Columns: {cols}"
        return "Structure compared"
    
    elif "Count" in key:
        source = extract_count(result_str, 'source')
        target = extract_count(result_str, 'target')
        return f"Source: {source}, Target: {target}"
    
    elif "Null" in key:
        return extract_null_summary(result_str)
    
    elif "Duplicate" in key:
        if "No duplicates" in result_str:
            return "No duplicates found"
        elif "Duplicates found" in result_str:
            return "Duplicates detected"
        return "Checked"
    
    elif "Row-wise" in key:
        matched = extract_matched_count(result_str)
        mismatched = extract_mismatched_count(result_str)
        return f"Matched: {matched}, Mismatched: {mismatched}"
    
    return "Completed"


def extract_count(result_text, table_type):
    """Extract count from result text"""
    if not result_text:
        return "0"
    lines = str(result_text).split('\n')
    for line in lines:
        if table_type.lower() in line.lower() and ':' in line:
            parts = line.split(':')
            if len(parts) >= 2:
                count = parts[-1].strip().split()[0]
                if count.isdigit():
                    return count
    return "0"


def extract_null_summary(result_text):
    """Extract null check summary"""
    if not result_text:
        return "No NULLs"
    
    if "violation" in result_text.lower():
        return "Constraint violations found"
    elif "NULLs" in result_text:
        return "NULL values checked"
    return "Checked"


def extract_matched_count(result_text):
    """Extract matched count from row-wise validation"""
    if not result_text:
        return 0
    result_str = str(result_text)
    
    # Try different patterns
    patterns = [
        r"Matched Rows:\s*(\d+)",
        r"(\d+)\s*row.*matched",
        r"MATCHED RECORDS.*?\((\d+)\s*row"
    ]
    
    for pattern in patterns:
        import re
        match = re.search(pattern, result_str, re.IGNORECASE)
        if match:
            try:
                return int(match.group(1))
            except:
                pass
    return 0


def extract_mismatched_count(result_text):
    """Extract mismatched count from row-wise validation"""
    if not result_text:
        return 0
    
    source_only = 0
    target_only = 0
    result_str = str(result_text)
    
    # Extract from different patterns
    import re
    
    # Try to find "Total Mismatched Positions: N" (newer format with HTML)
    mismatch_pattern = r"Total Mismatched Positions:\s*(\d+)"
    match = re.search(mismatch_pattern, result_str, re.IGNORECASE)
    if match:
        try:
            return int(match.group(1))
        except:
            pass
    
    # Try to find "Total Mismatched Records: N" (legacy format)
    mismatch_pattern = r"Total Mismatched Records:\s*(\d+)"
    match = re.search(mismatch_pattern, result_str, re.IGNORECASE)
    if match:
        try:
            return int(match.group(1))
        except:
            pass
    
    # Alternative: Extract from "Set comparison found: X unique rows only in source, Y unique rows only in target"
    set_comparison_pattern = r"Set comparison found:\s*(\d+)\s*unique rows only in source,\s*(\d+)\s*unique rows only in target"
    match = re.search(set_comparison_pattern, result_str, re.IGNORECASE)
    if match:
        try:
            source_only = int(match.group(1))
            target_only = int(match.group(2))
            return source_only + target_only
        except:
            pass
    
    # Fallback: Look for individual counts
    if "Rows present only in Source:" in result_str or "rows only in source" in result_str.lower():
        try:
            # Try pattern with "unique rows only in source"
            match = re.search(r"(\d+)\s*unique rows only in source", result_str, re.IGNORECASE)
            if match:
                source_only = int(match.group(1))
            else:
                # Try pattern with "Rows present only in Source:"
                source_only = int(result_str.split("Rows present only in Source:")[1].split("\n")[0].strip().split()[0])
        except:
            pass
    
    if "Rows present only in Target:" in result_str or "rows only in target" in result_str.lower():
        try:
            # Try pattern with "unique rows only in target"
            match = re.search(r"(\d+)\s*unique rows only in target", result_str, re.IGNORECASE)
            if match:
                target_only = int(match.group(1))
            else:
                # Try pattern with "Rows present only in Target:"
                target_only = int(result_str.split("Rows present only in Target:")[1].split("\n")[0].strip().split()[0])
        except:
            pass
    
    return source_only + target_only


def parse_matched_csv(log_dir):
    """Parse the most recent matched records CSV file"""
    import glob
    import csv
    
    # Find the most recent matched_rows CSV file
    pattern = os.path.join(log_dir, "*_matched_rows_*.csv")
    csv_files = glob.glob(pattern)
    
    if not csv_files:
        # Try without prefix
        pattern = os.path.join(log_dir, "matched_rows*.csv")
        csv_files = glob.glob(pattern)
    
    if not csv_files:
        return []
    
    # Get the most recent file
    latest_file = max(csv_files, key=os.path.getmtime)
    
    try:
        with open(latest_file, 'r', encoding='utf-8', newline='') as f:
            reader = csv.reader(f)
            return list(reader)
    except Exception as e:
        print(f"Error parsing matched CSV: {e}")
        return []


def parse_mismatch_log(log_path):
    """Parse the mismatch log file into source and target records"""
    result = {'source': [], 'target': []}
    
    if not os.path.exists(log_path):
        return result
    
    try:
        with open(log_path, 'r', encoding='utf-8') as f:
            for line in f:
                line = line.strip()
                if line.startswith('Only in Source:'):
                    record = line.replace('Only in Source:', '').strip()
                    if record:
                        result['source'].append(record)
                elif line.startswith('Only in Target:'):
                    record = line.replace('Only in Target:', '').strip()
                    if record:
                        result['target'].append(record)
    except Exception as e:
        print(f"Error parsing mismatch log: {e}")
    
    return result


def parse_duplicate_log(log_path):
    """Parse the duplicate log file"""
    records = []
    
    if not os.path.exists(log_path):
        return records
    
    try:
        with open(log_path, 'r', encoding='utf-8') as f:
            for line in f:
                line = line.strip()
                if line and line.startswith('{'):
                    records.append(line)
    except Exception as e:
        print(f"Error parsing duplicate log: {e}")
    
    return records


def get_columns_from_records(records):
    """Extract column names from record dictionaries"""
    if not records:
        return []
    
    try:
        # Try to parse the first record as a dictionary
        first_record = records[0]
        if first_record.startswith('{'):
            record_dict = ast.literal_eval(first_record)
            return list(record_dict.keys())
    except:
        pass
    
    return []


def parse_record_to_row(record, columns):
    """Parse a record string to a row of values"""
    try:
        if record.startswith('{'):
            record_dict = ast.literal_eval(record)
            return [record_dict.get(col, '') for col in columns]
    except:
        pass
    return ['' for _ in columns]

def generate_json_report(results, output_file="reports/etl_validation_report.json"):
    """Generate JSON report with detailed results and metrics"""
    os.makedirs(os.path.dirname(output_file), exist_ok=True)

    # Calculate data quality metrics
    metrics = calculate_data_quality_metrics(results)

    report = {
        "timestamp": datetime.now().isoformat(),
        "validation_results": results,
        "data_quality_metrics": metrics,
        "summary": {
            "total_checks": len(results),
            "passed": sum(1 for r in results.values() if "✅" in str(r) or "matched" in str(r).lower()),
            "failed": sum(1 for r in results.values() if "❌" in str(r) or "mismatch" in str(r).lower()),
            "overall_score": metrics.get("overall_score", 0)
        }
    }

    with open(output_file, 'w') as f:
        json.dump(report, f, indent=2, default=str)

    return output_file

def calculate_data_quality_metrics(results):
    """Calculate data quality metrics from validation results"""
    metrics = {
        "completeness": 0,
        "accuracy": 0,
        "consistency": 0,
        "timeliness": 0,
        "overall_score": 0
    }

    # Simple scoring based on results
    total_checks = len(results)
    if total_checks == 0:
        return metrics

    passed = 0
    for key, result in results.items():
        if "✅" in str(result) or ("null" in key.lower() and "❌" not in str(result)) or ("duplicate" in key.lower() and "❌" not in str(result)):
            passed += 1

    score = (passed / total_checks) * 100
    metrics["overall_score"] = score
    metrics["completeness"] = score  # Simplified
    metrics["accuracy"] = score
    metrics["consistency"] = score
    metrics["timeliness"] = score

    return metrics

def generate_powerbi_dashboard(results, output_file="reports/powerbi_validation_dashboard.json"):
    """Generate Power BI compatible dashboard data"""
    os.makedirs(os.path.dirname(output_file), exist_ok=True)

    dashboard_data = {
        "datasets": [],
        "reports": [],
        "validation_metrics": calculate_data_quality_metrics(results)
    }

    # Add sample Power BI data structure
    dashboard_data["datasets"].append({
        "name": "Validation Results",
        "tables": [{
            "name": "Results",
            "columns": [
                {"name": "Check", "dataType": "string"},
                {"name": "Status", "dataType": "string"},
                {"name": "Details", "dataType": "string"}
            ],
            "rows": [[k, "PASS" if "✅" in str(v) else "FAIL", str(v)] for k, v in results.items()]
        }]
    })

    with open(output_file, 'w') as f:
        json.dump(dashboard_data, f, indent=2)

    return output_file


def generate_html_table(records, title):
    """Generate HTML table from records with row numbers and proper styling"""
    if not records:
        return f'<div class="no-data">No {title.lower()} found.</div>'
    
    columns = get_columns_from_records(records)
    
    if not columns:
        # Fallback to simple list
        html = f'<div class="mismatch-section-title">📋 Sample {title}</div>'
        html += f'<table class="mismatch-table"><thead><tr><th style="width: 60px;">#</th><th>Record</th></tr></thead><tbody>'
        for idx, record in enumerate(records[:100]):  # Limit to 100 records
            row_class = 'odd-row' if idx % 2 == 0 else 'even-row'
            html += f'<tr class="{row_class}"><td class="row-number">{idx}</td><td>{record}</td></tr>'
        html += '</tbody></table>'
        return html
    
    # Generate proper table with row numbers
    html = f'<div class="mismatch-section-title">📋 Sample {title}</div>'
    html = '<table class="mismatch-table"><thead><tr><th style="width: 60px; background: #2c3e50;">#</th>'
    for col in columns:
        html += f'<th>{col}</th>'
    html += '</tr></thead><tbody>'
    
    for idx, record in enumerate(records[:100]):  # Limit to 100 records
        row_data = parse_record_to_row(record, columns)
        row_class = 'odd-row' if idx % 2 == 0 else 'even-row'
        html += f'<tr class="{row_class}"><td class="row-number">{idx}</td>'
        for val in row_data:
            html += f'<td>{val}</td>'
        html += '</tr>'
    
    html += '</tbody></table>'
    
    if len(records) > 100:
        html += f'<p style="color: #666; font-style: italic; margin-top: 1rem;">Showing 100 of {len(records)} records. Download Excel for complete data.</p>'
    
    return html


def format_excel_details(check_name, result, status):
    """Format validation details for Excel display with high-level summaries"""
    result = result.replace("[SUCCESS]", "").replace("[ERROR]", "").strip()

    if "Record Count Check" in check_name:
        import re
        match = re.search(r'Source:\s*(\d+).*?Target:\s*(\d+)', result)
        if match:
            source_count = int(match.group(1))
            target_count = int(match.group(2))
            if source_count == target_count:
                return f"Counts match: {source_count:,} records"
            else:
                diff = abs(source_count - target_count)
                return f"Mismatch: Source {source_count:,}, Target {target_count:,} (Difference: {diff:,})"

    elif "Row-wise Data Validation" in check_name:
        import re
        match = re.search(r'Matched:\s*(\d+).*?Mismatched:\s*(\d+)', result)
        if match:
            matched = int(match.group(1))
            mismatched = int(match.group(2))
            total = matched + mismatched
            if mismatched == 0:
                return f"All {total:,} records matched"
            else:
                match_pct = (matched / total * 100) if total > 0 else 0
                return f"{matched:,} matched, {mismatched:,} mismatched ({match_pct:.1f}% match rate)"

    elif "Structure Validation" in check_name:
        if status == "PASS":
            return "Table structures compatible"
        else:
            return "Structure mismatch detected"

    elif "Null Check" in check_name:
        if status == "PASS":
            return "No NULL values found"
        else:
            return "NULL values detected"

    elif "Duplicate Check" in check_name:
        if status == "PASS":
            return "No duplicate records"
        else:
            return "Duplicate records found"

    # Default formatting
    if not result:
        return "✅ Validation completed successfully"
    return result[:80] + "..." if len(result) > 80 else result


def format_validation_result(check_name, result):
    """Format validation result for better display"""
    if "Record Count Check" in check_name:
        # Parse "Source: 83, Target: 83"
        import re
        match = re.search(r'Source:\s*(\d+).*?Target:\s*(\d+)', result)
        if match:
            source_count = match.group(1)
            target_count = match.group(2)
            if source_count == target_count:
                return f'<div class="count-display"><span class="count-label">Records Match:</span> <span class="count-value">{source_count}</span></div>'
            else:
                return f'<div class="count-display"><span class="count-label">Source:</span> <span class="count-value">{source_count}</span> | <span class="count-label">Target:</span> <span class="count-value">{target_count}</span></div>'
    elif "Row-wise Data Validation" in check_name:
        # Parse "Matched: 47, Mismatched: 4"
        import re
        match = re.search(r'Matched:\s*(\d+).*?Mismatched:\s*(\d+)', result)
        if match:
            matched = match.group(1)
            mismatched = match.group(2)
            return f'<div class="data-validation-display"><div class="validation-stat"><span class="stat-label">✅ Matched Records:</span> <span class="stat-value">{matched}</span></div><div class="validation-stat"><span class="stat-label">❌ Mismatched Records:</span> <span class="stat-value">{mismatched}</span></div></div>'
    elif "Structure Validation" in check_name:
        if "matched" in result.lower():
            return '<div class="structure-display"><span class="success-icon">✅</span> Table structures are compatible</div>'
        else:
            return f'<div class="structure-display"><span class="error-icon">❌</span> {result}</div>'
    elif "Null Check" in check_name:
        if "❌" in result:
            return '<div class="null-display"><span class="error-icon">❌</span> NULL values found</div>'
        else:
            return '<div class="null-display"><span class="success-icon">✅</span> No NULL value issues</div>'
    elif "Duplicate Check" in check_name:
        if "❌" in result:
            return '<div class="duplicate-display"><span class="error-icon">❌</span> Duplicate records found</div>'
        else:
            return '<div class="duplicate-display"><span class="success-icon">✅</span> No duplicate issues</div>'

    # Default formatting
    return f'<pre style="margin: 0; white-space: pre-wrap;">{result}</pre>'


def auto_size_columns(wb):
    """Auto-size columns for all sheets"""
    for sheet in wb:
        for col_idx, column in enumerate(sheet.columns, 1):
            max_length = 0
            column_letter = get_column_letter(col_idx)
            
            for cell in column:
                try:
                    if cell.value and cell.coordinate not in sheet.merged_cells:
                        cell_length = len(str(cell.value))
                        if cell_length > max_length:
                            max_length = min(cell_length, 50)  # Cap at 50
                except:
                    pass
            
            adjusted_width = (max_length + 2) * 1.2
            sheet.column_dimensions[column_letter].width = max(adjusted_width, 10)


def style_summary_sheet(sheet):
    """Style the summary sheet"""
    # Title - mild purple
    sheet['A1'].font = Font(bold=True, size=16, color="4F46E5")
    sheet['A1'].fill = PatternFill(start_color="E0E7FF", end_color="E0E7FF", fill_type="solid")
    
    # Subtitle row - very light purple
    sheet['A2'].fill = PatternFill(start_color="F5F3FF", end_color="F5F3FF", fill_type="solid")
    
    # Find and style SOURCE CONFIGURATION section (blue theme)
    for row_idx in range(1, sheet.max_row + 1):
        cell_value = sheet.cell(row_idx, 1).value
        if cell_value == "SOURCE CONFIGURATION":
            # Header row - blue
            sheet.cell(row_idx, 1).font = Font(bold=True, size=12, color="FFFFFF")
            sheet.cell(row_idx, 1).fill = PatternFill(start_color="1E40AF", end_color="1E40AF", fill_type="solid")
            sheet.merge_cells(f'A{row_idx}:B{row_idx}')
            # Detail rows - light blue
            for detail_row in range(row_idx + 1, row_idx + 6):
                if detail_row <= sheet.max_row:
                    sheet.cell(detail_row, 1).font = Font(bold=True, color="1E3A8A")
                    sheet.cell(detail_row, 1).fill = PatternFill(start_color="DBEAFE", end_color="DBEAFE", fill_type="solid")
                    sheet.cell(detail_row, 2).fill = PatternFill(start_color="EFF6FF", end_color="EFF6FF", fill_type="solid")
            break
    
    # Find and style TARGET CONFIGURATION section (purple theme)
    for row_idx in range(1, sheet.max_row + 1):
        cell_value = sheet.cell(row_idx, 1).value
        if cell_value == "TARGET CONFIGURATION":
            # Header row - purple
            sheet.cell(row_idx, 1).font = Font(bold=True, size=12, color="FFFFFF")
            sheet.cell(row_idx, 1).fill = PatternFill(start_color="7C3AED", end_color="7C3AED", fill_type="solid")
            sheet.merge_cells(f'A{row_idx}:B{row_idx}')
            # Detail rows - light purple
            for detail_row in range(row_idx + 1, row_idx + 6):
                if detail_row <= sheet.max_row:
                    sheet.cell(detail_row, 1).font = Font(bold=True, color="6B21A8")
                    sheet.cell(detail_row, 1).fill = PatternFill(start_color="EDE9FE", end_color="EDE9FE", fill_type="solid")
                    sheet.cell(detail_row, 2).fill = PatternFill(start_color="F5F3FF", end_color="F5F3FF", fill_type="solid")
            break
    
    # Find and style VALIDATION SUMMARY section (green/teal theme)
    for row_idx in range(1, sheet.max_row + 1):
        cell_value = sheet.cell(row_idx, 1).value
        if cell_value == "VALIDATION SUMMARY":
            # Section header "VALIDATION SUMMARY" - teal
            sheet.cell(row_idx, 1).font = Font(bold=True, size=12, color="FFFFFF")
            sheet.cell(row_idx, 1).fill = PatternFill(start_color="0D9488", end_color="0D9488", fill_type="solid")
            sheet.merge_cells(f'A{row_idx}:C{row_idx}')
            
            # Column headers row - mild teal
            header_row = row_idx + 1
            for col_idx in range(1, 4):
                cell = sheet.cell(header_row, col_idx)
                if cell.value:
                    cell.font = Font(bold=True, color="FFFFFF")
                    cell.fill = PatternFill(start_color="14B8A6", end_color="14B8A6", fill_type="solid")
                    cell.alignment = Alignment(horizontal='center', vertical='center')
            
            # Status colors for validation rows
            detail_start_row = header_row + 1
            for detail_row_idx in range(detail_start_row, sheet.max_row + 1):
                status_cell = sheet.cell(detail_row_idx, 2)
                if status_cell.value == "PASS":
                    status_cell.fill = PatternFill(start_color="D1FAE5", end_color="D1FAE5", fill_type="solid")
                    status_cell.font = Font(bold=True, color="065F46")
                elif status_cell.value == "FAIL":
                    status_cell.fill = PatternFill(start_color="FEE2E2", end_color="FEE2E2", fill_type="solid")
                    status_cell.font = Font(bold=True, color="991B1B")
                elif status_cell.value and isinstance(status_cell.value, (int, str)) and str(status_cell.value).isdigit():
                    # This is a count row (Total Validations, Passed, Failed)
                    sheet.cell(detail_row_idx, 1).font = Font(bold=True)
                    sheet.cell(detail_row_idx, 2).font = Font(bold=True)
            break
    
    # Adjust column widths for better readability
    sheet.column_dimensions['A'].width = 35
    sheet.column_dimensions['B'].width = 50
    sheet.column_dimensions['C'].width = 80


def style_mismatch_sheet(sheet):
    """Style the mismatch sheet"""
    # Main title - mild blue
    sheet['A1'].font = Font(bold=True, size=14, color="1E40AF")
    sheet['A1'].fill = PatternFill(start_color="DBEAFE", end_color="DBEAFE", fill_type="solid")
    
    # Subtitle - light blue
    sheet['A2'].fill = PatternFill(start_color="EFF6FF", end_color="EFF6FF", fill_type="solid")
    
    # Summary header row "Category, Count" - mild sky blue
    for cell in sheet[4]:
        if cell.value:
            cell.font = Font(bold=True, color="075985")
            cell.fill = PatternFill(start_color="BAE6FD", end_color="BAE6FD", fill_type="solid")
            cell.alignment = Alignment(horizontal='center', vertical='center')
    
    # Section headers and column headers
    for row in sheet.iter_rows():
        for cell in row:
            if cell.value:
                cell_value = str(cell.value)
                # Section headers "RECORDS ONLY IN SOURCE/TARGET" - mild amber
                if "RECORDS ONLY IN" in cell_value:
                    cell.font = Font(bold=True, size=12, color="92400E")
                    cell.fill = PatternFill(start_color="FEF3C7", end_color="FEF3C7", fill_type="solid")
                # Column headers (row after section header) - lighter amber
                elif cell.row > 1 and any("RECORDS ONLY IN" in str(sheet.cell(cell.row - 1, c).value or "") for c in range(1, sheet.max_column + 1)):
                    cell.font = Font(bold=True, color="78350F")
                    cell.fill = PatternFill(start_color="FDE68A", end_color="FDE68A", fill_type="solid")
                    cell.alignment = Alignment(horizontal='center', vertical='center')


def style_matched_sheet(sheet):
    """Style the matched records sheet"""
    # Main title - green theme
    sheet['A1'].font = Font(bold=True, size=14, color="065F46")
    sheet['A1'].fill = PatternFill(start_color="D1FAE5", end_color="D1FAE5", fill_type="solid")
    
    # Subtitle
    if sheet.max_row >= 2:
        sheet['A2'].font = Font(italic=True, size=10, color="374151")
    
    # Summary statistics
    for row_idx in range(3, 7):
        if row_idx <= sheet.max_row:
            for col_idx in range(1, 3):
                cell = sheet.cell(row_idx, col_idx)
                if cell.value:
                    cell.font = Font(bold=True if col_idx == 1 else False)
                    cell.alignment = Alignment(horizontal='left', vertical='center')
    
    # Column headers - find the header row
    for row_idx in range(1, min(sheet.max_row + 1, 20)):
        cell_value = sheet.cell(row_idx, 1).value
        if cell_value and "MATCHED RECORD DETAILS" in str(cell_value):
            # Found the header section
            header_row_idx = row_idx + 1
            if header_row_idx <= sheet.max_row:
                for col_idx in range(1, sheet.max_column + 1):
                    cell = sheet.cell(header_row_idx, col_idx)
                    if cell.value:
                        cell.font = Font(bold=True, color="FFFFFF")
                        cell.fill = PatternFill(start_color="10B981", end_color="10B981", fill_type="solid")
                        cell.alignment = Alignment(horizontal='center', vertical='center')
                
                # Style data rows with alternating colors
                for data_row_idx in range(header_row_idx + 1, sheet.max_row + 1):
                    row_color = "F0FDF4" if (data_row_idx - header_row_idx) % 2 == 0 else "FFFFFF"
                    for col_idx in range(1, sheet.max_column + 1):
                        cell = sheet.cell(data_row_idx, col_idx)
                        cell.fill = PatternFill(start_color=row_color, end_color=row_color, fill_type="solid")
                        cell.alignment = Alignment(horizontal='left', vertical='center')
            break


def style_mismatch_sheet_comparison(sheet):
    """Style the mismatch sheet with source vs target comparison format"""
    # Main title - mild blue
    sheet['A1'].font = Font(bold=True, size=14, color="1E40AF")
    sheet['A1'].fill = PatternFill(start_color="DBEAFE", end_color="DBEAFE", fill_type="solid")
    
    # Subtitle - light blue
    sheet['A2'].fill = PatternFill(start_color="EFF6FF", end_color="EFF6FF", fill_type="solid")
    
    # Summary header row "Category, Count" - mild sky blue
    for cell in sheet[4]:
        if cell.value:
            cell.font = Font(bold=True, color="075985")
            cell.fill = PatternFill(start_color="BAE6FD", end_color="BAE6FD", fill_type="solid")
            cell.alignment = Alignment(horizontal='center', vertical='center')
    
    # Find the comparison section header and table
    comparison_header_row = None
    header_row = None
    
    for row_idx, row in enumerate(sheet.iter_rows(), 1):
        for cell in row:
            if cell.value and "SOURCE VS TARGET COMPARISON" in str(cell.value):
                comparison_header_row = row_idx
                header_row = row_idx + 2  # Header is 2 rows after section title
                break
        if comparison_header_row:
            break
    
    # Style section header
    if comparison_header_row:
        sheet.cell(comparison_header_row, 1).font = Font(bold=True, size=12, color="92400E")
        sheet.cell(comparison_header_row, 1).fill = PatternFill(start_color="FEF3C7", end_color="FEF3C7", fill_type="solid")
    
    # Style column headers with alternating colors for src/tgt
    if header_row:
        for col_idx, cell in enumerate(sheet[header_row], 1):
            if cell.value:
                cell.font = Font(bold=True, color="FFFFFF")
                cell.alignment = Alignment(horizontal='center', vertical='center')
                
                # Row # column
                if col_idx == 1:
                    cell.fill = PatternFill(start_color="667EEA", end_color="667EEA", fill_type="solid")
                # Source columns (odd columns after Row #)
                elif col_idx % 2 == 0:
                    cell.fill = PatternFill(start_color="3498DB", end_color="3498DB", fill_type="solid")
                # Target columns (even columns after Row #)
                else:
                    cell.fill = PatternFill(start_color="9B59B6", end_color="9B59B6", fill_type="solid")
        
        # Style data rows with comparison highlighting
        data_start_row = header_row + 1
        for row_idx in range(data_start_row, sheet.max_row + 1):
            # Alternate row colors
            row_color = "FCE8E8" if (row_idx - data_start_row) % 2 == 0 else "FFFFFF"
            
            for col_idx in range(1, sheet.max_column + 1):
                cell = sheet.cell(row_idx, col_idx)
                
                # Row # column - gradient background
                if col_idx == 1:
                    cell.fill = PatternFill(start_color="667EEA", end_color="667EEA", fill_type="solid")
                    cell.font = Font(bold=True, color="FFFFFF")
                    cell.alignment = Alignment(horizontal='center', vertical='center')
                else:
                    # Check if values differ between source and target
                    if col_idx % 2 == 0:  # Source column
                        target_col_idx = col_idx + 1
                        if target_col_idx <= sheet.max_column:
                            src_value = str(cell.value) if cell.value else ''
                            tgt_value = str(sheet.cell(row_idx, target_col_idx).value) if sheet.cell(row_idx, target_col_idx).value else ''
                            
                            # Highlight if different or one is N/A
                            if src_value == 'N/A' or tgt_value == 'N/A':
                                cell.fill = PatternFill(start_color="FFEBEE", end_color="FFEBEE", fill_type="solid")
                                cell.font = Font(italic=True, color="000000")  # Black text for N/A values
                            elif src_value != tgt_value:
                                cell.fill = PatternFill(start_color="FFF3CD", end_color="FFF3CD", fill_type="solid")
                                cell.font = Font(bold=True, color="000000")  # Black text for mismatched values
                            else:
                                cell.fill = PatternFill(start_color=row_color, end_color=row_color, fill_type="solid")
                                cell.font = Font(color="000000")  # Black text for matching values
                    else:  # Target column
                        src_col_idx = col_idx - 1
                        src_value = str(sheet.cell(row_idx, src_col_idx).value) if sheet.cell(row_idx, src_col_idx).value else ''
                        tgt_value = str(cell.value) if cell.value else ''
                        
                        # Highlight if different or one is N/A
                        if src_value == 'N/A' or tgt_value == 'N/A':
                            cell.fill = PatternFill(start_color="FFEBEE", end_color="FFEBEE", fill_type="solid")
                            cell.font = Font(italic=True, color="000000")  # Black text for N/A values
                        elif src_value != tgt_value:
                            cell.fill = PatternFill(start_color="FFF3CD", end_color="FFF3CD", fill_type="solid")
                            cell.font = Font(bold=True, color="000000")  # Black text for mismatched values
                        else:
                            cell.fill = PatternFill(start_color=row_color, end_color=row_color, fill_type="solid")
                            cell.font = Font(color="000000")  # Black text for matching values
                    
                    cell.alignment = Alignment(horizontal='left', vertical='center')


def style_duplicate_sheet(sheet):
    """Style the duplicate sheet"""
    # Main title - mild rose
    sheet['A1'].font = Font(bold=True, size=14, color="BE123C")
    sheet['A1'].fill = PatternFill(start_color="FFE4E6", end_color="FFE4E6", fill_type="solid")
    
    # Subtitle - light rose
    sheet['A2'].fill = PatternFill(start_color="FFF1F2", end_color="FFF1F2", fill_type="solid")
    
    # Summary row - mild pink
    sheet['A4'].fill = PatternFill(start_color="FBCFE8", end_color="FBCFE8", fill_type="solid")
    sheet['A4'].font = Font(bold=True)
    
    # Section headers and column headers
    for row in sheet.iter_rows():
        for cell in row:
            if cell.value:
                cell_value = str(cell.value)
                # Section header "DUPLICATE RECORD DETAILS" - mild rose
                if "DUPLICATE RECORD DETAILS" in cell_value:
                    cell.font = Font(bold=True, size=12, color="9F1239")
                    cell.fill = PatternFill(start_color="FECDD3", end_color="FECDD3", fill_type="solid")
                # Column headers (row after section header) - lighter rose
                elif cell.row > 1 and any("DUPLICATE RECORD DETAILS" in str(sheet.cell(cell.row - 1, c).value or "") for c in range(1, sheet.max_column + 1)):
                    cell.font = Font(bold=True, color="881337")
                    cell.fill = PatternFill(start_color="FECACA", end_color="FECACA", fill_type="solid")
                    cell.alignment = Alignment(horizontal='center', vertical='center')


def style_counts_sheet(sheet):
    """Style the record counts sheet"""
    # Main title - mild teal
    sheet['A1'].font = Font(bold=True, size=14, color="115E59")
    sheet['A1'].fill = PatternFill(start_color="CCFBF1", end_color="CCFBF1", fill_type="solid")
    
    # Column headers row - mild cyan
    for cell in sheet[3]:
        if cell.value:
            cell.font = Font(bold=True, color="164E63")
            cell.fill = PatternFill(start_color="A5F3FC", end_color="A5F3FC", fill_type="solid")
            cell.alignment = Alignment(horizontal='center', vertical='center')


def strip_html_tags(text):
    """Remove HTML tags from text"""
    import re
    clean = re.compile('<.*?>')
    return re.sub(clean, '', str(text))


def style_validation_detail_sheet(sheet):
    """Style individual validation detail sheets"""
    # Main title
    sheet['A1'].font = Font(bold=True, size=14, color="1F2937")
    sheet['A1'].fill = PatternFill(start_color="DBEAFE", end_color="DBEAFE", fill_type="solid")
    
    # Summary section headers
    if sheet['A4'].value:
        sheet['A4'].font = Font(bold=True, size=11, color="374151")
        sheet['A4'].fill = PatternFill(start_color="F3F4F6", end_color="F3F4F6", fill_type="solid")
    
    # Column headers for validation details
    for row_idx in range(1, sheet.max_row + 1):
        cell_value = sheet.cell(row_idx, 1).value
        if cell_value and "Validation Details" in str(cell_value):
            # Found the header row
            for col_idx in range(1, 4):
                cell = sheet.cell(row_idx + 1, col_idx)
                if cell.value:
                    cell.font = Font(bold=True, color="FFFFFF")
                    cell.fill = PatternFill(start_color="3B82F6", end_color="3B82F6", fill_type="solid")
                    cell.alignment = Alignment(horizontal='center', vertical='center')
            
            # Style data rows
            for data_row_idx in range(row_idx + 2, sheet.max_row + 1):
                for col_idx in range(1, 4):
                    cell = sheet.cell(data_row_idx, col_idx)
                    if col_idx == 2 and cell.value:  # Status column
                        if cell.value == "PASS":
                            cell.fill = PatternFill(start_color="D1FAE5", end_color="D1FAE5", fill_type="solid")
                            cell.font = Font(bold=True, color="065F46")
                        elif cell.value == "FAIL":
                            cell.fill = PatternFill(start_color="FEE2E2", end_color="FEE2E2", fill_type="solid")
                            cell.font = Font(bold=True, color="991B1B")
                        cell.alignment = Alignment(horizontal='center', vertical='center')
                    else:
                        cell.alignment = Alignment(horizontal='left', vertical='top', wrap_text=True)
            break
