#!/usr/bin/env python3
"""
HTML JSON Comparison Tool

A robust CLI tool that compares JSON responses embedded in HTML diff files
and reports field-level mismatches in Excel format.
"""

import argparse
import json
import os
import re
import sys
from pathlib import Path
from typing import Dict, List, Optional, Tuple, Union, Any

try:
    from bs4 import BeautifulSoup
    import openpyxl
    from openpyxl import Workbook
except ImportError as e:
    print(f"Missing required dependency: {e}")
    print("Please install with: py -m pip install beautifulsoup4 lxml openpyxl")
    sys.exit(1)


def clean_json_text(text: str) -> str:
    """Clean HTML noise from JSON text."""
    # Remove HTML entities
    text = text.replace('&nbsp;', ' ')
    text = text.replace('\xa0', ' ')
    text = text.replace('&amp;', '&')
    text = text.replace('&lt;', '<')
    text = text.replace('&gt;', '>')
    text = text.replace('&quot;', '"')
    
    # Remove stray HTML tags and spans
    text = re.sub(r'<[^>]+>', '', text)
    
    # Clean up extra whitespace
    text = re.sub(r'\s+', ' ', text)
    text = text.strip()
    
    # Fix common separator issues (semicolon instead of colon)
    text = re.sub(r'"\s*;\s*"', '": "', text)
    
    # Fix malformed JSON patterns
    text = re.sub(r'& nbsp;', ' ', text)
    text = re.sub(r'&nbsp;', ' ', text)
    text = re.sub(r'&nbsp', ' ', text)
    
    # Fix broken quotes and colons
    text = re.sub(r'"\s*:\s*"', '": "', text)
    text = re.sub(r'"\s*,\s*"', '", "', text)
    
    # Remove any remaining HTML artifacts
    text = re.sub(r'[^\x20-\x7E]', ' ', text)  # Remove non-printable characters
    text = re.sub(r'\s+', ' ', text)  # Clean up multiple spaces
    
    return text


def find_balanced_json(text: str) -> Optional[str]:
    """Find the first balanced JSON object or array in text."""
    text = clean_json_text(text)
    
    # Find first opening brace or bracket
    start_pos = -1
    for i, char in enumerate(text):
        if char in '{[':
            start_pos = i
            break
    
    if start_pos == -1:
        return None
    
    # Find matching closing brace/bracket
    open_char = text[start_pos]
    close_char = '}' if open_char == '{' else ']'
    
    brace_count = 0
    in_string = False
    escape_next = False
    
    for i in range(start_pos, len(text)):
        char = text[i]
        
        if escape_next:
            escape_next = False
            continue
            
        if char == '\\':
            escape_next = True
            continue
            
        if char == '"' and not escape_next:
            in_string = not in_string
            continue
            
        if not in_string:
            if char == open_char:
                brace_count += 1
            elif char == close_char:
                brace_count -= 1
                if brace_count == 0:
                    return text[start_pos:i+1]
    
    return None


def extract_jsons_from_html(html_path: str) -> Tuple[Optional[str], Optional[str], Optional[str]]:
    """
    Extract left and right JSON from HTML diff file.
    Returns: (left_json_str, right_json_str, error_msg_or_None)
    """
    try:
        with open(html_path, 'r', encoding='utf-8', errors='ignore') as f:
            content = f.read()
        
        soup = BeautifulSoup(content, 'lxml')
        
        # Primary method: Use diff classes
        left_cells = soup.find_all('td', class_='diff_sub')
        right_cells = soup.find_all('td', class_='diff_add')
        change_cells = soup.find_all('td', class_='diff_chg')
        
        if left_cells or right_cells or change_cells:
            # Extract text from diff cells
            left_text = ' '.join([cell.get_text() for cell in left_cells])
            right_text = ' '.join([cell.get_text() for cell in right_cells])
            
            # Also include change cells in both sides for context
            change_text = ' '.join([cell.get_text() for cell in change_cells])
            left_text += ' ' + change_text
            right_text += ' ' + change_text
            
            left_json = find_balanced_json(left_text)
            right_json = find_balanced_json(right_text)
            
            if left_json and right_json:
                return left_json, right_json, None
        
        # Fallback method: Reconstruct from table rows
        table = soup.find('table', class_='diff')
        if not table:
            return None, None, "No diff table found"
        
        left_parts = []
        right_parts = []
        
        for row in table.find_all('tr'):
            cells = row.find_all('td')
            if len(cells) >= 6:  # diff format has 6 columns
                # Left side is typically columns 2-3, right side is 5-6
                left_cell = cells[2] if len(cells) > 2 else None
                right_cell = cells[5] if len(cells) > 5 else None
                
                if left_cell:
                    left_text = left_cell.get_text()
                    # Include all non-empty content, even single characters
                    if left_text.strip():
                        left_parts.append(left_text)
                
                if right_cell:
                    right_text = right_cell.get_text()
                    # Include all non-empty content, even single characters
                    if right_text.strip():
                        right_parts.append(right_text)
        
        # Try to reconstruct JSON by joining parts
        if left_parts or right_parts:
            left_text = ''.join(left_parts)
            right_text = ''.join(right_parts)
            
            left_json = find_balanced_json(left_text)
            right_json = find_balanced_json(right_text)
            
            if left_json and right_json:
                return left_json, right_json, None
        
        return None, None, "Could not extract JSON from HTML"
        
    except Exception as e:
        return None, None, f"Error reading HTML file: {str(e)}"


def parse_json_string(s: str) -> Tuple[Optional[Union[dict, list]], Optional[str]]:
    """Parse JSON string with error handling."""
    try:
        return json.loads(s), None
    except json.JSONDecodeError as e:
        return None, f"JSON parse error: {str(e)}"


def canonical_record_id(record_node: dict) -> Optional[str]:
    """Extract normalized record ID from a record object."""
    if not isinstance(record_node, dict):
        return None
    
    # Try different possible ID field names (case-insensitive)
    id_fields = ['id', 'recordId', 'record_id', 'ID', 'RecordId']
    
    for field in id_fields:
        if field in record_node:
            return str(record_node[field])
        # Case-insensitive search
        for key, value in record_node.items():
            if key.lower() == field.lower():
                return str(value)
    
    return None


def find_records_array(data: Union[dict, list]) -> List[dict]:
    """Find the records array in JSON data."""
    if isinstance(data, list):
        return data
    elif isinstance(data, dict):
        # Look for records array
        for key in ['records', 'data', 'items', 'results']:
            if key in data and isinstance(data[key], list):
                return data[key]
        # If no records key, return the dict itself as a single record
        return [data]
    return []


def compare_field_values(prod_val: Any, our_val: Any, field_path: str = "") -> List[Tuple[str, str, str, str, str]]:
    """Compare two field values recursively."""
    results = []
    
    if prod_val is None and our_val is None:
        return results
    elif prod_val is None:
        results.append(("", str(our_val), "MissingInProd", field_path, ""))
    elif our_val is None:
        results.append((str(prod_val), "", "MissingInOur", field_path, ""))
    elif isinstance(prod_val, dict) and isinstance(our_val, dict):
        # Compare dictionaries recursively
        all_keys = set(prod_val.keys()) | set(our_val.keys())
        for key in all_keys:
            prod_sub = prod_val.get(key)
            our_sub = our_val.get(key)
            sub_path = f"{field_path}.{key}" if field_path else key
            results.extend(compare_field_values(prod_sub, our_sub, sub_path))
    elif isinstance(prod_val, list) and isinstance(our_val, list):
        # Compare lists - special handling for fields arrays
        if field_path.endswith('.fields') or field_path == 'fields':
            # For fields arrays, compare by name field
            prod_fields = {f.get('name', ''): f for f in prod_val if isinstance(f, dict) and 'name' in f}
            our_fields = {f.get('name', ''): f for f in our_val if isinstance(f, dict) and 'name' in f}
            
            all_field_names = set(prod_fields.keys()) | set(our_fields.keys())
            for field_name in all_field_names:
                if field_name:  # Skip empty field names
                    prod_field = prod_fields.get(field_name, {})
                    our_field = our_fields.get(field_name, {})
                    
                    prod_value = prod_field.get('value', '')
                    our_value = our_field.get('value', '')
                    
                    if str(prod_value) != str(our_value):
                        results.append((str(prod_value), str(our_value), "Mismatch", field_name, ""))
        else:
            # Regular list comparison
            max_len = max(len(prod_val), len(our_val))
            for i in range(max_len):
                prod_item = prod_val[i] if i < len(prod_val) else None
                our_item = our_val[i] if i < len(our_val) else None
                sub_path = f"{field_path}[{i}]" if field_path else f"[{i}]"
                results.extend(compare_field_values(prod_item, our_item, sub_path))
    else:
        # Compare primitive values
        if str(prod_val) != str(our_val):
            results.append((str(prod_val), str(our_val), "Mismatch", field_path, ""))
        else:
            results.append((str(prod_val), str(our_val), "Match", field_path, ""))
    
    return results


def compare_two_jsons(prod_obj: Union[dict, list], our_obj: Union[dict, list], 
                     test_case_filename: str) -> List[Tuple[str, str, str, str, str, str]]:
    """Compare two JSON objects and return comparison results."""
    results = []
    
    try:
        prod_records = find_records_array(prod_obj)
        our_records = find_records_array(our_obj)
        
        # Create lookup dictionaries by record ID
        prod_by_id = {}
        our_by_id = {}
        
        for record in prod_records:
            record_id = canonical_record_id(record)
            if record_id and record_id != "0001":  # Skip record 0001
                prod_by_id[record_id] = record
        
        for record in our_records:
            record_id = canonical_record_id(record)
            if record_id and record_id != "0001":  # Skip record 0001
                our_by_id[record_id] = record
        
        # Compare records
        all_record_ids = set(prod_by_id.keys()) | set(our_by_id.keys())
        
        for record_id in all_record_ids:
            if record_id in prod_by_id and record_id not in our_by_id:
                # Missing in our
                prod_record = prod_by_id[record_id]
                code_val = ""
                if isinstance(prod_record, dict):
                    code_val = str(prod_record.get('Code', prod_record.get('returnCode', '')))
                results.append((test_case_filename, record_id, "-", code_val, "MISSING", "MissingInOur"))
            elif record_id in our_by_id and record_id not in prod_by_id:
                # Missing in prod
                our_record = our_by_id[record_id]
                code_val = ""
                if isinstance(our_record, dict):
                    code_val = str(our_record.get('Code', our_record.get('returnCode', '')))
                results.append((test_case_filename, record_id, "-", "MISSING", code_val, "MissingInProd"))
            else:
                # Both exist, compare fields
                prod_record = prod_by_id[record_id]
                our_record = our_by_id[record_id]
                
                field_comparisons = compare_field_values(prod_record, our_record)
                for prod_val, our_val, result, field_path, _ in field_comparisons:
                    if result != "Match":  # Only report non-matches
                        results.append((test_case_filename, record_id, field_path, prod_val, our_val, result))
    
    except Exception as e:
        results.append((test_case_filename, "-", "-", "", "", f"ParseError: {str(e)}"))
    
    return results


def write_results_to_excel(rows: List[Tuple[str, str, str, str, str, str]], out_path: str):
    """Write comparison results to Excel file."""
    wb = Workbook()
    ws = wb.active
    ws.title = "JSON Comparison Results"
    
    # Write headers
    headers = ["TestCaseFileName", "RecordId", "Field", "ProdValue", "OurValue", "Result"]
    for col, header in enumerate(headers, 1):
        ws.cell(row=1, column=col, value=header)
    
    # Write data rows
    for row_idx, row_data in enumerate(rows, 2):
        for col_idx, value in enumerate(row_data, 1):
            ws.cell(row=row_idx, column=col_idx, value=value)
    
    # Auto-adjust column widths
    for column in ws.columns:
        max_length = 0
        column_letter = column[0].column_letter
        for cell in column:
            try:
                if len(str(cell.value)) > max_length:
                    max_length = len(str(cell.value))
            except:
                pass
        adjusted_width = min(max_length + 2, 50)
        ws.column_dimensions[column_letter].width = adjusted_width
    
    wb.save(out_path)


def save_debug_snippet(html_path: str, left_json: str, right_json: str, error_msg: str):
    """Save debug snippet for failed parsing."""
    debug_path = html_path.replace('.html', '_debug.txt')
    with open(debug_path, 'w', encoding='utf-8') as f:
        f.write(f"Error: {error_msg}\n\n")
        f.write("Left JSON (first 800 chars):\n")
        f.write(left_json[:800] if left_json else "None\n")
        f.write("\n\nRight JSON (first 800 chars):\n")
        f.write(right_json[:800] if right_json else "None\n")


def main(argv):
    """Main CLI function."""
    parser = argparse.ArgumentParser(description='Compare JSON responses in HTML diff files')
    parser.add_argument('input_folder', help='Folder containing HTML diff files')
    parser.add_argument('output_excel', help='Output Excel file path')
    parser.add_argument('--debug', action='store_true', help='Save debug snippets for failed files')
    
    args = parser.parse_args(argv)
    
    input_folder = Path(args.input_folder)
    output_excel = Path(args.output_excel)
    
    if not input_folder.exists():
        print(f"Error: Input folder '{input_folder}' does not exist")
        return 1
    
    # Find all HTML files
    html_files = list(input_folder.glob('*.html'))
    if not html_files:
        print(f"No HTML files found in '{input_folder}'")
        return 1
    
    print(f"Found {len(html_files)} HTML files to process")
    
    all_results = []
    files_processed = 0
    files_with_errors = 0
    total_mismatches = 0
    
    for html_file in html_files:
        print(f"Processing: {html_file.name}")
        
        # Extract JSONs
        left_json, right_json, error_msg = extract_jsons_from_html(str(html_file))
        
        if error_msg or not left_json or not right_json:
            print(f"  Error: {error_msg}")
            files_with_errors += 1
            
            if args.debug:
                save_debug_snippet(str(html_file), left_json or "", right_json or "", error_msg or "Unknown error")
            
            all_results.append((html_file.name, "-", "-", "", "", "ParseError"))
            continue
        
        # Parse JSONs
        prod_obj, parse_error = parse_json_string(left_json)
        our_obj, parse_error2 = parse_json_string(right_json)
        
        if parse_error or parse_error2 or prod_obj is None or our_obj is None:
            error_msg = parse_error or parse_error2 or "Failed to parse JSON"
            print(f"  JSON Parse Error: {error_msg}")
            files_with_errors += 1
            
            if args.debug:
                save_debug_snippet(str(html_file), left_json, right_json, error_msg)
            
            all_results.append((html_file.name, "-", "-", "", "", "ParseError"))
            continue
        
        # Compare JSONs
        file_results = compare_two_jsons(prod_obj, our_obj, html_file.name)
        all_results.extend(file_results)
        
        # Count mismatches (excluding ParseError and Match)
        file_mismatches = sum(1 for r in file_results if r[5] not in ["ParseError", "Match"])
        total_mismatches += file_mismatches
        
        if file_mismatches > 0:
            print(f"  Found {file_mismatches} mismatches")
        else:
            print(f"  No mismatches found")
        
        files_processed += 1
    
    # Write results to Excel
    print(f"\nWriting results to {output_excel}")
    write_results_to_excel(all_results, str(output_excel))
    
    # Print summary
    print(f"\nSummary:")
    print(f"  Files processed: {files_processed}")
    print(f"  Files with errors: {files_with_errors}")
    print(f"  Total mismatches found: {total_mismatches}")
    print(f"  Results written to: {output_excel}")
    
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
