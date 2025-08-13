import win32com.client as win32
import os
import json
import re
from datetime import datetime
from collections import defaultdict

def extract_vba_and_formulas(excel_file, specific_sheet=None):
    """
    Extract VBA code and formulas from an Excel file
    
    Args:
        excel_file: Path to Excel file
        specific_sheet: Name of specific sheet to analyze (None for all sheets)
    """
    if not os.path.exists(excel_file):
        print(f"Error: File does not exist: {excel_file}")
        return None
    
    excel_file = os.path.abspath(excel_file)
    print(f"Opening: {excel_file}")
    
    xl = None
    wb = None
    
    try:
        xl = win32.Dispatch("Excel.Application")
        xl.Visible = False
        xl.DisplayAlerts = False
        
        wb = xl.Workbooks.Open(excel_file)
        if wb is None:
            print("Error: Could not open workbook")
            return None
            
        print(f"Workbook opened: {wb.Name}")
        
        results = {
            'vba_code': {},
            'formulas': {},
            'metadata': {
                'extraction_time': datetime.now().isoformat(),
                'file_name': wb.Name,
                'total_sheets': wb.Worksheets.Count
            }
        }
        
        # Extract VBA Code
        print("\n=== EXTRACTING VBA CODE ===")
        results['vba_code'] = extract_vba_code(wb)
        
        # Extract Formulas
        print("\n=== EXTRACTING FORMULAS ===")
        results['formulas'] = extract_formulas(wb, specific_sheet)
        
        return results
        
    except Exception as e:
        print(f"Error: {e}")
        return None
        
    finally:
        if wb:
            wb.Close(False)
        if xl:
            xl.Quit()
        print("Excel closed")

def extract_vba_code(wb):
    """Extract VBA code from workbook"""
    vba_data = {
        'components': {},
        'summary': {
            'total_components': 0,
            'total_lines': 0
        }
    }
    
    try:
        vb_project = wb.VBProject
        print(f"VBA Project: {vb_project.Name}")
        
        for component in vb_project.VBComponents:
            comp_name = component.Name
            comp_type = get_component_type(component.Type)
            
            print(f"Processing: {comp_name} [{comp_type}]")
            
            try:
                code_module = component.CodeModule
                line_count = code_module.CountOfLines
                
                if line_count > 0:
                    code = code_module.Lines(1, line_count)
                    
                    vba_data['components'][comp_name] = {
                        'type': comp_type,
                        'code': code,
                        'line_count': line_count,
                        'procedures': extract_procedures(code)
                    }
                    
                    vba_data['summary']['total_lines'] += line_count
                    print(f"  Extracted {line_count} lines")
                else:
                    print(f"  No code found")
                    
            except Exception as e:
                print(f"  Error reading {comp_name}: {e}")
        
        vba_data['summary']['total_components'] = len(vba_data['components'])
        
    except Exception as e:
        print(f"VBA extraction error: {e}")
    
    return vba_data

def extract_formulas(wb, specific_sheet=None):
    """Extract formulas from worksheets"""
    formula_data = {
        'by_sheet': {},
        'functions_used': defaultdict(int),
        'summary': {
            'total_formulas': 0,
            'sheets_analyzed': []
        }
    }
    
    sheets_to_process = [wb.Worksheets(specific_sheet)] if specific_sheet else wb.Worksheets
    
    for ws in sheets_to_process:
        sheet_name = ws.Name
        print(f"Processing sheet: {sheet_name}")
        
        sheet_formulas = []
        
        try:
            used_range = ws.UsedRange
            if used_range is None:
                print(f"  No data in {sheet_name}")
                continue
            
            print(f"  Range: {used_range.Address}")
            
            for row in range(1, used_range.Rows.Count + 1):
                for col in range(1, used_range.Columns.Count + 1):
                    try:
                        cell = ws.Cells(row, col)
                        
                        if cell.HasFormula:
                            formula = cell.Formula
                            
                            formula_info = {
                                'cell': cell.Address,
                                'formula': formula,
                                'value': str(cell.Value) if cell.Value is not None else ""
                            }
                            
                            sheet_formulas.append(formula_info)
                            
                            # Count functions used
                            functions = extract_functions_from_formula(formula)
                            for func in functions:
                                formula_data['functions_used'][func] += 1
                                
                    except:
                        pass
            
            formula_data['by_sheet'][sheet_name] = sheet_formulas
            formula_data['summary']['sheets_analyzed'].append(sheet_name)
            formula_data['summary']['total_formulas'] += len(sheet_formulas)
            
            print(f"  Found {len(sheet_formulas)} formulas")
            
        except Exception as e:
            print(f"  Error in sheet {sheet_name}: {e}")
    
    # Convert defaultdict to regular dict for JSON
    formula_data['functions_used'] = dict(formula_data['functions_used'])
    
    return formula_data

def get_component_type(type_num):
    """Convert component type number to name"""
    types = {
        1: "Standard Module",
        2: "Class Module",
        3: "UserForm",
        100: "Document"
    }
    return types.get(type_num, f"Unknown ({type_num})")

def extract_procedures(code):
    """Extract procedure names from VBA code"""
    procedures = []
    lines = code.split('\n')
    
    for line in lines:
        line = line.strip().lower()
        if line.startswith(('sub ', 'function ', 'private sub ', 'public sub ', 'private function ', 'public function ')):
            # Extract procedure name
            parts = line.split('(')[0].split()
            if len(parts) >= 2:
                proc_name = parts[-1]
                proc_type = "Sub" if "sub" in line else "Function"
                visibility = "Private" if "private" in line else "Public"
                
                procedures.append({
                    'name': proc_name,
                    'type': proc_type,
                    'visibility': visibility
                })
    
    return procedures

def extract_functions_from_formula(formula):
    """Extract Excel function names from formula"""
    if formula.startswith('='):
        formula = formula[1:]
    
    # Find function names (letters followed by opening parenthesis)
    function_pattern = r'\b([A-Z][A-Z0-9_]*)\s*\('
    functions = re.findall(function_pattern, formula.upper())
    
    return list(set(functions))

def save_to_json(results, output_file="excel_analysis.json"):
    """Save results to JSON file"""
    if not results:
        print("No results to save")
        return
    
    # Add summary statistics
    results['summary'] = {
        'vba': {
            'total_components': len(results['vba_code']['components']),
            'total_lines_of_code': results['vba_code']['summary']['total_lines'],
            'component_types': {}
        },
        'formulas': {
            'total_formulas': results['formulas']['summary']['total_formulas'],
            'sheets_with_formulas': len(results['formulas']['by_sheet']),
            'top_functions': []
        }
    }
    
    # Count component types
    for comp_data in results['vba_code']['components'].values():
        comp_type = comp_data['type']
        results['summary']['vba']['component_types'][comp_type] = \
            results['summary']['vba']['component_types'].get(comp_type, 0) + 1
    
    # Get top Excel functions
    if results['formulas']['functions_used']:
        sorted_functions = sorted(
            results['formulas']['functions_used'].items(), 
            key=lambda x: x[1], 
            reverse=True
        )
        results['summary']['formulas']['top_functions'] = [
            {'function': func, 'count': count} 
            for func, count in sorted_functions[:10]
        ]
    
    with open(output_file, 'w', encoding='utf-8') as f:
        json.dump(results, f, indent=2, ensure_ascii=False)
    
    print(f"Results saved to: {output_file}")

def print_summary(results):
    """Print a summary of extracted data"""
    if not results:
        return
    
    print("\n" + "="*50)
    print("EXTRACTION SUMMARY")
    print("="*50)
    
    # VBA Summary
    vba_data = results['vba_code']
    print(f"VBA Components: {len(vba_data['components'])}")
    print(f"Total Lines of Code: {vba_data['summary']['total_lines']}")
    
    if vba_data['components']:
        print("VBA Components found:")
        for comp_name, comp_data in vba_data['components'].items():
            procedures = comp_data['procedures']
            print(f"  {comp_name} [{comp_data['type']}] - {comp_data['line_count']} lines, {len(procedures)} procedures")
    
    # Formula Summary
    formula_data = results['formulas']
    print(f"\nFormulas: {formula_data['summary']['total_formulas']}")
    print(f"Sheets analyzed: {len(formula_data['by_sheet'])}")
    
    if formula_data['functions_used']:
        print("Top Excel functions:")
        sorted_funcs = sorted(formula_data['functions_used'].items(), key=lambda x: x[1], reverse=True)
        for func, count in sorted_funcs[:5]:
            print(f"  {func}: {count} times")

# Main execution
if __name__ == "__main__":
    excel_file = "test.xlsm"
    
    print("=== File Check ===")
    print(f"File exists: {os.path.exists(excel_file)}")
    if os.path.exists(excel_file):
        print(f"File size: {os.path.getsize(excel_file)} bytes")
    
    # Extract data
    results = extract_vba_and_formulas(excel_file)
    
    if results:
        # Print summary
        print_summary(results)
        
        # Save to JSON
        save_to_json(results)
        
        print("\nExtraction completed successfully!")
    else:
        print("Extraction failed!")
