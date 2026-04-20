#pip install openpyxl anthropic

import anthropic

"""
Generalised Excel Model Extractor
----------------------------------
Point it at any Excel file and it produces a structured summary:
- All sheets and their populated cells
- All formulas with plain English explanation of what they reference
- Cross-sheet dependencies
- Which cells are inputs vs calculations vs lookup tables

Usage:
    python excel_extractor.py <path_to_excel_file>
"""

import openpyxl
import re
import json
import sys
from collections import defaultdict


def extract_sheet_references(formula):
    """Parse a formula string and return any cross-sheet references found."""
    # Matches patterns like SheetName!A1 or 'Sheet Name'!A1
    pattern = r"'?([A-Za-z0-9_ ]+)'?!([A-Z]+[0-9]+(?::[A-Z]+[0-9]+)?)"
    matches = re.findall(pattern, formula)
    return [(sheet.strip("'"), cell) for sheet, cell in matches]


def extract_named_references(formula):
    """Extract named range references from a formula (e.g. i_AOI, t_Territory)."""
    # Named ranges typically look like word characters not followed by !
    pattern = r'\b([a-zA-Z_][a-zA-Z0-9_]+)\b(?!!)'
    matches = re.findall(pattern, formula)
    # Filter out Excel function names
    excel_functions = {
        'IF', 'VLOOKUP', 'HLOOKUP', 'SUM', 'PRODUCT', 'MATCH', 'INDEX',
        'ROUNDUP', 'ROUND', 'TRUE', 'FALSE', 'AND', 'OR', 'NOT', 'IFERROR',
        'SUMIF', 'COUNTIF', 'AVERAGE', 'MAX', 'MIN', 'LEFT', 'RIGHT', 'MID'
    }
    return [m for m in matches if m.upper() not in excel_functions]


def classify_sheet(sheet_name, formula_count, total_cells):
    """Guess the role of a sheet based on its name and content."""
    name_lower = sheet_name.lower()
    if any(word in name_lower for word in ['input', 'user', 'interface', 'ui']):
        return 'Input'
    elif any(word in name_lower for word in ['calc', 'computation', 'working']):
        return 'Calculation'
    elif any(word in name_lower for word in ['table', 'lookup', 'ref', 'rate']):
        return 'Lookup Table'
    elif any(word in name_lower for word in ['output', 'result', 'summary', 'report']):
        return 'Output'
    elif formula_count > total_cells * 0.3:
        return 'Calculation'
    elif formula_count == 0:
        return 'Lookup Table / Data'
    else:
        return 'Mixed'


def extract_workbook(filepath):
    """Main extraction function - works on any Excel file."""
    wb = openpyxl.load_workbook(filepath, data_only=False)

    summary = {
        'file': filepath,
        'total_sheets': len(wb.sheetnames),
        'sheets': {}
    }

    # Track all cross-sheet dependencies
    all_dependencies = defaultdict(list)

    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]

        cells_with_values = []
        formula_cells = []
        cross_sheet_refs = []
        named_refs = []

        for row in ws.iter_rows():
            for cell in row:
                if cell.value is None:
                    continue

                cell_info = {
                    'cell': cell.coordinate,
                    'value': str(cell.value)
                }

                cells_with_values.append(cell.coordinate)

                if isinstance(cell.value, str) and cell.value.startswith('='):
                    formula = cell.value

                    # Cross sheet references
                    refs = extract_sheet_references(formula)
                    if refs:
                        cross_sheet_refs.append({
                            'cell': cell.coordinate,
                            'formula': formula,
                            'references': refs
                        })
                        for ref_sheet, ref_cell in refs:
                            all_dependencies[sheet_name].append({
                                'from_cell': cell.coordinate,
                                'depends_on_sheet': ref_sheet,
                                'depends_on_cell': ref_cell
                            })

                    # Named range references
                    named = extract_named_references(formula)
                    if named:
                        named_refs.append({
                            'cell': cell.coordinate,
                            'formula': formula,
                            'named_ranges_used': named
                        })

                    formula_cells.append({
                        'cell': cell.coordinate,
                        'formula': formula
                    })

        sheet_type = classify_sheet(
            sheet_name,
            len(formula_cells),
            len(cells_with_values)
        )

        summary['sheets'][sheet_name] = {
            'type': sheet_type,
            'dimensions': ws.dimensions,
            'total_populated_cells': len(cells_with_values),
            'formula_cells': len(formula_cells),
            'hardcoded_value_cells': len(cells_with_values) - len(formula_cells),
            'formulas': formula_cells,
            'cross_sheet_references': cross_sheet_refs,
            'named_range_references': named_refs
        }

    summary['cross_sheet_dependencies'] = dict(all_dependencies)

    return summary


def print_readable_summary(summary):
    """Print a human-readable summary of the workbook."""
    print(f"\n{'='*60}")
    print(f"EXCEL MODEL SUMMARY")
    print(f"File: {summary['file']}")
    print(f"Total Sheets: {summary['total_sheets']}")
    print(f"{'='*60}")

    for sheet_name, sheet in summary['sheets'].items():
        print(f"\n--- Sheet: {sheet_name} ({sheet['type']}) ---")
        print(f"  Dimensions:        {sheet['dimensions']}")
        print(f"  Populated cells:   {sheet['total_populated_cells']}")
        print(f"  Formula cells:     {sheet['formula_cells']}")
        print(f"  Hardcoded values:  {sheet['hardcoded_value_cells']}")

        if sheet['formulas']:
            print(f"\n  Formulas:")
            for f in sheet['formulas']:
                print(f"    {f['cell']}: {f['formula']}")

        if sheet['cross_sheet_references']:
            print(f"\n  Cross-sheet references:")
            for ref in sheet['cross_sheet_references']:
                for r in ref['references']:
                    print(f"    {ref['cell']} → {r[0]}!{r[1]}")

        if sheet['named_range_references']:
            print(f"\n  Named ranges used:")
            for nr in sheet['named_range_references']:
                print(f"    {nr['cell']} uses: {', '.join(nr['named_ranges_used'])}")

    if summary['cross_sheet_dependencies']:
        print(f"\n--- Cross-Sheet Dependency Map ---")
        for sheet, deps in summary['cross_sheet_dependencies'].items():
            print(f"\n  {sheet} depends on:")
            seen = set()
            for d in deps:
                key = f"{d['depends_on_sheet']}!{d['depends_on_cell']}"
                if key not in seen:
                    print(f"    {d['from_cell']} → {key}")
                    seen.add(key)


if __name__ == '__main__':
    filepath = sys.argv[1] if len(sys.argv) > 1 else '/Users/HamedShah/Downloads/Homeowners.xlsx'
    summary = extract_workbook(filepath)
    print_readable_summary(summary)

    # Also save as JSON for feeding to Claude API later
    with open('model_summary.json', 'w') as f:
        json.dump(summary, f, indent=2)
    print(f"\n\nFull summary saved to model_summary.json")

    import anthropic
import json

# Load the extracted model summary
with open('model_summary.json', 'r') as f:
    model_summary = json.load(f)

# Convert to a readable string for the prompt
model_context = json.dumps(model_summary, indent=2)

# Set up the Anthropic client
client = anthropic.Anthropic(api_key="")

print("Model loaded. Ask questions about your Excel model.")
print("Type 'quit' to exit\n")

while True:
    question = input("Your question: ")
    
    if question.lower() == 'quit':
        break

    response = client.messages.create(
        model="claude-opus-4-5",
        max_tokens=1000,
        messages=[
            {
                "role": "user",
                "content": f"""Here is a structured summary of an Excel model:

{model_context}

Question: {question}"""
            }
        ],
        system="You are an expert at analysing Excel models. Answer questions about the model structure, formulas, and dependencies clearly and concisely."
    )

    print(f"\nAnswer: {response.content[0].text}\n")