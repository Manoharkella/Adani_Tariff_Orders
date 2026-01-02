
import json

file_path = r'C:\Users\hi\OneDrive\Desktop\Landed_Tariff_orders\ADANI\Extraction\Union_teritories\Panduchery\PED_TARIFF_ORDER_True-up-for-the-FY-2023-24-APR-for-FY-2024-25-and-ARR-and-Determination-of-Retail-Tariff-for-FY-2025-25-to-FY-2029-30.-D-O-O-24_09_2025.jsonl'

keyword = "open access"

try:
    with open('oa_search.txt', 'w', encoding='utf-8') as out:
        with open(file_path, 'r', encoding='utf-8') as f:
            for line_num, line in enumerate(f, 1):
                if keyword in line.lower():
                     data = json.loads(line)
                     heading = data.get("table_heading", "")
                     rows = data.get("rows", [])
                     out.write(f"Line {line_num} Heading: {heading}\n")
                     #out.write(f"Rows: {rows}\n\n") 
                     # Print rows if they look like a charges table
                     if "charge" in heading.lower() or "surcharge" in heading.lower():
                         out.write(f"Rows: {rows}\n\n")
except Exception as e:
    print(f"Error: {e}")
