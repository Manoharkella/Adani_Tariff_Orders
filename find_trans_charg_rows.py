
import json
import re

file_path = r'C:\Users\hi\OneDrive\Desktop\Landed_Tariff_orders\ADANI\Extraction\Union_teritories\Panduchery\PED_TARIFF_ORDER_True-up-for-the-FY-2023-24-APR-for-FY-2024-25-and-ARR-and-Determination-of-Retail-Tariff-for-FY-2025-25-to-FY-2029-30.-D-O-O-24_09_2025.jsonl'

keywords = ["transmission", "stu"]

try:
    with open('trans_search_all.txt', 'w', encoding='utf-8') as out:
        with open(file_path, 'r', encoding='utf-8') as f:
            for line_num, line in enumerate(f, 1):
                data = json.loads(line)
                heading = data.get("table_heading", "")
                rows = data.get("rows", [])
                
                # Check rows
                for row in rows:
                    if any(k in str(row).lower() for k in keywords):
                         out.write(f"Line {line_num} Heading: {heading}\n")
                         out.write(f"Row: {row}\n\n")

except Exception as e:
    print(f"Error: {e}")
