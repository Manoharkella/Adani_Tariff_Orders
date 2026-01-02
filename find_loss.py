
import json

file_path = r'C:\Users\hi\OneDrive\Desktop\Landed_Tariff_orders\ADANI\Extraction\Union_teritories\Panduchery\PED_TARIFF_ORDER_True-up-for-the-FY-2023-24-APR-for-FY-2024-25-and-ARR-and-Determination-of-Retail-Tariff-for-FY-2025-25-to-FY-2029-30.-D-O-O-24_09_2025.jsonl'

keyword = "Intra-State distribution loss"

try:
    with open(file_path, 'r', encoding='utf-8') as f:
        for line_num, line in enumerate(f, 1):
            if keyword.lower() in line.lower():
                with open('found_rows.txt', 'a', encoding='utf-8') as out:
                    out.write(f"Line {line_num}: {line}\n")
                print(f"Found match at line {line_num}")
except Exception as e:
    print(f"Error: {e}")
