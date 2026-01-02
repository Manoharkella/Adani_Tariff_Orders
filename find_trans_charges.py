
import json

file_path = r'C:\Users\hi\OneDrive\Desktop\Landed_Tariff_orders\ADANI\Extraction\Union_teritories\Panduchery\PED_TARIFF_ORDER_True-up-for-the-FY-2023-24-APR-for-FY-2024-25-and-ARR-and-Determination-of-Retail-Tariff-for-FY-2025-25-to-FY-2029-30.-D-O-O-24_09_2025.jsonl'

keywords = [
    "Intra-State Transmission System Charges",
    "STU Charges",
    "STU Transmission Charges",
    "Transmission Charges"
]

found = False
try:
    with open(file_path, 'r', encoding='utf-8') as f:
        for line_num, line in enumerate(f, 1):
            data = json.loads(line)
            heading = data.get("table_heading", "")
            
            # Check if any keyword matches the heading
            if any(k.lower() in heading.lower() for k in keywords):
                print(f"Line {line_num}: {heading}")
                print(f"Rows: {data.get('rows')}")
                found = True

    if not found:
        print("No exact heading matches found for given keywords.")

except Exception as e:
    print(f"Error: {e}")
