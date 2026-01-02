import pdfplumber
import json
import os
import shutil
from collections import defaultdict


def ensure_unique_headers(headers):
    """
    Ensure headers are unique by appending a counter to duplicates.
    Example: ['Name', 'Value', 'Value'] -> ['Name', 'Value', 'Value_1']
    """
    counts = defaultdict(int)
    unique_headers = []

    for h in headers:
        h_str = str(h).strip().replace("\n", " ") if h is not None else "Column"
        if not h_str:
            h_str = "Column"

        if counts[h_str] > 0:
            unique_headers.append(f"{h_str}_{counts[h_str]}")
        else:
            unique_headers.append(h_str)

        counts[h_str] += 1

    return unique_headers


def scrape_pdf_tables_to_jsonl():
    base_dir = os.path.dirname(os.path.abspath(__file__))

    input_root = os.path.join(base_dir, "Downloaded_pdf")
    output_root = os.path.join(base_dir, "Extraction")

    if not os.path.exists(input_root):
        print(f"Error: Folder not found -> {input_root}")
        return

    # Clear previous extraction results
    if os.path.exists(output_root):
        print(f"Clearing previous extraction results in: {output_root}")
        try:
            shutil.rmtree(output_root)
        except PermissionError:
            print(f"Warning: Could not fully clear {output_root}. Some files might be in use.")
        except Exception as e:
            print(f"Warning: Error clearing folder: {e}")
    
    os.makedirs(output_root, exist_ok=True)

    # Walk through all subfolders inside Downloaded_pdf
    for root, _, files in os.walk(input_root):
        pdf_files = [f for f in files if f.lower().endswith(".pdf")]
        if not pdf_files:
            continue

        # Maintain same folder structure in Extraction
        rel_path = os.path.relpath(root, input_root)
        output_dir = os.path.join(output_root, rel_path)
        os.makedirs(output_dir, exist_ok=True)

        for pdf_file in pdf_files:
            pdf_path = os.path.join(root, pdf_file)
            jsonl_name = os.path.splitext(pdf_file)[0] + ".jsonl"
            output_path = os.path.join(output_dir, jsonl_name)

            print(f"\nProcessing PDF : {pdf_path}")
            print(f"Saving JSONL  : {output_path}")

            try:
                with pdfplumber.open(pdf_path) as pdf, open(output_path, "w", encoding="utf-8") as f_out:

                    for page_num, page in enumerate(pdf.pages, start=1):
                        tables = page.find_tables()
                        if not tables:
                            continue

                        # Sort tables top-to-bottom
                        tables.sort(key=lambda t: t.bbox[1])
                        prev_table_bottom = 0

                        for table_index, table in enumerate(tables, start=1):
                            data = table.extract()
                            if not data or len(data) < 1:
                                continue

                            # -------- Extract table heading (bold text above table) --------
                            x0, top, x1, bottom = table.bbox
                            search_top = max(0, top - 60)
                            if prev_table_bottom > 0:
                                search_top = max(search_top, prev_table_bottom)

                            table_heading = ""
                            try:
                                if top > search_top:
                                    header_crop = page.crop((0, search_top, page.width, top))
                                    words = header_crop.extract_words(
                                        keep_blank_chars=False,
                                        extra_attrs=["fontname"]
                                    )

                                    bold_words = [
                                        w for w in words
                                        if w.get("fontname") and
                                        any(k in w["fontname"].lower() for k in ["bold", "bd", "black"])
                                    ]

                                    if bold_words:
                                        bold_words.sort(key=lambda w: (w["top"], w["x0"]))
                                        table_heading = " ".join(w["text"] for w in bold_words).strip()
                            except:
                                pass

                            prev_table_bottom = bottom

                            # -------- Process table data --------
                            headers = ensure_unique_headers(data[0])
                            rows_raw = data[1:]

                            rows = []
                            for row in rows_raw:
                                row_obj = {}
                                for i, header in enumerate(headers):
                                    val = row[i] if i < len(row) else None
                                    row_obj[header] = val.strip() if isinstance(val, str) else val
                                rows.append(row_obj)

                            record = {
                                "document_name": pdf_file,
                                "page_number": page_num,
                                "table_index": table_index,
                                "table_heading": table_heading,
                                "headers": headers,
                                "rows": rows
                            }

                            f_out.write(json.dumps(record, ensure_ascii=False) + "\n")

                print("✔ Completed")

            except Exception as e:
                print(f"✖ Failed to process {pdf_file}: {e}")


if __name__ == "__main__":
    scrape_pdf_tables_to_jsonl()
