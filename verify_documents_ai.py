import argparse
import base64
import difflib
import json
import os
import sys
import requests

import fitz  # PyMuPDF
from dotenv import load_dotenv
from groq import Groq
from openpyxl import Workbook
from openpyxl.styles import PatternFill

SYSTEM_PROMPT = """You are a universal document data extractor. You will receive a document image or text.
Your job is to extract ALL meaningful information regardless of document type.

Return ONLY a valid JSON object in this exact structure, no markdown, no explanation:
{
  "document_type": "detected type e.g. Invoice / Certificate / Marksheet / Contract",
  "fields": {
    "label": "value"
  },
  "table_rows": [
    {"column_name": "value"}
  ],
  "free_text": "any paragraphs or unstructured text not captured above"
}

Rules:
- fields: ALL labeled key-value pairs (names, dates, IDs, amounts, addresses, totals, etc.)
- table_rows: ALL rows from any table (line items, courses, transactions, marks, clauses)
  Use consistent column names across all rows.
- free_text: body text, terms & conditions, descriptions, paragraphs
- Do NOT skip anything. If unsure whether something is a field or free_text, put it in both.
- Normalize all values: trim whitespace, keep original capitalization."""

MODEL_NAME = "openai/gpt-oss-120b"

def setup_groq():
    load_dotenv()
    api_key = os.environ.get("GROQ_API_KEY")
    if not api_key:
        print("Error: GROQ_API_KEY environment variable not set.")
        sys.exit(1)
    return Groq(api_key=api_key)

def extract_page_content(page):
    text = page.get_text("text").strip()
    if len(text) > 50:
        return {"type": "text", "content": text}
    
    print(" No text layer found. Running OCR fallback...")
    pix = page.get_pixmap(dpi=150)
    img_data = pix.tobytes("png")
    base64_image = base64.b64encode(img_data).decode("utf-8")
    
    # Try free OCR.space API fallback since text models can't handle images directly
    try:
        response = requests.post(
            "https://api.ocr.space/parse/image",
            data={"apikey": "helloworld", "language": "eng", "base64Image": f"data:image/png;base64,{base64_image}"},
            timeout=30
        )
        res_json = response.json()
        if not res_json.get("IsErroredOnProcessing"):
            ocr_text = " ".join([r.get("ParsedText", "") for r in res_json.get("ParsedResults", [])])
            if len(ocr_text.strip()) > 10:
                print(" Successfully extracted text using OCR!")
                return {"type": "text", "content": ocr_text}
    except Exception as e:
        print(f" OCR fallback failed: {e}")
        
    return {"type": "image", "content": base64_image}

def get_groq_extraction(client, content):
    messages = [{"role": "system", "content": SYSTEM_PROMPT}]
    
    if content["type"] == "text":
        messages.append({"role": "user", "content": f"Here is the document text:\n{content['content']}"})
    else:
        messages.append({"role": "user", "content": "The document is an image/scanned PDF, but the current model (openai/gpt-oss-120b) only supports text. Please provide extractable text or use a vision model."})
        
    try:
        completion = client.chat.completions.create(
            model=MODEL_NAME,
            messages=messages,
            temperature=0.0,
            max_tokens=4096
        )
        response_text = completion.choices[0].message.content.strip()
        
        # Strip <think> tags if present
        think_end = response_text.find("</think>")
        if think_end != -1:
            response_text = response_text[think_end + 8:].strip()
            
        # Strip markdown formatting
        if response_text.startswith("```json"):
            response_text = response_text[7:]
        elif response_text.startswith("```"):
            response_text = response_text[3:]
        if response_text.endswith("```"):
            response_text = response_text[:-3]
            
        return json.loads(response_text.strip())
    except Exception as e:
        raw_msg = completion.choices[0].message.content if 'completion' in locals() else str(e)
        print(f"Failed to parse JSON. Raw response:\n{raw_msg}")
        return None

def normalize_value(val):
    if val is None:
        return ""
    return " ".join(str(val).split())

def normalize_for_ocr(val):
    val = normalize_value(val).upper()
    return val.replace('O', '0').replace('L', '1').replace('I', '1').replace('S', '5')

def compare_fields(fields1, fields2):
    results = []
    # Ensure they are dicts
    if not isinstance(fields1, dict): fields1 = {}
    if not isinstance(fields2, dict): fields2 = {}
    
    all_keys = set(fields1.keys()) | set(fields2.keys())
    
    for k in sorted(all_keys, key=lambda x: str(x).lower()):
        v1 = normalize_value(fields1.get(k, ""))
        v2 = normalize_value(fields2.get(k, ""))
        
        status = " MATCH"
        if k not in fields1:
            status = " MISMATCH (Missing in Doc 1)"
        elif k not in fields2:
            status = " MISMATCH (Missing in Doc 2)"
        elif v1.lower() != v2.lower():
            status = " MISMATCH"
            
        results.append({
            "field": k,
            "doc1": v1,
            "doc2": v2,
            "status": status,
            "is_match": "MATCH" in status
        })
    return results

def compare_tables(rows1, rows2):
    results = []
    if not isinstance(rows1, list): rows1 = []
    if not isinstance(rows2, list): rows2 = []
    
    max_len = max(len(rows1), len(rows2))
    
    for i in range(max_len):
        r1 = rows1[i] if i < len(rows1) else {}
        r2 = rows2[i] if i < len(rows2) else {}
        
        if not isinstance(r1, dict): r1 = {}
        if not isinstance(r2, dict): r2 = {}
        
        all_cols = set(r1.keys()) | set(r2.keys())
        for col in sorted(all_cols, key=lambda x: str(x).lower()):
            v1 = normalize_value(r1.get(col, ""))
            v2 = normalize_value(r2.get(col, ""))
            
            status = " MATCH"
            if not r1 and r2:
                status = " MISMATCH (Row missing in Doc 1)"
            elif r1 and not r2:
                status = " MISMATCH (Row missing in Doc 2)"
            elif v1.lower() != v2.lower():
                # Try OCR noise normalization
                if normalize_for_ocr(v1) == normalize_for_ocr(v2):
                    status = " MATCH (OCR normalized)"
                else:
                    status = " MISMATCH"
                    
            results.append({
                "row_idx": i + 1,
                "column": col,
                "doc1": v1,
                "doc2": v2,
                "status": status,
                "is_match": "MATCH" in status
            })
    return results

def compare_freetext(text1, text2):
    text1 = normalize_value(text1)
    text2 = normalize_value(text2)
    
    matcher = difflib.SequenceMatcher(None, text1, text2)
    ratio = matcher.ratio()
    is_match = ratio >= 0.95
    status = " MATCH" if is_match else " MISMATCH"
    
    diff_snippet = ""
    if not is_match:
        # Get a short diff snippet
        diff_gen = list(difflib.ndiff(text1.split(), text2.split()))
        diff_items = [d for d in diff_gen if d.startswith("- ") or d.startswith("+ ")]
        diff_snippet = " ".join(diff_items[:10])
        if len(diff_items) > 10:
            diff_snippet += "..."
            
    return {
        "similarity": ratio,
        "status": status,
        "is_match": is_match,
        "diff": diff_snippet
    }

def print_terminal_report(doc1_type, doc2_type, num_pages, page_results):
    print("=" * 70)
    print("Document Verifier — Universal Edition")
    print("=" * 70)
    
    detected_type = doc1_type
    if doc1_type != doc2_type:
        print(f"Warning: Document types disagree! Doc1: {doc1_type}, Doc2: {doc2_type}")
    
    print(f"Document Type : {detected_type} (detected)")
    print(f"Pages         : {num_pages} (both documents)")
    print("=" * 70)
    
    total_checks = 0
    total_matches = 0
    total_mismatches = 0
    
    for page_num, res in sorted(page_results.items()):
        print(f"\nPAGE {page_num}")
        print("-" * 70)
        
        if "error" in res:
            print(f"Error processing page: {res['error']}")
            continue
            
        print("FIELD-BY-FIELD COMPARISON")
        print(f"{'Field':<20} | {'Doc 1':<18} | {'Doc 2':<18} | {'Status'}")
        print("-" * 72)
        for f in res["fields"]:
            total_checks += 1
            if f["is_match"]: total_matches += 1
            else: total_mismatches += 1
            
            d1_trunc = (f['doc1'][:15] + '...') if len(f['doc1']) > 18 else f['doc1']
            d2_trunc = (f['doc2'][:15] + '...') if len(f['doc2']) > 18 else f['doc2']
            field_trunc = (str(f['field'])[:17] + '...') if len(str(f['field'])) > 20 else str(f['field'])
            print(f"{field_trunc:<20} | {d1_trunc:<18} | {d2_trunc:<18} | {f['status']}")
            
        print("\nTABLE ROW COMPARISON")
        print(f"{'Row':<3} | {'Column':<12} | {'Doc 1':<12} | {'Doc 2':<12} | {'Status'}")
        print("-" * 58)
        for r in res["tables"]:
            total_checks += 1
            if r["is_match"]: total_matches += 1
            else: total_mismatches += 1
            
            d1_trunc = (r['doc1'][:9] + '...') if len(r['doc1']) > 12 else r['doc1']
            d2_trunc = (r['doc2'][:9] + '...') if len(r['doc2']) > 12 else r['doc2']
            col_trunc = (str(r['column'])[:9] + '...') if len(str(r['column'])) > 12 else str(r['column'])
            print(f"{r['row_idx']:<3} | {col_trunc:<12} | {d1_trunc:<12} | {d2_trunc:<12} | {r['status']}")
            
        print("\nFREE TEXT")
        ft = res["free_text"]
        total_checks += 1
        if ft["is_match"]: total_matches += 1
        else: total_mismatches += 1
        print(f"Similarity: {ft['similarity']*100:.1f}% — {ft['status']}")
        if not ft["is_match"] and ft["diff"]:
            print(f"Diff snippet: {ft['diff']}")
            
    print("\n" + "=" * 70)
    print("OVERALL SUMMARY")
    print(f"Total items checked : {total_checks}")
    print(f"Matched            : {total_matches}")
    print(f"Mismatched         : {total_mismatches}")
    print("=" * 70)
    if total_mismatches > 0:
        print(f" Documents have {total_mismatches} discrepancies. Review the Excel report for details.")
    else:
        print(" Documents match perfectly.")
    print("=" * 70)
    
    return total_checks, total_matches, total_mismatches

def write_excel_report(doc1_type, doc2_type, num_pages, page_results, summary_stats, output_path="comparison_report.xlsx"):
    wb = Workbook()
    red_fill = PatternFill(start_color="FF9999", end_color="FF9999", fill_type="solid")
    green_fill = PatternFill(start_color="CCFFCC", end_color="CCFFCC", fill_type="solid")
    
    # Sheet 1: Summary
    ws1 = wb.active
    ws1.title = "Summary"
    ws1.append(["Document Verifier Report"])
    ws1.append([""])
    ws1.append(["Doc 1 Type", doc1_type])
    ws1.append(["Doc 2 Type", doc2_type])
    ws1.append(["Pages Checked", num_pages])
    ws1.append(["Total Items Checked", summary_stats[0]])
    ws1.append(["Matched", summary_stats[1]])
    ws1.append(["Mismatched", summary_stats[2]])
    
    # Sheet 2: Fields
    ws2 = wb.create_sheet("Fields")
    ws2.append(["Page", "Field", "Doc 1", "Doc 2", "Status"])
    for page_num, res in sorted(page_results.items()):
        if "error" in res: continue
        for f in res["fields"]:
            row = [page_num, f["field"], f["doc1"], f["doc2"], f["status"]]
            ws2.append(row)
            if f["is_match"]:
                ws2.cell(row=ws2.max_row, column=5).fill = green_fill
            else:
                for c in range(1, 6):
                    ws2.cell(row=ws2.max_row, column=c).fill = red_fill
            
    # Sheet 3: Table Rows
    ws3 = wb.create_sheet("Table Rows")
    ws3.append(["Page", "Row", "Column", "Doc 1", "Doc 2", "Status"])
    for page_num, res in sorted(page_results.items()):
        if "error" in res: continue
        for r in res["tables"]:
            row = [page_num, r["row_idx"], r["column"], r["doc1"], r["doc2"], r["status"]]
            ws3.append(row)
            if r["is_match"]:
                ws3.cell(row=ws3.max_row, column=6).fill = green_fill
            else:
                for c in range(1, 7):
                    ws3.cell(row=ws3.max_row, column=c).fill = red_fill
            
    # Sheet 4: Free Text Diff
    ws4 = wb.create_sheet("Free Text Diff")
    ws4.append(["Page", "Similarity", "Status", "Doc 1", "Doc 2", "Diff Snippet"])
    for page_num, res in sorted(page_results.items()):
        if "error" in res: continue
        ft = res["free_text"]
        row = [page_num, f"{ft['similarity']*100:.1f}%", ft["status"], 
               res["raw1"].get("free_text", ""), res["raw2"].get("free_text", ""), ft["diff"]]
        ws4.append(row)
        if ft["is_match"]:
            ws4.cell(row=ws4.max_row, column=3).fill = green_fill
        else:
            for c in range(1, 7):
                ws4.cell(row=ws4.max_row, column=c).fill = red_fill
        
    # Sheet 5: Raw JSON
    ws5 = wb.create_sheet("Raw JSON")
    ws5.append(["Page", "Doc 1 JSON", "Doc 2 JSON"])
    for page_num, res in sorted(page_results.items()):
        if "error" in res:
            ws5.append([page_num, res.get("raw1_err", ""), res.get("raw2_err", "")])
            continue
        ws5.append([page_num, json.dumps(res["raw1"], indent=2), json.dumps(res["raw2"], indent=2)])
        
    wb.save(output_path)
    print(f"\nExcel report saved to {output_path}")

def main():
    parser = argparse.ArgumentParser(description="Compare two PDF documents using Groq Vision API.")
    parser.add_argument("doc1", help="Path to first PDF document")
    parser.add_argument("doc2", help="Path to second PDF document")
    args = parser.parse_args()
    
    if not os.path.exists(args.doc1):
        print(f"Error: Could not find {args.doc1}")
        sys.exit(1)
    if not os.path.exists(args.doc2):
        print(f"Error: Could not find {args.doc2}")
        sys.exit(1)
        
    client = setup_groq()
    
    try:
        doc1 = fitz.open(args.doc1)
        doc2 = fitz.open(args.doc2)
    except Exception as e:
        print(f"Error opening PDF: {e}")
        sys.exit(1)
        
    pages1 = doc1.page_count
    pages2 = doc2.page_count
    max_pages = max(pages1, pages2)
    
    if pages1 != pages2:
        print(f"Warning: Document 1 has {pages1} pages, Document 2 has {pages2} pages.")
        
    page_results = {}
    doc1_type_votes = []
    doc2_type_votes = []
    
    for i in range(max_pages):
        page_num = i + 1
        print(f"Processing Page {page_num}...")
        
        res = {}
        
        if i < pages1:
            content1 = extract_page_content(doc1[i])
            json1 = get_groq_extraction(client, content1)
        else:
            json1 = {"document_type": "", "fields": {}, "table_rows": [], "free_text": ""}
            
        if i < pages2:
            content2 = extract_page_content(doc2[i])
            json2 = get_groq_extraction(client, content2)
        else:
            json2 = {"document_type": "", "fields": {}, "table_rows": [], "free_text": ""}
            
        if json1 is None or json2 is None:
            res["error"] = "Failed to extract JSON from one or both documents."
            res["raw1_err"] = str(json1)
            res["raw2_err"] = str(json2)
            page_results[page_num] = res
            continue
            
        # Ensure they are dicts
        if isinstance(json1, str):
            try: json1 = json.loads(json1)
            except: json1 = {"document_type": "", "fields": {}, "table_rows": [], "free_text": ""}
        if isinstance(json2, str):
            try: json2 = json.loads(json2)
            except: json2 = {"document_type": "", "fields": {}, "table_rows": [], "free_text": ""}
            
        doc1_type_votes.append(json1.get("document_type", ""))
        doc2_type_votes.append(json2.get("document_type", ""))
        
        res["raw1"] = json1
        res["raw2"] = json2
        
        res["fields"] = compare_fields(json1.get("fields", {}), json2.get("fields", {}))
        res["tables"] = compare_tables(json1.get("table_rows", []), json2.get("table_rows", []))
        res["free_text"] = compare_freetext(json1.get("free_text", ""), json2.get("free_text", ""))
        
        page_results[page_num] = res
        
    doc1_type = max(set([t for t in doc1_type_votes if t]), key=doc1_type_votes.count) if any(doc1_type_votes) else "Unknown"
    doc2_type = max(set([t for t in doc2_type_votes if t]), key=doc2_type_votes.count) if any(doc2_type_votes) else "Unknown"
    
    stats = print_terminal_report(doc1_type, doc2_type, max_pages, page_results)
    write_excel_report(doc1_type, doc2_type, max_pages, page_results, stats)

if __name__ == "__main__":
    main()
