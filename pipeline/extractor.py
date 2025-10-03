import os
import json
import re
import subprocess
import pythoncom
import win32com.client as win32
from pdf2image import convert_from_path
from img2table.document import Image
from img2table.ocr import PaddleOCR as Img2TablePaddleOCR
from img2table.ocr import TesseractOCR
import pandas as pd
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from PIL import Image as PILImage, ImageEnhance
from datetime import datetime, date

# ================= CONFIG =================
POPPLER_PATH = r"C:\poppler\poppler-25.07.0\Library\bin"
TESSERACT_EXE = r"C:\Users\SurajPatra\AppData\Local\Programs\Tesseract-OCR\tesseract.exe"

def setup_tesseract():
    """Check if Tesseract is available"""
    if not os.path.isfile(TESSERACT_EXE):
        return False
    tess_dir = os.path.dirname(TESSERACT_EXE)
    if tess_dir not in os.environ["PATH"]:
        os.environ["PATH"] += os.pathsep + tess_dir
    try:
        subprocess.run([TESSERACT_EXE, "--version"], check=True, 
                      stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
        return True
    except:
        return False

TESSERACT_AVAILABLE = setup_tesseract()

def normalize_value(val):
    """Normalize values for comparison"""
    if val is None or val == "":
        return ""
    s = str(val).strip()
    s = re.sub(r'[\$\s,()%]', '', s)
    return s.lower() if any(c.isalpha() for c in s) else s

def excel_to_pdf_with_fallback(excel_file, pdf_folder):
    """
    Try Excel COM first, fallback to error if it fails
    Returns (pdf_files, used_com) tuple
    """
    try:
        # Try Excel COM method first
        pythoncom.CoInitialize()
        try:
            excel = win32.Dispatch("Excel.Application")
            excel.Visible = False
            excel.DisplayAlerts = False
            
            abs_file_path = os.path.abspath(excel_file)
            if not os.path.exists(abs_file_path):
                raise FileNotFoundError(f"File not found: {abs_file_path}")
            
            wb = excel.Workbooks.Open(abs_file_path)
            if wb is None:
                raise RuntimeError("Excel returned None")
            
            pdf_files = []
            try:
                for sheet in wb.Sheets:
                    safe_name = "".join(c for c in sheet.Name if c.isalnum() or c in "_- ")
                    pdf_path = os.path.join(pdf_folder, f"{safe_name}.pdf")
                    sheet.PageSetup.Zoom = False
                    sheet.PageSetup.FitToPagesTall = 1
                    sheet.PageSetup.FitToPagesWide = 1
                    sheet.ExportAsFixedFormat(0, pdf_path)
                    pdf_files.append(pdf_path)
            finally:
                if wb is not None:
                    try:
                        wb.Close(SaveChanges=False)
                    except:
                        pass
                excel.Quit()
            
            return pdf_files, True  # Success with COM
            
        except Exception as e:
            raise RuntimeError(f"COM method failed: {e}")
        finally:
            pythoncom.CoUninitialize()
            
    except Exception as com_error:
        print(f"Excel COM method failed: {com_error}")
        # Return empty list and indicate COM failed
        return [], False

def pdf_to_images(pdf_files, image_folder, poppler_path):
    """Convert PDF to enhanced images"""
    image_files = []
    for pdf in pdf_files:
        pages = convert_from_path(pdf, poppler_path=poppler_path, dpi=400)
        sheet_name = os.path.splitext(os.path.basename(pdf))[0]
        raw_img_path = os.path.join(image_folder, f"{sheet_name}_raw.png")
        pages[0].save(raw_img_path, "PNG")
        
        img = PILImage.open(raw_img_path)
        enhancer = ImageEnhance.Contrast(img)
        img = enhancer.enhance(1.5)
        if img.mode != 'L':
            img = img.convert('L')
        enhanced_path = os.path.join(image_folder, f"{sheet_name}.png")
        img.save(enhanced_path, "PNG")
        image_files.append(enhanced_path)
    return image_files

def extract_tables_via_ocr(image_files):
    """Extract tables using OCR"""
    ocr = None
    try:
        ocr = Img2TablePaddleOCR(lang='en', kw={'use_angle_cls': True})
    except:
        if TESSERACT_AVAILABLE:
            try:
                ocr = TesseractOCR(lang='eng')
            except:
                pass
    
    if ocr is None:
        return [(img, []) for img in image_files]
    
    ocr_results = []
    for img_path in image_files:
        try:
            doc = Image(src=img_path, detect_rotation=True)
            tables = doc.extract_tables(
                ocr=ocr,
                implicit_rows=True,
                implicit_columns=True,
                borderless_tables=True,
                min_confidence=15,
            )
            filtered = [
                t for t in tables
                if t.df.shape[0] >= 1 and t.df.shape[1] >= 2 and
                (t.df != "").sum().sum() >= 0.2 * t.df.size
            ]
            ocr_results.append((img_path, filtered))
        except:
            ocr_results.append((img_path, []))
    return ocr_results

def extract_tables_via_excel(excel_file):
    """Extract tables using native Excel parsing"""
    wb = load_workbook(excel_file, data_only=True)
    all_tables = {}

    for sheet_name in wb.sheetnames:
        sheet = wb[sheet_name]
        if sheet.max_row < 1 or sheet.max_column < 2:
            all_tables[sheet_name] = []
            continue

        # Handle merged cells
        merged_map = {}
        for mr in sheet.merged_cells.ranges:
            tl = (mr.min_row, mr.min_col)
            for r in range(mr.min_row, mr.max_row + 1):
                for c in range(mr.min_col, mr.max_col + 1):
                    merged_map[(r, c)] = tl

        def get_val(r, c):
            key = merged_map.get((r, c), (r, c))
            v = sheet.cell(row=key[0], column=key[1]).value
            return "" if v is None else v

        # Build grid
        grid = {}
        for r in range(1, sheet.max_row + 1):
            for c in range(1, sheet.max_column + 1):
                grid[(r, c)] = normalize_value(get_val(r, c))

        tables = []
        visited = set()

        for r in range(1, sheet.max_row + 1):
            for c in range(1, sheet.max_column + 1):
                if (r, c) in visited or grid[(r, c)] == "":
                    continue

                # Expand right
                c2 = c
                while c2 <= sheet.max_column and grid[(r, c2)] != "":
                    c2 += 1
                c2 = max(c, c2 - 1)

                # Expand down
                r2 = r
                empty_streak = 0
                while r2 <= sheet.max_row and empty_streak <= 2:
                    row_has_data = any(grid[(r2, col)] != "" for col in range(c, c2 + 1))
                    if row_has_data:
                        empty_streak = 0
                        r2 += 1
                    else:
                        empty_streak += 1
                        r2 += 1
                r2 = max(r, r2 - empty_streak - 1)

                if (r2 - r + 1) >= 1 and (c2 - c + 1) >= 2:
                    data = []
                    for i in range(r, r2 + 1):
                        row = [get_val(i, j) for j in range(c, c2 + 1)]
                        data.append(row)
                    df = pd.DataFrame(data).fillna("")
                    tables.append({
                        "df": df,
                        "range": f"{get_column_letter(c)}{r}:{get_column_letter(c2)}{r2}",
                        "top_left": (r, c)
                    })
                    for i in range(r, r2 + 1):
                        for j in range(c, c2 + 1):
                            visited.add((i, j))

        tables.sort(key=lambda x: x["top_left"])
        all_tables[sheet_name] = tables

    wb.close()
    return all_tables

def fuse_results_intelligently(ocr_results, excel_tables):
    """Fuse OCR and Excel results intelligently"""
    fused = []
    table_id = 1

    for img_path, ocr_tables in ocr_results:
        sheet_name = os.path.splitext(os.path.basename(img_path))[0]
        excel_list = excel_tables.get(sheet_name, [])

        if not excel_list:
            for ocr_t in ocr_tables:
                b = ocr_t.bbox
                fused.append({
                    "id": table_id,
                    "sheet_name": sheet_name,
                    "dataframe": ocr_t.df,
                    "excel_range": None,
                    "bbox": {"x1": int(b.x1), "y1": int(b.y1), "x2": int(b.x2), "y2": int(b.y2)},
                    "source": "ocr_only"
                })
                table_id += 1
            continue

        if not ocr_tables:
            for excel_t in excel_list:
                fused.append({
                    "id": table_id,
                    "sheet_name": sheet_name,
                    "dataframe": excel_t["df"],
                    "excel_range": excel_t["range"],
                    "bbox": None,
                    "source": "excel_only"
                })
                table_id += 1
            continue

        used_excel = [False] * len(excel_list)
        for ocr_t in ocr_tables:
            best_match_idx = -1
            best_score = -1

            for i, excel_t in enumerate(excel_list):
                if used_excel[i]:
                    continue
                if abs(ocr_t.df.shape[0] - len(excel_t["df"])) > 3 or abs(ocr_t.df.shape[1] - len(excel_t["df"].columns)) > 3:
                    continue
                
                score = 0
                max_rows = min(len(ocr_t.df), len(excel_t["df"]))
                max_cols = min(len(ocr_t.df.columns), len(excel_t["df"].columns))
                for x in range(max_rows):
                    for y in range(max_cols):
                        ocr_val = normalize_value(ocr_t.df.iloc[x, y])
                        excel_val = normalize_value(excel_t["df"].iloc[x, y])
                        if ocr_val == excel_val:
                            score += 1
                total = max_rows * max_cols
                if total > 0:
                    similarity = score / total
                    if similarity > best_score:
                        best_score = similarity
                        best_match_idx = i

            if best_match_idx >= 0 and best_score >= 0.4:
                used_excel[best_match_idx] = True
                excel_t = excel_list[best_match_idx]
                b = ocr_t.bbox
                
                final_df = ocr_t.df.copy()
                if len(excel_t["df"]) > 0 and len(ocr_t.df) > 0:
                    ocr_first_row_empty = (ocr_t.df.iloc[0] == "").sum() / len(ocr_t.df.columns) > 0.5
                    if ocr_first_row_empty and len(excel_t["df"]) >= len(ocr_t.df):
                        final_df.iloc[0] = excel_t["df"].iloc[0].values[:len(ocr_t.df.columns)]
                
                fused.append({
                    "id": table_id,
                    "sheet_name": sheet_name,
                    "dataframe": final_df,
                    "excel_range": excel_t["range"],
                    "bbox": {"x1": int(b.x1), "y1": int(b.y1), "x2": int(b.x2), "y2": int(b.y2)},
                    "source": "hybrid_header_fixed"
                })
            else:
                b = ocr_t.bbox
                fused.append({
                    "id": table_id,
                    "sheet_name": sheet_name,
                    "dataframe": ocr_t.df,
                    "excel_range": None,
                    "bbox": {"x1": int(b.x1), "y1": int(b.y1), "x2": int(b.x2), "y2": int(b.y2)},
                    "source": "ocr_unmatched"
                })
            table_id += 1

        for i, excel_t in enumerate(excel_list):
            if not used_excel[i]:
                fused.append({
                    "id": table_id,
                    "sheet_name": sheet_name,
                    "dataframe": excel_t["df"],
                    "excel_range": excel_t["range"],
                    "bbox": None,
                    "source": "excel_unmatched"
                })
                table_id += 1

    return fused

def convert_datetime_to_string(obj):
    """Recursively convert datetime objects to strings for JSON serialization"""
    if isinstance(obj, dict):
        return {key: convert_datetime_to_string(value) for key, value in obj.items()}
    elif isinstance(obj, list):
        return [convert_datetime_to_string(item) for item in obj]
    elif isinstance(obj, (datetime, date)):
        return obj.isoformat()
    else:
        return obj

def process_excel_file(excel_path, base_output_dir):
    """Main processing function with COM fallback"""
    # Create session directory
    filename = os.path.splitext(os.path.basename(excel_path))[0]
    session_dir = os.path.join(base_output_dir, filename)
    os.makedirs(session_dir, exist_ok=True)
    
    # Create subdirectories
    dirs = ["pdfs", "images", "tables_json"]
    for d in dirs:
        os.makedirs(os.path.join(session_dir, d), exist_ok=True)
    
    try:
        # Step 1: Try Excel COM method first
        pdf_files, com_success = excel_to_pdf_with_fallback(
            excel_path, 
            os.path.join(session_dir, "pdfs")
        )
        
        if com_success:
            # Step 2: Convert PDF to Images (COM worked)
            image_files = pdf_to_images(pdf_files, os.path.join(session_dir, "images"), POPPLER_PATH)
            # Step 3: Extract via OCR
            ocr_results = extract_tables_via_ocr(image_files)
            print("✅ Excel COM method succeeded - using hybrid extraction")
        else:
            # COM failed - skip OCR entirely, use only native Excel parsing
            ocr_results = []
            image_files = []
            print("⚠️ Excel COM method failed - using native Excel parsing only")
        
        # Step 4: Always extract via Excel (native parsing)
        excel_tables = extract_tables_via_excel(excel_path)
        
        # Step 5: Fuse results (OCR + Excel, or Excel only if COM failed)
        fused = fuse_results_intelligently(ocr_results, excel_tables)
        
        # Step 6: Save outputs
        tables_json_dir = os.path.join(session_dir, "tables_json")
        all_tables_metadata = []
        
        for item in fused:
            # Convert DataFrame to dict and handle datetime objects
            df_dict = item["dataframe"].to_dict(orient="records")
            df_dict_serializable = convert_datetime_to_string(df_dict)
            
            # Save table as JSON
            table_json_path = os.path.join(tables_json_dir, f"table_{item['id']}.json")
            table_data = {
                "metadata": {
                    "table_id": item["id"],
                    "sheet_name": item["sheet_name"],
                    "excel_range": item["excel_range"],
                    "bbox": item["bbox"],
                    "source": item["source"]
                },
                "data": df_dict_serializable
            }
            with open(table_json_path, 'w') as f:
                json.dump(table_data, f, indent=2)
            
            all_tables_metadata.append({
                "table_id": item["id"],
                "json_path": table_json_path,
                "excel_range": item["excel_range"],
                "sheet_name": item["sheet_name"]
            })
        
        # Save full metadata
        full_metadata = {
            "file_name": os.path.basename(excel_path),
            "sheets": list(set(t["sheet_name"] for t in fused)),
            "tables": all_tables_metadata
        }
        metadata_path = os.path.join(session_dir, "full_metadata.json")
        with open(metadata_path, 'w') as f:
            json.dump(full_metadata, f, indent=2)
        
        return session_dir, metadata_path
        
    except Exception as e:
        # Clean up on error
        if os.path.exists(session_dir):
            import shutil
            shutil.rmtree(session_dir)
        raise e