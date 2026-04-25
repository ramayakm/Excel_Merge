import http.server
import socketserver
import json
import os
import io
import urllib.parse
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from email.parser import BytesParser

PORT = 8080
UPLOAD_DIR = "uploads"
OUTPUT_DIR = "outputs"

os.makedirs(UPLOAD_DIR, exist_ok=True)
os.makedirs(OUTPUT_DIR, exist_ok=True)

HTML_PAGE = open("index.html", encoding="utf-8").read()


class Handler(http.server.BaseHTTPRequestHandler):

    def do_GET(self):
        if self.path == "/" or self.path == "/index.html":
            self.send_response(200)
            self.send_header("Content-Type", "text/html")
            self.end_headers()
            self.wfile.write(HTML_PAGE.encode())

        elif self.path.startswith("/download/"):
            filename = urllib.parse.unquote(self.path[len("/download/"):])
            filepath = os.path.join(OUTPUT_DIR, filename)
            if os.path.exists(filepath):
                self.send_response(200)
                self.send_header("Content-Type", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
                self.send_header("Content-Disposition", f'attachment; filename="{filename}"')
                self.end_headers()
                with open(filepath, "rb") as f:
                    self.wfile.write(f.read())
            else:
                self.send_response(404)
                self.end_headers()
        else:
            self.send_response(404)
            self.end_headers()

    def do_POST(self):
        if self.path == "/merge":
            content_type = self.headers.get("Content-Type", "")
            if "multipart/form-data" not in content_type:
                self._json_response(400, {"error": "Expected multipart/form-data"})
                return

            try:
                files, fields = self.parse_multipart_formdata(content_type)
                
                merge_mode = fields.get("merge_mode", "append")
                output_name = fields.get("output_name", "merged_output") or "merged_output"
                if not output_name.endswith(".xlsx"):
                    output_name += ".xlsx"

                if not files:
                    self._json_response(400, {"error": "No files uploaded"})
                    return

                saved_paths = []
                for file_info in files:
                    filename = file_info['filename']
                    content = file_info['content']
                    
                    safe_name = os.path.basename(filename)
                    save_path = os.path.join(UPLOAD_DIR, safe_name)
                    with open(save_path, "wb") as out:
                        out.write(content)
                    saved_paths.append((safe_name, save_path))

                output_path = os.path.join(OUTPUT_DIR, output_name)

                if merge_mode == "sheets":
                    result = merge_as_sheets(saved_paths, output_path)
                else:
                    result = merge_append(saved_paths, output_path)

                self._json_response(200, {
                    "success": True,
                    "filename": output_name,
                    "rows": result["rows"],
                    "sheets": result.get("sheets", 1),
                    "files_merged": len(saved_paths)
                })

            except Exception as e:
                self._json_response(500, {"error": str(e)})
        else:
            self.send_response(404)
            self.end_headers()

    def parse_multipart_formdata(self, content_type):
        """Parse multipart form data without using the cgi module"""
        boundary = content_type.split("boundary=")[1].encode()
        content_length = int(self.headers.get('Content-Length', 0))
        body = self.rfile.read(content_length)
        
        files = []
        fields = {}
        parts = body.split(b'--' + boundary)
        
        for part in parts[1:-1]:  # Skip first (empty) and last (closing) parts
            if not part.strip():
                continue
            
            header_end = part.find(b'\r\n\r\n')
            if header_end == -1:
                header_end = part.find(b'\n\n')
                headers_section = part[:header_end]
                content = part[header_end+2:]
            else:
                headers_section = part[:header_end]
                content = part[header_end+4:]
            
            content = content.rstrip(b'\r\n')
            
            # Parse headers
            headers_text = headers_section.decode('utf-8', errors='ignore')
            name = None
            filename = None
            
            for line in headers_text.split('\n'):
                if 'Content-Disposition' in line:
                    if 'name="' in line:
                        name = line.split('name="')[1].split('"')[0]
                    if 'filename="' in line:
                        filename = line.split('filename="')[1].split('"')[0]
            
            if filename:
                files.append({'name': name, 'filename': filename, 'content': content})
            elif name:
                fields[name] = content.decode('utf-8', errors='ignore')
        
        return files, fields

    def _json_response(self, code, data):
        body = json.dumps(data).encode()
        self.send_response(code)
        self.send_header("Content-Type", "application/json")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def log_message(self, format, *args):
        pass


def style_header_row(ws, row_num, num_cols):
    header_fill = PatternFill("solid", start_color="1E3A5F")
    header_font = Font(bold=True, color="FFFFFF", name="Arial", size=11)
    header_align = Alignment(horizontal="center", vertical="center", wrap_text=True)
    thin = Side(style="thin", color="FFFFFF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    for col in range(1, num_cols + 1):
        cell = ws.cell(row=row_num, column=col)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = header_align
        cell.border = border


def style_data_rows(ws, start_row, end_row, num_cols):
    even_fill = PatternFill("solid", start_color="EBF2FA")
    odd_fill = PatternFill("solid", start_color="FFFFFF")
    data_font = Font(name="Arial", size=10)
    data_align = Alignment(vertical="center")
    thin = Side(style="thin", color="D0D7DE")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    for row in range(start_row, end_row + 1):
        fill = even_fill if row % 2 == 0 else odd_fill
        for col in range(1, num_cols + 1):
            cell = ws.cell(row=row, column=col)
            cell.fill = fill
            cell.font = data_font
            cell.alignment = data_align
            cell.border = border


def auto_fit_columns(ws):
    for col in ws.columns:
        max_len = 0
        col_letter = get_column_letter(col[0].column)
        for cell in col:
            try:
                max_len = max(max_len, len(str(cell.value or "")))
            except:
                pass
        ws.column_dimensions[col_letter].width = min(max(max_len + 4, 12), 50)


def get_excel_engine(filepath):
    """Determine the appropriate pandas engine based on file extension"""
    if filepath.lower().endswith('.csv'):
        return None  # CSV files don't need an engine
    elif filepath.lower().endswith(('.xlsx', '.xls')):
        return 'openpyxl' if filepath.lower().endswith('.xlsx') else 'xlrd'
    return 'openpyxl'  # Default to openpyxl


def merge_append(saved_paths, output_path):
    dfs = []
    for name, path in saved_paths:
        engine = get_excel_engine(path)
        try:
            if path.lower().endswith('.csv'):
                df = pd.read_csv(path)
                if not df.empty:
                    df.insert(0, "_source_file", name)
                    df.insert(1, "_source_sheet", "data")
                    dfs.append(df)
            else:
                xls = pd.ExcelFile(path, engine=engine)
                for sheet in xls.sheet_names:
                    df = pd.read_excel(path, sheet_name=sheet, engine=engine)
                    if not df.empty:
                        df.insert(0, "_source_file", name)
                        df.insert(1, "_source_sheet", sheet)
                        dfs.append(df)
        except Exception as e:
            raise Exception(f"Error reading {name}: {str(e)}")

    if not dfs:
        raise Exception("No data found in uploaded files")
    
    merged = pd.concat(dfs, ignore_index=True)
    merged.to_excel(output_path, index=False, sheet_name="Merged Data", engine='openpyxl')

    wb = load_workbook(output_path)
    ws = wb.active
    num_cols = ws.max_column
    num_rows = ws.max_row
    style_header_row(ws, 1, num_cols)
    style_data_rows(ws, 2, num_rows, num_cols)
    auto_fit_columns(ws)
    ws.freeze_panes = "A2"
    wb.save(output_path)

    return {"rows": len(merged), "sheets": 1}


def merge_as_sheets(saved_paths, output_path):
    from openpyxl import Workbook
    wb = Workbook()
    wb.remove(wb.active)
    total_rows = 0

    for name, path in saved_paths:
        engine = get_excel_engine(path)
        try:
            if path.lower().endswith('.csv'):
                df = pd.read_csv(path)
                if not df.empty:
                    base = os.path.splitext(name)[0]
                    sheet_name = base[:31]
                    ws = wb.create_sheet(title=sheet_name)
                    for col_idx, col_name in enumerate(df.columns, 1):
                        ws.cell(row=1, column=col_idx, value=col_name)
                    for row_idx, row in enumerate(df.itertuples(index=False), 2):
                        for col_idx, val in enumerate(row, 1):
                            ws.cell(row=row_idx, column=col_idx, value=val)
                    num_cols = ws.max_column
                    style_header_row(ws, 1, num_cols)
                    style_data_rows(ws, 2, ws.max_row, num_cols)
                    auto_fit_columns(ws)
                    ws.freeze_panes = "A2"
                    total_rows += len(df)
            else:
                xls = pd.ExcelFile(path, engine=engine)
                for sheet in xls.sheet_names:
                    df = pd.read_excel(path, sheet_name=sheet, engine=engine)
                    if df.empty:
                        continue
                    base = os.path.splitext(name)[0]
                    sheet_name = f"{base}_{sheet}"[:31]
                    ws = wb.create_sheet(title=sheet_name)
                    for col_idx, col_name in enumerate(df.columns, 1):
                        ws.cell(row=1, column=col_idx, value=col_name)
                    for row_idx, row in enumerate(df.itertuples(index=False), 2):
                        for col_idx, val in enumerate(row, 1):
                            ws.cell(row=row_idx, column=col_idx, value=val)
                    num_cols = ws.max_column
                    style_header_row(ws, 1, num_cols)
                    style_data_rows(ws, 2, ws.max_row, num_cols)
                    auto_fit_columns(ws)
                    ws.freeze_panes = "A2"
                    total_rows += len(df)
        except Exception as e:
            raise Exception(f"Error reading {name}: {str(e)}")

    wb.save(output_path)
    return {"rows": total_rows, "sheets": len(wb.sheetnames)}


print(f"🚀 Excel Merger running at http://localhost:{PORT}")
with socketserver.TCPServer(("", PORT), Handler) as httpd:
    httpd.serve_forever()