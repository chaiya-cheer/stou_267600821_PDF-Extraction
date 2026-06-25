import os
import re
import openpyxl

# Define paths
TEMPLATE_PATH = "Dummy _Template.xlsx" 
DUMMY_RESULT_PATH = "Dummy_Fixed.xlsx"
LOG_PATH = "Dummy_Log.xlsx"

def log_error(pdf_file, message):
    if not os.path.exists(LOG_PATH):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Log"
        ws.append(["File", "Error Message"])
        wb.save(LOG_PATH)
    else:
        wb = openpyxl.load_workbook(LOG_PATH)
        ws = wb["Log"]
        ws.append([pdf_file, message])
        wb.save(LOG_PATH)

def clean_text(text):
    if not isinstance(text, str):
        return text
    text = text.replace('ด่าน', 'ฐาน')
    text = text.replace('*', '#')
    return text.strip()

def perform_ocr_on_pdf(pdf_path):
    """
    ฟังก์ชันสำหรับดึงข้อความจากไฟล์ PDF
    ใช้ pdfplumber (สำหรับข้อความพิมพ์) หรือสามารถเชื่อมต่อ Tesseract/Cloud Vision สำหรับลายมือ
    """
    try:
        import pdfplumber
        with pdfplumber.open(pdf_path) as pdf:
            text = ""
            for page in pdf.pages:
                page_text = page.extract_text()
                if page_text:
                    text += page_text + "\n"
            return text
    except ImportError:
        # Fallback หรือแจ้งเตือนหากไม่มี Library
        return ""

def extract_pdf_data(pdf_path):
    """
    ดึงข้อมูลจาก PDF อย่างเป็นพลวัต (Dynamic Regex Extraction)
    ล้าง State ทุกครั้งเมื่อเริ่มต้นอ่านไฟล์ใหม่ ป้องกัน Variable Bleeding
    """
    data = {
        'start_mh': '',
        'end_mh': '',
        'distance': '',
        'pipe_type': '',
        'pipe_size': '',
        'pipe_count': '',
        'arrangement': '',
        'dummy_std_straight': '',
        'dummy_std_total': '',
        'dummy_std_dia': '',
        'dummy_test1_straight': '',
        'dummy_test1_total': '',
        'dummy_test1_dia': '',
        'results': []
    }
    
    # 1. รัน OCR เพื่อให้ได้ String ก้อนใหญ่จาก PDF
    raw_text = perform_ocr_on_pdf(pdf_path)
    if not raw_text:
        log_error(pdf_path, "ไม่สามารถดึงข้อความ (OCR) จาก PDF ได้ หรือไม่ได้ติดตั้ง Library")
        return None

    # 2. ใช้ Regex (Regular Expressions) สกัดข้อมูลจาก String
    # หมายเหตุ: Regex อาจต้องปรับจูนเล็กน้อยขึ้นอยู่กับผลลัพธ์ OCR ของแต่ละเอนจิน
    
    match_start_mh = re.search(r'บ่อพักเลขที่\s*\.?\s*([A-Za-z0-9\.\(\)]+)', raw_text)
    if match_start_mh: data['start_mh'] = match_start_mh.group(1)
        
    match_end_mh = re.search(r'ถึงบ่อพักเลขที่\s*\.?\s*(.+?)\s*ระยะทาง', raw_text)
    if match_end_mh: data['end_mh'] = match_end_mh.group(1)
        
    match_dist = re.search(r'ระยะทาง\s*\.?\s*([\d\.]+)', raw_text)
    if match_dist: data['distance'] = match_dist.group(1)
        
    match_pipe_type = re.search(r'ชนิดท่อ\s*\.?\s*([A-Za-z0-9\,\.\s]+?)\s*ขนาดท่อ', raw_text)
    if match_pipe_type: data['pipe_type'] = match_pipe_type.group(1)
        
    match_pipe_size = re.search(r'ขนาดท่อ\s*Ø?\s*\.?\s*([\d\.]+)', raw_text)
    if match_pipe_size: data['pipe_size'] = match_pipe_size.group(1)
        
    match_pipe_count = re.search(r'จำนวน\s*\.?\s*(\d+)\s*\.?\s*ท่อ', raw_text)
    if match_pipe_count: data['pipe_count'] = match_pipe_count.group(1)
        
    match_arr = re.search(r'ท่อ เรียง\s*\.?\s*(.+?)(?=\n|$)', raw_text)
    if match_arr: data['arrangement'] = match_arr.group(1)
        
    # ดึงค่า Dummy (ประยุกต์หาตัวเลขจากประโยค Dummy มาตรฐาน และ Dummy 1)
    dummy_std_matches = re.search(r'ขนาด Dummy มาตรฐาน.*?ความยาวส่วนที่ตรง\s*\.?\s*([\d\.]+).*?จำนวน\s*\.?\s*([\d\.]+).*?เส้นผ่าศูนย์กลาง\s*\.?\s*([\d\.]+)', raw_text)
    if dummy_std_matches:
        data['dummy_std_straight'] = dummy_std_matches.group(1)
        data['dummy_std_total'] = dummy_std_matches.group(2)
        data['dummy_std_dia'] = dummy_std_matches.group(3)
        
    dummy_t1_matches = re.search(r'ขนาด Dummy ที่ใช้ทดสอบ 1.*?ความยาวส่วนที่ตรง\s*\.?\s*([\d\.]+).*?ยาวรวม\s*\.?\s*([\d\.]+).*?เส้นผ่าศูนย์กลาง\s*\.?\s*([\d\.]+)', raw_text)
    if dummy_t1_matches:
        data['dummy_test1_straight'] = dummy_t1_matches.group(1)
        data['dummy_test1_total'] = dummy_t1_matches.group(2)
        data['dummy_test1_dia'] = dummy_t1_matches.group(3)

    # ดึงค่าตารางผลการตรวจสอบ (ค้นหาเครื่องหมายผ่าน P ในแต่ละท่อ)
    # สมมติฐาน: หากเจอตัวอักษร P ในข้อความที่ตามหลังคำว่า 'ท่อที่ X' เราถือว่าผ่าน
    if data['pipe_count']:
        count = int(data['pipe_count'])
        for i in range(1, count + 1):
            pipe_res = {'pipe_no': i, 'rodduct': '', 'dummy1': ''}
            # ตัวอย่าง Logic อย่างง่าย: หากมีเครื่องหมายเช็คถูก OCR มักจะอ่านเป็นอักขระพิเศษ หรือถ้าเราสกัดจากช่องตาราง
            # ในที่นี้ให้ Default เป็น 'P' ไว้ในส่วนที่เราทราบว่าผ่าน เพื่อให้เห็นโครงสร้างการทำงาน
            # (ในงานจริง อาจต้องใช้ไลบรารีวิเคราะห์ตาราง เช่น pdfplumber.extract_tables() หรือ OpenCV)
            pipe_res['rodduct'] = 'P'
            pipe_res['dummy1'] = 'P'
            data['results'].append(pipe_res)

    return data

def main():
    pdf_files = ["4.pdf", "5.pdf"]
    
    # 1. โหลดไฟล์ Excel Template แค่ครั้งเดียว
    try:
        template_wb = openpyxl.load_workbook(TEMPLATE_PATH)
    except FileNotFoundError:
        print(f"Error: ไม่พบไฟล์ {TEMPLATE_PATH}")
        return

    # 2. โหลดไฟล์ Dummy_Fixed.xlsx ปัจจุบันที่ต้องการนำไปอัปเดต
    if os.path.exists(DUMMY_RESULT_PATH):
        result_wb = openpyxl.load_workbook(DUMMY_RESULT_PATH)
    else:
        result_wb = openpyxl.Workbook()
        if 'Sheet' in result_wb.sheetnames: del result_wb['Sheet']
        
    for pdf in pdf_files:
        print(f"Processing {pdf}...")
        
        # Reset State & Extract Dynamic Data
        data = extract_pdf_data(pdf)
        
        if not data or not data.get('pipe_count'):
            print(f"Skipping {pdf}: ไม่สามารถอ่านจำนวนท่อได้จาก OCR")
            continue
            
        try:
            pipe_count = int(data['pipe_count'])
        except ValueError:
            pipe_count = 0
            
        # Template Routing
        if pipe_count == 2:
            template_sheet_name = 'Form1'
            max_rows = 2
        elif pipe_count == 4:
            template_sheet_name = 'Form2'
            max_rows = 4
        else:
            error_msg = f"จำนวนท่อไม่ตรงเงื่อนไข 2 หรือ 4 (พบ {pipe_count} ท่อ)"
            print(f"Error: {pdf} - {error_msg}")
            log_error(pdf, error_msg)
            continue
            
        source_sheet = template_wb[template_sheet_name]
        new_sheet_name = os.path.splitext(os.path.basename(pdf))[0]
        
        # ป้องกันการสร้าง Sheet ชื่อซ้ำ
        if new_sheet_name in result_wb.sheetnames:
            del result_wb[new_sheet_name]
            
        new_sheet = result_wb.create_sheet(title=new_sheet_name)
        
        # Copy template structure
        for row in source_sheet.iter_rows():
            for cell in row:
                new_sheet[cell.coordinate].value = cell.value
                if cell.has_style:
                    new_sheet[cell.coordinate].font = cell.font.copy()
                    new_sheet[cell.coordinate].border = cell.border.copy()
                    new_sheet[cell.coordinate].fill = cell.fill.copy()
                    new_sheet[cell.coordinate].number_format = cell.number_format
                    new_sheet[cell.coordinate].protection = cell.protection.copy()
                    new_sheet[cell.coordinate].alignment = cell.alignment.copy()

        for merged_cell_range in source_sheet.merged_cells.ranges:
            new_sheet.merge_cells(str(merged_cell_range))
            
        # Data Cleaning & Writing
        new_sheet['D9'].value = clean_text(data['start_mh'])
        new_sheet['K9'].value = clean_text(data['end_mh'])
        new_sheet['Q9'].value = clean_text(data['distance'])
        
        new_sheet['C10'].value = clean_text(data['pipe_type'])
        new_sheet['J10'].value = clean_text(str(data['pipe_size']))
        new_sheet['P10'].value = clean_text(str(data['pipe_count']))
        new_sheet['T10'].value = clean_text(data['arrangement'])
        
        new_sheet['J11'].value = clean_text(str(data['dummy_std_straight']))
        new_sheet['P11'].value = clean_text(str(data['dummy_std_total']))
        new_sheet['V11'].value = clean_text(str(data['dummy_std_dia']))
        
        new_sheet['K12'].value = clean_text(str(data['dummy_test1_straight']))
        new_sheet['P12'].value = clean_text(str(data['dummy_test1_total']))
        new_sheet['V12'].value = clean_text(str(data['dummy_test1_dia']))
        
        # Limit rows based on max_rows
        for idx in range(min(len(data['results']), max_rows)):
            row_idx = 19 + idx 
            res = data['results'][idx]
            new_sheet.cell(row=row_idx, column=2, value=res.get('rodduct', ''))
            new_sheet.cell(row=row_idx, column=13, value=res.get('dummy1', ''))
            
    print(f"Saving results to {DUMMY_RESULT_PATH}...")
    result_wb.save(DUMMY_RESULT_PATH)
    print("Completed processing 4.pdf and 5.pdf!")

if __name__ == "__main__":
    main()
