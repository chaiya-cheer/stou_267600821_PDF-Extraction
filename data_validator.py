import openpyxl
import re
import os

def is_header_or_footer(row_values):
    """
    ฟังก์ชันสำหรับคัดกรองแถวทิ้ง (Skip Rows)
    รับค่า list ของข้อมูลในแต่ละเซลล์ของแถว และตรวจสอบว่ามีคำสงวนที่บ่งบอกว่าเป็น หัว/ท้ายกระดาษ หรือไม่
    """
    skip_keywords = [
        'dummy test', 'สถานที่', 'บ่อพักเลขที่', 'ชนิดท่อ', 'ความยาวส่วนที่ตรง', 
        'รายละเอียดและผลการตรวจสอบ', 'ผู้บันทึก', 'ท่อที่', 'จาก mh.', 'id =', 'มาตรฐาน'
    ]
                     
    for val in row_values:
        if val is None:
            continue
        str_val = str(val).strip().lower()
        
        # ข้ามถ้าเจอ ... หรือจุดยาวๆ
        if "..." in str_val:
            return True
            
        for kw in skip_keywords:
            if kw in str_val:
                return True
                
    return False

def check_mirroring(sequence, coords, errors):
    """
    ตรวจสอบลอจิกการเรียงเลขท่อซ้าย-ขวา (Mirroring Check)
    """
    clean_seq = [s.strip() for s in sequence]
    
    if len(clean_seq) == 4:
        if clean_seq != ['1', '2', '3', '4'] and clean_seq != ['2', '1', '4', '3']:
            coord_range = f"{coords[0]} ถึง {coords[-1]}"
            errors.append(f"[FAIL] - ลำดับท่อผิดลอจิกซ้าย-ขวา (คาดหวัง 1,2,3,4 หรือ 2,1,4,3) ช่วงเซลล์ {coord_range} (พบ: {clean_seq})")

def validate_excel(file_path):
    if not os.path.exists(file_path):
        print(f"❌ [ERROR] - ไม่พบไฟล์ {file_path}")
        return

    try:
        wb = openpyxl.load_workbook(file_path, data_only=True)
    except Exception as e:
        print(f"❌ [ERROR] - ไม่สามารถเปิดไฟล์ {file_path} ได้: {e}")
        return

    # ค้นหาคอลัมน์สำคัญสำหรับส่วนของ "ตารางข้อมูล (Data Table)" (เงื่อนไขเดิม)
    target_headers = {
        'source': ['บ่อต้นทาง', 'ต้นทาง', 'hh.1', 'mh'],
        'destination': ['บ่อปลายทาง', 'ปลายทาง', 'ฐาน us'],
        'distance': ['ระยะทาง', 'ระยะทาง(เมตร)', 'ระยะทาง (เมตร)', 'ความยาว', 'length'],
        'pipe_num': ['หมายเลขท่อ', 'ท่อ', 'ท่อที่', 'no.', 'pipe']
    }

    print(f"เริ่มการตรวจสอบไฟล์: {file_path}")
    print("=" * 60)

    for sheet_name in wb.sheetnames:
        sheet = wb[sheet_name]
        errors = []
        
        # =========================================================
        # กฎใหม่: ตรวจสอบ "ส่วนข้อมูลทั่วไปของบ่อพักและท่อ (Header Information)"
        # =========================================================
        # เช็คตามพิกัดเซลล์แบบเจาะจง (Hardcoded Cells) ที่ถูกชี้เป้ามา โดยมีกฎว่า "ห้ามมีช่องว่างเด็ดขาด"
        fixed_cells = {
            'D9': 'ชื่อบ่อพักเริ่มต้น (Start MH)',
            'K9': 'ชื่อบ่อพักปลายทาง (End MH)',
            'Q9': 'ระยะทาง (Distance)',
            'C10': 'ชนิดท่อ (Pipe Type)',
            'J10': 'ขนาดท่อ (Pipe Size)',
            'P10': 'จำนวนท่อ (Pipe Count)',
            'T10': 'การจัดเรียง (Arrangement เช่น 2x2, 2x1)'
        }
        
        for coord, desc in fixed_cells.items():
            cell_val = sheet[coord].value
            str_val = str(cell_val).strip() if cell_val is not None else ""
            # ตรวจสอบว่าเป็น Null (None), ค่าว่าง (""), หรือเป็นเส้นประว่างๆ ("...") หรือไม่
            if not str_val or str_val == "..." or str_val == "None":
                errors.append(f"[FAIL] - พบค่าว่างในส่วนข้อมูลทั่วไป [{desc}] ที่เซลล์ {coord}")

        # =========================================================
        # ตรวจสอบส่วน "ตารางข้อมูลท่อร้อยสาย (Table Data)" (เงื่อนไขเดิม)
        # =========================================================
        header_row_idx = None
        col_map = {}
        
        for row_idx, row in enumerate(sheet.iter_rows(min_row=1, max_row=15, values_only=True), start=1):
            for col_idx, cell_value in enumerate(row, start=1):
                if cell_value and isinstance(cell_value, str):
                    val = str(cell_value).strip().lower().replace(" ", "")
                    for key, keywords in target_headers.items():
                        if any(kw.replace(" ", "") in val for kw in keywords):
                            if key not in col_map:
                                col_map[key] = col_idx
                                header_row_idx = row_idx
            if col_map:
                break
                
        start_row = (header_row_idx + 1) if header_row_idx else 2
        
        pipe_sequence = []
        pipe_coords = []

        for row in sheet.iter_rows(min_row=start_row):
            row_values = [cell.value for cell in row]
            
            # กรองแถวทิ้ง: หากเป็นแถวว่าง ให้ข้าม
            if all(v is None or str(v).strip() == "" for v in row_values):
                if pipe_sequence:
                    check_mirroring(pipe_sequence, pipe_coords, errors)
                    pipe_sequence = []
                    pipe_coords = []
                continue
                
            # กรองแถวทิ้ง: หากเป็นป้ายกำกับ หัว/ท้ายกระดาษ ให้ข้าม
            if is_header_or_footer(row_values):
                if pipe_sequence:
                    check_mirroring(pipe_sequence, pipe_coords, errors)
                    pipe_sequence = []
                    pipe_coords = []
                continue

            row_data = {}
            row_coords = {}
            for key, col_idx in col_map.items():
                cell = row[col_idx - 1]
                row_data[key] = cell.value
                row_coords[key] = cell.coordinate

            # -------------------------------------------------------------
            # ตรวจสอบคอลัมน์หมายเลขท่อ (Pipe Number) และข้ออนุโลม
            # -------------------------------------------------------------
            if 'pipe_num' in row_data:
                pipe_val = row_data['pipe_num']
                pipe_coord = row_coords['pipe_num']
                pipe_str = str(pipe_val).strip() if pipe_val is not None else ""
                
                # ข้อ 1, 3, 4: ละเว้นตรวจจับช่องว่าง
                is_ignored_empty = pipe_coord in ["A18", "A37", "A40"]
                
                # ข้อ 2: อนุโลมรูปแบบหมายเลขท่อ ช่วงเซลล์ A19 ถึง A33
                is_ignored_format = False
                coord_match = re.match(r"([A-Z]+)(\d+)", pipe_coord)
                if coord_match:
                    col_letter = coord_match.group(1)
                    row_number = int(coord_match.group(2))
                    if col_letter == "A" and 19 <= row_number <= 33:
                        is_ignored_format = True
                
                if not pipe_str:
                    if not is_ignored_empty:
                        errors.append(f"[FAIL] - พบค่าว่างในช่องหมายเลขท่อ ที่เซลล์ {pipe_coord}")
                else:
                    if "x" in pipe_str.lower():
                        errors.append(f"[FAIL] - พบอักษร 'x' ค้างอยู่ในช่องหมายเลขท่อ ที่เซลล์ {pipe_coord} (ค่า: '{pipe_str}')")
                    
                    if not is_ignored_format and not re.fullmatch(r'[1-9]+', pipe_str):
                        errors.append(f"[FAIL] - รูปแบบหมายเลขท่อไม่ถูกต้อง ที่เซลล์ {pipe_coord} (ค่า: '{pipe_str}')")
                    else:
                        pipe_sequence.append(pipe_str)
                        pipe_coords.append(pipe_coord)

            # ตรวจสอบบ่อต้นทางและปลายทาง (ภายในตาราง)
            for col_type in ['source', 'destination']:
                if col_type in row_data:
                    val = row_data[col_type]
                    coord = row_coords[col_type]
                    if val is None or str(val).strip() == "":
                        errors.append(f"[FAIL] - พบค่าว่างในช่อง{col_type} ที่เซลล์ {coord}")

            # ตรวจสอบระยะทาง (ภายในตาราง)
            if 'distance' in row_data:
                dist_val = row_data['distance']
                dist_coord = row_coords['distance']
                if dist_val is None or str(dist_val).strip() == "":
                    errors.append(f"[FAIL] - พบค่าว่างในช่องระยะทาง ที่เซลล์ {dist_coord}")
                else:
                    try:
                        float(str(dist_val).strip())
                    except ValueError:
                        errors.append(f"[FAIL] - ค่าระยะทางไม่ใช่ตัวเลข ที่เซลล์ {dist_coord} (ค่า: '{dist_val}')")
                        
        if pipe_sequence:
            check_mirroring(pipe_sequence, pipe_coords, errors)

        if errors:
            print(f"Sheet {sheet_name}: ❌ [FAIL]")
            for err in errors:
                print(f"  -> {err}")
        else:
            print(f"Sheet {sheet_name}: ✅ [PASS]")
            
        print("-" * 60)

if __name__ == "__main__":
    file_path = "Dummy_3_temp.xlsx"
    validate_excel(file_path)
