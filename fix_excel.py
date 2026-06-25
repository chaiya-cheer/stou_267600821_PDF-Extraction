import openpyxl
import re

def fix_dummy_excel(input_path="Dummy.xlsx", output_path="Dummy_Fixed.xlsx"):
    print(f"Loading {input_path}...")
    wb = openpyxl.load_workbook(input_path)
    
    # 3. ลบ Sheet Template ที่หลงเหลืออยู่ (Clean up Workspace)
    sheets_to_remove = []
    for sheet_name in wb.sheetnames:
        # Check if sheet name is not just digits (e.g., not "1", "2", "3")
        if not re.match(r'^\d+$', sheet_name):
            sheets_to_remove.append(sheet_name)
            
    for sheet_name in sheets_to_remove:
        print(f"Deleting leftover template sheet: {sheet_name}")
        del wb[sheet_name]

    # Process remaining sheets
    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        print(f"Processing Sheet: {sheet_name}")
        
        # 1. แก้ไขคำผิด (Find & Replace "ด่าน" -> "ฐาน")
        for row in ws.iter_rows():
            for cell in row:
                if cell.value and isinstance(cell.value, str) and "ด่าน" in cell.value:
                    old_value = cell.value
                    cell.value = cell.value.replace("ด่าน", "ฐาน")
                    print(f"  Replaced in cell {cell.coordinate}: '{old_value}' -> '{cell.value}'")
        
        # 2. แก้ไขการติ๊กถูกที่เกินมา (Fix Over-checking in Table)
        # อ่านจำนวนท่อจากเซลล์ P10
        pipe_count_val = ws['P10'].value
        try:
            pipe_count = int(pipe_count_val)
        except (ValueError, TypeError):
            pipe_count = 0
            
        if pipe_count > 0:
            # ลบข้อมูล P ในแถวที่เกินกว่าจำนวนท่อ (ตารางตรวจสอบท่อที่ 1-15 คือแถว 19 ถึง 33)
            start_clear_row = 19 + pipe_count
            for r in range(start_clear_row, 34):  # ถึงแถวที่ 33
                for c in range(2, 24):  # คอลัมน์ B (2) ถึง W (23)
                    cell = ws.cell(row=r, column=c)
                    if cell.value in ["P", "p"]:
                        cell.value = None
                        print(f"  Cleared excess 'P' in cell {cell.coordinate}")
                        
    # Save the fixed workbook
    print(f"Saving to {output_path}...")
    wb.save(output_path)
    print("Done!")

if __name__ == "__main__":
    fix_dummy_excel()
