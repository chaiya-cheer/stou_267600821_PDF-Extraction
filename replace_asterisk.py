import openpyxl

def replace_asterisk_in_excel(file_path="Dummy_Fixed.xlsx"):
    print(f"Loading {file_path}...")
    wb = openpyxl.load_workbook(file_path)
    
    # วนลูปทุก Sheet เพื่อหาและแทนที่ '*' เป็น '#'
    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        print(f"Processing Sheet: {sheet_name}")
        
        for row in ws.iter_rows():
            for cell in row:
                # ตรวจสอบว่าเซลล์มีค่าเป็น string และมี '*' อยู่ในข้อความ
                if cell.value and isinstance(cell.value, str) and "*" in cell.value:
                    old_value = cell.value
                    cell.value = cell.value.replace("*", "#")
                    print(f"  Replaced in cell {cell.coordinate}: '{old_value}' -> '{cell.value}'")
                        
    # บันทึกทับไฟล์เดิม
    print(f"Saving changes to {file_path}...")
    wb.save(file_path)
    print("Done!")

if __name__ == "__main__":
    replace_asterisk_in_excel()
