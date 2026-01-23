"""
將 GreenDB EHS 資料庫 JSON 檔案轉換為 Excel 檔案的獨立腳本
"""
import os
import json
import pandas as pd
from pathlib import Path
from datetime import datetime

try:
    from openpyxl import load_workbook
    from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
    HAS_OPENPYXL = True
except ImportError:
    HAS_OPENPYXL = False
    print("注意：未安裝 openpyxl，將使用基本格式輸出 Excel")


def convert_database_to_excel(json_file_path, output_excel_path=None):
    """
    將 JSON 資料庫檔案轉換為 Excel 檔案
    
    Args:
        json_file_path: JSON 資料庫檔案路徑
        output_excel_path: 輸出的 Excel 檔案路徑（如果為 None，則自動生成）
    
    Returns:
        輸出 Excel 檔案的路徑
    """
    # 讀取 JSON 檔案
    if not os.path.exists(json_file_path):
        raise FileNotFoundError(f"找不到 JSON 檔案: {json_file_path}")
    
    print(f"正在讀取 JSON 檔案: {json_file_path}")
    with open(json_file_path, 'r', encoding='utf-8') as f:
        database = json.load(f)
    
    print(f"資料庫中共有 {len(database)} 筆記錄")
    
    # 轉換為 DataFrame
    rows = []
    for part, data in database.items():
        row = {
            '料號': part,
            '狀態': data.get('status', ''),
            '最後檢查時間': data.get('last_check', '')
        }
        rows.append(row)
    
    df = pd.DataFrame(rows)
    
    # 按料號排序
    df = df.sort_values(by='料號')
    
    # 生成輸出檔案路徑
    if output_excel_path is None:
        json_dir = Path(json_file_path).parent
        json_name = Path(json_file_path).stem
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        output_excel_path = json_dir / f"{json_name}_export_{timestamp}.xlsx"
    
    print(f"正在輸出 Excel 檔案: {output_excel_path}")
    
    # 輸出 DataFrame
    if HAS_OPENPYXL:
        # 使用 openpyxl 引擎以支援格式設定
        df.to_excel(output_excel_path, index=False, engine='openpyxl')
        
        # 讀取並格式化 Excel
        wb = load_workbook(output_excel_path)
        ws = wb.active
        
        # 設定標題行格式
        header_fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
        header_font = Font(bold=True, color="FFFFFF", size=11)
        border = Border(
            left=Side(style='thin'),
            right=Side(style='thin'),
            top=Side(style='thin'),
            bottom=Side(style='thin')
        )
        
        # 格式化標題行
        for cell in ws[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal='center', vertical='center')
            cell.border = border
        
        # 設定列寬
        ws.column_dimensions['A'].width = 25  # 料號
        ws.column_dimensions['B'].width = 15  # 狀態
        ws.column_dimensions['C'].width = 20  # 最後檢查時間
        
        # 格式化資料行
        for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
            for cell in row:
                cell.alignment = Alignment(horizontal='left', vertical='center', wrap_text=True)
                cell.border = border
                
                # 根據狀態設定顏色
                if cell.column == 2:  # 狀態欄位
                    status = cell.value
                    if status in ('PASS', 'Pass', 'Condition Approved'):
                        cell.fill = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
                        cell.font = Font(color="006100")
                    elif status in ('NG', 'Initial', 'NG Intial Uploaded'):
                        cell.fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
                        cell.font = Font(color="9C0006")
        
        # 凍結標題行
        ws.freeze_panes = 'A2'
        
        # 儲存檔案
        wb.save(output_excel_path)
        print("Excel 檔案已格式化完成")
    else:
        # 如果沒有 openpyxl，使用基本方式
        df.to_excel(output_excel_path, index=False)
        print("注意：未安裝 openpyxl，使用基本格式輸出")
    
    print(f"\n轉換完成！")
    print(f"輸出檔案: {output_excel_path}")
    print(f"共轉換 {len(df)} 筆記錄")
    
    return str(output_excel_path)


def main():
    """主函數"""
    import sys
    
    # 預設資料庫檔案路徑
    default_db_file = os.path.join(os.path.expanduser("~"), "Desktop", "greendb_ehs_database.json")
    
    if len(sys.argv) > 1:
        json_file = sys.argv[1]
    else:
        json_file = default_db_file
        if not os.path.exists(json_file):
            # 嘗試在當前目錄查找
            current_dir_json = "greendb_ehs_database.json"
            if os.path.exists(current_dir_json):
                json_file = current_dir_json
            else:
                print(f"使用預設路徑: {json_file}")
    
    output_file = sys.argv[2] if len(sys.argv) > 2 else None
    
    try:
        output_path = convert_database_to_excel(json_file, output_file)
        print(f"\n✓ 成功！檔案已儲存至: {output_path}")
        
        # 詢問是否開啟檔案
        try:
            import tkinter.messagebox as mb
            if mb.askyesno("完成", f"轉換完成！\n\n共轉換 {len(json.load(open(json_file, 'r', encoding='utf-8')))} 筆記錄\n\n是否要開啟 Excel 檔案？"):
                os.startfile(output_path)
        except:
            pass
        
    except Exception as e:
        print(f"\n✗ 錯誤: {e}")
        import traceback
        traceback.print_exc()
        return 1
    
    return 0


if __name__ == "__main__":
    exit(main())

