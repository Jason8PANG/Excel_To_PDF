import os
import win32com.client as win32

# 源目录和输出目录
source_dir = r"\\suzvfile01\shared\QMS\QMS documents\PCP&Inspect Process Form&FAI"
output_dir = r"\\suzvfile01\shared\QMS\QMS documents\PCP&Inspect Process Form&FAI\Ouput"

# 需要导出的工作表名（支持多种写法）
sheet_names = ["In-Process", "InProcess", "In_Process", "FAI"]

# 确保输出目录存在
os.makedirs(output_dir, exist_ok=True)

# 获取所有xlsx文件（不递归子目录）
files = [f for f in os.listdir(source_dir) if f.lower().endswith('.xlsx') and os.path.isfile(os.path.join(source_dir, f))]

excel = win32.Dispatch("Excel.Application")
excel.Visible = False
excel.DisplayAlerts = False



# 仅处理第一个文件用于测试
if files:
    file = files[0]
    file_path = os.path.join(source_dir, file)
    wb = excel.Workbooks.Open(file_path)
    # 筛选目标工作表
    target_sheets = [sheet for sheet in wb.Sheets if sheet.Name in sheet_names]
    if target_sheets:
        # 新建临时工作簿
        temp_wb = excel.Workbooks.Add()
        # 复制目标工作表到临时工作簿
        for sheet in target_sheets:
            sheet.Copy(Before=temp_wb.Sheets(1))
        # 设置每个目标工作表横向一页
        for s in temp_wb.Sheets:
            if s.Name in sheet_names:
                try:
                    s.PageSetup.FitToPagesWide = 1
                    s.PageSetup.FitToPagesTall = False  # 不限制纵向页数
                    s.PageSetup.Zoom = False  # 自动缩放横向适应一页
                except Exception:
                    pass
        # 删除临时工作簿默认的工作表
        for s in list(temp_wb.Sheets):
            if s.Name not in sheet_names:
                try:
                    s.Delete()
                except Exception:
                    pass
        # 导出PDF
        pdf_path = os.path.join(output_dir, f"{os.path.splitext(file)[0]}.pdf")
        temp_wb.ExportAsFixedFormat(0, pdf_path)
        temp_wb.Close(False)
    wb.Close(False)

excel.Quit()
print("测试完成，仅处理一个文件！")
