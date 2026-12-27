"""Generate the Chinese workbook and synthetic CAD fixture without Excel."""
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.utils import get_column_letter
import ezdxf

ROOT = Path(__file__).resolve().parents[1]
NAVY = "112B3C"
TEAL = "168C82"
MUTED = "DCEFEB"

def heading(ws, title, end_col, desc):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=end_col)
    ws.cell(1, 1, title).font = Font(name="Microsoft YaHei", size=18, color="FFFFFF", bold=True)
    ws.cell(1, 1).fill = PatternFill("solid", fgColor=NAVY)
    ws.row_dimensions[1].height = 36
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=end_col)
    ws.cell(2, 1, desc).font = Font(name="Microsoft YaHei", size=10, color="536A75")
    ws.row_dimensions[2].height = 24
    ws.sheet_view.showGridLines = False

def headers(ws, row, labels, widths):
    for idx, (label, width) in enumerate(zip(labels, widths), 1):
        c = ws.cell(row, idx, label)
        c.font = Font(name="Microsoft YaHei", bold=True, color="FFFFFF", size=10)
        c.fill = PatternFill("solid", fgColor=TEAL)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.column_dimensions[get_column_letter(idx)].width = width
    ws.row_dimensions[row].height = 34

def build():
    wb = Workbook()
    ws = wb.active
    ws.title = "Sheets"
    heading(ws, "CAD 图纸批量管理 | 图纸台账", 19, "先保存并备份 DWG，打开目标 DWG；仅处理 A 列为 Y 的行，修改不自动保存。")
    labels = ["执行 Y/N","DWG 路径","图号","图纸名称","比例","纸型","布局名称","备注（不写入）","项目名称","版本","日期（文本）","设计人","模型 X1","模型 Y1","模型 X2","模型 Y2","状态","处理说明","更新时间"]
    headers(ws, 4, labels, [13,38,15,26,12,10,21,20,25,11,17,14,14,14,14,14,14,45,22])
    rows = [
        ["N","samples/demo.dwg","A-01","一层平面图","1:100","A3","A-01_一层平面图","示例，先另存 DWG","虚构示例项目","R0","2026-12-27","示例",0,0,16000,10000],
        ["N","samples/demo.dwg","A-02","第二示例视图","1:100","A4","A-02_第二示例","示例，先另存 DWG","虚构示例项目","R0","2026-12-27","示例",20000,0,32000,7000],
    ]
    for row in rows:
        ws.append(row)
    for r in range(5, 205):
        for c in range(1, 20):
            cell = ws.cell(r, c)
            cell.font = Font(name="Microsoft YaHei", size=10, color="223D4C")
            cell.fill = PatternFill("solid", fgColor=("F1F8F7" if r % 2 else "FFFFFF") if c < 17 else "EAF0F4")
            if c in (2,3,4,5,6,7,8,9,10,11,12,17,18): cell.number_format="@"
            if c == 19: cell.number_format="yyyy-mm-dd hh:mm:ss"
    for col, options in [("A","Y,N"), ("F","A1,A2,A3,A4")]:
        dv = DataValidation(type="list", formula1='"'+options+'"', allow_blank=True, showErrorMessage=True, errorTitle="无效选项", error="请使用下拉选项")
        ws.add_data_validation(dv); dv.add(f"{col}5:{col}10000")
    ws.freeze_panes="E5"; ws.auto_filter.ref="A4:S204"
    cfg = wb.create_sheet("Config")
    heading(cfg, "设置 | 只改绿色标题下的值", 6, "纸型和打印机适用性取决于实际 AutoCAD 环境。自定义图框需预先存在于 DWG。")
    headers(cfg,3,["参数","值","说明","实际属性标签","映射字段","说明"],[23,49,62,24,24,41])
    values = [
        ("PDF_DIR","output","相对或绝对路径；父目录必须存在"),
        ("BACKUP_DIR","backup","修改前复制已保存 DWG；不覆盖旧备份"),
        ("PC3","AutoCAD PDF (General Documentation).pc3","AutoCAD 上的 PDF 输出设备"),
        ("CTB","","可选，实际打印样式文件"),
    ]
    for p in ["A1","A2","A3","A4"]:
        values.append(("BLOCK_"+p,"CLM_TITLE_"+p,"内置尺寸图框；或已存在的自定义块名"))
        values.append(("MEDIA_"+p,"","可选，设备的横向标准纸张 CanonicalMediaName"))
    tags = [("PROJECT","PROJECT","项目"),("NUMBER","NUMBER","图号，必填映射"),("TITLE","TITLE","图名，必填映射"),("SCALE","SCALE","比例"),("PAPER","PAPER","纸型"),("REV","REV","版本"),("DATE","DATE","日期"),("DESIGNER","DESIGNER","设计人")]
    for r, v in enumerate(values,4):
        for c, value in enumerate(v,1): cfg.cell(r,c,value)
    for r, v in enumerate(tags,4):
        for c,value in enumerate(v,4): cfg.cell(r,c,value)
    for row in cfg.iter_rows(min_row=4, max_row=3+max(len(values),len(tags)),max_col=6):
        for cell in row:
            cell.font=Font(name="Microsoft YaHei",size=10)
            cell.fill=PatternFill("solid",fgColor="F1F8F7" if cell.column in (2,4,5) else "FFFFFF")
            cell.alignment=Alignment(vertical="center",wrap_text=True)
    log=wb.create_sheet("Log")
    heading(log, "操作记录", 5, "记录本次预检、备份、执行状态及路径；仅本地记录。")
    headers(log,3,["时间","操作","行号","结果","详细信息"],[23,16,11,16,95])
    log.freeze_panes="A4"
    help_ws=wb.create_sheet("Help",0)
    heading(help_ws, "CAD Layout Manager | v0.1 开发预览", 5, "独立原创实现 | Windows Excel + AutoCAD | 尚待 Windows CAD 实机验收")
    help_ws.column_dimensions["A"].width=27
    for c in "BCDE": help_ws.column_dimensions[c].width=22
    instructions = [
       ("01 安装宏","另存为 .xlsm 后，在 VBA 编辑器手动导入 src/CadLayoutManager.bas。也可按 README 用可选 PowerShell 生成按钮。"),
       ("02 准备 DWG","在 AutoCAD 打开 samples/demo.dxf，另存 samples/demo.dwg。保存并保持 DWG 打开。"),
       ("03 选择行","Sheets A列填 Y。每行的文件、比例、纸型、布局名必须有效。"),
       ("04 预检","Alt+F8 运行 PreviewSelection；不连接 CAD，不修改图纸。"),
       ("05 批量创建","Alt+F8 运行 CreateLayouts；内置图框+可选模型范围视口。修改不自动保存。"),
       ("06 属性更新","Alt+F8 运行 UpdateAttributes；只修改匹配图框的可编辑属性，不改变几何、比例或布局名。"),
       ("07 读取已有布局","Alt+F8 运行 ImportLayouts；仅追加不存在的布局行，默认未选中。"),
       ("08 分张 PDF","Alt+F8 运行 ExportPDF；已创建的 PDF 打印设置布局，默认 output 目录，不覆盖原 PDF。"),
       ("09 合并 PDF（可选）","按 README 用 tools/merge_pdf.py 明确指定文件顺序；需安装可选 pypdf，主流程不需要 Python。"),
       ("10 备份与验收","从 backup 恢复：关闭 DWG 不保存，另开备份副本。检查比例、中文字体、裁边及页序；禁止把预览版直接用于正式出图。"),
    ]
    for r,(title,body) in enumerate(instructions,4):
        help_ws.cell(r,1,title).font=Font(name="Microsoft YaHei",bold=True,color=TEAL)
        help_ws.merge_cells(start_row=r,start_column=2,end_row=r,end_column=5)
        help_ws.cell(r,2,body).alignment=Alignment(wrap_text=True,vertical="center")
        help_ws.cell(r,2).font=Font(name="Microsoft YaHei",size=11,color="223D4C")
        help_ws.row_dimensions[r].height=42
    wb.active=0
    wb.save(ROOT/"CAD图纸台账.xlsx")
    doc=ezdxf.new("R2018",setup=True)
    doc.units=4 # mm
    m=doc.modelspace()
    for x,y,w,h in [(0,0,16000,10000),(20000,0,12000,7000)]:
        m.add_lwpolyline([(x,y),(x+w,y),(x+w,y+h),(x,y+h)],close=True)
        m.add_line((x+w/2,y),(x+w/2,y+h))
        m.add_line((x,y+h/2),(x+w,y+h/2))
        m.add_circle((x+w/4,y+h/4),min(w,h)/10)
    doc.saveas(ROOT/"samples"/"demo.dxf")

if __name__=="__main__": build()
