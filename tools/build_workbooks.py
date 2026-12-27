"""Build two self-contained Excel macro workbooks from reviewed VBA source.

No Windows/Excel required for packaging. This does not execute, compile or
validate the real AutoCAD COM workflow. Never disable macro protection.
"""
from pathlib import Path
import tempfile
import zipfile
import os
import xlsxwriter
from pyopenvba import ExcelFile

ROOT=Path(__file__).resolve().parents[1]
WORKBOOKS=ROOT/"workbooks"
SOURCE=ROOT/"src"/"CadLayoutManager.bas"
NAVY="#122B3A"; TEAL="#157B74"; PALE="#EAF4F2"; TEXT="#243C4A"; LINE="#DCE5E9"
BUTTONS=[
    ("选择图纸","ChooseDefaultDWG"),("打开图纸","OpenSelectedDWGs"),
    ("读取 CAD","ImportLayouts"),("全选","SelectAllRows"),("取消全选","ClearAllRows"),
    ("执行预检","PreviewSelection"),("创建布局","CreateLayouts"),
    ("更新图框","UpdateAttributes"),("分张 PDF","ExportPDF"),
]
COLS=["执行 Y/N","DWG 路径（可留空）","图号","图纸名称","比例","纸型","布局名称","备注",
      "项目名称","版本","日期","设计人","模型 X1","模型 Y1","模型 X2","模型 Y2","状态","处理说明","更新时间"]
WIDTHS=[12,28,14,23,11,10,22,20,23,12,17,15,13,13,13,13,15,46,22]

def excel_content(path:Path,demo:bool):
    book=xlsxwriter.Workbook(path,{"strings_to_formulas":False,"strings_to_urls":False})
    book.set_properties({"title":"CAD Layout Manager","subject":"CAD 图纸批量管理","author":"CAD Layout Manager","comments":"v0.2 preview; no real engineering drawings"})
    book.set_vba_name("ThisWorkbook")
    sheets=book.add_worksheet("Sheets"); cfg=book.add_worksheet("Config")
    log=book.add_worksheet("Log"); help_ws=book.add_worksheet("Help")
    for i,ws in enumerate((sheets,cfg,log,help_ws),1):
        ws.set_vba_name(f"Sheet{i}"); ws.hide_gridlines(2)
        ws.set_default_row(22)
        ws.set_tab_color(TEAL if i==1 else NAVY)
    title=book.add_format({"font_name":"Microsoft YaHei","font_size":20,"bold":True,"font_color":"#FFFFFF","bg_color":NAVY,"valign":"vcenter"})
    subtitle=book.add_format({"font_name":"Microsoft YaHei","font_size":11,"font_color":TEXT,"bg_color":PALE,"valign":"vcenter"})
    header=book.add_format({"font_name":"Microsoft YaHei","font_size":10,"bold":True,"font_color":"#FFFFFF","bg_color":TEAL,"align":"center","valign":"vcenter","text_wrap":True})
    base={"font_name":"Microsoft YaHei","font_size":10,"font_color":TEXT,"valign":"vcenter","bottom":1,"bottom_color":LINE}
    cells=[book.add_format({**base,"bg_color":x,"num_format":"@"}) for x in ("#FFFFFF","#F4F8F8")]
    numbers=[book.add_format({**base,"bg_color":x,"num_format":"0.###"}) for x in ("#FFFFFF","#F4F8F8")]
    result=book.add_format({**base,"bg_color":"#EAF0F4","num_format":"@"})
    stamp=book.add_format({**base,"bg_color":"#EAF0F4","num_format":"yyyy-mm-dd hh:mm:ss"})
    hint=book.add_format({"font_name":"Microsoft YaHei","font_size":11,"font_color":TEXT,"text_wrap":True,"valign":"vcenter"})
    emph=book.add_format({"font_name":"Microsoft YaHei","font_size":11,"bold":True,"font_color":TEAL,"text_wrap":True,"valign":"vcenter"})
    body=book.add_format({**base,"text_wrap":True})
    def banner(ws,t,desc,endcol):
        ws.merge_range(0,0,0,endcol,t,title); ws.set_row(0,34)
        ws.merge_range(1,0,1,endcol,desc,subtitle); ws.set_row(1,28)
    def fields(ws,row,labels,widths):
        for c,(label,width) in enumerate(zip(labels,widths)):
            ws.set_column(c,c,width); ws.write(row,c,label,header)
        ws.set_row(row,32)
    banner(sheets,"CAD Layout Manager  |  "+("演示版" if demo else "实务版"),"01 选择/打开目标 DWG    02 填表或读取 CAD    03 选中行、预检    04 创建/更新/出图；确认前请备份。",18)
    sheets.set_row(2,34)
    fields(sheets,3,COLS,WIDTHS)
    for idx,(caption,macro) in enumerate(BUTTONS):
        sheets.insert_button(2,0,{"macro":macro,"caption":caption,"width":103,"height":27,"x_offset":5+idx*112,"y_offset":6,
                                  "description":caption})
    for r in range(4,204):
        for c in range(19):
            f=(result if c<18 else stamp) if c>=16 else (numbers[r%2] if c in range(12,16) else cells[r%2])
            sheets.write_blank(r,c,None,f)
    if demo:
        rows=[
            ["N","","A-01","一层平面图","1:100","A3","A-01_一层平面图","虚构示例","","","","",0,0,16000,10000],
            ["N","","A-02","第二示例视图","1:100","A4","A-02_第二示例","虚构示例","","","","",20000,0,32000,7000],
        ]
        for r,row in enumerate(rows,4):
            for c,value in enumerate(row):
                sheets.write(r,c,value,numbers[r%2] if isinstance(value,(int,float)) else cells[r%2])
    sheets.data_validation("A5:A10000",{"validate":"list","source":["Y","N"],"input_title":"是否执行","input_message":"仅 Y 行会被处理。","error_title":"请选择 Y 或 N","error_message":"仅允许 Y 或 N。"})
    sheets.data_validation("F5:F10000",{"validate":"list","source":["A1","A2","A3","A4"]})
    sheets.autofilter("A4:S204")
    sheets.freeze_panes(4,2)
    sheets.set_selection("C5")
    sheets.conditional_format("Q5:Q10000",{"type":"text","criteria":"containing","value":"ERROR","format":book.add_format({"bg_color":"#FDE8E6","font_color":"#991B1B"})})
    sheets.conditional_format("Q5:Q10000",{"type":"cell","criteria":"equal to","value":'"OK"',"format":book.add_format({"bg_color":"#DEF3E6","font_color":"#12613D"})})
    banner(cfg,"项目及打印设置","共用字段填一次即可。Sheets 单行填写时优先使用单行值；选择图纸按钮可自动填默认 DWG。",5)
    fields(cfg,2,["参数","值（修改此列）","说明","实际属性标签","映射字段","说明"],[24,49,65,23,21,30])
    settings=[
        ("DEFAULT_DWG", "../samples/demo.dwg" if demo else "", "默认 DWG 文件。实务版留空，点“选择图纸”或填本地文件路径。"),
        ("PROJECT_DEFAULT","虚构示例项目" if demo else "", "项目名称；Sheets I列留空时采用此值"),
        ("REV_DEFAULT","R0" if demo else "", "版本；Sheets J列留空时采用此值"),
        ("DATE_DEFAULT","2026-12-27" if demo else "", "日期文本；Sheets K列留空时采用此值"),
        ("DESIGNER_DEFAULT","示例" if demo else "", "设计人；Sheets L列留空时采用此值"),
        ("PDF_DIR","output","PDF 保存目录；不覆盖同名文件"),
        ("BACKUP_DIR","backup","已保存 DWG 的独立备份目录"),
        ("PC3","AutoCAD PDF (General Documentation).pc3","实际安装的 AutoCAD PDF 设备"),
        ("CTB","","可选，设备对应打印样式"),
    ]
    for p in ("A1","A2","A3","A4"):
        settings.extend([(f"BLOCK_{p}",f"CLM_TITLE_{p}","内置横向图框；或已定义的自定义块名"),(f"MEDIA_{p}","","可选，横向规范纸张媒体名")])
    settings.append(("PREBUILT_BUTTONS","Y","预置按钮标记，不需修改"))
    tags=[(x,x,y) for x,y in (("PROJECT","项目名称"),("NUMBER","图号（必需）"),("TITLE","图名（必需）"),("SCALE","比例"),("PAPER","纸型"),("REV","版本"),("DATE","日期"),("DESIGNER","设计人"))]
    for r,(key,value,description) in enumerate(settings,3):
        cfg.write(r,0,key,body);cfg.write(r,1,value,cells[0]);cfg.write(r,2,description,body); cfg.set_row(r,30)
    for r,(tag,field,description) in enumerate(tags,3):
        cfg.write(r,3,tag,cells[1]);cfg.write(r,4,field,cells[1]);cfg.write(r,5,description,body)
    cfg.freeze_panes(3,1)
    banner(log,"处理日志","操作结果只保存在此工作簿；出图质量与是否保存 DWG 由人工确认。",4)
    fields(log,2,["时间","操作","行号","结果","详细信息"],[22,16,12,16,100]); log.freeze_panes(3,0)
    banner(help_ws,"快速使用  |  v0.2 开发预览","内置 VBA 及九个操作按钮；文件未签名，需符合企业宏安全要求；Windows 实机尚待验收。",4)
    for c,width in enumerate([25,24,24,24,24]): help_ws.set_column(c,c,width)
    instructions=[
        ("准备环境","Windows + 桌面 Excel + 支持 COM 的 AutoCAD（建议 2024+ 完整版）。请遵循单位宏安全政策，先用备份副本，勿关闭全局宏安全。"),
        ("01 选择图纸","启动 AutoCAD。选择图纸按钮填写 Config 默认DWG；打开图纸按钮只打开选中行指向的 DWG，若没有选中行则打开默认DWG。"),
        ("02 配置台账","在 Config 填一次项目名/版次/日期/设计人；Sheets 单行可覆盖。空白 DWG 路径使用 Config 默认文件。"),
        ("03 从已有 CAD 读取","按钮读取选中行或默认DWG的布局，并追加到台账；新行默认 N。只有已打开的明确目标文件会读取。"),
        ("04 创建图框","在 Sheets 填图号、图名、比例、纸型、布局名，必要时填写模型矩形（毫米）。选 Y 后预检，再点创建布局。"),
        ("05 批量更新","在 Config 或 Sheets 修改图框属性，勾选行，预检后点更新。更新只改属性；空白值保留现有值，选填字段输入 !CLEAR 可清空。"),
        ("06 分张 PDF","检查 CAD 布局与打印机设置后点击分张PDF，按行输出。合并可使用仓库的独立 PDF 脚本；不同版式需要人工核对。"),
        ("07 检查与保存","Q:S 列及 Log 记录结果。READY=预检通过，OK=操作未报错，ERROR/BLOCKED=需检查。图纸不会自动保存，核对后自行保存。"),
        ("演示版","打开 samples/demo.dxf，另存 demo.dwg 并打开。演示版默认文件为相邻 samples 目录下的 demo.dwg，示例行默认不选中。"),
        ("实务版","将实务版另存/复制到自己的项目文件夹，选择已备份真实 DWG。配置常用字段后填表，不需要再次导入或安装 VBA。"),
        ("重要边界","不自动覆盖已有布局、不自动保存。Windows Excel VBA 编译、COM 创建及 PDF 实机验证仍待完成；本工作簿仅开发预览。"),
    ]
    for r,(a,b) in enumerate(instructions,3):
        help_ws.write(r,0,a,emph);help_ws.merge_range(r,1,r,4,b,hint);help_ws.set_row(r,46)
    sheets.activate();book.close()

def make_macro_enabled(path:Path):
    """XlsxWriter creates xlsx main content type without an attached project.
    pyOpenVBA adds VBA but leaves that existing type; explicitly mark xlsm."""
    with tempfile.TemporaryDirectory(dir=path.parent) as tmp:
        q=Path(tmp)/"macro.xlsm"
        with zipfile.ZipFile(path) as src,zipfile.ZipFile(q,"w") as dst:
            for item in src.infolist():
                contents=src.read(item.filename)
                if item.filename=="[Content_Types].xml":
                    old=b"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"
                    new=b"application/vnd.ms-excel.sheet.macroEnabled.main+xml"
                    if contents.count(old)!=1:
                        raise RuntimeError("Unexpected workbook content type")
                    contents=contents.replace(old,new)
                dst.writestr(item,contents)
        os.replace(q,path)

def build_one(out:Path,demo:bool):
    out.parent.mkdir(parents=True,exist_ok=True)
    with tempfile.TemporaryDirectory(dir=out.parent) as d:
        tmp=Path(d)/"workbook.xlsm"
        excel_content(tmp,demo)
        make_macro_enabled(tmp)
        with ExcelFile(tmp) as workbook:
            if workbook.has_vba_project():
                raise RuntimeError("Expected fresh macro-free workbook")
            project=workbook.add_vba_project()
            project.add_module("CadLayoutManager",SOURCE.read_text(encoding="utf-8"))
            workbook.save()
            if workbook.validate():
                raise RuntimeError(f"VBA project validation errors: {workbook.validate()}")
        with zipfile.ZipFile(tmp) as z:
            if z.testzip() is not None or "xl/vbaProject.bin" not in z.namelist():
                raise RuntimeError("Invalid macro workbook")
            if b"application/vnd.ms-excel.sheet.macroEnabled.main+xml" not in z.read("[Content_Types].xml"):
                raise RuntimeError("Missing macro-enabled workbook type")
        os.replace(tmp,out)
    print(f"Generated {out.name} ({out.stat().st_size} bytes)")

if __name__=="__main__":
    build_one(WORKBOOKS/"CAD-Layout-Manager-实务版.xlsm",False)
    build_one(WORKBOOKS/"CAD-Layout-Manager-演示版.xlsm",True)
