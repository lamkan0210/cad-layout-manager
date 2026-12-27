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
    ("合并 PDF","PublishPDF"),("批量页面设置","ApplyPages"),("选取模型区域","PickModelRect"),("创建视口","CreateViewports"),
    ("布局排序","SortTabs"),("布局改名","RenameLayouts"),("重载图框","ReloadFrames"),("删除布局","DeleteLayouts"),("生成布局名","GenerateLayoutNames"),
    ("台账排序","SortRegister"),("清空台账","ResetRegister"),("导入项目资料","ImportProjectInfo"),("添加属性标签","AddAttributeTag"),
    ("移除属性标签","DeleteAttributeTag"),("生成属性 DXF","GenerateAttdefKit"),("生成演示 DWG","CreateDemoDWGs"),("VBA 自检","SelfTest"),("顺序编号","RenumberRegister"),
    ("同步图纸","SyncSelectedLayouts"),("接管视口","AdoptViewport"),("核验 PDF","VerifyPublish"),("原生自动验收","RunDemoAcceptance"),
]
COLS=["执行 Y/N","DWG 路径（可留空）","图号","图纸名称","比例","纸型","布局名称","备注",
      "项目名称","版本","日期","设计人","模型 X1","模型 Y1","模型 X2","模型 Y2","状态","处理说明","更新时间",
      "印刷比例模式","命名页面设置","自定义1","自定义2","自定义3","自定义4","自定义5","自定义6",
      "旧布局名称","实际图框块名","图框模式","顺序","受管视口句柄"]
WIDTHS=[12,28,14,23,11,10,22,20,23,12,17,15,13,13,13,13,15,46,22,18,24,17,17,17,17,17,17,24,28,13,10,20]

def excel_content(path:Path,demo:bool):
    book=xlsxwriter.Workbook(path,{"strings_to_formulas":False,"strings_to_urls":False})
    book.set_properties({"title":"CAD Layout Manager","subject":"CAD 图纸批量管理","author":"CAD Layout Manager","comments":"v0.4 preview; no real engineering drawings"})
    book.set_vba_name("ThisWorkbook")
    sheets=book.add_worksheet("Sheets"); cfg=book.add_worksheet("Config")
    log=book.add_worksheet("Log"); help_ws=book.add_worksheet("Help"); publish=book.add_worksheet("Publish")
    for i,ws in enumerate((sheets,cfg,log,help_ws,publish),1):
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
    banner(sheets,"CAD Layout Manager  |  "+("演示版" if demo else "实务版"),"01 选择/打开目标 DWG    02 填表或读取 CAD    03 选中行、预检    04 创建/同步/出图；确认前请备份。",31)
    sheets.set_row(2,105)
    fields(sheets,3,COLS,WIDTHS)
    for idx,(caption,macro) in enumerate(BUTTONS):
        sheets.insert_button(2,0,{"macro":macro,"caption":caption,"width":103,"height":27,"x_offset":5+(idx%9)*112,"y_offset":4+(idx//9)*31,
                                  "description":caption})
    for r in range(4,204):
        for c in range(32):
            if c in (16,17,28,31): f=result
            elif c==18: f=stamp
            elif c in (*range(12,16),30): f=numbers[r%2]
            else: f=cells[r%2]
            sheets.write_blank(r,c,None,f)
    for i,(label,width) in enumerate(zip(["矩形模式（FRAME/CONTENT）","共用值模式（PROJECT/ROW）","实际纸型（受管）"],[24,24,20]),78):
        sheets.set_column(i,i,width); sheets.write(3,i,label,header)
        for r in range(4,204): sheets.write_blank(r,i,None,cells[r%2] if i<80 else result)
    sheets.data_validation("CA5:CA10000",{"validate":"list","source":["FRAME","CONTENT"],"input_message":"FRAME 按完整图框自动推导比例；CONTENT 为内区"})
    sheets.data_validation("CB5:CB10000",{"validate":"list","source":["PROJECT","ROW"],"input_message":"PROJECT 共用配置优先；ROW 单行例外优先"})
    if demo:
        rows=[
            ["N","","A-01","一层平面图","1:100","A3","A-01_一层平面图","虚构示例","","","","",0,0,16000,10000],
            ["N","","A-02","第二示例视图","1:100","A4","A-02_第二示例","虚构示例","","","","",20000,0,32000,7000],
        ]
        for r,row in enumerate(rows,4):
            for c,value in enumerate(row):
                sheets.write(r,c,value,numbers[r%2] if isinstance(value,(int,float)) else cells[r%2])
    sheets.data_validation("A5:A10000",{"validate":"list","source":["Y","N"],"input_title":"是否执行","input_message":"仅 Y 行会被处理。","error_title":"请选择 Y 或 N","error_message":"仅允许 Y 或 N。"})
    book.define_name("CLM_PAPERS","=Config!$G$4:$G$103")
    sheets.data_validation("F5:F10000",{"validate":"list","source":"=CLM_PAPERS"})
    sheets.data_validation("T5:T10000",{"validate":"list","source":["PAPER","SCALED"],"input_message":"PAPER 图框1:1；SCALED 图框放大N倍并按1:N打印"})
    sheets.data_validation("AD5:AD10000",{"validate":"list","source":["FRAME","NONE"],"input_message":"NONE 不插入图框，可用于封面"})
    sheets.autofilter("A4:CC204")
    sheets.freeze_panes(4,2)
    sheets.set_selection("C5")
    sheets.conditional_format("Q5:Q10000",{"type":"text","criteria":"containing","value":"ERROR","format":book.add_format({"bg_color":"#FDE8E6","font_color":"#991B1B"})})
    sheets.conditional_format("Q5:Q10000",{"type":"cell","criteria":"equal to","value":'"OK"',"format":book.add_format({"bg_color":"#DEF3E6","font_color":"#12613D"})})
    banner(cfg,"项目及打印设置","共用值默认优先；CB=ROW 才以单行例外优先。G:M 可增补自定义纸型。",12)
    fields(cfg,2,["参数","值（修改此列）","说明","实际属性标签","映射字段","说明"],[24,49,65,23,21,30])
    settings=[
        ("DEFAULT_DWG", "../samples/demo.dwg" if demo else "", "默认 DWG 文件。实务版留空，点“选择图纸”或填本地文件路径。"),
        ("PROJECT_DEFAULT","虚构示例项目" if demo else "", "项目名称；PROJECT 模式共用值优先"),
        ("REV_DEFAULT","R0" if demo else "", "版本；PROJECT 模式共用值优先"),
        ("DATE_DEFAULT","2026-12-27" if demo else "", "日期；PROJECT 模式共用值优先"),
        ("DESIGNER_DEFAULT","示例" if demo else "", "设计人；PROJECT 模式共用值优先"),
        ("PDF_DIR","output","PDF 保存目录；不覆盖同名文件"),
        ("BACKUP_DIR","backup","已保存 DWG 的独立备份目录"),
        ("PC3","AutoCAD PDF (General Documentation).pc3","实际安装的 AutoCAD PDF 设备"),
        ("CTB","","可选，设备对应打印样式"),
    ]
    for p in ("A1","A2","A3","A4"):
        settings.extend([(f"BLOCK_{p}",f"CLM_TITLE_{p}","内置横向图框；或已定义的自定义块名"),(f"MEDIA_{p}","","可选，横向规范纸张媒体名")])
    for p in ("A1","A2","A3","A4"):
        settings.extend([(f"TEMPLATE_{p}","","自有、单位毫米、无外部参照的图框 DWG；优先使用此模板，分批独立导入"),
                         (f"PAGE_{p}","","可选，DWG 内已有的命名页面设置")])
    settings.extend([
        ("PRINT_MODE","PAPER","默认 PAPER 为图框1:1；SCALED 为图框放大N倍，按图纸比例打印"),
        ("PDF_PATTERN","{NUMBER}","单张PDF命名，支持 {NUMBER} / {TITLE} / {LAYOUT}"),
        ("PUBLISH_NAME","DrawingSet","合并 PDF 的文件名（不含扩展名）"),
        ("FRAME_LAYER","","图框指定图层；空白保持现状"),
        ("COMMON_MODE","PROJECT","共用项目值优先，空白才用行值；CB=ROW 可逐行例外"),
        ("LAYOUT_PATTERN","{NUMBER}_{TITLE}","同步图纸/生成布局名规则"),
        ("VIEWPORT_LAYER","CLM_VIEWPORT_NP","受管视口的非打印图层；已有同名图层必须非打印且未锁定"),
        ("DEMO_MODE","Y" if demo else "N","演示文件生成按钮仅在演示工作簿可用"),
        ("PREBUILT_BUTTONS","Y","预置按钮标记，不需修改"),
    ])
    tags=[(x,x,y) for x,y in (("PROJECT","项目名称"),("NUMBER","图号（必需）"),("TITLE","图名（必需）"),("SCALE","比例"),("PAPER","纸型"),("REV","版本"),("DATE","日期"),("DESIGNER","设计人"))]
    for r,(key,value,description) in enumerate(settings,3):
        cfg.write(r,0,key,body);cfg.write(r,1,value,cells[0]);cfg.write(r,2,description,body); cfg.set_row(r,30)
    assert len(settings)<=35, "Settings must end before common row 40"
    tags.extend([("CHECKER","CELL:B40","审核人"),("APPROVER","CELL:B41","批准人"),("DISCIPLINE","CELL:B42","专业")])
    tags.extend([(f"CUSTOM_{n}",f"COL:{col}",f"行自定义{n}") for n,col in enumerate(("V","W","X","Y","Z","AA"),1)])
    for r,(tag,field,description) in enumerate(tags,3):
        cfg.write(r,3,tag,cells[1]);cfg.write(r,4,field,cells[1]);cfg.write(r,5,description,body)
    for col,(label,width) in enumerate(zip(["纸型代码","宽 mm","高 mm","图框块（可选）","模板 DWG（可选）","媒体名（可选）","页面设置（可选）"],[15,12,12,25,40,35,25]),6):
        cfg.set_column(col,col,width)
        cfg.write(2,col,label,header)
    for row,(paper,width,height) in enumerate([("A1",841,594),("A2",594,420),("A3",420,297),("A4",297,210)],3):
        cfg.write(row,6,paper,cells[0]); cfg.write(row,7,width,numbers[0]); cfg.write(row,8,height,numbers[0])
    cfg.write(38,0,"自定义共用字段",header); cfg.write(38,1,"值（映射 CELL:B40 起）",header)
    for i,label in enumerate(("审核人","批准人","专业"),39):
        cfg.write(i,0,label,body); cfg.write_blank(i,1,None,cells[0])
    cfg.freeze_panes(3,1)
    banner(log,"处理日志","操作结果只保存在此工作簿；出图质量与是否保存 DWG 由人工确认。",4)
    fields(log,2,["时间","操作","行号","结果","详细信息"],[22,16,12,16,100]); log.freeze_panes(3,0)
    banner(publish,"原生 PDF 发布核验","每行对应一个发布页；核验 PDF 会读取命令返回标记、原生 CSV 和 PDF 页数（可解析时），不冒充成功。",10)
    fields(publish,2,["任务目录","提交时间","DSD 页标识","DWG","布局","PDF 路径","原生 CSV","命令返回标记","状态","核验依据","核验时间"],[42,22,23,36,24,42,30,30,17,70,22])
    publish.freeze_panes(3,3)
    banner(help_ws,"快速使用  |  v0.4 开发预览","内置 VBA 与中文操作按钮；文件未签名，需符合企业宏安全要求；Windows 实机尚待验收。",4)
    for c,width in enumerate([25,24,24,24,24]): help_ws.set_column(c,c,width)
    instructions=[
        ("准备环境","Windows + 桌面 Excel + 支持 COM 的 AutoCAD（建议 2024+ 完整版）。请遵循单位宏安全政策，先用备份副本，勿关闭全局宏安全。"),
        ("01 选择图纸","启动 AutoCAD。选择图纸按钮填写 Config 默认DWG；打开图纸按钮只打开选中行指向的 DWG，若没有选中行则打开默认DWG。"),
        ("02 配置台账","在 Config 填一次项目名/版次/日期/设计人，共用值优先，CB=ROW 是单图例外。空白 DWG 使用 Config 默认路径。"),
        ("03 从已有 CAD 读取","按钮读取选中行或默认DWG的布局，并追加到台账；新行默认 N。只有已打开的明确目标文件会读取。"),
        ("04 创建图框","在 Sheets 填图号、图名、比例、纸型、布局名，必要时填写模型矩形（毫米）。选 Y 后预检，再点创建布局。"),
        ("05 批量同步","改 Config 共用值或行字段，选 Y 点同步图纸，联动布局名、图框尺寸、属性、页面及受管视口。仅改标签可点更新图框。"),
        ("06 PDF 出图","分张 PDF 按命名规则输出；合并 PDF 调用 AutoCAD 原生 -PUBLISH，跨 DWG 按台账行序。合并前自行保存所选 DWG；Publish 表记录逐页状态；核验 PDF 校验命令标记、CSV 及可解析的页数。SUBMITTED/REVIEW 不等于成功。"),
        ("07 选取视口","多行选择后点创建视口，选择连续两点取框或使用存量 M:P。自动算完整图框比例、WCS 居中、锁定。已有人工视口用接管视口。"),
        ("08 图框与页面","在 Config 设 BLOCK/TEMPLATE、PAGE、FRAME_LAYER。AD=NONE 不插图框；重载仅替换选中引用，旧定义保留。命名页面设置保持原参数。"),
        ("09 自定义属性","配置实际标签 → 标准字段、COL:V～COL:AA（或 AG～BZ 扩展列）或 CELL:B40 起；添加标签按钮登记共用值，生成属性 DXF 后将 ATTDEF 贴到自有模板。"),
        ("10 维护台账","点顺序编号或在 AE 填顺序，台账排序按 AE 排整行，布局排序按当前台账行顺序排序所选页签。AB 填旧名称，G 填新名称，布局改名。删除布局须明确确认；清空台账不碰 CAD。"),
        ("11 检查与保存","Q:S 列及 Log 记录结果。READY=预检通过，OK=操作未报错，ERROR/BLOCKED=需检查。图纸不会自动保存，核对后自行保存。"),
        ("演示版","启动 AutoCAD，点生成演示 DWG，在独立目录生成两份虚构 DWG 和四份原创模板 DWG。也可手动打开 samples/demo.dxf 并另存；示例行默认不选中。"),
        ("实务版","将实务版另存/复制到自己的项目文件夹，选择已备份真实 DWG。配置常用字段后填表，不需要再次导入或安装 VBA。"),
        ("重要边界","不自动覆盖已有布局、不自动保存现有 DWG。Windows Excel VBA 编译、COM 创建及 PDF 实机验证仍待完成；本工作簿仅开发预览。"),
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
