# CAD Layout Manager · 使用指南（v0.2 开发预览）

[返回项目首页](../README.md)

## 不需要安装 VBA，直接使用

1. 下载 [实务版.xlsm](../workbooks/CAD-Layout-Manager-实务版.xlsm)，复制到自己的项目工作目录。
2. 启动支持 COM 的 Windows AutoCAD。打开工作簿，按单位的宏安全政策审查代码及未签名文件；仅在批准后启用这个文件的宏。不要关闭全局宏安全、禁用证书校验、设置整个下载目录为不受控可信位置或修改注册表。
3. 点 **选择图纸** 选择一份本地 DWG（建议先复制正式图纸），点 **打开图纸**。有多份 DWG 时，在 Sheets 的 B 列填各自路径，选择相应行后打开。工作簿、CAD 均需在 Windows 桌面环境运行。
4. 切换 Config，填写共用的项目名称、版本、日期、设计人。打开 Sheets，录入图纸清单，或者点击 **读取 CAD** 读取已打开的指定 DWG 的已有布局及可映射属性。
5. 在需要执行的行 A 列选择 Y（全选/取消全选按钮亦可）。点 **执行预检**，处理日志中 ERROR 或 BLOCKED 行。确认后再点击 **创建布局 / 更新图框 / 分张 PDF**。
6. 核对 AutoCAD 内的实际图框、属性、比例、视口内容、出图页尺寸、中文字体和裁边，再决定保存；宏不会自动保存 DWG。

## 三个实际场景

### 场景 A：已有图纸，统一改项目名、版本和日期

选择目标 DWG，打开并读取布局信息。对于没有映射的自定义图框，先配置块名及标签。修改 Config 中公用值；若 Sheets 行中已有具体值，请清空该单元格以继承公用值，或直接填写新值（行值优先）。选择要更新的行，预检、更新图框，再核对保存。

### 场景 B：一个项目有很多图纸，需要创建成套图框

在 Sheets 每行录入图号、图名、比例（例如 1:100）、纸型（A1–A4 横向）和唯一布局名。默认 DWG 可在 Config 设置，也可逐行指定 B 列。需要按矩形定位模型内容时填写 M:P 的 X1/Y1/X2/Y2（模型单位毫米）。核对范围能否装入所选纸型，预检后创建布局。同名布局拒绝覆盖。

### 场景 C：多个 DWG 批量出 PDF

指定已打开的 DWG 和布局，检查布局使用了 Config 设定的 PDF 设备，选择要出图的行，然后点“分张 PDF”。输出到 PDF_DIR，默认工作簿目录下 output，不覆盖同名 PDF。

要合并为单个文件，使用可选脚本（主功能不依赖 Python）：

    python -m pip install pypdf
    python tools/merge_pdf.py output/combined.pdf output/A-01.pdf output/A-02.pdf

输入顺序就是输出页序，不猜测图纸顺序。已有文件不覆盖。

## 按钮说明

| 按钮 | 行为 |
|---|---|
| 选择图纸 | 选择单个本地 DWG，填入 Config 默认路径 |
| 打开图纸 | 打开选中行指定的 DWG，未选中时打开默认 DWG；运行前须已启动 AutoCAD |
| 读取 CAD | 仅从明确指定、已打开的 DWG 追加新布局，不覆盖已有台账行 |
| 全选 / 取消全选 | 对已有有效图号和图名的行设 Y / 对已标记行设 N |
| 执行预检 | 检查路径、图号、图名、布局名、纸型、比例、范围及重复，不连接 CAD 或改图 |
| 创建布局 | 按行创建新布局及图框；不会覆盖同名布局 |
| 更新图框 | 仅更新匹配图框的可编辑属性，不改变模型、布局名、已有视口比例 |
| 分张 PDF | 输出已有正确打印配置的布局，每张一个 PDF |

## 台账及设置

| Sheets 列 | 含义 |
|---|---|
| A | Y/1/TRUE/X 执行，其余不执行；空白实务版不默认选中 |
| B | DWG 文件路径；留空则引用 Config DEFAULT_DWG |
| C:D | 唯一图号、中文图名 |
| E:F | 1:N 比例，A1/A2/A3/A4（横向） |
| G:H | 目标布局名；备注不写入 DWG |
| I:L | 项目、版次、日期文本、设计人；行值覆盖 Config 共用值 |
| M:P | 可选完整模型矩形 X1/Y1/X2/Y2（毫米） |
| Q:S | 宏记录状态、说明及时间 |

- 更新时，选填字段在行和共用设置中均为空就保留已有图框值。需清空某个选填属性，在行填 !CLEAR。图号、图名、比例、纸型不能清空。
- 如工作簿放在云盘，使用已本地同步的路径，不使用网页 URL。
- 使用相对路径时以工作簿文件夹为基准。图纸至少有一份本地可写备份；不要对原图或单位未批准路径进行操作。
- PDF_DIR、BACKUP_DIR 默认 output、backup；父目录需存在。
- PC3 默认 AutoCAD PDF (General Documentation).pc3，按实际电脑安装情况调整。MEDIA_A1…A4 可指定横向纸张的 CanonicalMediaName；CTB 可选。已存在布局的 PDF 输出需使用正确配置的 PDF 设备。

## 自定义图框及视口

目标 DWG 需预先有企业批准的自定义属性块。在 Config 的 BLOCK_A1…BLOCK_A4 填块名，默认横向毫米坐标，(0,0) 插入 1:1。配置 D:E 中的实际标签映射，如 DRAW_NO → NUMBER，DRAW_NAME → TITLE。可映射 PROJECT、NUMBER、TITLE、SCALE、PAPER、REV、DATE、DESIGNER；图号和图名是必需的。工具不会导入外部图框 DWG 或自动更改已有块定义。内置图框并非国家施工图标准，正式使用必须选择企业批准的图框及打印配置。

可选模型矩形应是毫米坐标，不能超出指定比例和纸张对应的视口范围。代码通过 AutoCAD COM 创建和锁定视口，仍须实机确认显示范围及比例。

## 演示版

下载 [整个项目](https://github.com/lamkan0210/cad-layout-manager/archive/refs/heads/main.zip)，打开 AutoCAD，将 samples/demo.dxf 另存为 samples/demo.dwg。然后打开 workbooks/CAD-Layout-Manager-演示版.xlsm；示例台账为 A3、A4 两行虚构图纸，默认 N，先选择一行再操作。独立实务版是空白的，不包含示例数据。

## 备份及错误处理

- 选中行数据预检失败会阻止整批开始。写入前要求目标 DWG 已保存且可写，首次修改前复制原文件至 backup，日志记录路径。
- 创建失败尝试删除刚创建的布局；属性更新途中出错可能已改变部分属性。此处不是事务保证，出现错误先停止保存，可使用 Undo 或独立备份恢复。
- 同一行重新创建已存在的布局时会报错。导出同名 PDF 自动增加序号，不覆盖。
- READY=预检通过，OK=该行操作未报错，REVIEW=读取后待完善，ERROR/BLOCKED=失败或被阻止。OK 并非实际出图质量保证。
- 文件和工具不主动访问网络、没有 AI API 和自动执行宏；目录、图纸和日志留在本地。共享文件时须遵守单位数据安全约定。

## 开发、宏打包及验证

实务版与演示版使用 [pyOpenVBA](https://github.com/WilliamSmithEdward/pyOpenVBA) 和 [XlsxWriter](https://github.com/jmcnamara/XlsxWriter) 从项目自有 VBA 源文件构建；生成文件未签名。Python 代码只用于开发者重建、测试和可选 PDF 合并，不是 Excel 操作依赖。

    python -m pip install -r requirements-dev.txt
    python tools/build_workbooks.py
    python -m unittest discover -s tests -v

如果企业需要由 Excel 本身编译及签名后分发，可用 Windows 的 VBA 编辑器打开预装工作簿，调试→编译 VBAProject，再由 IT 执行签名与审批。旧版无宏模板和 tools/build_xlsm.ps1 保留为开发兼容入口，不是新版普通用户所需步骤。

详见 [实机验收清单](ACCEPTANCE.md)。二进制打包检查不代表真实 Excel/VBA 或 AutoCAD COM 已运行成功。
