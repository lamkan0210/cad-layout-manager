# CAD Layout Manager · 安装、配置与实机操作指南

> v0.1.0 开发预览：Excel 台账驱动 AutoCAD，面向设计院、地产工程管理和出图人员。独立原创实现，不包含第三方付费工具的源代码或素材。**Windows Excel + AutoCAD 实机功能尚未验收，请勿直接用于正式图纸。**

[返回项目首页](../README.md)

以下示例路径均相对于仓库根目录。

## 功能

| 功能 | 状态 |
|---|---|
| 选择行、文件路径/图号/布局名/比例/纸型/模型范围预检、重复检测 | 已编写，待 Windows VBA 验收 |
| 根据 Excel 台账创建新布局、内置 A1–A4 横向图框、可编辑属性 | 已编写，待 AutoCAD 验收 |
| 基于模型矩形和 1:N 比例创建并锁定视口（毫米模型空间） | 已编写，待 AutoCAD 验收 |
| 对已有图框按属性标签映射批量更新 | 已编写，待 AutoCAD 验收 |
| 读入已打开 DWG 的图纸布局与可映射图框属性（仅新增行） | 已编写，待 AutoCAD 验收 |
| 跨多 DWG 分张 PDF（现有布局需正确 PDF 打印配置） | 已编写，待 AutoCAD 验收 |
| 合并 PDF（单独可选脚本，手动指定顺序） | 已实现，见测试记录 |
| DWG 写入前备份、日志、错误状态；不自动保存 DWG、无联网 | 已编写，待 AutoCAD 验收 |
| 发布审批、自动图纸识别、BIM、飞书/BIP 集成 | 后续版本，不在 v0.1 |

## 使用前

- Windows 10/11、桌面版 Microsoft Excel（建议 2021/365）、支持 ActiveX/COM 的 AutoCAD（建议 2024+ 完整版）。
- Mac 版 AutoCAD、网页版 Excel、WSL/Linux 不支持本文使用的 Windows COM 接口。不是独立 AutoCAD 替代品。
- 不需要安装付费第三方工具；必须拥有合法的 AutoCAD 与 Excel 使用权限。
- 请阅读源码、遵循单位的宏安全政策。不要关闭全局宏安全、证书校验或修改注册表；必要时由 IT 签名或审查后仅在受控位置使用。没有自动启动、后台联网、许可证校验或外部账户权限。
- 第一次只使用虚构样例或独立备份。图纸中如含中文须保证 AutoCAD 的文字样式与字体支持。

## 马上开始（无 Python 安装）

1. 下载整个项目，解压到一个工作目录。打开 AutoCAD，并打开 `samples/demo.dxf`；另存为同目录 `demo.dwg`，保存后保持打开。这是通用 DXF 虚构示意图，不是施工图。
2. 打开 `CAD图纸台账.xlsx`，另存为同目录 **Excel 启用宏的工作簿（.xlsm）**，例如 `CAD-Layout-Manager.xlsm`。
3. 经源码审查、企业政策允许后，在 Excel 按 Alt+F11，选择当前工作簿 VBAProject，文件 → 导入文件，导入 `src/CadLayoutManager.bas`。调试 → 编译 VBAProject。保存。
4. Alt+F8 → `InstallButtons`（可选，生成五个入口按钮）；或直接用 Alt+F8 运行相应宏。
5. 打开 Sheets，两个样例默认 N，选择一行改成 Y。检查路径、比例、纸型、布局名。
6. 运行 `PreviewSelection`，查看 Q:S 状态和 Log；通过后运行 `CreateLayouts`，确认弹窗。
7. CAD 中检查新布局、标签和视口比例；确认后由你自己保存 DWG。状态 OK 只表示宏未报错，不是出图质量证明。
8. 修改 Excel 中图框字段，运行 `UpdateAttributes`（更新属性，不改布局名或视口比例）。再次审核，决定是否保存。
9. 运行 `ExportPDF` 生成分张 PDF。打开结果检查纸张、内容、比例、字体、裁边。PDF 同名自动递增，不覆盖。
10. `ImportLayouts` 可读取打开的 DWG，追加未登记的布局。未知图框仍需手工核实，不会擅自填猜测值；导入新行默认 N。

## 台账 / 模型范围

| 列 | 含义 |
|---|---|
| A | Y/1/TRUE/X 执行，其他值不执行；默认 N |
| B | 已存在、已打开的 DWG 绝对路径或相对工作簿路径 |
| C:D | 唯一图号、中文图名 |
| E:F | 1:N 比例，例如 1:100；A1–A4 横向 |
| G:H | 目标布局名；备注（不写入 DWG） |
| I:L | 项目、版本、日期文本、设计人 |
| M:P | 可选范围 X1/Y1/X2/Y2，模型单位毫米，需完整填写 |
| Q:S | 运行状态、说明、时间（宏自动填写） |

默认内置图框边界距离纸边 10mm，底部预留图签区域。施工/审图标准不是内置样板的目标，应换成企业批准图框。创建时已有同名布局会拒绝，不覆盖旧布局。默认不支持布局重命名或删除，避免误删。

## 自定义图框

在目标 DWG 中预先插入/定义企业批准的属性块，在 Config 里指定各纸型对应的块名（BLOCK_A1…BLOCK_A4），本程序按 (0,0) 插入，1:1 毫米，横向。确保块基点与纸张坐标匹配、可编辑属性中有图号和图名。Config D:E 可把企业标签映射到字段，如 `DRAW_NO → NUMBER`、`DRAW_NAME → TITLE`。其它语义字段：PROJECT、SCALE、PAPER、REV、DATE、DESIGNER。
现版本不自动导入外部图框 DWG，不修改已有块定义，不自动补生成企业版图框。已有布局属性更新要求对应块名且只有一个匹配。

PDF 打印机 PC3 默认使用 AutoCAD PDF (General Documentation).pc3，需实际安装。创建时选择匹配横向媒体并配置 1:1 布局打印；如果自动选择失败，可在 Config 中填设备对应的规范媒体名 MEDIA_A1…A4。实际打印边距、CTB/STB、字体和单位仍需要人工验证。已有布局 PDF 出图使用已设置的该设备，不强制改写页设置。

## 备份与失效保护

- 预检失败时整批不开始；修改前检查目标 CAD 文件已保存且不是只读，首次修改每个 DWG 时复制备份。
- 单行失败会记录错误并继续下一行。创建失败尝试回滚新布局；属性更新失败可能造成部分属性已改变。每行设置 Undo 标记，**没有事务保证**，请检查后再保存。若出现错误，可从备份副本恢复或在 CAD 撤销。
- 图纸文件不自动保存或关闭；导出 PDF 不覆盖同名结果。导出会暂时改变 BACKGROUNDPLOT 并尝试恢复。
- 当前只处理一个 Windows CAD 会话中已经打开的目标 DWG，不擅自打开或关闭所有文件。不使用原始生产图或客户信息测试。
- 本项目不上传图纸、不调用 AI 或联网地址。

## 可选：Windows 构建 xlsm / 合并 PDF

如 Excel 已允许受控 VBProject 自动化，可在 PowerShell 运行 `tools/build_xlsm.ps1`。会创建宏工作簿，不改全局安全设置。若权限拒绝，使用上述手动导入即可。生成的宏工作簿**尚未签名**，需由企业安全流程审查。

合并分张 PDF 可单独安装 pypdf（非主流程依赖）：
```powershell
python -m pip install pypdf
python tools/merge_pdf.py output/combined.pdf output/A-01.pdf output/A-02.pdf
```
按台账顺序明确指定文件；不覆盖、不猜顺序。此脚本不调用 CAD。

## 可复现开发/测试

```bash
python -m pip install -r requirements-dev.txt
python tools/build_template.py
python -m unittest discover -s tests -v
```

Linux 开发测试只验证 XLSX、DXF 样例、安全约束的源码静态检查以及 PDF 合并，不代表 VBA 编译或 COM 运行通过。Windows / AutoCAD 验收清单见 [验收清单](ACCEPTANCE.md)。参考接口为 Autodesk 官方 [Layout ActiveX](https://help.autodesk.com/cloudhelp/2024/ENU/AutoCAD-ActiveX-Reference/files/GUID-EFC848F1-26BE-4EFA-BC0E-11F874D73842.htm)。

## 下一版本

Windows 实机先验收 A3/A4 创建、中文属性、两种图纸比例和出图。如果核心稳定，再扩展图框导入、页设置批量更新、统一多页 PDF、版本差异、复核流程、飞书/BIP 与只读 AI 文档抽取。不默认授权对内部系统写回。

未实机测完之前，不承诺与商业工具完全等价。欢迎通过测试报告提出问题。
