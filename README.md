# CAD Layout Manager | CAD 图纸批量管理助手

**改一张 Excel 台账，统一更新几十上百张 CAD 图纸的图框信息，并按图纸顺序批量出 PDF。**

`v0.4.0 开发预览` · 原生 Excel VBA / AutoCAD COM · 中文操作界面

当各张图纸的图号、图名、比例、布局、视口和出图顺序需统一协调时，这个工具用一张 Excel 表管理一份或多份 DWG 的创建、维护和交付。如果团队已经使用 Xref 管理共用图框和表题栏，共用信息直接更新参照源 DWG 即可，本工具不应替代该工作流；也不会把现有 Xref 静默转换为普通块。

> **当前状态：** 两份工作簿已经预装完整 VBA、31 个中文按钮、示例、帮助页、发布核验表，22 项测试（包括独立 VBA 语法解析）通过。尚未在 Windows 桌面 Excel + AutoCAD 实机完成编译、打印和工程验收。请先使用图纸副本。未签名宏须符合企业安全政策。

## 下载

**无需编程、导入 BAS、安装 Python、配置 AI Agent 或第三方 PDF 工具。**

- [下载整个项目 ZIP](https://github.com/lamkan0210/cad-layout-manager/archive/refs/heads/main.zip)（解压后选择 workbooks 中的文件）
- [实务版工作簿](workbooks/CAD-Layout-Manager-实务版.xlsm)：复制进自己的项目目录，使用真实图纸的备份副本
- [演示版工作簿](workbooks/CAD-Layout-Manager-演示版.xlsm)：试用虚构图纸，点击「生成演示 DWG」由 AutoCAD 新建示例文件

建议环境：Windows 10/11、桌面 Excel 2021 或 Microsoft 365、AutoCAD 2024 或更新的支持 COM 和 AutoLISP 的完整版本。macOS、AutoCAD Web、在线 Excel 不适用；AutoCAD LT 尚未验证。

## 怎么用

1. 下载实务版，启动 AutoCAD。选择并打开真实 DWG 的**备份副本**。
2. Config 表填写项目名称、版本、日期、设计人，以及本单位图框和打印机设置。
3. Sheets 表填写图号、图纸名称、比例、纸型、布局名；或点击「读取 CAD」把已有布局导入台账。
4. 用 Y 选择需要处理的行，点「执行预检」，再点「创建布局」或「同步图纸」（名称、属性、图框、页面和受管视口联动）；只改标签则使用「更新图框」。
5. 点「创建视口」可连续点选完整模型图框的两个角，自动得到比例并锁定。核对 CAD 修改结果，**自行保存**。点「合并 PDF」跨多个 DWG 按台账顺序出一份 PDF；Publish 表逐页追踪、核验文件和原生发布日志。

项目用默认 DWG 或行级 DWG 路径。可以是一份 DWG 包含所有布局、多份 DWG 按专业分组，或每张图一份 DWG。

## 功能

| 工作场景 | 原生 VBA 功能 |
| --- | --- |
| 图纸清单 | 显式打开图纸、读取布局与属性、新建布局、生成布局名、按序编号及排序 |
| 项目变更 | 更新项目/图号/图名/版本/日期/设计人及可配置属性；默认共用值优先（导入旧行值不阻断统一更新），CB=ROW 保留明确例外；空白保留现有值，选填属性可明确清空 |
| 自有图框 | 外部 DWG 模板、已有块或内置 A1–A4 图框、自定义纸型、封面无图框、指定图层 |
| 图框换版 | 将新模板独立导入，再替换选中引用，保留其他引用、旧定义和同名属性值 |
| 视口 | 连续逐行点选完整图框两角，自动推导 1:N、WCS 居中锁定；保留 CONTENT 内区模式，显式接管人工视口 |
| 打印页面 | 指定 PC3 / CTB、已有命名页面设置、1:1 或图纸比例打印 |
| PDF | 分张 PDF、自定义命名、AutoCAD 原生多页 PUBLISH / DSD 跨 DWG 合并、每页清单与原生 CSV / PDF 结构核验，不依赖 Python |
| 属性管理 | 可自定义共用项、行级属性映射、添加/删除标签、生成 ATTDEF DXF |
| 维护 | 批量布局改名、页签排序、明确确认后删除选中布局、项目 TXT 导入、清空台账 |
| 验收 | VBA 自检、自动原生验收（在 Windows 新建合成 DWG）、逐行日志、验收清单及原创样例 |

详细说明：[使用指南](docs/USER-GUIDE.md) · [功能对照](docs/FEATURE-COMPARISON.md) · [Windows 验收清单](docs/ACCEPTANCE.md) · [测试报告](docs/TEST-REPORT.md)

## 文件安全

- 仅处理明确选择的 DWG、布局和行；新增布局拒绝覆盖已有名称。
- 执行写入前检查 CAD 目标和已保存状态，并单独复制备份。**现有 DWG 不自动保存、不关闭、不覆盖**；核对后自行保存。演示生成按钮仅另存新建的虚构 DWG 到独立目录。
- 删除/重载/更新明确确认。图框重载使用版本化定义，不全局 ATTSYNC、不清理用户已有定义或视口。
- 原生合并 PDF 输出在独立任务目录；SUBMITTED 表示等待命令标记；ERROR 明确失败；REVIEW 是证据不足；VERIFIED 要求文件头尾有效、所有预期页 CSV 成功且经典 PDF 根页数匹配。仍需视觉核对纸型、内容及比例。
- 无自动启动宏、远程网络接口、遥测或许可证服务器，也不修改 Excel 的宏安全策略。

**实务版和演示版均为独立实现的原生 VBA。** 最新增加整框比例自动计算、共用值优先、同步联动、原生发布核验；语法解析找到旧版保留字并已修正。 公开参考产品仅用于了解功能和用户流程，不复制其加密源码、授权机制或素材。本项目当前未实现试用收费机制。

## 开发

`src/CadLayoutManager.bas` 是 VBA 源码。Python 仅供开发者构建宏工作簿及执行跨平台文件检查；终端用户所有主要操作均在 Excel VBA / AutoCAD 完成。历史版 xlsx、v0.1 ZIP 和可选 PDF 合并脚本保留用于回归，非当前使用入口。

```bash
pip install -r requirements-dev.txt
python tools/build_workbooks.py
python -m unittest discover -s tests -v
```

原型参考：[Studio kivi 公开功能介绍](https://note.com/shinji_kivi/n/n489e70a0b64a)。原生接口依据 [AutoCAD ActiveX InsertBlock](https://help.autodesk.com/view/OARX/2025/ENU/?guid=GUID-17F86FDD-B7FC-4F43-9F16-B4958F73A66D)、[Autodesk DSD 数据](https://help.autodesk.com/view/OARX/2026/ENU/?guid=OARX-ManagedRefGuide-Autodesk_AutoCAD_PlottingServices_DsdData) 和 [AutoCAD -PUBLISH](https://help.autodesk.com/cloudhelp/2027/ENU/AutoCAD-Core/files/GUID-8FA15020-3D44-4ABC-9708-E5194D2A3EFB.htm) 等文档。AutoCAD 为 Autodesk 商标，本项目非 Autodesk 官方产品。
