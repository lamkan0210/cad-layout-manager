# CAD Layout Manager — 使用与开发指导

本公开仓库是 Windows Excel VBA + AutoCAD COM 开发预览。普通用户无需运行 Python、编写代码、安装 AI Agent 或导入 VBA。

1. 核对是否是 Windows、桌面 Excel 与支持 COM/AutoLISP 的 AutoCAD，确认版本和图纸副本路径。若无法控制实际 Windows 软件，直接说明不能完成真实 CAD 操作，不将静态测试冒充实机结果。
2. 下载 workbooks/CAD-Layout-Manager-实务版.xlsm，复制到用户指定的项目目录；已有宏和 31 个按钮。工作簿未签名，遵循企业宏安全规定。不全局启用宏或关闭安全保护。
3. 先启动 CAD。明确选择真实 DWG 的备份副本、Config 及 Sheets 数据；只处理选中或明确指定的目标。未经授权不得上传实际工程图纸、日志或本地路径到公开仓库。
4. 先预检，查看实际目标、变更字段、图框及输出路径；取得确认后点击相应按钮。已有 DWG 不自动保存；核对后人工保存。合并 PDF 必须先人工保存，SUBMITTED 或 REVIEW 不等于成功；VERIFIED 需实际输出证据，仍应核对 PDF 页数、顺序与视觉效果。
5. 遇到失败保留备份和日志，报告具体版本、步骤、错误、结果。未执行的项目列为未测。

## 开发与测试

- src/CadLayoutManager.bas 是唯一 VBA 源代码；修改后运行 python tools/build_workbooks.py 重新生成两份宏工作簿。
- python -m unittest discover -s tests -v 必须通过。Windows 实机应先 VBE 编译、运行 VBA 自检，再用全新演示版的原生自动验收在独立合成 DWG 上运行，按 docs/ACCEPTANCE.md 检查实际效果。
- 保护已保存 DWG 备份、不自动保存、显式选中及不覆盖结果，保留 Xref，不自动解组或清理工程内容；禁止自动启动、后台联网、未经授权处理生产文件。
- 不破解或复制第三方付费或受保护的源码、资产、授权机制；功能根据公开说明与 Autodesk API 独立实现。没有真实测试证据，不宣称生产可用。
