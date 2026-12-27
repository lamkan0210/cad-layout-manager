# CAD Layout Manager — 使用与开发指导

此仓库是公开的 Windows Excel + AutoCAD 自动化开发预览。普通使用者无需运行 Python、编写代码或导入 VBA。

## 帮设计人员使用

1. 核对当前电脑是否是 Windows，已安装桌面 Excel 与支持 COM 的 AutoCAD，确认版本和图纸副本路径。若无法控制实际 Windows 软件，直接说明不能完成真实 CAD 操作，不要用静态测试冒充实机结果。
2. 下载 workbooks/CAD-Layout-Manager-实务版.xlsm，复制到用户明确指定的项目目录。它已有宏和按钮。不要要求普通使用者另行导入 .bas。若环境禁止未签名宏，遵循企业安全审批；不全局开启宏、不关闭安全保护。
3. 启动 AutoCAD，选择用户明确提供的 DWG 备份副本。Config 填一次共用项目/版本/日期/设计人；Sheets 填或读取图纸清单（各行字段可以覆盖共用值）。不要上传用户真实图纸、日志或路径至公开仓库。
4. 先执行预检，展示要改哪些行、哪些字段和输出路径；取得用户确认后点击创建布局、更新图框或分张 PDF。查看日志、实机 CAD 和实际 PDF，不自动保存原图。
5. 遇到失败保留备份和截图；报告具体版本、步骤、错误和已验证结果。不能运行的功能列为未测。

## 开发与测试

- 源文件 src/CadLayoutManager.bas 为唯一 VBA 源码；修改后运行 python tools/build_workbooks.py 重建两份 .xlsm。
- python -m unittest discover -s tests -v 必须通过；它不等于 Windows VBA 编译与 COM 验收。
- 遵循 docs/ACCEPTANCE.md，保留不自动保存、显式选中、写前备份、无后台联网等约束。
- 核心 VBA 和示例为独立原创；不要复制第三方产品的付费源码。仅在审查批准后处理正式工作文件。
