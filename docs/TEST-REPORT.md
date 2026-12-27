# v0.1.0 验证记录

2026-12-27，Linux / Python 3.12。执行 `python -m unittest discover -s tests -v`，5 项通过：
- 读取中文 XLSX 台账、表头、默认未选中、冻结窗格、数据验证和配置。
- 读取原创新建 DXF，验证毫米单位、两组模型范围及 1:100 视口适配尺寸。
- VBA 源文件入口、过程声明、无自动执行/联网/自动保存、备份及日志标记的静态检查。
- 合并两份不同页面尺寸 PDF，按指定顺序验证，拒绝覆盖已有文件。
- 拒绝重复、缺失的 PDF 输入，失败不生成目标文件。

未验证：Windows VBA 编译、COM 实际调用、Excel 宏工作簿生成、AutoCAD 创建布局/视口/属性/出图结果。GitHub CI 仅覆盖便携测试，不能替代实机验收。Windows 用户请按 ACCEPTANCE.md 实测。
