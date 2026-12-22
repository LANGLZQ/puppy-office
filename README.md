# 小狗办公 puppy-office v1.3.0

无广告、无捆绑、无弹窗、无会员套路的办公工具箱。文件只在本机处理，不上传。
向 WPS / LibreOffice / ONLYOFFICE / PDF24 / Stirling-PDF 学习优点后自研，
**不是 WPS 全功能克隆**（差距见文末路线图，每日加强逐步补齐）。

## 功能

### PDF 工具箱（全部免费、无水印）
合并、拆分（每页一个）、提取指定页、重排页面、删除指定页、旋转、压缩、
文字/图片水印、加密（加密码）、解密（去自己文件的密码，需原密码）、
加页码、清元数据、提取文字、PDF 转图片、图片转 PDF、PDF 信息（页数/尺寸/作者）。
- PDF 转图片：装有 PyMuPDF（打包版自带）时整页渲染；没有时提取内嵌图片并明说。
- 文字水印暂只支持英文/数字，中文请用图片水印。
- 压缩对已压缩/图片型 PDF 效果有限，会如实报省了多少。

### PDF 批注与签名（v1.1 新增）
- 批注：便签（中文内容/作者）、高亮、下划线、删除线、波浪线、矩形框（红框）、
  椭圆、直线、文本框——标准 PDF 批注，Acrobat/福昕/WPS 打开都能看、能改能删。
- 按词标记：输入关键词整词高亮/下划线/删除线（需 PyMuPDF 定位文字，打包版自带；
  扫描件没有文字层会如实报找不到）。
- 批注清单：列出全部批注并导出 md/txt/json 审阅汇总；按页/按类型删除批注。
- 签名盖章：手写签名板（蓝/黑/红笔、撤销一笔、自动裁边、签名存本机可复用）、
  签名/印章图片盖章（透明叠加、原文仍可选中、白纸拍照去白底、最后一页/每页/
  指定页同位置、五种位置或精确坐标、宽度/不透明度可调）。
- **诚实边界：这是签名图片，不是带证书的数字签名**（没有 PKCS#12 证书、
  不防篡改、对方要求证书签名时请用对方指定服务）；文本框批注暂只支持英文/数字，
  中文请用便签；批注坐标为 PDF 点、左下角原点（GUI 便签/按词高亮不用管坐标）。

### 文档（v1.3 富文本排版/模板/邮件合并）
txt/md 编辑（打开/编辑/保存/查找替换/字数统计/撤销、排版工具栏插入标记、
Ctrl+S 保存）、docx 读取转 txt/md/html（标题/列表/粗斜体/表格，标准库解析）、
导出 HTML / Word(.docx) / PDF。
- **富文本 docx**：Markdown 结构导出真排版——大标题/多级标题样式、粗斜删下划线、
  超链接、项目/编号列表（分级）、任务清单、表格（边框+表头底纹+对齐）、引用、
  代码块、分隔线、`[TOC]` 静态目录、页脚页码、文档属性。标准库生成，
  WPS/Word/LibreOffice 打开即有排版。HTML 导出同步支持表格/任务列表/目录锚点。
- **模板库（本地 8 个，无会员）**：周报/会议纪要/工作报告/简历/通知/项目计划/
  请假申请/合同提纲（仅格式参考非法律建议），`{{占位符}}` 填空、日期自动填、
  没填的会提醒。数量远少于 WPS 的 10 万+，如实说明。
- **邮件合并**：模板 + CSV 数据，每行生成一份 docx/html/md/txt（按姓名命名）。
- **文档体检**：标题跳级、待填占位、连续重复行、超长段落、行尾空格。
- 诚实边界：结构化排版不是所见即所得编辑器；导出的 PDF 是文字渲染成图片页
  （中文不乱码，代价是文字不可选）；静态目录无页码。

### 表格（v1.2 公式与图表）
csv/xlsx 读取查看（xlsx 标准库解析）、简单编辑保存 CSV（带 BOM，Excel 不乱码）、
每列自动统计：非空数、求和、平均、最大、最小。csv ↔ xlsx 互转。
- **公式引擎（自研、标准库、真求值）**：格里写 `=SUM(B2:B5)` 打开自动算；
  支持四则/乘方/百分号/拼接/比较、区域与整列引用、循环引用检测；
  50+ 高频函数：SUM/AVERAGE/COUNT/COUNTA/MAX/MIN/MEDIAN/STDEV/ROUND/ABS/
  SQRT/POWER/MOD、IF/IFERROR/IFNA/AND/OR/NOT、SUMIF/COUNTIF/AVERAGEIF/
  SUMIFS/COUNTIFS/AVERAGEIFS（条件支持 `">=60"`、通配符）、VLOOKUP/XLOOKUP/
  INDEX/MATCH、CONCAT/TEXTJOIN/LEFT/RIGHT/MID/LEN/UPPER/LOWER/TRIM/VALUE/
  TEXT/FIND/SEARCH/SUBSTITUTE、ISNUMBER/ISTEXT/ISERROR、LARGE/SMALL/
  PRODUCT/SUMPRODUCT/TODAY/NOW。错误值与 Excel 一致
  （#DIV/0!/#VALUE!/#N/A/#REF!/#NAME?，循环引用报 #CIRC! 并指出单元格）。
- **公式+缓存值存 xlsx**：导出的 xlsx 里公式是真公式并带算好的缓存值，
  WPS/Excel 打开立刻有数、改输入能重算；读 xlsx 时公式重算，
  算不出的函数回退文件里的缓存值，不装懂。xlsx 转 csv 导出求值结果。
- **图表**：柱状/条形/折线/饼图导出 PNG（中文标题/图例/数值标签/网格线，
  多系列、负数、长分类名竖排）；或生成带**原生图表**的 xlsx
  （WPS/Excel 里可编辑、随数据变，需 openpyxl，打包版自带）。
- **数据整理**：分组汇总（透视表轻量版：按列分组求和/平均/计数/最大/最小+总计）、
  按列排序（数值/文本自动判断）、按条件筛选（=/!=/>/>=/</<=/包含）。
- 诚实边界：单工作表（跨表引用明说不支持）、不支持数组/动态数组公式、
  日期按文本处理（TODAY 返回日期文本）、函数 50+ 个远少于 WPS/Calc 的 500+；
  GUI 表格页显示求值结果（公式原文用 CLI `table --formulas` 看）。

### PDF 表单/涂黑/OCR（v1.3 新增）
- **表单**：制作可填写 PDF 表单（文本/复选/下拉/列表、中文标签、自动分页）、
  字段清单、按字段名填写、拍平（值变页面文字、字段删除、对方不能再改，
  中文拍平不乱码）。未知字段报错并列出现有字段，不静默失败。
- **真涂黑**：按关键词从内容流真删除（不是画黑框），删完提取文字验证已消失。
  只删文字层命中的词，扫描图片里的字删不掉。
- **OCR（可选引擎）**：`ocr-status` 体检、图片 OCR、扫描 PDF 加可搜索文字层
  （已有文字层页自动跳过）。需用户安装免费开源 Tesseract + 中文语言包
  chi_sim（本地识别不上传）；没装会明说安装方法，不假装能识别。
  识别率取决于清晰度，结果务必人工核对。

### 表格增强（v1.3）
二维交叉透视（行维度×列维度+行列总计，平均总计按原始值算）、去重（整行/按列）、
数据清洗（去空格/删空行空列）、数据体检（类型/空值/唯一/重复/范围/高频值）、
美化 xlsx 导出（表头样式/斑马纹/冻结首行/自动筛选/列宽/数值色阶，
写求值后的值，要公式版用 calc 导出）。

### 演示（v1.3 生成与编辑）
pptx 每页文字大纲提取（按放映顺序，转 txt/md）、图片幻灯播放（点击/空格翻页）、
**大纲一键生成 16:9 演示**（`#` 标题/`##` 分页/`-` 要点分级/`>` 演讲备注，
蓝/深色/绿/橙四主题、页码）、全稿查找替换（保留格式）、删页、重排、改备注。
诚实边界：无动画/切换/母版编辑/智能排版，主题远少于 WPS。

### 文件管理
最近文件（首页双击打开）、批量格式转换（单个失败不影响其他，逐条报告）。
支持转换：docx→txt/md/html、txt/md→docx/html/pdf/pptx、csv↔xlsx、pptx→txt/md、
pdf→txt、图片→pdf。

### 界面
六个页签（首页/PDF/文档/表格/演示/批量转换）、深色/浅色一键切换、状态栏醒目提示、
耗时操作后台线程不卡界面、报错说人话不崩溃。

## 用法
- 图形界面：`python puppy_office.py`（或双击打包成品）
- 命令行：`python puppy_office.py pdf-merge a.pdf b.pdf -o out.pdf`，
  `python puppy_office.py --help` 看全部命令（pdf-split/extract/reorder/delete/
  rotate/compress/watermark/encrypt/decrypt/pagenum/clean-meta/text/images、
  pdf-annotate/pdf-markup-text/pdf-annotations/pdf-remove-annotations/pdf-sign、
  pdf-form-fields/pdf-form-create/pdf-form-fill/pdf-form-flatten/pdf-redact、
  ocr-status/pdf-ocr/image-ocr、templates/template/mail-merge/doc-lint/doc-toc、
  formula/calc/chart/chart-xlsx/group/sort/filter/pivot/dedupe/clean-table/
  profile/styled-xlsx、pptx-create/pptx-replace/pptx-delete/pptx-reorder/pptx-notes、
  images-pdf、doc-text、stats、table、outline、convert、batch、recent、version）

## 依赖
核心文档/表格/演示解析只用 Python 标准库。PDF 页级操作需 pypdf，
图片/PDF 生成需 Pillow，PDF 整页转图需 PyMuPDF；缺失时给出安装提示，
打包版（GitHub Actions 三平台）已自带。`pip install -r requirements.txt`

## 与 WPS 的差距（诚实清单，后续路线）
还没有：所见即所得的 Word/Excel/PPT 排版编辑（拖拽排版/字体段落面板）、
完整透视表（拖拽多维/切片器/计算字段）、500+ 函数与动态数组、PDF 原文改字/
证书数字签名、OCR 内置引擎（现为可选 Tesseract，需自装）、云文档与多人协作、
10 万级模板库（现有 8 个）、AI 写作、宏/VBA、数据库、绘图、演示动画与母版。
每日加强按此路线逐步补：
v1.1 PDF 批注与签名图片（已完成）→ v1.2 表格公式与图表（已完成）→
v1.3 富文本排版/模板/邮件合并+PDF 表单涂黑 OCR+演示生成+交叉透视（已完成）→
v1.4 条件格式/数据验证与更多函数 → v2.0 所见即所得编辑探索。
