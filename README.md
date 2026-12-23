# 小狗办公 puppy-office v1.5.0

无广告、无捆绑、无弹窗、无会员套路的办公工具箱。文件只在本机处理，不上传。
向 LibreOffice/Collabora / WPS / ONLYOFFICE / PDF24 / Stirling-PDF / Pandoc 学习优点后自研，
**不是 WPS 全功能克隆**（差距见文末路线图，每日加强逐步补齐）。

## 功能

### PDF 工具箱（全部免费、无水印）
合并、拆分（每页一个）、提取指定页、重排页面、删除指定页、旋转、压缩、
文字/图片水印、加密（加密码）、解密（去自己文件的密码，需原密码）、
加页码、清元数据、提取文字、PDF 转图片、图片转 PDF、PDF 信息（页数/尺寸/作者）。
- **裁剪（v1.5，学 Stirling-PDF Crop）**：四边按 mm 裁（可单边、可只裁指定页），
  只改 cropbox 显示框、内容流不动，另存新文件不覆盖源文件；边距为负或裁没整页会报错。
- **去空白页（v1.5，学 Stirling-PDF Remove Blank pages）**：非空白字数 ≤ 阈值
  （默认 5，可调小更保守）且无图片/批注的页算空白，被删页可另存一个 PDF 核对；
  全空白时报错不生成空 PDF。**⚠ 扫描件没有文字层会被判空白（整页图片页除外）**，
  扫描 PDF 请先 OCR 加文字层，或先看被删页另存文件再决定。
- **页码表达式（v1.5）**：凡填页码处除 `1,3,5-8` 外还支持 `odd`/`奇数页`、
  `even`/`偶数页`、`2n-1`（奇数页）、`2n`（偶数页），可混写如 `odd,2`。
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
  PRODUCT/SUMPRODUCT/TODAY/NOW、REGEXTEST/REGEXEXTRACT/REGEXREPLACE
  （v1.5 正则三件套，学 ONLYOFFICE 9.3：`REGEXTEST(文本,模式[,flags])` flags 支持
  i/m/s，`REGEXEXTRACT(文本,模式[,捕获组])` 无匹配 #N/A，
  `REGEXREPLACE(文本,模式,替换[,第几个])` 0=全替、n=只替第 n 个，替换串支持 $1/$&；
  非法正则/未知 flag/模式超 500 字返回 #VALUE! 不崩。Python re 语法，与 Excel/JS
  大体一致、细节有别）。错误值与 Excel 一致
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

### ODF / 文档比较 / 修订批注 / 页面设置（v1.4，LibreOffice 式）
- **ODF 基础真读写**：odt 读取（标题/段落/列表/表格，批注不混入正文）与导出
  （Markdown 结构→真 ODF 包：mimetype 首条不压缩、manifest、粗斜删下划线/
  链接/列表/任务/表格/引用/代码块、页面设置）；ods 读取（重复行/列压缩正确
  展开、尾部百万空行截断、公式 OpenFormula↔本机语法互转、缓存值回退）与导出
  （数字/布尔真类型、公式+缓存值、表头样式/列宽）。LibreOffice 打开互转已实测。
  诚实边界：单工作表、复杂样式/图片/图表/多表不保留，结构转换不是排版克隆。
- **文档比较**：段落级 diff（增/删/改，改带相似度与词级增删片段），可跨格式
  （docx vs odt/txt/md/pdf/表格/演示），输出 md/txt/json 报告，只报告不改原文件。
  格式/图片差异不在内，接受/拒绝修订请回 WPS/LibreOffice。
- **修订/批注清单**：docx（插入/删除/移动/格式修订 + 批注含锚定原文）、
  odt/ods（批注 + tracked-changes）、xlsx（批注/修订日志粗粒度）、pptx 幻灯批注、
  PDF 批注，统一汇总按作者/类型计数，导出 md/txt/json。只提取不接受/拒绝。
- **页面设置/打印预览数据**：纸张（A3/A4/A5/B5/Letter/Legal）/方向/边距/字号/
  行距校验，估算每行字数、每页行数、总页数，并读出文件里已存的页面设置
  （docx/odt/ods/xlsx）。诚实边界：字宽模型估算不是排版渲染，打印前请预览确认。
- **宏：诚实不做**。不执行 VBA/StarBasic/JavaScript 宏（不可信代码能读写文件、
  联网、调系统命令，LibreOffice/Collabora 默认也禁用/警告）；`macro-scan`
  只检测文件是否带宏部件并说明。替代：批量转换/邮件合并/公式/比较/体检等
  内置自动化；确需宏逻辑请在 LibreOffice/WPS 审查后手动运行或改写成本机脚本。
- **安全**：XML 解析拒绝 DOCTYPE/ENTITY（防 XXE/实体扩张），zip 条目校验防
  zip-slip/zip 炸弹（绝不 extractall），批量输出路径防穿越、跳过符号链接。

### 文件管理
最近文件（首页双击打开）、批量格式转换（多文件或目录、可递归保留子路径，
单个失败不影响其他，汇总报告 md/json/txt，输出已存在自动加序号、
绝不覆盖源文件）。
支持转换：docx↔odt、docx/odt→txt/md/html/pdf、txt/md→docx/odt/html/pdf/pptx、
csv↔xlsx↔ods、ods→txt、pptx→txt/md、pdf→txt、图片→pdf。

### 界面
六个页签（首页/PDF/文档/表格/演示/批量转换；文档页含审阅分组：比较/修订批注/
页面设置/宏检测，表格页可开/存 ods，批量页可选文件夹递归转换）、深色/浅色一键切换、
耗时操作后台线程不卡界面、报错说人话不崩溃。

## 用法
- 图形界面：`python puppy_office.py`（或双击打包成品）
- 命令行：`python puppy_office.py pdf-merge a.pdf b.pdf -o out.pdf`，
  `python puppy_office.py --help` 看全部命令（pdf-split/extract/reorder/delete/
  rotate/compress/watermark/encrypt/decrypt/pagenum/clean-meta/text/images、
  pdf-crop/pdf-remove-blank、
  pdf-annotate/pdf-markup-text/pdf-annotations/pdf-remove-annotations/pdf-sign、
  pdf-form-fields/pdf-form-create/pdf-form-fill/pdf-form-flatten/pdf-redact、
  ocr-status/pdf-ocr/image-ocr、templates/template/mail-merge/doc-lint/doc-toc、
  formula/calc/chart/chart-xlsx/group/sort/filter/pivot/dedupe/clean-table/
  profile/styled-xlsx、pptx-create/pptx-replace/pptx-delete/pptx-reorder/pptx-notes、
  images-pdf、doc-text、stats、table、outline、odf-info、compare、review、page-setup、macro-scan、convert、
  batch（目录/--recursive/--report）、recent、version）

v1.5 示例：
- `python puppy_office.py pdf-crop 扫描.pdf --margin 10 -o 裁剪.pdf`（单边用 --left/--right/--top/--bottom，只裁奇数页加 --pages odd）
- `python puppy_office.py pdf-remove-blank 报告.pdf --threshold 5 --removed-out 被删页.pdf`（⚠ 扫描件无文字层会被误判，先核对被删页）
- 表格公式：`=REGEXEXTRACT(A2,"\d+")`、`=REGEXTEST(A2,"^1[3-9]\d{9}$")`、`=REGEXREPLACE(A2,"\d+","#",2)`

v1.4 示例：
- `python puppy_office.py convert 报告.docx -o 报告.odt`（docx↔odt、csv↔ods 同理）
- `python puppy_office.py batch ./文档夹 --to .odt -o ./输出 --recursive --report ./输出/报告.md`
- `python puppy_office.py compare 旧版.docx 新版.odt -o 比较报告.md`
- `python puppy_office.py review 合同.docx`（修订/批注清单）
- `python puppy_office.py page-setup 报告.odt --paper A4 --orientation landscape --margin 15`
- `python puppy_office.py macro-scan 可疑文件.xlsm`（只检测不执行）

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
v1.4 ODF 读写/批量目录转换/文档比较/修订批注清单/页面设置（已完成，宏诚实不做）→
v1.5 正则公式三件套/PDF 裁剪/去空白页/页码表达式（已完成）→
v1.6 条件格式/数据验证与更多函数 → v2.0 所见即所得编辑探索。
