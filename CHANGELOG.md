# 更新日志

## v1.5.0（2026-12-22 晚）
本轮调研见 RESEARCH.md「v1.5 轮」：ONLYOFFICE 9.3 正则函数/Solver/多页视图、
Stirling-PDF Crop/Remove Blank pages/页码表达式 2n-1、LibreOffice 26.2
拼写 Correct All/ODF 加密实验/性能、WPS/Word 不学广告会员。学优点落地：
- 表格正则公式三件套：REGEXTEST(文本,模式[,flags i/m/s])、
  REGEXEXTRACT(文本,模式[,捕获组]) 无匹配 #N/A、
  REGEXREPLACE(文本,模式,替换[,第几个]) 0 全替/n 第 n 个、替换串支持 $1/$&；
  pattern 超 500 字/非法正则/未知 flag 返回 #VALUE! 不崩
- PDF 裁剪 pdf-crop：四边 mm（可单边/只裁指定页），只改 cropbox 另存新文件，
  负边距/裁没整页报错
- PDF 去空白页 pdf-remove-blank：字数阈值（默认 5）+图片/批注判定，
  被删页可 --removed-out 另存核对，全空白报错不生成空 PDF；
  扫描件无文字层会被误判的风险在 README/CLI 明说
- 页码表达式：parse_pages 支持 odd/even/奇数页/偶数页/2n-1/2n，可混写，
  原 1,3,5-8 行为不变
- GUI：PDF 页加「裁剪 PDF 四边」「去空白页」按钮（去空白弹窗明说扫描件风险）
- 测试 41->46（新增正则/页码表达式/裁剪/去空白/CLI 5 个；带 pypdf 时
  40 过 6 跳，无 pypdf 时 34 过 12 跳）；自我使用见交付报告。
  短板：Solver/多页视图/拼写检查没做，裁剪无拖拽预览/自动去白边，
  去空白是文字层判定非像素检测

## v1.4.0（2026-12-22）
动手前先宽搜索（见 RESEARCH.md「v1.4 轮」）：LibreOffice/Collabora ODF 原生与
比较/修订、ONLYOFFICE 比较合并、WPS/Word 审阅窗格与页面设置、Pandoc 结构转换
与 --track-changes、odfpy 的重复行列/公式缓存坑、宏安全与 XXE/zip-slip 防护。
学优点落地（无广告无会员；宏诚实不做，只检测不执行）：
- ODF 真读写：odt 解析/导出（标题/列表/表格/行内格式/页面设置，mimetype 首条
  不压缩）、ods 解析/导出（重复行列展开、OpenFormula 公式+缓存值、类型真存）；
  docx↔odt、csv↔xlsx↔ods 互转，模板/邮件合并可出 odt，表格命令可开/存 ods
- 批量转换增强：多文件或目录、可递归保留子路径、失败隔离、汇总报告
  （md/json/txt）、输出重名加序号、绝不覆盖源文件、跳过符号链接
- 文档比较：段落级增/删/改（相似度+词级差异），跨格式，md/txt/json 报告
- 修订/批注清单：docx 修订+批注（含锚定原文）、odt/ods tracked-changes、
  xlsx/pptx/pdf 批注，按作者/类型汇总；只提取不接受/拒绝（如实）
- 页面设置/打印预览数据：纸张/方向/边距/字号/行距、每行字数/每页行数/估算
  页数、读文件已存设置；估算非渲染（如实）
- 安全：XML 拒绝 DOCTYPE/ENTITY（XXE/实体扩张）、zip-slip/zip 炸弹校验、
  输出路径防穿越；macro-scan 只检测宏部件不执行并说明替代
- GUI：文档页审阅分组（比较/修订批注/页面设置/宏检测）+导出 ODT、表格开/存
  ods、批量选文件夹递归+报告；深浅主题一致
- 测试 33->41（新增 ODF 往返/比较/审阅/批量目录/页面设置/安全/CLI 8 个；
  本机缺 pypdf/pptx/PyMuPDF 时 32 过 9 跳）；自我使用：临时文件走完
  odt/ods/docx/xlsx/csv 往返、目录批量+报告、比较、审阅、页面设置、宏检测，
  LibreOffice 真打开 odt/ods 转 PDF/docx/xlsx 并回读（公式 170 正确，
  修了 of: 命名空间未声明导致 LibreOffice 公式变 #VALUE! 的细节），
  GUI Xvfb 离屏构造验证新按钮。短板：ODF 单表/复杂样式图片图表不保留、
  比较只到段落级、打印页数为估算、宏不执行

## v1.3.0（2026-12-22）
动手前先宽搜索（见 RESEARCH.md「v1.3 轮」）：WPS 模板/邮件合并/富文本、
LibreOffice 25.2/25.8 重复记录与隐私、ONLYOFFICE PDF 表单制作填写分离、
福昕/万兴/PDF24 横评、Acrobat 表单拍平与真涂黑、Stirling-PDF OCR/flatten/
redact、GitHub 生态 pypdf forms/PyMuPDF bake/OCRmyPDF+chi_sim/python-pptx。
学优点落地（无广告无会员，诚实说明不是 WPS 全功能克隆）：
- 文档富文本排版：Markdown -> 真 docx 样式（标题/粗斜删下划线/链接/分级列表/
  任务清单/表格边框底纹对齐/引用/代码块/[TOC] 目录/页脚页码，标准库生成）；
  HTML 同步表格/任务/目录锚点；docx 回读保留标题/列表/粗斜体/md 表格
- 模板库 8 个（周报/会议纪要/报告/简历/通知/项目计划/请假/合同提纲）+
  {{占位符}} 填空；邮件合并（模板+CSV 每行一份）；文档体检（跳级/待填/重复行）
- PDF 表单：制作（文本/复选/下拉/列表、中文标签）/字段清单/填写/拍平
  （中文不乱码）；关键词真涂黑并验证文字层已删；OCR 可选引擎
  （ocr-status 体检/图片 OCR/扫描 PDF 加文字层，缺 Tesseract 明说安装方法）
- 演示：大纲生成 16:9 pptx（四主题/备注/页码/项目符号）、全稿替换/删页/
  重排/改备注；修大纲按文件名读错顺序旧 bug（改按放映顺序）
- 表格：二维交叉透视（行列总计）、去重/清洗/数据体检、美化 xlsx
  （表头样式/冻结/筛选/色阶）；转换新增 md->pptx、docx->html
- GUI：PDF 表单/涂黑/OCR 按钮、文档模板/体检/排版工具栏/Ctrl+S、
  表格透视/去重/体检/美化、演示大纲生成/全稿替换；打包补 collect pptx
- 测试 21->33（新增富文本/模板合并/表单涂黑/OCR 管线/透视/演示 12 个；
  无可选依赖时 24 过 9 跳）；自我使用：CLI 走完模板->docx->体检/目录、
  邮件合并、透视/去重/体检/美化、表单制作填写拍平、OCR 体检、大纲生成演示/
  替换/转换，LibreOffice 打开 docx/pptx/xlsx 转 PDF 目检排版，
  GUI Xvfb 离屏构造验证新按钮。OCR 真引擎本机未装，只用假引擎验证管线，
  真实识别率未实测（如实）

## v1.2.0（2026-12-22）
动手前先宽搜索（见 RESEARCH.md「v1.2 轮」）：WPS 官方/教程高频函数与图表选型、
LibreOffice Calc 500+ 函数/ONLYOFFICE xlsx 原生、免费表格横评、GitHub 生态
（openpyxl 只存公式不求值、formulas/xlcalculator 纯 Python 求值、XlsxWriter
公式+缓存值、openpyxl 原生图表坐标轴坑、Grist 分组汇总）。学优点落地：
- 自研标准库公式引擎（真求值）：四则/乘方/百分号/拼接/比较、区域/整列引用、
  50+ 高频函数（SUM/AVERAGE/COUNTIF/IF/VLOOKUP/XLOOKUP/INDEX+MATCH/
  SUMIFS/COUNTIFS/TEXTJOIN/IFERROR 等）、Excel 式错误值、循环引用检测 #CIRC!
- 公式+缓存值存 xlsx（WPS 打开有数、改输入重算）；读 xlsx 重算、
  不支持函数回退缓存值；xlsx→csv 导出求值结果；table 命令自动求值+公式体检
- 图表：柱状/条形/折线/饼图 PNG（中文/图例/数值标签/多系列/负数）+
  原生图表 xlsx（openpyxl，坐标轴 delete=False 修复显示）
- 数据整理：分组汇总（透视轻量版+总计行）、按列排序、按条件筛选
- GUI 表格页：公式栏求值、导出图表 PNG、分组汇总、按列排序、保存 xlsx；
  打开表格显示求值结果与公式体检
- 修细节：图表空分类名行号差一位；打包收集 pymupdf/openpyxl
- 测试 14→21（新增公式/图表分组 7 个）；自我使用：销售表 CLI 走完
  table/formula/calc/xlsx 往返/group/sort/filter/四种图表/chart-xlsx，
  目检柱状/折线图中文渲染；GUI Xvfb 离屏构造验证六页签新按钮（未真机）

## v1.1.0（2026-12-22）
第二轮前先宽搜索（见 RESEARCH.md「v1.1 轮」）：CSDN PDF 编辑横评
（Acrobat/万兴/福昕/WPS/奇安信）、EngiFree/Acres/SmashingApps 免费批注横评、
Stirling-PDF/Xournal++/Okular GitHub、pyHanko 证书签名与签名图片的区别、
国内签名盖章工具（去白底/骑缝/多页）。学优点落地：
- PDF 批注全家桶：便签（中文/作者）/高亮/下划线/删除线/波浪线/矩形框/椭圆/
  直线/文本框，标准批注 Acrobat/福昕/WPS 可打开改删；颜色/坐标校验人话报错
- 按词整词标记（高亮/下划线/删除线/波浪线，需 PyMuPDF，扫描件如实报找不到）
- 批注清单导出 md/txt/json、按页/按类型删除批注（学 Stirling remove annotations）
- 签名盖章：透明 PNG 叠加（SMask，原文仍可选中）、白纸去白底+裁边、
  最后一页/每页/指定页、五位置/精确坐标、宽度/不透明度；GUI 手写签名板
  （三色笔/撤销一笔/自动裁边/存本机复用）。明说：签名图片≠证书数字签名
- 修细节：页码叠加 Tm 写法不规范（MuPDF 读不出）已修正；PyMuPDF 新模块名兼容
- 测试 11→14（新增批注/按词标记/盖章手写 3 个；无依赖时 9 过 5 跳）；
  自我使用：CLI 走完合并→按词高亮→便签→红框→清单导出→去白底盖章→每页盖章→
  删高亮，渲染核对签名像素与批注类型。GUI 未真机（Xvfb 验证见 v1.2 轮）

## v1.0.0（2026-12-22）
首版。先宽搜索同类（网页榜单+GitHub，见 RESEARCH.md）再制作。
- PDF 工具箱：合并/拆分/提取/重排/删页/旋转/压缩/水印/加密/解密/页码/
  清元数据/提取文字/转图片/图片转 PDF/信息
- 文档：txt/md 编辑、查找替换、字数统计、docx 转 txt/md、导出 HTML/Word/PDF
- 表格：csv/xlsx 查看编辑、列统计（合计/平均/最大/最小）、csv↔xlsx
- 演示：pptx 大纲提取、图片幻灯播放
- 最近文件、批量格式转换、深/浅色界面、CLI 全命令
- docx/xlsx/pptx 标准库解析，无第三方依赖也能读；PDF 依赖缺失时人话提示
- 自我使用：临时文件走完合并拆分旋转水印加密解密重排删页页码、文档转换、
  表格统计、批量转换；Xvfb 离屏截图验证 GUI（修了 Listbox 主题崩溃、
  状态栏被挤掉两处）；11 个单元测试全过（无 pypdf 时 9 过 2 跳）
