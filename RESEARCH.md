# 同类宽搜索记录（2026-12-22）

用户要求：做任何东西先搜索学习，网上很火的软件多搜（100+），再去 GitHub 搜。
本轮来源（榜单本身覆盖上百项目，逐个打开核对了代表作）：
- 网页榜单/横评：osssoftware 开源 Office 替代 12 强、opensourcedex 办公套件
  23 个项目（合计 98K stars）、opensourcepicks 10 强、enlisted 目录
  （2704 个开源工具/119 个生产力类）、exedepot/softreco/frontiernow 免费套件横评、
  WPS 官网在线文档对比（金山/石墨/腾讯/飞书/钉钉）、CSDN PDF 编辑横评
  （Acrobat/万兴/福昕/WPS/奇安信）、CSDN Acrobat 平替与离线转换全家桶
- GitHub 生态：Stirling-PDF（99.4k stars，50+ PDF 工具）、PDFsam、PDF Arranger、
  qpdf、OCRmyPDF、pdfcpu、BentoPDF、ONLYOFFICE Docs/Desktop（7.2k/6k）、
  LibreOffice（4.8k，年提交 1.1 万）、Collabora、Etherpad（19k）、
  MarkText（64k）、Joplin（57k）、Logseq（45k）、Obsidian/Typora 生态、
  awesome-markdown-editors 列表

## 学到的优点 → 落地
- WPS：一个窗口装下文档/表格/演示/PDF、最近文件、批量工具 → 六页签+最近+批量转换；
  不学广告弹窗会员（PDF 编辑/转换/AI 在 WPS 要付费，我们免费）
- LibreOffice：免费离线无账号、跨平台、命令行批量转换 → CLI 全命令、本地处理
- ONLYOFFICE：OOXML 原生兼容、标签页 → docx/xlsx/pptx 直读直写
- PDF24/Stirling-PDF：工具箱式一站式、本地处理不上传、页码/重排/删页/清元数据/
  水印/加密全免费 → PDF 工具箱 16 项
- PDFsam：页级操作专注可靠 → 提取/重排/删页/拆分
- 福昕/万兴：Office 式界面好上手；不学"点进去引导升级套餐"的弹窗
- 飞书/石墨/腾讯文档：协作与 AI 是趋势 → 列入路线图（本地版先不做云协作）
- Typora/MarkText/Obsidian：Markdown 本地文件、导出 HTML/PDF → 文档页

## 没学/做不到（如实）
云协作、AI 写作、OCR、PDF 原文编辑、富文本排版引擎、公式/透视表/图表——
多年积累，一轮做不完，见 README 路线图。

## v1.1 轮（2026-12-22，PDF 批注与签名）
来源：CSDN 2026 PDF 编辑横评（Acrobat Pro/万兴 PDF 专家/福昕/WPS PDF 专业版/
奇安信：轻量批注=注释/高亮/画线/便签，中度=改字/页操作/水印页码，重度=表单/OCR；
福昕点进去引导升级套餐、WPS PDF 能力塞进超级会员——不学）；EngiFree 免费 PDF
编辑 10 强（PDF24 全免费无限制、PDFgear 高亮/下划线/删除线/评论/文本框/形状/
手绘、Stirling 批注/签名/删批注、Okular 批注+数字签名）；Acres 免费批注 10 工具
横评（Acrobat Reader 高亮/便签/删除线/手绘、福昕、Edge、PDF24 在线批注但
无批注清单导出）；TrendsWheel 开源横评（Stirling/Xournal++ 手写批注/Okular
PKCS#12 签名）；GitHub：Stirling-PDF（Add/Generate/Write signatures、Remove
annotations、证书签名、签名图片存 customFiles 复用、可 flatten）、Xournal++
（高亮/下划线/删除线、形状、导出 PDF 拍平）、Okular（高亮/下划线/波浪线/
删除线/文本框/便签/预定义图章）；pypdf 官方文档 annotations 模块与
stamp/watermark overlay；pyHanko 生态文章（签名图片 vs PKCS#7 证书签名：
前者不防篡改、后者需 .p12 证书）；国内签名盖章工具（手写板三色/粗细/撤销、
上传签名去白底裁边、日期、当前页/所有页/指定页、骑缝章、本地不上传、
明说图片签名无证书）。
学到→落地：批注九件套标准批注（便签中文/作者）；按词整词标记（Acrobat/PDFgear
划词）；批注清单导出 md/txt/json（补 PDF24 缺口）；按类型删批注（Stirling）；
透明签名叠加+去白底+多页同位置（国内工具/Stirling）；手写板三色撤销裁边存复用；
诚实区分签名图片与证书数字签名（pyHanko 文章）。
没做（如实）：证书数字签名（需用户证书+pyHanko 依赖，列后续）、批注回复线程/
协作同步、拖拽定位（GUI 先用默认位置/关键词，CLI 给精确坐标）、真骑缝切片
（每页同位置整章代替并明说）、表单填写。

## v1.2 轮（2026-12-22，表格公式与图表）
来源：WPS 官方教程（公式五件套 SUM/AVERAGE/COUNTIF/IF/VLOOKUP 覆盖大半、
透视汇总、图表选型：趋势折线/比大小柱状/占比饼图且分类别超 6 类）；
WPS 表格学习路径（高频二三十函数四类：求和统计/条件统计 SUMIF(S) COUNTIF(S)/
查找 XLOOKUP VLOOKUP INDEX+MATCH/逻辑文本日期 IF IFERROR TEXTJOIN；
相对/绝对引用；条件格式）；免费表格横评（LibreOffice Calc 500+ 函数/透视/
图表/条件格式/离线无账号，ONLYOFFICE xlsx 原生/450+ 函数，WPS 中文生态
但广告会员，Google Sheets 协作）；CSDN LibreOffice vs OnlyOffice 对比；
GitHub/生态：openpyxl 官方文档（只存公式、never evaluates、data_only 读缓存）、
formulas 包（依赖图纯 Python 求值、不支持函数抛错不猜）、xlcalculator
（函数清单）、XlsxWriter（write_formula 带缓存值、原生图表）、openpyxl 图表
文档与实测文章（Bar/Line/Pie、Reference titles_from_data、坐标轴 delete=False
否则 Excel 藏轴）、Grist grist-core（summary table 分组求和计数=透视轻量版、
图表 widget）；Excel 错误值排查（#DIV/0!/#VALUE!/#N/A/#REF!/#NAME? 对号入座、
循环引用、IFERROR 别滥用掩盖错误）。
学到→落地：自研标准库公式引擎覆盖高频 50+ 函数（不引 formulas 重依赖）；
Excel 式错误值+循环检测；公式+缓存值写 xlsx、读时重算+缓存回退；
图表四件套 PNG（选型/中文/数值标签）+ openpyxl 原生图表 xlsx；
Grist 式分组汇总+排序+筛选；列规格认表头名/字母/序号。
没做（如实）：500+ 函数、动态数组/LET/LAMBDA、跨表引用、完整透视拖拽/
切片器、条件格式、数据验证、冻结窗格/打印设置、日期序列值体系、宏。

## v1.3 轮（2026-12-22，富文本排版/模板/PDF 表单涂黑 OCR/演示生成/交叉透视）
来源（本轮实搜，逐家抽优点）：
- WPS（官网/功能页/模板生态文章）：一个窗口装下文字表格演示 PDF、富文本样式/
  目录/页眉页脚/批注修订/邮件合并、10 万+ 模板（简历/合同/周报/PPT/财务）、
  PDF 直接编辑/OCR/签名；不学广告弹窗会员（PDF 编辑/OCR/AI 付费、模板会员）。
- LibreOffice 25.2/25.8（Document Foundation 博客/9to5linux）：免费离线无账号、
  隐私（清除个人信息）、Writer 修订/导航、Calc 处理重复记录/函数向导/透视保护、
  Impress 模板、PDF 2.0 导出、只读 Viewer 模式。
- ONLYOFFICE（官网 form-creator/API 文档/G2 材料）：OOXML 原生、PDF 表单制作与
  填写分离（文本/下拉/复选/单选/必填/占位提示）、DOCX 转可填写 PDF、400+ 函数、
  透视/切片器/迷你图、PDF 涂黑/批注/图章。
- 福昕/万兴/PDF24（CSDN 2026 横评两篇）：福昕稳定/打开快/OCR 约 93% 但会员机制
  复杂、批量与高级 OCR 另购；万兴轻量清爽/OCR 约 94% 但复杂表格还原弱；PDF24
  完全免费无广告不限量、合并拆分压缩扎实，但无文档编辑/OCR 弱；三家都不学
  订阅引导弹窗。
- Acrobat（Adobe 无障碍/表单文档、WPS OCR 表单文章、flatten 指南）：Prepare Form
  自动/手动建字段、填表后 flatten 拍平不可改、真涂黑删内容流（画黑框不算）、
  Scan&OCR 增强扫描、证书签名；OCR 与表单冲突时先备份再拍平。
- Stirling-PDF（GitHub README/自托管指南）：50+ 本地工具、OCR(Tesseract)/
  flatten 表单批注/auto-redact/删批注/清元数据/流水线；不学 Docker 重部署。
- GitHub/生态：pypdf 官方 forms 文档（get_fields/update_page_form_field_values/
  flatten+remove Widget、auto_regenerate 坑、NeedAppearances 中文外观坑）、
  PyMuPDF redaction/bake（apply_redactions 真删、bake 拍平中文不乱码）、
  OCRmyPDF/Tesseract（chi_sim+eng 语言包、--skip-text 跳过已有文字层、sidecar）、
  python-docx/python-pptx 样式与版式（Heading/Table Grid/16:9/备注）、
  openpyxl 样式/冻结/筛选/色阶。
学到→落地：Markdown 结构化富文本 docx（样式/编号/表格底纹/链接/页脚页码/[TOC]）、
8 个本地模板+占位符+邮件合并、文档体检；PDF 表单制作/字段清单/填写/拍平、
关键词真涂黑并验证、OCR 可选引擎（体检/图片 OCR/扫描 PDF 加文字层，缺引擎明说
安装方法）；大纲生成 16:9 演示（4 主题/备注/页码）+全稿替换/删页/重排/改备注；
二维交叉透视（行列总计、平均总计按原始值）、去重/清洗/数据体检、美化 xlsx
（表头样式/冻结/筛选/色阶）；修 pptx 大纲按文件名读错顺序的旧 bug（改放映顺序）。
没做（如实）：所见即所得排版编辑、WPS 10 万模板库与云协作/AI、PDF 原文改字、
证书数字签名、OCR 内置引擎（需用户装 Tesseract，本机未装未实测真实识别率，
只用假引擎验证管线）、完整透视拖拽/切片器、演示动画/母版、宏。

## v1.4 轮（2026-12-22，ODF/批量目录转换/文档比较/修订批注/页面设置/宏政策）
来源（本轮实搜网络+GitHub 生态，逐家抽优点）：
- LibreOffice（官网/横评/headless 批量转换实战文、GitHub LibreOffice/core 镜像
  介绍）：ODF 原生（odt/ods/odp，公开标准、zip+xml 可脚本解析）、Writer 修订/
  批注/文档比较、页面设置（纸张/边距/方向，A4 vs Letter 错位是常见坑）、
  `soffice --headless --convert-to` 批量转换（输出到独立目录保护源文件、
  逐文件核对数量）、宏安全（StarBasic/Python 宏、默认警告、只运行可信宏）。
  抽：ODF 当一等格式真读写、批量转换不覆盖源+汇总核对、比较/审阅/页面设置
  三件套、宏默认不信任。落地：odt/ods 标准库解析导出、batch 目录递归+报告、
  compare/review/page-setup、macro-scan 只检测。
- Collabora Online（官网/发布文）：LibreOffice 引擎上云、ODF 原生、并排文档
  比较（增绿删红、作者时间）、修订显示/隐藏与查看分离、宏默认禁用
  （enable_macros_execution=false）。抽：比较要标清增删与作者、宏默认关。
  落地：比较报告增/删/改分开标+词级差异，审阅清单带作者/时间，宏不执行。
- ONLYOFFICE（官网帮助中心比较/合并、横评）：OOXML 原生、ODF 导入转换后编辑
  （有损风险提示）、文档 Compare（字符/词级设置、逐条接受拒绝）与 Combine
  （合并修订）的区别、批注/修订/版本历史。抽：比较与合并是两件事、跨格式
  转换要提示有损。落地：只做比较报告不做合并接受（README 明说），ODF 转换
  明说单表/复杂样式不保留。
- WPS / Microsoft Word（WPS 修订对比专题、Word 审阅/页面设置资料）：审阅选项卡
  修订（谁改了什么）与批注（讨论了什么）分开、审阅窗格汇总、比较不改原文件
  新建带标记副本、页面设置分组（边距/方向/纸张同处）、打印预览先看再打。
  抽：修订批注分开汇总、比较不改原件、页面设置集中校验。落地：review 分
  comments/revisions+按作者类型计数，compare 只读，page-setup 集中校验+估算。
  不学广告弹窗会员。
- Pandoc（官网/横评/GitHub 生态）：结构转换（docx/odt/md/html）、
  --track-changes=accept/reject/all 显式决定审阅层去留（默认 accept 会静默
  丢批注是坑）、转换保结构不保版式细节。抽：审阅层不能静默丢、结构转换要
  明说有损。落地：odt 正文不混批注但 review 单独提取，转换短板写进 README。
- odfpy / ODF 格式资料（GitHub eea/odfpy、ODS 格式详解）：mimetype 首条不压缩、
  content/styles/meta/manifest 分工、重复行列压缩（忽略错位、盲展开爆内存、
  尾部百万空行）、office:value-type 类型系统、OpenFormula `of:=SUM([.B2:.B5])`
  公式+缓存值双存、of: 命名空间须声明。抽：包规范与三个坑。落地：自写标准库
  实现（不引 odfpy 依赖、不抄代码），重复行列截尾展开、公式互转+缓存回退；
  LibreOffice 实测抓到 of: 未声明导致公式 #VALUE! 并已修。
- 安全资料（XXE/zip-slip/实体扩张防护文）：Office/ODF 是 zip+xml，DOCTYPE/
  ENTITY 是 XXE 与十亿笑声入口，extractall 是 zip-slip 入口，defusedxml 思路
  是拒绝 DTD。落地：标准库自写校验（拒 DOCTYPE/ENTITY、条目名/规模校验、
  绝不 extractall、输出 _safe_join 防穿越、批量跳过符号链接）。
学到→落地汇总：ODF odt/ods 真读写往返（与 docx/xlsx/csv 互转）、批量目录
递归转换（失败隔离/汇总报告/不覆盖源）、段落级文档比较（增删改+词级差异）、
修订批注提取汇总（docx/odt/ods/xlsx/pptx/pdf）、页面设置/打印预览数据
（纸张边距方向+页数估算+读已存设置）、宏只检测不执行+替代说明、GUI 同步入口。
没做（如实）：宏执行（VBA/StarBasic/JS 都不跑，安全原因+替代见 README）、
比较后的合并/逐条接受拒绝、ODF 多工作表/图片/图表/复杂样式保真、odp 演示、
打印真渲染预览（只有数据估算）、所见即所得编辑、云协作。

## v1.5 轮（2026-12-22 晚，正则公式/PDF 裁剪/去空白页/页码表达式）
本轮调研由主助手已做，逐家列（不学广告会员）：
- ONLYOFFICE 9.3（omgubuntu 2026-02 发布文
  https://www.omgubuntu.co.uk/2026/02/onlyoffice-9-3-desktop-editors-released ）：
  表格新增 REGEXTEST/REGEXREPLACE/REGEXEXTRACT 正则函数（与 Excel 同名同义：
  测是否匹配/提取匹配或捕获组/按正则替换）、Solver 求解器、多页视图。
  抽：正则三件套是高频文本清洗刚需（提取手机号/订单号、校验格式、批量替换），
  且纯函数好落地。落地：自写标准库 re 实现三函数注册进公式引擎，
  pattern 长度上限+非法正则 #VALUE!+flags i/m/s 未知报错，防崩防滥用；
  Solver/多页视图本轮没做（如实，列后续）。
- Stirling-PDF（官方文档 Page Operations
  https://docs.stirlingpdf.com/Tools/Guides/Page-Operations/ ）：
  Crop PDF 按边距裁剪、Remove Blank pages 去空白页并可单独导出被删页供核对、
  页码表达式 2n-1 表示奇数页（2n 偶数页）。抽：裁剪只改显示框可恢复、
  删页前能核对被删内容、奇偶页表达式省手写长串页码。落地：pdf_crop
  （mm 边距/单边/指定页/cropbox/校验不裁没整页/不覆盖源）、
  pdf_remove_blank_pages（文字字数阈值+图片 XObject+批注判定、
  removed_out 另存被删页、全空白报错不生成空 PDF、扫描件误判风险明说）、
  parse_pages 支持 odd/even/奇数页/偶数页/2n-1/2n 混写。
- LibreOffice 26.2（9to5linux 发布文
  https://9to5linux.com/libreoffice-26-2-open-source-office-suite-officially-released-this-is-whats-new ）：
  拼写检查 Correct All（一次修正全部同类错误）、ODF 加密实验、性能优化。
  抽：批量修正同类问题、加密与性能是持续方向。本轮没直接落地拼写检查
  （无词典资源、中文拼写更难，如实列后续）；ODF 已有读写，加密实验性
  功能不跟进冒险。
- WPS / Microsoft Word：审阅/页面设置等 v1.4 已学；不学广告弹窗会员套路，
  正则函数在 Excel 是新版付费生态功能、WPS 跟进中，我们免费给。
学到→落地汇总：正则公式三件套、PDF 裁剪、PDF 去空白页（被删页可核对）、
页码表达式 odd/even/2n-1/2n，CLI pdf-crop/pdf-remove-blank + GUI PDF 页按钮。
没做（如实）：Solver 求解器、多页视图、拼写检查 Correct All、ODF 加密、
裁剪的拖拽预览/自动去白边检测、去空白的像素级空白检测（现为文字层+图片判定，
扫描件误判风险已明说）。
