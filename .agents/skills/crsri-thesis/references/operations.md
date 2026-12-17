# 从材料到成品

## 仅供 AI 执行

所有命令和技术处理都由你在已获准的环境中执行。不得转发给作者让其代办。收到 ZIP 时先检查条目，拒绝绝对路径、目录穿越、链接、重复项或异常膨胀，自行解压到全新空目录。含 SHA256SUMS.json 的交付包需要核对文件摘要。收到本地项目目录时直接读取，禁止覆盖用户已有文件。使用工作区可写的独立任务目录，不让作者选择技术路径。来稿与附件按用户授权访问。

仓库源码和离线包均含 2026 年院版资源。取得 GitHub 仓库后直接走下方源码安装流程。仅当本地已提供完整离线引擎时，在项目根目录使用以下 PowerShell。命令中的路径是示例。

~~~powershell
$tool = (Resolve-Path -LiteralPath '.\engine\crsri.exe').Path
& $tool guide
& $tool --json doctor --word
& $tool --json rules
~~~

若无预装引擎，先查本地 dist 中同版带有 SHA256SUMS.json 的交付目录，核对后沿用。也可查项目根目录的 pyproject.toml，使用同版本源码私有环境。具备 wheelhouse 时在 Windows x64 用现有 Python 3.12 运行 install_local.py --word，自动离线安装到项目 runtime，随后用 runtime/Scripts/crsri.exe。机器没有对应命令名时依次查 Python 启动器、已登记的解释器和允许的独立运行环境。若没有离线包且已有联网安装授权，可按以下方式准备隔离环境。预装引擎正常时无需执行这些安装步骤。

~~~powershell
python3.12 -m venv .venv
.\.venv\Scripts\python.exe -m pip install .
$tool = (Resolve-Path -LiteralPath '.\.venv\Scripts\crsri.exe').Path
& $tool guide
& $tool --json doctor --word
& $tool --json rules
~~~

确认本次实际运行的引擎通过学院资源检查。若失败，检查引擎来源，在新目录从同版可信仓库或已核验的同版完整包重新安装，再运行 doctor --word。不得跳过校验或向作者索要模板。import-template 仅用于维护时从已核准的原件重新提取资源。

自行检查能否读取实际附件、执行 Word 自动化和查看 PDF 页面图。缺少 Word 时先寻找当前已获准的 Windows 后端，无可用后端则仅清点或按需用 --docx-only 制作未更新域的预览。不能执行程序时，基于已获准的材料自行完成能够完成的工作，并向作者准确说明交付物受限之处。不能让作者代办技术操作，不能擅自外传材料。涉密材料只能在获准环境处理。

## 清点与决定

作者提供私有重建材料时，你直接运行 resume $case $archive，使用新任务目录和作者给的 ZIP 文件路径。引擎在落盘前核对版本、来源、成员和指纹。查看学位、用途、题名、原稿及决定摘要，确认是作者本次要继续的那篇。合法包也有可能被误交，文件指纹无法证明作者身份。支持符合相同规则的 0.9.0 私有包，遇到 migration_note 要根据说明重新清点和制作。复用仍适用的决定，不能沿用旧目检。若已有当前版本任务，可直接在原任务续做。

只有作者明确学位和用途后才可以 init。学位为 master 或 doctor，用途为 layout、anonymous、defense、archive。重复使用原任务无需 init。其他用途或学位另建目录。将附件登记到副本中，不打开原始 Word 执行活动内容。示例选项仅为展示语法。

~~~powershell
$case = 'D:\论文任务\本次排版'
& $tool --json init $case --degree master --purpose layout
& $tool --json add $case 'D:\来稿\原稿.docx'
& $tool --json brief $case
~~~

add 可分批多次执行。--role candidate 表示多选一的候选主稿，part 表示参与排序的分稿，attachment 表示未定用途附件，reference 表示仅存档比对。作者提供的完整单页 PDF、PNG 或 JPEG 可指定 declaration 或 authorization。policy 指匿名依据。用 role 更正来源用途。

brief 会更新私有的 AI制作工作单.json 与 inventory.json。前者提供选择、上下文和已确认字段，后者列出源文件结构、非空对象、未入正文的内容及原因、绑定和变更。带 key 的记录可用 answer，options 的左侧是允许值。无 key 时定位到字段、材料或结构。不要凭空答复。

~~~powershell
& $tool --json role $case $sid part
& $tool --json excerpt $case $uid --radius 3
& $tool --json answer $case $key $value
& $tool --json amend $case $key
& $tool --json structure $case $uid h2
& $tool --json fields
& $tool --json meta $case --file $confirmedJson
& $tool --json brief $case
~~~

- 来源标识 sid 和原文对象标识 uid 是不同的键。用 brief 的 sources、inventory 的 structure 取得，不能将新章号当作原文位置。
- order 问题的值是全部选中来源标识按顺序用英文逗号拼接的字符串。修订处理 accept、reject 或 hold 必须由作者确认。批注处理 omit 只去除副本里的批注。清点新版本后只答复当前有效问题。
- 对同名文件依据 source_id、对象位置与上下文辨别。换稿、改动分稿顺序、重新选择修订或撤回复印权限后，运行 brief 核对受影响的决定。不可沿用已撤销或已失效的选择。
- 若方括号可能是数据区间或文献，核对原文和相邻语句，未确定时保留。表格优先按合并组边界拆分。若单一首列合并组预计超过一页，向作者说明对应行号和组名。作者明确允许续页重列同一组名时，按 table.group 问题选择 repeat，保持记录行不重不漏。选择 keep 则原样保留，若无法排下仅作预览。无法独立重复的表头、超高单行及其他特殊合并不能强拆。
- 表格首行不一定是表头。结合原稿中的标注、单位、编号和前后记录核对。遇到 table.header 的首行选择时，有明确依据就按原稿登记，仍有歧义才向作者说明表名、首行内容和两种选择的影响。第一行是数据用 data，整行均为栏目且需在跨页时重复用 header。确认前保留原始行，不能擅自删掉或重复首条记录。
- structure 仅用于已明确的栏目更正。允许值见对应对象 options，例如 chapter、h2、p、appendix、auto。重制旧栏目会改变原文呈现，使用 layout 或更正栏目标记前要核实原段用途。疑似正文不可当旧版式排除。底稿中英文摘要和关键词保持原语言。
- fields 列出键值、选项。meta --file 接受 UTF-8 JSON 对象，值都是字符串，只放作者明确提供的字段。也可用 --set '键=值'。多导师姓名和职称用分号配对，英文单独提供。没有正式英文资料不翻译。保密、复印、公布、提交、答辩、授予和签署分别核实。调整字段后重新清点。
- 密级要由作者明确确认。若作者已明确答复“无”或“无密级”，在 secret 中记录原答复，两者在模板中均填“无”。“未定密”“未告知”和空白均不能推定为无密级。保密与复印权限无关。旧稿有解密年份但本轮明确无密级时，核实该年份的处理，不能自行删除或套用。
- 署名、签字、样例和授权未确认时保留待办。附图、附件或截图公式没有可靠对应关系，给出文件、原始位置和所需的兼容副本，不能自行补画或用 OCR 猜数据。
- 作者给了原始图片且稿内有明确的缺图题注时，先把 PNG 或 JPEG 作为 attachment 登记，核实作者给的对应关系。执行 picture $case $sid $captionUid --reason '实际依据'。不能覆盖已有插图。撤回用 picture $case $sid undo --reason '实际依据'。先解决缺图再询问同号指向，重新清点并核对图件指纹、图题位置和清单。仅因找不到原图不能将引用登记为普通文字。若图题其实是正文，按原文及确认依据用 structure 更正后重新清点。

## 匿名适用范围

读取实际匿名规定，核实名称、年份、条款与适用范围，询问作者是否确认，先用 --role policy 登记依据，再用 policy $case $policyJson。文件是如下结构的 JSON，不能照抄例值。

~~~json
{"source":"已登记的依据标识","basis":"文件名、年度、条款及适用对象","confirmed":true,"omit":[],"terms":[]}
~~~

omit 仅列已确认需要移除的栏目。identity 清空作者、学号、导师、培养单位等字段。committee 清空委员会。cover 去掉封面和书脊，titlepages 去掉中英文题名页。signatures 去掉声明和授权。acknowledgments、results、biography、back 分别去掉致谢、成果、简历和封底。terms 填作者和正式要求指定的额外检查词，包括别名、英文名和机构名。院徽、学位授予单位和偶数页院名不会随 identity 自动删除。若规则要求另行遮盖正文、引文、图内身份或院名，先查找获准的现成匿名材料和适用条款，只在对话中核对范围及作者已有材料。无法保真处理时只交带风险说明的内部预览。不要要求作者自行编辑、打码、转格式或生成副本，不得替作者改写原文。

## 运行

~~~powershell
& $tool --json build $case
& $tool --json verify $case
& $tool --json review $case
~~~

每轮输出保存在 builds 的新目录中。也可用具体构建目录访问旧轮次。--json 放在子命令之前。PowerShell 直接查看命令返回后的 $LASTEXITCODE。退出码 0 仅代表本次命令执行成功，1 表示运行或核查异常，2 常见于待确认的前置问题、未执行的检查或参数错误。必须同时查阅 status、blocked、pending_count、failed、checks 与实测页面。仅运行 verify 比较的是现有产物和证据，不能替代制作阶段的材料核对。

只使用当前任务的最新构建登记目检。按 [逐页与终核流程](review.md) 核对原稿、逐页图和匿名范围，记录本版 final 后再执行 verify。未完成时 Word 与 PDF 保持预览标志，通过后文件名会变更。交付链接以最后一次 verify 结果的 files 和同轮核查报告为准。若出现历史状态、文件指纹异常或链接为空，先消除问题并重建，不能把旧链接当作新交付。匿名任务未通过全部检查时不得送审。交付前只汇总真正需要作者决定或说明的事项，同一处问题涉及多项检查时只提一次。遇到格式或环境问题先自行定位和处理。
