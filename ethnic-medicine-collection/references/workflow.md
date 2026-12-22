# 工程操作与数据格式

按阶段选读。批次根目录为 `<民族>采集`，原始傣族工程在项目根。命令从项目根执行，将 `$skillDir` 设为当前技能目录的绝对路径。文件名均按完整民族名生成。

## 1. 新建与续跑

```powershell
$py = (Resolve-Path -LiteralPath '.\.venv\Scripts\python.exe').Path
$batchTool = Join-Path $skillDir 'scripts/batch.py'
& $py -X utf8 -B $batchTool status --ethnic $ethnic
```

只在用户要新建、且 `$ethnic` 是本轮确定的民族全称时执行下面的初始化命令。

```powershell
& $py -X utf8 -B $batchTool init --ethnic $ethnic
& $py -X utf8 -B $batchTool scan --ethnic $ethnic
```

- 可加 `--regions 海南省 五指山市 东方市` 显式指定整套地区（自动加国家），按省级在前、市县在后列出。该参数替换表内范围，禁止误丢同民族其他行。非默认时段用 `--period 20220101 20251231`，补充词用可重复的 `--keyword`。原始行、表哈希和模板哈希保留在 `过程资料/input_provenance.json`。核对地区映射，尤其同名县市、跨省同名地名和未带行政后缀的简称。
- 初始化复制当前技能 `assets/engine/` 下的 `dai.py`、`text_helpers.py` 和 `attachment_extract.py` 三个通用模块。模块读取新目录自己的配置，不需要保留任何历史民族目录。核对批次地区、检索词和依赖后运行。模板可在新批次副本中按站点调整。
- 续跑先读本批次 `STATE.json`、`过程资料/config.json`、必要时读 `工程/README.md` 和现存决策。历史批次沿用自身审核入口，仅新模板用下述 decisions 工具。定位失败阶段后从那里恢复，一次只让一个写入进程更新同一批次。重新构建前保护用户手改版本，已交付文件可在副本中另做修订。旧轮次如有打包步骤，单独调用核心的 build、verify 或适配发布入口。
- 典型依赖为项目 Python、requests、beautifulsoup4、lxml、python-docx、openpyxl、PyMuPDF、xlrd。已有虚拟环境可用时直接复用。站点适配可查同级旧工具箱 `民族医药采集工具箱/QUICKSTART.md` 或前轮对应搜索模块，单独验证适配器和域名，不整套套用旧地区或输出规则。

## 2. 找文章并获取正文

`scan` 只打印同范围历史正文命中项，不写入也不等同检索完成。按用户地区另做公开联网检索。国家看中医药主管部门、卫健、医保、民委、人大法规库及相关部委。省级看对应部门和政府公报，州市县看当地政府、人大及相关部门。组合 `site:官网域名 民族医药专名`、`地名 + 民族医药 + 条例/规划/答复`，再查传承人、非遗项目、特色诊疗和药材标准。检索结果较多时按实际分页继续，记录终止页、实际命中和访问失败。遇跨民族项目按原文分别核实关联。官方适配器的租户编号、栏目 ID、分页参数随网站变化，先验证当前返回，再批量运行。无需新增付费服务。

将核对过的候选按 URL 去重，追加到 `过程资料/candidates.json` 数组。每项含 `url, title_hint, site, region, discovery`，site 写中文机构或网站名，region 与本轮配置完全一致，discovery 记录发现依据。可按站点加 `body_selector, title_selector, date_selector, source_selector`。目录仅作入口，标 `discovery_only: true`。确保采集为政府公开页面及核实过的公开原件。不要记录签名令牌或把宿主域名简单扩宽到不相关站点。

```powershell
$batch = Join-Path (Get-Location) ($ethnic + '采集')
$core = Join-Path $batch '工程/dai.py'
$decide = Join-Path $skillDir 'scripts/decisions.py'
& $py -X utf8 -B $batchTool reuse --ethnic $ethnic
& $py -X utf8 -B $core fetch
& $py -X utf8 -B $core parse
& $py -X utf8 -B $decide index --batch $batch
```

`reuse` 只为当前明确候选复制 URL 一致、HTTP 200、哈希匹配且无多版本冲突的本地响应。已有缓存不会覆盖。相同网址的历史响应也可能过期，按需定向刷新。失败响应同样会缓存，重复运行 fetch 并不重试失败项。用批次内脚本调用 `dai.fetch_one(目标网址, refresh=True)` 定向重试暂时性故障，避免全量刷新。默认每次请求最多尝试两次。不要关闭 TLS 校验或绕过访问控制。404、空壳页或持续失败改查网页标题、文号、人大公报、同篇官方转载等。

正文按源站专用容器核验，查看首尾、条号、表格、文号及附件区，剔除导航。直接公报用 `source_format=policy_pdf`，提供 `document_url, expected_title, verified_issuer, verified_date, verified_page_date, verified_docno` 以及核实过的 `pdf_pages=[起页,止页]`、`pdf_signature_page, pdf_signature_text`。物理页从 1 起算。fetch 同时获取候选页和 document_url。人工核对多栏阅读顺序及上下篇边界，必要时适配解析，禁止把整期公报当一篇。页面日期不明时留空。政务网页的修订、转载与发布日期须按原始证据区分。

## 3. 审核与补救

`index` 生成按 URL 与证据绑定的短 ID 和命中片段。按需查 `records.json` 中的完整 blocks 和原件后，由执行采集的 Codex 给出决定。按站点和规则批量处理时单查边界项、短文、歧义日期、附件及无命中失败项。不能只凭标题相似、搜索摘要、HTTP 200 或民族地名作出决定。

在 `过程资料/decisions.json` 中以每个当前 ID 为键，值为以下一种对象。保留每项 reason 和真实证据，刷新后重新核查发生变化的记录。

- `include` 需要 action、reason、category（政策文件或新闻报道）、issuer、date（YYYYMMDD）、date_basis、reprint_from。政策显式给 docno，核对确实未标时用空串。非转载 reprint_from 为空串。转载的 site 写实际载体，reprint_from 写原来源，page_date 写转载日期，original_date 仅填有证据的原刊或成文日期。新闻按网页发布日期排序，政策按正式成文或公布日期排序。可修正 region、site、source。用具体机构全名，域名只进网址字段。
- `duplicate` 给出 duplicate_of 指向纳入原页及同一性证据。`exclude` 写明排除依据，适用于无关、超期或仅用来发现文章的页面，不能将有明确相关线索的失败页据此清空。
- `pending` 仅用于已补查仍缺实质内容、可靠日期或其他必要证据的具体条目，可补 suggestion。`failed` 用于未取得正文且技术失败的具体目标。历史故障 URL 被补救时保留内部记录，在 `过程资料/resolutions.json` 用旧 URL 作键，值含 replacement_url 与 reason。核对题名、机构、时点、文号或正文边界后才绑定，检查替代目标确已完成。
- 新出现的正文外必需附件缺失等事项可放 `过程资料/historical_issues.json` 数组，字段和异常表一致。按附件身份去重，后续补齐后写 `resolved: true`。不重复登记已有自动失败行。

```powershell
& $py -X utf8 -B $decide compile --batch $batch
& $py -X utf8 -B $core review
& $py -X utf8 -B $core download
& $py -X utf8 -B $core extract
```

compile 会按本轮决策生成 `reviews.json`，只用于本技能新批次。发现缺失 ID、摘要变更或失败状态变化时，复核目标项并补齐决策，勿复制旧结论。下载后按 `attachment_results.json` 查缺件、格式及哈希。按 `发布时间_标题核心词_附件原名` 命名。附件能打开不保证文本提取完整，关键缺页按需用 OCR 或本机已验证的只读转换。补充内容用 `supplements.json` 以文章 URL 为键，值含 blocks 和对应原件及哈希。核实必需范围，未完成的关键附件单列异常。

## 4. 构建与核对

```powershell
& $py -X utf8 -B $core build
& $py -X utf8 -B $core verify
& $py -X utf8 -B "$skillDir/scripts/audit.py" --ethnic $ethnic
```

逐步查看退出码和异常信息。先对照原件再修正脚本或数据。verify 将检查证据放进过程资料，audit 只读取本地文件。旧轮次如有不同文件布局和历史交付说明，按原结构核验，勿为适配脚本删除文件。检查 Word 来源链接与附件归属、解码后的相对路径及移动后可用性。核对八列“民族、省份/州市、目标站点、文章标题/关键词、目标 URL、失败原因分类、详细报错/说明、后续处理建议”。核验无成功、已补救或无关记录。若没有任何文章，先确认已查范围、失败和空命中，不能把空 Word 当成成功验收。

以实际核验结果更新批次 STATE.json 的 stage、scope、period、文章分类数量、附件数、未完成行数、交付路径和恢复位置，保留已有关键字段。交付目录只留本轮 Word、异常 XLSX 与绑定的原始附件。不要把工程、测试数据或缓存复制进交付目录。
