# 学术论文全量施引核查、学者核验、引用地图与评价 PPT 完整工作流

本文档按实际落地顺序拆解 5 个核心阶段，每个阶段写明**工具/接口、操作命令、数据来源、合规边界与实战避坑点**，可直接复用于任意单篇或多篇论文的施引核查与成果评价材料制作。

---

## 阶段 1：利用 Google Scholar API 全量拉取施引列表 (`gs_collector.py`)

### 1.1 获取目标论文的 `cites=` Cluster ID
在 Google Scholar 检索目标论文，点击条目下方的「被引用次数 / Cited by」，从浏览器地址栏复制 `cites=` 后面的数字串（即 `CLUSTER_ID`），例如：
`https://scholar.google.com/scholar?cites=<CLUSTER_ID>&as_sdt=5`

### 1.2 采集方式选型对比

| 采集模式 (`--gs-mode`) | 依赖服务 | 特点与适用场景 |
|---|---|---|
| `searchapi`（推荐） | [SearchApi.io](https://www.searchapi.io/) | 与 Google Scholar 网页分页一致，免海外手机接码注册，免费额度即可拉完数百条引用（按 20 条/页计，每 200 条仅耗 10 次请求） |
| `serpapi` | [SerpApi](https://serpapi.com/) | 官方 Google Scholar 引擎，稳定，但注册需验证手机号 |
| `browser` | 本机可见 Chrome / Edge (`selenium`) | 借鉴 `CitationMap` 思路，不绕过反爬；遇人机验证自动暂停等待人工通过，每页结果原子缓存断点续传 |
| `html` / `bib` | 本地浏览器 `Ctrl+S` 或 Zotero 导出 | 零 API 成本，适合手工导出后离线融合 |
| `none` | 仅 OpenAlex 免费开放接口 | 零配置快速初筛（覆盖最新 arXiv 很快，但与 Google Scholar 总数存在统计口径差异） |

### 1.3 关键工程细节
- **安全存 Key**：将 `SEARCHAPI_KEY=...` 或 `SERPAPI_KEY=...` 写入本地 `.env`（或用户主目录 `~/.env`），代码读取后永不打印，`.gitignore` 默认拦截 `.env`。
- **防封与突破 1,000 条上限**：不再像传统爬虫那样逐条点开「引用弹窗 -> BibTeX」（每 100 篇可省去 200 次请求）；单篇引用超过 950 条时自动按年份（`as_ylo` / `as_yhi`）切片分批拉取并按规范化题名去重。

```bash
python run_pipeline.py --doi 10.xxxx/example.doi \
  --gs-mode searchapi --gs-cites YOUR_CLUSTER_ID --name my_paper
```

---

## 阶段 2：构建规范化施引核查总表 (`enrich_and_audit.py` + `export_report.py`)

仅靠 Google Scholar 卡片存在两个硬伤：① 作者栏超过 3–4 人会被 `...` 截断；② 列表页不提供作者工作单位。建表阶段自动完成以下对齐与清洗：

1. **以 Google Scholar 为主表对齐 OpenAlex + Crossref**：按规范化题名与 arXiv ID 匹配 OpenAlex 完整元数据，补全全部作者姓名、全部机构单位（`affiliations`）、DOI 与 OA PDF 链接；对 OpenAlex 收录但 Google Scholar 尚未并入 `cites=` 的最新预印本单独记录，避免漏掉刚挂出的重磅预印本。
2. **严格自引判定**：将目标论文作者与施引论文全部作者标准化（兼容 `Last, First` 与 `First Last`），**只要存在任意 1 名作者重叠即判定为「自引」**，并在「重叠作者(自引依据)」列写明重叠姓名；后续所有院士/Fellow/国际大奖统计严格排除自引。
3. **21 列标准化输出与 XML 清洗**：统一导出 `.xlsx`（含 `核查汇总`、`他引院士与Fellow名单`、`全部施引明细` 3 张表）、`.csv`、`.json` 与单文件离线 `.html` 查阅页；写入 Excel 前自动正则过滤 PDF 数学公式带入的非法 ASCII 控制字符（防止 `openpyxl.IllegalCharacterError`）。

---

## 阶段 3：高层次学者库核查、增量更新与独立 HTML 人工核验页 (`build_roster.py`)

### 3.1 严格标注来源的 5 路权威学者底库（23,618 人）

每条学者记录均在 `sources` 字段完整保留数据来源，不混合来源、不凭空猜测：

| 数据源 | 覆盖内容 | 官网 / 接口来源 |
|---|---|---|
| Wikidata SPARQL（12 类院士/Fellow） | IEEE Fellow、ACM Fellow、CAS、CAE、US NAS/NAE、UK FRS/FREng、欧洲科学院 MAE、加工程院 FCAE、澳两院 ATSE/FAA（过滤 2010 年前已故） | `https://query.wikidata.org/sparql` |
| Wikidata SPARQL（31 项国际顶级奖项） | 图灵奖、诺贝尔 4 奖、菲尔兹奖、阿贝尔奖、伊丽莎白女王工程奖、京都奖、沃尔夫奖、ACM 计算奖、IEEE Medal of Honor / 冯·诺依曼 / 汉明奖、ACM-AAAI Allen Newell 奖、IJCAI 卓越奖、ICCV 马尔奖、IEEE PAMI 杰出研究奖等（1,076 位当代得主） | `https://query.wikidata.org/sparql` |
| 中国两院官网直采 | 中科院六大学部全体院士与外籍院士；中国工程院全体院士 | `https://casad.cas.cn/`、`https://www.cae.cn/` |
| 学会历史官方全量底表 | IEEE Fellow（1964–2024）、ACM Fellow（1994–2023）、工程院历史名单 | `data/legacy_rosters/` |
| 人工官网核实覆盖层 | 2024–2027 最新增选、头衔勘误（如区分英国 FRS 与 FREng）、非 Fellow 防误报黑名单与 44 个高频重名表 | `data/curated_overrides.json` |

### 3.2 检查最新增选与三层消歧规则

```bash
# 重新从 Wikidata 与中科院/工程院官网拉取增量，检查有无新增院士/Fellow/顶奖得主
python build_roster.py --refresh

# 对疑似新晋 IEEE Fellow 实时反查官方目录（免登录、无验证码）
python build_roster.py --query-ieee "LastName, FirstName"
```

匹配施引作者时按三级置信度执行：① `OpenAlex Author ID` 强匹配 -> ② 姓名 + 单位关键词相似度 / IEEE Region（R1–R10）国家一致性校验 -> ③ 高影响候选人实时反查官方 IEEE Fellows Directory；缺乏单位佐证的高频重名自动隔离至「复核与同名提示」列，不误计入正式结果。

### 3.3 独立交互式学者库 HTML 核验页

运行 `python build_roster.py`（或 `python build_roster.py --html-only`）会自动生成单文件离线网页 `data/fellow_academician_roster_viewer.html`：
- 支持按**国际顶级奖项 / 中外院士 / IEEE Fellow / ACM Fellow / 双 Fellow / 人工核实 / 防误报黑名单**与**具体数据来源**实时组合筛选，100 条/页秒级分页，并支持导出当前筛选 CSV。
- 每条学者记录右侧直接附带一键核验按钮：**Google Scholar 作者搜索、Wikipedia、Wikidata (`QID`)、OpenAlex、ORCID、IEEE Fellows Directory 与中科院/工程院官网页**，点开即可人工核实头衔与现工作单位。

---

## 阶段 4：五级递进实测抽取具体引文原句（依次实施）

原则：**所有引文原句必须来自施引论文真实全文（PDF 或完整 HTML），绝不凭摘要编造；临时 PDF 每解析完一篇立刻删除，不占用硬盘也不污染个人 Zotero 库。**

### 第 1 级：公开 `arXiv HTML` 直抽（最快、零封禁）
- 对含 arXiv ID 的施引论文直接访问 `https://arxiv.org/html/<id>`，精确定位参考文献编号并抽回正文对应句，适合覆盖大量最新 AI/CS 预印本。

### 第 2 级：Semantic Scholar（`semanticscholar.org`）双路直抓
- **正向接口**：通过目标论文 `ARXIV:` / `DOI:` 拉取 Semantic Scholar 已结构化抽取的 `citations.contexts` 与 `intents`。
- **批量补链 + 反向接口**：使用 `POST /paper/batch`（每批 100 个 DOI）批量查出缺失的隐藏 arXiv ID、开放获取 PDF 链接与 `paperId`，再调用 `GET /paper/{pid}/references?fields=contexts,intents,citedPaper.title` 反向提取 ACL / EMNLP / 开放期刊施引句。

### 第 3 级：直接下载公开 OA PDF 与长篇博硕士学位论文解析（PyMuPDF 即抽即删）
- 覆盖来源：arXiv PDF、CVF OpenAccess（CVPR/ICCV/WACV）、ACL Anthology、NeurIPS、AAAI OJS、PMLR、MDPI、Nature / Scientific Reports、J-STAGE、SBC OpenLib、Europe PMC 全文 XML、Unpaywall / OpenAlex 二级开放仓储、中文开放期刊与海外高校开放学位论文库。
- 关键实现（已合入 `pdf_context_extractor.py`）：
  - 将页数扫描上限提升至 **450 页**（上限 80 MB），加入分章参考文献回退匹配，解决 150–300 页博士论文参考文献在文末被截断的问题。
  - 使用多线程并发 + 单文件墙钟超时，避免个别慢速海外高校仓储拖死整批任务；`finally` 块强制清理临时 PDF。

### 第 4 级：利用 AI 内置浏览器 + 合法校园网权限批量提取闭源出版商全文
当本机处于高校校园网 IP 或由用户亲自在内置浏览器登录校园 WebVPN 后，分出版商小批次（每批 15–20 篇）合法提取已订购全文：
1. **IEEE Xplore (`ieeexplore.ieee.org`)**：校园网直接批量下载 PDF 到临时目录 -> 用 PyMuPDF 批解析抽句并写回 JSON -> 立刻删除临时 PDF（也可通过 `pdf_context_extractor.py` 的 `--local-pdf-dir` 一键导入）。
2. **ScienceDirect / Elsevier (`sciencedirect.com`)**：校园网下页面直接渲染完整正文 HTML DOM，**无需逐篇下载 PDF**，直接在已渲染 HTML 中定位参考文献号与正文原句，速度比下载 PDF 快约 5 倍且无下载超时。
3. **SpringerLink (`link.springer.com`)**：优先处理高校订购的期刊文章（`10.1007/s...`），同样可直接读取全文 HTML DOM 或 PDF；未订购的 LNCS 会议文集章节（`10.1007/978-...`）直接跳过并标为「校园网核查(Springer未订购)」。

### 第 5 级：需人工通过人机验证 / 付费边界的合规处理
- **人机验证站点（不绕过）**：`OpenReview`、`ACM Digital Library`、`TechRxiv`、`PeerJ` 若触发 Cloudflare Turnstile 人机校验，程序必须立即停止该站点请求，在表中注明「Cloudflare人机验证受阻（可在浏览器手动通过后补采）」。如需继续，仅由使用者本人在可见浏览器窗格中手动点过验证后再恢复抓取。
- **无法自动获取与误归因核查**：ProQuest 闭源学位论文、Google Books 预览、未订购章节、需知网 CNKI 的纯中文期刊与 ResearchGate 反爬条目均如实标注状态；若核查原文 PDF 发现参考文献区实际未引用目标论文，明确标为「疑似 Google Scholar 误归因」，严禁带入评价材料。

---

## 阶段 5：成果可视化展示 — 学术引用地图与多模板引用评价 PPT

### 5.1 全球学术引用地图与影响力看板 (`build_citation_map.py`)

结合主流开源学术地图（`CitationMap`、`MapCitator`、`citationmap.com`）与仪表盘设计，提供 4 种互补表现形式，集成于单文件交互式 HTML 与可选 300 DPI 静态图：

1. **全球国家热力 + 高校/实验室地理气泡地图（Plotly Natural Earth）**：国家按他引篇数梯度着色，叠加全球百余所核心高校/实验室（MIT、Stanford、Oxford、DeepMind、ETH、清华、北大、NUS、KAIST 等）精确定位气泡；支持一键切换「全部他引 / 仅院士与 Fellow 与顶级奖项」并导出高清地图 PNG。
2. **多维统计看板（纯离线 SVG/HTML 条形图）**：Top 15 施引国家/地区、Top 15 核心施引高校/机构、年度施引增速（他引 vs 自引）、Top 15 施引期刊/会议、实测情感倾向分布。
3. **高层次学者证据卡片墙**：按顶奖 -> 院士 -> Fellow -> 正面评价排序，每张卡附实测原句与一键跳转 Google Scholar / Wikipedia / 原文链接。
4. **300 DPI 四联静态统计图（`--png`）**：适合直接插入基金申请书、报奖附件与 PPT。

```bash
python build_citation_map.py --input examples/sample_citations.json \
  --out outputs/demo_map.html --png
```

### 5.2 多模板「研究成果引用评价」PPT 生成 (`ppt_templates.py`)

从核查表中筛选高含金量正面他引（如国际顶级奖项得主、外籍院士、IEEE/ACM Fellow）填入标准 JSON（结构见 `examples/sample_ppt_config.json`），支持一键生成 **4 种风格 16:9 PPT**，并可通过 `--base-pptx` 复用本单位母版：

| 模板名 (`--template`) | 适用场景 | 版面结构 |
|---|---|---|
| `academic_2card` | 经典单页评审汇报（最贴合传统学术评价范例） | 顶部高层次学者汇总表（4 列）+ 底部 2 张并排完整卡片（左：头像 + 米色简介 + 蓝底中文 `**红字高亮**` 评述；右：蓝斜体会议年 + 题名 + 原文红框引句/原论文无畸变截屏 + 参考文献） |
| `academic_4grid` | 单页高密度多成果展示（如成果 1–4 全覆盖） | 顶部 6 行紧凑汇总表 + 底部 2×2 四学者精炼卡片矩阵 |
| `executive_dashboard` | 现代深蓝答辩 / 宏观影响力展示页 | 左列 2×2 大字 KPI 指标卡 + 学术引用地图/统计图（`map_image`）；右列 3 条彩色分级条纹的顶尖学者背书条 |
| `multi_slide_deck` | 完整汇报多页套版 | P1 影响力总览与引用地图 -> P2 完整学者汇总表 -> P3+ 按每页 4 卡自动分页生成完整实证卡片页 |

```bash
# 一次性生成全部 4 套模板对比选型
python ppt_templates.py --config examples/sample_ppt_config.json \
  --template all --out-dir outputs/demo_ppts
```

> **PPT 交付前双校验清单**：① 所有图片采用 `add_picture_fit` 等比缩放确保 0.00% 畸变；② 逐条交叉核对学者头衔（勿混淆 FRS/FREng 等）、论文发表年份/期刊名、原文引句逐字一致与红线标注位置，再导出整页 PNG 目检确认无遮挡溢出。

---

## 阶段 6：脱敏核查与上传 GitHub 命令

推送前务必确认：① 无硬编码 API Key 与 `.env`；② 无个人真实论文数据、本地绝对路径与机构专属母版（默认 `.gitignore` 已全部拦截）。

```powershell
cd path/to/citation_toolkit

# 1. 初始化并核对待提交文件清单（确保无 .env、outputs/、私有脚本与大体积生成底库）
git init -b main
git status

# 2. 首次提交并推送至 GitHub 新建空仓库
git add .
git commit -m "feat: academic citation audit toolkit, interactive scholar roster, citation map and PPT templates"
git remote add origin https://github.com/<your-username>/<your-repo>.git
git push -u origin main
```
