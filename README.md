# Academic Citation Audit, Scholar Verification & Impact Showcase Toolkit (`citation_toolkit`)

一套面向单篇/多篇学术论文的**全链路施引核查、高层次学者识别、正文引文实测、学术引用地图（Citation Map）与多模板引用评价 PPT 生成工具**。严格以实测原文与权威公开数据源为依据，不编造引文、不绕过验证码与付费墙。

- **在线检索 23,618 人高层次学者库（免下载，GitHub Pages 实时渲染）**：[打开交互式学者核验视图](https://foreverange.github.io/citation-audit-toolkit/)（涵盖中外院士、IEEE/ACM Fellow 与 31 项国际顶级奖项，支持一键跳转 Google Scholar / Wikipedia / Wikidata / OpenAlex / ORCID / IEEE 官方目录）
- **完整 5 步实战操作手册与避坑总结**：[WORKFLOW.md](WORKFLOW.md)

## 五步完整流水线

```mermaid
flowchart LR
    S1["Step 1: Google Scholar 全量采集<br/>SearchApi.io / SerpApi / 可见浏览器 / HTML / Bib"] --> S2["Step 2: 规范化施引建表<br/>OpenAlex + Crossref 补全全作者与全部单位<br/>严格自引判定 -> 21 列 Excel/CSV/JSON"]
    S2 --> S3["Step 3: 院士/Fellow/顶奖核验<br/>23,618 人多源底库 + 增量刷新 + IEEE实时反查<br/>独立离线 HTML 核验页（直达 GS/Wiki/OA）"]
    S3 --> S4["Step 4: 五级递进实测引文原句<br/>arXiv HTML -> Semantic Scholar -> 公开OA/学位论文PDF<br/>-> 授权校园网浏览器(IEEE/ScienceDirect/Springer)<br/>-> 人工过人机验证边界"]
    S4 --> S5["Step 5: 成果展示与可视化<br/>4 套可复用引用评价 PPT 模板<br/>+ 全球学术引用地图 & 影响力看板"]
```

## 核心特性

1. **Step 1 — 稳定对齐 Google Scholar 的 5 模式采集 (`gs_collector.py`)**：
   - 支持 **SearchApi.io**（`https://www.searchapi.io/`，免海外手机接码）与 **SerpApi**（`https://serpapi.com/`）官方代理接口，也支持 `browser`（可见本地 Chrome/Edge 人工过验证 + 断点缓存）、`html`（本地 Ctrl+S 离线页）与 `bib`（Zotero 导出）。
   - 改进 `CitationMap` 与 `gscholar-citations-crawler`：不再逐条点开 BibTeX 弹窗避免封 IP；单篇引用超 950 条时自动按年份切片突破 Google Scholar 1,000 条展示上限。
2. **Step 2 — 完整作者/机构补全与严格自引建表 (`enrich_and_audit.py` + `export_report.py`)**：
   - 自动融合 OpenAlex 与 Crossref，修复 Google Scholar 作者栏 `...` 截断并补全**全部作者单位**。
   - 任一作者与目标论文作者重叠即判定为「自引」并单列重叠依据；自动清洗 PDF 非法控制字符，稳定输出 21 列 Excel、CSV、JSON 与单文件离线 HTML 查阅页。
3. **Step 3 — 23,618 人院士 / Fellow / 国际顶级奖项库与独立 HTML 核验页 (`build_roster.py`)**：
   - 严格标注每条学者的真实来源：Wikidata SPARQL（12 类当代院士/Fellow + 31 项国际顶级奖项）、中科院官网（`casad.cas.cn`）、中国工程院官网（`cae.cn`）、IEEE/ACM 官方历史名录与人工官网核实层；支持 `--refresh` 实时检查新增与 `--query-ieee` 实时反查官方 IEEE Fellows Directory。
   - 新增独立交互式 HTML 展示页（`data/fellow_academician_roster_viewer.html`）：支持按奖项/院士/Fellow/来源/黑名单检索，每一行均提供 **Google Scholar、Wikipedia、Wikidata、OpenAlex、ORCID、IEEE 官方目录与官网主页** 一键直达链接，方便人工复核。
4. **Step 4 — 五级递进实测引文原句 (`pdf_context_extractor.py` + 校园网协同)**：
   - 依次执行：① `arXiv HTML` -> ② `Semantic Scholar`（正向 `contexts` + `/paper/batch` 补链 + 反向 `references.contexts`）-> ③ 公开 OA PDF 与长篇博硕士学位论文（PyMuPDF 支持 450 页全扫，每篇解析完立即删除临时文件，磁盘零残留）-> ④ 校园网合法权限下使用浏览器批量提取 `IEEE Xplore` / `ScienceDirect` / `SpringerLink`（支持 `--local-pdf-dir` 本地 PDF 回灌）-> ⑤ 遇 Cloudflare Turnstile（如 OpenReview / ACM DL）或未订购内容按规停止并如实标注，等待人工核查。
5. **Step 5 — 多模板引用评价 PPT (`ppt_templates.py`) + 全球学术引用地图 (`build_citation_map.py`)**：
   - 内置 **4 套 16:9 PPT 模板**：`academic_2card`（经典评审单页双人卡）、`academic_4grid`（单页 2×2 四人高密度矩阵）、`executive_dashboard`（深蓝数据大屏 + 地图 + 精选背书条）、`multi_slide_deck`（自动分页多页汇报套版），支持 `--base-pptx` 继承任意机构母版与 0% 畸变图片缩放。
   - 内置 **学术引用地图与多维影响力看板**：结合全球国家热力图 + 高校/实验室地理气泡定位 + 仅看院士/Fellow 切换 + 年度趋势/Top 机构/Top 期刊/情感分布 + 高层次学者证据卡片墙 + `--png` 导出高清四联静态图（可直接插入 PPT）。

## 仓库目录结构

| 文件 / 目录 | 说明 |
|---|---|
| `build_roster.py` | 构建/刷新 23,618 人院士、Fellow 与 31 项顶级国际奖项底库，输出 JSON/CSV/Excel 及独立交互式核验 HTML |
| `gs_collector.py` | 5 模式 Google Scholar 采集器（`searchapi` / `serpapi` / `browser` / `html` / `bib`） |
| `enrich_and_audit.py` | OpenAlex/Crossref 元数据融合、严格自引判定、arXiv HTML 抽句、情感分类与三层学者消歧引擎 |
| `pdf_context_extractor.py` | S2 元数据补链、公开 OA 与长篇学位论文 PDF 临时抽句（PyMuPDF 即抽即删）、S2 反向引文与本地 PDF 回灌 |
| `export_report.py` | 导出 21 列规范 Excel（含 XML 控制字符清洗）、CSV、JSON 与单文件离线 HTML 查阅页 |
| `run_pipeline.py` | 单篇论文全流程核查统一 CLI 入口 |
| `build_citation_map.py` | 生成交互式全球学术引用地图（World Choropleth + 机构气泡）、多维统计看板与 300 DPI 静态图 |
| `ppt_templates.py` | 4 套风格「研究成果引用评价」16:9 PPT 自动生成器（支持 `**标红高亮**` 与自定义母版） |
| `data/curated_overrides.json` | 2024–2027 官网核实增补、头衔勘误、非 Fellow 防误报黑名单与高频重名表 |
| `data/fellow_academician_roster_viewer.html` | **已预构建的 23,618 人高层次学者交互式核验网页**（下载双击即可检索并直达 GS/Wiki/Wikidata/OpenAlex/ORCID/IEEE 官方目录） |
| `data/fellow_academician_roster.{xlsx,csv,json}` | **已预构建的 23,618 人高层次学者底库**（含 6 表 Excel、CSV 与 JSON，克隆后免重建即可直接运行 `run_pipeline.py`） |
| `data/legacy_rosters/` | IEEE Fellow（1964–2024）、ACM Fellow（1994–2023）与工程院历史公开底表 |
| `examples/` | 开箱即用的演示输入：`sample_citations.json` 与 `sample_ppt_config.json` |
| `WORKFLOW.md` | 严格按 5 个阶段展开的完整工程操作手册与避坑指南 |

## 快速开始

### 1. 安装依赖与配置 Key

```bash
pip install -r requirements.txt
cp .env.example .env
# 如需使用 SearchApi.io 或 SerpApi，在 .env（或 ~/.env）中填入 SEARCHAPI_KEY / SERPAPI_KEY
```

### 2. 使用已共享的学者底库（或拉取最新增量）

仓库 `data/` 目录已直接内置预构建好的 **23,618 人当代高层次学者底库**（含 1,076 名国际顶级奖项得主、13,660 名中外院士、8,523 名 IEEE Fellow、2,021 名 ACM Fellow），克隆后无需等待即可直接使用或双击打开 `data/fellow_academician_roster_viewer.html` 人工检索核验。如需检查最新增选：

```bash
# 重新拉取最新 Wikidata / 中科院 / 工程院官网增量，检查有无新增
python build_roster.py --refresh

# 仅重建 HTML 核验页（约 10 秒）
python build_roster.py --html-only

# 实时反查官方 IEEE Fellows Directory（无需登录）
python build_roster.py --query-ieee "Luo, Jiebo"
```

### 3. 运行单篇论文施引全量核查

```bash
# 模式 A：使用 SearchApi.io 实时对齐 Google Scholar（推荐）
python run_pipeline.py --doi 10.xxxx/example.doi \
  --gs-mode searchapi --gs-cites YOUR_CLUSTER_ID --name my_paper

# 模式 B：使用 SerpApi
python run_pipeline.py --arxiv 1706.03762 \
  --gs-mode serpapi --gs-cites YOUR_CLUSTER_ID --name my_paper

# 模式 C：无 API Key，仅用 OpenAlex + arXiv/OA 全文 + 官方 IEEE 目录反查
python run_pipeline.py --arxiv 1706.03762 --name attention_demo

# 模式 D：可见浏览器人工过验证码模式（需 pip install selenium）
python run_pipeline.py --doi 10.xxxx/example.doi \
  --gs-mode browser --gs-url "https://scholar.google.com/scholar?cites=YOUR_CLUSTER_ID" --name my_paper
```

### 4. 生成全球学术引用地图与多模板评价 PPT（可直接跑自带公开示例）

```bash
# 生成交互式全球学术引用地图 HTML + 高清四联统计 PNG
python build_citation_map.py --input examples/sample_citations.json \
  --out outputs/demo_map.html --png

# 一次性生成 4 套不同风格的研究成果引用评价 PPT
python ppt_templates.py --config examples/sample_ppt_config.json \
  --template all --out-dir outputs/demo_ppts
```

## 使用边界

- 本工具仅调用公开学术接口及使用者具备合法访问权限的全文资源，不提供任何绕过人机验证或出版商付费墙的功能；受限条目在结果表中如实标注状态，供人工复核。
