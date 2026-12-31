# junjiebidding-skill

[![Health Check](https://github.com/zhujiaojiang/junjiebidding-skill/actions/workflows/health-check.yml/badge.svg)](https://github.com/zhujiaojiang/junjiebidding-skill/actions/workflows/health-check.yml)
[![Release](https://img.shields.io/github/v/release/zhujiaojiang/junjiebidding-skill)](https://github.com/zhujiaojiang/junjiebidding-skill/releases)
![License: MIT](https://img.shields.io/badge/License-MIT-blue.svg)
![Python 3.10+](https://img.shields.io/badge/Python-3.10%2B-3776AB.svg)
[![GitHub stars](https://img.shields.io/github/stars/zhujiaojiang/junjiebidding-skill?style=social)](https://github.com/zhujiaojiang/junjiebidding-skill/stargazers)

面向招投标全流程的**本地化 Agent Skill + 确定性 Python 质检脚本工具包**。

与依赖云端 SaaS 上传招标文件和企业资质的 AI 写标书工具不同，本项目坚持**本地知识库、私有数据不出本机、官方格式原样搬运、关键数字与页码脚本硬断言**的工程路线，适合对专业深度、数据保密和交付零低级错误有高要求的投标团队。

> 本仓库为**跨行业通用脱敏版本**，不包含任何特定公司、产品、客户或历史项目数据。使用者只需按 `knowledge/` 下的说明放入自己的资料即可开箱使用（已通过 `.gitignore` 默认保护，防止私有资料误推送到 GitHub）。

---

## 为什么选择本地 Skill + 确定性脚本门禁？

| 对比维度 | 常见云端 AI 写标书 SaaS | junjiebidding-skill（本项目） |
|---|---|---|
| **数据隐私与合规** | 需将招标文件、资质、报价、投标稿上传第三方云端 | **100% 本地处理**，私有知识库与项目文件不出本机 |
| **官方格式保真** | 导出通用 DOCX，常需手动调整表格与签章区 | **原件无损克隆**：直接复制官方段落/表格填值 + `01d` 逐字核对 |
| **页码准确度** | 补填材料或改稿后需人工逐页重核目录与偏离表 | **Word 真实页码脚本断言**：输出目录/导航表/汇总表/偏离表 **不符 = 0** |
| **参数与证书防幻觉** | 易生成通用套话或误引过期台账 | **一事实一真源**：证书有效期看原图、标准查原文、缺证一律留白标缺口 |
| **评委视角提分** | 侧重“把字凑满”，缺乏主观分满分要素拆解 | 内置**六段式评委视角自查**：条款落点表 + 评分逐项判档估分 + P0/P1/P2 风险 |
| **跨工具与使用成本** | 强绑定单一平台，按席位/积分/字数持续付费 | **MIT 免费开源**，跨 Claude Code / Codex / Antigravity / Cursor 等复用 |

---

## 真实效果预览（100% 虚构演示数据生成）

下面 4 张图直接由本仓库真实脚本生成并导出 PDF 渲染（演示项目：`示例市智慧园区综合管理平台采购项目`，全部数据虚构、无任何真实客户信息）：

| 标书分析表 · 评分标准拆解（Sheet 2） | 标书分析表 · 资格与否决红线追踪（Sheet 5） |
|---|---|
| ![评分表截图](docs/images/01-analysis-scoring.png) | ![资格与否决条款截图](docs/images/02-analysis-mandatory.png) |
| **响应文件成品 · 封面与自动目录（真实页码）** | **响应文件成品 · 点对点偏离表与主观满分售后** |
| ![封面与目录截图](docs/images/03-docx-cover-toc.png) | ![偏离表与售后方案截图](docs/images/04-docx-layout-sample.png) |

可下载打开的完整虚构样例成品：
- 📊 [`01_投标分析.xlsx`](examples/demo-smart-campus/01_投标分析.xlsx)（5 个完整 Sheet：项目概况 / 评分表 / 采购需求 / 商务要求 / 资格与否决条款）
- 📄 [`示例项目_响应文件_样例.docx`](examples/demo-smart-campus/示例项目_响应文件_样例.docx)（经 `build_response_docx.py` 组装、`validate_docx_format.py` 零报错通过、已更新 Word 真实目录页码）

更多协作中间产物样例（供 Agent 理解工作台、契约状态与六段式评委自查报告）见 [`examples/demo-smart-campus/`](examples/demo-smart-campus/README.md)。

定稿门禁与仓库自检输出示例：

```text
$ python tools/bid-scripts/validate_page_refs.py projects/demo/05_成品/响应文件_定稿.docx
[INFO] 正在读取真实 Word 页码映射表... (共 128 页)
[CHECK] 目录（TOC）          : 34 条目，不符 0
[CHECK] 表一 商务响应导航表   : 12 条目，不符 0
[CHECK] 表二 评分点导航表     : 18 条目，不符 0
[CHECK] 表三 技术偏离汇总表   : 46 条目，不符 0
RESULT: PASS (不符 0)

$ python tools/check_repo_health.py
[1/4] Python syntax: 18 files checked, 0 error(s)
[2/4] Contract enums: 2 templates checked, 0 error(s)
[3/4] Markdown links/refs: ... checked, 0 error(s)
[4/4] Privacy/path audit: ... files scanned, 0 hit(s)
ALL CHECKS PASSED (0 errors, 0 sensitive hits).
```

---

## 核心特性

- **双向覆盖**：同时支持**甲方侧**（编制核心采购需求与评分标准）和**乙方侧**（解标分析 → 商务/技术并行响应 → 组装核页码 → 评标视角自查 → 签章封装递交）。
- **隐私零上传**：招标文件、产品参数、报价底价、资质证书、历史合同全部留在本机 `knowledge/` 和 `projects/` 目录，不向第三方写标书平台上传。
- **反幻觉硬约束**：强制“一事实一真源”，证书有效期看原图、标准编号查原文、业绩四门槛回合同原件，缺证一律留白标缺口。
- **官方模板无损搬运**：支持直接从采购文件 `.docx` 克隆官方段落与表格原件并填值，配套 `01d 应答文件格式对照表` 逐项核对固定文字差异。
- **确定性脚本门禁**：定稿阶段通过 Python 脚本自动抓取 Word 真实页码并断言「目录/导航表/汇总表/偏离表」**不符 = 0**，叠加排版门禁与包完整性检查。
- **评标视角逐项估分**：定稿后切换评委视角，输出“条款落点表 → 评分逐项判档 → 六项专项扫描 → P0/P1/P2 风险报告”。
- **可跨客户端复用**：标准 `AGENTS.md` + `SKILL.md` 结构，兼容 Claude Code、Codex、Antigravity、Cursor、Windsurf 等支持 Agent Skills / 规则文件的工具。

---

## 整体流程

```mermaid
flowchart LR
    R[用户请求] --> S{主路由<br/>站甲方 / 站乙方}
    S -->|甲方编制参数与评分| A[1. 招标参数]
    S -->|乙方从头应标| B[2. 标书分析<br/>5 Sheet Excel]
    B --> DEC{用户决策<br/>投 / 不投}
    DEC -->|投| G1[串行闸 1<br/>骨架 + 三张真源表]
    G1 --> P[并行生产<br/>A段商务 · B段技术]
    P --> G2[串行闸 2<br/>组装 + 真实页码回填]
    G2 --> G3[串行闸 3<br/>终检四查 + 评标视角判档]
    G3 --> SIGN[签章封装与递交]
```

---

## 目录结构

```text
junjiebidding-skill/
├── .github/workflows/health-check.yml # GitHub Actions 自动体检 CI
├── AGENTS.md                        # 通用 Agent 工作规范、事实边界与反幻觉规则
├── LICENSE                          # MIT License
├── README.md                        # 项目说明（本文件）
├── docs/images/                     # README 展示截图（100% 虚构演示导出）
├── examples/
│   └── demo-smart-campus/           # 虚构演示样例（含真实 01_投标分析.xlsx 与 .docx 成品）
├── skills/
│   └── bidding/                     # 核心技能包
│       ├── SKILL.md                 # Skill 发现入口与五条生产纪律
│       ├── 主路由.md                # 意图分发、阶段编排、断点续作、硬停止规则
│       ├── 流程总览.md              # 端到端流程图与模块依赖
│       ├── 1.招标参数.md            # 甲方侧：采购需求与评分标准编制
│       ├── 2.标书分析.md            # 乙方侧：拆标、评分拆解与 5 Sheet 分析表
│       ├── 3.商务资质.md            # 资格审查、资质/业绩匹配、材料缺口与报价红线
│       ├── 4.技术响应.md            # 点对点响应表、技术方案、主观分满分写法
│       ├── 5.组装交付.md            # 官方模板搬运、组装、页码断言、终检与递交
│       ├── 6.评标视角自查.md        # 评委视角条款落点、逐项判档与风险报告
│       ├── references/              # 18 份方法论、排版规范、报价规则与实战避坑指南
│       └── templates/               # 7 份标准 Markdown 模板（工作台/真源表/清单）
├── tools/
│   ├── check_repo_health.py         # 仓库健康检查（语法/契约/链接/隐私正则审计）
│   ├── onboard_knowledge.py         # 零拷贝知识库迁移与冷启动就绪检查
│   ├── package_skill_zip.py         # 一键打包多平台投稿 ZIP（根目录自带 SKILL.md）
│   └── bid-scripts/                 # 自动化 Python 脚本（提取/组装/搬运/页码/质检）
│       └── check/                   # DOCX 对比、PDF 导出、页面渲染与裁剪辅助脚本
├── knowledge/                       # 企业私有知识库骨架（内容已被 .gitignore 忽略）
│   ├── company-qualifications/      # 营业执照、认证、荣誉、人员证书与社保
│   ├── products/                    # 产品规格、白皮书、手册、原生高清图、检测报告
│   ├── pricing/                     # 当期报价表（严分对外价与内部底价）
│   ├── cases/                       # 历史合同原件、验收报告、公开案例集
│   ├── historical-bids/             # 历史直投/渠道标书、历史发标稿与参数参考
│   ├── standards/                   # 法律法规与行业/国家标准原文
│   └── templates/                   # 公司封面、页眉页脚与参考排版母本
└── projects/                        # 活跃投标项目工作区（内容已被 .gitignore 忽略）
```

---

## 一分钟快速接入与知识库迁移

### 方式一：给你的 AI Agent 一句话自动装（最省心）

把下面这段话直接发给 Claude Code / Codex / Antigravity / Cursor / WorkBuddy 等任意 Agent：

> 请帮我克隆 `https://github.com/zhujiaojiang/junjiebidding-skill.git`，安装 `tools/bid-scripts/requirements.txt` 依赖，然后用 `python tools/onboard_knowledge.py --source "<我现有的公司和产品资料文件夹路径>" --mode index-only` 为我零拷贝建立本地知识库索引，完成后运行 `python tools/onboard_knowledge.py --check` 告诉我准备好了哪些资料。

### 方式二：一行命令接入 `skills.sh` 生态

```bash
npx skills add zhujiaojiang/junjiebidding-skill
```

### 方式三：国内 Skill 平台直接导入投稿包 ZIP

前往 [Releases](https://github.com/zhujiaojiang/junjiebidding-skill/releases) 下载 `junjiebidding-skill-v1.1.0.zip`（ZIP 根目录直接平铺 `SKILL.md`、`references/`、`templates/`、`scripts/`），可直接上传或导入**千问办公、腾讯 WorkBuddy、SkillHub** 等支持标准 Skill 包的平台。你也可以本地一键重新打包：

```bash
python tools/package_skill_zip.py --version v1.1.0
```

### 方式四：手动克隆与已有资料零拷贝迁移

```bash
git clone https://github.com/zhujiaojiang/junjiebidding-skill.git
cd junjiebidding-skill
pip install -r tools/bid-scripts/requirements.txt

# 推荐：零拷贝扫描你现有的杂乱公司/产品/合同文件夹，自动分类生成本地索引（不搬动也不复制原文件）
python tools/onboard_knowledge.py --source "D:/我的公司资料" --mode index-only

# 或者：自动按 7 大分类复制到 knowledge/ 目录
python tools/onboard_knowledge.py --source "D:/我的公司资料" --mode copy

# 随时检查冷启动资料缺口
python tools/onboard_knowledge.py --check
```

- 不论使用 `index-only` 还是 `copy`，生成的 `knowledge/LOCAL_INDEX.md`、`knowledge/local_index.json` 以及你放入 `knowledge/`、`projects/` 的全部私有文件都被 `.gitignore` 默认拦截，绝不会被误推到 GitHub。
- 说明：部分脚本（`auto_fit_excel.py`、`report_page_numbers.py` 及 `check/export_pdf.py`）依赖 Windows 下的 Microsoft Office/WPS COM 接口（`pywin32`）；文本提取、DOCX 组装、格式校验、页码引用断言与包完整性校验可在通用 Python 环境运行。

### 加载后直接用自然语言指挥 Agent

| 场景 | 示例指令 |
|---|---|
| 标书分析 | `分析 projects/某项目/01_采购文件/招标文件.pdf，输出 5 个 Sheet 的分析表和强制条款追踪表，不要替我决定是否投标` |
| 商务标梳理 | `基于已完成的标书分析，检索 knowledge/ 里的公司资质与合同，生成材料缺口清单` |
| 技术标编写 | `按评分表主观满分要素编写技术方案和点对点响应表，产品参数必须溯源到 knowledge/products/` |
| 组装与核页码 | `按官方格式搬运模板并组装响应文件，定稿后回填真实页码并断言不符为 0` |
| 评标视角自查 | `切换到评标专家视角对成品做逐项判档自查，在对话里输出六段式报告` |
| 甲方编参数 | `参考我方已核实优势和客户历史发标格式，起草本项目的采购需求与五列评分标准` |

---

## 配套脚本清单（`tools/`）

| 脚本 | 作用 |
|---|---|
| `tools/onboard_knowledge.py` | **零拷贝知识库迁移**（`--source` 智能分类建索引）与 `--check` 冷启动就绪检查 |
| `tools/package_skill_zip.py` | 一键打包符合多平台根目录 `SKILL.md` 规范的独立投稿 ZIP |
| `tools/check_repo_health.py` | 零依赖仓库健康与隐私/路径正则审计 |
| `tools/bid-scripts/extract_text.py` | 批量提取 PDF/DOCX/DOC/TXT/MD/CSV 文本并输出提取报告 |
| `tools/bid-scripts/index_materials.py` | 构建本地资料库索引 |
| `tools/bid-scripts/auto_fit_excel.py` | Excel COM AutoFit 后处理（收紧短列、恢复长文本列、自适应行高） |
| `tools/bid-scripts/auto_number_headings.py` | 标题自动编号辅助 |
| `tools/bid-scripts/build_response_docx.py` | 将 Markdown 中间稿按标书排版规范组装为 DOCX |
| `tools/bid-scripts/copy_official_form.py` | 按唯一锚点从官方 DOCX 克隆原段落与原表格并填值 |
| `tools/bid-scripts/report_page_numbers.py` | 驱动 Word/WPS 获取标题→真实页码映射表 |
| `tools/bid-scripts/validate_page_refs.py` | **页码硬断言**：比对目录/导航表/汇总表/偏离表页码与真实页码 |
| `tools/bid-scripts/validate_docx_format.py` | 排版门禁（字体、字号、行距、缩进、分页） |
| `tools/bid-scripts/validate_bid_package.py` | 最终包完整性门禁（强制条款、残留占位符、必交项） |
| `tools/bid-scripts/check/*.py` | 表单比对、PDF 导出、文本提取、页面映射、页摘要、页面渲染与裁剪 |

---

## 仓库自检

```bash
python tools/check_repo_health.py
```

该脚本零第三方依赖，自动完成 4 项检查：
1. 全部 Python 脚本语法编译；
2. 模板状态枚举与 `tools/bid-scripts/bid_contract.json` 一致性；
3. Markdown 内部相对链接与脚本引用可达性；
4. 敏感路径 / 品牌 / 客户 / 联系方式正则审计。

---

## 免责声明与许可

- 本项目提供的规则、模板与脚本仅作为投标工作流与质量核查辅助工具，不构成法律意见或中标保证。最终递交前请务必由具备资质的人员复核商务条款、报价、签章与资格材料真实性。
- 采用 [MIT License](LICENSE) 开源协议。

---

如果这套本地化投标工程体系对你有启发或省下了加班时间，欢迎点个 **Star** ⭐ 支持，也欢迎通过 Issue / PR 分享更多行业的实战避坑经验！
