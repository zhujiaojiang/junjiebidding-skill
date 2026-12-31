---
name: junjiebidding
version: 1.1.0
display_name: JunJie Bidding 招投标全流程专家
display_name_en: JunJie Bidding Assistant
description: 跨行业通用招投标全流程 Skill（bidding / tender / RFP / proposal）：支持招投标、投标、标书、应标、招标文件解析、采购需求与评分表编制、技术标、商务标、偏离表、废标项追踪、本地资质与业绩匹配、报价红线管控、官方格式搬运、Word 真实页码核对、评标视角自查及签章递交核查。自带零拷贝知识库迁移工具（onboard_knowledge.py）与确定性 Python 质检脚本。普通文档编辑不因此进入完整投标流程。
description_zh: 跨行业通用招投标全流程 Skill：支持甲方采购参数与评分标准编制，以及乙方解标分析、本地资质业绩匹配、报价红线管控、技术响应、官方模板搬运、Word 真实页码断言与评委视角自查，自带零拷贝本地知识库迁移脚本。
description_en: Cross-industry local-first bidding and tender workflow Skill covering RFP parameter drafting, bid analysis, qualification/case matching, official DOCX template cloning, real Word page-number assertions, evaluator-perspective self-review, and zero-copy local knowledge onboarding.
---

> **规则与资料入口**：仓库根目录（见根目录 `AGENTS.md`）。包内入口相对本文件所在目录解析；私有企业知识库位于 `knowledge/`（支持通过 `tools/onboard_knowledge.py --source "<已有资料目录>" --mode index-only` 零拷贝一键接入），当前项目工作区位于 `projects/<项目名>/`，配套脚本位于 `tools/bid-scripts/`。

> **首次冷启动指引**：若检测到 `knowledge/` 为空且无 `knowledge/LOCAL_INDEX.md`，请先主动询问用户「是否已有存放公司资质、产品手册、报价表或历史合同的本地文件夹？给我路径即可零拷贝建索引，无需搬运文件」，然后执行 `python tools/onboard_knowledge.py --source "<路径>" --mode index-only`。

# 招投标技能包

**执行入口：[主路由](主路由.md)**。先依据下图定位角色与操作范围，再读主路由对应规则及命中的子模块；不按编号默认跑完所有模块。

```mermaid
flowchart LR
    R[用户请求] --> S{主路由<br/>角色与范围}
    S -->|甲方编需求与评分| A[1 招标参数]
    S -->|乙方从头应标| B[2 标书分析]
    S -->|乙方续作| C[读投标工作台<br/>从未完成单元接手]
    S -->|局部改稿或打印| D[3 商务 · 4 技术 · 5 组装]
```

乙方应标的主线是：**先抄官方格式，再并行生产内容，最后过三道闸**。

| 段 | 内容 | 能否并行 |
|---|---|---|
| 阶段 3 | 定框架与口径：S-01 骨架、R-01 人员真源、R-02 条款真源、R-03 报价测算 | 串行闸 |
| 阶段 4/5 | A 段商务、B 段技术 | **可多执行者并行** |
| 阶段 6/7/8 | M-01 组装、P-01 冻结+页码、F-01 终检四查 | 串行闸 |

并行切分与接力规则看[并行与接力](references/并行与接力.md)，终检看[评标视角终检](references/评标视角终检.md)（评分逐项判档与估分走[评标视角自查](6.评标视角自查.md)），文件夹与归档看[项目文件夹规范](references/项目文件夹规范.md)。

## 五条生产纪律（动笔前先看，细则在各文件）

| 纪律 | 一句话 | 细则位置 |
|---|---|---|
| 素材只用原图 | 厂商给了 Word/PPT 就取内嵌原生图，不从 PDF 截；渲染与截图不作为选项；换图后验清晰度 | [技术响应](4.技术响应.md)「材料与承诺的边界」 |
| 标题三目的 | ①符合招标格式 ②便于专家翻阅 ③踩分；格式标题一字不改，**不另加结论句**；无得分价值的材料不挂图注 | [成品格式与交付门禁](references/成品格式与交付门禁.md) |
| 主观分按满分写 | 先抄评分表主观项 → 列满分要素（评委心里有、招标不写）→ 逐要素写到可考核，不按最低要求交差 | [技术响应](4.技术响应.md)「第七步」 |
| 页码盖章放定稿 | 编辑阶段不跑页码、不排 TOC、不核签章位；定稿时一次跑完并用 `validate_page_refs.py` 断言「不符 0」 | [组装交付](5.组装交付.md) |
| 评标视角必做 | 内容定稿后必跑逐项自查：条款落点表 → 评分逐项判档 → 六项专项扫描；六段式报告在对话内输出、不落单独文件；**未跑不得宣布「可交付」** | [评标视角自查](6.评标视角自查.md) |

查看整体执行顺序、资料依赖或模块返回关系时，打开[流程总览](流程总览.md)。图中的节点和边用于导航；具体条款、证明、状态和工具要求仍读取对应MD原文。只加载当前任务所需子模块、reference和模板，已有明确授权不重新询问。

本文件只做发现入口，**不重复列举包内结构**——包内文件清单、references、templates、脚本链一律由 `主路由.md` 单独维护。
