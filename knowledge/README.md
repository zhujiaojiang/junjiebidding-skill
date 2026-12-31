# 企业私有知识库（knowledge/）

本目录用于存放**贵单位自己的私有售前与投标资料**。

> **隐私保护**：根目录 `.gitignore` 已默认忽略本目录下除 `README.md` 和 `.gitkeep` 之外的所有文件，防止公司资质、产品手册、报价底价和客户合同被误推送到 GitHub。提交前仍建议运行 `git status` 复核。

## 目录结构

| 子目录 | 存放内容 | Agent 用途 |
|---|---|---|
| [`company-qualifications/`](company-qualifications/README.md) | 营业执照、体系认证、荣誉、人员证件与社保 | 资格审查与商务资质匹配 |
| [`products/`](products/README.md) | 产品规格参数、白皮书、用户手册、原生高清证明图、检测报告 | 技术响应与参数溯源 |
| [`pricing/`](pricing/README.md) | 当期产品/服务报价表 | 报价测算与对外价红线管控 |
| [`cases/`](cases/README.md) | 历史合同原件、中标通知书、验收报告、公开案例集 | 业绩四门槛核验与案例佐证 |
| [`historical-bids/`](historical-bids/README.md) | 历史直投/渠道标书、历史发标稿与主导参数 | 写法、结构和材料定位参考 |
| [`standards/`](standards/README.md) | 法律法规与行业/国家标准原文 | 标准编号与条款反幻觉核对 |
| [`templates/`](templates/README.md) | 常用封面、页眉页脚与版式参考母本 | 版式风格参考 |

## 15 分钟冷启动清单

首次使用无需一次性整理完所有历史资料，先放以下 4 样即可跑通完整流程：

1. `company-qualifications/`：营业执照扫描件 + 常用体系认证（如有）+ 核心团队简历/证书清单；
2. `products/<主力产品名>/`：1 份规格参数表 + 1 份产品白皮书或用户手册；
3. `pricing/`：1 份标注了更新日期的当期产品报价表（区分对外价与内部价）；
4. `cases/`：2—3 份最具代表性的历史合同原件（PDF 含首页、金额页、内容清单页、签章页）。

## 构建本地资料索引（可选）

资料放好后，可运行以下命令扫描生成索引文件（仅存本地）：

```bash
python tools/bid-scripts/index_materials.py
```
