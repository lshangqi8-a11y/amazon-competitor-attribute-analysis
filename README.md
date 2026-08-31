# Amazon Competitor Attribute Analysis

Cursor Skills：从 Excel 提炼竞品 **产品属性 / 功能属性 / 配件属性**，写回源文件（或占用时另存）。全类目通用。

**仓库：** https://github.com/lshangqi8-a11y/amazon-competitor-attribute-analysis

---

## 选哪个版本？（请先看这里）

| | **V1 稳定版** | **V2** |
|--|---------------|--------|
| Skill 名称 | `amazon-attribute-analysis` | `amazon-attribute-analysis-v2` |
| 目录 | `.cursor/skills/amazon-attribute-analysis/` | `.cursor/skills/amazon-attribute-analysis-v2/` |
| 源表 | 必须有「属性分析」 | 必须有「属性分析」（**无则停止并提醒**；不读 `US`） |
| 读列 | ASIN、商品标题、产品卖点 | ASIN、**SKU**、**详细参数**、商品标题、产品卖点 |
| 适用 | 只有标题+卖点的旧表 | 卖家精灵等导出的五列表 |
| 维护 | **冻结稳定，勿随意改** | 新需求迭代在此目录 |

**共同点：** 宽表 `ASIN | 核心属性1…N`；同一 ASIN 对某属性最多计 1 次；模块 A 提炼 → 模块 B 归维 → 程序算频率。

对话里请**写明 Skill 全名**，避免跑错版本。

---

## 同事安装

1. Clone 本仓库，用 Cursor 打开项目根目录  
2. 安装依赖（两版相同）：

```bash
pip install -r .cursor/skills/amazon-attribute-analysis/requirements.txt
pip install -r .cursor/skills/amazon-attribute-analysis-v2/requirements.txt
```

3. 准备源 `.xlsx`：子表名必须是 **属性分析**  
4. 对话示例：

```text
使用 amazon-attribute-analysis-v2，分析文件：D:\path\竞品.xlsx
```

或稳定三列版：

```text
使用 amazon-attribute-analysis，分析文件：D:\path\竞品.xlsx
```

## V2 流程摘要

```
read_source.py → AI 模块A（建议每批 5～8 ASIN）→ AI 模块B（全量）→ write_results.py
```

无「属性分析」子表会直接失败并提示；不会去读 `US` 表。

## 测试

```bash
python -m unittest discover -s .cursor/skills/amazon-attribute-analysis/tests -v
python -m unittest discover -s .cursor/skills/amazon-attribute-analysis-v2/tests -v
```
