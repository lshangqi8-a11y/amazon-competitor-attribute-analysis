# Amazon Competitor Attribute Analysis

Cursor Skill：从 Excel「属性分析」表，按标题+卖点提炼竞品属性，写回同一源文件（或占用时另存）。全类目通用。

仓库地址：https://github.com/lshangqi8-a11y/amazon-competitor-attribute-analysis

## 同事安装

1. Clone 本仓库，用 **Cursor** 打开项目根目录  
2. 安装依赖：

```bash
pip install -r .cursor/skills/amazon-attribute-analysis/requirements.txt
```

3. 准备源 `.xlsx`：须含子表 **属性分析**，且有列 **ASIN / 商品标题 / 产品卖点**（ASIN 请自行保证唯一）  
4. 在 Cursor 对话中说明使用 Skill `amazon-attribute-analysis`，并给出你的 Excel 路径  

## 标准执行路径（唯一）

```
read_source.py → AI 模块A（可分批）→ AI 模块B（全量）→ write_results.py
```

- **不要**使用任何关键词/启发式脚本冒充分析结果  
- **大批量**：模块 A 建议每批 **15～20** 个 ASIN，合并全部 `asin_profiles` 后再做模块 B  
- **写回**：默认覆盖源文件；若文件被 Excel 打开导致失败，自动另存为 `原名_属性分析结果.xlsx`  

细则见：

- `.cursor/skills/amazon-attribute-analysis/SKILL.md`
- `.cursor/skills/amazon-attribute-analysis/references/analysis-rules.md`

## 数据范围

仅分析「商品标题」+「产品卖点」。详情页其它字段不在本 Skill 范围内。

## 本地脚本

```bash
python .cursor/skills/amazon-attribute-analysis/scripts/read_source.py "你的文件.xlsx" -o source.json

# AI 产出完整 analysis.json 后：
python .cursor/skills/amazon-attribute-analysis/scripts/write_results.py "你的文件.xlsx" analysis.json

# 或指定输出路径：
python .cursor/skills/amazon-attribute-analysis/scripts/write_results.py "你的文件.xlsx" analysis.json -o "结果.xlsx"
```

## 测试

```bash
python -m unittest discover -s .cursor/skills/amazon-attribute-analysis/tests -v
```
