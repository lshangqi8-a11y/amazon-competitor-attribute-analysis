# Amazon Competitor Attribute Analysis

Cursor Skill：从 Excel「属性分析」表提炼竞品 **产品属性 / 功能属性 / 配件属性**，并写回同一源文件。全类目通用。

## 同事使用

1. 用 Cursor 打开本仓库
2. 安装依赖：

```bash
pip install -r .cursor/skills/amazon-attribute-analysis/requirements.txt
```

3. 在对话中使用 Skill `amazon-attribute-analysis`，并指定你的 `.xlsx` 源文件

## 本地脚本（可选）

```bash
python .cursor/skills/amazon-attribute-analysis/scripts/read_source.py "你的文件.xlsx" -o source.json
# AI 产出 attribute_analysis.json 后：
python .cursor/skills/amazon-attribute-analysis/scripts/write_results.py "你的文件.xlsx" attribute_analysis.json
```

## 测试

```bash
python -m unittest discover -s .cursor/skills/amazon-attribute-analysis/tests -v
```
