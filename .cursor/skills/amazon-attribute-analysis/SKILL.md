---
name: amazon-attribute-analysis
description: >-
  通用 Amazon 竞品属性分析（产品开发视角）：从用户指定的源 .xlsx「属性分析」表读取 ASIN、商品标题、产品卖点，
  提炼产品/功能/配件事实，计算出现次数与频率后写回同一源文件。全类目通用，无类目硬编码。
  Use when the user asks for Amazon attribute analysis, 属性分析, competitor attribute
  extraction for product development, 产品属性/功能属性/配件属性, or category-agnostic
  listing fact extraction from Excel.
---

# Amazon Attribute Analysis（全类目 · 产品开发视角）

从用户指定的 **源 Excel** 读取「属性分析」，提炼三维属性后 **写回同一源文件**。

**硬性约束：跨产品类目通用。** 禁止写死任何具体类目/商品知识。只能根据当前「商品标题 + 产品卖点」自适应分析。

**分析立场：** 服务产品开发定规格/定功能/定配件标配，不是做 Listing 摘要或选品推荐。

## 执行流程

```
用户指定的源 .xlsx（原地写回）
→ scripts/read_source.py
→ AI 按 references/analysis-rules.md 产出三维 JSON
→ scripts/write_results.py 写回同一源文件
```

### 1. 读取

```bash
python scripts/read_source.py "PATH/TO/source.xlsx" -o source_records.json
```

规则：仅 `.xlsx`；Sheet 名完全等于 `属性分析`；按表头名读 `ASIN` / `商品标题` / `产品卖点`；空 ASIN 跳过；N = 有效 ASIN 数。

### 2. AI 分析

**必须先读** [references/analysis-rules.md](references/analysis-rules.md)。

```json
{
  "product_attributes": [
    {
      "category": "比较维度",
      "attribute": "具体取值",
      "supporting_asins": ["..."]
    }
  ],
  "function_attributes": [],
  "accessory_attributes": []
}
```

可选辅助字段（不写进 Excel，仅帮助分析质量）：`fact_kind`、`form_segment`、`evidence`。

**不要**计算 count / frequency / N。

`category` 必须统一、简短、可复用（同类事实用同一类别名，禁止近义类别散落）。

#### 大数据量

ASIN >40 时可分批抽取，再按 `维度表 + category + attribute` 合并，`supporting_asins` 取并集。

### 3. 写回源表

```bash
python scripts/write_results.py "PATH/TO/source.xlsx" attribute_analysis.json
```

**必须写回用户指定的源文件路径**，不要默认另存副本（除非用户明确要求）。

脚本负责：校验 ASIN、去重、算 count/frequency、删除并重建三张结果表、插在「属性分析」后。不修改「属性分析」内容及其他业务 Sheet。

结果表**仅**四列：

| 属性类别 | 属性描述 | 出现次数 | 出现频率 |

行排序（程序）：按「属性类别」归组；类别按组内最高频率降序；组内按频率、次数降序。

## 程序 vs AI

| 程序 | AI |
|---|---|
| 源文件读写、表头定位 | 事实发现、三维归类 |
| ASIN 校验与去重 | 类别名统一与标准化 |
| count / frequency、类别归组排序 | supporting_asins 判断 |
| Sheet 写入与顺序 | （可选）形态分流/事实分级 |

## 红线

1. 不写死类目属性模板  
2. 不按常识补全未出现的事实  
3. 不为某次测试商品 hardcode  
4. 兼容 ≠ 包装标配  
5. 结果表不得增加四列以外的展示字段  

## 明确不做

飞书、在线抓取、数据库、RAG、多 Agent、Web UI、图片分析、Listing 生成、选品/价格/销量/BSR 分析、类目专用规则。

## 验收自检

- [ ] 写回用户指定源文件；「属性分析」原文不变  
- [ ] 结果仅四列；类别归组整齐  
- [ ] supporting_asins ⊆ 输入；统计由程序计算  
- [ ] 三表位置正确；重复运行不堆 Sheet  
