---
name: amazon-attribute-analysis
description: >-
  【V1稳定版】全类目通用 Amazon 竞品属性分析：从源xlsx「属性分析」读取ASIN/商品标题/产品卖点；
  模块A对单ASIN做中文核心属性纯事实提炼；模块B归维同义合并；程序算频率后写回。
  五列(SKU/详细参数)请用 amazon-attribute-analysis-v2。
  Use when 属性分析, 单ASIN属性分析, 核心属性, fact extraction, synonym merge,
  competitor attribute analysis, category-agnostic Excel analysis.
---

# Amazon Attribute Analysis（V1 稳定版 · 三列）

> **稳定版**：仅 `ASIN + 商品标题 + 产品卖点`。五列场景请用并列 Skill **`amazon-attribute-analysis-v2`**，勿改本目录。

写回用户指定的 **源 Excel**。中文为主。禁止类目写死。

**数据范围（标准边界）**：仅「商品标题」+「产品卖点」。不读详情规格表、A+、后台字段。原文未写明的不补。

细则必须先读：[references/analysis-rules.md](references/analysis-rules.md)

## 两模块

1. **模块 A（纯事实提炼）**：完整性优先，只抽中文 `core_attributes`，不做归维/评价/跨 ASIN 合并  
2. **模块 B（汇总）**：归维 + 中文同义合并 → 产品/功能/配件；程序算次数/频率  

## 标准流程（唯一路径）

```
源.xlsx → read_source.py → AI（模块A，可分批）→ AI（模块B，全量）→ write_results.py 写回
```

禁止用关键词脚本/启发式词典代替模块 A/B。

### 1. 读取

```bash
python scripts/read_source.py "PATH/TO/source.xlsx" -o source.json
```

### 2. 模块 A（大批量必须分批）

- **建议每批 15～20 个 ASIN**（标题+卖点长时再缩小）
- 每批只产出该批的 `asin_profiles`
- 全部批次跑完后，合并为一个完整 `asin_profiles`（覆盖源表全部有效 ASIN）
- 分批时仍遵守 analysis-rules；不要跨批提前做同义合并

### 3. 模块 B（全量一次）

- 输入：合并后的全部 `asin_profiles`
- 输出：`product_attributes` / `function_attributes` / `accessory_attributes`
- 不要在未完成模块 A 时做模块 B

### 4. 写回

```bash
python scripts/write_results.py "PATH/TO/source.xlsx" analysis.json
```

若源文件被 Excel 占用导致写入失败，程序会自动另存为同目录：

`原文件名_属性分析结果.xlsx`

也可手动指定：

```bash
python scripts/write_results.py "PATH/TO/source.xlsx" analysis.json -o "PATH/TO/另存.xlsx"
```

### AI 输出 JSON

```json
{
  "asin_profiles": [
    {
      "asin": "B0EXAMPLE01",
      "core_attributes": ["中文事实1", "中文事实2", "中文事实3"]
    }
  ],
  "product_attributes": [
    {
      "category": "材质",
      "attribute": "毛绒外表",
      "supporting_asins": ["B0EXAMPLE01", "B0EXAMPLE02"]
    }
  ],
  "function_attributes": [],
  "accessory_attributes": []
}
```

### Excel 结果表

```
属性分析
单ASIN属性分析   ← ASIN | 核心属性1…N（N=本批最长；空位=无）
产品属性
功能属性
配件属性
```

汇总表：`属性类别 | 属性描述 | 出现次数 | 出现频率`

## 程序 vs AI

| 程序 | AI |
|---|---|
| Excel I/O | A：单 ASIN 纯事实提炼（求全、求准） |
| 生成核心属性1…N，空位填无 | B：归维 + 中文同义合并 |
| count / frequency；文件占用时另存 | supporting_asins |

## 红线

1. 单 ASIN 只用「核心属性k」中性列，不预判功能/材质列名  
2. 模块 A 不做分析结论，但**不得漏抽原文已有客观事实**  
3. 无类目 hardcode；无关键词脚本充当分析结果  
4. 「无」不参与汇总  
5. 源表 ASIN 唯一性由使用方保证  

## 验收

- [ ] 一行一 ASIN；核心属性1…N；空为无  
- [ ] 盖住原文后，核心属性仍能覆盖该 Listing 主要客观信息  
- [ ] 三张汇总由模块 B 归维合并；频率由程序计算  
- [ ] 换类目模板约定不变仍可运行  
- [ ] 大批量已分批完成模块 A，再全量模块 B  
