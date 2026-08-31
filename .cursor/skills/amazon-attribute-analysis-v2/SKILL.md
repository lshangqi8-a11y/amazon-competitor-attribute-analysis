---
name: amazon-attribute-analysis-v2
description: >-
  V2全类目通用 Amazon 竞品属性分析：仅读取子表「属性分析」的五列(ASIN/SKU/详细参数/商品标题/产品卖点)；
  无「属性分析」则停止并提醒；不读取US等其它表。
  模块A纯事实提炼；模块B归维同义合并；程序按ASIN计频率后写回。与V1并存。
  Use when 属性分析v2, 五列, SKU, 详细参数, 单ASIN属性分析, core attributes,
  competitor attribute analysis v2, category-agnostic Excel analysis.
---

# Amazon Attribute Analysis V2（五列事实提炼 → 三维汇总）

> **V2（与稳定版并存）**：Skill 名 `amazon-attribute-analysis-v2`。  
> 稳定三列版是 `amazon-attribute-analysis`（勿改 V1 目录）。本版读五列；无「属性分析」子表则停止提醒，不读 `US`。

与稳定版 `amazon-attribute-analysis`（V1）**并存**。本 Skill 读五列；V1 仍读三列「属性分析」表。

写回用户指定的 **源 Excel**。中文为主。禁止类目写死。

**数据范围**：同一行的 **SKU + 详细参数 + 商品标题 + 产品卖点** 均为事实依据。不读 Brands/Sellers 等其它表；不靠常识补全。

细则：[references/analysis-rules.md](references/analysis-rules.md)

## 两模块

1. **模块 A**：纯事实提炼 → 中文 `core_attributes`（不做归维/评价/跨 ASIN 合并）  
2. **模块 B**：归维 + 中文同义合并 → 产品/功能/配件；程序算次数/频率  

**计数铁律**：同一 ASIN 对某属性最多计 **1** 次（不论该事实出现在 SKU / 详细参数 / 标题 / 卖点的几次）。

## 标准流程

```
源.xlsx → read_source.py → AI（模块A，可分批）→ AI（模块B，全量）→ write_results.py 写回
```

禁止用关键词脚本代替模块 A/B。

### 1. 读取

**只读子表「属性分析」**（表名固定；不读 `US` / Brands / Sellers 等，避免并存时误跑或重复）。

该表须含五列：`ASIN | SKU | 详细参数 | 商品标题 | 产品卖点`

- 无「属性分析」→ **立即停止**并提醒用户把五列数据放到该子表  
- 有表但缺列 → 停止并列出缺列  

```bash
python scripts/read_source.py "PATH/TO/source.xlsx" -o source.json
```

### 2. 模块 A（大批量必须分批）

- 常态 50～200 ASIN、上限约 500；五列全文较长  
- **默认每批 5～8 个 ASIN**（卖点特长则 3～5）  
- 每批落盘 `profiles_batch_XX.json`，全部合并为完整 `asin_profiles`  
- 单 ASIN 内跨列去重后再输出  

### 3. 模块 B（全量一次）

输入合并后的全部 `asin_profiles`，再归维合并。

### 4. 写回

```bash
python scripts/write_results.py "PATH/TO/source.xlsx" analysis.json
```

占用失败则另存 `原名_属性分析结果.xlsx`；可用 `-o` 指定路径。

### AI 输出 JSON

```json
{
  "asin_profiles": [
    {
      "asin": "B0EXAMPLE01",
      "core_attributes": ["中文事实1", "中文事实2"]
    }
  ],
  "product_attributes": [
    {
      "category": "材质",
      "attribute": "超细纤维拖头",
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
单ASIN属性分析   ← ASIN | 核心属性1…N（空=无；无单独 SKU 列）
产品属性
功能属性
配件属性
```

汇总：`属性类别 | 属性描述 | 出现次数 | 出现频率`

## 红线

1. 宽表只用「核心属性k」，不把 SKU/材质等做成特殊列  
2. 模块 A 不得漏抽四列正文中已有客观事实；不输出品牌  
3. 无类目 hardcode；无关键词脚本冒充分析  
4. 「无」不参与汇总；占比按 ASIN 覆盖率  

## 验收

- [ ] 一行一 ASIN；核心属性1…N；空为无  
- [ ] 盖住原文后能覆盖主要客观信息  
- [ ] 同一事实跨列只保留一条；汇总按 ASIN 计 1  
- [ ] 三张汇总由模块 B；频率由程序计算  
- [ ] V1 目录未被改动  
