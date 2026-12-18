# order-convert

RX 基片 / 模块 / PO 原单 → U9 成品单的纯规则转换工具。

当前版本：**v2.2.0**（见 `SKILL.md` frontmatter）。

## 仓库内容

- `SKILL.md`：WorkBuddy 技能描述、规则、用法
- `scripts/rx_generator.py`：RX 基片/基片2 生成器
- `scripts/module_converter.py`：RX 模块 / PO 转换器
- `scripts/validate.py`：逐格对比测试脚本
- `references/`：规则与坐标映射文档
- `docs/任务总结.md`：本次任务的完整总结

## 核心原则

成品单/模板只用于前期总结规律，运行时绝不读取。所有生成脚本只从原单 + 品名对照表按规则新建工作簿。

## 快速使用

```bash
python -m pip install openpyxl xlrd

# RX 基片（不传 --out 时输出「原文件名_改.xlsx」）
python scripts/rx_generator.py --source "RX基片原单.xlsx" --mapping "基片对照表.xlsx"

# RX 模块 / PO（.xls / .xlsx，遍历所有 sheet）
python scripts/module_converter.py --source "PO.xls"
```

模块转换器输出一个 xlsx 两个 sheet：

- `Sheet1`：球光表（BASE CURVE / BASE+直径列）
- `Sheet2`：横向表（Base / BASE1）

## 最新能力（v2.2.0）

- `.xls` 与 `.xlsx` 直接读取，遍历所有 sheet
- Base 标签列 A/B/C 自适应
- 表形判别：Base 行右侧是直径 → 球光表；是数字 base 规格 → 横向表
- 直径横纵双向扫描：表头直径列 + base 行头内嵌 `/65`
- base 数字统一两位小数，`Plano` → `0.00`
- `BASE1` 不合并单元格，按原单每列一个规格
- 实测 PO：17 个球光子表（15 有量）+ 12 个横向块（12 有量）

## 测试

```bash
python scripts/validate.py \
  --source "RX基片原单.xlsx" \
  --finished "RX基片.xlsx" \
  --mapping "基片对照表.xlsx"
```

注意：仓库不含客户 PO 原单和成品单，避免泄露业务数据。
