# order-convert

RX 基片 / RX 模块 / Kolkata PO 原单 → U9 成品单的纯规则转换工具。

当前版本：**v2.2.0**（以 `SKILL.md` frontmatter 的 `version` 为准）。

## 核心原则

成品单和模板只用于前期总结规律，运行时**绝不读取**。脚本只从原单 + 品名对照表按规则新建工作簿。换一批原单仍然可用。

## 仓库内容

| 路径 | 用途 |
|---|---|
| `SKILL.md` | WorkBuddy 技能描述、完整规则、用法、实测结果 |
| `scripts/rx_generator.py` | RX 基片 / 基片2 纯生成器 |
| `scripts/module_converter.py` | RX 模块 / PO 转换器，输出两个 sheet |
| `scripts/validate.py` | 与已知成品逐格对比，仅测试用 |
| `references/RX制单规则.md` | 制单规则主文档 |
| `references/结构与坐标映射.md` | 原单结构、坐标映射、T1–T7 表型说明 |
| `docs/任务总结.md` | 本次任务版本演进与验证结果 |

## 安装

```bash
python -m pip install openpyxl xlrd
git clone https://github.com/Aaron-YuchengZhu/order-convert.git
```

作为 WorkBuddy 技能使用：把整个仓库内容放到 `~/.workbuddy/skills/order-converter/` 即可。技能描述开头带 `【v2.2.0】`，便于在技能列表里识别版本。

## 快速使用

```bash
# RX 基片：不传 --out 时输出「原文件名_改.xlsx」到原单同目录
python scripts/rx_generator.py --source "RX基片原单.xlsx" --mapping "基片对照表.xlsx"

# RX 模块 / PO：.xls / .xlsx 均可，自动遍历所有 sheet
python scripts/module_converter.py --source "PO.xls"

# 指定输出路径
python scripts/module_converter.py --source "RX模块原单.xlsx" --out "成品.xlsx"

# 只看识别结果，不写文件
python scripts/module_converter.py --source "PO.xls" --dry-run
```

模块转换器输出一个 xlsx 两个 sheet：

- `Sheet1`：球光表（`BASE CURVE` / `BASE / DIA` / `BASE` + 直径列）
- `Sheet2`：横向表（`Base` / `BASE1`，Base 规格为数字）

## 关键规则

1. 表形按表头内容判别，不只看 `Base` 标签：Base 行右侧是直径文本 → 球光表；是数字 base 规格 → 横向表。
2. 直径横纵双向扫描：表头 `70 mm Dia` / `75 mm Dia` 各拆一表；base 行头内嵌 `/65`、`/65mm`（如 `12.00/65mm`）也拆一表。
3. 球光表每个 dia 独立成表，A17 起横排，3 列一组；`TOTAL` 紧贴最后一行数据，空行不占位。
4. 横向表第一张分 LR 落 A10，第二张不分 LR 落 A23，第三张起按源表顺序从已占用最大行 +2 顺延。
5. 分 LR 的 Base 规格两两合并；`BASE1` 不合并，按原单每列一个规格，数量同列。
6. 所有 base 数字统一两位小数：`Plano` → `0.00`，`2` → `2.00`。
7. `Grand Total` 删除，`Total` 只留标签、清数量。

## 验证结果

- RX 基片原单 15 张表：7745 格相同 / 22 格差异（99.72%）。
- RX 模块原单：27 个球光子表（9 有量）、24 个横向块（17 有量）。
- Kolkata PO（`.xls`，13 个 sheet）：17 个球光子表（15 有量）、12 个横向块（12 有量）。
- `1.56 SF DCT SINGLE VISION` 正确拆为 70 / 75 / 65 三张球光表。
- `rx_generator.py` 对模块 / PO 表全部跳过，不再误识别。

回归测试：

```bash
python scripts/validate.py \
  --source "RX基片原单.xlsx" \
  --finished "RX基片.xlsx" \
  --mapping "基片对照表.xlsx"
```

## 版本演进

| 版本 | 关键变化 |
|---|---|
| v2.0.0 | 改名 `order-converter`；模块输出 Sheet1 + Sheet2；TOTAL 上移、空行不占位；输出自动命名「原文件名_改.xlsx」 |
| v2.1.0 | 支持 `.xls`；遍历所有 sheet；Base 列 A/B/C 自适应；BASE CURVE 单列组；dia 列动态扫描 |
| v2.1.1 | Base 行右侧是直径时判为球光表，不再误判成长表 |
| v2.2.0 | base 数字两位小数；`BASE1` 不合并；横纵双向查直径，`/65` 也拆表 |

## 数据说明

仓库不含客户 PO 原单、成品单和品名对照表，避免泄露业务数据。运行脚本时请自行提供这些输入文件。
