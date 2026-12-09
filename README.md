# 功能点梳理（IFPUG）

依据 GB/T 42449—2023《系统与软件工程 功能规模测量 IFPUG 方法》编制和复核软件功能点清单的 Codex 技能。

- **编制清单**时，从用户能独立完成的业务操作和可识别的逻辑数据出发，识别五类功能。
- **复核清单**时，将条目追溯到界面、接口和实际读写的数据。编号、数据引用、字段数、复杂度及分类汇总可用脚本检查。
- **交付结果**时，可先给出列表供确认，也可直接输出八列 Excel 主表、逐项核对表或带 FP 分值的规模汇总。

[计数示例](#计数示例) · [安装](#安装) · [使用示例](#使用示例) · [核对工作簿](#核对工作簿)

## 计数示例

以下使用虚构的图书借阅系统说明三种判断。

| 业务需求 | 计数判断 | 依据 |
| --- | --- | --- |
| 馆员从工作台或读者详情页打开同一条借阅记录 | 登记一项「借阅记录查询」，类型为 EQ | 两个入口的处理逻辑、引用数据和查询结果相同。 |
| 系统显示逾期天数 | 若查询时根据应还日期和当前日期计算逾期天数，计为 EO。若页面只查询已经保存的天数，且整个过程只检索和呈现数据，计为 EQ | 核对本次处理何时生成派生数据。 |
| 借阅单保存借阅人和借阅日期，并记录每本图书的归还情况 | 在借阅系统内登记一项「借阅单」，类型为 ILF，`RET=2` | 用户可分别识别借阅单头和逐册明细，两类记录随同一张借阅单维护。 |

例如，一次查询只读取「借阅单」，虽然同时读取单头和明细，仍记 `FTR=1`。FTR 数本次事务引用的逻辑文件，RET 数一个逻辑文件内部的记录分组，DET 数用户可识别且按业务含义去重的数据元素。[国标计数规则](references/counting.md)

## 安装

### 使用 Git 安装

在 macOS 或 Linux 上执行以下命令。

```sh
git clone https://github.com/iorimoe/function-point-inventory.git \
  "${CODEX_HOME:-$HOME/.codex}/skills/function-point-inventory"
```

<details>
<summary>更新已通过 Git 安装的技能</summary>

```sh
git -C "${CODEX_HOME:-$HOME/.codex}/skills/function-point-inventory" pull --ff-only
```

</details>

### 下载 ZIP 安装

1. 在仓库首页选择 **Code → Download ZIP** 并解压。
2. 将包含 `SKILL.md` 的目录重命名为 `function-point-inventory`。
3. 将整个目录放入用户主目录的 `.codex/skills/`。若已设置 `CODEX_HOME`，则放入该目录的 `skills/`。

## 使用示例

在 Codex 中输入 `$function-point-inventory`，并提供本次计数范围、需求文档、系统代码或既有清单。

```text
$function-point-inventory
请根据借阅系统的业务前台、管理控制台和后端代码编制功能点清单。
按 GB/T 42449—2023 计数。先给我列表，标出是否共用同一基本过程。
待我确认后，输出八列 Excel 主表和逐项核对表。
```

| 任务 | 请求示例 |
| --- | --- |
| 复核分类与重复计数 | 逐项核对现有清单。重点检查 FTR=0 的 EQ 和多个菜单共用的功能，记录每个原序号在新版中的去向。 |
| 输出功能规模 | 核对应用边界和计数范围，给出每项的 FP，按 EI、EO、EQ、ILF、EIF 汇总条目数和 FP。 |
| 按项目模板交付 | 使用附件模板的八列栏目。说明项只填计数，接口、字段和复用判据写入「接口核对」。 |

国标规则用于识别基本过程、逻辑文件、类型和复杂度。模块名称、复用度和工作簿格式按项目约定填写。仓库提供[八列空白模板](assets/inventory-template.xlsx)和[工作表栏目说明](references/workbook.md)。

## 核对工作簿

在已安装 Python 3 的环境中进入技能目录，建立虚拟环境。以下命令适用于 macOS 和 Linux。

```sh
cd "${CODEX_HOME:-$HOME/.codex}/skills/function-point-inventory"
python3 -m venv .venv
.venv/bin/python -m pip install openpyxl
.venv/bin/python scripts/check_inventory.py "/path/to/功能点清单.xlsx" --require-evidence
```

| 命令选项 | 检查内容 |
| --- | --- |
| 默认 | 核对主表八列、连续编号、说明项和复杂度。工作簿已有核对表或汇总表时，一并检查。 |
| `--require-evidence` | 要求提供「接口核对」表，并核对逻辑文件引用、分组数、字段数及与主表的对应关系。 |
| `--fp` | 要求逐项 FP 和「规模汇总」，按功能类型、复杂度重新计算分值。 |
| `--compare-to 基线.xlsx` | 逐行比较目标主表和指定基线的八列值及顺序，适用于原格式导出。 |

检查带公式的工作簿前，先在电子表格软件中重算并保存。脚本读取已保存的结果，发现差异时输出对应工作表和行号。功能边界、基本过程的独立性及接口的实际行为，需要结合需求和实现判定。[自动核对脚本](scripts/check_inventory.py)

## 反馈与贡献

反馈计数问题时，请附上脱敏业务需求、预期分类及判断依据。反馈脚本问题时，可提供最小示例和实际输出。[提交问题](https://github.com/iorimoe/function-point-inventory/issues) · [贡献指南](CONTRIBUTING.md)

## 许可证

本仓库原创文档、模板和脚本采用 MIT 许可证。引用的标准和第三方资料按各自的使用条件使用。[MIT 许可证](LICENSE)
