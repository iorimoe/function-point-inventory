#!/usr/bin/env python3
"""只读核对八列功能清单、接口依据和类型汇总。"""

import argparse
from bisect import bisect_right
from collections import Counter
from itertools import zip_longest
from pathlib import Path
import re
import sys
import unicodedata
from zipfile import BadZipFile

try:
    from openpyxl import load_workbook
    from openpyxl.utils.exceptions import InvalidFileException
except ImportError:
    print("请使用已安装 openpyxl 的 Python 3 环境。", file=sys.stderr)
    sys.exit(2)

MAIN = ("序号", "模块", "子模块", "功能点名称", "功能点类型", "复杂度", "复用度", "说明项")
EVIDENCE = ("序号", "功能点名称", "计数项", "引用逻辑数据或记录分组", "分组数",
            "识别字段", "字段数", "复用判据")
LEVELS = ("低", "中", "高")
WEIGHTS = {"EI": (3, 4, 6), "EQ": (3, 4, 6), "EO": (4, 5, 7),
           "ILF": (7, 10, 15), "EIF": (5, 7, 10)}
DATA = {"ILF", "EIF"}
# 每种区间第二、三档的起点，对应矩阵的行和列。
BANDS = {"EI": ((2, 3), (5, 16)), "EO": ((2, 4), (6, 20)),
         "EQ": ((2, 4), (6, 20)), "ILF": ((2, 6), (20, 51)),
         "EIF": ((2, 6), (20, 51))}
MATRIX = ((0, 0, 1), (0, 1, 2), (1, 2, 2))
NOTE = re.compile(r"(FTR|RET)=(0|[1-9][0-9]*),DET=([0-9]+)")
NO_FILES = "无独立逻辑文件"


def table(book, sheet_name, required, summary=False):
    """按列名定位表头。评定口径表在第一个合计行结束。"""
    if sheet_name not in book.sheetnames:
        raise ValueError(f"缺少工作表「{sheet_name}」")
    rows = enumerate(book[sheet_name].values, 1)
    for line, cells in rows:
        if required[0] in cells:
            break
    else:
        raise ValueError(f"「{sheet_name}」找不到表头「{required[0]}」")
    columns = {v: i for i, v in enumerate(cells) if isinstance(v, str) and v}
    if len(columns) < sum(isinstance(v, str) and bool(v) for v in cells):
        raise ValueError(f"「{sheet_name}」第 {line} 行存在重复列名")
    for label in required:
        if label not in columns:
            raise ValueError(f"「{sheet_name}」第 {line} 行应有一列「{label}」")
    records = []
    for line, values in rows:
        record = {key: values[i] if i < len(values) else None for key, i in columns.items()}
        if all(v is None or v == "" for v in record.values()):
            if summary and records:
                break
            continue
        records.append((line, record))
        if summary and record[required[0]] == "合计":
            break
    return columns, records


def integer(value):
    return type(value) is int


def nonempty(value):
    return isinstance(value, str) and bool(value.strip())


def complexity(kind, groups, fields):
    group_limits, field_limits = BANDS[kind]
    return MATRIX[bisect_right(group_limits, groups)][bisect_right(field_limits, fields)]


def items(value, label, report, allow_zero=False):
    if value == NO_FILES:
        if not allow_zero:
            report(f"「{NO_FILES}」不能用作{label}")
        return []
    if not nonempty(value):
        report(f"缺少{label}清单")
        return []
    parts = [item.strip() for item in re.split(r"[、\n]", value)]
    if any(not item for item in parts):
        report(f"{label}清单中有空项")
    normalized = [unicodedata.normalize("NFKC", item).casefold() for item in parts if item]
    if len(set(normalized)) != len(normalized):
        report(f"{label}清单重复")
    return [item for item in parts if item]


def check_main(records, errors):
    by_id, metrics, points = {}, {}, {}
    for position, (line, row) in enumerate(records, 1):
        number, kind = row["序号"], row["功能点类型"]

        def report(message):
            errors.append(f"功能点梳理 第 {line} 行（序号 {number}） {message}")

        if not integer(number) or number <= 0 or number in by_id:
            report("序号须为唯一正整数")
            continue
        if number != position:
            report(f"按表中顺序应为 {position}")
        by_id[number] = row
        if not nonempty(row["功能点名称"]) or not nonempty(row["模块"]):
            report("缺少功能点名称或模块")
        if row["复用度"] not in LEVELS:
            report("复用度须为高、中或低")
        if kind not in WEIGHTS:
            report(f"未知功能点类型 {kind!r}")
            continue
        match = NOTE.fullmatch(str(row["说明项"]))
        metric = "RET" if kind in DATA else "FTR"
        if not match or match[1] != metric:
            report(f"说明项应采用 {metric}=整数,DET=整数")
            continue
        groups, fields = int(match[2]), int(match[3])
        metrics[number] = (metric, groups, fields)
        if fields < 1:
            report("DET 至少为 1")
            continue
        if groups == 0 and (kind in DATA or kind == "EQ"):
            report(f"{kind} 至少有 1 个 {metric}，说明项为 {row['说明项']}")
            continue
        level = complexity(kind, groups, fields)
        if row["复杂度"] != LEVELS[level]:
            report(f"按说明项重算复杂度应为「{LEVELS[level]}」")
        points[number] = WEIGHTS[kind][level]
    return by_id, metrics, points


def check_evidence(book, by_id, metrics, points, errors, require_fp):
    required = EVIDENCE + (("FP",) if require_fp else ())
    columns, rows = table(book, "接口核对", required)
    seen = set()
    expected_order = list(by_id)
    for position, (line, row) in enumerate(rows):
        number = row["序号"]

        def report(message):
            errors.append(f"接口核对 第 {line} 行（序号 {number}） {message}")

        if not integer(number) or number not in by_id or number in seen:
            report("序号重复或在主表中无对应项")
            continue
        seen.add(number)
        if position < len(expected_order) and number != expected_order[position]:
            report("条目顺序与主表不一致")
        main = by_id[number]
        for key in ("功能点名称", "功能点类型", "复杂度", "复用度"):
            if key in columns and row[key] != main[key]:
                report(f"「{key}」与主表不一致，应为 {main[key]!r}")
        if not nonempty(row["复用判据"]):
            report("缺少复用判据")
        metric = "RET" if main["功能点类型"] in DATA else "FTR"
        is_ref = metric == "FTR"
        groups = items(row["引用逻辑数据或记录分组"], "分组", report, allow_zero=is_ref)
        fields = items(row["识别字段"], "识别字段", report)
        if row["计数项"] != metric:
            report(f"计数项应为 {metric}")
        if is_ref:
            targets = set()
            for group in groups:
                ref = re.fullmatch(r"([0-9]+)\s+(.+)", group)
                if not ref:
                    report(f"引用「{group}」须写序号和名称")
                    continue
                target = int(ref[1])
                data = by_id.get(target)
                if not data or data["功能点类型"] not in DATA or data["功能点名称"] != ref[2]:
                    report(f"引用「{group}」与主表 ILF/EIF 序号或名称不符")
                if target in targets:
                    report(f"重复引用序号 {target}")
                targets.add(target)
        for column, actual in (("分组数", len(groups)), ("字段数", len(fields))):
            if not integer(row[column]) or row[column] != actual:
                report(f"「{column}」与清单长度 {actual} 不符")
        if number in metrics and metrics[number] != (metric, len(groups), len(fields)):
            report("分组或字段数量与主表说明项不一致")
        if "FP" in columns and number in points:
            if not integer(row["FP"]) or row["FP"] != points[number]:
                report(f"按功能类型和复杂度重算 FP 应为 {points[number]}")
    for number in sorted(by_id.keys() - seen):
        errors.append(f"接口核对 缺少主表序号 {number}「{by_id[number]['功能点名称']}」")


def check_summary(book, name, counts, point_totals, errors, require_fp=False):
    required = ("类型", "条目数", "FP") if require_fp else ("类型", "条目数")
    columns, rows = table(book, name, required, summary=True)
    seen = set()
    for line, row in rows:
        kind = row["类型"]
        label = f"{name} 第 {line} 行"
        if kind not in (*WEIGHTS, "合计") or kind in seen:
            errors.append(f"{label} 汇总类型无效或重复 {kind!r}")
            continue
        seen.add(kind)
        for column, counter in (("条目数", counts), ("FP", point_totals)):
            if column not in columns:
                continue
            if counter is None:
                if kind == "合计":
                    errors.append(f"{label} 有无效条目，无法复核完整 FP 汇总")
                continue
            expected = sum(counter.values()) if kind == "合计" else counter[kind]
            if not integer(row[column]) or row[column] != expected:
                errors.append(f"{label}「{kind}」的{column}应为 {expected}，请核对数值或公式缓存")
    for kind in (*WEIGHTS, "合计"):
        if kind not in seen:
            errors.append(f"{name} 缺少「{kind}」汇总")


def compare(records, baseline, errors):
    _, original = table(baseline, "功能点梳理", MAIN)
    for position, pair in enumerate(zip_longest(original, records), 1):
        old, new = pair
        if old is None or new is None:
            errors.append(f"数据条目数与基线不符，基线 {len(original)} 项，目标 {len(records)} 项")
            break
        changes = [key for key in MAIN if type(old[1][key]) != type(new[1][key])
                   or old[1][key] != new[1][key]]
        if changes:
            errors.append(f"功能点梳理 第 {new[0]} 行（第 {position} 项）与基线值有差异，{'、'.join(changes)}")


def run(book, args):
    columns, records = table(book, "功能点梳理", MAIN)
    errors = []
    if tuple(columns) != MAIN:
        errors.append("功能点梳理 栏目或八列次序与模板不一致")
    if not records:
        errors.append("功能点梳理 未填写功能点")
    if args.compare_to:
        base = load_workbook(args.compare_to, data_only=True, read_only=True)
        try:
            compare(records, base, errors)
        finally:
            base.close()
        return errors, f"已逐项比对八列原值，共 {len(records)} 项"
    by_id, metrics, points = check_main(records, errors)
    counts = Counter(row["功能点类型"] for row in by_id.values())
    point_totals = Counter()
    for number, value in points.items():
        point_totals[by_id[number]["功能点类型"]] += value
    has_evidence = "接口核对" in book.sheetnames
    if has_evidence or args.require_evidence or args.fp:
        check_evidence(book, by_id, metrics, points, errors, args.fp)
    for name in ("评定口径", "规模汇总"):
        if name in book.sheetnames or (name == "规模汇总" and args.fp):
            check_summary(book, name, counts, point_totals if len(points) == len(records) else None,
                          errors, args.fp and name == "规模汇总")
    scope = "已核对接口依据" if has_evidence else "单表模式，仅核对主表内可验证项目"
    result = "，".join(f"{kind} {counts[kind]}" for kind in WEIGHTS)
    result = f"{scope}。共 {len(records)} 项（{result}）"
    if args.fp and not errors:
        result += f"。本表所列功能合计 {sum(points.values())} FP"
    return errors, result


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("workbook", type=Path, help="待核对的 .xlsx 文件")
    parser.add_argument("--require-evidence", action="store_true", help="要求存在接口核对表")
    parser.add_argument("--fp", action="store_true", help="要求并核对逐项 FP 及规模汇总")
    parser.add_argument("--compare-to", metavar="BASE.xlsx", type=Path, help="仅与原清单逐项比对八列值")
    args = parser.parse_args()
    if args.compare_to and (args.require_evidence or args.fp):
        parser.error("--compare-to 单独使用")
    try:
        book = load_workbook(args.workbook, data_only=True, read_only=True)
        try:
            errors, result = run(book, args)
        finally:
            book.close()
    except (OSError, ValueError, BadZipFile, InvalidFileException, KeyError) as exc:
        print(f"无法完成核对：{exc}", file=sys.stderr)
        return 2
    print(result)
    for error in errors:
        print(error, file=sys.stderr)
    if errors:
        print(f"发现 {len(errors)} 处差异。", file=sys.stderr)
        return 1
    print("所选范围的一致性核对通过。")
    return 0


if __name__ == "__main__":
    sys.exit(main())
