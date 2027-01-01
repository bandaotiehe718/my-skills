"""核对两组已按相同口径整理的可见值，保留业务键、字段及重复次数。"""
import argparse
import json
from collections import Counter
from pathlib import Path


def read_records(path, keys, fields):
    rows = json.loads(path.read_text(encoding="utf-8-sig"))
    if not isinstance(rows, list) or not rows:
        raise ValueError(f"{path.name} 需要非空记录数组，空状态请按页面单独验证")
    records = []
    for index, row in enumerate(rows, 1):
        if not isinstance(row, dict):
            raise ValueError(f"{path.name} 第 {index} 项应为对象")
        for name in keys + fields:
            if name not in row:
                raise ValueError(f"{path.name} 第 {index} 项缺字段 {name}")
            value = row[name]
            if name in keys and (not isinstance(value, str) or not value.strip()):
                raise ValueError(f"{path.name} 第 {index} 项业务键 {name} 为空或不是字符串")
            if value is not None and not isinstance(value, str):
                raise ValueError(f"{path.name} 第 {index} 项 {name} 请用显示字符串或 null")
        records.append(tuple(row[name] for name in keys + fields))
    return records


def differences(counts, names):
    return [{"记录": dict(zip(names, record)), "次数": count} for record, count in counts.items()]


def compare(expected, observed, keys, fields, ordered=False):
    names = keys + fields
    if len(names) != len(set(names)):
        raise ValueError("键与字段名须各自唯一且互不重叠")
    left = read_records(expected, keys, fields)
    right = read_records(observed, keys, fields)
    expected_counts = Counter(left)
    observed_counts = Counter(right)
    equal = expected_counts == observed_counts
    result = {
        "期望条数": len(left),
        "实测条数": len(right),
        "完整行匹配数": sum((expected_counts & observed_counts).values()),
        "期望侧未匹配": differences(expected_counts - observed_counts, names),
        "实测侧未匹配": differences(observed_counts - expected_counts, names),
        "核对一致": equal,
    }
    if ordered:
        result["顺序一致"] = left == right
        result["核对一致"] = left == right
        if equal and left != right:
            result["首次顺序差异行"] = next(
                i for i, (a, b) in enumerate(zip(left, right), 1) if a != b
            )
    return result


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("expected", type=Path)
    parser.add_argument("observed", type=Path)
    parser.add_argument("--keys", nargs="+", required=True, help="标识记录的列名")
    parser.add_argument("--fields", nargs="+", required=True, help="按显示口径逐一核对的列名")
    parser.add_argument("--ordered", action="store_true", help="同时检查行顺序")
    args = parser.parse_args()
    try:
        result = compare(**vars(args))
    except (OSError, ValueError) as exc:
        parser.error(str(exc))
    print(json.dumps(result, ensure_ascii=False, indent=2))
    return 0 if result["核对一致"] else 1


if __name__ == "__main__":
    raise SystemExit(main())
