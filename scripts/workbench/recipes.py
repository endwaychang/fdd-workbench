"""两套取数方法：新法按结构指纹，旧法按上次确认的精确位置。

apply() 的顺序固定为新法 → 旧法 → 停下待人工；任何一步命中都只是提出候选，
期间、币种、合并范围仍要人工确认。
"""

import re
from pathlib import PureWindowsPath
from .domain import normalized


def shape(value):
    return re.sub(r"\d+", "#", normalized(value))


def selector(candidate):
    return {
        "field": candidate["field"],
        "file_shape": shape(PureWindowsPath(candidate["source"]).name),
        "sheet_shape": shape(candidate["sheet"]),
        "label": normalized(candidate["label"]),
        "column_header_shape": shape(candidate["column_header"]),
        "fingerprint": candidate["fingerprint"],
    }


def legacy(candidate):
    """旧法锚点：上次确认的表格、地址与科目名，不做任何模糊化。"""
    return {
        "sheet": normalized(candidate["sheet"]),
        "cell": normalized(candidate["cell"]),
        "label": normalized(candidate["label"]),
        "column_header": normalized(candidate["column_header"]),
    }


def legacy_find(candidates, anchor):
    """逐级放宽：同表同地址 → 同表同科目 → 任意表同科目同列。"""
    sheet = anchor.get("sheet")
    steps = [
        lambda c: normalized(c["sheet"]) == sheet
        and normalized(c["cell"]) == anchor.get("cell"),
        lambda c: normalized(c["sheet"]) == sheet and normalized(c["label"]) == anchor.get("label"),
        lambda c: normalized(c["label"]) == anchor.get("label")
        and normalized(c["column_header"]) == anchor.get("column_header"),
    ]
    for step in steps:
        found = [c for c in candidates if step(c)]
        if found:
            return found
    return []


def apply(candidates, mappings):
    result = []
    for rule in mappings:
        found = [
            c for c in candidates if selector(c) == {k: rule[k] for k in selector(c)}
        ]
        method = "new"
        if not found and rule.get("legacy"):
            found = legacy_find(candidates, rule["legacy"])
            method = "legacy" if found else "none"
        if len(found) == 1:
            state = "matched" if method == "new" else "matched_legacy"
            message = (
                "结构一致，仍需确认本期日期与币种"
                if method == "new"
                else "结构已变，按上次确认的位置命中，请核对后确认"
            )
        else:
            state = "changed" if not found else "ambiguous"
            message = "资料结构变化或候选冲突，停止复用"
        result.append(
            {
                "field": rule["field"],
                "state": state,
                "method": method,
                "candidates": [c["id"] for c in found],
                "message": message,
            }
        )
    return result
