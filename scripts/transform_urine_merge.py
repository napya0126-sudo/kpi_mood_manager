#!/usr/bin/env python3
import csv
import sys
from typing import List, Dict, Any


INPUT_PATH = "ozaki/minimam ozeki_item_list.csv"


def read_csv(path: str):
    with open(path, "r", encoding="utf-8-sig", newline="") as f:
        reader = csv.reader(f)
        rows = list(reader)
    return rows


def write_csv(rows: List[List[str]]):
    # Write to stdout
    writer = csv.writer(sys.stdout, lineterminator="\n")
    for row in rows:
        writer.writerow(row)


def is_parent(row: List[str]) -> bool:
    return len(row) >= 4 and all((row[i] != "") for i in range(4))


def is_child(row: List[str]) -> bool:
    return len(row) >= 4 and all((row[i] == "") for i in range(4))


def main():
    rows = read_csv(INPUT_PATH)
    if not rows:
        return
    header = rows[0]
    data_rows = rows[1:]

    # Build blocks: list of dicts with keys parent, children, index
    blocks: List[Dict[str, Any]] = []
    current_block = None
    for r in data_rows:
        if is_parent(r):
            # start new block
            block = {"parent": r, "children": []}
            blocks.append(block)
            current_block = block
        elif is_child(r):
            if current_block is None:
                # orphan child; ignore or treat as its own? We'll skip safely.
                continue
            current_block["children"].append(r)
        else:
            # Neither clear parent nor child; treat as parent to be safe.
            block = {"parent": r, "children": []}
            blocks.append(block)
            current_block = block

    # Deletion predicates on parent
    def should_delete_block(block) -> bool:
        parent = block["parent"]
        商品区分 = parent[0]
        商品名 = parent[3] if len(parent) > 3 else ""
        if 商品名.startswith("【診断名】"):
            return True
        if 商品区分 == "外注検査":
            return True
        return False

    # Target urine block predicate
    def is_urine_target_block(block) -> bool:
        parent = block["parent"]
        商品区分 = parent[0]
        大分類 = parent[1] if len(parent) > 1 else ""
        中分類 = parent[2] if len(parent) > 2 else ""
        商品名 = parent[3] if len(parent) > 3 else ""
        if 商品区分 != "検査":
            return False
        if 大分類 == "尿検査":
            return True
        if 中分類 == "尿検査":
            return True
        if "尿検査" in 商品名:
            return True
        return False

    deleted_flags = [should_delete_block(b) for b in blocks]
    urine_flags = [False] * len(blocks)
    for i, b in enumerate(blocks):
        if not deleted_flags[i] and is_urine_target_block(b):
            urine_flags[i] = True

    # Aggregate urine children in stable order
    aggregated_children: List[List[str]] = []
    earliest_urine_index = None
    for i, b in enumerate(blocks):
        if urine_flags[i]:
            if earliest_urine_index is None:
                earliest_urine_index = i
            # Append all children of this parent
            aggregated_children.extend(b["children"])

    # Build final rows
    output_rows: List[List[str]] = []
    output_rows.append(header)

    new_parent_inserted = False
    for i, b in enumerate(blocks):
        if deleted_flags[i]:
            # skip entire block
            continue
        if urine_flags[i]:
            # If this is the earliest urine block, insert new parent and children here (once)
            if (not new_parent_inserted) and (i == earliest_urine_index):
                # New parent row: first 4 fixed, rest empty
                new_parent = ["検査", "尿検査", "尿検査", "尿検査"] + [""] * (len(header) - 4)
                output_rows.append(new_parent)
                # Append aggregated children in original order
                for ch in aggregated_children:
                    output_rows.append(ch)
                new_parent_inserted = True
            # Skip all original urine-target blocks (do not write parent or their children)
            continue
        # Keep non-target, non-deleted blocks in order
        output_rows.append(b["parent"])
        for ch in b["children"]:
            output_rows.append(ch)

    # If there were urine targets but we never inserted (edge-case), append at end
    if (earliest_urine_index is not None) and (not new_parent_inserted):
        new_parent = ["検査", "尿検査", "尿検査", "尿検査"] + [""] * (len(header) - 4)
        output_rows.append(new_parent)
        for ch in aggregated_children:
            output_rows.append(ch)

    write_csv(output_rows)


if __name__ == "__main__":
    main()

