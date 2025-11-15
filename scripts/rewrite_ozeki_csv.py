#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
Rewrite ozaki/minimam ozeki_item_list.csv according to consolidation rules.

Key behaviors:
- Back up the original CSV to ozaki/minimam ozeki_item_list.backup.csv (done outside).
- Delete parent blocks where:
  * 商品区分 == 外注検査
  * 親の 商品名 startswith "【診断名】"
- Consolidate all 尿-related parents (商品区分=検査 AND (大/中分類 contains 尿検査 OR 商品名 contains 尿-keys))
  under a single new parent "検査,尿検査,尿検査,尿検査" placed at the earliest original position.
- Optionally consolidate additional categories (only for 商品区分=検査) when there are >=2 parents and total
  children >=3. New parent per category with first 4 columns set to the category name; others blank.
- Preserve original line text for all existing rows (children and parents kept). Only new parent rows are new text.
- Preserve original newline style (LF/CRLF) and header.

Outputs a JSON summary to scripts/rewrite_summary.json for reporting.
"""

from __future__ import annotations

import csv
import json
import os
import sys
from dataclasses import dataclass, field
from typing import List, Dict, Tuple, Optional, Set


INPUT_PATH = os.path.join("ozaki", "minimam ozeki_item_list.csv")
BACKUP_PATH = os.path.join("ozaki", "minimam ozeki_item_list.backup.csv")
SUMMARY_PATH = os.path.join("scripts", "rewrite_summary.json")


@dataclass
class Block:
    parent_line_index: int  # index in the file lines array (1-based for data rows; 0 is header)
    parent_line_text: str
    ku: str  # 商品区分
    big: str  # 大分類
    mid: str  # 中分類
    name: str  # 商品名
    children_lines: List[str] = field(default_factory=list)


def read_lines_preserve_newlines(path: str) -> List[str]:
    with open(path, "r", encoding="utf-8", newline="") as f:
        return f.readlines()


def detect_newline_style(example_line: str) -> str:
    if example_line.endswith("\r\n"):
        return "\r\n"
    elif example_line.endswith("\n"):
        return "\n"
    else:
        # Default to \n if no newline in header (unlikely)
        return "\n"


def parse_row_fields(line: str) -> List[str]:
    # Parse a single CSV row into fields, handling quotes. Assumes no embedded newlines in a single row.
    reader = csv.reader([line], delimiter=",", quotechar='"')
    for row in reader:
        return row
    return []


def is_parent_row(fields: List[str]) -> bool:
    # Parent if first four fields all non-empty
    if len(fields) < 4:
        return False
    return all((fields[i] or "").strip() != "" for i in range(4))


def is_child_row(fields: List[str]) -> bool:
    # Child if first four fields all empty
    if len(fields) < 4:
        return False
    return all((fields[i] or "").strip() == "" for i in range(4))


def build_blocks(lines: List[str]) -> Tuple[str, List[Block]]:
    if not lines:
        return "", []
    header = lines[0]
    blocks: List[Block] = []
    current: Optional[Block] = None

    for idx in range(1, len(lines)):
        line = lines[idx]
        fields = parse_row_fields(line)
        if is_parent_row(fields):
            block = Block(
                parent_line_index=idx,
                parent_line_text=line,
                ku=(fields[0] or "").strip(),
                big=(fields[1] or "").strip(),
                mid=(fields[2] or "").strip(),
                name=(fields[3] or "").strip(),
                children_lines=[],
            )
            blocks.append(block)
            current = block
        elif is_child_row(fields):
            if current is not None:
                current.children_lines.append(line)
            else:
                # Orphan child row; ignore defensively
                pass
        else:
            # Mixed/invalid row; preserve as-is by creating a standalone block so it remains unchanged
            # Treat as a parent to avoid dropping it, but it won't match any consolidation rules.
            block = Block(
                parent_line_index=idx,
                parent_line_text=line,
                ku=(fields[0] if len(fields) > 0 else "").strip(),
                big=(fields[1] if len(fields) > 1 else "").strip(),
                mid=(fields[2] if len(fields) > 2 else "").strip(),
                name=(fields[3] if len(fields) > 3 else "").strip(),
                children_lines=[],
            )
            blocks.append(block)
            current = block

    return header, blocks


def make_new_parent_line(category_name: str, num_cols: int, newline: str) -> str:
    # First 4 columns set; others empty
    # 商品区分=検査 / 大分類=category / 中分類=category / 商品名=category
    filled = ["検査", category_name, category_name, category_name]
    empties = [""] * (max(0, num_cols - 4))
    row = ",".join(filled + empties) + newline
    return row


def contains_any(hay: str, keywords: List[str]) -> int:
    if not hay:
        return 0
    hay_lower = hay.lower()
    c = 0
    for kw in keywords:
        if kw == "":
            continue
        # For Japanese terms, lower() is no-op; for ASCII keywords do case-insensitive compare
        if kw in hay or kw.lower() in hay_lower:
            c += 1
    return c


def consolidate(csv_path: str, summary_out: str) -> None:
    lines = read_lines_preserve_newlines(csv_path)
    if not lines:
        raise SystemExit("CSV is empty")
    header, blocks = build_blocks(lines)
    newline_style = detect_newline_style(header)
    header_no_nl = header[:-len(newline_style)] if header.endswith(newline_style) else header
    num_cols = len(parse_row_fields(header_no_nl))

    summary = {
        "deleted_blocks": {
            "外注検査": 0,
            "診断名ブロック": 0,
        },
        "consolidations": {
            "尿検査": {"parents": 0, "children": 0},
        },
    }

    # Deletion flags
    delete_indices: Set[int] = set()

    # Mark deletions first
    for b in blocks:
        # 親「商品名」が「【診断名】」で始まるブロックは親子とも全削除
        if b.name.startswith("【診断名】"):
            delete_indices.add(b.parent_line_index)
            summary["deleted_blocks"]["診断名ブロック"] += 1
            continue
        # 親「商品区分＝外注検査」のブロックは親子とも全削除
        if b.ku == "外注検査":
            delete_indices.add(b.parent_line_index)
            summary["deleted_blocks"]["外注検査"] += 1

    # Urine consolidation detection
    urine_keywords = [
        "尿検査", "尿沈渣", "尿比重", "尿試験紙", "UCC", "UPC", "尿",
    ]

    urine_blocks: List[Block] = []
    for b in blocks:
        if b.parent_line_index in delete_indices:
            continue
        if b.ku != "検査":
            continue
        target = False
        if b.big == "尿検査" or b.mid == "尿検査":
            target = True
        elif contains_any(b.name, urine_keywords) > 0:
            target = True
        if target:
            urine_blocks.append(b)

    urine_children: List[str] = []
    urine_insert_index: Optional[int] = None
    if urine_blocks:
        urine_insert_index = min(b.parent_line_index for b in urine_blocks)
        # Gather children in original order
        # Maintain stability across parents by original appearance order
        for b in blocks:
            if b in urine_blocks:
                urine_children.extend(b.children_lines)
        summary["consolidations"]["尿検査"]["parents"] = len(urine_blocks)
        summary["consolidations"]["尿検査"]["children"] = len(urine_children)

    # Additional categories mapping
    categories: Dict[str, List[str]] = {
        "血液検査": [
            "血液", "CBC", "血球", "HCT", "Ht", "Hb", "WBC", "白血球", "PLT", "血小板",
        ],
        "生化学検査": [
            "生化学", "肝", "腎", "胆", "電解質", "脂質", "糖", "代謝", "BUN", "ALT", "AST", "ALP", "Cre", "Tcho", "TG", "GLU", "Alb", "総蛋白", "ビリルビン", "Ca", "P",
        ],
        "内分泌検査": [
            "内分泌", "甲状腺", "T4", "fT4", "TSH", "副腎", "ACTH", "コルチゾール", "インスリン",
        ],
        "便検査": [
            "便", "糞便", "寄生虫", "原虫", "回虫", "条虫", "ジアルジア", "糞便検査", "便検査",
        ],
        "画像検査": [
            "レントゲン", "X線", "透視", "造影", "超音波", "エコー", "CT", "MRI",
        ],
        "皮膚・耳科検査": [
            "皮膚", "真菌", "細菌", "耳垢", "耳鏡", "テープストリップ", "マラセチア", "耳科",
        ],
        "眼科検査": [
            "眼圧", "フルオレセイン", "シルマー", "眼底", "眼科",
        ],
        "循環器検査": [
            "循環器", "心電図", "ホルター", "心エコー", "心臓",
        ],
        "感染症迅速検査": [
            "FeLV", "FIV", "パルボ", "コロナ", "ジアルジア迅速", "犬パルボ", "猫白血病", "猫免疫不全",
        ],
    }

    # Helper: score block for a category
    def score_block_for_category(b: Block, cat: str, kws: List[str]) -> Tuple[int, int, int]:
        # Higher priority: matches in 大分類/中分類 (weight 2)
        field_text = f"{b.big} {b.mid}"
        name_text = b.name
        field_hits = 0
        # Category name itself counts as a strong match when included in big/mid
        field_hits += contains_any(field_text, [cat])
        # Keyword hits
        field_hits += contains_any(field_text, kws)
        name_hits = contains_any(name_text, [cat]) + contains_any(name_text, kws)
        total = field_hits * 2 + name_hits
        return total, field_hits, name_hits

    # Assign each eligible block to best category (if unambiguous)
    block_best_cat: Dict[int, str] = {}
    for b in blocks:
        if b.parent_line_index in delete_indices:
            continue
        if b.ku != "検査":
            continue
        # Skip urine-related blocks; they will be handled separately
        if b in urine_blocks:
            continue
        best: Optional[Tuple[str, Tuple[int, int, int]]] = None
        for cat, kws in categories.items():
            total, field_hits, name_hits = score_block_for_category(b, cat, kws)
            if total <= 0:
                continue
            sc = (total, field_hits, name_hits)
            if best is None:
                best = (cat, sc)
            else:
                # Compare by total, then field_hits, then name_hits
                if sc > best[1]:
                    best = (cat, sc)
                elif sc == best[1]:
                    # Ambiguous — mark as None to avoid consolidating
                    best = ("__AMBIG__", sc)
        if best and best[0] != "__AMBIG__":
            block_best_cat[b.parent_line_index] = best[0]

    # Group blocks per category
    cat_blocks: Dict[str, List[Block]] = {cat: [] for cat in categories.keys()}
    for b in blocks:
        cat = block_best_cat.get(b.parent_line_index)
        if cat:
            cat_blocks[cat].append(b)

    # Select categories to consolidate: at least 2 parents and >=3 children total
    selected_groups: Dict[str, Dict[str, object]] = {}
    for cat, blist in cat_blocks.items():
        if len(blist) < 2:
            continue
        child_count = sum(len(b.children_lines) for b in blist)
        if child_count < 3:
            continue
        insert_idx = min(b.parent_line_index for b in blist)
        # Aggregate children in original order
        # Ensure stability by scanning original blocks order
        agg_children: List[str] = []
        for bb in blocks:
            if bb in blist:
                agg_children.extend(bb.children_lines)
        selected_groups[cat] = {
            "parents": blist,
            "children": agg_children,
            "insert_index": insert_idx,
        }

    # Prepare removal sets
    to_remove_indices: Set[int] = set(delete_indices)
    if urine_blocks and len(urine_children) > 0:
        to_remove_indices.update(b.parent_line_index for b in urine_blocks)
    # For selected categories only
    for cat, group in selected_groups.items():
        for b in group["parents"]:  # type: ignore[index]
            to_remove_indices.add(b.parent_line_index)

    # Build output lines
    out_lines: List[str] = []
    out_lines.append(header)

    # Track which groups have been inserted
    inserted_cats: Set[str] = set()
    urine_inserted = False

    # Precompute insertion indices map
    cat_insert_index_map: Dict[int, List[str]] = {}
    for cat, group in selected_groups.items():
        idx = int(group["insert_index"])  # type: ignore[index]
        cat_insert_index_map.setdefault(idx, []).append(cat)

    # Iterate blocks in original order
    for b in blocks:
        # Insert urine consolidated block at earliest index
        if (
            urine_blocks
            and not urine_inserted
            and urine_insert_index is not None
            and b.parent_line_index == urine_insert_index
            and len(urine_children) > 0
        ):
            # Create new parent line
            out_lines.append(make_new_parent_line("尿検査", num_cols, newline_style))
            # Append aggregated children as-is
            out_lines.extend(urine_children)
            urine_inserted = True

        # Insert any category consolidated blocks scheduled for this position
        for cat in cat_insert_index_map.get(b.parent_line_index, []):
            if cat in inserted_cats:
                continue
            group = selected_groups[cat]
            # Create new parent line for category
            out_lines.append(make_new_parent_line(cat, num_cols, newline_style))
            out_lines.extend(group["children"])  # type: ignore[index]
            inserted_cats.add(cat)

        # Skip blocks marked for removal (deleted or consolidated)
        if b.parent_line_index in to_remove_indices:
            continue

        # Otherwise, keep original block unchanged
        out_lines.append(b.parent_line_text)
        out_lines.extend(b.children_lines)

    # If for some reason the insertion index is past the last block (unlikely), append now
    if urine_blocks and (not urine_inserted) and urine_insert_index is not None and len(urine_children) > 0:
        out_lines.append(make_new_parent_line("尿検査", num_cols, newline_style))
        out_lines.extend(urine_children)

    # Write back
    with open(csv_path, "w", encoding="utf-8", newline="") as f:
        f.writelines(out_lines)

    # Extend summary with selected groups
    for cat, group in selected_groups.items():
        summary.setdefault("consolidations", {})[cat] = {
            "parents": len(group["parents"]),  # type: ignore[index]
            "children": len(group["children"]),  # type: ignore[index]
        }

    # Write summary JSON
    with open(summary_out, "w", encoding="utf-8") as sf:
        json.dump(summary, sf, ensure_ascii=False, indent=2)


def main(argv: List[str]) -> int:
    # Minimal CLI: optional input path override
    csv_path = INPUT_PATH if len(argv) < 2 else argv[1]
    consolidate(csv_path, SUMMARY_PATH)
    return 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv))

