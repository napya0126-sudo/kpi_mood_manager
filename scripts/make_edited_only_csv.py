#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
Create an "edited-only" CSV derived from ozaki/minimam ozeki_item_list.csv.

Rules (requested):
- Keep only blocks that were edited/consolidated or newly created in this step;
  drop all parent blocks whose parent-child structure remains unchanged.
- Delete all medicine-related blocks (医薬品), including explicit drug-name parents (e.g., ケタミン等).
- If a kept consolidated block has >=10 children, further split for usability
  (e.g., 画像検査 → レントゲン・エコー等のサブカテゴリ）。
- Additionally, consolidate 椎体固定術・椎体骨折固定術 under 椎体手術.

Output:
- Write new file ozaki/minimam ozeki_item_list.edited_only.csv with header preserved.
- Preserve original newline style and not modify child row text.
- Summarize results to scripts/edited_only_summary.json.
"""

from __future__ import annotations

import csv
import json
import os
from dataclasses import dataclass, field
from typing import List, Dict, Optional, Tuple, Set

SRC_PATH = os.path.join("ozaki", "minimam ozeki_item_list.csv")
STEP2_BACKUP = os.path.join("ozaki", "minimam ozeki_item_list.step2.backup.csv")
OUT_PATH = os.path.join("ozaki", "minimam ozeki_item_list.edited_only.csv")
SUMMARY_PATH = os.path.join("scripts", "edited_only_summary.json")


@dataclass
class Block:
    idx: int
    parent_text: str
    ku: str
    big: str
    mid: str
    name: str
    children: List[str] = field(default_factory=list)


def read_lines(path: str) -> List[str]:
    with open(path, "r", encoding="utf-8", newline="") as f:
        return f.readlines()


def parse_fields(line: str) -> List[str]:
    r = csv.reader([line], delimiter=",", quotechar='"')
    for row in r:
        return row
    return []


def is_parent(fields: List[str]) -> bool:
    return len(fields) >= 4 and all((fields[i] or "").strip() != "" for i in range(4))


def is_child(fields: List[str]) -> bool:
    return len(fields) >= 4 and all((fields[i] or "").strip() == "" for i in range(4))


def detect_newline(header_line: str) -> str:
    if header_line.endswith("\r\n"):
        return "\r\n"
    if header_line.endswith("\n"):
        return "\n"
    return "\n"


def build_blocks(lines: List[str]) -> Tuple[str, List[Block]]:
    header = lines[0]
    blocks: List[Block] = []
    cur: Optional[Block] = None
    for i in range(1, len(lines)):
        line = lines[i]
        f = parse_fields(line)
        if is_parent(f):
            b = Block(i, line, (f[0] or "").strip(), (f[1] or "").strip(), (f[2] or "").strip(), (f[3] or "").strip(), [])
            blocks.append(b)
            cur = b
        elif is_child(f):
            if cur:
                cur.children.append(line)
    return header, blocks


def make_parent_line(ku: str, big: str, mid: str, name: str, num_cols: int, nl: str) -> str:
    cols = [ku, big, mid, name]
    cols += [""] * (max(0, num_cols - 4))
    return ",".join(cols) + nl


def contains_any(text: str, kws: List[str]) -> bool:
    if not text:
        return False
    low = text.lower()
    for k in kws:
        if k in text or k.lower() in low:
            return True
    return False


def main() -> int:
    lines = read_lines(SRC_PATH)
    if not lines:
        raise SystemExit(1)
    header, blocks = build_blocks(lines)
    nl = detect_newline(header)
    header_row = header[:-len(nl)] if header.endswith(nl) else header
    num_cols = len(parse_fields(header_row))

    # Backup source for step 2
    try:
        if not os.path.exists(STEP2_BACKUP):
            with open(STEP2_BACKUP, "w", encoding="utf-8", newline="") as bf:
                bf.writelines(lines)
    except Exception:
        pass

    summary: Dict[str, object] = {
        "kept_blocks": {},
        "deleted_medicines_blocks": 0,
        "split": {},
        "new_blocks": {},
    }

    # Identify consolidated test-category parents from previous step
    consolidated_names = [
        "尿検査", "血液検査", "生化学検査", "内分泌検査", "便検査", "画像検査", "皮膚・耳科検査", "眼科検査",
    ]

    consolidated_map: Dict[str, Block] = {}
    for b in blocks:
        if b.ku == "検査" and b.big == b.mid == b.name and b.name in consolidated_names:
            consolidated_map[b.name] = b

    # Medicine deletion: 商品区分=医薬品 or explicit drug names in parent name
    drug_kws = ["ケタミン", "プロポフォール", "アルファキサロン", "リドカイン", "ブピバカイン", "イソフルラン"]
    medicine_deleted_count = 0
    medicine_parent_idx: Set[int] = set()
    for b in blocks:
        if b.ku == "医薬品" or contains_any(b.name, drug_kws):
            medicine_parent_idx.add(b.idx)
            medicine_deleted_count += 1
    summary["deleted_medicines_blocks"] = medicine_deleted_count

    out_lines: List[str] = [header]

    # Keep consolidated parents except 画像検査/生化学検査 (handled separately when splitting)
    for name, b in consolidated_map.items():
        if name in ("画像検査", "生化学検査"):
            continue
        # Exclude if accidentally medicine (shouldn't happen)
        if b.idx in medicine_parent_idx:
            continue
        out_lines.append(b.parent_text)
        out_lines.extend(b.children)
        summary.setdefault("kept_blocks", {})  # type: ignore[assignment]
        summary["kept_blocks"] = {**(summary["kept_blocks"] or {}), name: len(b.children)}  # type: ignore[index]

    # Split 画像検査 if present
    if "画像検査" in consolidated_map:
        bimg = consolidated_map["画像検査"]
        # Bucket by keywords using child text
        buckets: Dict[str, List[str]] = {
            "画像検査：レントゲン": [],
            "画像検査：エコー": [],
            "画像検査：CT": [],
            "画像検査：MRI": [],
            "画像検査：透視/造影": [],
            "画像検査：その他": [],
        }
        for line in bimg.children:
            t = line
            if contains_any(t, ["レントゲン", "X線"]):
                buckets["画像検査：レントゲン"].append(line)
            elif contains_any(t, ["エコー", "超音波"]):
                buckets["画像検査：エコー"].append(line)
            elif contains_any(t, ["CT"]):
                buckets["画像検査：CT"].append(line)
            elif contains_any(t, ["MRI"]):
                buckets["画像検査：MRI"].append(line)
            elif contains_any(t, ["造影", "透視"]):
                buckets["画像検査：透視/造影"].append(line)
            else:
                buckets["画像検査：その他"].append(line)

        # Emit non-empty buckets as separate parents; set ku/big/mid/name to the subcategory name (consistent pattern)
        split_counts: Dict[str, int] = {}
        for subname, children in buckets.items():
            if not children:
                continue
            out_lines.append(make_parent_line("検査", subname, subname, subname, num_cols, nl))
            out_lines.extend(children)
            split_counts[subname] = len(children)
        summary["split"] = {"画像検査": split_counts}

    # Split 生化学検査 (>=10 children) for usability
    if "生化学検査" in consolidated_map:
        bbio = consolidated_map["生化学検査"]
        if len(bbio.children) >= 10:
            buckets_bio: Dict[str, List[str]] = {
                "生化学検査：電解質": [],
                "生化学検査：胆汁酸": [],
                "生化学検査：炎症": [],
                "生化学検査：血糖": [],
                "生化学検査：その他": [],
            }
            for line in bbio.children:
                t = line
                if contains_any(t, ["電解質"]):
                    buckets_bio["生化学検査：電解質"].append(line)
                elif contains_any(t, ["胆汁酸", "TBA"]):
                    buckets_bio["生化学検査：胆汁酸"].append(line)
                elif contains_any(t, ["CRP", "SAA", "炎症"]):
                    buckets_bio["生化学検査：炎症"].append(line)
                elif contains_any(t, ["血糖", "GLU", "glucose", "thinka"]):
                    buckets_bio["生化学検査：血糖"].append(line)
                else:
                    buckets_bio["生化学検査：その他"].append(line)

            split_counts_bio: Dict[str, int] = {}
            for subname, children in buckets_bio.items():
                if not children:
                    continue
                out_lines.append(make_parent_line("検査", subname, subname, subname, num_cols, nl))
                out_lines.extend(children)
                split_counts_bio[subname] = len(children)
            # Record split; also ensure original 生化学検査 not counted in kept_blocks
            summary_split = summary.get("split") or {}
            summary_split["生化学検査"] = split_counts_bio
            summary["split"] = summary_split
        else:
            # If not split, keep as-is (shouldn't happen given current counts)
            b = consolidated_map["生化学検査"]
            out_lines.append(b.parent_text)
            out_lines.extend(b.children)
            kb = summary.get("kept_blocks") or {}
            kb.update({"生化学検査": len(b.children)})
            summary["kept_blocks"] = kb

    # Consolidate 椎体手術
    spine_src_names = ["椎体固定術", "椎体骨折固定術"]
    spine_children: List[str] = []
    for b in blocks:
        if b.name in spine_src_names:
            spine_children.extend(b.children)
    if spine_children:
        out_lines.append(make_parent_line("手術", "神経外科", "椎体手術", "椎体手術", num_cols, nl))
        out_lines.extend(spine_children)
        summary.setdefault("new_blocks", {})  # type: ignore[assignment]
        nb = summary["new_blocks"] or {}
        nb.update({"椎体手術": len(spine_children)})
        summary["new_blocks"] = nb

    # Write new CSV
    with open(OUT_PATH, "w", encoding="utf-8", newline="") as wf:
        wf.writelines(out_lines)

    # Write summary
    with open(SUMMARY_PATH, "w", encoding="utf-8") as sf:
        json.dump(summary, sf, ensure_ascii=False, indent=2)

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
